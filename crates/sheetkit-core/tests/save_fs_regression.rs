//! Regression tests for save destinations and lazy passthrough.

use sheetkit_core::cell::CellValue;
use sheetkit_core::error::Error;
use sheetkit_core::save::{SaveLimits, SaveOptions, SaveSymlinkPolicy};
use sheetkit_core::workbook::{OpenOptions, ReadMode, Workbook};
use std::io::{Read, Seek, SeekFrom, Write};
use std::path::Path;

fn sample_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    for row in 1..=200u32 {
        workbook
            .set_cell_value(
                "Sheet1",
                &format!("A{row}"),
                CellValue::from(format!("row {row} payload")),
            )
            .unwrap();
    }
    workbook
}

fn save_with_policy(
    workbook: &Workbook,
    path: &Path,
    symlinks: SaveSymlinkPolicy,
) -> Result<(), Error> {
    workbook.save_with_symlink_policy(
        path,
        SaveLimits::default(),
        SaveOptions::default(),
        symlinks,
    )
}

fn assert_invalid_input(result: Result<(), Error>) {
    match result {
        Err(Error::Io(error)) => {
            assert_eq!(error.kind(), std::io::ErrorKind::InvalidInput, "{error}")
        }
        other => panic!("expected an InvalidInput I/O error, got {other:?}"),
    }
}

fn temporaries_in(directory: &Path) -> Vec<String> {
    std::fs::read_dir(directory)
        .unwrap()
        .map(|entry| entry.unwrap().file_name().to_string_lossy().into_owned())
        .filter(|name| name.starts_with(".sheetkit-"))
        .collect()
}

#[cfg(unix)]
#[test]
fn link_to_non_workbook_name_is_refused() {
    use std::os::unix::fs::symlink;

    let directory = tempfile::tempdir().unwrap();
    let victim = directory.path().join("victim");
    let shared = directory.path().join("shared");
    std::fs::create_dir(&victim).unwrap();
    std::fs::create_dir(&shared).unwrap();
    let settings = victim.join("settings.conf");
    std::fs::write(&settings, b"important=1\n").unwrap();
    let link = shared.join("report.xlsx");
    symlink(&settings, &link).unwrap();
    let created = victim.join("autostart.sh");
    let dangling = shared.join("report2.xlsx");
    symlink(&created, &dangling).unwrap();
    let workbook = sample_workbook();

    assert_invalid_input(workbook.save(&link));
    assert_invalid_input(workbook.save(&dangling));
    #[cfg(feature = "encryption")]
    {
        assert_invalid_input(workbook.save_with_password(&link, "secret"));
        assert_invalid_input(workbook.save_with_password(&dangling, "secret"));
    }
    assert_eq!(std::fs::read(&settings).unwrap(), b"important=1\n");
    assert!(!created.exists());
    assert!(temporaries_in(&victim).is_empty());

    // A link to a name of another workbook format is refused as well.
    let macro_target = victim.join("book.xlsm");
    let macro_link = shared.join("book.xlsx");
    symlink(&macro_target, &macro_link).unwrap();
    assert_invalid_input(workbook.save(&macro_link));
    assert!(!macro_target.exists());

    // Links to a file of the same format keep working, and the extension
    // comparison ignores case as format inference does.
    let real = victim.join("real.XLSX");
    let good_link = shared.join("good.xlsx");
    symlink(&real, &good_link).unwrap();
    workbook.save(&good_link).unwrap();
    Workbook::open(&real).unwrap();
}

#[cfg(unix)]
#[test]
fn refuse_policy_never_writes_through_a_link() {
    let directory = tempfile::tempdir().unwrap();
    let target = directory.path().join("real.xlsx");
    std::fs::write(&target, b"old").unwrap();
    let link = directory.path().join("link.xlsx");
    std::os::unix::fs::symlink(&target, &link).unwrap();
    let workbook = sample_workbook();

    assert_invalid_input(save_with_policy(
        &workbook,
        &link,
        SaveSymlinkPolicy::Refuse,
    ));
    #[cfg(feature = "encryption")]
    assert_invalid_input(workbook.save_with_password_with_symlink_policy(
        &link,
        "secret",
        sheetkit_core::crypt::CryptLimits::default(),
        SaveLimits::default(),
        SaveOptions::default(),
        SaveSymlinkPolicy::Refuse,
    ));
    assert_eq!(std::fs::read(&target).unwrap(), b"old");
    assert!(std::fs::symlink_metadata(&link)
        .unwrap()
        .file_type()
        .is_symlink());
    assert!(temporaries_in(directory.path()).is_empty());

    // A plain destination saves normally under the refuse policy.
    let plain = directory.path().join("plain.xlsx");
    save_with_policy(&workbook, &plain, SaveSymlinkPolicy::Refuse).unwrap();
    save_with_policy(&workbook, &plain, SaveSymlinkPolicy::Refuse).unwrap();
    Workbook::open(&plain).unwrap();
}

#[test]
fn non_regular_destination_is_refused_before_writing() {
    let directory = tempfile::tempdir().unwrap();
    let destination = directory.path().join("folder.xlsx");
    std::fs::create_dir(&destination).unwrap();

    assert_invalid_input(sample_workbook().save(&destination));
    assert!(destination.is_dir());
    assert!(temporaries_in(directory.path()).is_empty());
}

fn open_lazy(path: &Path) -> Workbook {
    Workbook::open_with_options(path, &OpenOptions::default().read_mode(ReadMode::Lazy)).unwrap()
}

#[test]
fn in_place_source_rewrite_is_not_passed_through() {
    let directory = tempfile::tempdir().unwrap();
    let source = directory.path().join("source.xlsx");
    sample_workbook().save(&source).unwrap();
    let (start, compressed) = {
        let mut archive = zip::ZipArchive::new(std::fs::File::open(&source).unwrap()).unwrap();
        let entry = archive.by_name("xl/worksheets/sheet1.xml").unwrap();
        (entry.data_start(), entry.compressed_size())
    };

    let workbook = open_lazy(&source);
    let first = directory.path().join("first.xlsx");
    workbook.save(&first).unwrap();

    // Let the file system clock advance past the verification snapshot, then
    // flip one byte of the compressed worksheet in place (same inode, same
    // length).
    std::thread::sleep(std::time::Duration::from_millis(50));
    {
        let mut file = std::fs::OpenOptions::new()
            .read(true)
            .write(true)
            .open(&source)
            .unwrap();
        let position = start + compressed / 2;
        let mut byte = [0u8; 1];
        file.seek(SeekFrom::Start(position)).unwrap();
        file.read_exact(&mut byte).unwrap();
        file.seek(SeekFrom::Start(position)).unwrap();
        file.write_all(&[byte[0] ^ 0x5a]).unwrap();
        file.sync_all().unwrap();
    }

    let second = directory.path().join("second.xlsx");
    assert!(workbook.save(&second).is_err());
    assert!(!second.exists());
    assert!(workbook.save_to_buffer().is_err());

    let reopened = Workbook::open(&first).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A100").unwrap(),
        CellValue::from("row 100 payload")
    );
}

#[test]
fn repeated_saves_over_the_lazy_source_succeed() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("self.xlsx");
    let mut original = sample_workbook();
    original.new_sheet("Two").unwrap();
    original
        .set_cell_value("Two", "A1", CellValue::from("two"))
        .unwrap();
    original.save(&path).unwrap();

    let mut workbook = open_lazy(&path);
    for _ in 0..3 {
        workbook.save(&path).unwrap();
    }
    workbook
        .set_cell_value("Two", "B1", CellValue::from("edited"))
        .unwrap();
    workbook.save(&path).unwrap();
    workbook.save(&path).unwrap();

    let reopened = Workbook::open(&path).unwrap();
    assert_eq!(
        reopened.get_cell_value("Sheet1", "A200").unwrap(),
        CellValue::from("row 200 payload")
    );
    assert_eq!(
        reopened.get_cell_value("Two", "B1").unwrap(),
        CellValue::from("edited")
    );
}
