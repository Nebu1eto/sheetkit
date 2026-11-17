#![cfg(feature = "encryption")]
//! Trusted encrypted saves and opens stream through encryption; untrusted
//! ones keep their in-memory path.

use std::io::{Read, Seek, SeekFrom, Write};
use std::path::Path;

use sheetkit_core::cell::CellValue;
use sheetkit_core::crypt::{CryptLimits, EncryptionType};
use sheetkit_core::error::Error;
use sheetkit_core::save::SaveLimits;
use sheetkit_core::trust::Trust;
use sheetkit_core::workbook::{OpenOptions, Workbook};

const PASSWORD: &str = "streaming password";
const STANDARD_ENCRYPTED: &[u8] =
    include_bytes!("fixtures/encryption/msoffcrypto-tool-v6.0.0/standard-password.docx");

fn trusted() -> OpenOptions {
    OpenOptions::new().trust(Trust::Trusted)
}

fn sample_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("streamed".to_string()))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "D4", CellValue::Number(7.25))
        .unwrap();
    workbook
}

fn assert_sample_cells(workbook: &Workbook) {
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("streamed".to_string())
    );
    assert_eq!(
        workbook.get_cell_value("Sheet1", "D4").unwrap(),
        CellValue::Number(7.25)
    );
}

fn file_names(directory: &Path) -> Vec<String> {
    let mut names: Vec<String> = std::fs::read_dir(directory)
        .unwrap()
        .map(|entry| entry.unwrap().file_name().to_string_lossy().into_owned())
        .collect();
    names.sort();
    names
}

#[test]
fn encrypted_save_trusted_streams_to_destination() {
    let workbook = sample_workbook();
    assert_eq!(workbook.trust(), Trust::Trusted);
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("trusted.xlsx");
    workbook.save_with_password(&path, PASSWORD).unwrap();

    let reopened = Workbook::open_with_password_with_options(&path, PASSWORD, &trusted()).unwrap();
    assert_sample_cells(&reopened);
    assert_eq!(reopened.encryption_type(), Some(EncryptionType::Agile));

    let container_len = std::fs::metadata(&path).unwrap().len();
    let rejected = directory.path().join("rejected.xlsx");
    let error = workbook
        .save_with_password_with_output_limits(
            &rejected,
            PASSWORD,
            workbook.default_crypt_limits(),
            SaveLimits {
                output_bytes: container_len - 1,
                ..workbook.default_save_limits()
            },
        )
        .unwrap_err();
    let metadata = error.resource_metadata().expect("output limit error");
    assert_eq!(metadata.limit(), container_len - 1);
    assert_eq!(metadata.observed(), container_len);
    assert!(!rejected.exists());
    assert_eq!(
        file_names(directory.path()),
        vec!["trusted.xlsx".to_string()]
    );
}

#[test]
fn trusted_and_untrusted_opens_agree() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("agree.xlsx");
    sample_workbook()
        .save_with_password(&path, PASSWORD)
        .unwrap();
    let encrypted = std::fs::read(&path).unwrap();

    assert_sample_cells(&Workbook::open_with_password(&path, PASSWORD).unwrap());
    assert_sample_cells(
        &Workbook::open_with_password_with_options(&path, PASSWORD, &trusted()).unwrap(),
    );
    assert_sample_cells(&Workbook::open_from_buffer_with_password(&encrypted, PASSWORD).unwrap());
    assert_sample_cells(
        &Workbook::open_from_buffer_with_password_with_options(&encrypted, PASSWORD, &trusted())
            .unwrap(),
    );

    for options in [OpenOptions::new(), trusted()] {
        assert!(matches!(
            Workbook::open_with_password_with_options(&path, "wrong", &options),
            Err(Error::IncorrectPassword)
        ));
    }
}

#[test]
fn trusted_open_rejects_tampered_package_like_untrusted() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("tampered.xlsx");
    sample_workbook()
        .save_with_password(&path, PASSWORD)
        .unwrap();
    {
        let mut compound = cfb::open_rw(&path).unwrap();
        let mut package = compound.open_stream("/EncryptedPackage").unwrap();
        package.seek(SeekFrom::Start(40)).unwrap();
        let mut byte = [0u8; 1];
        package.read_exact(&mut byte).unwrap();
        byte[0] ^= 1;
        package.seek(SeekFrom::Start(40)).unwrap();
        package.write_all(&byte).unwrap();
        package.flush().unwrap();
        drop(package);
        compound.flush().unwrap();
    }

    for options in [OpenOptions::new(), trusted()] {
        let error = Workbook::open_with_password_with_options(&path, PASSWORD, &options)
            .err()
            .expect("tampered package must be rejected");
        assert_eq!(
            error.to_string(),
            "internal error: Agile data integrity verification failed"
        );
    }
}

#[test]
fn trusted_open_keeps_policy_and_explicit_limits() {
    let error = Workbook::open_from_buffer_with_password_with_options(
        STANDARD_ENCRYPTED,
        "Password1234_",
        &trusted().require_authenticated_encryption(true),
    )
    .err()
    .expect("Standard Encryption must be refused");
    assert!(matches!(error, Error::UnsupportedEncryption(_)));

    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("limited.xlsx");
    sample_workbook()
        .save_with_password(&path, PASSWORD)
        .unwrap();
    let limited = trusted().crypt_limits(CryptLimits {
        encrypted_package_bytes: 64,
        ..CryptLimits::for_trust(Trust::Trusted)
    });
    let error = Workbook::open_with_password_with_options(&path, PASSWORD, &limited)
        .err()
        .expect("explicit package limit must apply");
    let metadata = error.resource_metadata().expect("package limit error");
    assert_eq!(metadata.limit(), 64);
}
