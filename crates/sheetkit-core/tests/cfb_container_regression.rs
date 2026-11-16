//! Regression tests for the CFB container layer shared by password open and
//! VBA extraction: the DIFAT preflight, the bounded directory listing, and
//! the rejection of ambiguous entry names.

use std::alloc::{GlobalAlloc, Layout, System};
use std::cell::Cell;
use std::io::{Cursor, Write as _};

use sheetkit_core::vba::{extract_vba_modules, VbaModuleType};

/// Tracks the peak heap use of the current thread while tracking is on.
struct TrackingAllocator;

thread_local! {
    static TRACKING: Cell<bool> = const { Cell::new(false) };
    static CURRENT: Cell<usize> = const { Cell::new(0) };
    static PEAK: Cell<usize> = const { Cell::new(0) };
}

fn record_alloc(size: usize) {
    if TRACKING.try_with(Cell::get).unwrap_or(false) {
        let current = CURRENT.with(|current| {
            let next = current.get().saturating_add(size);
            current.set(next);
            next
        });
        PEAK.with(|peak| peak.set(peak.get().max(current)));
    }
}

fn record_dealloc(size: usize) {
    if TRACKING.try_with(Cell::get).unwrap_or(false) {
        CURRENT.with(|current| current.set(current.get().saturating_sub(size)));
    }
}

// SAFETY: every call is forwarded to the system allocator unchanged; the
// bookkeeping only touches const-initialized thread-local cells.
unsafe impl GlobalAlloc for TrackingAllocator {
    unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
        // SAFETY: the caller upholds the GlobalAlloc contract for layout.
        let ptr = unsafe { System.alloc(layout) };
        if !ptr.is_null() {
            record_alloc(layout.size());
        }
        ptr
    }

    unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
        // SAFETY: ptr was allocated by System.alloc with this layout.
        unsafe { System.dealloc(ptr, layout) };
        record_dealloc(layout.size());
    }

    unsafe fn realloc(&self, ptr: *mut u8, layout: Layout, new_size: usize) -> *mut u8 {
        // SAFETY: the caller upholds the GlobalAlloc contract for realloc.
        let new_ptr = unsafe { System.realloc(ptr, layout, new_size) };
        if !new_ptr.is_null() {
            record_dealloc(layout.size());
            record_alloc(new_size);
        }
        new_ptr
    }
}

#[global_allocator]
static ALLOCATOR: TrackingAllocator = TrackingAllocator;

/// Runs operation and returns its result with the peak heap bytes that the
/// current thread held above the starting point while it ran.
fn peak_heap<T>(operation: impl FnOnce() -> T) -> (T, usize) {
    CURRENT.with(|current| current.set(0));
    PEAK.with(|peak| peak.set(0));
    TRACKING.with(|tracking| tracking.set(true));
    let result = operation();
    TRACKING.with(|tracking| tracking.set(false));
    (result, PEAK.with(Cell::get))
}

const FREE: u32 = 0xFFFF_FFFF;
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FAT_SECTOR: u32 = 0xFFFF_FFFD;
const NO_STREAM: u32 = 0xFFFF_FFFF;
const STORAGE: u8 = 1;
const STREAM: u8 = 2;
const ROOT: u8 = 5;

fn put_u16(output: &mut Vec<u8>, value: u16) {
    output.extend_from_slice(&value.to_le_bytes());
}

fn put_u32(output: &mut Vec<u8>, value: u32) {
    output.extend_from_slice(&value.to_le_bytes());
}

/// Builds a 512-byte CFB header for the given major version.
fn header(version: u16, layout: [u32; 9], difat: &[u32]) -> Vec<u8> {
    let mut output = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    output.resize(24, 0);
    let shift = if version == 4 { 12 } else { 9 };
    for value in [0x3E, version, 0xFFFE, shift, 6] {
        put_u16(&mut output, value);
    }
    output.resize(40, 0);
    for value in layout {
        put_u32(&mut output, value);
    }
    for index in 0..109 {
        put_u32(&mut output, difat.get(index).copied().unwrap_or(FREE));
    }
    assert_eq!(output.len(), 512);
    output
}

/// A CFB whose DIFAT sectors all list sector 1 as a FAT sector, so a reader
/// that trusts the DIFAT reads one FAT sector per entry.
fn repeated_difat(version: u16, difat_sectors: u32) -> Vec<u8> {
    let sector_len: usize = if version == 4 { 4096 } else { 512 };
    let entries = sector_len / 4 - 1;
    let mut output = header(
        version,
        [
            0,
            FREE,
            END_OF_CHAIN,
            0,
            4096,
            END_OF_CHAIN,
            0,
            0,
            difat_sectors,
        ],
        &[1; 109],
    );
    output.resize(sector_len, 0);
    for index in 0..difat_sectors {
        for _ in 0..entries {
            put_u32(&mut output, 1);
        }
        let next = if index + 1 < difat_sectors {
            index + 1
        } else {
            END_OF_CHAIN
        };
        put_u32(&mut output, next);
    }
    output
}

struct Node<'a> {
    name: &'a str,
    kind: u8,
    left: u32,
    right: u32,
    child: u32,
}

fn node(name: &str, kind: u8, left: u32, right: u32, child: u32) -> Node<'_> {
    Node {
        name,
        kind,
        left,
        right,
        child,
    }
}

/// Builds a version 4 CFB from a directory whose streams are all empty.
fn v4_directory(nodes: &[Node<'_>]) -> Vec<u8> {
    const SECTOR: usize = 4096;
    let unused = node("", 0, NO_STREAM, NO_STREAM, NO_STREAM);
    let padding = (32 - nodes.len() % 32) % 32;
    let mut directory = Vec::with_capacity((nodes.len() + padding) * 128);
    for entry in nodes.iter().chain(std::iter::repeat_n(&unused, padding)) {
        let start = directory.len();
        for unit in entry.name.encode_utf16() {
            put_u16(&mut directory, unit);
        }
        directory.resize(start + 64, 0);
        let name_len = if entry.name.is_empty() {
            0
        } else {
            (entry.name.encode_utf16().count() + 1) * 2
        };
        put_u16(&mut directory, u16::try_from(name_len).expect("short name"));
        directory.extend_from_slice(&[entry.kind, 1]);
        for value in [entry.left, entry.right, entry.child] {
            put_u32(&mut directory, value);
        }
        directory.resize(start + 116, 0);
        put_u32(&mut directory, END_OF_CHAIN);
        directory.resize(start + 128, 0);
    }
    let dir_sectors = directory.len() / SECTOR;
    let dir_sectors = u32::try_from(dir_sectors).expect("small directory");
    let mut fat_sectors = 1;
    while fat_sectors * 1024 < fat_sectors + dir_sectors {
        fat_sectors += 1;
    }
    assert!(fat_sectors <= 109);
    let difat: Vec<u32> = (0..fat_sectors).collect();
    let mut output = header(
        4,
        [
            dir_sectors,
            fat_sectors,
            fat_sectors,
            0,
            4096,
            END_OF_CHAIN,
            0,
            END_OF_CHAIN,
            0,
        ],
        &difat,
    );
    output.resize(SECTOR, 0);
    let mut fat = vec![FAT_SECTOR; fat_sectors as usize];
    for index in 0..dir_sectors {
        fat.push(if index + 1 < dir_sectors {
            fat_sectors + index + 1
        } else {
            END_OF_CHAIN
        });
    }
    fat.resize(fat_sectors as usize * 1024, FREE);
    for value in fat {
        put_u32(&mut output, value);
    }
    output.extend_from_slice(&directory);
    output
}

/// Root, then depth storages nested one inside the other, then siblings
/// storages under the deepest one, linked as a left spine.
fn nested_spine(depth: u32, siblings: u32) -> Vec<u8> {
    let long_name = "a".repeat(31);
    let names: Vec<String> = (0..siblings)
        .map(|index| format!("{:08}", siblings - index))
        .collect();
    let total = 1 + depth + siblings;
    let mut nodes = vec![node(
        "Root Entry",
        ROOT,
        NO_STREAM,
        NO_STREAM,
        if total > 1 { 1 } else { NO_STREAM },
    )];
    for index in 1..=depth {
        let child = if index + 1 < total {
            index + 1
        } else {
            NO_STREAM
        };
        nodes.push(node(&long_name, STORAGE, NO_STREAM, NO_STREAM, child));
    }
    for (offset, name) in names.iter().enumerate() {
        let index = 1 + depth + u32::try_from(offset).expect("small");
        let left = if index + 1 < total {
            index + 1
        } else {
            NO_STREAM
        };
        nodes.push(node(name, STORAGE, left, NO_STREAM, NO_STREAM));
    }
    v4_directory(&nodes)
}

fn write_record(output: &mut Vec<u8>, id: u16, data: &[u8]) {
    put_u16(output, id);
    put_u32(output, u32::try_from(data.len()).expect("small record"));
    output.extend_from_slice(data);
}

/// MS-OVBA container holding data in uncompressed 4096-byte chunks.
fn uncompressed_container(data: &[u8]) -> Vec<u8> {
    let mut output = vec![0x01];
    for chunk in data.chunks(4096) {
        put_u16(&mut output, 0x3FFF);
        output.extend_from_slice(chunk);
        output.resize(output.len() + 4096 - chunk.len(), 0);
    }
    output
}

/// Writes a one-module VBA project under storage, plus extra streams.
fn vba_project(
    version: cfb::Version,
    storage: &str,
    extra_storages: &[&str],
    extra_streams: &[(&str, usize)],
) -> Vec<u8> {
    let mut dir = Vec::new();
    write_record(&mut dir, 0x0003, &1252_u16.to_le_bytes());
    write_record(&mut dir, 0x0019, b"Module1");
    write_record(&mut dir, 0x001A, b"Module1");
    write_record(&mut dir, 0x0031, &0_u32.to_le_bytes());
    write_record(&mut dir, 0x0021, &[]);
    write_record(&mut dir, 0x002B, &[]);

    let mut output = Vec::new();
    let mut compound =
        cfb::CompoundFile::create_with_version(version, Cursor::new(&mut output)).expect("create");
    compound.create_storage_all(storage).expect("storage");
    for path in extra_storages {
        compound.create_storage_all(path).expect("extra storage");
    }
    let streams = [
        ("dir", uncompressed_container(&dir)),
        (
            "Module1",
            uncompressed_container(b"Sub Hello()\r\nEnd Sub\r\n"),
        ),
        ("_VBA_PROJECT", vec![0xCC, 0x61, 0, 0, 0, 0, 0]),
    ];
    for (name, bytes) in streams {
        let mut stream = compound
            .create_stream(format!("{storage}/{name}"))
            .expect("stream");
        stream.write_all(&bytes).expect("write");
    }
    for (path, len) in extra_streams {
        let mut stream = compound.create_stream(path).expect("extra stream");
        stream.write_all(&vec![0x5A; *len]).expect("write extra");
    }
    compound.flush().expect("flush");
    drop(compound);
    output
}

fn assert_one_module(project: &[u8]) {
    let extracted = extract_vba_modules(project).expect("legitimate project");
    assert_eq!(extracted.modules.len(), 1);
    assert_eq!(extracted.modules[0].name, "Module1");
    assert_eq!(extracted.modules[0].module_type, VbaModuleType::Standard);
    assert!(extracted.modules[0].source_code.starts_with("Sub Hello()"));
}

#[test]
fn repeated_difat_entries_are_rejected_before_the_fat_is_built() {
    for (version, difat_sectors) in [(4, 16), (3, 256)] {
        let data = repeated_difat(version, difat_sectors);
        let (result, peak) = peak_heap(|| extract_vba_modules(&data));
        let error = result.expect_err("hostile DIFAT must fail");
        assert!(error
            .to_string()
            .contains("failed to open VBA project as CFB"));
        assert!(
            peak < 8 * data.len(),
            "v{version}: peak heap {peak} bytes for a {} byte input",
            data.len()
        );
    }
}

#[test]
fn nested_storage_spine_is_listed_in_linear_memory() {
    let data = nested_spine(1024, 1024);
    let (result, peak) = peak_heap(|| extract_vba_modules(&data));
    let error = result.expect_err("no dir stream");
    assert!(error.to_string().contains("could not find VBA dir stream"));
    assert!(
        peak < 16 * data.len(),
        "peak heap {peak} bytes for a {} byte input",
        data.len()
    );
}

#[test]
fn duplicate_vba_entry_names_are_rejected() {
    // VBA's children: dir -> right Module1 -> left DIR. Each pair of direct
    // relatives is ordered, so the tree passes the cfb crate's validation.
    let data = v4_directory(&[
        node("Root Entry", ROOT, NO_STREAM, NO_STREAM, 1),
        node("VBA", STORAGE, NO_STREAM, NO_STREAM, 2),
        node("dir", STREAM, NO_STREAM, 3, NO_STREAM),
        node("Module1", STREAM, 4, NO_STREAM, NO_STREAM),
        node("DIR", STREAM, NO_STREAM, NO_STREAM, NO_STREAM),
    ]);
    let error = extract_vba_modules(&data).expect_err("ambiguous names");
    assert!(error.to_string().contains("ambiguous CFB entry names"));
}

#[test]
fn legitimate_containers_pass_the_container_checks() {
    // Version 3 with a DIFAT chain: 9 MB of sectors need more FAT sectors
    // than the 109 header slots hold.
    let big = vba_project(cfb::Version::V3, "/VBA", &[], &[("/Padding", 9 << 20)]);
    assert_ne!(&big[68..72], &END_OF_CHAIN.to_le_bytes());
    assert_one_module(&big);

    // Version 4 with every stream in the mini stream.
    let small = vba_project(cfb::Version::V4, "/VBA", &[], &[]);
    assert_eq!(&small[26..28], &4_u16.to_le_bytes());
    assert_one_module(&small);

    // Version 4 with a regular-sector stream next to the mini stream, a
    // project below a nested storage, and form storages nested deeper than
    // the listing enters.
    let nested = vba_project(
        cfb::Version::V4,
        "/Macros/VBA",
        &["/UserForm1/i07/i08/i09/i10"],
        &[("/UserForm1/f", 8192), ("/UserForm1/i07/i08/i09/i10/o", 16)],
    );
    assert_one_module(&nested);
}

#[test]
fn storages_that_a_path_cannot_reach_are_skipped() {
    // cfb accepts a storage named "..", which no path can address; the
    // listing must not fail on it.
    let data = v4_directory(&[
        node("Root Entry", ROOT, NO_STREAM, NO_STREAM, 1),
        node("VBA", STORAGE, 2, NO_STREAM, 3),
        node("..", STORAGE, NO_STREAM, NO_STREAM, NO_STREAM),
        node("dir", STREAM, NO_STREAM, NO_STREAM, NO_STREAM),
    ]);
    let extracted = extract_vba_modules(&data).expect("listing skips the storage");
    assert!(extracted.modules.is_empty());
}

#[cfg(feature = "encryption")]
mod encrypted {
    use super::*;
    use sheetkit_core::crypt::decrypt_xlsx;

    #[test]
    fn repeated_difat_entries_are_rejected_before_the_fat_is_built() {
        for (version, difat_sectors) in [(4, 16), (3, 256)] {
            let data = repeated_difat(version, difat_sectors);
            let (result, peak) = peak_heap(|| decrypt_xlsx(&data, "password"));
            let error = result.expect_err("hostile DIFAT must fail");
            assert!(error.to_string().contains("invalid CFB container"));
            assert!(
                peak < 8 * data.len(),
                "v{version}: peak heap {peak} bytes for a {} byte input",
                data.len()
            );
        }
    }

    #[test]
    fn nested_storage_spine_is_listed_in_linear_memory() {
        let data = nested_spine(1024, 1024);
        let (result, peak) = peak_heap(|| decrypt_xlsx(&data, "password"));
        let error = result.expect_err("no required streams");
        assert!(error.to_string().contains("missing required CFB stream"));
        assert!(
            peak < 16 * data.len(),
            "peak heap {peak} bytes for a {} byte input",
            data.len()
        );
    }

    #[test]
    fn duplicate_required_stream_names_are_rejected() {
        // EncryptedPackage -> left EncryptionInfo -> right EncryptedPackage
        // -> left EncryptionInfo: a tree search and a name index find
        // different pairs.
        let data = v4_directory(&[
            node("Root Entry", ROOT, NO_STREAM, NO_STREAM, 1),
            node("EncryptedPackage", STREAM, 2, NO_STREAM, NO_STREAM),
            node("EncryptionInfo", STREAM, NO_STREAM, 3, NO_STREAM),
            node("ENCRYPTEDPACKAGE", STREAM, 4, NO_STREAM, NO_STREAM),
            node("encryptioninfo", STREAM, NO_STREAM, NO_STREAM, NO_STREAM),
        ]);
        let error = decrypt_xlsx(&data, "password").expect_err("ambiguous names");
        assert!(error.to_string().contains("ambiguous CFB entry names"));
    }
}
