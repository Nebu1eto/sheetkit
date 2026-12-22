//! Streaming encryption and decryption checked against the in-memory
//! implementations they replaced, and the trusted workbook paths that use
//! them.

use std::io::{Cursor, Read, Seek, SeekFrom, Write};

use sha2::Digest as _;

use super::agile::{self, reference, AgileEncryptor, TEST_HMAC_KEY, TEST_SECRET_KEY};
use super::standard::{self, reference::StandardEncryptor};
use super::*;
use crate::cell::CellValue;
use crate::trust::test_support::{require_heavy, with_encrypted_spool_threshold};
use crate::workbook::{OpenOptions, Workbook};

const SIZES: [usize; 9] = [0, 1, 15, 16, 4_095, 4_096, 4_097, 8_197, 12_288];
const PASSWORD: &str = "stream password";
const FIXTURE_PASSWORD: &str = "Password1234_";
const STANDARD_ENCRYPTED: &[u8] = include_bytes!(
    "../../tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/standard-password.docx"
);
const STANDARD_PLAIN: &[u8] =
    include_bytes!("../../tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/standard-plain.docx");
const AGILE_ENCRYPTED: &[u8] =
    include_bytes!("../../tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/agile-password.xlsx");
const AGILE_PLAIN: &[u8] =
    include_bytes!("../../tests/fixtures/encryption/msoffcrypto-tool-v6.0.0/agile-plain.xlsx");

/// Deterministic pseudo-random bytes (xorshift64).
struct Generator {
    state: u64,
    remaining: u64,
    digest: sha2::Sha256,
}

impl Generator {
    fn new(seed: u64, len: u64) -> Self {
        Self {
            state: seed | 1,
            remaining: len,
            digest: sha2::Sha256::new(),
        }
    }

    fn bytes(seed: u64, len: usize) -> Vec<u8> {
        let mut out = Vec::new();
        Self::new(seed, len as u64).read_to_end(&mut out).unwrap();
        out
    }

    fn next_word(&mut self) -> u64 {
        self.state ^= self.state << 13;
        self.state ^= self.state >> 7;
        self.state ^= self.state << 17;
        self.state
    }

    /// SHA-256 of every byte produced so far.
    fn finish(self) -> Vec<u8> {
        self.digest.finalize().to_vec()
    }
}

impl Read for Generator {
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        let len = usize::try_from(self.remaining).map_or(buf.len(), |r| r.min(buf.len()));
        for chunk in buf[..len].chunks_mut(8) {
            let word = self.next_word().to_le_bytes();
            chunk.copy_from_slice(&word[..chunk.len()]);
        }
        self.digest.update(&buf[..len]);
        self.remaining -= len as u64;
        Ok(len)
    }
}

/// A [`PackageStream`] over any reader, for spooled test streams.
struct ReadStream<R>(R);

impl<R: Read> PackageStream for ReadStream<R> {
    fn read_some(&mut self, buffer: &mut [u8]) -> Result<usize> {
        Ok(self.0.read(buffer)?)
    }
}

fn sha256_of(mut reader: impl Read) -> Vec<u8> {
    let mut digest = sha2::Sha256::new();
    let mut buffer = vec![0u8; 1 << 20];
    loop {
        let read = reader.read(&mut buffer).unwrap();
        if read == 0 {
            break;
        }
        digest.update(&buffer[..read]);
    }
    digest.finalize().to_vec()
}

fn test_encryptor() -> AgileEncryptor {
    AgileEncryptor::with_material_for_tests(PASSWORD, 10).unwrap()
}

fn encrypt_with_test_material(data: &[u8]) -> (Vec<u8>, AgileEncryptionInfo) {
    let mut out = Vec::new();
    let info = test_encryptor()
        .encrypt_stream(data, data.len() as u64, &mut out)
        .unwrap();
    (out, info)
}

/// Both results succeed with the same bytes or fail with the same text.
fn assert_same_outcome(streamed: Result<Vec<u8>>, reference: Result<Vec<u8>>, case: &str) {
    match (streamed, reference) {
        (Ok(streamed), Ok(reference)) => assert_eq!(streamed, reference, "{case}"),
        (Err(streamed), Err(reference)) => {
            assert_eq!(streamed.to_string(), reference.to_string(), "{case}");
        }
        (streamed, reference) => panic!("{case}: streamed {streamed:?}, reference {reference:?}"),
    }
}

fn stream_agile(package: &[u8], info: &AgileEncryptionInfo, key: &[u8]) -> Result<Vec<u8>> {
    let mut sink = VecSink::default();
    let mut stream = package;
    agile::decrypt_stream_agile(
        &mut stream,
        package.len() as u64,
        key,
        &info.key_data,
        &info.data_integrity,
        &mut sink,
    )?;
    Ok(sink.into_inner())
}

/// Today's container decryption: whole-stream reads, then the in-memory
/// Standard or Agile functions.
fn reference_decrypt_xlsx(data: &[u8], password: &str, limits: CryptLimits) -> Result<Vec<u8>> {
    let mut budget = CryptBudget::new(ResourceOperation::Decrypt, limits)?;
    let mut container = cfb_io::CfbReader::open_slice(data, &budget)?;
    let info_data = container.read_encryption_info(&mut budget)?;
    match parse_encryption_info(&info_data)? {
        EncryptionInfo::Standard(header, verifier) => {
            budget.reserve_kdf(50_000, 1)?;
            let key = standard::verify_password_standard(password, &header, &verifier)?;
            let package = container.read_encrypted_package(&mut budget)?;
            standard::reference::decrypt_package_standard(&package, &key)
        }
        EncryptionInfo::Agile(info) => {
            let encryptor = info
                .key_encryptors
                .iter()
                .find(|encryptor| agile::validate_password_encryptor(encryptor).is_ok())
                .ok_or_else(|| {
                    Error::UnsupportedEncryption("no usable password key encryptor".to_string())
                })?;
            let unwrapped =
                agile::unwrap_secret_key_agile_with_budget(password, encryptor, &mut budget)?;
            let secret_key = agile::package_key(&unwrapped, &info.key_data)?;
            let package = container.read_encrypted_package(&mut budget)?;
            reference::decrypt_verified(&package, &secret_key, &info.key_data, &info.data_integrity)
        }
    }
}

/// A version 4 container holding the two encryption streams as given.
fn container_with_streams(info: &[u8], package: &[u8]) -> Vec<u8> {
    let mut compound =
        cfb::CompoundFile::create_with_version(cfb::Version::V4, Cursor::new(Vec::new())).unwrap();
    compound
        .create_stream("/EncryptionInfo")
        .unwrap()
        .write_all(info)
        .unwrap();
    compound
        .create_stream("/EncryptedPackage")
        .unwrap()
        .write_all(package)
        .unwrap();
    compound.flush().unwrap();
    compound.into_inner().into_inner()
}

fn agile_container(data: &[u8]) -> Vec<u8> {
    write_encrypted_container(
        Cursor::new(Vec::new()),
        &test_encryptor(),
        data,
        data.len() as u64,
    )
    .unwrap()
    .into_inner()
}

#[test]
fn agile_stream_matches_reference() {
    for size in SIZES {
        let data = Generator::bytes(size as u64 + 1, size);
        let encryptor = test_encryptor();
        let mut out = Vec::new();
        let info = encryptor
            .encrypt_stream(data.as_slice(), size as u64, &mut out)
            .unwrap();

        let mut expected = (size as u64).to_le_bytes().to_vec();
        expected
            .extend(reference::encrypt_segments(&data, &TEST_SECRET_KEY, &info.key_data).unwrap());
        assert_eq!(out, expected, "size {size}");
        assert_eq!(
            agile::encrypted_package_len(size as u64),
            Some(out.len() as u64)
        );

        let integrity = reference::create_data_integrity(
            &expected,
            &TEST_SECRET_KEY,
            &info.key_data,
            &TEST_HMAC_KEY,
        )
        .unwrap();
        assert_eq!(
            info.data_integrity.encrypted_hmac_key,
            integrity.encrypted_hmac_key
        );
        assert_eq!(
            info.data_integrity.encrypted_hmac_value,
            integrity.encrypted_hmac_value
        );

        let placeholder =
            agile::serialize_agile_encryption_info(&encryptor.placeholder_info().unwrap()).unwrap();
        let final_xml = agile::serialize_agile_encryption_info(&info).unwrap();
        assert_eq!(placeholder.len(), final_xml.len(), "size {size}");
    }
}

#[test]
fn agile_stream_rejects_a_package_that_changed_length() {
    let data = Generator::bytes(7, 5_000);
    for (declared, actual) in [(5_000, &data[..4_999]), (4_999, &data[..])] {
        let error = test_encryptor()
            .encrypt_stream(actual, declared, &mut Vec::new())
            .unwrap_err();
        assert_eq!(
            error.to_string(),
            "internal error: package changed while it was being encrypted"
        );
    }
}

#[test]
fn agile_stream_round_trips() {
    for size in SIZES {
        let data = Generator::bytes(size as u64 + 3, size);
        let (package, info) = encrypt_with_test_material(&data);
        assert_eq!(
            stream_agile(&package, &info, &TEST_SECRET_KEY).unwrap(),
            data
        );

        let mut spool = SpoolSink::new().unwrap();
        let mut stream = package.as_slice();
        let written = agile::decrypt_stream_agile(
            &mut stream,
            package.len() as u64,
            &TEST_SECRET_KEY,
            &info.key_data,
            &info.data_integrity,
            &mut spool,
        )
        .unwrap();
        assert_eq!(written, size as u64);
        let SpoolSink(mut file) = spool;
        file.rewind().unwrap();
        let mut spooled = Vec::new();
        file.read_to_end(&mut spooled).unwrap();
        assert_eq!(spooled, data, "size {size}");

        for (threshold, spooled) in [(u64::MAX, false), (0, size > 0)] {
            let mut sink = PackageSink::new(threshold, 0);
            let mut stream = package.as_slice();
            agile::decrypt_stream_agile(
                &mut stream,
                package.len() as u64,
                &TEST_SECRET_KEY,
                &info.key_data,
                &info.data_integrity,
                &mut sink,
            )
            .unwrap();
            let bytes = match sink.into_package().unwrap() {
                DecryptedPackage::Memory(bytes) => {
                    assert!(!spooled, "size {size}");
                    bytes
                }
                DecryptedPackage::Spool(mut file) => {
                    assert!(spooled, "size {size}");
                    let mut bytes = Vec::new();
                    file.read_to_end(&mut bytes).unwrap();
                    bytes
                }
            };
            assert_eq!(bytes, data, "size {size}");
        }
    }
}

#[test]
fn decrypt_stream_errors_match_reference() {
    let data = Generator::bytes(11, 8_197);
    let (package, info) = encrypt_with_test_material(&data);
    let content_len = package.len() as u64 - 8;

    // Mutations that keep the original HMAC.
    let mut cases: Vec<(&str, Vec<u8>, DataIntegrity)> = Vec::new();
    for cut in [1usize, 15, 16, 4_096, package.len() - 7, package.len()] {
        cases.push((
            "truncated",
            package[..package.len() - cut].to_vec(),
            info.data_integrity.clone(),
        ));
    }
    for offset in [0usize, 8, package.len() - 1] {
        let mut flipped = package.clone();
        flipped[offset] ^= 0x20;
        cases.push(("flipped byte", flipped, info.data_integrity.clone()));
    }
    let mut bad_value = info.data_integrity.clone();
    bad_value.encrypted_hmac_value[0] ^= 1;
    cases.push(("flipped HMAC value", package.clone(), bad_value));
    let mut bad_key = info.data_integrity.clone();
    bad_key.encrypted_hmac_key[3] ^= 1;
    cases.push(("flipped HMAC key", package.clone(), bad_key));
    let mut short_value = info.data_integrity.clone();
    short_value.encrypted_hmac_value.truncate(48);
    cases.push(("short HMAC value", package.clone(), short_value));
    let mut misaligned_value = info.data_integrity.clone();
    misaligned_value.encrypted_hmac_value.truncate(50);
    cases.push(("misaligned HMAC value", package.clone(), misaligned_value));

    // Malformed packages with a valid HMAC over their bytes.
    let resealed = |bytes: Vec<u8>| {
        let integrity = reference::create_data_integrity(
            &bytes,
            &TEST_SECRET_KEY,
            &info.key_data,
            &TEST_HMAC_KEY,
        )
        .unwrap();
        (bytes, integrity)
    };
    let with_prefix = |prefix: u64, body: &[u8]| {
        let mut bytes = prefix.to_le_bytes().to_vec();
        bytes.extend_from_slice(body);
        bytes
    };
    let body = &package[8..];
    let malformed = [
        ("size above content", with_prefix(content_len + 1, body)),
        ("size far above content", with_prefix(u64::MAX, body)),
        ("shorter than prefix", package[..5].to_vec()),
        ("empty", Vec::new()),
        ("prefix only", with_prefix(0, &[])),
        (
            "misaligned content",
            with_prefix(data.len() as u64, &body[..body.len() - 3]),
        ),
        (
            "size above misaligned content",
            with_prefix(content_len + 9, &body[..body.len() - 3]),
        ),
        ("size equal to content", with_prefix(content_len, body)),
        ("smaller size", with_prefix(10, body)),
        ("zero size", with_prefix(0, body)),
    ];
    for (case, bytes) in malformed {
        let (bytes, integrity) = resealed(bytes);
        cases.push((case, bytes, integrity));
    }

    for (case, bytes, integrity) in cases {
        let info = AgileEncryptionInfo {
            data_integrity: integrity.clone(),
            ..info.clone()
        };
        assert_same_outcome(
            stream_agile(&bytes, &info, &TEST_SECRET_KEY),
            reference::decrypt_verified(&bytes, &TEST_SECRET_KEY, &info.key_data, &integrity),
            case,
        );
    }
}

#[test]
fn container_errors_match_reference() {
    let data = Generator::bytes(13, 20_000);
    let container = agile_container(&data);
    let limits = CryptLimits::default();

    let mut tampered = container.clone();
    let tail = tampered.len() - 5_000;
    tampered[tail] ^= 1;
    let mut cases = vec![
        ("valid", container.clone(), PASSWORD, limits),
        ("wrong password", container.clone(), "wrong", limits),
        ("tampered", tampered, PASSWORD, limits),
        (
            "cut",
            container[..container.len() - 4_096].to_vec(),
            PASSWORD,
            limits,
        ),
    ];
    for read_limit in [1_000u64, 21_000, 22_000, 30_000] {
        cases.push((
            "stream read limit",
            container.clone(),
            PASSWORD,
            CryptLimits {
                named_stream_read_bytes: read_limit,
                ..limits
            },
        ));
    }
    let longer = declared_package_len_plus(&container, 8_192);
    cases.push(("declared length above the chain", longer, PASSWORD, limits));
    cases.push((
        "standard fixture",
        STANDARD_ENCRYPTED.to_vec(),
        FIXTURE_PASSWORD,
        limits,
    ));
    cases.push((
        "agile fixture",
        AGILE_ENCRYPTED.to_vec(),
        FIXTURE_PASSWORD,
        limits,
    ));

    for (case, bytes, password, limits) in cases {
        assert_same_outcome(
            decrypt_xlsx_with_limits(&bytes, password, limits),
            reference_decrypt_xlsx(&bytes, password, limits),
            case,
        );
    }
    assert_eq!(
        decrypt_xlsx(STANDARD_ENCRYPTED, FIXTURE_PASSWORD).unwrap(),
        STANDARD_PLAIN
    );
    assert_eq!(
        decrypt_xlsx(AGILE_ENCRYPTED, FIXTURE_PASSWORD).unwrap(),
        AGILE_PLAIN
    );
    assert_eq!(decrypt_xlsx(&container, PASSWORD).unwrap(), data);
}

/// Raises the declared `/EncryptedPackage` length in the directory entry.
fn declared_package_len_plus(container: &[u8], extra: u64) -> Vec<u8> {
    let name: Vec<u8> = "EncryptedPackage"
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect();
    let entry = container
        .windows(name.len())
        .position(|window| window == name.as_slice())
        .expect("directory entry");
    let mut bytes = container.to_vec();
    let size = entry + 120;
    let declared = u64::from_le_bytes(bytes[size..size + 8].try_into().unwrap());
    bytes[size..size + 8].copy_from_slice(&(declared + extra).to_le_bytes());
    bytes
}

#[test]
fn standard_stream_matches_reference() {
    let encryptor = StandardEncryptor::new(PASSWORD);
    let key = standard::derive_key_standard(PASSWORD, &[0x5a; 16], 128);
    for size in SIZES {
        let data = Generator::bytes(size as u64 + 5, size);
        let mut package = Vec::new();
        encryptor
            .encrypt_stream(data.as_slice(), size as u64, &mut package)
            .unwrap();
        let mut sink = VecSink::default();
        let mut stream = package.as_slice();
        standard::decrypt_stream_standard(&mut stream, package.len() as u64, &key, &mut sink)
            .unwrap();
        assert_eq!(sink.into_inner(), data, "size {size}");
        assert_eq!(
            standard::reference::decrypt_package_standard(&package, &key).unwrap(),
            data
        );

        let container = container_with_streams(encryptor.encryption_info(), &package);
        assert_eq!(
            decrypt_xlsx(&container, PASSWORD).unwrap(),
            data,
            "size {size}"
        );
    }

    let data = Generator::bytes(17, 5_000);
    let mut package = Vec::new();
    encryptor
        .encrypt_stream(data.as_slice(), 5_000, &mut package)
        .unwrap();
    let content_len = package.len() as u64 - 8;
    let with_prefix = |prefix: u64, body: &[u8]| {
        let mut bytes = prefix.to_le_bytes().to_vec();
        bytes.extend_from_slice(body);
        bytes
    };
    let body = &package[8..];
    let cases = [
        (
            "misaligned",
            with_prefix(5_000, &body[..body.len() - 3]),
            key.clone(),
        ),
        ("short", package[..5].to_vec(), key.clone()),
        ("empty", Vec::new(), key.clone()),
        (
            "size above content",
            with_prefix(content_len + 1, body),
            key.clone(),
        ),
        (
            "size equal to content",
            with_prefix(content_len, body),
            key.clone(),
        ),
        (
            "misaligned and oversized",
            with_prefix(u64::MAX, &body[..7]),
            key.clone(),
        ),
        ("bad key size", package.clone(), key[..15].to_vec()),
        (
            "bad key size and oversized",
            with_prefix(content_len + 1, body),
            key[..15].to_vec(),
        ),
    ];
    for (case, bytes, key) in cases {
        let mut sink = VecSink::default();
        let mut stream = bytes.as_slice();
        let streamed =
            standard::decrypt_stream_standard(&mut stream, bytes.len() as u64, &key, &mut sink)
                .map(|_| sink.into_inner());
        assert_same_outcome(
            streamed,
            standard::reference::decrypt_package_standard(&bytes, &key),
            case,
        );
    }
}

#[test]
fn cfb_fat_check_agrees_for_file_and_slice() {
    let workbook_zip = Workbook::new().save_to_buffer().unwrap();
    let seeds = [
        encrypt_xlsx(&workbook_zip, PASSWORD).unwrap(),
        STANDARD_ENCRYPTED.to_vec(),
        AGILE_ENCRYPTED.to_vec(),
    ];
    const FIELDS: [usize; 9] = [26, 44, 48, 60, 64, 68, 72, 76, 80];
    const VALUES: [u32; 10] = [
        0,
        1,
        2,
        3,
        4,
        0x7FFF_FFFF,
        0xFFFF_FFFA,
        0xFFFF_FFFC,
        0xFFFF_FFFE,
        0xFFFF_FFFF,
    ];
    let mut inputs = Vec::new();
    for seed in &seeds {
        inputs.push(seed.clone());
        for len in [0, 7, 511, 512, 4_096, seed.len() - 1] {
            inputs.push(seed[..len.min(seed.len())].to_vec());
        }
        for offset in FIELDS {
            for value in VALUES {
                let mut mutated = seed.clone();
                let width = if offset == 26 { 2 } else { 4 };
                mutated[offset..offset + width].copy_from_slice(&value.to_le_bytes()[..width]);
                inputs.push(mutated);
            }
        }
        // A DIFAT chain starting at each early sector.
        for sector in 0u32..6 {
            let mut mutated = seed.clone();
            mutated[68..72].copy_from_slice(&sector.to_le_bytes());
            mutated[72..76].copy_from_slice(&1u32.to_le_bytes());
            inputs.push(mutated);
        }
    }

    let mut rejected = 0;
    for (index, input) in inputs.iter().enumerate() {
        let mut file = tempfile::tempfile().unwrap();
        file.write_all(input).unwrap();
        let from_slice = crate::cfb_util::cfb_fat_is_bounded(input);
        let from_file = crate::cfb_util::cfb_bytes_fat_is_bounded(&file);
        assert_eq!(from_slice, from_file, "input {index}");
        if !from_slice {
            rejected += 1;
        }
    }
    assert!(rejected > 0, "the mutations must reach a rejecting verdict");
    for seed in &seeds {
        assert!(crate::cfb_util::cfb_fat_is_bounded(seed));
    }
}

fn trusted() -> OpenOptions {
    OpenOptions::new().trust(Trust::Trusted)
}

fn sample_workbook() -> Workbook {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", CellValue::String("alpha".to_string()))
        .unwrap();
    workbook
        .set_cell_value("Sheet1", "C7", CellValue::Number(42.5))
        .unwrap();
    // Text that does not compress keeps the package above a small spool
    // threshold.
    let noise: String = Generator::bytes(19, 3_000)
        .iter()
        .map(|byte| char::from(b'a' + byte % 26))
        .collect();
    workbook
        .set_cell_value("Sheet1", "B2", CellValue::String(noise))
        .unwrap();
    workbook
}

fn assert_sample_cells(workbook: &Workbook) {
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap(),
        CellValue::String("alpha".to_string())
    );
    assert_eq!(
        workbook.get_cell_value("Sheet1", "C7").unwrap(),
        CellValue::Number(42.5)
    );
}

#[test]
fn encrypted_open_trusted_spools_large_plaintext() {
    with_encrypted_spool_threshold(1_024, || {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("spooled.xlsx");
        sample_workbook()
            .save_with_password(&path, PASSWORD)
            .unwrap();

        let file = std::fs::File::open(&path).unwrap();
        let (package, encryption_type) = decrypt_file_spooled_for(
            file,
            PASSWORD,
            CryptLimits::for_trust(Trust::Trusted),
            false,
            Trust::Trusted,
        )
        .unwrap();
        assert_eq!(encryption_type, EncryptionType::Agile);
        let DecryptedPackage::Spool(mut spool) = package else {
            panic!("a package above the threshold must be spooled");
        };
        let mut zip = Vec::new();
        spool.read_to_end(&mut zip).unwrap();
        assert_sample_cells(&Workbook::open_from_buffer(&zip).unwrap());

        let encrypted = std::fs::read(&path).unwrap();
        let (package, _) = decrypt_slice_spooled_for(
            &encrypted,
            PASSWORD,
            CryptLimits::for_trust(Trust::Trusted),
            false,
            Trust::Trusted,
        )
        .unwrap();
        assert!(matches!(package, DecryptedPackage::Spool(_)));

        let opened =
            Workbook::open_with_password_with_options(&path, PASSWORD, &trusted()).unwrap();
        assert_sample_cells(&opened);
        assert_eq!(opened.encryption_type(), Some(EncryptionType::Agile));
        let from_buffer =
            Workbook::open_from_buffer_with_password_with_options(&encrypted, PASSWORD, &trusted())
                .unwrap();
        assert_sample_cells(&from_buffer);

        // Saving copies untouched parts from the spool.
        let copy = directory.path().join("copy.xlsx");
        opened.save(&copy).unwrap();
        assert_sample_cells(&Workbook::open(&copy).unwrap());
        let encrypted_copy = directory.path().join("copy-encrypted.xlsx");
        opened
            .save_with_password(&encrypted_copy, PASSWORD)
            .unwrap();
        assert_sample_cells(
            &Workbook::open_with_password_with_options(&encrypted_copy, PASSWORD, &trusted())
                .unwrap(),
        );
    });
}

#[test]
fn encrypted_open_trusted_keeps_small_plaintext_in_memory() {
    let encrypted = encrypt_xlsx(&sample_workbook().save_to_buffer().unwrap(), PASSWORD).unwrap();
    let (package, _) = decrypt_slice_spooled_for(
        &encrypted,
        PASSWORD,
        CryptLimits::for_trust(Trust::Trusted),
        false,
        Trust::Trusted,
    )
    .unwrap();
    assert!(matches!(package, DecryptedPackage::Memory(_)));
}

#[test]
fn encrypted_untrusted_paths_unchanged() {
    // An opened workbook is untrusted and takes the in-memory save.
    let untrusted =
        Workbook::open_from_buffer(&sample_workbook().save_to_buffer().unwrap()).unwrap();
    assert_eq!(untrusted.trust(), Trust::Untrusted);
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("untrusted.xlsx");
    untrusted.save_with_password(&path, PASSWORD).unwrap();
    let encrypted = std::fs::read(&path).unwrap();
    let zip = reference_decrypt_xlsx(&encrypted, PASSWORD, CryptLimits::default()).unwrap();
    assert_sample_cells(&Workbook::open_from_buffer(&zip).unwrap());
    assert_sample_cells(&Workbook::open_with_password(&path, PASSWORD).unwrap());

    // The streamed container equals today's writer output for the same keys.
    let data = Generator::bytes(23, 9_000);
    let (package, info) = encrypt_with_test_material(&data);
    assert_eq!(
        agile_container(&data),
        cfb_io::write_cfb_streams(&info, &package).unwrap()
    );
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_agile_stream_above_4_gib() {
    require_heavy();
    let len = 4 * GIB + 300 * MIB + 5;
    let mut generator = Generator::new(0x5eed, len);
    let mut encrypted = tempfile::tempfile().unwrap();
    let info = {
        let mut writer = std::io::BufWriter::with_capacity(1 << 20, &mut encrypted);
        let info = test_encryptor()
            .encrypt_stream(&mut generator, len, &mut writer)
            .unwrap();
        writer.flush().unwrap();
        info
    };
    let expected = generator.finish();
    let stream_len = encrypted.metadata().unwrap().len();
    assert!(stream_len > 4 * GIB);
    encrypted.rewind().unwrap();

    let mut stream = ReadStream(std::io::BufReader::with_capacity(1 << 20, encrypted));
    let mut sink = SpoolSink::new().unwrap();
    let written = agile::decrypt_stream_agile(
        &mut stream,
        stream_len,
        &TEST_SECRET_KEY,
        &info.key_data,
        &info.data_integrity,
        &mut sink,
    )
    .unwrap();
    assert_eq!(written, len);
    let SpoolSink(mut plain) = sink;
    plain.seek(SeekFrom::Start(0)).unwrap();
    assert_eq!(sha256_of(plain), expected);
}

#[test]
#[ignore = "heavy: set SHEETKIT_HEAVY_TESTS=1 and run pnpm test:heavy:rust"]
fn heavy_standard_stream_above_4_gib() {
    require_heavy();
    let len = 4 * GIB + 300 * MIB + 5;
    let encryptor = StandardEncryptor::new(PASSWORD);
    let key = standard::derive_key_standard(PASSWORD, &[0x5a; 16], 128);
    let mut generator = Generator::new(0x5eed_5eed, len);
    let mut encrypted = tempfile::tempfile().unwrap();
    {
        let mut writer = std::io::BufWriter::with_capacity(1 << 20, &mut encrypted);
        encryptor
            .encrypt_stream(&mut generator, len, &mut writer)
            .unwrap();
        writer.flush().unwrap();
    }
    let expected = generator.finish();
    let stream_len = encrypted.metadata().unwrap().len();
    assert!(stream_len > 4 * GIB);
    encrypted.rewind().unwrap();

    let mut stream = ReadStream(std::io::BufReader::with_capacity(1 << 20, encrypted));
    let mut sink = SpoolSink::new().unwrap();
    let written =
        standard::decrypt_stream_standard(&mut stream, stream_len, &key, &mut sink).unwrap();
    assert_eq!(written, len);
    let SpoolSink(mut plain) = sink;
    plain.seek(SeekFrom::Start(0)).unwrap();
    assert_eq!(sha256_of(plain), expected);
}
