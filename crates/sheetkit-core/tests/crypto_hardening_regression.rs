#![cfg(feature = "encryption")]

//! Regression tests for encryption hardening: file text in errors, wiped
//! key schedules, keyData hash names, and the unauthenticated Standard
//! Encryption scheme.

use std::io::{Cursor, Read, Write};

use sheetkit_core::crypt::{encrypt_xlsx, EncryptionType};
use sheetkit_core::error::Error;
use sheetkit_core::workbook::{OpenOptions, Workbook};

const PASSWORD: &str = "pw";

fn plain_workbook_zip() -> Vec<u8> {
    let mut workbook = Workbook::new();
    workbook
        .set_cell_value("Sheet1", "A1", "crypto hardening")
        .unwrap();
    workbook.save_to_buffer().unwrap()
}

fn read_streams(container: &[u8]) -> (Vec<u8>, Vec<u8>) {
    let mut compound = cfb::CompoundFile::open(Cursor::new(container)).unwrap();
    let mut read = |name: &str| {
        let mut out = Vec::new();
        compound
            .open_stream(name)
            .unwrap()
            .read_to_end(&mut out)
            .unwrap();
        out
    };
    (read("/EncryptionInfo"), read("/EncryptedPackage"))
}

fn write_streams(info: &[u8], package: &[u8]) -> Vec<u8> {
    let mut buffer = Vec::new();
    {
        let mut compound = cfb::CompoundFile::create(Cursor::new(&mut buffer)).unwrap();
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
    }
    buffer
}

/// Replace the first occurrence of an attribute in the Agile EncryptionInfo
/// XML. SheetKit writes `keyData` before the password encryptor, so the
/// first occurrence belongs to `keyData`, which only the package key uses.
/// The HMAC covers the package stream, not EncryptionInfo, so the result
/// still verifies with the correct password.
fn patch_key_data(container: &[u8], from: &str, to: &str) -> Vec<u8> {
    let (info, package) = read_streams(container);
    let xml = String::from_utf8(info[8..].to_vec()).unwrap();
    assert!(xml.contains(from), "pattern {from} missing");
    let mut patched = info[..8].to_vec();
    patched.extend_from_slice(xml.replacen(from, to, 1).as_bytes());
    write_streams(&patched, &package)
}

fn assert_printable(message: &str) {
    assert!(
        !message.chars().any(char::is_control),
        "error message carries control characters: {message:?}"
    );
}

#[test]
fn hostile_key_data_strings_are_not_echoed_in_errors() {
    let container = encrypt_xlsx(&plain_workbook_zip(), PASSWORD).unwrap();
    let hostile = "AES\n2026-01-01 INFO forged log line \u{1b}[31mRED\u{1b}[0m";
    for (from, to) in [
        (
            r#"cipherAlgorithm="AES""#.to_string(),
            format!(r#"cipherAlgorithm="{hostile}""#),
        ),
        (
            r#"cipherChaining="ChainingModeCBC""#.to_string(),
            format!(r#"cipherChaining="{hostile}""#),
        ),
        (
            r#"hashAlgorithm="SHA512""#.to_string(),
            format!(r#"hashAlgorithm="{hostile}""#),
        ),
    ] {
        let patched = patch_key_data(&container, &from, &to);
        let error = Workbook::open_from_buffer_with_password(&patched, PASSWORD)
            .err()
            .expect("open must fail");
        assert!(matches!(error, Error::UnsupportedEncryption(_)), "{error}");
        let message = error.to_string();
        assert_printable(&message);
        assert!(!message.contains("forged log line"), "{message:?}");
    }
}

#[test]
fn malformed_encryption_info_xml_does_not_echo_element_names() {
    let container = encrypt_xlsx(&plain_workbook_zip(), PASSWORD).unwrap();
    let patched = patch_key_data(&container, "</keyEncryptors>", "</x\u{1b}[31mforged\nline>");
    let error = Workbook::open_from_buffer_with_password(&patched, PASSWORD)
        .err()
        .expect("open must fail");
    let message = error.to_string();
    assert_printable(&message);
    assert!(!message.contains("forged"), "{message:?}");
}

#[test]
fn key_data_hash_algorithm_accepts_only_office_names() {
    let container = encrypt_xlsx(&plain_workbook_zip(), PASSWORD).unwrap();
    for accepted in ["SHA512", "sha512", "SHA-512", "Sha-512"] {
        let patched = patch_key_data(
            &container,
            r#"hashAlgorithm="SHA512""#,
            &format!(r#"hashAlgorithm="{accepted}""#),
        );
        let workbook = Workbook::open_from_buffer_with_password(&patched, PASSWORD)
            .unwrap_or_else(|error| panic!("{accepted}: {error}"));
        assert_eq!(workbook.encryption_type(), Some(EncryptionType::Agile));
    }

    let long_hyphens = format!("S{}HA512", "-".repeat(1_000));
    for rejected in [
        "S-HA512",
        "SHA--512",
        "-SHA512",
        "SHA512-",
        long_hyphens.as_str(),
    ] {
        let patched = patch_key_data(
            &container,
            r#"hashAlgorithm="SHA512""#,
            &format!(r#"hashAlgorithm="{rejected}""#),
        );
        let error = Workbook::open_from_buffer_with_password(&patched, PASSWORD)
            .err()
            .expect("open must fail");
        assert!(
            matches!(error, Error::UnsupportedEncryption(_)),
            "{rejected:.20}: {error}"
        );
    }
}

#[test]
fn aes_key_schedules_are_wiped_on_drop() {
    fn assert_zeroize_on_drop<T: zeroize::ZeroizeOnDrop>() {}
    assert_zeroize_on_drop::<aes::Aes128>();
    assert_zeroize_on_drop::<aes::Aes192>();
    assert_zeroize_on_drop::<aes::Aes256>();
}

/// Build a Standard Encryption (AES-128-ECB, SHA-1) container following
/// MS-OFFCRYPTO 2.3.4.7 and 2.3.4.9, independently of SheetKit's reader.
fn standard_container(zip: &[u8], password: &str) -> Vec<u8> {
    use aes::cipher::generic_array::GenericArray;
    use aes::cipher::{BlockEncrypt, KeyInit};
    use sha1::{Digest, Sha1};

    let salt = [0x5au8; 16];
    let password_bytes: Vec<u8> = password
        .encode_utf16()
        .flat_map(|unit| unit.to_le_bytes())
        .collect();
    let mut hash = Sha1::new()
        .chain_update(salt)
        .chain_update(&password_bytes)
        .finalize();
    for i in 0u32..50_000 {
        hash = Sha1::new()
            .chain_update(i.to_le_bytes())
            .chain_update(hash)
            .finalize();
    }
    let derived = Sha1::new()
        .chain_update(hash)
        .chain_update([0u8; 4])
        .finalize();
    let mut x1 = [0x36u8; 64];
    for (byte, value) in x1.iter_mut().zip(derived.iter()) {
        *byte ^= value;
    }
    let key = Sha1::digest(x1);
    let cipher = aes::Aes128::new(GenericArray::from_slice(&key[..16]));
    let ecb = |data: &[u8]| {
        let mut out = Vec::with_capacity(data.len());
        for chunk in data.chunks(16) {
            let mut block = GenericArray::clone_from_slice(chunk);
            cipher.encrypt_block(&mut block);
            out.extend_from_slice(&block);
        }
        out
    };

    let verifier = [0x11u8; 16];
    let mut verifier_hash = Sha1::digest(verifier).to_vec();
    verifier_hash.resize(32, 0);

    let mut info = Vec::new();
    info.extend_from_slice(&3u16.to_le_bytes());
    info.extend_from_slice(&2u16.to_le_bytes());
    info.extend_from_slice(&0x24u32.to_le_bytes());
    let csp_name = [0u8, 0u8];
    info.extend_from_slice(&(32 + csp_name.len() as u32).to_le_bytes());
    for field in [0x24u32, 0, 0x660e, 0x8004, 128, 24, 0, 0] {
        info.extend_from_slice(&field.to_le_bytes());
    }
    info.extend_from_slice(&csp_name);
    info.extend_from_slice(&16u32.to_le_bytes());
    info.extend_from_slice(&salt);
    info.extend_from_slice(&ecb(&verifier));
    info.extend_from_slice(&20u32.to_le_bytes());
    info.extend_from_slice(&ecb(&verifier_hash));

    let mut padded = zip.to_vec();
    padded.resize(zip.len().div_ceil(16) * 16, 0);
    let mut package = (zip.len() as u64).to_le_bytes().to_vec();
    package.extend_from_slice(&ecb(&padded));
    write_streams(&info, &package)
}

#[test]
fn standard_encryption_is_reported_and_can_be_refused() {
    let container = standard_container(&plain_workbook_zip(), PASSWORD);

    let workbook = Workbook::open_from_buffer_with_password(&container, PASSWORD).unwrap();
    assert_eq!(workbook.encryption_type(), Some(EncryptionType::Standard));
    assert_eq!(
        workbook.get_cell_value("Sheet1", "A1").unwrap().to_string(),
        "crypto hardening"
    );

    let strict = OpenOptions::new().require_authenticated_encryption(true);
    for password in [PASSWORD, "wrong password"] {
        let error =
            Workbook::open_from_buffer_with_password_with_options(&container, password, &strict)
                .err()
                .expect("open must fail");
        match error {
            Error::UnsupportedEncryption(detail) => {
                assert!(detail.contains("Standard Encryption"), "{detail}")
            }
            other => panic!("expected UnsupportedEncryption, got {other}"),
        }
    }

    let file = tempfile::NamedTempFile::new().unwrap();
    std::fs::write(file.path(), &container).unwrap();
    assert!(matches!(
        Workbook::open_with_password_with_options(file.path(), PASSWORD, &strict),
        Err(Error::UnsupportedEncryption(_))
    ));
    let from_path = Workbook::open_with_password(file.path(), PASSWORD).unwrap();
    assert_eq!(from_path.encryption_type(), Some(EncryptionType::Standard));
}

#[test]
fn agile_encryption_is_reported_and_satisfies_the_requirement() {
    let container = encrypt_xlsx(&plain_workbook_zip(), PASSWORD).unwrap();
    let strict = OpenOptions::new().require_authenticated_encryption(true);
    let workbook =
        Workbook::open_from_buffer_with_password_with_options(&container, PASSWORD, &strict)
            .unwrap();
    assert_eq!(workbook.encryption_type(), Some(EncryptionType::Agile));
    assert!(matches!(
        Workbook::open_from_buffer_with_password_with_options(&container, "wrong", &strict),
        Err(Error::IncorrectPassword)
    ));
}

#[test]
fn unencrypted_workbooks_report_no_encryption() {
    assert_eq!(Workbook::new().encryption_type(), None);
    let reopened = Workbook::open_from_buffer(&plain_workbook_zip()).unwrap();
    assert_eq!(reopened.encryption_type(), None);
    assert!(!OpenOptions::default().require_authenticated_encryption);
}
