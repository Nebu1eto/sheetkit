#![cfg(feature = "encryption")]

//! Standard Encryption headers that MS-OFFCRYPTO allows and other writers
//! produce: nonzero reserved fields and EncryptionInfo version 2.2.

use std::io::{Cursor, Seek, SeekFrom, Write};

use sheetkit_core::crypt::decrypt_xlsx;
use sheetkit_core::error::Error;

const PASSWORD: &str = "Password1234_";
const STANDARD_ENCRYPTED: &[u8] =
    include_bytes!("fixtures/encryption/msoffcrypto-tool-v6.0.0/standard-password.docx");
const STANDARD_PLAIN: &[u8] =
    include_bytes!("fixtures/encryption/msoffcrypto-tool-v6.0.0/standard-plain.docx");

/// Offset of EncryptionHeader.Reserved1 in the stream: the version and flags
/// (8 bytes), the header size (4), and six 4-byte header fields.
const RESERVED1_OFFSET: u64 = 36;
const RESERVED2_OFFSET: u64 = RESERVED1_OFFSET + 4;

/// The Office fixture with `bytes` written into `/EncryptionInfo` at `offset`.
fn fixture_with_info_bytes(offset: u64, bytes: &[u8]) -> Vec<u8> {
    let mut compound = cfb::CompoundFile::open(Cursor::new(STANDARD_ENCRYPTED.to_vec())).unwrap();
    let mut info = compound.open_stream("/EncryptionInfo").unwrap();
    info.seek(SeekFrom::Start(offset)).unwrap();
    info.write_all(bytes).unwrap();
    info.flush().unwrap();
    drop(info);
    compound.flush().unwrap();
    compound.into_inner().into_inner()
}

#[test]
fn nonzero_reserved_fields_are_ignored() {
    for offset in [RESERVED1_OFFSET, RESERVED2_OFFSET] {
        let container = fixture_with_info_bytes(offset, &[0x60, 0xd6, 0x66, 0x03]);
        assert_eq!(decrypt_xlsx(&container, PASSWORD).unwrap(), STANDARD_PLAIN);
        assert!(matches!(
            decrypt_xlsx(&container, "wrong"),
            Err(Error::IncorrectPassword)
        ));
    }
}

#[test]
fn every_standard_major_version_is_accepted() {
    for major in [2u16, 3, 4] {
        let container = fixture_with_info_bytes(0, &major.to_le_bytes());
        assert_eq!(
            decrypt_xlsx(&container, PASSWORD).unwrap(),
            STANDARD_PLAIN,
            "version {major}.2"
        );
    }
}
