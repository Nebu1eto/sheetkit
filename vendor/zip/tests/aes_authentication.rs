//! AES entries read through the public archive API (GHSA-8hxf-qr8p-62x4).

use std::io::{Cursor, Read, Write};

use zip::write::SimpleFileOptions;
use zip::{AesMode, CompressionMethod, ZipArchive, ZipWriter};

const PASSWORD: &str = "some super secret password";
const AUTH_CODE_LEN: usize = 10;

fn plaintext() -> Vec<u8> {
    b"balance: 100 USD\n".repeat(64)
}

/// One AES-256 entry whose plaintext is DEFLATE compressed.
fn deflated_aes_archive() -> Vec<u8> {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .with_aes_encryption(AesMode::Aes256, PASSWORD);
    writer.start_file("secret.txt", options).unwrap();
    writer.write_all(&plaintext()).unwrap();
    writer.finish().unwrap().into_inner()
}

fn u16_at(bytes: &[u8], offset: usize) -> usize {
    u16::from_le_bytes([bytes[offset], bytes[offset + 1]]) as usize
}

fn add_u32_at(bytes: &mut [u8], offset: usize, amount: u32) {
    let value = u32::from_le_bytes(bytes[offset..offset + 4].try_into().unwrap());
    bytes[offset..offset + 4].copy_from_slice(&(value + amount).to_le_bytes());
}

/// Inserts `extra` ciphertext bytes before the authentication code of the
/// single entry, keeping both headers and the end record consistent. The
/// DEFLATE stream still ends where it did, so a reader that stops with the
/// decompressor never reaches the authentication code once `extra` exceeds
/// what the buffered reader under the decompressor reads ahead.
fn with_trailing_ciphertext(mut bytes: Vec<u8>, extra: usize) -> Vec<u8> {
    assert_eq!(
        u16_at(&bytes, 6) & (1 << 3),
        0,
        "sizes are in the local header"
    );
    let compressed = u32::from_le_bytes(bytes[18..22].try_into().unwrap()) as usize;
    let data_start = 30 + u16_at(&bytes, 26) + u16_at(&bytes, 28);
    let code_start = data_start + compressed - AUTH_CODE_LEN;
    bytes.splice(code_start..code_start, std::iter::repeat(0).take(extra));
    let extra = extra as u32;
    add_u32_at(&mut bytes, 18, extra);
    let central = bytes
        .windows(4)
        .position(|window| window == b"PK\x01\x02")
        .unwrap();
    add_u32_at(&mut bytes, central + 20, extra);
    let end = bytes.len() - 22;
    add_u32_at(&mut bytes, end + 16, extra);
    bytes
}

fn read_entry(bytes: Vec<u8>) -> (std::io::Result<Vec<u8>>, std::io::Result<usize>) {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut entry = archive.by_index_decrypt(0, PASSWORD.as_bytes()).unwrap();
    let mut data = Vec::new();
    let first = entry.read_to_end(&mut data).map(|_| data);
    let again = entry.read(&mut [0; 16]);
    (first, again)
}

#[test]
fn deflated_aes_entry_is_read_and_stays_at_its_end() {
    let (first, again) = read_entry(deflated_aes_archive());
    assert_eq!(first.unwrap(), plaintext());
    assert_eq!(again.unwrap(), 0);
}

#[test]
fn deflated_aes_entry_is_authenticated_past_the_end_of_its_stream() {
    let (first, again) = read_entry(with_trailing_ciphertext(deflated_aes_archive(), 64 * 1024));
    let error = first.unwrap_err();
    assert_eq!(error.kind(), std::io::ErrorKind::InvalidData, "{error}");
    assert!(
        again.is_err(),
        "a failed entry must not read as a clean end"
    );
}

/// Reads exactly the declared plaintext without asking for the end, the way
/// a caller that trusts `size()` would.
fn read_declared_length(bytes: Vec<u8>, chunk: usize) -> std::io::Result<Vec<u8>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut entry = archive.by_index_decrypt(0, PASSWORD.as_bytes()).unwrap();
    let size = entry.size() as usize;
    let mut data = vec![0; size];
    if chunk == 0 {
        entry.read_exact(&mut data)?;
    } else {
        let mut filled = 0;
        while filled < size {
            let end = (filled + chunk).min(size);
            filled += entry.read(&mut data[filled..end])?;
        }
    }
    Ok(data)
}

#[test]
fn exact_length_reads_return_a_genuine_entry() {
    for chunk in [0, 7] {
        assert_eq!(
            read_declared_length(deflated_aes_archive(), chunk).unwrap(),
            plaintext()
        );
    }
}

/// A caller that stops at the declared size never asks for the end, so the
/// entry must be authenticated before its last declared byte is returned.
#[test]
fn exact_length_reads_authenticate_before_the_last_byte() {
    for chunk in [0, 7] {
        let forged = with_trailing_ciphertext(deflated_aes_archive(), 64 * 1024);
        let error = read_declared_length(forged, chunk).unwrap_err();
        assert_eq!(error.kind(), std::io::ErrorKind::InvalidData, "{error}");
    }
}

#[test]
fn empty_entry_with_a_corrupt_authentication_code_is_rejected() {
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default()
        .compression_method(CompressionMethod::Deflated)
        .with_aes_encryption(AesMode::Aes256, PASSWORD);
    writer.start_file("empty.txt", options).unwrap();
    let mut bytes = writer.finish().unwrap().into_inner();
    let compressed = u32::from_le_bytes(bytes[18..22].try_into().unwrap()) as usize;
    let data_start = 30 + u16_at(&bytes, 26) + u16_at(&bytes, 28);
    bytes[data_start + compressed - 1] ^= 0xff;
    let (first, again) = read_entry(bytes);
    assert!(first.is_err());
    assert!(again.is_err());
}
