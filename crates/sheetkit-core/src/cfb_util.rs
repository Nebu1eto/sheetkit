//! Bounded access to CFB (OLE compound file) containers, shared by VBA
//! extraction and package decryption.

use crate::error::{Error, Result};

/// Signature at the start of every CFB container.
pub(crate) const CFB_MAGIC: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const CFB_HEADER_DIFAT_OFFSET: usize = 76;
const CFB_HEADER_DIFAT_ENTRIES: usize = 109;
const CFB_MAX_REGULAR_SECTOR: u32 = 0xFFFF_FFFA;
const CFB_END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const CFB_FREE_SECTOR: u32 = 0xFFFF_FFFF;

/// Deepest storage level, with the root storage at level 0, whose children
/// [`list_cfb_entries`] lists. The deepest stream an Office container needs
/// sits below three storages
/// (`\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary`).
const CFB_LISTED_STORAGE_LEVEL: usize = 3;

fn read_le_u32(data: &[u8], offset: usize) -> Option<u32> {
    let bytes = data.get(offset..offset.checked_add(4)?)?;
    Some(u32::from_le_bytes(<[u8; 4]>::try_from(bytes).ok()?))
}

/// Random-access bytes of a CFB container: a slice or an open file.
pub(crate) trait CfbBytes {
    /// Length in bytes.
    fn byte_len(&self) -> u64;
    /// Fills `buf` with the bytes at `offset`, which lie within the length.
    fn read_exact_at(&self, offset: u64, buf: &mut [u8]) -> std::io::Result<()>;
}

impl CfbBytes for [u8] {
    fn byte_len(&self) -> u64 {
        u64::try_from(self.len()).unwrap_or(u64::MAX)
    }

    fn read_exact_at(&self, offset: u64, buf: &mut [u8]) -> std::io::Result<()> {
        let source = usize::try_from(offset)
            .ok()
            .and_then(|start| self.get(start..start.checked_add(buf.len())?))
            .ok_or_else(|| std::io::Error::from(std::io::ErrorKind::UnexpectedEof))?;
        buf.copy_from_slice(source);
        Ok(())
    }
}

impl CfbBytes for std::fs::File {
    fn byte_len(&self) -> u64 {
        self.metadata().map_or(0, |metadata| metadata.len())
    }

    /// Moves the file offset; callers position the file before later reads.
    fn read_exact_at(&self, offset: u64, buf: &mut [u8]) -> std::io::Result<()> {
        use std::io::{Read as _, Seek as _};
        let mut file = self;
        file.seek(std::io::SeekFrom::Start(offset))?;
        file.read_exact(buf)
    }
}

/// Checks the FAT sector list of a CFB container before `cfb` reads it.
///
/// `cfb` reads one whole sector into the FAT for every DIFAT entry, with no
/// bound on the number of entries, so a small file that lists the same
/// sector again and again allocates up to `sector_len / 4` times its own
/// size before any later check fails. MS-CFB 2.5 lists each FAT sector
/// once, and every FAT sector is a sector of the file, so this check
/// collects the DIFAT exactly as `cfb` does (header entries, the DIFAT
/// chain, and the trimming of zero and FREESECT padding) and returns
/// `false` when an entry repeats or does not name a sector of the file.
/// That bounds the FAT at the file size. It also returns `false` for a DIFAT
/// chain that `cfb` would reject. Input that `cfb` rejects before reading
/// the DIFAT (bad magic, version, or size) returns `true` and is left to it.
/// Reads the header and the DIFAT sectors only; a read error returns
/// `false`.
pub(crate) fn cfb_fat_is_bounded(data: &[u8]) -> bool {
    cfb_bytes_fat_is_bounded(data)
}

/// [`cfb_fat_is_bounded`] for any random-access container bytes, such as
/// an open file.
pub(crate) fn cfb_bytes_fat_is_bounded<B: CfbBytes + ?Sized>(bytes: &B) -> bool {
    fat_is_bounded(bytes).unwrap_or(false)
}

fn fat_is_bounded<B: CfbBytes + ?Sized>(bytes: &B) -> std::io::Result<bool> {
    const HEADER_LEN: usize = 512;
    let file_len = bytes.byte_len();
    if file_len < HEADER_LEN as u64 {
        return Ok(true);
    }
    let mut header = [0u8; HEADER_LEN];
    bytes.read_exact_at(0, &mut header)?;
    if header[..CFB_MAGIC.len()] != CFB_MAGIC {
        return Ok(true);
    }
    let sector_len: usize = match u16::from_le_bytes([header[26], header[27]]) {
        3 => 512,
        4 => 4096,
        _ => return Ok(true),
    };
    let sector_len_u64 = u64::try_from(sector_len).unwrap_or(u64::MAX);
    if file_len < sector_len_u64
        || file_len > (u64::from(CFB_MAX_REGULAR_SECTOR) + 1).saturating_mul(sector_len_u64)
    {
        return Ok(true);
    }
    let Ok(num_sectors) = usize::try_from(file_len.div_ceil(sector_len_u64) - 1) else {
        return Ok(true);
    };
    let entries_per_sector = sector_len / 4 - 1;
    let (Some(num_fat_sectors), Some(first_difat_sector)) =
        (read_le_u32(&header, 44), read_le_u32(&header, 68))
    else {
        return Ok(true);
    };

    // `cfb` stops reading the header DIFAT at the first FREESECT.
    let mut header_difat = [CFB_FREE_SECTOR; CFB_HEADER_DIFAT_ENTRIES];
    for (index, slot) in header_difat.iter_mut().enumerate() {
        let Some(entry) = read_le_u32(&header, CFB_HEADER_DIFAT_OFFSET + index * 4) else {
            return Ok(true);
        };
        if entry == CFB_FREE_SECTOR {
            break;
        }
        if entry > CFB_MAX_REGULAR_SECTOR {
            return Ok(true);
        }
        *slot = entry;
    }

    let mut difat_sector_seen = SectorSet::new(num_sectors);
    let mut difat = DifatSectors {
        offsets: Vec::new(),
        entries_per_sector,
        cached: None,
        sector: vec![0; sector_len],
    };
    let mut current = first_difat_sector;
    while current != CFB_END_OF_CHAIN && current != CFB_FREE_SECTOR {
        let Ok(index) = usize::try_from(current) else {
            return Ok(false);
        };
        if current > CFB_MAX_REGULAR_SECTOR || !difat_sector_seen.insert(index) {
            return Ok(false);
        }
        let offset = (u64::from(current) + 1) * sector_len_u64;
        if offset.saturating_add(sector_len_u64) > file_len {
            return Ok(false);
        }
        let sector = difat.load(bytes, offset)?;
        for slot in 0..entries_per_sector {
            let entry = read_le_u32(sector, slot * 4).unwrap_or(CFB_FREE_SECTOR);
            if entry != CFB_FREE_SECTOR && entry > CFB_MAX_REGULAR_SECTOR {
                return Ok(false);
            }
        }
        let next = read_le_u32(sector, entries_per_sector * 4).unwrap_or(CFB_END_OF_CHAIN);
        if difat.offsets.try_reserve(1).is_err() {
            return Ok(false);
        }
        difat.offsets.push(offset);
        current = next;
    }

    // Mirror the padding that `cfb` strips from the end of the DIFAT.
    let mut len = CFB_HEADER_DIFAT_ENTRIES
        .saturating_add(difat.offsets.len().saturating_mul(entries_per_sector));
    let num_fat_sectors = usize::try_from(num_fat_sectors).unwrap_or(usize::MAX);
    while len > CFB_HEADER_DIFAT_ENTRIES
        && len > num_fat_sectors
        && difat.entry(bytes, &header_difat, len - 1)? == 0
    {
        len -= 1;
    }
    while len > 0 && difat.entry(bytes, &header_difat, len - 1)? == CFB_FREE_SECTOR {
        len -= 1;
    }

    let mut fat_sector_seen = SectorSet::new(num_sectors);
    for index in 0..len {
        let entry = difat.entry(bytes, &header_difat, index)?;
        if !usize::try_from(entry).is_ok_and(|sector| fat_sector_seen.insert(sector)) {
            return Ok(false);
        }
    }
    Ok(true)
}

/// The DIFAT sectors of a container, read on demand with the most recent
/// sector cached.
struct DifatSectors {
    offsets: Vec<u64>,
    entries_per_sector: usize,
    cached: Option<u64>,
    sector: Vec<u8>,
}

impl DifatSectors {
    fn load<B: CfbBytes + ?Sized>(&mut self, bytes: &B, offset: u64) -> std::io::Result<&[u8]> {
        if self.cached != Some(offset) {
            self.cached = None;
            bytes.read_exact_at(offset, &mut self.sector)?;
            self.cached = Some(offset);
        }
        Ok(&self.sector)
    }

    /// DIFAT entry `index`: a header entry, then the entries of each DIFAT
    /// sector in chain order.
    fn entry<B: CfbBytes + ?Sized>(
        &mut self,
        bytes: &B,
        header_difat: &[u32; CFB_HEADER_DIFAT_ENTRIES],
        index: usize,
    ) -> std::io::Result<u32> {
        if index < CFB_HEADER_DIFAT_ENTRIES {
            return Ok(header_difat[index]);
        }
        let index = index - CFB_HEADER_DIFAT_ENTRIES;
        let offset = self.offsets[index / self.entries_per_sector];
        let slot = index % self.entries_per_sector;
        let sector = self.load(bytes, offset)?;
        Ok(read_le_u32(sector, slot * 4).unwrap_or(CFB_FREE_SECTOR))
    }
}

/// A set of sector indexes below a fixed bound, one bit per sector.
struct SectorSet {
    bits: Vec<u64>,
    len: usize,
}

impl SectorSet {
    fn new(len: usize) -> Self {
        Self {
            bits: vec![0; len.div_ceil(64)],
            len,
        }
    }

    /// Adds `index` and returns `false` when it is out of range or present.
    fn insert(&mut self, index: usize) -> bool {
        if index >= self.len {
            return false;
        }
        let (word, bit) = (index / 64, 1_u64 << (index % 64));
        let fresh = self.bits[word] & bit == 0;
        self.bits[word] |= bit;
        fresh
    }
}

/// Lists the entries of a CFB container in preorder without the recursive
/// `walk` iterator of `cfb`, whose memory grows with the square of the
/// directory size for deeply nested storages.
///
/// Calls `visit` with every entry and its level (1 for children of the
/// root). Storages are entered down to [`CFB_LISTED_STORAGE_LEVEL`];
/// deeper storages, and storages whose names do not form a valid path
/// (and so cannot be reached by a path lookup), are visited but not
/// listed. Fails when two entries of one storage have names that compare
/// equal under CFB case folding, because a lookup by path would then
/// depend on how the reader searches the directory tree.
pub(crate) fn list_cfb_entries<F>(
    cfb: &cfb::CompoundFile<F>,
    visit: &mut dyn FnMut(&cfb::Entry, usize) -> Result<()>,
) -> Result<()> {
    list_cfb_storage(cfb, cfb.read_root_storage(), 1, visit)
}

fn list_cfb_storage<F>(
    cfb: &cfb::CompoundFile<F>,
    entries: cfb::Entries<'_, F>,
    level: usize,
    visit: &mut dyn FnMut(&cfb::Entry, usize) -> Result<()>,
) -> Result<()> {
    let mut names = std::collections::HashSet::new();
    for entry in entries {
        if !names.insert(cfb_name_key(entry.name())) {
            return Err(Error::Internal("ambiguous CFB entry names".to_string()));
        }
        visit(&entry, level)?;
        if entry.is_storage() && level <= CFB_LISTED_STORAGE_LEVEL {
            if let Ok(children) = cfb.read_storage(entry.path()) {
                list_cfb_storage(cfb, children, level + 1, visit)?;
            }
        }
    }
    Ok(())
}

/// Key under which CFB names compare equal: the same UTF-16 length and the
/// same characters after uppercasing (MS-CFB 2.6.4).
fn cfb_name_key(name: &str) -> (usize, String) {
    (
        name.encode_utf16().count(),
        name.chars().flat_map(char::to_uppercase).collect(),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Writes a version 3 CFB with one stream of stream_len bytes.
    fn cfb_v3_with_stream(stream_len: usize) -> Vec<u8> {
        let mut buf = Vec::new();
        let mut cfb = cfb::CompoundFile::create_with_version(
            cfb::Version::V3,
            std::io::Cursor::new(&mut buf),
        )
        .unwrap();
        let mut stream = cfb.create_stream("/Data").unwrap();
        std::io::Write::write_all(&mut stream, &vec![0x5A; stream_len]).unwrap();
        drop(stream);
        cfb.flush().unwrap();
        drop(cfb);
        buf
    }

    fn set_u32(data: &mut [u8], offset: usize, value: u32) {
        data[offset..offset + 4].copy_from_slice(&value.to_le_bytes());
    }

    #[test]
    fn test_cfb_fat_preflight_accepts_difat_chain_and_zero_padding() {
        // 9 MiB needs more FAT sectors than the 109 header slots.
        let mut data = cfb_v3_with_stream(9 << 20);
        let first_difat = read_le_u32(&data, 68).unwrap();
        assert_ne!(first_difat, CFB_END_OF_CHAIN);
        assert!(cfb_fat_is_bounded(&data));

        // Some writers pad unused DIFAT slots with zeros instead of
        // FREESECT; cfb strips that padding and so must the preflight.
        let sector = (first_difat as usize + 1) * 512;
        let mut padded = 0;
        for slot in 0..127 {
            let offset = sector + slot * 4;
            if read_le_u32(&data, offset) == Some(CFB_FREE_SECTOR) {
                set_u32(&mut data, offset, 0);
                padded += 1;
            }
        }
        assert!(padded > 0);
        assert!(cfb::CompoundFile::open(std::io::Cursor::new(data.as_slice())).is_ok());
        assert!(cfb_fat_is_bounded(&data));
    }

    #[test]
    fn test_cfb_fat_preflight_rejects_repeated_or_out_of_range_fat_sectors() {
        let data = cfb_v3_with_stream(64 << 10);
        assert!(cfb_fat_is_bounded(&data));
        let fat_sector = read_le_u32(&data, CFB_HEADER_DIFAT_OFFSET).unwrap();

        let mut repeated = data.clone();
        set_u32(&mut repeated, 44, 2);
        set_u32(&mut repeated, CFB_HEADER_DIFAT_OFFSET + 4, fat_sector);
        assert!(!cfb_fat_is_bounded(&repeated));

        let mut out_of_range = data.clone();
        set_u32(&mut out_of_range, CFB_HEADER_DIFAT_OFFSET, 0x00FF_FFFF);
        assert!(!cfb_fat_is_bounded(&out_of_range));

        // A DIFAT chain that loops back to itself.
        let mut looped = data;
        let sectors = (looped.len() / 512 - 1) as u32;
        looped.resize(looped.len() + 512, 0xFF);
        set_u32(&mut looped, 68, sectors);
        set_u32(&mut looped, (sectors as usize + 1) * 512 + 127 * 4, sectors);
        assert!(!cfb_fat_is_bounded(&looped));
    }

    #[test]
    fn test_cfb_fat_preflight_leaves_non_cfb_input_to_the_parser() {
        assert!(cfb_fat_is_bounded(b"PK\x03\x04"));
        assert!(cfb_fat_is_bounded(&[0xD0, 0xCF, 0x11, 0xE0]));
    }

    #[test]
    fn test_cfb_name_key_folds_case_and_keeps_length() {
        assert_eq!(cfb_name_key("dir"), cfb_name_key("DIR"));
        assert_ne!(cfb_name_key("\u{df}"), cfb_name_key("SS"));
    }
}
