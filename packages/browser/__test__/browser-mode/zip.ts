/**
 * Minimal ZIP reader and writer for the browser lane, which has no `node:zlib`.
 * Entries are copied with their compressed bytes; only replaced entries are
 * written uncompressed.
 */

/** One archive entry with its stored bytes. */
export interface ZipEntry {
  name: string;
  method: number;
  crc: number;
  size: number;
  data: Uint8Array;
}

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, index) => {
  let value = index;

  for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb8_8320 ^ (value >>> 1) : value >>> 1;

  return value >>> 0;
});

function crc32(data: Uint8Array): number {
  let crc = 0xffff_ffff;

  for (const byte of data) crc = (CRC_TABLE[(crc ^ byte) & 0xff] ?? 0) ^ (crc >>> 8);

  return (crc ^ 0xffff_ffff) >>> 0;
}

/** Return the entries of `archive` in central directory order. */
export function readZip(archive: Uint8Array): ZipEntry[] {
  const view = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
  let end = archive.length - 22;

  while (end >= 0 && view.getUint32(end, true) !== 0x0605_4b50) end--;

  if (end < 0) throw new Error('no end of central directory record');

  const count = view.getUint16(end + 10, true);
  let offset = view.getUint32(end + 16, true);
  const decoder = new TextDecoder();
  const entries: ZipEntry[] = [];

  for (let index = 0; index < count; index++) {
    const method = view.getUint16(offset + 10, true);
    const crc = view.getUint32(offset + 16, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const size = view.getUint32(offset + 24, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const local = view.getUint32(offset + 42, true);
    const name = decoder.decode(archive.subarray(offset + 46, offset + 46 + nameLength));

    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);

    entries.push({ name, method, crc, size, data: archive.slice(start, start + compressedSize) });
    offset += 46 + nameLength + extraLength + commentLength;
  }

  return entries;
}

/** Return an entry that stores `text` uncompressed. */
export function storedEntry(name: string, text: string): ZipEntry {
  const data = new TextEncoder().encode(text);

  return { name, method: 0, crc: crc32(data), size: data.length, data };
}

/** Return an archive of `entries`. */
export function writeZip(entries: readonly ZipEntry[]): Uint8Array {
  const encoder = new TextEncoder();
  const locals: Uint8Array[] = [];
  const centrals: Uint8Array[] = [];
  let offset = 0;

  for (const entry of entries) {
    const name = encoder.encode(entry.name);
    const local = new Uint8Array(30 + name.length);
    const central = new Uint8Array(46 + name.length);
    const localView = new DataView(local.buffer);
    const centralView = new DataView(central.buffer);

    localView.setUint32(0, 0x0403_4b50, true);
    localView.setUint16(4, 20, true);
    localView.setUint16(8, entry.method, true);
    localView.setUint32(14, entry.crc, true);
    localView.setUint32(18, entry.data.length, true);
    localView.setUint32(22, entry.size, true);
    localView.setUint16(26, name.length, true);
    local.set(name, 30);

    centralView.setUint32(0, 0x0201_4b50, true);
    centralView.setUint16(4, 20, true);
    centralView.setUint16(6, 20, true);
    centralView.setUint16(10, entry.method, true);
    centralView.setUint32(16, entry.crc, true);
    centralView.setUint32(20, entry.data.length, true);
    centralView.setUint32(24, entry.size, true);
    centralView.setUint16(28, name.length, true);
    centralView.setUint32(42, offset, true);
    central.set(name, 46);

    locals.push(local, entry.data);
    centrals.push(central);
    offset += local.length + entry.data.length;
  }

  const directorySize = centrals.reduce((total, central) => total + central.length, 0);
  const end = new Uint8Array(22);
  const endView = new DataView(end.buffer);

  endView.setUint32(0, 0x0605_4b50, true);
  endView.setUint16(8, entries.length, true);
  endView.setUint16(10, entries.length, true);
  endView.setUint32(12, directorySize, true);
  endView.setUint32(16, offset, true);

  const parts = [...locals, ...centrals, end];
  const archive = new Uint8Array(offset + directorySize + end.length);
  let position = 0;

  for (const part of parts) {
    archive.set(part, position);
    position += part.length;
  }

  return archive;
}
