import { crc32, deflateRawSync } from 'node:zlib';

export interface ZipEntry {
  /** Path inside the archive, with forward slashes, for example `xl/workbook.xml`. */
  name: string;
  data: Buffer;
}

const LOCAL_HEADER = 0x04034b50;
const CENTRAL_HEADER = 0x02014b50;
const END_OF_CENTRAL_DIRECTORY = 0x06054b50;
const VERSION = 20; // 2.0: deflate
const METHOD_DEFLATE = 8;
const FLAG_UTF8_NAME = 0x0800;
const MAX_ENTRIES = 0xffff;
const MAX_32 = 0xffffffff;

/** MS-DOS time and date fields, from the UTC parts of the date so the bytes do not depend on the machine. */
function dosDateTime(date: Date): { time: number; date: number } {
  const year = Math.min(Math.max(date.getUTCFullYear(), 1980), 2107);
  return {
    time: (date.getUTCHours() << 11) | (date.getUTCMinutes() << 5) | (date.getUTCSeconds() >> 1),
    date: ((year - 1980) << 9) | ((date.getUTCMonth() + 1) << 5) | date.getUTCDate(),
  };
}

/**
 * A zip archive in memory: every entry deflated, sizes in the local headers (no data descriptors),
 * then the central directory and the end record. The same entries and date give the same bytes.
 */
export function zipArchive(entries: readonly ZipEntry[], modified: Date): Buffer {
  if (Number.isNaN(modified.getTime()))
    throw new RangeError('zip: the modified date is not a valid date');
  // shortcut: no zip64, add it when one export reaches 4 GiB or 65,535 parts
  // 0xFFFF in the count field means "see the zip64 record", so 65,535 itself is too many.
  if (entries.length >= MAX_ENTRIES) throw new RangeError('zip: 65,535 or more entries need zip64');
  const stamp = dosDateTime(modified);
  const seen = new Set<string>();
  const chunks: Buffer[] = [];
  const central: Buffer[] = [];
  let offset = 0;

  for (const entry of entries) {
    if (!entry.name || entry.name.startsWith('/') || entry.name.includes('\\')) {
      throw new RangeError(`zip: bad entry name "${entry.name}"`);
    }
    if (seen.has(entry.name)) throw new RangeError(`zip: entry "${entry.name}" is repeated`);
    seen.add(entry.name);
    const name = Buffer.from(entry.name, 'utf8');
    if (name.length > 0xffff) throw new RangeError('zip: entry name is too long');
    const flags = name.length === entry.name.length ? 0 : FLAG_UTF8_NAME;
    const compressed = deflateRawSync(entry.data);
    const crc = crc32(entry.data);
    if (entry.data.length >= MAX_32 || compressed.length >= MAX_32 || offset >= MAX_32) {
      throw new RangeError('zip: an archive above 4 GiB needs zip64');
    }

    const local = Buffer.alloc(30);
    local.writeUInt32LE(LOCAL_HEADER, 0);
    local.writeUInt16LE(VERSION, 4);
    local.writeUInt16LE(flags, 6);
    local.writeUInt16LE(METHOD_DEFLATE, 8);
    local.writeUInt16LE(stamp.time, 10);
    local.writeUInt16LE(stamp.date, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(compressed.length, 18);
    local.writeUInt32LE(entry.data.length, 22);
    local.writeUInt16LE(name.length, 26);
    local.writeUInt16LE(0, 28); // extra field length

    const header = Buffer.alloc(46);
    header.writeUInt32LE(CENTRAL_HEADER, 0);
    header.writeUInt16LE(VERSION, 4); // made by: MS-DOS, 2.0
    header.writeUInt16LE(VERSION, 6);
    header.writeUInt16LE(flags, 8);
    header.writeUInt16LE(METHOD_DEFLATE, 10);
    header.writeUInt16LE(stamp.time, 12);
    header.writeUInt16LE(stamp.date, 14);
    header.writeUInt32LE(crc, 16);
    header.writeUInt32LE(compressed.length, 20);
    header.writeUInt32LE(entry.data.length, 24);
    header.writeUInt16LE(name.length, 28);
    // 30 extra length, 32 comment length, 34 disk, 36 internal and 38 external attributes stay 0.
    header.writeUInt32LE(offset, 42);

    chunks.push(local, name, compressed);
    central.push(header, name);
    offset += local.length + name.length + compressed.length;
  }

  const directory = Buffer.concat(central);
  if (offset + directory.length >= MAX_32)
    throw new RangeError('zip: an archive above 4 GiB needs zip64');
  const end = Buffer.alloc(22);
  end.writeUInt32LE(END_OF_CENTRAL_DIRECTORY, 0);
  // 4 this disk and 6 the directory's disk stay 0.
  end.writeUInt16LE(entries.length, 8);
  end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  // 20 comment length stays 0.
  return Buffer.concat([...chunks, directory, end]);
}
