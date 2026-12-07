import { crc32, inflateRawSync } from 'node:zlib';

/**
 * Test helper: reads a zip through its central directory and checks every record against its
 * local header and CRC, so the tests see the parts exactly as a reader would.
 */
export function unzip(zip: Buffer): Map<string, Buffer> {
  const end = zip.length - 22;
  if (zip.readUInt32LE(end) !== 0x06054b50) throw new Error('no end record');
  const count = zip.readUInt16LE(end + 10);
  if (zip.readUInt16LE(end + 8) !== count) throw new Error('the two entry counts differ');
  let at = zip.readUInt32LE(end + 16);
  if (at + zip.readUInt32LE(end + 12) !== end)
    throw new Error('directory does not end at the end record');
  const parts = new Map<string, Buffer>();
  for (let i = 0; i < count; i += 1) {
    if (zip.readUInt32LE(at) !== 0x02014b50) throw new Error(`bad central header ${i}`);
    const crc = zip.readUInt32LE(at + 16);
    const size = zip.readUInt32LE(at + 20);
    const nameLength = zip.readUInt16LE(at + 28);
    const local = zip.readUInt32LE(at + 42);
    const name = zip.subarray(at + 46, at + 46 + nameLength).toString('utf8');
    if (zip.readUInt32LE(local) !== 0x04034b50) throw new Error(`bad local header for ${name}`);
    const localName = zip.subarray(local + 30, local + 30 + zip.readUInt16LE(local + 26));
    if (
      zip.readUInt32LE(local + 14) !== crc ||
      zip.readUInt32LE(local + 18) !== size ||
      zip.readUInt32LE(local + 22) !== zip.readUInt32LE(at + 24) ||
      zip.readUInt16LE(local + 6) !== zip.readUInt16LE(at + 8) ||
      zip.readUInt16LE(local + 8) !== 8 ||
      zip.readUInt16LE(at + 10) !== 8 ||
      localName.toString('utf8') !== name
    ) {
      throw new Error(`local and central records differ for ${name}`);
    }
    const start = local + 30 + zip.readUInt16LE(local + 26) + zip.readUInt16LE(local + 28);
    const data = inflateRawSync(zip.subarray(start, start + size));
    if (data.length !== zip.readUInt32LE(at + 24) || crc32(data) !== crc)
      throw new Error(`bad data for ${name}`);
    parts.set(name, data);
    at += 46 + nameLength + zip.readUInt16LE(at + 30) + zip.readUInt16LE(at + 32);
  }
  return parts;
}
