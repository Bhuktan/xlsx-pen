import { describe, expect, it } from 'vitest';
import { zipArchive } from '../zip-archive.js';
import { unzip } from './unzip.js';

const date = new Date('2026-12-06T10:20:30Z');
const entry = (name: string, text: string) => ({ name, data: Buffer.from(text, 'utf8') });

describe('zipArchive', () => {
  it('writes entries that read back byte for byte, in the given order', () => {
    const big = 'line of text\n'.repeat(10_000);
    const zip = zipArchive(
      [entry('a.txt', 'hello'), entry('dir/b.xml', big), entry('empty', '')],
      date,
    );
    expect(zip.subarray(0, 2).toString()).toBe('PK');
    const parts = unzip(zip);
    expect([...parts.keys()]).toEqual(['a.txt', 'dir/b.xml', 'empty']);
    expect(parts.get('a.txt')!.toString()).toBe('hello');
    expect(parts.get('dir/b.xml')!.toString()).toBe(big);
    expect(parts.get('empty')!.length).toBe(0);
    expect(zip.length).toBeLessThan(big.length / 10); // really deflated
  });

  it('gives the same bytes for the same entries and date', () => {
    const entries = [entry('a.txt', 'one'), entry('b.txt', 'two')];
    expect(zipArchive(entries, date).equals(zipArchive(entries, new Date(date)))).toBe(true);
    expect(
      zipArchive(entries, date).equals(zipArchive(entries, new Date('2026-12-07T10:20:30Z'))),
    ).toBe(false);
  });

  it('stores the date as MS-DOS time and date fields in UTC', () => {
    const zip = zipArchive([entry('a', 'x')], date);
    const time = zip.readUInt16LE(10);
    const day = zip.readUInt16LE(12);
    expect([time >> 11, (time >> 5) & 63, (time & 31) * 2]).toEqual([10, 20, 30]);
    expect([(day >> 9) + 1980, (day >> 5) & 15, day & 31]).toEqual([2026, 12, 6]);
  });

  it('marks a name that is not plain ASCII as UTF-8', () => {
    const zip = zipArchive([entry('a.txt', 'x'), entry('हिंदी.txt', 'y')], date);
    expect(zip.readUInt16LE(6)).toBe(0);
    const second = zip.indexOf(Buffer.from([0x50, 0x4b, 0x03, 0x04]), 4);
    expect(zip.readUInt16LE(second + 6)).toBe(0x0800);
    expect([...unzip(zip).keys()]).toEqual(['a.txt', 'हिंदी.txt']);
  });

  it('refuses bad or repeated names, an invalid date and too many entries', () => {
    expect(() => zipArchive([entry('', 'x')], date)).toThrow(/bad entry name/);
    expect(() => zipArchive([entry('/abs', 'x')], date)).toThrow(/bad entry name/);
    expect(() => zipArchive([entry('a\\b', 'x')], date)).toThrow(/bad entry name/);
    expect(() => zipArchive([entry('a', 'x'), entry('a', 'y')], date)).toThrow(/repeated/);
    expect(() => zipArchive([entry('a', 'x')], new Date('nope'))).toThrow(/valid date/);
    const many = Array.from({ length: 65_535 }, (_, i) => ({
      name: `f${i}`,
      data: Buffer.alloc(0),
    }));
    expect(() => zipArchive(many, date)).toThrow(/zip64/);
  });
});
