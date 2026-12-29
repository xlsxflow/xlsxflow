import { describe, it, expect } from 'vitest';
import { deflateRawSync } from 'zlib';
import { SheetWriter, SheetReader, SheetEditor, ZipStreamWriter, ZipRandomAccessParser, createBlobReader, streamToCsv, type ParseOptions } from '../src/index';

// Packages other programs write, and Excel opens, that differ from the usual layout
const toBytes = async (stream: ReadableStream<Uint8Array>) => new Uint8Array(await new Response(stream).arrayBuffer());
const open = (bytes: Uint8Array) => createBlobReader(new Blob([bytes as BlobPart]));

async function unzip(bytes: Uint8Array) {
  const zip = new ZipRandomAccessParser(open(bytes));
  await zip.parseCentralDirectory();
  const parts: Record<string, string> = {};
  for (const name of zip.getFiles()) parts[name] = await new Response(await zip.extractStream(name)).text();
  return parts;
}

async function zipped(parts: Record<string, string | Uint8Array>) {
  const zip = new ZipStreamWriter();
  const out = toBytes(zip.stream);
  for (const [name, body] of Object.entries(parts)) await zip.addFile(name, new Response(body as BodyInit).body!);
  await zip.close();
  return out;
}

async function rowsOf(bytes: Uint8Array, options?: ParseOptions) {
  const rows = [];
  for await (const row of await new SheetReader().parse(open(bytes), options)) rows.push(row);
  return rows;
}

const parts = async () => unzip(await toBytes(new SheetWriter().addSheet('Data', [['a', 1], ['b', 2]]).write()));
const renamed = async (rename: (name: string) => string) =>
  zipped(Object.fromEntries(Object.entries(await parts()).map(([name, body]) => [rename(name), body])));
const patched = async (name: string, change: (xml: string) => string) => {
  const all = await parts();
  return zipped({ ...all, [name]: change(all[name]) });
};
const SHEET = 'xl/worksheets/sheet1.xml';

describe('part names', () => {
  it('finds parts written with backslashes, a leading slash or percent-encoding', async () => {
    for (const rename of [(n: string) => n.replace(/\//g, '\\'), (n: string) => '/' + n, (n: string) => n.toUpperCase()]) {
      expect((await rowsOf(await renamed(rename))).map(r => r.cells)).toEqual([['a', 1], ['b', 2]]);
    }
    const all = await parts();
    const { [SHEET]: sheet, ...rest } = all;
    rest['xl/_rels/workbook.xml.rels'] = rest['xl/_rels/workbook.xml.rels'].replace('worksheets/sheet1.xml', 'worksheets/my%20sheet.xml');
    expect(await rowsOf(await zipped({ ...rest, 'xl/worksheets/my sheet.xml': sheet }))).toHaveLength(2);
  });

  // The edits were dropped without an error, since they were looked up by the relationship's spelling
  it('edits a sheet whose entry differs in case from its relationship', async () => {
    const source = await renamed(n => n.replace('sheet1.xml', 'Sheet1.xml').replace('styles.xml', 'Styles.xml'));
    const editor = new SheetEditor().setCells('Data', { B1: 42, C1: new Date(Date.UTC(2026, 0, 2)) }).insertRows('Data', 2);
    editor.appendSheet('Data', [['end']]);
    const out = await toBytes(editor.edit(open(source)));
    expect((await rowsOf(out)).map(r => [r.rowNumber, ...r.cells])).toEqual([[1, 'a', 42, '2026-01-02T00:00:00.000Z'], [3, 'b', 2], [4, 'end']]);
    const names = Object.keys(await unzip(out)).map(n => n.toLowerCase());
    expect(new Set(names).size).toBe(names.length);

    const removed = await unzip(await toBytes(new SheetEditor().addSheet('New', [[1]]).deleteSheet('Data').addSheet('New2', [[2]]).edit(open(await zipped({
      ...await unzip(await toBytes(new SheetWriter().addSheet('Data', [[1]]).addSheet('Keep', [[2]]).write())).then(p => {
        const { [SHEET]: s, ...others } = p;
        return { ...others, 'xl/worksheets/Sheet1.xml': s };
      }),
    })))));
    expect(removed['xl/workbook.xml']).not.toContain('"Data"');
    expect(removed['[Content_Types].xml'].match(/worksheets\/sheet1\.xml/gi) ?? []).toHaveLength(Object.keys(removed).filter(n => /sheet1\.xml$/i.test(n)).length);
  });
});

describe('workbook XML', () => {
  it('reads names holding ">" and skips commented-out sheets', async () => {
    const bytes = await patched('xl/workbook.xml', xml => xml.replace('name="Data"', 'name="A>B"').replace('<sheets>', '<sheets><!-- <sheet name="Old" sheetId="9" r:id="rId1"/> -->'));
    expect((await new SheetReader().readWorkbook(open(bytes))).sheets.map(s => s.name)).toEqual(['A>B']);
    expect(await rowsOf(bytes, { sheetName: 'A>B' })).toHaveLength(2);
    const edited = await toBytes(new SheetEditor().setCells('A>B', { A1: 'x' }).edit(open(bytes)));
    expect((await rowsOf(edited, { sheetName: 'A>B' }))[0].cells).toEqual(['x', 1]);
  });

  it('reads UTF-16 workbook parts, and writes them back as UTF-8', async () => {
    const utf16 = (xml: string) => new Uint8Array(new Uint16Array([0xfeff, ...Array.from({ length: xml.length }, (_, i) => xml.charCodeAt(i))]).buffer);
    const all = await parts();
    const bytes = await zipped({ ...all, 'xl/workbook.xml': utf16(all['xl/workbook.xml'].replace('UTF-8', 'UTF-16').replace('"Data"', '"Дані"')) });
    expect(await rowsOf(bytes, { sheetName: 'Дані' })).toHaveLength(2);
    const edited = await toBytes(new SheetEditor().setCells('Дані', { A1: 'x' }).edit(open(bytes)));
    expect((await unzip(edited))['xl/workbook.xml']).not.toContain('UTF-16');
    expect((await rowsOf(edited, { sheetName: 'Дані' }))[0].cells).toEqual(['x', 1]);
  });
});

describe('impossible values', () => {
  it('keeps a serial too large for a date as a number instead of failing the sheet', async () => {
    const bytes = await toBytes(new SheetWriter().addSheet('Data', [[{ value: 1e300, style: { numFmt: 'yyyy-mm-dd' } }, 'next']]).write());
    expect((await rowsOf(bytes))[0].cells).toEqual([1e300, 'next']);
  });

  it('rejects a row number no sheet can have, which would pad a CSV without end', async () => {
    const bytes = await patched(SHEET, xml => xml.replace('<row r="2"', '<row r="900000000000000"').replace('r="A2"', '').replace('r="B2"', ''));
    await expect(new SheetReader().parse(open(bytes)).then(streamToCsv)).rejects.toThrow(/Invalid row number 900000000000000/);
  });
});

describe('ZIP64', () => {
  // Every size and offset in 64-bit fields, as streaming writers do whatever the file's size
  const zip64 = (files: Record<string, string>, { extra = true, locator = true } = {}) => {
    const u = (n: number, size: 2 | 4 | 8) => {
      const b = Buffer.alloc(size);
      if (size === 8) b.writeBigUInt64LE(BigInt(n)); else b.writeUIntLE(n, 0, size);
      return b;
    };
    const table = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
    const crc = (b: Buffer) => (b.reduce((c, x) => table[(c ^ x) & 255] ^ (c >>> 8), 0xffffffff) ^ 0xffffffff) >>> 0;
    const local: Buffer[] = [], central: Buffer[] = [];
    let offset = 0;
    for (const [name, text] of Object.entries(files)) {
      const data = Buffer.from(text), packed = deflateRawSync(data), n = Buffer.from(name);
      const head = Buffer.concat([u(45, 2), u(0, 2), u(8, 2), u(0, 4), u(crc(data), 4), u(0xffffffff, 4), u(0xffffffff, 4), u(n.length, 2)]);
      const entry = Buffer.concat([u(0x04034b50, 4), head, u(20, 2), n, u(1, 2), u(16, 2), u(data.length, 8), u(packed.length, 8), packed]);
      const field = extra ? Buffer.concat([u(0x5455, 2), u(1, 2), Buffer.from([0]), u(1, 2), u(24, 2), u(data.length, 8), u(packed.length, 8), u(offset, 8)]) : Buffer.alloc(0);
      central.push(Buffer.concat([u(0x02014b50, 4), u(45, 2), head, u(field.length, 2), u(0, 2), u(0, 2), u(0, 2), u(0, 4), u(0xffffffff, 4), n, field]));
      local.push(entry);
      offset += entry.length;
    }
    const cd = Buffer.concat(central), count = central.length;
    const end64 = Buffer.concat([u(0x06064b50, 4), u(44, 8), u(45, 2), u(45, 2), u(0, 4), u(0, 4), u(count, 8), u(count, 8), u(cd.length, 8), u(offset, 8)]);
    const loc = locator ? Buffer.concat([u(0x07064b50, 4), u(0, 4), u(offset + cd.length, 8), u(1, 4)]) : Buffer.alloc(20);
    const end = Buffer.concat([u(0x06054b50, 4), u(0, 2), u(0, 2), u(0xffff, 2), u(0xffff, 2), u(0xffffffff, 4), u(0xffffffff, 4), u(0, 2)]);
    return new Uint8Array(Buffer.concat([...local, cd, end64, loc, end]));
  };

  it('reads and edits ZIP64 workbooks', async () => {
    const bytes = zip64(await parts());
    expect((await rowsOf(bytes)).map(r => r.cells)).toEqual([['a', 1], ['b', 2]]);
    expect((await rowsOf(await toBytes(new SheetEditor().setCells('Data', { A1: 'x' }).edit(open(bytes)))))[0].cells).toEqual(['x', 1]);
  });

  it('rejects ZIP64 archives with missing records', async () => {
    await expect(rowsOf(zip64(await parts(), { extra: false }))).rejects.toThrow(/ZIP64 sizes of .* are missing/);
    await expect(rowsOf(zip64(await parts(), { locator: false }))).rejects.toThrow(/ZIP64 end record is missing/);
  });
});
