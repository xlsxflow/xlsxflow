import { describe, it, expect } from 'vitest';
import { readFileSync } from 'fs';
import path from 'path';
import { SheetReader, SheetEditor, ZipStreamWriter, ZipRandomAccessParser, createBlobReader } from '../src/index';

// One workbook saved by desktop Excel as .xlsb and as .xlsx
const load = (ext: string) => new Uint8Array(readFileSync(path.join(__dirname, 'fixtures', `excel-made-dense.${ext}`)));
const open = (bytes: Uint8Array) => createBlobReader(new Blob([bytes as BlobPart]));
const toBytes = async (s: ReadableStream<Uint8Array>) => new Uint8Array(await new Response(s).arrayBuffer());

async function dump(bytes: Uint8Array) {
  const reader = new SheetReader();
  const workbook = await reader.readWorkbook(open(bytes));
  const sheets = [];
  for (const { name } of workbook.sheets) {
    const result = await reader.parse(open(bytes), { sheetName: name, styles: true, formatted: true, errors: true });
    const rows = [];
    for await (const row of result) rows.push(row);
    const { dataValidations, ...meta } = await result.getMetadata();
    sheets.push({ rows, meta, dataValidations, comments: await result.getComments(), images: await result.getImages() });
  }
  return { workbook, sheets };
}

// The .xlsb with one part changed
async function changed(name: string, change: (part: Uint8Array) => Uint8Array) {
  const zip = new ZipRandomAccessParser(open(load('xlsb')));
  await zip.parseCentralDirectory();
  const out = new ZipStreamWriter();
  const done = toBytes(out.stream);
  for (const file of zip.getFiles()) {
    const part = await toBytes(await zip.extractStream(file));
    await out.addFile(file, new Response((file === name ? change(part) : part) as BodyInit).body!);
  }
  await out.close();
  return done;
}

describe('.xlsb', () => {
  it('reads the same cells, styles, metadata, notes and pictures as the .xlsx', async () => {
    const xlsb = await dump(load('xlsb')), xlsx = await dump(load('xlsx'));
    expect(xlsb.sheets[0].rows.length).toBeGreaterThan(5);
    expect(xlsb.workbook.sheets).toEqual(xlsx.workbook.sheets);
    // Names holding a formula are left out, as with .xls
    expect(xlsb.workbook.definedNames).toEqual(xlsx.workbook.definedNames.filter(n => n.name !== 'Calc'));
    xlsb.sheets.forEach((sheet, i) => {
      const { dataValidations, ...expected } = xlsx.sheets[i];
      expect(sheet.dataValidations).toBeUndefined();
      expect(sheet).toEqual({ ...expected, dataValidations: undefined });
    });
  });

  it('rejects a sheet cut off inside a record or between records', async () => {
    const sheet = 'xl/worksheets/sheet1.bin';
    for (const end of [-1, -2, -40, 200]) {
      await expect(changed(sheet, part => part.slice(0, end)).then(dump), String(end)).rejects.toThrow(/cut off|cut short|ends inside a record/);
    }
  });

  it('is refused by SheetEditor, as .ods is, instead of giving back a broken file', async () => {
    const ods = new Uint8Array(readFileSync(path.join(__dirname, 'fixtures', 'excel-made.ods')));
    for (const file of [load('xlsb'), ods]) {
      await expect(toBytes(new SheetEditor().addSheet('New', [[1]]).edit(open(file)))).rejects.toThrow(/edits \.xlsx and \.xlsm files only/);
    }
  });
});
