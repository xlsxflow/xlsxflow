import { describe, it, expect } from 'vitest';
import { SheetWriter, SheetReader, SheetEditor, ZipStreamWriter, ZipRandomAccessParser, createBlobReader } from '../src/index';

// Cases found by opening the files in desktop Excel, which refused each of them or read other values
const toBytes = async (stream: ReadableStream<Uint8Array>) => new Uint8Array(await new Response(stream).arrayBuffer());
const open = (bytes: Uint8Array) => createBlobReader(new Blob([bytes as BlobPart]));
const SHEET = 'xl/worksheets/sheet1.xml';

async function unzip(bytes: Uint8Array) {
  const zip = new ZipRandomAccessParser(open(bytes));
  await zip.parseCentralDirectory();
  const parts: Record<string, string> = {};
  for (const name of zip.getFiles()) parts[name] = await new Response(await zip.extractStream(name)).text();
  return parts;
}
async function changed(bytes: Uint8Array, name: string, change: (xml: string) => string) {
  const zip = new ZipStreamWriter();
  const out = toBytes(zip.stream);
  for (const [part, xml] of Object.entries(await unzip(bytes))) await zip.addFile(part, new Response(part === name ? change(xml) : xml).body!);
  await zip.close();
  return out;
}
async function rowsOf(bytes: Uint8Array) {
  const rows = [];
  for await (const row of await new SheetReader().parse(open(bytes))) rows.push(row.cells);
  return rows;
}
const columns = async (bytes: Uint8Array) => [...(await unzip(bytes))['xl/tables/table1.xml'].matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map(m => m[1]);
const table = (header: string[]) => toBytes(new SheetWriter()
  .addSheet('Data', [header, header.map((_, i) => i)], { tables: [{ ref: `A1:${'ABCDEF'[header.length - 1]}2`, name: 'T' }] }).write());

describe('table headers', () => {
  it('writes line breaks and literal escapes in column names as Excel does', async () => {
    const bytes = await table(['Unit\nprice', '_x0041_', 'a & "b"']);
    expect(await columns(bytes)).toEqual(['Unit_x000a_price', '_x005F_x0041_', 'a &amp; &quot;b&quot;']);
    expect((await rowsOf(bytes))[0]).toEqual(['Unit\nprice', '_x0041_', 'a & "b"']);
  });

  it('writes headers that are numbers, dates, logical values or formulas as text', async () => {
    const header = [2026, new Date('2026-01-02'), true, { value: 'Total', formula: '"Total"' }, { value: 5, style: { font: { bold: true } } }];
    const bytes = await toBytes(new SheetWriter().addSheet('Data', [header, [1, 2, 3, 4, 5]], { tables: [{ ref: '$A$1:$E$2', name: 'T' }] }).write());
    expect(await columns(bytes)).toEqual(['2026', '2026-01-02', 'TRUE', 'Total', '5']);
    expect(await rowsOf(bytes)).toEqual([['2026', '2026-01-02', 'TRUE', 'Total', '5'], [1, 2, 3, 4, 5]]);
    expect((await unzip(bytes))[SHEET]).toMatch(/<c r="E1"[^>]* s="\d+"/);
  });

  it('SheetEditor renames columns whose header cells are set', async () => {
    const edited = await toBytes(new SheetEditor()
      .setCells('Data', { A1: 'New\nname', B1: null, C1: { value: 2026, style: { font: { bold: true } } }, D1: 'e', A2: 7 })
      .edit(open(await table(['a', 'b', 'c', 'd', 'E']))));
    expect(await columns(edited)).toEqual(['New_x000a_name', 'Column2', '2026', 'e2', 'E']);
    expect(await rowsOf(edited)).toEqual([['New\nname', 'Column2', '2026', 'e2', 'E'], [7, 1, 2, 3, 4]]);
  });

  it('SheetEditor leaves a header alone when only its style changes, and finds one that moved', async () => {
    const source = await table(['a', 'b']);
    expect(await columns(await toBytes(new SheetEditor().setCells('Data', { A1: { style: { font: { bold: true } } } }).edit(open(source))))).toEqual(['a', 'b']);
    const moved = await toBytes(new SheetEditor().insertRows('Data', 1, 2).setCells('Data', { A3: 'x' }).edit(open(source)));
    expect(await columns(moved)).toEqual(['x', 'b']);
    expect((await rowsOf(moved))[0]).toEqual(['x', 'b']);
  });
});

describe('SheetEditor', () => {
  it('writes dates as the 1904 date system counts them', async () => {
    const day = new Date('2026-03-04');
    const source = await changed(await toBytes(new SheetWriter().addSheet('Data', [[1]]).write()), 'xl/workbook.xml',
      xml => xml.replace(/<workbookPr[^>]*\/>|(?=<bookViews|<sheets)/, '<workbookPr date1904="1"/>'));
    const edited = await toBytes(new SheetEditor().setCells('Data', { A1: day }).appendSheet('Data', [[day]]).edit(open(source)));
    expect(await rowsOf(edited)).toEqual([[day.toISOString()], [day.toISOString()]]);
  });

  it('moves formula thresholds of colour scales with their cells', async () => {
    const source = await changed(await toBytes(new SheetWriter().addSheet('Data', [[1], [2]]).write()), SHEET, xml => xml.replace('</sheetData>',
      '</sheetData><conditionalFormatting sqref="A1:A2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="num" val="5"/><cfvo type="formula" val="$A$2"/>' +
      '<color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>'));
    const edited = await toBytes(new SheetEditor().insertRows('Data', 1, 5).edit(open(source)));
    expect((await unzip(edited))[SHEET]).toContain('<cfvo type="num" val="5"/><cfvo type="formula" val="$A$7"/>');
  });
});
