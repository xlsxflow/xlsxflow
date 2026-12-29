import { RandomAccessReader } from './random-access';
import { ZipRandomAccessParser } from './zip-random-access';
import { Row, SheetOptions, CellValue, CellStyle } from './types';
import { ZipStreamWriter } from './zip-stream-writer';
import { StylePatcher } from './style-patcher';
import {
  AxisMap, createShiftTransform, mapComments, mapVml, mapDrawing, mapTable, renameTableColumns, mapChart, mapPivotCache, mapPivotTable, mapDefinedNames,
  type ShiftOp, type ShiftMaps,
} from './sheet-shift';
import {
  readXmlText, resolveWorkbookParts, partRelationships, recalcOnOpen, attr, dirOf, relsPathOf, validateSheetName,
  colIndex, colLetter, dateToSerial, usesDate1904, MAX_ROWS, MAX_COLUMNS, checkCellText, encodeXString, shiftFormula, escapeXml, unescapeXml, escapeRe, xmlElements, type WorkbookParts } from './utils';

// A new cell value; null clears it. The object form sets a formula (leading "=" optional) or a value,
// and can change the cell's style: only the style properties given change. With neither `value` nor
// `formula`, the cell keeps its content.
export type CellEdit = CellValue | { value?: CellValue; formula?: string; style?: CellStyle };
type EditedRows = Map<number, Map<number, CellEdit>>;

const KEEP = Symbol('keep');
function contentOf(edit: CellEdit): CellValue | { formula: string } | typeof KEEP {
  if (edit === null || typeof edit !== 'object' || edit instanceof Date) return edit ?? null;
  if (edit.formula !== undefined) return { formula: edit.formula };
  return 'value' in edit ? edit.value ?? null : KEEP;
}
const styleOf = (edit: CellEdit) =>
  edit !== null && typeof edit === 'object' && !(edit instanceof Date) ? edit.style : undefined;


// The cell XML for an edit; `attrs` keeps the existing cell's style (s=...) and other attributes
function editedCell(p: string, ref: string, attrs: string, edit: CellValue | { formula: string }, date1904: boolean): string {
  if (edit === null || edit === undefined) return `<${p}c r="${ref}"${attrs}/>`;
  if (typeof edit === 'number') {
    return isFinite(edit) ? `<${p}c r="${ref}"${attrs}><${p}v>${edit}</${p}v></${p}c>` : `<${p}c r="${ref}"${attrs} t="e"><${p}v>#NUM!</${p}v></${p}c>`;
  }
  if (typeof edit === 'boolean') return `<${p}c r="${ref}"${attrs} t="b"><${p}v>${edit ? 1 : 0}</${p}v></${p}c>`;
  if (edit instanceof Date) {
    if (isNaN(edit.getTime())) throw new Error(`Invalid Date for cell ${ref}`);
    return `<${p}c r="${ref}"${attrs}><${p}v>${dateToSerial(edit, date1904)}</${p}v></${p}c>`;
  }
  if (typeof edit === 'object') return `<${p}c r="${ref}"${attrs}><${p}f>${escapeXml(edit.formula.replace(/^=/, ''))}</${p}f></${p}c>`;
  const text = escapeXml(encodeXString(checkCellText(edit, ref)));
  const t = /^\s|\s$/.test(edit) ? `<${p}t xml:space="preserve">${text}</${p}t>` : `<${p}t>${text}</${p}t>`;
  return `<${p}c r="${ref}"${attrs} t="inlineStr"><${p}is>${t}</${p}is></${p}c>`;
}

// The cells of new rows (a new sheet, or rows appended to one) as edits, rows numbered from 1
function rowsToEdits(name: string, rows: Row[]): EditedRows {
  const edits: EditedRows = new Map();
  rows.forEach((row, ri) => {
    const cells = new Map<number, CellEdit>();
    row.forEach((cell, ci) => {
      if (cell === null || cell === undefined) return;
      if (typeof cell !== 'object' || cell instanceof Date) {
        cells.set(ci, cell);
        return;
      }
      if (cell.hyperlink !== undefined || cell.comment !== undefined) {
        throw new Error(`Sheet "${name}": SheetEditor does not write hyperlinks or notes in new rows; use SheetWriter.`);
      }
      // Rich text is written as plain text here
      const value = cell.richText && cell.value == null ? cell.richText.map(r => r.text).join('') : cell.value;
      cells.set(ci, { value, formula: cell.formula, style: cell.style });
    });
    if (cells.size) edits.set(ri + 1, cells);
  });
  return edits;
}

const WORKSHEET_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const WORKSHEET_CONTENT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';

// An element in the shape of a regex match: [whole, attributes, body], body undefined when self-closing
const asMatch = (el: { whole: string; attrs: string; body: string }) =>
  [el.whole, el.attrs, el.whole.endsWith('/>') ? undefined : el.body] as unknown as RegExpMatchArray;

export class SheetEditor {
  private appends = new Map<string, Row[][]>();
  private cellEdits = new Map<string, EditedRows>();
  private additions = new Map<string, Row[]>();
  private deletions = new Set<string>();
  private shiftOps = new Map<string, { rows: ShiftOp[]; cols: ShiftOp[] }>();

  // Appends `rows` after the last existing row of sheet `sheetName`. Cells take values, formulas and
  // styles, as in addSheet. Called again for the same sheet, the rows go after the earlier ones.
  appendSheet(sheetName: string, rows: Row[], _options: SheetOptions = {}): this {
    let batches = this.appends.get(sheetName);
    if (!batches) this.appends.set(sheetName, batches = []);
    batches.push(rows);
    return this;
  }

  // Sets cells of an existing sheet by address, e.g. { B2: 42, C2: { formula: 'B2*2' } }. A cell
  // keeps its style, so a date written over a date-formatted cell shows as a date. Formulas are
  // recalculated when Excel opens the file.
  setCells(sheetName: string, cells: Record<string, CellEdit>): this {
    let rows = this.cellEdits.get(sheetName);
    if (!rows) this.cellEdits.set(sheetName, rows = new Map());
    for (const [ref, edit] of Object.entries(cells)) {
      const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref);
      const r = m ? parseInt(m[2], 10) : 0;
      if (!m || r < 1 || r > MAX_ROWS || colIndex(m[1]) >= MAX_COLUMNS) throw new Error(`Invalid cell reference "${ref}".`);
      if (!rows.has(r)) rows.set(r, new Map());
      rows.get(r)!.set(colIndex(m[1]), edit);
    }
    return this;
  }

  // Adds a sheet after the existing ones. Cells take values, formulas and styles; for hyperlinks,
  // notes and sheet options, write the workbook with SheetWriter.
  addSheet(sheetName: string, rows: Row[]): this {
    validateSheetName(sheetName, this.additions.keys());
    this.additions.set(sheetName, rows);
    return this;
  }

  // Removes a sheet. Names scoped to it go; other defined names that point at it become #REF!.
  // Formulas in other sheets that point at it are not rewritten.
  deleteSheet(sheetName: string): this {
    this.deletions.add(sheetName);
    return this;
  }

  // Inserts `count` empty rows before row `at`. Everything below moves down, and every reference to
  // the moved rows follows them: formulas on any sheet, defined names, merges, conditional formats,
  // validations, hyperlinks, tables, pictures, notes, sparklines, chart series and pivot sources. A
  // range that spans row `at` grows. setCells addresses count after the rows have moved.
  insertRows(sheetName: string, at: number, count = 1): this {
    return this.shiftOp(sheetName, 'rows', at, count, true);
  }

  // Deletes rows start..start+count-1. References to the deleted cells become #REF!, as in Excel, and
  // ranges that covered them shrink.
  deleteRows(sheetName: string, start: number, count = 1): this {
    return this.shiftOp(sheetName, 'rows', start, count, false);
  }

  // Inserts `count` empty columns before column `at` ('C' or 3), like insertRows. Inserting inside a
  // table adds table columns named Column1, Column2...
  insertColumns(sheetName: string, at: number | string, count = 1): this {
    return this.shiftOp(sheetName, 'cols', typeof at === 'string' ? colIndex(at) + 1 : at, count, true);
  }

  // Deletes columns start..start+count-1 ('C' or 3), like deleteRows
  deleteColumns(sheetName: string, start: number | string, count = 1): this {
    return this.shiftOp(sheetName, 'cols', typeof start === 'string' ? colIndex(start) + 1 : start, count, false);
  }

  private shiftOp(sheetName: string, axis: 'rows' | 'cols', at: number, count: number, insert: boolean): this {
    const max = axis === 'rows' ? MAX_ROWS : MAX_COLUMNS;
    if (!Number.isInteger(at) || at < 1 || at > max || !Number.isInteger(count) || count < 1) {
      throw new Error(`Invalid ${axis === 'rows' ? 'rows' : 'columns'}: start ${at}, count ${count}.`);
    }
    let ops = this.shiftOps.get(sheetName);
    if (!ops) this.shiftOps.set(sheetName, ops = { rows: [], cols: [] });
    ops[axis].push({ at, count, insert });
    return this;
  }

  // maxUncompressedBytes caps each part as the reader's option does: parts read whole default to 1 GiB,
  // streamed worksheets are only capped when it is set
  edit(reader: RandomAccessReader, options?: { maxUncompressedBytes?: number }): ReadableStream<Uint8Array> {
    const zipIn = new ZipRandomAccessParser(reader);
    // Inflating is capped at each entry's stated size, so checking the stated size bounds the real one
    const checkSize = (name: string, max: number) => {
      const size = zipIn.getRecord(name).uncompressedSize;
      if (size > max) throw new Error(`Security Error: ${name} is ${size} bytes uncompressed, over the limit of ${max}.`);
    };
    const zipOut = new ZipStreamWriter();

    (async () => {
      try {
        await zipIn.parseCentralDirectory();

        // Resolve sheet paths up front via random access, independent of entry order.
        const readText = async (name: string) => {
          if (!zipIn.has(name)) return '';
          checkSize(name, options?.maxUncompressedBytes ?? 1024 ** 3);
          return readXmlText(await zipIn.extractStream(name));
        };
        const parts = await resolveWorkbookParts(readText, zipIn.nameOf);
        if (!/<(?:\w+:)?workbook\b/.test(parts.workbookXml)) {
          throw new Error('SheetEditor edits .xlsx and .xlsm files only: this one has no XML workbook part (an .xlsb or .ods file?).');
        }
        const date1904 = usesDate1904(parts.workbookXml);
        // Parts rewritten whole, read back by later steps
        const overlay = new Map<string, string>();
        const read = async (path: string) => overlay.get(path) ?? readText(path);
        const written = new Set<string>();
        const pathOf = (sheetName: string) => {
          if (this.deletions.has(sheetName)) throw new Error(`Sheet "${sheetName}" is being deleted.`);
          const path = parts.sheets.get(sheetName);
          if (!path || !zipIn.has(path)) throw new Error(`Sheet "${sheetName}" not found in workbook.`);
          return path;
        };

        const appendByPath = new Map<string, EditedRows>();
        for (const [sheetName, batches] of this.appends) appendByPath.set(pathOf(sheetName), rowsToEdits(sheetName, batches.flat()));
        const editsByPath = new Map<string, EditedRows>();
        for (const [sheetName, rows] of this.cellEdits) editsByPath.set(pathOf(sheetName), rows);

        for (const sheetName of this.deletions) await removeSheet(sheetName, parts, read, overlay, written);
        const added = new Map<string, EditedRows>();
        for (const [sheetName, rows] of this.additions) {
          const free = (path: string) => !zipIn.has(path) && !added.has(path);
          added.set(await insertSheet(sheetName, parts, read, overlay, free), rowsToEdits(sheetName, rows));
        }

        // Moving rows: every sheet's formulas may point at them, so all sheets stream through a
        // transform; the parts tied to a sheet's rows and the workbook's names are rewritten whole
        const rowMaps: ShiftMaps = new Map();
        for (const [sheetName, ops] of this.shiftOps) {
          pathOf(sheetName);
          rowMaps.set(sheetName.toLowerCase(), {
            rows: ops.rows.length ? new AxisMap(ops.rows) : undefined,
            cols: ops.cols.length ? new AxisMap(ops.cols) : undefined,
          });
        }
        const shiftByPath = new Map<string, string>();
        if (rowMaps.size) {
          const update = async (path: string, change: (xml: string) => string) => {
            if (!zipIn.has(path) || written.has(path)) return;
            const xml = await read(path);
            const changed = change(xml);
            if (changed !== xml) overlay.set(path, changed);
          };
          await update(parts.workbookPath, wb => mapDefinedNames(wb, rowMaps));
          for (const [sheetName, path] of parts.sheets) {
            if (this.deletions.has(sheetName)) continue;
            shiftByPath.set(path, sheetName);
            const map = rowMaps.get(sheetName.toLowerCase());
            for (const rel of await partRelationships(read, path, zipIn.nameOf)) {
              if (rel.external) continue;
              const type = rel.type.slice(rel.type.lastIndexOf('/'));
              if (type === '/table') {
                await update(rel.path, xml => {
                  const { xml: table, headers } = mapTable(xml, sheetName, rowMaps);
                  // Columns inserted into a table need header cells matching their names
                  if (headers.length) {
                    const edits: EditedRows = new Map([...editsByPath.get(path) ?? []].map(([r, cells]) => [r, new Map(cells)]));
                    for (const { ref, name } of headers) {
                      const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
                      const r = parseInt(m[2], 10), c = colIndex(m[1]);
                      if (!edits.has(r)) edits.set(r, new Map());
                      if (!edits.get(r)!.has(c)) edits.get(r)!.set(c, name);
                    }
                    editsByPath.set(path, edits);
                  }
                  return table;
                });
              }
              if (!map) continue;
              if (type === '/comments' || type === '/threadedComment') await update(rel.path, xml => mapComments(xml, map));
              if (type === '/vmlDrawing') await update(rel.path, xml => mapVml(xml, map));
              if (type === '/drawing') await update(rel.path, xml => mapDrawing(xml, map));
              if (type === '/pivotTable') await update(rel.path, xml => mapPivotTable(xml, map));
            }
          }
          // Charts on any sheet can plot the moved rows, and so can pivot tables
          for (const path of parts.sheets.values()) {
            for (const rel of await partRelationships(read, path, zipIn.nameOf)) {
              if (rel.external || !rel.type.endsWith('/drawing')) continue;
              for (const chart of await partRelationships(read, rel.path, zipIn.nameOf)) {
                if (!chart.external && chart.type.endsWith('/chart')) await update(chart.path, xml => mapChart(xml, rowMaps));
              }
            }
          }
          for (const rel of await partRelationships(read, parts.workbookPath, zipIn.nameOf)) {
            if (!rel.external && rel.type.endsWith('/pivotCacheDefinition')) await update(rel.path, xml => mapPivotCache(xml, rowMaps));
          }
        }

        // A table's columns are named after its header cells
        for (const [path, edits] of editsByPath) {
          for (const rel of await partRelationships(read, path, zipIn.nameOf)) {
            if (rel.external || !rel.type.endsWith('/table') || !zipIn.has(rel.path)) continue;
            const renamed = renameTableColumns(await read(rel.path), (r, c) => {
              const edit = editsByPath.get(path)!.get(r)?.get(c);
              const content = edit === undefined ? KEEP : contentOf(edit);
              if (content === KEEP) return undefined;
              if (content === null || content === undefined) return '';
              if (content instanceof Date) return isNaN(content.getTime()) ? undefined : content.toISOString().replace(/T00:00:00\.000Z$/, '');
              if (typeof content === 'object') return `=${content.formula.replace(/^=/, '')}`;
              return typeof content === 'boolean' ? String(content).toUpperCase() : String(content);
            });
            if (!renamed) continue;
            overlay.set(rel.path, renamed.xml);
            const row = new Map(editsByPath.get(path)!.get(renamed.row));
            for (const { col, name } of renamed.cells) {
              const style = styleOf(row.get(col)!);
              row.set(col, style ? { value: name, style } : name);
            }
            editsByPath.set(path, new Map([...editsByPath.get(path) ?? edits, [renamed.row, row]]));
          }
        }

        // Edited cells invalidate cached formula results
        if (editsByPath.size || added.size || appendByPath.size || this.deletions.size || rowMaps.size) {
          const { replace, drop } = await recalcOnOpen(read, parts, await read(parts.workbookPath));
          for (const [path, xml] of replace) overlay.set(path, xml);
          for (const path of drop) written.add(zipIn.nameOf(path));
        }

        // Styles gain the formats of restyled cells as the sheets stream, so they are written last
        let patcher: StylePatcher | undefined;
        const styled = [...editsByPath.values(), ...added.values(), ...appendByPath.values()]
          .some(rows => [...rows.values()].some(cells => [...cells.values()].some(e => styleOf(e))));
        // Dates may need a date format added to their cells
        const dated = [...editsByPath.values(), ...added.values(), ...appendByPath.values()]
          .some(rows => [...rows.values()].some(cells => [...cells.values()].some(e => contentOf(e) instanceof Date)));
        if (styled || (dated && parts.styles)) {
          if (!parts.styles) throw new Error('Workbook has no styles part.');
          patcher = new StylePatcher(await read(parts.styles));
          written.add(parts.styles);
        }

        for (const [path, xml] of overlay) {
          if (written.has(path)) continue;
          await zipOut.addFile(path, new Response(xml).body!);
          written.add(path);
        }
        const decode = (bytes: ReadableStream<Uint8Array>) => bytes.pipeThrough(new TextDecoderStream() as any as TransformStream<Uint8Array, string>);
        const encode = (text: ReadableStream<string>) => text.pipeThrough(new TextEncoderStream() as any as TransformStream<string, Uint8Array>);
        if (added.size) {
          // A new sheet uses the workbook's namespace (Transitional or Strict)
          const root = /<((?:\w+:)?)workbook\b[^>]*>/.exec(await read(parts.workbookPath));
          const ns = (root && attr(root[0], root[1] ? `xmlns:${root[1].slice(0, -1)}` : 'xmlns')) ?? 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
          const empty = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${escapeXml(ns)}"><sheetData/></worksheet>`;
          for (const [path, edits] of added) {
            await zipOut.addFile(path, encode(decode(new Response(empty).body!).pipeThrough(this.createEditTransform(edits, date1904, patcher))));
          }
        }

        for (const filename of zipIn.getFiles()) {
          if (written.has(filename)) continue;
          const append = appendByPath.get(filename);
          const edits = editsByPath.get(filename);
          const shift = shiftByPath.get(filename);
          if (append || edits || shift !== undefined) {
            checkSize(filename, options?.maxUncompressedBytes ?? Infinity);
            let text = decode(await zipIn.extractStream(filename));
            if (shift !== undefined) text = text.pipeThrough(createShiftTransform(shift, rowMaps));
            if (edits || append) text = text.pipeThrough(this.createEditTransform(edits ?? new Map(), date1904, patcher, append));
            await zipOut.addFile(filename, encode(text));
          } else {
            // Untouched entries are copied without decompressing
            const record = zipIn.getRecord(filename);
            await zipOut.addCompressedFile(filename, await zipIn.extractRawStream(filename),
              record.uncompressedSize, record.compressedSize, record.crc, record.compressionMethod);
          }
        }
        if (patcher) await zipOut.addFile(parts.styles!, new Response(patcher.toXml()).body!);
        await zipOut.close();
      } catch (err) {
        zipOut.error(err);
      }
    })();

    return zipOut.stream;
  }

  // Streams a worksheet, rewriting edited cells as their rows pass by and adding rows and cells
  // that did not exist. `append` rows (numbered from 1) go after the last row. Only one row at a
  // time is held in memory.
  private createEditTransform(edits: EditedRows, date1904: boolean, patcher?: StylePatcher, append?: EditedRows): TransformStream<string, string> {
    const pending = [...edits.keys()].sort((a, b) => a - b);
    let next = 0;
    let lastRow = 0;         // number of the last row read, for rows without an r attribute
    let buffer = '';
    let p = '';              // namespace prefix of the sheet's elements
    let state: 'head' | 'rows' | 'tail' = 'head';
    let scanned = 0;         // buffer known to hold no </row> before here
    // Shared formulas whose anchor cell was overwritten: their other cells get the formula written out
    const sharedAnchors = new Map<string, { text: string; row: number; col: number }>();
    const brokenShared = new Set<string>();

    // An edited cell; `existing` is the cell's current element, if any
    const cellXml = (ref: string, edit: CellEdit, existing?: RegExpMatchArray): string => {
      let attrs = existing ? existing[1].replace(/\sr="[^"]*"/, '') : '';
      const style = styleOf(edit);
      if (style) {
        const base = parseInt(/\ss="(\d+)"/.exec(attrs)?.[1] ?? '0', 10);
        attrs = `${attrs.replace(/\ss="[^"]*"/, '')} s="${patcher!.patch(base, style)}"`;
      }
      const content = contentOf(edit);
      if (content instanceof Date && patcher) {
        const base = parseInt(/\ss="(\d+)"/.exec(attrs)?.[1] ?? '0', 10);
        attrs = `${attrs.replace(/\ss="[^"]*"/, '')} s="${patcher.dateFormat(base, content)}"`;
      }
      if (content === KEEP) {
        return existing?.[2] !== undefined ? `<${p}c r="${ref}"${attrs}>${existing[2]}</${p}c>` : `<${p}c r="${ref}"${attrs}/>`;
      }
      // Keeps the style; drops the type and the metadata of rich values and dynamic arrays
      return editedCell(p, ref, attrs.replace(/\s(?:t|vm|cm)="[^"]*"/g, ''), content, date1904);
    };

    const newRow = (r: number, rowEdits = edits.get(r)!) => {
      const cells = [...rowEdits.entries()].sort((a, b) => a[0] - b[0])
        .map(([c, e]) => cellXml(colLetter(c) + r, e)).join('');
      return `<${p}row r="${r}">${cells}</${p}row>`;
    };
    const rowsBefore = (limit: number) => {
      let xml = '';
      for (; next < pending.length && pending[next] < limit; next++) xml += newRow(pending[next]);
      return xml;
    };
    // The rows still to come at the end of sheetData: new edited rows, then the appended rows
    const lastRows = () => {
      let xml = rowsBefore(Infinity);
      if (!append?.size) return xml;
      const base = Math.max(lastRow, pending[pending.length - 1] ?? 0);
      const last = base + Math.max(...append.keys());
      if (last > MAX_ROWS) throw new Error(`Appending rows would reach row ${last}, past Excel's last row (${MAX_ROWS}).`);
      for (const [r, cells] of [...append].sort((a, b) => a[0] - b[0])) xml += newRow(base + r, cells);
      return xml;
    };

    const rewriteRow = (open: string, inner: string, r: number): string => {
      // A copy: the edits stay intact for another edit() call
      const rowEdits = edits.has(r) ? new Map(edits.get(r)) : undefined;
      if (rowEdits) next++;
      let changed = !!rowEdits;
      const cells: [number, string][] = [];
      let col = 0;
      for (const el of xmlElements(inner, 'c')) {
        const m = asMatch(el);
        const ref = /\sr="([A-Za-z]+)\d+"/.exec(m[1]);
        col = ref ? colIndex(ref[1]) : col;
        const edit = rowEdits?.get(col);
        const formula = m[2] && xmlElements(m[2], 'f').next().value;
        const f = formula ? asMatch(formula) : undefined;
        const si = f && /\st="shared"/.test(f[1]) ? /\ssi="(\d+)"/.exec(f[1])?.[1] : undefined;
        let xml = m[0];
        const anchor = si !== undefined && f && f[2] !== undefined;
        if (anchor) sharedAnchors.set(si!, { text: unescapeXml(f![2]), row: r, col });
        if (rowEdits?.has(col)) {
          // the group's formula text lived in this cell
          if (anchor && contentOf(edit as CellEdit) !== KEEP) brokenShared.add(si!);
          xml = cellXml(colLetter(col) + r, edit as CellEdit, m);
          rowEdits.delete(col);
        } else if (si !== undefined && f && !anchor) {
          if (brokenShared.has(si)) {
            const a = sharedAnchors.get(si);
            if (a) {
              xml = xml.replace(f[0], `<${p}f>${escapeXml(shiftFormula(a.text, r - a.row, col - a.col))}</${p}f>`);
              changed = true;
            }
          }
        }
        cells.push([col, xml]);
        col++;
      }
      for (const [c, e] of rowEdits ?? []) cells.push([c, cellXml(colLetter(c) + r, e)]);
      if (!changed) return `${open}${inner}</${p}row>`;
      cells.sort((a, b) => a[0] - b[0]);
      return `${open.replace(/\sspans="[^"]*"/, '').replace(/\/>$/, '>')}${cells.map(c => c[1]).join('')}</${p}row>`;
    };

    return new TransformStream({
      transform(chunk, controller) {
        buffer += chunk;
        let out = '';
        while (true) {
          if (state === 'head') {
            const m = /<((?:\w+:)?)sheetData\b[^>]*?(\/?)>/.exec(buffer);
            if (!m) break;
            p = m[1];
            if (m[2]) {
              // Empty sheet: <sheetData/> becomes a pair holding the new rows
              out += buffer.slice(0, m.index) + `<${p}sheetData>${lastRows()}</${p}sheetData>`;
              buffer = buffer.slice(m.index + m[0].length);
              state = 'tail';
            } else {
              out += buffer.slice(0, m.index + m[0].length);
              buffer = buffer.slice(m.index + m[0].length);
              state = 'rows';
            }
          } else if (state === 'rows') {
            const gt = buffer.indexOf('>');
            if (gt === -1) break;
            const opening = buffer.slice(0, gt + 1);
            if (!opening.endsWith('/>') && !opening.includes(`</${p}sheetData`)) {
              const close = buffer.indexOf(`</${p}row>`, Math.max(gt, scanned));
              if (close === -1) { scanned = Math.max(0, buffer.length - p.length - 6); break; }
            }
            scanned = 0;
            const m = new RegExp(`^\\s*(?:<${p}row\\b([^>]*?)(?:/>|>([\\s\\S]*?)</${p}row>)|</${p}sheetData>)`).exec(buffer);
            if (!m) break;
            if (m[0].trimStart().startsWith(`</${p}sheetData`)) {
              out += lastRows() + m[0];
              state = 'tail';
            } else {
              // A row without r is the one after the previous row, as the reader counts it
              const rAttr = /\sr="(\d+)"/.exec(m[1])?.[1];
              const r = rAttr ? parseInt(rAttr, 10) : lastRow + 1;
              lastRow = Math.max(lastRow, r);
              out += rowsBefore(r);
              const open = m[0].slice(0, m[0].indexOf('>') + 1);
              // Rows are only parsed when they have edits or take part in a shared formula
              out += edits.has(r) || (m[2] ?? '').includes('t="shared"') ? rewriteRow(open.trimStart(), m[2] ?? '', r) : m[0];
            }
            buffer = buffer.slice(m[0].length);
          } else {
            out += buffer;
            buffer = '';
            break;
          }
        }
        if (out) controller.enqueue(out);
      },
      flush(controller) {
        if (state !== 'tail') {
          controller.error(new Error('Worksheet has no complete <sheetData> element.'));
          return;
        }
        if (buffer) controller.enqueue(buffer);
      },
    });
  }
}

const sheetTags = (wb: string) => [...wb.matchAll(/<(?:\w+:)?sheet\b[^>]*>/g)].map(m => m[0]);
const relTag = (rels: string, id: string) =>
  new RegExp(`<(?:\\w+:)?Relationship\\b[^>]*?\\sId="${escapeRe(id)}"[^>]*/>`).exec(rels)?.[0];
const overrideTag = (types: string, path: string) =>
  new RegExp(`<(?:\\w+:)?Override\\b[^>]*?PartName="/${escapeRe(path)}"[^>]*/>`, 'i').exec(types)?.[0];

async function removeSheet(name: string, parts: WorkbookParts, read: (path: string) => Promise<string>,
  overlay: Map<string, string>, dropped: Set<string>) {
  let wb = await read(parts.workbookPath);
  const tags = sheetTags(wb);
  const idx = tags.findIndex(t => attr(t, 'name') === name);
  if (idx < 0) throw new Error(`Sheet "${name}" not found in workbook.`);
  if (!tags.some((t, i) => i !== idx && !/\sstate="(?:hidden|veryHidden)"/.test(t))) {
    throw new Error(`Cannot delete sheet "${name}": a workbook needs a visible sheet.`);
  }
  const rId = attr(tags[idx], 'r:id') ?? attr(tags[idx], '\\w+:id');
  wb = wb.replace(tags[idx], '');

  // Names scoped to the sheet go and later sheets' scopes shift down; references to it become #REF!
  const quoted = new RegExp(`'${escapeRe(name.replace(/'/g, "''"))}'!`, 'gi');
  const plain = /^[A-Za-z_\u00C0-\uFFFF][\w.\u00C0-\uFFFF]*$/.test(name)
    ? new RegExp(`(^|[^\\w.'!])${escapeRe(name)}!`, 'gi') : undefined;
  wb = wb.replace(/<((?:\w+:)?)definedName\b([^>]*)>([\s\S]*?)<\/\1definedName>/g, (whole, _p, attrs: string, text: string) => {
    const local = attr(attrs, 'localSheetId');
    if (local !== null) {
      const n = parseInt(local, 10);
      return n === idx ? '' : n > idx ? whole.replace(/\slocalSheetId="\d+"/, ` localSheetId="${n - 1}"`) : whole;
    }
    const formula = unescapeXml(text);
    let mapped = formula.replace(quoted, '#REF!');
    if (plain) mapped = mapped.replace(plain, '$1#REF!');
    return mapped === formula ? whole : whole.replace(`>${text}<`, `>${escapeXml(mapped)}<`);
  });
  wb = wb.replace(/<(?:\w+:)?workbookView\b[^>]*>/g, view => view.replace(/\s(activeTab|firstSheet)="(\d+)"/g, (_m, a: string, v: string) => {
    const n = parseInt(v, 10);
    return ` ${a}="${n > idx ? n - 1 : Math.min(n, tags.length - 2)}"`;
  }));
  overlay.set(parts.workbookPath, wb);

  const path = parts.sheets.get(name);
  const relsPath = relsPathOf(parts.workbookPath);
  const rels = await read(relsPath);
  overlay.set(relsPath, rels.replace(relTag(rels, rId ?? '') ?? '', ''));
  if (path) {
    // The sheet's own drawings, notes and tables stay in the package, unreferenced
    const types = await read('[Content_Types].xml');
    overlay.set('[Content_Types].xml', types.replace(overrideTag(types, path) ?? '', ''));
    dropped.add(path);
    dropped.add(relsPathOf(path));
  }
}

// Registers a new, empty worksheet part after the existing sheets; returns its path
async function insertSheet(name: string, parts: WorkbookParts, read: (path: string) => Promise<string>,
  overlay: Map<string, string>, free: (path: string) => boolean): Promise<string> {
  let wb = await read(parts.workbookPath);
  const tags = sheetTags(wb);
  validateSheetName(name, tags.map(t => attr(t, 'name') ?? ''));
  const dir = dirOf(parts.workbookPath);
  let n = 1;
  while (!free(`${dir}worksheets/sheet${n}.xml`)) n++;
  const path = `${dir}worksheets/sheet${n}.xml`;

  const relsPath = relsPathOf(parts.workbookPath);
  let rels = await read(relsPath);
  let k = 1;
  while (relTag(rels, `rId${k}`)) k++;
  // Strict OOXML files use other type URIs: copy them from an existing sheet
  const sheetRel = (await partRelationships(read, parts.workbookPath)).find(r => r.type.endsWith('/worksheet'));
  rels = rels.replace(/<\/((?:\w+:)?)Relationships>/, (close, p: string) =>
    `<${p}Relationship Id="rId${k}" Type="${sheetRel?.type ?? WORKSHEET_TYPE}" Target="worksheets/sheet${n}.xml"/>${close}`);
  overlay.set(relsPath, rels);

  const sheetId = Math.max(0, ...tags.map(t => parseInt(attr(t, 'sheetId') ?? '0', 10))) + 1;
  const rPrefix = /<(?:\w+:)?sheet\b[^>]*?\s(\w+):id="/.exec(wb)?.[1] ?? 'r';
  wb = wb.replace(/<\/((?:\w+:)?)sheets>/, (close, p: string) =>
    `<${p}sheet name="${escapeXml(name)}" sheetId="${sheetId}" ${rPrefix}:id="rId${k}"/>${close}`);
  overlay.set(parts.workbookPath, wb);

  const types = await read('[Content_Types].xml');
  const contentType = sheetRel && /ContentType="([^"]*)"/.exec(overrideTag(types, sheetRel.path) ?? '')?.[1];
  overlay.set('[Content_Types].xml', types.replace(/<\/((?:\w+:)?)Types>/, (close, p: string) =>
    `<${p}Override PartName="/${path}" ContentType="${contentType ?? WORKSHEET_CONTENT}"/>${close}`));
  return path;
}
