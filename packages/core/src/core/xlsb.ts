// Reader for the binary parts of Excel Binary Workbooks (.xlsb, BIFF12 records in a ZIP) [MS-XLSB].
// Each record becomes the tokens of the element an .xlsx holds in its place, so cells, dates, styles
// and metadata go through the same code as .xlsx. Formula text is not translated, as with .xls.

import { colLetter, escapeXml } from './utils';
import { ERRORS, rk } from './xls';
import type { XmlToken } from './xml-stream';

export const isBinaryPart = (path: string) => /\.bin$/i.test(path);

const BORDERS = ['none', 'thin', 'medium', 'dashed', 'dotted', 'thick', 'double', 'hair', 'mediumDashed', 'dashDot', 'mediumDashDot', 'dashDotDot', 'mediumDashDotDot', 'slantDashDot'];
const HORIZONTAL = ['', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'];
const VERTICAL = ['top', 'center', '', 'justify', 'distributed'];
const UNDERLINE: Record<number, string> = { 1: 'single', 2: 'double', 0x21: 'singleAccounting', 0x22: 'doubleAccounting' };
const PANES = ['bottomRight', 'topRight', 'bottomLeft', 'topLeft'];
// Records that only open or close a list or part
const OPEN: Record<number, string> = { 129: 'worksheet', 611: 'fonts', 603: 'fills', 613: 'borders', 615: 'numFmts', 617: 'cellXfs', 565: 'indexedColors' };
const CLOSE: Record<number, string> = { 130: 'worksheet', 612: 'fonts', 604: 'fills', 614: 'borders', 616: 'numFmts', 618: 'cellXfs', 566: 'indexedColors' };

const utf16 = new TextDecoder('utf-16le');
const cellRef = (row: number, col: number) => colLetter(col) + (row + 1);

// Little-endian fields of one record; reading past its end throws a RangeError
class Fields {
  private view: DataView;
  constructor(private bytes: Uint8Array, public at = 0) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }
  get done() { return this.at >= this.bytes.length; }
  u8() { return this.view.getUint8(this.at++); }
  u16() { this.at += 2; return this.view.getUint16(this.at - 2, true); }
  u32() { this.at += 4; return this.view.getUint32(this.at - 4, true); }
  f64() { this.at += 8; return this.view.getFloat64(this.at - 8, true); }
  take(n: number) {
    if (this.at + n > this.bytes.length) throw new RangeError();
    return this.bytes.subarray(this.at, this.at += n);
  }
  // XLWideString; the nullable form marks "none" with the length 0xFFFFFFFF
  str(): string {
    const n = this.u32();
    return n === 0xffffffff ? '' : utf16.decode(this.take(n * 2));
  }
  // Cell text reaches code that decodes _xHHHH_ escapes, which a binary file has no need for
  text(): string {
    const s = this.str();
    return s.includes('_x') ? s.replace(/_(?=x[0-9A-Fa-f]{4}_)/g, '_x005F_') : s;
  }
  range(): string {
    const [r1, r2, c1, c2] = [this.u32(), this.u32(), this.u32(), this.u32()];
    return r1 === r2 && c1 === c2 ? cellRef(r1, c1) : `${cellRef(r1, c1)}:${cellRef(r2, c2)}`;
  }
  color(): Record<string, string> {
    const type = this.u8() >> 1, index = this.u8(), tint = (this.u16() << 16 >> 16) / 32767;
    const rgb = [...this.take(4)].slice(0, 3).map(b => b.toString(16).padStart(2, '0')).join('').toUpperCase();
    const a: Record<string, string> = type === 1 ? { indexed: String(index) } : type === 2 ? { rgb: 'FF' + rgb } : type === 3 ? { theme: String(index) } : { auto: '1' };
    if (tint) a['tint'] = String(tint);
    return a;
  }
}

function recordTranslator(): (type: number, data: Uint8Array, out: XmlToken[]) => void {
  let inRow = false;
  let row = 0;
  let col = -1; // of the last cell: "short" cells follow it without saying where they are
  const sheets: string[] = [];
  let books = 0, ownBook = -1;
  let externSheets: [number, number, number][] = [];

  return (type, data, out) => {
    const f = new Fields(data);
    const open = (name: string, attributes: Record<string, string> = {}) => { out.push({ type: 'startElement', name, attributes }); };
    const close = (name: string) => { out.push({ type: 'endElement', name }); };
    const element = (name: string, attributes?: Record<string, string>, text?: string) => {
      open(name, attributes);
      if (text) out.push({ type: 'text', value: text });
      close(name);
    };

    // Cells: 1-11 say their column, 12-18 are the same kinds without it, 62 is formatted text
    if (type >= 1 && type <= 18 || type === 62) {
      const short = type >= 12 && type <= 18;
      const next = short ? col + 1 : f.u32();
      const style = f.u32() & 0xffffff;
      const a: Record<string, string> = next === col + 1 ? {} : { r: cellRef(row, next) };
      col = next;
      if (style) a['s'] = String(style);
      let value: string | undefined;
      switch (short ? type - 11 : type) {
        case 2: value = String(rk(f.u32())); break;
        case 3: case 11: a['t'] = 'e'; value = ERRORS[f.u8()] ?? '#N/A'; break;
        case 4: case 10: a['t'] = 'b'; value = f.u8() ? '1' : '0'; break;
        case 5: case 9: value = String(f.f64()); break;
        case 62: f.u8(); // fallthrough: flags before the text
        case 6: case 8: a['t'] = 'str'; value = f.text(); break;
        case 7: a['t'] = 's'; value = String(f.u32()); break;
      }
      open('c', a);
      if (value !== undefined) element('v', {}, value);
      close('c');
      return;
    }

    if (OPEN[type]) return open(OPEN[type]);
    if (CLOSE[type]) return close(CLOSE[type]);
    switch (type) {
      case 0: case 146: // a row's header, or the end of the rows: either ends the row before it
        if (inRow) close('row');
        inRow = type === 0;
        if (inRow) {
          row = f.u32();
          col = -1;
          f.at = 11;
          open('row', f.u8() & 0x10 ? { r: String(row + 1), hidden: '1' } : { r: String(row + 1) });
        }
        break;
      case 19: // shared string
        f.u8();
        open('si');
        element('t', {}, f.text());
        close('si');
        break;
      case 60: { // column
        const [min, max, width] = [f.u32() + 1, f.u32() + 1, f.u32() / 256];
        f.u32();
        element('col', { min: String(min), max: String(max), width: String(width), hidden: String(f.u16() & 1) });
        break;
      }
      case 151: { // pane
        const [x, y, top, left, active, flags] = [f.f64(), f.f64(), f.u32(), f.u32(), f.u32(), f.u8()];
        if (flags & 1) element('pane', { xSplit: String(x), ySplit: String(y), topLeftCell: cellRef(top, left), activePane: PANES[active] ?? '', state: 'frozen' });
        break;
      }
      case 176: element('mergeCell', { ref: f.range() }); break;
      case 494: {
        const [ref, id, location, tooltip] = [f.range(), f.str(), f.str(), f.str()];
        element('hyperlink', { ref, id, location, tooltip });
        break;
      }

      case 153: element('workbookPr', { date1904: String(f.u32() & 1) }); break;
      case 156: { // sheet
        const [state, sheetId, id, name] = [f.u32(), f.u32(), f.str(), f.str()];
        sheets.push(name);
        element('sheet', { name, sheetId: String(sheetId), state: ['visible', 'hidden', 'veryHidden'][state] ?? 'visible', 'r:id': id });
        break;
      }
      case 355: case 357: case 358: case 667: // the workbooks that references point into, this one being 357
        if (type === 357) ownBook = books;
        books++;
        break;
      case 362:
        externSheets = Array.from({ length: Math.min(f.u32(), data.length / 12) }, () => [f.u32(), f.u32(), f.u32()]);
        break;
      case 39: { // defined name; those whose formula is not a plain reference are left out
        const flags = f.u32();
        f.u8();
        const [scope, name] = [f.u32(), f.str()];
        const ref = reference(new Fields(f.take(f.u32())), xti => {
          const [book, first, last] = externSheets[xti] ?? [];
          return book === ownBook && first === last ? sheets[first] : undefined;
        });
        if (ref === undefined) break;
        const a: Record<string, string> = { name: flags & 0x20 && !name.startsWith('_xlnm.') ? `_xlnm.${name}` : name };
        if (scope !== 0xffffffff) a['localSheetId'] = String(scope);
        if (flags & 1) a['hidden'] = '1';
        element('definedName', a, ref);
        break;
      }

      case 44: element('numFmt', { numFmtId: String(f.u16()), formatCode: f.str() }); break;
      case 475: element('rgbColor', { rgb: 'FF' + [...f.take(3)].map(b => b.toString(16).padStart(2, '0')).join('').toUpperCase() }); break;
      case 43: { // font
        const [size, flags, weight, script, underline] = [f.u16() / 20, f.u16(), f.u16(), f.u16(), f.u8()];
        f.at += 3;
        const color = f.color();
        f.u8();
        open('font');
        if (weight >= 600) element('b');
        if (flags & 2) element('i');
        if (flags & 8) element('strike');
        if (UNDERLINE[underline]) element('u', { val: UNDERLINE[underline] });
        if (script === 1 || script === 2) element('vertAlign', { val: script === 1 ? 'superscript' : 'subscript' });
        element('sz', { val: String(size) });
        element('color', color);
        element('name', { val: f.str() });
        close('font');
        break;
      }
      case 45: { // fill
        const pattern = f.u32();
        const foreground = f.color();
        open('fill');
        if (pattern === 40) {
          f.at = 24;
          open('gradientFill', { degree: String(f.f64()) });
          f.at = 64;
          for (let n = f.u32(); n > 0; n--) {
            const color = f.color();
            open('stop', { position: String(f.f64()) });
            element('color', color);
            close('stop');
          }
          close('gradientFill');
        } else {
          open('patternFill', { patternType: pattern === 1 ? 'solid' : 'none' });
          element('fgColor', foreground);
          close('patternFill');
        }
        close('fill');
        break;
      }
      case 46: { // border
        f.u8();
        const side = () => ({ style: BORDERS[f.u16() & 0xff] ?? 'none', color: f.color() });
        const [top, bottom, left, right] = [side(), side(), side(), side()];
        open('border');
        for (const [name, { style, color }] of Object.entries({ left, right, top, bottom })) {
          open(name, { style });
          element('color', color);
          close(name);
        }
        close('border');
        break;
      }
      case 47: { // cell format
        f.u16();
        const [numFmtId, fontId, fillId, borderId] = [f.u16(), f.u16(), f.u16(), f.u16()].map(String);
        f.u16();
        const flags = f.u16();
        const a: Record<string, string> = {};
        if (HORIZONTAL[flags & 7]) a['horizontal'] = HORIZONTAL[flags & 7];
        if (VERTICAL[flags >> 3 & 7]) a['vertical'] = VERTICAL[flags >> 3 & 7];
        if (flags & 0x40) a['wrapText'] = '1';
        open('xf', { numFmtId, fontId, fillId, borderId });
        if (Object.keys(a).length) element('alignment', a);
        close('xf');
        break;
      }

      case 632: element('author', {}, f.str()); break;
      case 635: open('comment', { authorId: String(f.u32()), ref: f.range() }); break;
      case 637: f.u8(); element('t', {}, f.text()); break;
      case 636: close('comment'); break;
    }
  };
}

// "Sheet1!$A$1:$B$9" for a name's formula made of references on sheets of this workbook
function reference(f: Fields, sheetName: (xti: number) => string | undefined): string | undefined {
  const parts: string[] = [];
  const quoted = () => {
    const name = sheetName(f.u16());
    return name === undefined || /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
  };
  while (!f.done) {
    const token = f.u8();
    const ptg = token & 0x1f | 0x20; // reference class does not matter here
    if (ptg === 0x3a) { // one cell
      const [sheet, r, c] = [quoted(), f.u32(), f.u16() & 0x3fff];
      if (sheet === undefined) return undefined;
      parts.push(`${sheet}!$${colLetter(c)}$${r + 1}`);
    } else if (ptg === 0x3b) { // a range; whole rows and columns read as $1:$2 and $A:$B
      const [sheet, r1, r2, c1, c2] = [quoted(), f.u32(), f.u32(), f.u16() & 0x3fff, f.u16() & 0x3fff];
      if (sheet === undefined) return undefined;
      const [a, b] = [colLetter(c1), colLetter(c2)];
      parts.push(`${sheet}!${r1 === 0 && r2 === 1048575 ? `$${a}:$${b}` : c1 === 0 && c2 === 16383 ? `$${r1 + 1}:$${r2 + 1}` : `$${a}$${r1 + 1}:$${b}$${r2 + 1}`}`);
    } else if (token === 0x10 && parts.length) { // union, as in print titles
    } else if (ptg === 0x29) { // wraps the references that follow
      f.u16();
    } else return undefined;
  }
  return parts.length ? parts.join(',') : undefined;
}

// Splits a part into records and emits the tokens of each chunk's records
export function createBinaryParser(): TransformStream<Uint8Array, XmlToken[]> {
  const translate = recordTranslator();
  let held: Uint8Array[] = []; // chunks of an incomplete record, joined once it is whole
  let size = 0, needed = 1;
  return new TransformStream({
    transform(chunk, controller) {
      held.push(chunk);
      size += chunk.length;
      if (size < needed) return;
      let bytes = chunk;
      if (held.length > 1) {
        bytes = new Uint8Array(size);
        let at = 0;
        for (const part of held) { bytes.set(part, at); at += part.length; }
      }
      const out: XmlToken[] = [];
      let at = 0;
      while (true) {
        // The type takes one or two bytes and the size one to four, seven bits in each
        let p = at, type = 0, length = 0, last = 0x80;
        for (let i = 0; i < 2 && last & 0x80 && p < bytes.length; i++) type |= ((last = bytes[p++]) & 0x7f) << 7 * i;
        let whole = p > at && (!(last & 0x80) || p - at === 2);
        const start = p;
        last = 0x80;
        for (let i = 0; i < 4 && last & 0x80 && p < bytes.length; i++) length |= ((last = bytes[p++]) & 0x7f) << 7 * i;
        whole &&= p > start && (!(last & 0x80) || p - start === 4);
        if (!whole || p + length > bytes.length) {
          held = at < bytes.length ? [bytes.subarray(at)] : [];
          size = bytes.length - at;
          needed = whole ? p + length - at : size + 1;
          break;
        }
        try {
          translate(type, bytes.subarray(p, p + length), out);
        } catch (e) {
          throw e instanceof RangeError ? new Error(`Corrupt .xlsb file: a record of type ${type} is cut short.`) : e;
        }
        at = p + length;
      }
      if (out.length) controller.enqueue(out);
    },
    flush() {
      if (size) throw new Error('Corrupt .xlsb file: a part ends inside a record.');
    },
  });
}

// A workbook or comments part as the XML an .xlsx would hold
export async function readBinaryText(stream: ReadableStream<Uint8Array>): Promise<string> {
  let xml = '';
  const reader = stream.pipeThrough(createBinaryParser()).getReader();
  for (let r = await reader.read(); !r.done; r = await reader.read()) {
    for (const t of r.value) {
      if (t.type === 'text') xml += escapeXml(t.value);
      else if (t.type === 'endElement') xml += `</${t.name}>`;
      else xml += `<${t.name}${Object.entries(t.attributes).map(([k, v]) => ` ${k}="${escapeXml(v)}"`).join('')}>`;
    }
  }
  return xml;
}
