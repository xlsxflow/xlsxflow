import { describe, it, expect } from 'vitest';
import { parseCsv, type CsvOptions } from '../src/core/csv';
import { SheetWriter } from '../src/core/writer';
import { SheetReader } from '../src/core/index';
import { createBlobReader } from '../src/core/random-access';

const first = async (csv: string, options: CsvOptions) => {
  for await (const row of parseCsv(csv, options)) return row;
};
const iso = (row: unknown[] | undefined) => row?.map(v => v instanceof Date ? v.toISOString().replace('T00:00:00.000Z', '') : v);

describe('parseCsv dates', () => {
  it('leaves dates as text unless formats are given', async () => {
    expect(await first('2026-10-08,10/8/2026', {})).toEqual(['2026-10-08', '10/8/2026']);
  });

  it('reads the listed formats only, the first that fits winning', async () => {
    const line = '2026-10-08,3/4/2026,03/04/2026,2026/10/08,12,x';
    expect(iso(await first(line, { dates: ['yyyy-mm-dd', 'd/m/yyyy', 'm/d/yyyy'] }))).toEqual(['2026-10-08', '2026-04-03', '2026-04-03', '2026/10/08', 12, 'x']);
    expect(iso(await first(line, { dates: ['m/d/yyyy', 'd/m/yyyy'] }))).toEqual(['2026-10-08', '2026-03-04', '2026-03-04', '2026/10/08', 12, 'x']);
    // Only the day-first format fits the 25th
    expect(iso(await first('25/12/2026', { dates: ['m/d/yyyy', 'd/m/yyyy'] }))).toEqual(['2026-12-25']);
    expect(iso(await first('3/4/2026,03/04/2026', { dates: ['dd/mm/yyyy'] }))).toEqual(['3/4/2026', '2026-04-03']);
  });

  it('reads month names, two-digit years, times and fractions', async () => {
    const one = async (text: string, format: string) => iso(await first(`"${text}"`, { dates: [format] }))![0];
    expect(await one('Oct 8, 2026', 'mmm d, yyyy')).toBe('2026-10-08');
    expect(await one('8 OCTOBER 2026', 'd mmmm yyyy')).toBe('2026-10-08');
    expect(await one('08-May-29', 'dd-mmm-yy')).toBe('2029-05-08');
    expect(await one('08.05.30', 'dd.mm.yy')).toBe('1930-05-08');
    expect(await one('20261008', 'yyyymmdd')).toBe('2026-10-08');
    expect(await one('2026-10-08T14:04:30.125Z', 'yyyy-mm-ddThh:mm:ss.000Z')).toBe('2026-10-08T14:04:30.125Z');
    expect(await one('10/8/2026 12:05 AM', 'm/d/yyyy h:mm AM/PM')).toBe('2026-10-08T00:05:00.000Z');
    expect(await one('10/8/2026 12:05 pm', 'm/d/yyyy h:mm am/pm')).toBe('2026-10-08T12:05:00.000Z');
  });

  it('keeps text that is not a real date', async () => {
    const line = '30/02/2026,29/02/2028,31/04/2026,00/01/2026,08/10/1899,08/10/2026 ';
    expect(iso(await first(line, { dates: ['dd/mm/yyyy'] }))).toEqual(['30/02/2026', '2028-02-29', '31/04/2026', '00/01/2026', '08/10/1899', '08/10/2026 ']);
    const times = '2026-01-01 24:00,2026-01-01 23:60,2026-01-01 23:59';
    expect(iso(await first(times, { dates: ['yyyy-mm-dd hh:mm'] }))).toEqual(['2026-01-01 24:00', '2026-01-01 23:60', '2026-01-01T23:59:00.000Z']);
    expect(iso(await first('1/1/2026 13:00 PM', { dates: ['m/d/yyyy h:mm AM/PM'] }))).toEqual(['1/1/2026 13:00 PM']);
  });

  it('works on quoted fields and with { convert: false }', async () => {
    expect(iso(await first('"2026-10-08",007,"5",5', { dates: ['yyyy-mm-dd'], convert: false }))).toEqual(['2026-10-08', '007', '5', '5']);
  });

  it('rejects a format it cannot read', async () => {
    for (const [format, why] of [['yyyy-mm', /a year, a month and a day/], ['yyyy-mm-dd xx', /"x" is not a date or time field/], ['yyy-mm-dd', /"yyy"/],
      ['d/m/d/yyyy', /"d" repeats/], ['mmm m d yyyy', /"m" repeats/], ['yyyy-mm-dd hh', /time is incomplete/], ['', /it needs/]] as const) {
      await expect(first('a', { dates: [format] }), format).rejects.toThrow(why);
    }
  });

  it('gives real dates in the workbook', async () => {
    const xlsx = new SheetWriter().addSheet('Data', parseCsv('25/12/2026,x\n', { dates: ['d/m/yyyy'] })).write();
    const rows = await new SheetReader().parse(createBlobReader(await new Response(xlsx).blob()), { formatted: true });
    for await (const row of rows) expect([row.cells, row.formatted]).toEqual([['2026-12-25T00:00:00.000Z', 'x'], ['2026-12-25', 'x']]);
  });
});
