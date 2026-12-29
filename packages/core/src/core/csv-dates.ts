// Date formats for parseCsv, in Excel's notation: "yyyy-mm-dd", "d/m/yy", "mmm d, yyyy", "m/d/yyyy h:mm AM/PM"

const MONTHS = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];

// One letter takes one or two digits, two letters need both
const FIELDS: Record<string, string> = {
  yyyy: '(\\d{4})', yy: '(\\d{2})', mmmm: `(${MONTHS.join('|')})`, mmm: `(${MONTHS.map(m => m.slice(0, 3)).join('|')})`,
  mm: '(\\d{2})', m: '(\\d{1,2})', dd: '(\\d{2})', d: '(\\d{1,2})', hh: '(\\d{2})', h: '(\\d{1,2})', ss: '(\\d{2})', s: '(\\d{1,2})',
};

// Turns a format into a function giving the date in a text, or undefined when the text is not in that format
export function dateFormatParser(format: string): (text: string) => Date | undefined {
  const invalid = (why: string) => new Error(`Invalid CSV date format ${JSON.stringify(format)}: ${why}.`);
  const parts: string[] = [];
  let pattern = '';
  let last = '';
  for (const [token] of format.matchAll(/am\/pm|\.0+|([ymdhs])\1*|[^]/gi)) {
    const t = token.toLowerCase();
    if (t === 'am/pm') { parts.push('ampm'); pattern += '([ap]m)'; continue; }
    if (/^\.0+$/.test(t)) { parts.push('fraction'); pattern += `\\.(\\d{${t.length - 1}})`; continue; }
    if (!/^[ymdhs]+$/.test(t)) {
      // T and Z as in ISO 8601; any other letter is more likely a mistake than literal text
      if (/\p{L}/u.test(token) && t !== 't' && t !== 'z') throw invalid(`"${token}" is not a date or time field`);
      pattern += token.replace(/[\\^$.*+?()[\]{}|/-]/g, '\\$&');
      continue;
    }
    if (!FIELDS[t]) throw invalid(`"${token}" is not a date or time field`);
    // As in Excel, m after hours means minutes
    const part = t.length < 3 && t[0] === 'm' && last === 'h' ? 'minute' : t.length > 2 && t[0] === 'm' ? 'name' : t[0];
    if (parts.includes(part) || part === 'name' && parts.includes('m') || part === 'm' && parts.includes('name')) throw invalid(`"${token}" repeats a field`);
    parts.push(part);
    pattern += FIELDS[t];
    last = t[0];
  }
  const has = (p: string) => parts.includes(p);
  if (!has('y') || !has('d') || !has('m') && !has('name')) throw invalid('it needs a year, a month and a day');
  if (has('ampm') && !has('h') || has('minute') !== has('h') || has('s') && !has('minute') || has('fraction') && !has('s')) throw invalid('its time is incomplete');
  const regex = new RegExp(`^${pattern}$`, 'i');

  return text => {
    const match = regex.exec(text);
    if (!match) return undefined;
    const v = (p: string) => match[parts.indexOf(p) + 1];
    const n = (p: string) => has(p) ? Number(v(p)) : 0;
    // Excel's own rule for two digits: 00-29 is 2000-2029, 30-99 is 1930-1999
    const year = v('y').length === 2 ? n('y') + (n('y') < 30 ? 2000 : 1900) : n('y');
    const month = has('name') ? MONTHS.findIndex(m => m.startsWith(v('name').toLowerCase())) + 1 : n('m');
    let hour = n('h');
    if (has('ampm')) {
      if (hour < 1 || hour > 12) return undefined;
      hour = hour % 12 + (v('ampm').toLowerCase() === 'pm' ? 12 : 0);
    }
    if (hour > 23 || n('minute') > 59 || n('s') > 59) return undefined;
    const ms = has('fraction') ? Math.floor(Number(`0.${v('fraction')}`) * 1000 + 1e-6) : 0;
    const date = new Date(Date.UTC(year, month - 1, n('d'), hour, n('minute'), n('s'), ms));
    // 30 February rolls over to March, and Excel has no dates before 1900: both stay text
    return year >= 1900 && date.getUTCMonth() === month - 1 && date.getUTCDate() === n('d') ? date : undefined;
  };
}
