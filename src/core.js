// Roster rules and Excel handling. No page code in here, so it can be tested with Node.
import JSZip from 'jszip';

// Groups in the order the HR files list them. GROUPS are the words used in the staff registry and on the page.
export const COLORS = ['Red', 'OfficeDay', 'Yellow', 'Orange', 'Green'];
export const GROUPS = { Red: 'Office hours', OfficeDay: 'Office day', Yellow: 'Yellow', Orange: 'Orange', Green: 'Day only' };
export const LEVELS = ['E', 'NE'];
export const rotates = emp => emp.color === 'Orange' || emp.color === 'Yellow';
export const ONE_SITE = 'Main';
export const CODES = ['NL1', 'NL2', 'NL3', 'NL10', 'NL11', 'NL12', 'OD', 'RD', 'PH'];
export const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July',
  'August', 'September', 'October', 'November', 'December'];
export const SECTIONS = {
  local: { title: 'Local Worker', label: 'Local staff', file: 'Local' },
  gw: { title: 'Company General Worker', label: 'Foreign workers', file: 'Foreign' },
  third: { title: 'Third Party General Worker', label: 'Sundry workers', file: 'Sundry' },
};
export const SECTION_KEYS = Object.keys(SECTIONS);

/* ---------- Dates: whole days since 1970, so time zones can't shift them ---------- */
export const dayNo = (y, m, d) => Date.UTC(y, m - 1, d) / 864e5;
export const parseIso = s => { const [y, m, d] = s.split('-').map(Number); return dayNo(y, m, d); };
export const toIso = n => new Date(n * 864e5).toISOString().slice(0, 10);
export const weekday = n => (((n + 3) % 7) + 7) % 7; // 0 = Monday, 6 = Sunday
export const weekNo = n => Math.floor((n + 3) / 7); // counts real weeks, so it never resets at new year
export const daysInMonth = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
const DAY_NAMES = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
export const dayName = n => DAY_NAMES[weekday(n)];

/* ---------- Holidays ---------- */
// rule 'next': a Sunday holiday moves to the next day that isn't already a holiday.
// rule 'monday': it always lands on Monday, even if Monday is already a holiday.
export function expandHolidays(list, rule) {
  const out = { office: new Set(), plant: new Set(), replacements: [] };
  for (const col of ['office', 'plant']) {
    const base = [...new Set(list.filter(h => h[col]).map(h => parseIso(h.date)))].sort((a, b) => a - b);
    const set = out[col];
    base.forEach(n => set.add(n));
    for (const n of base) {
      if (weekday(n) !== 6) continue;
      let to = n + 1;
      if (rule === 'next') while (set.has(to)) to++;
      if (set.has(to)) continue;
      set.add(to);
      const name = list.find(h => h[col] && parseIso(h.date) === n).name;
      const same = out.replacements.find(r => r.from === n && r.to === to);
      if (same) same[col] = true;
      else out.replacements.push({ from: n, to, name, office: col === 'office', plant: col === 'plant' });
    }
  }
  out.replacements.sort((a, b) => a.to - b.to);
  return out;
}

/* ---------- Shift rules ---------- */
const flip = s => (s === 'day' ? 'night' : 'day');
// anchors = { date, sites: { [site]: { orange, anchor, manual } }, people: { [keyOf(emp)]: { sat, hours, start } } }
// date is any day in the week that the choices below describe.
//   orange: the Orange group's shift that week ('day' or 'night'); Yellow is always the opposite.
//   anchor: the keyOf() of the person the page asks about. Only the page uses it.
//   manual: true means each person's own start shift is used instead of their colour.
//   sat ('off' or 'work') and hours ('NL1' or 'NL2') are for Office day staff.
export const siteAnchor = (anchors, site) => ({ orange: '', anchor: '', manual: false, ...anchors.sites[site] });
// Shift choices and changed days belong to keyOf(emp), which stays the same while an employee ID is being corrected on the page.
export const keyOf = emp => emp.key ?? emp.id;
export const personAnchor = (anchors, id) => ({ sat: '', hours: 'NL1', start: '', ...anchors.people?.[id] });
const oddWeek = (n, anchors) => Math.abs(weekNo(n) - weekNo(parseIso(anchors.date))) % 2 === 1;
// The shift in the anchor week, or '' if it hasn't been chosen.
export function startShift(emp, anchors) {
  const { orange, manual } = siteAnchor(anchors, emp.site);
  if (manual) return personAnchor(anchors, keyOf(emp)).start;
  return orange && emp.color === 'Yellow' ? flip(orange) : orange;
}
export function shiftOf(emp, n, anchors) {
  if (!rotates(emp)) return 'day';
  const start = startShift(emp, anchors);
  return oddWeek(n, anchors) ? flip(start) : start;
}
export function codeFor(emp, n, anchors, holidays) {
  const wd = weekday(n), sat = wd === 5, office = emp.level === 'E';
  if (wd === 6) return 'RD';
  if (holidays[office ? 'office' : 'plant'].has(n)) return 'PH';
  if (emp.color === 'Red') return sat ? 'RD' : office ? 'NL2' : 'NL1';
  if (emp.color === 'OfficeDay') { // day shift only, every other Saturday off
    const { sat: first, hours } = personAnchor(anchors, keyOf(emp)), late = office && hours === 'NL2'; // for NE, NL2 is the night shift
    if (!sat) return late ? 'NL2' : 'NL1';
    return (first === 'off') !== oddWeek(n, anchors) ? 'OD' : late ? 'NL11' : 'NL10';
  }
  const day = shiftOf(emp, n, anchors) === 'day';
  if (office && rotates(emp)) return day ? (sat ? 'OD' : 'NL1') : (sat ? 'NL12' : 'NL3');
  return day ? (sat ? 'NL10' : 'NL1') : (sat ? 'NL11' : 'NL2');
}

/* ---------- Reading Excel ---------- */
// Excel writes a control character as _x000D_, and typed text that looks like that as _x005F_x000D_.
const decode = s => s.replace(/_x([0-9a-f]{4})_/gi, (_, x) => String.fromCharCode(parseInt(x, 16))).replace(/&#x([0-9a-f]+);/gi, (_, x) => String.fromCodePoint(parseInt(x, 16)))
  .replace(/&#(\d+);/g, (_, x) => String.fromCodePoint(+x))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
export const encode = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '')
  .replace(/_(?=x[0-9a-f]{4}_)/gi, '_x005F_')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const attr = (s, name) => (s.match(new RegExp(`(?:^|\\s)${name}="([^"]*)"`)) || [])[1];
const textOf = xml => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t\b[^>]*?(?:\/>|>([\s\S]*?)<\/t>)/g)]
  .map(m => decode(m[1] || '')).join('');
const ROW = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
const CELL = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;

async function openBook(bytes, sheet = 0) {
  let zip;
  try { zip = await JSZip.loadAsync(bytes); } catch { throw new Error("This isn't a readable .xlsx file. If it has a password, remove it first."); }
  const wb = await zip.file('xl/workbook.xml')?.async('string');
  const rels = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!wb || !rels) throw new Error("This isn't a readable .xlsx file. If it has a password, remove it first.");
  const sheets = wb.match(/<sheet\b[^>]*>/g) || [];
  if (!sheets[sheet]) throw new Error('This Excel file has no sheets.');
  const rid = attr(sheets[sheet], 'r:id');
  const rel = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map(m => m[0]).find(r => attr(r, 'Id') === rid);
  const target = attr(rel, 'Target');
  const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
  const sst = await zip.file('xl/sharedStrings.xml')?.async('string') || '';
  const strings = [...sst.matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)].map(m => textOf(m[1] || ''));
  return { zip, path, xml: await zip.file(path).async('string'), strings, count: sheets.length };
}
function cellValue(attrs, body, strings) {
  const t = attr(attrs, 't');
  if (t === 'inlineStr') return textOf(body || '');
  const v = (body || '').match(/<v\b[^>]*>([\s\S]*?)<\/v>/);
  if (!v) return null;
  if (t === 's') return strings[+v[1]];
  if (t === 'str' || t === 'e') return decode(v[1]);
  return Number(v[1]);
}
// Returns Map(rowNumber -> { A: value, B: value, ... }) for the first sheet.
export async function readSheet(bytes) { return sheetRows(await openBook(bytes)); }
// The first sheet that passes the test, wherever it is in the file, or else the first sheet.
export async function findSheet(bytes, test) {
  const book = await openBook(bytes), first = sheetRows(book);
  if (test(first)) return first;
  for (let i = 1; i < book.count; i++) {
    const rows = sheetRows(await openBook(bytes, i));
    if (test(rows)) return rows;
  }
  return first;
}
function sheetRows({ xml, strings }) {
  const rows = new Map();
  for (const m of xml.matchAll(ROW)) {
    const cells = {};
    for (const c of (m[2] || '').matchAll(CELL)) {
      const v = cellValue(c[1], c[2], strings);
      if (v !== null && v !== '') cells[attr(c[1], 'r').replace(/\d+/, '')] = v;
    }
    rows.set(+attr(m[1], 'r'), cells);
  }
  return rows;
}
export const str = v => (v === undefined || v === null ? '' : String(v).trim());

/* ---------- Staff ---------- */
// Keeps the list order inside each group, so a person added at the bottom of the registry joins their own colour.
export const inOrder = staff => [...staff].sort((a, b) => (COLORS.indexOf(a.color) + 1 || 99) - (COLORS.indexOf(b.color) + 1 || 99));
const EXCEL_ERROR = /^#(?:N\/A|REF!|NAME\?|VALUE!|DIV\/0!|NULL!|NUM!)$/i;
export function staffProblems(staff) {
  const out = [], seen = new Map();
  staff.forEach((s, i) => {
    const who = s.name || s.id || `Staff row ${i + 1}`;
    if (!s.id) out.push(`${who} has no employee ID.`);
    if (!s.name) out.push(`${who} has no name.`);
    if (EXCEL_ERROR.test(s.id) || EXCEL_ERROR.test(s.name)) out.push(`${who}${s.site ? ` at ${s.site}` : ''} has an Excel error instead of an ID or name.`);
    if (!COLORS.includes(s.color)) out.push(`${who} needs a group.`);
    if (!LEVELS.includes(s.level)) out.push(`${who} needs a level, E or NE.`);
    if (!SECTIONS[s.section]) out.push(`${who} needs a worker type.`);
    if (!s.site) out.push(`${who} has no site.`);
    const key = s.id.toLowerCase();
    if (key && seen.has(key)) out.push(`${who} and ${seen.get(key)} have the same employee ID, ${s.id}.`);
    else seen.set(key, who);
  });
  return out;
}

/* ---------- HR templates ---------- */
export const colLetter = i => { let s = ''; for (; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
const FIRST_DAY_COL = 5;
const DAY_COLS = Array.from({ length: 31 }, (_, i) => colLetter(FIRST_DAY_COL + i));
export const templateSection = name => (/3rd|third|sundry/i.test(name) ? 'third' : /\bGW\b|general|foreign/i.test(name) ? 'gw' : 'local');

export async function readTemplate(bytes) {
  const book = await openBook(bytes);
  const rows = sheetRows(book);
  const header = [...rows].find(([, r]) => /^employee id$/i.test(str(r.A)))?.[0];
  if (!header || !/^year$/i.test(str(rows.get(1)?.A)) || !/^month$/i.test(str(rows.get(2)?.A)) ||
      +rows.get(header).E !== 1 || +rows.get(header).AI !== 31)
    throw new Error("This doesn't have the HR template layout (Year, Month, Employee ID, days 01 to 31).");
  const staff = [];
  let r = header + 1;
  for (; str(rows.get(r)?.A); r++) staff.push({ id: str(rows.get(r).A), name: str(rows.get(r).B), idIsNumber: typeof rows.get(r).A === 'number' });
  if (!staff.length) throw new Error('This template has no staff rows, so there is no row style to copy.');
  return { book, header, staff, lastStaffRow: r - 1 };
}
const FILLS = {
  Red: '<fgColor theme="3" tint="0.79998168889431442"/>', OfficeDay: '<fgColor rgb="FF92D050"/>',
  Orange: '<fgColor rgb="FFFFC000"/>', Yellow: '<fgColor rgb="FFFFFF00"/>', Green: '<fgColor theme="9" tint="0.79998168889431442"/>',
};
// Adds one set of row styles per colour group, copied from the template's own first staff row.
function addStyles(styles, protoIds) {
  const xfs = styles.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/);
  const list = xfs[1].match(/<xf\b[^>]*?\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g);
  const fills = styles.match(/<fills\b[^>]*>([\s\S]*?)<\/fills>/);
  const fillCount = (fills[1].match(/<fill>|<fill\b[^>]*>/g) || []).length;
  const ids = {}, added = [];
  COLORS.forEach((color, i) => {
    ids[color] = protoIds.map(id => {
      let xf = list[id].replace(/\sapplyFill="[^"]*"/, '').replace(/\sfillId="[^"]*"/, '');
      xf = xf.replace(/^<xf\b/, `<xf fillId="${fillCount + i}" applyFill="1"`);
      added.push(xf);
      return list.length + added.length - 1;
    });
    // HR's files show a number ID as a plain number on the left, and a text ID as text.
    added.push(added[added.length - protoIds.length].replace(/^<xf\b[\s\S]*$/, xf => {
      const open = xf.match(/^<xf\b[^>]*?(?=\/?>)/)[0].replace(/\s(?:numFmtId|applyNumberFormat|applyAlignment)="[^"]*"/g, '');
      return `${open} numFmtId="0" applyAlignment="1"><alignment horizontal="left"/></xf>`;
    }));
    ids[color].push(list.length + added.length - 1);
  });
  const newFills = COLORS.map(c => `<fill><patternFill patternType="solid">${FILLS[c]}<bgColor indexed="64"/></patternFill></fill>`).join('');
  return {
    ids,
    xml: styles.replace(fills[0], () => `<fills count="${fillCount + COLORS.length}">${fills[1]}${newFills}</fills>`)
      .replace(xfs[0], () => `<cellXfs count="${list.length + added.length}">${xfs[1]}${added.join('')}</cellXfs>`),
  };
}
const shiftRefs = (s, after, by) => s.replace(/([A-Z]+)(\d+)/g, (all, c, n) => (+n > after ? c + (+n + by) : all));

// Fills one month. codeAt(emp, dayNo) gives the code. Rows are rebuilt from the staff list,
// so new staff are added and removed staff disappear; everything else in the template is kept.
export async function fillTemplate(template, staff, year, month, codeAt) {
  const { book, header, lastStaffRow } = template;
  const zip = await JSZip.loadAsync(await book.zip.generateAsync({ type: 'uint8array', compression: 'STORE' }));
  const firstStaff = header + 1, by = staff.length - (lastStaffRow - header);
  const strings = [];
  const addString = v => { let i = strings.indexOf(v); if (i < 0) i = strings.push(v) - 1; return book.strings.length + i; };

  const allRows = [...book.xml.matchAll(ROW)];
  const proto = allRows.find(m => +attr(m[1], 'r') === firstStaff);
  const protoCells = Object.fromEntries([...proto[2].matchAll(CELL)].map(c => [attr(c[1], 'r').replace(/\d+/, ''), +(attr(c[1], 's') || 0)]));
  const { ids, xml: styles } = addStyles(await zip.file('xl/styles.xml').async('string'),
    ['A', 'B', 'C', 'D', 'E'].map(c => protoCells[c] ?? 0));
  const extra = Object.entries(protoCells).filter(([c]) => !['A', 'B', 'C', 'D', ...DAY_COLS].includes(c));
  const days = daysInMonth(year, month);
  const known = new Map(template.staff.map(s => [s.id, s.idIsNumber])); // keep IDs as number or text, as HR has them

  const newRows = staff.map((emp, i) => {
    const r = firstStaff + i, s = ids[emp.color];
    const text = (c, st, v) => `<c r="${c}${r}" s="${st}" t="s"><v>${addString(v)}</v></c>`;
    const cells = [
      (known.get(emp.id) ?? emp.idIsNumber) ? `<c r="A${r}" s="${s[5]}"><v>${encode(emp.id)}</v></c>` : text('A', s[0], emp.id),
      text('B', s[1], emp.name), `<c r="C${r}" s="${s[2]}"/>`, `<c r="D${r}" s="${s[3]}"/>`,
      ...DAY_COLS.map((c, d) => (d < days ? text(c, s[4], codeAt(emp, dayNo(year, month, d + 1))) : `<c r="${c}${r}" s="${s[4]}"/>`)),
      ...extra.map(([c, st]) => `<c r="${c}${r}" s="${st}"/>`),
    ];
    return `<row${proto[1].replace(/(\s)r="\d+"/, `$1r="${r}"`)}>${cells.join('')}</row>`;
  });

  const setNumber = (row, ref, v) => row.replace(new RegExp(`<c\\b([^>]*\\br="${ref}"[^>]*?)(?:/>|>[\\s\\S]*?</c>)`),
    (_, a) => `<c${a.replace(/\st="[^"]*"/, '')}><v>${v}</v></c>`);
  const out = [];
  for (const m of allRows) {
    const r = +attr(m[1], 'r');
    if (r === 1) out.push(setNumber(m[0], 'B1', year));
    else if (r === 2) out.push(setNumber(m[0], 'B2', month));
    else if (r <= header) out.push(m[0]);
    else if (r > lastStaffRow) {
      out.push(`<row${m[1].replace(/(\s)r="\d+"/, `$1r="${r + by}"`)}` +
        (m[2] === undefined ? '/>' : `>${m[2].replace(/(<c\b[^>]*?\sr="[A-Z]+)\d+"/g, `$1${r + by}"`)}</row>`));
    }
    if (r === header) out.push(...newRows);
  }
  const start = book.xml.indexOf('<sheetData>'), end = book.xml.indexOf('</sheetData>');
  let head = book.xml.slice(0, start), tail = book.xml.slice(end);
  head = head.replace(/(<dimension ref=")([^"]+)/, (_, a, ref) => a + shiftRefs(ref, lastStaffRow, by));
  tail = tail.replace(/(<(?:mergeCell|dataValidation|conditionalFormatting|hyperlink|autoFilter)\b[^>]*?\s(?:ref|sqref)=")([^"]+)/g,
    (_, a, ref) => a + shiftRefs(ref, lastStaffRow, by));
  zip.file(book.path, head + '<sheetData>' + out.join('') + tail);
  zip.file('xl/styles.xml', styles);
  const sst = await zip.file('xl/sharedStrings.xml').async('string');
  zip.file('xl/sharedStrings.xml', sst.replace(/(<sst\b[^>]*?)\scount="\d+"/, '$1').replace(/(<sst\b[^>]*?)\suniqueCount="\d+"/, '$1')
    .replace('</sst>', () => strings.map(s => `<si><t xml:space="preserve">${encode(s)}</t></si>`).join('') + '</sst>'));
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

// Opens a finished file again and compares every cell with the roster.
export async function checkFile(bytes, staff, year, month, codeAt) {
  const rows = await readSheet(bytes);
  if (rows.get(1).B !== year || rows.get(2).B !== month) return 'the year or month is wrong';
  const header = [...rows].find(([, r]) => /^employee id$/i.test(str(r.A)))[0];
  for (let i = 0; i < staff.length; i++) {
    const row = rows.get(header + 1 + i) || {}, emp = staff[i];
    if (str(row.A) !== emp.id || str(row.B) !== emp.name) return `row ${header + 1 + i} should be ${emp.name}`;
    for (let d = 1; d <= 31; d++) {
      const want = d <= daysInMonth(year, month) ? codeAt(emp, dayNo(year, month, d)) : undefined;
      if (row[DAY_COLS[d - 1]] !== want) return `${emp.name} is wrong on day ${d}`;
    }
  }
  return str(rows.get(header + 1 + staff.length)?.A) ? 'there is an extra staff row' : null;
}

/* ---------- Year roster ---------- */
// rows: arrays of cells; a cell is null, a string, a number, or { v, color } with a colour group or 'head'.
async function plainWorkbook(sheetName, rows, widths, freeze) {
  const keys = ['head', ...COLORS];
  const rgb = { head: 'FFE7E6E6', Red: 'FFD6DCE5', OfficeDay: 'FF92D050', Orange: 'FFFFC000', Yellow: 'FFFFFF00', Green: 'FF9DC3E6' };
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
  const x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const cell = (v, c, r) => {
    const o = v !== null && typeof v === 'object' ? v : { v };
    const s = o.color ? keys.indexOf(o.color) + 1 : 0, ref = `r="${colLetter(c + 1)}${r + 1}" s="${s}"`;
    if (o.v === null || o.v === undefined || o.v === '') return s ? `<c ${ref}/>` : '';
    return typeof o.v === 'number' ? `<c ${ref}><v>${o.v}</v></c>` : `<c ${ref} t="inlineStr"><is><t xml:space="preserve">${encode(o.v)}</t></is></c>`;
  };
  const zip = new JSZip();
  zip.file('[Content_Types].xml', x + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  zip.file('_rels/.rels', x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/_rels/workbook.xml.rels', x + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file('xl/workbook.xml', x + `<workbook ${ns} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${encode(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/styles.xml', x + `<styleSheet ${ns}><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="${keys.length + 2}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${keys.map(k => `<fill><patternFill patternType="solid"><fgColor rgb="${rgb[k]}"/><bgColor indexed="64"/></patternFill></fill>`).join('')}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${keys.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${keys.map((k, i) => `<xf numFmtId="0" fontId="${k === 'head' ? 1 : 0}" fillId="${i + 2}" borderId="0" xfId="0" applyFill="1" applyFont="1"/>`).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  zip.file('xl/worksheets/sheet1.xml', x + `<worksheet ${ns}>${freeze ? `<sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>` : ''}<cols>${widths.map(([a, b, w]) => `<col min="${a}" max="${b}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => cell(v, c, r)).join('')}</row>`).join('')}</sheetData></worksheet>`);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
export const sitesOf = staff => [...new Set(staff.map(s => s.site))];
const idCell = s => (s.idIsNumber ? Number(s.id) : s.id);
export function yearRoster(staff, year, codeAt) {
  const first = dayNo(year, 1, 1), days = dayNo(year + 1, 1, 1) - first;
  const label = n => { const [y, m, d] = toIso(n).split('-'); return `${d}-${MONTHS[m - 1].slice(0, 3)}-${y}`; };
  const all = Array.from({ length: days }, (_, i) => first + i);
  const rows = [['Employee ID', 'Name', ...all.map(label)].map(v => ({ v, color: 'head' }))];
  const sites = sitesOf(staff);
  for (const site of sites) for (const key of SECTION_KEYS) {
    const people = inOrder(staff.filter(e => e.section === key && e.site === site));
    if (!people.length) continue;
    if (rows.length > 1) rows.push([], []);
    if (sites.length > 1) rows.push([null, `${site}: ${SECTIONS[key].label}`]);
    for (const s of people) rows.push([idCell(s), s.name, ...all.map(n => codeAt(s, n))].map(v => ({ v, color: s.color })));
  }
  return plainWorkbook(`Roster_${year}`, rows, [[1, 1, 14], [2, 2, 22], [3, days + 2, 12]], true);
}
/* ---------- The finished ZIP ---------- */
// Every HR file is opened again and checked before it goes in. Any mismatch stops the whole download.
const SHORT = MONTHS.map(m => m.slice(0, 3));
export function filePlan(staff) {
  return sitesOf(staff).flatMap(site => SECTION_KEYS.map((key, i) => ({
    site, key, i, people: inOrder(staff.filter(s => s.section === key && s.site === site)),
  }))).filter(f => f.people.length);
}
// One folder per site. Two names that Windows would treat as the same folder get a number, so no file replaces another.
export function siteFolders(sites) {
  const used = new Set(), out = new Map();
  for (const site of sites) {
    const base = [...site.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '-')].slice(0, 60).join('').replace(/^[. ]+|[. ]+$/g, '') || 'Site';
    let name = base;
    for (let i = 2; used.has(name.toLowerCase()); i++) name = `${base} (${i})`;
    used.add(name.toLowerCase()); out.set(site, name);
  }
  return out;
}
// month 0 means the whole year. Layout: Site_Roster_2027 / 01 Jan / 1) Jan Local Roster.xlsx
// Numbers are fixed (January 1-3, February 4-6, ...), so number 4 is February Local at every site.
export async function buildZip({ staff, templates, year, month, codeAt, onProgress = () => {} }) {
  const zip = new JSZip(), plan = filePlan(staff);
  const months = month ? [month] : MONTHS.map((_, i) => i + 1), total = months.length * plan.length;
  const folders = siteFolders(sitesOf(staff));
  let done = 0;
  for (const { site, key, i, people } of plan) {
    for (const m of months) {
      const name = `${(m - 1) * 3 + i + 1}) ${SHORT[m - 1]} ${SECTIONS[key].file} Roster.xlsx`;
      const bytes = await fillTemplate(templates[key], people, year, m, codeAt);
      const wrong = await checkFile(bytes, people, year, m, codeAt);
      if (wrong) throw new Error(`${site} ${name} didn't pass its check: ${wrong}. Nothing was downloaded.`);
      zip.file(`${folders.get(site)}_Roster_${year}/${String(m).padStart(2, '0')} ${SHORT[m - 1]}/${name}`, bytes);
      onProgress(++done, total, `${site}/${SHORT[m - 1]}/${name}`);
      await new Promise(r => setTimeout(r));
    }
  }
  if (!month) zip.file(`All_Staff_Roster_${year}.xlsx`, await yearRoster(staff, year, codeAt));
  const sites = sitesOf(staff), name = `${sites.length === 1 ? folders.get(sites[0]) + '_' : ''}Roster_${year}${month ? '_' + SHORT[month - 1] : ''}.zip`;
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), files: total, name };
}
