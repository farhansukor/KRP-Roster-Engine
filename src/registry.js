// The staff registry: the one Excel layout this program reads its staff from, and writes.
// Sheet 1 has one block of columns per site, side by side:
//   Add | Employee ID | Employee Name | Level | Worker Type | Group
// with the site name and its anchor person above the headings.
import JSZip from 'jszip';
import { COLORS, GROUPS, LEVELS, SECTIONS, SECTION_KEYS, colLetter, encode, findSheet, inOrder, rotates, sitesOf, str } from './core.js';

const SHEET = 'Staff Registry', ROWS = 150, SITE = 4, ANCHOR = 5, HEAD = 7, FIRST = HEAD + 1, WIDTH = 7;
const HEADINGS = ['Add', 'Employee ID', 'Employee Name', 'Level', 'Worker Type', 'Group'];
const same = (a, b) => str(a).toLowerCase() === b.toLowerCase();
// Pasted text can carry line breaks and characters nobody can see, which would hide a repeated ID or a wrong name.
const clean = v => str(str(v).replace(/[\u00ad\u200b\u2060\ufeff]/g, '').replace(/[\u0000-\u001f\u007f\u00a0]+/g, ' '));
const cleanId = v => clean(v).replace(/[\u200c-\u200f]/g, '');

/* ---------- Reading ---------- */
export const isRegistry = rows => [...rows.values()].some(r => Object.values(r).some(v => same(v, 'Employee ID')) && Object.values(r).some(v => same(v, 'Level')));

// Returns { staff, sites: { [site]: anchor's employee ID }, notes }.
export async function readRegistry(bytes) {
  const rows = await findSheet(bytes, isRegistry), staff = [], sites = new Map(), notes = [], last = [...rows.keys()].reduce((a, b) => Math.max(a, b), 0);
  const head = [...rows].find(([, r]) => Object.values(r).some(v => same(v, 'Employee ID')) && Object.values(r).some(v => same(v, 'Level')))?.[0];
  if (!head) throw new Error('This isn\'t the staff registry. It needs the headings Employee ID, Employee Name, Level, Worker Type and Group.');
  const inHead = new Set(Object.keys(rows.get(head))), letters = [];
  for (let i = 1; inHead.size; i++) { letters.push(colLetter(i)); inHead.delete(colLetter(i)); }
  letters.push(colLetter(letters.length + 1)); // the site name sits one column right of the first heading
  const starts = letters.map((c, i) => i).filter(i => same(rows.get(head)[letters[i]], 'Employee ID'));
  starts.forEach((start, b) => {
    const cols = {};
    for (let i = start; i < (starts[b + 1] ?? letters.length); i++) {
      const k = HEADINGS.find(h => same(rows.get(head)[letters[i]], h));
      if (k) cols[k] ??= letters[i];
    }
    const missing = HEADINGS.slice(1).filter(h => !cols[h]);
    let site = '', anchor = '';
    for (let r = 1; r < head; r++) {
      const row = rows.get(r) || {}, value = clean(row[letters[start + 1]]);
      if (same(row[letters[start]], 'Site')) site = value;
      if (same(row[letters[start]], 'Anchor')) anchor = value;
    }
    // KJG and kjg are one site: Windows would put both in the same folder.
    site = [...sites.keys()].find(s => same(s, site)) ?? site;
    const people = [];
    for (let r = head + 1; r <= last; r++) {
      const row = rows.get(r) || {}, get = h => clean(row[cols[h]]), id = cleanId(row[cols['Employee ID']]), name = get('Employee Name');
      if (!id && !name) continue;
      const type = get('Worker Type'), group = get('Group'), level = get('Level').toUpperCase();
      people.push({
        id, idIsNumber: typeof row[cols['Employee ID']] === 'number', name, site,
        level: LEVELS.includes(level) ? level : '',
        section: SECTION_KEYS.find(k => same(type, SECTIONS[k].file)) || '',
        color: COLORS.find(c => same(group, GROUPS[c])) || '',
      });
    }
    if (!people.length) return;
    if (missing.length) notes.push(`${site || 'A site'}: the heading ${missing.join(', ')} is missing.`);
    if (!site) notes.push(`${colLetter(start + 2)}${SITE}: type the site name above ${people[0].name || people[0].id}'s list.`);
    if (site && sites.has(site)) notes.push(`${site} is used for two lists. They were joined.`);
    staff.push(...inOrder(people));
    const matches = people.filter(p => same(p.name, anchor) || same(p.id, anchor));
    if (!anchor || matches.length === 1 && rotates(matches[0])) sites.set(site, sites.get(site) || matches[0]?.id || '');
    else {
      sites.set(site, sites.get(site) || '');
      notes.push(`${site}: the anchor ${anchor} ${!matches.length ? "isn't in the list" : matches.length > 1 ? 'matches more than one person' : "isn't in the Orange or Yellow group"}. Choose another on the Shifts tab.`);
    }
  });
  if (!staff.length) throw new Error('This staff registry is empty. Add your staff to it first.');
  return { staff, sites: Object.fromEntries(sites), notes };
}

/* ---------- Writing ---------- */
const RGB = { Red: 'FFD6DCE5', OfficeDay: 'FF92D050', Yellow: 'FFFFFF00', Orange: 'FFFFC000', Green: 'FF9DC3E6' };
const STYLE = { plain: 0, title: 1, hint: 2, label: 3, input: 4, head: 5, body: 6, center: 7, add: 8, wrap: 9, group: 10 }; // group + index of the colour
const GUIDE = [
  ['Add a person', 'title'],
  ['1. Go to the bottom of the site\'s list and click + Add.', 'wrap'],
  ['2. Type the employee ID and name, then choose the Level, Worker Type and Group. + Add moves down by itself.', 'wrap'],
  ['To remove a person, select their cells from Employee ID to Group and press Delete. An empty row does no harm.', 'wrap'],
  ['A red cell is still missing, or its employee ID is used twice.', 'wrap'], [''],
  ['Site and Anchor', 'title'],
  ['Site: the name used for the folder, as in SiteName_Roster_2027. To add a site, fill in the empty list on the right.', 'wrap'],
  ['Anchor: one person in the Orange or Yellow group. The program asks which shift this person is on. Everyone at the site with the same colour works that shift, and the other colour works the opposite.', 'wrap'], [''],
  ['Level', 'title'],
  ['E: follows the Office holidays. NE: follows the Plant holidays.', 'wrap'], [''],
  ['Group', 'title'],
  ['Office hours', 'Red', 'Monday to Friday, day. Saturday and Sunday are rest days.'],
  ['Office day', 'OfficeDay', 'Day shift only, with every other Saturday off.'],
  ['Yellow', 'Yellow', 'One week day, one week night. Always the opposite of Orange.'],
  ['Orange', 'Orange', 'One week day, one week night. Always the opposite of Yellow.'],
  ['Day only', 'Green', 'Day shift, Monday to Saturday.'],
  ['In Yellow and Orange, level E has the Saturday off in day weeks.', 'wrap'],
];

// anchors: { [site]: employee ID }. With no staff it makes a blank registry.
export async function registryWorkbook(staff, anchors = {}) {
  const blocks = sitesOf(staff).map(site => {
    const people = SECTION_KEYS.flatMap(k => inOrder(staff.filter(s => s.site === site && s.section === k))).concat(staff.filter(s => s.site === site && !SECTIONS[s.section]));
    const who = people.find(p => p.id === anchors[site]), unique = who && people.filter(p => same(p.name, who.name)).length === 1;
    return { site, people, anchor: (unique ? who.name : who?.id) || '' };
  });
  do blocks.push({ site: '', people: [], anchor: '' }); while (blocks.length < 4);
  const rowsPer = Math.max(ROWS, ...blocks.map(b => b.people.length + 50)), end = FIRST + rowsPer - 1;
  const cells = new Map(); // row -> [[column number, xml]]
  const put = (r, c, style, v, formula) => {
    const ref = `r="${colLetter(c)}${r}" s="${style}"`, f = formula ? `<f>${encode(formula)}</f>` : '';
    const xml = v === '' && !f ? `<c ${ref}/>` : typeof v === 'number' ? `<c ${ref}>${f}<v>${v}</v></c>`
      : f ? `<c ${ref} t="str">${f}<v>${encode(v)}</v></c>` : `<c ${ref} t="inlineStr"><is><t xml:space="preserve">${encode(v)}</t></is></c>`;
    cells.set(r, [...(cells.get(r) || []), xml]);
  };
  const at = (b, i) => b * WIDTH + i + 1, col = (b, i) => colLetter(at(b, i));
  const range = i => blocks.map((_, b) => `${col(b, i)}${FIRST}:${col(b, i)}${end}`).join(' ');
  put(1, 1, STYLE.title, 'Staff Registry');
  put(2, 1, STYLE.hint, 'Click + Add at the bottom of a list to add a person. Choose Level, Worker Type and Group from the dropdowns.');
  blocks.forEach((x, b) => { put(SITE, at(b, 1), STYLE.label, 'Site'); put(SITE, at(b, 2), STYLE.input, x.site); });
  blocks.forEach((x, b) => { put(ANCHOR, at(b, 1), STYLE.label, 'Anchor'); put(ANCHOR, at(b, 2), STYLE.input, x.anchor); });
  blocks.forEach((_, b) => HEADINGS.forEach((h, i) => put(HEAD, at(b, i), STYLE.head, h)));
  for (let r = FIRST; r <= end; r++) blocks.forEach(({ people }, b) => {
    const p = people[r - FIRST], n = people.length, id = col(b, 1), name = col(b, 2), filled = q => `${id}${q}&${name}${q}<>""`;
    const add = `HYPERLINK("#'${SHEET}'!${id}${r}","+ Add")`;
    // A filled row shows its number, and the first empty row below shows + Add.
    put(r, at(b, 0), STYLE.add, p ? r - FIRST + 1 : r - FIRST === n ? '+ Add' : '',
      `IF(${filled(r)},ROW()-${HEAD},${r === FIRST ? add : `IF(${filled(r - 1)},${add},"")`})`);
    put(r, at(b, 1), STYLE.body, p ? (p.idIsNumber ? Number(p.id) : p.id) : '');
    put(r, at(b, 2), STYLE.body, p?.name ?? '');
    put(r, at(b, 3), STYLE.center, p?.level ?? '');
    put(r, at(b, 4), STYLE.center, SECTIONS[p?.section]?.file ?? '');
    put(r, at(b, 5), STYLE.center, GROUPS[p?.color] ?? '');
  });

  // Conditional formats: 0 = missing or repeated, 1... = group colours.
  let priority = 0;
  const rule = (sqref, formula, dxf) => `<conditionalFormatting sqref="${sqref}"><cfRule type="expression" dxfId="${dxf}" priority="${++priority}" stopIfTrue="1"><formula>${encode(formula)}</formula></cfRule></conditionalFormatting>`;
  const count = ref => blocks.map((_, b) => `COUNTIF($${col(b, 1)}$${FIRST}:$${col(b, 1)}$${end},${ref})`).join('+');
  const formats = blocks.map((_, b) => {
    const [id, name, group] = [1, 2, 5].map(i => col(b, i)), all = `${id}${FIRST}:${group}${end}`;
    return rule(all, `AND($${id}${FIRST}&$${name}${FIRST}<>"",${id}${FIRST}="")`, 0) +
      rule(`${id}${FIRST}:${id}${end}`, `AND(${id}${FIRST}<>"",${count(`${id}${FIRST}`)}>1)`, 0) +
      COLORS.map((c, i) => rule(all, `$${group}${FIRST}="${GROUPS[c]}"`, i + 1)).join('');
  }).join('');
  const list = (sqref, source, title, message) => `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorTitle="${title}" error="${message}" sqref="${sqref}"><formula1>${encode(source)}</formula1></dataValidation>`;
  const quoted = l => `"${l.join(',')}"`;
  const validations = [
    list(range(3), quoted(LEVELS), 'Level', 'Choose E or NE.'),
    list(range(4), quoted(SECTION_KEYS.map(k => SECTIONS[k].file)), 'Worker Type', 'Choose Local, Foreign or Sundry.'),
    list(range(5), quoted(COLORS.map(c => GROUPS[c])), 'Group', 'Choose a group from the list.'),
    ...blocks.map((_, b) => list(`${col(b, 2)}${ANCHOR}`, `$${col(b, 2)}$${FIRST}:$${col(b, 2)}$${end}`, 'Anchor', 'Choose a name from this site.')),
  ];
  const widths = [7, 13, 30, 8, 13, 13, 4];
  const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const rowsXml = map => [...map].sort((a, b) => a[0] - b[0]).map(([r, c]) => `<row r="${r}">${c.join('')}</row>`).join('');
  const sheet1 = `${x}<worksheet ${ns}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><pane ySplit="${HEAD}" topLeftCell="A${FIRST}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="B${FIRST}" sqref="B${FIRST}"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>
<cols>${blocks.flatMap((_, b) => widths.map((w, i) => `<col min="${at(b, i)}" max="${at(b, i)}" width="${w}" customWidth="1"/>`)).join('')}</cols><sheetData>${rowsXml(cells)}</sheetData>${formats}<dataValidations count="${validations.length}">${validations.join('')}</dataValidations><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/><ignoredErrors><ignoredError sqref="${range(1)}" numberStoredAsText="1"/></ignoredErrors></worksheet>`;
  cells.clear();
  GUIDE.forEach(([text, style, more], i) => {
    put(i + 1, 1, COLORS.includes(style) ? STYLE.group + COLORS.indexOf(style) : STYLE[style] ?? 0, text);
    if (more) put(i + 1, 2, STYLE.wrap, more);
  });
  const merges = GUIDE.map(([, style], i) => (style === 'wrap' ? `<mergeCell ref="A${i + 1}:B${i + 1}"/>` : '')).filter(Boolean);
  const tall = xml => GUIDE.reduce((s, [t], i) => (t.length > 100 ? s.replace(`<row r="${i + 1}">`, `<row r="${i + 1}" ht="${15 * Math.ceil(t.length / 95)}" customHeight="1">`) : s), xml);
  const sheet2 = `${x}<worksheet ${ns}><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols><col min="1" max="1" width="18" customWidth="1"/><col min="2" max="2" width="80" customWidth="1"/></cols><sheetData>${tall(rowsXml(cells))}</sheetData><mergeCells count="${merges.length}">${merges.join('')}</mergeCells></worksheet>`;

  const fill = rgb => `<fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/><bgColor indexed="64"/></patternFill></fill>`;
  const font = (extra, size = 11) => `<font>${extra.replace(/<color.*/, '')}<sz val="${size}"/>${extra.match(/<color.*/)?.[0] || ''}<name val="Calibri"/><family val="2"/></font>`;
  const xf = (f, fl, b, align = '') => `<xf numFmtId="0" fontId="${f}" fillId="${fl}" borderId="${b}" xfId="0" applyFont="1" applyFill="1" applyBorder="1"${align ? ` applyAlignment="1"><alignment ${align}/></xf>` : '/>'}`;
  const line = side => `<${side} style="thin"><color rgb="FFBFC9CD"/></${side}>`;
  const styles = `${x}<styleSheet ${ns}><fonts count="6">${font('')}${font('<b/>', 14)}${font('<color rgb="FF566870"/>')}${font('<b/>')}${font('<b/><color rgb="FFFFFFFF"/>')}${font('<color rgb="FF17607A"/>')}</fonts>
<fills count="${COLORS.length + 4}"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('FF174A5B')}${fill('FFFFF6DA')}${COLORS.map(c => fill(RGB[c])).join('')}</fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${['left', 'right', 'top', 'bottom'].map(line).join('')}<diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="${10 + COLORS.length}">${[xf(0, 0, 0), xf(1, 0, 0), xf(2, 0, 0), xf(3, 0, 0), xf(3, 3, 1, 'horizontal="left"'), xf(4, 2, 1, 'horizontal="center"'), xf(0, 0, 1, 'horizontal="left"'), xf(0, 0, 1, 'horizontal="center"'), xf(5, 0, 1, 'horizontal="center"'), xf(0, 0, 0, 'vertical="top" wrapText="1"'), ...COLORS.map((_, i) => xf(3, i + 4, 1))].join('')}</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
<dxfs count="${COLORS.length + 1}">${['FFF4A79D', ...COLORS.map(c => RGB[c])].map(c => `<dxf><fill><patternFill patternType="solid"><fgColor rgb="${c}"/><bgColor rgb="${c}"/></patternFill></fill></dxf>`).join('')}</dxfs></styleSheet>`;

  const zip = new JSZip(), R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', P = 'http://schemas.openxmlformats.org/package/2006', M = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  zip.file('[Content_Types].xml', `${x}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${M}.sheet.main+xml"/>${[1, 2].map(n => `<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${M}.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="${M}.styles+xml"/></Types>`);
  zip.file('_rels/.rels', `${x}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `${x}<workbook ${ns} xmlns:r="${R}"><sheets><sheet name="${SHEET}" sheetId="1" r:id="rId1"/><sheet name="How to use" sheetId="2" r:id="rId2"/></sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', `${x}<Relationships xmlns="${P}/relationships">${[1, 2].map(n => `<Relationship Id="rId${n}" Type="${R}/worksheet" Target="worksheets/sheet${n}.xml"/>`).join('')}<Relationship Id="rId3" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  zip.file('xl/worksheets/sheet1.xml', sheet1);
  zip.file('xl/worksheets/sheet2.xml', sheet2);
  zip.file('xl/styles.xml', styles);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}
