import test from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import FORMS from '../src/forms.js';
import * as C from '../src/core.js';
import { readRegistry, registryWorkbook } from '../src/registry.js';

const person = (color, section = 'local', level = ['Red', 'OfficeDay'].includes(color) ? 'E' : 'NE') => ({ id: color, idIsNumber: false, name: color, level, color, section, site: 'A' });
const none = { office: new Set(), plant: new Set() };
const anchors = { date: '2026-12-23', sites: { A: { orange: 'day' } } };
const week = (color, monday, level) => Array.from({ length: 7 }, (_, i) => C.codeFor(person(color, 'local', level), C.parseIso(monday) + i, anchors, none)).join(' ');

test('each colour group gets its codes', () => {
  assert.equal(week('Red', '2026-12-21'), 'NL2 NL2 NL2 NL2 NL2 RD RD');
  assert.equal(week('Orange', '2026-12-21'), 'NL1 NL1 NL1 NL1 NL1 NL10 RD');
  assert.equal(week('Yellow', '2026-12-21'), 'NL2 NL2 NL2 NL2 NL2 NL11 RD');
  assert.equal(week('Green', '2026-12-28'), 'NL1 NL1 NL1 NL1 NL1 NL10 RD');
});
test('level E in a rotating colour follows the colour with the office codes', () => {
  assert.equal(week('Yellow', '2026-12-21', 'E'), 'NL3 NL3 NL3 NL3 NL3 NL12 RD');
  assert.equal(week('Yellow', '2026-12-28', 'E'), 'NL1 NL1 NL1 NL1 NL1 OD RD');
  const holiday = { office: new Set([C.parseIso('2026-12-22')]), plant: new Set() };
  assert.equal(C.codeFor(person('Orange', 'local', 'E'), C.parseIso('2026-12-22'), anchors, holiday), 'PH');
  assert.equal(C.codeFor(person('Orange'), C.parseIso('2026-12-22'), anchors, holiday), 'NL1');
});
test('a manual arrangement uses each person\'s own start, and only at that site', () => {
  const manual = { date: '2026-12-23', sites: { A: { orange: 'day', manual: true }, B: { orange: 'day' } }, people: { Orange: { start: 'night' }, Yellow: { start: 'night' } } };
  const at = (emp, iso) => C.shiftOf(emp, C.parseIso(iso), manual);
  assert.deepEqual([at(person('Orange'), '2026-12-22'), at(person('Yellow'), '2026-12-22'), at(person('Orange'), '2026-12-29')], ['night', 'night', 'day']);
  assert.equal(at({ ...person('Orange'), site: 'B' }, '2026-12-22'), 'day');
});
test('shifts keep alternating across new year, also after a 53-week year', () => {
  for (let n = C.parseIso('2026-01-05'), i = 0; i < 520; i++, n += 7)
    assert.notEqual(C.shiftOf(person('Orange'), n, anchors), C.shiftOf(person('Orange'), n + 7, anchors), C.toIso(n));
});
test('Sunday holidays move to the next day that is free', () => {
  const list = [{ date: '2026-05-31', name: 'A', office: true, plant: false }, { date: '2026-06-01', name: 'B', office: true, plant: true }];
  assert.ok(C.expandHolidays(list, 'next').office.has(C.parseIso('2026-06-02')));
  assert.ok(!C.expandHolidays(list, 'next').plant.has(C.parseIso('2026-06-02')));
  assert.ok(!C.expandHolidays(list, 'monday').office.has(C.parseIso('2026-06-02')));
});
test('a replacement keeps moving past Monday to Friday holidays, separately for office and plant', () => {
  // Sunday 3 January 2027, then holidays on the days after it. Plant only has the Sunday and the Monday.
  const days = ['2027-01-03', '2027-01-04', '2027-01-05', '2027-01-06', '2027-01-07'];
  for (let n = 1; n <= days.length; n++) {
    const list = days.slice(0, n).map((date, i) => ({ date, name: date, office: true, plant: i < 2 }));
    const { office, plant } = C.expandHolidays(list, 'next'), sunday = C.parseIso(days[0]);
    assert.deepEqual([...office].sort(), Array.from({ length: n + 1 }, (_, i) => sunday + i));
    assert.equal(Math.max(...plant), sunday + Math.min(n, 2));
    assert.equal(C.codeFor(person('Red'), sunday + n, anchors, { office, plant }), 'PH');
  }
});
test('the staff registry reads back the same, with its anchors', async () => {
  const staff = [person('Red'), person('Orange'), { ...person('Yellow', 'gw'), id: '1200', idIsNumber: true }, { ...person('Orange', 'third', 'E'), id: 'B1', name: 'Bee & <Co>', site: 'B' }];
  const { staff: back, sites, notes } = await readRegistry(await registryWorkbook(staff, { A: 'Orange', B: 'B1' }));
  assert.deepEqual(back, C.inOrder(staff.slice(0, 3)).concat(staff[3]));
  assert.deepEqual([sites, notes], [{ A: 'Orange', B: 'B1' }, []]);
});
test('mistakes in the registry are reported, and a blank one is refused', async () => {
  const staff = [person('Green'), { ...person('Green'), level: '', section: '' }];
  const { staff: back, sites } = await readRegistry(await registryWorkbook(staff, { A: 'Green' }));
  assert.equal(sites.A, '');
  assert.equal(C.staffProblems(back).length, 3); // level, worker type, repeated ID
  await assert.rejects(readRegistry(await registryWorkbook([])), /empty/);
});
test('sites whose names differ only in capitals are one site, and every list is read', async () => {
  const at = (site, i) => ({ ...person('Orange'), id: `P${i}`, name: `P${i}`, site });
  const many = await readRegistry(await registryWorkbook(Array.from({ length: 70 }, (_, i) => at(`S${i}`, i))));
  assert.equal(C.sitesOf(many.staff).length, 70);
  const two = await readRegistry(await registryWorkbook([at('KJG', 1), at('kjg', 2)]));
  assert.deepEqual([C.sitesOf(two.staff), two.notes], [['KJG'], ['KJG is used for two lists. They were joined.']]);
  const odd = await readRegistry(await registryWorkbook([at('constructor', 1), at('__proto__', 2)], { constructor: 'P1' }));
  assert.deepEqual([odd.notes, odd.sites.constructor], [[], 'P1']);
});
test('no two sites share a folder', async () => {
  assert.deepEqual([...C.siteFolders(['A/B', 'A:B', 'a-b', '..', 'KJG']).values()], ['A-B', 'A-B (2)', 'a-b (3)', 'Site', 'KJG']);
  const templates = { local: await C.readTemplate(Buffer.from(FORMS.local, 'base64')) };
  const staff = [{ ...person('Red'), site: 'A/B' }, { ...person('Red'), id: '2', site: 'A:B' }];
  const z = await JSZip.loadAsync((await C.buildZip({ staff, templates, year: 2027, month: 1, codeAt: () => 'NL1' })).bytes);
  assert.equal(Object.keys(z.files).filter(f => f.endsWith('.xlsx')).length, 2);
});
test('hidden characters and Excel errors in the registry are caught', async () => {
  const staff = [person('Green'), { ...person('Green'), id: 'Green\u200b', name: 'Two\nLines_x000D_' }, { ...person('Red'), id: '#N/A' }];
  const { staff: back } = await readRegistry(await registryWorkbook(staff));
  assert.ok(back.some(s => s.name === 'Two Lines_x000D_')); // typed text stays as typed
  const found = C.staffProblems(back);
  assert.ok(found.some(x => /same employee ID/.test(x)) && found.some(x => /Excel error/.test(x)) && found.length === 2, found.join());
});
test('the registry is found when it isn\'t the first sheet', async () => {
  const zip = await JSZip.loadAsync(await registryWorkbook([person('Red')])), wb = await zip.file('xl/workbook.xml').async('string');
  zip.file('xl/workbook.xml', wb.replace(/(<sheet name="Staff Registry"[^>]*>)(<sheet [^>]*>)/, '$2$1'));
  assert.equal((await readRegistry(await zip.generateAsync({ type: 'uint8array' }))).staff.length, 1);
});
test('an anchor who shares a name is saved by employee ID', async () => {
  const staff = [person('Orange'), { ...person('Orange'), id: 'second' }];
  const { sites, notes } = await readRegistry(await registryWorkbook(staff, { A: 'second' }));
  assert.deepEqual([sites, notes], [{ A: 'second' }, []]);
});
test('each site keeps its own rotation', () => {
  const anchors = { date: '2026-12-23', sites: { A: { orange: 'day' }, B: { orange: 'night' } } }, n = C.parseIso('2026-12-22');
  assert.equal(C.codeFor(person('Orange'), n, anchors, none), 'NL1');
  assert.equal(C.codeFor({ ...person('Orange'), site: 'B' }, n, anchors, none), 'NL2');
});
test('files follow Site_Roster_year / month / number, and empty ones are skipped', async () => {
  const staff = [person('Red'), person('Orange', 'gw'), { ...person('Green', 'third'), id: 'G', site: 'B' }], templates = {};
  for (const k of C.SECTION_KEYS) templates[k] = await C.readTemplate(Buffer.from(FORMS[k], 'base64'));
  const make = async month => { const z = await C.buildZip({ staff, templates, year: 2027, month, codeAt: () => 'NL1' }); return [z.name, Object.keys((await JSZip.loadAsync(z.bytes)).files).filter(f => f.endsWith('.xlsx'))]; };
  assert.deepEqual(await make(2), ['Roster_2027_Feb.zip', ['A_Roster_2027/02 Feb/4) Feb Local Roster.xlsx', 'A_Roster_2027/02 Feb/5) Feb Foreign Roster.xlsx', 'B_Roster_2027/02 Feb/6) Feb Sundry Roster.xlsx']]);
  const [name, files] = await make(0);
  assert.equal(name, 'Roster_2027.zip'); assert.equal(files.length, 37);
  assert.ok(files.includes('A_Roster_2027/12 Dec/34) Dec Local Roster.xlsx'));
});
test('office day staff work days only, with every other Saturday off', () => {
  const at = (iso, sat, hours) => C.codeFor(person('OfficeDay'), C.parseIso(iso), { date: '2026-12-23', sites: {}, people: { OfficeDay: { sat, hours } } }, none);
  assert.deepEqual(['2026-12-26', '2027-01-02', '2027-01-09'].map(d => at(d, 'off', 'NL1')), ['OD', 'NL10', 'OD']);
  assert.deepEqual(['2026-12-26', '2027-01-02'].map(d => at(d, 'work', 'NL2')), ['NL11', 'OD']);
  assert.equal(at('2026-12-30', 'off', 'NL1'), 'NL1');
  assert.equal(at('2026-12-27', 'off', 'NL1'), 'RD');
});
