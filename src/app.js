import * as C from './core.js';
import { readHolidayPdf } from './holiday-pdf.js';
import { boot, runScreen, running } from './fx.js';
import FORMS from './forms.js';
import { isRegistry, readRegistry, registryWorkbook } from './registry.js';

/* ---------- State: only in memory, so every visit starts empty ---------- */
const now = new Date();
const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}-${String(now.getDate()).padStart(2, '0')}`;
const fresh = () => ({
  year: now.getMonth() >= 9 ? now.getFullYear() + 1 : now.getFullYear(),
  staff: [], staffFile: '', staffNotes: [], holidays: [], holidayFiles: {}, holidayNotes: {}, rule: 'next',
  anchor: { date: today, sites: Object.create(null), people: Object.create(null) }, site: '', theme: 'hacker', templates: {}, edits: {}, period: null, // period: null = not chosen, 0 = whole year, 1-12 = one month; site: '' = all sites
});
const BUILT_IN = {};
for (const k of C.SECTION_KEYS) BUILT_IN[k] = await C.readTemplate(Uint8Array.from(atob(FORMS[k]), c => c.charCodeAt(0)));
let S = fresh(), T = { ...BUILT_IN }, tab = 'files', month = 1, busy = '', unsaved = false, find = '', lastZip = null;

// Earlier versions remembered files in the browser. Remove anything they left behind.
try { indexedDB.deleteDatabase('roster-generator'); } catch { /* storage is off, so there is nothing to remove */ }
// Closing or refreshing loses the work, so the browser asks first if files haven't been made since the last change.
addEventListener('beforeunload', e => { if (unsaved) e.preventDefault(); });
// The Back button can bring back the old page as it was. Start fresh then too.
addEventListener('pageshow', e => { if (e.persisted) location.reload(); });

/* ---------- Helpers ---------- */
const $ = q => document.querySelector(q);
const esc = s => String(s).replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const plural = (n, one, many = one + 's') => `${n} ${n === 1 ? one : many}`;
const nice = n => { const [y, m, d] = C.toIso(n).split('-'); return `${C.dayName(n).slice(0, 3)} ${+d} ${C.MONTHS[m - 1].slice(0, 3)} ${y}`; };
const options = (list, value) => list.map(([v, t]) => `<option value="${esc(v)}"${String(v) === String(value) ? ' selected' : ''}>${esc(t)}</option>`).join('');
let toastTimer;
// With undo, the message stays longer and has an Undo button.
const toast = (m, undo) => {
  const el = $('#toast'); el.textContent = m; clearTimeout(toastTimer);
  if (undo) { const b = Object.assign(document.createElement('button'), { className: 'link', textContent: 'Undo', onclick: () => { undo(); el.textContent = ''; changed(); } }); el.append(' ', b); }
  toastTimer = setTimeout(() => { el.textContent = ''; }, undo ? 9000 : 5000);
};
function download(bytes, name, type) {
  const a = Object.assign(document.createElement('a'), { href: URL.createObjectURL(new Blob([bytes], { type })), download: name });
  document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const inYear = h => h.date.startsWith(String(S.year));
const holidayYears = () => [...new Set(S.holidays.filter(h => h.date).map(h => h.date.slice(0, 4)))].sort();
// True when holiday PDFs were added, but there are no holidays for the roster year.
const yearClash = () => Object.keys(S.holidayFiles).length > 0 && S.holidays.length > 0 && !S.holidays.some(inYear);
const CLASH = 'The roster year and the public holiday PDF do not tally.';
const holidaySets = () => C.expandHolidays(S.holidays.filter(h => h.date), S.rule);
const editKey = (emp, n) => `${C.keyOf(emp)}|${C.toIso(n)}`;
const makeCodeAt = sets => (emp, n) => S.edits[editKey(emp, n)] || C.codeFor(emp, n, S.anchor, sets);
const editsThisYear = () => {
  const ids = new Set(chosen().map(C.keyOf));
  return Object.keys(S.edits).filter(k => { const i = k.lastIndexOf('|'); return k.slice(i + 1, i + 5) === String(S.year) && ids.has(k.slice(0, i)); });
};

const chosen = () => S.staff.filter(s => !S.site || s.site === S.site); // the staff of the site being worked on
const rotating = site => C.inOrder(S.staff.filter(s => s.site === site && C.rotates(s)));
const officeDay = () => chosen().filter(s => s.color === 'OfficeDay');
const isNight = (s, c) => c === 'NL3' || c === 'NL12' || (s.level !== 'E' && (c === 'NL2' || c === 'NL11'));
const siteName = site => site || 'The unnamed site';
const anchorOf = site => { const l = rotating(site), id = C.siteAnchor(S.anchor, site).anchor; return l.find(s => C.keyOf(s) === id) || l.find(s => s.color === 'Orange') || l[0]; };
const flip = v => (v === 'day' ? 'night' : v === 'night' ? 'day' : '');

/* ---------- What still stops a download ---------- */
function problems() {
  const p = { files: [], staff: [], holidays: [], shifts: [], roster: [] };
  if (!S.staff.length) p.files.push('Add your staff registry (Excel).');
  if (!S.holidays.length) p.files.push('Add the public holiday calendar (PDF).');
  p.staff = C.staffProblems(chosen());
  if (S.staff.length) {
    const mine = S.holidays.filter(inYear);
    if (!mine.length && S.holidays.length) p.holidays.push(`${yearClash() ? `${CLASH} ` : ''}There are no public holidays for ${S.year} yet.${holidayYears().length ? ` You have ${holidayYears().join(', ')}.` : ''}`);
    else if (mine.length) for (const col of ['office', 'plant']) if (!mine.some(h => h[col])) p.holidays.push(`No holiday is ticked for ${col} staff.`);
    if (S.holidays.some(h => !h.date)) p.holidays.push('A holiday has no date.');
    if (!S.anchor.date) p.shifts.push('Choose a date.');
    for (const site of C.sitesOf(chosen())) {
      if (C.siteAnchor(S.anchor, site).manual) for (const s of rotating(site)) { if (!C.startShift(s, S.anchor)) p.shifts.push(`Choose day or night for ${s.name || s.id}.`); }
      else if (rotating(site).length && !C.siteAnchor(S.anchor, site).orange) p.shifts.push(`${siteName(site)}: choose the shift for ${anchorOf(site).name || anchorOf(site).id}.`);
    }
    for (const s of officeDay()) if (!C.personAnchor(S.anchor, C.keyOf(s)).sat) p.shifts.push(`Choose whether ${s.name || s.id} is off on the Saturday of that week.`);
  }
  if (S.period === null && !Object.values(p).flat().length) p.roster.push('Choose one month or the whole year.');
  return p;
}
const note = (list, title, bad) => (list.length ? `<div class="note${bad ? ' bad' : ''}"><strong>${title}</strong><ul>${list.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '');

/* ---------- Tabs ---------- */
const TABS = { files: 'Files', staff: 'Staff', holidays: 'Holidays', shifts: 'Shifts', roster: 'Roster' };
const views = {
  files(p) {
    const years = holidayYears(), slot = (title, have, name, hint, kind) => `<section class="slot${have ? ' have' : ''}"><h3>${have ? '<span class="good">✓</span> ' : ''}${title}</h3>${name.map(x => `<p>${esc(x)}</p>`).join('')}<p class="soft">${hint}</p>
        <button class="${have ? '' : 'main'}" data-do="browse" data-kind="${kind}">${have ? 'Replace or add' : 'Choose file'}</button></section>`;
    return `<h2>Add your two files</h2>
      <p>Choose them here, or drop them anywhere on this page. They stay on this device, and they're forgotten when you close or refresh the page.</p>
      <div class="slots" id="drop">
        ${slot('Staff registry (Excel)', S.staff.length, S.staffFile ? [S.staffFile] : [], S.staff.length ? `${plural(S.staff.length, 'person', 'people')} at ${plural(C.sitesOf(S.staff).length, 'site')}` : 'Your staff, by site', '.xlsx')}
        ${slot('Public holidays (PDF)', years.length, years.map(y => S.holidayFiles[y] || `${y}, typed in by hand`), years.length ? years.map(y => `${y}: ${plural(S.holidays.filter(h => h.date.startsWith(y)).length, 'holiday')}`).join(', ') : "HR's holiday calendar", '.pdf')}
        <input type="file" id="file" multiple accept=".xlsx,.pdf" hidden></div>
      <p>Setting up a new site or a new list? <button class="link" data-do="blank">Download a blank staff registry</button></p>
      <details${Object.keys(S.templates).length ? ' open' : ''}><summary>HR changed its Excel form?</summary>
        <p>HR's current forms are built in. If HR sends you a new form, add it here too. The file name needs the word Local, Foreign or Sundry.</p>
        ${Object.entries(S.templates).length ? `<p>Using your own form for: ${Object.entries(S.templates).map(([k, t]) => `${C.SECTIONS[k].label.toLowerCase()} (${esc(t.name)})`).join(', ')}. <button class="link" data-do="builtIn">Go back to the built-in forms</button></p>` : ''}</details>
      <div class="row"><button class="link" data-do="restart">Start over</button></div>`;
  },
  staff(p) {
    if (!S.staff.length) return `<h2>Staff</h2><p>Add your staff registry on the Files tab first.</p>`;
    const row = s => { const i = S.staff.indexOf(s); return `<tr data-q="${esc(`${s.name} ${s.id}`.toLowerCase())}"><td class="full" data-l="Name"><input aria-label="Name" data-staff="${i}" data-k="name" value="${esc(s.name)}"></td>
        <td data-l="Employee ID"><input aria-label="Employee ID" data-staff="${i}" data-k="id" value="${esc(s.id)}"></td>
        <td data-l="Level"><select aria-label="Level" data-staff="${i}" data-k="level">${options([['', 'Choose'], ...C.LEVELS.map(l => [l, l])], s.level)}</select></td>
        <td data-l="Worker type"><select aria-label="Worker type" data-staff="${i}" data-k="section">${options([['', 'Choose'], ...C.SECTION_KEYS.map(k => [k, C.SECTIONS[k].file])], s.section)}</select></td>
        <td data-l="Group"><select aria-label="Group" class="c-${s.color}" data-staff="${i}" data-k="color">${options([['', 'Choose'], ...C.COLORS.map(c => [c, C.GROUPS[c]])], s.color)}</select></td>
        <td data-l="Site"><select aria-label="Site" data-staff="${i}" data-k="site">${options(C.sitesOf(S.staff).map(x => [x, siteName(x)]), s.site)}</select></td>
        <td><button class="link" data-do="dropStaff" data-i="${i}" aria-label="Remove ${esc(s.name)}">Remove</button></td></tr>`; };
    return `<h2>Staff</h2><p>Changes here don't change your Excel file, so save a new copy when you're done.</p>
      <div class="row"><input type="search" class="search" id="find" placeholder="Search name or ID" aria-label="Search name or ID" value="${esc(find)}"><button data-do="saveStaff">Save staff registry as Excel</button></div>
      ${note(p.staff, 'Fix these first', true)}${note(S.staffNotes, `Found in ${esc(S.staffFile)}`)}
      ${C.sitesOf(chosen()).map(x => { const l = S.staff.filter(s => s.site === x); return `<h3>${esc(siteName(x))} <span class="soft">${plural(l.length, 'person', 'people')}</span></h3>
        <div class="scroll"><table class="list people stack"><thead><tr><th>Name</th><th>Employee ID</th><th>Level</th><th>Worker type</th><th>Group</th><th>Site</th><th></th></tr></thead><tbody>${l.map(row).join('')}</tbody></table></div>
        <div class="row"><button data-do="addStaff" data-site="${esc(x)}">+ Add to ${esc(siteName(x))}</button></div>`; }).join('')}
      <h3>What the groups mean</h3>
      <table class="list"><tbody>${[['Red', 'Monday to Friday, day. Level E works NL2 (0900-1800).'], ['OfficeDay', 'Day shift only, with every other Saturday off.'],
        ['Yellow', 'One week day, one week night. Always the opposite of Orange at the same site.'], ['Orange', 'One week day, one week night. Follows the anchor person set on the Shifts tab.'],
        ['Green', 'NL1, with NL10 on Saturday.']].map(([c, t]) => `<tr><td><span class="chip c-${c}">${C.GROUPS[c]}</span></td><td>${t}</td></tr>`).join('')}</tbody></table>
      <p class="soft">Level E follows the office holidays and level NE the plant holidays. In Yellow and Orange, level E works NL1 with Saturday off, then NL3 with NL12 on Saturday. Level NE works NL1 and NL10, then NL2 and NL11.</p>`;
  },
  holidays(p) {
    const replacements = holidaySets().replacements.filter(r => C.toIso(r.to).startsWith(String(S.year)));
    const shown = S.holidays.map((h, i) => [h, i]).filter(([h]) => !h.date || inYear(h));
    const who = r => (r.office && r.plant ? 'E and NE' : r.office ? 'E only' : 'NE only');
    return `<h2>Public holidays for ${S.year}</h2><p>Check these against the company list. Office holidays are for level E and plant holidays are for level NE.</p>
      ${note(p.holidays, 'Fix these first', true)}${note(S.holidayNotes[S.year] || [], 'Check these')}
      ${shown.length ? `<div class="scroll"><table class="list stack"><thead><tr><th>Date</th><th>Day</th><th>Holiday</th><th>Office (E)</th><th>Plant (NE)</th><th></th></tr></thead><tbody>
      ${shown.map(([h, i]) => `<tr><td data-l="Date"><input type="date" aria-label="Date" data-hol="${i}" data-k="date" value="${esc(h.date)}"></td><td data-l="Day">${h.date ? C.dayName(C.parseIso(h.date)) : ''}</td>
        <td class="full" data-l="Holiday"><input aria-label="Holiday" data-hol="${i}" data-k="name" value="${esc(h.name)}"></td>
        <td data-l="Office (E)"><input type="checkbox" aria-label="Office (E)" data-hol="${i}" data-k="office"${h.office ? ' checked' : ''}></td>
        <td data-l="Plant (NE)"><input type="checkbox" aria-label="Plant (NE)" data-hol="${i}" data-k="plant"${h.plant ? ' checked' : ''}></td>
        <td><button class="link" data-do="dropHol" data-i="${i}" aria-label="Remove ${esc(h.name)}">Remove</button></td></tr>`).join('')}</tbody></table></div>` : ''}
      <div class="row"><button data-do="addHol">Add a holiday</button></div>
      <h3>Replacement days for Sunday holidays</h3>
      ${replacements.length ? `<ul>${replacements.map(r => `<li>${esc(r.name)}: ${nice(r.from)} moves to <strong>${nice(r.to)}</strong> (${who(r)})</li>`).join('')}</ul>` : '<p class="soft">No holiday falls on a Sunday.</p>'}
      <fieldset><legend>If that Monday is already a holiday</legend>
        <label class="pick"><input type="radio" name="rule" value="next"${S.rule === 'next' ? ' checked' : ''}>Move to the next working day</label>
        <label class="pick"><input type="radio" name="rule" value="monday"${S.rule === 'monday' ? ' checked' : ''}>No extra day</label></fieldset>`;
  },
  shifts(p) {
    const sites = C.sitesOf(chosen()).filter(x => rotating(x).length), dayStaff = officeDay();
    if (!sites.length && !dayStaff.length) return `<h2>Who is on which shift?</h2><p>${S.staff.length ? 'Nobody here changes shift.' : 'Add your staff registry on the Files tab first.'}</p>`;
    const date = S.anchor.date && C.parseIso(S.anchor.date), monday = date && date - C.weekday(date), saturday = date && monday + 5;
    const pick = (name, data, value, list) => list.map(([v, t]) => `<label class="pick"><input type="radio" name="${name}" ${data} value="${v}"${value === v ? ' checked' : ''}>${t}</label>`).join('');
    const personPick = (s, key, list) => pick(`${key}-p${S.staff.indexOf(s)}`, `data-person="${esc(C.keyOf(s))}" data-pick="${key}"`, C.personAnchor(S.anchor, C.keyOf(s))[key], list);
    const DAY_NIGHT = [['day', 'Day'], ['night', 'Night']];
    const chips = l => l.map(s => `<span class="chip c-${s.color}">${esc(s.name || s.id)}</span>`).join(' ') || '<span class="soft">Nobody</span>';
    const siteBlock = (site, i) => {
      const a = C.siteAnchor(S.anchor, site), l = rotating(site), who = anchorOf(site), on = v => l.filter(s => C.startShift(s, S.anchor) === v);
      return `<section class="card"><h3>${esc(siteName(site))}</h3>
        ${pick(`mode-${i}`, `data-site="${esc(site)}" data-set="manual"`, a.manual ? 'manual' : 'anchor', [['anchor', 'Follow an anchor'], ['manual', 'Arrange manually']])}
        ${a.manual ? `<p>Choose each person's shift for that week. They still swap every week after it. To change single days, use the Roster tab.</p>
          <div class="scroll"><table class="list manual"><tbody>${l.map(s => `<tr><td><span class="chip c-${s.color}">${esc(s.name || s.id)}</span></td><td>${personPick(s, 'start', DAY_NIGHT)}</td></tr>`).join('')}</tbody></table></div>`
        : `<p><label>Anchor <select data-site="${esc(site)}" data-set="anchor">${options(l.map(s => [C.keyOf(s), `${s.name || s.id} (${C.GROUPS[s.color]})`]), C.keyOf(who))}</select></label></p>
          <fieldset><legend>${esc(who.name || who.id)}'s shift that week</legend>${pick(`shift-${i}`, `data-site="${esc(site)}" data-set="shift"`, C.startShift(who, S.anchor), DAY_NIGHT)}</fieldset>
          ${a.orange ? `<p><strong>Day:</strong> ${chips(on('day'))}</p><p><strong>Night:</strong> ${chips(on('night'))}</p>` : `<p class="soft">Everyone with the same colour works the same shift. The other colour works the opposite.</p>`}`}</section>`;
    };
    const nextOff = s => { const l = []; for (let n = C.dayNo(S.year, 1, 1); l.length < 4; n++) if (C.weekday(n) === 5 && C.codeFor(s, n, S.anchor, { office: new Set(), plant: new Set() }) === 'OD') l.push(nice(n)); return l.join(', '); };
    return `<h2>Who is on which shift?</h2><p>Tell the program about any one week. It works out every other week from there, including across new year.</p>
      ${note(p.shifts, 'Still needed', true)}
      <fieldset><legend><label for="adate">A date in that week</label></legend><input type="date" id="adate" value="${esc(S.anchor.date)}">${date ? ` <span class="soft">${nice(monday)} to ${nice(saturday)}</span>` : ''}</fieldset>
      ${date ? sites.map(siteBlock).join('') : ''}
      ${dayStaff.length && date ? `<section class="card"><h3>Office day staff</h3>${dayStaff.map(s => `<fieldset><legend>${esc(s.name || s.id)} on ${nice(saturday)}</legend>${personPick(s, 'sat', [['off', 'Off'], ['work', 'Working']])}</fieldset>
        ${s.level === 'E' ? `<fieldset><legend>${esc(s.name || s.id)}'s hours</legend>${personPick(s, 'hours', [['NL1', 'NL1 (0800-1700), Saturday NL10'], ['NL2', 'NL2 (0900-1800), Saturday NL11']])}</fieldset>` : ''}
        ${C.personAnchor(S.anchor, C.keyOf(s)).sat ? `<p class="soft">First Saturdays off in ${S.year}: ${nextOff(s)}</p>` : ''}`).join('')}</section>` : ''}`;
  },
  roster(p) {
    const blocked = Object.entries(p).filter(([k]) => k !== 'files' && k !== 'roster').flatMap(([, v]) => v);
    if (!S.staff.length) return `<h2>Roster</h2><p>Add your staff registry on the Files tab to see the roster.</p>`;
    if (blocked.length) return `<h2>Roster</h2>${note(blocked, 'The roster appears once these are done', true)}`;
    const sets = holidaySets(), at = makeCodeAt(sets), n1 = C.dayNo(S.year, month, 1), days = C.daysInMonth(S.year, month), list = Array.from({ length: days }, (_, i) => n1 + i);
    const count = editsThisYear().length;
    return `<div class="row month"><h2>${C.MONTHS[month - 1]} ${S.year}</h2><button data-do="prev" aria-label="Previous month"${month === 1 ? ' disabled' : ''}>←</button>
      <select id="month" aria-label="Month">${options(C.MONTHS.map((m, i) => [i + 1, m]), month)}</select><button data-do="next" aria-label="Next month"${month === 12 ? ' disabled' : ''}>→</button></div>
      <p>Select any day to change it.
      ${count ? `<strong>${plural(count, 'day')} changed in ${S.year}.</strong> <button class="link" data-do="clearEdits">Undo all changes</button>` : ''}</p>
      <div class="row"><input type="search" class="search" id="find" placeholder="Search name or ID" aria-label="Search name or ID" value="${esc(find)}"></div>
      <div class="legend"><span><i></i>Day shift</span><span><i class="lnight"></i>Night shift</span><span><i class="loff"></i>RD rest day, OD off day</span><span><i class="lph"></i>PH public holiday</span><span><i class="ledit"></i>Changed by you</span></div>
      <div class="grid"><table><thead><tr><th>Name</th>${list.map((n, i) => `<th class="${sets.office.has(n) || sets.plant.has(n) ? 'ph' : C.weekday(n) === 6 ? 'sun' : ''}">${C.dayName(n).slice(0, 2)}<br>${i + 1}</th>`).join('')}</tr></thead><tbody>
      ${C.sitesOf(chosen()).flatMap(x => C.SECTION_KEYS.filter(k => S.staff.some(s => s.site === x && s.section === k)).map(k => `<tr class="sec"><th>${esc(siteName(x))}: ${C.SECTIONS[k].label}</th><td colspan="${days}"></td></tr>` + C.inOrder(S.staff.filter(s => s.section === k && s.site === x)).map(s => (
        `<tr class="c-${s.color}" data-q="${esc(`${s.name} ${s.id}`.toLowerCase())}"><th class="c-${s.color}">${esc(s.name)}<small>${esc(s.id)}</small></th>${list.map(n => { const c = at(s, n); return `<td class="${c}${c === 'RD' || c === 'OD' ? ' off' : isNight(s, c) ? ' night' : ''}${S.edits[editKey(s, n)] ? ' edited' : ''}"><button data-cell="${S.staff.indexOf(s)}|${n}" aria-label="${esc(s.name)}, ${nice(n)}, ${c}">${c}</button></td>`; }).join('')}</tr>`)).join(''))).join('')}
      </tbody></table></div>`;
  },
};
function bar() {
  if (S.site && !S.staff.some(s => s.site === S.site)) S.site = '';
  const p = problems(), n = Object.values(p).flat().length, first = Object.keys(p).find(k => p[k].length);
  const files = C.filePlan(chosen()).length * (S.period ? 1 : 12), what = S.period ? `${C.MONTHS[S.period - 1]} ${S.year}` : `all of ${S.year}`;
  const next = first === 'roster' ? ['askPeriod', 'Choose site and period'] : !n ? ['download', `Make ${plural(files, 'Excel file')}`] : first !== tab ? ['', `Next: ${TABS[first]} →`] : first === 'files' ? ['browse', 'Choose files'] : ['missing', "Show what's missing"];
  $('#bar').innerHTML = `<div role="status">${busy ? esc(busy) : first === 'roster' ? esc(p.roster[0]) : first === 'files' ? esc(p.files[0]) : n ? `<span class="miss">${plural(n, 'thing')} left</span> before you can make the files.`
    : `<span class="good">Ready.</span> ${S.site ? esc(S.site) : C.sitesOf(S.staff).length > 1 ? 'All sites' : 'Roster for'}${S.site || C.sitesOf(S.staff).length > 1 ? ',' : ''} ${what}`}</div>
    <button class="main" ${next[0] ? `data-do="${next[0]}"` : `data-tab="${first}"`}${busy ? ' disabled' : ''}>${next[1]}</button>`;
  const sites = C.sitesOf(S.staff);
  $('#job').hidden = !S.staff.length;
  $('#job').innerHTML = `${sites.length > 1 ? `<div role="group" aria-label="Site">${['', ...sites.filter(Boolean)].map(x => `<button aria-pressed="${x === S.site}" data-pick-site="${esc(x)}">${esc(x || 'All sites')}</button>`).join('')}</div>` : ''}
    <label>Period <select id="period">${options([...(S.period === null ? [['', 'Choose']] : []), [0, `All of ${S.year}`], ...C.MONTHS.map((m, i) => [i + 1, m])], S.period ?? '')}</select></label>`;
  $('#tabs').innerHTML = Object.entries(TABS).map(([k, t], i) => {
    const todo = k === 'roster' || k === 'files' ? 0 : p[k].length, ok = !todo && !(k === 'files' && p.files.length) && S.staff.length && (k !== 'roster' || !n) && (k !== 'holidays' || S.holidays.some(inYear));
    return `<button role="tab" aria-selected="${k === tab}" data-tab="${k}"><span class="n${todo ? ' todo' : ok ? ' ok' : ''}"${todo ? ` aria-label="${plural(todo, 'thing')} to do"` : ok ? ' aria-label="Done"' : ''}>${todo ? '!' : ok ? '✓' : i + 1}</span>${t}</button>`;
  }).join('');
  document.documentElement.dataset.theme = S.theme;
  $('#theme').textContent = S.theme === 'light' ? 'Hacker look' : 'Light look';
  return p;
}
function draw() {
  const keep = document.activeElement?.closest?.('main') && document.activeElement.dataset;
  const sel = keep && (keep.staff ? `[data-staff="${keep.staff}"][data-k="${keep.k}"]` : keep.hol ? `[data-hol="${keep.hol}"][data-k="${keep.k}"]` : keep.cell ? `[data-cell="${keep.cell}"]` : '');
  const g = $('.grid'), pos = g && [g.scrollLeft, g.scrollTop];
  const p = bar();
  $('#year').value = S.year;
  $('#main').className = tab === 'roster' ? 'wide' : '';
  $('#main').innerHTML = views[tab](p);
  if (pos && $('.grid')) [$('.grid').scrollLeft, $('.grid').scrollTop] = pos;
  if (sel) $('#main').querySelector(sel)?.focus();
  search();
}
// Hides rows that don't match, without redrawing, so typing stays smooth.
function search() {
  const q = $('#find') ? find.trim().toLowerCase() : '';
  document.querySelectorAll('[data-q]').forEach(tr => { tr.hidden = q && !tr.dataset.q.includes(q); });
}
addEventListener('input', e => { if (e.target.id === 'find') { find = e.target.value; search(); } });
const changed = () => { unsaved = S.staff.length > 0; draw(); };
// Leaving a field by clicking a button: redraw after that click, or the button would vanish under the pointer.
let pointerDown = false, waiting = false;
const drawWaiting = () => { if (waiting) { waiting = false; draw(); } };
addEventListener('pointerdown', () => { pointerDown = true; }, true);
for (const t of ['pointerup', 'pointercancel']) addEventListener(t, () => { pointerDown = false; }, true);
const changedSoon = () => { unsaved = true; waiting = true; if (pointerDown) addEventListener('pointerup', () => setTimeout(drawWaiting), { once: true }); else setTimeout(drawWaiting); };

// While a date is typed, the browser reports a change after every digit. Redrawing then would throw away the rest,
// so a typed date is only drawn after leaving the box or pressing Enter. A date picked with the mouse is drawn at once.
const goodDate = v => (+v.slice(0, 4) >= 2020 && +v.slice(0, 4) <= 2100 && v.length === 10 ? v : '');
let typingDate = null;
const drawDate = () => {
  const h = typingDate?.dataset.hol && S.holidays[typingDate.dataset.hol];
  typingDate = null; changedSoon();
  if (h?.date && !inYear(h)) toast(`${h.name || 'The holiday'} is now in ${h.date.slice(0, 4)}, so it isn't in the ${S.year} list.`);
};
const changedDate = t => { unsaved = S.staff.length > 0; const typed = typingDate === t; typingDate = t; if (!typed) drawDate(); };
addEventListener('keydown', e => { if (e.target.type !== 'date') return; if (e.key === 'Enter') { if (typingDate) drawDate(); } else if (e.key !== 'Tab') typingDate = e.target; });
addEventListener('focusout', e => { if (typingDate && e.target === typingDate) drawDate(); });

/* ---------- Adding files ---------- */
// Each person gets a key of their own. Someone already on the page keeps theirs, so their choices and changed days stay.
let added = 0;
function giveKeys(staff) {
  const old = new Map(S.staff.filter(s => s.id).map(s => [s.id, s.key])), used = new Set();
  const others = new Set(S.staff.map(s => s.key));
  for (const s of staff) {
    s.key = old.get(s.id) ?? (others.has(s.id) ? `${s.id}#${++added}` : s.id);
    if (used.has(s.key)) s.key += `#${++added}`;
    used.add(s.key);
  }
}
async function addFiles(files) {
  const said = [], errors = [], pdfYears = [];
  let newStaff = false;
  for (const f of files) {
    busy = `Reading ${f.name}…`; bar();
    try {
      const bytes = await f.arrayBuffer();
      if (/\.pdf$/i.test(f.name)) {
        const { year, list, notes } = await readHolidayPdf(bytes);
        // Each year is kept separately, so adding one PDF never replaces another year.
        S.holidays = [...S.holidays.filter(h => !h.date.startsWith(String(year))), ...list];
        S.holidayFiles[year] = f.name; S.holidayNotes[year] = notes; pdfYears.push(year);
      } else if (/\.xlsx$/i.test(f.name)) {
        const rows = await C.findSheet(bytes, isRegistry), has = re => [...rows.values()].some(r => Object.values(r).some(v => re.test(C.str(v))));
        if (isRegistry(rows)) {
          if (newStaff) throw new Error('Only one staff registry can be used at a time, so this one was left out. Put all sites in one file.');
          const { staff, sites, notes } = await readRegistry(bytes);
          giveKeys(staff);
          for (const [site, anchor] of Object.entries(sites)) if (anchor) (S.anchor.sites[site] ||= {}).anchor = C.keyOf(staff.find(s => s.id === anchor && s.site === site));
          Object.assign(S, { staff, staffFile: f.name, staffNotes: notes }); newStaff = true;
        } else if (has(/^colou?r code$/i) || (has(/^employee name$/i) && !/^year$/i.test(C.str(rows.get(1)?.A)))) {
          throw new Error('This is an older staff list. Use the staff registry instead. You can download a blank one on this page.');
        } else {
          if (!/local|import custom days|foreign|sundry|3rd|third|\bGW\b/i.test(f.name)) throw new Error('This isn\'t the staff registry. If it\'s a new HR form, put Local, Foreign or Sundry in its file name.');
          const t = await C.readTemplate(bytes);
          const k = C.templateSection(f.name);
          T[k] = t; S.templates[k] = { name: f.name, bytes };
        }
      } else throw new Error('Only .xlsx and .pdf files can be used.');
      said.push(`${f.name} added.`);
    } catch (e) { errors.push(`${f.name}: ${e.message}`); }
  }
  busy = '';
  // The roster year is never changed here. If it doesn't match, askYear lets the person choose.
  if (pdfYears.length && !pdfYears.includes(S.year) && !yearClash()) said.push(`The roster year is still ${S.year}.`);
  changed();
  const showErrors = () => { if (errors.length) $('#drop')?.insertAdjacentHTML('afterend', note(errors, "These weren't added", true)); };
  showErrors();
  if (said.length) toast(said.length > 2 ? `${said.filter(s => s.endsWith('added.')).length} files added. ${said.filter(s => s.startsWith('The roster year')).join('')}` : said.join(' '));
  if (pdfYears.length && yearClash()) askYear(showErrors);
  else if ((pdfYears.length || newStaff) && !errors.length && S.staff.length && S.holidays.some(inYear)) askPeriod();
}
// Opens when the roster year and the holiday PDF are for different years. Closing it with Esc keeps the roster year,
// and no files can be made until the two match. redrawn runs after the page is drawn again.
function askYear(redrawn = () => {}) {
  const d = $('#clash'), years = holidayYears();
  d.innerHTML = `<h2 id="clashtitle">${CLASH}</h2>
    <p>The roster year is <strong>${S.year}</strong>, but the public holiday PDF is for <strong>${years.join(' and ')}</strong>.</p>
    <div class="row"><button class="main" data-add>Add the ${S.year} PDF</button>${years.map(y => `<button data-year="${y}">Change the roster year to ${y}</button>`).join('')}</div>`;
  d.onclick = e => {
    const b = e.target.closest('button');
    if (!b) return;
    d.close();
    if (!b.dataset.year) { actions.browse({ dataset: { kind: '.pdf' } }); return; }
    S.year = +b.dataset.year; changed(); redrawn();
    if (S.staff.length && S.period === null) askPeriod();
  };
  d.showModal();
}
function askPeriod() {
  const d = $('#ask'), next = now.getFullYear() === S.year ? now.getMonth() + 1 : 1;
  const sites = C.sitesOf(S.staff).filter(Boolean);
  d.innerHTML = `<form method="dialog"><h2>What do you want to create for ${S.year}?</h2>
    ${sites.length > 1 ? `<fieldset><legend>Site</legend>${['', ...sites].map(x => `<label class="pick"><input type="radio" name="site" value="${esc(x)}"${x === S.site ? ' checked' : ''}>${esc(x || 'All sites')}</label>`).join('')}</fieldset>` : ''}
    <fieldset><legend>Period</legend>
    <label class="pick"><input type="radio" name="kind" value="year"${S.period ? '' : ' checked'}>The whole year</label>
    <label class="pick"><input type="radio" name="kind" value="month"${S.period ? ' checked' : ''}>One month</label>
    <p id="askmonth"${S.period ? '' : ' hidden'}><label>Month <select name="month">${options(C.MONTHS.map((m, i) => [i + 1, m]), S.period || next)}</select></label></p></fieldset>
    <div class="row"><button class="main" value="ok">Continue</button></div></form>`;
  d.showModal();
}
$('#ask').addEventListener('change', e => { if (e.target.name === 'kind') $('#askmonth').hidden = e.target.value !== 'month'; });
$('#ask').addEventListener('close', () => {
  const f = $('#ask form');
  if ($('#ask').returnValue !== 'ok') return; // closed with Esc: they can still choose at the bottom of the page
  if (f.site) S.site = f.site.value;
  S.period = f.kind.value === 'month' ? +f.month.value : 0; month = S.period || 1; $('#ask').returnValue = '';
  tab = Object.keys(problems()).find(k => problems()[k].length) || 'roster'; changed();
});

/* ---------- Actions ---------- */
const actions = {
  browse(b) { if (tab !== 'files') { tab = 'files'; draw(); } const f = $('#file'); f.accept = b.dataset.kind || '.xlsx,.pdf'; f.click(); },
  askPeriod: () => askPeriod(),
  missing() { const el = $('.note.bad'); el?.scrollIntoView({ block: 'center' }); },
  theme() { S.theme = S.theme === 'light' ? 'hacker' : 'light'; bar(); },
  addStaff(b) { find = ''; S.staff.push({ key: `new#${++added}`, id: '', idIsNumber: false, name: '', level: '', color: '', section: '', site: b.dataset.site }); changed(); $(`[data-staff="${S.staff.length - 1}"]`).focus(); },
  dropStaff(b) { const [s] = S.staff.splice(+b.dataset.i, 1); changed(); toast(`${s.name || 'Person'} removed.`, () => S.staff.splice(+b.dataset.i, 0, s)); },
  async saveStaff() { download(await registryWorkbook(S.staff, Object.fromEntries(C.sitesOf(S.staff).map(x => [x, anchorOf(x)?.id]))), 'Staff Registry.xlsx', XLSX); },
  async blank() { download(await registryWorkbook([]), 'Staff Registry (blank).xlsx', XLSX); },
  addHol() { S.holidays.push({ date: `${S.year}-01-01`, name: '', office: true, plant: true }); changed(); $(`[data-hol="${S.holidays.length - 1}"]`).focus(); },
  dropHol(b) { const [h] = S.holidays.splice(+b.dataset.i, 1); changed(); toast(`${h.name || 'Holiday'} removed.`, () => S.holidays.splice(+b.dataset.i, 0, h)); },
  prev() { month--; draw(); }, next() { month++; draw(); },
  clearEdits(b) { if (b.dataset.sure) { editsThisYear().forEach(k => delete S.edits[k]); changed(); } else { b.dataset.sure = 1; b.textContent = 'Select again to undo all changes'; } },
  restart(b) {
    if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = 'Select again to remove your files and changes'; return; }
    S = { ...fresh(), theme: S.theme }; T = { ...BUILT_IN }; unsaved = false; find = ''; lastZip = null; month = 1; draw(); toast('Everything was removed.');
  },
  builtIn() { S.templates = {}; T = { ...BUILT_IN }; changed(); },
  async download() {
    const at = makeCodeAt(holidaySets()), { year, period } = S;
    busy = 'Making the files…'; bar();
    const screen = runScreen('Making your roster files');
    try {
      const z = await C.buildZip({ staff: structuredClone(chosen()), templates: T, year, month: period, codeAt: at, onProgress: screen.progress });
      lastZip = z;
      await screen.done('ROSTER COMPLETE', `${plural(z.files, 'Excel file')} made and checked. Look for ${z.name} in your Downloads folder.`);
      saveZip(); unsaved = false;
    } catch (e) { await screen.failed(e.message); }
    busy = ''; bar();
  },
};
const saveZip = () => download(lastZip.bytes, lastZip.name, 'application/zip');
$('#run').addEventListener('click', e => { const k = e.target.dataset.run; if (k === 'close') $('#run').close(); else if (k === 'again') saveZip(); });
$('#run').addEventListener('cancel', e => { if (running()) e.preventDefault(); }); // Esc can't hide unfinished work
document.addEventListener('click', e => {
  if (e.target.closest('dialog')) return;
  let b = e.target.closest('button');
  if (!b) return;
  if (b.dataset.pickSite !== undefined) { S.site = b.dataset.pickSite; changed(); $(`[data-pick-site="${CSS.escape(S.site)}"]`)?.focus(); } else if (b.dataset.tab) { tab = b.dataset.tab; draw(); scrollTo(0, 0); } else if (b.dataset.do) actions[b.dataset.do](b);
  else if (b.dataset.cell) {
    if (waiting) { const id = b.dataset.cell; drawWaiting(); b = $(`[data-cell="${id}"]`); }
    const [i, n] = b.dataset.cell.split('|').map(Number), emp = S.staff[i], key = editKey(emp, n);
    const auto = C.codeFor(emp, n, S.anchor, holidaySets()), sel = document.createElement('select');
    sel.setAttribute('aria-label', b.getAttribute('aria-label'));
    sel.innerHTML = options([['', `Automatic (${auto})`], ...C.CODES.map(c => [c, c])], S.edits[key] || '');
    let done = false;
    const close = () => { if (done) return; done = true; if (sel.value && sel.value !== auto) S.edits[key] = sel.value; else delete S.edits[key]; sel.dataset.cell = b.dataset.cell; changedSoon(); };
    sel.onchange = close; sel.onblur = close;
    b.replaceWith(sel); sel.focus(); try { sel.showPicker(); } catch { /* the closed list still works */ }
  }
});
document.addEventListener('change', e => {
  if (e.target.closest('dialog')) return;
  const t = e.target, d = t.dataset;
  if (t.id === 'file') { addFiles([...t.files]); t.value = ''; } else if (t.id === 'year') {
    const y = Math.round(+t.value); if (y >= 2020 && y <= 2100) { S.year = y; changed(); if (yearClash()) askYear(); } else t.value = S.year;
  } else if (t.id === 'month') { month = +t.value; draw(); } else if (t.id === 'period') { S.period = t.value === '' ? null : +t.value; if (S.period) month = S.period; changed(); } else if (t.id === 'adate') { S.anchor.date = goodDate(t.value); changedDate(t); } else if (t.name === 'rule') { S.rule = t.value; changed(); } else if (d.person) {
    const n = t.name, v = t.value; (S.anchor.people[d.person] ||= {})[d.pick] = v; changed(); $(`input[name="${n}"][value=${v}]`).focus(); } else if (d.set) {
    const a = (S.anchor.sites[d.site] ||= {}), n = t.name, v = t.value;
    if (d.set === 'anchor') a.anchor = v;
    else if (d.set === 'shift') a.orange = anchorOf(d.site).color === 'Yellow' ? flip(v) : v;
    else {
      // Start the manual arrangement from what the anchor gives now.
      if (v === 'manual') for (const s of rotating(d.site)) { const p = (S.anchor.people[C.keyOf(s)] ||= {}); p.start ||= C.startShift(s, S.anchor); }
      a.manual = v === 'manual';
    }
    changed(); if (n) $(`input[name="${n}"][value=${v}]`)?.focus(); } else if (d.staff) {
    const s = S.staff[d.staff], old = s.id;
    s[d.k] = t.value.trim();
    if (d.k === 'id' && s.id !== old) s.idIsNumber = false;
    S.staffNotes = []; changedSoon();
  } else if (d.hol && d.k === 'date') { S.holidays[d.hol].date = goodDate(t.value); changedDate(t); } else if (d.hol) { S.holidays[d.hol][d.k] = t.type === 'checkbox' ? t.checked : t.value.trim(); changedSoon(); }
});
addEventListener('dragover', e => { e.preventDefault(); $('#drop')?.classList.add('over'); });
addEventListener('dragleave', e => { if (!e.relatedTarget) $('#drop')?.classList.remove('over'); });
addEventListener('drop', e => { e.preventDefault(); const f = [...e.dataTransfer.files]; if (f.length) { tab = 'files'; draw(); addFiles(f); } });

/* ---------- Start ---------- */
draw();
boot([['Rules engine', 'READY'], ['HR Excel form', 'LOADED'], ['Staff registry', 'WAITING'], ['Public holidays', 'WAITING'], ['Outside connections', 'BLOCKED']]);
