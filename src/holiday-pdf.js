// Reads the company's public holiday PDF: a table with a date, a description and ticks under HQ, OFFICE and PLANT.
import * as worker from 'pdfjs-dist/legacy/build/pdf.worker.mjs';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { dayNo, dayName, toIso } from './core.js';
globalThis.pdfjsWorker = worker; // run inside the page instead of loading a second file

const MONTH = { jan: 1, feb: 2, mar: 3, mac: 3, apr: 4, may: 5, mei: 5, jun: 6, jul: 7, aug: 8, ogo: 8, sep: 9, oct: 10, okt: 10, nov: 11, dec: 12, dis: 12 };
function readDate(s) {
  const m = s.trim().match(/^(\d{1,2})[-/. ]([A-Za-z]{3,}|\d{1,2})[-/. ](\d{4}|\d{2})$/);
  if (!m) return null;
  const d = +m[1], mo = MONTH[m[2].slice(0, 3).toLowerCase()] || +m[2], y = +m[3] < 100 ? 2000 + +m[3] : +m[3];
  if (!(mo >= 1 && mo <= 12)) return null;
  const n = dayNo(y, mo, d);
  return toIso(n) === `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}` ? n : null;
}
export async function readHolidayPdf(bytes) {
  let doc;
  try { doc = await getDocument({ data: new Uint8Array(bytes.slice(0)), verbosity: 0, isEvalSupported: false }).promise; }
  catch { throw new Error("This PDF can't be opened. Add the holidays by hand on the Holidays tab."); }
  const list = [], notes = [];
  let cols = null;
  for (let p = 1; p <= doc.numPages; p++) {
    const items = (await (await doc.getPage(p)).getTextContent()).items.filter(i => i.str.trim())
      .map(i => ({ s: i.str.trim(), x: i.transform[4], end: i.transform[4] + i.width, mid: i.transform[4] + i.width / 2, y: i.transform[5] }));
    const find = w => items.find(i => i.s.toUpperCase() === w);
    if (find('OFFICE') && find('PLANT')) {
      cols = { hq: find('HQ')?.mid ?? -1e9, office: find('OFFICE').mid, plant: find('PLANT').mid, day: find('DAY')?.mid ?? 0 };
      cols.left = Math.min(cols.hq > 0 ? cols.hq : cols.office, cols.office) - 20;
    }
    if (!cols) continue;
    const dates = items.map(i => ({ ...i, n: readDate(i.s) })).filter(i => i.n !== null)
      .map(i => ({ ...i, office: false, plant: false, hq: false, words: [] }));
    if (!dates.length) continue;
    const rowOf = y => { const d = dates.reduce((a, b) => (Math.abs(b.y - y) < Math.abs(a.y - y) ? b : a)); return Math.abs(d.y - y) <= 12 ? d : null; };
    for (const i of items) {
      const row = rowOf(i.y);
      if (!row || i.s === row.s) continue;
      if (/[\uf050\uf0fc\u2713\u2714\u221a]/.test(i.s)) {
        const col = ['hq', 'office', 'plant'].reduce((a, b) => (Math.abs(cols[b] - i.mid) < Math.abs(cols[a] - i.mid) ? b : a));
        row[col] = true;
      } else if (i.x > row.x && /^(mon|tues|wednes|thurs|fri|satur|sun)day$/i.test(i.s)) row.dayText = i.s;
      else if (i.mid > cols.day + 20 && i.mid < cols.left) row.words.push(i);
    }
    for (const d of dates) {
      const lines = d.words.sort((a, b) => b.y - a.y), text = [];
      while (lines.length) {
        const y = lines[0].y, line = lines.filter(w => y - w.y < 6);
        lines.splice(0, line.length);
        line.sort((a, b) => a.x - b.x);
        // The PDF can split one word into pieces, so only a visible gap counts as a space.
        text.push(line.map((w, i) => (i && w.x - line[i - 1].end > 1.2 ? ' ' : '') + w.s).join(''));
      }
      const name = text.join(' ');
      if (d.hq && !d.office && !d.plant) continue; // HQ only: nobody on these rosters
      if (!d.office && !d.plant) notes.push(`${name} (${d.s}) has no tick under Office or Plant, so nobody gets it off.`);
      list.push({ date: toIso(d.n), name, office: d.office, plant: d.plant });
      if (d.dayText && d.dayText.toLowerCase() !== dayName(d.n).toLowerCase())
        notes.push(`The PDF says ${d.s} is a ${d.dayText}, but it's a ${dayName(d.n)}. Check ${name}.`);
    }
  }
  if (!list.length || !list.some(h => h.office || h.plant))
    throw new Error("No holiday table found in this PDF. If it's a scan, add the holidays by hand on the Holidays tab.");
  const count = {};
  for (const h of list) count[h.date.slice(0, 4)] = (count[h.date.slice(0, 4)] || 0) + 1;
  const year = +Object.keys(count).sort((a, b) => count[b] - count[a])[0];
  for (const h of list) if (!h.date.startsWith(year)) notes.push(`${h.name} is dated ${h.date}, which isn't in ${year}. It was left out, so add it with the right date.`);
  return { year, list: list.filter(h => h.date.startsWith(year)).sort((a, b) => a.date.localeCompare(b.date)), notes };
}
