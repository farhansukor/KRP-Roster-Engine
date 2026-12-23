// Turns HR's three Excel forms into the blank ones built into the page (src/forms.js).
// Staff rows, author, file paths and printer details are removed, because the published page is public.
// Run: node scripts/make-forms.mjs "local form.xlsx" "foreign form.xlsx" "sundry form.xlsx"
import { readFileSync, writeFileSync } from 'node:fs';
import JSZip from 'jszip';
import { readTemplate, fillTemplate, SECTION_KEYS } from '../src/core.js';
const out = {};
for (const [i, key] of SECTION_KEYS.entries()) {
  const form = await readTemplate(readFileSync(process.argv[i + 2]));
  const blank = await fillTemplate(form, [{ id: 'ID', idIsNumber: false, name: 'NAME', color: 'Yellow' }], 2000, 1, () => 'RD');
  const zip = await JSZip.loadAsync(blank), text = f => zip.file(f).async('string');
  const sheetFiles = Object.keys(zip.files).filter(f => /^xl\/worksheets\/[^/]+\.xml$/.test(f));
  const used = new Set();
  for (const f of sheetFiles) for (const m of (await text(f)).matchAll(/<c\b[^>]*\bt="s"[^>]*><v>(\d+)<\/v>/g)) used.add(+m[1]);
  let n = 0;
  zip.file('xl/sharedStrings.xml', (await text('xl/sharedStrings.xml')).replace(/<si>[\s\S]*?<\/si>/g, s => (used.has(n++) ? s : '<si><t></t></si>')));
  zip.file('xl/workbook.xml', (await text('xl/workbook.xml')).replace(/<mc:AlternateContent[\s\S]*?<\/mc:AlternateContent>/, '').replace(/<xr:revisionPtr\b[^>]*\/>/, ''));
  for (const f of sheetFiles) zip.file(f, (await text(f)).replace(/(<pageSetup\b[^>]*?)\s+r:id="[^"]*"/, '$1'));
  for (const f of Object.keys(zip.files)) if (/printerSettings|worksheets\/_rels/.test(f)) zip.remove(f);
  zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"/>');
  zip.file('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>');
  out[key] = await zip.generateAsync({ type: 'base64', compression: 'DEFLATE', compressionOptions: { level: 9 } });
}
writeFileSync(new URL('../src/forms.js', import.meta.url), '// Made by scripts/make-forms.mjs. HR\'s forms without any staff details.\nexport default ' + JSON.stringify(out, null, 1) + ';\n');
