// Puts everything into one file, index.html, that works from GitHub Pages or by double-clicking.
import { build } from 'esbuild';
import { readFileSync, writeFileSync } from 'node:fs';
const js = (await build({ entryPoints: ['src/app.js'], bundle: true, minify: true, format: 'esm', target: 'es2022', charset: 'utf8',
  legalComments: 'inline', write: false, external: ['canvas', 'module', 'fs', 'url'] })).outputFiles[0].text.replace(/<\/script/gi, '<\\/script').replace(/<!--/g, '<\\!--');
const html = readFileSync('src/page.html', 'utf8').replace('/*CSS*/', () => readFileSync('src/style.css', 'utf8')).replace('/*JS*/', () => js);
writeFileSync('index.html', html);
console.log(`index.html ${(html.length / 1e6).toFixed(2)} MB`);
