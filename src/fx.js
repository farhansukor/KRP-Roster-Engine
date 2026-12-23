// The terminal look: digital rain, the start-up screen and the screen shown while files are made.
// Every line on these screens reports something the program really did.
const $ = q => document.querySelector(q);
export const calm = () => matchMedia('(prefers-reduced-motion: reduce)').matches; // people who turn animations off get none
const wait = ms => new Promise(r => setTimeout(r, ms));

const GLYPHS = 'ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄ0123456789<>/\\|=+*#';
export function rain(canvas) {
  if (calm()) return () => {};
  const g = canvas.getContext('2d'), size = 16;
  let drops = [], last = 0, frame;
  const fit = () => {
    canvas.width = canvas.clientWidth; canvas.height = canvas.clientHeight;
    drops = Array.from({ length: Math.ceil(canvas.width / size) }, () => Math.floor(Math.random() * canvas.height / size));
  };
  const step = t => {
    frame = requestAnimationFrame(step);
    if (t - last < 50) return;
    last = t;
    const css = getComputedStyle(canvas);
    g.globalAlpha = 0.14; g.fillStyle = css.backgroundColor; g.fillRect(0, 0, canvas.width, canvas.height);
    g.globalAlpha = 1; g.fillStyle = css.color; g.font = `${size - 2}px monospace`;
    drops.forEach((y, i) => {
      g.fillText(GLYPHS[Math.floor(Math.random() * GLYPHS.length)], i * size, y * size);
      drops[i] = y * size > canvas.height && Math.random() > 0.96 ? 0 : y + 1;
    });
  };
  fit(); addEventListener('resize', fit); frame = requestAnimationFrame(step);
  return () => { cancelAnimationFrame(frame); removeEventListener('resize', fit); };
}

// lines: [what, result]. Any key, click or tap skips it.
export async function boot(lines) {
  if (calm()) return;
  const el = $('#boot'), log = $('#boot pre'), fill = $('#boot .meter i');
  el.hidden = false;
  const stop = rain($('#boot canvas'));
  let skip;
  const skipped = new Promise(r => { skip = r; });
  for (const t of ['pointerdown', 'keydown']) addEventListener(t, skip, { once: true });
  const play = async () => {
    for (const [i, [what, result]] of lines.entries()) {
      log.append(`> ${what} ${'.'.repeat(Math.max(2, 24 - what.length))} `);
      await wait(130);
      const b = document.createElement('b'); b.textContent = result; log.append(b, '\n');
      fill.style.width = `${(i + 1) / lines.length * 100}%`;
      await wait(170);
    }
    const done = document.createElement('strong'); done.textContent = 'ACCESS GRANTED'; log.append('\n', done);
    await wait(500);
  };
  await Promise.race([play(), skipped]);
  for (const t of ['pointerdown', 'keydown']) removeEventListener(t, skip);
  el.classList.add('out'); await wait(250); stop(); el.hidden = true;
}

// The screen shown while files are made. Returns functions to report progress and the end.
export function runScreen(title) {
  const d = $('#run'), log = $('#run pre'), fill = $('#run .meter i'), started = performance.now();
  $('#run h2').textContent = title; $('#run .status').textContent = 'Starting…';
  log.textContent = ''; fill.style.width = '0'; d.className = ''; $('#run .row').hidden = true;
  d.showModal();
  const stop = rain($('#run canvas'));
  const line = (text, tag, bad) => {
    const b = document.createElement('b'); b.textContent = tag; if (bad) b.className = 'miss';
    log.append(b, ` ${text}\n`); log.scrollTop = log.scrollHeight;
  };
  const end = async (heading, text, ok) => {
    if (ok && !calm()) await wait(Math.max(0, 1200 - (performance.now() - started))); // one month finishes too fast to read
    stop(); d.classList.add(ok ? 'done' : 'failed');
    $('#run h2').textContent = heading; $('#run .status').textContent = text;
    $('#run [data-run=again]').hidden = !ok; $('#run .row').hidden = false; $('#run [data-run=close]').focus();
  };
  return {
    progress(n, total, name) { fill.style.width = `${n / total * 100}%`; $('#run .status').textContent = `File ${n} of ${total}`; line(name, '[ OK ]'); },
    done: (heading, text) => end(heading, text, true),
    failed(text) { line(text, '[FAIL]', true); return end("The files weren't made", text, false); },
  };
}
export const running = () => $('#run').open && $('#run .row').hidden;
