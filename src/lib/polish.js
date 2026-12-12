// Small motion details on top of the plain UI. Everything here is decoration:
// if it fails or the user asked for reduced motion, the page works exactly the same.
// Only the existing colour tokens are used (blue/yellow/red/ink from style.css).

const reduced = () => matchMedia('(prefers-reduced-motion: reduce)').matches;
const finePointer = () => matchMedia('(hover: hover) and (pointer: fine)').matches;
const SPRING = 'linear(0, 0.42 9%, 0.83 19%, 1.06 30%, 1.11 38%, 1.07 49%, 1.01 62%, 0.99 78%, 1)';
const css = (name) => getComputedStyle(document.documentElement).getPropertyValue(name).trim();

const CHECK_SVG = '<svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><path class="draw-check" d="M2.5 8.5 6.5 12.5 13.5 4" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="square"/></svg>';

// ---------- buttons: label swaps in place (Working… / Saved ✓), errors shake ----------

// Wrap a button's content once so a second label can sit in the same spot.
function face(btn) {
  let f = btn.querySelector(':scope > .btn-face');
  if (f) return f;
  f = document.createElement('span');
  f.className = 'btn-face';
  const label = document.createElement('span');
  label.className = 'btn-label';
  label.append(...btn.childNodes);
  const alt = document.createElement('span');
  alt.className = 'btn-alt';
  alt.setAttribute('aria-hidden', 'true');
  f.append(label, alt);
  btn.append(f);
  return f;
}

const timers = new WeakMap();

// state: 'busy' | 'done' | 'error' | '' (back to normal)
export function buttonState(btn, state) {
  if (!btn || btn.classList.contains('btn--tool') || btn.classList.contains('btn--icon')) return;
  clearTimeout(timers.get(btn));
  const alt = face(btn).querySelector('.btn-alt');
  if (state === 'busy') alt.textContent = 'Working…';
  else if (state === 'done') alt.innerHTML = `${CHECK_SVG}<span>Saved</span>`; // fixed markup, no user text
  if (state === 'error') shake(btn);
  btn.dataset.state = state === 'error' ? '' : state;
  if (state === 'done') timers.set(btn, setTimeout(() => (btn.dataset.state = ''), 1600));
}

export function shake(el) {
  if (reduced() || !el?.animate) return;
  el.animate(
    [0, -7, 6, -4, 3, -1, 0].map((x) => ({ transform: `translateX(${x}px)` })),
    { duration: 420, easing: 'ease-out' },
  );
}

// ---------- confetti: the group chips (blue, yellow, red squares with an ink rule) burst from a button ----------

export function confetti(from) {
  if (reduced() || !from?.getBoundingClientRect || !document.body.animate) return;
  const r = from.getBoundingClientRect();
  const colors = [css('--color-convert'), css('--color-pages'), css('--color-edit')];
  const layer = document.createElement('div');
  layer.className = 'confetti';
  layer.setAttribute('aria-hidden', 'true');
  document.body.append(layer);
  const x0 = r.left + r.width / 2, y0 = r.top + r.height / 2;
  const pieces = 26;
  let left = pieces;
  for (let i = 0; i < pieces; i++) {
    const p = document.createElement('span');
    const size = 7 + Math.random() * 7;
    p.style.cssText = `left:${x0}px;top:${y0}px;width:${size}px;height:${size * (Math.random() < 0.5 ? 1 : 0.55)}px;background:${colors[i % 3]}`;
    layer.append(p);
    const angle = -Math.PI / 2 + (Math.random() - 0.5) * Math.PI * 1.1; // mostly upwards
    const dist = 70 + Math.random() * 110;
    const dx = Math.cos(angle) * dist, dy = Math.sin(angle) * dist;
    const spin = (Math.random() - 0.5) * 720;
    p.animate(
      [
        { transform: 'translate(-50%,-50%) scale(0.4) rotate(0deg)', opacity: 1 },
        { transform: `translate(calc(-50% + ${dx}px), calc(-50% + ${dy}px)) scale(1) rotate(${spin / 2}deg)`, opacity: 1, offset: 0.45 },
        { transform: `translate(calc(-50% + ${dx * 1.15}px), calc(-50% + ${dy + 120}px)) scale(0.9) rotate(${spin}deg)`, opacity: 0 },
      ],
      { duration: 900 + Math.random() * 400, easing: 'cubic-bezier(0.2, 0.7, 0.3, 1)', fill: 'forwards' },
    ).finished.then(() => { if (--left === 0) layer.remove(); });
  }
}

// ---------- status line: opens like a toast, errors shake, "Done" pops ----------

export function animateStatus(box, kind, wasHidden, msg) {
  if (reduced() || !box.animate) return;
  if (wasHidden) {
    box.animate(
      [{ opacity: 0, transform: 'translateY(-10px)', filter: 'blur(4px)' }, { opacity: 1, transform: 'none', filter: 'blur(0)' }],
      { duration: 320, easing: SPRING },
    );
  } else if (kind === 'error') {
    shake(box);
  } else if (/^Done\b/.test(msg)) {
    box.animate([{ transform: 'scale(1)' }, { transform: 'scale(1.015)' }, { transform: 'scale(1)' }], { duration: 300, easing: 'ease-out' });
  }
}

// ---------- hero: headline words rise in (second line trails), facts pop in with a soft blur ----------

function heroIntro() {
  const h1 = document.querySelector('.hero h1');
  if (!h1) return;
  // Split into words (text only, so nothing from outside ever reaches innerHTML).
  const words = h1.textContent.trim().split(/\s+/);
  h1.setAttribute('aria-label', h1.textContent.trim());
  h1.replaceChildren(...words.flatMap((w, i) => {
    const s = document.createElement('span');
    s.className = 'word';
    s.setAttribute('aria-hidden', 'true');
    s.textContent = w;
    return i ? [document.createTextNode(' '), s] : [s];
  }));
  const spans = [...h1.querySelectorAll('.word')];
  const tops = [...new Set(spans.map((s) => s.offsetTop))];
  spans.forEach((s, i) => {
    const line = tops.indexOf(s.offsetTop);
    s.animate(
      [{ opacity: 0, transform: 'translateY(0.35em)', filter: 'blur(6px)' }, { opacity: 1, transform: 'none', filter: 'blur(0)' }],
      { duration: 700, delay: 80 + line * 140 + i * 25, easing: 'cubic-bezier(0.23, 1, 0.32, 1)', fill: 'backwards' },
    );
  });
  const after = 80 + tops.length * 140 + 200;
  document.querySelector('.lede')?.animate(
    [{ opacity: 0, transform: 'translateY(8px)' }, { opacity: 1, transform: 'none' }],
    { duration: 600, delay: after, easing: 'cubic-bezier(0.23, 1, 0.32, 1)', fill: 'backwards' },
  );

  document.querySelectorAll('.facts dd').forEach((dd, i) => {
    const delay = after + 150 + i * 110;
    dd.animate(
      [{ opacity: 0, transform: 'translateY(6px) scale(0.92)', filter: 'blur(5px)' }, { opacity: 1, transform: 'none', filter: 'blur(0)' }],
      { duration: 650, delay, easing: SPRING, fill: 'backwards' },
    );
    // "100 MB" counts up; the final text is what was in the HTML.
    const m = dd.textContent.match(/^(\d+)(.*)$/);
    if (m && Number(m[1]) > 1) {
      const end = Number(m[1]), rest = m[2], final = dd.textContent, t0 = performance.now() + delay;
      dd.setAttribute('aria-label', final);
      const tick = (now) => {
        const k = Math.min(Math.max((now - t0) / 700, 0), 1);
        dd.textContent = `${Math.round(end * (1 - (1 - k) ** 3))}${rest}`;
        if (k < 1) requestAnimationFrame(tick); else dd.textContent = final;
      };
      requestAnimationFrame(tick);
    }
  });
}

// ---------- hero group tiles: 3D tilt with a glare that follows the cursor; neighbours lift a little too ----------

function groupTiles() {
  const list = document.querySelector('.groups');
  if (!list) return;
  const items = [...list.children];
  items.forEach((li, i) => {
    const tile = li.querySelector('.group');
    if (!tile) return;
    tile.addEventListener('pointermove', (e) => {
      if (!finePointer() || reduced()) return;
      const r = tile.getBoundingClientRect();
      const px = (e.clientX - r.left) / r.width, py = (e.clientY - r.top) / r.height;
      tile.style.setProperty('--rx', `${(0.5 - py) * 6}deg`);
      tile.style.setProperty('--ry', `${(px - 0.5) * 8}deg`);
      tile.style.setProperty('--gx', `${px * 100}%`);
      tile.style.setProperty('--gy', `${py * 100}%`);
    });
    tile.addEventListener('pointerenter', () => {
      if (!finePointer()) return;
      items.forEach((other, j) => other.classList.toggle('near', Math.abs(i - j) === 1));
    });
    tile.addEventListener('pointerleave', () => {
      tile.style.setProperty('--rx', '0deg');
      tile.style.setProperty('--ry', '0deg');
      items.forEach((other) => other.classList.remove('near'));
    });
  });
}

// ---------- text fields: a clear button; the words dissolve, each with a shadow, before the field empties ----------

function clearableFields() {
  document.querySelectorAll('input[type="text"][data-clearable]').forEach((input) => {
    const wrap = document.createElement('span');
    wrap.className = 'clearable';
    input.replaceWith(wrap);
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'clear-btn';
    btn.setAttribute('aria-label', 'Clear text');
    btn.innerHTML = '<svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path d="M3 3l10 10M13 3 3 13" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="square"/></svg>';
    wrap.append(input, btn);
    const sync = () => wrap.classList.toggle('has-text', input.value.length > 0);
    input.addEventListener('input', sync);
    sync();

    btn.addEventListener('click', () => {
      const text = input.value;
      const done = () => { input.value = ''; sync(); input.focus(); };
      if (!text || reduced() || !btn.animate) return done();
      // Ghost copy of the words on top of the field, then dissolve them one by one.
      const ghost = document.createElement('span');
      ghost.className = 'dissolve';
      ghost.setAttribute('aria-hidden', 'true');
      const words = text.split(/(\s+)/);
      ghost.append(...words.map((w) => {
        const s = document.createElement('span');
        s.textContent = w; // textContent: the field's text never becomes markup
        return s;
      }));
      wrap.append(ghost);
      input.style.color = 'transparent';
      const runs = [...ghost.children].map((s, i) => s.animate(
        [
          { opacity: 1, filter: 'blur(0)', transform: 'none', textShadow: '0 0 0 transparent' },
          { opacity: 0, filter: 'blur(4px)', transform: 'translateY(-6px) scale(1.08)', textShadow: '0 6px 6px rgba(20,17,14,0.35)' },
        ],
        { duration: 380, delay: i * 45, easing: 'ease-out', fill: 'forwards' },
      ).finished);
      Promise.all(runs).finally(() => { ghost.remove(); input.style.color = ''; done(); });
    });
  });
}

// ---------- page organizer: skeleton tiles while thumbnails render, then a blurred cross-fade ----------

export function showSkeleton(grid, count) {
  const n = Math.min(count, 12);
  grid.replaceChildren(...Array.from({ length: n }, () => {
    const s = document.createElement('div');
    s.className = 'thumb-skel';
    s.setAttribute('aria-hidden', 'true');
    return s;
  }));
}

export function revealThumbs(grid) {
  if (reduced()) return;
  [...grid.querySelectorAll('.thumb')].forEach((t, i) => t.animate(
    [{ opacity: 0, filter: 'blur(8px)', transform: 'scale(0.97)' }, { opacity: 1, filter: 'blur(0)', transform: 'none' }],
    { duration: 450, delay: Math.min(i, 12) * 40, easing: 'cubic-bezier(0.23, 1, 0.32, 1)', fill: 'backwards' },
  ));
}

export function initPolish() {
  try {
    if (!reduced()) heroIntro();
    groupTiles();
    clearableFields();
  } catch (e) {
    console.warn('UI polish skipped:', e); // decoration only: never block the tools
  }
}
