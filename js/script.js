// AutoInsight - data comes from js/data.js (generated from the Excel file, 8 sheets joined on Car_ID).
// Photos: images/<file>.jpg for featured cars; every other car gets a drawn illustration.

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
const dash = v => (v == null || v === '') ? '—' : v;
const num = n => n.toLocaleString('en-US');

// Approximate exchange rates to USD - used ONLY for budget filter, price sorting and "cheaper" verdicts.
const FX = { USD: 1, EUR: 1.08, GBP: 1.27, JPY: 0.0067, KRW: 0.00072, INR: 0.012, SEK: 0.095, CHF: 1.13, AED: 0.272, CNY: 0.138,
  DKK: 0.145, CAD: 0.73, AUD: 0.65, MAD: 0.10, PLN: 0.25, NZD: 0.60, MXN: 0.052, CZK: 0.043, SGD: 0.75, BRL: 0.18, RUB: 0.011,
  ZAR: 0.054, RON: 0.22, BGN: 0.55, NOK: 0.093 };

const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) { /* storage blocked: ignore */ } }
};

// ---------- prepare data ----------
function displayName(c) {
  if (c.b === '-') return c.m;
  return c.m.toLowerCase().startsWith(c.b.toLowerCase()) ? c.m : c.b + ' ' + c.m;
}
const byId = new Map();
CARS.forEach(c => {
  c.name = displayName(c);
  c.usd = c.price && FX[c.cur] ? c.price * FX[c.cur] : null;
  c.hay = [c.name, c.seg, c.co, c.body, c.fuel, c.y, c.eng].join(' ').toLowerCase();
  byId.set(c.id, c);
});

// ---------- formatting ----------
function money(amount, cur) {
  if (amount == null) return '—';
  try {
    return new Intl.NumberFormat(cur === 'INR' ? 'en-IN' : 'en-US', { style: 'currency', currency: cur, maximumFractionDigits: 0 }).format(amount);
  } catch (e) { return cur + ' ' + num(Math.round(amount)); }
}
const priceOf = c => c.price ? money(c.price, c.cur) : 'Price on request';
const isEV = c => c.fuel === 'Electric';
const tankLabel = c => isEV(c) ? 'Battery' : 'Tank';
function tankText(c) {
  if (isEV(c)) return c.bat ? c.bat + ' kWh' : '—';
  if (c.fuel === 'Hydrogen') return 'H₂ fuel cell';
  return c.tank ? '~' + c.tank + ' L' : '—';
}
function engineText(c) {
  if (!c.eng) return c.fuel || '—';
  return c.eng;
}
const seatText = c => c.seats ? c.seats + ' seats' : '—';
const hpText = c => c.hp ? num(c.hp) + ' hp' : '—';

// ---------- illustrations for cars without a photo ----------
function sil(path, win, wy = 106, r = 25) {
  const wheel = x => `<circle cx="${x}" cy="${wy}" r="${r}" fill="#0b0b0d"/><circle cx="${x}" cy="${wy}" r="${r * 0.55}" fill="currentColor" opacity=".55"/>`;
  return `<svg class="sil" viewBox="0 0 400 140" aria-hidden="true"><path d="${path}" fill="currentColor"/><path d="${win}" fill="#0b0b0d" opacity=".55"/>${wheel(95)}${wheel(305)}</svg>`;
}
const SIL = {
  Coupe: sil('M18 104 L22 88 Q30 80 70 76 L130 66 Q165 40 215 38 Q255 38 280 60 L330 70 Q378 76 382 92 L384 104 Z', 'M140 66 Q168 48 212 46 Q248 46 268 62 Z'),
  Convertible: sil('M18 104 L22 88 Q30 80 70 76 L150 68 L188 48 L204 50 L204 68 L330 72 Q378 78 382 92 L384 104 Z', 'M160 68 L188 52 L198 54 L198 68 Z'),
  Sedan: sil('M16 104 L18 86 Q22 78 60 74 L120 68 Q150 40 200 38 L255 38 Q295 42 315 66 L362 72 Q384 78 384 92 L384 104 Z', 'M128 68 Q154 48 198 46 L252 46 Q282 50 298 68 Z'),
  Hatchback: sil('M18 104 L20 86 Q24 76 70 72 L125 66 Q150 38 200 36 L290 36 Q322 40 338 68 L372 76 Q384 82 384 94 L384 104 Z', 'M132 66 Q156 46 200 44 L286 44 Q310 48 324 66 Z'),
  Wagon: sil('M16 104 L18 86 Q22 78 60 74 L120 68 Q150 40 200 38 L310 38 Q336 42 346 66 L372 72 Q386 78 386 92 L386 104 Z', 'M128 68 Q154 48 198 46 L306 46 Q328 50 336 68 Z'),
  SUV: sil('M16 106 L16 72 Q18 62 50 58 L120 52 Q140 24 190 22 L300 22 Q335 26 345 58 L370 66 Q386 72 386 86 L386 106 Z', 'M128 54 Q146 32 190 30 L294 30 Q322 34 334 56 Z', 108, 27),
  MPV: sil('M16 106 L16 78 Q20 66 60 60 L110 52 Q130 26 170 24 L310 24 Q340 28 348 54 L372 64 Q386 70 386 86 L386 106 Z', 'M118 54 Q136 34 172 32 L304 32 Q328 36 338 54 Z', 108, 26),
  Pickup: sil('M16 106 L16 80 Q20 72 60 68 L108 64 Q124 36 164 34 L212 34 Q234 38 244 64 L384 64 L386 106 Z', 'M116 64 Q130 44 164 42 L208 42 Q226 46 234 64 Z', 108, 27),
  Van: sil('M16 106 L16 62 Q18 50 40 46 L90 38 Q100 26 130 24 L350 24 Q384 24 386 58 L386 106 Z', 'M102 56 L106 38 Q114 32 132 32 L340 32 Q372 32 376 56 Z', 108, 26)
};
function hue(s) { let h = 0; for (const ch of String(s)) h = (h * 31 + ch.charCodeAt(0)) % 360; return h; }
function initials(c) { return c.b === '-' ? 'AI' : c.b.replace(/[^A-Za-z0-9 ]/g, '').split(' ').filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase(); }
function art(c) {
  if (c.img) return `<img src="images/${c.img}.jpg" alt="${esc(c.name)}" loading="lazy">`;
  return `<div class="ph" style="--h:${hue(c.b)}" role="img" aria-label="${esc(c.name)} illustration">${SIL[c.body] || SIL.Coupe}<span class="mono">${esc(initials(c))}</span></div>`;
}

// ---------- toast ----------
let toastT;
function toast(msg) {
  const t = $('toast'); t.textContent = msg; t.classList.remove('hidden');
  clearTimeout(toastT); toastT = setTimeout(() => t.classList.add('hidden'), 2600);
}

// ---------- saved + compare state ----------
let saved = store.get('ai_saved', []).filter(id => byId.has(id));
let cmp = store.get('ai_cmp', [null, null]).map(id => byId.has(id) ? id : null);
if (cmp.length !== 2) cmp = [null, null];

function updateBadges() {
  $('savedCount').textContent = saved.length;
  $('cmpCount').textContent = cmp.filter(Boolean).length;
}
function toggleSave(id) {
  const i = saved.indexOf(id);
  if (i >= 0) { saved.splice(i, 1); toast('Removed from saved cars'); } else { saved.push(id); toast('Saved: ' + byId.get(id).name); }
  store.set('ai_saved', saved); updateBadges(); refreshHearts(); drawDrawer();
}
function refreshHearts() {
  document.querySelectorAll('[data-save]').forEach(b => b.classList.toggle('on', saved.includes(b.dataset.save)));
  document.querySelectorAll('[data-cmp]').forEach(b => {
    const on = cmp.includes(b.dataset.cmp); b.classList.toggle('on', on); b.textContent = on ? '✓ Comparing' : '+ Compare';
  });
}
function setCompare(id, slot) {
  if (slot == null) {
    const at = cmp.indexOf(id);
    if (at >= 0) { cmp[at] = null; toast('Removed from comparison'); }
    else {
      const free = cmp.indexOf(null);
      if (free < 0) { toast('Two cars already selected - remove one first'); drawTray(); return; }
      cmp[free] = id; toast(byId.get(id).name + ' added to compare');
    }
  } else { cmp[slot] = id; }
  store.set('ai_cmp', cmp); updateBadges(); refreshHearts(); drawTray(); drawCompare();
}

// ---------- searchable picker (used by compare + finance) ----------
function picker(host, placeholder, onPick) {
  host.innerHTML = `<input type="search" placeholder="${esc(placeholder)}" autocomplete="off" aria-label="${esc(placeholder)}"><ul class="pick-list hidden"></ul>`;
  const input = host.querySelector('input'), list = host.querySelector('ul');
  const render = () => {
    const terms = input.value.toLowerCase().split(/\s+/).filter(Boolean);
    if (!terms.length) { list.classList.add('hidden'); return; }
    const hits = CARS.filter(c => terms.every(t => c.hay.includes(t))).slice(0, 8);
    list.innerHTML = hits.length ? hits.map(c => `<li data-id="${c.id}"><span class="pk-img">${art(c)}</span><span><b>${esc(c.name)}</b><small>${dash(c.y)} · ${esc(c.body || '')} · ${priceOf(c)}</small></span></li>`).join('')
      : '<li class="none">No cars found</li>';
    list.classList.remove('hidden');
  };
  input.addEventListener('input', render);
  input.addEventListener('focus', render);
  list.addEventListener('mousedown', e => {
    const li = e.target.closest('li[data-id]'); if (!li) return;
    e.preventDefault(); onPick(li.dataset.id); input.value = ''; list.classList.add('hidden'); input.blur();
  });
  input.addEventListener('blur', () => setTimeout(() => list.classList.add('hidden'), 120));
}

// ---------- hero finder, budget & era lists ----------
const BUDGETS = [['All', 'Any budget'], ['0-20000', 'Under $20k'], ['20000-50000', '$20k - $50k'], ['50000-100000', '$50k - $100k'],
  ['100000-250000', '$100k - $250k'], ['250000-1000000', '$250k - $1M'], ['1000000-', 'Above $1M']];
const ERAS = [['All', 'Any model year'], ['2020-', '2020 and newer'], ['2010-2019', '2010 - 2019'], ['2000-2009', '2000 - 2009'], ['1980-1999', '1980 - 1999'], ['-1979', '1979 and older']];
const uniq = key => [...new Set(CARS.map(c => c[key]).filter(Boolean))].sort();
const fill = (sel, items) => items.forEach(i => $(sel).add(Array.isArray(i) ? new Option(i[1], i[0]) : new Option(i, i)));

const brandCount = {}; CARS.forEach(c => { if (c.b !== '-') brandCount[c.b] = (brandCount[c.b] || 0) + 1; });
const brands = Object.keys(brandCount).sort((a, b) => a.localeCompare(b));
fill('brand', brands.map(b => [b, `${b} (${brandCount[b]})`]));
fill('body', uniq('body')); fill('fuel', uniq('fuel')); fill('trans', uniq('trn'));
fill('seats', [...new Set(CARS.map(c => c.seats).filter(Boolean))].sort((a, b) => a - b).map(s => [String(s), s + ' seats']));
fill('budget', BUDGETS); fill('era', ERAS);
fill('fBody', uniq('body')); fill('fFuel', uniq('fuel')); fill('fBudget', BUDGETS);

// ---------- hero stats + brand chips ----------
(function stats() {
  const countries = new Set(CARS.map(c => c.co).filter(Boolean)).size;
  const years = CARS.filter(c => c.y).map(c => c.y);
  $('statbar').innerHTML = [[num(CARS.length), 'Cars listed'], [num(brands.length), 'Brands'], [countries, 'Countries'], [Math.min(...years) + ' - ' + Math.max(...years), 'Model years']]
    .map(s => `<div><b>${s[0]}</b><span>${s[1]}</span></div>`).join('');
  $('heroSub').textContent = `${num(CARS.length)} cars from ${brands.length} brands. Browse, compare any two side by side, plan your finance and book a test drive.`;
  const top = brands.slice().sort((a, b) => brandCount[b] - brandCount[a]).slice(0, 14);
  $('brandChips').innerHTML = top.map(b => `<button class="chip" data-brand="${esc(b)}">${esc(b)} <small>${brandCount[b]}</small></button>`).join('');
})();

// ---------- featured showcase ----------
const FEATURED_ORDER = ['abarth-124-spider', 'aston-martin-one-77', 'aston-martin-v12-zagato', 'aston-martin-valiant', 'red-coupe', 'audi-tt-rs',
  'bentley-continental-gt3-r', 'bentley-batur', 'bmw-z3-m-roadster', 'bugatti-veyron-vitesse', 'maruti-suzuki-fronx', 'ferrari-250-gte',
  'ferrari-410-superamerica', 'hennessey-venom-f5', 'lamborghini-huracan', 'koenigsegg-gemera', 'lancia-stratos', 'lotus-excel'];
const featured = FEATURED_ORDER.map(f => CARS.find(c => c.img === f)).filter(Boolean);
let current = 0;
function drawStrip() {
  $('strip').innerHTML = featured.map((c, i) => `<div class="thumb ${i === current ? 'active' : ''}" data-i="${i}" tabindex="0" role="button" aria-label="${esc(c.name)}"><img src="images/${c.img}.jpg" alt="" loading="lazy"><div>${esc(c.m.split(' (')[0])}</div></div>`).join('');
}
function drawShowcase() {
  const c = featured[current];
  $('sBrand').textContent = c.b === '-' ? 'Featured car' : c.b;
  $('sName').textContent = c.m;
  $('sMeta').textContent = [c.y, c.body, c.seg].filter(Boolean).join(' · ');
  $('sPrice').textContent = priceOf(c);
  $('sImg').innerHTML = art(c);
  $('sFacts').innerHTML = [['Power', hpText(c)], ['Top speed', c.sp ? c.sp + ' km/h' : '—'], ['0-100 km/h', c.ac ? c.ac + ' s' : '—'], ['Engine', engineText(c)], ['Seats', dash(c.seats)], [tankLabel(c), tankText(c)]]
    .map(f => `<div class="fact"><b>${esc(f[1])}</b><span>${f[0]}</span></div>`).join('');
}
function selectFeatured(i) { current = (i + featured.length) % featured.length; drawStrip(); drawShowcase(); }
$('prev').onclick = () => selectFeatured(current - 1);
$('next').onclick = () => selectFeatured(current + 1);
$('sView').onclick = () => openModal(featured[current].id);
$('strip').addEventListener('click', e => { const t = e.target.closest('.thumb'); if (t) selectFeatured(+t.dataset.i); });
$('strip').addEventListener('keydown', e => { if (e.key === 'Enter') { const t = e.target.closest('.thumb'); if (t) selectFeatured(+t.dataset.i); } });

// ---------- YOUR CARS: filter, sort, paginate ----------
const PAGE = 24; let shown = PAGE; let filtered = [];
function inRange(v, spec) {
  if (spec === 'All') return true;
  if (v == null) return false;
  const [lo, hi] = spec.split('-'); return (lo === '' || v >= +lo) && (hi === '' || v <= +hi);
}
function applyFilters() {
  const terms = $('search').value.toLowerCase().split(/\s+/).filter(Boolean);
  const f = { brand: $('brand').value, body: $('body').value, fuel: $('fuel').value, trans: $('trans').value, seats: $('seats').value, budget: $('budget').value, era: $('era').value };
  filtered = CARS.filter(c => terms.every(t => c.hay.includes(t)) && (f.brand === 'All' || c.b === f.brand) && (f.body === 'All' || c.body === f.body) &&
    (f.fuel === 'All' || c.fuel === f.fuel) && (f.trans === 'All' || c.trn === f.trans) && (f.seats === 'All' || String(c.seats) === f.seats) &&
    inRange(c.usd, f.budget) && inRange(c.y, f.era));
  const s = $('sort').value;
  const asc = (k, miss = Infinity) => (a, b) => (a[k] ?? miss) - (b[k] ?? miss);
  const desc = k => (a, b) => (b[k] ?? -1) - (a[k] ?? -1);
  const sorters = { year: desc('y'), yearAsc: asc('y'), priceAsc: asc('usd'), priceDesc: desc('usd'), hp: desc('hp'), speed: desc('sp'), accel: asc('ac', 99), name: (a, b) => a.name.localeCompare(b.name) };
  filtered.sort(sorters[s]);
  shown = PAGE; drawGrid();
}
function cardHTML(c) {
  const sp = [['Power', hpText(c)], ['Type', dash(c.body)], [tankLabel(c), tankText(c)], ['Seats', dash(c.seats)], ['Engine', engineText(c)]];
  return `<article class="car" data-id="${c.id}">
    <div class="car-img" data-view="${c.id}">${art(c)}<span class="badge">${dash(c.y)}</span>${c.fuel ? `<span class="badge fuel f-${c.fuel}">${c.fuel}</span>` : ''}
      <button class="heart ${saved.includes(c.id) ? 'on' : ''}" data-save="${c.id}" aria-label="Save ${esc(c.name)}">&#9829;</button></div>
    <div class="car-body">
      <p class="car-seg">${esc([c.seg, c.co].filter(Boolean).join(' · '))}</p>
      <h3 data-view="${c.id}">${esc(c.name)}</h3>
      <p class="price">${esc(priceOf(c))}</p>
      <dl class="specs">${sp.map(s => `<div><dt>${s[0]}</dt><dd title="${esc(s[1])}">${esc(s[1])}</dd></div>`).join('')}</dl>
      <div class="car-actions"><button class="btn small" data-view="${c.id}">View details</button>
        <button class="btn ghost small ${cmp.includes(c.id) ? 'on' : ''}" data-cmp="${c.id}">${cmp.includes(c.id) ? '✓ Comparing' : '+ Compare'}</button></div>
    </div></article>`;
}
function drawGrid() {
  $('count').textContent = `Showing ${Math.min(shown, filtered.length)} of ${num(filtered.length)} cars (${num(CARS.length)} in total)`;
  $('empty').classList.toggle('hidden', filtered.length > 0);
  $('grid').innerHTML = filtered.slice(0, shown).map(cardHTML).join('');
  const left = filtered.length - shown;
  $('more').classList.toggle('hidden', left <= 0);
  $('more').textContent = `Show more cars (${num(Math.max(left, 0))} left)`;
}
['search', 'brand', 'body', 'fuel', 'trans', 'seats', 'budget', 'era', 'sort'].forEach(id => $(id).addEventListener('input', applyFilters));
$('more').onclick = () => { shown += PAGE; drawGrid(); };
$('reset').onclick = () => { ['brand', 'body', 'fuel', 'trans', 'seats', 'budget', 'era'].forEach(id => $(id).value = 'All'); $('search').value = ''; $('sort').value = 'year'; applyFilters(); };
$('grid').addEventListener('click', e => {
  const v = e.target.closest('[data-view]'), s = e.target.closest('[data-save]'), c = e.target.closest('[data-cmp]');
  if (s) { e.stopPropagation(); toggleSave(s.dataset.save); }
  else if (c) setCompare(c.dataset.cmp);
  else if (v) openModal(v.dataset.view);
});
$('brandChips').addEventListener('click', e => {
  const b = e.target.closest('[data-brand]'); if (!b) return;
  $('brand').value = b.dataset.brand; applyFilters(); $('collection').scrollIntoView();
});
$('finder').addEventListener('submit', e => {
  e.preventDefault();
  $('body').value = $('fBody').value; $('fuel').value = $('fFuel').value; $('budget').value = $('fBudget').value;
  applyFilters(); $('collection').scrollIntoView();
});

// ---------- detail modal ----------
function specTable(rows) {
  return `<table class="spec-table">${rows.filter(r => r[1] != null && r[1] !== '').map(r => `<tr><th>${r[0]}</th><td>${esc(r[1])}</td></tr>`).join('')}</table>`;
}
function openModal(id) {
  const c = byId.get(id); if (!c) return;
  const n = (v, u) => v != null ? num(v) + u : null;
  const perf = [['Engine type', c.eng], ['Fuel type', c.fuelRaw || c.fuel], ['Displacement', n(c.cc, ' cc')], ['Power', n(c.hp, ' hp')], ['Torque', n(c.tq, ' Nm')],
    ['Top speed', n(c.sp, ' km/h')], ['0-100 km/h', c.ac ? c.ac + ' s' : null], ['Transmission', c.tr], ['Drive type', c.dr]];
  const eff = [[tankLabel(c) + ' capacity', c.fuel === 'Hydrogen' ? 'Hydrogen fuel cell' : (tankText(c) === '—' ? null : tankText(c) + (c.tank ? ' (estimate)' : ''))],
    ['Electric range', n(c.rng, ' km')], ['Fuel economy', c.mil], ['Efficiency', c.kmpl ? c.kmpl + ' km/l' : null], ['CO₂ emissions', c.co2 != null ? c.co2 + ' g/km' : null],
    ['Maintenance cost', c.maint ? money(c.maint, c.cur) : null]];
  const dim = [['Seating capacity', c.seats], ['Length', n(c.len, ' mm')], ['Width', n(c.wid, ' mm')], ['Height', n(c.hei, ' mm')], ['Wheelbase', n(c.wb, ' mm')],
    ['Ground clearance', n(c.gc, ' mm')], ['Boot space', n(c.boot, ' L')], ['Kerb weight', n(c.wt, ' kg')]];
  const build = [['Safety rating', c.safe], ['Body material', c.mat], ['Wheels and tyres', c.tyre], ['Suspension', c.susp], ['Brakes', c.brk]];
  const fav = saved.includes(c.id);
  $('modalBody').innerHTML = `
    <div class="m-top">
      <div class="m-img">${art(c)}${c.img ? '' : '<p class="fine">Illustration - photo not available for this model.</p>'}</div>
      <div class="m-info">
        <p class="tag">${esc(c.b === '-' ? 'Featured car' : c.b)}${c.co ? ' · ' + esc(c.co) : ''}</p>
        <h2 class="m-title">${esc(c.name)}</h2>
        <p class="muted">${esc([c.y, c.body, c.seg].filter(Boolean).join(' · '))}</p>
        <p class="m-price">${esc(priceOf(c))}${c.price && c.cur ? `<small>${c.cur}</small>` : ''}</p>
        <div class="facts f3">${[['Power', hpText(c)], ['Type', dash(c.body)], [tankLabel(c), tankText(c)], ['Engine', engineText(c)], ['Seats', dash(c.seats)], ['Top speed', c.sp ? c.sp + ' km/h' : '—']]
          .map(f => `<div class="fact"><b>${esc(f[1])}</b><span>${f[0]}</span></div>`).join('')}</div>
        <div class="m-actions">
          <a class="btn" href="#bookForm" data-jump>Book a test drive</a>
          <button class="btn ghost" data-cmp="${c.id}">+ Compare</button>
          <button class="btn ghost" data-save="${c.id}">${fav ? '♥ Saved' : '♡ Save'}</button>
          ${c.price ? `<button class="btn ghost" data-emi="${c.id}">EMI calculator</button>` : ''}
        </div>
      </div>
    </div>
    <div class="m-specs">
      <div><h4>Engine and performance</h4>${specTable(perf)}</div>
      <div><h4>Fuel and efficiency</h4>${specTable(eff)}</div>
      <div><h4>Dimensions</h4>${specTable(dim)}</div>
      <div><h4>Safety and build</h4>${specTable(build)}</div>
    </div>
    ${c.src ? `<p class="fine">Reference: <a href="${esc(c.src)}" target="_blank" rel="noopener">${esc(c.src)}</a></p>` : ''}
    <form id="bookForm" class="form book card-box">
      <h4>Book a test drive or ask for the best offer</h4>
      <div class="two"><label>Full name<input name="name" required autocomplete="name"></label><label>Phone<input name="phone" type="tel" required autocomplete="tel" pattern="[0-9+ ()-]{7,}"></label></div>
      <div class="two"><label>Email<input name="email" type="email" required autocomplete="email"></label><label>City<input name="city" required></label></div>
      <div class="two"><label>Preferred date<input name="date" type="date" required></label>
        <label>I want to<select name="type"><option>Book a test drive</option><option>Get the best price</option><option>Ask about finance</option></select></label></div>
      <button class="btn" type="submit">Send request</button>
    </form>`;
  const d = $('bookForm').elements.date; d.min = new Date().toISOString().slice(0, 10);
  $('bookForm').onsubmit = e => {
    e.preventDefault();
    const data = Object.fromEntries(new FormData(e.target)); data.car = c.name; data.carId = c.id; data.at = new Date().toISOString();
    const ref = 'AI-' + Math.random().toString(36).slice(2, 8).toUpperCase(); data.ref = ref;
    // No backend in this project: requests are kept in this browser only (localStorage). Connect an API here to really send them.
    store.set('ai_requests', [...store.get('ai_requests', []), data]);
    e.target.innerHTML = `<div class="done"><h4>Request received</h4><p>Thank you, ${esc(data.name)}. Your reference is <b>${ref}</b>. Our advisor will contact you on ${esc(data.phone)} about the ${esc(c.name)}.</p></div>`;
  };
  $('modal').classList.remove('hidden'); document.body.classList.add('lock');
  $('modal').scrollTop = 0; $('modal').querySelector('.modal-box').scrollTop = 0;
  $('modal').dataset.id = id; refreshHearts();
}
function closeModal() { $('modal').classList.add('hidden'); document.body.classList.remove('lock'); }
$('closeModal').onclick = closeModal;
$('modal').addEventListener('mousedown', e => { if (e.target === $('modal')) closeModal(); });
$('modalBody').addEventListener('click', e => {
  const s = e.target.closest('[data-save]'), c = e.target.closest('[data-cmp]'), m = e.target.closest('[data-emi]'), j = e.target.closest('[data-jump]');
  if (s) { toggleSave(s.dataset.save); s.textContent = saved.includes(s.dataset.save) ? '♥ Saved' : '♡ Save'; }
  else if (c) setCompare(c.dataset.cmp);
  else if (j) { e.preventDefault(); $('bookForm').scrollIntoView({ behavior: 'smooth', block: 'center' }); $('bookForm').elements.name.focus({ preventScroll: true }); }
  else if (m) { closeModal(); setFinanceCar(m.dataset.emi); $('finance').scrollIntoView(); }
});

// ---------- saved drawer ----------
function drawDrawer() {
  $('drawerBody').innerHTML = saved.length ? saved.map(id => { const c = byId.get(id);
    return `<div class="saved-row"><span class="pk-img" data-view="${id}">${art(c)}</span><div data-view="${id}"><b>${esc(c.name)}</b><small>${dash(c.y)} · ${esc(priceOf(c))}</small></div>
      <button class="btn ghost small" data-cmp="${id}">+ Compare</button><button class="x" data-save="${id}" aria-label="Remove">&times;</button></div>`; }).join('')
    : '<p class="muted">No saved cars yet. Press the heart on any car to keep it here.</p>';
  refreshHearts();
}
$('openSaved').onclick = () => { drawDrawer(); $('drawer').classList.remove('hidden'); };
$('closeDrawer').onclick = () => $('drawer').classList.add('hidden');
$('drawer').addEventListener('mousedown', e => { if (e.target === $('drawer')) $('drawer').classList.add('hidden'); });
$('drawerBody').addEventListener('click', e => {
  const s = e.target.closest('[data-save]'), c = e.target.closest('[data-cmp]'), v = e.target.closest('[data-view]');
  if (s) toggleSave(s.dataset.save); else if (c) setCompare(c.dataset.cmp); else if (v) { $('drawer').classList.add('hidden'); openModal(v.dataset.view); }
});
document.addEventListener('keydown', e => { if (e.key === 'Escape') { closeModal(); $('drawer').classList.add('hidden'); } });

// ---------- COMPARE ----------
function slotHTML(i) {
  const c = byId.get(cmp[i]);
  const label = i ? 'Car B' : 'Car A';
  return `<p class="slot-label">${label}</p>` + (c ? `<div class="slot-car"><div class="slot-img">${art(c)}</div><div><h3>${esc(c.name)}</h3><p class="muted">${dash(c.y)} · ${esc(c.body || '')}</p><p class="price">${esc(priceOf(c))}</p>
    <button class="btn ghost small" data-clear="${i}">Remove</button></div></div>` : '<div class="slot-empty">No car selected</div>') + `<div class="picker" id="pick${i}"></div>`;
}
const ROWS = [
  ['Overview'],
  ['Price', c => priceOf(c), c => c.usd, 'low'],
  ['Brand', c => c.b === '-' ? null : c.b], ['Country', c => c.co], ['Model year', c => c.y], ['Body type', c => c.body], ['Segment', c => c.seg],
  ['Engine and performance'],
  ['Engine type', c => c.eng], ['Fuel type', c => c.fuelRaw || c.fuel], ['Displacement', c => c.cc ? num(c.cc) + ' cc' : null],
  ['Power', c => c.hp ? num(c.hp) + ' hp' : null, c => c.hp, 'high'], ['Torque', c => c.tq ? c.tq + ' Nm' : null, c => c.tq, 'high'],
  ['Top speed', c => c.sp ? c.sp + ' km/h' : null, c => c.sp, 'high'], ['0-100 km/h', c => c.ac ? c.ac + ' s' : null, c => c.ac, 'low'],
  ['Transmission', c => c.tr], ['Drive type', c => c.dr],
  ['Fuel and efficiency'],
  ['Fuel tank (est.)', c => isEV(c) || c.fuel === 'Hydrogen' ? 'Not applicable' : (c.tank ? '~' + c.tank + ' L' : null), c => isEV(c) ? null : c.tank, 'high'],
  ['Battery', c => c.bat ? c.bat + ' kWh' : null, c => c.bat, 'high'], ['Electric range', c => c.rng ? c.rng + ' km' : null, c => c.rng, 'high'],
  ['Fuel economy', c => c.mil], ['Efficiency', c => c.kmpl ? c.kmpl + ' km/l' : null, c => c.kmpl, 'high'],
  ['CO₂ emissions', c => c.co2 != null ? c.co2 + ' g/km' : null, c => c.co2, 'low'],
  ['Maintenance cost', c => c.maint ? money(c.maint, c.cur) : null, c => c.maint && FX[c.cur] ? c.maint * FX[c.cur] : null, 'low'],
  ['Space and size'],
  ['Seating capacity', c => c.seats ? c.seats + ' seats' : null, c => c.seats, 'high'], ['Boot space', c => c.boot ? c.boot + ' L' : null, c => c.boot, 'high'],
  ['Length', c => c.len ? num(c.len) + ' mm' : null], ['Width', c => c.wid ? num(c.wid) + ' mm' : null], ['Height', c => c.hei ? num(c.hei) + ' mm' : null],
  ['Wheelbase', c => c.wb ? num(c.wb) + ' mm' : null], ['Ground clearance', c => c.gc ? c.gc + ' mm' : null],
  ['Kerb weight', c => c.wt ? num(c.wt) + ' kg' : null, c => c.wt, 'low'],
  ['Safety'],
  ['Safety rating', c => c.safe]
];
function drawCompare() {
  [0, 1].forEach(i => { $('slot' + 'AB'[i]).innerHTML = slotHTML(i); picker($('pick' + i), 'Search and choose ' + (i ? 'Car B' : 'Car A') + '...', id => setCompare(id, i)); });
  const A = byId.get(cmp[0]), B = byId.get(cmp[1]), out = $('cmpResult');
  if (!A || !B) { out.innerHTML = '<p class="muted center">Select two cars to see the comparison.</p>'; return; }
  let winsA = 0, winsB = 0, body = '';
  const verdicts = [];
  ROWS.forEach(r => {
    if (r.length === 1) { body += `<tr class="grp"><th colspan="3">${r[0]}</th></tr>`; return; }
    const [label, show, val, better] = r; const sa = show(A), sb = show(B);
    if (sa == null && sb == null) return;
    let ca = '', cb = '';
    if (val && better) {
      const x = val(A), y = val(B);
      if (x != null && y != null && x !== y) {
        const aWins = better === 'high' ? x > y : x < y;
        if (aWins) { ca = 'win'; winsA++; } else { cb = 'win'; winsB++; }
        verdicts.push([label, aWins ? A : B, aWins ? x : y, aWins ? y : x, better]);
      }
    }
    body += `<tr><th>${label}</th><td class="${ca}">${esc(dash(sa))}</td><td class="${cb}">${esc(dash(sb))}</td></tr>`;
  });
  const sameCur = A.cur && A.cur === B.cur;
  const vline = ([label, car]) => `<li><b>${esc(car.name)}</b> ${{ Price: 'is cheaper', 'Power': 'is more powerful', 'Top speed': 'has the higher top speed', '0-100 km/h': 'is quicker 0-100 km/h', 'Seating capacity': 'seats more people',
    'CO₂ emissions': 'emits less CO₂', 'Kerb weight': 'is lighter', 'Torque': 'has more torque', 'Boot space': 'has more boot space' }[label] || ''}</li>`;
  const keyV = verdicts.filter(v => ['Price', 'Power', 'Top speed', '0-100 km/h', 'Seating capacity', 'CO₂ emissions'].includes(v[0]));
  const leader = winsA === winsB ? 'Both cars are evenly matched on the spec lines above.' : `<b>${esc((winsA > winsB ? A : B).name)}</b> leads on ${Math.max(winsA, winsB)} of ${winsA + winsB} comparable specs.`;
  out.innerHTML = `
    <div class="cmp-head">
      <div class="cmp-col">${'<div class="cmp-img">' + art(A) + '</div>'}<h3>${esc(A.name)}</h3><p class="price">${esc(priceOf(A))}</p><button class="btn small" data-view="${A.id}">View details</button></div>
      <div class="cmp-col">${'<div class="cmp-img">' + art(B) + '</div>'}<h3>${esc(B.name)}</h3><p class="price">${esc(priceOf(B))}</p><button class="btn small" data-view="${B.id}">View details</button></div>
    </div>
    <div class="verdict card-box"><h4>Quick verdict</h4><p>${leader}</p>${keyV.length ? '<ul>' + keyV.map(vline).join('') + '</ul>' : ''}
      ${!sameCur && A.price && B.price ? '<p class="fine">Prices are in different currencies; "cheaper" uses approximate exchange rates.</p>' : ''}</div>
    <div class="table-scroll"><table class="cmp-table"><thead><tr><th>Specification</th><th>${esc(A.name)}</th><th>${esc(B.name)}</th></tr></thead><tbody>${body}</tbody></table></div>
    <p class="fine">Highlighted cells show the better value for that spec. Fuel tank capacity is an estimate.</p>`;
}
['slotA', 'slotB'].forEach(id => $(id).addEventListener('click', e => { const b = e.target.closest('[data-clear]'); if (b) { setCompare(null, +b.dataset.clear); } }));
$('cmpResult').addEventListener('click', e => { const v = e.target.closest('[data-view]'); if (v) openModal(v.dataset.view); });

// compare tray (bottom bar)
let cmpInView = false;
new IntersectionObserver(en => { cmpInView = en[0].isIntersecting; drawTray(); }, { rootMargin: '-80px 0px -80px 0px' }).observe($('compare'));
function drawTray() {
  const t = $('tray'), n = cmp.filter(Boolean).length;
  t.classList.toggle('hidden', n === 0 || cmpInView);
  t.innerHTML = [0, 1].map(i => { const c = byId.get(cmp[i]); return c ? `<div class="tray-slot"><span class="pk-img">${art(c)}</span><span>${esc(c.name)}</span><button class="x" data-clear="${i}" aria-label="Remove">&times;</button></div>` : '<div class="tray-slot empty">Add a car</div>'; }).join('') +
    `<a href="#compare" class="btn small ${n < 2 ? 'disabled' : ''}">${n < 2 ? 'Pick one more' : 'Compare now'}</a>`;
}
$('tray').addEventListener('click', e => { const b = e.target.closest('[data-clear]'); if (b) setCompare(null, +b.dataset.clear); });

// ---------- FINANCE ----------
fill('finCur', Object.keys(FX).sort());
$('finCur').value = 'INR';
function setFinanceCar(id) {
  const c = byId.get(id); if (!c || !c.price) return;
  $('finCur').value = c.cur; $('finPrice').value = c.price; drawFinance();
  $('finPick').querySelector('input').placeholder = c.name;
}
picker($('finPick'), 'Search a car to use its price...', id => { const c = byId.get(id); if (!c.price) { toast('That car has no listed price'); return; } setFinanceCar(id); });
function drawFinance() {
  const price = +$('finPrice').value || 0, cur = $('finCur').value, down = +$('finDown').value, rate = +$('finRate').value, yrs = +$('finYears').value;
  $('finDownL').textContent = down + '%'; $('finRateL').textContent = rate + '%'; $('finYearsL').textContent = yrs + (yrs > 1 ? ' years' : ' year');
  const loan = price * (1 - down / 100), r = rate / 1200, n = yrs * 12;
  const emi = r ? loan * r * Math.pow(1 + r, n) / (Math.pow(1 + r, n) - 1) : loan / n;
  const total = emi * n, interest = total - loan, pct = total ? Math.round(loan / total * 100) : 100;
  $('emi').textContent = money(emi, cur);
  $('donut').style.background = `conic-gradient(var(--red) 0 ${pct}%, #3a3a44 ${pct}% 100%)`;
  $('donut').innerHTML = `<span>${pct}%<small>principal</small></span>`;
  $('finList').innerHTML = [['Car price', money(price, cur)], ['Down payment', money(price * down / 100, cur)], ['Loan amount', money(loan, cur)], ['Total interest', money(interest, cur)], ['Total payable (with down payment)', money(total + price * down / 100, cur)]]
    .map(x => `<li><span>${x[0]}</span><b>${x[1]}</b></li>`).join('');
}
['finPrice', 'finCur', 'finDown', 'finRate', 'finYears'].forEach(id => $(id).addEventListener('input', drawFinance));

// ---------- INSIGHTS (computed from all cars) ----------
function ranking(title, key, unit, low) {
  const rows = CARS.filter(c => c[key] != null).sort((a, b) => low ? a[key] - b[key] : b[key] - a[key]).slice(0, 6);
  const best = rows[0][key];
  return `<div class="chart"><h3>${title}</h3>` + rows.map(c =>
    `<div class="row"><span title="${esc(c.name)}">${esc(c.name)}</span><div class="bar"><i style="width:${low ? best / c[key] * 100 : c[key] / best * 100}%"></i></div><b>${num(c[key])}${unit}</b></div>`).join('') +
    `<p class="note">${esc(rows[0].name)} leads with ${num(best)}${unit}.</p></div>`;
}
function distribution(title, key) {
  const m = {}; CARS.forEach(c => { if (c[key]) m[c[key]] = (m[c[key]] || 0) + 1; });
  const rows = Object.entries(m).sort((a, b) => b[1] - a[1]).slice(0, 7), top = rows[0][1];
  return `<div class="chart"><h3>${title}</h3>` + rows.map(r => `<div class="row"><span>${esc(r[0])}</span><div class="bar"><i style="width:${r[1] / top * 100}%"></i></div><b>${num(r[1])}</b></div>`).join('') + `<p class="note">Number of cars in the collection.</p></div>`;
}
function drawInsights() {
  const hp = CARS.filter(c => c.hp).map(c => c.hp);
  const kpis = [['Cars in collection', num(CARS.length)], ['Average power', Math.round(hp.reduce((s, x) => s + x, 0) / hp.length) + ' hp'],
    ['Highest top speed', Math.max(...CARS.filter(c => c.sp).map(c => c.sp)) + ' km/h'], ['Quickest 0-100', Math.min(...CARS.filter(c => c.ac).map(c => c.ac)) + ' s']];
  $('kpis').innerHTML = kpis.map(k => `<div class="fact"><b>${k[1]}</b><span>${k[0]}</span></div>`).join('');
  $('charts').innerHTML = ranking('Most powerful (hp)', 'hp', ' hp') + ranking('Highest top speed (km/h)', 'sp', ' km/h') + ranking('Quickest 0-100 km/h', 'ac', ' s', true) +
    distribution('Cars by body type', 'body') + distribution('Cars by fuel type', 'fuel') + distribution('Most listed brands', 'b');
}

// ---------- contact ----------
$('contactForm').addEventListener('submit', e => {
  e.preventDefault();
  const d = Object.fromEntries(new FormData(e.target)); d.at = new Date().toISOString();
  store.set('ai_messages', [...store.get('ai_messages', []), d]); // demo only: no server, kept in this browser
  e.target.reset(); toast('Thank you - your message has been received');
});

// ---------- start ----------
updateBadges(); selectFeatured(0); applyFilters(); drawInsights(); drawFinance(); drawCompare(); drawTray(); drawDrawer();
