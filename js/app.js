// Palestra PWA: interfaccia e logica.
const state = {
  tab: 'train',
  program: '',       // id del programma in uso (es. "PROGRAMMA N°15")
  programs: [],      // tutti i programmi importati, dal più vecchio al più recente
  exercises: new Map(),
  workouts: [],
  sessions: [],
  draft: null,
  coach: null,       // file Excel del coach (copia originale + posizioni delle celle)
  pending: null,     // import in attesa di conferma
  progressEx: null,  // esercizio selezionato nei progressi
  progressProg: 'all', // programma mostrato nei progressi ('all' = tutti)
  openSession: null, // sessione espansa nello storico
  preStart: null,    // scheda scelta, prima di iniziare
};

const $view = document.getElementById('view');
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const todayISO = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
const fmtDate = (iso) => new Date(iso + 'T12:00:00').toLocaleDateString('it-IT', { weekday: 'short', day: '2-digit', month: '2-digit', year: '2-digit' });
const toNum = (s) => { const n = parseFloat(String(s).replace(',', '.')); return Number.isFinite(n) ? n : null; };
const VERSION = 23; // come CACHE in sw.js
const fmtKg = (n) => (n == null ? '–' : (Math.round(n * 100) / 100).toLocaleString('it-IT'));
const byDateDesc = (a, b) => b.date.localeCompare(a.date) || String(b.id).localeCompare(String(a.id));

function toast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.hidden = false;
  clearTimeout(toast._t); toast._t = setTimeout(() => (t.hidden = true), 2600);
}

const byNumber = (a, b) => (a.number ?? 1e9) - (b.number ?? 1e9) || (a.importedAt || 0) - (b.importedAt || 0);
const addDays = (iso, n) => { const d = new Date(iso + 'T12:00:00'); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); };
const mondayOf = (iso) => { const d = new Date(iso + 'T12:00:00'); d.setDate(d.getDate() - ((d.getDay() + 6) % 7)); return d.toISOString().slice(0, 10); };
const activeProgram = () => state.programs.find((p) => p.id === state.program) || null;
// "N°15" per i programmi numerati, altrimenti il nome
function progLabel(nameOrProg) {
  const p = typeof nameOrProg === 'string' ? state.programs.find((x) => x.id === nameOrProg) : nameOrProg;
  const n = p ? p.number : Excel.programNumber(nameOrProg);
  return n != null ? 'N°' + n : (p ? p.name : nameOrProg) || '—';
}

// Le sessioni importate conservano il testo della cella (raw): si rilegge con le regole attuali,
// così un miglioramento della lettura vale anche per lo storico senza ricaricare gli Excel.
function rereadRaw(s) {
  if (!s.imported) return;
  for (const e of s.entries) {
    const it = e.raw && findItem(s.program, s.workoutId, e.exId);
    if (!it) continue;
    const r = Excel.parseLog(e.raw, Excel.parsePrescr(e.prescr || '').weight ?? it.refWeight, (it.combo || Combo.guess(it)) === 'rest');
    if (r?.sets.length) { e.sets = r.sets; e.note = r.note; }
  }
}

async function loadAll() {
  let programs = await DB.all('programs');
  if (!programs.length) programs = await migrateV1();
  const [ex, se] = await Promise.all([DB.all('exercises'), DB.all('sessions')]);
  state.exercises = new Map(ex.map((e) => [e.id, e]));
  state.sessions = se.map(Combo.normalize).sort(byDateDesc);
  state.programs = programs.sort(byNumber);
  state.sessions.forEach(rereadRaw);
  let active = (await DB.getMeta('program')) || '';
  if (!programs.some((p) => p.id === active)) active = programs.length ? programs[programs.length - 1].id : '';
  state.program = active;
  const p = activeProgram();
  state.workouts = p ? [...p.workouts].sort((a, b) => a.order - b.order) : [];
  state.coach = p?.coach ? { ...p.coach, program: p.id } : null;
  state.draft = (await DB.getMeta('draft')) || null;
  state.plates = (await DB.getMeta('plates')) || Plates.DEFAULT;
  document.getElementById('programName').textContent = p ? p.name : '';
}

// Dalla prima versione (un solo programma: schede in "workouts", file del coach in meta)
async function migrateV1() {
  const wo = await DB.all('workouts');
  if (!wo.length) return [];
  const name = (await DB.getMeta('program')) || 'Programma';
  const coach = await DB.getMeta('coachFile');
  const first = (await DB.all('sessions')).filter((s) => s.imported && s.program === name).map((s) => s.date).sort()[0];
  const p = {
    id: name, name, number: Excel.programNumber(name), workouts: wo.map((w) => ({ ...w, program: name })),
    coach: coach ? { name: coach.name, data: coach.data, layout: coach.layout } : null,
    week1: first ? mondayOf(first) : '', weeks: Math.max(4, ...wo.flatMap((w) => w.items.map((i) => i.weeks.length))),
    importedAt: coach?.importedAt || Date.now(),
  };
  await DB.run(['programs', 'workouts', 'meta'], (t) => {
    t.objectStore('programs').put(p);
    t.objectStore('workouts').clear();
    t.objectStore('meta').delete('coachFile');
  });
  return [p];
}

async function useProgram(id) {
  await DB.setMeta('program', id);
  await loadAll();
  toast('In uso: ' + (activeProgram()?.name || id));
  render();
}

// ---------- calcoli ----------
// Ultima volta di un esercizio: own = stesso giorno dello stesso programma,
// other = un altro giorno o programma, solo se più recente (o se own non c'è)
function lastEntries(exId, w, excludeId) {
  let own = null, other = null;
  for (const s of state.sessions) {
    if (s.id === excludeId) continue;
    const e = s.entries.find((x) => x.exId === exId);
    if (!e || !e.sets.length) continue;
    if (s.program === w.program && (s.workoutId === w.id || s.workoutName === w.name)) { own = { session: s, entry: e }; break; }
    other ||= { session: s, entry: e };
  }
  return { own, other };
}
function lastHTML(exId, w, excludeId) {
  const { own, other } = lastEntries(exId, w, excludeId);
  const sets = (l) => `<b>${esc(shortSets(l.entry.sets, entryType(l.session, l.entry)))}</b>`;
  const where = (l) => `${l.session.program !== w.program ? progLabel(l.session.program) + ' ' : ''}${l.session.workoutName} (${shortDate(l.session.date)})`;
  if (!own && !other) return '<div class="last">Prima volta per questo esercizio</div>';
  const est = [own, other].some((l) => l?.entry.sets.some((s) => s.est));
  return `<div class="last">${own ? `Ultima volta (${shortDate(own.session.date)}): ${sets(own)}` : `Mai fatto in ${esc(w.name)}.`}
    ${other ? `${own ? '<br>' : ' '}${esc(where(other))}: ${sets(other)}` : ''}${est ? '<br><span class="small">~ peso stimato, non scritto da te</span>' : ''}</div>`;
}
const setText = (s) => `${s.reps}${s.weight != null ? '×' + (s.est ? '~' : '') + fmtKg(s.weight) : ''}`;
// superserie: "A 15×15 · 14×15 — B 12×20 · 10×20"; stripping: "15×10 → 12×7 · 13×10 → 10×7"
// rest pause: "10+4+3×80"
function setsText(sets, type) {
  if (type === 'rest') return sets.map((s) => setText({ reps: [s.reps, ...(s.b ? Combo.reps(s.b) : [])].join('+'), weight: s.weight, est: s.est })).join(' · ');
  if (type === 'super' && Combo.has(sets)) {
    return `A ${sets.map(setText).join(' · ')} — B ${sets.map((s) => (s.b ? setText({ ...s.b, reps: Combo.reps(s.b).join('-') }) : '–')).join(' · ')}`;
  }
  return sets.map((s) => setText(s) + (s.b ? ' → ' + setText(s.b) + (s.b.more || []).map((r) => ' → ' + r).join('') : '')).join(' · ');
}

// serie tutte uguali: "5×5 a 82,5 kg" invece di ripeterle
function shortSets(sets, type) {
  const [a] = sets;
  if (sets.length < 2 || sets.some((s) => s.b || s.reps !== a.reps || s.weight !== a.weight || !s.est !== !a.est)) return setsText(sets, type);
  return `${sets.length}×${a.reps}${a.weight != null ? ` a ${a.est ? '~' : ''}${fmtKg(a.weight)} kg` : ''}`;
}

// ---------- superserie e stripping ----------
function findItem(program, workoutId, exId) {
  const ws = state.programs.find((p) => p.id === program)?.workouts || [];
  return ws.find((w) => w.id === workoutId)?.items.find((i) => i.exId === exId)
    || ws.flatMap((w) => w.items).find((i) => i.exId === exId) || null;
}
// Tipo di un esercizio della scheda: scelta fatta a mano, poi testi del coach, poi numeri tra parentesi
function itemType(it, program) {
  const known = it.combo || Combo.guess(it);
  if (known) return known;
  const pairs = it.weeks.some((t) => Excel.parsePrescr(t).paren)
    || state.sessions.some((s) => s.program === program && s.entries.some((e) => e.exId === it.exId && Combo.has(e.sets)));
  if (!pairs) return 'none';
  const ex = state.exercises.get(it.exId)?.combo;
  return Combo.isDouble(ex) ? ex : 'pair';
}
// Tipo di un esercizio già registrato: conta solo se ha serie doppie
function entryType(s, e) {
  if (!Combo.has(e.sets)) return 'none';
  const it = findItem(s.program, s.workoutId, e.exId);
  const t = [e.combo, it?.combo, Combo.guess(it || e), state.exercises.get(e.exId)?.combo].find(Boolean);
  return Combo.isDouble(t) ? t : 'pair';
}
// Ricorda il tipo scelto: nella scheda del programma e nell'esercizio
async function rememberType(program, workoutId, exId, type) {
  const it = findItem(program, workoutId, exId);
  const p = it && state.programs.find((x) => x.id === program);
  if (it) { it.combo = type; await DB.put('programs', p); }
  const ex = state.exercises.get(exId);
  if (ex && type !== 'none') { ex.combo = type; await DB.put('exercises', ex); }
}
const typeSegHTML = (ei, type) => `<div class="seg types">${Object.entries(Combo.LABELS).map(([k, l]) =>
  `<button data-act="type" data-e="${ei}" data-type="${k}" aria-pressed="${k === type}" class="${k === type ? 'on' : ''}">${l}</button>`).join('')}</div>`;
const legendHTML = (e, type) => {
  if (type === 'super') { const n = Combo.names(e); return `<div class="small legend"><b class="tag a">A</b> ${esc(n[0])}<br><b class="tag b">B</b> ${esc(n[1])}</div>`; }
  if (type === 'rest') return '<div class="small legend muted">Rest pause: stesso peso. Dopo la serie, 10–20 secondi di pausa e altre ripetizioni, da scrivere nelle caselle sotto</div>';
  return type === 'strip' ? '<div class="small legend muted">Stripping: <b class="tag a">1°</b> peso pieno, <b class="tag b">2°</b> peso scalato, senza pausa</div>' : '';
};
// confirmed: solo i pesi scritti davvero, senza quelli stimati (per i record)
const entryMax = (e, confirmed = false) => Math.max(...e.sets.filter((s) => s.reps > 0 && s.weight != null && !(confirmed && s.est)).map((s) => s.weight), -Infinity);
const setVolume = (s) => (s.weight || 0) * (s.reps || 0);
const volumeB = (s, type) => (type === 'rest' ? (s.weight || 0) * Combo.reps(s.b).reduce((a, b) => a + b, 0) : setVolume(s.b));
const entryVolume = (e, type) => e.sets.reduce((v, s) => v + setVolume(s) + (s.b ? volumeB(s, type) : 0), 0);
const nWeeks = (w) => Math.max(1, ...w.items.map((i) => i.weeks.length));

function suggestWeek(w) {
  const done = state.sessions.filter((s) => s.workoutName === w.name && (!state.program || s.program === state.program));
  if (!done.length) return 1;
  const next = (done[0].week || 0) + 1;
  return next > nWeeks(w) ? 1 : next;
}

// Prossimo allenamento: il giorno rimasto più indietro (a parità, il primo della scheda); null se è tutto fatto
function nextUp() {
  let best = null;
  for (const w of state.workouts) {
    const week = Math.max(0, ...weeksDone(w).keys()) + 1;
    if (week <= nWeeks(w) && (!best || week < best.week)) best = { w, week };
  }
  return best;
}

// settimane già fatte di una scheda nel programma in uso: settimana -> sessione più recente
function weeksDone(w) {
  const m = new Map();
  for (const s of state.sessions) {
    if (state.program && s.program !== state.program) continue;
    if (s.workoutId !== w.id && s.workoutName !== w.name) continue;
    if (s.week && !m.has(s.week)) m.set(s.week, s);
  }
  return m;
}
const shortDate = (iso) => iso.slice(8, 10) + '/' + iso.slice(5, 7);

// ---------- navigazione ----------
const TITLES = { train: 'Allenamento', progress: 'Progressi', history: 'Storico', data: 'Dati' };
const tabIcon = (tab) => document.querySelector(`.tabbar [data-tab=${tab}] .ico`).innerHTML;
function go(tab) {
  state.tab = tab;
  state.drawCharts = true; // i grafici si disegnano una volta, non a ogni ridisegno
  document.querySelectorAll('.tabbar button').forEach((b) => { b.classList.toggle('active', b.dataset.tab === tab); if (b.dataset.tab === tab) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); });
  render();
  window.scrollTo(0, 0);
}
document.querySelector('.tabbar').addEventListener('click', (e) => {
  const b = e.target.closest('button[data-tab]');
  if (b) go(b.dataset.tab);
});

// schermate vuote: porta al passo successivo, importare la scheda o allenarsi
const emptyBtn = () => `<button class="btn primary" data-goto="${state.workouts.length ? 'train' : 'data'}">${state.workouts.length ? 'Vai all\'allenamento' : 'Importa il programma Excel'}</button>`;
const bindEmpty = () => { const b = $view.querySelector('[data-goto]'); b.onclick = () => go(b.dataset.goto); };

function render() {
  $view.onclick = null; $view.oninput = null;
  document.getElementById('title').textContent = state.tab === 'train' && state.draft ? state.draft.workoutName : TITLES[state.tab];
  topClock();
  progPicker();
  ({ train: renderTrain, progress: renderProgress, history: renderHistory, data: renderData })[state.tab]();
}

// nome del programma in alto: nella schermata iniziale si tocca per cambiarlo
function progPicker() {
  const box = document.getElementById('progPick'), sel = box.querySelector('select');
  const on = state.tab === 'train' && !state.preStart && state.programs.length > 1;
  box.classList.toggle('on', on); sel.disabled = !on;
  sel.innerHTML = [...state.programs].reverse().map((p) =>
    `<option value="${esc(p.id)}" ${p.id === state.program ? 'selected' : ''}>${esc(p.name)}</option>`).join('');
  sel.onchange = () => useProgram(sel.value);
}

// ---------- ALLENA ----------
const sentence = (n) => n.charAt(0) + n.slice(1).toLowerCase();
function renderTrain() {
  if (state.draft) return renderSession();
  if (!state.workouts.length) {
    $view.innerHTML = `<div class="empty"><div class="big">${tabIcon('train')}</div><p>Nessuna scheda caricata.</p>
      <button class="btn primary" data-act="to-data">Importa il programma Excel</button></div>`;
    $view.querySelector('[data-act]').onclick = () => go('data');
    return;
  }
  if (state.preStart) return renderPreStart();
  const next = nextUp();
  const LIM = 7;
  const nItems = (w) => `${w.items.length} ${w.items.length === 1 ? 'esercizio' : 'esercizi'}`;
  const load = next && nextLoad(next);
  const hero = next ? `<section class="hero">
      <div class="k">Il prossimo, settimana ${next.week}</div><div class="t">${esc(next.w.name)}</div>
      ${load ? `<div class="hero-load"><div class="kg">${fmtKg(load.kg)}<small>kg</small></div><div class="k">${esc(sentence(load.name))}${load.r.rounded ? `, con i dischi della palestra ${fmtKg(load.r.loaded)} kg` : ''}</div>${barHTML(load.r.list)}</div>` : ''}
      <ul>${next.w.items.slice(0, LIM).map((it) => `<li><span>${esc(sentence(it.name))}</span> <b>${esc(it.weeks[next.week - 1] || '')}</b></li>`).join('')}
        ${next.w.items.length > LIM ? `<li><span>e altri ${next.w.items.length - LIM}</span></li>` : ''}</ul>
      <button class="go" data-act="go-next">Inizia l'allenamento</button></section>`
    : `<section class="card win"><h3>Programma completato</h3><p class="small" style="margin:6px 0 0">Hai fatto tutte le settimane. Puoi rifare un giorno dall'elenco, oppure importare il nuovo programma da Dati.</p></section>`;
  $view.innerHTML = `${hero}<h2 class="lst-h">Tutti i giorni</h2><div class="lst">${state.workouts.map((w) => {
    const last = state.sessions.find((s) => s.workoutName === w.name);
    const done = weeksDone(w), n = nWeeks(w);
    const dots = Array.from({ length: n }, (_, k) => `<i class="${done.has(k + 1) ? 'ok' : ''}"></i>`).join('');
    return `<button class="big-choice" data-w="${esc(w.id)}">
      <span class="grow"><span class="name">${esc(w.name)}</span>
        <span class="muted small">${nItems(w)}${last ? ' · ultima ' + shortDate(last.date) : ''}</span></span>
      <span class="wk-dots" role="img" aria-label="${[...done.keys()].filter((k) => k <= n).length} settimane fatte su ${n}">${dots}</span></button>`;
  }).join('')}</div>`;
  const goBtn = $view.querySelector('[data-act=go-next]');
  if (goBtn) goBtn.onclick = () => startSession(next.w, next.week, todayISO());
  $view.querySelectorAll('[data-w]').forEach((b) => (b.onclick = () => {
    const w = state.workouts.find((x) => x.id === b.dataset.w);
    state.preStart = { workoutId: w.id, week: suggestWeek(w), date: todayISO() };
    render();
  }));
}

function renderPreStart() {
  const p = state.preStart;
  const w = state.workouts.find((x) => x.id === p.workoutId);
  const weeks = nWeeks(w);
  const done = weeksDone(w);
  $view.innerHTML = `
    <button class="btn sm" data-act="back">‹ Schede</button>
    <h2>${esc(w.name)}</h2>
    ${w.note ? `<p class="muted small">${esc(w.note)}</p>` : ''}
    <label class="lbl">Settimana del programma</label>
    <div class="seg wk">${Array.from({ length: weeks }, (_, k) => {
      const s = done.get(k + 1);
      return `<button data-week="${k + 1}" aria-pressed="${p.week === k + 1}" class="${p.week === k + 1 ? 'on' : ''} ${s ? 'done' : ''}">${k + 1}
        <small>${s ? '✓ ' + shortDate(s.date) : 'da fare'}</small></button>`;
    }).join('')}</div>
    ${done.has(p.week) ? `<p class="muted small">Settimana ${p.week} già fatta il ${fmtDate(done.get(p.week).date)}: puoi rifarla, verrà salvata come nuova sessione.</p>` : ''}
    <div style="height:12px"></div>
    <label class="lbl" for="preDate">Data</label>
    <input type="date" id="preDate" class="field" value="${p.date}" data-act="date">
    <div style="height:14px"></div>
    <div class="card">${w.items.map((it) => {
      return `<div style="padding:6px 0"><b>${esc(it.name)}</b>
        ${it.weeks[p.week - 1] ? `<div class="goal">${esc(it.weeks[p.week - 1])}</div>` : ''}
        ${lastHTML(it.exId, { ...w, program: state.program })}</div>`;
    }).join('')}</div>
    <div style="height:14px"></div>
    <button class="btn primary block" data-act="start">Inizia allenamento</button>`;
  $view.querySelector('[data-act=back]').onclick = () => { state.preStart = null; render(); };
  $view.querySelector('[data-act=date]').onchange = (e) => (p.date = e.target.value || todayISO());
  $view.querySelectorAll('[data-week]').forEach((b) => (b.onclick = () => { p.week = +b.dataset.week; render(); }));
  $view.querySelector('[data-act=start]').onclick = () => startSession(w, p.week, p.date);
}

// Ripetizioni messe da ✓ se non scrivi niente: quelle dell'ultima volta se rientrano
// nell'obiettivo del coach, altrimenti l'obiettivo (il minimo, se è un intervallo)
function autoReps(ls, target) {
  const [lo, hi = lo] = (target.match(/\d+/g) || []).map(Number);
  if (lo == null) return ls ? String(ls.reps) : '';
  return String(ls && ls.reps >= lo && ls.reps <= hi ? ls.reps : lo);
}

// seconda parte di una serie nella bozza; con ✓ si compila solo se c'è un valore dell'ultima volta o del coach
function draftB(ls, target = '') {
  const auto = ls ? (ls.b ? String(ls.b.reps) : '') : (target.match(/^\d+/) || [''])[0];
  // riprese del rest pause: quelle dell'ultima volta o "4-3" / "4+3" del coach
  const autos = ls ? (ls.b ? Combo.reps(ls.b).map(String) : []) : target.match(/\d+/g) || [];
  return { weight: ls?.b?.weight != null ? String(ls.b.weight).replace('.', ',') : '', reps: '', ph: target || auto, auto, more: [], autos };
}

// Peso proposto per una serie: quello scritto dal coach per la settimana vince sull'ultima volta
const planWeight = (it, pr, ls) => pr.weight ?? ls?.weight ?? it.refWeight;

// Primo esercizio con bilanciere del prossimo allenamento, già caricato (se si sa quanto pesa il bilanciere)
function nextLoad({ w, week }) {
  for (const it of w.items) {
    const bar = state.exercises.get(it.exId)?.barWeight;
    if (bar == null || !isBarbell(it.exId, it.name)) continue;
    const l = lastEntries(it.exId, { ...w, program: state.program });
    const kg = planWeight(it, Excel.parsePrescr(it.weeks[week - 1] || ''), (l.own || l.other)?.entry.sets[0]);
    const r = kg != null && Plates.perSide(kg, bar, state.plates);
    if (r) return { name: it.name, kg, r };
  }
  return null;
}

async function startSession(w, week, date) {
  const entries = w.items.map((it) => {
    const prescr = it.weeks[week - 1] || it.weeks[it.weeks.length - 1] || '';
    const pr = Excel.parsePrescr(prescr);
    const l = lastEntries(it.exId, { ...w, program: state.program });
    const last = l.own || l.other;
    const lastSets = last ? last.entry.sets : [];
    const n = pr.sets || lastSets.length || 3;
    // obiettivo del coach: "8-12" resta un intervallo, "10" un numero
    const target = (pr.reps.match(/^\d+(?:-\d+)?/) || [''])[0];
    const targetB = pr.repsB;
    const combo = itemType(it, state.program);
    const sets = Array.from({ length: n }, (_, i) => {
      const ls = lastSets[i] || lastSets[lastSets.length - 1];
      const wt = planWeight(it, pr, ls);
      // ph = segnaposto mostrato; auto = numero usato se si preme ✓ senza scrivere
      const auto = autoReps(ls, target);
      return { weight: wt != null ? String(wt).replace('.', ',') : '', reps: '', ph: target || auto, auto, done: false,
        ...(Combo.isDouble(combo) ? { b: draftB(ls, targetB) } : {}) };
    });
    return { exId: it.exId, name: it.name, combo, prescr, technique: it.technique, notes: it.notes, refText: it.refText, sets, note: '' };
  });
  state.draft = { id: 's_' + Date.now(), program: state.program, workoutId: w.id, workoutName: w.name, week, date, startedAt: Date.now(), rest: { acc: 0, since: null }, entries };
  state.preStart = null;
  await DB.setMeta('draft', state.draft);
  render(); window.scrollTo(0, 0);
}

// ---------- cronometri: allenamento (automatico) e recupero (manuale) ----------
// Basati sugli orari (non su un contatore): restano giusti anche con lo schermo bloccato o l'app chiusa.
// Allenamento: da startedAt (Inizia allenamento) fino a Termina e salva.
// Recupero: rest.acc = millisecondi già accumulati, rest.since = quando è ripartito (null = fermo).
const timerMs = (t) => (t ? t.acc + (t.since ? Date.now() - t.since : 0) : 0);
function fmtClock(ms) {
  const sec = Math.floor(ms / 1000), h = Math.floor(sec / 3600), m = Math.floor(sec / 60) % 60, s = sec % 60;
  const p2 = (n) => String(n).padStart(2, '0');
  return (h ? h + ':' + p2(m) : p2(m)) + ':' + p2(s);
}
function fmtDur(sec) {
  const m = Math.round(sec / 60);
  return m >= 60 ? `${Math.floor(m / 60)} h ${String(m % 60).padStart(2, '0')} min` : `${m} min`;
}
const sessionSec = (s) => s.durationSec ?? (s.durationMin != null ? s.durationMin * 60 : null);

const svgIcon = (d) => `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="${d}"/></svg>`;
function timersHTML(d) {
  const t = d.rest, running = !!t.since, ms = timerMs(t);
  return `<div class="tbox grow"><div class="tl">Recupero</div><div class="tv rest${running ? ' on' : ''}" data-clock="rest">${fmtClock(ms)}</div></div>
    <button class="btn sm ${running ? '' : 'primary'}" data-act="t-toggle" aria-label="${running ? 'Pausa' : 'Avvia'} recupero">${running ? svgIcon('M9 6v12M15 6v12') : svgIcon('M8 5.5v13l10-6.5z')}</button>
    <button class="btn sm" data-act="t-reset" aria-label="Azzera recupero" ${ms || running ? '' : 'disabled'}>${svgIcon('M4.5 12a7.5 7.5 0 1 0 2.5-5.6M4.5 4v4.5H9')}</button>`;
}
function refreshTimers(d) {
  const box = $view.querySelector('[data-timer-box]');
  if (!box) return;
  box.innerHTML = timersHTML(d);
  box.parentElement.classList.toggle('running', !!d.rest.since);
}
// timer complessivo nella barra in alto, visibile finché c'è un allenamento in corso
function topClock() {
  const d = state.draft, el = document.getElementById('topClock');
  el.hidden = !d;
  document.getElementById('progPick').hidden = !!d;
  if (d) el.querySelector('.tv').textContent = fmtClock(Date.now() - d.startedAt);
}
setInterval(() => {
  topClock();
  const d = state.draft;
  if (!d) return;
  const rest = document.querySelector('[data-clock=rest]');
  if (rest && d.rest) rest.textContent = fmtClock(timerMs(d.rest));
}, 500);

// ---------- dischi per il bilanciere ----------
const isBarbell = (exId, name) => state.exercises.get(exId)?.barbell ?? Plates.guess(name);

async function setBarbell(e, on) {
  const ex = { ...(state.exercises.get(e.exId) || { id: e.exId, name: e.name }), barbell: on };
  state.exercises.set(e.exId, ex);
  await DB.put('exercises', ex);
  refreshLoad(e);
}

// bilanciere carico per la serie da fare (o l'ultima, se sono tutte fatte); toccandolo si aprono i dettagli
function loadHTML(e, ei) {
  if (!isBarbell(e.exId, e.name)) return '';
  const bar = state.exercises.get(e.exId)?.barWeight;
  const kg = toNum((e.sets.find((s) => !s.done) || e.sets[e.sets.length - 1]).weight);
  const r = bar != null && kg != null && Plates.perSide(kg, bar, state.plates);
  const btn = (cls, html) => `<button class="${cls}" data-act="plates" data-e="${ei}" aria-label="Dischi da caricare${r ? `: ${fmtKg(r.loaded)} kg, per lato ${r.list.map(fmtKg).join(' + ') || 'nessun disco'}` : ''}">${html}</button>`;
  if (!r) return btn('btn sm', bar == null ? 'Dischi: scegli il bilanciere' : 'Dischi');
  return btn('load', `${barHTML(r.list)}<span class="load-t"><b>${r.list.map(fmtKg).join(' + ') || 'Solo bilanciere'}</b>${r.list.length ? ' per lato' : ''}${r.rounded ? `, fa ${fmtKg(r.loaded)} kg` : ''}</span>`);
}
function refreshLoad(e) {
  const ei = state.draft?.entries.indexOf(e) ?? -1;
  const box = $view.querySelector(`[data-load="${ei}"]`);
  if (!box) return;
  const html = loadHTML(e, ei);
  if (box.dataset.h !== html) { box.dataset.h = html; box.innerHTML = html; }
}

function barHTML(list) {
  return `<div class="bar"><span class="bar-end"></span>${list.map((p, i) =>
    `<span class="plate p${String(p).replace('.', '_')}" style="--i:${i};--h:${Math.round(Math.min(70, 26 + p * 2))}">${fmtKg(p)}</span>`).join('')}<span class="bar-sleeve"></span></div>`;
}
function platesHTML(total, bar) {
  if (total == null) return '<p class="muted small">Scrivi un peso.</p>';
  const r = Plates.perSide(total, bar, state.plates);
  if (!r) return `<p class="muted small">${fmtKg(total)} kg è meno del bilanciere (${fmtKg(bar)} kg).</p>`;
  const txt = r.list.length ? `Per lato: <b>${r.list.map(fmtKg).join(' + ')}</b>` : '<b>Solo bilanciere</b>';
  return `${r.rounded ? `<p class="warn small">${r.capped ? `Con i dischi della palestra si arriva al massimo a <b>${fmtKg(r.loaded)} kg</b>` : `${fmtKg(total)} kg non si fa esatto: arrotondato a <b>${fmtKg(r.loaded)} kg</b>`}.</p>` : ''}
    ${r.list.length ? barHTML(r.list) : ''}<p>${txt}</p>`;
}

const BAR_CHOICES = [20, 15, 10];
async function saveBarWeight(e, kg) {
  const ex = { ...(state.exercises.get(e.exId) || { id: e.exId, name: e.name }), barWeight: kg };
  state.exercises.set(e.exId, ex);
  await DB.put('exercises', ex);
  refreshLoad(e);
}

function openPlates(e, askBar = false) {
  const sheet = document.getElementById('sheet');
  const bar = state.exercises.get(e.exId)?.barWeight;
  const close = () => { sheet.hidden = true; sheet.innerHTML = ''; };
  const head = (sub) => `<div class="row"><div class="grow"><h3>Dischi da caricare</h3><div class="muted small">${esc(e.name)}${sub}</div></div>
      <button class="btn sm" data-close aria-label="Chiudi">${svgIcon('M6 6l12 12M18 6L6 18')}</button></div>`;
  sheet.hidden = false;
  sheet.onclick = (ev) => { if (ev.target === sheet || ev.target.closest('[data-close]')) close(); };

  // la prima volta (o con "cambia") chiede quanto pesa il bilanciere di questo esercizio
  if (bar == null || askBar) {
    sheet.innerHTML = `<div class="sheet-card" tabindex="-1" role="dialog" aria-modal="true" aria-label="Peso del bilanciere">${head('')}
      <p>Quanto pesa il bilanciere che usi per questo esercizio?</p>
      <div class="seg">${BAR_CHOICES.map((k) => `<button data-bar="${k}" class="${bar === k ? 'on' : ''}">${k} kg</button>`).join('')}</div>
      <label class="lbl">Altro peso (kg)</label>
      <div class="row"><input class="field grow" inputmode="decimal" data-bar-in aria-label="Altro peso del bilanciere in kg" placeholder="es. 12,5" value="${bar != null && !BAR_CHOICES.includes(bar) ? String(bar).replace('.', ',') : ''}">
      <button class="btn primary" data-bar-ok>Salva</button></div>
      <p class="muted small">Lo ricordo per questo esercizio; puoi cambiarlo quando vuoi.</p></div>`;
    const pick = async (kg) => { if (!(kg >= 0)) return toast('Scrivi il peso del bilanciere'); await saveBarWeight(e, kg); openPlates(e); };
    sheet.querySelectorAll('[data-bar]').forEach((b) => (b.onclick = () => pick(+b.dataset.bar)));
    sheet.querySelector('[data-bar-ok]').onclick = () => pick(toNum(sheet.querySelector('[data-bar-in]').value));
    return;
  }

  // serie consecutive con lo stesso peso in un solo gruppo
  const groups = [];
  e.sets.forEach((st, i) => {
    const w = toNum(st.weight);
    if (w == null) return;
    const g = groups[groups.length - 1];
    if (g && g.w === w && g.to === i - 1) g.to = i; else groups.push({ w, from: i, to: i });
  });
  sheet.innerHTML = `<div class="sheet-card" tabindex="-1" role="dialog" aria-modal="true" aria-label="Dischi da caricare">
    ${head(` · bilanciere ${fmtKg(bar)} kg <button class="link" data-bar-change>cambia</button>`)}
    ${groups.map((g) => `<div class="pl-group"><div class="pl-title"><b>${fmtKg(g.w)} kg</b>
      <span class="muted small">serie ${g.from === g.to ? g.from + 1 : `${g.from + 1}–${g.to + 1}`}</span></div>${platesHTML(g.w, bar)}</div>`).join('')
      || '<p class="muted small">Nessun peso scritto nelle serie.</p>'}
    <label class="lbl">Calcola un altro peso (kg)</label>
    <input class="field" inputmode="decimal" data-pl-in aria-label="Calcola un altro peso in kg" placeholder="es. 60">
    <div data-pl-out aria-live="polite"></div>
    <p class="muted small">Dischi in palestra: ${esc(gymText())}. <button class="link" data-gym>modifica</button></p>
  </div>`;
  sheet.querySelector('[data-bar-change]').onclick = () => openPlates(e, true);
  sheet.querySelector('[data-gym]').onclick = () => openGym(() => openPlates(e));
  sheet.querySelector('[data-pl-in]').oninput = (ev) => { sheet.querySelector('[data-pl-out]').innerHTML = platesHTML(toNum(ev.target.value), bar); };
}

// ---------- dischi disponibili in palestra ----------
const gymText = () => state.plates.map((p) => fmtKg(p.kg) + (p.n != null ? ` (${p.n})` : '')).join(' · ') + (state.plates.length ? ' kg' : 'nessuno');
const GYM_QTY = [[0, 'No'], [2, '2'], [4, '4'], [6, '6'], [null, 'Tanti']];

// Elenco dei dischi: ogni tocco viene salvato subito. back = cosa riaprire alla fine
function openGym(back) {
  const sheet = document.getElementById('sheet');
  const shown = new Set([...Plates.SIZES, ...state.plates.map((p) => p.kg)]); // un disco tolto resta in elenco finché non chiudi
  const close = () => { sheet.hidden = true; sheet.innerHTML = ''; back?.(); };
  const save = async (kg, n) => {
    state.plates = [...state.plates.filter((p) => p.kg !== kg), ...(n === 0 ? [] : [{ kg, n }])].sort((a, b) => b.kg - a.kg);
    await DB.setMeta('plates', state.plates);
    state.draft?.entries.forEach(refreshLoad);
  };
  const draw = () => {
    const y = sheet.querySelector('.sheet-card')?.scrollTop || 0;
    sheet.innerHTML = `<div class="sheet-card" tabindex="-1" role="dialog" aria-modal="true" aria-label="Dischi della palestra">
      <div class="row"><div class="grow"><h3>Dischi della palestra</h3></div><button class="btn sm primary" data-close>Fatto</button></div>
      <p class="muted small">Quanti ce ne sono in tutto, contando entrambi i lati del bilanciere.</p>
      <div class="gym">${[...shown].sort((a, b) => b - a).map((kg) => {
        const cur = state.plates.find((p) => p.kg === kg), n = cur ? cur.n : 0;
        return `<div class="gym-row" role="group" aria-label="Dischi da ${fmtKg(kg)} kg"><b>${fmtKg(kg)} <small>kg</small></b><div class="seg">${GYM_QTY.map(([v, l]) =>
          `<button data-kg="${kg}" data-n="${v}" class="${v === n ? 'on' : ''}" aria-pressed="${v === n}">${l}</button>`).join('')}</div></div>`;
      }).join('')}</div>
      <label class="lbl" for="gymNew">Aggiungi un altro disco (kg)</label>
      <div class="row"><input class="field grow" id="gymNew" inputmode="decimal" placeholder="es. 0,5"><button class="btn" data-gym-add>Aggiungi</button></div></div>`;
    sheet.querySelector('.sheet-card').scrollTop = y;
  };
  sheet.hidden = false;
  sheet.onclick = async (ev) => {
    if (ev.target === sheet || ev.target.closest('[data-close]')) return close();
    const b = ev.target.closest('[data-kg]');
    if (b) { await save(+b.dataset.kg, b.dataset.n === 'null' ? null : +b.dataset.n); draw(); return; }
    if (ev.target.closest('[data-gym-add]')) {
      const kg = Math.round((toNum(sheet.querySelector('#gymNew').value) || 0) * 100) / 100;
      if (!(kg >= 0.25 && kg <= 50)) return toast('Scrivi un peso tra 0,25 e 50 kg');
      if (!state.plates.some((p) => p.kg === kg)) await save(kg, null);
      shown.add(kg); draw();
    }
  };
  draw();
}

// riquadri dal basso: all'apertura il focus entra, Esc chiude, alla fine torna dov'era
(() => {
  const sheet = document.getElementById('sheet');
  let from = null;
  new MutationObserver(() => {
    if (!sheet.hidden && !from) {
      sheet.classList.add('in'); setTimeout(() => sheet.classList.remove('in'), 300); // si anima solo all'apertura
      from = document.activeElement; sheet.querySelector('.sheet-card')?.focus({ preventScroll: true }); }
    else if (sheet.hidden && from) {
      // il tasto dei dischi può essere stato ridisegnato nel frattempo
      const back = from.isConnected ? from : $view.querySelector(`[data-act=plates][data-e="${from.dataset.e}"]`);
      back?.focus({ preventScroll: true }); from = null;
    }
  }).observe(sheet, { attributes: true, attributeFilter: ['hidden'] });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !sheet.hidden) sheet.querySelector('[data-close]')?.click(); });
})();

let saveTimer;
function saveDraftSoon() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => DB.setMeta('draft', state.draft), 300);
}

function inputsHTML(s, part, where = '') {
  return `<div class="unit ${part === 'a' && s.est ? 'est' : ''}"><input inputmode="decimal" enterkeyhint="next" data-f="weight" data-p="${part}" aria-label="${where}peso in kg" value="${esc(s.weight)}" placeholder="peso"><span>kg</span></div>
    <div class="unit"><input inputmode="numeric" pattern="[0-9]*" enterkeyhint="done" data-f="reps" data-p="${part}" aria-label="${where}ripetizioni" value="${esc(s.reps)}" placeholder="${esc(s.ph || 'rip')}"><span>rip</span></div>`;
}
const DONE_BTN = '<button class="chk" data-act="done" aria-label="Serie fatta">✓</button>';
// caselle delle riprese nel rest pause: m0 = b.reps, m1, m2… = b.more
function minisHTML(b) {
  const n = Math.max(3, 1 + b.more.length, b.autos?.length || 0);
  return `<div class="minis">${Array.from({ length: n }, (_, k) => `<input inputmode="numeric" pattern="[0-9]*" data-f="reps" data-p="m${k}"
    value="${esc((k ? b.more[k - 1] : b.reps) || '')}" placeholder="${esc(b.autos?.[k] || '–')}" aria-label="Ripresa ${k + 1}">`).join('')}</div>`;
}
function setField(s, t) {
  const m = /^m(\d+)$/.exec(t.dataset.p);
  if (m && +m[1]) { s.b.more[+m[1] - 1] = t.value; for (let i = 0; i < s.b.more.length; i++) s.b.more[i] ??= ''; }
  else (t.dataset.p === 'a' ? s : s.b)[t.dataset.f] = t.value;
  if (t.dataset.p === 'a' && t.dataset.f === 'weight') { delete s.est; t.closest('.unit').classList.remove('est'); }
}
function setRowHTML(ei, si, s, type, btn = DONE_BTN) {
  if (type === 'rest') {
    s.b ||= { weight: '', reps: '' }; s.b.more ||= [];
    return `<div class="set-row dbl ${s.done ? 'done' : ''}" data-e="${ei}" data-s="${si}"><div class="n">${si + 1}</div>
      <div class="parts rp"><span></span>${inputsHTML(s, 'a', `Serie ${si + 1}, `)}${btn === DONE_BTN
        ? `<button class="rp-btn" data-act="rp-pause" aria-label="Fai partire la pausa">${svgIcon('M12 8.5V13l2.5 2M9.5 2.5h5M12 5.5a7.5 7.5 0 1 0 0 15a7.5 7.5 0 0 0 0-15')}</button>` : '<b class="tag b">+</b>'}${minisHTML(s.b)}</div>${btn}</div>`;
  }
  if (Combo.isDouble(type)) {
    const [a, b] = type === 'super' ? ['A', 'B'] : ['1°', '2°'];
    return `<div class="set-row dbl ${s.done ? 'done' : ''}" data-e="${ei}" data-s="${si}"><div class="n">${si + 1}</div>
      <div class="parts"><b class="tag a">${a}</b>${inputsHTML(s, 'a', `Serie ${si + 1} ${a}, `)}<b class="tag b">${b}</b>${inputsHTML(s.b ||= { weight: '', reps: '' }, 'b', `Serie ${si + 1} ${b}, `)}</div>${btn}</div>`;
  }
  return `<div class="set-row ${s.done ? 'done' : ''}" data-e="${ei}" data-s="${si}">
    <div class="n">${si + 1}</div>
    ${inputsHTML(s, 'a', `Serie ${si + 1}, `)}
    ${btn}
  </div>`;
}

// Evidenzia la serie da fare: la prima non fatta dell'esercizio in corso (d.cur, l'ultimo toccato)
// o, se è finito, del successivo con serie ancora da fare
function markNow(d) {
  const left = d.entries.map((e) => e.sets.some((s) => !s.done));
  const cur = d.entries.length ? (d.cur ?? 0) % d.entries.length : 0;
  let now = left.indexOf(true, cur);
  if (now < 0) now = left.indexOf(true);
  $view.querySelectorAll('.set-row.now').forEach((r) => r.classList.remove('now', 'in'));
  if (now >= 0) $view.querySelector(`.set-row[data-e="${now}"][data-s="${d.entries[now].sets.findIndex((s) => !s.done)}"]`)?.classList.add('now');
  $view.querySelectorAll('.prow i').forEach((x, i) => { x.className = !left[i] ? 'ok' : i === now ? 'on' : ''; });
  $view.querySelector('[data-pos]').textContent = now >= 0 ? `Esercizio ${now + 1} di ${d.entries.length}` : 'Tutte le serie fatte';
}

function renderSession() {
  const d = state.draft;
  d.rest ||= { acc: 0, since: null }; // bozze iniziate prima del cronometro di recupero
  const ex = state.exercises;
  $view.innerHTML = `
    <div class="row muted small sess-top"><span class="grow">Settimana ${d.week} · ${fmtDate(d.date)}</span><span data-pos></span></div>
    <div class="prow" aria-hidden="true">${d.entries.map(() => '<i></i>').join('')}</div>
    ${d.entries.map((e, ei) => {
      const info = ex.get(e.exId) || {};
      return `<div class="card" data-card="${ei}">
        <div class="ex-head"><div class="ex-name">${esc(e.name)}${e.prescr ? `<div class="goal">${esc(e.prescr)}</div>` : ''}</div></div>
        <div data-load="${ei}"></div>
        ${info.target ? `<div class="muted small">${esc(info.target)}</div>` : ''}
        ${lastHTML(e.exId, { program: d.program, id: d.workoutId, name: d.workoutName }, d.id)}
        ${e.technique || e.notes ? `<div class="small">${e.technique ? `<span class="pill">${esc(e.technique)}</span> ` : ''}${e.notes ? `<span class="muted">${esc(e.notes)}</span>` : ''}</div>` : ''}
        ${legendHTML(e, e.combo)}
        ${e.combo === 'pair' ? `<div class="ask"><p class="small">Le serie di questo esercizio sono doppie, come 15(12). È una superserie, uno stripping o un rest pause?</p>${typeSegHTML(ei, '')}</div>` : ''}
        <div class="sets">${Combo.isDouble(e.combo) ? '' : '<div class="set-hdr"><span>#</span><span>Peso</span><span>Ripetizioni</span><span></span></div>'}
          ${e.sets.map((s, si) => setRowHTML(ei, si, s, e.combo)).join('')}</div>
        <div class="row" style="margin-top:10px">
          <button class="btn sm" data-act="add" data-e="${ei}">+ Serie</button>
          <button class="btn sm" data-act="rm" data-e="${ei}" ${e.sets.length <= 1 ? 'disabled' : ''}>− Serie</button>
        </div>
        <details><summary>Note ed esecuzione</summary>
          <textarea class="field" data-act="note" data-e="${ei}" aria-label="Note su questo esercizio" placeholder="Note su questo esercizio">${esc(e.note)}</textarea>
          ${e.combo === 'pair' ? '' : `<label class="lbl" style="margin-top:10px">Tipo di esercizio</label>${typeSegHTML(ei, e.combo || 'none')}`}
          <label class="check"><input type="checkbox" data-act="barbell" data-e="${ei}" ${isBarbell(e.exId, e.name) ? 'checked' : ''}> Esercizio con bilanciere (mostra i dischi)</label>
          ${info.execution ? `<p class="info">${esc(info.execution)}</p>` : ''}
          ${e.refText ? `<p class="muted small">Riferimento coach: ${esc(e.refText)}</p>` : ''}
        </details>
      </div>`;
    }).join('')}
    <div class="sticky-actions col${d.rest.since ? ' running' : ''}">
      <div class="row timer" data-timer-box>${timersHTML(d)}</div>
    </div>
    <div class="row end-actions"><button class="btn danger" data-act="cancel">Annulla</button>
      <button class="btn primary grow" data-act="finish">Termina e salva</button></div>`;
  markNow(d);
  d.entries.forEach(refreshLoad);

  $view.oninput = (ev) => {
    const t = ev.target;
    if (t.dataset.f) {
      const row = t.closest('.set-row');
      const s = d.entries[+row.dataset.e].sets[+row.dataset.s];
      setField(s, t);
      if (d.cur !== +row.dataset.e) { d.cur = +row.dataset.e; markNow(d); }
      if (t.dataset.f === 'weight') refreshLoad(d.entries[+row.dataset.e]);
      saveDraftSoon();
    } else if (t.dataset.act === 'note') {
      d.entries[+t.dataset.e].note = t.value; saveDraftSoon();
    } else if (t.dataset.act === 'barbell') {
      setBarbell(d.entries[+t.dataset.e], t.checked);
    }
  };
  $view.onclick = async (ev) => {
    const b = ev.target.closest('button[data-act]');
    if (!b) return;
    const act = b.dataset.act;
    if (act === 'plates') { openPlates(d.entries[+b.dataset.e]); return; }
    if (act === 'done') {
      const row = b.closest('.set-row');
      const s = d.entries[+row.dataset.e].sets[+row.dataset.s];
      s.done = !s.done;
      const auto = s.auto ?? (/^\d+$/.test(s.ph || '') ? s.ph : ''); // bozze vecchie: ph era un numero
      if (s.done && !s.reps && auto) { s.reps = auto; row.querySelector('[data-f=reps]').value = s.reps; }
      if (s.done && s.b && d.entries[+row.dataset.e].combo === 'rest') {
        // riprese non scritte: quelle dell'ultima volta (se ne hai scritta anche una sola, vale quello che hai scritto)
        if (!s.b.reps && !s.b.more.some(Boolean) && s.b.autos?.length) {
          [s.b.reps, ...s.b.more] = s.b.autos;
          s.b.autos.forEach((v, k) => { row.querySelector(`[data-p=m${k}]`).value = v; });
        }
      } else if (s.done && s.b && Combo.isDouble(d.entries[+row.dataset.e].combo)) {
        if (!s.b.reps && s.b.auto) { s.b.reps = s.b.auto; row.querySelector('[data-f=reps][data-p=b]').value = s.b.reps; }
        // secondo peso scritto la prima volta: vale anche per le serie dopo, se vuote
        if (s.b.weight) d.entries[+row.dataset.e].sets.forEach((x, i) => {
          if (i <= +row.dataset.s || x.done || !x.b || x.b.weight) return;
          x.b.weight = s.b.weight;
          $view.querySelector(`.set-row[data-e="${row.dataset.e}"][data-s="${i}"] [data-f=weight][data-p=b]`).value = x.b.weight;
        });
      }
      row.classList.toggle('done', s.done); b.setAttribute('aria-pressed', s.done);
      b.classList.toggle('pop', s.done);
      d.cur = +row.dataset.e; markNow(d);
      $view.querySelector('.set-row.now')?.classList.toggle('in', s.done); // la striscia passa alla serie dopo
      refreshLoad(d.entries[d.cur]);
      // serie fatta: il recupero riparte da zero
      if (s.done) { d.rest = { acc: 0, since: Date.now() }; refreshTimers(d); }
      saveDraftSoon();
    } else if (act === 'rp-pause') { // pausa breve dentro la serie: il recupero riparte da zero
      d.rest = { acc: 0, since: Date.now() }; refreshTimers(d); saveDraftSoon();
    } else if (act === 'type') {
      const e = d.entries[+b.dataset.e];
      e.combo = b.dataset.type;
      saveDraftSoon();
      const y = window.scrollY; renderSession(); window.scrollTo(0, y);
      await rememberType(d.program, d.workoutId, e.exId, e.combo);
    } else if (act === 'add' || act === 'rm') {
      const e = d.entries[+b.dataset.e];
      if (act === 'add') { const l = e.sets[e.sets.length - 1] || {}; e.sets.push({ weight: l.weight || '', reps: '', ph: l.ph || '', auto: l.auto, done: false, ...(l.b ? { b: { ...l.b, reps: '', more: [] } } : {}) }); }
      else if (e.sets.length > 1) e.sets.pop();
      saveDraftSoon();
      const y = window.scrollY; renderSession(); window.scrollTo(0, y);
    } else if (act === 't-toggle' || act === 't-reset') {
      const t = d.rest;
      if (act === 't-toggle') {
        if (t.since) { t.acc += Date.now() - t.since; t.since = null; } else t.since = Date.now();
      } else { t.acc = 0; t.since = null; }
      DB.setMeta('draft', d);
      refreshTimers(d);
    } else if (act === 'cancel') {
      if (confirm('Annullare questo allenamento? I dati inseriti andranno persi.')) {
        state.draft = null; await DB.delMeta('draft'); render();
      }
    } else if (act === 'finish') finishSession();
  };
}

// Durata dell'allenamento: da "Inizia allenamento" a "Termina e salva".
function sessionDuration(d) {
  const ms = Date.now() - d.startedAt;
  return { durationSec: Math.round(ms / 1000), durationMin: Math.round(ms / 60000) };
}

// Dai campi di testo (allenamento o modifica) alle serie da salvare
function savedSets(e) {
  const dbl = Combo.isDouble(e.combo);
  const sets = e.sets.map((s) => {
    const r = { reps: toNum(s.reps) ?? (s.done ? toNum(s.auto ?? s.ph) : null) ?? 0, weight: toNum(s.weight) };
    const [rb, ...more] = dbl && s.b ? Combo.reps(s.b).map(toNum).filter((x) => x > 0) : [];
    if (rb) r.b = { reps: rb, weight: e.combo === 'rest' ? null : toNum(s.b.weight), ...(more.length ? { more } : {}) };
    if (s.note) r.note = s.note;
    if (s.est) r.est = true;
    return r;
  }).filter((s) => s.reps > 0 || s.b);
  return { sets, ...(Combo.isDouble(e.combo) && e.combo !== 'pair' ? { combo: e.combo } : {}) };
}

async function finishSession() {
  const d = state.draft;
  const entries = d.entries.map((e) => ({
    exId: e.exId, name: e.name, prescr: e.prescr, note: e.note.trim(), ...savedSets(e),
  })).filter((e) => e.sets.length);
  if (!entries.length) {
    if (!confirm('Non hai inserito nessuna serie. Chiudere senza salvare?')) return;
  } else {
    const session = { id: d.id, date: d.date, program: d.program, workoutId: d.workoutId, workoutName: d.workoutName, week: d.week,
      ...sessionDuration(d), note: '', entries };
    await DB.put('sessions', session);
    state.sessions.push(session); state.sessions.sort(byDateDesc);
    toast('Allenamento salvato');
  }
  state.draft = null; await DB.delMeta('draft');
  state.openSession = d.id;
  if (d.program !== state.program) { state.histOpen = true; state.histProg = d.program || ''; } // programma cambiato durante l'allenamento
  go(entries.length ? 'history' : 'train');
}

// ---------- PROGRESSI ----------
const ROWS = 10; // sessioni mostrate prima di "Mostra tutte"
function renderProgress() {
  const withHist = new Map();
  // le superserie diventano due voci, una per esercizio: exId (A) e exId + '::B'
  const nameB = new Map();
  for (const s of state.sessions) for (const e of s.entries) {
    if (!withHist.has(e.exId)) withHist.set(e.exId, e.name);
    if (!nameB.has(e.exId) && entryType(s, e) === 'super') nameB.set(e.exId, Combo.names({ ...findItem(s.program, s.workoutId, e.exId), name: e.name }));
  }
  nameB.forEach(([a, b], k) => { withHist.set(k, `${a} (A)`); withHist.set(k + '::B', b === 'Secondo esercizio' ? `${a} – secondo esercizio (B)` : `${b} (B)`); });
  if (!withHist.size) {
    $view.innerHTML = `<div class="empty"><div class="big">${tabIcon('progress')}</div><p>Qui vedrai record e grafici di ogni esercizio, dopo il primo allenamento.</p>${emptyBtn()}</div>`;
    bindEmpty();
    return;
  }
  const list = [...withHist].sort((a, b) => a[1].localeCompare(b[1], 'it'));
  if (!withHist.has(state.progressEx)) state.progressEx = list[0][0];
  const id = state.progressEx;
  const isB = id.endsWith('::B'), exId = isB ? id.slice(0, -3) : id;
  // parte da mostrare: nelle superserie solo A o solo B, altrimenti l'esercizio intero
  const pick = (s) => {
    const e = s.entries.find((x) => x.exId === exId);
    if (!e) return null;
    if (entryType(s, e) !== 'super') return isB ? null : e;
    const sets = isB ? e.sets.filter((x) => x.b).map((x) => x.b) : e.sets.map(({ b, ...x }) => x).filter((x) => x.reps > 0);
    return sets.length ? { ...e, sets } : null;
  };
  const all = state.sessions.filter(pick);
  // programmi in cui compare l'esercizio, dal più recente
  const progs = [...new Set(all.map((s) => s.program || ''))]
    .sort((a, b) => byNumber(state.programs.find((p) => p.id === b) || { number: Excel.programNumber(b) }, state.programs.find((p) => p.id === a) || { number: Excel.programNumber(a) }));
  if (state.progressProg !== 'all' && !progs.includes(state.progressProg)) state.progressProg = 'all';
  const rows = all.filter((s) => state.progressProg === 'all' || (s.program || '') === state.progressProg)
    .map((s) => ({ s, e: pick(s) })).reverse(); // dal più vecchio
  // dove inizia ogni programma, per le linee verticali sui grafici
  const marks = [];
  rows.forEach(({ s }, i) => { if (!i || (rows[i - 1].s.program || '') !== (s.program || '')) marks.push({ x: new Date(s.date + 'T12:00:00'), label: progLabel(s.program) }); });
  const chartOpts = marks.length > 1 ? { marks } : {};
  const maxPts = rows.map(({ s, e }) => ({ x: new Date(s.date + 'T12:00:00'), y: entryMax(e) })).filter((p) => Number.isFinite(p.y));
  const volPts = rows.map(({ s, e }) => ({ x: new Date(s.date + 'T12:00:00'), y: entryVolume(e, entryType(s, e)) })).filter((p) => p.y > 0);
  const confirmed = rows.map(({ e }) => entryMax(e, true)).filter(Number.isFinite);
  const best = confirmed.length ? Math.max(...confirmed) : null;
  const first = rows.find(({ e }) => Number.isFinite(entryMax(e, true)));
  const gain = first ? best - entryMax(first.e, true) : 0; // miglioramento dalla prima volta con un peso certo
  const hasEst = rows.some(({ e }) => e.sets.some((x) => x.est));
  const lastVol = volPts.length ? volPts[volPts.length - 1].y : null;

  $view.innerHTML = `
    <label class="lbl">Esercizio</label>
    <select class="field" data-act="ex" aria-label="Esercizio">${list.map(([k, n]) => `<option value="${esc(k)}" ${k === id ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select>
    ${progs.length > 1 ? `<div style="height:10px"></div><label class="lbl">Programma</label>
    <select class="field" data-act="pp" aria-label="Programma"><option value="all">Tutti i programmi (${progs.length})</option>${progs.map((k) =>
      `<option value="${esc(k)}" ${k === state.progressProg ? 'selected' : ''}>${esc(k || 'Senza programma')}</option>`).join('')}</select>` : ''}
    <div style="height:12px"></div>
    <div class="rec"><div class="muted">Record</div>
      ${best != null ? `<div class="n">${fmtKg(best)} <small>kg</small></div>` : '<div class="none">Nessun peso confermato</div>'}
      ${gain > 0 ? `<div class="up">+${fmtKg(gain)} kg dal ${shortDate(first.s.date)}/${first.s.date.slice(2, 4)}${first.s.program ? ` (${esc(progLabel(first.s.program))})` : ''}</div>` : ''}
      <div class="muted small">${rows.length} ${rows.length === 1 ? 'sessione' : 'sessioni'}${lastVol != null ? ` · ultimo volume ${fmtKg(lastVol)} kg` : ''}</div></div>
    ${hasEst ? '<p class="small muted">~ peso stimato dalla scheda del coach: è nei grafici ma non nel record. Per confermarlo: Storico → Modifica.</p>' : ''}
    <h2>Peso massimo (kg)</h2>
    <div class="card"><div class="chart-wrap"><canvas id="cMax" role="img" aria-label="Grafico del peso massimo per sessione"></canvas></div></div>
    <h2>Volume (kg × ripetizioni)</h2>
    <div class="card"><div class="chart-wrap"><canvas id="cVol" role="img" aria-label="Grafico del volume per sessione"></canvas></div></div>
    <h2>Sessioni</h2>
    <div class="card"><table class="tbl"><thead><tr><th>Data</th><th>Progr.</th><th>Serie</th><th class="r">Max</th><th class="r">Vol.</th></tr></thead><tbody>
      ${[...rows].reverse().slice(0, state.allRows ? Infinity : ROWS).map(({ s, e }) => `<tr><td>${new Date(s.date + 'T12:00:00').toLocaleDateString('it-IT', { day: '2-digit', month: '2-digit', year: '2-digit' })}</td>
        <td class="small muted">${esc(progLabel(s.program))}</td>
        <td class="small">${esc(shortSets(e.sets, entryType(s, e)))}</td><td class="r">${Number.isFinite(entryMax(e)) && entryMax(e) > entryMax(e, true) ? '~' : ''}${fmtKg(Number.isFinite(entryMax(e)) ? entryMax(e) : null)}</td><td class="r">${fmtKg(entryVolume(e, entryType(s, e)) || null)}</td></tr>`).join('')}
    </tbody></table>${rows.length > ROWS && !state.allRows ? `<button class="btn block" data-act="all-rows" style="margin-top:12px">Mostra tutte (${rows.length})</button>` : ''}</div>`;
  const ar = $view.querySelector('[data-act=all-rows]');
  if (ar) ar.onclick = () => { const y = window.scrollY; state.allRows = true; renderProgress(); window.scrollTo(0, y); };
  $view.querySelector('[data-act=ex]').onchange = (e) => { state.progressEx = e.target.value; state.allRows = false; state.drawCharts = true; renderProgress(); };
  const pp = $view.querySelector('[data-act=pp]');
  if (pp) pp.onchange = () => { state.progressProg = pp.value; state.drawCharts = true; renderProgress(); };
  requestAnimationFrame(() => {
    drawLineChart(document.getElementById('cMax'), maxPts, { color: '#ffc629', unit: ' kg', ...chartOpts });
    drawLineChart(document.getElementById('cVol'), volPts, { color: '#7fa9ff', ...chartOpts });
    if (state.drawCharts) $view.querySelectorAll('.chart-wrap canvas').forEach((c) => c.classList.add('draw'));
    state.drawCharts = false;
  });
}
window.addEventListener('resize', () => { if (state.tab === 'progress') renderProgress(); });

// ---------- STORICO ----------
function renderHistory() {
  if (state.edit) return renderEdit();
  if (!state.sessions.length) {
    $view.innerHTML = `<div class="empty"><div class="big">${tabIcon('history')}</div><p>Qui troverai gli allenamenti salvati.</p>${emptyBtn()}</div>`;
    bindEmpty();
    return;
  }
  const sessHTML = (s) => {
    const vol = s.entries.reduce((v, e) => v + entryVolume(e, entryType(s, e)), 0);
    const open = state.openSession === s.id;
    return `<div class="card">
      <button class="sess-sum" data-open="${esc(s.id)}" aria-expanded="${open}">
        <div><b>${esc(s.workoutName)}</b>${s.week ? ` <span class="muted">· sett. ${s.week}</span>` : ''}
          <div class="muted small">${fmtDate(s.date)}${sessionSec(s) ? ` · ${fmtDur(sessionSec(s))}` : ''} · ${s.entries.length} ${s.entries.length === 1 ? 'esercizio' : 'esercizi'}${vol ? ` · ${fmtKg(vol)} kg vol.` : ''}</div></div>
        <span class="chev">${svgIcon('M7 10l5 5 5-5')}</span></button>
      ${open ? `<div class="sess-detail">
        ${s.entries.map((e) => `<div class="ex"><b>${esc(e.name)}</b>${e.prescr ? ` <span class="pill">${esc(e.prescr)}</span>` : ''}
          <div class="sets-txt">${esc(setsText(e.sets, entryType(s, e)))}${e.note ? ` — ${esc(e.note)}` : ''}</div></div>`).join('')}
        <p class="muted small">${esc([s.program, s.imported && (s.src ? 'da Excel, modificata' : 'da Excel'), sessionSec(s) && 'durata ' + fmtDur(sessionSec(s))].filter(Boolean).join(' · '))}</p>
        <div class="row"><button class="btn sm primary" data-edit="${esc(s.id)}">Modifica</button>
        <button class="btn sm danger" data-del="${esc(s.id)}">Elimina sessione</button></div>
      </div>` : ''}
    </div>`;
  };
  // in vista le sessioni del programma in uso; le altre in un elenco richiudibile, un programma alla volta
  const groups = new Map();
  for (const s of state.sessions) { const k = s.program || ''; if (!groups.has(k)) groups.set(k, []); groups.get(k).push(s); }
  const cur = groups.get(state.program) || [];
  groups.delete(state.program);
  const tot = [...groups.values()].reduce((n, l) => n + l.length, 0);
  const nSess = (n) => `${n} ${n === 1 ? 'sessione' : 'sessioni'}`;
  const chev = svgIcon('M7 10l5 5 5-5');
  const more = !groups.size ? '' : `<div class="card more hist-more">
    <button class="more-h" data-hmore aria-expanded="${!!state.histOpen}"><span class="grow"><b>Altri programmi (${groups.size})</b><span class="muted small">${nSess(tot)}</span></span>${chev}</button>
    ${!state.histOpen ? '' : [...groups].map(([k, l]) => {
      const open = state.histProg === k;
      return `<div class="more-p"><button class="more-h" data-hprog="${esc(k)}" aria-expanded="${open}"><span class="prog-n">${k ? esc(progLabel(k)) : '–'}</span>
        <span class="grow"><span>${fmtShort(l[l.length - 1].date)} → ${fmtShort(l[0].date)}</span><span class="muted small">${k ? '' : 'Senza programma · '}${nSess(l.length)}</span></span>${chev}</button>
        ${open ? `<div class="hist-b">${l.map(sessHTML).join('')}</div>` : ''}</div>`;
    }).join('')}</div>`;
  $view.innerHTML = `${state.program ? `<div class="grp"><span>${esc(state.program)}</span><span class="pill acc">in uso</span></div>
    ${cur.map(sessHTML).join('') || '<div class="card"><p class="muted small" style="margin:0">Ancora nessun allenamento con questo programma.</p></div>'}` : ''}${more}`;
  $view.onclick = async (ev) => {
    const hm = ev.target.closest('[data-hmore]'), hp = ev.target.closest('[data-hprog]');
    if (hm || hp) {
      if (hm) { state.histOpen = !state.histOpen; state.histProg = null; }
      else state.histProg = state.histProg === hp.dataset.hprog ? null : hp.dataset.hprog;
      const y = window.scrollY; renderHistory(); window.scrollTo(0, y);
      // la riga toccata resta in vista anche se sopra si è chiuso un elenco lungo
      const b = hm ? $view.querySelector('[data-hmore]') : [...$view.querySelectorAll('[data-hprog]')].find((x) => x.dataset.hprog === hp.dataset.hprog);
      b.focus({ preventScroll: true });
      const top = b.getBoundingClientRect().top, min = document.querySelector('.topbar').offsetHeight;
      if (top < min) window.scrollBy(0, top - min - 8);
      return;
    }
    const o = ev.target.closest('[data-open]');
    const del = ev.target.closest('[data-del]');
    const ed = ev.target.closest('[data-edit]');
    if (ed) startEdit(state.sessions.find((s) => s.id === ed.dataset.edit));
    else if (del) {
      if (!confirm('Eliminare definitivamente questa sessione?')) return;
      await DB.del('sessions', del.dataset.del);
      state.sessions = state.sessions.filter((s) => s.id !== del.dataset.del);
      toast('Sessione eliminata'); const y = window.scrollY; renderHistory(); window.scrollTo(0, y);
    } else if (o) {
      state.openSession = state.openSession === o.dataset.open ? null : o.dataset.open;
      renderHistory();
    }
  };
}

// ---------- modifica di una sessione già registrata ----------
const numText = (n) => (n == null ? '' : String(n).replace('.', ','));

function startEdit(s) {
  const min = sessionSec(s) != null ? String(Math.round(sessionSec(s) / 60)) : '';
  state.edit = {
    id: s.id, date: s.date, week: s.week ? String(s.week) : '', min, min0: min, dirty: false, y: window.scrollY,
    entries: s.entries.map((e) => ({
      exId: e.exId, name: e.name, prescr: e.prescr, note: e.note || '', combo: entryType(s, e), changed: false, typed: false,
      technique: findItem(s.program, s.workoutId, e.exId)?.technique, notes: findItem(s.program, s.workoutId, e.exId)?.notes,
      sets: e.sets.map((x) => ({ weight: numText(x.weight), reps: numText(x.reps), note: x.note, est: x.est, ...(x.b ? { b: { weight: numText(x.b.weight), reps: numText(x.b.reps), more: (x.b.more || []).map(numText) } } : {}) })),
    })),
  };
  renderEdit(); window.scrollTo(0, 0);
}

function closeEdit() {
  const y = state.edit.y;
  state.edit = null; renderHistory(); window.scrollTo(0, y);
}

function renderEdit() {
  const d = state.edit, s = state.sessions.find((x) => x.id === d.id);
  const trash = `<button class="chk" data-act="del-set" aria-label="Togli questa serie">${svgIcon('M4.5 7h15M9.5 7V4.5h5V7M6.5 7l1 12.5h9l1-12.5M10.3 11v5M13.7 11v5')}</button>`;
  $view.innerHTML = `
    <div class="card"><div class="row"><div class="grow"><h3>${esc(s.workoutName)}</h3>
      <div class="muted small">${esc(s.program || '')}${s.imported ? ' · da Excel' : ''}</div></div><span class="pill acc">modifica</span></div>
      <label class="lbl" style="margin-top:10px">Data</label><input type="date" class="field" data-h="date" aria-label="Data" value="${esc(d.date)}">
      <div class="two"><div><label class="lbl">Settimana</label><input class="field" inputmode="numeric" data-h="week" aria-label="Settimana" value="${esc(d.week)}" placeholder="–"></div>
      <div><label class="lbl">Durata (min)</label><input class="field" inputmode="numeric" data-h="min" aria-label="Durata in minuti" value="${esc(d.min)}" placeholder="–"></div></div></div>
    ${d.entries.map((e, ei) => `<div class="card" data-card="${ei}">
      <div class="ex-head"><div class="ex-name">${esc(e.name)}${e.prescr ? `<div class="goal">${esc(e.prescr)}</div>` : ''}</div></div>
      ${e.combo === 'pair' ? '<p class="small">Serie doppie, come 15(12): è una superserie, uno stripping o un rest pause?</p>' : '<label class="lbl" style="margin-top:8px">Tipo di esercizio</label>'}
      ${typeSegHTML(ei, e.combo)}
      ${legendHTML(e, e.combo)}
      <div class="sets">${e.sets.map((x, si) => setRowHTML(ei, si, x, e.combo, trash)).join('') || '<p class="muted small">Nessuna serie: salvando, l\'esercizio viene tolto da questa sessione.</p>'}</div>
      ${e.sets.some((x) => x.est) ? `<p class="small muted est-note">~ Pesi stimati dalla scheda: correggili, oppure</p><button class="btn sm" data-act="ok-est" data-e="${ei}">Conferma i pesi</button>` : ''}
      <div class="row" style="margin-top:10px"><button class="btn sm" data-act="add" data-e="${ei}">+ Serie</button></div>
      <label class="lbl" style="margin-top:10px">Note</label><textarea class="field" data-act="note" data-e="${ei}" aria-label="Note su questo esercizio">${esc(e.note)}</textarea>
    </div>`).join('')}
    <div class="sticky-actions"><button class="btn" data-act="cancel">Annulla</button><button class="btn primary grow" data-act="save">Salva modifiche</button></div>`;

  $view.oninput = (ev) => {
    const t = ev.target;
    d.dirty = true;
    if (t.dataset.h) { d[t.dataset.h] = t.value; return; }
    if (t.dataset.act === 'note') { const e = d.entries[+t.dataset.e]; e.note = t.value; e.changed = true; return; }
    const row = t.closest('.set-row'), e = d.entries[+row.dataset.e], x = e.sets[+row.dataset.s];
    setField(x, t); e.changed = true;
  };
  $view.onclick = (ev) => {
    const b = ev.target.closest('button[data-act]');
    if (!b) return;
    const act = b.dataset.act;
    if (act === 'cancel') { if (!d.dirty || confirm('Annullare le modifiche a questa sessione?')) closeEdit(); return; }
    if (act === 'save') return saveEdit();
    d.dirty = true;
    const row = b.closest('.set-row'), e = d.entries[+(row || b).dataset.e];
    e.changed = true;
    if (act === 'del-set') e.sets.splice(+row.dataset.s, 1);
    else if (act === 'add') { const l = e.sets[e.sets.length - 1]; e.sets.push({ weight: l?.weight || '', reps: '', ...(l?.b ? { b: { weight: l.b.weight, reps: '', more: [] } } : {}) }); }
    else if (act === 'ok-est') e.sets.forEach((x) => delete x.est);
    else if (act === 'type') { e.combo = b.dataset.type; e.typed = true; }
    const y = window.scrollY; renderEdit(); window.scrollTo(0, y);
  };
}

async function saveEdit() {
  const d = state.edit, old = state.sessions.find((x) => x.id === d.id);
  const week = d.week.trim() ? toNum(d.week) : null, min = d.min.trim() ? toNum(d.min) : null;
  if (!d.date) return toast('Scegli una data');
  if (d.week.trim() && !(Number.isInteger(week) && week > 0)) return toast('La settimana deve essere un numero, per esempio 1');
  if (d.min.trim() && !(min >= 0)) return toast('La durata deve essere in minuti');
  const entries = d.entries.map((e, i) => {
    if (!e.changed) return old.entries[i];
    // "raw" (testo della cella Excel) non vale più per un esercizio corretto
    return { exId: e.exId, name: e.name, prescr: e.prescr, note: e.note.trim(), ...savedSets(e) };
  }).filter((e) => e.sets.length);
  if (!entries.length) return toast('Non resta nessuna serie: usa "Elimina sessione"');
  const s = { ...old, date: d.date, week, entries };
  if (d.min !== d.min0) { // se non cambia restano i secondi esatti
    delete s.durationSec; delete s.durationMin;
    if (min != null) Object.assign(s, { durationSec: Math.round(min * 60), durationMin: Math.round(min) });
  }
  // importata: ricorda da dove veniva, così un nuovo import non la sovrascrive e l'export la corregge
  if (old.imported && !old.src) s.src = { week: old.week, ex: old.entries.map((e) => e.exId) };
  await DB.put('sessions', s);
  for (const e of d.entries) if (e.typed) await rememberType(s.program, s.workoutId, e.exId, e.combo);
  state.sessions = state.sessions.map((x) => (x.id === s.id ? s : x)).sort(byDateDesc);
  state.openSession = s.id;
  closeEdit();
  toast('Modifiche salvate');
}

// ---------- DATI ----------
function mondayWeeksAgo(n) {
  const d = new Date(); d.setHours(12);
  d.setDate(d.getDate() - ((d.getDay() + 6) % 7) - 7 * n);
  return d.toISOString().slice(0, 10);
}

function renderData() {
  const p = state.pending;
  $view.onclick = null; $view.oninput = null;
  $view.innerHTML = `
    <h2 style="margin-top:4px">Programmi</h2>
    ${programsHTML()}

    <h2>Importa da Excel</h2>
    <div class="card stack">
      <p class="small muted">Scegli uno o più programmi del coach (sull'iPhone tocca <b>Seleziona</b> per prenderne più di uno), oppure un backup di questa app.</p>
      <label class="btn primary block">Scegli file Excel<input type="file" multiple accept=".xlsx,.xls,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden data-act="file"></label>
      ${p ? previewHTML(p) : ''}
    </div>

    <h2>Dischi della palestra</h2>
    <div class="card row"><div class="grow small">${esc(gymText())}<div class="muted">Usati per calcolare i dischi da caricare.</div></div>
      <button class="btn sm" data-act="gym">Modifica</button></div>

    <h2>Backup</h2>
    <div class="card stack">
      <p class="small muted">I dati sono solo su questo telefono. Ogni tanto esporta programmi e storico in un file Excel e salvalo su File o iCloud.</p>
      <button class="btn block" data-act="export">Esporta backup</button>
      <div class="muted small" id="persist"></div>
    </div>

    <h2>Cancella dati</h2>
    <div class="card"><button class="btn danger block" data-act="wipe">Cancella tutti i dati</button></div>
    <p class="muted small" style="text-align:center;margin-top:18px">Palestra · versione ${VERSION} · dati salvati solo su questo telefono</p>`;

  $view.querySelector('[data-act=file]').onchange = onFile;
  $view.querySelector('[data-act=export]').onclick = exportBackup;
  $view.querySelector('[data-act=gym]').onclick = () => openGym(() => { const y = window.scrollY; renderData(); window.scrollTo(0, y); });
  $view.querySelector('[data-act=wipe]').onclick = wipeAll;
  $view.querySelectorAll('[data-use]').forEach((b) => (b.onclick = async () => {
    state.progsOpen = false; state.progOpen = null;
    await useProgram(b.dataset.use); window.scrollTo(0, 0);
  }));
  const redraw = () => { const y = window.scrollY; renderData(); window.scrollTo(0, y); };
  const moreBtn = $view.querySelector('[data-more]');
  if (moreBtn) moreBtn.onclick = () => { state.progsOpen = !state.progsOpen; state.progOpen = null; redraw(); $view.querySelector('[data-more]').focus(); };
  $view.querySelectorAll('[data-prog-open]').forEach((b) => (b.onclick = () => {
    const id = b.dataset.progOpen;
    state.progOpen = state.progOpen === id ? null : id; redraw();
    [...$view.querySelectorAll('[data-prog-open]')].find((x) => x.dataset.progOpen === id).focus();
  }));
  $view.querySelectorAll('[data-coach]').forEach((b) => (b.onclick = () => exportCoach(b.dataset.coach)));
  $view.querySelectorAll('[data-delprog]').forEach((b) => (b.onclick = () => deleteProgram(b.dataset.delprog)));
  if (p) {
    const keepScroll = (fn) => { const y = window.scrollY; fn(); renderData(); window.scrollTo(0, y); };
    $view.querySelector('[data-act=confirm]').onclick = applyImport;
    $view.querySelector('[data-act=discard]').onclick = () => { state.pending = null; renderData(); };
    $view.querySelectorAll('[data-w1]').forEach((d) => (d.onchange = () => keepScroll(() => {
      const it = p.items[+d.dataset.w1];
      if (d.value) { it.week1 = mondayOf(d.value); it.manual = true; } else it.manual = false;
      estimateDates(p); // ricalcola le date ancora stimate
    })));
    const h = $view.querySelector('[data-act=hist]');
    if (h) h.onchange = () => keepScroll(() => (p.withHistory = h.checked));
    const a = $view.querySelector('[data-act=active]');
    if (a) a.onchange = () => (p.makeActive = a.checked);
  }
  showPersist();
}

const coachCells = (p) => (p.coach ? Coach.plan({ ...p.coach, program: p.id }, p.workouts, state.sessions) : []);
const fmtShort = (iso) => new Date(iso + 'T12:00:00').toLocaleDateString('it-IT', { day: '2-digit', month: '2-digit', year: '2-digit' });

// Aggiornamenti: cerca una versione nuova all'avvio e quando l'app torna in primo piano;
// quando è pronta ricarica da sola, ma mai con un allenamento, una modifica o un import aperti.
function setupUpdates() {
  const sw = navigator.serviceWorker;
  let ready = false;
  const hadOld = !!sw.controller; // alla prima installazione non c'è niente da ricaricare
  const apply = () => { if (ready && !state.draft && !state.edit && !state.pending && document.getElementById('sheet').hidden) { ready = false; location.reload(); } };
  sw.addEventListener('controllerchange', () => { ready = hadOld; apply(); });
  sw.register('./sw.js', { updateViaCache: 'none' }).then((reg) => {
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') { apply(); reg.update().catch(() => {}); }
    });
  }).catch(console.error);
}

function programsHTML() {
  if (!state.programs.length) {
    return '<div class="card"><p class="muted small">Nessun programma caricato: importa l\'Excel del coach qui sotto.</p></div>';
  }
  const info = (p) => {
    const ses = state.sessions.filter((s) => s.program === p.id);
    const dates = ses.map((s) => s.date).sort();
    const when = dates.length ? `${fmtShort(dates[0])} → ${fmtShort(dates[dates.length - 1])}` : p.week1 ? `dal ${fmtShort(p.week1)}` : '';
    return { ses, when };
  };
  const actions = (p) => {
    const cells = coachCells(p);
    return `<div class="row wrap">
        ${p.id === state.program ? '' : `<button class="btn sm primary" data-use="${esc(p.id)}">Usa questo</button>`}
        ${p.coach ? `<button class="btn sm" data-coach="${esc(p.id)}" ${cells.length ? '' : 'disabled'}>Excel coach${cells.length ? ` (${cells.length})` : ''}</button>` : ''}
        <button class="btn sm danger" data-delprog="${esc(p.id)}">Elimina</button>
      </div>`;
  };
  const cur = activeProgram();
  const { ses, when } = info(cur);
  const others = [...state.programs].reverse().filter((p) => p !== cur);
  const nums = others.map((p) => p.number);
  const range = nums.length > 1 && nums.every((n) => n != null) ? `dal N°${Math.min(...nums)} al N°${Math.max(...nums)}` : others.map((p) => progLabel(p)).join(' · ');
  const chev = svgIcon('M7 10l5 5 5-5');
  // gli altri programmi: elenco chiuso; dentro, ogni riga si apre con i suoi pulsanti (uno alla volta)
  const more = !others.length ? '' : `<div class="card more">
    <button class="more-h" data-more aria-expanded="${!!state.progsOpen}"><span class="grow"><b>Altri programmi (${others.length})</b><span class="muted small">${esc(range)}</span></span>${chev}</button>
    ${!state.progsOpen ? '' : others.map((p) => {
      const open = state.progOpen === p.id, x = info(p);
      return `<div class="more-p"><button class="more-h" data-prog-open="${esc(p.id)}" aria-expanded="${open}"><span class="prog-n">${esc(progLabel(p))}</span>
        <span class="grow"><span>${x.when || 'Senza sessioni'}</span><span class="muted small">${p.workouts.length} schede · ${x.ses.length} sessioni</span></span>${chev}</button>
        ${open ? `<div class="more-b"><p class="small muted">${esc(p.name)}</p>${actions(p)}</div>` : ''}</div>`;
    }).join('')}</div>`;
  return `<div class="card"><div class="prog on">
      <div class="row"><div class="prog-n">${esc(progLabel(cur))}</div>
        <div class="grow"><b>${esc(cur.name)}</b> <span class="pill acc">in uso</span>
        <div class="muted small">${cur.workouts.length} schede · ${ses.length} sessioni${when ? ' · ' + when : ''}</div></div></div>
      ${actions(cur)}</div>
    <p class="muted small" style="margin:10px 0 0"><b>Excel coach</b>: riscrive le ripetizioni registrate nell'app nello stesso file del coach,
    nella colonna della settimana (1 = K, 2 = L, 3 = M, 4 = N). Il numero tra parentesi indica le celle da scrivere.</p></div>${more}`;
}

// Lunedì della settimana 1 di ogni programma da importare. Punti fermi: programmi già caricati con una data
// e date scritte a mano; gli altri vengono stimati in catena dal vicino più prossimo
// (es. N°14 = 4 settimane prima del N°15, N°13 = 4 prima del N°14, …).
function estimateDates(p) {
  const inBatch = new Set(p.items.map((it) => it.result.program));
  const anchors = state.programs.filter((x) => x.week1 && x.number != null && !inBatch.has(x.id))
    .map((x) => ({ n: x.number, week1: x.week1, weeks: x.weeks || 4, label: progLabel(x) }));
  const hasSaved = anchors.length > 0;
  const todo = [];
  for (const it of p.items) {
    const r = it.result;
    const saved = state.programs.find((x) => x.id === r.program)?.week1;
    if (it.manual) it.how = 'scritta da te';
    else if (saved) { it.week1 = saved; it.how = 'già salvata'; }
    else { todo.push(it); continue; }
    if (r.number != null) anchors.push({ n: r.number, week1: it.week1, weeks: r.weeks || 4, label: 'N°' + r.number });
  }
  for (const it of todo.filter((x) => x.result.number == null)) { it.week1 = mondayWeeksAgo(it.result.logWeeks || 2); it.how = 'senza numero: controlla'; }
  const rest = todo.filter((x) => x.result.number != null);
  const numbered = p.items.filter((x) => x.result.number != null);
  const last = numbered.length ? numbered.reduce((a, b) => (b.result.number > a.result.number ? b : a)) : null;
  if (!hasSaved && last && rest.includes(last)) {
    // nessun programma già salvato: il più recente è quello in corso, iniziato da tante settimane quante quelle annotate
    // (resta ancorato a oggi anche se correggi a mano la data di un programma più vecchio)
    last.week1 = mondayWeeksAgo(last.result.logWeeks || 2); last.how = 'stimata dalle settimane annotate';
    anchors.push({ n: last.result.number, week1: last.week1, weeks: last.result.weeks || 4, label: 'N°' + last.result.number });
    rest.splice(rest.indexOf(last), 1);
  }
  while (rest.length) {
    let best = null;
    for (const it of rest) for (const a of anchors) {
      const d = Math.abs(it.result.number - a.n);
      if (!best || d < best.d) best = { it, a, d };
    }
    const { it, a } = best;
    const n = it.result.number;
    it.week1 = n > a.n ? addDays(a.week1, 7 * a.weeks * (n - a.n)) : addDays(a.week1, -7 * (it.result.weeks || 4) * (a.n - n));
    it.how = `stimata: ${n > a.n ? 'dopo' : 'prima di'} ${a.label}`;
    anchors.push({ n, week1: it.week1, weeks: it.result.weeks || 4, label: 'N°' + n });
    rest.splice(rest.indexOf(it), 1);
  }
}

async function deleteProgram(id) {
  const p = state.programs.find((x) => x.id === id);
  if (!confirm(`Eliminare ${p.name}? Spariscono le sue schede e il file del coach.`)) return;
  const ses = state.sessions.filter((s) => s.program === id);
  const alsoSessions = ses.length && confirm(`Eliminare anche le ${ses.length} sessioni di ${p.name} dallo storico?\n\nOK = elimina anche lo storico · Annulla = tieni lo storico`);
  await DB.run(['programs', 'sessions', 'meta'], (t) => {
    t.objectStore('programs').delete(id);
    if (alsoSessions) ses.forEach((s) => t.objectStore('sessions').delete(s.id));
    if (id === state.program) t.objectStore('meta').delete('program'); // passa al più recente
  });
  await loadAll(); toast('Programma eliminato'); renderData();
}

// Le settimane già registrate nell'app (e magari riesportate nel file del coach) non vanno duplicate.
function newImported(sessions) {
  const key = (s) => `${s.program}|${s.workoutId}|${s.week}`;
  // le sessioni importate e poi corrette a mano (src) contano come registrate
  const mine = state.sessions.filter((s) => !s.imported || s.src);
  const recorded = new Set(mine.map(key)), ids = new Set(mine.map((s) => s.id));
  return sessions.filter((s) => !recorded.has(key(s)) && !ids.has(s.id));
}

function previewHTML(p) {
  if (p.kind === 'backup') {
    const r = p.result;
    return `<div class="card" style="background:var(--surface2)"><b>Backup dell'app</b>
      <div class="small muted">${r.programs.length} programmi · ${r.exercises.length} esercizi · ${r.sessions.length} sessioni</div>
      <p class="small" style="color:var(--danger)">Il ripristino sostituisce tutti i dati attuali.</p>
      <div class="row"><button class="btn" data-act="discard">Annulla</button><button class="btn primary grow" data-act="confirm">Ripristina</button></div></div>`;
  }
  const n = p.items.length;
  const hist = p.items.reduce((t, it) => t + newImported(it.result.sessions).length, 0);
  const skipped = p.items.reduce((t, it) => t + it.result.sessions.length - newImported(it.result.sessions).length, 0);
  const newest = p.items.filter((it) => it.result.number != null).sort((a, b) => b.result.number - a.result.number)[0] || p.items[n - 1];
  const rows = p.items.map((it, k) => {
    const r = it.result;
    const ses = newImported(r.sessions).length;
    const existing = state.programs.some((x) => x.id === r.program);
    return `<div class="imp">
      <div class="row"><div class="prog-n">${esc(progLabel(r.program))}</div>
        <div class="grow" style="min-width:0"><b>${esc(r.program)}</b>
        <div class="small muted ellipsis">${esc(it.fileName)}</div>
        <div class="small muted">${r.workouts.length} schede${p.withHistory ? ` · ${ses} sessioni` : ''}${existing ? ' · <span style="color:var(--accent)">già caricato: aggiorno</span>' : ''}</div></div></div>
      ${p.withHistory && ses ? `<div class="row" style="margin-top:6px"><span class="small grow">Inizio <span class="muted">(${esc(it.how)})</span></span>
        <input type="date" class="field date-sm" data-w1="${k}" aria-label="Inizio ${esc(r.program)}" value="${it.week1}"></div>` : ''}
    </div>`;
  }).join('');
  return `<div class="card stack" style="background:var(--surface2)">
    <b>${n === 1 ? '1 programma da importare' : `${n} programmi da importare`}</b>
    ${p.errors.length ? `<div class="small" style="color:var(--danger)">${p.errors.map((e) => `Non importato: ${esc(e.fileName)} — ${esc(e.msg)}`).join('<br>')}</div>` : ''}
    <div class="imp-list">${rows}</div>
    ${p.withHistory && p.items.some((it) => newImported(it.result.sessions).length)
      ? `<p class="small muted">"Inizio" è il lunedì della settimana 1 e serve a datare le ripetizioni già annotate. Le date stimate si basano
        sui programmi vicini (4 settimane l'uno): controllale, soprattutto se ci sono state pause. Se ne correggi una, le altre stimate si aggiornano.</p>` : ''}
    ${hist || skipped ? `<label class="row small"><input type="checkbox" data-act="hist" ${p.withHistory ? 'checked' : ''} style="width:22px;height:22px">
      Importa anche le ripetizioni già annotate (${hist} sessioni${skipped ? `; ${skipped} già registrate nell'app, saltate` : ''})</label>` : ''}
    ${state.program && !p.items.every((it) => it.result.program === state.program) ? `
      <label class="row small"><input type="checkbox" data-act="active" ${p.makeActive ? 'checked' : ''} style="width:22px;height:22px">
        Usa ${esc(newest.result.program)} come programma in uso (ora: ${esc(activeProgram()?.name || state.program)})</label>` : ''}
    <div class="row"><button class="btn" data-act="discard">Annulla</button>
      <button class="btn primary grow" data-act="confirm">${n === 1 ? 'Importa' : `Importa ${n} programmi`}</button></div>
  </div>`;
}

async function onFile(ev) {
  const files = [...ev.target.files];
  ev.target.value = '';
  if (!files.length) return;
  if (files.length > 1) toast(`Lettura di ${files.length} file…`);
  const items = [], errors = [];
  let backup = null;
  for (const file of files) {
    try {
      const result = await Excel.read(file);
      if (result.kind === 'backup') { backup = { kind: 'backup', result, fileName: file.name }; continue; }
      const dup = items.findIndex((it) => it.result.program === result.program);
      if (dup >= 0) { errors.push({ fileName: items[dup].fileName, msg: `stesso programma di ${file.name}, tengo quest'ultimo` }); items.splice(dup, 1); }
      items.push({ result, fileName: file.name, week1: '', how: '', manual: false });
    } catch (e) {
      console.error(e);
      errors.push({ fileName: file.name, msg: e.message });
    }
  }
  if (backup && files.length > 1) {
    alert('Un backup va ripristinato da solo: selezionalo senza altri file.');
    state.pending = null; return renderData();
  }
  if (backup) { state.pending = backup; return renderData(); }
  if (!items.length) {
    alert('Non riesco a leggere ' + (errors.length > 1 ? 'i file' : 'il file') + ':\n' + errors.map((e) => `${e.fileName}: ${e.msg}`).join('\n'));
    state.pending = null; return renderData();
  }
  items.sort((a, b) => (a.result.number ?? 1e9) - (b.result.number ?? 1e9));
  const p = { kind: 'coach', items, errors, withHistory: true };
  estimateDates(p);
  // di norma si passa al programma importato più recente solo se è più recente di quelli già caricati
  const top = Math.max(-1, ...items.map((it) => it.result.number ?? -1));
  const newestOld = Math.max(-1, ...state.programs.filter((x) => !items.some((it) => it.result.program === x.id)).map((x) => x.number ?? -1));
  p.makeActive = !state.program || top >= newestOld;
  state.pending = p;
  renderData();
}

async function applyImport() {
  const p = state.pending;
  const ALL = ['exercises', 'programs', 'workouts', 'sessions', 'meta'];
  let msg = 'Importazione completata';
  if (p.kind === 'backup') {
    const r = p.result;
    if (!confirm('Sostituire tutti i dati con quelli del backup?')) return;
    await DB.run(ALL, (t) => {
      ALL.forEach((n) => t.objectStore(n).clear());
      r.exercises.forEach((e) => t.objectStore('exercises').put(e));
      r.programs.forEach((x) => {
        // un backup senza il file del coach non deve cancellare quello che c'è già
        const old = state.programs.find((o) => o.id === x.id);
        t.objectStore('programs').put(x.coach || !old?.coach ? x : { ...x, coach: old.coach });
      });
      r.sessions.forEach((s) => t.objectStore('sessions').put(s));
      t.objectStore('meta').put({ key: 'program', value: r.program });
      t.objectStore('meta').put({ key: 'plates', value: r.plates || state.plates }); // i backup vecchi non li hanno
    });
  } else {
    const exercises = new Map();
    const programs = [], sessions = [];
    for (const it of p.items) {
      const r = it.result;
      const old = state.programs.find((x) => x.id === r.program);
      // senza storico la data non è stata mostrata: si tiene quella già salvata, se c'è
      const week1 = p.withHistory ? it.week1 : old?.week1 || it.week1;
      if (p.withHistory) sessions.push(...Excel.assignDates(structuredClone(newImported(r.sessions)), week1));
      programs.push({
        id: r.program, name: r.program, number: r.number, weeks: r.weeks, week1,
        workouts: r.workouts.map((w) => ({ ...w, program: r.program, items: w.items.map((i) => {
          const combo = old?.workouts.find((x) => x.id === w.id)?.items.find((x) => x.exId === i.exId)?.combo; // tipo già scelto a mano
          return combo ? { ...i, combo } : i;
        }) })),
        coach: { name: it.fileName, data: r.original, layout: r.layout }, importedAt: Date.now(),
      });
      for (const e of r.exercises) {
        const prev = exercises.get(e.id) || state.exercises.get(e.id) || {};
        exercises.set(e.id, { ...prev, ...Object.fromEntries(Object.entries(e).filter(([, v]) => v !== '')) });
      }
    }
    const newest = p.items.filter((it) => it.result.number != null).sort((a, b) => b.result.number - a.result.number)[0] || p.items[p.items.length - 1];
    await DB.run(['exercises', 'programs', 'sessions', 'meta'], (t) => {
      exercises.forEach((e) => t.objectStore('exercises').put(e));
      programs.forEach((x) => t.objectStore('programs').put(x));
      sessions.forEach((s) => t.objectStore('sessions').put(s));
      if (p.makeActive || !state.program) t.objectStore('meta').put({ key: 'program', value: newest.result.program });
    });
    if (programs.length > 1) msg = `${programs.length} programmi importati`;
  }
  if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});
  state.pending = null;
  await loadAll();
  toast(msg);
  renderData();
}

async function exportBackup() {
  const buf = Excel.buildBackup({
    program: state.program, programs: state.programs, exercises: [...state.exercises.values()], sessions: state.sessions, plates: state.plates,
  });
  await shareFile(buf, `palestra-backup-${todayISO()}.xlsx`);
}

async function exportCoach(id) {
  const p = state.programs.find((x) => x.id === id);
  const c = { ...p.coach, program: p.id };
  const cells = coachCells(p);
  let buf;
  try { buf = Coach.build(c, cells); } catch (e) {
    console.error(e); alert('Non riesco a scrivere nel file del coach: ' + e.message); return;
  }
  await shareFile(buf, c.name);
}

async function shareFile(buf, name) {
  const file = new File([buf], name, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  // Su iPhone il foglio di condivisione permette "Salva su File"
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file], title: name }); return; } catch (e) { if (e.name === 'AbortError') return; }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(file); a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}

async function wipeAll() {
  if (!confirm('Cancellare TUTTI i dati (programmi, esercizi, storico)? Non si può annullare.')) return;
  if (!confirm('Sicuro? Hai fatto un backup?')) return;
  const ALL = ['exercises', 'programs', 'workouts', 'sessions', 'meta'];
  await DB.run(ALL, (t) => ALL.forEach((n) => t.objectStore(n).clear()));
  await loadAll(); toast('Dati cancellati'); renderData();
}

async function showPersist() {
  const el = document.getElementById('persist');
  if (!el || !navigator.storage?.persisted) return;
  const ok = await navigator.storage.persisted();
  el.textContent = ok ? 'Il telefono non cancellerà questi dati da solo.' : 'Suggerimento: aggiungi l\'app alla schermata Home per evitare che iOS cancelli i dati.';
}

// ---------- avvio ----------
(async function init() {
  await DB.open();
  await loadAll();
  render();
  if ('serviceWorker' in navigator) setupUpdates();
})();
