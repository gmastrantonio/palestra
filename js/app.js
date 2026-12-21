// Palestra PWA: interfaccia e logica.
const state = {
  tab: 'train',
  program: '',
  exercises: new Map(),
  workouts: [],
  sessions: [],
  draft: null,
  coach: null,
  drive: null,       // pannello Google Drive: { files, search, loading, error, busy }       // file Excel del coach (copia originale + posizioni delle celle)
  pending: null,     // import in attesa di conferma
  progressEx: null,  // esercizio selezionato nei progressi
  openSession: null, // sessione espansa nello storico
  preStart: null,    // scheda scelta, prima di iniziare
};

const $view = document.getElementById('view');
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const todayISO = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
const fmtDate = (iso) => new Date(iso + 'T12:00:00').toLocaleDateString('it-IT', { weekday: 'short', day: '2-digit', month: '2-digit', year: '2-digit' });
const toNum = (s) => { const n = parseFloat(String(s).replace(',', '.')); return Number.isFinite(n) ? n : null; };
const fmtKg = (n) => (n == null ? '–' : (Math.round(n * 10) / 10).toLocaleString('it-IT'));
const byDateDesc = (a, b) => b.date.localeCompare(a.date) || String(b.id).localeCompare(String(a.id));

function toast(msg) {
  const t = document.getElementById('toast');
  t.textContent = msg; t.hidden = false;
  clearTimeout(toast._t); toast._t = setTimeout(() => (t.hidden = true), 2600);
}

async function loadAll() {
  const [ex, wo, se] = await Promise.all([DB.all('exercises'), DB.all('workouts'), DB.all('sessions')]);
  state.exercises = new Map(ex.map((e) => [e.id, e]));
  state.workouts = wo.sort((a, b) => a.order - b.order);
  state.sessions = se.sort(byDateDesc);
  state.program = (await DB.getMeta('program')) || '';
  state.draft = (await DB.getMeta('draft')) || null;
  state.coach = (await DB.getMeta('coachFile')) || null;
  document.getElementById('programName').textContent = state.program;
}

// ---------- calcoli ----------
function lastEntry(exId, excludeId) {
  for (const s of state.sessions) {
    if (s.id === excludeId) continue;
    const e = s.entries.find((x) => x.exId === exId);
    if (e && e.sets.length) return { session: s, entry: e };
  }
  return null;
}
const setsText = (sets) => sets.map((s) => `${s.reps}${s.note ? `(${s.note.replace('+', '')})` : ''}${s.weight != null ? '×' + fmtKg(s.weight) : ''}`).join(' · ');
const entryMax = (e) => Math.max(...e.sets.filter((s) => s.reps > 0 && s.weight != null).map((s) => s.weight), -Infinity);
const entryVolume = (e) => e.sets.reduce((v, s) => v + (s.weight || 0) * (s.reps || 0), 0);
const nWeeks = (w) => Math.max(1, ...w.items.map((i) => i.weeks.length));

function suggestWeek(w) {
  const done = state.sessions.filter((s) => s.workoutName === w.name && (!state.program || s.program === state.program));
  if (!done.length) return 1;
  const next = (done[0].week || 0) + 1;
  return next > nWeeks(w) ? 1 : next;
}

// ---------- navigazione ----------
const TITLES = { train: 'Allenamento', progress: 'Progressi', history: 'Storico', data: 'Dati' };
function go(tab) {
  state.tab = tab;
  document.querySelectorAll('.tabbar button').forEach((b) => b.classList.toggle('active', b.dataset.tab === tab));
  document.getElementById('title').textContent = TITLES[tab];
  render();
  window.scrollTo(0, 0);
}
document.querySelector('.tabbar').addEventListener('click', (e) => {
  const b = e.target.closest('button[data-tab]');
  if (b) go(b.dataset.tab);
});

function render() {
  $view.onclick = null; $view.oninput = null;
  ({ train: renderTrain, progress: renderProgress, history: renderHistory, data: renderData })[state.tab]();
}

// ---------- ALLENA ----------
function renderTrain() {
  if (state.draft) return renderSession();
  if (!state.workouts.length) {
    $view.innerHTML = `<div class="empty"><div class="big">🏋️</div><p>Nessuna scheda caricata.</p>
      <button class="btn primary" data-act="to-data">Importa il programma Excel</button></div>`;
    $view.querySelector('[data-act]').onclick = () => go('data');
    return;
  }
  if (state.preStart) return renderPreStart();
  $view.innerHTML = `<p class="muted small">Scegli la scheda di oggi</p><div class="big-list">${state.workouts.map((w) => {
    const last = state.sessions.find((s) => s.workoutName === w.name);
    return `<button class="big-choice" data-w="${esc(w.id)}">
      <div><div class="name">${esc(w.name)}</div>
      <div class="muted small">${w.items.length} esercizi · prossima: sett. ${suggestWeek(w)}${last ? ' · ultima ' + fmtDate(last.date) : ''}</div></div>
      <span class="chev">›</span></button>`;
  }).join('')}</div>`;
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
  $view.innerHTML = `
    <button class="btn sm" data-act="back">‹ Schede</button>
    <h2>${esc(w.name)}</h2>
    ${w.note ? `<p class="muted small">${esc(w.note)}</p>` : ''}
    <label class="lbl">Settimana del programma</label>
    <div class="seg">${Array.from({ length: weeks }, (_, k) => `<button data-week="${k + 1}" class="${p.week === k + 1 ? 'on' : ''}">${k + 1}</button>`).join('')}</div>
    <div style="height:12px"></div>
    <label class="lbl">Data</label>
    <input type="date" class="field" value="${p.date}" data-act="date">
    <div style="height:14px"></div>
    <div class="card">${w.items.map((it) => {
      const last = lastEntry(it.exId);
      return `<div style="padding:6px 0"><b>${esc(it.name)}</b>
        <div class="small"><span class="pill acc">${esc(it.weeks[p.week - 1] || '—')}</span>
        ${last ? `<span class="muted"> ultima: ${esc(setsText(last.entry.sets))}</span>` : ''}</div></div>`;
    }).join('')}</div>
    <div style="height:14px"></div>
    <button class="btn primary block" data-act="start">Inizia allenamento</button>`;
  $view.querySelector('[data-act=back]').onclick = () => { state.preStart = null; render(); };
  $view.querySelector('[data-act=date]').onchange = (e) => (p.date = e.target.value || todayISO());
  $view.querySelectorAll('[data-week]').forEach((b) => (b.onclick = () => { p.week = +b.dataset.week; render(); }));
  $view.querySelector('[data-act=start]').onclick = () => startSession(w, p.week, p.date);
}

async function startSession(w, week, date) {
  const entries = w.items.map((it) => {
    const prescr = it.weeks[week - 1] || it.weeks[it.weeks.length - 1] || '';
    const pr = Excel.parsePrescr(prescr);
    const last = lastEntry(it.exId);
    const lastSets = last ? last.entry.sets : [];
    const n = pr.sets || lastSets.length || 3;
    const repsPh = (pr.reps.match(/^\d+/) || [''])[0];
    const sets = Array.from({ length: n }, (_, i) => {
      const ls = lastSets[i] || lastSets[lastSets.length - 1];
      const wt = ls?.weight ?? pr.weight ?? it.refWeight;
      return { weight: wt != null ? String(wt).replace('.', ',') : '', reps: '', ph: ls ? String(ls.reps) : repsPh, done: false };
    });
    return { exId: it.exId, name: it.name, prescr, technique: it.technique, notes: it.notes, refText: it.refText, sets, note: '' };
  });
  state.draft = { id: 's_' + Date.now(), program: state.program, workoutId: w.id, workoutName: w.name, week, date, startedAt: Date.now(), entries };
  state.preStart = null;
  await DB.setMeta('draft', state.draft);
  render(); window.scrollTo(0, 0);
}

let saveTimer;
function saveDraftSoon() {
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => DB.setMeta('draft', state.draft), 300);
}

function setRowHTML(ei, si, s) {
  return `<div class="set-row ${s.done ? 'done' : ''}" data-e="${ei}" data-s="${si}">
    <div class="n">${si + 1}</div>
    <div class="unit"><input inputmode="decimal" enterkeyhint="next" data-f="weight" value="${esc(s.weight)}" placeholder="peso"><span>kg</span></div>
    <div class="unit"><input inputmode="numeric" pattern="[0-9]*" enterkeyhint="done" data-f="reps" value="${esc(s.reps)}" placeholder="${esc(s.ph || 'rip')}"><span>rip</span></div>
    <button class="chk" data-act="done" aria-label="Serie fatta">✓</button>
  </div>`;
}

function renderSession() {
  const d = state.draft;
  const ex = state.exercises;
  $view.innerHTML = `
    <div class="card"><div class="row"><div class="grow"><h3>${esc(d.workoutName)} · Settimana ${d.week}</h3>
      <div class="muted small">${fmtDate(d.date)}</div></div><span class="pill acc">in corso</span></div></div>
    ${d.entries.map((e, ei) => {
      const last = lastEntry(e.exId, d.id);
      const info = ex.get(e.exId) || {};
      return `<div class="card" data-card="${ei}">
        <div class="ex-head"><div class="ex-name">${esc(e.name)}</div>${e.prescr ? `<span class="pill acc">${esc(e.prescr)}</span>` : ''}</div>
        ${info.target ? `<div class="muted small">${esc(info.target)}</div>` : ''}
        <div class="last">${last ? `Ultima volta (${fmtDate(last.session.date)}): <b>${esc(setsText(last.entry.sets))}</b>` : 'Prima volta per questo esercizio'}</div>
        ${e.technique || e.notes ? `<div class="small">${e.technique ? `<span class="pill">${esc(e.technique)}</span> ` : ''}${e.notes ? `<span class="muted">${esc(e.notes)}</span>` : ''}</div>` : ''}
        <div class="sets"><div class="set-hdr"><span>#</span><span>Peso</span><span>Ripetizioni</span><span></span></div>
          ${e.sets.map((s, si) => setRowHTML(ei, si, s)).join('')}</div>
        <div class="row" style="margin-top:10px">
          <button class="btn sm" data-act="add" data-e="${ei}">+ Serie</button>
          <button class="btn sm" data-act="rm" data-e="${ei}" ${e.sets.length <= 1 ? 'disabled' : ''}>− Serie</button>
        </div>
        <details><summary>Note ed esecuzione</summary>
          <textarea class="field" data-act="note" data-e="${ei}" placeholder="Note su questo esercizio">${esc(e.note)}</textarea>
          ${info.execution ? `<p class="info">${esc(info.execution)}</p>` : ''}
          ${e.refText ? `<p class="muted small">Riferimento coach: ${esc(e.refText)}</p>` : ''}
        </details>
      </div>`;
    }).join('')}
    <div class="sticky-actions">
      <button class="btn danger" data-act="cancel">Annulla</button>
      <button class="btn primary grow" data-act="finish">Termina e salva</button>
    </div>`;

  $view.oninput = (ev) => {
    const t = ev.target;
    if (t.dataset.f) {
      const row = t.closest('.set-row');
      d.entries[+row.dataset.e].sets[+row.dataset.s][t.dataset.f] = t.value;
      saveDraftSoon();
    } else if (t.dataset.act === 'note') {
      d.entries[+t.dataset.e].note = t.value; saveDraftSoon();
    }
  };
  $view.onclick = async (ev) => {
    const b = ev.target.closest('button[data-act]');
    if (!b) return;
    const act = b.dataset.act;
    if (act === 'done') {
      const row = b.closest('.set-row');
      const s = d.entries[+row.dataset.e].sets[+row.dataset.s];
      s.done = !s.done;
      if (s.done && !s.reps && s.ph) { s.reps = s.ph; row.querySelector('[data-f=reps]').value = s.reps; }
      row.classList.toggle('done', s.done);
      saveDraftSoon();
    } else if (act === 'add' || act === 'rm') {
      const e = d.entries[+b.dataset.e];
      if (act === 'add') { const l = e.sets[e.sets.length - 1] || {}; e.sets.push({ weight: l.weight || '', reps: '', ph: l.ph || '', done: false }); }
      else if (e.sets.length > 1) e.sets.pop();
      saveDraftSoon();
      const y = window.scrollY; renderSession(); window.scrollTo(0, y);
    } else if (act === 'cancel') {
      if (confirm('Annullare questo allenamento? I dati inseriti andranno persi.')) {
        state.draft = null; await DB.delMeta('draft'); render();
      }
    } else if (act === 'finish') finishSession();
  };
}

async function finishSession() {
  const d = state.draft;
  const entries = d.entries.map((e) => ({
    exId: e.exId, name: e.name, prescr: e.prescr, note: e.note.trim(),
    sets: e.sets
      .map((s) => ({ reps: toNum(s.reps) ?? (s.done ? toNum(s.ph) : null), weight: toNum(s.weight) }))
      .filter((s) => s.reps > 0),
  })).filter((e) => e.sets.length);
  if (!entries.length) {
    if (!confirm('Non hai inserito nessuna serie. Chiudere senza salvare?')) return;
  } else {
    const session = { id: d.id, date: d.date, program: d.program, workoutId: d.workoutId, workoutName: d.workoutName, week: d.week,
      durationMin: Math.round((Date.now() - d.startedAt) / 60000), note: '', entries };
    await DB.put('sessions', session);
    state.sessions.push(session); state.sessions.sort(byDateDesc);
    toast('Allenamento salvato 💪');
  }
  state.draft = null; await DB.delMeta('draft');
  state.openSession = d.id;
  go(entries.length ? 'history' : 'train');
}

// ---------- PROGRESSI ----------
function renderProgress() {
  const withHist = new Map();
  for (const s of state.sessions) for (const e of s.entries) if (!withHist.has(e.exId)) withHist.set(e.exId, e.name);
  if (!withHist.size) {
    $view.innerHTML = `<div class="empty"><div class="big">📈</div><p>Ancora nessun dato. Registra un allenamento o importa lo storico.</p></div>`;
    return;
  }
  const list = [...withHist].sort((a, b) => a[1].localeCompare(b[1], 'it'));
  if (!withHist.has(state.progressEx)) state.progressEx = list[0][0];
  const id = state.progressEx;
  const rows = state.sessions.filter((s) => s.entries.some((e) => e.exId === id))
    .map((s) => ({ s, e: s.entries.find((x) => x.exId === id) })).reverse(); // dal più vecchio
  const maxPts = rows.map(({ s, e }) => ({ x: new Date(s.date + 'T12:00:00'), y: entryMax(e) })).filter((p) => Number.isFinite(p.y));
  const volPts = rows.map(({ s, e }) => ({ x: new Date(s.date + 'T12:00:00'), y: entryVolume(e) })).filter((p) => p.y > 0);
  const best = maxPts.length ? Math.max(...maxPts.map((p) => p.y)) : null;
  const lastVol = volPts.length ? volPts[volPts.length - 1].y : null;

  $view.innerHTML = `
    <label class="lbl">Esercizio</label>
    <select class="field" data-act="ex">${list.map(([k, n]) => `<option value="${esc(k)}" ${k === id ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select>
    <div style="height:12px"></div>
    <div class="stats">
      <div class="stat"><div class="v">${fmtKg(best)}</div><div class="k">record kg</div></div>
      <div class="stat"><div class="v">${rows.length}</div><div class="k">sessioni</div></div>
      <div class="stat"><div class="v">${lastVol != null ? fmtKg(lastVol) : '–'}</div><div class="k">ultimo volume</div></div>
    </div>
    <h2>Peso massimo (kg)</h2>
    <div class="card"><div class="chart-wrap"><canvas id="cMax"></canvas></div></div>
    <h2>Volume (kg × ripetizioni)</h2>
    <div class="card"><div class="chart-wrap"><canvas id="cVol"></canvas></div></div>
    <h2>Sessioni</h2>
    <div class="card"><table class="tbl"><thead><tr><th>Data</th><th>Serie</th><th class="r">Max</th><th class="r">Vol.</th></tr></thead><tbody>
      ${[...rows].reverse().map(({ s, e }) => `<tr><td>${new Date(s.date + 'T12:00:00').toLocaleDateString('it-IT', { day: '2-digit', month: '2-digit', year: '2-digit' })}</td>
        <td class="small">${esc(setsText(e.sets))}</td><td class="r">${fmtKg(Number.isFinite(entryMax(e)) ? entryMax(e) : null)}</td><td class="r">${fmtKg(entryVolume(e) || null)}</td></tr>`).join('')}
    </tbody></table></div>`;
  $view.querySelector('[data-act=ex]').onchange = (e) => { state.progressEx = e.target.value; renderProgress(); };
  requestAnimationFrame(() => {
    drawLineChart(document.getElementById('cMax'), maxPts, { color: '#ff7a1a', unit: ' kg' });
    drawLineChart(document.getElementById('cVol'), volPts, { color: '#4aa8ff' });
  });
}
window.addEventListener('resize', () => { if (state.tab === 'progress') renderProgress(); });

// ---------- STORICO ----------
function renderHistory() {
  if (!state.sessions.length) {
    $view.innerHTML = `<div class="empty"><div class="big">🗓️</div><p>Nessun allenamento registrato.</p></div>`;
    return;
  }
  $view.innerHTML = state.sessions.map((s) => {
    const vol = s.entries.reduce((v, e) => v + entryVolume(e), 0);
    const open = state.openSession === s.id;
    return `<div class="card">
      <button class="sess-sum" data-open="${esc(s.id)}">
        <div><b>${esc(s.workoutName)}</b>${s.week ? ` <span class="muted">· sett. ${s.week}</span>` : ''}
          <div class="muted small">${fmtDate(s.date)} · ${s.entries.length} esercizi${vol ? ` · ${fmtKg(vol)} kg vol.` : ''}${s.imported ? ' · da Excel' : ''}</div></div>
        <span class="chev muted">${open ? '▾' : '▸'}</span></button>
      ${open ? `<div class="sess-detail">
        ${s.entries.map((e) => `<div class="ex"><b>${esc(e.name)}</b>${e.prescr ? ` <span class="pill">${esc(e.prescr)}</span>` : ''}
          <div class="sets-txt">${esc(setsText(e.sets))}${e.note ? ` — ${esc(e.note)}` : ''}</div></div>`).join('')}
        ${s.program ? `<p class="muted small">${esc(s.program)}${s.durationMin ? ` · ${s.durationMin} min` : ''}</p>` : ''}
        <button class="btn sm danger" data-del="${esc(s.id)}">Elimina sessione</button>
      </div>` : ''}
    </div>`;
  }).join('');
  $view.onclick = async (ev) => {
    const o = ev.target.closest('[data-open]');
    const del = ev.target.closest('[data-del]');
    if (del) {
      if (!confirm('Eliminare definitivamente questa sessione?')) return;
      await DB.del('sessions', del.dataset.del);
      state.sessions = state.sessions.filter((s) => s.id !== del.dataset.del);
      toast('Sessione eliminata'); renderHistory();
    } else if (o) {
      state.openSession = state.openSession === o.dataset.open ? null : o.dataset.open;
      renderHistory();
    }
  };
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
    <div class="card stack">
      <h3>Programma attivo</h3>
      <div>${state.program ? esc(state.program) : '<span class="muted">nessuno</span>'}</div>
      <div class="muted small">${state.workouts.length} schede · ${state.exercises.size} esercizi · ${state.sessions.length} sessioni salvate</div>
    </div>

    <h2>Importa da Excel</h2>
    <div class="card stack">
      <p class="small muted">Carica il programma del coach (foglio ALLENAMENTO con i blocchi GIORNO 1, 2, …) oppure un backup esportato da questa app.
      Un nuovo programma sostituisce le schede ma mantiene esercizi e storico.</p>
      <label class="btn primary block">Scegli file Excel<input type="file" accept=".xlsx,.xls,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden data-act="file"></label>
      ${state.drive ? driveHTML() : '<button class="btn block" data-act="drive-open">Apri da Google Drive</button>'}
      ${p ? previewHTML(p) : ''}
    </div>

    <h2>Backup</h2>
    <div class="card stack">
      <p class="small muted">Esporta tutto (schede, esercizi, storico) in un file Excel. Fallo ogni tanto e salvalo su File/iCloud: i dati restano solo su questo telefono.</p>
      <button class="btn block" data-act="export">Esporta in Excel</button>
      <div class="muted small" id="persist"></div>
    </div>

    <h2>Excel del coach</h2>
    <div class="card stack">${coachHTML()}</div>

    <h2>Zona pericolosa</h2>
    <div class="card"><button class="btn danger block" data-act="wipe">Cancella tutti i dati</button></div>
    <p class="muted small" style="text-align:center;margin-top:18px">Palestra PWA · dati salvati in locale (IndexedDB)</p>`;

  $view.querySelector('[data-act=file]').onchange = onFile;
  $view.querySelector('[data-act=export]').onclick = exportBackup;
  $view.querySelector('[data-act=wipe]').onclick = wipeAll;
  bindDrive();
  const ce = $view.querySelector('[data-act=coach-export]');
  if (ce) ce.onclick = exportCoach;
  if (p) {
    $view.querySelector('[data-act=confirm]').onclick = applyImport;
    $view.querySelector('[data-act=discard]').onclick = () => { state.pending = null; renderData(); };
    const d = $view.querySelector('[data-act=w1]');
    if (d) d.onchange = (e) => (p.week1 = e.target.value);
    const h = $view.querySelector('[data-act=hist]');
    if (h) h.onchange = (e) => (p.withHistory = e.target.checked);
  }
  showPersist();
}

function coachHTML() {
  const c = state.coach;
  if (!c) {
    return `<p class="small muted">Importa il programma del coach (Importa da Excel, qui sopra) per poter riscrivere
      le ripetizioni nello stesso file, nelle colonne dopo la Settimana 4.</p>`;
  }
  const cells = Coach.plan(c, state.workouts, state.sessions);
  const weeks = [...new Set(cells.map((x) => x.week))].sort((a, b) => a - b);
  const cols = [...new Set(cells.map((x) => Coach.colName(x.c)))].sort();
  return `<p class="small muted">Scrive le ripetizioni registrate nell'app dentro <b>${esc(c.name)}</b>, nella colonna della settimana
    (settimana 1 = colonna ${Coach.colName(Object.values(c.layout.workouts)[0]?.logCol0 ?? 10)}, poi una colonna a destra per ogni settimana).
    Il resto del file resta com'è.</p>
    <div class="small">${cells.length
      ? `${cells.length} celle da scrivere · settimana ${weeks.join(', ')} · colonne ${cols.join(', ')}`
      : '<span class="muted">Ancora nessun allenamento registrato nell\'app per questo programma.</span>'}</div>
    <button class="btn block" data-act="coach-export" ${cells.length ? '' : 'disabled'}>Esporta nell'Excel del coach</button>`;
}

// Le settimane già registrate nell'app (e magari riesportate nel file del coach) non vanno duplicate.
function newImported(sessions) {
  const key = (s) => `${s.program}|${s.workoutId}|${s.week}`;
  const recorded = new Set(state.sessions.filter((s) => !s.imported).map(key));
  return sessions.filter((s) => !recorded.has(key(s)));
}

function previewHTML(p) {
  const r = p.result;
  if (r.kind === 'backup') {
    return `<div class="card" style="background:var(--surface2)"><b>Backup dell'app</b>
      <div class="small muted">${r.workouts.length} schede · ${r.exercises.length} esercizi · ${r.sessions.length} sessioni</div>
      <p class="small" style="color:var(--danger)">Il ripristino sostituisce tutti i dati attuali.</p>
      <div class="row"><button class="btn" data-act="discard">Annulla</button><button class="btn primary grow" data-act="confirm">Ripristina</button></div></div>`;
  }
  return `<div class="card stack" style="background:var(--surface2)">
    <div><b>${esc(r.program)}</b><div class="small muted">${p.fileName}</div></div>
    <div class="small">${r.workouts.map((w) => `${esc(w.name)}: ${w.items.length} esercizi`).join('<br>')}</div>
    ${newImported(r.sessions).length ? `
      <label class="row small"><input type="checkbox" data-act="hist" ${p.withHistory ? 'checked' : ''} style="width:22px;height:22px">
        Importa anche le ripetizioni già annotate (${newImported(r.sessions).length} sessioni${r.sessions.length > newImported(r.sessions).length
          ? `; ${r.sessions.length - newImported(r.sessions).length} già registrate nell'app, saltate` : ''})</label>
      <div><label class="lbl">Lunedì della settimana 1 (serve a datare lo storico)</label>
      <input type="date" class="field" data-act="w1" value="${p.week1}"></div>` : ''}
    <div class="row"><button class="btn" data-act="discard">Annulla</button><button class="btn primary grow" data-act="confirm">Importa</button></div>
  </div>`;
}

async function onFile(ev) {
  const file = ev.target.files[0];
  if (file) await loadFile(file);
}

async function loadFile(file) {
  try {
    const result = await Excel.read(file);
    state.pending = { result, fileName: file.name, withHistory: true, week1: mondayWeeksAgo(result.logWeeks || 2) };
  } catch (e) {
    console.error(e);
    alert('Non riesco a leggere il file: ' + e.message);
    state.pending = null;
  }
  renderData();
}

async function applyImport() {
  const { result: r, withHistory, week1 } = state.pending;
  if (r.kind === 'backup') {
    if (!confirm('Sostituire tutti i dati con quelli del backup?')) return;
    await DB.run(['exercises', 'workouts', 'sessions', 'meta'], (t) => {
      ['exercises', 'workouts', 'sessions', 'meta'].forEach((n) => t.objectStore(n).clear());
      r.exercises.forEach((e) => t.objectStore('exercises').put(e));
      r.workouts.forEach((w) => t.objectStore('workouts').put(w));
      r.sessions.forEach((s) => t.objectStore('sessions').put(s));
      t.objectStore('meta').put({ key: 'program', value: r.program });
      if (state.coach && state.coach.program === r.program) t.objectStore('meta').put({ key: 'coachFile', value: state.coach });
    });
  } else {
    const sessions = withHistory ? Excel.assignDates(structuredClone(newImported(r.sessions)), week1) : [];
    await DB.run(['exercises', 'workouts', 'sessions', 'meta'], (t) => {
      const exStore = t.objectStore('exercises');
      r.exercises.forEach((e) => {
        const old = state.exercises.get(e.id) || {};
        exStore.put({ ...old, ...Object.fromEntries(Object.entries(e).filter(([, v]) => v !== '')) });
      });
      t.objectStore('workouts').clear();
      r.workouts.forEach((w) => t.objectStore('workouts').put(w));
      sessions.forEach((s) => t.objectStore('sessions').put(s));
      t.objectStore('meta').put({ key: 'program', value: r.program });
      t.objectStore('meta').put({ key: 'coachFile', value: { name: state.pending.fileName, program: r.program, data: r.original, layout: r.layout, importedAt: Date.now() } });
    });
  }
  if (navigator.storage?.persist) navigator.storage.persist().catch(() => {});
  state.pending = null;
  await loadAll();
  toast('Import completato ✅');
  renderData();
}

async function exportBackup() {
  const buf = Excel.buildBackup({
    program: state.program, exercises: [...state.exercises.values()], workouts: state.workouts, sessions: state.sessions,
  });
  await shareFile(buf, `palestra-backup-${todayISO()}.xlsx`);
}

async function exportCoach() {
  const c = state.coach;
  const cells = Coach.plan(c, state.workouts, state.sessions);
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
  if (!confirm('Cancellare TUTTI i dati (schede, esercizi, storico)? Non si può annullare.')) return;
  if (!confirm('Sicuro? Hai fatto un backup?')) return;
  await DB.run(['exercises', 'workouts', 'sessions', 'meta'], (t) => ['exercises', 'workouts', 'sessions', 'meta'].forEach((n) => t.objectStore(n).clear()));
  await loadAll(); toast('Dati cancellati'); renderData();
}

async function showPersist() {
  const el = document.getElementById('persist');
  if (!el || !navigator.storage?.persisted) return;
  const ok = await navigator.storage.persisted();
  el.textContent = ok ? 'Archivio persistente attivo.' : 'Suggerimento: aggiungi l\'app alla schermata Home per evitare che iOS cancelli i dati.';
}

// ---------- GOOGLE DRIVE ----------
const README_DRIVE = 'https://github.com/gmastrantonio/palestra#import-da-google-drive';

function driveHTML() {
  const d = state.drive;
  const head = `<div class="row"><b class="grow">Google Drive</b><button class="btn sm" data-act="drive-close">Chiudi</button></div>`;
  if (!Drive.clientId()) {
    return `<div class="card stack" style="background:var(--surface2)">${head}
      <p class="small muted">Per collegare Google Drive serve l'<b>ID client</b> creato su Google Cloud
        (<a href="${README_DRIVE}" target="_blank" rel="noopener">guida passo passo</a>). Incollalo qui: resta salvato su questo telefono.</p>
      <input class="field" data-act="drive-cid" placeholder="123456-abc.apps.googleusercontent.com" autocomplete="off" autocapitalize="off" spellcheck="false">
      <button class="btn primary block" data-act="drive-save">Salva ID client</button></div>`;
  }
  if (!Drive.token()) {
    return `<div class="card stack" style="background:var(--surface2)">${head}
      <p class="small muted">Accedi con il tuo account Google: l'app potrà solo <b>leggere</b> i file del Drive, e l'accesso dura un'ora.
        Se Google mostra "App non verificata", tocca <i>Avanzate</i> → <i>Vai a Palestra</i>.</p>
      ${d.error ? `<p class="small" style="color:var(--danger)">${esc(d.error)}</p>` : ''}
      <button class="btn primary block" data-act="drive-login">Accedi a Google</button>
      <button class="btn sm" data-act="drive-reset">Cambia ID client</button></div>`;
  }
  return `<div class="card stack" style="background:var(--surface2)">${head}
    <input class="field" type="search" data-act="drive-search" placeholder="Cerca per nome (es. PROGRAMMA)" value="${esc(d.search || '')}" enterkeyhint="search">
    <div data-drive-list>${driveListHTML()}</div>
    <div class="row"><span class="muted small grow">Excel e Fogli Google, dal più recente</span><button class="btn sm" data-act="drive-logout">Esci</button></div></div>`;
}

function driveListHTML() {
  const d = state.drive;
  if (d.error) return `<p class="small" style="color:var(--danger)">${esc(d.error)}</p><button class="btn sm" data-act="drive-retry">Riprova</button>`;
  if (d.loading && !d.files) return '<p class="muted small">Caricamento…</p>';
  if (!d.files?.length) return `<p class="muted small">Nessun file Excel${d.search ? ' con questo nome' : ''}.</p>`;
  return `<div class="big-list">${d.files.map((f) => `<button class="big-choice" data-drive-file="${esc(f.id)}" ${d.busy ? 'disabled' : ''}>
      <div><div class="name" style="font-size:16px">${esc(f.name)}</div>
      <div class="muted small">${f.mimeType === Drive.SHEET_MIME ? 'Foglio Google · ' : ''}modificato ${new Date(f.modifiedTime).toLocaleDateString('it-IT')}</div></div>
      <span class="chev">${d.busy === f.id ? '…' : '›'}</span></button>`).join('')}</div>`;
}

async function driveRefresh() {
  const d = state.drive;
  if (!d || !Drive.token()) return;
  d.loading = true; d.error = '';
  const search = d.search || '';
  try {
    const files = await Drive.list(search);
    if (state.drive !== d || (d.search || '') !== search) return; // nel frattempo è cambiata la ricerca
    d.files = files;
  } catch (e) {
    if (e.auth) { d.error = 'Accesso scaduto: accedi di nuovo.'; d.files = null; }
    else d.error = e.message;
  }
  d.loading = false;
  if (state.tab !== 'data' || state.drive !== d) return;
  if (!Drive.token()) return renderData();
  const box = $view.querySelector('[data-drive-list]');
  if (box) box.innerHTML = driveListHTML(); else renderData();
}

async function driveOpenFile(id) {
  const d = state.drive;
  const f = d.files.find((x) => x.id === id);
  d.busy = id; $view.querySelector('[data-drive-list]').innerHTML = driveListHTML();
  try {
    const file = await Drive.download(f);
    state.drive = null;
    await loadFile(file); // mostra l'anteprima dell'import, come per i file del telefono
  } catch (e) {
    d.busy = null;
    if (e.auth) { d.error = 'Accesso scaduto: accedi di nuovo.'; return renderData(); }
    alert('Non riesco a scaricare il file: ' + e.message);
    $view.querySelector('[data-drive-list]').innerHTML = driveListHTML();
  }
}

function bindDrive() {
  const on = (act, fn) => { const el = $view.querySelector(`[data-act=${act}]`); if (el) el.onclick = fn; };
  on('drive-open', () => { state.drive = {}; renderData(); driveRefresh(); });
  on('drive-close', () => { state.drive = null; renderData(); });
  on('drive-save', () => {
    const v = $view.querySelector('[data-act=drive-cid]').value.trim();
    if (!/\.apps\.googleusercontent\.com$/.test(v)) return alert("L'ID client finisce con .apps.googleusercontent.com");
    Drive.setClientId(v); renderData();
  });
  on('drive-reset', () => { if (confirm("Cancellare l'ID client salvato?")) { Drive.setClientId(''); Drive.signOut(); renderData(); } });
  on('drive-login', () => {
    if (!navigator.onLine) return alert('Serve la connessione a internet.');
    Drive.signIn();
  });
  on('drive-logout', () => { Drive.signOut(); state.drive = {}; renderData(); });
  on('drive-retry', () => { state.drive.error = ''; renderData(); driveRefresh(); });
  const search = $view.querySelector('[data-act=drive-search]');
  if (search) {
    search.oninput = () => {
      state.drive.search = search.value;
      clearTimeout(bindDrive._t); bindDrive._t = setTimeout(driveRefresh, 350);
    };
  }
  const list = $view.querySelector('[data-drive-list]');
  if (list) list.onclick = (ev) => { const b = ev.target.closest('[data-drive-file]'); if (b && !state.drive.busy) driveOpenFile(b.dataset.driveFile); };
}

// ---------- avvio ----------
(async function init() {
  await DB.open();
  await loadAll();
  const back = Drive.handleRedirect(); // ritorno dall'accesso a Google
  if (back) {
    state.drive = back.error ? { error: back.error } : {};
    go('data');
    if (back.ok) driveRefresh();
  } else render();
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(console.error);
})();
