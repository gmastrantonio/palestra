// Import/export Excel con SheetJS.
// Riconosce due formati:
//  1. "coach": il programma del preparatore (foglio ALLENAMENTO con blocchi GIORNO N)
//  2. "backup": il file esportato da questa app (fogli Esercizi / Schede / Storico)
const Excel = (() => {
  const clean = (v) => String(v ?? '').replace(/\s+/g, ' ').trim();
  const norm = (name) => clean(name).toUpperCase();
  const exId = (name) => 'ex_' + norm(name).replace(/[^A-Z0-9]+/g, '_').replace(/^_|_$/g, '');
  const num = (s) => parseFloat(String(s).replace(',', '.'));

  // "3x8-10 60kg" -> { sets: 3, reps: "8-10", weight: 60 }
  function parsePrescr(text) {
    const s = clean(text);
    const m = s.match(/(\d+)\s*[xX]\s*(\d+(?:\s*[-–]\s*\d+)?'?(?:\s*\+\s*(?:max|\d+(?:-\d+)?))?)/i);
    const w = s.match(/(\d+(?:[.,]\d+)?)\s*kg/i);
    return { text: s, sets: m ? +m[1] : null, reps: m ? m[2].replace(/\s+/g, '') : '', weight: w ? num(w[1]) : null };
  }

  // Peso di riferimento dalla colonna A ("45kg --> 47kg", "35kg - manubri 28kg", "Manubri 16kg").
  function refWeight(text, exName) {
    const s = clean(text);
    if (/MANUBRI/i.test(exName)) {
      const m = s.match(/manubri\s*(?:da\s*)?(\d+(?:[.,]\d+)?)\s*kg/i);
      if (m) return num(m[1]);
    }
    const m = s.match(/(\d+(?:[.,]\d+)?)\s*kg/i);
    return m ? num(m[1]) : null;
  }

  // Ripetizioni annotate: "10- 10-10", "15(10)- 15(10)-15(8)", "26kg 5 22kg 5-4", "Sdraiato 45kg 12- 10-6"
  function parseLog(text, defaultWeight) {
    const s = clean(text);
    if (!s || !/\d/.test(s)) return null;
    const sets = [];
    let weight = defaultWeight;
    const re = /(\d+(?:[.,]\d+)?)\s*kg|(\d+)(?:\s*\((\d+)\))?/gi;
    let m;
    while ((m = re.exec(s))) {
      if (m[1]) { weight = num(m[1]); continue; }
      const set = { reps: +m[2], weight: weight ?? null };
      if (m[3]) set.note = '+' + m[3];
      sets.push(set);
    }
    const words = s.replace(re, ' ').replace(/[-()+,]/g, ' ').replace(/\s+/g, ' ').trim();
    return { sets, note: words, raw: s };
  }

  function programNameFrom(fileName) {
    const m = fileName.match(/PROGRAMMA\s*N?°?\s*\d+/i);
    return m ? clean(m[0]).toUpperCase() : fileName.replace(/\.[^.]+$/, '');
  }

  function parseCoach(wb, fileName) {
    const sheetName = wb.SheetNames.find((n) => /ALLENAMENTO/i.test(n)) || wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
    // posizione delle celle nel foglio originale, per riscriverci le ripetizioni (export nel file del coach)
    const origin = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    const layout = { sheet: sheetName, workouts: {} };
    const program = programNameFrom(fileName);
    const exercises = new Map();
    const workouts = [];
    const sessions = [];
    let maxLogs = 0;

    for (let r = 0; r < rows.length; r++) {
      const day = clean(rows[r][0]).match(/^GIORNO\s*(\d+)/i);
      if (!day) continue;
      const hdr = rows[r].map((v) => norm(v));
      const find = (re) => hdr.findIndex((h) => re.test(h));
      const cEx = find(/^ESER/);
      const cTarget = find(/^TARGET/);
      const cExec = find(/^ESECUZIONE/);
      const cTech = find(/^TECNICA/);
      const cNote = find(/^NOTE/);
      const weekCols = hdr.map((h, i) => (/^SETTIMANA\s*\d+/.test(h) ? i : -1)).filter((i) => i >= 0);
      const lastWeek = Math.max(...weekCols, cEx);

      // righe esercizio: contigue sotto l'intestazione finché la colonna ESERCIZIO è piena
      const exRows = [];
      const exRowIdx = [];
      for (let i = r + 1; i < rows.length && clean(rows[i][cEx]); i++) { exRows.push(rows[i]); exRowIdx.push(origin.s.r + i); }

      // colonne dopo l'ultima settimana con numeri = ripetizioni effettivamente fatte
      const width = Math.max(...exRows.map((x) => x.length), 0);
      // la posizione conta: colonna lastWeek+1 = settimana 1, +2 = settimana 2, ... anche se una è vuota
      let lastLog = lastWeek;
      for (let c = lastWeek + 1; c < width; c++) {
        if (exRows.some((x) => /\d/.test(clean(x[c])))) lastLog = c;
      }
      const logCols = [];
      for (let c = lastWeek + 1; c <= lastLog; c++) logCols.push(c);
      maxLogs = Math.max(maxLogs, logCols.length);
      const dayNote = hdr.slice(lastWeek + 1).map((_, k) => clean(rows[r][lastWeek + 1 + k])).filter(Boolean).join(' · ');

      const dayN = +day[1];
      const workout = {
        id: 'w' + dayN, name: 'Giorno ' + dayN, order: dayN, program,
        note: dayNote, items: [],
      };
      const daySessions = logCols.map((c, k) => ({
        id: `imp_${program}_${dayN}_${k + 1}`.replace(/[^\w]+/g, '_'),
        program, workoutId: workout.id, workoutName: workout.name, week: k + 1,
        dayIndex: dayN, logIndex: k, imported: true, note: 'Importato da Excel', entries: [],
      }));

      for (const x of exRows) {
        const name = clean(x[cEx]);
        const id = exId(name);
        if (!exercises.has(id)) {
          exercises.set(id, {
            id, name,
            target: cTarget >= 0 ? clean(x[cTarget]) : '',
            execution: cExec >= 0 ? String(x[cExec] ?? '').trim() : '',
          });
        }
        const weeks = weekCols.map((c) => clean(x[c]));
        const ref = refWeight(x[0], name);
        workout.items.push({
          exId: id, name, weeks,
          technique: cTech >= 0 ? clean(x[cTech]) : '',
          notes: cNote >= 0 ? clean(x[cNote]) : '',
          refText: clean(x[0]), refWeight: ref,
        });
        logCols.forEach((c, k) => {
          const pr = parsePrescr(weeks[k]);
          const log = parseLog(x[c], pr.weight ?? ref);
          if (log && log.sets.length) {
            daySessions[k].entries.push({ exId: id, name, prescr: weeks[k] || '', sets: log.sets, note: log.note, raw: log.raw });
          }
        });
      }
      layout.workouts[workout.id] = {
        logCol0: origin.s.c + lastWeek + 1, // colonna della settimana 1 (K nel programma tipico)
        weeks: weekCols.length,
        rows: workout.items.map((it, k) => ({ exId: it.exId, row: exRowIdx[k] })),
      };
      workouts.push(workout);
      sessions.push(...daySessions.filter((s) => s.entries.length));
    }

    if (!workouts.length) throw new Error('Nessun blocco "GIORNO N" trovato nel file.');
    return { kind: 'coach', program, exercises: [...exercises.values()], workouts, sessions, logWeeks: maxLogs, layout };
  }

  // Date per lo storico importato: settimana k parte da week1Start + 7k giorni, giorno N = +N-1.
  function assignDates(sessions, week1Start) {
    const base = new Date(week1Start + 'T12:00:00');
    for (const s of sessions) {
      const d = new Date(base);
      d.setDate(d.getDate() + s.logIndex * 7 + (s.dayIndex - 1));
      s.date = d.toISOString().slice(0, 10);
      delete s.dayIndex; delete s.logIndex;
    }
    return sessions;
  }

  // ---------- Backup (formato dell'app) ----------
  const WEEKS_MAX = 8;

  function parseBackup(wb) {
    const sheet = (n) => XLSX.utils.sheet_to_json(wb.Sheets[n] || {}, { defval: '' });
    const info = Object.fromEntries(XLSX.utils.sheet_to_json(wb.Sheets.Info || {}, { header: 1 }).map((r) => [r[0], r[1]]));
    const exercises = sheet('Esercizi').map((r) => ({
      id: exId(r.Esercizio), name: clean(r.Esercizio), target: clean(r.Target), execution: String(r.Esecuzione || '').trim(),
    })).filter((e) => e.name);

    const wmap = new Map();
    for (const r of sheet('Schede')) {
      const key = clean(r.Scheda);
      if (!key) continue;
      if (!wmap.has(key)) {
        wmap.set(key, { id: clean(r['ID scheda']) || 'w' + (wmap.size + 1), name: key, order: wmap.size + 1, program: info.Programma || '', note: clean(r['Nota scheda']), items: [] });
      }
      const weeks = [];
      for (let k = 1; k <= WEEKS_MAX; k++) if (r['Settimana ' + k] !== undefined) weeks.push(clean(r['Settimana ' + k]));
      while (weeks.length && !weeks[weeks.length - 1]) weeks.pop();
      wmap.get(key).items.push({
        exId: exId(r.Esercizio), name: clean(r.Esercizio), weeks,
        technique: clean(r.Tecnica), notes: clean(r.Note),
        refText: clean(r['Peso riferimento']), refWeight: refWeight(r['Peso riferimento'], r.Esercizio),
      });
    }

    const smap = new Map();
    for (const r of sheet('Storico')) {
      const id = clean(r['ID sessione']) || `${r.Data}_${r.Scheda}`;
      if (!smap.has(id)) {
        smap.set(id, {
          id, date: toISODate(r.Data), program: clean(r.Programma), workoutId: '', workoutName: clean(r.Scheda),
          week: +r.Settimana || null, note: clean(r['Nota sessione']), imported: /imp_/.test(id), entries: [],
        });
      }
      const s = smap.get(id);
      const eid = exId(r.Esercizio);
      let e = s.entries.find((x) => x.exId === eid);
      if (!e) { e = { exId: eid, name: clean(r.Esercizio), prescr: clean(r.Prescrizione), sets: [], note: clean(r['Nota esercizio']) }; s.entries.push(e); }
      const w = r['Peso (kg)'];
      const set = { reps: +r.Ripetizioni || 0, weight: w === '' ? null : num(w) };
      if (clean(r['Nota serie'])) set.note = clean(r['Nota serie']);
      e.sets.push(set);
    }
    for (const s of smap.values()) {
      const w = [...wmap.values()].find((x) => x.name === s.workoutName);
      if (w) s.workoutId = w.id;
    }
    return { kind: 'backup', program: info.Programma || '', exercises, workouts: [...wmap.values()], sessions: [...smap.values()] };
  }

  function toISODate(v) {
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    const s = clean(v);
    let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return m[0];
    m = s.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{2,4})$/);
    if (m) return `${m[3].length === 2 ? '20' + m[3] : m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    if (typeof v === 'number') return new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10);
    return s;
  }

  async function read(file) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array', cellDates: false });
    if (wb.SheetNames.includes('Storico') && wb.SheetNames.includes('Schede')) return parseBackup(wb);
    const r = parseCoach(wb, file.name || 'Programma');
    r.original = new Uint8Array(buf); // copia del file, per l'export nello stesso Excel
    return r;
  }

  function buildBackup({ program, exercises, workouts, sessions }) {
    const wb = XLSX.utils.book_new();
    const add = (name, rows, cols) => {
      const ws = XLSX.utils.json_to_sheet(rows, cols ? { header: cols } : undefined);
      if (cols) ws['!cols'] = cols.map((c) => ({ wch: Math.max(10, Math.min(40, c.length + 4)) }));
      XLSX.utils.book_append_sheet(wb, ws, name);
    };
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
      ['App', 'Palestra PWA'], ['Programma', program || ''], ['Esportato', new Date().toISOString()],
      ['Sessioni', sessions.length], ['Esercizi', exercises.length],
    ]), 'Info');

    const nWeeks = Math.max(4, ...workouts.flatMap((w) => w.items.map((i) => i.weeks.length)));
    const weekCols = Array.from({ length: nWeeks }, (_, k) => 'Settimana ' + (k + 1));
    add('Esercizi', exercises.map((e) => ({ Esercizio: e.name, Target: e.target, Esecuzione: e.execution })), ['Esercizio', 'Target', 'Esecuzione']);
    add('Schede', [...workouts].sort((a, b) => a.order - b.order).flatMap((w) => w.items.map((it, i) => {
      const row = { 'ID scheda': w.id, Scheda: w.name, Ordine: i + 1, Esercizio: it.name };
      weekCols.forEach((c, k) => (row[c] = it.weeks[k] || ''));
      return Object.assign(row, { Tecnica: it.technique, Note: it.notes, 'Peso riferimento': it.refText, 'Nota scheda': w.note || '' });
    })), ['ID scheda', 'Scheda', 'Ordine', 'Esercizio', ...weekCols, 'Tecnica', 'Note', 'Peso riferimento', 'Nota scheda']);

    const hist = [];
    for (const s of [...sessions].sort((a, b) => a.date.localeCompare(b.date))) {
      for (const e of s.entries) {
        e.sets.forEach((st, i) => hist.push({
          Data: s.date, Programma: s.program || '', Scheda: s.workoutName, Settimana: s.week || '',
          Esercizio: e.name, Prescrizione: e.prescr || '', Serie: i + 1, Ripetizioni: st.reps,
          'Peso (kg)': st.weight ?? '', 'Nota serie': st.note || '', 'Nota esercizio': e.note || '',
          'Nota sessione': s.note || '', 'ID sessione': s.id,
        }));
      }
    }
    add('Storico', hist, ['Data', 'Programma', 'Scheda', 'Settimana', 'Esercizio', 'Prescrizione', 'Serie', 'Ripetizioni', 'Peso (kg)', 'Nota serie', 'Nota esercizio', 'Nota sessione', 'ID sessione']);
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  }

  return { read, assignDates, buildBackup, parsePrescr, parseLog, exId, clean };
})();
