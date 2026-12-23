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
    const m = s.match(/(\d+)\s*[xX]\s*(\d+(?:\s*[-–/÷]\s*\d+)?'?(?:\s*\+\s*(?:max|\d+(?:-\d+)?))?)/i);
    const w = s.match(/(\d+(?:[.,]\d+)?)\s*kg/i);
    // seconda parte di superserie e stripping: "3x15(12)" oppure "3x15+12"
    const b = s.match(/[xX]\s*\d+(?:\s*[-–/÷]\s*\d+)?\s*(?:\(\s*(\d+(?:\s*[-–/÷+]\s*\d+)*)\s*\)|\+\s*(\d+(?:\s*[-+]\s*\d+)*))/);
    const repsB = b ? (b[1] || b[2]).replace(/\s+/g, '').replace(/[–/÷]/g, '-') : '';
    return { repsB, paren: !!(b && b[1]), text: s, sets: m ? +m[1] : null, reps: m ? m[2].replace(/\s+/g, '').replace(/[–/÷]/g, '-') : '', weight: w ? num(w[1]) : null };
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

  // "12" -> { reps: 12 }, "4-3" -> { reps: 4, more: [3] }
  function partB(text, weight) {
    const [first, ...more] = String(text).match(/\d+/g).map(Number);
    return { reps: first, weight, ...(more.length ? { more } : {}) };
  }

  // Ripetizioni annotate: "10- 10-10", "15(10)- 15(10)-15(8)", "26kg 5 22kg 5-4", "Sdraiato 45kg 12- 10-6"
  // restPause: anche "10+4+3" è una serie sola
  // Pesi: se la cella finisce con un peso ("5x5 82,5kg", "1 100kg 4-3 60kg") ognuno vale per le serie
  // scritte prima, altrimenti per quelle dopo ("26kg 5 22kg 5-4"). "5x5" = 5 serie da 5, "4x60kg" = 4 ripetizioni a 60.
  // Senza peso nella cella si usa defaultWeight e la serie è segnata est (peso stimato).
  function parseLog(text, defaultWeight, restPause = false) {
    const s = clean(text);
    if (!s || !/\d/.test(s)) return null;
    const N = '\\d+(?:[.,]\\d+)?', P = '(?:\\s*\\(\\s*(\\d+(?:\\s*[-+]\\s*\\d+)*)\\s*\\))?';
    const re = new RegExp([
      `(\\d+)\\s*(?:[x×@]|con\\b)\\s*(?:(${N})\\s*kg|(\\d+[.,]\\d+))`, // 1-3: ripetizioni x peso
      `(${N})\\s*kg`, // 4: peso
      `(\\d+)\\s*[x×]\\s*(\\d+(?:\\s*-\\s*\\d+(?!\\d|[.,]\\d|\\s*(?:[x×(]|kg)))*)${P}`, // 5-7: serie x ripetizioni
      restPause ? '(\\d+)((?:\\s*\\+\\s*\\d+(?!\\d|[.,]\\d|\\s*kg))+)' : '(\\d+)(?!)()', // 8-9: 10+4+3
      `(\\d+)${P}`, // 10-11: ripetizioni
    ].join('|'), 'gi');
    const tokens = []; // { w } oppure { sets, w? }
    for (const m of s.matchAll(re)) {
      const set = (reps, b) => ({ reps: +reps, ...(b ? { b: partB(b, null) } : {}) }); // 15(12): il secondo peso nel file non c'è
      if (m[1]) tokens.push({ sets: [set(m[1])], w: num(m[2] || m[3]) });
      else if (m[4]) tokens.push({ w: num(m[4]) });
      else if (m[5]) {
        const n = +m[5], list = m[6].match(/\d+/g);
        if (list.length === 1 && +list[0] > 30) tokens.push({ sets: [set(n)], w: +list[0] }); // "1x100": è un peso
        else tokens.push({ sets: list.length === n ? list.map((r) => set(r, m[7]))
          : [...Array(Math.min(n, 30))].map(() => set(list[0], m[7])).concat(list.slice(1).map((r) => set(r))) });
      } else if (m[8]) tokens.push({ sets: [set(m[8], m[9])] });
      else tokens.push({ sets: [set(m[10], m[11])] });
    }
    const last = tokens[tokens.length - 1];
    if (last && !last.sets) tokens.reverse(); // pesi dopo le ripetizioni: si legge dal fondo
    const post = last && !last.sets;
    let weight = null;
    for (const t of tokens) {
      if (!t.sets) { weight = t.w; continue; }
      const w = t.w ?? weight;
      for (const x of t.sets) {
        x.weight = w ?? defaultWeight ?? null;
        if (w == null && x.weight != null) x.est = true;
      }
    }
    if (post) tokens.reverse();
    const words = s.replace(re, ' ').replace(/[-()+,;:]/g, ' ').replace(/(^|\s)[x×](?=\s|$)/gi, ' ').replace(/\s+/g, ' ').trim();
    return { sets: tokens.flatMap((t) => t.sets || []), note: words, raw: s };
  }

  // "PROGRAMMA N°15" -> 15 (null se il nome non contiene un numero)
  function programNumber(name) {
    const m = String(name || '').match(/(\d+)/);
    return m ? +m[1] : null;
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
    let maxWeeks = 0;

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
      maxWeeks = Math.max(maxWeeks, weekCols.length);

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
          const log = parseLog(x[c], pr.weight ?? ref, Combo.guess(workout.items[workout.items.length - 1]) === 'rest');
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
    return { kind: 'coach', program, number: programNumber(program), weeks: maxWeeks || 4, exercises: [...exercises.values()], workouts, sessions, logWeeks: maxLogs, layout };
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

  const comboId = (label) => Object.keys(Combo.LABELS).find((k) => Combo.LABELS[k] === clean(label));

  function parseBackup(wb) {
    const sheet = (n) => XLSX.utils.sheet_to_json(wb.Sheets[n] || {}, { defval: '' });
    const info = Object.fromEntries(XLSX.utils.sheet_to_json(wb.Sheets.Info || {}, { header: 1 }).map((r) => [r[0], r[1]]));
    const exercises = sheet('Esercizi').map((r) => ({
      id: exId(r.Esercizio), name: clean(r.Esercizio), target: clean(r.Target), execution: String(r.Esecuzione || '').trim(),
      ...(/^s/i.test(clean(r.Bilanciere)) ? { barbell: true } : /^n/i.test(clean(r.Bilanciere)) ? { barbell: false } : {}),
      ...(r['Peso bilanciere (kg)'] !== '' && Number.isFinite(num(r['Peso bilanciere (kg)'])) ? { barWeight: num(r['Peso bilanciere (kg)']) } : {}),
      ...(comboId(r.Tipo) ? { combo: comboId(r.Tipo) } : {}),
    })).filter((e) => e.name);

    // Programmi (backup recenti); i backup della prima versione hanno un solo programma, in Info
    const active = clean(info['Programma in uso'] ?? info.Programma);
    const programs = new Map();
    const prog = (name) => {
      const id = clean(name) || active || 'Programma';
      if (!programs.has(id)) programs.set(id, { id, name: id, number: programNumber(id), workouts: [], coach: null, week1: '', weeks: 4 });
      return programs.get(id);
    };
    for (const r of sheet('Programmi')) {
      if (!clean(r.Programma)) continue;
      const p = prog(r.Programma);
      p.number = r.Numero === '' ? programNumber(p.id) : +r.Numero;
      p.week1 = toISODate(r['Lunedì settimana 1']);
      p.weeks = +r.Settimane || 4;
      p.importedAt = +r.Importato || Date.now();
    }
    // file originali del coach, in pezzi base64
    const parts = new Map();
    for (const r of sheet('FileCoach')) {
      const id = clean(r.Programma);
      if (!parts.has(id)) parts.set(id, { name: clean(r['Nome file']), layout: r.Posizioni ? JSON.parse(r.Posizioni) : null, chunks: [] });
      const f = parts.get(id);
      if (r.Posizioni) f.layout = JSON.parse(r.Posizioni);
      f.chunks[+r.Parte - 1] = String(r.Dati || '');
    }
    for (const [id, f] of parts) {
      if (f.layout) prog(id).coach = { name: f.name, data: fromBase64(f.chunks.join('')), layout: f.layout };
    }

    const wmap = new Map();
    for (const r of sheet('Schede')) {
      const name = clean(r.Scheda);
      if (!name) continue;
      const p = prog(r.Programma);
      const key = p.id + '|' + name;
      if (!wmap.has(key)) {
        const w = { id: clean(r['ID scheda']) || 'w' + (p.workouts.length + 1), name, order: p.workouts.length + 1, program: p.id, note: clean(r['Nota scheda']), items: [] };
        wmap.set(key, w); p.workouts.push(w);
      }
      const weeks = [];
      for (let k = 1; k <= WEEKS_MAX; k++) if (r['Settimana ' + k] !== undefined) weeks.push(clean(r['Settimana ' + k]));
      while (weeks.length && !weeks[weeks.length - 1]) weeks.pop();
      wmap.get(key).items.push({
        exId: exId(r.Esercizio), name: clean(r.Esercizio), weeks,
        technique: clean(r.Tecnica), notes: clean(r.Note),
        refText: clean(r['Peso riferimento']), refWeight: refWeight(r['Peso riferimento'], r.Esercizio),
        ...(comboId(r.Tipo) ? { combo: comboId(r.Tipo) } : {}),
      });
    }

    const smap = new Map();
    for (const r of sheet('Storico')) {
      const id = clean(r['ID sessione']) || `${r.Data}_${r.Programma}_${r.Scheda}`;
      if (!smap.has(id)) {
        smap.set(id, {
          id, date: toISODate(r.Data), program: clean(r.Programma), workoutId: '', workoutName: clean(r.Scheda),
          week: +r.Settimana || null, note: clean(r['Nota sessione']), imported: /imp_/.test(id), entries: [],
          ...(r['Durata (min)'] !== '' && r['Durata (min)'] != null ? { durationSec: Math.round(num(r['Durata (min)']) * 60), durationMin: Math.round(num(r['Durata (min)'])) } : {}),
        });
      }
      const s = smap.get(id);
      if (r['Origine Excel'] && !s.src) s.src = JSON.parse(r['Origine Excel']); // sessione importata e poi corretta
      const eid = exId(r.Esercizio);
      let e = s.entries.find((x) => x.exId === eid);
      if (!e) { e = { exId: eid, name: clean(r.Esercizio), prescr: clean(r.Prescrizione), sets: [], note: clean(r['Nota esercizio']), ...(comboId(r.Tipo) ? { combo: comboId(r.Tipo) } : {}) }; s.entries.push(e); }
      const w = r['Peso (kg)'];
      const set = { reps: +r.Ripetizioni || 0, weight: w === '' ? null : num(w) };
      if (clean(r['Nota serie'])) set.note = clean(r['Nota serie']);
      const r2 = r['Ripetizioni 2'], w2 = r['Peso 2 (kg)'];
      if (/\d/.test(r2 ?? '')) set.b = partB(r2, w2 === '' || w2 == null ? null : num(w2));
      if (clean(r['Peso stimato'])) set.est = true;
      if (clean(r['Testo Excel'])) e.raw = clean(r['Testo Excel']);
      e.sets.push(set);
    }
    for (const s of smap.values()) {
      const w = wmap.get(s.program + '|' + s.workoutName) || [...wmap.values()].find((x) => x.name === s.workoutName);
      if (w) s.workoutId = w.id;
    }
    const list = [...programs.values()];
    const plates = wb.Sheets.Dischi && sheet('Dischi').map((r) => ({ kg: num(r['Disco (kg)']), n: /\d/.test(r['Quantità']) ? +r['Quantità'] : null })).filter((p) => p.kg > 0);
    return { kind: 'backup', ...(plates ? { plates } : {}), program: active || (list[0]?.id ?? ''), programs: list, exercises, workouts: list.flatMap((p) => p.workouts), sessions: [...smap.values()] };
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

  function toBase64(u8) {
    let s = '';
    for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
    return btoa(s);
  }
  function fromBase64(b64) {
    const s = atob(b64);
    const u8 = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) u8[i] = s.charCodeAt(i);
    return u8;
  }

  function buildBackup({ program, programs, exercises, sessions, plates }) {
    const workouts = programs.flatMap((p) => p.workouts.map((w) => ({ ...w, program: p.id })));
    const wb = XLSX.utils.book_new();
    const add = (name, rows, cols) => {
      const ws = XLSX.utils.json_to_sheet(rows, cols ? { header: cols } : undefined);
      if (cols) ws['!cols'] = cols.map((c) => ({ wch: Math.max(10, Math.min(40, c.length + 4)) }));
      XLSX.utils.book_append_sheet(wb, ws, name);
    };
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
      ['App', 'Palestra PWA'], ['Programma in uso', program || ''], ['Esportato', new Date().toISOString()],
      ['Programmi', programs.length], ['Sessioni', sessions.length], ['Esercizi', exercises.length],
    ]), 'Info');
    add('Programmi', programs.map((p) => ({
      Programma: p.id, Numero: p.number ?? '', 'Lunedì settimana 1': p.week1 || '', Settimane: p.weeks || '',
      'File coach': p.coach?.name || '', Importato: p.importedAt || '',
    })), ['Programma', 'Numero', 'Lunedì settimana 1', 'Settimane', 'File coach', 'Importato']);

    const nWeeks = Math.max(4, ...workouts.flatMap((w) => w.items.map((i) => i.weeks.length)));
    const weekCols = Array.from({ length: nWeeks }, (_, k) => 'Settimana ' + (k + 1));
    add('Esercizi', exercises.map((e) => ({ Esercizio: e.name, Target: e.target, Esecuzione: e.execution,
      Bilanciere: e.barbell == null ? '' : e.barbell ? 'sì' : 'no', 'Peso bilanciere (kg)': e.barWeight ?? '', Tipo: Combo.LABELS[e.combo] || '' })),
      ['Esercizio', 'Target', 'Esecuzione', 'Bilanciere', 'Peso bilanciere (kg)', 'Tipo']);
    if (plates) add('Dischi', plates.map((p) => ({ 'Disco (kg)': p.kg, Quantità: p.n ?? 'tanti' })), ['Disco (kg)', 'Quantità']);
    add('Schede', workouts.flatMap((w) => w.items.map((it, i) => {
      const row = { Programma: w.program, 'ID scheda': w.id, Scheda: w.name, Ordine: i + 1, Esercizio: it.name };
      weekCols.forEach((c, k) => (row[c] = it.weeks[k] || ''));
      return Object.assign(row, { Tecnica: it.technique, Note: it.notes, 'Peso riferimento': it.refText, Tipo: Combo.LABELS[it.combo] || '', 'Nota scheda': w.note || '' });
    })), ['Programma', 'ID scheda', 'Scheda', 'Ordine', 'Esercizio', ...weekCols, 'Tecnica', 'Note', 'Peso riferimento', 'Tipo', 'Nota scheda']);

    const hist = [];
    for (const s of [...sessions].sort((a, b) => a.date.localeCompare(b.date))) {
      for (const e of s.entries) {
        e.sets.forEach((st, i) => hist.push({
          Data: s.date, Programma: s.program || '', Scheda: s.workoutName, Settimana: s.week || '',
          Esercizio: e.name, Prescrizione: e.prescr || '', Serie: i + 1, Ripetizioni: st.reps,
          'Peso (kg)': st.weight ?? '', Tipo: Combo.LABELS[e.combo] || '', 'Ripetizioni 2': st.b ? (st.b.more?.length ? Combo.reps(st.b).join('-') : st.b.reps) : '', 'Peso 2 (kg)': st.b?.weight ?? '', 'Nota serie': st.note || '', 'Nota esercizio': e.note || '',
          'Nota sessione': s.note || '', 'Durata (min)': s.durationSec != null ? Math.round(s.durationSec / 6) / 10 : s.durationMin ?? '',
          'ID sessione': s.id, 'Origine Excel': s.src ? JSON.stringify(s.src) : '',
          'Peso stimato': st.est ? 'sì' : '', 'Testo Excel': e.raw || '',
        }));
      }
    }
    add('Storico', hist, ['Data', 'Programma', 'Scheda', 'Settimana', 'Esercizio', 'Prescrizione', 'Serie', 'Ripetizioni', 'Peso (kg)', 'Tipo', 'Ripetizioni 2', 'Peso 2 (kg)', 'Nota serie', 'Nota esercizio', 'Nota sessione', 'Durata (min)', 'ID sessione', 'Origine Excel', 'Peso stimato', 'Testo Excel']);
    // file originali del coach (per poter riesportare dopo un ripristino): base64 in pezzi da 30.000 caratteri
    const files = [];
    for (const p of programs) {
      if (!p.coach?.data) continue;
      const b64 = toBase64(p.coach.data);
      for (let i = 0, k = 1; i < b64.length; i += 30000, k++) {
        files.push({ Programma: p.id, 'Nome file': p.coach.name, Parte: k, Posizioni: k === 1 ? JSON.stringify(p.coach.layout) : '', Dati: b64.slice(i, i + 30000) });
      }
    }
    add('FileCoach', files, ['Programma', 'Nome file', 'Parte', 'Posizioni', 'Dati']);
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  }

  return { read, assignDates, buildBackup, parsePrescr, parseLog, exId, clean, programNumber };
})();
