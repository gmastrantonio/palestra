// Export nello stesso Excel del coach.
// All'import l'app conserva il file originale e la posizione di ogni esercizio.
// All'export apre l'xlsx (zip), modifica SOLO le celle delle ripetizioni nel foglio
// ALLENAMENTO e lo richiude: formattazione, colori, foglio ALIMENTAZIONE restano identici.
const Coach = (() => {
  const dec = new TextDecoder();
  const enc = new TextEncoder();
  const xmlEsc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const xmlUnesc = (s) => String(s).replace(/&(amp|lt|gt|quot|apos);/g, (_, e) => ({ amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[e]));
  const colName = (c) => { let s = ''; for (c += 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s; return s; };
  const colIndex = (name) => [...name].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
  const kg = (n) => String(Math.round(n * 100) / 100).replace('.', ',');

  // Serie -> testo nello stile del coach: "10-10-8" oppure "26kg 5 22kg 5-4" se il peso cambia.
  function formatSets(sets, base) {
    const rep = (s) => `${s.reps}${s.b ? `(${Combo.reps(s.b).join('-')})` : ''}`;
    const w = (s) => s.weight ?? base;
    if (sets.every((s) => w(s) === base || w(s) == null)) return sets.map(rep).join('-');
    const groups = [];
    for (const s of sets) {
      const g = groups[groups.length - 1];
      if (g && g.w === w(s)) g.reps.push(rep(s)); else groups.push({ w: w(s), reps: [rep(s)] });
    }
    return groups.map((g) => (g.w != null ? `${kg(g.w)}kg ` : '') + g.reps.join('-')).join(' ');
  }

  // Celle da scrivere: le sessioni registrate nell'app e quelle importate ma poi corrette (s.src),
  // del programma del file; per scheda+settimana vale la più recente.
  // parole annotate nell'Excel ("Sdraiato 12-10-6"): restano, se non contengono numeri che sembrerebbero serie
  function cellText(s, e, base) {
    if (e.raw) return e.raw;
    const words = s.src && e.note && !/\d/.test(e.note) ? e.note.replace(/\s+/g, ' ') + ' ' : '';
    return words + formatSets(e.sets, base);
  }

  function plan(coach, workouts, sessions) {
    const cells = new Map(), kept = new Set();
    const latestFirst = [...sessions].sort((a, b) => b.date.localeCompare(a.date) || String(b.id).localeCompare(String(a.id)));
    for (const s of latestFirst) {
      if ((s.imported && !s.src) || s.program !== coach.program || !s.week) continue;
      const lay = coach.layout.workouts[s.workoutId];
      const wo = workouts.find((w) => w.id === s.workoutId);
      if (!lay || s.week > lay.weeks) continue;
      const c = lay.logCol0 + s.week - 1;
      for (const e of s.entries) {
        const pos = lay.rows.find((r) => r.exId === e.exId);
        if (!pos || !e.sets.length) continue;
        const key = colName(c) + (pos.row + 1);
        if (cells.has(key)) continue;
        // importata, corretta altrove: questa cella è già giusta nel file
        if (e.raw && s.src?.week === s.week) { kept.add(key); continue; }
        const item = wo?.items.find((i) => i.exId === e.exId);
        const base = Excel.parsePrescr(e.prescr || '').weight ?? item?.refWeight ?? null;
        cells.set(key, { r: pos.row + 1, c, styleCol: lay.logCol0, text: cellText(s, e, base), week: s.week });
      }
    }
    // sessioni importate spostate di settimana o con esercizi tolti: si svuota la cella di partenza
    for (const s of latestFirst) {
      const lay = coach.layout.workouts[s.workoutId];
      if (!s.src || s.program !== coach.program || !lay || s.src.week > lay.weeks) continue;
      const c = lay.logCol0 + s.src.week - 1;
      for (const exId of s.src.ex) {
        const pos = lay.rows.find((r) => r.exId === exId);
        const key = pos && colName(c) + (pos.row + 1);
        if (key && !cells.has(key) && !kept.has(key)) cells.set(key, { r: pos.row + 1, c, styleCol: lay.logCol0, text: '', week: s.src.week });
      }
    }
    return [...cells.values()];
  }

  // ---------- modifica dell'XML del foglio ----------
  const CELL_RE = /<c\b[^>]*?\br="([A-Z]+)(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
  const attr = (tag, name) => (tag.match(new RegExp(`\\b${name}="([^"]*)"`)) || [])[1];

  function patchRow(inner, rowCells, state) {
    for (const cell of rowCells.sort((a, b) => a.c - b.c)) {
      const list = [...inner.matchAll(CELL_RE)].map((m) => ({ c: colIndex(m[1]), start: m.index, end: m.index + m[0].length, xml: m[0] }));
      const same = list.find((x) => x.c === cell.c);
      const styleSrc = same || list.find((x) => x.c === cell.styleCol) || list.filter((x) => x.c < cell.c).pop();
      const s = styleSrc && attr(styleSrc.xml.match(/^<c\b[^>]*>/)[0], 's');
      const xml = `<c r="${colName(cell.c)}${cell.r}"${s ? ` s="${s}"` : ''} t="inlineStr"><is><t xml:space="preserve">${xmlEsc(cell.text)}</t></is></c>`;
      if (same) {
        if (/<f[\s>]/.test(same.xml)) state.formulaRemoved = true;
        inner = inner.slice(0, same.start) + xml + inner.slice(same.end);
      } else {
        const after = list.find((x) => x.c > cell.c);
        const at = after ? after.start : inner.length;
        inner = inner.slice(0, at) + xml + inner.slice(at);
      }
    }
    return inner;
  }

  function patchSheet(xml, cells, state) {
    const byRow = new Map();
    for (const c of cells) (byRow.get(c.r) || byRow.set(c.r, []).get(c.r)).push(c);
    for (const [r, rowCells] of [...byRow].sort((a, b) => a[0] - b[0])) {
      const open = new RegExp(`<row\\b[^>]*?\\br="${r}"[^>]*?(\\/?)>`).exec(xml);
      if (open) {
        const openTag = open[0].replace(/\s+spans="[^"]*"/, '').replace(/\/>$/, '>');
        const bodyStart = open.index + open[0].length;
        const bodyEnd = open[1] ? bodyStart : xml.indexOf('</row>', bodyStart);
        const inner = patchRow(xml.slice(bodyStart, bodyEnd), rowCells, state);
        xml = xml.slice(0, open.index) + openTag + inner + '</row>' + xml.slice(open[1] ? bodyStart : bodyEnd + 6);
      } else {
        const rowXml = `<row r="${r}">${patchRow('', rowCells, state)}</row>`;
        const next = [...xml.matchAll(/<row\b[^>]*?\br="(\d+)"/g)].find((m) => +m[1] > r);
        const at = next ? next.index : xml.indexOf('</sheetData>');
        if (at < 0) throw new Error('Struttura del foglio non riconosciuta');
        xml = xml.slice(0, at) + rowXml + xml.slice(at);
      }
    }
    // allarga l'area dichiarata del foglio se scriviamo oltre l'ultima colonna
    return xml.replace(/<dimension ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"\s*\/>/, (m, c1, r1, c2 = c1, r2 = r1) => {
      const maxC = Math.max(colIndex(c2), ...cells.map((c) => c.c));
      const maxR = Math.max(+r2, ...cells.map((c) => c.r));
      return `<dimension ref="${c1}${r1}:${colName(maxC)}${maxR}"/>`;
    });
  }

  function sheetPath(files, sheetName) {
    const wb = dec.decode(files['xl/workbook.xml']);
    const tag = [...wb.matchAll(/<sheet\b[^>]*>/g)].map((m) => m[0]).find((t) => xmlUnesc(attr(t, 'name') || '') === sheetName);
    if (!tag) throw new Error(`Foglio "${sheetName}" non trovato nel file`);
    const rid = attr(tag, 'r:id');
    const rels = dec.decode(files['xl/_rels/workbook.xml.rels']);
    const rel = [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0]).find((t) => attr(t, 'Id') === rid);
    const target = attr(rel || '', 'Target');
    if (!target) throw new Error('Collegamento al foglio non trovato');
    return target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
  }

  // Se una cella sovrascritta conteneva una formula, la catena di calcolo va rimossa
  // (Excel la ricostruisce) altrimenti all'apertura segnala un errore.
  function dropCalcChain(files) {
    delete files['xl/calcChain.xml'];
    const strip = (path, re) => { if (files[path]) files[path] = enc.encode(dec.decode(files[path]).replace(re, '')); };
    strip('[Content_Types].xml', /<Override\b[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/);
    strip('xl/_rels/workbook.xml.rels', /<Relationship\b[^>]*Target="[^"]*calcChain\.xml"[^>]*\/>/);
  }

  function build(coach, cells) {
    const files = fflate.unzipSync(coach.data);
    const path = sheetPath(files, coach.layout.sheet);
    const state = { formulaRemoved: false };
    files[path] = enc.encode(patchSheet(dec.decode(files[path]), cells, state));
    if (state.formulaRemoved) dropCalcChain(files);
    return fflate.zipSync(files, { level: 6 });
  }

  return { plan, build, formatSets, colName };
})();
