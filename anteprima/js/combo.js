// Esercizi "doppi": ogni serie ha una seconda parte, set.b = { reps, weight }.
// Nell'Excel del coach è il numero tra parentesi: 15(12).
//  super = superserie: due esercizi diversi uno dopo l'altro (A e B)
//  strip = stripping / drop set: stesso esercizio, si scala il peso e si continua
//  rest  = rest pause: stesso esercizio e stesso peso, riprese dopo 10-20 secondi: 10(4-3) = 10, poi 4, poi 3.
//          La prima ripresa è b.reps, le altre b.more; il peso è quello della serie
//  pair  = serie doppie di cui non si conosce ancora il tipo (l'app lo chiede)
//  none  = esercizio normale
const Combo = (() => {
  const LABELS = { none: 'Normale', super: 'Superserie', strip: 'Stripping', rest: 'Rest pause' };
  const STRIP = /strip|drop\s*-?\s*set/i;
  const REST = /rest\s*-?\s*pause/i;
  const SUPER = /super\s*-?\s*(?:serie|set)|\bss\b/i;
  const isDouble = (t) => t === 'super' || t === 'strip' || t === 'rest' || t === 'pair';
  const reps = (b) => [b.reps, ...(b.more || [])]; // tutte le ripetizioni dopo la prima parte
  const has = (sets) => sets.some((s) => s.b);

  // Tipo ricavato da nome, tecnica, note e prescrizioni del coach (null = non si capisce)
  function guess(it) {
    if (!it) return null;
    const text = [it.name, it.technique, it.notes, ...(it.weeks || [])].filter(Boolean).join(' | ');
    if (REST.test(text) || /\bRP\b/.test(text)) return 'rest';
    if (STRIP.test(text)) return 'strip';
    if (SUPER.test(text) || /[a-zà-ù)]\s*\+\s*[a-zà-ù]/i.test(it.name || '')) return 'super';
    return null;
  }

  // Nomi dei due esercizi di una superserie
  function names(it) {
    const name = it.name || '';
    const parts = name.replace(/\(?\bsuper\s*-?\s*(?:serie|set)\b\)?:?/ig, '+').split('+').map((x) => x.trim()).filter(Boolean);
    if (parts.length >= 2) return [parts[0], parts.slice(1).join(' + ')];
    const m = [it.technique, it.notes].map((x) => String(x || '').match(/super\s*-?\s*(?:serie|set)\s+con\s+([^.;,\n]+)/i)).find(Boolean);
    return [parts[0] || name, m ? m[1].trim() : 'Secondo esercizio'];
  }

  // Versioni precedenti: la seconda parte era una nota "+12" sulla serie
  function normalize(session) {
    for (const e of session.entries) {
      for (const s of e.sets) {
        const m = !s.b && String(s.note || '').match(/^\+(\d+)$/);
        if (m) { s.b = { reps: +m[1], weight: null }; delete s.note; }
      }
    }
    return session;
  }
  return { LABELS, isDouble, has, reps, guess, names, normalize };
})();
