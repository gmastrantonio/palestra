// Dischi da caricare sul bilanciere (il peso del bilanciere si sceglie per ogni esercizio).
// Dischi della palestra: [{ kg, n }], n = quanti in tutto (null = quanti ne servono); si montano a coppie.
const Plates = (() => {
  const SIZES = [25, 20, 15, 10, 5, 2.5, 1.25]; // proposti nell'elenco; se ne possono aggiungere altri
  const DEFAULT = [{ kg: 25, n: 2 }, { kg: 20, n: null }, { kg: 10, n: null }, { kg: 5, n: null }, { kg: 2.5, n: null }];

  // Esercizi riconosciuti come "con bilanciere" dal nome (si può cambiare a mano per ogni esercizio)
  const YES = /bilanciere|\bbil\b|panca\s*(piana|inclinata|declinata|stretta)|squat|stacc|military|lento\s*avanti|rematore|hip\s*thrust|good\s*morning|bench|deadlift|row\b/i;
  const NO = /manubri|\bman\b|cavo|cavi|\bmacchina|multipower|smith|pressa|leg\s*press|ercolina|kettlebell|\bkb\b|corpo\s*libero|\btrx\b|elastic|goblet|\bez\b|hack|pendulum|landmine|sbarra|trazioni/i;
  const guess = (name) => YES.test(name || '') && !NO.test(name || '');

  // Dischi per lato col minor numero di dischi (a parità, prima quelli senza limite), per il bilanciere indicato.
  // Se il peso non si fa esatto, sceglie il più vicino che si può caricare (a metà strada, il più pesante).
  // capped: true se il peso supera tutto quello che si può caricare.
  function perSide(total, bar, gym = DEFAULT) {
    const exact = (total - bar) / 2;
    if (!(exact >= 0)) return null;
    const g = gym.map((p) => ({ kg: p.kg, u: Math.round(p.kg * 100), max: p.n == null ? Infinity : Math.floor(p.n / 2) }))
      .filter((p) => p.u > 0 && p.max > 0).sort((a, b) => b.u - a.u);
    // si conta in multipli del massimo comun divisore dei dischi
    const gcd = (a, b) => (b ? gcd(b, a % b) : a);
    const unit = g.reduce((d, p) => gcd(d, p.u), 0) || 1;
    const target = exact * 100 / unit;
    const top = g.length ? Math.ceil(target) + g[0].u / unit : 0;
    // cost[i][s] = costo minimo per arrivare a s con i dischi dalla posizione i in poi
    const cost = [];
    cost[g.length] = Array(top + 1).fill(Infinity); cost[g.length][0] = 0;
    const count = [];
    for (let i = g.length - 1; i >= 0; i--) {
      const w = g[i].u / unit, one = g[i].max === Infinity ? 1000 : 1001;
      cost[i] = []; count[i] = [];
      for (let s = 0; s <= top; s++) {
        let best = Infinity, n = 0;
        for (let k = 0; k <= g[i].max && k * w <= s; k++) {
          const c = cost[i + 1][s - k * w] + k * one;
          if (c <= best && c < Infinity) { best = c; n = k; } // a parità, più dischi grandi
        }
        cost[i][s] = best; count[i][s] = n;
      }
    }
    let side = 0, max = 0;
    for (let s = 0; s <= top; s++) {
      if (cost[0][s] === Infinity) continue;
      max = s;
      if (Math.abs(s - target) <= Math.abs(side - target) + 1e-9) side = s;
    }
    const list = [];
    for (let i = 0, s = side; i < g.length; i++) { const n = count[i][s]; for (let k = 0; k < n; k++) list.push(g[i].kg); s -= n * g[i].u / unit; }
    const loaded = Math.round(bar * 100 + 2 * side * unit) / 100;
    return { list, loaded, rounded: Math.abs(loaded - total) > 1e-9, capped: max < target - 1e-9 };
  }
  return { SIZES, DEFAULT, guess, perSide };
})();
