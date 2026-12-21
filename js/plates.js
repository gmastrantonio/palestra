// Dischi da caricare sul bilanciere da 20 kg.
// In palestra: 2,5 / 5 / 10 / 20 kg senza limiti pratici, 25 kg solo due (uno per lato).
const Plates = (() => {
  const BAR = 20;
  const SIZES = [25, 20, 10, 5, 2.5];
  const MAX = { 25: 1 }; // dischi per lato

  // Esercizi riconosciuti come "con bilanciere" dal nome (si può cambiare a mano per ogni esercizio)
  const YES = /bilanciere|\bbil\b|panca\s*(piana|inclinata|declinata|stretta)|squat|stacc|military|lento\s*avanti|rematore|hip\s*thrust|good\s*morning|bench|deadlift|row\b/i;
  const NO = /manubri|\bman\b|cavo|cavi|\bmacchina|multipower|smith|pressa|leg\s*press|ercolina|kettlebell|\bkb\b|corpo\s*libero|\btrx\b|elastic|goblet|\bez\b|hack|pendulum|landmine|sbarra|trazioni/i;
  const guess = (name) => YES.test(name || '') && !NO.test(name || '');

  // Per lato, col minor numero di dischi. rest > 0: il peso non si fa esatto con questi dischi.
  function perSide(total) {
    const side = (total - BAR) / 2;
    if (!(side >= 0)) return null;
    let best = null;
    for (let n25 = 0; n25 <= MAX[25]; n25++) {
      let r = side - 25 * n25;
      if (r < -1e-9) continue;
      const list = Array(n25).fill(25);
      for (const p of SIZES.slice(1)) while (r >= p - 1e-9) { list.push(p); r -= p; }
      r = Math.round(r * 100) / 100;
      if (!best || r < best.rest || (r === best.rest && list.length < best.list.length)) best = { list, rest: r };
    }
    best.loaded = BAR + 2 * (side - best.rest);
    return best;
  }
  return { BAR, SIZES, guess, perSide };
})();
