// Grafico a linea minimale su <canvas> (nessuna libreria, funziona offline).
// points: [{ x: Date, y: number }]
// marks: [{ x: Date, label }] linee verticali tratteggiate (inizio di ogni programma)
function drawLineChart(canvas, points, { color = '#ff7a1a', unit = '', marks = [] } = {}) {
  const dpr = window.devicePixelRatio || 1;
  const W = canvas.clientWidth, H = canvas.clientHeight;
  canvas.width = W * dpr; canvas.height = H * dpr;
  const ctx = canvas.getContext('2d');
  ctx.scale(dpr, dpr);
  ctx.clearRect(0, 0, W, H);
  ctx.font = '12px -apple-system, system-ui, sans-serif';

  if (!points.length) {
    ctx.fillStyle = '#9aa1ad'; ctx.textAlign = 'center';
    ctx.fillText('Nessun dato', W / 2, H / 2);
    return;
  }

  const ys = points.map((p) => p.y);
  let lo = Math.min(...ys), hi = Math.max(...ys);
  if (lo === hi) { lo -= 1; hi += 1; }
  const step = niceStep((hi - lo) / 4);
  lo = Math.floor(lo / step) * step; hi = Math.ceil(hi / step) * step;
  const fmt = (v) => (step < 1 ? v.toFixed(1) : Math.round(v).toLocaleString('it-IT'));
  const padL = Math.max(...[lo, hi].map((v) => ctx.measureText(fmt(v)).width)) + 12;
  const padR = 12, padT = marks.length ? 44 : 24, padB = 26;

  const xs = points.map((p) => +p.x);
  let x0 = Math.min(...xs), x1 = Math.max(...xs);
  if (x0 === x1) { x0 -= 864e5; x1 += 864e5; }
  const X = (t) => padL + ((t - x0) / (x1 - x0)) * (W - padL - padR);
  const Y = (v) => padT + (1 - (v - lo) / (hi - lo)) * (H - padT - padB);

  // griglia + etichette Y
  ctx.strokeStyle = '#2b3039'; ctx.fillStyle = '#9aa1ad'; ctx.lineWidth = 1;
  ctx.textAlign = 'right'; ctx.textBaseline = 'middle';
  for (let v = lo; v <= hi + 1e-9; v += step) {
    const y = Math.round(Y(v)) + 0.5;
    ctx.beginPath(); ctx.moveTo(padL, y); ctx.lineTo(W - padR, y); ctx.stroke();
    ctx.fillText(fmt(v), padL - 6, y);
  }
  // etichette X (prima, ultima, e qualche intermedia)
  ctx.textAlign = 'center'; ctx.textBaseline = 'top';
  const fmtD = (t) => new Date(t).toLocaleDateString('it-IT', { day: '2-digit', month: '2-digit' });
  // etichette da destra verso sinistra, saltando quelle troppo vicine
  let lastX = Infinity;
  for (let i = points.length - 1; i >= 0; i--) {
    const x = Math.min(Math.max(X(xs[i]), padL + 16), W - padR - 16);
    if (lastX - x < 48) continue;
    ctx.fillText(fmtD(xs[i]), x, H - padB + 8);
    lastX = x;
  }

  // inizio dei programmi: linea tratteggiata + etichetta in alto (saltando quelle sovrapposte)
  if (marks.length) {
    ctx.save();
    ctx.setLineDash([3, 4]); ctx.strokeStyle = '#4b5260'; ctx.lineWidth = 1;
    ctx.fillStyle = '#9aa1ad'; ctx.textAlign = 'left'; ctx.textBaseline = 'top';
    ctx.font = '600 11px -apple-system, system-ui, sans-serif';
    let free = Infinity; // da destra: l'ultimo programma ha sempre l'etichetta
    for (const m of [...marks].reverse()) {
      const x = Math.round(X(+m.x)) + 0.5;
      ctx.beginPath(); ctx.moveTo(x, 6); ctx.lineTo(x, H - padB); ctx.stroke();
      const w = ctx.measureText(m.label).width;
      const tx = Math.min(x + 3, W - padR - w);
      if (tx + w < free - 4) { ctx.fillText(m.label, tx, 4); free = tx; }
    }
    ctx.restore();
    ctx.font = '12px -apple-system, system-ui, sans-serif';
  }

  // area + linea
  ctx.beginPath();
  points.forEach((p, i) => (i ? ctx.lineTo(X(+p.x), Y(p.y)) : ctx.moveTo(X(+p.x), Y(p.y))));
  ctx.lineTo(X(xs[xs.length - 1]), H - padB); ctx.lineTo(X(xs[0]), H - padB); ctx.closePath();
  ctx.fillStyle = color + '24'; ctx.fill();

  ctx.beginPath();
  points.forEach((p, i) => (i ? ctx.lineTo(X(+p.x), Y(p.y)) : ctx.moveTo(X(+p.x), Y(p.y))));
  ctx.strokeStyle = color; ctx.lineWidth = 2.5; ctx.lineJoin = 'round'; ctx.stroke();

  ctx.fillStyle = '#191c21';
  // tanti punti: solo l'ultimo, altrimenti coprono la linea
  for (const p of points.length > 24 ? points.slice(-1) : points) {
    ctx.beginPath(); ctx.arc(X(+p.x), Y(p.y), 4, 0, Math.PI * 2);
    ctx.fill(); ctx.strokeStyle = color; ctx.lineWidth = 2; ctx.stroke();
  }
  // valore dell'ultimo punto
  const last = points[points.length - 1];
  ctx.fillStyle = '#eceef2'; ctx.textAlign = 'right'; ctx.textBaseline = 'bottom';
  ctx.font = '600 13px -apple-system, system-ui, sans-serif';
  ctx.fillText((Math.round(last.y * 10) / 10).toLocaleString('it-IT') + unit, Math.min(X(+last.x), W - padR), Y(last.y) - 8);
}

function niceStep(raw) {
  const p = Math.pow(10, Math.floor(Math.log10(raw || 1)));
  const n = raw / p;
  return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 2.5 ? 2.5 : n <= 5 ? 5 : 10) * p;
}
