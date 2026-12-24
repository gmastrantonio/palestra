// Solo per l'anteprima: al primo avvio riempie l'archivio con dati finti (3 programmi, 3 giorni a settimana).
(() => {
  const FLAG = 'palestra-anteprima-demo';
  // nome, serie per settimana, peso di partenza, aumento a settimana, peso del bilanciere, tipo
  const DAYS = [
    ['Giorno 1', [
      ['PANCA PIANA', ['5x5', '5x5', '4x6', '3x8'], 60, 1.25, 20],
      ['CROCI AI CAVI', ['3x12', '3x12', '3x15', '3x15'], 12.5, 0.4],
      ['LENTO AVANTI CON BILANCIERE', ['4x8', '4x8', '4x6', '4x6'], 32.5, 0.6, 20],
      ['ALZATE LATERALI', ['3x15', '3x15', '3x12', '3x12'], 8, 0.2],
      ['PUSH DOWN', ['3x12', '3x12', '3x10', '3x10'], 22.5, 0.5]]],
    ['Giorno 2', [
      ['SQUAT', ['5x5', '5x5', '4x6', '3x8'], 80, 2, 20],
      ['LEG PRESS', ['4x10', '4x10', '4x8', '4x8'], 140, 4],
      ['LEG CURL', ['3x12', '3x12', '3x10', '3x10'], 35, 0.8, null, 'rest'],
      ['CALF IN PIEDI', ['4x15', '4x15', '4x12', '4x12'], 60, 1]]],
    ['Giorno 3', [
      ['STACCO DA TERRA', ['4x5', '4x5', '4x4', '3x6'], 100, 2.5, 20],
      ['LAT MACHINE', ['4x10', '4x10', '4x8', '4x8'], 50, 1],
      ['REMATORE CON BILANCIERE', ['4x8', '4x8', '4x6', '4x6'], 50, 1.25, 20],
      ['CURL MANUBRI', ['3x10', '3x10', '3x8', '3x8'], 12, 0.3]]],
  ];
  const id = (n) => 'ex_' + n.replace(/\W+/g, '_');
  const iso = (d) => { const x = new Date(d); x.setMinutes(x.getMinutes() - x.getTimezoneOffset()); return x.toISOString().slice(0, 10); };
  const round = (kg) => Math.round(kg / 2.5) * 2.5;

  async function seed() {
    if (localStorage.getItem(FLAG)) return;
    if ((await DB.all('programs')).length) return;
    const monday = new Date(); monday.setHours(12, 0, 0, 0);
    monday.setDate(monday.getDate() - ((monday.getDay() + 6) % 7));
    const programs = [], sessions = [];
    for (let n = 1; n <= 3; n++) {
      const name = `PROGRAMMA N°${n}`;
      // il terzo è alla settimana 3: le prime due sono già fatte
      const start = new Date(monday); start.setDate(start.getDate() - 7 * (2 + 4 * (3 - n)));
      programs.push({ id: name, name, number: n, weeks: 4, week1: iso(start), importedAt: Date.now() - (3 - n) * 1000,
        workouts: DAYS.map(([day, items], d) => ({ id: 'w' + (d + 1), name: day, order: d + 1, program: name, note: '',
          items: items.map(([ex, weeks, kg, , , combo]) => ({ exId: id(ex), name: ex, weeks, technique: '', notes: '', refText: '', refWeight: kg, ...(combo ? { combo } : {}) })) })) });
      for (let w = 0; w < (n === 3 ? 2 : 4); w++) DAYS.forEach(([day, items], d) => {
        const date = new Date(start); date.setDate(date.getDate() + 7 * w + 2 * d);
        const k = (n - 1) * 4 + w;
        sessions.push({ id: `demo_${n}_${w}_${d}`, program: name, workoutId: 'w' + (d + 1), workoutName: day, week: w + 1, date: iso(date),
          durationSec: 3300 + ((k * 7 + d * 5) % 12) * 60, note: '',
          entries: items.map(([ex, weeks, kg, up, , combo]) => {
            const [sets, reps] = weeks[w].split('x').map(Number);
            const weight = up < 1 ? Math.round((kg + up * k) * 2) / 2 : round(kg + up * k);
            return { exId: id(ex), name: ex, prescr: weeks[w], note: '', ...(combo ? { combo } : {}),
              sets: Array.from({ length: sets }, (_, i) => ({ reps: i === sets - 1 && (k + d) % 3 === 0 ? reps - 1 : reps, weight,
                ...(combo === 'rest' ? { b: { weight: null, reps: 4, more: [3] } } : {}) })) };
          }) });
      });
    }
    await DB.run(['exercises', 'programs', 'sessions', 'meta'], (t) => {
      DAYS.forEach(([, items]) => items.forEach(([ex, , , , bar]) => t.objectStore('exercises').put({ id: id(ex), name: ex, ...(bar ? { barWeight: bar } : {}) })));
      programs.forEach((p) => t.objectStore('programs').put(p));
      sessions.forEach((s) => t.objectStore('sessions').put(s));
      t.objectStore('meta').put({ key: 'program', value: programs[2].id });
    });
    localStorage.setItem(FLAG, '1');
  }
  const open = DB.open;
  DB.open = async () => { const r = await open(); await seed(); return r; };
})();
