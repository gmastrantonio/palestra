// Archivio locale su IndexedDB.
// Store: exercises (esercizi), programs (programmi del coach con schede e file originale),
// sessions (allenamenti registrati), meta (programma in uso, bozza sessione).
// workouts: usato solo dalla v1 (un programma alla volta), migrato in programs all'avvio.
const DB = (() => {
  const NAME = 'palestra-anteprima-demo'; // archivio a parte, con dati finti (vedi demo.js)
  const VERSION = 2;
  let db;

  function open() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(NAME, VERSION);
      req.onupgradeneeded = (ev) => {
        const d = req.result;
        if (ev.oldVersion < 1) {
          d.createObjectStore('exercises', { keyPath: 'id' });
          d.createObjectStore('workouts', { keyPath: 'id' }); // solo per la migrazione dalla v1
          const s = d.createObjectStore('sessions', { keyPath: 'id' });
          s.createIndex('date', 'date');
          d.createObjectStore('meta', { keyPath: 'key' });
        }
        // v2: archivio dei programmi (schede + file del coach di ognuno)
        if (ev.oldVersion < 2) d.createObjectStore('programs', { keyPath: 'id' });
      };
      req.onsuccess = () => { db = req.result; resolve(db); };
      req.onerror = () => reject(req.error);
    });
  }

  const wrap = (req) => new Promise((res, rej) => {
    req.onsuccess = () => res(req.result);
    req.onerror = () => rej(req.error);
  });
  const store = (name, mode = 'readonly') => db.transaction(name, mode).objectStore(name);

  function run(names, fn) {
    return new Promise((res, rej) => {
      const t = db.transaction(names, 'readwrite');
      fn(t);
      t.oncomplete = () => res();
      t.onerror = () => rej(t.error);
      t.onabort = () => rej(t.error);
    });
  }

  return {
    open,
    all: (s) => wrap(store(s).getAll()),
    get: (s, k) => wrap(store(s).get(k)),
    put: (s, v) => wrap(store(s, 'readwrite').put(v)),
    del: (s, k) => wrap(store(s, 'readwrite').delete(k)),
    run,
    async getMeta(key) { const r = await this.get('meta', key); return r ? r.value : undefined; },
    setMeta(key, value) { return this.put('meta', { key, value }); },
    delMeta(key) { return this.del('meta', key); },
  };
})();
