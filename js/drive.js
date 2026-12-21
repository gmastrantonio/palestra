// Import dei file Excel da Google Drive.
// Accesso: OAuth 2.0 "token implicito" con reindirizzamento (niente popup: sulle app
// aggiunte alla schermata Home dell'iPhone i popup non tornano all'app).
// Il token dura un'ora e resta solo su questo telefono; serve l'ID client di Google Cloud
// (non è un segreto: identifica l'app, ed è valido solo per l'indirizzo autorizzato).
const Drive = (() => {
  const SCOPE = 'https://www.googleapis.com/auth/drive.readonly';
  const API = 'https://www.googleapis.com/drive/v3/files';
  const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const SHEET_MIME = 'application/vnd.google-apps.spreadsheet';
  const MIMES = [XLSX_MIME, 'application/vnd.ms-excel', 'application/vnd.ms-excel.sheet.macroEnabled.12', SHEET_MIME];
  const K = { client: 'palestra.googleClientId', token: 'palestra.driveToken', state: 'palestra.driveState' };

  // ID client: quello scritto nell'app (Dati) oppure quello di js/config.js
  const clientId = () => localStorage.getItem(K.client) || (window.PALESTRA_CONFIG?.googleClientId ?? '');
  const setClientId = (v) => (v ? localStorage.setItem(K.client, v.trim()) : localStorage.removeItem(K.client));
  // sempre la cartella dell'app (con la barra finale), anche se aperta come .../index.html
  const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, '');

  function token() {
    try {
      const t = JSON.parse(localStorage.getItem(K.token) || 'null');
      return t && t.exp > Date.now() + 60e3 ? t.value : null;
    } catch { return null; }
  }
  const signOut = () => localStorage.removeItem(K.token);

  function signIn() {
    const state = Math.random().toString(36).slice(2) + Date.now().toString(36);
    localStorage.setItem(K.state, state);
    const p = new URLSearchParams({
      client_id: clientId(), redirect_uri: redirectUri(), response_type: 'token',
      scope: SCOPE, include_granted_scopes: 'true', state, prompt: 'select_account',
    });
    location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + p);
  }

  // Al ritorno da Google: legge il token dall'indirizzo e lo ripulisce.
  // Restituisce null (nessun ritorno), { ok: true } oppure { error }.
  function handleRedirect() {
    if (!/[#&](access_token|error)=/.test(location.hash)) return null;
    const p = new URLSearchParams(location.hash.slice(1));
    history.replaceState(null, '', location.pathname + location.search);
    const expected = localStorage.getItem(K.state);
    localStorage.removeItem(K.state);
    if (!expected || p.get('state') !== expected) return { error: 'Risposta di Google non valida, riprova.' };
    if (p.get('error')) return { error: p.get('error') === 'access_denied' ? 'Accesso a Google Drive annullato.' : 'Errore di Google: ' + p.get('error') };
    localStorage.setItem(K.token, JSON.stringify({ value: p.get('access_token'), exp: Date.now() + (+p.get('expires_in') || 3600) * 1000 }));
    return { ok: true };
  }

  async function call(url) {
    const t = token();
    if (!t) throw Object.assign(new Error('Accesso scaduto'), { auth: true });
    let res;
    try { res = await fetch(url, { headers: { Authorization: 'Bearer ' + t } }); }
    catch { throw new Error('Nessuna connessione: Google Drive funziona solo online.'); }
    if (res.status === 401) { signOut(); throw Object.assign(new Error('Accesso scaduto'), { auth: true }); }
    if (!res.ok) {
      let msg = res.status + '';
      try { msg = (await res.json()).error?.message || msg; } catch {}
      throw new Error('Google Drive: ' + msg);
    }
    return res;
  }

  // File Excel e Fogli Google, dal più recente; "search" filtra per nome.
  async function list(search = '') {
    const q = [`(${MIMES.map((m) => `mimeType='${m}'`).join(' or ')})`, 'trashed=false'];
    const s = search.trim().replace(/\\/g, '\\\\').replace(/'/g, "\\'");
    if (s) q.push(`name contains '${s}'`);
    const p = new URLSearchParams({
      q: q.join(' and '), orderBy: 'modifiedTime desc', pageSize: '40',
      fields: 'files(id,name,mimeType,modifiedTime)', includeItemsFromAllDrives: 'true', supportsAllDrives: 'true',
    });
    return (await (await call(`${API}?${p}`)).json()).files || [];
  }

  // Scarica il file come File; i Fogli Google vengono convertiti in .xlsx.
  async function download(f) {
    const isSheet = f.mimeType === SHEET_MIME;
    const url = isSheet
      ? `${API}/${encodeURIComponent(f.id)}/export?mimeType=${encodeURIComponent(XLSX_MIME)}`
      : `${API}/${encodeURIComponent(f.id)}?alt=media&supportsAllDrives=true`;
    const buf = await (await call(url)).arrayBuffer();
    const name = isSheet && !/\.xls[xm]?$/i.test(f.name) ? f.name + '.xlsx' : f.name;
    return new File([buf], name, { type: f.mimeType === SHEET_MIME ? XLSX_MIME : f.mimeType });
  }

  return { clientId, setClientId, redirectUri, token, signIn, signOut, handleRedirect, list, download, SHEET_MIME };
})();
