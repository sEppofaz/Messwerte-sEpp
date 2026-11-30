'use strict';

// ── Config ────────────────────────────────────────────────────
const DROPBOX_JSON_PATH = '/Apps/Claude/Messdaten/messdaten.json';
const APP_KEY           = 's2ggv6zysmzn7fa';
// Bei jedem Deploy an DREI Stellen gleich hochzählen: hier, index.html (app.js?v=…), sw.js (VERSION)
const APP_VERSION       = '20.1';
const APP_DATUM         = '2026-11-30';

// Lucide-Symbole (Pfade), gezeichnet über icon()
const ICONS = {
  zap:      '<path d="M4 14a1 1 0 0 1-.78-1.63l9.9-10.2a.5.5 0 0 1 .86.46l-1.92 6.02A1 1 0 0 0 13 10h7a1 1 0 0 1 .78 1.63l-9.9 10.2a.5.5 0 0 1-.86-.46l1.92-6.02A1 1 0 0 0 11 14z"/>',
  sun:      '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
  droplet:  '<path d="M12 22a7 7 0 0 0 7-7c0-2-1-3.9-3-5.5s-3.5-4-4-6.5c-.5 2.5-2 4.9-4 6.5C6 11.1 5 13 5 15a7 7 0 0 0 7 7z"/>',
  flame:    '<path d="M8.5 14.5A2.5 2.5 0 0 0 11 12c0-1.38-.5-2-1-3-1.07-2.14-.22-4.05 2-6 .5 2.5 2 4.9 4 6.5 2 1.6 3 3.5 3 5.5a7 7 0 1 1-14 0c0-1.15.43-2.29 1-3a2.5 2.5 0 0 0 2.5 2.5z"/>',
  plug:     '<path d="M12 22v-5M9 8V2M15 8V2M18 8v5a4 4 0 0 1-4 4h-4a4 4 0 0 1-4-4V8Z"/>',
  wrench:   '<path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>',
  refresh:  '<path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16"/><path d="M8 16H3v5"/>',
  settings: '<path d="M20 7h-9M14 17H5"/><circle cx="17" cy="17" r="3"/><circle cx="7" cy="7" r="3"/>',
  up:       '<path d="m18 15-6-6-6 6"/>',
};
function icon(name, size = 20) {
  return `<svg width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICONS[name]}</svg>`;
}

const F_BEM = { key: 'bemerkung', label: 'Bemerkung', type: 'text', req: false };

// zeilen: Felder, die nebeneinander stehen (bricht bei Platzmangel um)
const TABS = [
  {
    key: 'strom', label: 'Strom', icon: 'zap',
    zeilen: [['datum', { key: 'zaehler', label: 'Zählerstand (kWh)', type: 'decimal', req: true }], [F_BEM]],
    headers: ['Datum', 'Tage', 'Zähler neu', 'Zähler ges.', 'Δ kWh', 'kWh/Tag', 'Ø kWh/Tag', 'Bemerkung'],
  },
  {
    key: 'pv', label: 'PV', icon: 'sun',
    zeilen: [['datum',
      { key: 'zaehler', label: 'Zähler gesamt (kWh)', type: 'decimal', req: true },
      { key: 'pv1',     label: 'PV1 Zähler (kWh)',    type: 'decimal', req: false }], [F_BEM]],
    headers: ['Datum', 'Tage', 'Zähler', 'PV1', 'Δ kWh', 'Δ PV1', 'kWh/Tag', 'Ø kWh/Tag', 'PV1/2 %', 'PV1/Tag', 'PV2/Tag', 'Bemerkung'],
  },
  {
    key: 'wasser', label: 'Wasser', icon: 'droplet',
    zeilen: [['datum', { key: 'zaehler', label: 'Wasserstand (m³)', type: 'decimal', req: true }], [
      { key: 'ph',     label: 'pH-Wert',     type: 'decimal', req: false },
      { key: 'haerte', label: 'Härte (°dH)', type: 'decimal', req: false },
      { key: 'druck',  label: 'Druck (bar)', type: 'decimal', req: false }], [F_BEM]],
    headers: ['Datum', 'Tage', 'm³', 'Δ m³', 'm³/Tag', 'Ø m³/Tag', 'pH', 'Härte', 'Druck', 'Bemerkung'],
  },
  {
    key: 'heizung', label: 'Heizung', icon: 'flame',
    zeilen: [['datum',
      { key: 'zaehler', label: 'Volllast-Stunden', type: 'decimal', req: true },
      { key: 'druck',   label: 'Druck (bar)',      type: 'decimal', req: false }], [F_BEM]],
    headers: ['Datum', 'Tage', 'Std.', 'Δ Std.', 'Std/Tag', 'Ø Std/Tag', 'Druck', 'Bemerkung'],
  },
  {
    key: 'wallbox', label: 'Wallbox', icon: 'plug',
    zeilen: [['datum', { key: 'zaehler', label: 'Zählerstand (kWh)', type: 'decimal', req: true }], [F_BEM]],
    headers: ['Datum', 'Tage', 'Zähler', 'Δ kWh', 'kWh/Tag', 'Ø kWh/Tag', 'Bemerkung'],
  },
  {
    key: 'maschinen', label: 'Masch.', icon: 'wrench',
    zeilen: [['datum', { key: 'kategorie', label: 'Kategorie', type: 'text', req: true }], [
      { key: 'thema',   label: 'Thema',        type: 'text',    req: false },
      { key: 'zaehler', label: 'Betriebsstd.', type: 'decimal', req: false },
      { key: 'kosten',  label: 'Kosten (€)',   type: 'decimal', req: false }], [F_BEM]],
    headers: ['Datum', 'Kategorie', 'Thema', 'Betriebsstd.', 'Kosten (€)', 'Bemerkung'],
  },
];
for (const t of TABS) t.fields = t.zeilen.flat().filter(f => f !== 'datum');

// ── Plausibilitätsgrenzen ─────────────────────────────────────
const DEFAULT_LIMITS = {
  strom_max_per_day:    50,
  strom_min_per_day:    15,
  pv_max_per_day:      450,
  wasser_druck_max:    2.2,
  wasser_druck_min:    1.5,
  wasser_ph_min:       6.5,
  wasser_ph_max:       8.5,
  heizung_druck_min:   1.7,
  heizung_druck_max:   2.4,
  wallbox_max_per_day:  25,
  maschinen_kosten_max: 10000,
};

const LIMIT_LABELS = [
  { key: 'strom_max_per_day',    label: 'Strom max.',          unit: 'kWh/Tag' },
  { key: 'strom_min_per_day',    label: 'Strom min.',          unit: 'kWh/Tag' },
  { key: 'pv_max_per_day',       label: 'PV max.',             unit: 'kWh/Tag' },
  { key: 'wasser_druck_max',     label: 'Wasser Druck max.',   unit: 'bar'     },
  { key: 'wasser_druck_min',     label: 'Wasser Druck min.',   unit: 'bar'     },
  { key: 'wasser_ph_min',        label: 'Wasser pH min.',      unit: ''        },
  { key: 'wasser_ph_max',        label: 'Wasser pH max.',      unit: ''        },
  { key: 'heizung_druck_min',    label: 'Heizung Druck min.',  unit: 'bar'     },
  { key: 'heizung_druck_max',    label: 'Heizung Druck max.',  unit: 'bar'     },
  { key: 'wallbox_max_per_day',  label: 'Wallbox max.',        unit: 'kWh/Tag' },
  { key: 'maschinen_kosten_max', label: 'Maschinen Kosten max.', unit: '€'    },
];

// ── Dropbox OAuth2 PKCE ───────────────────────────────────────

const TOKEN_URL = 'https://api.dropboxapi.com/oauth2/token';
const AUTH_URL  = 'https://www.dropbox.com/oauth2/authorize';
const CONTENT   = 'https://content.dropboxapi.com/2';

function b64url(buf) {
  return btoa(String.fromCharCode(...buf))
    .replace(/\+/g, '-').replace(/\//g, '_').replace(/=/g, '');
}

async function pkce() {
  const verifier  = b64url(crypto.getRandomValues(new Uint8Array(32)));
  const digest    = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(verifier));
  const challenge = b64url(new Uint8Array(digest));
  return { verifier, challenge };
}

function canonicalUrl() {
  const u = new URL(location.href);
  u.search = ''; u.hash = '';
  if (u.pathname.endsWith('index.html')) u.pathname = u.pathname.slice(0, -10);
  if (!u.pathname.endsWith('/'))         u.pathname += '/';
  return u.href;
}

async function startAuth() {
  const redirectUri = canonicalUrl();
  const { verifier, challenge } = await pkce();
  sessionStorage.setItem('pkce_verifier', verifier);
  sessionStorage.setItem('redirect_uri',  redirectUri);
  const p = new URLSearchParams({
    response_type: 'code', client_id: APP_KEY,
    redirect_uri: redirectUri,
    code_challenge: challenge, code_challenge_method: 'S256',
    token_access_type: 'offline',
  });
  location.href = AUTH_URL + '?' + p;
}

async function handleCallback() {
  const code = new URLSearchParams(location.search).get('code');
  if (!code) return;
  const verifier    = sessionStorage.getItem('pkce_verifier');
  const redirectUri = sessionStorage.getItem('redirect_uri') || canonicalUrl();
  if (!verifier) {
    await frage('Die Anmeldung ist abgebrochen. Bitte noch einmal verbinden', { nein: null });
    history.replaceState({}, '', location.pathname);
    return;
  }
  try {
    const r = await fetch(TOKEN_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({
        code, grant_type: 'authorization_code', client_id: APP_KEY,
        redirect_uri: redirectUri, code_verifier: verifier,
      }),
    });
    if (!r.ok) throw new Error(await r.text());
    const d = await r.json();
    localStorage.setItem('dropbox_access_token', d.access_token);
    localStorage.setItem('dropbox_refresh_token', d.refresh_token);
    localStorage.setItem('dropbox_expires',       Date.now() + d.expires_in * 1000);
  } catch (e) { await frage('Anmeldung fehlgeschlagen: ' + e.message.slice(0, 120), { nein: null }); }
  history.replaceState({}, '', location.pathname);
}

function isConnected() { return !!localStorage.getItem('dropbox_refresh_token'); }

function disconnect() {
  ['dropbox_access_token', 'dropbox_refresh_token', 'dropbox_expires']
    .forEach(k => localStorage.removeItem(k));
  _data = _rev = null;
  editIdx = null;
  schliesseOverlay('info');
  renderSetup();
}

async function getToken() {
  const exp = +localStorage.getItem('dropbox_expires');
  if (Date.now() < exp - 60_000) return localStorage.getItem('dropbox_access_token');
  const { r, text } = await fetchMitFrist(TOKEN_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'refresh_token',
      refresh_token: localStorage.getItem('dropbox_refresh_token'),
      client_id: APP_KEY,
    }),
  });
  if (!r.ok) throw new Error('Dropbox-Verbindung abgelaufen. Unter Info trennen und neu verbinden');
  const d = JSON.parse(text);
  localStorage.setItem('dropbox_access_token', d.access_token);
  localStorage.setItem('dropbox_expires',       Date.now() + d.expires_in * 1000);
  return d.access_token;
}

// ── Date helpers ─────────────────────────────────────────────

function fmtDateStr(s) {
  if (!s) return '–';
  const [y, m, d] = s.split('-');
  return `${d}.${m}.${y.slice(2)}`;
}

function dateDiffDays(a, b) {
  return (new Date(b) - new Date(a)) / 86400000;
}

function safeRound(v, d = 2) {
  const n = typeof v === 'number' ? v : parseFloat(v);
  if (isNaN(n)) return v ?? '–';
  return d === 0 ? String(Math.round(n)) : n.toFixed(d);
}

// ── Dropbox JSON I/O ─────────────────────────────────────────
// _rev = Stand der Datei, auf dem diese App arbeitet. Gespeichert wird nur, wenn die Datei bei Dropbox noch diesen
// Stand hat – sonst würde ein zweites Gerät mit altem Stand neue Einträge löschen.

class Konflikt extends Error {}

// Kein Aufruf hängt endlos; der Abbruch gilt auch für den Inhalt der Antwort
async function fetchMitFrist(url, opt, ms = 20000) {
  const ab = new AbortController();
  const t  = setTimeout(() => ab.abort(), ms);
  try {
    const r = await fetch(url, { ...opt, signal: ab.signal });
    const text = await r.text();
    return { r, text };
  } catch (e) {
    throw new Error('Keine Verbindung – bitte später noch einmal versuchen');
  } finally { clearTimeout(t); }
}

async function jsonDownload(token) {
  const { r, text } = await fetchMitFrist(CONTENT + '/files/download', {
    method: 'POST',
    headers: {
      Authorization:     'Bearer ' + token,
      'Dropbox-API-Arg': JSON.stringify({ path: DROPBOX_JSON_PATH }),
    },
  });
  if (r.status === 409 && text.includes('not_found')) return { json: null, rev: null };
  if (!r.ok) {
    let detail = r.status;
    try { detail = JSON.parse(text).error_summary; } catch (e) {}
    throw new Error('Dropbox ' + r.status + ': ' + detail);
  }
  let rev = null;
  try { rev = JSON.parse(r.headers.get('Dropbox-API-Result') || '{}').rev || null; } catch (e) {}
  if (!rev) throw new Error('Dropbox nennt keinen Dateistand – bitte aktualisieren');
  return { json: JSON.parse(text), rev };
}

async function jsonUpload(token, data, rev) {
  const { r, text } = await fetchMitFrist(CONTENT + '/files/upload', {
    method: 'POST',
    headers: {
      Authorization:     'Bearer ' + token,
      'Content-Type':    'application/octet-stream',
      'Dropbox-API-Arg': JSON.stringify({ path: DROPBOX_JSON_PATH, autorename: false,
        mode: rev ? { '.tag': 'update', update: rev } : 'add' }),
    },
    body: new TextEncoder().encode(JSON.stringify(data)),
  });
  if (r.status === 409 && text.includes('conflict')) throw new Konflikt();
  if (!r.ok) throw new Error('Speichern fehlgeschlagen: Dropbox ' + r.status);
  return JSON.parse(text).rev;
}

// ── App state ────────────────────────────────────────────────

let tabIdx        = 0;
let katCategories = [];
let editIdx       = null;
let recentCount   = 10;
let _data         = null;
let _rev          = null;
let _saving       = false;

function emptyData() {
  return { v: 1, strom: [], pv: [], wasser: [], heizung: [], wallbox: [], maschinen: [] };
}

// ── Data load / save ─────────────────────────────────────────

async function loadData() {
  const token = await getToken();
  const { json, rev } = await jsonDownload(token);
  const neu = json || emptyData();          // Fehler davor lassen den sichtbaren Stand unberührt
  for (const t of TABS) if (!neu[t.key]) neu[t.key] = [];
  if (neu.strom.length) recalcStromGes(neu.strom, 0);
  _data = neu;
  _rev  = rev;
  return _data;
}

// Änderung an einer Kopie; erst wenn Dropbox sie angenommen hat, gilt sie auch hier
async function aendereDaten(aenderung) {
  if (!_data) await loadData();
  const kopie = JSON.parse(JSON.stringify(_data));
  aenderung(kopie);
  _rev  = await jsonUpload(await getToken(), kopie, _rev);
  _data = kopie;
}

// Nach einem Konflikt: neuen Stand laden, Eingaben bleiben stehen. Rückgabe: Meldung für Josef
async function konfliktLoesen(key) {
  const alt = editIdx !== null ? JSON.stringify(_data[key][editIdx]) : null;
  await loadData();
  if (alt !== null) {
    const i = _data[key].findIndex(e => JSON.stringify(e) === alt);
    editIdx = i < 0 ? null : i;
    if (i < 0) renderForm();
  }
  loadRecent();
  return alt !== null && editIdx === null
    ? 'Der Eintrag wurde inzwischen auf einem anderen Gerät geändert. Der neue Stand ist geladen'
    : 'Inzwischen wurde auf einem anderen Gerät gespeichert. Der neue Stand ist geladen, bitte noch einmal speichern';
}

// ── Strom: recalculate zaehler_ges from index onwards ────────

function recalcStromGes(arr, fromIdx) {
  for (let i = Math.max(1, fromIdx); i < arr.length; i++) {
    const prev = arr[i - 1];
    const cur  = arr[i];
    // Null-Zähler-Einträge (alter Zähler vor Tausch): zaehler_ges aus JSON beibehalten
    if (cur.zaehler == null || prev.zaehler == null) continue;
    cur.zaehler_ges = (prev.zaehler_ges ?? prev.zaehler) + (cur.zaehler - prev.zaehler);
  }
}

// ── PV: Ertrag zwischen zwei Einträgen ───────────────────────
// `zaehler` ist PV1 + PV2 zusammen (Josef 2026-11-30, ADR-002), PV1 wird also nie dazugezählt.
// `zaehler_ges` zählt nur dort, wo ein Zählerstand fehlt (vor dem Tausch am 13.05.2024). Die Werte nach dem Tausch sind
// falsch hochgezählt und werden weder gelesen noch geschrieben.
function pvDelta(prv, cur) {
  if (cur.zaehler != null && prv.zaehler != null) {
    const d = cur.zaehler - prv.zaehler;
    return d >= 0 ? d : null;               // Rücksprung = Zählertausch: Ertrag unbekannt
  }
  if (cur.zaehler_ges != null && prv.zaehler_ges != null) return cur.zaehler_ges - prv.zaehler_ges;
  return null;
}

// Vorgänger nach Datum (auch bei rückwirkenden Einträgen), der bearbeitete Eintrag zählt nicht mit
function vorgaenger(arr, datum, ohneIdx) {
  if (ohneIdx !== null && arr[ohneIdx]?.datum === datum) return arr[ohneIdx - 1] || null;
  let p = null;
  arr.forEach((e, i) => { if (i !== ohneIdx && e.datum <= datum) p = e; });
  return p;
}

// ── Recent rows from JSON ────────────────────────────────────

function findEffectiveStart(entries) {
  // Letzter Zählertausch-Punkt: null→Wert-Übergang oder Rücksprung des Zählers
  let startIdx = 0;
  for (let i = 0; i < entries.length; i++) {
    if (entries[i].zaehler == null) { startIdx = i + 1; continue; }
    if (i > 0 && entries[i - 1].zaehler != null && entries[i].zaehler < entries[i - 1].zaehler) {
      startIdx = i;
    }
  }
  return startIdx < entries.length ? entries[startIdx] : entries[0];
}

function calcAvg(entries, cur, key) {
  const first = findEffectiveStart(entries);
  if (!first || first === cur) return null;
  const totalDays = dateDiffDays(first.datum, cur.datum);
  if (totalDays <= 0) return null;
  if (key === 'strom') {
    const curG   = cur.zaehler_ges   ?? cur.zaehler;
    const firstG = first.zaehler_ges ?? first.zaehler;
    if (curG == null || firstG == null) return null;
    return Math.round((curG - firstG) / totalDays * 10) / 10;
  }
  if (cur.zaehler == null || first.zaehler == null) return null;
  return Math.round((cur.zaehler - first.zaehler) / totalDays * 100) / 100;
}

function recentRowsJson(entries, key, count) {
  if (!entries || entries.length === 0) return { rows: [], idxs: [], hasMore: false };

  if (key === 'maschinen') {
    const start = Math.max(0, entries.length - count);
    const slice = entries.slice(start);
    return {
      rows: slice.map(e => [
        fmtDateStr(e.datum),
        e.kategorie ?? '–',
        e.thema     ?? '–',
        e.zaehler != null ? safeRound(e.zaehler, 0) : '–',
        e.kosten   != null ? safeRound(e.kosten,  2) : '–',
        e.bemerkung ?? '–',
      ]),
      idxs:    slice.map((_, i) => start + i),
      hasMore: start > 0,
    };
  }

  const start = Math.max(0, entries.length - count - 1);
  const slice = entries.slice(start);
  const rows  = [], idxs = [];

  for (let i = 1; i < slice.length; i++) {
    const cur  = slice[i];
    const prv  = slice[i - 1];
    const days = dateDiffDays(prv.datum, cur.datum);
    const avg  = calcAvg(entries, cur, key);
    let delta = null, perDay = null;

    if (key === 'strom') {
      const curG = cur.zaehler_ges ?? cur.zaehler;
      const prvG = prv.zaehler_ges ?? prv.zaehler;
      delta = Math.round((curG - prvG) * 1000) / 1000;
      if (days > 0) perDay = Math.round(delta / days * 10) / 10;
      rows.push([
        fmtDateStr(cur.datum),
        days > 0 ? safeRound(days, 0) : '–',
        safeRound(cur.zaehler, 0),
        safeRound(curG, 0),
        safeRound(delta, 0),
        safeRound(perDay, 1),
        avg != null ? safeRound(avg, 1) : '–',
        cur.bemerkung ?? '–',
      ]);

    } else if (key === 'pv') {
      let ratio = null, pv1Delta = null, pv1perDay = null, pv2perDay = null;
      delta = pvDelta(prv, cur);
      if (delta != null && days > 0) perDay = delta / days;
      if (cur.pv1 != null && prv.pv1 != null) {
        pv1Delta = cur.pv1 - prv.pv1;
        if (days > 0) pv1perDay = pv1Delta / days;
        if (delta != null) {
          if (delta > 0) {
            const pct1 = Math.round(pv1Delta / delta * 100);
            ratio = pct1 + '/' + (100 - pct1);
          }
          if (days > 0) pv2perDay = (delta - pv1Delta) / days;
        }
      }
      rows.push([
        fmtDateStr(cur.datum),
        days > 0 ? safeRound(days, 0) : '–',
        cur.zaehler != null ? safeRound(cur.zaehler, 0) : '–',
        cur.pv1 != null ? safeRound(cur.pv1, 0) : '–',
        delta != null ? safeRound(delta, 0) : '–',
        pv1Delta != null ? safeRound(pv1Delta, 0) : '–',
        perDay != null ? safeRound(perDay, 1) : '–',
        avg != null ? safeRound(avg, 1) : '–',
        ratio ?? '–',
        pv1perDay != null ? safeRound(pv1perDay, 1) : '–',
        pv2perDay != null ? safeRound(pv2perDay, 1) : '–',
        cur.bemerkung ?? '–',
      ]);

    } else if (key === 'wasser') {
      if (cur.zaehler != null && prv.zaehler != null) {
        const dz = parseFloat(cur.zaehler) - parseFloat(prv.zaehler);
        delta = Math.round(dz * 1000) / 1000;
        if (days > 0) perDay = Math.round(dz / days * 100) / 100;
      }
      rows.push([
        fmtDateStr(cur.datum),
        days > 0 ? safeRound(days, 0) : '–',
        cur.zaehler != null ? safeRound(cur.zaehler, 1) : '–',
        delta != null ? safeRound(delta, 2) : '–',
        perDay != null ? safeRound(perDay, 2) : '–',
        avg != null ? safeRound(avg, 3) : '–',
        cur.ph     != null ? safeRound(cur.ph,     1) : '–',
        cur.haerte != null ? safeRound(cur.haerte,  0) : '–',
        cur.druck  != null ? safeRound(cur.druck,   1) : '–',
        cur.bemerkung ?? '–',
      ]);

    } else if (key === 'heizung') {
      const dz = parseFloat(cur.zaehler) - parseFloat(prv.zaehler);
      delta = Math.round(dz * 1000) / 1000;
      if (days > 0) perDay = Math.round(dz / days * 10) / 10;
      rows.push([
        fmtDateStr(cur.datum),
        days > 0 ? safeRound(days, 0) : '–',
        safeRound(cur.zaehler, 0),
        safeRound(delta, 0),
        safeRound(perDay, 1),
        avg != null ? safeRound(avg, 1) : '–',
        cur.druck != null ? safeRound(cur.druck, 1) : '–',
        cur.bemerkung ?? '–',
      ]);

    } else {
      // wallbox + Fallback
      const dz = parseFloat(cur.zaehler) - parseFloat(prv.zaehler);
      delta = Math.round(dz * 1000) / 1000;
      if (days > 0) perDay = Math.round(dz / days * 10) / 10;
      rows.push([
        fmtDateStr(cur.datum),
        days > 0 ? safeRound(days, 0) : '–',
        safeRound(cur.zaehler, 0),
        safeRound(delta, 0),
        safeRound(perDay, 1),
        avg != null ? safeRound(avg, 1) : '–',
        cur.bemerkung ?? '–',
      ]);
    }

    idxs.push(start + i);
  }

  return { rows: rows.slice(-count), idxs: idxs.slice(-count), hasMore: start > 0 };
}

// ── Plausibilitätsprüfung ─────────────────────────────────────

function L(key) {
  return _data?.limits?.[key] ?? DEFAULT_LIMITS[key];
}

function validateEntry(tabKey, entry, prev) {
  const warnings = [];
  const errors   = [];

  if (tabKey === 'strom') {
    if (prev) {
      if (entry.zaehler < prev.zaehler) {
        warnings.push(`Zählerstand (${entry.zaehler} kWh) niedriger als letzter Eintrag (${prev.zaehler} kWh) – Zähler getauscht?`);
      }
      const days = dateDiffDays(prev.datum, entry.datum);
      if (days > 0) {
        const delta  = entry.zaehler - prev.zaehler;
        const perDay = delta / days;
        if (perDay > L('strom_max_per_day')) {
          warnings.push(`Verbrauch ${safeRound(perDay, 1)} kWh/Tag liegt über dem Grenzwert von ${L('strom_max_per_day')} kWh/Tag`);
        } else if (delta >= 0 && perDay < L('strom_min_per_day')) {
          warnings.push(`Verbrauch ${safeRound(perDay, 1)} kWh/Tag liegt unter dem Grenzwert von ${L('strom_min_per_day')} kWh/Tag`);
        }
      }
    }
  }

  if (tabKey === 'pv') {
    if (prev) {
      if (entry.zaehler < prev.zaehler) {
        warnings.push(`PV-Zähler (${entry.zaehler} kWh) niedriger als letzter Eintrag (${prev.zaehler} kWh) – Wert prüfen`);
      }
      const days = dateDiffDays(prev.datum, entry.datum);
      if (days > 0) {
        const delta  = entry.zaehler - prev.zaehler;
        const perDay = delta / days;
        if (perDay > L('pv_max_per_day')) {
          warnings.push(`PV-Erzeugung ${safeRound(perDay, 1)} kWh/Tag liegt über dem Grenzwert von ${L('pv_max_per_day')} kWh/Tag – Wert prüfen`);
        }
        if (entry.pv1 != null && prev.pv1 != null) {
          const pv1Delta = entry.pv1 - prev.pv1;
          if (pv1Delta > delta) {
            errors.push(`PV1-Delta (${safeRound(pv1Delta, 0)} kWh) ist größer als Gesamt-Delta (${safeRound(delta, 0)} kWh) – nicht möglich`);
          }
        }
      }
    }
  }

  if (tabKey === 'wasser') {
    if (prev && entry.zaehler < prev.zaehler) {
      warnings.push(`Wasserstand (${entry.zaehler} m³) niedriger als letzter Eintrag (${prev.zaehler} m³) – Rückfluss oder Fehler?`);
    }
    if (entry.druck != null) {
      if (entry.druck > L('wasser_druck_max')) {
        warnings.push(`Wasserdruck ${entry.druck} bar überschreitet ${L('wasser_druck_max')} bar. Optimal: 1,8–2,0 bar – höherer Druck kann Folgeprobleme am Heizsystem verursachen`);
      } else if (entry.druck < L('wasser_druck_min')) {
        warnings.push(`Wasserdruck ${entry.druck} bar liegt unter ${L('wasser_druck_min')} bar – Versorgungsproblem prüfen`);
      }
    }
    if (entry.ph != null && (entry.ph < L('wasser_ph_min') || entry.ph > L('wasser_ph_max'))) {
      warnings.push(`pH-Wert ${entry.ph} liegt außerhalb des Normalbereichs (${L('wasser_ph_min')}–${L('wasser_ph_max')})`);
    }
  }

  if (tabKey === 'heizung') {
    if (prev) {
      if (entry.zaehler < prev.zaehler) {
        warnings.push(`Volllast-Stunden (${entry.zaehler} h) niedriger als letzter Eintrag (${prev.zaehler} h) – Zähler getauscht?`);
      }
      const days  = dateDiffDays(prev.datum, entry.datum);
      const delta = entry.zaehler - prev.zaehler;
      if (days > 0 && delta > days * 24) {
        errors.push(`Volllast-Stunden-Delta (${safeRound(delta, 1)} h) größer als vergangene Zeit (${safeRound(days * 24, 0)} h) – nicht möglich`);
      }
    }
    if (entry.druck != null) {
      if (entry.druck < L('heizung_druck_min')) {
        warnings.push(`Anlagendruck ${entry.druck} bar liegt unter ${L('heizung_druck_min')} bar – Anlage nachfüllen!`);
      } else if (entry.druck > L('heizung_druck_max')) {
        warnings.push(`Anlagendruck ${entry.druck} bar überschreitet ${L('heizung_druck_max')} bar – Überdruckventil prüfen`);
      }
    }
  }

  if (tabKey === 'wallbox') {
    if (prev) {
      if (entry.zaehler < prev.zaehler) {
        warnings.push(`Wallbox-Zähler (${entry.zaehler} kWh) niedriger als letzter Eintrag (${prev.zaehler} kWh) – Wert prüfen`);
      }
      const days = dateDiffDays(prev.datum, entry.datum);
      if (days > 0) {
        const delta  = entry.zaehler - prev.zaehler;
        const perDay = delta / days;
        if (perDay > L('wallbox_max_per_day')) {
          warnings.push(`Wallbox-Verbrauch ${safeRound(perDay, 1)} kWh/Tag überschreitet ${L('wallbox_max_per_day')} kWh/Tag`);
        }
      }
    }
  }

  if (tabKey === 'maschinen') {
    if (entry.kosten != null && entry.kosten > L('maschinen_kosten_max')) {
      warnings.push(`Kosten ${safeRound(entry.kosten, 2)} € überschreiten ${L('maschinen_kosten_max')} € – versehentlich zu viele Nullen?`);
    }
  }

  return { warnings, errors };
}

// ── Anzeige-Helfer ────────────────────────────────────────────

const $ = id => document.getElementById(id);

function esc(v) {
  return String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

function setStatus(msg, art = '', id = 'status') {
  const el = $(id);
  if (el) { el.textContent = msg; el.className = 'status ' + art; }
}

function zahl(text) {
  let s = text.replace(/\s/g, '');
  if (s.includes(',')) s = s.replace(/\./g, '').replace(',', '.');   // 1.234,5 → 1234.5
  return /^-?\d*\.?\d+$/.test(s) ? parseFloat(s) : NaN;
}

function heute() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

// Eigene Rückfrage statt confirm()/alert(): true = ja, Escape oder Tipp daneben = nein
function frage(text, { ja = 'OK', nein = 'Abbrechen', gefahr = false } = {}) {
  const ov = $('frage'), bJa = $('frage-ja'), bNein = $('frage-nein');
  $('frage-text').textContent = text;
  bJa.textContent = ja;
  bJa.className = 'btn ' + (gefahr ? 'rot' : 'haupt');
  bNein.textContent = nein || '';
  bNein.style.display = nein ? '' : 'none';
  ov.classList.add('show');
  bJa.focus();
  return new Promise(resolve => {
    const fertig = wert => {
      ov.classList.remove('show');
      ov.onclick = bJa.onclick = bNein.onclick = null;
      document.removeEventListener('keydown', taste, true);
      resolve(wert);
    };
    const taste = e => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); fertig(false); } };
    document.addEventListener('keydown', taste, true);
    bJa.onclick   = () => fertig(true);
    bNein.onclick = () => fertig(false);
    ov.onclick    = e => { if (e.target === ov) fertig(false); };
  });
}

// ── Fenster (Info, Einstellungen): Zurück schließt das Fenster, nicht die App ──

const OVERLAYS = { info: 'info-overlay', einst: 'einst-overlay' };
function overlayOffen(n) { return $(OVERLAYS[n]).classList.contains('show'); }
function zeigeOverlay(n, an) {
  $(OVERLAYS[n]).classList.toggle('show', an);
  if (n === 'einst') $('btn-einst')?.setAttribute('aria-expanded', String(an));
}
function oeffneOverlay(n) {
  if (Object.keys(OVERLAYS).some(overlayOffen)) return;
  history.pushState({ ov: n }, '');
  zeigeOverlay(n, true);
}
function schliesseOverlay(n) {
  if (!overlayOffen(n)) return;
  zeigeOverlay(n, false);
  if (history.state && history.state.ov === n) history.back();
}
window.addEventListener('popstate', e => {
  const ov = (e.state || {}).ov || null;
  for (const n of Object.keys(OVERLAYS)) {
    if ((ov === n) === overlayOffen(n)) continue;
    if (ov === n && n === 'einst') renderSettings();   // Vorwärts: Werte frisch einsetzen
    zeigeOverlay(n, ov === n);
  }
});
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') Object.keys(OVERLAYS).filter(overlayOffen).forEach(schliesseOverlay);
});

// ── Einstellungen ─────────────────────────────────────────────

function oeffneEinstellungen() {
  if (overlayOffen('einst')) { schliesseOverlay('einst'); return; }
  renderSettings();
  oeffneOverlay('einst');
}

function renderSettings() {
  let html = `
    <div class="theme-switch-row">
      <span>Dunkelmodus</span>
      <button class="theme-switch" id="theme-toggle" role="switch" aria-checked="false" aria-label="Dunkelmodus" onclick="toggleTheme()"><span class="theme-switch-knob"></span></button>
    </div>
    <h3 class="band">Grenzwerte</h3>
    <p class="erl">Außerhalb dieser Werte fragt die App vor dem Speichern nach</p>
    <div class="zeile grenzen">`;
  for (const item of LIMIT_LABELS) {
    html += `<div class="feld"><label for="lim-${item.key}">${item.label}${item.unit ? ' (' + item.unit + ')' : ''}</label>
      <input id="lim-${item.key}" type="text" inputmode="decimal" autocomplete="off" value="${esc(L(item.key))}"></div>`;
  }
  html += `</div>
    <div class="knoepfe">
      <button class="btn" onclick="schliesseOverlay('einst')">Abbrechen</button>
      <button class="btn haupt" onclick="saveSettings()">Speichern</button>
    </div>
    <div class="knoepfe"><button class="btn" onclick="resetLimits()">Standardwerte einsetzen</button></div>
    <div class="status" id="einst-status" role="status"></div>`;
  $('einst-body').innerHTML = html;
  initThemeToggle();
}

// ── Dark-/Hell-Modus-Umschalter ─────────────────────────────────
function getStoredTheme() {
  try { return localStorage.getItem('messwerte_theme'); } catch (e) { return null; }
}
function systemPrefersDark() {
  return !!(window.matchMedia && window.matchMedia('(prefers-color-scheme: dark)').matches);
}
function applyTheme(theme) {
  if (theme === 'light' || theme === 'dark') document.documentElement.setAttribute('data-theme', theme);
  else document.documentElement.removeAttribute('data-theme');
  const dark = theme === 'light' ? false : theme === 'dark' ? true : systemPrefersDark();
  const meta = $('theme-color-meta');
  if (meta) meta.setAttribute('content', dark ? '#1c1c1e' : '#f2f2f7');
}
function toggleTheme() {
  const btn = $('theme-toggle');
  const next = btn.getAttribute('aria-checked') === 'true' ? 'light' : 'dark';
  btn.setAttribute('aria-checked', next === 'dark' ? 'true' : 'false');
  try { localStorage.setItem('messwerte_theme', next); } catch (e) {}
  applyTheme(next);
}
function initThemeToggle() {
  const btn = $('theme-toggle');
  if (!btn) return;
  const effective = getStoredTheme() || (systemPrefersDark() ? 'dark' : 'light');
  btn.setAttribute('aria-checked', effective === 'dark' ? 'true' : 'false');
}

async function saveSettings() {
  if (_saving) return;
  const limits = {};
  for (const item of LIMIT_LABELS) {
    const v = zahl($('lim-' + item.key).value);
    if (isNaN(v)) { setStatus('Ungültiger Wert: ' + item.label, 'err', 'einst-status'); return; }
    limits[item.key] = v;
  }
  _saving = true;
  setStatus('Speichert …', '', 'einst-status');
  try {
    await aendereDaten(d => { d.limits = limits; });
    setStatus('Gespeichert', 'ok', 'einst-status');
    setTimeout(() => schliesseOverlay('einst'), 600);
  } catch (e) {
    await fehlerZeigen(e, 'einst-status');
  } finally { _saving = false; }
}

async function fehlerZeigen(e, id = 'status') {
  try {
    const msg = e instanceof Konflikt ? await konfliktLoesen(TABS[tabIdx].key) : e.message.slice(0, 120);
    setStatus(msg, 'err', id);
  } catch (e2) { setStatus(e2.message.slice(0, 120), 'err', id); }
}

async function resetLimits() {
  if (!await frage('Alle Grenzwerte auf die Standardwerte setzen? Gespeichert wird erst mit „Speichern“', { ja: 'Einsetzen' })) return;
  for (const item of LIMIT_LABELS) {
    const el = $('lim-' + item.key);
    if (el) el.value = DEFAULT_LIMITS[item.key];
  }
}

// ── Setup screen ─────────────────────────────────────────────

function renderSetup() {
  $('root').innerHTML = `
    <div class="setup">
      <img src="icon.svg" alt="">
      <h1>Messdaten</h1>
      <p>Einmal mit Dropbox verbinden, danach öffnet die App direkt</p>
      <button class="btn haupt" onclick="startAuth()">Mit Dropbox verbinden</button>
    </div>`;
}

// ── App shell ────────────────────────────────────────────────

function renderApp() {
  $('root').innerHTML = `
    <div id="app">
      <div class="app-header">
        <img src="icon.svg" alt="">
        <span class="app-header-title">Messdaten</span>
        <div class="kopf-knoepfe">
          <button class="kopf-btn" id="btn-refresh" onclick="aktualisieren()" aria-label="Aktualisieren" title="Aktualisieren">${icon('refresh', 18)}</button>
          <button class="kopf-btn" id="btn-einst" onclick="oeffneEinstellungen()" aria-label="Einstellungen" title="Einstellungen" aria-expanded="false">${icon('settings', 18)}</button>
          <button class="kopf-btn text" onclick="oeffneOverlay('info')">Info</button>
        </div>
      </div>
      <div class="scroll" id="scroll">
        <div class="innen">
          <div class="card" id="form-card"></div>
          <div class="card" id="recent-section">
            <h2 class="band">Letzte Einträge</h2>
            <p class="erl">Zum Bearbeiten antippen</p>
            <div class="recent-table" id="recent-table">Lädt …</div>
          </div>
        </div>
        <button class="back-top" id="back-top" aria-label="Nach oben" onclick="document.getElementById('scroll').scrollTo({top:0,behavior:'smooth'})">${icon('up', 20)}</button>
      </div>
      <nav class="tab-bar" id="tab-bar"></nav>
    </div>`;
  $('app-version').textContent = `Version ${APP_VERSION} · ${APP_DATUM} · a sEpp-App`;
  renderTabBar();
  renderForm();
  initGesten();
}

function renderTabBar() {
  $('tab-bar').innerHTML = TABS.map((t, i) =>
    `<button class="tab-btn${i === tabIdx ? ' active' : ''}" onclick="switchTab(${i})"${i === tabIdx ? ' aria-current="page"' : ''}>${icon(t.icon)}<span>${t.label}</span></button>`
  ).join('');
}

async function switchTab(i) {
  if (_saving) return;
  if (i !== tabIdx && formGeaendert()
      && !await frage('Die Eingaben sind noch nicht gespeichert. Verwerfen?', { ja: 'Verwerfen', gefahr: true })) return;
  tabIdx = i;
  editIdx = null;
  recentCount = 10;
  renderTabBar();
  renderForm();
  $('scroll').scrollTop = 0;
  loadRecent();
}

// ── Form ─────────────────────────────────────────────────────

let _formStart = '';

function feldHtml(f) {
  if (f === 'datum') {
    return `<div class="feld datum"><label for="f-datum">Datum</label><input type="date" id="f-datum" value="${heute()}"></div>`;
  }
  const label = `<label for="f-${f.key}">${f.label}${f.req ? ' <span class="req">*</span>' : ''}</label>`;
  const leer  = f.req ? '' : 'freiwillig';
  if (f.key === 'bemerkung') {
    return `<div class="feld text">${label}<textarea id="f-bemerkung" class="auto-grow" rows="1" placeholder="${leer}"></textarea></div>`;
  }
  if (f.key === 'kategorie') {
    return `<div class="feld text">${label}<input id="f-kategorie" type="text" autocomplete="off" autocorrect="off" spellcheck="false" oninput="onKatInput(this)"></div>`;
  }
  return `<div class="feld ${f.type === 'decimal' ? 'num' : 'text kurz'}">${label}<input id="f-${f.key}" type="text" autocomplete="off" inputmode="${f.type === 'decimal' ? 'decimal' : 'text'}" placeholder="${leer}"></div>`;
}

function renderForm() {
  const tab    = TABS[tabIdx];
  const isEdit = editIdx !== null;
  let html = isEdit ? '<h2 class="band blau">Eintrag bearbeiten</h2>' : '';
  for (const z of tab.zeilen) {
    html += `<div class="zeile">${z.map(feldHtml).join('')}</div>`;
    if (z.some(f => f.key === 'kategorie')) html += '<div id="kat-bar" class="suggestion-bar" style="display:none"></div>';
  }
  html += '<div class="knoepfe">';
  if (isEdit) html += '<button class="btn rot-rand" onclick="deleteEntry()">Löschen</button>';
  html += `<button class="btn" onclick="cancelEdit()">Abbrechen</button>
    <button class="btn haupt" onclick="onSubmit()">${isEdit ? 'Speichern' : 'Eintragen'}</button></div>
    <div class="status" id="status" role="status"></div>`;
  $('form-card').innerHTML = html;
  _formStart = formStand();
}

function formStand() {
  return [...document.querySelectorAll('#form-card input, #form-card textarea')].map(e => e.value).join('\u0000');
}
function formGeaendert() { return !!$('form-card') && formStand() !== _formStart; }

// ── Kategorie autocomplete ────────────────────────────────────

function onKatInput(inp) {
  const prefix = inp.value.trim().toLowerCase();
  const bar    = $('kat-bar');
  if (!bar) return;
  const matches = prefix ? katCategories.filter(c => c.toLowerCase().startsWith(prefix)) : [];
  bar.textContent = '';
  for (const c of matches) {
    const b = document.createElement('button');
    b.className = 'suggestion-chip';
    b.textContent = c;
    b.onclick = () => { inp.value = c; inp.focus(); bar.style.display = 'none'; };
    bar.append(b);
  }
  bar.style.display = matches.length ? 'flex' : 'none';
}

// ── Render recent table ───────────────────────────────────────

function renderRecentTable(tab, rows, idxs, hasMore) {
  const hdrs    = tab.headers;
  const isMasch = tab.key === 'maschinen';
  const lastIdx = hdrs.length - 1;
  const colClass = i => i === 0 ? 'col-date'
    : isMasch && i === 1 ? 'col-kat'
    : isMasch && i === 2 ? 'col-thema'
    : i === lastIdx ? 'col-rem' : 'col-num';

  let html = '<div class="tab-scroll"><table class="rt"><thead><tr>';
  hdrs.forEach((h, i) => { html += `<th class="${colClass(i)}">${h}</th>`; });
  html += '</tr></thead><tbody>';
  for (let i = rows.length - 1; i >= 0; i--) {
    const idx = idxs[i];
    html += `<tr class="rt-row${idx === editIdx ? ' rt-editing' : ''}" data-idx="${idx}" onclick="startEdit(${idx})">`;
    rows[i].forEach((v, ci) => { html += `<td class="${colClass(ci)}">${esc(v ?? '–')}</td>`; });
    html += '</tr>';
  }
  html += '</tbody></table></div>';
  if (hasMore) {
    html += '<div class="knoepfe"><button class="btn" onclick="loadMore()">Mehr anzeigen</button><button class="btn" onclick="loadAll()">Alle anzeigen</button></div>';
  }
  return html;
}

// ── Load recent ──────────────────────────────────────────────

async function loadRecent() {
  const tab = TABS[tabIdx];
  const tbl = $('recent-table');
  if (!tbl) return;
  try {
    if (!_data) { tbl.textContent = 'Lädt …'; await loadData(); }
    if (TABS[tabIdx] !== tab) return;        // inzwischen anderer Reiter
    const entries = _data[tab.key] || [];
    if (tab.key === 'maschinen') {
      katCategories = [...new Set(entries.map(e => e.kategorie).filter(Boolean))].sort();
    }
    const { rows, idxs, hasMore } = recentRowsJson(entries, tab.key, recentCount);
    if (rows.length) tbl.innerHTML = renderRecentTable(tab, rows, idxs, hasMore);
    else tbl.textContent = 'Noch keine Einträge';
  } catch (e) {
    tbl.textContent = e.message;
  }
}

function loadMore() { recentCount += 20; loadRecent(); }
function loadAll()  { recentCount = 9999; loadRecent(); }

// ── Edit existing entry ──────────────────────────────────────

async function startEdit(idx) {
  if (_saving || !_data) return;
  if (formGeaendert()
      && !await frage('Die Eingaben sind noch nicht gespeichert. Verwerfen?', { ja: 'Verwerfen', gefahr: true })) return;
  const tab   = TABS[tabIdx];
  const entry = (_data[tab.key] || [])[idx];
  if (!entry) return;
  editIdx = idx;
  renderForm();
  if (entry.datum) $('f-datum').value = entry.datum;
  for (const f of tab.fields) {
    const el = $('f-' + f.key);
    if (el && entry[f.key] != null) {
      el.value = String(entry[f.key]);
      if (el.tagName === 'TEXTAREA') wachsen(el);
    }
  }
  _formStart = formStand();
  updateEditHighlight();
  $('scroll').scrollTo({ top: 0, behavior: 'smooth' });
}

function cancelEdit() {
  if (_saving) return;
  editIdx = null;
  renderForm();
  updateEditHighlight();
}

function updateEditHighlight() {
  document.querySelectorAll('.rt-row').forEach(tr => {
    tr.classList.toggle('rt-editing', +tr.dataset.idx === editIdx);
  });
}

// ── Delete entry ─────────────────────────────────────────────

async function deleteEntry() {
  if (_saving || editIdx === null) return;
  const key = TABS[tabIdx].key;
  const datum = _data[key][editIdx].datum;
  if (!await frage(`Eintrag vom ${fmtDateStr(datum)} löschen? Das lässt sich nicht rückgängig machen`, { ja: 'Löschen', gefahr: true })) return;
  if (_saving || editIdx === null) return;
  _saving = true;
  const delIdx = editIdx;
  setStatus('Löscht …');
  try {
    await aendereDaten(d => {
      const arr = d[key];
      arr.splice(delIdx, 1);
      if (key === 'strom' && arr.length) {
        if (delIdx === 0) arr[0].zaehler_ges = arr[0].zaehler;
        recalcStromGes(arr, delIdx);
      }
    });
    editIdx = null;
    renderForm();
    setStatus('Eintrag gelöscht', 'ok');
    loadRecent();
  } catch (e) {
    await fehlerZeigen(e);
  } finally { _saving = false; }
}

// ── Submit ───────────────────────────────────────────────────

async function onSubmit() {
  if (_saving) return;
  _saving = true;
  const tab    = TABS[tabIdx];
  const isEdit = editIdx !== null;
  try {
    const dateStr = $('f-datum').value;
    if (!dateStr) { setStatus('Datum fehlt', 'err'); return; }

    const werte = { datum: dateStr };
    for (const f of tab.fields) {
      const v = $('f-' + f.key).value.trim();
      if (f.req && !v) { setStatus(f.label + ' fehlt', 'err'); return; }
      if (f.type === 'decimal' && v) {
        const n = zahl(v);
        if (isNaN(n)) { setStatus(f.label + ': keine gültige Zahl', 'err'); return; }
        werte[f.key] = n;
      } else {
        werte[f.key] = v || null;
      }
    }

    setStatus('Speichert …');
    if (!_data) await loadData();
    const arr  = _data[tab.key];
    const ohne = isEdit ? editIdx : null;

    if (!isEdit && arr.some(e => e.datum === dateStr)
        && !await frage(`Für ${fmtDateStr(dateStr)} gibt es schon einen Eintrag. Trotzdem speichern?`, { ja: 'Speichern' })) {
      setStatus('');
      return;
    }

    const prev = vorgaenger(arr, dateStr, ohne);
    const { warnings, errors } = validateEntry(tab.key, werte, prev);
    if (errors.length) { setStatus(errors[0], 'err'); return; }
    if (warnings.length && !await frage(warnings.join('\n\n') + '\n\nTrotzdem speichern?', { ja: 'Speichern' })) {
      setStatus('');
      return;
    }

    // Strom: fortlaufender Gesamtzähler über Zählertausche hinweg
    if (tab.key === 'strom') {
      if (!prev) werte.zaehler_ges = werte.zaehler;
      else if (prev.zaehler == null) werte.zaehler_ges = (prev.zaehler_ges ?? 0) + werte.zaehler;
      else werte.zaehler_ges = (prev.zaehler_ges ?? prev.zaehler) + (werte.zaehler - prev.zaehler);
    }

    await aendereDaten(d => {
      const a = d[tab.key];
      const entry = isEdit ? { ...a[ohne], ...werte } : werte;   // Felder ohne Eingabe (PV zaehler_ges) bleiben erhalten
      if (isEdit) a[ohne] = entry; else a.push(entry);
      a.sort((x, y) => (x.datum < y.datum ? -1 : x.datum > y.datum ? 1 : 0));
      if (tab.key === 'strom') recalcStromGes(a, isEdit ? Math.min(ohne, a.indexOf(entry)) : a.indexOf(entry));
    });

    editIdx = null;
    renderForm();
    if (!isEdit) { $('f-datum').value = dateStr; _formStart = formStand(); }
    setStatus(isEdit ? 'Eintrag aktualisiert' : 'Eintrag gespeichert', 'ok');
    loadRecent();
  } catch (e) {
    await fehlerZeigen(e);
  } finally {
    _saving = false;
  }
}

// ── Aktualisieren: Daten neu laden, neue App-Version holen ────

let _ptrTimer = null;
function meldung(text, ms = 0) {
  clearTimeout(_ptrTimer);
  $('ptr').textContent = text;
  $('ptr').classList.add('show');
  if (ms) _ptrTimer = setTimeout(() => $('ptr').classList.remove('show'), ms);
}
function meldungWeg() { $('ptr').classList.remove('show'); }

function vNum(v) { const [a, b] = String(v).split('.'); return +a * 1000 + +(b || 0); }

async function neueVersion() {
  const { r, text } = await fetchMitFrist('./index.html', { cache: 'no-cache' }, 8000);
  const m = r.ok && /app\.js\?v=([\d.]+)/.exec(text);
  return !!m && vNum(m[1]) > vNum(APP_VERSION) ? m[1] : null;
}

function beschaeftigt() {
  return _saving || editIdx !== null || formGeaendert() || Object.keys(OVERLAYS).some(overlayOffen)
    || $('frage').classList.contains('show') || /^(INPUT|TEXTAREA)$/.test(document.activeElement?.tagName || '');
}

// Höchstens einmal je Version neu laden, sonst drohte eine Schleife
function neuLaden(v) {
  try {
    if (sessionStorage.getItem('messwerte_neu') === v) return false;
    sessionStorage.setItem('messwerte_neu', v);
  } catch (e) { return false; }
  location.reload();
  return true;
}

let _laedt = false, _nochmal = false;
async function aktualisieren() {
  if (_laedt || _saving) return;
  if (editIdx !== null) { meldung('Bitte erst den Eintrag speichern oder abbrechen', 3000); return; }
  _laedt = true;
  $('btn-refresh').classList.add('spinning');
  meldung('Aktualisiert …');
  try {
    const v = await neueVersion().catch(() => null);
    if (v && !formGeaendert() && neuLaden(v)) return;
    await loadData();
    await loadRecent();
    meldung('Aktualisiert', 1200);
  } catch (e) {
    meldung(e.message.slice(0, 90), 3500);
  } finally {
    _laedt = false;
    $('btn-refresh')?.classList.remove('spinning');
  }
}

// Beim Zurückkehren in die App: still prüfen, nie während einer Eingabe
async function autoPruefen() {
  if (_laedt) { _nochmal = true; return; }   // läuft schon: danach noch einmal, nichts auslassen
  if (document.visibilityState !== 'visible' || !isConnected() || !$('app') || beschaeftigt()) return;
  _laedt = true;
  try {
    const v = await neueVersion().catch(() => null);
    if (beschaeftigt()) return;
    if (v && neuLaden(v)) return;
    const token = await getToken();
    const { json, rev } = await jsonDownload(token);
    if (!json || rev === _rev || beschaeftigt()) return;
    await loadData();
    if (!beschaeftigt()) loadRecent();
  } catch (e) { /* offline: Anzeige bleibt, nächster Versuch beim nächsten Öffnen */ }
  finally {
    _laedt = false;
    if (_nochmal) { _nochmal = false; autoPruefen(); }
  }
}

// ── Gesten: Wischen zwischen Reitern, Herunterziehen ──────────

function initGesten() {
  const el = $('scroll');
  let x = 0, y = 0, aktiv = false, ziehen = false, wischen = false;
  el.addEventListener('scroll', () => $('back-top').classList.toggle('vis', el.scrollTop > 300), { passive: true });
  el.addEventListener('touchstart', e => {
    aktiv = e.touches.length === 1;
    x = e.touches[0].clientX; y = e.touches[0].clientY;
    ziehen  = aktiv && el.scrollTop <= 0;
    // In Tabelle, Vorschlägen und Feldern gehört das Wischen dem Element selbst
    wischen = aktiv && !e.target.closest('.tab-scroll, .suggestion-bar, input, textarea');
  }, { passive: true });
  el.addEventListener('touchmove', e => {
    if (!ziehen) return;
    const dy = e.touches[0].clientY - y, dx = Math.abs(e.touches[0].clientX - x);
    if (dy > 50 && dy > dx * 2) meldung('Zum Aktualisieren ziehen');
    else if (!_laedt) meldungWeg();
  }, { passive: true });
  el.addEventListener('touchend', e => {
    if (!aktiv) return;
    aktiv = false;
    const dx = e.changedTouches[0].clientX - x, dy = e.changedTouches[0].clientY - y;
    if (ziehen && dy > 80 && dy > Math.abs(dx) * 2) { aktualisieren(); return; }
    if (ziehen && !_laedt) meldungWeg();
    if (!wischen || Math.abs(dx) < 60 || Math.abs(dx) < Math.abs(dy) * 1.5) return;
    const ziel = tabIdx + (dx < 0 ? 1 : -1);
    if (ziel >= 0 && ziel < TABS.length) switchTab(ziel);
  }, { passive: true });
  el.addEventListener('touchcancel', () => { aktiv = false; if (!_laedt) meldungWeg(); }, { passive: true });
}

// ── Init ─────────────────────────────────────────────────────

function wachsen(el) {
  el.style.height = 'auto';
  el.style.height = Math.max(36, el.scrollHeight + 2) + 'px';
}
document.addEventListener('input', e => { if (e.target.classList.contains('auto-grow')) wachsen(e.target); });
document.addEventListener('visibilitychange', autoPruefen);

async function init() {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
  if (location.search.includes('code=')) await handleCallback();
  history.replaceState({ ov: null }, '');
  if (isConnected()) {
    renderApp();
    await loadRecent();
    autoPruefen();
  } else {
    renderSetup();
  }
}

init();
