'use strict';

// ── Config ────────────────────────────────────────────────────
const DROPBOX_JSON_PATH = '/Apps/Claude/Messdaten/messdaten.json';
const APP_KEY           = 's2ggv6zysmzn7fa';
const APP_VERSION       = 'v17';

const TABS = [
  {
    key: 'strom', label: '⚡ Strom',
    fields: [
      { key: 'zaehler',   label: 'Zählerstand (kWh)', type: 'decimal', req: true  },
      { key: 'bemerkung', label: 'Bemerkung',           type: 'text',   req: false },
    ],
    headers:     ['Datum', 'Tage', 'Zähler neu', 'Zähler ges.', 'Δ kWh', 'kWh/Tag', 'Ø kWh/Tag', 'Bemerkung'],
    desktopOnly: [1, 6, 7],
  },
  {
    key: 'pv', label: '☀️ PV',
    fields: [
      { key: 'zaehler',   label: 'Zähler gesamt (kWh)',   type: 'decimal', req: true  },
      { key: 'pv1',       label: 'PV1 Zähler (optional)', type: 'decimal', req: false },
      { key: 'bemerkung', label: 'Bemerkung',              type: 'text',   req: false },
    ],
    headers:     ['Datum', 'Tage', 'Zähler', 'Δ kWh', 'kWh/Tag', 'Ø kWh/Tag', 'PV1/2%', 'PV1/Tag', 'PV2/Tag', 'Bemerkung'],
    desktopOnly: [1, 5, 6, 7, 8, 9],
  },
  {
    key: 'wasser', label: '💧 Wasser',
    fields: [
      { key: 'zaehler',   label: 'Wasserstand (m³)', type: 'decimal', req: true  },
      { key: 'ph',        label: 'pH-Wert',           type: 'decimal', req: false },
      { key: 'haerte',    label: 'Härte (°dH)',       type: 'decimal', req: false },
      { key: 'druck',     label: 'Druck (bar)',        type: 'decimal', req: false },
      { key: 'bemerkung', label: 'Bemerkung',          type: 'text',   req: false },
    ],
    headers:     ['Datum', 'Tage', 'm³', 'Δ m³', 'm³/Tag', 'Ø m³/Tag', 'pH', 'Härte', 'Druck', 'Bemerkung'],
    desktopOnly: [1, 5, 6, 7, 8, 9],
  },
  {
    key: 'heizung', label: '🔥 Heizung',
    fields: [
      { key: 'zaehler',   label: 'Volllast-Stunden', type: 'decimal', req: true  },
      { key: 'druck',     label: 'Druck (bar)',        type: 'decimal', req: false },
      { key: 'bemerkung', label: 'Bemerkung',          type: 'text',   req: false },
    ],
    headers:     ['Datum', 'Tage', 'Std.', 'Δ Std.', 'Std/Tag', 'Ø Std/Tag', 'Druck', 'Bemerkung'],
    desktopOnly: [1, 5, 6, 7],
  },
  {
    key: 'wallbox', label: '🔌 Wallbox',
    fields: [
      { key: 'zaehler',   label: 'Zählerstand (kWh)', type: 'decimal', req: true  },
      { key: 'bemerkung', label: 'Bemerkung',           type: 'text',   req: false },
    ],
    headers:     ['Datum', 'Tage', 'Zähler', 'Δ kWh', 'kWh/Tag', 'Ø kWh/Tag', 'Bemerkung'],
    desktopOnly: [1, 5, 6],
  },
  {
    key: 'maschinen', label: '🔧 Masch.',
    fields: [
      { key: 'kategorie', label: 'Kategorie',   type: 'text',    req: true  },
      { key: 'thema',     label: 'Thema',        type: 'text',    req: false },
      { key: 'zaehler',   label: 'Betriebsstd.', type: 'decimal', req: false },
      { key: 'kosten',    label: 'Kosten [€]',   type: 'decimal', req: false },
      { key: 'bemerkung', label: 'Bemerkung',     type: 'text',   req: false },
    ],
    headers:     ['Datum', 'Kategorie', 'Thema', 'Betriebsstd.', 'Kosten [€]', 'Bemerkung'],
    desktopOnly: [3, 5],
  },
];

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
    alert('Auth-Fehler: Sitzungsdaten fehlen. Bitte erneut verbinden.');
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
  } catch (e) { alert('Token-Fehler: ' + e.message); }
  history.replaceState({}, '', location.pathname);
}

function isConnected() { return !!localStorage.getItem('dropbox_refresh_token'); }

function disconnect() {
  ['dropbox_access_token', 'dropbox_refresh_token', 'dropbox_expires']
    .forEach(k => localStorage.removeItem(k));
  _data = null;
  init();
}

async function applyUpdate() {
  if ('caches' in window) {
    const keys = await caches.keys();
    await Promise.all(keys.map(k => caches.delete(k)));
  }
  if ('serviceWorker' in navigator) {
    const regs = await navigator.serviceWorker.getRegistrations();
    await Promise.all(regs.map(r => r.unregister()));
  }
  location.reload(true);
}

async function getToken() {
  const exp = +localStorage.getItem('dropbox_expires');
  if (Date.now() < exp - 60_000) return localStorage.getItem('dropbox_access_token');
  const r = await fetch(TOKEN_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'refresh_token',
      refresh_token: localStorage.getItem('dropbox_refresh_token'),
      client_id: APP_KEY,
    }),
  });
  if (!r.ok) throw new Error('Token abgelaufen – bitte neu verbinden.');
  const d = await r.json();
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

async function jsonDownload(token) {
  const r = await fetch(CONTENT + '/files/download', {
    method: 'POST',
    headers: {
      Authorization:     'Bearer ' + token,
      'Dropbox-API-Arg': JSON.stringify({ path: DROPBOX_JSON_PATH }),
    },
  });
  if (r.status === 409) return null; // file not found
  if (!r.ok) {
    let detail;
    try { detail = (await r.json()).error_summary; } catch { detail = r.status; }
    throw new Error('Dropbox ' + r.status + ': ' + detail);
  }
  return r.json();
}

async function jsonUpload(token, data) {
  const r = await fetch(CONTENT + '/files/upload', {
    method: 'POST',
    headers: {
      Authorization:     'Bearer ' + token,
      'Content-Type':    'application/octet-stream',
      'Dropbox-API-Arg': JSON.stringify({ path: DROPBOX_JSON_PATH, mode: 'overwrite', autorename: false }),
    },
    body: new TextEncoder().encode(JSON.stringify(data)),
  });
  if (!r.ok) throw new Error('Upload fehlgeschlagen: ' + r.status);
}

// ── App state ────────────────────────────────────────────────

let tabIdx        = 0;
let katCategories = [];
let editIdx       = null;
let recentCount   = 10;
let _data         = null;
let _saving       = false;

function emptyData() {
  return { v: 1, strom: [], pv: [], wasser: [], heizung: [], wallbox: [], maschinen: [] };
}

// ── Data load / save ─────────────────────────────────────────

async function loadData() {
  const token = await getToken();
  const json  = await jsonDownload(token);
  _data = json || emptyData();
  if (!_data.wallbox) _data.wallbox = [];
  if (_data.strom?.length) recalcStromGes(_data.strom, 0);
  if (_data.pv?.length)    backfillPvGes(_data.pv);
  return _data;
}

async function saveData() {
  const token = await getToken();
  await jsonUpload(token, _data);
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

// ── PV: fehlendes zaehler_ges nachtragen, NIE vorhandene Werte
// überschreiben (Historie folgt teils anderen, älteren Rechenregeln).
// zaehler_ges = Gesamtproduktion PV1+PV2 kombiniert, daher Delta aus
// zaehler (PV2) UND pv1 zusammen, nicht nur aus zaehler wie bei Strom.
function backfillPvGes(arr) {
  for (let i = 1; i < arr.length; i++) {
    const cur = arr[i];
    if (cur.zaehler_ges != null) continue;
    let j = i - 1;
    while (j >= 0 && arr[j].zaehler_ges == null) j--;
    if (j < 0) continue;
    const prev = arr[j];
    if (cur.zaehler == null || prev.zaehler == null) continue;
    const zd = cur.zaehler - prev.zaehler;
    const pd = (cur.pv1 != null && prev.pv1 != null) ? (cur.pv1 - prev.pv1) : 0;
    cur.zaehler_ges = prev.zaehler_ges + zd + pd;
  }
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
  if (key === 'strom' || key === 'pv') {
    const curG   = cur.zaehler_ges   ?? cur.zaehler;
    const firstG = first.zaehler_ges ?? first.zaehler;
    if (curG == null || firstG == null) return null;
    return Math.round((curG - firstG) / totalDays * 10) / 10;
  }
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
      let ratio = null, pv1perDay = null, pv2perDay = null;
      // Gesamt-Delta: zaehler_ges bevorzugt (überbrückt Zählertausch)
      const curG_pv = cur.zaehler_ges ?? cur.zaehler;
      const prvG_pv = prv.zaehler_ges ?? prv.zaehler;
      if (curG_pv != null && prvG_pv != null) {
        const dz = curG_pv - prvG_pv;
        delta = Math.round(dz * 1000) / 1000;
        if (days > 0) perDay = Math.round(dz / days * 10) / 10;
      }
      if (cur.pv1 != null && prv.pv1 != null) {
        const dpv1 = cur.pv1 - prv.pv1;
        if (delta != null && delta > 0) {
          const pct1 = Math.round(dpv1 / delta * 100);
          ratio = pct1 + '/' + (100 - pct1);
        }
        if (days > 0) {
          pv1perDay = Math.round(dpv1 / days * 10) / 10;
          if (cur.zaehler != null && prv.zaehler != null) {
            const dz2 = cur.zaehler - prv.zaehler;
            pv2perDay = Math.round((dz2 - dpv1) / days * 10) / 10;
          }
        }
      }
      rows.push([
        fmtDateStr(cur.datum),
        days > 0 ? safeRound(days, 0) : '–',
        cur.zaehler != null ? safeRound(cur.zaehler, 0) : '–',
        delta != null ? safeRound(delta, 0) : '–',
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

function validateEntry(tabKey, entry, arr, isEdit, curEditIdx) {
  const prevIdx = isEdit ? curEditIdx - 1 : arr.length - 1;
  const prev    = prevIdx >= 0 ? arr[prevIdx] : null;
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

// ── Settings-Tab ──────────────────────────────────────────────

function renderSettings() {
  const formCard = document.getElementById('form-card');
  const rs       = document.getElementById('recent-section');
  if (rs) rs.style.display = 'none';

  let html = `
    <div class="theme-switch-row">
      <span>Dunkelmodus</span>
      <button class="theme-switch" id="theme-toggle" role="switch" aria-checked="false" onclick="toggleTheme()"><span class="theme-switch-knob"></span></button>
    </div>`;
  html += '<h3 style="margin:14px 0 14px;font-size:15px;font-weight:600">⚙️ Grenzwerte</h3>';
  for (const item of LIMIT_LABELS) {
    const unitStr = item.unit
      ? ` <span style="color:var(--label);font-weight:400;font-size:13px">[${item.unit}]</span>`
      : '';
    html += `
      <div class="field-group">
        <label>${item.label}${unitStr}</label>
        <input id="lim-${item.key}" type="text" inputmode="decimal" value="${L(item.key)}">
      </div>`;
  }
  html += `<button class="btn-primary" onclick="saveSettings()">Grenzwerte speichern</button>`;
  html += `<button class="btn-secondary" style="margin-top:8px" onclick="resetLimits()">Standardwerte wiederherstellen</button>`;
  html += `<div class="status" id="status"></div>`;
  formCard.innerHTML = html;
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
  const meta = document.getElementById('theme-color-meta');
  if (meta) meta.setAttribute('content', dark ? '#007aff' : '#f2f2f7');
}
function toggleTheme() {
  const btn = document.getElementById('theme-toggle');
  const next = btn.getAttribute('aria-checked') === 'true' ? 'light' : 'dark';
  btn.setAttribute('aria-checked', next === 'dark' ? 'true' : 'false');
  try { localStorage.setItem('messwerte_theme', next); } catch (e) {}
  applyTheme(next);
}
function initThemeToggle() {
  const btn = document.getElementById('theme-toggle');
  if (!btn) return;
  const effective = getStoredTheme() || (systemPrefersDark() ? 'dark' : 'light');
  btn.setAttribute('aria-checked', effective === 'dark' ? 'true' : 'false');
}

async function saveSettings() {
  const status = document.getElementById('status');
  const setStatus = (msg, ok = true) => {
    if (!status) return;
    status.textContent = msg;
    status.className   = 'status ' + (ok ? 'ok' : 'err');
  };

  const limits = {};
  for (const item of LIMIT_LABELS) {
    const el = document.getElementById('lim-' + item.key);
    if (!el) continue;
    const v = parseFloat(el.value.replace(',', '.'));
    if (isNaN(v)) { setStatus('⚠️ Ungültiger Wert: ' + item.label, false); return; }
    limits[item.key] = v;
  }

  setStatus('⏳ Speichern…');
  try {
    if (!_data) await loadData();
    _data.limits = limits;
    await saveData();
    setStatus('✅ Grenzwerte gespeichert');
  } catch (e) {
    setStatus('❌ ' + e.message.slice(0, 100), false);
  }
}

function resetLimits() {
  if (!confirm('Alle Grenzwerte auf Standardwerte zurücksetzen?')) return;
  for (const item of LIMIT_LABELS) {
    const el = document.getElementById('lim-' + item.key);
    if (el) el.value = DEFAULT_LIMITS[item.key];
  }
}

// ── Setup screen ─────────────────────────────────────────────

function renderSetup() {
  document.getElementById('root').innerHTML = `
    <div class="setup">
      <div class="setup-icon"><img src="icon.svg" alt="Messdaten"></div>
      <h1>Messdaten</h1>
      <p>Einmalig mit Dropbox verbinden,<br>danach öffnet die App direkt.</p>
      <button class="btn-primary" style="width:100%;max-width:320px" onclick="startAuth()">
        Mit Dropbox verbinden →
      </button>
    </div>
  `;
}

// ── App shell ────────────────────────────────────────────────

function renderApp() {
  document.getElementById('root').innerHTML = `
    <div id="app">
      <div class="app-header">
        <img src="icon.svg" alt="">
        <span class="app-header-title">Messdaten</span>
        <button class="settings-btn${tabIdx === -1 ? ' active' : ''}" id="settings-btn" onclick="switchTab(-1)">⚙️</button>
      </div>
      <div class="scroll" id="scroll">
        <div class="card" id="form-card"></div>
        <div class="recent-section" id="recent-section">
          <div class="recent-header">LETZTE EINTRÄGE <span class="recent-hint">Eintrag antippen zum Bearbeiten</span></div>
          <div class="recent-table" id="recent-table">Lade…</div>
        </div>
        <div class="footer-links">
          <button class="link-btn" style="color:var(--blue)" onclick="applyUpdate()">🔄 Aktualisieren</button>
          <button class="link-btn" onclick="disconnect()">Dropbox trennen</button>
          <span class="app-version">${APP_VERSION}</span>
        </div>
      </div>
      <div class="tab-bar" id="tab-bar"></div>
    </div>
  `;
  renderTabBar();
  renderForm();
}

function renderTabBar() {
  let html = TABS.map((t, i) =>
    `<button class="tab-btn${i === tabIdx ? ' active' : ''}" onclick="switchTab(${i})">${t.label}</button>`
  ).join('');
  document.getElementById('tab-bar').innerHTML = html;
  const settingsBtn = document.getElementById('settings-btn');
  if (settingsBtn) settingsBtn.classList.toggle('active', tabIdx === -1);
}

function switchTab(i) {
  tabIdx = i;
  editIdx = null;
  recentCount = 10;
  renderTabBar();
  if (i === -1) {
    renderSettings();
  } else {
    const rs = document.getElementById('recent-section');
    if (rs) rs.style.display = '';
    renderForm();
    loadRecent();
  }
}

// ── Form ─────────────────────────────────────────────────────

function renderForm() {
  const tab    = TABS[tabIdx];
  if (!tab) return;
  const today  = new Date().toISOString().slice(0, 10);
  const isEdit = editIdx !== null;

  let html = `
    <div class="field-group">
      <label>Datum</label>
      <input type="date" id="f-datum" value="${today}">
    </div>`;

  for (const f of tab.fields) {
    const reqStar = f.req ? ' <span class="req">*</span>' : '';
    if (f.key === 'kategorie') {
      html += `
        <div class="field-group">
          <label>${f.label}${reqStar}</label>
          <input id="f-kategorie" type="text" autocomplete="off" autocorrect="off"
                 spellcheck="false" oninput="onKatInput(this)">
          <div id="kat-bar" class="suggestion-bar" style="display:none"></div>
        </div>`;
    } else if (f.key === 'bemerkung') {
      html += `
        <div class="field-group">
          <label>${f.label}</label>
          <textarea id="f-bemerkung" class="auto-grow" rows="1"
                    placeholder="optional"></textarea>
        </div>`;
    } else {
      html += `
        <div class="field-group">
          <label>${f.label}${reqStar}</label>
          <input id="f-${f.key}" type="text"
                 inputmode="${f.type === 'decimal' ? 'decimal' : 'text'}"
                 placeholder="${f.req ? '' : 'optional'}">
        </div>`;
    }
  }

  if (isEdit) {
    html += `<div class="edit-banner">✏️ Eintrag #${editIdx + 1} wird bearbeitet</div>`;
    html += `<button class="btn-secondary" onclick="cancelEdit()">Abbrechen</button>`;
    html += `<button class="btn-danger" onclick="deleteEntry()">🗑️ Eintrag löschen</button>`;
  }
  html += `<button class="btn-primary" onclick="onSubmit()">${isEdit ? 'Änderung speichern' : 'Eintragen'}</button>`;
  html += `<div class="status" id="status"></div>`;
  document.getElementById('form-card').innerHTML = html;
}

// ── Kategorie autocomplete ────────────────────────────────────

function onKatInput(inp) {
  const prefix = inp.value.trim().toLowerCase();
  const bar    = document.getElementById('kat-bar');
  if (!bar) return;
  if (!prefix || !katCategories.length) { bar.style.display = 'none'; return; }
  const matches = katCategories.filter(c => c.toLowerCase().startsWith(prefix));
  if (!matches.length) { bar.style.display = 'none'; return; }
  bar.innerHTML = matches.map(c => {
    const safe = c.replace(/&/g, '&amp;').replace(/'/g, '&#39;');
    return `<button class="suggestion-chip" onclick="pickKat('${safe}')">${safe}</button>`;
  }).join('');
  bar.style.display = 'flex';
}

function pickKat(cat) {
  const inp = document.getElementById('f-kategorie');
  if (inp) { inp.value = cat; inp.focus(); }
  const bar = document.getElementById('kat-bar');
  if (bar) bar.style.display = 'none';
}

// ── Render recent table ───────────────────────────────────────

function renderRecentTable(tab, rows, idxs, hasMore) {
  const hdrs    = tab.headers;
  const isMasch = tab.key === 'maschinen';
  const desktop = new Set(tab.desktopOnly ?? []);
  const lastIdx = hdrs.length - 1;

  const colClass = (i) => {
    let cls;
    if (i === 0)                         cls = 'col-date';
    else if (isMasch && i === 1)         cls = 'col-kat';
    else if (isMasch && i === 2)         cls = 'col-thema';
    else if (i === lastIdx)              cls = 'col-rem';
    else                                 cls = 'col-num';
    if (desktop.has(i)) cls += ' col-extra';
    return cls;
  };

  let html = '<table class="rt"><thead><tr>';
  hdrs.forEach((h, i) => { html += `<th class="${colClass(i)}">${h}</th>`; });
  html += '</tr></thead><tbody>';

  for (let i = rows.length - 1; i >= 0; i--) {
    const row    = rows[i];
    const idx    = idxs[i];
    const active = idx === editIdx;
    html += `<tr class="rt-row${active ? ' rt-editing' : ''}" data-idx="${idx}" onclick="startEdit(${idx})">`;
    row.forEach((v, ci) => { html += `<td class="${colClass(ci)}">${v ?? '–'}</td>`; });
    html += '</tr>';
  }

  html += '</tbody></table>';
  if (hasMore) {
    html += `<div class="more-bar"><button class="more-btn" onclick="loadMore()">Mehr anzeigen ↑</button><button class="more-btn" onclick="loadAll()">Alle ↑</button></div>`;
  }
  return html;
}

// ── Load recent ──────────────────────────────────────────────

async function loadRecent() {
  if (tabIdx === -1) return;
  const tbl = document.getElementById('recent-table');
  if (tbl) tbl.textContent = 'Lade…';
  const tab = TABS[tabIdx];
  try {
    if (!_data) await loadData();
    const entries = _data[tab.key] || [];

    if (tab.key === 'maschinen') {
      katCategories = [...new Set(entries.map(e => e.kategorie).filter(Boolean))].sort();
    }

    const { rows, idxs, hasMore } = recentRowsJson(entries, tab.key, recentCount);

    if (tbl) {
      if (rows.length === 0) {
        tbl.innerHTML = '<p style="color:var(--label);font-size:13px;padding:4px 0">Noch keine Einträge.</p>';
      } else {
        tbl.innerHTML = renderRecentTable(tab, rows, idxs, hasMore);
      }
    }
  } catch (e) {
    if (tbl) tbl.textContent = '❌ ' + e.message;
  }
}

function loadMore() {
  recentCount += 20;
  loadRecent();
}

function loadAll() {
  recentCount = 9999;
  loadRecent();
}

// ── Edit existing entry ──────────────────────────────────────

async function startEdit(idx) {
  const tab    = TABS[tabIdx];
  const status = document.getElementById('status');
  if (status) { status.textContent = '⏳ Lade…'; status.className = 'status'; }
  try {
    if (!_data) await loadData();
    const entry = (_data[tab.key] || [])[idx];
    if (!entry) throw new Error('Eintrag nicht gefunden');

    editIdx = idx;
    renderForm();

    const datumEl = document.getElementById('f-datum');
    if (datumEl && entry.datum) datumEl.value = entry.datum;

    for (const f of tab.fields) {
      const el = document.getElementById('f-' + f.key);
      if (el && entry[f.key] != null) {
        el.value = String(entry[f.key]);
        if (el.tagName === 'TEXTAREA') el.dispatchEvent(new Event('input'));
      }
    }

    updateEditHighlight();
    document.getElementById('form-card')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    if (status) { status.textContent = ''; status.className = 'status'; }
  } catch (e) {
    if (status) { status.textContent = '❌ ' + e.message; status.className = 'status err'; }
  }
}

function cancelEdit() {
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
  if (!confirm(`Eintrag #${editIdx + 1} wirklich löschen?\nDiese Aktion kann nicht rückgängig gemacht werden.`)) return;
  const tab    = TABS[tabIdx];
  const status = document.getElementById('status');
  const setStatus = (msg, ok = true) => {
    if (!status) return;
    status.textContent = msg;
    status.className   = 'status ' + (ok ? 'ok' : 'err');
  };
  setStatus('⏳ Löschen…');
  try {
    if (!_data) await loadData();
    const arr    = _data[tab.key] || [];
    const delIdx = editIdx;
    arr.splice(delIdx, 1);
    if (tab.key === 'strom' && arr.length) {
      if (delIdx === 0) arr[0].zaehler_ges = arr[0].zaehler;
      recalcStromGes(arr, delIdx);
    }
    await saveData();
    editIdx = null;
    renderForm();
    const s = document.getElementById('status');
    if (s) { s.textContent = '✅ Eintrag gelöscht'; s.className = 'status ok'; }
    loadRecent();
  } catch (e) {
    setStatus('❌ ' + e.message.slice(0, 100), false);
  }
}

// ── Submit ───────────────────────────────────────────────────

async function onSubmit() {
  if (_saving) return;
  _saving = true;

  const tab    = TABS[tabIdx];
  const isEdit = editIdx !== null;
  const status = document.getElementById('status');
  const setStatus = (msg, ok = true) => {
    if (!status) return;
    status.textContent = msg;
    status.className   = 'status ' + (ok ? 'ok' : 'err');
  };

  try {
    for (const f of tab.fields) {
      if (f.req && !document.getElementById('f-' + f.key)?.value.trim()) {
        setStatus('⚠️ ' + f.label + ' erforderlich', false);
        return;
      }
    }

    const dateStr = document.getElementById('f-datum').value;
    if (!dateStr) { setStatus('⚠️ Datum erforderlich', false); return; }

    const entry = { datum: dateStr };
    for (const f of tab.fields) {
      let v = document.getElementById('f-' + f.key)?.value.trim() ?? '';
      if (f.type === 'decimal' && v) {
        v = v.replace(',', '.');
        const n = parseFloat(v);
        entry[f.key] = isNaN(n) ? null : n;
      } else {
        entry[f.key] = v || null;
      }
    }

    setStatus('⏳ Speichern…');
    if (!_data) await loadData();
    const arr = _data[tab.key] || (_data[tab.key] = []);

    // Duplikat-Check (nur bei Neueintrag)
    if (!isEdit) {
      const dup = arr.find(e => e.datum === dateStr);
      if (dup && !confirm(`Für ${fmtDateStr(dateStr)} existiert bereits ein Eintrag. Trotzdem speichern?`)) {
        setStatus('');
        return;
      }
    }

    // Plausibilitätsprüfung
    const { warnings, errors } = validateEntry(tab.key, entry, arr, isEdit, editIdx);

    if (errors.length) {
      setStatus('❌ ' + errors[0], false);
      return;
    }

    if (warnings.length) {
      const msg = warnings.map((w, i) => `${i + 1}. ${w}`).join('\n\n');
      if (!confirm('⚠️ Plausibilitätswarnung:\n\n' + msg + '\n\nTrotzdem speichern?')) {
        setStatus('');
        return;
      }
    }

    // Strom: zaehler_ges berechnen
    if (tab.key === 'strom') {
      const prevIdx = isEdit ? editIdx - 1 : arr.length - 1;
      const prev    = arr[prevIdx];
      if (!prev) {
        entry.zaehler_ges = entry.zaehler;
      } else if (prev.zaehler == null) {
        // Erster Eintrag nach Zählertausch: Delta auf alten Gesamtzähler aufschlagen
        // prev.zaehler_ges = letzter Stand des alten Zählers (aus Dropbox)
        entry.zaehler_ges = (prev.zaehler_ges ?? 0) + entry.zaehler;
      } else {
        entry.zaehler_ges = (prev.zaehler_ges ?? prev.zaehler) + (entry.zaehler - prev.zaehler);
      }
    }

    // PV: zaehler_ges = Gesamtproduktion PV1+PV2 kombiniert (Delta aus
    // zaehler UND pv1 zusammen, siehe backfillPvGes)
    if (tab.key === 'pv') {
      const prevIdx = isEdit ? editIdx - 1 : arr.length - 1;
      const prev    = arr[prevIdx];
      if (!prev || prev.zaehler == null || entry.zaehler == null) {
        entry.zaehler_ges = entry.zaehler;
      } else {
        const zd = entry.zaehler - prev.zaehler;
        const pd = (entry.pv1 != null && prev.pv1 != null) ? (entry.pv1 - prev.pv1) : 0;
        entry.zaehler_ges = (prev.zaehler_ges ?? prev.zaehler) + zd + pd;
      }
    }

    if (isEdit) {
      const oldPos = editIdx;
      arr[editIdx] = entry;
      arr.sort((a, b) => (a.datum < b.datum ? -1 : a.datum > b.datum ? 1 : 0));
      if (tab.key === 'strom') recalcStromGes(arr, Math.min(oldPos, arr.indexOf(entry)));
    } else {
      arr.push(entry);
      arr.sort((a, b) => (a.datum < b.datum ? -1 : a.datum > b.datum ? 1 : 0));
      if (tab.key === 'strom') recalcStromGes(arr, arr.indexOf(entry));
    }

    await saveData();

    const msg = isEdit ? '✅ Eintrag aktualisiert' : '✅ Eintrag gespeichert';
    if (isEdit) {
      editIdx = null;
      renderForm();
      const s = document.getElementById('status');
      if (s) { s.textContent = msg; s.className = 'status ok'; }
    } else {
      for (const f of tab.fields) {
        const el = document.getElementById('f-' + f.key);
        if (el) el.value = '';
      }
      const bar = document.getElementById('kat-bar');
      if (bar) bar.style.display = 'none';
      setStatus(msg);
    }

    loadRecent();
  } finally {
    _saving = false;
  }
}

// ── Init ─────────────────────────────────────────────────────

function syncLandscape() {
  document.body.classList.toggle('landscape', window.innerWidth > window.innerHeight);
}

async function init() {
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }
  syncLandscape();
  window.addEventListener('resize', syncLandscape);
  document.addEventListener('input', e => {
    if (e.target.classList.contains('auto-grow')) {
      e.target.style.height = 'auto';
      e.target.style.height = e.target.scrollHeight + 'px';
    }
  });
  if (location.search.includes('code=')) await handleCallback();
  if (isConnected()) {
    renderApp();
    loadRecent();
  } else {
    renderSetup();
  }
}

init();
