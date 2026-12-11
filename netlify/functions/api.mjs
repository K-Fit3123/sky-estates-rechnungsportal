// Sky Estates Rechnungsportal – Serverfunktion (Netlify Functions, Node 18+)
// Speichert Daten und PDFs per Microsoft Graph im SharePoint-Ordner.
//
// Umgebungsvariablen (Netlify → Site configuration → Environment variables):
//   APP_USER          Benutzername für die Anmeldung im Portal
//   APP_PASSWORD      Passwort für die Anmeldung im Portal
//   APP_SECRET        beliebige lange Zufallszeichenkette (signiert die Anmeldung)
//   MS_TENANT_ID      Verzeichnis-ID (Mandant)
//   MS_CLIENT_ID      Anwendungs-ID (Client) der App-Registrierung
//   MS_CLIENT_SECRET  Geheimer Clientschlüssel (Wert)
//   SP_SITE           z.B. kolumbusfreizeitsportag.sharepoint.com:/sites/Finanzen
//   SP_BASE_FOLDER    z.B. Intern/Sky Estates AG

import crypto from 'node:crypto';
import { getStore } from '@netlify/blobs';
import fs from 'node:fs/promises';
import nodePath from 'node:path';

const env = (k, d = '') => (process.env[k] || d).trim();
const BASE = () => env('SP_BASE_FOLDER', 'Intern/Sky Estates AG').replace(/^\/+|\/+$/g, '');
const DATA_PATH = '_Portal/daten.json';
const MAX_SIMPLE = 4 * 1024 * 1024;

const json = (status, body, headers = {}) => new Response(JSON.stringify(body), {
  status, headers: { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store', ...headers }
});

// ---------- Anmeldung ----------
function secret() { return env('APP_SECRET') || crypto.createHash('sha256').update('sky:' + env('APP_PASSWORD')).digest('hex'); }
function sign(payload) { return crypto.createHmac('sha256', secret()).update(payload).digest('base64url'); }
function makeToken(days = 30) { const exp = String(Date.now() + days * 864e5); return exp + '.' + sign(exp); }
function checkToken(req) {
  const t = (req.headers.get('authorization') || '').replace(/^Bearer\s+/i, '');
  const [exp, sig] = t.split('.');
  if (!exp || !sig || Number(exp) < Date.now()) return false;
  const a = Buffer.from(sig), b = Buffer.from(sign(exp));
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}
function sameCred(user, pw) {
  const h = v => crypto.createHash('sha256').update(String(v || '')).digest();
  const okU = crypto.timingSafeEqual(h(String(user || '').toLowerCase()), h(env('APP_USER').toLowerCase()));
  const okP = crypto.timingSafeEqual(h(pw), h(env('APP_PASSWORD')));
  return env('APP_USER') !== '' && env('APP_PASSWORD') !== '' && okU && okP;
}

// ---------- Microsoft Graph ----------
let tok = null, tokExp = 0, driveId = null;
const spReady = () => ['MS_TENANT_ID', 'MS_CLIENT_ID', 'MS_CLIENT_SECRET', 'SP_SITE'].every(k => env(k));
async function graphToken() {
  if (tok && Date.now() < tokExp - 60e3) return tok;
  const r = await fetch(`https://login.microsoftonline.com/${env('MS_TENANT_ID')}/oauth2/v2.0/token`, {
    method: 'POST', headers: { 'content-type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({ client_id: env('MS_CLIENT_ID'), client_secret: env('MS_CLIENT_SECRET'), scope: 'https://graph.microsoft.com/.default', grant_type: 'client_credentials' })
  });
  const j = await r.json();
  if (!r.ok) throw new Error('Anmeldung bei Microsoft fehlgeschlagen: ' + (j.error_description || j.error || r.status));
  tok = j.access_token; tokExp = Date.now() + j.expires_in * 1000; return tok;
}
async function g(path, opt = {}) {
  const r = await fetch(path.startsWith('http') ? path : 'https://graph.microsoft.com/v1.0' + path, {
    ...opt, headers: { authorization: 'Bearer ' + await graphToken(), ...(opt.headers || {}) }
  });
  return r;
}
async function drive() {
  if (driveId) return driveId;
  const r = await g(`/sites/${env('SP_SITE')}/drive?$select=id`);
  if (!r.ok) throw new Error('SharePoint-Website nicht gefunden (' + r.status + '). SP_SITE prüfen.');
  driveId = (await r.json()).id; return driveId;
}
// Pfad relativ zum Basisordner, ohne ".." und ohne führende Slashes
function safe(rel) {
  const parts = String(rel || '').split('/').map(s => s.trim()).filter(Boolean);
  if (parts.some(p => p === '..' || p === '.' || /[\\:*?"<>|#%]/.test(p))) throw new Error('Ungültiger Pfad');
  return parts.join('/');
}
const enc = p => p.split('/').map(encodeURIComponent).join('/');
const itemUrl = async rel => `/drives/${await drive()}/root:/${enc(BASE() + (rel ? '/' + safe(rel) : ''))}`;

async function readData() {
  const r = await g(`${await itemUrl(DATA_PATH)}:/content`);
  if (r.status === 404) return { data: null };
  if (!r.ok) throw new Error('Daten konnten nicht gelesen werden (' + r.status + ')');
  return { data: await r.json() };
}
async function writeData(data) {
  const r = await g(`${await itemUrl(DATA_PATH)}:/content`, { method: 'PUT', headers: { 'content-type': 'application/json' }, body: JSON.stringify(data, null, 2) });
  if (!r.ok) throw new Error('Daten konnten nicht gespeichert werden (' + r.status + ')');
}
async function upload(rel, buf, conflict = 'rename') {
  const path = safe(rel);
  if (buf.length <= MAX_SIMPLE) {
    const r = await g(`${await itemUrl(path)}:/content?@microsoft.graph.conflictBehavior=${conflict}`, { method: 'PUT', headers: { 'content-type': 'application/octet-stream' }, body: buf });
    const j = await r.json(); if (!r.ok) throw new Error('Upload fehlgeschlagen: ' + (j.error?.message || r.status));
    return j;
  }
  const s = await g(`${await itemUrl(path)}:/createUploadSession`, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': conflict } }) });
  const sj = await s.json(); if (!s.ok) throw new Error('Upload fehlgeschlagen: ' + (sj.error?.message || s.status));
  const CH = 3276800; let last;
  for (let i = 0; i < buf.length; i += CH) {
    const part = buf.subarray(i, Math.min(i + CH, buf.length));
    last = await fetch(sj.uploadUrl, { method: 'PUT', headers: { 'content-length': String(part.length), 'content-range': `bytes ${i}-${i + part.length - 1}/${buf.length}` }, body: part });
    if (!last.ok && last.status !== 202) throw new Error('Upload abgebrochen (' + last.status + ')');
  }
  return await last.json();
}
const relOf = item => {
  const p = decodeURIComponent((item.parentReference?.path || '').replace(/^.*?root:\/?/, ''));
  return (p.startsWith(BASE()) ? p.slice(BASE().length).replace(/^\//, '') + '/' : '') + item.name;
};

// ---------- Netlify-Speicher (solange SharePoint nicht verbunden ist) ----------
// Daten und PDFs liegen zentral bei Netlify, damit PC und Handy dasselbe sehen.
const blobs = () => getStore({ name: 'sky-portal', consistency: 'strong' });
const nb = {
  async readData() { return { data: (await blobs().get(DATA_PATH, { type: 'json' })) ?? null }; },
  async writeData(data) { await blobs().setJSON(DATA_PATH, data); },
  async upload(rel, buf) {
    const path = safe(rel); if (!path || path.startsWith('_Portal/')) throw new Error('Ungültiger Pfad');
    const st = blobs(); let p = path, i = 2;
    while (await st.getMetadata(p)) p = path.replace(/(\.[^./]+)?$/, ` (${i++})$1`);
    await st.set(p, buf, { metadata: { size: buf.length, modified: new Date().toISOString() } });
    return { path: p, size: buf.length };
  },
  async file(rel) {
    const path = safe(rel); if (path.startsWith('_Portal/')) return null;
    const ab = await blobs().get(path, { type: 'arrayBuffer' });
    if (ab || path.includes('/')) return ab;
    // Start-Rechnungen: liegen der Funktion bei (nicht öffentlich) und werden beim ersten Öffnen übernommen
    for (const dir of [nodePath.resolve('seed'), nodePath.resolve(process.cwd(), 'seed'), new URL('../../seed', import.meta.url).pathname]) {
      try { const buf = await fs.readFile(nodePath.join(dir, path)); await blobs().set(path, buf); return buf; } catch (e) {}
    }
    return null;
  },
  async list(rel) {
    const pre = safe(rel); const { blobs: items } = await blobs().list({ prefix: pre ? pre + '/' : '' });
    return items.filter(b => !b.key.startsWith('_Portal/')).map(b => ({ name: b.key.split('/').pop(), path: b.key, folder: false }));
  }
};

// ---------- Router ----------
export default async (req) => {
  const url = new URL(req.url);
  const action = url.pathname.replace(/^.*\/(api|functions\/api)\/?/, '').split('/')[0];
  try {
    if (action === 'status') return json(200, { ok: true, sharepoint: spReady(), storage: spReady() ? 'sharepoint' : 'netlify', login: !!(env('APP_USER') && env('APP_PASSWORD')), folder: BASE() });
    if (action === 'login' && req.method === 'POST') {
      const { user, password } = await req.json().catch(() => ({}));
      await new Promise(r => setTimeout(r, 400));
      if (!sameCred(user, password)) return json(401, { error: 'Benutzer oder Passwort falsch' });
      return json(200, { token: makeToken() });
    }
    if (!checkToken(req)) return json(401, { error: 'Bitte neu anmelden' });
    if (!spReady()) {
      if (action === 'data' && req.method === 'GET') return json(200, await nb.readData());
      if (action === 'data' && req.method === 'PUT') { const body = await req.json(); if (!body || typeof body !== 'object') return json(400, { error: 'Ungültige Daten' }); await nb.writeData(body); return json(200, { ok: true }); }
      if (action === 'upload' && req.method === 'POST') {
        const { path, contentBase64 } = await req.json();
        const buf = Buffer.from(String(contentBase64 || ''), 'base64');
        if (!buf.length) return json(400, { error: 'Leere Datei' });
        return json(200, await nb.upload(path, buf));
      }
      if (action === 'file' && req.method === 'GET') {
        const ab = await nb.file(url.searchParams.get('path'));
        if (!ab) return json(404, { error: 'Datei nicht gefunden' });
        const name = safe(url.searchParams.get('path')).split('/').pop();
        return new Response(ab, { status: 200, headers: { 'content-type': /\.pdf$/i.test(name) ? 'application/pdf' : 'application/octet-stream', 'content-disposition': `inline; filename*=UTF-8''${encodeURIComponent(name)}`, 'cache-control': 'private, no-store' } });
      }
      if (action === 'list' && req.method === 'GET') return json(200, { items: await nb.list(url.searchParams.get('path') || '') });
      return json(404, { error: 'Unbekannte Aktion' });
    }

    if (action === 'data' && req.method === 'GET') return json(200, await readData());
    if (action === 'data' && req.method === 'PUT') { const body = await req.json(); if (!body || typeof body !== 'object') return json(400, { error: 'Ungültige Daten' }); await writeData(body); return json(200, { ok: true }); }

    if (action === 'upload' && req.method === 'POST') {
      const { path, contentBase64 } = await req.json();
      const buf = Buffer.from(String(contentBase64 || ''), 'base64');
      if (!buf.length) return json(400, { error: 'Leere Datei' });
      const it = await upload(path, buf);
      return json(200, { path: relOf(it), webUrl: it.webUrl, size: it.size });
    }
    if (action === 'file' && req.method === 'GET') {
      const r = await g(`${await itemUrl(url.searchParams.get('path'))}:/content`);
      if (!r.ok) return json(r.status, { error: 'Datei nicht gefunden' });
      const name = safe(url.searchParams.get('path')).split('/').pop();
      return new Response(r.body, { status: 200, headers: { 'content-type': r.headers.get('content-type') || 'application/pdf', 'content-disposition': `inline; filename*=UTF-8''${encodeURIComponent(name)}`, 'cache-control': 'private, no-store' } });
    }
    if (action === 'list' && req.method === 'GET') {
      const r = await g(`${await itemUrl(url.searchParams.get('path') || '')}:/children?$select=name,size,file,folder,webUrl,lastModifiedDateTime,parentReference&$top=500`);
      if (r.status === 404) return json(200, { items: [] });
      const j = await r.json(); if (!r.ok) throw new Error(j.error?.message || 'Ordner nicht lesbar');
      return json(200, { items: j.value.map(i => ({ name: i.name, path: relOf(i), size: i.size, folder: !!i.folder, webUrl: i.webUrl, modified: i.lastModifiedDateTime })) });
    }
    return json(404, { error: 'Unbekannte Aktion' });
  } catch (e) {
    return json(500, { error: e.message || 'Serverfehler' });
  }
};

export const config = { path: ['/api/*'] };
