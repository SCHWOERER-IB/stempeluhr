// Zeit-Logbuch – jede Notiz (getippt oder gesprochen) wird mit Uhrzeit in die SharePoint-Liste „Stempel“ (SCHWÖRER - Intern) geschrieben.
// Auswertung (Blöcke, Zuordnung zu Projekten) macht Claude später, nicht die App.
// ===== Einstellungen (App-Registrierung „Stempeluhr“ in Entra) =====
const CONFIG = {
  clientId: 'f6bd4a94-9539-4d9e-844d-824398e08485',
  tenantId: '1563cefd-b24a-4083-9033-45a5bd1eefcf',
  site: 'schwoerering.sharepoint.com:/sites/SchwrerIngenieure', // Host:/Pfad der Site SCHWÖRER - Intern
  liste: 'Stempel',
  auswahl: 'Stempel-Auswahl',
  ausgabe: 'Zeit-Logbuch.json' // Abzug der Liste in der Bibliothek „Dokumente“ derselben Site, wird von der Zeiterfassung eingelesen
};
// =========================================================================
{
const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
const $ = i => document.getElementById(i);
const LS = {get(k, d) {try {const v = localStorage.getItem(k); return v ? JSON.parse(v) : d} catch (e) {return d}}, set(k, v) {try {localStorage.setItem(k, JSON.stringify(v))} catch (e) {}}};
const pad = n => String(n).padStart(2, '0');
const tag = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const hm = d => pad(d.getHours()) + ':' + pad(d.getMinutes());
const GERAET = /Android|iPhone|iPad|Mobile/i.test(navigator.userAgent) ? 'Handy' : 'PC';

let msalApp = null;
let events = LS.get('st_events', []), offen = LS.get('st_offen', []), fehler = '';

// ---------- Anmeldung (Microsoft Entra) ----------
const konfiguriert = !/EINTRAGEN/.test(CONFIG.clientId + CONFIG.tenantId);
let konto = null;
async function token() {
  try {return (await msalApp.acquireTokenSilent({scopes: SCOPES, account: konto})).accessToken}
  catch (e) {
    if (navigator.onLine && e && /interaction_required|login_required|consent_required|no_tokens_found/.test(e.errorCode || e.message)) {
      await msalApp.acquireTokenRedirect({scopes: SCOPES}); return null;
    }
    throw e;
  }
}

// ---------- SharePoint über Microsoft Graph ----------
let ziel = LS.get('st_ziel', null); // {site, list}
async function graph(pfad, opt = {}) {
  const t = await token(); if (!t) throw new Error('Anmeldung nötig');
  const r = await fetch('https://graph.microsoft.com/v1.0' + pfad, {...opt, headers: {Authorization: 'Bearer ' + t, 'Content-Type': 'application/json', ...(opt.headers || {})}});
  if (!r.ok) throw new Error('Graph ' + r.status + ': ' + (await r.text()).slice(0, 200));
  return r.status === 204 ? null : r.json();
}
async function zielHolen() {
  if (ziel) return ziel;
  const site = await graph('/sites/' + CONFIG.site + '?$select=id');
  const list = await graph('/sites/' + site.id + '/lists/' + encodeURIComponent(CONFIG.liste) + '?$select=id');
  ziel = {site: site.id, list: list.id}; LS.set('st_ziel', ziel); return ziel;
}
function felderFuer(e) {
  return {Title: e.ereignis, Datum: e.tag, Uhrzeit: e.uhrzeit, Notiz: e.notiz, StempelID: e.id, Zeitpunkt: new Date(e.ts).toISOString(), Geraet: GERAET};
}
let sendet = false;
async function senden() {
  if (!msalApp || !konto || sendet || !offen.length || !navigator.onLine) {zeige(); return}
  sendet = true;
  try {
    const z = await zielHolen();
    while (offen.length) {
      const e = offen[0];
      await graph('/sites/' + z.site + '/lists/' + z.list + '/items', {method: 'POST', body: JSON.stringify({fields: felderFuer(e)})});
      offen.shift(); LS.set('st_offen', offen);
    }
    fehler = '';
    setTimeout(abgleich, 500);
  } catch (err) {fehler = String(err.message || err); if (/404/.test(fehler)) {ziel = null; LS.set('st_ziel', null)} setTimeout(senden, 30000)}
  sendet = false; zeige();
}

// Abgleich mit SharePoint: das Logbuch zeigt, was dort wirklich angekommen ist (Handy und Rechner gleich)
let gleicht = false;
async function abgleich() {
  if (!msalApp || !konto || gleicht || !navigator.onLine) return;
  gleicht = true;
  try {
    const z = await zielHolen();
    const ab = tag(new Date(Date.now() - 2 * 864e5));
    const r = await graph('/sites/' + z.site + '/lists/' + z.list + "/items?$expand=fields($select=Title,Datum,Uhrzeit,Kunde,Projekt,Art,Notiz,StempelID,Zeitpunkt)&$filter=fields/Datum ge '" + ab + "'&$top=500",
      {headers: {Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'}});
    const fern = r.value.map(it => it.fields || {}).filter(f => f.StempelID && f.Zeitpunkt).map(f => ({
      id: f.StempelID, ts: Date.parse(f.Zeitpunkt), tag: f.Datum, uhrzeit: f.Uhrzeit, ereignis: f.Title,
      notiz: [f.Kunde, f.Projekt, f.Art, f.Notiz].filter(Boolean).join(' · '), da: true}));
    const ids = new Set(fern.map(e => e.id));
    events = [...fern, ...events.filter(e => !ids.has(e.id) && offen.some(o => o.id === e.id))];
    LS.set('st_events', events); zeige();
    await ausgeben(z, r.value.map(it => it.id + ':' + (it.eTag || '')).join());
  } catch (e) {}
  gleicht = false;
}

// Abzug für die Zeiterfassung: die letzten 35 Tage der Liste als JSON-Datei, nur wenn sich etwas geändert hat
async function ausgeben(z, stand) {
  if (stand === LS.get('st_ausgabe', null)) return;
  const ab = tag(new Date(Date.now() - 35 * 864e5));
  let pfad = '/sites/' + z.site + '/lists/' + z.list + "/items?$expand=fields($select=Title,Datum,Uhrzeit,Kunde,Projekt,Art,Notiz,StempelID,Geraet)&$filter=fields/Datum ge '" + ab + "'&$top=500";
  const eintraege = [];
  while (pfad) {
    const r = await graph(pfad, {headers: {Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'}});
    for (const it of r.value) {
      const f = it.fields || {};
      if (f.StempelID) eintraege.push({id: f.StempelID, datum: f.Datum, uhrzeit: f.Uhrzeit, ereignis: f.Title, notiz: [f.Kunde, f.Projekt, f.Art, f.Notiz].filter(Boolean).join(' · '), geraet: f.Geraet || ''});
    }
    pfad = (r['@odata.nextLink'] || '').replace('https://graph.microsoft.com/v1.0', '');
  }
  eintraege.sort((a, b) => (a.datum + a.uhrzeit < b.datum + b.uhrzeit ? -1 : 1));
  await graph('/sites/' + z.site + '/drive/root:/' + encodeURIComponent(CONFIG.ausgabe) + ':/content', {method: 'PUT', body: JSON.stringify({stand: new Date().toISOString(), eintraege}, null, 1)});
  LS.set('st_ausgabe', stand);
}
setInterval(abgleich, 30000);

// ---------- Anzeige ----------
const TAGE = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
function zeige() {
  const d = new Date();
  $('uhr').textContent = hm(d);
  $('datum').textContent = TAGE[d.getDay()] + ', ' + pad(d.getDate()) + '.' + pad(d.getMonth() + 1) + '.' + d.getFullYear();
  const ul = $('liste'); ul.textContent = '';
  const heute = tag(d), gestern = tag(new Date(d.getTime() - 864e5));
  let letzterTag = null;
  [...events].sort((a, b) => b.ts - a.ts).forEach(e => {
    if (e.tag !== letzterTag) {
      if (letzterTag !== null || e.tag !== heute) {const t = document.createElement('li'); t.className = 'tag';
        t.textContent = e.tag === heute ? 'Heute' : e.tag === gestern ? 'Gestern' : e.tag.slice(8) + '.' + e.tag.slice(5, 7) + '.'; ul.appendChild(t)}
      letzterTag = e.tag;
    }
    const li = document.createElement('li'), b = document.createElement('b'), s = document.createElement('span');
    const wartet = offen.some(o => o.id === e.id);
    li.className = wartet ? 'offen' : '';
    b.textContent = e.uhrzeit;
    const ev = e.ereignis === 'Ende' ? 'Stopp' : e.ereignis;
    s.textContent = (ev && ev !== 'Notiz' ? ev + (e.notiz ? ': ' : '') : '') + (e.notiz || '') + (wartet ? '  (noch nicht gespeichert)' : '');
    li.appendChild(b); li.appendChild(s); ul.appendChild(li);
  });
  $('bEintragen').disabled = !$('text').value.trim();
  const sy = $('sync');
  if (!konfiguriert) {sy.textContent = 'Testmodus'; sy.className = 'warn'}
  else if (!konto) {sy.textContent = 'nicht angemeldet'; sy.className = 'warn'}
  else if (fehler && offen.length) {sy.textContent = offen.length + ' nicht gespeichert ⓘ'; sy.className = 'warn'; sy.title = fehler}
  else if (offen.length) {sy.textContent = offen.length + ' wartet auf Netz'; sy.className = 'warn'}
  else {sy.textContent = 'gespeichert'; sy.className = ''}
}
function hinweis(t, warn) {$('hinweis').textContent = t; $('hinweis').className = warn ? 'warn' : ''}

// ---------- Eintragen ----------
const feld = $('text');
feld.value = LS.get('st_entwurf', '');
feld.addEventListener('input', () => {LS.set('st_entwurf', feld.value); zeige()});
feld.addEventListener('keydown', e => {if (e.key === 'Enter' && !e.shiftKey) {e.preventDefault(); eintragen()}});
function eintragen() {
  if (rec) {stopp = true; verworfen = true; rec.stop()}
  const text = feld.value.trim(); if (!text) return;
  const d = new Date();
  const e = {id: d.getTime() + '-' + Math.random().toString(36).slice(2, 7), ts: d.getTime(), tag: tag(d), uhrzeit: hm(d), ereignis: 'Notiz', notiz: text};
  events.push(e); events = events.filter(x => x.ts > Date.now() - 7 * 864e5); LS.set('st_events', events);
  offen.push(e); LS.set('st_offen', offen);
  feld.value = ''; LS.set('st_entwurf', '');
  hinweis('Eingetragen ' + e.uhrzeit);
  zeige(); senden();
}
$('bEintragen').addEventListener('click', eintragen);

// ---------- Sprechen: hört zu, bis das Mikrofon erneut angetippt wird; Text wird angehängt ----------
const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
let rec = null, stopp = false, verworfen = false, basis = '';
const mic = $('mic');
function micAus() {rec = null; mic.classList.remove('an'); mic.setAttribute('aria-label', 'Sprechen')}
function hoeren() {
  rec = new SR(); rec.lang = 'de-DE'; rec.interimResults = true; rec.continuous = true;
  basis = feld.value.trim();
  rec.onresult = ev => {
    if (verworfen) return;
    let fertig = '', vorlaeufig = '';
    for (let i = 0; i < ev.results.length; i++) {const t = ev.results[i][0].transcript; if (ev.results[i].isFinal) fertig += t + ' '; else vorlaeufig += t}
    feld.value = [basis, (fertig + vorlaeufig).trim()].filter(Boolean).join(' ');
    LS.set('st_entwurf', feld.value); zeige();
  };
  rec.onerror = ev => {if (ev.error === 'not-allowed' || ev.error === 'service-not-allowed') {stopp = true; hinweis('Mikrofon nicht erlaubt. Bitte tippen oder in den Browser-Einstellungen erlauben.', true)}};
  // Android beendet die Erkennung nach Sprechpausen von selbst: dann gleich weiter zuhören
  rec.onend = () => {if (!stopp) {try {hoeren()} catch (e) {micAus()}} else {micAus(); if (feld.value.trim()) eintragen()}};
  try {rec.start(); mic.classList.add('an'); mic.setAttribute('aria-label', 'Aufnahme beenden und eintragen'); hinweis('Ich höre zu. Zum Beenden und Eintragen Mikrofon nochmal antippen.')} catch (e) {micAus()}
}
mic.addEventListener('click', () => {
  if (!SR) {feld.focus(); hinweis('Spracheingabe: Mikrofon auf der Tastatur benutzen, dann Eintragen.'); return}
  if (rec) {stopp = true; rec.stop(); return}
  stopp = false; verworfen = false; hoeren();
});

$('bLogin').addEventListener('click', () => msalApp && msalApp.loginRedirect({scopes: SCOPES}).catch(e => {$('loginFehler').textContent = e.message}));
$('sync').addEventListener('click', () => {if (fehler) hinweis(fehler, true); senden()});

zeige(); setInterval(zeige, 15000);
addEventListener('online', senden);
document.addEventListener('visibilitychange', () => {if (!document.hidden) {zeige(); senden().then(abgleich)}});
addEventListener('focus', () => senden().then(abgleich));

// Anmeldung starten
(async () => {
  if (!konfiguriert || !window.msal) {zeige(); return}
  msalApp = new window.msal.PublicClientApplication({
    auth: {clientId: CONFIG.clientId, authority: 'https://login.microsoftonline.com/' + CONFIG.tenantId, redirectUri: location.origin + location.pathname},
    cache: {cacheLocation: 'localStorage'}
  });
  await msalApp.initialize();
  try {const r = await msalApp.handleRedirectPromise(); if (r && r.account) msalApp.setActiveAccount(r.account)} catch (e) {fehler = 'Anmeldung: ' + e.message}
  konto = msalApp.getActiveAccount() || msalApp.getAllAccounts()[0] || null;
  if (konto) msalApp.setActiveAccount(konto);
  $('anmelden').hidden = !!konto; $('loginFehler').textContent = fehler;
  zeige(); if (konto) {await senden(); abgleich()}
})();

if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
}
