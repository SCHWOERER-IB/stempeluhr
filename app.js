// Stempeluhr – eigenständige Web-App, Stempel in die SharePoint-Liste „Stempel“ (SCHWÖRER - Intern)
// ===== Einstellungen (App-Registrierung „Stempeluhr“ in Entra) =====
const CONFIG = {
  clientId: 'f6bd4a94-9539-4d9e-844d-824398e08485',
  tenantId: '1563cefd-b24a-4083-9033-45a5bd1eefcf',
  site: 'schwoerering.sharepoint.com:/sites/SchwrerIngenieure', // Host:/Pfad der Site SCHWÖRER - Intern
  liste: 'Stempel',
  auswahl: 'Stempel-Auswahl'
};
// Kunden, Projekte und Tätigkeiten stehen NICHT im Code (Repository ist öffentlich),
// sondern in der SharePoint-Liste „Stempel-Auswahl“ (Spalten: Title, Typ = Kunde|Art, Projekte = eine Zeile je Projekt).
let KUNDEN = {}, ARTEN = [];
// =========================================================================
{
const AUTO = 'Automatisch';
const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
const $ = i => document.getElementById(i);
const LS = {get(k, d) {try {const v = localStorage.getItem(k); return v ? JSON.parse(v) : d} catch (e) {return d}}, set(k, v) {try {localStorage.setItem(k, JSON.stringify(v))} catch (e) {}}};
const pad = n => String(n).padStart(2, '0');
const tag = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const hm = d => pad(d.getHours()) + ':' + pad(d.getMinutes());

let msalApp = null;
{const c = LS.get('st_auswahl', null); if (c) {KUNDEN = c.kunden || {}; ARTEN = c.arten || []}}
let events = LS.get('st_events', []), offen = LS.get('st_offen', []), fehler = '';
let w = LS.get('st_w3', {kunde: '', projekt: '', art: '', notiz: ''}), beruehrt = false;
const FELD = {kunde: 'fKunde', projekt: 'fProjekt', art: 'fArt'};
const AUSWAHL = ['kunde', 'projekt', 'art', 'notiz'];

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
async function auswahlLaden() {
  try {
    const z = await zielHolen();
    const l = await graph('/sites/' + z.site + '/lists/' + encodeURIComponent(CONFIG.auswahl) + '/items?$expand=fields($select=Title,Typ,Projekte)&$top=500');
    const k = {}, a = [];
    for (const it of l.value) {const f = it.fields || {}; if (!f.Title) continue;
      if (f.Typ === 'Art') a.push(f.Title); else k[f.Title] = String(f.Projekte || '').split(/\r?\n/).map(x => x.trim()).filter(Boolean)}
    KUNDEN = k; ARTEN = a; LS.set('st_auswahl', {kunden: k, arten: a});
  } catch (e) {}
}
function felderFuer(e) {
  return {Title: e.ereignis, Datum: e.tag, Uhrzeit: e.uhrzeit, Kunde: e.kunde, Projekt: e.projekt, Art: e.art, Notiz: e.notiz,
    StempelID: e.id, Zeitpunkt: new Date(e.ts).toISOString(), Geraet: 'Handy'};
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

// Abgleich mit SharePoint, damit Handy und Rechner denselben Stand zeigen
let gleicht = false;
async function abgleich() {
  if (!msalApp || !konto || gleicht || !navigator.onLine) return;
  gleicht = true;
  try {
    const z = await zielHolen();
    const d = new Date(Date.now() - 2 * 864e5), ab = tag(d);
    const r = await graph('/sites/' + z.site + '/lists/' + z.list + "/items?$expand=fields($select=Title,Datum,Uhrzeit,Kunde,Projekt,Art,Notiz,StempelID,Zeitpunkt)&$filter=fields/Datum ge '" + ab + "'&$top=500",
      {headers: {Prefer: 'HonorNonIndexedQueriesWarningMayFailRandomly'}});
    const fern = r.value.map(it => it.fields || {}).filter(f => f.StempelID && f.Zeitpunkt).map(f => ({
      id: f.StempelID, ts: Date.parse(f.Zeitpunkt), tag: f.Datum, uhrzeit: f.Uhrzeit, ereignis: f.Title,
      kunde: f.Kunde || '', projekt: f.Projekt || '', art: f.Art || '', notiz: f.Notiz || ''}));
    const ids = new Set(fern.map(e => e.id));
    events = [...fern, ...events.filter(e => !ids.has(e.id) && offen.some(o => o.id === e.id))];
    LS.set('st_events', events); folge(); zeige();
  } catch (e) {}
  gleicht = false;
}
setInterval(abgleich, 30000);

// ---------- Auswahlfelder ----------
function setze(k, v) {w[k] = v; if (k === 'kunde') w.projekt = ''; LS.set('st_w3', w); beruehrt = true; felder(); zeige()}
function felder() {
  for (const k in FELD) {const b = $(FELD[k]), v = w[k]; b.querySelector('b').textContent = v || AUTO; b.classList.toggle('auto', !v)}
  $('notiz').hidden = !w.notiz; $('notizText').textContent = w.notiz;
}
function optionen(k) {
  if (k === 'kunde') return Object.keys(KUNDEN);
  if (k === 'art') return ARTEN;
  return w.kunde && w.kunde !== 'Sonstiges' ? (KUNDEN[w.kunde] || []) : [];
}
let offenFeld = null;
function oeffnen(k) {
  offenFeld = k; $('liste').setAttribute('aria-label', k === 'kunde' ? 'Kunde' : k === 'projekt' ? 'Projekt' : 'Was ich tue');
  const ul = $('optionen'); ul.textContent = '';
  [''].concat(optionen(k).filter(x => x !== 'Sonstiges'), ['Sonstiges']).forEach(p => {
    const li = document.createElement('li'), b = document.createElement('button'); b.textContent = p || AUTO; b.setAttribute('aria-pressed', p === w[k]);
    b.addEventListener('click', () => {setze(k, p); schliessen()}); li.appendChild(b); ul.appendChild(li);
  });
  $('liste').hidden = false; const a = ul.querySelector('[aria-pressed=true]'); (a || ul.querySelector('button')).focus(); a && a.scrollIntoView({block: 'center'});
}
function schliessen() {$('liste').hidden = true; offenFeld && $(FELD[offenFeld]).focus()}

// ---------- Zustand ----------
function zustand() {
  const s = [...events].sort((a, b) => a.ts - b.ts);
  let st = 'aus', akt = {}, arbeit = 0, lauf = null, pSeit = null;
  for (const e of s) {
    if (e.ereignis === 'Start' || e.ereignis === 'Weiter' || e.ereignis === 'Wechsel') {
      if (st === 'lauf' && lauf) arbeit += e.ts - lauf;
      if (e.ereignis === 'Start') arbeit = 0;
      st = 'lauf'; lauf = e.ts; akt = {}; AUSWAHL.forEach(k => akt[k] = e[k] || '');
    } else if (e.ereignis === 'Pause') {if (st === 'lauf' && lauf) arbeit += e.ts - lauf; st = 'pause'; lauf = null; pSeit = e.ts}
    else if (e.ereignis === 'Ende') {if (st === 'lauf' && lauf) arbeit += e.ts - lauf; st = 'aus'; lauf = null}
  }
  return {st, akt, lauf, arbeit, pSeit, letzte: s[s.length - 1]};
}
function zeige() {
  const z = zustand(), now = Date.now();
  $('state').className = z.st;
  $('zustand').textContent = z.st === 'lauf' ? 'Läuft' : z.st === 'pause' ? 'Pause seit' : 'Nicht gestempelt';
  const ms = z.st === 'lauf' ? z.arbeit + (now - z.lauf) : z.st === 'pause' ? now - z.pSeit : 0;
  const m = Math.max(0, Math.floor(ms / 60000));
  $('dauer').textContent = Math.floor(m / 60) + ':' + pad(m % 60);
  const geaendert = z.st === 'lauf' && AUSWAHL.some(k => (w[k] || '') !== (z.akt[k] || ''));
  $('bStart').firstChild.firstChild.nodeValue = z.st === 'aus' ? 'Start' : z.st === 'pause' ? 'Weiter' : geaendert ? 'Wechseln' : 'Läuft';
  $('bStart').disabled = z.st === 'lauf' && !geaendert;
  $('bPause').disabled = z.st !== 'lauf';
  $('bStopp').disabled = z.st === 'aus';
  const l = z.letzte;
  $('letzte').textContent = l ? 'Zuletzt: ' + (l.tag === tag(new Date()) ? '' : l.tag.slice(8) + '.' + l.tag.slice(5, 7) + '. ') + l.uhrzeit + ' ' + (l.ereignis === 'Ende' ? 'Stopp' : l.ereignis) : '';
  const sy = $('sync');
  if (!konfiguriert) {sy.textContent = 'Testmodus, nur auf dem Handy'; sy.className = 'warn'}
  else if (!konto) {sy.textContent = 'nicht angemeldet'; sy.className = 'warn'}
  else if (fehler && offen.length) {sy.textContent = offen.length + ' nicht gesendet ⓘ'; sy.className = 'warn'; sy.title = fehler}
  else if (offen.length) {sy.textContent = offen.length + ' wartet auf Netz'; sy.className = 'warn'}
  else {sy.textContent = 'gespeichert'; sy.className = ''}
}

function stempeln(ereignis) {
  const d = new Date(), z = zustand();
  const e = {id: d.getTime() + '-' + Math.random().toString(36).slice(2, 7), ts: d.getTime(), tag: tag(d), uhrzeit: hm(d), ereignis};
  const quelle = (ereignis === 'Pause' || ereignis === 'Ende') ? z.akt : w;
  AUSWAHL.forEach(k => e[k] = quelle[k] || '');
  events.push(e); events = events.filter(x => x.ts > Date.now() - 7 * 864e5); LS.set('st_events', events);
  offen.push(e); LS.set('st_offen', offen);
  if (ereignis === 'Ende') {w = {kunde: '', projekt: '', art: '', notiz: ''}; LS.set('st_w3', w); felder()}
  beruehrt = false; zeige(); senden();
}

// Gedrückt halten (0,6 s) zum Bestätigen
function halten(btn, aktion) {
  let timer = null;
  const ab = () => {clearTimeout(timer); timer = null; btn.classList.remove('laeuft')};
  const an = e => {if (btn.disabled || timer) return; e.preventDefault(); btn.classList.add('laeuft');
    timer = setTimeout(() => {ab(); if (navigator.vibrate) try {navigator.vibrate(40)} catch (_) {} aktion()}, 600)};
  btn.addEventListener('pointerdown', an);
  ['pointerup', 'pointerleave', 'pointercancel'].forEach(x => btn.addEventListener(x, ab));
  btn.addEventListener('keydown', e => {if ((e.key === ' ' || e.key === 'Enter') && !e.repeat) an(e)});
  btn.addEventListener('keyup', ab);
  btn.addEventListener('click', e => e.preventDefault());
  btn.addEventListener('contextmenu', e => e.preventDefault());
}
halten($('bStart'), () => {const z = zustand(); stempeln(z.st === 'aus' ? 'Start' : z.st === 'pause' ? 'Weiter' : 'Wechsel')});
halten($('bPause'), () => stempeln('Pause'));
halten($('bStopp'), () => stempeln('Ende'));

for (const k in FELD) $(FELD[k]).addEventListener('click', () => oeffnen(k));
document.addEventListener('pointerdown', e => {if (!$('liste').hidden && !$('liste').contains(e.target)) schliessen()}, true);
$('notizWeg').addEventListener('click', () => {w.notiz = ''; LS.set('st_w3', w); felder(); zeige()});
addEventListener('keydown', e => {if (e.key === 'Escape' && !$('liste').hidden) schliessen()});
$('bLogin').addEventListener('click', () => msalApp && msalApp.loginRedirect({scopes: SCOPES}).catch(e => {$('loginFehler').textContent = e.message}));
$('sync').addEventListener('click', () => {if (fehler) $('letzte').textContent = fehler; senden()});

function folge() {const z = zustand(); if (!beruehrt && z.st !== 'aus') {AUSWAHL.forEach(k => w[k] = z.akt[k] || ''); felder()}}
felder(); folge(); zeige(); setInterval(zeige, 15000);
addEventListener('online', senden);
document.addEventListener('visibilitychange', () => {if (!document.hidden) {zeige(); senden().then(abgleich)}});
addEventListener('focus', () => senden().then(abgleich));

// Sprachnotiz: Spracherkennung des Browsers (Chrome, Safari); sonst Eingabefeld, dann das Mikrofon der Handytastatur nutzen
const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
{
  const mic = $('mic'); mic.hidden = false; let rec = null;
  const ein = $('notizEingabe');
  const uebernehmen = () => {w.notiz = ein.value.trim(); beruehrt = true; LS.set('st_w3', w); ein.hidden = true; mic.classList.remove('an'); felder(); zeige()};
  ein.addEventListener('keydown', e => {if (e.key === 'Enter') {e.preventDefault(); ein.blur()}});
  ein.addEventListener('blur', uebernehmen);
  mic.addEventListener('click', () => {
    if (!SR) {ein.value = w.notiz || ''; ein.hidden = false; mic.classList.add('an'); ein.focus(); return}
    if (rec) {rec.stop(); return}
    rec = new SR(); rec.lang = 'de-DE'; rec.interimResults = true; rec.continuous = false;
    rec.onresult = ev => {w.notiz = Array.from(ev.results).map(r => r[0].transcript).join(' ').trim(); beruehrt = true; LS.set('st_w3', w); felder(); zeige()};
    rec.onend = rec.onerror = () => {rec = null; mic.classList.remove('an')};
    mic.classList.add('an'); try {rec.start()} catch (e) {rec = null; mic.classList.remove('an')}
  });
}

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
  zeige(); if (konto) {await senden(); abgleich(); auswahlLaden()}
})();

if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
}
