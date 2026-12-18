/* Mitarbeit – Web-App für die sonstige Mitarbeit.
   Liest Kurse und Schülerlisten aus Excel-Dateien in OneDrive und hängt pro Stunde
   Zeilen an die Tabelle "SoMi" im Reiter "Sonstige Mitarbeit" an (Microsoft Graph).
   Im Code stehen keine Schülerdaten: alles kommt zur Laufzeit aus OneDrive. */
{
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = ["Files.ReadWrite", "User.Read"];
const RATE = ["++", "+", "o", "-", "--"];
const BES = {
  sport: {multi: false, opts: ["Sportsachen vergessen", "Attest"], short: ["Sportsachen vergessen", "Attest"]},
  std:   {multi: true,  opts: ["Hausaufgaben nicht gemacht", "Material nicht dabei"], short: ["HA nicht gemacht", "Material fehlt"]}
};
const isSport = f => /sport/i.test(f || "");
const besFor = f => isSport(f) ? BES.sport : BES.std;
const SOMI_SHEET = "Sonstige Mitarbeit", TABLE = "SoMi";

// ---------- Speicher (nur auf diesem Gerät) ----------
const KEY = "mitarbeit.v2";
let S = {cfg: {clientId: "", folder: "Notenmanagement", lock: false, credId: ""}, courses: [], loadedAt: "", draft: null, queue: [], sent: []};
try { const x = JSON.parse(localStorage.getItem(KEY) || "null"); if (x) S = Object.assign(S, x, {cfg: Object.assign(S.cfg, x.cfg || {})}); } catch (e) {}
const save = () => { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) {} };

// ---------- Helfer ----------
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`; };
const deDate = iso => { const [y, m, d] = iso.split("-"); return `${d}.${m}.${y}`; };
const serial = iso => { const [y, m, d] = iso.split("-").map(Number); return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; };
const coll = new Intl.Collator("de");
const sortedSus = c => c.sus.map((s, i) => ({n: s[0], v: s[1], i})).sort((a, b) => coll.compare(a.n, b.n) || coll.compare(a.v, b.v));
const course = id => S.courses.find(c => c.id === id);
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Math.random().toString(36).slice(2)).slice(0, 8);
const sleep = ms => new Promise(r => setTimeout(r, ms));
let toastT;
const toast = t => { const el = $("toast"); el.textContent = t; el.classList.add("on"); clearTimeout(toastT); toastT = setTimeout(() => el.classList.remove("on"), 2600); };
const ask = (title, body, yes = "OK", no = "Abbrechen") => new Promise(res => {
  const d = $("dlg"); $("dlgT").textContent = title; $("dlgB").textContent = body; $("dlgYes").textContent = yes;
  $("dlgNo").textContent = no; $("dlgNo").hidden = !no;
  const done = v => { d.close(); res(v); };
  $("dlgYes").onclick = () => done(true); $("dlgNo").onclick = () => done(false);
  d.showModal();
});

// ---------- Microsoft-Anmeldung ----------
let pca = null, account = null;
const redirectUri = location.origin + location.pathname.replace(/index\.html$/, "");
async function initAuth() {
  if (!S.cfg.clientId || !window.msal) return;
  pca = new msal.PublicClientApplication({
    auth: {clientId: S.cfg.clientId, authority: "https://login.microsoftonline.com/consumers", redirectUri},
    cache: {cacheLocation: "localStorage"}
  });
  await pca.initialize();
  try {
    const r = await pca.handleRedirectPromise();
    if (r && r.account) account = r.account;
  } catch (e) { showErr("Anmeldung fehlgeschlagen: " + (e.errorMessage || e.message)); }
  account = account || pca.getAllAccounts()[0] || null;
  if (account) pca.setActiveAccount(account);
}
const login = () => pca.loginRedirect({scopes: SCOPES, prompt: "select_account"});
async function logout() {
  if (!await ask("Abmelden?", "Die App vergisst deine Microsoft-Anmeldung und die geladenen Kurse auf diesem Gerät. Ungesendete Stunden bleiben erhalten.", "Abmelden")) return;
  S.courses = []; save();
  await pca.logoutRedirect({account, postLogoutRedirectUri: redirectUri});
}
async function token() {
  try { return (await pca.acquireTokenSilent({scopes: SCOPES, account})).accessToken; }
  catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|consent_required/.test(e.errorCode || "")) {
      await pca.acquireTokenRedirect({scopes: SCOPES, account}); throw new Error("Weiterleitung zur Anmeldung");
    }
    throw e;
  }
}
async function g(path, opt = {}) {
  const t = await token();
  for (let attempt = 0; ; attempt++) {
    const r = await fetch(GRAPH + path, {...opt, headers: {Authorization: "Bearer " + t, "Content-Type": "application/json", ...(opt.headers || {})}});
    if ((r.status === 429 || r.status === 503 || r.status === 504) && attempt < 3) { await sleep(1500 * (attempt + 1)); continue; }
    if (!r.ok) { const b = await r.text(); const err = new Error(`Microsoft meldet ${r.status}: ${b.slice(0, 200)}`); err.status = r.status; throw err; }
    return r.status === 204 ? null : r.json();
  }
}
const pathEnc = p => p.split("/").filter(Boolean).map(encodeURIComponent).join("/");
const ws = name => `worksheets('${encodeURIComponent(name.replace(/'/g, "''"))}')`;
const wb = id => `/me/drive/items/${id}/workbook`;

// ---------- Kurse aus OneDrive laden ----------
async function listXlsx(itemPath, depth, out) {
  const r = await g(`/me/drive/root:/${pathEnc(itemPath)}:/children?$select=id,name,folder,file&$top=200`);
  for (const it of r.value) {
    if (it.folder && depth > 0) await listXlsx(itemPath + "/" + it.name, depth - 1, out);
    else if (it.file && /\.xlsx$/i.test(it.name) && !/erwartungshorizont/i.test(it.name) && !it.name.startsWith("~$")) out.push({id: it.id, name: it.name, path: itemPath});
  }
  return out;
}
async function readCourse(f) {
  // Nur Dateien mit Reiter "Sonstige Mitarbeit" und Tabelle "SoMi" zählen als Kurs.
  try { await g(`${wb(f.id)}/tables/${TABLE}?$select=name`); } catch (e) { if (e.status === 404) return null; throw e; }
  const head = await g(`${wb(f.id)}/${ws("Start")}/range(address='D5:D9')?$select=values`);
  const list = await g(`${wb(f.id)}/${ws("Start")}/range(address='C13:E48')?$select=values`);
  const qv = await g(`${wb(f.id)}/${ws(SOMI_SHEET)}/range(address='D4')?$select=values`);
  const [[kurs], [schuljahr], [fach]] = head.values;
  const sus = list.values.filter(r => String(r[0]).trim() && !/beurlaubt/i.test(r[2])).map(r => [String(r[0]).trim(), String(r[1]).trim()]);
  return {id: f.id, datei: f.name, ordner: f.path, kurs: String(kurs || f.name.replace(/\.xlsx$/i, "")), schuljahr: String(schuljahr || ""),
          fach: String(fach || ""), quartal: Number(qv.values[0][0]) || 1, sus};
}
let loading = false;
async function loadCourses(manual) {
  if (loading || !account) return;
  if (!navigator.onLine) { if (manual) toast("Kein Netz – die zuletzt geladenen Kurse bleiben"); return; }
  loading = true; if (view === "home") render();
  try {
    const files = await listXlsx(S.cfg.folder, 3, []);
    const out = [];
    for (const f of files) { const c = await readCourse(f); if (c) out.push(c); }
    out.sort((a, b) => coll.compare(a.kurs, b.kurs));
    S.courses = out; S.loadedAt = new Date().toLocaleString("de-DE"); save();
    if (manual) toast(`${out.length} Kurse geladen`);
  } catch (e) {
    if (e.status === 404) showErr(`Den Ordner „${S.cfg.folder}“ gibt es in deinem OneDrive nicht. Prüfe ihn in den Einstellungen.`);
    else if (!/Weiterleitung/.test(e.message)) showErr("Kurse konnten nicht geladen werden. " + e.message);
  } finally { loading = false; if (view === "home") render(); }
}

// ---------- Senden mit Warteschlange ----------
let sending = false;
async function sendQueue() {
  if (sending || !S.queue.length || !account) return;
  if (!navigator.onLine) { toast("Kein Netz – wird automatisch gesendet, sobald du online bist"); return; }
  sending = true;
  try {
    while (S.queue.length) {
      const job = S.queue[0];
      if (job.tries > 0 && await alreadyThere(job)) { /* schon angekommen */ }
      else {
        job.tries = (job.tries || 0) + 1; save();
        await g(`${wb(job.fileId)}/tables/${TABLE}/rows/add`, {method: "POST", body: JSON.stringify({values: job.rows})});
      }
      S.sent.unshift({kurs: job.kurs, datei: job.datei, date: job.date, n: job.rows.length, at: new Date().toLocaleString("de-DE")});
      S.sent = S.sent.slice(0, 40);
      S.queue.shift(); save();
      toast(`${job.kurs}: in Excel gespeichert`);
    }
  } catch (e) {
    if (!/Weiterleitung/.test(e.message)) toast("Senden klappt gerade nicht – ich versuche es später wieder");
    console.warn(e);
  } finally { sending = false; if (view === "home") render(); }
}
async function alreadyThere(job) {
  try {
    const r = await g(`${wb(job.fileId)}/tables/${TABLE}/columns/itemAt(index=7)/dataBodyRange?$select=values`);
    const ids = new Set(r.values.map(v => String(v[0])));
    return ids.has(job.rows[0][7]);
  } catch (e) { return false; }
}
addEventListener("online", () => { sendQueue(); });
setInterval(() => { if (S.queue.length) sendQueue(); }, 60000);

// ---------- Face ID / Touch ID (Sperre auf diesem Gerät) ----------
const b64 = buf => btoa(String.fromCharCode(...new Uint8Array(buf)));
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const rnd = n => crypto.getRandomValues(new Uint8Array(n));
async function enableLock() {
  if (!window.PublicKeyCredential) { await ask("Nicht möglich", "Dieses Gerät unterstützt keine Sperre mit Face ID oder Touch ID im Browser.", "OK", ""); return false; }
  try {
    const cred = await navigator.credentials.create({publicKey: {
      challenge: rnd(32), rp: {name: "Mitarbeit"}, user: {id: rnd(16), name: "Lehrkraft", displayName: "Lehrkraft"},
      pubKeyCredParams: [{type: "public-key", alg: -7}, {type: "public-key", alg: -257}],
      authenticatorSelection: {authenticatorAttachment: "platform", userVerification: "required", residentKey: "discouraged"}, timeout: 60000}});
    S.cfg.credId = b64(cred.rawId); S.cfg.lock = true; save(); return true;
  } catch (e) { toast("Face ID wurde nicht eingerichtet"); return false; }
}
async function unlock() {
  try {
    await navigator.credentials.get({publicKey: {challenge: rnd(32), allowCredentials: [{type: "public-key", id: unb64(S.cfg.credId)}], userVerification: "required", timeout: 60000}});
    $("lock").hidden = true; lockedAt = 0;
  } catch (e) { toast("Entsperren abgebrochen"); }
}
let hiddenAt = 0, lockedAt = 0;
const showLock = () => { if (S.cfg.lock && S.cfg.credId) { $("lock").hidden = false; lockedAt = Date.now(); } };
document.addEventListener("visibilitychange", () => {
  if (document.hidden) hiddenAt = Date.now();
  else if (hiddenAt && Date.now() - hiddenAt > 120000) showLock();
});
$("unlock").onclick = unlock;

// ---------- Ansichten ----------
let view = "home", errMsg = "";
const showErr = m => { errMsg = m; render(); };
const errBox = () => errMsg ? `<div class="err">${esc(errMsg)}</div>` : "";

function render() {
  if (!S.cfg.clientId || view === "settings") return settings();
  if (!account) return welcome();
  if (view === "lesson" && S.draft && course(S.draft.cid)) return lesson();
  if (view === "log") return log();
  view = "home"; return home();
}

function welcome() {
  $("app").innerHTML = `
  <div class="top"><h1>Mitarbeit</h1></div>
  <div class="hero"><p>Melde dich mit deinem Microsoft-Konto an. Danach liest die App deine Kurse aus dem OneDrive-Ordner „${esc(S.cfg.folder)}“.</p></div>
  ${errBox()}
  <button class="main" id="login">Mit Microsoft anmelden</button>
  <div class="links"><button class="ghost" id="set">Einstellungen</button></div>`;
  $("login").onclick = login; $("set").onclick = () => { view = "settings"; render(); };
}

function settings() {
  const c = S.cfg;
  $("app").innerHTML = `
  <div class="top">${c.clientId ? `<button class="back" id="back">‹ Zurück</button>` : `<h1>Mitarbeit</h1>`}<span class="pill">Einstellungen</span></div>
  ${c.clientId ? "<h1>Einstellungen</h1>" : `<div class="hero"><p>Einmalige Einrichtung: Trag die Anwendungs-ID aus deiner Microsoft-Registrierung ein.</p></div>`}
  <form class="form" id="f">
    <label>Anwendungs-ID (Client-ID)<small>Aus dem Microsoft-Portal, sieht aus wie 1a2b3c4d-…</small><input type="text" id="cid" value="${esc(c.clientId)}" autocomplete="off" autocapitalize="off" spellcheck="false"></label>
    <label>Ordner in OneDrive<small>Darin und in bis zu drei Unterordnern sucht die App nach Kursdateien.</small><input type="text" id="fld" value="${esc(c.folder)}" autocapitalize="off"></label>
    <label class="check"><input type="checkbox" id="lck" ${c.lock ? "checked" : ""}> Mit Face ID / Touch ID sperren</label>
    <button class="main" type="submit">Speichern</button>
  </form>
  ${account ? `<div class="links"><button class="ghost" id="out">Abmelden (${esc(account.username)})</button></div>` : ""}
  <p class="note">Gespeichert wird nur auf diesem Gerät. Schülerdaten liegen nur in deinem OneDrive und als Zwischenspeicher auf diesem Gerät.</p>`;
  $("back") && ($("back").onclick = () => { view = "home"; render(); });
  $("out") && ($("out").onclick = logout);
  $("f").onsubmit = async e => {
    e.preventDefault();
    const cid = $("cid").value.trim(), fld = $("fld").value.trim().replace(/^\/+|\/+$/g, "") || "Notenmanagement";
    const wantLock = $("lck").checked;
    if (!/^[0-9a-f-]{36}$/i.test(cid)) { toast("Die Anwendungs-ID hat 36 Zeichen mit Bindestrichen"); return; }
    const changedId = cid !== c.clientId, changedFolder = fld !== c.folder;
    c.clientId = cid; c.folder = fld;
    if (wantLock && !c.lock) await enableLock(); else if (!wantLock) { c.lock = false; c.credId = ""; }
    save();
    if (changedId) { location.reload(); return; }
    view = "home"; errMsg = ""; render();
    if (changedFolder) loadCourses(true);
  };
}

function home() {
  const pending = S.queue.length;
  $("app").innerHTML = `
  <div class="top"><h1>Mitarbeit</h1><button class="pill" id="set" style="min-height:44px">Einstellungen</button></div>
  <div class="hero">
    <span class="num">${pending}</span>
    <p>${pending ? (pending === 1 ? "Stunde wartet aufs Senden an Excel." : "Stunden warten aufs Senden an Excel.") : "Alles ist in Excel angekommen."}</p>
  </div>
  ${errBox()}
  <div class="top" style="padding:0 0 12px"><h2>Kurs wählen</h2><button class="pill" id="reload" style="min-height:44px">${loading ? "Lädt …" : "Neu laden"}</button></div>
  ${S.courses.length ? `<div class="courses">${S.courses.map(c => `
    <button class="course" data-c="${esc(c.id)}"><b>${esc(c.kurs)}</b>
      <span>${esc(c.fach || "Fach fehlt")} · ${c.sus.length} SchülerInnen · ${c.quartal}. Quartal</span></button>`).join("")}</div>`
    : `<p>${loading ? "Kurse werden aus OneDrive geladen …" : `Keine Kursdateien gefunden. Die App sucht im Ordner „${esc(S.cfg.folder)}“ nach Excel-Dateien mit dem Reiter „Sonstige Mitarbeit“.`}</p>`}
  <div class="queue">
    ${pending ? `<button class="main" id="send">${sending ? "Sendet …" : "Jetzt senden"}</button>` : ""}
    <button class="ghost" id="logb">Gesendete Stunden</button>
  </div>
  ${S.loadedAt ? `<p class="note">Kurse zuletzt geladen: ${esc(S.loadedAt)}</p>` : ""}`;
  document.querySelectorAll("[data-c]").forEach(b => b.onclick = () => start(b.dataset.c));
  $("send") && ($("send").onclick = sendQueue);
  $("reload").onclick = () => { errMsg = ""; loadCourses(true); };
  $("logb").onclick = () => { view = "log"; render(); };
  $("set").onclick = () => { view = "settings"; render(); };
}

function start(cid) {
  const c = course(cid);
  if (S.draft && S.draft.cid !== cid) S.draft = null;
  if (!S.draft) S.draft = {cid, date: today(), step: "att", rows: Object.fromEntries(c.sus.map((s, i) => [i, {a: "da", r: "", b: []}]))};
  save(); view = "lesson"; render(); scrollTo(0, 0);
}

function lesson() {
  const D = S.draft, c = course(D.cid), B = besFor(c.fach), list = sortedSus(c);
  list.forEach(s => { D.rows[s.i] = D.rows[s.i] || {a: "da", r: "", b: []}; });
  const present = list.filter(s => D.rows[s.i].a === "da");
  const rated = present.filter(s => D.rows[s.i].r).length;
  const rowsHtml = list.map(s => {
    const R = D.rows[s.i], off = R.a === "k";
    const name = `<div class="name"><b>${esc(s.n)}</b>, ${esc(s.v)}${D.step === "rate" && !off && isSport(c.fach) && R.b.length ? `<small>Bewertung gilt fürs Protokoll</small>` : ""}${off && D.step === "rate" ? `<small>krank</small>` : ""}</div>`;
    if (D.step === "att") return `<div class="row ${off ? "off" : ""}">${name}
      <div class="seg att"><button data-i="${s.i}" data-a="da" aria-pressed="${!off}">da</button><button data-i="${s.i}" data-a="k" aria-pressed="${off}" class="n">k</button></div></div>`;
    return `<div class="row ${off ? "off" : ""}">${name}
      ${off ? `<span class="pill">–</span>` : `<div class="seg">${RATE.map(r => `<button data-i="${s.i}" data-r="${esc(r)}" class="${r[0] === "+" ? "p" : r[0] === "-" ? "n" : ""}" aria-pressed="${R.r === r}" aria-label="${esc(s.v)} ${esc(r)}">${r === "-" ? "–" : r === "--" ? "––" : esc(r)}</button>`).join("")}</div>
      <div class="chips">${B.opts.map((o, k) => `<button class="chip" data-i="${s.i}" data-b="${k}" aria-pressed="${R.b.includes(o)}">${esc(B.short[k])}</button>`).join("")}</div>`}
    </div>`;
  }).join("");
  $("app").innerHTML = `
  <div class="top"><button class="back" id="back">‹ Kurse</button><span class="pill">${c.quartal}. Quartal · <button class="pill" id="endq" style="min-height:auto;text-decoration:underline">Quartal beenden</button></span></div>
  <h1>${esc(c.kurs)}</h1>
  <div class="bar"><label>Datum<input type="date" id="date" value="${esc(D.date)}"></label><span class="pill">${esc(c.fach)} · ${list.length} SchülerInnen</span></div>
  <div class="steps"><button id="s1" aria-current="${D.step === "att"}">1 · Anwesenheit</button><button id="s2" aria-current="${D.step === "rate"}">2 · Bewertung</button></div>
  <div class="list">${rowsHtml}</div>
  <div class="foot">
    ${D.step === "att"
      ? `<span class="info">${present.length} da · ${list.length - present.length} krank</span><button class="main" id="next">Weiter</button>`
      : `<span class="info">${rated} von ${present.length} bewertet</span><button class="main" id="fin">Stunde speichern</button>`}
  </div>`;
  $("back").onclick = async () => {
    if (await ask("Stunde verwerfen?", "Die Eingaben dieser Stunde werden nicht gespeichert.", "Verwerfen")) { S.draft = null; save(); view = "home"; render(); }
  };
  $("date").onchange = e => { D.date = e.target.value || today(); save(); };
  $("s1").onclick = () => { D.step = "att"; save(); render(); };
  $("s2").onclick = () => { D.step = "rate"; save(); render(); };
  $("next") && ($("next").onclick = () => { D.step = "rate"; save(); render(); scrollTo(0, 0); });
  $("fin") && ($("fin").onclick = finish);
  $("endq").onclick = endQuarter;
  document.querySelectorAll("[data-a]").forEach(b => b.onclick = () => { const R = D.rows[b.dataset.i]; R.a = b.dataset.a; if (R.a === "k") { R.r = ""; R.b = []; } save(); keep(render); });
  document.querySelectorAll("[data-r]").forEach(b => b.onclick = () => { const R = D.rows[b.dataset.i]; R.r = R.r === b.dataset.r ? "" : b.dataset.r; save(); keep(render); });
  document.querySelectorAll("[data-b]").forEach(b => b.onclick = () => {
    const R = D.rows[b.dataset.i], o = B.opts[b.dataset.b];
    R.b = R.b.includes(o) ? R.b.filter(x => x !== o) : B.multi ? [...R.b, o] : [o];
    save(); keep(render);
  });
}
const keep = fn => { const y = scrollY; fn(); scrollTo(0, y); };

async function endQuarter() {
  const c = course(S.draft.cid);
  if (c.quartal >= 2) { await ask("Schon im 2. Quartal", "Diese Datei gilt für ein Halbjahr. Für das nächste Halbjahr legst du eine neue Datei an.", "OK", ""); return; }
  if (!navigator.onLine) { await ask("Kein Netz", "Das Quartal lässt sich nur mit Internet beenden, weil es direkt in der Excel-Datei umgestellt wird.", "OK", ""); return; }
  if (!await ask("1. Quartal beenden?", `Ab jetzt zählen alle neuen Stunden in ${c.kurs} zum 2. Quartal (SoMi 2). Das steht danach auch in der Excel-Datei.`, "Beenden")) return;
  try {
    await g(`${wb(c.id)}/${ws(SOMI_SHEET)}/range(address='D4')`, {method: "PATCH", body: JSON.stringify({values: [[2]]})});
    c.quartal = 2; save(); render(); toast("2. Quartal läuft");
  } catch (e) { if (!/Weiterleitung/.test(e.message)) toast("Hat nicht geklappt. " + e.message); }
}

async function finish() {
  const D = S.draft, c = course(D.cid), list = sortedSus(c);
  const open = list.filter(s => D.rows[s.i].a === "da" && !D.rows[s.i].r);
  const msg = open.length
    ? `${open.length} ${open.length === 1 ? "Person ist" : "Personen sind"} noch ohne Bewertung (z. B. ${open[0].v} ${open[0].n}). Trotzdem ${list.length} Zeilen in „${c.datei}“ schreiben?`
    : `${list.length} Zeilen für den ${deDate(D.date)} werden in „${c.datei}“ geschrieben. Danach lässt sich die Stunde nur noch in Excel ändern.`;
  if (!await ask("Stunde speichern?", msg, "Speichern")) return;
  const rows = list.map(s => { const R = D.rows[s.i]; return [serial(D.date), c.quartal, s.n, s.v, R.a, R.a === "k" ? "" : R.r, R.b.join(", "), uid()]; });
  S.queue.push({fileId: c.id, kurs: c.kurs, datei: c.datei, date: D.date, rows, tries: 0});
  S.draft = null; save(); view = "home"; render(); scrollTo(0, 0);
  sendQueue();
}

function log() {
  $("app").innerHTML = `
  <div class="top"><button class="back" id="back">‹ Kurse</button><span class="pill">Auf diesem Gerät</span></div>
  <h1>Gesendete Stunden</h1>
  ${S.queue.length ? `<h2 style="margin:20px 0 8px">Wartet noch</h2>${S.queue.map(j => `<p>${esc(j.kurs)} · ${esc(deDate(j.date))} · ${j.rows.length} Zeilen</p>`).join("")}` : ""}
  <h2 style="margin:20px 0 8px">Angekommen</h2>
  ${S.sent.length ? `<div class="scroll"><table><thead><tr><th>Kurs</th><th>Stunde</th><th>Zeilen</th><th>Gesendet</th></tr></thead>
    <tbody>${S.sent.map(j => `<tr><td>${esc(j.kurs)}</td><td>${esc(deDate(j.date))}</td><td>${j.n}</td><td>${esc(j.at)}</td></tr>`).join("")}</tbody></table></div>`
    : `<p>Noch keine Stunde gesendet.</p>`}`;
  $("back").onclick = () => { view = "home"; render(); };
}

// ---------- Start ----------
(async () => {
  showLock();
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
  try { await initAuth(); } catch (e) { errMsg = "Anmeldung konnte nicht starten: " + e.message; }
  if (S.draft && course(S.draft.cid)) view = "lesson";
  render();
  if (account) { loadCourses(false); sendQueue(); }
})();
}
