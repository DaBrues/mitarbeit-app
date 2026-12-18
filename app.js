/* Mitarbeit – Web-App für die sonstige Mitarbeit.
   Datei-Weg ohne Microsoft-Anmeldung:
   1. Die Kursdatei (Excel) wird einmal aus OneDrive ausgewählt. Die App liest daraus Kurs, Fach,
      Schülerliste und das aktuelle Quartal.
   2. Jede Stunde wird als CSV-Datei über „Teilen > In Dateien sichern“ in den gemeinsamen
      Ordner „Aktualisierungsdatei“ gelegt (einer für alle Kurse, z. B. Notenmanagement/Aktualisierungsdatei).
   3. Der Knopf „Aktualisieren“ in jeder Kursdatei liest daraus die Zeilen ihres Kurses ein.
   Im Code stehen keine Schülerdaten. */
{
const RATE = ["++", "+", "o", "-", "--"];
const BES = {
  sport: {multi: false, opts: ["Sportsachen vergessen", "Attest"], short: ["Sportsachen vergessen", "Attest"]},
  std:   {multi: true,  opts: ["Hausaufgaben nicht gemacht", "Material nicht dabei"], short: ["HA nicht gemacht", "Material fehlt"]}
};
const isSport = f => /sport/i.test(f || "");
const besFor = f => isSport(f) ? BES.sport : BES.std;
const ORDNER = "Aktualisierungsdatei";

// ---------- Speicher (nur auf diesem Gerät) ----------
const KEY = "mitarbeit.v3";
let S = {cfg: {lock: false, credId: ""}, courses: [], draft: null, queue: [], sent: []};
try { const x = JSON.parse(localStorage.getItem(KEY) || "null"); if (x) S = Object.assign(S, x, {cfg: Object.assign(S.cfg, x.cfg || {})}); } catch (e) {}
const save = () => { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { toast("Speicher voll – bitte gesicherte Stunden löschen"); } };

// ---------- Helfer ----------
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
const pad = n => String(n).padStart(2, "0");
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const deDate = iso => { const [y, m, d] = iso.split("-"); return `${d}.${m}.${y}`; };
const coll = new Intl.Collator("de");
const sortedSus = c => c.sus.map((s, i) => ({n: s[0], v: s[1], i})).sort((a, b) => coll.compare(a.n, b.n) || coll.compare(a.v, b.v));
const course = id => S.courses.find(c => c.id === id);
const uid = () => (crypto.randomUUID ? crypto.randomUUID() : Math.random().toString(36).slice(2) + Date.now().toString(36)).replace(/-/g, "").slice(0, 10);
let toastT;
const toast = t => { const el = $("toast"); el.textContent = t; el.classList.add("on"); clearTimeout(toastT); toastT = setTimeout(() => el.classList.remove("on"), 2800); };
const ask = (title, body, yes = "OK", no = "Abbrechen") => new Promise(res => {
  const d = $("dlg"); $("dlgT").textContent = title; $("dlgB").textContent = body; $("dlgYes").textContent = yes;
  $("dlgNo").textContent = no || ""; $("dlgNo").hidden = !no;
  const done = v => { d.close(); res(v); };
  $("dlgYes").onclick = () => done(true); $("dlgNo").onclick = () => done(false);
  d.showModal();
});

// ---------- Kursdatei einlesen ----------
let pickFor = null;   // null = neuer Kurs, sonst id des Kurses, der neu eingelesen wird
function pickFile(id) { pickFor = id; $("pick").value = ""; $("pick").click(); }
$("pick").onchange = async e => {
  const f = e.target.files[0]; if (!f) return;
  try {
    const wb = XLSX.read(await f.arrayBuffer(), {type: "array", sheets: ["Start", "Sonstige Mitarbeit"]});
    const st = wb.Sheets["Start"], sm = wb.Sheets["Sonstige Mitarbeit"];
    if (!st || !sm) throw new Error("In dieser Datei fehlt der Reiter „Start“ oder „Sonstige Mitarbeit“.");
    const v = (sh, a) => (sh[a] && sh[a].v != null ? String(sh[a].v).trim() : "");
    const sus = [];
    for (let r = 13; r <= 48; r++) if (v(st, "C" + r) && !/beurlaubt/i.test(v(st, "E" + r))) sus.push([v(st, "C" + r), v(st, "D" + r)]);
    if (!sus.length) throw new Error("Auf dem Startblatt stehen keine Namen (Zeilen 13 bis 48).");
    const data = {kurs: v(st, "D5") || f.name.replace(/\.(xlsx|xlsm)$/i, "").replace(/ Klausuren| Sport/i, ""), fach: v(st, "D7"),
                  schuljahr: v(st, "D6"), datei: f.name, sus, quartal: Number(v(sm, "D4")) || 1, eingelesen: new Date().toLocaleDateString("de-DE")};
    if (pickFor && course(pickFor)) {
      const c = course(pickFor);
      if (S.draft && S.draft.cid === c.id && JSON.stringify(c.sus) !== JSON.stringify(sus)) S.draft = null;
      Object.assign(c, data, {quartal: Math.max(c.quartal, data.quartal)});
      toast(`${c.kurs}: Schülerliste aktualisiert`);
    } else {
      const same = S.courses.find(c => c.kurs === data.kurs);
      if (same) { Object.assign(same, data, {quartal: Math.max(same.quartal, data.quartal)}); toast(`${data.kurs} aktualisiert`); }
      else { S.courses.push({id: uid(), ...data}); toast(`${data.kurs} hinzugefügt`); }
    }
    S.courses.sort((a, b) => coll.compare(a.kurs, b.kurs));
    save(); render();
  } catch (err) {
    await ask("Datei passt nicht", err.message || "Die Datei konnte nicht gelesen werden.", "OK", "");
  }
};

// ---------- CSV bauen und sichern ----------
const clean = s => String(s ?? "").replace(/[;\r\n]+/g, " ").trim();
const safeName = s => String(s).replace(/[\\/:*?"<>|]+/g, "-").trim();
function csvOf(job) {
  const head = "Datum;Quartal;Nachname;Vorname;Anwesend;Bewertung;Besonderheit;Eintrags-ID;Kurs";
  return "\uFEFF" + [head, ...job.rows.map(r => [...r.slice(0, 8), job.kurs].map(clean).join(";"))].join("\r\n") + "\r\n";
}
const fileOf = job => new File([csvOf(job)], job.name, {type: "text/csv"});
function download(files) {
  for (const f of files) { const a = document.createElement("a"); a.href = URL.createObjectURL(f); a.download = f.name; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000); }
}

async function share() {
  const jobs = S.queue.slice();
  if (!jobs.length) return;
  const files = jobs.map(fileOf);
  try {
    if (navigator.canShare && navigator.canShare({files})) {
      await navigator.share({files, title: `${jobs.length} ${jobs.length === 1 ? "Stunde" : "Stunden"}`});
    } else {
      download(files);
      if (!await ask("Dateien heruntergeladen", `Lege ${files.length === 1 ? "die Datei" : "die Dateien"} in den Ordner „${ORDNER}“.`, "Erledigt", "Noch nicht")) return;
    }
  } catch (e) {
    if (e.name === "AbortError") { toast("Abgebrochen – die Stunde bleibt hier gespeichert"); return; }
    await ask("Teilen klappt nicht", "Dein Gerät hat das Teilen abgelehnt: " + e.message, "OK", ""); return;
  }
  const ids = new Set(jobs.map(j => j.id));
  S.queue = S.queue.filter(j => !ids.has(j.id));
  S.sent.unshift(...jobs.map(j => ({id: j.id, cid: j.cid, kurs: j.kurs, date: j.date, n: j.rows.length, name: j.name, rows: j.rows, at: new Date().toLocaleString("de-DE")})));
  S.sent = S.sent.slice(0, 30);
  save(); render();
  toast("Gesichert – in Excel auf „Aktualisieren“ tippen");
}
async function shareAgain(id) {
  const j = S.sent.find(x => x.id === id); if (!j) return;
  const f = fileOf(j);
  try {
    if (navigator.canShare && navigator.canShare({files: [f]})) await navigator.share({files: [f], title: j.name});
    else download([f]);
  } catch (e) { if (e.name !== "AbortError") toast("Teilen klappt nicht"); }
}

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
let unlocking = false;
async function unlock(auto) {
  if (unlocking || $("lock").hidden) return;
  unlocking = true;
  try {
    await navigator.credentials.get({publicKey: {challenge: rnd(32), allowCredentials: [{type: "public-key", id: unb64(S.cfg.credId)}], userVerification: "required", timeout: 60000}});
    $("lock").hidden = true;
  } catch (e) { if (auto !== true) toast("Entsperren abgebrochen"); }
  finally { unlocking = false; }
}
let hiddenAt = 0;
// Beim Öffnen sofort Face ID / Touch ID versuchen. Blockiert Safari das, reicht ein Tipp irgendwo auf den Sperrbildschirm.
const showLock = () => {
  if (!(S.cfg.lock && S.cfg.credId)) return;
  $("lock").hidden = false;
  setTimeout(() => unlock(true), 150);
};
document.addEventListener("visibilitychange", () => {
  if (document.hidden) hiddenAt = Date.now();
  else if (hiddenAt && Date.now() - hiddenAt > 120000) showLock();
});
$("lock").addEventListener("click", () => unlock());

// ---------- Ansichten ----------
let view = "home";
function render() {
  if (view === "lesson" && S.draft && course(S.draft.cid)) return lesson();
  if (view === "log") return log();
  if (view === "manage") return manage();
  view = "home"; return home();
}

function home() {
  const pending = S.queue.length;
  $("app").innerHTML = `
  <div class="top"><h1>Mitarbeit</h1><button class="pill" id="man" style="min-height:44px">Kurse &amp; Einstellungen</button></div>
  <div class="hero">
    <span class="num">${pending}</span>
    <p>${pending ? (pending === 1 ? "Stunde ist noch nicht in OneDrive gesichert." : "Stunden sind noch nicht in OneDrive gesichert.") : "Alle Stunden sind in OneDrive gesichert."}</p>
  </div>
  ${pending ? `<div class="queue"><button class="main" id="share">${pending === 1 ? "Stunde" : `Alle ${pending} Stunden`} sichern</button></div>
    <p class="note">${esc([...new Set(S.queue.map(j => j.kurs))].join(", "))}. Im Teilen-Menü „In Dateien sichern“ wählen, dann OneDrive › Notenmanagement › „${ORDNER}“. iOS merkt sich den Ordner fürs nächste Mal.</p>` : ""}
  <h2 style="margin:18px 0 12px">Kurs wählen</h2>
  ${S.courses.length ? `<div class="courses">${S.courses.map(c => `
    <button class="course" data-c="${esc(c.id)}"><b>${esc(c.kurs)}</b>
      <span>${esc(c.fach || "Fach fehlt")} · ${c.sus.length} SchülerInnen · ${c.quartal}. Quartal</span></button>`).join("")}</div>`
    : `<p>Noch kein Kurs da. Tippe auf „Kurs hinzufügen“ und wähle in OneDrive die Excel-Datei des Kurses.</p>`}
  <div class="links"><button class="ghost" id="add">Kurs hinzufügen</button><button class="ghost" id="logb">Gesicherte Stunden</button></div>`;
  document.querySelectorAll("[data-c]").forEach(b => b.onclick = () => start(b.dataset.c));
  $("share") && ($("share").onclick = share);
  $("add").onclick = () => pickFile(null);
  $("logb").onclick = () => { view = "log"; render(); };
  $("man").onclick = () => { view = "manage"; render(); };
}

function manage() {
  $("app").innerHTML = `
  <div class="top"><button class="back" id="back">‹ Zurück</button><span class="pill">Kurse &amp; Einstellungen</span></div>
  <h1>Kurse</h1>
  <div class="list" style="margin-top:14px">${S.courses.map(c => `
    <div class="row mrow"><div class="name"><b>${esc(c.kurs)}</b><small>${esc(c.datei)} · eingelesen am ${esc(c.eingelesen || "–")} · ${c.quartal}. Quartal</small></div>
      <div class="macts"><button class="ghost" data-re="${esc(c.id)}">Schülerliste neu einlesen</button><button class="ghost neg" data-del="${esc(c.id)}" aria-label="${esc(c.kurs)} entfernen">Kurs entfernen</button></div></div>`).join("") || "<p>Noch keine Kurse.</p>"}</div>
  <div class="links"><button class="ghost" id="add">Kurs hinzufügen</button></div>
  <p class="note">„Schülerliste neu einlesen“ brauchst du, wenn sich die Schülerliste in Excel geändert hat.</p>
  <h2 style="margin:26px 0 10px">Sperre</h2>
  <label class="check" style="font-weight:600"><input type="checkbox" id="lck" ${S.cfg.lock ? "checked" : ""}> Mit Face ID / Touch ID sperren</label>
  <p class="note">Die App speichert Kurse und noch nicht gesicherte Stunden nur auf diesem Gerät. Nichts davon geht an einen Server.</p>`;
  $("back").onclick = () => { view = "home"; render(); };
  $("add").onclick = () => pickFile(null);
  document.querySelectorAll("[data-re]").forEach(b => b.onclick = () => pickFile(b.dataset.re));
  document.querySelectorAll("[data-del]").forEach(b => b.onclick = async () => {
    const c = course(b.dataset.del);
    const open = S.queue.filter(j => j.cid === c.id).length;
    if (!await ask(`${c.kurs} entfernen?`, open ? `Achtung: ${open} Stunden sind noch nicht gesichert und gehen verloren. Die Excel-Datei bleibt unverändert.` : "Der Kurs verschwindet nur aus der App. Die Excel-Datei bleibt unverändert.", "Entfernen")) return;
    S.courses = S.courses.filter(x => x.id !== c.id); S.queue = S.queue.filter(j => j.cid !== c.id);
    if (S.draft && S.draft.cid === c.id) S.draft = null;
    save(); render();
  });
  $("lck").onchange = async e => {
    if (e.target.checked) { if (!await enableLock()) e.target.checked = false; }
    else { S.cfg.lock = false; S.cfg.credId = ""; save(); }
  };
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
      <div class="seg att big"><button data-i="${s.i}" data-a="da" aria-pressed="${!off}" class="p">da</button><button data-i="${s.i}" data-a="k" aria-pressed="${off}" class="n">krank</button></div></div>`;
    return `<div class="row ${off ? "off" : ""}">${name}
      ${off ? `<span class="pill">–</span>` : `<div class="seg">${RATE.map(r => `<button data-i="${s.i}" data-r="${esc(r)}" class="${r[0] === "+" ? "p" : r[0] === "-" ? "n" : ""}" aria-pressed="${R.r === r}" aria-label="${esc(s.v)} ${esc(r)}">${r === "-" ? "–" : r === "--" ? "– –" : r === "++" ? "+ +" : esc(r)}</button>`).join("")}</div>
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
  if (!await ask("1. Quartal beenden?", `Ab jetzt zählen alle neuen Stunden in ${c.kurs} zum 2. Quartal (SoMi 2). Excel übernimmt das beim nächsten „Aktualisieren“.`, "Beenden")) return;
  c.quartal = 2; save(); render(); toast("2. Quartal läuft");
}

async function finish() {
  const D = S.draft, c = course(D.cid), list = sortedSus(c);
  const open = list.filter(s => D.rows[s.i].a === "da" && !D.rows[s.i].r);
  const msg = open.length
    ? `${open.length} ${open.length === 1 ? "Person ist" : "Personen sind"} noch ohne Bewertung (z. B. ${open[0].v} ${open[0].n}). Trotzdem speichern?`
    : `Die Stunde vom ${deDate(D.date)} wird gespeichert. Danach sicherst du sie in den Ordner „${ORDNER}“.`;
  if (!await ask("Stunde speichern?", msg, "Speichern")) return;
  const id = uid(), now = new Date();
  const rows = list.map((s, k) => { const R = D.rows[s.i]; return [D.date, c.quartal, s.n, s.v, R.a, R.a === "k" ? "" : R.r, R.b.join(", "), `${id}-${k + 1}`]; });
  const name = safeName(`${c.kurs} ${D.date} ${pad(now.getHours())}${pad(now.getMinutes())}.csv`);
  S.queue.push({id, cid: c.id, kurs: c.kurs, date: D.date, name, rows});
  S.draft = null; save(); view = "home"; render(); scrollTo(0, 0);
}

function log() {
  $("app").innerHTML = `
  <div class="top"><button class="back" id="back">‹ Kurse</button><span class="pill">Auf diesem Gerät</span></div>
  <h1>Gesicherte Stunden</h1>
  <p class="note">Die letzten 30 Stunden. Falls eine Datei nicht in Excel angekommen ist, kannst du sie hier noch einmal sichern. Doppelte Zeilen überspringt Excel.</p>
  ${S.sent.length ? `<div class="list">${S.sent.map(j => `
    <div class="row mrow"><div class="name"><b>${esc(j.kurs)}</b> · ${esc(deDate(j.date))}<small>${j.n} Zeilen · gesichert ${esc(j.at)}</small></div>
    <div class="macts"><button class="ghost" data-again="${esc(j.id)}">Nochmal sichern</button></div></div>`).join("")}</div>`
    : `<p>Noch keine Stunde gesichert.</p>`}`;
  $("back").onclick = () => { view = "home"; render(); };
  document.querySelectorAll("[data-again]").forEach(b => b.onclick = () => shareAgain(b.dataset.again));
}

// ---------- Start ----------
showLock();
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js").catch(() => {});
if (S.draft && course(S.draft.cid)) view = "lesson";
render();
}
