"use strict";
// Urlaubspreise – Desktop-App. Single-Page-App ohne Fremdbibliotheken; Daten kommen aus der
// lokalen JSON-API (desktop/server.py), die auf der SQLite-Datenbank urlaub.db arbeitet.

// ------------------------------------------------------------ Hilfen
const M = document.getElementById("main");
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
const eur = p => p == null ? "–" : Math.round(p).toLocaleString("de-DE") + " €";
const fd = iso => iso ? iso.slice(8, 10) + "." + iso.slice(5, 7) + "." : "";
const fdl = iso => iso ? iso.slice(8, 10) + "." + iso.slice(5, 7) + "." + iso.slice(0, 4) : "";
const fzeit = iso => iso ? fd(iso) + " " + iso.slice(11, 16) : "–";
const fdauer = m => m == null ? "–" : Math.floor(m / 60) + "h" + String(m % 60).padStart(2, "0");
const stopps = u => u === 0 ? '<span class="marke-s gut">direkt</span>' : u == null ? "?" : u + " Stopp" + (u > 1 ? "s" : "");
const heute = () => new Date().toISOString().slice(0, 10);
const plusTage = (iso, n) => { const d = new Date(iso + "T12:00:00"); d.setDate(d.getDate() + n); return d.toISOString().slice(0, 10); };
const tageZw = (a, b) => Math.round((new Date(b + "T12:00:00") - new Date(a + "T12:00:00")) / 864e5);
const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => [...root.querySelectorAll(sel)];

function alterText(h){
  if (h == null) return "–";
  if (h < 1) return "gerade eben";
  if (h < 36) return "vor " + Math.round(h) + " Std.";
  return "vor " + Math.round(h / 24) + " Tagen";
}
function alterH(iso){ return iso ? (Date.now() - new Date(iso).getTime()) / 36e5 : null; }

const STATUS_ART = {OK: "gut", TEILWEISE: "akzent", LAEUFT: "akzent", KEINE_TREFFER: "warn", BLOCKIERT: "schlecht",
  FEHLER: "schlecht", KONFIG_FEHLER: "schlecht", ZEITRAUM_VERGANGEN: "warn", ABGEBROCHEN: "warn", UEBERSPRUNGEN: "",
  NICHTS_ZU_TUN: "", CONFIG_GESPERRT: "warn"};
const statusMarke = s => `<span class="marke-s ${STATUS_ART[s] || ""}">${esc(String(s || "").replace(/_/g, " ").toLowerCase())}</span>`;

async function api(pfad, opt = {}){
  const r = await fetch("/api/" + pfad, {
    method: opt.method || (opt.body !== undefined ? "POST" : "GET"),
    headers: {"Content-Type": "application/json", "X-Urlaub": "1"},
    body: opt.body !== undefined ? JSON.stringify(opt.body) : undefined,
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.fehler || "HTTP " + r.status);
  return j;
}

function toast(text, art = ""){
  const t = document.createElement("div");
  t.className = "toast " + art; t.textContent = text;
  $("#toasts").appendChild(t);
  setTimeout(() => t.remove(), art === "schlecht" ? 9000 : 4500);
}
async function aktion(fn, erfolg){
  try { const r = await fn(); if (erfolg) toast(erfolg, "gut"); return r; }
  catch (e){ toast(e.message, "schlecht"); throw e; }
}

function balken(preis, schwelle){
  if (preis == null) return "";
  if (schwelle == null) return `<div class="balken"><i style="width:60%"></i></div>`;
  const max = schwelle * 1.6, w = Math.min(preis / max, 1) * 100, s = schwelle / max * 100;
  return `<div class="balken" title="${eur(preis)} von ${eur(schwelle)}"><i class="${preis <= schwelle ? "gut" : "schlecht"}" style="width:${w}%"></i><b style="left:${s}%"></b></div>`;
}
function abstand(preis, schwelle){
  if (preis == null || schwelle == null) return "";
  const d = preis - schwelle;
  return `<span class="preis ${d <= 0 ? "gut" : "schlecht"}">${d > 0 ? "+" : ""}${Math.round(d).toLocaleString("de-DE")} €</span>`;
}
const ortTitel = code => { const n = flughafenName(code); return n ? ` title="${esc(n)}"` : ""; };
const route = (o, d) => `<span${ortTitel(o)}>${esc(o)}</span> → <span${ortTitel(d)}>${esc(d)}</span>`;

// ------------------------------------------------------------ Router, ungespeicherte Aenderungen
let dirty = false, aktHash = location.hash, ignoriere = false, aufraeumen = [];
// Jede Navigation bekommt eine Nummer; langsame Antworten einer verlassenen Seite werden verworfen.
let ANSICHT = 0;
class Veraltet extends Error {}
const pruefe = nr => { if (nr !== ANSICHT) throw new Veraltet(); };

function setzeDirty(v){
  dirty = v;
  $$(".dirty").forEach(e => e.textContent = v ? "Ungespeicherte Änderungen" : "");
}
window.addEventListener("hashchange", () => {
  if (ignoriere){ ignoriere = false; return; }
  if (dirty && !confirm("Ungespeicherte Änderungen verwerfen?")){ ignoriere = true; location.hash = aktHash; return; }
  setzeDirty(false); aktHash = location.hash; zeige();
});
window.addEventListener("beforeunload", e => { if (dirty){ e.preventDefault(); e.returnValue = ""; } });

async function zeige(){
  aufraeumen.forEach(f => f()); aufraeumen = [];
  ANSICHT++;
  const teile = location.hash.replace(/^#\/?/, "").split("/").filter(Boolean);
  const r = teile[0] || "";
  $$("#nav a").forEach(a => a.classList.toggle("an", a.dataset.r === r));
  try {
    if (r === "") await vUebersicht();
    else if (r === "reisen") await vReisen(teile[1], teile[2]);
    else if (r === "preise") await vPreise();
    else if (r === "verlauf") await vVerlauf(teile[1]);
    else if (r === "laeufe") await vLaeufe(teile[1]);
    else if (r === "einstellungen") await vEinstellungen();
    else if (r === "system") await vSystem();
    else M.innerHTML = '<p class="leer">Seite nicht gefunden.</p>';
  } catch (e){
    if (e instanceof Veraltet) return;
    M.innerHTML = `<div class="hinweis schlecht">Fehler: ${esc(e.message)}</div>`;
  }
}
function kopf(titel, unter, rechts = ""){
  return `<div class="kopf"><div><h1>${titel}</h1>${unter ? `<div class="unter">${unter}</div>` : ""}</div><div class="rechts">${rechts}</div></div>`;
}

// ------------------------------------------------------------ Seitenleiste: Status
async function seitenStatus(){
  try {
    const s = await api("status");
    const t = s.task || {};
    const art = t.status === "Ready" || t.status === "Running" ? "gut" : t.status === "Disabled" ? "warn" : "schlecht";
    const name = {Ready: "aktiv", Running: "läuft", Disabled: "pausiert", Fehlt: "nicht eingerichtet"}[t.status] || t.status;
    $("#seite-status").innerHTML =
      `<div><span class="punkt ${art}"></span>Task ${esc(name)}</div>` +
      (s.lauf.laeuft ? `<div style="margin-top:4px"><span class="punkt akzent"></span>Abfrage läuft${s.lauf.aktuell ? ": " + esc(s.lauf.aktuell.reise_name) : ""}</div>` : "") +
      (t.naechster && t.status !== "Disabled" ? `<div class="mut" style="margin-top:4px">nächster Lauf ${fzeit(t.naechster)}</div>` : "");
  } catch (e){ $("#seite-status").textContent = "Server nicht erreichbar"; }
}
setInterval(seitenStatus, 15000);

// ------------------------------------------------------------ Uebersicht
async function vUebersicht(){
  M.innerHTML = '<p class="lade">Lade …</p>';
  const nr = ANSICHT, d = await api("uebersicht"); pruefe(nr);
  const aktiv = d.reisen.filter(r => r.aktiv);
  const t = d.task || {};
  const g = d.guenstigste;
  $("#marke-stand").textContent = d.statistik.letztes ? "Stand " + fzeit(d.statistik.letztes) : "noch keine Preise";
  let h = kopf("Übersicht", `${aktiv.length} aktive von ${d.reisen.length} Reisen · ${d.statistik.angebote.toLocaleString("de-DE")} gespeicherte Preise`,
    `<a class="btn" href="#/reisen/neu">+ Neue Reise</a><a class="btn prim" href="#/laeufe">Läufe &amp; Task</a>`);
  // Hinweise
  if (t.status === "Disabled") h += `<div class="hinweis warn">Der Hintergrund-Task ist pausiert – es werden keine Preise aktualisiert. <a href="#/laeufe">Aktivieren</a></div>`;
  if (t.status === "Fehlt") h += `<div class="hinweis schlecht">Der Hintergrund-Task ist nicht eingerichtet. <a href="#/laeufe">Einrichten</a></div>`;
  if (d.konfig_fehler.length) h += `<div class="hinweis schlecht">Diese aktiven Reisen werden nicht abgefragt, weil Reisefenster und Nächte nicht zusammenpassen: ${d.konfig_fehler.map(esc).join(", ")}.</div>`;
  if (d.veraltet) h += `<div class="hinweis warn">${d.veraltet} Reise(n) haben Preise, die älter als 36 Stunden sind.</div>`;
  if (!d.statistik.angebote) h += `<div class="hinweis info">Noch keine Preise in der Datenbank. Der nächste Lauf füllt sie – oder unter <a href="#/laeufe">Läufe</a> sofort starten.</div>`;
  h += `<div class="raster r4">
    <div class="karte kpi"><div class="titel">Günstigste Reise</div><div class="zahl">${g ? eur(g.bestpreis) : "–"}</div><div class="mut">${g ? esc(g.name) + " · " + esc(g.beste_route) : "noch keine Daten"}</div></div>
    <div class="karte kpi"><div class="titel">Unter Schwelle</div><div class="zahl" style="color:${d.unter ? "var(--gut)" : "inherit"}">${d.unter}</div><div class="mut">von ${aktiv.length} aktiven Reisen</div></div>
    <div class="karte kpi"><div class="titel">Hintergrund-Task</div><div class="zahl" style="font-size:20px">${esc({Ready: "aktiv", Running: "läuft gerade", Disabled: "pausiert", Fehlt: "fehlt"}[t.status] || t.status || "–")}</div><div class="mut">${t.naechster && t.status !== "Disabled" ? "nächster Lauf " + fzeit(t.naechster) : t.letzter ? "letzter Lauf " + fzeit(t.letzter) : ""}</div></div>
    <div class="karte kpi"><div class="titel">Letzte Abfrage</div><div class="zahl" style="font-size:20px">${d.laeufe[0] ? fzeit(d.laeufe[0].start) : "–"}</div><div class="mut">${d.laeufe[0] ? esc(d.laeufe[0].reise_name) + " · " + statusMarke(d.laeufe[0].status) : ""}</div></div>
  </div>`;
  const sortiert = aktiv.slice().sort((a, b) => {
    const k = r => r.bestpreis == null ? 9e9 : r.schwelle_eur ? r.bestpreis / r.schwelle_eur : 5 + r.bestpreis / 1e5;
    return k(a) - k(b);
  });
  h += `<h3>Aktive Reisen</h3><div class="tabelle-wrap"><table><thead><tr><th>Reise</th><th class="r">Bestpreis</th><th class="r">Schwelle</th><th></th><th class="r">Abstand</th><th>Route</th><th>Reisedaten</th><th>Preis-Stand</th><th>Letzter Lauf</th></tr></thead><tbody>` +
    (sortiert.map(r => `<tr class="klick" onclick="location.hash='#/reisen/${r.id}'">
      <td><b>${esc(r.name)}</b>${r.konfig_fehler ? ' <span class="marke-s schlecht">Konfig</span>' : ""}</td>
      <td class="r preis">${eur(r.bestpreis)}</td><td class="r mut">${eur(r.schwelle_eur)}</td>
      <td style="width:130px">${balken(r.bestpreis, r.schwelle_eur)}</td><td class="r">${abstand(r.bestpreis, r.schwelle_eur)}</td>
      <td>${r.beste_route ? esc(r.beste_route) : '<span class="mut">–</span>'}</td>
      <td>${r.beste_daten ? fd(r.beste_daten[0]) + "–" + fd(r.beste_daten[1]) : '<span class="mut">' + fd(r.von) + "–" + fd(r.bis) + "</span>"}</td>
      <td class="${(r.alter_h || 0) > 36 ? "preis schlecht" : "mut"}" style="font-weight:400">${alterText(r.alter_h)}</td>
      <td>${r.letzter_lauf ? statusMarke(r.letzter_lauf.status) + ' <span class="mut">' + fzeit(r.letzter_lauf.start) + "</span>" : '<span class="mut">–</span>'}</td></tr>`).join("") ||
      `<tr><td colspan="9" class="leer">Keine aktiven Reisen. <a href="#/reisen">Reisen verwalten</a></td></tr>`) + `</tbody></table></div>`;
  h += `<h3>Letzte Läufe</h3>` + laeufeTabelle(d.laeufe);
  M.innerHTML = h;
}

function laeufeTabelle(liste){
  return `<div class="tabelle-wrap"><table><thead><tr><th>Start</th><th>Reise</th><th>Status</th><th class="r">Suchen</th><th class="r">Treffer</th><th class="r">Bestpreis</th><th class="r">Dauer</th><th>Auslöser</th><th>Hinweis</th></tr></thead><tbody>` +
    (liste.map(l => {
      const dauer = l.ende ? Math.round((new Date(l.ende) - new Date(l.start)) / 1000) : null;
      return `<tr><td class="mono">${fzeit(l.start)}</td><td>${l.reise_id ? `<a href="#/reisen/${l.reise_id}">${esc(l.reise_name)}</a>` : esc(l.reise_name)}</td>
        <td>${statusMarke(l.status)}</td><td class="r">${l.abfragen || ""}</td><td class="r">${l.treffer || ""}</td>
        <td class="r preis">${l.bestpreis ? eur(l.bestpreis) : ""}</td><td class="r mut">${dauer != null ? (dauer >= 60 ? Math.round(dauer / 60) + " min" : dauer + " s") : ""}</td>
        <td class="mut">${esc(l.ausloeser)}</td><td class="mut" style="max-width:380px">${esc(l.hinweis)}</td></tr>`;
    }).join("") || '<tr><td colspan="9" class="leer">Noch keine Läufe.</td></tr>') + `</tbody></table></div>`;
}

// ------------------------------------------------------------ Reisen (Master-Detail)
const RL = {liste: [], suche: "", filter: "alle", auswahl: new Set(), zeitraumOffen: false};

async function ladeReisen(){ RL.liste = await api("reisen"); return RL.liste; }

async function vReisen(id, tab){
  if (!$("#reisen-md")){
    M.innerHTML = kopf("Reisen", "Reiseziele, Reisefenster und Schwellen verwalten", `<a class="btn prim" href="#/reisen/neu">+ Neue Reise</a>`) +
      `<div class="md" id="reisen-md"><div class="karte liste" id="liste"></div><div id="detail"></div></div>`;
  }
  const nr = ANSICHT;
  await ladeReisen(); pruefe(nr);
  zeichneListe(id);
  const D = $("#detail");
  if (id === "neu") return reiseEditor(D, null);
  if (!id){
    const aktiv = RL.liste.filter(r => r.aktiv).length;
    D.innerHTML = `<div class="karte"><h2>Reise auswählen</h2><p class="mut">Links eine Reise anklicken, um Preise, Verlauf und Läufe zu sehen oder sie zu bearbeiten. Mit den Kästchen lassen sich mehrere Reisen auf einmal aktivieren, deaktivieren oder auf ein gemeinsames Reisefenster setzen. Die Reihenfolge (Ziehen am ⠿) gilt für Listen und Export; abgefragt wird nach Dringlichkeit (siehe Läufe & Task).</p>
      <div class="zahlen"><div><b>${RL.liste.length}</b><span>Reisen</span></div><div><b>${aktiv}</b><span>aktiv</span></div>
      <div><b>${RL.liste.filter(r => r.aktiv).reduce((s, r) => s + (r.suchen || 0), 0)}</b><span>Google-Abfragen, wenn alle aktiven Reisen einmal dran waren</span></div>
      <div><b>${RL.liste.filter(r => r.konfig_fehler).length}</b><span>mit Konfig-Problem</span></div></div></div>`;
    return;
  }
  const detail = await api("reisen/" + id); pruefe(nr);
  reiseDetail(D, detail, tab || "uebersicht");
}

function listeGefiltert(){
  const s = RL.suche.toLowerCase();
  return RL.liste.filter(r => {
    if (RL.filter === "aktiv" && !r.aktiv) return false;
    if (RL.filter === "inaktiv" && r.aktiv) return false;
    if (RL.filter === "probleme" && !(r.konfig_fehler || r.fenster === "vergangen" || (r.aktiv && (r.alter_h || 0) > 36))) return false;
    if (!s) return true;
    return (r.name + " " + r.ziele.join(" ") + " " + r.ziele.map(flughafenName).join(" ")).toLowerCase().includes(s);
  });
}

function zeichneListe(aktId){
  const L = $("#liste");
  const sammel = RL.auswahl.size ? `<div class="sammel"><div><b>${RL.auswahl.size} ausgewählt</b> <a href="javascript:void 0" onclick="RL.auswahl.clear();zeichneListe('${aktId || ""}')">aufheben</a></div>
    <div class="zeile"><button class="btn klein" onclick="sammelAktion('aktivieren')">Aktivieren</button><button class="btn klein" onclick="sammelAktion('deaktivieren')">Deaktivieren</button>
    <button class="btn klein" onclick="RL.zeitraumOffen=!RL.zeitraumOffen;zeichneListe('${aktId || ""}')">Reisefenster…</button><button class="btn klein gefahr" onclick="sammelAktion('loeschen')">Löschen</button></div>
    ${RL.zeitraumOffen ? `<div class="zeile"><label class="feld"><span>von</span><input type="date" id="s-von"></label><label class="feld"><span>bis</span><input type="date" id="s-bis"></label></div>
    <div class="zeile"><label class="feld"><span>Nächte min.</span><input type="number" min="1" id="s-nmin" placeholder="unverändert"></label><label class="feld"><span>max.</span><input type="number" min="1" id="s-nmax" placeholder="unverändert"></label></div>
    <div class="zeile"><button class="btn klein prim" onclick="sammelZeitraum()">Übernehmen</button><button class="btn klein" onclick="RL.zeitraumOffen=false;zeichneListe('${aktId || ""}')">Abbrechen</button></div>` : ""}</div>` : "";
  const eintraege = listeGefiltert().map(r => {
    const art = !r.aktiv ? "" : r.konfig_fehler ? "schlecht" : r.unter ? "gut" : r.bestpreis == null ? "" : "akzent";
    return `<div class="eintrag ${r.aktiv ? "" : "aus"} ${String(r.id) === String(aktId) ? "an" : ""}" draggable="true" data-id="${r.id}">
      <span class="griff" title="Ziehen zum Sortieren">⠿</span>
      <input type="checkbox" ${RL.auswahl.has(r.id) ? "checked" : ""} onclick="event.stopPropagation();RL.auswahl[this.checked?'add':'delete'](${r.id});zeichneListe('${aktId || ""}')">
      <div class="mitte" onclick="location.hash='#/reisen/${r.id}'"><div class="titel"><span class="punkt ${art}"></span>${esc(r.name)}</div>
      <div class="sub">${esc(r.ziele.join(", "))} · ${fd(r.von)}–${fd(r.bis)} · ${r.typ === "oneway" ? "nur Hinflug" : r.naechte_min + "–" + r.naechte_max + " N."}</div></div>
      <div style="text-align:right" onclick="location.hash='#/reisen/${r.id}'"><div class="preis">${r.bestpreis != null ? eur(r.bestpreis) : ""}</div>${r.schwelle_eur != null && r.bestpreis != null ? `<div style="font-size:11.5px">${abstand(r.bestpreis, r.schwelle_eur)}</div>` : ""}</div></div>`;
  }).join("") || '<p class="leer">Keine Treffer.</p>';
  const fokus = document.activeElement && document.activeElement.id === "l-suche";
  L.innerHTML = `<div class="oben"><input id="l-suche" placeholder="Suchen: Name, Code oder Ort" value="${esc(RL.suche)}">
    <div class="chips">${[["alle", "Alle"], ["aktiv", "Aktiv"], ["inaktiv", "Inaktiv"], ["probleme", "Probleme"]].map(([k, t]) =>
      `<button class="chip ${RL.filter === k ? "an" : ""}" onclick="RL.filter='${k}';zeichneListe('${aktId || ""}')">${t}</button>`).join("")}</div></div>${sammel}<div class="eintraege">${eintraege}</div>`;
  const su = $("#l-suche");
  su.oninput = () => { RL.suche = su.value; zeichneListe(aktId); };
  if (fokus){ su.focus(); su.setSelectionRange(su.value.length, su.value.length); }
  // Sortieren per Ziehen
  let zieh = null;
  $$(".eintrag", L).forEach(e => {
    e.ondragstart = ev => { zieh = e.dataset.id; e.classList.add("ziehen"); ev.dataTransfer.effectAllowed = "move"; };
    e.ondragend = () => e.classList.remove("ziehen");
    e.ondragover = ev => { ev.preventDefault(); e.classList.add("ueber"); };
    e.ondragleave = () => e.classList.remove("ueber");
    e.ondrop = async ev => {
      ev.preventDefault(); e.classList.remove("ueber");
      const ziel = e.dataset.id;
      if (!zieh || zieh === ziel) return;
      const ids = RL.liste.map(r => String(r.id)).filter(i => i !== zieh);
      ids.splice(ids.indexOf(ziel), 0, zieh);
      await aktion(() => api("reisen/reihenfolge", {body: {ids}}), "Reihenfolge gespeichert");
      await ladeReisen(); zeichneListe(aktId);
    };
  });
}

async function sammelAktion(a){
  const ids = [...RL.auswahl];
  if (a === "loeschen" && !confirm(`${ids.length} Reise(n) mit allen gespeicherten Preisen löschen?`)) return;
  await aktion(() => api("reisen/sammel", {body: {ids, aktion: a}}), {aktivieren: "Aktiviert", deaktivieren: "Deaktiviert", loeschen: "Gelöscht"}[a]);
  if (a === "loeschen") RL.auswahl.clear();
  zeige();
}
async function sammelZeitraum(){
  const von = $("#s-von").value, bis = $("#s-bis").value;
  if (!von || !bis) return toast("Bitte von und bis angeben.", "schlecht");
  await aktion(() => api("reisen/sammel", {body: {ids: [...RL.auswahl], aktion: "zeitraum", von, bis,
    naechte_min: +$("#s-nmin").value || null, naechte_max: +$("#s-nmax").value || null}}), "Reisefenster übernommen");
  RL.zeitraumOffen = false; zeige();
}

function reiseDetail(D, d, tab){
  const r = d.reise, b = d.routen[0];
  const reiter = [["uebersicht", "Überblick"], ["bearbeiten", "Bearbeiten"], ["kalender", "Preiskalender"], ["laeufe", "Läufe"]];
  const fenster = r.bis < heute() ? '<span class="marke-s warn">Fenster vorbei</span>' : r.von <= heute() ? '<span class="marke-s akzent">Fenster läuft</span>' : "";
  let h = `<div class="kopf" style="margin-bottom:10px"><div><h1>${esc(r.name)}</h1><div class="unter">
      ${r.aktiv ? '<span class="marke-s gut">aktiv</span>' : '<span class="marke-s">inaktiv</span>'} ${fenster}
      ${r.typ === "hopping" ? '<span class="marke-s akzent">Hopping</span>' : r.typ === "gabel" ? '<span class="marke-s akzent">Gabelflug</span>' : r.typ === "oneway" ? '<span class="marke-s akzent">Nur Hinflug</span>' : ""} ·
      ${r.typ === "gabel" ? `Hin nach <b>${esc(r.ziele[0] || "")}</b>, zurück ab <b>${esc(r.ziele[1] || "")}</b>` : r.ziele.map(z => `<b${ortTitel(z)}>${esc(z)}</b>${flughafenName(z) ? ' <span class="mut">' + esc(flughafenName(z)) + "</span>" : ""}`).join(", ")}</div></div>
    <div class="rechts"><button class="btn" onclick="reiseAktiv(${r.id}, ${!r.aktiv})">${r.aktiv ? "Deaktivieren" : "Aktivieren"}</button>
      <button class="btn" onclick="reiseAbfragen('${esc(r.name).replace(/'/g, "\\'")}', ${r.aktiv})">Jetzt abfragen</button>
      <button class="btn" onclick="reiseDuplizieren(${r.id})">Duplizieren</button>
      <button class="btn gefahr" onclick="reiseLoeschen(${r.id}, '${esc(r.name).replace(/'/g, "\\'")}')">Löschen</button></div></div>
    <div class="reiter">${reiter.map(([k, t]) => `<a href="#/reisen/${r.id}/${k}" class="${tab === k ? "an" : ""}">${t}</a>`).join("")}</div><div id="tab"></div>`;
  D.innerHTML = h;
  const T = $("#tab");
  if (tab === "bearbeiten") return reiseEditor(T, r);
  if (tab === "kalender") return reiseKalender(T, r);
  if (tab === "laeufe") { T.innerHTML = laeufeTabelle(d.laeufe); return; }
  // Ueberblick
  const pr = d.proben;
  T.innerHTML = `${!pr.suchen && r.aktiv ? `<div class="hinweis schlecht">Mit diesem Reisefenster und diesen Nächten wird nichts abgefragt. <a href="#/reisen/${r.id}/bearbeiten">Anpassen</a></div>` : ""}
    ${r.notiz ? `<div class="hinweis info">${esc(r.notiz)}</div>` : ""}
    <div class="raster r4">
      <div class="karte kpi"><div class="titel">Bestpreis</div><div class="zahl">${b ? eur(b.preis) : "–"}</div><div class="mut">${b ? `${esc(b.orig)} → ${esc(b.dest)} · ${fd(b.dep)}–${fd(b.ret)}` : "noch keine Preise"}</div></div>
      <div class="karte kpi"><div class="titel">Schwelle</div><div class="zahl">${eur(r.schwelle_eur)}</div><div>${b ? abstand(b.preis, r.schwelle_eur) : ""}</div></div>
      <div class="karte kpi"><div class="titel">Reisefenster</div><div class="zahl" style="font-size:18px">${fdl(r.von)} – ${fdl(r.bis)}</div><div class="mut">${r.typ === "oneway" ? `${tageZw(r.von, r.bis) + 1} mögliche Abflugtage · nur Hinflug` : `${tageZw(r.von, r.bis)} Nächte Fenster · ${r.naechte_min}–${r.naechte_max} Nächte Reise`}</div></div>
      <div class="karte kpi"><div class="titel">Varianten</div><div class="zahl" style="font-size:18px">${pr.kombinationen || 0}</div><div class="mut">${pr.suchen || 0} Abfragen · ca. ${Math.round((pr.dauer_s || 0) / 60)} Min. je Lauf</div></div>
    </div>
    <div class="karte" style="margin-top:14px"><h2>Preisverlauf <span class="mut" style="font-weight:400">(Tagesbestpreis je Route)</span></h2><div id="r-chart"><p class="lade">Lade …</p></div></div>
    <h3>Bestes Angebot je Route</h3>${routenTabelle(d.routen, r.schwelle_eur)}`;
  const nr = ANSICHT;
  api(`verlauf?reise=${r.id}&tage=90`).then(v => { if (nr === ANSICHT && $("#r-chart")) linienDiagramm($("#r-chart"), serienJeRoute(v), {schwelle: r.schwelle_eur}); });
}

function serienJeRoute(v){
  const g = {};
  v.forEach(p => (g[p.orig + " → " + p.dest] = g[p.orig + " → " + p.dest] || []).push({x: p.datum, y: p.preis, info: fd(p.dep) + "–" + fd(p.ret) + (p.airline ? " · " + p.airline : "")}));
  return Object.entries(g).map(([name, punkte]) => ({name, punkte})).sort((a, b) => Math.min(...a.punkte.map(p => p.y)) - Math.min(...b.punkte.map(p => p.y)));
}

function routenTabelle(routen, schwelle, mitReise){
  return `<div class="tabelle-wrap"><table><thead><tr>${mitReise ? "<th>Reise</th>" : ""}<th>Route</th><th>Hin – Rück</th><th class="r">Nächte</th><th class="r">Preis</th><th class="r">Δ Schwelle</th><th>Hinflug</th><th>Rückflug</th><th>Airline</th><th>Stand</th><th></th></tr></thead><tbody>` +
    (routen.map(a => `<tr>${mitReise ? `<td>${esc(a.reise)}</td>` : ""}<td>${route(a.orig, a.dest)}</td><td>${a.dep === a.ret ? fd(a.dep) + " (nur Hin)" : fd(a.dep) + " – " + fd(a.ret)}</td><td class="r">${a.dep === a.ret ? "–" : a.reisetage}</td>
      <td class="r preis ${a.unter ? "gut" : ""}">${eur(a.preis)}</td><td class="r">${abstand(a.preis, a.schwelle != null ? a.schwelle : schwelle)}</td>
      <td>${a.etappen ? a.etappen.map(e => `${esc(e.von)}→${esc(e.nach)} ${fd(e.datum)} ${eur(e.preis)}`).join("<br>") : fdauer(a.dauer_hin_min) + " · " + stopps(a.umstiege_hin)}</td>
      <td>${a.etappen || a.dauer_rueck_min == null ? "" : fdauer(a.dauer_rueck_min) + " · " + stopps(a.umstiege_rueck)}</td>
      <td class="mut">${esc(a.airline)}</td><td class="${alterH(a.abgefragt) > 36 ? "preis schlecht" : "mut"}" style="font-weight:400">${alterText(alterH(a.abgefragt))}</td>
      <td>${a.url ? `<a href="${esc(a.url)}" target="_blank" rel="noopener">Google ↗</a>` : ""}</td></tr>`).join("") ||
      `<tr><td colspan="${mitReise ? 11 : 10}" class="leer">Noch keine Preise.</td></tr>`) + `</tbody></table></div>`;
}

async function reiseAktiv(id, aktiv){
  await aktion(() => api("reisen/sammel", {body: {ids: [id], aktion: aktiv ? "aktivieren" : "deaktivieren"}}), aktiv ? "Aktiviert" : "Deaktiviert");
  zeige();
}
async function reiseAbfragen(name, aktiv){
  if (!aktiv && !confirm("Die Reise ist inaktiv. Trotzdem jetzt abfragen?")) return;
  await aktion(() => api("lauf", {body: {art: "reise", reise: name}}), "Abfrage gestartet");
  location.hash = "#/laeufe";
}
async function reiseDuplizieren(id){
  const neu = await aktion(() => api(`reisen/${id}/duplizieren`, {body: {}}), "Kopie angelegt (inaktiv)");
  location.hash = `#/reisen/${neu.id}/bearbeiten`;
}
async function reiseLoeschen(id, name){
  if (!confirm(`Reise „${name}“ mit allen gespeicherten Preisen und Läufen löschen?`)) return;
  await aktion(() => api("reisen/" + id, {method: "DELETE"}), "Gelöscht");
  location.hash = "#/reisen";
}

// ------------------------------------------------------------ Reise-Editor
function tagEingabe(el, werte, opt = {}){
  // werte: [{code, h}] ; opt.hopping zeigt je Station ein Feld fuer den Mindestaufenthalt
  const id = "dl-" + Math.random().toString(36).slice(2);
  function zeichne(){
    el.innerHTML = `<div class="tags">${werte.map((w, i) => `<span class="tag"${ortTitel(w.code)}>${esc(w.code)}${flughafenName(w.code) ? ` <small>${esc(flughafenName(w.code))}</small>` : ""}
        ${opt.hopping ? `<input type="number" min="1" placeholder="${opt.standardH || 48}" title="Mindestaufenthalt in Stunden" value="${w.h == null ? "" : w.h}" data-i="${i}"> h` : ""}
        <button type="button" data-x="${i}" title="Entfernen">×</button></span>`).join("")}
      <input list="${id}" placeholder="${werte.length ? "" : "Code eingeben, z. B. BKK"}" aria-label="Flughafen hinzufügen"></div>
      <datalist id="${id}">${Object.entries(FLUGHAEFEN).map(([c, n]) => `<option value="${c}">${esc(n)}</option>`).join("")}</datalist>`;
    const inp = $(".tags > input", el);
    const add = () => {
      const teile = inp.value.toUpperCase().split(/[,;\s]+/).filter(Boolean);
      for (const t of teile){
        if (!/^[A-Z]{3}(\/[A-Z]{3})*$/.test(t)){ toast(`„${t}“ ist kein Flughafen-Code (3 Buchstaben, mehrere mit /).`, "schlecht"); continue; }
        if (!werte.some(w => w.code === t)) werte.push({code: t, h: null});
      }
      inp.value = ""; zeichne(); $(".tags > input", el).focus(); opt.onChange && opt.onChange();
    };
    inp.onkeydown = ev => {
      if (["Enter", ",", ";", " "].includes(ev.key)){ ev.preventDefault(); add(); }
      else if (ev.key === "Backspace" && !inp.value && werte.length){ werte.pop(); zeichne(); $(".tags > input", el).focus(); opt.onChange && opt.onChange(); }
    };
    inp.onchange = () => { if (/^[A-Za-z]{3}$/.test(inp.value.trim())) add(); };
    inp.onblur = () => { if (inp.value.trim()) add(); };
    $$("button[data-x]", el).forEach(bt => bt.onclick = () => { werte.splice(+bt.dataset.x, 1); zeichne(); opt.onChange && opt.onChange(); });
    $$("input[data-i]", el).forEach(f => f.oninput = () => { werte[+f.dataset.i].h = f.value === "" ? null : +f.value; opt.onChange && opt.onChange(); });
    el.onclick = ev => { if (ev.target.classList.contains("tags")) inp.focus(); };
  }
  zeichne();
  return {werte: () => werte, neu: (w, o) => { werte = w; Object.assign(opt, o || {}); zeichne(); }};
}

async function reiseEditor(el, r){
  const nr = ANSICHT, e = await api("einstellungen"); pruefe(nr);
  const neu = !r;
  const start = plusTage(heute(), 60);
  const E = r ? JSON.parse(JSON.stringify(r)) : {name: "", aktiv: true, typ: "return", ziele: [], von: start, bis: plusTage(start, 21),
    naechte_min: 10, naechte_max: 14, schwelle_eur: null, max_flugdauer_h: null, personen: 1, notiz: ""};
  const istGabel = E.typ === "gabel";
  const zieleW = istGabel ? [] : E.ziele.map((c, i) => ({code: c, h: E.min_aufenthalt_h ? E.min_aufenthalt_h[i] : null}));
  const codes = s => (s || "").split("/").filter(Boolean).map(c => ({code: c, h: null}));
  const hinW = istGabel ? codes(E.ziele[0]) : [], rueckW = istGabel ? codes(E.ziele[1]) : [];
  el.innerHTML = `${neu ? kopf("Neue Reise", "Wird nach dem Speichern beim nächsten Lauf abgefragt (falls aktiv – neue Reisen sind sofort fällig).") : ""}
    <div id="ed-fehler"></div>
    <div class="formular">
      <div class="karte">
        <div class="zeile"><label class="feld" style="flex:2"><span>Name</span><input id="f-name" value="${esc(E.name)}" placeholder="z. B. Thailand Ostern"></label>
          <label class="feld" style="flex:0 0 auto;flex-direction:row;align-items:center;gap:8px;margin-top:18px"><input type="checkbox" id="f-aktiv" ${E.aktiv ? "checked" : ""}> aktiv</label></div>
        <div class="feld"><span>Art der Reise</span><div class="seg" id="f-typ"><button type="button" data-v="return">Hin und zurück</button><button type="button" data-v="oneway">Nur Hinflug</button><button type="button" data-v="gabel">Gabelflug</button><button type="button" data-v="hopping">Hopping (Rundreise)</button></div>
          <span class="hilfe" id="typ-hilfe"></span></div>
        <div class="feld" id="f-ziele-feld"><span id="ziele-label">Ziele</span><div id="f-ziele"></div><span class="hilfe" id="ziele-hilfe"></span></div>
        <div id="f-gabel" style="display:none"><div class="zeile" style="align-items:flex-start"><div class="feld"><span>Hinflug nach</span><div id="f-hin"></div></div>
          <div class="feld"><span>Rückflug ab</span><div id="f-rueck"></div></div></div>
          <span class="hilfe" style="display:block;margin:-6px 0 12px">Mehrere Flughäfen je Feld möglich – jeder wird abgefragt, z. B. Rückflug ab HAN, DAD oder SGN. Der Weg dazwischen wird nicht geplant.</span></div>
        <div class="zeile"><label class="feld"><span id="von-label">Reisefenster von</span><input type="date" id="f-von" value="${E.von}"></label>
          <label class="feld"><span>bis</span><input type="date" id="f-bis" value="${E.bis}"></label></div>
        <div class="chips" style="margin:-4px 0 12px">
          <button type="button" class="chip" data-schieb="-7">← 1 Woche</button><button type="button" class="chip" data-schieb="7">1 Woche →</button>
          <button type="button" class="chip" data-schieb="-30">← 1 Monat</button><button type="button" class="chip" data-schieb="30">1 Monat →</button></div>
        <div id="f-naechte"><div class="zeile"><label class="feld"><span>Nächte min.</span><input type="number" min="1" id="f-nmin" value="${E.naechte_min || 10}"></label>
          <label class="feld"><span>Nächte max.</span><input type="number" min="1" id="f-nmax" value="${E.naechte_max || 14}"></label></div>
        <div class="chips" style="margin:-4px 0 12px">${[[7, 7], [10, 14], [14, 14], [14, 21], [21, 21]].map(([a, b]) => `<button type="button" class="chip" data-n="${a},${b}">${a === b ? a : a + "–" + b} Nächte</button>`).join("")}</div></div>
        <div class="zeile"><label class="feld"><span>Schwelle (€ pro Person)</span><input type="number" min="0" step="10" id="f-schwelle" value="${E.schwelle_eur ?? ""}" placeholder="optional"></label>
          <label class="feld"><span>Max. Flugdauer je Richtung (h)</span><input type="number" min="1" step="0.5" id="f-maxdauer" value="${E.max_flugdauer_h ?? ""}" placeholder="ohne Begrenzung"></label>
          <label class="feld"><span>Personen</span><input type="number" min="1" id="f-personen" value="${E.personen || 1}"></label></div>
        <div class="hilfe mut" style="margin:-6px 0 12px;font-size:12px">Hinweis: Die Personenzahl wird derzeit nicht an Google übergeben – alle Preise gelten pro Person.</div>
        <label class="feld"><span>Notiz</span><textarea id="f-notiz" placeholder="optional, z. B. Urlaubsanspruch, Mitreisende">${esc(E.notiz)}</textarea></label>
      </div>
      <div class="karte" style="position:sticky;top:12px"><h2>Abfrage-Vorschau</h2><div id="vorschau"><p class="lade">…</p></div></div>
    </div>
    <div class="leiste-unten"><button class="btn prim" id="ed-speichern">${neu ? "Anlegen" : "Speichern"}</button>
      <button class="btn" id="ed-abbrechen">Abbrechen</button><span class="dirty"></span></div>`;

  const tags = tagEingabe($("#f-ziele", el), zieleW, {hopping: E.typ === "hopping", standardH: e.hopping_min_aufenthalt_h, onChange: geaendert});
  const hinT = tagEingabe($("#f-hin", el), hinW, {onChange: geaendert});
  const rueckT = tagEingabe($("#f-rueck", el), rueckW, {onChange: geaendert});
  function setzeTyp(t){
    E.typ = t;
    $$("#f-typ button", el).forEach(b => b.classList.toggle("an", b.dataset.v === t));
    $("#f-ziele-feld", el).style.display = t === "gabel" ? "none" : "";
    $("#f-gabel", el).style.display = t === "gabel" ? "" : "none";
    $("#f-naechte", el).style.display = t === "oneway" ? "none" : "";
    $("#von-label", el).textContent = t === "oneway" ? "Abflug frühestens" : "Reisefenster von";
    $("#typ-hilfe", el).textContent = t === "hopping"
      ? "Rundreise: Abflughafen → Station 1 → Station 2 → … → zurück. Je Station ein Mindestaufenthalt in Stunden."
      : t === "oneway"
      ? "Nur Hinflug (One-Way). Jeder Tag im Fenster ist ein möglicher Abflugtag; der günstigste Preis je Route wird gemerkt."
      : t === "gabel"
      ? "Hinflug zu einem Ort, Rückflug von einem anderen Ort zurück zum Abflughafen (Open Jaw). Geprüft werden Einzelflüge und Multi-City-Ticket."
      : "Hin- und Rückflug zum selben Ziel. Jedes Ziel wird separat abgefragt, der günstigste Preis je Route gemerkt.";
    $("#ziele-label", el).textContent = t === "hopping" ? "Stationen in Reihenfolge (Mindestaufenthalt in Stunden)" : "Ziele (Flughafen-Codes)";
    $("#ziele-hilfe", el).textContent = "Eingabe mit Enter oder Komma. Mehrere Flughäfen einer Stadt mit „/“, z. B. „SYD/AKL“.";
    tags.neu(tags.werte(), {hopping: t === "hopping"});
  }
  setzeTyp(E.typ);
  $$("#f-typ button", el).forEach(b => b.onclick = () => { setzeTyp(b.dataset.v); geaendert(); });
  $$("[data-schieb]", el).forEach(b => b.onclick = () => {
    const n = +b.dataset.schieb;
    $("#f-von", el).value = plusTage($("#f-von", el).value || heute(), n);
    $("#f-bis", el).value = plusTage($("#f-bis", el).value || heute(), n);
    geaendert();
  });
  $$("[data-n]", el).forEach(b => b.onclick = () => { const [a, z] = b.dataset.n.split(","); $("#f-nmin", el).value = a; $("#f-nmax", el).value = z; geaendert(); });

  function lese(){
    const w = tags.werte();
    const num = id => { const v = $(id, el).value; return v === "" ? null : +v; };
    return {...E, name: $("#f-name", el).value.trim(), aktiv: $("#f-aktiv", el).checked, typ: E.typ,
      ziele: E.typ === "gabel" ? [hinT.werte(), rueckT.werte()].map(l => l.map(x => x.code).join("/")).filter(Boolean) : w.map(x => x.code),
      min_aufenthalt_h: E.typ === "hopping" ? w.map(x => x.h) : null,
      von: $("#f-von", el).value, bis: $("#f-bis", el).value, naechte_min: num("#f-nmin"), naechte_max: num("#f-nmax"),
      schwelle_eur: num("#f-schwelle"), max_flugdauer_h: num("#f-maxdauer"), personen: num("#f-personen") || 1,
      notiz: $("#f-notiz", el).value};
  }
  let timer = null;
  function geaendert(){ setzeDirty(true); clearTimeout(timer); timer = setTimeout(vorschau, 250); }
  el.addEventListener("input", ev => { if (!ev.target.closest("#f-ziele") || ev.target.dataset.i !== undefined) geaendert(); });

  async function vorschau(){
    const k = lese(), V = $("#vorschau", el);
    if (!V) return;
    const warn = [];
    if (!k.ziele.length) warn.push("Noch kein Ziel eingetragen.");
    else if (k.typ === "gabel" && k.ziele.length < 2) warn.push("Hinflugziel und Rückflugort angeben.");
    if (!k.von || !k.bis) warn.push("Reisefenster unvollständig.");
    else if (k.bis < k.von) warn.push("Das Reisefenster endet vor seinem Beginn.");
    else if (k.bis < heute()) warn.push("Das Reisefenster liegt in der Vergangenheit.");
    if (k.naechte_min && k.naechte_max && k.naechte_max < k.naechte_min) warn.push("Nächte max. ist kleiner als min.");
    if (k.von && k.bis && !["hopping", "oneway"].includes(k.typ) && k.naechte_min > tageZw(k.von, k.bis))
      warn.push(`Mindestens ${k.naechte_min} Nächte passen nicht ins Fenster (${tageZw(k.von, k.bis)} Nächte) – es würde nichts abgefragt.`);
    if (warn.length){ V.innerHTML = warn.map(w => `<div class="hinweis warn">${esc(w)}</div>`).join(""); return; }
    let p;
    try { p = await api("proben", {body: {reise: k}}); } catch (e){ V.innerHTML = `<div class="hinweis schlecht">${esc(e.message)}</div>`; return; }
    if (p.fehler){ V.innerHTML = `<div class="hinweis schlecht">${esc(p.fehler)}</div>`; return; }
    const dauerMin = Math.round(p.dauer_s / 60);
    V.innerHTML = `${!p.suchen ? '<div class="hinweis schlecht">Mit diesen Angaben wird nichts abgefragt.</div>' : ""}
      <div class="zahlen"><div><b>${p.paare.length}</b><span>${k.typ === "hopping" ? "Startdaten" : k.typ === "oneway" ? "Abflugtage" : "Reisedaten (Abflug × Nächte)"}</span></div>
        <div><b>${p.kombinationen}</b><span>${k.typ === "hopping" ? "Kombinationen" : "Varianten inkl. Routen"}</span></div><div><b>${p.suchen}</b><span>${k.typ === "hopping" ? "Google-Suchen" : ["gabel", "oneway"].includes(k.typ) ? `Abfragen (${p.raster} Preisgrafik + ${p.pruefungen}× Detail)` : `Abfragen (${p.raster} Raster + ${p.pruefungen}× Detail)`}</span></div>
        <div><b>${dauerMin >= 60 ? (dauerMin / 60).toFixed(1).replace(".", ",") + " h" : dauerMin + " min"}</b><span>${p.laeufe_noetig > 1 ? p.laeufe_noetig + " Läufe (Zeitlimit)" : "ca. Dauer"}</span></div></div>
      ${zeitleiste(k, p)}
      <p class="mut" style="font-size:12.5px;margin:8px 0 0">${esc(p.hinweis)} Abflug: ${p.abflug.map(esc).join(", ")}${k.typ === "hopping" ? ` · Startdaten im Abstand von ${p.schritt_tage} Tagen` : ""} (<a href="#/einstellungen">ändern</a>).</p>`;
  }
  vorschau();

  $("#ed-abbrechen", el).onclick = () => { setzeDirty(false); location.hash = r ? `#/reisen/${r.id}` : "#/reisen"; };
  $("#ed-speichern", el).onclick = async () => {
    const k = lese();
    try {
      const gesp = await api(r ? "reisen/" + r.id : "reisen", {method: r ? "PUT" : "POST", body: k});
      setzeDirty(false); toast(r ? "Gespeichert" : "Reise angelegt", "gut");
      location.hash = `#/reisen/${gesp.id}`;
      if (r) zeige();
    } catch (err){
      $("#ed-fehler", el).innerHTML = `<div class="hinweis schlecht" style="white-space:pre-line">${esc(err.message)}</div>`;
      window.scrollTo(0, 0);
    }
  };
}

function zeitleiste(k, p){
  // Reisefenster als Achse; je Datumspaar ein Balken (Hin bis Rueck)
  const gesamt = Math.max(1, tageZw(k.von, k.bis)), B = 600, zeilenH = 12, L = 6;
  const paare = p.paare.slice(0, 40), hoehe = 26 + paare.length * zeilenH;
  const x = iso => L + (B - 2 * L) * tageZw(k.von, iso) / gesamt;
  let s = `<div class="zeitleiste"><svg viewBox="0 0 ${B} ${hoehe}">`;
  for (let t = 0; t <= gesamt; t++){
    const xx = L + (B - 2 * L) * t / gesamt, d = plusTage(k.von, t), wo = new Date(d + "T12:00:00").getDay();
    if (wo === 0 || wo === 6) s += `<rect x="${xx}" y="0" width="${(B - 2 * L) / gesamt}" height="${hoehe}" fill="var(--linie)" opacity=".35"/>`;
    if (t === 0 || t === gesamt || (gesamt <= 31 ? t % 7 === 0 : t % 14 === 0))
      s += `<text x="${xx}" y="13" font-size="10" fill="var(--mut)" text-anchor="${t === 0 ? "start" : t === gesamt ? "end" : "middle"}">${fd(d)}</text>`;
  }
  paare.forEach((pp, i) => {
    const y = 22 + i * zeilenH, x1 = x(pp[0]), x2 = pp[1] ? x(pp[1]) : x1 + 8;
    s += `<rect x="${x1}" y="${y}" width="${Math.max(4, x2 - x1)}" height="${zeilenH - 4}" rx="3" fill="var(--akzent)" opacity=".75"><title>${fdl(pp[0])}${pp[1] ? " – " + fdl(pp[1]) + " (" + tageZw(pp[0], pp[1]) + " Nächte)" : ""}</title></rect>`;
  });
  s += `</svg></div>`;
  return s + (p.paare.length > 40 ? `<p class="mut" style="font-size:12px">… und ${p.paare.length - 40} weitere</p>` : "");
}

const KF = {ab: "", ziel: "", tage: [0, 1, 2, 3, 4, 5, 6]};
const WT = ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"];
async function reiseKalender(T, r){
  T.innerHTML = '<p class="lade">Lade …</p>';
  const nr = ANSICHT, m = await api(`reisen/${r.id}/matrix`); pruefe(nr);
  if (r.typ === "hopping"){ T.innerHTML = '<p class="leer">Den Preiskalender gibt es nur für Hin-/Rückflug- und Gabelflug-Reisen.</p>'; return; }
  if (!m.length){ T.innerHTML = '<p class="leer">Noch keine Preise für die aktuelle Konfiguration dieser Reise.</p>'; return; }
  const abs = [...new Set(m.map(x => x.orig))].sort(), ziele = [...new Set(m.map(x => x.dest))].sort();
  if (!abs.includes(KF.ab)) KF.ab = "";
  if (!ziele.includes(KF.ziel)) KF.ziel = "";
  const auswahl = (id, wert, liste, alle) => `<select id="${id}"><option value="">${alle}</option>${liste.map(x => `<option ${wert === x ? "selected" : ""} value="${esc(x)}">${esc(x)}</option>`).join("")}</select>`;
  T.innerHTML = `<div class="zeile" style="margin-bottom:10px;align-items:flex-end">
      <label class="feld" style="flex:0 0 160px"><span>Abflughafen</span>${auswahl("k-ab", KF.ab, abs, "alle Abflughäfen")}</label>
      <label class="feld" style="flex:0 0 160px"><span>Zielflughafen</span>${auswahl("k-ziel", KF.ziel, ziele, "alle Ziele")}</label>
      <div class="feld"><span>Abflug an</span><div class="zeile" style="gap:4px">${[1, 2, 3, 4, 5, 6, 0].map(t => `<label class="chip-cb"><input type="checkbox" data-wt="${t}" ${KF.tage.includes(t) ? "checked" : ""}> ${WT[t]}</label>`).join("")}</div></div>
    </div><div id="k-inhalt"></div>`;
  const neu = () => { KF.ab = $("#k-ab").value; KF.ziel = $("#k-ziel").value; KF.tage = [...T.querySelectorAll("[data-wt]")].filter(c => c.checked).map(c => +c.dataset.wt); kalenderZeichnen(r, m); };
  $("#k-ab").onchange = neu; $("#k-ziel").onchange = neu; T.querySelectorAll("[data-wt]").forEach(c => c.onchange = neu);
  kalenderZeichnen(r, m);
}
function kalenderZeichnen(r, m){
  const wt = iso => new Date(iso + "T12:00:00").getDay();
  const z = m.filter(x => (!KF.ab || x.orig === KF.ab) && (!KF.ziel || x.dest === KF.ziel) && KF.tage.includes(wt(x.dep)));
  const eineRoute = !!(KF.ab && KF.ziel);
  const zelle = {};  // dep|naechte -> guenstigste Variante
  z.forEach(x => { const k = x.dep + "|" + x.naechte; if (!zelle[k] || x.preis < zelle[k].preis) zelle[k] = x; });
  const werte = Object.values(zelle);
  if (!werte.length){ $("#k-inhalt").innerHTML = '<p class="leer">Keine Varianten für diese Auswahl.</p>'; return; }
  const min = Math.min(...werte.map(x => x.preis)), max = Math.max(...werte.map(x => x.preis));
  const farbe = p => { const t = max === min ? 0 : (p - min) / (max - min); return `hsl(${130 - t * 125}, 62%, ${78 - t * 8}%)`; };
  const deps = [...new Set(werte.map(x => x.dep))].sort(), naechte = [...new Set(werte.map(x => x.naechte))].sort((a, b) => a - b);
  const link = x => x.url;
  const top = [...werte].sort((a, b) => a.preis - b.preis).slice(0, 10);
  $("#k-inhalt").innerHTML = `<p class="mut">Jeder Abflugtag × jede Reisedauer, ${eineRoute ? "für diese Route" : "jeweils die günstigste passende Route"}. Grün = günstig, rot = teuer (${eur(min)} – ${eur(max)}). ✓ = im Detail geprüft (Flugdauer, Umstiege); ohne ✓ = Preis aus dem Google-Datumsraster. Klick öffnet die Suche.</p>
    <div class="tabelle-wrap"><table class="heat"><thead><tr><th>Abflug</th>${naechte.map(n => `<th>${n ? n + " N." : "Preis (nur Hin)"}</th>`).join("")}</tr></thead><tbody>` +
    deps.map(d => `<tr><th style="text-align:left;white-space:nowrap">${WT[wt(d)]} ${fdl(d)}</th>${naechte.map(n => {
      const c = zelle[d + "|" + n];
      return c ? `<td class="w" style="background:${farbe(c.preis)};cursor:pointer;white-space:nowrap" title="${esc(c.orig + " → " + c.dest)} · ${fd(c.dep)}–${fd(c.ret)}${c.airline ? " · " + esc(c.airline) : ""} · Stand ${fzeit(c.abgefragt)}" onclick="window.open('${esc(link(c))}','_blank','noopener')">${eur(c.preis)}${c.geprueft ? " ✓" : ""}${eineRoute ? "" : `<br><span style="font-size:10.5px;opacity:.75">${esc(c.orig)}→${esc(c.dest)}</span>`}</td>` : "<td></td>";
    }).join("")}</tr>`).join("") + `</tbody></table></div>
    <h3>Günstigste Varianten</h3><div class="tabelle-wrap"><table><thead><tr><th>Route</th><th>Hin – Rück</th><th class="r">Nächte</th><th class="r">Preis</th><th class="r">Δ Schwelle</th><th>Hinflug</th><th>Rückflug</th><th>Airline</th><th>Stand</th><th></th></tr></thead><tbody>` +
    top.map(a => `<tr><td>${route(a.orig, a.dest)}</td><td>${WT[wt(a.dep)]} ${fd(a.dep)}${a.naechte ? ` – ${WT[wt(a.ret)]} ${fd(a.ret)}` : " (nur Hin)"}</td><td class="r">${a.naechte || "–"}</td><td class="r preis ${a.unter ? "gut" : ""}">${eur(a.preis)}${a.geprueft ? " ✓" : ""}</td><td class="r">${abstand(a.preis, r.schwelle_eur)}</td>
      <td>${a.geprueft ? fdauer(a.dauer_hin_min) + " · " + stopps(a.umstiege_hin) : '<span class="mut">ungeprüft</span>'}</td><td>${a.geprueft && a.dauer_rueck_min != null ? fdauer(a.dauer_rueck_min) + " · " + stopps(a.umstiege_rueck) : ""}</td>
      <td class="mut">${esc(a.airline)}</td><td class="mut">${alterText(alterH(a.abgefragt))}</td><td><a href="${esc(link(a))}" target="_blank" rel="noopener">Google ↗</a></td></tr>`).join("") + `</tbody></table></div>`;
}

// ------------------------------------------------------------ Preise
const PF = {reise: "", abflug: "", nurDirekt: false, nurUnter: false, max: "", sort: "preis", ab: true};
let PREISE = [];

async function vPreise(){
  M.innerHTML = '<p class="lade">Lade …</p>';
  const nr = ANSICHT, [preise, reisen] = await Promise.all([api("preise"), api("reisen")]); pruefe(nr);
  const sw = Object.fromEntries(reisen.map(r => [r.name, r.schwelle_eur]));
  PREISE = preise.map(a => ({...a, schwelle: sw[a.reise], delta: sw[a.reise] != null ? a.preis - sw[a.reise] : null}));
  M.innerHTML = kopf("Preise", "Aktueller Bestpreis je Route aller aktiven Reisen") + `<div class="karte" style="margin-bottom:14px"><div class="zeile">
    <label class="feld"><span>Reise</span><select id="p-reise"><option value="">alle</option>${[...new Set(PREISE.map(a => a.reise))].sort().map(n => `<option ${PF.reise === n ? "selected" : ""}>${esc(n)}</option>`).join("")}</select></label>
    <label class="feld"><span>Abflug</span><select id="p-abflug"><option value="">alle</option>${[...new Set(PREISE.map(a => a.orig))].sort().map(n => `<option ${PF.abflug === n ? "selected" : ""}>${esc(n)}</option>`).join("")}</select></label>
    <label class="feld"><span>Max. Preis (€)</span><input type="number" id="p-max" value="${esc(PF.max)}" placeholder="beliebig"></label>
    <label class="feld" style="flex:0 0 auto;flex-direction:row;gap:6px;align-items:center;margin-top:18px"><input type="checkbox" id="p-direkt" ${PF.nurDirekt ? "checked" : ""}> nur Direktflüge</label>
    <label class="feld" style="flex:0 0 auto;flex-direction:row;gap:6px;align-items:center;margin-top:18px"><input type="checkbox" id="p-unter" ${PF.nurUnter ? "checked" : ""}> nur unter Schwelle</label>
    </div></div><div id="p-tab"></div>`;
  const neu = () => { PF.reise = $("#p-reise").value; PF.abflug = $("#p-abflug").value; PF.max = $("#p-max").value;
    PF.nurDirekt = $("#p-direkt").checked; PF.nurUnter = $("#p-unter").checked; preisTabelle(); };
  ["#p-reise", "#p-abflug", "#p-direkt", "#p-unter"].forEach(s => $(s).onchange = neu);
  $("#p-max").oninput = neu;
  preisTabelle();
}
function preisTabelle(){
  let z = PREISE.filter(a => (!PF.reise || a.reise === PF.reise) && (!PF.abflug || a.orig === PF.abflug)
    && (!PF.max || a.preis <= +PF.max) && (!PF.nurDirekt || (a.umstiege_hin === 0 && a.umstiege_rueck === 0))
    && (!PF.nurUnter || (a.delta != null && a.delta < 0)));
  const k = PF.sort;
  z.sort((a, b) => { const va = a[k] ?? 9e9, vb = b[k] ?? 9e9; return (va < vb ? -1 : va > vb ? 1 : 0) * (PF.ab ? 1 : -1); });
  const sp = (key, t, r) => `<th class="sort ${r ? "r" : ""}" onclick="PF.ab = PF.sort === '${key}' ? !PF.ab : true; PF.sort='${key}'; preisTabelle()">${t}${PF.sort === key ? (PF.ab ? " ▲" : " ▼") : ""}</th>`;
  $("#p-tab").innerHTML = `<p class="mut">${z.length} Verbindungen</p><div class="tabelle-wrap"><table><thead><tr>${sp("reise", "Reise")}${sp("orig", "Route")}${sp("dep", "Hin – Rück")}${sp("reisetage", "Nächte", 1)}${sp("preis", "Preis", 1)}${sp("delta", "Δ Schwelle", 1)}
    ${sp("dauer_hin_min", "Hinflug")}${sp("dauer_rueck_min", "Rückflug")}${sp("airline", "Airline")}${sp("abgefragt", "Stand")}<th></th></tr></thead><tbody>` +
    (z.map(a => `<tr><td><a href="#/reisen/${a.reise_id}">${esc(a.reise)}</a></td><td>${route(a.orig, a.dest)}</td><td>${a.dep === a.ret ? fd(a.dep) + " (nur Hin)" : fd(a.dep) + " – " + fd(a.ret)}</td><td class="r">${a.dep === a.ret ? "–" : a.reisetage}</td>
      <td class="r preis ${a.delta != null && a.delta < 0 ? "gut" : ""}">${eur(a.preis)}</td><td class="r">${abstand(a.preis, a.schwelle)}</td>
      <td>${fdauer(a.dauer_hin_min)} · ${stopps(a.umstiege_hin)}</td><td>${fdauer(a.dauer_rueck_min)} · ${stopps(a.umstiege_rueck)}</td>
      <td class="mut">${esc(a.airline)}</td><td class="${alterH(a.abgefragt) > 36 ? "preis schlecht" : "mut"}" style="font-weight:400">${alterText(alterH(a.abgefragt))}</td>
      <td>${a.url ? `<a href="${esc(a.url)}" target="_blank" rel="noopener">Google ↗</a>` : ""}</td></tr>`).join("") ||
      '<tr><td colspan="11" class="leer">Keine Verbindungen für diese Auswahl.</td></tr>') + `</tbody></table></div>`;
}

// ------------------------------------------------------------ Verlauf
const VL = {tage: 30, modus: "routen"};
async function vVerlauf(rid){
  const nr = ANSICHT, reisen = await api("reisen"); pruefe(nr);
  if (!rid && reisen.length) rid = "alle";
  M.innerHTML = kopf("Verlauf", "Tagesbestpreise aus allen bisherigen Läufen") + `<div class="karte"><div class="zeile" style="margin-bottom:10px">
    <label class="feld" style="max-width:280px"><span>Reise</span><select id="v-reise"><option value="alle">Alle aktiven Reisen (je Reise)</option>${reisen.map(r => `<option value="${r.id}" ${String(r.id) === rid ? "selected" : ""}>${esc(r.name)}${r.aktiv ? "" : " (inaktiv)"}</option>`).join("")}</select></label>
    <div class="feld" style="flex:0 0 auto"><span>Zeitraum</span><div class="seg" id="v-tage">${[[7, "7 T."], [14, "14 T."], [30, "30 T."], [90, "90 T."], [0, "alles"]].map(([t, n]) => `<button data-t="${t}" class="${VL.tage === t ? "an" : ""}">${n}</button>`).join("")}</div></div>
    </div><div id="v-chart"><p class="lade">Lade …</p></div></div><h3>Tageswerte</h3><div id="v-tab"></div>`;
  $("#v-reise").onchange = () => location.hash = "#/verlauf/" + $("#v-reise").value;
  $$("#v-tage button").forEach(b => b.onclick = () => { VL.tage = +b.dataset.t; zeige(); });
  const r = reisen.find(x => String(x.id) === rid);
  const v = await api(`verlauf?${r ? "reise=" + r.id + "&" : ""}${VL.tage ? "tage=" + VL.tage : ""}`); pruefe(nr);
  let serien;
  if (r) serien = serienJeRoute(v);
  else {
    const aktiv = new Set(reisen.filter(x => x.aktiv).map(x => x.name)), g = {};
    v.filter(p => aktiv.has(p.konstellation)).forEach(p => {
      const s = g[p.konstellation] = g[p.konstellation] || {};
      if (!s[p.datum] || p.preis < s[p.datum].y) s[p.datum] = {x: p.datum, y: p.preis, info: p.orig + "→" + p.dest};
    });
    serien = Object.entries(g).map(([name, o]) => ({name, punkte: Object.values(o)}));
  }
  linienDiagramm($("#v-chart"), serien, {schwelle: r ? r.schwelle_eur : null, hoehe: 340});
  const tage = [...new Set(v.map(p => p.datum))].sort().reverse();
  $("#v-tab").innerHTML = `<div class="tabelle-wrap"><table><thead><tr><th>Tag</th><th>Reise</th><th>Route</th><th>Hin – Rück</th><th class="r">Preis</th><th>Airline</th></tr></thead><tbody>` +
    (tage.flatMap(t => v.filter(p => p.datum === t).sort((a, b) => a.preis - b.preis).map((p, i) =>
      `<tr><td class="mono">${i === 0 ? fdl(t) : ""}</td><td>${esc(p.konstellation)}</td><td>${route(p.orig, p.dest)}</td><td>${fd(p.dep)} – ${fd(p.ret)}</td><td class="r preis">${eur(p.preis)}</td><td class="mut">${esc(p.airline)}</td></tr>`)).join("") ||
      '<tr><td colspan="6" class="leer">Noch keine Daten.</td></tr>') + `</tbody></table></div>`;
}

// ------------------------------------------------------------ Laeufe & Task
async function vLaeufe(tab){
  tab = tab || (location.hash.split("/")[2] || "laeufe");
  M.innerHTML = '<p class="lade">Lade …</p>';
  const nr = ANSICHT, [s, reisen, liste] = await Promise.all([api("status"), api("reisen"), tab === "log" ? api("log?tage=7") : api("laeufe?limit=300")]); pruefe(nr);
  const t = s.task || {}, aktiv = reisen.filter(r => r.aktiv);
  const tname = {Ready: "aktiv", Running: "läuft gerade", Disabled: "pausiert", Fehlt: "nicht eingerichtet"}[t.status] || t.status;
  const ws = s.warteschlange || [], faellig = ws.filter(w => w.faellig);
  M.innerHTML = kopf("Läufe & Task", "Hintergrund-Verarbeitung steuern und überwachen") + `<div class="raster r3">
    <div class="karte"><h2>Hintergrund-Task</h2>
      <p><span class="punkt ${t.status === "Disabled" ? "warn" : t.status === "Fehlt" ? "schlecht" : "gut"}"></span><b>${esc(tname)}</b>${t.intervall ? ` <span class="mut">· alle ${esc(t.intervall.replace(/^PT/, "").replace("H", " Std.").replace("M", " Min."))}</span>` : ""}</p>
      <p class="mut" style="margin:4px 0">Letzter Lauf: ${fzeit(t.letzter)}${t.ergebnis != null && t.letzter ? ` (Code ${t.ergebnis})` : ""}<br>Nächster Lauf: ${t.status === "Disabled" ? "– (pausiert)" : fzeit(t.naechster)}</p>
      <div class="zeile" style="margin-top:10px">${t.status === "Disabled" ? `<button class="btn prim" onclick="taskSetzen(true)">Aktivieren</button>` : t.status !== "Fehlt" ? `<button class="btn" onclick="taskSetzen(false)">Pausieren</button>` : ""}
        <button class="btn" onclick="taskRegistrieren()">${t.status === "Fehlt" ? "Task einrichten" : "Neu einrichten"}</button></div>
      <p class="mut" style="font-size:12px;margin-bottom:0">Jeder Lauf fragt die fälligen Reisen nach Dringlichkeit ab, bis das Zeitbudget verbraucht ist, und exportiert danach die statische Seite.</p></div>
    <div class="karte"><h2>Lauf jetzt starten</h2>
      <div class="zeile"><button class="btn prim" onclick="laufStart('naechste')" ${faellig.length ? "" : "disabled"}>Fällige Reisen${faellig.length ? ` (${faellig.length})` : ": keine"}</button></div>
      <div class="zeile" style="margin-top:8px"><select id="l-reise" style="flex:1">${reisen.map(r => `<option>${esc(r.name)}</option>`).join("")}</select><button class="btn" onclick="laufStart('reise')">Diese Reise</button></div>
      <div class="zeile" style="margin-top:8px"><button class="btn" onclick="laufStart('alle')">Alle aktiven Reisen</button>
        <label style="display:flex;gap:6px;align-items:center" class="mut"><input type="checkbox" id="l-sichtbar"> Browser sichtbar</label></div>
      <p class="mut" style="font-size:12px;margin-bottom:0">Es läuft immer nur eine Abfrage gleichzeitig; ein Task-Lauf während einer Handabfrage wird übersprungen.</p></div>
    <div class="karte"><h2>Warteschlange</h2>${ws.length ? `<table style="font-size:13px">${ws.map(w => `<tr><td style="padding:3px 6px">${esc(w.name)}</td><td style="padding:3px 6px">${w.faellig ? '<span class="marke-s akzent">fällig</span>' : '<span class="marke-s">wartet</span>'}</td><td style="padding:3px 6px" class="mut" title="${esc(w.gruende.join(", "))}">${w.alter_h == null ? "nie abgefragt" : "vor " + String(w.alter_h).replace(".", ",") + " h"}${w.gruende.length ? " · " + esc(w.gruende[0]) : ""}</td></tr>`).join("")}</table>` : '<p class="mut">Keine aktiven Reisen.</p>'}
      <p class="mut" style="font-size:12px;margin-bottom:0">Dringlicher: lange nicht abgefragt, Bestpreis nah an der Schwelle, Abflug bald. Nach einem Fehlschlag 2 h Pause.</p></div>
  </div>
  <div class="karte" id="lauf-karte" style="margin-top:14px;${s.lauf.laeuft || s.lauf.ausgabe ? "" : "display:none"}"><div class="kopf" style="margin-bottom:8px"><h2 style="margin:0" id="lauf-titel"></h2><div class="rechts" id="lauf-knoepfe"></div></div><pre class="konsole" id="lauf-aus"></pre></div>
  <div class="reiter" style="margin-top:20px"><a href="#/laeufe/laeufe" class="${tab === "laeufe" ? "an" : ""}">Läufe (Datenbank)</a><a href="#/laeufe/log" class="${tab === "log" ? "an" : ""}">Protokoll (lauf.log)</a></div>
  <div id="l-liste"></div>`;
  if (tab === "log"){
    $("#l-liste").innerHTML = `<div class="tabelle-wrap"><table><thead><tr><th>Zeit</th><th>Reise</th><th>Status</th><th>Details</th></tr></thead><tbody>` +
      (liste.map(z => `<tr><td class="mono">${fzeit(z.zeit)}</td><td>${esc(z.reise)}</td><td>${statusMarke(z.status)}</td><td class="mut">${esc(z.text)}</td></tr>`).join("") || '<tr><td colspan="4" class="leer">Kein Protokoll.</td></tr>') + `</tbody></table></div>`;
  } else {
    const filter = () => {
      const fs = $("#lf-status").value, fr = $("#lf-reise").value;
      $("#lf-tab").innerHTML = laeufeTabelle(liste.filter(l => (!fs || l.status === fs) && (!fr || l.reise_name === fr)));
    };
    $("#l-liste").innerHTML = `<div class="zeile" style="margin-bottom:10px"><label class="feld" style="max-width:220px"><span>Status</span><select id="lf-status"><option value="">alle</option>${[...new Set(liste.map(l => l.status))].map(x => `<option>${esc(x)}</option>`).join("")}</select></label>
      <label class="feld" style="max-width:260px"><span>Reise</span><select id="lf-reise"><option value="">alle</option>${[...new Set(liste.map(l => l.reise_name))].sort().map(x => `<option>${esc(x)}</option>`).join("")}</select></label></div><div id="lf-tab"></div>`;
    $("#lf-status").onchange = filter; $("#lf-reise").onchange = filter; filter();
  }
  zeigeLauf(s.lauf);
  const iv = setInterval(async () => {
    try { const l = await api("lauf"); zeigeLauf(l); if (!l.laeuft && LAUF_VORHER){ LAUF_VORHER = false; toast("Lauf beendet", "gut"); seitenStatus(); } }
    catch (e){}
  }, 2500);
  aufraeumen.push(() => clearInterval(iv));
}
let LAUF_VORHER = false;
function zeigeLauf(l){
  const K = $("#lauf-karte");
  if (!K) return;
  if (l.laeuft || l.ausgabe) K.style.display = "";
  LAUF_VORHER = LAUF_VORHER || l.laeuft;
  $("#lauf-titel").innerHTML = l.laeuft ? `<span class="punkt akzent"></span>Abfrage läuft${l.art ? ": " + esc(l.art) : l.aktuell ? ": " + esc(l.aktuell.reise_name) : " (vom Task gestartet)"}` :
    `Letzter Lauf aus der App${l.exitcode != null ? (l.exitcode === 0 ? " – beendet" : ` – Fehlercode ${l.exitcode}`) : ""}`;
  $("#lauf-knoepfe").innerHTML = l.laeuft && l.eigen ? `<button class="btn gefahr klein" onclick="laufAbbrechen()">Abbrechen</button>` : "";
  const pre = $("#lauf-aus"), unten = pre.scrollTop + pre.clientHeight >= pre.scrollHeight - 20;
  pre.textContent = l.ausgabe || (l.laeuft ? "Der Lauf wurde vom Task gestartet – Ausgaben erscheinen im Protokoll." : "");
  if (unten) pre.scrollTop = pre.scrollHeight;
}
async function laufStart(art){
  const body = {art, sichtbar: $("#l-sichtbar") && $("#l-sichtbar").checked};
  if (art === "reise") body.reise = $("#l-reise").value;
  await aktion(() => api("lauf", {body}), "Lauf gestartet");
  LAUF_VORHER = true; zeige(); seitenStatus();
}
async function laufAbbrechen(){
  if (!confirm("Laufende Abfrage abbrechen? Bereits gefundene Preise dieses Laufs gehen verloren.")) return;
  await aktion(() => api("lauf/abbrechen", {body: {}}), "Abgebrochen");
  zeige();
}
async function taskSetzen(aktiv){ await aktion(() => api("task", {body: {aktiv}}), aktiv ? "Task aktiviert" : "Task pausiert"); zeige(); seitenStatus(); }
async function taskRegistrieren(){ await aktion(() => api("task/registrieren", {body: {}}), "Task eingerichtet"); zeige(); seitenStatus(); }

// ------------------------------------------------------------ Einstellungen
async function vEinstellungen(){
  const nr = ANSICHT, [e, reisen] = await Promise.all([api("einstellungen"), api("reisen")]); pruefe(nr);
  const suchen = reisen.filter(r => r.aktiv).reduce((s, r) => s + (r.suchen || 0), 0);
  M.innerHTML = kopf("Einstellungen", "Gelten für alle Reisen") + `<div id="e-fehler"></div><div class="formular">
    <div class="karte"><h2>Abfrage</h2>
      <div class="feld"><span>Abflughäfen</span><div id="e-abflug"></div><span class="hilfe">Jede Reise wird ab jedem dieser Flughäfen gesucht – jeder zusätzliche Flughafen erhöht die Zahl der Suchen entsprechend.</span></div>
      <div class="zeile"><label class="feld"><span>Reise frühestens erneut abfragen nach (Stunden)</span><input type="number" min="0" max="48" id="e-abstand" value="${e.min_abstand_h}"><span class="hilfe">Kleiner = aktueller, aber mehr Abfragen bei Google (Sperr-Risiko).</span></label>
        <label class="feld"><span>Im Detail prüfen je Lauf</span><input type="number" min="1" max="30" id="e-top" value="${e.pruefen_top}"><span class="hilfe">So viele der günstigsten Varianten (plus die beste je Route) werden mit Flugdauer und Umstiegen geprüft.</span></label></div>
      <div class="zeile"><label class="feld"><span>Zeitbudget je Lauf (Minuten)</span><input type="number" min="5" max="180" id="e-laufzeit" value="${e.max_laufzeit_min}"><span class="hilfe">Ein Lauf fragt fällige Reisen ab, bis das Budget verbraucht ist.</span></label>
        <label class="feld"><span>Hopping: Abstand der Startdaten (Tage)</span><input type="number" min="1" max="14" id="e-schritt" value="${e.schritt_tage}"></label></div>
      <div class="zeile"><label class="feld"><span>Hopping: Standard-Mindestaufenthalt (Stunden)</span><input type="number" min="1" id="e-hop" value="${e.hopping_min_aufenthalt_h}"></label>
        <label class="feld"><span>Angebote in „Best Of“ (Excel/Handy-Seite)</span><input type="number" min="1" id="e-n" value="${e.n_best}"></label></div>
    </div>
    <div class="karte"><h2>Zeitplan des Hintergrund-Tasks</h2>
      <div class="zeile"><label class="feld"><span>Alle … Minuten</span><input type="number" min="5" max="1440" step="5" id="e-freq" value="${e.frequenz_minuten}"></label>
        <label class="feld" style="flex-direction:row;gap:8px;align-items:center;margin-top:18px"><input type="checkbox" id="e-nach" ${e.verpasste_nachholen ? "checked" : ""}> verpasste Läufe nachholen</label></div>
      <p class="mut" style="font-size:12.5px">Änderungen am Zeitplan wirken erst, wenn der Task neu eingerichtet wird (beim Speichern wählbar).</p>
      <h3>Aufwand mit den aktuellen Reisen</h3>
      <div class="zahlen" style="grid-template-columns:repeat(2,1fr)"><div><b>${suchen}</b><span>Google-Abfragen, bis alle aktiven Reisen einmal dran waren</span></div><div><b>${(reisen.filter(r => r.aktiv).reduce((s, r) => s + (r.dauer_s || 0), 0) / 3600).toFixed(1).replace(".", ",")} h</b><span>geschätzte reine Abfragezeit dafür</span></div></div>
    </div></div>
    <div class="leiste-unten"><button class="btn prim" id="e-speichern">Speichern</button><button class="btn" id="e-abbrechen">Abbrechen</button><span class="dirty"></span></div>`;
  const abflug = tagEingabe($("#e-abflug"), e.abflug.map(c => ({code: c, h: null})), {onChange: () => setzeDirty(true)});
  M.addEventListener("input", function weg(ev){ if (!location.hash.startsWith("#/einstellungen")) return M.removeEventListener("input", weg); setzeDirty(true); });
  $("#e-abbrechen").onclick = () => { setzeDirty(false); zeige(); };
  $("#e-speichern").onclick = async () => {
    const neu = {abflug: abflug.werte().map(w => w.code), schritt_tage: +$("#e-schritt").value, min_abstand_h: +$("#e-abstand").value, pruefen_top: +$("#e-top").value, max_laufzeit_min: +$("#e-laufzeit").value,
      hopping_min_aufenthalt_h: +$("#e-hop").value, n_best: +$("#e-n").value, frequenz_minuten: +$("#e-freq").value, verpasste_nachholen: $("#e-nach").checked};
    try {
      await api("einstellungen", {method: "PUT", body: neu});
      setzeDirty(false); toast("Einstellungen gespeichert", "gut");
      if ((neu.frequenz_minuten !== e.frequenz_minuten || neu.verpasste_nachholen !== e.verpasste_nachholen) && confirm("Zeitplan geändert. Task jetzt neu einrichten?"))
        await aktion(() => api("task/registrieren", {body: {}}), "Task neu eingerichtet");
      zeige();
    } catch (err){ $("#e-fehler").innerHTML = `<div class="hinweis schlecht">${esc(err.message)}</div>`; }
  };
}

// ------------------------------------------------------------ Export & System
async function vSystem(){
  const nr = ANSICHT, s = await api("system"); pruefe(nr);
  const st = s.statistik;
  const mb = b => (b / 1048576).toFixed(1).replace(".", ",") + " MB";
  M.innerHTML = kopf("Export & System", "Statische Seite, Datenbank, Sicherungen") + `<div class="raster r2">
    <div class="karte"><h2>Statische Seite (Handy)</h2>
      <p class="mut">Wird nach jedem Lauf automatisch aus der Datenbank erzeugt (index.html + daten.json, nur lesend) und nach GitHub Pages hochgeladen.</p>
      <p>Letzter Export: <b>${fzeit(s.export_stand)}</b></p>
      <div class="zeile"><button class="btn" onclick="exportJetzt(false)">Lokal erzeugen</button><button class="btn prim" onclick="exportJetzt(true)">Erzeugen &amp; veröffentlichen</button></div>
      <p style="margin-bottom:0"><a href="/statisch/" target="_blank">Lokale Vorschau ↗</a>${s.pages_url ? ` · <a href="${esc(s.pages_url)}" target="_blank" rel="noopener">Online (GitHub Pages) ↗</a>` : ""}</p></div>
    <div class="karte"><h2>Datenbank</h2>
      <div class="zahlen"><div><b>${st.reisen}</b><span>Reisen</span></div><div><b>${st.angebote.toLocaleString("de-DE")}</b><span>Preise</span></div><div><b>${st.laeufe}</b><span>Läufe</span></div><div><b>${mb(st.db_bytes)}</b><span>Größe</span></div></div>
      <p class="mut" style="margin:0">Daten seit ${fdl(st.erstes) || "–"} · <span class="mono">${esc(s.datenbank)}</span></p></div>
    <div class="karte"><h2>Sicherungen</h2>
      <div class="zeile" style="margin-bottom:10px"><button class="btn" onclick="sicherungAnlegen()">Sicherung anlegen</button></div>
      ${s.sicherungen.length ? `<div class="tabelle-wrap" style="max-height:260px"><table><thead><tr><th>Datei</th><th>Zeit</th><th class="r">Größe</th><th></th></tr></thead><tbody>${s.sicherungen.map(b =>
        `<tr><td class="mono">${esc(b.datei)}</td><td>${fzeit(b.zeit)}</td><td class="r mut">${mb(b.bytes)}</td><td><button class="btn klein" onclick="wiederherstellen('${esc(b.datei)}')">Wiederherstellen</button></td></tr>`).join("")}</tbody></table></div>` : '<p class="mut">Noch keine Sicherungen.</p>'}</div>
    <div class="karte"><h2>Zurücksetzen</h2>
      <p class="mut">Löscht alle gespeicherten Preise und Läufe sowie den Tagesfortschritt und das Protokoll – Reisen und Einstellungen bleiben. Vorher wird automatisch eine Sicherung angelegt.</p>
      <button class="btn gefahr" onclick="zuruecksetzen()">Preise &amp; Läufe zurücksetzen</button>
      <h3>Pfade</h3><p class="mono" style="font-size:12px;margin:0">Projekt: ${esc(s.projekt)}<br>Ausgaben: ${esc(s.zielordner)}${s.pages_repo ? "<br>GitHub: " + esc(s.pages_repo) : ""}</p></div>
  </div>`;
}
async function exportJetzt(pub){
  toast(pub ? "Export und Veröffentlichung laufen …" : "Export läuft …");
  await aktion(() => api("export", {body: {veroeffentlichen: pub}}), pub ? "Exportiert und veröffentlicht" : "Lokal exportiert");
  zeige();
}
async function sicherungAnlegen(){ await aktion(() => api("sicherung", {body: {}}), "Sicherung angelegt"); zeige(); }
async function wiederherstellen(datei){
  if (!confirm(`Datenbank auf den Stand von „${datei}“ zurücksetzen? Der aktuelle Stand wird vorher gesichert.`)) return;
  await aktion(() => api("wiederherstellen", {body: {datei}}), "Wiederhergestellt"); zeige();
}
async function zuruecksetzen(){
  if (!confirm("Alle Preise und Läufe löschen? Reisen und Einstellungen bleiben, eine Sicherung wird angelegt.")) return;
  const r = await aktion(() => api("reset", {body: {}}));
  toast("Zurückgesetzt. Sicherung: " + r.sicherung, "gut"); zeige();
}

// ------------------------------------------------------------ Start
seitenStatus();
zeige();
