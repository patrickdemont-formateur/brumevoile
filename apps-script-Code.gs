/**
 * BRUMEVOILE : back-end Google Apps Script
 *
 * Mise en place (5 minutes)
 * 1. Créer une feuille Google vierge > Extensions > Apps Script > coller ce fichier.
 * 2. Paramètres du projet > Propriétés du script > ajouter ANIM_KEY = votre clé animateur.
 * 3. Déployer > Nouveau déploiement > Application Web
 *    Exécuter en tant que : moi. Qui a accès : Tout le monde.
 * 4. Copier l’URL (se termine par /exec) dans CONFIG.ENDPOINT de index.html.
 *
 * Données stockées : identifiant aléatoire de téléphone, dossier lu (P ou C),
 * choix (S ou R), certitude (1 à 5), « je connaissais déjà » (0/1), horodatage.
 * Aucun nom, aucune adresse.
 *
 * Phases : wait > vote > closed > revealed > results.
 * Les résultats ne sont renvoyés qu’en phase « results » ; la prédiction est visible
 * des participants à partir de « revealed ».
 */

function sh_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); }
  return s;
}
const props_ = () => PropertiesService.getScriptProperties();
const isKey_ = k => { const K = props_().getProperty("ANIM_KEY"); return !!K && k === K; };
const phase_ = () => props_().getProperty("PHASE") || "wait";
function sid_() {
  let s = props_().getProperty("SID");
  if (!s) { s = Utilities.getUuid().slice(0, 8); props_().setProperty("SID", s); }
  return s;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try { out = route_(p); } catch (err) { out = { ok: false, error: String(err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(p) {
  switch (p.action) {
    case "state": return state_(p.key);
    case "join": return join_(p);
    case "vote": return vote_(p);
    case "setphase": return setphase_(p);
    case "setprediction": return setpred_(p);
    case "reset": return reset_(p);
    case "export": return export_(p);
    default: return { ok: false, error: "unknown" };
  }
}

/* Attribution alternée P, C, P, C… par ordre d’arrivée (et non au hasard pur : évite un 40/20). */
function join_(p) {
  const id = String(p.device || "").slice(0, 32);
  if (!id) return { ok: false, error: "device" };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sh_("devices", ["device", "version", "ts"]);
    const n = s.getLastRow() - 1;
    const rows = n > 0 ? s.getRange(2, 1, n, 2).getValues() : [];
    const found = rows.find(r => r[0] === id);
    if (found) return { ok: true, version: found[1], sid: sid_() };
    const v = rows.length % 2 === 0 ? "P" : "C";
    s.appendRow([id, v, new Date()]);
    return { ok: true, version: v, sid: sid_() };
  } finally { lock.releaseLock(); }
}

/* La version enregistrée dans le vote est celle que le téléphone a réellement affichée. */
function vote_(p) {
  if (phase_() !== "vote") return { ok: false, error: "closed" };
  const id = String(p.device || "").slice(0, 32);
  const choice = p.choice === "S" || p.choice === "R" ? p.choice : null;
  const cert = Math.max(0, Math.min(5, parseInt(p.cert, 10) || 0));
  const version = p.version === "C" ? "C" : p.version === "P" ? "P" : null;
  if (!id || !choice || !cert || !version) return { ok: false, error: "params" };
  sh_("votes", ["ts", "device", "version", "choice", "cert", "known"])
    .appendRow([new Date(), id, version, choice, cert, p.known === "1" ? 1 : 0]);
  return { ok: true };
}

function compute_() {
  const dv = sh_("devices", ["device", "version", "ts"]);
  const vt = sh_("votes", ["ts", "device", "version", "choice", "cert", "known"]);
  const joined = { P: 0, C: 0 };
  const nd = dv.getLastRow() - 1;
  if (nd > 0) dv.getRange(2, 2, nd, 1).getValues().forEach(r => { if (joined[r[0]] !== undefined) joined[r[0]]++; });
  const last = {};
  const nv = vt.getLastRow() - 1;
  if (nv > 0) vt.getRange(2, 1, nv, 6).getValues().forEach(r => { last[r[1]] = r; });
  const agg = { P: { S: 0, R: 0, n: 0, known: 0 }, C: { S: 0, R: 0, n: 0, known: 0 } };
  Object.keys(last).forEach(k => {
    const r = last[k], g = agg[r[2]];
    if (!g || (r[3] !== "S" && r[3] !== "R")) return;
    g[r[3]]++; g.n++; g.known += r[5] ? 1 : 0;
  });
  return {
    sid: sid_(), phase: phase_(), joined, n: agg.P.n + agg.C.n, voted: { P: agg.P.n, C: agg.C.n },
    prediction: props_().getProperty("PRED") || "", predTs: props_().getProperty("PRED_TS") || null,
    phaseTs: Number(props_().getProperty("PHASE_TS")) || null, results: agg
  };
}

/* État mis en cache 3 s pour absorber les interrogations des 60 téléphones. */
function state_(key) {
  const cache = CacheService.getScriptCache();
  let st; const c = cache.get("state");
  if (c) st = JSON.parse(c); else { st = compute_(); cache.put("state", JSON.stringify(st), 3); }
  const isA = isKey_(key);
  const out = {
    ok: true, sid: st.sid, phase: st.phase, joined: st.joined, n: st.n, voted: st.voted,
    predTs: st.predTs, hasPrediction: !!st.prediction, isAnim: isA, phaseTs: st.phaseTs,
    now: Date.now(),   // hors cache : sert à synchroniser le minuteur de l’animateur
    results: st.phase === "results" ? st.results : null
  };
  if (isA || st.phase === "revealed" || st.phase === "results") out.prediction = st.prediction;
  return out;
}

function setphase_(p) {
  if (!isKey_(p.key)) return { ok: false, error: "key" };
  if (["wait", "vote", "closed", "revealed", "results"].indexOf(p.phase) < 0) return { ok: false, error: "phase" };
  props_().setProperty("PHASE", p.phase);
  props_().setProperty("PHASE_TS", String(Date.now()));
  CacheService.getScriptCache().remove("state");
  return { ok: true };
}

/* La prédiction n’est possible qu’avant l’ouverture du vote ; l’horodatage vient du serveur. */
function setpred_(p) {
  if (!isKey_(p.key)) return { ok: false, error: "key" };
  if (phase_() !== "wait") return { ok: false, error: "locked" };
  props_().setProperty("PRED", String(p.text || "").slice(0, 600));
  props_().setProperty("PRED_TS", new Date().toISOString());
  CacheService.getScriptCache().remove("state");
  return { ok: true };
}

function reset_(p) {
  if (!isKey_(p.key)) return { ok: false, error: "key" };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ["devices", "votes"].forEach(n => { const s = SpreadsheetApp.getActive().getSheetByName(n); if (s && s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1); });
    props_().setProperty("PHASE", "wait");
    props_().deleteProperty("PRED"); props_().deleteProperty("PRED_TS"); props_().deleteProperty("PHASE_TS");
    props_().setProperty("SID", Utilities.getUuid().slice(0, 8));
    CacheService.getScriptCache().remove("state");
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* Export réservé à l’animateur (dernier vote par téléphone, sans identifiant). À utiliser après la séance. */
function export_(p) {
  if (!isKey_(p.key)) return { ok: false, error: "key" };
  const vt = sh_("votes", ["ts", "device", "version", "choice", "cert", "known"]);
  const nv = vt.getLastRow() - 1;
  const last = {};
  if (nv > 0) vt.getRange(2, 1, nv, 6).getValues().forEach(r => { last[r[1]] = r; });
  const rows = Object.keys(last).map(k => ({ version: last[k][2], choice: last[k][3], cert: last[k][4], known: last[k][5] }));
  return { ok: true, rows: rows };
}
