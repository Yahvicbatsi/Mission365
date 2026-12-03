
// Rappels de suivi par notification push (tâche PLANIFIÉE : chaque matin, voir netlify.toml).
// Deux sources, toutes deux VOLONTAIRES :
//   1. rappels fixés à la main sur une fiche (collection reminders) : envoyés une seule fois à l'échéance ;
//   2. rappel automatique (collection reminderPrefs, on = true) : « N personnes sans suivi depuis X jours », X choisi par chaque personne,
//      au plus UN message par jour (champ lastDigest).
// Le message ne contient JAMAIS de nom ni de numéro, seulement un nombre. La fonction peut être relancée sans danger : rien n'est envoyé deux fois.
// Variables Netlify : les mêmes que push.js (FIREBASE_SERVICE_ACCOUNT, VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY).
const A = require("./lib/admin");
const { sendToUser } = require("./push");
const DAY = 864e5;
const BUDGET = Math.max(3000, parseInt(process.env.FOLLOWUP_BUDGET_MS || "22000", 10));   // une tâche planifiée Netlify s'arrête à 30 s
/* Contrôle d'accès : l'adresse /.netlify/functions/followup-reminders est publique, donc on n'accepte que
   (a) l'appel de la tâche planifiée Netlify (corps contenant « next_run »), à l'heure prévue (06:00 UTC, tolérance 04:00 à 12:59),
   (b) un lancement manuel portant l'en-tête x-cron-secret égal à la variable CRON_SECRET (facultative).
   Même un appel imité n'envoie rien de plus que la tâche normale : une seule exécution par jour (jobs/followup.lastRun). Sans événement HTTP (appel interne, tests) : accepté. */
function accessCheck(event, now, env) {
  if (!event || !event.httpMethod) return { ok: true, guarded: false };
  const h = event.headers || {}, secret = String(h["x-cron-secret"] || h["X-Cron-Secret"] || "");
  if (env.CRON_SECRET && secret.length === env.CRON_SECRET.length && require("crypto").timingSafeEqual(Buffer.from(secret), Buffer.from(env.CRON_SECRET))) return { ok: true, guarded: false };
  let scheduled = false;
  try { scheduled = !!JSON.parse(event.body || "{}").next_run; } catch (e) { scheduled = false; }
  const hr = new Date(now).getUTCHours();
  if (!scheduled || hr < 4 || hr > 12) return { ok: false, code: 403 };
  return { ok: true, guarded: true };
}
const BASE_RE = /^orgs\/[A-Za-z0-9_-]+\/assemblies\/[A-Za-z0-9_-]+$/;

/* ----- lecture des champs Firestore (format REST) ----- */
const num = (v) => (v ? (v.integerValue !== undefined ? Number(v.integerValue) : v.doubleValue !== undefined ? Number(v.doubleValue) : 0) : 0);
const field = (d, k) => (d && d.fields && d.fields[k]) || null;
/* Dernier suivi d'une fiche : note la plus récente, sinon création (même règle que l'application : lastFollowAt) */
function lastFollowAtDoc(d) {
  let t = 0;
  const notes = (field(d, "notes") && field(d, "notes").arrayValue && field(d, "notes").arrayValue.values) || [];
  notes.forEach((n) => { const at = n.mapValue ? num(n.mapValue.fields && n.mapValue.fields.at) : 0; if (at > t) t = at; });
  return t || num(field(d, "_ts")) || Date.parse(A.str(d, "date")) || 0;
}
/* Nombre de fiches sans suivi depuis `days` jours (les personnes arrivées au « fruit » ne sont plus relancées) */
function staleCount(docs, days, now) {
  const lim = now - days * DAY;
  return docs.filter((d) => A.str(d, "stage") !== "fruit" && lastFollowAtDoc(d) > 0 && lastFollowAtDoc(d) <= lim).length;
}
const pl = (n, s, p) => (n > 1 ? p : s);
/* Texte du message : seulement des nombres */
function message(manual, stale) {
  if (manual && stale) return `${manual} rappel${pl(manual, "", "s")} à faire et ${stale} personne${pl(stale, "", "s")} sans suivi récent.`;
  if (manual) return manual > 1 ? `Vous avez ${manual} rappels de suivi à faire aujourd’hui.` : "Vous avez un rappel de suivi à faire aujourd’hui.";
  return stale > 1 ? `${stale} personnes attendent un suivi.` : "Une personne attend un suivi.";
}

/* Requête d'égalité (texte ou booléen) sur une collection, avec pagination ; parent = chemin de la sous-collection ("" = racine) */
async function query(parent, collectionId, filters) {
  const out = []; let last = null;
  const ff = ([f, v]) => ({ fieldFilter: { field: { fieldPath: f }, op: "EQUAL", value: v } });
  for (;;) {
    const sq = { from: [{ collectionId }], orderBy: [{ field: { fieldPath: "__name__" }, direction: "ASCENDING" }], limit: 300 };
    if (filters.length === 1) sq.where = ff(filters[0]);
    else if (filters.length > 1) sq.where = { compositeFilter: { op: "AND", filters: filters.map(ff) } };
    if (last) sq.startAt = { values: [{ referenceValue: last }], before: false };
    const r = await fetch(`${A.BASE}${parent ? "/" + parent : ""}:runQuery`, { method: "POST", headers: await A.authH(A.J), body: JSON.stringify({ structuredQuery: sq }) });
    if (!r.ok) throw new Error("query " + r.status);
    const docs = (await r.json()).filter((x) => x.document).map((x) => x.document);
    out.push(...docs);
    if (docs.length < 300) return out;
    last = docs[docs.length - 1].name;
  }
}
const patch = async (name, mask, fields) => fetch(`https://firestore.googleapis.com/v1/${name}?updateMask.fieldPaths=${mask}`, { method: "PATCH", headers: await A.authH(A.J), body: JSON.stringify({ fields }) });
const remove = async (name) => fetch(`https://firestore.googleapis.com/v1/${name}`, { method: "DELETE", headers: await A.authH() });

exports.accessCheck = accessCheck; exports.lastFollowAtDoc = lastFollowAtDoc; exports.staleCount = staleCount; exports.message = message;
exports.handler = async (event) => {
  const t0 = Date.now(), now = t0, today = new Date(now).toISOString().slice(0, 10);
  const gate = accessCheck(event, now, process.env);
  if (!gate.ok) return { statusCode: gate.code, body: "forbidden" };
  if (!process.env.FIREBASE_SERVICE_ACCOUNT || !process.env.VAPID_PRIVATE_KEY || !process.env.VAPID_PUBLIC_KEY) return { statusCode: 501, body: "config" };
  const per = new Map(), sentRem = [], digestFor = [];
  const slot = (u) => { if (!per.has(u)) per.set(u, { manual: 0, stale: 0 }); return per.get(u); };
  const late = () => Date.now() - t0 > BUDGET;
  try {
    if (gate.guarded && A.str(await A.fsGet("jobs/followup"), "lastRun") === today) return { statusCode: 200, body: JSON.stringify({ skipped: true }) };   // déjà exécutée aujourd'hui
    /* 1. Rappels fixés à la main, arrivés à échéance et pas encore envoyés */
    for (const d of await query("", "reminders", [["sent", { booleanValue: false }]])) {
      if (late()) break;
      if (num(field(d, "due")) > now) continue;
      const uid = A.str(d, "uid"), cid = A.str(d, "contactId"), base = A.str(d, "base");
      if (!uid || !cid || !BASE_RE.test(base) || cid.includes("/")) { await remove(d.name); continue; }
      if (!(await A.fsGet(`${base}/contacts/${cid}`))) { await remove(d.name); continue; }      // fiche supprimée : le rappel n'a plus d'objet
      slot(uid).manual++; sentRem.push(d.name);
    }
    /* 2. Rappel automatique : seulement pour ceux qui l'ont activé, au plus une fois par jour */
    for (const p of await query("", "reminderPrefs", [["on", { booleanValue: true }]])) {
      if (late()) break;
      const uid = A.idOf(p.name);
      if (A.str(p, "lastDigest") === today) continue;
      const days = Math.min(60, Math.max(1, num(field(p, "days")) || 7));
      const u = await A.fsGet("users/" + uid);
      const role = A.str(u, "role"), orgId = A.str(u, "orgId"), asmId = A.str(u, "asmId");
      if (!u || !orgId || !asmId || (role !== "evangelisateur" && role !== "discipulateur")) continue;
      /* Évangélisateur : ses propres fiches. Discipulateur : celles de son assemblée (comme dans l'application). */
      const docs = await query(`orgs/${orgId}/assemblies/${asmId}`, "contacts", role === "evangelisateur" ? [["assignedUid", { stringValue: uid }]] : []);
      const n = staleCount(docs, days, now);
      if (n > 0) { slot(uid).stale = n; digestFor.push(uid); }
    }
    /* 3. Envoi : un seul message par personne, par petits paquets */
    const list = [...per.entries()].filter(([, c]) => c.manual || c.stale);
    let sent = 0;
    for (let i = 0; i < list.length && !late(); i += 10) {
      const res = await Promise.all(list.slice(i, i + 10).map(([uid, c]) =>
        sendToUser(uid, JSON.stringify({ title: "Rappel de suivi", body: message(c.manual, c.stale), tag: "followup", url: "./" })).catch(() => 0)));
      sent += res.reduce((a, b) => a + b, 0);
    }
    /* 4. On note ce qui a été traité (même si la personne n'a aucun appareil abonné : le rappel reste visible dans la cloche) */
    const handled = new Set(list.map(([u]) => u));
    await Promise.all(sentRem.map((n) => patch(n, "sent", { sent: { booleanValue: true } }).catch(() => {})));
    await Promise.all(digestFor.filter((u) => handled.has(u)).map((u) => patch(`${A.ROOT}/reminderPrefs/${u}`, "lastDigest", { lastDigest: { stringValue: today } }).catch(() => {})));
    if (gate.guarded && !late()) await patch(`${A.ROOT}/jobs/followup`, "lastRun", { lastRun: { stringValue: today } }).catch(() => {});
    return { statusCode: 200, body: JSON.stringify({ users: list.length, sent, partial: late() }) };
  } catch (e) {
    return { statusCode: 500, body: "server" };
  }
};
