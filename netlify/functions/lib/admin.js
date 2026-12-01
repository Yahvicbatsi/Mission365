// Accès administrateur à Firebase (compte de service) : partagé par push.js et delete-church.js.
// Le compte de service n'est lu QUE dans la variable d'environnement Netlify FIREBASE_SERVICE_ACCOUNT, jamais dans un fichier.
const crypto = require("crypto");
const PROJECT = process.env.FIREBASE_PROJECT_ID || "mission365-a6f64";
const FIREBASE_KEY = process.env.FIREBASE_API_KEY || "AIzaSyBvkWfaDs39p8bN1hVTDE4vvBzfdxOS1Og"; // clé web publique (identique à celle de l'application)
const ROOT = `projects/${PROJECT}/databases/(default)/documents`;
const BASE = `https://firestore.googleapis.com/v1/${ROOT}`;
const SCOPES = "https://www.googleapis.com/auth/datastore https://www.googleapis.com/auth/identitytoolkit";
const b64u = (b) => Buffer.from(b).toString("base64url");

let cached = { token: "", exp: 0 };
async function adminToken() {
  if (cached.token && cached.exp > Date.now() + 60000) return cached.token;
  const sa = JSON.parse(process.env.FIREBASE_SERVICE_ACCOUNT);
  const now = Math.floor(Date.now() / 1000);
  const head = b64u(JSON.stringify({ alg: "RS256", typ: "JWT" }));
  const claim = b64u(JSON.stringify({ iss: sa.client_email, scope: SCOPES, aud: "https://oauth2.googleapis.com/token", iat: now, exp: now + 3600 }));
  const sig = crypto.createSign("RSA-SHA256").update(head + "." + claim).sign(sa.private_key);
  const r = await fetch("https://oauth2.googleapis.com/token", { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: "grant_type=urn:ietf:params:oauth:grant-type:jwt-bearer&assertion=" + head + "." + claim + "." + b64u(sig) });
  const j = await r.json();
  if (!j.access_token) throw new Error("token");
  cached = { token: j.access_token, exp: Date.now() + (j.expires_in || 3600) * 1000 };
  return cached.token;
}
const authH = async (extra) => ({ Authorization: "Bearer " + (await adminToken()), ...(extra || {}) });
const J = { "Content-Type": "application/json" };

/* Personne qui appelle : jeton Firebase ID -> uid (ou null) */
async function verifyCaller(token) {
  if (!token) return null;
  const r = await fetch(`https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=${FIREBASE_KEY}`, { method: "POST", headers: J, body: JSON.stringify({ idToken: token }) });
  const u = r.ok ? ((await r.json()).users || [])[0] : null;
  return u ? u.localId : null;
}
const fsGet = async (path) => { const r = await fetch(`${BASE}/${path}`, { headers: await authH() }); return r.ok ? r.json() : null; };
const str = (d, k) => (d && d.fields && d.fields[k] && d.fields[k].stringValue) || "";

/* Requête d'égalité sur une collection, avec pagination : renvoie les documents (nom complet + champs) */
async function queryEq(collection, filters) {
  const out = []; let last = null;
  for (;;) {
    const sq = { from: [{ collectionId: collection }], orderBy: [{ field: { fieldPath: "__name__" }, direction: "ASCENDING" }], limit: 300,
      where: filters.length === 1 ? { fieldFilter: { field: { fieldPath: filters[0][0] }, op: "EQUAL", value: { stringValue: filters[0][1] } } }
        : { compositeFilter: { op: "AND", filters: filters.map(([f, v]) => ({ fieldFilter: { field: { fieldPath: f }, op: "EQUAL", value: { stringValue: v } } })) } } };
    if (last) sq.startAt = { values: [{ referenceValue: last }], before: false };
    const r = await fetch(`${BASE}:runQuery`, { method: "POST", headers: await authH(J), body: JSON.stringify({ structuredQuery: sq }) });
    if (!r.ok) throw new Error("query " + r.status);
    const docs = (await r.json()).filter((x) => x.document).map((x) => x.document);
    out.push(...docs);
    if (docs.length < 300) return out;
    last = docs[docs.length - 1].name;
  }
}
const idOf = (name) => name.split("/").pop();
const usersWhere = async (filters) => (await queryEq("users", filters)).map((d) => idOf(d.name));

/* Suppression par lots (500 max par envoi) de documents donnés par leur nom complet */
async function deleteNames(names) {
  for (let i = 0; i < names.length; i += 400) {
    const r = await fetch(`${BASE}:commit`, { method: "POST", headers: await authH(J), body: JSON.stringify({ writes: names.slice(i, i + 400).map((n) => ({ delete: n })) }) });
    if (!r.ok) throw new Error("commit " + r.status);
  }
}
const listCollectionIds = async (parentName) => {
  const ids = []; let tok = "";
  do {
    const url = parentName === ROOT ? `${BASE}:listCollectionIds` : `https://firestore.googleapis.com/v1/${parentName}:listCollectionIds`;
    const r = await fetch(url, { method: "POST", headers: await authH(J), body: JSON.stringify({ pageSize: 100, ...(tok ? { pageToken: tok } : {}) }) });
    if (!r.ok) throw new Error("collections " + r.status);
    const j = await r.json(); ids.push(...(j.collectionIds || [])); tok = j.nextPageToken || "";
  } while (tok);
  return ids;
};
/* Liste TOUS les documents d'une sous-collection, y compris les « documents fantômes » (sans champs mais avec sous-collections) */
async function* listDocs(parentName, collectionId) {
  let tok = "";
  do {
    const r = await fetch(`https://firestore.googleapis.com/v1/${parentName}/${collectionId}?pageSize=300&showMissing=true${tok ? "&pageToken=" + encodeURIComponent(tok) : ""}`, { headers: await authH() });
    if (!r.ok) throw new Error("list " + r.status);
    const j = await r.json(); yield (j.documents || []).map((d) => d.name); tok = j.nextPageToken || "";
  } while (tok);
}
/* Supprime les comptes Firebase Authentication (1000 par appel) */
async function deleteAuthUsers(uids) {
  for (let i = 0; i < uids.length; i += 500) {
    const r = await fetch(`https://identitytoolkit.googleapis.com/v1/projects/${PROJECT}/accounts:batchDelete`, { method: "POST", headers: await authH(J), body: JSON.stringify({ localIds: uids.slice(i, i + 500), force: true }) });
    if (!r.ok) throw new Error("auth " + r.status);
  }
}
module.exports = { PROJECT, BASE, ROOT, b64u, adminToken, authH, J, verifyCaller, fsGet, str, queryEq, usersWhere, idOf, deleteNames, listCollectionIds, listDocs, deleteAuthUsers };
