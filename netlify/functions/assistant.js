// Assistant biblique : la clé API reste ici, côté serveur (variable ANTHROPIC_API_KEY sur Netlify).
const PROJECT = "mission365-a6f64";
const FIREBASE_KEY = process.env.FIREBASE_API_KEY || "AIzaSyBvkWfaDs39p8bN1hVTDE4vvBzfdxOS1Og";
const MODEL = process.env.ANTHROPIC_MODEL || "claude-haiku-5-5";
const LIMIT = Math.max(1, parseInt(process.env.AI_DAILY_LIMIT || "20", 10)); // questions par personne et par fenêtre de 24 h
const BASE = `https://firestore.googleapis.com/v1/projects/${PROJECT}/databases/(default)/documents`;
const ACTIVE = ["org_admin", "asm_admin", "evangelisateur", "discipulateur", "nouveau_converti"];
const SYSTEM = "Tu es l'assistant biblique de l'application Mission 365, utilisée par des églises chrétiennes évangéliques au Congo. Réponds en français, avec bienveillance, simplicité et brièveté (moins de 200 mots). Appuie-toi sur la Bible en citant les références. Pour une situation grave (détresse, violence, santé, deuil profond), encourage à en parler à un responsable de l'église ou à un professionnel. N'invente jamais de verset.";
const json = (code, body) => ({ statusCode: code, headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });

/* Quota par personne : compteur usage/<uid> dans Firestore, lu et écrit avec le jeton de la personne.
   Les règles Firestore l'empêchent de le baisser ou de le remettre à zéro ; deux requêtes simultanées ne peuvent pas passer ensemble. */
async function takeQuota(uid, token) {
  const url = `${BASE}/usage/${uid}`;
  const H = { Authorization: "Bearer " + token, "Content-Type": "application/json" };
  const now = Date.now();
  const g = await fetch(url, { headers: H });
  let doc = null;
  if (g.ok) doc = await g.json();
  else if (g.status !== 404) return { ok: false, code: 500 };
  const resetAt = doc ? Date.parse(doc.fields?.resetAt?.timestampValue || "") || 0 : 0;
  const count = doc ? Number(doc.fields?.count?.integerValue || 0) : 0;
  const fresh = !doc || resetAt <= now;
  if (!fresh && count >= LIMIT) return { ok: false, code: 429, retryMin: Math.max(1, Math.ceil((resetAt - now) / 60000)) };
  const fields = fresh
    ? { count: { integerValue: "1" }, resetAt: { timestampValue: new Date(now + 23.5 * 3600e3).toISOString() } }
    : { count: { integerValue: String(count + 1) }, resetAt: doc.fields.resetAt };
  const cond = doc ? "currentDocument.updateTime=" + encodeURIComponent(doc.updateTime) : "currentDocument.exists=false";
  const p = await fetch(`${url}?updateMask.fieldPaths=count&updateMask.fieldPaths=resetAt&${cond}`, { method: "PATCH", headers: H, body: JSON.stringify({ fields }) });
  if (p.ok) return { ok: true };
  return { ok: false, code: p.status === 400 || p.status === 409 ? 429 : 500, retryMin: 1 };
}

exports.handler = async (event) => {
  if (event.httpMethod !== "POST") return json(405, { error: "method" });
  const token = (event.headers.authorization || event.headers.Authorization || "").replace("Bearer ", "");
  if (!token || !process.env.ANTHROPIC_API_KEY) return json(401, { error: "auth" });
  try {
    // 1) le jeton Firebase est-il valide ?
    const who = await fetch(`https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=${FIREBASE_KEY}`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ idToken: token }) });
    const uid = who.ok && (await who.json()).users?.[0]?.localId;
    if (!uid) return json(401, { error: "token" });
    // 2) membre approuvé d'une église qui existe encore ? (lectures soumises aux règles Firestore)
    const prof = await fetch(`${BASE}/users/${uid}`, { headers: { Authorization: "Bearer " + token } });
    const pf = prof.ok ? (await prof.json()).fields || {} : {};
    if (!ACTIVE.includes(pf.role?.stringValue) || !pf.orgId?.stringValue) return json(403, { error: "role" });
    const org = await fetch(`${BASE}/orgs/${pf.orgId.stringValue}`, { headers: { Authorization: "Bearer " + token } });
    if (!org.ok) return json(403, { error: "org" });
    // 3) question nettoyée et limitée
    const input = JSON.parse(event.body || "{}").messages || [];
    const msgs = input.slice(-10).map((m) => ({ role: m.role === "assistant" ? "assistant" : "user", content: String(m.content || "").slice(0, 800) }));
    while (msgs.length && msgs[0].role !== "user") msgs.shift();
    if (!msgs.length) return json(400, { error: "empty" });
    // 4) quota par personne (avant tout appel payant)
    const q = await takeQuota(uid, token);
    if (!q.ok) return json(q.code, { error: q.code === 429 ? "limit" : "quota", limit: LIMIT, retryMin: q.retryMin });
    const r = await fetch("https://api.anthropic.com/v1/messages", { method: "POST", headers: { "Content-Type": "application/json", "x-api-key": process.env.ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01" }, body: JSON.stringify({ model: MODEL, max_tokens: 500, system: SYSTEM, messages: msgs }) });
    if (!r.ok) return json(502, { error: "api" });
    const data = await r.json();
    return json(200, { reply: (data.content || []).map((c) => c.text || "").join("").trim() });
  } catch (e) { return json(500, { error: "server" }); }
};
