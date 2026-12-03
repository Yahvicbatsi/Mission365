// Envoi des notifications push (Web Push standard, sans bibliothèque externe).
// Variables d'environnement Netlify (jamais dans un fichier) : FIREBASE_SERVICE_ACCOUNT, VAPID_PUBLIC_KEY, VAPID_PRIVATE_KEY, VAPID_SUBJECT (facultatif).
const crypto = require("crypto");
const A = require("./lib/admin");
const CORS = { "Access-Control-Allow-Origin": "*", "Access-Control-Allow-Headers": "Content-Type, Authorization", "Access-Control-Allow-Methods": "POST, OPTIONS" };
const json = (code, body) => ({ statusCode: code, headers: { "Content-Type": "application/json", ...CORS }, body: JSON.stringify(body) });
const b64u = A.b64u;
const CHUNK = 25;                                              // destinataires traités en parallèle
const BUDGET = Math.max(2000, parseInt(process.env.PUSH_BUDGET_MS || "8000", 10));

/* ----- Web Push : chiffrement RFC 8291 (aes128gcm) + VAPID (RFC 8292) ----- */
function vapidJwt(audience) {
  const pub = Buffer.from(process.env.VAPID_PUBLIC_KEY, "base64url");
  const key = crypto.createPrivateKey({ format: "jwk", key: { kty: "EC", crv: "P-256", d: process.env.VAPID_PRIVATE_KEY, x: b64u(pub.subarray(1, 33)), y: b64u(pub.subarray(33, 65)) } });
  const head = b64u(JSON.stringify({ typ: "JWT", alg: "ES256" }));
  const claim = b64u(JSON.stringify({ aud: audience, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: process.env.VAPID_SUBJECT || "mailto:admin@mission365.app" }));
  return head + "." + claim + "." + b64u(crypto.sign("SHA256", Buffer.from(head + "." + claim), { key, dsaEncoding: "ieee-p1363" }));
}
function encrypt(sub, payload) {
  const uaPub = Buffer.from(sub.keys.p256dh, "base64url"), auth = Buffer.from(sub.keys.auth, "base64url");
  const ecdh = crypto.createECDH("prime256v1"); ecdh.generateKeys();
  const asPub = ecdh.getPublicKey(), secret = ecdh.computeSecret(uaPub), salt = crypto.randomBytes(16);
  const ikm = Buffer.from(crypto.hkdfSync("sha256", secret, auth, Buffer.concat([Buffer.from("WebPush: info\0"), uaPub, asPub]), 32));
  const cek = Buffer.from(crypto.hkdfSync("sha256", ikm, salt, Buffer.from("Content-Encoding: aes128gcm\0"), 16));
  const nonce = Buffer.from(crypto.hkdfSync("sha256", ikm, salt, Buffer.from("Content-Encoding: nonce\0"), 12));
  const c = crypto.createCipheriv("aes-128-gcm", cek, nonce);
  const body = Buffer.concat([c.update(Buffer.concat([Buffer.from(payload), Buffer.from([2])])), c.final(), c.getAuthTag()]);
  const rs = Buffer.alloc(4); rs.writeUInt32BE(4096);
  return Buffer.concat([salt, rs, Buffer.from([asPub.length]), asPub, body]);
}
async function sendOne(sub, payload) {
  const u = new URL(sub.endpoint);
  const r = await fetch(sub.endpoint, { method: "POST", headers: { "Content-Encoding": "aes128gcm", "Content-Type": "application/octet-stream", TTL: "86400", Urgency: "high", Authorization: `vapid t=${vapidJwt(u.origin)}, k=${process.env.VAPID_PUBLIC_KEY}` }, body: encrypt(sub, payload) });
  return r.status;
}
/* Envoie à tous les appareils d'une personne ; retire les abonnements expirés (404/410). Renvoie le nombre d'envois réussis. */
async function sendToUser(uid, payload) {
  const doc = await A.fsGet("pushSubs/" + uid);
  const raw = ((doc && doc.fields && doc.fields.subs && doc.fields.subs.arrayValue && doc.fields.subs.arrayValue.values) || []).map((v) => v.stringValue);
  const keep = []; let sent = 0;
  for (const r of raw) {
    let sub; try { sub = JSON.parse(r); } catch (e) { continue; }
    try { const st = await sendOne(sub, payload); if (st === 404 || st === 410) continue; if (st < 300) sent++; } catch (e) {}
    keep.push(r);
  }
  if (keep.length !== raw.length) {
    await fetch(`${A.BASE}/pushSubs/${uid}?updateMask.fieldPaths=subs`, { method: "PATCH", headers: await A.authH(A.J), body: JSON.stringify({ fields: { subs: { arrayValue: { values: keep.map((k) => ({ stringValue: k })) } } } }) }).catch(() => {});
  }
  return sent;
}

exports.encrypt = encrypt;
exports.sendToUser = sendToUser;
exports.handler = async (event) => {
  if (event.httpMethod === "OPTIONS") return { statusCode: 204, headers: CORS, body: "" };
  /* GET : renvoie la clé PUBLIQUE de push (la clé privée ne quitte jamais le serveur) */
  if (event.httpMethod === "GET") return process.env.VAPID_PUBLIC_KEY ? json(200, { key: process.env.VAPID_PUBLIC_KEY }) : json(501, { error: "config" });
  if (event.httpMethod !== "POST") return json(405, { error: "method" });
  if (!process.env.FIREBASE_SERVICE_ACCOUNT || !process.env.VAPID_PRIVATE_KEY || !process.env.VAPID_PUBLIC_KEY) return json(501, { error: "config" });
  const t0 = Date.now();
  try {
    const callerUid = await A.verifyCaller((event.headers.authorization || event.headers.Authorization || "").replace("Bearer ", ""));
    if (!callerUid) return json(401, { error: "auth" });
    const id = String((JSON.parse(event.body || "{}")).id || "");
    if (!/^[a-z0-9]{6,40}$/.test(id)) return json(400, { error: "id" });
    let n = await A.fsGet("notifs/" + id);
    /* Seule la personne qui a créé la notification peut en déclencher l'envoi. Les règles Firestore ont déjà contrôlé qu'elle y avait droit. */
    if (!n || A.str(n, "from") !== callerUid || (n.fields.pushed && n.fields.pushed.booleanValue)) return json(200, { sent: 0, done: true });

    const to = A.str(n, "to"), group = A.str(n, "group");
    let uids = [];
    if (to) uids = [to];
    else if (group === "platform") uids = await A.usersWhere([["role", "platform_admin"]]);
    else if (group.startsWith("org:")) uids = await A.usersWhere([["orgId", group.slice(4)], ["role", "org_admin"]]);
    else if (group.startsWith("adm:")) uids = await A.usersWhere([["asmId", group.slice(4)], ["role", "asm_admin"]]);
    uids = [...new Set(uids)].filter((u) => u !== callerUid).sort();   // AUCUNE limite : tous les destinataires sont servis

    const payload = JSON.stringify({ title: A.str(n, "title"), body: A.str(n, "body"), tag: A.str(n, "kind"), url: "./" });
    let from = n.fields.pushedUntil ? parseInt(n.fields.pushedUntil.integerValue, 10) : 0, sent = 0, upd = n.updateTime;
    /* Les destinataires sont traités par paquets. Chaque paquet est « réservé » (pushedUntil) AVANT l'envoi, avec un contrôle de version :
       deux appels simultanés ne peuvent pas envoyer deux fois au même paquet. Si le temps manque, on répond done:false et l'appelant relance : on reprend au bon endroit. */
    while (from < uids.length || !(n.fields.pushed && n.fields.pushed.booleanValue)) {
      if (from >= uids.length) {
        const fin = await fetch(`${A.BASE}/notifs/${id}?updateMask.fieldPaths=pushed&updateMask.fieldPaths=pushedUntil&currentDocument.updateTime=${encodeURIComponent(upd)}`, { method: "PATCH", headers: await A.authH(A.J), body: JSON.stringify({ fields: { pushed: { booleanValue: true }, pushedUntil: { integerValue: String(uids.length) } } }) });
        return json(200, { sent, done: fin.ok });
      }
      if (Date.now() - t0 > BUDGET) return json(200, { sent, done: false });
      const to2 = Math.min(from + CHUNK, uids.length);
      const claim = await fetch(`${A.BASE}/notifs/${id}?updateMask.fieldPaths=pushedUntil&currentDocument.updateTime=${encodeURIComponent(upd)}`, { method: "PATCH", headers: await A.authH(A.J), body: JSON.stringify({ fields: { pushedUntil: { integerValue: String(to2) } } }) });
      if (!claim.ok) return json(200, { sent, done: true });          // un autre appel traite déjà cette notification
      upd = (await claim.json()).updateTime;
      const res = await Promise.all(uids.slice(from, to2).map((u) => sendToUser(u, payload).catch(() => 0)));
      sent += res.reduce((a, b) => a + b, 0);
      from = to2;
    }
    return json(200, { sent, done: true });
  } catch (e) {
    return json(500, { error: "server" });
  }
};
