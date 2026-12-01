// Suppression SÉCURISÉE et complète d'une église, côté serveur (réservée à l'administrateur de la plateforme).
// Efface : tout l'arbre orgs/<église> (assemblées, contacts, prières, événements, cours, quartiers, fichiers, y compris les « documents fantômes »),
// les codes d'invitation, les comptes (profils Firestore ET comptes Firebase Authentication), leur progression, quota IA, abonnements push,
// les notifications qui les concernent, et les codes d'église consommés par leurs responsables.
// L'opération est REPRISE-FACILE : si le temps imparti est dépassé, la fonction répond {done:false} et on la rappelle (l'application le fait seule).
const A = require("./lib/admin");
const CORS = { "Access-Control-Allow-Origin": "*", "Access-Control-Allow-Headers": "Content-Type, Authorization", "Access-Control-Allow-Methods": "POST, OPTIONS" };
const json = (code, body) => ({ statusCode: code, headers: { "Content-Type": "application/json", ...CORS }, body: JSON.stringify(body) });
const BUDGET = Math.max(2000, parseInt(process.env.DELETE_BUDGET_MS || "8000", 10));

exports.handler = async (event) => {
  if (event.httpMethod === "OPTIONS") return { statusCode: 204, headers: CORS, body: "" };
  if (event.httpMethod !== "POST") return json(405, { error: "method" });
  if (!process.env.FIREBASE_SERVICE_ACCOUNT) return json(501, { error: "config" });
  const t0 = Date.now(), late = () => Date.now() - t0 > BUDGET;
  try {
    const callerUid = await A.verifyCaller((event.headers.authorization || event.headers.Authorization || "").replace("Bearer ", ""));
    if (!callerUid) return json(401, { error: "auth" });
    const body = JSON.parse(event.body || "{}");
    const orgId = String(body.orgId || "");
    if (!/^[A-Za-z0-9_-]{3,128}$/.test(orgId) || body.confirm !== "SUPPRIMER") return json(400, { error: "params" });
    /* Seul un administrateur de la plateforme peut supprimer une église */
    const me = await A.fsGet("users/" + callerUid);
    if (A.str(me, "role") !== "platform_admin") return json(403, { error: "forbidden" });
    const orgName = "projects/" + A.PROJECT + "/databases/(default)/documents/orgs/" + orgId;
    const org = await A.fsGet("orgs/" + orgId);
    const stats = { docs: 0, users: 0, notifs: 0 };

    /* 1. Identifier les assemblées et les comptes AVANT d'effacer quoi que ce soit (nécessaire pour reprendre après une interruption) */
    const asmIds = new Set(), joinCodes = await A.queryEq("joinCodes", [["orgId", orgId]]);
    joinCodes.forEach((d) => asmIds.add(A.str(d, "asmId")));
    for await (const names of A.listDocs(orgName, "assemblies")) names.forEach((n) => asmIds.add(A.idOf(n)));
    /* Garde-fou : un administrateur de la plateforme n'est JAMAIS supprimé, même si son profil portait par erreur un orgId */
    const userDocs = (await A.queryEq("users", [["orgId", orgId]])).filter((d) => A.str(d, "role") !== "platform_admin" && A.idOf(d.name) !== callerUid);
    const uids = userDocs.map((d) => A.idOf(d.name));
    userDocs.forEach((d) => asmIds.add(A.str(d, "asmId")));
    asmIds.delete("");

    /* 2. Arbre complet de l'église (pile : un document est effacé, ses sous-collections sont ensuite parcourues) */
    const stack = [orgName], pend = [];
    const flush = async () => { if (pend.length) { stats.docs += pend.length; await A.deleteNames(pend.splice(0)); } };
    while (stack.length) {
      if (late()) { await flush(); return json(200, { done: false, stats }); }
      const doc = stack.pop();
      for (const cid of await A.listCollectionIds(doc)) {
        for await (const names of A.listDocs(doc, cid)) { for (const n of names) { stack.push(n); pend.push(n); } if (pend.length >= 400) await flush(); }
      }
    }
    await flush();

    /* 3. Codes d'invitation et notifications de groupe (ces groupes ne dépendent que de l'église et de ses assemblées) */
    await A.deleteNames(joinCodes.map((d) => d.name));
    const groupNames = [];
    for (const g of ["org:" + orgId, ...[...asmIds].map((a) => "adm:" + a)]) (await A.queryEq("notifs", [["group", g]])).forEach((d) => groupNames.push(d.name));
    stats.notifs += groupNames.length;
    await A.deleteNames(groupNames);

    /* 4. Comptes, par groupes de 20 : données liées, compte Firebase Authentication, puis profil. Un profil effacé n'est plus à traiter :
          en cas d'interruption, la reprise ne refait que ce qui reste. */
    for (let i = 0; i < uids.length; i += 20) {
      if (late()) return json(200, { done: false, stats });
      const chunk = uids.slice(i, i + 20), names = [];
      await Promise.all(chunk.map(async (u) => {
        for (const [c, f] of [["notifs", "to"], ["notifs", "from"], ["churchCodes", "usedBy"]]) (await A.queryEq(c, [[f, u]])).forEach((d) => names.push(d.name));
      }));
      stats.notifs += names.filter((n) => n.includes("/notifs/")).length;
      await A.deleteNames([...new Set(names)]);
      await A.deleteNames(chunk.flatMap((u) => ["progress", "usage", "pushSubs"].map((c) => `${A.ROOT}/${c}/${u}`)));
      await A.deleteAuthUsers(chunk);
      await A.deleteNames(chunk.map((u) => `${A.ROOT}/users/${u}`));
      stats.users += chunk.length;
    }
    await A.deleteNames([orgName]);

    /* 5. Trace d'audit (lisible seulement avec le compte de service) */
    await fetch(`${A.BASE}/deletionLog?documentId=${orgId}_${Date.now()}`, { method: "POST", headers: await A.authH(A.J), body: JSON.stringify({ fields: {
      orgId: { stringValue: orgId }, name: { stringValue: A.str(org, "name") }, by: { stringValue: callerUid }, at: { integerValue: String(Date.now()) },
      docs: { integerValue: String(stats.docs) }, users: { integerValue: String(stats.users) } } }) }).catch(() => {});
    return json(200, { done: true, stats });
  } catch (e) {
    return json(500, { error: "server" });
  }
};
