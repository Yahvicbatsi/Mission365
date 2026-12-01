const CACHE = "mission365-v25";
const SHELL = ["./", "index.html", "app.js", "manifest.json", "icon-192.png", "icon-512.png", "apple-touch-icon.png",
  "tailwind.css", "theme.css", "libs/react.production.min.js", "libs/react-dom.production.min.js",
  "libs/firebase-app-compat.js", "libs/firebase-auth-compat.js", "libs/firebase-firestore-compat.js"];
const BIBLE = "bible/lsg.json";

/* Télécharge une ressource (avec 2 tentatives) et la range dans le cache */
async function store(c, u) {
  for (let i = 0; i < 2; i++) {
    try { await c.add(u); return true; } catch (e) {}
    try { const r = await fetch(u, { mode: "no-cors" }); await c.put(u, r); return true; } catch (e) {}
  }
  return false;
}

self.addEventListener("install", (e) => {
  self.skipWaiting();
  e.waitUntil((async () => {
    const c = await caches.open(CACHE);
    /* Les fichiers de l'application sont indispensables : si l'un manque, l'installation échoue et sera retentée à la visite suivante */
    const res = await Promise.all(SHELL.map((u) => store(c, u)));
    if (res.some((ok) => !ok)) throw new Error("shell");
    await store(c, BIBLE);
  })());
});

self.addEventListener("activate", (e) => e.waitUntil(
  caches.keys().then((ks) => Promise.all(ks.filter((k) => k !== CACHE).map((k) => caches.delete(k)))).then(() => self.clients.claim())
));

async function fromCache(cache, req) {
  return (await cache.match(req, { ignoreSearch: true }))
    || (req.mode === "navigate" ? ((await cache.match("./")) || (await cache.match("index.html"))) : undefined);
}

/* Pages de l'application : réseau d'abord, mais cache immédiat si hors-ligne ou connexion lente */
async function netFirst(req) {
  const cache = await caches.open(CACHE);
  if (self.navigator && navigator.onLine === false) {
    const hit = await fromCache(cache, req);
    if (hit) return hit;
  }
  try {
    const res = await Promise.race([fetch(req), new Promise((_, rej) => setTimeout(rej, 3000))]);
    if (res && res.ok) cache.put(req.mode === "navigate" ? "./" : req, res.clone());
    return res;
  } catch (e) {
    return (await fromCache(cache, req)) || Response.error();
  }
}

/* Bible : cache d'abord */
async function cacheFirst(req) {
  const cache = await caches.open(CACHE);
  const hit = await cache.match(req);
  if (hit) return hit;
  const res = await fetch(req);
  if (res && (res.ok || res.type === "opaque")) cache.put(req, res.clone());
  return res;
}

/* Les échanges avec Firebase ne passent jamais par ce cache */
self.addEventListener("fetch", (e) => {
  const req = e.request;
  if (req.method !== "GET") return;
  const url = new URL(req.url);
  if (url.origin === location.origin) {
    if (url.pathname.includes("/.netlify/")) return;
    e.respondWith(url.pathname.includes("/bible/") || url.pathname.includes("/libs/") ? cacheFirst(req) : netFirst(req));
  }
});

/* ---------- Notifications push ---------- */
self.addEventListener("push", (e) => {
  let d = {};
  try { d = e.data ? e.data.json() : {}; } catch (err) { d = { title: "Mission 365", body: e.data ? e.data.text() : "" }; }
  e.waitUntil(self.registration.showNotification(d.title || "Mission 365", {
    body: d.body || "Vous avez une nouvelle notification.",
    icon: "icon-192.png",
    badge: "icon-192.png",
    tag: d.tag || undefined,
    data: { url: d.url || "./" },
  }));
});

self.addEventListener("notificationclick", (e) => {
  e.notification.close();
  const url = new URL((e.notification.data && e.notification.data.url) || "./", self.location.href).href;
  e.waitUntil(clients.matchAll({ type: "window", includeUncontrolled: true }).then((list) => {
    for (const c of list) { if ("focus" in c) return c.focus(); }
    return clients.openWindow(url);
  }));
});
