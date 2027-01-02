/* FRM Roster V2 helper: opens the app instantly from the phone, refreshes it in the background, shows notifications. */
const V = "roster2-2", LIVE = !/\/v2\//.test(self.registration.scope);
const CORE = ["./", "app.css", "app.js", "jszip.min.js", "roster-data.js", "manifest.json", "icon-192.png", "badge-96.png"];
self.addEventListener("install", e => e.waitUntil(caches.open(V).then(c => Promise.all(CORE.map(u => c.add(new Request(u, {cache:"reload"})).catch(() => {})))).then(() => self.skipWaiting())));
// while testing in /v2/ the current app's saved copies are left alone; after the switch they are cleaned up
self.addEventListener("activate", e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== V && (/^roster2-/.test(n) || (LIVE && /^roster-app/.test(n)))).map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener("fetch", e => {
  const r = e.request, u = new URL(r.url); if (r.method !== "GET") return;
  const own = u.origin === location.origin;
  if (!own && u.hostname !== "www.gstatic.com") return;
  if (own && /\.(mp4|xlsx)$|tv\.html$/.test(u.pathname)) return;
  const key = own ? u.origin + (r.mode === "navigate" && !/\.html$/.test(u.pathname) ? new URL("./", self.registration.scope).pathname : u.pathname) : r.url;
  const opt = own ? {cache:"no-cache"} : undefined;
  e.respondWith((async () => {
    const c = await caches.open(V), hit = await c.match(key);
    const net = fetch(r.mode === "navigate" ? r.url : r, opt).then(x => { if (x.ok && !x.redirected) c.put(key, x.clone()); return x; });
    if (/roster-data\.js$/.test(u.pathname)) return net.catch(() => hit || Response.error());
    if (hit) { e.waitUntil(net.catch(() => {})); return hit; }
    return net;
  })());
});
self.addEventListener("push", e => {
  let d = {}; try { const j = e.data.json(); d = j.data || j.notification || j; } catch (x) {}
  e.waitUntil(self.registration.showNotification(d.title || "FRM Roster", {body: d.body || "", icon: "icon-192.png", badge: "badge-96.png", tag: d.tag || "frm-roster", vibrate: [70, 40, 70], dir: "auto", data: {url: d.url || "./#/requests"}}));
});
self.addEventListener("notificationclick", e => {
  e.notification.close(); const url = new URL((e.notification.data || {}).url || "./", self.registration.scope).href;
  e.waitUntil(self.clients.matchAll({type: "window", includeUncontrolled: true}).then(l => { const c = l.find(x => x.url.startsWith(self.registration.scope)); return c ? c.focus().then(w => w && w.navigate ? w.navigate(url) : null) : self.clients.openWindow(url); }));
});
