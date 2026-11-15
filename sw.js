// GO-6 — this service worker exists only to remove the old one.
//
// Until August 2026 the site installed a service worker that saved the page and then always
// answered from that saved copy ("cache first", cache name garage-v1). Its registration was
// removed from the page on 2026-08-30, but browsers that had already installed it kept it, and
// with it a frozen copy of the page from that day: they never saw another update. (Found for
// real on 2026-11-14: Microsoft sign-in "failed on the website" because the browser was still
// running the August page.)
//
// A browser checks this file for changes whenever a page in its scope is opened. Finding this
// version, it installs it, and this version then deletes every saved copy, removes itself, and
// reloads the open tabs so they get the current page from the network. After that the browser
// has no service worker for this site at all.
//
// Keep this file in place. Deleting it (a 404) leaves old browsers stuck for good.
// There is deliberately no "fetch" handler: nothing is ever answered from a cache again.

self.addEventListener('install', function () {
  self.skipWaiting();
});

self.addEventListener('activate', function (event) {
  event.waitUntil((async function () {
    var names = await caches.keys();
    await Promise.all(names.map(function (n) { return caches.delete(n); }));
    await self.registration.unregister();
    var tabs = await self.clients.matchAll({ type: 'window', includeUncontrolled: true });
    await Promise.all(tabs.map(function (tab) {
      return tab.navigate(tab.url).catch(function () {});
    }));
  })());
});
