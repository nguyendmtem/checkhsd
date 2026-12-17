const DB_NAME = "highlands-hsd-sw";
const STORE_NAME = "state";

function idbSet(key, val) {
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE_NAME);
      req.onsuccess = () => {
        const tx = req.result.transaction(STORE_NAME, "readwrite");
        tx.objectStore(STORE_NAME).put(val, key);
        tx.oncomplete = () => resolve();
        tx.onerror = () => resolve();
      };
      req.onerror = () => resolve();
    } catch (e) { resolve(); }
  });
}

function idbGet(key) {
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE_NAME);
      req.onsuccess = () => {
        const tx = req.result.transaction(STORE_NAME, "readonly");
        const g = tx.objectStore(STORE_NAME).get(key);
        g.onsuccess = () => resolve(g.result || null);
        g.onerror = () => resolve(null);
      };
      req.onerror = () => resolve(null);
    } catch (e) { resolve(null); }
  });
}

self.addEventListener("install", (e) => {
  self.skipWaiting();
});

self.addEventListener("activate", (e) => {
  e.waitUntil(self.clients.claim());
});

self.addEventListener("message", (e) => {
  const data = e.data || {};
  if (data.type === "SET_SESSION") {
    e.waitUntil(Promise.all([
      idbSet("session", data.session || null),
      data.apiUrl ? idbSet("apiUrl", data.apiUrl) : Promise.resolve()
    ]));
  } else if (data.type === "SHOW_NOTIF") {
    const { title, body, tag } = data;
    e.waitUntil(
      self.registration.showNotification(title || "Highlands Coffee · Check HSD", {
        body: body || "",
        icon: "icon.png",
        badge: "icon.png",
        tag: tag || "highlands-hsd",
        renotify: true,
        requireInteraction: true,
        vibrate: [200, 100, 200, 100, 300]
      })
    );
  }
});

self.addEventListener("notificationclick", (e) => {
  e.notification.close();
  e.waitUntil(
    self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((cs) => {
      for (const c of cs) {
        if ("focus" in c) return c.focus();
      }
      if (self.clients.openWindow) return self.clients.openWindow("./index.html");
    })
  );
});

async function checkExpiryInBackground() {
  const session = await idbGet("session");
  const apiUrl = await idbGet("apiUrl");
  if (!session || !session.token || !apiUrl) return;

  try {
    const action = session.role === "admin" ? "getAdmin" : "getStore";
    const payload = session.role === "admin" ? [session.token] : [session.token, session.code];
    const res = await fetch(apiUrl, {
      method: "POST",
      mode: "cors",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ action, payload: JSON.stringify(payload) })
    });
    const json = await res.json();
    if (!json || !json.success || !json.data) return;

    if (session.role === "admin") {
      const list = json.data.list || [];
      const warnStores = list.filter((x) => x.expired > 0 || x.soon > 0);
      if (warnStores.length > 0) {
        const exp = warnStores.reduce((a, x) => a + x.expired, 0);
        const soon = warnStores.reduce((a, x) => a + x.soon, 0);
        await self.registration.showNotification("Cảnh báo HSD toàn hệ thống (DM)", {
          body: `${warnStores.length} cửa hàng có ${exp} SP quá hạn & ${soon} SP sắp hết hạn.`,
          icon: "icon.png",
          badge: "icon.png",
          tag: `bg-dm-${warnStores.length}-${exp}-${soon}`,
          renotify: true,
          requireInteraction: true,
          vibrate: [200, 100, 200]
        });
      }
    } else {
      const items = json.data.items || [];
      const now = Date.now();
      const due = items.filter((i) => {
        const parts = String(i.exp || "").trim().split(/\s+/);
        const dp = parts[0].split("/");
        if (dp.length !== 3) return false;
        const d = +dp[0], m = +dp[1], y = +dp[2];
        if (parts[1] && parts[1].includes(":")) {
          const [hh, mm] = parts[1].split(":").map(Number);
          return (new Date(y, m - 1, d, hh || 0, mm || 0, 0).getTime() - now) <= 30 * 60000;
        }
        return (new Date(y, m - 1, d, 23, 59, 59).getTime() - now) <= 24 * 3600000;
      });
      if (due.length > 0) {
        const names = due.slice(0, 4).map((i) => `${i.name} (${i.exp})`).join(", ");
        await self.registration.showNotification("⚠ Highlands Coffee · Cảnh báo HSD!", {
          body: `${due.length} sản phẩm sắp hết hạn / quá hạn: ${names}`,
          icon: "icon.png",
          badge: "icon.png",
          tag: `bg-store-${session.code}-${due.length}`,
          renotify: true,
          requireInteraction: true,
          vibrate: [200, 100, 200, 100, 300]
        });
      }
    }
  } catch (e) {}
}

self.addEventListener("periodicsync", (e) => {
  if (e.tag === "hsd-bg-check") {
    e.waitUntil(checkExpiryInBackground());
  }
});
