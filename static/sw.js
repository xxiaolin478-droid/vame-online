self.addEventListener("install", (event) => {
  self.skipWaiting();
});

self.addEventListener("activate", (event) => {
  event.waitUntil(self.clients.claim());
});

self.addEventListener("push", (event) => {
  let payload = {
    title: "声優カードONLINE",
    body: "新しい通知があります",
    url: "/",
    tag: "va-push-" + Date.now(),
    forceShow: false
  };

  if (event.data) {
    try {
      const parsed = event.data.json();
      if (parsed && typeof parsed === "object") {
        payload = Object.assign(payload, parsed);
      }
    } catch (e) {
      payload.body = event.data.text() || payload.body;
    }
  }

  event.waitUntil(
    self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((clientList) => {
      const hasVisibleFocusedClient = clientList.some(
        (c) => c.focused && c.visibilityState === "visible"
      );
      if (hasVisibleFocusedClient && !payload.forceShow) {
        return;
      }
      const options = {
        body: payload.body,
        icon: (payload.icon && !String(payload.icon).startsWith("data:")) ? payload.icon : "/icon-192.png",
        badge: "/icon-192.png",
        tag: payload.tag || ("va-push-" + Date.now()),
        renotify: true,
        requireInteraction: true,
        vibrate: [200, 100, 200],
        timestamp: Date.now(),
        data: { url: payload.url || "/" }
      };
      return self.registration.showNotification(payload.title || "声優カードONLINE", options);
    })
  );
});

self.addEventListener("notificationclick", (event) => {
  event.notification.close();
  const targetUrl = (event.notification.data && event.notification.data.url) || "/";

  event.waitUntil(
    self.clients.matchAll({ type: "window", includeUncontrolled: true }).then((clientList) => {
      for (const client of clientList) {
        if ("focus" in client) {
          return client.focus();
        }
      }
      if (self.clients.openWindow) {
        return self.clients.openWindow(targetUrl);
      }
    })
  );
});