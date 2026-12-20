// لازم لظهور الإشعارات على أندرويد، ولفتح الموقع عند الضغط على الإشعار.
self.addEventListener('notificationclick', event => {
  event.notification.close();
  event.waitUntil(self.clients.matchAll({ type: 'window' }).then(list =>
    list.length ? list[0].focus() : self.clients.openWindow('./')));
});
