// Service worker tối giản: cho phép cài ứng dụng ra màn hình chính, hiện thông báo hệ thống
// và số thông báo trên biểu tượng ứng dụng. Không lưu đệm dữ liệu (dữ liệu luôn lấy trực tiếp từ máy chủ).
self.addEventListener('install', () => self.skipWaiting())
self.addEventListener('activate', (e) => e.waitUntil(self.clients.claim()))
self.addEventListener('notificationclick', (e) => {
  e.notification.close()
  e.waitUntil(
    self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then((list) => {
      for (const c of list) {
        if ('focus' in c) { c.postMessage({ nt: 1 }); return c.focus() }
      }
      return self.clients.openWindow('/')
    }),
  )
})
