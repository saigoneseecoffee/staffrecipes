// Service worker tối giản để Chrome cho cài trang tem thành app. Không lưu cache.
self.addEventListener("install",()=>self.skipWaiting());
self.addEventListener("activate",e=>e.waitUntil(self.clients.claim()));
self.addEventListener("fetch",()=>{});
