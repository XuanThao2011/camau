// Luôn lấy bản mới từ mạng; mất mạng mới dùng bản đã lưu
const KHO='siba-v1';
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(clients.claim()));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);
 // bỏ qua địa chỉ ngoài (GitHub API) và file bản vẽ (nặng)
 if(e.request.method!='GET'||u.origin!=location.origin||u.pathname.includes('/data/bv/'))return;
 const khoa=u.origin+u.pathname;
 e.respondWith(fetch(e.request).then(r=>{if(r.status==200){const b=r.clone();e.waitUntil(caches.open(KHO).then(c=>c.put(khoa,b)))}return r})
  .catch(async()=>(await caches.match(khoa))||Response.error()))});
