// Luôn lấy bản mới từ mạng; mất mạng mới dùng bản đã lưu
const KHO='siba-v1';
self.addEventListener('install',()=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(clients.claim()));
self.addEventListener('fetch',e=>{const u=new URL(e.request.url);
 // bỏ qua địa chỉ ngoài (GitHub API) và file bản vẽ (nặng)
 if(e.request.method!='GET'||u.origin!=location.origin||u.pathname.includes('/data/bv/'))return;
 // file dữ liệu có mã phiên bản ?v=: đã tải rồi thì dùng ngay, đổi phiên bản mới tải lại
 if(u.pathname.includes('/data/')&&u.pathname.endsWith('.bin')&&u.searchParams.has('v')){
  e.respondWith(caches.open('siba-data').then(async c=>{const cu=await c.match(u.href);if(cu)return cu;
   const r=await fetch(e.request);if(r.status==200){const b=r.clone();e.waitUntil(c.delete(u.href,{ignoreSearch:true}).then(()=>c.put(u.href,b)).catch(()=>{}))}return r}));return}
 const khoa=u.origin+u.pathname;
 e.respondWith(fetch(e.request).then(r=>{if(r.status==200){const b=r.clone();e.waitUntil(caches.open(KHO).then(c=>c.put(khoa,b)))}return r})
  .catch(async()=>(await caches.match(khoa))||Response.error()))});
