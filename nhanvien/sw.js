const STAFF='https://script.google.com/macros/s/AKfycbwA1Gz1kmlseFCXXmFdMSRMkgg9vZwD9XytrJJZlPjmCElU_smhVLhVA61IcWcnWath/exec';
self.addEventListener('install',e=>self.skipWaiting());
self.addEventListener('activate',e=>e.waitUntil(self.clients.claim()));
self.addEventListener('push',e=>{let m={title:'🔔 ĐƠN MỚI - Út Hiền',body:'Có đơn mới trên web'};try{m=Object.assign(m,e.data.json())}catch(x){}
  e.waitUntil(self.registration.showNotification(m.title,{body:m.body,tag:m.tag||String(Date.now()),renotify:true,requireInteraction:true,
    vibrate:[600,200,600,200,600,200,600,200,600],icon:'icon192.png',badge:'icon192.png',data:{url:STAFF}}))});
self.addEventListener('notificationclick',e=>{e.notification.close();e.waitUntil(clients.openWindow(STAFF))});
