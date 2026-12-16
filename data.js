export const stores = ['セブンイレブン','ファミリーマート','ローソン'];
export const platforms = ['メルカリ','メルカリShops','ヤフオク','その他'];
export const states = {waiting:'梱包待ち',packed:'梱包済み',done:'発送済み',notified:'フリマサイト発送通知済み',cancelled:'キャンセル'};
export const statuses = ['waiting','packed','done','notified'];
export const isShipped = item => ['done','notified'].includes(item.state);
export const isOpen = item => ['waiting','packed'].includes(item.state);
export const needsQr = item => isOpen(item) && item.qrRequired && !item.qr;
export const unanswered = item => item.messages.some(message => message.kind === 'question' && !item.messages.some(reply => reply.replyTo === message.id));
export const message = (kind, body, replyTo = '') => ({id:crypto.randomUUID(), kind, body, replyTo, at:Date.now(), seen:false});
export function samples(){
  return [
    ['A-1024','BOSS BD-2',0,0,'waiting','宅急便コンパクト','棚 A・上段','元箱を緩衝材で包んでください。'],
    ['A-1031','MXR Analog Chorus',2,1,'waiting','宅急便','棚 A・中段',''],
    ['B-0205','ギターストラップ ブラック',1,2,'waiting','ゆうパケット','',''],
    ['A-0998','BOSS DD-8',0,0,'packed','宅急便コンパクト','棚 B・上段',''],
    ['A-1040','EHX FREEZE',2,1,'waiting','宅急便','棚 A・下段',''],
    ['A-0980','BOSS CS-3',0,2,'done','ゆうパック','','']
  ].map(([code,name,platform,store,state,method,location,instructions], index) => ({
    id:crypto.randomUUID(), code,name,platform:platforms[platform],store:stores[store],
    state,method,location,instructions,qrRequired:true,qr:index===4 ? null : 'demo-qr.svg',created:Date.now()-index,
    messages:index===1 ? [message('question','元箱も一緒に入れる？')] : []
  }));
}
const database = new Promise((resolve,reject) => {
  const request = indexedDB.open('shipping-management-demo',1);
  request.onupgradeneeded = () => request.result.createObjectStore('demo');
  request.onsuccess = () => resolve(request.result);
  request.onerror = () => reject(request.error);
});
export async function load(){
  const db = await database;
  return new Promise((resolve,reject) => {
    const request = db.transaction('demo').objectStore('demo').get('items');
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
export async function save(items){
  const db = await database;
  return new Promise((resolve,reject) => {
    const transaction = db.transaction('demo','readwrite');
    transaction.objectStore('demo').put(items,'items');
    transaction.oncomplete = resolve;
    transaction.onabort = () => reject(transaction.error);
  });
}
