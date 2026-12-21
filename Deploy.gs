const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes'];

function doGet() {
  return HtmlService.createHtmlOutput(Utilities.newBlob(Utilities.base64Decode(APP_HTML)).getDataAsString('UTF-8'))
    .setTitle('発送管理')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

// Run once from the Apps Script editor. A trailing underscore prevents browser RPC calls.
function provision_() {
  return locked_(() => {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('ORDERS_DB')) {
      const book = SpreadsheetApp.create('発送管理｜本番データ');
      book.getSheets()[0].setName('発送依頼').appendRow(['ID','更新番号','依頼データ']);
      book.insertSheet('設定').appendRow([0,'']);
      book.insertSheet('更新履歴').appendRow(['日時','担当','操作']);
      props.setProperty('ORDERS_DB', book.getId());
    }
    if (!props.getProperty('QR_FOLDER')) {
      props.setProperty('QR_FOLDER', DriveApp.createFolder('発送管理｜非公開QR画像').getId());
    }
    ['ADMIN_KEY','WORKER_KEY'].forEach(name => {
      if (!props.getProperty(name)) {
        props.setProperty(name, Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'').slice(0,8));
      }
    });
  });
}
function locked_(action) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw Error('他の更新が処理中です。再試行してください。');
  try { return action(); } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}
function context_(key) {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ORDERS_DB') || !props.getProperty('QR_FOLDER')) throw Error('管理者による初期設定が必要です。');
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('合言葉が正しくありません。');
  const role = key === props.getProperty('ADMIN_KEY') ? 'admin' : key === props.getProperty('WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('合言葉が正しくありません。');
  const book = SpreadsheetApp.openById(props.getProperty('ORDERS_DB'));
  return {role,orders:book.getSheetByName('発送依頼'),settings:book.getSheetByName('設定'),log:book.getSheetByName('更新履歴'),folder:props.getProperty('QR_FOLDER')};
}
function view_(item,revision) {
  return {...item,qr:item.qr ? true : null,qrRevision:item.qrRevision??(item.qr?1:0),stateRevision:item.stateRevision??0,version:revision};
}
function sameField_(a,b) {
  if(a==null||b==null)return (a??'')===(b??'');
  return sameValue_(a,b);
}
function sameValue_(a,b) {
  if(a===b)return true;
  if(Array.isArray(a)||Array.isArray(b)){
    return Array.isArray(a)&&Array.isArray(b)&&a.length===b.length&&a.every((value,index)=>sameValue_(value,b[index]));
  }
  if(!a||!b||typeof a!=='object'||typeof b!=='object')return false;
  const keys=Object.keys(a);
  return keys.length===Object.keys(b).length&&keys.every(key=>Object.prototype.hasOwnProperty.call(b,key)&&sameValue_(a[key],b[key]));
}
function mergeFields_(current,patch,before,fields) {
  if(!patch||!before||Array.isArray(patch)||typeof patch!=='object')throw Error('差分を確認してください。');
  const conflicts=[];
  const merged={...current};
  for(const [field,value] of Object.entries(patch)){
    if(!fields.includes(field)||!Object.prototype.hasOwnProperty.call(before,field))throw Error('更新項目を確認してください。');
    if(!sameField_(current[field],before[field])&&!sameField_(current[field],value))conflicts.push(field);
    merged[field]=value;
  }
  return {merged,conflicts};
}
function rows_(sheet) {
  const count=sheet.getLastRow()-1;
  return count>0 ? sheet.getRange(2,1,count,3).getValues() : [];
}
function find_(sheet,id) {
  const count=sheet.getLastRow()-1;
  if(count<1)return null;
  const hit=sheet.getRange(2,1,count,1).createTextFinder(id).matchEntireCell(true).findNext();
  if(!hit)return null;
  const [,version,json]=sheet.getRange(hit.getRow(),1,1,3).getValues()[0];
  return {row:hit.getRow(),version,item:JSON.parse(json)};
}
function text_(value,size,required) {
  if(typeof value!=='string'||value.length>size||(required&&!value.trim())) throw Error('入力内容を見直してください。');
  return value.trim();
}
function id_(id) {
  if(typeof id!=='string'||!/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(id))throw Error('発送依頼が見つかりません。');
  return id;
}
function settings_(ctx) {
  const [version,json] = ctx.settings.getRange(1,1,1,2).getValues()[0];
  return {version,settings:json ? JSON.parse(json):null};
}
function audit_(ctx,message) {
  try { ctx.log.appendRow([TS(),ctx.role,' '+message]); } catch (error) { console.warn('発送管理の履歴を書き込めませんでした'); }
}
function snapshot(key) {
  const ctx=context_(key);
  return locked_(() => {
    const settings=settings_(ctx);
    const items=rows_(ctx.orders).map(([,version,json])=>view_(JSON.parse(json),version))
      .filter(item=>ctx.role==='admin'||item.state!=='cancelled');
    if(ctx.role!=='admin')return {role:ctx.role,items};
    const end=ctx.log.getLastRow();
    const start=Math.max(2,end-299);
    const log=end>=start?ctx.log.getRange(start,1,end-start+1,3).getValues().reverse().map(([at,role,text])=>({at,text:(role==='admin'?'管理者':'発送担当者')+' · '+text.trim()})):[];
    return {role:ctx.role,items,...settings,log};
  });
}
function settingsUpdate(key,version,input,before) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ設定を変更できます。');
  return locked_(()=>{
    const existing=settings_(ctx);
    if(before){
      const routes=defaultRoutes_();
      const current=existing.settings??{places:[...new Set(routes.map(r=>r.store))],methods:[...new Set(routes.map(r=>r.method))],routes};
      const {merged,conflicts}=mergeFields_(current,input,before,SETTINGS_FIELDS);
      if(conflicts.length)return {conflicts,settings:current,version:existing.version};
      if(SETTINGS_FIELDS.every(field=>sameField_(current[field],merged[field])))return {settings:current,version:existing.version};
      input=merged;
    }else if(existing.version!==version)throw Error('別の端末で設定が更新されました。同期してからやり直してください。');
    const catalog=values=>{
      if(!Array.isArray(values)||values.length>100)throw Error('選択肢は100件まで登録できます。');
      const clean=values.map(v=>text_(v,100,true));
      if(new Set(clean).size!==clean.length)throw Error('選択肢が重複しています。');
      return clean;
    };
    const places=catalog(input.places), methods=catalog(input.methods);
    if(!Array.isArray(input.routes)||input.routes.length>200)throw Error('発送ルールは200件まで登録できます。');
    const routes=input.routes.map(r=>{
      if(!places.includes(r.store)||!methods.includes(r.method)||!['admin','worker','none'].includes(r.qrBy)||typeof r.pack!=='boolean')throw Error('発送ルールを確認してください。');
      return {store:r.store,method:r.method,qrBy:r.qrBy,pack:r.pack};
    });
    if(new Set(routes.map(r=>JSON.stringify([r.store,r.method]))).size!==routes.length)throw Error('発送ルールが重複しています。');
    const updated={places,methods,routes};
    const json=JSON.stringify(updated);
    if(json.length>45000)throw Error('設定内容が上限を超えています。');
    const revision=existing.version+1;
    ctx.settings.getRange(1,1,1,2).setValues([[revision,json]]);
    audit_(ctx,'発送設定を更新');
    return {version:revision,settings:updated};
  });
}
function importInstrumentOrder(key,sourceOrderId,input) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ発送依頼を登録できます。');
  const source=text_(sourceOrderId,100,true);
  const product=text_(input.code,100,true);
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(['instrument',source,product]));
  const h=bytes.slice(0,16).map(b=>(b&255).toString(16).padStart(2,'0')).join('');
  const id=[h.slice(0,8),h.slice(8,12),h.slice(12,16),h.slice(16,20),h.slice(20,32)].join('-');
  return orderUpdate(key,0,{...input,id,state:'waiting'},'instrument');
}
function instrumentRoute(key,input) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ発送依頼を登録できます。');
  const method=text_(input.method??'',100,false);
  const patternName=text_(input.patternName??'',100,false);
  const store=text_(input.store??'',100,false);
  return locked_(()=>shippingRoute_(settings_(ctx).settings?.routes??defaultRoutes_(),{store,method,patternName}));
}
function orderUpdate(key,version,input,operation,before) {
  const ctx=context_(key);
  const id=id_(input.id);
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(operation==='instrument'&&ctx.role!=='admin')throw Error('管理者のみ発送依頼を登録できます。');
    if(operation==='instrument'&&record)return {item:view_(record.item,record.version),existing:true};
    const old=record?.item;
    if(before&&operation==='edit'&&old){
      if(ctx.role!=='admin')throw Error('管理者のみ発送依頼を編集できます。');
      const {merged,conflicts}=mergeFields_(old,input.patch,before,ORDER_FIELDS);
      const routeChanged=merged.store!==old.store||merged.method!==old.method;
      const latest=view_(old,record.version);
      if(routeChanged&&(!sameField_(before.store,old.store)||!sameField_(before.method,old.method)||
          before.state!==old.state||before.stateRevision!==latest.stateRevision||before.qrRevision!==latest.qrRevision))conflicts.push('route');
      if(conflicts.length)return {conflicts,item:latest};
      if(ORDER_FIELDS.every(field=>sameField_(merged[field],old[field])))return latest;
      input=merged;
    }else if(before&&operation==='transition'&&old){
      if(before.state!==old.state||before.stateRevision!==(old.stateRevision??0)||
          before.qrRevision!==(old.qrRevision??(old.qr?1:0))||before.store!==old.store||before.method!==old.method||
          !sameField_(before.flow,old.flow))throw Error('発送状況、発送ルール、またはQR画像が変更されました。最新の表示を確認して操作し直してください。');
    }else if(before||(record?.version??0)!==version){
      throw Error('別の端末でこの依頼が更新されました。同期してからやり直してください。');
    }
    const action=input.state;
    let item;
    if(operation==='edit'||operation==='instrument'){
      if(ctx.role!=='admin')throw Error('管理者のみ発送依頼を登録・編集できます。');
      if(!old&&action!=='waiting')throw Error('初期ステータスを確認してください。');
      const store=text_(input.store,100,true),method=text_(input.method,100,true);
      const changed=!old||store!==old.store||method!==old.method;
      if(changed&&old&&!['waiting','packed'].includes(old.state))throw Error('発送後は発送ルールを変更できません。');
      const config=settings_(ctx).settings;
      const configured=config?config.routes:defaultRoutes_();
      const rule=changed?configured.find(r=>r.store===store&&r.method===method):old.flow;
      if(!rule)throw Error('設定に発送ルールがありません。');
      const photoUrl=text_(input.photoUrl??'',2048,false);
      if(photoUrl&&!/^https?:\/\/[^\s]+$/i.test(photoUrl))throw Error('写真URLを確認してください。');
      item={...old,id,code:text_(input.code,100,true),name:text_(input.name,100,true),platform:text_(input.platform,100,true),
        store,method,patternName:text_(input.patternName??old?.patternName??'',100,false),location:text_(input.location??'',100,false),instructions:text_(input.instructions??'',1000,false),photoUrl,
        flow:{qrBy:rule.qrBy,pack:rule.pack},state:changed?'waiting':old.state,created:old?.created??TS(),qr:changed?null:old.qr,
        qrRevision:(old?.qrRevision??(old?.qr?1:0))+(changed&&old?1:0)};
    }else{
      if(!old||operation!=='transition')throw Error('発送依頼が見つかりません。');
      if(!STATE.includes(action))throw Error('無効なステータスです。');
      const canShip=old.state===(old.flow.pack?'packed':'waiting')&&(old.flow.qrBy==='none'||old.qr);
      const back={packed:'waiting',done:old.flow.pack?'packed':'waiting',notified:'done'};
      const allowed=ctx.role==='worker'
        ? (old.state==='waiting'&&old.flow.pack&&action==='packed')||(canShip&&action==='done')
        : (old.state==='done'&&action==='notified')||back[old.state]===action||(['waiting','packed'].includes(old.state)&&action==='cancelled');
      if(!allowed)throw Error('この操作は現在の状態では実行できません。');
      item={...old,state:action};
    }
    item.stateRevision=(old?.stateRevision??0)+(old&&old.state!==item.state?1:0);
    const result=writeOrder_(ctx,record,item);
    if(old?.qr&&item.qr!==old.qr)trash_(old.qr);
    audit_(ctx,item.code+' · '+(!old?'依頼登録':old.state===action?'依頼編集':old.state+' → '+action));
    return operation==='instrument'?{item:result,existing:false}:result;
  });
}
function defaultRoutes_() {
  return [['セブンイレブン',['宅急便','宅急便コンパクト']],['ファミリーマート',['宅急便','宅急便コンパクト','ゆうパケット']],['ローソン',['ゆうパケット','ゆうパック']],['ポスト投函',['ゆうパケットポスト','ゆうパケットポストmini']]]
    .flatMap(([store,methods])=>methods.map(method=>({store,method,qrBy:store==='ポスト投函'?'worker':'admin',pack:store!=='ポスト投函'})));
}
function writeOrder_(ctx,record,item) {
  const version=(record?.version??0)+1;
  ctx.orders.getRange(record?.row??ctx.orders.getLastRow()+1,1,1,3).setValues([[item.id,version,JSON.stringify(item)]]);
  SpreadsheetApp.flush();
  return view_(item,version);
}
function trash_(id) {
  try { DriveApp.getFileById(id).setTrashed(true); } catch (error) {console.warn('旧QR画像をゴミ箱に移動できませんでした');}
}
function qrUpload(key,id,version,mime,base64,before) {
  const ctx=context_(key);
  id_(id);
  if(!MIME.includes(mime)||typeof base64!=='string'||base64.length>Math.ceil(LIMIT_IMAGE/3)*4)throw Error('5 MB以下のPNG・JPEG・WebPを選んでください。');
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(!record||(!before&&record.version!==version))throw Error('依頼が更新されました。同期してから登録してください。');
    const item=record.item;
    if(item.flow.qrBy!==ctx.role||['notified','cancelled'].includes(item.state))throw Error('このQR画像を更新できません。');
    const latest=view_(item,record.version);
    if(before&&(before.store!==item.store||before.method!==item.method||!sameField_(before.flow,item.flow)))
      throw Error('発送ルールが変更されました。最新の表示を確認して画像を登録し直してください。');
    if(before&&before.qrRevision!==latest.qrRevision)return {conflicts:['qr'],item:latest};
    const bytes=Utilities.base64Decode(base64);
    const b=bytes.map(n=>n&255);
    const valid=mime==='image/png'?b[0]===137&&b[1]===80&&b[2]===78&&b[3]===71
      :mime==='image/jpeg'?b[0]===255&&b[1]===216&&b[2]===255
      :b[0]===82&&b[1]===73&&b[2]===70&&b[3]===70&&b[8]===87&&b[9]===69&&b[10]===66&&b[11]===80;
    if(!valid||bytes.length>LIMIT_IMAGE)throw Error('画像形式が正しくありません。');
    const file=DriveApp.getFolderById(ctx.folder).createFile(Utilities.newBlob(bytes,mime,id+'-'+(record.version+1)));
    let result;
    try {result=writeOrder_(ctx,record,{...item,qr:file.getId(),qrRevision:latest.qrRevision+1});}
    catch(error){trash_(file.getId());throw error;}
    if(item.qr)trash_(item.qr);
    audit_(ctx,item.code+' · QR画像を登録');
    return result;
  });
}
function qrRead(key,id) {
  const ctx=context_(key);
  const record=find_(ctx.orders,id_(id));
  if(!record?.item.qr||(ctx.role==='worker'&&record.item.state==='cancelled'))throw Error('QR画像がありません。');
  const blob=DriveApp.getFileById(record.item.qr).getBlob();
  return {mime:blob.getContentType(),base64:Utilities.base64Encode(blob.getBytes())};
}



const ARTERY_FRAGMENT_LIMIT = 18000;
const ARTERY_MEMO_LIMIT = 1000;

function arteryContext_(key) {
  const ctx = context_(key);
  if (ctx.role !== 'admin') throw Error('管理者のみArteryの発送依頼を取り込めます。');
  if (PropertiesService.getScriptProperties().getProperty('ARTERY_ENABLED') !== 'yes')
    throw Error('この環境ではArtery取り込みが無効です。');
  return ctx;
}

function arteryCount_(value, max, label) {
  if (!Number.isInteger(value) || value < 1 || value > max) throw Error(label+'は1〜'+max+'の整数にしてください。');
  return value;
}

function arteryText_(value, max, required, label) {
  if (typeof value !== 'string' || value.length > max || (required && !value.trim()))
    throw Error(label+'を確認してください（最大'+max+'文字）。');
  return value.trim();
}

function arteryIdentity_(value, label) {
  const text=arteryText_(value,128,true,label);
  if(!/^[A-Za-z0-9_-]+$/.test(text))throw Error(label+'には英数字・ハイフン・アンダースコアを使用してください。');
  return text;
}

function arteryPayload_(fragment) {
  if(typeof fragment!=='string'||fragment.length>ARTERY_FRAGMENT_LIMIT)throw Error('Artery連携URLが長すぎます。エンコード後は'+ARTERY_FRAGMENT_LIMIT+'文字までです。');
  let raw;
  try{raw=JSON.parse(decodeURIComponent(fragment));}catch(error){throw Error('Artery連携URLの形式が正しくありません。');}
  if(!raw||raw.version!==1||raw.source!=='artery'||typeof raw.requiresPackingAssignment!=='boolean')
    throw Error('対応していないArtery連携形式です。');
  if(!Array.isArray(raw.items)||raw.items.length<1||raw.items.length>30)throw Error('Arteryの明細は1〜30行にしてください。');
  const items=raw.items.map((entry,index)=>{
    if(!entry||!Array.isArray(entry.components)||entry.components.length>30)throw Error('明細 '+(index+1)+' の構成SKUを確認してください。');
    const photoUrl=arteryText_(entry.photoUrl??'',2048,false,'写真URL');
    if(photoUrl&&!/^https:\/\/[A-Za-z0-9][A-Za-z0-9.-]*(?::[0-9]+)?(?:[/?#][^\s<>"\\]*)?$/i.test(photoUrl))
      throw Error('写真URLは公開HTTPS形式にしてください。');
    return {
      code:arteryText_(entry.code,100,true,'商品コード'),
      name:arteryText_(entry.name,100,true,'商品名'),
      label:arteryText_(entry.label,180,true,'明細名'),
      salesCode:arteryText_(entry.salesCode,100,true,'販売コード'),
      quantity:arteryCount_(entry.quantity,10000,'明細数量'),
      photoUrl,
      components:entry.components.map(c=>({
        skuCode:arteryText_(c?.skuCode,100,true,'構成SKUコード'),
        name:arteryText_(c?.name,100,true,'構成SKU名'),
        quantity:arteryCount_(c?.quantity,100000,'構成SKU数量')
      }))
    };
  });
  const count=arteryCount_(raw.parcelCount,20,'荷物数');
  if(count>items.reduce((sum,item)=>sum+item.quantity,0))throw Error('商品点数より荷物数が多くなっています。');
  if(count>1&&!raw.requiresPackingAssignment&&(items.length!==1||items[0].quantity!==count))
    throw Error('均等に割り振れる場合は、販売単位1種類の数量と荷物数を一致させてください。');
  return {version:1,source:'artery',sourceOrderId:arteryIdentity_(raw.sourceOrderId,'出荷ID'),
    parcelGroupId:arteryIdentity_(raw.parcelGroupId,'荷物グループID'),parcelCount:count,
    platform:arteryText_(raw.platform,100,true,'販売先'),method:arteryText_(raw.method??'',100,false,'元の発送方法'),
    patternName:arteryText_(raw.patternName??'',100,false,'送料パターン名'),requiresPackingAssignment:raw.requiresPackingAssignment,items};
}

function arteryDigest_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text)
    .map(value=>(value&255).toString(16).padStart(2,'0')).join('');
}
function arteryId_(payload,number) {
  const parcelId=payload.parcelGroupId+':'+number;
  const h=arteryDigest_(JSON.stringify(['artery',payload.sourceOrderId,parcelId])).slice(0,32);
  return [h.slice(0,8),h.slice(8,12),h.slice(12,16),h.slice(16,20),h.slice(20,32)].join('-');
}
function arteryDefaults_(payload) {
  if(payload.parcelCount===1)return [payload.items.map(item=>item.quantity)];
  if(!payload.requiresPackingAssignment)return Array.from({length:payload.parcelCount},()=>[1]);
  return null;
}
function arteryAllocation_(payload,proposed) {
  const grid=arteryDefaults_(payload)??proposed;
  if(!Array.isArray(grid)||grid.length!==payload.parcelCount)throw Error('荷物ごとの数量を入力してください。');
  const totals=payload.items.map(()=>0);
  for(const row of grid){
    if(!Array.isArray(row)||row.length!==totals.length||row.some((n,i)=>!Number.isInteger(n)||n<0||n>payload.items[i].quantity))
      throw Error('荷物ごとの数量は整数で入力してください。');
    if(!row.some(n=>n>0))throw Error('空の荷物があります。すべての荷物に商品を割り振ってください。');
    row.forEach((n,i)=>totals[i]+=n);
  }
  if(totals.some((n,i)=>n!==payload.items[i].quantity))throw Error('荷物に割り振った商品の合計数量が、Arteryの明細と一致しません。');
  return grid;
}
function arteryParcelItems_(payload,row) {
  return payload.items.flatMap((item,i)=>{
    const quantity=row[i];
    if(!quantity)return [];
    const components=item.components.map(component=>{
      const numerator=component.quantity*quantity;
      if(numerator%item.quantity)throw Error('商品「'+item.label+'」は、構成SKUを整数で割り振れません。荷物の割り振りを確認してください。');
      return {...component,quantity:numerator/item.quantity};
    });
    return [{...item,quantity,components}];
  });
}
function arteryRecords_(ctx,payload) {
  const records=rows_(ctx.orders).map(([id,version,json])=>({id,version,item:JSON.parse(json)}))
    .filter(r=>r.item.external?.source==='artery'&&r.item.external.sourceOrderId===payload.sourceOrderId&&r.item.external.parcelGroupId===payload.parcelGroupId);
  const first=records[0]?.item.external;
  if(records.some(r=>r.item.external.fingerprint!==first.fingerprint))throw Error('保存済み荷物の割り振りに不整合があります。');
  return {records,first};
}
function arterySummary_(records) {
  return records.map(r=>({number:r.item.external.number,parcelId:r.item.external.parcelId,id:r.id,name:r.item.name,state:r.item.state}));
}
function shippingRoute_(routes,{store,method,patternName}) {
  const places=routes.filter(r=>!store||r.store===store);
  const methodRoutes=places.filter(r=>method&&(r.store===method||r.method===method));
  const patternRoutes=places.filter(r=>patternName&&r.method===patternName);
  const both=methodRoutes.filter(r=>patternRoutes.includes(r));
  const candidates=methodRoutes.length&&patternRoutes.length?both:methodRoutes.length?methodRoutes:patternRoutes;
  return candidates.length===1?{store:candidates[0].store,method:candidates[0].method}:null;
}
function arteryDraft(key,fragment) {
  const ctx=arteryContext_(key), payload=arteryPayload_(fragment);
  return locked_(()=>{
    const {records,first}=arteryRecords_(ctx,payload);
    const routes=settings_(ctx).settings?.routes??defaultRoutes_();
    return {payload,existing:arterySummary_(records),assignment:first?.assignment??arteryDefaults_(payload),
      changed:!!first&&first.fingerprint!==arteryDigest_(JSON.stringify(payload)),suggestion:shippingRoute_(routes,payload)};
  });
}
function arterySave(key,fragment,submission) {
  const ctx=arteryContext_(key), payload=arteryPayload_(fragment);
  return locked_(()=>{
    const {records,first}=arteryRecords_(ctx,payload);
    const fingerprint=arteryDigest_(JSON.stringify(payload));
    const existing=new Set(records.map(r=>r.item.external.number));
    if(!Array.isArray(submission?.numbers)||!submission.numbers.length||
      submission.numbers.some(n=>!Number.isInteger(n)||n<1||n>payload.parcelCount))
      throw Error('登録する荷物を選んでください。');
    const numbers=[...new Set(submission.numbers)].filter(n=>!existing.has(n));
    if(!numbers.length)return {created:[],existing:arterySummary_(records)};
    if(first&&first.fingerprint!==fingerprint)throw Error('Arteryの明細が初回保存時から変わりました。保存済み依頼はそのままです。残りの荷物は内容を照合してから登録してください。');
    const grid=arteryAllocation_(payload,first?.assignment??submission.assignment);
    const packed=grid.map(row=>arteryParcelItems_(payload,row));
    const route=(settings_(ctx).settings?.routes??defaultRoutes_()).find(r=>r.store===submission.store&&r.method===submission.method);
    if(!route)throw Error('設定に登録済みの発送場所・方法を選択してください。');
    const patternName=arteryText_(submission.patternName??payload.patternName,100,false,'送料パターン名');
    const created=numbers.map(number=>{
      const parts=packed[number-1], representative=parts[0];
      const photoChoices=parts.map(item=>item.photoUrl).filter(Boolean);
      const photoUrl=submission.photos?.[number-1]??'';
      if(photoUrl&&!photoChoices.includes(photoUrl))throw Error('荷物'+number+'の代表写真を選び直してください。');
      const instructions=parts.map(item=>{
        const detail=item.components.map(c=>'  '+c.skuCode+' '+c.name+' '+c.quantity+'点').join('\n');
        return item.label+'｜商品コード '+item.code+'｜販売コード '+item.salesCode+'｜数量 '+item.quantity+(detail?'\n'+detail:'');
      }).join('\n');
      if(instructions.length>ARTERY_MEMO_LIMIT)throw Error('荷物'+number+'の発送メモが'+ARTERY_MEMO_LIMIT+'文字を超えています。内訳は省略せず、登録を中止しました。');
      return {id:arteryId_(payload,number),code:representative.code,name:representative.name,platform:payload.platform,
        store:route.store,method:route.method,patternName,location:'',instructions,photoUrl,flow:{qrBy:route.qrBy,pack:route.pack},
        state:'waiting',created:TS(),qr:null,external:{source:'artery',sourceOrderId:payload.sourceOrderId,parcelGroupId:payload.parcelGroupId,
          number,parcelId:payload.parcelGroupId+':'+number,fingerprint,assignment:grid,items:parts}};
    });
    // Prepare every row before writing. The same lock covers the duplicate lookup and the batch write.
    const values=created.map(item=>[item.id,1,JSON.stringify(item)]);
    if(values.some(row=>row[2].length>45000))throw Error('荷物のデータ容量が上限を超えています。');
    const start=ctx.orders.getLastRow()+1, need=start+values.length-1-ctx.orders.getMaxRows();
    if(need>0)ctx.orders.insertRowsAfter(ctx.orders.getMaxRows(),need);
    ctx.orders.getRange(start,1,values.length,3).setValues(values);
    SpreadsheetApp.flush();
    audit_(ctx,'Artery '+payload.sourceOrderId+' · '+created.length+'件登録');
    return {created:created.map(item=>view_(item,1)),existing:arterySummary_(records)};
  });
}


const APP_HTML = [
  'PCFkb2N0eXBlIGh0bWw+CjxodG1sIGxhbmc9ImphIj48aGVhZD48bWV0YSBjaGFyc2V0PSJ1dGYtOCI+PHRpdGxlPueZuumAgeeuoeeQhjwvdGl0bGU+PGxp',
  'bmsgcmVsPSJpY29uIiBocmVmPSJkYXRhOmltYWdlL3N2Zyt4bWwsJTNDc3ZnIHhtbG5zPSUyN2h0dHA6Ly93d3cudzMub3JnLzIwMDAvc3ZnJTI3IHZpZXdC',
  'b3g9JTI3MCAwIDY0IDY0JTI3JTNFJTNDdGV4dCB5PSUyNzUzJTI3IGZvbnQtc2l6ZT0lMjc1MiUyNyUzRSVGMCU5RiU5MyVBNiUzQy90ZXh0JTNFJTNDL3N2',
  'ZyUzRSI+PHN0eWxlPjpyb290ey0tcHJpbWFyeS1ibHVlOiMxNjU3YTd9LmJyYW5kIHNwYW57Zm9udC1zaXplOjEuMzVyZW19LmNhdGFsb2cgbGl7ZmxleC13',
  'cmFwOndyYXB9LmNhdGFsb2cgbGkgYnV0dG9ue2ZsZXg6bm9uZX0qe2JveC1zaXppbmc6Ym9yZGVyLWJveH1ib2R5e21hcmdpbjowO2JhY2tncm91bmQ6I2Y1',
  'ZjdmYTtjb2xvcjojMTMyNDNhO2ZvbnQ6MTZweC8xLjU1IHN5c3RlbS11aSxzYW5zLXNlcmlmfWhlYWRlcntiYWNrZ3JvdW5kOndoaXRlO2JvcmRlci1ib3R0',
  'b206MXB4IHNvbGlkICNkY2U0ZWF9LmJhcixtYWlue21heC13aWR0aDoxMTIwcHg7bWFyZ2luOmF1dG87cGFkZGluZzoxNHB4IDIwcHh9LmJhciwuaGVhZGlu',
  'ZywubGluZSwuYWN0aW9ucyxuYXYsLmZpbHRlcnMsLnRvb2xze2Rpc3BsYXk6ZmxleDthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjEwcHg7ZmxleC13cmFwOndy',
  'YXB9LmJhciwuaGVhZGluZ3tqdXN0aWZ5LWNvbnRlbnQ6c3BhY2UtYmV0d2Vlbn0uYnJhbmR7Zm9udC13ZWlnaHQ6ODUwO2NvbG9yOiMxMzI0M2E7dGV4dC1k',
  'ZWNvcmF0aW9uOm5vbmU7Zm9udC1zaXplOjEuMjhyZW19LmJyYW5kIHNtYWxsLC5iYWRnZXtiYWNrZ3JvdW5kOiNlOWYxZmE7Ym9yZGVyLXJhZGl1czo5OTlw',
  'eDtwYWRkaW5nOjNweCA5cHg7Zm9udC1zaXplOi44cmVtfS5ub3RpY2V7YmFja2dyb3VuZDojZmZmN2RmO2JvcmRlcjoxcHggc29saWQgI2VhZDlhMztwYWRk',
  'aW5nOjEwcHggMTRweDtib3JkZXItcmFkaXVzOjEwcHg7Zm9udC1zaXplOi44OHJlbX1oMSxoMixwe21hcmdpbjowIDAgMTBweH1oMXtmb250LXNpemU6Y2xh',
  'bXAoMS41NXJlbSw0dncsMnJlbSl9aDJ7Zm9udC1zaXplOjEuMnJlbTtvdmVyZmxvdy13cmFwOmFueXdoZXJlfWJ1dHRvbixpbnB1dCxzZWxlY3QsdGV4dGFy',
  'ZWF7Zm9udDppbmhlcml0fWJ1dHRvbixpbnB1dCxzZWxlY3QsdGV4dGFyZWF7Ym9yZGVyOjFweCBzb2xpZCAjYWFiYWM5O2JvcmRlci1yYWRpdXM6OXB4O2Jh',
  'Y2tncm91bmQ6d2hpdGU7Y29sb3I6aW5oZXJpdDtwYWRkaW5nOjhweCAxMnB4O21pbi1oZWlnaHQ6NDRweH1idXR0b257Y3Vyc29yOnBvaW50ZXI7Zm9udC13',
  'ZWlnaHQ6NzAwfWJ1dHRvbjpob3Zlcntib3JkZXItY29sb3I6dmFyKC0tcHJpbWFyeS1ibHVlKX1idXR0b246Zm9jdXMtdmlzaWJsZSxpbnB1dDpmb2N1cy12',
  'aXNpYmxlLHNlbGVjdDpmb2N1cy12aXNpYmxlLHRleHRhcmVhOmZvY3VzLXZpc2libGV7b3V0bGluZTozcHggc29saWQgIzMwNmJiYTtvdXRsaW5lLW9mZnNl',
  'dDoycHh9YnV0dG9uW2FyaWEtcHJlc3NlZD10cnVlXSwucHJpbWFyeXtjb2xvcjp3aGl0ZTtiYWNrZ3JvdW5kOnZhcigtLXByaW1hcnktYmx1ZSk7Ym9yZGVy',
  'LWNvbG9yOnZhcigtLXByaW1hcnktYmx1ZSl9LmRhbmdlcntjb2xvcjojOWQyMzIzfWJ1dHRvbjpkaXNhYmxlZHtvcGFjaXR5Oi41NTtjdXJzb3I6ZGVmYXVs',
  'dH0uc3RhdHN7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoMywxZnIpO2dhcDo4cHg7bWFyZ2luOjEycHggMH0uc3RhdHMgYnV0',
  'dG9ue3RleHQtYWxpZ246bGVmdDtmb250LXNpemU6Ljg1cmVtO3BhZGRpbmc6OHB4fS5zdGF0cyBzdHJvbmd7ZGlzcGxheTpibG9jaztmb250LXNpemU6MS40',
  'NXJlbX0uZmlsdGVyc3ttYXJnaW46MTJweCAwfS5maWx0ZXJzIGlucHV0e2ZsZXg6MTttaW4td2lkdGg6MTg1cHh9LmNhcmRze2Rpc3BsYXk6Z3JpZDtncmlk',
  'LXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KGF1dG8tZml0LG1pbm1heChtaW4oMTAwJSwzMjVweCksMWZyKSk7Z2FwOjEycHh9LmNhcmQsLmVtcHR5e2JhY2tn',
  'cm91bmQ6d2hpdGU7Ym9yZGVyOjFweCBzb2xpZCAjZGNlNGVhO2JvcmRlci1yYWRpdXM6MTRweDtwYWRkaW5nOjE2cHh9LmNhcmR7bWluLXdpZHRoOjA7b3Zl',
  'cmZsb3ctd3JhcDphbnl3aGVyZX0uc3VidGxle2NvbG9yOiM0NTVjNzM7Zm9udC1zaXplOi44OHJlbX0uYmFkZ2VzLC5hY3Rpb25ze21hcmdpbi10b3A6MTBw',
  'eH0ud2FpdGluZ3tiYWNrZ3JvdW5kOiNmZmYwYzc7Y29sb3I6IzY3NDUwMH0ucGFja2Vke2JhY2tncm91bmQ6I2Q5ZWVmYjtjb2xvcjojMTY0NDY3fS5kb25l',
  'LC5ub3RpZmllZHtiYWNrZ3JvdW5kOiNkOGYxZTc7Y29sb3I6IzA3NTIzZH0uY2FuY2VsbGVke2JhY2tncm91bmQ6I2VjZWZmMztjb2xvcjojNGQ0ZjU1fS5p',
  'bnN0cnVjdGlvbnN7d2hpdGUtc3BhY2U6cHJlLXdyYXA7YmFja2dyb3VuZDojZjJmNmZhO3BhZGRpbmc6OHB4O2JvcmRlci1yYWRpdXM6OHB4O21hcmdpbi10',
  'b3A6OHB4fS50b29sc3ttYXJnaW4tdG9wOjE2cHh9ZGlhbG9ne2JvcmRlcjowO2JvcmRlci1yYWRpdXM6MTVweDtwYWRkaW5nOjE4cHg7d2lkdGg6bWluKDk0',
  'dncsNTQwcHgpO21heC1oZWlnaHQ6OTBkdmg7Y29sb3I6aW5oZXJpdH1kaWFsb2c6OmJhY2tkcm9we2JhY2tncm91bmQ6IzExMjIzOGE4fWRpYWxvZyBpbWd7',
  'ZGlzcGxheTpibG9jazttYXgtd2lkdGg6MTAwJTttYXgtaGVpZ2h0OjYyZHZoO29iamVjdC1maXQ6Y29udGFpbjttYXJnaW46MTBweCBhdXRvfWRpYWxvZyBm',
  'b3Jte2Rpc3BsYXk6Z3JpZDtnYXA6MTBweH1sYWJlbHtkaXNwbGF5OmdyaWQ7Z2FwOjNweDtmb250LXdlaWdodDo2NTB9bGFiZWwgaW5wdXQsbGFiZWwgc2Vs',
  'ZWN0LGxhYmVsIHRleHRhcmVhe3dpZHRoOjEwMCU7Zm9udC13ZWlnaHQ6NDAwfS5jaGVja3tkaXNwbGF5OmZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO2dhcDo4',
  'cHh9LmNoZWNrIGlucHV0e3dpZHRoOjIycHh9LmVudHJ5e2JvcmRlci10b3A6MXB4IHNvbGlkICNkY2U0ZWE7cGFkZGluZzoxMHB4IDA7d2hpdGUtc3BhY2U6',
  'cHJlLXdyYXA7b3ZlcmZsb3ctd3JhcDphbnl3aGVyZX0uZXJyb3J7Y29sb3I6IzlkMjMyM30jc3RhdHVzOm5vdCg6ZW1wdHkpe3Bvc2l0aW9uOmZpeGVkO2Jv',
  'dHRvbToxNHB4O2xlZnQ6NTAlO3RyYW5zZm9ybTp0cmFuc2xhdGVYKC01MCUpO2JhY2tncm91bmQ6IzEzMjQzYTtjb2xvcjp3aGl0ZTtwYWRkaW5nOjEwcHgg',
  'MThweDtib3JkZXItcmFkaXVzOjhweDt3aWR0aDptYXgtY29udGVudDttYXgtd2lkdGg6OTB2dztwb2ludGVyLWV2ZW50czpub25lfUBtZWRpYShtYXgtd2lk',
  'dGg6NjAwcHgpey5iYXIsbWFpbntwYWRkaW5nOjEwcHggMTJweH0uYmFyIG5hdnt3aWR0aDoxMDAlfS5iYXIgbmF2IGJ1dHRvbiwuYWN0aW9ucyBidXR0b257',
  'ZmxleDoxfS5zdGF0cyBidXR0b257Zm9udC1zaXplOi43OHJlbX0uZmlsdGVycyBzZWxlY3R7ZmxleDoxfS5jYXJke3BhZGRpbmc6MTNweH19Ci5waG90b3tm',
  'b250LXNpemU6Ljg3NXJlbTttYXJnaW46LTNweCAwIDhweH0ucGhvdG8gYXtjb2xvcjojMTI1NThjfS5jYXJkIGRldGFpbHMsZGV0YWlscy5jYXJke21hcmdp',
  'bi10b3A6MTJweH1zdW1tYXJ5e21pbi1oZWlnaHQ6MzhweDtjdXJzb3I6cG9pbnRlcjtmb250LXdlaWdodDo3MDB9CgoucGxhY2Vze2Rpc3BsYXk6ZmxleDtm',
  'bGV4LXdyYXA6d3JhcDtnYXA6OHB4O21hcmdpbjoxMnB4IDB9LnBsYWNlcyBidXR0b257ZmxleDpub25lfS5jYXRhbG9ne2xpc3Qtc3R5bGU6bm9uZTtwYWRk',
  'aW5nOjA7bWFyZ2luOjAgMCAxMnB4fS5jYXRhbG9nIGxpe2Rpc3BsYXk6ZmxleDthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjhweDtwYWRkaW5nOjhweCAwO2Jv',
  'cmRlci1ib3R0b206MXB4IHNvbGlkICNkY2U0ZWF9LmNhdGFsb2cgbGkgc3BhbntmbGV4OjE7b3ZlcmZsb3ctd3JhcDphbnl3aGVyZX0uc2V0dGluZ3Mtcm91',
  'dGVze21hcmdpbi10b3A6MTJweH1AbWVkaWEobWF4LXdpZHRoOjc2N3B4KXsuY2FyZHN7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgwLDFmcil9fQoj',
  'Y2FyZHN7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgwLDFmcil9CgpbaGlkZGVuXXtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fSNsb2dpbnttYXgtd2lk',
  'dGg6NDAwcHg7bWFyZ2luOjMwcHggYXV0bztkaXNwbGF5OmdyaWQ7Z2FwOjEycHh9I3NoZWxsIC50b29sYmFye2Rpc3BsYXk6ZmxleDtnYXA6OHB4O2FsaWdu',
  'LWl0ZW1zOmNlbnRlcjtmbGV4LXdyYXA6d3JhcDttYXJnaW4tYm90dG9tOjE4cHh9LnNoYXJlLWxpbmt7ZGlzcGxheTppbmxpbmUtZmxleDthbGlnbi1pdGVt',
  'czpjZW50ZXI7cGFkZGluZzo4cHggMTRweDttaW4taGVpZ2h0OjQ0cHg7YmFja2dyb3VuZDp2YXIoLS1wcmltYXJ5LWJsdWUpO2NvbG9yOndoaXRlO2JvcmRl',
  'ci1yYWRpdXM6OXB4O2ZvbnQtd2VpZ2h0OjcwMDt0ZXh0LWRlY29yYXRpb246bm9uZX1maWVsZHNldHttaW4td2lkdGg6MDtib3JkZXI6MXB4IHNvbGlkICNk',
  'Y2U0ZWE7Ym9yZGVyLXJhZGl1czo5cHg7cGFkZGluZzoxMnB4fWZpZWxkc2V0IGxhYmVse21hcmdpbjo2cHggMH08L3N0eWxlPjwvaGVhZD4KPGJvZHk+PGhl',
  'YWRlcj48ZGl2IGNsYXNzPSJiYXIiPjxzdHJvbmcgY2xhc3M9ImJyYW5kIj48c3BhbiBhcmlhLWhpZGRlbj0idHJ1ZSI+8J+Tpjwvc3Bhbj4g55m66YCB566h',
  '55CGPC9zdHJvbmc+PG5hdiBoaWRkZW4gYXJpYS1sYWJlbD0i55S76Z2i5YiH44KK5pu/44GIIj48YnV0dG9uIGlkPSJhZG1pbiI+566h55CG6ICFPC9idXR0',
  'b24+PGJ1dHRvbiBpZD0id29ya2VyIj7nmbrpgIHmi4XlvZPogIXjg5Pjg6Xjg7w8L2J1dHRvbj48YnV0dG9uIGlkPSJzZXR0aW5ncyI+6Kit5a6aPC9idXR0',
  'b24+PC9uYXY+PC9kaXY+PC9oZWFkZXI+CjxtYWluPjxmb3JtIGlkPSJsb2dpbiIgY2xhc3M9ImNhcmQiPjxoMT7nmbrpgIHnrqHnkIbjgavjg63jgrDjgqTj',
  'g7M8L2gxPjxsYWJlbD7lkIjoqIDokYk8aW5wdXQgbmFtZT0ia2V5IiB0eXBlPSJwYXNzd29yZCIgYXV0b2NvbXBsZXRlPSJjdXJyZW50LXBhc3N3b3JkIiBy',
  'ZXF1aXJlZCBtYXhsZW5ndGg9IjY0Ij48L2xhYmVsPjxidXR0b24gdHlwZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+44Ot44Kw44Kk44OzPC9idXR0b24+',
  'PHAgcm9sZT0iYWxlcnQiIGNsYXNzPSJlcnJvciI+PC9wPjwvZm9ybT4KPHNlY3Rpb24gaWQ9InNoZWxsIiBoaWRkZW4+PGRpdiBjbGFzcz0idG9vbGJhciI+',
  'PHN0cm9uZyBpZD0iYWN0b3IiPjwvc3Ryb25nPjxidXR0b24gaWQ9InN5bmMiPuacgOaWsOOBq+OBmeOCizwvYnV0dG9uPjxidXR0b24gaWQ9ImxvZ291dCI+',
  '44Ot44Kw44Ki44Km44OIPC9idXR0b24+PHNwYW4gaWQ9InN5bmMtc3RhdHVzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9zcGFuPjwv',
  'ZGl2PjxkaXYgaWQ9ImFwcCI+PC9kaXY+PC9zZWN0aW9uPjwvbWFpbj4KPGRpdiBpZD0ic3RhdHVzIiByb2xlPSJzdGF0dXMiPjwvZGl2PjxkaWFsb2cgaWQ9',
  'ImRpYWxvZyIgYXJpYS1sYWJlbGxlZGJ5PSJkaWFsb2ctdGl0bGUiPjwvZGlhbG9nPgo8c2NyaXB0IHR5cGU9Im1vZHVsZSI+Y29uc3Qgc3RvcmVzID0gWyfj',
  'grvjg5bjg7PjgqTjg6zjg5bjg7MnLCfjg5XjgqHjg5/jg6rjg7zjg57jg7zjg4gnLCfjg63jg7zjgr3jg7MnLCfjg53jgrnjg4jmipXlh70nXTsKY29uc3Qg',
  'cGxhdGZvcm1zID0gWyfjg6Hjg6vjgqvjg6onLCfjg6Hjg6vjgqvjg6pTaG9wcycsJ+ODpOODleOCquOCrycsJ+OBneOBruS7liddOwpjb25zdCBzdGF0ZXMg',
  'PSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+aiseWMhea4iOOBvycsZG9uZTon55m66YCB5riI44G/Jyxub3RpZmllZDon44OV44Oq44Oe44K1',
  '44Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBzdGF0dXNlcyA9IFsnd2FpdGluZycsJ3BhY2tl',
  'ZCcsJ2RvbmUnLCdub3RpZmllZCddOwpjb25zdCBpc1NoaXBwZWQgPSBpdGVtID0+IFsnZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7',
  'CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0aW5nJywncGFja2VkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9jdW1lbnQu',
  'cXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBkaWFsb2cgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGljZSA9IGRv',
  'Y3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMnKTsKY29uc3Qgcm9sZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKY29uc3Qgd29ya2Vy',
  'UHJldmlldz0oKT0+YWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nd29ya2VyJzsKY29uc3QgZGF0ZSA9IG5ldyBJbnRsLkRhdGVUaW1lRm9ybWF0KCdqYS1K',
  'UCcse2RhdGVTdHlsZTonc2hvcnQnLHRpbWVTdHlsZTonc2hvcnQnfSk7CmxldCBwZW5kaW5nSW1wb3J0PW51bGw7CmxldCBpdGVtcz1bXSwgcm9sZT0nd29y',
  'a2VyJywgYWNjb3VudD1udWxsLCBrZXk9JycsIHNldHRpbmdzVmVyc2lvbj0wLCByZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZSwgd3JpdGVTZXF1ZW5jZT0wOwps',
  'ZXQgZmlsdGVyID0gcm9sZSA9PT0gJ2FkbWluJyA/ICdhbGwnIDogJ29wZW4nLCBzdG9yZUZpbHRlciA9ICcnLCBxdWVyeSA9ICcnLCBsaW1pdCA9IDI0Owps',
  'ZXQgc2F2aW5nID0gZmFsc2UsIG5vdGljZVRpbWVyOwpjb25zdCBlc2MgPSB2YWx1ZSA9PiBTdHJpbmcodmFsdWUgPz8gJycpLnJlcGxhY2UoL1smPD4iJ10v',
  'ZywgYyA9PiAoeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IGJ0biA9IChh',
  'Y3Rpb24sbGFiZWwsc3R5bGU9JycpID0+IGA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249IiR7YWN0aW9ufSIgY2xhc3M9IiR7c3R5bGV9Ij4k',
  'e2xhYmVsfTwvYnV0dG9uPmA7CmNvbnN0IG9wdGlvbnMgPSAodmFsdWVzLGN1cnJlbnQpID0+IHZhbHVlcy5tYXAoKFt2YWx1ZSxsYWJlbF0pID0+IGA8b3B0',
  'aW9uIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiAke3ZhbHVlPT09Y3VycmVudD8nc2VsZWN0ZWQnOicnfT4ke2VzYyhsYWJlbCl9PC9vcHRpb24+YCkuam9pbign',
  'Jyk7CmNvbnN0IG5vcm1hbGl6ZSA9IHZhbHVlID0+IHZhbHVlLm5vcm1hbGl6ZSgnTkZLQycpLnRvTG93ZXJDYXNlKCk7CmNvbnN0IG5lZWRzUXIgPSBpdGVt',
  'ID0+IGlzT3BlbihpdGVtKSAmJiBpdGVtLmZsb3cucXJCeSAhPT0gJ25vbmUnICYmICFpdGVtLnFyOwpjb25zdCBmaWx0ZXJzID0gewogIGFsbDpbJ+OBmeOB',
  'ueOBpicsICgpID0+IHRydWVdLG9wZW46WyfmnKrnmbrpgIHjgZnjgbnjgaYnLGlzT3Blbl0sCiAgd2FpdGluZzpbc3RhdGVzLndhaXRpbmcsaT0+aS5zdGF0',
  'ZT09PSd3YWl0aW5nJ10scGFja2VkOltzdGF0ZXMucGFja2VkLGk9Pmkuc3RhdGU9PT0ncGFja2VkJ10sCiAgZG9uZTpbc3RhdGVzLmRvbmUsaT0+aS5zdGF0',
  'ZT09PSdkb25lJ10sbm90aWZpZWQ6W3N0YXRlcy5ub3RpZmllZCxpPT5pLnN0YXRlPT09J25vdGlmaWVkJ10sCiAgcXI6WydRUuOCs+ODvOODieacqueZu+mM',
  'sicsbmVlZHNRcl0sCiAgbm90aWZpY2F0aW9uOlsn55m66YCB6YCa55+l5pyq5Yem55CGJyxpPT5pLnN0YXRlPT09J2RvbmUnXSxjYW5jZWxsZWQ6W3N0YXRl',
  'cy5jYW5jZWxsZWQsaT0+aS5zdGF0ZT09PSdjYW5jZWxsZWQnXQp9Owpjb25zdCBwb3N0ID0gaXRlbSA9PiBpdGVtLnN0b3JlID09PSAn44Od44K544OI5oqV',
  '5Ye9JzsKY29uc3Qgc2FmZVVybCA9IHZhbHVlID0+IHsKICB0cnkge2NvbnN0IHVybD1uZXcgVVJMKHZhbHVlKTtyZXR1cm4gWydodHRwOicsJ2h0dHBzOidd',
  'LmluY2x1ZGVzKHVybC5wcm90b2NvbCk/dXJsLmhyZWY6Jyc7fQogIGNhdGNoe3JldHVybiAnJzt9Cn07CmNvbnN0IGJhZGdlcyA9IGl0ZW0gPT4gJzxzcGFu',
  'IGNsYXNzPSJiYWRnZSI+JysoaXRlbS5xcj8nUVLnmbvpjLLmuIjjgb8nOml0ZW0uZmxvdy5xckJ5PT09J25vbmUnPydRUuS4jeimgSc6J1FS5pyq55m76Yyy',
  'IMK3ICcrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0pKyc8L3NwYW4+JzsKY29uc3QgZGVmYXVsdHMgPSAoKSA9PiAoe3BsYWNlczpbLi4uc3RvcmVzXSxtZXRo',
  'b2RzOlsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJywn44KG44GG',
  '44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddLGxvZzpbXX0pOwpjb25zdCBxclJvbGVzPXthZG1pbjon',
  '566h55CG6ICFJyx3b3JrZXI6J+eZuumAgeaLheW9k+iAhScsbm9uZTon55m76Yyy5LiN6KaBJ307CmNvbnN0IGRlZmF1bHRGbG93PXN0b3JlPT5zdG9yZT09',
  'PSfjg53jgrnjg4jmipXlh70nP3txckJ5Oid3b3JrZXInLHBhY2s6ZmFsc2V9OntxckJ5OidhZG1pbicscGFjazp0cnVlfTsKY29uc3Qgd2l0aEZsb3c9aXRl',
  'bT0+KHsuLi5pdGVtLGZsb3c6aXRlbS5mbG93Pz97Li4uZGVmYXVsdEZsb3coaXRlbS5zdG9yZSksLi4uKGl0ZW0ucXJSZXF1aXJlZD09PWZhbHNlJiYhcG9z',
  'dChpdGVtKT97cXJCeTonbm9uZSd9Ont9KX19KTsKY29uc3QgZmxvd0xhYmVsPWZsb3c9PmZsb3cucGFjaz8n5qKx5YyF5riI44G/44KS57WM55SxJzon55u0',
  '5o6l55m66YCB5riI44G/JzsKY29uc3QgZGVmYXVsdFJvdXRlcz0oKT0+WwogIFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJ10sWyfl',
  'roXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnXSxbJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOBhuOD',
  'keODg+OCryddLFsn44KG44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddCl0uZmxhdE1hcCgobWV0',
  'aG9kcyxpbmRleCk9Pm1ldGhvZHMubWFwKG1ldGhvZD0+KHtzdG9yZTpzdG9yZXNbaW5kZXhdLG1ldGhvZCwuLi5kZWZhdWx0RmxvdyhzdG9yZXNbaW5kZXhd',
  'KX0pKSk7CmxldCBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpfTsKZnVuY3Rpb24gY2FyZChpdGVtKXsKICBjb25z',
  'dCBhY3Rpb25zID0gW107CiAgaWYoaXRlbS5mbG93LnFyQnk9PT1yb2xlJiYhWydub3RpZmllZCcsJ2NhbmNlbGxlZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUp',
  'KWFjdGlvbnMucHVzaChidG4oJ3VwbG9hZCcsaXRlbS5xcj8nUVLjgpLlt67jgZfmm7/jgYgnOidRUuOCkueZu+mMsicpKTsKICBpZigocm9sZT09PSdhZG1p',
  'bicmJmlzT3BlbihpdGVtKSl8fChyb2xlPT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0nZG9uZScpKSBhY3Rpb25zLnB1c2goYnRuKCdsaW5lJywnTElOReOB',
  'p+WFseaciScpKTsKICBpZihpdGVtLnFyKSBhY3Rpb25zLnB1c2goYnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xlPT09J3dvcmtlcicmJml0ZW0u',
  'c3RhdGU9PT0ncGFja2VkJz8ncHJpbWFyeSc6JycpKTsKICBpZihyb2xlPT09J3dvcmtlcicpewogICAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRl',
  'bS5mbG93LnBhY2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdwYWNr',
  'ZWQnfHwoIWl0ZW0uZmxvdy5wYWNrJiZpc09wZW4oaXRlbSkpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumA',
  'geWujOS6hu+8iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICB9',
  'ZWxzZSBpZihpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3Rh',
  'dGU9PT0nZG9uZScpIGFjdGlvbnMucHVzaChidG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihp',
  'dGVtLnN0YXRlIT09J3dhaXRpbmcnKSBhY3Rpb25zLnB1c2goYnRuKCd1bmRvJywn54q25oWL44KS5oi744GZJykpOwogICAgaWYoaXNPcGVuKGl0ZW0pKSBh',
  'Y3Rpb25zLnB1c2goYnRuKCdjYW5jZWwnLCfjgq3jg6Pjg7Pjgrvjg6snLCdkYW5nZXInKSk7CiAgfQogIGNvbnN0IGNvbnRyb2xzPXdvcmtlclByZXZpZXco',
  'KT9hY3Rpb25zLm1hcChodG1sPT5odG1sLmluY2x1ZGVzKCdkYXRhLWFjdGlvbj0icXIiJyk/aHRtbDpodG1sLnJlcGxhY2UoJzxidXR0b24nLCc8YnV0dG9u',
  'IGRpc2FibGVkJykpOmFjdGlvbnM7CiAgcmV0dXJuIGA8YXJ0aWNsZSBjbGFzcz0iY2FyZCIgZGF0YS1pZD0iJHtpdGVtLmlkfSI+PGRpdiBjbGFzcz0ibGlu',
  'ZSI+PHNwYW4gY2xhc3M9ImJhZGdlICR7aXRlbS5zdGF0ZX0iPiR7c3RhdGVzW2l0ZW0uc3RhdGVdfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxlIj4ke2Vz',
  'YyhpdGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICAke2l0ZW0uZXh0ZXJuYWw/LnNvdXJjZT09PSdhcnRlcnknP2A8cCBjbGFzcz0ic3VidGxlIj5BcnRlcnkg',
  'JHtlc2MoaXRlbS5leHRlcm5hbC5zb3VyY2VPcmRlcklkKX0gwrcg6I2354mpICR7ZXNjKGl0ZW0uZXh0ZXJuYWwucGFyY2VsSWQpfTwvcD5gOicnfQogIDxo',
  'Mj4ke2VzYyhpdGVtLm5hbWUpfTwvaDI+JHtzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpP2A8cCBjbGFzcz0icGhvdG8iPjxhIGhyZWY9IiR7ZXNjKHNhZmVVcmwo',
  'aXRlbS5waG90b1VybCkpfSIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciI+JHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9',
  'PC9hPjwvcD5gOiIifTxkaXY+JHtlc2MoaXRlbS5zdG9yZSl9IMK3ICR7ZXNjKGl0ZW0ubWV0aG9kKX08L2Rpdj48ZGl2IGNsYXNzPSJzdWJ0bGUiPiR7ZXNj',
  'KGl0ZW0ucGxhdGZvcm0pfSR7aXRlbS5sb2NhdGlvbiA/IGAgwrcg5L+d566h5aC05omAICR7ZXNjKGl0ZW0ubG9jYXRpb24pfWAgOiAnJ308L2Rpdj4KICAk',
  'e2l0ZW0ucGF0dGVybk5hbWUgPyBgPGRpdiBjbGFzcz0ic3VidGxlIj7pgIHmlpnjg5Hjgr/jg7zjg7MgJHtlc2MoaXRlbS5wYXR0ZXJuTmFtZSl9PC9kaXY+',
  'YCA6ICcnfSR7aXRlbS5pbnN0cnVjdGlvbnMgPyBgPHAgY2xhc3M9Imluc3RydWN0aW9ucyI+JHtlc2MoaXRlbS5pbnN0cnVjdGlvbnMpfTwvcD5gIDogJyd9',
  'PGRpdiBjbGFzcz0iYmFkZ2VzIj4ke2JhZGdlcyhpdGVtKX08L2Rpdj48ZGl2IGNsYXNzPSJhY3Rpb25zIj4ke2NvbnRyb2xzLmpvaW4oJycpfTwvZGl2Pjwv',
  'YXJ0aWNsZT5gOwp9CmZ1bmN0aW9uIHZpc2libGVJdGVtcygpe3JldHVybiBpdGVtcy5maWx0ZXIoaXRlbT0+cm9sZT09PSdhZG1pbid8fGl0ZW0uc3RhdGUh',
  'PT0nY2FuY2VsbGVkJyk7fQpmdW5jdGlvbiByZW5kZXIoKXsKICBmb3IoY29uc3QgbmFtZSBvZiByb2xlcyl7CiAgICBjb25zdCB0YWI9ZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignIycrbmFtZSk7CiAgICB0YWIuaGlkZGVuPWFjY291bnQhPT0nYWRtaW4nOwogICAgdGFiLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2Vk',
  'JyxTdHJpbmcocm9sZT09PW5hbWUpKTsKICB9CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FjdG9yJykudGV4dENvbnRlbnQ9d29ya2VyUHJldmlldygp',
  'PyfnmbrpgIHmi4XlvZPogIXjg5Pjg6Xjg7zvvIjplrLopqfjga7jgb/vvIknOmFjY291bnQ9PT0nYWRtaW4nPyfnrqHnkIbogIUnOifnmbrpgIHmi4XlvZPo',
  'gIUnOwogIGlmKHJvbGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygpO3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSByb2xlPT09J2FkbWlu',
  'Jz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRpb24nXTpbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJ107CiAgY29uc3QgZmls',
  'dGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snYWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlmaWVkJywnY2FuY2VsbGVkJ106WydvcGVuJywuLi5j',
  'b3VudGVyS2V5c107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDE+JHtyb2xlPT09J2FkbWluJz8n55m66YCB566h55CGJzon',
  '55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdhZG1pbic/YnRuKCdhZGQnLCfvvIsg55m66YCB5L6d6aC844KS6L+95YqgJywncHJpbWFyeScp',
  'OicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2NvdW50ZXJLZXlzLm1hcChrZXk9PmA8YnV0dG9uIGRhdGEtYWN0aW9uPSJzdGF0IiBkYXRhLWZp',
  'bHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09a2V5fSI+JHtmaWx0ZXJzW2tleV1bMF19PHN0cm9uZz4ke3Zpc2libGVJdGVtcygpLmZp',
  'bHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0cm9uZz48L2J1dHRvbj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJwbGFjZXMi',
  'IHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgiPiR7W1snJywn5YWo55m66YCB5YWIJ10sLi4uWy4uLm5ldyBTZXQoWy4uLnByZWZlcmVuY2Vz',
  'LnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0ubWFwKHY9Plt2LHZdKV0ubWFwKChbdmFsdWUsbGFiZWxdKT0+JzxidXR0b24gZGF0YS1hY3Rp',
  'b249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkrJyIgYXJpYS1wcmVzc2VkPSInKyhzdG9yZUZpbHRlcj09PXZhbHVlKSsnIj4nK2VzYyhsYWJl',
  'bCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImZpbHRlcnMiPjxpbnB1dCBpZD0ic2VhcmNoIiB0eXBlPSJzZWFyY2giIGFy',
  'aWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiBwbGFjZWhvbGRlcj0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHZhbHVl',
  'PSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIgYXJpYS1sYWJlbD0i55m66YCB54q25rOBIj4ke29wdGlvbnMoZmlsdGVyS2V5cy5tYXAoa2V5',
  'PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9zZWxlY3Q+PC9kaXY+CiAgPHAgaWQ9InJlc3VsdHMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2',
  'ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNzPSJjYXJkcyI+PC9kaXY+PGRpdiBpZD0ibW9yZSIgY2xhc3M9InRvb2xzIj48L2Rpdj4KYDsK',
  'ICByZW5kZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRlclNldHRpbmdzKCl7CiAgY29uc3QgYWN0aW9ucz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93bidd',
  'Lm1hcCgoZGlyZWN0aW9uLGluZGV4KT0+ewogICAgY29uc3QgZGlzYWJsZWQ9aSsoaW5kZXg/MTotMSk8MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2Vz',
  'W2tleV0ubGVuZ3RoOwogICAgY29uc3QgbmFtZT1sYWJlbCsn44KSJysoaW5kZXg/J+S4iyc6J+S4iicpKyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0',
  'dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249InNldHRpbmdzLScrZGlyZWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2kr',
  'JyIgYXJpYS1sYWJlbD0iJytlc2MobmFtZSkrJyIgdGl0bGU9IicrZXNjKG5hbWUpKyciJysoZGlzYWJsZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/',
  'J+KGkyc6J+KGkScpKyc8L2J1dHRvbj4nOwogIH0pLmpvaW4oJycpK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9u',
  'KCdkZWxldGUnLGtleSxpLCfliYrpmaQnKTsKICBjb25zdCBuYW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsn',
  'PC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrcHJlZmVyZW5jZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFu',
  'PicrYWN0aW9ucyhrZXksaSx2YWx1ZSkrJzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8',
  'L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLm1hcCgocixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUp',
  'KycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+UVLvvJonK3FyUm9sZXNbci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicr',
  'YWN0aW9ucygncm91dGVzJyxpLHIuc3RvcmUrJ+ODuycrci5tZXRob2QpKyc8L2xpPicpLmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9n',
  'Lm1hcChlPT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNjKGRhdGUuZm9ybWF0KGUuYXQpKSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycp',
  'OwogIGFwcC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gxPjxkaXYgY2xhc3M9ImNhcmRzIj4nK25hbWVzKCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1l',
  'cygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zj',
  'g6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOBqOOBq1FS55m76Yyy5ouF5b2T44Go6YCy44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9w',
  'Pjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0Jywncm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS',
  '6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxzdW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVy',
  'ZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5PicrKGxvZ3N8fCc8cD7mk43kvZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwv',
  'ZGV0YWlscz4nOwp9CmZ1bmN0aW9uIHNldHRpbmdCdXR0b24oYWN0aW9uLGtleSxpbmRleCxsYWJlbCl7CiAgcmV0dXJuICc8YnV0dG9uIGRhdGEtYWN0aW9u',
  'PSJzZXR0aW5ncy0nK2FjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpbmRleCsnIj4nK2xhYmVsKyc8L2J1dHRvbj4nOwp9CmZ1',
  'bmN0aW9uIHVwZGF0ZVNldHRpbmcoYnV0dG9uKXsKICBjb25zdCB7a2V5LGFjdGlvbn09YnV0dG9uLmRhdGFzZXQ7CiAgY29uc3QgYmFzZT1wcmVmZXJlbmNl',
  'czsKICBjb25zdCBpbmRleD1OdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLCBsaXN0PWJhc2Vba2V5XSwgZW50cnk9bGlzdFtpbmRleF07CiAgY29uc3Qg',
  'bGFiZWw9e3BsYWNlczon55m66YCB5aC05omAJyxtZXRob2RzOifnmbrpgIHmlrnms5UnLHJvdXRlczon55m66YCB44Or44O844OrJ31ba2V5XTsKICBjb25z',
  'dCBmaWVsZD1rZXk9PT0ncGxhY2VzJz8nc3RvcmUnOidtZXRob2QnOwogIGNvbnN0IHBlcnNpc3Q9KGNoYW5nZXMsdGV4dCk9PmNvbW1pdChjaGFuZ2VzLHRl',
  'eHQsYmFzZSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLXVwJ3x8YWN0aW9uPT09J3NldHRpbmdzLWRvd24nKXsKICAgIGNvbnN0IHRhcmdldD1pbmRleCso',
  'YWN0aW9uPT09J3NldHRpbmdzLXVwJz8tMToxKTsKICAgIGlmKHRhcmdldDwwfHx0YXJnZXQ+PWxpc3QubGVuZ3RofHwhZW50cnkpcmV0dXJuOwogICAgY29u',
  'c3Qgc29ydGVkPVsuLi5saXN0XTsKICAgIFtzb3J0ZWRbaW5kZXhdLHNvcnRlZFt0YXJnZXRdXT1bc29ydGVkW3RhcmdldF0sc29ydGVkW2luZGV4XV07CiAg',
  'ICByZXR1cm4gcGVyc2lzdCh7W2tleV06c29ydGVkfSxsYWJlbCsn44Gu5Lim44Gz6aCG44KS5aSJ5pu0Jyk7CiAgfQogIGlmKGFjdGlvbj09PSdzZXR0aW5n',
  'cy1kZWxldGUnKXsKICAgIGNvbnN0IHRpdGxlPWtleT09PSdyb3V0ZXMnP2VudHJ5LnN0b3JlKycgwrcgJytlbnRyeS5tZXRob2Q6ZW50cnk7CiAgICBjb25z',
  'dCBjaGFuZ2VzPXtba2V5XTpsaXN0LmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KX07CiAgICBpZihrZXkhPT0ncm91dGVzJyljaGFuZ2VzLnJvdXRlcz1iYXNl',
  'LnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlW2ZpZWxkXSE9PWVudHJ5KTsKICAgIGNvbmZpcm1BY3Rpb24obGFiZWwrJ+OCkuWJiumZpCcsJzxwPicrZXNj',
  'KHRpdGxlKSsnPC9wPjxwPuaWsOimj+S+nemgvOOBrumBuOaKnuiCouOBqOWvvuW/nOODq+ODvOODq+OBi+OCieWkluOBl+OBvuOBmeOAgueZu+mMsua4iOOB',
  'v+OBruS+nemgvOOBq+OBr+S/neWtmOaZguOBruioreWumuOBjOaui+OCiuOBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnjgosnLCgpPT5wZXJzaXN0KGNoYW5n',
  'ZXMsbGFiZWwrJ+OCkuWJiumZpCDigJQgJyt0aXRsZSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByZXBsYWNlPXZhbHVlPT5pbmRleDwwP1suLi5saXN0',
  'LHZhbHVlXTpsaXN0Lm1hcCgodixpKT0+aT09PWluZGV4P3ZhbHVlOnYpOwogIGlmKGtleT09PSdyb3V0ZXMnKXsKICAgIGlmKCFwcmVmZXJlbmNlcy5wbGFj',
  'ZXMubGVuZ3RofHwhcHJlZmVyZW5jZXMubWV0aG9kcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZuumAgeWgtOaJgOOBqOeZuumAgeaWueazleOCkueZ',
  'u+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY3VycmVudD1lbnRyeT8/ZGVmYXVsdEZsb3cocHJlZmVyZW5jZXMucGxhY2VzWzBdKTsK',
  'ICAgIGNvbnN0IGZpZWxkcz1mb3JtRmllbGRzKFtbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxlbnRyeT8uc3RvcmUscHJlZmVyZW5jZXMucGxhY2VzXSxbJ+eZ',
  'uumAgeaWueazlScsJ21ldGhvZCcsZW50cnk/Lm1ldGhvZCxwcmVmZXJlbmNlcy5tZXRob2RzXV0pOwogICAgc2hvdyhlbnRyeT8n55m66YCB44Or44O844Or',
  '44KS5aSJ5pu0Jzon55m66YCB44Or44O844Or44KS6L+95YqgJywnPGZvcm0+JytmaWVsZHMrJzxsYWJlbD5RUueZu+mMsuaLheW9kzxzZWxlY3QgbmFtZT0i',
  'cXJCeSI+JytvcHRpb25zKE9iamVjdC5lbnRyaWVzKHFyUm9sZXMpLGN1cnJlbnQucXJCeSkrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPuOCueODhuODvOOC',
  'v+OCueOBrumAsuOBv+aWuTxzZWxlY3QgbmFtZT0icGFjayI+JytvcHRpb25zKFtbJ3llcycsJ+aiseWMheW+heOBoSDihpIg5qKx5YyF5riI44G/IOKGkiDn',
  'mbrpgIHmuIjjgb8nXSxbJ25vJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb8nXV0sY3VycmVudC5wYWNrPyd5ZXMnOidubycpKyc8L3NlbGVjdD48',
  'L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogICAgaGFuZGxlRm9y',
  'bShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgICAgaWYobGlzdC5zb21lKChy',
  'LGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhvZCkpdGhyb3cgRXJyb3IoJ+OBk+OBrue1hOOB',
  'v+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25zdCByb3V0ZT17Li4udmFsdWVzLHBhY2s6dmFs',
  'dWVzLnBhY2s9PT0neWVzJ307CiAgICAgIHJldHVybiBwZXJzaXN0KHtyb3V0ZXM6cmVwbGFjZShyb3V0ZSl9LCfnmbrpgIHjg6vjg7zjg6vjgpLkv53lrZgg',
  '4oCUICcrcm91dGUuc3RvcmUrJyDCtyAnK3JvdXRlLm1ldGhvZCk7CiAgICB9KTsKICAgIHJldHVybjsKICB9CiAgc2hvdyhsYWJlbCsoZW50cnk/J+OCkuWk',
  'ieabtCc6J+OCkui/veWKoCcpLCc8Zm9ybT48bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InZhbHVlIiB2YWx1ZT0iJytlc2MoZW50cnkpKyciIHJlcXVp',
  'cmVkIG1heGxlbmd0aD0iMTAwIj48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9m',
  'b3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgY29uc3QgdmFsdWU9Zm9ybS5lbGVtZW50cy52YWx1ZS52YWx1ZS50cmltKCk7CiAgICBpZighdmFs',
  'dWV8fGxpc3Quc29tZSgodixpKT0+aSE9PWluZGV4JiZ2PT09dmFsdWUpKXRocm93IEVycm9yKCfmnKrnmbvpjLLjga7lkI3np7DjgpLlhaXlipvjgZfjgabj',
  'gY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IHJvdXRlcz1lbnRyeT9iYXNlLnJvdXRlcy5tYXAocj0+cltmaWVsZF09PT1lbnRyeT97Li4ucixbZmllbGRd',
  'OnZhbHVlfTpyKTpiYXNlLnJvdXRlczsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVsKyfjgpLkv53lrZgg',
  '4oCUICcrdmFsdWUpOwogIH0pOwp9CgpmdW5jdGlvbiByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwog',
  'IGNvbnN0IGZvdW5kID0gdmlzaWJsZUl0ZW1zKCkuZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVG',
  'aWx0ZXI9PT1pdGVtLnN0b3JlKSYmbm9ybWFsaXplKGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKTsKICBkb2N1bWVudC5xdWVy',
  'eVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNjYXJkcycp',
  'LmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGltaXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLlvZPjgZnjgovllYbl',
  'k4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZvdW5kLmxlbmd0aD5s',
  'aW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOihqOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcnOwp9CmZ1bmN0aW9u',
  'IGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGlt',
  'ZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDApOwp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5v',
  'cGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Ns',
  'b3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNsYXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hv',
  'd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7cmV0dXJuIGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4k',
  'e2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZvcm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUs',
  'Y2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2VzP2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxz',
  'XSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIke25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhv',
  'dG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywnbWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpv',
  'aW4oJycpO30KY29uc3QgY29uZmlndXJlZFBsYWNlcz0oKT0+cHJlZmVyZW5jZXMucGxhY2VzLmZpbHRlcihzdG9yZT0+cHJlZmVyZW5jZXMucm91dGVzLnNv',
  'bWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUpKTsKY29uc3QgY29uZmlndXJlZE1ldGhvZHM9c3RvcmU9PnByZWZlcmVuY2VzLm1ldGhvZHMuZmlsdGVy',
  'KG1ldGhvZD0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUmJnJvdXRlLm1ldGhvZD09PW1ldGhvZCkpOwpmdW5j',
  'dGlvbiBlZGl0KGl0ZW0sZHJhZnQsc3VnZ2VzdGlvbil7CiAgY29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVmZXJlbmNlcy5yb3V0',
  'ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3lrprjgafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBj',
  'b25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLmNvbmZpZ3VyZWRQbGFjZXMoKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBj',
  'b25zdCBzdWdnZXN0ZWQ9c3VnZ2VzdGlvbj8uc3RvcmU7CiAgc2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbj',
  'gYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHkvp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7l',
  'h7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJZCl9JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQu',
  'bWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMoW1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1l',
  'XSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9wbGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oeC5wbGF0Zm9y',
  'bT9beC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVkP1sn',
  'JywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7',
  'u+aEj++8iScsJ3BhdHRlcm5OYW1lJyx4LnBhdHRlcm5OYW1lXSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJs',
  'XSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0',
  'bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJPHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiBy',
  'b3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+',
  '5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25z',
  'dCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhvZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVl',
  'PT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1w',
  'bGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNvbnN0IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFs',
  'b2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93',
  'TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZh',
  'bHVlKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxlbmd0aCE9PTEpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3RvcmU9PT1wbGFj',
  'ZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRob2QpOwogICAgY29uc3Qgc2VsZWN0ZWQ9aXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhv',
  'ZDpzdWdnZXN0ZWQ9PT1wbGFjZS52YWx1ZT9zdWdnZXN0aW9uPy5tZXRob2Q6dW5kZWZpbmVkOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5u',
  'ZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0pLHNlbGVjdGVkKTsKICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdj',
  'aGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhvZC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVtJiYhaXNPcGVuKGl0',
  'ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhvZC5kaXNhYmxlZD10cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3Jt',
  'PT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1ZV0pPT5ba2V5LHZh',
  'bHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9yZT1wbGFjZS52YWx1ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlmKCF2YWx1ZXMuY29k',
  'ZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3JlfHwhdmFsdWVzLm1ldGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB5ZCN44O755m66YCB',
  '5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYoIWZsb3cpdGhyb3cg',
  'RXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOCj+OBm+OBrueZuumAgeODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAg',
  'dmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBhY2s6Zmxvdy5wYWNrfTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwodmFsdWVzLnBob3Rv',
  'VXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44GvIGh0dHA6Ly8g44G+44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOBleOBhOOAgicpOwog',
  'ICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihpdGVtLnN0b3JlIT09dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5tZXRob2QpOwogICAg',
  'Y29uc3QgbmV4dD1pdGVtID8gey4uLml0ZW0sLi4udmFsdWVzLHFyOmNoYW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdlZFJvdXRlJiZpdGVt',
  'LnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0ZW0uc3RhdGV9IDogey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNyZWF0ZWQ6RGF0ZS5u',
  'b3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07CiAgICBpZihkcmFmdCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntjb25zdCByZXN1bHQ9',
  'YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9yZGVyJyxkcmFmdC5zb3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0ZW0ocmVzdWx0Lml0',
  'ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjjgb/jga7nmbrpgIHkvp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajnrqHnkIbjga7nmbrp',
  'gIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8nKTsKICAgICAgfSk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29vZ2xlLnNjcmlwdC5o',
  'aXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICB9ZWxzZSBpZihpdGVtKWF3YWl0IHNhdmVFZGl0KGl0ZW0sdmFsdWVzKTsKICAgIGVsc2UgYXdhaXQg',
  'cHV0KG5leHQsJ+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OBvuOBl+OBnycsJ2VkaXQnKTsKICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0',
  'ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQogIH0pOwp9CmZ1bmN0aW9uIGhhbmRsZUZvcm0oaGFuZGxlcil7CiAgY29uc3QgZm9ybT1kaWFs',
  'b2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogICAgZXZlbnQucHJldmVu',
  'dERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAgICBjb25zdCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT1zdWJtaXRd',
  'Jyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0nJzsKICAgIHRyeXth',
  'd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7CiAgICAgIGNvbnN0IG1lc3NhZ2U9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOBq+WkseaVl+OBl+OB',
  'vuOBl+OBn+OAgic7CiAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1tZXNzYWdlOwogICAg',
  'ICBlbHNlIGZsYXNoKG1lc3NhZ2UpOwogICAgfQogICAgZmluYWxseXtzdWJtaXQuZGlzYWJsZWQ9ZmFsc2U7fQogIH0pOwp9CmZ1bmN0aW9uIGNhbGwobWV0',
  'aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICBnb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hh',
  'bmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5kbGVyKGVycm9yPT5yZWplY3QoRXJyb3IoZXJyb3IubWVzc2FnZXx8J+mAmuS/oeOBq+WkseaVl+OBl+OB',
  'vuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4uYXJncyk7CiAgfSk7Cn0KZnVuY3Rpb24gZGlkU2F2ZSh0ZXh0KXsKICBpZihkaWFsb2cub3BlbilkaWFs',
  'b2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFzaCh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGluZyh0YXNrKXsKICBzYXZpbmc9dHJ1ZTt3cml0',
  'ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2soKTt9ZmluYWxseXtzYXZpbmc9ZmFsc2U7fQp9CmNvbnN0IGZpZWxkTGFiZWxzPXtjb2RlOifllYblk4FJ',
  'RCcsbmFtZTon5ZWG5ZOB5ZCNJyxwbGF0Zm9ybTon6LKp5aOy5YWIJyxzdG9yZTon55m66YCB5aC05omAJyxtZXRob2Q6J+eZuumAgeaWueazlScsCiAgcGF0',
  'dGVybk5hbWU6J+mAgeaWmeODkeOCv+ODvOODsycsbG9jYXRpb246J+S/neeuoeWgtOaJgCcsaW5zdHJ1Y3Rpb25zOifnmbrpgIHjg6Hjg6InLHBob3RvVXJs',
  'OifllYblk4HlhpnnnJ9VUkwnLHJvdXRlOifnmbrpgIHjg6vjg7zjg6vjg7vjgrnjg4bjg7zjgr/jgrnjg7tRUueUu+WDjycsCiAgcGxhY2VzOifnmbrpgIHl',
  'oLTmiYDkuIDopqcnLG1ldGhvZHM6J+eZuumAgeaWueazleS4gOimpycscm91dGVzOifnmbrpgIHjg6vjg7zjg6vkuIDopqcnLHFyOidRUueUu+WDjyd9Owpm',
  'dW5jdGlvbiBjb25mbGljdENob2ljZXMoZmllbGRzLGxhdGVzdCxtaW5lKXsKICBjb25zdCBzZWN0aW9uPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ3NlY3Rp',
  'b24nKTsKICBjb25zdCBkZXNjcmliZT12YWx1ZT0+dmFsdWU9PW51bGx8fHZhbHVlPT09Jyc/J++8iOepuuashO+8iSc6QXJyYXkuaXNBcnJheSh2YWx1ZSkK',
  'ICAgID92YWx1ZS5tYXAocm93PT50eXBlb2Ygcm93PT09J29iamVjdCc/cm93LnN0b3JlKycgLyAnK3Jvdy5tZXRob2QrJyAvICcrcXJSb2xlc1tyb3cucXJC',
  'eV0rJyAvICcrZmxvd0xhYmVsKHJvdyk6cm93KS5qb2luKCfjgIEnKQogICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5lckhUTUw9JzxoMz7liKXj',
  'ga7nq6/mnKvjgafmm7TmlrDjgZXjgozjgb7jgZfjgZ88L2gzPjxwPumgheebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOCk+OBp+OBj+OBoOOBleOB',
  'hOOAgjwvcD4nCiAgICArZmllbGRzLm1hcChmaWVsZD0+JzxsYWJlbD4nK2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxlY3Q+PG9wdGlvbiB2YWx1',
  'ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLmrovjgZk8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLpgannlKg8L29wdGlvbj48',
  'L3NlbGVjdD48L2xhYmVsPicKICAgICAgKyhmaWVsZD09PSdyb3V0ZSc/JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumAgeODq+ODvOODq+OCkumB',
  'qeeUqOOBmeOCi+OBqOaiseWMheW+heOBoeOBq+aIu+OCiuOAgeeZu+mMsua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CCPC9wPicKICAgICAgICA6',
  'ZmllbGQ9PT0ncXInPyc8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDjga5RUueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WDj+OBruOBqeOBoeOCieOC',
  'kuaui+OBmeOBi+mBuOaKnuOBl+OBvuOBmeOAgjwvcD4nCiAgICAgICAgOic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2VzYyhkZXNjcmliZShsYXRl',
  'c3RbZmllbGRdKSkrJzxicj7oh6rliIbvvJonK2VzYyhkZXNjcmliZShtaW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAgICArJzxidXR0b24gY2xh',
  'c3M9InByaW1hcnkiIHR5cGU9ImJ1dHRvbiI+6YG45oqe44KS6YGp55SoPC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykuYmVm',
  'b3JlKHNlY3Rpb24pOwogIHNlY3Rpb24ucXVlcnlTZWxlY3Rvcignc2VsZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21pc2UocmVzb2x2ZT0+ewog',
  'ICAgY29uc3QgZGlzbWlzc2VkPSgpPT57c2VjdGlvbi5yZW1vdmUoKTtyZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xv',
  'c2UnLGRpc21pc3NlZCx7b25jZTp0cnVlfSk7CiAgICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9PnsKICAgICAgY29uc3Qg',
  'Y2hvaWNlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLnNlY3Rpb24ucXVlcnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2VsZWN0LGluZGV4KT0+W2Zp',
  'ZWxkc1tpbmRleF0sc2VsZWN0LnZhbHVlXSkpOwogICAgICBkaWFsb2cucmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCk7CiAgICAgIHNl',
  'Y3Rpb24ucmVtb3ZlKCk7CiAgICAgIHJlc29sdmUoY2hvaWNlcyk7CiAgICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9KGJhc2UsdmFsdWVzKT0+',
  'T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5lbnRyaWVzKHZhbHVlcykuZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJpbmdpZnkoYmFzZVtmaWVs',
  'ZF0/PycnKSE9PUpTT04uc3RyaW5naWZ5KHZhbHVlPz8nJykpKTsKYXN5bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKXsKICBjb25zdCBw',
  'YXRjaD1jaGFuZ2VkRmllbGRzKGJhc2UsY2hhbmdlcyk7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9yZT1PYmplY3QuZnJvbUVu',
  'dHJpZXMoT2JqZWN0LmtleXMocGF0Y2gpLm1hcChmaWVsZD0+W2ZpZWxkLGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJl',
  'c3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNvbmZs',
  'aWN0cyl7CiAgICAgICAgc2V0dGluZ3NWZXJzaW9uPXJlc3BvbnNlLnZlcnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4uLnJl',
  'c3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlkU2F2ZShPYmplY3Qua2V5',
  'cyhwYXRjaCkubGVuZ3RoP3RleHQ6J+acgOaWsOOBruioreWumuOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAg',
  'ICBpZighZGlhbG9nLm9wZW4pc2hvdygn6Kit5a6a44Gu56u25ZCI44KS6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RD',
  'aG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNwb25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNv',
  'bnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRd',
  'OwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gc2F2',
  'ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtmbG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhpdGVtLGVk',
  'aXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVtfTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3Qg',
  'cmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9yZSk7CiAgICAgIGlm',
  'KCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n55m66YCB5L6d6aC8',
  '44KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAg',
  'ICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25mbGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRlcihmaWVsZD0+Zmll',
  'bGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2QnKTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9p',
  'Y2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgZmllbGRz',
  'KXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScpewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUgcGF0Y2guc3RvcmU7',
  'ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAgICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9ZWRpdGFibGUubWV0',
  'aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1lIG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdxclJldmlzaW9uJ10p',
  'YmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFtZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRl',
  'bGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAgICAgfQogICAgfQog',
  'IH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQpXS5z',
  'b3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0aW9u',
  'PSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9wZXJhdGlvbj09PSd0cmFuc2l0aW9uJyl7CiAgICB0cnl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5j',
  'KCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxzdGF0ZTppdGVtLnN0YXRlfSxvcGVyYXRp',
  'b24sYmVmb3JlKSx0ZXh0KSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihlcnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzjgZfnm7TjgZfjgabj',
  'gY/jgaDjgZXjgYQnKSl7CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVlKTsKICAgICAgfQog',
  'ICAgICB0aHJvdyBlcnJvcjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVyVXBkYXRl',
  'JyxpdGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9cm9sZT09',
  'PSdhZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUsaXRlbS5z',
  'dG9yZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtm',
  'eWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4oJ1xuJyk7',
  'CiAgY29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F44Gn5YWx',
  '5pyJJywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRleHRhcmVh',
  'IHJvd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNoYXJlLWxp',
  'bmsiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+JytidG4o',
  'J2NvcHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4dGFyZWEn',
  'KTsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMoKT0+ewog',
  'ICAgZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZpZ2F0b3Iu',
  'Y2xpcGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9nLnF1ZXJ5',
  'U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafjgrPjg5Tj',
  'g7zjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7CiAgc2hv',
  'dyh0aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0dG9uPjwv',
  'Zm9ybT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dvcmtlcic/',
  'J+euoeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0ZW0pfTxm',
  'b3JtPjxsYWJlbD5RUueUu+WDj++8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOBvuOBp++8iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFnZSIgYWNj',
  'ZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1p',
  'dCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmlsZT1mb3Jt',
  'LmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMo',
  'ZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C5Lul5LiL44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLpgbjjgpPj',
  'gafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQgY3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3NlKCk7fQog',
  'ICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OBp+OBl+OBn+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOB',
  'leOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNvbHZlLHJl',
  'amVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsKICAgICAgICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0cmluZyhy',
  'ZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25lcnJvcj0oKT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3jgb/ovrzj',
  'goHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRBc0RhdGFVUkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBsZXQgYmVmb3Jl',
  'PWl0ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZlcnNpb24s',
  'ZmlsZS50eXBlLGJhc2U2NCxiZWZvcmUpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53l',
  'rZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7',
  'fSk7CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn',
  '5pyA5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVz',
  'dWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZuumAgeeU',
  'qFFS44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAgY29uc3Qg',
  'aGVhZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclJlYWQn',
  'LGl0ZW0uaWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdpbWFnZS9q',
  'cGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK44G+44Gb',
  '44KT44CCJyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+ODvOODiSc7',
  'CiAgICBpbWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xl',
  'PXN0YXR1c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVlcnlTZWxl',
  'Y3RvcignW3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNz',
  'YWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb249',
  'Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2aW5nKWV2',
  'ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF5a6M5LqG',
  '44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3RpZnk6Wydu',
  'b3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZuumAgeS+',
  'nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAgY29uc3Qg',
  'YnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBuYW1lPWJ1',
  'dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8uZGF0YXNl',
  'dC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlTZWxlY3Rv',
  'cihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVyQ2FyZHMo',
  'KTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAgZm9yKGNv',
  'bnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3Nl',
  'ZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0dGluZ3Mt',
  'Jykpe2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRpdCgpO3JldHVybjt9CiAgaWYoIWl0ZW0pcmV0',
  'dXJuOwogIGlmKHdvcmtlclByZXZpZXcoKSYmbmFtZSE9PSdxcicpcmV0dXJuOwogIGlmKG5hbWU9PT0nZWRpdCcpe2VkaXQoaXRlbSk7cmV0dXJuO30KICBp',
  'ZihuYW1lPT09J3FyJyl7aW1hZ2UoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J2xpbmUnKXtzaGFyZUxpbmUoaXRlbSk7cmV0dXJuO30KICBpZihuYW1l',
  'PT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1bmRvJyl7CiAgICBjb25zdCBw',
  'cmV2aW91cz0haXRlbS5mbG93LnBhY2smJml0ZW0uc3RhdGU9PT0nZG9uZSc/J3dhaXRpbmcnOnN0YXR1c2VzW3N0YXR1c2VzLmluZGV4T2YoaXRlbS5zdGF0',
  'ZSktMV07CiAgICBpZihwcmV2aW91cyljb25maXJtQWN0aW9uKCfnirbmhYvjgpLmiLvjgZknLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOAjCR7c3RhdGVzW3By',
  'ZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn54q25oWL44KS5oi744GZJywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3VzfSwn54q2',
  '5oWL44KS5oi744GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSkpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0',
  'ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1',
  'cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09J3BhY2snKXthd2FpdCBwdXQoey4uLml0ZW0s',
  'c3RhdGU6bmV4dH0sJ+aiseWMhea4iOOBv+OBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0ZW0pO3JldHVybjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9',
  'PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0',
  'KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7llYblk4Hjga7nmbrpgIHjga/lrozk',
  'uobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+44GZ44GL77yfJzsKICBjb25maXJtQWN0',
  'aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVz',
  'W25leHRdfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBsb2dpbj1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9naW4n',
  'KTsKY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxsJyk7CmNvbnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVlcnlTZWxlY3Rvcign',
  'I3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7CiAgaXRlbXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1h',
  'LmNyZWF0ZWQpOwogIGlmKHJlc3VsdC5yb2xlPT09J2FkbWluJyl7CiAgICBzZXR0aW5nc1ZlcnNpb249cmVzdWx0LnZlcnNpb247CiAgICBwcmVmZXJlbmNl',
  'cz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpLC4uLnJlc3VsdC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZ307CiAgfQp9CmFzeW5jIGZ1',
  'bmN0aW9uIHN5bmMobWFudWFsPWZhbHNlKXsKICBpZighYWNjb3VudHx8c2F2aW5nfHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9wZW4pcmV0dXJuOwog',
  'IGNvbnN0IHNlcXVlbmNlPXdyaXRlU2VxdWVuY2UsIGFjdGl2ZUtleT1rZXk7CiAgcmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBy',
  'ZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGlmKGFjY291bnQmJmFjdGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0ZVNlcXVlbmNlJiYh',
  'c2F2aW5nJiYhZGlhbG9nLm9wZW4pewogICAgICBjb25zdCB1cGRhdGU9SlNPTi5zdHJpbmdpZnkoaXRlbXMpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0Lml0',
  'ZW1zKXx8c2V0dGluZ3NWZXJzaW9uIT09KHJlc3VsdC52ZXJzaW9uPz9zZXR0aW5nc1ZlcnNpb24pfHxKU09OLnN0cmluZ2lmeShwcmVmZXJlbmNlcy5sb2cp',
  'IT09SlNPTi5zdHJpbmdpZnkocmVzdWx0LmxvZz8/cHJlZmVyZW5jZXMubG9nKTsKICAgICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgICAgaWYodXBkYXRl',
  'JiZkb2N1bWVudC5hY3RpdmVFbGVtZW50Py5pZCE9PSdzZWFyY2gnKXJlbmRlcigpOwogICAgICBlbHNlIGlmKHVwZGF0ZSYmcm9sZSE9PSdzZXR0aW5ncycp',
  'cmVuZGVyQ2FyZHMoKTsKICAgICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICB9CiAgfWNh',
  'dGNoKGVycm9yKXtpZihhY2NvdW50KXN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacn+OBp+OBjeOBvuOBm+OCk+OBp+OBl+OBn+OAguWGjeippuihjOOB',
  'l+OBpuOBj+OBoOOBleOBhOOAgic7fQogIGZpbmFsbHl7cmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2U7fQogIGlmKG1hbnVhbClmbGFzaChzeW5jU3RhdHVzLnRl',
  'eHRDb250ZW50KTsKfQpmdW5jdGlvbiBzaWduT3V0KCl7CiAgYWNjb3VudD1udWxsO2tleT0nJztpdGVtcz1bXTtzZXNzaW9uU3RvcmFnZS5yZW1vdmVJdGVt',
  'KCdzaGlwcGluZy1wcm9kdWN0aW9uLWtleScpOwogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5o',
  'aWRkZW49dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKICBsb2dpbi5oaWRkZW49ZmFsc2U7bG9naW4uZWxlbWVu',
  'dHMua2V5LnZhbHVlPScnO2xvZ2luLmVsZW1lbnRzLmtleS5mb2N1cygpOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlLnRy',
  'aW0oKS50b0xvd2VyQ2FzZSgpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgYWNjb3VudD1yZXN1bHQucm9s',
  'ZTtyb2xlPWFjY291bnQ7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0Owog',
  'ICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25TdG9yYWdlLnNldEl0ZW0oJ3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5JyxrZXkpOwogICAgbG9n',
  'aW4uaGlkZGVuPXRydWU7c2hlbGwuaGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIGxvZ2luLmVs',
  'ZW1lbnRzLmtleS52YWx1ZT0nJzsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVu',
  'ZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgfWNhdGNoKGVycm9yKXtrZXk9Jyc7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENv',
  'bnRlbnQ9ZXJyb3IubWVzc2FnZTt9Cn0KbG9naW4uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogIGV2ZW50LnByZXZlbnREZWZh',
  'dWx0KCk7Y29uc3QgYnV0dG9uPWxvZ2luLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpOwogIGJ1dHRvbi5kaXNhYmxlZD10cnVlO2xvZ2luLnF1ZXJ5U2VsZWN0',
  'b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PScnOwogIHRyeXthd2FpdCBzaWduSW4obG9naW4uZWxlbWVudHMua2V5LnZhbHVlKTt9ZmluYWxseXti',
  'dXR0b24uZGlzYWJsZWQ9ZmFsc2U7fQp9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+',
  'e2lmKCFzYXZpbmcpc2lnbk91dCgpO30pOwpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3lu',
  'Yyh0cnVlKSk7CnJvbGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgp',
  'PT57CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1lfHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9cm9sZT09PSdhZG1pbic/',
  'J2FsbCc6J29wZW4nO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkp',
  'OwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwph',
  'cHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1',
  'ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9',
  'PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3lu',
  'YyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAg',
  'Y29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9',
  'PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsK',
  'ICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFy',
  'dGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsK',
  'ICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVt',
  'YmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB',
  '5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0',
  'PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5n',
  'dGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwog',
  'ICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwg',
  'bGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsK',
  'ICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49',
  'IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicr',
  'bGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAn',
  'K2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2Jv',
  'eCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxm',
  'aWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+Jytz',
  'dGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYm',
  'IXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVs',
  'ZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIg',
  'cmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJl',
  'ZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScscGF5bG9hZC5w',
  'YXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxk',
  'cysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjjgpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0',
  'IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7mmI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfj',
  'gZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorjga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsK',
  'ICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnj',
  'gabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsKICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8',
  'cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsnIMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1',
  'YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQubWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5q',
  'b2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4nK3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0',
  'KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1l',
  'dGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBxdWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6',
  'cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFwKChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytp',
  'XS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKS5t',
  'YXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOCkumBuOaKniddLC4uLmNo',
  'b2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3VnZ2VzdGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2ljZXMubGVuZ3RoPT09MSlt',
  'ZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVwZGF0ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1xdWFudGl0aWVzKCk7CiAg',
  'ICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qgc2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGluZGV4KzEpXTsKICAgICAg',
  'aWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4ubmV3IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0ZW0saSk9PnJvd1tpXT4w',
  'JiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVsXV06W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90b3Muc29tZSgoW3VybF0p',
  'PT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3NbMF0/LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhUTUw9b3B0aW9ucyhbWycn',
  'LCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRl',
  'TWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3RhcnRzV2l0aCgncS0nKSl1',
  'cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRlUGhvdG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJyZW50PT57CiAgICBjb25z',
  'dCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxsKCdwYXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25zdCBwaG90b3M9QXJyYXku',
  'ZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5mb3JtLmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFsdWU/PycnKTsKICAgIGF3',
  'YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50LHtudW1iZXJzLGFzc2ln',
  'bm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhvZDptZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVudC5lbGVtZW50cy5wYXR0',
  'ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRlZC5tYXAoaXRlbT0+aXRl',
  'bS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4uaXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhhcyhpdGVtLmlkKSldLnNv',
  'cnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7CiAgICAg',
  'IGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7nmbrpgIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxlbmd0aCsn5Lu255m76Yyy',
  '44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3YWl0IGNhbGwoJ2FydGVy',
  'eURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5nLmxlbmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291bnQpe3BlbmRpbmdJbXBv',
  'cnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxhZnRl',
  'cik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nYWRtaW4nfHwh',
  'cGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBlbmRpbmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29wZW5BcnRlcnlJbXBvcnQo',
  'cGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBkcmFmdD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0LmxvYWRpbmcpcmV0dXJuOwog',
  'IGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdnZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0ZScse3N0b3JlOmRyYWZ0',
  'LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJhZnQucGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJbXBvcnQ9PT1kcmFmdCYm',
  'YWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24pOwogIH1jYXRjaChlcnJv',
  'cil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQubG9hZGluZz1mYWxzZTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRpb24o',
  'bG9jYXRpb249PnsKICBjb25zdCB2YWx1ZT1sb2NhdGlvbi5oYXNoOwogIGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9JykpewogICAgY29uc3QgZnJh',
  'Z21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzj',
  'gYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZy',
  'YWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0',
  'ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1w',
  'b3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAg',
  'ICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAg',
  'IGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0',
  'YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0n',
  'c3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZhbHVlPT50eXBl',
  'b2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAgcGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJZDpkYXRhLnNv',
  'dXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGludChkYXRhLnN0',
  'b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhv',
  'dG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3j',
  'gb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0pOwpjb25zdCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKCdzaGlwcGluZy1wcm9k',
  'dWN0aW9uLWtleScpOwppZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwpzZXRJbnRlcnZhbCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3lu',
  'YygpO30sMTUwMDApOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCd2aXNpYmlsaXR5Y2hhbmdlJywoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygp',
  'O30pOwo8L3NjcmlwdD48L2JvZHk+PC9odG1sPgo='
].join('');
