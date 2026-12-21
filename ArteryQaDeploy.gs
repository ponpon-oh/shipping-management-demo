const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes'];

function doGet() {
  return HtmlService.createHtmlOutput(Utilities.newBlob(Utilities.base64Decode(APP_HTML)).getDataAsString('UTF-8'))
    .setTitle('発送管理｜Artery連携検証')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

// Run once from the Apps Script editor. A trailing underscore prevents browser RPC calls.
function provision_() {
  return locked_(() => {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('QA_ORDERS_DB')) {
      const book = SpreadsheetApp.create('発送管理｜Artery連携検証データ');
      book.getSheets()[0].setName('発送依頼').appendRow(['ID','更新番号','依頼データ']);
      book.insertSheet('設定').appendRow([0,'']);
      book.insertSheet('更新履歴').appendRow(['日時','担当','操作']);
      props.setProperty('QA_ORDERS_DB', book.getId());
    }
    if (!props.getProperty('QA_QR_FOLDER')) {
      props.setProperty('QA_QR_FOLDER', DriveApp.createFolder('発送管理｜Artery検証用QR').getId());
    }
    ['QA_ADMIN_KEY','QA_WORKER_KEY'].forEach(name => {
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
  if (!props.getProperty('QA_ORDERS_DB') || !props.getProperty('QA_QR_FOLDER')) throw Error('管理者による初期設定が必要です。');
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('合言葉が正しくありません。');
  const role = key === props.getProperty('QA_ADMIN_KEY') ? 'admin' : key === props.getProperty('QA_WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('合言葉が正しくありません。');
  const book = SpreadsheetApp.openById(props.getProperty('QA_ORDERS_DB'));
  return {role,orders:book.getSheetByName('発送依頼'),settings:book.getSheetByName('設定'),log:book.getSheetByName('更新履歴'),folder:props.getProperty('QA_QR_FOLDER')};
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
  if (PropertiesService.getScriptProperties().getProperty('QA_ARTERY_ENABLED') !== 'yes')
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
  'ZGl2PjxwIGNsYXNzPSJub3RpY2UiPkFydGVyeemAo+aQuuOBruaknOiovOWwgueUqOOBp+OBmeOAguaetuepuuOBruWVhuWTgeOBoOOBkeOBp+eiuuiqjeOB',
  'l+OBpuOBj+OBoOOBleOBhOOAgjwvcD48ZGl2IGlkPSJhcHAiPjwvZGl2Pjwvc2VjdGlvbj48L21haW4+CjxkaXYgaWQ9InN0YXR1cyIgcm9sZT0ic3RhdHVz',
  'Ij48L2Rpdj48ZGlhbG9nIGlkPSJkaWFsb2ciIGFyaWEtbGFiZWxsZWRieT0iZGlhbG9nLXRpdGxlIj48L2RpYWxvZz4KPHNjcmlwdCB0eXBlPSJtb2R1bGUi',
  'PmNvbnN0IHN0b3JlcyA9IFsn44K744OW44Oz44Kk44Os44OW44OzJywn44OV44Kh44Of44Oq44O844Oe44O844OIJywn44Ot44O844K944OzJywn44Od44K5',
  '44OI5oqV5Ye9J107CmNvbnN0IHBsYXRmb3JtcyA9IFsn44Oh44Or44Kr44OqJywn44Oh44Or44Kr44OqU2hvcHMnLCfjg6Tjg5Xjgqrjgq8nLCfjgZ3jga7k',
  'u5YnXTsKY29uc3Qgc3RhdGVzID0ge3dhaXRpbmc6J+aiseWMheW+heOBoScscGFja2VkOifmorHljIXmuIjjgb8nLGRvbmU6J+eZuumAgea4iOOBvycsbm90',
  'aWZpZWQ6J+ODleODquODnuOCteOCpOODiOeZuumAgemAmuefpea4iOOBvycsY2FuY2VsbGVkOifjgq3jg6Pjg7Pjgrvjg6snfTsKY29uc3Qgc3RhdHVzZXMg',
  'PSBbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywnbm90aWZpZWQnXTsKY29uc3QgaXNTaGlwcGVkID0gaXRlbSA9PiBbJ2RvbmUnLCdub3RpZmllZCddLmlu',
  'Y2x1ZGVzKGl0ZW0uc3RhdGUpOwpjb25zdCBpc09wZW4gPSBpdGVtID0+IFsnd2FpdGluZycsJ3BhY2tlZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwoKCmNv',
  'bnN0IGFwcCA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhcHAnKTsKY29uc3QgZGlhbG9nID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2RpYWxvZycp',
  'Owpjb25zdCBub3RpY2UgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3RhdHVzJyk7CmNvbnN0IHJvbGVzID0gWydhZG1pbicsJ3dvcmtlcicsJ3NldHRp',
  'bmdzJ107CmNvbnN0IHdvcmtlclByZXZpZXc9KCk9PmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J3dvcmtlcic7CmNvbnN0IGRhdGUgPSBuZXcgSW50bC5E',
  'YXRlVGltZUZvcm1hdCgnamEtSlAnLHtkYXRlU3R5bGU6J3Nob3J0Jyx0aW1lU3R5bGU6J3Nob3J0J30pOwpsZXQgcGVuZGluZ0ltcG9ydD1udWxsOwpsZXQg',
  'aXRlbXM9W10sIHJvbGU9J3dvcmtlcicsIGFjY291bnQ9bnVsbCwga2V5PScnLCBzZXR0aW5nc1ZlcnNpb249MCwgcmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2Us',
  'IHdyaXRlU2VxdWVuY2U9MDsKbGV0IGZpbHRlciA9IHJvbGUgPT09ICdhZG1pbicgPyAnYWxsJyA6ICdvcGVuJywgc3RvcmVGaWx0ZXIgPSAnJywgcXVlcnkg',
  'PSAnJywgbGltaXQgPSAyNDsKbGV0IHNhdmluZyA9IGZhbHNlLCBub3RpY2VUaW1lcjsKY29uc3QgZXNjID0gdmFsdWUgPT4gU3RyaW5nKHZhbHVlID8/ICcn',
  'KS5yZXBsYWNlKC9bJjw+IiddL2csIGMgPT4gKHsnJic6JyZhbXA7JywnPCc6JyZsdDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtj',
  'XSkpOwpjb25zdCBidG4gPSAoYWN0aW9uLGxhYmVsLHN0eWxlPScnKSA9PiBgPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSIke2FjdGlvbn0i',
  'IGNsYXNzPSIke3N0eWxlfSI+JHtsYWJlbH08L2J1dHRvbj5gOwpjb25zdCBvcHRpb25zID0gKHZhbHVlcyxjdXJyZW50KSA9PiB2YWx1ZXMubWFwKChbdmFs',
  'dWUsbGFiZWxdKSA9PiBgPG9wdGlvbiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgJHt2YWx1ZT09PWN1cnJlbnQ/J3NlbGVjdGVkJzonJ30+JHtlc2MobGFiZWwp',
  'fTwvb3B0aW9uPmApLmpvaW4oJycpOwpjb25zdCBub3JtYWxpemUgPSB2YWx1ZSA9PiB2YWx1ZS5ub3JtYWxpemUoJ05GS0MnKS50b0xvd2VyQ2FzZSgpOwpj',
  'b25zdCBuZWVkc1FyID0gaXRlbSA9PiBpc09wZW4oaXRlbSkgJiYgaXRlbS5mbG93LnFyQnkgIT09ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgZmlsdGVy',
  'cyA9IHsKICBhbGw6WyfjgZnjgbnjgaYnLCAoKSA9PiB0cnVlXSxvcGVuOlsn5pyq55m66YCB44GZ44G544GmJyxpc09wZW5dLAogIHdhaXRpbmc6W3N0YXRl',
  'cy53YWl0aW5nLGk9Pmkuc3RhdGU9PT0nd2FpdGluZyddLHBhY2tlZDpbc3RhdGVzLnBhY2tlZCxpPT5pLnN0YXRlPT09J3BhY2tlZCddLAogIGRvbmU6W3N0',
  'YXRlcy5kb25lLGk9Pmkuc3RhdGU9PT0nZG9uZSddLG5vdGlmaWVkOltzdGF0ZXMubm90aWZpZWQsaT0+aS5zdGF0ZT09PSdub3RpZmllZCddLAogIHFyOlsn',
  'UVLjgrPjg7zjg4nmnKrnmbvpjLInLG5lZWRzUXJdLAogIG5vdGlmaWNhdGlvbjpbJ+eZuumAgemAmuefpeacquWHpueQhicsaT0+aS5zdGF0ZT09PSdkb25l',
  'J10sY2FuY2VsbGVkOltzdGF0ZXMuY2FuY2VsbGVkLGk9Pmkuc3RhdGU9PT0nY2FuY2VsbGVkJ10KfTsKY29uc3QgcG9zdCA9IGl0ZW0gPT4gaXRlbS5zdG9y',
  'ZSA9PT0gJ+ODneOCueODiOaKleWHvSc7CmNvbnN0IHNhZmVVcmwgPSB2YWx1ZSA9PiB7CiAgdHJ5IHtjb25zdCB1cmw9bmV3IFVSTCh2YWx1ZSk7cmV0dXJu',
  'IFsnaHR0cDonLCdodHRwczonXS5pbmNsdWRlcyh1cmwucHJvdG9jb2wpP3VybC5ocmVmOicnO30KICBjYXRjaHtyZXR1cm4gJyc7fQp9Owpjb25zdCBiYWRn',
  'ZXMgPSBpdGVtID0+ICc8c3BhbiBjbGFzcz0iYmFkZ2UiPicrKGl0ZW0ucXI/J1FS55m76Yyy5riI44G/JzppdGVtLmZsb3cucXJCeT09PSdub25lJz8nUVLk',
  'uI3opoEnOidRUuacqueZu+mMsiDCtyAnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKSsnPC9zcGFuPic7CmNvbnN0IGRlZmF1bHRzID0gKCkgPT4gKHtwbGFj',
  'ZXM6Wy4uLnN0b3Jlc10sbWV0aG9kczpbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOB',
  'huODkeODg+OCrycsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXSxsb2c6W119KTsKY29u',
  'c3QgcXJSb2xlcz17YWRtaW46J+euoeeQhuiAhScsd29ya2VyOifnmbrpgIHmi4XlvZPogIUnLG5vbmU6J+eZu+mMsuS4jeimgSd9Owpjb25zdCBkZWZhdWx0',
  'Rmxvdz1zdG9yZT0+c3RvcmU9PT0n44Od44K544OI5oqV5Ye9Jz97cXJCeTond29ya2VyJyxwYWNrOmZhbHNlfTp7cXJCeTonYWRtaW4nLHBhY2s6dHJ1ZX07',
  'CmNvbnN0IHdpdGhGbG93PWl0ZW09Pih7Li4uaXRlbSxmbG93Oml0ZW0uZmxvdz8/ey4uLmRlZmF1bHRGbG93KGl0ZW0uc3RvcmUpLC4uLihpdGVtLnFyUmVx',
  'dWlyZWQ9PT1mYWxzZSYmIXBvc3QoaXRlbSk/e3FyQnk6J25vbmUnfTp7fSl9fSk7CmNvbnN0IGZsb3dMYWJlbD1mbG93PT5mbG93LnBhY2s/J+aiseWMhea4',
  'iOOBv+OCkue1jOeUsSc6J+ebtOaOpeeZuumAgea4iOOBvyc7CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OC',
  's+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5Hj',
  'grHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1p',
  'bmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVs',
  'dEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9u',
  'IGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5p',
  'bmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7',
  'CgogIGlmKGl0ZW0ucXIpIGFjdGlvbnMucHVzaChidG4oJ3FyJywnUVLjgrPjg7zjg4nooajnpLonLHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdw',
  'YWNrZWQnPydwcmltYXJ5JzonJykpOwogIGlmKHJvbGU9PT0nd29ya2VyJyl7CiAgICBpZihpdGVtLnN0YXRlPT09J3dhaXRpbmcnJiZpdGVtLmZsb3cucGFj',
  'aykgYWN0aW9ucy5wdXNoKGJ0bigncGFjaycsJ+aiseWMheWujOS6hicsJ3ByaW1hcnknKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J3BhY2tlZCd8fCghaXRl',
  'bS5mbG93LnBhY2smJmlzT3BlbihpdGVtKSkpIGFjdGlvbnMucHVzaChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24gZGlzYWJsZWQ+55m66YCB5a6M5LqG77yI',
  'UVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRuKCdzaGlwJywn55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidwcmltYXJ5JykpOwogIH1lbHNlIGlmKGl0',
  'ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJyl7CiAgICBhY3Rpb25zLnB1c2goYnRuKCdlZGl0Jywn57eo6ZuGJykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdkb25l',
  'JykgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB6YCa55+l5riI44G/44Gr44GZ44KLJywncHJpbWFyeScpKTsKICAgIGlmKGl0ZW0uc3RhdGUh',
  'PT0nd2FpdGluZycpIGFjdGlvbnMucHVzaChidG4oJ3VuZG8nLCfnirbmhYvjgpLmiLvjgZknKSk7CiAgICBpZihpc09wZW4oaXRlbSkpIGFjdGlvbnMucHVz',
  'aChidG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+ODqycsJ2RhbmdlcicpKTsKICB9CiAgY29uc3QgY29udHJvbHM9d29ya2VyUHJldmlldygpP2FjdGlvbnMu',
  'bWFwKGh0bWw9Pmh0bWwuaW5jbHVkZXMoJ2RhdGEtYWN0aW9uPSJxciInKT9odG1sOmh0bWwucmVwbGFjZSgnPGJ1dHRvbicsJzxidXR0b24gZGlzYWJsZWQn',
  'KSk6YWN0aW9uczsKICByZXR1cm4gYDxhcnRpY2xlIGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0ZW0uaWR9Ij48ZGl2IGNsYXNzPSJsaW5lIj48c3BhbiBj',
  'bGFzcz0iYmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtzdGF0ZXNbaXRlbS5zdGF0ZV19PC9zcGFuPjxzcGFuIGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0uY29k',
  'ZSl9PC9zcGFuPjwvZGl2PgogICR7aXRlbS5leHRlcm5hbD8uc291cmNlPT09J2FydGVyeSc/YDxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeSAke2VzYyhpdGVt',
  'LmV4dGVybmFsLnNvdXJjZU9yZGVySWQpfSDCtyDojbfniakgJHtlc2MoaXRlbS5leHRlcm5hbC5wYXJjZWxJZCl9PC9wPmA6Jyd9CiAgPGgyPiR7ZXNjKGl0',
  'ZW0ubmFtZSl9PC9oMj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/YDxwIGNsYXNzPSJwaG90byI+PGEgaHJlZj0iJHtlc2Moc2FmZVVybChpdGVtLnBob3Rv',
  'VXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj4ke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX08L2E+PC9wPmA6',
  'IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRlbS5tZXRob2QpfTwvZGl2PjxkaXYgY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5wbGF0',
  'Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTmiYAgJHtlc2MoaXRlbS5sb2NhdGlvbil9YCA6ICcnfTwvZGl2PgogICR7aXRlbS5wYXR0',
  'ZXJuTmFtZSA/IGA8ZGl2IGNsYXNzPSJzdWJ0bGUiPumAgeaWmeODkeOCv+ODvOODsyAke2VzYyhpdGVtLnBhdHRlcm5OYW1lKX08L2Rpdj5gIDogJyd9JHtp',
  'dGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3RydWN0aW9ucyl9PC9wPmAgOiAnJ308ZGl2IGNsYXNz',
  'PSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7Y29udHJvbHMuam9pbignJyl9PC9kaXY+PC9hcnRpY2xlPmA7',
  'Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zLmZpbHRlcihpdGVtPT5yb2xlPT09J2FkbWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxs',
  'ZWQnKTt9CmZ1bmN0aW9uIHJlbmRlcigpewogIGZvcihjb25zdCBuYW1lIG9mIHJvbGVzKXsKICAgIGNvbnN0IHRhYj1kb2N1bWVudC5xdWVyeVNlbGVjdG9y',
  'KCcjJytuYW1lKTsKICAgIHRhYi5oaWRkZW49YWNjb3VudCE9PSdhZG1pbic7CiAgICB0YWIuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhy',
  'b2xlPT09bmFtZSkpOwogIH0KICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYWN0b3InKS50ZXh0Q29udGVudD13b3JrZXJQcmV2aWV3KCk/J+eZuumAgeaL',
  'heW9k+iAheODk+ODpeODvO+8iOmWsuimp+OBruOBv++8iSc6YWNjb3VudD09PSdhZG1pbic/J+euoeeQhuiAhSc6J+eZuumAgeaLheW9k+iAhSc7CiAgaWYo',
  'cm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNldHRpbmdzKCk7cmV0dXJuO30KICBjb25zdCBjb3VudGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snd2FpdGlu',
  'ZycsJ3BhY2tlZCcsJ2RvbmUnLCdxcicsJ25vdGlmaWNhdGlvbiddOlsnd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnXTsKICBjb25zdCBmaWx0ZXJLZXlzID0g',
  'cm9sZT09PSdhZG1pbic/WydhbGwnLCdvcGVuJywuLi5jb3VudGVyS2V5cywnbm90aWZpZWQnLCdjYW5jZWxsZWQnXTpbJ29wZW4nLC4uLmNvdW50ZXJLZXlz',
  'XTsKICBhcHAuaW5uZXJIVE1MID0gYDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfnmbrpgIHnrqHnkIYnOifnmbrpgIHjgZnj',
  'govllYblk4EnfTwvaDE+JHtyb2xlPT09J2FkbWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73liqAnLCdwcmltYXJ5Jyk6Jyd9PC9kaXY+',
  'CiAgPGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249InN0YXQiIGRhdGEtZmlsdGVyPSIke2tl',
  'eX0iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlzaWJsZUl0ZW1zKCkuZmlsdGVyKGZpbHRl',
  'cnNba2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ryb25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9InBsYWNlcyIgcm9sZT0iZ3Jv',
  'dXAiIGFyaWEtbGFiZWw9IueZuumAgeWFiCI+JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChbLi4ucHJlZmVyZW5jZXMucGxhY2VzLC4u',
  'Lml0ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5tYXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1dHRvbiBkYXRhLWFjdGlvbj0icGxhY2Ui',
  'IGRhdGEtcGxhY2U9IicrZXNjKHZhbHVlKSsnIiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUpKyciPicrZXNjKGxhYmVsKSsnPC9idXR0',
  'b24+Jykuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5cGU9InNlYXJjaCIgYXJpYS1sYWJlbD0i',
  '5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgdmFsdWU9IiR7ZXNjKHF1',
  'ZXJ5KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBhcmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0ZXJLZXlzLm1hcChrZXk9PltrZXksZmls',
  'dGVyc1trZXldWzBdXSksZmlsdGVyKX08L3NlbGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1YnRsZSIgYXJpYS1saXZlPSJwb2xpdGUi',
  'PjwvcD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9vbHMiPjwvZGl2PgpgOwogIHJlbmRlckNh',
  'cmRzKCk7Cn0KZnVuY3Rpb24gcmVuZGVyU2V0dGluZ3MoKXsKICBjb25zdCBhY3Rpb25zPShrZXksaSxsYWJlbCk9PlsndXAnLCdkb3duJ10ubWFwKChkaXJl',
  'Y3Rpb24saW5kZXgpPT57CiAgICBjb25zdCBkaXNhYmxlZD1pKyhpbmRleD8xOi0xKTwwfHxpKyhpbmRleD8xOi0xKT49cHJlZmVyZW5jZXNba2V5XS5sZW5n',
  'dGg7CiAgICBjb25zdCBuYW1lPWxhYmVsKyfjgpInKyhpbmRleD8n5LiLJzon5LiKJykrJ+OBuOenu+WLlSc7CiAgICByZXR1cm4gJzxidXR0b24gdHlwZT0i',
  'YnV0dG9uIiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJytkaXJlY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraSsnIiBhcmlhLWxh',
  'YmVsPSInK2VzYyhuYW1lKSsnIiB0aXRsZT0iJytlc2MobmFtZSkrJyInKyhkaXNhYmxlZD8nIGRpc2FibGVkJzonJykrJz4nKyhpbmRleD8n4oaTJzon4oaR',
  'JykrJzwvYnV0dG9uPic7CiAgfSkuam9pbignJykrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScs',
  'a2V5LGksJ+WJiumZpCcpOwogIGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xhYmVsKyc8L2gyPjx1bCBj',
  'bGFzcz0iY2F0YWxvZyI+JytwcmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8L3NwYW4+JythY3Rpb25z',
  'KGtleSxpLHZhbHVlKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn6L+95YqgJykrJzwvc2VjdGlvbj4n',
  'OwogIGNvbnN0IHJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytlc2Moci5zdG9yZSkrJyDCtyAnK2Vz',
  'YyhyLm1ldGhvZCkrJzwvc3Ryb25nPjxicj5RUu+8micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIpKyc8L3NwYW4+JythY3Rpb25zKCdy',
  'b3V0ZXMnLGksci5zdG9yZSsn44O7JytyLm1ldGhvZCkrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVmZXJlbmNlcy5sb2cubWFwKGU9Pic8',
  'ZGl2IGNsYXNzPSJlbnRyeSI+Jytlc2MoZGF0ZS5mb3JtYXQoZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+Jykuam9pbignJyk7CiAgYXBwLmlu',
  'bmVySFRNTD0nPGgxPuioreWumjwvaDE+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNlcycsJ+eZuumAgeWgtOaJgCcpK25hbWVzKCdtZXRob2Rz',
  'Jywn55m66YCB5pa55rOVJykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZuumAgeODq+ODvOODqzwvaDI+PHA+',
  '55m66YCB5aC05omA44O75pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnjgpLoqK3lrprjgZfjgb7jgZnjgII8L3A+PHVsIGNsYXNz',
  'PSJjYXRhbG9nIj4nK3JvdXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLC0xLCfnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnKSsn',
  'PC9zZWN0aW9uPjxkZXRhaWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+5pON5L2c44Ot44Kw77yIJytwcmVmZXJlbmNlcy5sb2cu',
  'bGVuZ3RoKyfku7bvvIk8L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPic7',
  'Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4gJzxidXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdz',
  'LScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFiZWwrJzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBk',
  'YXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBjb25zdCBiYXNlPXByZWZlcmVuY2VzOwogIGNvbnN0',
  'IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1saXN0W2luZGV4XTsKICBjb25zdCBsYWJlbD17cGxh',
  'Y2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vjg7zjg6snfVtrZXldOwogIGNvbnN0IGZpZWxkPWtl',
  'eT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0KT0+Y29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKTsK',
  'ICBpZihhY3Rpb249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93bicpewogICAgY29uc3QgdGFyZ2V0PWluZGV4KyhhY3Rpb249PT0n',
  'c2V0dGluZ3MtdXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5sZW5ndGh8fCFlbnRyeSlyZXR1cm47CiAgICBjb25zdCBzb3J0ZWQ9',
  'Wy4uLmxpc3RdOwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0ZWRbdGFyZ2V0XSxzb3J0ZWRbaW5kZXhdXTsKICAgIHJldHVybiBw',
  'ZXJzaXN0KHtba2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7QnKTsKICB9CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScp',
  'ewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1ldGhvZDplbnRyeTsKICAgIGNvbnN0IGNoYW5nZXM9',
  'e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMnKWNoYW5nZXMucm91dGVzPWJhc2Uucm91dGVzLmZp',
  'bHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlvbihsYWJlbCsn44KS5YmK6ZmkJywnPHA+Jytlc2ModGl0bGUpKyc8',
  'L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL44KJ5aSW44GX44G+44GZ44CC55m76Yyy5riI44G/44Gu5L6d6aC8',
  '44Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnBlcnNpc3QoY2hhbmdlcyxsYWJlbCsn',
  '44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJlcGxhY2U9dmFsdWU9PmluZGV4PDA/Wy4uLmxpc3QsdmFsdWVdOmxp',
  'c3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRlcycpewogICAgaWYoIXByZWZlcmVuY2VzLnBsYWNlcy5sZW5ndGh8',
  'fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m66YCB5aC05omA44Go55m66YCB5pa55rOV44KS55m76Yyy44GX44Gm',
  '44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0RmxvdyhwcmVmZXJlbmNlcy5wbGFjZXNbMF0pOwogICAgY29uc3Qg',
  'ZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5zdG9yZSxwcmVmZXJlbmNlcy5wbGFjZXNdLFsn55m66YCB5pa55rOV',
  'JywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAgICBzaG93KGVudHJ5PyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7Qn',
  'OifnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnLCc8Zm9ybT4nK2ZpZWxkcysnPGxhYmVsPlFS55m76Yyy5ouF5b2TPHNlbGVjdCBuYW1lPSJxckJ5Ij4nK29w',
  'dGlvbnMoT2JqZWN0LmVudHJpZXMocXJSb2xlcyksY3VycmVudC5xckJ5KSsnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+44K544OG44O844K/44K544Gu6YCy',
  '44G/5pa5PHNlbGVjdCBuYW1lPSJwYWNrIj4nK29wdGlvbnMoW1sneWVzJywn5qKx5YyF5b6F44GhIOKGkiDmorHljIXmuIjjgb8g4oaSIOeZuumAgea4iOOB',
  'vyddLFsnbm8nLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOBvyddXSxjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1',
  'dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsK',
  'ICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1p',
  'bmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb',
  '44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFjaz09',
  'PSd5ZXMnfTsKICAgICAgcmV0dXJuIHBlcnNpc3Qoe3JvdXRlczpyZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0',
  'ZS5zdG9yZSsnIMK3ICcrcm91dGUubWV0aG9kKTsKICAgIH0pOwogICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS',
  '6L+95YqgJyksJzxmb3JtPjxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVu',
  'Z3RoPSIxMDAiPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAg',
  'aGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB2YWx1ZT1mb3JtLmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5z',
  'b21lKCh2LGkpPT5pIT09aW5kZXgmJnY9PT12YWx1ZSkpdGhyb3cgRXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOB',
  'hOOAgicpOwogICAgY29uc3Qgcm91dGVzPWVudHJ5P2Jhc2Uucm91dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIp',
  'OmJhc2Uucm91dGVzOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFiZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1',
  'ZSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29uc3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91',
  'bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0',
  'ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5hbWUpLmluY2x1ZGVzKHNlYXJjaCkpOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyNyZXN1bHRzJykudGV4dENvbnRlbnQgPSBmb3VuZC5sZW5ndGgrJ+S7tic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2NhcmRzJykuaW5uZXJIVE1M',
  'ID0gZm91bmQuc2xpY2UoMCxsaW1pdCkubWFwKGNhcmQpLmpvaW4oJycpIHx8ICc8cCBjbGFzcz0iZW1wdHkiPuipsuW9k+OBmeOCi+WVhuWTgeOBr+OBguOC',
  'iuOBvuOBm+OCk+OAgjwvcD4nOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNtb3JlJykuaW5uZXJIVE1MID0gZm91bmQubGVuZ3RoPmxpbWl0ID8gYnRu',
  'KCdtb3JlJyxg44KC44Gj44Go6KGo56S677yI5q6L44KKICR7Zm91bmQubGVuZ3RoLWxpbWl0feS7tu+8iWApIDogJyc7Cn0KZnVuY3Rpb24gZmxhc2godGV4',
  'dCl7CiAgbm90aWNlLnRleHRDb250ZW50PXRleHQ7CiAgY2xlYXJUaW1lb3V0KG5vdGljZVRpbWVyKTsKICBub3RpY2VUaW1lcj1zZXRUaW1lb3V0KCgpPT5u',
  'b3RpY2UudGV4dENvbnRlbnQ9JycsMzMwMCk7Cn0KZnVuY3Rpb24gc2hvdyh0aXRsZSxib2R5KXsKICBjb25zdCBvcGVuID0gZGlhbG9nLm9wZW47CiAgZGlh',
  'bG9nLmlubmVySFRNTD1gPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgyIGlkPSJkaWFsb2ctdGl0bGUiPiR7dGl0bGV9PC9oMj4ke2J0bignY2xvc2UnLCfplonj',
  'gZjjgosnKX08L2Rpdj4ke2JvZHl9PHAgY2xhc3M9ImVycm9yIiByb2xlPSJhbGVydCI+PC9wPmA7CiAgaWYoIW9wZW4pIGRpYWxvZy5zaG93TW9kYWwoKTsK',
  'fQpmdW5jdGlvbiBpdGVtSW5mbyhpdGVtKXtyZXR1cm4gYDxwPiR7ZXNjKGl0ZW0ubmFtZSl9IMK3ICR7ZXNjKGl0ZW0uY29kZSl9PGJyPiR7ZXNjKGl0ZW0u',
  'c3RvcmUpfTwvcD5gO30KZnVuY3Rpb24gZm9ybUZpZWxkcyhmaWVsZHMpe3JldHVybiBmaWVsZHMubWFwKChbbGFiZWwsbmFtZSx2YWx1ZSxjaG9pY2VzXSk9',
  'PmA8bGFiZWw+JHtsYWJlbH0ke2Nob2ljZXM/YDxzZWxlY3QgbmFtZT0iJHtuYW1lfSI+JHtvcHRpb25zKGNob2ljZXMubWFwKHM9PltzLHNdKSx2YWx1ZSl9',
  'PC9zZWxlY3Q+YDpgPGlucHV0IG5hbWU9IiR7bmFtZX0iIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiBtYXhsZW5ndGg9IiR7bmFtZT09PSdwaG90b1VybCc/MjA0',
  'ODoxMDB9IiAke1snY29kZScsJ25hbWUnLCdtZXRob2QnXS5pbmNsdWRlcyhuYW1lKT8ncmVxdWlyZWQnOicnfT5gfTwvbGFiZWw+YCkuam9pbignJyk7fQpj',
  'b25zdCBjb25maWd1cmVkUGxhY2VzPSgpPT5wcmVmZXJlbmNlcy5wbGFjZXMuZmlsdGVyKHN0b3JlPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+',
  'cm91dGUuc3RvcmU9PT1zdG9yZSkpOwpjb25zdCBjb25maWd1cmVkTWV0aG9kcz1zdG9yZT0+cHJlZmVyZW5jZXMubWV0aG9kcy5maWx0ZXIobWV0aG9kPT5w',
  'cmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSYmcm91dGUubWV0aG9kPT09bWV0aG9kKSk7CmZ1bmN0aW9uIGVkaXQo',
  'aXRlbSxkcmFmdCxzdWdnZXN0aW9uKXsKICBjb25zdCB4PWl0ZW18fGRyYWZ0fHx7fTsKICBpZighaXRlbSYmIXByZWZlcmVuY2VzLnJvdXRlcy5sZW5ndGgp',
  'dGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumAgeODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIGNvbnN0IGxvY2F0',
  'aW9ucz1bLi4ubmV3IFNldChbLi4uY29uZmlndXJlZFBsYWNlcygpLC4uLihpdGVtPy5zdG9yZT9baXRlbS5zdG9yZV06W10pXSldOwogIGNvbnN0IHN1Z2dl',
  'c3RlZD1zdWdnZXN0aW9uPy5zdG9yZTsKICBzaG93KGl0ZW0/J+eZuumAgeS+nemgvOOCkue3qOmbhic6ZHJhZnQ/J+alveWZqOeuoeeQhuOBi+OCieeZuumA',
  'geS+nemgvOOCkueZu+mMsic6J+eZuumAgeS+nemgvOOCkui/veWKoCcsYDxmb3JtIGlkPSJlZGl0LWZvcm0iPgogICR7ZHJhZnQ/YDxwPuWHuuiNt+eVquWP',
  'tyAke2VzYyhkcmFmdC5zb3VyY2VPcmRlcklkKX0ke2RyYWZ0Lm1ldGhvZD8nIMK3IOWFg+OBrueZuumAgeaWueazlSAnK2VzYyhkcmFmdC5tZXRob2QpOicn',
  'fTwvcD5gOicnfQogICR7Zm9ybUZpZWxkcyhbWyfllYblk4FJRCcsJ2NvZGUnLHguY29kZV0sWyfllYblk4HlkI0nLCduYW1lJyx4Lm5hbWVdLFsn6LKp5aOy',
  '5YWIJywncGxhdGZvcm0nLHgucGxhdGZvcm0/P3BsYXRmb3Jtc1swXSxbLi4ubmV3IFNldChbLi4ucGxhdGZvcm1zLC4uLih4LnBsYXRmb3JtP1t4LnBsYXRm',
  'b3JtXTpbXSldKV1dLFsn55m66YCB5aC05omAJywnc3RvcmUnLGl0ZW0/LnN0b3JlPz9zdWdnZXN0ZWQsZHJhZnQmJiFzdWdnZXN0ZWQ/WycnLC4uLmxvY2F0',
  'aW9uc106bG9jYXRpb25zXSxbJ+eZuumAgeaWueazlScsJ21ldGhvZCcseC5tZXRob2QsW11dLFsn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywn',
  'cGF0dGVybk5hbWUnLHgucGF0dGVybk5hbWVdLFsn5ZWG5ZOB5YaZ55yfVVJM77yI5Lu75oSP77yJJywncGhvdG9VcmwnLHgucGhvdG9VcmxdLFsn5L+d566h',
  '5aC05omA77yI5Lu75oSP77yJJywnbG9jYXRpb24nLHgubG9jYXRpb25dXSl9CiAgPHAgaWQ9ImZsb3ctcHJldmlldyIgY2xhc3M9InN1YnRsZSI+PC9wPgog',
  'IDxsYWJlbD7nmbrpgIHjg6Hjg6LvvIjku7vmhI/vvIk8dGV4dGFyZWEgbmFtZT0iaW5zdHJ1Y3Rpb25zIiBtYXhsZW5ndGg9IjEwMDAiIHJvd3M9IjIiPiR7',
  'ZXNjKHguaW5zdHJ1Y3Rpb25zKX08L3RleHRhcmVhPjwvbGFiZWw+CiAgPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnj',
  'gos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgY29uc3QgcGxhY2U9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPXN0b3JlXScpOwogIGNvbnN0IG1ldGhvZD1k',
  'aWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9bWV0aG9kXScpOwogIGNvbnN0IHNlbGVjdGVkRmxvdz0oKT0+aXRlbSYmcGxhY2UudmFsdWU9PT1pdGVtLnN0',
  'b3JlJiZtZXRob2QudmFsdWU9PT1pdGVtLm1ldGhvZD9pdGVtLmZsb3c6cHJlZmVyZW5jZXMucm91dGVzLmZpbmQocj0+ci5zdG9yZT09PXBsYWNlLnZhbHVl',
  'JiZyLm1ldGhvZD09PW1ldGhvZC52YWx1ZSk7CiAgY29uc3Qgc2hvd0Zsb3c9KCk9Pntjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpO2RpYWxvZy5xdWVyeVNl',
  'bGVjdG9yKCcjZmxvdy1wcmV2aWV3JykudGV4dENvbnRlbnQ9Zmxvdz8nUVLvvJonK3FyUm9sZXNbZmxvdy5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChmbG93',
  'KTonJzt9OwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29uZmlndXJlZE1ldGhvZHMocGxhY2UudmFsdWUpOwogICAg',
  'aWYoZHJhZnQmJmNob2ljZXMubGVuZ3RoIT09MSljaG9pY2VzLnVuc2hpZnQoJycpOwogICAgaWYoaXRlbSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVlKWNo',
  'b2ljZXMucHVzaChpdGVtLm1ldGhvZCk7CiAgICBjb25zdCBzZWxlY3RlZD1pdGVtPy5zdG9yZT09PXBsYWNlLnZhbHVlP2l0ZW0ubWV0aG9kOnN1Z2dlc3Rl',
  'ZD09PXBsYWNlLnZhbHVlP3N1Z2dlc3Rpb24/Lm1ldGhvZDp1bmRlZmluZWQ7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoWy4uLm5ldyBTZXQoY2hv',
  'aWNlcyldLm1hcCh2PT5bdix2XSksc2VsZWN0ZWQpOwogICAgc2hvd0Zsb3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBk',
  'YXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3BsYWNl',
  'LmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQogIHVwZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNv',
  'bnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBGb3JtRGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJpbSgp',
  'XSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVlcy5tZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFsdWVz',
  'Lm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0aHJvdyBFcnJvcign5ZWG5ZOBSUTjg7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5XjgpLl',
  'haXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign6YG4',
  '5oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O844Or44KS6Kit5a6a44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMuZmxv',
  'dz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAgaWYodmFsdWVzLnBob3RvVXJsJiYhc2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRocm93',
  'IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8gaHR0cHM6Ly8g44Gn5aeL44KB44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBj',
  'aGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMuc3RvcmV8fGl0ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBuZXh0',
  'PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJvdXRlP251bGw6aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9PT0n',
  'cGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFsdWVzLGlkOmNyeXB0by5yYW5kb21VVUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0YXRl',
  'Oid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+e2NvbnN0IHJlc3VsdD1hd2FpdCBjYWxs',
  'KCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9yZGVySWQsbmV4dCk7CiAgICAgICAgYWNjZXB0SXRlbShyZXN1bHQuaXRlbSxyZXN1bHQu',
  'ZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOCkuihqOekuuOBl+OBvuOBl+OBnyc6J+alveWZqOeuoeeQhuOBrueZuumAgeS+nemgvOOC',
  'kueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAgcGVuZGluZ0ltcG9ydD1udWxsOwogICAgICBnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVw',
  'bGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGlmKGl0ZW0pYXdhaXQgc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpOwogICAgZWxzZSBhd2FpdCBwdXQobmV4dCwn',
  '55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRpdCcpOwogICAgaWYoIWl0ZW0pe2ZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVy',
  'eT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rpb24gaGFuZGxlRm9ybShoYW5kbGVyKXsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNl',
  'bGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGV2ZW50PT57CiAgICBldmVudC5wcmV2ZW50RGVmYXVsdCgp',
  'OwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1pdD1mb3JtLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvblt0eXBlPXN1Ym1pdF0nKTsKICAgIHN1',
  'Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PScnOwogICAgdHJ5e2F3YWl0IGhhbmRs',
  'ZXIoZm9ybSk7fWNhdGNoKGVycm9yKXsKICAgICAgY29uc3QgbWVzc2FnZT1lcnJvci5tZXNzYWdlfHwn5pON5L2c44Gr5aSx5pWX44GX44G+44GX44Gf44CC',
  'JzsKICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PW1lc3NhZ2U7CiAgICAgIGVsc2UgZmxh',
  'c2gobWVzc2FnZSk7CiAgICB9CiAgICBmaW5hbGx5e3N1Ym1pdC5kaXNhYmxlZD1mYWxzZTt9CiAgfSk7Cn0KZnVuY3Rpb24gY2FsbChtZXRob2QsLi4uYXJn',
  'cyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgIGdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNzSGFuZGxlcihyZXNv',
  'bHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChFcnJvcihlcnJvci5tZXNzYWdlfHwn6YCa5L+h44Gr5aSx5pWX44GX44G+44GX44Gf44CC',
  'JykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5jdGlvbiBkaWRTYXZlKHRleHQpewogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgp',
  'OwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0aW5nKHRhc2spewogIHNhdmluZz10cnVlO3dyaXRlU2VxdWVuY2Ur',
  'KzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1mYWxzZTt9Cn0KY29uc3QgZmllbGRMYWJlbHM9e2NvZGU6J+WVhuWTgUlEJyxuYW1lOifl',
  'lYblk4HlkI0nLHBsYXRmb3JtOifosqnlo7LlhYgnLHN0b3JlOifnmbrpgIHloLTmiYAnLG1ldGhvZDon55m66YCB5pa55rOVJywKICBwYXR0ZXJuTmFtZTon',
  '6YCB5paZ44OR44K/44O844OzJyxsb2NhdGlvbjon5L+d566h5aC05omAJyxpbnN0cnVjdGlvbnM6J+eZuumAgeODoeODoicscGhvdG9Vcmw6J+WVhuWTgeWG',
  'meecn1VSTCcscm91dGU6J+eZuumAgeODq+ODvOODq+ODu+OCueODhuODvOOCv+OCueODu1FS55S75YOPJywKICBwbGFjZXM6J+eZuumAgeWgtOaJgOS4gOim',
  'pycsbWV0aG9kczon55m66YCB5pa55rOV5LiA6KanJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODq+S4gOimpycscXI6J1FS55S75YOPJ307CmZ1bmN0aW9uIGNv',
  'bmZsaWN0Q2hvaWNlcyhmaWVsZHMsbGF0ZXN0LG1pbmUpewogIGNvbnN0IHNlY3Rpb249ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnc2VjdGlvbicpOwogIGNv',
  'bnN0IGRlc2NyaWJlPXZhbHVlPT52YWx1ZT09bnVsbHx8dmFsdWU9PT0nJz8n77yI56m65qyE77yJJzpBcnJheS5pc0FycmF5KHZhbHVlKQogICAgP3ZhbHVl',
  'Lm1hcChyb3c9PnR5cGVvZiByb3c9PT0nb2JqZWN0Jz9yb3cuc3RvcmUrJyAvICcrcm93Lm1ldGhvZCsnIC8gJytxclJvbGVzW3Jvdy5xckJ5XSsnIC8gJytm',
  'bG93TGFiZWwocm93KTpyb3cpLmpvaW4oJ+OAgScpCiAgICA6U3RyaW5nKHZhbHVlKTsKICBzZWN0aW9uLmlubmVySFRNTD0nPGgzPuWIpeOBruerr+acq+OB',
  'p+abtOaWsOOBleOCjOOBvuOBl+OBnzwvaDM+PHA+6aCF55uu44GU44Go44Gr5q6L44GZ5YaF5a6544KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPicK',
  'ICAgICtmaWVsZHMubWFwKGZpZWxkPT4nPGxhYmVsPicrZmllbGRMYWJlbHNbZmllbGRdCiAgICAgICsnPHNlbGVjdD48b3B0aW9uIHZhbHVlPSJsYXRlc3Qi',
  'PuacgOaWsOOCkuaui+OBmTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9Im1pbmUiPuiHquWIhuOBruWkieabtOOCkumBqeeUqDwvb3B0aW9uPjwvc2VsZWN0Pjwv',
  'bGFiZWw+JwogICAgICArKGZpZWxkPT09J3JvdXRlJz8nPHAgY2xhc3M9InN1YnRsZSI+6Ieq5YiG44Gu55m66YCB44Or44O844Or44KS6YGp55So44GZ44KL',
  '44Go5qKx5YyF5b6F44Gh44Gr5oi744KK44CB55m76Yyy5riI44G/UVLjga/op6PpmaTjgZXjgozjgb7jgZnjgII8L3A+JwogICAgICAgIDpmaWVsZD09PSdx',
  'cic/JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsOOBrlFS55S75YOP44Go44CB5LuK5Zue6YG444KT44Gg55S75YOP44Gu44Gp44Gh44KJ44KS5q6L44GZ44GL',
  '6YG45oqe44GX44G+44GZ44CCPC9wPicKICAgICAgICA6JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsO+8micrZXNjKGRlc2NyaWJlKGxhdGVzdFtmaWVsZF0p',
  'KSsnPGJyPuiHquWIhu+8micrZXNjKGRlc2NyaWJlKG1pbmVbZmllbGRdKSkrJzwvcD4nKSkuam9pbignJykKICAgICsnPGJ1dHRvbiBjbGFzcz0icHJpbWFy',
  'eSIgdHlwZT0iYnV0dG9uIj7pgbjmip7jgpLpgannlKg8L2J1dHRvbj4nOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS5iZWZvcmUoc2VjdGlv',
  'bik7CiAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdzZWxlY3QnKS5mb2N1cygpOwogIHJldHVybiBuZXcgUHJvbWlzZShyZXNvbHZlPT57CiAgICBjb25zdCBk',
  'aXNtaXNzZWQ9KCk9PntzZWN0aW9uLnJlbW92ZSgpO3Jlc29sdmUobnVsbCk7fTsKICAgIGRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlz',
  'c2VkLHtvbmNlOnRydWV9KTsKICAgIHNlY3Rpb24ucXVlcnlTZWxlY3RvcignYnV0dG9uJykub25jbGljaz0oKT0+ewogICAgICBjb25zdCBjaG9pY2VzPU9i',
  'amVjdC5mcm9tRW50cmllcyhbLi4uc2VjdGlvbi5xdWVyeVNlbGVjdG9yQWxsKCdzZWxlY3QnKV0ubWFwKChzZWxlY3QsaW5kZXgpPT5bZmllbGRzW2luZGV4',
  'XSxzZWxlY3QudmFsdWVdKSk7CiAgICAgIGRpYWxvZy5yZW1vdmVFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkKTsKICAgICAgc2VjdGlvbi5yZW1v',
  'dmUoKTsKICAgICAgcmVzb2x2ZShjaG9pY2VzKTsKICAgIH07CiAgfSk7Cn0KY29uc3QgY2hhbmdlZEZpZWxkcz0oYmFzZSx2YWx1ZXMpPT5PYmplY3QuZnJv',
  'bUVudHJpZXMoT2JqZWN0LmVudHJpZXModmFsdWVzKS5maWx0ZXIoKFtmaWVsZCx2YWx1ZV0pPT5KU09OLnN0cmluZ2lmeShiYXNlW2ZpZWxkXT8/JycpIT09',
  'SlNPTi5zdHJpbmdpZnkodmFsdWU/PycnKSkpOwphc3luYyBmdW5jdGlvbiBjb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpewogIGNvbnN0IHBhdGNoPWNoYW5n',
  'ZWRGaWVsZHMoYmFzZSxjaGFuZ2VzKTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBsZXQgYmVmb3JlPU9iamVjdC5mcm9tRW50cmllcyhPYmpl',
  'Y3Qua2V5cyhwYXRjaCkubWFwKGZpZWxkPT5bZmllbGQsYmFzZVtmaWVsZF1dKSk7CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdh',
  'aXQgY2FsbCgnc2V0dGluZ3NVcGRhdGUnLHNldHRpbmdzVmVyc2lvbixwYXRjaCxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAg',
  'ICAgICBzZXR0aW5nc1ZlcnNpb249cmVzcG9uc2UudmVyc2lvbjsKICAgICAgICBwcmVmZXJlbmNlcz17Li4ucHJlZmVyZW5jZXMsLi4ucmVzcG9uc2Uuc2V0',
  'dGluZ3MsbG9nOlt7YXQ6RGF0ZS5ub3coKSx0ZXh0fSwuLi5wcmVmZXJlbmNlcy5sb2ddfTsKICAgICAgICBkaWRTYXZlKE9iamVjdC5rZXlzKHBhdGNoKS5s',
  'ZW5ndGg/dGV4dDon5pyA5paw44Gu6Kit5a6a44KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGlmKCFkaWFs',
  'b2cub3BlbilzaG93KCfoqK3lrprjga7nq7blkIjjgpLop6PmsbonLCcnKTsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMocmVz',
  'cG9uc2UuY29uZmxpY3RzLHJlc3BvbnNlLnNldHRpbmdzLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQg',
  'b2YgcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAg',
  'YmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5zZXR0aW5nc1tmaWVsZF07CiAgICAgIH0KICAgIH0KICB9KTsKfQphc3luYyBmdW5jdGlvbiBzYXZlRWRpdChpdGVt',
  'LHZhbHVlcyl7CiAgY29uc3Qge2Zsb3csLi4uZWRpdGFibGV9PXZhbHVlczsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGl0ZW0sZWRpdGFibGUpOwog',
  'IGxldCBiZWZvcmU9ey4uLml0ZW19OwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1h',
  'd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHBhdGNofSwnZWRpdCcsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNl',
  'LmNvbmZsaWN0cyl7CiAgICAgICAgYWNjZXB0SXRlbShyZXNwb25zZSxPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoPyfnmbrpgIHkvp3poLzjgpLmm7TmlrDj',
  'gZfjgb7jgZfjgZ8nOifmnIDmlrDjga7lhoXlrrnjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgY29uc3Qg',
  'ZmllbGRzPXJlc3BvbnNlLmNvbmZsaWN0cy5pbmNsdWRlcygncm91dGUnKT9yZXNwb25zZS5jb25mbGljdHMuZmlsdGVyKGZpZWxkPT5maWVsZCE9PSdzdG9y',
  'ZScmJmZpZWxkIT09J21ldGhvZCcpOnJlc3BvbnNlLmNvbmZsaWN0czsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoZmllbGRz',
  'LHJlc3BvbnNlLml0ZW0scGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiBmaWVsZHMpewogICAgICAg',
  'IGlmKGZpZWxkPT09J3JvdXRlJyl7CiAgICAgICAgICBpZihjaG9pY2VzLnJvdXRlPT09J2xhdGVzdCcpe2RlbGV0ZSBwYXRjaC5zdG9yZTtkZWxldGUgcGF0',
  'Y2gubWV0aG9kO30KICAgICAgICAgIGVsc2Uge3BhdGNoLnN0b3JlPWVkaXRhYmxlLnN0b3JlO3BhdGNoLm1ldGhvZD1lZGl0YWJsZS5tZXRob2Q7fQogICAg',
  'ICAgICAgZm9yKGNvbnN0IG5hbWUgb2YgWydzdG9yZScsJ21ldGhvZCcsJ3N0YXRlJywnc3RhdGVSZXZpc2lvbicsJ3FyUmV2aXNpb24nXSliZWZvcmVbbmFt',
  'ZV09cmVzcG9uc2UuaXRlbVtuYW1lXTsKICAgICAgICB9ZWxzZXsKICAgICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNo',
  'W2ZpZWxkXTsKICAgICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2UuaXRlbVtmaWVsZF07CiAgICAgICAgfQogICAgICB9CiAgICB9CiAgfSk7Cn0KZnVu',
  'Y3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewogIGl0ZW1zPVtpdGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRlbS5pZCldLnNvcnQoKGEsYik9',
  'PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNhdmUodGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxvcGVyYXRpb249J3RyYW5zaXRp',
  'b24nLGJlZm9yZSl7CiAgaWYob3BlcmF0aW9uPT09J3RyYW5zaXRpb24nKXsKICAgIHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+YWNjZXB0',
  'SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHN0YXRlOml0ZW0uc3RhdGV9LG9wZXJhdGlvbixiZWZvcmUp',
  'LHRleHQpKTsKICAgIH1jYXRjaChlcnJvcil7CiAgICAgIGlmKGVycm9yLm1lc3NhZ2UuaW5jbHVkZXMoJ+aTjeS9nOOBl+ebtOOBl+OBpuOBj+OBoOOBleOB',
  'hCcpKXsKICAgICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICAgICAgICBhd2FpdCBzeW5jKHRydWUpOwogICAgICB9CiAgICAgIHRocm93',
  'IGVycm9yOwogICAgfQogIH1lbHNlIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVy',
  'c2lvbj8/MCxpdGVtLG9wZXJhdGlvbiksdGV4dCkpOwp9CmZ1bmN0aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRsZT1yb2xlPT09J2FkbWluJz8n',
  '55m66YCB5L6d6aC8Jzon55m66YCB5a6M5LqGJzsKICBjb25zdCB0ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSxpdGVtLnN0b3JlKycgwrcg',
  'JytpdGVtLm1ldGhvZCwn55m66YCB566h55CG44Gn56K66KqN77yaJywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6VDNRWG9u',
  'YWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9pbignXG4nKTsKICBjb25zdCBs',
  'aW5rPSdodHRwczovL2xpbmUubWUvUi9zaGFyZT90ZXh0PScrZW5jb2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJTkXjgaflhbHmnIknLCc8cD5M',
  'SU5F44Gn6YCB5L+h5YWI44KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8dGV4dGFyZWEgcm93cz0iNiIg',
  'cmVhZG9ubHk+Jytlc2ModGV4dCkrJzwvdGV4dGFyZWE+PC9sYWJlbD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0ic2hhcmUtbGluayIgdGFyZ2V0',
  'PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciIgaHJlZj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwvYT4nK2J0bignY29weS1saW5l',
  'Jywn5paH56ug44KS44Kz44OU44O8JykrJzwvZGl2PicpOwogIGNvbnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0ZXh0YXJlYScpOwogIGRpYWxv',
  'Zy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1hY3Rpb249Y29weS1saW5lXScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYygpPT57CiAgICBmaWVsZC5m',
  'b2N1cygpO2ZpZWxkLnNlbGVjdCgpOwogICAgdHJ5e2lmKCFkb2N1bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5hdmlnYXRvci5jbGlwYm9hcmQu',
  'd3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfmlofnq6DjgpLjgrPjg5Tjg7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFsb2cucXVlcnlTZWxlY3Rvcign',
  'LmVycm9yJykudGV4dENvbnRlbnQ9J+mBuOaKnuOBleOCjOOBn+aWh+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOBp+OCs+ODlOODvOOBl+OBpuOB',
  'j+OBoOOBleOBhOOAgic7fQogIH0pOwp9CmZ1bmN0aW9uIGNvbmZpcm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVyKXsKICBzaG93KHRpdGxlLGA8',
  'Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9idXR0b24+PC9mb3JtPmApOwog',
  'IGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0KZnVuY3Rpb24gdXBsb2FkKGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0nd29ya2VyJz8n566h55CG6ICF',
  '44Gr5rih44GZUVLjgpLnmbvpjLInOifnmbrpgIHmi4XlvZPogIXjgavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8oaXRlbSl9PGZvcm0+PGxhYmVs',
  'PlFS55S75YOP77yIUE5H77yPSlBFR++8j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9ImltYWdlIiBhY2NlcHQ9ImltYWdl',
  'L3BuZyxpbWFnZS9qcGVnLGltYWdlL3dlYnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7nlLvlg4/j',
  'gpLkv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBmaWxlPWZvcm0uZWxlbWVudHMu',
  'aW1hZ2UuZmlsZXNbMF07CiAgICBpZighZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhmaWxlLnR5cGUp',
  'fHxmaWxlLnNpemU+NTAwMDAwMCkgdGhyb3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOB',
  'leOBhOOAgicpOwogICAgdHJ5e2NvbnN0IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xvc2UoKTt9CiAgICBjYXRjaHt0',
  'aHJvdyBFcnJvcign55S75YOP44KS6ZaL44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7',
  'fQogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewog',
  'ICAgICAgIGNvbnN0IHJlYWRlcj1uZXcgRmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUoU3RyaW5nKHJlYWRlci5yZXN1',
  'bHQpLnNwbGl0KCcsJylbMV0pOwogICAgICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiqreOBv+i+vOOCgeOBvuOBm+OC',
  'k+OBp+OBl+OBn+OAgicpKTsKICAgICAgICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGxldCBiZWZvcmU9aXRlbTsKICAg',
  'ICAgd2hpbGUodHJ1ZSl7CiAgICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0udmVyc2lvbixmaWxlLnR5cGUs',
  'YmFzZTY0LGJlZm9yZSk7CiAgICAgICAgaWYoIXJlc3VsdC5jb25mbGljdHMpe2FjY2VwdEl0ZW0ocmVzdWx0LCdRUueUu+WDj+OCkuS/neWtmOOBl+OBvuOB',
  'l+OBnycpO3JldHVybjt9CiAgICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoWydxciddLHJlc3VsdC5pdGVtLHt9KTsKICAgICAg',
  'ICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgICAgaWYoY2hvaWNlcy5xcj09PSdsYXRlc3QnKXthY2NlcHRJdGVtKHJlc3VsdC5pdGVtLCfmnIDmlrDjga5R',
  'UueUu+WDj+OCkuS/neaMgeOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgYmVmb3JlPXsuLi5iZWZvcmUscXJSZXZpc2lvbjpyZXN1bHQuaXRlbS5x',
  'clJldmlzaW9ufTsKICAgICAgfQogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gaW1hZ2UoaXRlbSl7CiAgc2hvdygn55m66YCB55SoUVLjgrPjg7zj',
  'g4knLGl0ZW1JbmZvKGl0ZW0pKyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD4nKTsKICBjb25zdCBoZWFkaW5nPWRp',
  'YWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyUmVhZCcsaXRlbS5pZCk7',
  'CiAgICBpZighZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsKICAgIGlmKCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFn',
  'ZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/jgYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPjgIInKTsK',
  'ICAgIGNvbnN0IGltZz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdpbWcnKTsKICAgIGltZy5hbHQ9J+eZuumAgeeUqFFS44Kz44O844OJJzsKICAgIGltZy5z',
  'cmM9J2RhdGE6JytyZXN1bHQubWltZSsnO2Jhc2U2NCwnK3Jlc3VsdC5iYXNlNjQ7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScp',
  'LnJlcGxhY2VXaXRoKGltZyk7CiAgfWNhdGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcuaXNDb25uZWN0ZWQpe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9s',
  'ZT1zdGF0dXNdJykudGV4dENvbnRlbnQ9Jyc7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQogIH0K',
  'fQpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbj1jbG9zZV0nKSYm',
  'IXNhdmluZylkaWFsb2cuY2xvc2UoKTt9KTsKZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NhbmNlbCcsZXZlbnQ9PntpZihzYXZpbmcpZXZlbnQucHJldmVu',
  'dERlZmF1bHQoKTt9KTsKY29uc3QgdHJhbnNpdGlvbnM9ewogIHBhY2s6WydwYWNrZWQnLCfmorHljIXlrozkuoYnLCfmorHljIXlrozkuobjgavjgZnjgosn',
  'XSwKICBzaGlwOlsnZG9uZScsJ+eZuumAgeWujOS6huOBrueiuuiqjScsJ+eZuumAgeWujOS6huOBq+OBmeOCiyddLAogIG5vdGlmeTpbJ25vdGlmaWVkJywn',
  '55m66YCB6YCa55+l44Gu56K66KqNJywn6YCa55+l5riI44G/44Gr44GZ44KLJ10sCiAgY2FuY2VsOlsnY2FuY2VsbGVkJywn55m66YCB5L6d6aC844Gu44Kt',
  '44Oj44Oz44K744OrJywn44Kt44Oj44Oz44K744Or44GZ44KLJ10KfTsKYXN5bmMgZnVuY3Rpb24gYWN0aW9uKGV2ZW50KXsKICBjb25zdCBidXR0b249ZXZl',
  'bnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbl0nKTsKICBpZighYnV0dG9ufHxzYXZpbmcpcmV0dXJuOwogIGNvbnN0IG5hbWU9YnV0dG9uLmRhdGFz',
  'ZXQuYWN0aW9uOwogIGNvbnN0IGl0ZW09aXRlbXMuZmluZChpPT5pLmlkPT09YnV0dG9uLmNsb3Nlc3QoJ1tkYXRhLWlkXScpPy5kYXRhc2V0LmlkKTsKICBp',
  'ZihuYW1lPT09J3N0YXQnKXtmaWx0ZXI9YnV0dG9uLmRhdGFzZXQuZmlsdGVyO2xpbWl0PTI0O3JlbmRlcigpO2FwcC5xdWVyeVNlbGVjdG9yKGBbZGF0YS1m',
  'aWx0ZXI9IiR7ZmlsdGVyfSJdYCkuZm9jdXMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbW9yZScpe2xpbWl0Kz0yNDtyZW5kZXJDYXJkcygpO3JldHVybjt9',
  'CiAgaWYobmFtZT09PSdwbGFjZScpewogICAgc3RvcmVGaWx0ZXI9YnV0dG9uLmRhdGFzZXQucGxhY2U7bGltaXQ9MjQ7CiAgICBmb3IoY29uc3QgY2hvaWNl',
  'IG9mIGFwcC5xdWVyeVNlbGVjdG9yQWxsKCdbZGF0YS1hY3Rpb249cGxhY2VdJykpY2hvaWNlLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmco',
  'Y2hvaWNlPT09YnV0dG9uKSk7CiAgICByZW5kZXJDYXJkcygpO3JldHVybjsKICB9CiAgaWYobmFtZS5zdGFydHNXaXRoKCdzZXR0aW5ncy0nKSl7YXdhaXQg',
  'dXBkYXRlU2V0dGluZyhidXR0b24pO3JldHVybjt9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYo',
  'd29ya2VyUHJldmlldygpJiZuYW1lIT09J3FyJylyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRpdChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0n',
  'cXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndXBsb2Fk',
  'JyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VuZG8nKXsKICAgIGNvbnN0IHByZXZpb3VzPSFp',
  'dGVtLmZsb3cucGFjayYmaXRlbS5zdGF0ZT09PSdkb25lJz8nd2FpdGluZyc6c3RhdHVzZXNbc3RhdHVzZXMuaW5kZXhPZihpdGVtLnN0YXRlKS0xXTsKICAg',
  'IGlmKHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44CMJHtzdGF0ZXNbcHJldmlvdXNdfeOA',
  'jeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXN9LCfnirbmhYvjgpLmiLvj',
  'gZfjgb7jgZfjgZ8nLCd0cmFuc2l0aW9uJyxpdGVtKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRlbSkpe2ZsYXNo',
  'KCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhCcpO3JldHVybjt9CiAgY29u',
  'c3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFjaycpe2F3YWl0IHB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0',
  'fSwn5qKx5YyF5riI44G/44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7cmV0dXJuO30KICBjb25zdCBwcm9tcHQ9bmFtZT09PSdub3RpZnkn',
  'Pyfosqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvvvJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3QoaXRlbSk/J+OB',
  'k+OBruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OBruWVhuWTgeOBrueZuumAgeOBr+WujOS6huOBl+OBvuOB',
  'l+OBn+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7jgZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rpb24odGl0bGUs',
  'YCR7aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNbbmV4dF1944Gr',
  '44GX44G+44GX44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IGxvZ2luPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dpbicpOwpjb25zdCBz',
  'aGVsbD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0',
  'dXMnKTsKZnVuY3Rpb24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7',
  'CiAgaWYocmVzdWx0LnJvbGU9PT0nYWRtaW4nKXsKICAgIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICAgIHByZWZlcmVuY2VzPXsuLi5kZWZh',
  'dWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nfTsKICB9Cn0KYXN5bmMgZnVuY3Rpb24gc3lu',
  'YyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2Vx',
  'dWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2Fp',
  'dCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFk',
  'aWFsb2cub3Blbil7CiAgICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0',
  'aW5nc1ZlcnNpb24hPT0ocmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0',
  'cmluZ2lmeShyZXN1bHQubG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50',
  'LmFjdGl2ZUVsZW1lbnQ/LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJk',
  'cygpOwogICAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ip',
  'e2lmKGFjY291bnQpc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg',
  '44GV44GE44CCJzt9CiAgZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQp',
  'Owp9CmZ1bmN0aW9uIHNpZ25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdO3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oJ3NoaXBwaW5n',
  'LWFydGVyeS1xYS1rZXknKTsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTthcHAucmVwbGFjZUNoaWxkcmVuKCk7c2hlbGwuaGlkZGVuPXRydWU7',
  'CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPXRydWU7CiAgbG9naW4uaGlkZGVuPWZhbHNlO2xvZ2luLmVsZW1lbnRzLmtleS52YWx1',
  'ZT0nJztsb2dpbi5lbGVtZW50cy5rZXkuZm9jdXMoKTsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZS50cmltKCkudG9Mb3dl',
  'ckNhc2UoKTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2Nv',
  'dW50O2ZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzonb3Blbic7CiAgICBxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBz',
  'aG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKCdzaGlwcGluZy1hcnRlcnktcWEta2V5JyxrZXkpOwogICAgbG9naW4uaGlkZGVuPXRy',
  'dWU7c2hlbGwuaGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIGxvZ2luLmVsZW1lbnRzLmtleS52',
  'YWx1ZT0nJzsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVuZGVyKCk7CiAgICBv',
  'cGVuSW1wb3J0KCk7CiAgfWNhdGNoKGVycm9yKXtrZXk9Jyc7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENvbnRlbnQ9ZXJyb3Iu',
  'bWVzc2FnZTt9Cn0KbG9naW4uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7Y29uc3Qg',
  'YnV0dG9uPWxvZ2luLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpOwogIGJ1dHRvbi5kaXNhYmxlZD10cnVlO2xvZ2luLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFs',
  'ZXJ0XScpLnRleHRDb250ZW50PScnOwogIHRyeXthd2FpdCBzaWduSW4obG9naW4uZWxlbWVudHMua2V5LnZhbHVlKTt9ZmluYWxseXtidXR0b24uZGlzYWJs',
  'ZWQ9ZmFsc2U7fQp9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcp',
  'c2lnbk91dCgpO30pOwpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3luYyh0cnVlKSk7CnJv',
  'bGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57CiAgaWYoYWNj',
  'b3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1lfHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6J29wZW4n',
  'O3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZl',
  'bnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRM',
  'aXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDty',
  'ZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtm',
  'aWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBv',
  'cGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZl',
  'PWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291',
  'bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJy',
  'b3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChm',
  'cmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01h',
  'bnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0p',
  'KTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB5aC05omA44KS6YG4',
  '5oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5k',
  'ZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5w',
  'YXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwogICAgY29uc3QgcXVh',
  'bnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0',
  'ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJu',
  'IGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytp',
  'dGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAn',
  'K3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNb',
  'cmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFy',
  'Y2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVn',
  'ZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAg',
  'IChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxh',
  'YmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0p',
  'LmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jyty',
  'b3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48',
  'L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1d',
  'KTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBj',
  'bGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjjgpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hh',
  'bmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7mmI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjk',
  'vp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorjga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxT',
  'YXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianj',
  'ga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsKICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarl',
  'j7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsnIMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5',
  '44Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQubWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykp',
  'Kyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4nK3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBj',
  'b25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVs',
  'ZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBxdWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJj',
  'ZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFwKChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsK',
  'ICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2',
  'YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOCkumBuOaKniddLC4uLmNob2ljZXNdLHBsYWNl',
  'LnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3VnZ2VzdGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2ljZXMubGVuZ3RoPT09MSltZXRob2QudmFsdWU9',
  'Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVwZGF0ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1xdWFudGl0aWVzKCk7CiAgICBncmlkLmZvckVh',
  'Y2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qgc2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGluZGV4KzEpXTsKICAgICAgaWYoIXNlbGVjdCly',
  'ZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4ubmV3IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0ZW0saSk9PnJvd1tpXT4wJiZpdGVtLnBob3Rv',
  'VXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVsXV06W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90b3Muc29tZSgoW3VybF0pPT51cmw9PT1zZWxl',
  'Y3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3NbMF0/LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCflhpnnnJ/jgarj',
  'gZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAg',
  'Zm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3RhcnRzV2l0aCgncS0nKSl1cGRhdGVQaG90b3Mo',
  'KTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRlUGhvdG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJyZW50PT57CiAgICBjb25zdCBudW1iZXJzPVsu',
  'Li5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxsKCdwYXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25zdCBwaG90b3M9QXJyYXkuZnJvbSh7bGVuZ3Ro',
  'OnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5mb3JtLmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFsdWU/PycnKTsKICAgIGF3YWl0IHVwZGF0aW5n',
  'KGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50LHtudW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRp',
  'dGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhvZDptZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVudC5lbGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1',
  'ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRlZC5tYXAoaXRlbT0+aXRlbS5pZCkpOwogICAg',
  'ICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4uaXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhhcyhpdGVtLmlkKSldLnNvcnQoKGEsYik9PmIu',
  'Y3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVz',
  'dWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7nmbrpgIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxlbmd0aCsn5Lu255m76Yyy44GX44G+44GX44Gf',
  'Jzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFn',
  'bWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5nLmxlbmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291bnQpe3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29n',
  'bGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxhZnRlcik7CiAgICB9KTsK',
  'ICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9y',
  'dHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBlbmRpbmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29wZW5BcnRlcnlJbXBvcnQocGVuZGluZ0ltcG9y',
  'dC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBkcmFmdD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0LmxvYWRpbmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRp',
  'bmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdnZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0ZScse3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhv',
  'ZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJhZnQucGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJbXBvcnQ9PT1kcmFmdCYmYWNjb3VudD09PSdh',
  'ZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24pOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJy',
  'b3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQubG9hZGluZz1mYWxzZTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRpb24obG9jYXRpb249PnsK',
  'ICBjb25zdCB2YWx1ZT1sb2NhdGlvbi5oYXNoOwogIGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUu',
  'c2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7j',
  'gb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAg',
  'ICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBF',
  'cnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9',
  'Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAg',
  'fQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9',
  'SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRh',
  'dGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJv',
  'dyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZhbHVlPT50eXBlb2YgdmFsdWU9PT0n',
  'c3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAgcGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJZDpkYXRhLnNvdXJjZU9yZGVySWQs',
  'Y29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGludChkYXRhLnN0b3JlKSxtZXRob2Q6',
  'aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAg',
  'IG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7j',
  'gZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0pOwpjb25zdCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKCdzaGlwcGluZy1hcnRlcnktcWEta2V5Jyk7',
  'CmlmKHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7',
  'CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0',
  'PjwvYm9keT48L2h0bWw+Cg=='
].join('');
