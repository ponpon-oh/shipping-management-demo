const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes'];

function doGet() {
  return HtmlService.createHtmlOutput(Utilities.newBlob(Utilities.base64Decode(APP_HTML)).getDataAsString('UTF-8'))
    .setTitle('発送管理｜Artery連携検証')
    .setFaviconUrl('https://raw.githubusercontent.com/ponpon-oh/shipping-management-demo/artery-validation/parcel-icon.png')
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
function accessLinks(key) {
  if(context_(key).role!=='admin')throw Error('管理者のみアクセスURLを表示できます。');
  const props=PropertiesService.getScriptProperties();
  return {admin:props.getProperty('QA_ADMIN_KEY'),worker:props.getProperty('QA_WORKER_KEY')};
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
  'b24+PC9uYXY+PC9kaXY+PC9oZWFkZXI+CjxtYWluPjxzZWN0aW9uIGlkPSJsb2dpbiIgY2xhc3M9ImNhcmQiPjxoMT7nmbrpgIHnrqHnkIbjgavjg63jgrDj',
  'gqTjg7M8L2gxPjxwPuWFseacieOBleOCjOOBn+OCouOCr+OCu+OCuVVSTOOCkumWi+OBhOOBpuOBj+OBoOOBleOBhOOAgjwvcD48cCByb2xlPSJhbGVydCIg',
  'Y2xhc3M9ImVycm9yIj48L3A+PC9zZWN0aW9uPgo8c2VjdGlvbiBpZD0ic2hlbGwiIGhpZGRlbj48ZGl2IGNsYXNzPSJ0b29sYmFyIj48c3Ryb25nIGlkPSJh',
  'Y3RvciI+PC9zdHJvbmc+PGJ1dHRvbiBpZD0ic3luYyI+5pyA5paw44Gr44GZ44KLPC9idXR0b24+PGJ1dHRvbiBpZD0ibG9nb3V0Ij7jg63jgrDjgqLjgqbj',
  'g4g8L2J1dHRvbj48c3BhbiBpZD0ic3luYy1zdGF0dXMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3NwYW4+PC9kaXY+PHAgY2xhc3M9',
  'Im5vdGljZSI+QXJ0ZXJ56YCj5pC644Gu5qSc6Ki85bCC55So44Gn44GZ44CC5p6256m644Gu5ZWG5ZOB44Gg44GR44Gn56K66KqN44GX44Gm44GP44Gg44GV',
  '44GE44CCPC9wPjxkaXYgaWQ9ImFwcCI+PC9kaXY+PC9zZWN0aW9uPjwvbWFpbj4KPGRpdiBpZD0ic3RhdHVzIiByb2xlPSJzdGF0dXMiPjwvZGl2PjxkaWFs',
  'b2cgaWQ9ImRpYWxvZyIgYXJpYS1sYWJlbGxlZGJ5PSJkaWFsb2ctdGl0bGUiPjwvZGlhbG9nPgo8c2NyaXB0IHR5cGU9Im1vZHVsZSI+Y29uc3Qgc3RvcmVz',
  'ID0gWyfjgrvjg5bjg7PjgqTjg6zjg5bjg7MnLCfjg5XjgqHjg5/jg6rjg7zjg57jg7zjg4gnLCfjg63jg7zjgr3jg7MnLCfjg53jgrnjg4jmipXlh70nXTsK',
  'Y29uc3QgcGxhdGZvcm1zID0gWyfjg6Hjg6vjgqvjg6onLCfjg6Hjg6vjgqvjg6pTaG9wcycsJ+ODpOODleOCquOCrycsJ+OBneOBruS7liddOwpjb25zdCBz',
  'dGF0ZXMgPSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+aiseWMhea4iOOBvycsZG9uZTon55m66YCB5riI44G/Jyxub3RpZmllZDon44OV44Oq',
  '44Oe44K144Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBzdGF0dXNlcyA9IFsnd2FpdGluZycs',
  'J3BhY2tlZCcsJ2RvbmUnLCdub3RpZmllZCddOwpjb25zdCBpc1NoaXBwZWQgPSBpdGVtID0+IFsnZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5z',
  'dGF0ZSk7CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0aW5nJywncGFja2VkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBkaWFsb2cgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGlj',
  'ZSA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMnKTsKY29uc3Qgcm9sZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKY29uc3Qg',
  'TE9HSU5fU1RPUkFHRT0nc2hpcHBpbmctYXJ0ZXJ5LXFhLWtleSc7CmNvbnN0IExPR0lOX1VSTD0naHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mv',
  'cy9BS2Z5Y2J6cFM2cHFoRnlRaHN2UFBjYXJfQ00tZl84dlZLdy1yZFdRVUF4azRyRE1BQ0thS2ZyeDRuWklLWmhWZWp6RXJhUjBsUS9leGVjJzsKY29uc3Qg',
  'd29ya2VyUHJldmlldz0oKT0+YWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nd29ya2VyJzsKY29uc3QgZGF0ZSA9IG5ldyBJbnRsLkRhdGVUaW1lRm9ybWF0',
  'KCdqYS1KUCcse2RhdGVTdHlsZTonc2hvcnQnLHRpbWVTdHlsZTonc2hvcnQnfSk7CmxldCBwZW5kaW5nSW1wb3J0PW51bGw7CmxldCBpdGVtcz1bXSwgcm9s',
  'ZT0nd29ya2VyJywgYWNjb3VudD1udWxsLCBrZXk9JycsIHNldHRpbmdzVmVyc2lvbj0wLCByZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZSwgd3JpdGVTZXF1ZW5j',
  'ZT0wOwpsZXQgZmlsdGVyID0gcm9sZSA9PT0gJ2FkbWluJyA/ICdhbGwnIDogJ29wZW4nLCBzdG9yZUZpbHRlciA9ICcnLCBxdWVyeSA9ICcnLCBsaW1pdCA9',
  'IDI0OwpsZXQgc2F2aW5nID0gZmFsc2UsIG5vdGljZVRpbWVyOwpjb25zdCBlc2MgPSB2YWx1ZSA9PiBTdHJpbmcodmFsdWUgPz8gJycpLnJlcGxhY2UoL1sm',
  'PD4iJ10vZywgYyA9PiAoeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IGJ0',
  'biA9IChhY3Rpb24sbGFiZWwsc3R5bGU9JycpID0+IGA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249IiR7YWN0aW9ufSIgY2xhc3M9IiR7c3R5',
  'bGV9Ij4ke2xhYmVsfTwvYnV0dG9uPmA7CmNvbnN0IG9wdGlvbnMgPSAodmFsdWVzLGN1cnJlbnQpID0+IHZhbHVlcy5tYXAoKFt2YWx1ZSxsYWJlbF0pID0+',
  'IGA8b3B0aW9uIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiAke3ZhbHVlPT09Y3VycmVudD8nc2VsZWN0ZWQnOicnfT4ke2VzYyhsYWJlbCl9PC9vcHRpb24+YCku',
  'am9pbignJyk7CmNvbnN0IG5vcm1hbGl6ZSA9IHZhbHVlID0+IHZhbHVlLm5vcm1hbGl6ZSgnTkZLQycpLnRvTG93ZXJDYXNlKCk7CmNvbnN0IG5lZWRzUXIg',
  'PSBpdGVtID0+IGlzT3BlbihpdGVtKSAmJiBpdGVtLmZsb3cucXJCeSAhPT0gJ25vbmUnICYmICFpdGVtLnFyOwpjb25zdCBmaWx0ZXJzID0gewogIGFsbDpb',
  'J+OBmeOBueOBpicsICgpID0+IHRydWVdLG9wZW46WyfmnKrnmbrpgIHjgZnjgbnjgaYnLGlzT3Blbl0sCiAgd2FpdGluZzpbc3RhdGVzLndhaXRpbmcsaT0+',
  'aS5zdGF0ZT09PSd3YWl0aW5nJ10scGFja2VkOltzdGF0ZXMucGFja2VkLGk9Pmkuc3RhdGU9PT0ncGFja2VkJ10sCiAgZG9uZTpbc3RhdGVzLmRvbmUsaT0+',
  'aS5zdGF0ZT09PSdkb25lJ10sbm90aWZpZWQ6W3N0YXRlcy5ub3RpZmllZCxpPT5pLnN0YXRlPT09J25vdGlmaWVkJ10sCiAgcXI6WydRUuOCs+ODvOODieac',
  'queZu+mMsicsbmVlZHNRcl0sCiAgbm90aWZpY2F0aW9uOlsn55m66YCB6YCa55+l5pyq5Yem55CGJyxpPT5pLnN0YXRlPT09J2RvbmUnXSxjYW5jZWxsZWQ6',
  'W3N0YXRlcy5jYW5jZWxsZWQsaT0+aS5zdGF0ZT09PSdjYW5jZWxsZWQnXQp9Owpjb25zdCBwb3N0ID0gaXRlbSA9PiBpdGVtLnN0b3JlID09PSAn44Od44K5',
  '44OI5oqV5Ye9JzsKY29uc3Qgc2FmZVVybCA9IHZhbHVlID0+IHsKICB0cnkge2NvbnN0IHVybD1uZXcgVVJMKHZhbHVlKTtyZXR1cm4gWydodHRwOicsJ2h0',
  'dHBzOiddLmluY2x1ZGVzKHVybC5wcm90b2NvbCk/dXJsLmhyZWY6Jyc7fQogIGNhdGNoe3JldHVybiAnJzt9Cn07CmNvbnN0IGJhZGdlcyA9IGl0ZW0gPT4g',
  'JzxzcGFuIGNsYXNzPSJiYWRnZSI+JysoaXRlbS5xcj8nUVLnmbvpjLLmuIjjgb8nOml0ZW0uZmxvdy5xckJ5PT09J25vbmUnPydRUuS4jeimgSc6J1FS5pyq',
  '55m76YyyIMK3ICcrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0pKyc8L3NwYW4+JzsKY29uc3QgZGVmYXVsdHMgPSAoKSA9PiAoe3BsYWNlczpbLi4uc3RvcmVz',
  'XSxtZXRob2RzOlsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJywn',
  '44KG44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddLGxvZzpbXX0pOwpjb25zdCBxclJvbGVzPXth',
  'ZG1pbjon566h55CG6ICFJyx3b3JrZXI6J+eZuumAgeaLheW9k+iAhScsbm9uZTon55m76Yyy5LiN6KaBJ307CmNvbnN0IGRlZmF1bHRGbG93PXN0b3JlPT5z',
  'dG9yZT09PSfjg53jgrnjg4jmipXlh70nP3txckJ5Oid3b3JrZXInLHBhY2s6ZmFsc2V9OntxckJ5OidhZG1pbicscGFjazp0cnVlfTsKY29uc3Qgd2l0aEZs',
  'b3c9aXRlbT0+KHsuLi5pdGVtLGZsb3c6aXRlbS5mbG93Pz97Li4uZGVmYXVsdEZsb3coaXRlbS5zdG9yZSksLi4uKGl0ZW0ucXJSZXF1aXJlZD09PWZhbHNl',
  'JiYhcG9zdChpdGVtKT97cXJCeTonbm9uZSd9Ont9KX19KTsKY29uc3QgZmxvd0xhYmVsPWZsb3c9PmZsb3cucGFjaz8n5qKx5YyF5riI44G/44KS57WM55Sx',
  'Jzon55u05o6l55m66YCB5riI44G/JzsKY29uc3QgZGVmYXVsdFJvdXRlcz0oKT0+WwogIFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OI',
  'J10sWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnXSxbJ+OChuOBhuODkeOCseODg+ODiCcsJ+OC',
  'huOBhuODkeODg+OCryddLFsn44KG44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddCl0uZmxhdE1h',
  'cCgobWV0aG9kcyxpbmRleCk9Pm1ldGhvZHMubWFwKG1ldGhvZD0+KHtzdG9yZTpzdG9yZXNbaW5kZXhdLG1ldGhvZCwuLi5kZWZhdWx0RmxvdyhzdG9yZXNb',
  'aW5kZXhdKX0pKSk7CmxldCBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpfTsKZnVuY3Rpb24gY2FyZChpdGVtKXsK',
  'ICBjb25zdCBhY3Rpb25zID0gW107CiAgaWYoaXRlbS5mbG93LnFyQnk9PT1yb2xlJiYhWydub3RpZmllZCcsJ2NhbmNlbGxlZCddLmluY2x1ZGVzKGl0ZW0u',
  'c3RhdGUpKWFjdGlvbnMucHVzaChidG4oJ3VwbG9hZCcsaXRlbS5xcj8nUVLjgpLlt67jgZfmm7/jgYgnOidRUuOCkueZu+mMsicpKTsKCiAgaWYoaXRlbS5x',
  'cikgYWN0aW9ucy5wdXNoKGJ0bigncXInLCdRUuOCs+ODvOODieihqOekuicscm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1h',
  'cnknOicnKSk7CiAgaWYocm9sZT09PSd3b3JrZXInKXsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1',
  'c2goYnRuKCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFjayYm',
  'aXNPcGVuKGl0ZW0pKSkgYWN0aW9ucy5wdXNoKG5lZWRzUXIoaXRlbSkgPyAnPGJ1dHRvbiBkaXNhYmxlZD7nmbrpgIHlrozkuobvvIhRUuacqueZu+mMsu+8',
  'iTwvYnV0dG9uPicgOiBidG4oJ3NoaXAnLCfnmbrpgIHlrozkuoYnLGl0ZW0ucXI/Jyc6J3ByaW1hcnknKSk7CiAgfWVsc2UgaWYoaXRlbS5zdGF0ZSE9PSdj',
  'YW5jZWxsZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4oJ2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J2RvbmUnKSBhY3Rpb25zLnB1',
  'c2goYnRuKCdub3RpZnknLCfnmbrpgIHpgJrnn6XmuIjjgb/jgavjgZnjgosnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZSE9PSd3YWl0aW5nJykg',
  'YWN0aW9ucy5wdXNoKGJ0bigndW5kbycsJ+eKtuaFi+OCkuaIu+OBmScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2Vs',
  'Jywn44Kt44Oj44Oz44K744OrJywnZGFuZ2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz13b3JrZXJQcmV2aWV3KCk/YWN0aW9ucy5tYXAoaHRtbD0+aHRt',
  'bC5pbmNsdWRlcygnZGF0YS1hY3Rpb249InFyIicpP2h0bWw6aHRtbC5yZXBsYWNlKCc8YnV0dG9uJywnPGJ1dHRvbiBkaXNhYmxlZCcpKTphY3Rpb25zOwog',
  'IHJldHVybiBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAk',
  'e2l0ZW0uc3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRlXX08L3NwYW4+PHNwYW4gY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9k',
  'aXY+CiAgJHtpdGVtLmV4dGVybmFsPy5zb3VyY2U9PT0nYXJ0ZXJ5Jz9gPHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7ZXNjKGl0ZW0uZXh0ZXJuYWwuc291',
  'cmNlT3JkZXJJZCl9IMK3IOiNt+eJqSAke2VzYyhpdGVtLmV4dGVybmFsLnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+JHtlc2MoaXRlbS5uYW1lKX08L2gy',
  'PiR7c2FmZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX0iIHRhcmdl',
  'dD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48L3A+YDoiIn08ZGl2PiR7ZXNj',
  'KGl0ZW0uc3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLnBsYXRmb3JtKX0ke2l0ZW0u',
  'bG9jYXRpb24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVtLnBhdHRlcm5OYW1lID8gYDxk',
  'aXYgY2xhc3M9InN1YnRsZSI+6YCB5paZ44OR44K/44O844OzICR7ZXNjKGl0ZW0ucGF0dGVybk5hbWUpfTwvZGl2PmAgOiAnJ30ke2l0ZW0uaW5zdHJ1Y3Rp',
  'b25zID8gYDxwIGNsYXNzPSJpbnN0cnVjdGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08L3A+YCA6ICcnfTxkaXYgY2xhc3M9ImJhZGdlcyI+JHti',
  'YWRnZXMoaXRlbSl9PC9kaXY+PGRpdiBjbGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcnKX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5jdGlvbiB2',
  'aXNpYmxlSXRlbXMoKXtyZXR1cm4gaXRlbXMuZmlsdGVyKGl0ZW09PnJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpO30KZnVuY3Rp',
  'b24gcmVuZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwog',
  'ICAgdGFiLmhpZGRlbj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7',
  'CiAgfQogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PXdvcmtlclByZXZpZXcoKT8n55m66YCB5ouF5b2T6ICF44OT44Ol',
  '44O877yI6Zay6Kan44Gu44G/77yJJzphY2NvdW50PT09J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRp',
  'bmdzJyl7cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47fQogIGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywn',
  'ZG9uZScsJ3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSByb2xlPT09J2FkbWlu',
  'Jz9bJ2FsbCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOlsnb3BlbicsLi4uY291bnRlcktleXNdOwogIGFwcC5pbm5l',
  'ckhUTUwgPSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumAgeOBmeOCi+WVhuWTgSd9PC9o',
  'MT4ke3JvbGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308L2Rpdj4KICA8ZGl2IGNsYXNz',
  'PSJzdGF0cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9IiR7a2V5fSIgYXJpYS1wcmVz',
  'c2VkPSIke2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIoZmlsdGVyc1trZXldWzFdKS5s',
  'ZW5ndGh95Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xlPSJncm91cCIgYXJpYS1sYWJl',
  'bD0i55m66YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFjZXMsLi4uaXRlbXMubWFwKGk9',
  'Pmkuc3RvcmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJwbGFjZSIgZGF0YS1wbGFjZT0i',
  'Jytlc2ModmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8L2J1dHRvbj4nKS5qb2luKCcn',
  'KX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxhYmVsPSLllYblk4HlkI3jg7vl',
  'lYblk4FJROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtlc2MocXVlcnkpfSI+PHNlbGVj',
  'dCBpZD0ic3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tleSxmaWx0ZXJzW2tleV1bMF1d',
  'KSxmaWx0ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9wPjxkaXYgaWQ9',
  'ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+CmA7CiAgcmVuZGVyQ2FyZHMoKTsKfQpmdW5j',
  'dGlvbiByZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IGFjdGlvbnM9KGtleSxpLGxhYmVsKT0+Wyd1cCcsJ2Rvd24nXS5tYXAoKGRpcmVjdGlvbixpbmRleCk9',
  'PnsKICAgIGNvbnN0IGRpc2FibGVkPWkrKGluZGV4PzE6LTEpPDB8fGkrKGluZGV4PzE6LTEpPj1wcmVmZXJlbmNlc1trZXldLmxlbmd0aDsKICAgIGNvbnN0',
  'IG5hbWU9bGFiZWwrJ+OCkicrKGluZGV4PyfkuIsnOifkuIonKSsn44G456e75YuVJzsKICAgIHJldHVybiAnPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEt',
  'YWN0aW9uPSJzZXR0aW5ncy0nK2RpcmVjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpKyciIGFyaWEtbGFiZWw9IicrZXNjKG5h',
  'bWUpKyciIHRpdGxlPSInK2VzYyhuYW1lKSsnIicrKGRpc2FibGVkPycgZGlzYWJsZWQnOicnKSsnPicrKGluZGV4PyfihpMnOifihpEnKSsnPC9idXR0b24+',
  'JzsKICB9KS5qb2luKCcnKStzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXksaSwn5YmK6Zmk',
  'Jyk7CiAgY29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2VjdGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwvaDI+PHVsIGNsYXNzPSJjYXRhbG9n',
  'Ij4nK3ByZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4nK2FjdGlvbnMoa2V5LGksdmFsdWUp',
  'Kyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9zZWN0aW9uPic7CiAgY29uc3Qgcm91',
  'dGVzPXByZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIsaSk9Pic8bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsnIMK3ICcrZXNjKHIubWV0aG9kKSsn',
  'PC9zdHJvbmc+PGJyPlFS77yaJytxclJvbGVzW3IucXJCeV0rJyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK2FjdGlvbnMoJ3JvdXRlcycsaSxyLnN0',
  'b3JlKyfjg7snK3IubWV0aG9kKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5tYXAoZT0+JzxkaXYgY2xhc3M9ImVu',
  'dHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsKICBhcHAuaW5uZXJIVE1MPSc8aDE+',
  '6Kit5a6aPC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMoJ21ldGhvZHMnLCfnmbrpgIHmlrnm',
  's5UnKSsnPC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844OrPC9oMj48cD7nmbrpgIHloLTmiYDj',
  'g7vmlrnms5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48dWwgY2xhc3M9ImNhdGFsb2ciPicr',
  'cm91dGVzKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/veWKoCcpKyc8L3NlY3Rpb24+PGRl',
  'dGFpbHMgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVuY2VzLmxvZy5sZW5ndGgrJ+S7tu+8',
  'iTwvc3VtbWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+PHNlY3Rpb24gY2xhc3M9',
  'ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44Ki44Kv44K744K5VVJMPC9oMj4nK2J0bignYWNjZXNzLWxpbmtzJywn44Ki44Kv44K744K5VVJM44KS6KGo',
  '56S6JykrJzwvc2VjdGlvbj4nOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5rcygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlua3M9',
  'YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1cm47',
  'CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNjKExP',
  'R0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAgc2hvdygn44Ki44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy44Gr',
  '5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQoJ+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfnmbrp',
  'gIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBvZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlpbnB1',
  'dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgs',
  'bGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9',
  'IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1',
  'dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgY29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1i',
  'YXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumAgeWgtOaJgCcsbWV0aG9kczon55m66YCB5pa55rOVJyxy',
  'b3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNlcyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJz',
  'aXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdzZXR0',
  'aW5ncy1kb3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlvbj09PSdzZXR0aW5ncy11cCc/LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFyZ2V0',
  'Pj1saXN0Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNvcnRlZD1bLi4ubGlzdF07CiAgICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFyZ2V0',
  'XV09W3NvcnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mghuOC',
  'kuWkieabtCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9y',
  'ZSsnIMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAg',
  'aWYoa2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25m',
  'aXJtQWN0aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vj',
  'g7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8',
  'L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAg',
  'Y29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9',
  'PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCfl',
  'hYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/',
  'P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScs',
  'ZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9k',
  'c11dKTsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRz',
  'Kyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkp',
  'Kyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5ZXMn',
  'LCfmorHljIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/J11d',
  'LGN1cnJlbnQucGFjaz8neWVzJzonbm8nKSsnPC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOB',
  'meOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICAgIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBG',
  'b3JtRGF0YShmb3JtKSk7CiAgICAgIGlmKGxpc3Quc29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZyLm1ldGhvZD09PXZh',
  'bHVlcy5tZXRob2QpKXRocm93IEVycm9yKCfjgZPjga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTjgb7jgZnjgIInKTsK',
  'ICAgICAgY29uc3Qgcm91dGU9ey4uLnZhbHVlcyxwYWNrOnZhbHVlcy5wYWNrPT09J3llcyd9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxh',
  'Y2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICBy',
  'ZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1l',
  'PSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0',
  'eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxl',
  'bWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJv',
  'cign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMu',
  'bWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVw',
  'bGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVuZGVyQ2FyZHMoKXsKICBjb25z',
  'dCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnkudHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRlcihpdGVtPT5maWx0ZXJzW2Zp',
  'bHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVtLmNvZGUrJyAnK2l0ZW0ubmFt',
  'ZSkuaW5jbHVkZXMoc2VhcmNoKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2',
  'JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykg',
  'fHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3Rv',
  'cignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5s',
  'ZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBjbGVhclRpbWVv',
  'dXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5jdGlvbiBzaG93',
  'KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9',
  'ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9',
  'ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBgPHA+JHtlc2Mo',
  'aXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7',
  'cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIk',
  'e25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7',
  'ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCddLmluY2x1ZGVz',
  'KG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZlcmVuY2VzLnBsYWNl',
  'cy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNvbmZpZ3VyZWRNZXRo',
  'b2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRob2RzLmZpbHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09',
  'PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRob2QpKTsKZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0IHg9aXRlbXx8ZHJh',
  'ZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB44Or44O844Or',
  '44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVkUGxhY2VzKCksLi4u',
  'KGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3coaXRlbT8n55m66YCB',
  '5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS6L+95YqgJyxg',
  'PGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9k',
  'Pycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWTgUlEJywnY29k',
  'ZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsu',
  'Li5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKHgucGxhdGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8u',
  'c3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4',
  'Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfllYblk4HlhpnnnJ9V',
  'UkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlvbl1d',
  'KX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBu',
  'YW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8',
  'YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFsb2cu',
  'cXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAgY29u',
  'c3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpw',
  'cmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93Rmxv',
  'dz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93PydR',
  'Uu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29u',
  'c3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNob2ljZXMudW5zaGlm',
  'dCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNvbnN0IHNlbGVjdGVk',
  'PWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0aG9kOnVuZGVmaW5l',
  'ZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7CiAgICBzaG93Rmxv',
  'dygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hh',
  'bmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBk',
  'YXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1E',
  'YXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1l',
  'dGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93',
  'IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxv',
  'dz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vj',
  'gpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2',
  'YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRw',
  'czovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9y',
  'ZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/',
  'bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMs',
  'aWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBh',
  'd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJ',
  'ZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo',
  '56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5k',
  'aW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBz',
  'YXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7',
  'CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBo',
  'YW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1',
  'Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZv',
  'cm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25zdCBtZXNzYWdl',
  'PWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsKICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3VibWl0LmRpc2Fi',
  'bGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+',
  'ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9y',
  'KGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9u',
  'IGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rp',
  'b24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNl',
  'O30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumA',
  'geWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAogIHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifkv53nrqHloLTmiYAn',
  'LGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or44O744K544OG44O8',
  '44K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcnLHJvdXRlczon55m6',
  '6YCB44Or44O844Or5LiA6KanJyxxcjonUVLnlLvlg48nfTsKZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7CiAgY29uc3Qg',
  'c2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2YWx1ZT09PScn',
  'PyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUpCiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdz09PSdvYmplY3QnP3Jvdy5zdG9yZSsn',
  'IC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpOnJvdykuam9pbign44CBJykKICAgIDpTdHJpbmco',
  'dmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1MPSc8aDM+5Yil44Gu56uv5pyr44Gn5pu05paw44GV44KM44G+44GX44GfPC9oMz48cD7poIXnm67jgZTjgajj',
  'gavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+JwogICAgK2ZpZWxkcy5tYXAoZmllbGQ9Pic8bGFiZWw+JytmaWVsZExhYmVs',
  'c1tmaWVsZF0KICAgICAgKyc8c2VsZWN0PjxvcHRpb24gdmFsdWU9ImxhdGVzdCI+5pyA5paw44KS5q6L44GZPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0ibWlu',
  'ZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55SoPC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJlbD4nCiAgICAgICsoZmllbGQ9PT0ncm91dGUnPyc8cCBjbGFzcz0i',
  'c3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vjg7zjg6vjgpLpgannlKjjgZnjgovjgajmorHljIXlvoXjgaHjgavmiLvjgorjgIHnmbvpjLLmuIjjgb9RUuOB',
  'r+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4nCiAgICAgICAgOmZpZWxkPT09J3FyJz8nPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw44GuUVLnlLvlg4/jgajj',
  'gIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7jganjgaHjgonjgpLmrovjgZnjgYvpgbjmip7jgZfjgb7jgZnjgII8L3A+JwogICAgICAgIDonPHAgY2xhc3M9',
  'InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVzY3JpYmUobGF0ZXN0W2ZpZWxkXSkpKyc8YnI+6Ieq5YiG77yaJytlc2MoZGVzY3JpYmUobWluZVtmaWVsZF0p',
  'KSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJidXR0b24iPumBuOaKnuOCkumBqeeUqDwvYnV0dG9uPic7',
  'CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLmJlZm9yZShzZWN0aW9uKTsKICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ3NlbGVjdCcpLmZvY3Vz',
  'KCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJlc29sdmU9PnsKICAgIGNvbnN0IGRpc21pc3NlZD0oKT0+e3NlY3Rpb24ucmVtb3ZlKCk7cmVzb2x2ZShudWxs',
  'KTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQse29uY2U6dHJ1ZX0pOwogICAgc2VjdGlvbi5xdWVyeVNlbGVjdG9y',
  'KCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAgICAgIGNvbnN0IGNob2ljZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5zZWN0aW9uLnF1ZXJ5U2VsZWN0b3JB',
  'bGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxpbmRleCk9PltmaWVsZHNbaW5kZXhdLHNlbGVjdC52YWx1ZV0pKTsKICAgICAgZGlhbG9nLnJlbW92ZUV2ZW50',
  'TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQpOwogICAgICBzZWN0aW9uLnJlbW92ZSgpOwogICAgICByZXNvbHZlKGNob2ljZXMpOwogICAgfTsKICB9KTsK',
  'fQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNlLHZhbHVlcyk9Pk9iamVjdC5mcm9tRW50cmllcyhPYmplY3QuZW50cmllcyh2YWx1ZXMpLmZpbHRlcigoW2Zp',
  'ZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5KGJhc2VbZmllbGRdPz8nJykhPT1KU09OLnN0cmluZ2lmeSh2YWx1ZT8/JycpKSk7CmFzeW5jIGZ1bmN0aW9u',
  'IGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhiYXNlLGNoYW5nZXMpOwogIGF3YWl0IHVwZGF0aW5nKGFz',
  'eW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5rZXlzKHBhdGNoKS5tYXAoZmllbGQ9PltmaWVsZCxiYXNlW2ZpZWxk',
  'XV0pKTsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScsc2V0dGluZ3NWZXJzaW9uLHBh',
  'dGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIHNldHRpbmdzVmVyc2lvbj1yZXNwb25zZS52ZXJzaW9uOwogICAg',
  'ICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJlbmNlcywuLi5yZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygpLHRleHR9LC4uLnByZWZlcmVu',
  'Y2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUoT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD90ZXh0OifmnIDmlrDjga7oqK3lrprjgpLkv53mjIHjgZfjgb7j',
  'gZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgaWYoIWRpYWxvZy5vcGVuKXNob3coJ+ioreWumuOBruertuWQiOOCkuino+axuicsJycp',
  'OwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhyZXNwb25zZS5jb25mbGljdHMscmVzcG9uc2Uuc2V0dGluZ3MscGF0Y2gpOwog',
  'ICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiByZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGlmKGNob2ljZXNb',
  'ZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLnNldHRpbmdzW2ZpZWxkXTsKICAg',
  'ICAgfQogICAgfQogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNhdmVFZGl0KGl0ZW0sdmFsdWVzKXsKICBjb25zdCB7ZmxvdywuLi5lZGl0YWJsZX09dmFsdWVz',
  'OwogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoaXRlbSxlZGl0YWJsZSk7CiAgbGV0IGJlZm9yZT17Li4uaXRlbX07CiAgYXdhaXQgdXBkYXRpbmcoYXN5',
  'bmMoKT0+ewogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0',
  'ZW0uaWQscGF0Y2h9LCdlZGl0JyxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBhY2NlcHRJdGVtKHJlc3BvbnNlLE9i',
  'amVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/J+eZuumAgeS+nemgvOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+acgOaWsOOBruWGheWuueOCkuS/neaMgeOBl+OB',
  'vuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBjb25zdCBmaWVsZHM9cmVzcG9uc2UuY29uZmxpY3RzLmluY2x1ZGVzKCdyb3V0ZScp',
  'P3Jlc3BvbnNlLmNvbmZsaWN0cy5maWx0ZXIoZmllbGQ9PmZpZWxkIT09J3N0b3JlJyYmZmllbGQhPT0nbWV0aG9kJyk6cmVzcG9uc2UuY29uZmxpY3RzOwog',
  'ICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhmaWVsZHMscmVzcG9uc2UuaXRlbSxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJl',
  'dHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIGZpZWxkcyl7CiAgICAgICAgaWYoZmllbGQ9PT0ncm91dGUnKXsKICAgICAgICAgIGlmKGNob2ljZXMu',
  'cm91dGU9PT0nbGF0ZXN0Jyl7ZGVsZXRlIHBhdGNoLnN0b3JlO2RlbGV0ZSBwYXRjaC5tZXRob2Q7fQogICAgICAgICAgZWxzZSB7cGF0Y2guc3RvcmU9ZWRp',
  'dGFibGUuc3RvcmU7cGF0Y2gubWV0aG9kPWVkaXRhYmxlLm1ldGhvZDt9CiAgICAgICAgICBmb3IoY29uc3QgbmFtZSBvZiBbJ3N0b3JlJywnbWV0aG9kJywn',
  'c3RhdGUnLCdzdGF0ZVJldmlzaW9uJywncXJSZXZpc2lvbiddKWJlZm9yZVtuYW1lXT1yZXNwb25zZS5pdGVtW25hbWVdOwogICAgICAgIH1lbHNlewogICAg',
  'ICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5p',
  'dGVtW2ZpZWxkXTsKICAgICAgICB9CiAgICAgIH0KICAgIH0KICB9KTsKfQpmdW5jdGlvbiBhY2NlcHRJdGVtKGl0ZW0sdGV4dCl7CiAgaXRlbXM9W2l0ZW0s',
  'Li4uaXRlbXMuZmlsdGVyKGk9PmkuaWQhPT1pdGVtLmlkKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgZGlkU2F2ZSh0ZXh0KTsKfQph',
  'c3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0LG9wZXJhdGlvbj0ndHJhbnNpdGlvbicsYmVmb3JlKXsKICBpZihvcGVyYXRpb249PT0ndHJhbnNpdGlvbicp',
  'ewogICAgdHJ5ewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24s',
  'e2lkOml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0ZX0sb3BlcmF0aW9uLGJlZm9yZSksdGV4dCkpOwogICAgfWNhdGNoKGVycm9yKXsKICAgICAgaWYoZXJyb3Iu',
  'bWVzc2FnZS5pbmNsdWRlcygn5pON5L2c44GX55u044GX44Gm44GP44Gg44GV44GEJykpewogICAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgp',
  'OwogICAgICAgIGF3YWl0IHN5bmModHJ1ZSk7CiAgICAgIH0KICAgICAgdGhyb3cgZXJyb3I7CiAgICB9CiAgfWVsc2UgYXdhaXQgdXBkYXRpbmcoYXN5bmMo',
  'KT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0KZnVuY3Rpb24g',
  'c2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJvbGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozkuoYnOwogIGNvbnN0IHRleHQ9',
  'W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHnkIbjgafnorroqo3vvJonLCdo',
  'dHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFItZVlYRDlWRmJz',
  'OS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnXS5qb2luKCdcbicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3NoYXJlP3RleHQ9JytlbmNvZGVV',
  'UklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOBp+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8',
  'L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90ZXh0YXJlYT48L2xhYmVsPjxk',
  'aXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFyZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIiBocmVmPSIn',
  'K2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicrYnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsnPC9kaXY+Jyk7CiAgY29uc3Qg',
  'ZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRhcmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFjdGlvbj1jb3B5LWxpbmVdJyku',
  'YWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAgICB0cnl7aWYoIWRvY3VtZW50',
  'LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdhdG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aWh+eroOOCkuOCs+ODlOODvOOB',
  'l+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n6YG45oqe44GV44KM44Gf5paH56ug',
  '44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0KZnVuY3Rpb24gY29uZmlybUFj',
  'dGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlwZT0ic3VibWl0',
  'IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1cGxvYWQoaXRl',
  'bSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9k+iAheOBq+a4',
  'oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLnlLvlg4/vvIhQTkfvvI9KUEVH77yPV2ViUOODuzUgTULjgb7jgafv',
  'vIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2UvcG5nLGltYWdlL2pwZWcsaW1hZ2Uvd2VicCIgcmVxdWlyZWQ+PC9sYWJl',
  'bD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OCkuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVG',
  'b3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5pbWFnZS5maWxlc1swXTsKICAgIGlmKCFmaWxlfHwhWydpbWFnZS9wbmcn',
  'LCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8fGZpbGUuc2l6ZT41MDAwMDAwKSB0aHJvdyBFcnJvcignNSBNQuS7peS4',
  'i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7CiAgICB0cnl7Y29uc3QgYml0bWFwPWF3YWl0IGNyZWF0',
  'ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Rocm93IEVycm9yKCfnlLvlg4/jgpLplovjgZHjgb7jgZvjgpPjgafjgZfj',
  'gZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0',
  'IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICAgICAgY29uc3QgcmVhZGVyPW5ldyBGaWxlUmVhZGVyKCk7CiAgICAg',
  'ICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3VsdCkuc3BsaXQoJywnKVsxXSk7CiAgICAgICAgcmVhZGVyLm9uZXJyb3I9',
  'KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJykpOwogICAgICAgIHJlYWRlci5yZWFkQXNEYXRh',
  'VVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgbGV0IGJlZm9yZT1pdGVtOwogICAgICB3aGlsZSh0cnVlKXsKICAgICAgICBjb25zdCByZXN1bHQ9YXdhaXQg',
  'Y2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxiYXNlNjQsYmVmb3JlKTsKICAgICAgICBpZighcmVzdWx0LmNvbmZsaWN0',
  'cyl7YWNjZXB0SXRlbShyZXN1bHQsJ1FS55S75YOP44KS5L+d5a2Y44GX44G+44GX44GfJyk7cmV0dXJuO30KICAgICAgICBjb25zdCBjaG9pY2VzPWF3YWl0',
  'IGNvbmZsaWN0Q2hvaWNlcyhbJ3FyJ10scmVzdWx0Lml0ZW0se30pOwogICAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgICBpZihjaG9pY2VzLnFy',
  'PT09J2xhdGVzdCcpe2FjY2VwdEl0ZW0ocmVzdWx0Lml0ZW0sJ+acgOaWsOOBrlFS55S75YOP44KS5L+d5oyB44GX44G+44GX44GfJyk7cmV0dXJuO30KICAg',
  'ICAgICBiZWZvcmU9ey4uLmJlZm9yZSxxclJldmlzaW9uOnJlc3VsdC5pdGVtLnFyUmV2aXNpb259OwogICAgICB9CiAgICB9KTsKICB9KTsKfQphc3luYyBm',
  'dW5jdGlvbiBpbWFnZShpdGVtKXsKICBzaG93KCfnmbrpgIHnlKhRUuOCs+ODvOODiScsaXRlbUluZm8oaXRlbSkrJzxwIHJvbGU9InN0YXR1cyI+55S75YOP',
  '44KS6Kqt44G/6L6844G/5Lit4oCmPC9wPicpOwogIGNvbnN0IGhlYWRpbmc9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2ctdGl0bGUnKTsKICB0cnl7',
  'CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgncXJSZWFkJyxpdGVtLmlkKTsKICAgIGlmKCFkaWFsb2cub3Blbnx8IWhlYWRpbmcuaXNDb25uZWN0ZWQp',
  'cmV0dXJuOwogICAgaWYoIVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhyZXN1bHQubWltZSkpdGhyb3cgRXJyb3Io',
  'J+eUu+WDj+W9ouW8j+OBjOato+OBl+OBj+OBguOCiuOBvuOBm+OCk+OAgicpOwogICAgY29uc3QgaW1nPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2ltZycp',
  'OwogICAgaW1nLmFsdD0n55m66YCB55SoUVLjgrPjg7zjg4knOwogICAgaW1nLnNyYz0nZGF0YTonK3Jlc3VsdC5taW1lKyc7YmFzZTY0LCcrcmVzdWx0LmJh',
  'c2U2NDsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNdJykucmVwbGFjZVdpdGgoaW1nKTsKICB9Y2F0Y2goZXJyb3IpewogICAgaWYo',
  'aGVhZGluZy5pc0Nvbm5lY3RlZCl7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS50ZXh0Q29udGVudD0nJztkaWFsb2cucXVlcnlTZWxl',
  'Y3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9ZXJyb3IubWVzc2FnZTt9CiAgfQp9CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9Pntp',
  'ZihldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uPWNsb3NlXScpJiYhc2F2aW5nKWRpYWxvZy5jbG9zZSgpO30pOwpkaWFsb2cuYWRkRXZlbnRM',
  'aXN0ZW5lcignY2FuY2VsJyxldmVudD0+e2lmKHNhdmluZylldmVudC5wcmV2ZW50RGVmYXVsdCgpO30pOwpjb25zdCB0cmFuc2l0aW9ucz17CiAgcGFjazpb',
  'J3BhY2tlZCcsJ+aiseWMheWujOS6hicsJ+aiseWMheWujOS6huOBq+OBmeOCiyddLAogIHNoaXA6Wydkb25lJywn55m66YCB5a6M5LqG44Gu56K66KqNJywn',
  '55m66YCB5a6M5LqG44Gr44GZ44KLJ10sCiAgbm90aWZ5Olsnbm90aWZpZWQnLCfnmbrpgIHpgJrnn6Xjga7norroqo0nLCfpgJrnn6XmuIjjgb/jgavjgZnj',
  'gosnXSwKICBjYW5jZWw6WydjYW5jZWxsZWQnLCfnmbrpgIHkvp3poLzjga7jgq3jg6Pjg7Pjgrvjg6snLCfjgq3jg6Pjg7Pjgrvjg6vjgZnjgosnXQp9Owph',
  'c3luYyBmdW5jdGlvbiBhY3Rpb24oZXZlbnQpewogIGNvbnN0IGJ1dHRvbj1ldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uXScpOwogIGlmKCFi',
  'dXR0b258fHNhdmluZylyZXR1cm47CiAgY29uc3QgbmFtZT1idXR0b24uZGF0YXNldC5hY3Rpb247CiAgY29uc3QgaXRlbT1pdGVtcy5maW5kKGk9PmkuaWQ9',
  'PT1idXR0b24uY2xvc2VzdCgnW2RhdGEtaWRdJyk/LmRhdGFzZXQuaWQpOwogIGlmKG5hbWU9PT0nc3RhdCcpe2ZpbHRlcj1idXR0b24uZGF0YXNldC5maWx0',
  'ZXI7bGltaXQ9MjQ7cmVuZGVyKCk7YXBwLnF1ZXJ5U2VsZWN0b3IoYFtkYXRhLWZpbHRlcj0iJHtmaWx0ZXJ9Il1gKS5mb2N1cygpO3JldHVybjt9CiAgaWYo',
  'bmFtZT09PSdtb3JlJyl7bGltaXQrPTI0O3JlbmRlckNhcmRzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3BsYWNlJyl7CiAgICBzdG9yZUZpbHRlcj1idXR0',
  'b24uZGF0YXNldC5wbGFjZTtsaW1pdD0yNDsKICAgIGZvcihjb25zdCBjaG9pY2Ugb2YgYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJ1tkYXRhLWFjdGlvbj1wbGFj',
  'ZV0nKSljaG9pY2Uuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhjaG9pY2U9PT1idXR0b24pKTsKICAgIHJlbmRlckNhcmRzKCk7cmV0dXJu',
  'OwogIH0KICBpZihuYW1lLnN0YXJ0c1dpdGgoJ3NldHRpbmdzLScpKXthd2FpdCB1cGRhdGVTZXR0aW5nKGJ1dHRvbik7cmV0dXJuO30KICBpZihuYW1lPT09',
  'J2FjY2Vzcy1saW5rcycpe2F3YWl0IHNob3dBY2Nlc3NMaW5rcygpO3JldHVybjt9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZigh',
  'aXRlbSlyZXR1cm47CiAgaWYod29ya2VyUHJldmlldygpJiZuYW1lIT09J3FyJylyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRpdChpdGVtKTtyZXR1',
  'cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShpdGVtKTtyZXR1cm47fQog',
  'IGlmKG5hbWU9PT0ndXBsb2FkJyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VuZG8nKXsKICAg',
  'IGNvbnN0IHByZXZpb3VzPSFpdGVtLmZsb3cucGFjayYmaXRlbS5zdGF0ZT09PSdkb25lJz8nd2FpdGluZyc6c3RhdHVzZXNbc3RhdHVzZXMuaW5kZXhPZihp',
  'dGVtLnN0YXRlKS0xXTsKICAgIGlmKHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44CMJHtz',
  'dGF0ZXNbcHJldmlvdXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlv',
  'dXN9LCfnirbmhYvjgpLmiLvjgZfjgb7jgZfjgZ8nLCd0cmFuc2l0aW9uJyxpdGVtKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5l',
  'ZWRzUXIoaXRlbSkpe2ZsYXNoKCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOB',
  'hCcpO3JldHVybjt9CiAgY29uc3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFjaycpe2F3YWl0IHB1dCh7',
  'Li4uaXRlbSxzdGF0ZTpuZXh0fSwn5qKx5YyF5riI44G/44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7cmV0dXJuO30KICBjb25zdCBwcm9t',
  'cHQ9bmFtZT09PSdub3RpZnknPyfosqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvvvJ8nOm5hbWU9PT0nc2hp',
  'cCc/KHBvc3QoaXRlbSk/J+OBk+OBruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OBruWVhuWTgeOBrueZuumA',
  'geOBr+WujOS6huOBl+OBvuOBl+OBn+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7jgZnjgYvvvJ8nOwogIGNv',
  'bmZpcm1BY3Rpb24odGl0bGUsYCR7aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSxg',
  'JHtzdGF0ZXNbbmV4dF1944Gr44GX44G+44GX44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IGxvZ2luPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyNsb2dpbicpOwpjb25zdCBzaGVsbD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rpb24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5j',
  'cmVhdGVkLWEuY3JlYXRlZCk7CiAgaWYocmVzdWx0LnJvbGU9PT0nYWRtaW4nKXsKICAgIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICAgIHBy',
  'ZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nfTsKICB9Cn0K',
  'YXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3Blbily',
  'ZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAg',
  'IGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2Vx',
  'dWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAgICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShy',
  'ZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0ocmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVu',
  'Y2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQubG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBp',
  'Zih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3Nl',
  'dHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAg',
  'IH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN',
  '6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNT',
  'dGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNpZ25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdOwogIHNlc3Npb25TdG9yYWdl',
  'LnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgdHJ5e2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fQog',
  'IGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKICBsb2dpbi5oaWRkZW49ZmFsc2U7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENv',
  'bnRlbnQ9Jyc7Cn0KYXN5bmMgZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwo',
  'J3NuYXBzaG90Jyk7CiAgICBhY2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6J29wZW4nOwogICAg',
  'cXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vzc2lvblN0b3JhZ2Uuc2V0SXRlbShMT0dJ',
  'Tl9TVE9SQUdFLGtleSk7CiAgICB0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpO31jYXRjaChlcnJvcil7fQogICAgbG9naW4u',
  'aGlkZGVuPXRydWU7c2hlbGwuaGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIHN5bmNTdGF0dXMu',
  'dGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVuZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgICByZXR1cm4g',
  'dHJ1ZTsKICB9Y2F0Y2goZXJyb3IpewogICAgc2lnbk91dCgpOwogICAgbG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENvbnRlbnQ9',
  'J+OCouOCr+OCu+OCuVVSTOOCkueiuuiqjeOBl+OBpuOAgeOCguOBhuS4gOW6pumWi+OBhOOBpuOBj+OBoOOBleOBhOOAgic7CiAgICByZXR1cm4gZmFsc2U7',
  'CiAgfQp9CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXNpZ25PdXQo',
  'KTt9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JF',
  'YWNoKG5hbWU9PmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0n',
  'YWRtaW4nfHxyb2xlPT09bmFtZXx8c2F2aW5nKXJldHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJztxdWVyeT0n',
  'JztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVu',
  'ZXIoJ2NsaWNrJyxldmVudD0+YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIo',
  'J2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2Fy',
  'ZHMoKTt9fSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2',
  'ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24gb3BlbkFydGVy',
  'eUltcG9ydChmcmFnbWVudCl7CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2ZT1rZXk7CiAg',
  'dHJ5ewogICAgY29uc3QgZGF0YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2NvdW50PT09J2Fk',
  'bWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVycm9yKXtmbGFz',
  'aChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQs',
  'ZGF0YSl7CiAgY29uc3Qge3BheWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNNYW51YWw9YXNz',
  'aWdubWVudD09PW51bGw7CiAgY29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxdKSk7CiAgY29u',
  'c3Qgcm91dGVTdG9yZXM9Y29uZmlndXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumAgeWgtOaJgOOCkumBuOaKniddLC4u',
  'LnJvdXRlU3RvcmVzLm1hcCh2PT5bdix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVsdD0obnVtYmVyLGluZGV4KT0+YXNz',
  'aWdubWVudD8uW251bWJlci0xXT8uW2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291',
  'bnR9LChfLGluZGV4KT0+ewogICAgY29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsKICAgIGNvbnN0IHF1YW50aXRpZXM9',
  'cGF5bG9hZC5pdGVtcy5tYXAoKGl0ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSksIGxhYmVsPWVzYyhpdGVtLmxhYmVs',
  'KyfvvIjlhagnK2l0ZW0ucXVhbnRpdHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7CiAgICAgIHJldHVybiBpc01hbnVh',
  'bD8nPGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWluPSIwIiBtYXg9IicraXRlbS5xdWFu',
  'dGl0eSsnIiBzdGVwPSIxIiB2YWx1ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4nK2xhYmVsKycgw5cgJyt2YWx1ZSsn',
  'PC9saT4nOwogICAgfSkuam9pbignJyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcgJytlc2Moc3RhdGVzW3JlY29yZC5z',
  'dGF0ZV0/P3JlY29yZC5zdGF0ZSkrJzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9InBhcmNlbCIgdmFs',
  'dWU9IicrbnVtYmVyKyciIGNoZWNrZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8ZmllbGRzZXQ+PGxlZ2VuZD7ojbfn',
  'iakgJytudW1iZXIrJyDCtyAnK2VzYyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicrc3RhdHVzKwogICAgICAoY2hhbmdl',
  'ZD8nJzppc01hbnVhbD9xdWFudGl0aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQmJiFyZWNvcmQ/JzxsYWJlbD7ku6Po',
  'oajlhpnnnJ88c2VsZWN0IG5hbWU9InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmllbGRzZXQ+JzsKICB9KS5qb2luKCcn',
  'KTsKICBjb25zdCByb3V0ZUZpZWxkcz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUiIHJlcXVpcmVkPicrcm91dGVzKyc8',
  'L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWlyZWQ+PC9zZWxlY3Q+PC9sYWJlbD4n',
  'K2Zvcm1GaWVsZHMoW1sn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQucGF0dGVybk5hbWVdXSk7CiAgY29u',
  'c3Qgc3VibWl0PWNoYW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxidXR0b24gY2xhc3M9InBy',
  'aW1hcnkiIHR5cGU9InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJuaW5nPWNoYW5nZWQ/Jzxw',
  'IGNsYXNzPSJlcnJvciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC5pei5a2Y5L6d6aC844Gv',
  '5LiK5pu444GN44Gb44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29uc3QgYWxsU2F2ZWQ9IWNo',
  'YW5nZWQmJmV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu6I2354mp44Gv55m76Yyy',
  '5riI44G/44Gn44GZ44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye66I2355Wq5Y+3ICcrZXNj',
  'KHBheWxvYWQuc291cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeeOBrueZuumA',
  'geaDheWgse+8micrZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbignIMK3ICcpKSsnPC9wPicr',
  'd2FybmluZythbGxTYXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1cm47CiAgY29uc3QgZm9y',
  'bT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9Zm9ybS5lbGVtZW50c1sn',
  'cm91dGUtbWV0aG9kJ107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9',
  'LChfLG4pPT5wYXlsb2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFsdWUpKSk7CiAgY29uc3Qg',
  'dXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSkubWFwKHZhbHVlPT5bdmFsdWUsdmFs',
  'dWVdKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2VzXSxwbGFjZS52YWx1ZT09',
  'PXN1Z2dlc3Rpb24/LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9kLnZhbHVlPWNob2ljZXNb',
  'MF1bMF07CiAgfTsKICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3JpZC5mb3JFYWNoKChyb3cs',
  'aW5kZXgpPT57CiAgICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFzZWxlY3QpcmV0dXJuOwog',
  'ICAgICBjb25zdCBwaG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRlbS5waG90b1VybD9bW2l0',
  'ZW0ucGhvdG9VcmwsaXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJsPT09c2VsZWN0LnZhbHVl',
  'KT9zZWxlY3QudmFsdWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ55yf44Gq44GXJ10sLi4u',
  'cGhvdG9zXSxjaG9zZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIGZvcm0uYWRk',
  'RXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRlUGhvdG9zKCk7fSk7CiAg',
  'dXBkYXRlTWV0aG9kcygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVtYmVycz1bLi4ubmV3IEZv',
  'cm1EYXRhKGN1cnJlbnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2Fk',
  'LnBhcmNlbENvdW50fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygp',
  'PT57CiAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50OnF1YW50aXRpZXMoKSxz',
  'dG9yZTpwbGFjZS52YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0dGVybk5hbWUudmFsdWUudHJpbSgp',
  'LHBob3Rvc30pOwogICAgICBjb25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAgICAgaXRlbXM9',
  'Wy4uLnJlc3VsdC5jcmVhdGVkLC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQt',
  'YS5jcmVhdGVkKTsKICAgICAgZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJlc3VsdC5jcmVh',
  'dGVkLmxlbmd0aD8nQXJ0ZXJ544Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OBnyc6J+mBuOOC',
  'k+OBoOiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwog',
  'ICAgICBpZihhZnRlci5leGlzdGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29vZ2xlLnNjcmlw',
  'dC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7CiAgfSk7Cn0K',
  'YXN5bmMgZnVuY3Rpb24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBvcnR8fGRpYWxv',
  'Zy5vcGVuKXJldHVybjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBvcnQuZnJhZ21l',
  'bnQpO3JldHVybjt9CiAgY29uc3QgZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsKICBkcmFmdC5sb2FkaW5nPXRydWU7',
  'CiAgdHJ5ewogICAgY29uc3Qgc3VnZ2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFmdC5zdG9yZSxtZXRob2Q6ZHJhZnQu',
  'bWV0aG9kLHBhdHRlcm5OYW1lOmRyYWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQmJmFjY291bnQ9PT0nYWRtaW4nJiZy',
  'b2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3Nh',
  'Z2UpO30KICBmaW5hbGx5e2RyYWZ0LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewogIGlmKHZhbHVlPy5zdGFydHNXaXRo',
  'KCdhcnRlcnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgw',
  'MDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04u',
  'cGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24h',
  'PT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVy',
  'eScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHj',
  'gb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVu',
  'Z3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1l',
  'bnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0',
  'cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7',
  'CiAgICBjb25zdCBoaW50PXZhbHVlPT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAgcGVuZGluZ0lt',
  'cG9ydD17c291cmNlT3JkZXJJZDpkYXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0YS5wbGF0Zm9y',
  'bSwKICAgICAgc3RvcmU6aGludChkYXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBhdHRlcm5OYW1l',
  'KSxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbj',
  'gYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRp',
  'b24oYXN5bmMgKHtoYXNofSk9PnsKICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9rZW49aGFzaC5zbGljZSgnYWNjZXNz',
  'PScubGVuZ3RoKTsKICAgIGlmKC9eW2EtejAtOV17NDB9JC8udGVzdCh0b2tlbikmJmF3YWl0IHNpZ25Jbih0b2tlbikpZ29vZ2xlLnNjcmlwdC5oaXN0b3J5',
  'LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICBlbHNlIGxvZ2luLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PSfjgqLjgq/jgrvj',
  'grlVUkzjgpLnorroqo3jgZfjgabjgIHjgoLjgYbkuIDluqbplovjgYTjgabjgY/jgaDjgZXjgYTjgIInOwogICAgcmV0dXJuOwogIH0KICByZWFkSW1wb3J0',
  'KGhhc2gpOwogIGxldCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3NhdmVkS2V5',
  'PWxvY2FsU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkp',
  'Owp9KTsKc2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlz',
  'aWJpbGl0eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
