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
      if(r.skipNotification!==undefined&&(r.skipNotification!==true||r.pack))throw Error('発送通知不要は、梱包済みを経由しないルールで選択してください。');
      return {store:r.store,method:r.method,...orderFlow_(r)};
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
function orderFlow_(rule) {
  return {qrBy:rule.qrBy,pack:rule.pack,...(rule.skipNotification===true?{skipNotification:true}:{})};
}
function statusUndoTarget_(item,role) {
  const last=item.statusHistory?.[0];
  if(last){
    if(last.kind!=='move'||last.to!==item.state)return null;
    return role==='admin'||last.by==='worker'?last.from:null;
  }
  return role==='admin'?({packed:'waiting',done:item.flow.pack?'packed':'waiting',notified:'done'}[item.state]??null):null;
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
    }else if(before&&['transition','undo'].includes(operation)&&old){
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
        flow:orderFlow_(rule),state:changed?'waiting':old.state,created:old?.created??TS(),qr:changed?null:old.qr,
        qrRevision:(old?.qrRevision??(old?.qr?1:0))+(changed&&old?1:0)};
    }else{
      if(!old||!['transition','undo'].includes(operation))throw Error('発送依頼が見つかりません。');
      if(!STATE.includes(action))throw Error('無効なステータスです。');
      const canShip=old.state===(old.flow.pack?'packed':'waiting')&&(old.flow.qrBy==='none'||old.qr);
      const undoTarget=statusUndoTarget_(old,ctx.role);
      const allowed=operation==='undo'?undoTarget===action:ctx.role==='worker'
        ? (old.state==='waiting'&&old.flow.pack&&action==='packed')||(canShip&&action==='done')
        : (old.state==='done'&&!old.flow.skipNotification&&action==='notified')||undoTarget===action||(['waiting','packed'].includes(old.state)&&action==='cancelled');
      if(!allowed)throw Error('この操作は現在の状態では実行できません。');
      item={...old,state:action};
    }
    item.stateRevision=(old?.stateRevision??0)+(old&&old.state!==item.state?1:0);
    if(!old||old.state!==item.state||((operation==='edit')&&(old.store!==item.store||old.method!==item.method))){
      const kind=!old?'create':operation==='edit'?'route':operation==='undo'||statusUndoTarget_(old,ctx.role)===item.state?'undo':'move';
      item.statusHistory=[{at:TS(),by:ctx.role,from:old?.state??null,to:item.state,kind},...(old?.statusHistory??[])].slice(0,20);
    }
    const result=writeOrder_(ctx,record,item);
    if(old?.qr&&item.qr!==old.qr)trash_(old.qr);
    audit_(ctx,item.code+' · '+(!old?'依頼登録':old.state===item.state?'依頼編集':old.state+' → '+item.state));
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
        store:route.store,method:route.method,patternName,location:'',instructions,photoUrl,flow:orderFlow_(route),
        state:'waiting',created:TS(),qr:null,statusHistory:[{at:TS(),by:'admin',from:null,to:'waiting',kind:'create'}],external:{source:'artery',sourceOrderId:payload.sourceOrderId,parcelGroupId:payload.parcelGroupId,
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
  '44Oe44K144Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBpc1NoaXBwZWQgPSBpdGVtID0+IFsn',
  'ZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0aW5nJywncGFja2VkJ10uaW5jbHVk',
  'ZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBkaWFsb2cgPSBkb2N1bWVudC5xdWVy',
  'eVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGljZSA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMnKTsKY29uc3Qgcm9sZXMgPSBbJ2Fk',
  'bWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKY29uc3QgTE9HSU5fU1RPUkFHRT0nc2hpcHBpbmctYXJ0ZXJ5LXFhLWtleSc7CmNvbnN0IExPR0lOX1VSTD0n',
  'aHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6cFM2cHFoRnlRaHN2UFBjYXJfQ00tZl84dlZLdy1yZFdRVUF4azRyRE1BQ0thS2Zy',
  'eDRuWklLWmhWZWp6RXJhUjBsUS9leGVjJzsKY29uc3Qgd29ya2VyUHJldmlldz0oKT0+YWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nd29ya2VyJzsKY29u',
  'c3QgZGF0ZSA9IG5ldyBJbnRsLkRhdGVUaW1lRm9ybWF0KCdqYS1KUCcse2RhdGVTdHlsZTonc2hvcnQnLHRpbWVTdHlsZTonc2hvcnQnfSk7CmxldCBwZW5k',
  'aW5nSW1wb3J0PW51bGw7CmxldCBpdGVtcz1bXSwgcm9sZT0nd29ya2VyJywgYWNjb3VudD1udWxsLCBrZXk9JycsIHNldHRpbmdzVmVyc2lvbj0wLCByZWZy',
  'ZXNoSW5Qcm9ncmVzcz1mYWxzZSwgd3JpdGVTZXF1ZW5jZT0wOwpsZXQgZmlsdGVyID0gcm9sZSA9PT0gJ2FkbWluJyA/ICdhbGwnIDogJ29wZW4nLCBzdG9y',
  'ZUZpbHRlciA9ICcnLCBxdWVyeSA9ICcnLCBsaW1pdCA9IDI0OwpsZXQgc2F2aW5nID0gZmFsc2UsIG5vdGljZVRpbWVyOwpjb25zdCBlc2MgPSB2YWx1ZSA9',
  'PiBTdHJpbmcodmFsdWUgPz8gJycpLnJlcGxhY2UoL1smPD4iJ10vZywgYyA9PiAoeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZx',
  'dW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IGJ0biA9IChhY3Rpb24sbGFiZWwsc3R5bGU9JycpID0+IGA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0',
  'YS1hY3Rpb249IiR7YWN0aW9ufSIgY2xhc3M9IiR7c3R5bGV9Ij4ke2xhYmVsfTwvYnV0dG9uPmA7CmNvbnN0IG9wdGlvbnMgPSAodmFsdWVzLGN1cnJlbnQp',
  'ID0+IHZhbHVlcy5tYXAoKFt2YWx1ZSxsYWJlbF0pID0+IGA8b3B0aW9uIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiAke3ZhbHVlPT09Y3VycmVudD8nc2VsZWN0',
  'ZWQnOicnfT4ke2VzYyhsYWJlbCl9PC9vcHRpb24+YCkuam9pbignJyk7CmNvbnN0IG5vcm1hbGl6ZSA9IHZhbHVlID0+IHZhbHVlLm5vcm1hbGl6ZSgnTkZL',
  'QycpLnRvTG93ZXJDYXNlKCk7CmNvbnN0IG5lZWRzUXIgPSBpdGVtID0+IGlzT3BlbihpdGVtKSAmJiBpdGVtLmZsb3cucXJCeSAhPT0gJ25vbmUnICYmICFp',
  'dGVtLnFyOwpjb25zdCBmaWx0ZXJzID0gewogIGFsbDpbJ+OBmeOBueOBpicsICgpID0+IHRydWVdLG9wZW46WyfmnKrnmbrpgIHjgZnjgbnjgaYnLGlzT3Bl',
  'bl0sCiAgd2FpdGluZzpbc3RhdGVzLndhaXRpbmcsaT0+aS5zdGF0ZT09PSd3YWl0aW5nJ10scGFja2VkOltzdGF0ZXMucGFja2VkLGk9Pmkuc3RhdGU9PT0n',
  'cGFja2VkJ10sCiAgZG9uZTpbc3RhdGVzLmRvbmUsaT0+aS5zdGF0ZT09PSdkb25lJ10sbm90aWZpZWQ6W3N0YXRlcy5ub3RpZmllZCxpPT5pLnN0YXRlPT09',
  'J25vdGlmaWVkJ10sCiAgcXI6WydRUuOCs+ODvOODieacqueZu+mMsicsbmVlZHNRcl0sCiAgbm90aWZpY2F0aW9uOlsn55m66YCB6YCa55+l5pyq5Yem55CG',
  'JyxpPT5pLnN0YXRlPT09J2RvbmUnJiYhaS5mbG93LnNraXBOb3RpZmljYXRpb25dLGNhbmNlbGxlZDpbc3RhdGVzLmNhbmNlbGxlZCxpPT5pLnN0YXRlPT09',
  'J2NhbmNlbGxlZCddCn07CmNvbnN0IHBvc3QgPSBpdGVtID0+IGl0ZW0uc3RvcmUgPT09ICfjg53jgrnjg4jmipXlh70nOwpjb25zdCBzYWZlVXJsID0gdmFs',
  'dWUgPT4gewogIHRyeSB7Y29uc3QgdXJsPW5ldyBVUkwodmFsdWUpO3JldHVybiBbJ2h0dHA6JywnaHR0cHM6J10uaW5jbHVkZXModXJsLnByb3RvY29sKT91',
  'cmwuaHJlZjonJzt9CiAgY2F0Y2h7cmV0dXJuICcnO30KfTsKY29uc3QgYmFkZ2VzID0gaXRlbSA9PiAnPHNwYW4gY2xhc3M9ImJhZGdlIj4nKyhpdGVtLnFy',
  'PydRUueZu+mMsua4iOOBvyc6aXRlbS5mbG93LnFyQnk9PT0nbm9uZSc/J1FS5LiN6KaBJzonUVLmnKrnmbvpjLIgwrcgJytxclJvbGVzW2l0ZW0uZmxvdy5x',
  'ckJ5XSkrJzwvc3Bhbj4nOwpjb25zdCBkZWZhdWx0cyA9ICgpID0+ICh7cGxhY2VzOlsuLi5zdG9yZXNdLG1ldGhvZHM6WyflroXmgKXkvr8nLCflroXmgKXk',
  'vr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfj',
  'gobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10sbG9nOltdfSk7CmNvbnN0IHFyUm9sZXM9e2FkbWluOifnrqHnkIbogIUnLHdvcmtlcjon55m66YCB',
  '5ouF5b2T6ICFJyxub25lOifnmbvpjLLkuI3opoEnfTsKY29uc3QgZGVmYXVsdEZsb3c9c3RvcmU9PnN0b3JlPT09J+ODneOCueODiOaKleWHvSc/e3FyQnk6',
  'J3dvcmtlcicscGFjazpmYWxzZX06e3FyQnk6J2FkbWluJyxwYWNrOnRydWV9Owpjb25zdCB3aXRoRmxvdz1pdGVtPT4oey4uLml0ZW0sZmxvdzppdGVtLmZs',
  'b3c/P3suLi5kZWZhdWx0RmxvdyhpdGVtLnN0b3JlKSwuLi4oaXRlbS5xclJlcXVpcmVkPT09ZmFsc2UmJiFwb3N0KGl0ZW0pP3txckJ5Oidub25lJ306e30p',
  'fX0pOwpjb25zdCBmbG93TGFiZWw9Zmxvdz0+Zmxvdy5za2lwTm90aWZpY2F0aW9uPyfnm7TmjqXnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrnn6XkuI3opoHv',
  'vIknOmZsb3cucGFjaz8n5qKx5YyF5riI44G/44KS57WM55SxJzon55u05o6l55m66YCB5riI44G/JzsKZnVuY3Rpb24gdW5kb1RhcmdldChpdGVtKXsKICBj',
  'b25zdCBsYXN0PWl0ZW0uc3RhdHVzSGlzdG9yeT8uWzBdOwogIGlmKGxhc3QpcmV0dXJuIGxhc3Qua2luZD09PSdtb3ZlJyYmbGFzdC50bz09PWl0ZW0uc3Rh',
  'dGUmJihyb2xlPT09J2FkbWluJ3x8bGFzdC5ieT09PSd3b3JrZXInKT9sYXN0LmZyb206bnVsbDsKICByZXR1cm4gcm9sZT09PSdhZG1pbic/KHtwYWNrZWQ6',
  'J3dhaXRpbmcnLGRvbmU6aXRlbS5mbG93LnBhY2s/J3BhY2tlZCc6J3dhaXRpbmcnLG5vdGlmaWVkOidkb25lJ31baXRlbS5zdGF0ZV0/P251bGwpOm51bGw7',
  'Cn0KZnVuY3Rpb24gc3RhdHVzTG9nKGl0ZW0pewogIGNvbnN0IGxvZ3M9aXRlbS5zdGF0dXNIaXN0b3J5Pz9bXTsKICBjb25zdCBmb3JtYXQ9ZW50cnk9PmRh',
  'dGUuZm9ybWF0KGVudHJ5LmF0KSsnIMK3ICcrKGVudHJ5LmJ5PT09J3dvcmtlcic/J+eZuumAgeaLheW9k+iAhSc6J+euoeeQhuiAhScpKycgwrcgJysKICAg',
  'IChlbnRyeS5raW5kPT09J2NyZWF0ZSc/J+S+nemgvOeZu+mMsic6ZW50cnkua2luZD09PSdyb3V0ZSc/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6ZW50',
  'cnkua2luZD09PSd1bmRvJz8n54q25oWL44KS5oi744GZJzon54q25oWL44KS5aSJ5pu0JykrCiAgICAnIMK3ICcrKGVudHJ5LmZyb20/c3RhdGVzW2VudHJ5',
  'LmZyb21dKycg4oaSICc6JycpK3N0YXRlc1tlbnRyeS50b107CiAgY29uc3QgbG9nPWxvZ3MubGVuZ3RoPyc8ZGV0YWlscyBjbGFzcz0ic3VidGxlIj48c3Vt',
  'bWFyeT7mk43kvZzjg63jgrAgJytsb2dzLmxlbmd0aCsn5Lu2IMK3ICcrZXNjKGZvcm1hdChsb2dzWzBdKSkrJzwvc3VtbWFyeT48b2w+JysKICAgIGxvZ3Mu',
  'bWFwKGVudHJ5PT4nPGxpPicrZXNjKGZvcm1hdChlbnRyeSkpKyc8L2xpPicpLmpvaW4oJycpKyc8L29sPjwvZGV0YWlscz4nOic8c3BhbiBjbGFzcz0ic3Vi',
  'dGxlIj7mk43kvZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpM8L3NwYW4+JzsKICBjb25zdCB1bmRvPXVuZG9UYXJnZXQoaXRlbSkmJiF3b3JrZXJQcmV2aWV3',
  'KCk/YnRuKCd1bmRvJywn55u05YmN44Gu5pON5L2c44KS5oi744GZJyk6Jyc7CiAgcmV0dXJuICc8ZGl2IGNsYXNzPSJsaW5lIj4nK2xvZyt1bmRvKyc8L2Rp',
  'dj4nOwp9CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn',
  '5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxb',
  'J+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgp',
  'PT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQg',
  'cHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9',
  'IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1',
  'c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7CgogIGlmKGl0ZW0ucXIpIGFjdGlvbnMucHVzaChi',
  'dG4oJ3FyJywnUVLjgrPjg7zjg4nooajnpLonLHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPydwcmltYXJ5JzonJykpOwogIGlmKHJv',
  'bGU9PT0nd29ya2VyJyl7CiAgICBpZihpdGVtLnN0YXRlPT09J3dhaXRpbmcnJiZpdGVtLmZsb3cucGFjaykgYWN0aW9ucy5wdXNoKGJ0bigncGFjaycsJ+ai',
  'seWMheWujOS6hicsJ3ByaW1hcnknKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J3BhY2tlZCd8fCghaXRlbS5mbG93LnBhY2smJmlzT3BlbihpdGVtKSkpIGFj',
  'dGlvbnMucHVzaChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24gZGlzYWJsZWQ+55m66YCB5a6M5LqG77yIUVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRu',
  'KCdzaGlwJywn55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidwcmltYXJ5JykpOwogIH1lbHNlIGlmKGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJyl7CiAgICBh',
  'Y3Rpb25zLnB1c2goYnRuKCdlZGl0Jywn57eo6ZuGJykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9u',
  'KSBhY3Rpb25zLnB1c2goYnRuKCdub3RpZnknLCfnmbrpgIHpgJrnn6XmuIjjgb/jgavjgZnjgosnLCdwcmltYXJ5JykpOwogICAgaWYoaXNPcGVuKGl0ZW0p',
  'KSBhY3Rpb25zLnB1c2goYnRuKCdjYW5jZWwnLCfjgq3jg6Pjg7Pjgrvjg6snLCdkYW5nZXInKSk7CiAgfQogIGNvbnN0IGNvbnRyb2xzPXdvcmtlclByZXZp',
  'ZXcoKT9hY3Rpb25zLm1hcChodG1sPT5odG1sLmluY2x1ZGVzKCdkYXRhLWFjdGlvbj0icXIiJyk/aHRtbDpodG1sLnJlcGxhY2UoJzxidXR0b24nLCc8YnV0',
  'dG9uIGRpc2FibGVkJykpOmFjdGlvbnM7CiAgcmV0dXJuIGA8YXJ0aWNsZSBjbGFzcz0iY2FyZCIgZGF0YS1pZD0iJHtpdGVtLmlkfSI+PGRpdiBjbGFzcz0i',
  'bGluZSI+PHNwYW4gY2xhc3M9ImJhZGdlICR7aXRlbS5zdGF0ZX0iPiR7c3RhdGVzW2l0ZW0uc3RhdGVdfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxlIj4k',
  'e2VzYyhpdGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICAke2l0ZW0uc3RhdGU9PT0nZG9uZScmJml0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9uPyc8cCBjbGFz',
  'cz0ic3VidGxlIj7nmbrpgIHpgJrnn6XkuI3opoE8L3A+JzonJ30ke3N0YXR1c0xvZyhpdGVtKX0KICAke2l0ZW0uZXh0ZXJuYWw/LnNvdXJjZT09PSdhcnRl',
  'cnknP2A8cCBjbGFzcz0ic3VidGxlIj5BcnRlcnkgJHtlc2MoaXRlbS5leHRlcm5hbC5zb3VyY2VPcmRlcklkKX0gwrcg6I2354mpICR7ZXNjKGl0ZW0uZXh0',
  'ZXJuYWwucGFyY2VsSWQpfTwvcD5gOicnfQogIDxoMj4ke2VzYyhpdGVtLm5hbWUpfTwvaDI+JHtzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpP2A8cCBjbGFzcz0i',
  'cGhvdG8iPjxhIGhyZWY9IiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfSIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciI+',
  'JHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9PC9hPjwvcD5gOiIifTxkaXY+JHtlc2MoaXRlbS5zdG9yZSl9IMK3ICR7ZXNjKGl0ZW0ubWV0aG9kKX08',
  'L2Rpdj48ZGl2IGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0ucGxhdGZvcm0pfSR7aXRlbS5sb2NhdGlvbiA/IGAgwrcg5L+d566h5aC05omAICR7ZXNjKGl0',
  'ZW0ubG9jYXRpb24pfWAgOiAnJ308L2Rpdj4KICAke2l0ZW0ucGF0dGVybk5hbWUgPyBgPGRpdiBjbGFzcz0ic3VidGxlIj7pgIHmlpnjg5Hjgr/jg7zjg7Mg',
  'JHtlc2MoaXRlbS5wYXR0ZXJuTmFtZSl9PC9kaXY+YCA6ICcnfSR7aXRlbS5pbnN0cnVjdGlvbnMgPyBgPHAgY2xhc3M9Imluc3RydWN0aW9ucyI+JHtlc2Mo',
  'aXRlbS5pbnN0cnVjdGlvbnMpfTwvcD5gIDogJyd9PGRpdiBjbGFzcz0iYmFkZ2VzIj4ke2JhZGdlcyhpdGVtKX08L2Rpdj48ZGl2IGNsYXNzPSJhY3Rpb25z',
  'Ij4ke2NvbnRyb2xzLmpvaW4oJycpfTwvZGl2PjwvYXJ0aWNsZT5gOwp9CmZ1bmN0aW9uIHZpc2libGVJdGVtcygpe3JldHVybiBpdGVtcy5maWx0ZXIoaXRl',
  'bT0+cm9sZT09PSdhZG1pbid8fGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJyk7fQpmdW5jdGlvbiByZW5kZXIoKXsKICBmb3IoY29uc3QgbmFtZSBvZiByb2xl',
  'cyl7CiAgICBjb25zdCB0YWI9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSk7CiAgICB0YWIuaGlkZGVuPWFjY291bnQhPT0nYWRtaW4nOwogICAg',
  'dGFiLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmcocm9sZT09PW5hbWUpKTsKICB9CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FjdG9y',
  'JykudGV4dENvbnRlbnQ9d29ya2VyUHJldmlldygpPyfnmbrpgIHmi4XlvZPogIXjg5Pjg6Xjg7zvvIjplrLopqfjga7jgb/vvIknOmFjY291bnQ9PT0nYWRt',
  'aW4nPyfnrqHnkIbogIUnOifnmbrpgIHmi4XlvZPogIUnOwogIGlmKHJvbGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygpO3JldHVybjt9CiAgY29u',
  'c3QgY291bnRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRpb24nXTpbJ3dhaXRpbmcn',
  'LCdwYWNrZWQnLCdkb25lJ107CiAgY29uc3QgZmlsdGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snYWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlm',
  'aWVkJywnY2FuY2VsbGVkJ106WydvcGVuJywuLi5jb3VudGVyS2V5c107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDE+JHty',
  'b2xlPT09J2FkbWluJz8n55m66YCB566h55CGJzon55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdhZG1pbic/YnRuKCdhZGQnLCfvvIsg55m6',
  '6YCB5L6d6aC844KS6L+95YqgJywncHJpbWFyeScpOicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2NvdW50ZXJLZXlzLm1hcChrZXk9PmA8YnV0',
  'dG9uIGRhdGEtYWN0aW9uPSJzdGF0IiBkYXRhLWZpbHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09a2V5fSI+JHtmaWx0ZXJzW2tleV1b',
  'MF19PHN0cm9uZz4ke3Zpc2libGVJdGVtcygpLmZpbHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0cm9uZz48L2J1dHRvbj5gKS5qb2luKCcn',
  'KX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJwbGFjZXMiIHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgiPiR7W1snJywn5YWo55m66YCB5YWIJ10s',
  'Li4uWy4uLm5ldyBTZXQoWy4uLnByZWZlcmVuY2VzLnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0ubWFwKHY9Plt2LHZdKV0ubWFwKChbdmFs',
  'dWUsbGFiZWxdKT0+JzxidXR0b24gZGF0YS1hY3Rpb249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkrJyIgYXJpYS1wcmVzc2VkPSInKyhzdG9y',
  'ZUZpbHRlcj09PXZhbHVlKSsnIj4nK2VzYyhsYWJlbCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImZpbHRlcnMiPjxpbnB1',
  'dCBpZD0ic2VhcmNoIiB0eXBlPSJzZWFyY2giIGFyaWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiBwbGFjZWhvbGRlcj0i5ZWG5ZOB',
  '5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHZhbHVlPSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIgYXJpYS1sYWJlbD0i55m66YCB54q25rOB',
  'Ij4ke29wdGlvbnMoZmlsdGVyS2V5cy5tYXAoa2V5PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9zZWxlY3Q+PC9kaXY+CiAgPHAgaWQ9InJl',
  'c3VsdHMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNzPSJjYXJkcyI+PC9kaXY+PGRpdiBpZD0i',
  'bW9yZSIgY2xhc3M9InRvb2xzIj48L2Rpdj4KYDsKICByZW5kZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRlclNldHRpbmdzKCl7CiAgY29uc3QgYWN0aW9u',
  'cz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93biddLm1hcCgoZGlyZWN0aW9uLGluZGV4KT0+ewogICAgY29uc3QgZGlzYWJsZWQ9aSsoaW5kZXg/MTotMSk8',
  'MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2VzW2tleV0ubGVuZ3RoOwogICAgY29uc3QgbmFtZT1sYWJlbCsn44KSJysoaW5kZXg/J+S4iyc6J+S4iicp',
  'Kyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249InNldHRpbmdzLScrZGlyZWN0aW9uKyciIGRhdGEt',
  'a2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2krJyIgYXJpYS1sYWJlbD0iJytlc2MobmFtZSkrJyIgdGl0bGU9IicrZXNjKG5hbWUpKyciJysoZGlzYWJs',
  'ZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/J+KGkyc6J+KGkScpKyc8L2J1dHRvbj4nOwogIH0pLmpvaW4oJycpK3NldHRpbmdCdXR0b24oJ2VkaXQn',
  'LGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLGtleSxpLCfliYrpmaQnKTsKICBjb25zdCBuYW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0',
  'aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrcHJlZmVyZW5jZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4n',
  'PGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrYWN0aW9ucyhrZXksaSx2YWx1ZSkrJzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0',
  'dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLm1hcCgocixpKT0+Jzxs',
  'aT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+UVLvvJonK3FyUm9sZXNbci5xckJ5XSsn',
  'IO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrYWN0aW9ucygncm91dGVzJyxpLHIuc3RvcmUrJ+ODuycrci5tZXRob2QpKyc8L2xpPicpLmpvaW4oJycp',
  'OwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChlPT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNjKGRhdGUuZm9ybWF0KGUuYXQpKSsnIMK3ICcr',
  'ZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFwcC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gxPjxkaXYgY2xhc3M9ImNhcmRzIj4nK25hbWVz',
  'KCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0',
  'aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOBqOOBq1FS55m76Yyy5ouF5b2T44Go6YCy',
  '44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0Jywn',
  'cm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxz',
  'dW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5PicrKGxvZ3N8fCc8cD7mk43kvZzjg63jgrDj',
  'ga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7jgqLjgq/jgrvj',
  'grlVUkw8L2gyPicrYnRuKCdhY2Nlc3MtbGlua3MnLCfjgqLjgq/jgrvjgrlVUkzjgpLooajnpLonKSsnPC9zZWN0aW9uPic7Cn0KYXN5bmMgZnVuY3Rpb24g',
  'c2hvd0FjY2Vzc0xpbmtzKCl7CiAgY29uc3QgYWN0aXZlPWtleTsKICBjb25zdCBsaW5rcz1hd2FpdCBjYWxsKCdhY2Nlc3NMaW5rcycpOwogIGlmKGFjY291',
  'bnQhPT0nYWRtaW4nfHxyb2xlIT09J3NldHRpbmdzJ3x8YWN0aXZlIT09a2V5KXJldHVybjsKICBjb25zdCBmaWVsZD0obGFiZWwsdG9rZW4pPT4nPGxhYmVs',
  'PicrbGFiZWwrJzxpbnB1dCB0eXBlPSJ0ZXh0IiByZWFkb25seSB2YWx1ZT0iJytlc2MoTE9HSU5fVVJMKycjYWNjZXNzPScrdG9rZW4pKyciPjwvbGFiZWw+',
  'JzsKICBzaG93KCfjgqLjgq/jgrvjgrlVUkwnLCc8cD7kvb/jgYbkurrjga7lvbnlibLjgavlkIjjgYZVUkzjgpLlhbHmnInjgZfjgabjgY/jgaDjgZXjgYTj',
  'gII8L3A+JytmaWVsZCgn566h55CG6ICF55SoJyxsaW5rcy5hZG1pbikrZmllbGQoJ+eZuumAgeaLheW9k+iAheeUqCcsbGlua3Mud29ya2VyKSk7CiAgZm9y',
  'KGNvbnN0IGlucHV0IG9mIGRpYWxvZy5xdWVyeVNlbGVjdG9yQWxsKCdpbnB1dCcpKWlucHV0LmFkZEV2ZW50TGlzdGVuZXIoJ2ZvY3VzJywoKT0+aW5wdXQu',
  'c2VsZWN0KCkpOwp9CmZ1bmN0aW9uIHNldHRpbmdCdXR0b24oYWN0aW9uLGtleSxpbmRleCxsYWJlbCl7CiAgcmV0dXJuICc8YnV0dG9uIGRhdGEtYWN0aW9u',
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
  'mbrpgIHmuIjjgb8nXSxbJ25vJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb8nXSxbJ3NraXAnLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOB',
  'v++8iOeZuumAgemAmuefpeS4jeimge+8iSddXSxjdXJyZW50LnNraXBOb3RpZmljYXRpb24/J3NraXAnOmN1cnJlbnQucGFjaz8neWVzJzonbm8nKSsnPC9z',
  'ZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICAgIGhh',
  'bmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7CiAgICAgIGlmKGxpc3Qu',
  'c29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZyLm1ldGhvZD09PXZhbHVlcy5tZXRob2QpKXRocm93IEVycm9yKCfjgZPj',
  'ga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTjgb7jgZnjgIInKTsKICAgICAgY29uc3Qgcm91dGU9ey4uLnZhbHVlcyxw',
  'YWNrOnZhbHVlcy5wYWNrPT09J3llcycsLi4uKHZhbHVlcy5wYWNrPT09J3NraXAnP3tza2lwTm90aWZpY2F0aW9uOnRydWV9Ont9KX07CiAgICAgIHJldHVy',
  'biBwZXJzaXN0KHtyb3V0ZXM6cmVwbGFjZShyb3V0ZSl9LCfnmbrpgIHjg6vjg7zjg6vjgpLkv53lrZgg4oCUICcrcm91dGUuc3RvcmUrJyDCtyAnK3JvdXRl',
  'Lm1ldGhvZCk7CiAgICB9KTsKICAgIHJldHVybjsKICB9CiAgc2hvdyhsYWJlbCsoZW50cnk/J+OCkuWkieabtCc6J+OCkui/veWKoCcpLCc8Zm9ybT48bGFi',
  'ZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InZhbHVlIiB2YWx1ZT0iJytlc2MoZW50cnkpKyciIHJlcXVpcmVkIG1heGxlbmd0aD0iMTAwIj48L2xhYmVsPjxi',
  'dXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewog',
  'ICAgY29uc3QgdmFsdWU9Zm9ybS5lbGVtZW50cy52YWx1ZS52YWx1ZS50cmltKCk7CiAgICBpZighdmFsdWV8fGxpc3Quc29tZSgodixpKT0+aSE9PWluZGV4',
  'JiZ2PT09dmFsdWUpKXRocm93IEVycm9yKCfmnKrnmbvpjLLjga7lkI3np7DjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IHJv',
  'dXRlcz1lbnRyeT9iYXNlLnJvdXRlcy5tYXAocj0+cltmaWVsZF09PT1lbnRyeT97Li4ucixbZmllbGRdOnZhbHVlfTpyKTpiYXNlLnJvdXRlczsKICAgIHJl',
  'dHVybiBwZXJzaXN0KHtba2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVsKyfjgpLkv53lrZgg4oCUICcrdmFsdWUpOwogIH0pOwp9CgpmdW5jdGlv',
  'biByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlzaWJsZUl0ZW1zKCku',
  'ZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3JlKSYmbm9ybWFsaXpl',
  'KGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250',
  'ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGlt',
  'aXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLlvZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsK',
  'ICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZvdW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOih',
  'qOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcnOwp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29u',
  'dGVudD10ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScn',
  'LDMzMDApOwp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYg',
  'Y2xhc3M9ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5',
  'fTxwIGNsYXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8o',
  'aXRlbSl7cmV0dXJuIGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0',
  'aW9uIGZvcm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtj',
  'aG9pY2VzP2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBu',
  'YW1lPSIke25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCdu',
  'YW1lJywnbWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpvaW4oJycpO30KY29uc3QgY29uZmlndXJlZFBsYWNl',
  'cz0oKT0+cHJlZmVyZW5jZXMucGxhY2VzLmZpbHRlcihzdG9yZT0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUp',
  'KTsKY29uc3QgY29uZmlndXJlZE1ldGhvZHM9c3RvcmU9PnByZWZlcmVuY2VzLm1ldGhvZHMuZmlsdGVyKG1ldGhvZD0+cHJlZmVyZW5jZXMucm91dGVzLnNv',
  'bWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUmJnJvdXRlLm1ldGhvZD09PW1ldGhvZCkpOwpmdW5jdGlvbiBlZGl0KGl0ZW0sZHJhZnQsc3VnZ2VzdGlv',
  'bil7CiAgY29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVmZXJlbmNlcy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavo',
  'qK3lrprjgafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4u',
  'LmNvbmZpZ3VyZWRQbGFjZXMoKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBjb25zdCBzdWdnZXN0ZWQ9c3VnZ2VzdGlvbj8uc3Rv',
  'cmU7CiAgc2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifn',
  'mbrpgIHkvp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7lh7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNl',
  'T3JkZXJJZCl9JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQubWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1G',
  'aWVsZHMoW1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBs',
  'YXRmb3JtPz9wbGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oeC5wbGF0Zm9ybT9beC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumA',
  'geWgtOaJgCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVkP1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfn',
  'mbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1lJyx4LnBhdHRl',
  'cm5OYW1lXSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScs',
  'J2xvY2F0aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi',
  '77yI5Lu75oSP77yJPHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9',
  'PC90ZXh0YXJlYT48L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmAp',
  'OwogIGNvbnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3Io',
  'J1tuYW1lPW1ldGhvZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09',
  'aXRlbS5tZXRob2Q/aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2Qu',
  'dmFsdWUpOwogIGNvbnN0IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmll',
  'dycpLnRleHRDb250ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRh',
  'dGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxl',
  'bmd0aCE9PTEpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3RvcmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRo',
  'b2QpOwogICAgY29uc3Qgc2VsZWN0ZWQ9aXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhvZDpzdWdnZXN0ZWQ9PT1wbGFjZS52YWx1ZT9zdWdn',
  'ZXN0aW9uPy5tZXRob2Q6dW5kZWZpbmVkOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5uZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0p',
  'LHNlbGVjdGVkKTsKICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhv',
  'ZC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVtJiYhaXNPcGVuKGl0ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhv',
  'ZC5kaXNhYmxlZD10cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZy',
  'b21FbnRyaWVzKFsuLi5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1ZV0pPT5ba2V5LHZhbHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9y',
  'ZT1wbGFjZS52YWx1ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlmKCF2YWx1ZXMuY29kZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3Jl',
  'fHwhdmFsdWVzLm1ldGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB5ZCN44O755m66YCB5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV',
  '44GE44CCJyk7CiAgICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYoIWZsb3cpdGhyb3cgRXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOC',
  'j+OBm+OBrueZuumAgeODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgdmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBh',
  'Y2s6Zmxvdy5wYWNrfTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwodmFsdWVzLnBob3RvVXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44Gv',
  'IGh0dHA6Ly8g44G+44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihp',
  'dGVtLnN0b3JlIT09dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5tZXRob2QpOwogICAgY29uc3QgbmV4dD1pdGVtID8gey4uLml0ZW0sLi4u',
  'dmFsdWVzLHFyOmNoYW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdlZFJvdXRlJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0',
  'ZW0uc3RhdGV9IDogey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNyZWF0ZWQ6RGF0ZS5ub3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07',
  'CiAgICBpZihkcmFmdCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9y',
  'ZGVyJyxkcmFmdC5zb3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0ZW0ocmVzdWx0Lml0ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjj',
  'gb/jga7nmbrpgIHkvp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajnrqHnkIbjga7nmbrpgIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8n',
  'KTsKICAgICAgfSk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAg',
  'ICB9ZWxzZSBpZihpdGVtKWF3YWl0IHNhdmVFZGl0KGl0ZW0sdmFsdWVzKTsKICAgIGVsc2UgYXdhaXQgcHV0KG5leHQsJ+eZuumAgeS+nemgvOOCkui/veWK',
  'oOOBl+OBvuOBl+OBnycsJ2VkaXQnKTsKICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVy',
  'KCk7fQogIH0pOwp9CmZ1bmN0aW9uIGhhbmRsZUZvcm0oaGFuZGxlcil7CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZv',
  'cm0uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogICAgZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1',
  'cm47CiAgICBjb25zdCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsK',
  'ICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0nJzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJv',
  'cil7CiAgICAgIGNvbnN0IG1lc3NhZ2U9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgic7CiAgICAgIGlmKGRpYWxvZy5v',
  'cGVuKWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1tZXNzYWdlOwogICAgICBlbHNlIGZsYXNoKG1lc3NhZ2UpOwogICAgfQog',
  'ICAgZmluYWxseXtzdWJtaXQuZGlzYWJsZWQ9ZmFsc2U7fQogIH0pOwp9CmZ1bmN0aW9uIGNhbGwobWV0aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJv',
  'bWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICBnb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5k',
  'bGVyKGVycm9yPT5yZWplY3QoRXJyb3IoZXJyb3IubWVzc2FnZXx8J+mAmuS/oeOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4u',
  'YXJncyk7CiAgfSk7Cn0KZnVuY3Rpb24gZGlkU2F2ZSh0ZXh0KXsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFz',
  'aCh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGluZyh0YXNrKXsKICBzYXZpbmc9dHJ1ZTt3cml0ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2so',
  'KTt9ZmluYWxseXtzYXZpbmc9ZmFsc2U7fQp9CmNvbnN0IGZpZWxkTGFiZWxzPXtjb2RlOifllYblk4FJRCcsbmFtZTon5ZWG5ZOB5ZCNJyxwbGF0Zm9ybTon',
  '6LKp5aOy5YWIJyxzdG9yZTon55m66YCB5aC05omAJyxtZXRob2Q6J+eZuumAgeaWueazlScsCiAgcGF0dGVybk5hbWU6J+mAgeaWmeODkeOCv+ODvOODsycs',
  'bG9jYXRpb246J+S/neeuoeWgtOaJgCcsaW5zdHJ1Y3Rpb25zOifnmbrpgIHjg6Hjg6InLHBob3RvVXJsOifllYblk4HlhpnnnJ9VUkwnLHJvdXRlOifnmbrp',
  'gIHjg6vjg7zjg6vjg7vjgrnjg4bjg7zjgr/jgrnjg7tRUueUu+WDjycsCiAgcGxhY2VzOifnmbrpgIHloLTmiYDkuIDopqcnLG1ldGhvZHM6J+eZuumAgeaW',
  'ueazleS4gOimpycscm91dGVzOifnmbrpgIHjg6vjg7zjg6vkuIDopqcnLHFyOidRUueUu+WDjyd9OwpmdW5jdGlvbiBjb25mbGljdENob2ljZXMoZmllbGRz',
  'LGxhdGVzdCxtaW5lKXsKICBjb25zdCBzZWN0aW9uPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ3NlY3Rpb24nKTsKICBjb25zdCBkZXNjcmliZT12YWx1ZT0+',
  'dmFsdWU9PW51bGx8fHZhbHVlPT09Jyc/J++8iOepuuashO+8iSc6QXJyYXkuaXNBcnJheSh2YWx1ZSkKICAgID92YWx1ZS5tYXAocm93PT50eXBlb2Ygcm93',
  'PT09J29iamVjdCc/cm93LnN0b3JlKycgLyAnK3Jvdy5tZXRob2QrJyAvICcrcXJSb2xlc1tyb3cucXJCeV0rJyAvICcrZmxvd0xhYmVsKHJvdyk6cm93KS5q',
  'b2luKCfjgIEnKQogICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5lckhUTUw9JzxoMz7liKXjga7nq6/mnKvjgafmm7TmlrDjgZXjgozjgb7jgZfj',
  'gZ88L2gzPjxwPumgheebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD4nCiAgICArZmllbGRzLm1hcChmaWVs',
  'ZD0+JzxsYWJlbD4nK2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxlY3Q+PG9wdGlvbiB2YWx1ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLmrovjgZk8L29w',
  'dGlvbj48b3B0aW9uIHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLpgannlKg8L29wdGlvbj48L3NlbGVjdD48L2xhYmVsPicKICAgICAgKyhmaWVs',
  'ZD09PSdyb3V0ZSc/JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumAgeODq+ODvOODq+OCkumBqeeUqOOBmeOCi+OBqOaiseWMheW+heOBoeOBq+aI',
  'u+OCiuOAgeeZu+mMsua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CCPC9wPicKICAgICAgICA6ZmllbGQ9PT0ncXInPyc8cCBjbGFzcz0ic3VidGxl',
  'Ij7mnIDmlrDjga5RUueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WDj+OBruOBqeOBoeOCieOCkuaui+OBmeOBi+mBuOaKnuOBl+OBvuOBmeOAgjwv',
  'cD4nCiAgICAgICAgOic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2VzYyhkZXNjcmliZShsYXRlc3RbZmllbGRdKSkrJzxicj7oh6rliIbvvJonK2Vz',
  'YyhkZXNjcmliZShtaW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAgICArJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9ImJ1dHRvbiI+6YG4',
  '5oqe44KS6YGp55SoPC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykuYmVmb3JlKHNlY3Rpb24pOwogIHNlY3Rpb24ucXVlcnlT',
  'ZWxlY3Rvcignc2VsZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21pc2UocmVzb2x2ZT0+ewogICAgY29uc3QgZGlzbWlzc2VkPSgpPT57c2VjdGlv',
  'bi5yZW1vdmUoKTtyZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCx7b25jZTp0cnVlfSk7CiAg',
  'ICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9PnsKICAgICAgY29uc3QgY2hvaWNlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4u',
  'LnNlY3Rpb24ucXVlcnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2VsZWN0LGluZGV4KT0+W2ZpZWxkc1tpbmRleF0sc2VsZWN0LnZhbHVlXSkpOwog',
  'ICAgICBkaWFsb2cucmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCk7CiAgICAgIHNlY3Rpb24ucmVtb3ZlKCk7CiAgICAgIHJlc29sdmUo',
  'Y2hvaWNlcyk7CiAgICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9KGJhc2UsdmFsdWVzKT0+T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5lbnRy',
  'aWVzKHZhbHVlcykuZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJpbmdpZnkoYmFzZVtmaWVsZF0/PycnKSE9PUpTT04uc3RyaW5naWZ5KHZhbHVl',
  'Pz8nJykpKTsKYXN5bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKXsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGJhc2UsY2hhbmdl',
  'cyk7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9yZT1PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmtleXMocGF0Y2gpLm1hcChm',
  'aWVsZD0+W2ZpZWxkLGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBk',
  'YXRlJyxzZXR0aW5nc1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgc2V0dGluZ3NWZXJzaW9u',
  'PXJlc3BvbnNlLnZlcnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUu',
  'bm93KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlkU2F2ZShPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoP3RleHQ6J+acgOaWsOOB',
  'ruioreWumuOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBpZighZGlhbG9nLm9wZW4pc2hvdygn6Kit5a6a',
  '44Gu56u25ZCI44KS6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNw',
  'b25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0',
  'cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9u',
  'c2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtm',
  'bG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhpdGVtLGVkaXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVt',
  'fTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRh',
  'dGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAg',
  'IGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n55m66YCB5L6d6aC844KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw',
  '44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25m',
  'bGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRlcihmaWVsZD0+ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2Qn',
  'KTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNo',
  'KTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgZmllbGRzKXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScp',
  'ewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUgcGF0Y2guc3RvcmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAg',
  'ICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9ZWRpdGFibGUubWV0aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1l',
  'IG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdxclJldmlzaW9uJ10pYmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFt',
  'ZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBi',
  'ZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAgICAgfQogICAgfQogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRl',
  'bSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVk',
  'KTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9w',
  'ZXJhdGlvbj09PSd0cmFuc2l0aW9uJ3x8b3BlcmF0aW9uPT09J3VuZG8nKXsKICAgIHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAg',
  'ICAgIGNvbnN0IHNhdmVkPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0ZX0sb3BlcmF0',
  'aW9uLGJlZm9yZSk7CiAgICAgICAgaWYoIWZpbHRlcnNbZmlsdGVyXVsxXShzYXZlZCkpZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOnNhdmVkLnN0YXRl',
  'PT09J3dhaXRpbmcnPydvcGVuJzpzYXZlZC5zdGF0ZTsKICAgICAgICBhY2NlcHRJdGVtKHNhdmVkLHRleHQpOwogICAgICB9KTsKICAgIH1jYXRjaChlcnJv',
  'cil7CiAgICAgIGlmKGVycm9yLm1lc3NhZ2UuaW5jbHVkZXMoJ+aTjeS9nOOBl+ebtOOBl+OBpuOBj+OBoOOBleOBhCcpKXsKICAgICAgICBpZihkaWFsb2cu',
  'b3BlbilkaWFsb2cuY2xvc2UoKTsKICAgICAgICBhd2FpdCBzeW5jKHRydWUpOwogICAgICB9CiAgICAgIHRocm93IGVycm9yOwogICAgfQogIH1lbHNlIGF3',
  'YWl0IHVwZGF0aW5nKGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbj8/MCxpdGVtLG9wZXJhdGlvbiks',
  'dGV4dCkpOwp9CmZ1bmN0aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRsZT1yb2xlPT09J2FkbWluJz8n55m66YCB5L6d6aC8Jzon55m66YCB5a6M',
  '5LqGJzsKICBjb25zdCB0ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSxpdGVtLnN0b3JlKycgwrcgJytpdGVtLm1ldGhvZCwn55m66YCB566h',
  '55CG44Gn56K66KqN77yaJywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1m',
  'SHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9pbignXG4nKTsKICBjb25zdCBsaW5rPSdodHRwczovL2xpbmUubWUvUi9z',
  'aGFyZT90ZXh0PScrZW5jb2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJTkXjgaflhbHmnIknLCc8cD5MSU5F44Gn6YCB5L+h5YWI44KS6YG444KT',
  '44Gn44GP44Gg44GV44GE44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8dGV4dGFyZWEgcm93cz0iNiIgcmVhZG9ubHk+Jytlc2ModGV4dCkrJzwv',
  'dGV4dGFyZWE+PC9sYWJlbD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0ic2hhcmUtbGluayIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIg',
  'bm9yZWZlcnJlciIgaHJlZj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwvYT4nK2J0bignY29weS1saW5lJywn5paH56ug44KS44Kz44OU44O8Jykr',
  'JzwvZGl2PicpOwogIGNvbnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0ZXh0YXJlYScpOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1h',
  'Y3Rpb249Y29weS1saW5lXScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYygpPT57CiAgICBmaWVsZC5mb2N1cygpO2ZpZWxkLnNlbGVjdCgpOwog',
  'ICAgdHJ5e2lmKCFkb2N1bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5hdmlnYXRvci5jbGlwYm9hcmQud3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfm',
  'lofnq6DjgpLjgrPjg5Tjg7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9J+mB',
  'uOaKnuOBleOCjOOBn+aWh+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOBp+OCs+ODlOODvOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIH0pOwp9',
  'CmZ1bmN0aW9uIGNvbmZpcm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVyKXsKICBzaG93KHRpdGxlLGA8Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48',
  'YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0K',
  'ZnVuY3Rpb24gdXBsb2FkKGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0nd29ya2VyJz8n566h55CG6ICF44Gr5rih44GZUVLjgpLnmbvpjLInOifn',
  'mbrpgIHmi4XlvZPogIXjgavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8oaXRlbSl9PGZvcm0+PGxhYmVsPlFS55S75YOP77yIUE5H77yPSlBFR++8',
  'j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9ImltYWdlIiBhY2NlcHQ9ImltYWdlL3BuZyxpbWFnZS9qcGVnLGltYWdlL3dl',
  'YnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7nlLvlg4/jgpLkv53lrZjjgZnjgos8L2J1dHRvbj48',
  'L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBmaWxlPWZvcm0uZWxlbWVudHMuaW1hZ2UuZmlsZXNbMF07CiAgICBpZigh',
  'ZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhmaWxlLnR5cGUpfHxmaWxlLnNpemU+NTAwMDAwMCkgdGhy',
  'b3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgicpOwogICAgdHJ5e2NvbnN0',
  'IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xvc2UoKTt9CiAgICBjYXRjaHt0aHJvdyBFcnJvcign55S75YOP44KS6ZaL',
  '44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7fQogICAgYXdhaXQgdXBkYXRpbmcoYXN5',
  'bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgICAgIGNvbnN0IHJlYWRlcj1uZXcg',
  'RmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUoU3RyaW5nKHJlYWRlci5yZXN1bHQpLnNwbGl0KCcsJylbMV0pOwogICAg',
  'ICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpKTsKICAgICAg',
  'ICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGxldCBiZWZvcmU9aXRlbTsKICAgICAgd2hpbGUodHJ1ZSl7CiAgICAgICAg',
  'Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0udmVyc2lvbixmaWxlLnR5cGUsYmFzZTY0LGJlZm9yZSk7CiAgICAgICAg',
  'aWYoIXJlc3VsdC5jb25mbGljdHMpe2FjY2VwdEl0ZW0ocmVzdWx0LCdRUueUu+WDj+OCkuS/neWtmOOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAg',
  'Y29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoWydxciddLHJlc3VsdC5pdGVtLHt9KTsKICAgICAgICBpZighY2hvaWNlcylyZXR1cm47CiAg',
  'ICAgICAgaWYoY2hvaWNlcy5xcj09PSdsYXRlc3QnKXthY2NlcHRJdGVtKHJlc3VsdC5pdGVtLCfmnIDmlrDjga5RUueUu+WDj+OCkuS/neaMgeOBl+OBvuOB',
  'l+OBnycpO3JldHVybjt9CiAgICAgICAgYmVmb3JlPXsuLi5iZWZvcmUscXJSZXZpc2lvbjpyZXN1bHQuaXRlbS5xclJldmlzaW9ufTsKICAgICAgfQogICAg',
  'fSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gaW1hZ2UoaXRlbSl7CiAgc2hvdygn55m66YCB55SoUVLjgrPjg7zjg4knLGl0ZW1JbmZvKGl0ZW0pKyc8cCBy',
  'b2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD4nKTsKICBjb25zdCBoZWFkaW5nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlh',
  'bG9nLXRpdGxlJyk7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyUmVhZCcsaXRlbS5pZCk7CiAgICBpZighZGlhbG9nLm9wZW58fCFo',
  'ZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsKICAgIGlmKCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0',
  'Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/jgYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPjgIInKTsKICAgIGNvbnN0IGltZz1kb2N1bWVudC5j',
  'cmVhdGVFbGVtZW50KCdpbWcnKTsKICAgIGltZy5hbHQ9J+eZuumAgeeUqFFS44Kz44O844OJJzsKICAgIGltZy5zcmM9J2RhdGE6JytyZXN1bHQubWltZSsn',
  'O2Jhc2U2NCwnK3Jlc3VsdC5iYXNlNjQ7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnJlcGxhY2VXaXRoKGltZyk7CiAgfWNh',
  'dGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcuaXNDb25uZWN0ZWQpe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNdJykudGV4dENvbnRlbnQ9',
  'Jyc7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQogIH0KfQpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5l',
  'cignY2xpY2snLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbj1jbG9zZV0nKSYmIXNhdmluZylkaWFsb2cuY2xvc2UoKTt9',
  'KTsKZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NhbmNlbCcsZXZlbnQ9PntpZihzYXZpbmcpZXZlbnQucHJldmVudERlZmF1bHQoKTt9KTsKY29uc3QgdHJh',
  'bnNpdGlvbnM9ewogIHBhY2s6WydwYWNrZWQnLCfmorHljIXlrozkuoYnLCfmorHljIXlrozkuobjgavjgZnjgosnXSwKICBzaGlwOlsnZG9uZScsJ+eZuumA',
  'geWujOS6huOBrueiuuiqjScsJ+eZuumAgeWujOS6huOBq+OBmeOCiyddLAogIG5vdGlmeTpbJ25vdGlmaWVkJywn55m66YCB6YCa55+l44Gu56K66KqNJywn',
  '6YCa55+l5riI44G/44Gr44GZ44KLJ10sCiAgY2FuY2VsOlsnY2FuY2VsbGVkJywn55m66YCB5L6d6aC844Gu44Kt44Oj44Oz44K744OrJywn44Kt44Oj44Oz',
  '44K744Or44GZ44KLJ10KfTsKYXN5bmMgZnVuY3Rpb24gYWN0aW9uKGV2ZW50KXsKICBjb25zdCBidXR0b249ZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRh',
  'LWFjdGlvbl0nKTsKICBpZighYnV0dG9ufHxzYXZpbmcpcmV0dXJuOwogIGNvbnN0IG5hbWU9YnV0dG9uLmRhdGFzZXQuYWN0aW9uOwogIGNvbnN0IGl0ZW09',
  'aXRlbXMuZmluZChpPT5pLmlkPT09YnV0dG9uLmNsb3Nlc3QoJ1tkYXRhLWlkXScpPy5kYXRhc2V0LmlkKTsKICBpZihuYW1lPT09J3N0YXQnKXtmaWx0ZXI9',
  'YnV0dG9uLmRhdGFzZXQuZmlsdGVyO2xpbWl0PTI0O3JlbmRlcigpO2FwcC5xdWVyeVNlbGVjdG9yKGBbZGF0YS1maWx0ZXI9IiR7ZmlsdGVyfSJdYCkuZm9j',
  'dXMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbW9yZScpe2xpbWl0Kz0yNDtyZW5kZXJDYXJkcygpO3JldHVybjt9CiAgaWYobmFtZT09PSdwbGFjZScpewog',
  'ICAgc3RvcmVGaWx0ZXI9YnV0dG9uLmRhdGFzZXQucGxhY2U7bGltaXQ9MjQ7CiAgICBmb3IoY29uc3QgY2hvaWNlIG9mIGFwcC5xdWVyeVNlbGVjdG9yQWxs',
  'KCdbZGF0YS1hY3Rpb249cGxhY2VdJykpY2hvaWNlLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmcoY2hvaWNlPT09YnV0dG9uKSk7CiAgICBy',
  'ZW5kZXJDYXJkcygpO3JldHVybjsKICB9CiAgaWYobmFtZS5zdGFydHNXaXRoKCdzZXR0aW5ncy0nKSl7YXdhaXQgdXBkYXRlU2V0dGluZyhidXR0b24pO3Jl',
  'dHVybjt9CiAgaWYobmFtZT09PSdhY2Nlc3MtbGlua3MnKXthd2FpdCBzaG93QWNjZXNzTGlua3MoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRp',
  'dCgpO3JldHVybjt9CiAgaWYoIWl0ZW0pcmV0dXJuOwogIGlmKHdvcmtlclByZXZpZXcoKSYmbmFtZSE9PSdxcicpcmV0dXJuOwogIGlmKG5hbWU9PT0nZWRp',
  'dCcpe2VkaXQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3FyJyl7aW1hZ2UoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J2xpbmUnKXtzaGFyZUxp',
  'bmUoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVybjt9CiAgaWYo',
  'bmFtZT09PSd1bmRvJyl7CiAgICBjb25zdCBwcmV2aW91cz11bmRvVGFyZ2V0KGl0ZW0pOwogICAgaWYocHJldmlvdXMpY29uZmlybUFjdGlvbign54q25oWL',
  '44KS5oi744GZJyxgJHtpdGVtSW5mbyhpdGVtKX08cD7jgIwke3N0YXRlc1twcmV2aW91c11944CN44Gr5oi744GX44G+44GZ44CCPC9wPmAsJ+eKtuaFi+OC',
  'kuaIu+OBmScsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpwcmV2aW91c30sJ+eKtuaFi+OCkuaIu+OBl+OBvuOBl+OBnycsJ3VuZG8nLGl0ZW0pKTsKICAgIHJl',
  'dHVybjsKICB9CiAgaWYobmFtZT09PSdzaGlwJyYmbmVlZHNRcihpdGVtKSl7Zmxhc2goJ+WFiOOBqycrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0rJ+OBjFFS',
  '55S75YOP44KS55m76Yyy44GX44Gm44GP44Gg44GV44GEJyk7cmV0dXJuO30KICBjb25zdCBbbmV4dCx0aXRsZSxsYWJlbF09dHJhbnNpdGlvbnNbbmFtZV07',
  'CiAgaWYobmFtZT09PSdwYWNrJyl7YXdhaXQgcHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LCfmorHljIXmuIjjgb/jgavjgZfjgb7jgZfjgZ8nLCd0cmFuc2l0',
  'aW9uJyxpdGVtKTtyZXR1cm47fQogIGNvbnN0IHByb21wdD1uYW1lPT09J25vdGlmeSc/J+iyqeWjsuOCteOCpOODiOOBp+eZuumAgemAmuefpeOCkumAgeS/',
  'oea4iOOBv+OBp+OBmeOBi++8nyc6bmFtZT09PSdzaGlwJz8ocG9zdChpdGVtKT8n44GT44Gu5ZWG5ZOB44KS44Od44K544OI44Gr5oqV5Ye944GX44G+44GX',
  '44Gf44GL77yfJzon44GT44Gu5ZWG5ZOB44Gu55m66YCB44Gv5a6M5LqG44GX44G+44GX44Gf44GL77yfJyk6J+OBk+OBrueZuumAgeS+nemgvOOCkuOCreOD',
  'o+ODs+OCu+ODq+OBl+OBvuOBmeOBi++8nyc7CiAgY29uZmlybUFjdGlvbih0aXRsZSxgJHtpdGVtSW5mbyhpdGVtKX08cD4ke3Byb21wdH08L3A+YCxsYWJl',
  'bCwoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LGAke3N0YXRlc1tuZXh0XX3jgavjgZfjgb7jgZfjgZ9gLCd0cmFuc2l0aW9uJyxpdGVtKSk7Cn0KY29u',
  'c3QgbG9naW49ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ2luJyk7CmNvbnN0IHNoZWxsPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGVsbCcpOwpj',
  'b25zdCBzeW5jU3RhdHVzPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jLXN0YXR1cycpOwpmdW5jdGlvbiB1c2VTbmFwc2hvdChyZXN1bHQpewogIGl0',
  'ZW1zPXJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBpZihyZXN1bHQucm9sZT09PSdhZG1pbicpewogICAgc2V0dGlu',
  'Z3NWZXJzaW9uPXJlc3VsdC52ZXJzaW9uOwogICAgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKSwuLi5yZXN1bHQu',
  'c2V0dGluZ3MsbG9nOnJlc3VsdC5sb2d9OwogIH0KfQphc3luYyBmdW5jdGlvbiBzeW5jKG1hbnVhbD1mYWxzZSl7CiAgaWYoIWFjY291bnR8fHNhdmluZ3x8',
  'cmVmcmVzaEluUHJvZ3Jlc3N8fGRpYWxvZy5vcGVuKXJldHVybjsKICBjb25zdCBzZXF1ZW5jZT13cml0ZVNlcXVlbmNlLCBhY3RpdmVLZXk9a2V5OwogIHJl',
  'ZnJlc2hJblByb2dyZXNzPXRydWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBpZihhY2NvdW50JiZhY3Rp',
  'dmVLZXk9PT1rZXkmJnNlcXVlbmNlPT09d3JpdGVTZXF1ZW5jZSYmIXNhdmluZyYmIWRpYWxvZy5vcGVuKXsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3Ry',
  'aW5naWZ5KGl0ZW1zKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVtcyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NW',
  'ZXJzaW9uKXx8SlNPTi5zdHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAg',
  'ICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYmZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsK',
  'ICAgICAgZWxzZSBpZih1cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJlbmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOac',
  'nyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgfQogIH1jYXRjaChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzm',
  'nJ/jgafjgY3jgb7jgZvjgpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNz',
  'PWZhbHNlO30KICBpZihtYW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtr',
  'ZXk9Jyc7aXRlbXM9W107CiAgc2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTsKICB0cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0o',
  'TE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxs',
  'LmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj10cnVlOwogIGxvZ2luLmhpZGRlbj1mYWxzZTtsb2dpbi5xdWVy',
  'eVNlbGVjdG9yKCdbcm9sZT1hbGVydF0nKS50ZXh0Q29udGVudD0nJzsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZTsKICB0',
  'cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50O2ZpbHRlcj1y',
  'b2xlPT09J2FkbWluJz8nYWxsJzonb3Blbic7CiAgICBxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7',
  'CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTsKICAgIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdF',
  'LGtleSk7fWNhdGNoKGVycm9yKXt9CiAgICBsb2dpbi5oaWRkZW49dHJ1ZTtzaGVsbC5oaWRkZW49ZmFsc2U7ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2',
  'JykuaGlkZGVuPWZhbHNlOwogICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICByZW5kZXIo',
  'KTsKICAgIG9wZW5JbXBvcnQoKTsKICAgIHJldHVybiB0cnVlOwogIH1jYXRjaChlcnJvcil7CiAgICBzaWduT3V0KCk7CiAgICBsb2dpbi5xdWVyeVNlbGVj',
  'dG9yKCdbcm9sZT1hbGVydF0nKS50ZXh0Q29udGVudD0n44Ki44Kv44K744K5VVJM44KS56K66KqN44GX44Gm44CB44KC44GG5LiA5bqm6ZaL44GE44Gm44GP',
  '44Gg44GV44GE44CCJzsKICAgIHJldHVybiBmYWxzZTsKICB9Cn0KZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIo',
  'J2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpc2lnbk91dCgpO30pOwpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2Ns',
  'aWNrJywoKT0+c3luYyh0cnVlKSk7CnJvbGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5l',
  'cignY2xpY2snLCgpPT57CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1lfHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9cm9s',
  'ZT09PSdhZG1pbic/J2FsbCc6J29wZW4nO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5J',
  'bXBvcnQoKTsKfSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5t',
  'ZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50',
  'LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVu',
  'dC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5n',
  'PWZhbHNlOwphc3luYyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVu',
  'aW5nPXRydWU7CiAgY29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAg',
  'ICBpZihhY3RpdmU9PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFn',
  'bWVudCxkYXRhKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0',
  'aW9uIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hh',
  'bmdlZH09ZGF0YTsKICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9',
  'PltwYXJjZWwubnVtYmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMo',
  'W1snJywn55m66YCB5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25z',
  'dCBnZXREZWZhdWx0PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJh',
  'eS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdl',
  'dChudW1iZXIpOwogICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0',
  'KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVl',
  'KXJldHVybiAnJzsKICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0i',
  'bnVtYmVyIiBtaW49IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAg',
  'ICAgIDonPGxpPicrbGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mM',
  'sua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0',
  'eXBlPSJjaGVja2JveCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAg',
  'ICByZXR1cm4gJzxmaWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsn',
  'PC9sZWdlbmQ+JytzdGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAg',
  'ICghY2hhbmdlZCYmIXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4n',
  'OicnKSsnPC9maWVsZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJy',
  'b3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0',
  'aG9kIiByZXF1aXJlZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFt',
  'ZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8n',
  'Jzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjjgpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRv',
  'bj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7mmI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInj',
  'go/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorjga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPj',
  'gII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3Rh',
  'dHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsKICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzj',
  'gpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsnIMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+',
  'PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQubWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRl',
  'cihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4nK3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsK',
  'ICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRl',
  'LXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBxdWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5m',
  'cm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFwKChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0n',
  'KyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBs',
  'YWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOCkumB',
  'uOaKniddLC4uLmNob2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3VnZ2VzdGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2ljZXMu',
  'bGVuZ3RoPT09MSltZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVwZGF0ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1xdWFu',
  'dGl0aWVzKCk7CiAgICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qgc2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGluZGV4',
  'KzEpXTsKICAgICAgaWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4ubmV3IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0ZW0s',
  'aSk9PnJvd1tpXT4wJiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVsXV06W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90b3Mu',
  'c29tZSgoW3VybF0pPT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3NbMF0/LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhUTUw9',
  'b3B0aW9ucyhbWycnLCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2No',
  'YW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3RhcnRz',
  'V2l0aCgncS0nKSl1cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRlUGhvdG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJyZW50',
  'PT57CiAgICBjb25zdCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxsKCdwYXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25zdCBw',
  'aG90b3M9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5mb3JtLmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFsdWU/',
  'PycnKTsKICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50LHtu',
  'dW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhvZDptZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVudC5l',
  'bGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRlZC5t',
  'YXAoaXRlbT0+aXRlbS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4uaXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhhcyhp',
  'dGVtLmlkKSldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGlt',
  'aXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7nmbrpgIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxlbmd0',
  'aCsn5Lu255m76Yyy44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3YWl0',
  'IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5nLmxlbmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291bnQp',
  'e3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9ydChm',
  'cmFnbWVudCxhZnRlcik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUh',
  'PT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBlbmRpbmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29wZW5B',
  'cnRlcnlJbXBvcnQocGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBkcmFmdD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0LmxvYWRp',
  'bmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdnZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0ZScs',
  'e3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJhZnQucGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJbXBv',
  'cnQ9PT1kcmFmdCYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24pOwog',
  'IH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQubG9hZGluZz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVhZEltcG9y',
  'dCh2YWx1ZSl7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25zdCBmcmFnbWVudD12YWx1ZS5zbGljZSgnYXJ0ZXJ5PScubGVu',
  'Z3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOAgicpO3JldHVybjt9',
  'CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQoZnJhZ21lbnQpKTsKICAgICAgaWYoIWRhdGF8fGRhdGEu',
  'c291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRhdGEuaXRlbXMpKXRocm93IEVycm9yKCdpbnZhbGlkJyk7CiAg',
  'ICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9wZW5JbXBvcnQoKTsKICAgIH1jYXRjaChlcnJvcil7Zmxhc2go',
  'J0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KICAgIHJldHVybjsKICB9CiAgaWYoIXZhbHVlPy5zdGFy',
  'dHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVS',
  'SUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklkIT09',
  'J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHkvp3p',
  'oLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIGNvbnN0IGhpbnQ9dmFsdWU9PnR5cGVvZiB2YWx1ZT09PSdzdHJpbmcnP3ZhbHVlLnRyaW0o',
  'KS5zbGljZSgwLDEwMCk6Jyc7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRhdGEuc291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxuYW1l',
  'OmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRhLnBsYXRmb3JtLAogICAgICBzdG9yZTpoaW50KGRhdGEuc3RvcmUpLG1ldGhvZDpoaW50KGRhdGEubWV0aG9kKSxw',
  'YXR0ZXJuTmFtZTpoaW50KGRhdGEucGF0dGVybk5hbWUpLHBob3RvVXJsOnNhZmVVcmwoZGF0YS5waG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwogIH1j',
  'YXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicp',
  'O30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihhc3luYyAoe2hhc2h9KT0+ewogIGlmKGhhc2g/LnN0YXJ0c1dpdGgoJ2FjY2Vzcz0nKSl7CiAg',
  'ICBjb25zdCB0b2tlbj1oYXNoLnNsaWNlKCdhY2Nlc3M9Jy5sZW5ndGgpOwogICAgaWYoL15bYS16MC05XXs0MH0kLy50ZXN0KHRva2VuKSYmYXdhaXQgc2ln',
  'bkluKHRva2VuKSlnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAgIGVsc2UgbG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9',
  'YWxlcnRdJykudGV4dENvbnRlbnQ9J+OCouOCr+OCu+OCuVVSTOOCkueiuuiqjeOBl+OBpuOAgeOCguOBhuS4gOW6pumWi+OBhOOBpuOBj+OBoOOBleOBhOOA',
  'gic7CiAgICByZXR1cm47CiAgfQogIHJlYWRJbXBvcnQoaGFzaCk7CiAgbGV0IHNhdmVkS2V5PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0oTE9HSU5fU1RPUkFH',
  'RSk7CiAgaWYoIXNhdmVkS2V5KXt0cnl7c2F2ZWRLZXk9bG9jYWxTdG9yYWdlLmdldEl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9fQogIGlm',
  'KHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7Cn0pOwpzZXRJbnRlcnZhbCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30sMTUwMDAp',
  'Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCd2aXNpYmlsaXR5Y2hhbmdlJywoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30pOwo8L3Njcmlw',
  'dD48L2JvZHk+PC9odG1sPgo='
].join('');
