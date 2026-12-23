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
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('アクセスURLが無効です。');
  const role = key === props.getProperty('QA_ADMIN_KEY') ? 'admin' : key === props.getProperty('QA_WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('アクセスURLが無効です。');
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
  'Y2FyZHN7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgwLDFmcil9CgpbaGlkZGVuXXtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fSNzaGVsbCAudG9vbGJh',
  'cntkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1pdGVtczpjZW50ZXI7ZmxleC13cmFwOndyYXA7bWFyZ2luLWJvdHRvbToxOHB4fS5zaGFyZS1saW5re2Rp',
  'c3BsYXk6aW5saW5lLWZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO3BhZGRpbmc6OHB4IDE0cHg7bWluLWhlaWdodDo0NHB4O2JhY2tncm91bmQ6dmFyKC0tcHJp',
  'bWFyeS1ibHVlKTtjb2xvcjp3aGl0ZTtib3JkZXItcmFkaXVzOjlweDtmb250LXdlaWdodDo3MDA7dGV4dC1kZWNvcmF0aW9uOm5vbmV9ZmllbGRzZXR7bWlu',
  'LXdpZHRoOjA7Ym9yZGVyOjFweCBzb2xpZCAjZGNlNGVhO2JvcmRlci1yYWRpdXM6OXB4O3BhZGRpbmc6MTJweH1maWVsZHNldCBsYWJlbHttYXJnaW46NnB4',
  'IDB9PC9zdHlsZT48L2hlYWQ+Cjxib2R5PjxoZWFkZXI+PGRpdiBjbGFzcz0iYmFyIj48c3Ryb25nIGNsYXNzPSJicmFuZCI+PHNwYW4gYXJpYS1oaWRkZW49',
  'InRydWUiPvCfk6Y8L3NwYW4+IOeZuumAgeeuoeeQhjwvc3Ryb25nPjxuYXYgaGlkZGVuIGFyaWEtbGFiZWw9IueUu+mdouWIh+OCiuabv+OBiCI+PGJ1dHRv',
  'biBpZD0iYWRtaW4iPueuoeeQhuiAhTwvYnV0dG9uPjxidXR0b24gaWQ9IndvcmtlciI+55m66YCB5ouF5b2T6ICF44OT44Ol44O8PC9idXR0b24+PGJ1dHRv',
  'biBpZD0ic2V0dGluZ3MiPuioreWumjwvYnV0dG9uPjwvbmF2PjwvZGl2PjwvaGVhZGVyPgo8bWFpbj4KPHNlY3Rpb24gaWQ9InNoZWxsIiBoaWRkZW4+PGRp',
  'diBjbGFzcz0idG9vbGJhciI+PHN0cm9uZyBpZD0iYWN0b3IiPjwvc3Ryb25nPjxidXR0b24gaWQ9InN5bmMiPuacgOaWsOOBq+OBmeOCizwvYnV0dG9uPjxi',
  'dXR0b24gaWQ9ImxvZ291dCI+44Ot44Kw44Ki44Km44OIPC9idXR0b24+PHNwYW4gaWQ9InN5bmMtc3RhdHVzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9',
  'InBvbGl0ZSI+PC9zcGFuPjwvZGl2PjxwIGNsYXNzPSJub3RpY2UiPkFydGVyeemAo+aQuuOBruaknOiovOWwgueUqOOBp+OBmeOAguaetuepuuOBruWVhuWT',
  'geOBoOOBkeOBp+eiuuiqjeOBl+OBpuOBj+OBoOOBleOBhOOAgjwvcD48ZGl2IGlkPSJhcHAiPjwvZGl2Pjwvc2VjdGlvbj48L21haW4+CjxkaXYgaWQ9InN0',
  'YXR1cyIgcm9sZT0ic3RhdHVzIj48L2Rpdj48ZGlhbG9nIGlkPSJkaWFsb2ciIGFyaWEtbGFiZWxsZWRieT0iZGlhbG9nLXRpdGxlIj48L2RpYWxvZz4KPHNj',
  'cmlwdCB0eXBlPSJtb2R1bGUiPmNvbnN0IHN0b3JlcyA9IFsn44K744OW44Oz44Kk44Os44OW44OzJywn44OV44Kh44Of44Oq44O844Oe44O844OIJywn44Ot',
  '44O844K944OzJywn44Od44K544OI5oqV5Ye9J107CmNvbnN0IHBsYXRmb3JtcyA9IFsn44Oh44Or44Kr44OqJywn44Oh44Or44Kr44OqU2hvcHMnLCfjg6Tj',
  'g5Xjgqrjgq8nLCfjgZ3jga7ku5YnXTsKY29uc3Qgc3RhdGVzID0ge3dhaXRpbmc6J+aiseWMheW+heOBoScscGFja2VkOifmorHljIXmuIjjgb8nLGRvbmU6',
  'J+eZuumAgea4iOOBvycsbm90aWZpZWQ6J+ODleODquODnuOCteOCpOODiOeZuumAgemAmuefpea4iOOBvycsY2FuY2VsbGVkOifjgq3jg6Pjg7Pjgrvjg6sn',
  'fTsKY29uc3QgaXNTaGlwcGVkID0gaXRlbSA9PiBbJ2RvbmUnLCdub3RpZmllZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwpjb25zdCBpc09wZW4gPSBpdGVt',
  'ID0+IFsnd2FpdGluZycsJ3BhY2tlZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwoKCmNvbnN0IGFwcCA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhcHAn',
  'KTsKY29uc3QgZGlhbG9nID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2RpYWxvZycpOwpjb25zdCBub3RpY2UgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9y',
  'KCcjc3RhdHVzJyk7CmNvbnN0IHJvbGVzID0gWydhZG1pbicsJ3dvcmtlcicsJ3NldHRpbmdzJ107CmNvbnN0IExPR0lOX1NUT1JBR0U9J3NoaXBwaW5nLWFy',
  'dGVyeS1xYS1rZXknOwpjb25zdCBMT0dJTl9VUkw9J2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNienBTNnBxaEZ5UWhzdlBQY2Fy',
  'X0NNLWZfOHZWS3ctcmRXUVVBeGs0ckRNQUNLYUtmcng0blpJS1poVmVqekVyYVIwbFEvZXhlYyc7CmNvbnN0IHdvcmtlclByZXZpZXc9KCk9PmFjY291bnQ9',
  'PT0nYWRtaW4nJiZyb2xlPT09J3dvcmtlcic7CmNvbnN0IGRhdGUgPSBuZXcgSW50bC5EYXRlVGltZUZvcm1hdCgnamEtSlAnLHtkYXRlU3R5bGU6J3Nob3J0',
  'Jyx0aW1lU3R5bGU6J3Nob3J0J30pOwpsZXQgcGVuZGluZ0ltcG9ydD1udWxsOwpsZXQgaXRlbXM9W10sIHJvbGU9J3dvcmtlcicsIGFjY291bnQ9bnVsbCwg',
  'a2V5PScnLCBzZXR0aW5nc1ZlcnNpb249MCwgcmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2UsIHdyaXRlU2VxdWVuY2U9MDsKbGV0IGZpbHRlciA9IHJvbGUgPT09',
  'ICdhZG1pbicgPyAnYWxsJyA6ICdvcGVuJywgc3RvcmVGaWx0ZXIgPSAnJywgcXVlcnkgPSAnJywgbGltaXQgPSAyNDsKbGV0IHNhdmluZyA9IGZhbHNlLCBu',
  'b3RpY2VUaW1lcjsKY29uc3QgZXNjID0gdmFsdWUgPT4gU3RyaW5nKHZhbHVlID8/ICcnKS5yZXBsYWNlKC9bJjw+IiddL2csIGMgPT4gKHsnJic6JyZhbXA7',
  'JywnPCc6JyZsdDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBidG4gPSAoYWN0aW9uLGxhYmVsLHN0eWxlPScn',
  'KSA9PiBgPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSIke2FjdGlvbn0iIGNsYXNzPSIke3N0eWxlfSI+JHtsYWJlbH08L2J1dHRvbj5gOwpj',
  'b25zdCBvcHRpb25zID0gKHZhbHVlcyxjdXJyZW50KSA9PiB2YWx1ZXMubWFwKChbdmFsdWUsbGFiZWxdKSA9PiBgPG9wdGlvbiB2YWx1ZT0iJHtlc2ModmFs',
  'dWUpfSIgJHt2YWx1ZT09PWN1cnJlbnQ/J3NlbGVjdGVkJzonJ30+JHtlc2MobGFiZWwpfTwvb3B0aW9uPmApLmpvaW4oJycpOwpjb25zdCBub3JtYWxpemUg',
  'PSB2YWx1ZSA9PiB2YWx1ZS5ub3JtYWxpemUoJ05GS0MnKS50b0xvd2VyQ2FzZSgpOwpjb25zdCBuZWVkc1FyID0gaXRlbSA9PiBpc09wZW4oaXRlbSkgJiYg',
  'aXRlbS5mbG93LnFyQnkgIT09ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgZmlsdGVycyA9IHsKICBhbGw6WyfjgZnjgbnjgaYnLCAoKSA9PiB0cnVlXSxv',
  'cGVuOlsn5pyq55m66YCB44GZ44G544GmJyxpc09wZW5dLAogIHdhaXRpbmc6W3N0YXRlcy53YWl0aW5nLGk9Pmkuc3RhdGU9PT0nd2FpdGluZyddLHBhY2tl',
  'ZDpbc3RhdGVzLnBhY2tlZCxpPT5pLnN0YXRlPT09J3BhY2tlZCddLAogIGRvbmU6W3N0YXRlcy5kb25lLGk9Pmkuc3RhdGU9PT0nZG9uZSddLG5vdGlmaWVk',
  'OltzdGF0ZXMubm90aWZpZWQsaT0+aS5zdGF0ZT09PSdub3RpZmllZCddLAogIHFyOlsnUVLjgrPjg7zjg4nmnKrnmbvpjLInLG5lZWRzUXJdLAogIG5vdGlm',
  'aWNhdGlvbjpbJ+eZuumAgemAmuefpeacquWHpueQhicsaT0+aS5zdGF0ZT09PSdkb25lJyYmIWkuZmxvdy5za2lwTm90aWZpY2F0aW9uXSxjYW5jZWxsZWQ6',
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
  'JiYhcG9zdChpdGVtKT97cXJCeTonbm9uZSd9Ont9KX19KTsKY29uc3QgZmxvd0xhYmVsPWZsb3c9PmZsb3cuc2tpcE5vdGlmaWNhdGlvbj8n55u05o6l55m6',
  '6YCB5riI44G/77yI55m66YCB6YCa55+l5LiN6KaB77yJJzpmbG93LnBhY2s/J+aiseWMhea4iOOBv+OCkue1jOeUsSc6J+ebtOaOpeeZuumAgea4iOOBvyc7',
  'CmZ1bmN0aW9uIHVuZG9UYXJnZXQoaXRlbSl7CiAgY29uc3QgbGFzdD1pdGVtLnN0YXR1c0hpc3Rvcnk/LlswXTsKICBpZihsYXN0KXJldHVybiBsYXN0Lmtp',
  'bmQ9PT0nbW92ZScmJmxhc3QudG89PT1pdGVtLnN0YXRlJiYocm9sZT09PSdhZG1pbid8fGxhc3QuYnk9PT0nd29ya2VyJyk/bGFzdC5mcm9tOm51bGw7CiAg',
  'cmV0dXJuIHJvbGU9PT0nYWRtaW4nPyh7cGFja2VkOid3YWl0aW5nJyxkb25lOml0ZW0uZmxvdy5wYWNrPydwYWNrZWQnOid3YWl0aW5nJyxub3RpZmllZDon',
  'ZG9uZSd9W2l0ZW0uc3RhdGVdPz9udWxsKTpudWxsOwp9CmZ1bmN0aW9uIHN0YXR1c0xvZyhpdGVtKXsKICBjb25zdCBsb2dzPWl0ZW0uc3RhdHVzSGlzdG9y',
  'eT8/W107CiAgY29uc3QgZm9ybWF0PWVudHJ5PT5kYXRlLmZvcm1hdChlbnRyeS5hdCkrJyDCtyAnKyhlbnRyeS5ieT09PSd3b3JrZXInPyfnmbrpgIHmi4Xl',
  'vZPogIUnOifnrqHnkIbogIUnKSsnIMK3ICcrCiAgICAoZW50cnkua2luZD09PSdjcmVhdGUnPyfkvp3poLznmbvpjLInOmVudHJ5LmtpbmQ9PT0ncm91dGUn',
  'PyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOmVudHJ5LmtpbmQ9PT0ndW5kbyc/J+eKtuaFi+OCkuaIu+OBmSc6J+eKtuaFi+OCkuWkieabtCcpKwogICAg',
  'JyDCtyAnKyhlbnRyeS5mcm9tP3N0YXRlc1tlbnRyeS5mcm9tXSsnIOKGkiAnOicnKStzdGF0ZXNbZW50cnkudG9dOwogIGNvbnN0IGxvZz1sb2dzLmxlbmd0',
  'aD8nPGRldGFpbHMgY2xhc3M9InN1YnRsZSI+PHN1bW1hcnk+5pON5L2c44Ot44KwICcrbG9ncy5sZW5ndGgrJ+S7tiDCtyAnK2VzYyhmb3JtYXQobG9nc1sw',
  'XSkpKyc8L3N1bW1hcnk+PG9sPicrCiAgICBsb2dzLm1hcChlbnRyeT0+JzxsaT4nK2VzYyhmb3JtYXQoZW50cnkpKSsnPC9saT4nKS5qb2luKCcnKSsnPC9v',
  'bD48L2RldGFpbHM+JzonPHNwYW4gY2xhc3M9InN1YnRsZSI+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KTPC9zcGFuPic7CiAgY29uc3QgdW5kbz11',
  'bmRvVGFyZ2V0KGl0ZW0pJiYhd29ya2VyUHJldmlldygpP2J0bigndW5kbycsJ+ebtOWJjeOBruaTjeS9nOOCkuaIu+OBmScpOicnOwogIHJldHVybiAnPGRp',
  'diBjbGFzcz0ibGluZSI+Jytsb2crdW5kbysnPC9kaXY+JzsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXmgKXkvr/j',
  'grPjg7Pjg5Hjgq/jg4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG44GG44OR',
  '44Kx44OD44OIJywn44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4ht',
  'aW5pJ10KXS5mbGF0TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4uLmRlZmF1',
  'bHRGbG93KHN0b3Jlc1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9OwpmdW5jdGlv',
  'biBjYXJkKGl0ZW0pewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2VsbGVkJ10u',
  'aW5jbHVkZXMoaXRlbS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m76YyyJykp',
  'OwoKICBpZihpdGVtLnFyKSBhY3Rpb25zLnB1c2goYnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xlPT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0n',
  'cGFja2VkJz8ncHJpbWFyeSc6JycpKTsKICBpZihyb2xlPT09J3dvcmtlcicpewogICAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRlbS5mbG93LnBh',
  'Y2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdwYWNrZWQnfHwoIWl0',
  'ZW0uZmxvdy5wYWNrJiZpc09wZW4oaXRlbSkpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumAgeWujOS6hu+8',
  'iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICB9ZWxzZSBpZihp',
  'dGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nZG9u',
  'ZScmJiFpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB6YCa55+l5riI44G/44Gr44GZ44KLJywn',
  'cHJpbWFyeScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt44Oj44Oz44K744OrJywnZGFuZ2VyJykpOwog',
  'IH0KICBjb25zdCBjb250cm9scz13b3JrZXJQcmV2aWV3KCk/YWN0aW9ucy5tYXAoaHRtbD0+aHRtbC5pbmNsdWRlcygnZGF0YS1hY3Rpb249InFyIicpP2h0',
  'bWw6aHRtbC5yZXBsYWNlKCc8YnV0dG9uJywnPGJ1dHRvbiBkaXNhYmxlZCcpKTphY3Rpb25zOwogIHJldHVybiBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRh',
  'dGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0uc3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRl',
  'XX08L3NwYW4+PHNwYW4gY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAgJHtpdGVtLnN0YXRlPT09J2RvbmUnJiZpdGVt',
  'LmZsb3cuc2tpcE5vdGlmaWNhdGlvbj8nPHAgY2xhc3M9InN1YnRsZSI+55m66YCB6YCa55+l5LiN6KaBPC9wPic6Jyd9JHtzdGF0dXNMb2coaXRlbSl9CiAg',
  'JHtpdGVtLmV4dGVybmFsPy5zb3VyY2U9PT0nYXJ0ZXJ5Jz9gPHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7ZXNjKGl0ZW0uZXh0ZXJuYWwuc291cmNlT3Jk',
  'ZXJJZCl9IMK3IOiNt+eJqSAke2VzYyhpdGVtLmV4dGVybmFsLnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+JHtlc2MoaXRlbS5uYW1lKX08L2gyPiR7c2Fm',
  'ZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX0iIHRhcmdldD0iX2Js',
  'YW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48L3A+YDoiIn08ZGl2PiR7ZXNjKGl0ZW0u',
  'c3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLnBsYXRmb3JtKX0ke2l0ZW0ubG9jYXRp',
  'b24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVtLnBhdHRlcm5OYW1lID8gYDxkaXYgY2xh',
  'c3M9InN1YnRsZSI+6YCB5paZ44OR44K/44O844OzICR7ZXNjKGl0ZW0ucGF0dGVybk5hbWUpfTwvZGl2PmAgOiAnJ30ke2l0ZW0uaW5zdHJ1Y3Rpb25zID8g',
  'YDxwIGNsYXNzPSJpbnN0cnVjdGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08L3A+YCA6ICcnfTxkaXYgY2xhc3M9ImJhZGdlcyI+JHtiYWRnZXMo',
  'aXRlbSl9PC9kaXY+PGRpdiBjbGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcnKX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5jdGlvbiB2aXNpYmxl',
  'SXRlbXMoKXtyZXR1cm4gaXRlbXMuZmlsdGVyKGl0ZW09PnJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpO30KZnVuY3Rpb24gcmVu',
  'ZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwogICAgdGFi',
  'LmhpZGRlbj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7CiAgfQog',
  'IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PXdvcmtlclByZXZpZXcoKT8n55m66YCB5ouF5b2T6ICF44OT44Ol44O877yI',
  '6Zay6Kan44Gu44G/77yJJzphY2NvdW50PT09J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRpbmdzJyl7',
  'cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47fQogIGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZScs',
  'J3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ2Fs',
  'bCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOlsnb3BlbicsLi4uY291bnRlcktleXNdOwogIGFwcC5pbm5lckhUTUwg',
  'PSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumAgeOBmeOCi+WVhuWTgSd9PC9oMT4ke3Jv',
  'bGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308L2Rpdj4KICA8ZGl2IGNsYXNzPSJzdGF0',
  'cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9IiR7a2V5fSIgYXJpYS1wcmVzc2VkPSIk',
  'e2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIoZmlsdGVyc1trZXldWzFdKS5sZW5ndGh9',
  '5Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xlPSJncm91cCIgYXJpYS1sYWJlbD0i55m6',
  '6YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFjZXMsLi4uaXRlbXMubWFwKGk9Pmkuc3Rv',
  'cmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJwbGFjZSIgZGF0YS1wbGFjZT0iJytlc2Mo',
  'dmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8L2J1dHRvbj4nKS5qb2luKCcnKX08L2Rp',
  'dj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxhYmVsPSLllYblk4HlkI3jg7vllYblk4FJ',
  'ROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtlc2MocXVlcnkpfSI+PHNlbGVjdCBpZD0i',
  'c3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tleSxmaWx0ZXJzW2tleV1bMF1dKSxmaWx0',
  'ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9wPjxkaXYgaWQ9ImNhcmRz',
  'IiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+CmA7CiAgcmVuZGVyQ2FyZHMoKTsKfQpmdW5jdGlvbiBy',
  'ZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IGFjdGlvbnM9KGtleSxpLGxhYmVsKT0+Wyd1cCcsJ2Rvd24nXS5tYXAoKGRpcmVjdGlvbixpbmRleCk9PnsKICAg',
  'IGNvbnN0IGRpc2FibGVkPWkrKGluZGV4PzE6LTEpPDB8fGkrKGluZGV4PzE6LTEpPj1wcmVmZXJlbmNlc1trZXldLmxlbmd0aDsKICAgIGNvbnN0IG5hbWU9',
  'bGFiZWwrJ+OCkicrKGluZGV4PyfkuIsnOifkuIonKSsn44G456e75YuVJzsKICAgIHJldHVybiAnPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9u',
  'PSJzZXR0aW5ncy0nK2RpcmVjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpKyciIGFyaWEtbGFiZWw9IicrZXNjKG5hbWUpKyci',
  'IHRpdGxlPSInK2VzYyhuYW1lKSsnIicrKGRpc2FibGVkPycgZGlzYWJsZWQnOicnKSsnPicrKGluZGV4PyfihpMnOifihpEnKSsnPC9idXR0b24+JzsKICB9',
  'KS5qb2luKCcnKStzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXksaSwn5YmK6ZmkJyk7CiAg',
  'Y29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2VjdGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3By',
  'ZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4nK2FjdGlvbnMoa2V5LGksdmFsdWUpKyc8L2xp',
  'PicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9zZWN0aW9uPic7CiAgY29uc3Qgcm91dGVzPXBy',
  'ZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIsaSk9Pic8bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsnIMK3ICcrZXNjKHIubWV0aG9kKSsnPC9zdHJv',
  'bmc+PGJyPlFS77yaJytxclJvbGVzW3IucXJCeV0rJyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK2FjdGlvbnMoJ3JvdXRlcycsaSxyLnN0b3JlKyfj',
  'g7snK3IubWV0aG9kKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5tYXAoZT0+JzxkaXYgY2xhc3M9ImVudHJ5Ij4n',
  'K2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsKICBhcHAuaW5uZXJIVE1MPSc8aDE+6Kit5a6a',
  'PC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMoJ21ldGhvZHMnLCfnmbrpgIHmlrnms5UnKSsn',
  'PC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844OrPC9oMj48cD7nmbrpgIHloLTmiYDjg7vmlrnm',
  's5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48dWwgY2xhc3M9ImNhdGFsb2ciPicrcm91dGVz',
  'Kyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/veWKoCcpKyc8L3NlY3Rpb24+PGRldGFpbHMg',
  'Y2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVuY2VzLmxvZy5sZW5ndGgrJ+S7tu+8iTwvc3Vt',
  'bWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+PHNlY3Rpb24gY2xhc3M9ImNhcmQg',
  'c2V0dGluZ3Mtcm91dGVzIj48aDI+44Ki44Kv44K744K5VVJMPC9oMj4nK2J0bignYWNjZXNzLWxpbmtzJywn44Ki44Kv44K744K5VVJM44KS6KGo56S6Jykr',
  'Jzwvc2VjdGlvbj4nOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5rcygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlua3M9YXdhaXQg',
  'Y2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1cm47CiAgY29u',
  'c3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNjKExPR0lOX1VS',
  'TCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAgc2hvdygn44Ki44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy44Gr5ZCI44GG',
  'VVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQoJ+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfnmbrpgIHmi4Xl',
  'vZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBvZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlpbnB1dC5hZGRF',
  'dmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwp',
  'ewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5k',
  'ZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5k',
  'YXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgY29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1iYXNlW2tl',
  'eV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumAgeWgtOaJgCcsbWV0aG9kczon55m66YCB5pa55rOVJyxyb3V0ZXM6',
  'J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNlcyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShj',
  'aGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdzZXR0aW5ncy1k',
  'b3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlvbj09PSdzZXR0aW5ncy11cCc/LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFyZ2V0Pj1saXN0',
  'Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNvcnRlZD1bLi4ubGlzdF07CiAgICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFyZ2V0XV09W3Nv',
  'cnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mghuOCkuWkieab',
  'tCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsnIMK3',
  'ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYoa2V5',
  'IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0',
  'aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vj',
  'gYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn',
  '5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3Qg',
  'cmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91',
  'dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavn',
  'mbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1',
  'bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/',
  'LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsK',
  'ICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRzKyc8bGFi',
  'ZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkpKyc8L3Nl',
  'bGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5ZXMnLCfmorHl',
  'jIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/J10sWydza2lw',
  'Jywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrnn6XkuI3opoHvvIknXV0sY3VycmVudC5za2lwTm90aWZpY2F0aW9uPydza2lw',
  'JzpjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjj',
  'gZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcg',
  'Rm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12',
  'YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7',
  'CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFjaz09PSd5ZXMnLC4uLih2YWx1ZXMucGFjaz09PSdza2lwJz97c2tpcE5vdGlm',
  'aWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2Y',
  'IOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLl',
  'pInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1',
  'aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwv',
  'Zm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZh',
  'bHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm',
  '44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIsW2ZpZWxk',
  'XTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2Y',
  'IOKAlCAnK3ZhbHVlKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVuZGVyQ2FyZHMoKXsKICBjb25zdCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnkudHJpbSgpKTsK',
  'ICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRlcihpdGVtPT5maWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0ZXJ8fHN0b3Jl',
  'RmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2VhcmNoKSk7CiAgZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMn',
  'KS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG',
  '5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+',
  'bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKfQpmdW5jdGlv',
  'biBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNldFRp',
  'bWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFsb2cu',
  'b3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdj',
  'bG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9nLnNo',
  'b3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+',
  'JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVl',
  'LGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+W3Ms',
  'c10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09J3Bo',
  'b3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5q',
  'b2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZlcmVuY2VzLnBsYWNlcy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2VzLnJvdXRlcy5z',
  'b21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNvbmZpZ3VyZWRNZXRob2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRob2RzLmZpbHRl',
  'cihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRob2QpKTsKZnVu',
  'Y3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMucm91',
  'dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAg',
  'Y29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVkUGxhY2VzKCksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAg',
  'Y29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG',
  '44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+',
  '5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRyYWZ0',
  'Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgubmFt',
  'ZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKHgucGxhdGZv',
  'cm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9b',
  'JycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjk',
  'u7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfllYblk4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90b1Vy',
  'bF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0ic3Vi',
  'dGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAwMCIg',
  'cm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQi',
  'PuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAgY29u',
  'c3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52YWx1',
  'ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3JlPT09',
  'cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlh',
  'bG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcrZmxv',
  'd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52',
  'YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09cGxh',
  'Y2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNvbnN0IHNlbGVjdGVkPWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5tZXRo',
  'b2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0aG9kOnVuZGVmaW5lZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4u',
  'bmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7CiAgICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcign',
  'Y2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3Blbihp',
  'dGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9y',
  'bT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2',
  'YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNv',
  'ZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumA',
  'geaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93',
  'IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAg',
  'IHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90',
  'b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsK',
  'ICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAg',
  'IGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRl',
  'bS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUu',
  'bm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0',
  'PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5p',
  'dGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m6',
  '6YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQu',
  'aGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0',
  'IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmls',
  'dGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlh',
  'bG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZl',
  'bnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0',
  'XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7',
  'YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25zdCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfj',
  'gb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsKICAg',
  'ICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1l',
  'dGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NI',
  'YW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfj',
  'gb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlh',
  'bG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3Jp',
  'dGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG5ZOB',
  'SUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAogIHBh',
  'dHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifkv53nrqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90b1Vy',
  'bDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or44O744K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m66YCB',
  '5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcnLHJvdXRlczon55m66YCB44Or44O844Or5LiA6KanJyxxcjonUVLnlLvlg48nfTsK',
  'ZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0',
  'aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUp',
  'CiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdz09PSdvYmplY3QnP3Jvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNbcm93LnFy',
  'QnldKycgLyAnK2Zsb3dMYWJlbChyb3cpOnJvdykuam9pbign44CBJykKICAgIDpTdHJpbmcodmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1MPSc8aDM+5Yil',
  '44Gu56uv5pyr44Gn5pu05paw44GV44KM44G+44GX44GfPC9oMz48cD7poIXnm67jgZTjgajjgavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafjgY/jgaDjgZXj',
  'gYTjgII8L3A+JwogICAgK2ZpZWxkcy5tYXAoZmllbGQ9Pic8bGFiZWw+JytmaWVsZExhYmVsc1tmaWVsZF0KICAgICAgKyc8c2VsZWN0PjxvcHRpb24gdmFs',
  'dWU9ImxhdGVzdCI+5pyA5paw44KS5q6L44GZPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0ibWluZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55SoPC9vcHRpb24+',
  'PC9zZWxlY3Q+PC9sYWJlbD4nCiAgICAgICsoZmllbGQ9PT0ncm91dGUnPyc8cCBjbGFzcz0ic3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vjg7zjg6vjgpLp',
  'gannlKjjgZnjgovjgajmorHljIXlvoXjgaHjgavmiLvjgorjgIHnmbvpjLLmuIjjgb9RUuOBr+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4nCiAgICAgICAg',
  'OmZpZWxkPT09J3FyJz8nPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw44GuUVLnlLvlg4/jgajjgIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7jganjgaHjgonj',
  'gpLmrovjgZnjgYvpgbjmip7jgZfjgb7jgZnjgII8L3A+JwogICAgICAgIDonPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVzY3JpYmUobGF0',
  'ZXN0W2ZpZWxkXSkpKyc8YnI+6Ieq5YiG77yaJytlc2MoZGVzY3JpYmUobWluZVtmaWVsZF0pKSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8YnV0dG9uIGNs',
  'YXNzPSJwcmltYXJ5IiB0eXBlPSJidXR0b24iPumBuOaKnuOCkumBqeeUqDwvYnV0dG9uPic7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLmJl',
  'Zm9yZShzZWN0aW9uKTsKICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ3NlbGVjdCcpLmZvY3VzKCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJlc29sdmU9PnsK',
  'ICAgIGNvbnN0IGRpc21pc3NlZD0oKT0+e3NlY3Rpb24ucmVtb3ZlKCk7cmVzb2x2ZShudWxsKTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2Ns',
  'b3NlJyxkaXNtaXNzZWQse29uY2U6dHJ1ZX0pOwogICAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAgICAgIGNvbnN0',
  'IGNob2ljZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5zZWN0aW9uLnF1ZXJ5U2VsZWN0b3JBbGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxpbmRleCk9Pltm',
  'aWVsZHNbaW5kZXhdLHNlbGVjdC52YWx1ZV0pKTsKICAgICAgZGlhbG9nLnJlbW92ZUV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQpOwogICAgICBz',
  'ZWN0aW9uLnJlbW92ZSgpOwogICAgICByZXNvbHZlKGNob2ljZXMpOwogICAgfTsKICB9KTsKfQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNlLHZhbHVlcyk9',
  'Pk9iamVjdC5mcm9tRW50cmllcyhPYmplY3QuZW50cmllcyh2YWx1ZXMpLmZpbHRlcigoW2ZpZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5KGJhc2VbZmll',
  'bGRdPz8nJykhPT1KU09OLnN0cmluZ2lmeSh2YWx1ZT8/JycpKSk7CmFzeW5jIGZ1bmN0aW9uIGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7CiAgY29uc3Qg',
  'cGF0Y2g9Y2hhbmdlZEZpZWxkcyhiYXNlLGNoYW5nZXMpOwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2JqZWN0LmZyb21F',
  'bnRyaWVzKE9iamVjdC5rZXlzKHBhdGNoKS5tYXAoZmllbGQ9PltmaWVsZCxiYXNlW2ZpZWxkXV0pKTsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCBy',
  'ZXNwb25zZT1hd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScsc2V0dGluZ3NWZXJzaW9uLHBhdGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25m',
  'bGljdHMpewogICAgICAgIHNldHRpbmdzVmVyc2lvbj1yZXNwb25zZS52ZXJzaW9uOwogICAgICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJlbmNlcywuLi5y',
  'ZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygpLHRleHR9LC4uLnByZWZlcmVuY2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUoT2JqZWN0Lmtl',
  'eXMocGF0Y2gpLmxlbmd0aD90ZXh0OifmnIDmlrDjga7oqK3lrprjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAg',
  'ICAgaWYoIWRpYWxvZy5vcGVuKXNob3coJ+ioreWumuOBruertuWQiOOCkuino+axuicsJycpOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0',
  'Q2hvaWNlcyhyZXNwb25zZS5jb25mbGljdHMscmVzcG9uc2Uuc2V0dGluZ3MscGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihj',
  'b25zdCBmaWVsZCBvZiByZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxk',
  'XTsKICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLnNldHRpbmdzW2ZpZWxkXTsKICAgICAgfQogICAgfQogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNh',
  'dmVFZGl0KGl0ZW0sdmFsdWVzKXsKICBjb25zdCB7ZmxvdywuLi5lZGl0YWJsZX09dmFsdWVzOwogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoaXRlbSxl',
  'ZGl0YWJsZSk7CiAgbGV0IGJlZm9yZT17Li4uaXRlbX07CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0',
  'IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQscGF0Y2h9LCdlZGl0JyxiZWZvcmUpOwogICAgICBp',
  'ZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBhY2NlcHRJdGVtKHJlc3BvbnNlLE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/J+eZuumAgeS+nemg',
  'vOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+acgOaWsOOBruWGheWuueOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQog',
  'ICAgICBjb25zdCBmaWVsZHM9cmVzcG9uc2UuY29uZmxpY3RzLmluY2x1ZGVzKCdyb3V0ZScpP3Jlc3BvbnNlLmNvbmZsaWN0cy5maWx0ZXIoZmllbGQ9PmZp',
  'ZWxkIT09J3N0b3JlJyYmZmllbGQhPT0nbWV0aG9kJyk6cmVzcG9uc2UuY29uZmxpY3RzOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hv',
  'aWNlcyhmaWVsZHMscmVzcG9uc2UuaXRlbSxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIGZpZWxk',
  'cyl7CiAgICAgICAgaWYoZmllbGQ9PT0ncm91dGUnKXsKICAgICAgICAgIGlmKGNob2ljZXMucm91dGU9PT0nbGF0ZXN0Jyl7ZGVsZXRlIHBhdGNoLnN0b3Jl',
  'O2RlbGV0ZSBwYXRjaC5tZXRob2Q7fQogICAgICAgICAgZWxzZSB7cGF0Y2guc3RvcmU9ZWRpdGFibGUuc3RvcmU7cGF0Y2gubWV0aG9kPWVkaXRhYmxlLm1l',
  'dGhvZDt9CiAgICAgICAgICBmb3IoY29uc3QgbmFtZSBvZiBbJ3N0b3JlJywnbWV0aG9kJywnc3RhdGUnLCdzdGF0ZVJldmlzaW9uJywncXJSZXZpc2lvbidd',
  'KWJlZm9yZVtuYW1lXT1yZXNwb25zZS5pdGVtW25hbWVdOwogICAgICAgIH1lbHNlewogICAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0Jylk',
  'ZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5pdGVtW2ZpZWxkXTsKICAgICAgICB9CiAgICAgIH0KICAgIH0K',
  'ICB9KTsKfQpmdW5jdGlvbiBhY2NlcHRJdGVtKGl0ZW0sdGV4dCl7CiAgaXRlbXM9W2l0ZW0sLi4uaXRlbXMuZmlsdGVyKGk9PmkuaWQhPT1pdGVtLmlkKV0u',
  'c29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgZGlkU2F2ZSh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0LG9wZXJhdGlv',
  'bj0ndHJhbnNpdGlvbicsYmVmb3JlKXsKICBpZihvcGVyYXRpb249PT0ndHJhbnNpdGlvbid8fG9wZXJhdGlvbj09PSd1bmRvJyl7CiAgICB0cnl7CiAgICAg',
  'IGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgICBjb25zdCBzYXZlZD1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDpp',
  'dGVtLmlkLHN0YXRlOml0ZW0uc3RhdGV9LG9wZXJhdGlvbixiZWZvcmUpOwogICAgICAgIGlmKCFmaWx0ZXJzW2ZpbHRlcl1bMV0oc2F2ZWQpKWZpbHRlcj1y',
  'b2xlPT09J2FkbWluJz8nYWxsJzpzYXZlZC5zdGF0ZT09PSd3YWl0aW5nJz8nb3Blbic6c2F2ZWQuc3RhdGU7CiAgICAgICAgYWNjZXB0SXRlbShzYXZlZCx0',
  'ZXh0KTsKICAgICAgfSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihlcnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzjgZfnm7TjgZfjgabjgY/j',
  'gaDjgZXjgYQnKSl7CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVlKTsKICAgICAgfQogICAg',
  'ICB0aHJvdyBlcnJvcjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxp',
  'dGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9cm9sZT09PSdh',
  'ZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUsaXRlbS5zdG9y',
  'ZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNi',
  'elQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4oJ1xuJyk7CiAg',
  'Y29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F44Gn5YWx5pyJ',
  'JywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRleHRhcmVhIHJv',
  'd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNoYXJlLWxpbmsi',
  'IHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+JytidG4oJ2Nv',
  'cHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4dGFyZWEnKTsK',
  'ICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMoKT0+ewogICAg',
  'ZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZpZ2F0b3IuY2xp',
  'cGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9nLnF1ZXJ5U2Vs',
  'ZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafjgrPjg5Tjg7zj',
  'gZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7CiAgc2hvdyh0',
  'aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0dG9uPjwvZm9y',
  'bT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dvcmtlcic/J+eu',
  'oeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0ZW0pfTxmb3Jt',
  'PjxsYWJlbD5RUueUu+WDj++8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOBvuOBp++8iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFnZSIgYWNjZXB0',
  'PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+',
  '55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmlsZT1mb3JtLmVs',
  'ZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMoZmls',
  'ZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C5Lul5LiL44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLpgbjjgpPjgafj',
  'gY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQgY3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3NlKCk7fQogICAg',
  'Y2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OBp+OBl+OBn+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOBleOB',
  'hOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVj',
  'dCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsKICAgICAgICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0cmluZyhyZWFk',
  'ZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25lcnJvcj0oKT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3jgb/ovrzjgoHj',
  'gb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRBc0RhdGFVUkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBsZXQgYmVmb3JlPWl0',
  'ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZlcnNpb24sZmls',
  'ZS50eXBlLGJhc2U2NCxiZWZvcmUpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53lrZjj',
  'gZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7fSk7',
  'CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn5pyA',
  '5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVzdWx0',
  'Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZuumAgeeUqFFS',
  '44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAgY29uc3QgaGVh',
  'ZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclJlYWQnLGl0',
  'ZW0uaWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVn',
  'JywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK44G+44Gb44KT',
  '44CCJyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+ODvOODiSc7CiAg',
  'ICBpbWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0',
  'YXR1c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignW3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdl',
  'O30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb249Y2xv',
  'c2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2aW5nKWV2ZW50',
  'LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF5a6M5LqG44Gr',
  '44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3RpZnk6Wydub3Rp',
  'ZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZuumAgeS+nemg',
  'vOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAgY29uc3QgYnV0',
  'dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBuYW1lPWJ1dHRv',
  'bi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8uZGF0YXNldC5p',
  'ZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlTZWxlY3Rvcihg',
  'W2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVyQ2FyZHMoKTty',
  'ZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAgZm9yKGNvbnN0',
  'IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcs',
  'U3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0dGluZ3MtJykp',
  'e2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vzc0xpbmtzKCk7',
  'cmV0dXJuO30KICBpZihuYW1lPT09J2FkZCcpe2VkaXQoKTtyZXR1cm47fQogIGlmKCFpdGVtKXJldHVybjsKICBpZih3b3JrZXJQcmV2aWV3KCkmJm5hbWUh',
  'PT0ncXInKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdxcicpe2ltYWdlKGl0ZW0pO3JldHVy',
  'bjt9CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1cGxvYWQnJiZpdGVtLmZsb3cucXJCeT09PXJv',
  'bGUpe3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5kbycpewogICAgY29uc3QgcHJldmlvdXM9dW5kb1RhcmdldChpdGVtKTsKICAgIGlm',
  'KHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44CMJHtzdGF0ZXNbcHJldmlvdXNdfeOAjeOB',
  'q+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXN9LCfnirbmhYvjgpLmiLvjgZfj',
  'gb7jgZfjgZ8nLCd1bmRvJyxpdGVtKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRlbSkpe2ZsYXNoKCflhYjjgasn',
  'K3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhCcpO3JldHVybjt9CiAgY29uc3QgW25leHQs',
  'dGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFjaycpe2F3YWl0IHB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSwn5qKx5YyF',
  '5riI44G/44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7cmV0dXJuO30KICBjb25zdCBwcm9tcHQ9bmFtZT09PSdub3RpZnknPyfosqnlo7Lj',
  'grXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvvvJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3QoaXRlbSk/J+OBk+OBruWVhuWT',
  'geOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OBruWVhuWTgeOBrueZuumAgeOBr+WujOS6huOBl+OBvuOBl+OBn+OBi++8',
  'nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7jgZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rpb24odGl0bGUsYCR7aXRlbUlu',
  'Zm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNbbmV4dF1944Gr44GX44G+44GX',
  '44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IHNoZWxsPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGVsbCcpOwpjb25zdCBzeW5jU3RhdHVz',
  'PWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jLXN0YXR1cycpOwpmdW5jdGlvbiB1c2VTbmFwc2hvdChyZXN1bHQpewogIGl0ZW1zPXJlc3VsdC5pdGVt',
  'cy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBpZihyZXN1bHQucm9sZT09PSdhZG1pbicpewogICAgc2V0dGluZ3NWZXJzaW9uPXJlc3Vs',
  'dC52ZXJzaW9uOwogICAgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKSwuLi5yZXN1bHQuc2V0dGluZ3MsbG9nOnJl',
  'c3VsdC5sb2d9OwogIH0KfQphc3luYyBmdW5jdGlvbiBzeW5jKG1hbnVhbD1mYWxzZSl7CiAgaWYoIWFjY291bnR8fHNhdmluZ3x8cmVmcmVzaEluUHJvZ3Jl',
  'c3N8fGRpYWxvZy5vcGVuKXJldHVybjsKICBjb25zdCBzZXF1ZW5jZT13cml0ZVNlcXVlbmNlLCBhY3RpdmVLZXk9a2V5OwogIHJlZnJlc2hJblByb2dyZXNz',
  'PXRydWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBpZihhY2NvdW50JiZhY3RpdmVLZXk9PT1rZXkmJnNl',
  'cXVlbmNlPT09d3JpdGVTZXF1ZW5jZSYmIXNhdmluZyYmIWRpYWxvZy5vcGVuKXsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1zKSE9',
  'PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVtcyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNPTi5z',
  'dHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAgICAgIHVzZVNuYXBzaG90',
  'KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYmZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsKICAgICAgZWxzZSBpZih1',
  'cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJlbmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0',
  'KERhdGUubm93KCkpOwogICAgfQogIH1jYXRjaChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ/jgafjgY3jgb7jgZvj',
  'gpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNzPWZhbHNlO30KICBpZiht',
  'YW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9W107',
  'CiAgc2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTsKICB0cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7',
  'fWNhdGNoKGVycm9yKXt9CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwog',
  'IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj10cnVlOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlOwog',
  'IHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgYWNjb3VudD1yZXN1bHQucm9sZTtyb2xlPWFjY291bnQ7ZmlsdGVy',
  'PXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0OwogICAgdXNlU25hcHNob3QocmVzdWx0',
  'KTsKICAgIHNlc3Npb25TdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpOwogICAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JB',
  'R0Usa2V5KTt9Y2F0Y2goZXJyb3Ipe30KICAgIHNoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7',
  'CiAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogICAgb3BlbkltcG9y',
  'dCgpOwogICAgcmV0dXJuIHRydWU7CiAgfWNhdGNoKGVycm9yKXsKICAgIHNpZ25PdXQoKTsKICAgIHJldHVybiBmYWxzZTsKICB9Cn0KZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpc2lnbk91dCgpO30pOwpkb2N1bWVudC5xdWVy',
  'eVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3luYyh0cnVlKSk7CnJvbGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQu',
  'cXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1l',
  'fHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6J29wZW4nO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xp',
  'bWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5h',
  'Y3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYo',
  'ZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2',
  'ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xp',
  'bWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsK',
  'ICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRh',
  'PWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWlu',
  'JyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30K',
  'ICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5',
  'bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBj',
  'b25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25m',
  'aWd1cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9',
  'Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFd',
  'Py5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAg',
  'ICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwogICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgo',
  'aXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFu',
  'dGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsn',
  'PGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZh',
  'bHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2lu',
  'KCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRl',
  'KSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hl',
  'Y2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcr',
  'ZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50',
  'aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFt',
  'ZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmll',
  'bGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxh',
  'YmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHm',
  'lpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8',
  'ZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0',
  'Ij7pgbjjgpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRl',
  'cnnjga7mmI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHm',
  'rovjgorjga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVu',
  'Z3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+',
  'JzonJzsKICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRl',
  'cklkKSsnIMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3Bh',
  'eWxvYWQubWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8',
  'Zm9ybT4nK3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVj',
  'dG9yKCdmb3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBj',
  'b25zdCBxdWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRl',
  'bXMubWFwKChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57',
  'CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlu',
  'bmVySFRNTD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOCkumBuOaKniddLC4uLmNob2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/',
  'c3VnZ2VzdGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2ljZXMubGVuZ3RoPT09MSltZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0',
  'IHVwZGF0ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1xdWFudGl0aWVzKCk7CiAgICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29u',
  'c3Qgc2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGluZGV4KzEpXTsKICAgICAgaWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1b',
  'Li4ubmV3IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0ZW0saSk9PnJvd1tpXT4wJiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxh',
  'YmVsXV06W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90b3Muc29tZSgoW3VybF0pPT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90',
  'b3NbMF0/LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAg',
  'ICB9KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1',
  'dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3RhcnRzV2l0aCgncS0nKSl1cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBk',
  'YXRlUGhvdG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJyZW50PT57CiAgICBjb25zdCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0',
  'QWxsKCdwYXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25zdCBwaG90b3M9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4p',
  'PT5mb3JtLmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFsdWU/PycnKTsKICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVz',
  'dWx0PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50LHtudW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1l',
  'dGhvZDptZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVudC5lbGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNv',
  'bnN0IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRlZC5tYXAoaXRlbT0+aXRlbS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQs',
  'Li4uaXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhhcyhpdGVtLmlkKSldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBm',
  'aWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnj',
  'ga7nmbrpgIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxlbmd0aCsn5Lu255m76Yyy44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy',
  '5riI44G/44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0',
  'aW5nLmxlbmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291bnQpe3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7',
  'fSwge30sICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxhZnRlcik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVu',
  'SW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlm',
  'KHBlbmRpbmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29wZW5BcnRlcnlJbXBvcnQocGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25z',
  'dCBkcmFmdD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0LmxvYWRpbmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBz',
  'dWdnZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0ZScse3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6',
  'ZHJhZnQucGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJbXBvcnQ9PT1kcmFmdCYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlh',
  'bG9nLm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24pOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJh',
  'ZnQubG9hZGluZz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVhZEltcG9ydCh2YWx1ZSl7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBj',
  'b25zdCBmcmFnbWVudD12YWx1ZS5zbGljZSgnYXJ0ZXJ5PScubGVuZ3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemA',
  'o+aQulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOAgicpO3JldHVybjt9CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21w',
  'b25lbnQoZnJhZ21lbnQpKTsKICAgICAgaWYoIWRhdGF8fGRhdGEuc291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5',
  'KGRhdGEuaXRlbXMpKXRocm93IEVycm9yKCdpbnZhbGlkJyk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAg',
  'IG9wZW5JbXBvcnQoKTsKICAgIH1jYXRjaChlcnJvcil7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OA',
  'gicpO30KICAgIHJldHVybjsKICB9CiAgaWYoIXZhbHVlPy5zdGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAg',
  'dHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAg',
  'IGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklkIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEu',
  'bmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHkvp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIGNvbnN0IGhpbnQ9dmFs',
  'dWU9PnR5cGVvZiB2YWx1ZT09PSdzdHJpbmcnP3ZhbHVlLnRyaW0oKS5zbGljZSgwLDEwMCk6Jyc7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklk',
  'OmRhdGEuc291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxuYW1lOmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRhLnBsYXRmb3JtLAogICAgICBzdG9yZTpoaW50',
  'KGRhdGEuc3RvcmUpLG1ldGhvZDpoaW50KGRhdGEubWV0aG9kKSxwYXR0ZXJuTmFtZTpoaW50KGRhdGEucGF0dGVybk5hbWUpLHBob3RvVXJsOnNhZmVVcmwo',
  'ZGF0YS5waG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemg',
  'vOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihhc3luYyAoe2hhc2h9KT0+',
  'ewogIGlmKGhhc2g/LnN0YXJ0c1dpdGgoJ2FjY2Vzcz0nKSl7CiAgICBjb25zdCB0b2tlbj1oYXNoLnNsaWNlKCdhY2Nlc3M9Jy5sZW5ndGgpOwogICAgaWYo',
  'L15bYS16MC05XXs0MH0kLy50ZXN0KHRva2VuKSYmYXdhaXQgc2lnbkluKHRva2VuKSlnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcn',
  'KTsKICAgIGVsc2UgZmxhc2goJ+OCouOCr+OCu+OCuVVSTOOBjOeEoeWKueOBp+OBmeOAgicpOwogICAgcmV0dXJuOwogIH0KICByZWFkSW1wb3J0KGhhc2gp',
  'OwogIGxldCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3NhdmVkS2V5PWxvY2Fs',
  'U3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwp9KTsK',
  'c2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlzaWJpbGl0',
  'eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
