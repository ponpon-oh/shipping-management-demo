const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes'];

function doGet() {
  return HtmlService.createHtmlOutput(Utilities.newBlob(Utilities.base64Decode(APP_HTML)).getDataAsString('UTF-8'))
    .setTitle('発送管理')
    .setFaviconUrl('https://raw.githubusercontent.com/ponpon-oh/shipping-management-demo/production/parcel-icon.png')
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
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('アクセスURLが無効です。');
  const role = key === props.getProperty('ADMIN_KEY') ? 'admin' : key === props.getProperty('WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('アクセスURLが無効です。');
  const book = SpreadsheetApp.openById(props.getProperty('ORDERS_DB'));
  return {role,orders:book.getSheetByName('発送依頼'),settings:book.getSheetByName('設定'),log:book.getSheetByName('更新履歴'),folder:props.getProperty('QR_FOLDER')};
}
function view_(item,revision) {
  return {...item,qr:item.qr ? true : null,qrRevision:item.qrRevision??(item.qr?1:0),stateRevision:item.stateRevision??0,version:revision};
}
function accessLinks(key) {
  if(context_(key).role!=='admin')throw Error('管理者のみアクセスURLを表示できます。');
  const props=PropertiesService.getScriptProperties();
  return {admin:props.getProperty('ADMIN_KEY'),worker:props.getProperty('WORKER_KEY')};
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
  'InBvbGl0ZSI+PC9zcGFuPjwvZGl2PjxkaXYgaWQ9ImFwcCI+PC9kaXY+PC9zZWN0aW9uPjwvbWFpbj4KPGRpdiBpZD0ic3RhdHVzIiByb2xlPSJzdGF0dXMi',
  'PjwvZGl2PjxkaWFsb2cgaWQ9ImRpYWxvZyIgYXJpYS1sYWJlbGxlZGJ5PSJkaWFsb2ctdGl0bGUiPjwvZGlhbG9nPgo8c2NyaXB0IHR5cGU9Im1vZHVsZSI+',
  'Y29uc3Qgc3RvcmVzID0gWyfjgrvjg5bjg7PjgqTjg6zjg5bjg7MnLCfjg5XjgqHjg5/jg6rjg7zjg57jg7zjg4gnLCfjg63jg7zjgr3jg7MnLCfjg53jgrnj',
  'g4jmipXlh70nXTsKY29uc3QgcGxhdGZvcm1zID0gWyfjg6Hjg6vjgqvjg6onLCfjg6Hjg6vjgqvjg6pTaG9wcycsJ+ODpOODleOCquOCrycsJ+OBneOBruS7',
  'liddOwpjb25zdCBzdGF0ZXMgPSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+aiseWMhea4iOOBvycsZG9uZTon55m66YCB5riI44G/Jyxub3Rp',
  'ZmllZDon44OV44Oq44Oe44K144Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBpc1NoaXBwZWQg',
  'PSBpdGVtID0+IFsnZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0aW5nJywncGFj',
  'a2VkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBkaWFsb2cgPSBk',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGljZSA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMnKTsKY29uc3Qg',
  'cm9sZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKY29uc3QgTE9HSU5fU1RPUkFHRT0nc2hpcHBpbmctcHJvZHVjdGlvbi1rZXknOwpjb25z',
  'dCBMT0dJTl9VUkw9J2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVph',
  'cldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyc7CmNvbnN0IHdvcmtlclByZXZpZXc9KCk9PmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09',
  'J3dvcmtlcic7CmNvbnN0IGRhdGUgPSBuZXcgSW50bC5EYXRlVGltZUZvcm1hdCgnamEtSlAnLHtkYXRlU3R5bGU6J3Nob3J0Jyx0aW1lU3R5bGU6J3Nob3J0',
  'J30pOwpsZXQgcGVuZGluZ0ltcG9ydD1udWxsOwpsZXQgaXRlbXM9W10sIHJvbGU9J3dvcmtlcicsIGFjY291bnQ9bnVsbCwga2V5PScnLCBzZXR0aW5nc1Zl',
  'cnNpb249MCwgcmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2UsIHdyaXRlU2VxdWVuY2U9MDsKbGV0IGZpbHRlciA9IHJvbGUgPT09ICdhZG1pbicgPyAnYWxsJyA6',
  'ICdvcGVuJywgc3RvcmVGaWx0ZXIgPSAnJywgcXVlcnkgPSAnJywgbGltaXQgPSAyNDsKbGV0IHNhdmluZyA9IGZhbHNlLCBub3RpY2VUaW1lcjsKY29uc3Qg',
  'ZXNjID0gdmFsdWUgPT4gU3RyaW5nKHZhbHVlID8/ICcnKS5yZXBsYWNlKC9bJjw+IiddL2csIGMgPT4gKHsnJic6JyZhbXA7JywnPCc6JyZsdDsnLCc+Jzon',
  'Jmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBidG4gPSAoYWN0aW9uLGxhYmVsLHN0eWxlPScnKSA9PiBgPGJ1dHRvbiB0eXBl',
  'PSJidXR0b24iIGRhdGEtYWN0aW9uPSIke2FjdGlvbn0iIGNsYXNzPSIke3N0eWxlfSI+JHtsYWJlbH08L2J1dHRvbj5gOwpjb25zdCBvcHRpb25zID0gKHZh',
  'bHVlcyxjdXJyZW50KSA9PiB2YWx1ZXMubWFwKChbdmFsdWUsbGFiZWxdKSA9PiBgPG9wdGlvbiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgJHt2YWx1ZT09PWN1',
  'cnJlbnQ/J3NlbGVjdGVkJzonJ30+JHtlc2MobGFiZWwpfTwvb3B0aW9uPmApLmpvaW4oJycpOwpjb25zdCBub3JtYWxpemUgPSB2YWx1ZSA9PiB2YWx1ZS5u',
  'b3JtYWxpemUoJ05GS0MnKS50b0xvd2VyQ2FzZSgpOwpjb25zdCBuZWVkc1FyID0gaXRlbSA9PiBpc09wZW4oaXRlbSkgJiYgaXRlbS5mbG93LnFyQnkgIT09',
  'ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgZmlsdGVycyA9IHsKICBhbGw6WyfjgZnjgbnjgaYnLCAoKSA9PiB0cnVlXSxvcGVuOlsn5pyq55m66YCB44GZ',
  '44G544GmJyxpc09wZW5dLAogIHdhaXRpbmc6W3N0YXRlcy53YWl0aW5nLGk9Pmkuc3RhdGU9PT0nd2FpdGluZyddLHBhY2tlZDpbc3RhdGVzLnBhY2tlZCxp',
  'PT5pLnN0YXRlPT09J3BhY2tlZCddLAogIGRvbmU6W3N0YXRlcy5kb25lLGk9Pmkuc3RhdGU9PT0nZG9uZSddLG5vdGlmaWVkOltzdGF0ZXMubm90aWZpZWQs',
  'aT0+aS5zdGF0ZT09PSdub3RpZmllZCddLAogIHFyOlsnUVLjgrPjg7zjg4nmnKrnmbvpjLInLG5lZWRzUXJdLAogIG5vdGlmaWNhdGlvbjpbJ+eZuumAgemA',
  'muefpeacquWHpueQhicsaT0+aS5zdGF0ZT09PSdkb25lJyYmIWkuZmxvdy5za2lwTm90aWZpY2F0aW9uXSxjYW5jZWxsZWQ6W3N0YXRlcy5jYW5jZWxsZWQs',
  'aT0+aS5zdGF0ZT09PSdjYW5jZWxsZWQnXQp9Owpjb25zdCBwb3N0ID0gaXRlbSA9PiBpdGVtLnN0b3JlID09PSAn44Od44K544OI5oqV5Ye9JzsKY29uc3Qg',
  'c2FmZVVybCA9IHZhbHVlID0+IHsKICB0cnkge2NvbnN0IHVybD1uZXcgVVJMKHZhbHVlKTtyZXR1cm4gWydodHRwOicsJ2h0dHBzOiddLmluY2x1ZGVzKHVy',
  'bC5wcm90b2NvbCk/dXJsLmhyZWY6Jyc7fQogIGNhdGNoe3JldHVybiAnJzt9Cn07CmNvbnN0IGJhZGdlcyA9IGl0ZW0gPT4gJzxzcGFuIGNsYXNzPSJiYWRn',
  'ZSI+JysoaXRlbS5xcj8nUVLnmbvpjLLmuIjjgb8nOml0ZW0uZmxvdy5xckJ5PT09J25vbmUnPydRUuS4jeimgSc6J1FS5pyq55m76YyyIMK3ICcrcXJSb2xl',
  'c1tpdGVtLmZsb3cucXJCeV0pKyc8L3NwYW4+JzsKY29uc3QgZGVmYXVsdHMgPSAoKSA9PiAoe3BsYWNlczpbLi4uc3RvcmVzXSxtZXRob2RzOlsn5a6F5oCl',
  '5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJywn44KG44GG44OR44Kx44OD44OI',
  '44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddLGxvZzpbXX0pOwpjb25zdCBxclJvbGVzPXthZG1pbjon566h55CG6ICFJyx3',
  'b3JrZXI6J+eZuumAgeaLheW9k+iAhScsbm9uZTon55m76Yyy5LiN6KaBJ307CmNvbnN0IGRlZmF1bHRGbG93PXN0b3JlPT5zdG9yZT09PSfjg53jgrnjg4jm',
  'ipXlh70nP3txckJ5Oid3b3JrZXInLHBhY2s6ZmFsc2V9OntxckJ5OidhZG1pbicscGFjazp0cnVlfTsKY29uc3Qgd2l0aEZsb3c9aXRlbT0+KHsuLi5pdGVt',
  'LGZsb3c6aXRlbS5mbG93Pz97Li4uZGVmYXVsdEZsb3coaXRlbS5zdG9yZSksLi4uKGl0ZW0ucXJSZXF1aXJlZD09PWZhbHNlJiYhcG9zdChpdGVtKT97cXJC',
  'eTonbm9uZSd9Ont9KX19KTsKY29uc3QgZmxvd0xhYmVsPWZsb3c9PmZsb3cuc2tpcE5vdGlmaWNhdGlvbj8n55u05o6l55m66YCB5riI44G/77yI55m66YCB',
  '6YCa55+l5LiN6KaB77yJJzpmbG93LnBhY2s/J+aiseWMhea4iOOBv+OCkue1jOeUsSc6J+ebtOaOpeeZuumAgea4iOOBvyc7CmZ1bmN0aW9uIHVuZG9UYXJn',
  'ZXQoaXRlbSl7CiAgY29uc3QgbGFzdD1pdGVtLnN0YXR1c0hpc3Rvcnk/LlswXTsKICBpZihsYXN0KXJldHVybiBsYXN0LmtpbmQ9PT0nbW92ZScmJmxhc3Qu',
  'dG89PT1pdGVtLnN0YXRlJiYocm9sZT09PSdhZG1pbid8fGxhc3QuYnk9PT0nd29ya2VyJyk/bGFzdC5mcm9tOm51bGw7CiAgcmV0dXJuIHJvbGU9PT0nYWRt',
  'aW4nPyh7cGFja2VkOid3YWl0aW5nJyxkb25lOml0ZW0uZmxvdy5wYWNrPydwYWNrZWQnOid3YWl0aW5nJyxub3RpZmllZDonZG9uZSd9W2l0ZW0uc3RhdGVd',
  'Pz9udWxsKTpudWxsOwp9CmZ1bmN0aW9uIHN0YXR1c0xvZyhpdGVtKXsKICBjb25zdCBsb2dzPWl0ZW0uc3RhdHVzSGlzdG9yeT8/W107CiAgY29uc3QgZm9y',
  'bWF0PWVudHJ5PT5kYXRlLmZvcm1hdChlbnRyeS5hdCkrJyDCtyAnKyhlbnRyeS5ieT09PSd3b3JrZXInPyfnmbrpgIHmi4XlvZPogIUnOifnrqHnkIbogIUn',
  'KSsnIMK3ICcrCiAgICAoZW50cnkua2luZD09PSdjcmVhdGUnPyfkvp3poLznmbvpjLInOmVudHJ5LmtpbmQ9PT0ncm91dGUnPyfnmbrpgIHjg6vjg7zjg6vj',
  'gpLlpInmm7QnOmVudHJ5LmtpbmQ9PT0ndW5kbyc/J+eKtuaFi+OCkuaIu+OBmSc6J+eKtuaFi+OCkuWkieabtCcpKwogICAgJyDCtyAnKyhlbnRyeS5mcm9t',
  'P3N0YXRlc1tlbnRyeS5mcm9tXSsnIOKGkiAnOicnKStzdGF0ZXNbZW50cnkudG9dOwogIGNvbnN0IGxvZz1sb2dzLmxlbmd0aD8nPGRldGFpbHMgY2xhc3M9',
  'InN1YnRsZSI+PHN1bW1hcnk+5pON5L2c44Ot44KwICcrbG9ncy5sZW5ndGgrJ+S7tiDCtyAnK2VzYyhmb3JtYXQobG9nc1swXSkpKyc8L3N1bW1hcnk+PG9s',
  'PicrCiAgICBsb2dzLm1hcChlbnRyeT0+JzxsaT4nK2VzYyhmb3JtYXQoZW50cnkpKSsnPC9saT4nKS5qb2luKCcnKSsnPC9vbD48L2RldGFpbHM+JzonPHNw',
  'YW4gY2xhc3M9InN1YnRsZSI+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KTPC9zcGFuPic7CiAgY29uc3QgdW5kbz11bmRvVGFyZ2V0KGl0ZW0pJiYh',
  'd29ya2VyUHJldmlldygpP2J0bigndW5kbycsJ+ebtOWJjeOBruaTjeS9nOOCkuaIu+OBmScpOicnOwogIHJldHVybiAnPGRpdiBjbGFzcz0ibGluZSI+Jyts',
  'b2crdW5kbysnPC9kaXY+JzsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnXSxb',
  'J+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG44GG44OR44Kx44OD44OIJywn44KG44GG',
  '44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10KXS5mbGF0TWFwKCht',
  'ZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4uLmRlZmF1bHRGbG93KHN0b3Jlc1tpbmRl',
  'eF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9OwpmdW5jdGlvbiBjYXJkKGl0ZW0pewogIGNv',
  'bnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2VsbGVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0',
  'ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m76YyyJykpOwogIGlmKChyb2xlPT09J2Fk',
  'bWluJyYmaXNPcGVuKGl0ZW0pKXx8KHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9uKSkg',
  'YWN0aW9ucy5wdXNoKGJ0bignbGluZScsJ0xJTkXjgaflhbHmnIknKSk7CiAgaWYoaXRlbS5xcikgYWN0aW9ucy5wdXNoKGJ0bigncXInLCdRUuOCs+ODvOOD',
  'ieihqOekuicscm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1hcnknOicnKSk7CiAgaWYocm9sZT09PSd3b3JrZXInKXsKICAg',
  'IGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1c2goYnRuKCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFy',
  'eScpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFjayYmaXNPcGVuKGl0ZW0pKSkgYWN0aW9ucy5wdXNoKG5lZWRzUXIo',
  'aXRlbSkgPyAnPGJ1dHRvbiBkaXNhYmxlZD7nmbrpgIHlrozkuobvvIhRUuacqueZu+mMsu+8iTwvYnV0dG9uPicgOiBidG4oJ3NoaXAnLCfnmbrpgIHlrozk',
  'uoYnLGl0ZW0ucXI/Jyc6J3ByaW1hcnknKSk7CiAgfWVsc2UgaWYoaXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4oJ2Vk',
  'aXQnLCfnt6jpm4YnKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pIGFjdGlvbnMucHVzaChidG4o',
  'J25vdGlmeScsJ+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpc09wZW4oaXRlbSkpIGFjdGlvbnMucHVzaChidG4o',
  'J2NhbmNlbCcsJ+OCreODo+ODs+OCu+ODqycsJ2RhbmdlcicpKTsKICB9CiAgY29uc3QgY29udHJvbHM9d29ya2VyUHJldmlldygpP2FjdGlvbnMubWFwKGh0',
  'bWw9Pmh0bWwuaW5jbHVkZXMoJ2RhdGEtYWN0aW9uPSJxciInKT9odG1sOmh0bWwucmVwbGFjZSgnPGJ1dHRvbicsJzxidXR0b24gZGlzYWJsZWQnKSk6YWN0',
  'aW9uczsKICByZXR1cm4gYDxhcnRpY2xlIGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0ZW0uaWR9Ij48ZGl2IGNsYXNzPSJsaW5lIj48c3BhbiBjbGFzcz0i',
  'YmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtzdGF0ZXNbaXRlbS5zdGF0ZV19PC9zcGFuPjxzcGFuIGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0uY29kZSl9PC9z',
  'cGFuPjwvZGl2PgogICR7aXRlbS5zdGF0ZT09PSdkb25lJyYmaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24/JzxwIGNsYXNzPSJzdWJ0bGUiPueZuumAgemA',
  'muefpeS4jeimgTwvcD4nOicnfSR7c3RhdHVzTG9nKGl0ZW0pfQogICR7aXRlbS5leHRlcm5hbD8uc291cmNlPT09J2FydGVyeSc/YDxwIGNsYXNzPSJzdWJ0',
  'bGUiPkFydGVyeSAke2VzYyhpdGVtLmV4dGVybmFsLnNvdXJjZU9yZGVySWQpfSDCtyDojbfniakgJHtlc2MoaXRlbS5leHRlcm5hbC5wYXJjZWxJZCl9PC9w',
  'PmA6Jyd9CiAgPGgyPiR7ZXNjKGl0ZW0ubmFtZSl9PC9oMj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/YDxwIGNsYXNzPSJwaG90byI+PGEgaHJlZj0iJHtl',
  'c2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj4ke2VzYyhzYWZlVXJsKGl0ZW0u',
  'cGhvdG9VcmwpKX08L2E+PC9wPmA6IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRlbS5tZXRob2QpfTwvZGl2PjxkaXYgY2xhc3M9InN1',
  'YnRsZSI+JHtlc2MoaXRlbS5wbGF0Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTmiYAgJHtlc2MoaXRlbS5sb2NhdGlvbil9YCA6ICcn',
  'fTwvZGl2PgogICR7aXRlbS5wYXR0ZXJuTmFtZSA/IGA8ZGl2IGNsYXNzPSJzdWJ0bGUiPumAgeaWmeODkeOCv+ODvOODsyAke2VzYyhpdGVtLnBhdHRlcm5O',
  'YW1lKX08L2Rpdj5gIDogJyd9JHtpdGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3RydWN0aW9ucyl9',
  'PC9wPmAgOiAnJ308ZGl2IGNsYXNzPSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7Y29udHJvbHMuam9pbign',
  'Jyl9PC9kaXY+PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zLmZpbHRlcihpdGVtPT5yb2xlPT09J2FkbWluJ3x8',
  'aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKTt9CmZ1bmN0aW9uIHJlbmRlcigpewogIGZvcihjb25zdCBuYW1lIG9mIHJvbGVzKXsKICAgIGNvbnN0IHRhYj1k',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKTsKICAgIHRhYi5oaWRkZW49YWNjb3VudCE9PSdhZG1pbic7CiAgICB0YWIuc2V0QXR0cmlidXRlKCdh',
  'cmlhLXByZXNzZWQnLFN0cmluZyhyb2xlPT09bmFtZSkpOwogIH0KICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYWN0b3InKS50ZXh0Q29udGVudD13b3Jr',
  'ZXJQcmV2aWV3KCk/J+eZuumAgeaLheW9k+iAheODk+ODpeODvO+8iOmWsuimp+OBruOBv++8iSc6YWNjb3VudD09PSdhZG1pbic/J+euoeeQhuiAhSc6J+eZ',
  'uumAgeaLheW9k+iAhSc7CiAgaWYocm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNldHRpbmdzKCk7cmV0dXJuO30KICBjb25zdCBjb3VudGVyS2V5cyA9IHJv',
  'bGU9PT0nYWRtaW4nP1snd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnLCdxcicsJ25vdGlmaWNhdGlvbiddOlsnd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnXTsK',
  'ICBjb25zdCBmaWx0ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/WydhbGwnLCdvcGVuJywuLi5jb3VudGVyS2V5cywnbm90aWZpZWQnLCdjYW5jZWxsZWQnXTpb',
  'J29wZW4nLC4uLmNvdW50ZXJLZXlzXTsKICBhcHAuaW5uZXJIVE1MID0gYDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfnmbrp',
  'gIHnrqHnkIYnOifnmbrpgIHjgZnjgovllYblk4EnfTwvaDE+JHtyb2xlPT09J2FkbWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73liqAn',
  'LCdwcmltYXJ5Jyk6Jyd9PC9kaXY+CiAgPGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249InN0',
  'YXQiIGRhdGEtZmlsdGVyPSIke2tleX0iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlzaWJs',
  'ZUl0ZW1zKCkuZmlsdGVyKGZpbHRlcnNba2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ryb25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xh',
  'c3M9InBsYWNlcyIgcm9sZT0iZ3JvdXAiIGFyaWEtbGFiZWw9IueZuumAgeWFiCI+JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChbLi4u',
  'cHJlZmVyZW5jZXMucGxhY2VzLC4uLml0ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5tYXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1dHRv',
  'biBkYXRhLWFjdGlvbj0icGxhY2UiIGRhdGEtcGxhY2U9IicrZXNjKHZhbHVlKSsnIiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUpKyci',
  'PicrZXNjKGxhYmVsKSsnPC9idXR0b24+Jykuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5cGU9',
  'InNlYXJjaCIgYXJpYS1sYWJlbD0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOBp+ak',
  'nOe0oiIgdmFsdWU9IiR7ZXNjKHF1ZXJ5KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBhcmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0ZXJL',
  'ZXlzLm1hcChrZXk9PltrZXksZmlsdGVyc1trZXldWzBdXSksZmlsdGVyKX08L3NlbGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1YnRs',
  'ZSIgYXJpYS1saXZlPSJwb2xpdGUiPjwvcD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9vbHMi',
  'PjwvZGl2PgpgOwogIHJlbmRlckNhcmRzKCk7Cn0KZnVuY3Rpb24gcmVuZGVyU2V0dGluZ3MoKXsKICBjb25zdCBhY3Rpb25zPShrZXksaSxsYWJlbCk9Plsn',
  'dXAnLCdkb3duJ10ubWFwKChkaXJlY3Rpb24saW5kZXgpPT57CiAgICBjb25zdCBkaXNhYmxlZD1pKyhpbmRleD8xOi0xKTwwfHxpKyhpbmRleD8xOi0xKT49',
  'cHJlZmVyZW5jZXNba2V5XS5sZW5ndGg7CiAgICBjb25zdCBuYW1lPWxhYmVsKyfjgpInKyhpbmRleD8n5LiLJzon5LiKJykrJ+OBuOenu+WLlSc7CiAgICBy',
  'ZXR1cm4gJzxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJytkaXJlY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEt',
  'aW5kZXg9IicraSsnIiBhcmlhLWxhYmVsPSInK2VzYyhuYW1lKSsnIiB0aXRsZT0iJytlc2MobmFtZSkrJyInKyhkaXNhYmxlZD8nIGRpc2FibGVkJzonJykr',
  'Jz4nKyhpbmRleD8n4oaTJzon4oaRJykrJzwvYnV0dG9uPic7CiAgfSkuam9pbignJykrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LGksJ+WkieabtCcpK3Nl',
  'dHRpbmdCdXR0b24oJ2RlbGV0ZScsa2V5LGksJ+WJiumZpCcpOwogIGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxo',
  'Mj4nK2xhYmVsKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JytwcmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFs',
  'dWUpKyc8L3NwYW4+JythY3Rpb25zKGtleSxpLHZhbHVlKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn',
  '6L+95YqgJykrJzwvc2VjdGlvbj4nOwogIGNvbnN0IHJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytl',
  'c2Moci5zdG9yZSkrJyDCtyAnK2VzYyhyLm1ldGhvZCkrJzwvc3Ryb25nPjxicj5RUu+8micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIp',
  'Kyc8L3NwYW4+JythY3Rpb25zKCdyb3V0ZXMnLGksci5zdG9yZSsn44O7JytyLm1ldGhvZCkrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVm',
  'ZXJlbmNlcy5sb2cubWFwKGU9Pic8ZGl2IGNsYXNzPSJlbnRyeSI+Jytlc2MoZGF0ZS5mb3JtYXQoZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+',
  'Jykuam9pbignJyk7CiAgYXBwLmlubmVySFRNTD0nPGgxPuioreWumjwvaDE+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNlcycsJ+eZuumAgeWg',
  'tOaJgCcpK25hbWVzKCdtZXRob2RzJywn55m66YCB5pa55rOVJykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZ',
  'uumAgeODq+ODvOODqzwvaDI+PHA+55m66YCB5aC05omA44O75pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnjgpLoqK3lrprjgZfj',
  'gb7jgZnjgII8L3A+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3JvdXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLC0xLCfnmbrpgIHj',
  'g6vjg7zjg6vjgpLov73liqAnKSsnPC9zZWN0aW9uPjxkZXRhaWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+5pON5L2c44Ot44Kw',
  '77yIJytwcmVmZXJlbmNlcy5sb2cubGVuZ3RoKyfku7bvvIk8L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOCiuOBvuOBm+OCk+OA',
  'gjwvcD4nKSsnPC9kZXRhaWxzPjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCouOCr+OCu+OCuVVSTDwvaDI+JytidG4oJ2Fj',
  'Y2Vzcy1saW5rcycsJ+OCouOCr+OCu+OCuVVSTOOCkuihqOekuicpKyc8L3NlY3Rpb24+JzsKfQphc3luYyBmdW5jdGlvbiBzaG93QWNjZXNzTGlua3MoKXsK',
  'ICBjb25zdCBhY3RpdmU9a2V5OwogIGNvbnN0IGxpbmtzPWF3YWl0IGNhbGwoJ2FjY2Vzc0xpbmtzJyk7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUh',
  'PT0nc2V0dGluZ3MnfHxhY3RpdmUhPT1rZXkpcmV0dXJuOwogIGNvbnN0IGZpZWxkPShsYWJlbCx0b2tlbik9Pic8bGFiZWw+JytsYWJlbCsnPGlucHV0IHR5',
  'cGU9InRleHQiIHJlYWRvbmx5IHZhbHVlPSInK2VzYyhMT0dJTl9VUkwrJyNhY2Nlc3M9Jyt0b2tlbikrJyI+PC9sYWJlbD4nOwogIHNob3coJ+OCouOCr+OC',
  'u+OCuVVSTCcsJzxwPuS9v+OBhuS6uuOBruW9ueWJsuOBq+WQiOOBhlVSTOOCkuWFseacieOBl+OBpuOBj+OBoOOBleOBhOOAgjwvcD4nK2ZpZWxkKCfnrqHn',
  'kIbogIXnlKgnLGxpbmtzLmFkbWluKStmaWVsZCgn55m66YCB5ouF5b2T6ICF55SoJyxsaW5rcy53b3JrZXIpKTsKICBmb3IoY29uc3QgaW5wdXQgb2YgZGlh',
  'bG9nLnF1ZXJ5U2VsZWN0b3JBbGwoJ2lucHV0JykpaW5wdXQuYWRkRXZlbnRMaXN0ZW5lcignZm9jdXMnLCgpPT5pbnB1dC5zZWxlY3QoKSk7Cn0KZnVuY3Rp',
  'b24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4gJzxidXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdzLScrYWN0aW9u',
  'KyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFiZWwrJzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBkYXRlU2V0dGlu',
  'ZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBjb25zdCBiYXNlPXByZWZlcmVuY2VzOwogIGNvbnN0IGluZGV4PU51',
  'bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1saXN0W2luZGV4XTsKICBjb25zdCBsYWJlbD17cGxhY2VzOifnmbrp',
  'gIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vjg7zjg6snfVtrZXldOwogIGNvbnN0IGZpZWxkPWtleT09PSdwbGFj',
  'ZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0KT0+Y29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKTsKICBpZihhY3Rp',
  'b249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93bicpewogICAgY29uc3QgdGFyZ2V0PWluZGV4KyhhY3Rpb249PT0nc2V0dGluZ3Mt',
  'dXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5sZW5ndGh8fCFlbnRyeSlyZXR1cm47CiAgICBjb25zdCBzb3J0ZWQ9Wy4uLmxpc3Rd',
  'OwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0ZWRbdGFyZ2V0XSxzb3J0ZWRbaW5kZXhdXTsKICAgIHJldHVybiBwZXJzaXN0KHtb',
  'a2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7QnKTsKICB9CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29u',
  'c3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1ldGhvZDplbnRyeTsKICAgIGNvbnN0IGNoYW5nZXM9e1trZXldOmxp',
  'c3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMnKWNoYW5nZXMucm91dGVzPWJhc2Uucm91dGVzLmZpbHRlcihyb3V0',
  'ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlvbihsYWJlbCsn44KS5YmK6ZmkJywnPHA+Jytlc2ModGl0bGUpKyc8L3A+PHA+5paw',
  '6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL44KJ5aSW44GX44G+44GZ44CC55m76Yyy5riI44G/44Gu5L6d6aC844Gr44Gv5L+d',
  '5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnBlcnNpc3QoY2hhbmdlcyxsYWJlbCsn44KS5YmK6Zmk',
  'IOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJlcGxhY2U9dmFsdWU9PmluZGV4PDA/Wy4uLmxpc3QsdmFsdWVdOmxpc3QubWFwKCh2',
  'LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRlcycpewogICAgaWYoIXByZWZlcmVuY2VzLnBsYWNlcy5sZW5ndGh8fCFwcmVmZXJl',
  'bmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m66YCB5aC05omA44Go55m66YCB5pa55rOV44KS55m76Yyy44GX44Gm44GP44Gg44GV',
  '44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0RmxvdyhwcmVmZXJlbmNlcy5wbGFjZXNbMF0pOwogICAgY29uc3QgZmllbGRzPWZv',
  'cm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5zdG9yZSxwcmVmZXJlbmNlcy5wbGFjZXNdLFsn55m66YCB5pa55rOVJywnbWV0aG9k',
  'JyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAgICBzaG93KGVudHJ5PyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOifnmbrpgIHj',
  'g6vjg7zjg6vjgpLov73liqAnLCc8Zm9ybT4nK2ZpZWxkcysnPGxhYmVsPlFS55m76Yyy5ouF5b2TPHNlbGVjdCBuYW1lPSJxckJ5Ij4nK29wdGlvbnMoT2Jq',
  'ZWN0LmVudHJpZXMocXJSb2xlcyksY3VycmVudC5xckJ5KSsnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+44K544OG44O844K/44K544Gu6YCy44G/5pa5PHNl',
  'bGVjdCBuYW1lPSJwYWNrIj4nK29wdGlvbnMoW1sneWVzJywn5qKx5YyF5b6F44GhIOKGkiDmorHljIXmuIjjgb8g4oaSIOeZuumAgea4iOOBvyddLFsnbm8n',
  'LCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOBvyddLFsnc2tpcCcsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/77yI55m66YCB6YCa55+l5LiN',
  '6KaB77yJJ11dLGN1cnJlbnQuc2tpcE5vdGlmaWNhdGlvbj8nc2tpcCc6Y3VycmVudC5wYWNrPyd5ZXMnOidubycpKyc8L3NlbGVjdD48L2xhYmVsPjxidXR0',
  'b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogICAgaGFuZGxlRm9ybShmb3JtPT57CiAg',
  'ICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgICAgaWYobGlzdC5zb21lKChyLGkpPT5pIT09aW5k',
  'ZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhvZCkpdGhyb3cgRXJyb3IoJ+OBk+OBrue1hOOBv+WQiOOCj+OBm+OB',
  'r+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25zdCByb3V0ZT17Li4udmFsdWVzLHBhY2s6dmFsdWVzLnBhY2s9PT0n',
  'eWVzJywuLi4odmFsdWVzLnBhY2s9PT0nc2tpcCc/e3NraXBOb3RpZmljYXRpb246dHJ1ZX06e30pfTsKICAgICAgcmV0dXJuIHBlcnNpc3Qoe3JvdXRlczpy',
  'ZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0ZS5zdG9yZSsnIMK3ICcrcm91dGUubWV0aG9kKTsKICAgIH0pOwog',
  'ICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS6L+95YqgJyksJzxmb3JtPjxsYWJlbD4nK2xhYmVsKyc8aW5wdXQg',
  'bmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVuZ3RoPSIxMDAiPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFy',
  'eSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB2YWx1ZT1mb3Jt',
  'LmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5zb21lKCh2LGkpPT5pIT09aW5kZXgmJnY9PT12YWx1ZSkpdGhyb3cg',
  'RXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3Qgcm91dGVzPWVudHJ5P2Jhc2Uucm91',
  'dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIpOmJhc2Uucm91dGVzOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXld',
  'OnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFiZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1ZSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAg',
  'Y29uc3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVy',
  'c1tmaWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVt',
  'Lm5hbWUpLmluY2x1ZGVzKHNlYXJjaCkpOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNyZXN1bHRzJykudGV4dENvbnRlbnQgPSBmb3VuZC5sZW5ndGgr',
  'J+S7tic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2NhcmRzJykuaW5uZXJIVE1MID0gZm91bmQuc2xpY2UoMCxsaW1pdCkubWFwKGNhcmQpLmpvaW4o',
  'JycpIHx8ICc8cCBjbGFzcz0iZW1wdHkiPuipsuW9k+OBmeOCi+WVhuWTgeOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nOwogIGRvY3VtZW50LnF1ZXJ5U2Vs',
  'ZWN0b3IoJyNtb3JlJykuaW5uZXJIVE1MID0gZm91bmQubGVuZ3RoPmxpbWl0ID8gYnRuKCdtb3JlJyxg44KC44Gj44Go6KGo56S677yI5q6L44KKICR7Zm91',
  'bmQubGVuZ3RoLWxpbWl0feS7tu+8iWApIDogJyc7Cn0KZnVuY3Rpb24gZmxhc2godGV4dCl7CiAgbm90aWNlLnRleHRDb250ZW50PXRleHQ7CiAgY2xlYXJU',
  'aW1lb3V0KG5vdGljZVRpbWVyKTsKICBub3RpY2VUaW1lcj1zZXRUaW1lb3V0KCgpPT5ub3RpY2UudGV4dENvbnRlbnQ9JycsMzMwMCk7Cn0KZnVuY3Rpb24g',
  'c2hvdyh0aXRsZSxib2R5KXsKICBjb25zdCBvcGVuID0gZGlhbG9nLm9wZW47CiAgZGlhbG9nLmlubmVySFRNTD1gPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgy',
  'IGlkPSJkaWFsb2ctdGl0bGUiPiR7dGl0bGV9PC9oMj4ke2J0bignY2xvc2UnLCfplonjgZjjgosnKX08L2Rpdj4ke2JvZHl9PHAgY2xhc3M9ImVycm9yIiBy',
  'b2xlPSJhbGVydCI+PC9wPmA7CiAgaWYoIW9wZW4pIGRpYWxvZy5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiBpdGVtSW5mbyhpdGVtKXtyZXR1cm4gYDxwPiR7',
  'ZXNjKGl0ZW0ubmFtZSl9IMK3ICR7ZXNjKGl0ZW0uY29kZSl9PGJyPiR7ZXNjKGl0ZW0uc3RvcmUpfTwvcD5gO30KZnVuY3Rpb24gZm9ybUZpZWxkcyhmaWVs',
  'ZHMpe3JldHVybiBmaWVsZHMubWFwKChbbGFiZWwsbmFtZSx2YWx1ZSxjaG9pY2VzXSk9PmA8bGFiZWw+JHtsYWJlbH0ke2Nob2ljZXM/YDxzZWxlY3QgbmFt',
  'ZT0iJHtuYW1lfSI+JHtvcHRpb25zKGNob2ljZXMubWFwKHM9PltzLHNdKSx2YWx1ZSl9PC9zZWxlY3Q+YDpgPGlucHV0IG5hbWU9IiR7bmFtZX0iIHZhbHVl',
  'PSIke2VzYyh2YWx1ZSl9IiBtYXhsZW5ndGg9IiR7bmFtZT09PSdwaG90b1VybCc/MjA0ODoxMDB9IiAke1snY29kZScsJ25hbWUnLCdtZXRob2QnXS5pbmNs',
  'dWRlcyhuYW1lKT8ncmVxdWlyZWQnOicnfT5gfTwvbGFiZWw+YCkuam9pbignJyk7fQpjb25zdCBjb25maWd1cmVkUGxhY2VzPSgpPT5wcmVmZXJlbmNlcy5w',
  'bGFjZXMuZmlsdGVyKHN0b3JlPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSkpOwpjb25zdCBjb25maWd1cmVk',
  'TWV0aG9kcz1zdG9yZT0+cHJlZmVyZW5jZXMubWV0aG9kcy5maWx0ZXIobWV0aG9kPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3Rv',
  'cmU9PT1zdG9yZSYmcm91dGUubWV0aG9kPT09bWV0aG9kKSk7CmZ1bmN0aW9uIGVkaXQoaXRlbSxkcmFmdCxzdWdnZXN0aW9uKXsKICBjb25zdCB4PWl0ZW18',
  'fGRyYWZ0fHx7fTsKICBpZighaXRlbSYmIXByZWZlcmVuY2VzLnJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumAgeODq+OD',
  'vOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIGNvbnN0IGxvY2F0aW9ucz1bLi4ubmV3IFNldChbLi4uY29uZmlndXJlZFBsYWNlcygp',
  'LC4uLihpdGVtPy5zdG9yZT9baXRlbS5zdG9yZV06W10pXSldOwogIGNvbnN0IHN1Z2dlc3RlZD1zdWdnZXN0aW9uPy5zdG9yZTsKICBzaG93KGl0ZW0/J+eZ',
  'uumAgeS+nemgvOOCkue3qOmbhic6ZHJhZnQ/J+alveWZqOeuoeeQhuOBi+OCieeZuumAgeS+nemgvOOCkueZu+mMsic6J+eZuumAgeS+nemgvOOCkui/veWK',
  'oCcsYDxmb3JtIGlkPSJlZGl0LWZvcm0iPgogICR7ZHJhZnQ/YDxwPuWHuuiNt+eVquWPtyAke2VzYyhkcmFmdC5zb3VyY2VPcmRlcklkKX0ke2RyYWZ0Lm1l',
  'dGhvZD8nIMK3IOWFg+OBrueZuumAgeaWueazlSAnK2VzYyhkcmFmdC5tZXRob2QpOicnfTwvcD5gOicnfQogICR7Zm9ybUZpZWxkcyhbWyfllYblk4FJRCcs',
  'J2NvZGUnLHguY29kZV0sWyfllYblk4HlkI0nLCduYW1lJyx4Lm5hbWVdLFsn6LKp5aOy5YWIJywncGxhdGZvcm0nLHgucGxhdGZvcm0/P3BsYXRmb3Jtc1sw',
  'XSxbLi4ubmV3IFNldChbLi4ucGxhdGZvcm1zLC4uLih4LnBsYXRmb3JtP1t4LnBsYXRmb3JtXTpbXSldKV1dLFsn55m66YCB5aC05omAJywnc3RvcmUnLGl0',
  'ZW0/LnN0b3JlPz9zdWdnZXN0ZWQsZHJhZnQmJiFzdWdnZXN0ZWQ/WycnLC4uLmxvY2F0aW9uc106bG9jYXRpb25zXSxbJ+eZuumAgeaWueazlScsJ21ldGhv',
  'ZCcseC5tZXRob2QsW11dLFsn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHgucGF0dGVybk5hbWVdLFsn5ZWG5ZOB5YaZ',
  '55yfVVJM77yI5Lu75oSP77yJJywncGhvdG9VcmwnLHgucGhvdG9VcmxdLFsn5L+d566h5aC05omA77yI5Lu75oSP77yJJywnbG9jYXRpb24nLHgubG9jYXRp',
  'b25dXSl9CiAgPHAgaWQ9ImZsb3ctcHJldmlldyIgY2xhc3M9InN1YnRsZSI+PC9wPgogIDxsYWJlbD7nmbrpgIHjg6Hjg6LvvIjku7vmhI/vvIk8dGV4dGFy',
  'ZWEgbmFtZT0iaW5zdHJ1Y3Rpb25zIiBtYXhsZW5ndGg9IjEwMDAiIHJvd3M9IjIiPiR7ZXNjKHguaW5zdHJ1Y3Rpb25zKX08L3RleHRhcmVhPjwvbGFiZWw+',
  'CiAgPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgY29uc3QgcGxhY2U9ZGlh',
  'bG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPXN0b3JlXScpOwogIGNvbnN0IG1ldGhvZD1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9bWV0aG9kXScpOwog',
  'IGNvbnN0IHNlbGVjdGVkRmxvdz0oKT0+aXRlbSYmcGxhY2UudmFsdWU9PT1pdGVtLnN0b3JlJiZtZXRob2QudmFsdWU9PT1pdGVtLm1ldGhvZD9pdGVtLmZs',
  'b3c6cHJlZmVyZW5jZXMucm91dGVzLmZpbmQocj0+ci5zdG9yZT09PXBsYWNlLnZhbHVlJiZyLm1ldGhvZD09PW1ldGhvZC52YWx1ZSk7CiAgY29uc3Qgc2hv',
  'd0Zsb3c9KCk9Pntjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZmxvdy1wcmV2aWV3JykudGV4dENvbnRlbnQ9Zmxv',
  'dz8nUVLvvJonK3FyUm9sZXNbZmxvdy5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChmbG93KTonJzt9OwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAg',
  'IGNvbnN0IGNob2ljZXM9Y29uZmlndXJlZE1ldGhvZHMocGxhY2UudmFsdWUpOwogICAgaWYoZHJhZnQmJmNob2ljZXMubGVuZ3RoIT09MSljaG9pY2VzLnVu',
  'c2hpZnQoJycpOwogICAgaWYoaXRlbSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVlKWNob2ljZXMucHVzaChpdGVtLm1ldGhvZCk7CiAgICBjb25zdCBzZWxl',
  'Y3RlZD1pdGVtPy5zdG9yZT09PXBsYWNlLnZhbHVlP2l0ZW0ubWV0aG9kOnN1Z2dlc3RlZD09PXBsYWNlLnZhbHVlP3N1Z2dlc3Rpb24/Lm1ldGhvZDp1bmRl',
  'ZmluZWQ7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoWy4uLm5ldyBTZXQoY2hvaWNlcyldLm1hcCh2PT5bdix2XSksc2VsZWN0ZWQpOwogICAgc2hv',
  'd0Zsb3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIo',
  'J2NoYW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3BsYWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQog',
  'IHVwZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBG',
  'b3JtRGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJpbSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVl',
  'cy5tZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFsdWVzLm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0',
  'aHJvdyBFcnJvcign5ZWG5ZOBSUTjg7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5XjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0',
  'IGZsb3c9c2VsZWN0ZWRGbG93KCk7CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O8',
  '44Or44KS6Kit5a6a44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMuZmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAg',
  'aWYodmFsdWVzLnBob3RvVXJsJiYhc2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRocm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8g',
  'aHR0cHM6Ly8g44Gn5aeL44KB44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMu',
  'c3RvcmV8fGl0ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBuZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJv',
  'dXRlP251bGw6aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFs',
  'dWVzLGlkOmNyeXB0by5yYW5kb21VVUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAg',
  'ICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+e2NvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9y',
  'ZGVySWQsbmV4dCk7CiAgICAgICAgYWNjZXB0SXRlbShyZXN1bHQuaXRlbSxyZXN1bHQuZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOC',
  'kuihqOekuuOBl+OBvuOBl+OBnyc6J+alveWZqOeuoeeQhuOBrueZuumAgeS+nemgvOOCkueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAg',
  'cGVuZGluZ0ltcG9ydD1udWxsOwogICAgICBnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGlmKGl0ZW0pYXdh',
  'aXQgc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpOwogICAgZWxzZSBhd2FpdCBwdXQobmV4dCwn55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRp',
  'dCcpOwogICAgaWYoIWl0ZW0pe2ZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rp',
  'b24gaGFuZGxlRm9ybShoYW5kbGVyKXsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVy',
  'KCdzdWJtaXQnLGFzeW5jIGV2ZW50PT57CiAgICBldmVudC5wcmV2ZW50RGVmYXVsdCgpOwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1p',
  'dD1mb3JtLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvblt0eXBlPXN1Ym1pdF0nKTsKICAgIHN1Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2Vs',
  'ZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PScnOwogICAgdHJ5e2F3YWl0IGhhbmRsZXIoZm9ybSk7fWNhdGNoKGVycm9yKXsKICAgICAgY29uc3QgbWVz',
  'c2FnZT1lcnJvci5tZXNzYWdlfHwn5pON5L2c44Gr5aSx5pWX44GX44G+44GX44Gf44CCJzsKICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLnF1ZXJ5U2Vs',
  'ZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PW1lc3NhZ2U7CiAgICAgIGVsc2UgZmxhc2gobWVzc2FnZSk7CiAgICB9CiAgICBmaW5hbGx5e3N1Ym1pdC5k',
  'aXNhYmxlZD1mYWxzZTt9CiAgfSk7Cn0KZnVuY3Rpb24gY2FsbChtZXRob2QsLi4uYXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVj',
  'dCk9PnsKICAgIGdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNzSGFuZGxlcihyZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChF',
  'cnJvcihlcnJvci5tZXNzYWdlfHwn6YCa5L+h44Gr5aSx5pWX44GX44G+44GX44Gf44CCJykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5j',
  'dGlvbiBkaWRTYXZlKHRleHQpewogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpOwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1',
  'bmN0aW9uIHVwZGF0aW5nKHRhc2spewogIHNhdmluZz10cnVlO3dyaXRlU2VxdWVuY2UrKzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1m',
  'YWxzZTt9Cn0KY29uc3QgZmllbGRMYWJlbHM9e2NvZGU6J+WVhuWTgUlEJyxuYW1lOifllYblk4HlkI0nLHBsYXRmb3JtOifosqnlo7LlhYgnLHN0b3JlOifn',
  'mbrpgIHloLTmiYAnLG1ldGhvZDon55m66YCB5pa55rOVJywKICBwYXR0ZXJuTmFtZTon6YCB5paZ44OR44K/44O844OzJyxsb2NhdGlvbjon5L+d566h5aC0',
  '5omAJyxpbnN0cnVjdGlvbnM6J+eZuumAgeODoeODoicscGhvdG9Vcmw6J+WVhuWTgeWGmeecn1VSTCcscm91dGU6J+eZuumAgeODq+ODvOODq+ODu+OCueOD',
  'huODvOOCv+OCueODu1FS55S75YOPJywKICBwbGFjZXM6J+eZuumAgeWgtOaJgOS4gOimpycsbWV0aG9kczon55m66YCB5pa55rOV5LiA6KanJyxyb3V0ZXM6',
  'J+eZuumAgeODq+ODvOODq+S4gOimpycscXI6J1FS55S75YOPJ307CmZ1bmN0aW9uIGNvbmZsaWN0Q2hvaWNlcyhmaWVsZHMsbGF0ZXN0LG1pbmUpewogIGNv',
  'bnN0IHNlY3Rpb249ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnc2VjdGlvbicpOwogIGNvbnN0IGRlc2NyaWJlPXZhbHVlPT52YWx1ZT09bnVsbHx8dmFsdWU9',
  'PT0nJz8n77yI56m65qyE77yJJzpBcnJheS5pc0FycmF5KHZhbHVlKQogICAgP3ZhbHVlLm1hcChyb3c9PnR5cGVvZiByb3c9PT0nb2JqZWN0Jz9yb3cuc3Rv',
  'cmUrJyAvICcrcm93Lm1ldGhvZCsnIC8gJytxclJvbGVzW3Jvdy5xckJ5XSsnIC8gJytmbG93TGFiZWwocm93KTpyb3cpLmpvaW4oJ+OAgScpCiAgICA6U3Ry',
  'aW5nKHZhbHVlKTsKICBzZWN0aW9uLmlubmVySFRNTD0nPGgzPuWIpeOBruerr+acq+OBp+abtOaWsOOBleOCjOOBvuOBl+OBnzwvaDM+PHA+6aCF55uu44GU',
  '44Go44Gr5q6L44GZ5YaF5a6544KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPicKICAgICtmaWVsZHMubWFwKGZpZWxkPT4nPGxhYmVsPicrZmllbGRM',
  'YWJlbHNbZmllbGRdCiAgICAgICsnPHNlbGVjdD48b3B0aW9uIHZhbHVlPSJsYXRlc3QiPuacgOaWsOOCkuaui+OBmTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9',
  'Im1pbmUiPuiHquWIhuOBruWkieabtOOCkumBqeeUqDwvb3B0aW9uPjwvc2VsZWN0PjwvbGFiZWw+JwogICAgICArKGZpZWxkPT09J3JvdXRlJz8nPHAgY2xh',
  'c3M9InN1YnRsZSI+6Ieq5YiG44Gu55m66YCB44Or44O844Or44KS6YGp55So44GZ44KL44Go5qKx5YyF5b6F44Gh44Gr5oi744KK44CB55m76Yyy5riI44G/',
  'UVLjga/op6PpmaTjgZXjgozjgb7jgZnjgII8L3A+JwogICAgICAgIDpmaWVsZD09PSdxcic/JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsOOBrlFS55S75YOP',
  '44Go44CB5LuK5Zue6YG444KT44Gg55S75YOP44Gu44Gp44Gh44KJ44KS5q6L44GZ44GL6YG45oqe44GX44G+44GZ44CCPC9wPicKICAgICAgICA6JzxwIGNs',
  'YXNzPSJzdWJ0bGUiPuacgOaWsO+8micrZXNjKGRlc2NyaWJlKGxhdGVzdFtmaWVsZF0pKSsnPGJyPuiHquWIhu+8micrZXNjKGRlc2NyaWJlKG1pbmVbZmll',
  'bGRdKSkrJzwvcD4nKSkuam9pbignJykKICAgICsnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0iYnV0dG9uIj7pgbjmip7jgpLpgannlKg8L2J1dHRv',
  'bj4nOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS5iZWZvcmUoc2VjdGlvbik7CiAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdzZWxlY3QnKS5m',
  'b2N1cygpOwogIHJldHVybiBuZXcgUHJvbWlzZShyZXNvbHZlPT57CiAgICBjb25zdCBkaXNtaXNzZWQ9KCk9PntzZWN0aW9uLnJlbW92ZSgpO3Jlc29sdmUo',
  'bnVsbCk7fTsKICAgIGRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkLHtvbmNlOnRydWV9KTsKICAgIHNlY3Rpb24ucXVlcnlTZWxl',
  'Y3RvcignYnV0dG9uJykub25jbGljaz0oKT0+ewogICAgICBjb25zdCBjaG9pY2VzPU9iamVjdC5mcm9tRW50cmllcyhbLi4uc2VjdGlvbi5xdWVyeVNlbGVj',
  'dG9yQWxsKCdzZWxlY3QnKV0ubWFwKChzZWxlY3QsaW5kZXgpPT5bZmllbGRzW2luZGV4XSxzZWxlY3QudmFsdWVdKSk7CiAgICAgIGRpYWxvZy5yZW1vdmVF',
  'dmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkKTsKICAgICAgc2VjdGlvbi5yZW1vdmUoKTsKICAgICAgcmVzb2x2ZShjaG9pY2VzKTsKICAgIH07CiAg',
  'fSk7Cn0KY29uc3QgY2hhbmdlZEZpZWxkcz0oYmFzZSx2YWx1ZXMpPT5PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmVudHJpZXModmFsdWVzKS5maWx0ZXIo',
  'KFtmaWVsZCx2YWx1ZV0pPT5KU09OLnN0cmluZ2lmeShiYXNlW2ZpZWxkXT8/JycpIT09SlNPTi5zdHJpbmdpZnkodmFsdWU/PycnKSkpOwphc3luYyBmdW5j',
  'dGlvbiBjb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpewogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoYmFzZSxjaGFuZ2VzKTsKICBhd2FpdCB1cGRhdGlu',
  'Zyhhc3luYygpPT57CiAgICBsZXQgYmVmb3JlPU9iamVjdC5mcm9tRW50cmllcyhPYmplY3Qua2V5cyhwYXRjaCkubWFwKGZpZWxkPT5bZmllbGQsYmFzZVtm',
  'aWVsZF1dKSk7CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnc2V0dGluZ3NVcGRhdGUnLHNldHRpbmdzVmVyc2lv',
  'bixwYXRjaCxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBzZXR0aW5nc1ZlcnNpb249cmVzcG9uc2UudmVyc2lvbjsK',
  'ICAgICAgICBwcmVmZXJlbmNlcz17Li4ucHJlZmVyZW5jZXMsLi4ucmVzcG9uc2Uuc2V0dGluZ3MsbG9nOlt7YXQ6RGF0ZS5ub3coKSx0ZXh0fSwuLi5wcmVm',
  'ZXJlbmNlcy5sb2ddfTsKICAgICAgICBkaWRTYXZlKE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/dGV4dDon5pyA5paw44Gu6Kit5a6a44KS5L+d5oyB44GX',
  '44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGlmKCFkaWFsb2cub3BlbilzaG93KCfoqK3lrprjga7nq7blkIjjgpLop6Pmsbon',
  'LCcnKTsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMocmVzcG9uc2UuY29uZmxpY3RzLHJlc3BvbnNlLnNldHRpbmdzLHBhdGNo',
  'KTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBpZihjaG9p',
  'Y2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5zZXR0aW5nc1tmaWVsZF07',
  'CiAgICAgIH0KICAgIH0KICB9KTsKfQphc3luYyBmdW5jdGlvbiBzYXZlRWRpdChpdGVtLHZhbHVlcyl7CiAgY29uc3Qge2Zsb3csLi4uZWRpdGFibGV9PXZh',
  'bHVlczsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGl0ZW0sZWRpdGFibGUpOwogIGxldCBiZWZvcmU9ey4uLml0ZW19OwogIGF3YWl0IHVwZGF0aW5n',
  'KGFzeW5jKCk9PnsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtp',
  'ZDppdGVtLmlkLHBhdGNofSwnZWRpdCcsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgYWNjZXB0SXRlbShyZXNwb25z',
  'ZSxPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoPyfnmbrpgIHkvp3poLzjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nOifmnIDmlrDjga7lhoXlrrnjgpLkv53mjIHj',
  'gZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgY29uc3QgZmllbGRzPXJlc3BvbnNlLmNvbmZsaWN0cy5pbmNsdWRlcygncm91',
  'dGUnKT9yZXNwb25zZS5jb25mbGljdHMuZmlsdGVyKGZpZWxkPT5maWVsZCE9PSdzdG9yZScmJmZpZWxkIT09J21ldGhvZCcpOnJlc3BvbnNlLmNvbmZsaWN0',
  'czsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoZmllbGRzLHJlc3BvbnNlLml0ZW0scGF0Y2gpOwogICAgICBpZighY2hvaWNl',
  'cylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiBmaWVsZHMpewogICAgICAgIGlmKGZpZWxkPT09J3JvdXRlJyl7CiAgICAgICAgICBpZihjaG9p',
  'Y2VzLnJvdXRlPT09J2xhdGVzdCcpe2RlbGV0ZSBwYXRjaC5zdG9yZTtkZWxldGUgcGF0Y2gubWV0aG9kO30KICAgICAgICAgIGVsc2Uge3BhdGNoLnN0b3Jl',
  'PWVkaXRhYmxlLnN0b3JlO3BhdGNoLm1ldGhvZD1lZGl0YWJsZS5tZXRob2Q7fQogICAgICAgICAgZm9yKGNvbnN0IG5hbWUgb2YgWydzdG9yZScsJ21ldGhv',
  'ZCcsJ3N0YXRlJywnc3RhdGVSZXZpc2lvbicsJ3FyUmV2aXNpb24nXSliZWZvcmVbbmFtZV09cmVzcG9uc2UuaXRlbVtuYW1lXTsKICAgICAgICB9ZWxzZXsK',
  'ICAgICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9u',
  'c2UuaXRlbVtmaWVsZF07CiAgICAgICAgfQogICAgICB9CiAgICB9CiAgfSk7Cn0KZnVuY3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewogIGl0ZW1zPVtp',
  'dGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRlbS5pZCldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNhdmUodGV4dCk7',
  'Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxvcGVyYXRpb249J3RyYW5zaXRpb24nLGJlZm9yZSl7CiAgaWYob3BlcmF0aW9uPT09J3RyYW5zaXRp',
  'b24nfHxvcGVyYXRpb249PT0ndW5kbycpewogICAgdHJ5ewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgICAgY29uc3Qgc2F2ZWQ9YXdh',
  'aXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxzdGF0ZTppdGVtLnN0YXRlfSxvcGVyYXRpb24sYmVmb3JlKTsKICAgICAg',
  'ICBpZighZmlsdGVyc1tmaWx0ZXJdWzFdKHNhdmVkKSlmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6c2F2ZWQuc3RhdGU9PT0nd2FpdGluZyc/J29wZW4n',
  'OnNhdmVkLnN0YXRlOwogICAgICAgIGFjY2VwdEl0ZW0oc2F2ZWQsdGV4dCk7CiAgICAgIH0pOwogICAgfWNhdGNoKGVycm9yKXsKICAgICAgaWYoZXJyb3Iu',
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
  'IGNvbnN0IHByZXZpb3VzPXVuZG9UYXJnZXQoaXRlbSk7CiAgICBpZihwcmV2aW91cyljb25maXJtQWN0aW9uKCfnirbmhYvjgpLmiLvjgZknLGAke2l0ZW1J',
  'bmZvKGl0ZW0pfTxwPuOAjCR7c3RhdGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn54q25oWL44KS5oi744GZJywoKT0+cHV0KHsu',
  'Li5pdGVtLHN0YXRlOnByZXZpb3VzfSwn54q25oWL44KS5oi744GX44G+44GX44GfJywndW5kbycsaXRlbSkpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1l',
  'PT09J3NoaXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfj',
  'gabjgY/jgaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09J3BhY2sn',
  'KXthd2FpdCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sJ+aiseWMhea4iOOBv+OBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0ZW0pO3JldHVybjt9',
  'CiAgY29uc3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL77yf',
  'JzpuYW1lPT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7l',
  'lYblk4Hjga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+44GZ',
  '44GL77yfJzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0ZW0s',
  'c3RhdGU6bmV4dH0sYCR7c3RhdGVzW25leHRdfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBzaGVsbD1kb2N1bWVudC5x',
  'dWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rpb24g',
  'dXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgaWYocmVzdWx0LnJv',
  'bGU9PT0nYWRtaW4nKXsKICAgIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICAgIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpk',
  'ZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nfTsKICB9Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2Up',
  'ewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1',
  'ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hv',
  'dCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAg',
  'ICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0o',
  'cmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQu',
  'bG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/',
  'LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5j',
  'U3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3lu',
  'Y1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAg',
  'ZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNp',
  'Z25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdOwogIHNlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgdHJ5',
  'e2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fQogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2Fw',
  'cC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKfQphc3lu',
  'YyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAg',
  'IGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50O2ZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzonb3Blbic7CiAgICBxdWVyeT0nJztzdG9yZUZp',
  'bHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTsK',
  'ICAgIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7fWNhdGNoKGVycm9yKXt9CiAgICBzaGVsbC5oaWRkZW49ZmFsc2U7ZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPWZhbHNlOwogICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQo',
  'RGF0ZS5ub3coKSk7CiAgICByZW5kZXIoKTsKICAgIG9wZW5JbXBvcnQoKTsKICAgIHJldHVybiB0cnVlOwogIH1jYXRjaChlcnJvcil7CiAgICBzaWduT3V0',
  'KCk7CiAgICByZXR1cm4gZmFsc2U7CiAgfQp9CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9',
  'PntpZighc2F2aW5nKXNpZ25PdXQoKTt9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5',
  'bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywo',
  'KT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFtZXx8c2F2aW5nKXJldHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPXJvbGU9PT0nYWRtaW4n',
  'PydhbGwnOidvcGVuJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0p',
  'KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsK',
  'YXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFs',
  'dWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0Lmlk',
  'PT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5',
  'bmMgZnVuY3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwog',
  'IGNvbnN0IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZl',
  'PT09a2V5JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7',
  'CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJB',
  'cnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3BheWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7',
  'CiAgY29uc3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51bGw7CiAgY29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51',
  'bWJlcixwYXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Y29uZmlndXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumA',
  'geWgtOaJgOOCkumBuOaKniddLC4uLnJvdXRlU3RvcmVzLm1hcCh2PT5bdix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVs',
  'dD0obnVtYmVyLGluZGV4KT0+YXNzaWdubWVudD8uW251bWJlci0xXT8uW2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVu',
  'Z3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLGluZGV4KT0+ewogICAgY29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsK',
  'ICAgIGNvbnN0IHF1YW50aXRpZXM9cGF5bG9hZC5pdGVtcy5tYXAoKGl0ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSks',
  'IGxhYmVsPWVzYyhpdGVtLmxhYmVsKyfvvIjlhagnK2l0ZW0ucXVhbnRpdHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7',
  'CiAgICAgIHJldHVybiBpc01hbnVhbD8nPGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWlu',
  'PSIwIiBtYXg9IicraXRlbS5xdWFudGl0eSsnIiBzdGVwPSIxIiB2YWx1ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4n',
  'K2xhYmVsKycgw5cgJyt2YWx1ZSsnPC9saT4nOwogICAgfSkuam9pbignJyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcg',
  'Jytlc2Moc3RhdGVzW3JlY29yZC5zdGF0ZV0/P3JlY29yZC5zdGF0ZSkrJzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2ti',
  'b3giIG5hbWU9InBhcmNlbCIgdmFsdWU9IicrbnVtYmVyKyciIGNoZWNrZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8',
  'ZmllbGRzZXQ+PGxlZ2VuZD7ojbfniakgJytudW1iZXIrJyDCtyAnK2VzYyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicr',
  'c3RhdHVzKwogICAgICAoY2hhbmdlZD8nJzppc01hbnVhbD9xdWFudGl0aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQm',
  'JiFyZWNvcmQ/JzxsYWJlbD7ku6PooajlhpnnnJ88c2VsZWN0IG5hbWU9InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmll',
  'bGRzZXQ+JzsKICB9KS5qb2luKCcnKTsKICBjb25zdCByb3V0ZUZpZWxkcz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUi',
  'IHJlcXVpcmVkPicrcm91dGVzKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWly',
  'ZWQ+PC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoW1sn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQu',
  'cGF0dGVybk5hbWVdXSk7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVs',
  'ZHMrJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25z',
  'dCB3YXJuaW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX',
  '44Gf44CC5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7',
  'CiAgY29uc3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G5',
  '44Gm44Gu6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywn',
  'PHA+5Ye66I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJz',
  'dWJ0bGUiPkFydGVyeeOBrueZuumAgeaDheWgse+8micrZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbiku',
  'am9pbignIMK3ICcpKSsnPC9wPicrd2FybmluZythbGxTYXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1p',
  'dClyZXR1cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBt',
  'ZXRob2Q9Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3Ro',
  'OnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScr',
  'aV0udmFsdWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSku',
  'bWFwKHZhbHVlPT5bdmFsdWUsdmFsdWVdKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5j',
  'aG9pY2VzXSxwbGFjZS52YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEp',
  'bWV0aG9kLnZhbHVlPWNob2ljZXNbMF1bMF07CiAgfTsKICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwog',
  'ICAgZ3JpZC5mb3JFYWNoKChyb3csaW5kZXgpPT57CiAgICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAg',
  'IGlmKCFzZWxlY3QpcmV0dXJuOwogICAgICBjb25zdCBwaG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+',
  'MCYmaXRlbS5waG90b1VybD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxd',
  'KT0+dXJsPT09c2VsZWN0LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1sn',
  'Jywn5YaZ55yf44Gq44GXJ10sLi4ucGhvdG9zXSxjaG9zZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0',
  'ZU1ldGhvZHMpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykp',
  'dXBkYXRlUGhvdG9zKCk7fSk7CiAgdXBkYXRlTWV0aG9kcygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29u',
  'c3QgbnVtYmVycz1bLi4ubmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5',
  'LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBh',
  'd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3Np',
  'Z25tZW50OnF1YW50aXRpZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0',
  'dGVybk5hbWUudmFsdWUudHJpbSgpLHBob3Rvc30pOwogICAgICBjb25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0',
  'ZW0uaWQpKTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVkLC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5z',
  'b3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAg',
  'ICBkaWRTYXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ544Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mM',
  'suOBl+OBvuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRl',
  'cnlEcmFmdCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRlci5leGlzdGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1w',
  'b3J0PW51bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0',
  'ZXIpOwogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8',
  'IXBlbmRpbmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0',
  'KHBlbmRpbmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9CiAgY29uc3QgZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsK',
  'ICBkcmFmdC5sb2FkaW5nPXRydWU7CiAgdHJ5ewogICAgY29uc3Qgc3VnZ2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFm',
  'dC5zdG9yZSxtZXRob2Q6ZHJhZnQubWV0aG9kLHBhdHRlcm5OYW1lOmRyYWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQm',
  'JmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJy',
  'b3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2RyYWZ0LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewog',
  'IGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBp',
  'ZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewog',
  'ICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdh',
  'cnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5n',
  'SW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPm',
  'kLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5z',
  'dHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQo',
  'dmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0',
  'eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP',
  '44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZhbHVlPT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwx',
  'MDApOicnOwogICAgcGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJZDpkYXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUs',
  'cGxhdGZvcm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGludChkYXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6',
  'aGludChkYXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ip',
  'e2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xl',
  'LnNjcmlwdC51cmwuZ2V0TG9jYXRpb24oYXN5bmMgKHtoYXNofSk9PnsKICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9r',
  'ZW49aGFzaC5zbGljZSgnYWNjZXNzPScubGVuZ3RoKTsKICAgIGlmKC9eW2EtejAtOV17NDB9JC8udGVzdCh0b2tlbikmJmF3YWl0IHNpZ25Jbih0b2tlbikp',
  'Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICBlbHNlIGZsYXNoKCfjgqLjgq/jgrvjgrlVUkzjgYznhKHlirnjgafjgZnj',
  'gIInKTsKICAgIHJldHVybjsKICB9CiAgcmVhZEltcG9ydChoYXNoKTsKICBsZXQgc2F2ZWRLZXk9c2Vzc2lvblN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9S',
  'QUdFKTsKICBpZighc2F2ZWRLZXkpe3RyeXtzYXZlZEtleT1sb2NhbFN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe319CiAg',
  'aWYoc2F2ZWRLZXkpYXdhaXQgc2lnbkluKHNhdmVkS2V5KTsKfSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAw',
  'MCk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2Ny',
  'aXB0PjwvYm9keT48L2h0bWw+Cg=='
].join('');
