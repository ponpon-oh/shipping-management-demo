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
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('合言葉が正しくありません。');
  const role = key === props.getProperty('ADMIN_KEY') ? 'admin' : key === props.getProperty('WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('合言葉が正しくありません。');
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
  'g4g8L2J1dHRvbj48c3BhbiBpZD0ic3luYy1zdGF0dXMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3NwYW4+PC9kaXY+PGRpdiBpZD0i',
  'YXBwIj48L2Rpdj48L3NlY3Rpb24+PC9tYWluPgo8ZGl2IGlkPSJzdGF0dXMiIHJvbGU9InN0YXR1cyI+PC9kaXY+PGRpYWxvZyBpZD0iZGlhbG9nIiBhcmlh',
  'LWxhYmVsbGVkYnk9ImRpYWxvZy10aXRsZSI+PC9kaWFsb2c+CjxzY3JpcHQgdHlwZT0ibW9kdWxlIj5jb25zdCBzdG9yZXMgPSBbJ+OCu+ODluODs+OCpOOD',
  'rOODluODsycsJ+ODleOCoeODn+ODquODvOODnuODvOODiCcsJ+ODreODvOOCveODsycsJ+ODneOCueODiOaKleWHvSddOwpjb25zdCBwbGF0Zm9ybXMgPSBb',
  'J+ODoeODq+OCq+ODqicsJ+ODoeODq+OCq+ODqlNob3BzJywn44Ok44OV44Kq44KvJywn44Gd44Gu5LuWJ107CmNvbnN0IHN0YXRlcyA9IHt3YWl0aW5nOifm',
  'orHljIXlvoXjgaEnLHBhY2tlZDon5qKx5YyF5riI44G/Jyxkb25lOifnmbrpgIHmuIjjgb8nLG5vdGlmaWVkOifjg5Xjg6rjg57jgrXjgqTjg4jnmbrpgIHp',
  'gJrnn6XmuIjjgb8nLGNhbmNlbGxlZDon44Kt44Oj44Oz44K744OrJ307CmNvbnN0IGlzU2hpcHBlZCA9IGl0ZW0gPT4gWydkb25lJywnbm90aWZpZWQnXS5p',
  'bmNsdWRlcyhpdGVtLnN0YXRlKTsKY29uc3QgaXNPcGVuID0gaXRlbSA9PiBbJ3dhaXRpbmcnLCdwYWNrZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKCgpj',
  'b25zdCBhcHAgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYXBwJyk7CmNvbnN0IGRpYWxvZyA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2cn',
  'KTsKY29uc3Qgbm90aWNlID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N0YXR1cycpOwpjb25zdCByb2xlcyA9IFsnYWRtaW4nLCd3b3JrZXInLCdzZXR0',
  'aW5ncyddOwpjb25zdCBMT0dJTl9TVE9SQUdFPSdzaGlwcGluZy1wcm9kdWN0aW9uLWtleSc7CmNvbnN0IExPR0lOX1VSTD0naHR0cHM6Ly9zY3JpcHQuZ29v',
  'Z2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNy',
  'US9leGVjJzsKY29uc3Qgd29ya2VyUHJldmlldz0oKT0+YWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nd29ya2VyJzsKY29uc3QgZGF0ZSA9IG5ldyBJbnRs',
  'LkRhdGVUaW1lRm9ybWF0KCdqYS1KUCcse2RhdGVTdHlsZTonc2hvcnQnLHRpbWVTdHlsZTonc2hvcnQnfSk7CmxldCBwZW5kaW5nSW1wb3J0PW51bGw7Cmxl',
  'dCBpdGVtcz1bXSwgcm9sZT0nd29ya2VyJywgYWNjb3VudD1udWxsLCBrZXk9JycsIHNldHRpbmdzVmVyc2lvbj0wLCByZWZyZXNoSW5Qcm9ncmVzcz1mYWxz',
  'ZSwgd3JpdGVTZXF1ZW5jZT0wOwpsZXQgZmlsdGVyID0gcm9sZSA9PT0gJ2FkbWluJyA/ICdhbGwnIDogJ29wZW4nLCBzdG9yZUZpbHRlciA9ICcnLCBxdWVy',
  'eSA9ICcnLCBsaW1pdCA9IDI0OwpsZXQgc2F2aW5nID0gZmFsc2UsIG5vdGljZVRpbWVyOwpjb25zdCBlc2MgPSB2YWx1ZSA9PiBTdHJpbmcodmFsdWUgPz8g',
  'JycpLnJlcGxhY2UoL1smPD4iJ10vZywgYyA9PiAoeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9',
  'W2NdKSk7CmNvbnN0IGJ0biA9IChhY3Rpb24sbGFiZWwsc3R5bGU9JycpID0+IGA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249IiR7YWN0aW9u',
  'fSIgY2xhc3M9IiR7c3R5bGV9Ij4ke2xhYmVsfTwvYnV0dG9uPmA7CmNvbnN0IG9wdGlvbnMgPSAodmFsdWVzLGN1cnJlbnQpID0+IHZhbHVlcy5tYXAoKFt2',
  'YWx1ZSxsYWJlbF0pID0+IGA8b3B0aW9uIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiAke3ZhbHVlPT09Y3VycmVudD8nc2VsZWN0ZWQnOicnfT4ke2VzYyhsYWJl',
  'bCl9PC9vcHRpb24+YCkuam9pbignJyk7CmNvbnN0IG5vcm1hbGl6ZSA9IHZhbHVlID0+IHZhbHVlLm5vcm1hbGl6ZSgnTkZLQycpLnRvTG93ZXJDYXNlKCk7',
  'CmNvbnN0IG5lZWRzUXIgPSBpdGVtID0+IGlzT3BlbihpdGVtKSAmJiBpdGVtLmZsb3cucXJCeSAhPT0gJ25vbmUnICYmICFpdGVtLnFyOwpjb25zdCBmaWx0',
  'ZXJzID0gewogIGFsbDpbJ+OBmeOBueOBpicsICgpID0+IHRydWVdLG9wZW46WyfmnKrnmbrpgIHjgZnjgbnjgaYnLGlzT3Blbl0sCiAgd2FpdGluZzpbc3Rh',
  'dGVzLndhaXRpbmcsaT0+aS5zdGF0ZT09PSd3YWl0aW5nJ10scGFja2VkOltzdGF0ZXMucGFja2VkLGk9Pmkuc3RhdGU9PT0ncGFja2VkJ10sCiAgZG9uZTpb',
  'c3RhdGVzLmRvbmUsaT0+aS5zdGF0ZT09PSdkb25lJ10sbm90aWZpZWQ6W3N0YXRlcy5ub3RpZmllZCxpPT5pLnN0YXRlPT09J25vdGlmaWVkJ10sCiAgcXI6',
  'WydRUuOCs+ODvOODieacqueZu+mMsicsbmVlZHNRcl0sCiAgbm90aWZpY2F0aW9uOlsn55m66YCB6YCa55+l5pyq5Yem55CGJyxpPT5pLnN0YXRlPT09J2Rv',
  'bmUnJiYhaS5mbG93LnNraXBOb3RpZmljYXRpb25dLGNhbmNlbGxlZDpbc3RhdGVzLmNhbmNlbGxlZCxpPT5pLnN0YXRlPT09J2NhbmNlbGxlZCddCn07CmNv',
  'bnN0IHBvc3QgPSBpdGVtID0+IGl0ZW0uc3RvcmUgPT09ICfjg53jgrnjg4jmipXlh70nOwpjb25zdCBzYWZlVXJsID0gdmFsdWUgPT4gewogIHRyeSB7Y29u',
  'c3QgdXJsPW5ldyBVUkwodmFsdWUpO3JldHVybiBbJ2h0dHA6JywnaHR0cHM6J10uaW5jbHVkZXModXJsLnByb3RvY29sKT91cmwuaHJlZjonJzt9CiAgY2F0',
  'Y2h7cmV0dXJuICcnO30KfTsKY29uc3QgYmFkZ2VzID0gaXRlbSA9PiAnPHNwYW4gY2xhc3M9ImJhZGdlIj4nKyhpdGVtLnFyPydRUueZu+mMsua4iOOBvyc6',
  'aXRlbS5mbG93LnFyQnk9PT0nbm9uZSc/J1FS5LiN6KaBJzonUVLmnKrnmbvpjLIgwrcgJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSkrJzwvc3Bhbj4nOwpj',
  'b25zdCBkZWZhdWx0cyA9ICgpID0+ICh7cGxhY2VzOlsuLi5zdG9yZXNdLG1ldGhvZHM6WyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gn',
  'LCfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jj',
  'g53jgrnjg4htaW5pJ10sbG9nOltdfSk7CmNvbnN0IHFyUm9sZXM9e2FkbWluOifnrqHnkIbogIUnLHdvcmtlcjon55m66YCB5ouF5b2T6ICFJyxub25lOifn',
  'mbvpjLLkuI3opoEnfTsKY29uc3QgZGVmYXVsdEZsb3c9c3RvcmU9PnN0b3JlPT09J+ODneOCueODiOaKleWHvSc/e3FyQnk6J3dvcmtlcicscGFjazpmYWxz',
  'ZX06e3FyQnk6J2FkbWluJyxwYWNrOnRydWV9Owpjb25zdCB3aXRoRmxvdz1pdGVtPT4oey4uLml0ZW0sZmxvdzppdGVtLmZsb3c/P3suLi5kZWZhdWx0Rmxv',
  'dyhpdGVtLnN0b3JlKSwuLi4oaXRlbS5xclJlcXVpcmVkPT09ZmFsc2UmJiFwb3N0KGl0ZW0pP3txckJ5Oidub25lJ306e30pfX0pOwpjb25zdCBmbG93TGFi',
  'ZWw9Zmxvdz0+Zmxvdy5za2lwTm90aWZpY2F0aW9uPyfnm7TmjqXnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrnn6XkuI3opoHvvIknOmZsb3cucGFjaz8n5qKx',
  '5YyF5riI44G/44KS57WM55SxJzon55u05o6l55m66YCB5riI44G/JzsKZnVuY3Rpb24gdW5kb1RhcmdldChpdGVtKXsKICBjb25zdCBsYXN0PWl0ZW0uc3Rh',
  'dHVzSGlzdG9yeT8uWzBdOwogIGlmKGxhc3QpcmV0dXJuIGxhc3Qua2luZD09PSdtb3ZlJyYmbGFzdC50bz09PWl0ZW0uc3RhdGUmJihyb2xlPT09J2FkbWlu',
  'J3x8bGFzdC5ieT09PSd3b3JrZXInKT9sYXN0LmZyb206bnVsbDsKICByZXR1cm4gcm9sZT09PSdhZG1pbic/KHtwYWNrZWQ6J3dhaXRpbmcnLGRvbmU6aXRl',
  'bS5mbG93LnBhY2s/J3BhY2tlZCc6J3dhaXRpbmcnLG5vdGlmaWVkOidkb25lJ31baXRlbS5zdGF0ZV0/P251bGwpOm51bGw7Cn0KZnVuY3Rpb24gc3RhdHVz',
  'TG9nKGl0ZW0pewogIGNvbnN0IGxvZ3M9aXRlbS5zdGF0dXNIaXN0b3J5Pz9bXTsKICBjb25zdCBmb3JtYXQ9ZW50cnk9PmRhdGUuZm9ybWF0KGVudHJ5LmF0',
  'KSsnIMK3ICcrKGVudHJ5LmJ5PT09J3dvcmtlcic/J+eZuumAgeaLheW9k+iAhSc6J+euoeeQhuiAhScpKycgwrcgJysKICAgIChlbnRyeS5raW5kPT09J2Ny',
  'ZWF0ZSc/J+S+nemgvOeZu+mMsic6ZW50cnkua2luZD09PSdyb3V0ZSc/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6ZW50cnkua2luZD09PSd1bmRvJz8n',
  '54q25oWL44KS5oi744GZJzon54q25oWL44KS5aSJ5pu0JykrCiAgICAnIMK3ICcrKGVudHJ5LmZyb20/c3RhdGVzW2VudHJ5LmZyb21dKycg4oaSICc6Jycp',
  'K3N0YXRlc1tlbnRyeS50b107CiAgY29uc3QgbG9nPWxvZ3MubGVuZ3RoPyc8ZGV0YWlscyBjbGFzcz0ic3VidGxlIj48c3VtbWFyeT7mk43kvZzjg63jgrAg',
  'Jytsb2dzLmxlbmd0aCsn5Lu2IMK3ICcrZXNjKGZvcm1hdChsb2dzWzBdKSkrJzwvc3VtbWFyeT48b2w+JysKICAgIGxvZ3MubWFwKGVudHJ5PT4nPGxpPicr',
  'ZXNjKGZvcm1hdChlbnRyeSkpKyc8L2xpPicpLmpvaW4oJycpKyc8L29sPjwvZGV0YWlscz4nOic8c3BhbiBjbGFzcz0ic3VidGxlIj7mk43kvZzjg63jgrDj',
  'ga/jgYLjgorjgb7jgZvjgpM8L3NwYW4+JzsKICBjb25zdCB1bmRvPXVuZG9UYXJnZXQoaXRlbSkmJiF3b3JrZXJQcmV2aWV3KCk/YnRuKCd1bmRvJywn55u0',
  '5YmN44Gu5pON5L2c44KS5oi744GZJyk6Jyc7CiAgcmV0dXJuICc8ZGl2IGNsYXNzPSJsaW5lIj4nK2xvZyt1bmRvKyc8L2Rpdj4nOwp9CmNvbnN0IGRlZmF1',
  'bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR',
  '44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+OD',
  'iOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRo',
  'b2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRl',
  'ZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxv',
  'dy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0',
  'ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7CiAgaWYoKHJvbGU9PT0nYWRtaW4nJiZpc09wZW4oaXRlbSkpfHwocm9sZT09PSd3',
  'b3JrZXInJiZpdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pKSBhY3Rpb25zLnB1c2goYnRuKCdsaW5lJywnTElOReOB',
  'p+WFseaciScpKTsKICBpZihpdGVtLnFyKSBhY3Rpb25zLnB1c2goYnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xlPT09J3dvcmtlcicmJml0ZW0u',
  'c3RhdGU9PT0ncGFja2VkJz8ncHJpbWFyeSc6JycpKTsKICBpZihyb2xlPT09J3dvcmtlcicpewogICAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRl',
  'bS5mbG93LnBhY2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdwYWNr',
  'ZWQnfHwoIWl0ZW0uZmxvdy5wYWNrJiZpc09wZW4oaXRlbSkpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumA',
  'geWujOS6hu+8iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICB9',
  'ZWxzZSBpZihpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3Rh',
  'dGU9PT0nZG9uZScmJiFpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB6YCa55+l5riI44G/44Gr',
  '44GZ44KLJywncHJpbWFyeScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt44Oj44Oz44K744OrJywnZGFu',
  'Z2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz13b3JrZXJQcmV2aWV3KCk/YWN0aW9ucy5tYXAoaHRtbD0+aHRtbC5pbmNsdWRlcygnZGF0YS1hY3Rpb249',
  'InFyIicpP2h0bWw6aHRtbC5yZXBsYWNlKCc8YnV0dG9uJywnPGJ1dHRvbiBkaXNhYmxlZCcpKTphY3Rpb25zOwogIHJldHVybiBgPGFydGljbGUgY2xhc3M9',
  'ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0uc3RhdGV9Ij4ke3N0YXRlc1tp',
  'dGVtLnN0YXRlXX08L3NwYW4+PHNwYW4gY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAgJHtpdGVtLnN0YXRlPT09J2Rv',
  'bmUnJiZpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbj8nPHAgY2xhc3M9InN1YnRsZSI+55m66YCB6YCa55+l5LiN6KaBPC9wPic6Jyd9JHtzdGF0dXNMb2co',
  'aXRlbSl9CiAgJHtpdGVtLmV4dGVybmFsPy5zb3VyY2U9PT0nYXJ0ZXJ5Jz9gPHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7ZXNjKGl0ZW0uZXh0ZXJuYWwu',
  'c291cmNlT3JkZXJJZCl9IMK3IOiNt+eJqSAke2VzYyhpdGVtLmV4dGVybmFsLnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+JHtlc2MoaXRlbS5uYW1lKX08',
  'L2gyPiR7c2FmZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX0iIHRh',
  'cmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48L3A+YDoiIn08ZGl2PiR7',
  'ZXNjKGl0ZW0uc3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLnBsYXRmb3JtKX0ke2l0',
  'ZW0ubG9jYXRpb24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVtLnBhdHRlcm5OYW1lID8g',
  'YDxkaXYgY2xhc3M9InN1YnRsZSI+6YCB5paZ44OR44K/44O844OzICR7ZXNjKGl0ZW0ucGF0dGVybk5hbWUpfTwvZGl2PmAgOiAnJ30ke2l0ZW0uaW5zdHJ1',
  'Y3Rpb25zID8gYDxwIGNsYXNzPSJpbnN0cnVjdGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08L3A+YCA6ICcnfTxkaXYgY2xhc3M9ImJhZGdlcyI+',
  'JHtiYWRnZXMoaXRlbSl9PC9kaXY+PGRpdiBjbGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcnKX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5jdGlv',
  'biB2aXNpYmxlSXRlbXMoKXtyZXR1cm4gaXRlbXMuZmlsdGVyKGl0ZW09PnJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpO30KZnVu',
  'Y3Rpb24gcmVuZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUp',
  'OwogICAgdGFiLmhpZGRlbj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1l',
  'KSk7CiAgfQogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PXdvcmtlclByZXZpZXcoKT8n55m66YCB5ouF5b2T6ICF44OT',
  '44Ol44O877yI6Zay6Kan44Gu44G/77yJJzphY2NvdW50PT09J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3Nl',
  'dHRpbmdzJyl7cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47fQogIGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2Vk',
  'JywnZG9uZScsJ3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSByb2xlPT09J2Fk',
  'bWluJz9bJ2FsbCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOlsnb3BlbicsLi4uY291bnRlcktleXNdOwogIGFwcC5p',
  'bm5lckhUTUwgPSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumAgeOBmeOCi+WVhuWTgSd9',
  'PC9oMT4ke3JvbGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308L2Rpdj4KICA8ZGl2IGNs',
  'YXNzPSJzdGF0cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9IiR7a2V5fSIgYXJpYS1w',
  'cmVzc2VkPSIke2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIoZmlsdGVyc1trZXldWzFd',
  'KS5sZW5ndGh95Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xlPSJncm91cCIgYXJpYS1s',
  'YWJlbD0i55m66YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFjZXMsLi4uaXRlbXMubWFw',
  'KGk9Pmkuc3RvcmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJwbGFjZSIgZGF0YS1wbGFj',
  'ZT0iJytlc2ModmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8L2J1dHRvbj4nKS5qb2lu',
  'KCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxhYmVsPSLllYblk4HlkI3j',
  'g7vllYblk4FJROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtlc2MocXVlcnkpfSI+PHNl',
  'bGVjdCBpZD0ic3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tleSxmaWx0ZXJzW2tleV1b',
  'MF1dKSxmaWx0ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9wPjxkaXYg',
  'aWQ9ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+CmA7CiAgcmVuZGVyQ2FyZHMoKTsKfQpm',
  'dW5jdGlvbiByZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IGFjdGlvbnM9KGtleSxpLGxhYmVsKT0+Wyd1cCcsJ2Rvd24nXS5tYXAoKGRpcmVjdGlvbixpbmRl',
  'eCk9PnsKICAgIGNvbnN0IGRpc2FibGVkPWkrKGluZGV4PzE6LTEpPDB8fGkrKGluZGV4PzE6LTEpPj1wcmVmZXJlbmNlc1trZXldLmxlbmd0aDsKICAgIGNv',
  'bnN0IG5hbWU9bGFiZWwrJ+OCkicrKGluZGV4PyfkuIsnOifkuIonKSsn44G456e75YuVJzsKICAgIHJldHVybiAnPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRh',
  'dGEtYWN0aW9uPSJzZXR0aW5ncy0nK2RpcmVjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpKyciIGFyaWEtbGFiZWw9IicrZXNj',
  'KG5hbWUpKyciIHRpdGxlPSInK2VzYyhuYW1lKSsnIicrKGRpc2FibGVkPycgZGlzYWJsZWQnOicnKSsnPicrKGluZGV4PyfihpMnOifihpEnKSsnPC9idXR0',
  'b24+JzsKICB9KS5qb2luKCcnKStzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXksaSwn5YmK',
  '6ZmkJyk7CiAgY29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2VjdGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwvaDI+PHVsIGNsYXNzPSJjYXRh',
  'bG9nIj4nK3ByZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4nK2FjdGlvbnMoa2V5LGksdmFs',
  'dWUpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9zZWN0aW9uPic7CiAgY29uc3Qg',
  'cm91dGVzPXByZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIsaSk9Pic8bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsnIMK3ICcrZXNjKHIubWV0aG9k',
  'KSsnPC9zdHJvbmc+PGJyPlFS77yaJytxclJvbGVzW3IucXJCeV0rJyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK2FjdGlvbnMoJ3JvdXRlcycsaSxy',
  'LnN0b3JlKyfjg7snK3IubWV0aG9kKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5tYXAoZT0+JzxkaXYgY2xhc3M9',
  'ImVudHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsKICBhcHAuaW5uZXJIVE1MPSc8',
  'aDE+6Kit5a6aPC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMoJ21ldGhvZHMnLCfnmbrpgIHm',
  'lrnms5UnKSsnPC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844OrPC9oMj48cD7nmbrpgIHloLTm',
  'iYDjg7vmlrnms5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48dWwgY2xhc3M9ImNhdGFsb2ci',
  'Picrcm91dGVzKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/veWKoCcpKyc8L3NlY3Rpb24+',
  'PGRldGFpbHMgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVuY2VzLmxvZy5sZW5ndGgrJ+S7',
  'tu+8iTwvc3VtbWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+PHNlY3Rpb24gY2xh',
  'c3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44Ki44Kv44K744K5VVJMPC9oMj4nK2J0bignYWNjZXNzLWxpbmtzJywn44Ki44Kv44K744K5VVJM44KS',
  '6KGo56S6JykrJzwvc2VjdGlvbj4nOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5rcygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlu',
  'a3M9YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1',
  'cm47CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNj',
  'KExPR0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAgc2hvdygn44Ki44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy',
  '44Gr5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQoJ+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfn',
  'mbrpgIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBvZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlp',
  'bnB1dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5k',
  'ZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5k',
  'ZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259',
  'PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgY29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlz',
  'dD1iYXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumAgeWgtOaJgCcsbWV0aG9kczon55m66YCB5pa55rOV',
  'Jyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNlcyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBw',
  'ZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdz',
  'ZXR0aW5ncy1kb3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlvbj09PSdzZXR0aW5ncy11cCc/LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFy',
  'Z2V0Pj1saXN0Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNvcnRlZD1bLi4ubGlzdF07CiAgICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFy',
  'Z2V0XV09W3NvcnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mg',
  'huOCkuWkieabtCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5z',
  'dG9yZSsnIMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9Owog',
  'ICAgaWYoa2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBj',
  'b25maXJtQWN0aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zj',
  'g6vjg7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnj',
  'gII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9',
  'CiAgY29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihr',
  'ZXk9PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9y',
  'KCflhYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50',
  'cnk/P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9y',
  'ZScsZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0',
  'aG9kc11dKTsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxmb3JtPicrZmll',
  'bGRzKyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFy',
  'QnkpKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5',
  'ZXMnLCfmorHljIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/',
  'J10sWydza2lwJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrnn6XkuI3opoHvvIknXV0sY3VycmVudC5za2lwTm90aWZpY2F0',
  'aW9uPydza2lwJzpjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0',
  'Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50',
  'cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5t',
  'ZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+',
  '44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFjaz09PSd5ZXMnLC4uLih2YWx1ZXMucGFjaz09PSdza2lwJz97',
  'c2tpcE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB44Or44O844Or',
  '44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVu',
  'dHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5',
  'KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwv',
  'YnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUudHJpbSgpOwog',
  'ICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl',
  '5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4u',
  'LnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn',
  '44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVuZGVyQ2FyZHMoKXsKICBjb25zdCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnku',
  'dHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRlcihpdGVtPT5maWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0',
  'ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2VhcmNoKSk7CiAgZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9y',
  'KCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T',
  '44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3Vu',
  'ZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsK',
  'fQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRp',
  'bWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4g',
  'PSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gy',
  'PiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3Blbikg',
  'ZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5j',
  'b2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxu',
  'YW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5t',
  'YXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtu',
  'YW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9s',
  'YWJlbD5gKS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZlcmVuY2VzLnBsYWNlcy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2Vz',
  'LnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNvbmZpZ3VyZWRNZXRob2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRo',
  'b2RzLmZpbHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRo',
  'b2QpKTsKZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVy',
  'ZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE',
  '44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVkUGxhY2VzKCksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpb',
  'XSldKV07CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW9',
  '5Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtk',
  'cmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcr',
  'ZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25h',
  'bWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4u',
  'KHgucGxhdGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1',
  'Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/j',
  'g7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfllYblk4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcs',
  'eC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBj',
  'bGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0',
  'aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBl',
  'PSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVd',
  'Jyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZw',
  'bGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5y',
  'LnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRG',
  'bG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg',
  '77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9k',
  'cyhwbGFjZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0',
  'b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNvbnN0IHNlbGVjdGVkPWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/',
  'aXRlbS5tZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0aG9kOnVuZGVmaW5lZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0',
  'aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7CiAgICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRM',
  'aXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYm',
  'IWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0o',
  'YXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVd',
  'KT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZigh',
  'dmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQ',
  'jeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFm',
  'bG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTj',
  'gIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZh',
  'bHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXj',
  'gYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0',
  'aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRS',
  'b3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVh',
  'dGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29u',
  'c3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVt',
  'KHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h',
  '55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2ds',
  'ZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBl',
  'bHNlIGF3YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwn',
  'O3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0',
  'IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2',
  'ZW50LnByZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5',
  'cGU9c3VibWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7',
  'CiAgICB0cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25zdCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavl',
  'pLHmlZfjgZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVz',
  'c2FnZTsKICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlv',
  'biBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0',
  'aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6Hjgavl',
  'pLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9n',
  'Lm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5n',
  'PXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29k',
  'ZTon5ZWG5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnm',
  's5UnLAogIHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifkv53nrqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44Oi',
  'JyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or44O744K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNl',
  'czon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcnLHJvdXRlczon55m66YCB44Or44O844Or5LiA6KanJyxxcjonUVLn',
  'lLvlg48nfTsKZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVt',
  'ZW50KCdzZWN0aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJy',
  'YXkodmFsdWUpCiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdz09PSdvYmplY3QnP3Jvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9s',
  'ZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpOnJvdykuam9pbign44CBJykKICAgIDpTdHJpbmcodmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1M',
  'PSc8aDM+5Yil44Gu56uv5pyr44Gn5pu05paw44GV44KM44G+44GX44GfPC9oMz48cD7poIXnm67jgZTjgajjgavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafj',
  'gY/jgaDjgZXjgYTjgII8L3A+JwogICAgK2ZpZWxkcy5tYXAoZmllbGQ9Pic8bGFiZWw+JytmaWVsZExhYmVsc1tmaWVsZF0KICAgICAgKyc8c2VsZWN0Pjxv',
  'cHRpb24gdmFsdWU9ImxhdGVzdCI+5pyA5paw44KS5q6L44GZPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0ibWluZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55So',
  'PC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJlbD4nCiAgICAgICsoZmllbGQ9PT0ncm91dGUnPyc8cCBjbGFzcz0ic3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vj',
  'g7zjg6vjgpLpgannlKjjgZnjgovjgajmorHljIXlvoXjgaHjgavmiLvjgorjgIHnmbvpjLLmuIjjgb9RUuOBr+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4n',
  'CiAgICAgICAgOmZpZWxkPT09J3FyJz8nPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw44GuUVLnlLvlg4/jgajjgIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7j',
  'ganjgaHjgonjgpLmrovjgZnjgYvpgbjmip7jgZfjgb7jgZnjgII8L3A+JwogICAgICAgIDonPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVz',
  'Y3JpYmUobGF0ZXN0W2ZpZWxkXSkpKyc8YnI+6Ieq5YiG77yaJytlc2MoZGVzY3JpYmUobWluZVtmaWVsZF0pKSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8',
  'YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJidXR0b24iPumBuOaKnuOCkumBqeeUqDwvYnV0dG9uPic7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5l',
  'cnJvcicpLmJlZm9yZShzZWN0aW9uKTsKICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ3NlbGVjdCcpLmZvY3VzKCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJl',
  'c29sdmU9PnsKICAgIGNvbnN0IGRpc21pc3NlZD0oKT0+e3NlY3Rpb24ucmVtb3ZlKCk7cmVzb2x2ZShudWxsKTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlz',
  'dGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQse29uY2U6dHJ1ZX0pOwogICAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAg',
  'ICAgIGNvbnN0IGNob2ljZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5zZWN0aW9uLnF1ZXJ5U2VsZWN0b3JBbGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxp',
  'bmRleCk9PltmaWVsZHNbaW5kZXhdLHNlbGVjdC52YWx1ZV0pKTsKICAgICAgZGlhbG9nLnJlbW92ZUV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQp',
  'OwogICAgICBzZWN0aW9uLnJlbW92ZSgpOwogICAgICByZXNvbHZlKGNob2ljZXMpOwogICAgfTsKICB9KTsKfQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNl',
  'LHZhbHVlcyk9Pk9iamVjdC5mcm9tRW50cmllcyhPYmplY3QuZW50cmllcyh2YWx1ZXMpLmZpbHRlcigoW2ZpZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5',
  'KGJhc2VbZmllbGRdPz8nJykhPT1KU09OLnN0cmluZ2lmeSh2YWx1ZT8/JycpKSk7CmFzeW5jIGZ1bmN0aW9uIGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7',
  'CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhiYXNlLGNoYW5nZXMpOwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2Jq',
  'ZWN0LmZyb21FbnRyaWVzKE9iamVjdC5rZXlzKHBhdGNoKS5tYXAoZmllbGQ9PltmaWVsZCxiYXNlW2ZpZWxkXV0pKTsKICAgIHdoaWxlKHRydWUpewogICAg',
  'ICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScsc2V0dGluZ3NWZXJzaW9uLHBhdGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNw',
  'b25zZS5jb25mbGljdHMpewogICAgICAgIHNldHRpbmdzVmVyc2lvbj1yZXNwb25zZS52ZXJzaW9uOwogICAgICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJl',
  'bmNlcywuLi5yZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygpLHRleHR9LC4uLnByZWZlcmVuY2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUo',
  'T2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD90ZXh0OifmnIDmlrDjga7oqK3lrprjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAg',
  'ICAgIH0KICAgICAgaWYoIWRpYWxvZy5vcGVuKXNob3coJ+ioreWumuOBruertuWQiOOCkuino+axuicsJycpOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0',
  'IGNvbmZsaWN0Q2hvaWNlcyhyZXNwb25zZS5jb25mbGljdHMscmVzcG9uc2Uuc2V0dGluZ3MscGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAg',
  'ICAgIGZvcihjb25zdCBmaWVsZCBvZiByZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBh',
  'dGNoW2ZpZWxkXTsKICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLnNldHRpbmdzW2ZpZWxkXTsKICAgICAgfQogICAgfQogIH0pOwp9CmFzeW5jIGZ1',
  'bmN0aW9uIHNhdmVFZGl0KGl0ZW0sdmFsdWVzKXsKICBjb25zdCB7ZmxvdywuLi5lZGl0YWJsZX09dmFsdWVzOwogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVs',
  'ZHMoaXRlbSxlZGl0YWJsZSk7CiAgbGV0IGJlZm9yZT17Li4uaXRlbX07CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgd2hpbGUodHJ1ZSl7CiAg',
  'ICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQscGF0Y2h9LCdlZGl0JyxiZWZvcmUp',
  'OwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBhY2NlcHRJdGVtKHJlc3BvbnNlLE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/J+eZ',
  'uumAgeS+nemgvOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+acgOaWsOOBruWGheWuueOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsK',
  'ICAgICAgfQogICAgICBjb25zdCBmaWVsZHM9cmVzcG9uc2UuY29uZmxpY3RzLmluY2x1ZGVzKCdyb3V0ZScpP3Jlc3BvbnNlLmNvbmZsaWN0cy5maWx0ZXIo',
  'ZmllbGQ9PmZpZWxkIT09J3N0b3JlJyYmZmllbGQhPT0nbWV0aG9kJyk6cmVzcG9uc2UuY29uZmxpY3RzOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNv',
  'bmZsaWN0Q2hvaWNlcyhmaWVsZHMscmVzcG9uc2UuaXRlbSxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxk',
  'IG9mIGZpZWxkcyl7CiAgICAgICAgaWYoZmllbGQ9PT0ncm91dGUnKXsKICAgICAgICAgIGlmKGNob2ljZXMucm91dGU9PT0nbGF0ZXN0Jyl7ZGVsZXRlIHBh',
  'dGNoLnN0b3JlO2RlbGV0ZSBwYXRjaC5tZXRob2Q7fQogICAgICAgICAgZWxzZSB7cGF0Y2guc3RvcmU9ZWRpdGFibGUuc3RvcmU7cGF0Y2gubWV0aG9kPWVk',
  'aXRhYmxlLm1ldGhvZDt9CiAgICAgICAgICBmb3IoY29uc3QgbmFtZSBvZiBbJ3N0b3JlJywnbWV0aG9kJywnc3RhdGUnLCdzdGF0ZVJldmlzaW9uJywncXJS',
  'ZXZpc2lvbiddKWJlZm9yZVtuYW1lXT1yZXNwb25zZS5pdGVtW25hbWVdOwogICAgICAgIH1lbHNlewogICAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0n',
  'bGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5pdGVtW2ZpZWxkXTsKICAgICAgICB9CiAgICAg',
  'IH0KICAgIH0KICB9KTsKfQpmdW5jdGlvbiBhY2NlcHRJdGVtKGl0ZW0sdGV4dCl7CiAgaXRlbXM9W2l0ZW0sLi4uaXRlbXMuZmlsdGVyKGk9PmkuaWQhPT1p',
  'dGVtLmlkKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgZGlkU2F2ZSh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0',
  'LG9wZXJhdGlvbj0ndHJhbnNpdGlvbicsYmVmb3JlKXsKICBpZihvcGVyYXRpb249PT0ndHJhbnNpdGlvbid8fG9wZXJhdGlvbj09PSd1bmRvJyl7CiAgICB0',
  'cnl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgICBjb25zdCBzYXZlZD1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJz',
  'aW9uLHtpZDppdGVtLmlkLHN0YXRlOml0ZW0uc3RhdGV9LG9wZXJhdGlvbixiZWZvcmUpOwogICAgICAgIGlmKCFmaWx0ZXJzW2ZpbHRlcl1bMV0oc2F2ZWQp',
  'KWZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzpzYXZlZC5zdGF0ZT09PSd3YWl0aW5nJz8nb3Blbic6c2F2ZWQuc3RhdGU7CiAgICAgICAgYWNjZXB0SXRl',
  'bShzYXZlZCx0ZXh0KTsKICAgICAgfSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihlcnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzjgZfnm7Tj',
  'gZfjgabjgY/jgaDjgZXjgYQnKSl7CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVlKTsKICAg',
  'ICAgfQogICAgICB0aHJvdyBlcnJvcjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVy',
  'VXBkYXRlJyxpdGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9',
  'cm9sZT09PSdhZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUs',
  'aXRlbS5zdG9yZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9z',
  'L3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4o',
  'J1xuJyk7CiAgY29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F',
  '44Gn5YWx5pyJJywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRl',
  'eHRhcmVhIHJvd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNo',
  'YXJlLWxpbmsiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+',
  'JytidG4oJ2NvcHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4',
  'dGFyZWEnKTsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMo',
  'KT0+ewogICAgZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZp',
  'Z2F0b3IuY2xpcGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9n',
  'LnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafj',
  'grPjg5Tjg7zjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7',
  'CiAgc2hvdyh0aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0',
  'dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dv',
  'cmtlcic/J+euoeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0',
  'ZW0pfTxmb3JtPjxsYWJlbD5RUueUu+WDj++8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOBvuOBp++8iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFn',
  'ZSIgYWNjZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9',
  'InN1Ym1pdCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmls',
  'ZT1mb3JtLmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5j',
  'bHVkZXMoZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C5Lul5LiL44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLp',
  'gbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQgY3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3Nl',
  'KCk7fQogICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OBp+OBl+OBn+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OB',
  'j+OBoOOBleOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNv',
  'bHZlLHJlamVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsKICAgICAgICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0',
  'cmluZyhyZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25lcnJvcj0oKT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3j',
  'gb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRBc0RhdGFVUkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBsZXQg',
  'YmVmb3JlPWl0ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZl',
  'cnNpb24sZmlsZS50eXBlLGJhc2U2NCxiZWZvcmUpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/j',
  'gpLkv53lrZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQu',
  'aXRlbSx7fSk7CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQu',
  'aXRlbSwn5pyA5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNp',
  'b246cmVzdWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZ',
  'uumAgeeUqFFS44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAg',
  'Y29uc3QgaGVhZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdx',
  'clJlYWQnLGl0ZW0uaWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdp',
  'bWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK',
  '44G+44Gb44KT44CCJyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+OD',
  'vOODiSc7CiAgICBpbWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3Io',
  'J1tyb2xlPXN0YXR1c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVl',
  'cnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJv',
  'ci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1h',
  'Y3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2',
  'aW5nKWV2ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF',
  '5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3Rp',
  'Znk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZ',
  'uumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAg',
  'Y29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBu',
  'YW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8u',
  'ZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlT',
  'ZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVy',
  'Q2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAg',
  'Zm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEt',
  'cHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0',
  'dGluZ3MtJykpe2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vz',
  'c0xpbmtzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J2FkZCcpe2VkaXQoKTtyZXR1cm47fQogIGlmKCFpdGVtKXJldHVybjsKICBpZih3b3JrZXJQcmV2aWV3',
  'KCkmJm5hbWUhPT0ncXInKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdxcicpe2ltYWdlKGl0',
  'ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1cGxvYWQnJiZpdGVtLmZsb3cu',
  'cXJCeT09PXJvbGUpe3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5kbycpewogICAgY29uc3QgcHJldmlvdXM9dW5kb1RhcmdldChpdGVt',
  'KTsKICAgIGlmKHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44CMJHtzdGF0ZXNbcHJldmlv',
  'dXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXN9LCfnirbmhYvj',
  'gpLmiLvjgZfjgb7jgZfjgZ8nLCd1bmRvJyxpdGVtKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRlbSkpe2ZsYXNo',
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
  'Owp9CmZ1bmN0aW9uIHNpZ25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdOwogIHNlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5f',
  'U1RPUkFHRSk7CiAgdHJ5e2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fQogIGlmKGRpYWxvZy5vcGVuKWRp',
  'YWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRk',
  'ZW49dHJ1ZTsKICBsb2dpbi5oaWRkZW49ZmFsc2U7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENvbnRlbnQ9Jyc7Cn0KYXN5bmMg',
  'ZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBh',
  'Y2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6J29wZW4nOwogICAgcXVlcnk9Jyc7c3RvcmVGaWx0',
  'ZXI9Jyc7bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vzc2lvblN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7CiAg',
  'ICB0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpO31jYXRjaChlcnJvcil7fQogICAgbG9naW4uaGlkZGVuPXRydWU7c2hlbGwu',
  'aGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOac',
  'nyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVuZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgICByZXR1cm4gdHJ1ZTsKICB9Y2F0Y2goZXJy',
  'b3IpewogICAgc2lnbk91dCgpOwogICAgbG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENvbnRlbnQ9J+OCouOCr+OCu+OCuVVSTOOC',
  'kueiuuiqjeOBl+OBpuOAgeOCguOBhuS4gOW6pumWi+OBhOOBpuOBj+OBoOOBleOBhOOAgic7CiAgICByZXR1cm4gZmFsc2U7CiAgfQp9CmRvY3VtZW50LnF1',
  'ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXNpZ25PdXQoKTt9KTsKZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50',
  'LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFt',
  'ZXx8c2F2aW5nKXJldHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJzts',
  'aW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+',
  'YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lm',
  'KGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRF',
  'dmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTts',
  'aW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7',
  'CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0',
  'YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1p',
  'bicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9',
  'CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3Bh',
  'eWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51bGw7CiAg',
  'Y29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Y29u',
  'ZmlndXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumAgeWgtOaJgOOCkumBuOaKniddLC4uLnJvdXRlU3RvcmVzLm1hcCh2',
  'PT5bdix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVsdD0obnVtYmVyLGluZGV4KT0+YXNzaWdubWVudD8uW251bWJlci0x',
  'XT8uW2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLGluZGV4KT0+ewog',
  'ICAgY29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsKICAgIGNvbnN0IHF1YW50aXRpZXM9cGF5bG9hZC5pdGVtcy5tYXAo',
  'KGl0ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSksIGxhYmVsPWVzYyhpdGVtLmxhYmVsKyfvvIjlhagnK2l0ZW0ucXVh',
  'bnRpdHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7CiAgICAgIHJldHVybiBpc01hbnVhbD8nPGxhYmVsPicrbGFiZWwr',
  'JzxpbnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWluPSIwIiBtYXg9IicraXRlbS5xdWFudGl0eSsnIiBzdGVwPSIxIiB2',
  'YWx1ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4nK2xhYmVsKycgw5cgJyt2YWx1ZSsnPC9saT4nOwogICAgfSkuam9p',
  'bignJyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcgJytlc2Moc3RhdGVzW3JlY29yZC5zdGF0ZV0/P3JlY29yZC5zdGF0',
  'ZSkrJzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9InBhcmNlbCIgdmFsdWU9IicrbnVtYmVyKyciIGNo',
  'ZWNrZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8ZmllbGRzZXQ+PGxlZ2VuZD7ojbfniakgJytudW1iZXIrJyDCtyAn',
  'K2VzYyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicrc3RhdHVzKwogICAgICAoY2hhbmdlZD8nJzppc01hbnVhbD9xdWFu',
  'dGl0aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQmJiFyZWNvcmQ/JzxsYWJlbD7ku6PooajlhpnnnJ88c2VsZWN0IG5h',
  'bWU9InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmllbGRzZXQ+JzsKICB9KS5qb2luKCcnKTsKICBjb25zdCByb3V0ZUZp',
  'ZWxkcz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUiIHJlcXVpcmVkPicrcm91dGVzKyc8L3NlbGVjdD48L2xhYmVsPjxs',
  'YWJlbD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWlyZWQ+PC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoW1sn6YCB',
  '5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQucGF0dGVybk5hbWVdXSk7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8',
  'fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1p',
  'dCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJuaW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0',
  'ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB',
  '5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29uc3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxl',
  'bmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9w',
  'Pic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye66I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3Jk',
  'ZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeeOBrueZuumAgeaDheWgse+8micrZXNjKFtw',
  'YXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbignIMK3ICcpKSsnPC9wPicrd2FybmluZythbGxTYXZlZCsn',
  'PGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxl',
  'Y3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAg',
  'Y29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0',
  'ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFsdWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+',
  'ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSkubWFwKHZhbHVlPT5bdmFsdWUsdmFsdWVdKTsKICAgIG1ldGhvZC5p',
  'bm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2VzXSxwbGFjZS52YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3Jl',
  'P3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9kLnZhbHVlPWNob2ljZXNbMF1bMF07CiAgfTsKICBjb25z',
  'dCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3JpZC5mb3JFYWNoKChyb3csaW5kZXgpPT57CiAgICAgIGNv',
  'bnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFzZWxlY3QpcmV0dXJuOwogICAgICBjb25zdCBwaG90b3M9',
  'Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRlbS5waG90b1VybD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5s',
  'YWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJsPT09c2VsZWN0LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhv',
  'dG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ55yf44Gq44GXJ10sLi4ucGhvdG9zXSxjaG9zZW4pOwog',
  'ICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignaW5w',
  'dXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRlUGhvdG9zKCk7fSk7CiAgdXBkYXRlTWV0aG9kcygpO3Vw',
  'ZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVtYmVycz1bLi4ubmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdl',
  'dEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxu',
  'KT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IHJl',
  'c3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50OnF1YW50aXRpZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxt',
  'ZXRob2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0dGVybk5hbWUudmFsdWUudHJpbSgpLHBob3Rvc30pOwogICAgICBj',
  'b25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVk',
  'LC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAg',
  'ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ5',
  '44Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mM',
  'sua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRlci5leGlz',
  'dGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uo',
  'e30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gb3Bl',
  'bkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBp',
  'ZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9CiAgY29u',
  'c3QgZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsKICBkcmFmdC5sb2FkaW5nPXRydWU7CiAgdHJ5ewogICAgY29uc3Qg',
  'c3VnZ2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFmdC5zdG9yZSxtZXRob2Q6ZHJhZnQubWV0aG9kLHBhdHRlcm5OYW1l',
  'OmRyYWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRp',
  'YWxvZy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2Ry',
  'YWZ0LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewogIGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9JykpewogICAg',
  'Y29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnp',
  'gKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29t',
  'cG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJh',
  'eShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAg',
  'ICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/j',
  'gIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwog',
  'IHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAg',
  'ICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRh',
  'Lm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZh',
  'bHVlPT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAgcGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJ',
  'ZDpkYXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGlu',
  'dChkYXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJs',
  'KGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3p',
  'oLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRpb24oYXN5bmMgKHtoYXNofSk9',
  'PnsKICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9rZW49aGFzaC5zbGljZSgnYWNjZXNzPScubGVuZ3RoKTsKICAgIGlm',
  'KC9eW2EtejAtOV17NDB9JC8udGVzdCh0b2tlbikmJmF3YWl0IHNpZ25Jbih0b2tlbikpZ29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAn',
  'Jyk7CiAgICBlbHNlIGxvZ2luLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PSfjgqLjgq/jgrvjgrlVUkzjgpLnorroqo3jgZfj',
  'gabjgIHjgoLjgYbkuIDluqbplovjgYTjgabjgY/jgaDjgZXjgYTjgIInOwogICAgcmV0dXJuOwogIH0KICByZWFkSW1wb3J0KGhhc2gpOwogIGxldCBzYXZl',
  'ZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3NhdmVkS2V5PWxvY2FsU3RvcmFnZS5nZXRJ',
  'dGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwp9KTsKc2V0SW50ZXJ2YWwo',
  'KCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlzaWJpbGl0eWNoYW5nZScsKCk9',
  'PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
