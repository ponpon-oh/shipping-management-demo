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
    const items=rows_(ctx.orders).map(([,version,json])=>view_(JSON.parse(json),version));
    if(ctx.role!=='admin')return {role:ctx.role,items,...settings};
    const end=ctx.log.getLastRow();
    const start=Math.max(2,end-299);
    const log=end>=start?ctx.log.getRange(start,1,end-start+1,3).getValues().reverse().map(([at,role,text])=>({at,text:(role==='admin'?'管理者':'発送担当者')+' · '+text.trim()})):[];
    return {role:ctx.role,items,...settings,log};
  });
}
function updateSample(key,operation) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみサンプルを操作できます。');
  const id='00000000-0000-4000-8000-000000000001';
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(record&&!record.item.sample)throw Error('サンプル用のIDが使用されています。');
    if(operation==='delete'){
      if(record){
        ctx.orders.deleteRow(record.row);
        SpreadsheetApp.flush();
        if(record.item.qr)trash_(record.item.qr);
        audit_(ctx,'サンプルを削除');
      }
      return {id};
    }
    if(operation!=='add')throw Error('無効な操作です。');
    if(record)return {item:view_(record.item,record.version)};
    const route=(settings_(ctx).settings?.routes??defaultRoutes_())[0];
    return {item:writeOrder_(ctx,null,{id,sample:true,code:'SAMPLE-001',name:'発送操作のサンプル',platform:'その他',
      store:route?.store??'検証用',method:route?.method??'検証用',location:'',instructions:'操作確認用のサンプルです。',
      created:0,state:'waiting',flow:{qrBy:'none',pack:false,skipNotification:true},qr:null,
      statusHistory:[{at:TS(),by:'admin',from:null,to:'waiting',kind:'create'}]})};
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
  'JyDCtyAnKyhlbnRyeS5mcm9tP3N0YXRlc1tlbnRyeS5mcm9tXSsnIOKGkiAnOicnKStzdGF0ZXNbZW50cnkudG9dOwogIGNvbnN0IHVuZG89dW5kb1Rhcmdl',
  'dChpdGVtKSYmIXdvcmtlclByZXZpZXcoKT9idG4oJ3VuZG8nLCfnm7TliY3jga7mk43kvZzjgpLmiLvjgZknKTonJzsKICByZXR1cm4gJzxkZXRhaWxzIGNs',
  'YXNzPSJzdWJ0bGUgc3RhdHVzLWhpc3RvcnkiPjxzdW1tYXJ5PueZuumAgeWxpeattCAnK2xvZ3MubGVuZ3RoKyfku7Y8L3N1bW1hcnk+JysKICAgIChsb2dz',
  'Lmxlbmd0aD8nPG9sPicrbG9ncy5tYXAoZW50cnk9Pic8bGk+Jytlc2MoZm9ybWF0KGVudHJ5KSkrJzwvbGk+Jykuam9pbignJykrJzwvb2w+JzonPHA+55m6',
  '6YCB5bGl5q2044Gv44GC44KK44G+44Gb44KTPC9wPicpK3VuZG8rJzwvZGV0YWlscz4nOwp9CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaA',
  'peS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD',
  '44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOC',
  'seODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4',
  'XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRS',
  'b3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZp',
  'ZWQnLCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GI',
  'JzonUVLjgpLnmbvpjLInKSk7CgogIGlmKGl0ZW0ucXImJihyb2xlPT09J2FkbWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKSkgYWN0aW9ucy5wdXNo',
  'KGJ0bigncXInLCdRUuOCs+ODvOODieihqOekuicscm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1hcnknOicnKSk7CiAgaWYo',
  'cm9sZT09PSd3b3JrZXInKXsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1c2goYnRuKCdwYWNrJywn',
  '5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFjayYmaXNPcGVuKGl0ZW0pKSkg',
  'YWN0aW9ucy5wdXNoKG5lZWRzUXIoaXRlbSkgPyAnPGJ1dHRvbiBkaXNhYmxlZD7nmbrpgIHlrozkuobvvIhRUuacqueZu+mMsu+8iTwvYnV0dG9uPicgOiBi',
  'dG4oJ3NoaXAnLCfnmbrpgIHlrozkuoYnLGl0ZW0ucXI/Jyc6J3ByaW1hcnknKSk7CiAgfWVsc2UgaWYoaXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKXsKICAg',
  'IGFjdGlvbnMucHVzaChidG4oJ2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRp',
  'b24pIGFjdGlvbnMucHVzaChidG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpc09wZW4oaXRl',
  'bSkpIGFjdGlvbnMucHVzaChidG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+ODqycsJ2RhbmdlcicpKTsKICB9CiAgY29uc3QgY29udHJvbHM9d29ya2VyUHJl',
  'dmlldygpP2FjdGlvbnMubWFwKGh0bWw9Pmh0bWwuaW5jbHVkZXMoJ2RhdGEtYWN0aW9uPSJxciInKT9odG1sOmh0bWwucmVwbGFjZSgnPGJ1dHRvbicsJzxi',
  'dXR0b24gZGlzYWJsZWQnKSk6YWN0aW9uczsKICByZXR1cm4gYDxhcnRpY2xlIGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0ZW0uaWR9Ij48ZGl2IGNsYXNz',
  'PSJsaW5lIj48c3BhbiBjbGFzcz0iYmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtzdGF0ZXNbaXRlbS5zdGF0ZV19PC9zcGFuPjxzcGFuIGNsYXNzPSJzdWJ0bGUi',
  'PiR7ZXNjKGl0ZW0uY29kZSl9PC9zcGFuPjwvZGl2PgogICR7aXRlbS5zdGF0ZT09PSdkb25lJyYmaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24/JzxwIGNs',
  'YXNzPSJzdWJ0bGUiPueZuumAgemAmuefpeS4jeimgTwvcD4nOicnfSR7c3RhdHVzTG9nKGl0ZW0pfQogICR7aXRlbS5leHRlcm5hbD8uc291cmNlPT09J2Fy',
  'dGVyeSc/YDxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeSAke2VzYyhpdGVtLmV4dGVybmFsLnNvdXJjZU9yZGVySWQpfSDCtyDojbfniakgJHtlc2MoaXRlbS5l',
  'eHRlcm5hbC5wYXJjZWxJZCl9PC9wPmA6Jyd9CiAgPGgyPiR7ZXNjKGl0ZW0ubmFtZSl9JHtpdGVtLnNhbXBsZT8nIDxzcGFuIGNsYXNzPSJiYWRnZSI+44K1',
  '44Oz44OX44OrPC9zcGFuPic6Jyd9PC9oMj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/YDxwIGNsYXNzPSJwaG90byI+PGEgaHJlZj0iJHtlc2Moc2FmZVVy',
  'bChpdGVtLnBob3RvVXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj4ke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9Vcmwp',
  'KX08L2E+PC9wPmA6IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRlbS5tZXRob2QpfTwvZGl2PjxkaXYgY2xhc3M9InN1YnRsZSI+JHtl',
  'c2MoaXRlbS5wbGF0Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTmiYAgJHtlc2MoaXRlbS5sb2NhdGlvbil9YCA6ICcnfTwvZGl2Pgog',
  'ICR7aXRlbS5wYXR0ZXJuTmFtZSA/IGA8ZGl2IGNsYXNzPSJzdWJ0bGUiPumAgeaWmeODkeOCv+ODvOODsyAke2VzYyhpdGVtLnBhdHRlcm5OYW1lKX08L2Rp',
  'dj5gIDogJyd9JHtpdGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3RydWN0aW9ucyl9PC9wPmAgOiAn',
  'J308ZGl2IGNsYXNzPSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7Y29udHJvbHMuam9pbignJyl9PC9kaXY+',
  'PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zO30KZnVuY3Rpb24gcmVuZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUg',
  'b2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwogICAgdGFiLmhpZGRlbj1hY2NvdW50IT09J2FkbWlu',
  'JzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7CiAgfQogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyNhY3RvcicpLnRleHRDb250ZW50PXdvcmtlclByZXZpZXcoKT8n55m66YCB5ouF5b2T6ICF44OT44Ol44O877yI6Zay6Kan44Gu44G/77yJJzphY2NvdW50',
  'PT09J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRpbmdzJyl7cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47',
  'fQogIGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZScsJ3FyJywnbm90aWZpY2F0aW9uJ106Wyd3',
  'YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSBbJ2FsbCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2Nh',
  'bmNlbGxlZCddOwogIGFwcC5pbm5lckhUTUwgPSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZ',
  'uumAgeOBmeOCi+WVhuWTgSd9PC9oMT4ke3JvbGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTon',
  'J308L2Rpdj4KICA8ZGl2IGNsYXNzPSJzdGF0cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0',
  'ZXI9IiR7a2V5fSIgYXJpYS1wcmVzc2VkPSIke2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0',
  'ZXIoZmlsdGVyc1trZXldWzFdKS5sZW5ndGh95Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiBy',
  'b2xlPSJncm91cCIgYXJpYS1sYWJlbD0i55m66YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5w',
  'bGFjZXMsLi4uaXRlbXMubWFwKGk9Pmkuc3RvcmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9u',
  'PSJwbGFjZSIgZGF0YS1wbGFjZT0iJytlc2ModmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwp',
  'Kyc8L2J1dHRvbj4nKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlh',
  'LWxhYmVsPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0i',
  'JHtlc2MocXVlcnkpfSI+PHNlbGVjdCBpZD0ic3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+',
  'W2tleSxmaWx0ZXJzW2tleV1bMF1dKSxmaWx0ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9',
  'InBvbGl0ZSI+PC9wPjxkaXYgaWQ9ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+CmA7CiAg',
  'cmVuZGVyQ2FyZHMoKTsKfQpmdW5jdGlvbiByZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IGFjdGlvbnM9KGtleSxpLGxhYmVsKT0+Wyd1cCcsJ2Rvd24nXS5t',
  'YXAoKGRpcmVjdGlvbixpbmRleCk9PnsKICAgIGNvbnN0IGRpc2FibGVkPWkrKGluZGV4PzE6LTEpPDB8fGkrKGluZGV4PzE6LTEpPj1wcmVmZXJlbmNlc1tr',
  'ZXldLmxlbmd0aDsKICAgIGNvbnN0IG5hbWU9bGFiZWwrJ+OCkicrKGluZGV4PyfkuIsnOifkuIonKSsn44G456e75YuVJzsKICAgIHJldHVybiAnPGJ1dHRv',
  'biB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSJzZXR0aW5ncy0nK2RpcmVjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpKyci',
  'IGFyaWEtbGFiZWw9IicrZXNjKG5hbWUpKyciIHRpdGxlPSInK2VzYyhuYW1lKSsnIicrKGRpc2FibGVkPycgZGlzYWJsZWQnOicnKSsnPicrKGluZGV4Pyfi',
  'hpMnOifihpEnKSsnPC9idXR0b24+JzsKICB9KS5qb2luKCcnKStzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbign',
  'ZGVsZXRlJyxrZXksaSwn5YmK6ZmkJyk7CiAgY29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2VjdGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwv',
  'aDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3ByZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4n',
  'K2FjdGlvbnMoa2V5LGksdmFsdWUpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9z',
  'ZWN0aW9uPic7CiAgY29uc3Qgcm91dGVzPXByZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIsaSk9Pic8bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsn',
  'IMK3ICcrZXNjKHIubWV0aG9kKSsnPC9zdHJvbmc+PGJyPlFS77yaJytxclJvbGVzW3IucXJCeV0rJyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK2Fj',
  'dGlvbnMoJ3JvdXRlcycsaSxyLnN0b3JlKyfjg7snK3IubWV0aG9kKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5t',
  'YXAoZT0+JzxkaXYgY2xhc3M9ImVudHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsK',
  'ICBhcHAuaW5uZXJIVE1MPSc8aDE+6Kit5a6aPC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMo',
  'J21ldGhvZHMnLCfnmbrpgIHmlrnms5UnKSsnPC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844Or',
  'PC9oMj48cD7nmbrpgIHloLTmiYDjg7vmlrnms5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48',
  'dWwgY2xhc3M9ImNhdGFsb2ciPicrcm91dGVzKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/',
  'veWKoCcpKyc8L3NlY3Rpb24+PGRldGFpbHMgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVu',
  'Y2VzLmxvZy5sZW5ndGgrJ+S7tu+8iTwvc3VtbWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2Rl',
  'dGFpbHM+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44Ki44Kv44K744K5VVJMPC9oMj4nK2J0bignYWNjZXNzLWxpbmtzJywn',
  '44Ki44Kv44K744K5VVJM44KS6KGo56S6JykrJzwvc2VjdGlvbj4nOwogIGFwcC5pbnNlcnRBZGphY2VudEhUTUwoJ2JlZm9yZWVuZCcsJzxzZWN0aW9uIGNs',
  'YXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCteODs+ODl+ODq+ODh+ODvOOCvzwvaDI+JysKICAgIChpdGVtcy5zb21lKGl0ZW09Pml0ZW0uc2Ft',
  'cGxlKT9idG4oJ3NhbXBsZS1kZWxldGUnLCfjgrXjg7Pjg5fjg6vjgpLliYrpmaQnLCdkYW5nZXInKTpidG4oJ3NhbXBsZS1hZGQnLCfjgrXjg7Pjg5fjg6vj',
  'gpLov73liqAnKSkrJzwvc2VjdGlvbj4nKTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGVTYW1wbGVEYXRhKG9wZXJhdGlvbil7CiAgYXdhaXQgdXBkYXRpbmco',
  'YXN5bmMoKT0+ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3VwZGF0ZVNhbXBsZScsb3BlcmF0aW9uKTsKICAgIGlmKHJlc3VsdC5pdGVtKWFjY2Vw',
  'dEl0ZW0ocmVzdWx0Lml0ZW0sJ+OCteODs+ODl+ODq+OCkui/veWKoOOBl+OBvuOBl+OBnycpOwogICAgZWxzZXsKICAgICAgaXRlbXM9aXRlbXMuZmlsdGVy',
  'KGl0ZW09Pml0ZW0uaWQhPT1yZXN1bHQuaWQpOwogICAgICBkaWRTYXZlKCfjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZfjgb7jgZfjgZ8nKTsKICAgIH0KICB9',
  'KTsKfQphc3luYyBmdW5jdGlvbiBzaG93QWNjZXNzTGlua3MoKXsKICBjb25zdCBhY3RpdmU9a2V5OwogIGNvbnN0IGxpbmtzPWF3YWl0IGNhbGwoJ2FjY2Vz',
  'c0xpbmtzJyk7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nc2V0dGluZ3MnfHxhY3RpdmUhPT1rZXkpcmV0dXJuOwogIGNvbnN0IGZpZWxkPShs',
  'YWJlbCx0b2tlbik9Pic8bGFiZWw+JytsYWJlbCsnPGlucHV0IHR5cGU9InRleHQiIHJlYWRvbmx5IHZhbHVlPSInK2VzYyhMT0dJTl9VUkwrJyNhY2Nlc3M9',
  'Jyt0b2tlbikrJyI+PC9sYWJlbD4nOwogIHNob3coJ+OCouOCr+OCu+OCuVVSTCcsJzxwPuS9v+OBhuS6uuOBruW9ueWJsuOBq+WQiOOBhlVSTOOCkuWFseac',
  'ieOBl+OBpuOBj+OBoOOBleOBhOOAgjwvcD4nK2ZpZWxkKCfnrqHnkIbogIXnlKgnLGxpbmtzLmFkbWluKStmaWVsZCgn55m66YCB5ouF5b2T6ICF55SoJyxs',
  'aW5rcy53b3JrZXIpKTsKICBmb3IoY29uc3QgaW5wdXQgb2YgZGlhbG9nLnF1ZXJ5U2VsZWN0b3JBbGwoJ2lucHV0JykpaW5wdXQuYWRkRXZlbnRMaXN0ZW5l',
  'cignZm9jdXMnLCgpPT5pbnB1dC5zZWxlY3QoKSk7Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4g',
  'JzxidXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdzLScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFi',
  'ZWwrJzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBkYXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBj',
  'b25zdCBiYXNlPXByZWZlcmVuY2VzOwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1s',
  'aXN0W2luZGV4XTsKICBjb25zdCBsYWJlbD17cGxhY2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vj',
  'g7zjg6snfVtrZXldOwogIGNvbnN0IGZpZWxkPWtleT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0',
  'KT0+Y29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93bicpewogICAg',
  'Y29uc3QgdGFyZ2V0PWluZGV4KyhhY3Rpb249PT0nc2V0dGluZ3MtdXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5sZW5ndGh8fCFl',
  'bnRyeSlyZXR1cm47CiAgICBjb25zdCBzb3J0ZWQ9Wy4uLmxpc3RdOwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0ZWRbdGFyZ2V0',
  'XSxzb3J0ZWRbaW5kZXhdXTsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7QnKTsKICB9CiAg',
  'aWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1l',
  'dGhvZDplbnRyeTsKICAgIGNvbnN0IGNoYW5nZXM9e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMn',
  'KWNoYW5nZXMucm91dGVzPWJhc2Uucm91dGVzLmZpbHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlvbihsYWJlbCsn',
  '44KS5YmK6ZmkJywnPHA+Jytlc2ModGl0bGUpKyc8L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL44KJ5aSW44GX',
  '44G+44GZ44CC55m76Yyy5riI44G/44Gu5L6d6aC844Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOC',
  'iycsKCk9PnBlcnNpc3QoY2hhbmdlcyxsYWJlbCsn44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJlcGxhY2U9dmFs',
  'dWU9PmluZGV4PDA/Wy4uLmxpc3QsdmFsdWVdOmxpc3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRlcycpewogICAg',
  'aWYoIXByZWZlcmVuY2VzLnBsYWNlcy5sZW5ndGh8fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m66YCB5aC05omA',
  '44Go55m66YCB5pa55rOV44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0RmxvdyhwcmVm',
  'ZXJlbmNlcy5wbGFjZXNbMF0pOwogICAgY29uc3QgZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5zdG9yZSxwcmVm',
  'ZXJlbmNlcy5wbGFjZXNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAgICBzaG93KGVu',
  'dHJ5PyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOifnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnLCc8Zm9ybT4nK2ZpZWxkcysnPGxhYmVsPlFS55m76Yyy',
  '5ouF5b2TPHNlbGVjdCBuYW1lPSJxckJ5Ij4nK29wdGlvbnMoT2JqZWN0LmVudHJpZXMocXJSb2xlcyksY3VycmVudC5xckJ5KSsnPC9zZWxlY3Q+PC9sYWJl',
  'bD48bGFiZWw+44K544OG44O844K/44K544Gu6YCy44G/5pa5PHNlbGVjdCBuYW1lPSJwYWNrIj4nK29wdGlvbnMoW1sneWVzJywn5qKx5YyF5b6F44GhIOKG',
  'kiDmorHljIXmuIjjgb8g4oaSIOeZuumAgea4iOOBvyddLFsnbm8nLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOBvyddLFsnc2tpcCcsJ+aiseWMheW+',
  'heOBoSDihpIg55m66YCB5riI44G/77yI55m66YCB6YCa55+l5LiN6KaB77yJJ11dLGN1cnJlbnQuc2tpcE5vdGlmaWNhdGlvbj8nc2tpcCc6Y3VycmVudC5w',
  'YWNrPyd5ZXMnOidubycpKyc8L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0',
  'b24+PC9mb3JtPicpOwogICAgaGFuZGxlRm9ybShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZv',
  'cm0pKTsKICAgICAgaWYobGlzdC5zb21lKChyLGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhv',
  'ZCkpdGhyb3cgRXJyb3IoJ+OBk+OBrue1hOOBv+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25z',
  'dCByb3V0ZT17Li4udmFsdWVzLHBhY2s6dmFsdWVzLnBhY2s9PT0neWVzJywuLi4odmFsdWVzLnBhY2s9PT0nc2tpcCc/e3NraXBOb3RpZmljYXRpb246dHJ1',
  'ZX06e30pfTsKICAgICAgcmV0dXJuIHBlcnNpc3Qoe3JvdXRlczpyZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0',
  'ZS5zdG9yZSsnIMK3ICcrcm91dGUubWV0aG9kKTsKICAgIH0pOwogICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS',
  '6L+95YqgJyksJzxmb3JtPjxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVu',
  'Z3RoPSIxMDAiPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAg',
  'aGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB2YWx1ZT1mb3JtLmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5z',
  'b21lKCh2LGkpPT5pIT09aW5kZXgmJnY9PT12YWx1ZSkpdGhyb3cgRXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOB',
  'hOOAgicpOwogICAgY29uc3Qgcm91dGVzPWVudHJ5P2Jhc2Uucm91dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIp',
  'OmJhc2Uucm91dGVzOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFiZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1',
  'ZSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29uc3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91',
  'bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0',
  'ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5hbWUpLmluY2x1ZGVzKHNlYXJjaCkpCiAgICAuc29ydCgoYSxiKT0+TnVtYmVyKCEh',
  'Yi5zYW1wbGUpLU51bWJlcighIWEuc2FtcGxlKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxl',
  'bmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCku',
  'am9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoog',
  'JHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBj',
  'bGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5j',
  'dGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5n',
  'Ij48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJy',
  'b3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBg',
  'PHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRz',
  'KGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVj',
  'dCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIg',
  'dmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCdd',
  'LmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZlcmVu',
  'Y2VzLnBsYWNlcy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNvbmZp',
  'Z3VyZWRNZXRob2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRob2RzLmZpbHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0',
  'ZS5zdG9yZT09PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRob2QpKTsKZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0IHg9',
  'aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB',
  '44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVkUGxh',
  'Y2VzKCksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3coaXRl',
  'bT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS',
  '6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJh',
  'ZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWT',
  'gUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZv',
  'cm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKHgucGxhdGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9y',
  'ZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywn',
  'bWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfllYbl',
  'k4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5s',
  'b2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0',
  'ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9s',
  'YWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFj',
  'ZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2Rd',
  'Jyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0',
  'ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25z',
  'dCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVu',
  'dD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+',
  'ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNob2lj',
  'ZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNvbnN0',
  'IHNlbGVjdGVkPWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0aG9k',
  'OnVuZGVmaW5lZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7CiAg',
  'ICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0',
  'ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1',
  'ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4u',
  'bmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7',
  'dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRo',
  'b2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAg',
  'Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHj',
  'g6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307',
  'CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOB',
  'n+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZh',
  'bHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFu',
  'Z2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsu',
  'Li52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQp',
  'ewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291',
  'cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d',
  '6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwog',
  'ICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRl',
  'bSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8n',
  'LCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpm',
  'dW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlz',
  'dGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qg',
  'c3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVl',
  'cnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25z',
  'dCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVl',
  'cnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsKICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3Vi',
  'bWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUs',
  'cmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVq',
  'ZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9',
  'CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5',
  'bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2',
  'aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3Rv',
  'cmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAogIHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifkv53n',
  'rqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or44O7',
  '44K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcnLHJv',
  'dXRlczon55m66YCB44Or44O844Or5LiA6KanJyxxcjonUVLnlLvlg48nfTsKZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7',
  'CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2',
  'YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUpCiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdz09PSdvYmplY3QnP3Jv',
  'dy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpOnJvdykuam9pbign44CBJykKICAg',
  'IDpTdHJpbmcodmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1MPSc8aDM+5Yil44Gu56uv5pyr44Gn5pu05paw44GV44KM44G+44GX44GfPC9oMz48cD7poIXn',
  'm67jgZTjgajjgavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+JwogICAgK2ZpZWxkcy5tYXAoZmllbGQ9Pic8bGFiZWw+Jytm',
  'aWVsZExhYmVsc1tmaWVsZF0KICAgICAgKyc8c2VsZWN0PjxvcHRpb24gdmFsdWU9ImxhdGVzdCI+5pyA5paw44KS5q6L44GZPC9vcHRpb24+PG9wdGlvbiB2',
  'YWx1ZT0ibWluZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55SoPC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJlbD4nCiAgICAgICsoZmllbGQ9PT0ncm91dGUnPyc8',
  'cCBjbGFzcz0ic3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vjg7zjg6vjgpLpgannlKjjgZnjgovjgajmorHljIXlvoXjgaHjgavmiLvjgorjgIHnmbvpjLLm',
  'uIjjgb9RUuOBr+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4nCiAgICAgICAgOmZpZWxkPT09J3FyJz8nPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw44GuUVLn',
  'lLvlg4/jgajjgIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7jganjgaHjgonjgpLmrovjgZnjgYvpgbjmip7jgZfjgb7jgZnjgII8L3A+JwogICAgICAgIDon',
  'PHAgY2xhc3M9InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVzY3JpYmUobGF0ZXN0W2ZpZWxkXSkpKyc8YnI+6Ieq5YiG77yaJytlc2MoZGVzY3JpYmUobWlu',
  'ZVtmaWVsZF0pKSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJidXR0b24iPumBuOaKnuOCkumBqeeUqDwv',
  'YnV0dG9uPic7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLmJlZm9yZShzZWN0aW9uKTsKICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ3NlbGVj',
  'dCcpLmZvY3VzKCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJlc29sdmU9PnsKICAgIGNvbnN0IGRpc21pc3NlZD0oKT0+e3NlY3Rpb24ucmVtb3ZlKCk7cmVz',
  'b2x2ZShudWxsKTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQse29uY2U6dHJ1ZX0pOwogICAgc2VjdGlvbi5xdWVy',
  'eVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAgICAgIGNvbnN0IGNob2ljZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5zZWN0aW9uLnF1ZXJ5',
  'U2VsZWN0b3JBbGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxpbmRleCk9PltmaWVsZHNbaW5kZXhdLHNlbGVjdC52YWx1ZV0pKTsKICAgICAgZGlhbG9nLnJl',
  'bW92ZUV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQpOwogICAgICBzZWN0aW9uLnJlbW92ZSgpOwogICAgICByZXNvbHZlKGNob2ljZXMpOwogICAg',
  'fTsKICB9KTsKfQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNlLHZhbHVlcyk9Pk9iamVjdC5mcm9tRW50cmllcyhPYmplY3QuZW50cmllcyh2YWx1ZXMpLmZp',
  'bHRlcigoW2ZpZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5KGJhc2VbZmllbGRdPz8nJykhPT1KU09OLnN0cmluZ2lmeSh2YWx1ZT8/JycpKSk7CmFzeW5j',
  'IGZ1bmN0aW9uIGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhiYXNlLGNoYW5nZXMpOwogIGF3YWl0IHVw',
  'ZGF0aW5nKGFzeW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5rZXlzKHBhdGNoKS5tYXAoZmllbGQ9PltmaWVsZCxi',
  'YXNlW2ZpZWxkXV0pKTsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScsc2V0dGluZ3NW',
  'ZXJzaW9uLHBhdGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIHNldHRpbmdzVmVyc2lvbj1yZXNwb25zZS52ZXJz',
  'aW9uOwogICAgICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJlbmNlcywuLi5yZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygpLHRleHR9LC4u',
  'LnByZWZlcmVuY2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUoT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD90ZXh0OifmnIDmlrDjga7oqK3lrprjgpLkv53m',
  'jIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgaWYoIWRpYWxvZy5vcGVuKXNob3coJ+ioreWumuOBruertuWQiOOCkuin',
  'o+axuicsJycpOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhyZXNwb25zZS5jb25mbGljdHMscmVzcG9uc2Uuc2V0dGluZ3Ms',
  'cGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiByZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGlm',
  'KGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLnNldHRpbmdzW2Zp',
  'ZWxkXTsKICAgICAgfQogICAgfQogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNhdmVFZGl0KGl0ZW0sdmFsdWVzKXsKICBjb25zdCB7ZmxvdywuLi5lZGl0YWJs',
  'ZX09dmFsdWVzOwogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoaXRlbSxlZGl0YWJsZSk7CiAgbGV0IGJlZm9yZT17Li4uaXRlbX07CiAgYXdhaXQgdXBk',
  'YXRpbmcoYXN5bmMoKT0+ewogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNp',
  'b24se2lkOml0ZW0uaWQscGF0Y2h9LCdlZGl0JyxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBhY2NlcHRJdGVtKHJl',
  'c3BvbnNlLE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/J+eZuumAgeS+nemgvOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+acgOaWsOOBruWGheWuueOCkuS/',
  'neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBjb25zdCBmaWVsZHM9cmVzcG9uc2UuY29uZmxpY3RzLmluY2x1ZGVz',
  'KCdyb3V0ZScpP3Jlc3BvbnNlLmNvbmZsaWN0cy5maWx0ZXIoZmllbGQ9PmZpZWxkIT09J3N0b3JlJyYmZmllbGQhPT0nbWV0aG9kJyk6cmVzcG9uc2UuY29u',
  'ZmxpY3RzOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhmaWVsZHMscmVzcG9uc2UuaXRlbSxwYXRjaCk7CiAgICAgIGlmKCFj',
  'aG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIGZpZWxkcyl7CiAgICAgICAgaWYoZmllbGQ9PT0ncm91dGUnKXsKICAgICAgICAgIGlm',
  'KGNob2ljZXMucm91dGU9PT0nbGF0ZXN0Jyl7ZGVsZXRlIHBhdGNoLnN0b3JlO2RlbGV0ZSBwYXRjaC5tZXRob2Q7fQogICAgICAgICAgZWxzZSB7cGF0Y2gu',
  'c3RvcmU9ZWRpdGFibGUuc3RvcmU7cGF0Y2gubWV0aG9kPWVkaXRhYmxlLm1ldGhvZDt9CiAgICAgICAgICBmb3IoY29uc3QgbmFtZSBvZiBbJ3N0b3JlJywn',
  'bWV0aG9kJywnc3RhdGUnLCdzdGF0ZVJldmlzaW9uJywncXJSZXZpc2lvbiddKWJlZm9yZVtuYW1lXT1yZXNwb25zZS5pdGVtW25hbWVdOwogICAgICAgIH1l',
  'bHNlewogICAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgICAgYmVmb3JlW2ZpZWxkXT1y',
  'ZXNwb25zZS5pdGVtW2ZpZWxkXTsKICAgICAgICB9CiAgICAgIH0KICAgIH0KICB9KTsKfQpmdW5jdGlvbiBhY2NlcHRJdGVtKGl0ZW0sdGV4dCl7CiAgaXRl',
  'bXM9W2l0ZW0sLi4uaXRlbXMuZmlsdGVyKGk9PmkuaWQhPT1pdGVtLmlkKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgZGlkU2F2ZSh0',
  'ZXh0KTsKfQphc3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0LG9wZXJhdGlvbj0ndHJhbnNpdGlvbicsYmVmb3JlKXsKICBpZihvcGVyYXRpb249PT0ndHJh',
  'bnNpdGlvbid8fG9wZXJhdGlvbj09PSd1bmRvJyl7CiAgICB0cnl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgICBjb25zdCBzYXZl',
  'ZD1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHN0YXRlOml0ZW0uc3RhdGV9LG9wZXJhdGlvbixiZWZvcmUpOwog',
  'ICAgICAgIGlmKCFmaWx0ZXJzW2ZpbHRlcl1bMV0oc2F2ZWQpKWZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzpzYXZlZC5zdGF0ZT09PSd3YWl0aW5nJz8n',
  'b3Blbic6c2F2ZWQuc3RhdGU7CiAgICAgICAgYWNjZXB0SXRlbShzYXZlZCx0ZXh0KTsKICAgICAgfSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihl',
  'cnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzjgZfnm7TjgZfjgabjgY/jgaDjgZXjgYQnKSl7CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNs',
  'b3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVlKTsKICAgICAgfQogICAgICB0aHJvdyBlcnJvcjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhh',
  'c3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5j',
  'dGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9cm9sZT09PSdhZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3Qg',
  'dGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUsaXRlbS5zdG9yZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8',
  'micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhE',
  'OVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4oJ1xuJyk7CiAgY29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2Vu',
  'Y29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F44Gn5YWx5pyJJywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOB',
  'hOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRleHRhcmVhIHJvd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFi',
  'ZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNoYXJlLWxpbmsiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhy',
  'ZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+JytidG4oJ2NvcHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBj',
  'b25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4dGFyZWEnKTsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGlu',
  'ZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMoKT0+ewogICAgZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9j',
  'dW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZpZ2F0b3IuY2xpcGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU',
  '44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/m',
  'lofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafjgrPjg5Tjg7zjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25m',
  'aXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7CiAgc2hvdyh0aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJz',
  'dWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9h',
  'ZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dvcmtlcic/J+euoeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF',
  '44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0ZW0pfTxmb3JtPjxsYWJlbD5RUueUu+WDj++8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOB',
  'vuOBp++8iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFnZSIgYWNjZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48',
  'L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhh',
  'bmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmlsZT1mb3JtLmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdl',
  'L3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMoZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C',
  '5Lul5LiL44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQg',
  'Y3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3NlKCk7fQogICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OB',
  'p+OBl+OBn+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAg',
  'Y29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsK',
  'ICAgICAgICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0cmluZyhyZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25l',
  'cnJvcj0oKT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRB',
  'c0RhdGFVUkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBsZXQgYmVmb3JlPWl0ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3VsdD1h',
  'd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZlcnNpb24sZmlsZS50eXBlLGJhc2U2NCxiZWZvcmUpOwogICAgICAgIGlmKCFyZXN1bHQuY29u',
  'ZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53lrZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9',
  'YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7fSk7CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2lj',
  'ZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn5pyA5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47',
  'fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVzdWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmFz',
  'eW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZuumAgeeUqFFS44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7n',
  'lLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAgY29uc3QgaGVhZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwog',
  'IHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclJlYWQnLGl0ZW0uaWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5l',
  'Y3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBF',
  'cnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK44G+44Gb44KT44CCJyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgn',
  'aW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+ODvOODiSc7CiAgICBpbWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1',
  'bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAg',
  'ICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVy',
  'eVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVu',
  'dD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRF',
  'dmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2aW5nKWV2ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBw',
  'YWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norro',
  'qo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3RpZnk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OB',
  'q+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZuumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiydd',
  'Cn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAgY29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAg',
  'aWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBuYW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+',
  'aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8uZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0',
  'LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlTZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30K',
  'ICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVyQ2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVy',
  'PWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAgZm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9u',
  'PXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTty',
  'ZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0dGluZ3MtJykpe2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5h',
  'bWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vzc0xpbmtzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3NhbXBsZS1hZGQnKXthd2FpdCB1cGRh',
  'dGVTYW1wbGVEYXRhKCdhZGQnKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxlLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign44K144Oz44OX44Or',
  '44KS5YmK6ZmkJywnPHA+44K144Oz44OX44Or44Gu5L6d6aC844Go5bGl5q2044KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+OCteODs+ODl+ODq+OCkuWJ',
  'iumZpOOBmeOCiycsKCk9PnVwZGF0ZVNhbXBsZURhdGEoJ2RlbGV0ZScpKTsKICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0',
  'dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYod29ya2VyUHJldmlldygpJiZuYW1lIT09J3FyJylyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRp',
  'dChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShpdGVt',
  'KTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndXBsb2FkJyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09',
  'J3VuZG8nKXsKICAgIGNvbnN0IHByZXZpb3VzPXVuZG9UYXJnZXQoaXRlbSk7CiAgICBpZihwcmV2aW91cyljb25maXJtQWN0aW9uKCfnirbmhYvjgpLmiLvj',
  'gZknLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOAjCR7c3RhdGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn54q25oWL44KS5oi744GZ',
  'JywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3VzfSwn54q25oWL44KS5oi744GX44G+44GX44GfJywndW5kbycsaXRlbSkpOwogICAgcmV0dXJuOwog',
  'IH0KICBpZihuYW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/j',
  'gpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihu',
  'YW1lPT09J3BhY2snKXthd2FpdCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sJ+aiseWMhea4iOOBv+OBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0',
  'ZW0pO3JldHVybjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/',
  '44Gn44GZ44GL77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvv',
  'vJ8nOifjgZPjga7llYblk4Hjga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K7',
  '44Or44GX44G+44GZ44GL77yfJzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5w',
  'dXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVzW25leHRdfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBzaGVs',
  'bD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0dXMn',
  'KTsKZnVuY3Rpb24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAg',
  'c2V0dGluZ3NWZXJzaW9uPXJlc3VsdC52ZXJzaW9uOwogIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVz',
  'dWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nPz9bXX07Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZp',
  'bmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsK',
  'ICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYm',
  'YWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAgICAgIHJlc3VsdC5pdGVtcy5zb3J0',
  'KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1zKSE9PUpTT04uc3RyaW5naWZ5KHJl',
  'c3VsdC5pdGVtcyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNPTi5zdHJpbmdpZnkocHJlZmVyZW5j',
  'ZXMubG9nKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAgICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICAgIGlm',
  'KHVwZGF0ZSYmZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsKICAgICAgZWxzZSBpZih1cGRhdGUmJnJvbGUhPT0nc2V0',
  'dGluZ3MnKXJlbmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAg',
  'fQogIH1jYXRjaChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ/jgafjgY3jgb7jgZvjgpPjgafjgZfjgZ/jgILlho3o',
  'qabooYzjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNzPWZhbHNlO30KICBpZihtYW51YWwpZmxhc2goc3luY1N0',
  'YXR1cy50ZXh0Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9W107CiAgc2Vzc2lvblN0b3JhZ2Uu',
  'cmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTsKICB0cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9CiAg',
  'aWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2Vs',
  'ZWN0b3IoJ25hdicpLmhpZGRlbj10cnVlOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlOwogIHRyeXsKICAgIGNvbnN0IHJl',
  'c3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgYWNjb3VudD1yZXN1bHQucm9sZTtyb2xlPWFjY291bnQ7ZmlsdGVyPSdhbGwnOwogICAgcXVlcnk9',
  'Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vzc2lvblN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9S',
  'QUdFLGtleSk7CiAgICB0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpO31jYXRjaChlcnJvcil7fQogICAgc2hlbGwuaGlkZGVu',
  'PWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2Rh',
  'dGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVuZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgICByZXR1cm4gdHJ1ZTsKICB9Y2F0Y2goZXJyb3Ipewog',
  'ICAgc2lnbk91dCgpOwogICAgcmV0dXJuIGZhbHNlOwogIH0KfQpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9nb3V0JykuYWRkRXZlbnRMaXN0ZW5lcign',
  'Y2xpY2snLCgpPT57aWYoIXNhdmluZylzaWduT3V0KCk7fSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRkRXZlbnRMaXN0ZW5lcignY2xp',
  'Y2snLCgpPT5zeW5jKHRydWUpKTsKcm9sZXMuZm9yRWFjaChuYW1lPT5kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKS5hZGRFdmVudExpc3RlbmVy',
  'KCdjbGljaycsKCk9PnsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9sZT1uYW1lO2ZpbHRlcj0nYWxs',
  'JztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2',
  'ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50',
  'TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7',
  'cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7',
  'ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24g',
  'b3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2',
  'ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2Nv',
  'dW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVy',
  'cm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQo',
  'ZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3BheWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNN',
  'YW51YWw9YXNzaWdubWVudD09PW51bGw7CiAgY29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxd',
  'KSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Y29uZmlndXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumAgeWgtOaJgOOCkumB',
  'uOaKniddLC4uLnJvdXRlU3RvcmVzLm1hcCh2PT5bdix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVsdD0obnVtYmVyLGlu',
  'ZGV4KT0+YXNzaWdubWVudD8uW251bWJlci0xXT8uW2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQu',
  'cGFyY2VsQ291bnR9LChfLGluZGV4KT0+ewogICAgY29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsKICAgIGNvbnN0IHF1',
  'YW50aXRpZXM9cGF5bG9hZC5pdGVtcy5tYXAoKGl0ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSksIGxhYmVsPWVzYyhp',
  'dGVtLmxhYmVsKyfvvIjlhagnK2l0ZW0ucXVhbnRpdHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7CiAgICAgIHJldHVy',
  'biBpc01hbnVhbD8nPGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWluPSIwIiBtYXg9Iicr',
  'aXRlbS5xdWFudGl0eSsnIiBzdGVwPSIxIiB2YWx1ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4nK2xhYmVsKycgw5cg',
  'Jyt2YWx1ZSsnPC9saT4nOwogICAgfSkuam9pbignJyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcgJytlc2Moc3RhdGVz',
  'W3JlY29yZC5zdGF0ZV0/P3JlY29yZC5zdGF0ZSkrJzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9InBh',
  'cmNlbCIgdmFsdWU9IicrbnVtYmVyKyciIGNoZWNrZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8ZmllbGRzZXQ+PGxl',
  'Z2VuZD7ojbfniakgJytudW1iZXIrJyDCtyAnK2VzYyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicrc3RhdHVzKwogICAg',
  'ICAoY2hhbmdlZD8nJzppc01hbnVhbD9xdWFudGl0aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQmJiFyZWNvcmQ/Jzxs',
  'YWJlbD7ku6PooajlhpnnnJ88c2VsZWN0IG5hbWU9InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmllbGRzZXQ+JzsKICB9',
  'KS5qb2luKCcnKTsKICBjb25zdCByb3V0ZUZpZWxkcz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUiIHJlcXVpcmVkPicr',
  'cm91dGVzKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWlyZWQ+PC9zZWxlY3Q+',
  'PC9sYWJlbD4nK2Zvcm1GaWVsZHMoW1sn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQucGF0dGVybk5hbWVd',
  'XSk7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxidXR0b24g',
  'Y2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJuaW5nPWNo',
  'YW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC5pei5a2Y',
  '5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29uc3QgYWxs',
  'U2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu6I2354mp',
  '44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye66I2355Wq',
  '5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUiPkFydGVy',
  'eeOBrueZuumAgeaDheWgse+8micrZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbignIMK3ICcp',
  'KSsnPC9wPicrd2FybmluZythbGxTYXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1cm47CiAg',
  'Y29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9Zm9ybS5l',
  'bGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFy',
  'Y2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFsdWUpKSk7',
  'CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSkubWFwKHZhbHVlPT5b',
  'dmFsdWUsdmFsdWVdKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2VzXSxwbGFj',
  'ZS52YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9kLnZhbHVl',
  'PWNob2ljZXNbMF1bMF07CiAgfTsKICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3JpZC5mb3JF',
  'YWNoKChyb3csaW5kZXgpPT57CiAgICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFzZWxlY3Qp',
  'cmV0dXJuOwogICAgICBjb25zdCBwaG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRlbS5waG90',
  'b1VybD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJsPT09c2Vs',
  'ZWN0LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ55yf44Gq',
  '44GXJ10sLi4ucGhvdG9zXSxjaG9zZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwog',
  'IGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRlUGhvdG9z',
  'KCk7fSk7CiAgdXBkYXRlTWV0aG9kcygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVtYmVycz1b',
  'Li4ubmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20oe2xlbmd0',
  'aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1cGRhdGlu',
  'Zyhhc3luYygpPT57CiAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50OnF1YW50',
  'aXRpZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0dGVybk5hbWUudmFs',
  'dWUudHJpbSgpLHBob3Rvc30pOwogICAgICBjb25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAg',
  'ICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVkLC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5i',
  'LmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJl',
  'c3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ544Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OB',
  'nyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJh',
  'Z21lbnQpOwogICAgICBpZihhZnRlci5leGlzdGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29v',
  'Z2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7',
  'CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBv',
  'cnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBv',
  'cnQuZnJhZ21lbnQpO3JldHVybjt9CiAgY29uc3QgZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsKICBkcmFmdC5sb2Fk',
  'aW5nPXRydWU7CiAgdHJ5ewogICAgY29uc3Qgc3VnZ2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFmdC5zdG9yZSxtZXRo',
  'b2Q6ZHJhZnQubWV0aG9kLHBhdHRlcm5OYW1lOmRyYWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQmJmFjY291bnQ9PT0n',
  'YWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVy',
  'cm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2RyYWZ0LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewogIGlmKHZhbHVlPy5z',
  'dGFydHNXaXRoKCdhcnRlcnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5s',
  'ZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBk',
  'YXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRh',
  'LnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3Vy',
  'Y2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3j',
  'gb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8',
  'dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2Uo',
  'J2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5j',
  'b2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn',
  '44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZhbHVlPT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAg',
  'cGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJZDpkYXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0',
  'YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGludChkYXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBh',
  'dHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3l',
  'majnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwu',
  'Z2V0TG9jYXRpb24oYXN5bmMgKHtoYXNofSk9PnsKICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9rZW49aGFzaC5zbGlj',
  'ZSgnYWNjZXNzPScubGVuZ3RoKTsKICAgIGlmKC9eW2EtejAtOV17NDB9JC8udGVzdCh0b2tlbikmJmF3YWl0IHNpZ25Jbih0b2tlbikpZ29vZ2xlLnNjcmlw',
  'dC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICBlbHNlIGZsYXNoKCfjgqLjgq/jgrvjgrlVUkzjgYznhKHlirnjgafjgZnjgIInKTsKICAgIHJl',
  'dHVybjsKICB9CiAgcmVhZEltcG9ydChoYXNoKTsKICBsZXQgc2F2ZWRLZXk9c2Vzc2lvblN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTsKICBpZigh',
  'c2F2ZWRLZXkpe3RyeXtzYXZlZEtleT1sb2NhbFN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe319CiAgaWYoc2F2ZWRLZXkp',
  'YXdhaXQgc2lnbkluKHNhdmVkS2V5KTsKfSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50',
  'LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48',
  'L2h0bWw+Cg=='
].join('');
