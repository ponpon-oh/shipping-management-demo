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
  'P3N0YXRlc1tlbnRyeS5mcm9tXSsnIOKGkiAnOicnKStzdGF0ZXNbZW50cnkudG9dOwogIGNvbnN0IHVuZG89dW5kb1RhcmdldChpdGVtKSYmIXdvcmtlclBy',
  'ZXZpZXcoKT9idG4oJ3VuZG8nLCfnm7TliY3jga7mk43kvZzjgpLmiLvjgZknKTonJzsKICByZXR1cm4gJzxkZXRhaWxzIGNsYXNzPSJzdWJ0bGUgc3RhdHVz',
  'LWhpc3RvcnkiPjxzdW1tYXJ5PueZuumAgeWxpeattCAnK2xvZ3MubGVuZ3RoKyfku7Y8L3N1bW1hcnk+JysKICAgIChsb2dzLmxlbmd0aD8nPG9sPicrbG9n',
  'cy5tYXAoZW50cnk9Pic8bGk+Jytlc2MoZm9ybWF0KGVudHJ5KSkrJzwvbGk+Jykuam9pbignJykrJzwvb2w+JzonPHA+55m66YCB5bGl5q2044Gv44GC44KK',
  '44G+44Gb44KTPC9wPicpK3VuZG8rJzwvZGV0YWlscz4nOwp9CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OC',
  's+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5Hj',
  'grHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1p',
  'bmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVs',
  'dEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9u',
  'IGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5p',
  'bmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7',
  'CiAgaWYoIWl0ZW0uc2FtcGxlJiYoKHJvbGU9PT0nYWRtaW4nJiZpc09wZW4oaXRlbSkpfHwocm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J2RvbmUn',
  'JiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pKSkgYWN0aW9ucy5wdXNoKGJ0bignbGluZScsJ0xJTkXjgaflhbHmnIknKSk7CiAgaWYoaXRlbS5xciYm',
  'KHJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpKSBhY3Rpb25zLnB1c2goYnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xl',
  'PT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8ncHJpbWFyeSc6JycpKTsKICBpZihyb2xlPT09J3dvcmtlcicpewogICAgaWYoaXRlbS5zdGF0',
  'ZT09PSd3YWl0aW5nJyYmaXRlbS5mbG93LnBhY2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogICAgaWYo',
  'aXRlbS5zdGF0ZT09PSdwYWNrZWQnfHwoIWl0ZW0uZmxvdy5wYWNrJiZpc09wZW4oaXRlbSkpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0',
  'dG9uIGRpc2FibGVkPueZuumAgeWujOS6hu+8iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8n',
  'JzoncHJpbWFyeScpKTsKICB9ZWxzZSBpZihpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicp',
  'KTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nZG9uZScmJiFpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m6',
  '6YCB6YCa55+l5riI44G/44Gr44GZ44KLJywncHJpbWFyeScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt',
  '44Oj44Oz44K744OrJywnZGFuZ2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz13b3JrZXJQcmV2aWV3KCk/YWN0aW9ucy5tYXAoaHRtbD0+aHRtbC5pbmNs',
  'dWRlcygnZGF0YS1hY3Rpb249InFyIicpP2h0bWw6aHRtbC5yZXBsYWNlKCc8YnV0dG9uJywnPGJ1dHRvbiBkaXNhYmxlZCcpKTphY3Rpb25zOwogIHJldHVy',
  'biBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0u',
  'c3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRlXX08L3NwYW4+PHNwYW4gY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAg',
  'JHtpdGVtLnN0YXRlPT09J2RvbmUnJiZpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbj8nPHAgY2xhc3M9InN1YnRsZSI+55m66YCB6YCa55+l5LiN6KaBPC9w',
  'Pic6Jyd9JHtzdGF0dXNMb2coaXRlbSl9CiAgJHtpdGVtLmV4dGVybmFsPy5zb3VyY2U9PT0nYXJ0ZXJ5Jz9gPHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7',
  'ZXNjKGl0ZW0uZXh0ZXJuYWwuc291cmNlT3JkZXJJZCl9IMK3IOiNt+eJqSAke2VzYyhpdGVtLmV4dGVybmFsLnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+',
  'JHtlc2MoaXRlbS5uYW1lKX0ke2l0ZW0uc2FtcGxlPycgPHNwYW4gY2xhc3M9ImJhZGdlIj7jgrXjg7Pjg5fjg6s8L3NwYW4+JzonJ308L2gyPiR7c2FmZVVy',
  'bChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX0iIHRhcmdldD0iX2JsYW5r',
  'IiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48L3A+YDoiIn08ZGl2PiR7ZXNjKGl0ZW0uc3Rv',
  'cmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLnBsYXRmb3JtKX0ke2l0ZW0ubG9jYXRpb24g',
  'PyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVtLnBhdHRlcm5OYW1lID8gYDxkaXYgY2xhc3M9',
  'InN1YnRsZSI+6YCB5paZ44OR44K/44O844OzICR7ZXNjKGl0ZW0ucGF0dGVybk5hbWUpfTwvZGl2PmAgOiAnJ30ke2l0ZW0uaW5zdHJ1Y3Rpb25zID8gYDxw',
  'IGNsYXNzPSJpbnN0cnVjdGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08L3A+YCA6ICcnfTxkaXYgY2xhc3M9ImJhZGdlcyI+JHtiYWRnZXMoaXRl',
  'bSl9PC9kaXY+PGRpdiBjbGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcnKX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5jdGlvbiB2aXNpYmxlSXRl',
  'bXMoKXtyZXR1cm4gaXRlbXM7fQpmdW5jdGlvbiByZW5kZXIoKXsKICBmb3IoY29uc3QgbmFtZSBvZiByb2xlcyl7CiAgICBjb25zdCB0YWI9ZG9jdW1lbnQu',
  'cXVlcnlTZWxlY3RvcignIycrbmFtZSk7CiAgICB0YWIuaGlkZGVuPWFjY291bnQhPT0nYWRtaW4nOwogICAgdGFiLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVz',
  'c2VkJyxTdHJpbmcocm9sZT09PW5hbWUpKTsKICB9CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FjdG9yJykudGV4dENvbnRlbnQ9d29ya2VyUHJldmll',
  'dygpPyfnmbrpgIHmi4XlvZPogIXjg5Pjg6Xjg7zvvIjplrLopqfjga7jgb/vvIknOmFjY291bnQ9PT0nYWRtaW4nPyfnrqHnkIbogIUnOifnmbrpgIHmi4Xl',
  'vZPogIUnOwogIGlmKHJvbGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygpO3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSByb2xlPT09J2Fk',
  'bWluJz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRpb24nXTpbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJ107CiAgY29uc3Qg',
  'ZmlsdGVyS2V5cyA9IFsnYWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlmaWVkJywnY2FuY2VsbGVkJ107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2',
  'IGNsYXNzPSJoZWFkaW5nIj48aDE+JHtyb2xlPT09J2FkbWluJz8n55m66YCB566h55CGJzon55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdh',
  'ZG1pbic/YnRuKCdhZGQnLCfvvIsg55m66YCB5L6d6aC844KS6L+95YqgJywncHJpbWFyeScpOicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2Nv',
  'dW50ZXJLZXlzLm1hcChrZXk9PmA8YnV0dG9uIGRhdGEtYWN0aW9uPSJzdGF0IiBkYXRhLWZpbHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVy',
  'PT09a2V5fSI+JHtmaWx0ZXJzW2tleV1bMF19PHN0cm9uZz4ke3Zpc2libGVJdGVtcygpLmZpbHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0',
  'cm9uZz48L2J1dHRvbj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJwbGFjZXMiIHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgi',
  'PiR7W1snJywn5YWo55m66YCB5YWIJ10sLi4uWy4uLm5ldyBTZXQoWy4uLnByZWZlcmVuY2VzLnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0u',
  'bWFwKHY9Plt2LHZdKV0ubWFwKChbdmFsdWUsbGFiZWxdKT0+JzxidXR0b24gZGF0YS1hY3Rpb249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkr',
  'JyIgYXJpYS1wcmVzc2VkPSInKyhzdG9yZUZpbHRlcj09PXZhbHVlKSsnIj4nK2VzYyhsYWJlbCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxk',
  'aXYgY2xhc3M9ImZpbHRlcnMiPjxpbnB1dCBpZD0ic2VhcmNoIiB0eXBlPSJzZWFyY2giIGFyaWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc',
  '57SiIiBwbGFjZWhvbGRlcj0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHZhbHVlPSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIg',
  'YXJpYS1sYWJlbD0i55m66YCB54q25rOBIj4ke29wdGlvbnMoZmlsdGVyS2V5cy5tYXAoa2V5PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9z',
  'ZWxlY3Q+PC9kaXY+CiAgPHAgaWQ9InJlc3VsdHMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNz',
  'PSJjYXJkcyI+PC9kaXY+PGRpdiBpZD0ibW9yZSIgY2xhc3M9InRvb2xzIj48L2Rpdj4KYDsKICByZW5kZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRlclNl',
  'dHRpbmdzKCl7CiAgY29uc3QgYWN0aW9ucz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93biddLm1hcCgoZGlyZWN0aW9uLGluZGV4KT0+ewogICAgY29uc3Qg',
  'ZGlzYWJsZWQ9aSsoaW5kZXg/MTotMSk8MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2VzW2tleV0ubGVuZ3RoOwogICAgY29uc3QgbmFtZT1sYWJlbCsn',
  '44KSJysoaW5kZXg/J+S4iyc6J+S4iicpKyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249InNldHRp',
  'bmdzLScrZGlyZWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2krJyIgYXJpYS1sYWJlbD0iJytlc2MobmFtZSkrJyIgdGl0bGU9',
  'IicrZXNjKG5hbWUpKyciJysoZGlzYWJsZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/J+KGkyc6J+KGkScpKyc8L2J1dHRvbj4nOwogIH0pLmpvaW4o',
  'JycpK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLGtleSxpLCfliYrpmaQnKTsKICBjb25zdCBu',
  'YW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrcHJlZmVyZW5j',
  'ZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrYWN0aW9ucyhrZXksaSx2YWx1ZSkrJzwvbGk+Jykuam9p',
  'bignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5j',
  'ZXMucm91dGVzLm1hcCgocixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+',
  'UVLvvJonK3FyUm9sZXNbci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrYWN0aW9ucygncm91dGVzJyxpLHIuc3RvcmUrJ+ODuycrci5t',
  'ZXRob2QpKyc8L2xpPicpLmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChlPT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNjKGRh',
  'dGUuZm9ybWF0KGUuYXQpKSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFwcC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gxPjxk',
  'aXYgY2xhc3M9ImNhcmRzIj4nK25hbWVzKCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48',
  'c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOB',
  'qOOBq1FS55m76Yyy5ouF5b2T44Go6YCy44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+',
  'JytzZXR0aW5nQnV0dG9uKCdlZGl0Jywncm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0i',
  'Y2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxzdW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5Picr',
  'KGxvZ3N8fCc8cD7mk43kvZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5n',
  'cy1yb3V0ZXMiPjxoMj7jgqLjgq/jgrvjgrlVUkw8L2gyPicrYnRuKCdhY2Nlc3MtbGlua3MnLCfjgqLjgq/jgrvjgrlVUkzjgpLooajnpLonKSsnPC9zZWN0',
  'aW9uPic7CiAgYXBwLmluc2VydEFkamFjZW50SFRNTCgnYmVmb3JlZW5kJywnPHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44K1',
  '44Oz44OX44Or44OH44O844K/PC9oMj4nKwogICAgKGl0ZW1zLnNvbWUoaXRlbT0+aXRlbS5zYW1wbGUpP2J0bignc2FtcGxlLWRlbGV0ZScsJ+OCteODs+OD',
  'l+ODq+OCkuWJiumZpCcsJ2RhbmdlcicpOmJ0bignc2FtcGxlLWFkZCcsJ+OCteODs+ODl+ODq+OCkui/veWKoCcpKSsnPC9zZWN0aW9uPicpOwp9CmFzeW5j',
  'IGZ1bmN0aW9uIHVwZGF0ZVNhbXBsZURhdGEob3BlcmF0aW9uKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBjb25zdCByZXN1bHQ9YXdhaXQg',
  'Y2FsbCgndXBkYXRlU2FtcGxlJyxvcGVyYXRpb24pOwogICAgaWYocmVzdWx0Lml0ZW0pYWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn44K144Oz44OX44Or44KS',
  '6L+95Yqg44GX44G+44GX44GfJyk7CiAgICBlbHNlewogICAgICBpdGVtcz1pdGVtcy5maWx0ZXIoaXRlbT0+aXRlbS5pZCE9PXJlc3VsdC5pZCk7CiAgICAg',
  'IGRpZFNhdmUoJ+OCteODs+ODl+ODq+OCkuWJiumZpOOBl+OBvuOBl+OBnycpOwogICAgfQogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5r',
  'cygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlua3M9YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8',
  'cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1cm47CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5w',
  'dXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNjKExPR0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAgc2hvdygn44Ki',
  '44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy44Gr5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQo',
  'J+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfnmbrpgIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBv',
  'ZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlpbnB1dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpm',
  'dW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJyth',
  'Y3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVT',
  'ZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgY29uc3QgaW5k',
  'ZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1iYXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6',
  'J+eZuumAgeWgtOaJgCcsbWV0aG9kczon55m66YCB5pa55rOVJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09',
  'J3BsYWNlcyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlm',
  'KGFjdGlvbj09PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdzZXR0aW5ncy1kb3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlvbj09PSdzZXR0',
  'aW5ncy11cCc/LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFyZ2V0Pj1saXN0Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNvcnRlZD1bLi4u',
  'bGlzdF07CiAgICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFyZ2V0XV09W3NvcnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0dXJuIHBlcnNp',
  'c3Qoe1trZXldOnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mghuOCkuWkieabtCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAg',
  'ICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsnIMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tl',
  'eV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYoa2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVy',
  'KHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48',
  'cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavj',
  'ga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLl',
  'iYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5t',
  'YXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXBy',
  'ZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/j',
  'gaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVs',
  'ZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdt',
  'ZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZ',
  'uumAgeODq+ODvOODq+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRzKyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9u',
  'cyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkpKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/m',
  'lrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5ZXMnLCfmorHljIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10s',
  'WydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/J10sWydza2lwJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrn',
  'n6XkuI3opoHvvIknXV0sY3VycmVudC5za2lwTm90aWZpY2F0aW9uPydza2lwJzpjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+',
  'PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09',
  'PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9Pmkh',
  'PT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP',
  '44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFj',
  'az09PSd5ZXMnLC4uLih2YWx1ZXMucGFjaz09PSdza2lwJz97c2tpcE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91',
  'dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAg',
  'fSk7CiAgICByZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxp',
  'bnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJw',
  'cmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVl',
  'PWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0',
  'aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFz',
  'ZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7',
  'W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVuZGVyQ2FyZHMo',
  'KXsKICBjb25zdCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnkudHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRlcihpdGVtPT5m',
  'aWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVtLmNvZGUrJyAn',
  'K2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2VhcmNoKSkKICAgIC5zb3J0KChhLGIpPT5OdW1iZXIoISFiLnNhbXBsZSktTnVtYmVyKCEhYS5zYW1wbGUpKTsKICBk',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0',
  'b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGltaXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLl',
  'vZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZv',
  'dW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOihqOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcn',
  'Owp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNl',
  'VGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDApOwp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3Bl',
  'biA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwv',
  'aDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNsYXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVu',
  'KSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7cmV0dXJuIGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVt',
  'LmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZvcm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVs',
  'LG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2VzP2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2Vz',
  'Lm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIke25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIk',
  'e25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywnbWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08',
  'L2xhYmVsPmApLmpvaW4oJycpO30KY29uc3QgY29uZmlndXJlZFBsYWNlcz0oKT0+cHJlZmVyZW5jZXMucGxhY2VzLmZpbHRlcihzdG9yZT0+cHJlZmVyZW5j',
  'ZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUpKTsKY29uc3QgY29uZmlndXJlZE1ldGhvZHM9c3RvcmU9PnByZWZlcmVuY2VzLm1l',
  'dGhvZHMuZmlsdGVyKG1ldGhvZD0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUmJnJvdXRlLm1ldGhvZD09PW1l',
  'dGhvZCkpOwpmdW5jdGlvbiBlZGl0KGl0ZW0sZHJhZnQsc3VnZ2VzdGlvbil7CiAgY29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVm',
  'ZXJlbmNlcy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3lrprjgafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXj',
  'gYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLmNvbmZpZ3VyZWRQbGFjZXMoKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVd',
  'OltdKV0pXTsKICBjb25zdCBzdWdnZXN0ZWQ9c3VnZ2VzdGlvbj8uc3RvcmU7CiAgc2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfm',
  'pb3lmajnrqHnkIbjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHkvp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAk',
  'e2RyYWZ0P2A8cD7lh7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJZCl9JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5Ug',
  'Jytlc2MoZHJhZnQubWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMoW1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywn',
  'bmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9wbGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3Jtcywu',
  'Li4oeC5wbGF0Zm9ybT9beC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYh',
  'c3VnZ2VzdGVkP1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+mAgeaWmeODkeOC',
  'v+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1lJyx4LnBhdHRlcm5OYW1lXSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJs',
  'Jyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXci',
  'IGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJPHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVu',
  'Z3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5',
  'cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9y',
  'ZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhvZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0m',
  'JnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9',
  'PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNvbnN0IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3Rl',
  'ZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0r',
  'JyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRo',
  'b2RzKHBsYWNlLnZhbHVlKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxlbmd0aCE9PTEpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0u',
  'c3RvcmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRob2QpOwogICAgY29uc3Qgc2VsZWN0ZWQ9aXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1',
  'ZT9pdGVtLm1ldGhvZDpzdWdnZXN0ZWQ9PT1wbGFjZS52YWx1ZT9zdWdnZXN0aW9uPy5tZXRob2Q6dW5kZWZpbmVkOwogICAgbWV0aG9kLmlubmVySFRNTD1v',
  'cHRpb25zKFsuLi5uZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0pLHNlbGVjdGVkKTsKICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVu',
  'dExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhvZC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVt',
  'JiYhaXNPcGVuKGl0ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhvZC5kaXNhYmxlZD10cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9y',
  'bShhc3luYyBmb3JtPT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1',
  'ZV0pPT5ba2V5LHZhbHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9yZT1wbGFjZS52YWx1ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlm',
  'KCF2YWx1ZXMuY29kZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3JlfHwhdmFsdWVzLm1ldGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB',
  '5ZCN44O755m66YCB5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYo',
  'IWZsb3cpdGhyb3cgRXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOCj+OBm+OBrueZuumAgeODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOB',
  'hOOAgicpOwogICAgdmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBhY2s6Zmxvdy5wYWNrfTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwo',
  'dmFsdWVzLnBob3RvVXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44GvIGh0dHA6Ly8g44G+44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOB',
  'leOBhOOAgicpOwogICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihpdGVtLnN0b3JlIT09dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5t',
  'ZXRob2QpOwogICAgY29uc3QgbmV4dD1pdGVtID8gey4uLml0ZW0sLi4udmFsdWVzLHFyOmNoYW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdl',
  'ZFJvdXRlJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0ZW0uc3RhdGV9IDogey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNy',
  'ZWF0ZWQ6RGF0ZS5ub3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07CiAgICBpZihkcmFmdCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntj',
  'b25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9yZGVyJyxkcmFmdC5zb3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0',
  'ZW0ocmVzdWx0Lml0ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjjgb/jga7nmbrpgIHkvp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajn',
  'rqHnkIbjga7nmbrpgIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8nKTsKICAgICAgfSk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29v',
  'Z2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICB9ZWxzZSBpZihpdGVtKWF3YWl0IHNhdmVFZGl0KGl0ZW0sdmFsdWVzKTsKICAg',
  'IGVsc2UgYXdhaXQgcHV0KG5leHQsJ+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OBvuOBl+OBnycsJ2VkaXQnKTsKICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2Fs',
  'bCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQogIH0pOwp9CmZ1bmN0aW9uIGhhbmRsZUZvcm0oaGFuZGxlcil7CiAgY29u',
  'c3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogICAg',
  'ZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAgICBjb25zdCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25b',
  'dHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n',
  'JzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7CiAgICAgIGNvbnN0IG1lc3NhZ2U9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOB',
  'q+WkseaVl+OBl+OBvuOBl+OBn+OAgic7CiAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1t',
  'ZXNzYWdlOwogICAgICBlbHNlIGZsYXNoKG1lc3NhZ2UpOwogICAgfQogICAgZmluYWxseXtzdWJtaXQuZGlzYWJsZWQ9ZmFsc2U7fQogIH0pOwp9CmZ1bmN0',
  'aW9uIGNhbGwobWV0aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICBnb29nbGUuc2NyaXB0LnJ1bi53',
  'aXRoU3VjY2Vzc0hhbmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5kbGVyKGVycm9yPT5yZWplY3QoRXJyb3IoZXJyb3IubWVzc2FnZXx8J+mAmuS/oeOB',
  'q+WkseaVl+OBl+OBvuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4uYXJncyk7CiAgfSk7Cn0KZnVuY3Rpb24gZGlkU2F2ZSh0ZXh0KXsKICBpZihkaWFs',
  'b2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFzaCh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGluZyh0YXNrKXsKICBzYXZp',
  'bmc9dHJ1ZTt3cml0ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2soKTt9ZmluYWxseXtzYXZpbmc9ZmFsc2U7fQp9CmNvbnN0IGZpZWxkTGFiZWxzPXtj',
  'b2RlOifllYblk4FJRCcsbmFtZTon5ZWG5ZOB5ZCNJyxwbGF0Zm9ybTon6LKp5aOy5YWIJyxzdG9yZTon55m66YCB5aC05omAJyxtZXRob2Q6J+eZuumAgeaW',
  'ueazlScsCiAgcGF0dGVybk5hbWU6J+mAgeaWmeODkeOCv+ODvOODsycsbG9jYXRpb246J+S/neeuoeWgtOaJgCcsaW5zdHJ1Y3Rpb25zOifnmbrpgIHjg6Hj',
  'g6InLHBob3RvVXJsOifllYblk4HlhpnnnJ9VUkwnLHJvdXRlOifnmbrpgIHjg6vjg7zjg6vjg7vjgrnjg4bjg7zjgr/jgrnjg7tRUueUu+WDjycsCiAgcGxh',
  'Y2VzOifnmbrpgIHloLTmiYDkuIDopqcnLG1ldGhvZHM6J+eZuumAgeaWueazleS4gOimpycscm91dGVzOifnmbrpgIHjg6vjg7zjg6vkuIDopqcnLHFyOidR',
  'UueUu+WDjyd9OwpmdW5jdGlvbiBjb25mbGljdENob2ljZXMoZmllbGRzLGxhdGVzdCxtaW5lKXsKICBjb25zdCBzZWN0aW9uPWRvY3VtZW50LmNyZWF0ZUVs',
  'ZW1lbnQoJ3NlY3Rpb24nKTsKICBjb25zdCBkZXNjcmliZT12YWx1ZT0+dmFsdWU9PW51bGx8fHZhbHVlPT09Jyc/J++8iOepuuashO+8iSc6QXJyYXkuaXNB',
  'cnJheSh2YWx1ZSkKICAgID92YWx1ZS5tYXAocm93PT50eXBlb2Ygcm93PT09J29iamVjdCc/cm93LnN0b3JlKycgLyAnK3Jvdy5tZXRob2QrJyAvICcrcXJS',
  'b2xlc1tyb3cucXJCeV0rJyAvICcrZmxvd0xhYmVsKHJvdyk6cm93KS5qb2luKCfjgIEnKQogICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5lckhU',
  'TUw9JzxoMz7liKXjga7nq6/mnKvjgafmm7TmlrDjgZXjgozjgb7jgZfjgZ88L2gzPjxwPumgheebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOCk+OB',
  'p+OBj+OBoOOBleOBhOOAgjwvcD4nCiAgICArZmllbGRzLm1hcChmaWVsZD0+JzxsYWJlbD4nK2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxlY3Q+',
  'PG9wdGlvbiB2YWx1ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLmrovjgZk8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLpgann',
  'lKg8L29wdGlvbj48L3NlbGVjdD48L2xhYmVsPicKICAgICAgKyhmaWVsZD09PSdyb3V0ZSc/JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumAgeOD',
  'q+ODvOODq+OCkumBqeeUqOOBmeOCi+OBqOaiseWMheW+heOBoeOBq+aIu+OCiuOAgeeZu+mMsua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CCPC9w',
  'PicKICAgICAgICA6ZmllbGQ9PT0ncXInPyc8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDjga5RUueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WDj+OB',
  'ruOBqeOBoeOCieOCkuaui+OBmeOBi+mBuOaKnuOBl+OBvuOBmeOAgjwvcD4nCiAgICAgICAgOic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2VzYyhk',
  'ZXNjcmliZShsYXRlc3RbZmllbGRdKSkrJzxicj7oh6rliIbvvJonK2VzYyhkZXNjcmliZShtaW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAgICAr',
  'JzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9ImJ1dHRvbiI+6YG45oqe44KS6YGp55SoPC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3Rvcign',
  'LmVycm9yJykuYmVmb3JlKHNlY3Rpb24pOwogIHNlY3Rpb24ucXVlcnlTZWxlY3Rvcignc2VsZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21pc2Uo',
  'cmVzb2x2ZT0+ewogICAgY29uc3QgZGlzbWlzc2VkPSgpPT57c2VjdGlvbi5yZW1vdmUoKTtyZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZlbnRM',
  'aXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCx7b25jZTp0cnVlfSk7CiAgICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9PnsK',
  'ICAgICAgY29uc3QgY2hvaWNlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLnNlY3Rpb24ucXVlcnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2VsZWN0',
  'LGluZGV4KT0+W2ZpZWxkc1tpbmRleF0sc2VsZWN0LnZhbHVlXSkpOwogICAgICBkaWFsb2cucmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3Nl',
  'ZCk7CiAgICAgIHNlY3Rpb24ucmVtb3ZlKCk7CiAgICAgIHJlc29sdmUoY2hvaWNlcyk7CiAgICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9KGJh',
  'c2UsdmFsdWVzKT0+T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5lbnRyaWVzKHZhbHVlcykuZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJpbmdp',
  'ZnkoYmFzZVtmaWVsZF0/PycnKSE9PUpTT04uc3RyaW5naWZ5KHZhbHVlPz8nJykpKTsKYXN5bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxiYXNl',
  'KXsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGJhc2UsY2hhbmdlcyk7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9yZT1P',
  'YmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmtleXMocGF0Y2gpLm1hcChmaWVsZD0+W2ZpZWxkLGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7CiAg',
  'ICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYoIXJl',
  'c3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgc2V0dGluZ3NWZXJzaW9uPXJlc3BvbnNlLnZlcnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnByZWZl',
  'cmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlkU2F2',
  'ZShPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoP3RleHQ6J+acgOaWsOOBruioreWumuOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsK',
  'ICAgICAgfQogICAgICBpZighZGlhbG9nLm9wZW4pc2hvdygn6Kit5a6a44Gu56u25ZCI44KS6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdh',
  'aXQgY29uZmxpY3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNwb25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsK',
  'ICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUg',
  'cGF0Y2hbZmllbGRdOwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMg',
  'ZnVuY3Rpb24gc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtmbG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZp',
  'ZWxkcyhpdGVtLGVkaXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVtfTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsK',
  'ICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9y',
  'ZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n',
  '55m66YCB5L6d6aC844KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJu',
  'OwogICAgICB9CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25mbGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRl',
  'cihmaWVsZD0+ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2QnKTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQg',
  'Y29uZmxpY3RDaG9pY2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmll',
  'bGQgb2YgZmllbGRzKXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScpewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUg',
  'cGF0Y2guc3RvcmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAgICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9',
  'ZWRpdGFibGUubWV0aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1lIG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdx',
  'clJldmlzaW9uJ10pYmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFtZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09',
  'PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAg',
  'ICAgfQogICAgfQogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9',
  'PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRl',
  'eHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9wZXJhdGlvbj09PSd0cmFuc2l0aW9uJ3x8b3BlcmF0aW9uPT09J3VuZG8nKXsKICAg',
  'IHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICAgIGNvbnN0IHNhdmVkPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZl',
  'cnNpb24se2lkOml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0ZX0sb3BlcmF0aW9uLGJlZm9yZSk7CiAgICAgICAgaWYoIWZpbHRlcnNbZmlsdGVyXVsxXShzYXZl',
  'ZCkpZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOnNhdmVkLnN0YXRlPT09J3dhaXRpbmcnPydvcGVuJzpzYXZlZC5zdGF0ZTsKICAgICAgICBhY2NlcHRJ',
  'dGVtKHNhdmVkLHRleHQpOwogICAgICB9KTsKICAgIH1jYXRjaChlcnJvcil7CiAgICAgIGlmKGVycm9yLm1lc3NhZ2UuaW5jbHVkZXMoJ+aTjeS9nOOBl+eb',
  'tOOBl+OBpuOBj+OBoOOBleOBhCcpKXsKICAgICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICAgICAgICBhd2FpdCBzeW5jKHRydWUpOwog',
  'ICAgICB9CiAgICAgIHRocm93IGVycm9yOwogICAgfQogIH1lbHNlIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3Jk',
  'ZXJVcGRhdGUnLGl0ZW0udmVyc2lvbj8/MCxpdGVtLG9wZXJhdGlvbiksdGV4dCkpOwp9CmZ1bmN0aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRs',
  'ZT1yb2xlPT09J2FkbWluJz8n55m66YCB5L6d6aC8Jzon55m66YCB5a6M5LqGJzsKICBjb25zdCB0ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFt',
  'ZSxpdGVtLnN0b3JlKycgwrcgJytpdGVtLm1ldGhvZCwn55m66YCB566h55CG44Gn56K66KqN77yaJywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNy',
  'b3Mvcy9BS2Z5Y2J6VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9p',
  'bignXG4nKTsKICBjb25zdCBsaW5rPSdodHRwczovL2xpbmUubWUvUi9zaGFyZT90ZXh0PScrZW5jb2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJ',
  'TkXjgaflhbHmnIknLCc8cD5MSU5F44Gn6YCB5L+h5YWI44KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8',
  'dGV4dGFyZWEgcm93cz0iNiIgcmVhZG9ubHk+Jytlc2ModGV4dCkrJzwvdGV4dGFyZWE+PC9sYWJlbD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0i',
  'c2hhcmUtbGluayIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciIgaHJlZj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwv',
  'YT4nK2J0bignY29weS1saW5lJywn5paH56ug44KS44Kz44OU44O8JykrJzwvZGl2PicpOwogIGNvbnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0',
  'ZXh0YXJlYScpOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1hY3Rpb249Y29weS1saW5lXScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3lu',
  'YygpPT57CiAgICBmaWVsZC5mb2N1cygpO2ZpZWxkLnNlbGVjdCgpOwogICAgdHJ5e2lmKCFkb2N1bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5h',
  'dmlnYXRvci5jbGlwYm9hcmQud3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfmlofnq6DjgpLjgrPjg5Tjg7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFs',
  'b2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9J+mBuOaKnuOBleOCjOOBn+aWh+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOB',
  'p+OCs+ODlOODvOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIH0pOwp9CmZ1bmN0aW9uIGNvbmZpcm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVy',
  'KXsKICBzaG93KHRpdGxlLGA8Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9i',
  'dXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0KZnVuY3Rpb24gdXBsb2FkKGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0n',
  'd29ya2VyJz8n566h55CG6ICF44Gr5rih44GZUVLjgpLnmbvpjLInOifnmbrpgIHmi4XlvZPogIXjgavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8o',
  'aXRlbSl9PGZvcm0+PGxhYmVsPlFS55S75YOP77yIUE5H77yPSlBFR++8j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9Imlt',
  'YWdlIiBhY2NlcHQ9ImltYWdlL3BuZyxpbWFnZS9qcGVnLGltYWdlL3dlYnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlw',
  'ZT0ic3VibWl0Ij7nlLvlg4/jgpLkv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBm',
  'aWxlPWZvcm0uZWxlbWVudHMuaW1hZ2UuZmlsZXNbMF07CiAgICBpZighZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5p',
  'bmNsdWRlcyhmaWxlLnR5cGUpfHxmaWxlLnNpemU+NTAwMDAwMCkgdGhyb3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OC',
  'kumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgicpOwogICAgdHJ5e2NvbnN0IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xv',
  'c2UoKTt9CiAgICBjYXRjaHt0aHJvdyBFcnJvcign55S75YOP44KS6ZaL44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn',
  '44GP44Gg44GV44GE44CCJyk7fQogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJl',
  'c29sdmUscmVqZWN0KT0+ewogICAgICAgIGNvbnN0IHJlYWRlcj1uZXcgRmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUo',
  'U3RyaW5nKHJlYWRlci5yZXN1bHQpLnNwbGl0KCcsJylbMV0pOwogICAgICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiq',
  'reOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpKTsKICAgICAgICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGxl',
  'dCBiZWZvcmU9aXRlbTsKICAgICAgd2hpbGUodHJ1ZSl7CiAgICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0u',
  'dmVyc2lvbixmaWxlLnR5cGUsYmFzZTY0LGJlZm9yZSk7CiAgICAgICAgaWYoIXJlc3VsdC5jb25mbGljdHMpe2FjY2VwdEl0ZW0ocmVzdWx0LCdRUueUu+WD',
  'j+OCkuS/neWtmOOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoWydxciddLHJlc3Vs',
  'dC5pdGVtLHt9KTsKICAgICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgICAgaWYoY2hvaWNlcy5xcj09PSdsYXRlc3QnKXthY2NlcHRJdGVtKHJlc3Vs',
  'dC5pdGVtLCfmnIDmlrDjga5RUueUu+WDj+OCkuS/neaMgeOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgYmVmb3JlPXsuLi5iZWZvcmUscXJSZXZp',
  'c2lvbjpyZXN1bHQuaXRlbS5xclJldmlzaW9ufTsKICAgICAgfQogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gaW1hZ2UoaXRlbSl7CiAgc2hvdygn',
  '55m66YCB55SoUVLjgrPjg7zjg4knLGl0ZW1JbmZvKGl0ZW0pKyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD4nKTsK',
  'ICBjb25zdCBoZWFkaW5nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwo',
  'J3FyUmVhZCcsaXRlbS5pZCk7CiAgICBpZighZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsKICAgIGlmKCFbJ2ltYWdlL3BuZycs',
  'J2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/jgYzmraPjgZfjgY/jgYLj',
  'gorjgb7jgZvjgpPjgIInKTsKICAgIGNvbnN0IGltZz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdpbWcnKTsKICAgIGltZy5hbHQ9J+eZuumAgeeUqFFS44Kz',
  '44O844OJJzsKICAgIGltZy5zcmM9J2RhdGE6JytyZXN1bHQubWltZSsnO2Jhc2U2NCwnK3Jlc3VsdC5iYXNlNjQ7CiAgICBkaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignW3JvbGU9c3RhdHVzXScpLnJlcGxhY2VXaXRoKGltZyk7CiAgfWNhdGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcuaXNDb25uZWN0ZWQpe2RpYWxvZy5x',
  'dWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNdJykudGV4dENvbnRlbnQ9Jyc7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PWVy',
  'cm9yLm1lc3NhZ2U7fQogIH0KfQpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRh',
  'LWFjdGlvbj1jbG9zZV0nKSYmIXNhdmluZylkaWFsb2cuY2xvc2UoKTt9KTsKZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NhbmNlbCcsZXZlbnQ9PntpZihz',
  'YXZpbmcpZXZlbnQucHJldmVudERlZmF1bHQoKTt9KTsKY29uc3QgdHJhbnNpdGlvbnM9ewogIHBhY2s6WydwYWNrZWQnLCfmorHljIXlrozkuoYnLCfmorHl',
  'jIXlrozkuobjgavjgZnjgosnXSwKICBzaGlwOlsnZG9uZScsJ+eZuumAgeWujOS6huOBrueiuuiqjScsJ+eZuumAgeWujOS6huOBq+OBmeOCiyddLAogIG5v',
  'dGlmeTpbJ25vdGlmaWVkJywn55m66YCB6YCa55+l44Gu56K66KqNJywn6YCa55+l5riI44G/44Gr44GZ44KLJ10sCiAgY2FuY2VsOlsnY2FuY2VsbGVkJywn',
  '55m66YCB5L6d6aC844Gu44Kt44Oj44Oz44K744OrJywn44Kt44Oj44Oz44K744Or44GZ44KLJ10KfTsKYXN5bmMgZnVuY3Rpb24gYWN0aW9uKGV2ZW50KXsK',
  'ICBjb25zdCBidXR0b249ZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbl0nKTsKICBpZighYnV0dG9ufHxzYXZpbmcpcmV0dXJuOwogIGNvbnN0',
  'IG5hbWU9YnV0dG9uLmRhdGFzZXQuYWN0aW9uOwogIGNvbnN0IGl0ZW09aXRlbXMuZmluZChpPT5pLmlkPT09YnV0dG9uLmNsb3Nlc3QoJ1tkYXRhLWlkXScp',
  'Py5kYXRhc2V0LmlkKTsKICBpZihuYW1lPT09J3N0YXQnKXtmaWx0ZXI9YnV0dG9uLmRhdGFzZXQuZmlsdGVyO2xpbWl0PTI0O3JlbmRlcigpO2FwcC5xdWVy',
  'eVNlbGVjdG9yKGBbZGF0YS1maWx0ZXI9IiR7ZmlsdGVyfSJdYCkuZm9jdXMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbW9yZScpe2xpbWl0Kz0yNDtyZW5k',
  'ZXJDYXJkcygpO3JldHVybjt9CiAgaWYobmFtZT09PSdwbGFjZScpewogICAgc3RvcmVGaWx0ZXI9YnV0dG9uLmRhdGFzZXQucGxhY2U7bGltaXQ9MjQ7CiAg',
  'ICBmb3IoY29uc3QgY2hvaWNlIG9mIGFwcC5xdWVyeVNlbGVjdG9yQWxsKCdbZGF0YS1hY3Rpb249cGxhY2VdJykpY2hvaWNlLnNldEF0dHJpYnV0ZSgnYXJp',
  'YS1wcmVzc2VkJyxTdHJpbmcoY2hvaWNlPT09YnV0dG9uKSk7CiAgICByZW5kZXJDYXJkcygpO3JldHVybjsKICB9CiAgaWYobmFtZS5zdGFydHNXaXRoKCdz',
  'ZXR0aW5ncy0nKSl7YXdhaXQgdXBkYXRlU2V0dGluZyhidXR0b24pO3JldHVybjt9CiAgaWYobmFtZT09PSdhY2Nlc3MtbGlua3MnKXthd2FpdCBzaG93QWNj',
  'ZXNzTGlua3MoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxlLWFkZCcpe2F3YWl0IHVwZGF0ZVNhbXBsZURhdGEoJ2FkZCcpO3JldHVybjt9CiAgaWYo',
  'bmFtZT09PSdzYW1wbGUtZGVsZXRlJyl7CiAgICBjb25maXJtQWN0aW9uKCfjgrXjg7Pjg5fjg6vjgpLliYrpmaQnLCc8cD7jgrXjg7Pjg5fjg6vjga7kvp3p',
  'oLzjgajlsaXmrbTjgpLliYrpmaTjgZfjgb7jgZnjgII8L3A+Jywn44K144Oz44OX44Or44KS5YmK6Zmk44GZ44KLJywoKT0+dXBkYXRlU2FtcGxlRGF0YSgn',
  'ZGVsZXRlJykpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J2FkZCcpe2VkaXQoKTtyZXR1cm47fQogIGlmKCFpdGVtKXJldHVybjsKICBpZih3b3Jr',
  'ZXJQcmV2aWV3KCkmJm5hbWUhPT0ncXInKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdxcicp',
  'e2ltYWdlKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1cGxvYWQnJiZp',
  'dGVtLmZsb3cucXJCeT09PXJvbGUpe3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5kbycpewogICAgY29uc3QgcHJldmlvdXM9dW5kb1Rh',
  'cmdldChpdGVtKTsKICAgIGlmKHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44CMJHtzdGF0',
  'ZXNbcHJldmlvdXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXN9',
  'LCfnirbmhYvjgpLmiLvjgZfjgb7jgZfjgZ8nLCd1bmRvJyxpdGVtKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRl',
  'bSkpe2ZsYXNoKCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhCcpO3JldHVy',
  'bjt9CiAgY29uc3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFjaycpe2F3YWl0IHB1dCh7Li4uaXRlbSxz',
  'dGF0ZTpuZXh0fSwn5qKx5YyF5riI44G/44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7cmV0dXJuO30KICBjb25zdCBwcm9tcHQ9bmFtZT09',
  'PSdub3RpZnknPyfosqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvvvJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3Qo',
  'aXRlbSk/J+OBk+OBruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OBruWVhuWTgeOBrueZuumAgeOBr+WujOS6',
  'huOBl+OBvuOBl+OBn+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7jgZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rp',
  'b24odGl0bGUsYCR7aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNb',
  'bmV4dF1944Gr44GX44G+44GX44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IHNoZWxsPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGVsbCcp',
  'Owpjb25zdCBzeW5jU3RhdHVzPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jLXN0YXR1cycpOwpmdW5jdGlvbiB1c2VTbmFwc2hvdChyZXN1bHQpewog',
  'IGl0ZW1zPXJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBzZXR0aW5nc1ZlcnNpb249cmVzdWx0LnZlcnNpb247CiAg',
  'cHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKSwuLi5yZXN1bHQuc2V0dGluZ3MsbG9nOnJlc3VsdC5sb2c/P1tdfTsK',
  'fQphc3luYyBmdW5jdGlvbiBzeW5jKG1hbnVhbD1mYWxzZSl7CiAgaWYoIWFjY291bnR8fHNhdmluZ3x8cmVmcmVzaEluUHJvZ3Jlc3N8fGRpYWxvZy5vcGVu',
  'KXJldHVybjsKICBjb25zdCBzZXF1ZW5jZT13cml0ZVNlcXVlbmNlLCBhY3RpdmVLZXk9a2V5OwogIHJlZnJlc2hJblByb2dyZXNzPXRydWU7CiAgdHJ5ewog',
  'ICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBpZihhY2NvdW50JiZhY3RpdmVLZXk9PT1rZXkmJnNlcXVlbmNlPT09d3JpdGVT',
  'ZXF1ZW5jZSYmIXNhdmluZyYmIWRpYWxvZy5vcGVuKXsKICAgICAgcmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAg',
  'ICBjb25zdCB1cGRhdGU9SlNPTi5zdHJpbmdpZnkoaXRlbXMpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0Lml0ZW1zKXx8c2V0dGluZ3NWZXJzaW9uIT09KHJl',
  'c3VsdC52ZXJzaW9uPz9zZXR0aW5nc1ZlcnNpb24pfHxKU09OLnN0cmluZ2lmeShwcmVmZXJlbmNlcy5sb2cpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0Lmxv',
  'Zz8/cHJlZmVyZW5jZXMubG9nKTsKICAgICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgICAgaWYodXBkYXRlJiZkb2N1bWVudC5hY3RpdmVFbGVtZW50Py5p',
  'ZCE9PSdzZWFyY2gnKXJlbmRlcigpOwogICAgICBlbHNlIGlmKHVwZGF0ZSYmcm9sZSE9PSdzZXR0aW5ncycpcmVuZGVyQ2FyZHMoKTsKICAgICAgc3luY1N0',
  'YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICB9CiAgfWNhdGNoKGVycm9yKXtpZihhY2NvdW50KXN5bmNT',
  'dGF0dXMudGV4dENvbnRlbnQ9J+WQjOacn+OBp+OBjeOBvuOBm+OCk+OBp+OBl+OBn+OAguWGjeippuihjOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIGZp',
  'bmFsbHl7cmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2U7fQogIGlmKG1hbnVhbClmbGFzaChzeW5jU3RhdHVzLnRleHRDb250ZW50KTsKfQpmdW5jdGlvbiBzaWdu',
  'T3V0KCl7CiAgYWNjb3VudD1udWxsO2tleT0nJztpdGVtcz1bXTsKICBzZXNzaW9uU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpOwogIHRyeXts',
  'b2NhbFN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe30KICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTthcHAu',
  'cmVwbGFjZUNoaWxkcmVuKCk7c2hlbGwuaGlkZGVuPXRydWU7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPXRydWU7Cn0KYXN5bmMg',
  'ZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBh',
  'Y2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9J2FsbCc7CiAgICBxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVz',
  'ZVNuYXBzaG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTsKICAgIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0',
  'SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7fWNhdGNoKGVycm9yKXt9CiAgICBzaGVsbC5oaWRkZW49ZmFsc2U7ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2',
  'JykuaGlkZGVuPWZhbHNlOwogICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICByZW5kZXIo',
  'KTsKICAgIG9wZW5JbXBvcnQoKTsKICAgIHJldHVybiB0cnVlOwogIH1jYXRjaChlcnJvcil7CiAgICBzaWduT3V0KCk7CiAgICByZXR1cm4gZmFsc2U7CiAg',
  'fQp9CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXNpZ25PdXQoKTt9',
  'KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNo',
  'KG5hbWU9PmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRt',
  'aW4nfHxyb2xlPT09bmFtZXx8c2F2aW5nKXJldHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPSdhbGwnO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0',
  'O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24o',
  'ZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQu',
  'dGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlz',
  'dGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0',
  'O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihh',
  'cnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0',
  'IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRp',
  'YWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5h',
  'bGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxl',
  'eGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBz',
  'YXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1cmVk',
  'UGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZd',
  'KV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5k',
  'ZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25z',
  'dCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwogICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxp',
  'KT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn',
  '77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0',
  'IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSIn',
  'K3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsK',
  'ICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9w',
  'Pic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7j',
  'gZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBh',
  'eWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6',
  'Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhv',
  'dG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8',
  'bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZ',
  'uumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnjg5Hj',
  'gr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3Rp',
  'bmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjj',
  'gpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7m',
  'mI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorj',
  'ga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09',
  'cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsK',
  'ICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsn',
  'IMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQu',
  'bWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4n',
  'K3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdm',
  'b3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBx',
  'dWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFw',
  'KChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBj',
  'b25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVySFRN',
  'TD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOCkumBuOaKniddLC4uLmNob2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3VnZ2Vz',
  'dGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2ljZXMubGVuZ3RoPT09MSltZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVwZGF0',
  'ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1xdWFudGl0aWVzKCk7CiAgICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qgc2Vs',
  'ZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGluZGV4KzEpXTsKICAgICAgaWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4ubmV3',
  'IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0ZW0saSk9PnJvd1tpXT4wJiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVsXV06',
  'W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90b3Muc29tZSgoW3VybF0pPT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3NbMF0/',
  'LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9KTsK',
  'ICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZl',
  'bnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3RhcnRzV2l0aCgncS0nKSl1cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRlUGhv',
  'dG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJyZW50PT57CiAgICBjb25zdCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxsKCdw',
  'YXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25zdCBwaG90b3M9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5mb3Jt',
  'LmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFsdWU/PycnKTsKICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0PWF3',
  'YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50LHtudW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhvZDpt',
  'ZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVudC5lbGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0IGNo',
  'YW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRlZC5tYXAoaXRlbT0+aXRlbS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4uaXRl',
  'bXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhhcyhpdGVtLmlkKSldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0ZXI9',
  'J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7nmbrp',
  'gIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxlbmd0aCsn5Lu255m76Yyy44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI44G/',
  '44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5nLmxl',
  'bmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291bnQpe3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30s',
  'ICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxhZnRlcik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1wb3J0',
  'KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBlbmRp',
  'bmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29wZW5BcnRlcnlJbXBvcnQocGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBkcmFm',
  'dD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0LmxvYWRpbmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdnZXN0',
  'aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0ZScse3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJhZnQu',
  'cGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJbXBvcnQ9PT1kcmFmdCYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9w',
  'ZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24pOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQubG9h',
  'ZGluZz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVhZEltcG9ydCh2YWx1ZSl7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25zdCBm',
  'cmFnbWVudD12YWx1ZS5zbGljZSgnYXJ0ZXJ5PScubGVuZ3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQulVS',
  'TOOBjOmVt+OBmeOBjuOBvuOBmeOAgicpO3JldHVybjt9CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQo',
  'ZnJhZ21lbnQpKTsKICAgICAgaWYoIWRhdGF8fGRhdGEuc291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRhdGEu',
  'aXRlbXMpKXRocm93IEVycm9yKCdpbnZhbGlkJyk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9wZW5J',
  'bXBvcnQoKTsKICAgIH1jYXRjaChlcnJvcil7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30K',
  'ICAgIHJldHVybjsKICB9CiAgaWYoIXZhbHVlPy5zdGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewog',
  'ICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFk',
  'YXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklkIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9',
  'PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHkvp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIGNvbnN0IGhpbnQ9dmFsdWU9PnR5',
  'cGVvZiB2YWx1ZT09PSdzdHJpbmcnP3ZhbHVlLnRyaW0oKS5zbGljZSgwLDEwMCk6Jyc7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRhdGEu',
  'c291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxuYW1lOmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRhLnBsYXRmb3JtLAogICAgICBzdG9yZTpoaW50KGRhdGEu',
  'c3RvcmUpLG1ldGhvZDpoaW50KGRhdGEubWV0aG9kKSxwYXR0ZXJuTmFtZTpoaW50KGRhdGEucGF0dGVybk5hbWUpLHBob3RvVXJsOnNhZmVVcmwoZGF0YS5w',
  'aG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOCkuiq',
  'reOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihhc3luYyAoe2hhc2h9KT0+ewogIGlm',
  'KGhhc2g/LnN0YXJ0c1dpdGgoJ2FjY2Vzcz0nKSl7CiAgICBjb25zdCB0b2tlbj1oYXNoLnNsaWNlKCdhY2Nlc3M9Jy5sZW5ndGgpOwogICAgaWYoL15bYS16',
  'MC05XXs0MH0kLy50ZXN0KHRva2VuKSYmYXdhaXQgc2lnbkluKHRva2VuKSlnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAg',
  'IGVsc2UgZmxhc2goJ+OCouOCr+OCu+OCuVVSTOOBjOeEoeWKueOBp+OBmeOAgicpOwogICAgcmV0dXJuOwogIH0KICByZWFkSW1wb3J0KGhhc2gpOwogIGxl',
  'dCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3NhdmVkS2V5PWxvY2FsU3RvcmFn',
  'ZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwp9KTsKc2V0SW50',
  'ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlzaWJpbGl0eWNoYW5n',
  'ZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
