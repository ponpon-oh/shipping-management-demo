const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes','mappings'];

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
  return locked_(()=>{
    const records=rows_(ctx.orders).map(([id,,json],i)=>({id,row:i+2,item:JSON.parse(json)}));
    const ids=Array.from({length:20},(_,i)=>'00000000-0000-4000-8000-'+String(i+1).padStart(12,'0'));
    const samples=records.filter(r=>ids.includes(r.id)&&r.item.sample===true);
    if(operation==='delete'){
      for(const record of samples.reverse()){
        ctx.orders.deleteRow(record.row);
        if(record.item.qr)trash_(record.item.qr);
      }
      if(samples.length)audit_(ctx,'サンプルを削除');
      return {removed:samples.map(r=>r.id)};
    }
    if(operation!=='add')throw Error('無効な操作です。');
    if(records.some(r=>ids.includes(r.id)&&r.item.sample!==true))throw Error('サンプル用のIDが使用されています。');
    const routes=settings_(ctx).settings?.routes??defaultRoutes_();
    const existing=new Set(samples.map(r=>r.id));
    const added=ids.flatMap((id,i)=>{
      if(existing.has(id))return [];
      const route=routes[i%routes.length];
      const state=['waiting','waiting','packed','done','notified'][i%5];
      return [{id,sample:true,code:'SAMPLE-'+String(i+1).padStart(3,'0'),name:'発送操作のサンプル '+(i+1),platform:'その他',
        store:route?.store??'検証用',method:route?.method??'検証用',location:'',instructions:'操作確認用のサンプルです。',
        created:0,state,flow:{qrBy:'none',pack:i%2===0||state==='packed'},qr:null,
        statusHistory:[{at:TS(),by:'admin',from:null,to:state,kind:'create'}]}];
    });
    if(added.length){
      const start=ctx.orders.getLastRow()+1;
      const limit=ctx.orders.getMaxRows();
      if(start+added.length-1>limit)ctx.orders.insertRowsAfter(limit,start+added.length-1-limit);
      ctx.orders.getRange(start,1,added.length,3).setValues(added.map(item=>[item.id,1,JSON.stringify(item)]));
    }
    return {added:added.map(item=>view_(item,1))};
  });
}
function settingsUpdate(key,version,input,before) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ設定を変更できます。');
  return locked_(()=>{
    const existing=settings_(ctx);
    if(before){
      const routes=defaultRoutes_();
      const current={mappings:[],...(existing.settings??{places:[...new Set(routes.map(r=>r.store))],methods:[...new Set(routes.map(r=>r.method))],routes})};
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
      if(r.skipNotification!==undefined&&typeof r.skipNotification!=='boolean')throw Error('発送通知の設定を確認してください。');
      return {store:r.store,method:r.method,...orderFlow_(r)};
    });
    if(new Set(routes.map(r=>JSON.stringify([r.store,r.method]))).size!==routes.length)throw Error('発送ルールが重複しています。');
    const rawMappings=input.mappings??[];
    if(!Array.isArray(rawMappings)||rawMappings.length>200)throw Error('対応表は200件までです。');
    const mappings=rawMappings.flatMap(entry=>{
      if(!['instrument','artery'].includes(entry.source))throw Error('連携元を確認してください。');
      const fromMethod=text_(entry.fromMethod,100,false),patternName=text_(entry.patternName,100,false);
      if(!fromMethod&&!patternName)throw Error('元の発送方法か送料パターンを入力してください。');
      return routes.some(r=>r.store===entry.store&&r.method===entry.method)?[{source:entry.source,fromMethod,patternName,store:entry.store,method:entry.method}]:[];
    });
    if(new Set(mappings.map(r=>JSON.stringify([r.source,r.fromMethod,r.patternName]))).size!==mappings.length)throw Error('同じ入力条件の対応表がすでにあります。');
    const updated={places,methods,routes,mappings};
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
  return locked_(()=>resolveShippingRoute_(settings_(ctx).settings,{source:'instrument',store,method,patternName}));
}
function orderFlow_(rule) {
  return {qrBy:rule.qrBy,pack:rule.pack,...(rule.skipNotification===true?{skipNotification:true}:{})};
}
function statusUndoIndex_(item,role) {
  for(const [index,entry] of (item.statusHistory??[]).entries()){
    if(entry.kind==='route'||entry.kind==='create')break;
    if(entry.kind==='move'&&!entry.reverted){
      return entry.to===item.state&&(role==='admin'||entry.by==='worker'||entry.asWorker)?index:-1;
    }
  }
  return -1;
}
function orderUpdate(key,version,input,operation,before,asWorker) {
  const ctx=context_(key);
  const actor=asWorker===true&&ctx.role==='admin'&&['transition','undo'].includes(operation)?'worker':ctx.role;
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
      const undoIndex=statusUndoIndex_(old,actor);
      const forward=(old.state==='waiting'&&old.flow.pack&&action==='packed')||(canShip&&action==='done');
      const allowed=operation==='undo'
        ? !!before&&undoIndex>=0&&input.historyIndex===undoIndex&&old.statusHistory[undoIndex].from===action
        : forward||(actor==='admin'&&((old.state==='done'&&!old.flow.skipNotification&&action==='notified')||
          (['waiting','packed'].includes(old.state)&&action==='cancelled')));
      if(!allowed)throw Error('この操作は現在の状態では実行できません。');
      item={...old,state:action};
      if(operation==='undo')item.statusHistory=old.statusHistory.map((entry,i)=>i===undoIndex?{...entry,reverted:true}:entry);
    }
    item.stateRevision=(old?.stateRevision??0)+(old&&old.state!==item.state?1:0);
    if(!old||old.state!==item.state||((operation==='edit')&&(old.store!==item.store||old.method!==item.method))){
      const kind=!old?'create':operation==='edit'?'route':operation==='undo'?'undo':'move';
      item.statusHistory=[{at:TS(),by:ctx.role,...(actor!==ctx.role?{asWorker:true}:{}),from:old?.state??null,to:item.state,kind},...(item.statusHistory??[])].slice(0,20);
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
function qrUpload(key,id,version,mime,base64,before,asWorker) {
  const ctx=context_(key);
  const actor=asWorker===true&&ctx.role==='admin'?'worker':ctx.role;
  id_(id);
  if(!MIME.includes(mime)||typeof base64!=='string'||base64.length>Math.ceil(LIMIT_IMAGE/3)*4)throw Error('5 MB以下のPNG・JPEG・WebPを選んでください。');
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(!record||(!before&&record.version!==version))throw Error('依頼が更新されました。同期してから登録してください。');
    const item=record.item;
    if(item.flow.qrBy!==actor||['notified','cancelled'].includes(item.state))throw Error('このQR画像を更新できません。');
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
function resolveShippingRoute_(settings,payload) {
  const routes=settings?.routes??defaultRoutes_();
  const matches=(settings?.mappings??[]).filter(r=>r.source===payload.source&&
    (!r.fromMethod||r.fromMethod===payload.method)&&(!r.patternName||r.patternName===payload.patternName));
  const specific=matches.filter(r=>r.fromMethod&&r.patternName);
  const candidates=specific.length?specific:matches;
  const unique=[...new Map(candidates.map(r=>[JSON.stringify([r.store,r.method]),r])).values()];
  if(unique.length!==1)return unique.length?null:shippingRoute_(routes,payload);
  const {store,method}=unique[0];
  return routes.some(r=>r.store===store&&r.method===method)?{store,method}:null;
}
function arteryDraft(key,fragment) {
  const ctx=arteryContext_(key), payload=arteryPayload_(fragment);
  return locked_(()=>{
    const {records,first}=arteryRecords_(ctx,payload);
    return {payload,existing:arterySummary_(records),assignment:first?.assignment??arteryDefaults_(payload),
      changed:!!first&&first.fingerprint!==arteryDigest_(JSON.stringify(payload)),suggestion:resolveShippingRoute_(settings_(ctx).settings,payload)};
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
  'biBpZD0iYWRtaW4iPueuoeeQhuiAhTwvYnV0dG9uPjxidXR0b24gaWQ9IndvcmtlciI+55m66YCB5ouF5b2T6ICF55S76Z2iPC9idXR0b24+PGJ1dHRvbiBp',
  'ZD0ic2V0dGluZ3MiPuioreWumjwvYnV0dG9uPjwvbmF2PjwvZGl2PjwvaGVhZGVyPgo8bWFpbj4KPHNlY3Rpb24gaWQ9InNoZWxsIiBoaWRkZW4+PGRpdiBj',
  'bGFzcz0idG9vbGJhciI+PHN0cm9uZyBpZD0iYWN0b3IiPjwvc3Ryb25nPjxidXR0b24gaWQ9InN5bmMiPuacgOaWsOOBq+OBmeOCizwvYnV0dG9uPjxidXR0',
  'b24gaWQ9ImxvZ291dCI+44Ot44Kw44Ki44Km44OIPC9idXR0b24+PHNwYW4gaWQ9InN5bmMtc3RhdHVzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBv',
  'bGl0ZSI+PC9zcGFuPjwvZGl2PjxkaXYgaWQ9ImFwcCI+PC9kaXY+PC9zZWN0aW9uPjwvbWFpbj4KPGRpdiBpZD0ic3RhdHVzIiByb2xlPSJzdGF0dXMiPjwv',
  'ZGl2PjxkaWFsb2cgaWQ9ImRpYWxvZyIgYXJpYS1sYWJlbGxlZGJ5PSJkaWFsb2ctdGl0bGUiPjwvZGlhbG9nPgo8c2NyaXB0IHR5cGU9Im1vZHVsZSI+Y29u',
  'c3Qgc3RvcmVzID0gWyfjgrvjg5bjg7PjgqTjg6zjg5bjg7MnLCfjg5XjgqHjg5/jg6rjg7zjg57jg7zjg4gnLCfjg63jg7zjgr3jg7MnLCfjg53jgrnjg4jm',
  'ipXlh70nXTsKY29uc3QgcGxhdGZvcm1zID0gWyfjg6Hjg6vjgqvjg6onLCfjg6Hjg6vjgqvjg6pTaG9wcycsJ+ODpOODleOCquOCrycsJ+OBneOBruS7lidd',
  'Owpjb25zdCBzdGF0ZXMgPSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+eZuumAgeW+heOBoScsZG9uZTon55m66YCB5riI44G/Jyxub3RpZmll',
  'ZDon44OV44Oq44Oe44K144Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBpc1NoaXBwZWQgPSBp',
  'dGVtID0+IFsnZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0aW5nJywncGFja2Vk',
  'J10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBkaWFsb2cgPSBkb2N1',
  'bWVudC5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGljZSA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMnKTsKY29uc3Qgcm9s',
  'ZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKLy8gSW5jcmVhc2UgZm9yIGV2ZXJ5IHB1Ymxpc2hlZCBhcHAgdXBkYXRlIHNvIGFuIGFscmVh',
  'ZHkgb3BlbiB0YWIga2VlcHMgaXRzIG9yaWdpbmFsIGxhYmVsLgpjb25zdCBBUFBfVkVSU0lPTj0nMjUnOwpjb25zdCBMT0dJTl9TVE9SQUdFPSdzaGlwcGlu',
  'Zy1wcm9kdWN0aW9uLWtleSc7CmNvbnN0IExPR0lOX1VSTD0naHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6VDNRWG9uYWVUNmdS',
  'anhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJzsKY29uc3QgYXNXb3JrZXI9KCk9PmFjY291bnQ9',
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
  'aXRlbS5mbG93LnFyQnkgIT09ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgcGVuZGluZ05vdGlmaWNhdGlvbj1pdGVtPT5pdGVtLnN0YXRlPT09J2RvbmUn',
  'JiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb247CmNvbnN0IGZpbHRlcnMgPSB7CiAgYWxsOlsn44GZ44G544GmJywgKCkgPT4gdHJ1ZV0sb3BlbjpbJ+ac',
  'queZuumAgeOBmeOBueOBpicsaXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2FpdGluZyxpPT5pLnN0YXRlPT09J3dhaXRpbmcnXSxwYWNrZWQ6W3N0YXRl',
  'cy5wYWNrZWQsaT0+aS5zdGF0ZT09PSdwYWNrZWQnXSwKICBkb25lOltzdGF0ZXMuZG9uZSxpPT5yb2xlPT09J2FkbWluJz9wZW5kaW5nTm90aWZpY2F0aW9u',
  'KGkpOmkuc3RhdGU9PT0nZG9uZSddLG5vdGlmaWVkOltzdGF0ZXMubm90aWZpZWQsaT0+aS5zdGF0ZT09PSdub3RpZmllZCddLAogIHFyOlsnUVLjgrPjg7zj',
  'g4nmnKrnmbvpjLInLG5lZWRzUXJdLAogIG5vdGlmaWNhdGlvbjpbJ+eZuumAgemAmuefpeacquWHpueQhicscGVuZGluZ05vdGlmaWNhdGlvbl0sY2FuY2Vs',
  'bGVkOltzdGF0ZXMuY2FuY2VsbGVkLGk9Pmkuc3RhdGU9PT0nY2FuY2VsbGVkJ10KfTsKY29uc3QgcG9zdCA9IGl0ZW0gPT4gaXRlbS5zdG9yZSA9PT0gJ+OD',
  'neOCueODiOaKleWHvSc7CmNvbnN0IHNhZmVVcmwgPSB2YWx1ZSA9PiB7CiAgdHJ5IHtjb25zdCB1cmw9bmV3IFVSTCh2YWx1ZSk7cmV0dXJuIFsnaHR0cDon',
  'LCdodHRwczonXS5pbmNsdWRlcyh1cmwucHJvdG9jb2wpP3VybC5ocmVmOicnO30KICBjYXRjaHtyZXR1cm4gJyc7fQp9Owpjb25zdCBiYWRnZXMgPSBpdGVt',
  'ID0+ICc8c3BhbiBjbGFzcz0iYmFkZ2UiPicrKGl0ZW0ucXI/J1FS55m76Yyy5riI44G/JzppdGVtLmZsb3cucXJCeT09PSdub25lJz8nUVLkuI3opoEnOidR',
  'UuacqueZu+mMsiDCtyAnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKSsnPC9zcGFuPic7CmNvbnN0IGRlZmF1bHRzID0gKCkgPT4gKHtwbGFjZXM6Wy4uLnN0',
  'b3Jlc10sbWV0aG9kczpbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOBhuODkeODg+OC',
  'rycsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXSxsb2c6W119KTsKY29uc3QgcXJSb2xl',
  'cz17YWRtaW46J+euoeeQhuiAhScsd29ya2VyOifnmbrpgIHmi4XlvZPogIUnLG5vbmU6J+eZu+mMsuS4jeimgSd9Owpjb25zdCBkZWZhdWx0Rmxvdz1zdG9y',
  'ZT0+c3RvcmU9PT0n44Od44K544OI5oqV5Ye9Jz97cXJCeTond29ya2VyJyxwYWNrOmZhbHNlfTp7cXJCeTonYWRtaW4nLHBhY2s6dHJ1ZX07CmNvbnN0IHdp',
  'dGhGbG93PWl0ZW09Pih7Li4uaXRlbSxmbG93Oml0ZW0uZmxvdz8/ey4uLmRlZmF1bHRGbG93KGl0ZW0uc3RvcmUpLC4uLihpdGVtLnFyUmVxdWlyZWQ9PT1m',
  'YWxzZSYmIXBvc3QoaXRlbSk/e3FyQnk6J25vbmUnfTp7fSl9fSk7CmNvbnN0IGZsb3dMYWJlbD1mbG93PT4oZmxvdy5wYWNrPyfnmbrpgIHlvoXjgaHjgpLn',
  'tYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nKSsoZmxvdy5za2lwTm90aWZpY2F0aW9uPyfvvIjnmbrpgIHpgJrnn6XkuI3opoHvvIknOicnKTsKZnVuY3Rp',
  'b24gdW5kb0luZGV4KGl0ZW0pewogIGZvcihjb25zdCBbaW5kZXgsZW50cnldIG9mIChpdGVtLnN0YXR1c0hpc3Rvcnk/P1tdKS5lbnRyaWVzKCkpewogICAg',
  'aWYoZW50cnkua2luZD09PSdyb3V0ZSd8fGVudHJ5LmtpbmQ9PT0nY3JlYXRlJylicmVhazsKICAgIGlmKGVudHJ5LmtpbmQ9PT0nbW92ZScmJiFlbnRyeS5y',
  'ZXZlcnRlZCl7CiAgICAgIHJldHVybiBlbnRyeS50bz09PWl0ZW0uc3RhdGUmJihyb2xlPT09J2FkbWluJ3x8ZW50cnkuYnk9PT0nd29ya2VyJ3x8ZW50cnku',
  'YXNXb3JrZXIpP2luZGV4Oi0xOwogICAgfQogIH0KICByZXR1cm4gLTE7Cn0KbGV0IGhpc3RvcnlPcGVuPWZhbHNlOwpmdW5jdGlvbiByZW5kZXJIaXN0b3J5',
  'KCl7CiAgY29uc3QgdGFyZ2V0PWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGlwcGluZy1oaXN0b3J5Jyk7CiAgY29uc3QgZm9ybWF0PWVudHJ5PT5kYXRl',
  'LmZvcm1hdChlbnRyeS5hdCkrJyDCtyAnKyhlbnRyeS5ieT09PSd3b3JrZXInPyfnmbrpgIHmi4XlvZPogIUnOifnrqHnkIbogIUnKSsnIMK3ICcrCiAgICAo',
  'ZW50cnkua2luZD09PSdjcmVhdGUnPyfkvp3poLznmbvpjLInOmVudHJ5LmtpbmQ9PT0ncm91dGUnPyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOmVudHJ5',
  'LmtpbmQ9PT0ndW5kbyc/J+eKtuaFi+OCkuaIu+OBmSc6J+eKtuaFi+OCkuWkieabtCcpKwogICAgJyDCtyAnKyhlbnRyeS5mcm9tP3N0YXRlc1tlbnRyeS5m',
  'cm9tXSsnIOKGkiAnOicnKStzdGF0ZXNbZW50cnkudG9dOwogIGNvbnN0IGdyb3Vwcz1pdGVtcy5maWx0ZXIoaXRlbT0+aXRlbS5zdGF0dXNIaXN0b3J5Py5s',
  'ZW5ndGgpCiAgICAuc29ydCgoYSxiKT0+Yi5zdGF0dXNIaXN0b3J5WzBdLmF0LWEuc3RhdHVzSGlzdG9yeVswXS5hdCk7CiAgdGFyZ2V0LmlubmVySFRNTD0n',
  'PGRldGFpbHMgJysoaGlzdG9yeU9wZW4/J29wZW4nOicnKSsnPjxzdW1tYXJ5PueZuumAgeWxpeattO+8iCcrZ3JvdXBzLmxlbmd0aCsn5ZWG5ZOB77yJPC9z',
  'dW1tYXJ5PicrCiAgICAoZ3JvdXBzLm1hcChpdGVtPT57CiAgICAgIGNvbnN0IGF2YWlsYWJsZT11bmRvSW5kZXgoaXRlbSk7CiAgICAgIHJldHVybiAnPHNl',
  'Y3Rpb24gY2xhc3M9ImVudHJ5IiBkYXRhLWlkPSInK2VzYyhpdGVtLmlkKSsnIj48aDI+Jytlc2MoaXRlbS5jb2RlKycgwrcgJytpdGVtLm5hbWUpKyc8L2gy',
  'Pjx1bCBjbGFzcz0iY2F0YWxvZyI+JysKICAgICAgICBpdGVtLnN0YXR1c0hpc3RvcnkubWFwKChlbnRyeSxpKT0+JzxsaT48c3Bhbj4nK2VzYyhmb3JtYXQo',
  'ZW50cnkpKSsoZW50cnkucmV2ZXJ0ZWQ/JyDCtyDlj5bmtojmuIjjgb8nOicnKSsnPC9zcGFuPicrCiAgICAgICAgICAoZW50cnkua2luZD09PSdtb3ZlJyYm',
  'IWVudHJ5LnJldmVydGVkPyc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImRhbmdlciIgZGF0YS1hY3Rpb249InVuZG8iIGRhdGEtaW5kZXg9IicraSsn',
  'IicrCiAgICAgICAgICAgIChhdmFpbGFibGU9PT1pPycnOicgZGlzYWJsZWQgdGl0bGU9IuW+jOe2muOBruaTjeS9nOOCkuWFiOOBq+WPluOCiua2iOOBl+OB',
  'puOBj+OBoOOBleOBhCInKSsnPuWJiumZpDwvYnV0dG9uPic6JycpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPjwvc2VjdGlvbj4nOwogICAgfSkuam9pbign',
  'Jyl8fCc8cD7nmbrpgIHlsaXmrbTjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz4nOwogIGNvbnN0IGRldGFpbHM9dGFyZ2V0LnF1ZXJ5',
  'U2VsZWN0b3IoJ2RldGFpbHMnKTsKICBkZXRhaWxzLmFkZEV2ZW50TGlzdGVuZXIoJ3RvZ2dsZScsKCk9PntpZihkZXRhaWxzLmlzQ29ubmVjdGVkKWhpc3Rv',
  'cnlPcGVuPWRldGFpbHMub3Blbjt9KTsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/j',
  'g4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG44GG44OR44Kx44OD44OIJywn',
  '44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10KXS5mbGF0',
  'TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4uLmRlZmF1bHRGbG93KHN0b3Jl',
  'c1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9OwpmdW5jdGlvbiBjYXJkKGl0ZW0p',
  'ewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2VsbGVkJ10uaW5jbHVkZXMoaXRl',
  'bS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m76YyyJykpOwogIGlmKCFpdGVt',
  'LnNhbXBsZSYmKChyb2xlPT09J2FkbWluJyYmaXNPcGVuKGl0ZW0pKXx8KHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0uZmxv',
  'dy5za2lwTm90aWZpY2F0aW9uKSkpIGFjdGlvbnMucHVzaChidG4oJ2xpbmUnLCdMSU5F44Gn5YWx5pyJJykpOwogIGlmKGl0ZW0ucXImJihyb2xlPT09J2Fk',
  'bWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKSkgYWN0aW9ucy5wdXNoKGJ0bigncXInLCdRUuOCs+ODvOODieihqOekuicscm9sZT09PSd3b3JrZXIn',
  'JiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1hcnknOicnKSk7CiAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRlbS5mbG93LnBhY2spIGFjdGlv',
  'bnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFj',
  'ayYmaXRlbS5zdGF0ZT09PSd3YWl0aW5nJykpIGFjdGlvbnMucHVzaChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24gZGlzYWJsZWQ+55m66YCB5a6M5LqG77yI',
  'UVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRuKCdzaGlwJywn55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidwcmltYXJ5JykpOwogIGlmKHJvbGU9PT0n',
  'YWRtaW4nJiZpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3Rh',
  'dGU9PT0nZG9uZScmJiFpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB6YCa55+l5riI44G/44Gr',
  '44GZ44KLJywncHJpbWFyeScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt44Oj44Oz44K744OrJywnZGFu',
  'Z2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz1hY3Rpb25zOwogIHJldHVybiBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0i',
  'PjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0uc3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRlXX08L3NwYW4+PHNwYW4gY2xh',
  'c3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAgJHtpdGVtLnN0YXRlPT09J2RvbmUnJiZpdGVtLmZsb3cuc2tpcE5vdGlmaWNh',
  'dGlvbj8nPHAgY2xhc3M9InN1YnRsZSI+55m66YCB6YCa55+l5LiN6KaBPC9wPic6Jyd9CiAgJHtpdGVtLmV4dGVybmFsPy5zb3VyY2U9PT0nYXJ0ZXJ5Jz9g',
  'PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7ZXNjKGl0ZW0uZXh0ZXJuYWwuc291cmNlT3JkZXJJZCl9IMK3IOiNt+eJqSAke2VzYyhpdGVtLmV4dGVybmFs',
  'LnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+JHtlc2MoaXRlbS5uYW1lKX0ke2l0ZW0uc2FtcGxlPycgPHNwYW4gY2xhc3M9ImJhZGdlIj7jgrXjg7Pjg5fj',
  'g6s8L3NwYW4+JzonJ308L2gyPiR7c2FmZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0u',
  'cGhvdG9VcmwpKX0iIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48',
  'L3A+YDoiIn08ZGl2PiR7ZXNjKGl0ZW0uc3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVt',
  'LnBsYXRmb3JtKX0ke2l0ZW0ubG9jYXRpb24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVt',
  'LnBhdHRlcm5OYW1lID8gYDxkaXYgY2xhc3M9InN1YnRsZSI+6YCB5paZ44OR44K/44O844OzICR7ZXNjKGl0ZW0ucGF0dGVybk5hbWUpfTwvZGl2PmAgOiAn',
  'J30ke2l0ZW0uaW5zdHJ1Y3Rpb25zID8gYDxwIGNsYXNzPSJpbnN0cnVjdGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08L3A+YCA6ICcnfTxkaXYg',
  'Y2xhc3M9ImJhZGdlcyI+JHtiYWRnZXMoaXRlbSl9PC9kaXY+PGRpdiBjbGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcnKX08L2Rpdj48L2FydGlj',
  'bGU+YDsKfQpmdW5jdGlvbiB2aXNpYmxlSXRlbXMoKXtyZXR1cm4gaXRlbXM7fQpmdW5jdGlvbiByZW5kZXIoKXsKICBmb3IoY29uc3QgbmFtZSBvZiByb2xl',
  'cyl7CiAgICBjb25zdCB0YWI9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSk7CiAgICB0YWIuaGlkZGVuPWFjY291bnQhPT0nYWRtaW4nOwogICAg',
  'dGFiLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmcocm9sZT09PW5hbWUpKTsKICB9CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FjdG9y',
  'JykudGV4dENvbnRlbnQ9YXNXb3JrZXIoKT8n55m66YCB5ouF5b2T6ICF55S76Z2i77yI566h55CG6ICF77yJJzphY2NvdW50PT09J2FkbWluJz8n566h55CG',
  '6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRpbmdzJyl7cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47fQogIGNvbnN0IGNvdW50ZXJL',
  'ZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZScsJ3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0aW5nJywncGFja2VkJywn',
  'ZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSBbJ2FsbCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOwogIGFwcC5p',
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
  'aWQ9ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+PHNlY3Rpb24gaWQ9InNoaXBwaW5nLWhp',
  'c3RvcnkiIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PC9zZWN0aW9uPgpgOwogIHJlbmRlckNhcmRzKCk7Cn0KZnVuY3Rpb24gcmVuZGVyU2V0dGlu',
  'Z3MoKXsKICBjb25zdCBhY3Rpb25zPShrZXksaSxsYWJlbCk9PlsndXAnLCdkb3duJ10ubWFwKChkaXJlY3Rpb24saW5kZXgpPT57CiAgICBjb25zdCBkaXNh',
  'YmxlZD1pKyhpbmRleD8xOi0xKTwwfHxpKyhpbmRleD8xOi0xKT49cHJlZmVyZW5jZXNba2V5XS5sZW5ndGg7CiAgICBjb25zdCBuYW1lPWxhYmVsKyfjgpIn',
  'KyhpbmRleD8n5LiLJzon5LiKJykrJ+OBuOenu+WLlSc7CiAgICByZXR1cm4gJzxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0ic2V0dGluZ3Mt',
  'JytkaXJlY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraSsnIiBhcmlhLWxhYmVsPSInK2VzYyhuYW1lKSsnIiB0aXRsZT0iJytl',
  'c2MobmFtZSkrJyInKyhkaXNhYmxlZD8nIGRpc2FibGVkJzonJykrJz4nKyhpbmRleD8n4oaTJzon4oaRJykrJzwvYnV0dG9uPic7CiAgfSkuam9pbignJykr',
  'c2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsa2V5LGksJ+WJiumZpCcpOwogIGNvbnN0IG5hbWVz',
  'PShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xhYmVsKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JytwcmVmZXJlbmNlc1tr',
  'ZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8L3NwYW4+JythY3Rpb25zKGtleSxpLHZhbHVlKSsnPC9saT4nKS5qb2luKCcn',
  'KSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn6L+95YqgJykrJzwvc2VjdGlvbj4nOwogIGNvbnN0IHJvdXRlcz1wcmVmZXJlbmNlcy5y',
  'b3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytlc2Moci5zdG9yZSkrJyDCtyAnK2VzYyhyLm1ldGhvZCkrJzwvc3Ryb25nPjxicj5RUu+8',
  'micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIpKyc8L3NwYW4+JythY3Rpb25zKCdyb3V0ZXMnLGksci5zdG9yZSsn44O7JytyLm1ldGhv',
  'ZCkrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVmZXJlbmNlcy5sb2cubWFwKGU9Pic8ZGl2IGNsYXNzPSJlbnRyeSI+Jytlc2MoZGF0ZS5m',
  'b3JtYXQoZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+Jykuam9pbignJyk7CiAgYXBwLmlubmVySFRNTD0nPGgxPuioreWumjwvaDE+PHAgY2xh',
  'c3M9InN1YnRsZSI+44Ki44OX44Oq44OQ44O844K444On44OzIHYnK0FQUF9WRVJTSU9OKyc8L3A+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNl',
  'cycsJ+eZuumAgeWgtOaJgCcpK25hbWVzKCdtZXRob2RzJywn55m66YCB5pa55rOVJykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJv',
  'dXRlcyI+PGgyPueZuumAgeODq+ODvOODqzwvaDI+PHA+55m66YCB5aC05omA44O75pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnj',
  'gpLoqK3lrprjgZfjgb7jgZnjgII8L3A+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3JvdXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMn',
  'LC0xLCfnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnKSsnPC9zZWN0aW9uPjxkZXRhaWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+',
  '5pON5L2c44Ot44Kw77yIJytwcmVmZXJlbmNlcy5sb2cubGVuZ3RoKyfku7bvvIk8L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOC',
  'iuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCouOCr+OCu+OCuVVSTDwv',
  'aDI+JytidG4oJ2FjY2Vzcy1saW5rcycsJ+OCouOCr+OCu+OCuVVSTOOCkuihqOekuicpKyc8L3NlY3Rpb24+JzsKICBjb25zdCBjb3VudD1pdGVtcy5maWx0',
  'ZXIoaXRlbT0+aXRlbS5zYW1wbGUpLmxlbmd0aDsKICBhcHAuaW5zZXJ0QWRqYWNlbnRIVE1MKCdiZWZvcmVlbmQnLCc8c2VjdGlvbiBjbGFzcz0iY2FyZCBz',
  'ZXR0aW5ncy1yb3V0ZXMiPjxoMj7jgrXjg7Pjg5fjg6vjg4fjg7zjgr/vvIgnK2NvdW50Kyfku7bvvIk8L2gyPicrCiAgICAoY291bnQ8MjA/YnRuKCdzYW1w',
  'bGUtYWRkJywn44K144Oz44OX44Or44KSMjDku7bjgavjgZnjgosnKTonJykrKGNvdW50P2J0bignc2FtcGxlLWRlbGV0ZScsJ+OCteODs+ODl+ODq+OCkuWJ',
  'iumZpCcsJ2RhbmdlcicpOicnKSsnPC9zZWN0aW9uPicrCiAgICAnPHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Gu',
  '5a++5b+c6KGoPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrKHByZWZlcmVuY2VzLm1hcHBpbmdzPz9bXSkubWFwKChtLGkpPT4KICAgICAgJzxsaT48c3Bh',
  'bj4nK2VzYygobS5zb3VyY2U9PT0nYXJ0ZXJ5Jz8nQXJ0ZXJ5Jzon5qW95ZmoJykrJyDCtyAnK1ttLmZyb21NZXRob2QsbS5wYXR0ZXJuTmFtZV0uZmlsdGVy',
  'KEJvb2xlYW4pLmpvaW4oJyAvICcpKycg4oaSICcrbS5zdG9yZSsnIC8gJyttLm1ldGhvZCkrJzwvc3Bhbj4nKwogICAgICBzZXR0aW5nQnV0dG9uKCdlZGl0',
  'JywnbWFwcGluZ3MnLGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsJ21hcHBpbmdzJyxpLCfliYrpmaQnKSsnPC9saT4nKS5qb2luKCcnKSsn',
  'PC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdtYXBwaW5ncycsLTEsJ+WvvuW/nOOCkui/veWKoCcpKyc8L3NlY3Rpb24+Jyk7Cn0KYXN5bmMgZnVuY3Rp',
  'b24gdXBkYXRlU2FtcGxlRGF0YShvcGVyYXRpb24pewogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCd1',
  'cGRhdGVTYW1wbGUnLG9wZXJhdGlvbik7CiAgICBpZihyZXN1bHQuYWRkZWQpaXRlbXM9Wy4uLnJlc3VsdC5hZGRlZCwuLi5pdGVtc107CiAgICBlbHNlIGl0',
  'ZW1zPWl0ZW1zLmZpbHRlcihpdGVtPT4hcmVzdWx0LnJlbW92ZWQuaW5jbHVkZXMoaXRlbS5pZCkpOwogICAgZGlkU2F2ZShyZXN1bHQuYWRkZWQ/J+OCteOD',
  's+ODl+ODq+OCkui/veWKoOOBl+OBvuOBl+OBnyc6J+OCteODs+ODl+ODq+OCkuWJiumZpOOBl+OBvuOBl+OBnycpOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9u',
  'IHNob3dBY2Nlc3NMaW5rcygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlua3M9YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2Nv',
  'dW50IT09J2FkbWluJ3x8cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1cm47CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJl',
  'bD4nK2xhYmVsKyc8aW5wdXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNjKExPR0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVs',
  'Pic7CiAgc2hvdygn44Ki44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy44Gr5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE',
  '44CCPC9wPicrZmllbGQoJ+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfnmbrpgIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZv',
  'cihjb25zdCBpbnB1dCBvZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlpbnB1dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0',
  'LnNlbGVjdCgpKTsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlv',
  'bj0ic2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpm',
  'dW5jdGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5j',
  'ZXM7CiAgaWYoa2V5PT09J21hcHBpbmdzJylyZXR1cm4gZWRpdE1hcHBpbmcoYmFzZSxOdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLGFjdGlvbik7CiAg',
  'Y29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1iYXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVs',
  'PXtwbGFjZXM6J+eZuumAgeWgtOaJgCcsbWV0aG9kczon55m66YCB5pa55rOVJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmll',
  'bGQ9a2V5PT09J3BsYWNlcyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJh',
  'c2UpOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdzZXR0aW5ncy1kb3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlv',
  'bj09PSdzZXR0aW5ncy11cCc/LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFyZ2V0Pj1saXN0Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNv',
  'cnRlZD1bLi4ubGlzdF07CiAgICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFyZ2V0XV09W3NvcnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0',
  'dXJuIHBlcnNpc3Qoe1trZXldOnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mghuOCkuWkieabtCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVs',
  'ZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsnIMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hh',
  'bmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYoa2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0',
  'ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRs',
  'ZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7k',
  'vp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxh',
  'YmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1',
  'ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxl',
  'bmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLj',
  'gZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBj',
  'b25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHm',
  'lrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsKICAgIGNvbnN0IHN0ZXA9KGxhYmVsLG5hbWUsY2hlY2tlZCxy',
  'ZXF1aXJlZD1mYWxzZSk9Pic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9IicrbmFtZSsnIicrKGNoZWNrZWQ/JyBj',
  'aGVja2VkJzonJykrKHJlcXVpcmVkPycgZGlzYWJsZWQnOicnKSsnPicrbGFiZWwrKHJlcXVpcmVkPyfvvIjlv4XpoIjvvIknOicnKSsnPC9sYWJlbD4nOwog',
  'ICAgc2hvdyhlbnRyeT8n55m66YCB44Or44O844Or44KS5aSJ5pu0Jzon55m66YCB44Or44O844Or44KS6L+95YqgJywnPGZvcm0+JytmaWVsZHMrJzxsYWJl',
  'bD5RUueZu+mMsuaLheW9kzxzZWxlY3QgbmFtZT0icXJCeSI+JytvcHRpb25zKE9iamVjdC5lbnRyaWVzKHFyUm9sZXMpLGN1cnJlbnQucXJCeSkrJzwvc2Vs',
  'ZWN0PjwvbGFiZWw+PGZpZWxkc2V0PjxsZWdlbmQ+44K544OG44O844K/44K544Gu6YCy44G/5pa5PC9sZWdlbmQ+JysKICAgICAgc3RlcCgn5qKx5YyF5b6F',
  '44GhJywnd2FpdGluZycsdHJ1ZSx0cnVlKStzdGVwKCfnmbrpgIHlvoXjgaEnLCdwYWNrJyxjdXJyZW50LnBhY2spK3N0ZXAoJ+eZuumAgea4iOOBvycsJ2Rv',
  'bmUnLHRydWUsdHJ1ZSkrc3RlcCgn55m66YCB6YCa55+l5riI44G/Jywnbm90aWZ5JywhY3VycmVudC5za2lwTm90aWZpY2F0aW9uKSsKICAgICAgJzwvZmll',
  'bGRzZXQ+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3Jt',
  'KGZvcm09PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIs',
  'aSk9PmkhPT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/',
  '5ZCI44KP44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXtzdG9yZTp2YWx1ZXMuc3RvcmUs',
  'bWV0aG9kOnZhbHVlcy5tZXRob2QscXJCeTp2YWx1ZXMucXJCeSxwYWNrOmZvcm0uZWxlbWVudHMucGFjay5jaGVja2VkLAogICAgICAgIC4uLighZm9ybS5l',
  'bGVtZW50cy5ub3RpZnkuY2hlY2tlZD97c2tpcE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uo',
  'cm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1',
  'cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2',
  'YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBl',
  'PSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVu',
  'dHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign',
  '5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMubWFw',
  'KHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVwbGFj',
  'ZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQpmdW5jdGlvbiBlZGl0TWFwcGluZyhiYXNlLGluZGV4LGFj',
  'dGlvbil7CiAgY29uc3QgbWFwcGluZ3M9YmFzZS5tYXBwaW5ncz8/W10sIGVudHJ5PW1hcHBpbmdzW2luZGV4XTsKICBjb25zdCBzYXZlPW5leHQ9PmNvbW1p',
  'dCh7bWFwcGluZ3M6bmV4dH0sJ+WvvuW/nOihqOOCkuabtOaWsOOBl+OBvuOBl+OBnycsey4uLmJhc2UsbWFwcGluZ3N9KTsKICBpZihhY3Rpb249PT0nc2V0',
  'dGluZ3MtZGVsZXRlJyl7CiAgICBjb25maXJtQWN0aW9uKCflr77lv5zjgpLliYrpmaQnLCc8cD7jgZPjga7lr77lv5zjgpLliYrpmaTjgZfjgb7jgZnjgII8',
  'L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+c2F2ZShtYXBwaW5ncy5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCkpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3Qg',
  'cm91dGVzPWJhc2Uucm91dGVzOwogIGlmKCFyb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabj',
  'gY/jgaDjgZXjgYTjgIInKTsKICBzaG93KCfnmbrpgIHjga7lr77lv5zooagnLCc8Zm9ybT48bGFiZWw+6YCj5pC65YWDPHNlbGVjdCBuYW1lPSJzb3VyY2Ui',
  'Picrb3B0aW9ucyhbWydpbnN0cnVtZW50Jywn5qW95Zmo44Ki44OX44OqJ10sWydhcnRlcnknLCdBcnRlcnknXV0sZW50cnk/LnNvdXJjZT8/J2luc3RydW1l',
  'bnQnKSsnPC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoWwogICAgWyflhYPjga7nmbrpgIHmlrnms5UnLCdmcm9tTWV0aG9kJyxlbnRyeT8uZnJvbU1l',
  'dGhvZF0sWyflhYPjga7pgIHmlpnjg5Hjgr/jg7zjg7MnLCdwYXR0ZXJuTmFtZScsZW50cnk/LnBhdHRlcm5OYW1lXV0pKwogICAgJzxsYWJlbD7nmbrpgIHn',
  'rqHnkIbjga7nmbrpgIHloLTmiYDjg7vnmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlIiByZXF1aXJlZD4nK29wdGlvbnMoW1snJywn6YG45oqe44GX',
  '44Gm44GP44Gg44GV44GEJ10sLi4ucm91dGVzLm1hcCgocixpKT0+W1N0cmluZyhpKSxyLnN0b3JlKycgLyAnK3IubWV0aG9kXSldLAogICAgICBTdHJpbmco',
  'cm91dGVzLmZpbmRJbmRleChyPT5yLnN0b3JlPT09ZW50cnk/LnN0b3JlJiZyLm1ldGhvZD09PWVudHJ5Py5tZXRob2QpKSkrJzwvc2VsZWN0PjwvbGFiZWw+',
  'PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3JtPT57',
  'CiAgICBjb25zdCB7c291cmNlLGZyb21NZXRob2QscGF0dGVybk5hbWUscm91dGV9PU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwog',
  'ICAgY29uc3Qge3N0b3JlLG1ldGhvZH09cm91dGVzW051bWJlcihyb3V0ZSldOwogICAgY29uc3QgdmFsdWU9e3NvdXJjZSxmcm9tTWV0aG9kOmZyb21NZXRo',
  'b2QudHJpbSgpLHBhdHRlcm5OYW1lOnBhdHRlcm5OYW1lLnRyaW0oKSxzdG9yZSxtZXRob2R9OwogICAgcmV0dXJuIHNhdmUoZW50cnk/bWFwcGluZ3MubWFw',
  'KChtLGkpPT5pPT09aW5kZXg/dmFsdWU6bSk6Wy4uLm1hcHBpbmdzLHZhbHVlXSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29uc3Qg',
  'c2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0',
  'ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5hbWUp',
  'LmluY2x1ZGVzKHNlYXJjaCkpCiAgICAuc29ydCgoYSxiKT0+TnVtYmVyKCEhYi5zYW1wbGUpLU51bWJlcighIWEuc2FtcGxlKSk7CiAgZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMn',
  'KS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG',
  '5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+',
  'bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKICByZW5kZXJI',
  'aXN0b3J5KCk7Cn0KZnVuY3Rpb24gZmxhc2godGV4dCl7CiAgbm90aWNlLnRleHRDb250ZW50PXRleHQ7CiAgY2xlYXJUaW1lb3V0KG5vdGljZVRpbWVyKTsK',
  'ICBub3RpY2VUaW1lcj1zZXRUaW1lb3V0KCgpPT5ub3RpY2UudGV4dENvbnRlbnQ9JycsMzMwMCk7Cn0KZnVuY3Rpb24gc2hvdyh0aXRsZSxib2R5KXsKICBj',
  'b25zdCBvcGVuID0gZGlhbG9nLm9wZW47CiAgZGlhbG9nLmlubmVySFRNTD1gPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgyIGlkPSJkaWFsb2ctdGl0bGUiPiR7',
  'dGl0bGV9PC9oMj4ke2J0bignY2xvc2UnLCfplonjgZjjgosnKX08L2Rpdj4ke2JvZHl9PHAgY2xhc3M9ImVycm9yIiByb2xlPSJhbGVydCI+PC9wPmA7CiAg',
  'aWYoIW9wZW4pIGRpYWxvZy5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiBpdGVtSW5mbyhpdGVtKXtyZXR1cm4gYDxwPiR7ZXNjKGl0ZW0ubmFtZSl9IMK3ICR7',
  'ZXNjKGl0ZW0uY29kZSl9PGJyPiR7ZXNjKGl0ZW0uc3RvcmUpfTwvcD5gO30KZnVuY3Rpb24gZm9ybUZpZWxkcyhmaWVsZHMpe3JldHVybiBmaWVsZHMubWFw',
  'KChbbGFiZWwsbmFtZSx2YWx1ZSxjaG9pY2VzXSk9PmA8bGFiZWw+JHtsYWJlbH0ke2Nob2ljZXM/YDxzZWxlY3QgbmFtZT0iJHtuYW1lfSI+JHtvcHRpb25z',
  'KGNob2ljZXMubWFwKHM9PltzLHNdKSx2YWx1ZSl9PC9zZWxlY3Q+YDpgPGlucHV0IG5hbWU9IiR7bmFtZX0iIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiBtYXhs',
  'ZW5ndGg9IiR7bmFtZT09PSdwaG90b1VybCc/MjA0ODoxMDB9IiAke1snY29kZScsJ25hbWUnLCdtZXRob2QnXS5pbmNsdWRlcyhuYW1lKT8ncmVxdWlyZWQn',
  'OicnfT5gfTwvbGFiZWw+YCkuam9pbignJyk7fQpjb25zdCBjb25maWd1cmVkUGxhY2VzPSgpPT5wcmVmZXJlbmNlcy5wbGFjZXMuZmlsdGVyKHN0b3JlPT5w',
  'cmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSkpOwpjb25zdCBjb25maWd1cmVkTWV0aG9kcz1zdG9yZT0+cHJlZmVy',
  'ZW5jZXMubWV0aG9kcy5maWx0ZXIobWV0aG9kPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSYmcm91dGUubWV0',
  'aG9kPT09bWV0aG9kKSk7CmZ1bmN0aW9uIGVkaXQoaXRlbSxkcmFmdCxzdWdnZXN0aW9uKXsKICBjb25zdCB4PWl0ZW18fGRyYWZ0fHx7fTsKICBpZighaXRl',
  'bSYmIXByZWZlcmVuY2VzLnJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumAgeODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOB',
  'j+OBoOOBleOBhOOAgicpOwogIGNvbnN0IGxvY2F0aW9ucz1bLi4ubmV3IFNldChbLi4uY29uZmlndXJlZFBsYWNlcygpLC4uLihpdGVtPy5zdG9yZT9baXRl',
  'bS5zdG9yZV06W10pXSldOwogIGNvbnN0IHN1Z2dlc3RlZD1zdWdnZXN0aW9uPy5zdG9yZTsKICBzaG93KGl0ZW0/J+eZuumAgeS+nemgvOOCkue3qOmbhic6',
  'ZHJhZnQ/J+alveWZqOeuoeeQhuOBi+OCieeZuumAgeS+nemgvOOCkueZu+mMsic6J+eZuumAgeS+nemgvOOCkui/veWKoCcsYDxmb3JtIGlkPSJlZGl0LWZv',
  'cm0iPgogICR7ZHJhZnQ/YDxwPuWHuuiNt+eVquWPtyAke2VzYyhkcmFmdC5zb3VyY2VPcmRlcklkKX0ke2RyYWZ0Lm1ldGhvZD8nIMK3IOWFg+OBrueZuumA',
  'geaWueazlSAnK2VzYyhkcmFmdC5tZXRob2QpOicnfTwvcD5gOicnfQogICR7Zm9ybUZpZWxkcyhbWyfllYblk4FJRCcsJ2NvZGUnLHguY29kZV0sWyfllYbl',
  'k4HlkI0nLCduYW1lJyx4Lm5hbWVdLFsn6LKp5aOy5YWIJywncGxhdGZvcm0nLHgucGxhdGZvcm0/P3BsYXRmb3Jtc1swXSxbLi4ubmV3IFNldChbLi4ucGxh',
  'dGZvcm1zLC4uLih4LnBsYXRmb3JtP1t4LnBsYXRmb3JtXTpbXSldKV1dLFsn55m66YCB5aC05omAJywnc3RvcmUnLGl0ZW0/LnN0b3JlPz9zdWdnZXN0ZWQs',
  'ZHJhZnQmJiFzdWdnZXN0ZWQ/WycnLC4uLmxvY2F0aW9uc106bG9jYXRpb25zXSxbJ+eZuumAgeaWueazlScsJ21ldGhvZCcseC5tZXRob2QsW11dLFsn6YCB',
  '5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHgucGF0dGVybk5hbWVdLFsn5ZWG5ZOB5YaZ55yfVVJM77yI5Lu75oSP77yJJywn',
  'cGhvdG9VcmwnLHgucGhvdG9VcmxdLFsn5L+d566h5aC05omA77yI5Lu75oSP77yJJywnbG9jYXRpb24nLHgubG9jYXRpb25dXSl9CiAgPHAgaWQ9ImZsb3ct',
  'cHJldmlldyIgY2xhc3M9InN1YnRsZSI+PC9wPgogIDxsYWJlbD7nmbrpgIHjg6Hjg6LvvIjku7vmhI/vvIk8dGV4dGFyZWEgbmFtZT0iaW5zdHJ1Y3Rpb25z',
  'IiBtYXhsZW5ndGg9IjEwMDAiIHJvd3M9IjIiPiR7ZXNjKHguaW5zdHJ1Y3Rpb25zKX08L3RleHRhcmVhPjwvbGFiZWw+CiAgPGJ1dHRvbiBjbGFzcz0icHJp',
  'bWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgY29uc3QgcGxhY2U9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tu',
  'YW1lPXN0b3JlXScpOwogIGNvbnN0IG1ldGhvZD1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9bWV0aG9kXScpOwogIGNvbnN0IHNlbGVjdGVkRmxvdz0o',
  'KT0+aXRlbSYmcGxhY2UudmFsdWU9PT1pdGVtLnN0b3JlJiZtZXRob2QudmFsdWU9PT1pdGVtLm1ldGhvZD9pdGVtLmZsb3c6cHJlZmVyZW5jZXMucm91dGVz',
  'LmZpbmQocj0+ci5zdG9yZT09PXBsYWNlLnZhbHVlJiZyLm1ldGhvZD09PW1ldGhvZC52YWx1ZSk7CiAgY29uc3Qgc2hvd0Zsb3c9KCk9Pntjb25zdCBmbG93',
  'PXNlbGVjdGVkRmxvdygpO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZmxvdy1wcmV2aWV3JykudGV4dENvbnRlbnQ9Zmxvdz8nUVLvvJonK3FyUm9sZXNbZmxv',
  'dy5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChmbG93KTonJzt9OwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29uZmln',
  'dXJlZE1ldGhvZHMocGxhY2UudmFsdWUpOwogICAgaWYoZHJhZnQmJmNob2ljZXMubGVuZ3RoIT09MSljaG9pY2VzLnVuc2hpZnQoJycpOwogICAgaWYoaXRl',
  'bSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVlKWNob2ljZXMucHVzaChpdGVtLm1ldGhvZCk7CiAgICBjb25zdCBzZWxlY3RlZD1pdGVtPy5zdG9yZT09PXBs',
  'YWNlLnZhbHVlP2l0ZW0ubWV0aG9kOnN1Z2dlc3RlZD09PXBsYWNlLnZhbHVlP3N1Z2dlc3Rpb24/Lm1ldGhvZDp1bmRlZmluZWQ7CiAgICBtZXRob2QuaW5u',
  'ZXJIVE1MPW9wdGlvbnMoWy4uLm5ldyBTZXQoY2hvaWNlcyldLm1hcCh2PT5bdix2XSksc2VsZWN0ZWQpOwogICAgc2hvd0Zsb3coKTsKICB9OwogIHBsYWNl',
  'LmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsc2hvd0Zsb3cpOwog',
  'IGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3BsYWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQogIHVwZGF0ZU1ldGhvZHMoKTsKICBo',
  'YW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBGb3JtRGF0YShmb3JtKV0ubWFwKChb',
  'a2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJpbSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVlcy5tZXRob2Q9bWV0aG9kLnZhbHVl',
  'OwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFsdWVzLm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0aHJvdyBFcnJvcign5ZWG5ZOBSUTj',
  'g7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5XjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7',
  'CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O844Or44KS6Kit5a6a44GX44Gm44GP',
  '44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMuZmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAgaWYodmFsdWVzLnBob3RvVXJsJiYh',
  'c2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRocm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8gaHR0cHM6Ly8g44Gn5aeL44KB44Gm',
  '44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMuc3RvcmV8fGl0ZW0ubWV0aG9kIT09',
  'dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBuZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJvdXRlP251bGw6aXRlbS5xcixzdGF0',
  'ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFsdWVzLGlkOmNyeXB0by5yYW5kb21V',
  'VUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5',
  'bmMoKT0+e2NvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9yZGVySWQsbmV4dCk7CiAgICAgICAg',
  'YWNjZXB0SXRlbShyZXN1bHQuaXRlbSxyZXN1bHQuZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOCkuihqOekuuOBl+OBvuOBl+OBnyc6',
  'J+alveWZqOeuoeeQhuOBrueZuumAgeS+nemgvOOCkueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAgcGVuZGluZ0ltcG9ydD1udWxsOwog',
  'ICAgICBnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGlmKGl0ZW0pYXdhaXQgc2F2ZUVkaXQoaXRlbSx2YWx1',
  'ZXMpOwogICAgZWxzZSBhd2FpdCBwdXQobmV4dCwn55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRpdCcpOwogICAgaWYoIWl0ZW0pe2Zp',
  'bHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rpb24gaGFuZGxlRm9ybShoYW5kbGVy',
  'KXsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGV2ZW50',
  'PT57CiAgICBldmVudC5wcmV2ZW50RGVmYXVsdCgpOwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1pdD1mb3JtLnF1ZXJ5U2VsZWN0b3Io',
  'J2J1dHRvblt0eXBlPXN1Ym1pdF0nKTsKICAgIHN1Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRD',
  'b250ZW50PScnOwogICAgdHJ5e2F3YWl0IGhhbmRsZXIoZm9ybSk7fWNhdGNoKGVycm9yKXsKICAgICAgY29uc3QgbWVzc2FnZT1lcnJvci5tZXNzYWdlfHwn',
  '5pON5L2c44Gr5aSx5pWX44GX44G+44GX44Gf44CCJzsKICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRD',
  'b250ZW50PW1lc3NhZ2U7CiAgICAgIGVsc2UgZmxhc2gobWVzc2FnZSk7CiAgICB9CiAgICBmaW5hbGx5e3N1Ym1pdC5kaXNhYmxlZD1mYWxzZTt9CiAgfSk7',
  'Cn0KZnVuY3Rpb24gY2FsbChtZXRob2QsLi4uYXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgIGdvb2dsZS5zY3Jp',
  'cHQucnVuLndpdGhTdWNjZXNzSGFuZGxlcihyZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChFcnJvcihlcnJvci5tZXNzYWdlfHwn',
  '6YCa5L+h44Gr5aSx5pWX44GX44G+44GX44Gf44CCJykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5jdGlvbiBkaWRTYXZlKHRleHQpewog',
  'IGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpOwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0aW5nKHRhc2sp',
  'ewogIHNhdmluZz10cnVlO3dyaXRlU2VxdWVuY2UrKzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1mYWxzZTt9Cn0KY29uc3QgZmllbGRM',
  'YWJlbHM9e2NvZGU6J+WVhuWTgUlEJyxuYW1lOifllYblk4HlkI0nLHBsYXRmb3JtOifosqnlo7LlhYgnLHN0b3JlOifnmbrpgIHloLTmiYAnLG1ldGhvZDon',
  '55m66YCB5pa55rOVJywKICBwYXR0ZXJuTmFtZTon6YCB5paZ44OR44K/44O844OzJyxsb2NhdGlvbjon5L+d566h5aC05omAJyxpbnN0cnVjdGlvbnM6J+eZ',
  'uumAgeODoeODoicscGhvdG9Vcmw6J+WVhuWTgeWGmeecn1VSTCcscm91dGU6J+eZuumAgeODq+ODvOODq+ODu+OCueODhuODvOOCv+OCueODu1FS55S75YOP',
  'JywKICBwbGFjZXM6J+eZuumAgeWgtOaJgOS4gOimpycsbWV0aG9kczon55m66YCB5pa55rOV5LiA6KanJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODq+S4gOim',
  'pycsbWFwcGluZ3M6J+eZuumAgeOBruWvvuW/nOihqCcscXI6J1FS55S75YOPJ307CmZ1bmN0aW9uIGNvbmZsaWN0Q2hvaWNlcyhmaWVsZHMsbGF0ZXN0LG1p',
  'bmUpewogIGNvbnN0IHNlY3Rpb249ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnc2VjdGlvbicpOwogIGNvbnN0IGRlc2NyaWJlPXZhbHVlPT52YWx1ZT09bnVs',
  'bHx8dmFsdWU9PT0nJz8n77yI56m65qyE77yJJzpBcnJheS5pc0FycmF5KHZhbHVlKQogICAgP3ZhbHVlLm1hcChyb3c9PnR5cGVvZiByb3chPT0nb2JqZWN0',
  'Jz9yb3c6cm93LnNvdXJjZT9bcm93LnNvdXJjZSxyb3cuZnJvbU1ldGhvZCxyb3cucGF0dGVybk5hbWUscm93LnN0b3JlLHJvdy5tZXRob2RdLmZpbHRlcihC',
  'b29sZWFuKS5qb2luKCcgLyAnKTpyb3cuc3RvcmUrJyAvICcrcm93Lm1ldGhvZCsnIC8gJytxclJvbGVzW3Jvdy5xckJ5XSsnIC8gJytmbG93TGFiZWwocm93',
  'KSkuam9pbign44CBJykKICAgIDpTdHJpbmcodmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1MPSc8aDM+5Yil44Gu56uv5pyr44Gn5pu05paw44GV44KM44G+',
  '44GX44GfPC9oMz48cD7poIXnm67jgZTjgajjgavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+JwogICAgK2ZpZWxkcy5tYXAo',
  'ZmllbGQ9Pic8bGFiZWw+JytmaWVsZExhYmVsc1tmaWVsZF0KICAgICAgKyc8c2VsZWN0PjxvcHRpb24gdmFsdWU9ImxhdGVzdCI+5pyA5paw44KS5q6L44GZ',
  'PC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0ibWluZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55SoPC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJlbD4nCiAgICAgICso',
  'ZmllbGQ9PT0ncm91dGUnPyc8cCBjbGFzcz0ic3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vjg7zjg6vjgpLpgannlKjjgZnjgovjgajmorHljIXlvoXjgaHj',
  'gavmiLvjgorjgIHnmbvpjLLmuIjjgb9RUuOBr+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4nCiAgICAgICAgOmZpZWxkPT09J3FyJz8nPHAgY2xhc3M9InN1',
  'YnRsZSI+5pyA5paw44GuUVLnlLvlg4/jgajjgIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7jganjgaHjgonjgpLmrovjgZnjgYvpgbjmip7jgZfjgb7jgZnj',
  'gII8L3A+JwogICAgICAgIDonPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVzY3JpYmUobGF0ZXN0W2ZpZWxkXSkpKyc8YnI+6Ieq5YiG77ya',
  'Jytlc2MoZGVzY3JpYmUobWluZVtmaWVsZF0pKSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJidXR0b24i',
  'PumBuOaKnuOCkumBqeeUqDwvYnV0dG9uPic7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLmJlZm9yZShzZWN0aW9uKTsKICBzZWN0aW9uLnF1',
  'ZXJ5U2VsZWN0b3IoJ3NlbGVjdCcpLmZvY3VzKCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJlc29sdmU9PnsKICAgIGNvbnN0IGRpc21pc3NlZD0oKT0+e3Nl',
  'Y3Rpb24ucmVtb3ZlKCk7cmVzb2x2ZShudWxsKTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQse29uY2U6dHJ1ZX0p',
  'OwogICAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAgICAgIGNvbnN0IGNob2ljZXM9T2JqZWN0LmZyb21FbnRyaWVz',
  'KFsuLi5zZWN0aW9uLnF1ZXJ5U2VsZWN0b3JBbGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxpbmRleCk9PltmaWVsZHNbaW5kZXhdLHNlbGVjdC52YWx1ZV0p',
  'KTsKICAgICAgZGlhbG9nLnJlbW92ZUV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQpOwogICAgICBzZWN0aW9uLnJlbW92ZSgpOwogICAgICByZXNv',
  'bHZlKGNob2ljZXMpOwogICAgfTsKICB9KTsKfQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNlLHZhbHVlcyk9Pk9iamVjdC5mcm9tRW50cmllcyhPYmplY3Qu',
  'ZW50cmllcyh2YWx1ZXMpLmZpbHRlcigoW2ZpZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5KGJhc2VbZmllbGRdPz8nJykhPT1KU09OLnN0cmluZ2lmeSh2',
  'YWx1ZT8/JycpKSk7CmFzeW5jIGZ1bmN0aW9uIGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhiYXNlLGNo',
  'YW5nZXMpOwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5rZXlzKHBhdGNoKS5t',
  'YXAoZmllbGQ9PltmaWVsZCxiYXNlW2ZpZWxkXV0pKTsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdzZXR0aW5n',
  'c1VwZGF0ZScsc2V0dGluZ3NWZXJzaW9uLHBhdGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIHNldHRpbmdzVmVy',
  'c2lvbj1yZXNwb25zZS52ZXJzaW9uOwogICAgICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJlbmNlcywuLi5yZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpE',
  'YXRlLm5vdygpLHRleHR9LC4uLnByZWZlcmVuY2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUoT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD90ZXh0OifmnIDm',
  'lrDjga7oqK3lrprjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgaWYoIWRpYWxvZy5vcGVuKXNob3coJ+io',
  'reWumuOBruertuWQiOOCkuino+axuicsJycpOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhyZXNwb25zZS5jb25mbGljdHMs',
  'cmVzcG9uc2Uuc2V0dGluZ3MscGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiByZXNwb25zZS5jb25m',
  'bGljdHMpewogICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICBiZWZvcmVbZmllbGRdPXJl',
  'c3BvbnNlLnNldHRpbmdzW2ZpZWxkXTsKICAgICAgfQogICAgfQogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNhdmVFZGl0KGl0ZW0sdmFsdWVzKXsKICBjb25z',
  'dCB7ZmxvdywuLi5lZGl0YWJsZX09dmFsdWVzOwogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoaXRlbSxlZGl0YWJsZSk7CiAgbGV0IGJlZm9yZT17Li4u',
  'aXRlbX07CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ29yZGVy',
  'VXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQscGF0Y2h9LCdlZGl0JyxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAg',
  'ICAgICBhY2NlcHRJdGVtKHJlc3BvbnNlLE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/J+eZuumAgeS+nemgvOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+ac',
  'gOaWsOOBruWGheWuueOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBjb25zdCBmaWVsZHM9cmVzcG9uc2Uu',
  'Y29uZmxpY3RzLmluY2x1ZGVzKCdyb3V0ZScpP3Jlc3BvbnNlLmNvbmZsaWN0cy5maWx0ZXIoZmllbGQ9PmZpZWxkIT09J3N0b3JlJyYmZmllbGQhPT0nbWV0',
  'aG9kJyk6cmVzcG9uc2UuY29uZmxpY3RzOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhmaWVsZHMscmVzcG9uc2UuaXRlbSxw',
  'YXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIGZpZWxkcyl7CiAgICAgICAgaWYoZmllbGQ9PT0ncm91',
  'dGUnKXsKICAgICAgICAgIGlmKGNob2ljZXMucm91dGU9PT0nbGF0ZXN0Jyl7ZGVsZXRlIHBhdGNoLnN0b3JlO2RlbGV0ZSBwYXRjaC5tZXRob2Q7fQogICAg',
  'ICAgICAgZWxzZSB7cGF0Y2guc3RvcmU9ZWRpdGFibGUuc3RvcmU7cGF0Y2gubWV0aG9kPWVkaXRhYmxlLm1ldGhvZDt9CiAgICAgICAgICBmb3IoY29uc3Qg',
  'bmFtZSBvZiBbJ3N0b3JlJywnbWV0aG9kJywnc3RhdGUnLCdzdGF0ZVJldmlzaW9uJywncXJSZXZpc2lvbiddKWJlZm9yZVtuYW1lXT1yZXNwb25zZS5pdGVt',
  'W25hbWVdOwogICAgICAgIH1lbHNlewogICAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAg',
  'ICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5pdGVtW2ZpZWxkXTsKICAgICAgICB9CiAgICAgIH0KICAgIH0KICB9KTsKfQpmdW5jdGlvbiBhY2NlcHRJdGVt',
  'KGl0ZW0sdGV4dCl7CiAgaXRlbXM9W2l0ZW0sLi4uaXRlbXMuZmlsdGVyKGk9PmkuaWQhPT1pdGVtLmlkKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3Jl',
  'YXRlZCk7CiAgZGlkU2F2ZSh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0LG9wZXJhdGlvbj0ndHJhbnNpdGlvbicsYmVmb3JlKXsKICBp',
  'ZihvcGVyYXRpb249PT0ndHJhbnNpdGlvbid8fG9wZXJhdGlvbj09PSd1bmRvJyl7CiAgICB0cnl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsK',
  'ICAgICAgICBjb25zdCBzYXZlZD1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHN0YXRlOml0ZW0uc3RhdGUsaGlz',
  'dG9yeUluZGV4Oml0ZW0uaGlzdG9yeUluZGV4fSxvcGVyYXRpb24sYmVmb3JlLGFzV29ya2VyKCkpOwogICAgICAgIGlmKCFmaWx0ZXJzW2ZpbHRlcl1bMV0o',
  'c2F2ZWQpKWZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzpzYXZlZC5zdGF0ZT09PSd3YWl0aW5nJz8nb3Blbic6c2F2ZWQuc3RhdGU7CiAgICAgICAgYWNj',
  'ZXB0SXRlbShzYXZlZCx0ZXh0KTsKICAgICAgfSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihlcnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzj',
  'gZfnm7TjgZfjgabjgY/jgaDjgZXjgYQnKSl7CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVl',
  'KTsKICAgICAgfQogICAgICB0aHJvdyBlcnJvcjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwo',
  'J29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3Qg',
  'dGl0bGU9cm9sZT09PSdhZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVt',
  'Lm5hbWUsaXRlbS5zdG9yZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20v',
  'bWFjcm9zL3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYydd',
  'LmpvaW4oJ1xuJyk7CiAgY29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93',
  'KCdMSU5F44Gn5YWx5pyJJywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH',
  '56ugPHRleHRhcmVhIHJvd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xh',
  'c3M9InNoYXJlLWxpbmsiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovj',
  'gY88L2E+JytidG4oJ2NvcHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3Rv',
  'cigndGV4dGFyZWEnKTsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycs',
  'YXN5bmMoKT0+ewogICAgZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2Fp',
  'dCBuYXZpZ2F0b3IuY2xpcGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7',
  'ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43k',
  'vZzjgafjgrPjg5Tjg7zjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFu',
  'ZGxlcil7CiAgc2hvdyh0aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVs',
  'fTwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5',
  'PT09J3dvcmtlcic/J+euoeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1J',
  'bmZvKGl0ZW0pfTxmb3JtPjxsYWJlbD5RUuOCs+ODvOODieOBruOCueOCr+ODquODvOODs+OCt+ODp+ODg+ODiO+8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBN',
  'QuOBvuOBp++8iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFnZSIgYWNjZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJl',
  'ZD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwog',
  'IGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmlsZT1mb3JtLmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2lt',
  'YWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMoZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1',
  'IE1C5Lul5LiL44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdh',
  'aXQgY3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3NlKCk7fQogICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OC',
  'k+OBp+OBl+OBn+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAg',
  'ICAgY29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIo',
  'KTsKICAgICAgICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0cmluZyhyZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIu',
  'b25lcnJvcj0oKT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJl',
  'YWRBc0RhdGFVUkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBsZXQgYmVmb3JlPWl0ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3Vs',
  'dD1hd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZlcnNpb24sZmlsZS50eXBlLGJhc2U2NCxiZWZvcmUsYXNXb3JrZXIoKSk7CiAgICAgICAg',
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
  'dHVybjt9CiAgaWYobmFtZT09PSdhY2Nlc3MtbGlua3MnKXthd2FpdCBzaG93QWNjZXNzTGlua3MoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxlLWFk',
  'ZCcpe2F3YWl0IHVwZGF0ZVNhbXBsZURhdGEoJ2FkZCcpO3JldHVybjt9CiAgaWYobmFtZT09PSdzYW1wbGUtZGVsZXRlJyl7CiAgICBjb25maXJtQWN0aW9u',
  'KCfjgrXjg7Pjg5fjg6vjgpLliYrpmaQnLCc8cD7jgrXjg7Pjg5fjg6vjga7kvp3poLzjgajlsaXmrbTjgpLliYrpmaTjgZfjgb7jgZnjgII8L3A+Jywn44K1',
  '44Oz44OX44Or44KS5YmK6Zmk44GZ44KLJywoKT0+dXBkYXRlU2FtcGxlRGF0YSgnZGVsZXRlJykpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J2Fk',
  'ZCcpe2VkaXQoKTtyZXR1cm47fQogIGlmKCFpdGVtKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09',
  'PSdxcicpe2ltYWdlKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1cGxv',
  'YWQnJiZpdGVtLmZsb3cucXJCeT09PXJvbGUpe3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5kbycpewogICAgY29uc3QgaGlzdG9yeUlu',
  'ZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCk7CiAgICBpZihoaXN0b3J5SW5kZXg9PT11bmRvSW5kZXgoaXRlbSkpewogICAgICBjb25zdCBwcmV2',
  'aW91cz1pdGVtLnN0YXR1c0hpc3RvcnlbaGlzdG9yeUluZGV4XS5mcm9tOwogICAgICBjb25maXJtQWN0aW9uKCfnmbrpgIHmk43kvZzjgpLlj5bjgormtojj',
  'gZknLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOBk+OBruaTjeS9nOOCkuWPluOCiua2iOOBl+OAgeOAjCR7c3RhdGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfj',
  'gb7jgZnjgII8L3A+YCwn5Y+W44KK5raI44GZJywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3VzLGhpc3RvcnlJbmRleH0sJ+aTjeS9nOOCkuWPluOC',
  'iua2iOOBl+OBvuOBl+OBnycsJ3VuZG8nLGl0ZW0pKTsKICAgIH0KICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdzaGlwJyYmbmVlZHNRcihpdGVtKSl7',
  'Zmxhc2goJ+WFiOOBqycrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0rJ+OBjFFS55S75YOP44KS55m76Yyy44GX44Gm44GP44Gg44GV44GEJyk7cmV0dXJuO30K',
  'ICBjb25zdCBbbmV4dCx0aXRsZSxsYWJlbF09dHJhbnNpdGlvbnNbbmFtZV07CiAgaWYobmFtZT09PSdwYWNrJyl7YXdhaXQgcHV0KHsuLi5pdGVtLHN0YXRl',
  'Om5leHR9LCfnmbrpgIHlvoXjgaHjgavjgZfjgb7jgZfjgZ8nLCd0cmFuc2l0aW9uJyxpdGVtKTtyZXR1cm47fQogIGNvbnN0IHByb21wdD1uYW1lPT09J25v',
  'dGlmeSc/J+iyqeWjsuOCteOCpOODiOOBp+eZuumAgemAmuefpeOCkumAgeS/oea4iOOBv+OBp+OBmeOBi++8nyc6bmFtZT09PSdzaGlwJz8ocG9zdChpdGVt',
  'KT8n44GT44Gu5ZWG5ZOB44KS44Od44K544OI44Gr5oqV5Ye944GX44G+44GX44Gf44GL77yfJzon44GT44Gu5ZWG5ZOB44Gu55m66YCB44Gv5a6M5LqG44GX',
  '44G+44GX44Gf44GL77yfJyk6J+OBk+OBrueZuumAgeS+nemgvOOCkuOCreODo+ODs+OCu+ODq+OBl+OBvuOBmeOBi++8nyc7CiAgY29uZmlybUFjdGlvbih0',
  'aXRsZSxgJHtpdGVtSW5mbyhpdGVtKX08cD4ke3Byb21wdH08L3A+YCxsYWJlbCwoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LGAke3N0YXRlc1tuZXh0',
  'XX3jgavjgZfjgb7jgZfjgZ9gLCd0cmFuc2l0aW9uJyxpdGVtKSk7Cn0KY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxsJyk7CmNv',
  'bnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7CiAgaXRl',
  'bXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICBwcmVm',
  'ZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpLC4uLnJlc3VsdC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZz8/W119Owp9CmFz',
  'eW5jIGZ1bmN0aW9uIHN5bmMobWFudWFsPWZhbHNlKXsKICBpZighYWNjb3VudHx8c2F2aW5nfHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9wZW4pcmV0',
  'dXJuOwogIGNvbnN0IHNlcXVlbmNlPXdyaXRlU2VxdWVuY2UsIGFjdGl2ZUtleT1rZXk7CiAgcmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7CiAgICBj',
  'b25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGlmKGFjY291bnQmJmFjdGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0ZVNlcXVl',
  'bmNlJiYhc2F2aW5nJiYhZGlhbG9nLm9wZW4pewogICAgICByZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGNv',
  'bnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0ocmVzdWx0',
  'LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQubG9nPz9w',
  'cmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/LmlkIT09',
  'J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5jU3RhdHVz',
  'LnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3luY1N0YXR1',
  'cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgZmluYWxs',
  'eXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNpZ25PdXQo',
  'KXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdOwogIHNlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgdHJ5e2xvY2Fs',
  'U3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fQogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBs',
  'YWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKfQphc3luYyBmdW5j',
  'dGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291',
  'bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50O2ZpbHRlcj0nYWxsJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0OwogICAgdXNlU25h',
  'cHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25TdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpOwogICAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVt',
  'KExPR0lOX1NUT1JBR0Usa2V5KTt9Y2F0Y2goZXJyb3Ipe30KICAgIHNoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5o',
  'aWRkZW49ZmFsc2U7CiAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwog',
  'ICAgb3BlbkltcG9ydCgpOwogICAgcmV0dXJuIHRydWU7CiAgfWNhdGNoKGVycm9yKXsKICAgIHNpZ25PdXQoKTsKICAgIHJldHVybiBmYWxzZTsKICB9Cn0K',
  'ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpe2dvb2dsZS5zY3JpcHQu',
  'aGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO3NpZ25PdXQoKTt9fSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRkRXZlbnRMaXN0ZW5l',
  'cignY2xpY2snLCgpPT5zeW5jKHRydWUpKTsKcm9sZXMuZm9yRWFjaChuYW1lPT5kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKS5hZGRFdmVudExp',
  'c3RlbmVyKCdjbGljaycsKCk9PnsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9sZT1uYW1lO2ZpbHRl',
  'cj0nYWxsJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBw',
  'LmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFk',
  'ZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGlt',
  'aXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0',
  'YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVu',
  'Y3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0',
  'IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5',
  'JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNh',
  'dGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJ',
  'bXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3BheWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29u',
  'c3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51bGw7CiAgY29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixw',
  'YXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Y29uZmlndXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumAgeWgtOaJ',
  'gOOCkumBuOaKniddLC4uLnJvdXRlU3RvcmVzLm1hcCh2PT5bdix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVsdD0obnVt',
  'YmVyLGluZGV4KT0+YXNzaWdubWVudD8uW251bWJlci0xXT8uW2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVuZ3RoOnBh',
  'eWxvYWQucGFyY2VsQ291bnR9LChfLGluZGV4KT0+ewogICAgY29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsKICAgIGNv',
  'bnN0IHF1YW50aXRpZXM9cGF5bG9hZC5pdGVtcy5tYXAoKGl0ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSksIGxhYmVs',
  'PWVzYyhpdGVtLmxhYmVsKyfvvIjlhagnK2l0ZW0ucXVhbnRpdHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7CiAgICAg',
  'IHJldHVybiBpc01hbnVhbD8nPGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWluPSIwIiBt',
  'YXg9IicraXRlbS5xdWFudGl0eSsnIiBzdGVwPSIxIiB2YWx1ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4nK2xhYmVs',
  'Kycgw5cgJyt2YWx1ZSsnPC9saT4nOwogICAgfSkuam9pbignJyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcgJytlc2Mo',
  'c3RhdGVzW3JlY29yZC5zdGF0ZV0/P3JlY29yZC5zdGF0ZSkrJzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5h',
  'bWU9InBhcmNlbCIgdmFsdWU9IicrbnVtYmVyKyciIGNoZWNrZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8ZmllbGRz',
  'ZXQ+PGxlZ2VuZD7ojbfniakgJytudW1iZXIrJyDCtyAnK2VzYyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicrc3RhdHVz',
  'KwogICAgICAoY2hhbmdlZD8nJzppc01hbnVhbD9xdWFudGl0aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQmJiFyZWNv',
  'cmQ/JzxsYWJlbD7ku6PooajlhpnnnJ88c2VsZWN0IG5hbWU9InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmllbGRzZXQ+',
  'JzsKICB9KS5qb2luKCcnKTsKICBjb25zdCByb3V0ZUZpZWxkcz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUiIHJlcXVp',
  'cmVkPicrcm91dGVzKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWlyZWQ+PC9z',
  'ZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoW1sn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQucGF0dGVy',
  'bk5hbWVdXSk7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxi',
  'dXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJu',
  'aW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC',
  '5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29u',
  'c3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu',
  '6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye6',
  '6I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUi',
  'PkFydGVyeeOBrueZuumAgeaDheWgse+8micrZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbign',
  'IMK3ICcpKSsnPC9wPicrd2FybmluZythbGxTYXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1',
  'cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9',
  'Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxv',
  'YWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFs',
  'dWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSkubWFwKHZh',
  'bHVlPT5bdmFsdWUsdmFsdWVdKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2Vz',
  'XSxwbGFjZS52YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9k',
  'LnZhbHVlPWNob2ljZXNbMF1bMF07CiAgfTsKICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3Jp',
  'ZC5mb3JFYWNoKChyb3csaW5kZXgpPT57CiAgICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFz',
  'ZWxlY3QpcmV0dXJuOwogICAgICBjb25zdCBwaG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRl',
  'bS5waG90b1VybD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJs',
  'PT09c2VsZWN0LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ',
  '55yf44Gq44GXJ10sLi4ucGhvdG9zXSxjaG9zZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhv',
  'ZHMpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRl',
  'UGhvdG9zKCk7fSk7CiAgdXBkYXRlTWV0aG9kcygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVt',
  'YmVycz1bLi4ubmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20o',
  'e2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1',
  'cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50',
  'OnF1YW50aXRpZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0dGVybk5h',
  'bWUudmFsdWUudHJpbSgpLHBob3Rvc30pOwogICAgICBjb25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQp',
  'KTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVkLC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChh',
  'LGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRT',
  'YXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ544Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OB',
  'vuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFm',
  'dCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRlci5leGlzdGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51',
  'bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwog',
  'ICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRp',
  'bmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRp',
  'bmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9CiAgY29uc3QgZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsKICBkcmFm',
  'dC5sb2FkaW5nPXRydWU7CiAgdHJ5ewogICAgY29uc3Qgc3VnZ2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFmdC5zdG9y',
  'ZSxtZXRob2Q6ZHJhZnQubWV0aG9kLHBhdHRlcm5OYW1lOmRyYWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQmJmFjY291',
  'bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJyb3Ipe2Zs',
  'YXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2RyYWZ0LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewogIGlmKHZh',
  'bHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFn',
  'bWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBj',
  'b25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnkn',
  'fHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0',
  'PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzj',
  'gpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVu',
  'dD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUu',
  'c2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2Yg',
  'ZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh',
  '5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZhbHVlPT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicn',
  'OwogICAgcGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJZDpkYXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZv',
  'cm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGludChkYXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChk',
  'YXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNo',
  'KCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xlLnNjcmlw',
  'dC51cmwuZ2V0TG9jYXRpb24oYXN5bmMgKHtoYXNofSk9PnsKICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9rZW49aGFz',
  'aC5zbGljZSgnYWNjZXNzPScubGVuZ3RoKTsKICAgIGlmKCEvXlthLXowLTldezQwfSQvLnRlc3QodG9rZW4pfHwhYXdhaXQgc2lnbkluKHRva2VuKSlmbGFz',
  'aCgn44Ki44Kv44K744K5VVJM44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICByZXR1cm47CiAgfQogIHJlYWRJbXBvcnQoaGFzaCk7CiAgbGV0IHNhdmVkS2V5',
  'PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgaWYoIXNhdmVkS2V5KXt0cnl7c2F2ZWRLZXk9bG9jYWxTdG9yYWdlLmdldEl0ZW0o',
  'TE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9fQogIGlmKHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7Cn0pOwpzZXRJbnRlcnZhbCgoKT0+',
  'e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30sMTUwMDApOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCd2aXNpYmlsaXR5Y2hhbmdlJywoKT0+e2lm',
  'KCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30pOwo8L3NjcmlwdD48L2JvZHk+PC9odG1sPgo='
].join('');
