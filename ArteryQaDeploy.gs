const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes','mappings'];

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
  'bGl0ZSI+PC9zcGFuPjwvZGl2PjxwIGNsYXNzPSJub3RpY2UiPkFydGVyeemAo+aQuuOBruaknOiovOWwgueUqOOBp+OBmeOAguaetuepuuOBruWVhuWTgeOB',
  'oOOBkeOBp+eiuuiqjeOBl+OBpuOBj+OBoOOBleOBhOOAgjwvcD48ZGl2IGlkPSJhcHAiPjwvZGl2Pjwvc2VjdGlvbj48L21haW4+CjxkaXYgaWQ9InN0YXR1',
  'cyIgcm9sZT0ic3RhdHVzIj48L2Rpdj48ZGlhbG9nIGlkPSJkaWFsb2ciIGFyaWEtbGFiZWxsZWRieT0iZGlhbG9nLXRpdGxlIj48L2RpYWxvZz4KPHNjcmlw',
  'dCB0eXBlPSJtb2R1bGUiPmNvbnN0IHN0b3JlcyA9IFsn44K744OW44Oz44Kk44Os44OW44OzJywn44OV44Kh44Of44Oq44O844Oe44O844OIJywn44Ot44O8',
  '44K944OzJywn44Od44K544OI5oqV5Ye9J107CmNvbnN0IHBsYXRmb3JtcyA9IFsn44Oh44Or44Kr44OqJywn44Oh44Or44Kr44OqU2hvcHMnLCfjg6Tjg5Xj',
  'gqrjgq8nLCfjgZ3jga7ku5YnXTsKY29uc3Qgc3RhdGVzID0ge3dhaXRpbmc6J+aiseWMheW+heOBoScscGFja2VkOifnmbrpgIHlvoXjgaEnLGRvbmU6J+eZ',
  'uumAgea4iOOBvycsbm90aWZpZWQ6J+ODleODquODnuOCteOCpOODiOeZuumAgemAmuefpea4iOOBvycsY2FuY2VsbGVkOifjgq3jg6Pjg7Pjgrvjg6snfTsK',
  'Y29uc3QgaXNTaGlwcGVkID0gaXRlbSA9PiBbJ2RvbmUnLCdub3RpZmllZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwpjb25zdCBpc09wZW4gPSBpdGVtID0+',
  'IFsnd2FpdGluZycsJ3BhY2tlZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwoKCmNvbnN0IGFwcCA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhcHAnKTsK',
  'Y29uc3QgZGlhbG9nID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2RpYWxvZycpOwpjb25zdCBub3RpY2UgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcj',
  'c3RhdHVzJyk7CmNvbnN0IHJvbGVzID0gWydhZG1pbicsJ3dvcmtlcicsJ3NldHRpbmdzJ107Ci8vIEluY3JlYXNlIGZvciBldmVyeSBwdWJsaXNoZWQgYXBw',
  'IHVwZGF0ZSBzbyBhbiBhbHJlYWR5IG9wZW4gdGFiIGtlZXBzIGl0cyBvcmlnaW5hbCBsYWJlbC4KY29uc3QgQVBQX1ZFUlNJT049JzI1JzsKY29uc3QgTE9H',
  'SU5fU1RPUkFHRT0nc2hpcHBpbmctYXJ0ZXJ5LXFhLWtleSc7CmNvbnN0IExPR0lOX1VSTD0naHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9B',
  'S2Z5Y2J6cFM2cHFoRnlRaHN2UFBjYXJfQ00tZl84dlZLdy1yZFdRVUF4azRyRE1BQ0thS2ZyeDRuWklLWmhWZWp6RXJhUjBsUS9leGVjJzsKY29uc3QgYXNX',
  'b3JrZXI9KCk9PmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J3dvcmtlcic7CmNvbnN0IGRhdGUgPSBuZXcgSW50bC5EYXRlVGltZUZvcm1hdCgnamEtSlAn',
  'LHtkYXRlU3R5bGU6J3Nob3J0Jyx0aW1lU3R5bGU6J3Nob3J0J30pOwpsZXQgcGVuZGluZ0ltcG9ydD1udWxsOwpsZXQgaXRlbXM9W10sIHJvbGU9J3dvcmtl',
  'cicsIGFjY291bnQ9bnVsbCwga2V5PScnLCBzZXR0aW5nc1ZlcnNpb249MCwgcmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2UsIHdyaXRlU2VxdWVuY2U9MDsKbGV0',
  'IGZpbHRlciA9IHJvbGUgPT09ICdhZG1pbicgPyAnYWxsJyA6ICdvcGVuJywgc3RvcmVGaWx0ZXIgPSAnJywgcXVlcnkgPSAnJywgbGltaXQgPSAyNDsKbGV0',
  'IHNhdmluZyA9IGZhbHNlLCBub3RpY2VUaW1lcjsKY29uc3QgZXNjID0gdmFsdWUgPT4gU3RyaW5nKHZhbHVlID8/ICcnKS5yZXBsYWNlKC9bJjw+IiddL2cs',
  'IGMgPT4gKHsnJic6JyZhbXA7JywnPCc6JyZsdDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBidG4gPSAoYWN0',
  'aW9uLGxhYmVsLHN0eWxlPScnKSA9PiBgPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSIke2FjdGlvbn0iIGNsYXNzPSIke3N0eWxlfSI+JHts',
  'YWJlbH08L2J1dHRvbj5gOwpjb25zdCBvcHRpb25zID0gKHZhbHVlcyxjdXJyZW50KSA9PiB2YWx1ZXMubWFwKChbdmFsdWUsbGFiZWxdKSA9PiBgPG9wdGlv',
  'biB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgJHt2YWx1ZT09PWN1cnJlbnQ/J3NlbGVjdGVkJzonJ30+JHtlc2MobGFiZWwpfTwvb3B0aW9uPmApLmpvaW4oJycp',
  'Owpjb25zdCBub3JtYWxpemUgPSB2YWx1ZSA9PiB2YWx1ZS5ub3JtYWxpemUoJ05GS0MnKS50b0xvd2VyQ2FzZSgpOwpjb25zdCBuZWVkc1FyID0gaXRlbSA9',
  'PiBpc09wZW4oaXRlbSkgJiYgaXRlbS5mbG93LnFyQnkgIT09ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgcGVuZGluZ05vdGlmaWNhdGlvbj1pdGVtPT5p',
  'dGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb247CmNvbnN0IGZpbHRlcnMgPSB7CiAgYWxsOlsn44GZ44G544GmJywgKCkg',
  'PT4gdHJ1ZV0sb3BlbjpbJ+acqueZuumAgeOBmeOBueOBpicsaXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2FpdGluZyxpPT5pLnN0YXRlPT09J3dhaXRp',
  'bmcnXSxwYWNrZWQ6W3N0YXRlcy5wYWNrZWQsaT0+aS5zdGF0ZT09PSdwYWNrZWQnXSwKICBkb25lOltzdGF0ZXMuZG9uZSxpPT5yb2xlPT09J2FkbWluJz9w',
  'ZW5kaW5nTm90aWZpY2F0aW9uKGkpOmkuc3RhdGU9PT0nZG9uZSddLG5vdGlmaWVkOltzdGF0ZXMubm90aWZpZWQsaT0+aS5zdGF0ZT09PSdub3RpZmllZCdd',
  'LAogIHFyOlsnUVLjgrPjg7zjg4nmnKrnmbvpjLInLG5lZWRzUXJdLAogIG5vdGlmaWNhdGlvbjpbJ+eZuumAgemAmuefpeacquWHpueQhicscGVuZGluZ05v',
  'dGlmaWNhdGlvbl0sY2FuY2VsbGVkOltzdGF0ZXMuY2FuY2VsbGVkLGk9Pmkuc3RhdGU9PT0nY2FuY2VsbGVkJ10KfTsKY29uc3QgcG9zdCA9IGl0ZW0gPT4g',
  'aXRlbS5zdG9yZSA9PT0gJ+ODneOCueODiOaKleWHvSc7CmNvbnN0IHNhZmVVcmwgPSB2YWx1ZSA9PiB7CiAgdHJ5IHtjb25zdCB1cmw9bmV3IFVSTCh2YWx1',
  'ZSk7cmV0dXJuIFsnaHR0cDonLCdodHRwczonXS5pbmNsdWRlcyh1cmwucHJvdG9jb2wpP3VybC5ocmVmOicnO30KICBjYXRjaHtyZXR1cm4gJyc7fQp9Owpj',
  'b25zdCBiYWRnZXMgPSBpdGVtID0+ICc8c3BhbiBjbGFzcz0iYmFkZ2UiPicrKGl0ZW0ucXI/J1FS55m76Yyy5riI44G/JzppdGVtLmZsb3cucXJCeT09PSdu',
  'b25lJz8nUVLkuI3opoEnOidRUuacqueZu+mMsiDCtyAnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKSsnPC9zcGFuPic7CmNvbnN0IGRlZmF1bHRzID0gKCkg',
  'PT4gKHtwbGFjZXM6Wy4uLnN0b3Jlc10sbWV0aG9kczpbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+OD',
  'iCcsJ+OChuOBhuODkeODg+OCrycsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXSxsb2c6',
  'W119KTsKY29uc3QgcXJSb2xlcz17YWRtaW46J+euoeeQhuiAhScsd29ya2VyOifnmbrpgIHmi4XlvZPogIUnLG5vbmU6J+eZu+mMsuS4jeimgSd9Owpjb25z',
  'dCBkZWZhdWx0Rmxvdz1zdG9yZT0+c3RvcmU9PT0n44Od44K544OI5oqV5Ye9Jz97cXJCeTond29ya2VyJyxwYWNrOmZhbHNlfTp7cXJCeTonYWRtaW4nLHBh',
  'Y2s6dHJ1ZX07CmNvbnN0IHdpdGhGbG93PWl0ZW09Pih7Li4uaXRlbSxmbG93Oml0ZW0uZmxvdz8/ey4uLmRlZmF1bHRGbG93KGl0ZW0uc3RvcmUpLC4uLihp',
  'dGVtLnFyUmVxdWlyZWQ9PT1mYWxzZSYmIXBvc3QoaXRlbSk/e3FyQnk6J25vbmUnfTp7fSl9fSk7CmNvbnN0IGZsb3dMYWJlbD1mbG93PT4oZmxvdy5wYWNr',
  'PyfnmbrpgIHlvoXjgaHjgpLntYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nKSsoZmxvdy5za2lwTm90aWZpY2F0aW9uPyfvvIjnmbrpgIHpgJrnn6XkuI3o',
  'poHvvIknOicnKTsKZnVuY3Rpb24gdW5kb0luZGV4KGl0ZW0pewogIGZvcihjb25zdCBbaW5kZXgsZW50cnldIG9mIChpdGVtLnN0YXR1c0hpc3Rvcnk/P1td',
  'KS5lbnRyaWVzKCkpewogICAgaWYoZW50cnkua2luZD09PSdyb3V0ZSd8fGVudHJ5LmtpbmQ9PT0nY3JlYXRlJylicmVhazsKICAgIGlmKGVudHJ5LmtpbmQ9',
  'PT0nbW92ZScmJiFlbnRyeS5yZXZlcnRlZCl7CiAgICAgIHJldHVybiBlbnRyeS50bz09PWl0ZW0uc3RhdGUmJihyb2xlPT09J2FkbWluJ3x8ZW50cnkuYnk9',
  'PT0nd29ya2VyJ3x8ZW50cnkuYXNXb3JrZXIpP2luZGV4Oi0xOwogICAgfQogIH0KICByZXR1cm4gLTE7Cn0KbGV0IGhpc3RvcnlPcGVuPWZhbHNlOwpmdW5j',
  'dGlvbiByZW5kZXJIaXN0b3J5KCl7CiAgY29uc3QgdGFyZ2V0PWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGlwcGluZy1oaXN0b3J5Jyk7CiAgY29uc3Qg',
  'Zm9ybWF0PWVudHJ5PT5kYXRlLmZvcm1hdChlbnRyeS5hdCkrJyDCtyAnKyhlbnRyeS5ieT09PSd3b3JrZXInPyfnmbrpgIHmi4XlvZPogIUnOifnrqHnkIbo',
  'gIUnKSsnIMK3ICcrCiAgICAoZW50cnkua2luZD09PSdjcmVhdGUnPyfkvp3poLznmbvpjLInOmVudHJ5LmtpbmQ9PT0ncm91dGUnPyfnmbrpgIHjg6vjg7zj',
  'g6vjgpLlpInmm7QnOmVudHJ5LmtpbmQ9PT0ndW5kbyc/J+eKtuaFi+OCkuaIu+OBmSc6J+eKtuaFi+OCkuWkieabtCcpKwogICAgJyDCtyAnKyhlbnRyeS5m',
  'cm9tP3N0YXRlc1tlbnRyeS5mcm9tXSsnIOKGkiAnOicnKStzdGF0ZXNbZW50cnkudG9dOwogIGNvbnN0IGdyb3Vwcz1pdGVtcy5maWx0ZXIoaXRlbT0+aXRl',
  'bS5zdGF0dXNIaXN0b3J5Py5sZW5ndGgpCiAgICAuc29ydCgoYSxiKT0+Yi5zdGF0dXNIaXN0b3J5WzBdLmF0LWEuc3RhdHVzSGlzdG9yeVswXS5hdCk7CiAg',
  'dGFyZ2V0LmlubmVySFRNTD0nPGRldGFpbHMgJysoaGlzdG9yeU9wZW4/J29wZW4nOicnKSsnPjxzdW1tYXJ5PueZuumAgeWxpeattO+8iCcrZ3JvdXBzLmxl',
  'bmd0aCsn5ZWG5ZOB77yJPC9zdW1tYXJ5PicrCiAgICAoZ3JvdXBzLm1hcChpdGVtPT57CiAgICAgIGNvbnN0IGF2YWlsYWJsZT11bmRvSW5kZXgoaXRlbSk7',
  'CiAgICAgIHJldHVybiAnPHNlY3Rpb24gY2xhc3M9ImVudHJ5IiBkYXRhLWlkPSInK2VzYyhpdGVtLmlkKSsnIj48aDI+Jytlc2MoaXRlbS5jb2RlKycgwrcg',
  'JytpdGVtLm5hbWUpKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JysKICAgICAgICBpdGVtLnN0YXR1c0hpc3RvcnkubWFwKChlbnRyeSxpKT0+JzxsaT48',
  'c3Bhbj4nK2VzYyhmb3JtYXQoZW50cnkpKSsoZW50cnkucmV2ZXJ0ZWQ/JyDCtyDlj5bmtojmuIjjgb8nOicnKSsnPC9zcGFuPicrCiAgICAgICAgICAoZW50',
  'cnkua2luZD09PSdtb3ZlJyYmIWVudHJ5LnJldmVydGVkPyc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImRhbmdlciIgZGF0YS1hY3Rpb249InVuZG8i',
  'IGRhdGEtaW5kZXg9IicraSsnIicrCiAgICAgICAgICAgIChhdmFpbGFibGU9PT1pPycnOicgZGlzYWJsZWQgdGl0bGU9IuW+jOe2muOBruaTjeS9nOOCkuWF',
  'iOOBq+WPluOCiua2iOOBl+OBpuOBj+OBoOOBleOBhCInKSsnPuWJiumZpDwvYnV0dG9uPic6JycpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPjwvc2VjdGlv',
  'bj4nOwogICAgfSkuam9pbignJyl8fCc8cD7nmbrpgIHlsaXmrbTjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz4nOwogIGNvbnN0IGRl',
  'dGFpbHM9dGFyZ2V0LnF1ZXJ5U2VsZWN0b3IoJ2RldGFpbHMnKTsKICBkZXRhaWxzLmFkZEV2ZW50TGlzdGVuZXIoJ3RvZ2dsZScsKCk9PntpZihkZXRhaWxz',
  'LmlzQ29ubmVjdGVkKWhpc3RvcnlPcGVuPWRldGFpbHMub3Blbjt9KTsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXm',
  'gKXkvr/jgrPjg7Pjg5Hjgq/jg4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG',
  '44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53j',
  'grnjg4htaW5pJ10KXS5mbGF0TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4u',
  'LmRlZmF1bHRGbG93KHN0b3Jlc1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9Owpm',
  'dW5jdGlvbiBjYXJkKGl0ZW0pewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2Vs',
  'bGVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m7',
  '6YyyJykpOwoKICBpZihpdGVtLnFyJiYocm9sZT09PSdhZG1pbid8fGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJykpIGFjdGlvbnMucHVzaChidG4oJ3FyJywn',
  'UVLjgrPjg7zjg4nooajnpLonLHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPydwcmltYXJ5JzonJykpOwogIGlmKGl0ZW0uc3RhdGU9',
  'PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1c2goYnRuKCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICBpZihpdGVt',
  'LnN0YXRlPT09J3BhY2tlZCd8fCghaXRlbS5mbG93LnBhY2smJml0ZW0uc3RhdGU9PT0nd2FpdGluZycpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/',
  'ICc8YnV0dG9uIGRpc2FibGVkPueZuumAgeWujOS6hu+8iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRl',
  'bS5xcj8nJzoncHJpbWFyeScpKTsKICBpZihyb2xlPT09J2FkbWluJyYmaXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4o',
  'J2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pIGFjdGlvbnMucHVzaChi',
  'dG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpc09wZW4oaXRlbSkpIGFjdGlvbnMucHVzaChi',
  'dG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+ODqycsJ2RhbmdlcicpKTsKICB9CiAgY29uc3QgY29udHJvbHM9YWN0aW9uczsKICByZXR1cm4gYDxhcnRpY2xl',
  'IGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0ZW0uaWR9Ij48ZGl2IGNsYXNzPSJsaW5lIj48c3BhbiBjbGFzcz0iYmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtz',
  'dGF0ZXNbaXRlbS5zdGF0ZV19PC9zcGFuPjxzcGFuIGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0uY29kZSl9PC9zcGFuPjwvZGl2PgogICR7aXRlbS5zdGF0',
  'ZT09PSdkb25lJyYmaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24/JzxwIGNsYXNzPSJzdWJ0bGUiPueZuumAgemAmuefpeS4jeimgTwvcD4nOicnfQogICR7',
  'aXRlbS5leHRlcm5hbD8uc291cmNlPT09J2FydGVyeSc/YDxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeSAke2VzYyhpdGVtLmV4dGVybmFsLnNvdXJjZU9yZGVy',
  'SWQpfSDCtyDojbfniakgJHtlc2MoaXRlbS5leHRlcm5hbC5wYXJjZWxJZCl9PC9wPmA6Jyd9CiAgPGgyPiR7ZXNjKGl0ZW0ubmFtZSl9JHtpdGVtLnNhbXBs',
  'ZT8nIDxzcGFuIGNsYXNzPSJiYWRnZSI+44K144Oz44OX44OrPC9zcGFuPic6Jyd9PC9oMj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/YDxwIGNsYXNzPSJw',
  'aG90byI+PGEgaHJlZj0iJHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj4k',
  'e2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX08L2E+PC9wPmA6IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRlbS5tZXRob2QpfTwv',
  'ZGl2PjxkaXYgY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5wbGF0Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTmiYAgJHtlc2MoaXRl',
  'bS5sb2NhdGlvbil9YCA6ICcnfTwvZGl2PgogICR7aXRlbS5wYXR0ZXJuTmFtZSA/IGA8ZGl2IGNsYXNzPSJzdWJ0bGUiPumAgeaWmeODkeOCv+ODvOODsyAk',
  'e2VzYyhpdGVtLnBhdHRlcm5OYW1lKX08L2Rpdj5gIDogJyd9JHtpdGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhp',
  'dGVtLmluc3RydWN0aW9ucyl9PC9wPmAgOiAnJ308ZGl2IGNsYXNzPSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMi',
  'PiR7Y29udHJvbHMuam9pbignJyl9PC9kaXY+PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zO30KZnVuY3Rpb24g',
  'cmVuZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwogICAg',
  'dGFiLmhpZGRlbj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7CiAg',
  'fQogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PWFzV29ya2VyKCk/J+eZuumAgeaLheW9k+iAheeUu+mdou+8iOeuoeeQ',
  'huiAhe+8iSc6YWNjb3VudD09PSdhZG1pbic/J+euoeeQhuiAhSc6J+eZuumAgeaLheW9k+iAhSc7CiAgaWYocm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNl',
  'dHRpbmdzKCk7cmV0dXJuO30KICBjb25zdCBjb3VudGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnLCdxcicsJ25v',
  'dGlmaWNhdGlvbiddOlsnd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnXTsKICBjb25zdCBmaWx0ZXJLZXlzID0gWydhbGwnLCdvcGVuJywuLi5jb3VudGVyS2V5',
  'cywnbm90aWZpZWQnLCdjYW5jZWxsZWQnXTsKICBhcHAuaW5uZXJIVE1MID0gYDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfn',
  'mbrpgIHnrqHnkIYnOifnmbrpgIHjgZnjgovllYblk4EnfTwvaDE+JHtyb2xlPT09J2FkbWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73l',
  'iqAnLCdwcmltYXJ5Jyk6Jyd9PC9kaXY+CiAgPGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249',
  'InN0YXQiIGRhdGEtZmlsdGVyPSIke2tleX0iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlz',
  'aWJsZUl0ZW1zKCkuZmlsdGVyKGZpbHRlcnNba2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ryb25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYg',
  'Y2xhc3M9InBsYWNlcyIgcm9sZT0iZ3JvdXAiIGFyaWEtbGFiZWw9IueZuumAgeWFiCI+JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChb',
  'Li4ucHJlZmVyZW5jZXMucGxhY2VzLC4uLml0ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5tYXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1',
  'dHRvbiBkYXRhLWFjdGlvbj0icGxhY2UiIGRhdGEtcGxhY2U9IicrZXNjKHZhbHVlKSsnIiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUp',
  'KyciPicrZXNjKGxhYmVsKSsnPC9idXR0b24+Jykuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5',
  'cGU9InNlYXJjaCIgYXJpYS1sYWJlbD0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOB',
  'p+aknOe0oiIgdmFsdWU9IiR7ZXNjKHF1ZXJ5KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBhcmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0',
  'ZXJLZXlzLm1hcChrZXk9PltrZXksZmlsdGVyc1trZXldWzBdXSksZmlsdGVyKX08L3NlbGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1',
  'YnRsZSIgYXJpYS1saXZlPSJwb2xpdGUiPjwvcD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9v',
  'bHMiPjwvZGl2PjxzZWN0aW9uIGlkPSJzaGlwcGluZy1oaXN0b3J5IiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjwvc2VjdGlvbj4KYDsKICByZW5k',
  'ZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRlclNldHRpbmdzKCl7CiAgY29uc3QgYWN0aW9ucz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93biddLm1hcCgo',
  'ZGlyZWN0aW9uLGluZGV4KT0+ewogICAgY29uc3QgZGlzYWJsZWQ9aSsoaW5kZXg/MTotMSk8MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2VzW2tleV0u',
  'bGVuZ3RoOwogICAgY29uc3QgbmFtZT1sYWJlbCsn44KSJysoaW5kZXg/J+S4iyc6J+S4iicpKyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0dG9uIHR5',
  'cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249InNldHRpbmdzLScrZGlyZWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2krJyIgYXJp',
  'YS1sYWJlbD0iJytlc2MobmFtZSkrJyIgdGl0bGU9IicrZXNjKG5hbWUpKyciJysoZGlzYWJsZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/J+KGkyc6',
  'J+KGkScpKyc8L2J1dHRvbj4nOwogIH0pLmpvaW4oJycpK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxl',
  'dGUnLGtleSxpLCfliYrpmaQnKTsKICBjb25zdCBuYW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48',
  'dWwgY2xhc3M9ImNhdGFsb2ciPicrcHJlZmVyZW5jZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrYWN0',
  'aW9ucyhrZXksaSx2YWx1ZSkrJzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rp',
  'b24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLm1hcCgocixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcg',
  'Jytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+UVLvvJonK3FyUm9sZXNbci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrYWN0aW9u',
  'cygncm91dGVzJyxpLHIuc3RvcmUrJ+ODuycrci5tZXRob2QpKyc8L2xpPicpLmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChl',
  'PT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNjKGRhdGUuZm9ybWF0KGUuYXQpKSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFw',
  'cC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gxPjxwIGNsYXNzPSJzdWJ0bGUiPuOCouODl+ODquODkOODvOOCuOODp+ODsyB2JytBUFBfVkVSU0lPTisnPC9w',
  'PjxkaXYgY2xhc3M9ImNhcmRzIj4nK25hbWVzKCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rp',
  'dj48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOB',
  'lOOBqOOBq1FS55m76Yyy5ouF5b2T44Go6YCy44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwv',
  'dWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0Jywncm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFz',
  'cz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxzdW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5',
  'PicrKGxvZ3N8fCc8cD7mk43kvZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0',
  'aW5ncy1yb3V0ZXMiPjxoMj7jgqLjgq/jgrvjgrlVUkw8L2gyPicrYnRuKCdhY2Nlc3MtbGlua3MnLCfjgqLjgq/jgrvjgrlVUkzjgpLooajnpLonKSsnPC9z',
  'ZWN0aW9uPic7CiAgY29uc3QgY291bnQ9aXRlbXMuZmlsdGVyKGl0ZW09Pml0ZW0uc2FtcGxlKS5sZW5ndGg7CiAgYXBwLmluc2VydEFkamFjZW50SFRNTCgn',
  'YmVmb3JlZW5kJywnPHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44K144Oz44OX44Or44OH44O844K/77yIJytjb3VudCsn5Lu2',
  '77yJPC9oMj4nKwogICAgKGNvdW50PDIwP2J0bignc2FtcGxlLWFkZCcsJ+OCteODs+ODl+ODq+OCkjIw5Lu244Gr44GZ44KLJyk6JycpKyhjb3VudD9idG4o',
  'J3NhbXBsZS1kZWxldGUnLCfjgrXjg7Pjg5fjg6vjgpLliYrpmaQnLCdkYW5nZXInKTonJykrJzwvc2VjdGlvbj4nKwogICAgJzxzZWN0aW9uIGNsYXNzPSJj',
  'YXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZuumAgeOBruWvvuW/nOihqDwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nKyhwcmVmZXJlbmNlcy5tYXBwaW5n',
  'cz8/W10pLm1hcCgobSxpKT0+CiAgICAgICc8bGk+PHNwYW4+Jytlc2MoKG0uc291cmNlPT09J2FydGVyeSc/J0FydGVyeSc6J+alveWZqCcpKycgwrcgJytb',
  'bS5mcm9tTWV0aG9kLG0ucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgLyAnKSsnIOKGkiAnK20uc3RvcmUrJyAvICcrbS5tZXRob2QpKyc8',
  'L3NwYW4+JysKICAgICAgc2V0dGluZ0J1dHRvbignZWRpdCcsJ21hcHBpbmdzJyxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLCdtYXBwaW5n',
  'cycsaSwn5YmK6ZmkJykrJzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLC0xLCflr77lv5zjgpLov73l',
  'iqAnKSsnPC9zZWN0aW9uPicpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0ZVNhbXBsZURhdGEob3BlcmF0aW9uKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygp',
  'PT57CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgndXBkYXRlU2FtcGxlJyxvcGVyYXRpb24pOwogICAgaWYocmVzdWx0LmFkZGVkKWl0ZW1zPVsuLi5y',
  'ZXN1bHQuYWRkZWQsLi4uaXRlbXNdOwogICAgZWxzZSBpdGVtcz1pdGVtcy5maWx0ZXIoaXRlbT0+IXJlc3VsdC5yZW1vdmVkLmluY2x1ZGVzKGl0ZW0uaWQp',
  'KTsKICAgIGRpZFNhdmUocmVzdWx0LmFkZGVkPyfjgrXjg7Pjg5fjg6vjgpLov73liqDjgZfjgb7jgZfjgZ8nOifjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZfj',
  'gb7jgZfjgZ8nKTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBzaG93QWNjZXNzTGlua3MoKXsKICBjb25zdCBhY3RpdmU9a2V5OwogIGNvbnN0IGxpbmtzPWF3',
  'YWl0IGNhbGwoJ2FjY2Vzc0xpbmtzJyk7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nc2V0dGluZ3MnfHxhY3RpdmUhPT1rZXkpcmV0dXJuOwog',
  'IGNvbnN0IGZpZWxkPShsYWJlbCx0b2tlbik9Pic8bGFiZWw+JytsYWJlbCsnPGlucHV0IHR5cGU9InRleHQiIHJlYWRvbmx5IHZhbHVlPSInK2VzYyhMT0dJ',
  'Tl9VUkwrJyNhY2Nlc3M9Jyt0b2tlbikrJyI+PC9sYWJlbD4nOwogIHNob3coJ+OCouOCr+OCu+OCuVVSTCcsJzxwPuS9v+OBhuS6uuOBruW9ueWJsuOBq+WQ',
  'iOOBhlVSTOOCkuWFseacieOBl+OBpuOBj+OBoOOBleOBhOOAgjwvcD4nK2ZpZWxkKCfnrqHnkIbogIXnlKgnLGxpbmtzLmFkbWluKStmaWVsZCgn55m66YCB',
  '5ouF5b2T6ICF55SoJyxsaW5rcy53b3JrZXIpKTsKICBmb3IoY29uc3QgaW5wdXQgb2YgZGlhbG9nLnF1ZXJ5U2VsZWN0b3JBbGwoJ2lucHV0JykpaW5wdXQu',
  'YWRkRXZlbnRMaXN0ZW5lcignZm9jdXMnLCgpPT5pbnB1dC5zZWxlY3QoKSk7Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxh',
  'YmVsKXsKICByZXR1cm4gJzxidXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdzLScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSIn',
  'K2luZGV4KyciPicrbGFiZWwrJzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBkYXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0',
  'b24uZGF0YXNldDsKICBjb25zdCBiYXNlPXByZWZlcmVuY2VzOwogIGlmKGtleT09PSdtYXBwaW5ncycpcmV0dXJuIGVkaXRNYXBwaW5nKGJhc2UsTnVtYmVy',
  'KGJ1dHRvbi5kYXRhc2V0LmluZGV4KSxhY3Rpb24pOwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXld',
  'LCBlbnRyeT1saXN0W2luZGV4XTsKICBjb25zdCBsYWJlbD17cGxhY2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifn',
  'mbrpgIHjg6vjg7zjg6snfVtrZXldOwogIGNvbnN0IGZpZWxkPWtleT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hh',
  'bmdlcyx0ZXh0KT0+Y29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93',
  'bicpewogICAgY29uc3QgdGFyZ2V0PWluZGV4KyhhY3Rpb249PT0nc2V0dGluZ3MtdXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5s',
  'ZW5ndGh8fCFlbnRyeSlyZXR1cm47CiAgICBjb25zdCBzb3J0ZWQ9Wy4uLmxpc3RdOwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0',
  'ZWRbdGFyZ2V0XSxzb3J0ZWRbaW5kZXhdXTsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7Qn',
  'KTsKICB9CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAn',
  'K2VudHJ5Lm1ldGhvZDplbnRyeTsKICAgIGNvbnN0IGNoYW5nZXM9e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9',
  'PSdyb3V0ZXMnKWNoYW5nZXMucm91dGVzPWJhc2Uucm91dGVzLmZpbHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlv',
  'bihsYWJlbCsn44KS5YmK6ZmkJywnPHA+Jytlc2ModGl0bGUpKyc8L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL',
  '44KJ5aSW44GX44G+44GZ44CC55m76Yyy5riI44G/44Gu5L6d6aC844Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJ',
  'iumZpOOBmeOCiycsKCk9PnBlcnNpc3QoY2hhbmdlcyxsYWJlbCsn44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJl',
  'cGxhY2U9dmFsdWU9PmluZGV4PDA/Wy4uLmxpc3QsdmFsdWVdOmxpc3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRl',
  'cycpewogICAgaWYoIXByZWZlcmVuY2VzLnBsYWNlcy5sZW5ndGh8fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m6',
  '6YCB5aC05omA44Go55m66YCB5pa55rOV44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0',
  'RmxvdyhwcmVmZXJlbmNlcy5wbGFjZXNbMF0pOwogICAgY29uc3QgZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5z',
  'dG9yZSxwcmVmZXJlbmNlcy5wbGFjZXNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAg',
  'ICBjb25zdCBzdGVwPShsYWJlbCxuYW1lLGNoZWNrZWQscmVxdWlyZWQ9ZmFsc2UpPT4nPGxhYmVsIGNsYXNzPSJjaGVjayI+PGlucHV0IHR5cGU9ImNoZWNr',
  'Ym94IiBuYW1lPSInK25hbWUrJyInKyhjaGVja2VkPycgY2hlY2tlZCc6JycpKyhyZXF1aXJlZD8nIGRpc2FibGVkJzonJykrJz4nK2xhYmVsKyhyZXF1aXJl',
  'ZD8n77yI5b+F6aCI77yJJzonJykrJzwvbGFiZWw+JzsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOOD',
  'q+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRzKyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50',
  'cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkpKyc8L3NlbGVjdD48L2xhYmVsPjxmaWVsZHNldD48bGVnZW5kPuOCueODhuODvOOCv+OCueOBrumAsuOBv+aW',
  'uTwvbGVnZW5kPicrCiAgICAgIHN0ZXAoJ+aiseWMheW+heOBoScsJ3dhaXRpbmcnLHRydWUsdHJ1ZSkrc3RlcCgn55m66YCB5b6F44GhJywncGFjaycsY3Vy',
  'cmVudC5wYWNrKStzdGVwKCfnmbrpgIHmuIjjgb8nLCdkb25lJyx0cnVlLHRydWUpK3N0ZXAoJ+eZuumAgemAmuefpea4iOOBvycsJ25vdGlmeScsIWN1cnJl',
  'bnQuc2tpcE5vdGlmaWNhdGlvbikrCiAgICAgICc8L2ZpZWxkc2V0PjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KL',
  'PC9idXR0b24+PC9mb3JtPicpOwogICAgaGFuZGxlRm9ybShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1E',
  'YXRhKGZvcm0pKTsKICAgICAgaWYobGlzdC5zb21lKChyLGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVz',
  'Lm1ldGhvZCkpdGhyb3cgRXJyb3IoJ+OBk+OBrue1hOOBv+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAg',
  'ICBjb25zdCByb3V0ZT17c3RvcmU6dmFsdWVzLnN0b3JlLG1ldGhvZDp2YWx1ZXMubWV0aG9kLHFyQnk6dmFsdWVzLnFyQnkscGFjazpmb3JtLmVsZW1lbnRz',
  'LnBhY2suY2hlY2tlZCwKICAgICAgICAuLi4oIWZvcm0uZWxlbWVudHMubm90aWZ5LmNoZWNrZWQ/e3NraXBOb3RpZmljYXRpb246dHJ1ZX06e30pfTsKICAg',
  'ICAgcmV0dXJuIHBlcnNpc3Qoe3JvdXRlczpyZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0ZS5zdG9yZSsnIMK3',
  'ICcrcm91dGUubWV0aG9kKTsKICAgIH0pOwogICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS6L+95YqgJyksJzxm',
  'b3JtPjxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVuZ3RoPSIxMDAiPjwv',
  'bGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShm',
  'b3JtPT57CiAgICBjb25zdCB2YWx1ZT1mb3JtLmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5zb21lKCh2LGkpPT5p',
  'IT09aW5kZXgmJnY9PT12YWx1ZSkpdGhyb3cgRXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAg',
  'Y29uc3Qgcm91dGVzPWVudHJ5P2Jhc2Uucm91dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIpOmJhc2Uucm91dGVz',
  'OwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFiZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1ZSk7CiAgfSk7Cn0K',
  'ZnVuY3Rpb24gZWRpdE1hcHBpbmcoYmFzZSxpbmRleCxhY3Rpb24pewogIGNvbnN0IG1hcHBpbmdzPWJhc2UubWFwcGluZ3M/P1tdLCBlbnRyeT1tYXBwaW5n',
  'c1tpbmRleF07CiAgY29uc3Qgc2F2ZT1uZXh0PT5jb21taXQoe21hcHBpbmdzOm5leHR9LCflr77lv5zooajjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nLHsuLi5i',
  'YXNlLG1hcHBpbmdzfSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign5a++5b+c44KS5YmK6ZmkJywnPHA+',
  '44GT44Gu5a++5b+c44KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnNhdmUobWFwcGluZ3MuZmlsdGVyKChfLGkpPT5pIT09',
  'aW5kZXgpKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJvdXRlcz1iYXNlLnJvdXRlczsKICBpZighcm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI',
  '44Gr55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgc2hvdygn55m66YCB44Gu5a++5b+c6KGoJywnPGZvcm0+PGxh',
  'YmVsPumAo+aQuuWFgzxzZWxlY3QgbmFtZT0ic291cmNlIj4nK29wdGlvbnMoW1snaW5zdHJ1bWVudCcsJ+alveWZqOOCouODl+ODqiddLFsnYXJ0ZXJ5Jywn',
  'QXJ0ZXJ5J11dLGVudHJ5Py5zb3VyY2U/PydpbnN0cnVtZW50JykrJzwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFsKICAgIFsn5YWD44Gu55m66YCB',
  '5pa55rOVJywnZnJvbU1ldGhvZCcsZW50cnk/LmZyb21NZXRob2RdLFsn5YWD44Gu6YCB5paZ44OR44K/44O844OzJywncGF0dGVybk5hbWUnLGVudHJ5Py5w',
  'YXR0ZXJuTmFtZV1dKSsKICAgICc8bGFiZWw+55m66YCB566h55CG44Gu55m66YCB5aC05omA44O755m66YCB5pa55rOVPHNlbGVjdCBuYW1lPSJyb3V0ZSIg',
  'cmVxdWlyZWQ+JytvcHRpb25zKFtbJycsJ+mBuOaKnuOBl+OBpuOBj+OBoOOBleOBhCddLC4uLnJvdXRlcy5tYXAoKHIsaSk9PltTdHJpbmcoaSksci5zdG9y',
  'ZSsnIC8gJytyLm1ldGhvZF0pXSwKICAgICAgU3RyaW5nKHJvdXRlcy5maW5kSW5kZXgocj0+ci5zdG9yZT09PWVudHJ5Py5zdG9yZSYmci5tZXRob2Q9PT1l',
  'bnRyeT8ubWV0aG9kKSkpKyc8L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0',
  'b24+PC9mb3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgY29uc3Qge3NvdXJjZSxmcm9tTWV0aG9kLHBhdHRlcm5OYW1lLHJvdXRlfT1PYmplY3Qu',
  'ZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgIGNvbnN0IHtzdG9yZSxtZXRob2R9PXJvdXRlc1tOdW1iZXIocm91dGUpXTsKICAgIGNvbnN0',
  'IHZhbHVlPXtzb3VyY2UsZnJvbU1ldGhvZDpmcm9tTWV0aG9kLnRyaW0oKSxwYXR0ZXJuTmFtZTpwYXR0ZXJuTmFtZS50cmltKCksc3RvcmUsbWV0aG9kfTsK',
  'ICAgIHJldHVybiBzYXZlKGVudHJ5P21hcHBpbmdzLm1hcCgobSxpKT0+aT09PWluZGV4P3ZhbHVlOm0pOlsuLi5tYXBwaW5ncyx2YWx1ZV0pOwogIH0pOwp9',
  'CgpmdW5jdGlvbiByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlzaWJs',
  'ZUl0ZW1zKCkuZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3JlKSYm',
  'bm9ybWFsaXplKGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKQogICAgLnNvcnQoKGEsYik9Pk51bWJlcighIWIuc2FtcGxlKS1O',
  'dW1iZXIoISFhLnNhbXBsZSkpOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNyZXN1bHRzJykudGV4dENvbnRlbnQgPSBmb3VuZC5sZW5ndGgrJ+S7tic7',
  'CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2NhcmRzJykuaW5uZXJIVE1MID0gZm91bmQuc2xpY2UoMCxsaW1pdCkubWFwKGNhcmQpLmpvaW4oJycpIHx8',
  'ICc8cCBjbGFzcz0iZW1wdHkiPuipsuW9k+OBmeOCi+WVhuWTgeOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyNtb3JlJykuaW5uZXJIVE1MID0gZm91bmQubGVuZ3RoPmxpbWl0ID8gYnRuKCdtb3JlJyxg44KC44Gj44Go6KGo56S677yI5q6L44KKICR7Zm91bmQubGVu',
  'Z3RoLWxpbWl0feS7tu+8iWApIDogJyc7CiAgcmVuZGVySGlzdG9yeSgpOwp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10',
  'ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDAp',
  'Owp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9',
  'ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNs',
  'YXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7',
  'cmV0dXJuIGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZv',
  'cm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2Vz',
  'P2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIk',
  'e25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywn',
  'bWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpvaW4oJycpO30KY29uc3QgY29uZmlndXJlZFBsYWNlcz0oKT0+',
  'cHJlZmVyZW5jZXMucGxhY2VzLmZpbHRlcihzdG9yZT0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUpKTsKY29u',
  'c3QgY29uZmlndXJlZE1ldGhvZHM9c3RvcmU9PnByZWZlcmVuY2VzLm1ldGhvZHMuZmlsdGVyKG1ldGhvZD0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91',
  'dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUmJnJvdXRlLm1ldGhvZD09PW1ldGhvZCkpOwpmdW5jdGlvbiBlZGl0KGl0ZW0sZHJhZnQsc3VnZ2VzdGlvbil7CiAg',
  'Y29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVmZXJlbmNlcy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3lrprj',
  'gafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLmNvbmZp',
  'Z3VyZWRQbGFjZXMoKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBjb25zdCBzdWdnZXN0ZWQ9c3VnZ2VzdGlvbj8uc3RvcmU7CiAg',
  'c2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHk',
  'vp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7lh7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJ',
  'ZCl9JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQubWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMo',
  'W1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3Jt',
  'Pz9wbGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oeC5wbGF0Zm9ybT9beC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumAgeWgtOaJ',
  'gCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVkP1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfnmbrpgIHm',
  'lrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1lJyx4LnBhdHRlcm5OYW1l',
  'XSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0',
  'aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu7',
  '5oSP77yJPHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0',
  'YXJlYT48L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNv',
  'bnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1l',
  'PW1ldGhvZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5t',
  'ZXRob2Q/aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUp',
  'OwogIGNvbnN0IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRl',
  'eHRDb250ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRo',
  'b2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxlbmd0aCE9',
  'PTEpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3RvcmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRob2QpOwog',
  'ICAgY29uc3Qgc2VsZWN0ZWQ9aXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhvZDpzdWdnZXN0ZWQ9PT1wbGFjZS52YWx1ZT9zdWdnZXN0aW9u',
  'Py5tZXRob2Q6dW5kZWZpbmVkOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5uZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0pLHNlbGVj',
  'dGVkKTsKICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhvZC5hZGRF',
  'dmVudExpc3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVtJiYhaXNPcGVuKGl0ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhvZC5kaXNh',
  'YmxlZD10cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRy',
  'aWVzKFsuLi5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1ZV0pPT5ba2V5LHZhbHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9yZT1wbGFj',
  'ZS52YWx1ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlmKCF2YWx1ZXMuY29kZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3JlfHwhdmFs',
  'dWVzLm1ldGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB5ZCN44O755m66YCB5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CC',
  'Jyk7CiAgICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYoIWZsb3cpdGhyb3cgRXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOCj+OBm+OB',
  'rueZuumAgeODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgdmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBhY2s6Zmxv',
  'dy5wYWNrfTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwodmFsdWVzLnBob3RvVXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44GvIGh0dHA6',
  'Ly8g44G+44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihpdGVtLnN0',
  'b3JlIT09dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5tZXRob2QpOwogICAgY29uc3QgbmV4dD1pdGVtID8gey4uLml0ZW0sLi4udmFsdWVz',
  'LHFyOmNoYW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdlZFJvdXRlJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0ZW0uc3Rh',
  'dGV9IDogey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNyZWF0ZWQ6RGF0ZS5ub3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07CiAgICBp',
  'ZihkcmFmdCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9yZGVyJyxk',
  'cmFmdC5zb3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0ZW0ocmVzdWx0Lml0ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjjgb/jga7n',
  'mbrpgIHkvp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajnrqHnkIbjga7nmbrpgIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8nKTsKICAg',
  'ICAgfSk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICB9ZWxz',
  'ZSBpZihpdGVtKWF3YWl0IHNhdmVFZGl0KGl0ZW0sdmFsdWVzKTsKICAgIGVsc2UgYXdhaXQgcHV0KG5leHQsJ+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OB',
  'vuOBl+OBnycsJ2VkaXQnKTsKICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQog',
  'IH0pOwp9CmZ1bmN0aW9uIGhhbmRsZUZvcm0oaGFuZGxlcil7CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRk',
  'RXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogICAgZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAg',
  'ICBjb25zdCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRp',
  'YWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0nJzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7CiAg',
  'ICAgIGNvbnN0IG1lc3NhZ2U9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgic7CiAgICAgIGlmKGRpYWxvZy5vcGVuKWRp',
  'YWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1tZXNzYWdlOwogICAgICBlbHNlIGZsYXNoKG1lc3NhZ2UpOwogICAgfQogICAgZmlu',
  'YWxseXtzdWJtaXQuZGlzYWJsZWQ9ZmFsc2U7fQogIH0pOwp9CmZ1bmN0aW9uIGNhbGwobWV0aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJvbWlzZSgo',
  'cmVzb2x2ZSxyZWplY3QpPT57CiAgICBnb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5kbGVyKGVy',
  'cm9yPT5yZWplY3QoRXJyb3IoZXJyb3IubWVzc2FnZXx8J+mAmuS/oeOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4uYXJncyk7',
  'CiAgfSk7Cn0KZnVuY3Rpb24gZGlkU2F2ZSh0ZXh0KXsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFzaCh0ZXh0',
  'KTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGluZyh0YXNrKXsKICBzYXZpbmc9dHJ1ZTt3cml0ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2soKTt9Zmlu',
  'YWxseXtzYXZpbmc9ZmFsc2U7fQp9CmNvbnN0IGZpZWxkTGFiZWxzPXtjb2RlOifllYblk4FJRCcsbmFtZTon5ZWG5ZOB5ZCNJyxwbGF0Zm9ybTon6LKp5aOy',
  '5YWIJyxzdG9yZTon55m66YCB5aC05omAJyxtZXRob2Q6J+eZuumAgeaWueazlScsCiAgcGF0dGVybk5hbWU6J+mAgeaWmeODkeOCv+ODvOODsycsbG9jYXRp',
  'b246J+S/neeuoeWgtOaJgCcsaW5zdHJ1Y3Rpb25zOifnmbrpgIHjg6Hjg6InLHBob3RvVXJsOifllYblk4HlhpnnnJ9VUkwnLHJvdXRlOifnmbrpgIHjg6vj',
  'g7zjg6vjg7vjgrnjg4bjg7zjgr/jgrnjg7tRUueUu+WDjycsCiAgcGxhY2VzOifnmbrpgIHloLTmiYDkuIDopqcnLG1ldGhvZHM6J+eZuumAgeaWueazleS4',
  'gOimpycscm91dGVzOifnmbrpgIHjg6vjg7zjg6vkuIDopqcnLG1hcHBpbmdzOifnmbrpgIHjga7lr77lv5zooagnLHFyOidRUueUu+WDjyd9OwpmdW5jdGlv',
  'biBjb25mbGljdENob2ljZXMoZmllbGRzLGxhdGVzdCxtaW5lKXsKICBjb25zdCBzZWN0aW9uPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ3NlY3Rpb24nKTsK',
  'ICBjb25zdCBkZXNjcmliZT12YWx1ZT0+dmFsdWU9PW51bGx8fHZhbHVlPT09Jyc/J++8iOepuuashO+8iSc6QXJyYXkuaXNBcnJheSh2YWx1ZSkKICAgID92',
  'YWx1ZS5tYXAocm93PT50eXBlb2Ygcm93IT09J29iamVjdCc/cm93OnJvdy5zb3VyY2U/W3Jvdy5zb3VyY2Uscm93LmZyb21NZXRob2Qscm93LnBhdHRlcm5O',
  'YW1lLHJvdy5zdG9yZSxyb3cubWV0aG9kXS5maWx0ZXIoQm9vbGVhbikuam9pbignIC8gJyk6cm93LnN0b3JlKycgLyAnK3Jvdy5tZXRob2QrJyAvICcrcXJS',
  'b2xlc1tyb3cucXJCeV0rJyAvICcrZmxvd0xhYmVsKHJvdykpLmpvaW4oJ+OAgScpCiAgICA6U3RyaW5nKHZhbHVlKTsKICBzZWN0aW9uLmlubmVySFRNTD0n',
  'PGgzPuWIpeOBruerr+acq+OBp+abtOaWsOOBleOCjOOBvuOBl+OBnzwvaDM+PHA+6aCF55uu44GU44Go44Gr5q6L44GZ5YaF5a6544KS6YG444KT44Gn44GP',
  '44Gg44GV44GE44CCPC9wPicKICAgICtmaWVsZHMubWFwKGZpZWxkPT4nPGxhYmVsPicrZmllbGRMYWJlbHNbZmllbGRdCiAgICAgICsnPHNlbGVjdD48b3B0',
  'aW9uIHZhbHVlPSJsYXRlc3QiPuacgOaWsOOCkuaui+OBmTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9Im1pbmUiPuiHquWIhuOBruWkieabtOOCkumBqeeUqDwv',
  'b3B0aW9uPjwvc2VsZWN0PjwvbGFiZWw+JwogICAgICArKGZpZWxkPT09J3JvdXRlJz8nPHAgY2xhc3M9InN1YnRsZSI+6Ieq5YiG44Gu55m66YCB44Or44O8',
  '44Or44KS6YGp55So44GZ44KL44Go5qKx5YyF5b6F44Gh44Gr5oi744KK44CB55m76Yyy5riI44G/UVLjga/op6PpmaTjgZXjgozjgb7jgZnjgII8L3A+Jwog',
  'ICAgICAgIDpmaWVsZD09PSdxcic/JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsOOBrlFS55S75YOP44Go44CB5LuK5Zue6YG444KT44Gg55S75YOP44Gu44Gp',
  '44Gh44KJ44KS5q6L44GZ44GL6YG45oqe44GX44G+44GZ44CCPC9wPicKICAgICAgICA6JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsO+8micrZXNjKGRlc2Ny',
  'aWJlKGxhdGVzdFtmaWVsZF0pKSsnPGJyPuiHquWIhu+8micrZXNjKGRlc2NyaWJlKG1pbmVbZmllbGRdKSkrJzwvcD4nKSkuam9pbignJykKICAgICsnPGJ1',
  'dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0iYnV0dG9uIj7pgbjmip7jgpLpgannlKg8L2J1dHRvbj4nOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJy',
  'b3InKS5iZWZvcmUoc2VjdGlvbik7CiAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdzZWxlY3QnKS5mb2N1cygpOwogIHJldHVybiBuZXcgUHJvbWlzZShyZXNv',
  'bHZlPT57CiAgICBjb25zdCBkaXNtaXNzZWQ9KCk9PntzZWN0aW9uLnJlbW92ZSgpO3Jlc29sdmUobnVsbCk7fTsKICAgIGRpYWxvZy5hZGRFdmVudExpc3Rl',
  'bmVyKCdjbG9zZScsZGlzbWlzc2VkLHtvbmNlOnRydWV9KTsKICAgIHNlY3Rpb24ucXVlcnlTZWxlY3RvcignYnV0dG9uJykub25jbGljaz0oKT0+ewogICAg',
  'ICBjb25zdCBjaG9pY2VzPU9iamVjdC5mcm9tRW50cmllcyhbLi4uc2VjdGlvbi5xdWVyeVNlbGVjdG9yQWxsKCdzZWxlY3QnKV0ubWFwKChzZWxlY3QsaW5k',
  'ZXgpPT5bZmllbGRzW2luZGV4XSxzZWxlY3QudmFsdWVdKSk7CiAgICAgIGRpYWxvZy5yZW1vdmVFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkKTsK',
  'ICAgICAgc2VjdGlvbi5yZW1vdmUoKTsKICAgICAgcmVzb2x2ZShjaG9pY2VzKTsKICAgIH07CiAgfSk7Cn0KY29uc3QgY2hhbmdlZEZpZWxkcz0oYmFzZSx2',
  'YWx1ZXMpPT5PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmVudHJpZXModmFsdWVzKS5maWx0ZXIoKFtmaWVsZCx2YWx1ZV0pPT5KU09OLnN0cmluZ2lmeShi',
  'YXNlW2ZpZWxkXT8/JycpIT09SlNPTi5zdHJpbmdpZnkodmFsdWU/PycnKSkpOwphc3luYyBmdW5jdGlvbiBjb21taXQoY2hhbmdlcyx0ZXh0LGJhc2Upewog',
  'IGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoYmFzZSxjaGFuZ2VzKTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBsZXQgYmVmb3JlPU9iamVj',
  'dC5mcm9tRW50cmllcyhPYmplY3Qua2V5cyhwYXRjaCkubWFwKGZpZWxkPT5bZmllbGQsYmFzZVtmaWVsZF1dKSk7CiAgICB3aGlsZSh0cnVlKXsKICAgICAg',
  'Y29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnc2V0dGluZ3NVcGRhdGUnLHNldHRpbmdzVmVyc2lvbixwYXRjaCxiZWZvcmUpOwogICAgICBpZighcmVzcG9u',
  'c2UuY29uZmxpY3RzKXsKICAgICAgICBzZXR0aW5nc1ZlcnNpb249cmVzcG9uc2UudmVyc2lvbjsKICAgICAgICBwcmVmZXJlbmNlcz17Li4ucHJlZmVyZW5j',
  'ZXMsLi4ucmVzcG9uc2Uuc2V0dGluZ3MsbG9nOlt7YXQ6RGF0ZS5ub3coKSx0ZXh0fSwuLi5wcmVmZXJlbmNlcy5sb2ddfTsKICAgICAgICBkaWRTYXZlKE9i',
  'amVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/dGV4dDon5pyA5paw44Gu6Kit5a6a44KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAg',
  'ICB9CiAgICAgIGlmKCFkaWFsb2cub3BlbilzaG93KCfoqK3lrprjga7nq7blkIjjgpLop6PmsbonLCcnKTsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBj',
  'b25mbGljdENob2ljZXMocmVzcG9uc2UuY29uZmxpY3RzLHJlc3BvbnNlLnNldHRpbmdzLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAg',
  'ICBmb3IoY29uc3QgZmllbGQgb2YgcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRj',
  'aFtmaWVsZF07CiAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5zZXR0aW5nc1tmaWVsZF07CiAgICAgIH0KICAgIH0KICB9KTsKfQphc3luYyBmdW5j',
  'dGlvbiBzYXZlRWRpdChpdGVtLHZhbHVlcyl7CiAgY29uc3Qge2Zsb3csLi4uZWRpdGFibGV9PXZhbHVlczsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRz',
  'KGl0ZW0sZWRpdGFibGUpOwogIGxldCBiZWZvcmU9ey4uLml0ZW19OwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIHdoaWxlKHRydWUpewogICAg',
  'ICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHBhdGNofSwnZWRpdCcsYmVmb3JlKTsK',
  'ICAgICAgaWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgYWNjZXB0SXRlbShyZXNwb25zZSxPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoPyfnmbrp',
  'gIHkvp3poLzjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nOifmnIDmlrDjga7lhoXlrrnjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAg',
  'ICAgIH0KICAgICAgY29uc3QgZmllbGRzPXJlc3BvbnNlLmNvbmZsaWN0cy5pbmNsdWRlcygncm91dGUnKT9yZXNwb25zZS5jb25mbGljdHMuZmlsdGVyKGZp',
  'ZWxkPT5maWVsZCE9PSdzdG9yZScmJmZpZWxkIT09J21ldGhvZCcpOnJlc3BvbnNlLmNvbmZsaWN0czsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25m',
  'bGljdENob2ljZXMoZmllbGRzLHJlc3BvbnNlLml0ZW0scGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBv',
  'ZiBmaWVsZHMpewogICAgICAgIGlmKGZpZWxkPT09J3JvdXRlJyl7CiAgICAgICAgICBpZihjaG9pY2VzLnJvdXRlPT09J2xhdGVzdCcpe2RlbGV0ZSBwYXRj',
  'aC5zdG9yZTtkZWxldGUgcGF0Y2gubWV0aG9kO30KICAgICAgICAgIGVsc2Uge3BhdGNoLnN0b3JlPWVkaXRhYmxlLnN0b3JlO3BhdGNoLm1ldGhvZD1lZGl0',
  'YWJsZS5tZXRob2Q7fQogICAgICAgICAgZm9yKGNvbnN0IG5hbWUgb2YgWydzdG9yZScsJ21ldGhvZCcsJ3N0YXRlJywnc3RhdGVSZXZpc2lvbicsJ3FyUmV2',
  'aXNpb24nXSliZWZvcmVbbmFtZV09cmVzcG9uc2UuaXRlbVtuYW1lXTsKICAgICAgICB9ZWxzZXsKICAgICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xh',
  'dGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2UuaXRlbVtmaWVsZF07CiAgICAgICAgfQogICAgICB9',
  'CiAgICB9CiAgfSk7Cn0KZnVuY3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewogIGl0ZW1zPVtpdGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRl',
  'bS5pZCldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNhdmUodGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxv',
  'cGVyYXRpb249J3RyYW5zaXRpb24nLGJlZm9yZSl7CiAgaWYob3BlcmF0aW9uPT09J3RyYW5zaXRpb24nfHxvcGVyYXRpb249PT0ndW5kbycpewogICAgdHJ5',
  'ewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgICAgY29uc3Qgc2F2ZWQ9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lv',
  'bix7aWQ6aXRlbS5pZCxzdGF0ZTppdGVtLnN0YXRlLGhpc3RvcnlJbmRleDppdGVtLmhpc3RvcnlJbmRleH0sb3BlcmF0aW9uLGJlZm9yZSxhc1dvcmtlcigp',
  'KTsKICAgICAgICBpZighZmlsdGVyc1tmaWx0ZXJdWzFdKHNhdmVkKSlmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6c2F2ZWQuc3RhdGU9PT0nd2FpdGlu',
  'Zyc/J29wZW4nOnNhdmVkLnN0YXRlOwogICAgICAgIGFjY2VwdEl0ZW0oc2F2ZWQsdGV4dCk7CiAgICAgIH0pOwogICAgfWNhdGNoKGVycm9yKXsKICAgICAg',
  'aWYoZXJyb3IubWVzc2FnZS5pbmNsdWRlcygn5pON5L2c44GX55u044GX44Gm44GP44Gg44GV44GEJykpewogICAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxv',
  'Zy5jbG9zZSgpOwogICAgICAgIGF3YWl0IHN5bmModHJ1ZSk7CiAgICAgIH0KICAgICAgdGhyb3cgZXJyb3I7CiAgICB9CiAgfWVsc2UgYXdhaXQgdXBkYXRp',
  'bmcoYXN5bmMoKT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0K',
  'ZnVuY3Rpb24gc2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJvbGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozkuoYnOwogIGNv',
  'bnN0IHRleHQ9W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHnkIbjgafnorro',
  'qo3vvJonLCdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFIt',
  'ZVlYRDlWRmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnXS5qb2luKCdcbicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3NoYXJlP3RleHQ9',
  'JytlbmNvZGVVUklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOBp+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPjgafjgY/jgaDj',
  'gZXjgYTjgII8L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90ZXh0YXJlYT48',
  'L2xhYmVsPjxkaXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFyZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVy',
  'IiBocmVmPSInK2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicrYnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsnPC9kaXY+Jyk7',
  'CiAgY29uc3QgZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRhcmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFjdGlvbj1jb3B5',
  'LWxpbmVdJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAgICB0cnl7aWYo',
  'IWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdhdG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aWh+eroOOCkuOC',
  's+ODlOODvOOBl+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n6YG45oqe44GV44KM',
  '44Gf5paH56ug44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0KZnVuY3Rpb24g',
  'Y29uZmlybUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlw',
  'ZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1',
  'cGxvYWQoaXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9',
  'k+iAheOBq+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLjgrPjg7zjg4njga7jgrnjgq/jg6rjg7zjg7Pjgrfj',
  'g6fjg4Pjg4jvvIhQTkfvvI9KUEVH77yPV2ViUOODuzUgTULjgb7jgafvvIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2Uv',
  'cG5nLGltYWdlL2pwZWcsaW1hZ2Uvd2VicCIgcmVxdWlyZWQ+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OC',
  'kuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5p',
  'bWFnZS5maWxlc1swXTsKICAgIGlmKCFmaWxlfHwhWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8',
  'fGZpbGUuc2l6ZT41MDAwMDAwKSB0aHJvdyBFcnJvcignNSBNQuS7peS4i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV',
  '44GE44CCJyk7CiAgICB0cnl7Y29uc3QgYml0bWFwPWF3YWl0IGNyZWF0ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Ro',
  'cm93IEVycm9yKCfnlLvlg4/jgpLplovjgZHjgb7jgZvjgpPjgafjgZfjgZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9',
  'CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAg',
  'ICAgICAgY29uc3QgcmVhZGVyPW5ldyBGaWxlUmVhZGVyKCk7CiAgICAgICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3Vs',
  'dCkuc3BsaXQoJywnKVsxXSk7CiAgICAgICAgcmVhZGVyLm9uZXJyb3I9KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT',
  '44Gn44GX44Gf44CCJykpOwogICAgICAgIHJlYWRlci5yZWFkQXNEYXRhVVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgbGV0IGJlZm9yZT1pdGVtOwogICAg',
  'ICB3aGlsZSh0cnVlKXsKICAgICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxi',
  'YXNlNjQsYmVmb3JlLGFzV29ya2VyKCkpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53l',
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
  'Jykpe2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vzc0xpbmtz',
  'KCk7cmV0dXJuO30KICBpZihuYW1lPT09J3NhbXBsZS1hZGQnKXthd2FpdCB1cGRhdGVTYW1wbGVEYXRhKCdhZGQnKTtyZXR1cm47fQogIGlmKG5hbWU9PT0n',
  'c2FtcGxlLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign44K144Oz44OX44Or44KS5YmK6ZmkJywnPHA+44K144Oz44OX44Or44Gu5L6d6aC844Go5bGl',
  '5q2044KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+OCteODs+ODl+ODq+OCkuWJiumZpOOBmeOCiycsKCk9PnVwZGF0ZVNhbXBsZURhdGEoJ2RlbGV0ZScp',
  'KTsKICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0',
  'Jyl7ZWRpdChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGlu',
  'ZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndXBsb2FkJyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihu',
  'YW1lPT09J3VuZG8nKXsKICAgIGNvbnN0IGhpc3RvcnlJbmRleD1OdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpOwogICAgaWYoaGlzdG9yeUluZGV4PT09',
  'dW5kb0luZGV4KGl0ZW0pKXsKICAgICAgY29uc3QgcHJldmlvdXM9aXRlbS5zdGF0dXNIaXN0b3J5W2hpc3RvcnlJbmRleF0uZnJvbTsKICAgICAgY29uZmly',
  'bUFjdGlvbign55m66YCB5pON5L2c44KS5Y+W44KK5raI44GZJyxgJHtpdGVtSW5mbyhpdGVtKX08cD7jgZPjga7mk43kvZzjgpLlj5bjgormtojjgZfjgIHj',
  'gIwke3N0YXRlc1twcmV2aW91c11944CN44Gr5oi744GX44G+44GZ44CCPC9wPmAsJ+WPluOCiua2iOOBmScsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpwcmV2',
  'aW91cyxoaXN0b3J5SW5kZXh9LCfmk43kvZzjgpLlj5bjgormtojjgZfjgb7jgZfjgZ8nLCd1bmRvJyxpdGVtKSk7CiAgICB9CiAgICByZXR1cm47CiAgfQog',
  'IGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRlbSkpe2ZsYXNoKCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZ',
  'u+mMsuOBl+OBpuOBj+OBoOOBleOBhCcpO3JldHVybjt9CiAgY29uc3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9',
  'PT0ncGFjaycpe2F3YWl0IHB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSwn55m66YCB5b6F44Gh44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7',
  'cmV0dXJuO30KICBjb25zdCBwcm9tcHQ9bmFtZT09PSdub3RpZnknPyfosqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafj',
  'gZnjgYvvvJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3QoaXRlbSk/J+OBk+OBruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6',
  'J+OBk+OBruWVhuWTgeOBrueZuumAgeOBr+WujOS6huOBl+OBvuOBl+OBn+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vj',
  'gZfjgb7jgZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rpb24odGl0bGUsYCR7aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7',
  'Li4uaXRlbSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNbbmV4dF1944Gr44GX44G+44GX44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IHNoZWxsPWRv',
  'Y3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGVsbCcpOwpjb25zdCBzeW5jU3RhdHVzPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jLXN0YXR1cycpOwpm',
  'dW5jdGlvbiB1c2VTbmFwc2hvdChyZXN1bHQpewogIGl0ZW1zPXJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBzZXR0',
  'aW5nc1ZlcnNpb249cmVzdWx0LnZlcnNpb247CiAgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKSwuLi5yZXN1bHQu',
  'c2V0dGluZ3MsbG9nOnJlc3VsdC5sb2c/P1tdfTsKfQphc3luYyBmdW5jdGlvbiBzeW5jKG1hbnVhbD1mYWxzZSl7CiAgaWYoIWFjY291bnR8fHNhdmluZ3x8',
  'cmVmcmVzaEluUHJvZ3Jlc3N8fGRpYWxvZy5vcGVuKXJldHVybjsKICBjb25zdCBzZXF1ZW5jZT13cml0ZVNlcXVlbmNlLCBhY3RpdmVLZXk9a2V5OwogIHJl',
  'ZnJlc2hJblByb2dyZXNzPXRydWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBpZihhY2NvdW50JiZhY3Rp',
  'dmVLZXk9PT1rZXkmJnNlcXVlbmNlPT09d3JpdGVTZXF1ZW5jZSYmIXNhdmluZyYmIWRpYWxvZy5vcGVuKXsKICAgICAgcmVzdWx0Lml0ZW1zLnNvcnQoKGEs',
  'Yik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBjb25zdCB1cGRhdGU9SlNPTi5zdHJpbmdpZnkoaXRlbXMpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0',
  'Lml0ZW1zKXx8c2V0dGluZ3NWZXJzaW9uIT09KHJlc3VsdC52ZXJzaW9uPz9zZXR0aW5nc1ZlcnNpb24pfHxKU09OLnN0cmluZ2lmeShwcmVmZXJlbmNlcy5s',
  'b2cpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0LmxvZz8/cHJlZmVyZW5jZXMubG9nKTsKICAgICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgICAgaWYodXBk',
  'YXRlJiZkb2N1bWVudC5hY3RpdmVFbGVtZW50Py5pZCE9PSdzZWFyY2gnKXJlbmRlcigpOwogICAgICBlbHNlIGlmKHVwZGF0ZSYmcm9sZSE9PSdzZXR0aW5n',
  'cycpcmVuZGVyQ2FyZHMoKTsKICAgICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICB9CiAg',
  'fWNhdGNoKGVycm9yKXtpZihhY2NvdW50KXN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacn+OBp+OBjeOBvuOBm+OCk+OBp+OBl+OBn+OAguWGjeippuih',
  'jOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIGZpbmFsbHl7cmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2U7fQogIGlmKG1hbnVhbClmbGFzaChzeW5jU3RhdHVz',
  'LnRleHRDb250ZW50KTsKfQpmdW5jdGlvbiBzaWduT3V0KCl7CiAgYWNjb3VudD1udWxsO2tleT0nJztpdGVtcz1bXTsKICBzZXNzaW9uU3RvcmFnZS5yZW1v',
  'dmVJdGVtKExPR0lOX1NUT1JBR0UpOwogIHRyeXtsb2NhbFN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe30KICBpZihk',
  'aWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTthcHAucmVwbGFjZUNoaWxkcmVuKCk7c2hlbGwuaGlkZGVuPXRydWU7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3Rv',
  'cignbmF2JykuaGlkZGVuPXRydWU7Cn0KYXN5bmMgZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0',
  'PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBhY2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9J2FsbCc7CiAgICBxdWVyeT0nJztz',
  'dG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Us',
  'a2V5KTsKICAgIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7fWNhdGNoKGVycm9yKXt9CiAgICBzaGVsbC5oaWRkZW49ZmFs',
  'c2U7ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPWZhbHNlOwogICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5m',
  'b3JtYXQoRGF0ZS5ub3coKSk7CiAgICByZW5kZXIoKTsKICAgIG9wZW5JbXBvcnQoKTsKICAgIHJldHVybiB0cnVlOwogIH1jYXRjaChlcnJvcil7CiAgICBz',
  'aWduT3V0KCk7CiAgICByZXR1cm4gZmFsc2U7CiAgfQp9CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGlj',
  'aycsKCk9PntpZighc2F2aW5nKXtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTtzaWduT3V0KCk7fX0pOwpkb2N1bWVudC5xdWVy',
  'eVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3luYyh0cnVlKSk7CnJvbGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQu',
  'cXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1l',
  'fHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9J2FsbCc7cXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7aWYocm9s',
  'ZT09PSdhZG1pbicpb3BlbkltcG9ydCgpOwp9KSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PmFjdGlvbihldmVudCkuY2F0Y2goZXJy',
  'b3I9PmZsYXNoKGVycm9yLm1lc3NhZ2UpKSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQuaWQ9PT0nc2Vh',
  'cmNoJyl7cXVlcnk9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlckNhcmRzKCk7fX0pOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxl',
  'dmVudD0+ewogIGlmKGV2ZW50LnRhcmdldC5pZD09PSdzdGF0ZScpe2ZpbHRlcj1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyKCk7fQp9KTsK',
  'bGV0IGFydGVyeU9wZW5pbmc9ZmFsc2U7CmFzeW5jIGZ1bmN0aW9uIG9wZW5BcnRlcnlJbXBvcnQoZnJhZ21lbnQpewogIGlmKGFydGVyeU9wZW5pbmcpcmV0',
  'dXJuOwogIGFydGVyeU9wZW5pbmc9dHJ1ZTsKICBjb25zdCBhY3RpdmU9a2V5OwogIHRyeXsKICAgIGNvbnN0IGRhdGE9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJh',
  'ZnQnLGZyYWdtZW50KTsKICAgIGlmKGFjdGl2ZT09PWtleSYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pcmVuZGVy',
  'QXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGRhdGEpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7YXJ0ZXJ5T3Blbmlu',
  'Zz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGRhdGEpewogIGNvbnN0IHtwYXlsb2FkLGV4aXN0aW5nLGFzc2lnbm1l',
  'bnQsc3VnZ2VzdGlvbixjaGFuZ2VkfT1kYXRhOwogIGNvbnN0IGlzTWFudWFsPWFzc2lnbm1lbnQ9PT1udWxsOwogIGNvbnN0IHNhdmVkPW5ldyBNYXAoZXhp',
  'c3RpbmcubWFwKHBhcmNlbD0+W3BhcmNlbC5udW1iZXIscGFyY2VsXSkpOwogIGNvbnN0IHJvdXRlU3RvcmVzPWNvbmZpZ3VyZWRQbGFjZXMoKTsKICBjb25z',
  'dCByb3V0ZXM9b3B0aW9ucyhbWycnLCfnmbrpgIHloLTmiYDjgpLpgbjmip4nXSwuLi5yb3V0ZVN0b3Jlcy5tYXAodj0+W3Ysdl0pXSxzdWdnZXN0aW9uPy5z',
  'dG9yZT8/JycpOwogIGNvbnN0IGdldERlZmF1bHQ9KG51bWJlcixpbmRleCk9PmFzc2lnbm1lbnQ/LltudW1iZXItMV0/LltpbmRleF0/PzA7CiAgY29uc3Qg',
  'cGFyY2VsRmllbGRzPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxpbmRleCk9PnsKICAgIGNvbnN0IG51bWJlcj1pbmRleCsx',
  'LCByZWNvcmQ9c2F2ZWQuZ2V0KG51bWJlcik7CiAgICBjb25zdCBxdWFudGl0aWVzPXBheWxvYWQuaXRlbXMubWFwKChpdGVtLGkpPT57CiAgICAgIGNvbnN0',
  'IHZhbHVlPWdldERlZmF1bHQobnVtYmVyLGkpLCBsYWJlbD1lc2MoaXRlbS5sYWJlbCsn77yI5YWoJytpdGVtLnF1YW50aXR5KyfvvIknKTsKICAgICAgaWYo',
  'IWlzTWFudWFsJiYhdmFsdWUpcmV0dXJuICcnOwogICAgICByZXR1cm4gaXNNYW51YWw/JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0icS0nK251bWJl',
  'cisnLScraSsnIiB0eXBlPSJudW1iZXIiIG1pbj0iMCIgbWF4PSInK2l0ZW0ucXVhbnRpdHkrJyIgc3RlcD0iMSIgdmFsdWU9IicrdmFsdWUrJyIgcmVxdWly',
  'ZWQ+PC9sYWJlbD4nCiAgICAgICAgOic8bGk+JytsYWJlbCsnIMOXICcrdmFsdWUrJzwvbGk+JzsKICAgIH0pLmpvaW4oJycpOwogICAgY29uc3Qgc3RhdHVz',
  'PXJlY29yZD8nPHA+55m76Yyy5riI44G/IMK3ICcrZXNjKHN0YXRlc1tyZWNvcmQuc3RhdGVdPz9yZWNvcmQuc3RhdGUpKyc8L3A+JzonPGxhYmVsIGNsYXNz',
  'PSJjaGVjayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJwYXJjZWwiIHZhbHVlPSInK251bWJlcisnIiBjaGVja2VkPuOBk+OBruiNt+eJqeOCkueZ',
  'u+mMsjwvbGFiZWw+JzsKICAgIHJldHVybiAnPGZpZWxkc2V0PjxsZWdlbmQ+6I2354mpICcrbnVtYmVyKycgwrcgJytlc2MocGF5bG9hZC5wYXJjZWxHcm91',
  'cElkKyc6JytudW1iZXIpKyc8L2xlZ2VuZD4nK3N0YXR1cysKICAgICAgKGNoYW5nZWQ/Jyc6aXNNYW51YWw/cXVhbnRpdGllczonPHVsPicrcXVhbnRpdGll',
  'cysnPC91bD4nKSsKICAgICAgKCFjaGFuZ2VkJiYhcmVjb3JkPyc8bGFiZWw+5Luj6KGo5YaZ55yfPHNlbGVjdCBuYW1lPSJwaG90by0nK251bWJlcisnIj48',
  'L3NlbGVjdD48L2xhYmVsPic6JycpKyc8L2ZpZWxkc2V0Pic7CiAgfSkuam9pbignJyk7CiAgY29uc3Qgcm91dGVGaWVsZHM9JzxsYWJlbD7nmbrpgIHloLTm',
  'iYA8c2VsZWN0IG5hbWU9InJvdXRlLXN0b3JlIiByZXF1aXJlZD4nK3JvdXRlcysnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+55m66YCB5pa55rOVPHNlbGVj',
  'dCBuYW1lPSJyb3V0ZS1tZXRob2QiIHJlcXVpcmVkPjwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFtbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aE',
  'j++8iScsJ3BhdHRlcm5OYW1lJyxwYXlsb2FkLnBhdHRlcm5OYW1lXV0pOwogIGNvbnN0IHN1Ym1pdD1jaGFuZ2VkfHxleGlzdGluZy5sZW5ndGg9PT1wYXls',
  'b2FkLnBhcmNlbENvdW50PycnOnJvdXRlRmllbGRzKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPumBuOOCk+OBoOiNt+eJqeOCkueZ',
  'u+mMsuOBmeOCizwvYnV0dG9uPic7CiAgY29uc3Qgd2FybmluZz1jaGFuZ2VkPyc8cCBjbGFzcz0iZXJyb3IiPkFydGVyeeOBruaYjue0sOOBjOWIneWbnuS/',
  'neWtmOaZguOBi+OCieWkieOCj+OCiuOBvuOBl+OBn+OAguaXouWtmOS+nemgvOOBr+S4iuabuOOBjeOBm+OBmuOAgeaui+OCiuOBruiNt+eJqeOBr+eZu+mM',
  'suOBp+OBjeOBvuOBm+OCk+OAgjwvcD4nOicnOwogIGNvbnN0IGFsbFNhdmVkPSFjaGFuZ2VkJiZleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBhcmNlbENv',
  'dW50Pyc8cCByb2xlPSJzdGF0dXMiPuOBmeOBueOBpuOBruiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmeOAgjwvcD4nOicnOwogIHNob3coJ0FydGVyeeOB',
  'i+OCieeZuumAgeS+nemgvOOCkueZu+mMsicsJzxwPuWHuuiNt+eVquWPtyAnK2VzYyhwYXlsb2FkLnNvdXJjZU9yZGVySWQpKycgwrcgJytlc2MocGF5bG9h',
  'ZC5wbGF0Zm9ybSkrJzwvcD48cCBjbGFzcz0ic3VidGxlIj5BcnRlcnnjga7nmbrpgIHmg4XloLHvvJonK2VzYyhbcGF5bG9hZC5tZXRob2QscGF5bG9hZC5w',
  'YXR0ZXJuTmFtZV0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyDCtyAnKSkrJzwvcD4nK3dhcm5pbmcrYWxsU2F2ZWQrJzxmb3JtPicrcGFyY2VsRmllbGRzK3N1',
  'Ym1pdCsnPC9mb3JtPicpOwogIGlmKCFzdWJtaXQpcmV0dXJuOwogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKSwgcGxhY2U9Zm9y',
  'bS5lbGVtZW50c1sncm91dGUtc3RvcmUnXSwgbWV0aG9kPWZvcm0uZWxlbWVudHNbJ3JvdXRlLW1ldGhvZCddOwogIGNvbnN0IHF1YW50aXRpZXM9KCk9PmFz',
  'c2lnbm1lbnQ/P0FycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+cGF5bG9hZC5pdGVtcy5tYXAoKF8saSk9Pk51bWJlcihm',
  'b3JtLmVsZW1lbnRzWydxLScrKG4rMSkrJy0nK2ldLnZhbHVlKSkpOwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29u',
  'ZmlndXJlZE1ldGhvZHMocGxhY2UudmFsdWUpLm1hcCh2YWx1ZT0+W3ZhbHVlLHZhbHVlXSk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn',
  '55m66YCB5pa55rOV44KS6YG45oqeJ10sLi4uY2hvaWNlc10scGxhY2UudmFsdWU9PT1zdWdnZXN0aW9uPy5zdG9yZT9zdWdnZXN0aW9uPy5tZXRob2Q6Jycp',
  'OwogICAgaWYoY2hvaWNlcy5sZW5ndGg9PT0xKW1ldGhvZC52YWx1ZT1jaG9pY2VzWzBdWzBdOwogIH07CiAgY29uc3QgdXBkYXRlUGhvdG9zPSgpPT57CiAg',
  'ICBjb25zdCBncmlkPXF1YW50aXRpZXMoKTsKICAgIGdyaWQuZm9yRWFjaCgocm93LGluZGV4KT0+ewogICAgICBjb25zdCBzZWxlY3Q9Zm9ybS5lbGVtZW50',
  'c1sncGhvdG8tJysoaW5kZXgrMSldOwogICAgICBpZighc2VsZWN0KXJldHVybjsKICAgICAgY29uc3QgcGhvdG9zPVsuLi5uZXcgTWFwKHBheWxvYWQuaXRl',
  'bXMuZmxhdE1hcCgoaXRlbSxpKT0+cm93W2ldPjAmJml0ZW0ucGhvdG9Vcmw/W1tpdGVtLnBob3RvVXJsLGl0ZW0ubGFiZWxdXTpbXSkpXTsKICAgICAgY29u',
  'c3QgY2hvc2VuPXBob3Rvcy5zb21lKChbdXJsXSk9PnVybD09PXNlbGVjdC52YWx1ZSk/c2VsZWN0LnZhbHVlOnBob3Rvc1swXT8uWzBdPz8nJzsKICAgICAg',
  'c2VsZWN0LmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+WGmeecn+OBquOBlyddLC4uLnBob3Rvc10sY2hvc2VuKTsKICAgIH0pOwogIH07CiAgcGxhY2UuYWRk',
  'RXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRh',
  'cmdldC5uYW1lPy5zdGFydHNXaXRoKCdxLScpKXVwZGF0ZVBob3RvcygpO30pOwogIHVwZGF0ZU1ldGhvZHMoKTt1cGRhdGVQaG90b3MoKTsKICBoYW5kbGVG',
  'b3JtKGFzeW5jIGN1cnJlbnQ9PnsKICAgIGNvbnN0IG51bWJlcnM9Wy4uLm5ldyBGb3JtRGF0YShjdXJyZW50KS5nZXRBbGwoJ3BhcmNlbCcpXS5tYXAoTnVt',
  'YmVyKTsKICAgIGNvbnN0IHBob3Rvcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PmZvcm0uZWxlbWVudHNbJ3Bob3Rv',
  'LScrKG4rMSldPy52YWx1ZT8/JycpOwogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnYXJ0ZXJ5',
  'U2F2ZScsZnJhZ21lbnQse251bWJlcnMsYXNzaWdubWVudDpxdWFudGl0aWVzKCksc3RvcmU6cGxhY2UudmFsdWUsbWV0aG9kOm1ldGhvZC52YWx1ZSxwYXR0',
  'ZXJuTmFtZTpjdXJyZW50LmVsZW1lbnRzLnBhdHRlcm5OYW1lLnZhbHVlLnRyaW0oKSxwaG90b3N9KTsKICAgICAgY29uc3QgY2hhbmdlZElkcz1uZXcgU2V0',
  'KHJlc3VsdC5jcmVhdGVkLm1hcChpdGVtPT5pdGVtLmlkKSk7CiAgICAgIGl0ZW1zPVsuLi5yZXN1bHQuY3JlYXRlZCwuLi5pdGVtcy5maWx0ZXIoaXRlbT0+',
  'IWNoYW5nZWRJZHMuaGFzKGl0ZW0uaWQpKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGZpbHRlcj0nYWxsJztzdG9yZUZpbHRl',
  'cj0nJztxdWVyeT0nJztsaW1pdD0yNDsKICAgICAgZGlkU2F2ZShyZXN1bHQuY3JlYXRlZC5sZW5ndGg/J0FydGVyeeOBrueZuumAgeS+nemgvOOCkicrcmVz',
  'dWx0LmNyZWF0ZWQubGVuZ3RoKyfku7bnmbvpjLLjgZfjgb7jgZfjgZ8nOifpgbjjgpPjgaDojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZknKTsKICAgICAg',
  'Y29uc3QgYWZ0ZXI9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50KTsKICAgICAgaWYoYWZ0ZXIuZXhpc3RpbmcubGVuZ3RoPT09YWZ0ZXIucGF5',
  'bG9hZC5wYXJjZWxDb3VudCl7cGVuZGluZ0ltcG9ydD1udWxsO2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO30KICAgICAgcmVu',
  'ZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGFmdGVyKTsKICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIG9wZW5JbXBvcnQoKXsKICBpZihhY2NvdW50',
  'IT09J2FkbWluJ3x8cm9sZSE9PSdhZG1pbid8fCFwZW5kaW5nSW1wb3J0fHxkaWFsb2cub3BlbilyZXR1cm47CiAgaWYocGVuZGluZ0ltcG9ydC5zb3VyY2U9',
  'PT0nYXJ0ZXJ5Jyl7b3BlbkFydGVyeUltcG9ydChwZW5kaW5nSW1wb3J0LmZyYWdtZW50KTtyZXR1cm47fQogIGNvbnN0IGRyYWZ0PXBlbmRpbmdJbXBvcnQ7',
  'CiAgaWYoZHJhZnQubG9hZGluZylyZXR1cm47CiAgZHJhZnQubG9hZGluZz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHN1Z2dlc3Rpb249YXdhaXQgY2FsbCgn',
  'aW5zdHJ1bWVudFJvdXRlJyx7c3RvcmU6ZHJhZnQuc3RvcmUsbWV0aG9kOmRyYWZ0Lm1ldGhvZCxwYXR0ZXJuTmFtZTpkcmFmdC5wYXR0ZXJuTmFtZX0pOwog',
  'ICAgaWYocGVuZGluZ0ltcG9ydD09PWRyYWZ0JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbillZGl0KG51bGwsZHJh',
  'ZnQsc3VnZ2VzdGlvbik7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXtkcmFmdC5sb2FkaW5nPWZhbHNlO30KfQpm',
  'dW5jdGlvbiByZWFkSW1wb3J0KHZhbHVlKXsKICBpZih2YWx1ZT8uc3RhcnRzV2l0aCgnYXJ0ZXJ5PScpKXsKICAgIGNvbnN0IGZyYWdtZW50PXZhbHVlLnNs',
  'aWNlKCdhcnRlcnk9Jy5sZW5ndGgpOwogICAgaWYoZnJhZ21lbnQubGVuZ3RoPjE4MDAwKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44GM6ZW344GZ44GO44G+',
  '44GZ44CCJyk7cmV0dXJuO30KICAgIHRyeXsKICAgICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudChmcmFnbWVudCkpOwogICAg',
  'ICBpZighZGF0YXx8ZGF0YS5zb3VyY2UhPT0nYXJ0ZXJ5J3x8ZGF0YS52ZXJzaW9uIT09MXx8IUFycmF5LmlzQXJyYXkoZGF0YS5pdGVtcykpdGhyb3cgRXJy',
  'b3IoJ2ludmFsaWQnKTsKICAgICAgcGVuZGluZ0ltcG9ydD17c291cmNlOidhcnRlcnknLGZyYWdtZW50fTsKICAgICAgb3BlbkltcG9ydCgpOwogICAgfWNh',
  'dGNoKGVycm9yKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJyk7fQogICAgcmV0dXJuOwogIH0K',
  'ICBpZighdmFsdWU/LnN0YXJ0c1dpdGgoJ2luc3RydW1lbnQ9Jyl8fHZhbHVlLmxlbmd0aD44MDAwKXJldHVybjsKICB0cnl7CiAgICBjb25zdCBkYXRhPUpT',
  'T04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KHZhbHVlLnNsaWNlKCdpbnN0cnVtZW50PScubGVuZ3RoKSkpOwogICAgaWYoIWRhdGF8fHR5cGVvZiBkYXRh',
  'LnNvdXJjZU9yZGVySWQhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEuY29kZSE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5uYW1lIT09J3N0cmluZycpdGhyb3cg',
  'RXJyb3IoJ+eZuumAgeS+nemgvOOBruW9ouW8j+OBjOeEoeWKueOBp+OBmeOAgicpOwogICAgY29uc3QgaGludD12YWx1ZT0+dHlwZW9mIHZhbHVlPT09J3N0',
  'cmluZyc/dmFsdWUudHJpbSgpLnNsaWNlKDAsMTAwKTonJzsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VPcmRlcklkLGNv',
  'ZGU6ZGF0YS5jb2RlLG5hbWU6ZGF0YS5uYW1lLHBsYXRmb3JtOmRhdGEucGxhdGZvcm0sCiAgICAgIHN0b3JlOmhpbnQoZGF0YS5zdG9yZSksbWV0aG9kOmhp',
  'bnQoZGF0YS5tZXRob2QpLHBhdHRlcm5OYW1lOmhpbnQoZGF0YS5wYXR0ZXJuTmFtZSkscGhvdG9Vcmw6c2FmZVVybChkYXRhLnBob3RvVXJsKX07CiAgICBv',
  'cGVuSW1wb3J0KCk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaCgn5qW95Zmo566h55CG44GL44KJ44Gu55m66YCB5L6d6aC844KS6Kqt44G/6L6844KB44G+44Gb',
  '44KT44Gn44GX44Gf44CCJyk7fQp9Cmdvb2dsZS5zY3JpcHQudXJsLmdldExvY2F0aW9uKGFzeW5jICh7aGFzaH0pPT57CiAgaWYoaGFzaD8uc3RhcnRzV2l0',
  'aCgnYWNjZXNzPScpKXsKICAgIGNvbnN0IHRva2VuPWhhc2guc2xpY2UoJ2FjY2Vzcz0nLmxlbmd0aCk7CiAgICBpZighL15bYS16MC05XXs0MH0kLy50ZXN0',
  'KHRva2VuKXx8IWF3YWl0IHNpZ25Jbih0b2tlbikpZmxhc2goJ+OCouOCr+OCu+OCuVVSTOOBjOeEoeWKueOBp+OBmeOAgicpOwogICAgcmV0dXJuOwogIH0K',
  'ICByZWFkSW1wb3J0KGhhc2gpOwogIGxldCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7',
  'dHJ5e3NhdmVkS2V5PWxvY2FsU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWdu',
  'SW4oc2F2ZWRLZXkpOwp9KTsKc2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRM',
  'aXN0ZW5lcigndmlzaWJpbGl0eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
