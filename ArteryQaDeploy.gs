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
      if(r.skipNotification!==undefined&&(r.skipNotification!==true||r.pack))throw Error('発送通知不要は、発送待ちを経由しないルールで選択してください。');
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
  'c3RhdHVzJyk7CmNvbnN0IHJvbGVzID0gWydhZG1pbicsJ3dvcmtlcicsJ3NldHRpbmdzJ107CmNvbnN0IExPR0lOX1NUT1JBR0U9J3NoaXBwaW5nLWFydGVy',
  'eS1xYS1rZXknOwpjb25zdCBMT0dJTl9VUkw9J2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNienBTNnBxaEZ5UWhzdlBQY2FyX0NN',
  'LWZfOHZWS3ctcmRXUVVBeGs0ckRNQUNLYUtmcng0blpJS1poVmVqekVyYVIwbFEvZXhlYyc7CmNvbnN0IGFzV29ya2VyPSgpPT5hY2NvdW50PT09J2FkbWlu',
  'JyYmcm9sZT09PSd3b3JrZXInOwpjb25zdCBkYXRlID0gbmV3IEludGwuRGF0ZVRpbWVGb3JtYXQoJ2phLUpQJyx7ZGF0ZVN0eWxlOidzaG9ydCcsdGltZVN0',
  'eWxlOidzaG9ydCd9KTsKbGV0IHBlbmRpbmdJbXBvcnQ9bnVsbDsKbGV0IGl0ZW1zPVtdLCByb2xlPSd3b3JrZXInLCBhY2NvdW50PW51bGwsIGtleT0nJywg',
  'c2V0dGluZ3NWZXJzaW9uPTAsIHJlZnJlc2hJblByb2dyZXNzPWZhbHNlLCB3cml0ZVNlcXVlbmNlPTA7CmxldCBmaWx0ZXIgPSByb2xlID09PSAnYWRtaW4n',
  'ID8gJ2FsbCcgOiAnb3BlbicsIHN0b3JlRmlsdGVyID0gJycsIHF1ZXJ5ID0gJycsIGxpbWl0ID0gMjQ7CmxldCBzYXZpbmcgPSBmYWxzZSwgbm90aWNlVGlt',
  'ZXI7CmNvbnN0IGVzYyA9IHZhbHVlID0+IFN0cmluZyh2YWx1ZSA/PyAnJykucmVwbGFjZSgvWyY8PiInXS9nLCBjID0+ICh7JyYnOicmYW1wOycsJzwnOicm',
  'bHQ7JywnPic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgYnRuID0gKGFjdGlvbixsYWJlbCxzdHlsZT0nJykgPT4gYDxi',
  'dXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0iJHthY3Rpb259IiBjbGFzcz0iJHtzdHlsZX0iPiR7bGFiZWx9PC9idXR0b24+YDsKY29uc3Qgb3B0',
  'aW9ucyA9ICh2YWx1ZXMsY3VycmVudCkgPT4gdmFsdWVzLm1hcCgoW3ZhbHVlLGxhYmVsXSkgPT4gYDxvcHRpb24gdmFsdWU9IiR7ZXNjKHZhbHVlKX0iICR7',
  'dmFsdWU9PT1jdXJyZW50PydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGxhYmVsKX08L29wdGlvbj5gKS5qb2luKCcnKTsKY29uc3Qgbm9ybWFsaXplID0gdmFsdWUg',
  'PT4gdmFsdWUubm9ybWFsaXplKCdORktDJykudG9Mb3dlckNhc2UoKTsKY29uc3QgbmVlZHNRciA9IGl0ZW0gPT4gaXNPcGVuKGl0ZW0pICYmIGl0ZW0uZmxv',
  'dy5xckJ5ICE9PSAnbm9uZScgJiYgIWl0ZW0ucXI7CmNvbnN0IGZpbHRlcnMgPSB7CiAgYWxsOlsn44GZ44G544GmJywgKCkgPT4gdHJ1ZV0sb3BlbjpbJ+ac',
  'queZuumAgeOBmeOBueOBpicsaXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2FpdGluZyxpPT5pLnN0YXRlPT09J3dhaXRpbmcnXSxwYWNrZWQ6W3N0YXRl',
  'cy5wYWNrZWQsaT0+aS5zdGF0ZT09PSdwYWNrZWQnXSwKICBkb25lOltzdGF0ZXMuZG9uZSxpPT5pLnN0YXRlPT09J2RvbmUnXSxub3RpZmllZDpbc3RhdGVz',
  'Lm5vdGlmaWVkLGk9Pmkuc3RhdGU9PT0nbm90aWZpZWQnXSwKICBxcjpbJ1FS44Kz44O844OJ5pyq55m76YyyJyxuZWVkc1FyXSwKICBub3RpZmljYXRpb246',
  'WyfnmbrpgIHpgJrnn6XmnKrlh6bnkIYnLGk9Pmkuc3RhdGU9PT0nZG9uZScmJiFpLmZsb3cuc2tpcE5vdGlmaWNhdGlvbl0sY2FuY2VsbGVkOltzdGF0ZXMu',
  'Y2FuY2VsbGVkLGk9Pmkuc3RhdGU9PT0nY2FuY2VsbGVkJ10KfTsKY29uc3QgcG9zdCA9IGl0ZW0gPT4gaXRlbS5zdG9yZSA9PT0gJ+ODneOCueODiOaKleWH',
  'vSc7CmNvbnN0IHNhZmVVcmwgPSB2YWx1ZSA9PiB7CiAgdHJ5IHtjb25zdCB1cmw9bmV3IFVSTCh2YWx1ZSk7cmV0dXJuIFsnaHR0cDonLCdodHRwczonXS5p',
  'bmNsdWRlcyh1cmwucHJvdG9jb2wpP3VybC5ocmVmOicnO30KICBjYXRjaHtyZXR1cm4gJyc7fQp9Owpjb25zdCBiYWRnZXMgPSBpdGVtID0+ICc8c3BhbiBj',
  'bGFzcz0iYmFkZ2UiPicrKGl0ZW0ucXI/J1FS55m76Yyy5riI44G/JzppdGVtLmZsb3cucXJCeT09PSdub25lJz8nUVLkuI3opoEnOidRUuacqueZu+mMsiDC',
  'tyAnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKSsnPC9zcGFuPic7CmNvbnN0IGRlZmF1bHRzID0gKCkgPT4gKHtwbGFjZXM6Wy4uLnN0b3Jlc10sbWV0aG9k',
  'czpbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOBhuODkeODg+OCrycsJ+OChuOBhuOD',
  'keOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXSxsb2c6W119KTsKY29uc3QgcXJSb2xlcz17YWRtaW46J+eu',
  'oeeQhuiAhScsd29ya2VyOifnmbrpgIHmi4XlvZPogIUnLG5vbmU6J+eZu+mMsuS4jeimgSd9Owpjb25zdCBkZWZhdWx0Rmxvdz1zdG9yZT0+c3RvcmU9PT0n',
  '44Od44K544OI5oqV5Ye9Jz97cXJCeTond29ya2VyJyxwYWNrOmZhbHNlfTp7cXJCeTonYWRtaW4nLHBhY2s6dHJ1ZX07CmNvbnN0IHdpdGhGbG93PWl0ZW09',
  'Pih7Li4uaXRlbSxmbG93Oml0ZW0uZmxvdz8/ey4uLmRlZmF1bHRGbG93KGl0ZW0uc3RvcmUpLC4uLihpdGVtLnFyUmVxdWlyZWQ9PT1mYWxzZSYmIXBvc3Qo',
  'aXRlbSk/e3FyQnk6J25vbmUnfTp7fSl9fSk7CmNvbnN0IGZsb3dMYWJlbD1mbG93PT5mbG93LnNraXBOb3RpZmljYXRpb24/J+ebtOaOpeeZuumAgea4iOOB',
  'v++8iOeZuumAgemAmuefpeS4jeimge+8iSc6Zmxvdy5wYWNrPyfnmbrpgIHlvoXjgaHjgpLntYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nOwpmdW5jdGlv',
  'biB1bmRvSW5kZXgoaXRlbSl7CiAgZm9yKGNvbnN0IFtpbmRleCxlbnRyeV0gb2YgKGl0ZW0uc3RhdHVzSGlzdG9yeT8/W10pLmVudHJpZXMoKSl7CiAgICBp',
  'ZihlbnRyeS5raW5kPT09J3JvdXRlJ3x8ZW50cnkua2luZD09PSdjcmVhdGUnKWJyZWFrOwogICAgaWYoZW50cnkua2luZD09PSdtb3ZlJyYmIWVudHJ5LnJl',
  'dmVydGVkKXsKICAgICAgcmV0dXJuIGVudHJ5LnRvPT09aXRlbS5zdGF0ZSYmKHJvbGU9PT0nYWRtaW4nfHxlbnRyeS5ieT09PSd3b3JrZXInfHxlbnRyeS5h',
  'c1dvcmtlcik/aW5kZXg6LTE7CiAgICB9CiAgfQogIHJldHVybiAtMTsKfQpsZXQgaGlzdG9yeU9wZW49ZmFsc2U7CmZ1bmN0aW9uIHJlbmRlckhpc3Rvcnko',
  'KXsKICBjb25zdCB0YXJnZXQ9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoaXBwaW5nLWhpc3RvcnknKTsKICBjb25zdCBmb3JtYXQ9ZW50cnk9PmRhdGUu',
  'Zm9ybWF0KGVudHJ5LmF0KSsnIMK3ICcrKGVudHJ5LmJ5PT09J3dvcmtlcic/J+eZuumAgeaLheW9k+iAhSc6J+euoeeQhuiAhScpKycgwrcgJysKICAgIChl',
  'bnRyeS5raW5kPT09J2NyZWF0ZSc/J+S+nemgvOeZu+mMsic6ZW50cnkua2luZD09PSdyb3V0ZSc/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6ZW50cnku',
  'a2luZD09PSd1bmRvJz8n54q25oWL44KS5oi744GZJzon54q25oWL44KS5aSJ5pu0JykrCiAgICAnIMK3ICcrKGVudHJ5LmZyb20/c3RhdGVzW2VudHJ5LmZy',
  'b21dKycg4oaSICc6JycpK3N0YXRlc1tlbnRyeS50b107CiAgY29uc3QgZ3JvdXBzPWl0ZW1zLmZpbHRlcihpdGVtPT5pdGVtLnN0YXR1c0hpc3Rvcnk/Lmxl',
  'bmd0aCkKICAgIC5zb3J0KChhLGIpPT5iLnN0YXR1c0hpc3RvcnlbMF0uYXQtYS5zdGF0dXNIaXN0b3J5WzBdLmF0KTsKICB0YXJnZXQuaW5uZXJIVE1MPSc8',
  'ZGV0YWlscyAnKyhoaXN0b3J5T3Blbj8nb3Blbic6JycpKyc+PHN1bW1hcnk+55m66YCB5bGl5q2077yIJytncm91cHMubGVuZ3RoKyfllYblk4HvvIk8L3N1',
  'bW1hcnk+JysKICAgIChncm91cHMubWFwKGl0ZW09PnsKICAgICAgY29uc3QgYXZhaWxhYmxlPXVuZG9JbmRleChpdGVtKTsKICAgICAgcmV0dXJuICc8c2Vj',
  'dGlvbiBjbGFzcz0iZW50cnkiIGRhdGEtaWQ9IicrZXNjKGl0ZW0uaWQpKyciPjxoMj4nK2VzYyhpdGVtLmNvZGUrJyDCtyAnK2l0ZW0ubmFtZSkrJzwvaDI+',
  'PHVsIGNsYXNzPSJjYXRhbG9nIj4nKwogICAgICAgIGl0ZW0uc3RhdHVzSGlzdG9yeS5tYXAoKGVudHJ5LGkpPT4nPGxpPjxzcGFuPicrZXNjKGZvcm1hdChl',
  'bnRyeSkpKyhlbnRyeS5yZXZlcnRlZD8nIMK3IOWPlua2iOa4iOOBvyc6JycpKyc8L3NwYW4+JysKICAgICAgICAgIChlbnRyeS5raW5kPT09J21vdmUnJiYh',
  'ZW50cnkucmV2ZXJ0ZWQ/JzxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iZGFuZ2VyIiBkYXRhLWFjdGlvbj0idW5kbyIgZGF0YS1pbmRleD0iJytpKyci',
  'JysKICAgICAgICAgICAgKGF2YWlsYWJsZT09PWk/Jyc6JyBkaXNhYmxlZCB0aXRsZT0i5b6M57aa44Gu5pON5L2c44KS5YWI44Gr5Y+W44KK5raI44GX44Gm',
  '44GP44Gg44GV44GEIicpKyc+5YmK6ZmkPC9idXR0b24+JzonJykrJzwvbGk+Jykuam9pbignJykrJzwvdWw+PC9zZWN0aW9uPic7CiAgICB9KS5qb2luKCcn',
  'KXx8JzxwPueZuumAgeWxpeattOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPic7CiAgY29uc3QgZGV0YWlscz10YXJnZXQucXVlcnlT',
  'ZWxlY3RvcignZGV0YWlscycpOwogIGRldGFpbHMuYWRkRXZlbnRMaXN0ZW5lcigndG9nZ2xlJywoKT0+e2lmKGRldGFpbHMuaXNDb25uZWN0ZWQpaGlzdG9y',
  'eU9wZW49ZGV0YWlscy5vcGVuO30pOwp9CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+OD',
  'iCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfj',
  'gobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRN',
  'YXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVz',
  'W2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7',
  'CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVt',
  'LnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7CgogIGlmKGl0ZW0u',
  'cXImJihyb2xlPT09J2FkbWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKSkgYWN0aW9ucy5wdXNoKGJ0bigncXInLCdRUuOCs+ODvOODieihqOekuics',
  'cm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1hcnknOicnKSk7CiAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRlbS5m',
  'bG93LnBhY2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8',
  'KCFpdGVtLmZsb3cucGFjayYmaXRlbS5zdGF0ZT09PSd3YWl0aW5nJykpIGFjdGlvbnMucHVzaChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24gZGlzYWJsZWQ+',
  '55m66YCB5a6M5LqG77yIUVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRuKCdzaGlwJywn55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidwcmltYXJ5Jykp',
  'OwogIGlmKHJvbGU9PT0nYWRtaW4nJiZpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsK',
  'ICAgIGlmKGl0ZW0uc3RhdGU9PT0nZG9uZScmJiFpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB',
  '6YCa55+l5riI44G/44Gr44GZ44KLJywncHJpbWFyeScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt44Oj',
  '44Oz44K744OrJywnZGFuZ2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz1hY3Rpb25zOwogIHJldHVybiBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEt',
  'aWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0uc3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRlXX08',
  'L3NwYW4+PHNwYW4gY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAgJHtpdGVtLnN0YXRlPT09J2RvbmUnJiZpdGVtLmZs',
  'b3cuc2tpcE5vdGlmaWNhdGlvbj8nPHAgY2xhc3M9InN1YnRsZSI+55m66YCB6YCa55+l5LiN6KaBPC9wPic6Jyd9CiAgJHtpdGVtLmV4dGVybmFsPy5zb3Vy',
  'Y2U9PT0nYXJ0ZXJ5Jz9gPHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7ZXNjKGl0ZW0uZXh0ZXJuYWwuc291cmNlT3JkZXJJZCl9IMK3IOiNt+eJqSAke2Vz',
  'YyhpdGVtLmV4dGVybmFsLnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+JHtlc2MoaXRlbS5uYW1lKX0ke2l0ZW0uc2FtcGxlPycgPHNwYW4gY2xhc3M9ImJh',
  'ZGdlIj7jgrXjg7Pjg5fjg6s8L3NwYW4+JzonJ308L2gyPiR7c2FmZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2Vz',
  'YyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX0iIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5w',
  'aG90b1VybCkpfTwvYT48L3A+YDoiIn08ZGl2PiR7ZXNjKGl0ZW0uc3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3Vi',
  'dGxlIj4ke2VzYyhpdGVtLnBsYXRmb3JtKX0ke2l0ZW0ubG9jYXRpb24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9',
  'PC9kaXY+CiAgJHtpdGVtLnBhdHRlcm5OYW1lID8gYDxkaXYgY2xhc3M9InN1YnRsZSI+6YCB5paZ44OR44K/44O844OzICR7ZXNjKGl0ZW0ucGF0dGVybk5h',
  'bWUpfTwvZGl2PmAgOiAnJ30ke2l0ZW0uaW5zdHJ1Y3Rpb25zID8gYDxwIGNsYXNzPSJpbnN0cnVjdGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08',
  'L3A+YCA6ICcnfTxkaXYgY2xhc3M9ImJhZGdlcyI+JHtiYWRnZXMoaXRlbSl9PC9kaXY+PGRpdiBjbGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcn',
  'KX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5jdGlvbiB2aXNpYmxlSXRlbXMoKXtyZXR1cm4gaXRlbXM7fQpmdW5jdGlvbiByZW5kZXIoKXsKICBmb3IoY29u',
  'c3QgbmFtZSBvZiByb2xlcyl7CiAgICBjb25zdCB0YWI9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSk7CiAgICB0YWIuaGlkZGVuPWFjY291bnQh',
  'PT0nYWRtaW4nOwogICAgdGFiLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmcocm9sZT09PW5hbWUpKTsKICB9CiAgZG9jdW1lbnQucXVlcnlT',
  'ZWxlY3RvcignI2FjdG9yJykudGV4dENvbnRlbnQ9YXNXb3JrZXIoKT8n55m66YCB5ouF5b2T6ICF55S76Z2i77yI566h55CG6ICF77yJJzphY2NvdW50PT09',
  'J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRpbmdzJyl7cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47fQog',
  'IGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZScsJ3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0',
  'aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSBbJ2FsbCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNl',
  'bGxlZCddOwogIGFwcC5pbm5lckhUTUwgPSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumA',
  'geOBmeOCi+WVhuWTgSd9PC9oMT4ke3JvbGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308',
  'L2Rpdj4KICA8ZGl2IGNsYXNzPSJzdGF0cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9',
  'IiR7a2V5fSIgYXJpYS1wcmVzc2VkPSIke2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIo',
  'ZmlsdGVyc1trZXldWzFdKS5sZW5ndGh95Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xl',
  'PSJncm91cCIgYXJpYS1sYWJlbD0i55m66YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFj',
  'ZXMsLi4uaXRlbXMubWFwKGk9Pmkuc3RvcmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJw',
  'bGFjZSIgZGF0YS1wbGFjZT0iJytlc2ModmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8',
  'L2J1dHRvbj4nKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxh',
  'YmVsPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtl',
  'c2MocXVlcnkpfSI+PHNlbGVjdCBpZD0ic3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tl',
  'eSxmaWx0ZXJzW2tleV1bMF1dKSxmaWx0ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBv',
  'bGl0ZSI+PC9wPjxkaXYgaWQ9ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+PHNlY3Rpb24g',
  'aWQ9InNoaXBwaW5nLWhpc3RvcnkiIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PC9zZWN0aW9uPgpgOwogIHJlbmRlckNhcmRzKCk7Cn0KZnVuY3Rp',
  'b24gcmVuZGVyU2V0dGluZ3MoKXsKICBjb25zdCBhY3Rpb25zPShrZXksaSxsYWJlbCk9PlsndXAnLCdkb3duJ10ubWFwKChkaXJlY3Rpb24saW5kZXgpPT57',
  'CiAgICBjb25zdCBkaXNhYmxlZD1pKyhpbmRleD8xOi0xKTwwfHxpKyhpbmRleD8xOi0xKT49cHJlZmVyZW5jZXNba2V5XS5sZW5ndGg7CiAgICBjb25zdCBu',
  'YW1lPWxhYmVsKyfjgpInKyhpbmRleD8n5LiLJzon5LiKJykrJ+OBuOenu+WLlSc7CiAgICByZXR1cm4gJzxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFj',
  'dGlvbj0ic2V0dGluZ3MtJytkaXJlY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraSsnIiBhcmlhLWxhYmVsPSInK2VzYyhuYW1l',
  'KSsnIiB0aXRsZT0iJytlc2MobmFtZSkrJyInKyhkaXNhYmxlZD8nIGRpc2FibGVkJzonJykrJz4nKyhpbmRleD8n4oaTJzon4oaRJykrJzwvYnV0dG9uPic7',
  'CiAgfSkuam9pbignJykrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsa2V5LGksJ+WJiumZpCcp',
  'OwogIGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xhYmVsKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+',
  'JytwcmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8L3NwYW4+JythY3Rpb25zKGtleSxpLHZhbHVlKSsn',
  'PC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn6L+95YqgJykrJzwvc2VjdGlvbj4nOwogIGNvbnN0IHJvdXRl',
  'cz1wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytlc2Moci5zdG9yZSkrJyDCtyAnK2VzYyhyLm1ldGhvZCkrJzwv',
  'c3Ryb25nPjxicj5RUu+8micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIpKyc8L3NwYW4+JythY3Rpb25zKCdyb3V0ZXMnLGksci5zdG9y',
  'ZSsn44O7JytyLm1ldGhvZCkrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVmZXJlbmNlcy5sb2cubWFwKGU9Pic8ZGl2IGNsYXNzPSJlbnRy',
  'eSI+Jytlc2MoZGF0ZS5mb3JtYXQoZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+Jykuam9pbignJyk7CiAgYXBwLmlubmVySFRNTD0nPGgxPuio',
  'reWumjwvaDE+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNlcycsJ+eZuumAgeWgtOaJgCcpK25hbWVzKCdtZXRob2RzJywn55m66YCB5pa55rOV',
  'JykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZuumAgeODq+ODvOODqzwvaDI+PHA+55m66YCB5aC05omA44O7',
  '5pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnjgpLoqK3lrprjgZfjgb7jgZnjgII8L3A+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3Jv',
  'dXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLC0xLCfnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnKSsnPC9zZWN0aW9uPjxkZXRh',
  'aWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+5pON5L2c44Ot44Kw77yIJytwcmVmZXJlbmNlcy5sb2cubGVuZ3RoKyfku7bvvIk8',
  'L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPjxzZWN0aW9uIGNsYXNzPSJj',
  'YXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCouOCr+OCu+OCuVVSTDwvaDI+JytidG4oJ2FjY2Vzcy1saW5rcycsJ+OCouOCr+OCu+OCuVVSTOOCkuihqOek',
  'uicpKyc8L3NlY3Rpb24+JzsKICBjb25zdCBjb3VudD1pdGVtcy5maWx0ZXIoaXRlbT0+aXRlbS5zYW1wbGUpLmxlbmd0aDsKICBhcHAuaW5zZXJ0QWRqYWNl',
  'bnRIVE1MKCdiZWZvcmVlbmQnLCc8c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7jgrXjg7Pjg5fjg6vjg4fjg7zjgr/vvIgnK2Nv',
  'dW50Kyfku7bvvIk8L2gyPicrCiAgICAoY291bnQ8MjA/YnRuKCdzYW1wbGUtYWRkJywn44K144Oz44OX44Or44KSMjDku7bjgavjgZnjgosnKTonJykrKGNv',
  'dW50P2J0bignc2FtcGxlLWRlbGV0ZScsJ+OCteODs+ODl+ODq+OCkuWJiumZpCcsJ2RhbmdlcicpOicnKSsnPC9zZWN0aW9uPicrCiAgICAnPHNlY3Rpb24g',
  'Y2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Gu5a++5b+c6KGoPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrKHByZWZlcmVuY2Vz',
  'Lm1hcHBpbmdzPz9bXSkubWFwKChtLGkpPT4KICAgICAgJzxsaT48c3Bhbj4nK2VzYygobS5zb3VyY2U9PT0nYXJ0ZXJ5Jz8nQXJ0ZXJ5Jzon5qW95ZmoJykr',
  'JyDCtyAnK1ttLmZyb21NZXRob2QsbS5wYXR0ZXJuTmFtZV0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyAvICcpKycg4oaSICcrbS5zdG9yZSsnIC8gJyttLm1l',
  'dGhvZCkrJzwvc3Bhbj4nKwogICAgICBzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScs',
  'J21hcHBpbmdzJyxpLCfliYrpmaQnKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdtYXBwaW5ncycsLTEsJ+WvvuW/',
  'nOOCkui/veWKoCcpKyc8L3NlY3Rpb24+Jyk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRlU2FtcGxlRGF0YShvcGVyYXRpb24pewogIGF3YWl0IHVwZGF0aW5n',
  'KGFzeW5jKCk9PnsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCd1cGRhdGVTYW1wbGUnLG9wZXJhdGlvbik7CiAgICBpZihyZXN1bHQuYWRkZWQpaXRl',
  'bXM9Wy4uLnJlc3VsdC5hZGRlZCwuLi5pdGVtc107CiAgICBlbHNlIGl0ZW1zPWl0ZW1zLmZpbHRlcihpdGVtPT4hcmVzdWx0LnJlbW92ZWQuaW5jbHVkZXMo',
  'aXRlbS5pZCkpOwogICAgZGlkU2F2ZShyZXN1bHQuYWRkZWQ/J+OCteODs+ODl+ODq+OCkui/veWKoOOBl+OBvuOBl+OBnyc6J+OCteODs+ODl+ODq+OCkuWJ',
  'iumZpOOBl+OBvuOBl+OBnycpOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5rcygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3Qg',
  'bGlua3M9YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSly',
  'ZXR1cm47CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9Iicr',
  'ZXNjKExPR0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAgc2hvdygn44Ki44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b25',
  '5Ymy44Gr5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQoJ+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxk',
  'KCfnmbrpgIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBvZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQn',
  'KSlpbnB1dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXks',
  'aW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEt',
  'aW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rp',
  'b259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgaWYoa2V5PT09J21hcHBpbmdzJylyZXR1cm4gZWRpdE1hcHBpbmcoYmFz',
  'ZSxOdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLGFjdGlvbik7CiAgY29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1i',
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
  'LCfmorHljIXlvoXjgaEg4oaSIOeZuumAgeW+heOBoSDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/J10s',
  'Wydza2lwJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrnn6XkuI3opoHvvIknXV0sY3VycmVudC5za2lwTm90aWZpY2F0aW9u',
  'Pydza2lwJzpjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7k',
  'v53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmll',
  'cyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRo',
  'b2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ',
  '44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFjaz09PSd5ZXMnLC4uLih2YWx1ZXMucGFjaz09PSdza2lwJz97c2tp',
  'cE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS',
  '5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5',
  'PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsn',
  'IiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0',
  'dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAg',
  'aWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb',
  '44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIs',
  'W2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS',
  '5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQpmdW5jdGlvbiBlZGl0TWFwcGluZyhiYXNlLGluZGV4LGFjdGlvbil7CiAgY29uc3QgbWFwcGluZ3M9YmFz',
  'ZS5tYXBwaW5ncz8/W10sIGVudHJ5PW1hcHBpbmdzW2luZGV4XTsKICBjb25zdCBzYXZlPW5leHQ9PmNvbW1pdCh7bWFwcGluZ3M6bmV4dH0sJ+WvvuW/nOih',
  'qOOCkuabtOaWsOOBl+OBvuOBl+OBnycsey4uLmJhc2UsbWFwcGluZ3N9KTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25maXJt',
  'QWN0aW9uKCflr77lv5zjgpLliYrpmaQnLCc8cD7jgZPjga7lr77lv5zjgpLliYrpmaTjgZfjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+c2F2',
  'ZShtYXBwaW5ncy5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCkpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3Qgcm91dGVzPWJhc2Uucm91dGVzOwogIGlmKCFy',
  'b3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBzaG93KCfn',
  'mbrpgIHjga7lr77lv5zooagnLCc8Zm9ybT48bGFiZWw+6YCj5pC65YWDPHNlbGVjdCBuYW1lPSJzb3VyY2UiPicrb3B0aW9ucyhbWydpbnN0cnVtZW50Jywn',
  '5qW95Zmo44Ki44OX44OqJ10sWydhcnRlcnknLCdBcnRlcnknXV0sZW50cnk/LnNvdXJjZT8/J2luc3RydW1lbnQnKSsnPC9zZWxlY3Q+PC9sYWJlbD4nK2Zv',
  'cm1GaWVsZHMoWwogICAgWyflhYPjga7nmbrpgIHmlrnms5UnLCdmcm9tTWV0aG9kJyxlbnRyeT8uZnJvbU1ldGhvZF0sWyflhYPjga7pgIHmlpnjg5Hjgr/j',
  'g7zjg7MnLCdwYXR0ZXJuTmFtZScsZW50cnk/LnBhdHRlcm5OYW1lXV0pKwogICAgJzxsYWJlbD7nmbrpgIHnrqHnkIbjga7nmbrpgIHloLTmiYDjg7vnmbrp',
  'gIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlIiByZXF1aXJlZD4nK29wdGlvbnMoW1snJywn6YG45oqe44GX44Gm44GP44Gg44GV44GEJ10sLi4ucm91dGVz',
  'Lm1hcCgocixpKT0+W1N0cmluZyhpKSxyLnN0b3JlKycgLyAnK3IubWV0aG9kXSldLAogICAgICBTdHJpbmcocm91dGVzLmZpbmRJbmRleChyPT5yLnN0b3Jl',
  'PT09ZW50cnk/LnN0b3JlJiZyLm1ldGhvZD09PWVudHJ5Py5tZXRob2QpKSkrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlw',
  'ZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB7c291cmNlLGZyb21NZXRo',
  'b2QscGF0dGVybk5hbWUscm91dGV9PU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgY29uc3Qge3N0b3JlLG1ldGhvZH09cm91',
  'dGVzW051bWJlcihyb3V0ZSldOwogICAgY29uc3QgdmFsdWU9e3NvdXJjZSxmcm9tTWV0aG9kOmZyb21NZXRob2QudHJpbSgpLHBhdHRlcm5OYW1lOnBhdHRl',
  'cm5OYW1lLnRyaW0oKSxzdG9yZSxtZXRob2R9OwogICAgcmV0dXJuIHNhdmUoZW50cnk/bWFwcGluZ3MubWFwKChtLGkpPT5pPT09aW5kZXg/dmFsdWU6bSk6',
  'Wy4uLm1hcHBpbmdzLHZhbHVlXSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29uc3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRy',
  'aW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVy',
  'fHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5hbWUpLmluY2x1ZGVzKHNlYXJjaCkpCiAgICAuc29y',
  'dCgoYSxiKT0+TnVtYmVyKCEhYi5zYW1wbGUpLU51bWJlcighIWEuc2FtcGxlKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0',
  'Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgw',
  'LGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9w',
  'Pic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPj',
  'gajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKICByZW5kZXJIaXN0b3J5KCk7Cn0KZnVuY3Rpb24gZmxhc2go',
  'dGV4dCl7CiAgbm90aWNlLnRleHRDb250ZW50PXRleHQ7CiAgY2xlYXJUaW1lb3V0KG5vdGljZVRpbWVyKTsKICBub3RpY2VUaW1lcj1zZXRUaW1lb3V0KCgp',
  'PT5ub3RpY2UudGV4dENvbnRlbnQ9JycsMzMwMCk7Cn0KZnVuY3Rpb24gc2hvdyh0aXRsZSxib2R5KXsKICBjb25zdCBvcGVuID0gZGlhbG9nLm9wZW47CiAg',
  'ZGlhbG9nLmlubmVySFRNTD1gPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgyIGlkPSJkaWFsb2ctdGl0bGUiPiR7dGl0bGV9PC9oMj4ke2J0bignY2xvc2UnLCfp',
  'lonjgZjjgosnKX08L2Rpdj4ke2JvZHl9PHAgY2xhc3M9ImVycm9yIiByb2xlPSJhbGVydCI+PC9wPmA7CiAgaWYoIW9wZW4pIGRpYWxvZy5zaG93TW9kYWwo',
  'KTsKfQpmdW5jdGlvbiBpdGVtSW5mbyhpdGVtKXtyZXR1cm4gYDxwPiR7ZXNjKGl0ZW0ubmFtZSl9IMK3ICR7ZXNjKGl0ZW0uY29kZSl9PGJyPiR7ZXNjKGl0',
  'ZW0uc3RvcmUpfTwvcD5gO30KZnVuY3Rpb24gZm9ybUZpZWxkcyhmaWVsZHMpe3JldHVybiBmaWVsZHMubWFwKChbbGFiZWwsbmFtZSx2YWx1ZSxjaG9pY2Vz',
  'XSk9PmA8bGFiZWw+JHtsYWJlbH0ke2Nob2ljZXM/YDxzZWxlY3QgbmFtZT0iJHtuYW1lfSI+JHtvcHRpb25zKGNob2ljZXMubWFwKHM9PltzLHNdKSx2YWx1',
  'ZSl9PC9zZWxlY3Q+YDpgPGlucHV0IG5hbWU9IiR7bmFtZX0iIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiBtYXhsZW5ndGg9IiR7bmFtZT09PSdwaG90b1VybCc/',
  'MjA0ODoxMDB9IiAke1snY29kZScsJ25hbWUnLCdtZXRob2QnXS5pbmNsdWRlcyhuYW1lKT8ncmVxdWlyZWQnOicnfT5gfTwvbGFiZWw+YCkuam9pbignJyk7',
  'fQpjb25zdCBjb25maWd1cmVkUGxhY2VzPSgpPT5wcmVmZXJlbmNlcy5wbGFjZXMuZmlsdGVyKHN0b3JlPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0',
  'ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSkpOwpjb25zdCBjb25maWd1cmVkTWV0aG9kcz1zdG9yZT0+cHJlZmVyZW5jZXMubWV0aG9kcy5maWx0ZXIobWV0aG9k',
  'PT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSYmcm91dGUubWV0aG9kPT09bWV0aG9kKSk7CmZ1bmN0aW9uIGVk',
  'aXQoaXRlbSxkcmFmdCxzdWdnZXN0aW9uKXsKICBjb25zdCB4PWl0ZW18fGRyYWZ0fHx7fTsKICBpZighaXRlbSYmIXByZWZlcmVuY2VzLnJvdXRlcy5sZW5n',
  'dGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumAgeODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIGNvbnN0IGxv',
  'Y2F0aW9ucz1bLi4ubmV3IFNldChbLi4uY29uZmlndXJlZFBsYWNlcygpLC4uLihpdGVtPy5zdG9yZT9baXRlbS5zdG9yZV06W10pXSldOwogIGNvbnN0IHN1',
  'Z2dlc3RlZD1zdWdnZXN0aW9uPy5zdG9yZTsKICBzaG93KGl0ZW0/J+eZuumAgeS+nemgvOOCkue3qOmbhic6ZHJhZnQ/J+alveWZqOeuoeeQhuOBi+OCieeZ',
  'uumAgeS+nemgvOOCkueZu+mMsic6J+eZuumAgeS+nemgvOOCkui/veWKoCcsYDxmb3JtIGlkPSJlZGl0LWZvcm0iPgogICR7ZHJhZnQ/YDxwPuWHuuiNt+eV',
  'quWPtyAke2VzYyhkcmFmdC5zb3VyY2VPcmRlcklkKX0ke2RyYWZ0Lm1ldGhvZD8nIMK3IOWFg+OBrueZuumAgeaWueazlSAnK2VzYyhkcmFmdC5tZXRob2Qp',
  'OicnfTwvcD5gOicnfQogICR7Zm9ybUZpZWxkcyhbWyfllYblk4FJRCcsJ2NvZGUnLHguY29kZV0sWyfllYblk4HlkI0nLCduYW1lJyx4Lm5hbWVdLFsn6LKp',
  '5aOy5YWIJywncGxhdGZvcm0nLHgucGxhdGZvcm0/P3BsYXRmb3Jtc1swXSxbLi4ubmV3IFNldChbLi4ucGxhdGZvcm1zLC4uLih4LnBsYXRmb3JtP1t4LnBs',
  'YXRmb3JtXTpbXSldKV1dLFsn55m66YCB5aC05omAJywnc3RvcmUnLGl0ZW0/LnN0b3JlPz9zdWdnZXN0ZWQsZHJhZnQmJiFzdWdnZXN0ZWQ/WycnLC4uLmxv',
  'Y2F0aW9uc106bG9jYXRpb25zXSxbJ+eZuumAgeaWueazlScsJ21ldGhvZCcseC5tZXRob2QsW11dLFsn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJ',
  'JywncGF0dGVybk5hbWUnLHgucGF0dGVybk5hbWVdLFsn5ZWG5ZOB5YaZ55yfVVJM77yI5Lu75oSP77yJJywncGhvdG9VcmwnLHgucGhvdG9VcmxdLFsn5L+d',
  '566h5aC05omA77yI5Lu75oSP77yJJywnbG9jYXRpb24nLHgubG9jYXRpb25dXSl9CiAgPHAgaWQ9ImZsb3ctcHJldmlldyIgY2xhc3M9InN1YnRsZSI+PC9w',
  'PgogIDxsYWJlbD7nmbrpgIHjg6Hjg6LvvIjku7vmhI/vvIk8dGV4dGFyZWEgbmFtZT0iaW5zdHJ1Y3Rpb25zIiBtYXhsZW5ndGg9IjEwMDAiIHJvd3M9IjIi',
  'PiR7ZXNjKHguaW5zdHJ1Y3Rpb25zKX08L3RleHRhcmVhPjwvbGFiZWw+CiAgPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjj',
  'gZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgY29uc3QgcGxhY2U9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPXN0b3JlXScpOwogIGNvbnN0IG1ldGhv',
  'ZD1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9bWV0aG9kXScpOwogIGNvbnN0IHNlbGVjdGVkRmxvdz0oKT0+aXRlbSYmcGxhY2UudmFsdWU9PT1pdGVt',
  'LnN0b3JlJiZtZXRob2QudmFsdWU9PT1pdGVtLm1ldGhvZD9pdGVtLmZsb3c6cHJlZmVyZW5jZXMucm91dGVzLmZpbmQocj0+ci5zdG9yZT09PXBsYWNlLnZh',
  'bHVlJiZyLm1ldGhvZD09PW1ldGhvZC52YWx1ZSk7CiAgY29uc3Qgc2hvd0Zsb3c9KCk9Pntjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpO2RpYWxvZy5xdWVy',
  'eVNlbGVjdG9yKCcjZmxvdy1wcmV2aWV3JykudGV4dENvbnRlbnQ9Zmxvdz8nUVLvvJonK3FyUm9sZXNbZmxvdy5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChm',
  'bG93KTonJzt9OwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29uZmlndXJlZE1ldGhvZHMocGxhY2UudmFsdWUpOwog',
  'ICAgaWYoZHJhZnQmJmNob2ljZXMubGVuZ3RoIT09MSljaG9pY2VzLnVuc2hpZnQoJycpOwogICAgaWYoaXRlbSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVl',
  'KWNob2ljZXMucHVzaChpdGVtLm1ldGhvZCk7CiAgICBjb25zdCBzZWxlY3RlZD1pdGVtPy5zdG9yZT09PXBsYWNlLnZhbHVlP2l0ZW0ubWV0aG9kOnN1Z2dl',
  'c3RlZD09PXBsYWNlLnZhbHVlP3N1Z2dlc3Rpb24/Lm1ldGhvZDp1bmRlZmluZWQ7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoWy4uLm5ldyBTZXQo',
  'Y2hvaWNlcyldLm1hcCh2PT5bdix2XSksc2VsZWN0ZWQpOwogICAgc2hvd0Zsb3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScs',
  'dXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3Bs',
  'YWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQogIHVwZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAg',
  'IGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBGb3JtRGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJp',
  'bSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVlcy5tZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFs',
  'dWVzLm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0aHJvdyBFcnJvcign5ZWG5ZOBSUTjg7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5Xj',
  'gpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign',
  '6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O844Or44KS6Kit5a6a44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMu',
  'Zmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAgaWYodmFsdWVzLnBob3RvVXJsJiYhc2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRo',
  'cm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8gaHR0cHM6Ly8g44Gn5aeL44KB44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25z',
  'dCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMuc3RvcmV8fGl0ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBu',
  'ZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJvdXRlP251bGw6aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9',
  'PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFsdWVzLGlkOmNyeXB0by5yYW5kb21VVUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0',
  'YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+e2NvbnN0IHJlc3VsdD1hd2FpdCBj',
  'YWxsKCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9yZGVySWQsbmV4dCk7CiAgICAgICAgYWNjZXB0SXRlbShyZXN1bHQuaXRlbSxyZXN1',
  'bHQuZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOCkuihqOekuuOBl+OBvuOBl+OBnyc6J+alveWZqOeuoeeQhuOBrueZuumAgeS+nemg',
  'vOOCkueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAgcGVuZGluZ0ltcG9ydD1udWxsOwogICAgICBnb29nbGUuc2NyaXB0Lmhpc3Rvcnku',
  'cmVwbGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGlmKGl0ZW0pYXdhaXQgc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpOwogICAgZWxzZSBhd2FpdCBwdXQobmV4',
  'dCwn55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRpdCcpOwogICAgaWYoIWl0ZW0pe2ZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztx',
  'dWVyeT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rpb24gaGFuZGxlRm9ybShoYW5kbGVyKXsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVy',
  'eVNlbGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGV2ZW50PT57CiAgICBldmVudC5wcmV2ZW50RGVmYXVs',
  'dCgpOwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1pdD1mb3JtLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvblt0eXBlPXN1Ym1pdF0nKTsKICAg',
  'IHN1Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PScnOwogICAgdHJ5e2F3YWl0IGhh',
  'bmRsZXIoZm9ybSk7fWNhdGNoKGVycm9yKXsKICAgICAgY29uc3QgbWVzc2FnZT1lcnJvci5tZXNzYWdlfHwn5pON5L2c44Gr5aSx5pWX44GX44G+44GX44Gf',
  '44CCJzsKICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PW1lc3NhZ2U7CiAgICAgIGVsc2Ug',
  'Zmxhc2gobWVzc2FnZSk7CiAgICB9CiAgICBmaW5hbGx5e3N1Ym1pdC5kaXNhYmxlZD1mYWxzZTt9CiAgfSk7Cn0KZnVuY3Rpb24gY2FsbChtZXRob2QsLi4u',
  'YXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgIGdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNzSGFuZGxlcihy',
  'ZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChFcnJvcihlcnJvci5tZXNzYWdlfHwn6YCa5L+h44Gr5aSx5pWX44GX44G+44GX44Gf',
  '44CCJykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5jdGlvbiBkaWRTYXZlKHRleHQpewogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9z',
  'ZSgpOwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0aW5nKHRhc2spewogIHNhdmluZz10cnVlO3dyaXRlU2VxdWVu',
  'Y2UrKzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1mYWxzZTt9Cn0KY29uc3QgZmllbGRMYWJlbHM9e2NvZGU6J+WVhuWTgUlEJyxuYW1l',
  'OifllYblk4HlkI0nLHBsYXRmb3JtOifosqnlo7LlhYgnLHN0b3JlOifnmbrpgIHloLTmiYAnLG1ldGhvZDon55m66YCB5pa55rOVJywKICBwYXR0ZXJuTmFt',
  'ZTon6YCB5paZ44OR44K/44O844OzJyxsb2NhdGlvbjon5L+d566h5aC05omAJyxpbnN0cnVjdGlvbnM6J+eZuumAgeODoeODoicscGhvdG9Vcmw6J+WVhuWT',
  'geWGmeecn1VSTCcscm91dGU6J+eZuumAgeODq+ODvOODq+ODu+OCueODhuODvOOCv+OCueODu1FS55S75YOPJywKICBwbGFjZXM6J+eZuumAgeWgtOaJgOS4',
  'gOimpycsbWV0aG9kczon55m66YCB5pa55rOV5LiA6KanJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODq+S4gOimpycsbWFwcGluZ3M6J+eZuumAgeOBruWvvuW/',
  'nOihqCcscXI6J1FS55S75YOPJ307CmZ1bmN0aW9uIGNvbmZsaWN0Q2hvaWNlcyhmaWVsZHMsbGF0ZXN0LG1pbmUpewogIGNvbnN0IHNlY3Rpb249ZG9jdW1l',
  'bnQuY3JlYXRlRWxlbWVudCgnc2VjdGlvbicpOwogIGNvbnN0IGRlc2NyaWJlPXZhbHVlPT52YWx1ZT09bnVsbHx8dmFsdWU9PT0nJz8n77yI56m65qyE77yJ',
  'JzpBcnJheS5pc0FycmF5KHZhbHVlKQogICAgP3ZhbHVlLm1hcChyb3c9PnR5cGVvZiByb3chPT0nb2JqZWN0Jz9yb3c6cm93LnNvdXJjZT9bcm93LnNvdXJj',
  'ZSxyb3cuZnJvbU1ldGhvZCxyb3cucGF0dGVybk5hbWUscm93LnN0b3JlLHJvdy5tZXRob2RdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgLyAnKTpyb3cuc3Rv',
  'cmUrJyAvICcrcm93Lm1ldGhvZCsnIC8gJytxclJvbGVzW3Jvdy5xckJ5XSsnIC8gJytmbG93TGFiZWwocm93KSkuam9pbign44CBJykKICAgIDpTdHJpbmco',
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
  'c3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0LG9wZXJhdGlvbj0ndHJhbnNpdGlvbicsYmVmb3JlKXsKICBpZihvcGVyYXRpb249PT0ndHJhbnNpdGlvbid8',
  'fG9wZXJhdGlvbj09PSd1bmRvJyl7CiAgICB0cnl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgICBjb25zdCBzYXZlZD1hd2FpdCBj',
  'YWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHN0YXRlOml0ZW0uc3RhdGUsaGlzdG9yeUluZGV4Oml0ZW0uaGlzdG9yeUluZGV4',
  'fSxvcGVyYXRpb24sYmVmb3JlLGFzV29ya2VyKCkpOwogICAgICAgIGlmKCFmaWx0ZXJzW2ZpbHRlcl1bMV0oc2F2ZWQpKWZpbHRlcj1yb2xlPT09J2FkbWlu',
  'Jz8nYWxsJzpzYXZlZC5zdGF0ZT09PSd3YWl0aW5nJz8nb3Blbic6c2F2ZWQuc3RhdGU7CiAgICAgICAgYWNjZXB0SXRlbShzYXZlZCx0ZXh0KTsKICAgICAg',
  'fSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihlcnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzjgZfnm7TjgZfjgabjgY/jgaDjgZXjgYQnKSl7',
  'CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVlKTsKICAgICAgfQogICAgICB0aHJvdyBlcnJv',
  'cjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24/',
  'PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9cm9sZT09PSdhZG1pbic/J+eZuumA',
  'geS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUsaXRlbS5zdG9yZSsnIMK3ICcraXRl',
  'bS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNielQzUVhvbmFlVDZn',
  'Ump4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4oJ1xuJyk7CiAgY29uc3QgbGluaz0n',
  'aHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F44Gn5YWx5pyJJywnPHA+TElOReOB',
  'p+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRleHRhcmVhIHJvd3M9IjYiIHJlYWRv',
  'bmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNoYXJlLWxpbmsiIHRhcmdldD0iX2Js',
  'YW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+JytidG4oJ2NvcHktbGluZScsJ+aW',
  'h+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4dGFyZWEnKTsKICBkaWFsb2cucXVl',
  'cnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMoKT0+ewogICAgZmllbGQuZm9jdXMo',
  'KTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZpZ2F0b3IuY2xpcGJvYXJkLndyaXRl',
  'VGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJv',
  'cicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafjgrPjg5Tjg7zjgZfjgabjgY/jgaDj',
  'gZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7CiAgc2hvdyh0aXRsZSxgPGZvcm0+',
  'PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5k',
  'bGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dvcmtlcic/J+euoeeQhuiAheOBq+a4',
  'oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0ZW0pfTxmb3JtPjxsYWJlbD5RUuOC',
  's+ODvOODieOBruOCueOCr+ODquODvOODs+OCt+ODp+ODg+ODiO+8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOBvuOBp++8iTxpbnB1dCB0eXBlPSJmaWxl',
  'IiBuYW1lPSJpbWFnZSIgYWNjZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9InBy',
  'aW1hcnkiIHR5cGU9InN1Ym1pdCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewog',
  'ICAgY29uc3QgZmlsZT1mb3JtLmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFn',
  'ZS93ZWJwJ10uaW5jbHVkZXMoZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C5Lul5LiL44GuUE5H44CBSlBFR+OAgVdl',
  'YlDnlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQgY3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7',
  'Yml0bWFwLmNsb3NlKCk7fQogICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OBp+OBl+OBn+OAguWIpeOBrueUu+WDj+OC',
  'kumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQ',
  'cm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsKICAgICAgICByZWFkZXIub25sb2FkPSgp',
  'PT5yZXNvbHZlKFN0cmluZyhyZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25lcnJvcj0oKT0+cmVqZWN0KEVycm9yKCfn',
  'lLvlg4/jgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRBc0RhdGFVUkwoZmlsZSk7CiAgICAgIH0p',
  'OwogICAgICBsZXQgYmVmb3JlPWl0ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRl',
  'bS5pZCxpdGVtLnZlcnNpb24sZmlsZS50eXBlLGJhc2U2NCxiZWZvcmUsYXNXb3JrZXIoKSk7CiAgICAgICAgaWYoIXJlc3VsdC5jb25mbGljdHMpe2FjY2Vw',
  'dEl0ZW0ocmVzdWx0LCdRUueUu+WDj+OCkuS/neWtmOOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGlj',
  'dENob2ljZXMoWydxciddLHJlc3VsdC5pdGVtLHt9KTsKICAgICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgICAgaWYoY2hvaWNlcy5xcj09PSdsYXRl',
  'c3QnKXthY2NlcHRJdGVtKHJlc3VsdC5pdGVtLCfmnIDmlrDjga5RUueUu+WDj+OCkuS/neaMgeOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgYmVm',
  'b3JlPXsuLi5iZWZvcmUscXJSZXZpc2lvbjpyZXN1bHQuaXRlbS5xclJldmlzaW9ufTsKICAgICAgfQogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24g',
  'aW1hZ2UoaXRlbSl7CiAgc2hvdygn55m66YCB55SoUVLjgrPjg7zjg4knLGl0ZW1JbmZvKGl0ZW0pKyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOB',
  'v+i+vOOBv+S4reKApjwvcD4nKTsKICBjb25zdCBoZWFkaW5nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgdHJ5ewogICAgY29u',
  'c3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyUmVhZCcsaXRlbS5pZCk7CiAgICBpZighZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsK',
  'ICAgIGlmKCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/l',
  'vaLlvI/jgYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPjgIInKTsKICAgIGNvbnN0IGltZz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdpbWcnKTsKICAgIGlt',
  'Zy5hbHQ9J+eZuumAgeeUqFFS44Kz44O844OJJzsKICAgIGltZy5zcmM9J2RhdGE6JytyZXN1bHQubWltZSsnO2Jhc2U2NCwnK3Jlc3VsdC5iYXNlNjQ7CiAg',
  'ICBkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnJlcGxhY2VXaXRoKGltZyk7CiAgfWNhdGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcu',
  'aXNDb25uZWN0ZWQpe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNdJykudGV4dENvbnRlbnQ9Jyc7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5l',
  'cnJvcicpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQogIH0KfQpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT57aWYoZXZlbnQu',
  'dGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbj1jbG9zZV0nKSYmIXNhdmluZylkaWFsb2cuY2xvc2UoKTt9KTsKZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIo',
  'J2NhbmNlbCcsZXZlbnQ9PntpZihzYXZpbmcpZXZlbnQucHJldmVudERlZmF1bHQoKTt9KTsKY29uc3QgdHJhbnNpdGlvbnM9ewogIHBhY2s6WydwYWNrZWQn',
  'LCfmorHljIXlrozkuoYnLCfmorHljIXlrozkuobjgavjgZnjgosnXSwKICBzaGlwOlsnZG9uZScsJ+eZuumAgeWujOS6huOBrueiuuiqjScsJ+eZuumAgeWu',
  'jOS6huOBq+OBmeOCiyddLAogIG5vdGlmeTpbJ25vdGlmaWVkJywn55m66YCB6YCa55+l44Gu56K66KqNJywn6YCa55+l5riI44G/44Gr44GZ44KLJ10sCiAg',
  'Y2FuY2VsOlsnY2FuY2VsbGVkJywn55m66YCB5L6d6aC844Gu44Kt44Oj44Oz44K744OrJywn44Kt44Oj44Oz44K744Or44GZ44KLJ10KfTsKYXN5bmMgZnVu',
  'Y3Rpb24gYWN0aW9uKGV2ZW50KXsKICBjb25zdCBidXR0b249ZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbl0nKTsKICBpZighYnV0dG9ufHxz',
  'YXZpbmcpcmV0dXJuOwogIGNvbnN0IG5hbWU9YnV0dG9uLmRhdGFzZXQuYWN0aW9uOwogIGNvbnN0IGl0ZW09aXRlbXMuZmluZChpPT5pLmlkPT09YnV0dG9u',
  'LmNsb3Nlc3QoJ1tkYXRhLWlkXScpPy5kYXRhc2V0LmlkKTsKICBpZihuYW1lPT09J3N0YXQnKXtmaWx0ZXI9YnV0dG9uLmRhdGFzZXQuZmlsdGVyO2xpbWl0',
  'PTI0O3JlbmRlcigpO2FwcC5xdWVyeVNlbGVjdG9yKGBbZGF0YS1maWx0ZXI9IiR7ZmlsdGVyfSJdYCkuZm9jdXMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0n',
  'bW9yZScpe2xpbWl0Kz0yNDtyZW5kZXJDYXJkcygpO3JldHVybjt9CiAgaWYobmFtZT09PSdwbGFjZScpewogICAgc3RvcmVGaWx0ZXI9YnV0dG9uLmRhdGFz',
  'ZXQucGxhY2U7bGltaXQ9MjQ7CiAgICBmb3IoY29uc3QgY2hvaWNlIG9mIGFwcC5xdWVyeVNlbGVjdG9yQWxsKCdbZGF0YS1hY3Rpb249cGxhY2VdJykpY2hv',
  'aWNlLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmcoY2hvaWNlPT09YnV0dG9uKSk7CiAgICByZW5kZXJDYXJkcygpO3JldHVybjsKICB9CiAg',
  'aWYobmFtZS5zdGFydHNXaXRoKCdzZXR0aW5ncy0nKSl7YXdhaXQgdXBkYXRlU2V0dGluZyhidXR0b24pO3JldHVybjt9CiAgaWYobmFtZT09PSdhY2Nlc3Mt',
  'bGlua3MnKXthd2FpdCBzaG93QWNjZXNzTGlua3MoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxlLWFkZCcpe2F3YWl0IHVwZGF0ZVNhbXBsZURhdGEo',
  'J2FkZCcpO3JldHVybjt9CiAgaWYobmFtZT09PSdzYW1wbGUtZGVsZXRlJyl7CiAgICBjb25maXJtQWN0aW9uKCfjgrXjg7Pjg5fjg6vjgpLliYrpmaQnLCc8',
  'cD7jgrXjg7Pjg5fjg6vjga7kvp3poLzjgajlsaXmrbTjgpLliYrpmaTjgZfjgb7jgZnjgII8L3A+Jywn44K144Oz44OX44Or44KS5YmK6Zmk44GZ44KLJywo',
  'KT0+dXBkYXRlU2FtcGxlRGF0YSgnZGVsZXRlJykpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J2FkZCcpe2VkaXQoKTtyZXR1cm47fQogIGlmKCFp',
  'dGVtKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdxcicpe2ltYWdlKGl0ZW0pO3JldHVybjt9',
  'CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1cGxvYWQnJiZpdGVtLmZsb3cucXJCeT09PXJvbGUp',
  'e3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5kbycpewogICAgY29uc3QgaGlzdG9yeUluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5p',
  'bmRleCk7CiAgICBpZihoaXN0b3J5SW5kZXg9PT11bmRvSW5kZXgoaXRlbSkpewogICAgICBjb25zdCBwcmV2aW91cz1pdGVtLnN0YXR1c0hpc3RvcnlbaGlz',
  'dG9yeUluZGV4XS5mcm9tOwogICAgICBjb25maXJtQWN0aW9uKCfnmbrpgIHmk43kvZzjgpLlj5bjgormtojjgZknLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOB',
  'k+OBruaTjeS9nOOCkuWPluOCiua2iOOBl+OAgeOAjCR7c3RhdGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn5Y+W44KK5raI44GZ',
  'JywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3VzLGhpc3RvcnlJbmRleH0sJ+aTjeS9nOOCkuWPluOCiua2iOOBl+OBvuOBl+OBnycsJ3VuZG8nLGl0',
  'ZW0pKTsKICAgIH0KICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdzaGlwJyYmbmVlZHNRcihpdGVtKSl7Zmxhc2goJ+WFiOOBqycrcXJSb2xlc1tpdGVt',
  'LmZsb3cucXJCeV0rJ+OBjFFS55S75YOP44KS55m76Yyy44GX44Gm44GP44Gg44GV44GEJyk7cmV0dXJuO30KICBjb25zdCBbbmV4dCx0aXRsZSxsYWJlbF09',
  'dHJhbnNpdGlvbnNbbmFtZV07CiAgaWYobmFtZT09PSdwYWNrJyl7YXdhaXQgcHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LCfnmbrpgIHlvoXjgaHjgavjgZfj',
  'gb7jgZfjgZ8nLCd0cmFuc2l0aW9uJyxpdGVtKTtyZXR1cm47fQogIGNvbnN0IHByb21wdD1uYW1lPT09J25vdGlmeSc/J+iyqeWjsuOCteOCpOODiOOBp+eZ',
  'uumAgemAmuefpeOCkumAgeS/oea4iOOBv+OBp+OBmeOBi++8nyc6bmFtZT09PSdzaGlwJz8ocG9zdChpdGVtKT8n44GT44Gu5ZWG5ZOB44KS44Od44K544OI',
  '44Gr5oqV5Ye944GX44G+44GX44Gf44GL77yfJzon44GT44Gu5ZWG5ZOB44Gu55m66YCB44Gv5a6M5LqG44GX44G+44GX44Gf44GL77yfJyk6J+OBk+OBrueZ',
  'uumAgeS+nemgvOOCkuOCreODo+ODs+OCu+ODq+OBl+OBvuOBmeOBi++8nyc7CiAgY29uZmlybUFjdGlvbih0aXRsZSxgJHtpdGVtSW5mbyhpdGVtKX08cD4k',
  'e3Byb21wdH08L3A+YCxsYWJlbCwoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LGAke3N0YXRlc1tuZXh0XX3jgavjgZfjgb7jgZfjgZ9gLCd0cmFuc2l0',
  'aW9uJyxpdGVtKSk7Cn0KY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxsJyk7CmNvbnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7CiAgaXRlbXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9',
  'PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0',
  'ZXM6ZGVmYXVsdFJvdXRlcygpLC4uLnJlc3VsdC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZz8/W119Owp9CmFzeW5jIGZ1bmN0aW9uIHN5bmMobWFudWFsPWZh',
  'bHNlKXsKICBpZighYWNjb3VudHx8c2F2aW5nfHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGNvbnN0IHNlcXVlbmNlPXdyaXRl',
  'U2VxdWVuY2UsIGFjdGl2ZUtleT1rZXk7CiAgcmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25h',
  'cHNob3QnKTsKICAgIGlmKGFjY291bnQmJmFjdGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0ZVNlcXVlbmNlJiYhc2F2aW5nJiYhZGlhbG9nLm9wZW4p',
  'ewogICAgICByZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShp',
  'dGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0ocmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8',
  'fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQubG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VT',
  'bmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVs',
  'c2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRl',
  'LmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN',
  '44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9',
  'CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNpZ25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0',
  'ZW1zPVtdOwogIHNlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgdHJ5e2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NU',
  'T1JBR0UpO31jYXRjaChlcnJvcil7fQogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49',
  'dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12',
  'YWx1ZTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50',
  'O2ZpbHRlcj0nYWxsJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0OwogICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25T',
  'dG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpOwogICAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTt9Y2F0Y2go',
  'ZXJyb3Ipe30KICAgIHNoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7CiAgICBzeW5jU3RhdHVz',
  'LnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogICAgb3BlbkltcG9ydCgpOwogICAgcmV0dXJu',
  'IHRydWU7CiAgfWNhdGNoKGVycm9yKXsKICAgIHNpZ25PdXQoKTsKICAgIHJldHVybiBmYWxzZTsKICB9Cn0KZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xv',
  'Z291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpe2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycp',
  'O3NpZ25PdXQoKTt9fSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT5zeW5jKHRydWUpKTsK',
  'cm9sZXMuZm9yRWFjaChuYW1lPT5kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnsKICBpZihh',
  'Y2NvdW50IT09J2FkbWluJ3x8cm9sZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9sZT1uYW1lO2ZpbHRlcj0nYWxsJztxdWVyeT0nJztzdG9yZUZpbHRl',
  'cj0nJztsaW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxl',
  'dmVudD0+YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVu',
  'dD0+e2lmKGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFw',
  'cC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52',
  'YWx1ZTtsaW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFn',
  'bWVudCl7CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29u',
  'c3QgZGF0YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09',
  'PSdhZG1pbicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNz',
  'YWdlKTt9CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29u',
  'c3Qge3BheWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51',
  'bGw7CiAgY29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9y',
  'ZXM9Y29uZmlndXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumAgeWgtOaJgOOCkumBuOaKniddLC4uLnJvdXRlU3RvcmVz',
  'Lm1hcCh2PT5bdix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVsdD0obnVtYmVyLGluZGV4KT0+YXNzaWdubWVudD8uW251',
  'bWJlci0xXT8uW2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLGluZGV4',
  'KT0+ewogICAgY29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsKICAgIGNvbnN0IHF1YW50aXRpZXM9cGF5bG9hZC5pdGVt',
  'cy5tYXAoKGl0ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSksIGxhYmVsPWVzYyhpdGVtLmxhYmVsKyfvvIjlhagnK2l0',
  'ZW0ucXVhbnRpdHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7CiAgICAgIHJldHVybiBpc01hbnVhbD8nPGxhYmVsPicr',
  'bGFiZWwrJzxpbnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWluPSIwIiBtYXg9IicraXRlbS5xdWFudGl0eSsnIiBzdGVw',
  'PSIxIiB2YWx1ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4nK2xhYmVsKycgw5cgJyt2YWx1ZSsnPC9saT4nOwogICAg',
  'fSkuam9pbignJyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcgJytlc2Moc3RhdGVzW3JlY29yZC5zdGF0ZV0/P3JlY29y',
  'ZC5zdGF0ZSkrJzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9InBhcmNlbCIgdmFsdWU9IicrbnVtYmVy',
  'KyciIGNoZWNrZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8ZmllbGRzZXQ+PGxlZ2VuZD7ojbfniakgJytudW1iZXIr',
  'JyDCtyAnK2VzYyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicrc3RhdHVzKwogICAgICAoY2hhbmdlZD8nJzppc01hbnVh',
  'bD9xdWFudGl0aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQmJiFyZWNvcmQ/JzxsYWJlbD7ku6PooajlhpnnnJ88c2Vs',
  'ZWN0IG5hbWU9InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmllbGRzZXQ+JzsKICB9KS5qb2luKCcnKTsKICBjb25zdCBy',
  'b3V0ZUZpZWxkcz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUiIHJlcXVpcmVkPicrcm91dGVzKyc8L3NlbGVjdD48L2xh',
  'YmVsPjxsYWJlbD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWlyZWQ+PC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMo',
  'W1sn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQucGF0dGVybk5hbWVdXSk7CiAgY29uc3Qgc3VibWl0PWNo',
  'YW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9',
  'InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJuaW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJv',
  'ciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb',
  '44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29uc3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0',
  'aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ',
  '44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye66I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291',
  'cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeeOBrueZuumAgeaDheWgse+8micr',
  'ZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbignIMK3ICcpKSsnPC9wPicrd2FybmluZythbGxT',
  'YXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVl',
  'cnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9k',
  'J107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXls',
  'b2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFsdWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9k',
  'cz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSkubWFwKHZhbHVlPT5bdmFsdWUsdmFsdWVdKTsKICAgIG1l',
  'dGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2VzXSxwbGFjZS52YWx1ZT09PXN1Z2dlc3Rpb24/',
  'LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9kLnZhbHVlPWNob2ljZXNbMF1bMF07CiAgfTsK',
  'ICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3JpZC5mb3JFYWNoKChyb3csaW5kZXgpPT57CiAg',
  'ICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFzZWxlY3QpcmV0dXJuOwogICAgICBjb25zdCBw',
  'aG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRlbS5waG90b1VybD9bW2l0ZW0ucGhvdG9Vcmws',
  'aXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJsPT09c2VsZWN0LnZhbHVlKT9zZWxlY3QudmFs',
  'dWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ55yf44Gq44GXJ10sLi4ucGhvdG9zXSxjaG9z',
  'ZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5l',
  'cignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRlUGhvdG9zKCk7fSk7CiAgdXBkYXRlTWV0aG9k',
  'cygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVtYmVycz1bLi4ubmV3IEZvcm1EYXRhKGN1cnJl',
  'bnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50',
  'fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNv',
  'bnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50OnF1YW50aXRpZXMoKSxzdG9yZTpwbGFjZS52',
  'YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0dGVybk5hbWUudmFsdWUudHJpbSgpLHBob3Rvc30pOwog',
  'ICAgICBjb25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5j',
  'cmVhdGVkLC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsK',
  'ICAgICAgZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8n',
  'QXJ0ZXJ544Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOB',
  'r+eZu+mMsua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRl',
  'ci5leGlzdGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJl',
  'cGxhY2Uoe30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rp',
  'b24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVy',
  'bjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9',
  'CiAgY29uc3QgZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsKICBkcmFmdC5sb2FkaW5nPXRydWU7CiAgdHJ5ewogICAg',
  'Y29uc3Qgc3VnZ2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFmdC5zdG9yZSxtZXRob2Q6ZHJhZnQubWV0aG9kLHBhdHRl',
  'cm5OYW1lOmRyYWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWlu',
  'JyYmIWRpYWxvZy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5h',
  'bGx5e2RyYWZ0LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewogIGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9Jykp',
  'ewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdB',
  'cnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2Rl',
  'VVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXku',
  'aXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9',
  'OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafj',
  'gZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0',
  'dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgp',
  'KSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVv',
  'ZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBo',
  'aW50PXZhbHVlPT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAgcGVuZGluZ0ltcG9ydD17c291cmNl',
  'T3JkZXJJZDpkYXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3Rv',
  'cmU6aGludChkYXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpz',
  'YWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrp',
  'gIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRpb24oYXN5bmMgKHto',
  'YXNofSk9PnsKICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9rZW49aGFzaC5zbGljZSgnYWNjZXNzPScubGVuZ3RoKTsK',
  'ICAgIGlmKCEvXlthLXowLTldezQwfSQvLnRlc3QodG9rZW4pfHwhYXdhaXQgc2lnbkluKHRva2VuKSlmbGFzaCgn44Ki44Kv44K744K5VVJM44GM54Sh5Yq5',
  '44Gn44GZ44CCJyk7CiAgICByZXR1cm47CiAgfQogIHJlYWRJbXBvcnQoaGFzaCk7CiAgbGV0IHNhdmVkS2V5PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0oTE9H',
  'SU5fU1RPUkFHRSk7CiAgaWYoIXNhdmVkS2V5KXt0cnl7c2F2ZWRLZXk9bG9jYWxTdG9yYWdlLmdldEl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9y',
  'KXt9fQogIGlmKHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7Cn0pOwpzZXRJbnRlcnZhbCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygp',
  'O30sMTUwMDApOwpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCd2aXNpYmlsaXR5Y2hhbmdlJywoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30p',
  'Owo8L3NjcmlwdD48L2JvZHk+PC9odG1sPgo='
].join('');
