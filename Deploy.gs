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
  'ZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKY29uc3QgTE9HSU5fU1RPUkFHRT0nc2hpcHBpbmctcHJvZHVjdGlvbi1rZXknOwpjb25zdCBM',
  'T0dJTl9VUkw9J2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQ',
  'Ui1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyc7CmNvbnN0IGFzV29ya2VyPSgpPT5hY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSd3b3JrZXIn',
  'Owpjb25zdCBkYXRlID0gbmV3IEludGwuRGF0ZVRpbWVGb3JtYXQoJ2phLUpQJyx7ZGF0ZVN0eWxlOidzaG9ydCcsdGltZVN0eWxlOidzaG9ydCd9KTsKbGV0',
  'IHBlbmRpbmdJbXBvcnQ9bnVsbDsKbGV0IGl0ZW1zPVtdLCByb2xlPSd3b3JrZXInLCBhY2NvdW50PW51bGwsIGtleT0nJywgc2V0dGluZ3NWZXJzaW9uPTAs',
  'IHJlZnJlc2hJblByb2dyZXNzPWZhbHNlLCB3cml0ZVNlcXVlbmNlPTA7CmxldCBmaWx0ZXIgPSByb2xlID09PSAnYWRtaW4nID8gJ2FsbCcgOiAnb3Blbics',
  'IHN0b3JlRmlsdGVyID0gJycsIHF1ZXJ5ID0gJycsIGxpbWl0ID0gMjQ7CmxldCBzYXZpbmcgPSBmYWxzZSwgbm90aWNlVGltZXI7CmNvbnN0IGVzYyA9IHZh',
  'bHVlID0+IFN0cmluZyh2YWx1ZSA/PyAnJykucmVwbGFjZSgvWyY8PiInXS9nLCBjID0+ICh7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCci',
  'JzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgYnRuID0gKGFjdGlvbixsYWJlbCxzdHlsZT0nJykgPT4gYDxidXR0b24gdHlwZT0iYnV0dG9u',
  'IiBkYXRhLWFjdGlvbj0iJHthY3Rpb259IiBjbGFzcz0iJHtzdHlsZX0iPiR7bGFiZWx9PC9idXR0b24+YDsKY29uc3Qgb3B0aW9ucyA9ICh2YWx1ZXMsY3Vy',
  'cmVudCkgPT4gdmFsdWVzLm1hcCgoW3ZhbHVlLGxhYmVsXSkgPT4gYDxvcHRpb24gdmFsdWU9IiR7ZXNjKHZhbHVlKX0iICR7dmFsdWU9PT1jdXJyZW50Pydz',
  'ZWxlY3RlZCc6Jyd9PiR7ZXNjKGxhYmVsKX08L29wdGlvbj5gKS5qb2luKCcnKTsKY29uc3Qgbm9ybWFsaXplID0gdmFsdWUgPT4gdmFsdWUubm9ybWFsaXpl',
  'KCdORktDJykudG9Mb3dlckNhc2UoKTsKY29uc3QgbmVlZHNRciA9IGl0ZW0gPT4gaXNPcGVuKGl0ZW0pICYmIGl0ZW0uZmxvdy5xckJ5ICE9PSAnbm9uZScg',
  'JiYgIWl0ZW0ucXI7CmNvbnN0IGZpbHRlcnMgPSB7CiAgYWxsOlsn44GZ44G544GmJywgKCkgPT4gdHJ1ZV0sb3BlbjpbJ+acqueZuumAgeOBmeOBueOBpics',
  'aXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2FpdGluZyxpPT5pLnN0YXRlPT09J3dhaXRpbmcnXSxwYWNrZWQ6W3N0YXRlcy5wYWNrZWQsaT0+aS5zdGF0',
  'ZT09PSdwYWNrZWQnXSwKICBkb25lOltzdGF0ZXMuZG9uZSxpPT5pLnN0YXRlPT09J2RvbmUnXSxub3RpZmllZDpbc3RhdGVzLm5vdGlmaWVkLGk9Pmkuc3Rh',
  'dGU9PT0nbm90aWZpZWQnXSwKICBxcjpbJ1FS44Kz44O844OJ5pyq55m76YyyJyxuZWVkc1FyXSwKICBub3RpZmljYXRpb246WyfnmbrpgIHpgJrnn6XmnKrl',
  'h6bnkIYnLGk9Pmkuc3RhdGU9PT0nZG9uZScmJiFpLmZsb3cuc2tpcE5vdGlmaWNhdGlvbl0sY2FuY2VsbGVkOltzdGF0ZXMuY2FuY2VsbGVkLGk9Pmkuc3Rh',
  'dGU9PT0nY2FuY2VsbGVkJ10KfTsKY29uc3QgcG9zdCA9IGl0ZW0gPT4gaXRlbS5zdG9yZSA9PT0gJ+ODneOCueODiOaKleWHvSc7CmNvbnN0IHNhZmVVcmwg',
  'PSB2YWx1ZSA9PiB7CiAgdHJ5IHtjb25zdCB1cmw9bmV3IFVSTCh2YWx1ZSk7cmV0dXJuIFsnaHR0cDonLCdodHRwczonXS5pbmNsdWRlcyh1cmwucHJvdG9j',
  'b2wpP3VybC5ocmVmOicnO30KICBjYXRjaHtyZXR1cm4gJyc7fQp9Owpjb25zdCBiYWRnZXMgPSBpdGVtID0+ICc8c3BhbiBjbGFzcz0iYmFkZ2UiPicrKGl0',
  'ZW0ucXI/J1FS55m76Yyy5riI44G/JzppdGVtLmZsb3cucXJCeT09PSdub25lJz8nUVLkuI3opoEnOidRUuacqueZu+mMsiDCtyAnK3FyUm9sZXNbaXRlbS5m',
  'bG93LnFyQnldKSsnPC9zcGFuPic7CmNvbnN0IGRlZmF1bHRzID0gKCkgPT4gKHtwbGFjZXM6Wy4uLnN0b3Jlc10sbWV0aG9kczpbJ+WuheaApeS+vycsJ+Wu',
  'heaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOBhuODkeODg+OCrycsJ+OChuOBhuODkeOCseODg+ODiOODneOCueOD',
  'iCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXSxsb2c6W119KTsKY29uc3QgcXJSb2xlcz17YWRtaW46J+euoeeQhuiAhScsd29ya2VyOifn',
  'mbrpgIHmi4XlvZPogIUnLG5vbmU6J+eZu+mMsuS4jeimgSd9Owpjb25zdCBkZWZhdWx0Rmxvdz1zdG9yZT0+c3RvcmU9PT0n44Od44K544OI5oqV5Ye9Jz97',
  'cXJCeTond29ya2VyJyxwYWNrOmZhbHNlfTp7cXJCeTonYWRtaW4nLHBhY2s6dHJ1ZX07CmNvbnN0IHdpdGhGbG93PWl0ZW09Pih7Li4uaXRlbSxmbG93Oml0',
  'ZW0uZmxvdz8/ey4uLmRlZmF1bHRGbG93KGl0ZW0uc3RvcmUpLC4uLihpdGVtLnFyUmVxdWlyZWQ9PT1mYWxzZSYmIXBvc3QoaXRlbSk/e3FyQnk6J25vbmUn',
  'fTp7fSl9fSk7CmNvbnN0IGZsb3dMYWJlbD1mbG93PT5mbG93LnNraXBOb3RpZmljYXRpb24/J+ebtOaOpeeZuumAgea4iOOBv++8iOeZuumAgemAmuefpeS4',
  'jeimge+8iSc6Zmxvdy5wYWNrPyfnmbrpgIHlvoXjgaHjgpLntYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nOwpmdW5jdGlvbiB1bmRvSW5kZXgoaXRlbSl7',
  'CiAgZm9yKGNvbnN0IFtpbmRleCxlbnRyeV0gb2YgKGl0ZW0uc3RhdHVzSGlzdG9yeT8/W10pLmVudHJpZXMoKSl7CiAgICBpZihlbnRyeS5raW5kPT09J3Jv',
  'dXRlJ3x8ZW50cnkua2luZD09PSdjcmVhdGUnKWJyZWFrOwogICAgaWYoZW50cnkua2luZD09PSdtb3ZlJyYmIWVudHJ5LnJldmVydGVkKXsKICAgICAgcmV0',
  'dXJuIGVudHJ5LnRvPT09aXRlbS5zdGF0ZSYmKHJvbGU9PT0nYWRtaW4nfHxlbnRyeS5ieT09PSd3b3JrZXInfHxlbnRyeS5hc1dvcmtlcik/aW5kZXg6LTE7',
  'CiAgICB9CiAgfQogIHJldHVybiAtMTsKfQpsZXQgaGlzdG9yeU9wZW49ZmFsc2U7CmZ1bmN0aW9uIHJlbmRlckhpc3RvcnkoKXsKICBjb25zdCB0YXJnZXQ9',
  'ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoaXBwaW5nLWhpc3RvcnknKTsKICBjb25zdCBmb3JtYXQ9ZW50cnk9PmRhdGUuZm9ybWF0KGVudHJ5LmF0KSsn',
  'IMK3ICcrKGVudHJ5LmJ5PT09J3dvcmtlcic/J+eZuumAgeaLheW9k+iAhSc6J+euoeeQhuiAhScpKycgwrcgJysKICAgIChlbnRyeS5raW5kPT09J2NyZWF0',
  'ZSc/J+S+nemgvOeZu+mMsic6ZW50cnkua2luZD09PSdyb3V0ZSc/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6ZW50cnkua2luZD09PSd1bmRvJz8n54q2',
  '5oWL44KS5oi744GZJzon54q25oWL44KS5aSJ5pu0JykrCiAgICAnIMK3ICcrKGVudHJ5LmZyb20/c3RhdGVzW2VudHJ5LmZyb21dKycg4oaSICc6JycpK3N0',
  'YXRlc1tlbnRyeS50b107CiAgY29uc3QgZ3JvdXBzPWl0ZW1zLmZpbHRlcihpdGVtPT5pdGVtLnN0YXR1c0hpc3Rvcnk/Lmxlbmd0aCkKICAgIC5zb3J0KChh',
  'LGIpPT5iLnN0YXR1c0hpc3RvcnlbMF0uYXQtYS5zdGF0dXNIaXN0b3J5WzBdLmF0KTsKICB0YXJnZXQuaW5uZXJIVE1MPSc8ZGV0YWlscyAnKyhoaXN0b3J5',
  'T3Blbj8nb3Blbic6JycpKyc+PHN1bW1hcnk+55m66YCB5bGl5q2077yIJytncm91cHMubGVuZ3RoKyfllYblk4HvvIk8L3N1bW1hcnk+JysKICAgIChncm91',
  'cHMubWFwKGl0ZW09PnsKICAgICAgY29uc3QgYXZhaWxhYmxlPXVuZG9JbmRleChpdGVtKTsKICAgICAgcmV0dXJuICc8c2VjdGlvbiBjbGFzcz0iZW50cnki',
  'IGRhdGEtaWQ9IicrZXNjKGl0ZW0uaWQpKyciPjxoMj4nK2VzYyhpdGVtLmNvZGUrJyDCtyAnK2l0ZW0ubmFtZSkrJzwvaDI+PHVsIGNsYXNzPSJjYXRhbG9n',
  'Ij4nKwogICAgICAgIGl0ZW0uc3RhdHVzSGlzdG9yeS5tYXAoKGVudHJ5LGkpPT4nPGxpPjxzcGFuPicrZXNjKGZvcm1hdChlbnRyeSkpKyhlbnRyeS5yZXZl',
  'cnRlZD8nIMK3IOWPlua2iOa4iOOBvyc6JycpKyc8L3NwYW4+JysKICAgICAgICAgIChlbnRyeS5raW5kPT09J21vdmUnJiYhZW50cnkucmV2ZXJ0ZWQ/Jzxi',
  'dXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iZGFuZ2VyIiBkYXRhLWFjdGlvbj0idW5kbyIgZGF0YS1pbmRleD0iJytpKyciJysKICAgICAgICAgICAgKGF2',
  'YWlsYWJsZT09PWk/Jyc6JyBkaXNhYmxlZCB0aXRsZT0i5b6M57aa44Gu5pON5L2c44KS5YWI44Gr5Y+W44KK5raI44GX44Gm44GP44Gg44GV44GEIicpKyc+',
  '5YmK6ZmkPC9idXR0b24+JzonJykrJzwvbGk+Jykuam9pbignJykrJzwvdWw+PC9zZWN0aW9uPic7CiAgICB9KS5qb2luKCcnKXx8JzxwPueZuumAgeWxpeat',
  'tOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPic7CiAgY29uc3QgZGV0YWlscz10YXJnZXQucXVlcnlTZWxlY3RvcignZGV0YWlscycp',
  'OwogIGRldGFpbHMuYWRkRXZlbnRMaXN0ZW5lcigndG9nZ2xlJywoKT0+e2lmKGRldGFpbHMuaXNDb25uZWN0ZWQpaGlzdG9yeU9wZW49ZGV0YWlscy5vcGVu',
  'O30pOwp9CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn',
  '5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxb',
  'J+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgp',
  'PT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQg',
  'cHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9',
  'IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1',
  'c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7CiAgaWYoIWl0ZW0uc2FtcGxlJiYoKHJvbGU9PT0n',
  'YWRtaW4nJiZpc09wZW4oaXRlbSkpfHwocm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24p',
  'KSkgYWN0aW9ucy5wdXNoKGJ0bignbGluZScsJ0xJTkXjgaflhbHmnIknKSk7CiAgaWYoaXRlbS5xciYmKHJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09',
  'J2NhbmNlbGxlZCcpKSBhY3Rpb25zLnB1c2goYnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xlPT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0ncGFj',
  'a2VkJz8ncHJpbWFyeSc6JycpKTsKICBpZihpdGVtLnN0YXRlPT09J3dhaXRpbmcnJiZpdGVtLmZsb3cucGFjaykgYWN0aW9ucy5wdXNoKGJ0bigncGFjaycs',
  'J+aiseWMheWujOS6hicsJ3ByaW1hcnknKSk7CiAgaWYoaXRlbS5zdGF0ZT09PSdwYWNrZWQnfHwoIWl0ZW0uZmxvdy5wYWNrJiZpdGVtLnN0YXRlPT09J3dh',
  'aXRpbmcnKSkgYWN0aW9ucy5wdXNoKG5lZWRzUXIoaXRlbSkgPyAnPGJ1dHRvbiBkaXNhYmxlZD7nmbrpgIHlrozkuobvvIhRUuacqueZu+mMsu+8iTwvYnV0',
  'dG9uPicgOiBidG4oJ3NoaXAnLCfnmbrpgIHlrozkuoYnLGl0ZW0ucXI/Jyc6J3ByaW1hcnknKSk7CiAgaWYocm9sZT09PSdhZG1pbicmJml0ZW0uc3RhdGUh',
  'PT0nY2FuY2VsbGVkJyl7CiAgICBhY3Rpb25zLnB1c2goYnRuKCdlZGl0Jywn57eo6ZuGJykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0u',
  'Zmxvdy5za2lwTm90aWZpY2F0aW9uKSBhY3Rpb25zLnB1c2goYnRuKCdub3RpZnknLCfnmbrpgIHpgJrnn6XmuIjjgb/jgavjgZnjgosnLCdwcmltYXJ5Jykp',
  'OwogICAgaWYoaXNPcGVuKGl0ZW0pKSBhY3Rpb25zLnB1c2goYnRuKCdjYW5jZWwnLCfjgq3jg6Pjg7Pjgrvjg6snLCdkYW5nZXInKSk7CiAgfQogIGNvbnN0',
  'IGNvbnRyb2xzPWFjdGlvbnM7CiAgcmV0dXJuIGA8YXJ0aWNsZSBjbGFzcz0iY2FyZCIgZGF0YS1pZD0iJHtpdGVtLmlkfSI+PGRpdiBjbGFzcz0ibGluZSI+',
  'PHNwYW4gY2xhc3M9ImJhZGdlICR7aXRlbS5zdGF0ZX0iPiR7c3RhdGVzW2l0ZW0uc3RhdGVdfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxlIj4ke2VzYyhp',
  'dGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICAke2l0ZW0uc3RhdGU9PT0nZG9uZScmJml0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9uPyc8cCBjbGFzcz0ic3Vi',
  'dGxlIj7nmbrpgIHpgJrnn6XkuI3opoE8L3A+JzonJ30KICAke2l0ZW0uZXh0ZXJuYWw/LnNvdXJjZT09PSdhcnRlcnknP2A8cCBjbGFzcz0ic3VidGxlIj5B',
  'cnRlcnkgJHtlc2MoaXRlbS5leHRlcm5hbC5zb3VyY2VPcmRlcklkKX0gwrcg6I2354mpICR7ZXNjKGl0ZW0uZXh0ZXJuYWwucGFyY2VsSWQpfTwvcD5gOicn',
  'fQogIDxoMj4ke2VzYyhpdGVtLm5hbWUpfSR7aXRlbS5zYW1wbGU/JyA8c3BhbiBjbGFzcz0iYmFkZ2UiPuOCteODs+ODl+ODqzwvc3Bhbj4nOicnfTwvaDI+',
  'JHtzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpP2A8cCBjbGFzcz0icGhvdG8iPjxhIGhyZWY9IiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfSIgdGFyZ2V0',
  'PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciI+JHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9PC9hPjwvcD5gOiIifTxkaXY+JHtlc2Mo',
  'aXRlbS5zdG9yZSl9IMK3ICR7ZXNjKGl0ZW0ubWV0aG9kKX08L2Rpdj48ZGl2IGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0ucGxhdGZvcm0pfSR7aXRlbS5s',
  'b2NhdGlvbiA/IGAgwrcg5L+d566h5aC05omAICR7ZXNjKGl0ZW0ubG9jYXRpb24pfWAgOiAnJ308L2Rpdj4KICAke2l0ZW0ucGF0dGVybk5hbWUgPyBgPGRp',
  'diBjbGFzcz0ic3VidGxlIj7pgIHmlpnjg5Hjgr/jg7zjg7MgJHtlc2MoaXRlbS5wYXR0ZXJuTmFtZSl9PC9kaXY+YCA6ICcnfSR7aXRlbS5pbnN0cnVjdGlv',
  'bnMgPyBgPHAgY2xhc3M9Imluc3RydWN0aW9ucyI+JHtlc2MoaXRlbS5pbnN0cnVjdGlvbnMpfTwvcD5gIDogJyd9PGRpdiBjbGFzcz0iYmFkZ2VzIj4ke2Jh',
  'ZGdlcyhpdGVtKX08L2Rpdj48ZGl2IGNsYXNzPSJhY3Rpb25zIj4ke2NvbnRyb2xzLmpvaW4oJycpfTwvZGl2PjwvYXJ0aWNsZT5gOwp9CmZ1bmN0aW9uIHZp',
  'c2libGVJdGVtcygpe3JldHVybiBpdGVtczt9CmZ1bmN0aW9uIHJlbmRlcigpewogIGZvcihjb25zdCBuYW1lIG9mIHJvbGVzKXsKICAgIGNvbnN0IHRhYj1k',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKTsKICAgIHRhYi5oaWRkZW49YWNjb3VudCE9PSdhZG1pbic7CiAgICB0YWIuc2V0QXR0cmlidXRlKCdh',
  'cmlhLXByZXNzZWQnLFN0cmluZyhyb2xlPT09bmFtZSkpOwogIH0KICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYWN0b3InKS50ZXh0Q29udGVudD1hc1dv',
  'cmtlcigpPyfnmbrpgIHmi4XlvZPogIXnlLvpnaLvvIjnrqHnkIbogIXvvIknOmFjY291bnQ9PT0nYWRtaW4nPyfnrqHnkIbogIUnOifnmbrpgIHmi4XlvZPo',
  'gIUnOwogIGlmKHJvbGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygpO3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSByb2xlPT09J2FkbWlu',
  'Jz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRpb24nXTpbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJ107CiAgY29uc3QgZmls',
  'dGVyS2V5cyA9IFsnYWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlmaWVkJywnY2FuY2VsbGVkJ107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2IGNs',
  'YXNzPSJoZWFkaW5nIj48aDE+JHtyb2xlPT09J2FkbWluJz8n55m66YCB566h55CGJzon55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdhZG1p',
  'bic/YnRuKCdhZGQnLCfvvIsg55m66YCB5L6d6aC844KS6L+95YqgJywncHJpbWFyeScpOicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2NvdW50',
  'ZXJLZXlzLm1hcChrZXk9PmA8YnV0dG9uIGRhdGEtYWN0aW9uPSJzdGF0IiBkYXRhLWZpbHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09',
  'a2V5fSI+JHtmaWx0ZXJzW2tleV1bMF19PHN0cm9uZz4ke3Zpc2libGVJdGVtcygpLmZpbHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0cm9u',
  'Zz48L2J1dHRvbj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJwbGFjZXMiIHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgiPiR7',
  'W1snJywn5YWo55m66YCB5YWIJ10sLi4uWy4uLm5ldyBTZXQoWy4uLnByZWZlcmVuY2VzLnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0ubWFw',
  'KHY9Plt2LHZdKV0ubWFwKChbdmFsdWUsbGFiZWxdKT0+JzxidXR0b24gZGF0YS1hY3Rpb249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkrJyIg',
  'YXJpYS1wcmVzc2VkPSInKyhzdG9yZUZpbHRlcj09PXZhbHVlKSsnIj4nK2VzYyhsYWJlbCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxkaXYg',
  'Y2xhc3M9ImZpbHRlcnMiPjxpbnB1dCBpZD0ic2VhcmNoIiB0eXBlPSJzZWFyY2giIGFyaWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57Si',
  'IiBwbGFjZWhvbGRlcj0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHZhbHVlPSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIgYXJp',
  'YS1sYWJlbD0i55m66YCB54q25rOBIj4ke29wdGlvbnMoZmlsdGVyS2V5cy5tYXAoa2V5PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9zZWxl',
  'Y3Q+PC9kaXY+CiAgPHAgaWQ9InJlc3VsdHMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNzPSJj',
  'YXJkcyI+PC9kaXY+PGRpdiBpZD0ibW9yZSIgY2xhc3M9InRvb2xzIj48L2Rpdj48c2VjdGlvbiBpZD0ic2hpcHBpbmctaGlzdG9yeSIgY2xhc3M9ImNhcmQg',
  'c2V0dGluZ3Mtcm91dGVzIj48L3NlY3Rpb24+CmA7CiAgcmVuZGVyQ2FyZHMoKTsKfQpmdW5jdGlvbiByZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IGFjdGlv',
  'bnM9KGtleSxpLGxhYmVsKT0+Wyd1cCcsJ2Rvd24nXS5tYXAoKGRpcmVjdGlvbixpbmRleCk9PnsKICAgIGNvbnN0IGRpc2FibGVkPWkrKGluZGV4PzE6LTEp',
  'PDB8fGkrKGluZGV4PzE6LTEpPj1wcmVmZXJlbmNlc1trZXldLmxlbmd0aDsKICAgIGNvbnN0IG5hbWU9bGFiZWwrJ+OCkicrKGluZGV4PyfkuIsnOifkuIon',
  'KSsn44G456e75YuVJzsKICAgIHJldHVybiAnPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSJzZXR0aW5ncy0nK2RpcmVjdGlvbisnIiBkYXRh',
  'LWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpKyciIGFyaWEtbGFiZWw9IicrZXNjKG5hbWUpKyciIHRpdGxlPSInK2VzYyhuYW1lKSsnIicrKGRpc2Fi',
  'bGVkPycgZGlzYWJsZWQnOicnKSsnPicrKGluZGV4PyfihpMnOifihpEnKSsnPC9idXR0b24+JzsKICB9KS5qb2luKCcnKStzZXR0aW5nQnV0dG9uKCdlZGl0',
  'JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXksaSwn5YmK6ZmkJyk7CiAgY29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2Vj',
  'dGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3ByZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+',
  'JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4nK2FjdGlvbnMoa2V5LGksdmFsdWUpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1',
  'dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9zZWN0aW9uPic7CiAgY29uc3Qgcm91dGVzPXByZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIsaSk9Pic8',
  'bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsnIMK3ICcrZXNjKHIubWV0aG9kKSsnPC9zdHJvbmc+PGJyPlFS77yaJytxclJvbGVzW3IucXJCeV0r',
  'JyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK2FjdGlvbnMoJ3JvdXRlcycsaSxyLnN0b3JlKyfjg7snK3IubWV0aG9kKSsnPC9saT4nKS5qb2luKCcn',
  'KTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5tYXAoZT0+JzxkaXYgY2xhc3M9ImVudHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAn',
  'K2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsKICBhcHAuaW5uZXJIVE1MPSc8aDE+6Kit5a6aPC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1l',
  'cygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMoJ21ldGhvZHMnLCfnmbrpgIHmlrnms5UnKSsnPC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0',
  'dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844OrPC9oMj48cD7nmbrpgIHloLTmiYDjg7vmlrnms5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmA',
  'suOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48dWwgY2xhc3M9ImNhdGFsb2ciPicrcm91dGVzKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcs',
  'J3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/veWKoCcpKyc8L3NlY3Rpb24+PGRldGFpbHMgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48',
  'c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVuY2VzLmxvZy5sZW5ndGgrJ+S7tu+8iTwvc3VtbWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw',
  '44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44Ki44Kv44K7',
  '44K5VVJMPC9oMj4nK2J0bignYWNjZXNzLWxpbmtzJywn44Ki44Kv44K744K5VVJM44KS6KGo56S6JykrJzwvc2VjdGlvbj4nOwogIGNvbnN0IGNvdW50PWl0',
  'ZW1zLmZpbHRlcihpdGVtPT5pdGVtLnNhbXBsZSkubGVuZ3RoOwogIGFwcC5pbnNlcnRBZGphY2VudEhUTUwoJ2JlZm9yZWVuZCcsJzxzZWN0aW9uIGNsYXNz',
  'PSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCteODs+ODl+ODq+ODh+ODvOOCv++8iCcrY291bnQrJ+S7tu+8iTwvaDI+JysKICAgIChjb3VudDwyMD9i',
  'dG4oJ3NhbXBsZS1hZGQnLCfjgrXjg7Pjg5fjg6vjgpIyMOS7tuOBq+OBmeOCiycpOicnKSsoY291bnQ/YnRuKCdzYW1wbGUtZGVsZXRlJywn44K144Oz44OX',
  '44Or44KS5YmK6ZmkJywnZGFuZ2VyJyk6JycpKyc8L3NlY3Rpb24+JysKICAgICc8c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7n',
  'mbrpgIHjga7lr77lv5zooag8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JysocHJlZmVyZW5jZXMubWFwcGluZ3M/P1tdKS5tYXAoKG0saSk9PgogICAgICAn',
  'PGxpPjxzcGFuPicrZXNjKChtLnNvdXJjZT09PSdhcnRlcnknPydBcnRlcnknOifmpb3lmagnKSsnIMK3ICcrW20uZnJvbU1ldGhvZCxtLnBhdHRlcm5OYW1l',
  'XS5maWx0ZXIoQm9vbGVhbikuam9pbignIC8gJykrJyDihpIgJyttLnN0b3JlKycgLyAnK20ubWV0aG9kKSsnPC9zcGFuPicrCiAgICAgIHNldHRpbmdCdXR0',
  'b24oJ2VkaXQnLCdtYXBwaW5ncycsaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJywnbWFwcGluZ3MnLGksJ+WJiumZpCcpKyc8L2xpPicpLmpv',
  'aW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ21hcHBpbmdzJywtMSwn5a++5b+c44KS6L+95YqgJykrJzwvc2VjdGlvbj4nKTsKfQphc3lu',
  'YyBmdW5jdGlvbiB1cGRhdGVTYW1wbGVEYXRhKG9wZXJhdGlvbil7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgY29uc3QgcmVzdWx0PWF3YWl0',
  'IGNhbGwoJ3VwZGF0ZVNhbXBsZScsb3BlcmF0aW9uKTsKICAgIGlmKHJlc3VsdC5hZGRlZClpdGVtcz1bLi4ucmVzdWx0LmFkZGVkLC4uLml0ZW1zXTsKICAg',
  'IGVsc2UgaXRlbXM9aXRlbXMuZmlsdGVyKGl0ZW09PiFyZXN1bHQucmVtb3ZlZC5pbmNsdWRlcyhpdGVtLmlkKSk7CiAgICBkaWRTYXZlKHJlc3VsdC5hZGRl',
  'ZD8n44K144Oz44OX44Or44KS6L+95Yqg44GX44G+44GX44GfJzon44K144Oz44OX44Or44KS5YmK6Zmk44GX44G+44GX44GfJyk7CiAgfSk7Cn0KYXN5bmMg',
  'ZnVuY3Rpb24gc2hvd0FjY2Vzc0xpbmtzKCl7CiAgY29uc3QgYWN0aXZlPWtleTsKICBjb25zdCBsaW5rcz1hd2FpdCBjYWxsKCdhY2Nlc3NMaW5rcycpOwog',
  'IGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J3NldHRpbmdzJ3x8YWN0aXZlIT09a2V5KXJldHVybjsKICBjb25zdCBmaWVsZD0obGFiZWwsdG9rZW4p',
  'PT4nPGxhYmVsPicrbGFiZWwrJzxpbnB1dCB0eXBlPSJ0ZXh0IiByZWFkb25seSB2YWx1ZT0iJytlc2MoTE9HSU5fVVJMKycjYWNjZXNzPScrdG9rZW4pKyci',
  'PjwvbGFiZWw+JzsKICBzaG93KCfjgqLjgq/jgrvjgrlVUkwnLCc8cD7kvb/jgYbkurrjga7lvbnlibLjgavlkIjjgYZVUkzjgpLlhbHmnInjgZfjgabjgY/j',
  'gaDjgZXjgYTjgII8L3A+JytmaWVsZCgn566h55CG6ICF55SoJyxsaW5rcy5hZG1pbikrZmllbGQoJ+eZuumAgeaLheW9k+iAheeUqCcsbGlua3Mud29ya2Vy',
  'KSk7CiAgZm9yKGNvbnN0IGlucHV0IG9mIGRpYWxvZy5xdWVyeVNlbGVjdG9yQWxsKCdpbnB1dCcpKWlucHV0LmFkZEV2ZW50TGlzdGVuZXIoJ2ZvY3VzJywo',
  'KT0+aW5wdXQuc2VsZWN0KCkpOwp9CmZ1bmN0aW9uIHNldHRpbmdCdXR0b24oYWN0aW9uLGtleSxpbmRleCxsYWJlbCl7CiAgcmV0dXJuICc8YnV0dG9uIGRh',
  'dGEtYWN0aW9uPSJzZXR0aW5ncy0nK2FjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpbmRleCsnIj4nK2xhYmVsKyc8L2J1dHRv',
  'bj4nOwp9CmZ1bmN0aW9uIHVwZGF0ZVNldHRpbmcoYnV0dG9uKXsKICBjb25zdCB7a2V5LGFjdGlvbn09YnV0dG9uLmRhdGFzZXQ7CiAgY29uc3QgYmFzZT1w',
  'cmVmZXJlbmNlczsKICBpZihrZXk9PT0nbWFwcGluZ3MnKXJldHVybiBlZGl0TWFwcGluZyhiYXNlLE51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksYWN0',
  'aW9uKTsKICBjb25zdCBpbmRleD1OdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLCBsaXN0PWJhc2Vba2V5XSwgZW50cnk9bGlzdFtpbmRleF07CiAgY29u',
  'c3QgbGFiZWw9e3BsYWNlczon55m66YCB5aC05omAJyxtZXRob2RzOifnmbrpgIHmlrnms5UnLHJvdXRlczon55m66YCB44Or44O844OrJ31ba2V5XTsKICBj',
  'b25zdCBmaWVsZD1rZXk9PT0ncGxhY2VzJz8nc3RvcmUnOidtZXRob2QnOwogIGNvbnN0IHBlcnNpc3Q9KGNoYW5nZXMsdGV4dCk9PmNvbW1pdChjaGFuZ2Vz',
  'LHRleHQsYmFzZSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLXVwJ3x8YWN0aW9uPT09J3NldHRpbmdzLWRvd24nKXsKICAgIGNvbnN0IHRhcmdldD1pbmRl',
  'eCsoYWN0aW9uPT09J3NldHRpbmdzLXVwJz8tMToxKTsKICAgIGlmKHRhcmdldDwwfHx0YXJnZXQ+PWxpc3QubGVuZ3RofHwhZW50cnkpcmV0dXJuOwogICAg',
  'Y29uc3Qgc29ydGVkPVsuLi5saXN0XTsKICAgIFtzb3J0ZWRbaW5kZXhdLHNvcnRlZFt0YXJnZXRdXT1bc29ydGVkW3RhcmdldF0sc29ydGVkW2luZGV4XV07',
  'CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06c29ydGVkfSxsYWJlbCsn44Gu5Lim44Gz6aCG44KS5aSJ5pu0Jyk7CiAgfQogIGlmKGFjdGlvbj09PSdzZXR0',
  'aW5ncy1kZWxldGUnKXsKICAgIGNvbnN0IHRpdGxlPWtleT09PSdyb3V0ZXMnP2VudHJ5LnN0b3JlKycgwrcgJytlbnRyeS5tZXRob2Q6ZW50cnk7CiAgICBj',
  'b25zdCBjaGFuZ2VzPXtba2V5XTpsaXN0LmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KX07CiAgICBpZihrZXkhPT0ncm91dGVzJyljaGFuZ2VzLnJvdXRlcz1i',
  'YXNlLnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlW2ZpZWxkXSE9PWVudHJ5KTsKICAgIGNvbmZpcm1BY3Rpb24obGFiZWwrJ+OCkuWJiumZpCcsJzxwPicr',
  'ZXNjKHRpdGxlKSsnPC9wPjxwPuaWsOimj+S+nemgvOOBrumBuOaKnuiCouOBqOWvvuW/nOODq+ODvOODq+OBi+OCieWkluOBl+OBvuOBmeOAgueZu+mMsua4',
  'iOOBv+OBruS+nemgvOOBq+OBr+S/neWtmOaZguOBruioreWumuOBjOaui+OCiuOBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnjgosnLCgpPT5wZXJzaXN0KGNo',
  'YW5nZXMsbGFiZWwrJ+OCkuWJiumZpCDigJQgJyt0aXRsZSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByZXBsYWNlPXZhbHVlPT5pbmRleDwwP1suLi5s',
  'aXN0LHZhbHVlXTpsaXN0Lm1hcCgodixpKT0+aT09PWluZGV4P3ZhbHVlOnYpOwogIGlmKGtleT09PSdyb3V0ZXMnKXsKICAgIGlmKCFwcmVmZXJlbmNlcy5w',
  'bGFjZXMubGVuZ3RofHwhcHJlZmVyZW5jZXMubWV0aG9kcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZuumAgeWgtOaJgOOBqOeZuumAgeaWueazleOC',
  'kueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY3VycmVudD1lbnRyeT8/ZGVmYXVsdEZsb3cocHJlZmVyZW5jZXMucGxhY2VzWzBd',
  'KTsKICAgIGNvbnN0IGZpZWxkcz1mb3JtRmllbGRzKFtbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxlbnRyeT8uc3RvcmUscHJlZmVyZW5jZXMucGxhY2VzXSxb',
  'J+eZuumAgeaWueazlScsJ21ldGhvZCcsZW50cnk/Lm1ldGhvZCxwcmVmZXJlbmNlcy5tZXRob2RzXV0pOwogICAgc2hvdyhlbnRyeT8n55m66YCB44Or44O8',
  '44Or44KS5aSJ5pu0Jzon55m66YCB44Or44O844Or44KS6L+95YqgJywnPGZvcm0+JytmaWVsZHMrJzxsYWJlbD5RUueZu+mMsuaLheW9kzxzZWxlY3QgbmFt',
  'ZT0icXJCeSI+JytvcHRpb25zKE9iamVjdC5lbnRyaWVzKHFyUm9sZXMpLGN1cnJlbnQucXJCeSkrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPuOCueODhuOD',
  'vOOCv+OCueOBrumAsuOBv+aWuTxzZWxlY3QgbmFtZT0icGFjayI+JytvcHRpb25zKFtbJ3llcycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5b6F44GhIOKG',
  'kiDnmbrpgIHmuIjjgb8nXSxbJ25vJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb8nXSxbJ3NraXAnLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4',
  'iOOBv++8iOeZuumAgemAmuefpeS4jeimge+8iSddXSxjdXJyZW50LnNraXBOb3RpZmljYXRpb24/J3NraXAnOmN1cnJlbnQucGFjaz8neWVzJzonbm8nKSsn',
  'PC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICAg',
  'IGhhbmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7CiAgICAgIGlmKGxp',
  'c3Quc29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZyLm1ldGhvZD09PXZhbHVlcy5tZXRob2QpKXRocm93IEVycm9yKCfj',
  'gZPjga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTjgb7jgZnjgIInKTsKICAgICAgY29uc3Qgcm91dGU9ey4uLnZhbHVl',
  'cyxwYWNrOnZhbHVlcy5wYWNrPT09J3llcycsLi4uKHZhbHVlcy5wYWNrPT09J3NraXAnP3tza2lwTm90aWZpY2F0aW9uOnRydWV9Ont9KX07CiAgICAgIHJl',
  'dHVybiBwZXJzaXN0KHtyb3V0ZXM6cmVwbGFjZShyb3V0ZSl9LCfnmbrpgIHjg6vjg7zjg6vjgpLkv53lrZgg4oCUICcrcm91dGUuc3RvcmUrJyDCtyAnK3Jv',
  'dXRlLm1ldGhvZCk7CiAgICB9KTsKICAgIHJldHVybjsKICB9CiAgc2hvdyhsYWJlbCsoZW50cnk/J+OCkuWkieabtCc6J+OCkui/veWKoCcpLCc8Zm9ybT48',
  'bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InZhbHVlIiB2YWx1ZT0iJytlc2MoZW50cnkpKyciIHJlcXVpcmVkIG1heGxlbmd0aD0iMTAwIj48L2xhYmVs',
  'PjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+',
  'ewogICAgY29uc3QgdmFsdWU9Zm9ybS5lbGVtZW50cy52YWx1ZS52YWx1ZS50cmltKCk7CiAgICBpZighdmFsdWV8fGxpc3Quc29tZSgodixpKT0+aSE9PWlu',
  'ZGV4JiZ2PT09dmFsdWUpKXRocm93IEVycm9yKCfmnKrnmbvpjLLjga7lkI3np7DjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0',
  'IHJvdXRlcz1lbnRyeT9iYXNlLnJvdXRlcy5tYXAocj0+cltmaWVsZF09PT1lbnRyeT97Li4ucixbZmllbGRdOnZhbHVlfTpyKTpiYXNlLnJvdXRlczsKICAg',
  'IHJldHVybiBwZXJzaXN0KHtba2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVsKyfjgpLkv53lrZgg4oCUICcrdmFsdWUpOwogIH0pOwp9CmZ1bmN0',
  'aW9uIGVkaXRNYXBwaW5nKGJhc2UsaW5kZXgsYWN0aW9uKXsKICBjb25zdCBtYXBwaW5ncz1iYXNlLm1hcHBpbmdzPz9bXSwgZW50cnk9bWFwcGluZ3NbaW5k',
  'ZXhdOwogIGNvbnN0IHNhdmU9bmV4dD0+Y29tbWl0KHttYXBwaW5nczpuZXh0fSwn5a++5b+c6KGo44KS5pu05paw44GX44G+44GX44GfJyx7Li4uYmFzZSxt',
  'YXBwaW5nc30pOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy1kZWxldGUnKXsKICAgIGNvbmZpcm1BY3Rpb24oJ+WvvuW/nOOCkuWJiumZpCcsJzxwPuOBk+OB',
  'ruWvvuW/nOOCkuWJiumZpOOBl+OBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnjgosnLCgpPT5zYXZlKG1hcHBpbmdzLmZpbHRlcigoXyxpKT0+aSE9PWluZGV4',
  'KSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByb3V0ZXM9YmFzZS5yb3V0ZXM7CiAgaWYoIXJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZ',
  'uumAgeODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIHNob3coJ+eZuumAgeOBruWvvuW/nOihqCcsJzxmb3JtPjxsYWJlbD7p',
  'gKPmkLrlhYM8c2VsZWN0IG5hbWU9InNvdXJjZSI+JytvcHRpb25zKFtbJ2luc3RydW1lbnQnLCfmpb3lmajjgqLjg5fjg6onXSxbJ2FydGVyeScsJ0FydGVy',
  'eSddXSxlbnRyeT8uc291cmNlPz8naW5zdHJ1bWVudCcpKyc8L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbCiAgICBbJ+WFg+OBrueZuumAgeaWueaz',
  'lScsJ2Zyb21NZXRob2QnLGVudHJ5Py5mcm9tTWV0aG9kXSxbJ+WFg+OBrumAgeaWmeODkeOCv+ODvOODsycsJ3BhdHRlcm5OYW1lJyxlbnRyeT8ucGF0dGVy',
  'bk5hbWVdXSkrCiAgICAnPGxhYmVsPueZuumAgeeuoeeQhuOBrueZuumAgeWgtOaJgOODu+eZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUiIHJlcXVp',
  'cmVkPicrb3B0aW9ucyhbWycnLCfpgbjmip7jgZfjgabjgY/jgaDjgZXjgYQnXSwuLi5yb3V0ZXMubWFwKChyLGkpPT5bU3RyaW5nKGkpLHIuc3RvcmUrJyAv',
  'ICcrci5tZXRob2RdKV0sCiAgICAgIFN0cmluZyhyb3V0ZXMuZmluZEluZGV4KHI9PnIuc3RvcmU9PT1lbnRyeT8uc3RvcmUmJnIubWV0aG9kPT09ZW50cnk/',
  'Lm1ldGhvZCkpKSsnPC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwv',
  'Zm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHtzb3VyY2UsZnJvbU1ldGhvZCxwYXR0ZXJuTmFtZSxyb3V0ZX09T2JqZWN0LmZyb21F',
  'bnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7CiAgICBjb25zdCB7c3RvcmUsbWV0aG9kfT1yb3V0ZXNbTnVtYmVyKHJvdXRlKV07CiAgICBjb25zdCB2YWx1',
  'ZT17c291cmNlLGZyb21NZXRob2Q6ZnJvbU1ldGhvZC50cmltKCkscGF0dGVybk5hbWU6cGF0dGVybk5hbWUudHJpbSgpLHN0b3JlLG1ldGhvZH07CiAgICBy',
  'ZXR1cm4gc2F2ZShlbnRyeT9tYXBwaW5ncy5tYXAoKG0saSk9Pmk9PT1pbmRleD92YWx1ZTptKTpbLi4ubWFwcGluZ3MsdmFsdWVdKTsKICB9KTsKfQoKZnVu',
  'Y3Rpb24gcmVuZGVyQ2FyZHMoKXsKICBjb25zdCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnkudHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVt',
  'cygpLmZpbHRlcihpdGVtPT5maWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1h',
  'bGl6ZShpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2VhcmNoKSkKICAgIC5zb3J0KChhLGIpPT5OdW1iZXIoISFiLnNhbXBsZSktTnVtYmVy',
  'KCEhYS5zYW1wbGUpKTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRv',
  'Y3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGltaXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAg',
  'Y2xhc3M9ImVtcHR5Ij7oqbLlvZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9y',
  'ZScpLmlubmVySFRNTCA9IGZvdW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOihqOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1s',
  'aW1pdH3ku7bvvIlgKSA6ICcnOwogIHJlbmRlckhpc3RvcnkoKTsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsK',
  'ICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpm',
  'dW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFk',
  'aW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0i',
  'ZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVy',
  'biBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmll',
  'bGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNl',
  'bGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1l',
  'fSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhv',
  'ZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZl',
  'cmVuY2VzLnBsYWNlcy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNv',
  'bmZpZ3VyZWRNZXRob2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRob2RzLmZpbHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5y',
  'b3V0ZS5zdG9yZT09PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRob2QpKTsKZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0',
  'IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m6',
  '6YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVk',
  'UGxhY2VzKCksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3co',
  'aXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC8',
  '44KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7',
  'ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WV',
  'huWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxh',
  'dGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKHgucGxhdGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdz',
  'dG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOV',
  'JywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfl',
  'lYblk4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbics',
  'eC5sb2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8',
  'iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+',
  'PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBw',
  'bGFjZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRo',
  'b2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9k',
  'P2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBj',
  'b25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29u',
  'dGVudD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0o',
  'KT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNo',
  'b2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNv',
  'bnN0IHNlbGVjdGVkPWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0',
  'aG9kOnVuZGVmaW5lZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7',
  'CiAgICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRM',
  'aXN0ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9',
  'dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhb',
  'Li4ubmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFs',
  'dWU7dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5t',
  'ZXRob2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwog',
  'ICAgY29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrp',
  'gIHjg6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFj',
  'a307CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOB',
  'vuOBn+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9',
  'PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpj',
  'aGFuZ2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6',
  'IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJh',
  'ZnQpewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQu',
  'c291cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB',
  '5L6d6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0p',
  'OwogICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYo',
  'aXRlbSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfj',
  'gZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsK',
  'fQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50',
  'TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29u',
  'c3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cu',
  'cXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBj',
  'b25zdCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cu',
  'cXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsKICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7',
  'c3VibWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29s',
  'dmUscmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+',
  'cmVqZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0p',
  'Owp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0K',
  'YXN5bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7',
  'c2F2aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcs',
  'c3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAogIHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifk',
  'v53nrqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or',
  '44O744K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcn',
  'LHJvdXRlczon55m66YCB44Or44O844Or5LiA6KanJyxtYXBwaW5nczon55m66YCB44Gu5a++5b+c6KGoJyxxcjonUVLnlLvlg48nfTsKZnVuY3Rpb24gY29u',
  'ZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0aW9uJyk7CiAgY29u',
  'c3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUpCiAgICA/dmFsdWUu',
  'bWFwKHJvdz0+dHlwZW9mIHJvdyE9PSdvYmplY3QnP3Jvdzpyb3cuc291cmNlP1tyb3cuc291cmNlLHJvdy5mcm9tTWV0aG9kLHJvdy5wYXR0ZXJuTmFtZSxy',
  'b3cuc3RvcmUscm93Lm1ldGhvZF0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyAvICcpOnJvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNb',
  'cm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpKS5qb2luKCfjgIEnKQogICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5lckhUTUw9JzxoMz7l',
  'iKXjga7nq6/mnKvjgafmm7TmlrDjgZXjgozjgb7jgZfjgZ88L2gzPjxwPumgheebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOCk+OBp+OBj+OBoOOB',
  'leOBhOOAgjwvcD4nCiAgICArZmllbGRzLm1hcChmaWVsZD0+JzxsYWJlbD4nK2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxlY3Q+PG9wdGlvbiB2',
  'YWx1ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLmrovjgZk8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLpgannlKg8L29wdGlv',
  'bj48L3NlbGVjdD48L2xhYmVsPicKICAgICAgKyhmaWVsZD09PSdyb3V0ZSc/JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumAgeODq+ODvOODq+OC',
  'kumBqeeUqOOBmeOCi+OBqOaiseWMheW+heOBoeOBq+aIu+OCiuOAgeeZu+mMsua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CCPC9wPicKICAgICAg',
  'ICA6ZmllbGQ9PT0ncXInPyc8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDjga5RUueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WDj+OBruOBqeOBoeOC',
  'ieOCkuaui+OBmeOBi+mBuOaKnuOBl+OBvuOBmeOAgjwvcD4nCiAgICAgICAgOic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2VzYyhkZXNjcmliZShs',
  'YXRlc3RbZmllbGRdKSkrJzxicj7oh6rliIbvvJonK2VzYyhkZXNjcmliZShtaW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAgICArJzxidXR0b24g',
  'Y2xhc3M9InByaW1hcnkiIHR5cGU9ImJ1dHRvbiI+6YG45oqe44KS6YGp55SoPC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJyku',
  'YmVmb3JlKHNlY3Rpb24pOwogIHNlY3Rpb24ucXVlcnlTZWxlY3Rvcignc2VsZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21pc2UocmVzb2x2ZT0+',
  'ewogICAgY29uc3QgZGlzbWlzc2VkPSgpPT57c2VjdGlvbi5yZW1vdmUoKTtyZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcign',
  'Y2xvc2UnLGRpc21pc3NlZCx7b25jZTp0cnVlfSk7CiAgICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9PnsKICAgICAgY29u',
  'c3QgY2hvaWNlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLnNlY3Rpb24ucXVlcnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2VsZWN0LGluZGV4KT0+',
  'W2ZpZWxkc1tpbmRleF0sc2VsZWN0LnZhbHVlXSkpOwogICAgICBkaWFsb2cucmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCk7CiAgICAg',
  'IHNlY3Rpb24ucmVtb3ZlKCk7CiAgICAgIHJlc29sdmUoY2hvaWNlcyk7CiAgICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9KGJhc2UsdmFsdWVz',
  'KT0+T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5lbnRyaWVzKHZhbHVlcykuZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJpbmdpZnkoYmFzZVtm',
  'aWVsZF0/PycnKSE9PUpTT04uc3RyaW5naWZ5KHZhbHVlPz8nJykpKTsKYXN5bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKXsKICBjb25z',
  'dCBwYXRjaD1jaGFuZ2VkRmllbGRzKGJhc2UsY2hhbmdlcyk7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9yZT1PYmplY3QuZnJv',
  'bUVudHJpZXMoT2JqZWN0LmtleXMocGF0Y2gpLm1hcChmaWVsZD0+W2ZpZWxkLGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0',
  'IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNv',
  'bmZsaWN0cyl7CiAgICAgICAgc2V0dGluZ3NWZXJzaW9uPXJlc3BvbnNlLnZlcnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4u',
  'LnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlkU2F2ZShPYmplY3Qu',
  'a2V5cyhwYXRjaCkubGVuZ3RoP3RleHQ6J+acgOaWsOOBruioreWumuOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQog',
  'ICAgICBpZighZGlhbG9nLm9wZW4pc2hvdygn6Kit5a6a44Gu56u25ZCI44KS6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxp',
  'Y3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNwb25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9y',
  'KGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmll',
  'bGRdOwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24g',
  'c2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtmbG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhpdGVt',
  'LGVkaXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVtfTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29u',
  'c3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9yZSk7CiAgICAg',
  'IGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n55m66YCB5L6d',
  '6aC844KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9',
  'CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25mbGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRlcihmaWVsZD0+',
  'ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2QnKTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RD',
  'aG9pY2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgZmll',
  'bGRzKXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScpewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUgcGF0Y2guc3Rv',
  'cmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAgICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9ZWRpdGFibGUu',
  'bWV0aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1lIG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdxclJldmlzaW9u',
  'J10pYmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFtZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3Qn',
  'KWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAgICAgfQogICAg',
  'fQogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQp',
  'XS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0',
  'aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9wZXJhdGlvbj09PSd0cmFuc2l0aW9uJ3x8b3BlcmF0aW9uPT09J3VuZG8nKXsKICAgIHRyeXsKICAg',
  'ICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICAgIGNvbnN0IHNhdmVkPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lk',
  'Oml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0ZSxoaXN0b3J5SW5kZXg6aXRlbS5oaXN0b3J5SW5kZXh9LG9wZXJhdGlvbixiZWZvcmUsYXNXb3JrZXIoKSk7CiAg',
  'ICAgICAgaWYoIWZpbHRlcnNbZmlsdGVyXVsxXShzYXZlZCkpZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOnNhdmVkLnN0YXRlPT09J3dhaXRpbmcnPydv',
  'cGVuJzpzYXZlZC5zdGF0ZTsKICAgICAgICBhY2NlcHRJdGVtKHNhdmVkLHRleHQpOwogICAgICB9KTsKICAgIH1jYXRjaChlcnJvcil7CiAgICAgIGlmKGVy',
  'cm9yLm1lc3NhZ2UuaW5jbHVkZXMoJ+aTjeS9nOOBl+ebtOOBl+OBpuOBj+OBoOOBleOBhCcpKXsKICAgICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xv',
  'c2UoKTsKICAgICAgICBhd2FpdCBzeW5jKHRydWUpOwogICAgICB9CiAgICAgIHRocm93IGVycm9yOwogICAgfQogIH1lbHNlIGF3YWl0IHVwZGF0aW5nKGFz',
  'eW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbj8/MCxpdGVtLG9wZXJhdGlvbiksdGV4dCkpOwp9CmZ1bmN0',
  'aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRsZT1yb2xlPT09J2FkbWluJz8n55m66YCB5L6d6aC8Jzon55m66YCB5a6M5LqGJzsKICBjb25zdCB0',
  'ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSxpdGVtLnN0b3JlKycgwrcgJytpdGVtLm1ldGhvZCwn55m66YCB566h55CG44Gn56K66KqN77ya',
  'JywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5',
  'VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9pbignXG4nKTsKICBjb25zdCBsaW5rPSdodHRwczovL2xpbmUubWUvUi9zaGFyZT90ZXh0PScrZW5j',
  'b2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJTkXjgaflhbHmnIknLCc8cD5MSU5F44Gn6YCB5L+h5YWI44KS6YG444KT44Gn44GP44Gg44GV44GE',
  '44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8dGV4dGFyZWEgcm93cz0iNiIgcmVhZG9ubHk+Jytlc2ModGV4dCkrJzwvdGV4dGFyZWE+PC9sYWJl',
  'bD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0ic2hhcmUtbGluayIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciIgaHJl',
  'Zj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwvYT4nK2J0bignY29weS1saW5lJywn5paH56ug44KS44Kz44OU44O8JykrJzwvZGl2PicpOwogIGNv',
  'bnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0ZXh0YXJlYScpOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1hY3Rpb249Y29weS1saW5l',
  'XScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYygpPT57CiAgICBmaWVsZC5mb2N1cygpO2ZpZWxkLnNlbGVjdCgpOwogICAgdHJ5e2lmKCFkb2N1',
  'bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5hdmlnYXRvci5jbGlwYm9hcmQud3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfmlofnq6DjgpLjgrPjg5Tj',
  'g7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9J+mBuOaKnuOBleOCjOOBn+aW',
  'h+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOBp+OCs+ODlOODvOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIH0pOwp9CmZ1bmN0aW9uIGNvbmZp',
  'cm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVyKXsKICBzaG93KHRpdGxlLGA8Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48YnV0dG9uIHR5cGU9InN1',
  'Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0KZnVuY3Rpb24gdXBsb2Fk',
  'KGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0nd29ya2VyJz8n566h55CG6ICF44Gr5rih44GZUVLjgpLnmbvpjLInOifnmbrpgIHmi4XlvZPogIXj',
  'gavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8oaXRlbSl9PGZvcm0+PGxhYmVsPlFS44Kz44O844OJ44Gu44K544Kv44Oq44O844Oz44K344On44OD',
  '44OI77yIUE5H77yPSlBFR++8j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9ImltYWdlIiBhY2NlcHQ9ImltYWdlL3BuZyxp',
  'bWFnZS9qcGVnLGltYWdlL3dlYnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7nlLvlg4/jgpLkv53l',
  'rZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBmaWxlPWZvcm0uZWxlbWVudHMuaW1hZ2Uu',
  'ZmlsZXNbMF07CiAgICBpZighZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhmaWxlLnR5cGUpfHxmaWxl',
  'LnNpemU+NTAwMDAwMCkgdGhyb3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOA',
  'gicpOwogICAgdHJ5e2NvbnN0IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xvc2UoKTt9CiAgICBjYXRjaHt0aHJvdyBF',
  'cnJvcign55S75YOP44KS6ZaL44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7fQogICAg',
  'YXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgICAg',
  'IGNvbnN0IHJlYWRlcj1uZXcgRmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUoU3RyaW5nKHJlYWRlci5yZXN1bHQpLnNw',
  'bGl0KCcsJylbMV0pOwogICAgICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OB',
  'l+OBn+OAgicpKTsKICAgICAgICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGxldCBiZWZvcmU9aXRlbTsKICAgICAgd2hp',
  'bGUodHJ1ZSl7CiAgICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0udmVyc2lvbixmaWxlLnR5cGUsYmFzZTY0',
  'LGJlZm9yZSxhc1dvcmtlcigpKTsKICAgICAgICBpZighcmVzdWx0LmNvbmZsaWN0cyl7YWNjZXB0SXRlbShyZXN1bHQsJ1FS55S75YOP44KS5L+d5a2Y44GX',
  '44G+44GX44GfJyk7cmV0dXJuO30KICAgICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhbJ3FyJ10scmVzdWx0Lml0ZW0se30pOwog',
  'ICAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgICBpZihjaG9pY2VzLnFyPT09J2xhdGVzdCcpe2FjY2VwdEl0ZW0ocmVzdWx0Lml0ZW0sJ+acgOaW',
  'sOOBrlFS55S75YOP44KS5L+d5oyB44GX44G+44GX44GfJyk7cmV0dXJuO30KICAgICAgICBiZWZvcmU9ey4uLmJlZm9yZSxxclJldmlzaW9uOnJlc3VsdC5p',
  'dGVtLnFyUmV2aXNpb259OwogICAgICB9CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBpbWFnZShpdGVtKXsKICBzaG93KCfnmbrpgIHnlKhRUuOC',
  's+ODvOODiScsaXRlbUluZm8oaXRlbSkrJzxwIHJvbGU9InN0YXR1cyI+55S75YOP44KS6Kqt44G/6L6844G/5Lit4oCmPC9wPicpOwogIGNvbnN0IGhlYWRp',
  'bmc9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2ctdGl0bGUnKTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgncXJSZWFkJyxpdGVt',
  'LmlkKTsKICAgIGlmKCFkaWFsb2cub3Blbnx8IWhlYWRpbmcuaXNDb25uZWN0ZWQpcmV0dXJuOwogICAgaWYoIVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycs',
  'J2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhyZXN1bHQubWltZSkpdGhyb3cgRXJyb3IoJ+eUu+WDj+W9ouW8j+OBjOato+OBl+OBj+OBguOCiuOBvuOBm+OCk+OA',
  'gicpOwogICAgY29uc3QgaW1nPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2ltZycpOwogICAgaW1nLmFsdD0n55m66YCB55SoUVLjgrPjg7zjg4knOwogICAg',
  'aW1nLnNyYz0nZGF0YTonK3Jlc3VsdC5taW1lKyc7YmFzZTY0LCcrcmVzdWx0LmJhc2U2NDsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0',
  'dXNdJykucmVwbGFjZVdpdGgoaW1nKTsKICB9Y2F0Y2goZXJyb3IpewogICAgaWYoaGVhZGluZy5pc0Nvbm5lY3RlZCl7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3Io',
  'J1tyb2xlPXN0YXR1c10nKS50ZXh0Q29udGVudD0nJztkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9ZXJyb3IubWVzc2FnZTt9',
  'CiAgfQp9CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PntpZihldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uPWNsb3Nl',
  'XScpJiYhc2F2aW5nKWRpYWxvZy5jbG9zZSgpO30pOwpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2FuY2VsJyxldmVudD0+e2lmKHNhdmluZylldmVudC5w',
  'cmV2ZW50RGVmYXVsdCgpO30pOwpjb25zdCB0cmFuc2l0aW9ucz17CiAgcGFjazpbJ3BhY2tlZCcsJ+aiseWMheWujOS6hicsJ+aiseWMheWujOS6huOBq+OB',
  'meOCiyddLAogIHNoaXA6Wydkb25lJywn55m66YCB5a6M5LqG44Gu56K66KqNJywn55m66YCB5a6M5LqG44Gr44GZ44KLJ10sCiAgbm90aWZ5Olsnbm90aWZp',
  'ZWQnLCfnmbrpgIHpgJrnn6Xjga7norroqo0nLCfpgJrnn6XmuIjjgb/jgavjgZnjgosnXSwKICBjYW5jZWw6WydjYW5jZWxsZWQnLCfnmbrpgIHkvp3poLzj',
  'ga7jgq3jg6Pjg7Pjgrvjg6snLCfjgq3jg6Pjg7Pjgrvjg6vjgZnjgosnXQp9Owphc3luYyBmdW5jdGlvbiBhY3Rpb24oZXZlbnQpewogIGNvbnN0IGJ1dHRv',
  'bj1ldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uXScpOwogIGlmKCFidXR0b258fHNhdmluZylyZXR1cm47CiAgY29uc3QgbmFtZT1idXR0b24u',
  'ZGF0YXNldC5hY3Rpb247CiAgY29uc3QgaXRlbT1pdGVtcy5maW5kKGk9PmkuaWQ9PT1idXR0b24uY2xvc2VzdCgnW2RhdGEtaWRdJyk/LmRhdGFzZXQuaWQp',
  'OwogIGlmKG5hbWU9PT0nc3RhdCcpe2ZpbHRlcj1idXR0b24uZGF0YXNldC5maWx0ZXI7bGltaXQ9MjQ7cmVuZGVyKCk7YXBwLnF1ZXJ5U2VsZWN0b3IoYFtk',
  'YXRhLWZpbHRlcj0iJHtmaWx0ZXJ9Il1gKS5mb2N1cygpO3JldHVybjt9CiAgaWYobmFtZT09PSdtb3JlJyl7bGltaXQrPTI0O3JlbmRlckNhcmRzKCk7cmV0',
  'dXJuO30KICBpZihuYW1lPT09J3BsYWNlJyl7CiAgICBzdG9yZUZpbHRlcj1idXR0b24uZGF0YXNldC5wbGFjZTtsaW1pdD0yNDsKICAgIGZvcihjb25zdCBj',
  'aG9pY2Ugb2YgYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJ1tkYXRhLWFjdGlvbj1wbGFjZV0nKSljaG9pY2Uuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0',
  'cmluZyhjaG9pY2U9PT1idXR0b24pKTsKICAgIHJlbmRlckNhcmRzKCk7cmV0dXJuOwogIH0KICBpZihuYW1lLnN0YXJ0c1dpdGgoJ3NldHRpbmdzLScpKXth',
  'd2FpdCB1cGRhdGVTZXR0aW5nKGJ1dHRvbik7cmV0dXJuO30KICBpZihuYW1lPT09J2FjY2Vzcy1saW5rcycpe2F3YWl0IHNob3dBY2Nlc3NMaW5rcygpO3Jl',
  'dHVybjt9CiAgaWYobmFtZT09PSdzYW1wbGUtYWRkJyl7YXdhaXQgdXBkYXRlU2FtcGxlRGF0YSgnYWRkJyk7cmV0dXJuO30KICBpZihuYW1lPT09J3NhbXBs',
  'ZS1kZWxldGUnKXsKICAgIGNvbmZpcm1BY3Rpb24oJ+OCteODs+ODl+ODq+OCkuWJiumZpCcsJzxwPuOCteODs+ODl+ODq+OBruS+nemgvOOBqOWxpeattOOC',
  'kuWJiumZpOOBl+OBvuOBmeOAgjwvcD4nLCfjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZnjgosnLCgpPT51cGRhdGVTYW1wbGVEYXRhKCdkZWxldGUnKSk7CiAg',
  'ICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRpdCgpO3JldHVybjt9CiAgaWYoIWl0ZW0pcmV0dXJuOwogIGlmKG5hbWU9PT0nZWRpdCcpe2Vk',
  'aXQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3FyJyl7aW1hZ2UoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J2xpbmUnKXtzaGFyZUxpbmUoaXRl',
  'bSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09',
  'PSd1bmRvJyl7CiAgICBjb25zdCBoaXN0b3J5SW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KTsKICAgIGlmKGhpc3RvcnlJbmRleD09PXVuZG9J',
  'bmRleChpdGVtKSl7CiAgICAgIGNvbnN0IHByZXZpb3VzPWl0ZW0uc3RhdHVzSGlzdG9yeVtoaXN0b3J5SW5kZXhdLmZyb207CiAgICAgIGNvbmZpcm1BY3Rp',
  'b24oJ+eZuumAgeaTjeS9nOOCkuWPluOCiua2iOOBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44GT44Gu5pON5L2c44KS5Y+W44KK5raI44GX44CB44CMJHtz',
  'dGF0ZXNbcHJldmlvdXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCflj5bjgormtojjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXMs',
  'aGlzdG9yeUluZGV4fSwn5pON5L2c44KS5Y+W44KK5raI44GX44G+44GX44GfJywndW5kbycsaXRlbSkpOwogICAgfQogICAgcmV0dXJuOwogIH0KICBpZihu',
  'YW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLj',
  'gZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09J3Bh',
  'Y2snKXthd2FpdCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sJ+eZuumAgeW+heOBoeOBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0ZW0pO3JldHVy',
  'bjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL',
  '77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPj',
  'ga7llYblk4Hjga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+',
  '44GZ44GL77yfJzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0',
  'ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVzW25leHRdfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBzaGVsbD1kb2N1bWVu',
  'dC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rp',
  'b24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgc2V0dGluZ3NW',
  'ZXJzaW9uPXJlc3VsdC52ZXJzaW9uOwogIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRp',
  'bmdzLGxvZzpyZXN1bHQubG9nPz9bXX07Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJl',
  'c2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNo',
  'SW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5',
  'PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAgICAgIHJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5i',
  'LmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1zKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVt',
  'cyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNPTi5zdHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9',
  'PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAgICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYm',
  'ZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsKICAgICAgZWxzZSBpZih1cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJl',
  'bmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgfQogIH1jYXRj',
  'aChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ/jgafjgY3jgb7jgZvjgpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfj',
  'gabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNzPWZhbHNlO30KICBpZihtYW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0',
  'Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9W107CiAgc2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRl',
  'bShMT0dJTl9TVE9SQUdFKTsKICB0cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9CiAgaWYoZGlhbG9n',
  'Lm9wZW4pZGlhbG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25h',
  'dicpLmhpZGRlbj10cnVlOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2Fp',
  'dCBjYWxsKCdzbmFwc2hvdCcpOwogICAgYWNjb3VudD1yZXN1bHQucm9sZTtyb2xlPWFjY291bnQ7ZmlsdGVyPSdhbGwnOwogICAgcXVlcnk9Jyc7c3RvcmVG',
  'aWx0ZXI9Jyc7bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vzc2lvblN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7',
  'CiAgICB0cnl7bG9jYWxTdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpO31jYXRjaChlcnJvcil7fQogICAgc2hlbGwuaGlkZGVuPWZhbHNlO2Rv',
  'Y3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0',
  'KERhdGUubm93KCkpOwogICAgcmVuZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgICByZXR1cm4gdHJ1ZTsKICB9Y2F0Y2goZXJyb3IpewogICAgc2lnbk91',
  'dCgpOwogICAgcmV0dXJuIGZhbHNlOwogIH0KfQpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9nb3V0JykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgp',
  'PT57aWYoIXNhdmluZyl7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7c2lnbk91dCgpO319KTsKZG9jdW1lbnQucXVlcnlTZWxl',
  'Y3RvcignI3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50LnF1ZXJ5',
  'U2VsZWN0b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFtZXx8c2F2',
  'aW5nKXJldHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPSdhbGwnO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0n',
  'YWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5m',
  'bGFzaChlcnJvci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcp',
  'e3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9',
  'PnsKICBpZihldmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBh',
  'cnRlcnlPcGVuaW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsK',
  'ICBhcnRlcnlPcGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0Jyxm',
  'cmFnbWVudCk7CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVy',
  'eUltcG9ydChmcmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFs',
  'c2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1',
  'Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5n',
  'Lm1hcChwYXJjZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91',
  'dGVzPW9wdGlvbnMoW1snJywn55m66YCB5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/',
  'PycnKTsKICBjb25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNl',
  'bEZpZWxkcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVj',
  'b3JkPXNhdmVkLmdldChudW1iZXIpOwogICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1',
  'ZT1nZXREZWZhdWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01h',
  'bnVhbCYmIXZhbHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0n',
  'K2krJyIgdHlwZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwv',
  'bGFiZWw+JwogICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNv',
  'cmQ/JzxwPueZu+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hl',
  'Y2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8',
  'L2xhYmVsPic7CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsn',
  'OicrbnVtYmVyKSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwv',
  'dWw+JykrCiAgICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxl',
  'Y3Q+PC9sYWJlbD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNl',
  'bGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFt',
  'ZT0icm91dGUtbWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIkn',
  'LCdwYXR0ZXJuTmFtZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5w',
  'YXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjjgpPjgaDojbfnianjgpLnmbvpjLLj',
  'gZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7mmI7ntLDjgYzliJ3lm57kv53lrZjm',
  'mYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorjga7ojbfnianjga/nmbvpjLLjgafj',
  'gY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8n',
  'PHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsKICBzaG93KCdBcnRlcnnjgYvjgonn',
  'mbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsnIMK3ICcrZXNjKHBheWxvYWQucGxh',
  'dGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQubWV0aG9kLHBheWxvYWQucGF0dGVy',
  'bk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4nK3BhcmNlbEZpZWxkcytzdWJtaXQr',
  'JzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyksIHBsYWNlPWZvcm0uZWxl',
  'bWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBxdWFudGl0aWVzPSgpPT5hc3NpZ25t',
  'ZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFwKChfLGkpPT5OdW1iZXIoZm9ybS5l',
  'bGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3Vy',
  'ZWRNZXRob2RzKHBsYWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+eZuumA',
  'geaWueazleOCkumBuOaKniddLC4uLmNob2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3VnZ2VzdGlvbj8ubWV0aG9kOicnKTsKICAg',
  'IGlmKGNob2ljZXMubGVuZ3RoPT09MSltZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVwZGF0ZVBob3Rvcz0oKT0+ewogICAgY29u',
  'c3QgZ3JpZD1xdWFudGl0aWVzKCk7CiAgICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qgc2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bo',
  'b3RvLScrKGluZGV4KzEpXTsKICAgICAgaWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4ubmV3IE1hcChwYXlsb2FkLml0ZW1zLmZs',
  'YXRNYXAoKGl0ZW0saSk9PnJvd1tpXT4wJiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVsXV06W10pKV07CiAgICAgIGNvbnN0IGNo',
  'b3Nlbj1waG90b3Muc29tZSgoW3VybF0pPT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3NbMF0/LlswXT8/Jyc7CiAgICAgIHNlbGVj',
  'dC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50',
  'TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQu',
  'bmFtZT8uc3RhcnRzV2l0aCgncS0nKSl1cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRlUGhvdG9zKCk7CiAgaGFuZGxlRm9ybShh',
  'c3luYyBjdXJyZW50PT57CiAgICBjb25zdCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxsKCdwYXJjZWwnKV0ubWFwKE51bWJlcik7',
  'CiAgICBjb25zdCBwaG90b3M9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5mb3JtLmVsZW1lbnRzWydwaG90by0nKyhu',
  'KzEpXT8udmFsdWU/PycnKTsKICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUn',
  'LGZyYWdtZW50LHtudW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhvZDptZXRob2QudmFsdWUscGF0dGVybk5h',
  'bWU6Y3VycmVudC5lbGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1',
  'bHQuY3JlYXRlZC5tYXAoaXRlbT0+aXRlbS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4uaXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFu',
  'Z2VkSWRzLmhhcyhpdGVtLmlkKSldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7',
  'cXVlcnk9Jyc7bGltaXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7nmbrpgIHkvp3poLzjgpInK3Jlc3VsdC5j',
  'cmVhdGVkLmxlbmd0aCsn5Lu255m76Yyy44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZJyk7CiAgICAgIGNvbnN0',
  'IGFmdGVyPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5nLmxlbmd0aD09PWFmdGVyLnBheWxvYWQu',
  'cGFyY2VsQ291bnQpe3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTt9CiAgICAgIHJlbmRlckFy',
  'dGVyeUltcG9ydChmcmFnbWVudCxhZnRlcik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdh',
  'ZG1pbid8fHJvbGUhPT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBlbmRpbmdJbXBvcnQuc291cmNlPT09J2Fy',
  'dGVyeScpe29wZW5BcnRlcnlJbXBvcnQocGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBkcmFmdD1wZW5kaW5nSW1wb3J0OwogIGlm',
  'KGRyYWZ0LmxvYWRpbmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdnZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3Ry',
  'dW1lbnRSb3V0ZScse3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJhZnQucGF0dGVybk5hbWV9KTsKICAgIGlm',
  'KHBlbmRpbmdJbXBvcnQ9PT1kcmFmdCYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1',
  'Z2dlc3Rpb24pOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQubG9hZGluZz1mYWxzZTt9Cn0KZnVuY3Rp',
  'b24gcmVhZEltcG9ydCh2YWx1ZSl7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25zdCBmcmFnbWVudD12YWx1ZS5zbGljZSgn',
  'YXJ0ZXJ5PScubGVuZ3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOA',
  'gicpO3JldHVybjt9CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQoZnJhZ21lbnQpKTsKICAgICAgaWYo',
  'IWRhdGF8fGRhdGEuc291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRhdGEuaXRlbXMpKXRocm93IEVycm9yKCdp',
  'bnZhbGlkJyk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9wZW5JbXBvcnQoKTsKICAgIH1jYXRjaChl',
  'cnJvcil7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KICAgIHJldHVybjsKICB9CiAgaWYo',
  'IXZhbHVlPy5zdGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBh',
  'cnNlKGRlY29kZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3Vy',
  'Y2VPcmRlcklkIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9y',
  'KCfnmbrpgIHkvp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIGNvbnN0IGhpbnQ9dmFsdWU9PnR5cGVvZiB2YWx1ZT09PSdzdHJpbmcn',
  'P3ZhbHVlLnRyaW0oKS5zbGljZSgwLDEwMCk6Jyc7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRhdGEuc291cmNlT3JkZXJJZCxjb2RlOmRh',
  'dGEuY29kZSxuYW1lOmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRhLnBsYXRmb3JtLAogICAgICBzdG9yZTpoaW50KGRhdGEuc3RvcmUpLG1ldGhvZDpoaW50KGRh',
  'dGEubWV0aG9kKSxwYXR0ZXJuTmFtZTpoaW50KGRhdGEucGF0dGVybk5hbWUpLHBob3RvVXJsOnNhZmVVcmwoZGF0YS5waG90b1VybCl9OwogICAgb3Blbklt',
  'cG9ydCgpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OB',
  'p+OBl+OBn+OAgicpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihhc3luYyAoe2hhc2h9KT0+ewogIGlmKGhhc2g/LnN0YXJ0c1dpdGgoJ2Fj',
  'Y2Vzcz0nKSl7CiAgICBjb25zdCB0b2tlbj1oYXNoLnNsaWNlKCdhY2Nlc3M9Jy5sZW5ndGgpOwogICAgaWYoIS9eW2EtejAtOV17NDB9JC8udGVzdCh0b2tl',
  'bil8fCFhd2FpdCBzaWduSW4odG9rZW4pKWZsYXNoKCfjgqLjgq/jgrvjgrlVUkzjgYznhKHlirnjgafjgZnjgIInKTsKICAgIHJldHVybjsKICB9CiAgcmVh',
  'ZEltcG9ydChoYXNoKTsKICBsZXQgc2F2ZWRLZXk9c2Vzc2lvblN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTsKICBpZighc2F2ZWRLZXkpe3RyeXtz',
  'YXZlZEtleT1sb2NhbFN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe319CiAgaWYoc2F2ZWRLZXkpYXdhaXQgc2lnbkluKHNh',
  'dmVkS2V5KTsKfSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVu',
  'ZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48L2h0bWw+Cg=='
].join('');
