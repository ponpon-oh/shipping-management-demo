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
  'ZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKLy8gSW5jcmVhc2UgZm9yIGV2ZXJ5IHB1Ymxpc2hlZCBhcHAgdXBkYXRlIHNvIGFuIGFscmVh',
  'ZHkgb3BlbiB0YWIga2VlcHMgaXRzIG9yaWdpbmFsIGxhYmVsLgpjb25zdCBBUFBfVkVSU0lPTj0nMjQnOwpjb25zdCBMT0dJTl9TVE9SQUdFPSdzaGlwcGlu',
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
  '6YCB5riI44G/77yI55m66YCB6YCa55+l5LiN6KaB77yJJzpmbG93LnBhY2s/J+eZuumAgeW+heOBoeOCkue1jOeUsSc6J+ebtOaOpeeZuumAgea4iOOBvyc7',
  'CmZ1bmN0aW9uIHVuZG9JbmRleChpdGVtKXsKICBmb3IoY29uc3QgW2luZGV4LGVudHJ5XSBvZiAoaXRlbS5zdGF0dXNIaXN0b3J5Pz9bXSkuZW50cmllcygp',
  'KXsKICAgIGlmKGVudHJ5LmtpbmQ9PT0ncm91dGUnfHxlbnRyeS5raW5kPT09J2NyZWF0ZScpYnJlYWs7CiAgICBpZihlbnRyeS5raW5kPT09J21vdmUnJiYh',
  'ZW50cnkucmV2ZXJ0ZWQpewogICAgICByZXR1cm4gZW50cnkudG89PT1pdGVtLnN0YXRlJiYocm9sZT09PSdhZG1pbid8fGVudHJ5LmJ5PT09J3dvcmtlcid8',
  'fGVudHJ5LmFzV29ya2VyKT9pbmRleDotMTsKICAgIH0KICB9CiAgcmV0dXJuIC0xOwp9CmxldCBoaXN0b3J5T3Blbj1mYWxzZTsKZnVuY3Rpb24gcmVuZGVy',
  'SGlzdG9yeSgpewogIGNvbnN0IHRhcmdldD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hpcHBpbmctaGlzdG9yeScpOwogIGNvbnN0IGZvcm1hdD1lbnRy',
  'eT0+ZGF0ZS5mb3JtYXQoZW50cnkuYXQpKycgwrcgJysoZW50cnkuYnk9PT0nd29ya2VyJz8n55m66YCB5ouF5b2T6ICFJzon566h55CG6ICFJykrJyDCtyAn',
  'KwogICAgKGVudHJ5LmtpbmQ9PT0nY3JlYXRlJz8n5L6d6aC855m76YyyJzplbnRyeS5raW5kPT09J3JvdXRlJz8n55m66YCB44Or44O844Or44KS5aSJ5pu0',
  'JzplbnRyeS5raW5kPT09J3VuZG8nPyfnirbmhYvjgpLmiLvjgZknOifnirbmhYvjgpLlpInmm7QnKSsKICAgICcgwrcgJysoZW50cnkuZnJvbT9zdGF0ZXNb',
  'ZW50cnkuZnJvbV0rJyDihpIgJzonJykrc3RhdGVzW2VudHJ5LnRvXTsKICBjb25zdCBncm91cHM9aXRlbXMuZmlsdGVyKGl0ZW09Pml0ZW0uc3RhdHVzSGlz',
  'dG9yeT8ubGVuZ3RoKQogICAgLnNvcnQoKGEsYik9PmIuc3RhdHVzSGlzdG9yeVswXS5hdC1hLnN0YXR1c0hpc3RvcnlbMF0uYXQpOwogIHRhcmdldC5pbm5l',
  'ckhUTUw9JzxkZXRhaWxzICcrKGhpc3RvcnlPcGVuPydvcGVuJzonJykrJz48c3VtbWFyeT7nmbrpgIHlsaXmrbTvvIgnK2dyb3Vwcy5sZW5ndGgrJ+WVhuWT',
  'ge+8iTwvc3VtbWFyeT4nKwogICAgKGdyb3Vwcy5tYXAoaXRlbT0+ewogICAgICBjb25zdCBhdmFpbGFibGU9dW5kb0luZGV4KGl0ZW0pOwogICAgICByZXR1',
  'cm4gJzxzZWN0aW9uIGNsYXNzPSJlbnRyeSIgZGF0YS1pZD0iJytlc2MoaXRlbS5pZCkrJyI+PGgyPicrZXNjKGl0ZW0uY29kZSsnIMK3ICcraXRlbS5uYW1l',
  'KSsnPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrCiAgICAgICAgaXRlbS5zdGF0dXNIaXN0b3J5Lm1hcCgoZW50cnksaSk9Pic8bGk+PHNwYW4+Jytlc2Mo',
  'Zm9ybWF0KGVudHJ5KSkrKGVudHJ5LnJldmVydGVkPycgwrcg5Y+W5raI5riI44G/JzonJykrJzwvc3Bhbj4nKwogICAgICAgICAgKGVudHJ5LmtpbmQ9PT0n',
  'bW92ZScmJiFlbnRyeS5yZXZlcnRlZD8nPGJ1dHRvbiB0eXBlPSJidXR0b24iIGNsYXNzPSJkYW5nZXIiIGRhdGEtYWN0aW9uPSJ1bmRvIiBkYXRhLWluZGV4',
  'PSInK2krJyInKwogICAgICAgICAgICAoYXZhaWxhYmxlPT09aT8nJzonIGRpc2FibGVkIHRpdGxlPSLlvozntprjga7mk43kvZzjgpLlhYjjgavlj5bjgorm',
  'tojjgZfjgabjgY/jgaDjgZXjgYQiJykrJz7liYrpmaQ8L2J1dHRvbj4nOicnKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD48L3NlY3Rpb24+JzsKICAgIH0p',
  'LmpvaW4oJycpfHwnPHA+55m66YCB5bGl5q2044Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+JzsKICBjb25zdCBkZXRhaWxzPXRhcmdl',
  'dC5xdWVyeVNlbGVjdG9yKCdkZXRhaWxzJyk7CiAgZGV0YWlscy5hZGRFdmVudExpc3RlbmVyKCd0b2dnbGUnLCgpPT57aWYoZGV0YWlscy5pc0Nvbm5lY3Rl',
  'ZCloaXN0b3J5T3Blbj1kZXRhaWxzLm9wZW47fSk7Cn0KY29uc3QgZGVmYXVsdFJvdXRlcz0oKT0+WwogIFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz',
  '44OR44Kv44OIJ10sWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnXSxbJ+OChuOBhuODkeOCseOD',
  'g+ODiCcsJ+OChuOBhuODkeODg+OCryddLFsn44KG44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSdd',
  'Cl0uZmxhdE1hcCgobWV0aG9kcyxpbmRleCk9Pm1ldGhvZHMubWFwKG1ldGhvZD0+KHtzdG9yZTpzdG9yZXNbaW5kZXhdLG1ldGhvZCwuLi5kZWZhdWx0Rmxv',
  'dyhzdG9yZXNbaW5kZXhdKX0pKSk7CmxldCBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpfTsKZnVuY3Rpb24gY2Fy',
  'ZChpdGVtKXsKICBjb25zdCBhY3Rpb25zID0gW107CiAgaWYoaXRlbS5mbG93LnFyQnk9PT1yb2xlJiYhWydub3RpZmllZCcsJ2NhbmNlbGxlZCddLmluY2x1',
  'ZGVzKGl0ZW0uc3RhdGUpKWFjdGlvbnMucHVzaChidG4oJ3VwbG9hZCcsaXRlbS5xcj8nUVLjgpLlt67jgZfmm7/jgYgnOidRUuOCkueZu+mMsicpKTsKICBp',
  'ZighaXRlbS5zYW1wbGUmJigocm9sZT09PSdhZG1pbicmJmlzT3BlbihpdGVtKSl8fChyb2xlPT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0nZG9uZScmJiFp',
  'dGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikpKSBhY3Rpb25zLnB1c2goYnRuKCdsaW5lJywnTElOReOBp+WFseaciScpKTsKICBpZihpdGVtLnFyJiYocm9s',
  'ZT09PSdhZG1pbid8fGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJykpIGFjdGlvbnMucHVzaChidG4oJ3FyJywnUVLjgrPjg7zjg4nooajnpLonLHJvbGU9PT0n',
  'd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPydwcmltYXJ5JzonJykpOwogIGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNr',
  'KSBhY3Rpb25zLnB1c2goYnRuKCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICBpZihpdGVtLnN0YXRlPT09J3BhY2tlZCd8fCghaXRlbS5m',
  'bG93LnBhY2smJml0ZW0uc3RhdGU9PT0nd2FpdGluZycpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumAgeWu',
  'jOS6hu+8iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICBpZihy',
  'b2xlPT09J2FkbWluJyYmaXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4oJ2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihp',
  'dGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pIGFjdGlvbnMucHVzaChidG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4',
  'iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpc09wZW4oaXRlbSkpIGFjdGlvbnMucHVzaChidG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+OD',
  'qycsJ2RhbmdlcicpKTsKICB9CiAgY29uc3QgY29udHJvbHM9YWN0aW9uczsKICByZXR1cm4gYDxhcnRpY2xlIGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0',
  'ZW0uaWR9Ij48ZGl2IGNsYXNzPSJsaW5lIj48c3BhbiBjbGFzcz0iYmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtzdGF0ZXNbaXRlbS5zdGF0ZV19PC9zcGFuPjxz',
  'cGFuIGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0uY29kZSl9PC9zcGFuPjwvZGl2PgogICR7aXRlbS5zdGF0ZT09PSdkb25lJyYmaXRlbS5mbG93LnNraXBO',
  'b3RpZmljYXRpb24/JzxwIGNsYXNzPSJzdWJ0bGUiPueZuumAgemAmuefpeS4jeimgTwvcD4nOicnfQogICR7aXRlbS5leHRlcm5hbD8uc291cmNlPT09J2Fy',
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
  'JyNhY3RvcicpLnRleHRDb250ZW50PWFzV29ya2VyKCk/J+eZuumAgeaLheW9k+iAheeUu+mdou+8iOeuoeeQhuiAhe+8iSc6YWNjb3VudD09PSdhZG1pbic/',
  'J+euoeeQhuiAhSc6J+eZuumAgeaLheW9k+iAhSc7CiAgaWYocm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNldHRpbmdzKCk7cmV0dXJuO30KICBjb25zdCBj',
  'b3VudGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnLCdxcicsJ25vdGlmaWNhdGlvbiddOlsnd2FpdGluZycsJ3Bh',
  'Y2tlZCcsJ2RvbmUnXTsKICBjb25zdCBmaWx0ZXJLZXlzID0gWydhbGwnLCdvcGVuJywuLi5jb3VudGVyS2V5cywnbm90aWZpZWQnLCdjYW5jZWxsZWQnXTsK',
  'ICBhcHAuaW5uZXJIVE1MID0gYDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfnmbrpgIHnrqHnkIYnOifnmbrpgIHjgZnjgovl',
  'lYblk4EnfTwvaDE+JHtyb2xlPT09J2FkbWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73liqAnLCdwcmltYXJ5Jyk6Jyd9PC9kaXY+CiAg',
  'PGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249InN0YXQiIGRhdGEtZmlsdGVyPSIke2tleX0i',
  'IGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlzaWJsZUl0ZW1zKCkuZmlsdGVyKGZpbHRlcnNb',
  'a2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ryb25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9InBsYWNlcyIgcm9sZT0iZ3JvdXAi',
  'IGFyaWEtbGFiZWw9IueZuumAgeWFiCI+JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChbLi4ucHJlZmVyZW5jZXMucGxhY2VzLC4uLml0',
  'ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5tYXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1dHRvbiBkYXRhLWFjdGlvbj0icGxhY2UiIGRh',
  'dGEtcGxhY2U9IicrZXNjKHZhbHVlKSsnIiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUpKyciPicrZXNjKGxhYmVsKSsnPC9idXR0b24+',
  'Jykuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5cGU9InNlYXJjaCIgYXJpYS1sYWJlbD0i5ZWG',
  '5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgdmFsdWU9IiR7ZXNjKHF1ZXJ5',
  'KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBhcmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0ZXJLZXlzLm1hcChrZXk9PltrZXksZmlsdGVy',
  'c1trZXldWzBdXSksZmlsdGVyKX08L3NlbGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1YnRsZSIgYXJpYS1saXZlPSJwb2xpdGUiPjwv',
  'cD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9vbHMiPjwvZGl2PjxzZWN0aW9uIGlkPSJzaGlw',
  'cGluZy1oaXN0b3J5IiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjwvc2VjdGlvbj4KYDsKICByZW5kZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRl',
  'clNldHRpbmdzKCl7CiAgY29uc3QgYWN0aW9ucz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93biddLm1hcCgoZGlyZWN0aW9uLGluZGV4KT0+ewogICAgY29u',
  'c3QgZGlzYWJsZWQ9aSsoaW5kZXg/MTotMSk8MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2VzW2tleV0ubGVuZ3RoOwogICAgY29uc3QgbmFtZT1sYWJl',
  'bCsn44KSJysoaW5kZXg/J+S4iyc6J+S4iicpKyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249InNl',
  'dHRpbmdzLScrZGlyZWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2krJyIgYXJpYS1sYWJlbD0iJytlc2MobmFtZSkrJyIgdGl0',
  'bGU9IicrZXNjKG5hbWUpKyciJysoZGlzYWJsZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/J+KGkyc6J+KGkScpKyc8L2J1dHRvbj4nOwogIH0pLmpv',
  'aW4oJycpK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLGtleSxpLCfliYrpmaQnKTsKICBjb25z',
  'dCBuYW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrcHJlZmVy',
  'ZW5jZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrYWN0aW9ucyhrZXksaSx2YWx1ZSkrJzwvbGk+Jyku',
  'am9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVy',
  'ZW5jZXMucm91dGVzLm1hcCgocixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48',
  'YnI+UVLvvJonK3FyUm9sZXNbci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrYWN0aW9ucygncm91dGVzJyxpLHIuc3RvcmUrJ+ODuycr',
  'ci5tZXRob2QpKyc8L2xpPicpLmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChlPT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNj',
  'KGRhdGUuZm9ybWF0KGUuYXQpKSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFwcC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gx',
  'PjxwIGNsYXNzPSJzdWJ0bGUiPuOCouODl+ODquODkOODvOOCuOODp+ODsyB2JytBUFBfVkVSU0lPTisnPC9wPjxkaXYgY2xhc3M9ImNhcmRzIj4nK25hbWVz',
  'KCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0',
  'aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOBqOOBq1FS55m76Yyy5ouF5b2T44Go6YCy',
  '44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0Jywn',
  'cm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxz',
  'dW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5PicrKGxvZ3N8fCc8cD7mk43kvZzjg63jgrDj',
  'ga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7jgqLjgq/jgrvj',
  'grlVUkw8L2gyPicrYnRuKCdhY2Nlc3MtbGlua3MnLCfjgqLjgq/jgrvjgrlVUkzjgpLooajnpLonKSsnPC9zZWN0aW9uPic7CiAgY29uc3QgY291bnQ9aXRl',
  'bXMuZmlsdGVyKGl0ZW09Pml0ZW0uc2FtcGxlKS5sZW5ndGg7CiAgYXBwLmluc2VydEFkamFjZW50SFRNTCgnYmVmb3JlZW5kJywnPHNlY3Rpb24gY2xhc3M9',
  'ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44K144Oz44OX44Or44OH44O844K/77yIJytjb3VudCsn5Lu277yJPC9oMj4nKwogICAgKGNvdW50PDIwP2J0',
  'bignc2FtcGxlLWFkZCcsJ+OCteODs+ODl+ODq+OCkjIw5Lu244Gr44GZ44KLJyk6JycpKyhjb3VudD9idG4oJ3NhbXBsZS1kZWxldGUnLCfjgrXjg7Pjg5fj',
  'g6vjgpLliYrpmaQnLCdkYW5nZXInKTonJykrJzwvc2VjdGlvbj4nKwogICAgJzxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZ',
  'uumAgeOBruWvvuW/nOihqDwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nKyhwcmVmZXJlbmNlcy5tYXBwaW5ncz8/W10pLm1hcCgobSxpKT0+CiAgICAgICc8',
  'bGk+PHNwYW4+Jytlc2MoKG0uc291cmNlPT09J2FydGVyeSc/J0FydGVyeSc6J+alveWZqCcpKycgwrcgJytbbS5mcm9tTWV0aG9kLG0ucGF0dGVybk5hbWVd',
  'LmZpbHRlcihCb29sZWFuKS5qb2luKCcgLyAnKSsnIOKGkiAnK20uc3RvcmUrJyAvICcrbS5tZXRob2QpKyc8L3NwYW4+JysKICAgICAgc2V0dGluZ0J1dHRv',
  'bignZWRpdCcsJ21hcHBpbmdzJyxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLCdtYXBwaW5ncycsaSwn5YmK6ZmkJykrJzwvbGk+Jykuam9p',
  'bignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLC0xLCflr77lv5zjgpLov73liqAnKSsnPC9zZWN0aW9uPicpOwp9CmFzeW5j',
  'IGZ1bmN0aW9uIHVwZGF0ZVNhbXBsZURhdGEob3BlcmF0aW9uKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBjb25zdCByZXN1bHQ9YXdhaXQg',
  'Y2FsbCgndXBkYXRlU2FtcGxlJyxvcGVyYXRpb24pOwogICAgaWYocmVzdWx0LmFkZGVkKWl0ZW1zPVsuLi5yZXN1bHQuYWRkZWQsLi4uaXRlbXNdOwogICAg',
  'ZWxzZSBpdGVtcz1pdGVtcy5maWx0ZXIoaXRlbT0+IXJlc3VsdC5yZW1vdmVkLmluY2x1ZGVzKGl0ZW0uaWQpKTsKICAgIGRpZFNhdmUocmVzdWx0LmFkZGVk',
  'PyfjgrXjg7Pjg5fjg6vjgpLov73liqDjgZfjgb7jgZfjgZ8nOifjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZfjgb7jgZfjgZ8nKTsKICB9KTsKfQphc3luYyBm',
  'dW5jdGlvbiBzaG93QWNjZXNzTGlua3MoKXsKICBjb25zdCBhY3RpdmU9a2V5OwogIGNvbnN0IGxpbmtzPWF3YWl0IGNhbGwoJ2FjY2Vzc0xpbmtzJyk7CiAg',
  'aWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nc2V0dGluZ3MnfHxhY3RpdmUhPT1rZXkpcmV0dXJuOwogIGNvbnN0IGZpZWxkPShsYWJlbCx0b2tlbik9',
  'Pic8bGFiZWw+JytsYWJlbCsnPGlucHV0IHR5cGU9InRleHQiIHJlYWRvbmx5IHZhbHVlPSInK2VzYyhMT0dJTl9VUkwrJyNhY2Nlc3M9Jyt0b2tlbikrJyI+',
  'PC9sYWJlbD4nOwogIHNob3coJ+OCouOCr+OCu+OCuVVSTCcsJzxwPuS9v+OBhuS6uuOBruW9ueWJsuOBq+WQiOOBhlVSTOOCkuWFseacieOBl+OBpuOBj+OB',
  'oOOBleOBhOOAgjwvcD4nK2ZpZWxkKCfnrqHnkIbogIXnlKgnLGxpbmtzLmFkbWluKStmaWVsZCgn55m66YCB5ouF5b2T6ICF55SoJyxsaW5rcy53b3JrZXIp',
  'KTsKICBmb3IoY29uc3QgaW5wdXQgb2YgZGlhbG9nLnF1ZXJ5U2VsZWN0b3JBbGwoJ2lucHV0JykpaW5wdXQuYWRkRXZlbnRMaXN0ZW5lcignZm9jdXMnLCgp',
  'PT5pbnB1dC5zZWxlY3QoKSk7Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4gJzxidXR0b24gZGF0',
  'YS1hY3Rpb249InNldHRpbmdzLScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFiZWwrJzwvYnV0dG9u',
  'Pic7Cn0KZnVuY3Rpb24gdXBkYXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBjb25zdCBiYXNlPXBy',
  'ZWZlcmVuY2VzOwogIGlmKGtleT09PSdtYXBwaW5ncycpcmV0dXJuIGVkaXRNYXBwaW5nKGJhc2UsTnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSxhY3Rp',
  'b24pOwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1saXN0W2luZGV4XTsKICBjb25z',
  'dCBsYWJlbD17cGxhY2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vjg7zjg6snfVtrZXldOwogIGNv',
  'bnN0IGZpZWxkPWtleT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0KT0+Y29tbWl0KGNoYW5nZXMs',
  'dGV4dCxiYXNlKTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93bicpewogICAgY29uc3QgdGFyZ2V0PWluZGV4',
  'KyhhY3Rpb249PT0nc2V0dGluZ3MtdXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5sZW5ndGh8fCFlbnRyeSlyZXR1cm47CiAgICBj',
  'b25zdCBzb3J0ZWQ9Wy4uLmxpc3RdOwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0ZWRbdGFyZ2V0XSxzb3J0ZWRbaW5kZXhdXTsK',
  'ICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7QnKTsKICB9CiAgaWYoYWN0aW9uPT09J3NldHRp',
  'bmdzLWRlbGV0ZScpewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1ldGhvZDplbnRyeTsKICAgIGNv',
  'bnN0IGNoYW5nZXM9e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMnKWNoYW5nZXMucm91dGVzPWJh',
  'c2Uucm91dGVzLmZpbHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlvbihsYWJlbCsn44KS5YmK6ZmkJywnPHA+Jytl',
  'c2ModGl0bGUpKyc8L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL44KJ5aSW44GX44G+44GZ44CC55m76Yyy5riI',
  '44G/44Gu5L6d6aC844Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnBlcnNpc3QoY2hh',
  'bmdlcyxsYWJlbCsn44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJlcGxhY2U9dmFsdWU9PmluZGV4PDA/Wy4uLmxp',
  'c3QsdmFsdWVdOmxpc3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRlcycpewogICAgaWYoIXByZWZlcmVuY2VzLnBs',
  'YWNlcy5sZW5ndGh8fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m66YCB5aC05omA44Go55m66YCB5pa55rOV44KS',
  '55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0RmxvdyhwcmVmZXJlbmNlcy5wbGFjZXNbMF0p',
  'OwogICAgY29uc3QgZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5zdG9yZSxwcmVmZXJlbmNlcy5wbGFjZXNdLFsn',
  '55m66YCB5pa55rOVJywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAgICBzaG93KGVudHJ5PyfnmbrpgIHjg6vjg7zj',
  'g6vjgpLlpInmm7QnOifnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnLCc8Zm9ybT4nK2ZpZWxkcysnPGxhYmVsPlFS55m76Yyy5ouF5b2TPHNlbGVjdCBuYW1l',
  'PSJxckJ5Ij4nK29wdGlvbnMoT2JqZWN0LmVudHJpZXMocXJSb2xlcyksY3VycmVudC5xckJ5KSsnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+44K544OG44O8',
  '44K/44K544Gu6YCy44G/5pa5PHNlbGVjdCBuYW1lPSJwYWNrIj4nK29wdGlvbnMoW1sneWVzJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHlvoXjgaEg4oaS',
  'IOeZuumAgea4iOOBvyddLFsnbm8nLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOBvyddLFsnc2tpcCcsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI',
  '44G/77yI55m66YCB6YCa55+l5LiN6KaB77yJJ11dLGN1cnJlbnQuc2tpcE5vdGlmaWNhdGlvbj8nc2tpcCc6Y3VycmVudC5wYWNrPyd5ZXMnOidubycpKyc8',
  'L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogICAg',
  'aGFuZGxlRm9ybShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgICAgaWYobGlz',
  'dC5zb21lKChyLGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhvZCkpdGhyb3cgRXJyb3IoJ+OB',
  'k+OBrue1hOOBv+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25zdCByb3V0ZT17Li4udmFsdWVz',
  'LHBhY2s6dmFsdWVzLnBhY2s9PT0neWVzJywuLi4odmFsdWVzLnBhY2s9PT0nc2tpcCc/e3NraXBOb3RpZmljYXRpb246dHJ1ZX06e30pfTsKICAgICAgcmV0',
  'dXJuIHBlcnNpc3Qoe3JvdXRlczpyZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0ZS5zdG9yZSsnIMK3ICcrcm91',
  'dGUubWV0aG9kKTsKICAgIH0pOwogICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS6L+95YqgJyksJzxmb3JtPjxs',
  'YWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVuZ3RoPSIxMDAiPjwvbGFiZWw+',
  'PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3JtPT57',
  'CiAgICBjb25zdCB2YWx1ZT1mb3JtLmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5zb21lKCh2LGkpPT5pIT09aW5k',
  'ZXgmJnY9PT12YWx1ZSkpdGhyb3cgRXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3Qg',
  'cm91dGVzPWVudHJ5P2Jhc2Uucm91dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIpOmJhc2Uucm91dGVzOwogICAg',
  'cmV0dXJuIHBlcnNpc3Qoe1trZXldOnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFiZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1ZSk7CiAgfSk7Cn0KZnVuY3Rp',
  'b24gZWRpdE1hcHBpbmcoYmFzZSxpbmRleCxhY3Rpb24pewogIGNvbnN0IG1hcHBpbmdzPWJhc2UubWFwcGluZ3M/P1tdLCBlbnRyeT1tYXBwaW5nc1tpbmRl',
  'eF07CiAgY29uc3Qgc2F2ZT1uZXh0PT5jb21taXQoe21hcHBpbmdzOm5leHR9LCflr77lv5zooajjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nLHsuLi5iYXNlLG1h',
  'cHBpbmdzfSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign5a++5b+c44KS5YmK6ZmkJywnPHA+44GT44Gu',
  '5a++5b+c44KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnNhdmUobWFwcGluZ3MuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgp',
  'KSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJvdXRlcz1iYXNlLnJvdXRlczsKICBpZighcm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m6',
  '6YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgc2hvdygn55m66YCB44Gu5a++5b+c6KGoJywnPGZvcm0+PGxhYmVsPumA',
  'o+aQuuWFgzxzZWxlY3QgbmFtZT0ic291cmNlIj4nK29wdGlvbnMoW1snaW5zdHJ1bWVudCcsJ+alveWZqOOCouODl+ODqiddLFsnYXJ0ZXJ5JywnQXJ0ZXJ5',
  'J11dLGVudHJ5Py5zb3VyY2U/PydpbnN0cnVtZW50JykrJzwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFsKICAgIFsn5YWD44Gu55m66YCB5pa55rOV',
  'JywnZnJvbU1ldGhvZCcsZW50cnk/LmZyb21NZXRob2RdLFsn5YWD44Gu6YCB5paZ44OR44K/44O844OzJywncGF0dGVybk5hbWUnLGVudHJ5Py5wYXR0ZXJu',
  'TmFtZV1dKSsKICAgICc8bGFiZWw+55m66YCB566h55CG44Gu55m66YCB5aC05omA44O755m66YCB5pa55rOVPHNlbGVjdCBuYW1lPSJyb3V0ZSIgcmVxdWly',
  'ZWQ+JytvcHRpb25zKFtbJycsJ+mBuOaKnuOBl+OBpuOBj+OBoOOBleOBhCddLC4uLnJvdXRlcy5tYXAoKHIsaSk9PltTdHJpbmcoaSksci5zdG9yZSsnIC8g',
  'JytyLm1ldGhvZF0pXSwKICAgICAgU3RyaW5nKHJvdXRlcy5maW5kSW5kZXgocj0+ci5zdG9yZT09PWVudHJ5Py5zdG9yZSYmci5tZXRob2Q9PT1lbnRyeT8u',
  'bWV0aG9kKSkpKyc8L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9m',
  'b3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgY29uc3Qge3NvdXJjZSxmcm9tTWV0aG9kLHBhdHRlcm5OYW1lLHJvdXRlfT1PYmplY3QuZnJvbUVu',
  'dHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgIGNvbnN0IHtzdG9yZSxtZXRob2R9PXJvdXRlc1tOdW1iZXIocm91dGUpXTsKICAgIGNvbnN0IHZhbHVl',
  'PXtzb3VyY2UsZnJvbU1ldGhvZDpmcm9tTWV0aG9kLnRyaW0oKSxwYXR0ZXJuTmFtZTpwYXR0ZXJuTmFtZS50cmltKCksc3RvcmUsbWV0aG9kfTsKICAgIHJl',
  'dHVybiBzYXZlKGVudHJ5P21hcHBpbmdzLm1hcCgobSxpKT0+aT09PWluZGV4P3ZhbHVlOm0pOlsuLi5tYXBwaW5ncyx2YWx1ZV0pOwogIH0pOwp9CgpmdW5j',
  'dGlvbiByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlzaWJsZUl0ZW1z',
  'KCkuZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3JlKSYmbm9ybWFs',
  'aXplKGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKQogICAgLnNvcnQoKGEsYik9Pk51bWJlcighIWIuc2FtcGxlKS1OdW1iZXIo',
  'ISFhLnNhbXBsZSkpOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNyZXN1bHRzJykudGV4dENvbnRlbnQgPSBmb3VuZC5sZW5ndGgrJ+S7tic7CiAgZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignI2NhcmRzJykuaW5uZXJIVE1MID0gZm91bmQuc2xpY2UoMCxsaW1pdCkubWFwKGNhcmQpLmpvaW4oJycpIHx8ICc8cCBj',
  'bGFzcz0iZW1wdHkiPuipsuW9k+OBmeOCi+WVhuWTgeOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNtb3Jl',
  'JykuaW5uZXJIVE1MID0gZm91bmQubGVuZ3RoPmxpbWl0ID8gYnRuKCdtb3JlJyxg44KC44Gj44Go6KGo56S677yI5q6L44KKICR7Zm91bmQubGVuZ3RoLWxp',
  'bWl0feS7tu+8iWApIDogJyc7CiAgcmVuZGVySGlzdG9yeSgpOwp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10ZXh0Owog',
  'IGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDApOwp9CmZ1',
  'bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImhlYWRp',
  'bmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNsYXNzPSJl',
  'cnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7cmV0dXJu',
  'IGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZvcm1GaWVs',
  'ZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2VzP2A8c2Vs',
  'ZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIke25hbWV9',
  'IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywnbWV0aG9k',
  'J10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpvaW4oJycpO30KY29uc3QgY29uZmlndXJlZFBsYWNlcz0oKT0+cHJlZmVy',
  'ZW5jZXMucGxhY2VzLmZpbHRlcihzdG9yZT0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUpKTsKY29uc3QgY29u',
  'ZmlndXJlZE1ldGhvZHM9c3RvcmU9PnByZWZlcmVuY2VzLm1ldGhvZHMuZmlsdGVyKG1ldGhvZD0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJv',
  'dXRlLnN0b3JlPT09c3RvcmUmJnJvdXRlLm1ldGhvZD09PW1ldGhvZCkpOwpmdW5jdGlvbiBlZGl0KGl0ZW0sZHJhZnQsc3VnZ2VzdGlvbil7CiAgY29uc3Qg',
  'eD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVmZXJlbmNlcy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3lrprjgafnmbrp',
  'gIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLmNvbmZpZ3VyZWRQ',
  'bGFjZXMoKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBjb25zdCBzdWdnZXN0ZWQ9c3VnZ2VzdGlvbj8uc3RvcmU7CiAgc2hvdyhp',
  'dGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHkvp3poLzj',
  'gpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7lh7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJZCl9JHtk',
  'cmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQubWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMoW1sn5ZWG',
  '5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9wbGF0',
  'Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oeC5wbGF0Zm9ybT9beC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumAgeWgtOaJgCcsJ3N0',
  'b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVkP1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfnmbrpgIHmlrnms5Un',
  'LCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1lJyx4LnBhdHRlcm5OYW1lXSxbJ+WV',
  'huWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4',
  'LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJ',
  'PHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48',
  'L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBs',
  'YWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhv',
  'ZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/',
  'aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNv',
  'bnN0IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250',
  'ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgp',
  'PT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxlbmd0aCE9PTEpY2hv',
  'aWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3RvcmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRob2QpOwogICAgY29u',
  'c3Qgc2VsZWN0ZWQ9aXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhvZDpzdWdnZXN0ZWQ9PT1wbGFjZS52YWx1ZT9zdWdnZXN0aW9uPy5tZXRo',
  'b2Q6dW5kZWZpbmVkOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5uZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0pLHNlbGVjdGVkKTsK',
  'ICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhvZC5hZGRFdmVudExp',
  'c3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVtJiYhaXNPcGVuKGl0ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhvZC5kaXNhYmxlZD10',
  'cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsu',
  'Li5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1ZV0pPT5ba2V5LHZhbHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9yZT1wbGFjZS52YWx1',
  'ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlmKCF2YWx1ZXMuY29kZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3JlfHwhdmFsdWVzLm1l',
  'dGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB5ZCN44O755m66YCB5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAg',
  'ICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYoIWZsb3cpdGhyb3cgRXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOCj+OBm+OBrueZuumA',
  'geODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgdmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBhY2s6Zmxvdy5wYWNr',
  'fTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwodmFsdWVzLnBob3RvVXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44GvIGh0dHA6Ly8g44G+',
  '44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihpdGVtLnN0b3JlIT09',
  'dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5tZXRob2QpOwogICAgY29uc3QgbmV4dD1pdGVtID8gey4uLml0ZW0sLi4udmFsdWVzLHFyOmNo',
  'YW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdlZFJvdXRlJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0ZW0uc3RhdGV9IDog',
  'ey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNyZWF0ZWQ6RGF0ZS5ub3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07CiAgICBpZihkcmFm',
  'dCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9yZGVyJyxkcmFmdC5z',
  'b3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0ZW0ocmVzdWx0Lml0ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjjgb/jga7nmbrpgIHk',
  'vp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajnrqHnkIbjga7nmbrpgIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8nKTsKICAgICAgfSk7',
  'CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICB9ZWxzZSBpZihp',
  'dGVtKWF3YWl0IHNhdmVFZGl0KGl0ZW0sdmFsdWVzKTsKICAgIGVsc2UgYXdhaXQgcHV0KG5leHQsJ+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OBvuOBl+OB',
  'nycsJ2VkaXQnKTsKICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQogIH0pOwp9',
  'CmZ1bmN0aW9uIGhhbmRsZUZvcm0oaGFuZGxlcil7CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRkRXZlbnRM',
  'aXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogICAgZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAgICBjb25z',
  'dCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRpYWxvZy5x',
  'dWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0nJzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7CiAgICAgIGNv',
  'bnN0IG1lc3NhZ2U9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgic7CiAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5x',
  'dWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1tZXNzYWdlOwogICAgICBlbHNlIGZsYXNoKG1lc3NhZ2UpOwogICAgfQogICAgZmluYWxseXtz',
  'dWJtaXQuZGlzYWJsZWQ9ZmFsc2U7fQogIH0pOwp9CmZ1bmN0aW9uIGNhbGwobWV0aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJvbWlzZSgocmVzb2x2',
  'ZSxyZWplY3QpPT57CiAgICBnb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5kbGVyKGVycm9yPT5y',
  'ZWplY3QoRXJyb3IoZXJyb3IubWVzc2FnZXx8J+mAmuS/oeOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4uYXJncyk7CiAgfSk7',
  'Cn0KZnVuY3Rpb24gZGlkU2F2ZSh0ZXh0KXsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFzaCh0ZXh0KTsKfQph',
  'c3luYyBmdW5jdGlvbiB1cGRhdGluZyh0YXNrKXsKICBzYXZpbmc9dHJ1ZTt3cml0ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2soKTt9ZmluYWxseXtz',
  'YXZpbmc9ZmFsc2U7fQp9CmNvbnN0IGZpZWxkTGFiZWxzPXtjb2RlOifllYblk4FJRCcsbmFtZTon5ZWG5ZOB5ZCNJyxwbGF0Zm9ybTon6LKp5aOy5YWIJyxz',
  'dG9yZTon55m66YCB5aC05omAJyxtZXRob2Q6J+eZuumAgeaWueazlScsCiAgcGF0dGVybk5hbWU6J+mAgeaWmeODkeOCv+ODvOODsycsbG9jYXRpb246J+S/',
  'neeuoeWgtOaJgCcsaW5zdHJ1Y3Rpb25zOifnmbrpgIHjg6Hjg6InLHBob3RvVXJsOifllYblk4HlhpnnnJ9VUkwnLHJvdXRlOifnmbrpgIHjg6vjg7zjg6vj',
  'g7vjgrnjg4bjg7zjgr/jgrnjg7tRUueUu+WDjycsCiAgcGxhY2VzOifnmbrpgIHloLTmiYDkuIDopqcnLG1ldGhvZHM6J+eZuumAgeaWueazleS4gOimpycs',
  'cm91dGVzOifnmbrpgIHjg6vjg7zjg6vkuIDopqcnLG1hcHBpbmdzOifnmbrpgIHjga7lr77lv5zooagnLHFyOidRUueUu+WDjyd9OwpmdW5jdGlvbiBjb25m',
  'bGljdENob2ljZXMoZmllbGRzLGxhdGVzdCxtaW5lKXsKICBjb25zdCBzZWN0aW9uPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ3NlY3Rpb24nKTsKICBjb25z',
  'dCBkZXNjcmliZT12YWx1ZT0+dmFsdWU9PW51bGx8fHZhbHVlPT09Jyc/J++8iOepuuashO+8iSc6QXJyYXkuaXNBcnJheSh2YWx1ZSkKICAgID92YWx1ZS5t',
  'YXAocm93PT50eXBlb2Ygcm93IT09J29iamVjdCc/cm93OnJvdy5zb3VyY2U/W3Jvdy5zb3VyY2Uscm93LmZyb21NZXRob2Qscm93LnBhdHRlcm5OYW1lLHJv',
  'dy5zdG9yZSxyb3cubWV0aG9kXS5maWx0ZXIoQm9vbGVhbikuam9pbignIC8gJyk6cm93LnN0b3JlKycgLyAnK3Jvdy5tZXRob2QrJyAvICcrcXJSb2xlc1ty',
  'b3cucXJCeV0rJyAvICcrZmxvd0xhYmVsKHJvdykpLmpvaW4oJ+OAgScpCiAgICA6U3RyaW5nKHZhbHVlKTsKICBzZWN0aW9uLmlubmVySFRNTD0nPGgzPuWI',
  'peOBruerr+acq+OBp+abtOaWsOOBleOCjOOBvuOBl+OBnzwvaDM+PHA+6aCF55uu44GU44Go44Gr5q6L44GZ5YaF5a6544KS6YG444KT44Gn44GP44Gg44GV',
  '44GE44CCPC9wPicKICAgICtmaWVsZHMubWFwKGZpZWxkPT4nPGxhYmVsPicrZmllbGRMYWJlbHNbZmllbGRdCiAgICAgICsnPHNlbGVjdD48b3B0aW9uIHZh',
  'bHVlPSJsYXRlc3QiPuacgOaWsOOCkuaui+OBmTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9Im1pbmUiPuiHquWIhuOBruWkieabtOOCkumBqeeUqDwvb3B0aW9u',
  'Pjwvc2VsZWN0PjwvbGFiZWw+JwogICAgICArKGZpZWxkPT09J3JvdXRlJz8nPHAgY2xhc3M9InN1YnRsZSI+6Ieq5YiG44Gu55m66YCB44Or44O844Or44KS',
  '6YGp55So44GZ44KL44Go5qKx5YyF5b6F44Gh44Gr5oi744KK44CB55m76Yyy5riI44G/UVLjga/op6PpmaTjgZXjgozjgb7jgZnjgII8L3A+JwogICAgICAg',
  'IDpmaWVsZD09PSdxcic/JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsOOBrlFS55S75YOP44Go44CB5LuK5Zue6YG444KT44Gg55S75YOP44Gu44Gp44Gh44KJ',
  '44KS5q6L44GZ44GL6YG45oqe44GX44G+44GZ44CCPC9wPicKICAgICAgICA6JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsO+8micrZXNjKGRlc2NyaWJlKGxh',
  'dGVzdFtmaWVsZF0pKSsnPGJyPuiHquWIhu+8micrZXNjKGRlc2NyaWJlKG1pbmVbZmllbGRdKSkrJzwvcD4nKSkuam9pbignJykKICAgICsnPGJ1dHRvbiBj',
  'bGFzcz0icHJpbWFyeSIgdHlwZT0iYnV0dG9uIj7pgbjmip7jgpLpgannlKg8L2J1dHRvbj4nOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS5i',
  'ZWZvcmUoc2VjdGlvbik7CiAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdzZWxlY3QnKS5mb2N1cygpOwogIHJldHVybiBuZXcgUHJvbWlzZShyZXNvbHZlPT57',
  'CiAgICBjb25zdCBkaXNtaXNzZWQ9KCk9PntzZWN0aW9uLnJlbW92ZSgpO3Jlc29sdmUobnVsbCk7fTsKICAgIGRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdj',
  'bG9zZScsZGlzbWlzc2VkLHtvbmNlOnRydWV9KTsKICAgIHNlY3Rpb24ucXVlcnlTZWxlY3RvcignYnV0dG9uJykub25jbGljaz0oKT0+ewogICAgICBjb25z',
  'dCBjaG9pY2VzPU9iamVjdC5mcm9tRW50cmllcyhbLi4uc2VjdGlvbi5xdWVyeVNlbGVjdG9yQWxsKCdzZWxlY3QnKV0ubWFwKChzZWxlY3QsaW5kZXgpPT5b',
  'ZmllbGRzW2luZGV4XSxzZWxlY3QudmFsdWVdKSk7CiAgICAgIGRpYWxvZy5yZW1vdmVFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkKTsKICAgICAg',
  'c2VjdGlvbi5yZW1vdmUoKTsKICAgICAgcmVzb2x2ZShjaG9pY2VzKTsKICAgIH07CiAgfSk7Cn0KY29uc3QgY2hhbmdlZEZpZWxkcz0oYmFzZSx2YWx1ZXMp',
  'PT5PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmVudHJpZXModmFsdWVzKS5maWx0ZXIoKFtmaWVsZCx2YWx1ZV0pPT5KU09OLnN0cmluZ2lmeShiYXNlW2Zp',
  'ZWxkXT8/JycpIT09SlNPTi5zdHJpbmdpZnkodmFsdWU/PycnKSkpOwphc3luYyBmdW5jdGlvbiBjb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpewogIGNvbnN0',
  'IHBhdGNoPWNoYW5nZWRGaWVsZHMoYmFzZSxjaGFuZ2VzKTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBsZXQgYmVmb3JlPU9iamVjdC5mcm9t',
  'RW50cmllcyhPYmplY3Qua2V5cyhwYXRjaCkubWFwKGZpZWxkPT5bZmllbGQsYmFzZVtmaWVsZF1dKSk7CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3Qg',
  'cmVzcG9uc2U9YXdhaXQgY2FsbCgnc2V0dGluZ3NVcGRhdGUnLHNldHRpbmdzVmVyc2lvbixwYXRjaCxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29u',
  'ZmxpY3RzKXsKICAgICAgICBzZXR0aW5nc1ZlcnNpb249cmVzcG9uc2UudmVyc2lvbjsKICAgICAgICBwcmVmZXJlbmNlcz17Li4ucHJlZmVyZW5jZXMsLi4u',
  'cmVzcG9uc2Uuc2V0dGluZ3MsbG9nOlt7YXQ6RGF0ZS5ub3coKSx0ZXh0fSwuLi5wcmVmZXJlbmNlcy5sb2ddfTsKICAgICAgICBkaWRTYXZlKE9iamVjdC5r',
  'ZXlzKHBhdGNoKS5sZW5ndGg/dGV4dDon5pyA5paw44Gu6Kit5a6a44KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAg',
  'ICAgIGlmKCFkaWFsb2cub3BlbilzaG93KCfoqK3lrprjga7nq7blkIjjgpLop6PmsbonLCcnKTsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGlj',
  'dENob2ljZXMocmVzcG9uc2UuY29uZmxpY3RzLHJlc3BvbnNlLnNldHRpbmdzLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3Io',
  'Y29uc3QgZmllbGQgb2YgcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVs',
  'ZF07CiAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5zZXR0aW5nc1tmaWVsZF07CiAgICAgIH0KICAgIH0KICB9KTsKfQphc3luYyBmdW5jdGlvbiBz',
  'YXZlRWRpdChpdGVtLHZhbHVlcyl7CiAgY29uc3Qge2Zsb3csLi4uZWRpdGFibGV9PXZhbHVlczsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGl0ZW0s',
  'ZWRpdGFibGUpOwogIGxldCBiZWZvcmU9ey4uLml0ZW19OwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25z',
  'dCByZXNwb25zZT1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHBhdGNofSwnZWRpdCcsYmVmb3JlKTsKICAgICAg',
  'aWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgYWNjZXB0SXRlbShyZXNwb25zZSxPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoPyfnmbrpgIHkvp3p',
  'oLzjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nOifmnIDmlrDjga7lhoXlrrnjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0K',
  'ICAgICAgY29uc3QgZmllbGRzPXJlc3BvbnNlLmNvbmZsaWN0cy5pbmNsdWRlcygncm91dGUnKT9yZXNwb25zZS5jb25mbGljdHMuZmlsdGVyKGZpZWxkPT5m',
  'aWVsZCE9PSdzdG9yZScmJmZpZWxkIT09J21ldGhvZCcpOnJlc3BvbnNlLmNvbmZsaWN0czsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENo',
  'b2ljZXMoZmllbGRzLHJlc3BvbnNlLml0ZW0scGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiBmaWVs',
  'ZHMpewogICAgICAgIGlmKGZpZWxkPT09J3JvdXRlJyl7CiAgICAgICAgICBpZihjaG9pY2VzLnJvdXRlPT09J2xhdGVzdCcpe2RlbGV0ZSBwYXRjaC5zdG9y',
  'ZTtkZWxldGUgcGF0Y2gubWV0aG9kO30KICAgICAgICAgIGVsc2Uge3BhdGNoLnN0b3JlPWVkaXRhYmxlLnN0b3JlO3BhdGNoLm1ldGhvZD1lZGl0YWJsZS5t',
  'ZXRob2Q7fQogICAgICAgICAgZm9yKGNvbnN0IG5hbWUgb2YgWydzdG9yZScsJ21ldGhvZCcsJ3N0YXRlJywnc3RhdGVSZXZpc2lvbicsJ3FyUmV2aXNpb24n',
  'XSliZWZvcmVbbmFtZV09cmVzcG9uc2UuaXRlbVtuYW1lXTsKICAgICAgICB9ZWxzZXsKICAgICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcp',
  'ZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2UuaXRlbVtmaWVsZF07CiAgICAgICAgfQogICAgICB9CiAgICB9',
  'CiAgfSk7Cn0KZnVuY3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewogIGl0ZW1zPVtpdGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRlbS5pZCld',
  'LnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNhdmUodGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxvcGVyYXRp',
  'b249J3RyYW5zaXRpb24nLGJlZm9yZSl7CiAgaWYob3BlcmF0aW9uPT09J3RyYW5zaXRpb24nfHxvcGVyYXRpb249PT0ndW5kbycpewogICAgdHJ5ewogICAg',
  'ICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgICAgY29uc3Qgc2F2ZWQ9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6',
  'aXRlbS5pZCxzdGF0ZTppdGVtLnN0YXRlLGhpc3RvcnlJbmRleDppdGVtLmhpc3RvcnlJbmRleH0sb3BlcmF0aW9uLGJlZm9yZSxhc1dvcmtlcigpKTsKICAg',
  'ICAgICBpZighZmlsdGVyc1tmaWx0ZXJdWzFdKHNhdmVkKSlmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6c2F2ZWQuc3RhdGU9PT0nd2FpdGluZyc/J29w',
  'ZW4nOnNhdmVkLnN0YXRlOwogICAgICAgIGFjY2VwdEl0ZW0oc2F2ZWQsdGV4dCk7CiAgICAgIH0pOwogICAgfWNhdGNoKGVycm9yKXsKICAgICAgaWYoZXJy',
  'b3IubWVzc2FnZS5pbmNsdWRlcygn5pON5L2c44GX55u044GX44Gm44GP44Gg44GV44GEJykpewogICAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9z',
  'ZSgpOwogICAgICAgIGF3YWl0IHN5bmModHJ1ZSk7CiAgICAgIH0KICAgICAgdGhyb3cgZXJyb3I7CiAgICB9CiAgfWVsc2UgYXdhaXQgdXBkYXRpbmcoYXN5',
  'bmMoKT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0KZnVuY3Rp',
  'b24gc2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJvbGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozkuoYnOwogIGNvbnN0IHRl',
  'eHQ9W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHnkIbjgafnorroqo3vvJon',
  'LCdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFItZVlYRDlW',
  'RmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnXS5qb2luKCdcbicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3NoYXJlP3RleHQ9JytlbmNv',
  'ZGVVUklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOBp+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTj',
  'gII8L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90ZXh0YXJlYT48L2xhYmVs',
  'PjxkaXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFyZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIiBocmVm',
  'PSInK2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicrYnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsnPC9kaXY+Jyk7CiAgY29u',
  'c3QgZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRhcmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFjdGlvbj1jb3B5LWxpbmVd',
  'JykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAgICB0cnl7aWYoIWRvY3Vt',
  'ZW50LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdhdG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aWh+eroOOCkuOCs+ODlOOD',
  'vOOBl+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n6YG45oqe44GV44KM44Gf5paH',
  '56ug44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0KZnVuY3Rpb24gY29uZmly',
  'bUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlwZT0ic3Vi',
  'bWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1cGxvYWQo',
  'aXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9k+iAheOB',
  'q+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLjgrPjg7zjg4njga7jgrnjgq/jg6rjg7zjg7Pjgrfjg6fjg4Pj',
  'g4jvvIhQTkfvvI9KUEVH77yPV2ViUOODuzUgTULjgb7jgafvvIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2UvcG5nLGlt',
  'YWdlL2pwZWcsaW1hZ2Uvd2VicCIgcmVxdWlyZWQ+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OCkuS/neWt',
  'mOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5pbWFnZS5m',
  'aWxlc1swXTsKICAgIGlmKCFmaWxlfHwhWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8fGZpbGUu',
  'c2l6ZT41MDAwMDAwKSB0aHJvdyBFcnJvcignNSBNQuS7peS4i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CC',
  'Jyk7CiAgICB0cnl7Y29uc3QgYml0bWFwPWF3YWl0IGNyZWF0ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Rocm93IEVy',
  'cm9yKCfnlLvlg4/jgpLplovjgZHjgb7jgZvjgpPjgafjgZfjgZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9CiAgICBh',
  'd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICAgICAg',
  'Y29uc3QgcmVhZGVyPW5ldyBGaWxlUmVhZGVyKCk7CiAgICAgICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3VsdCkuc3Bs',
  'aXQoJywnKVsxXSk7CiAgICAgICAgcmVhZGVyLm9uZXJyb3I9KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX',
  '44Gf44CCJykpOwogICAgICAgIHJlYWRlci5yZWFkQXNEYXRhVVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgbGV0IGJlZm9yZT1pdGVtOwogICAgICB3aGls',
  'ZSh0cnVlKXsKICAgICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxiYXNlNjQs',
  'YmVmb3JlLGFzV29ya2VyKCkpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53lrZjjgZfj',
  'gb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7fSk7CiAg',
  'ICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn5pyA5paw',
  '44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVzdWx0Lml0',
  'ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZuumAgeeUqFFS44Kz',
  '44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAgY29uc3QgaGVhZGlu',
  'Zz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclJlYWQnLGl0ZW0u',
  'aWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywn',
  'aW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK44G+44Gb44KT44CC',
  'Jyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+ODvOODiSc7CiAgICBp',
  'bWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1',
  'c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVlcnlTZWxlY3Rvcign',
  'W3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdlO30K',
  'ICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb249Y2xvc2Vd',
  'JykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2aW5nKWV2ZW50LnBy',
  'ZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF5a6M5LqG44Gr44GZ',
  '44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3RpZnk6Wydub3RpZmll',
  'ZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZuumAgeS+nemgvOOB',
  'ruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAgY29uc3QgYnV0dG9u',
  'PWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBuYW1lPWJ1dHRvbi5k',
  'YXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8uZGF0YXNldC5pZCk7',
  'CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlTZWxlY3RvcihgW2Rh',
  'dGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVyQ2FyZHMoKTtyZXR1',
  'cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAgZm9yKGNvbnN0IGNo',
  'b2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3Ry',
  'aW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0dGluZ3MtJykpe2F3',
  'YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vzc0xpbmtzKCk7cmV0',
  'dXJuO30KICBpZihuYW1lPT09J3NhbXBsZS1hZGQnKXthd2FpdCB1cGRhdGVTYW1wbGVEYXRhKCdhZGQnKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxl',
  'LWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign44K144Oz44OX44Or44KS5YmK6ZmkJywnPHA+44K144Oz44OX44Or44Gu5L6d6aC844Go5bGl5q2044KS',
  '5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+OCteODs+ODl+ODq+OCkuWJiumZpOOBmeOCiycsKCk9PnVwZGF0ZVNhbXBsZURhdGEoJ2RlbGV0ZScpKTsKICAg',
  'IHJldHVybjsKICB9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRp',
  'dChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShpdGVt',
  'KTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndXBsb2FkJyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09',
  'J3VuZG8nKXsKICAgIGNvbnN0IGhpc3RvcnlJbmRleD1OdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpOwogICAgaWYoaGlzdG9yeUluZGV4PT09dW5kb0lu',
  'ZGV4KGl0ZW0pKXsKICAgICAgY29uc3QgcHJldmlvdXM9aXRlbS5zdGF0dXNIaXN0b3J5W2hpc3RvcnlJbmRleF0uZnJvbTsKICAgICAgY29uZmlybUFjdGlv',
  'bign55m66YCB5pON5L2c44KS5Y+W44KK5raI44GZJyxgJHtpdGVtSW5mbyhpdGVtKX08cD7jgZPjga7mk43kvZzjgpLlj5bjgormtojjgZfjgIHjgIwke3N0',
  'YXRlc1twcmV2aW91c11944CN44Gr5oi744GX44G+44GZ44CCPC9wPmAsJ+WPluOCiua2iOOBmScsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpwcmV2aW91cyxo',
  'aXN0b3J5SW5kZXh9LCfmk43kvZzjgpLlj5bjgormtojjgZfjgb7jgZfjgZ8nLCd1bmRvJyxpdGVtKSk7CiAgICB9CiAgICByZXR1cm47CiAgfQogIGlmKG5h',
  'bWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRlbSkpe2ZsYXNoKCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOB',
  'l+OBpuOBj+OBoOOBleOBhCcpO3JldHVybjt9CiAgY29uc3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFj',
  'aycpe2F3YWl0IHB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSwn55m66YCB5b6F44Gh44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7cmV0dXJu',
  'O30KICBjb25zdCBwcm9tcHQ9bmFtZT09PSdub3RpZnknPyfosqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvv',
  'vJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3QoaXRlbSk/J+OBk+OBruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OB',
  'ruWVhuWTgeOBrueZuumAgeOBr+WujOS6huOBl+OBvuOBl+OBn+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7j',
  'gZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rpb24odGl0bGUsYCR7aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRl',
  'bSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNbbmV4dF1944Gr44GX44G+44GX44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IHNoZWxsPWRvY3VtZW50',
  'LnF1ZXJ5U2VsZWN0b3IoJyNzaGVsbCcpOwpjb25zdCBzeW5jU3RhdHVzPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jLXN0YXR1cycpOwpmdW5jdGlv',
  'biB1c2VTbmFwc2hvdChyZXN1bHQpewogIGl0ZW1zPXJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBzZXR0aW5nc1Zl',
  'cnNpb249cmVzdWx0LnZlcnNpb247CiAgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKSwuLi5yZXN1bHQuc2V0dGlu',
  'Z3MsbG9nOnJlc3VsdC5sb2c/P1tdfTsKfQphc3luYyBmdW5jdGlvbiBzeW5jKG1hbnVhbD1mYWxzZSl7CiAgaWYoIWFjY291bnR8fHNhdmluZ3x8cmVmcmVz',
  'aEluUHJvZ3Jlc3N8fGRpYWxvZy5vcGVuKXJldHVybjsKICBjb25zdCBzZXF1ZW5jZT13cml0ZVNlcXVlbmNlLCBhY3RpdmVLZXk9a2V5OwogIHJlZnJlc2hJ',
  'blByb2dyZXNzPXRydWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBpZihhY2NvdW50JiZhY3RpdmVLZXk9',
  'PT1rZXkmJnNlcXVlbmNlPT09d3JpdGVTZXF1ZW5jZSYmIXNhdmluZyYmIWRpYWxvZy5vcGVuKXsKICAgICAgcmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIu',
  'Y3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBjb25zdCB1cGRhdGU9SlNPTi5zdHJpbmdpZnkoaXRlbXMpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0Lml0ZW1z',
  'KXx8c2V0dGluZ3NWZXJzaW9uIT09KHJlc3VsdC52ZXJzaW9uPz9zZXR0aW5nc1ZlcnNpb24pfHxKU09OLnN0cmluZ2lmeShwcmVmZXJlbmNlcy5sb2cpIT09',
  'SlNPTi5zdHJpbmdpZnkocmVzdWx0LmxvZz8/cHJlZmVyZW5jZXMubG9nKTsKICAgICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgICAgaWYodXBkYXRlJiZk',
  'b2N1bWVudC5hY3RpdmVFbGVtZW50Py5pZCE9PSdzZWFyY2gnKXJlbmRlcigpOwogICAgICBlbHNlIGlmKHVwZGF0ZSYmcm9sZSE9PSdzZXR0aW5ncycpcmVu',
  'ZGVyQ2FyZHMoKTsKICAgICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICB9CiAgfWNhdGNo',
  'KGVycm9yKXtpZihhY2NvdW50KXN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacn+OBp+OBjeOBvuOBm+OCk+OBp+OBl+OBn+OAguWGjeippuihjOOBl+OB',
  'puOBj+OBoOOBleOBhOOAgic7fQogIGZpbmFsbHl7cmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2U7fQogIGlmKG1hbnVhbClmbGFzaChzeW5jU3RhdHVzLnRleHRD',
  'b250ZW50KTsKfQpmdW5jdGlvbiBzaWduT3V0KCl7CiAgYWNjb3VudD1udWxsO2tleT0nJztpdGVtcz1bXTsKICBzZXNzaW9uU3RvcmFnZS5yZW1vdmVJdGVt',
  'KExPR0lOX1NUT1JBR0UpOwogIHRyeXtsb2NhbFN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe30KICBpZihkaWFsb2cu',
  'b3BlbilkaWFsb2cuY2xvc2UoKTthcHAucmVwbGFjZUNoaWxkcmVuKCk7c2hlbGwuaGlkZGVuPXRydWU7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2',
  'JykuaGlkZGVuPXRydWU7Cn0KYXN5bmMgZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0',
  'IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBhY2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9J2FsbCc7CiAgICBxdWVyeT0nJztzdG9yZUZp',
  'bHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTsK',
  'ICAgIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7fWNhdGNoKGVycm9yKXt9CiAgICBzaGVsbC5oaWRkZW49ZmFsc2U7ZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPWZhbHNlOwogICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQo',
  'RGF0ZS5ub3coKSk7CiAgICByZW5kZXIoKTsKICAgIG9wZW5JbXBvcnQoKTsKICAgIHJldHVybiB0cnVlOwogIH1jYXRjaChlcnJvcil7CiAgICBzaWduT3V0',
  'KCk7CiAgICByZXR1cm4gZmFsc2U7CiAgfQp9CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9',
  'PntpZighc2F2aW5nKXtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTtzaWduT3V0KCk7fX0pOwpkb2N1bWVudC5xdWVyeVNlbGVj',
  'dG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3luYyh0cnVlKSk7CnJvbGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQucXVlcnlT',
  'ZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1lfHxzYXZp',
  'bmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9J2FsbCc7cXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7aWYocm9sZT09PSdh',
  'ZG1pbicpb3BlbkltcG9ydCgpOwp9KSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PmFjdGlvbihldmVudCkuY2F0Y2goZXJyb3I9PmZs',
  'YXNoKGVycm9yLm1lc3NhZ2UpKSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQuaWQ9PT0nc2VhcmNoJyl7',
  'cXVlcnk9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlckNhcmRzKCk7fX0pOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxldmVudD0+',
  'ewogIGlmKGV2ZW50LnRhcmdldC5pZD09PSdzdGF0ZScpe2ZpbHRlcj1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyKCk7fQp9KTsKbGV0IGFy',
  'dGVyeU9wZW5pbmc9ZmFsc2U7CmFzeW5jIGZ1bmN0aW9uIG9wZW5BcnRlcnlJbXBvcnQoZnJhZ21lbnQpewogIGlmKGFydGVyeU9wZW5pbmcpcmV0dXJuOwog',
  'IGFydGVyeU9wZW5pbmc9dHJ1ZTsKICBjb25zdCBhY3RpdmU9a2V5OwogIHRyeXsKICAgIGNvbnN0IGRhdGE9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZy',
  'YWdtZW50KTsKICAgIGlmKGFjdGl2ZT09PWtleSYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pcmVuZGVyQXJ0ZXJ5',
  'SW1wb3J0KGZyYWdtZW50LGRhdGEpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7YXJ0ZXJ5T3BlbmluZz1mYWxz',
  'ZTt9Cn0KZnVuY3Rpb24gcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGRhdGEpewogIGNvbnN0IHtwYXlsb2FkLGV4aXN0aW5nLGFzc2lnbm1lbnQsc3Vn',
  'Z2VzdGlvbixjaGFuZ2VkfT1kYXRhOwogIGNvbnN0IGlzTWFudWFsPWFzc2lnbm1lbnQ9PT1udWxsOwogIGNvbnN0IHNhdmVkPW5ldyBNYXAoZXhpc3Rpbmcu',
  'bWFwKHBhcmNlbD0+W3BhcmNlbC5udW1iZXIscGFyY2VsXSkpOwogIGNvbnN0IHJvdXRlU3RvcmVzPWNvbmZpZ3VyZWRQbGFjZXMoKTsKICBjb25zdCByb3V0',
  'ZXM9b3B0aW9ucyhbWycnLCfnmbrpgIHloLTmiYDjgpLpgbjmip4nXSwuLi5yb3V0ZVN0b3Jlcy5tYXAodj0+W3Ysdl0pXSxzdWdnZXN0aW9uPy5zdG9yZT8/',
  'JycpOwogIGNvbnN0IGdldERlZmF1bHQ9KG51bWJlcixpbmRleCk9PmFzc2lnbm1lbnQ/LltudW1iZXItMV0/LltpbmRleF0/PzA7CiAgY29uc3QgcGFyY2Vs',
  'RmllbGRzPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxpbmRleCk9PnsKICAgIGNvbnN0IG51bWJlcj1pbmRleCsxLCByZWNv',
  'cmQ9c2F2ZWQuZ2V0KG51bWJlcik7CiAgICBjb25zdCBxdWFudGl0aWVzPXBheWxvYWQuaXRlbXMubWFwKChpdGVtLGkpPT57CiAgICAgIGNvbnN0IHZhbHVl',
  'PWdldERlZmF1bHQobnVtYmVyLGkpLCBsYWJlbD1lc2MoaXRlbS5sYWJlbCsn77yI5YWoJytpdGVtLnF1YW50aXR5KyfvvIknKTsKICAgICAgaWYoIWlzTWFu',
  'dWFsJiYhdmFsdWUpcmV0dXJuICcnOwogICAgICByZXR1cm4gaXNNYW51YWw/JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0icS0nK251bWJlcisnLScr',
  'aSsnIiB0eXBlPSJudW1iZXIiIG1pbj0iMCIgbWF4PSInK2l0ZW0ucXVhbnRpdHkrJyIgc3RlcD0iMSIgdmFsdWU9IicrdmFsdWUrJyIgcmVxdWlyZWQ+PC9s',
  'YWJlbD4nCiAgICAgICAgOic8bGk+JytsYWJlbCsnIMOXICcrdmFsdWUrJzwvbGk+JzsKICAgIH0pLmpvaW4oJycpOwogICAgY29uc3Qgc3RhdHVzPXJlY29y',
  'ZD8nPHA+55m76Yyy5riI44G/IMK3ICcrZXNjKHN0YXRlc1tyZWNvcmQuc3RhdGVdPz9yZWNvcmQuc3RhdGUpKyc8L3A+JzonPGxhYmVsIGNsYXNzPSJjaGVj',
  'ayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJwYXJjZWwiIHZhbHVlPSInK251bWJlcisnIiBjaGVja2VkPuOBk+OBruiNt+eJqeOCkueZu+mMsjwv',
  'bGFiZWw+JzsKICAgIHJldHVybiAnPGZpZWxkc2V0PjxsZWdlbmQ+6I2354mpICcrbnVtYmVyKycgwrcgJytlc2MocGF5bG9hZC5wYXJjZWxHcm91cElkKyc6',
  'JytudW1iZXIpKyc8L2xlZ2VuZD4nK3N0YXR1cysKICAgICAgKGNoYW5nZWQ/Jyc6aXNNYW51YWw/cXVhbnRpdGllczonPHVsPicrcXVhbnRpdGllcysnPC91',
  'bD4nKSsKICAgICAgKCFjaGFuZ2VkJiYhcmVjb3JkPyc8bGFiZWw+5Luj6KGo5YaZ55yfPHNlbGVjdCBuYW1lPSJwaG90by0nK251bWJlcisnIj48L3NlbGVj',
  'dD48L2xhYmVsPic6JycpKyc8L2ZpZWxkc2V0Pic7CiAgfSkuam9pbignJyk7CiAgY29uc3Qgcm91dGVGaWVsZHM9JzxsYWJlbD7nmbrpgIHloLTmiYA8c2Vs',
  'ZWN0IG5hbWU9InJvdXRlLXN0b3JlIiByZXF1aXJlZD4nK3JvdXRlcysnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+55m66YCB5pa55rOVPHNlbGVjdCBuYW1l',
  'PSJyb3V0ZS1tZXRob2QiIHJlcXVpcmVkPjwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFtbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScs',
  'J3BhdHRlcm5OYW1lJyxwYXlsb2FkLnBhdHRlcm5OYW1lXV0pOwogIGNvbnN0IHN1Ym1pdD1jaGFuZ2VkfHxleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBh',
  'cmNlbENvdW50PycnOnJvdXRlRmllbGRzKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPumBuOOCk+OBoOiNt+eJqeOCkueZu+mMsuOB',
  'meOCizwvYnV0dG9uPic7CiAgY29uc3Qgd2FybmluZz1jaGFuZ2VkPyc8cCBjbGFzcz0iZXJyb3IiPkFydGVyeeOBruaYjue0sOOBjOWIneWbnuS/neWtmOaZ',
  'guOBi+OCieWkieOCj+OCiuOBvuOBl+OBn+OAguaXouWtmOS+nemgvOOBr+S4iuabuOOBjeOBm+OBmuOAgeaui+OCiuOBruiNt+eJqeOBr+eZu+mMsuOBp+OB',
  'jeOBvuOBm+OCk+OAgjwvcD4nOicnOwogIGNvbnN0IGFsbFNhdmVkPSFjaGFuZ2VkJiZleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBhcmNlbENvdW50Pyc8',
  'cCByb2xlPSJzdGF0dXMiPuOBmeOBueOBpuOBruiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmeOAgjwvcD4nOicnOwogIHNob3coJ0FydGVyeeOBi+OCieeZ',
  'uumAgeS+nemgvOOCkueZu+mMsicsJzxwPuWHuuiNt+eVquWPtyAnK2VzYyhwYXlsb2FkLnNvdXJjZU9yZGVySWQpKycgwrcgJytlc2MocGF5bG9hZC5wbGF0',
  'Zm9ybSkrJzwvcD48cCBjbGFzcz0ic3VidGxlIj5BcnRlcnnjga7nmbrpgIHmg4XloLHvvJonK2VzYyhbcGF5bG9hZC5tZXRob2QscGF5bG9hZC5wYXR0ZXJu',
  'TmFtZV0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyDCtyAnKSkrJzwvcD4nK3dhcm5pbmcrYWxsU2F2ZWQrJzxmb3JtPicrcGFyY2VsRmllbGRzK3N1Ym1pdCsn',
  'PC9mb3JtPicpOwogIGlmKCFzdWJtaXQpcmV0dXJuOwogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKSwgcGxhY2U9Zm9ybS5lbGVt',
  'ZW50c1sncm91dGUtc3RvcmUnXSwgbWV0aG9kPWZvcm0uZWxlbWVudHNbJ3JvdXRlLW1ldGhvZCddOwogIGNvbnN0IHF1YW50aXRpZXM9KCk9PmFzc2lnbm1l',
  'bnQ/P0FycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+cGF5bG9hZC5pdGVtcy5tYXAoKF8saSk9Pk51bWJlcihmb3JtLmVs',
  'ZW1lbnRzWydxLScrKG4rMSkrJy0nK2ldLnZhbHVlKSkpOwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29uZmlndXJl',
  'ZE1ldGhvZHMocGxhY2UudmFsdWUpLm1hcCh2YWx1ZT0+W3ZhbHVlLHZhbHVlXSk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn55m66YCB',
  '5pa55rOV44KS6YG45oqeJ10sLi4uY2hvaWNlc10scGxhY2UudmFsdWU9PT1zdWdnZXN0aW9uPy5zdG9yZT9zdWdnZXN0aW9uPy5tZXRob2Q6JycpOwogICAg',
  'aWYoY2hvaWNlcy5sZW5ndGg9PT0xKW1ldGhvZC52YWx1ZT1jaG9pY2VzWzBdWzBdOwogIH07CiAgY29uc3QgdXBkYXRlUGhvdG9zPSgpPT57CiAgICBjb25z',
  'dCBncmlkPXF1YW50aXRpZXMoKTsKICAgIGdyaWQuZm9yRWFjaCgocm93LGluZGV4KT0+ewogICAgICBjb25zdCBzZWxlY3Q9Zm9ybS5lbGVtZW50c1sncGhv',
  'dG8tJysoaW5kZXgrMSldOwogICAgICBpZighc2VsZWN0KXJldHVybjsKICAgICAgY29uc3QgcGhvdG9zPVsuLi5uZXcgTWFwKHBheWxvYWQuaXRlbXMuZmxh',
  'dE1hcCgoaXRlbSxpKT0+cm93W2ldPjAmJml0ZW0ucGhvdG9Vcmw/W1tpdGVtLnBob3RvVXJsLGl0ZW0ubGFiZWxdXTpbXSkpXTsKICAgICAgY29uc3QgY2hv',
  'c2VuPXBob3Rvcy5zb21lKChbdXJsXSk9PnVybD09PXNlbGVjdC52YWx1ZSk/c2VsZWN0LnZhbHVlOnBob3Rvc1swXT8uWzBdPz8nJzsKICAgICAgc2VsZWN0',
  'LmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+WGmeecn+OBquOBlyddLC4uLnBob3Rvc10sY2hvc2VuKTsKICAgIH0pOwogIH07CiAgcGxhY2UuYWRkRXZlbnRM',
  'aXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5u',
  'YW1lPy5zdGFydHNXaXRoKCdxLScpKXVwZGF0ZVBob3RvcygpO30pOwogIHVwZGF0ZU1ldGhvZHMoKTt1cGRhdGVQaG90b3MoKTsKICBoYW5kbGVGb3JtKGFz',
  'eW5jIGN1cnJlbnQ9PnsKICAgIGNvbnN0IG51bWJlcnM9Wy4uLm5ldyBGb3JtRGF0YShjdXJyZW50KS5nZXRBbGwoJ3BhcmNlbCcpXS5tYXAoTnVtYmVyKTsK',
  'ICAgIGNvbnN0IHBob3Rvcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PmZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKG4r',
  'MSldPy52YWx1ZT8/JycpOwogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnYXJ0ZXJ5U2F2ZScs',
  'ZnJhZ21lbnQse251bWJlcnMsYXNzaWdubWVudDpxdWFudGl0aWVzKCksc3RvcmU6cGxhY2UudmFsdWUsbWV0aG9kOm1ldGhvZC52YWx1ZSxwYXR0ZXJuTmFt',
  'ZTpjdXJyZW50LmVsZW1lbnRzLnBhdHRlcm5OYW1lLnZhbHVlLnRyaW0oKSxwaG90b3N9KTsKICAgICAgY29uc3QgY2hhbmdlZElkcz1uZXcgU2V0KHJlc3Vs',
  'dC5jcmVhdGVkLm1hcChpdGVtPT5pdGVtLmlkKSk7CiAgICAgIGl0ZW1zPVsuLi5yZXN1bHQuY3JlYXRlZCwuLi5pdGVtcy5maWx0ZXIoaXRlbT0+IWNoYW5n',
  'ZWRJZHMuaGFzKGl0ZW0uaWQpKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztx',
  'dWVyeT0nJztsaW1pdD0yNDsKICAgICAgZGlkU2F2ZShyZXN1bHQuY3JlYXRlZC5sZW5ndGg/J0FydGVyeeOBrueZuumAgeS+nemgvOOCkicrcmVzdWx0LmNy',
  'ZWF0ZWQubGVuZ3RoKyfku7bnmbvpjLLjgZfjgb7jgZfjgZ8nOifpgbjjgpPjgaDojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZknKTsKICAgICAgY29uc3Qg',
  'YWZ0ZXI9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50KTsKICAgICAgaWYoYWZ0ZXIuZXhpc3RpbmcubGVuZ3RoPT09YWZ0ZXIucGF5bG9hZC5w',
  'YXJjZWxDb3VudCl7cGVuZGluZ0ltcG9ydD1udWxsO2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO30KICAgICAgcmVuZGVyQXJ0',
  'ZXJ5SW1wb3J0KGZyYWdtZW50LGFmdGVyKTsKICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIG9wZW5JbXBvcnQoKXsKICBpZihhY2NvdW50IT09J2Fk',
  'bWluJ3x8cm9sZSE9PSdhZG1pbid8fCFwZW5kaW5nSW1wb3J0fHxkaWFsb2cub3BlbilyZXR1cm47CiAgaWYocGVuZGluZ0ltcG9ydC5zb3VyY2U9PT0nYXJ0',
  'ZXJ5Jyl7b3BlbkFydGVyeUltcG9ydChwZW5kaW5nSW1wb3J0LmZyYWdtZW50KTtyZXR1cm47fQogIGNvbnN0IGRyYWZ0PXBlbmRpbmdJbXBvcnQ7CiAgaWYo',
  'ZHJhZnQubG9hZGluZylyZXR1cm47CiAgZHJhZnQubG9hZGluZz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHN1Z2dlc3Rpb249YXdhaXQgY2FsbCgnaW5zdHJ1',
  'bWVudFJvdXRlJyx7c3RvcmU6ZHJhZnQuc3RvcmUsbWV0aG9kOmRyYWZ0Lm1ldGhvZCxwYXR0ZXJuTmFtZTpkcmFmdC5wYXR0ZXJuTmFtZX0pOwogICAgaWYo',
  'cGVuZGluZ0ltcG9ydD09PWRyYWZ0JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbillZGl0KG51bGwsZHJhZnQsc3Vn',
  'Z2VzdGlvbik7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXtkcmFmdC5sb2FkaW5nPWZhbHNlO30KfQpmdW5jdGlv',
  'biByZWFkSW1wb3J0KHZhbHVlKXsKICBpZih2YWx1ZT8uc3RhcnRzV2l0aCgnYXJ0ZXJ5PScpKXsKICAgIGNvbnN0IGZyYWdtZW50PXZhbHVlLnNsaWNlKCdh',
  'cnRlcnk9Jy5sZW5ndGgpOwogICAgaWYoZnJhZ21lbnQubGVuZ3RoPjE4MDAwKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44GM6ZW344GZ44GO44G+44GZ44CC',
  'Jyk7cmV0dXJuO30KICAgIHRyeXsKICAgICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudChmcmFnbWVudCkpOwogICAgICBpZigh',
  'ZGF0YXx8ZGF0YS5zb3VyY2UhPT0nYXJ0ZXJ5J3x8ZGF0YS52ZXJzaW9uIT09MXx8IUFycmF5LmlzQXJyYXkoZGF0YS5pdGVtcykpdGhyb3cgRXJyb3IoJ2lu',
  'dmFsaWQnKTsKICAgICAgcGVuZGluZ0ltcG9ydD17c291cmNlOidhcnRlcnknLGZyYWdtZW50fTsKICAgICAgb3BlbkltcG9ydCgpOwogICAgfWNhdGNoKGVy',
  'cm9yKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJyk7fQogICAgcmV0dXJuOwogIH0KICBpZigh',
  'dmFsdWU/LnN0YXJ0c1dpdGgoJ2luc3RydW1lbnQ9Jyl8fHZhbHVlLmxlbmd0aD44MDAwKXJldHVybjsKICB0cnl7CiAgICBjb25zdCBkYXRhPUpTT04ucGFy',
  'c2UoZGVjb2RlVVJJQ29tcG9uZW50KHZhbHVlLnNsaWNlKCdpbnN0cnVtZW50PScubGVuZ3RoKSkpOwogICAgaWYoIWRhdGF8fHR5cGVvZiBkYXRhLnNvdXJj',
  'ZU9yZGVySWQhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEuY29kZSE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5uYW1lIT09J3N0cmluZycpdGhyb3cgRXJyb3Io',
  'J+eZuumAgeS+nemgvOOBruW9ouW8j+OBjOeEoeWKueOBp+OBmeOAgicpOwogICAgY29uc3QgaGludD12YWx1ZT0+dHlwZW9mIHZhbHVlPT09J3N0cmluZyc/',
  'dmFsdWUudHJpbSgpLnNsaWNlKDAsMTAwKTonJzsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VPcmRlcklkLGNvZGU6ZGF0',
  'YS5jb2RlLG5hbWU6ZGF0YS5uYW1lLHBsYXRmb3JtOmRhdGEucGxhdGZvcm0sCiAgICAgIHN0b3JlOmhpbnQoZGF0YS5zdG9yZSksbWV0aG9kOmhpbnQoZGF0',
  'YS5tZXRob2QpLHBhdHRlcm5OYW1lOmhpbnQoZGF0YS5wYXR0ZXJuTmFtZSkscGhvdG9Vcmw6c2FmZVVybChkYXRhLnBob3RvVXJsKX07CiAgICBvcGVuSW1w',
  'b3J0KCk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaCgn5qW95Zmo566h55CG44GL44KJ44Gu55m66YCB5L6d6aC844KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn',
  '44GX44Gf44CCJyk7fQp9Cmdvb2dsZS5zY3JpcHQudXJsLmdldExvY2F0aW9uKGFzeW5jICh7aGFzaH0pPT57CiAgaWYoaGFzaD8uc3RhcnRzV2l0aCgnYWNj',
  'ZXNzPScpKXsKICAgIGNvbnN0IHRva2VuPWhhc2guc2xpY2UoJ2FjY2Vzcz0nLmxlbmd0aCk7CiAgICBpZighL15bYS16MC05XXs0MH0kLy50ZXN0KHRva2Vu',
  'KXx8IWF3YWl0IHNpZ25Jbih0b2tlbikpZmxhc2goJ+OCouOCr+OCu+OCuVVSTOOBjOeEoeWKueOBp+OBmeOAgicpOwogICAgcmV0dXJuOwogIH0KICByZWFk',
  'SW1wb3J0KGhhc2gpOwogIGxldCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3Nh',
  'dmVkS2V5PWxvY2FsU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2',
  'ZWRLZXkpOwp9KTsKc2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5l',
  'cigndmlzaWJpbGl0eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
