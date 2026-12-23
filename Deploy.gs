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
function qrRead(key,id,preview=false) {
  const ctx=context_(key);
  const record=find_(ctx.orders,id_(id));
  if(!record?.item.qr||(ctx.role==='worker'&&record.item.state==='cancelled'))throw Error('QR画像がありません。');
  const file=DriveApp.getFileById(record.item.qr);
  const thumb=preview===true?file.getThumbnail():null;
  const blob=thumb&&MIME.includes(thumb.getContentType())?thumb:file.getBlob();
  return {mime:blob.getContentType(),base64:Utilities.base64Encode(blob.getBytes()),thumbnail:blob===thumb};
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
  'Owpjb25zdCBzdGF0ZXMgPSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+eZuumAgeW+heOBoScsZG9uZTon55m66YCB5riI44G/44O75pyq6YCa',
  '55+lJyxub3RpZmllZDon44OV44Oq44Oe44K144Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBp',
  'c1NoaXBwZWQgPSBpdGVtID0+IFsnZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0',
  'aW5nJywncGFja2VkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBk',
  'aWFsb2cgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGljZSA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMn',
  'KTsKY29uc3Qgcm9sZXMgPSBbJ2FkbWluJywnd29ya2VyJywnc2V0dGluZ3MnXTsKLy8gSW5jcmVhc2UgZm9yIGV2ZXJ5IHB1Ymxpc2hlZCBhcHAgdXBkYXRl',
  'IHNvIGFuIGFscmVhZHkgb3BlbiB0YWIga2VlcHMgaXRzIG9yaWdpbmFsIGxhYmVsLgpjb25zdCBBUFBfVkVSU0lPTj0nMjcnOwpjb25zdCBMT0dJTl9TVE9S',
  'QUdFPSdzaGlwcGluZy1wcm9kdWN0aW9uLWtleSc7CmNvbnN0IExPR0lOX1VSTD0naHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6',
  'VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJzsKY29uc3QgYXNXb3JrZXI9',
  'KCk9PmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J3dvcmtlcic7CmNvbnN0IGRhdGUgPSBuZXcgSW50bC5EYXRlVGltZUZvcm1hdCgnamEtSlAnLHtkYXRl',
  'U3R5bGU6J3Nob3J0Jyx0aW1lU3R5bGU6J3Nob3J0J30pOwpsZXQgcGVuZGluZ0ltcG9ydD1udWxsOwpsZXQgaXRlbXM9W10sIHJvbGU9J3dvcmtlcicsIGFj',
  'Y291bnQ9bnVsbCwga2V5PScnLCBzZXR0aW5nc1ZlcnNpb249MCwgcmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2UsIHdyaXRlU2VxdWVuY2U9MDsKbGV0IGZpbHRl',
  'cj0nd2FpdGluZycsIHN0b3JlRmlsdGVyID0gJycsIHF1ZXJ5ID0gJycsIGxpbWl0ID0gMjQ7CmxldCBzYXZpbmcgPSBmYWxzZSwgbm90aWNlVGltZXI7CmNv',
  'bnN0IGVzYyA9IHZhbHVlID0+IFN0cmluZyh2YWx1ZSA/PyAnJykucmVwbGFjZSgvWyY8PiInXS9nLCBjID0+ICh7JyYnOicmYW1wOycsJzwnOicmbHQ7Jywn',
  'Pic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgYnRuID0gKGFjdGlvbixsYWJlbCxzdHlsZT0nJykgPT4gYDxidXR0b24g',
  'dHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0iJHthY3Rpb259IiBjbGFzcz0iJHtzdHlsZX0iPiR7bGFiZWx9PC9idXR0b24+YDsKY29uc3Qgb3B0aW9ucyA9',
  'ICh2YWx1ZXMsY3VycmVudCkgPT4gdmFsdWVzLm1hcCgoW3ZhbHVlLGxhYmVsXSkgPT4gYDxvcHRpb24gdmFsdWU9IiR7ZXNjKHZhbHVlKX0iICR7dmFsdWU9',
  'PT1jdXJyZW50PydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGxhYmVsKX08L29wdGlvbj5gKS5qb2luKCcnKTsKY29uc3Qgbm9ybWFsaXplID0gdmFsdWUgPT4gdmFs',
  'dWUubm9ybWFsaXplKCdORktDJykudG9Mb3dlckNhc2UoKTsKY29uc3QgbmVlZHNRciA9IGl0ZW0gPT4gaXNPcGVuKGl0ZW0pICYmIGl0ZW0uZmxvdy5xckJ5',
  'ICE9PSAnbm9uZScgJiYgIWl0ZW0ucXI7CmNvbnN0IHBlbmRpbmdOb3RpZmljYXRpb249aXRlbT0+aXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0uZmxvdy5z',
  'a2lwTm90aWZpY2F0aW9uOwpjb25zdCBmaWx0ZXJzID0gewogIGFsbDpbJ+OBmeOBueOBpicsICgpID0+IHRydWVdLG9wZW46WyfmnKrnmbrpgIHjgZnjgbnj',
  'gaYnLGlzT3Blbl0sCiAgd2FpdGluZzpbc3RhdGVzLndhaXRpbmcsaT0+aS5zdGF0ZT09PSd3YWl0aW5nJ10scGFja2VkOltzdGF0ZXMucGFja2VkLGk9Pmku',
  'c3RhdGU9PT0ncGFja2VkJ10sCiAgZG9uZTpbc3RhdGVzLmRvbmUscGVuZGluZ05vdGlmaWNhdGlvbl0sbm90aWZpZWQ6W3N0YXRlcy5ub3RpZmllZCxpPT5p',
  'LnN0YXRlPT09J25vdGlmaWVkJ10sCiAgcXI6WydRUuOCs+ODvOODieacqueZu+mMsicsbmVlZHNRcl0sCiAgbm90aWZpY2F0aW9uOlsn55m66YCB6YCa55+l',
  '5pyq5Yem55CGJyxwZW5kaW5nTm90aWZpY2F0aW9uXSxjYW5jZWxsZWQ6W3N0YXRlcy5jYW5jZWxsZWQsaT0+aS5zdGF0ZT09PSdjYW5jZWxsZWQnXQp9Owpj',
  'b25zdCBwb3N0ID0gaXRlbSA9PiBpdGVtLnN0b3JlID09PSAn44Od44K544OI5oqV5Ye9JzsKY29uc3Qgc2FmZVVybCA9IHZhbHVlID0+IHsKICB0cnkge2Nv',
  'bnN0IHVybD1uZXcgVVJMKHZhbHVlKTtyZXR1cm4gWydodHRwOicsJ2h0dHBzOiddLmluY2x1ZGVzKHVybC5wcm90b2NvbCk/dXJsLmhyZWY6Jyc7fQogIGNh',
  'dGNoe3JldHVybiAnJzt9Cn07CmNvbnN0IGJhZGdlcyA9IGl0ZW0gPT4gJzxzcGFuIGNsYXNzPSJiYWRnZSI+JysoaXRlbS5xcj8nUVLnmbvpjLLmuIjjgb8n',
  'Oml0ZW0uZmxvdy5xckJ5PT09J25vbmUnPydRUuS4jeimgSc6J1FS5pyq55m76YyyIMK3ICcrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0pKyc8L3NwYW4+JzsK',
  'Y29uc3QgZGVmYXVsdHMgPSAoKSA9PiAoe3BsYWNlczpbLi4uc3RvcmVzXSxtZXRob2RzOlsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OI',
  'Jywn44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI',
  '44Od44K544OIbWluaSddLGxvZzpbXX0pOwpjb25zdCBxclJvbGVzPXthZG1pbjon566h55CG6ICFJyx3b3JrZXI6J+eZuumAgeaLheW9k+iAhScsbm9uZTon',
  '55m76Yyy5LiN6KaBJ307CmNvbnN0IGRlZmF1bHRGbG93PXN0b3JlPT5zdG9yZT09PSfjg53jgrnjg4jmipXlh70nP3txckJ5Oid3b3JrZXInLHBhY2s6ZmFs',
  'c2V9OntxckJ5OidhZG1pbicscGFjazp0cnVlfTsKY29uc3Qgd2l0aEZsb3c9aXRlbT0+KHsuLi5pdGVtLGZsb3c6aXRlbS5mbG93Pz97Li4uZGVmYXVsdEZs',
  'b3coaXRlbS5zdG9yZSksLi4uKGl0ZW0ucXJSZXF1aXJlZD09PWZhbHNlJiYhcG9zdChpdGVtKT97cXJCeTonbm9uZSd9Ont9KX19KTsKY29uc3QgZmxvd0xh',
  'YmVsPWZsb3c9PihmbG93LnBhY2s/J+eZuumAgeW+heOBoeOCkue1jOeUsSc6J+ebtOaOpeeZuumAgea4iOOBvycpKyhmbG93LnNraXBOb3RpZmljYXRpb24/',
  'J++8iOeZuumAgemAmuefpeS4jeimge+8iSc6JycpOwpjb25zdCBzdGF0ZUxhYmVsPShpdGVtLHN0YXRlPWl0ZW0uc3RhdGUpPT5zdGF0ZT09PSdkb25lJyYm',
  'aXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24/J+eZuumAgea4iOOBv++8iOmAmuefpeS4jeimge+8iSc6c3RhdGVzW3N0YXRlXTsKZnVuY3Rpb24gdW5kb0lu',
  'ZGV4KGl0ZW0pewogIGZvcihjb25zdCBbaW5kZXgsZW50cnldIG9mIChpdGVtLnN0YXR1c0hpc3Rvcnk/P1tdKS5lbnRyaWVzKCkpewogICAgaWYoZW50cnku',
  'a2luZD09PSdyb3V0ZSd8fGVudHJ5LmtpbmQ9PT0nY3JlYXRlJylicmVhazsKICAgIGlmKGVudHJ5LmtpbmQ9PT0nbW92ZScmJiFlbnRyeS5yZXZlcnRlZCl7',
  'CiAgICAgIHJldHVybiBlbnRyeS50bz09PWl0ZW0uc3RhdGUmJihyb2xlPT09J2FkbWluJ3x8ZW50cnkuYnk9PT0nd29ya2VyJ3x8ZW50cnkuYXNXb3JrZXIp',
  'P2luZGV4Oi0xOwogICAgfQogIH0KICByZXR1cm4gLTE7Cn0KbGV0IGhpc3RvcnlPcGVuPWZhbHNlOwpmdW5jdGlvbiByZW5kZXJIaXN0b3J5KCl7CiAgY29u',
  'c3QgdGFyZ2V0PWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzaGlwcGluZy1oaXN0b3J5Jyk7CiAgY29uc3QgZm9ybWF0PShpdGVtLGVudHJ5KT0+ZGF0ZS5m',
  'b3JtYXQoZW50cnkuYXQpKycgwrcgJysoZW50cnkuYnk9PT0nd29ya2VyJz8n55m66YCB5ouF5b2T6ICFJzon566h55CG6ICFJykrJyDCtyAnKwogICAgKGVu',
  'dHJ5LmtpbmQ9PT0nY3JlYXRlJz8n5L6d6aC855m76YyyJzplbnRyeS5raW5kPT09J3JvdXRlJz8n55m66YCB44Or44O844Or44KS5aSJ5pu0JzplbnRyeS5r',
  'aW5kPT09J3VuZG8nPyfnirbmhYvjgpLmiLvjgZknOifnirbmhYvjgpLlpInmm7QnKSsKICAgICcgwrcgJysoZW50cnkuZnJvbT9zdGF0ZUxhYmVsKGl0ZW0s',
  'ZW50cnkuZnJvbSkrJyDihpIgJzonJykrc3RhdGVMYWJlbChpdGVtLGVudHJ5LnRvKTsKICBjb25zdCBncm91cHM9aXRlbXMuZmlsdGVyKGl0ZW09Pml0ZW0u',
  'c3RhdHVzSGlzdG9yeT8ubGVuZ3RoKQogICAgLnNvcnQoKGEsYik9PmIuc3RhdHVzSGlzdG9yeVswXS5hdC1hLnN0YXR1c0hpc3RvcnlbMF0uYXQpOwogIHRh',
  'cmdldC5pbm5lckhUTUw9JzxkZXRhaWxzICcrKGhpc3RvcnlPcGVuPydvcGVuJzonJykrJz48c3VtbWFyeT7nmbrpgIHlsaXmrbTvvIgnK2dyb3Vwcy5sZW5n',
  'dGgrJ+WVhuWTge+8iTwvc3VtbWFyeT4nKwogICAgKGdyb3Vwcy5tYXAoaXRlbT0+ewogICAgICBjb25zdCBhdmFpbGFibGU9dW5kb0luZGV4KGl0ZW0pOwog',
  'ICAgICByZXR1cm4gJzxzZWN0aW9uIGNsYXNzPSJlbnRyeSIgZGF0YS1pZD0iJytlc2MoaXRlbS5pZCkrJyI+PGgyPicrZXNjKGl0ZW0uY29kZSsnIMK3ICcr',
  'aXRlbS5uYW1lKSsnPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrCiAgICAgICAgaXRlbS5zdGF0dXNIaXN0b3J5Lm1hcCgoZW50cnksaSk9Pic8bGk+PHNw',
  'YW4+Jytlc2MoZm9ybWF0KGl0ZW0sZW50cnkpKSsoZW50cnkucmV2ZXJ0ZWQ/JyDCtyDlj5bmtojmuIjjgb8nOicnKSsnPC9zcGFuPicrCiAgICAgICAgICAo',
  'ZW50cnkua2luZD09PSdtb3ZlJyYmIWVudHJ5LnJldmVydGVkPyc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgY2xhc3M9ImRhbmdlciIgZGF0YS1hY3Rpb249InVu',
  'ZG8iIGRhdGEtaW5kZXg9IicraSsnIicrCiAgICAgICAgICAgIChhdmFpbGFibGU9PT1pPycnOicgZGlzYWJsZWQgdGl0bGU9IuW+jOe2muOBruaTjeS9nOOC',
  'kuWFiOOBq+WPluOCiua2iOOBl+OBpuOBj+OBoOOBleOBhCInKSsnPuWJiumZpDwvYnV0dG9uPic6JycpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPjwvc2Vj',
  'dGlvbj4nOwogICAgfSkuam9pbignJyl8fCc8cD7nmbrpgIHlsaXmrbTjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz4nOwogIGNvbnN0',
  'IGRldGFpbHM9dGFyZ2V0LnF1ZXJ5U2VsZWN0b3IoJ2RldGFpbHMnKTsKICBkZXRhaWxzLmFkZEV2ZW50TGlzdGVuZXIoJ3RvZ2dsZScsKCk9PntpZihkZXRh',
  'aWxzLmlzQ29ubmVjdGVkKWhpc3RvcnlPcGVuPWRldGFpbHMub3Blbjt9KTsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCfl',
  'roXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn',
  '44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jj',
  'g53jgrnjg4htaW5pJ10KXS5mbGF0TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9k',
  'LC4uLmRlZmF1bHRGbG93KHN0b3Jlc1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9',
  'OwpmdW5jdGlvbiBjYXJkKGl0ZW0pewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2Fu',
  'Y2VsbGVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS',
  '55m76YyyJykpOwogIGlmKCFpdGVtLnNhbXBsZSYmKChyb2xlPT09J2FkbWluJyYmaXNPcGVuKGl0ZW0pKXx8KHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0',
  'ZT09PSdkb25lJyYmIWl0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9uKSkpIGFjdGlvbnMucHVzaChidG4oJ2xpbmUnLCdMSU5F44Gn5YWx5pyJJykpOwogIGlm',
  'KGl0ZW0ucXImJml0ZW0uc3RhdGUhPT0ncGFja2VkJyYmKHJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpKSBhY3Rpb25zLnB1c2go',
  'YnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6JykpOwogIGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1c2go',
  'YnRuKCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICBpZihpdGVtLnN0YXRlPT09J3BhY2tlZCd8fCghaXRlbS5mbG93LnBhY2smJml0ZW0u',
  'c3RhdGU9PT0nd2FpdGluZycpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumAgeWujOS6hu+8iFFS5pyq55m7',
  '6Yyy77yJPC9idXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICBpZihyb2xlPT09J2FkbWluJyYm',
  'aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4oJ2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J2Rv',
  'bmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pIGFjdGlvbnMucHVzaChidG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycs',
  'J3ByaW1hcnknKSk7CiAgICBpZihpc09wZW4oaXRlbSkpIGFjdGlvbnMucHVzaChidG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+ODqycsJ2RhbmdlcicpKTsK',
  'ICB9CiAgY29uc3QgY29udHJvbHM9YWN0aW9uczsKICByZXR1cm4gYDxhcnRpY2xlIGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0ZW0uaWR9Ij48ZGl2IGNs',
  'YXNzPSJsaW5lIj48c3BhbiBjbGFzcz0iYmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtzdGF0ZUxhYmVsKGl0ZW0pfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxl',
  'Ij4ke2VzYyhpdGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICAke2l0ZW0uZXh0ZXJuYWw/LnNvdXJjZT09PSdhcnRlcnknP2A8cCBjbGFzcz0ic3VidGxlIj5B',
  'cnRlcnkgJHtlc2MoaXRlbS5leHRlcm5hbC5zb3VyY2VPcmRlcklkKX0gwrcg6I2354mpICR7ZXNjKGl0ZW0uZXh0ZXJuYWwucGFyY2VsSWQpfTwvcD5gOicn',
  'fQogIDxkaXYgY2xhc3M9ImxpbmUiPjxoMj4ke2VzYyhpdGVtLm5hbWUpfSR7aXRlbS5zYW1wbGU/JyA8c3BhbiBjbGFzcz0iYmFkZ2UiPuOCteODs+ODl+OD',
  'qzwvc3Bhbj4nOicnfTwvaDI+JHtpdGVtLnN0YXRlPT09J3BhY2tlZCcmJml0ZW0ucXI/JzxidXR0b24gY2xhc3M9InFyLXByZXZpZXciIGRhdGEtYWN0aW9u',
  'PSJxciIgYXJpYS1sYWJlbD0i55m66YCB55SoUVLjgrPjg7zjg4njgpLmi6HlpKciPjxpbWcgYWx0PSIiIHdpZHRoPSI3MiIgaGVpZ2h0PSI3MiIgaGlkZGVu',
  'PjxzcGFuPlFS44KS6KGo56S6PC9zcGFuPjwvYnV0dG9uPic6Jyd9PC9kaXY+JHtzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpP2A8cCBjbGFzcz0icGhvdG8iPjxh',
  'IGhyZWY9IiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfSIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciI+JHtlc2Moc2Fm',
  'ZVVybChpdGVtLnBob3RvVXJsKSl9PC9hPjwvcD5gOiIifTxkaXY+JHtlc2MoaXRlbS5zdG9yZSl9IMK3ICR7ZXNjKGl0ZW0ubWV0aG9kKX08L2Rpdj48ZGl2',
  'IGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0ucGxhdGZvcm0pfSR7aXRlbS5sb2NhdGlvbiA/IGAgwrcg5L+d566h5aC05omAICR7ZXNjKGl0ZW0ubG9jYXRp',
  'b24pfWAgOiAnJ308L2Rpdj4KICAke2l0ZW0ucGF0dGVybk5hbWUgPyBgPGRpdiBjbGFzcz0ic3VidGxlIj7pgIHmlpnjg5Hjgr/jg7zjg7MgJHtlc2MoaXRl',
  'bS5wYXR0ZXJuTmFtZSl9PC9kaXY+YCA6ICcnfSR7aXRlbS5pbnN0cnVjdGlvbnMgPyBgPHAgY2xhc3M9Imluc3RydWN0aW9ucyI+JHtlc2MoaXRlbS5pbnN0',
  'cnVjdGlvbnMpfTwvcD5gIDogJyd9PGRpdiBjbGFzcz0iYmFkZ2VzIj4ke2JhZGdlcyhpdGVtKX08L2Rpdj48ZGl2IGNsYXNzPSJhY3Rpb25zIj4ke2NvbnRy',
  'b2xzLmpvaW4oJycpfTwvZGl2PjwvYXJ0aWNsZT5gOwp9CmZ1bmN0aW9uIHZpc2libGVJdGVtcygpe3JldHVybiBpdGVtczt9CmZ1bmN0aW9uIHJlbmRlcigp',
  'ewogIGZvcihjb25zdCBuYW1lIG9mIHJvbGVzKXsKICAgIGNvbnN0IHRhYj1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKTsKICAgIHRhYi5oaWRk',
  'ZW49YWNjb3VudCE9PSdhZG1pbic7CiAgICB0YWIuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhyb2xlPT09bmFtZSkpOwogIH0KICBkb2N1',
  'bWVudC5xdWVyeVNlbGVjdG9yKCcjYWN0b3InKS50ZXh0Q29udGVudD1hc1dvcmtlcigpPyfnmbrpgIHmi4XlvZPogIXnlLvpnaLvvIjnrqHnkIbogIXvvIkn',
  'OmFjY291bnQ9PT0nYWRtaW4nPyfnrqHnkIbogIUnOifnmbrpgIHmi4XlvZPogIUnOwogIGlmKHJvbGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygp',
  'O3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdxcicsJ25vdGlmaWNhdGlvbiddOlsn',
  'd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnXTsKICBjb25zdCBmaWx0ZXJLZXlzID0gWydhbGwnLCdvcGVuJywuLi5jb3VudGVyS2V5cywnbm90aWZpZWQnLCdj',
  'YW5jZWxsZWQnXTsKICBhcHAuaW5uZXJIVE1MID0gYDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfnmbrpgIHnrqHnkIYnOifn',
  'mbrpgIHjgZnjgovllYblk4EnfTwvaDE+JHtyb2xlPT09J2FkbWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73liqAnLCdwcmltYXJ5Jyk6',
  'Jyd9PC9kaXY+CiAgPGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249InN0YXQiIGRhdGEtZmls',
  'dGVyPSIke2tleX0iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlzaWJsZUl0ZW1zKCkuZmls',
  'dGVyKGZpbHRlcnNba2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ryb25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9InBsYWNlcyIg',
  'cm9sZT0iZ3JvdXAiIGFyaWEtbGFiZWw9IueZuumAgeWFiCI+JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChbLi4ucHJlZmVyZW5jZXMu',
  'cGxhY2VzLC4uLml0ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5tYXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1dHRvbiBkYXRhLWFjdGlv',
  'bj0icGxhY2UiIGRhdGEtcGxhY2U9IicrZXNjKHZhbHVlKSsnIiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUpKyciPicrZXNjKGxhYmVs',
  'KSsnPC9idXR0b24+Jykuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5cGU9InNlYXJjaCIgYXJp',
  'YS1sYWJlbD0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgdmFsdWU9',
  'IiR7ZXNjKHF1ZXJ5KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBhcmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0ZXJLZXlzLm1hcChrZXk9',
  'PltrZXksZmlsdGVyc1trZXldWzBdXSksZmlsdGVyKX08L3NlbGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1YnRsZSIgYXJpYS1saXZl',
  'PSJwb2xpdGUiPjwvcD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9vbHMiPjwvZGl2PjxzZWN0',
  'aW9uIGlkPSJzaGlwcGluZy1oaXN0b3J5IiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjwvc2VjdGlvbj4KYDsKICByZW5kZXJDYXJkcygpOwp9CmZ1',
  'bmN0aW9uIHJlbmRlclNldHRpbmdzKCl7CiAgY29uc3QgYWN0aW9ucz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93biddLm1hcCgoZGlyZWN0aW9uLGluZGV4',
  'KT0+ewogICAgY29uc3QgZGlzYWJsZWQ9aSsoaW5kZXg/MTotMSk8MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2VzW2tleV0ubGVuZ3RoOwogICAgY29u',
  'c3QgbmFtZT1sYWJlbCsn44KSJysoaW5kZXg/J+S4iyc6J+S4iicpKyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0',
  'YS1hY3Rpb249InNldHRpbmdzLScrZGlyZWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2krJyIgYXJpYS1sYWJlbD0iJytlc2Mo',
  'bmFtZSkrJyIgdGl0bGU9IicrZXNjKG5hbWUpKyciJysoZGlzYWJsZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/J+KGkyc6J+KGkScpKyc8L2J1dHRv',
  'bj4nOwogIH0pLmpvaW4oJycpK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLGtleSxpLCfliYrp',
  'maQnKTsKICBjb25zdCBuYW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48dWwgY2xhc3M9ImNhdGFs',
  'b2ciPicrcHJlZmVyZW5jZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrYWN0aW9ucyhrZXksaSx2YWx1',
  'ZSkrJzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCBy',
  'b3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLm1hcCgocixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2Qp',
  'Kyc8L3N0cm9uZz48YnI+UVLvvJonK3FyUm9sZXNbci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrYWN0aW9ucygncm91dGVzJyxpLHIu',
  'c3RvcmUrJ+ODuycrci5tZXRob2QpKyc8L2xpPicpLmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChlPT4nPGRpdiBjbGFzcz0i',
  'ZW50cnkiPicrZXNjKGRhdGUuZm9ybWF0KGUuYXQpKSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFwcC5pbm5lckhUTUw9Jzxo',
  'MT7oqK3lrpo8L2gxPjxwIGNsYXNzPSJzdWJ0bGUiPuOCouODl+ODquODkOODvOOCuOODp+ODsyB2JytBUFBfVkVSU0lPTisnPC9wPjxkaXYgY2xhc3M9ImNh',
  'cmRzIj4nK25hbWVzKCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48c2VjdGlvbiBjbGFz',
  'cz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOBqOOBq1FS55m76Yyy',
  '5ouF5b2T44Go6YCy44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+JytzZXR0aW5nQnV0',
  'dG9uKCdlZGl0Jywncm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0iY2FyZCBzZXR0aW5n',
  'cy1yb3V0ZXMiPjxzdW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5PicrKGxvZ3N8fCc8cD7m',
  'k43kvZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxo',
  'Mj7jgqLjgq/jgrvjgrlVUkw8L2gyPicrYnRuKCdhY2Nlc3MtbGlua3MnLCfjgqLjgq/jgrvjgrlVUkzjgpLooajnpLonKSsnPC9zZWN0aW9uPic7CiAgY29u',
  'c3QgY291bnQ9aXRlbXMuZmlsdGVyKGl0ZW09Pml0ZW0uc2FtcGxlKS5sZW5ndGg7CiAgYXBwLmluc2VydEFkamFjZW50SFRNTCgnYmVmb3JlZW5kJywnPHNl',
  'Y3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44K144Oz44OX44Or44OH44O844K/77yIJytjb3VudCsn5Lu277yJPC9oMj4nKwogICAg',
  'KGNvdW50PDIwP2J0bignc2FtcGxlLWFkZCcsJ+OCteODs+ODl+ODq+OCkjIw5Lu244Gr44GZ44KLJyk6JycpKyhjb3VudD9idG4oJ3NhbXBsZS1kZWxldGUn',
  'LCfjgrXjg7Pjg5fjg6vjgpLliYrpmaQnLCdkYW5nZXInKTonJykrJzwvc2VjdGlvbj4nKwogICAgJzxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJv',
  'dXRlcyI+PGgyPueZuumAgeOBruWvvuW/nOihqDwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nKyhwcmVmZXJlbmNlcy5tYXBwaW5ncz8/W10pLm1hcCgobSxp',
  'KT0+CiAgICAgICc8bGk+PHNwYW4+Jytlc2MoKG0uc291cmNlPT09J2FydGVyeSc/J0FydGVyeSc6J+alveWZqCcpKycgwrcgJytbbS5mcm9tTWV0aG9kLG0u',
  'cGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgLyAnKSsnIOKGkiAnK20uc3RvcmUrJyAvICcrbS5tZXRob2QpKyc8L3NwYW4+JysKICAgICAg',
  'c2V0dGluZ0J1dHRvbignZWRpdCcsJ21hcHBpbmdzJyxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLCdtYXBwaW5ncycsaSwn5YmK6ZmkJykr',
  'JzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLC0xLCflr77lv5zjgpLov73liqAnKSsnPC9zZWN0aW9u',
  'PicpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0ZVNhbXBsZURhdGEob3BlcmF0aW9uKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBjb25zdCBy',
  'ZXN1bHQ9YXdhaXQgY2FsbCgndXBkYXRlU2FtcGxlJyxvcGVyYXRpb24pOwogICAgaWYocmVzdWx0LmFkZGVkKWl0ZW1zPVsuLi5yZXN1bHQuYWRkZWQsLi4u',
  'aXRlbXNdOwogICAgZWxzZSBpdGVtcz1pdGVtcy5maWx0ZXIoaXRlbT0+IXJlc3VsdC5yZW1vdmVkLmluY2x1ZGVzKGl0ZW0uaWQpKTsKICAgIGRpZFNhdmUo',
  'cmVzdWx0LmFkZGVkPyfjgrXjg7Pjg5fjg6vjgpLov73liqDjgZfjgb7jgZfjgZ8nOifjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZfjgb7jgZfjgZ8nKTsKICB9',
  'KTsKfQphc3luYyBmdW5jdGlvbiBzaG93QWNjZXNzTGlua3MoKXsKICBjb25zdCBhY3RpdmU9a2V5OwogIGNvbnN0IGxpbmtzPWF3YWl0IGNhbGwoJ2FjY2Vz',
  'c0xpbmtzJyk7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nc2V0dGluZ3MnfHxhY3RpdmUhPT1rZXkpcmV0dXJuOwogIGNvbnN0IGZpZWxkPShs',
  'YWJlbCx0b2tlbik9Pic8bGFiZWw+JytsYWJlbCsnPGlucHV0IHR5cGU9InRleHQiIHJlYWRvbmx5IHZhbHVlPSInK2VzYyhMT0dJTl9VUkwrJyNhY2Nlc3M9',
  'Jyt0b2tlbikrJyI+PC9sYWJlbD4nOwogIHNob3coJ+OCouOCr+OCu+OCuVVSTCcsJzxwPuS9v+OBhuS6uuOBruW9ueWJsuOBq+WQiOOBhlVSTOOCkuWFseac',
  'ieOBl+OBpuOBj+OBoOOBleOBhOOAgjwvcD4nK2ZpZWxkKCfnrqHnkIbogIXnlKgnLGxpbmtzLmFkbWluKStmaWVsZCgn55m66YCB5ouF5b2T6ICF55SoJyxs',
  'aW5rcy53b3JrZXIpKTsKICBmb3IoY29uc3QgaW5wdXQgb2YgZGlhbG9nLnF1ZXJ5U2VsZWN0b3JBbGwoJ2lucHV0JykpaW5wdXQuYWRkRXZlbnRMaXN0ZW5l',
  'cignZm9jdXMnLCgpPT5pbnB1dC5zZWxlY3QoKSk7Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4g',
  'JzxidXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdzLScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFi',
  'ZWwrJzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBkYXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBj',
  'b25zdCBiYXNlPXByZWZlcmVuY2VzOwogIGlmKGtleT09PSdtYXBwaW5ncycpcmV0dXJuIGVkaXRNYXBwaW5nKGJhc2UsTnVtYmVyKGJ1dHRvbi5kYXRhc2V0',
  'LmluZGV4KSxhY3Rpb24pOwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1saXN0W2lu',
  'ZGV4XTsKICBjb25zdCBsYWJlbD17cGxhY2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vjg7zjg6sn',
  'fVtrZXldOwogIGNvbnN0IGZpZWxkPWtleT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0KT0+Y29t',
  'bWl0KGNoYW5nZXMsdGV4dCxiYXNlKTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93bicpewogICAgY29uc3Qg',
  'dGFyZ2V0PWluZGV4KyhhY3Rpb249PT0nc2V0dGluZ3MtdXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5sZW5ndGh8fCFlbnRyeSly',
  'ZXR1cm47CiAgICBjb25zdCBzb3J0ZWQ9Wy4uLmxpc3RdOwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0ZWRbdGFyZ2V0XSxzb3J0',
  'ZWRbaW5kZXhdXTsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7QnKTsKICB9CiAgaWYoYWN0',
  'aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1ldGhvZDpl',
  'bnRyeTsKICAgIGNvbnN0IGNoYW5nZXM9e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMnKWNoYW5n',
  'ZXMucm91dGVzPWJhc2Uucm91dGVzLmZpbHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlvbihsYWJlbCsn44KS5YmK',
  '6ZmkJywnPHA+Jytlc2ModGl0bGUpKyc8L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL44KJ5aSW44GX44G+44GZ',
  '44CC55m76Yyy5riI44G/44Gu5L6d6aC844Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9',
  'PnBlcnNpc3QoY2hhbmdlcyxsYWJlbCsn44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJlcGxhY2U9dmFsdWU9Pmlu',
  'ZGV4PDA/Wy4uLmxpc3QsdmFsdWVdOmxpc3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRlcycpewogICAgaWYoIXBy',
  'ZWZlcmVuY2VzLnBsYWNlcy5sZW5ndGh8fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m66YCB5aC05omA44Go55m6',
  '6YCB5pa55rOV44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0RmxvdyhwcmVmZXJlbmNl',
  'cy5wbGFjZXNbMF0pOwogICAgY29uc3QgZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5zdG9yZSxwcmVmZXJlbmNl',
  'cy5wbGFjZXNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAgICBjb25zdCBzdGVwPShs',
  'YWJlbCxuYW1lLGNoZWNrZWQscmVxdWlyZWQ9ZmFsc2UpPT4nPGxhYmVsIGNsYXNzPSJjaGVjayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSInK25h',
  'bWUrJyInKyhjaGVja2VkPycgY2hlY2tlZCc6JycpKyhyZXF1aXJlZD8nIGRpc2FibGVkJzonJykrJz4nK2xhYmVsKyhyZXF1aXJlZD8n77yI5b+F6aCI77yJ',
  'JzonJykrJzwvbGFiZWw+JzsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxm',
  'b3JtPicrZmllbGRzKyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxj',
  'dXJyZW50LnFyQnkpKyc8L3NlbGVjdD48L2xhYmVsPjxmaWVsZHNldD48bGVnZW5kPuOCueODhuODvOOCv+OCueOBrumAsuOBv+aWuTwvbGVnZW5kPicrCiAg',
  'ICAgIHN0ZXAoc3RhdGVzLndhaXRpbmcsJ3dhaXRpbmcnLHRydWUsdHJ1ZSkrc3RlcChzdGF0ZXMucGFja2VkLCdwYWNrJyxjdXJyZW50LnBhY2spK3N0ZXAo',
  'J+eZuumAgea4iOOBvycsJ2RvbmUnLHRydWUsdHJ1ZSkrc3RlcChmaWx0ZXJzLm5vdGlmaWNhdGlvblswXSwnbm90aWZ5JywhY3VycmVudC5za2lwTm90aWZp',
  'Y2F0aW9uKSsKICAgICAgJzwvZmllbGRzZXQ+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zv',
  'cm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwog',
  'ICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJv',
  'dyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRl',
  'PXtzdG9yZTp2YWx1ZXMuc3RvcmUsbWV0aG9kOnZhbHVlcy5tZXRob2QscXJCeTp2YWx1ZXMucXJCeSxwYWNrOmZvcm0uZWxlbWVudHMucGFjay5jaGVja2Vk',
  'LAogICAgICAgIC4uLighZm9ybS5lbGVtZW50cy5ub3RpZnkuY2hlY2tlZD97c2tpcE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVy',
  'c2lzdCh7cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRo',
  'b2QpOwogICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicr',
  'bGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9u',
  'IGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNv',
  'bnN0IHZhbHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09',
  'PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9',
  'ZW50cnk/YmFzZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4g',
  'cGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQpmdW5jdGlvbiBlZGl0',
  'TWFwcGluZyhiYXNlLGluZGV4LGFjdGlvbil7CiAgY29uc3QgbWFwcGluZ3M9YmFzZS5tYXBwaW5ncz8/W10sIGVudHJ5PW1hcHBpbmdzW2luZGV4XTsKICBj',
  'b25zdCBzYXZlPW5leHQ9PmNvbW1pdCh7bWFwcGluZ3M6bmV4dH0sJ+WvvuW/nOihqOOCkuabtOaWsOOBl+OBvuOBl+OBnycsey4uLmJhc2UsbWFwcGluZ3N9',
  'KTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25maXJtQWN0aW9uKCflr77lv5zjgpLliYrpmaQnLCc8cD7jgZPjga7lr77lv5zj',
  'gpLliYrpmaTjgZfjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+c2F2ZShtYXBwaW5ncy5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCkpKTsKICAg',
  'IHJldHVybjsKICB9CiAgY29uc3Qgcm91dGVzPWJhc2Uucm91dGVzOwogIGlmKCFyb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHjg6vj',
  'g7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBzaG93KCfnmbrpgIHjga7lr77lv5zooagnLCc8Zm9ybT48bGFiZWw+6YCj5pC65YWD',
  'PHNlbGVjdCBuYW1lPSJzb3VyY2UiPicrb3B0aW9ucyhbWydpbnN0cnVtZW50Jywn5qW95Zmo44Ki44OX44OqJ10sWydhcnRlcnknLCdBcnRlcnknXV0sZW50',
  'cnk/LnNvdXJjZT8/J2luc3RydW1lbnQnKSsnPC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoWwogICAgWyflhYPjga7nmbrpgIHmlrnms5UnLCdmcm9t',
  'TWV0aG9kJyxlbnRyeT8uZnJvbU1ldGhvZF0sWyflhYPjga7pgIHmlpnjg5Hjgr/jg7zjg7MnLCdwYXR0ZXJuTmFtZScsZW50cnk/LnBhdHRlcm5OYW1lXV0p',
  'KwogICAgJzxsYWJlbD7nmbrpgIHnrqHnkIbjga7nmbrpgIHloLTmiYDjg7vnmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlIiByZXF1aXJlZD4nK29w',
  'dGlvbnMoW1snJywn6YG45oqe44GX44Gm44GP44Gg44GV44GEJ10sLi4ucm91dGVzLm1hcCgocixpKT0+W1N0cmluZyhpKSxyLnN0b3JlKycgLyAnK3IubWV0',
  'aG9kXSldLAogICAgICBTdHJpbmcocm91dGVzLmZpbmRJbmRleChyPT5yLnN0b3JlPT09ZW50cnk/LnN0b3JlJiZyLm1ldGhvZD09PWVudHJ5Py5tZXRob2Qp',
  'KSkrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7',
  'CiAgaGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB7c291cmNlLGZyb21NZXRob2QscGF0dGVybk5hbWUscm91dGV9PU9iamVjdC5mcm9tRW50cmllcyhu',
  'ZXcgRm9ybURhdGEoZm9ybSkpOwogICAgY29uc3Qge3N0b3JlLG1ldGhvZH09cm91dGVzW051bWJlcihyb3V0ZSldOwogICAgY29uc3QgdmFsdWU9e3NvdXJj',
  'ZSxmcm9tTWV0aG9kOmZyb21NZXRob2QudHJpbSgpLHBhdHRlcm5OYW1lOnBhdHRlcm5OYW1lLnRyaW0oKSxzdG9yZSxtZXRob2R9OwogICAgcmV0dXJuIHNh',
  'dmUoZW50cnk/bWFwcGluZ3MubWFwKChtLGkpPT5pPT09aW5kZXg/dmFsdWU6bSk6Wy4uLm1hcHBpbmdzLHZhbHVlXSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJl',
  'bmRlckNhcmRzKCl7CiAgY29uc3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0',
  'ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRl',
  'bS5jb2RlKycgJytpdGVtLm5hbWUpLmluY2x1ZGVzKHNlYXJjaCkpCiAgICAuc29ydCgoYSxiKT0+TnVtYmVyKCEhYi5zYW1wbGUpLU51bWJlcighIWEuc2Ft',
  'cGxlKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5x',
  'dWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJl',
  'bXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5l',
  'ckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu2',
  '77yJYCkgOiAnJzsKICByZW5kZXJIaXN0b3J5KCk7CiAgbG9hZFFyUHJldmlld3MoKTsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENv',
  'bnRlbnQ9dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0n',
  'JywzMzAwKTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2',
  'IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9k',
  'eX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZv',
  'KGl0ZW0pe3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5j',
  'dGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7',
  'Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQg',
  'bmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywn',
  'bmFtZScsJ21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFj',
  'ZXM9KCk9PnByZWZlcmVuY2VzLnBsYWNlcy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3Jl',
  'KSk7CmNvbnN0IGNvbmZpZ3VyZWRNZXRob2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRob2RzLmZpbHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5z',
  'b21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRob2QpKTsKZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rp',
  'b24pewogIGNvbnN0IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr',
  '6Kit5a6a44Gn55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsu',
  'Li5jb25maWd1cmVkUGxhY2VzKCksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0',
  'b3JlOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon',
  '55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJj',
  'ZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3Jt',
  'RmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5w',
  'bGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKHgucGxhdGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrp',
  'gIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn',
  '55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0',
  'ZXJuTmFtZV0sWyfllYblk4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIkn',
  'LCdsb2NhdGlvbicseC5sb2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeOD',
  'ou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMp',
  'fTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5g',
  'KTsKICBjb25zdCBwbGFjZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9y',
  'KCdbbmFtZT1tZXRob2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09',
  'PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9k',
  'LnZhbHVlKTsKICBjb25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZp',
  'ZXcnKS50ZXh0Q29udGVudD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBk',
  'YXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5s',
  'ZW5ndGghPT0xKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0',
  'aG9kKTsKICAgIGNvbnN0IHNlbGVjdGVkPWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3Vn',
  'Z2VzdGlvbj8ubWV0aG9kOnVuZGVmaW5lZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZd',
  'KSxzZWxlY3RlZCk7CiAgICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRo',
  'b2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRo',
  'b2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5m',
  'cm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3Rv',
  'cmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9y',
  'ZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOB',
  'leOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjj',
  'go/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxw',
  'YWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOB',
  'ryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYo',
  'aXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4u',
  'LnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzpp',
  'dGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9',
  'OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRP',
  'cmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI',
  '44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44Gf',
  'Jyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwog',
  'ICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73l',
  'iqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRl',
  'cigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBm',
  'b3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0',
  'dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7',
  'CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJy',
  'b3IpewogICAgICBjb25zdCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cu',
  'b3BlbilkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsKICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0K',
  'ICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFBy',
  'b21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFu',
  'ZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4u',
  'LmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxh',
  'c2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNr',
  'KCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06',
  'J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAogIHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7Mn',
  'LGxvY2F0aW9uOifkv53nrqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m6',
  '6YCB44Or44O844Or44O744K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHm',
  'lrnms5XkuIDopqcnLHJvdXRlczon55m66YCB44Or44O844Or5LiA6KanJyxtYXBwaW5nczon55m66YCB44Gu5a++5b+c6KGoJyxxcjonUVLnlLvlg48nfTsK',
  'ZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0',
  'aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUp',
  'CiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdyE9PSdvYmplY3QnP3Jvdzpyb3cuc291cmNlP1tyb3cuc291cmNlLHJvdy5mcm9tTWV0aG9kLHJvdy5w',
  'YXR0ZXJuTmFtZSxyb3cuc3RvcmUscm93Lm1ldGhvZF0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyAvICcpOnJvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycg',
  'LyAnK3FyUm9sZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpKS5qb2luKCfjgIEnKQogICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5l',
  'ckhUTUw9JzxoMz7liKXjga7nq6/mnKvjgafmm7TmlrDjgZXjgozjgb7jgZfjgZ88L2gzPjxwPumgheebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOC',
  'k+OBp+OBj+OBoOOBleOBhOOAgjwvcD4nCiAgICArZmllbGRzLm1hcChmaWVsZD0+JzxsYWJlbD4nK2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxl',
  'Y3Q+PG9wdGlvbiB2YWx1ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLmrovjgZk8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLp',
  'gannlKg8L29wdGlvbj48L3NlbGVjdD48L2xhYmVsPicKICAgICAgKyhmaWVsZD09PSdyb3V0ZSc/JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumA',
  'geODq+ODvOODq+OCkumBqeeUqOOBmeOCi+OBqOaiseWMheW+heOBoeOBq+aIu+OCiuOAgeeZu+mMsua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CC',
  'PC9wPicKICAgICAgICA6ZmllbGQ9PT0ncXInPyc8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDjga5RUueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WD',
  'j+OBruOBqeOBoeOCieOCkuaui+OBmeOBi+mBuOaKnuOBl+OBvuOBmeOAgjwvcD4nCiAgICAgICAgOic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2Vz',
  'YyhkZXNjcmliZShsYXRlc3RbZmllbGRdKSkrJzxicj7oh6rliIbvvJonK2VzYyhkZXNjcmliZShtaW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAg',
  'ICArJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9ImJ1dHRvbiI+6YG45oqe44KS6YGp55SoPC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignLmVycm9yJykuYmVmb3JlKHNlY3Rpb24pOwogIHNlY3Rpb24ucXVlcnlTZWxlY3Rvcignc2VsZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21p',
  'c2UocmVzb2x2ZT0+ewogICAgY29uc3QgZGlzbWlzc2VkPSgpPT57c2VjdGlvbi5yZW1vdmUoKTtyZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZl',
  'bnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCx7b25jZTp0cnVlfSk7CiAgICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9',
  'PnsKICAgICAgY29uc3QgY2hvaWNlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLnNlY3Rpb24ucXVlcnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2Vs',
  'ZWN0LGluZGV4KT0+W2ZpZWxkc1tpbmRleF0sc2VsZWN0LnZhbHVlXSkpOwogICAgICBkaWFsb2cucmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21p',
  'c3NlZCk7CiAgICAgIHNlY3Rpb24ucmVtb3ZlKCk7CiAgICAgIHJlc29sdmUoY2hvaWNlcyk7CiAgICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9',
  'KGJhc2UsdmFsdWVzKT0+T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5lbnRyaWVzKHZhbHVlcykuZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJp',
  'bmdpZnkoYmFzZVtmaWVsZF0/PycnKSE9PUpTT04uc3RyaW5naWZ5KHZhbHVlPz8nJykpKTsKYXN5bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxi',
  'YXNlKXsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGJhc2UsY2hhbmdlcyk7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9y',
  'ZT1PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmtleXMocGF0Y2gpLm1hcChmaWVsZD0+W2ZpZWxkLGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7',
  'CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYo',
  'IXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgc2V0dGluZ3NWZXJzaW9uPXJlc3BvbnNlLnZlcnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnBy',
  'ZWZlcmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlk',
  'U2F2ZShPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoP3RleHQ6J+acgOaWsOOBruioreWumuOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVy',
  'bjsKICAgICAgfQogICAgICBpZighZGlhbG9nLm9wZW4pc2hvdygn6Kit5a6a44Gu56u25ZCI44KS6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9',
  'YXdhaXQgY29uZmxpY3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNwb25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVy',
  'bjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxl',
  'dGUgcGF0Y2hbZmllbGRdOwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5',
  'bmMgZnVuY3Rpb24gc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtmbG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdl',
  'ZEZpZWxkcyhpdGVtLGVkaXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVtfTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVl',
  'KXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJl',
  'Zm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0',
  'aD8n55m66YCB5L6d6aC844KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0',
  'dXJuOwogICAgICB9CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25mbGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZp',
  'bHRlcihmaWVsZD0+ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2QnKTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdh',
  'aXQgY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3Qg',
  'ZmllbGQgb2YgZmllbGRzKXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScpewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxl',
  'dGUgcGF0Y2guc3RvcmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAgICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRo',
  'b2Q9ZWRpdGFibGUubWV0aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1lIG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24n',
  'LCdxclJldmlzaW9uJ10pYmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFtZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxk',
  'XT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0K',
  'ICAgICAgfQogICAgfQogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5p',
  'ZCE9PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVt',
  'LHRleHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9wZXJhdGlvbj09PSd0cmFuc2l0aW9uJ3x8b3BlcmF0aW9uPT09J3VuZG8nKXsK',
  'ICAgIHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICAgIGNvbnN0IHNhdmVkPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVt',
  'LnZlcnNpb24se2lkOml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0ZSxoaXN0b3J5SW5kZXg6aXRlbS5oaXN0b3J5SW5kZXh9LG9wZXJhdGlvbixiZWZvcmUsYXNX',
  'b3JrZXIoKSk7CiAgICAgICAgY29uc3QgZGVzdGluYXRpb249c2F2ZWQuc3RhdGU9PT0nZG9uZScmJnJvbGU9PT0nYWRtaW4nPydub3RpZmljYXRpb24nOnNh',
  'dmVkLnN0YXRlOwogICAgICAgIGlmKCFmaWx0ZXJzW2ZpbHRlcl1bMV0oc2F2ZWQpKWZpbHRlcj1maWx0ZXJzW2Rlc3RpbmF0aW9uXT8uWzFdKHNhdmVkKT9k',
  'ZXN0aW5hdGlvbjonYWxsJzsKICAgICAgICBhY2NlcHRJdGVtKHNhdmVkLHRleHQpOwogICAgICB9KTsKICAgIH1jYXRjaChlcnJvcil7CiAgICAgIGlmKGVy',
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
  'dGVtLnFyUmV2aXNpb259OwogICAgICB9CiAgICB9KTsKICB9KTsKfQpjb25zdCBxckNhY2hlPW5ldyBNYXAoKTsKbGV0IHByZXZpZXdHZW5lcmF0aW9uPTA7',
  'CmZ1bmN0aW9uIGNhY2hlZFFyKGl0ZW0scHJldmlldyl7CiAgY29uc3QgY2FjaGVLZXk9aXRlbS5pZCsnOicraXRlbS5xclJldmlzaW9uKyc6JytwcmV2aWV3',
  'OwogIGlmKHFyQ2FjaGUuaGFzKGNhY2hlS2V5KSlyZXR1cm4gcXJDYWNoZS5nZXQoY2FjaGVLZXkpOwogIGNvbnN0IHJlcXVlc3Q9Y2FsbCgncXJSZWFkJyxp',
  'dGVtLmlkLHByZXZpZXcpLnRoZW4ocmVzdWx0PT57CiAgICBpZighWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJl',
  'c3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK44G+44Gb44KT44CCJyk7CiAgICByZXR1cm4ge3VybDonZGF0',
  'YTonK3Jlc3VsdC5taW1lKyc7YmFzZTY0LCcrcmVzdWx0LmJhc2U2NCx0aHVtYm5haWw6cmVzdWx0LnRodW1ibmFpbH07CiAgfSkuY2F0Y2goZXJyb3I9Pntp',
  'ZihxckNhY2hlLmdldChjYWNoZUtleSk9PT1yZXF1ZXN0KXFyQ2FjaGUuZGVsZXRlKGNhY2hlS2V5KTt0aHJvdyBlcnJvcjt9KTsKICBpZihxckNhY2hlLnNp',
  'emU+PTI0KXFyQ2FjaGUuZGVsZXRlKHFyQ2FjaGUua2V5cygpLm5leHQoKS52YWx1ZSk7CiAgcXJDYWNoZS5zZXQoY2FjaGVLZXkscmVxdWVzdCk7CiAgcmV0',
  'dXJuIHJlcXVlc3Q7Cn0KZnVuY3Rpb24gbG9hZFFyUHJldmlld3MoKXsKICBjb25zdCBnZW5lcmF0aW9uPSsrcHJldmlld0dlbmVyYXRpb247CiAgY29uc3Qg',
  'YnV0dG9ucz1bLi4uYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJy5xci1wcmV2aWV3JyldOwogIGxldCBpbmRleD0wOwogIGFzeW5jIGZ1bmN0aW9uIG5leHQoKXsK',
  'ICAgIHdoaWxlKGluZGV4PGJ1dHRvbnMubGVuZ3RoJiZnZW5lcmF0aW9uPT09cHJldmlld0dlbmVyYXRpb24pewogICAgICBjb25zdCBidXR0b249YnV0dG9u',
  'c1tpbmRleCsrXTsKICAgICAgY29uc3QgaXRlbT1pdGVtcy5maW5kKHJvdz0+cm93LmlkPT09YnV0dG9uLmNsb3Nlc3QoJ2FydGljbGUnKS5kYXRhc2V0Lmlk',
  'KTsKICAgICAgaWYoIWl0ZW0pY29udGludWU7CiAgICAgIHRyeXsKICAgICAgICBjb25zdCB7dXJsfT1hd2FpdCBjYWNoZWRRcihpdGVtLHRydWUpOwogICAg',
  'ICAgIGlmKCFidXR0b24uaXNDb25uZWN0ZWQpY29udGludWU7CiAgICAgICAgY29uc3QgaW1nPWJ1dHRvbi5xdWVyeVNlbGVjdG9yKCdpbWcnKTsKICAgICAg',
  'ICBpbWcuc3JjPXVybDsKICAgICAgICBpbWcuc3R5bGUub2JqZWN0Rml0PSdjb250YWluJzsKICAgICAgICBpbWcuaGlkZGVuPWZhbHNlOwogICAgICAgIGJ1',
  'dHRvbi5xdWVyeVNlbGVjdG9yKCdzcGFuJykuaGlkZGVuPXRydWU7CiAgICAgIH1jYXRjaChlcnJvcil7fQogICAgfQogIH0KICBmb3IobGV0IGxhbmU9MDts',
  'YW5lPE1hdGgubWluKDMsYnV0dG9ucy5sZW5ndGgpO2xhbmUrKyluZXh0KCk7Cn0KYXN5bmMgZnVuY3Rpb24gaW1hZ2UoaXRlbSxidXR0b24pewogIHNob3co',
  'J+eZuumAgeeUqFFS44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+PGlt',
  'ZyBhbHQ9IueZuumAgeeUqFFS44Kz44O844OJIiBoaWRkZW4+Jyk7CiAgY29uc3QgaGVhZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRs',
  'ZScpOwogIGNvbnN0IGltZz1kaWFsb2cucXVlcnlTZWxlY3RvcignaW1nJyk7CiAgY29uc3Qgc3RhdHVzPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1z',
  'dGF0dXNdJyk7CiAgY29uc3QgY2FjaGVkPWJ1dHRvbj8ucXVlcnlTZWxlY3RvcignaW1nJyk7CiAgaWYoY2FjaGVkJiYhY2FjaGVkLmhpZGRlbil7aW1nLnNy',
  'Yz1jYWNoZWQuc3JjO2ltZy5oaWRkZW49ZmFsc2U7c3RhdHVzLmhpZGRlbj10cnVlO30KICB0cnl7CiAgICBjb25zdCBwcmV2aWV3PXFyQ2FjaGUuZ2V0KGl0',
  'ZW0uaWQrJzonK2l0ZW0ucXJSZXZpc2lvbisnOnRydWUnKTsKICAgIGNvbnN0IGluaXRpYWw9cHJldmlldz9hd2FpdCBwcmV2aWV3LmNhdGNoKCgpPT5udWxs',
  'KTpudWxsOwogICAgY29uc3QgcmVzdWx0PWluaXRpYWwmJiFpbml0aWFsLnRodW1ibmFpbD9pbml0aWFsOmF3YWl0IGNhY2hlZFFyKGl0ZW0sZmFsc2UpOwog',
  'ICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpbWcuc3JjPXJlc3VsdC51cmw7aW1nLmhpZGRlbj1mYWxzZTtz',
  'dGF0dXMuaGlkZGVuPXRydWU7CiAgfWNhdGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcuaXNDb25uZWN0ZWQpe3N0YXR1cy5oaWRkZW49dHJ1ZTtkaWFsb2cu',
  'cXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9ZXJyb3IubWVzc2FnZTt9CiAgfQp9CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbGljaycs',
  'ZXZlbnQ9PntpZihldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uPWNsb3NlXScpJiYhc2F2aW5nKWRpYWxvZy5jbG9zZSgpO30pOwpkaWFsb2cu',
  'YWRkRXZlbnRMaXN0ZW5lcignY2FuY2VsJyxldmVudD0+e2lmKHNhdmluZylldmVudC5wcmV2ZW50RGVmYXVsdCgpO30pOwpjb25zdCB0cmFuc2l0aW9ucz17',
  'CiAgcGFjazpbJ3BhY2tlZCcsJ+aiseWMheWujOS6hicsJ+aiseWMheWujOS6huOBq+OBmeOCiyddLAogIHNoaXA6Wydkb25lJywn55m66YCB5a6M5LqG44Gu',
  '56K66KqNJywn55m66YCB5a6M5LqG44Gr44GZ44KLJ10sCiAgbm90aWZ5Olsnbm90aWZpZWQnLCfnmbrpgIHpgJrnn6Xjga7norroqo0nLCfpgJrnn6XmuIjj',
  'gb/jgavjgZnjgosnXSwKICBjYW5jZWw6WydjYW5jZWxsZWQnLCfnmbrpgIHkvp3poLzjga7jgq3jg6Pjg7Pjgrvjg6snLCfjgq3jg6Pjg7Pjgrvjg6vjgZnj',
  'gosnXQp9Owphc3luYyBmdW5jdGlvbiBhY3Rpb24oZXZlbnQpewogIGNvbnN0IGJ1dHRvbj1ldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uXScp',
  'OwogIGlmKCFidXR0b258fHNhdmluZylyZXR1cm47CiAgY29uc3QgbmFtZT1idXR0b24uZGF0YXNldC5hY3Rpb247CiAgY29uc3QgaXRlbT1pdGVtcy5maW5k',
  'KGk9PmkuaWQ9PT1idXR0b24uY2xvc2VzdCgnW2RhdGEtaWRdJyk/LmRhdGFzZXQuaWQpOwogIGlmKG5hbWU9PT0nc3RhdCcpe2ZpbHRlcj1idXR0b24uZGF0',
  'YXNldC5maWx0ZXI7bGltaXQ9MjQ7cmVuZGVyKCk7YXBwLnF1ZXJ5U2VsZWN0b3IoYFtkYXRhLWZpbHRlcj0iJHtmaWx0ZXJ9Il1gKS5mb2N1cygpO3JldHVy',
  'bjt9CiAgaWYobmFtZT09PSdtb3JlJyl7bGltaXQrPTI0O3JlbmRlckNhcmRzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3BsYWNlJyl7CiAgICBzdG9yZUZp',
  'bHRlcj1idXR0b24uZGF0YXNldC5wbGFjZTtsaW1pdD0yNDsKICAgIGZvcihjb25zdCBjaG9pY2Ugb2YgYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJ1tkYXRhLWFj',
  'dGlvbj1wbGFjZV0nKSljaG9pY2Uuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhjaG9pY2U9PT1idXR0b24pKTsKICAgIHJlbmRlckNhcmRz',
  'KCk7cmV0dXJuOwogIH0KICBpZihuYW1lLnN0YXJ0c1dpdGgoJ3NldHRpbmdzLScpKXthd2FpdCB1cGRhdGVTZXR0aW5nKGJ1dHRvbik7cmV0dXJuO30KICBp',
  'ZihuYW1lPT09J2FjY2Vzcy1saW5rcycpe2F3YWl0IHNob3dBY2Nlc3NMaW5rcygpO3JldHVybjt9CiAgaWYobmFtZT09PSdzYW1wbGUtYWRkJyl7YXdhaXQg',
  'dXBkYXRlU2FtcGxlRGF0YSgnYWRkJyk7cmV0dXJuO30KICBpZihuYW1lPT09J3NhbXBsZS1kZWxldGUnKXsKICAgIGNvbmZpcm1BY3Rpb24oJ+OCteODs+OD',
  'l+ODq+OCkuWJiumZpCcsJzxwPuOCteODs+ODl+ODq+OBruS+nemgvOOBqOWxpeattOOCkuWJiumZpOOBl+OBvuOBmeOAgjwvcD4nLCfjgrXjg7Pjg5fjg6vj',
  'gpLliYrpmaTjgZnjgosnLCgpPT51cGRhdGVTYW1wbGVEYXRhKCdkZWxldGUnKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRpdCgp',
  'O3JldHVybjt9CiAgaWYoIWl0ZW0pcmV0dXJuOwogIGlmKG5hbWU9PT0nZWRpdCcpe2VkaXQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3FyJyl7aW1h',
  'Z2UoaXRlbSxidXR0b24pO3JldHVybjt9CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1cGxvYWQn',
  'JiZpdGVtLmZsb3cucXJCeT09PXJvbGUpe3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5kbycpewogICAgY29uc3QgaGlzdG9yeUluZGV4',
  'PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCk7CiAgICBpZihoaXN0b3J5SW5kZXg9PT11bmRvSW5kZXgoaXRlbSkpewogICAgICBjb25zdCBwcmV2aW91',
  'cz1pdGVtLnN0YXR1c0hpc3RvcnlbaGlzdG9yeUluZGV4XS5mcm9tOwogICAgICBjb25maXJtQWN0aW9uKCfnmbrpgIHmk43kvZzjgpLlj5bjgormtojjgZkn',
  'LGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOBk+OBruaTjeS9nOOCkuWPluOCiua2iOOBl+OAgeOAjCR7c3RhdGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7j',
  'gZnjgII8L3A+YCwn5Y+W44KK5raI44GZJywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3VzLGhpc3RvcnlJbmRleH0sJ+aTjeS9nOOCkuWPluOCiua2',
  'iOOBl+OBvuOBl+OBnycsJ3VuZG8nLGl0ZW0pKTsKICAgIH0KICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdzaGlwJyYmbmVlZHNRcihpdGVtKSl7Zmxh',
  'c2goJ+WFiOOBqycrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0rJ+OBjFFS55S75YOP44KS55m76Yyy44GX44Gm44GP44Gg44GV44GEJyk7cmV0dXJuO30KICBj',
  'b25zdCBbbmV4dCx0aXRsZSxsYWJlbF09dHJhbnNpdGlvbnNbbmFtZV07CiAgaWYobmFtZT09PSdwYWNrJyl7YXdhaXQgcHV0KHsuLi5pdGVtLHN0YXRlOm5l',
  'eHR9LCfnmbrpgIHlvoXjgaHjgavjgZfjgb7jgZfjgZ8nLCd0cmFuc2l0aW9uJyxpdGVtKTtyZXR1cm47fQogIGNvbnN0IHByb21wdD1uYW1lPT09J25vdGlm',
  'eSc/J+iyqeWjsuOCteOCpOODiOOBp+eZuumAgemAmuefpeOCkumAgeS/oea4iOOBv+OBp+OBmeOBi++8nyc6bmFtZT09PSdzaGlwJz8ocG9zdChpdGVtKT8n',
  '44GT44Gu5ZWG5ZOB44KS44Od44K544OI44Gr5oqV5Ye944GX44G+44GX44Gf44GL77yfJzon44GT44Gu5ZWG5ZOB44Gu55m66YCB44Gv5a6M5LqG44GX44G+',
  '44GX44Gf44GL77yfJyk6J+OBk+OBrueZuumAgeS+nemgvOOCkuOCreODo+ODs+OCu+ODq+OBl+OBvuOBmeOBi++8nyc7CiAgY29uZmlybUFjdGlvbih0aXRs',
  'ZSxgJHtpdGVtSW5mbyhpdGVtKX08cD4ke3Byb21wdH08L3A+YCxsYWJlbCwoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LGAke3N0YXRlTGFiZWwoaXRl',
  'bSxuZXh0KX3jgavjgZfjgb7jgZfjgZ9gLCd0cmFuc2l0aW9uJyxpdGVtKSk7Cn0KY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxs',
  'Jyk7CmNvbnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7',
  'CiAgaXRlbXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsK',
  'ICBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpLC4uLnJlc3VsdC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZz8/W119',
  'Owp9CmFzeW5jIGZ1bmN0aW9uIHN5bmMobWFudWFsPWZhbHNlKXsKICBpZighYWNjb3VudHx8c2F2aW5nfHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9w',
  'ZW4pcmV0dXJuOwogIGNvbnN0IHNlcXVlbmNlPXdyaXRlU2VxdWVuY2UsIGFjdGl2ZUtleT1rZXk7CiAgcmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7',
  'CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGlmKGFjY291bnQmJmFjdGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0',
  'ZVNlcXVlbmNlJiYhc2F2aW5nJiYhZGlhbG9nLm9wZW4pewogICAgICByZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAg',
  'ICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0o',
  'cmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQu',
  'bG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/',
  'LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5j',
  'U3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3lu',
  'Y1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAg',
  'ZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNp',
  'Z25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdOwogIHByZXZpZXdHZW5lcmF0aW9uKys7cXJDYWNoZS5jbGVhcigpOwogIHNlc3Npb25T',
  'dG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgdHJ5e2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJv',
  'cil7fQogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49dHJ1ZTsKICBkb2N1bWVudC5x',
  'dWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZTsKICB0cnl7CiAgICBj',
  'b25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50O2ZpbHRlcj0nd2FpdGluZyc7',
  'CiAgICBxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVt',
  'KExPR0lOX1NUT1JBR0Usa2V5KTsKICAgIHRyeXtsb2NhbFN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7fWNhdGNoKGVycm9yKXt9CiAgICBz',
  'aGVsbC5oaWRkZW49ZmFsc2U7ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPWZhbHNlOwogICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n',
  '5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICByZW5kZXIoKTsKICAgIG9wZW5JbXBvcnQoKTsKICAgIHJldHVybiB0cnVlOwogIH1jYXRj',
  'aChlcnJvcil7CiAgICBzaWduT3V0KCk7CiAgICByZXR1cm4gZmFsc2U7CiAgfQp9CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVu',
  'dExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTtzaWduT3V0KCk7fX0p',
  'Owpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3luYyh0cnVlKSk7CnJvbGVzLmZvckVhY2go',
  'bmFtZT0+ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57CiAgaWYoYWNjb3VudCE9PSdhZG1p',
  'bid8fHJvbGU9PT1uYW1lfHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9J3dhaXRpbmcnO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0',
  'PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rp',
  'b24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZl',
  'bnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50',
  'TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0',
  'PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBp',
  'ZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3',
  'YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYm',
  'IWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBm',
  'aW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9h',
  'ZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25z',
  'dCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1',
  'cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2',
  'LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5b',
  'aW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBj',
  'b25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwogICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRl',
  'bSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0',
  'eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlu',
  'cHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVl',
  'PSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcn',
  'KTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsn',
  'PC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tl',
  'ZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNj',
  'KHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRp',
  'ZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0i',
  'cGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRz',
  'PSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVs',
  'PueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnj',
  'g5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhp',
  'c3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7p',
  'gbjjgpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnj',
  'ga7mmI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovj',
  'gorjga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3Ro',
  'PT09cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+Jzon',
  'JzsKICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklk',
  'KSsnIMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxv',
  'YWQubWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9y',
  'bT4nK3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9y',
  'KCdmb3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25z',
  'dCBxdWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMu',
  'bWFwKChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAg',
  'ICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVy',
  'SFRNTD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOCkumBuOaKniddLC4uLmNob2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3Vn',
  'Z2VzdGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2ljZXMubGVuZ3RoPT09MSltZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVw',
  'ZGF0ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1xdWFudGl0aWVzKCk7CiAgICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qg',
  'c2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGluZGV4KzEpXTsKICAgICAgaWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4u',
  'bmV3IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0ZW0saSk9PnJvd1tpXT4wJiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVs',
  'XV06W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90b3Muc29tZSgoW3VybF0pPT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3Nb',
  'MF0/LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9',
  'KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcs',
  'ZXZlbnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3RhcnRzV2l0aCgncS0nKSl1cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRl',
  'UGhvdG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJyZW50PT57CiAgICBjb25zdCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxs',
  'KCdwYXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25zdCBwaG90b3M9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5m',
  'b3JtLmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFsdWU/PycnKTsKICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0',
  'PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50LHtudW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhv',
  'ZDptZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVudC5lbGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0',
  'IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRlZC5tYXAoaXRlbT0+aXRlbS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4u',
  'aXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhhcyhpdGVtLmlkKSldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0',
  'ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7n',
  'mbrpgIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxlbmd0aCsn5Lu255m76Yyy44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI',
  '44G/44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5n',
  'Lmxlbmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291bnQpe3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwg',
  'e30sICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxhZnRlcik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1w',
  'b3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBl',
  'bmRpbmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29wZW5BcnRlcnlJbXBvcnQocGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBk',
  'cmFmdD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0LmxvYWRpbmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdn',
  'ZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0ZScse3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJh',
  'ZnQucGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJbXBvcnQ9PT1kcmFmdCYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9n',
  'Lm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24pOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQu',
  'bG9hZGluZz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVhZEltcG9ydCh2YWx1ZSl7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25z',
  'dCBmcmFnbWVudD12YWx1ZS5zbGljZSgnYXJ0ZXJ5PScubGVuZ3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQ',
  'ulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOAgicpO3JldHVybjt9CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25l',
  'bnQoZnJhZ21lbnQpKTsKICAgICAgaWYoIWRhdGF8fGRhdGEuc291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRh',
  'dGEuaXRlbXMpKXRocm93IEVycm9yKCdpbnZhbGlkJyk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9w',
  'ZW5JbXBvcnQoKTsKICAgIH1jYXRjaChlcnJvcil7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicp',
  'O30KICAgIHJldHVybjsKICB9CiAgaWYoIXZhbHVlPy5zdGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5',
  'ewogICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlm',
  'KCFkYXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklkIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFt',
  'ZSE9PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHkvp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIGNvbnN0IGhpbnQ9dmFsdWU9',
  'PnR5cGVvZiB2YWx1ZT09PSdzdHJpbmcnP3ZhbHVlLnRyaW0oKS5zbGljZSgwLDEwMCk6Jyc7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRh',
  'dGEuc291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxuYW1lOmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRhLnBsYXRmb3JtLAogICAgICBzdG9yZTpoaW50KGRh',
  'dGEuc3RvcmUpLG1ldGhvZDpoaW50KGRhdGEubWV0aG9kKSxwYXR0ZXJuTmFtZTpoaW50KGRhdGEucGF0dGVybk5hbWUpLHBob3RvVXJsOnNhZmVVcmwoZGF0',
  'YS5waG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOC',
  'kuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihhc3luYyAoe2hhc2h9KT0+ewog',
  'IGlmKGhhc2g/LnN0YXJ0c1dpdGgoJ2FjY2Vzcz0nKSl7CiAgICBjb25zdCB0b2tlbj1oYXNoLnNsaWNlKCdhY2Nlc3M9Jy5sZW5ndGgpOwogICAgaWYoIS9e',
  'W2EtejAtOV17NDB9JC8udGVzdCh0b2tlbil8fCFhd2FpdCBzaWduSW4odG9rZW4pKWZsYXNoKCfjgqLjgq/jgrvjgrlVUkzjgYznhKHlirnjgafjgZnjgIIn',
  'KTsKICAgIHJldHVybjsKICB9CiAgcmVhZEltcG9ydChoYXNoKTsKICBsZXQgc2F2ZWRLZXk9c2Vzc2lvblN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdF',
  'KTsKICBpZighc2F2ZWRLZXkpe3RyeXtzYXZlZEtleT1sb2NhbFN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe319CiAgaWYo',
  'c2F2ZWRLZXkpYXdhaXQgc2lnbkluKHNhdmVkS2V5KTsKfSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7',
  'CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0',
  'PjwvYm9keT48L2h0bWw+Cg=='
].join('');
