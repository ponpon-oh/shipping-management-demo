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
  'IHNvIGFuIGFscmVhZHkgb3BlbiB0YWIga2VlcHMgaXRzIG9yaWdpbmFsIGxhYmVsLgpjb25zdCBBUFBfVkVSU0lPTj0nMjYnOwpjb25zdCBMT0dJTl9TVE9S',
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
  'O3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRp',
  'b24nXTpbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJ107CiAgY29uc3QgZmlsdGVyS2V5cyA9IFsnYWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlm',
  'aWVkJywnY2FuY2VsbGVkJ107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDE+JHtyb2xlPT09J2FkbWluJz8n55m66YCB566h',
  '55CGJzon55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdhZG1pbic/YnRuKCdhZGQnLCfvvIsg55m66YCB5L6d6aC844KS6L+95YqgJywncHJp',
  'bWFyeScpOicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2NvdW50ZXJLZXlzLm1hcChrZXk9PmA8YnV0dG9uIGRhdGEtYWN0aW9uPSJzdGF0IiBk',
  'YXRhLWZpbHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09a2V5fSI+JHtmaWx0ZXJzW2tleV1bMF19PHN0cm9uZz4ke3Zpc2libGVJdGVt',
  'cygpLmZpbHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0cm9uZz48L2J1dHRvbj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJw',
  'bGFjZXMiIHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgiPiR7W1snJywn5YWo55m66YCB5YWIJ10sLi4uWy4uLm5ldyBTZXQoWy4uLnByZWZl',
  'cmVuY2VzLnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0ubWFwKHY9Plt2LHZdKV0ubWFwKChbdmFsdWUsbGFiZWxdKT0+JzxidXR0b24gZGF0',
  'YS1hY3Rpb249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkrJyIgYXJpYS1wcmVzc2VkPSInKyhzdG9yZUZpbHRlcj09PXZhbHVlKSsnIj4nK2Vz',
  'YyhsYWJlbCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImZpbHRlcnMiPjxpbnB1dCBpZD0ic2VhcmNoIiB0eXBlPSJzZWFy',
  'Y2giIGFyaWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiBwbGFjZWhvbGRlcj0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIi',
  'IHZhbHVlPSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIgYXJpYS1sYWJlbD0i55m66YCB54q25rOBIj4ke29wdGlvbnMoZmlsdGVyS2V5cy5t',
  'YXAoa2V5PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9zZWxlY3Q+PC9kaXY+CiAgPHAgaWQ9InJlc3VsdHMiIGNsYXNzPSJzdWJ0bGUiIGFy',
  'aWEtbGl2ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNzPSJjYXJkcyI+PC9kaXY+PGRpdiBpZD0ibW9yZSIgY2xhc3M9InRvb2xzIj48L2Rp',
  'dj48c2VjdGlvbiBpZD0ic2hpcHBpbmctaGlzdG9yeSIgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48L3NlY3Rpb24+CmA7CiAgcmVuZGVyQ2FyZHMo',
  'KTsKfQpmdW5jdGlvbiByZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IGFjdGlvbnM9KGtleSxpLGxhYmVsKT0+Wyd1cCcsJ2Rvd24nXS5tYXAoKGRpcmVjdGlv',
  'bixpbmRleCk9PnsKICAgIGNvbnN0IGRpc2FibGVkPWkrKGluZGV4PzE6LTEpPDB8fGkrKGluZGV4PzE6LTEpPj1wcmVmZXJlbmNlc1trZXldLmxlbmd0aDsK',
  'ICAgIGNvbnN0IG5hbWU9bGFiZWwrJ+OCkicrKGluZGV4PyfkuIsnOifkuIonKSsn44G456e75YuVJzsKICAgIHJldHVybiAnPGJ1dHRvbiB0eXBlPSJidXR0',
  'b24iIGRhdGEtYWN0aW9uPSJzZXR0aW5ncy0nK2RpcmVjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpKyciIGFyaWEtbGFiZWw9',
  'IicrZXNjKG5hbWUpKyciIHRpdGxlPSInK2VzYyhuYW1lKSsnIicrKGRpc2FibGVkPycgZGlzYWJsZWQnOicnKSsnPicrKGluZGV4PyfihpMnOifihpEnKSsn',
  'PC9idXR0b24+JzsKICB9KS5qb2luKCcnKStzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXks',
  'aSwn5YmK6ZmkJyk7CiAgY29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2VjdGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwvaDI+PHVsIGNsYXNz',
  'PSJjYXRhbG9nIj4nK3ByZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4nK2FjdGlvbnMoa2V5',
  'LGksdmFsdWUpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9zZWN0aW9uPic7CiAg',
  'Y29uc3Qgcm91dGVzPXByZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIsaSk9Pic8bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsnIMK3ICcrZXNjKHIu',
  'bWV0aG9kKSsnPC9zdHJvbmc+PGJyPlFS77yaJytxclJvbGVzW3IucXJCeV0rJyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK2FjdGlvbnMoJ3JvdXRl',
  'cycsaSxyLnN0b3JlKyfjg7snK3IubWV0aG9kKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5tYXAoZT0+JzxkaXYg',
  'Y2xhc3M9ImVudHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsKICBhcHAuaW5uZXJI',
  'VE1MPSc8aDE+6Kit5a6aPC9oMT48cCBjbGFzcz0ic3VidGxlIj7jgqLjg5fjg6rjg5Djg7zjgrjjg6fjg7MgdicrQVBQX1ZFUlNJT04rJzwvcD48ZGl2IGNs',
  'YXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMoJ21ldGhvZHMnLCfnmbrpgIHmlrnms5UnKSsnPC9kaXY+PHNlY3Rp',
  'b24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844OrPC9oMj48cD7nmbrpgIHloLTmiYDjg7vmlrnms5XjgZTjgajjgatR',
  'UueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48dWwgY2xhc3M9ImNhdGFsb2ciPicrcm91dGVzKyc8L3VsPicrc2V0',
  'dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/veWKoCcpKyc8L3NlY3Rpb24+PGRldGFpbHMgY2xhc3M9ImNhcmQg',
  'c2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVuY2VzLmxvZy5sZW5ndGgrJ+S7tu+8iTwvc3VtbWFyeT4nKyhsb2dz',
  'fHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91',
  'dGVzIj48aDI+44Ki44Kv44K744K5VVJMPC9oMj4nK2J0bignYWNjZXNzLWxpbmtzJywn44Ki44Kv44K744K5VVJM44KS6KGo56S6JykrJzwvc2VjdGlvbj4n',
  'OwogIGNvbnN0IGNvdW50PWl0ZW1zLmZpbHRlcihpdGVtPT5pdGVtLnNhbXBsZSkubGVuZ3RoOwogIGFwcC5pbnNlcnRBZGphY2VudEhUTUwoJ2JlZm9yZWVu',
  'ZCcsJzxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCteODs+ODl+ODq+ODh+ODvOOCv++8iCcrY291bnQrJ+S7tu+8iTwvaDI+',
  'JysKICAgIChjb3VudDwyMD9idG4oJ3NhbXBsZS1hZGQnLCfjgrXjg7Pjg5fjg6vjgpIyMOS7tuOBq+OBmeOCiycpOicnKSsoY291bnQ/YnRuKCdzYW1wbGUt',
  'ZGVsZXRlJywn44K144Oz44OX44Or44KS5YmK6ZmkJywnZGFuZ2VyJyk6JycpKyc8L3NlY3Rpb24+JysKICAgICc8c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0',
  'aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjga7lr77lv5zooag8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JysocHJlZmVyZW5jZXMubWFwcGluZ3M/P1tdKS5t',
  'YXAoKG0saSk9PgogICAgICAnPGxpPjxzcGFuPicrZXNjKChtLnNvdXJjZT09PSdhcnRlcnknPydBcnRlcnknOifmpb3lmagnKSsnIMK3ICcrW20uZnJvbU1l',
  'dGhvZCxtLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbignIC8gJykrJyDihpIgJyttLnN0b3JlKycgLyAnK20ubWV0aG9kKSsnPC9zcGFuPicr',
  'CiAgICAgIHNldHRpbmdCdXR0b24oJ2VkaXQnLCdtYXBwaW5ncycsaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJywnbWFwcGluZ3MnLGksJ+WJ',
  'iumZpCcpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ21hcHBpbmdzJywtMSwn5a++5b+c44KS6L+95YqgJykrJzwv',
  'c2VjdGlvbj4nKTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGVTYW1wbGVEYXRhKG9wZXJhdGlvbil7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAg',
  'Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3VwZGF0ZVNhbXBsZScsb3BlcmF0aW9uKTsKICAgIGlmKHJlc3VsdC5hZGRlZClpdGVtcz1bLi4ucmVzdWx0LmFk',
  'ZGVkLC4uLml0ZW1zXTsKICAgIGVsc2UgaXRlbXM9aXRlbXMuZmlsdGVyKGl0ZW09PiFyZXN1bHQucmVtb3ZlZC5pbmNsdWRlcyhpdGVtLmlkKSk7CiAgICBk',
  'aWRTYXZlKHJlc3VsdC5hZGRlZD8n44K144Oz44OX44Or44KS6L+95Yqg44GX44G+44GX44GfJzon44K144Oz44OX44Or44KS5YmK6Zmk44GX44G+44GX44Gf',
  'Jyk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gc2hvd0FjY2Vzc0xpbmtzKCl7CiAgY29uc3QgYWN0aXZlPWtleTsKICBjb25zdCBsaW5rcz1hd2FpdCBjYWxs',
  'KCdhY2Nlc3NMaW5rcycpOwogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J3NldHRpbmdzJ3x8YWN0aXZlIT09a2V5KXJldHVybjsKICBjb25zdCBm',
  'aWVsZD0obGFiZWwsdG9rZW4pPT4nPGxhYmVsPicrbGFiZWwrJzxpbnB1dCB0eXBlPSJ0ZXh0IiByZWFkb25seSB2YWx1ZT0iJytlc2MoTE9HSU5fVVJMKycj',
  'YWNjZXNzPScrdG9rZW4pKyciPjwvbGFiZWw+JzsKICBzaG93KCfjgqLjgq/jgrvjgrlVUkwnLCc8cD7kvb/jgYbkurrjga7lvbnlibLjgavlkIjjgYZVUkzj',
  'gpLlhbHmnInjgZfjgabjgY/jgaDjgZXjgYTjgII8L3A+JytmaWVsZCgn566h55CG6ICF55SoJyxsaW5rcy5hZG1pbikrZmllbGQoJ+eZuumAgeaLheW9k+iA',
  'heeUqCcsbGlua3Mud29ya2VyKSk7CiAgZm9yKGNvbnN0IGlucHV0IG9mIGRpYWxvZy5xdWVyeVNlbGVjdG9yQWxsKCdpbnB1dCcpKWlucHV0LmFkZEV2ZW50',
  'TGlzdGVuZXIoJ2ZvY3VzJywoKT0+aW5wdXQuc2VsZWN0KCkpOwp9CmZ1bmN0aW9uIHNldHRpbmdCdXR0b24oYWN0aW9uLGtleSxpbmRleCxsYWJlbCl7CiAg',
  'cmV0dXJuICc8YnV0dG9uIGRhdGEtYWN0aW9uPSJzZXR0aW5ncy0nK2FjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRleD0iJytpbmRleCsn',
  'Ij4nK2xhYmVsKyc8L2J1dHRvbj4nOwp9CmZ1bmN0aW9uIHVwZGF0ZVNldHRpbmcoYnV0dG9uKXsKICBjb25zdCB7a2V5LGFjdGlvbn09YnV0dG9uLmRhdGFz',
  'ZXQ7CiAgY29uc3QgYmFzZT1wcmVmZXJlbmNlczsKICBpZihrZXk9PT0nbWFwcGluZ3MnKXJldHVybiBlZGl0TWFwcGluZyhiYXNlLE51bWJlcihidXR0b24u',
  'ZGF0YXNldC5pbmRleCksYWN0aW9uKTsKICBjb25zdCBpbmRleD1OdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLCBsaXN0PWJhc2Vba2V5XSwgZW50cnk9',
  'bGlzdFtpbmRleF07CiAgY29uc3QgbGFiZWw9e3BsYWNlczon55m66YCB5aC05omAJyxtZXRob2RzOifnmbrpgIHmlrnms5UnLHJvdXRlczon55m66YCB44Or',
  '44O844OrJ31ba2V5XTsKICBjb25zdCBmaWVsZD1rZXk9PT0ncGxhY2VzJz8nc3RvcmUnOidtZXRob2QnOwogIGNvbnN0IHBlcnNpc3Q9KGNoYW5nZXMsdGV4',
  'dCk9PmNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLXVwJ3x8YWN0aW9uPT09J3NldHRpbmdzLWRvd24nKXsKICAg',
  'IGNvbnN0IHRhcmdldD1pbmRleCsoYWN0aW9uPT09J3NldHRpbmdzLXVwJz8tMToxKTsKICAgIGlmKHRhcmdldDwwfHx0YXJnZXQ+PWxpc3QubGVuZ3RofHwh',
  'ZW50cnkpcmV0dXJuOwogICAgY29uc3Qgc29ydGVkPVsuLi5saXN0XTsKICAgIFtzb3J0ZWRbaW5kZXhdLHNvcnRlZFt0YXJnZXRdXT1bc29ydGVkW3Rhcmdl',
  'dF0sc29ydGVkW2luZGV4XV07CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06c29ydGVkfSxsYWJlbCsn44Gu5Lim44Gz6aCG44KS5aSJ5pu0Jyk7CiAgfQog',
  'IGlmKGFjdGlvbj09PSdzZXR0aW5ncy1kZWxldGUnKXsKICAgIGNvbnN0IHRpdGxlPWtleT09PSdyb3V0ZXMnP2VudHJ5LnN0b3JlKycgwrcgJytlbnRyeS5t',
  'ZXRob2Q6ZW50cnk7CiAgICBjb25zdCBjaGFuZ2VzPXtba2V5XTpsaXN0LmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KX07CiAgICBpZihrZXkhPT0ncm91dGVz',
  'JyljaGFuZ2VzLnJvdXRlcz1iYXNlLnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlW2ZpZWxkXSE9PWVudHJ5KTsKICAgIGNvbmZpcm1BY3Rpb24obGFiZWwr',
  'J+OCkuWJiumZpCcsJzxwPicrZXNjKHRpdGxlKSsnPC9wPjxwPuaWsOimj+S+nemgvOOBrumBuOaKnuiCouOBqOWvvuW/nOODq+ODvOODq+OBi+OCieWkluOB',
  'l+OBvuOBmeOAgueZu+mMsua4iOOBv+OBruS+nemgvOOBq+OBr+S/neWtmOaZguOBruioreWumuOBjOaui+OCiuOBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnj',
  'gosnLCgpPT5wZXJzaXN0KGNoYW5nZXMsbGFiZWwrJ+OCkuWJiumZpCDigJQgJyt0aXRsZSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByZXBsYWNlPXZh',
  'bHVlPT5pbmRleDwwP1suLi5saXN0LHZhbHVlXTpsaXN0Lm1hcCgodixpKT0+aT09PWluZGV4P3ZhbHVlOnYpOwogIGlmKGtleT09PSdyb3V0ZXMnKXsKICAg',
  'IGlmKCFwcmVmZXJlbmNlcy5wbGFjZXMubGVuZ3RofHwhcHJlZmVyZW5jZXMubWV0aG9kcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZuumAgeWgtOaJ',
  'gOOBqOeZuumAgeaWueazleOCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY3VycmVudD1lbnRyeT8/ZGVmYXVsdEZsb3cocHJl',
  'ZmVyZW5jZXMucGxhY2VzWzBdKTsKICAgIGNvbnN0IGZpZWxkcz1mb3JtRmllbGRzKFtbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxlbnRyeT8uc3RvcmUscHJl',
  'ZmVyZW5jZXMucGxhY2VzXSxbJ+eZuumAgeaWueazlScsJ21ldGhvZCcsZW50cnk/Lm1ldGhvZCxwcmVmZXJlbmNlcy5tZXRob2RzXV0pOwogICAgY29uc3Qg',
  'c3RlcD0obGFiZWwsbmFtZSxjaGVja2VkLHJlcXVpcmVkPWZhbHNlKT0+JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFt',
  'ZT0iJytuYW1lKyciJysoY2hlY2tlZD8nIGNoZWNrZWQnOicnKSsocmVxdWlyZWQ/JyBkaXNhYmxlZCc6JycpKyc+JytsYWJlbCsocmVxdWlyZWQ/J++8iOW/',
  'hemgiO+8iSc6JycpKyc8L2xhYmVsPic7CiAgICBzaG93KGVudHJ5PyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOifnmbrpgIHjg6vjg7zjg6vjgpLov73l',
  'iqAnLCc8Zm9ybT4nK2ZpZWxkcysnPGxhYmVsPlFS55m76Yyy5ouF5b2TPHNlbGVjdCBuYW1lPSJxckJ5Ij4nK29wdGlvbnMoT2JqZWN0LmVudHJpZXMocXJS',
  'b2xlcyksY3VycmVudC5xckJ5KSsnPC9zZWxlY3Q+PC9sYWJlbD48ZmllbGRzZXQ+PGxlZ2VuZD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8L2xlZ2Vu',
  'ZD4nKwogICAgICBzdGVwKHN0YXRlcy53YWl0aW5nLCd3YWl0aW5nJyx0cnVlLHRydWUpK3N0ZXAoc3RhdGVzLnBhY2tlZCwncGFjaycsY3VycmVudC5wYWNr',
  'KStzdGVwKGN1cnJlbnQuc2tpcE5vdGlmaWNhdGlvbj8n55m66YCB5riI44G/77yI6YCa55+l5LiN6KaB77yJJzpzdGF0ZXMuZG9uZSwnZG9uZScsdHJ1ZSx0',
  'cnVlKStzdGVwKHN0YXRlcy5ub3RpZmllZCwnbm90aWZ5JywhY3VycmVudC5za2lwTm90aWZpY2F0aW9uKSsKICAgICAgJzwvZmllbGRzZXQ+PGJ1dHRvbiBj',
  'bGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAg',
  'Y29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYm',
  'ci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ',
  '44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXtzdG9yZTp2YWx1ZXMuc3RvcmUsbWV0aG9kOnZhbHVlcy5t',
  'ZXRob2QscXJCeTp2YWx1ZXMucXJCeSxwYWNrOmZvcm0uZWxlbWVudHMucGFjay5jaGVja2VkLAogICAgICAgIC4uLighZm9ybS5lbGVtZW50cy5ub3RpZnku',
  'Y2hlY2tlZD97c2tpcE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB',
  '44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNob3co',
  'bGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9Iicr',
  'ZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWt',
  'mOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUu',
  'dHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN',
  '56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09',
  'ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVz',
  'fSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQpmdW5jdGlvbiBlZGl0TWFwcGluZyhiYXNlLGluZGV4LGFjdGlvbil7CiAgY29uc3Qg',
  'bWFwcGluZ3M9YmFzZS5tYXBwaW5ncz8/W10sIGVudHJ5PW1hcHBpbmdzW2luZGV4XTsKICBjb25zdCBzYXZlPW5leHQ9PmNvbW1pdCh7bWFwcGluZ3M6bmV4',
  'dH0sJ+WvvuW/nOihqOOCkuabtOaWsOOBl+OBvuOBl+OBnycsey4uLmJhc2UsbWFwcGluZ3N9KTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7',
  'CiAgICBjb25maXJtQWN0aW9uKCflr77lv5zjgpLliYrpmaQnLCc8cD7jgZPjga7lr77lv5zjgpLliYrpmaTjgZfjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ',
  '44KLJywoKT0+c2F2ZShtYXBwaW5ncy5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCkpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3Qgcm91dGVzPWJhc2Uucm91',
  'dGVzOwogIGlmKCFyb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIIn',
  'KTsKICBzaG93KCfnmbrpgIHjga7lr77lv5zooagnLCc8Zm9ybT48bGFiZWw+6YCj5pC65YWDPHNlbGVjdCBuYW1lPSJzb3VyY2UiPicrb3B0aW9ucyhbWydp',
  'bnN0cnVtZW50Jywn5qW95Zmo44Ki44OX44OqJ10sWydhcnRlcnknLCdBcnRlcnknXV0sZW50cnk/LnNvdXJjZT8/J2luc3RydW1lbnQnKSsnPC9zZWxlY3Q+',
  'PC9sYWJlbD4nK2Zvcm1GaWVsZHMoWwogICAgWyflhYPjga7nmbrpgIHmlrnms5UnLCdmcm9tTWV0aG9kJyxlbnRyeT8uZnJvbU1ldGhvZF0sWyflhYPjga7p',
  'gIHmlpnjg5Hjgr/jg7zjg7MnLCdwYXR0ZXJuTmFtZScsZW50cnk/LnBhdHRlcm5OYW1lXV0pKwogICAgJzxsYWJlbD7nmbrpgIHnrqHnkIbjga7nmbrpgIHl',
  'oLTmiYDjg7vnmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlIiByZXF1aXJlZD4nK29wdGlvbnMoW1snJywn6YG45oqe44GX44Gm44GP44Gg44GV44GE',
  'J10sLi4ucm91dGVzLm1hcCgocixpKT0+W1N0cmluZyhpKSxyLnN0b3JlKycgLyAnK3IubWV0aG9kXSldLAogICAgICBTdHJpbmcocm91dGVzLmZpbmRJbmRl',
  'eChyPT5yLnN0b3JlPT09ZW50cnk/LnN0b3JlJiZyLm1ldGhvZD09PWVudHJ5Py5tZXRob2QpKSkrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0i',
  'cHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB7c291',
  'cmNlLGZyb21NZXRob2QscGF0dGVybk5hbWUscm91dGV9PU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgY29uc3Qge3N0b3Jl',
  'LG1ldGhvZH09cm91dGVzW051bWJlcihyb3V0ZSldOwogICAgY29uc3QgdmFsdWU9e3NvdXJjZSxmcm9tTWV0aG9kOmZyb21NZXRob2QudHJpbSgpLHBhdHRl',
  'cm5OYW1lOnBhdHRlcm5OYW1lLnRyaW0oKSxzdG9yZSxtZXRob2R9OwogICAgcmV0dXJuIHNhdmUoZW50cnk/bWFwcGluZ3MubWFwKChtLGkpPT5pPT09aW5k',
  'ZXg/dmFsdWU6bSk6Wy4uLm1hcHBpbmdzLHZhbHVlXSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29uc3Qgc2VhcmNoID0gbm9ybWFs',
  'aXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0ZXJdWzFdKGl0ZW0pJiYo',
  'IXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5hbWUpLmluY2x1ZGVzKHNlYXJj',
  'aCkpCiAgICAuc29ydCgoYSxiKT0+TnVtYmVyKCEhYi5zYW1wbGUpLU51bWJlcighIWEuc2FtcGxlKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jl',
  'c3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBm',
  'b3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+',
  '44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21v',
  'cmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKICByZW5kZXJIaXN0b3J5KCk7CiAgbG9h',
  'ZFFyUHJldmlld3MoKTsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGlt',
  'ZXIpOwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkp',
  'ewogIGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRs',
  'ZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+',
  'YDsKICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0g',
  'wrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxk',
  'cy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29w',
  'dGlvbnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0i',
  'IG1heGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1',
  'aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZlcmVuY2VzLnBsYWNlcy5maWx0ZXIoc3Rv',
  'cmU9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNvbmZpZ3VyZWRNZXRob2RzPXN0b3JlPT5w',
  'cmVmZXJlbmNlcy5tZXRob2RzLmZpbHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlJiZyb3V0',
  'ZS5tZXRob2Q9PT1tZXRob2QpKTsKZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlm',
  'KCFpdGVtJiYhcHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB44Or44O844Or44KS55m76Yyy44GX',
  '44Gm44GP44Gg44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVkUGxhY2VzKCksLi4uKGl0ZW0/LnN0b3Jl',
  'P1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo',
  '6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVk',
  'aXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu',
  '55m66YCB5pa55rOVICcrZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxb',
  'J+WVhuWTgeWQjScsJ25hbWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsu',
  'Li5wbGF0Zm9ybXMsLi4uKHgucGxhdGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dl',
  'c3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0s',
  'WyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfllYblk4HlhpnnnJ9VUkzvvIjku7vmhI/v',
  'vIknLCdwaG90b1VybCcseC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlvbl1dKX0KICA8cCBpZD0i',
  'Zmxvdy1wcmV2aWV3IiBjbGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVj',
  'dGlvbnMiIG1heGxlbmd0aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNz',
  'PSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignW25hbWU9c3RvcmVdJyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRG',
  'bG93PSgpPT5pdGVtJiZwbGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5y',
  'b3V0ZXMuZmluZChyPT5yLnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0',
  'IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93PydRUu+8micrcXJSb2xl',
  'c1tmbG93LnFyQnldKycg77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1j',
  'b25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBp',
  'ZihpdGVtJiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNvbnN0IHNlbGVjdGVkPWl0ZW0/LnN0b3Jl',
  'PT09cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0aG9kOnVuZGVmaW5lZDsKICAgIG1ldGhv',
  'ZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7CiAgICBzaG93RmxvdygpOwogIH07CiAg',
  'cGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxzaG93Rmxv',
  'dyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygp',
  'OwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZvcm0pXS5t',
  'YXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1tZXRob2Qu',
  'dmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9yKCfllYbl',
  'k4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxlY3RlZEZs',
  'b3coKTsKICAgIGlmKCFmbG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3lrprjgZfj',
  'gabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMucGhvdG9V',
  'cmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDjgaflp4vj',
  'goHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRo',
  'b2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDppdGVtLnFy',
  'LHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJh',
  'bmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1cGRhdGlu',
  'Zyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0KTsKICAg',
  'ICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX44G+44GX',
  '44GfJzon5qW95Zmo566h55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1wb3J0PW51',
  'bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBzYXZlRWRpdChpdGVt',
  'LHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRl',
  'bSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhh',
  'bmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMg',
  'ZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxl',
  'Y3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJyku',
  'dGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25zdCBtZXNzYWdlPWVycm9yLm1lc3Nh',
  'Z2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJyku',
  'dGV4dENvbnRlbnQ9bWVzc2FnZTsKICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZhbHNlO30K',
  'ICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgZ29vZ2xl',
  'LnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9yLm1lc3Nh',
  'Z2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4',
  'dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRpbmco',
  'dGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQpjb25zdCBm',
  'aWVsZExhYmVscz17Y29kZTon5ZWG5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0',
  'aG9kOifnmbrpgIHmlrnms5UnLAogIHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifkv53nrqHloLTmiYAnLGluc3RydWN0aW9u',
  'czon55m66YCB44Oh44OiJyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or44O744K544OG44O844K/44K544O7UVLn',
  'lLvlg48nLAogIHBsYWNlczon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcnLHJvdXRlczon55m66YCB44Or44O844Or',
  '5LiA6KanJyxtYXBwaW5nczon55m66YCB44Gu5a++5b+c6KGoJyxxcjonUVLnlLvlg48nfTsKZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRl',
  'c3QsbWluZSl7CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVl',
  'PT1udWxsfHx2YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUpCiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdyE9PSdv',
  'YmplY3QnP3Jvdzpyb3cuc291cmNlP1tyb3cuc291cmNlLHJvdy5mcm9tTWV0aG9kLHJvdy5wYXR0ZXJuTmFtZSxyb3cuc3RvcmUscm93Lm1ldGhvZF0uZmls',
  'dGVyKEJvb2xlYW4pLmpvaW4oJyAvICcpOnJvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJl',
  'bChyb3cpKS5qb2luKCfjgIEnKQogICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5lckhUTUw9JzxoMz7liKXjga7nq6/mnKvjgafmm7TmlrDjgZXj',
  'gozjgb7jgZfjgZ88L2gzPjxwPumgheebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD4nCiAgICArZmllbGRz',
  'Lm1hcChmaWVsZD0+JzxsYWJlbD4nK2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxlY3Q+PG9wdGlvbiB2YWx1ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLm',
  'rovjgZk8L29wdGlvbj48b3B0aW9uIHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLpgannlKg8L29wdGlvbj48L3NlbGVjdD48L2xhYmVsPicKICAg',
  'ICAgKyhmaWVsZD09PSdyb3V0ZSc/JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumAgeODq+ODvOODq+OCkumBqeeUqOOBmeOCi+OBqOaiseWMheW+',
  'heOBoeOBq+aIu+OCiuOAgeeZu+mMsua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CCPC9wPicKICAgICAgICA6ZmllbGQ9PT0ncXInPyc8cCBjbGFz',
  'cz0ic3VidGxlIj7mnIDmlrDjga5RUueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WDj+OBruOBqeOBoeOCieOCkuaui+OBmeOBi+mBuOaKnuOBl+OB',
  'vuOBmeOAgjwvcD4nCiAgICAgICAgOic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2VzYyhkZXNjcmliZShsYXRlc3RbZmllbGRdKSkrJzxicj7oh6rl',
  'iIbvvJonK2VzYyhkZXNjcmliZShtaW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAgICArJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9ImJ1',
  'dHRvbiI+6YG45oqe44KS6YGp55SoPC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykuYmVmb3JlKHNlY3Rpb24pOwogIHNlY3Rp',
  'b24ucXVlcnlTZWxlY3Rvcignc2VsZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21pc2UocmVzb2x2ZT0+ewogICAgY29uc3QgZGlzbWlzc2VkPSgp',
  'PT57c2VjdGlvbi5yZW1vdmUoKTtyZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCx7b25jZTp0',
  'cnVlfSk7CiAgICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9PnsKICAgICAgY29uc3QgY2hvaWNlcz1PYmplY3QuZnJvbUVu',
  'dHJpZXMoWy4uLnNlY3Rpb24ucXVlcnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2VsZWN0LGluZGV4KT0+W2ZpZWxkc1tpbmRleF0sc2VsZWN0LnZh',
  'bHVlXSkpOwogICAgICBkaWFsb2cucmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCk7CiAgICAgIHNlY3Rpb24ucmVtb3ZlKCk7CiAgICAg',
  'IHJlc29sdmUoY2hvaWNlcyk7CiAgICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9KGJhc2UsdmFsdWVzKT0+T2JqZWN0LmZyb21FbnRyaWVzKE9i',
  'amVjdC5lbnRyaWVzKHZhbHVlcykuZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJpbmdpZnkoYmFzZVtmaWVsZF0/PycnKSE9PUpTT04uc3RyaW5n',
  'aWZ5KHZhbHVlPz8nJykpKTsKYXN5bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKXsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGJh',
  'c2UsY2hhbmdlcyk7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9yZT1PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmtleXMocGF0',
  'Y2gpLm1hcChmaWVsZD0+W2ZpZWxkLGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3Nl',
  'dHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgc2V0dGlu',
  'Z3NWZXJzaW9uPXJlc3BvbnNlLnZlcnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpb',
  'e2F0OkRhdGUubm93KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlkU2F2ZShPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoP3RleHQ6',
  'J+acgOaWsOOBruioreWumuOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBpZighZGlhbG9nLm9wZW4pc2hv',
  'dygn6Kit5a6a44Gu56u25ZCI44KS6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZs',
  'aWN0cyxyZXNwb25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNl',
  'LmNvbmZsaWN0cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgIGJlZm9yZVtmaWVs',
  'ZF09cmVzcG9uc2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewog',
  'IGNvbnN0IHtmbG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhpdGVtLGVkaXRhYmxlKTsKICBsZXQgYmVmb3Jl',
  'PXsuLi5pdGVtfTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgn',
  'b3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMp',
  'ewogICAgICAgIGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n55m66YCB5L6d6aC844KS5pu05paw44GX44G+44GX44Gf',
  'Jzon5pyA5paw44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNw',
  'b25zZS5jb25mbGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRlcihmaWVsZD0+ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9',
  'PSdtZXRob2QnKTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxyZXNwb25zZS5p',
  'dGVtLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgZmllbGRzKXsKICAgICAgICBpZihmaWVsZD09',
  'PSdyb3V0ZScpewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUgcGF0Y2guc3RvcmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9',
  'CiAgICAgICAgICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9ZWRpdGFibGUubWV0aG9kO30KICAgICAgICAgIGZvcihj',
  'b25zdCBuYW1lIG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdxclJldmlzaW9uJ10pYmVmb3JlW25hbWVdPXJlc3BvbnNl',
  'Lml0ZW1bbmFtZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAg',
  'ICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAgICAgfQogICAgfQogIH0pOwp9CmZ1bmN0aW9uIGFjY2Vw',
  'dEl0ZW0oaXRlbSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQt',
  'YS5jcmVhdGVkKTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUp',
  'ewogIGlmKG9wZXJhdGlvbj09PSd0cmFuc2l0aW9uJ3x8b3BlcmF0aW9uPT09J3VuZG8nKXsKICAgIHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMo',
  'KT0+ewogICAgICAgIGNvbnN0IHNhdmVkPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0',
  'ZSxoaXN0b3J5SW5kZXg6aXRlbS5oaXN0b3J5SW5kZXh9LG9wZXJhdGlvbixiZWZvcmUsYXNXb3JrZXIoKSk7CiAgICAgICAgaWYoIWZpbHRlcnNbZmlsdGVy',
  'XVsxXShzYXZlZCkpZmlsdGVyPWZpbHRlcnNbc2F2ZWQuc3RhdGVdPy5bMV0oc2F2ZWQpP3NhdmVkLnN0YXRlOidhbGwnOwogICAgICAgIGFjY2VwdEl0ZW0o',
  'c2F2ZWQsdGV4dCk7CiAgICAgIH0pOwogICAgfWNhdGNoKGVycm9yKXsKICAgICAgaWYoZXJyb3IubWVzc2FnZS5pbmNsdWRlcygn5pON5L2c44GX55u044GX',
  '44Gm44GP44Gg44GV44GEJykpewogICAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpOwogICAgICAgIGF3YWl0IHN5bmModHJ1ZSk7CiAgICAg',
  'IH0KICAgICAgdGhyb3cgZXJyb3I7CiAgICB9CiAgfWVsc2UgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVw',
  'ZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0KZnVuY3Rpb24gc2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJv',
  'bGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozkuoYnOwogIGNvbnN0IHRleHQ9W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0',
  'ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHnkIbjgafnorroqo3vvJonLCdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9z',
  'L0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFItZVlYRDlWRmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnXS5qb2luKCdc',
  'bicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3NoYXJlP3RleHQ9JytlbmNvZGVVUklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOB',
  'p+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0',
  'YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90ZXh0YXJlYT48L2xhYmVsPjxkaXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFy',
  'ZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIiBocmVmPSInK2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicr',
  'YnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsnPC9kaXY+Jyk7CiAgY29uc3QgZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRh',
  'cmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFjdGlvbj1jb3B5LWxpbmVdJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9',
  'PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAgICB0cnl7aWYoIWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdh',
  'dG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aWh+eroOOCkuOCs+ODlOODvOOBl+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5x',
  'dWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n6YG45oqe44GV44KM44Gf5paH56ug44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz',
  '44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0KZnVuY3Rpb24gY29uZmlybUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewog',
  'IHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlwZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRv',
  'bj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1cGxvYWQoaXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3Jr',
  'ZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9k+iAheOBq+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVt',
  'KX08Zm9ybT48bGFiZWw+UVLjgrPjg7zjg4njga7jgrnjgq/jg6rjg7zjg7Pjgrfjg6fjg4Pjg4jvvIhQTkfvvI9KUEVH77yPV2ViUOODuzUgTULjgb7jgafv',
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
  'Y2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxiYXNlNjQsYmVmb3JlLGFzV29ya2VyKCkpOwogICAgICAgIGlmKCFyZXN1',
  'bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53lrZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNo',
  'b2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7fSk7CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlm',
  'KGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn5pyA5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTty',
  'ZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVzdWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0p',
  'Owp9CmNvbnN0IHFyQ2FjaGU9bmV3IE1hcCgpOwpsZXQgcHJldmlld0dlbmVyYXRpb249MDsKZnVuY3Rpb24gY2FjaGVkUXIoaXRlbSxwcmV2aWV3KXsKICBj',
  'b25zdCBjYWNoZUtleT1pdGVtLmlkKyc6JytpdGVtLnFyUmV2aXNpb24rJzonK3ByZXZpZXc7CiAgaWYocXJDYWNoZS5oYXMoY2FjaGVLZXkpKXJldHVybiBx',
  'ckNhY2hlLmdldChjYWNoZUtleSk7CiAgY29uc3QgcmVxdWVzdD1jYWxsKCdxclJlYWQnLGl0ZW0uaWQscHJldmlldykudGhlbihyZXN1bHQ9PnsKICAgIGlm',
  'KCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/j',
  'gYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPjgIInKTsKICAgIHJldHVybiB7dXJsOidkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFz',
  'ZTY0LHRodW1ibmFpbDpyZXN1bHQudGh1bWJuYWlsfTsKICB9KS5jYXRjaChlcnJvcj0+e2lmKHFyQ2FjaGUuZ2V0KGNhY2hlS2V5KT09PXJlcXVlc3QpcXJD',
  'YWNoZS5kZWxldGUoY2FjaGVLZXkpO3Rocm93IGVycm9yO30pOwogIGlmKHFyQ2FjaGUuc2l6ZT49MjQpcXJDYWNoZS5kZWxldGUocXJDYWNoZS5rZXlzKCku',
  'bmV4dCgpLnZhbHVlKTsKICBxckNhY2hlLnNldChjYWNoZUtleSxyZXF1ZXN0KTsKICByZXR1cm4gcmVxdWVzdDsKfQpmdW5jdGlvbiBsb2FkUXJQcmV2aWV3',
  'cygpewogIGNvbnN0IGdlbmVyYXRpb249KytwcmV2aWV3R2VuZXJhdGlvbjsKICBjb25zdCBidXR0b25zPVsuLi5hcHAucXVlcnlTZWxlY3RvckFsbCgnLnFy',
  'LXByZXZpZXcnKV07CiAgbGV0IGluZGV4PTA7CiAgYXN5bmMgZnVuY3Rpb24gbmV4dCgpewogICAgd2hpbGUoaW5kZXg8YnV0dG9ucy5sZW5ndGgmJmdlbmVy',
  'YXRpb249PT1wcmV2aWV3R2VuZXJhdGlvbil7CiAgICAgIGNvbnN0IGJ1dHRvbj1idXR0b25zW2luZGV4KytdOwogICAgICBjb25zdCBpdGVtPWl0ZW1zLmZp',
  'bmQocm93PT5yb3cuaWQ9PT1idXR0b24uY2xvc2VzdCgnYXJ0aWNsZScpLmRhdGFzZXQuaWQpOwogICAgICBpZighaXRlbSljb250aW51ZTsKICAgICAgdHJ5',
  'ewogICAgICAgIGNvbnN0IHt1cmx9PWF3YWl0IGNhY2hlZFFyKGl0ZW0sdHJ1ZSk7CiAgICAgICAgaWYoIWJ1dHRvbi5pc0Nvbm5lY3RlZCljb250aW51ZTsK',
  'ICAgICAgICBjb25zdCBpbWc9YnV0dG9uLnF1ZXJ5U2VsZWN0b3IoJ2ltZycpOwogICAgICAgIGltZy5zcmM9dXJsOwogICAgICAgIGltZy5zdHlsZS5vYmpl',
  'Y3RGaXQ9J2NvbnRhaW4nOwogICAgICAgIGltZy5oaWRkZW49ZmFsc2U7CiAgICAgICAgYnV0dG9uLnF1ZXJ5U2VsZWN0b3IoJ3NwYW4nKS5oaWRkZW49dHJ1',
  'ZTsKICAgICAgfWNhdGNoKGVycm9yKXt9CiAgICB9CiAgfQogIGZvcihsZXQgbGFuZT0wO2xhbmU8TWF0aC5taW4oMyxidXR0b25zLmxlbmd0aCk7bGFuZSsr',
  'KW5leHQoKTsKfQphc3luYyBmdW5jdGlvbiBpbWFnZShpdGVtLGJ1dHRvbil7CiAgc2hvdygn55m66YCB55SoUVLjgrPjg7zjg4knLGl0ZW1JbmZvKGl0ZW0p',
  'Kyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD48aW1nIGFsdD0i55m66YCB55SoUVLjgrPjg7zjg4kiIGhpZGRlbj4n',
  'KTsKICBjb25zdCBoZWFkaW5nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgY29uc3QgaW1nPWRpYWxvZy5xdWVyeVNlbGVjdG9y',
  'KCdpbWcnKTsKICBjb25zdCBzdGF0dXM9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKTsKICBjb25zdCBjYWNoZWQ9YnV0dG9uPy5xdWVy',
  'eVNlbGVjdG9yKCdpbWcnKTsKICBpZihjYWNoZWQmJiFjYWNoZWQuaGlkZGVuKXtpbWcuc3JjPWNhY2hlZC5zcmM7aW1nLmhpZGRlbj1mYWxzZTtzdGF0dXMu',
  'aGlkZGVuPXRydWU7fQogIHRyeXsKICAgIGNvbnN0IHByZXZpZXc9cXJDYWNoZS5nZXQoaXRlbS5pZCsnOicraXRlbS5xclJldmlzaW9uKyc6dHJ1ZScpOwog',
  'ICAgY29uc3QgaW5pdGlhbD1wcmV2aWV3P2F3YWl0IHByZXZpZXcuY2F0Y2goKCk9Pm51bGwpOm51bGw7CiAgICBjb25zdCByZXN1bHQ9aW5pdGlhbCYmIWlu',
  'aXRpYWwudGh1bWJuYWlsP2luaXRpYWw6YXdhaXQgY2FjaGVkUXIoaXRlbSxmYWxzZSk7CiAgICBpZighZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVj',
  'dGVkKXJldHVybjsKICAgIGltZy5zcmM9cmVzdWx0LnVybDtpbWcuaGlkZGVuPWZhbHNlO3N0YXR1cy5oaWRkZW49dHJ1ZTsKICB9Y2F0Y2goZXJyb3Ipewog',
  'ICAgaWYoaGVhZGluZy5pc0Nvbm5lY3RlZCl7c3RhdHVzLmhpZGRlbj10cnVlO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1l',
  'cnJvci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0',
  'YS1hY3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYo',
  'c2F2aW5nKWV2ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx',
  '5YyF5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBu',
  'b3RpZnk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcs',
  'J+eZuumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7',
  'CiAgY29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25z',
  'dCBuYW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0n',
  'KT8uZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVl',
  'cnlTZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVu',
  'ZGVyQ2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0Owog',
  'ICAgZm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2Fy',
  'aWEtcHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgn',
  'c2V0dGluZ3MtJykpe2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0Fj',
  'Y2Vzc0xpbmtzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3NhbXBsZS1hZGQnKXthd2FpdCB1cGRhdGVTYW1wbGVEYXRhKCdhZGQnKTtyZXR1cm47fQogIGlm',
  'KG5hbWU9PT0nc2FtcGxlLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign44K144Oz44OX44Or44KS5YmK6ZmkJywnPHA+44K144Oz44OX44Or44Gu5L6d',
  '6aC844Go5bGl5q2044KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+OCteODs+ODl+ODq+OCkuWJiumZpOOBmeOCiycsKCk9PnVwZGF0ZVNhbXBsZURhdGEo',
  'J2RlbGV0ZScpKTsKICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYobmFt',
  'ZT09PSdlZGl0Jyl7ZWRpdChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtLGJ1dHRvbik7cmV0dXJuO30KICBpZihuYW1lPT09',
  'J2xpbmUnKXtzaGFyZUxpbmUoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0p',
  'O3JldHVybjt9CiAgaWYobmFtZT09PSd1bmRvJyl7CiAgICBjb25zdCBoaXN0b3J5SW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KTsKICAgIGlm',
  'KGhpc3RvcnlJbmRleD09PXVuZG9JbmRleChpdGVtKSl7CiAgICAgIGNvbnN0IHByZXZpb3VzPWl0ZW0uc3RhdHVzSGlzdG9yeVtoaXN0b3J5SW5kZXhdLmZy',
  'b207CiAgICAgIGNvbmZpcm1BY3Rpb24oJ+eZuumAgeaTjeS9nOOCkuWPluOCiua2iOOBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44GT44Gu5pON5L2c44KS',
  '5Y+W44KK5raI44GX44CB44CMJHtzdGF0ZXNbcHJldmlvdXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCflj5bjgormtojjgZknLCgpPT5wdXQoey4u',
  'Lml0ZW0sc3RhdGU6cHJldmlvdXMsaGlzdG9yeUluZGV4fSwn5pON5L2c44KS5Y+W44KK5raI44GX44G+44GX44GfJywndW5kbycsaXRlbSkpOwogICAgfQog',
  'ICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn',
  '44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tu',
  'YW1lXTsKICBpZihuYW1lPT09J3BhY2snKXthd2FpdCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sJ+eZuumAgeW+heOBoeOBq+OBl+OBvuOBl+OBnycsJ3Ry',
  'YW5zaXRpb24nLGl0ZW0pO3JldHVybjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS',
  '6YCB5L+h5riI44G/44Gn44GZ44GL77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfj',
  'gb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7llYblk4Hjga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS',
  '44Kt44Oj44Oz44K744Or44GX44G+44GZ44GL77yfJzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5g',
  'LGxhYmVsLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVMYWJlbChpdGVtLG5leHQpfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24n',
  'LGl0ZW0pKTsKfQpjb25zdCBzaGVsbD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rpb24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5j',
  'cmVhdGVkLWEuY3JlYXRlZCk7CiAgc2V0dGluZ3NWZXJzaW9uPXJlc3VsdC52ZXJzaW9uOwogIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpk',
  'ZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nPz9bXX07Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2Up',
  'ewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1',
  'ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hv',
  'dCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAg',
  'ICAgIHJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1z',
  'KSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVtcyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNP',
  'Ti5zdHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAgICAgIHVzZVNuYXBz',
  'aG90KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYmZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsKICAgICAgZWxzZSBp',
  'Zih1cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJlbmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9y',
  'bWF0KERhdGUubm93KCkpOwogICAgfQogIH1jYXRjaChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ/jgafjgY3jgb7j',
  'gZvjgpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNzPWZhbHNlO30KICBp',
  'ZihtYW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9',
  'W107CiAgcHJldmlld0dlbmVyYXRpb24rKztxckNhY2hlLmNsZWFyKCk7CiAgc2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTsKICB0',
  'cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7',
  'YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj10cnVlOwp9CmFz',
  'eW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwog',
  'ICAgYWNjb3VudD1yZXN1bHQucm9sZTtyb2xlPWFjY291bnQ7ZmlsdGVyPSd3YWl0aW5nJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0',
  'OwogICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25TdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpOwogICAgdHJ5e2xvY2FsU3Rv',
  'cmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTt9Y2F0Y2goZXJyb3Ipe30KICAgIHNoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNlbGVj',
  'dG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7CiAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAg',
  'IHJlbmRlcigpOwogICAgb3BlbkltcG9ydCgpOwogICAgcmV0dXJuIHRydWU7CiAgfWNhdGNoKGVycm9yKXsKICAgIHNpZ25PdXQoKTsKICAgIHJldHVybiBm',
  'YWxzZTsKICB9Cn0KZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpe2dv',
  'b2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO3NpZ25PdXQoKTt9fSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRk',
  'RXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT5zeW5jKHRydWUpKTsKcm9sZXMuZm9yRWFjaChuYW1lPT5kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1l',
  'KS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9s',
  'ZT1uYW1lO2ZpbHRlcj0nd2FpdGluZyc7cXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7aWYocm9sZT09PSdhZG1pbicpb3Blbklt',
  'cG9ydCgpOwp9KSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PmFjdGlvbihldmVudCkuY2F0Y2goZXJyb3I9PmZsYXNoKGVycm9yLm1l',
  'c3NhZ2UpKSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQuaWQ9PT0nc2VhcmNoJyl7cXVlcnk9ZXZlbnQu',
  'dGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlckNhcmRzKCk7fX0pOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxldmVudD0+ewogIGlmKGV2ZW50',
  'LnRhcmdldC5pZD09PSdzdGF0ZScpe2ZpbHRlcj1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyKCk7fQp9KTsKbGV0IGFydGVyeU9wZW5pbmc9',
  'ZmFsc2U7CmFzeW5jIGZ1bmN0aW9uIG9wZW5BcnRlcnlJbXBvcnQoZnJhZ21lbnQpewogIGlmKGFydGVyeU9wZW5pbmcpcmV0dXJuOwogIGFydGVyeU9wZW5p',
  'bmc9dHJ1ZTsKICBjb25zdCBhY3RpdmU9a2V5OwogIHRyeXsKICAgIGNvbnN0IGRhdGE9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50KTsKICAg',
  'IGlmKGFjdGl2ZT09PWtleSYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdt',
  'ZW50LGRhdGEpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7YXJ0ZXJ5T3BlbmluZz1mYWxzZTt9Cn0KZnVuY3Rp',
  'b24gcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGRhdGEpewogIGNvbnN0IHtwYXlsb2FkLGV4aXN0aW5nLGFzc2lnbm1lbnQsc3VnZ2VzdGlvbixjaGFu',
  'Z2VkfT1kYXRhOwogIGNvbnN0IGlzTWFudWFsPWFzc2lnbm1lbnQ9PT1udWxsOwogIGNvbnN0IHNhdmVkPW5ldyBNYXAoZXhpc3RpbmcubWFwKHBhcmNlbD0+',
  'W3BhcmNlbC5udW1iZXIscGFyY2VsXSkpOwogIGNvbnN0IHJvdXRlU3RvcmVzPWNvbmZpZ3VyZWRQbGFjZXMoKTsKICBjb25zdCByb3V0ZXM9b3B0aW9ucyhb',
  'WycnLCfnmbrpgIHloLTmiYDjgpLpgbjmip4nXSwuLi5yb3V0ZVN0b3Jlcy5tYXAodj0+W3Ysdl0pXSxzdWdnZXN0aW9uPy5zdG9yZT8/JycpOwogIGNvbnN0',
  'IGdldERlZmF1bHQ9KG51bWJlcixpbmRleCk9PmFzc2lnbm1lbnQ/LltudW1iZXItMV0/LltpbmRleF0/PzA7CiAgY29uc3QgcGFyY2VsRmllbGRzPUFycmF5',
  'LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxpbmRleCk9PnsKICAgIGNvbnN0IG51bWJlcj1pbmRleCsxLCByZWNvcmQ9c2F2ZWQuZ2V0',
  'KG51bWJlcik7CiAgICBjb25zdCBxdWFudGl0aWVzPXBheWxvYWQuaXRlbXMubWFwKChpdGVtLGkpPT57CiAgICAgIGNvbnN0IHZhbHVlPWdldERlZmF1bHQo',
  'bnVtYmVyLGkpLCBsYWJlbD1lc2MoaXRlbS5sYWJlbCsn77yI5YWoJytpdGVtLnF1YW50aXR5KyfvvIknKTsKICAgICAgaWYoIWlzTWFudWFsJiYhdmFsdWUp',
  'cmV0dXJuICcnOwogICAgICByZXR1cm4gaXNNYW51YWw/JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0icS0nK251bWJlcisnLScraSsnIiB0eXBlPSJu',
  'dW1iZXIiIG1pbj0iMCIgbWF4PSInK2l0ZW0ucXVhbnRpdHkrJyIgc3RlcD0iMSIgdmFsdWU9IicrdmFsdWUrJyIgcmVxdWlyZWQ+PC9sYWJlbD4nCiAgICAg',
  'ICAgOic8bGk+JytsYWJlbCsnIMOXICcrdmFsdWUrJzwvbGk+JzsKICAgIH0pLmpvaW4oJycpOwogICAgY29uc3Qgc3RhdHVzPXJlY29yZD8nPHA+55m76Yyy',
  '5riI44G/IMK3ICcrZXNjKHN0YXRlc1tyZWNvcmQuc3RhdGVdPz9yZWNvcmQuc3RhdGUpKyc8L3A+JzonPGxhYmVsIGNsYXNzPSJjaGVjayI+PGlucHV0IHR5',
  'cGU9ImNoZWNrYm94IiBuYW1lPSJwYXJjZWwiIHZhbHVlPSInK251bWJlcisnIiBjaGVja2VkPuOBk+OBruiNt+eJqeOCkueZu+mMsjwvbGFiZWw+JzsKICAg',
  'IHJldHVybiAnPGZpZWxkc2V0PjxsZWdlbmQ+6I2354mpICcrbnVtYmVyKycgwrcgJytlc2MocGF5bG9hZC5wYXJjZWxHcm91cElkKyc6JytudW1iZXIpKyc8',
  'L2xlZ2VuZD4nK3N0YXR1cysKICAgICAgKGNoYW5nZWQ/Jyc6aXNNYW51YWw/cXVhbnRpdGllczonPHVsPicrcXVhbnRpdGllcysnPC91bD4nKSsKICAgICAg',
  'KCFjaGFuZ2VkJiYhcmVjb3JkPyc8bGFiZWw+5Luj6KGo5YaZ55yfPHNlbGVjdCBuYW1lPSJwaG90by0nK251bWJlcisnIj48L3NlbGVjdD48L2xhYmVsPic6',
  'JycpKyc8L2ZpZWxkc2V0Pic7CiAgfSkuam9pbignJyk7CiAgY29uc3Qgcm91dGVGaWVsZHM9JzxsYWJlbD7nmbrpgIHloLTmiYA8c2VsZWN0IG5hbWU9InJv',
  'dXRlLXN0b3JlIiByZXF1aXJlZD4nK3JvdXRlcysnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+55m66YCB5pa55rOVPHNlbGVjdCBuYW1lPSJyb3V0ZS1tZXRo',
  'b2QiIHJlcXVpcmVkPjwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFtbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1l',
  'JyxwYXlsb2FkLnBhdHRlcm5OYW1lXV0pOwogIGNvbnN0IHN1Ym1pdD1jaGFuZ2VkfHxleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBhcmNlbENvdW50Pycn',
  'OnJvdXRlRmllbGRzKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPumBuOOCk+OBoOiNt+eJqeOCkueZu+mMsuOBmeOCizwvYnV0dG9u',
  'Pic7CiAgY29uc3Qgd2FybmluZz1jaGFuZ2VkPyc8cCBjbGFzcz0iZXJyb3IiPkFydGVyeeOBruaYjue0sOOBjOWIneWbnuS/neWtmOaZguOBi+OCieWkieOC',
  'j+OCiuOBvuOBl+OBn+OAguaXouWtmOS+nemgvOOBr+S4iuabuOOBjeOBm+OBmuOAgeaui+OCiuOBruiNt+eJqeOBr+eZu+mMsuOBp+OBjeOBvuOBm+OCk+OA',
  'gjwvcD4nOicnOwogIGNvbnN0IGFsbFNhdmVkPSFjaGFuZ2VkJiZleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBhcmNlbENvdW50Pyc8cCByb2xlPSJzdGF0',
  'dXMiPuOBmeOBueOBpuOBruiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmeOAgjwvcD4nOicnOwogIHNob3coJ0FydGVyeeOBi+OCieeZuumAgeS+nemgvOOC',
  'kueZu+mMsicsJzxwPuWHuuiNt+eVquWPtyAnK2VzYyhwYXlsb2FkLnNvdXJjZU9yZGVySWQpKycgwrcgJytlc2MocGF5bG9hZC5wbGF0Zm9ybSkrJzwvcD48',
  'cCBjbGFzcz0ic3VidGxlIj5BcnRlcnnjga7nmbrpgIHmg4XloLHvvJonK2VzYyhbcGF5bG9hZC5tZXRob2QscGF5bG9hZC5wYXR0ZXJuTmFtZV0uZmlsdGVy',
  'KEJvb2xlYW4pLmpvaW4oJyDCtyAnKSkrJzwvcD4nK3dhcm5pbmcrYWxsU2F2ZWQrJzxmb3JtPicrcGFyY2VsRmllbGRzK3N1Ym1pdCsnPC9mb3JtPicpOwog',
  'IGlmKCFzdWJtaXQpcmV0dXJuOwogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKSwgcGxhY2U9Zm9ybS5lbGVtZW50c1sncm91dGUt',
  'c3RvcmUnXSwgbWV0aG9kPWZvcm0uZWxlbWVudHNbJ3JvdXRlLW1ldGhvZCddOwogIGNvbnN0IHF1YW50aXRpZXM9KCk9PmFzc2lnbm1lbnQ/P0FycmF5LmZy',
  'b20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+cGF5bG9hZC5pdGVtcy5tYXAoKF8saSk9Pk51bWJlcihmb3JtLmVsZW1lbnRzWydxLScr',
  'KG4rMSkrJy0nK2ldLnZhbHVlKSkpOwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29uZmlndXJlZE1ldGhvZHMocGxh',
  'Y2UudmFsdWUpLm1hcCh2YWx1ZT0+W3ZhbHVlLHZhbHVlXSk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn55m66YCB5pa55rOV44KS6YG4',
  '5oqeJ10sLi4uY2hvaWNlc10scGxhY2UudmFsdWU9PT1zdWdnZXN0aW9uPy5zdG9yZT9zdWdnZXN0aW9uPy5tZXRob2Q6JycpOwogICAgaWYoY2hvaWNlcy5s',
  'ZW5ndGg9PT0xKW1ldGhvZC52YWx1ZT1jaG9pY2VzWzBdWzBdOwogIH07CiAgY29uc3QgdXBkYXRlUGhvdG9zPSgpPT57CiAgICBjb25zdCBncmlkPXF1YW50',
  'aXRpZXMoKTsKICAgIGdyaWQuZm9yRWFjaCgocm93LGluZGV4KT0+ewogICAgICBjb25zdCBzZWxlY3Q9Zm9ybS5lbGVtZW50c1sncGhvdG8tJysoaW5kZXgr',
  'MSldOwogICAgICBpZighc2VsZWN0KXJldHVybjsKICAgICAgY29uc3QgcGhvdG9zPVsuLi5uZXcgTWFwKHBheWxvYWQuaXRlbXMuZmxhdE1hcCgoaXRlbSxp',
  'KT0+cm93W2ldPjAmJml0ZW0ucGhvdG9Vcmw/W1tpdGVtLnBob3RvVXJsLGl0ZW0ubGFiZWxdXTpbXSkpXTsKICAgICAgY29uc3QgY2hvc2VuPXBob3Rvcy5z',
  'b21lKChbdXJsXSk9PnVybD09PXNlbGVjdC52YWx1ZSk/c2VsZWN0LnZhbHVlOnBob3Rvc1swXT8uWzBdPz8nJzsKICAgICAgc2VsZWN0LmlubmVySFRNTD1v',
  'cHRpb25zKFtbJycsJ+WGmeecn+OBquOBlyddLC4uLnBob3Rvc10sY2hvc2VuKTsKICAgIH0pOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hh',
  'bmdlJyx1cGRhdGVNZXRob2RzKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5uYW1lPy5zdGFydHNX',
  'aXRoKCdxLScpKXVwZGF0ZVBob3RvcygpO30pOwogIHVwZGF0ZU1ldGhvZHMoKTt1cGRhdGVQaG90b3MoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGN1cnJlbnQ9',
  'PnsKICAgIGNvbnN0IG51bWJlcnM9Wy4uLm5ldyBGb3JtRGF0YShjdXJyZW50KS5nZXRBbGwoJ3BhcmNlbCcpXS5tYXAoTnVtYmVyKTsKICAgIGNvbnN0IHBo',
  'b3Rvcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PmZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKG4rMSldPy52YWx1ZT8/',
  'JycpOwogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnYXJ0ZXJ5U2F2ZScsZnJhZ21lbnQse251',
  'bWJlcnMsYXNzaWdubWVudDpxdWFudGl0aWVzKCksc3RvcmU6cGxhY2UudmFsdWUsbWV0aG9kOm1ldGhvZC52YWx1ZSxwYXR0ZXJuTmFtZTpjdXJyZW50LmVs',
  'ZW1lbnRzLnBhdHRlcm5OYW1lLnZhbHVlLnRyaW0oKSxwaG90b3N9KTsKICAgICAgY29uc3QgY2hhbmdlZElkcz1uZXcgU2V0KHJlc3VsdC5jcmVhdGVkLm1h',
  'cChpdGVtPT5pdGVtLmlkKSk7CiAgICAgIGl0ZW1zPVsuLi5yZXN1bHQuY3JlYXRlZCwuLi5pdGVtcy5maWx0ZXIoaXRlbT0+IWNoYW5nZWRJZHMuaGFzKGl0',
  'ZW0uaWQpKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1p',
  'dD0yNDsKICAgICAgZGlkU2F2ZShyZXN1bHQuY3JlYXRlZC5sZW5ndGg/J0FydGVyeeOBrueZuumAgeS+nemgvOOCkicrcmVzdWx0LmNyZWF0ZWQubGVuZ3Ro',
  'Kyfku7bnmbvpjLLjgZfjgb7jgZfjgZ8nOifpgbjjgpPjgaDojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZknKTsKICAgICAgY29uc3QgYWZ0ZXI9YXdhaXQg',
  'Y2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50KTsKICAgICAgaWYoYWZ0ZXIuZXhpc3RpbmcubGVuZ3RoPT09YWZ0ZXIucGF5bG9hZC5wYXJjZWxDb3VudCl7',
  'cGVuZGluZ0ltcG9ydD1udWxsO2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO30KICAgICAgcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZy',
  'YWdtZW50LGFmdGVyKTsKICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIG9wZW5JbXBvcnQoKXsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9',
  'PSdhZG1pbid8fCFwZW5kaW5nSW1wb3J0fHxkaWFsb2cub3BlbilyZXR1cm47CiAgaWYocGVuZGluZ0ltcG9ydC5zb3VyY2U9PT0nYXJ0ZXJ5Jyl7b3BlbkFy',
  'dGVyeUltcG9ydChwZW5kaW5nSW1wb3J0LmZyYWdtZW50KTtyZXR1cm47fQogIGNvbnN0IGRyYWZ0PXBlbmRpbmdJbXBvcnQ7CiAgaWYoZHJhZnQubG9hZGlu',
  'ZylyZXR1cm47CiAgZHJhZnQubG9hZGluZz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHN1Z2dlc3Rpb249YXdhaXQgY2FsbCgnaW5zdHJ1bWVudFJvdXRlJyx7',
  'c3RvcmU6ZHJhZnQuc3RvcmUsbWV0aG9kOmRyYWZ0Lm1ldGhvZCxwYXR0ZXJuTmFtZTpkcmFmdC5wYXR0ZXJuTmFtZX0pOwogICAgaWYocGVuZGluZ0ltcG9y',
  'dD09PWRyYWZ0JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbillZGl0KG51bGwsZHJhZnQsc3VnZ2VzdGlvbik7CiAg',
  'fWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXtkcmFmdC5sb2FkaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZWFkSW1wb3J0',
  'KHZhbHVlKXsKICBpZih2YWx1ZT8uc3RhcnRzV2l0aCgnYXJ0ZXJ5PScpKXsKICAgIGNvbnN0IGZyYWdtZW50PXZhbHVlLnNsaWNlKCdhcnRlcnk9Jy5sZW5n',
  'dGgpOwogICAgaWYoZnJhZ21lbnQubGVuZ3RoPjE4MDAwKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44GM6ZW344GZ44GO44G+44GZ44CCJyk7cmV0dXJuO30K',
  'ICAgIHRyeXsKICAgICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudChmcmFnbWVudCkpOwogICAgICBpZighZGF0YXx8ZGF0YS5z',
  'b3VyY2UhPT0nYXJ0ZXJ5J3x8ZGF0YS52ZXJzaW9uIT09MXx8IUFycmF5LmlzQXJyYXkoZGF0YS5pdGVtcykpdGhyb3cgRXJyb3IoJ2ludmFsaWQnKTsKICAg',
  'ICAgcGVuZGluZ0ltcG9ydD17c291cmNlOidhcnRlcnknLGZyYWdtZW50fTsKICAgICAgb3BlbkltcG9ydCgpOwogICAgfWNhdGNoKGVycm9yKXtmbGFzaCgn',
  'QXJ0ZXJ56YCj5pC6VVJM44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJyk7fQogICAgcmV0dXJuOwogIH0KICBpZighdmFsdWU/LnN0YXJ0',
  'c1dpdGgoJ2luc3RydW1lbnQ9Jyl8fHZhbHVlLmxlbmd0aD44MDAwKXJldHVybjsKICB0cnl7CiAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJ',
  'Q29tcG9uZW50KHZhbHVlLnNsaWNlKCdpbnN0cnVtZW50PScubGVuZ3RoKSkpOwogICAgaWYoIWRhdGF8fHR5cGVvZiBkYXRhLnNvdXJjZU9yZGVySWQhPT0n',
  'c3RyaW5nJ3x8dHlwZW9mIGRhdGEuY29kZSE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5uYW1lIT09J3N0cmluZycpdGhyb3cgRXJyb3IoJ+eZuumAgeS+nemg',
  'vOOBruW9ouW8j+OBjOeEoeWKueOBp+OBmeOAgicpOwogICAgY29uc3QgaGludD12YWx1ZT0+dHlwZW9mIHZhbHVlPT09J3N0cmluZyc/dmFsdWUudHJpbSgp',
  'LnNsaWNlKDAsMTAwKTonJzsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VPcmRlcklkLGNvZGU6ZGF0YS5jb2RlLG5hbWU6',
  'ZGF0YS5uYW1lLHBsYXRmb3JtOmRhdGEucGxhdGZvcm0sCiAgICAgIHN0b3JlOmhpbnQoZGF0YS5zdG9yZSksbWV0aG9kOmhpbnQoZGF0YS5tZXRob2QpLHBh',
  'dHRlcm5OYW1lOmhpbnQoZGF0YS5wYXR0ZXJuTmFtZSkscGhvdG9Vcmw6c2FmZVVybChkYXRhLnBob3RvVXJsKX07CiAgICBvcGVuSW1wb3J0KCk7CiAgfWNh',
  'dGNoKGVycm9yKXtmbGFzaCgn5qW95Zmo566h55CG44GL44KJ44Gu55m66YCB5L6d6aC844KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJyk7',
  'fQp9Cmdvb2dsZS5zY3JpcHQudXJsLmdldExvY2F0aW9uKGFzeW5jICh7aGFzaH0pPT57CiAgaWYoaGFzaD8uc3RhcnRzV2l0aCgnYWNjZXNzPScpKXsKICAg',
  'IGNvbnN0IHRva2VuPWhhc2guc2xpY2UoJ2FjY2Vzcz0nLmxlbmd0aCk7CiAgICBpZighL15bYS16MC05XXs0MH0kLy50ZXN0KHRva2VuKXx8IWF3YWl0IHNp',
  'Z25Jbih0b2tlbikpZmxhc2goJ+OCouOCr+OCu+OCuVVSTOOBjOeEoeWKueOBp+OBmeOAgicpOwogICAgcmV0dXJuOwogIH0KICByZWFkSW1wb3J0KGhhc2gp',
  'OwogIGxldCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3NhdmVkS2V5PWxvY2Fs',
  'U3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwp9KTsK',
  'c2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlzaWJpbGl0',
  'eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
