const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','color','size','platform','store','method','patternName','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes','mappings'];

function doPost(e) {
  const reply = data => ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
  if(e?.pathInfo==='artery/cancel')return reply(cancelPost_(e));
  try {
    const body = JSON.parse(e.postData.contents);
    if (!e.pathInfo && (body?.method==='arteryCancel' || (typeof body?.payload==='string' && body?.signature!==undefined && !body?.method)))
      return reply(cancelPost_(e));
    const {method,key,args} = body;
    const routes = {snapshot,accessLinks,updateSample,settingsUpdate,importInstrumentOrder,instrumentRoute,orderUpdate,qrUpload,qrRead,arteryDraft,arterySave,reviewArtery};
    if (!Object.prototype.hasOwnProperty.call(routes,method) || !Array.isArray(args)) throw Error('通信形式が不正です。');
    return reply({value:routes[method](key,...args)});
  } catch(error) {
    return reply({error:error.message||'通信に失敗しました。'});
  }
}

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
  return {color:'',size:'',...item,qr:item.qr ? true : null,qrRevision:item.qrRevision??(item.qr?1:0),stateRevision:item.stateRevision??0,version:revision};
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
    finishCancel_(ctx,cancelLog_(ctx));
    const settings=settings_(ctx);
    const items=rows_(ctx.orders).map(([,version,json])=>view_(JSON.parse(json),version));
    if(ctx.role!=='admin')return {role:ctx.role,items:items.filter(i=>!i.arteryCancel?.review),...settings};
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
  const product=text_(input.sourceProductId??input.code??'',100,false);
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
    if(['route','create','arteryCancel','arteryReview'].includes(entry.kind))break;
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
    finishCancel_(ctx,cancelLog_(ctx));
    const record=find_(ctx.orders,id);
    if(operation==='instrument'&&ctx.role!=='admin')throw Error('管理者のみ発送依頼を登録できます。');
    if(operation==='instrument'&&record)return {item:view_(record.item,record.version),existing:true};
    const old=record?.item;
    cancellationGuard_(old);
    if(before&&operation==='edit'&&old){
      if(ctx.role!=='admin')throw Error('管理者のみ発送依頼を編集できます。');
      const {merged,conflicts}=mergeFields_({color:'',size:'',...old},input.patch,{color:'',size:'',...before},ORDER_FIELDS);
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
      item={...old,id,code:text_(input.code??'',100,false),name:text_(input.name,100,true),color:text_(input.color??old?.color??'',100,false),size:text_(input.size??old?.size??'',100,false),platform:text_(input.platform,100,true),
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
    audit_(ctx,(item.code||item.name)+' · '+(!old?'依頼登録':old.state===item.state?'依頼編集':old.state+' → '+item.state));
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
    finishCancel_(ctx,cancelLog_(ctx));
    const record=find_(ctx.orders,id);
    if(!record||(!before&&record.version!==version))throw Error('依頼が更新されました。同期してから登録してください。');
    const item=record.item;
    cancellationGuard_(item);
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
    audit_(ctx,(item.code||item.name)+' · 発送情報を登録');
    return result;
  });
}
function qrRead(key,id,preview=false) {
  const ctx=context_(key);
  const record=locked_(()=>{finishCancel_(ctx,cancelLog_(ctx));return find_(ctx.orders,id_(id));});
  cancellationGuard_(record?.item);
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
  const seenLines=new Set();
  const items=raw.items.map((entry,index)=>{
    if(!entry||!Array.isArray(entry.components)||entry.components.length>30)throw Error('明細 '+(index+1)+' の構成SKUを確認してください。');
    const photoUrl=arteryText_(entry.photoUrl??'',2048,false,'写真URL');
    if(photoUrl&&!/^https:\/\/[A-Za-z0-9][A-Za-z0-9.-]*(?::[0-9]+)?(?:[/?#][^\s<>"\\]*)?$/i.test(photoUrl))
      throw Error('写真URLは公開HTTPS形式にしてください。');
    return {
      ...(entry.lineId===undefined?{}:{lineId:arteryIdentity_(entry.lineId,'固定明細ID')}),
      code:arteryText_(entry.code??'',100,false,'商品コード'),
      ...(entry.color?{color:arteryText_(entry.color,100,false,'カラー')}:{}),
      ...(entry.size?{size:arteryText_(entry.size,100,false,'サイズ')}:{}),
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
  for(const item of items){
    if(!item.lineId)continue;
    if(seenLines.has(item.lineId))throw Error('固定明細IDが重複しています。');
    seenLines.add(item.lineId);
  }
  if(seenLines.size&&seenLines.size!==items.length)throw Error('全行に固定明細IDが必要です。');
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
function instrumentSuggestion_(settings,payload) {
  const routes=settings?.routes??defaultRoutes_();
  const method=payload.method;
  const pattern=payload.patternName;
  const rules=(settings?.mappings??[]).filter(row=>row.source==='instrument');
  // 過去の履歴では送料が空欄でも、同じ元の発送方法の全候補を比較する。
  const related=rules.filter(row=>method&&row.fromMethod===method);
  const pick=rows=>{
    const valid=routes.filter(route=>rows.some(row=>row.store===route.store&&row.method===route.method));
    if(valid.length!==1||payload.store&&valid[0].store!==payload.store)return null;
    return {store:valid[0].store,method:valid[0].method};
  };
  if(!pattern&&related.length)return pick(related);
  const exact=related.filter(row=>pattern&&row.patternName===pattern);
  if(exact.length)return pick(exact);
  const byPattern=rules.filter(row=>pattern&&row.patternName===pattern&&!row.fromMethod);
  if(byPattern.length)return pick(byPattern);
  if(related.length){
    if(/mini|ミニ/i.test(pattern))return pick(related.filter(row=>/mini|ミニ/i.test(row.method)));
    return pick(related);
  }
  return shippingRoute_(routes,payload);
}

function resolveShippingRoute_(settings,payload) {
  if(payload.source==='instrument')return instrumentSuggestion_(settings,payload);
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
    finishCancel_(ctx,cancelLog_(ctx));
    checkArteryDraft_(ctx,payload);
    const {records,first}=arteryRecords_(ctx,payload);
    return {payload,existing:arterySummary_(records),assignment:first?.assignment??arteryDefaults_(payload),
      changed:!!first&&first.fingerprint!==arteryDigest_(JSON.stringify(payload)),suggestion:resolveShippingRoute_(settings_(ctx).settings,payload)};
  });
}
function arterySave(key,fragment,submission) {
  const ctx=arteryContext_(key), payload=arteryPayload_(fragment);
  return locked_(()=>{
    finishCancel_(ctx,cancelLog_(ctx));
    checkArteryDraft_(ctx,payload);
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
      return {id:arteryId_(payload,number),code:representative.code,name:representative.name,color:representative.color||'',size:representative.size||'',platform:payload.platform,
        store:route.store,method:route.method,patternName,location:'',instructions,photoUrl,flow:orderFlow_(route),
        state:'waiting',created:TS(),qr:null,statusHistory:[{at:TS(),by:'admin',from:null,to:'waiting',kind:'create'}],external:{source:'artery',sourceOrderId:payload.sourceOrderId,parcelGroupId:payload.parcelGroupId,
          number,parcelCount:payload.parcelCount,parcelId:payload.parcelGroupId+':'+number,fingerprint,assignment:grid,items:parts}};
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



// Artery -> 発送管理。RPC 公開関数には含めない。
const CANCEL_LEDGER_ = 'Artery取消履歴';
const CANCEL_KEY_ = 'ARTERY_CANCEL_SECRET';

function prepareArterySecret_() {
  locked_(()=>{
    const props=PropertiesService.getScriptProperties();
    if(!props.getProperty(CANCEL_KEY_)){
      props.setProperty(CANCEL_KEY_,(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''));
    }
  });
}

function cancelError_(code) {
  const error=new Error(code);
  error.cancelCode=code;
  throw error;
}

function cancelId_(value) {
  if(typeof value!=='string'||!/^[A-Za-z0-9_-]{1,128}$/.test(value))cancelError_('INVALID_EVENT');
  return value;
}

function signedCancel_(raw,secret,now) {
  if(!secret||secret.length<32)cancelError_('NOT_CONFIGURED');
  if(!raw||typeof raw.payload!=='string'||raw.payload.length>16000||
     !Number.isSafeInteger(raw.timestamp)||Math.abs(now-raw.timestamp)>300000||
     typeof raw.signature!=='string'||!/^[a-f0-9]{64}$/.test(raw.signature))cancelError_('UNAUTHORIZED');
  const message='artery.cancel.v1\n'+raw.timestamp+'\n'+raw.payload;
  const mac=Utilities.computeHmacSha256Signature(message,secret,Utilities.Charset.UTF_8);
  let diff=0;
  for(let i=0;i<32;i++)diff|=(mac[i]&255)^parseInt(raw.signature.slice(i*2,i*2+2),16);
  if(diff!==0)cancelError_('UNAUTHORIZED');
  let data;
  try {data=JSON.parse(raw.payload);}catch(e){cancelError_('INVALID_EVENT');}
  if(data?.version===1&&data.source==='artery'&&data.scope==='ping'&&Object.keys(data).length===3)
    return {scope:'ping'};
  if(!data||data.version!==1||data.source!=='artery'||!['order','group','partial'].includes(data.scope))
    cancelError_('INVALID_EVENT');
  const lines=data.cancelledLineIds??[];
  if(!Array.isArray(lines)||lines.length>100||data.scope==='partial'&&!lines.length)cancelError_('INVALID_EVENT');
  const group=data.scope==='order'?'':cancelId_(data.parcelGroupId);
  if(data.scope==='order'&&data.parcelGroupId)cancelError_('INVALID_EVENT');
  if(data.parcelCount!=null&&(data.scope==='order'||!Number.isInteger(data.parcelCount)||data.parcelCount<1||data.parcelCount>20))
    cancelError_('INVALID_EVENT');
  return {version:1,source:'artery',eventId:cancelId_(data.eventId),sourceOrderId:cancelId_(data.sourceOrderId),
    scope:data.scope,parcelGroupId:group,cancelledLineIds:[...new Set(lines.map(cancelId_))].sort(),parcelCount:data.parcelCount??null};
}

function cancelPost_(e) {
  try {
    const props=PropertiesService.getScriptProperties();
    const raw=e.postData.contents;
    if(raw.length>60000)cancelError_('INVALID_EVENT');
    let body;
    try {body=JSON.parse(raw);}catch(err){cancelError_('INVALID_EVENT');}
    const event=signedCancel_(body,props.getProperty(CANCEL_KEY_),TS());
    if(event.scope==='ping')return {ok:true,scope:'ping',version:1};
    return locked_(()=>{
      const book=SpreadsheetApp.openById(props.getProperty('ORDERS_DB'));
      return acceptCancel_({orders:book.getSheetByName('発送依頼')},event);
    });
  }catch(error){
    return {ok:false,error:error.cancelCode||'RETRY',retryable:!error.cancelCode||error.cancelCode==='NOT_CONFIGURED'};
  }
}

function cancelLog_(ctx) {
  return ctx.orders.getParent().getSheetByName(CANCEL_LEDGER_);
}
function cancelRows_(sheet) {
  return sheet&&sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,3).getValues():[];
}
function cancelMatches_(event,ext) {
  return ext?.source==='artery'&&ext.sourceOrderId===event.sourceOrderId&&
    (event.scope==='order'||ext.parcelGroupId===event.parcelGroupId);
}
function checkArteryDraft_(ctx,payload) {
  const events=cancelRows_(cancelLog_(ctx));
  if(events.some(([,json])=>cancelMatches_(JSON.parse(json),payload)))
    throw Error('Arteryで取消済みの出荷または荷物です。以前の下書きは登録できません。管理者が要確認を確認してください。');
}

function cancellationPlan_(rows,event) {
  const result={ok:true,eventId:event.eventId,duplicate:false,cancelled:0,alreadyCancelled:0,
    unregistered:0,needsReview:0,changed:0,parcelIds:[],orderIds:[],missingParcelIds:[]};
  const steps=[];
  const present=new Set();
  let count=event.parcelCount||0;
  for(const [id,,json] of rows){
    const order=JSON.parse(json), ext=order.external;
    if(!cancelMatches_(event,ext))continue;
    present.add(ext.number);
    if(event.scope!=='order')count=Math.max(count,ext.parcelCount||ext.assignment?.length||0);
    const partial=event.scope==='partial';
    const unknown=partial&&(!ext.items?.length||ext.items.some(item=>!item.lineId));
    const ids=partial?event.cancelledLineIds:[];
    if(partial&&!unknown&&!ext.items.some(item=>ids.includes(item.lineId)))continue;
    result.parcelIds.push(ext.parcelId);
    result.orderIds.push(id);
    if(order.state==='cancelled'){result.alreadyCancelled++;continue;}
    const shipped=['done','notified'].includes(order.state);
    const action=shipped?'shipped':partial?'hold':'cancel';
    const past=order.arteryCancel;
    if(action==='cancel')result.cancelled++;
    else result.needsReview++;
    if(past&&(past.full||partial&&ids.every(k=>past.lines.includes(k))))continue;
    steps.push({id,action,unknown});
  }
  if(!present.size&&!count)result.unregistered=1;
  if(event.scope==='partial'&&present.size&&!result.orderIds.length)result.lineMismatch=true;
  for(let n=1;n<=count;n++)if(!present.has(n)){
    result.unregistered++;
    result.missingParcelIds.push(event.parcelGroupId+':'+n);
  }
  result.changed=steps.length;
  return {event,at:TS(),steps,result};
}

function cancelState_(item,state,kind,by,eventId) {
  const from=item.state;
  item.state=state;
  item.stateRevision=(item.stateRevision||0)+1;
  item.statusHistory=[{at:TS(),by,from,to:state,kind,eventId},...(item.statusHistory||[])].slice(0,20);
}

function applyCancelPlan_(ctx,plan) {
  for(const step of plan.steps){
    const record=find_(ctx.orders,step.id);
    if(!record||!cancelMatches_(plan.event,record.item.external))throw Error('荷物を再確認してください。');
    const item=record.item;
    const old=item.arteryCancel;
    if(old?.eventId===plan.event.eventId)continue;
    item.arteryCancel={eventId:plan.event.eventId,at:plan.at,full:plan.event.scope!=='partial',
      lines:[...new Set([...(old?.lines||[]),...plan.event.cancelledLineIds])],
      unknown:!!step.unknown,review:step.action==='cancel'?'':step.action};
    const next=step.action==='cancel'?'cancelled':step.action==='hold'?'hold':item.state;
    cancelState_(item,next,'arteryCancel','artery',plan.event.eventId);
    writeOrder_(ctx,record,item);
  }
}

// Write-ahead receipt. Only one pending row can exist under the script lock.
// Before allowing the next edit, replay interrupted writes using the per-parcel event marker.
function finishCancel_(ctx,sheet) {
  const end=sheet?.getLastRow()||0;
  if(end<2)return;
  const [status,,json]=sheet.getRange(end,1,1,3).getValues()[0];
  if(status==='pending'){
    applyCancelPlan_(ctx,JSON.parse(json));
    sheet.getRange(end,1).setValue('committed');
    SpreadsheetApp.flush();
  }
}

function acceptCancel_(ctx,event) {
  let sheet=cancelLog_(ctx);
  if(!sheet){
    sheet=ctx.orders.getParent().insertSheet(CANCEL_LEDGER_);
  }
  if(!sheet.getLastRow())sheet.appendRow(['状態','取消情報','処理結果と対象','受信日時']);
  finishCancel_(ctx,sheet);
  const encoded=JSON.stringify(event);
  const prior=cancelRows_(sheet).find(([,body])=>JSON.parse(body).eventId===event.eventId);
  if(prior){
    if(prior[1]!==encoded)cancelError_('EVENT_CONFLICT');
    return {...JSON.parse(prior[2]).result,duplicate:true,changed:0,cancelled:0};
  }
  const plan=cancellationPlan_(rows_(ctx.orders),event);
  const data=JSON.stringify(plan);
  if(data.length>48000)cancelError_('EVENT_TOO_LARGE');
  sheet.appendRow(['pending',encoded,data,plan.at]);
  SpreadsheetApp.flush();
  finishCancel_(ctx,sheet);
  return plan.result;
}

function cancellationGuard_(item) {
  if(item?.arteryCancel?.review||item?.arteryCancel&&item.state==='cancelled')
    throw Error('Arteryの出荷取消が届いています。最新の一覧を確認してください。');
}

// Operator confirms remaining quantities. No SKU/name matching for legacy imports.
function reviewArtery(key,id,version,action,quantities,note) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ確認できます。');
  return locked_(()=>{
    finishCancel_(ctx,cancelLog_(ctx));
    const record=find_(ctx.orders,id_(id));
    const item=record?.item, cancel=item?.arteryCancel;
    if(!cancel?.review||record.version!==version||item.external?.source!=='artery')
      throw Error('状態が変わりました。再度確認してください。');
    const reason=text_(note,240,true);
    const previousState=item.state;
    if(cancel.review==='shipped'){
      if(action!=='ack'||!['done','notified'].includes(item.state))throw Error('発送後は確認のみ可能です。');
    }else if(item.state==='hold'&&action==='cancel'){
      item.state='cancelled';
    }else if(item.state==='hold'&&action==='resume'){
      const parts=item.external.items;
      if(!Array.isArray(quantities)||quantities.length!==parts.length)throw Error('全明細の残数を入力してください。');
      const remain=parts.flatMap((part,i)=>{
        const n=quantities[i];
        if(!Number.isInteger(n)||n<0||n>part.quantity||n&&cancel.lines.includes(part.lineId))
          throw Error('取消明細は0、他の明細は元の数量以下にしてください。');
        if(!n)return [];
        const components=part.components.map(c=>{
          const units=c.quantity*n/part.quantity;
          if(!Number.isInteger(units))throw Error('構成SKUの数量が割り切れません。');
          return {...c,quantity:units};
        });
        return [{...part,quantity:n,components}];
      });
      if(!remain.length)throw Error('残る商品がなければ荷物をキャンセルしてください。');
      if(cancel.unknown&&remain.every((r,i)=>r.quantity===parts[i].quantity)&&remain.length===parts.length&&
         !reason.startsWith('対象外確認:'))throw Error('旧明細で変更なしの場合は「対象外確認:」から始まる確認理由が必要です。');
      const memo=remain.map(r=>[r.label+'｜商品コード '+r.code+'｜販売コード '+r.salesCode+'｜数量 '+r.quantity,
        ...r.components.map(c=>'  '+c.skuCode+' '+c.name+' '+c.quantity+'点')].join('\n')).join('\n');
      if(memo.length>ARTERY_MEMO_LIMIT)throw Error('発送メモが長すぎます。');
      if(parts[0].lineId!==remain[0].lineId||parts[0].code!==remain[0].code){
        item.color=remain[0].color||'';
        item.size=remain[0].size||'';
      }
      item.external.items=remain;
      item.code=remain[0].code;
      item.name=remain[0].name;
      item.instructions=memo;
      if(!remain.some(r=>r.photoUrl===item.photoUrl))item.photoUrl=remain[0].photoUrl||'';
      item.qrRevision=(item.qrRevision??(item.qr?1:0))+1;
      item.qr=null;
      item.state='waiting';
    }else throw Error('確認操作が不正です。');
    const target=item.state;
    item.state=previousState;
    item.arteryCancel={...cancel,review:'',resolvedAt:TS(),note:reason};
    cancelState_(item,target,'arteryReview','admin',cancel.eventId);
    if(JSON.stringify(item).length>49000)throw Error('データ容量を確認してください。');
    const saved=writeOrder_(ctx,record,item);
    audit_(ctx,'Artery 取消確認 '+cancel.eventId+' '+action+' '+item.id+' '+reason);
    return saved;
  });
}

const APP_HTML = [
  'PCFkb2N0eXBlIGh0bWw+CjxodG1sIGxhbmc9ImphIj48aGVhZD48bWV0YSBjaGFyc2V0PSJ1dGYtOCI+PHRpdGxlPueZuumAgeeuoeeQhjwvdGl0bGU+PGxpbmsgcmVsPSJpY29uIiBocmVmPSJkYXRhOmltYWdlL3N2Zyt4bWwsJTNDc3ZnIHhtbG5zPSUyN2h0dHA6Ly93d3cudzMub3JnLzIwMDAvc3ZnJTI3IHZpZXdCb3g9JTI3MCAwIDY0IDY0JTI3JTNFJTNDdGV4dCB5PSUyNzUzJTI3IGZvbnQtc2l6ZT0lMjc1MiUyNyUzRSVGMCU5RiU5MyVBNiUzQy90ZXh0JTNFJTNDL3N2ZyUzRSI+PHN0eWxlPjpyb290ey0tcHJpbWFyeS1ibHVlOiMxNjU3YTd9LmJyYW5kIHNwYW57Zm9udC1zaXplOjEuMzVyZW19LmNhdGFsb2cgbGl7ZmxleC13cmFwOndyYXB9LmNhdGFsb2cgbGkgYnV0dG9ue2ZsZXg6bm9uZX0qe2JveC1zaXppbmc6Ym9yZGVyLWJveH1ib2R5e21hcmdpbjowO2JhY2tncm91bmQ6I2Y1ZjdmYTtjb2xvcjojMTMyNDNhO2ZvbnQ6MTZweC8xLjU1IHN5c3RlbS11aSxzYW5zLXNlcmlmfWhlYWRlcntiYWNrZ3JvdW5kOndoaXRlO2JvcmRlci1ib3R0b206MXB4IHNvbGlkICNkY2U0ZWF9LmJhcixtYWlue21heC13aWR0aDoxMTIwcHg7bWFyZ2luOmF1dG87cGFkZGluZzoxNHB4IDIwcHh9LmJhciwuaGVhZGluZywubGluZSwuYWN0aW9ucyxuYXYsLmZpbHRlcnMsLnRvb2xze2Rpc3BsYXk6ZmxleDthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjEwcHg7ZmxleC13cmFwOndyYXB9LmJhciwuaGVhZGluZ3tqdXN0aWZ5LWNvbnRl',
  'bnQ6c3BhY2UtYmV0d2Vlbn0uYnJhbmR7Zm9udC13ZWlnaHQ6ODUwO2NvbG9yOiMxMzI0M2E7dGV4dC1kZWNvcmF0aW9uOm5vbmU7Zm9udC1zaXplOjEuMjhyZW19LmJyYW5kIHNtYWxsLC5iYWRnZXtiYWNrZ3JvdW5kOiNlOWYxZmE7Ym9yZGVyLXJhZGl1czo5OTlweDtwYWRkaW5nOjNweCA5cHg7Zm9udC1zaXplOi44cmVtfS5ub3RpY2V7YmFja2dyb3VuZDojZmZmN2RmO2JvcmRlcjoxcHggc29saWQgI2VhZDlhMztwYWRkaW5nOjEwcHggMTRweDtib3JkZXItcmFkaXVzOjEwcHg7Zm9udC1zaXplOi44OHJlbX1oMSxoMixwe21hcmdpbjowIDAgMTBweH1oMXtmb250LXNpemU6Y2xhbXAoMS41NXJlbSw0dncsMnJlbSl9aDJ7Zm9udC1zaXplOjEuMnJlbTtvdmVyZmxvdy13cmFwOmFueXdoZXJlfWJ1dHRvbixpbnB1dCxzZWxlY3QsdGV4dGFyZWF7Zm9udDppbmhlcml0fWJ1dHRvbixpbnB1dCxzZWxlY3QsdGV4dGFyZWF7Ym9yZGVyOjFweCBzb2xpZCAjYWFiYWM5O2JvcmRlci1yYWRpdXM6OXB4O2JhY2tncm91bmQ6d2hpdGU7Y29sb3I6aW5oZXJpdDtwYWRkaW5nOjhweCAxMnB4O21pbi1oZWlnaHQ6NDRweH1idXR0b257Y3Vyc29yOnBvaW50ZXI7Zm9udC13ZWlnaHQ6NzAwfWJ1dHRvbjpob3Zlcntib3JkZXItY29sb3I6dmFyKC0tcHJpbWFyeS1ibHVlKX1idXR0b246Zm9jdXMtdmlzaWJsZSxpbnB1dDpmb2N1cy12aXNpYmxlLHNlbGVjdDpmb2N1cy12aXNpYmxlLHRleHRhcmVhOmZvY3VzLXZpc2libGV7b3V0bGluZToz',
  'cHggc29saWQgIzMwNmJiYTtvdXRsaW5lLW9mZnNldDoycHh9YnV0dG9uW2FyaWEtcHJlc3NlZD10cnVlXSwucHJpbWFyeXtjb2xvcjp3aGl0ZTtiYWNrZ3JvdW5kOnZhcigtLXByaW1hcnktYmx1ZSk7Ym9yZGVyLWNvbG9yOnZhcigtLXByaW1hcnktYmx1ZSl9LmRhbmdlcntjb2xvcjojOWQyMzIzfWJ1dHRvbjpkaXNhYmxlZHtvcGFjaXR5Oi41NTtjdXJzb3I6ZGVmYXVsdH0uc3RhdHN7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoMywxZnIpO2dhcDo4cHg7bWFyZ2luOjEycHggMH0uc3RhdHMgYnV0dG9ue3RleHQtYWxpZ246bGVmdDtmb250LXNpemU6Ljg1cmVtO3BhZGRpbmc6OHB4fS5zdGF0cyBzdHJvbmd7ZGlzcGxheTpibG9jaztmb250LXNpemU6MS40NXJlbX0uZmlsdGVyc3ttYXJnaW46MTJweCAwfS5maWx0ZXJzIGlucHV0e2ZsZXg6MTttaW4td2lkdGg6MTg1cHh9LmNhcmRze2Rpc3BsYXk6Z3JpZDtncmlkLXRlbXBsYXRlLWNvbHVtbnM6cmVwZWF0KGF1dG8tZml0LG1pbm1heChtaW4oMTAwJSwzMjVweCksMWZyKSk7Z2FwOjEycHh9LmNhcmQsLmVtcHR5e2JhY2tncm91bmQ6d2hpdGU7Ym9yZGVyOjFweCBzb2xpZCAjZGNlNGVhO2JvcmRlci1yYWRpdXM6MTRweDtwYWRkaW5nOjE2cHh9LmNhcmR7bWluLXdpZHRoOjA7b3ZlcmZsb3ctd3JhcDphbnl3aGVyZX0uc3VidGxle2NvbG9yOiM0NTVjNzM7Zm9udC1zaXplOi44OHJlbX0uYmFkZ2VzLC5hY3Rpb25ze21hcmdpbi10b3A6MTBw',
  'eH0ud2FpdGluZ3tiYWNrZ3JvdW5kOiNmZmYwYzc7Y29sb3I6IzY3NDUwMH0ucGFja2Vke2JhY2tncm91bmQ6I2Q5ZWVmYjtjb2xvcjojMTY0NDY3fS5kb25lLC5ub3RpZmllZHtiYWNrZ3JvdW5kOiNkOGYxZTc7Y29sb3I6IzA3NTIzZH0uY2FuY2VsbGVke2JhY2tncm91bmQ6I2VjZWZmMztjb2xvcjojNGQ0ZjU1fS5pbnN0cnVjdGlvbnN7d2hpdGUtc3BhY2U6cHJlLXdyYXA7YmFja2dyb3VuZDojZjJmNmZhO3BhZGRpbmc6OHB4O2JvcmRlci1yYWRpdXM6OHB4O21hcmdpbi10b3A6OHB4fS50b29sc3ttYXJnaW4tdG9wOjE2cHh9ZGlhbG9ne2JvcmRlcjowO2JvcmRlci1yYWRpdXM6MTVweDtwYWRkaW5nOjE4cHg7d2lkdGg6bWluKDk0dncsNTQwcHgpO21heC1oZWlnaHQ6OTBkdmg7Y29sb3I6aW5oZXJpdH1kaWFsb2c6OmJhY2tkcm9we2JhY2tncm91bmQ6IzExMjIzOGE4fWRpYWxvZyBpbWd7ZGlzcGxheTpibG9jazttYXgtd2lkdGg6MTAwJTttYXgtaGVpZ2h0OjYyZHZoO29iamVjdC1maXQ6Y29udGFpbjttYXJnaW46MTBweCBhdXRvfWRpYWxvZyBmb3Jte2Rpc3BsYXk6Z3JpZDtnYXA6MTBweH1sYWJlbHtkaXNwbGF5OmdyaWQ7Z2FwOjNweDtmb250LXdlaWdodDo2NTB9bGFiZWwgaW5wdXQsbGFiZWwgc2VsZWN0LGxhYmVsIHRleHRhcmVhe3dpZHRoOjEwMCU7Zm9udC13ZWlnaHQ6NDAwfS5jaGVja3tkaXNwbGF5OmZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO2dhcDo4cHh9LmNoZWNrIGlucHV0e3dpZHRoOjIycHh9LmVu',
  'dHJ5e2JvcmRlci10b3A6MXB4IHNvbGlkICNkY2U0ZWE7cGFkZGluZzoxMHB4IDA7d2hpdGUtc3BhY2U6cHJlLXdyYXA7b3ZlcmZsb3ctd3JhcDphbnl3aGVyZX0uZXJyb3J7Y29sb3I6IzlkMjMyM30jc3RhdHVzOm5vdCg6ZW1wdHkpe3Bvc2l0aW9uOmZpeGVkO2JvdHRvbToxNHB4O2xlZnQ6NTAlO3RyYW5zZm9ybTp0cmFuc2xhdGVYKC01MCUpO2JhY2tncm91bmQ6IzEzMjQzYTtjb2xvcjp3aGl0ZTtwYWRkaW5nOjEwcHggMThweDtib3JkZXItcmFkaXVzOjhweDt3aWR0aDptYXgtY29udGVudDttYXgtd2lkdGg6OTB2dztwb2ludGVyLWV2ZW50czpub25lfUBtZWRpYShtYXgtd2lkdGg6NjAwcHgpey5iYXIsbWFpbntwYWRkaW5nOjEwcHggMTJweH0uYmFyIG5hdnt3aWR0aDoxMDAlfS5iYXIgbmF2IGJ1dHRvbiwuYWN0aW9ucyBidXR0b257ZmxleDoxfS5zdGF0cyBidXR0b257Zm9udC1zaXplOi43OHJlbX0uZmlsdGVycyBzZWxlY3R7ZmxleDoxfS5jYXJke3BhZGRpbmc6MTNweH19Ci5waG90b3tmb250LXNpemU6Ljg3NXJlbTttYXJnaW46LTNweCAwIDhweH0ucGhvdG8gYXtjb2xvcjojMTI1NThjfS5jYXJkIGRldGFpbHMsZGV0YWlscy5jYXJke21hcmdpbi10b3A6MTJweH1zdW1tYXJ5e21pbi1oZWlnaHQ6MzhweDtjdXJzb3I6cG9pbnRlcjtmb250LXdlaWdodDo3MDB9CgoucGxhY2Vze2Rpc3BsYXk6ZmxleDtmbGV4LXdyYXA6d3JhcDtnYXA6OHB4O21hcmdpbjoxMnB4IDB9LnBsYWNlcyBidXR0b257ZmxleDpub25l',
  'fS5jYXRhbG9ne2xpc3Qtc3R5bGU6bm9uZTtwYWRkaW5nOjA7bWFyZ2luOjAgMCAxMnB4fS5jYXRhbG9nIGxpe2Rpc3BsYXk6ZmxleDthbGlnbi1pdGVtczpjZW50ZXI7Z2FwOjhweDtwYWRkaW5nOjhweCAwO2JvcmRlci1ib3R0b206MXB4IHNvbGlkICNkY2U0ZWF9LmNhdGFsb2cgbGkgc3BhbntmbGV4OjE7b3ZlcmZsb3ctd3JhcDphbnl3aGVyZX0uc2V0dGluZ3Mtcm91dGVze21hcmdpbi10b3A6MTJweH1AbWVkaWEobWF4LXdpZHRoOjc2N3B4KXsuY2FyZHN7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgwLDFmcil9fQojY2FyZHN7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOm1pbm1heCgwLDFmcil9CgpbaGlkZGVuXXtkaXNwbGF5Om5vbmUhaW1wb3J0YW50fSNzaGVsbCAudG9vbGJhcntkaXNwbGF5OmZsZXg7Z2FwOjhweDthbGlnbi1pdGVtczpjZW50ZXI7ZmxleC13cmFwOndyYXA7bWFyZ2luLWJvdHRvbToxOHB4fS5zaGFyZS1saW5re2Rpc3BsYXk6aW5saW5lLWZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO3BhZGRpbmc6OHB4IDE0cHg7bWluLWhlaWdodDo0NHB4O2JhY2tncm91bmQ6dmFyKC0tcHJpbWFyeS1ibHVlKTtjb2xvcjp3aGl0ZTtib3JkZXItcmFkaXVzOjlweDtmb250LXdlaWdodDo3MDA7dGV4dC1kZWNvcmF0aW9uOm5vbmV9ZmllbGRzZXR7bWluLXdpZHRoOjA7Ym9yZGVyOjFweCBzb2xpZCAjZGNlNGVhO2JvcmRlci1yYWRpdXM6OXB4O3BhZGRpbmc6MTJweH1maWVsZHNldCBsYWJlbHttYXJnaW46NnB4',
  'IDB9PC9zdHlsZT48L2hlYWQ+Cjxib2R5PjxoZWFkZXI+PGRpdiBjbGFzcz0iYmFyIj48c3Ryb25nIGNsYXNzPSJicmFuZCI+PHNwYW4gYXJpYS1oaWRkZW49InRydWUiPvCfk6Y8L3NwYW4+IOeZuumAgeeuoeeQhjwvc3Ryb25nPjxuYXYgaGlkZGVuIGFyaWEtbGFiZWw9IueUu+mdouWIh+OCiuabv+OBiCI+PGJ1dHRvbiBpZD0iYWRtaW4iPueuoeeQhuiAhTwvYnV0dG9uPjxidXR0b24gaWQ9IndvcmtlciI+55m66YCB5ouF5b2T6ICF55S76Z2iPC9idXR0b24+PGJ1dHRvbiBpZD0ic2V0dGluZ3MiPuioreWumjwvYnV0dG9uPjwvbmF2PjwvZGl2PjwvaGVhZGVyPgo8bWFpbj4KPHNlY3Rpb24gaWQ9InNoZWxsIiBoaWRkZW4+PGRpdiBjbGFzcz0idG9vbGJhciI+PHN0cm9uZyBpZD0iYWN0b3IiPjwvc3Ryb25nPjxhIGlkPSJwYWdlcy1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj7mlrDjgZfjgYTnmbrpgIHnrqHnkIbjgpLplovjgY88L2E+PGJ1dHRvbiBpZD0ic3luYyI+5pyA5paw44Gr44GZ44KLPC9idXR0b24+PGJ1dHRvbiBpZD0ibG9nb3V0Ij7jg63jgrDjgqLjgqbjg4g8L2J1dHRvbj48c3BhbiBpZD0ic3luYy1zdGF0dXMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3NwYW4+PC9kaXY+PGRpdiBpZD0iYXBwIj48L2Rpdj48L3NlY3Rpb24+PC9tYWluPgo8ZGl2IGlkPSJzdGF0dXMiIHJvbGU9InN0YXR1cyI+PC9kaXY+PGRpYWxvZyBpZD0iZGlhbG9nIiBh',
  'cmlhLWxhYmVsbGVkYnk9ImRpYWxvZy10aXRsZSI+PC9kaWFsb2c+CjxzY3JpcHQgdHlwZT0ibW9kdWxlIj5jb25zdCBzdG9yZXMgPSBbJ+OCu+ODluODs+OCpOODrOODluODsycsJ+ODleOCoeODn+ODquODvOODnuODvOODiCcsJ+ODreODvOOCveODsycsJ+ODneOCueODiOaKleWHvSddOwpjb25zdCBwbGF0Zm9ybXMgPSBbJ+ODoeODq+OCq+ODqicsJ+ODoeODq+OCq+ODqlNob3BzJywn44Ok44OV44Kq44KvJywn44Gd44Gu5LuWJ107CmNvbnN0IHN0YXRlcyA9IHt3YWl0aW5nOifmorHljIXlvoXjgaEnLHBhY2tlZDon55m66YCB5b6F44GhJyxkb25lOifnmbrpgIHmuIjjgb/jg7vmnKrpgJrnn6UnLG5vdGlmaWVkOifjg5Xjg6rjg57jgrXjgqTjg4jnmbrpgIHpgJrnn6XmuIjjgb8nLGNhbmNlbGxlZDon44Kt44Oj44Oz44K744OrJ307CmNvbnN0IGlzU2hpcHBlZCA9IGl0ZW0gPT4gWydkb25lJywnbm90aWZpZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKY29uc3QgaXNPcGVuID0gaXRlbSA9PiBbJ3dhaXRpbmcnLCdwYWNrZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKCgpjb25zdCBhcHAgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYXBwJyk7CmNvbnN0IGRpYWxvZyA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2cnKTsKY29uc3Qgbm90aWNlID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N0YXR1cycpOwpjb25zdCByb2xlcyA9IFsnYWRtaW4nLCd3b3JrZXInLCdzZXR0aW5ncyddOwovLyBJbmNy',
  'ZWFzZSBmb3IgZXZlcnkgcHVibGlzaGVkIGFwcCB1cGRhdGUgc28gYW4gYWxyZWFkeSBvcGVuIHRhYiBrZWVwcyBpdHMgb3JpZ2luYWwgbGFiZWwuCmNvbnN0IEFQUF9WRVJTSU9OPScyNyc7CmNvbnN0IExPR0lOX1NUT1JBR0U9J3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5JzsKY29uc3QgTE9HSU5fVVJMPSdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFItZVlYRDlWRmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnOwpjb25zdCBhc1dvcmtlcj0oKT0+YWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nd29ya2VyJzsKY29uc3QgZGF0ZSA9IG5ldyBJbnRsLkRhdGVUaW1lRm9ybWF0KCdqYS1KUCcse2RhdGVTdHlsZTonc2hvcnQnLHRpbWVTdHlsZTonc2hvcnQnfSk7CmxldCBwZW5kaW5nSW1wb3J0PW51bGw7CmxldCBpdGVtcz1bXSwgcm9sZT0nd29ya2VyJywgYWNjb3VudD1udWxsLCBrZXk9JycsIHNldHRpbmdzVmVyc2lvbj0wLCByZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZSwgd3JpdGVTZXF1ZW5jZT0wOwpsZXQgZmlsdGVyPSd3YWl0aW5nJywgc3RvcmVGaWx0ZXIgPSAnJywgcXVlcnkgPSAnJywgbGltaXQgPSAyNDsKbGV0IHNhdmluZyA9IGZhbHNlLCBub3RpY2VUaW1lcjsKY29uc3QgZXNjID0gdmFsdWUgPT4gU3RyaW5nKHZhbHVlID8/ICcnKS5yZXBsYWNlKC9bJjw+IiddL2csIGMgPT4gKHsnJic6JyZhbXA7JywnPCc6JyZs',
  'dDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBidG4gPSAoYWN0aW9uLGxhYmVsLHN0eWxlPScnKSA9PiBgPGJ1dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSIke2FjdGlvbn0iIGNsYXNzPSIke3N0eWxlfSI+JHtsYWJlbH08L2J1dHRvbj5gOwpjb25zdCBvcHRpb25zID0gKHZhbHVlcyxjdXJyZW50KSA9PiB2YWx1ZXMubWFwKChbdmFsdWUsbGFiZWxdKSA9PiBgPG9wdGlvbiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgJHt2YWx1ZT09PWN1cnJlbnQ/J3NlbGVjdGVkJzonJ30+JHtlc2MobGFiZWwpfTwvb3B0aW9uPmApLmpvaW4oJycpOwpjb25zdCBub3JtYWxpemUgPSB2YWx1ZSA9PiB2YWx1ZS5ub3JtYWxpemUoJ05GS0MnKS50b0xvd2VyQ2FzZSgpOwpjb25zdCBuZWVkc1FyID0gaXRlbSA9PiBpc09wZW4oaXRlbSkgJiYgaXRlbS5mbG93LnFyQnkgIT09ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgcGVuZGluZ05vdGlmaWNhdGlvbj1pdGVtPT5pdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb247CmNvbnN0IGZpbHRlcnMgPSB7CiAgYWxsOlsn44GZ44G544GmJywgKCkgPT4gdHJ1ZV0sb3BlbjpbJ+acqueZuumAgeOBmeOBueOBpicsaXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2FpdGluZyxpPT5pLnN0YXRlPT09J3dhaXRpbmcnXSxwYWNrZWQ6W3N0YXRlcy5wYWNrZWQsaT0+aS5zdGF0ZT09PSdwYWNrZWQnXSwKICBkb25l',
  'OltzdGF0ZXMuZG9uZSxwZW5kaW5nTm90aWZpY2F0aW9uXSxub3RpZmllZDpbc3RhdGVzLm5vdGlmaWVkLGk9Pmkuc3RhdGU9PT0nbm90aWZpZWQnXSwKICBxcjpbJ1FS44Kz44O844OJ5pyq55m76YyyJyxuZWVkc1FyXSwKICBub3RpZmljYXRpb246WyfnmbrpgIHpgJrnn6XmnKrlh6bnkIYnLHBlbmRpbmdOb3RpZmljYXRpb25dLGNhbmNlbGxlZDpbc3RhdGVzLmNhbmNlbGxlZCxpPT5pLnN0YXRlPT09J2NhbmNlbGxlZCddCn07CmNvbnN0IHBvc3QgPSBpdGVtID0+IGl0ZW0uc3RvcmUgPT09ICfjg53jgrnjg4jmipXlh70nOwpjb25zdCBzYWZlVXJsID0gdmFsdWUgPT4gewogIHRyeSB7Y29uc3QgdXJsPW5ldyBVUkwodmFsdWUpO3JldHVybiBbJ2h0dHA6JywnaHR0cHM6J10uaW5jbHVkZXModXJsLnByb3RvY29sKT91cmwuaHJlZjonJzt9CiAgY2F0Y2h7cmV0dXJuICcnO30KfTsKY29uc3QgYmFkZ2VzID0gaXRlbSA9PiAnPHNwYW4gY2xhc3M9ImJhZGdlIj4nKyhpdGVtLnFyPydRUueZu+mMsua4iOOBvyc6aXRlbS5mbG93LnFyQnk9PT0nbm9uZSc/J1FS5LiN6KaBJzonUVLmnKrnmbvpjLIgwrcgJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSkrJzwvc3Bhbj4nOwpjb25zdCBkZWZhdWx0cyA9ICgpID0+ICh7cGxhY2VzOlsuLi5zdG9yZXNdLG1ldGhvZHM6WyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nLCfjgobjgYbjg5HjgrHj',
  'g4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10sbG9nOltdfSk7CmNvbnN0IHFyUm9sZXM9e2FkbWluOifnrqHnkIbogIUnLHdvcmtlcjon55m66YCB5ouF5b2T6ICFJyxub25lOifnmbvpjLLkuI3opoEnfTsKY29uc3QgZGVmYXVsdEZsb3c9c3RvcmU9PnN0b3JlPT09J+ODneOCueODiOaKleWHvSc/e3FyQnk6J3dvcmtlcicscGFjazpmYWxzZX06e3FyQnk6J2FkbWluJyxwYWNrOnRydWV9Owpjb25zdCB3aXRoRmxvdz1pdGVtPT4oey4uLml0ZW0sZmxvdzppdGVtLmZsb3c/P3suLi5kZWZhdWx0RmxvdyhpdGVtLnN0b3JlKSwuLi4oaXRlbS5xclJlcXVpcmVkPT09ZmFsc2UmJiFwb3N0KGl0ZW0pP3txckJ5Oidub25lJ306e30pfX0pOwpjb25zdCBmbG93TGFiZWw9Zmxvdz0+KGZsb3cucGFjaz8n55m66YCB5b6F44Gh44KS57WM55SxJzon55u05o6l55m66YCB5riI44G/JykrKGZsb3cuc2tpcE5vdGlmaWNhdGlvbj8n77yI55m66YCB6YCa55+l5LiN6KaB77yJJzonJyk7CmNvbnN0IHN0YXRlTGFiZWw9KGl0ZW0sc3RhdGU9aXRlbS5zdGF0ZSk9PnN0YXRlPT09J2RvbmUnJiZpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbj8n55m66YCB5riI44G/77yI6YCa55+l5LiN6KaB77yJJzpzdGF0ZXNbc3RhdGVdOwpmdW5jdGlvbiB1bmRvSW5kZXgoaXRlbSl7CiAgZm9yKGNvbnN0IFtpbmRleCxlbnRyeV0gb2YgKGl0ZW0uc3RhdHVzSGlzdG9yeT8/W10pLmVudHJpZXMoKSl7CiAgICBpZihl',
  'bnRyeS5raW5kPT09J3JvdXRlJ3x8ZW50cnkua2luZD09PSdjcmVhdGUnKWJyZWFrOwogICAgaWYoZW50cnkua2luZD09PSdtb3ZlJyYmIWVudHJ5LnJldmVydGVkKXsKICAgICAgcmV0dXJuIGVudHJ5LnRvPT09aXRlbS5zdGF0ZSYmKHJvbGU9PT0nYWRtaW4nfHxlbnRyeS5ieT09PSd3b3JrZXInfHxlbnRyeS5hc1dvcmtlcik/aW5kZXg6LTE7CiAgICB9CiAgfQogIHJldHVybiAtMTsKfQpsZXQgaGlzdG9yeU9wZW49ZmFsc2U7CmZ1bmN0aW9uIHJlbmRlckhpc3RvcnkoKXsKICBjb25zdCB0YXJnZXQ9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoaXBwaW5nLWhpc3RvcnknKTsKICBjb25zdCBmb3JtYXQ9KGl0ZW0sZW50cnkpPT5kYXRlLmZvcm1hdChlbnRyeS5hdCkrJyDCtyAnKyhlbnRyeS5ieT09PSd3b3JrZXInPyfnmbrpgIHmi4XlvZPogIUnOifnrqHnkIbogIUnKSsnIMK3ICcrCiAgICAoZW50cnkua2luZD09PSdjcmVhdGUnPyfkvp3poLznmbvpjLInOmVudHJ5LmtpbmQ9PT0ncm91dGUnPyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOmVudHJ5LmtpbmQ9PT0ndW5kbyc/J+eKtuaFi+OCkuaIu+OBmSc6J+eKtuaFi+OCkuWkieabtCcpKwogICAgJyDCtyAnKyhlbnRyeS5mcm9tP3N0YXRlTGFiZWwoaXRlbSxlbnRyeS5mcm9tKSsnIOKGkiAnOicnKStzdGF0ZUxhYmVsKGl0ZW0sZW50cnkudG8pOwogIGNvbnN0IGdyb3Vwcz1pdGVtcy5maWx0ZXIoaXRlbT0+aXRlbS5zdGF0dXNIaXN0b3J5Py5sZW5ndGgpCiAg',
  'ICAuc29ydCgoYSxiKT0+Yi5zdGF0dXNIaXN0b3J5WzBdLmF0LWEuc3RhdHVzSGlzdG9yeVswXS5hdCk7CiAgdGFyZ2V0LmlubmVySFRNTD0nPGRldGFpbHMgJysoaGlzdG9yeU9wZW4/J29wZW4nOicnKSsnPjxzdW1tYXJ5PueZuumAgeWxpeattO+8iCcrZ3JvdXBzLmxlbmd0aCsn5ZWG5ZOB77yJPC9zdW1tYXJ5PicrCiAgICAoZ3JvdXBzLm1hcChpdGVtPT57CiAgICAgIGNvbnN0IGF2YWlsYWJsZT11bmRvSW5kZXgoaXRlbSk7CiAgICAgIHJldHVybiAnPHNlY3Rpb24gY2xhc3M9ImVudHJ5IiBkYXRhLWlkPSInK2VzYyhpdGVtLmlkKSsnIj48aDI+Jytlc2MoaXRlbS5jb2RlKycgwrcgJytpdGVtLm5hbWUpKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JysKICAgICAgICBpdGVtLnN0YXR1c0hpc3RvcnkubWFwKChlbnRyeSxpKT0+JzxsaT48c3Bhbj4nK2VzYyhmb3JtYXQoaXRlbSxlbnRyeSkpKyhlbnRyeS5yZXZlcnRlZD8nIMK3IOWPlua2iOa4iOOBvyc6JycpKyc8L3NwYW4+JysKICAgICAgICAgIChlbnRyeS5raW5kPT09J21vdmUnJiYhZW50cnkucmV2ZXJ0ZWQ/JzxidXR0b24gdHlwZT0iYnV0dG9uIiBjbGFzcz0iZGFuZ2VyIiBkYXRhLWFjdGlvbj0idW5kbyIgZGF0YS1pbmRleD0iJytpKyciJysKICAgICAgICAgICAgKGF2YWlsYWJsZT09PWk/Jyc6JyBkaXNhYmxlZCB0aXRsZT0i5b6M57aa44Gu5pON5L2c44KS5YWI44Gr5Y+W44KK5raI44GX44Gm44GP44Gg44GV44GEIicpKyc+5YmK6ZmkPC9idXR0b24+',
  'JzonJykrJzwvbGk+Jykuam9pbignJykrJzwvdWw+PC9zZWN0aW9uPic7CiAgICB9KS5qb2luKCcnKXx8JzxwPueZuumAgeWxpeattOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPic7CiAgY29uc3QgZGV0YWlscz10YXJnZXQucXVlcnlTZWxlY3RvcignZGV0YWlscycpOwogIGRldGFpbHMuYWRkRXZlbnRMaXN0ZW5lcigndG9nZ2xlJywoKT0+e2lmKGRldGFpbHMuaXNDb25uZWN0ZWQpaGlzdG9yeU9wZW49ZGV0YWlscy5vcGVuO30pOwp9CmNvbnN0IGRlZmF1bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRob2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxvdy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQn',
  'LCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7CiAgaWYoIWl0ZW0uc2FtcGxlJiYoKHJvbGU9PT0nYWRtaW4nJiZpc09wZW4oaXRlbSkpfHwocm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pKSkgYWN0aW9ucy5wdXNoKGJ0bignbGluZScsJ0xJTkXjgaflhbHmnIknKSk7CiAgaWYoaXRlbS5xciYmaXRlbS5zdGF0ZSE9PSdwYWNrZWQnJiYocm9sZT09PSdhZG1pbid8fGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJykpIGFjdGlvbnMucHVzaChidG4oJ3FyJywnUVLjgrPjg7zjg4nooajnpLonKSk7CiAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRlbS5mbG93LnBhY2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFjayYmaXRlbS5zdGF0ZT09PSd3YWl0aW5nJykpIGFjdGlvbnMucHVzaChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24gZGlzYWJsZWQ+55m66YCB5a6M5LqG77yIUVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRuKCdzaGlwJywn55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidwcmltYXJ5JykpOwogIGlmKHJvbGU9PT0nYWRtaW4nJiZpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcp',
  'ewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nZG9uZScmJiFpdGVtLmZsb3cuc2tpcE5vdGlmaWNhdGlvbikgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB6YCa55+l5riI44G/44Gr44GZ44KLJywncHJpbWFyeScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt44Oj44Oz44K744OrJywnZGFuZ2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz1hY3Rpb25zOwogIHJldHVybiBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0uc3RhdGV9Ij4ke3N0YXRlTGFiZWwoaXRlbSl9PC9zcGFuPjxzcGFuIGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0uY29kZSl9PC9zcGFuPjwvZGl2PgogICR7aXRlbS5leHRlcm5hbD8uc291cmNlPT09J2FydGVyeSc/YDxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeSAke2VzYyhpdGVtLmV4dGVybmFsLnNvdXJjZU9yZGVySWQpfSDCtyDojbfniakgJHtlc2MoaXRlbS5leHRlcm5hbC5wYXJjZWxJZCl9PC9wPmA6Jyd9CiAgPGRpdiBjbGFzcz0ibGluZSI+PGgyPiR7ZXNjKGl0ZW0ubmFtZSl9JHtpdGVtLnNhbXBsZT8nIDxzcGFuIGNsYXNzPSJiYWRnZSI+44K144Oz44OX44OrPC9zcGFuPic6Jyd9PC9oMj4ke2l0ZW0uc3RhdGU9PT0ncGFja2VkJyYmaXRlbS5xcj8nPGJ1',
  'dHRvbiBjbGFzcz0icXItcHJldmlldyIgZGF0YS1hY3Rpb249InFyIiBhcmlhLWxhYmVsPSLnmbrpgIHnlKhRUuOCs+ODvOODieOCkuaLoeWkpyI+PGltZyBhbHQ9IiIgd2lkdGg9IjcyIiBoZWlnaHQ9IjcyIiBoaWRkZW4+PHNwYW4+UVLjgpLooajnpLo8L3NwYW4+PC9idXR0b24+JzonJ308L2Rpdj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/YDxwIGNsYXNzPSJwaG90byI+PGEgaHJlZj0iJHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj4ke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX08L2E+PC9wPmA6IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRlbS5tZXRob2QpfTwvZGl2PjxkaXYgY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5wbGF0Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTmiYAgJHtlc2MoaXRlbS5sb2NhdGlvbil9YCA6ICcnfTwvZGl2PgogICR7aXRlbS5wYXR0ZXJuTmFtZSA/IGA8ZGl2IGNsYXNzPSJzdWJ0bGUiPumAgeaWmeODkeOCv+ODvOODsyAke2VzYyhpdGVtLnBhdHRlcm5OYW1lKX08L2Rpdj5gIDogJyd9JHtpdGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3RydWN0aW9ucyl9PC9wPmAgOiAnJ308ZGl2IGNsYXNzPSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7',
  'Y29udHJvbHMuam9pbignJyl9PC9kaXY+PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zO30KZnVuY3Rpb24gcmVuZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwogICAgdGFiLmhpZGRlbj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7CiAgfQogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PWFzV29ya2VyKCk/J+eZuumAgeaLheW9k+iAheeUu+mdou+8iOeuoeeQhuiAhe+8iSc6YWNjb3VudD09PSdhZG1pbic/J+euoeeQhuiAhSc6J+eZuumAgeaLheW9k+iAhSc7CiAgaWYocm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNldHRpbmdzKCk7cmV0dXJuO30KICBjb25zdCBjb3VudGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snd2FpdGluZycsJ3BhY2tlZCcsJ3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSBbJ2FsbCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOwogIGFwcC5pbm5lckhUTUwgPSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumAgeOBmeOCi+WVhuWTgSd9PC9oMT4k',
  'e3JvbGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308L2Rpdj4KICA8ZGl2IGNsYXNzPSJzdGF0cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9IiR7a2V5fSIgYXJpYS1wcmVzc2VkPSIke2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIoZmlsdGVyc1trZXldWzFdKS5sZW5ndGh95Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xlPSJncm91cCIgYXJpYS1sYWJlbD0i55m66YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFjZXMsLi4uaXRlbXMubWFwKGk9Pmkuc3RvcmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJwbGFjZSIgZGF0YS1wbGFjZT0iJytlc2ModmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8L2J1dHRvbj4nKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxhYmVsPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWV',
  'huWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtlc2MocXVlcnkpfSI+PHNlbGVjdCBpZD0ic3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tleSxmaWx0ZXJzW2tleV1bMF1dKSxmaWx0ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9wPjxkaXYgaWQ9ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+PHNlY3Rpb24gaWQ9InNoaXBwaW5nLWhpc3RvcnkiIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PC9zZWN0aW9uPgpgOwogIHJlbmRlckNhcmRzKCk7Cn0KZnVuY3Rpb24gcmVuZGVyU2V0dGluZ3MoKXsKICBjb25zdCBhY3Rpb25zPShrZXksaSxsYWJlbCk9PlsndXAnLCdkb3duJ10ubWFwKChkaXJlY3Rpb24saW5kZXgpPT57CiAgICBjb25zdCBkaXNhYmxlZD1pKyhpbmRleD8xOi0xKTwwfHxpKyhpbmRleD8xOi0xKT49cHJlZmVyZW5jZXNba2V5XS5sZW5ndGg7CiAgICBjb25zdCBuYW1lPWxhYmVsKyfjgpInKyhpbmRleD8n5LiLJzon5LiKJykrJ+OBuOenu+WLlSc7CiAgICByZXR1cm4gJzxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJytkaXJlY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraSsnIiBhcmlhLWxhYmVsPSIn',
  'K2VzYyhuYW1lKSsnIiB0aXRsZT0iJytlc2MobmFtZSkrJyInKyhkaXNhYmxlZD8nIGRpc2FibGVkJzonJykrJz4nKyhpbmRleD8n4oaTJzon4oaRJykrJzwvYnV0dG9uPic7CiAgfSkuam9pbignJykrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsa2V5LGksJ+WJiumZpCcpOwogIGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xhYmVsKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JytwcmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8L3NwYW4+JythY3Rpb25zKGtleSxpLHZhbHVlKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn6L+95YqgJykrJzwvc2VjdGlvbj4nOwogIGNvbnN0IHJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytlc2Moci5zdG9yZSkrJyDCtyAnK2VzYyhyLm1ldGhvZCkrJzwvc3Ryb25nPjxicj5RUu+8micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIpKyc8L3NwYW4+JythY3Rpb25zKCdyb3V0ZXMnLGksci5zdG9yZSsn44O7JytyLm1ldGhvZCkrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVmZXJlbmNlcy5sb2cubWFwKGU9Pic8ZGl2IGNsYXNzPSJlbnRyeSI+Jytlc2MoZGF0ZS5mb3JtYXQo',
  'ZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+Jykuam9pbignJyk7CiAgYXBwLmlubmVySFRNTD0nPGgxPuioreWumjwvaDE+PHAgY2xhc3M9InN1YnRsZSI+44Ki44OX44Oq44OQ44O844K444On44OzIHYnK0FQUF9WRVJTSU9OKyc8L3A+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNlcycsJ+eZuumAgeWgtOaJgCcpK25hbWVzKCdtZXRob2RzJywn55m66YCB5pa55rOVJykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZuumAgeODq+ODvOODqzwvaDI+PHA+55m66YCB5aC05omA44O75pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnjgpLoqK3lrprjgZfjgb7jgZnjgII8L3A+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3JvdXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLC0xLCfnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnKSsnPC9zZWN0aW9uPjxkZXRhaWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+5pON5L2c44Ot44Kw77yIJytwcmVmZXJlbmNlcy5sb2cubGVuZ3RoKyfku7bvvIk8L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCouOCr+OCu+OCuVVSTDwvaDI+JytidG4oJ2FjY2Vzcy1saW5rcycsJ+OCouOCr+OCu+OC',
  'uVVSTOOCkuihqOekuicpKyc8L3NlY3Rpb24+JzsKICBjb25zdCBjb3VudD1pdGVtcy5maWx0ZXIoaXRlbT0+aXRlbS5zYW1wbGUpLmxlbmd0aDsKICBhcHAuaW5zZXJ0QWRqYWNlbnRIVE1MKCdiZWZvcmVlbmQnLCc8c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7jgrXjg7Pjg5fjg6vjg4fjg7zjgr/vvIgnK2NvdW50Kyfku7bvvIk8L2gyPicrCiAgICAoY291bnQ8MjA/YnRuKCdzYW1wbGUtYWRkJywn44K144Oz44OX44Or44KSMjDku7bjgavjgZnjgosnKTonJykrKGNvdW50P2J0bignc2FtcGxlLWRlbGV0ZScsJ+OCteODs+ODl+ODq+OCkuWJiumZpCcsJ2RhbmdlcicpOicnKSsnPC9zZWN0aW9uPicrCiAgICAnPHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Gu5a++5b+c6KGoPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrKHByZWZlcmVuY2VzLm1hcHBpbmdzPz9bXSkubWFwKChtLGkpPT4KICAgICAgJzxsaT48c3Bhbj4nK2VzYygobS5zb3VyY2U9PT0nYXJ0ZXJ5Jz8nQXJ0ZXJ5Jzon5qW95ZmoJykrJyDCtyAnK1ttLmZyb21NZXRob2QsbS5wYXR0ZXJuTmFtZV0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyAvICcpKycg4oaSICcrbS5zdG9yZSsnIC8gJyttLm1ldGhvZCkrJzwvc3Bhbj4nKwogICAgICBzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsJ21hcHBpbmdzJyxpLCfliYrp',
  'maQnKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdtYXBwaW5ncycsLTEsJ+WvvuW/nOOCkui/veWKoCcpKyc8L3NlY3Rpb24+Jyk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRlU2FtcGxlRGF0YShvcGVyYXRpb24pewogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCd1cGRhdGVTYW1wbGUnLG9wZXJhdGlvbik7CiAgICBpZihyZXN1bHQuYWRkZWQpaXRlbXM9Wy4uLnJlc3VsdC5hZGRlZCwuLi5pdGVtc107CiAgICBlbHNlIGl0ZW1zPWl0ZW1zLmZpbHRlcihpdGVtPT4hcmVzdWx0LnJlbW92ZWQuaW5jbHVkZXMoaXRlbS5pZCkpOwogICAgZGlkU2F2ZShyZXN1bHQuYWRkZWQ/J+OCteODs+ODl+ODq+OCkui/veWKoOOBl+OBvuOBl+OBnyc6J+OCteODs+ODl+ODq+OCkuWJiumZpOOBl+OBvuOBl+OBnycpOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5rcygpewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlua3M9YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1cm47CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgdHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNjKExPR0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAg',
  'c2hvdygn44Ki44Kv44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy44Gr5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQoJ+euoeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfnmbrpgIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBvZiBkaWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlpbnB1dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgaWYoa2V5PT09J21hcHBpbmdzJylyZXR1cm4gZWRpdE1hcHBpbmcoYmFzZSxOdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLGFjdGlvbik7CiAgY29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1iYXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumAgeWgtOaJgCcsbWV0aG9kczon55m6',
  '6YCB5pa55rOVJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNlcyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdzZXR0aW5ncy1kb3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlvbj09PSdzZXR0aW5ncy11cCc/LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFyZ2V0Pj1saXN0Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNvcnRlZD1bLi4ubGlzdF07CiAgICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFyZ2V0XV09W3NvcnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mghuOCkuWkieabtCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsnIMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYoa2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0aW9uKGxhYmVsKyfj',
  'gpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsKICAgIGNvbnN0IHN0ZXA9KGxhYmVsLG5hbWUsY2hlY2tlZCxyZXF1aXJl',
  'ZD1mYWxzZSk9Pic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9IicrbmFtZSsnIicrKGNoZWNrZWQ/JyBjaGVja2VkJzonJykrKHJlcXVpcmVkPycgZGlzYWJsZWQnOicnKSsnPicrbGFiZWwrKHJlcXVpcmVkPyfvvIjlv4XpoIjvvIknOicnKSsnPC9sYWJlbD4nOwogICAgc2hvdyhlbnRyeT8n55m66YCB44Or44O844Or44KS5aSJ5pu0Jzon55m66YCB44Or44O844Or44KS6L+95YqgJywnPGZvcm0+JytmaWVsZHMrJzxsYWJlbD5RUueZu+mMsuaLheW9kzxzZWxlY3QgbmFtZT0icXJCeSI+JytvcHRpb25zKE9iamVjdC5lbnRyaWVzKHFyUm9sZXMpLGN1cnJlbnQucXJCeSkrJzwvc2VsZWN0PjwvbGFiZWw+PGZpZWxkc2V0PjxsZWdlbmQ+44K544OG44O844K/44K544Gu6YCy44G/5pa5PC9sZWdlbmQ+JysKICAgICAgc3RlcChzdGF0ZXMud2FpdGluZywnd2FpdGluZycsdHJ1ZSx0cnVlKStzdGVwKHN0YXRlcy5wYWNrZWQsJ3BhY2snLGN1cnJlbnQucGFjaykrc3RlcCgn55m66YCB5riI44G/JywnZG9uZScsdHJ1ZSx0cnVlKStzdGVwKGZpbHRlcnMubm90aWZpY2F0aW9uWzBdLCdub3RpZnknLCFjdXJyZW50LnNraXBOb3RpZmljYXRpb24pKwogICAgICAnPC9maWVsZHNldD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICAgIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0',
  'LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7CiAgICAgIGlmKGxpc3Quc29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZyLm1ldGhvZD09PXZhbHVlcy5tZXRob2QpKXRocm93IEVycm9yKCfjgZPjga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTjgb7jgZnjgIInKTsKICAgICAgY29uc3Qgcm91dGU9e3N0b3JlOnZhbHVlcy5zdG9yZSxtZXRob2Q6dmFsdWVzLm1ldGhvZCxxckJ5OnZhbHVlcy5xckJ5LHBhY2s6Zm9ybS5lbGVtZW50cy5wYWNrLmNoZWNrZWQsCiAgICAgICAgLi4uKCFmb3JtLmVsZW1lbnRzLm5vdGlmeS5jaGVja2VkP3tza2lwTm90aWZpY2F0aW9uOnRydWV9Ont9KX07CiAgICAgIHJldHVybiBwZXJzaXN0KHtyb3V0ZXM6cmVwbGFjZShyb3V0ZSl9LCfnmbrpgIHjg6vjg7zjg6vjgpLkv53lrZgg4oCUICcrcm91dGUuc3RvcmUrJyDCtyAnK3JvdXRlLm1ldGhvZCk7CiAgICB9KTsKICAgIHJldHVybjsKICB9CiAgc2hvdyhsYWJlbCsoZW50cnk/J+OCkuWkieabtCc6J+OCkui/veWKoCcpLCc8Zm9ybT48bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InZhbHVlIiB2YWx1ZT0iJytlc2MoZW50cnkpKyciIHJlcXVpcmVkIG1heGxlbmd0aD0iMTAwIj48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewog',
  'ICAgY29uc3QgdmFsdWU9Zm9ybS5lbGVtZW50cy52YWx1ZS52YWx1ZS50cmltKCk7CiAgICBpZighdmFsdWV8fGxpc3Quc29tZSgodixpKT0+aSE9PWluZGV4JiZ2PT09dmFsdWUpKXRocm93IEVycm9yKCfmnKrnmbvpjLLjga7lkI3np7DjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IHJvdXRlcz1lbnRyeT9iYXNlLnJvdXRlcy5tYXAocj0+cltmaWVsZF09PT1lbnRyeT97Li4ucixbZmllbGRdOnZhbHVlfTpyKTpiYXNlLnJvdXRlczsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVsKyfjgpLkv53lrZgg4oCUICcrdmFsdWUpOwogIH0pOwp9CmZ1bmN0aW9uIGVkaXRNYXBwaW5nKGJhc2UsaW5kZXgsYWN0aW9uKXsKICBjb25zdCBtYXBwaW5ncz1iYXNlLm1hcHBpbmdzPz9bXSwgZW50cnk9bWFwcGluZ3NbaW5kZXhdOwogIGNvbnN0IHNhdmU9bmV4dD0+Y29tbWl0KHttYXBwaW5nczpuZXh0fSwn5a++5b+c6KGo44KS5pu05paw44GX44G+44GX44GfJyx7Li4uYmFzZSxtYXBwaW5nc30pOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy1kZWxldGUnKXsKICAgIGNvbmZpcm1BY3Rpb24oJ+WvvuW/nOOCkuWJiumZpCcsJzxwPuOBk+OBruWvvuW/nOOCkuWJiumZpOOBl+OBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnjgosnLCgpPT5zYXZlKG1hcHBpbmdzLmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByb3V0',
  'ZXM9YmFzZS5yb3V0ZXM7CiAgaWYoIXJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZuumAgeODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIHNob3coJ+eZuumAgeOBruWvvuW/nOihqCcsJzxmb3JtPjxsYWJlbD7pgKPmkLrlhYM8c2VsZWN0IG5hbWU9InNvdXJjZSI+JytvcHRpb25zKFtbJ2luc3RydW1lbnQnLCfmpb3lmajjgqLjg5fjg6onXSxbJ2FydGVyeScsJ0FydGVyeSddXSxlbnRyeT8uc291cmNlPz8naW5zdHJ1bWVudCcpKyc8L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbCiAgICBbJ+WFg+OBrueZuumAgeaWueazlScsJ2Zyb21NZXRob2QnLGVudHJ5Py5mcm9tTWV0aG9kXSxbJ+WFg+OBrumAgeaWmeODkeOCv+ODvOODsycsJ3BhdHRlcm5OYW1lJyxlbnRyeT8ucGF0dGVybk5hbWVdXSkrCiAgICAnPGxhYmVsPueZuumAgeeuoeeQhuOBrueZuumAgeWgtOaJgOODu+eZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUiIHJlcXVpcmVkPicrb3B0aW9ucyhbWycnLCfpgbjmip7jgZfjgabjgY/jgaDjgZXjgYQnXSwuLi5yb3V0ZXMubWFwKChyLGkpPT5bU3RyaW5nKGkpLHIuc3RvcmUrJyAvICcrci5tZXRob2RdKV0sCiAgICAgIFN0cmluZyhyb3V0ZXMuZmluZEluZGV4KHI9PnIuc3RvcmU9PT1lbnRyeT8uc3RvcmUmJnIubWV0aG9kPT09ZW50cnk/Lm1ldGhvZCkpKSsnPC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJt',
  'aXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHtzb3VyY2UsZnJvbU1ldGhvZCxwYXR0ZXJuTmFtZSxyb3V0ZX09T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7CiAgICBjb25zdCB7c3RvcmUsbWV0aG9kfT1yb3V0ZXNbTnVtYmVyKHJvdXRlKV07CiAgICBjb25zdCB2YWx1ZT17c291cmNlLGZyb21NZXRob2Q6ZnJvbU1ldGhvZC50cmltKCkscGF0dGVybk5hbWU6cGF0dGVybk5hbWUudHJpbSgpLHN0b3JlLG1ldGhvZH07CiAgICByZXR1cm4gc2F2ZShlbnRyeT9tYXBwaW5ncy5tYXAoKG0saSk9Pmk9PT1pbmRleD92YWx1ZTptKTpbLi4ubWFwcGluZ3MsdmFsdWVdKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVuZGVyQ2FyZHMoKXsKICBjb25zdCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnkudHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRlcihpdGVtPT5maWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2VhcmNoKSkKICAgIC5zb3J0KChhLGIpPT5OdW1iZXIoISFiLnNhbXBsZSktTnVtYmVyKCEhYS5zYW1wbGUpKTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRvY3Vt',
  'ZW50LnF1ZXJ5U2VsZWN0b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGltaXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLlvZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZvdW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOihqOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcnOwogIHJlbmRlckhpc3RvcnkoKTsKICBsb2FkUXJQcmV2aWV3cygpOwp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDApOwp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNsYXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7cmV0dXJuIGA8cD4ke2VzYyhp',
  'dGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZvcm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2VzP2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIke25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywnbWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpvaW4oJycpO30KY29uc3QgY29uZmlndXJlZFBsYWNlcz0oKT0+cHJlZmVyZW5jZXMucGxhY2VzLmZpbHRlcihzdG9yZT0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUpKTsKY29uc3QgY29uZmlndXJlZE1ldGhvZHM9c3RvcmU9PnByZWZlcmVuY2VzLm1ldGhvZHMuZmlsdGVyKG1ldGhvZD0+cHJlZmVyZW5jZXMucm91dGVzLnNvbWUocm91dGU9PnJvdXRlLnN0b3JlPT09c3RvcmUmJnJvdXRlLm1ldGhvZD09PW1ldGhvZCkpOwpmdW5jdGlvbiBlZGl0KGl0ZW0sZHJhZnQsc3VnZ2VzdGlvbil7CiAgY29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVmZXJlbmNl',
  'cy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3lrprjgafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLmNvbmZpZ3VyZWRQbGFjZXMoKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBjb25zdCBzdWdnZXN0ZWQ9c3VnZ2VzdGlvbj8uc3RvcmU7CiAgc2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHkvp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7lh7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJZCl9JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQubWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMoW1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9wbGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oeC5wbGF0Zm9ybT9beC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVkP1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9u',
  'c10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1lJyx4LnBhdHRlcm5OYW1lXSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJPHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhvZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNvbnN0IHNob3dGbG93',
  'PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2RzKHBsYWNlLnZhbHVlKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxlbmd0aCE9PTEpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3RvcmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRob2QpOwogICAgY29uc3Qgc2VsZWN0ZWQ9aXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhvZDpzdWdnZXN0ZWQ9PT1wbGFjZS52YWx1ZT9zdWdnZXN0aW9uPy5tZXRob2Q6dW5kZWZpbmVkOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5uZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0pLHNlbGVjdGVkKTsKICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhvZC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVtJiYhaXNPcGVuKGl0ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhvZC5kaXNhYmxlZD10cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9ybShhc3lu',
  'YyBmb3JtPT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1ZV0pPT5ba2V5LHZhbHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9yZT1wbGFjZS52YWx1ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlmKCF2YWx1ZXMuY29kZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3JlfHwhdmFsdWVzLm1ldGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB5ZCN44O755m66YCB5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYoIWZsb3cpdGhyb3cgRXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOCj+OBm+OBrueZuumAgeODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgdmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBhY2s6Zmxvdy5wYWNrfTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwodmFsdWVzLnBob3RvVXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44GvIGh0dHA6Ly8g44G+44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihpdGVtLnN0b3JlIT09dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5tZXRob2QpOwogICAgY29uc3QgbmV4dD1pdGVtID8gey4uLml0',
  'ZW0sLi4udmFsdWVzLHFyOmNoYW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdlZFJvdXRlJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0ZW0uc3RhdGV9IDogey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNyZWF0ZWQ6RGF0ZS5ub3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07CiAgICBpZihkcmFmdCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9yZGVyJyxkcmFmdC5zb3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0ZW0ocmVzdWx0Lml0ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjjgb/jga7nmbrpgIHkvp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajnrqHnkIbjga7nmbrpgIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8nKTsKICAgICAgfSk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICB9ZWxzZSBpZihpdGVtKWF3YWl0IHNhdmVFZGl0KGl0ZW0sdmFsdWVzKTsKICAgIGVsc2UgYXdhaXQgcHV0KG5leHQsJ+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OBvuOBl+OBnycsJ2VkaXQnKTsKICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQogIH0pOwp9CmZ1bmN0aW9uIGhh',
  'bmRsZUZvcm0oaGFuZGxlcil7CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogICAgZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAgICBjb25zdCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0nJzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7CiAgICAgIGNvbnN0IG1lc3NhZ2U9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgic7CiAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1tZXNzYWdlOwogICAgICBlbHNlIGZsYXNoKG1lc3NhZ2UpOwogICAgfQogICAgZmluYWxseXtzdWJtaXQuZGlzYWJsZWQ9ZmFsc2U7fQogIH0pOwp9CmZ1bmN0aW9uIGNhbGwobWV0aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICBnb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5kbGVyKGVycm9yPT5yZWplY3QoRXJyb3IoZXJyb3IubWVzc2FnZXx8J+mAmuS/oeOBq+WkseaV',
  'l+OBl+OBvuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4uYXJncyk7CiAgfSk7Cn0KZnVuY3Rpb24gZGlkU2F2ZSh0ZXh0KXsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFzaCh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiB1cGRhdGluZyh0YXNrKXsKICBzYXZpbmc9dHJ1ZTt3cml0ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2soKTt9ZmluYWxseXtzYXZpbmc9ZmFsc2U7fQp9CmNvbnN0IGZpZWxkTGFiZWxzPXtjb2RlOifllYblk4FJRCcsbmFtZTon5ZWG5ZOB5ZCNJyxwbGF0Zm9ybTon6LKp5aOy5YWIJyxzdG9yZTon55m66YCB5aC05omAJyxtZXRob2Q6J+eZuumAgeaWueazlScsCiAgcGF0dGVybk5hbWU6J+mAgeaWmeODkeOCv+ODvOODsycsbG9jYXRpb246J+S/neeuoeWgtOaJgCcsaW5zdHJ1Y3Rpb25zOifnmbrpgIHjg6Hjg6InLHBob3RvVXJsOifllYblk4HlhpnnnJ9VUkwnLHJvdXRlOifnmbrpgIHjg6vjg7zjg6vjg7vjgrnjg4bjg7zjgr/jgrnjg7tRUueUu+WDjycsCiAgcGxhY2VzOifnmbrpgIHloLTmiYDkuIDopqcnLG1ldGhvZHM6J+eZuumAgeaWueazleS4gOimpycscm91dGVzOifnmbrpgIHjg6vjg7zjg6vkuIDopqcnLG1hcHBpbmdzOifnmbrpgIHjga7lr77lv5zooagnLHFyOidRUueUu+WDjyd9OwpmdW5jdGlvbiBjb25mbGljdENob2ljZXMoZmllbGRzLGxhdGVzdCxtaW5lKXsKICBjb25zdCBzZWN0aW9uPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQo',
  'J3NlY3Rpb24nKTsKICBjb25zdCBkZXNjcmliZT12YWx1ZT0+dmFsdWU9PW51bGx8fHZhbHVlPT09Jyc/J++8iOepuuashO+8iSc6QXJyYXkuaXNBcnJheSh2YWx1ZSkKICAgID92YWx1ZS5tYXAocm93PT50eXBlb2Ygcm93IT09J29iamVjdCc/cm93OnJvdy5zb3VyY2U/W3Jvdy5zb3VyY2Uscm93LmZyb21NZXRob2Qscm93LnBhdHRlcm5OYW1lLHJvdy5zdG9yZSxyb3cubWV0aG9kXS5maWx0ZXIoQm9vbGVhbikuam9pbignIC8gJyk6cm93LnN0b3JlKycgLyAnK3Jvdy5tZXRob2QrJyAvICcrcXJSb2xlc1tyb3cucXJCeV0rJyAvICcrZmxvd0xhYmVsKHJvdykpLmpvaW4oJ+OAgScpCiAgICA6U3RyaW5nKHZhbHVlKTsKICBzZWN0aW9uLmlubmVySFRNTD0nPGgzPuWIpeOBruerr+acq+OBp+abtOaWsOOBleOCjOOBvuOBl+OBnzwvaDM+PHA+6aCF55uu44GU44Go44Gr5q6L44GZ5YaF5a6544KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPicKICAgICtmaWVsZHMubWFwKGZpZWxkPT4nPGxhYmVsPicrZmllbGRMYWJlbHNbZmllbGRdCiAgICAgICsnPHNlbGVjdD48b3B0aW9uIHZhbHVlPSJsYXRlc3QiPuacgOaWsOOCkuaui+OBmTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9Im1pbmUiPuiHquWIhuOBruWkieabtOOCkumBqeeUqDwvb3B0aW9uPjwvc2VsZWN0PjwvbGFiZWw+JwogICAgICArKGZpZWxkPT09J3JvdXRlJz8nPHAgY2xhc3M9InN1YnRsZSI+6Ieq5YiG44Gu55m66YCB44Or44O844Or44KS6YGp55So44GZ44KL',
  '44Go5qKx5YyF5b6F44Gh44Gr5oi744KK44CB55m76Yyy5riI44G/UVLjga/op6PpmaTjgZXjgozjgb7jgZnjgII8L3A+JwogICAgICAgIDpmaWVsZD09PSdxcic/JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsOOBrlFS55S75YOP44Go44CB5LuK5Zue6YG444KT44Gg55S75YOP44Gu44Gp44Gh44KJ44KS5q6L44GZ44GL6YG45oqe44GX44G+44GZ44CCPC9wPicKICAgICAgICA6JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsO+8micrZXNjKGRlc2NyaWJlKGxhdGVzdFtmaWVsZF0pKSsnPGJyPuiHquWIhu+8micrZXNjKGRlc2NyaWJlKG1pbmVbZmllbGRdKSkrJzwvcD4nKSkuam9pbignJykKICAgICsnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0iYnV0dG9uIj7pgbjmip7jgpLpgannlKg8L2J1dHRvbj4nOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS5iZWZvcmUoc2VjdGlvbik7CiAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdzZWxlY3QnKS5mb2N1cygpOwogIHJldHVybiBuZXcgUHJvbWlzZShyZXNvbHZlPT57CiAgICBjb25zdCBkaXNtaXNzZWQ9KCk9PntzZWN0aW9uLnJlbW92ZSgpO3Jlc29sdmUobnVsbCk7fTsKICAgIGRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkLHtvbmNlOnRydWV9KTsKICAgIHNlY3Rpb24ucXVlcnlTZWxlY3RvcignYnV0dG9uJykub25jbGljaz0oKT0+ewogICAgICBjb25zdCBjaG9pY2VzPU9iamVjdC5mcm9tRW50cmllcyhbLi4uc2VjdGlvbi5x',
  'dWVyeVNlbGVjdG9yQWxsKCdzZWxlY3QnKV0ubWFwKChzZWxlY3QsaW5kZXgpPT5bZmllbGRzW2luZGV4XSxzZWxlY3QudmFsdWVdKSk7CiAgICAgIGRpYWxvZy5yZW1vdmVFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkKTsKICAgICAgc2VjdGlvbi5yZW1vdmUoKTsKICAgICAgcmVzb2x2ZShjaG9pY2VzKTsKICAgIH07CiAgfSk7Cn0KY29uc3QgY2hhbmdlZEZpZWxkcz0oYmFzZSx2YWx1ZXMpPT5PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmVudHJpZXModmFsdWVzKS5maWx0ZXIoKFtmaWVsZCx2YWx1ZV0pPT5KU09OLnN0cmluZ2lmeShiYXNlW2ZpZWxkXT8/JycpIT09SlNPTi5zdHJpbmdpZnkodmFsdWU/PycnKSkpOwphc3luYyBmdW5jdGlvbiBjb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpewogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoYmFzZSxjaGFuZ2VzKTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBsZXQgYmVmb3JlPU9iamVjdC5mcm9tRW50cmllcyhPYmplY3Qua2V5cyhwYXRjaCkubWFwKGZpZWxkPT5bZmllbGQsYmFzZVtmaWVsZF1dKSk7CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnc2V0dGluZ3NVcGRhdGUnLHNldHRpbmdzVmVyc2lvbixwYXRjaCxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBzZXR0aW5nc1ZlcnNpb249cmVzcG9uc2UudmVyc2lvbjsKICAgICAgICBwcmVmZXJlbmNlcz17',
  'Li4ucHJlZmVyZW5jZXMsLi4ucmVzcG9uc2Uuc2V0dGluZ3MsbG9nOlt7YXQ6RGF0ZS5ub3coKSx0ZXh0fSwuLi5wcmVmZXJlbmNlcy5sb2ddfTsKICAgICAgICBkaWRTYXZlKE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/dGV4dDon5pyA5paw44Gu6Kit5a6a44KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGlmKCFkaWFsb2cub3BlbilzaG93KCfoqK3lrprjga7nq7blkIjjgpLop6PmsbonLCcnKTsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMocmVzcG9uc2UuY29uZmxpY3RzLHJlc3BvbnNlLnNldHRpbmdzLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5zZXR0aW5nc1tmaWVsZF07CiAgICAgIH0KICAgIH0KICB9KTsKfQphc3luYyBmdW5jdGlvbiBzYXZlRWRpdChpdGVtLHZhbHVlcyl7CiAgY29uc3Qge2Zsb3csLi4uZWRpdGFibGV9PXZhbHVlczsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGl0ZW0sZWRpdGFibGUpOwogIGxldCBiZWZvcmU9ey4uLml0ZW19OwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1h',
  'd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHBhdGNofSwnZWRpdCcsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgYWNjZXB0SXRlbShyZXNwb25zZSxPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoPyfnmbrpgIHkvp3poLzjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nOifmnIDmlrDjga7lhoXlrrnjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgY29uc3QgZmllbGRzPXJlc3BvbnNlLmNvbmZsaWN0cy5pbmNsdWRlcygncm91dGUnKT9yZXNwb25zZS5jb25mbGljdHMuZmlsdGVyKGZpZWxkPT5maWVsZCE9PSdzdG9yZScmJmZpZWxkIT09J21ldGhvZCcpOnJlc3BvbnNlLmNvbmZsaWN0czsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoZmllbGRzLHJlc3BvbnNlLml0ZW0scGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiBmaWVsZHMpewogICAgICAgIGlmKGZpZWxkPT09J3JvdXRlJyl7CiAgICAgICAgICBpZihjaG9pY2VzLnJvdXRlPT09J2xhdGVzdCcpe2RlbGV0ZSBwYXRjaC5zdG9yZTtkZWxldGUgcGF0Y2gubWV0aG9kO30KICAgICAgICAgIGVsc2Uge3BhdGNoLnN0b3JlPWVkaXRhYmxlLnN0b3JlO3BhdGNoLm1ldGhvZD1lZGl0YWJsZS5tZXRob2Q7fQogICAgICAgICAgZm9yKGNvbnN0IG5hbWUgb2YgWydzdG9y',
  'ZScsJ21ldGhvZCcsJ3N0YXRlJywnc3RhdGVSZXZpc2lvbicsJ3FyUmV2aXNpb24nXSliZWZvcmVbbmFtZV09cmVzcG9uc2UuaXRlbVtuYW1lXTsKICAgICAgICB9ZWxzZXsKICAgICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2UuaXRlbVtmaWVsZF07CiAgICAgICAgfQogICAgICB9CiAgICB9CiAgfSk7Cn0KZnVuY3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewogIGl0ZW1zPVtpdGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRlbS5pZCldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNhdmUodGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxvcGVyYXRpb249J3RyYW5zaXRpb24nLGJlZm9yZSl7CiAgaWYob3BlcmF0aW9uPT09J3RyYW5zaXRpb24nfHxvcGVyYXRpb249PT0ndW5kbycpewogICAgdHJ5ewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgICAgY29uc3Qgc2F2ZWQ9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxzdGF0ZTppdGVtLnN0YXRlLGhpc3RvcnlJbmRleDppdGVtLmhpc3RvcnlJbmRleH0sb3BlcmF0aW9uLGJlZm9yZSxhc1dvcmtlcigpKTsKICAgICAgICBjb25zdCBkZXN0aW5hdGlvbj1zYXZlZC5zdGF0ZT09PSdkb25lJyYmcm9sZT09PSdhZG1pbic/J25vdGlmaWNhdGlv',
  'bic6c2F2ZWQuc3RhdGU7CiAgICAgICAgaWYoIWZpbHRlcnNbZmlsdGVyXVsxXShzYXZlZCkpZmlsdGVyPWZpbHRlcnNbZGVzdGluYXRpb25dPy5bMV0oc2F2ZWQpP2Rlc3RpbmF0aW9uOidhbGwnOwogICAgICAgIGFjY2VwdEl0ZW0oc2F2ZWQsdGV4dCk7CiAgICAgIH0pOwogICAgfWNhdGNoKGVycm9yKXsKICAgICAgaWYoZXJyb3IubWVzc2FnZS5pbmNsdWRlcygn5pON5L2c44GX55u044GX44Gm44GP44Gg44GV44GEJykpewogICAgICAgIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpOwogICAgICAgIGF3YWl0IHN5bmModHJ1ZSk7CiAgICAgIH0KICAgICAgdGhyb3cgZXJyb3I7CiAgICB9CiAgfWVsc2UgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0KZnVuY3Rpb24gc2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJvbGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozkuoYnOwogIGNvbnN0IHRleHQ9W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHnkIbjgafnorroqo3vvJonLCdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFItZVlYRDlWRmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4',
  'ZWMnXS5qb2luKCdcbicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3NoYXJlP3RleHQ9JytlbmNvZGVVUklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOBp+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90ZXh0YXJlYT48L2xhYmVsPjxkaXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFyZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIiBocmVmPSInK2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicrYnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsnPC9kaXY+Jyk7CiAgY29uc3QgZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRhcmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFjdGlvbj1jb3B5LWxpbmVdJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAgICB0cnl7aWYoIWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdhdG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aWh+eroOOCkuOCs+ODlOODvOOBl+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJy',
  'b3InKS50ZXh0Q29udGVudD0n6YG45oqe44GV44KM44Gf5paH56ug44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0KZnVuY3Rpb24gY29uZmlybUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlwZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1cGxvYWQoaXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9k+iAheOBq+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLjgrPjg7zjg4njga7jgrnjgq/jg6rjg7zjg7Pjgrfjg6fjg4Pjg4jvvIhQTkfvvI9KUEVH77yPV2ViUOODuzUgTULjgb7jgafvvIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2UvcG5nLGltYWdlL2pwZWcsaW1hZ2Uvd2VicCIgcmVxdWlyZWQ+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OCkuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5p',
  'bWFnZS5maWxlc1swXTsKICAgIGlmKCFmaWxlfHwhWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8fGZpbGUuc2l6ZT41MDAwMDAwKSB0aHJvdyBFcnJvcignNSBNQuS7peS4i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7CiAgICB0cnl7Y29uc3QgYml0bWFwPWF3YWl0IGNyZWF0ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Rocm93IEVycm9yKCfnlLvlg4/jgpLplovjgZHjgb7jgZvjgpPjgafjgZfjgZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICAgICAgY29uc3QgcmVhZGVyPW5ldyBGaWxlUmVhZGVyKCk7CiAgICAgICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3VsdCkuc3BsaXQoJywnKVsxXSk7CiAgICAgICAgcmVhZGVyLm9uZXJyb3I9KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJykpOwogICAgICAgIHJlYWRlci5yZWFkQXNEYXRhVVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgbGV0IGJlZm9yZT1pdGVtOwogICAgICB3aGlsZSh0cnVlKXsKICAgICAgICBjb25zdCBy',
  'ZXN1bHQ9YXdhaXQgY2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxiYXNlNjQsYmVmb3JlLGFzV29ya2VyKCkpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53lrZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7fSk7CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn5pyA5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVzdWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmNvbnN0IHFyQ2FjaGU9bmV3IE1hcCgpOwpsZXQgcHJldmlld0dlbmVyYXRpb249MDsKZnVuY3Rpb24gY2FjaGVkUXIoaXRlbSxwcmV2aWV3KXsKICBjb25zdCBjYWNoZUtleT1pdGVtLmlkKyc6JytpdGVtLnFyUmV2aXNpb24rJzonK3ByZXZpZXc7CiAgaWYocXJDYWNoZS5oYXMoY2FjaGVLZXkpKXJldHVybiBxckNhY2hlLmdldChjYWNoZUtleSk7CiAgY29uc3QgcmVxdWVzdD1jYWxsKCdxclJlYWQnLGl0ZW0uaWQscHJldmlldykudGhlbihyZXN1bHQ9PnsKICAgIGlmKCFbJ2ltYWdlL3BuZycsJ2lt',
  'YWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/jgYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPjgIInKTsKICAgIHJldHVybiB7dXJsOidkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0LHRodW1ibmFpbDpyZXN1bHQudGh1bWJuYWlsfTsKICB9KS5jYXRjaChlcnJvcj0+e2lmKHFyQ2FjaGUuZ2V0KGNhY2hlS2V5KT09PXJlcXVlc3QpcXJDYWNoZS5kZWxldGUoY2FjaGVLZXkpO3Rocm93IGVycm9yO30pOwogIGlmKHFyQ2FjaGUuc2l6ZT49MjQpcXJDYWNoZS5kZWxldGUocXJDYWNoZS5rZXlzKCkubmV4dCgpLnZhbHVlKTsKICBxckNhY2hlLnNldChjYWNoZUtleSxyZXF1ZXN0KTsKICByZXR1cm4gcmVxdWVzdDsKfQpmdW5jdGlvbiBsb2FkUXJQcmV2aWV3cygpewogIGNvbnN0IGdlbmVyYXRpb249KytwcmV2aWV3R2VuZXJhdGlvbjsKICBjb25zdCBidXR0b25zPVsuLi5hcHAucXVlcnlTZWxlY3RvckFsbCgnLnFyLXByZXZpZXcnKV07CiAgbGV0IGluZGV4PTA7CiAgYXN5bmMgZnVuY3Rpb24gbmV4dCgpewogICAgd2hpbGUoaW5kZXg8YnV0dG9ucy5sZW5ndGgmJmdlbmVyYXRpb249PT1wcmV2aWV3R2VuZXJhdGlvbil7CiAgICAgIGNvbnN0IGJ1dHRvbj1idXR0b25zW2luZGV4KytdOwogICAgICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQocm93PT5yb3cuaWQ9PT1idXR0b24uY2xvc2VzdCgnYXJ0aWNsZScpLmRhdGFz',
  'ZXQuaWQpOwogICAgICBpZighaXRlbSljb250aW51ZTsKICAgICAgdHJ5ewogICAgICAgIGNvbnN0IHt1cmx9PWF3YWl0IGNhY2hlZFFyKGl0ZW0sdHJ1ZSk7CiAgICAgICAgaWYoIWJ1dHRvbi5pc0Nvbm5lY3RlZCljb250aW51ZTsKICAgICAgICBjb25zdCBpbWc9YnV0dG9uLnF1ZXJ5U2VsZWN0b3IoJ2ltZycpOwogICAgICAgIGltZy5zcmM9dXJsOwogICAgICAgIGltZy5zdHlsZS5vYmplY3RGaXQ9J2NvbnRhaW4nOwogICAgICAgIGltZy5oaWRkZW49ZmFsc2U7CiAgICAgICAgYnV0dG9uLnF1ZXJ5U2VsZWN0b3IoJ3NwYW4nKS5oaWRkZW49dHJ1ZTsKICAgICAgfWNhdGNoKGVycm9yKXt9CiAgICB9CiAgfQogIGZvcihsZXQgbGFuZT0wO2xhbmU8TWF0aC5taW4oMyxidXR0b25zLmxlbmd0aCk7bGFuZSsrKW5leHQoKTsKfQphc3luYyBmdW5jdGlvbiBpbWFnZShpdGVtLGJ1dHRvbil7CiAgc2hvdygn55m66YCB55SoUVLjgrPjg7zjg4knLGl0ZW1JbmZvKGl0ZW0pKyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD48aW1nIGFsdD0i55m66YCB55SoUVLjgrPjg7zjg4kiIGhpZGRlbj4nKTsKICBjb25zdCBoZWFkaW5nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgY29uc3QgaW1nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdpbWcnKTsKICBjb25zdCBzdGF0dXM9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKTsKICBjb25zdCBjYWNoZWQ9',
  'YnV0dG9uPy5xdWVyeVNlbGVjdG9yKCdpbWcnKTsKICBpZihjYWNoZWQmJiFjYWNoZWQuaGlkZGVuKXtpbWcuc3JjPWNhY2hlZC5zcmM7aW1nLmhpZGRlbj1mYWxzZTtzdGF0dXMuaGlkZGVuPXRydWU7fQogIHRyeXsKICAgIGNvbnN0IHByZXZpZXc9cXJDYWNoZS5nZXQoaXRlbS5pZCsnOicraXRlbS5xclJldmlzaW9uKyc6dHJ1ZScpOwogICAgY29uc3QgaW5pdGlhbD1wcmV2aWV3P2F3YWl0IHByZXZpZXcuY2F0Y2goKCk9Pm51bGwpOm51bGw7CiAgICBjb25zdCByZXN1bHQ9aW5pdGlhbCYmIWluaXRpYWwudGh1bWJuYWlsP2luaXRpYWw6YXdhaXQgY2FjaGVkUXIoaXRlbSxmYWxzZSk7CiAgICBpZighZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsKICAgIGltZy5zcmM9cmVzdWx0LnVybDtpbWcuaGlkZGVuPWZhbHNlO3N0YXR1cy5oaWRkZW49dHJ1ZTsKICB9Y2F0Y2goZXJyb3IpewogICAgaWYoaGVhZGluZy5pc0Nvbm5lY3RlZCl7c3RhdHVzLmhpZGRlbj10cnVlO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2aW5nKWV2ZW50LnByZXZl',
  'bnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3RpZnk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZuumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAgY29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBuYW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8uZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlTZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVyQ2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0',
  'b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAgZm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0dGluZ3MtJykpe2F3YWl0IHVwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vzc0xpbmtzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3NhbXBsZS1hZGQnKXthd2FpdCB1cGRhdGVTYW1wbGVEYXRhKCdhZGQnKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxlLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign44K144Oz44OX44Or44KS5YmK6ZmkJywnPHA+44K144Oz44OX44Or44Gu5L6d6aC844Go5bGl5q2044KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+OCteODs+ODl+ODq+OCkuWJiumZpOOBmeOCiycsKCk9PnVwZGF0ZVNhbXBsZURhdGEoJ2RlbGV0ZScpKTsKICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRpdChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtLGJ1dHRvbik7cmV0dXJuO30K',
  'ICBpZihuYW1lPT09J2xpbmUnKXtzaGFyZUxpbmUoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1bmRvJyl7CiAgICBjb25zdCBoaXN0b3J5SW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KTsKICAgIGlmKGhpc3RvcnlJbmRleD09PXVuZG9JbmRleChpdGVtKSl7CiAgICAgIGNvbnN0IHByZXZpb3VzPWl0ZW0uc3RhdHVzSGlzdG9yeVtoaXN0b3J5SW5kZXhdLmZyb207CiAgICAgIGNvbmZpcm1BY3Rpb24oJ+eZuumAgeaTjeS9nOOCkuWPluOCiua2iOOBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44GT44Gu5pON5L2c44KS5Y+W44KK5raI44GX44CB44CMJHtzdGF0ZXNbcHJldmlvdXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCflj5bjgormtojjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXMsaGlzdG9yeUluZGV4fSwn5pON5L2c44KS5Y+W44KK5raI44GX44G+44GX44GfJywndW5kbycsaXRlbSkpOwogICAgfQogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09',
  'J3BhY2snKXthd2FpdCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sJ+eZuumAgeW+heOBoeOBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0ZW0pO3JldHVybjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7llYblk4Hjga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+44GZ44GL77yfJzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVMYWJlbChpdGVtLG5leHQpfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBzaGVsbD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rpb24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgc2V0dGluZ3NWZXJzaW9uPXJlc3VsdC52ZXJz',
  'aW9uOwogIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nPz9bXX07Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAgICAgIHJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1zKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVtcyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNPTi5zdHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAgICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYmZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsK',
  'ICAgICAgZWxzZSBpZih1cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJlbmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgfQogIH1jYXRjaChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ/jgafjgY3jgb7jgZvjgpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNzPWZhbHNlO30KICBpZihtYW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9W107CiAgcHJldmlld0dlbmVyYXRpb24rKztxckNhY2hlLmNsZWFyKCk7CiAgc2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9TVE9SQUdFKTsKICB0cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj10cnVlOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgZG9jdW1lbnQucXVlcnlT',
  'ZWxlY3RvcignI3BhZ2VzLWxpbmsnKS5ocmVmPSdodHRwczovL3BvbnBvbi1vaC5naXRodWIuaW8vc2hpcHBpbmctbWFuYWdlbWVudC1kZW1vL2xpdmUvI2FjY2Vzcz0nK3ZhbHVlOwogICAgYWNjb3VudD1yZXN1bHQucm9sZTtyb2xlPWFjY291bnQ7ZmlsdGVyPSd3YWl0aW5nJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0OwogICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25TdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpOwogICAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTt9Y2F0Y2goZXJyb3Ipe30KICAgIHNoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7CiAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogICAgb3BlbkltcG9ydCgpOwogICAgcmV0dXJuIHRydWU7CiAgfWNhdGNoKGVycm9yKXsKICAgIHNpZ25PdXQoKTsKICAgIHJldHVybiBmYWxzZTsKICB9Cn0KZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpe2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO3NpZ25PdXQoKTt9fSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRkRXZlbnRMaXN0ZW5lcign',
  'Y2xpY2snLCgpPT5zeW5jKHRydWUpKTsKcm9sZXMuZm9yRWFjaChuYW1lPT5kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9sZT1uYW1lO2ZpbHRlcj0nd2FpdGluZyc7cXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7aWYocm9sZT09PSdhZG1pbicpb3BlbkltcG9ydCgpOwp9KSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PmFjdGlvbihldmVudCkuY2F0Y2goZXJyb3I9PmZsYXNoKGVycm9yLm1lc3NhZ2UpKSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQuaWQ9PT0nc2VhcmNoJyl7cXVlcnk9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlckNhcmRzKCk7fX0pOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxldmVudD0+ewogIGlmKGV2ZW50LnRhcmdldC5pZD09PSdzdGF0ZScpe2ZpbHRlcj1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyKCk7fQp9KTsKbGV0IGFydGVyeU9wZW5pbmc9ZmFsc2U7CmFzeW5jIGZ1bmN0aW9uIG9wZW5BcnRlcnlJbXBvcnQoZnJhZ21lbnQpewogIGlmKGFydGVyeU9wZW5pbmcpcmV0dXJuOwogIGFydGVyeU9wZW5pbmc9dHJ1ZTsKICBjb25zdCBhY3RpdmU9a2V5OwogIHRyeXsKICAgIGNvbnN0',
  'IGRhdGE9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50KTsKICAgIGlmKGFjdGl2ZT09PWtleSYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGRhdGEpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7YXJ0ZXJ5T3BlbmluZz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGRhdGEpewogIGNvbnN0IHtwYXlsb2FkLGV4aXN0aW5nLGFzc2lnbm1lbnQsc3VnZ2VzdGlvbixjaGFuZ2VkfT1kYXRhOwogIGNvbnN0IGlzTWFudWFsPWFzc2lnbm1lbnQ9PT1udWxsOwogIGNvbnN0IHNhdmVkPW5ldyBNYXAoZXhpc3RpbmcubWFwKHBhcmNlbD0+W3BhcmNlbC5udW1iZXIscGFyY2VsXSkpOwogIGNvbnN0IHJvdXRlU3RvcmVzPWNvbmZpZ3VyZWRQbGFjZXMoKTsKICBjb25zdCByb3V0ZXM9b3B0aW9ucyhbWycnLCfnmbrpgIHloLTmiYDjgpLpgbjmip4nXSwuLi5yb3V0ZVN0b3Jlcy5tYXAodj0+W3Ysdl0pXSxzdWdnZXN0aW9uPy5zdG9yZT8/JycpOwogIGNvbnN0IGdldERlZmF1bHQ9KG51bWJlcixpbmRleCk9PmFzc2lnbm1lbnQ/LltudW1iZXItMV0/LltpbmRleF0/PzA7CiAgY29uc3QgcGFyY2VsRmllbGRzPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxpbmRleCk9PnsKICAgIGNvbnN0IG51bWJlcj1pbmRleCsxLCBy',
  'ZWNvcmQ9c2F2ZWQuZ2V0KG51bWJlcik7CiAgICBjb25zdCBxdWFudGl0aWVzPXBheWxvYWQuaXRlbXMubWFwKChpdGVtLGkpPT57CiAgICAgIGNvbnN0IHZhbHVlPWdldERlZmF1bHQobnVtYmVyLGkpLCBsYWJlbD1lc2MoaXRlbS5sYWJlbCsn77yI5YWoJytpdGVtLnF1YW50aXR5KyfvvIknKTsKICAgICAgaWYoIWlzTWFudWFsJiYhdmFsdWUpcmV0dXJuICcnOwogICAgICByZXR1cm4gaXNNYW51YWw/JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0icS0nK251bWJlcisnLScraSsnIiB0eXBlPSJudW1iZXIiIG1pbj0iMCIgbWF4PSInK2l0ZW0ucXVhbnRpdHkrJyIgc3RlcD0iMSIgdmFsdWU9IicrdmFsdWUrJyIgcmVxdWlyZWQ+PC9sYWJlbD4nCiAgICAgICAgOic8bGk+JytsYWJlbCsnIMOXICcrdmFsdWUrJzwvbGk+JzsKICAgIH0pLmpvaW4oJycpOwogICAgY29uc3Qgc3RhdHVzPXJlY29yZD8nPHA+55m76Yyy5riI44G/IMK3ICcrZXNjKHN0YXRlc1tyZWNvcmQuc3RhdGVdPz9yZWNvcmQuc3RhdGUpKyc8L3A+JzonPGxhYmVsIGNsYXNzPSJjaGVjayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJwYXJjZWwiIHZhbHVlPSInK251bWJlcisnIiBjaGVja2VkPuOBk+OBruiNt+eJqeOCkueZu+mMsjwvbGFiZWw+JzsKICAgIHJldHVybiAnPGZpZWxkc2V0PjxsZWdlbmQ+6I2354mpICcrbnVtYmVyKycgwrcgJytlc2MocGF5bG9hZC5wYXJjZWxHcm91cElkKyc6JytudW1iZXIpKyc8L2xlZ2VuZD4nK3N0YXR1',
  'cysKICAgICAgKGNoYW5nZWQ/Jyc6aXNNYW51YWw/cXVhbnRpdGllczonPHVsPicrcXVhbnRpdGllcysnPC91bD4nKSsKICAgICAgKCFjaGFuZ2VkJiYhcmVjb3JkPyc8bGFiZWw+5Luj6KGo5YaZ55yfPHNlbGVjdCBuYW1lPSJwaG90by0nK251bWJlcisnIj48L3NlbGVjdD48L2xhYmVsPic6JycpKyc8L2ZpZWxkc2V0Pic7CiAgfSkuam9pbignJyk7CiAgY29uc3Qgcm91dGVGaWVsZHM9JzxsYWJlbD7nmbrpgIHloLTmiYA8c2VsZWN0IG5hbWU9InJvdXRlLXN0b3JlIiByZXF1aXJlZD4nK3JvdXRlcysnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+55m66YCB5pa55rOVPHNlbGVjdCBuYW1lPSJyb3V0ZS1tZXRob2QiIHJlcXVpcmVkPjwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFtbJ+mAgeaWmeODkeOCv+ODvOODs++8iOS7u+aEj++8iScsJ3BhdHRlcm5OYW1lJyxwYXlsb2FkLnBhdHRlcm5OYW1lXV0pOwogIGNvbnN0IHN1Ym1pdD1jaGFuZ2VkfHxleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBhcmNlbENvdW50PycnOnJvdXRlRmllbGRzKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPumBuOOCk+OBoOiNt+eJqeOCkueZu+mMsuOBmeOCizwvYnV0dG9uPic7CiAgY29uc3Qgd2FybmluZz1jaGFuZ2VkPyc8cCBjbGFzcz0iZXJyb3IiPkFydGVyeeOBruaYjue0sOOBjOWIneWbnuS/neWtmOaZguOBi+OCieWkieOCj+OCiuOBvuOBl+OBn+OAguaXouWtmOS+nemgvOOBr+S4iuabuOOBjeOBm+OB',
  'muOAgeaui+OCiuOBruiNt+eJqeOBr+eZu+mMsuOBp+OBjeOBvuOBm+OCk+OAgjwvcD4nOicnOwogIGNvbnN0IGFsbFNhdmVkPSFjaGFuZ2VkJiZleGlzdGluZy5sZW5ndGg9PT1wYXlsb2FkLnBhcmNlbENvdW50Pyc8cCByb2xlPSJzdGF0dXMiPuOBmeOBueOBpuOBruiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmeOAgjwvcD4nOicnOwogIHNob3coJ0FydGVyeeOBi+OCieeZuumAgeS+nemgvOOCkueZu+mMsicsJzxwPuWHuuiNt+eVquWPtyAnK2VzYyhwYXlsb2FkLnNvdXJjZU9yZGVySWQpKycgwrcgJytlc2MocGF5bG9hZC5wbGF0Zm9ybSkrJzwvcD48cCBjbGFzcz0ic3VidGxlIj5BcnRlcnnjga7nmbrpgIHmg4XloLHvvJonK2VzYyhbcGF5bG9hZC5tZXRob2QscGF5bG9hZC5wYXR0ZXJuTmFtZV0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyDCtyAnKSkrJzwvcD4nK3dhcm5pbmcrYWxsU2F2ZWQrJzxmb3JtPicrcGFyY2VsRmllbGRzK3N1Ym1pdCsnPC9mb3JtPicpOwogIGlmKCFzdWJtaXQpcmV0dXJuOwogIGNvbnN0IGZvcm09ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKSwgcGxhY2U9Zm9ybS5lbGVtZW50c1sncm91dGUtc3RvcmUnXSwgbWV0aG9kPWZvcm0uZWxlbWVudHNbJ3JvdXRlLW1ldGhvZCddOwogIGNvbnN0IHF1YW50aXRpZXM9KCk9PmFzc2lnbm1lbnQ/P0FycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+cGF5bG9hZC5pdGVtcy5tYXAoKF8saSk9Pk51bWJlcihmb3Jt',
  'LmVsZW1lbnRzWydxLScrKG4rMSkrJy0nK2ldLnZhbHVlKSkpOwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9Y29uZmlndXJlZE1ldGhvZHMocGxhY2UudmFsdWUpLm1hcCh2YWx1ZT0+W3ZhbHVlLHZhbHVlXSk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn55m66YCB5pa55rOV44KS6YG45oqeJ10sLi4uY2hvaWNlc10scGxhY2UudmFsdWU9PT1zdWdnZXN0aW9uPy5zdG9yZT9zdWdnZXN0aW9uPy5tZXRob2Q6JycpOwogICAgaWYoY2hvaWNlcy5sZW5ndGg9PT0xKW1ldGhvZC52YWx1ZT1jaG9pY2VzWzBdWzBdOwogIH07CiAgY29uc3QgdXBkYXRlUGhvdG9zPSgpPT57CiAgICBjb25zdCBncmlkPXF1YW50aXRpZXMoKTsKICAgIGdyaWQuZm9yRWFjaCgocm93LGluZGV4KT0+ewogICAgICBjb25zdCBzZWxlY3Q9Zm9ybS5lbGVtZW50c1sncGhvdG8tJysoaW5kZXgrMSldOwogICAgICBpZighc2VsZWN0KXJldHVybjsKICAgICAgY29uc3QgcGhvdG9zPVsuLi5uZXcgTWFwKHBheWxvYWQuaXRlbXMuZmxhdE1hcCgoaXRlbSxpKT0+cm93W2ldPjAmJml0ZW0ucGhvdG9Vcmw/W1tpdGVtLnBob3RvVXJsLGl0ZW0ubGFiZWxdXTpbXSkpXTsKICAgICAgY29uc3QgY2hvc2VuPXBob3Rvcy5zb21lKChbdXJsXSk9PnVybD09PXNlbGVjdC52YWx1ZSk/c2VsZWN0LnZhbHVlOnBob3Rvc1swXT8uWzBdPz8nJzsKICAgICAgc2VsZWN0LmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+WG',
  'meecn+OBquOBlyddLC4uLnBob3Rvc10sY2hvc2VuKTsKICAgIH0pOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5uYW1lPy5zdGFydHNXaXRoKCdxLScpKXVwZGF0ZVBob3RvcygpO30pOwogIHVwZGF0ZU1ldGhvZHMoKTt1cGRhdGVQaG90b3MoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGN1cnJlbnQ9PnsKICAgIGNvbnN0IG51bWJlcnM9Wy4uLm5ldyBGb3JtRGF0YShjdXJyZW50KS5nZXRBbGwoJ3BhcmNlbCcpXS5tYXAoTnVtYmVyKTsKICAgIGNvbnN0IHBob3Rvcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PmZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKG4rMSldPy52YWx1ZT8/JycpOwogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnYXJ0ZXJ5U2F2ZScsZnJhZ21lbnQse251bWJlcnMsYXNzaWdubWVudDpxdWFudGl0aWVzKCksc3RvcmU6cGxhY2UudmFsdWUsbWV0aG9kOm1ldGhvZC52YWx1ZSxwYXR0ZXJuTmFtZTpjdXJyZW50LmVsZW1lbnRzLnBhdHRlcm5OYW1lLnZhbHVlLnRyaW0oKSxwaG90b3N9KTsKICAgICAgY29uc3QgY2hhbmdlZElkcz1uZXcgU2V0KHJlc3VsdC5jcmVhdGVkLm1hcChpdGVtPT5pdGVtLmlkKSk7CiAgICAgIGl0ZW1zPVsuLi5yZXN1bHQuY3Jl',
  'YXRlZCwuLi5pdGVtcy5maWx0ZXIoaXRlbT0+IWNoYW5nZWRJZHMuaGFzKGl0ZW0uaWQpKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDsKICAgICAgZGlkU2F2ZShyZXN1bHQuY3JlYXRlZC5sZW5ndGg/J0FydGVyeeOBrueZuumAgeS+nemgvOOCkicrcmVzdWx0LmNyZWF0ZWQubGVuZ3RoKyfku7bnmbvpjLLjgZfjgb7jgZfjgZ8nOifpgbjjgpPjgaDojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZknKTsKICAgICAgY29uc3QgYWZ0ZXI9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50KTsKICAgICAgaWYoYWZ0ZXIuZXhpc3RpbmcubGVuZ3RoPT09YWZ0ZXIucGF5bG9hZC5wYXJjZWxDb3VudCl7cGVuZGluZ0ltcG9ydD1udWxsO2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO30KICAgICAgcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGFmdGVyKTsKICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIG9wZW5JbXBvcnQoKXsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdhZG1pbid8fCFwZW5kaW5nSW1wb3J0fHxkaWFsb2cub3BlbilyZXR1cm47CiAgaWYocGVuZGluZ0ltcG9ydC5zb3VyY2U9PT0nYXJ0ZXJ5Jyl7b3BlbkFydGVyeUltcG9ydChwZW5kaW5nSW1wb3J0LmZyYWdtZW50KTtyZXR1cm47fQogIGNvbnN0IGRyYWZ0PXBlbmRpbmdJbXBvcnQ7CiAg',
  'aWYoZHJhZnQubG9hZGluZylyZXR1cm47CiAgZHJhZnQubG9hZGluZz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHN1Z2dlc3Rpb249YXdhaXQgY2FsbCgnaW5zdHJ1bWVudFJvdXRlJyx7c3RvcmU6ZHJhZnQuc3RvcmUsbWV0aG9kOmRyYWZ0Lm1ldGhvZCxwYXR0ZXJuTmFtZTpkcmFmdC5wYXR0ZXJuTmFtZX0pOwogICAgaWYocGVuZGluZ0ltcG9ydD09PWRyYWZ0JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cub3BlbillZGl0KG51bGwsZHJhZnQsc3VnZ2VzdGlvbik7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXtkcmFmdC5sb2FkaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZWFkSW1wb3J0KHZhbHVlKXsKICBpZih2YWx1ZT8uc3RhcnRzV2l0aCgnYXJ0ZXJ5PScpKXsKICAgIGNvbnN0IGZyYWdtZW50PXZhbHVlLnNsaWNlKCdhcnRlcnk9Jy5sZW5ndGgpOwogICAgaWYoZnJhZ21lbnQubGVuZ3RoPjE4MDAwKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44GM6ZW344GZ44GO44G+44GZ44CCJyk7cmV0dXJuO30KICAgIHRyeXsKICAgICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudChmcmFnbWVudCkpOwogICAgICBpZighZGF0YXx8ZGF0YS5zb3VyY2UhPT0nYXJ0ZXJ5J3x8ZGF0YS52ZXJzaW9uIT09MXx8IUFycmF5LmlzQXJyYXkoZGF0YS5pdGVtcykpdGhyb3cgRXJyb3IoJ2ludmFsaWQnKTsKICAgICAgcGVuZGluZ0ltcG9y',
  'dD17c291cmNlOidhcnRlcnknLGZyYWdtZW50fTsKICAgICAgb3BlbkltcG9ydCgpOwogICAgfWNhdGNoKGVycm9yKXtmbGFzaCgnQXJ0ZXJ56YCj5pC6VVJM44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJyk7fQogICAgcmV0dXJuOwogIH0KICBpZighdmFsdWU/LnN0YXJ0c1dpdGgoJ2luc3RydW1lbnQ9Jyl8fHZhbHVlLmxlbmd0aD44MDAwKXJldHVybjsKICB0cnl7CiAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KHZhbHVlLnNsaWNlKCdpbnN0cnVtZW50PScubGVuZ3RoKSkpOwogICAgaWYoIWRhdGF8fHR5cGVvZiBkYXRhLnNvdXJjZU9yZGVySWQhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEuY29kZSE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5uYW1lIT09J3N0cmluZycpdGhyb3cgRXJyb3IoJ+eZuumAgeS+nemgvOOBruW9ouW8j+OBjOeEoeWKueOBp+OBmeOAgicpOwogICAgY29uc3QgaGludD12YWx1ZT0+dHlwZW9mIHZhbHVlPT09J3N0cmluZyc/dmFsdWUudHJpbSgpLnNsaWNlKDAsMTAwKTonJzsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VPcmRlcklkLGNvZGU6ZGF0YS5jb2RlLG5hbWU6ZGF0YS5uYW1lLHBsYXRmb3JtOmRhdGEucGxhdGZvcm0sCiAgICAgIHN0b3JlOmhpbnQoZGF0YS5zdG9yZSksbWV0aG9kOmhpbnQoZGF0YS5tZXRob2QpLHBhdHRlcm5OYW1lOmhpbnQoZGF0YS5wYXR0ZXJuTmFtZSkscGhvdG9Vcmw6c2Fm',
  'ZVVybChkYXRhLnBob3RvVXJsKX07CiAgICBvcGVuSW1wb3J0KCk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaCgn5qW95Zmo566h55CG44GL44KJ44Gu55m66YCB5L6d6aC844KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJyk7fQp9Cmdvb2dsZS5zY3JpcHQudXJsLmdldExvY2F0aW9uKGFzeW5jICh7aGFzaH0pPT57CiAgaWYoaGFzaD8uc3RhcnRzV2l0aCgnYWNjZXNzPScpKXsKICAgIGNvbnN0IHRva2VuPWhhc2guc2xpY2UoJ2FjY2Vzcz0nLmxlbmd0aCk7CiAgICBpZighL15bYS16MC05XXs0MH0kLy50ZXN0KHRva2VuKXx8IWF3YWl0IHNpZ25Jbih0b2tlbikpZmxhc2goJ+OCouOCr+OCu+OCuVVSTOOBjOeEoeWKueOBp+OBmeOAgicpOwogICAgcmV0dXJuOwogIH0KICByZWFkSW1wb3J0KGhhc2gpOwogIGxldCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpOwogIGlmKCFzYXZlZEtleSl7dHJ5e3NhdmVkS2V5PWxvY2FsU3RvcmFnZS5nZXRJdGVtKExPR0lOX1NUT1JBR0UpO31jYXRjaChlcnJvcil7fX0KICBpZihzYXZlZEtleSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwp9KTsKc2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlzaWJpbGl0eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMoKTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
