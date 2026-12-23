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
      if(r.skipNotification!==undefined&&(r.skipNotification!==true||r.pack))throw Error('発送通知不要は、梱包済みを経由しないルールで選択してください。');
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
function statusUndoTarget_(item,role) {
  const last=item.statusHistory?.[0];
  if(last){
    if(last.kind!=='move'||last.to!==item.state)return null;
    return role==='admin'||last.by==='worker'||last.asWorker?last.from:null;
  }
  return role==='admin'?({packed:'waiting',done:item.flow.pack?'packed':'waiting',notified:'done'}[item.state]??null):null;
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
      const undoTarget=statusUndoTarget_(old,actor);
      const allowed=operation==='undo'?undoTarget===action:actor==='worker'
        ? (old.state==='waiting'&&old.flow.pack&&action==='packed')||(canShip&&action==='done')
        : (old.state==='done'&&!old.flow.skipNotification&&action==='notified')||undoTarget===action||(['waiting','packed'].includes(old.state)&&action==='cancelled');
      if(!allowed)throw Error('この操作は現在の状態では実行できません。');
      item={...old,state:action};
    }
    item.stateRevision=(old?.stateRevision??0)+(old&&old.state!==item.state?1:0);
    if(!old||old.state!==item.state||((operation==='edit')&&(old.store!==item.store||old.method!==item.method))){
      const kind=!old?'create':operation==='edit'?'route':operation==='undo'||statusUndoTarget_(old,actor)===item.state?'undo':'move';
      item.statusHistory=[{at:TS(),by:ctx.role,...(actor!==ctx.role?{asWorker:true}:{}),from:old?.state??null,to:item.state,kind},...(old?.statusHistory??[])].slice(0,20);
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
  'gqrjgq8nLCfjgZ3jga7ku5YnXTsKY29uc3Qgc3RhdGVzID0ge3dhaXRpbmc6J+aiseWMheW+heOBoScscGFja2VkOifmorHljIXmuIjjgb8nLGRvbmU6J+eZ',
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
  'v++8iOeZuumAgemAmuefpeS4jeimge+8iSc6Zmxvdy5wYWNrPyfmorHljIXmuIjjgb/jgpLntYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nOwpmdW5jdGlv',
  'biB1bmRvVGFyZ2V0KGl0ZW0pewogIGNvbnN0IGxhc3Q9aXRlbS5zdGF0dXNIaXN0b3J5Py5bMF07CiAgaWYobGFzdClyZXR1cm4gbGFzdC5raW5kPT09J21v',
  'dmUnJiZsYXN0LnRvPT09aXRlbS5zdGF0ZSYmKHJvbGU9PT0nYWRtaW4nfHxsYXN0LmJ5PT09J3dvcmtlcid8fGxhc3QuYXNXb3JrZXIpP2xhc3QuZnJvbTpu',
  'dWxsOwogIHJldHVybiByb2xlPT09J2FkbWluJz8oe3BhY2tlZDond2FpdGluZycsZG9uZTppdGVtLmZsb3cucGFjaz8ncGFja2VkJzond2FpdGluZycsbm90',
  'aWZpZWQ6J2RvbmUnfVtpdGVtLnN0YXRlXT8/bnVsbCk6bnVsbDsKfQpmdW5jdGlvbiBzdGF0dXNMb2coaXRlbSl7CiAgY29uc3QgbG9ncz1pdGVtLnN0YXR1',
  'c0hpc3Rvcnk/P1tdOwogIGNvbnN0IGZvcm1hdD1lbnRyeT0+ZGF0ZS5mb3JtYXQoZW50cnkuYXQpKycgwrcgJysoZW50cnkuYnk9PT0nd29ya2VyJz8n55m6',
  '6YCB5ouF5b2T6ICFJzon566h55CG6ICFJykrJyDCtyAnKwogICAgKGVudHJ5LmtpbmQ9PT0nY3JlYXRlJz8n5L6d6aC855m76YyyJzplbnRyeS5raW5kPT09',
  'J3JvdXRlJz8n55m66YCB44Or44O844Or44KS5aSJ5pu0JzplbnRyeS5raW5kPT09J3VuZG8nPyfnirbmhYvjgpLmiLvjgZknOifnirbmhYvjgpLlpInmm7Qn',
  'KSsKICAgICcgwrcgJysoZW50cnkuZnJvbT9zdGF0ZXNbZW50cnkuZnJvbV0rJyDihpIgJzonJykrc3RhdGVzW2VudHJ5LnRvXTsKICBjb25zdCB1bmRvPXVu',
  'ZG9UYXJnZXQoaXRlbSk/YnRuKCd1bmRvJywn55u05YmN44Gu5pON5L2c44KS5oi744GZJyk6Jyc7CiAgcmV0dXJuICc8ZGV0YWlscyBjbGFzcz0ic3VidGxl',
  'IHN0YXR1cy1oaXN0b3J5Ij48c3VtbWFyeT7nmbrpgIHlsaXmrbQgJytsb2dzLmxlbmd0aCsn5Lu2PC9zdW1tYXJ5PicrCiAgICAobG9ncy5sZW5ndGg/Jzxv',
  'bD4nK2xvZ3MubWFwKGVudHJ5PT4nPGxpPicrZXNjKGZvcm1hdChlbnRyeSkpKyc8L2xpPicpLmpvaW4oJycpKyc8L29sPic6JzxwPueZuumAgeWxpeattOOB',
  'r+OBguOCiuOBvuOBm+OCkzwvcD4nKSt1bmRvKyc8L2RldGFpbHM+JzsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXm',
  'gKXkvr/jgrPjg7Pjg5Hjgq/jg4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG',
  '44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53j',
  'grnjg4htaW5pJ10KXS5mbGF0TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4u',
  'LmRlZmF1bHRGbG93KHN0b3Jlc1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9Owpm',
  'dW5jdGlvbiBjYXJkKGl0ZW0pewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2Vs',
  'bGVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m7',
  '6YyyJykpOwoKICBpZihpdGVtLnFyJiYocm9sZT09PSdhZG1pbid8fGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJykpIGFjdGlvbnMucHVzaChidG4oJ3FyJywn',
  'UVLjgrPjg7zjg4nooajnpLonLHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPydwcmltYXJ5JzonJykpOwogIGlmKHJvbGU9PT0nd29y',
  'a2VyJyl7CiAgICBpZihpdGVtLnN0YXRlPT09J3dhaXRpbmcnJiZpdGVtLmZsb3cucGFjaykgYWN0aW9ucy5wdXNoKGJ0bigncGFjaycsJ+aiseWMheWujOS6',
  'hicsJ3ByaW1hcnknKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J3BhY2tlZCd8fCghaXRlbS5mbG93LnBhY2smJmlzT3BlbihpdGVtKSkpIGFjdGlvbnMucHVz',
  'aChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24gZGlzYWJsZWQ+55m66YCB5a6M5LqG77yIUVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRuKCdzaGlwJywn',
  '55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidwcmltYXJ5JykpOwogIH1lbHNlIGlmKGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJyl7CiAgICBhY3Rpb25zLnB1',
  'c2goYnRuKCdlZGl0Jywn57eo6ZuGJykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9uKSBhY3Rpb25z',
  'LnB1c2goYnRuKCdub3RpZnknLCfnmbrpgIHpgJrnn6XmuIjjgb/jgavjgZnjgosnLCdwcmltYXJ5JykpOwogICAgaWYoaXNPcGVuKGl0ZW0pKSBhY3Rpb25z',
  'LnB1c2goYnRuKCdjYW5jZWwnLCfjgq3jg6Pjg7Pjgrvjg6snLCdkYW5nZXInKSk7CiAgfQogIGNvbnN0IGNvbnRyb2xzPWFjdGlvbnM7CiAgcmV0dXJuIGA8',
  'YXJ0aWNsZSBjbGFzcz0iY2FyZCIgZGF0YS1pZD0iJHtpdGVtLmlkfSI+PGRpdiBjbGFzcz0ibGluZSI+PHNwYW4gY2xhc3M9ImJhZGdlICR7aXRlbS5zdGF0',
  'ZX0iPiR7c3RhdGVzW2l0ZW0uc3RhdGVdfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICAke2l0',
  'ZW0uc3RhdGU9PT0nZG9uZScmJml0ZW0uZmxvdy5za2lwTm90aWZpY2F0aW9uPyc8cCBjbGFzcz0ic3VidGxlIj7nmbrpgIHpgJrnn6XkuI3opoE8L3A+Jzon',
  'J30ke3N0YXR1c0xvZyhpdGVtKX0KICAke2l0ZW0uZXh0ZXJuYWw/LnNvdXJjZT09PSdhcnRlcnknP2A8cCBjbGFzcz0ic3VidGxlIj5BcnRlcnkgJHtlc2Mo',
  'aXRlbS5leHRlcm5hbC5zb3VyY2VPcmRlcklkKX0gwrcg6I2354mpICR7ZXNjKGl0ZW0uZXh0ZXJuYWwucGFyY2VsSWQpfTwvcD5gOicnfQogIDxoMj4ke2Vz',
  'YyhpdGVtLm5hbWUpfSR7aXRlbS5zYW1wbGU/JyA8c3BhbiBjbGFzcz0iYmFkZ2UiPuOCteODs+ODl+ODqzwvc3Bhbj4nOicnfTwvaDI+JHtzYWZlVXJsKGl0',
  'ZW0ucGhvdG9VcmwpP2A8cCBjbGFzcz0icGhvdG8iPjxhIGhyZWY9IiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfSIgdGFyZ2V0PSJfYmxhbmsiIHJl',
  'bD0ibm9vcGVuZXIgbm9yZWZlcnJlciI+JHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9PC9hPjwvcD5gOiIifTxkaXY+JHtlc2MoaXRlbS5zdG9yZSl9',
  'IMK3ICR7ZXNjKGl0ZW0ubWV0aG9kKX08L2Rpdj48ZGl2IGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0ucGxhdGZvcm0pfSR7aXRlbS5sb2NhdGlvbiA/IGAg',
  'wrcg5L+d566h5aC05omAICR7ZXNjKGl0ZW0ubG9jYXRpb24pfWAgOiAnJ308L2Rpdj4KICAke2l0ZW0ucGF0dGVybk5hbWUgPyBgPGRpdiBjbGFzcz0ic3Vi',
  'dGxlIj7pgIHmlpnjg5Hjgr/jg7zjg7MgJHtlc2MoaXRlbS5wYXR0ZXJuTmFtZSl9PC9kaXY+YCA6ICcnfSR7aXRlbS5pbnN0cnVjdGlvbnMgPyBgPHAgY2xh',
  'c3M9Imluc3RydWN0aW9ucyI+JHtlc2MoaXRlbS5pbnN0cnVjdGlvbnMpfTwvcD5gIDogJyd9PGRpdiBjbGFzcz0iYmFkZ2VzIj4ke2JhZGdlcyhpdGVtKX08',
  'L2Rpdj48ZGl2IGNsYXNzPSJhY3Rpb25zIj4ke2NvbnRyb2xzLmpvaW4oJycpfTwvZGl2PjwvYXJ0aWNsZT5gOwp9CmZ1bmN0aW9uIHZpc2libGVJdGVtcygp',
  'e3JldHVybiBpdGVtczt9CmZ1bmN0aW9uIHJlbmRlcigpewogIGZvcihjb25zdCBuYW1lIG9mIHJvbGVzKXsKICAgIGNvbnN0IHRhYj1kb2N1bWVudC5xdWVy',
  'eVNlbGVjdG9yKCcjJytuYW1lKTsKICAgIHRhYi5oaWRkZW49YWNjb3VudCE9PSdhZG1pbic7CiAgICB0YWIuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQn',
  'LFN0cmluZyhyb2xlPT09bmFtZSkpOwogIH0KICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYWN0b3InKS50ZXh0Q29udGVudD1hc1dvcmtlcigpPyfnmbrp',
  'gIHmi4XlvZPogIXnlLvpnaLvvIjnrqHnkIbogIXvvIknOmFjY291bnQ9PT0nYWRtaW4nPyfnrqHnkIbogIUnOifnmbrpgIHmi4XlvZPogIUnOwogIGlmKHJv',
  'bGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygpO3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ3dhaXRpbmcn',
  'LCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRpb24nXTpbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJ107CiAgY29uc3QgZmlsdGVyS2V5cyA9IFsn',
  'YWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlmaWVkJywnY2FuY2VsbGVkJ107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2IGNsYXNzPSJoZWFkaW5n',
  'Ij48aDE+JHtyb2xlPT09J2FkbWluJz8n55m66YCB566h55CGJzon55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdhZG1pbic/YnRuKCdhZGQn',
  'LCfvvIsg55m66YCB5L6d6aC844KS6L+95YqgJywncHJpbWFyeScpOicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2NvdW50ZXJLZXlzLm1hcChr',
  'ZXk9PmA8YnV0dG9uIGRhdGEtYWN0aW9uPSJzdGF0IiBkYXRhLWZpbHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09a2V5fSI+JHtmaWx0',
  'ZXJzW2tleV1bMF19PHN0cm9uZz4ke3Zpc2libGVJdGVtcygpLmZpbHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0cm9uZz48L2J1dHRvbj5g',
  'KS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJwbGFjZXMiIHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgiPiR7W1snJywn5YWo55m6',
  '6YCB5YWIJ10sLi4uWy4uLm5ldyBTZXQoWy4uLnByZWZlcmVuY2VzLnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0ubWFwKHY9Plt2LHZdKV0u',
  'bWFwKChbdmFsdWUsbGFiZWxdKT0+JzxidXR0b24gZGF0YS1hY3Rpb249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkrJyIgYXJpYS1wcmVzc2Vk',
  'PSInKyhzdG9yZUZpbHRlcj09PXZhbHVlKSsnIj4nK2VzYyhsYWJlbCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImZpbHRl',
  'cnMiPjxpbnB1dCBpZD0ic2VhcmNoIiB0eXBlPSJzZWFyY2giIGFyaWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiBwbGFjZWhvbGRl',
  'cj0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHZhbHVlPSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIgYXJpYS1sYWJlbD0i55m6',
  '6YCB54q25rOBIj4ke29wdGlvbnMoZmlsdGVyS2V5cy5tYXAoa2V5PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9zZWxlY3Q+PC9kaXY+CiAg',
  'PHAgaWQ9InJlc3VsdHMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNzPSJjYXJkcyI+PC9kaXY+',
  'PGRpdiBpZD0ibW9yZSIgY2xhc3M9InRvb2xzIj48L2Rpdj4KYDsKICByZW5kZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRlclNldHRpbmdzKCl7CiAgY29u',
  'c3QgYWN0aW9ucz0oa2V5LGksbGFiZWwpPT5bJ3VwJywnZG93biddLm1hcCgoZGlyZWN0aW9uLGluZGV4KT0+ewogICAgY29uc3QgZGlzYWJsZWQ9aSsoaW5k',
  'ZXg/MTotMSk8MHx8aSsoaW5kZXg/MTotMSk+PXByZWZlcmVuY2VzW2tleV0ubGVuZ3RoOwogICAgY29uc3QgbmFtZT1sYWJlbCsn44KSJysoaW5kZXg/J+S4',
  'iyc6J+S4iicpKyfjgbjnp7vli5UnOwogICAgcmV0dXJuICc8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249InNldHRpbmdzLScrZGlyZWN0aW9u',
  'KyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2krJyIgYXJpYS1sYWJlbD0iJytlc2MobmFtZSkrJyIgdGl0bGU9IicrZXNjKG5hbWUpKyci',
  'JysoZGlzYWJsZWQ/JyBkaXNhYmxlZCc6JycpKyc+JysoaW5kZXg/J+KGkyc6J+KGkScpKyc8L2J1dHRvbj4nOwogIH0pLmpvaW4oJycpK3NldHRpbmdCdXR0',
  'b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLGtleSxpLCfliYrpmaQnKTsKICBjb25zdCBuYW1lcz0oa2V5LGxhYmVs',
  'KT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48dWwgY2xhc3M9ImNhdGFsb2ciPicrcHJlZmVyZW5jZXNba2V5XS5tYXAoKHZh',
  'bHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrYWN0aW9ucyhrZXksaSx2YWx1ZSkrJzwvbGk+Jykuam9pbignJykrJzwvdWw+Jytz',
  'ZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLm1hcCgo',
  'cixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+UVLvvJonK3FyUm9sZXNb',
  'ci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrYWN0aW9ucygncm91dGVzJyxpLHIuc3RvcmUrJ+ODuycrci5tZXRob2QpKyc8L2xpPicp',
  'LmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChlPT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNjKGRhdGUuZm9ybWF0KGUuYXQp',
  'KSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFwcC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gxPjxkaXYgY2xhc3M9ImNhcmRz',
  'Ij4nK25hbWVzKCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48c2VjdGlvbiBjbGFzcz0i',
  'Y2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOBqOOBq1FS55m76Yyy5ouF',
  '5b2T44Go6YCy44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+JytzZXR0aW5nQnV0dG9u',
  'KCdlZGl0Jywncm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0iY2FyZCBzZXR0aW5ncy1y',
  'b3V0ZXMiPjxzdW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5PicrKGxvZ3N8fCc8cD7mk43k',
  'vZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz48c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7j',
  'gqLjgq/jgrvjgrlVUkw8L2gyPicrYnRuKCdhY2Nlc3MtbGlua3MnLCfjgqLjgq/jgrvjgrlVUkzjgpLooajnpLonKSsnPC9zZWN0aW9uPic7CiAgY29uc3Qg',
  'Y291bnQ9aXRlbXMuZmlsdGVyKGl0ZW09Pml0ZW0uc2FtcGxlKS5sZW5ndGg7CiAgYXBwLmluc2VydEFkamFjZW50SFRNTCgnYmVmb3JlZW5kJywnPHNlY3Rp',
  'b24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+44K144Oz44OX44Or44OH44O844K/77yIJytjb3VudCsn5Lu277yJPC9oMj4nKwogICAgKGNv',
  'dW50PDIwP2J0bignc2FtcGxlLWFkZCcsJ+OCteODs+ODl+ODq+OCkjIw5Lu244Gr44GZ44KLJyk6JycpKyhjb3VudD9idG4oJ3NhbXBsZS1kZWxldGUnLCfj',
  'grXjg7Pjg5fjg6vjgpLliYrpmaQnLCdkYW5nZXInKTonJykrJzwvc2VjdGlvbj4nKwogICAgJzxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRl',
  'cyI+PGgyPueZuumAgeOBruWvvuW/nOihqDwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nKyhwcmVmZXJlbmNlcy5tYXBwaW5ncz8/W10pLm1hcCgobSxpKT0+',
  'CiAgICAgICc8bGk+PHNwYW4+Jytlc2MoKG0uc291cmNlPT09J2FydGVyeSc/J0FydGVyeSc6J+alveWZqCcpKycgwrcgJytbbS5mcm9tTWV0aG9kLG0ucGF0',
  'dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgLyAnKSsnIOKGkiAnK20uc3RvcmUrJyAvICcrbS5tZXRob2QpKyc8L3NwYW4+JysKICAgICAgc2V0',
  'dGluZ0J1dHRvbignZWRpdCcsJ21hcHBpbmdzJyxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLCdtYXBwaW5ncycsaSwn5YmK6ZmkJykrJzwv',
  'bGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLC0xLCflr77lv5zjgpLov73liqAnKSsnPC9zZWN0aW9uPicp',
  'Owp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0ZVNhbXBsZURhdGEob3BlcmF0aW9uKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBjb25zdCByZXN1',
  'bHQ9YXdhaXQgY2FsbCgndXBkYXRlU2FtcGxlJyxvcGVyYXRpb24pOwogICAgaWYocmVzdWx0LmFkZGVkKWl0ZW1zPVsuLi5yZXN1bHQuYWRkZWQsLi4uaXRl',
  'bXNdOwogICAgZWxzZSBpdGVtcz1pdGVtcy5maWx0ZXIoaXRlbT0+IXJlc3VsdC5yZW1vdmVkLmluY2x1ZGVzKGl0ZW0uaWQpKTsKICAgIGRpZFNhdmUocmVz',
  'dWx0LmFkZGVkPyfjgrXjg7Pjg5fjg6vjgpLov73liqDjgZfjgb7jgZfjgZ8nOifjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZfjgb7jgZfjgZ8nKTsKICB9KTsK',
  'fQphc3luYyBmdW5jdGlvbiBzaG93QWNjZXNzTGlua3MoKXsKICBjb25zdCBhY3RpdmU9a2V5OwogIGNvbnN0IGxpbmtzPWF3YWl0IGNhbGwoJ2FjY2Vzc0xp',
  'bmtzJyk7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGUhPT0nc2V0dGluZ3MnfHxhY3RpdmUhPT1rZXkpcmV0dXJuOwogIGNvbnN0IGZpZWxkPShsYWJl',
  'bCx0b2tlbik9Pic8bGFiZWw+JytsYWJlbCsnPGlucHV0IHR5cGU9InRleHQiIHJlYWRvbmx5IHZhbHVlPSInK2VzYyhMT0dJTl9VUkwrJyNhY2Nlc3M9Jyt0',
  'b2tlbikrJyI+PC9sYWJlbD4nOwogIHNob3coJ+OCouOCr+OCu+OCuVVSTCcsJzxwPuS9v+OBhuS6uuOBruW9ueWJsuOBq+WQiOOBhlVSTOOCkuWFseacieOB',
  'l+OBpuOBj+OBoOOBleOBhOOAgjwvcD4nK2ZpZWxkKCfnrqHnkIbogIXnlKgnLGxpbmtzLmFkbWluKStmaWVsZCgn55m66YCB5ouF5b2T6ICF55SoJyxsaW5r',
  'cy53b3JrZXIpKTsKICBmb3IoY29uc3QgaW5wdXQgb2YgZGlhbG9nLnF1ZXJ5U2VsZWN0b3JBbGwoJ2lucHV0JykpaW5wdXQuYWRkRXZlbnRMaXN0ZW5lcign',
  'Zm9jdXMnLCgpPT5pbnB1dC5zZWxlY3QoKSk7Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4gJzxi',
  'dXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdzLScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFiZWwr',
  'JzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBkYXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBjb25z',
  'dCBiYXNlPXByZWZlcmVuY2VzOwogIGlmKGtleT09PSdtYXBwaW5ncycpcmV0dXJuIGVkaXRNYXBwaW5nKGJhc2UsTnVtYmVyKGJ1dHRvbi5kYXRhc2V0Lmlu',
  'ZGV4KSxhY3Rpb24pOwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1saXN0W2luZGV4',
  'XTsKICBjb25zdCBsYWJlbD17cGxhY2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vjg7zjg6snfVtr',
  'ZXldOwogIGNvbnN0IGZpZWxkPWtleT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0KT0+Y29tbWl0',
  'KGNoYW5nZXMsdGV4dCxiYXNlKTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtdXAnfHxhY3Rpb249PT0nc2V0dGluZ3MtZG93bicpewogICAgY29uc3QgdGFy',
  'Z2V0PWluZGV4KyhhY3Rpb249PT0nc2V0dGluZ3MtdXAnPy0xOjEpOwogICAgaWYodGFyZ2V0PDB8fHRhcmdldD49bGlzdC5sZW5ndGh8fCFlbnRyeSlyZXR1',
  'cm47CiAgICBjb25zdCBzb3J0ZWQ9Wy4uLmxpc3RdOwogICAgW3NvcnRlZFtpbmRleF0sc29ydGVkW3RhcmdldF1dPVtzb3J0ZWRbdGFyZ2V0XSxzb3J0ZWRb',
  'aW5kZXhdXTsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpzb3J0ZWR9LGxhYmVsKyfjga7kuKbjgbPpoIbjgpLlpInmm7QnKTsKICB9CiAgaWYoYWN0aW9u',
  'PT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1ldGhvZDplbnRy',
  'eTsKICAgIGNvbnN0IGNoYW5nZXM9e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMnKWNoYW5nZXMu',
  'cm91dGVzPWJhc2Uucm91dGVzLmZpbHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAgY29uZmlybUFjdGlvbihsYWJlbCsn44KS5YmK6Zmk',
  'JywnPHA+Jytlc2ModGl0bGUpKyc8L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c44Or44O844Or44GL44KJ5aSW44GX44G+44GZ44CC',
  '55m76Yyy5riI44G/44Gu5L6d6aC844Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnBl',
  'cnNpc3QoY2hhbmdlcyxsYWJlbCsn44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJlcGxhY2U9dmFsdWU9PmluZGV4',
  'PDA/Wy4uLmxpc3QsdmFsdWVdOmxpc3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYoa2V5PT09J3JvdXRlcycpewogICAgaWYoIXByZWZl',
  'cmVuY2VzLnBsYWNlcy5sZW5ndGh8fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr55m66YCB5aC05omA44Go55m66YCB',
  '5pa55rOV44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVudHJ5Pz9kZWZhdWx0RmxvdyhwcmVmZXJlbmNlcy5w',
  'bGFjZXNbMF0pOwogICAgY29uc3QgZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3RvcmUnLGVudHJ5Py5zdG9yZSxwcmVmZXJlbmNlcy5w',
  'bGFjZXNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1ldGhvZHNdXSk7CiAgICBzaG93KGVudHJ5Pyfnmbrp',
  'gIHjg6vjg7zjg6vjgpLlpInmm7QnOifnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnLCc8Zm9ybT4nK2ZpZWxkcysnPGxhYmVsPlFS55m76Yyy5ouF5b2TPHNl',
  'bGVjdCBuYW1lPSJxckJ5Ij4nK29wdGlvbnMoT2JqZWN0LmVudHJpZXMocXJSb2xlcyksY3VycmVudC5xckJ5KSsnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+',
  '44K544OG44O844K/44K544Gu6YCy44G/5pa5PHNlbGVjdCBuYW1lPSJwYWNrIj4nK29wdGlvbnMoW1sneWVzJywn5qKx5YyF5b6F44GhIOKGkiDmorHljIXm',
  'uIjjgb8g4oaSIOeZuumAgea4iOOBvyddLFsnbm8nLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOBvyddLFsnc2tpcCcsJ+aiseWMheW+heOBoSDihpIg',
  '55m66YCB5riI44G/77yI55m66YCB6YCa55+l5LiN6KaB77yJJ11dLGN1cnJlbnQuc2tpcE5vdGlmaWNhdGlvbj8nc2tpcCc6Y3VycmVudC5wYWNrPyd5ZXMn',
  'OidubycpKyc8L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3Jt',
  'PicpOwogICAgaGFuZGxlRm9ybShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAg',
  'ICAgaWYobGlzdC5zb21lKChyLGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhvZCkpdGhyb3cg',
  'RXJyb3IoJ+OBk+OBrue1hOOBv+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25zdCByb3V0ZT17',
  'Li4udmFsdWVzLHBhY2s6dmFsdWVzLnBhY2s9PT0neWVzJywuLi4odmFsdWVzLnBhY2s9PT0nc2tpcCc/e3NraXBOb3RpZmljYXRpb246dHJ1ZX06e30pfTsK',
  'ICAgICAgcmV0dXJuIHBlcnNpc3Qoe3JvdXRlczpyZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0ZS5zdG9yZSsn',
  'IMK3ICcrcm91dGUubWV0aG9kKTsKICAgIH0pOwogICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS6L+95YqgJyks',
  'Jzxmb3JtPjxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVuZ3RoPSIxMDAi',
  'PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9y',
  'bShmb3JtPT57CiAgICBjb25zdCB2YWx1ZT1mb3JtLmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5zb21lKCh2LGkp',
  'PT5pIT09aW5kZXgmJnY9PT12YWx1ZSkpdGhyb3cgRXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwog',
  'ICAgY29uc3Qgcm91dGVzPWVudHJ5P2Jhc2Uucm91dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIpOmJhc2Uucm91',
  'dGVzOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFiZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1ZSk7CiAgfSk7',
  'Cn0KZnVuY3Rpb24gZWRpdE1hcHBpbmcoYmFzZSxpbmRleCxhY3Rpb24pewogIGNvbnN0IG1hcHBpbmdzPWJhc2UubWFwcGluZ3M/P1tdLCBlbnRyeT1tYXBw',
  'aW5nc1tpbmRleF07CiAgY29uc3Qgc2F2ZT1uZXh0PT5jb21taXQoe21hcHBpbmdzOm5leHR9LCflr77lv5zooajjgpLmm7TmlrDjgZfjgb7jgZfjgZ8nLHsu',
  'Li5iYXNlLG1hcHBpbmdzfSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0ZScpewogICAgY29uZmlybUFjdGlvbign5a++5b+c44KS5YmK6ZmkJywn',
  'PHA+44GT44Gu5a++5b+c44KS5YmK6Zmk44GX44G+44GZ44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnNhdmUobWFwcGluZ3MuZmlsdGVyKChfLGkpPT5p',
  'IT09aW5kZXgpKSk7CiAgICByZXR1cm47CiAgfQogIGNvbnN0IHJvdXRlcz1iYXNlLnJvdXRlczsKICBpZighcm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign',
  '5YWI44Gr55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgc2hvdygn55m66YCB44Gu5a++5b+c6KGoJywnPGZvcm0+',
  'PGxhYmVsPumAo+aQuuWFgzxzZWxlY3QgbmFtZT0ic291cmNlIj4nK29wdGlvbnMoW1snaW5zdHJ1bWVudCcsJ+alveWZqOOCouODl+ODqiddLFsnYXJ0ZXJ5',
  'JywnQXJ0ZXJ5J11dLGVudHJ5Py5zb3VyY2U/PydpbnN0cnVtZW50JykrJzwvc2VsZWN0PjwvbGFiZWw+Jytmb3JtRmllbGRzKFsKICAgIFsn5YWD44Gu55m6',
  '6YCB5pa55rOVJywnZnJvbU1ldGhvZCcsZW50cnk/LmZyb21NZXRob2RdLFsn5YWD44Gu6YCB5paZ44OR44K/44O844OzJywncGF0dGVybk5hbWUnLGVudHJ5',
  'Py5wYXR0ZXJuTmFtZV1dKSsKICAgICc8bGFiZWw+55m66YCB566h55CG44Gu55m66YCB5aC05omA44O755m66YCB5pa55rOVPHNlbGVjdCBuYW1lPSJyb3V0',
  'ZSIgcmVxdWlyZWQ+JytvcHRpb25zKFtbJycsJ+mBuOaKnuOBl+OBpuOBj+OBoOOBleOBhCddLC4uLnJvdXRlcy5tYXAoKHIsaSk9PltTdHJpbmcoaSksci5z',
  'dG9yZSsnIC8gJytyLm1ldGhvZF0pXSwKICAgICAgU3RyaW5nKHJvdXRlcy5maW5kSW5kZXgocj0+ci5zdG9yZT09PWVudHJ5Py5zdG9yZSYmci5tZXRob2Q9',
  'PT1lbnRyeT8ubWV0aG9kKSkpKyc8L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9i',
  'dXR0b24+PC9mb3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgY29uc3Qge3NvdXJjZSxmcm9tTWV0aG9kLHBhdHRlcm5OYW1lLHJvdXRlfT1PYmpl',
  'Y3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgIGNvbnN0IHtzdG9yZSxtZXRob2R9PXJvdXRlc1tOdW1iZXIocm91dGUpXTsKICAgIGNv',
  'bnN0IHZhbHVlPXtzb3VyY2UsZnJvbU1ldGhvZDpmcm9tTWV0aG9kLnRyaW0oKSxwYXR0ZXJuTmFtZTpwYXR0ZXJuTmFtZS50cmltKCksc3RvcmUsbWV0aG9k',
  'fTsKICAgIHJldHVybiBzYXZlKGVudHJ5P21hcHBpbmdzLm1hcCgobSxpKT0+aT09PWluZGV4P3ZhbHVlOm0pOlsuLi5tYXBwaW5ncyx2YWx1ZV0pOwogIH0p',
  'Owp9CgpmdW5jdGlvbiByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlz',
  'aWJsZUl0ZW1zKCkuZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3Jl',
  'KSYmbm9ybWFsaXplKGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKQogICAgLnNvcnQoKGEsYik9Pk51bWJlcighIWIuc2FtcGxl',
  'KS1OdW1iZXIoISFhLnNhbXBsZSkpOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNyZXN1bHRzJykudGV4dENvbnRlbnQgPSBmb3VuZC5sZW5ndGgrJ+S7',
  'tic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2NhcmRzJykuaW5uZXJIVE1MID0gZm91bmQuc2xpY2UoMCxsaW1pdCkubWFwKGNhcmQpLmpvaW4oJycp',
  'IHx8ICc8cCBjbGFzcz0iZW1wdHkiPuipsuW9k+OBmeOCi+WVhuWTgeOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0',
  'b3IoJyNtb3JlJykuaW5uZXJIVE1MID0gZm91bmQubGVuZ3RoPmxpbWl0ID8gYnRuKCdtb3JlJyxg44KC44Gj44Go6KGo56S677yI5q6L44KKICR7Zm91bmQu',
  'bGVuZ3RoLWxpbWl0feS7tu+8iWApIDogJyc7Cn0KZnVuY3Rpb24gZmxhc2godGV4dCl7CiAgbm90aWNlLnRleHRDb250ZW50PXRleHQ7CiAgY2xlYXJUaW1l',
  'b3V0KG5vdGljZVRpbWVyKTsKICBub3RpY2VUaW1lcj1zZXRUaW1lb3V0KCgpPT5ub3RpY2UudGV4dENvbnRlbnQ9JycsMzMwMCk7Cn0KZnVuY3Rpb24gc2hv',
  'dyh0aXRsZSxib2R5KXsKICBjb25zdCBvcGVuID0gZGlhbG9nLm9wZW47CiAgZGlhbG9nLmlubmVySFRNTD1gPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgyIGlk',
  'PSJkaWFsb2ctdGl0bGUiPiR7dGl0bGV9PC9oMj4ke2J0bignY2xvc2UnLCfplonjgZjjgosnKX08L2Rpdj4ke2JvZHl9PHAgY2xhc3M9ImVycm9yIiByb2xl',
  'PSJhbGVydCI+PC9wPmA7CiAgaWYoIW9wZW4pIGRpYWxvZy5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiBpdGVtSW5mbyhpdGVtKXtyZXR1cm4gYDxwPiR7ZXNj',
  'KGl0ZW0ubmFtZSl9IMK3ICR7ZXNjKGl0ZW0uY29kZSl9PGJyPiR7ZXNjKGl0ZW0uc3RvcmUpfTwvcD5gO30KZnVuY3Rpb24gZm9ybUZpZWxkcyhmaWVsZHMp',
  'e3JldHVybiBmaWVsZHMubWFwKChbbGFiZWwsbmFtZSx2YWx1ZSxjaG9pY2VzXSk9PmA8bGFiZWw+JHtsYWJlbH0ke2Nob2ljZXM/YDxzZWxlY3QgbmFtZT0i',
  'JHtuYW1lfSI+JHtvcHRpb25zKGNob2ljZXMubWFwKHM9PltzLHNdKSx2YWx1ZSl9PC9zZWxlY3Q+YDpgPGlucHV0IG5hbWU9IiR7bmFtZX0iIHZhbHVlPSIk',
  'e2VzYyh2YWx1ZSl9IiBtYXhsZW5ndGg9IiR7bmFtZT09PSdwaG90b1VybCc/MjA0ODoxMDB9IiAke1snY29kZScsJ25hbWUnLCdtZXRob2QnXS5pbmNsdWRl',
  'cyhuYW1lKT8ncmVxdWlyZWQnOicnfT5gfTwvbGFiZWw+YCkuam9pbignJyk7fQpjb25zdCBjb25maWd1cmVkUGxhY2VzPSgpPT5wcmVmZXJlbmNlcy5wbGFj',
  'ZXMuZmlsdGVyKHN0b3JlPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9PT1zdG9yZSkpOwpjb25zdCBjb25maWd1cmVkTWV0',
  'aG9kcz1zdG9yZT0+cHJlZmVyZW5jZXMubWV0aG9kcy5maWx0ZXIobWV0aG9kPT5wcmVmZXJlbmNlcy5yb3V0ZXMuc29tZShyb3V0ZT0+cm91dGUuc3RvcmU9',
  'PT1zdG9yZSYmcm91dGUubWV0aG9kPT09bWV0aG9kKSk7CmZ1bmN0aW9uIGVkaXQoaXRlbSxkcmFmdCxzdWdnZXN0aW9uKXsKICBjb25zdCB4PWl0ZW18fGRy',
  'YWZ0fHx7fTsKICBpZighaXRlbSYmIXByZWZlcmVuY2VzLnJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumAgeODq+ODvOOD',
  'q+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIGNvbnN0IGxvY2F0aW9ucz1bLi4ubmV3IFNldChbLi4uY29uZmlndXJlZFBsYWNlcygpLC4u',
  'LihpdGVtPy5zdG9yZT9baXRlbS5zdG9yZV06W10pXSldOwogIGNvbnN0IHN1Z2dlc3RlZD1zdWdnZXN0aW9uPy5zdG9yZTsKICBzaG93KGl0ZW0/J+eZuumA',
  'geS+nemgvOOCkue3qOmbhic6ZHJhZnQ/J+alveWZqOeuoeeQhuOBi+OCieeZuumAgeS+nemgvOOCkueZu+mMsic6J+eZuumAgeS+nemgvOOCkui/veWKoCcs',
  'YDxmb3JtIGlkPSJlZGl0LWZvcm0iPgogICR7ZHJhZnQ/YDxwPuWHuuiNt+eVquWPtyAke2VzYyhkcmFmdC5zb3VyY2VPcmRlcklkKX0ke2RyYWZ0Lm1ldGhv',
  'ZD8nIMK3IOWFg+OBrueZuumAgeaWueazlSAnK2VzYyhkcmFmdC5tZXRob2QpOicnfTwvcD5gOicnfQogICR7Zm9ybUZpZWxkcyhbWyfllYblk4FJRCcsJ2Nv',
  'ZGUnLHguY29kZV0sWyfllYblk4HlkI0nLCduYW1lJyx4Lm5hbWVdLFsn6LKp5aOy5YWIJywncGxhdGZvcm0nLHgucGxhdGZvcm0/P3BsYXRmb3Jtc1swXSxb',
  'Li4ubmV3IFNldChbLi4ucGxhdGZvcm1zLC4uLih4LnBsYXRmb3JtP1t4LnBsYXRmb3JtXTpbXSldKV1dLFsn55m66YCB5aC05omAJywnc3RvcmUnLGl0ZW0/',
  'LnN0b3JlPz9zdWdnZXN0ZWQsZHJhZnQmJiFzdWdnZXN0ZWQ/WycnLC4uLmxvY2F0aW9uc106bG9jYXRpb25zXSxbJ+eZuumAgeaWueazlScsJ21ldGhvZCcs',
  'eC5tZXRob2QsW11dLFsn6YCB5paZ44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHgucGF0dGVybk5hbWVdLFsn5ZWG5ZOB5YaZ55yf',
  'VVJM77yI5Lu75oSP77yJJywncGhvdG9VcmwnLHgucGhvdG9VcmxdLFsn5L+d566h5aC05omA77yI5Lu75oSP77yJJywnbG9jYXRpb24nLHgubG9jYXRpb25d',
  'XSl9CiAgPHAgaWQ9ImZsb3ctcHJldmlldyIgY2xhc3M9InN1YnRsZSI+PC9wPgogIDxsYWJlbD7nmbrpgIHjg6Hjg6LvvIjku7vmhI/vvIk8dGV4dGFyZWEg',
  'bmFtZT0iaW5zdHJ1Y3Rpb25zIiBtYXhsZW5ndGg9IjEwMDAiIHJvd3M9IjIiPiR7ZXNjKHguaW5zdHJ1Y3Rpb25zKX08L3RleHRhcmVhPjwvbGFiZWw+CiAg',
  'PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgY29uc3QgcGxhY2U9ZGlhbG9n',
  'LnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPXN0b3JlXScpOwogIGNvbnN0IG1ldGhvZD1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9bWV0aG9kXScpOwogIGNv',
  'bnN0IHNlbGVjdGVkRmxvdz0oKT0+aXRlbSYmcGxhY2UudmFsdWU9PT1pdGVtLnN0b3JlJiZtZXRob2QudmFsdWU9PT1pdGVtLm1ldGhvZD9pdGVtLmZsb3c6',
  'cHJlZmVyZW5jZXMucm91dGVzLmZpbmQocj0+ci5zdG9yZT09PXBsYWNlLnZhbHVlJiZyLm1ldGhvZD09PW1ldGhvZC52YWx1ZSk7CiAgY29uc3Qgc2hvd0Zs',
  'b3c9KCk9Pntjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZmxvdy1wcmV2aWV3JykudGV4dENvbnRlbnQ9Zmxvdz8n',
  'UVLvvJonK3FyUm9sZXNbZmxvdy5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChmbG93KTonJzt9OwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNv',
  'bnN0IGNob2ljZXM9Y29uZmlndXJlZE1ldGhvZHMocGxhY2UudmFsdWUpOwogICAgaWYoZHJhZnQmJmNob2ljZXMubGVuZ3RoIT09MSljaG9pY2VzLnVuc2hp',
  'ZnQoJycpOwogICAgaWYoaXRlbSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVlKWNob2ljZXMucHVzaChpdGVtLm1ldGhvZCk7CiAgICBjb25zdCBzZWxlY3Rl',
  'ZD1pdGVtPy5zdG9yZT09PXBsYWNlLnZhbHVlP2l0ZW0ubWV0aG9kOnN1Z2dlc3RlZD09PXBsYWNlLnZhbHVlP3N1Z2dlc3Rpb24/Lm1ldGhvZDp1bmRlZmlu',
  'ZWQ7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoWy4uLm5ldyBTZXQoY2hvaWNlcyldLm1hcCh2PT5bdix2XSksc2VsZWN0ZWQpOwogICAgc2hvd0Zs',
  'b3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIoJ2No',
  'YW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3BsYWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQogIHVw',
  'ZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBGb3Jt',
  'RGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJpbSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVlcy5t',
  'ZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFsdWVzLm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0aHJv',
  'dyBFcnJvcign5ZWG5ZOBSUTjg7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5XjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGZs',
  'b3c9c2VsZWN0ZWRGbG93KCk7CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O844Or',
  '44KS6Kit5a6a44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMuZmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAgaWYo',
  'dmFsdWVzLnBob3RvVXJsJiYhc2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRocm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8gaHR0',
  'cHM6Ly8g44Gn5aeL44KB44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMuc3Rv',
  'cmV8fGl0ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBuZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJvdXRl',
  'P251bGw6aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFsdWVz',
  'LGlkOmNyeXB0by5yYW5kb21VVUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAgICAg',
  'YXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+e2NvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9yZGVy',
  'SWQsbmV4dCk7CiAgICAgICAgYWNjZXB0SXRlbShyZXN1bHQuaXRlbSxyZXN1bHQuZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOCkuih',
  'qOekuuOBl+OBvuOBl+OBnyc6J+alveWZqOeuoeeQhuOBrueZuumAgeS+nemgvOOCkueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAgcGVu',
  'ZGluZ0ltcG9ydD1udWxsOwogICAgICBnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGlmKGl0ZW0pYXdhaXQg',
  'c2F2ZUVkaXQoaXRlbSx2YWx1ZXMpOwogICAgZWxzZSBhd2FpdCBwdXQobmV4dCwn55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRpdCcp',
  'OwogICAgaWYoIWl0ZW0pe2ZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rpb24g',
  'aGFuZGxlRm9ybShoYW5kbGVyKXsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdz',
  'dWJtaXQnLGFzeW5jIGV2ZW50PT57CiAgICBldmVudC5wcmV2ZW50RGVmYXVsdCgpOwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1pdD1m',
  'b3JtLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvblt0eXBlPXN1Ym1pdF0nKTsKICAgIHN1Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0',
  'b3IoJy5lcnJvcicpLnRleHRDb250ZW50PScnOwogICAgdHJ5e2F3YWl0IGhhbmRsZXIoZm9ybSk7fWNhdGNoKGVycm9yKXsKICAgICAgY29uc3QgbWVzc2Fn',
  'ZT1lcnJvci5tZXNzYWdlfHwn5pON5L2c44Gr5aSx5pWX44GX44G+44GX44Gf44CCJzsKICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLnF1ZXJ5U2VsZWN0',
  'b3IoJy5lcnJvcicpLnRleHRDb250ZW50PW1lc3NhZ2U7CiAgICAgIGVsc2UgZmxhc2gobWVzc2FnZSk7CiAgICB9CiAgICBmaW5hbGx5e3N1Ym1pdC5kaXNh',
  'YmxlZD1mYWxzZTt9CiAgfSk7Cn0KZnVuY3Rpb24gY2FsbChtZXRob2QsLi4uYXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9',
  'PnsKICAgIGdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNzSGFuZGxlcihyZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChFcnJv',
  'cihlcnJvci5tZXNzYWdlfHwn6YCa5L+h44Gr5aSx5pWX44GX44G+44GX44Gf44CCJykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5jdGlv',
  'biBkaWRTYXZlKHRleHQpewogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpOwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1bmN0',
  'aW9uIHVwZGF0aW5nKHRhc2spewogIHNhdmluZz10cnVlO3dyaXRlU2VxdWVuY2UrKzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1mYWxz',
  'ZTt9Cn0KY29uc3QgZmllbGRMYWJlbHM9e2NvZGU6J+WVhuWTgUlEJyxuYW1lOifllYblk4HlkI0nLHBsYXRmb3JtOifosqnlo7LlhYgnLHN0b3JlOifnmbrp',
  'gIHloLTmiYAnLG1ldGhvZDon55m66YCB5pa55rOVJywKICBwYXR0ZXJuTmFtZTon6YCB5paZ44OR44K/44O844OzJyxsb2NhdGlvbjon5L+d566h5aC05omA',
  'JyxpbnN0cnVjdGlvbnM6J+eZuumAgeODoeODoicscGhvdG9Vcmw6J+WVhuWTgeWGmeecn1VSTCcscm91dGU6J+eZuumAgeODq+ODvOODq+ODu+OCueODhuOD',
  'vOOCv+OCueODu1FS55S75YOPJywKICBwbGFjZXM6J+eZuumAgeWgtOaJgOS4gOimpycsbWV0aG9kczon55m66YCB5pa55rOV5LiA6KanJyxyb3V0ZXM6J+eZ',
  'uumAgeODq+ODvOODq+S4gOimpycsbWFwcGluZ3M6J+eZuumAgeOBruWvvuW/nOihqCcscXI6J1FS55S75YOPJ307CmZ1bmN0aW9uIGNvbmZsaWN0Q2hvaWNl',
  'cyhmaWVsZHMsbGF0ZXN0LG1pbmUpewogIGNvbnN0IHNlY3Rpb249ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnc2VjdGlvbicpOwogIGNvbnN0IGRlc2NyaWJl',
  'PXZhbHVlPT52YWx1ZT09bnVsbHx8dmFsdWU9PT0nJz8n77yI56m65qyE77yJJzpBcnJheS5pc0FycmF5KHZhbHVlKQogICAgP3ZhbHVlLm1hcChyb3c9PnR5',
  'cGVvZiByb3chPT0nb2JqZWN0Jz9yb3c6cm93LnNvdXJjZT9bcm93LnNvdXJjZSxyb3cuZnJvbU1ldGhvZCxyb3cucGF0dGVybk5hbWUscm93LnN0b3JlLHJv',
  'dy5tZXRob2RdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgLyAnKTpyb3cuc3RvcmUrJyAvICcrcm93Lm1ldGhvZCsnIC8gJytxclJvbGVzW3Jvdy5xckJ5XSsn',
  'IC8gJytmbG93TGFiZWwocm93KSkuam9pbign44CBJykKICAgIDpTdHJpbmcodmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1MPSc8aDM+5Yil44Gu56uv5pyr',
  '44Gn5pu05paw44GV44KM44G+44GX44GfPC9oMz48cD7poIXnm67jgZTjgajjgavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+',
  'JwogICAgK2ZpZWxkcy5tYXAoZmllbGQ9Pic8bGFiZWw+JytmaWVsZExhYmVsc1tmaWVsZF0KICAgICAgKyc8c2VsZWN0PjxvcHRpb24gdmFsdWU9ImxhdGVz',
  'dCI+5pyA5paw44KS5q6L44GZPC9vcHRpb24+PG9wdGlvbiB2YWx1ZT0ibWluZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55SoPC9vcHRpb24+PC9zZWxlY3Q+',
  'PC9sYWJlbD4nCiAgICAgICsoZmllbGQ9PT0ncm91dGUnPyc8cCBjbGFzcz0ic3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vjg7zjg6vjgpLpgannlKjjgZnj',
  'govjgajmorHljIXlvoXjgaHjgavmiLvjgorjgIHnmbvpjLLmuIjjgb9RUuOBr+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4nCiAgICAgICAgOmZpZWxkPT09',
  'J3FyJz8nPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw44GuUVLnlLvlg4/jgajjgIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7jganjgaHjgonjgpLmrovjgZnj',
  'gYvpgbjmip7jgZfjgb7jgZnjgII8L3A+JwogICAgICAgIDonPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVzY3JpYmUobGF0ZXN0W2ZpZWxk',
  'XSkpKyc8YnI+6Ieq5YiG77yaJytlc2MoZGVzY3JpYmUobWluZVtmaWVsZF0pKSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8YnV0dG9uIGNsYXNzPSJwcmlt',
  'YXJ5IiB0eXBlPSJidXR0b24iPumBuOaKnuOCkumBqeeUqDwvYnV0dG9uPic7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLmJlZm9yZShzZWN0',
  'aW9uKTsKICBzZWN0aW9uLnF1ZXJ5U2VsZWN0b3IoJ3NlbGVjdCcpLmZvY3VzKCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJlc29sdmU9PnsKICAgIGNvbnN0',
  'IGRpc21pc3NlZD0oKT0+e3NlY3Rpb24ucmVtb3ZlKCk7cmVzb2x2ZShudWxsKTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNt',
  'aXNzZWQse29uY2U6dHJ1ZX0pOwogICAgc2VjdGlvbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAgICAgIGNvbnN0IGNob2ljZXM9',
  'T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5zZWN0aW9uLnF1ZXJ5U2VsZWN0b3JBbGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxpbmRleCk9PltmaWVsZHNbaW5k',
  'ZXhdLHNlbGVjdC52YWx1ZV0pKTsKICAgICAgZGlhbG9nLnJlbW92ZUV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQpOwogICAgICBzZWN0aW9uLnJl',
  'bW92ZSgpOwogICAgICByZXNvbHZlKGNob2ljZXMpOwogICAgfTsKICB9KTsKfQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNlLHZhbHVlcyk9Pk9iamVjdC5m',
  'cm9tRW50cmllcyhPYmplY3QuZW50cmllcyh2YWx1ZXMpLmZpbHRlcigoW2ZpZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5KGJhc2VbZmllbGRdPz8nJykh',
  'PT1KU09OLnN0cmluZ2lmeSh2YWx1ZT8/JycpKSk7CmFzeW5jIGZ1bmN0aW9uIGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7CiAgY29uc3QgcGF0Y2g9Y2hh',
  'bmdlZEZpZWxkcyhiYXNlLGNoYW5nZXMpOwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2JqZWN0LmZyb21FbnRyaWVzKE9i',
  'amVjdC5rZXlzKHBhdGNoKS5tYXAoZmllbGQ9PltmaWVsZCxiYXNlW2ZpZWxkXV0pKTsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1h',
  'd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScsc2V0dGluZ3NWZXJzaW9uLHBhdGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewog',
  'ICAgICAgIHNldHRpbmdzVmVyc2lvbj1yZXNwb25zZS52ZXJzaW9uOwogICAgICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJlbmNlcywuLi5yZXNwb25zZS5z',
  'ZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygpLHRleHR9LC4uLnByZWZlcmVuY2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUoT2JqZWN0LmtleXMocGF0Y2gp',
  'Lmxlbmd0aD90ZXh0OifmnIDmlrDjga7oqK3lrprjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgaWYoIWRp',
  'YWxvZy5vcGVuKXNob3coJ+ioreWumuOBruertuWQiOOCkuino+axuicsJycpOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhy',
  'ZXNwb25zZS5jb25mbGljdHMscmVzcG9uc2Uuc2V0dGluZ3MscGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVs',
  'ZCBvZiByZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRlIHBhdGNoW2ZpZWxkXTsKICAgICAg',
  'ICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLnNldHRpbmdzW2ZpZWxkXTsKICAgICAgfQogICAgfQogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNhdmVFZGl0KGl0',
  'ZW0sdmFsdWVzKXsKICBjb25zdCB7ZmxvdywuLi5lZGl0YWJsZX09dmFsdWVzOwogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoaXRlbSxlZGl0YWJsZSk7',
  'CiAgbGV0IGJlZm9yZT17Li4uaXRlbX07CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNl',
  'PWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQscGF0Y2h9LCdlZGl0JyxiZWZvcmUpOwogICAgICBpZighcmVzcG9u',
  'c2UuY29uZmxpY3RzKXsKICAgICAgICBhY2NlcHRJdGVtKHJlc3BvbnNlLE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/J+eZuumAgeS+nemgvOOCkuabtOaW',
  'sOOBl+OBvuOBl+OBnyc6J+acgOaWsOOBruWGheWuueOCkuS/neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBjb25z',
  'dCBmaWVsZHM9cmVzcG9uc2UuY29uZmxpY3RzLmluY2x1ZGVzKCdyb3V0ZScpP3Jlc3BvbnNlLmNvbmZsaWN0cy5maWx0ZXIoZmllbGQ9PmZpZWxkIT09J3N0',
  'b3JlJyYmZmllbGQhPT0nbWV0aG9kJyk6cmVzcG9uc2UuY29uZmxpY3RzOwogICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhmaWVs',
  'ZHMscmVzcG9uc2UuaXRlbSxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIGZpZWxkcyl7CiAgICAg',
  'ICAgaWYoZmllbGQ9PT0ncm91dGUnKXsKICAgICAgICAgIGlmKGNob2ljZXMucm91dGU9PT0nbGF0ZXN0Jyl7ZGVsZXRlIHBhdGNoLnN0b3JlO2RlbGV0ZSBw',
  'YXRjaC5tZXRob2Q7fQogICAgICAgICAgZWxzZSB7cGF0Y2guc3RvcmU9ZWRpdGFibGUuc3RvcmU7cGF0Y2gubWV0aG9kPWVkaXRhYmxlLm1ldGhvZDt9CiAg',
  'ICAgICAgICBmb3IoY29uc3QgbmFtZSBvZiBbJ3N0b3JlJywnbWV0aG9kJywnc3RhdGUnLCdzdGF0ZVJldmlzaW9uJywncXJSZXZpc2lvbiddKWJlZm9yZVtu',
  'YW1lXT1yZXNwb25zZS5pdGVtW25hbWVdOwogICAgICAgIH1lbHNlewogICAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0',
  'Y2hbZmllbGRdOwogICAgICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5pdGVtW2ZpZWxkXTsKICAgICAgICB9CiAgICAgIH0KICAgIH0KICB9KTsKfQpm',
  'dW5jdGlvbiBhY2NlcHRJdGVtKGl0ZW0sdGV4dCl7CiAgaXRlbXM9W2l0ZW0sLi4uaXRlbXMuZmlsdGVyKGk9PmkuaWQhPT1pdGVtLmlkKV0uc29ydCgoYSxi',
  'KT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgZGlkU2F2ZSh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiBwdXQoaXRlbSx0ZXh0LG9wZXJhdGlvbj0ndHJhbnNp',
  'dGlvbicsYmVmb3JlKXsKICBpZihvcGVyYXRpb249PT0ndHJhbnNpdGlvbid8fG9wZXJhdGlvbj09PSd1bmRvJyl7CiAgICB0cnl7CiAgICAgIGF3YWl0IHVw',
  'ZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgICBjb25zdCBzYXZlZD1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHN0',
  'YXRlOml0ZW0uc3RhdGV9LG9wZXJhdGlvbixiZWZvcmUsYXNXb3JrZXIoKSk7CiAgICAgICAgaWYoIWZpbHRlcnNbZmlsdGVyXVsxXShzYXZlZCkpZmlsdGVy',
  'PXJvbGU9PT0nYWRtaW4nPydhbGwnOnNhdmVkLnN0YXRlPT09J3dhaXRpbmcnPydvcGVuJzpzYXZlZC5zdGF0ZTsKICAgICAgICBhY2NlcHRJdGVtKHNhdmVk',
  'LHRleHQpOwogICAgICB9KTsKICAgIH1jYXRjaChlcnJvcil7CiAgICAgIGlmKGVycm9yLm1lc3NhZ2UuaW5jbHVkZXMoJ+aTjeS9nOOBl+ebtOOBl+OBpuOB',
  'j+OBoOOBleOBhCcpKXsKICAgICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICAgICAgICBhd2FpdCBzeW5jKHRydWUpOwogICAgICB9CiAg',
  'ICAgIHRocm93IGVycm9yOwogICAgfQogIH1lbHNlIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUn',
  'LGl0ZW0udmVyc2lvbj8/MCxpdGVtLG9wZXJhdGlvbiksdGV4dCkpOwp9CmZ1bmN0aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRsZT1yb2xlPT09',
  'J2FkbWluJz8n55m66YCB5L6d6aC8Jzon55m66YCB5a6M5LqGJzsKICBjb25zdCB0ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSxpdGVtLnN0',
  'b3JlKycgwrcgJytpdGVtLm1ldGhvZCwn55m66YCB566h55CG44Gn56K66KqN77yaJywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5',
  'Y2J6VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9pbignXG4nKTsK',
  'ICBjb25zdCBsaW5rPSdodHRwczovL2xpbmUubWUvUi9zaGFyZT90ZXh0PScrZW5jb2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJTkXjgaflhbHm',
  'nIknLCc8cD5MSU5F44Gn6YCB5L+h5YWI44KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8dGV4dGFyZWEg',
  'cm93cz0iNiIgcmVhZG9ubHk+Jytlc2ModGV4dCkrJzwvdGV4dGFyZWE+PC9sYWJlbD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0ic2hhcmUtbGlu',
  'ayIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciIgaHJlZj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwvYT4nK2J0bign',
  'Y29weS1saW5lJywn5paH56ug44KS44Kz44OU44O8JykrJzwvZGl2PicpOwogIGNvbnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0ZXh0YXJlYScp',
  'OwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1hY3Rpb249Y29weS1saW5lXScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYygpPT57CiAg',
  'ICBmaWVsZC5mb2N1cygpO2ZpZWxkLnNlbGVjdCgpOwogICAgdHJ5e2lmKCFkb2N1bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5hdmlnYXRvci5j',
  'bGlwYm9hcmQud3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfmlofnq6DjgpLjgrPjg5Tjg7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFsb2cucXVlcnlT',
  'ZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9J+mBuOaKnuOBleOCjOOBn+aWh+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOBp+OCs+ODlOOD',
  'vOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIH0pOwp9CmZ1bmN0aW9uIGNvbmZpcm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVyKXsKICBzaG93',
  'KHRpdGxlLGA8Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9idXR0b24+PC9m',
  'b3JtPmApOwogIGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0KZnVuY3Rpb24gdXBsb2FkKGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0nd29ya2VyJz8n',
  '566h55CG6ICF44Gr5rih44GZUVLjgpLnmbvpjLInOifnmbrpgIHmi4XlvZPogIXjgavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8oaXRlbSl9PGZv',
  'cm0+PGxhYmVsPlFS55S75YOP77yIUE5H77yPSlBFR++8j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9ImltYWdlIiBhY2Nl',
  'cHQ9ImltYWdlL3BuZyxpbWFnZS9qcGVnLGltYWdlL3dlYnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0',
  'Ij7nlLvlg4/jgpLkv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBmaWxlPWZvcm0u',
  'ZWxlbWVudHMuaW1hZ2UuZmlsZXNbMF07CiAgICBpZighZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhm',
  'aWxlLnR5cGUpfHxmaWxlLnNpemU+NTAwMDAwMCkgdGhyb3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OCkumBuOOCk+OB',
  'p+OBj+OBoOOBleOBhOOAgicpOwogICAgdHJ5e2NvbnN0IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xvc2UoKTt9CiAg',
  'ICBjYXRjaHt0aHJvdyBFcnJvcign55S75YOP44KS6ZaL44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn44GP44Gg44GV',
  '44GE44CCJyk7fQogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJlc29sdmUscmVq',
  'ZWN0KT0+ewogICAgICAgIGNvbnN0IHJlYWRlcj1uZXcgRmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUoU3RyaW5nKHJl',
  'YWRlci5yZXN1bHQpLnNwbGl0KCcsJylbMV0pOwogICAgICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiqreOBv+i+vOOC',
  'geOBvuOBm+OCk+OBp+OBl+OBn+OAgicpKTsKICAgICAgICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGxldCBiZWZvcmU9',
  'aXRlbTsKICAgICAgd2hpbGUodHJ1ZSl7CiAgICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0udmVyc2lvbixm',
  'aWxlLnR5cGUsYmFzZTY0LGJlZm9yZSxhc1dvcmtlcigpKTsKICAgICAgICBpZighcmVzdWx0LmNvbmZsaWN0cyl7YWNjZXB0SXRlbShyZXN1bHQsJ1FS55S7',
  '5YOP44KS5L+d5a2Y44GX44G+44GX44GfJyk7cmV0dXJuO30KICAgICAgICBjb25zdCBjaG9pY2VzPWF3YWl0IGNvbmZsaWN0Q2hvaWNlcyhbJ3FyJ10scmVz',
  'dWx0Lml0ZW0se30pOwogICAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgICBpZihjaG9pY2VzLnFyPT09J2xhdGVzdCcpe2FjY2VwdEl0ZW0ocmVz',
  'dWx0Lml0ZW0sJ+acgOaWsOOBrlFS55S75YOP44KS5L+d5oyB44GX44G+44GX44GfJyk7cmV0dXJuO30KICAgICAgICBiZWZvcmU9ey4uLmJlZm9yZSxxclJl',
  'dmlzaW9uOnJlc3VsdC5pdGVtLnFyUmV2aXNpb259OwogICAgICB9CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBpbWFnZShpdGVtKXsKICBzaG93',
  'KCfnmbrpgIHnlKhRUuOCs+ODvOODiScsaXRlbUluZm8oaXRlbSkrJzxwIHJvbGU9InN0YXR1cyI+55S75YOP44KS6Kqt44G/6L6844G/5Lit4oCmPC9wPicp',
  'OwogIGNvbnN0IGhlYWRpbmc9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2ctdGl0bGUnKTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2Fs',
  'bCgncXJSZWFkJyxpdGVtLmlkKTsKICAgIGlmKCFkaWFsb2cub3Blbnx8IWhlYWRpbmcuaXNDb25uZWN0ZWQpcmV0dXJuOwogICAgaWYoIVsnaW1hZ2UvcG5n',
  'JywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhyZXN1bHQubWltZSkpdGhyb3cgRXJyb3IoJ+eUu+WDj+W9ouW8j+OBjOato+OBl+OBj+OB',
  'guOCiuOBvuOBm+OCk+OAgicpOwogICAgY29uc3QgaW1nPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2ltZycpOwogICAgaW1nLmFsdD0n55m66YCB55SoUVLj',
  'grPjg7zjg4knOwogICAgaW1nLnNyYz0nZGF0YTonK3Jlc3VsdC5taW1lKyc7YmFzZTY0LCcrcmVzdWx0LmJhc2U2NDsKICAgIGRpYWxvZy5xdWVyeVNlbGVj',
  'dG9yKCdbcm9sZT1zdGF0dXNdJykucmVwbGFjZVdpdGgoaW1nKTsKICB9Y2F0Y2goZXJyb3IpewogICAgaWYoaGVhZGluZy5pc0Nvbm5lY3RlZCl7ZGlhbG9n',
  'LnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS50ZXh0Q29udGVudD0nJztkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9',
  'ZXJyb3IubWVzc2FnZTt9CiAgfQp9CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PntpZihldmVudC50YXJnZXQuY2xvc2VzdCgnW2Rh',
  'dGEtYWN0aW9uPWNsb3NlXScpJiYhc2F2aW5nKWRpYWxvZy5jbG9zZSgpO30pOwpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2FuY2VsJyxldmVudD0+e2lm',
  'KHNhdmluZylldmVudC5wcmV2ZW50RGVmYXVsdCgpO30pOwpjb25zdCB0cmFuc2l0aW9ucz17CiAgcGFjazpbJ3BhY2tlZCcsJ+aiseWMheWujOS6hicsJ+ai',
  'seWMheWujOS6huOBq+OBmeOCiyddLAogIHNoaXA6Wydkb25lJywn55m66YCB5a6M5LqG44Gu56K66KqNJywn55m66YCB5a6M5LqG44Gr44GZ44KLJ10sCiAg',
  'bm90aWZ5Olsnbm90aWZpZWQnLCfnmbrpgIHpgJrnn6Xjga7norroqo0nLCfpgJrnn6XmuIjjgb/jgavjgZnjgosnXSwKICBjYW5jZWw6WydjYW5jZWxsZWQn',
  'LCfnmbrpgIHkvp3poLzjga7jgq3jg6Pjg7Pjgrvjg6snLCfjgq3jg6Pjg7Pjgrvjg6vjgZnjgosnXQp9Owphc3luYyBmdW5jdGlvbiBhY3Rpb24oZXZlbnQp',
  'ewogIGNvbnN0IGJ1dHRvbj1ldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uXScpOwogIGlmKCFidXR0b258fHNhdmluZylyZXR1cm47CiAgY29u',
  'c3QgbmFtZT1idXR0b24uZGF0YXNldC5hY3Rpb247CiAgY29uc3QgaXRlbT1pdGVtcy5maW5kKGk9PmkuaWQ9PT1idXR0b24uY2xvc2VzdCgnW2RhdGEtaWRd',
  'Jyk/LmRhdGFzZXQuaWQpOwogIGlmKG5hbWU9PT0nc3RhdCcpe2ZpbHRlcj1idXR0b24uZGF0YXNldC5maWx0ZXI7bGltaXQ9MjQ7cmVuZGVyKCk7YXBwLnF1',
  'ZXJ5U2VsZWN0b3IoYFtkYXRhLWZpbHRlcj0iJHtmaWx0ZXJ9Il1gKS5mb2N1cygpO3JldHVybjt9CiAgaWYobmFtZT09PSdtb3JlJyl7bGltaXQrPTI0O3Jl',
  'bmRlckNhcmRzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3BsYWNlJyl7CiAgICBzdG9yZUZpbHRlcj1idXR0b24uZGF0YXNldC5wbGFjZTtsaW1pdD0yNDsK',
  'ICAgIGZvcihjb25zdCBjaG9pY2Ugb2YgYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJ1tkYXRhLWFjdGlvbj1wbGFjZV0nKSljaG9pY2Uuc2V0QXR0cmlidXRlKCdh',
  'cmlhLXByZXNzZWQnLFN0cmluZyhjaG9pY2U9PT1idXR0b24pKTsKICAgIHJlbmRlckNhcmRzKCk7cmV0dXJuOwogIH0KICBpZihuYW1lLnN0YXJ0c1dpdGgo',
  'J3NldHRpbmdzLScpKXthd2FpdCB1cGRhdGVTZXR0aW5nKGJ1dHRvbik7cmV0dXJuO30KICBpZihuYW1lPT09J2FjY2Vzcy1saW5rcycpe2F3YWl0IHNob3dB',
  'Y2Nlc3NMaW5rcygpO3JldHVybjt9CiAgaWYobmFtZT09PSdzYW1wbGUtYWRkJyl7YXdhaXQgdXBkYXRlU2FtcGxlRGF0YSgnYWRkJyk7cmV0dXJuO30KICBp',
  'ZihuYW1lPT09J3NhbXBsZS1kZWxldGUnKXsKICAgIGNvbmZpcm1BY3Rpb24oJ+OCteODs+ODl+ODq+OCkuWJiumZpCcsJzxwPuOCteODs+ODl+ODq+OBruS+',
  'nemgvOOBqOWxpeattOOCkuWJiumZpOOBl+OBvuOBmeOAgjwvcD4nLCfjgrXjg7Pjg5fjg6vjgpLliYrpmaTjgZnjgosnLCgpPT51cGRhdGVTYW1wbGVEYXRh',
  'KCdkZWxldGUnKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRpdCgpO3JldHVybjt9CiAgaWYoIWl0ZW0pcmV0dXJuOwogIGlmKG5h',
  'bWU9PT0nZWRpdCcpe2VkaXQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3FyJyl7aW1hZ2UoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J2xpbmUn',
  'KXtzaGFyZUxpbmUoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVy',
  'bjt9CiAgaWYobmFtZT09PSd1bmRvJyl7CiAgICBjb25zdCBwcmV2aW91cz11bmRvVGFyZ2V0KGl0ZW0pOwogICAgaWYocHJldmlvdXMpY29uZmlybUFjdGlv',
  'bign54q25oWL44KS5oi744GZJyxgJHtpdGVtSW5mbyhpdGVtKX08cD7jgIwke3N0YXRlc1twcmV2aW91c11944CN44Gr5oi744GX44G+44GZ44CCPC9wPmAs',
  'J+eKtuaFi+OCkuaIu+OBmScsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpwcmV2aW91c30sJ+eKtuaFi+OCkuaIu+OBl+OBvuOBl+OBnycsJ3VuZG8nLGl0ZW0p',
  'KTsKICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdzaGlwJyYmbmVlZHNRcihpdGVtKSl7Zmxhc2goJ+WFiOOBqycrcXJSb2xlc1tpdGVtLmZsb3cucXJC',
  'eV0rJ+OBjFFS55S75YOP44KS55m76Yyy44GX44Gm44GP44Gg44GV44GEJyk7cmV0dXJuO30KICBjb25zdCBbbmV4dCx0aXRsZSxsYWJlbF09dHJhbnNpdGlv',
  'bnNbbmFtZV07CiAgaWYobmFtZT09PSdwYWNrJyl7YXdhaXQgcHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LCfmorHljIXmuIjjgb/jgavjgZfjgb7jgZfjgZ8n',
  'LCd0cmFuc2l0aW9uJyxpdGVtKTtyZXR1cm47fQogIGNvbnN0IHByb21wdD1uYW1lPT09J25vdGlmeSc/J+iyqeWjsuOCteOCpOODiOOBp+eZuumAgemAmuef',
  'peOCkumAgeS/oea4iOOBv+OBp+OBmeOBi++8nyc6bmFtZT09PSdzaGlwJz8ocG9zdChpdGVtKT8n44GT44Gu5ZWG5ZOB44KS44Od44K544OI44Gr5oqV5Ye9',
  '44GX44G+44GX44Gf44GL77yfJzon44GT44Gu5ZWG5ZOB44Gu55m66YCB44Gv5a6M5LqG44GX44G+44GX44Gf44GL77yfJyk6J+OBk+OBrueZuumAgeS+nemg',
  'vOOCkuOCreODo+ODs+OCu+ODq+OBl+OBvuOBmeOBi++8nyc7CiAgY29uZmlybUFjdGlvbih0aXRsZSxgJHtpdGVtSW5mbyhpdGVtKX08cD4ke3Byb21wdH08',
  'L3A+YCxsYWJlbCwoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LGAke3N0YXRlc1tuZXh0XX3jgavjgZfjgb7jgZfjgZ9gLCd0cmFuc2l0aW9uJyxpdGVt',
  'KSk7Cn0KY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxsJyk7CmNvbnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVlcnlTZWxlY3Rv',
  'cignI3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7CiAgaXRlbXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRl',
  'ZC1hLmNyZWF0ZWQpOwogIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVs',
  'dFJvdXRlcygpLC4uLnJlc3VsdC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZz8/W119Owp9CmFzeW5jIGZ1bmN0aW9uIHN5bmMobWFudWFsPWZhbHNlKXsKICBp',
  'ZighYWNjb3VudHx8c2F2aW5nfHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGNvbnN0IHNlcXVlbmNlPXdyaXRlU2VxdWVuY2Us',
  'IGFjdGl2ZUtleT1rZXk7CiAgcmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsK',
  'ICAgIGlmKGFjY291bnQmJmFjdGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0ZVNlcXVlbmNlJiYhc2F2aW5nJiYhZGlhbG9nLm9wZW4pewogICAgICBy',
  'ZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1K',
  'U09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0ocmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3Ry',
  'aW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQubG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChy',
  'ZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBk',
  'YXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChE',
  'YXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT',
  '44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFu',
  'dWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNpZ25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdOwog',
  'IHNlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7CiAgdHJ5e2xvY2FsU3RvcmFnZS5yZW1vdmVJdGVtKExPR0lOX1NUT1JBR0UpO31j',
  'YXRjaChlcnJvcil7fQogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5oaWRkZW49dHJ1ZTsKICBk',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZTsKICB0',
  'cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50O2ZpbHRlcj0n',
  'YWxsJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0OwogICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25TdG9yYWdlLnNl',
  'dEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpOwogICAgdHJ5e2xvY2FsU3RvcmFnZS5zZXRJdGVtKExPR0lOX1NUT1JBR0Usa2V5KTt9Y2F0Y2goZXJyb3Ipe30K',
  'ICAgIHNoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7CiAgICBzeW5jU3RhdHVzLnRleHRDb250',
  'ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogICAgb3BlbkltcG9ydCgpOwogICAgcmV0dXJuIHRydWU7CiAg',
  'fWNhdGNoKGVycm9yKXsKICAgIHNpZ25PdXQoKTsKICAgIHJldHVybiBmYWxzZTsKICB9Cn0KZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFk',
  'ZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcpe2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO3NpZ25PdXQo',
  'KTt9fSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT5zeW5jKHRydWUpKTsKcm9sZXMuZm9y',
  'RWFjaChuYW1lPT5kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnsKICBpZihhY2NvdW50IT09',
  'J2FkbWluJ3x8cm9sZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9sZT1uYW1lO2ZpbHRlcj0nYWxsJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1p',
  'dD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+YWN0',
  'aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2',
  'ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRFdmVu',
  'dExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTtsaW1p',
  'dD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7CiAg',
  'aWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0YT1h',
  'd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicm',
  'JiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAg',
  'ZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3BheWxv',
  'YWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51bGw7CiAgY29u',
  'c3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Y29uZmln',
  'dXJlZFBsYWNlcygpOwogIGNvbnN0IHJvdXRlcz1vcHRpb25zKFtbJycsJ+eZuumAgeWgtOaJgOOCkumBuOaKniddLC4uLnJvdXRlU3RvcmVzLm1hcCh2PT5b',
  'dix2XSldLHN1Z2dlc3Rpb24/LnN0b3JlPz8nJyk7CiAgY29uc3QgZ2V0RGVmYXVsdD0obnVtYmVyLGluZGV4KT0+YXNzaWdubWVudD8uW251bWJlci0xXT8u',
  'W2luZGV4XT8/MDsKICBjb25zdCBwYXJjZWxGaWVsZHM9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLGluZGV4KT0+ewogICAg',
  'Y29uc3QgbnVtYmVyPWluZGV4KzEsIHJlY29yZD1zYXZlZC5nZXQobnVtYmVyKTsKICAgIGNvbnN0IHF1YW50aXRpZXM9cGF5bG9hZC5pdGVtcy5tYXAoKGl0',
  'ZW0saSk9PnsKICAgICAgY29uc3QgdmFsdWU9Z2V0RGVmYXVsdChudW1iZXIsaSksIGxhYmVsPWVzYyhpdGVtLmxhYmVsKyfvvIjlhagnK2l0ZW0ucXVhbnRp',
  'dHkrJ++8iScpOwogICAgICBpZighaXNNYW51YWwmJiF2YWx1ZSlyZXR1cm4gJyc7CiAgICAgIHJldHVybiBpc01hbnVhbD8nPGxhYmVsPicrbGFiZWwrJzxp',
  'bnB1dCBuYW1lPSJxLScrbnVtYmVyKyctJytpKyciIHR5cGU9Im51bWJlciIgbWluPSIwIiBtYXg9IicraXRlbS5xdWFudGl0eSsnIiBzdGVwPSIxIiB2YWx1',
  'ZT0iJyt2YWx1ZSsnIiByZXF1aXJlZD48L2xhYmVsPicKICAgICAgICA6JzxsaT4nK2xhYmVsKycgw5cgJyt2YWx1ZSsnPC9saT4nOwogICAgfSkuam9pbign',
  'Jyk7CiAgICBjb25zdCBzdGF0dXM9cmVjb3JkPyc8cD7nmbvpjLLmuIjjgb8gwrcgJytlc2Moc3RhdGVzW3JlY29yZC5zdGF0ZV0/P3JlY29yZC5zdGF0ZSkr',
  'JzwvcD4nOic8bGFiZWwgY2xhc3M9ImNoZWNrIj48aW5wdXQgdHlwZT0iY2hlY2tib3giIG5hbWU9InBhcmNlbCIgdmFsdWU9IicrbnVtYmVyKyciIGNoZWNr',
  'ZWQ+44GT44Gu6I2354mp44KS55m76YyyPC9sYWJlbD4nOwogICAgcmV0dXJuICc8ZmllbGRzZXQ+PGxlZ2VuZD7ojbfniakgJytudW1iZXIrJyDCtyAnK2Vz',
  'YyhwYXlsb2FkLnBhcmNlbEdyb3VwSWQrJzonK251bWJlcikrJzwvbGVnZW5kPicrc3RhdHVzKwogICAgICAoY2hhbmdlZD8nJzppc01hbnVhbD9xdWFudGl0',
  'aWVzOic8dWw+JytxdWFudGl0aWVzKyc8L3VsPicpKwogICAgICAoIWNoYW5nZWQmJiFyZWNvcmQ/JzxsYWJlbD7ku6PooajlhpnnnJ88c2VsZWN0IG5hbWU9',
  'InBob3RvLScrbnVtYmVyKyciPjwvc2VsZWN0PjwvbGFiZWw+JzonJykrJzwvZmllbGRzZXQ+JzsKICB9KS5qb2luKCcnKTsKICBjb25zdCByb3V0ZUZpZWxk',
  'cz0nPGxhYmVsPueZuumAgeWgtOaJgDxzZWxlY3QgbmFtZT0icm91dGUtc3RvcmUiIHJlcXVpcmVkPicrcm91dGVzKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJl',
  'bD7nmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlLW1ldGhvZCIgcmVxdWlyZWQ+PC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoW1sn6YCB5paZ',
  '44OR44K/44O844Oz77yI5Lu75oSP77yJJywncGF0dGVybk5hbWUnLHBheWxvYWQucGF0dGVybk5hbWVdXSk7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8fGV4',
  'aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+',
  '6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJuaW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0ZXJ5',
  '44Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB5q6L',
  '44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29uc3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxlbmd0',
  'aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9wPic6',
  'Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye66I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3JkZXJJ',
  'ZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeeOBrueZuumAgeaDheWgse+8micrZXNjKFtwYXls',
  'b2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbignIMK3ICcpKSsnPC9wPicrd2FybmluZythbGxTYXZlZCsnPGZv',
  'cm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3Rv',
  'cignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAgY29u',
  'c3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0ZW1z',
  'Lm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFsdWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewog',
  'ICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFjZS52YWx1ZSkubWFwKHZhbHVlPT5bdmFsdWUsdmFsdWVdKTsKICAgIG1ldGhvZC5pbm5l',
  'ckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2VzXSxwbGFjZS52YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3JlP3N1',
  'Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9kLnZhbHVlPWNob2ljZXNbMF1bMF07CiAgfTsKICBjb25zdCB1',
  'cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3JpZC5mb3JFYWNoKChyb3csaW5kZXgpPT57CiAgICAgIGNvbnN0',
  'IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFzZWxlY3QpcmV0dXJuOwogICAgICBjb25zdCBwaG90b3M9Wy4u',
  'Lm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRlbS5waG90b1VybD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5sYWJl',
  'bF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJsPT09c2VsZWN0LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhvdG9z',
  'WzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ55yf44Gq44GXJ10sLi4ucGhvdG9zXSxjaG9zZW4pOwogICAg',
  'fSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQn',
  'LGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRlUGhvdG9zKCk7fSk7CiAgdXBkYXRlTWV0aG9kcygpO3VwZGF0',
  'ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVtYmVycz1bLi4ubmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdldEFs',
  'bCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+',
  'Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IHJlc3Vs',
  'dD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50OnF1YW50aXRpZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxtZXRo',
  'b2Q6bWV0aG9kLnZhbHVlLHBhdHRlcm5OYW1lOmN1cnJlbnQuZWxlbWVudHMucGF0dGVybk5hbWUudmFsdWUudHJpbSgpLHBob3Rvc30pOwogICAgICBjb25z',
  'dCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVkLC4u',
  'Lml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgZmls',
  'dGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ544Gu',
  '55m66YCB5L6d6aC844KSJytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mMsua4',
  'iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRlci5leGlzdGlu',
  'Zy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30s',
  'IHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gb3Blbklt',
  'cG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBpZihw',
  'ZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9CiAgY29uc3Qg',
  'ZHJhZnQ9cGVuZGluZ0ltcG9ydDsKICBpZihkcmFmdC5sb2FkaW5nKXJldHVybjsKICBkcmFmdC5sb2FkaW5nPXRydWU7CiAgdHJ5ewogICAgY29uc3Qgc3Vn',
  'Z2VzdGlvbj1hd2FpdCBjYWxsKCdpbnN0cnVtZW50Um91dGUnLHtzdG9yZTpkcmFmdC5zdG9yZSxtZXRob2Q6ZHJhZnQubWV0aG9kLHBhdHRlcm5OYW1lOmRy',
  'YWZ0LnBhdHRlcm5OYW1lfSk7CiAgICBpZihwZW5kaW5nSW1wb3J0PT09ZHJhZnQmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxv',
  'Zy5vcGVuKWVkaXQobnVsbCxkcmFmdCxzdWdnZXN0aW9uKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2RyYWZ0',
  'LmxvYWRpbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlYWRJbXBvcnQodmFsdWUpewogIGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRlcnk9JykpewogICAgY29u',
  'c3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPm',
  'kLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9u',
  'ZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShk',
  'YXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBv',
  'cGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIIn',
  'KTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRy',
  'eXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBp',
  'ZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5h',
  'bWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBjb25zdCBoaW50PXZhbHVl',
  'PT50eXBlb2YgdmFsdWU9PT0nc3RyaW5nJz92YWx1ZS50cmltKCkuc2xpY2UoMCwxMDApOicnOwogICAgcGVuZGluZ0ltcG9ydD17c291cmNlT3JkZXJJZDpk',
  'YXRhLnNvdXJjZU9yZGVySWQsY29kZTpkYXRhLmNvZGUsbmFtZTpkYXRhLm5hbWUscGxhdGZvcm06ZGF0YS5wbGF0Zm9ybSwKICAgICAgc3RvcmU6aGludChk',
  'YXRhLnN0b3JlKSxtZXRob2Q6aGludChkYXRhLm1ldGhvZCkscGF0dGVybk5hbWU6aGludChkYXRhLnBhdHRlcm5OYW1lKSxwaG90b1VybDpzYWZlVXJsKGRh',
  'dGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzj',
  'gpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRpb24oYXN5bmMgKHtoYXNofSk9PnsK',
  'ICBpZihoYXNoPy5zdGFydHNXaXRoKCdhY2Nlc3M9JykpewogICAgY29uc3QgdG9rZW49aGFzaC5zbGljZSgnYWNjZXNzPScubGVuZ3RoKTsKICAgIGlmKCEv',
  'XlthLXowLTldezQwfSQvLnRlc3QodG9rZW4pfHwhYXdhaXQgc2lnbkluKHRva2VuKSlmbGFzaCgn44Ki44Kv44K744K5VVJM44GM54Sh5Yq544Gn44GZ44CC',
  'Jyk7CiAgICByZXR1cm47CiAgfQogIHJlYWRJbXBvcnQoaGFzaCk7CiAgbGV0IHNhdmVkS2V5PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0oTE9HSU5fU1RPUkFH',
  'RSk7CiAgaWYoIXNhdmVkS2V5KXt0cnl7c2F2ZWRLZXk9bG9jYWxTdG9yYWdlLmdldEl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9fQogIGlm',
  'KHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7Cn0pOwpzZXRJbnRlcnZhbCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30sMTUwMDAp',
  'Owpkb2N1bWVudC5hZGRFdmVudExpc3RlbmVyKCd2aXNpYmlsaXR5Y2hhbmdlJywoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30pOwo8L3Njcmlw',
  'dD48L2JvZHk+PC9odG1sPgo='
].join('');
