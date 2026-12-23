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
  'Owpjb25zdCBzdGF0ZXMgPSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+aiseWMhea4iOOBvycsZG9uZTon55m66YCB5riI44G/Jyxub3RpZmll',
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
  'jeimge+8iSc6Zmxvdy5wYWNrPyfmorHljIXmuIjjgb/jgpLntYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nOwpmdW5jdGlvbiB1bmRvVGFyZ2V0KGl0ZW0p',
  'ewogIGNvbnN0IGxhc3Q9aXRlbS5zdGF0dXNIaXN0b3J5Py5bMF07CiAgaWYobGFzdClyZXR1cm4gbGFzdC5raW5kPT09J21vdmUnJiZsYXN0LnRvPT09aXRl',
  'bS5zdGF0ZSYmKHJvbGU9PT0nYWRtaW4nfHxsYXN0LmJ5PT09J3dvcmtlcid8fGxhc3QuYXNXb3JrZXIpP2xhc3QuZnJvbTpudWxsOwogIHJldHVybiByb2xl',
  'PT09J2FkbWluJz8oe3BhY2tlZDond2FpdGluZycsZG9uZTppdGVtLmZsb3cucGFjaz8ncGFja2VkJzond2FpdGluZycsbm90aWZpZWQ6J2RvbmUnfVtpdGVt',
  'LnN0YXRlXT8/bnVsbCk6bnVsbDsKfQpmdW5jdGlvbiBzdGF0dXNMb2coaXRlbSl7CiAgY29uc3QgbG9ncz1pdGVtLnN0YXR1c0hpc3Rvcnk/P1tdOwogIGNv',
  'bnN0IGZvcm1hdD1lbnRyeT0+ZGF0ZS5mb3JtYXQoZW50cnkuYXQpKycgwrcgJysoZW50cnkuYnk9PT0nd29ya2VyJz8n55m66YCB5ouF5b2T6ICFJzon566h',
  '55CG6ICFJykrJyDCtyAnKwogICAgKGVudHJ5LmtpbmQ9PT0nY3JlYXRlJz8n5L6d6aC855m76YyyJzplbnRyeS5raW5kPT09J3JvdXRlJz8n55m66YCB44Or',
  '44O844Or44KS5aSJ5pu0JzplbnRyeS5raW5kPT09J3VuZG8nPyfnirbmhYvjgpLmiLvjgZknOifnirbmhYvjgpLlpInmm7QnKSsKICAgICcgwrcgJysoZW50',
  'cnkuZnJvbT9zdGF0ZXNbZW50cnkuZnJvbV0rJyDihpIgJzonJykrc3RhdGVzW2VudHJ5LnRvXTsKICBjb25zdCB1bmRvPXVuZG9UYXJnZXQoaXRlbSk/YnRu',
  'KCd1bmRvJywn55u05YmN44Gu5pON5L2c44KS5oi744GZJyk6Jyc7CiAgcmV0dXJuICc8ZGV0YWlscyBjbGFzcz0ic3VidGxlIHN0YXR1cy1oaXN0b3J5Ij48',
  'c3VtbWFyeT7nmbrpgIHlsaXmrbQgJytsb2dzLmxlbmd0aCsn5Lu2PC9zdW1tYXJ5PicrCiAgICAobG9ncy5sZW5ndGg/JzxvbD4nK2xvZ3MubWFwKGVudHJ5',
  'PT4nPGxpPicrZXNjKGZvcm1hdChlbnRyeSkpKyc8L2xpPicpLmpvaW4oJycpKyc8L29sPic6JzxwPueZuumAgeWxpeattOOBr+OBguOCiuOBvuOBm+OCkzwv',
  'cD4nKSt1bmRvKyc8L2RldGFpbHM+JzsKfQpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/j',
  'g4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG44GG44OR44Kx44OD44OIJywn',
  '44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10KXS5mbGF0',
  'TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4uLmRlZmF1bHRGbG93KHN0b3Jl',
  'c1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9OwpmdW5jdGlvbiBjYXJkKGl0ZW0p',
  'ewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2VsbGVkJ10uaW5jbHVkZXMoaXRl',
  'bS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m76YyyJykpOwogIGlmKCFpdGVt',
  'LnNhbXBsZSYmKChyb2xlPT09J2FkbWluJyYmaXNPcGVuKGl0ZW0pKXx8KHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdkb25lJyYmIWl0ZW0uZmxv',
  'dy5za2lwTm90aWZpY2F0aW9uKSkpIGFjdGlvbnMucHVzaChidG4oJ2xpbmUnLCdMSU5F44Gn5YWx5pyJJykpOwogIGlmKGl0ZW0ucXImJihyb2xlPT09J2Fk',
  'bWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKSkgYWN0aW9ucy5wdXNoKGJ0bigncXInLCdRUuOCs+ODvOODieihqOekuicscm9sZT09PSd3b3JrZXIn',
  'JiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1hcnknOicnKSk7CiAgaWYocm9sZT09PSd3b3JrZXInKXsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGlu',
  'ZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1c2goYnRuKCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICAgIGlmKGl0ZW0uc3RhdGU9',
  'PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFjayYmaXNPcGVuKGl0ZW0pKSkgYWN0aW9ucy5wdXNoKG5lZWRzUXIoaXRlbSkgPyAnPGJ1dHRvbiBkaXNhYmxl',
  'ZD7nmbrpgIHlrozkuobvvIhRUuacqueZu+mMsu+8iTwvYnV0dG9uPicgOiBidG4oJ3NoaXAnLCfnmbrpgIHlrozkuoYnLGl0ZW0ucXI/Jyc6J3ByaW1hcnkn',
  'KSk7CiAgfWVsc2UgaWYoaXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4oJ2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihp',
  'dGVtLnN0YXRlPT09J2RvbmUnJiYhaXRlbS5mbG93LnNraXBOb3RpZmljYXRpb24pIGFjdGlvbnMucHVzaChidG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4',
  'iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpc09wZW4oaXRlbSkpIGFjdGlvbnMucHVzaChidG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+OD',
  'qycsJ2RhbmdlcicpKTsKICB9CiAgY29uc3QgY29udHJvbHM9YWN0aW9uczsKICByZXR1cm4gYDxhcnRpY2xlIGNsYXNzPSJjYXJkIiBkYXRhLWlkPSIke2l0',
  'ZW0uaWR9Ij48ZGl2IGNsYXNzPSJsaW5lIj48c3BhbiBjbGFzcz0iYmFkZ2UgJHtpdGVtLnN0YXRlfSI+JHtzdGF0ZXNbaXRlbS5zdGF0ZV19PC9zcGFuPjxz',
  'cGFuIGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0uY29kZSl9PC9zcGFuPjwvZGl2PgogICR7aXRlbS5zdGF0ZT09PSdkb25lJyYmaXRlbS5mbG93LnNraXBO',
  'b3RpZmljYXRpb24/JzxwIGNsYXNzPSJzdWJ0bGUiPueZuumAgemAmuefpeS4jeimgTwvcD4nOicnfSR7c3RhdHVzTG9nKGl0ZW0pfQogICR7aXRlbS5leHRl',
  'cm5hbD8uc291cmNlPT09J2FydGVyeSc/YDxwIGNsYXNzPSJzdWJ0bGUiPkFydGVyeSAke2VzYyhpdGVtLmV4dGVybmFsLnNvdXJjZU9yZGVySWQpfSDCtyDo',
  'jbfniakgJHtlc2MoaXRlbS5leHRlcm5hbC5wYXJjZWxJZCl9PC9wPmA6Jyd9CiAgPGgyPiR7ZXNjKGl0ZW0ubmFtZSl9JHtpdGVtLnNhbXBsZT8nIDxzcGFu',
  'IGNsYXNzPSJiYWRnZSI+44K144Oz44OX44OrPC9zcGFuPic6Jyd9PC9oMj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/YDxwIGNsYXNzPSJwaG90byI+PGEg',
  'aHJlZj0iJHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVyIj4ke2VzYyhzYWZl',
  'VXJsKGl0ZW0ucGhvdG9VcmwpKX08L2E+PC9wPmA6IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRlbS5tZXRob2QpfTwvZGl2PjxkaXYg',
  'Y2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5wbGF0Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTmiYAgJHtlc2MoaXRlbS5sb2NhdGlv',
  'bil9YCA6ICcnfTwvZGl2PgogICR7aXRlbS5wYXR0ZXJuTmFtZSA/IGA8ZGl2IGNsYXNzPSJzdWJ0bGUiPumAgeaWmeODkeOCv+ODvOODsyAke2VzYyhpdGVt',
  'LnBhdHRlcm5OYW1lKX08L2Rpdj5gIDogJyd9JHtpdGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3Ry',
  'dWN0aW9ucyl9PC9wPmAgOiAnJ308ZGl2IGNsYXNzPSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7Y29udHJv',
  'bHMuam9pbignJyl9PC9kaXY+PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zO30KZnVuY3Rpb24gcmVuZGVyKCl7',
  'CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwogICAgdGFiLmhpZGRl',
  'bj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7CiAgfQogIGRvY3Vt',
  'ZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PWFzV29ya2VyKCk/J+eZuumAgeaLheW9k+iAheeUu+mdou+8iOeuoeeQhuiAhe+8iSc6',
  'YWNjb3VudD09PSdhZG1pbic/J+euoeeQhuiAhSc6J+eZuumAgeaLheW9k+iAhSc7CiAgaWYocm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNldHRpbmdzKCk7',
  'cmV0dXJuO30KICBjb25zdCBjb3VudGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnLCdxcicsJ25vdGlmaWNhdGlv',
  'biddOlsnd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnXTsKICBjb25zdCBmaWx0ZXJLZXlzID0gWydhbGwnLCdvcGVuJywuLi5jb3VudGVyS2V5cywnbm90aWZp',
  'ZWQnLCdjYW5jZWxsZWQnXTsKICBhcHAuaW5uZXJIVE1MID0gYDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfnmbrpgIHnrqHn',
  'kIYnOifnmbrpgIHjgZnjgovllYblk4EnfTwvaDE+JHtyb2xlPT09J2FkbWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73liqAnLCdwcmlt',
  'YXJ5Jyk6Jyd9PC9kaXY+CiAgPGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249InN0YXQiIGRh',
  'dGEtZmlsdGVyPSIke2tleX0iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlzaWJsZUl0ZW1z',
  'KCkuZmlsdGVyKGZpbHRlcnNba2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ryb25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9InBs',
  'YWNlcyIgcm9sZT0iZ3JvdXAiIGFyaWEtbGFiZWw9IueZuumAgeWFiCI+JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChbLi4ucHJlZmVy',
  'ZW5jZXMucGxhY2VzLC4uLml0ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5tYXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1dHRvbiBkYXRh',
  'LWFjdGlvbj0icGxhY2UiIGRhdGEtcGxhY2U9IicrZXNjKHZhbHVlKSsnIiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUpKyciPicrZXNj',
  'KGxhYmVsKSsnPC9idXR0b24+Jykuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5cGU9InNlYXJj',
  'aCIgYXJpYS1sYWJlbD0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzntKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIg',
  'dmFsdWU9IiR7ZXNjKHF1ZXJ5KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBhcmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0ZXJLZXlzLm1h',
  'cChrZXk9PltrZXksZmlsdGVyc1trZXldWzBdXSksZmlsdGVyKX08L3NlbGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1YnRsZSIgYXJp',
  'YS1saXZlPSJwb2xpdGUiPjwvcD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9vbHMiPjwvZGl2',
  'PgpgOwogIHJlbmRlckNhcmRzKCk7Cn0KZnVuY3Rpb24gcmVuZGVyU2V0dGluZ3MoKXsKICBjb25zdCBhY3Rpb25zPShrZXksaSxsYWJlbCk9PlsndXAnLCdk',
  'b3duJ10ubWFwKChkaXJlY3Rpb24saW5kZXgpPT57CiAgICBjb25zdCBkaXNhYmxlZD1pKyhpbmRleD8xOi0xKTwwfHxpKyhpbmRleD8xOi0xKT49cHJlZmVy',
  'ZW5jZXNba2V5XS5sZW5ndGg7CiAgICBjb25zdCBuYW1lPWxhYmVsKyfjgpInKyhpbmRleD8n5LiLJzon5LiKJykrJ+OBuOenu+WLlSc7CiAgICByZXR1cm4g',
  'JzxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJytkaXJlY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9',
  'IicraSsnIiBhcmlhLWxhYmVsPSInK2VzYyhuYW1lKSsnIiB0aXRsZT0iJytlc2MobmFtZSkrJyInKyhkaXNhYmxlZD8nIGRpc2FibGVkJzonJykrJz4nKyhp',
  'bmRleD8n4oaTJzon4oaRJykrJzwvYnV0dG9uPic7CiAgfSkuam9pbignJykrc2V0dGluZ0J1dHRvbignZWRpdCcsa2V5LGksJ+WkieabtCcpK3NldHRpbmdC',
  'dXR0b24oJ2RlbGV0ZScsa2V5LGksJ+WJiumZpCcpOwogIGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xh',
  'YmVsKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+JytwcmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8',
  'L3NwYW4+JythY3Rpb25zKGtleSxpLHZhbHVlKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn6L+95Yqg',
  'JykrJzwvc2VjdGlvbj4nOwogIGNvbnN0IHJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytlc2Moci5z',
  'dG9yZSkrJyDCtyAnK2VzYyhyLm1ldGhvZCkrJzwvc3Ryb25nPjxicj5RUu+8micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIpKyc8L3Nw',
  'YW4+JythY3Rpb25zKCdyb3V0ZXMnLGksci5zdG9yZSsn44O7JytyLm1ldGhvZCkrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVmZXJlbmNl',
  'cy5sb2cubWFwKGU9Pic8ZGl2IGNsYXNzPSJlbnRyeSI+Jytlc2MoZGF0ZS5mb3JtYXQoZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+Jykuam9p',
  'bignJyk7CiAgYXBwLmlubmVySFRNTD0nPGgxPuioreWumjwvaDE+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNlcycsJ+eZuumAgeWgtOaJgCcp',
  'K25hbWVzKCdtZXRob2RzJywn55m66YCB5pa55rOVJykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZuumAgeOD',
  'q+ODvOODqzwvaDI+PHA+55m66YCB5aC05omA44O75pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnjgpLoqK3lrprjgZfjgb7jgZnj',
  'gII8L3A+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3JvdXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLC0xLCfnmbrpgIHjg6vjg7zj',
  'g6vjgpLov73liqAnKSsnPC9zZWN0aW9uPjxkZXRhaWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+5pON5L2c44Ot44Kw77yIJytw',
  'cmVmZXJlbmNlcy5sb2cubGVuZ3RoKyfku7bvvIk8L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4n',
  'KSsnPC9kZXRhaWxzPjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPuOCouOCr+OCu+OCuVVSTDwvaDI+JytidG4oJ2FjY2Vzcy1s',
  'aW5rcycsJ+OCouOCr+OCu+OCuVVSTOOCkuihqOekuicpKyc8L3NlY3Rpb24+JzsKICBjb25zdCBjb3VudD1pdGVtcy5maWx0ZXIoaXRlbT0+aXRlbS5zYW1w',
  'bGUpLmxlbmd0aDsKICBhcHAuaW5zZXJ0QWRqYWNlbnRIVE1MKCdiZWZvcmVlbmQnLCc8c2VjdGlvbiBjbGFzcz0iY2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxo',
  'Mj7jgrXjg7Pjg5fjg6vjg4fjg7zjgr/vvIgnK2NvdW50Kyfku7bvvIk8L2gyPicrCiAgICAoY291bnQ8MjA/YnRuKCdzYW1wbGUtYWRkJywn44K144Oz44OX',
  '44Or44KSMjDku7bjgavjgZnjgosnKTonJykrKGNvdW50P2J0bignc2FtcGxlLWRlbGV0ZScsJ+OCteODs+ODl+ODq+OCkuWJiumZpCcsJ2RhbmdlcicpOicn',
  'KSsnPC9zZWN0aW9uPicrCiAgICAnPHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Gu5a++5b+c6KGoPC9oMj48dWwg',
  'Y2xhc3M9ImNhdGFsb2ciPicrKHByZWZlcmVuY2VzLm1hcHBpbmdzPz9bXSkubWFwKChtLGkpPT4KICAgICAgJzxsaT48c3Bhbj4nK2VzYygobS5zb3VyY2U9',
  'PT0nYXJ0ZXJ5Jz8nQXJ0ZXJ5Jzon5qW95ZmoJykrJyDCtyAnK1ttLmZyb21NZXRob2QsbS5wYXR0ZXJuTmFtZV0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyAv',
  'ICcpKycg4oaSICcrbS5zdG9yZSsnIC8gJyttLm1ldGhvZCkrJzwvc3Bhbj4nKwogICAgICBzZXR0aW5nQnV0dG9uKCdlZGl0JywnbWFwcGluZ3MnLGksJ+Wk',
  'ieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsJ21hcHBpbmdzJyxpLCfliYrpmaQnKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0',
  'b24oJ2VkaXQnLCdtYXBwaW5ncycsLTEsJ+WvvuW/nOOCkui/veWKoCcpKyc8L3NlY3Rpb24+Jyk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRlU2FtcGxlRGF0',
  'YShvcGVyYXRpb24pewogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCd1cGRhdGVTYW1wbGUnLG9wZXJh',
  'dGlvbik7CiAgICBpZihyZXN1bHQuYWRkZWQpaXRlbXM9Wy4uLnJlc3VsdC5hZGRlZCwuLi5pdGVtc107CiAgICBlbHNlIGl0ZW1zPWl0ZW1zLmZpbHRlcihp',
  'dGVtPT4hcmVzdWx0LnJlbW92ZWQuaW5jbHVkZXMoaXRlbS5pZCkpOwogICAgZGlkU2F2ZShyZXN1bHQuYWRkZWQ/J+OCteODs+ODl+ODq+OCkui/veWKoOOB',
  'l+OBvuOBl+OBnyc6J+OCteODs+ODl+ODq+OCkuWJiumZpOOBl+OBvuOBl+OBnycpOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIHNob3dBY2Nlc3NMaW5rcygp',
  'ewogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgY29uc3QgbGlua3M9YXdhaXQgY2FsbCgnYWNjZXNzTGlua3MnKTsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9s',
  'ZSE9PSdzZXR0aW5ncyd8fGFjdGl2ZSE9PWtleSlyZXR1cm47CiAgY29uc3QgZmllbGQ9KGxhYmVsLHRva2VuKT0+JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQg',
  'dHlwZT0idGV4dCIgcmVhZG9ubHkgdmFsdWU9IicrZXNjKExPR0lOX1VSTCsnI2FjY2Vzcz0nK3Rva2VuKSsnIj48L2xhYmVsPic7CiAgc2hvdygn44Ki44Kv',
  '44K744K5VVJMJywnPHA+5L2/44GG5Lq644Gu5b255Ymy44Gr5ZCI44GGVVJM44KS5YWx5pyJ44GX44Gm44GP44Gg44GV44GE44CCPC9wPicrZmllbGQoJ+eu',
  'oeeQhuiAheeUqCcsbGlua3MuYWRtaW4pK2ZpZWxkKCfnmbrpgIHmi4XlvZPogIXnlKgnLGxpbmtzLndvcmtlcikpOwogIGZvcihjb25zdCBpbnB1dCBvZiBk',
  'aWFsb2cucXVlcnlTZWxlY3RvckFsbCgnaW5wdXQnKSlpbnB1dC5hZGRFdmVudExpc3RlbmVyKCdmb2N1cycsKCk9PmlucHV0LnNlbGVjdCgpKTsKfQpmdW5j',
  'dGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rp',
  'b24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0',
  'aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgaWYoa2V5PT09J21h',
  'cHBpbmdzJylyZXR1cm4gZWRpdE1hcHBpbmcoYmFzZSxOdW1iZXIoYnV0dG9uLmRhdGFzZXQuaW5kZXgpLGFjdGlvbik7CiAgY29uc3QgaW5kZXg9TnVtYmVy',
  'KGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1iYXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumAgeWg',
  'tOaJgCcsbWV0aG9kczon55m66YCB5pa55rOVJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNlcyc/',
  'J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlmKGFjdGlvbj09',
  'PSdzZXR0aW5ncy11cCd8fGFjdGlvbj09PSdzZXR0aW5ncy1kb3duJyl7CiAgICBjb25zdCB0YXJnZXQ9aW5kZXgrKGFjdGlvbj09PSdzZXR0aW5ncy11cCc/',
  'LTE6MSk7CiAgICBpZih0YXJnZXQ8MHx8dGFyZ2V0Pj1saXN0Lmxlbmd0aHx8IWVudHJ5KXJldHVybjsKICAgIGNvbnN0IHNvcnRlZD1bLi4ubGlzdF07CiAg',
  'ICBbc29ydGVkW2luZGV4XSxzb3J0ZWRbdGFyZ2V0XV09W3NvcnRlZFt0YXJnZXRdLHNvcnRlZFtpbmRleF1dOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXld',
  'OnNvcnRlZH0sbGFiZWwrJ+OBruS4puOBs+mghuOCkuWkieabtCcpOwogIH0KICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0',
  'aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsnIMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5m',
  'aWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYoa2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5y',
  'b3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/k',
  'vp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjm',
  'mYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCU',
  'ICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9',
  'Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2Vz',
  'Lm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTj',
  'gIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZp',
  'ZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVu',
  'dHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+OD',
  'vOODq+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRzKyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3Qu',
  'ZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkpKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0',
  'IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5ZXMnLCfmorHljIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+ai',
  'seWMheW+heOBoSDihpIg55m66YCB5riI44G/J10sWydza2lwJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb/vvIjnmbrpgIHpgJrnn6XkuI3opoHv',
  'vIknXV0sY3VycmVudC5za2lwTm90aWZpY2F0aW9uPydza2lwJzpjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBj',
  'bGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAg',
  'Y29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYm',
  'ci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ',
  '44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CCJyk7CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFjaz09PSd5ZXMn',
  'LC4uLih2YWx1ZXMucGFjaz09PSdza2lwJz97c2tpcE5vdGlmaWNhdGlvbjp0cnVlfTp7fSl9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxh',
  'Y2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICBy',
  'ZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1l',
  'PSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0',
  'eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxl',
  'bWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJv',
  'cign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMu',
  'bWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVw',
  'bGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQpmdW5jdGlvbiBlZGl0TWFwcGluZyhiYXNlLGluZGV4',
  'LGFjdGlvbil7CiAgY29uc3QgbWFwcGluZ3M9YmFzZS5tYXBwaW5ncz8/W10sIGVudHJ5PW1hcHBpbmdzW2luZGV4XTsKICBjb25zdCBzYXZlPW5leHQ9PmNv',
  'bW1pdCh7bWFwcGluZ3M6bmV4dH0sJ+WvvuW/nOihqOOCkuabtOaWsOOBl+OBvuOBl+OBnycsey4uLmJhc2UsbWFwcGluZ3N9KTsKICBpZihhY3Rpb249PT0n',
  'c2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25maXJtQWN0aW9uKCflr77lv5zjgpLliYrpmaQnLCc8cD7jgZPjga7lr77lv5zjgpLliYrpmaTjgZfjgb7jgZnj',
  'gII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+c2F2ZShtYXBwaW5ncy5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCkpKTsKICAgIHJldHVybjsKICB9CiAgY29u',
  'c3Qgcm91dGVzPWJhc2Uucm91dGVzOwogIGlmKCFyb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfj',
  'gabjgY/jgaDjgZXjgYTjgIInKTsKICBzaG93KCfnmbrpgIHjga7lr77lv5zooagnLCc8Zm9ybT48bGFiZWw+6YCj5pC65YWDPHNlbGVjdCBuYW1lPSJzb3Vy',
  'Y2UiPicrb3B0aW9ucyhbWydpbnN0cnVtZW50Jywn5qW95Zmo44Ki44OX44OqJ10sWydhcnRlcnknLCdBcnRlcnknXV0sZW50cnk/LnNvdXJjZT8/J2luc3Ry',
  'dW1lbnQnKSsnPC9zZWxlY3Q+PC9sYWJlbD4nK2Zvcm1GaWVsZHMoWwogICAgWyflhYPjga7nmbrpgIHmlrnms5UnLCdmcm9tTWV0aG9kJyxlbnRyeT8uZnJv',
  'bU1ldGhvZF0sWyflhYPjga7pgIHmlpnjg5Hjgr/jg7zjg7MnLCdwYXR0ZXJuTmFtZScsZW50cnk/LnBhdHRlcm5OYW1lXV0pKwogICAgJzxsYWJlbD7nmbrp',
  'gIHnrqHnkIbjga7nmbrpgIHloLTmiYDjg7vnmbrpgIHmlrnms5U8c2VsZWN0IG5hbWU9InJvdXRlIiByZXF1aXJlZD4nK29wdGlvbnMoW1snJywn6YG45oqe',
  '44GX44Gm44GP44Gg44GV44GEJ10sLi4ucm91dGVzLm1hcCgocixpKT0+W1N0cmluZyhpKSxyLnN0b3JlKycgLyAnK3IubWV0aG9kXSldLAogICAgICBTdHJp',
  'bmcocm91dGVzLmZpbmRJbmRleChyPT5yLnN0b3JlPT09ZW50cnk/LnN0b3JlJiZyLm1ldGhvZD09PWVudHJ5Py5tZXRob2QpKSkrJzwvc2VsZWN0PjwvbGFi',
  'ZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3Jt',
  'PT57CiAgICBjb25zdCB7c291cmNlLGZyb21NZXRob2QscGF0dGVybk5hbWUscm91dGV9PU9iamVjdC5mcm9tRW50cmllcyhuZXcgRm9ybURhdGEoZm9ybSkp',
  'OwogICAgY29uc3Qge3N0b3JlLG1ldGhvZH09cm91dGVzW051bWJlcihyb3V0ZSldOwogICAgY29uc3QgdmFsdWU9e3NvdXJjZSxmcm9tTWV0aG9kOmZyb21N',
  'ZXRob2QudHJpbSgpLHBhdHRlcm5OYW1lOnBhdHRlcm5OYW1lLnRyaW0oKSxzdG9yZSxtZXRob2R9OwogICAgcmV0dXJuIHNhdmUoZW50cnk/bWFwcGluZ3Mu',
  'bWFwKChtLGkpPT5pPT09aW5kZXg/dmFsdWU6bSk6Wy4uLm1hcHBpbmdzLHZhbHVlXSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29u',
  'c3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tm',
  'aWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3JlRmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5h',
  'bWUpLmluY2x1ZGVzKHNlYXJjaCkpCiAgICAuc29ydCgoYSxiKT0+TnVtYmVyKCEhYi5zYW1wbGUpLU51bWJlcighIWEuc2FtcGxlKSk7CiAgZG9jdW1lbnQu',
  'cXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2Fy',
  'ZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL',
  '5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5n',
  'dGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKfQpmdW5j',
  'dGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNl',
  'dFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFs',
  'b2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRu',
  'KCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9n',
  'LnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08',
  'YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZh',
  'bHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+',
  'W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09',
  'J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5g',
  'KS5qb2luKCcnKTt9CmNvbnN0IGNvbmZpZ3VyZWRQbGFjZXM9KCk9PnByZWZlcmVuY2VzLnBsYWNlcy5maWx0ZXIoc3RvcmU9PnByZWZlcmVuY2VzLnJvdXRl',
  'cy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlKSk7CmNvbnN0IGNvbmZpZ3VyZWRNZXRob2RzPXN0b3JlPT5wcmVmZXJlbmNlcy5tZXRob2RzLmZp',
  'bHRlcihtZXRob2Q9PnByZWZlcmVuY2VzLnJvdXRlcy5zb21lKHJvdXRlPT5yb3V0ZS5zdG9yZT09PXN0b3JlJiZyb3V0ZS5tZXRob2Q9PT1tZXRob2QpKTsK',
  'ZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0LHN1Z2dlc3Rpb24pewogIGNvbnN0IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMu',
  'cm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7',
  'CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5jb25maWd1cmVkUGxhY2VzKCksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07',
  'CiAgY29uc3Qgc3VnZ2VzdGVkPXN1Z2dlc3Rpb24/LnN0b3JlOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h',
  '55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9g',
  'PHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRy',
  'YWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgu',
  'bmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKHgucGxh',
  'dGZvcm0/W3gucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3Rl',
  'ZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfpgIHmlpnjg5Hjgr/jg7zjg7Pv',
  'vIjku7vmhI/vvIknLCdwYXR0ZXJuTmFtZScseC5wYXR0ZXJuTmFtZV0sWyfllYblk4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90',
  'b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0i',
  'c3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAw',
  'MCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJt',
  'aXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAg',
  'Y29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52',
  'YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3Jl',
  'PT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7',
  'ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcr',
  'Zmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1jb25maWd1cmVkTWV0aG9kcyhwbGFj',
  'ZS52YWx1ZSk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGghPT0xKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09',
  'cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIGNvbnN0IHNlbGVjdGVkPWl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5t',
  'ZXRob2Q6c3VnZ2VzdGVkPT09cGxhY2UudmFsdWU/c3VnZ2VzdGlvbj8ubWV0aG9kOnVuZGVmaW5lZDsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhb',
  'Li4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxzZWxlY3RlZCk7CiAgICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5l',
  'cignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3Bl',
  'bihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMg',
  'Zm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tl',
  'eSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVz',
  'LmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZ',
  'uumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRo',
  'cm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsK',
  'ICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5w',
  'aG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIIn',
  'KTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsK',
  'ICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYm',
  'aXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRh',
  'dGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVz',
  'dWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3Vs',
  'dC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu',
  '55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3Jp',
  'cHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3',
  'YWl0IHB1dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3Jl',
  'RmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09',
  'ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnBy',
  'ZXZlbnREZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3Vi',
  'bWl0XScpOwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0',
  'cnl7YXdhaXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25zdCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfj',
  'gZfjgb7jgZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsK',
  'ICAgICAgZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxs',
  'KG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nl',
  'c3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfj',
  'gZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4p',
  'ZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7',
  'd3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG',
  '5ZOBSUQnLG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAog',
  'IHBhdHRlcm5OYW1lOifpgIHmlpnjg5Hjgr/jg7zjg7MnLGxvY2F0aW9uOifkv53nrqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90',
  'b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or44O844Or44O744K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m6',
  '6YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5XkuIDopqcnLHJvdXRlczon55m66YCB44Or44O844Or5LiA6KanJyxtYXBwaW5nczon55m6',
  '6YCB44Gu5a++5b+c6KGoJyxxcjonUVLnlLvlg48nfTsKZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRlc3QsbWluZSl7CiAgY29uc3Qgc2Vj',
  'dGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVlPT1udWxsfHx2YWx1ZT09PScnPyfv',
  'vIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUpCiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdyE9PSdvYmplY3QnP3Jvdzpyb3cuc291cmNl',
  'P1tyb3cuc291cmNlLHJvdy5mcm9tTWV0aG9kLHJvdy5wYXR0ZXJuTmFtZSxyb3cuc3RvcmUscm93Lm1ldGhvZF0uZmlsdGVyKEJvb2xlYW4pLmpvaW4oJyAv',
  'ICcpOnJvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpKS5qb2luKCfjgIEnKQog',
  'ICAgOlN0cmluZyh2YWx1ZSk7CiAgc2VjdGlvbi5pbm5lckhUTUw9JzxoMz7liKXjga7nq6/mnKvjgafmm7TmlrDjgZXjgozjgb7jgZfjgZ88L2gzPjxwPumg',
  'heebruOBlOOBqOOBq+aui+OBmeWGheWuueOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD4nCiAgICArZmllbGRzLm1hcChmaWVsZD0+JzxsYWJlbD4n',
  'K2ZpZWxkTGFiZWxzW2ZpZWxkXQogICAgICArJzxzZWxlY3Q+PG9wdGlvbiB2YWx1ZT0ibGF0ZXN0Ij7mnIDmlrDjgpLmrovjgZk8L29wdGlvbj48b3B0aW9u',
  'IHZhbHVlPSJtaW5lIj7oh6rliIbjga7lpInmm7TjgpLpgannlKg8L29wdGlvbj48L3NlbGVjdD48L2xhYmVsPicKICAgICAgKyhmaWVsZD09PSdyb3V0ZSc/',
  'JzxwIGNsYXNzPSJzdWJ0bGUiPuiHquWIhuOBrueZuumAgeODq+ODvOODq+OCkumBqeeUqOOBmeOCi+OBqOaiseWMheW+heOBoeOBq+aIu+OCiuOAgeeZu+mM',
  'sua4iOOBv1FS44Gv6Kej6Zmk44GV44KM44G+44GZ44CCPC9wPicKICAgICAgICA6ZmllbGQ9PT0ncXInPyc8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDjga5R',
  'UueUu+WDj+OBqOOAgeS7iuWbnumBuOOCk+OBoOeUu+WDj+OBruOBqeOBoeOCieOCkuaui+OBmeOBi+mBuOaKnuOBl+OBvuOBmeOAgjwvcD4nCiAgICAgICAg',
  'Oic8cCBjbGFzcz0ic3VidGxlIj7mnIDmlrDvvJonK2VzYyhkZXNjcmliZShsYXRlc3RbZmllbGRdKSkrJzxicj7oh6rliIbvvJonK2VzYyhkZXNjcmliZSht',
  'aW5lW2ZpZWxkXSkpKyc8L3A+JykpLmpvaW4oJycpCiAgICArJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9ImJ1dHRvbiI+6YG45oqe44KS6YGp55So',
  'PC9idXR0b24+JzsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykuYmVmb3JlKHNlY3Rpb24pOwogIHNlY3Rpb24ucXVlcnlTZWxlY3Rvcignc2Vs',
  'ZWN0JykuZm9jdXMoKTsKICByZXR1cm4gbmV3IFByb21pc2UocmVzb2x2ZT0+ewogICAgY29uc3QgZGlzbWlzc2VkPSgpPT57c2VjdGlvbi5yZW1vdmUoKTty',
  'ZXNvbHZlKG51bGwpO307CiAgICBkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCx7b25jZTp0cnVlfSk7CiAgICBzZWN0aW9uLnF1',
  'ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpLm9uY2xpY2s9KCk9PnsKICAgICAgY29uc3QgY2hvaWNlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLnNlY3Rpb24ucXVl',
  'cnlTZWxlY3RvckFsbCgnc2VsZWN0JyldLm1hcCgoc2VsZWN0LGluZGV4KT0+W2ZpZWxkc1tpbmRleF0sc2VsZWN0LnZhbHVlXSkpOwogICAgICBkaWFsb2cu',
  'cmVtb3ZlRXZlbnRMaXN0ZW5lcignY2xvc2UnLGRpc21pc3NlZCk7CiAgICAgIHNlY3Rpb24ucmVtb3ZlKCk7CiAgICAgIHJlc29sdmUoY2hvaWNlcyk7CiAg',
  'ICB9OwogIH0pOwp9CmNvbnN0IGNoYW5nZWRGaWVsZHM9KGJhc2UsdmFsdWVzKT0+T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5lbnRyaWVzKHZhbHVlcyku',
  'ZmlsdGVyKChbZmllbGQsdmFsdWVdKT0+SlNPTi5zdHJpbmdpZnkoYmFzZVtmaWVsZF0/PycnKSE9PUpTT04uc3RyaW5naWZ5KHZhbHVlPz8nJykpKTsKYXN5',
  'bmMgZnVuY3Rpb24gY29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKXsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGJhc2UsY2hhbmdlcyk7CiAgYXdhaXQg',
  'dXBkYXRpbmcoYXN5bmMoKT0+ewogICAgbGV0IGJlZm9yZT1PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0LmtleXMocGF0Y2gpLm1hcChmaWVsZD0+W2ZpZWxk',
  'LGJhc2VbZmllbGRdXSkpOwogICAgd2hpbGUodHJ1ZSl7CiAgICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5n',
  'c1ZlcnNpb24scGF0Y2gsYmVmb3JlKTsKICAgICAgaWYoIXJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgc2V0dGluZ3NWZXJzaW9uPXJlc3BvbnNlLnZl',
  'cnNpb247CiAgICAgICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93KCksdGV4dH0s',
  'Li4ucHJlZmVyZW5jZXMubG9nXX07CiAgICAgICAgZGlkU2F2ZShPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoP3RleHQ6J+acgOaWsOOBruioreWumuOCkuS/',
  'neaMgeOBl+OBvuOBl+OBnycpOwogICAgICAgIHJldHVybjsKICAgICAgfQogICAgICBpZighZGlhbG9nLm9wZW4pc2hvdygn6Kit5a6a44Gu56u25ZCI44KS',
  '6Kej5rG6JywnJyk7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNwb25zZS5zZXR0aW5n',
  'cyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAgZm9yKGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAg',
  'aWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hbZmllbGRdOwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2Uuc2V0dGluZ3Nb',
  'ZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtmbG93LC4uLmVkaXRh',
  'YmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhpdGVtLGVkaXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVtfTsKICBhd2FpdCB1',
  'cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVy',
  'c2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGFjY2VwdEl0ZW0o',
  'cmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n55m66YCB5L6d6aC844KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw44Gu5YaF5a6544KS',
  '5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25mbGljdHMuaW5jbHVk',
  'ZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRlcihmaWVsZD0+ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2QnKTpyZXNwb25zZS5j',
  'b25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNoKTsKICAgICAgaWYo',
  'IWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2YgZmllbGRzKXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScpewogICAgICAgICAg',
  'aWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUgcGF0Y2guc3RvcmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAgICBlbHNlIHtwYXRj',
  'aC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9ZWRpdGFibGUubWV0aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1lIG9mIFsnc3RvcmUn',
  'LCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdxclJldmlzaW9uJ10pYmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFtZV07CiAgICAgICAg',
  'fWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBiZWZvcmVbZmllbGRd',
  'PXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAgICAgfQogICAgfQogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBp',
  'dGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZl',
  'KHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9wZXJhdGlvbj09PSd0',
  'cmFuc2l0aW9uJ3x8b3BlcmF0aW9uPT09J3VuZG8nKXsKICAgIHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICAgIGNvbnN0IHNh',
  'dmVkPWF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24se2lkOml0ZW0uaWQsc3RhdGU6aXRlbS5zdGF0ZX0sb3BlcmF0aW9uLGJlZm9yZSxh',
  'c1dvcmtlcigpKTsKICAgICAgICBpZighZmlsdGVyc1tmaWx0ZXJdWzFdKHNhdmVkKSlmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6c2F2ZWQuc3RhdGU9',
  'PT0nd2FpdGluZyc/J29wZW4nOnNhdmVkLnN0YXRlOwogICAgICAgIGFjY2VwdEl0ZW0oc2F2ZWQsdGV4dCk7CiAgICAgIH0pOwogICAgfWNhdGNoKGVycm9y',
  'KXsKICAgICAgaWYoZXJyb3IubWVzc2FnZS5pbmNsdWRlcygn5pON5L2c44GX55u044GX44Gm44GP44Gg44GV44GEJykpewogICAgICAgIGlmKGRpYWxvZy5v',
  'cGVuKWRpYWxvZy5jbG9zZSgpOwogICAgICAgIGF3YWl0IHN5bmModHJ1ZSk7CiAgICAgIH0KICAgICAgdGhyb3cgZXJyb3I7CiAgICB9CiAgfWVsc2UgYXdh',
  'aXQgdXBkYXRpbmcoYXN5bmMoKT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0',
  'ZXh0KSk7Cn0KZnVuY3Rpb24gc2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJvbGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozk',
  'uoYnOwogIGNvbnN0IHRleHQ9W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHn',
  'kIbjgafnorroqo3vvJonLCdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZI',
  'djFaYXJXUFItZVlYRDlWRmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnXS5qb2luKCdcbicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3No',
  'YXJlP3RleHQ9JytlbmNvZGVVUklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOBp+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPj',
  'gafjgY/jgaDjgZXjgYTjgII8L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90',
  'ZXh0YXJlYT48L2xhYmVsPjxkaXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFyZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBu',
  'b3JlZmVycmVyIiBocmVmPSInK2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicrYnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsn',
  'PC9kaXY+Jyk7CiAgY29uc3QgZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRhcmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFj',
  'dGlvbj1jb3B5LWxpbmVdJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAg',
  'ICB0cnl7aWYoIWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdhdG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aW',
  'h+eroOOCkuOCs+ODlOODvOOBl+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n6YG4',
  '5oqe44GV44KM44Gf5paH56ug44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0K',
  'ZnVuY3Rpb24gY29uZmlybUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2Pjxi',
  'dXR0b24gdHlwZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpm',
  'dW5jdGlvbiB1cGxvYWQoaXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZ',
  'uumAgeaLheW9k+iAheOBq+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLnlLvlg4/vvIhQTkfvvI9KUEVH77yP',
  'V2ViUOODuzUgTULjgb7jgafvvIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2UvcG5nLGltYWdlL2pwZWcsaW1hZ2Uvd2Vi',
  'cCIgcmVxdWlyZWQ+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OCkuS/neWtmOOBmeOCizwvYnV0dG9uPjwv',
  'Zm9ybT5gKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5pbWFnZS5maWxlc1swXTsKICAgIGlmKCFm',
  'aWxlfHwhWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8fGZpbGUuc2l6ZT41MDAwMDAwKSB0aHJv',
  'dyBFcnJvcignNSBNQuS7peS4i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7CiAgICB0cnl7Y29uc3Qg',
  'Yml0bWFwPWF3YWl0IGNyZWF0ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Rocm93IEVycm9yKCfnlLvlg4/jgpLplovj',
  'gZHjgb7jgZvjgpPjgafjgZfjgZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9CiAgICBhd2FpdCB1cGRhdGluZyhhc3lu',
  'YygpPT57CiAgICAgIGNvbnN0IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICAgICAgY29uc3QgcmVhZGVyPW5ldyBG',
  'aWxlUmVhZGVyKCk7CiAgICAgICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3VsdCkuc3BsaXQoJywnKVsxXSk7CiAgICAg',
  'ICAgcmVhZGVyLm9uZXJyb3I9KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJykpOwogICAgICAg',
  'IHJlYWRlci5yZWFkQXNEYXRhVVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgbGV0IGJlZm9yZT1pdGVtOwogICAgICB3aGlsZSh0cnVlKXsKICAgICAgICBj',
  'b25zdCByZXN1bHQ9YXdhaXQgY2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxiYXNlNjQsYmVmb3JlLGFzV29ya2VyKCkp',
  'OwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/jgpLkv53lrZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47',
  'fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQuaXRlbSx7fSk7CiAgICAgICAgaWYoIWNob2ljZXMp',
  'cmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQuaXRlbSwn5pyA5paw44GuUVLnlLvlg4/jgpLkv53m',
  'jIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNpb246cmVzdWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAg',
  'ICAgIH0KICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZuumAgeeUqFFS44Kz44O844OJJyxpdGVtSW5mbyhp',
  'dGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAgY29uc3QgaGVhZGluZz1kaWFsb2cucXVlcnlTZWxl',
  'Y3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclJlYWQnLGl0ZW0uaWQpOwogICAgaWYoIWRpYWxv',
  'Zy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1',
  'ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK44G+44Gb44KT44CCJyk7CiAgICBjb25zdCBpbWc9',
  'ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+ODvOODiSc7CiAgICBpbWcuc3JjPSdkYXRhOicrcmVz',
  'dWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS5yZXBsYWNlV2l0aChp',
  'bWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnRl',
  'eHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2',
  'ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9n',
  'LmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2aW5nKWV2ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7',
  'CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2Rv',
  'bmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3RpZnk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOB',
  'rueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZuumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycs',
  'J+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAgY29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9z',
  'ZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBuYW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBj',
  'b25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8uZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0',
  'Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlTZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRl',
  'cn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVyQ2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0n',
  'cGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAgZm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlT',
  'ZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRv',
  'bikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0dGluZ3MtJykpe2F3YWl0IHVwZGF0ZVNldHRpbmco',
  'YnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWNjZXNzLWxpbmtzJyl7YXdhaXQgc2hvd0FjY2Vzc0xpbmtzKCk7cmV0dXJuO30KICBpZihuYW1lPT09',
  'J3NhbXBsZS1hZGQnKXthd2FpdCB1cGRhdGVTYW1wbGVEYXRhKCdhZGQnKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nc2FtcGxlLWRlbGV0ZScpewogICAgY29u',
  'ZmlybUFjdGlvbign44K144Oz44OX44Or44KS5YmK6ZmkJywnPHA+44K144Oz44OX44Or44Gu5L6d6aC844Go5bGl5q2044KS5YmK6Zmk44GX44G+44GZ44CC',
  'PC9wPicsJ+OCteODs+ODl+ODq+OCkuWJiumZpOOBmeOCiycsKCk9PnVwZGF0ZVNhbXBsZURhdGEoJ2RlbGV0ZScpKTsKICAgIHJldHVybjsKICB9CiAgaWYo',
  'bmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRpdChpdGVtKTtyZXR1cm47fQog',
  'IGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShpdGVtKTtyZXR1cm47fQogIGlmKG5h',
  'bWU9PT0ndXBsb2FkJyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VuZG8nKXsKICAgIGNvbnN0',
  'IHByZXZpb3VzPXVuZG9UYXJnZXQoaXRlbSk7CiAgICBpZihwcmV2aW91cyljb25maXJtQWN0aW9uKCfnirbmhYvjgpLmiLvjgZknLGAke2l0ZW1JbmZvKGl0',
  'ZW0pfTxwPuOAjCR7c3RhdGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn54q25oWL44KS5oi744GZJywoKT0+cHV0KHsuLi5pdGVt',
  'LHN0YXRlOnByZXZpb3VzfSwn54q25oWL44KS5oi744GX44G+44GX44GfJywndW5kbycsaXRlbSkpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J3No',
  'aXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfjgabjgY/j',
  'gaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09J3BhY2snKXthd2Fp',
  'dCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sJ+aiseWMhea4iOOBv+OBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0ZW0pO3JldHVybjt9CiAgY29u',
  'c3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL77yfJzpuYW1l',
  'PT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7llYblk4Hj',
  'ga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+44GZ44GL77yf',
  'JzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6',
  'bmV4dH0sYCR7c3RhdGVzW25leHRdfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBzaGVsbD1kb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rpb24gdXNlU25h',
  'cHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgc2V0dGluZ3NWZXJzaW9uPXJl',
  'c3VsdC52ZXJzaW9uOwogIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpy',
  'ZXN1bHQubG9nPz9bXX07Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dy',
  'ZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVz',
  'cz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZz',
  'ZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAgICAgIHJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQt',
  'YS5jcmVhdGVkKTsKICAgICAgY29uc3QgdXBkYXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1zKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVtcyl8fHNldHRp',
  'bmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lvbj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNPTi5zdHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9PUpTT04uc3Ry',
  'aW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVuY2VzLmxvZyk7CiAgICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYmZG9jdW1lbnQu',
  'YWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNoJylyZW5kZXIoKTsKICAgICAgZWxzZSBpZih1cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJlbmRlckNhcmRz',
  'KCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgfQogIH1jYXRjaChlcnJvcil7',
  'aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ/jgafjgY3jgb7jgZvjgpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfjgabjgY/jgaDj',
  'gZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJlc2hJblByb2dyZXNzPWZhbHNlO30KICBpZihtYW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0Q29udGVudCk7',
  'Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFjY291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9W107CiAgc2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbShMT0dJTl9T',
  'VE9SQUdFKTsKICB0cnl7bG9jYWxTdG9yYWdlLnJlbW92ZUl0ZW0oTE9HSU5fU1RPUkFHRSk7fWNhdGNoKGVycm9yKXt9CiAgaWYoZGlhbG9nLm9wZW4pZGlh',
  'bG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRl',
  'bj10cnVlOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdz',
  'bmFwc2hvdCcpOwogICAgYWNjb3VudD1yZXN1bHQucm9sZTtyb2xlPWFjY291bnQ7ZmlsdGVyPSdhbGwnOwogICAgcXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7',
  'bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vzc2lvblN0b3JhZ2Uuc2V0SXRlbShMT0dJTl9TVE9SQUdFLGtleSk7CiAgICB0cnl7',
  'bG9jYWxTdG9yYWdlLnNldEl0ZW0oTE9HSU5fU1RPUkFHRSxrZXkpO31jYXRjaChlcnJvcil7fQogICAgc2hlbGwuaGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1',
  'ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93',
  'KCkpOwogICAgcmVuZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgICByZXR1cm4gdHJ1ZTsKICB9Y2F0Y2goZXJyb3IpewogICAgc2lnbk91dCgpOwogICAg',
  'cmV0dXJuIGZhbHNlOwogIH0KfQpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9nb3V0JykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57aWYoIXNh',
  'dmluZyl7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7c2lnbk91dCgpO319KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5',
  'bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFtZXx8c2F2aW5nKXJldHVy',
  'bjsKICByb2xlPW5hbWU7ZmlsdGVyPSdhbGwnO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9w',
  'ZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJv',
  'ci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2',
  'ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihl',
  'dmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVu',
  'aW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlP',
  'cGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7',
  'CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChm',
  'cmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1',
  'bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24s',
  'Y2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJj',
  'ZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1jb25maWd1cmVkUGxhY2VzKCk7CiAgY29uc3Qgcm91dGVzPW9wdGlv',
  'bnMoW1snJywn55m66YCB5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBj',
  'b25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1B',
  'cnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVk',
  'LmdldChudW1iZXIpOwogICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZh',
  'dWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZh',
  'bHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlw',
  'ZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+Jwog',
  'ICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZ',
  'u+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1',
  'dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7',
  'CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVy',
  'KSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAg',
  'ICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJl',
  'bD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1l',
  'PSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUt',
  'bWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48L2xhYmVsPicrZm9ybUZpZWxkcyhbWyfpgIHmlpnjg5Hjgr/jg7zjg7PvvIjku7vmhI/vvIknLCdwYXR0ZXJu',
  'TmFtZScscGF5bG9hZC5wYXR0ZXJuTmFtZV1dKTsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3Vu',
  'dD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjjgpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1',
  'dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7mmI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonl',
  'pInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorjga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvj',
  'gpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0i',
  'c3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsKICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3p',
  'oLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsnIMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8',
  'L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQubWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZp',
  'bHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4nK3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4n',
  'KTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3Jv',
  'dXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBxdWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJh',
  'eS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFwKChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sn',
  'cS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPWNvbmZpZ3VyZWRNZXRob2Rz',
  'KHBsYWNlLnZhbHVlKS5tYXAodmFsdWU9Plt2YWx1ZSx2YWx1ZV0pOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+eZuumAgeaWueazleOC',
  'kumBuOaKniddLC4uLmNob2ljZXNdLHBsYWNlLnZhbHVlPT09c3VnZ2VzdGlvbj8uc3RvcmU/c3VnZ2VzdGlvbj8ubWV0aG9kOicnKTsKICAgIGlmKGNob2lj',
  'ZXMubGVuZ3RoPT09MSltZXRob2QudmFsdWU9Y2hvaWNlc1swXVswXTsKICB9OwogIGNvbnN0IHVwZGF0ZVBob3Rvcz0oKT0+ewogICAgY29uc3QgZ3JpZD1x',
  'dWFudGl0aWVzKCk7CiAgICBncmlkLmZvckVhY2goKHJvdyxpbmRleCk9PnsKICAgICAgY29uc3Qgc2VsZWN0PWZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKGlu',
  'ZGV4KzEpXTsKICAgICAgaWYoIXNlbGVjdClyZXR1cm47CiAgICAgIGNvbnN0IHBob3Rvcz1bLi4ubmV3IE1hcChwYXlsb2FkLml0ZW1zLmZsYXRNYXAoKGl0',
  'ZW0saSk9PnJvd1tpXT4wJiZpdGVtLnBob3RvVXJsP1tbaXRlbS5waG90b1VybCxpdGVtLmxhYmVsXV06W10pKV07CiAgICAgIGNvbnN0IGNob3Nlbj1waG90',
  'b3Muc29tZSgoW3VybF0pPT51cmw9PT1zZWxlY3QudmFsdWUpP3NlbGVjdC52YWx1ZTpwaG90b3NbMF0/LlswXT8/Jyc7CiAgICAgIHNlbGVjdC5pbm5lckhU',
  'TUw9b3B0aW9ucyhbWycnLCflhpnnnJ/jgarjgZcnXSwuLi5waG90b3NdLGNob3Nlbik7CiAgICB9KTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIo',
  'J2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdpbnB1dCcsZXZlbnQ9PntpZihldmVudC50YXJnZXQubmFtZT8uc3Rh',
  'cnRzV2l0aCgncS0nKSl1cGRhdGVQaG90b3MoKTt9KTsKICB1cGRhdGVNZXRob2RzKCk7dXBkYXRlUGhvdG9zKCk7CiAgaGFuZGxlRm9ybShhc3luYyBjdXJy',
  'ZW50PT57CiAgICBjb25zdCBudW1iZXJzPVsuLi5uZXcgRm9ybURhdGEoY3VycmVudCkuZ2V0QWxsKCdwYXJjZWwnKV0ubWFwKE51bWJlcik7CiAgICBjb25z',
  'dCBwaG90b3M9QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5mb3JtLmVsZW1lbnRzWydwaG90by0nKyhuKzEpXT8udmFs',
  'dWU/PycnKTsKICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2FydGVyeVNhdmUnLGZyYWdtZW50',
  'LHtudW1iZXJzLGFzc2lnbm1lbnQ6cXVhbnRpdGllcygpLHN0b3JlOnBsYWNlLnZhbHVlLG1ldGhvZDptZXRob2QudmFsdWUscGF0dGVybk5hbWU6Y3VycmVu',
  'dC5lbGVtZW50cy5wYXR0ZXJuTmFtZS52YWx1ZS50cmltKCkscGhvdG9zfSk7CiAgICAgIGNvbnN0IGNoYW5nZWRJZHM9bmV3IFNldChyZXN1bHQuY3JlYXRl',
  'ZC5tYXAoaXRlbT0+aXRlbS5pZCkpOwogICAgICBpdGVtcz1bLi4ucmVzdWx0LmNyZWF0ZWQsLi4uaXRlbXMuZmlsdGVyKGl0ZW09PiFjaGFuZ2VkSWRzLmhh',
  'cyhpdGVtLmlkKSldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogICAgICBmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7',
  'bGltaXQ9MjQ7CiAgICAgIGRpZFNhdmUocmVzdWx0LmNyZWF0ZWQubGVuZ3RoPydBcnRlcnnjga7nmbrpgIHkvp3poLzjgpInK3Jlc3VsdC5jcmVhdGVkLmxl',
  'bmd0aCsn5Lu255m76Yyy44GX44G+44GX44GfJzon6YG444KT44Gg6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZJyk7CiAgICAgIGNvbnN0IGFmdGVyPWF3',
  'YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICAgIGlmKGFmdGVyLmV4aXN0aW5nLmxlbmd0aD09PWFmdGVyLnBheWxvYWQucGFyY2VsQ291',
  'bnQpe3BlbmRpbmdJbXBvcnQ9bnVsbDtnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTt9CiAgICAgIHJlbmRlckFydGVyeUltcG9y',
  'dChmcmFnbWVudCxhZnRlcik7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBvcGVuSW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJv',
  'bGUhPT0nYWRtaW4nfHwhcGVuZGluZ0ltcG9ydHx8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGlmKHBlbmRpbmdJbXBvcnQuc291cmNlPT09J2FydGVyeScpe29w',
  'ZW5BcnRlcnlJbXBvcnQocGVuZGluZ0ltcG9ydC5mcmFnbWVudCk7cmV0dXJuO30KICBjb25zdCBkcmFmdD1wZW5kaW5nSW1wb3J0OwogIGlmKGRyYWZ0Lmxv',
  'YWRpbmcpcmV0dXJuOwogIGRyYWZ0LmxvYWRpbmc9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBzdWdnZXN0aW9uPWF3YWl0IGNhbGwoJ2luc3RydW1lbnRSb3V0',
  'ZScse3N0b3JlOmRyYWZ0LnN0b3JlLG1ldGhvZDpkcmFmdC5tZXRob2QscGF0dGVybk5hbWU6ZHJhZnQucGF0dGVybk5hbWV9KTsKICAgIGlmKHBlbmRpbmdJ',
  'bXBvcnQ9PT1kcmFmdCYmYWNjb3VudD09PSdhZG1pbicmJnJvbGU9PT0nYWRtaW4nJiYhZGlhbG9nLm9wZW4pZWRpdChudWxsLGRyYWZ0LHN1Z2dlc3Rpb24p',
  'OwogIH1jYXRjaChlcnJvcil7Zmxhc2goZXJyb3IubWVzc2FnZSk7fQogIGZpbmFsbHl7ZHJhZnQubG9hZGluZz1mYWxzZTt9Cn0KZnVuY3Rpb24gcmVhZElt',
  'cG9ydCh2YWx1ZSl7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25zdCBmcmFnbWVudD12YWx1ZS5zbGljZSgnYXJ0ZXJ5PScu',
  'bGVuZ3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOAgicpO3JldHVy',
  'bjt9CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQoZnJhZ21lbnQpKTsKICAgICAgaWYoIWRhdGF8fGRh',
  'dGEuc291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRhdGEuaXRlbXMpKXRocm93IEVycm9yKCdpbnZhbGlkJyk7',
  'CiAgICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9wZW5JbXBvcnQoKTsKICAgIH1jYXRjaChlcnJvcil7Zmxh',
  'c2goJ0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KICAgIHJldHVybjsKICB9CiAgaWYoIXZhbHVlPy5z',
  'dGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29k',
  'ZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklk',
  'IT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHk',
  'vp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIGNvbnN0IGhpbnQ9dmFsdWU9PnR5cGVvZiB2YWx1ZT09PSdzdHJpbmcnP3ZhbHVlLnRy',
  'aW0oKS5zbGljZSgwLDEwMCk6Jyc7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRhdGEuc291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxu',
  'YW1lOmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRhLnBsYXRmb3JtLAogICAgICBzdG9yZTpoaW50KGRhdGEuc3RvcmUpLG1ldGhvZDpoaW50KGRhdGEubWV0aG9k',
  'KSxwYXR0ZXJuTmFtZTpoaW50KGRhdGEucGF0dGVybk5hbWUpLHBob3RvVXJsOnNhZmVVcmwoZGF0YS5waG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwog',
  'IH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OA',
  'gicpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihhc3luYyAoe2hhc2h9KT0+ewogIGlmKGhhc2g/LnN0YXJ0c1dpdGgoJ2FjY2Vzcz0nKSl7',
  'CiAgICBjb25zdCB0b2tlbj1oYXNoLnNsaWNlKCdhY2Nlc3M9Jy5sZW5ndGgpOwogICAgaWYoIS9eW2EtejAtOV17NDB9JC8udGVzdCh0b2tlbil8fCFhd2Fp',
  'dCBzaWduSW4odG9rZW4pKWZsYXNoKCfjgqLjgq/jgrvjgrlVUkzjgYznhKHlirnjgafjgZnjgIInKTsKICAgIHJldHVybjsKICB9CiAgcmVhZEltcG9ydCho',
  'YXNoKTsKICBsZXQgc2F2ZWRLZXk9c2Vzc2lvblN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTsKICBpZighc2F2ZWRLZXkpe3RyeXtzYXZlZEtleT1s',
  'b2NhbFN0b3JhZ2UuZ2V0SXRlbShMT0dJTl9TVE9SQUdFKTt9Y2F0Y2goZXJyb3Ipe319CiAgaWYoc2F2ZWRLZXkpYXdhaXQgc2lnbkluKHNhdmVkS2V5KTsK',
  'fSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2li',
  'aWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48L2h0bWw+Cg=='
].join('');
