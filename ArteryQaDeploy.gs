const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes'];

function doGet() {
  return HtmlService.createHtmlOutput(Utilities.newBlob(Utilities.base64Decode(APP_HTML)).getDataAsString('UTF-8'))
    .setTitle('発送管理｜Artery連携検証')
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
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('合言葉が正しくありません。');
  const role = key === props.getProperty('QA_ADMIN_KEY') ? 'admin' : key === props.getProperty('QA_WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('合言葉が正しくありません。');
  const book = SpreadsheetApp.openById(props.getProperty('QA_ORDERS_DB'));
  return {role,orders:book.getSheetByName('発送依頼'),settings:book.getSheetByName('設定'),log:book.getSheetByName('更新履歴'),folder:props.getProperty('QA_QR_FOLDER')};
}
function view_(item,revision) {
  return {...item,qr:item.qr ? true : null,qrRevision:item.qrRevision??(item.qr?1:0),stateRevision:item.stateRevision??0,version:revision};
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
    const items=rows_(ctx.orders).map(([,version,json])=>view_(JSON.parse(json),version))
      .filter(item=>ctx.role==='admin'||item.state!=='cancelled');
    if(ctx.role!=='admin')return {role:ctx.role,items};
    const end=ctx.log.getLastRow();
    const start=Math.max(2,end-299);
    const log=end>=start?ctx.log.getRange(start,1,end-start+1,3).getValues().reverse().map(([at,role,text])=>({at,text:(role==='admin'?'管理者':'発送担当者')+' · '+text.trim()})):[];
    return {role:ctx.role,items,...settings,log};
  });
}
function settingsUpdate(key,version,input,before) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ設定を変更できます。');
  return locked_(()=>{
    const existing=settings_(ctx);
    if(before){
      const routes=defaultRoutes_();
      const current=existing.settings??{places:[...new Set(routes.map(r=>r.store))],methods:[...new Set(routes.map(r=>r.method))],routes};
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
      return {store:r.store,method:r.method,qrBy:r.qrBy,pack:r.pack};
    });
    if(new Set(routes.map(r=>JSON.stringify([r.store,r.method]))).size!==routes.length)throw Error('発送ルールが重複しています。');
    const updated={places,methods,routes};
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
function orderUpdate(key,version,input,operation,before) {
  const ctx=context_(key);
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
    }else if(before&&operation==='transition'&&old){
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
        store,method,location:text_(input.location??'',100,false),instructions:text_(input.instructions??'',1000,false),photoUrl,
        flow:{qrBy:rule.qrBy,pack:rule.pack},state:changed?'waiting':old.state,created:old?.created??TS(),qr:changed?null:old.qr,
        qrRevision:(old?.qrRevision??(old?.qr?1:0))+(changed&&old?1:0)};
    }else{
      if(!old||operation!=='transition')throw Error('発送依頼が見つかりません。');
      if(!STATE.includes(action))throw Error('無効なステータスです。');
      const canShip=old.state===(old.flow.pack?'packed':'waiting')&&(old.flow.qrBy==='none'||old.qr);
      const back={packed:'waiting',done:old.flow.pack?'packed':'waiting',notified:'done'};
      const allowed=ctx.role==='worker'
        ? (old.state==='waiting'&&old.flow.pack&&action==='packed')||(canShip&&action==='done')
        : (old.state==='done'&&action==='notified')||back[old.state]===action||(['waiting','packed'].includes(old.state)&&action==='cancelled');
      if(!allowed)throw Error('この操作は現在の状態では実行できません。');
      item={...old,state:action};
    }
    item.stateRevision=(old?.stateRevision??0)+(old&&old.state!==item.state?1:0);
    const result=writeOrder_(ctx,record,item);
    if(old?.qr&&item.qr!==old.qr)trash_(old.qr);
    audit_(ctx,item.code+' · '+(!old?'依頼登録':old.state===action?'依頼編集':old.state+' → '+action));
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
function qrUpload(key,id,version,mime,base64,before) {
  const ctx=context_(key);
  id_(id);
  if(!MIME.includes(mime)||typeof base64!=='string'||base64.length>Math.ceil(LIMIT_IMAGE/3)*4)throw Error('5 MB以下のPNG・JPEG・WebPを選んでください。');
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(!record||(!before&&record.version!==version))throw Error('依頼が更新されました。同期してから登録してください。');
    const item=record.item;
    if(item.flow.qrBy!==ctx.role||['notified','cancelled'].includes(item.state))throw Error('このQR画像を更新できません。');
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
function arteryRoute_(routes,payload) {
  const hints=[payload.method,payload.patternName].filter(Boolean);
  let candidates=routes.filter(r=>hints.includes(r.store)||hints.includes(r.method));
  for(const hint of hints){
    const subset=candidates.filter(r=>r.store===hint||r.method===hint);
    if(subset.length)candidates=subset;
    else return null;
  }
  return candidates.length===1?{store:candidates[0].store,method:candidates[0].method}:null;
}
function arteryDraft(key,fragment) {
  const ctx=arteryContext_(key), payload=arteryPayload_(fragment);
  return locked_(()=>{
    const {records,first}=arteryRecords_(ctx,payload);
    const routes=settings_(ctx).settings?.routes??defaultRoutes_();
    return {payload,existing:arterySummary_(records),assignment:first?.assignment??arteryDefaults_(payload),
      changed:!!first&&first.fingerprint!==arteryDigest_(JSON.stringify(payload)),suggestion:arteryRoute_(routes,payload)};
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
        store:route.store,method:route.method,location:'',instructions,photoUrl,flow:{qrBy:route.qrBy,pack:route.pack},
        state:'waiting',created:TS(),qr:null,external:{source:'artery',sourceOrderId:payload.sourceOrderId,parcelGroupId:payload.parcelGroupId,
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
  'PCFkb2N0eXBlIGh0bWw+CjxodG1sIGxhbmc9ImphIj48aGVhZD48bWV0YSBjaGFyc2V0PSJ1dGYtOCI+PHRpdGxlPueZuumAgeeuoeeQhjwvdGl0bGU+PHN0',
  'eWxlPip7Ym94LXNpemluZzpib3JkZXItYm94fWJvZHl7bWFyZ2luOjA7YmFja2dyb3VuZDojZjVmN2ZhO2NvbG9yOiMxMzI0M2E7Zm9udDoxNnB4LzEuNTUg',
  'c3lzdGVtLXVpLHNhbnMtc2VyaWZ9aGVhZGVye2JhY2tncm91bmQ6d2hpdGU7Ym9yZGVyLWJvdHRvbToxcHggc29saWQgI2RjZTRlYX0uYmFyLG1haW57bWF4',
  'LXdpZHRoOjExMjBweDttYXJnaW46YXV0bztwYWRkaW5nOjE0cHggMjBweH0uYmFyLC5oZWFkaW5nLC5saW5lLC5hY3Rpb25zLG5hdiwuZmlsdGVycywudG9v',
  'bHN7ZGlzcGxheTpmbGV4O2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6MTBweDtmbGV4LXdyYXA6d3JhcH0uYmFyLC5oZWFkaW5ne2p1c3RpZnktY29udGVudDpz',
  'cGFjZS1iZXR3ZWVufS5icmFuZHtmb250LXdlaWdodDo4NTA7Y29sb3I6IzEzMjQzYTt0ZXh0LWRlY29yYXRpb246bm9uZTtmb250LXNpemU6MS4yOHJlbX0u',
  'YnJhbmQgc21hbGwsLmJhZGdle2JhY2tncm91bmQ6I2U5ZjFmYTtib3JkZXItcmFkaXVzOjk5OXB4O3BhZGRpbmc6M3B4IDlweDtmb250LXNpemU6LjhyZW19',
  'Lm5vdGljZXtiYWNrZ3JvdW5kOiNmZmY3ZGY7Ym9yZGVyOjFweCBzb2xpZCAjZWFkOWEzO3BhZGRpbmc6MTBweCAxNHB4O2JvcmRlci1yYWRpdXM6MTBweDtm',
  'b250LXNpemU6Ljg4cmVtfWgxLGgyLHB7bWFyZ2luOjAgMCAxMHB4fWgxe2ZvbnQtc2l6ZTpjbGFtcCgxLjU1cmVtLDR2dywycmVtKX1oMntmb250LXNpemU6',
  'MS4ycmVtO292ZXJmbG93LXdyYXA6YW55d2hlcmV9YnV0dG9uLGlucHV0LHNlbGVjdCx0ZXh0YXJlYXtmb250OmluaGVyaXR9YnV0dG9uLGlucHV0LHNlbGVj',
  'dCx0ZXh0YXJlYXtib3JkZXI6MXB4IHNvbGlkICNhYWJhYzk7Ym9yZGVyLXJhZGl1czo5cHg7YmFja2dyb3VuZDp3aGl0ZTtjb2xvcjppbmhlcml0O3BhZGRp',
  'bmc6OHB4IDEycHg7bWluLWhlaWdodDo0NHB4fWJ1dHRvbntjdXJzb3I6cG9pbnRlcjtmb250LXdlaWdodDo3MDB9YnV0dG9uOmhvdmVye2JvcmRlci1jb2xv',
  'cjojMTI2MTY1fWJ1dHRvbjpmb2N1cy12aXNpYmxlLGlucHV0OmZvY3VzLXZpc2libGUsc2VsZWN0OmZvY3VzLXZpc2libGUsdGV4dGFyZWE6Zm9jdXMtdmlz',
  'aWJsZXtvdXRsaW5lOjNweCBzb2xpZCAjMzA2YmJhO291dGxpbmUtb2Zmc2V0OjJweH1idXR0b25bYXJpYS1wcmVzc2VkPXRydWVdLC5wcmltYXJ5e2NvbG9y',
  'OndoaXRlO2JhY2tncm91bmQ6IzEyNjE2NTtib3JkZXItY29sb3I6IzEyNjE2NX0uZGFuZ2Vye2NvbG9yOiM5ZDIzMjN9YnV0dG9uOmRpc2FibGVke29wYWNp',
  'dHk6LjU1O2N1cnNvcjpkZWZhdWx0fS5zdGF0c3tkaXNwbGF5OmdyaWQ7Z3JpZC10ZW1wbGF0ZS1jb2x1bW5zOnJlcGVhdCgzLDFmcik7Z2FwOjhweDttYXJn',
  'aW46MTJweCAwfS5zdGF0cyBidXR0b257dGV4dC1hbGlnbjpsZWZ0O2ZvbnQtc2l6ZTouODVyZW07cGFkZGluZzo4cHh9LnN0YXRzIHN0cm9uZ3tkaXNwbGF5',
  'OmJsb2NrO2ZvbnQtc2l6ZToxLjQ1cmVtfS5maWx0ZXJze21hcmdpbjoxMnB4IDB9LmZpbHRlcnMgaW5wdXR7ZmxleDoxO21pbi13aWR0aDoxODVweH0uY2Fy',
  'ZHN7ZGlzcGxheTpncmlkO2dyaWQtdGVtcGxhdGUtY29sdW1uczpyZXBlYXQoYXV0by1maXQsbWlubWF4KG1pbigxMDAlLDMyNXB4KSwxZnIpKTtnYXA6MTJw',
  'eH0uY2FyZCwuZW1wdHl7YmFja2dyb3VuZDp3aGl0ZTtib3JkZXI6MXB4IHNvbGlkICNkY2U0ZWE7Ym9yZGVyLXJhZGl1czoxNHB4O3BhZGRpbmc6MTZweH0u',
  'Y2FyZHttaW4td2lkdGg6MDtvdmVyZmxvdy13cmFwOmFueXdoZXJlfS5zdWJ0bGV7Y29sb3I6IzQ1NWM3Mztmb250LXNpemU6Ljg4cmVtfS5iYWRnZXMsLmFj',
  'dGlvbnN7bWFyZ2luLXRvcDoxMHB4fS53YWl0aW5ne2JhY2tncm91bmQ6I2ZmZjBjNztjb2xvcjojNjc0NTAwfS5wYWNrZWR7YmFja2dyb3VuZDojZDllZWZi',
  'O2NvbG9yOiMxNjQ0Njd9LmRvbmUsLm5vdGlmaWVke2JhY2tncm91bmQ6I2Q4ZjFlNztjb2xvcjojMDc1MjNkfS5jYW5jZWxsZWR7YmFja2dyb3VuZDojZWNl',
  'ZmYzO2NvbG9yOiM0ZDRmNTV9Lmluc3RydWN0aW9uc3t3aGl0ZS1zcGFjZTpwcmUtd3JhcDtiYWNrZ3JvdW5kOiNmMmY2ZmE7cGFkZGluZzo4cHg7Ym9yZGVy',
  'LXJhZGl1czo4cHg7bWFyZ2luLXRvcDo4cHh9LnRvb2xze21hcmdpbi10b3A6MTZweH1kaWFsb2d7Ym9yZGVyOjA7Ym9yZGVyLXJhZGl1czoxNXB4O3BhZGRp',
  'bmc6MThweDt3aWR0aDptaW4oOTR2dyw1NDBweCk7bWF4LWhlaWdodDo5MGR2aDtjb2xvcjppbmhlcml0fWRpYWxvZzo6YmFja2Ryb3B7YmFja2dyb3VuZDoj',
  'MTEyMjM4YTh9ZGlhbG9nIGltZ3tkaXNwbGF5OmJsb2NrO21heC13aWR0aDoxMDAlO21heC1oZWlnaHQ6NjJkdmg7b2JqZWN0LWZpdDpjb250YWluO21hcmdp',
  'bjoxMHB4IGF1dG99ZGlhbG9nIGZvcm17ZGlzcGxheTpncmlkO2dhcDoxMHB4fWxhYmVse2Rpc3BsYXk6Z3JpZDtnYXA6M3B4O2ZvbnQtd2VpZ2h0OjY1MH1s',
  'YWJlbCBpbnB1dCxsYWJlbCBzZWxlY3QsbGFiZWwgdGV4dGFyZWF7d2lkdGg6MTAwJTtmb250LXdlaWdodDo0MDB9LmNoZWNre2Rpc3BsYXk6ZmxleDthbGln',
  'bi1pdGVtczpjZW50ZXI7Z2FwOjhweH0uY2hlY2sgaW5wdXR7d2lkdGg6MjJweH0uZW50cnl7Ym9yZGVyLXRvcDoxcHggc29saWQgI2RjZTRlYTtwYWRkaW5n',
  'OjEwcHggMDt3aGl0ZS1zcGFjZTpwcmUtd3JhcDtvdmVyZmxvdy13cmFwOmFueXdoZXJlfS5lcnJvcntjb2xvcjojOWQyMzIzfSNzdGF0dXM6bm90KDplbXB0',
  'eSl7cG9zaXRpb246Zml4ZWQ7Ym90dG9tOjE0cHg7bGVmdDo1MCU7dHJhbnNmb3JtOnRyYW5zbGF0ZVgoLTUwJSk7YmFja2dyb3VuZDojMTMyNDNhO2NvbG9y',
  'OndoaXRlO3BhZGRpbmc6MTBweCAxOHB4O2JvcmRlci1yYWRpdXM6OHB4O3dpZHRoOm1heC1jb250ZW50O21heC13aWR0aDo5MHZ3O3BvaW50ZXItZXZlbnRz',
  'Om5vbmV9QG1lZGlhKG1heC13aWR0aDo2MDBweCl7LmJhcixtYWlue3BhZGRpbmc6MTBweCAxMnB4fS5iYXIgbmF2e3dpZHRoOjEwMCV9LmJhciBuYXYgYnV0',
  'dG9uLC5hY3Rpb25zIGJ1dHRvbntmbGV4OjF9LnN0YXRzIGJ1dHRvbntmb250LXNpemU6Ljc4cmVtfS5maWx0ZXJzIHNlbGVjdHtmbGV4OjF9LmNhcmR7cGFk',
  'ZGluZzoxM3B4fX0KLnBob3Rve2ZvbnQtc2l6ZTouODc1cmVtO21hcmdpbjotM3B4IDAgOHB4fS5waG90byBhe2NvbG9yOiMxMjU1OGN9LmNhcmQgZGV0YWls',
  'cyxkZXRhaWxzLmNhcmR7bWFyZ2luLXRvcDoxMnB4fXN1bW1hcnl7bWluLWhlaWdodDozOHB4O2N1cnNvcjpwb2ludGVyO2ZvbnQtd2VpZ2h0OjcwMH0KCi5w',
  'bGFjZXN7ZGlzcGxheTpmbGV4O2ZsZXgtd3JhcDp3cmFwO2dhcDo4cHg7bWFyZ2luOjEycHggMH0ucGxhY2VzIGJ1dHRvbntmbGV4Om5vbmV9LmNhdGFsb2d7',
  'bGlzdC1zdHlsZTpub25lO3BhZGRpbmc6MDttYXJnaW46MCAwIDEycHh9LmNhdGFsb2cgbGl7ZGlzcGxheTpmbGV4O2FsaWduLWl0ZW1zOmNlbnRlcjtnYXA6',
  'OHB4O3BhZGRpbmc6OHB4IDA7Ym9yZGVyLWJvdHRvbToxcHggc29saWQgI2RjZTRlYX0uY2F0YWxvZyBsaSBzcGFue2ZsZXg6MTtvdmVyZmxvdy13cmFwOmFu',
  'eXdoZXJlfS5zZXR0aW5ncy1yb3V0ZXN7bWFyZ2luLXRvcDoxMnB4fUBtZWRpYShtYXgtd2lkdGg6NzY3cHgpey5jYXJkc3tncmlkLXRlbXBsYXRlLWNvbHVt',
  'bnM6bWlubWF4KDAsMWZyKX19CiNjYXJkc3tncmlkLXRlbXBsYXRlLWNvbHVtbnM6bWlubWF4KDAsMWZyKX0KCltoaWRkZW5de2Rpc3BsYXk6bm9uZSFpbXBv',
  'cnRhbnR9I2xvZ2lue21heC13aWR0aDo0MDBweDttYXJnaW46MzBweCBhdXRvO2Rpc3BsYXk6Z3JpZDtnYXA6MTJweH0jc2hlbGwgLnRvb2xiYXJ7ZGlzcGxh',
  'eTpmbGV4O2dhcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyO2ZsZXgtd3JhcDp3cmFwO21hcmdpbi1ib3R0b206MThweH0uc2hhcmUtbGlua3tkaXNwbGF5Omlu',
  'bGluZS1mbGV4O2FsaWduLWl0ZW1zOmNlbnRlcjtwYWRkaW5nOjhweCAxNHB4O21pbi1oZWlnaHQ6NDRweDtiYWNrZ3JvdW5kOiMxMjYxNjU7Y29sb3I6d2hp',
  'dGU7Ym9yZGVyLXJhZGl1czo5cHg7Zm9udC13ZWlnaHQ6NzAwO3RleHQtZGVjb3JhdGlvbjpub25lfWZpZWxkc2V0e21pbi13aWR0aDowO2JvcmRlcjoxcHgg',
  'c29saWQgI2RjZTRlYTtib3JkZXItcmFkaXVzOjlweDtwYWRkaW5nOjEycHh9ZmllbGRzZXQgbGFiZWx7bWFyZ2luOjZweCAwfTwvc3R5bGU+PC9oZWFkPgo8',
  'Ym9keT48aGVhZGVyPjxkaXYgY2xhc3M9ImJhciI+PHN0cm9uZyBjbGFzcz0iYnJhbmQiPueZuumAgeeuoeeQhjwvc3Ryb25nPjxuYXYgaGlkZGVuIGFyaWEt',
  'bGFiZWw9IueUu+mdouWIh+OCiuabv+OBiCI+PGJ1dHRvbiBpZD0iYWRtaW4iPueuoeeQhuiAhTwvYnV0dG9uPjxidXR0b24gaWQ9IndvcmtlciI+55m66YCB',
  '5ouF5b2T6ICF44OT44Ol44O8PC9idXR0b24+PGJ1dHRvbiBpZD0ic2V0dGluZ3MiPuioreWumjwvYnV0dG9uPjwvbmF2PjwvZGl2PjwvaGVhZGVyPgo8bWFp',
  'bj48Zm9ybSBpZD0ibG9naW4iIGNsYXNzPSJjYXJkIj48aDE+55m66YCB566h55CG44Gr44Ot44Kw44Kk44OzPC9oMT48bGFiZWw+5ZCI6KiA6JGJPGlucHV0',
  'IG5hbWU9ImtleSIgdHlwZT0icGFzc3dvcmQiIGF1dG9jb21wbGV0ZT0iY3VycmVudC1wYXNzd29yZCIgcmVxdWlyZWQgbWF4bGVuZ3RoPSI2NCI+PC9sYWJl',
  'bD48YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPuODreOCsOOCpOODszwvYnV0dG9uPjxwIHJvbGU9ImFsZXJ0IiBjbGFzcz0iZXJyb3Ii',
  'PjwvcD48L2Zvcm0+CjxzZWN0aW9uIGlkPSJzaGVsbCIgaGlkZGVuPjxkaXYgY2xhc3M9InRvb2xiYXIiPjxzdHJvbmcgaWQ9ImFjdG9yIj48L3N0cm9uZz48',
  'YnV0dG9uIGlkPSJzeW5jIj7mnIDmlrDjgavjgZnjgos8L2J1dHRvbj48YnV0dG9uIGlkPSJsb2dvdXQiPuODreOCsOOCouOCpuODiDwvYnV0dG9uPjxzcGFu',
  'IGlkPSJzeW5jLXN0YXR1cyIgY2xhc3M9InN1YnRsZSIgYXJpYS1saXZlPSJwb2xpdGUiPjwvc3Bhbj48L2Rpdj48cCBjbGFzcz0ibm90aWNlIj5BcnRlcnnp',
  'gKPmkLrjga7mpJzoqLzlsILnlKjjgafjgZnjgILmnrbnqbrjga7llYblk4HjgaDjgZHjgafnorroqo3jgZfjgabjgY/jgaDjgZXjgYTjgII8L3A+PGRpdiBp',
  'ZD0iYXBwIj48L2Rpdj48L3NlY3Rpb24+PC9tYWluPgo8ZGl2IGlkPSJzdGF0dXMiIHJvbGU9InN0YXR1cyI+PC9kaXY+PGRpYWxvZyBpZD0iZGlhbG9nIiBh',
  'cmlhLWxhYmVsbGVkYnk9ImRpYWxvZy10aXRsZSI+PC9kaWFsb2c+CjxzY3JpcHQgdHlwZT0ibW9kdWxlIj5jb25zdCBzdG9yZXMgPSBbJ+OCu+ODluODs+OC',
  'pOODrOODluODsycsJ+ODleOCoeODn+ODquODvOODnuODvOODiCcsJ+ODreODvOOCveODsycsJ+ODneOCueODiOaKleWHvSddOwpjb25zdCBwbGF0Zm9ybXMg',
  'PSBbJ+ODoeODq+OCq+ODqicsJ+ODoeODq+OCq+ODqlNob3BzJywn44Ok44OV44Kq44KvJywn44Gd44Gu5LuWJ107CmNvbnN0IHN0YXRlcyA9IHt3YWl0aW5n',
  'OifmorHljIXlvoXjgaEnLHBhY2tlZDon5qKx5YyF5riI44G/Jyxkb25lOifnmbrpgIHmuIjjgb8nLG5vdGlmaWVkOifjg5Xjg6rjg57jgrXjgqTjg4jnmbrp',
  'gIHpgJrnn6XmuIjjgb8nLGNhbmNlbGxlZDon44Kt44Oj44Oz44K744OrJ307CmNvbnN0IHN0YXR1c2VzID0gWyd3YWl0aW5nJywncGFja2VkJywnZG9uZScs',
  'J25vdGlmaWVkJ107CmNvbnN0IGlzU2hpcHBlZCA9IGl0ZW0gPT4gWydkb25lJywnbm90aWZpZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKY29uc3QgaXNP',
  'cGVuID0gaXRlbSA9PiBbJ3dhaXRpbmcnLCdwYWNrZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKCgpjb25zdCBhcHAgPSBkb2N1bWVudC5xdWVyeVNlbGVj',
  'dG9yKCcjYXBwJyk7CmNvbnN0IGRpYWxvZyA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2cnKTsKY29uc3Qgbm90aWNlID0gZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI3N0YXR1cycpOwpjb25zdCByb2xlcyA9IFsnYWRtaW4nLCd3b3JrZXInLCdzZXR0aW5ncyddOwpjb25zdCB3b3JrZXJQcmV2aWV3PSgp',
  'PT5hY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSd3b3JrZXInOwpjb25zdCBkYXRlID0gbmV3IEludGwuRGF0ZVRpbWVGb3JtYXQoJ2phLUpQJyx7ZGF0ZVN0',
  'eWxlOidzaG9ydCcsdGltZVN0eWxlOidzaG9ydCd9KTsKbGV0IHBlbmRpbmdJbXBvcnQ9bnVsbDsKbGV0IGl0ZW1zPVtdLCByb2xlPSd3b3JrZXInLCBhY2Nv',
  'dW50PW51bGwsIGtleT0nJywgc2V0dGluZ3NWZXJzaW9uPTAsIHJlZnJlc2hJblByb2dyZXNzPWZhbHNlLCB3cml0ZVNlcXVlbmNlPTA7CmxldCBmaWx0ZXIg',
  'PSByb2xlID09PSAnYWRtaW4nID8gJ2FsbCcgOiAnb3BlbicsIHN0b3JlRmlsdGVyID0gJycsIHF1ZXJ5ID0gJycsIGxpbWl0ID0gMjQ7CmxldCBzYXZpbmcg',
  'PSBmYWxzZSwgbm90aWNlVGltZXI7CmNvbnN0IGVzYyA9IHZhbHVlID0+IFN0cmluZyh2YWx1ZSA/PyAnJykucmVwbGFjZSgvWyY8PiInXS9nLCBjID0+ICh7',
  'JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsKY29uc3QgYnRuID0gKGFjdGlvbixsYWJl',
  'bCxzdHlsZT0nJykgPT4gYDxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0iJHthY3Rpb259IiBjbGFzcz0iJHtzdHlsZX0iPiR7bGFiZWx9PC9i',
  'dXR0b24+YDsKY29uc3Qgb3B0aW9ucyA9ICh2YWx1ZXMsY3VycmVudCkgPT4gdmFsdWVzLm1hcCgoW3ZhbHVlLGxhYmVsXSkgPT4gYDxvcHRpb24gdmFsdWU9',
  'IiR7ZXNjKHZhbHVlKX0iICR7dmFsdWU9PT1jdXJyZW50PydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGxhYmVsKX08L29wdGlvbj5gKS5qb2luKCcnKTsKY29uc3Qg',
  'bm9ybWFsaXplID0gdmFsdWUgPT4gdmFsdWUubm9ybWFsaXplKCdORktDJykudG9Mb3dlckNhc2UoKTsKY29uc3QgbmVlZHNRciA9IGl0ZW0gPT4gaXNPcGVu',
  'KGl0ZW0pICYmIGl0ZW0uZmxvdy5xckJ5ICE9PSAnbm9uZScgJiYgIWl0ZW0ucXI7CmNvbnN0IGZpbHRlcnMgPSB7CiAgYWxsOlsn44GZ44G544GmJywgKCkg',
  'PT4gdHJ1ZV0sb3BlbjpbJ+acqueZuumAgeOBmeOBueOBpicsaXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2FpdGluZyxpPT5pLnN0YXRlPT09J3dhaXRp',
  'bmcnXSxwYWNrZWQ6W3N0YXRlcy5wYWNrZWQsaT0+aS5zdGF0ZT09PSdwYWNrZWQnXSwKICBkb25lOltzdGF0ZXMuZG9uZSxpPT5pLnN0YXRlPT09J2RvbmUn',
  'XSxub3RpZmllZDpbc3RhdGVzLm5vdGlmaWVkLGk9Pmkuc3RhdGU9PT0nbm90aWZpZWQnXSwKICBxcjpbJ1FS44Kz44O844OJ5pyq55m76YyyJyxuZWVkc1Fy',
  'XSwKICBub3RpZmljYXRpb246WyfnmbrpgIHpgJrnn6XmnKrlh6bnkIYnLGk9Pmkuc3RhdGU9PT0nZG9uZSddLGNhbmNlbGxlZDpbc3RhdGVzLmNhbmNlbGxl',
  'ZCxpPT5pLnN0YXRlPT09J2NhbmNlbGxlZCddCn07CmNvbnN0IHBvc3QgPSBpdGVtID0+IGl0ZW0uc3RvcmUgPT09ICfjg53jgrnjg4jmipXlh70nOwpjb25z',
  'dCBzYWZlVXJsID0gdmFsdWUgPT4gewogIHRyeSB7Y29uc3QgdXJsPW5ldyBVUkwodmFsdWUpO3JldHVybiBbJ2h0dHA6JywnaHR0cHM6J10uaW5jbHVkZXMo',
  'dXJsLnByb3RvY29sKT91cmwuaHJlZjonJzt9CiAgY2F0Y2h7cmV0dXJuICcnO30KfTsKY29uc3QgYmFkZ2VzID0gaXRlbSA9PiAnPHNwYW4gY2xhc3M9ImJh',
  'ZGdlIj4nKyhpdGVtLnFyPydRUueZu+mMsua4iOOBvyc6aXRlbS5mbG93LnFyQnk9PT0nbm9uZSc/J1FS5LiN6KaBJzonUVLmnKrnmbvpjLIgwrcgJytxclJv',
  'bGVzW2l0ZW0uZmxvdy5xckJ5XSkrJzwvc3Bhbj4nOwpjb25zdCBkZWZhdWx0cyA9ICgpID0+ICh7cGxhY2VzOlsuLi5zdG9yZXNdLG1ldGhvZHM6WyflroXm',
  'gKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nLCfjgobjgYbjg5HjgrHjg4Pj',
  'g4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10sbG9nOltdfSk7CmNvbnN0IHFyUm9sZXM9e2FkbWluOifnrqHnkIbogIUn',
  'LHdvcmtlcjon55m66YCB5ouF5b2T6ICFJyxub25lOifnmbvpjLLkuI3opoEnfTsKY29uc3QgZGVmYXVsdEZsb3c9c3RvcmU9PnN0b3JlPT09J+ODneOCueOD',
  'iOaKleWHvSc/e3FyQnk6J3dvcmtlcicscGFjazpmYWxzZX06e3FyQnk6J2FkbWluJyxwYWNrOnRydWV9Owpjb25zdCB3aXRoRmxvdz1pdGVtPT4oey4uLml0',
  'ZW0sZmxvdzppdGVtLmZsb3c/P3suLi5kZWZhdWx0RmxvdyhpdGVtLnN0b3JlKSwuLi4oaXRlbS5xclJlcXVpcmVkPT09ZmFsc2UmJiFwb3N0KGl0ZW0pP3tx',
  'ckJ5Oidub25lJ306e30pfX0pOwpjb25zdCBmbG93TGFiZWw9Zmxvdz0+Zmxvdy5wYWNrPyfmorHljIXmuIjjgb/jgpLntYznlLEnOifnm7TmjqXnmbrpgIHm',
  'uIjjgb8nOwpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnXSxbJ+WuheaApeS+vycs',
  'J+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJ10s',
  'WyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10KXS5mbGF0TWFwKChtZXRob2RzLGluZGV4',
  'KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4uLmRlZmF1bHRGbG93KHN0b3Jlc1tpbmRleF0pfSkpKTsKbGV0',
  'IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9OwpmdW5jdGlvbiBjYXJkKGl0ZW0pewogIGNvbnN0IGFjdGlvbnMg',
  'PSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2VsbGVkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSkpYWN0aW9ucy5w',
  'dXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m76YyyJykpOwoKICBpZihpdGVtLnFyKSBhY3Rpb25zLnB1c2go',
  'YnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xlPT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8ncHJpbWFyeSc6JycpKTsKICBpZihy',
  'b2xlPT09J3dvcmtlcicpewogICAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRlbS5mbG93LnBhY2spIGFjdGlvbnMucHVzaChidG4oJ3BhY2snLCfm',
  'orHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdwYWNrZWQnfHwoIWl0ZW0uZmxvdy5wYWNrJiZpc09wZW4oaXRlbSkpKSBh',
  'Y3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumAgeWujOS6hu+8iFFS5pyq55m76Yyy77yJPC9idXR0b24+JyA6IGJ0',
  'bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICB9ZWxzZSBpZihpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpewogICAg',
  'YWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nZG9uZScpIGFjdGlvbnMucHVzaChidG4oJ25vdGlmeScs',
  'J+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpdGVtLnN0YXRlIT09J3dhaXRpbmcnKSBhY3Rpb25zLnB1c2goYnRu',
  'KCd1bmRvJywn54q25oWL44KS5oi744GZJykpOwogICAgaWYoaXNPcGVuKGl0ZW0pKSBhY3Rpb25zLnB1c2goYnRuKCdjYW5jZWwnLCfjgq3jg6Pjg7Pjgrvj',
  'g6snLCdkYW5nZXInKSk7CiAgfQogIGNvbnN0IGNvbnRyb2xzPXdvcmtlclByZXZpZXcoKT9hY3Rpb25zLm1hcChodG1sPT5odG1sLmluY2x1ZGVzKCdkYXRh',
  'LWFjdGlvbj0icXIiJyk/aHRtbDpodG1sLnJlcGxhY2UoJzxidXR0b24nLCc8YnV0dG9uIGRpc2FibGVkJykpOmFjdGlvbnM7CiAgcmV0dXJuIGA8YXJ0aWNs',
  'ZSBjbGFzcz0iY2FyZCIgZGF0YS1pZD0iJHtpdGVtLmlkfSI+PGRpdiBjbGFzcz0ibGluZSI+PHNwYW4gY2xhc3M9ImJhZGdlICR7aXRlbS5zdGF0ZX0iPiR7',
  'c3RhdGVzW2l0ZW0uc3RhdGVdfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICAke2l0ZW0uZXh0',
  'ZXJuYWw/LnNvdXJjZT09PSdhcnRlcnknP2A8cCBjbGFzcz0ic3VidGxlIj5BcnRlcnkgJHtlc2MoaXRlbS5leHRlcm5hbC5zb3VyY2VPcmRlcklkKX0gwrcg',
  '6I2354mpICR7ZXNjKGl0ZW0uZXh0ZXJuYWwucGFyY2VsSWQpfTwvcD5gOicnfQogIDxoMj4ke2VzYyhpdGVtLm5hbWUpfTwvaDI+JHtzYWZlVXJsKGl0ZW0u',
  'cGhvdG9VcmwpP2A8cCBjbGFzcz0icGhvdG8iPjxhIGhyZWY9IiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfSIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0i',
  'bm9vcGVuZXIgbm9yZWZlcnJlciI+JHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9PC9hPjwvcD5gOiIifTxkaXY+JHtlc2MoaXRlbS5zdG9yZSl9IMK3',
  'ICR7ZXNjKGl0ZW0ubWV0aG9kKX08L2Rpdj48ZGl2IGNsYXNzPSJzdWJ0bGUiPiR7ZXNjKGl0ZW0ucGxhdGZvcm0pfSR7aXRlbS5sb2NhdGlvbiA/IGAgwrcg',
  '5L+d566h5aC05omAICR7ZXNjKGl0ZW0ubG9jYXRpb24pfWAgOiAnJ308L2Rpdj4KICAke2l0ZW0uaW5zdHJ1Y3Rpb25zID8gYDxwIGNsYXNzPSJpbnN0cnVj',
  'dGlvbnMiPiR7ZXNjKGl0ZW0uaW5zdHJ1Y3Rpb25zKX08L3A+YCA6ICcnfTxkaXYgY2xhc3M9ImJhZGdlcyI+JHtiYWRnZXMoaXRlbSl9PC9kaXY+PGRpdiBj',
  'bGFzcz0iYWN0aW9ucyI+JHtjb250cm9scy5qb2luKCcnKX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5jdGlvbiB2aXNpYmxlSXRlbXMoKXtyZXR1cm4gaXRl',
  'bXMuZmlsdGVyKGl0ZW09PnJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpO30KZnVuY3Rpb24gcmVuZGVyKCl7CiAgZm9yKGNvbnN0',
  'IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpOwogICAgdGFiLmhpZGRlbj1hY2NvdW50IT09',
  'J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1uYW1lKSk7CiAgfQogIGRvY3VtZW50LnF1ZXJ5U2Vs',
  'ZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PXdvcmtlclByZXZpZXcoKT8n55m66YCB5ouF5b2T6ICF44OT44Ol44O877yI6Zay6Kan44Gu44G/77yJJzph',
  'Y2NvdW50PT09J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRpbmdzJyl7cmVuZGVyU2V0dGluZ3MoKTty',
  'ZXR1cm47fQogIGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZScsJ3FyJywnbm90aWZpY2F0aW9u',
  'J106Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ2FsbCcsJ29wZW4nLC4uLmNvdW50',
  'ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOlsnb3BlbicsLi4uY291bnRlcktleXNdOwogIGFwcC5pbm5lckhUTUwgPSBgPGRpdiBjbGFzcz0iaGVh',
  'ZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumAgeOBmeOCi+WVhuWTgSd9PC9oMT4ke3JvbGU9PT0nYWRtaW4nP2J0bign',
  'YWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308L2Rpdj4KICA8ZGl2IGNsYXNzPSJzdGF0cyI+JHtjb3VudGVyS2V5cy5t',
  'YXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9IiR7a2V5fSIgYXJpYS1wcmVzc2VkPSIke2ZpbHRlcj09PWtleX0iPiR7',
  'ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIoZmlsdGVyc1trZXldWzFdKS5sZW5ndGh95Lu2PC9zdHJvbmc+PC9idXR0',
  'b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xlPSJncm91cCIgYXJpYS1sYWJlbD0i55m66YCB5YWIIj4ke1tbJycsJ+WF',
  'qOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFjZXMsLi4uaXRlbXMubWFwKGk9Pmkuc3RvcmUpXSldLm1hcCh2PT5bdix2',
  'XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJwbGFjZSIgZGF0YS1wbGFjZT0iJytlc2ModmFsdWUpKyciIGFyaWEtcHJl',
  'c3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8L2J1dHRvbj4nKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNsYXNzPSJm',
  'aWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxhYmVsPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgcGxhY2Vo',
  'b2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtlc2MocXVlcnkpfSI+PHNlbGVjdCBpZD0ic3RhdGUiIGFyaWEtbGFiZWw9',
  'IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tleSxmaWx0ZXJzW2tleV1bMF1dKSxmaWx0ZXIpfTwvc2VsZWN0PjwvZGl2',
  'PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9wPjxkaXYgaWQ9ImNhcmRzIiBjbGFzcz0iY2FyZHMiPjwv',
  'ZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+CmA7CiAgcmVuZGVyQ2FyZHMoKTsKfQpmdW5jdGlvbiByZW5kZXJTZXR0aW5ncygpewog',
  'IGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xhYmVsKyc8L2gyPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytw',
  'cmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8L3NwYW4+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXks',
  'aSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXksaSwn5YmK6ZmkJykrJzwvbGk+Jykuam9pbignJykrJzwvdWw+JytzZXR0aW5nQnV0dG9u',
  'KCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLm1hcCgocixpKT0+JzxsaT48',
  'c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+UVLvvJonK3FyUm9sZXNbci5xckJ5XSsnIO+8',
  'jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRl',
  'Jywncm91dGVzJyxpLCfliYrpmaQnKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5tYXAoZT0+JzxkaXYgY2xhc3M9',
  'ImVudHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsKICBhcHAuaW5uZXJIVE1MPSc8',
  'aDE+6Kit5a6aPC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMoJ21ldGhvZHMnLCfnmbrpgIHm',
  'lrnms5UnKSsnPC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844OrPC9oMj48cD7nmbrpgIHloLTm',
  'iYDjg7vmlrnms5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48dWwgY2xhc3M9ImNhdGFsb2ci',
  'Picrcm91dGVzKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/veWKoCcpKyc8L3NlY3Rpb24+',
  'PGRldGFpbHMgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVuY2VzLmxvZy5sZW5ndGgrJ+S7',
  'tu+8iTwvc3VtbWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2RldGFpbHM+JzsKfQpmdW5jdGlv',
  'biBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic2V0dGluZ3MtJythY3Rpb24r',
  'JyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5jdGlvbiB1cGRhdGVTZXR0aW5n',
  'KGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGJhc2U9cHJlZmVyZW5jZXM7CiAgY29uc3QgaW5kZXg9TnVt',
  'YmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1iYXNlW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumA',
  'geWgtOaJgCcsbWV0aG9kczon55m66YCB5pa55rOVJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNl',
  'cyc/J3N0b3JlJzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpOwogIGlmKGFjdGlv',
  'bj09PSdzZXR0aW5ncy1kZWxldGUnKXsKICAgIGNvbnN0IHRpdGxlPWtleT09PSdyb3V0ZXMnP2VudHJ5LnN0b3JlKycgwrcgJytlbnRyeS5tZXRob2Q6ZW50',
  'cnk7CiAgICBjb25zdCBjaGFuZ2VzPXtba2V5XTpsaXN0LmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KX07CiAgICBpZihrZXkhPT0ncm91dGVzJyljaGFuZ2Vz',
  'LnJvdXRlcz1iYXNlLnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlW2ZpZWxkXSE9PWVudHJ5KTsKICAgIGNvbmZpcm1BY3Rpb24obGFiZWwrJ+OCkuWJiumZ',
  'pCcsJzxwPicrZXNjKHRpdGxlKSsnPC9wPjxwPuaWsOimj+S+nemgvOOBrumBuOaKnuiCouOBqOWvvuW/nOODq+ODvOODq+OBi+OCieWkluOBl+OBvuOBmeOA',
  'gueZu+mMsua4iOOBv+OBruS+nemgvOOBq+OBr+S/neWtmOaZguOBruioreWumuOBjOaui+OCiuOBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnjgosnLCgpPT5w',
  'ZXJzaXN0KGNoYW5nZXMsbGFiZWwrJ+OCkuWJiumZpCDigJQgJyt0aXRsZSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByZXBsYWNlPXZhbHVlPT5pbmRl',
  'eDwwP1suLi5saXN0LHZhbHVlXTpsaXN0Lm1hcCgodixpKT0+aT09PWluZGV4P3ZhbHVlOnYpOwogIGlmKGtleT09PSdyb3V0ZXMnKXsKICAgIGlmKCFwcmVm',
  'ZXJlbmNlcy5wbGFjZXMubGVuZ3RofHwhcHJlZmVyZW5jZXMubWV0aG9kcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZuumAgeWgtOaJgOOBqOeZuumA',
  'geaWueazleOCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY3VycmVudD1lbnRyeT8/ZGVmYXVsdEZsb3cocHJlZmVyZW5jZXMu',
  'cGxhY2VzWzBdKTsKICAgIGNvbnN0IGZpZWxkcz1mb3JtRmllbGRzKFtbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxlbnRyeT8uc3RvcmUscHJlZmVyZW5jZXMu',
  'cGxhY2VzXSxbJ+eZuumAgeaWueazlScsJ21ldGhvZCcsZW50cnk/Lm1ldGhvZCxwcmVmZXJlbmNlcy5tZXRob2RzXV0pOwogICAgc2hvdyhlbnRyeT8n55m6',
  '6YCB44Or44O844Or44KS5aSJ5pu0Jzon55m66YCB44Or44O844Or44KS6L+95YqgJywnPGZvcm0+JytmaWVsZHMrJzxsYWJlbD5RUueZu+mMsuaLheW9kzxz',
  'ZWxlY3QgbmFtZT0icXJCeSI+JytvcHRpb25zKE9iamVjdC5lbnRyaWVzKHFyUm9sZXMpLGN1cnJlbnQucXJCeSkrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVs',
  'PuOCueODhuODvOOCv+OCueOBrumAsuOBv+aWuTxzZWxlY3QgbmFtZT0icGFjayI+JytvcHRpb25zKFtbJ3llcycsJ+aiseWMheW+heOBoSDihpIg5qKx5YyF',
  '5riI44G/IOKGkiDnmbrpgIHmuIjjgb8nXSxbJ25vJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb8nXV0sY3VycmVudC5wYWNrPyd5ZXMnOidubycp',
  'Kyc8L3NlbGVjdD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwog',
  'ICAgaGFuZGxlRm9ybShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgICAgaWYo',
  'bGlzdC5zb21lKChyLGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhvZCkpdGhyb3cgRXJyb3Io',
  'J+OBk+OBrue1hOOBv+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25zdCByb3V0ZT17Li4udmFs',
  'dWVzLHBhY2s6dmFsdWVzLnBhY2s9PT0neWVzJ307CiAgICAgIHJldHVybiBwZXJzaXN0KHtyb3V0ZXM6cmVwbGFjZShyb3V0ZSl9LCfnmbrpgIHjg6vjg7zj',
  'g6vjgpLkv53lrZgg4oCUICcrcm91dGUuc3RvcmUrJyDCtyAnK3JvdXRlLm1ldGhvZCk7CiAgICB9KTsKICAgIHJldHVybjsKICB9CiAgc2hvdyhsYWJlbCso',
  'ZW50cnk/J+OCkuWkieabtCc6J+OCkui/veWKoCcpLCc8Zm9ybT48bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InZhbHVlIiB2YWx1ZT0iJytlc2MoZW50',
  'cnkpKyciIHJlcXVpcmVkIG1heGxlbmd0aD0iMTAwIj48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KL',
  'PC9idXR0b24+PC9mb3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgY29uc3QgdmFsdWU9Zm9ybS5lbGVtZW50cy52YWx1ZS52YWx1ZS50cmltKCk7',
  'CiAgICBpZighdmFsdWV8fGxpc3Quc29tZSgodixpKT0+aSE9PWluZGV4JiZ2PT09dmFsdWUpKXRocm93IEVycm9yKCfmnKrnmbvpjLLjga7lkI3np7DjgpLl',
  'haXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IHJvdXRlcz1lbnRyeT9iYXNlLnJvdXRlcy5tYXAocj0+cltmaWVsZF09PT1lbnRyeT97',
  'Li4ucixbZmllbGRdOnZhbHVlfTpyKTpiYXNlLnJvdXRlczsKICAgIHJldHVybiBwZXJzaXN0KHtba2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVs',
  'KyfjgpLkv53lrZgg4oCUICcrdmFsdWUpOwogIH0pOwp9CgpmdW5jdGlvbiByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVy',
  'eS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlzaWJsZUl0ZW1zKCkuZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZp',
  'bHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3JlKSYmbm9ybWFsaXplKGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKTsKICBk',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0',
  'b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGltaXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLl',
  'vZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZv',
  'dW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOihqOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcn',
  'Owp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNl',
  'VGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDApOwp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3Bl',
  'biA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwv',
  'aDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNsYXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVu',
  'KSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7cmV0dXJuIGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVt',
  'LmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZvcm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVs',
  'LG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2VzP2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2Vz',
  'Lm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIke25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIk',
  'e25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywnbWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08',
  'L2xhYmVsPmApLmpvaW4oJycpO30KZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0KXsKICBjb25zdCB4PWl0ZW18fGRyYWZ0fHx7fTsKICBpZighaXRlbSYmIXBy',
  'ZWZlcmVuY2VzLnJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumAgeODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOB',
  'leOBhOOAgicpOwogIGNvbnN0IGxvY2F0aW9ucz1bLi4ubmV3IFNldChbLi4ucHJlZmVyZW5jZXMucm91dGVzLm1hcChyPT5yLnN0b3JlKSwuLi4oaXRlbT8u',
  'c3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBjb25zdCBtYXRjaGluZz1kcmFmdD9wcmVmZXJlbmNlcy5yb3V0ZXMuZmlsdGVyKHI9PnIubWV0aG9kPT09',
  'ZHJhZnQubWV0aG9kKTpbXTsKICBjb25zdCBzdWdnZXN0ZWQ9bWF0Y2hpbmcubGVuZ3RoPT09MT9tYXRjaGluZ1swXS5zdG9yZTp1bmRlZmluZWQ7CiAgc2hv',
  'dyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHkvp3p',
  'oLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7lh7rojbfnlarlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJZCl9',
  'JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQubWV0aG9kKTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMoW1sn',
  '5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9w',
  'bGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oZHJhZnQ/LnBsYXRmb3JtP1tkcmFmdC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumA',
  'geWgtOaJgCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVkP1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfn',
  'mbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxb',
  'J+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUi',
  'PjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJPHRleHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dz',
  'PSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48L2xhYmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d',
  '5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBt',
  'ZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhvZF0nKTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09',
  'aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/aXRlbS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFj',
  'ZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNvbnN0IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cu',
  'cXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250ZW50PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFi',
  'ZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2VzPXByZWZlcmVuY2VzLnJvdXRlcy5maWx0ZXIocj0+',
  'ci5zdG9yZT09PXBsYWNlLnZhbHVlKS5tYXAocj0+ci5tZXRob2QpOwogICAgaWYoZHJhZnQmJmNob2ljZXMubGVuZ3RoPjEmJiFjaG9pY2VzLmluY2x1ZGVz',
  'KGRyYWZ0Lm1ldGhvZCkpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3RvcmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRl',
  'bS5tZXRob2QpOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5uZXcgU2V0KGNob2ljZXMpXS5tYXAodj0+W3Ysdl0pLGl0ZW0/LnN0b3JlPT09',
  'cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6ZHJhZnQ/Lm1ldGhvZCk7CiAgICBzaG93RmxvdygpOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hh',
  'bmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxzaG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVt',
  'KSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+',
  'ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZvcm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1',
  'ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1tZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8',
  'fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9yKCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaW',
  'ueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93IEVy',
  'cm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3lrprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZh',
  'bHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMucGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1Vy',
  'bCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDjgaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAg',
  'IGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRlbS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNv',
  'bnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDppdGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5z',
  'dGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93',
  'KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3',
  'YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVt',
  'LHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m66YCB',
  '5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1wb3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlz',
  'dG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgaWYoaXRlbSlhd2FpdCBzYXZlRWRpdChpdGVtLHZhbHVlcyk7CiAgICBlbHNlIGF3YWl0IHB1',
  'dChuZXh0LCfnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVy',
  'PScnO3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9n',
  'LnF1ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnRE',
  'ZWZhdWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScp',
  'OwogICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdh',
  'aXQgaGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3IpewogICAgICBjb25zdCBtZXNzYWdlPWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7j',
  'gZfjgZ/jgIInOwogICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9bWVzc2FnZTsKICAgICAg',
  'ZWxzZSBmbGFzaChtZXNzYWdlKTsKICAgIH0KICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhv',
  'ZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5k',
  'bGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7j',
  'gZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9n',
  'LmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVT',
  'ZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQpjb25zdCBmaWVsZExhYmVscz17Y29kZTon5ZWG5ZOBSUQn',
  'LG5hbWU6J+WVhuWTgeWQjScscGxhdGZvcm06J+iyqeWjsuWFiCcsc3RvcmU6J+eZuumAgeWgtOaJgCcsbWV0aG9kOifnmbrpgIHmlrnms5UnLAogIGxvY2F0',
  'aW9uOifkv53nrqHloLTmiYAnLGluc3RydWN0aW9uczon55m66YCB44Oh44OiJyxwaG90b1VybDon5ZWG5ZOB5YaZ55yfVVJMJyxyb3V0ZTon55m66YCB44Or',
  '44O844Or44O744K544OG44O844K/44K544O7UVLnlLvlg48nLAogIHBsYWNlczon55m66YCB5aC05omA5LiA6KanJyxtZXRob2RzOifnmbrpgIHmlrnms5Xk',
  'uIDopqcnLHJvdXRlczon55m66YCB44Or44O844Or5LiA6KanJyxxcjonUVLnlLvlg48nfTsKZnVuY3Rpb24gY29uZmxpY3RDaG9pY2VzKGZpZWxkcyxsYXRl',
  'c3QsbWluZSl7CiAgY29uc3Qgc2VjdGlvbj1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdzZWN0aW9uJyk7CiAgY29uc3QgZGVzY3JpYmU9dmFsdWU9PnZhbHVl',
  'PT1udWxsfHx2YWx1ZT09PScnPyfvvIjnqbrmrITvvIknOkFycmF5LmlzQXJyYXkodmFsdWUpCiAgICA/dmFsdWUubWFwKHJvdz0+dHlwZW9mIHJvdz09PSdv',
  'YmplY3QnP3Jvdy5zdG9yZSsnIC8gJytyb3cubWV0aG9kKycgLyAnK3FyUm9sZXNbcm93LnFyQnldKycgLyAnK2Zsb3dMYWJlbChyb3cpOnJvdykuam9pbign',
  '44CBJykKICAgIDpTdHJpbmcodmFsdWUpOwogIHNlY3Rpb24uaW5uZXJIVE1MPSc8aDM+5Yil44Gu56uv5pyr44Gn5pu05paw44GV44KM44G+44GX44GfPC9o',
  'Mz48cD7poIXnm67jgZTjgajjgavmrovjgZnlhoXlrrnjgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgII8L3A+JwogICAgK2ZpZWxkcy5tYXAoZmllbGQ9Pic8',
  'bGFiZWw+JytmaWVsZExhYmVsc1tmaWVsZF0KICAgICAgKyc8c2VsZWN0PjxvcHRpb24gdmFsdWU9ImxhdGVzdCI+5pyA5paw44KS5q6L44GZPC9vcHRpb24+',
  'PG9wdGlvbiB2YWx1ZT0ibWluZSI+6Ieq5YiG44Gu5aSJ5pu044KS6YGp55SoPC9vcHRpb24+PC9zZWxlY3Q+PC9sYWJlbD4nCiAgICAgICsoZmllbGQ9PT0n',
  'cm91dGUnPyc8cCBjbGFzcz0ic3VidGxlIj7oh6rliIbjga7nmbrpgIHjg6vjg7zjg6vjgpLpgannlKjjgZnjgovjgajmorHljIXlvoXjgaHjgavmiLvjgorj',
  'gIHnmbvpjLLmuIjjgb9RUuOBr+ino+mZpOOBleOCjOOBvuOBmeOAgjwvcD4nCiAgICAgICAgOmZpZWxkPT09J3FyJz8nPHAgY2xhc3M9InN1YnRsZSI+5pyA',
  '5paw44GuUVLnlLvlg4/jgajjgIHku4rlm57pgbjjgpPjgaDnlLvlg4/jga7jganjgaHjgonjgpLmrovjgZnjgYvpgbjmip7jgZfjgb7jgZnjgII8L3A+Jwog',
  'ICAgICAgIDonPHAgY2xhc3M9InN1YnRsZSI+5pyA5paw77yaJytlc2MoZGVzY3JpYmUobGF0ZXN0W2ZpZWxkXSkpKyc8YnI+6Ieq5YiG77yaJytlc2MoZGVz',
  'Y3JpYmUobWluZVtmaWVsZF0pKSsnPC9wPicpKS5qb2luKCcnKQogICAgKyc8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJidXR0b24iPumBuOaKnuOC',
  'kumBqeeUqDwvYnV0dG9uPic7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLmJlZm9yZShzZWN0aW9uKTsKICBzZWN0aW9uLnF1ZXJ5U2VsZWN0',
  'b3IoJ3NlbGVjdCcpLmZvY3VzKCk7CiAgcmV0dXJuIG5ldyBQcm9taXNlKHJlc29sdmU9PnsKICAgIGNvbnN0IGRpc21pc3NlZD0oKT0+e3NlY3Rpb24ucmVt',
  'b3ZlKCk7cmVzb2x2ZShudWxsKTt9OwogICAgZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQse29uY2U6dHJ1ZX0pOwogICAgc2Vj',
  'dGlvbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKS5vbmNsaWNrPSgpPT57CiAgICAgIGNvbnN0IGNob2ljZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5zZWN0',
  'aW9uLnF1ZXJ5U2VsZWN0b3JBbGwoJ3NlbGVjdCcpXS5tYXAoKHNlbGVjdCxpbmRleCk9PltmaWVsZHNbaW5kZXhdLHNlbGVjdC52YWx1ZV0pKTsKICAgICAg',
  'ZGlhbG9nLnJlbW92ZUV2ZW50TGlzdGVuZXIoJ2Nsb3NlJyxkaXNtaXNzZWQpOwogICAgICBzZWN0aW9uLnJlbW92ZSgpOwogICAgICByZXNvbHZlKGNob2lj',
  'ZXMpOwogICAgfTsKICB9KTsKfQpjb25zdCBjaGFuZ2VkRmllbGRzPShiYXNlLHZhbHVlcyk9Pk9iamVjdC5mcm9tRW50cmllcyhPYmplY3QuZW50cmllcyh2',
  'YWx1ZXMpLmZpbHRlcigoW2ZpZWxkLHZhbHVlXSk9PkpTT04uc3RyaW5naWZ5KGJhc2VbZmllbGRdPz8nJykhPT1KU09OLnN0cmluZ2lmeSh2YWx1ZT8/Jycp',
  'KSk7CmFzeW5jIGZ1bmN0aW9uIGNvbW1pdChjaGFuZ2VzLHRleHQsYmFzZSl7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhiYXNlLGNoYW5nZXMpOwog',
  'IGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGxldCBiZWZvcmU9T2JqZWN0LmZyb21FbnRyaWVzKE9iamVjdC5rZXlzKHBhdGNoKS5tYXAoZmllbGQ9',
  'PltmaWVsZCxiYXNlW2ZpZWxkXV0pKTsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNwb25zZT1hd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScs',
  'c2V0dGluZ3NWZXJzaW9uLHBhdGNoLGJlZm9yZSk7CiAgICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIHNldHRpbmdzVmVyc2lvbj1yZXNw',
  'b25zZS52ZXJzaW9uOwogICAgICAgIHByZWZlcmVuY2VzPXsuLi5wcmVmZXJlbmNlcywuLi5yZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygp',
  'LHRleHR9LC4uLnByZWZlcmVuY2VzLmxvZ119OwogICAgICAgIGRpZFNhdmUoT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD90ZXh0OifmnIDmlrDjga7oqK3l',
  'rprjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2lj',
  'ZXMocmVzcG9uc2UuY29uZmxpY3RzLHJlc3BvbnNlLnNldHRpbmdzLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3Qg',
  'ZmllbGQgb2YgcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRlc3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAg',
  'ICAgICAgYmVmb3JlW2ZpZWxkXT1yZXNwb25zZS5zZXR0aW5nc1tmaWVsZF07CiAgICAgIH0KICAgIH0KICB9KTsKfQphc3luYyBmdW5jdGlvbiBzYXZlRWRp',
  'dChpdGVtLHZhbHVlcyl7CiAgY29uc3Qge2Zsb3csLi4uZWRpdGFibGV9PXZhbHVlczsKICBjb25zdCBwYXRjaD1jaGFuZ2VkRmllbGRzKGl0ZW0sZWRpdGFi',
  'bGUpOwogIGxldCBiZWZvcmU9ey4uLml0ZW19OwogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIHdoaWxlKHRydWUpewogICAgICBjb25zdCByZXNw',
  'b25zZT1hd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHBhdGNofSwnZWRpdCcsYmVmb3JlKTsKICAgICAgaWYoIXJl',
  'c3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgYWNjZXB0SXRlbShyZXNwb25zZSxPYmplY3Qua2V5cyhwYXRjaCkubGVuZ3RoPyfnmbrpgIHkvp3poLzjgpLm',
  'm7TmlrDjgZfjgb7jgZfjgZ8nOifmnIDmlrDjga7lhoXlrrnjgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTsKICAgICAgICByZXR1cm47CiAgICAgIH0KICAgICAg',
  'Y29uc3QgZmllbGRzPXJlc3BvbnNlLmNvbmZsaWN0cy5pbmNsdWRlcygncm91dGUnKT9yZXNwb25zZS5jb25mbGljdHMuZmlsdGVyKGZpZWxkPT5maWVsZCE9',
  'PSdzdG9yZScmJmZpZWxkIT09J21ldGhvZCcpOnJlc3BvbnNlLmNvbmZsaWN0czsKICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMo',
  'ZmllbGRzLHJlc3BvbnNlLml0ZW0scGF0Y2gpOwogICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgIGZvcihjb25zdCBmaWVsZCBvZiBmaWVsZHMpewog',
  'ICAgICAgIGlmKGZpZWxkPT09J3JvdXRlJyl7CiAgICAgICAgICBpZihjaG9pY2VzLnJvdXRlPT09J2xhdGVzdCcpe2RlbGV0ZSBwYXRjaC5zdG9yZTtkZWxl',
  'dGUgcGF0Y2gubWV0aG9kO30KICAgICAgICAgIGVsc2Uge3BhdGNoLnN0b3JlPWVkaXRhYmxlLnN0b3JlO3BhdGNoLm1ldGhvZD1lZGl0YWJsZS5tZXRob2Q7',
  'fQogICAgICAgICAgZm9yKGNvbnN0IG5hbWUgb2YgWydzdG9yZScsJ21ldGhvZCcsJ3N0YXRlJywnc3RhdGVSZXZpc2lvbicsJ3FyUmV2aXNpb24nXSliZWZv',
  'cmVbbmFtZV09cmVzcG9uc2UuaXRlbVtuYW1lXTsKICAgICAgICB9ZWxzZXsKICAgICAgICAgIGlmKGNob2ljZXNbZmllbGRdPT09J2xhdGVzdCcpZGVsZXRl',
  'IHBhdGNoW2ZpZWxkXTsKICAgICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2UuaXRlbVtmaWVsZF07CiAgICAgICAgfQogICAgICB9CiAgICB9CiAgfSk7',
  'Cn0KZnVuY3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewogIGl0ZW1zPVtpdGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRlbS5pZCldLnNvcnQo',
  'KGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNhdmUodGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxvcGVyYXRpb249J3Ry',
  'YW5zaXRpb24nLGJlZm9yZSl7CiAgaWYob3BlcmF0aW9uPT09J3RyYW5zaXRpb24nKXsKICAgIHRyeXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+',
  'YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uLHtpZDppdGVtLmlkLHN0YXRlOml0ZW0uc3RhdGV9LG9wZXJhdGlvbixi',
  'ZWZvcmUpLHRleHQpKTsKICAgIH1jYXRjaChlcnJvcil7CiAgICAgIGlmKGVycm9yLm1lc3NhZ2UuaW5jbHVkZXMoJ+aTjeS9nOOBl+ebtOOBl+OBpuOBj+OB',
  'oOOBleOBhCcpKXsKICAgICAgICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICAgICAgICBhd2FpdCBzeW5jKHRydWUpOwogICAgICB9CiAgICAg',
  'IHRocm93IGVycm9yOwogICAgfQogIH1lbHNlIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0',
  'ZW0udmVyc2lvbj8/MCxpdGVtLG9wZXJhdGlvbiksdGV4dCkpOwp9CmZ1bmN0aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRsZT1yb2xlPT09J2Fk',
  'bWluJz8n55m66YCB5L6d6aC8Jzon55m66YCB5a6M5LqGJzsKICBjb25zdCB0ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSxpdGVtLnN0b3Jl',
  'KycgwrcgJytpdGVtLm1ldGhvZCwn55m66YCB566h55CG44Gn56K66KqN77yaJywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mvcy9BS2Z5Y2J6',
  'VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9pbignXG4nKTsKICBj',
  'b25zdCBsaW5rPSdodHRwczovL2xpbmUubWUvUi9zaGFyZT90ZXh0PScrZW5jb2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJTkXjgaflhbHmnIkn',
  'LCc8cD5MSU5F44Gn6YCB5L+h5YWI44KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8dGV4dGFyZWEgcm93',
  'cz0iNiIgcmVhZG9ubHk+Jytlc2ModGV4dCkrJzwvdGV4dGFyZWE+PC9sYWJlbD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0ic2hhcmUtbGluayIg',
  'dGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciIgaHJlZj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwvYT4nK2J0bignY29w',
  'eS1saW5lJywn5paH56ug44KS44Kz44OU44O8JykrJzwvZGl2PicpOwogIGNvbnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0ZXh0YXJlYScpOwog',
  'IGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1hY3Rpb249Y29weS1saW5lXScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYygpPT57CiAgICBm',
  'aWVsZC5mb2N1cygpO2ZpZWxkLnNlbGVjdCgpOwogICAgdHJ5e2lmKCFkb2N1bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5hdmlnYXRvci5jbGlw',
  'Ym9hcmQud3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfmlofnq6DjgpLjgrPjg5Tjg7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFsb2cucXVlcnlTZWxl',
  'Y3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9J+mBuOaKnuOBleOCjOOBn+aWh+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOBp+OCs+ODlOODvOOB',
  'l+OBpuOBj+OBoOOBleOBhOOAgic7fQogIH0pOwp9CmZ1bmN0aW9uIGNvbmZpcm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVyKXsKICBzaG93KHRp',
  'dGxlLGA8Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9idXR0b24+PC9mb3Jt',
  'PmApOwogIGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0KZnVuY3Rpb24gdXBsb2FkKGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0nd29ya2VyJz8n566h',
  '55CG6ICF44Gr5rih44GZUVLjgpLnmbvpjLInOifnmbrpgIHmi4XlvZPogIXjgavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8oaXRlbSl9PGZvcm0+',
  'PGxhYmVsPlFS55S75YOP77yIUE5H77yPSlBFR++8j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9ImltYWdlIiBhY2NlcHQ9',
  'ImltYWdlL3BuZyxpbWFnZS9qcGVnLGltYWdlL3dlYnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7n',
  'lLvlg4/jgpLkv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBmaWxlPWZvcm0uZWxl',
  'bWVudHMuaW1hZ2UuZmlsZXNbMF07CiAgICBpZighZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhmaWxl',
  'LnR5cGUpfHxmaWxlLnNpemU+NTAwMDAwMCkgdGhyb3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OCkumBuOOCk+OBp+OB',
  'j+OBoOOBleOBhOOAgicpOwogICAgdHJ5e2NvbnN0IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xvc2UoKTt9CiAgICBj',
  'YXRjaHt0aHJvdyBFcnJvcign55S75YOP44KS6ZaL44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE',
  '44CCJyk7fQogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0',
  'KT0+ewogICAgICAgIGNvbnN0IHJlYWRlcj1uZXcgRmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUoU3RyaW5nKHJlYWRl',
  'ci5yZXN1bHQpLnNwbGl0KCcsJylbMV0pOwogICAgICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiqreOBv+i+vOOCgeOB',
  'vuOBm+OCk+OBp+OBl+OBn+OAgicpKTsKICAgICAgICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGxldCBiZWZvcmU9aXRl',
  'bTsKICAgICAgd2hpbGUodHJ1ZSl7CiAgICAgICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0udmVyc2lvbixmaWxl',
  'LnR5cGUsYmFzZTY0LGJlZm9yZSk7CiAgICAgICAgaWYoIXJlc3VsdC5jb25mbGljdHMpe2FjY2VwdEl0ZW0ocmVzdWx0LCdRUueUu+WDj+OCkuS/neWtmOOB',
  'l+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgY29uc3QgY2hvaWNlcz1hd2FpdCBjb25mbGljdENob2ljZXMoWydxciddLHJlc3VsdC5pdGVtLHt9KTsK',
  'ICAgICAgICBpZighY2hvaWNlcylyZXR1cm47CiAgICAgICAgaWYoY2hvaWNlcy5xcj09PSdsYXRlc3QnKXthY2NlcHRJdGVtKHJlc3VsdC5pdGVtLCfmnIDm',
  'lrDjga5RUueUu+WDj+OCkuS/neaMgeOBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgICAgICAgYmVmb3JlPXsuLi5iZWZvcmUscXJSZXZpc2lvbjpyZXN1bHQu',
  'aXRlbS5xclJldmlzaW9ufTsKICAgICAgfQogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gaW1hZ2UoaXRlbSl7CiAgc2hvdygn55m66YCB55SoUVLj',
  'grPjg7zjg4knLGl0ZW1JbmZvKGl0ZW0pKyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD4nKTsKICBjb25zdCBoZWFk',
  'aW5nPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyUmVhZCcsaXRl',
  'bS5pZCk7CiAgICBpZighZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsKICAgIGlmKCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcn',
  'LCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/jgYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPj',
  'gIInKTsKICAgIGNvbnN0IGltZz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdpbWcnKTsKICAgIGltZy5hbHQ9J+eZuumAgeeUqFFS44Kz44O844OJJzsKICAg',
  'IGltZy5zcmM9J2RhdGE6JytyZXN1bHQubWltZSsnO2Jhc2U2NCwnK3Jlc3VsdC5iYXNlNjQ7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3Rh',
  'dHVzXScpLnJlcGxhY2VXaXRoKGltZyk7CiAgfWNhdGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcuaXNDb25uZWN0ZWQpe2RpYWxvZy5xdWVyeVNlbGVjdG9y',
  'KCdbcm9sZT1zdGF0dXNdJykudGV4dENvbnRlbnQ9Jyc7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7',
  'fQogIH0KfQpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbj1jbG9z',
  'ZV0nKSYmIXNhdmluZylkaWFsb2cuY2xvc2UoKTt9KTsKZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NhbmNlbCcsZXZlbnQ9PntpZihzYXZpbmcpZXZlbnQu',
  'cHJldmVudERlZmF1bHQoKTt9KTsKY29uc3QgdHJhbnNpdGlvbnM9ewogIHBhY2s6WydwYWNrZWQnLCfmorHljIXlrozkuoYnLCfmorHljIXlrozkuobjgavj',
  'gZnjgosnXSwKICBzaGlwOlsnZG9uZScsJ+eZuumAgeWujOS6huOBrueiuuiqjScsJ+eZuumAgeWujOS6huOBq+OBmeOCiyddLAogIG5vdGlmeTpbJ25vdGlm',
  'aWVkJywn55m66YCB6YCa55+l44Gu56K66KqNJywn6YCa55+l5riI44G/44Gr44GZ44KLJ10sCiAgY2FuY2VsOlsnY2FuY2VsbGVkJywn55m66YCB5L6d6aC8',
  '44Gu44Kt44Oj44Oz44K744OrJywn44Kt44Oj44Oz44K744Or44GZ44KLJ10KfTsKYXN5bmMgZnVuY3Rpb24gYWN0aW9uKGV2ZW50KXsKICBjb25zdCBidXR0',
  'b249ZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbl0nKTsKICBpZighYnV0dG9ufHxzYXZpbmcpcmV0dXJuOwogIGNvbnN0IG5hbWU9YnV0dG9u',
  'LmRhdGFzZXQuYWN0aW9uOwogIGNvbnN0IGl0ZW09aXRlbXMuZmluZChpPT5pLmlkPT09YnV0dG9uLmNsb3Nlc3QoJ1tkYXRhLWlkXScpPy5kYXRhc2V0Lmlk',
  'KTsKICBpZihuYW1lPT09J3N0YXQnKXtmaWx0ZXI9YnV0dG9uLmRhdGFzZXQuZmlsdGVyO2xpbWl0PTI0O3JlbmRlcigpO2FwcC5xdWVyeVNlbGVjdG9yKGBb',
  'ZGF0YS1maWx0ZXI9IiR7ZmlsdGVyfSJdYCkuZm9jdXMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbW9yZScpe2xpbWl0Kz0yNDtyZW5kZXJDYXJkcygpO3Jl',
  'dHVybjt9CiAgaWYobmFtZT09PSdwbGFjZScpewogICAgc3RvcmVGaWx0ZXI9YnV0dG9uLmRhdGFzZXQucGxhY2U7bGltaXQ9MjQ7CiAgICBmb3IoY29uc3Qg',
  'Y2hvaWNlIG9mIGFwcC5xdWVyeVNlbGVjdG9yQWxsKCdbZGF0YS1hY3Rpb249cGxhY2VdJykpY2hvaWNlLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxT',
  'dHJpbmcoY2hvaWNlPT09YnV0dG9uKSk7CiAgICByZW5kZXJDYXJkcygpO3JldHVybjsKICB9CiAgaWYobmFtZS5zdGFydHNXaXRoKCdzZXR0aW5ncy0nKSl7',
  'dXBkYXRlU2V0dGluZyhidXR0b24pO3JldHVybjt9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYo',
  'd29ya2VyUHJldmlldygpJiZuYW1lIT09J3FyJylyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7ZWRpdChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0n',
  'cXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndXBsb2Fk',
  'JyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J3VuZG8nKXsKICAgIGNvbnN0IHByZXZpb3VzPSFp',
  'dGVtLmZsb3cucGFjayYmaXRlbS5zdGF0ZT09PSdkb25lJz8nd2FpdGluZyc6c3RhdHVzZXNbc3RhdHVzZXMuaW5kZXhPZihpdGVtLnN0YXRlKS0xXTsKICAg',
  'IGlmKHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8oaXRlbSl9PHA+44CMJHtzdGF0ZXNbcHJldmlvdXNdfeOA',
  'jeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6cHJldmlvdXN9LCfnirbmhYvjgpLmiLvj',
  'gZfjgb7jgZfjgZ8nLCd0cmFuc2l0aW9uJyxpdGVtKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRzUXIoaXRlbSkpe2ZsYXNo',
  'KCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhCcpO3JldHVybjt9CiAgY29u',
  'c3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFjaycpe2F3YWl0IHB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0',
  'fSwn5qKx5YyF5riI44G/44Gr44GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSk7cmV0dXJuO30KICBjb25zdCBwcm9tcHQ9bmFtZT09PSdub3RpZnkn',
  'Pyfosqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvvvJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3QoaXRlbSk/J+OB',
  'k+OBruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OBruWVhuWTgeOBrueZuumAgeOBr+WujOS6huOBl+OBvuOB',
  'l+OBn+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7jgZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rpb24odGl0bGUs',
  'YCR7aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNbbmV4dF1944Gr',
  '44GX44G+44GX44GfYCwndHJhbnNpdGlvbicsaXRlbSkpOwp9CmNvbnN0IGxvZ2luPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dpbicpOwpjb25zdCBz',
  'aGVsbD1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0',
  'dXMnKTsKZnVuY3Rpb24gdXNlU25hcHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7',
  'CiAgaWYocmVzdWx0LnJvbGU9PT0nYWRtaW4nKXsKICAgIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICAgIHByZWZlcmVuY2VzPXsuLi5kZWZh',
  'dWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nfTsKICB9Cn0KYXN5bmMgZnVuY3Rpb24gc3lu',
  'YyhtYW51YWw9ZmFsc2UpewogIGlmKCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2Vx',
  'dWVuY2U9d3JpdGVTZXF1ZW5jZSwgYWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2Fp',
  'dCBjYWxsKCdzbmFwc2hvdCcpOwogICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFk',
  'aWFsb2cub3Blbil7CiAgICAgIGNvbnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0',
  'aW5nc1ZlcnNpb24hPT0ocmVzdWx0LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0',
  'cmluZ2lmeShyZXN1bHQubG9nPz9wcmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50',
  'LmFjdGl2ZUVsZW1lbnQ/LmlkIT09J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJk',
  'cygpOwogICAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ip',
  'e2lmKGFjY291bnQpc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg',
  '44GV44GE44CCJzt9CiAgZmluYWxseXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQp',
  'Owp9CmZ1bmN0aW9uIHNpZ25PdXQoKXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdO3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oJ3NoaXBwaW5n',
  'LWFydGVyeS1xYS1rZXknKTsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTthcHAucmVwbGFjZUNoaWxkcmVuKCk7c2hlbGwuaGlkZGVuPXRydWU7',
  'CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPXRydWU7CiAgbG9naW4uaGlkZGVuPWZhbHNlO2xvZ2luLmVsZW1lbnRzLmtleS52YWx1',
  'ZT0nJztsb2dpbi5lbGVtZW50cy5rZXkuZm9jdXMoKTsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZS50cmltKCkudG9Mb3dl',
  'ckNhc2UoKTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2Nv',
  'dW50O2ZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzonb3Blbic7CiAgICBxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBz',
  'aG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3RvcmFnZS5zZXRJdGVtKCdzaGlwcGluZy1hcnRlcnktcWEta2V5JyxrZXkpOwogICAgbG9naW4uaGlkZGVuPXRy',
  'dWU7c2hlbGwuaGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIGxvZ2luLmVsZW1lbnRzLmtleS52',
  'YWx1ZT0nJzsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVuZGVyKCk7CiAgICBv',
  'cGVuSW1wb3J0KCk7CiAgfWNhdGNoKGVycm9yKXtrZXk9Jyc7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENvbnRlbnQ9ZXJyb3Iu',
  'bWVzc2FnZTt9Cn0KbG9naW4uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogIGV2ZW50LnByZXZlbnREZWZhdWx0KCk7Y29uc3Qg',
  'YnV0dG9uPWxvZ2luLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpOwogIGJ1dHRvbi5kaXNhYmxlZD10cnVlO2xvZ2luLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFs',
  'ZXJ0XScpLnRleHRDb250ZW50PScnOwogIHRyeXthd2FpdCBzaWduSW4obG9naW4uZWxlbWVudHMua2V5LnZhbHVlKTt9ZmluYWxseXtidXR0b24uZGlzYWJs',
  'ZWQ9ZmFsc2U7fQp9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+e2lmKCFzYXZpbmcp',
  'c2lnbk91dCgpO30pOwpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3luYyh0cnVlKSk7CnJv',
  'bGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57CiAgaWYoYWNj',
  'b3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1lfHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6J29wZW4n',
  'O3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkpOwphcHAuYWRkRXZl',
  'bnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwphcHAuYWRkRXZlbnRM',
  'aXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDty',
  'ZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9PT0nc3RhdGUnKXtm',
  'aWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3luYyBmdW5jdGlvbiBv',
  'cGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAgY29uc3QgYWN0aXZl',
  'PWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9PT1rZXkmJmFjY291',
  'bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsKICB9Y2F0Y2goZXJy',
  'b3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFydGVyeUltcG9ydChm',
  'cmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsKICBjb25zdCBpc01h',
  'bnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVtYmVyLHBhcmNlbF0p',
  'KTsKICBjb25zdCByb3V0ZVN0b3Jlcz1bLi4ubmV3IFNldChwcmVmZXJlbmNlcy5yb3V0ZXMubWFwKHJvdXRlPT5yb3V0ZS5zdG9yZSkpXTsKICBjb25zdCBy',
  'b3V0ZXM9b3B0aW9ucyhbWycnLCfnmbrpgIHloLTmiYDjgpLpgbjmip4nXSwuLi5yb3V0ZVN0b3Jlcy5tYXAodj0+W3Ysdl0pXSxzdWdnZXN0aW9uPy5zdG9y',
  'ZT8/JycpOwogIGNvbnN0IGdldERlZmF1bHQ9KG51bWJlcixpbmRleCk9PmFzc2lnbm1lbnQ/LltudW1iZXItMV0/LltpbmRleF0/PzA7CiAgY29uc3QgcGFy',
  'Y2VsRmllbGRzPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxpbmRleCk9PnsKICAgIGNvbnN0IG51bWJlcj1pbmRleCsxLCBy',
  'ZWNvcmQ9c2F2ZWQuZ2V0KG51bWJlcik7CiAgICBjb25zdCBxdWFudGl0aWVzPXBheWxvYWQuaXRlbXMubWFwKChpdGVtLGkpPT57CiAgICAgIGNvbnN0IHZh',
  'bHVlPWdldERlZmF1bHQobnVtYmVyLGkpLCBsYWJlbD1lc2MoaXRlbS5sYWJlbCsn77yI5YWoJytpdGVtLnF1YW50aXR5KyfvvIknKTsKICAgICAgaWYoIWlz',
  'TWFudWFsJiYhdmFsdWUpcmV0dXJuICcnOwogICAgICByZXR1cm4gaXNNYW51YWw/JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0icS0nK251bWJlcisn',
  'LScraSsnIiB0eXBlPSJudW1iZXIiIG1pbj0iMCIgbWF4PSInK2l0ZW0ucXVhbnRpdHkrJyIgc3RlcD0iMSIgdmFsdWU9IicrdmFsdWUrJyIgcmVxdWlyZWQ+',
  'PC9sYWJlbD4nCiAgICAgICAgOic8bGk+JytsYWJlbCsnIMOXICcrdmFsdWUrJzwvbGk+JzsKICAgIH0pLmpvaW4oJycpOwogICAgY29uc3Qgc3RhdHVzPXJl',
  'Y29yZD8nPHA+55m76Yyy5riI44G/IMK3ICcrZXNjKHN0YXRlc1tyZWNvcmQuc3RhdGVdPz9yZWNvcmQuc3RhdGUpKyc8L3A+JzonPGxhYmVsIGNsYXNzPSJj',
  'aGVjayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJwYXJjZWwiIHZhbHVlPSInK251bWJlcisnIiBjaGVja2VkPuOBk+OBruiNt+eJqeOCkueZu+mM',
  'sjwvbGFiZWw+JzsKICAgIHJldHVybiAnPGZpZWxkc2V0PjxsZWdlbmQ+6I2354mpICcrbnVtYmVyKycgwrcgJytlc2MocGF5bG9hZC5wYXJjZWxHcm91cElk',
  'Kyc6JytudW1iZXIpKyc8L2xlZ2VuZD4nK3N0YXR1cysKICAgICAgKGNoYW5nZWQ/Jyc6aXNNYW51YWw/cXVhbnRpdGllczonPHVsPicrcXVhbnRpdGllcysn',
  'PC91bD4nKSsKICAgICAgKCFjaGFuZ2VkJiYhcmVjb3JkPyc8bGFiZWw+5Luj6KGo5YaZ55yfPHNlbGVjdCBuYW1lPSJwaG90by0nK251bWJlcisnIj48L3Nl',
  'bGVjdD48L2xhYmVsPic6JycpKyc8L2ZpZWxkc2V0Pic7CiAgfSkuam9pbignJyk7CiAgY29uc3Qgcm91dGVGaWVsZHM9JzxsYWJlbD7nmbrpgIHloLTmiYA8',
  'c2VsZWN0IG5hbWU9InJvdXRlLXN0b3JlIiByZXF1aXJlZD4nK3JvdXRlcysnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+55m66YCB5pa55rOVPHNlbGVjdCBu',
  'YW1lPSJyb3V0ZS1tZXRob2QiIHJlcXVpcmVkPjwvc2VsZWN0PjwvbGFiZWw+JzsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3RpbmcubGVuZ3RoPT09',
  'cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjjgpPjgaDojbfnianj',
  'gpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7mmI7ntLDjgYzliJ3l',
  'm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorjga7ojbfnianjga/n',
  'mbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09cGF5bG9hZC5wYXJj',
  'ZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsKICBzaG93KCdBcnRl',
  'cnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsnIMK3ICcrZXNjKHBh',
  'eWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQubWV0aG9kLHBheWxv',
  'YWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4nK3BhcmNlbEZpZWxk',
  'cytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyksIHBsYWNl',
  'PWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBxdWFudGl0aWVzPSgp',
  'PT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFwKChfLGkpPT5OdW1i',
  'ZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9pY2Vz',
  'PXByZWZlcmVuY2VzLnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlLnN0b3JlPT09cGxhY2UudmFsdWUpLm1hcChyb3V0ZT0+W3JvdXRlLm1ldGhvZCxyb3V0',
  'ZS5tZXRob2RdKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9pY2VzXSxwbGFjZS52',
  'YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0aG9kLnZhbHVlPWNo',
  'b2ljZXNbMF1bMF07CiAgfTsKICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAgZ3JpZC5mb3JFYWNo',
  'KChyb3csaW5kZXgpPT57CiAgICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlmKCFzZWxlY3QpcmV0',
  'dXJuOwogICAgICBjb25zdCBwaG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYmaXRlbS5waG90b1Vy',
  'bD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+dXJsPT09c2VsZWN0',
  'LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn5YaZ55yf44Gq44GX',
  'J10sLi4ucGhvdG9zXSxjaG9zZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIGZv',
  'cm0uYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBkYXRlUGhvdG9zKCk7',
  'fSk7CiAgdXBkYXRlTWV0aG9kcygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3QgbnVtYmVycz1bLi4u',
  'bmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZyb20oe2xlbmd0aDpw',
  'YXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2FpdCB1cGRhdGluZyhh',
  'c3luYygpPT57CiAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25tZW50OnF1YW50aXRp',
  'ZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBob3Rvc30pOwogICAgICBjb25zdCBjaGFuZ2VkSWRzPW5ldyBTZXQocmVzdWx0',
  'LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVkLC4uLml0ZW1zLmZpbHRlcihpdGVtPT4hY2hhbmdl',
  'ZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScnO3F1',
  'ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ544Gu55m66YCB5L6d6aC844KSJytyZXN1bHQuY3Jl',
  'YXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmScpOwogICAgICBjb25zdCBh',
  'ZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRlci5leGlzdGluZy5sZW5ndGg9PT1hZnRlci5wYXlsb2FkLnBh',
  'cmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7fQogICAgICByZW5kZXJBcnRl',
  'cnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7CiAgfSk7Cn0KZnVuY3Rpb24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxy',
  'b2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09PSdhcnRlcnknKXtv',
  'cGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9CiAgdHJ5e2VkaXQobnVsbCxwZW5kaW5nSW1wb3J0KTt9Y2F0Y2goZXJy',
  'b3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihsb2NhdGlvbj0+ewogIGNvbnN0IHZhbHVlPWxvY2F0',
  'aW9uLmhhc2g7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25zdCBmcmFnbWVudD12YWx1ZS5zbGljZSgnYXJ0ZXJ5PScubGVu',
  'Z3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOAgicpO3JldHVybjt9',
  'CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQoZnJhZ21lbnQpKTsKICAgICAgaWYoIWRhdGF8fGRhdGEu',
  'c291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRhdGEuaXRlbXMpKXRocm93IEVycm9yKCdpbnZhbGlkJyk7CiAg',
  'ICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9wZW5JbXBvcnQoKTsKICAgIH1jYXRjaChlcnJvcil7Zmxhc2go',
  'J0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KICAgIHJldHVybjsKICB9CiAgaWYoIXZhbHVlPy5zdGFy',
  'dHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVS',
  'SUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklkIT09',
  'J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHkvp3p',
  'oLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VPcmRlcklkLGNvZGU6',
  'ZGF0YS5jb2RlLG5hbWU6ZGF0YS5uYW1lLHBsYXRmb3JtOmRhdGEucGxhdGZvcm0sbWV0aG9kOmRhdGEubWV0aG9kLHBob3RvVXJsOnNhZmVVcmwoZGF0YS5w',
  'aG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOCkuiq',
  'reOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KfSk7CmNvbnN0IHNhdmVkS2V5PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0oJ3NoaXBwaW5nLWFy',
  'dGVyeS1xYS1rZXknKTsKaWYoc2F2ZWRLZXkpYXdhaXQgc2lnbkluKHNhdmVkS2V5KTsKc2V0SW50ZXJ2YWwoKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5',
  'bmMoKTt9LDE1MDAwKTsKZG9jdW1lbnQuYWRkRXZlbnRMaXN0ZW5lcigndmlzaWJpbGl0eWNoYW5nZScsKCk9PntpZighZG9jdW1lbnQuaGlkZGVuKXN5bmMo',
  'KTt9KTsKPC9zY3JpcHQ+PC9ib2R5PjwvaHRtbD4K'
].join('');
