const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();
const ORDER_FIELDS = ['code','name','platform','store','method','location','instructions','photoUrl'];
const SETTINGS_FIELDS = ['places','methods','routes'];

function doGet() {
  return HtmlService.createHtmlOutput(Utilities.newBlob(Utilities.base64Decode(APP_HTML)).getDataAsString('UTF-8'))
    .setTitle('発送管理')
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
  if (typeof key !== 'string' || !/^[a-z0-9]{40}$/.test(key)) throw Error('合言葉が正しくありません。');
  const role = key === props.getProperty('ADMIN_KEY') ? 'admin' : key === props.getProperty('WORKER_KEY') ? 'worker' : null;
  if (!role) throw Error('合言葉が正しくありません。');
  const book = SpreadsheetApp.openById(props.getProperty('ORDERS_DB'));
  return {role,orders:book.getSheetByName('発送依頼'),settings:book.getSheetByName('設定'),log:book.getSheetByName('更新履歴'),folder:props.getProperty('QR_FOLDER')};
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
  'IGlkPSJzeW5jLXN0YXR1cyIgY2xhc3M9InN1YnRsZSIgYXJpYS1saXZlPSJwb2xpdGUiPjwvc3Bhbj48L2Rpdj48ZGl2IGlkPSJhcHAiPjwvZGl2Pjwvc2Vj',
  'dGlvbj48L21haW4+CjxkaXYgaWQ9InN0YXR1cyIgcm9sZT0ic3RhdHVzIj48L2Rpdj48ZGlhbG9nIGlkPSJkaWFsb2ciIGFyaWEtbGFiZWxsZWRieT0iZGlh',
  'bG9nLXRpdGxlIj48L2RpYWxvZz4KPHNjcmlwdCB0eXBlPSJtb2R1bGUiPmNvbnN0IHN0b3JlcyA9IFsn44K744OW44Oz44Kk44Os44OW44OzJywn44OV44Kh',
  '44Of44Oq44O844Oe44O844OIJywn44Ot44O844K944OzJywn44Od44K544OI5oqV5Ye9J107CmNvbnN0IHBsYXRmb3JtcyA9IFsn44Oh44Or44Kr44OqJywn',
  '44Oh44Or44Kr44OqU2hvcHMnLCfjg6Tjg5Xjgqrjgq8nLCfjgZ3jga7ku5YnXTsKY29uc3Qgc3RhdGVzID0ge3dhaXRpbmc6J+aiseWMheW+heOBoScscGFj',
  'a2VkOifmorHljIXmuIjjgb8nLGRvbmU6J+eZuumAgea4iOOBvycsbm90aWZpZWQ6J+ODleODquODnuOCteOCpOODiOeZuumAgemAmuefpea4iOOBvycsY2Fu',
  'Y2VsbGVkOifjgq3jg6Pjg7Pjgrvjg6snfTsKY29uc3Qgc3RhdHVzZXMgPSBbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywnbm90aWZpZWQnXTsKY29uc3Qg',
  'aXNTaGlwcGVkID0gaXRlbSA9PiBbJ2RvbmUnLCdub3RpZmllZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwpjb25zdCBpc09wZW4gPSBpdGVtID0+IFsnd2Fp',
  'dGluZycsJ3BhY2tlZCddLmluY2x1ZGVzKGl0ZW0uc3RhdGUpOwoKCmNvbnN0IGFwcCA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhcHAnKTsKY29uc3Qg',
  'ZGlhbG9nID0gZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2RpYWxvZycpOwpjb25zdCBub3RpY2UgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3RhdHVz',
  'Jyk7CmNvbnN0IHJvbGVzID0gWydhZG1pbicsJ3dvcmtlcicsJ3NldHRpbmdzJ107CmNvbnN0IHdvcmtlclByZXZpZXc9KCk9PmFjY291bnQ9PT0nYWRtaW4n',
  'JiZyb2xlPT09J3dvcmtlcic7CmNvbnN0IGRhdGUgPSBuZXcgSW50bC5EYXRlVGltZUZvcm1hdCgnamEtSlAnLHtkYXRlU3R5bGU6J3Nob3J0Jyx0aW1lU3R5',
  'bGU6J3Nob3J0J30pOwpsZXQgcGVuZGluZ0ltcG9ydD1udWxsOwpsZXQgaXRlbXM9W10sIHJvbGU9J3dvcmtlcicsIGFjY291bnQ9bnVsbCwga2V5PScnLCBz',
  'ZXR0aW5nc1ZlcnNpb249MCwgcmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2UsIHdyaXRlU2VxdWVuY2U9MDsKbGV0IGZpbHRlciA9IHJvbGUgPT09ICdhZG1pbicg',
  'PyAnYWxsJyA6ICdvcGVuJywgc3RvcmVGaWx0ZXIgPSAnJywgcXVlcnkgPSAnJywgbGltaXQgPSAyNDsKbGV0IHNhdmluZyA9IGZhbHNlLCBub3RpY2VUaW1l',
  'cjsKY29uc3QgZXNjID0gdmFsdWUgPT4gU3RyaW5nKHZhbHVlID8/ICcnKS5yZXBsYWNlKC9bJjw+IiddL2csIGMgPT4gKHsnJic6JyZhbXA7JywnPCc6JyZs',
  'dDsnLCc+JzonJmd0OycsJyInOicmcXVvdDsnLCInIjonJiMzOTsnfVtjXSkpOwpjb25zdCBidG4gPSAoYWN0aW9uLGxhYmVsLHN0eWxlPScnKSA9PiBgPGJ1',
  'dHRvbiB0eXBlPSJidXR0b24iIGRhdGEtYWN0aW9uPSIke2FjdGlvbn0iIGNsYXNzPSIke3N0eWxlfSI+JHtsYWJlbH08L2J1dHRvbj5gOwpjb25zdCBvcHRp',
  'b25zID0gKHZhbHVlcyxjdXJyZW50KSA9PiB2YWx1ZXMubWFwKChbdmFsdWUsbGFiZWxdKSA9PiBgPG9wdGlvbiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgJHt2',
  'YWx1ZT09PWN1cnJlbnQ/J3NlbGVjdGVkJzonJ30+JHtlc2MobGFiZWwpfTwvb3B0aW9uPmApLmpvaW4oJycpOwpjb25zdCBub3JtYWxpemUgPSB2YWx1ZSA9',
  'PiB2YWx1ZS5ub3JtYWxpemUoJ05GS0MnKS50b0xvd2VyQ2FzZSgpOwpjb25zdCBuZWVkc1FyID0gaXRlbSA9PiBpc09wZW4oaXRlbSkgJiYgaXRlbS5mbG93',
  'LnFyQnkgIT09ICdub25lJyAmJiAhaXRlbS5xcjsKY29uc3QgZmlsdGVycyA9IHsKICBhbGw6WyfjgZnjgbnjgaYnLCAoKSA9PiB0cnVlXSxvcGVuOlsn5pyq',
  '55m66YCB44GZ44G544GmJyxpc09wZW5dLAogIHdhaXRpbmc6W3N0YXRlcy53YWl0aW5nLGk9Pmkuc3RhdGU9PT0nd2FpdGluZyddLHBhY2tlZDpbc3RhdGVz',
  'LnBhY2tlZCxpPT5pLnN0YXRlPT09J3BhY2tlZCddLAogIGRvbmU6W3N0YXRlcy5kb25lLGk9Pmkuc3RhdGU9PT0nZG9uZSddLG5vdGlmaWVkOltzdGF0ZXMu',
  'bm90aWZpZWQsaT0+aS5zdGF0ZT09PSdub3RpZmllZCddLAogIHFyOlsnUVLjgrPjg7zjg4nmnKrnmbvpjLInLG5lZWRzUXJdLAogIG5vdGlmaWNhdGlvbjpb',
  'J+eZuumAgemAmuefpeacquWHpueQhicsaT0+aS5zdGF0ZT09PSdkb25lJ10sY2FuY2VsbGVkOltzdGF0ZXMuY2FuY2VsbGVkLGk9Pmkuc3RhdGU9PT0nY2Fu',
  'Y2VsbGVkJ10KfTsKY29uc3QgcG9zdCA9IGl0ZW0gPT4gaXRlbS5zdG9yZSA9PT0gJ+ODneOCueODiOaKleWHvSc7CmNvbnN0IHNhZmVVcmwgPSB2YWx1ZSA9',
  'PiB7CiAgdHJ5IHtjb25zdCB1cmw9bmV3IFVSTCh2YWx1ZSk7cmV0dXJuIFsnaHR0cDonLCdodHRwczonXS5pbmNsdWRlcyh1cmwucHJvdG9jb2wpP3VybC5o',
  'cmVmOicnO30KICBjYXRjaHtyZXR1cm4gJyc7fQp9Owpjb25zdCBiYWRnZXMgPSBpdGVtID0+ICc8c3BhbiBjbGFzcz0iYmFkZ2UiPicrKGl0ZW0ucXI/J1FS',
  '55m76Yyy5riI44G/JzppdGVtLmZsb3cucXJCeT09PSdub25lJz8nUVLkuI3opoEnOidRUuacqueZu+mMsiDCtyAnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnld',
  'KSsnPC9zcGFuPic7CmNvbnN0IGRlZmF1bHRzID0gKCkgPT4gKHtwbGFjZXM6Wy4uLnN0b3Jlc10sbWV0aG9kczpbJ+WuheaApeS+vycsJ+WuheaApeS+v+OC',
  's+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOBhuODkeODg+OCrycsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiCcsJ+OChuOB',
  'huODkeOCseODg+ODiOODneOCueODiG1pbmknXSxsb2c6W119KTsKY29uc3QgcXJSb2xlcz17YWRtaW46J+euoeeQhuiAhScsd29ya2VyOifnmbrpgIHmi4Xl',
  'vZPogIUnLG5vbmU6J+eZu+mMsuS4jeimgSd9Owpjb25zdCBkZWZhdWx0Rmxvdz1zdG9yZT0+c3RvcmU9PT0n44Od44K544OI5oqV5Ye9Jz97cXJCeTond29y',
  'a2VyJyxwYWNrOmZhbHNlfTp7cXJCeTonYWRtaW4nLHBhY2s6dHJ1ZX07CmNvbnN0IHdpdGhGbG93PWl0ZW09Pih7Li4uaXRlbSxmbG93Oml0ZW0uZmxvdz8/',
  'ey4uLmRlZmF1bHRGbG93KGl0ZW0uc3RvcmUpLC4uLihpdGVtLnFyUmVxdWlyZWQ9PT1mYWxzZSYmIXBvc3QoaXRlbSk/e3FyQnk6J25vbmUnfTp7fSl9fSk7',
  'CmNvbnN0IGZsb3dMYWJlbD1mbG93PT5mbG93LnBhY2s/J+aiseWMhea4iOOBv+OCkue1jOeUsSc6J+ebtOaOpeeZuumAgea4iOOBvyc7CmNvbnN0IGRlZmF1',
  'bHRSb3V0ZXM9KCk9PlsKICBbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCddLFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR',
  '44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hjg4Pjgq8nXSxbJ+OChuOBhuODkeOCseODg+OD',
  'iOODneOCueODiCcsJ+OChuOBhuODkeOCseODg+ODiOODneOCueODiG1pbmknXQpdLmZsYXRNYXAoKG1ldGhvZHMsaW5kZXgpPT5tZXRob2RzLm1hcChtZXRo',
  'b2Q9Pih7c3RvcmU6c3RvcmVzW2luZGV4XSxtZXRob2QsLi4uZGVmYXVsdEZsb3coc3RvcmVzW2luZGV4XSl9KSkpOwpsZXQgcHJlZmVyZW5jZXM9ey4uLmRl',
  'ZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMoKX07CmZ1bmN0aW9uIGNhcmQoaXRlbSl7CiAgY29uc3QgYWN0aW9ucyA9IFtdOwogIGlmKGl0ZW0uZmxv',
  'dy5xckJ5PT09cm9sZSYmIVsnbm90aWZpZWQnLCdjYW5jZWxsZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKSlhY3Rpb25zLnB1c2goYnRuKCd1cGxvYWQnLGl0',
  'ZW0ucXI/J1FS44KS5beu44GX5pu/44GIJzonUVLjgpLnmbvpjLInKSk7CiAgaWYoKHJvbGU9PT0nYWRtaW4nJiZpc09wZW4oaXRlbSkpfHwocm9sZT09PSd3',
  'b3JrZXInJiZpdGVtLnN0YXRlPT09J2RvbmUnKSkgYWN0aW9ucy5wdXNoKGJ0bignbGluZScsJ0xJTkXjgaflhbHmnIknKSk7CiAgaWYoaXRlbS5xcikgYWN0',
  'aW9ucy5wdXNoKGJ0bigncXInLCdRUuOCs+ODvOODieihqOekuicscm9sZT09PSd3b3JrZXInJiZpdGVtLnN0YXRlPT09J3BhY2tlZCc/J3ByaW1hcnknOicn',
  'KSk7CiAgaWYocm9sZT09PSd3b3JrZXInKXsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nd2FpdGluZycmJml0ZW0uZmxvdy5wYWNrKSBhY3Rpb25zLnB1c2goYnRu',
  'KCdwYWNrJywn5qKx5YyF5a6M5LqGJywncHJpbWFyeScpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0ncGFja2VkJ3x8KCFpdGVtLmZsb3cucGFjayYmaXNPcGVu',
  'KGl0ZW0pKSkgYWN0aW9ucy5wdXNoKG5lZWRzUXIoaXRlbSkgPyAnPGJ1dHRvbiBkaXNhYmxlZD7nmbrpgIHlrozkuobvvIhRUuacqueZu+mMsu+8iTwvYnV0',
  'dG9uPicgOiBidG4oJ3NoaXAnLCfnmbrpgIHlrozkuoYnLGl0ZW0ucXI/Jyc6J3ByaW1hcnknKSk7CiAgfWVsc2UgaWYoaXRlbS5zdGF0ZSE9PSdjYW5jZWxs',
  'ZWQnKXsKICAgIGFjdGlvbnMucHVzaChidG4oJ2VkaXQnLCfnt6jpm4YnKSk7CiAgICBpZihpdGVtLnN0YXRlPT09J2RvbmUnKSBhY3Rpb25zLnB1c2goYnRu',
  'KCdub3RpZnknLCfnmbrpgIHpgJrnn6XmuIjjgb/jgavjgZnjgosnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZSE9PSd3YWl0aW5nJykgYWN0aW9u',
  'cy5wdXNoKGJ0bigndW5kbycsJ+eKtuaFi+OCkuaIu+OBmScpKTsKICAgIGlmKGlzT3BlbihpdGVtKSkgYWN0aW9ucy5wdXNoKGJ0bignY2FuY2VsJywn44Kt',
  '44Oj44Oz44K744OrJywnZGFuZ2VyJykpOwogIH0KICBjb25zdCBjb250cm9scz13b3JrZXJQcmV2aWV3KCk/YWN0aW9ucy5tYXAoaHRtbD0+aHRtbC5pbmNs',
  'dWRlcygnZGF0YS1hY3Rpb249InFyIicpP2h0bWw6aHRtbC5yZXBsYWNlKCc8YnV0dG9uJywnPGJ1dHRvbiBkaXNhYmxlZCcpKTphY3Rpb25zOwogIHJldHVy',
  'biBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYgY2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0u',
  'c3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRlXX08L3NwYW4+PHNwYW4gY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAg',
  'JHtpdGVtLmV4dGVybmFsPy5zb3VyY2U9PT0nYXJ0ZXJ5Jz9gPHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ5ICR7ZXNjKGl0ZW0uZXh0ZXJuYWwuc291cmNlT3Jk',
  'ZXJJZCl9IMK3IOiNt+eJqSAke2VzYyhpdGVtLmV4dGVybmFsLnBhcmNlbElkKX08L3A+YDonJ30KICA8aDI+JHtlc2MoaXRlbS5uYW1lKX08L2gyPiR7c2Fm',
  'ZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX0iIHRhcmdldD0iX2Js',
  'YW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48L3A+YDoiIn08ZGl2PiR7ZXNjKGl0ZW0u',
  'c3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLnBsYXRmb3JtKX0ke2l0ZW0ubG9jYXRp',
  'b24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVtLmluc3RydWN0aW9ucyA/IGA8cCBjbGFz',
  'cz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3RydWN0aW9ucyl9PC9wPmAgOiAnJ308ZGl2IGNsYXNzPSJiYWRnZXMiPiR7YmFkZ2VzKGl0ZW0pfTwv',
  'ZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7Y29udHJvbHMuam9pbignJyl9PC9kaXY+PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7',
  'cmV0dXJuIGl0ZW1zLmZpbHRlcihpdGVtPT5yb2xlPT09J2FkbWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKTt9CmZ1bmN0aW9uIHJlbmRlcigpewog',
  'IGZvcihjb25zdCBuYW1lIG9mIHJvbGVzKXsKICAgIGNvbnN0IHRhYj1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKTsKICAgIHRhYi5oaWRkZW49',
  'YWNjb3VudCE9PSdhZG1pbic7CiAgICB0YWIuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhyb2xlPT09bmFtZSkpOwogIH0KICBkb2N1bWVu',
  'dC5xdWVyeVNlbGVjdG9yKCcjYWN0b3InKS50ZXh0Q29udGVudD13b3JrZXJQcmV2aWV3KCk/J+eZuumAgeaLheW9k+iAheODk+ODpeODvO+8iOmWsuimp+OB',
  'ruOBv++8iSc6YWNjb3VudD09PSdhZG1pbic/J+euoeeQhuiAhSc6J+eZuumAgeaLheW9k+iAhSc7CiAgaWYocm9sZT09PSdzZXR0aW5ncycpe3JlbmRlclNl',
  'dHRpbmdzKCk7cmV0dXJuO30KICBjb25zdCBjb3VudGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnLCdxcicsJ25v',
  'dGlmaWNhdGlvbiddOlsnd2FpdGluZycsJ3BhY2tlZCcsJ2RvbmUnXTsKICBjb25zdCBmaWx0ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/WydhbGwnLCdvcGVu',
  'JywuLi5jb3VudGVyS2V5cywnbm90aWZpZWQnLCdjYW5jZWxsZWQnXTpbJ29wZW4nLC4uLmNvdW50ZXJLZXlzXTsKICBhcHAuaW5uZXJIVE1MID0gYDxkaXYg',
  'Y2xhc3M9ImhlYWRpbmciPjxoMT4ke3JvbGU9PT0nYWRtaW4nPyfnmbrpgIHnrqHnkIYnOifnmbrpgIHjgZnjgovllYblk4EnfTwvaDE+JHtyb2xlPT09J2Fk',
  'bWluJz9idG4oJ2FkZCcsJ++8iyDnmbrpgIHkvp3poLzjgpLov73liqAnLCdwcmltYXJ5Jyk6Jyd9PC9kaXY+CiAgPGRpdiBjbGFzcz0ic3RhdHMiPiR7Y291',
  'bnRlcktleXMubWFwKGtleT0+YDxidXR0b24gZGF0YS1hY3Rpb249InN0YXQiIGRhdGEtZmlsdGVyPSIke2tleX0iIGFyaWEtcHJlc3NlZD0iJHtmaWx0ZXI9',
  'PT1rZXl9Ij4ke2ZpbHRlcnNba2V5XVswXX08c3Ryb25nPiR7dmlzaWJsZUl0ZW1zKCkuZmlsdGVyKGZpbHRlcnNba2V5XVsxXSkubGVuZ3RofeS7tjwvc3Ry',
  'b25nPjwvYnV0dG9uPmApLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9InBsYWNlcyIgcm9sZT0iZ3JvdXAiIGFyaWEtbGFiZWw9IueZuumAgeWFiCI+',
  'JHtbWycnLCflhajnmbrpgIHlhYgnXSwuLi5bLi4ubmV3IFNldChbLi4ucHJlZmVyZW5jZXMucGxhY2VzLC4uLml0ZW1zLm1hcChpPT5pLnN0b3JlKV0pXS5t',
  'YXAodj0+W3Ysdl0pXS5tYXAoKFt2YWx1ZSxsYWJlbF0pPT4nPGJ1dHRvbiBkYXRhLWFjdGlvbj0icGxhY2UiIGRhdGEtcGxhY2U9IicrZXNjKHZhbHVlKSsn',
  'IiBhcmlhLXByZXNzZWQ9IicrKHN0b3JlRmlsdGVyPT09dmFsdWUpKyciPicrZXNjKGxhYmVsKSsnPC9idXR0b24+Jykuam9pbignJyl9PC9kaXY+CiAgPGRp',
  'diBjbGFzcz0iZmlsdGVycyI+PGlucHV0IGlkPSJzZWFyY2giIHR5cGU9InNlYXJjaCIgYXJpYS1sYWJlbD0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafmpJzn',
  'tKIiIHBsYWNlaG9sZGVyPSLllYblk4HlkI3jg7vllYblk4FJROOBp+aknOe0oiIgdmFsdWU9IiR7ZXNjKHF1ZXJ5KX0iPjxzZWxlY3QgaWQ9InN0YXRlIiBh',
  'cmlhLWxhYmVsPSLnmbrpgIHnirbms4EiPiR7b3B0aW9ucyhmaWx0ZXJLZXlzLm1hcChrZXk9PltrZXksZmlsdGVyc1trZXldWzBdXSksZmlsdGVyKX08L3Nl',
  'bGVjdD48L2Rpdj4KICA8cCBpZD0icmVzdWx0cyIgY2xhc3M9InN1YnRsZSIgYXJpYS1saXZlPSJwb2xpdGUiPjwvcD48ZGl2IGlkPSJjYXJkcyIgY2xhc3M9',
  'ImNhcmRzIj48L2Rpdj48ZGl2IGlkPSJtb3JlIiBjbGFzcz0idG9vbHMiPjwvZGl2PgpgOwogIHJlbmRlckNhcmRzKCk7Cn0KZnVuY3Rpb24gcmVuZGVyU2V0',
  'dGluZ3MoKXsKICBjb25zdCBuYW1lcz0oa2V5LGxhYmVsKT0+JzxzZWN0aW9uIGNsYXNzPSJjYXJkIj48aDI+JytsYWJlbCsnPC9oMj48dWwgY2xhc3M9ImNh',
  'dGFsb2ciPicrcHJlZmVyZW5jZXNba2V5XS5tYXAoKHZhbHVlLGkpPT4nPGxpPjxzcGFuPicrZXNjKHZhbHVlKSsnPC9zcGFuPicrc2V0dGluZ0J1dHRvbign',
  'ZWRpdCcsa2V5LGksJ+WkieabtCcpK3NldHRpbmdCdXR0b24oJ2RlbGV0ZScsa2V5LGksJ+WJiumZpCcpKyc8L2xpPicpLmpvaW4oJycpKyc8L3VsPicrc2V0',
  'dGluZ0J1dHRvbignZWRpdCcsa2V5LC0xLCfov73liqAnKSsnPC9zZWN0aW9uPic7CiAgY29uc3Qgcm91dGVzPXByZWZlcmVuY2VzLnJvdXRlcy5tYXAoKHIs',
  'aSk9Pic8bGk+PHNwYW4+PHN0cm9uZz4nK2VzYyhyLnN0b3JlKSsnIMK3ICcrZXNjKHIubWV0aG9kKSsnPC9zdHJvbmc+PGJyPlFS77yaJytxclJvbGVzW3Iu',
  'cXJCeV0rJyDvvI8gJytmbG93TGFiZWwocikrJzwvc3Bhbj4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLGksJ+WkieabtCcpK3NldHRpbmdCdXR0',
  'b24oJ2RlbGV0ZScsJ3JvdXRlcycsaSwn5YmK6ZmkJykrJzwvbGk+Jykuam9pbignJyk7CiAgY29uc3QgbG9ncz1wcmVmZXJlbmNlcy5sb2cubWFwKGU9Pic8',
  'ZGl2IGNsYXNzPSJlbnRyeSI+Jytlc2MoZGF0ZS5mb3JtYXQoZS5hdCkpKycgwrcgJytlc2MoZS50ZXh0KSsnPC9kaXY+Jykuam9pbignJyk7CiAgYXBwLmlu',
  'bmVySFRNTD0nPGgxPuioreWumjwvaDE+PGRpdiBjbGFzcz0iY2FyZHMiPicrbmFtZXMoJ3BsYWNlcycsJ+eZuumAgeWgtOaJgCcpK25hbWVzKCdtZXRob2Rz',
  'Jywn55m66YCB5pa55rOVJykrJzwvZGl2PjxzZWN0aW9uIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PGgyPueZuumAgeODq+ODvOODqzwvaDI+PHA+',
  '55m66YCB5aC05omA44O75pa55rOV44GU44Go44GrUVLnmbvpjLLmi4XlvZPjgajpgLLjgb/mlrnjgpLoqK3lrprjgZfjgb7jgZnjgII8L3A+PHVsIGNsYXNz',
  'PSJjYXRhbG9nIj4nK3JvdXRlcysnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLCdyb3V0ZXMnLC0xLCfnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnKSsn',
  'PC9zZWN0aW9uPjxkZXRhaWxzIGNsYXNzPSJjYXJkIHNldHRpbmdzLXJvdXRlcyI+PHN1bW1hcnk+5pON5L2c44Ot44Kw77yIJytwcmVmZXJlbmNlcy5sb2cu',
  'bGVuZ3RoKyfku7bvvIk8L3N1bW1hcnk+JysobG9nc3x8JzxwPuaTjeS9nOODreOCsOOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nKSsnPC9kZXRhaWxzPic7',
  'Cn0KZnVuY3Rpb24gc2V0dGluZ0J1dHRvbihhY3Rpb24sa2V5LGluZGV4LGxhYmVsKXsKICByZXR1cm4gJzxidXR0b24gZGF0YS1hY3Rpb249InNldHRpbmdz',
  'LScrYWN0aW9uKyciIGRhdGEta2V5PSInK2tleSsnIiBkYXRhLWluZGV4PSInK2luZGV4KyciPicrbGFiZWwrJzwvYnV0dG9uPic7Cn0KZnVuY3Rpb24gdXBk',
  'YXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBjb25zdCBiYXNlPXByZWZlcmVuY2VzOwogIGNvbnN0',
  'IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCksIGxpc3Q9YmFzZVtrZXldLCBlbnRyeT1saXN0W2luZGV4XTsKICBjb25zdCBsYWJlbD17cGxh',
  'Y2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vjg7zjg6snfVtrZXldOwogIGNvbnN0IGZpZWxkPWtl',
  'eT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0KT0+Y29tbWl0KGNoYW5nZXMsdGV4dCxiYXNlKTsK',
  'ICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsnIMK3ICcrZW50cnku',
  'bWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYoa2V5IT09J3JvdXRl',
  'cycpY2hhbmdlcy5yb3V0ZXM9YmFzZS5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0aW9uKGxhYmVs',
  'KyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vjgYvjgonlpJbj',
  'gZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ',
  '44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3QgcmVwbGFjZT12',
  'YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91dGVzJyl7CiAg',
  'ICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavnmbrpgIHloLTm',
  'iYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1bHRGbG93KHBy',
  'ZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/LnN0b3JlLHBy',
  'ZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsKICAgIHNob3co',
  'ZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRzKyc8bGFiZWw+UVLnmbvp',
  'jLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkpKyc8L3NlbGVjdD48L2xh',
  'YmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5ZXMnLCfmorHljIXlvoXjgaEg',
  '4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/J11dLGN1cnJlbnQucGFjaz8n',
  'eWVzJzonbm8nKSsnPC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwv',
  'Zm9ybT4nKTsKICAgIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7',
  'CiAgICAgIGlmKGxpc3Quc29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZyLm1ldGhvZD09PXZhbHVlcy5tZXRob2QpKXRo',
  'cm93IEVycm9yKCfjgZPjga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTjgb7jgZnjgIInKTsKICAgICAgY29uc3Qgcm91',
  'dGU9ey4uLnZhbHVlcyxwYWNrOnZhbHVlcy5wYWNrPT09J3llcyd9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m6',
  '6YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNo',
  'b3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9',
  'IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/',
  'neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFs',
  'dWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu',
  '5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/YmFzZS5yb3V0ZXMubWFwKHI9PnJbZmllbGRd',
  'PT09ZW50cnk/ey4uLnIsW2ZpZWxkXTp2YWx1ZX06cik6YmFzZS5yb3V0ZXM7CiAgICByZXR1cm4gcGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91',
  'dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVuZGVyQ2FyZHMoKXsKICBjb25zdCBzZWFyY2ggPSBub3Jt',
  'YWxpemUocXVlcnkudHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRlcihpdGVtPT5maWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkm',
  'Jighc3RvcmVGaWx0ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2Vh',
  'cmNoKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5x',
  'dWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5tYXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJl',
  'bXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5l',
  'ckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrvvIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu2',
  '77yJYCkgOiAnJzsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIp',
  'OwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAwKTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewog',
  'IGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+',
  'JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBjbGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsK',
  'ICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0pe3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcg',
  'JHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBmb3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5t',
  'YXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNlcz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlv',
  'bnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0iJHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1h',
  'eGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScsJ21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJl',
  'ZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmZ1bmN0aW9uIGVkaXQoaXRlbSxkcmFmdCl7CiAgY29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYo',
  'IWl0ZW0mJiFwcmVmZXJlbmNlcy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3lrprjgafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfj',
  'gabjgY/jgaDjgZXjgYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLnByZWZlcmVuY2VzLnJvdXRlcy5tYXAocj0+ci5zdG9yZSks',
  'Li4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3QgbWF0Y2hpbmc9ZHJhZnQ/cHJlZmVyZW5jZXMucm91dGVzLmZpbHRlcihyPT5y',
  'Lm1ldGhvZD09PWRyYWZ0Lm1ldGhvZCk6W107CiAgY29uc3Qgc3VnZ2VzdGVkPW1hdGNoaW5nLmxlbmd0aD09PTE/bWF0Y2hpbmdbMF0uc3RvcmU6dW5kZWZp',
  'bmVkOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon',
  '55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9gPHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJj',
  'ZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRyYWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3Jt',
  'RmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgubmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5w',
  'bGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKGRyYWZ0Py5wbGF0Zm9ybT9bZHJhZnQucGxhdGZvcm1dOltdKV0p',
  'XV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYmIXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2Nh',
  'dGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfllYblk4HlhpnnnJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5w',
  'aG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlvbl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFz',
  'cz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJlYSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0i',
  'MTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4KICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJz',
  'dWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7',
  'CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAgY29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFj',
  'ZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxvdzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0',
  'b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93',
  'KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yP',
  'ICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1wcmVmZXJlbmNlcy5yb3V0ZXMu',
  'ZmlsdGVyKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSkubWFwKHI9PnIubWV0aG9kKTsKICAgIGlmKGRyYWZ0JiZjaG9pY2VzLmxlbmd0aD4xJiYhY2hvaWNl',
  'cy5pbmNsdWRlcyhkcmFmdC5tZXRob2QpKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVtJiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNl',
  'cy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxpdGVt',
  'Py5zdG9yZT09PXBsYWNlLnZhbHVlP2l0ZW0ubWV0aG9kOmRyYWZ0Py5tZXRob2QpOwogICAgc2hvd0Zsb3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlz',
  'dGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFp',
  'c09wZW4oaXRlbSkpe3BsYWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQogIHVwZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFz',
  'eW5jIGZvcm09PnsKICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBGb3JtRGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9',
  'PltrZXksdmFsdWUudHJpbSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVlcy5tZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZh',
  'bHVlcy5jb2RlfHwhdmFsdWVzLm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0aHJvdyBFcnJvcign5ZWG5ZOBSUTjg7vllYblk4HlkI3j',
  'g7vnmbrpgIHmlrnms5XjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7CiAgICBpZighZmxv',
  'dyl0aHJvdyBFcnJvcign6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O844Or44KS6Kit5a6a44GX44Gm44GP44Gg44GV44GE44CC',
  'Jyk7CiAgICB2YWx1ZXMuZmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAgaWYodmFsdWVzLnBob3RvVXJsJiYhc2FmZVVybCh2YWx1',
  'ZXMucGhvdG9VcmwpKXRocm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8gaHR0cHM6Ly8g44Gn5aeL44KB44Gm44GP44Gg44GV44GE',
  '44CCJyk7CiAgICBjb25zdCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMuc3RvcmV8fGl0ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhv',
  'ZCk7CiAgICBjb25zdCBuZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJvdXRlP251bGw6aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91',
  'dGUmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFsdWVzLGlkOmNyeXB0by5yYW5kb21VVUlEKCksY3JlYXRl',
  'ZDpEYXRlLm5vdygpLHN0YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAgICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+e2NvbnN0',
  'IHJlc3VsdD1hd2FpdCBjYWxsKCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9yZGVySWQsbmV4dCk7CiAgICAgICAgYWNjZXB0SXRlbShy',
  'ZXN1bHQuaXRlbSxyZXN1bHQuZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOCkuihqOekuuOBl+OBvuOBl+OBnyc6J+alveWZqOeuoeeQ',
  'huOBrueZuumAgeS+nemgvOOCkueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAgcGVuZGluZ0ltcG9ydD1udWxsOwogICAgICBnb29nbGUu',
  'c2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGlmKGl0ZW0pYXdhaXQgc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpOwogICAgZWxz',
  'ZSBhd2FpdCBwdXQobmV4dCwn55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRpdCcpOwogICAgaWYoIWl0ZW0pe2ZpbHRlcj0nYWxsJztz',
  'dG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rpb24gaGFuZGxlRm9ybShoYW5kbGVyKXsKICBjb25zdCBm',
  'b3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGV2ZW50PT57CiAgICBldmVu',
  'dC5wcmV2ZW50RGVmYXVsdCgpOwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1pdD1mb3JtLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvblt0eXBl',
  'PXN1Ym1pdF0nKTsKICAgIHN1Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PScnOwog',
  'ICAgdHJ5e2F3YWl0IGhhbmRsZXIoZm9ybSk7fWNhdGNoKGVycm9yKXsKICAgICAgY29uc3QgbWVzc2FnZT1lcnJvci5tZXNzYWdlfHwn5pON5L2c44Gr5aSx',
  '5pWX44GX44G+44GX44Gf44CCJzsKICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PW1lc3Nh',
  'Z2U7CiAgICAgIGVsc2UgZmxhc2gobWVzc2FnZSk7CiAgICB9CiAgICBmaW5hbGx5e3N1Ym1pdC5kaXNhYmxlZD1mYWxzZTt9CiAgfSk7Cn0KZnVuY3Rpb24g',
  'Y2FsbChtZXRob2QsLi4uYXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgIGdvb2dsZS5zY3JpcHQucnVuLndpdGhT',
  'dWNjZXNzSGFuZGxlcihyZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChFcnJvcihlcnJvci5tZXNzYWdlfHwn6YCa5L+h44Gr5aSx',
  '5pWX44GX44G+44GX44Gf44CCJykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5jdGlvbiBkaWRTYXZlKHRleHQpewogIGlmKGRpYWxvZy5v',
  'cGVuKWRpYWxvZy5jbG9zZSgpOwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0aW5nKHRhc2spewogIHNhdmluZz10',
  'cnVlO3dyaXRlU2VxdWVuY2UrKzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1mYWxzZTt9Cn0KY29uc3QgZmllbGRMYWJlbHM9e2NvZGU6',
  'J+WVhuWTgUlEJyxuYW1lOifllYblk4HlkI0nLHBsYXRmb3JtOifosqnlo7LlhYgnLHN0b3JlOifnmbrpgIHloLTmiYAnLG1ldGhvZDon55m66YCB5pa55rOV',
  'JywKICBsb2NhdGlvbjon5L+d566h5aC05omAJyxpbnN0cnVjdGlvbnM6J+eZuumAgeODoeODoicscGhvdG9Vcmw6J+WVhuWTgeWGmeecn1VSTCcscm91dGU6',
  'J+eZuumAgeODq+ODvOODq+ODu+OCueODhuODvOOCv+OCueODu1FS55S75YOPJywKICBwbGFjZXM6J+eZuumAgeWgtOaJgOS4gOimpycsbWV0aG9kczon55m6',
  '6YCB5pa55rOV5LiA6KanJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODq+S4gOimpycscXI6J1FS55S75YOPJ307CmZ1bmN0aW9uIGNvbmZsaWN0Q2hvaWNlcyhm',
  'aWVsZHMsbGF0ZXN0LG1pbmUpewogIGNvbnN0IHNlY3Rpb249ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnc2VjdGlvbicpOwogIGNvbnN0IGRlc2NyaWJlPXZh',
  'bHVlPT52YWx1ZT09bnVsbHx8dmFsdWU9PT0nJz8n77yI56m65qyE77yJJzpBcnJheS5pc0FycmF5KHZhbHVlKQogICAgP3ZhbHVlLm1hcChyb3c9PnR5cGVv',
  'ZiByb3c9PT0nb2JqZWN0Jz9yb3cuc3RvcmUrJyAvICcrcm93Lm1ldGhvZCsnIC8gJytxclJvbGVzW3Jvdy5xckJ5XSsnIC8gJytmbG93TGFiZWwocm93KTpy',
  'b3cpLmpvaW4oJ+OAgScpCiAgICA6U3RyaW5nKHZhbHVlKTsKICBzZWN0aW9uLmlubmVySFRNTD0nPGgzPuWIpeOBruerr+acq+OBp+abtOaWsOOBleOCjOOB',
  'vuOBl+OBnzwvaDM+PHA+6aCF55uu44GU44Go44Gr5q6L44GZ5YaF5a6544KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPicKICAgICtmaWVsZHMubWFw',
  'KGZpZWxkPT4nPGxhYmVsPicrZmllbGRMYWJlbHNbZmllbGRdCiAgICAgICsnPHNlbGVjdD48b3B0aW9uIHZhbHVlPSJsYXRlc3QiPuacgOaWsOOCkuaui+OB',
  'mTwvb3B0aW9uPjxvcHRpb24gdmFsdWU9Im1pbmUiPuiHquWIhuOBruWkieabtOOCkumBqeeUqDwvb3B0aW9uPjwvc2VsZWN0PjwvbGFiZWw+JwogICAgICAr',
  'KGZpZWxkPT09J3JvdXRlJz8nPHAgY2xhc3M9InN1YnRsZSI+6Ieq5YiG44Gu55m66YCB44Or44O844Or44KS6YGp55So44GZ44KL44Go5qKx5YyF5b6F44Gh',
  '44Gr5oi744KK44CB55m76Yyy5riI44G/UVLjga/op6PpmaTjgZXjgozjgb7jgZnjgII8L3A+JwogICAgICAgIDpmaWVsZD09PSdxcic/JzxwIGNsYXNzPSJz',
  'dWJ0bGUiPuacgOaWsOOBrlFS55S75YOP44Go44CB5LuK5Zue6YG444KT44Gg55S75YOP44Gu44Gp44Gh44KJ44KS5q6L44GZ44GL6YG45oqe44GX44G+44GZ',
  '44CCPC9wPicKICAgICAgICA6JzxwIGNsYXNzPSJzdWJ0bGUiPuacgOaWsO+8micrZXNjKGRlc2NyaWJlKGxhdGVzdFtmaWVsZF0pKSsnPGJyPuiHquWIhu+8',
  'micrZXNjKGRlc2NyaWJlKG1pbmVbZmllbGRdKSkrJzwvcD4nKSkuam9pbignJykKICAgICsnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0iYnV0dG9u',
  'Ij7pgbjmip7jgpLpgannlKg8L2J1dHRvbj4nOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS5iZWZvcmUoc2VjdGlvbik7CiAgc2VjdGlvbi5x',
  'dWVyeVNlbGVjdG9yKCdzZWxlY3QnKS5mb2N1cygpOwogIHJldHVybiBuZXcgUHJvbWlzZShyZXNvbHZlPT57CiAgICBjb25zdCBkaXNtaXNzZWQ9KCk9Pntz',
  'ZWN0aW9uLnJlbW92ZSgpO3Jlc29sdmUobnVsbCk7fTsKICAgIGRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkLHtvbmNlOnRydWV9',
  'KTsKICAgIHNlY3Rpb24ucXVlcnlTZWxlY3RvcignYnV0dG9uJykub25jbGljaz0oKT0+ewogICAgICBjb25zdCBjaG9pY2VzPU9iamVjdC5mcm9tRW50cmll',
  'cyhbLi4uc2VjdGlvbi5xdWVyeVNlbGVjdG9yQWxsKCdzZWxlY3QnKV0ubWFwKChzZWxlY3QsaW5kZXgpPT5bZmllbGRzW2luZGV4XSxzZWxlY3QudmFsdWVd',
  'KSk7CiAgICAgIGRpYWxvZy5yZW1vdmVFdmVudExpc3RlbmVyKCdjbG9zZScsZGlzbWlzc2VkKTsKICAgICAgc2VjdGlvbi5yZW1vdmUoKTsKICAgICAgcmVz',
  'b2x2ZShjaG9pY2VzKTsKICAgIH07CiAgfSk7Cn0KY29uc3QgY2hhbmdlZEZpZWxkcz0oYmFzZSx2YWx1ZXMpPT5PYmplY3QuZnJvbUVudHJpZXMoT2JqZWN0',
  'LmVudHJpZXModmFsdWVzKS5maWx0ZXIoKFtmaWVsZCx2YWx1ZV0pPT5KU09OLnN0cmluZ2lmeShiYXNlW2ZpZWxkXT8/JycpIT09SlNPTi5zdHJpbmdpZnko',
  'dmFsdWU/PycnKSkpOwphc3luYyBmdW5jdGlvbiBjb21taXQoY2hhbmdlcyx0ZXh0LGJhc2UpewogIGNvbnN0IHBhdGNoPWNoYW5nZWRGaWVsZHMoYmFzZSxj',
  'aGFuZ2VzKTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBsZXQgYmVmb3JlPU9iamVjdC5mcm9tRW50cmllcyhPYmplY3Qua2V5cyhwYXRjaCku',
  'bWFwKGZpZWxkPT5bZmllbGQsYmFzZVtmaWVsZF1dKSk7CiAgICB3aGlsZSh0cnVlKXsKICAgICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnc2V0dGlu',
  'Z3NVcGRhdGUnLHNldHRpbmdzVmVyc2lvbixwYXRjaCxiZWZvcmUpOwogICAgICBpZighcmVzcG9uc2UuY29uZmxpY3RzKXsKICAgICAgICBzZXR0aW5nc1Zl',
  'cnNpb249cmVzcG9uc2UudmVyc2lvbjsKICAgICAgICBwcmVmZXJlbmNlcz17Li4ucHJlZmVyZW5jZXMsLi4ucmVzcG9uc2Uuc2V0dGluZ3MsbG9nOlt7YXQ6',
  'RGF0ZS5ub3coKSx0ZXh0fSwuLi5wcmVmZXJlbmNlcy5sb2ddfTsKICAgICAgICBkaWRTYXZlKE9iamVjdC5rZXlzKHBhdGNoKS5sZW5ndGg/dGV4dDon5pyA',
  '5paw44Gu6Kit5a6a44KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAgICB9CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29u',
  'ZmxpY3RDaG9pY2VzKHJlc3BvbnNlLmNvbmZsaWN0cyxyZXNwb25zZS5zZXR0aW5ncyxwYXRjaCk7CiAgICAgIGlmKCFjaG9pY2VzKXJldHVybjsKICAgICAg',
  'Zm9yKGNvbnN0IGZpZWxkIG9mIHJlc3BvbnNlLmNvbmZsaWN0cyl7CiAgICAgICAgaWYoY2hvaWNlc1tmaWVsZF09PT0nbGF0ZXN0JylkZWxldGUgcGF0Y2hb',
  'ZmllbGRdOwogICAgICAgIGJlZm9yZVtmaWVsZF09cmVzcG9uc2Uuc2V0dGluZ3NbZmllbGRdOwogICAgICB9CiAgICB9CiAgfSk7Cn0KYXN5bmMgZnVuY3Rp',
  'b24gc2F2ZUVkaXQoaXRlbSx2YWx1ZXMpewogIGNvbnN0IHtmbG93LC4uLmVkaXRhYmxlfT12YWx1ZXM7CiAgY29uc3QgcGF0Y2g9Y2hhbmdlZEZpZWxkcyhp',
  'dGVtLGVkaXRhYmxlKTsKICBsZXQgYmVmb3JlPXsuLi5pdGVtfTsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICB3aGlsZSh0cnVlKXsKICAgICAg',
  'Y29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxwYXRjaH0sJ2VkaXQnLGJlZm9yZSk7CiAg',
  'ICAgIGlmKCFyZXNwb25zZS5jb25mbGljdHMpewogICAgICAgIGFjY2VwdEl0ZW0ocmVzcG9uc2UsT2JqZWN0LmtleXMocGF0Y2gpLmxlbmd0aD8n55m66YCB',
  '5L6d6aC844KS5pu05paw44GX44G+44GX44GfJzon5pyA5paw44Gu5YaF5a6544KS5L+d5oyB44GX44G+44GX44GfJyk7CiAgICAgICAgcmV0dXJuOwogICAg',
  'ICB9CiAgICAgIGNvbnN0IGZpZWxkcz1yZXNwb25zZS5jb25mbGljdHMuaW5jbHVkZXMoJ3JvdXRlJyk/cmVzcG9uc2UuY29uZmxpY3RzLmZpbHRlcihmaWVs',
  'ZD0+ZmllbGQhPT0nc3RvcmUnJiZmaWVsZCE9PSdtZXRob2QnKTpyZXNwb25zZS5jb25mbGljdHM7CiAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxp',
  'Y3RDaG9pY2VzKGZpZWxkcyxyZXNwb25zZS5pdGVtLHBhdGNoKTsKICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICBmb3IoY29uc3QgZmllbGQgb2Yg',
  'ZmllbGRzKXsKICAgICAgICBpZihmaWVsZD09PSdyb3V0ZScpewogICAgICAgICAgaWYoY2hvaWNlcy5yb3V0ZT09PSdsYXRlc3QnKXtkZWxldGUgcGF0Y2gu',
  'c3RvcmU7ZGVsZXRlIHBhdGNoLm1ldGhvZDt9CiAgICAgICAgICBlbHNlIHtwYXRjaC5zdG9yZT1lZGl0YWJsZS5zdG9yZTtwYXRjaC5tZXRob2Q9ZWRpdGFi',
  'bGUubWV0aG9kO30KICAgICAgICAgIGZvcihjb25zdCBuYW1lIG9mIFsnc3RvcmUnLCdtZXRob2QnLCdzdGF0ZScsJ3N0YXRlUmV2aXNpb24nLCdxclJldmlz',
  'aW9uJ10pYmVmb3JlW25hbWVdPXJlc3BvbnNlLml0ZW1bbmFtZV07CiAgICAgICAgfWVsc2V7CiAgICAgICAgICBpZihjaG9pY2VzW2ZpZWxkXT09PSdsYXRl',
  'c3QnKWRlbGV0ZSBwYXRjaFtmaWVsZF07CiAgICAgICAgICBiZWZvcmVbZmllbGRdPXJlc3BvbnNlLml0ZW1bZmllbGRdOwogICAgICAgIH0KICAgICAgfQog',
  'ICAgfQogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0u',
  'aWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3Bl',
  'cmF0aW9uPSd0cmFuc2l0aW9uJyxiZWZvcmUpewogIGlmKG9wZXJhdGlvbj09PSd0cmFuc2l0aW9uJyl7CiAgICB0cnl7CiAgICAgIGF3YWl0IHVwZGF0aW5n',
  'KGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJVcGRhdGUnLGl0ZW0udmVyc2lvbix7aWQ6aXRlbS5pZCxzdGF0ZTppdGVtLnN0YXRlfSxv',
  'cGVyYXRpb24sYmVmb3JlKSx0ZXh0KSk7CiAgICB9Y2F0Y2goZXJyb3IpewogICAgICBpZihlcnJvci5tZXNzYWdlLmluY2x1ZGVzKCfmk43kvZzjgZfnm7Tj',
  'gZfjgabjgY/jgaDjgZXjgYQnKSl7CiAgICAgICAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgICAgICAgYXdhaXQgc3luYyh0cnVlKTsKICAg',
  'ICAgfQogICAgICB0aHJvdyBlcnJvcjsKICAgIH0KICB9ZWxzZSBhd2FpdCB1cGRhdGluZyhhc3luYygpPT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVy',
  'VXBkYXRlJyxpdGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBzaGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9',
  'cm9sZT09PSdhZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1bdGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUs',
  'aXRlbS5zdG9yZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9z',
  'L3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4o',
  'J1xuJyk7CiAgY29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVSSUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F',
  '44Gn5YWx5pyJJywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwvcD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRl',
  'eHRhcmVhIHJvd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRpdiBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNo',
  'YXJlLWxpbmsiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9IicrZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+',
  'JytidG4oJ2NvcHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBmaWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4',
  'dGFyZWEnKTsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMo',
  'KT0+ewogICAgZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQuZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZp',
  'Z2F0b3IuY2xpcGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9n',
  'LnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6DjgpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafj',
  'grPjg5Tjg7zjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7',
  'CiAgc2hvdyh0aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0',
  'dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVtKXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dv',
  'cmtlcic/J+euoeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0',
  'ZW0pfTxmb3JtPjxsYWJlbD5RUueUu+WDj++8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOBvuOBp++8iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFn',
  'ZSIgYWNjZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9',
  'InN1Ym1pdCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmls',
  'ZT1mb3JtLmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5j',
  'bHVkZXMoZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C5Lul5LiL44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLp',
  'gbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQgY3JlYXRlSW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3Nl',
  'KCk7fQogICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OBp+OBl+OBn+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OB',
  'j+OBoOOBleOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3QgYmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNv',
  'bHZlLHJlamVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsKICAgICAgICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0',
  'cmluZyhyZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25lcnJvcj0oKT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3j',
  'gb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRBc0RhdGFVUkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBsZXQg',
  'YmVmb3JlPWl0ZW07CiAgICAgIHdoaWxlKHRydWUpewogICAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZl',
  'cnNpb24sZmlsZS50eXBlLGJhc2U2NCxiZWZvcmUpOwogICAgICAgIGlmKCFyZXN1bHQuY29uZmxpY3RzKXthY2NlcHRJdGVtKHJlc3VsdCwnUVLnlLvlg4/j',
  'gpLkv53lrZjjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGNvbnN0IGNob2ljZXM9YXdhaXQgY29uZmxpY3RDaG9pY2VzKFsncXInXSxyZXN1bHQu',
  'aXRlbSx7fSk7CiAgICAgICAgaWYoIWNob2ljZXMpcmV0dXJuOwogICAgICAgIGlmKGNob2ljZXMucXI9PT0nbGF0ZXN0Jyl7YWNjZXB0SXRlbShyZXN1bHQu',
  'aXRlbSwn5pyA5paw44GuUVLnlLvlg4/jgpLkv53mjIHjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogICAgICAgIGJlZm9yZT17Li4uYmVmb3JlLHFyUmV2aXNp',
  'b246cmVzdWx0Lml0ZW0ucXJSZXZpc2lvbn07CiAgICAgIH0KICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNob3coJ+eZ',
  'uumAgeeUqFFS44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+Jyk7CiAg',
  'Y29uc3QgaGVhZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdx',
  'clJlYWQnLGl0ZW0uaWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9wbmcnLCdp',
  'bWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP44GC44KK',
  '44G+44Gb44KT44CCJyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhRUuOCs+OD',
  'vOODiSc7CiAgICBpbWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3Io',
  'J1tyb2xlPXN0YXR1c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFsb2cucXVl',
  'cnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJv',
  'ci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1h',
  'Y3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57aWYoc2F2',
  'aW5nKWV2ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn5qKx5YyF',
  '5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwKICBub3Rp',
  'Znk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxlZCcsJ+eZ',
  'uumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVudCl7CiAg',
  'Y29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBjb25zdCBu',
  'YW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1pZF0nKT8u',
  'ZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAucXVlcnlT',
  'ZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7cmVuZGVy',
  'Q2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0OwogICAg',
  'Zm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUoJ2FyaWEt',
  'cHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0aCgnc2V0',
  'dGluZ3MtJykpe3VwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRpdCgpO3JldHVybjt9CiAgaWYoIWl0ZW0pcmV0',
  'dXJuOwogIGlmKHdvcmtlclByZXZpZXcoKSYmbmFtZSE9PSdxcicpcmV0dXJuOwogIGlmKG5hbWU9PT0nZWRpdCcpe2VkaXQoaXRlbSk7cmV0dXJuO30KICBp',
  'ZihuYW1lPT09J3FyJyl7aW1hZ2UoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J2xpbmUnKXtzaGFyZUxpbmUoaXRlbSk7cmV0dXJuO30KICBpZihuYW1l',
  'PT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1bmRvJyl7CiAgICBjb25zdCBw',
  'cmV2aW91cz0haXRlbS5mbG93LnBhY2smJml0ZW0uc3RhdGU9PT0nZG9uZSc/J3dhaXRpbmcnOnN0YXR1c2VzW3N0YXR1c2VzLmluZGV4T2YoaXRlbS5zdGF0',
  'ZSktMV07CiAgICBpZihwcmV2aW91cyljb25maXJtQWN0aW9uKCfnirbmhYvjgpLmiLvjgZknLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOAjCR7c3RhdGVzW3By',
  'ZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn54q25oWL44KS5oi744GZJywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3VzfSwn54q2',
  '5oWL44KS5oi744GX44G+44GX44GfJywndHJhbnNpdGlvbicsaXRlbSkpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0',
  'ZW0pKXtmbGFzaCgn5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1',
  'cm47fQogIGNvbnN0IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09J3BhY2snKXthd2FpdCBwdXQoey4uLml0ZW0s',
  'c3RhdGU6bmV4dH0sJ+aiseWMhea4iOOBv+OBq+OBl+OBvuOBl+OBnycsJ3RyYW5zaXRpb24nLGl0ZW0pO3JldHVybjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9',
  'PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0',
  'KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnjg4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7llYblk4Hjga7nmbrpgIHjga/lrozk',
  'uobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+44GZ44GL77yfJzsKICBjb25maXJtQWN0',
  'aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVz',
  'W25leHRdfeOBq+OBl+OBvuOBl+OBn2AsJ3RyYW5zaXRpb24nLGl0ZW0pKTsKfQpjb25zdCBsb2dpbj1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9naW4n',
  'KTsKY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxsJyk7CmNvbnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVlcnlTZWxlY3Rvcign',
  'I3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7CiAgaXRlbXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1h',
  'LmNyZWF0ZWQpOwogIGlmKHJlc3VsdC5yb2xlPT09J2FkbWluJyl7CiAgICBzZXR0aW5nc1ZlcnNpb249cmVzdWx0LnZlcnNpb247CiAgICBwcmVmZXJlbmNl',
  'cz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpLC4uLnJlc3VsdC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZ307CiAgfQp9CmFzeW5jIGZ1',
  'bmN0aW9uIHN5bmMobWFudWFsPWZhbHNlKXsKICBpZighYWNjb3VudHx8c2F2aW5nfHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9wZW4pcmV0dXJuOwog',
  'IGNvbnN0IHNlcXVlbmNlPXdyaXRlU2VxdWVuY2UsIGFjdGl2ZUtleT1rZXk7CiAgcmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCBy',
  'ZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGlmKGFjY291bnQmJmFjdGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0ZVNlcXVlbmNlJiYh',
  'c2F2aW5nJiYhZGlhbG9nLm9wZW4pewogICAgICBjb25zdCB1cGRhdGU9SlNPTi5zdHJpbmdpZnkoaXRlbXMpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0Lml0',
  'ZW1zKXx8c2V0dGluZ3NWZXJzaW9uIT09KHJlc3VsdC52ZXJzaW9uPz9zZXR0aW5nc1ZlcnNpb24pfHxKU09OLnN0cmluZ2lmeShwcmVmZXJlbmNlcy5sb2cp',
  'IT09SlNPTi5zdHJpbmdpZnkocmVzdWx0LmxvZz8/cHJlZmVyZW5jZXMubG9nKTsKICAgICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgICAgaWYodXBkYXRl',
  'JiZkb2N1bWVudC5hY3RpdmVFbGVtZW50Py5pZCE9PSdzZWFyY2gnKXJlbmRlcigpOwogICAgICBlbHNlIGlmKHVwZGF0ZSYmcm9sZSE9PSdzZXR0aW5ncycp',
  'cmVuZGVyQ2FyZHMoKTsKICAgICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICB9CiAgfWNh',
  'dGNoKGVycm9yKXtpZihhY2NvdW50KXN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacn+OBp+OBjeOBvuOBm+OCk+OBp+OBl+OBn+OAguWGjeippuihjOOB',
  'l+OBpuOBj+OBoOOBleOBhOOAgic7fQogIGZpbmFsbHl7cmVmcmVzaEluUHJvZ3Jlc3M9ZmFsc2U7fQogIGlmKG1hbnVhbClmbGFzaChzeW5jU3RhdHVzLnRl',
  'eHRDb250ZW50KTsKfQpmdW5jdGlvbiBzaWduT3V0KCl7CiAgYWNjb3VudD1udWxsO2tleT0nJztpdGVtcz1bXTtzZXNzaW9uU3RvcmFnZS5yZW1vdmVJdGVt',
  'KCdzaGlwcGluZy1wcm9kdWN0aW9uLWtleScpOwogIGlmKGRpYWxvZy5vcGVuKWRpYWxvZy5jbG9zZSgpO2FwcC5yZXBsYWNlQ2hpbGRyZW4oKTtzaGVsbC5o',
  'aWRkZW49dHJ1ZTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49dHJ1ZTsKICBsb2dpbi5oaWRkZW49ZmFsc2U7bG9naW4uZWxlbWVu',
  'dHMua2V5LnZhbHVlPScnO2xvZ2luLmVsZW1lbnRzLmtleS5mb2N1cygpOwp9CmFzeW5jIGZ1bmN0aW9uIHNpZ25Jbih2YWx1ZSl7CiAga2V5PXZhbHVlLnRy',
  'aW0oKS50b0xvd2VyQ2FzZSgpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwogICAgYWNjb3VudD1yZXN1bHQucm9s',
  'ZTtyb2xlPWFjY291bnQ7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJzsKICAgIHF1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0Owog',
  'ICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgIHNlc3Npb25TdG9yYWdlLnNldEl0ZW0oJ3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5JyxrZXkpOwogICAgbG9n',
  'aW4uaGlkZGVuPXRydWU7c2hlbGwuaGlkZGVuPWZhbHNlO2RvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRlbj1mYWxzZTsKICAgIGxvZ2luLmVs',
  'ZW1lbnRzLmtleS52YWx1ZT0nJzsKICAgIHN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgcmVu',
  'ZGVyKCk7CiAgICBvcGVuSW1wb3J0KCk7CiAgfWNhdGNoKGVycm9yKXtrZXk9Jyc7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENv',
  'bnRlbnQ9ZXJyb3IubWVzc2FnZTt9Cn0KbG9naW4uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBldmVudD0+ewogIGV2ZW50LnByZXZlbnREZWZh',
  'dWx0KCk7Y29uc3QgYnV0dG9uPWxvZ2luLnF1ZXJ5U2VsZWN0b3IoJ2J1dHRvbicpOwogIGJ1dHRvbi5kaXNhYmxlZD10cnVlO2xvZ2luLnF1ZXJ5U2VsZWN0',
  'b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PScnOwogIHRyeXthd2FpdCBzaWduSW4obG9naW4uZWxlbWVudHMua2V5LnZhbHVlKTt9ZmluYWxseXti',
  'dXR0b24uZGlzYWJsZWQ9ZmFsc2U7fQp9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ291dCcpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+',
  'e2lmKCFzYXZpbmcpc2lnbk91dCgpO30pOwpkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYycpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+c3lu',
  'Yyh0cnVlKSk7CnJvbGVzLmZvckVhY2gobmFtZT0+ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignIycrbmFtZSkuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgp',
  'PT57CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fHJvbGU9PT1uYW1lfHxzYXZpbmcpcmV0dXJuOwogIHJvbGU9bmFtZTtmaWx0ZXI9cm9sZT09PSdhZG1pbic/',
  'J2FsbCc6J29wZW4nO3F1ZXJ5PScnO3N0b3JlRmlsdGVyPScnO2xpbWl0PTI0O3JlbmRlcigpO2lmKHJvbGU9PT0nYWRtaW4nKW9wZW5JbXBvcnQoKTsKfSkp',
  'OwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkpOwph',
  'cHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52YWx1',
  'ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQuaWQ9',
  'PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmxldCBhcnRlcnlPcGVuaW5nPWZhbHNlOwphc3lu',
  'YyBmdW5jdGlvbiBvcGVuQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50KXsKICBpZihhcnRlcnlPcGVuaW5nKXJldHVybjsKICBhcnRlcnlPcGVuaW5nPXRydWU7CiAg',
  'Y29uc3QgYWN0aXZlPWtleTsKICB0cnl7CiAgICBjb25zdCBkYXRhPWF3YWl0IGNhbGwoJ2FydGVyeURyYWZ0JyxmcmFnbWVudCk7CiAgICBpZihhY3RpdmU9',
  'PT1rZXkmJmFjY291bnQ9PT0nYWRtaW4nJiZyb2xlPT09J2FkbWluJyYmIWRpYWxvZy5vcGVuKXJlbmRlckFydGVyeUltcG9ydChmcmFnbWVudCxkYXRhKTsK',
  'ICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KICBmaW5hbGx5e2FydGVyeU9wZW5pbmc9ZmFsc2U7fQp9CmZ1bmN0aW9uIHJlbmRlckFy',
  'dGVyeUltcG9ydChmcmFnbWVudCxkYXRhKXsKICBjb25zdCB7cGF5bG9hZCxleGlzdGluZyxhc3NpZ25tZW50LHN1Z2dlc3Rpb24sY2hhbmdlZH09ZGF0YTsK',
  'ICBjb25zdCBpc01hbnVhbD1hc3NpZ25tZW50PT09bnVsbDsKICBjb25zdCBzYXZlZD1uZXcgTWFwKGV4aXN0aW5nLm1hcChwYXJjZWw9PltwYXJjZWwubnVt',
  'YmVyLHBhcmNlbF0pKTsKICBjb25zdCByb3V0ZVN0b3Jlcz1bLi4ubmV3IFNldChwcmVmZXJlbmNlcy5yb3V0ZXMubWFwKHJvdXRlPT5yb3V0ZS5zdG9yZSkp',
  'XTsKICBjb25zdCByb3V0ZXM9b3B0aW9ucyhbWycnLCfnmbrpgIHloLTmiYDjgpLpgbjmip4nXSwuLi5yb3V0ZVN0b3Jlcy5tYXAodj0+W3Ysdl0pXSxzdWdn',
  'ZXN0aW9uPy5zdG9yZT8/JycpOwogIGNvbnN0IGdldERlZmF1bHQ9KG51bWJlcixpbmRleCk9PmFzc2lnbm1lbnQ/LltudW1iZXItMV0/LltpbmRleF0/PzA7',
  'CiAgY29uc3QgcGFyY2VsRmllbGRzPUFycmF5LmZyb20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxpbmRleCk9PnsKICAgIGNvbnN0IG51bWJl',
  'cj1pbmRleCsxLCByZWNvcmQ9c2F2ZWQuZ2V0KG51bWJlcik7CiAgICBjb25zdCBxdWFudGl0aWVzPXBheWxvYWQuaXRlbXMubWFwKChpdGVtLGkpPT57CiAg',
  'ICAgIGNvbnN0IHZhbHVlPWdldERlZmF1bHQobnVtYmVyLGkpLCBsYWJlbD1lc2MoaXRlbS5sYWJlbCsn77yI5YWoJytpdGVtLnF1YW50aXR5KyfvvIknKTsK',
  'ICAgICAgaWYoIWlzTWFudWFsJiYhdmFsdWUpcmV0dXJuICcnOwogICAgICByZXR1cm4gaXNNYW51YWw/JzxsYWJlbD4nK2xhYmVsKyc8aW5wdXQgbmFtZT0i',
  'cS0nK251bWJlcisnLScraSsnIiB0eXBlPSJudW1iZXIiIG1pbj0iMCIgbWF4PSInK2l0ZW0ucXVhbnRpdHkrJyIgc3RlcD0iMSIgdmFsdWU9IicrdmFsdWUr',
  'JyIgcmVxdWlyZWQ+PC9sYWJlbD4nCiAgICAgICAgOic8bGk+JytsYWJlbCsnIMOXICcrdmFsdWUrJzwvbGk+JzsKICAgIH0pLmpvaW4oJycpOwogICAgY29u',
  'c3Qgc3RhdHVzPXJlY29yZD8nPHA+55m76Yyy5riI44G/IMK3ICcrZXNjKHN0YXRlc1tyZWNvcmQuc3RhdGVdPz9yZWNvcmQuc3RhdGUpKyc8L3A+JzonPGxh',
  'YmVsIGNsYXNzPSJjaGVjayI+PGlucHV0IHR5cGU9ImNoZWNrYm94IiBuYW1lPSJwYXJjZWwiIHZhbHVlPSInK251bWJlcisnIiBjaGVja2VkPuOBk+OBruiN',
  't+eJqeOCkueZu+mMsjwvbGFiZWw+JzsKICAgIHJldHVybiAnPGZpZWxkc2V0PjxsZWdlbmQ+6I2354mpICcrbnVtYmVyKycgwrcgJytlc2MocGF5bG9hZC5w',
  'YXJjZWxHcm91cElkKyc6JytudW1iZXIpKyc8L2xlZ2VuZD4nK3N0YXR1cysKICAgICAgKGNoYW5nZWQ/Jyc6aXNNYW51YWw/cXVhbnRpdGllczonPHVsPicr',
  'cXVhbnRpdGllcysnPC91bD4nKSsKICAgICAgKCFjaGFuZ2VkJiYhcmVjb3JkPyc8bGFiZWw+5Luj6KGo5YaZ55yfPHNlbGVjdCBuYW1lPSJwaG90by0nK251',
  'bWJlcisnIj48L3NlbGVjdD48L2xhYmVsPic6JycpKyc8L2ZpZWxkc2V0Pic7CiAgfSkuam9pbignJyk7CiAgY29uc3Qgcm91dGVGaWVsZHM9JzxsYWJlbD7n',
  'mbrpgIHloLTmiYA8c2VsZWN0IG5hbWU9InJvdXRlLXN0b3JlIiByZXF1aXJlZD4nK3JvdXRlcysnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+55m66YCB5pa5',
  '5rOVPHNlbGVjdCBuYW1lPSJyb3V0ZS1tZXRob2QiIHJlcXVpcmVkPjwvc2VsZWN0PjwvbGFiZWw+JzsKICBjb25zdCBzdWJtaXQ9Y2hhbmdlZHx8ZXhpc3Rp',
  'bmcubGVuZ3RoPT09cGF5bG9hZC5wYXJjZWxDb3VudD8nJzpyb3V0ZUZpZWxkcysnPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7pgbjj',
  'gpPjgaDojbfnianjgpLnmbvpjLLjgZnjgos8L2J1dHRvbj4nOwogIGNvbnN0IHdhcm5pbmc9Y2hhbmdlZD8nPHAgY2xhc3M9ImVycm9yIj5BcnRlcnnjga7m',
  'mI7ntLDjgYzliJ3lm57kv53lrZjmmYLjgYvjgonlpInjgo/jgorjgb7jgZfjgZ/jgILml6LlrZjkvp3poLzjga/kuIrmm7jjgY3jgZvjgZrjgIHmrovjgorj',
  'ga7ojbfnianjga/nmbvpjLLjgafjgY3jgb7jgZvjgpPjgII8L3A+JzonJzsKICBjb25zdCBhbGxTYXZlZD0hY2hhbmdlZCYmZXhpc3RpbmcubGVuZ3RoPT09',
  'cGF5bG9hZC5wYXJjZWxDb3VudD8nPHAgcm9sZT0ic3RhdHVzIj7jgZnjgbnjgabjga7ojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZnjgII8L3A+JzonJzsK',
  'ICBzaG93KCdBcnRlcnnjgYvjgonnmbrpgIHkvp3poLzjgpLnmbvpjLInLCc8cD7lh7rojbfnlarlj7cgJytlc2MocGF5bG9hZC5zb3VyY2VPcmRlcklkKSsn',
  'IMK3ICcrZXNjKHBheWxvYWQucGxhdGZvcm0pKyc8L3A+PHAgY2xhc3M9InN1YnRsZSI+QXJ0ZXJ544Gu55m66YCB5oOF5aCx77yaJytlc2MoW3BheWxvYWQu',
  'bWV0aG9kLHBheWxvYWQucGF0dGVybk5hbWVdLmZpbHRlcihCb29sZWFuKS5qb2luKCcgwrcgJykpKyc8L3A+Jyt3YXJuaW5nK2FsbFNhdmVkKyc8Zm9ybT4n',
  'K3BhcmNlbEZpZWxkcytzdWJtaXQrJzwvZm9ybT4nKTsKICBpZighc3VibWl0KXJldHVybjsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdm',
  'b3JtJyksIHBsYWNlPWZvcm0uZWxlbWVudHNbJ3JvdXRlLXN0b3JlJ10sIG1ldGhvZD1mb3JtLmVsZW1lbnRzWydyb3V0ZS1tZXRob2QnXTsKICBjb25zdCBx',
  'dWFudGl0aWVzPSgpPT5hc3NpZ25tZW50Pz9BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PnBheWxvYWQuaXRlbXMubWFw',
  'KChfLGkpPT5OdW1iZXIoZm9ybS5lbGVtZW50c1sncS0nKyhuKzEpKyctJytpXS52YWx1ZSkpKTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBj',
  'b25zdCBjaG9pY2VzPXByZWZlcmVuY2VzLnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlLnN0b3JlPT09cGxhY2UudmFsdWUpLm1hcChyb3V0ZT0+W3JvdXRl',
  'Lm1ldGhvZCxyb3V0ZS5tZXRob2RdKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbWycnLCfnmbrpgIHmlrnms5XjgpLpgbjmip4nXSwuLi5jaG9p',
  'Y2VzXSxwbGFjZS52YWx1ZT09PXN1Z2dlc3Rpb24/LnN0b3JlP3N1Z2dlc3Rpb24/Lm1ldGhvZDonJyk7CiAgICBpZihjaG9pY2VzLmxlbmd0aD09PTEpbWV0',
  'aG9kLnZhbHVlPWNob2ljZXNbMF1bMF07CiAgfTsKICBjb25zdCB1cGRhdGVQaG90b3M9KCk9PnsKICAgIGNvbnN0IGdyaWQ9cXVhbnRpdGllcygpOwogICAg',
  'Z3JpZC5mb3JFYWNoKChyb3csaW5kZXgpPT57CiAgICAgIGNvbnN0IHNlbGVjdD1mb3JtLmVsZW1lbnRzWydwaG90by0nKyhpbmRleCsxKV07CiAgICAgIGlm',
  'KCFzZWxlY3QpcmV0dXJuOwogICAgICBjb25zdCBwaG90b3M9Wy4uLm5ldyBNYXAocGF5bG9hZC5pdGVtcy5mbGF0TWFwKChpdGVtLGkpPT5yb3dbaV0+MCYm',
  'aXRlbS5waG90b1VybD9bW2l0ZW0ucGhvdG9VcmwsaXRlbS5sYWJlbF1dOltdKSldOwogICAgICBjb25zdCBjaG9zZW49cGhvdG9zLnNvbWUoKFt1cmxdKT0+',
  'dXJsPT09c2VsZWN0LnZhbHVlKT9zZWxlY3QudmFsdWU6cGhvdG9zWzBdPy5bMF0/PycnOwogICAgICBzZWxlY3QuaW5uZXJIVE1MPW9wdGlvbnMoW1snJywn',
  '5YaZ55yf44Gq44GXJ10sLi4ucGhvdG9zXSxjaG9zZW4pOwogICAgfSk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHVwZGF0ZU1l',
  'dGhvZHMpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0Lm5hbWU/LnN0YXJ0c1dpdGgoJ3EtJykpdXBk',
  'YXRlUGhvdG9zKCk7fSk7CiAgdXBkYXRlTWV0aG9kcygpO3VwZGF0ZVBob3RvcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgY3VycmVudD0+ewogICAgY29uc3Qg',
  'bnVtYmVycz1bLi4ubmV3IEZvcm1EYXRhKGN1cnJlbnQpLmdldEFsbCgncGFyY2VsJyldLm1hcChOdW1iZXIpOwogICAgY29uc3QgcGhvdG9zPUFycmF5LmZy',
  'b20oe2xlbmd0aDpwYXlsb2FkLnBhcmNlbENvdW50fSwoXyxuKT0+Zm9ybS5lbGVtZW50c1sncGhvdG8tJysobisxKV0/LnZhbHVlPz8nJyk7CiAgICBhd2Fp',
  'dCB1cGRhdGluZyhhc3luYygpPT57CiAgICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdhcnRlcnlTYXZlJyxmcmFnbWVudCx7bnVtYmVycyxhc3NpZ25t',
  'ZW50OnF1YW50aXRpZXMoKSxzdG9yZTpwbGFjZS52YWx1ZSxtZXRob2Q6bWV0aG9kLnZhbHVlLHBob3Rvc30pOwogICAgICBjb25zdCBjaGFuZ2VkSWRzPW5l',
  'dyBTZXQocmVzdWx0LmNyZWF0ZWQubWFwKGl0ZW09Pml0ZW0uaWQpKTsKICAgICAgaXRlbXM9Wy4uLnJlc3VsdC5jcmVhdGVkLC4uLml0ZW1zLmZpbHRlcihp',
  'dGVtPT4hY2hhbmdlZElkcy5oYXMoaXRlbS5pZCkpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICAgICAgZmlsdGVyPSdhbGwnO3N0b3Jl',
  'RmlsdGVyPScnO3F1ZXJ5PScnO2xpbWl0PTI0OwogICAgICBkaWRTYXZlKHJlc3VsdC5jcmVhdGVkLmxlbmd0aD8nQXJ0ZXJ544Gu55m66YCB5L6d6aC844KS',
  'JytyZXN1bHQuY3JlYXRlZC5sZW5ndGgrJ+S7tueZu+mMsuOBl+OBvuOBl+OBnyc6J+mBuOOCk+OBoOiNt+eJqeOBr+eZu+mMsua4iOOBv+OBp+OBmScpOwog',
  'ICAgICBjb25zdCBhZnRlcj1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgICBpZihhZnRlci5leGlzdGluZy5sZW5ndGg9PT1hZnRl',
  'ci5wYXlsb2FkLnBhcmNlbENvdW50KXtwZW5kaW5nSW1wb3J0PW51bGw7Z29vZ2xlLnNjcmlwdC5oaXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7fQogICAg',
  'ICByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsYWZ0ZXIpOwogICAgfSk7CiAgfSk7Cn0KZnVuY3Rpb24gb3BlbkltcG9ydCgpewogIGlmKGFjY291bnQh',
  'PT0nYWRtaW4nfHxyb2xlIT09J2FkbWluJ3x8IXBlbmRpbmdJbXBvcnR8fGRpYWxvZy5vcGVuKXJldHVybjsKICBpZihwZW5kaW5nSW1wb3J0LnNvdXJjZT09',
  'PSdhcnRlcnknKXtvcGVuQXJ0ZXJ5SW1wb3J0KHBlbmRpbmdJbXBvcnQuZnJhZ21lbnQpO3JldHVybjt9CiAgdHJ5e2VkaXQobnVsbCxwZW5kaW5nSW1wb3J0',
  'KTt9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlvbihsb2NhdGlvbj0+ewogIGNvbnN0',
  'IHZhbHVlPWxvY2F0aW9uLmhhc2g7CiAgaWYodmFsdWU/LnN0YXJ0c1dpdGgoJ2FydGVyeT0nKSl7CiAgICBjb25zdCBmcmFnbWVudD12YWx1ZS5zbGljZSgn',
  'YXJ0ZXJ5PScubGVuZ3RoKTsKICAgIGlmKGZyYWdtZW50Lmxlbmd0aD4xODAwMCl7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOBjOmVt+OBmeOBjuOBvuOBmeOA',
  'gicpO3JldHVybjt9CiAgICB0cnl7CiAgICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQoZnJhZ21lbnQpKTsKICAgICAgaWYo',
  'IWRhdGF8fGRhdGEuc291cmNlIT09J2FydGVyeSd8fGRhdGEudmVyc2lvbiE9PTF8fCFBcnJheS5pc0FycmF5KGRhdGEuaXRlbXMpKXRocm93IEVycm9yKCdp',
  'bnZhbGlkJyk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZTonYXJ0ZXJ5JyxmcmFnbWVudH07CiAgICAgIG9wZW5JbXBvcnQoKTsKICAgIH1jYXRjaChl',
  'cnJvcil7Zmxhc2goJ0FydGVyeemAo+aQulVSTOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KICAgIHJldHVybjsKICB9CiAgaWYo',
  'IXZhbHVlPy5zdGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5sZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBh',
  'cnNlKGRlY29kZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3Vy',
  'Y2VPcmRlcklkIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0nc3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9y',
  'KCfnmbrpgIHkvp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIInKTsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VP',
  'cmRlcklkLGNvZGU6ZGF0YS5jb2RlLG5hbWU6ZGF0YS5uYW1lLHBsYXRmb3JtOmRhdGEucGxhdGZvcm0sbWV0aG9kOmRhdGEubWV0aG9kLHBob3RvVXJsOnNh',
  'ZmVVcmwoZGF0YS5waG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumA',
  'geS+nemgvOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpO30KfSk7CmNvbnN0IHNhdmVkS2V5PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0o',
  'J3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5Jyk7CmlmKHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3Vt',
  'ZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50',
  'LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48L2h0bWw+Cg=='
].join('');
