const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();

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
  return {...item,qr:item.qr ? true : null,version:revision};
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
function settingsUpdate(key,version,input) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ設定を変更できます。');
  return locked_(()=>{
    const existing=settings_(ctx);
    if(existing.version!==version)throw Error('別の端末で設定が更新されました。同期してからやり直してください。');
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
    ctx.settings.getRange(1,1,1,2).setValues([[version+1,json]]);
    audit_(ctx,'発送設定を更新');
    return {version:version+1,settings:updated};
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
function orderUpdate(key,version,input,operation) {
  const ctx=context_(key);
  const id=id_(input.id);
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(operation==='instrument'&&ctx.role!=='admin')throw Error('管理者のみ発送依頼を登録できます。');
    if(operation==='instrument'&&record)return {item:view_(record.item,record.version),existing:true};
    if((record?.version??0)!==version)throw Error('別の端末でこの依頼が更新されました。同期してからやり直してください。');
    const old=record?.item;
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
      item={...(old?.external?{external:old.external}:{}),id,code:text_(input.code,100,true),name:text_(input.name,100,true),platform:text_(input.platform,100,true),
        store,method,location:text_(input.location??'',100,false),instructions:text_(input.instructions??'',1000,false),photoUrl,
        flow:{qrBy:rule.qrBy,pack:rule.pack},state:changed?'waiting':old.state,created:old?.created??TS(),qr:changed?null:old.qr};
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
function qrUpload(key,id,version,mime,base64) {
  const ctx=context_(key);
  id_(id);
  if(!MIME.includes(mime)||typeof base64!=='string'||base64.length>Math.ceil(LIMIT_IMAGE/3)*4)throw Error('5 MB以下のPNG・JPEG・WebPを選んでください。');
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if(!record||record.version!==version)throw Error('依頼が更新されました。同期してから登録してください。');
    const item=record.item;
    if(item.flow.qrBy!==ctx.role||['notified','cancelled'].includes(item.state))throw Error('このQR画像を更新できません。');
    const bytes=Utilities.base64Decode(base64);
    const b=bytes.map(n=>n&255);
    const valid=mime==='image/png'?b[0]===137&&b[1]===80&&b[2]===78&&b[3]===71
      :mime==='image/jpeg'?b[0]===255&&b[1]===216&&b[2]===255
      :b[0]===82&&b[1]===73&&b[2]===70&&b[3]===70&&b[8]===87&&b[9]===69&&b[10]===66&&b[11]===80;
    if(!valid||bytes.length>LIMIT_IMAGE)throw Error('画像形式が正しくありません。');
    const file=DriveApp.getFolderById(ctx.folder).createFile(Utilities.newBlob(bytes,mime,id+'-'+(version+1)));
    let result;
    try {result=writeOrder_(ctx,record,{...item,qr:file.getId()});}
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
  'KGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0b24uZGF0YXNldC5pbmRleCks',
  'IGxpc3Q9cHJlZmVyZW5jZXNba2V5XSwgZW50cnk9bGlzdFtpbmRleF07CiAgY29uc3QgbGFiZWw9e3BsYWNlczon55m66YCB5aC05omAJyxtZXRob2RzOifn',
  'mbrpgIHmlrnms5UnLHJvdXRlczon55m66YCB44Or44O844OrJ31ba2V5XTsKICBjb25zdCBmaWVsZD1rZXk9PT0ncGxhY2VzJz8nc3RvcmUnOidtZXRob2Qn',
  'OwogIGNvbnN0IHBlcnNpc3Q9KGNoYW5nZXMsdGV4dCk9PmNvbW1pdChpdGVtcyx0ZXh0LHRydWUsdGV4dCx7Li4ucHJlZmVyZW5jZXMsLi4uY2hhbmdlc30p',
  'OwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy1kZWxldGUnKXsKICAgIGNvbnN0IHRpdGxlPWtleT09PSdyb3V0ZXMnP2VudHJ5LnN0b3JlKycgwrcgJytlbnRy',
  'eS5tZXRob2Q6ZW50cnk7CiAgICBjb25zdCBjaGFuZ2VzPXtba2V5XTpsaXN0LmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KX07CiAgICBpZihrZXkhPT0ncm91',
  'dGVzJyljaGFuZ2VzLnJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRyeSk7CiAgICBjb25maXJtQWN0',
  'aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLjgajlr77lv5zjg6vjg7zjg6vj',
  'gYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovjgorjgb7jgZnjgII8L3A+Jywn',
  '5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJldHVybjsKICB9CiAgY29uc3Qg',
  'cmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2KTsKICBpZihrZXk9PT0ncm91',
  'dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavn',
  'mbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1cnJlbnQ9ZW50cnk/P2RlZmF1',
  'bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsZW50cnk/',
  'LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVyZW5jZXMubWV0aG9kc11dKTsK',
  'ICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxmb3JtPicrZmllbGRzKyc8bGFi',
  'ZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxjdXJyZW50LnFyQnkpKyc8L3Nl',
  'bGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0aW9ucyhbWyd5ZXMnLCfmorHl',
  'jIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m66YCB5riI44G/J11dLGN1cnJl',
  'bnQucGFjaz8neWVzJzonbm8nKSsnPC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwv',
  'YnV0dG9uPjwvZm9ybT4nKTsKICAgIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKG5ldyBGb3JtRGF0',
  'YShmb3JtKSk7CiAgICAgIGlmKGxpc3Quc29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZyLm1ldGhvZD09PXZhbHVlcy5t',
  'ZXRob2QpKXRocm93IEVycm9yKCfjgZPjga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTjgb7jgZnjgIInKTsKICAgICAg',
  'Y29uc3Qgcm91dGU9ey4uLnZhbHVlcyxwYWNrOnZhbHVlcy5wYWNrPT09J3llcyd9OwogICAgICByZXR1cm4gcGVyc2lzdCh7cm91dGVzOnJlcGxhY2Uocm91',
  'dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwogICAgfSk7CiAgICByZXR1cm47',
  'CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwrJzxpbnB1dCBuYW1lPSJ2YWx1',
  'ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJz',
  'dWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZhbHVlPWZvcm0uZWxlbWVudHMu',
  'dmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVlKSl0aHJvdyBFcnJvcign5pyq',
  '55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/cHJlZmVyZW5jZXMucm91dGVz',
  'Lm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIpOnByZWZlcmVuY2VzLnJvdXRlczsKICAgIHJldHVybiBwZXJzaXN0KHtb',
  'a2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVsKyfjgpLkv53lrZgg4oCUICcrdmFsdWUpOwogIH0pOwp9CgpmdW5jdGlvbiByZW5kZXJDYXJkcygp',
  'ewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlzaWJsZUl0ZW1zKCkuZmlsdGVyKGl0ZW09PmZp',
  'bHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3JlKSYmbm9ybWFsaXplKGl0ZW0uY29kZSsnICcr',
  'aXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRDb250ZW50ID0gZm91bmQubGVu',
  'Z3RoKyfku7YnOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAsbGltaXQpLm1hcChjYXJkKS5q',
  'b2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLlvZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JzsKICBkb2N1bWVudC5xdWVy',
  'eVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZvdW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OBqOihqOekuu+8iOaui+OCiiAk',
  'e2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcnOwp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0Q29udGVudD10ZXh0OwogIGNs',
  'ZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50PScnLDMzMDApOwp9CmZ1bmN0',
  'aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxkaXYgY2xhc3M9ImhlYWRpbmci',
  'PjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHtib2R5fTxwIGNsYXNzPSJlcnJv',
  'ciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUluZm8oaXRlbSl7cmV0dXJuIGA8',
  'cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1bmN0aW9uIGZvcm1GaWVsZHMo',
  'ZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9JHtjaG9pY2VzP2A8c2VsZWN0',
  'IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1dCBuYW1lPSIke25hbWV9IiB2',
  'YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUnLCduYW1lJywnbWV0aG9kJ10u',
  'aW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpvaW4oJycpO30KZnVuY3Rpb24gZWRpdChpdGVtLGRyYWZ0KXsKICBjb25zdCB4',
  'PWl0ZW18fGRyYWZ0fHx7fTsKICBpZighaXRlbSYmIXByZWZlcmVuY2VzLnJvdXRlcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+ioreWumuOBp+eZuumA',
  'geODq+ODvOODq+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogIGNvbnN0IGxvY2F0aW9ucz1bLi4ubmV3IFNldChbLi4ucHJlZmVyZW5jZXMu',
  'cm91dGVzLm1hcChyPT5yLnN0b3JlKSwuLi4oaXRlbT8uc3RvcmU/W2l0ZW0uc3RvcmVdOltdKV0pXTsKICBjb25zdCBtYXRjaGluZz1kcmFmdD9wcmVmZXJl',
  'bmNlcy5yb3V0ZXMuZmlsdGVyKHI9PnIubWV0aG9kPT09ZHJhZnQubWV0aG9kKTpbXTsKICBjb25zdCBzdWdnZXN0ZWQ9bWF0Y2hpbmcubGVuZ3RoPT09MT9t',
  'YXRjaGluZ1swXS5zdG9yZTp1bmRlZmluZWQ7CiAgc2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jpm4YnOmRyYWZ0Pyfmpb3lmajnrqHnkIbjgYvjgonn',
  'mbrpgIHkvp3poLzjgpLnmbvpjLInOifnmbrpgIHkvp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2RyYWZ0P2A8cD7lh7rojbfn',
  'larlj7cgJHtlc2MoZHJhZnQuc291cmNlT3JkZXJJZCl9JHtkcmFmdC5tZXRob2Q/JyDCtyDlhYPjga7nmbrpgIHmlrnms5UgJytlc2MoZHJhZnQubWV0aG9k',
  'KTonJ308L3A+YDonJ30KICAke2Zvcm1GaWVsZHMoW1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNvZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iy',
  'qeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9wbGF0Zm9ybXNbMF0sWy4uLm5ldyBTZXQoWy4uLnBsYXRmb3JtcywuLi4oZHJhZnQ/LnBsYXRmb3Jt',
  'P1tkcmFmdC5wbGF0Zm9ybV06W10pXSldXSxbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxpdGVtPy5zdG9yZT8/c3VnZ2VzdGVkLGRyYWZ0JiYhc3VnZ2VzdGVk',
  'P1snJywuLi5sb2NhdGlvbnNdOmxvY2F0aW9uc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+WVhuWTgeWGmeecn1VSTO+8iOS7',
  'u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4LmxvY2F0aW9uXV0pfQogIDxw',
  'IGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJPHRleHRhcmVhIG5hbWU9Imlu',
  'c3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48L2xhYmVsPgogIDxidXR0b24g',
  'Y2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBsYWNlPWRpYWxvZy5xdWVyeVNl',
  'bGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhvZF0nKTsKICBjb25zdCBzZWxl',
  'Y3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/aXRlbS5mbG93OnByZWZlcmVu',
  'Y2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNvbnN0IHNob3dGbG93PSgpPT57',
  'Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250ZW50PWZsb3c/J1FS77yaJytx',
  'clJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57CiAgICBjb25zdCBjaG9p',
  'Y2VzPXByZWZlcmVuY2VzLnJvdXRlcy5maWx0ZXIocj0+ci5zdG9yZT09PXBsYWNlLnZhbHVlKS5tYXAocj0+ci5tZXRob2QpOwogICAgaWYoZHJhZnQmJmNo',
  'b2ljZXMubGVuZ3RoPjEmJiFjaG9pY2VzLmluY2x1ZGVzKGRyYWZ0Lm1ldGhvZCkpY2hvaWNlcy51bnNoaWZ0KCcnKTsKICAgIGlmKGl0ZW0mJml0ZW0uc3Rv',
  'cmU9PT1wbGFjZS52YWx1ZSljaG9pY2VzLnB1c2goaXRlbS5tZXRob2QpOwogICAgbWV0aG9kLmlubmVySFRNTD1vcHRpb25zKFsuLi5uZXcgU2V0KGNob2lj',
  'ZXMpXS5tYXAodj0+W3Ysdl0pLGl0ZW0/LnN0b3JlPT09cGxhY2UudmFsdWU/aXRlbS5tZXRob2Q6ZHJhZnQ/Lm1ldGhvZCk7CiAgICBzaG93RmxvdygpOwog',
  'IH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBtZXRob2QuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyxz',
  'aG93Rmxvdyk7CiAgaWYoaXRlbSYmIWlzT3BlbihpdGVtKSl7cGxhY2UuZGlzYWJsZWQ9dHJ1ZTttZXRob2QuZGlzYWJsZWQ9dHJ1ZTt9CiAgdXBkYXRlTWV0',
  'aG9kcygpOwogIGhhbmRsZUZvcm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhbLi4ubmV3IEZvcm1EYXRhKGZv',
  'cm0pXS5tYXAoKFtrZXksdmFsdWVdKT0+W2tleSx2YWx1ZS50cmltKCldKSk7CiAgICB2YWx1ZXMuc3RvcmU9cGxhY2UudmFsdWU7dmFsdWVzLm1ldGhvZD1t',
  'ZXRob2QudmFsdWU7CiAgICBpZighdmFsdWVzLmNvZGV8fCF2YWx1ZXMubmFtZXx8IXZhbHVlcy5zdG9yZXx8IXZhbHVlcy5tZXRob2QpIHRocm93IEVycm9y',
  'KCfllYblk4FJROODu+WVhuWTgeWQjeODu+eZuumAgeaWueazleOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgZmxvdz1zZWxl',
  'Y3RlZEZsb3coKTsKICAgIGlmKCFmbG93KXRocm93IEVycm9yKCfpgbjmip7jgZfjgZ/ntYTjgb/lkIjjgo/jgZvjga7nmbrpgIHjg6vjg7zjg6vjgpLoqK3l',
  'rprjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIHZhbHVlcy5mbG93PXtxckJ5OmZsb3cucXJCeSxwYWNrOmZsb3cucGFja307CiAgICBpZih2YWx1ZXMu',
  'cGhvdG9VcmwmJiFzYWZlVXJsKHZhbHVlcy5waG90b1VybCkpdGhyb3cgRXJyb3IoJ+WGmeecn1VSTOOBryBodHRwOi8vIOOBvuOBn+OBryBodHRwczovLyDj',
  'gaflp4vjgoHjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGNoYW5nZWRSb3V0ZT1pdGVtJiYoaXRlbS5zdG9yZSE9PXZhbHVlcy5zdG9yZXx8aXRl',
  'bS5tZXRob2QhPT12YWx1ZXMubWV0aG9kKTsKICAgIGNvbnN0IG5leHQ9aXRlbSA/IHsuLi5pdGVtLC4uLnZhbHVlcyxxcjpjaGFuZ2VkUm91dGU/bnVsbDpp',
  'dGVtLnFyLHN0YXRlOmNoYW5nZWRSb3V0ZSYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPyd3YWl0aW5nJzppdGVtLnN0YXRlfSA6IHsuLi52YWx1ZXMsaWQ6Y3J5',
  'cHRvLnJhbmRvbVVVSUQoKSxjcmVhdGVkOkRhdGUubm93KCksc3RhdGU6J3dhaXRpbmcnLHFyOm51bGx9OwogICAgaWYoZHJhZnQpewogICAgICBhd2FpdCB1',
  'cGRhdGluZyhhc3luYygpPT57Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ2ltcG9ydEluc3RydW1lbnRPcmRlcicsZHJhZnQuc291cmNlT3JkZXJJZCxuZXh0',
  'KTsKICAgICAgICBhY2NlcHRJdGVtKHJlc3VsdC5pdGVtLHJlc3VsdC5leGlzdGluZz8n55m76Yyy5riI44G/44Gu55m66YCB5L6d6aC844KS6KGo56S644GX',
  '44G+44GX44GfJzon5qW95Zmo566h55CG44Gu55m66YCB5L6d6aC844KS55m76Yyy44GX44G+44GX44GfJyk7CiAgICAgIH0pOwogICAgICBwZW5kaW5nSW1w',
  'b3J0PW51bGw7CiAgICAgIGdvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpOwogICAgfWVsc2UgYXdhaXQgcHV0KG5leHQsaXRlbT8n',
  '55m66YCB5L6d6aC844KS5pu05paw44GX44G+44GX44GfJzon55m66YCB5L6d6aC844KS6L+95Yqg44GX44G+44GX44GfJywnZWRpdCcpOwogICAgaWYoIWl0',
  'ZW0pe2ZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDtyZW5kZXIoKTt9CiAgfSk7Cn0KZnVuY3Rpb24gaGFuZGxlRm9ybSho',
  'YW5kbGVyKXsKICBjb25zdCBmb3JtPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdmb3JtJyk7CiAgZm9ybS5hZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5j',
  'IGV2ZW50PT57CiAgICBldmVudC5wcmV2ZW50RGVmYXVsdCgpOwogICAgaWYoc2F2aW5nKXJldHVybjsKICAgIGNvbnN0IHN1Ym1pdD1mb3JtLnF1ZXJ5U2Vs',
  'ZWN0b3IoJ2J1dHRvblt0eXBlPXN1Ym1pdF0nKTsKICAgIHN1Ym1pdC5kaXNhYmxlZD10cnVlOwogICAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicp',
  'LnRleHRDb250ZW50PScnOwogICAgdHJ5e2F3YWl0IGhhbmRsZXIoZm9ybSk7fWNhdGNoKGVycm9yKXtkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJyku',
  'dGV4dENvbnRlbnQ9ZXJyb3IubWVzc2FnZXx8J+aTjeS9nOOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgic7fQogICAgZmluYWxseXtzdWJtaXQuZGlzYWJsZWQ9',
  'ZmFsc2U7fQogIH0pOwp9CmZ1bmN0aW9uIGNhbGwobWV0aG9kLC4uLmFyZ3MpewogIHJldHVybiBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAg',
  'ICBnb29nbGUuc2NyaXB0LnJ1bi53aXRoU3VjY2Vzc0hhbmRsZXIocmVzb2x2ZSkud2l0aEZhaWx1cmVIYW5kbGVyKGVycm9yPT5yZWplY3QoRXJyb3IoZXJy',
  'b3IubWVzc2FnZXx8J+mAmuS/oeOBq+WkseaVl+OBl+OBvuOBl+OBn+OAgicpKSlbbWV0aG9kXShrZXksLi4uYXJncyk7CiAgfSk7Cn0KZnVuY3Rpb24gZGlk',
  'U2F2ZSh0ZXh0KXsKICBpZihkaWFsb2cub3BlbilkaWFsb2cuY2xvc2UoKTsKICByZW5kZXIoKTsKICBmbGFzaCh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiB1',
  'cGRhdGluZyh0YXNrKXsKICBzYXZpbmc9dHJ1ZTt3cml0ZVNlcXVlbmNlKys7CiAgdHJ5e2F3YWl0IHRhc2soKTt9ZmluYWxseXtzYXZpbmc9ZmFsc2U7fQp9',
  'CmFzeW5jIGZ1bmN0aW9uIGNvbW1pdChuZXh0LHRleHQsY2xvc2U9dHJ1ZSxlbnRyeT0nJyxzZXR0aW5ncz1wcmVmZXJlbmNlcyl7CiAgYXdhaXQgdXBkYXRp',
  'bmcoYXN5bmMoKT0+ewogICAgY29uc3QgcmVzcG9uc2U9YXdhaXQgY2FsbCgnc2V0dGluZ3NVcGRhdGUnLHNldHRpbmdzVmVyc2lvbix7cGxhY2VzOnNldHRp',
  'bmdzLnBsYWNlcyxtZXRob2RzOnNldHRpbmdzLm1ldGhvZHMscm91dGVzOnNldHRpbmdzLnJvdXRlc30pOwogICAgc2V0dGluZ3NWZXJzaW9uPXJlc3BvbnNl',
  'LnZlcnNpb247CiAgICBwcmVmZXJlbmNlcz17Li4ucHJlZmVyZW5jZXMsLi4ucmVzcG9uc2Uuc2V0dGluZ3MsbG9nOlt7YXQ6RGF0ZS5ub3coKSx0ZXh0fSwu',
  'Li5wcmVmZXJlbmNlcy5sb2ddfTsKICAgIGlmKGNsb3NlKWRpZFNhdmUodGV4dCk7CiAgfSk7Cn0KZnVuY3Rpb24gYWNjZXB0SXRlbShpdGVtLHRleHQpewog',
  'IGl0ZW1zPVtpdGVtLC4uLml0ZW1zLmZpbHRlcihpPT5pLmlkIT09aXRlbS5pZCldLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGRpZFNh',
  'dmUodGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gcHV0KGl0ZW0sdGV4dCxvcGVyYXRpb249J3RyYW5zaXRpb24nKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygp',
  'PT5hY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ29yZGVyVXBkYXRlJyxpdGVtLnZlcnNpb24/PzAsaXRlbSxvcGVyYXRpb24pLHRleHQpKTsKfQpmdW5jdGlvbiBz',
  'aGFyZUxpbmUoaXRlbSl7CiAgY29uc3QgdGl0bGU9cm9sZT09PSdhZG1pbic/J+eZuumAgeS+nemgvCc6J+eZuumAgeWujOS6hic7CiAgY29uc3QgdGV4dD1b',
  'dGl0bGUsaXRlbS5jb2RlKycgJytpdGVtLm5hbWUsaXRlbS5zdG9yZSsnIMK3ICcraXRlbS5tZXRob2QsJ+eZuumAgeeuoeeQhuOBp+eiuuiqje+8micsJ2h0',
  'dHBzOi8vc2NyaXB0Lmdvb2dsZS5jb20vbWFjcm9zL3MvQUtmeWNielQzUVhvbmFlVDZnUmp4R2FVbm1hT0NLSU9kNnJNZkh2MVphcldQUi1lWVhEOVZGYnM5',
  'LXBrZWp5UG9QODZWYkJjclEvZXhlYyddLmpvaW4oJ1xuJyk7CiAgY29uc3QgbGluaz0naHR0cHM6Ly9saW5lLm1lL1Ivc2hhcmU/dGV4dD0nK2VuY29kZVVS',
  'SUNvbXBvbmVudCh0ZXh0KTsKICBzaG93KCdMSU5F44Gn5YWx5pyJJywnPHA+TElOReOBp+mAgeS/oeWFiOOCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgjwv',
  'cD48bGFiZWw+5YWx5pyJ44GZ44KL5paH56ugPHRleHRhcmVhIHJvd3M9IjYiIHJlYWRvbmx5PicrZXNjKHRleHQpKyc8L3RleHRhcmVhPjwvbGFiZWw+PGRp',
  'diBjbGFzcz0iYWN0aW9ucyI+PGEgY2xhc3M9InNoYXJlLWxpbmsiIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiIGhyZWY9Iicr',
  'ZXNjKGxpbmspKyciPkxJTkXjgpLplovjgY88L2E+JytidG4oJ2NvcHktbGluZScsJ+aWh+eroOOCkuOCs+ODlOODvCcpKyc8L2Rpdj4nKTsKICBjb25zdCBm',
  'aWVsZD1kaWFsb2cucXVlcnlTZWxlY3RvcigndGV4dGFyZWEnKTsKICBkaWFsb2cucXVlcnlTZWxlY3RvcignW2RhdGEtYWN0aW9uPWNvcHktbGluZV0nKS5h',
  'ZGRFdmVudExpc3RlbmVyKCdjbGljaycsYXN5bmMoKT0+ewogICAgZmllbGQuZm9jdXMoKTtmaWVsZC5zZWxlY3QoKTsKICAgIHRyeXtpZighZG9jdW1lbnQu',
  'ZXhlY0NvbW1hbmQoJ2NvcHknKSlhd2FpdCBuYXZpZ2F0b3IuY2xpcGJvYXJkLndyaXRlVGV4dCh0ZXh0KTtmbGFzaCgn5paH56ug44KS44Kz44OU44O844GX',
  '44G+44GX44GfJyk7fQogICAgY2F0Y2h7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PSfpgbjmip7jgZXjgozjgZ/mlofnq6Dj',
  'gpLnq6/mnKvjga7jgrPjg5Tjg7zmk43kvZzjgafjgrPjg5Tjg7zjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICB9KTsKfQpmdW5jdGlvbiBjb25maXJtQWN0',
  'aW9uKHRpdGxlLGJvZHksbGFiZWwsaGFuZGxlcil7CiAgc2hvdyh0aXRsZSxgPGZvcm0+PGRpdj4ke2JvZHl9PC9kaXY+PGJ1dHRvbiB0eXBlPSJzdWJtaXQi',
  'IGNsYXNzPSJwcmltYXJ5Ij4ke2xhYmVsfTwvYnV0dG9uPjwvZm9ybT5gKTsKICBoYW5kbGVGb3JtKGhhbmRsZXIpOwp9CmZ1bmN0aW9uIHVwbG9hZChpdGVt',
  'KXsKICBzaG93KGl0ZW0uZmxvdy5xckJ5PT09J3dvcmtlcic/J+euoeeQhuiAheOBq+a4oeOBmVFS44KS55m76YyyJzon55m66YCB5ouF5b2T6ICF44Gr5rih',
  '44GZUVLjgpLnmbvpjLInLGAke2l0ZW1JbmZvKGl0ZW0pfTxmb3JtPjxsYWJlbD5RUueUu+WDj++8iFBOR++8j0pQRUfvvI9XZWJQ44O7NSBNQuOBvuOBp++8',
  'iTxpbnB1dCB0eXBlPSJmaWxlIiBuYW1lPSJpbWFnZSIgYWNjZXB0PSJpbWFnZS9wbmcsaW1hZ2UvanBlZyxpbWFnZS93ZWJwIiByZXF1aXJlZD48L2xhYmVs',
  'PjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+55S75YOP44KS5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGhhbmRsZUZv',
  'cm0oYXN5bmMgZm9ybT0+ewogICAgY29uc3QgZmlsZT1mb3JtLmVsZW1lbnRzLmltYWdlLmZpbGVzWzBdOwogICAgaWYoIWZpbGV8fCFbJ2ltYWdlL3BuZycs',
  'J2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10uaW5jbHVkZXMoZmlsZS50eXBlKXx8ZmlsZS5zaXplPjUwMDAwMDApIHRocm93IEVycm9yKCc1IE1C5Lul5LiL',
  '44GuUE5H44CBSlBFR+OAgVdlYlDnlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTsKICAgIHRyeXtjb25zdCBiaXRtYXA9YXdhaXQgY3JlYXRl',
  'SW1hZ2VCaXRtYXAoZmlsZSk7Yml0bWFwLmNsb3NlKCk7fQogICAgY2F0Y2h7dGhyb3cgRXJyb3IoJ+eUu+WDj+OCkumWi+OBkeOBvuOBm+OCk+OBp+OBl+OB',
  'n+OAguWIpeOBrueUu+WDj+OCkumBuOOCk+OBp+OBj+OBoOOBleOBhOOAgicpO30KICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgICAgY29uc3Qg',
  'YmFzZTY0PWF3YWl0IG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgICAgICBjb25zdCByZWFkZXI9bmV3IEZpbGVSZWFkZXIoKTsKICAgICAg',
  'ICByZWFkZXIub25sb2FkPSgpPT5yZXNvbHZlKFN0cmluZyhyZWFkZXIucmVzdWx0KS5zcGxpdCgnLCcpWzFdKTsKICAgICAgICByZWFkZXIub25lcnJvcj0o',
  'KT0+cmVqZWN0KEVycm9yKCfnlLvlg4/jgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKSk7CiAgICAgICAgcmVhZGVyLnJlYWRBc0RhdGFV',
  'UkwoZmlsZSk7CiAgICAgIH0pOwogICAgICBhY2NlcHRJdGVtKGF3YWl0IGNhbGwoJ3FyVXBsb2FkJyxpdGVtLmlkLGl0ZW0udmVyc2lvbixmaWxlLnR5cGUs',
  'YmFzZTY0KSwnUVLnlLvlg4/jgpLkv53lrZjjgZfjgb7jgZfjgZ8nKTsKICAgIH0pOwogIH0pOwp9CmFzeW5jIGZ1bmN0aW9uIGltYWdlKGl0ZW0pewogIHNo',
  'b3coJ+eZuumAgeeUqFFS44Kz44O844OJJyxpdGVtSW5mbyhpdGVtKSsnPHAgcm9sZT0ic3RhdHVzIj7nlLvlg4/jgpLoqq3jgb/ovrzjgb/kuK3igKY8L3A+',
  'Jyk7CiAgY29uc3QgaGVhZGluZz1kaWFsb2cucXVlcnlTZWxlY3RvcignI2RpYWxvZy10aXRsZScpOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBj',
  'YWxsKCdxclJlYWQnLGl0ZW0uaWQpOwogICAgaWYoIWRpYWxvZy5vcGVufHwhaGVhZGluZy5pc0Nvbm5lY3RlZClyZXR1cm47CiAgICBpZighWydpbWFnZS9w',
  'bmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKHJlc3VsdC5taW1lKSl0aHJvdyBFcnJvcign55S75YOP5b2i5byP44GM5q2j44GX44GP',
  '44GC44KK44G+44Gb44KT44CCJyk7CiAgICBjb25zdCBpbWc9ZG9jdW1lbnQuY3JlYXRlRWxlbWVudCgnaW1nJyk7CiAgICBpbWcuYWx0PSfnmbrpgIHnlKhR',
  'UuOCs+ODvOODiSc7CiAgICBpbWcuc3JjPSdkYXRhOicrcmVzdWx0Lm1pbWUrJztiYXNlNjQsJytyZXN1bHQuYmFzZTY0OwogICAgZGlhbG9nLnF1ZXJ5U2Vs',
  'ZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS5yZXBsYWNlV2l0aChpbWcpOwogIH1jYXRjaChlcnJvcil7CiAgICBpZihoZWFkaW5nLmlzQ29ubmVjdGVkKXtkaWFs',
  'b2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnRleHRDb250ZW50PScnO2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVu',
  'dD1lcnJvci5tZXNzYWdlO30KICB9Cn0KZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5jbG9zZXN0KCdb',
  'ZGF0YS1hY3Rpb249Y2xvc2VdJykmJiFzYXZpbmcpZGlhbG9nLmNsb3NlKCk7fSk7CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjYW5jZWwnLGV2ZW50PT57',
  'aWYoc2F2aW5nKWV2ZW50LnByZXZlbnREZWZhdWx0KCk7fSk7CmNvbnN0IHRyYW5zaXRpb25zPXsKICBwYWNrOlsncGFja2VkJywn5qKx5YyF5a6M5LqGJywn',
  '5qKx5YyF5a6M5LqG44Gr44GZ44KLJ10sCiAgc2hpcDpbJ2RvbmUnLCfnmbrpgIHlrozkuobjga7norroqo0nLCfnmbrpgIHlrozkuobjgavjgZnjgosnXSwK',
  'ICBub3RpZnk6Wydub3RpZmllZCcsJ+eZuumAgemAmuefpeOBrueiuuiqjScsJ+mAmuefpea4iOOBv+OBq+OBmeOCiyddLAogIGNhbmNlbDpbJ2NhbmNlbGxl',
  'ZCcsJ+eZuumAgeS+nemgvOOBruOCreODo+ODs+OCu+ODqycsJ+OCreODo+ODs+OCu+ODq+OBmeOCiyddCn07CmFzeW5jIGZ1bmN0aW9uIGFjdGlvbihldmVu',
  'dCl7CiAgY29uc3QgYnV0dG9uPWV2ZW50LnRhcmdldC5jbG9zZXN0KCdbZGF0YS1hY3Rpb25dJyk7CiAgaWYoIWJ1dHRvbnx8c2F2aW5nKXJldHVybjsKICBj',
  'b25zdCBuYW1lPWJ1dHRvbi5kYXRhc2V0LmFjdGlvbjsKICBjb25zdCBpdGVtPWl0ZW1zLmZpbmQoaT0+aS5pZD09PWJ1dHRvbi5jbG9zZXN0KCdbZGF0YS1p',
  'ZF0nKT8uZGF0YXNldC5pZCk7CiAgaWYobmFtZT09PSdzdGF0Jyl7ZmlsdGVyPWJ1dHRvbi5kYXRhc2V0LmZpbHRlcjtsaW1pdD0yNDtyZW5kZXIoKTthcHAu',
  'cXVlcnlTZWxlY3RvcihgW2RhdGEtZmlsdGVyPSIke2ZpbHRlcn0iXWApLmZvY3VzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J21vcmUnKXtsaW1pdCs9MjQ7',
  'cmVuZGVyQ2FyZHMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncGxhY2UnKXsKICAgIHN0b3JlRmlsdGVyPWJ1dHRvbi5kYXRhc2V0LnBsYWNlO2xpbWl0PTI0',
  'OwogICAgZm9yKGNvbnN0IGNob2ljZSBvZiBhcHAucXVlcnlTZWxlY3RvckFsbCgnW2RhdGEtYWN0aW9uPXBsYWNlXScpKWNob2ljZS5zZXRBdHRyaWJ1dGUo',
  'J2FyaWEtcHJlc3NlZCcsU3RyaW5nKGNob2ljZT09PWJ1dHRvbikpOwogICAgcmVuZGVyQ2FyZHMoKTtyZXR1cm47CiAgfQogIGlmKG5hbWUuc3RhcnRzV2l0',
  'aCgnc2V0dGluZ3MtJykpe3VwZGF0ZVNldHRpbmcoYnV0dG9uKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nYWRkJyl7ZWRpdCgpO3JldHVybjt9CiAgaWYoIWl0',
  'ZW0pcmV0dXJuOwogIGlmKHdvcmtlclByZXZpZXcoKSYmbmFtZSE9PSdxcicpcmV0dXJuOwogIGlmKG5hbWU9PT0nZWRpdCcpe2VkaXQoaXRlbSk7cmV0dXJu',
  'O30KICBpZihuYW1lPT09J3FyJyl7aW1hZ2UoaXRlbSk7cmV0dXJuO30KICBpZihuYW1lPT09J2xpbmUnKXtzaGFyZUxpbmUoaXRlbSk7cmV0dXJuO30KICBp',
  'ZihuYW1lPT09J3VwbG9hZCcmJml0ZW0uZmxvdy5xckJ5PT09cm9sZSl7dXBsb2FkKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSd1bmRvJyl7CiAgICBj',
  'b25zdCBwcmV2aW91cz0haXRlbS5mbG93LnBhY2smJml0ZW0uc3RhdGU9PT0nZG9uZSc/J3dhaXRpbmcnOnN0YXR1c2VzW3N0YXR1c2VzLmluZGV4T2YoaXRl',
  'bS5zdGF0ZSktMV07CiAgICBpZihwcmV2aW91cyljb25maXJtQWN0aW9uKCfnirbmhYvjgpLmiLvjgZknLGAke2l0ZW1JbmZvKGl0ZW0pfTxwPuOAjCR7c3Rh',
  'dGVzW3ByZXZpb3VzXX3jgI3jgavmiLvjgZfjgb7jgZnjgII8L3A+YCwn54q25oWL44KS5oi744GZJywoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOnByZXZpb3Vz',
  'fSwn54q25oWL44KS5oi744GX44G+44GX44GfJykpOwogICAgcmV0dXJuOwogIH0KICBpZihuYW1lPT09J3NoaXAnJiZuZWVkc1FyKGl0ZW0pKXtmbGFzaCgn',
  '5YWI44GrJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSsn44GMUVLnlLvlg4/jgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYQnKTtyZXR1cm47fQogIGNvbnN0',
  'IFtuZXh0LHRpdGxlLGxhYmVsXT10cmFuc2l0aW9uc1tuYW1lXTsKICBpZihuYW1lPT09J3BhY2snKXthd2FpdCBwdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0s',
  'J+aiseWMhea4iOOBv+OBq+OBl+OBvuOBl+OBnycpO3JldHVybjt9CiAgY29uc3QgcHJvbXB0PW5hbWU9PT0nbm90aWZ5Jz8n6LKp5aOy44K144Kk44OI44Gn',
  '55m66YCB6YCa55+l44KS6YCB5L+h5riI44G/44Gn44GZ44GL77yfJzpuYW1lPT09J3NoaXAnPyhwb3N0KGl0ZW0pPyfjgZPjga7llYblk4HjgpLjg53jgrnj',
  'g4jjgavmipXlh73jgZfjgb7jgZfjgZ/jgYvvvJ8nOifjgZPjga7llYblk4Hjga7nmbrpgIHjga/lrozkuobjgZfjgb7jgZfjgZ/jgYvvvJ8nKTon44GT44Gu',
  '55m66YCB5L6d6aC844KS44Kt44Oj44Oz44K744Or44GX44G+44GZ44GL77yfJzsKICBjb25maXJtQWN0aW9uKHRpdGxlLGAke2l0ZW1JbmZvKGl0ZW0pfTxw',
  'PiR7cHJvbXB0fTwvcD5gLGxhYmVsLCgpPT5wdXQoey4uLml0ZW0sc3RhdGU6bmV4dH0sYCR7c3RhdGVzW25leHRdfeOBq+OBl+OBvuOBl+OBn2ApKTsKfQpj',
  'b25zdCBsb2dpbj1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9naW4nKTsKY29uc3Qgc2hlbGw9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3NoZWxsJyk7',
  'CmNvbnN0IHN5bmNTdGF0dXM9ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMtc3RhdHVzJyk7CmZ1bmN0aW9uIHVzZVNuYXBzaG90KHJlc3VsdCl7CiAg',
  'aXRlbXM9cmVzdWx0Lml0ZW1zLnNvcnQoKGEsYik9PmIuY3JlYXRlZC1hLmNyZWF0ZWQpOwogIGlmKHJlc3VsdC5yb2xlPT09J2FkbWluJyl7CiAgICBzZXR0',
  'aW5nc1ZlcnNpb249cmVzdWx0LnZlcnNpb247CiAgICBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpLC4uLnJlc3Vs',
  'dC5zZXR0aW5ncyxsb2c6cmVzdWx0LmxvZ307CiAgfQp9CmFzeW5jIGZ1bmN0aW9uIHN5bmMobWFudWFsPWZhbHNlKXsKICBpZighYWNjb3VudHx8c2F2aW5n',
  'fHxyZWZyZXNoSW5Qcm9ncmVzc3x8ZGlhbG9nLm9wZW4pcmV0dXJuOwogIGNvbnN0IHNlcXVlbmNlPXdyaXRlU2VxdWVuY2UsIGFjdGl2ZUtleT1rZXk7CiAg',
  'cmVmcmVzaEluUHJvZ3Jlc3M9dHJ1ZTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGlmKGFjY291bnQmJmFj',
  'dGl2ZUtleT09PWtleSYmc2VxdWVuY2U9PT13cml0ZVNlcXVlbmNlJiYhc2F2aW5nJiYhZGlhbG9nLm9wZW4pewogICAgICBjb25zdCB1cGRhdGU9SlNPTi5z',
  'dHJpbmdpZnkoaXRlbXMpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0Lml0ZW1zKXx8c2V0dGluZ3NWZXJzaW9uIT09KHJlc3VsdC52ZXJzaW9uPz9zZXR0aW5n',
  'c1ZlcnNpb24pfHxKU09OLnN0cmluZ2lmeShwcmVmZXJlbmNlcy5sb2cpIT09SlNPTi5zdHJpbmdpZnkocmVzdWx0LmxvZz8/cHJlZmVyZW5jZXMubG9nKTsK',
  'ICAgICAgdXNlU25hcHNob3QocmVzdWx0KTsKICAgICAgaWYodXBkYXRlJiZkb2N1bWVudC5hY3RpdmVFbGVtZW50Py5pZCE9PSdzZWFyY2gnKXJlbmRlcigp',
  'OwogICAgICBlbHNlIGlmKHVwZGF0ZSYmcm9sZSE9PSdzZXR0aW5ncycpcmVuZGVyQ2FyZHMoKTsKICAgICAgc3luY1N0YXR1cy50ZXh0Q29udGVudD0n5ZCM',
  '5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICB9CiAgfWNhdGNoKGVycm9yKXtpZihhY2NvdW50KXN5bmNTdGF0dXMudGV4dENvbnRlbnQ9J+WQ',
  'jOacn+OBp+OBjeOBvuOBm+OCk+OBp+OBl+OBn+OAguWGjeippuihjOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIGZpbmFsbHl7cmVmcmVzaEluUHJvZ3Jl',
  'c3M9ZmFsc2U7fQogIGlmKG1hbnVhbClmbGFzaChzeW5jU3RhdHVzLnRleHRDb250ZW50KTsKfQpmdW5jdGlvbiBzaWduT3V0KCl7CiAgYWNjb3VudD1udWxs',
  'O2tleT0nJztpdGVtcz1bXTtzZXNzaW9uU3RvcmFnZS5yZW1vdmVJdGVtKCdzaGlwcGluZy1hcnRlcnktcWEta2V5Jyk7CiAgaWYoZGlhbG9nLm9wZW4pZGlh',
  'bG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJ25hdicpLmhpZGRl',
  'bj10cnVlOwogIGxvZ2luLmhpZGRlbj1mYWxzZTtsb2dpbi5lbGVtZW50cy5rZXkudmFsdWU9Jyc7bG9naW4uZWxlbWVudHMua2V5LmZvY3VzKCk7Cn0KYXN5',
  'bmMgZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWUudHJpbSgpLnRvTG93ZXJDYXNlKCk7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0',
  'IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBhY2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9cm9sZT09PSdhZG1pbic/J2FsbCc6J29wZW4n',
  'OwogICAgcXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vzc2lvblN0b3JhZ2Uuc2V0SXRl',
  'bSgnc2hpcHBpbmctYXJ0ZXJ5LXFhLWtleScsa2V5KTsKICAgIGxvZ2luLmhpZGRlbj10cnVlO3NoZWxsLmhpZGRlbj1mYWxzZTtkb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7CiAgICBsb2dpbi5lbGVtZW50cy5rZXkudmFsdWU9Jyc7CiAgICBzeW5jU3RhdHVzLnRleHRDb250ZW50PSfl',
  'kIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJvcil7a2V5PScnO2xv',
  'Z2luLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQp9CmxvZ2luLmFkZEV2ZW50TGlzdGVuZXIoJ3N1',
  'Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICBldmVudC5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGJ1dHRvbj1sb2dpbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKTsK',
  'ICBidXR0b24uZGlzYWJsZWQ9dHJ1ZTtsb2dpbi5xdWVyeVNlbGVjdG9yKCdbcm9sZT1hbGVydF0nKS50ZXh0Q29udGVudD0nJzsKICB0cnl7YXdhaXQgc2ln',
  'bkluKGxvZ2luLmVsZW1lbnRzLmtleS52YWx1ZSk7fWZpbmFsbHl7YnV0dG9uLmRpc2FibGVkPWZhbHNlO30KfSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXNpZ25PdXQoKTt9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3Rvcign',
  'I3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50LnF1ZXJ5U2VsZWN0',
  'b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFtZXx8c2F2aW5nKXJl',
  'dHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDtyZW5k',
  'ZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+YWN0aW9uKGV2ZW50',
  'KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdl',
  'dC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRFdmVudExpc3RlbmVy',
  'KCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5k',
  'ZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7CiAgaWYoYXJ0ZXJ5',
  'T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0YT1hd2FpdCBjYWxs',
  'KCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1pbicmJiFkaWFsb2cu',
  'b3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9CiAgZmluYWxseXth',
  'cnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3BheWxvYWQsZXhpc3Rp',
  'bmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51bGw7CiAgY29uc3Qgc2F2ZWQ9',
  'bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Wy4uLm5ldyBTZXQocHJl',
  'ZmVyZW5jZXMucm91dGVzLm1hcChyb3V0ZT0+cm91dGUuc3RvcmUpKV07CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB5aC05omA44KS6YG4',
  '5oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0PShudW1iZXIsaW5k',
  'ZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5w',
  'YXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwogICAgY29uc3QgcXVh',
  'bnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwgbGFiZWw9ZXNjKGl0',
  'ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsKICAgICAgcmV0dXJu',
  'IGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49IjAiIG1heD0iJytp',
  'dGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicrbGFiZWwrJyDDlyAn',
  'K3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAnK2VzYyhzdGF0ZXNb',
  'cmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2JveCIgbmFtZT0icGFy',
  'Y2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxmaWVsZHNldD48bGVn',
  'ZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+JytzdGF0dXMrCiAgICAg',
  'IChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYmIXJlY29yZD8nPGxh',
  'YmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVsZHNldD4nOwogIH0p',
  'LmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIgcmVxdWlyZWQ+Jyty',
  'b3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJlZD48L3NlbGVjdD48',
  'L2xhYmVsPic7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91dGVGaWVsZHMrJzxi',
  'dXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsKICBjb25zdCB3YXJu',
  'aW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK44G+44GX44Gf44CC',
  '5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9wPic6Jyc7CiAgY29u',
  'c3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+44GZ44G544Gm44Gu',
  '6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m76YyyJywnPHA+5Ye6',
  '6I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNsYXNzPSJzdWJ0bGUi',
  'PkFydGVyeeOBrueZuumAgeaDheWgse+8micrZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9vbGVhbikuam9pbign',
  'IMK3ICcpKSsnPC9wPicrd2FybmluZythbGxTYXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYoIXN1Ym1pdClyZXR1',
  'cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9yZSddLCBtZXRob2Q9',
  'Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7bGVuZ3RoOnBheWxv',
  'YWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisxKSsnLScraV0udmFs',
  'dWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1wcmVmZXJlbmNlcy5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0',
  'ZS5zdG9yZT09PXBsYWNlLnZhbHVlKS5tYXAocm91dGU9Pltyb3V0ZS5tZXRob2Qscm91dGUubWV0aG9kXSk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlv',
  'bnMoW1snJywn55m66YCB5pa55rOV44KS6YG45oqeJ10sLi4uY2hvaWNlc10scGxhY2UudmFsdWU9PT1zdWdnZXN0aW9uPy5zdG9yZT9zdWdnZXN0aW9uPy5t',
  'ZXRob2Q6JycpOwogICAgaWYoY2hvaWNlcy5sZW5ndGg9PT0xKW1ldGhvZC52YWx1ZT1jaG9pY2VzWzBdWzBdOwogIH07CiAgY29uc3QgdXBkYXRlUGhvdG9z',
  'PSgpPT57CiAgICBjb25zdCBncmlkPXF1YW50aXRpZXMoKTsKICAgIGdyaWQuZm9yRWFjaCgocm93LGluZGV4KT0+ewogICAgICBjb25zdCBzZWxlY3Q9Zm9y',
  'bS5lbGVtZW50c1sncGhvdG8tJysoaW5kZXgrMSldOwogICAgICBpZighc2VsZWN0KXJldHVybjsKICAgICAgY29uc3QgcGhvdG9zPVsuLi5uZXcgTWFwKHBh',
  'eWxvYWQuaXRlbXMuZmxhdE1hcCgoaXRlbSxpKT0+cm93W2ldPjAmJml0ZW0ucGhvdG9Vcmw/W1tpdGVtLnBob3RvVXJsLGl0ZW0ubGFiZWxdXTpbXSkpXTsK',
  'ICAgICAgY29uc3QgY2hvc2VuPXBob3Rvcy5zb21lKChbdXJsXSk9PnVybD09PXNlbGVjdC52YWx1ZSk/c2VsZWN0LnZhbHVlOnBob3Rvc1swXT8uWzBdPz8n',
  'JzsKICAgICAgc2VsZWN0LmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+WGmeecn+OBquOBlyddLC4uLnBob3Rvc10sY2hvc2VuKTsKICAgIH0pOwogIH07CiAg',
  'cGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lm',
  'KGV2ZW50LnRhcmdldC5uYW1lPy5zdGFydHNXaXRoKCdxLScpKXVwZGF0ZVBob3RvcygpO30pOwogIHVwZGF0ZU1ldGhvZHMoKTt1cGRhdGVQaG90b3MoKTsK',
  'ICBoYW5kbGVGb3JtKGFzeW5jIGN1cnJlbnQ9PnsKICAgIGNvbnN0IG51bWJlcnM9Wy4uLm5ldyBGb3JtRGF0YShjdXJyZW50KS5nZXRBbGwoJ3BhcmNlbCcp',
  'XS5tYXAoTnVtYmVyKTsKICAgIGNvbnN0IHBob3Rvcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9PmZvcm0uZWxlbWVu',
  'dHNbJ3Bob3RvLScrKG4rMSldPy52YWx1ZT8/JycpOwogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCByZXN1bHQ9YXdhaXQgY2Fs',
  'bCgnYXJ0ZXJ5U2F2ZScsZnJhZ21lbnQse251bWJlcnMsYXNzaWdubWVudDpxdWFudGl0aWVzKCksc3RvcmU6cGxhY2UudmFsdWUsbWV0aG9kOm1ldGhvZC52',
  'YWx1ZSxwaG90b3N9KTsKICAgICAgY29uc3QgY2hhbmdlZElkcz1uZXcgU2V0KHJlc3VsdC5jcmVhdGVkLm1hcChpdGVtPT5pdGVtLmlkKSk7CiAgICAgIGl0',
  'ZW1zPVsuLi5yZXN1bHQuY3JlYXRlZCwuLi5pdGVtcy5maWx0ZXIoaXRlbT0+IWNoYW5nZWRJZHMuaGFzKGl0ZW0uaWQpKV0uc29ydCgoYSxiKT0+Yi5jcmVh',
  'dGVkLWEuY3JlYXRlZCk7CiAgICAgIGZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDsKICAgICAgZGlkU2F2ZShyZXN1bHQu',
  'Y3JlYXRlZC5sZW5ndGg/J0FydGVyeeOBrueZuumAgeS+nemgvOOCkicrcmVzdWx0LmNyZWF0ZWQubGVuZ3RoKyfku7bnmbvpjLLjgZfjgb7jgZfjgZ8nOifp',
  'gbjjgpPjgaDojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZknKTsKICAgICAgY29uc3QgYWZ0ZXI9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJhZnQnLGZyYWdtZW50',
  'KTsKICAgICAgaWYoYWZ0ZXIuZXhpc3RpbmcubGVuZ3RoPT09YWZ0ZXIucGF5bG9hZC5wYXJjZWxDb3VudCl7cGVuZGluZ0ltcG9ydD1udWxsO2dvb2dsZS5z',
  'Y3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO30KICAgICAgcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGFmdGVyKTsKICAgIH0pOwogIH0p',
  'Owp9CmZ1bmN0aW9uIG9wZW5JbXBvcnQoKXsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdhZG1pbid8fCFwZW5kaW5nSW1wb3J0fHxkaWFsb2cu',
  'b3BlbilyZXR1cm47CiAgaWYocGVuZGluZ0ltcG9ydC5zb3VyY2U9PT0nYXJ0ZXJ5Jyl7b3BlbkFydGVyeUltcG9ydChwZW5kaW5nSW1wb3J0LmZyYWdtZW50',
  'KTtyZXR1cm47fQogIHRyeXtlZGl0KG51bGwscGVuZGluZ0ltcG9ydCk7fWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9Cn0KZ29vZ2xlLnNj',
  'cmlwdC51cmwuZ2V0TG9jYXRpb24obG9jYXRpb249PnsKICBjb25zdCB2YWx1ZT1sb2NhdGlvbi5oYXNoOwogIGlmKHZhbHVlPy5zdGFydHNXaXRoKCdhcnRl',
  'cnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5ndGg+MTgwMDApe2Zs',
  'YXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRhPUpTT04ucGFyc2Uo',
  'ZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZlcnNpb24hPT0xfHwh',
  'QXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6J2FydGVyeScsZnJh',
  'Z21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/ovrzjgoHjgb7jgZvj',
  'gpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFsdWUubGVuZ3RoPjgw',
  'MDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2luc3RydW1lbnQ9Jy5s',
  'ZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2RlIT09J3N0cmluZyd8',
  'fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ44CCJyk7CiAgICBw',
  'ZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRhdGEuc291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxuYW1lOmRhdGEubmFtZSxwbGF0Zm9ybTpkYXRh',
  'LnBsYXRmb3JtLG1ldGhvZDpkYXRhLm1ldGhvZCxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0Y2go',
  'ZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9Cn0p',
  'Owpjb25zdCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKCdzaGlwcGluZy1hcnRlcnktcWEta2V5Jyk7CmlmKHNhdmVkS2V5KWF3YWl0IHNpZ25J',
  'bihzYXZlZEtleSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVu',
  'ZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48L2h0bWw+Cg=='
].join('');
