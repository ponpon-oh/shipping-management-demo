const LIMIT_IMAGE = 5000000;
const MIME = ['image/png','image/jpeg','image/webp'];
const STATE = ['waiting','packed','done','notified','cancelled'];
const TS = () => Date.now();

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
  'YXRlU2V0dGluZyhidXR0b24pewogIGNvbnN0IHtrZXksYWN0aW9ufT1idXR0b24uZGF0YXNldDsKICBjb25zdCBpbmRleD1OdW1iZXIoYnV0dG9uLmRhdGFz',
  'ZXQuaW5kZXgpLCBsaXN0PXByZWZlcmVuY2VzW2tleV0sIGVudHJ5PWxpc3RbaW5kZXhdOwogIGNvbnN0IGxhYmVsPXtwbGFjZXM6J+eZuumAgeWgtOaJgCcs',
  'bWV0aG9kczon55m66YCB5pa55rOVJyxyb3V0ZXM6J+eZuumAgeODq+ODvOODqyd9W2tleV07CiAgY29uc3QgZmllbGQ9a2V5PT09J3BsYWNlcyc/J3N0b3Jl',
  'JzonbWV0aG9kJzsKICBjb25zdCBwZXJzaXN0PShjaGFuZ2VzLHRleHQpPT5jb21taXQoaXRlbXMsdGV4dCx0cnVlLHRleHQsey4uLnByZWZlcmVuY2VzLC4u',
  'LmNoYW5nZXN9KTsKICBpZihhY3Rpb249PT0nc2V0dGluZ3MtZGVsZXRlJyl7CiAgICBjb25zdCB0aXRsZT1rZXk9PT0ncm91dGVzJz9lbnRyeS5zdG9yZSsn',
  'IMK3ICcrZW50cnkubWV0aG9kOmVudHJ5OwogICAgY29uc3QgY2hhbmdlcz17W2tleV06bGlzdC5maWx0ZXIoKF8saSk9PmkhPT1pbmRleCl9OwogICAgaWYo',
  'a2V5IT09J3JvdXRlcycpY2hhbmdlcy5yb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVzLmZpbHRlcihyb3V0ZT0+cm91dGVbZmllbGRdIT09ZW50cnkpOwogICAg',
  'Y29uZmlybUFjdGlvbihsYWJlbCsn44KS5YmK6ZmkJywnPHA+Jytlc2ModGl0bGUpKyc8L3A+PHA+5paw6KaP5L6d6aC844Gu6YG45oqe6IKi44Go5a++5b+c',
  '44Or44O844Or44GL44KJ5aSW44GX44G+44GZ44CC55m76Yyy5riI44G/44Gu5L6d6aC844Gr44Gv5L+d5a2Y5pmC44Gu6Kit5a6a44GM5q6L44KK44G+44GZ',
  '44CCPC9wPicsJ+WJiumZpOOBmeOCiycsKCk9PnBlcnNpc3QoY2hhbmdlcyxsYWJlbCsn44KS5YmK6ZmkIOKAlCAnK3RpdGxlKSk7CiAgICByZXR1cm47CiAg',
  'fQogIGNvbnN0IHJlcGxhY2U9dmFsdWU9PmluZGV4PDA/Wy4uLmxpc3QsdmFsdWVdOmxpc3QubWFwKCh2LGkpPT5pPT09aW5kZXg/dmFsdWU6dik7CiAgaWYo',
  'a2V5PT09J3JvdXRlcycpewogICAgaWYoIXByZWZlcmVuY2VzLnBsYWNlcy5sZW5ndGh8fCFwcmVmZXJlbmNlcy5tZXRob2RzLmxlbmd0aCl0aHJvdyBFcnJv',
  'cign5YWI44Gr55m66YCB5aC05omA44Go55m66YCB5pa55rOV44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjdXJyZW50PWVu',
  'dHJ5Pz9kZWZhdWx0RmxvdyhwcmVmZXJlbmNlcy5wbGFjZXNbMF0pOwogICAgY29uc3QgZmllbGRzPWZvcm1GaWVsZHMoW1sn55m66YCB5aC05omAJywnc3Rv',
  'cmUnLGVudHJ5Py5zdG9yZSxwcmVmZXJlbmNlcy5wbGFjZXNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyxlbnRyeT8ubWV0aG9kLHByZWZlcmVuY2VzLm1l',
  'dGhvZHNdXSk7CiAgICBzaG93KGVudHJ5PyfnmbrpgIHjg6vjg7zjg6vjgpLlpInmm7QnOifnmbrpgIHjg6vjg7zjg6vjgpLov73liqAnLCc8Zm9ybT4nK2Zp',
  'ZWxkcysnPGxhYmVsPlFS55m76Yyy5ouF5b2TPHNlbGVjdCBuYW1lPSJxckJ5Ij4nK29wdGlvbnMoT2JqZWN0LmVudHJpZXMocXJSb2xlcyksY3VycmVudC5x',
  'ckJ5KSsnPC9zZWxlY3Q+PC9sYWJlbD48bGFiZWw+44K544OG44O844K/44K544Gu6YCy44G/5pa5PHNlbGVjdCBuYW1lPSJwYWNrIj4nK29wdGlvbnMoW1sn',
  'eWVzJywn5qKx5YyF5b6F44GhIOKGkiDmorHljIXmuIjjgb8g4oaSIOeZuumAgea4iOOBvyddLFsnbm8nLCfmorHljIXlvoXjgaEg4oaSIOeZuumAgea4iOOB',
  'vyddXSxjdXJyZW50LnBhY2s/J3llcyc6J25vJykrJzwvc2VsZWN0PjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7kv53l',
  'rZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgICBoYW5kbGVGb3JtKGZvcm09PnsKICAgICAgY29uc3QgdmFsdWVzPU9iamVjdC5mcm9tRW50cmllcyhu',
  'ZXcgRm9ybURhdGEoZm9ybSkpOwogICAgICBpZihsaXN0LnNvbWUoKHIsaSk9PmkhPT1pbmRleCYmci5zdG9yZT09PXZhbHVlcy5zdG9yZSYmci5tZXRob2Q9',
  'PT12YWx1ZXMubWV0aG9kKSl0aHJvdyBFcnJvcign44GT44Gu57WE44G/5ZCI44KP44Gb44Gv44GZ44Gn44Gr55m76Yyy44GV44KM44Gm44GE44G+44GZ44CC',
  'Jyk7CiAgICAgIGNvbnN0IHJvdXRlPXsuLi52YWx1ZXMscGFjazp2YWx1ZXMucGFjaz09PSd5ZXMnfTsKICAgICAgcmV0dXJuIHBlcnNpc3Qoe3JvdXRlczpy',
  'ZXBsYWNlKHJvdXRlKX0sJ+eZuumAgeODq+ODvOODq+OCkuS/neWtmCDigJQgJytyb3V0ZS5zdG9yZSsnIMK3ICcrcm91dGUubWV0aG9kKTsKICAgIH0pOwog',
  'ICAgcmV0dXJuOwogIH0KICBzaG93KGxhYmVsKyhlbnRyeT8n44KS5aSJ5pu0Jzon44KS6L+95YqgJyksJzxmb3JtPjxsYWJlbD4nK2xhYmVsKyc8aW5wdXQg',
  'bmFtZT0idmFsdWUiIHZhbHVlPSInK2VzYyhlbnRyeSkrJyIgcmVxdWlyZWQgbWF4bGVuZ3RoPSIxMDAiPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFy',
  'eSIgdHlwZT0ic3VibWl0Ij7kv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+Jyk7CiAgaGFuZGxlRm9ybShmb3JtPT57CiAgICBjb25zdCB2YWx1ZT1mb3Jt',
  'LmVsZW1lbnRzLnZhbHVlLnZhbHVlLnRyaW0oKTsKICAgIGlmKCF2YWx1ZXx8bGlzdC5zb21lKCh2LGkpPT5pIT09aW5kZXgmJnY9PT12YWx1ZSkpdGhyb3cg',
  'RXJyb3IoJ+acqueZu+mMsuOBruWQjeensOOCkuWFpeWKm+OBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3Qgcm91dGVzPWVudHJ5P3ByZWZlcmVu',
  'Y2VzLnJvdXRlcy5tYXAocj0+cltmaWVsZF09PT1lbnRyeT97Li4ucixbZmllbGRdOnZhbHVlfTpyKTpwcmVmZXJlbmNlcy5yb3V0ZXM7CiAgICByZXR1cm4g',
  'cGVyc2lzdCh7W2tleV06cmVwbGFjZSh2YWx1ZSkscm91dGVzfSxsYWJlbCsn44KS5L+d5a2YIOKAlCAnK3ZhbHVlKTsKICB9KTsKfQoKZnVuY3Rpb24gcmVu',
  'ZGVyQ2FyZHMoKXsKICBjb25zdCBzZWFyY2ggPSBub3JtYWxpemUocXVlcnkudHJpbSgpKTsKICBjb25zdCBmb3VuZCA9IHZpc2libGVJdGVtcygpLmZpbHRl',
  'cihpdGVtPT5maWx0ZXJzW2ZpbHRlcl1bMV0oaXRlbSkmJighc3RvcmVGaWx0ZXJ8fHN0b3JlRmlsdGVyPT09aXRlbS5zdG9yZSkmJm5vcm1hbGl6ZShpdGVt',
  'LmNvZGUrJyAnK2l0ZW0ubmFtZSkuaW5jbHVkZXMoc2VhcmNoKSk7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3Jlc3VsdHMnKS50ZXh0Q29udGVudCA9',
  'IGZvdW5kLmxlbmd0aCsn5Lu2JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjY2FyZHMnKS5pbm5lckhUTUwgPSBmb3VuZC5zbGljZSgwLGxpbWl0KS5t',
  'YXAoY2FyZCkuam9pbignJykgfHwgJzxwIGNsYXNzPSJlbXB0eSI+6Kmy5b2T44GZ44KL5ZWG5ZOB44Gv44GC44KK44G+44Gb44KT44CCPC9wPic7CiAgZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignI21vcmUnKS5pbm5lckhUTUwgPSBmb3VuZC5sZW5ndGg+bGltaXQgPyBidG4oJ21vcmUnLGDjgoLjgaPjgajooajnpLrv',
  'vIjmrovjgoogJHtmb3VuZC5sZW5ndGgtbGltaXR95Lu277yJYCkgOiAnJzsKfQpmdW5jdGlvbiBmbGFzaCh0ZXh0KXsKICBub3RpY2UudGV4dENvbnRlbnQ9',
  'dGV4dDsKICBjbGVhclRpbWVvdXQobm90aWNlVGltZXIpOwogIG5vdGljZVRpbWVyPXNldFRpbWVvdXQoKCk9Pm5vdGljZS50ZXh0Q29udGVudD0nJywzMzAw',
  'KTsKfQpmdW5jdGlvbiBzaG93KHRpdGxlLGJvZHkpewogIGNvbnN0IG9wZW4gPSBkaWFsb2cub3BlbjsKICBkaWFsb2cuaW5uZXJIVE1MPWA8ZGl2IGNsYXNz',
  'PSJoZWFkaW5nIj48aDIgaWQ9ImRpYWxvZy10aXRsZSI+JHt0aXRsZX08L2gyPiR7YnRuKCdjbG9zZScsJ+mWieOBmOOCiycpfTwvZGl2PiR7Ym9keX08cCBj',
  'bGFzcz0iZXJyb3IiIHJvbGU9ImFsZXJ0Ij48L3A+YDsKICBpZighb3BlbikgZGlhbG9nLnNob3dNb2RhbCgpOwp9CmZ1bmN0aW9uIGl0ZW1JbmZvKGl0ZW0p',
  'e3JldHVybiBgPHA+JHtlc2MoaXRlbS5uYW1lKX0gwrcgJHtlc2MoaXRlbS5jb2RlKX08YnI+JHtlc2MoaXRlbS5zdG9yZSl9PC9wPmA7fQpmdW5jdGlvbiBm',
  'b3JtRmllbGRzKGZpZWxkcyl7cmV0dXJuIGZpZWxkcy5tYXAoKFtsYWJlbCxuYW1lLHZhbHVlLGNob2ljZXNdKT0+YDxsYWJlbD4ke2xhYmVsfSR7Y2hvaWNl',
  'cz9gPHNlbGVjdCBuYW1lPSIke25hbWV9Ij4ke29wdGlvbnMoY2hvaWNlcy5tYXAocz0+W3Msc10pLHZhbHVlKX08L3NlbGVjdD5gOmA8aW5wdXQgbmFtZT0i',
  'JHtuYW1lfSIgdmFsdWU9IiR7ZXNjKHZhbHVlKX0iIG1heGxlbmd0aD0iJHtuYW1lPT09J3Bob3RvVXJsJz8yMDQ4OjEwMH0iICR7Wydjb2RlJywnbmFtZScs',
  'J21ldGhvZCddLmluY2x1ZGVzKG5hbWUpPydyZXF1aXJlZCc6Jyd9PmB9PC9sYWJlbD5gKS5qb2luKCcnKTt9CmZ1bmN0aW9uIGVkaXQoaXRlbSxkcmFmdCl7',
  'CiAgY29uc3QgeD1pdGVtfHxkcmFmdHx8e307CiAgaWYoIWl0ZW0mJiFwcmVmZXJlbmNlcy5yb3V0ZXMubGVuZ3RoKXRocm93IEVycm9yKCflhYjjgavoqK3l',
  'rprjgafnmbrpgIHjg6vjg7zjg6vjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICBjb25zdCBsb2NhdGlvbnM9Wy4uLm5ldyBTZXQoWy4uLnBy',
  'ZWZlcmVuY2VzLnJvdXRlcy5tYXAocj0+ci5zdG9yZSksLi4uKGl0ZW0/LnN0b3JlP1tpdGVtLnN0b3JlXTpbXSldKV07CiAgY29uc3QgbWF0Y2hpbmc9ZHJh',
  'ZnQ/cHJlZmVyZW5jZXMucm91dGVzLmZpbHRlcihyPT5yLm1ldGhvZD09PWRyYWZ0Lm1ldGhvZCk6W107CiAgY29uc3Qgc3VnZ2VzdGVkPW1hdGNoaW5nLmxl',
  'bmd0aD09PTE/bWF0Y2hpbmdbMF0uc3RvcmU6dW5kZWZpbmVkOwogIHNob3coaXRlbT8n55m66YCB5L6d6aC844KS57eo6ZuGJzpkcmFmdD8n5qW95Zmo566h',
  '55CG44GL44KJ55m66YCB5L6d6aC844KS55m76YyyJzon55m66YCB5L6d6aC844KS6L+95YqgJyxgPGZvcm0gaWQ9ImVkaXQtZm9ybSI+CiAgJHtkcmFmdD9g',
  'PHA+5Ye66I2355Wq5Y+3ICR7ZXNjKGRyYWZ0LnNvdXJjZU9yZGVySWQpfSR7ZHJhZnQubWV0aG9kPycgwrcg5YWD44Gu55m66YCB5pa55rOVICcrZXNjKGRy',
  'YWZ0Lm1ldGhvZCk6Jyd9PC9wPmA6Jyd9CiAgJHtmb3JtRmllbGRzKFtbJ+WVhuWTgUlEJywnY29kZScseC5jb2RlXSxbJ+WVhuWTgeWQjScsJ25hbWUnLHgu',
  'bmFtZV0sWyfosqnlo7LlhYgnLCdwbGF0Zm9ybScseC5wbGF0Zm9ybT8/cGxhdGZvcm1zWzBdLFsuLi5uZXcgU2V0KFsuLi5wbGF0Zm9ybXMsLi4uKGRyYWZ0',
  'Py5wbGF0Zm9ybT9bZHJhZnQucGxhdGZvcm1dOltdKV0pXV0sWyfnmbrpgIHloLTmiYAnLCdzdG9yZScsaXRlbT8uc3RvcmU/P3N1Z2dlc3RlZCxkcmFmdCYm',
  'IXN1Z2dlc3RlZD9bJycsLi4ubG9jYXRpb25zXTpsb2NhdGlvbnNdLFsn55m66YCB5pa55rOVJywnbWV0aG9kJyx4Lm1ldGhvZCxbXV0sWyfllYblk4Hlhpnn',
  'nJ9VUkzvvIjku7vmhI/vvIknLCdwaG90b1VybCcseC5waG90b1VybF0sWyfkv53nrqHloLTmiYDvvIjku7vmhI/vvIknLCdsb2NhdGlvbicseC5sb2NhdGlv',
  'bl1dKX0KICA8cCBpZD0iZmxvdy1wcmV2aWV3IiBjbGFzcz0ic3VidGxlIj48L3A+CiAgPGxhYmVsPueZuumAgeODoeODou+8iOS7u+aEj++8iTx0ZXh0YXJl',
  'YSBuYW1lPSJpbnN0cnVjdGlvbnMiIG1heGxlbmd0aD0iMTAwMCIgcm93cz0iMiI+JHtlc2MoeC5pbnN0cnVjdGlvbnMpfTwvdGV4dGFyZWE+PC9sYWJlbD4K',
  'ICA8YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBjb25zdCBwbGFjZT1kaWFs',
  'b2cucXVlcnlTZWxlY3RvcignW25hbWU9c3RvcmVdJyk7CiAgY29uc3QgbWV0aG9kPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1tZXRob2RdJyk7CiAg',
  'Y29uc3Qgc2VsZWN0ZWRGbG93PSgpPT5pdGVtJiZwbGFjZS52YWx1ZT09PWl0ZW0uc3RvcmUmJm1ldGhvZC52YWx1ZT09PWl0ZW0ubWV0aG9kP2l0ZW0uZmxv',
  'dzpwcmVmZXJlbmNlcy5yb3V0ZXMuZmluZChyPT5yLnN0b3JlPT09cGxhY2UudmFsdWUmJnIubWV0aG9kPT09bWV0aG9kLnZhbHVlKTsKICBjb25zdCBzaG93',
  'Rmxvdz0oKT0+e2NvbnN0IGZsb3c9c2VsZWN0ZWRGbG93KCk7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNmbG93LXByZXZpZXcnKS50ZXh0Q29udGVudD1mbG93',
  'PydRUu+8micrcXJSb2xlc1tmbG93LnFyQnldKycg77yPICcrZmxvd0xhYmVsKGZsb3cpOicnO307CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAg',
  'Y29uc3QgY2hvaWNlcz1wcmVmZXJlbmNlcy5yb3V0ZXMuZmlsdGVyKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSkubWFwKHI9PnIubWV0aG9kKTsKICAgIGlm',
  'KGRyYWZ0JiZjaG9pY2VzLmxlbmd0aD4xJiYhY2hvaWNlcy5pbmNsdWRlcyhkcmFmdC5tZXRob2QpKWNob2ljZXMudW5zaGlmdCgnJyk7CiAgICBpZihpdGVt',
  'JiZpdGVtLnN0b3JlPT09cGxhY2UudmFsdWUpY2hvaWNlcy5wdXNoKGl0ZW0ubWV0aG9kKTsKICAgIG1ldGhvZC5pbm5lckhUTUw9b3B0aW9ucyhbLi4ubmV3',
  'IFNldChjaG9pY2VzKV0ubWFwKHY9Plt2LHZdKSxpdGVtPy5zdG9yZT09PXBsYWNlLnZhbHVlP2l0ZW0ubWV0aG9kOmRyYWZ0Py5tZXRob2QpOwogICAgc2hv',
  'd0Zsb3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlzdGVuZXIo',
  'J2NoYW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3BsYWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRydWU7fQog',
  'IHVwZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4uLm5ldyBG',
  'b3JtRGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJpbSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVlO3ZhbHVl',
  'cy5tZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFsdWVzLm5hbWV8fCF2YWx1ZXMuc3RvcmV8fCF2YWx1ZXMubWV0aG9kKSB0',
  'aHJvdyBFcnJvcign5ZWG5ZOBSUTjg7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5XjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0',
  'IGZsb3c9c2VsZWN0ZWRGbG93KCk7CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O8',
  '44Or44KS6Kit5a6a44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMuZmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAg',
  'aWYodmFsdWVzLnBob3RvVXJsJiYhc2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRocm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8g',
  'aHR0cHM6Ly8g44Gn5aeL44KB44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMu',
  'c3RvcmV8fGl0ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBuZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJv',
  'dXRlP251bGw6aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFs',
  'dWVzLGlkOmNyeXB0by5yYW5kb21VVUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGlmKGRyYWZ0KXsKICAg',
  'ICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+e2NvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdpbXBvcnRJbnN0cnVtZW50T3JkZXInLGRyYWZ0LnNvdXJjZU9y',
  'ZGVySWQsbmV4dCk7CiAgICAgICAgYWNjZXB0SXRlbShyZXN1bHQuaXRlbSxyZXN1bHQuZXhpc3Rpbmc/J+eZu+mMsua4iOOBv+OBrueZuumAgeS+nemgvOOC',
  'kuihqOekuuOBl+OBvuOBl+OBnyc6J+alveWZqOeuoeeQhuOBrueZuumAgeS+nemgvOOCkueZu+mMsuOBl+OBvuOBl+OBnycpOwogICAgICB9KTsKICAgICAg',
  'cGVuZGluZ0ltcG9ydD1udWxsOwogICAgICBnb29nbGUuc2NyaXB0Lmhpc3RvcnkucmVwbGFjZSh7fSwge30sICcnKTsKICAgIH1lbHNlIGF3YWl0IHB1dChu',
  'ZXh0LGl0ZW0/J+eZuumAgeS+nemgvOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OBvuOBl+OBnycsJ2VkaXQnKTsK',
  'ICAgIGlmKCFpdGVtKXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQogIH0pOwp9CmZ1bmN0aW9uIGhh',
  'bmRsZUZvcm0oaGFuZGxlcil7CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignc3Vi',
  'bWl0Jyxhc3luYyBldmVudD0+ewogICAgZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAgICBjb25zdCBzdWJtaXQ9Zm9y',
  'bS5xdWVyeVNlbGVjdG9yKCdidXR0b25bdHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9y',
  'KCcuZXJyb3InKS50ZXh0Q29udGVudD0nJzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3Io',
  'Jy5lcnJvcicpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInO30KICAgIGZpbmFsbHl7c3VibWl0',
  'LmRpc2FibGVkPWZhbHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVq',
  'ZWN0KT0+ewogICAgZ29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0',
  'KEVycm9yKGVycm9yLm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1',
  'bmN0aW9uIGRpZFNhdmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMg',
  'ZnVuY3Rpb24gdXBkYXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5n',
  'PWZhbHNlO30KfQphc3luYyBmdW5jdGlvbiBjb21taXQobmV4dCx0ZXh0LGNsb3NlPXRydWUsZW50cnk9Jycsc2V0dGluZ3M9cHJlZmVyZW5jZXMpewogIGF3',
  'YWl0IHVwZGF0aW5nKGFzeW5jKCk9PnsKICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24se3Bs',
  'YWNlczpzZXR0aW5ncy5wbGFjZXMsbWV0aG9kczpzZXR0aW5ncy5tZXRob2RzLHJvdXRlczpzZXR0aW5ncy5yb3V0ZXN9KTsKICAgIHNldHRpbmdzVmVyc2lv',
  'bj1yZXNwb25zZS52ZXJzaW9uOwogICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93',
  'KCksdGV4dH0sLi4ucHJlZmVyZW5jZXMubG9nXX07CiAgICBpZihjbG9zZSlkaWRTYXZlKHRleHQpOwogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRl',
  'bSx0ZXh0KXsKICBpdGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVk',
  'KTsKICBkaWRTYXZlKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyl7CiAgYXdhaXQgdXBkYXRp',
  'bmcoYXN5bmMoKT0+YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0K',
  'ZnVuY3Rpb24gc2hhcmVMaW5lKGl0ZW0pewogIGNvbnN0IHRpdGxlPXJvbGU9PT0nYWRtaW4nPyfnmbrpgIHkvp3poLwnOifnmbrpgIHlrozkuoYnOwogIGNv',
  'bnN0IHRleHQ9W3RpdGxlLGl0ZW0uY29kZSsnICcraXRlbS5uYW1lLGl0ZW0uc3RvcmUrJyDCtyAnK2l0ZW0ubWV0aG9kLCfnmbrpgIHnrqHnkIbjgafnorro',
  'qo3vvJonLCdodHRwczovL3NjcmlwdC5nb29nbGUuY29tL21hY3Jvcy9zL0FLZnljYnpUM1FYb25hZVQ2Z1JqeEdhVW5tYU9DS0lPZDZyTWZIdjFaYXJXUFIt',
  'ZVlYRDlWRmJzOS1wa2VqeVBvUDg2VmJCY3JRL2V4ZWMnXS5qb2luKCdcbicpOwogIGNvbnN0IGxpbms9J2h0dHBzOi8vbGluZS5tZS9SL3NoYXJlP3RleHQ9',
  'JytlbmNvZGVVUklDb21wb25lbnQodGV4dCk7CiAgc2hvdygnTElOReOBp+WFseaciScsJzxwPkxJTkXjgafpgIHkv6HlhYjjgpLpgbjjgpPjgafjgY/jgaDj',
  'gZXjgYTjgII8L3A+PGxhYmVsPuWFseacieOBmeOCi+aWh+eroDx0ZXh0YXJlYSByb3dzPSI2IiByZWFkb25seT4nK2VzYyh0ZXh0KSsnPC90ZXh0YXJlYT48',
  'L2xhYmVsPjxkaXYgY2xhc3M9ImFjdGlvbnMiPjxhIGNsYXNzPSJzaGFyZS1saW5rIiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBub3JlZmVycmVy',
  'IiBocmVmPSInK2VzYyhsaW5rKSsnIj5MSU5F44KS6ZaL44GPPC9hPicrYnRuKCdjb3B5LWxpbmUnLCfmlofnq6DjgpLjgrPjg5Tjg7wnKSsnPC9kaXY+Jyk7',
  'CiAgY29uc3QgZmllbGQ9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ3RleHRhcmVhJyk7CiAgZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tkYXRhLWFjdGlvbj1jb3B5',
  'LWxpbmVdJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGFzeW5jKCk9PnsKICAgIGZpZWxkLmZvY3VzKCk7ZmllbGQuc2VsZWN0KCk7CiAgICB0cnl7aWYo',
  'IWRvY3VtZW50LmV4ZWNDb21tYW5kKCdjb3B5JykpYXdhaXQgbmF2aWdhdG9yLmNsaXBib2FyZC53cml0ZVRleHQodGV4dCk7Zmxhc2goJ+aWh+eroOOCkuOC',
  's+ODlOODvOOBl+OBvuOBl+OBnycpO30KICAgIGNhdGNoe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD0n6YG45oqe44GV44KM',
  '44Gf5paH56ug44KS56uv5pyr44Gu44Kz44OU44O85pON5L2c44Gn44Kz44OU44O844GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgfSk7Cn0KZnVuY3Rpb24g',
  'Y29uZmlybUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlw',
  'ZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1',
  'cGxvYWQoaXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9',
  'k+iAheOBq+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLnlLvlg4/vvIhQTkfvvI9KUEVH77yPV2ViUOODuzUg',
  'TULjgb7jgafvvIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2UvcG5nLGltYWdlL2pwZWcsaW1hZ2Uvd2VicCIgcmVxdWly',
  'ZWQ+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OCkuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsK',
  'ICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5pbWFnZS5maWxlc1swXTsKICAgIGlmKCFmaWxlfHwhWydp',
  'bWFnZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8fGZpbGUuc2l6ZT41MDAwMDAwKSB0aHJvdyBFcnJvcign',
  'NSBNQuS7peS4i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7CiAgICB0cnl7Y29uc3QgYml0bWFwPWF3',
  'YWl0IGNyZWF0ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Rocm93IEVycm9yKCfnlLvlg4/jgpLplovjgZHjgb7jgZvj',
  'gpPjgafjgZfjgZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAg',
  'ICAgIGNvbnN0IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICAgICAgY29uc3QgcmVhZGVyPW5ldyBGaWxlUmVhZGVy',
  'KCk7CiAgICAgICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3VsdCkuc3BsaXQoJywnKVsxXSk7CiAgICAgICAgcmVhZGVy',
  'Lm9uZXJyb3I9KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJykpOwogICAgICAgIHJlYWRlci5y',
  'ZWFkQXNEYXRhVVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgYWNjZXB0SXRlbShhd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZlcnNpb24s',
  'ZmlsZS50eXBlLGJhc2U2NCksJ1FS55S75YOP44KS5L+d5a2Y44GX44G+44GX44GfJyk7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBpbWFnZShp',
  'dGVtKXsKICBzaG93KCfnmbrpgIHnlKhRUuOCs+ODvOODiScsaXRlbUluZm8oaXRlbSkrJzxwIHJvbGU9InN0YXR1cyI+55S75YOP44KS6Kqt44G/6L6844G/',
  '5Lit4oCmPC9wPicpOwogIGNvbnN0IGhlYWRpbmc9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2ctdGl0bGUnKTsKICB0cnl7CiAgICBjb25zdCByZXN1',
  'bHQ9YXdhaXQgY2FsbCgncXJSZWFkJyxpdGVtLmlkKTsKICAgIGlmKCFkaWFsb2cub3Blbnx8IWhlYWRpbmcuaXNDb25uZWN0ZWQpcmV0dXJuOwogICAgaWYo',
  'IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhyZXN1bHQubWltZSkpdGhyb3cgRXJyb3IoJ+eUu+WDj+W9ouW8j+OB',
  'jOato+OBl+OBj+OBguOCiuOBvuOBm+OCk+OAgicpOwogICAgY29uc3QgaW1nPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2ltZycpOwogICAgaW1nLmFsdD0n',
  '55m66YCB55SoUVLjgrPjg7zjg4knOwogICAgaW1nLnNyYz0nZGF0YTonK3Jlc3VsdC5taW1lKyc7YmFzZTY0LCcrcmVzdWx0LmJhc2U2NDsKICAgIGRpYWxv',
  'Zy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNdJykucmVwbGFjZVdpdGgoaW1nKTsKICB9Y2F0Y2goZXJyb3IpewogICAgaWYoaGVhZGluZy5pc0Nvbm5l',
  'Y3RlZCl7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS50ZXh0Q29udGVudD0nJztkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJyku',
  'dGV4dENvbnRlbnQ9ZXJyb3IubWVzc2FnZTt9CiAgfQp9CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PntpZihldmVudC50YXJnZXQu',
  'Y2xvc2VzdCgnW2RhdGEtYWN0aW9uPWNsb3NlXScpJiYhc2F2aW5nKWRpYWxvZy5jbG9zZSgpO30pOwpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2FuY2Vs',
  'JyxldmVudD0+e2lmKHNhdmluZylldmVudC5wcmV2ZW50RGVmYXVsdCgpO30pOwpjb25zdCB0cmFuc2l0aW9ucz17CiAgcGFjazpbJ3BhY2tlZCcsJ+aiseWM',
  'heWujOS6hicsJ+aiseWMheWujOS6huOBq+OBmeOCiyddLAogIHNoaXA6Wydkb25lJywn55m66YCB5a6M5LqG44Gu56K66KqNJywn55m66YCB5a6M5LqG44Gr',
  '44GZ44KLJ10sCiAgbm90aWZ5Olsnbm90aWZpZWQnLCfnmbrpgIHpgJrnn6Xjga7norroqo0nLCfpgJrnn6XmuIjjgb/jgavjgZnjgosnXSwKICBjYW5jZWw6',
  'WydjYW5jZWxsZWQnLCfnmbrpgIHkvp3poLzjga7jgq3jg6Pjg7Pjgrvjg6snLCfjgq3jg6Pjg7Pjgrvjg6vjgZnjgosnXQp9Owphc3luYyBmdW5jdGlvbiBh',
  'Y3Rpb24oZXZlbnQpewogIGNvbnN0IGJ1dHRvbj1ldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uXScpOwogIGlmKCFidXR0b258fHNhdmluZyly',
  'ZXR1cm47CiAgY29uc3QgbmFtZT1idXR0b24uZGF0YXNldC5hY3Rpb247CiAgY29uc3QgaXRlbT1pdGVtcy5maW5kKGk9PmkuaWQ9PT1idXR0b24uY2xvc2Vz',
  'dCgnW2RhdGEtaWRdJyk/LmRhdGFzZXQuaWQpOwogIGlmKG5hbWU9PT0nc3RhdCcpe2ZpbHRlcj1idXR0b24uZGF0YXNldC5maWx0ZXI7bGltaXQ9MjQ7cmVu',
  'ZGVyKCk7YXBwLnF1ZXJ5U2VsZWN0b3IoYFtkYXRhLWZpbHRlcj0iJHtmaWx0ZXJ9Il1gKS5mb2N1cygpO3JldHVybjt9CiAgaWYobmFtZT09PSdtb3JlJyl7',
  'bGltaXQrPTI0O3JlbmRlckNhcmRzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3BsYWNlJyl7CiAgICBzdG9yZUZpbHRlcj1idXR0b24uZGF0YXNldC5wbGFj',
  'ZTtsaW1pdD0yNDsKICAgIGZvcihjb25zdCBjaG9pY2Ugb2YgYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJ1tkYXRhLWFjdGlvbj1wbGFjZV0nKSljaG9pY2Uuc2V0',
  'QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhjaG9pY2U9PT1idXR0b24pKTsKICAgIHJlbmRlckNhcmRzKCk7cmV0dXJuOwogIH0KICBpZihuYW1l',
  'LnN0YXJ0c1dpdGgoJ3NldHRpbmdzLScpKXt1cGRhdGVTZXR0aW5nKGJ1dHRvbik7cmV0dXJuO30KICBpZihuYW1lPT09J2FkZCcpe2VkaXQoKTtyZXR1cm47',
  'fQogIGlmKCFpdGVtKXJldHVybjsKICBpZih3b3JrZXJQcmV2aWV3KCkmJm5hbWUhPT0ncXInKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0',
  'ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdxcicpe2ltYWdlKGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdsaW5lJyl7c2hhcmVMaW5lKGl0ZW0pO3Jl',
  'dHVybjt9CiAgaWYobmFtZT09PSd1cGxvYWQnJiZpdGVtLmZsb3cucXJCeT09PXJvbGUpe3VwbG9hZChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndW5k',
  'bycpewogICAgY29uc3QgcHJldmlvdXM9IWl0ZW0uZmxvdy5wYWNrJiZpdGVtLnN0YXRlPT09J2RvbmUnPyd3YWl0aW5nJzpzdGF0dXNlc1tzdGF0dXNlcy5p',
  'bmRleE9mKGl0ZW0uc3RhdGUpLTFdOwogICAgaWYocHJldmlvdXMpY29uZmlybUFjdGlvbign54q25oWL44KS5oi744GZJyxgJHtpdGVtSW5mbyhpdGVtKX08',
  'cD7jgIwke3N0YXRlc1twcmV2aW91c11944CN44Gr5oi744GX44G+44GZ44CCPC9wPmAsJ+eKtuaFi+OCkuaIu+OBmScsKCk9PnB1dCh7Li4uaXRlbSxzdGF0',
  'ZTpwcmV2aW91c30sJ+eKtuaFi+OCkuaIu+OBl+OBvuOBl+OBnycpKTsKICAgIHJldHVybjsKICB9CiAgaWYobmFtZT09PSdzaGlwJyYmbmVlZHNRcihpdGVt',
  'KSl7Zmxhc2goJ+WFiOOBqycrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0rJ+OBjFFS55S75YOP44KS55m76Yyy44GX44Gm44GP44Gg44GV44GEJyk7cmV0dXJu',
  'O30KICBjb25zdCBbbmV4dCx0aXRsZSxsYWJlbF09dHJhbnNpdGlvbnNbbmFtZV07CiAgaWYobmFtZT09PSdwYWNrJyl7YXdhaXQgcHV0KHsuLi5pdGVtLHN0',
  'YXRlOm5leHR9LCfmorHljIXmuIjjgb/jgavjgZfjgb7jgZfjgZ8nKTtyZXR1cm47fQogIGNvbnN0IHByb21wdD1uYW1lPT09J25vdGlmeSc/J+iyqeWjsuOC',
  'teOCpOODiOOBp+eZuumAgemAmuefpeOCkumAgeS/oea4iOOBv+OBp+OBmeOBi++8nyc6bmFtZT09PSdzaGlwJz8ocG9zdChpdGVtKT8n44GT44Gu5ZWG5ZOB',
  '44KS44Od44K544OI44Gr5oqV5Ye944GX44G+44GX44Gf44GL77yfJzon44GT44Gu5ZWG5ZOB44Gu55m66YCB44Gv5a6M5LqG44GX44G+44GX44Gf44GL77yf',
  'Jyk6J+OBk+OBrueZuumAgeS+nemgvOOCkuOCreODo+ODs+OCu+ODq+OBl+OBvuOBmeOBi++8nyc7CiAgY29uZmlybUFjdGlvbih0aXRsZSxgJHtpdGVtSW5m',
  'byhpdGVtKX08cD4ke3Byb21wdH08L3A+YCxsYWJlbCwoKT0+cHV0KHsuLi5pdGVtLHN0YXRlOm5leHR9LGAke3N0YXRlc1tuZXh0XX3jgavjgZfjgb7jgZfj',
  'gZ9gKSk7Cn0KY29uc3QgbG9naW49ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI2xvZ2luJyk7CmNvbnN0IHNoZWxsPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3Io',
  'JyNzaGVsbCcpOwpjb25zdCBzeW5jU3RhdHVzPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jLXN0YXR1cycpOwpmdW5jdGlvbiB1c2VTbmFwc2hvdChy',
  'ZXN1bHQpewogIGl0ZW1zPXJlc3VsdC5pdGVtcy5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBpZihyZXN1bHQucm9sZT09PSdhZG1pbicp',
  'ewogICAgc2V0dGluZ3NWZXJzaW9uPXJlc3VsdC52ZXJzaW9uOwogICAgcHJlZmVyZW5jZXM9ey4uLmRlZmF1bHRzKCkscm91dGVzOmRlZmF1bHRSb3V0ZXMo',
  'KSwuLi5yZXN1bHQuc2V0dGluZ3MsbG9nOnJlc3VsdC5sb2d9OwogIH0KfQphc3luYyBmdW5jdGlvbiBzeW5jKG1hbnVhbD1mYWxzZSl7CiAgaWYoIWFjY291',
  'bnR8fHNhdmluZ3x8cmVmcmVzaEluUHJvZ3Jlc3N8fGRpYWxvZy5vcGVuKXJldHVybjsKICBjb25zdCBzZXF1ZW5jZT13cml0ZVNlcXVlbmNlLCBhY3RpdmVL',
  'ZXk9a2V5OwogIHJlZnJlc2hJblByb2dyZXNzPXRydWU7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBpZihh',
  'Y2NvdW50JiZhY3RpdmVLZXk9PT1rZXkmJnNlcXVlbmNlPT09d3JpdGVTZXF1ZW5jZSYmIXNhdmluZyYmIWRpYWxvZy5vcGVuKXsKICAgICAgY29uc3QgdXBk',
  'YXRlPUpTT04uc3RyaW5naWZ5KGl0ZW1zKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5pdGVtcyl8fHNldHRpbmdzVmVyc2lvbiE9PShyZXN1bHQudmVyc2lv',
  'bj8/c2V0dGluZ3NWZXJzaW9uKXx8SlNPTi5zdHJpbmdpZnkocHJlZmVyZW5jZXMubG9nKSE9PUpTT04uc3RyaW5naWZ5KHJlc3VsdC5sb2c/P3ByZWZlcmVu',
  'Y2VzLmxvZyk7CiAgICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICAgIGlmKHVwZGF0ZSYmZG9jdW1lbnQuYWN0aXZlRWxlbWVudD8uaWQhPT0nc2VhcmNo',
  'JylyZW5kZXIoKTsKICAgICAgZWxzZSBpZih1cGRhdGUmJnJvbGUhPT0nc2V0dGluZ3MnKXJlbmRlckNhcmRzKCk7CiAgICAgIHN5bmNTdGF0dXMudGV4dENv',
  'bnRlbnQ9J+WQjOacnyAnK2RhdGUuZm9ybWF0KERhdGUubm93KCkpOwogICAgfQogIH1jYXRjaChlcnJvcil7aWYoYWNjb3VudClzeW5jU3RhdHVzLnRleHRD',
  'b250ZW50PSflkIzmnJ/jgafjgY3jgb7jgZvjgpPjgafjgZfjgZ/jgILlho3oqabooYzjgZfjgabjgY/jgaDjgZXjgYTjgIInO30KICBmaW5hbGx5e3JlZnJl',
  'c2hJblByb2dyZXNzPWZhbHNlO30KICBpZihtYW51YWwpZmxhc2goc3luY1N0YXR1cy50ZXh0Q29udGVudCk7Cn0KZnVuY3Rpb24gc2lnbk91dCgpewogIGFj',
  'Y291bnQ9bnVsbDtrZXk9Jyc7aXRlbXM9W107c2Vzc2lvblN0b3JhZ2UucmVtb3ZlSXRlbSgnc2hpcHBpbmctcHJvZHVjdGlvbi1rZXknKTsKICBpZihkaWFs',
  'b2cub3BlbilkaWFsb2cuY2xvc2UoKTthcHAucmVwbGFjZUNoaWxkcmVuKCk7c2hlbGwuaGlkZGVuPXRydWU7CiAgZG9jdW1lbnQucXVlcnlTZWxlY3Rvcign',
  'bmF2JykuaGlkZGVuPXRydWU7CiAgbG9naW4uaGlkZGVuPWZhbHNlO2xvZ2luLmVsZW1lbnRzLmtleS52YWx1ZT0nJztsb2dpbi5lbGVtZW50cy5rZXkuZm9j',
  'dXMoKTsKfQphc3luYyBmdW5jdGlvbiBzaWduSW4odmFsdWUpewogIGtleT12YWx1ZS50cmltKCkudG9Mb3dlckNhc2UoKTsKICB0cnl7CiAgICBjb25zdCBy',
  'ZXN1bHQ9YXdhaXQgY2FsbCgnc25hcHNob3QnKTsKICAgIGFjY291bnQ9cmVzdWx0LnJvbGU7cm9sZT1hY2NvdW50O2ZpbHRlcj1yb2xlPT09J2FkbWluJz8n',
  'YWxsJzonb3Blbic7CiAgICBxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDsKICAgIHVzZVNuYXBzaG90KHJlc3VsdCk7CiAgICBzZXNzaW9uU3Rv',
  'cmFnZS5zZXRJdGVtKCdzaGlwcGluZy1wcm9kdWN0aW9uLWtleScsa2V5KTsKICAgIGxvZ2luLmhpZGRlbj10cnVlO3NoZWxsLmhpZGRlbj1mYWxzZTtkb2N1',
  'bWVudC5xdWVyeVNlbGVjdG9yKCduYXYnKS5oaWRkZW49ZmFsc2U7CiAgICBsb2dpbi5lbGVtZW50cy5rZXkudmFsdWU9Jyc7CiAgICBzeW5jU3RhdHVzLnRl',
  'eHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogICAgb3BlbkltcG9ydCgpOwogIH1jYXRjaChlcnJv',
  'cil7a2V5PScnO2xvZ2luLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQp9CmxvZ2luLmFkZEV2ZW50',
  'TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICBldmVudC5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGJ1dHRvbj1sb2dpbi5xdWVyeVNlbGVjdG9y',
  'KCdidXR0b24nKTsKICBidXR0b24uZGlzYWJsZWQ9dHJ1ZTtsb2dpbi5xdWVyeVNlbGVjdG9yKCdbcm9sZT1hbGVydF0nKS50ZXh0Q29udGVudD0nJzsKICB0',
  'cnl7YXdhaXQgc2lnbkluKGxvZ2luLmVsZW1lbnRzLmtleS52YWx1ZSk7fWZpbmFsbHl7YnV0dG9uLmRpc2FibGVkPWZhbHNlO30KfSk7CmRvY3VtZW50LnF1',
  'ZXJ5U2VsZWN0b3IoJyNsb2dvdXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXNpZ25PdXQoKTt9KTsKZG9jdW1lbnQucXVl',
  'cnlTZWxlY3RvcignI3N5bmMnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50',
  'LnF1ZXJ5U2VsZWN0b3IoJyMnK25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFt',
  'ZXx8c2F2aW5nKXJldHVybjsKICByb2xlPW5hbWU7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJzts',
  'aW1pdD0yNDtyZW5kZXIoKTtpZihyb2xlPT09J2FkbWluJylvcGVuSW1wb3J0KCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+',
  'YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJvcj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lm',
  'KGV2ZW50LnRhcmdldC5pZD09PSdzZWFyY2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRF',
  'dmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTts',
  'aW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpsZXQgYXJ0ZXJ5T3BlbmluZz1mYWxzZTsKYXN5bmMgZnVuY3Rpb24gb3BlbkFydGVyeUltcG9ydChmcmFnbWVudCl7',
  'CiAgaWYoYXJ0ZXJ5T3BlbmluZylyZXR1cm47CiAgYXJ0ZXJ5T3BlbmluZz10cnVlOwogIGNvbnN0IGFjdGl2ZT1rZXk7CiAgdHJ5ewogICAgY29uc3QgZGF0',
  'YT1hd2FpdCBjYWxsKCdhcnRlcnlEcmFmdCcsZnJhZ21lbnQpOwogICAgaWYoYWN0aXZlPT09a2V5JiZhY2NvdW50PT09J2FkbWluJyYmcm9sZT09PSdhZG1p',
  'bicmJiFkaWFsb2cub3BlbilyZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSk7CiAgfWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9',
  'CiAgZmluYWxseXthcnRlcnlPcGVuaW5nPWZhbHNlO30KfQpmdW5jdGlvbiByZW5kZXJBcnRlcnlJbXBvcnQoZnJhZ21lbnQsZGF0YSl7CiAgY29uc3Qge3Bh',
  'eWxvYWQsZXhpc3RpbmcsYXNzaWdubWVudCxzdWdnZXN0aW9uLGNoYW5nZWR9PWRhdGE7CiAgY29uc3QgaXNNYW51YWw9YXNzaWdubWVudD09PW51bGw7CiAg',
  'Y29uc3Qgc2F2ZWQ9bmV3IE1hcChleGlzdGluZy5tYXAocGFyY2VsPT5bcGFyY2VsLm51bWJlcixwYXJjZWxdKSk7CiAgY29uc3Qgcm91dGVTdG9yZXM9Wy4u',
  'Lm5ldyBTZXQocHJlZmVyZW5jZXMucm91dGVzLm1hcChyb3V0ZT0+cm91dGUuc3RvcmUpKV07CiAgY29uc3Qgcm91dGVzPW9wdGlvbnMoW1snJywn55m66YCB',
  '5aC05omA44KS6YG45oqeJ10sLi4ucm91dGVTdG9yZXMubWFwKHY9Plt2LHZdKV0sc3VnZ2VzdGlvbj8uc3RvcmU/PycnKTsKICBjb25zdCBnZXREZWZhdWx0',
  'PShudW1iZXIsaW5kZXgpPT5hc3NpZ25tZW50Py5bbnVtYmVyLTFdPy5baW5kZXhdPz8wOwogIGNvbnN0IHBhcmNlbEZpZWxkcz1BcnJheS5mcm9tKHtsZW5n',
  'dGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8saW5kZXgpPT57CiAgICBjb25zdCBudW1iZXI9aW5kZXgrMSwgcmVjb3JkPXNhdmVkLmdldChudW1iZXIpOwog',
  'ICAgY29uc3QgcXVhbnRpdGllcz1wYXlsb2FkLml0ZW1zLm1hcCgoaXRlbSxpKT0+ewogICAgICBjb25zdCB2YWx1ZT1nZXREZWZhdWx0KG51bWJlcixpKSwg',
  'bGFiZWw9ZXNjKGl0ZW0ubGFiZWwrJ++8iOWFqCcraXRlbS5xdWFudGl0eSsn77yJJyk7CiAgICAgIGlmKCFpc01hbnVhbCYmIXZhbHVlKXJldHVybiAnJzsK',
  'ICAgICAgcmV0dXJuIGlzTWFudWFsPyc8bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InEtJytudW1iZXIrJy0nK2krJyIgdHlwZT0ibnVtYmVyIiBtaW49',
  'IjAiIG1heD0iJytpdGVtLnF1YW50aXR5KyciIHN0ZXA9IjEiIHZhbHVlPSInK3ZhbHVlKyciIHJlcXVpcmVkPjwvbGFiZWw+JwogICAgICAgIDonPGxpPicr',
  'bGFiZWwrJyDDlyAnK3ZhbHVlKyc8L2xpPic7CiAgICB9KS5qb2luKCcnKTsKICAgIGNvbnN0IHN0YXR1cz1yZWNvcmQ/JzxwPueZu+mMsua4iOOBvyDCtyAn',
  'K2VzYyhzdGF0ZXNbcmVjb3JkLnN0YXRlXT8/cmVjb3JkLnN0YXRlKSsnPC9wPic6JzxsYWJlbCBjbGFzcz0iY2hlY2siPjxpbnB1dCB0eXBlPSJjaGVja2Jv',
  'eCIgbmFtZT0icGFyY2VsIiB2YWx1ZT0iJytudW1iZXIrJyIgY2hlY2tlZD7jgZPjga7ojbfnianjgpLnmbvpjLI8L2xhYmVsPic7CiAgICByZXR1cm4gJzxm',
  'aWVsZHNldD48bGVnZW5kPuiNt+eJqSAnK251bWJlcisnIMK3ICcrZXNjKHBheWxvYWQucGFyY2VsR3JvdXBJZCsnOicrbnVtYmVyKSsnPC9sZWdlbmQ+Jytz',
  'dGF0dXMrCiAgICAgIChjaGFuZ2VkPycnOmlzTWFudWFsP3F1YW50aXRpZXM6Jzx1bD4nK3F1YW50aXRpZXMrJzwvdWw+JykrCiAgICAgICghY2hhbmdlZCYm',
  'IXJlY29yZD8nPGxhYmVsPuS7o+ihqOWGmeecnzxzZWxlY3QgbmFtZT0icGhvdG8tJytudW1iZXIrJyI+PC9zZWxlY3Q+PC9sYWJlbD4nOicnKSsnPC9maWVs',
  'ZHNldD4nOwogIH0pLmpvaW4oJycpOwogIGNvbnN0IHJvdXRlRmllbGRzPSc8bGFiZWw+55m66YCB5aC05omAPHNlbGVjdCBuYW1lPSJyb3V0ZS1zdG9yZSIg',
  'cmVxdWlyZWQ+Jytyb3V0ZXMrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPueZuumAgeaWueazlTxzZWxlY3QgbmFtZT0icm91dGUtbWV0aG9kIiByZXF1aXJl',
  'ZD48L3NlbGVjdD48L2xhYmVsPic7CiAgY29uc3Qgc3VibWl0PWNoYW5nZWR8fGV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/Jyc6cm91',
  'dGVGaWVsZHMrJzxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+6YG444KT44Gg6I2354mp44KS55m76Yyy44GZ44KLPC9idXR0b24+JzsK',
  'ICBjb25zdCB3YXJuaW5nPWNoYW5nZWQ/JzxwIGNsYXNzPSJlcnJvciI+QXJ0ZXJ544Gu5piO57Sw44GM5Yid5Zue5L+d5a2Y5pmC44GL44KJ5aSJ44KP44KK',
  '44G+44GX44Gf44CC5pei5a2Y5L6d6aC844Gv5LiK5pu444GN44Gb44Ga44CB5q6L44KK44Gu6I2354mp44Gv55m76Yyy44Gn44GN44G+44Gb44KT44CCPC9w',
  'Pic6Jyc7CiAgY29uc3QgYWxsU2F2ZWQ9IWNoYW5nZWQmJmV4aXN0aW5nLmxlbmd0aD09PXBheWxvYWQucGFyY2VsQ291bnQ/JzxwIHJvbGU9InN0YXR1cyI+',
  '44GZ44G544Gm44Gu6I2354mp44Gv55m76Yyy5riI44G/44Gn44GZ44CCPC9wPic6Jyc7CiAgc2hvdygnQXJ0ZXJ544GL44KJ55m66YCB5L6d6aC844KS55m7',
  '6YyyJywnPHA+5Ye66I2355Wq5Y+3ICcrZXNjKHBheWxvYWQuc291cmNlT3JkZXJJZCkrJyDCtyAnK2VzYyhwYXlsb2FkLnBsYXRmb3JtKSsnPC9wPjxwIGNs',
  'YXNzPSJzdWJ0bGUiPkFydGVyeeOBrueZuumAgeaDheWgse+8micrZXNjKFtwYXlsb2FkLm1ldGhvZCxwYXlsb2FkLnBhdHRlcm5OYW1lXS5maWx0ZXIoQm9v',
  'bGVhbikuam9pbignIMK3ICcpKSsnPC9wPicrd2FybmluZythbGxTYXZlZCsnPGZvcm0+JytwYXJjZWxGaWVsZHMrc3VibWl0Kyc8L2Zvcm0+Jyk7CiAgaWYo',
  'IXN1Ym1pdClyZXR1cm47CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpLCBwbGFjZT1mb3JtLmVsZW1lbnRzWydyb3V0ZS1zdG9y',
  'ZSddLCBtZXRob2Q9Zm9ybS5lbGVtZW50c1sncm91dGUtbWV0aG9kJ107CiAgY29uc3QgcXVhbnRpdGllcz0oKT0+YXNzaWdubWVudD8/QXJyYXkuZnJvbSh7',
  'bGVuZ3RoOnBheWxvYWQucGFyY2VsQ291bnR9LChfLG4pPT5wYXlsb2FkLml0ZW1zLm1hcCgoXyxpKT0+TnVtYmVyKGZvcm0uZWxlbWVudHNbJ3EtJysobisx',
  'KSsnLScraV0udmFsdWUpKSk7CiAgY29uc3QgdXBkYXRlTWV0aG9kcz0oKT0+ewogICAgY29uc3QgY2hvaWNlcz1wcmVmZXJlbmNlcy5yb3V0ZXMuZmlsdGVy',
  'KHJvdXRlPT5yb3V0ZS5zdG9yZT09PXBsYWNlLnZhbHVlKS5tYXAocm91dGU9Pltyb3V0ZS5tZXRob2Qscm91dGUubWV0aG9kXSk7CiAgICBtZXRob2QuaW5u',
  'ZXJIVE1MPW9wdGlvbnMoW1snJywn55m66YCB5pa55rOV44KS6YG45oqeJ10sLi4uY2hvaWNlc10scGxhY2UudmFsdWU9PT1zdWdnZXN0aW9uPy5zdG9yZT9z',
  'dWdnZXN0aW9uPy5tZXRob2Q6JycpOwogICAgaWYoY2hvaWNlcy5sZW5ndGg9PT0xKW1ldGhvZC52YWx1ZT1jaG9pY2VzWzBdWzBdOwogIH07CiAgY29uc3Qg',
  'dXBkYXRlUGhvdG9zPSgpPT57CiAgICBjb25zdCBncmlkPXF1YW50aXRpZXMoKTsKICAgIGdyaWQuZm9yRWFjaCgocm93LGluZGV4KT0+ewogICAgICBjb25z',
  'dCBzZWxlY3Q9Zm9ybS5lbGVtZW50c1sncGhvdG8tJysoaW5kZXgrMSldOwogICAgICBpZighc2VsZWN0KXJldHVybjsKICAgICAgY29uc3QgcGhvdG9zPVsu',
  'Li5uZXcgTWFwKHBheWxvYWQuaXRlbXMuZmxhdE1hcCgoaXRlbSxpKT0+cm93W2ldPjAmJml0ZW0ucGhvdG9Vcmw/W1tpdGVtLnBob3RvVXJsLGl0ZW0ubGFi',
  'ZWxdXTpbXSkpXTsKICAgICAgY29uc3QgY2hvc2VuPXBob3Rvcy5zb21lKChbdXJsXSk9PnVybD09PXNlbGVjdC52YWx1ZSk/c2VsZWN0LnZhbHVlOnBob3Rv',
  'c1swXT8uWzBdPz8nJzsKICAgICAgc2VsZWN0LmlubmVySFRNTD1vcHRpb25zKFtbJycsJ+WGmeecn+OBquOBlyddLC4uLnBob3Rvc10sY2hvc2VuKTsKICAg',
  'IH0pOwogIH07CiAgcGxhY2UuYWRkRXZlbnRMaXN0ZW5lcignY2hhbmdlJyx1cGRhdGVNZXRob2RzKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0',
  'JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5uYW1lPy5zdGFydHNXaXRoKCdxLScpKXVwZGF0ZVBob3RvcygpO30pOwogIHVwZGF0ZU1ldGhvZHMoKTt1cGRh',
  'dGVQaG90b3MoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGN1cnJlbnQ9PnsKICAgIGNvbnN0IG51bWJlcnM9Wy4uLm5ldyBGb3JtRGF0YShjdXJyZW50KS5nZXRB',
  'bGwoJ3BhcmNlbCcpXS5tYXAoTnVtYmVyKTsKICAgIGNvbnN0IHBob3Rvcz1BcnJheS5mcm9tKHtsZW5ndGg6cGF5bG9hZC5wYXJjZWxDb3VudH0sKF8sbik9',
  'PmZvcm0uZWxlbWVudHNbJ3Bob3RvLScrKG4rMSldPy52YWx1ZT8/JycpOwogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCByZXN1',
  'bHQ9YXdhaXQgY2FsbCgnYXJ0ZXJ5U2F2ZScsZnJhZ21lbnQse251bWJlcnMsYXNzaWdubWVudDpxdWFudGl0aWVzKCksc3RvcmU6cGxhY2UudmFsdWUsbWV0',
  'aG9kOm1ldGhvZC52YWx1ZSxwaG90b3N9KTsKICAgICAgY29uc3QgY2hhbmdlZElkcz1uZXcgU2V0KHJlc3VsdC5jcmVhdGVkLm1hcChpdGVtPT5pdGVtLmlk',
  'KSk7CiAgICAgIGl0ZW1zPVsuLi5yZXN1bHQuY3JlYXRlZCwuLi5pdGVtcy5maWx0ZXIoaXRlbT0+IWNoYW5nZWRJZHMuaGFzKGl0ZW0uaWQpKV0uc29ydCgo',
  'YSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgICAgIGZpbHRlcj0nYWxsJztzdG9yZUZpbHRlcj0nJztxdWVyeT0nJztsaW1pdD0yNDsKICAgICAgZGlk',
  'U2F2ZShyZXN1bHQuY3JlYXRlZC5sZW5ndGg/J0FydGVyeeOBrueZuumAgeS+nemgvOOCkicrcmVzdWx0LmNyZWF0ZWQubGVuZ3RoKyfku7bnmbvpjLLjgZfj',
  'gb7jgZfjgZ8nOifpgbjjgpPjgaDojbfnianjga/nmbvpjLLmuIjjgb/jgafjgZknKTsKICAgICAgY29uc3QgYWZ0ZXI9YXdhaXQgY2FsbCgnYXJ0ZXJ5RHJh',
  'ZnQnLGZyYWdtZW50KTsKICAgICAgaWYoYWZ0ZXIuZXhpc3RpbmcubGVuZ3RoPT09YWZ0ZXIucGF5bG9hZC5wYXJjZWxDb3VudCl7cGVuZGluZ0ltcG9ydD1u',
  'dWxsO2dvb2dsZS5zY3JpcHQuaGlzdG9yeS5yZXBsYWNlKHt9LCB7fSwgJycpO30KICAgICAgcmVuZGVyQXJ0ZXJ5SW1wb3J0KGZyYWdtZW50LGFmdGVyKTsK',
  'ICAgIH0pOwogIH0pOwp9CmZ1bmN0aW9uIG9wZW5JbXBvcnQoKXsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9sZSE9PSdhZG1pbid8fCFwZW5kaW5nSW1w',
  'b3J0fHxkaWFsb2cub3BlbilyZXR1cm47CiAgaWYocGVuZGluZ0ltcG9ydC5zb3VyY2U9PT0nYXJ0ZXJ5Jyl7b3BlbkFydGVyeUltcG9ydChwZW5kaW5nSW1w',
  'b3J0LmZyYWdtZW50KTtyZXR1cm47fQogIHRyeXtlZGl0KG51bGwscGVuZGluZ0ltcG9ydCk7fWNhdGNoKGVycm9yKXtmbGFzaChlcnJvci5tZXNzYWdlKTt9',
  'Cn0KZ29vZ2xlLnNjcmlwdC51cmwuZ2V0TG9jYXRpb24obG9jYXRpb249PnsKICBjb25zdCB2YWx1ZT1sb2NhdGlvbi5oYXNoOwogIGlmKHZhbHVlPy5zdGFy',
  'dHNXaXRoKCdhcnRlcnk9JykpewogICAgY29uc3QgZnJhZ21lbnQ9dmFsdWUuc2xpY2UoJ2FydGVyeT0nLmxlbmd0aCk7CiAgICBpZihmcmFnbWVudC5sZW5n',
  'dGg+MTgwMDApe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgYzplbfjgZnjgY7jgb7jgZnjgIInKTtyZXR1cm47fQogICAgdHJ5ewogICAgICBjb25zdCBkYXRh',
  'PUpTT04ucGFyc2UoZGVjb2RlVVJJQ29tcG9uZW50KGZyYWdtZW50KSk7CiAgICAgIGlmKCFkYXRhfHxkYXRhLnNvdXJjZSE9PSdhcnRlcnknfHxkYXRhLnZl',
  'cnNpb24hPT0xfHwhQXJyYXkuaXNBcnJheShkYXRhLml0ZW1zKSl0aHJvdyBFcnJvcignaW52YWxpZCcpOwogICAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2U6',
  'J2FydGVyeScsZnJhZ21lbnR9OwogICAgICBvcGVuSW1wb3J0KCk7CiAgICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCdBcnRlcnnpgKPmkLpVUkzjgpLoqq3jgb/o',
  'vrzjgoHjgb7jgZvjgpPjgafjgZfjgZ/jgIInKTt9CiAgICByZXR1cm47CiAgfQogIGlmKCF2YWx1ZT8uc3RhcnRzV2l0aCgnaW5zdHJ1bWVudD0nKXx8dmFs',
  'dWUubGVuZ3RoPjgwMDApcmV0dXJuOwogIHRyeXsKICAgIGNvbnN0IGRhdGE9SlNPTi5wYXJzZShkZWNvZGVVUklDb21wb25lbnQodmFsdWUuc2xpY2UoJ2lu',
  'c3RydW1lbnQ9Jy5sZW5ndGgpKSk7CiAgICBpZighZGF0YXx8dHlwZW9mIGRhdGEuc291cmNlT3JkZXJJZCE9PSdzdHJpbmcnfHx0eXBlb2YgZGF0YS5jb2Rl',
  'IT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLm5hbWUhPT0nc3RyaW5nJyl0aHJvdyBFcnJvcign55m66YCB5L6d6aC844Gu5b2i5byP44GM54Sh5Yq544Gn44GZ',
  '44CCJyk7CiAgICBwZW5kaW5nSW1wb3J0PXtzb3VyY2VPcmRlcklkOmRhdGEuc291cmNlT3JkZXJJZCxjb2RlOmRhdGEuY29kZSxuYW1lOmRhdGEubmFtZSxw',
  'bGF0Zm9ybTpkYXRhLnBsYXRmb3JtLG1ldGhvZDpkYXRhLm1ldGhvZCxwaG90b1VybDpzYWZlVXJsKGRhdGEucGhvdG9VcmwpfTsKICAgIG9wZW5JbXBvcnQo',
  'KTsKICB9Y2F0Y2goZXJyb3Ipe2ZsYXNoKCfmpb3lmajnrqHnkIbjgYvjgonjga7nmbrpgIHkvp3poLzjgpLoqq3jgb/ovrzjgoHjgb7jgZvjgpPjgafjgZfj',
  'gZ/jgIInKTt9Cn0pOwpjb25zdCBzYXZlZEtleT1zZXNzaW9uU3RvcmFnZS5nZXRJdGVtKCdzaGlwcGluZy1wcm9kdWN0aW9uLWtleScpOwppZihzYXZlZEtl',
  'eSlhd2FpdCBzaWduSW4oc2F2ZWRLZXkpOwpzZXRJbnRlcnZhbCgoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30sMTUwMDApOwpkb2N1bWVudC5h',
  'ZGRFdmVudExpc3RlbmVyKCd2aXNpYmlsaXR5Y2hhbmdlJywoKT0+e2lmKCFkb2N1bWVudC5oaWRkZW4pc3luYygpO30pOwo8L3NjcmlwdD48L2JvZHk+PC9o',
  'dG1sPgo='
].join('');
