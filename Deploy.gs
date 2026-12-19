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
      item={id,code:text_(input.code,100,true),name:text_(input.name,100,true),platform:text_(input.platform,100,true),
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
  'dGU7Ym9yZGVyLXJhZGl1czo5cHg7Zm9udC13ZWlnaHQ6NzAwO3RleHQtZGVjb3JhdGlvbjpub25lfTwvc3R5bGU+PC9oZWFkPgo8Ym9keT48aGVhZGVyPjxk',
  'aXYgY2xhc3M9ImJhciI+PHN0cm9uZyBjbGFzcz0iYnJhbmQiPueZuumAgeeuoeeQhjwvc3Ryb25nPjxuYXYgaGlkZGVuIGFyaWEtbGFiZWw9IueUu+mdouWI',
  'h+OCiuabv+OBiCI+PGJ1dHRvbiBpZD0iYWRtaW4iPueuoeeQhuiAhTwvYnV0dG9uPjxidXR0b24gaWQ9InNldHRpbmdzIj7oqK3lrpo8L2J1dHRvbj48L25h',
  'dj48L2Rpdj48L2hlYWRlcj4KPG1haW4+PGZvcm0gaWQ9ImxvZ2luIiBjbGFzcz0iY2FyZCI+PGgxPueZuumAgeeuoeeQhuOBq+ODreOCsOOCpOODszwvaDE+',
  'PGxhYmVsPuWQiOiogOiRiTxpbnB1dCBuYW1lPSJrZXkiIHR5cGU9InBhc3N3b3JkIiBhdXRvY29tcGxldGU9ImN1cnJlbnQtcGFzc3dvcmQiIHJlcXVpcmVk',
  'IG1heGxlbmd0aD0iNjQiPjwvbGFiZWw+PGJ1dHRvbiB0eXBlPSJzdWJtaXQiIGNsYXNzPSJwcmltYXJ5Ij7jg63jgrDjgqTjg7M8L2J1dHRvbj48cCByb2xl',
  'PSJhbGVydCIgY2xhc3M9ImVycm9yIj48L3A+PC9mb3JtPgo8c2VjdGlvbiBpZD0ic2hlbGwiIGhpZGRlbj48ZGl2IGNsYXNzPSJ0b29sYmFyIj48c3Ryb25n',
  'IGlkPSJhY3RvciI+PC9zdHJvbmc+PGJ1dHRvbiBpZD0ic3luYyI+5pyA5paw44Gr44GZ44KLPC9idXR0b24+PGJ1dHRvbiBpZD0ibG9nb3V0Ij7jg63jgrDj',
  'gqLjgqbjg4g8L2J1dHRvbj48c3BhbiBpZD0ic3luYy1zdGF0dXMiIGNsYXNzPSJzdWJ0bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3NwYW4+PC9kaXY+PGRp',
  'diBpZD0iYXBwIj48L2Rpdj48L3NlY3Rpb24+PC9tYWluPgo8ZGl2IGlkPSJzdGF0dXMiIHJvbGU9InN0YXR1cyI+PC9kaXY+PGRpYWxvZyBpZD0iZGlhbG9n',
  'IiBhcmlhLWxhYmVsbGVkYnk9ImRpYWxvZy10aXRsZSI+PC9kaWFsb2c+CjxzY3JpcHQgdHlwZT0ibW9kdWxlIj5jb25zdCBzdG9yZXMgPSBbJ+OCu+ODluOD',
  's+OCpOODrOODluODsycsJ+ODleOCoeODn+ODquODvOODnuODvOODiCcsJ+ODreODvOOCveODsycsJ+ODneOCueODiOaKleWHvSddOwpjb25zdCBwbGF0Zm9y',
  'bXMgPSBbJ+ODoeODq+OCq+ODqicsJ+ODoeODq+OCq+ODqlNob3BzJywn44Ok44OV44Kq44KvJywn44Gd44Gu5LuWJ107CmNvbnN0IHN0YXRlcyA9IHt3YWl0',
  'aW5nOifmorHljIXlvoXjgaEnLHBhY2tlZDon5qKx5YyF5riI44G/Jyxkb25lOifnmbrpgIHmuIjjgb8nLG5vdGlmaWVkOifjg5Xjg6rjg57jgrXjgqTjg4jn',
  'mbrpgIHpgJrnn6XmuIjjgb8nLGNhbmNlbGxlZDon44Kt44Oj44Oz44K744OrJ307CmNvbnN0IHN0YXR1c2VzID0gWyd3YWl0aW5nJywncGFja2VkJywnZG9u',
  'ZScsJ25vdGlmaWVkJ107CmNvbnN0IGlzU2hpcHBlZCA9IGl0ZW0gPT4gWydkb25lJywnbm90aWZpZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKY29uc3Qg',
  'aXNPcGVuID0gaXRlbSA9PiBbJ3dhaXRpbmcnLCdwYWNrZWQnXS5pbmNsdWRlcyhpdGVtLnN0YXRlKTsKCgpjb25zdCBhcHAgPSBkb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCcjYXBwJyk7CmNvbnN0IGRpYWxvZyA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2cnKTsKY29uc3Qgbm90aWNlID0gZG9jdW1lbnQu',
  'cXVlcnlTZWxlY3RvcignI3N0YXR1cycpOwpjb25zdCByb2xlcyA9IFsnYWRtaW4nLCdzZXR0aW5ncyddOwpjb25zdCBkYXRlID0gbmV3IEludGwuRGF0ZVRp',
  'bWVGb3JtYXQoJ2phLUpQJyx7ZGF0ZVN0eWxlOidzaG9ydCcsdGltZVN0eWxlOidzaG9ydCd9KTsKbGV0IHBlbmRpbmdJbXBvcnQ9bnVsbDsKbGV0IGl0ZW1z',
  'PVtdLCByb2xlPSd3b3JrZXInLCBhY2NvdW50PW51bGwsIGtleT0nJywgc2V0dGluZ3NWZXJzaW9uPTAsIHJlZnJlc2hJblByb2dyZXNzPWZhbHNlLCB3cml0',
  'ZVNlcXVlbmNlPTA7CmxldCBmaWx0ZXIgPSByb2xlID09PSAnYWRtaW4nID8gJ2FsbCcgOiAnb3BlbicsIHN0b3JlRmlsdGVyID0gJycsIHF1ZXJ5ID0gJycs',
  'IGxpbWl0ID0gMjQ7CmxldCBzYXZpbmcgPSBmYWxzZSwgbm90aWNlVGltZXI7CmNvbnN0IGVzYyA9IHZhbHVlID0+IFN0cmluZyh2YWx1ZSA/PyAnJykucmVw',
  'bGFjZSgvWyY8PiInXS9nLCBjID0+ICh7JyYnOicmYW1wOycsJzwnOicmbHQ7JywnPic6JyZndDsnLCciJzonJnF1b3Q7JywiJyI6JyYjMzk7J31bY10pKTsK',
  'Y29uc3QgYnRuID0gKGFjdGlvbixsYWJlbCxzdHlsZT0nJykgPT4gYDxidXR0b24gdHlwZT0iYnV0dG9uIiBkYXRhLWFjdGlvbj0iJHthY3Rpb259IiBjbGFz',
  'cz0iJHtzdHlsZX0iPiR7bGFiZWx9PC9idXR0b24+YDsKY29uc3Qgb3B0aW9ucyA9ICh2YWx1ZXMsY3VycmVudCkgPT4gdmFsdWVzLm1hcCgoW3ZhbHVlLGxh',
  'YmVsXSkgPT4gYDxvcHRpb24gdmFsdWU9IiR7ZXNjKHZhbHVlKX0iICR7dmFsdWU9PT1jdXJyZW50PydzZWxlY3RlZCc6Jyd9PiR7ZXNjKGxhYmVsKX08L29w',
  'dGlvbj5gKS5qb2luKCcnKTsKY29uc3Qgbm9ybWFsaXplID0gdmFsdWUgPT4gdmFsdWUubm9ybWFsaXplKCdORktDJykudG9Mb3dlckNhc2UoKTsKY29uc3Qg',
  'bmVlZHNRciA9IGl0ZW0gPT4gaXNPcGVuKGl0ZW0pICYmIGl0ZW0uZmxvdy5xckJ5ICE9PSAnbm9uZScgJiYgIWl0ZW0ucXI7CmNvbnN0IGZpbHRlcnMgPSB7',
  'CiAgYWxsOlsn44GZ44G544GmJywgKCkgPT4gdHJ1ZV0sb3BlbjpbJ+acqueZuumAgeOBmeOBueOBpicsaXNPcGVuXSwKICB3YWl0aW5nOltzdGF0ZXMud2Fp',
  'dGluZyxpPT5pLnN0YXRlPT09J3dhaXRpbmcnXSxwYWNrZWQ6W3N0YXRlcy5wYWNrZWQsaT0+aS5zdGF0ZT09PSdwYWNrZWQnXSwKICBkb25lOltzdGF0ZXMu',
  'ZG9uZSxpPT5pLnN0YXRlPT09J2RvbmUnXSxub3RpZmllZDpbc3RhdGVzLm5vdGlmaWVkLGk9Pmkuc3RhdGU9PT0nbm90aWZpZWQnXSwKICBxcjpbJ1FS44Kz',
  '44O844OJ5pyq55m76YyyJyxuZWVkc1FyXSwKICBub3RpZmljYXRpb246WyfnmbrpgIHpgJrnn6XmnKrlh6bnkIYnLGk9Pmkuc3RhdGU9PT0nZG9uZSddLGNh',
  'bmNlbGxlZDpbc3RhdGVzLmNhbmNlbGxlZCxpPT5pLnN0YXRlPT09J2NhbmNlbGxlZCddCn07CmNvbnN0IHBvc3QgPSBpdGVtID0+IGl0ZW0uc3RvcmUgPT09',
  'ICfjg53jgrnjg4jmipXlh70nOwpjb25zdCBzYWZlVXJsID0gdmFsdWUgPT4gewogIHRyeSB7Y29uc3QgdXJsPW5ldyBVUkwodmFsdWUpO3JldHVybiBbJ2h0',
  'dHA6JywnaHR0cHM6J10uaW5jbHVkZXModXJsLnByb3RvY29sKT91cmwuaHJlZjonJzt9CiAgY2F0Y2h7cmV0dXJuICcnO30KfTsKY29uc3QgYmFkZ2VzID0g',
  'aXRlbSA9PiAnPHNwYW4gY2xhc3M9ImJhZGdlIj4nKyhpdGVtLnFyPydRUueZu+mMsua4iOOBvyc6aXRlbS5mbG93LnFyQnk9PT0nbm9uZSc/J1FS5LiN6KaB',
  'JzonUVLmnKrnmbvpjLIgwrcgJytxclJvbGVzW2l0ZW0uZmxvdy5xckJ5XSkrJzwvc3Bhbj4nOwpjb25zdCBkZWZhdWx0cyA9ICgpID0+ICh7cGxhY2VzOlsu',
  'Li5zdG9yZXNdLG1ldGhvZHM6WyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnLCfjgobjgYbjg5Hj',
  'g4Pjgq8nLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10sbG9nOltdfSk7CmNvbnN0IHFy',
  'Um9sZXM9e2FkbWluOifnrqHnkIbogIUnLHdvcmtlcjon55m66YCB5ouF5b2T6ICFJyxub25lOifnmbvpjLLkuI3opoEnfTsKY29uc3QgZGVmYXVsdEZsb3c9',
  'c3RvcmU9PnN0b3JlPT09J+ODneOCueODiOaKleWHvSc/e3FyQnk6J3dvcmtlcicscGFjazpmYWxzZX06e3FyQnk6J2FkbWluJyxwYWNrOnRydWV9Owpjb25z',
  'dCB3aXRoRmxvdz1pdGVtPT4oey4uLml0ZW0sZmxvdzppdGVtLmZsb3c/P3suLi5kZWZhdWx0RmxvdyhpdGVtLnN0b3JlKSwuLi4oaXRlbS5xclJlcXVpcmVk',
  'PT09ZmFsc2UmJiFwb3N0KGl0ZW0pP3txckJ5Oidub25lJ306e30pfX0pOwpjb25zdCBmbG93TGFiZWw9Zmxvdz0+Zmxvdy5wYWNrPyfmorHljIXmuIjjgb/j',
  'gpLntYznlLEnOifnm7TmjqXnmbrpgIHmuIjjgb8nOwpjb25zdCBkZWZhdWx0Um91dGVzPSgpPT5bCiAgWyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pj',
  'g5Hjgq/jg4gnXSxbJ+WuheaApeS+vycsJ+WuheaApeS+v+OCs+ODs+ODkeOCr+ODiCcsJ+OChuOBhuODkeOCseODg+ODiCddLFsn44KG44GG44OR44Kx44OD',
  '44OIJywn44KG44GG44OR44OD44KvJ10sWyfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4jjg53jgrnjg4htaW5pJ10K',
  'XS5mbGF0TWFwKChtZXRob2RzLGluZGV4KT0+bWV0aG9kcy5tYXAobWV0aG9kPT4oe3N0b3JlOnN0b3Jlc1tpbmRleF0sbWV0aG9kLC4uLmRlZmF1bHRGbG93',
  'KHN0b3Jlc1tpbmRleF0pfSkpKTsKbGV0IHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0Um91dGVzKCl9OwpmdW5jdGlvbiBjYXJk',
  'KGl0ZW0pewogIGNvbnN0IGFjdGlvbnMgPSBbXTsKICBpZihpdGVtLmZsb3cucXJCeT09PXJvbGUmJiFbJ25vdGlmaWVkJywnY2FuY2VsbGVkJ10uaW5jbHVk',
  'ZXMoaXRlbS5zdGF0ZSkpYWN0aW9ucy5wdXNoKGJ0bigndXBsb2FkJyxpdGVtLnFyPydRUuOCkuW3ruOBl+abv+OBiCc6J1FS44KS55m76YyyJykpOwogIGlm',
  'KChyb2xlPT09J2FkbWluJyYmaXNPcGVuKGl0ZW0pKXx8KHJvbGU9PT0nd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdkb25lJykpIGFjdGlvbnMucHVzaChidG4o',
  'J2xpbmUnLCdMSU5F44Gn5YWx5pyJJykpOwogIGlmKGl0ZW0ucXIpIGFjdGlvbnMucHVzaChidG4oJ3FyJywnUVLjgrPjg7zjg4nooajnpLonLHJvbGU9PT0n',
  'd29ya2VyJyYmaXRlbS5zdGF0ZT09PSdwYWNrZWQnPydwcmltYXJ5JzonJykpOwogIGlmKHJvbGU9PT0nd29ya2VyJyl7CiAgICBpZihpdGVtLnN0YXRlPT09',
  'J3dhaXRpbmcnJiZpdGVtLmZsb3cucGFjaykgYWN0aW9ucy5wdXNoKGJ0bigncGFjaycsJ+aiseWMheWujOS6hicsJ3ByaW1hcnknKSk7CiAgICBpZihpdGVt',
  'LnN0YXRlPT09J3BhY2tlZCd8fCghaXRlbS5mbG93LnBhY2smJmlzT3BlbihpdGVtKSkpIGFjdGlvbnMucHVzaChuZWVkc1FyKGl0ZW0pID8gJzxidXR0b24g',
  'ZGlzYWJsZWQ+55m66YCB5a6M5LqG77yIUVLmnKrnmbvpjLLvvIk8L2J1dHRvbj4nIDogYnRuKCdzaGlwJywn55m66YCB5a6M5LqGJyxpdGVtLnFyPycnOidw',
  'cmltYXJ5JykpOwogIH1lbHNlIGlmKGl0ZW0uc3RhdGUhPT0nY2FuY2VsbGVkJyl7CiAgICBhY3Rpb25zLnB1c2goYnRuKCdlZGl0Jywn57eo6ZuGJykpOwog',
  'ICAgaWYoaXRlbS5zdGF0ZT09PSdkb25lJykgYWN0aW9ucy5wdXNoKGJ0bignbm90aWZ5Jywn55m66YCB6YCa55+l5riI44G/44Gr44GZ44KLJywncHJpbWFy',
  'eScpKTsKICAgIGlmKGl0ZW0uc3RhdGUhPT0nd2FpdGluZycpIGFjdGlvbnMucHVzaChidG4oJ3VuZG8nLCfnirbmhYvjgpLmiLvjgZknKSk7CiAgICBpZihp',
  'c09wZW4oaXRlbSkpIGFjdGlvbnMucHVzaChidG4oJ2NhbmNlbCcsJ+OCreODo+ODs+OCu+ODqycsJ2RhbmdlcicpKTsKICB9CiAgcmV0dXJuIGA8YXJ0aWNs',
  'ZSBjbGFzcz0iY2FyZCIgZGF0YS1pZD0iJHtpdGVtLmlkfSI+PGRpdiBjbGFzcz0ibGluZSI+PHNwYW4gY2xhc3M9ImJhZGdlICR7aXRlbS5zdGF0ZX0iPiR7',
  'c3RhdGVzW2l0ZW0uc3RhdGVdfTwvc3Bhbj48c3BhbiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLmNvZGUpfTwvc3Bhbj48L2Rpdj4KICA8aDI+JHtlc2Mo',
  'aXRlbS5uYW1lKX08L2gyPiR7c2FmZVVybChpdGVtLnBob3RvVXJsKT9gPHAgY2xhc3M9InBob3RvIj48YSBocmVmPSIke2VzYyhzYWZlVXJsKGl0ZW0ucGhv',
  'dG9VcmwpKX0iIHRhcmdldD0iX2JsYW5rIiByZWw9Im5vb3BlbmVyIG5vcmVmZXJyZXIiPiR7ZXNjKHNhZmVVcmwoaXRlbS5waG90b1VybCkpfTwvYT48L3A+',
  'YDoiIn08ZGl2PiR7ZXNjKGl0ZW0uc3RvcmUpfSDCtyAke2VzYyhpdGVtLm1ldGhvZCl9PC9kaXY+PGRpdiBjbGFzcz0ic3VidGxlIj4ke2VzYyhpdGVtLnBs',
  'YXRmb3JtKX0ke2l0ZW0ubG9jYXRpb24gPyBgIMK3IOS/neeuoeWgtOaJgCAke2VzYyhpdGVtLmxvY2F0aW9uKX1gIDogJyd9PC9kaXY+CiAgJHtpdGVtLmlu',
  'c3RydWN0aW9ucyA/IGA8cCBjbGFzcz0iaW5zdHJ1Y3Rpb25zIj4ke2VzYyhpdGVtLmluc3RydWN0aW9ucyl9PC9wPmAgOiAnJ308ZGl2IGNsYXNzPSJiYWRn',
  'ZXMiPiR7YmFkZ2VzKGl0ZW0pfTwvZGl2PjxkaXYgY2xhc3M9ImFjdGlvbnMiPiR7YWN0aW9ucy5qb2luKCcnKX08L2Rpdj48L2FydGljbGU+YDsKfQpmdW5j',
  'dGlvbiB2aXNpYmxlSXRlbXMoKXtyZXR1cm4gaXRlbXMuZmlsdGVyKGl0ZW09PnJvbGU9PT0nYWRtaW4nfHxpdGVtLnN0YXRlIT09J2NhbmNlbGxlZCcpO30K',
  'ZnVuY3Rpb24gcmVuZGVyKCl7CiAgZm9yKGNvbnN0IG5hbWUgb2Ygcm9sZXMpewogICAgY29uc3QgdGFiPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMnK25h',
  'bWUpOwogICAgdGFiLmhpZGRlbj1hY2NvdW50IT09J2FkbWluJzsKICAgIHRhYi5zZXRBdHRyaWJ1dGUoJ2FyaWEtcHJlc3NlZCcsU3RyaW5nKHJvbGU9PT1u',
  'YW1lKSk7CiAgfQogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNhY3RvcicpLnRleHRDb250ZW50PWFjY291bnQ9PT0nYWRtaW4nPyfnrqHnkIbogIUnOifn',
  'mbrpgIHmi4XlvZPogIUnOwogIGlmKHJvbGU9PT0nc2V0dGluZ3MnKXtyZW5kZXJTZXR0aW5ncygpO3JldHVybjt9CiAgY29uc3QgY291bnRlcktleXMgPSBy',
  'b2xlPT09J2FkbWluJz9bJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJywncXInLCdub3RpZmljYXRpb24nXTpbJ3dhaXRpbmcnLCdwYWNrZWQnLCdkb25lJ107',
  'CiAgY29uc3QgZmlsdGVyS2V5cyA9IHJvbGU9PT0nYWRtaW4nP1snYWxsJywnb3BlbicsLi4uY291bnRlcktleXMsJ25vdGlmaWVkJywnY2FuY2VsbGVkJ106',
  'WydvcGVuJywuLi5jb3VudGVyS2V5c107CiAgYXBwLmlubmVySFRNTCA9IGA8ZGl2IGNsYXNzPSJoZWFkaW5nIj48aDE+JHtyb2xlPT09J2FkbWluJz8n55m6',
  '6YCB566h55CGJzon55m66YCB44GZ44KL5ZWG5ZOBJ308L2gxPiR7cm9sZT09PSdhZG1pbic/YnRuKCdhZGQnLCfvvIsg55m66YCB5L6d6aC844KS6L+95Yqg',
  'JywncHJpbWFyeScpOicnfTwvZGl2PgogIDxkaXYgY2xhc3M9InN0YXRzIj4ke2NvdW50ZXJLZXlzLm1hcChrZXk9PmA8YnV0dG9uIGRhdGEtYWN0aW9uPSJz',
  'dGF0IiBkYXRhLWZpbHRlcj0iJHtrZXl9IiBhcmlhLXByZXNzZWQ9IiR7ZmlsdGVyPT09a2V5fSI+JHtmaWx0ZXJzW2tleV1bMF19PHN0cm9uZz4ke3Zpc2li',
  'bGVJdGVtcygpLmZpbHRlcihmaWx0ZXJzW2tleV1bMV0pLmxlbmd0aH3ku7Y8L3N0cm9uZz48L2J1dHRvbj5gKS5qb2luKCcnKX08L2Rpdj4KICA8ZGl2IGNs',
  'YXNzPSJwbGFjZXMiIHJvbGU9Imdyb3VwIiBhcmlhLWxhYmVsPSLnmbrpgIHlhYgiPiR7W1snJywn5YWo55m66YCB5YWIJ10sLi4uWy4uLm5ldyBTZXQoWy4u',
  'LnByZWZlcmVuY2VzLnBsYWNlcywuLi5pdGVtcy5tYXAoaT0+aS5zdG9yZSldKV0ubWFwKHY9Plt2LHZdKV0ubWFwKChbdmFsdWUsbGFiZWxdKT0+JzxidXR0',
  'b24gZGF0YS1hY3Rpb249InBsYWNlIiBkYXRhLXBsYWNlPSInK2VzYyh2YWx1ZSkrJyIgYXJpYS1wcmVzc2VkPSInKyhzdG9yZUZpbHRlcj09PXZhbHVlKSsn',
  'Ij4nK2VzYyhsYWJlbCkrJzwvYnV0dG9uPicpLmpvaW4oJycpfTwvZGl2PgogIDxkaXYgY2xhc3M9ImZpbHRlcnMiPjxpbnB1dCBpZD0ic2VhcmNoIiB0eXBl',
  'PSJzZWFyY2giIGFyaWEtbGFiZWw9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiBwbGFjZWhvbGRlcj0i5ZWG5ZOB5ZCN44O75ZWG5ZOBSUTjgafm',
  'pJzntKIiIHZhbHVlPSIke2VzYyhxdWVyeSl9Ij48c2VsZWN0IGlkPSJzdGF0ZSIgYXJpYS1sYWJlbD0i55m66YCB54q25rOBIj4ke29wdGlvbnMoZmlsdGVy',
  'S2V5cy5tYXAoa2V5PT5ba2V5LGZpbHRlcnNba2V5XVswXV0pLGZpbHRlcil9PC9zZWxlY3Q+PC9kaXY+CiAgPHAgaWQ9InJlc3VsdHMiIGNsYXNzPSJzdWJ0',
  'bGUiIGFyaWEtbGl2ZT0icG9saXRlIj48L3A+PGRpdiBpZD0iY2FyZHMiIGNsYXNzPSJjYXJkcyI+PC9kaXY+PGRpdiBpZD0ibW9yZSIgY2xhc3M9InRvb2xz',
  'Ij48L2Rpdj4KYDsKICByZW5kZXJDYXJkcygpOwp9CmZ1bmN0aW9uIHJlbmRlclNldHRpbmdzKCl7CiAgY29uc3QgbmFtZXM9KGtleSxsYWJlbCk9Pic8c2Vj',
  'dGlvbiBjbGFzcz0iY2FyZCI+PGgyPicrbGFiZWwrJzwvaDI+PHVsIGNsYXNzPSJjYXRhbG9nIj4nK3ByZWZlcmVuY2VzW2tleV0ubWFwKCh2YWx1ZSxpKT0+',
  'JzxsaT48c3Bhbj4nK2VzYyh2YWx1ZSkrJzwvc3Bhbj4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxl',
  'dGUnLGtleSxpLCfliYrpmaQnKSsnPC9saT4nKS5qb2luKCcnKSsnPC91bD4nK3NldHRpbmdCdXR0b24oJ2VkaXQnLGtleSwtMSwn6L+95YqgJykrJzwvc2Vj',
  'dGlvbj4nOwogIGNvbnN0IHJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKChyLGkpPT4nPGxpPjxzcGFuPjxzdHJvbmc+Jytlc2Moci5zdG9yZSkrJyDC',
  'tyAnK2VzYyhyLm1ldGhvZCkrJzwvc3Ryb25nPjxicj5RUu+8micrcXJSb2xlc1tyLnFyQnldKycg77yPICcrZmxvd0xhYmVsKHIpKyc8L3NwYW4+JytzZXR0',
  'aW5nQnV0dG9uKCdlZGl0Jywncm91dGVzJyxpLCflpInmm7QnKStzZXR0aW5nQnV0dG9uKCdkZWxldGUnLCdyb3V0ZXMnLGksJ+WJiumZpCcpKyc8L2xpPicp',
  'LmpvaW4oJycpOwogIGNvbnN0IGxvZ3M9cHJlZmVyZW5jZXMubG9nLm1hcChlPT4nPGRpdiBjbGFzcz0iZW50cnkiPicrZXNjKGRhdGUuZm9ybWF0KGUuYXQp',
  'KSsnIMK3ICcrZXNjKGUudGV4dCkrJzwvZGl2PicpLmpvaW4oJycpOwogIGFwcC5pbm5lckhUTUw9JzxoMT7oqK3lrpo8L2gxPjxkaXYgY2xhc3M9ImNhcmRz',
  'Ij4nK25hbWVzKCdwbGFjZXMnLCfnmbrpgIHloLTmiYAnKStuYW1lcygnbWV0aG9kcycsJ+eZuumAgeaWueazlScpKyc8L2Rpdj48c2VjdGlvbiBjbGFzcz0i',
  'Y2FyZCBzZXR0aW5ncy1yb3V0ZXMiPjxoMj7nmbrpgIHjg6vjg7zjg6s8L2gyPjxwPueZuumAgeWgtOaJgOODu+aWueazleOBlOOBqOOBq1FS55m76Yyy5ouF',
  '5b2T44Go6YCy44G/5pa544KS6Kit5a6a44GX44G+44GZ44CCPC9wPjx1bCBjbGFzcz0iY2F0YWxvZyI+Jytyb3V0ZXMrJzwvdWw+JytzZXR0aW5nQnV0dG9u',
  'KCdlZGl0Jywncm91dGVzJywtMSwn55m66YCB44Or44O844Or44KS6L+95YqgJykrJzwvc2VjdGlvbj48ZGV0YWlscyBjbGFzcz0iY2FyZCBzZXR0aW5ncy1y',
  'b3V0ZXMiPjxzdW1tYXJ5PuaTjeS9nOODreOCsO+8iCcrcHJlZmVyZW5jZXMubG9nLmxlbmd0aCsn5Lu277yJPC9zdW1tYXJ5PicrKGxvZ3N8fCc8cD7mk43k',
  'vZzjg63jgrDjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+JykrJzwvZGV0YWlscz4nOwp9CmZ1bmN0aW9uIHNldHRpbmdCdXR0b24oYWN0aW9uLGtleSxpbmRl',
  'eCxsYWJlbCl7CiAgcmV0dXJuICc8YnV0dG9uIGRhdGEtYWN0aW9uPSJzZXR0aW5ncy0nK2FjdGlvbisnIiBkYXRhLWtleT0iJytrZXkrJyIgZGF0YS1pbmRl',
  'eD0iJytpbmRleCsnIj4nK2xhYmVsKyc8L2J1dHRvbj4nOwp9CmZ1bmN0aW9uIHVwZGF0ZVNldHRpbmcoYnV0dG9uKXsKICBjb25zdCB7a2V5LGFjdGlvbn09',
  'YnV0dG9uLmRhdGFzZXQ7CiAgY29uc3QgaW5kZXg9TnVtYmVyKGJ1dHRvbi5kYXRhc2V0LmluZGV4KSwgbGlzdD1wcmVmZXJlbmNlc1trZXldLCBlbnRyeT1s',
  'aXN0W2luZGV4XTsKICBjb25zdCBsYWJlbD17cGxhY2VzOifnmbrpgIHloLTmiYAnLG1ldGhvZHM6J+eZuumAgeaWueazlScscm91dGVzOifnmbrpgIHjg6vj',
  'g7zjg6snfVtrZXldOwogIGNvbnN0IGZpZWxkPWtleT09PSdwbGFjZXMnPydzdG9yZSc6J21ldGhvZCc7CiAgY29uc3QgcGVyc2lzdD0oY2hhbmdlcyx0ZXh0',
  'KT0+Y29tbWl0KGl0ZW1zLHRleHQsdHJ1ZSx0ZXh0LHsuLi5wcmVmZXJlbmNlcywuLi5jaGFuZ2VzfSk7CiAgaWYoYWN0aW9uPT09J3NldHRpbmdzLWRlbGV0',
  'ZScpewogICAgY29uc3QgdGl0bGU9a2V5PT09J3JvdXRlcyc/ZW50cnkuc3RvcmUrJyDCtyAnK2VudHJ5Lm1ldGhvZDplbnRyeTsKICAgIGNvbnN0IGNoYW5n',
  'ZXM9e1trZXldOmxpc3QuZmlsdGVyKChfLGkpPT5pIT09aW5kZXgpfTsKICAgIGlmKGtleSE9PSdyb3V0ZXMnKWNoYW5nZXMucm91dGVzPXByZWZlcmVuY2Vz',
  'LnJvdXRlcy5maWx0ZXIocm91dGU9PnJvdXRlW2ZpZWxkXSE9PWVudHJ5KTsKICAgIGNvbmZpcm1BY3Rpb24obGFiZWwrJ+OCkuWJiumZpCcsJzxwPicrZXNj',
  'KHRpdGxlKSsnPC9wPjxwPuaWsOimj+S+nemgvOOBrumBuOaKnuiCouOBqOWvvuW/nOODq+ODvOODq+OBi+OCieWkluOBl+OBvuOBmeOAgueZu+mMsua4iOOB',
  'v+OBruS+nemgvOOBq+OBr+S/neWtmOaZguOBruioreWumuOBjOaui+OCiuOBvuOBmeOAgjwvcD4nLCfliYrpmaTjgZnjgosnLCgpPT5wZXJzaXN0KGNoYW5n',
  'ZXMsbGFiZWwrJ+OCkuWJiumZpCDigJQgJyt0aXRsZSkpOwogICAgcmV0dXJuOwogIH0KICBjb25zdCByZXBsYWNlPXZhbHVlPT5pbmRleDwwP1suLi5saXN0',
  'LHZhbHVlXTpsaXN0Lm1hcCgodixpKT0+aT09PWluZGV4P3ZhbHVlOnYpOwogIGlmKGtleT09PSdyb3V0ZXMnKXsKICAgIGlmKCFwcmVmZXJlbmNlcy5wbGFj',
  'ZXMubGVuZ3RofHwhcHJlZmVyZW5jZXMubWV0aG9kcy5sZW5ndGgpdGhyb3cgRXJyb3IoJ+WFiOOBq+eZuumAgeWgtOaJgOOBqOeZuumAgeaWueazleOCkueZ',
  'u+mMsuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAgY29uc3QgY3VycmVudD1lbnRyeT8/ZGVmYXVsdEZsb3cocHJlZmVyZW5jZXMucGxhY2VzWzBdKTsK',
  'ICAgIGNvbnN0IGZpZWxkcz1mb3JtRmllbGRzKFtbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyxlbnRyeT8uc3RvcmUscHJlZmVyZW5jZXMucGxhY2VzXSxbJ+eZ',
  'uumAgeaWueazlScsJ21ldGhvZCcsZW50cnk/Lm1ldGhvZCxwcmVmZXJlbmNlcy5tZXRob2RzXV0pOwogICAgc2hvdyhlbnRyeT8n55m66YCB44Or44O844Or',
  '44KS5aSJ5pu0Jzon55m66YCB44Or44O844Or44KS6L+95YqgJywnPGZvcm0+JytmaWVsZHMrJzxsYWJlbD5RUueZu+mMsuaLheW9kzxzZWxlY3QgbmFtZT0i',
  'cXJCeSI+JytvcHRpb25zKE9iamVjdC5lbnRyaWVzKHFyUm9sZXMpLGN1cnJlbnQucXJCeSkrJzwvc2VsZWN0PjwvbGFiZWw+PGxhYmVsPuOCueODhuODvOOC',
  'v+OCueOBrumAsuOBv+aWuTxzZWxlY3QgbmFtZT0icGFjayI+JytvcHRpb25zKFtbJ3llcycsJ+aiseWMheW+heOBoSDihpIg5qKx5YyF5riI44G/IOKGkiDn',
  'mbrpgIHmuIjjgb8nXSxbJ25vJywn5qKx5YyF5b6F44GhIOKGkiDnmbrpgIHmuIjjgb8nXV0sY3VycmVudC5wYWNrPyd5ZXMnOidubycpKyc8L3NlbGVjdD48',
  'L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPicpOwogICAgaGFuZGxlRm9y',
  'bShmb3JtPT57CiAgICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMobmV3IEZvcm1EYXRhKGZvcm0pKTsKICAgICAgaWYobGlzdC5zb21lKChy',
  'LGkpPT5pIT09aW5kZXgmJnIuc3RvcmU9PT12YWx1ZXMuc3RvcmUmJnIubWV0aG9kPT09dmFsdWVzLm1ldGhvZCkpdGhyb3cgRXJyb3IoJ+OBk+OBrue1hOOB',
  'v+WQiOOCj+OBm+OBr+OBmeOBp+OBq+eZu+mMsuOBleOCjOOBpuOBhOOBvuOBmeOAgicpOwogICAgICBjb25zdCByb3V0ZT17Li4udmFsdWVzLHBhY2s6dmFs',
  'dWVzLnBhY2s9PT0neWVzJ307CiAgICAgIHJldHVybiBwZXJzaXN0KHtyb3V0ZXM6cmVwbGFjZShyb3V0ZSl9LCfnmbrpgIHjg6vjg7zjg6vjgpLkv53lrZgg',
  '4oCUICcrcm91dGUuc3RvcmUrJyDCtyAnK3JvdXRlLm1ldGhvZCk7CiAgICB9KTsKICAgIHJldHVybjsKICB9CiAgc2hvdyhsYWJlbCsoZW50cnk/J+OCkuWk',
  'ieabtCc6J+OCkui/veWKoCcpLCc8Zm9ybT48bGFiZWw+JytsYWJlbCsnPGlucHV0IG5hbWU9InZhbHVlIiB2YWx1ZT0iJytlc2MoZW50cnkpKyciIHJlcXVp',
  'cmVkIG1heGxlbmd0aD0iMTAwIj48L2xhYmVsPjxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9m',
  'b3JtPicpOwogIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgY29uc3QgdmFsdWU9Zm9ybS5lbGVtZW50cy52YWx1ZS52YWx1ZS50cmltKCk7CiAgICBpZighdmFs',
  'dWV8fGxpc3Quc29tZSgodixpKT0+aSE9PWluZGV4JiZ2PT09dmFsdWUpKXRocm93IEVycm9yKCfmnKrnmbvpjLLjga7lkI3np7DjgpLlhaXlipvjgZfjgabj',
  'gY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IHJvdXRlcz1lbnRyeT9wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKHI9PnJbZmllbGRdPT09ZW50cnk/ey4uLnIs',
  'W2ZpZWxkXTp2YWx1ZX06cik6cHJlZmVyZW5jZXMucm91dGVzOwogICAgcmV0dXJuIHBlcnNpc3Qoe1trZXldOnJlcGxhY2UodmFsdWUpLHJvdXRlc30sbGFi',
  'ZWwrJ+OCkuS/neWtmCDigJQgJyt2YWx1ZSk7CiAgfSk7Cn0KCmZ1bmN0aW9uIHJlbmRlckNhcmRzKCl7CiAgY29uc3Qgc2VhcmNoID0gbm9ybWFsaXplKHF1',
  'ZXJ5LnRyaW0oKSk7CiAgY29uc3QgZm91bmQgPSB2aXNpYmxlSXRlbXMoKS5maWx0ZXIoaXRlbT0+ZmlsdGVyc1tmaWx0ZXJdWzFdKGl0ZW0pJiYoIXN0b3Jl',
  'RmlsdGVyfHxzdG9yZUZpbHRlcj09PWl0ZW0uc3RvcmUpJiZub3JtYWxpemUoaXRlbS5jb2RlKycgJytpdGVtLm5hbWUpLmluY2x1ZGVzKHNlYXJjaCkpOwog',
  'IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNyZXN1bHRzJykudGV4dENvbnRlbnQgPSBmb3VuZC5sZW5ndGgrJ+S7tic7CiAgZG9jdW1lbnQucXVlcnlTZWxl',
  'Y3RvcignI2NhcmRzJykuaW5uZXJIVE1MID0gZm91bmQuc2xpY2UoMCxsaW1pdCkubWFwKGNhcmQpLmpvaW4oJycpIHx8ICc8cCBjbGFzcz0iZW1wdHkiPuip',
  'suW9k+OBmeOCi+WVhuWTgeOBr+OBguOCiuOBvuOBm+OCk+OAgjwvcD4nOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNtb3JlJykuaW5uZXJIVE1MID0g',
  'Zm91bmQubGVuZ3RoPmxpbWl0ID8gYnRuKCdtb3JlJyxg44KC44Gj44Go6KGo56S677yI5q6L44KKICR7Zm91bmQubGVuZ3RoLWxpbWl0feS7tu+8iWApIDog',
  'Jyc7Cn0KZnVuY3Rpb24gZmxhc2godGV4dCl7CiAgbm90aWNlLnRleHRDb250ZW50PXRleHQ7CiAgY2xlYXJUaW1lb3V0KG5vdGljZVRpbWVyKTsKICBub3Rp',
  'Y2VUaW1lcj1zZXRUaW1lb3V0KCgpPT5ub3RpY2UudGV4dENvbnRlbnQ9JycsMzMwMCk7Cn0KZnVuY3Rpb24gc2hvdyh0aXRsZSxib2R5KXsKICBjb25zdCBv',
  'cGVuID0gZGlhbG9nLm9wZW47CiAgZGlhbG9nLmlubmVySFRNTD1gPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgyIGlkPSJkaWFsb2ctdGl0bGUiPiR7dGl0bGV9',
  'PC9oMj4ke2J0bignY2xvc2UnLCfplonjgZjjgosnKX08L2Rpdj4ke2JvZHl9PHAgY2xhc3M9ImVycm9yIiByb2xlPSJhbGVydCI+PC9wPmA7CiAgaWYoIW9w',
  'ZW4pIGRpYWxvZy5zaG93TW9kYWwoKTsKfQpmdW5jdGlvbiBpdGVtSW5mbyhpdGVtKXtyZXR1cm4gYDxwPiR7ZXNjKGl0ZW0ubmFtZSl9IMK3ICR7ZXNjKGl0',
  'ZW0uY29kZSl9PGJyPiR7ZXNjKGl0ZW0uc3RvcmUpfTwvcD5gO30KZnVuY3Rpb24gZm9ybUZpZWxkcyhmaWVsZHMpe3JldHVybiBmaWVsZHMubWFwKChbbGFi',
  'ZWwsbmFtZSx2YWx1ZSxjaG9pY2VzXSk9PmA8bGFiZWw+JHtsYWJlbH0ke2Nob2ljZXM/YDxzZWxlY3QgbmFtZT0iJHtuYW1lfSI+JHtvcHRpb25zKGNob2lj',
  'ZXMubWFwKHM9PltzLHNdKSx2YWx1ZSl9PC9zZWxlY3Q+YDpgPGlucHV0IG5hbWU9IiR7bmFtZX0iIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiBtYXhsZW5ndGg9',
  'IiR7bmFtZT09PSdwaG90b1VybCc/MjA0ODoxMDB9IiAke1snY29kZScsJ25hbWUnLCdtZXRob2QnXS5pbmNsdWRlcyhuYW1lKT8ncmVxdWlyZWQnOicnfT5g',
  'fTwvbGFiZWw+YCkuam9pbignJyk7fQpmdW5jdGlvbiBlZGl0KGl0ZW0sZHJhZnQpewogIGNvbnN0IHg9aXRlbXx8ZHJhZnR8fHt9OwogIGlmKCFpdGVtJiYh',
  'cHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg',
  '44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5yb3V0ZXMubWFwKHI9PnIuc3RvcmUpLC4uLihpdGVt',
  'Py5zdG9yZT9baXRlbS5zdG9yZV06W10pXSldOwogIGNvbnN0IG1hdGNoaW5nPWRyYWZ0P3ByZWZlcmVuY2VzLnJvdXRlcy5maWx0ZXIocj0+ci5tZXRob2Q9',
  'PT1kcmFmdC5tZXRob2QpOltdOwogIGNvbnN0IHN1Z2dlc3RlZD1tYXRjaGluZy5sZW5ndGg9PT0xP21hdGNoaW5nWzBdLnN0b3JlOnVuZGVmaW5lZDsKICBz',
  'aG93KGl0ZW0/J+eZuumAgeS+nemgvOOCkue3qOmbhic6ZHJhZnQ/J+alveWZqOeuoeeQhuOBi+OCieeZuumAgeS+nemgvOOCkueZu+mMsic6J+eZuumAgeS+',
  'nemgvOOCkui/veWKoCcsYDxmb3JtIGlkPSJlZGl0LWZvcm0iPgogICR7ZHJhZnQ/YDxwPuWHuuiNt+eVquWPtyAke2VzYyhkcmFmdC5zb3VyY2VPcmRlcklk',
  'KX0ke2RyYWZ0Lm1ldGhvZD8nIMK3IOWFg+OBrueZuumAgeaWueazlSAnK2VzYyhkcmFmdC5tZXRob2QpOicnfTwvcD5gOicnfQogICR7Zm9ybUZpZWxkcyhb',
  'WyfllYblk4FJRCcsJ2NvZGUnLHguY29kZV0sWyfllYblk4HlkI0nLCduYW1lJyx4Lm5hbWVdLFsn6LKp5aOy5YWIJywncGxhdGZvcm0nLHgucGxhdGZvcm0/',
  'P3BsYXRmb3Jtc1swXSxbLi4ubmV3IFNldChbLi4ucGxhdGZvcm1zLC4uLihkcmFmdD8ucGxhdGZvcm0/W2RyYWZ0LnBsYXRmb3JtXTpbXSldKV1dLFsn55m6',
  '6YCB5aC05omAJywnc3RvcmUnLGl0ZW0/LnN0b3JlPz9zdWdnZXN0ZWQsZHJhZnQmJiFzdWdnZXN0ZWQ/WycnLC4uLmxvY2F0aW9uc106bG9jYXRpb25zXSxb',
  'J+eZuumAgeaWueazlScsJ21ldGhvZCcseC5tZXRob2QsW11dLFsn5ZWG5ZOB5YaZ55yfVVJM77yI5Lu75oSP77yJJywncGhvdG9VcmwnLHgucGhvdG9Vcmxd',
  'LFsn5L+d566h5aC05omA77yI5Lu75oSP77yJJywnbG9jYXRpb24nLHgubG9jYXRpb25dXSl9CiAgPHAgaWQ9ImZsb3ctcHJldmlldyIgY2xhc3M9InN1YnRs',
  'ZSI+PC9wPgogIDxsYWJlbD7nmbrpgIHjg6Hjg6LvvIjku7vmhI/vvIk8dGV4dGFyZWEgbmFtZT0iaW5zdHJ1Y3Rpb25zIiBtYXhsZW5ndGg9IjEwMDAiIHJv',
  'd3M9IjIiPiR7ZXNjKHguaW5zdHJ1Y3Rpb25zKX08L3RleHRhcmVhPjwvbGFiZWw+CiAgPGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0ic3VibWl0Ij7k',
  'v53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgY29uc3QgcGxhY2U9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPXN0b3JlXScpOwogIGNvbnN0',
  'IG1ldGhvZD1kaWFsb2cucXVlcnlTZWxlY3RvcignW25hbWU9bWV0aG9kXScpOwogIGNvbnN0IHNlbGVjdGVkRmxvdz0oKT0+aXRlbSYmcGxhY2UudmFsdWU9',
  'PT1pdGVtLnN0b3JlJiZtZXRob2QudmFsdWU9PT1pdGVtLm1ldGhvZD9pdGVtLmZsb3c6cHJlZmVyZW5jZXMucm91dGVzLmZpbmQocj0+ci5zdG9yZT09PXBs',
  'YWNlLnZhbHVlJiZyLm1ldGhvZD09PW1ldGhvZC52YWx1ZSk7CiAgY29uc3Qgc2hvd0Zsb3c9KCk9Pntjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpO2RpYWxv',
  'Zy5xdWVyeVNlbGVjdG9yKCcjZmxvdy1wcmV2aWV3JykudGV4dENvbnRlbnQ9Zmxvdz8nUVLvvJonK3FyUm9sZXNbZmxvdy5xckJ5XSsnIO+8jyAnK2Zsb3dM',
  'YWJlbChmbG93KTonJzt9OwogIGNvbnN0IHVwZGF0ZU1ldGhvZHM9KCk9PnsKICAgIGNvbnN0IGNob2ljZXM9cHJlZmVyZW5jZXMucm91dGVzLmZpbHRlcihy',
  'PT5yLnN0b3JlPT09cGxhY2UudmFsdWUpLm1hcChyPT5yLm1ldGhvZCk7CiAgICBpZihkcmFmdCYmY2hvaWNlcy5sZW5ndGg+MSYmIWNob2ljZXMuaW5jbHVk',
  'ZXMoZHJhZnQubWV0aG9kKSljaG9pY2VzLnVuc2hpZnQoJycpOwogICAgaWYoaXRlbSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVlKWNob2ljZXMucHVzaChp',
  'dGVtLm1ldGhvZCk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlvbnMoWy4uLm5ldyBTZXQoY2hvaWNlcyldLm1hcCh2PT5bdix2XSksaXRlbT8uc3RvcmU9',
  'PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhvZDpkcmFmdD8ubWV0aG9kKTsKICAgIHNob3dGbG93KCk7CiAgfTsKICBwbGFjZS5hZGRFdmVudExpc3RlbmVyKCdj',
  'aGFuZ2UnLHVwZGF0ZU1ldGhvZHMpOwogIG1ldGhvZC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLHNob3dGbG93KTsKICBpZihpdGVtJiYhaXNPcGVuKGl0',
  'ZW0pKXtwbGFjZS5kaXNhYmxlZD10cnVlO21ldGhvZC5kaXNhYmxlZD10cnVlO30KICB1cGRhdGVNZXRob2RzKCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3Jt',
  'PT57CiAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21FbnRyaWVzKFsuLi5uZXcgRm9ybURhdGEoZm9ybSldLm1hcCgoW2tleSx2YWx1ZV0pPT5ba2V5LHZh',
  'bHVlLnRyaW0oKV0pKTsKICAgIHZhbHVlcy5zdG9yZT1wbGFjZS52YWx1ZTt2YWx1ZXMubWV0aG9kPW1ldGhvZC52YWx1ZTsKICAgIGlmKCF2YWx1ZXMuY29k',
  'ZXx8IXZhbHVlcy5uYW1lfHwhdmFsdWVzLnN0b3JlfHwhdmFsdWVzLm1ldGhvZCkgdGhyb3cgRXJyb3IoJ+WVhuWTgUlE44O75ZWG5ZOB5ZCN44O755m66YCB',
  '5pa55rOV44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBmbG93PXNlbGVjdGVkRmxvdygpOwogICAgaWYoIWZsb3cpdGhyb3cg',
  'RXJyb3IoJ+mBuOaKnuOBl+OBn+e1hOOBv+WQiOOCj+OBm+OBrueZuumAgeODq+ODvOODq+OCkuioreWumuOBl+OBpuOBj+OBoOOBleOBhOOAgicpOwogICAg',
  'dmFsdWVzLmZsb3c9e3FyQnk6Zmxvdy5xckJ5LHBhY2s6Zmxvdy5wYWNrfTsKICAgIGlmKHZhbHVlcy5waG90b1VybCYmIXNhZmVVcmwodmFsdWVzLnBob3Rv',
  'VXJsKSl0aHJvdyBFcnJvcign5YaZ55yfVVJM44GvIGh0dHA6Ly8g44G+44Gf44GvIGh0dHBzOi8vIOOBp+Wni+OCgeOBpuOBj+OBoOOBleOBhOOAgicpOwog',
  'ICAgY29uc3QgY2hhbmdlZFJvdXRlPWl0ZW0mJihpdGVtLnN0b3JlIT09dmFsdWVzLnN0b3JlfHxpdGVtLm1ldGhvZCE9PXZhbHVlcy5tZXRob2QpOwogICAg',
  'Y29uc3QgbmV4dD1pdGVtID8gey4uLml0ZW0sLi4udmFsdWVzLHFyOmNoYW5nZWRSb3V0ZT9udWxsOml0ZW0ucXIsc3RhdGU6Y2hhbmdlZFJvdXRlJiZpdGVt',
  'LnN0YXRlPT09J3BhY2tlZCc/J3dhaXRpbmcnOml0ZW0uc3RhdGV9IDogey4uLnZhbHVlcyxpZDpjcnlwdG8ucmFuZG9tVVVJRCgpLGNyZWF0ZWQ6RGF0ZS5u',
  'b3coKSxzdGF0ZTond2FpdGluZycscXI6bnVsbH07CiAgICBpZihkcmFmdCl7CiAgICAgIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9Pntjb25zdCByZXN1bHQ9',
  'YXdhaXQgY2FsbCgnaW1wb3J0SW5zdHJ1bWVudE9yZGVyJyxkcmFmdC5zb3VyY2VPcmRlcklkLG5leHQpOwogICAgICAgIGFjY2VwdEl0ZW0ocmVzdWx0Lml0',
  'ZW0scmVzdWx0LmV4aXN0aW5nPyfnmbvpjLLmuIjjgb/jga7nmbrpgIHkvp3poLzjgpLooajnpLrjgZfjgb7jgZfjgZ8nOifmpb3lmajnrqHnkIbjga7nmbrp',
  'gIHkvp3poLzjgpLnmbvpjLLjgZfjgb7jgZfjgZ8nKTsKICAgICAgfSk7CiAgICAgIHBlbmRpbmdJbXBvcnQ9bnVsbDsKICAgICAgZ29vZ2xlLnNjcmlwdC5o',
  'aXN0b3J5LnJlcGxhY2Uoe30sIHt9LCAnJyk7CiAgICB9ZWxzZSBhd2FpdCBwdXQobmV4dCxpdGVtPyfnmbrpgIHkvp3poLzjgpLmm7TmlrDjgZfjgb7jgZfj',
  'gZ8nOifnmbrpgIHkvp3poLzjgpLov73liqDjgZfjgb7jgZfjgZ8nLCdlZGl0Jyk7CiAgICBpZighaXRlbSl7ZmlsdGVyPSdhbGwnO3N0b3JlRmlsdGVyPScn',
  'O3F1ZXJ5PScnO2xpbWl0PTI0O3JlbmRlcigpO30KICB9KTsKfQpmdW5jdGlvbiBoYW5kbGVGb3JtKGhhbmRsZXIpewogIGNvbnN0IGZvcm09ZGlhbG9nLnF1',
  'ZXJ5U2VsZWN0b3IoJ2Zvcm0nKTsKICBmb3JtLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcsYXN5bmMgZXZlbnQ9PnsKICAgIGV2ZW50LnByZXZlbnREZWZh',
  'dWx0KCk7CiAgICBpZihzYXZpbmcpcmV0dXJuOwogICAgY29uc3Qgc3VibWl0PWZvcm0ucXVlcnlTZWxlY3RvcignYnV0dG9uW3R5cGU9c3VibWl0XScpOwog',
  'ICAgc3VibWl0LmRpc2FibGVkPXRydWU7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9Jyc7CiAgICB0cnl7YXdhaXQg',
  'aGFuZGxlcihmb3JtKTt9Y2F0Y2goZXJyb3Ipe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdlfHwn5pON',
  '5L2c44Gr5aSx5pWX44GX44G+44GX44Gf44CCJzt9CiAgICBmaW5hbGx5e3N1Ym1pdC5kaXNhYmxlZD1mYWxzZTt9CiAgfSk7Cn0KZnVuY3Rpb24gY2FsbCht',
  'ZXRob2QsLi4uYXJncyl7CiAgcmV0dXJuIG5ldyBQcm9taXNlKChyZXNvbHZlLHJlamVjdCk9PnsKICAgIGdvb2dsZS5zY3JpcHQucnVuLndpdGhTdWNjZXNz',
  'SGFuZGxlcihyZXNvbHZlKS53aXRoRmFpbHVyZUhhbmRsZXIoZXJyb3I9PnJlamVjdChFcnJvcihlcnJvci5tZXNzYWdlfHwn6YCa5L+h44Gr5aSx5pWX44GX',
  '44G+44GX44Gf44CCJykpKVttZXRob2RdKGtleSwuLi5hcmdzKTsKICB9KTsKfQpmdW5jdGlvbiBkaWRTYXZlKHRleHQpewogIGlmKGRpYWxvZy5vcGVuKWRp',
  'YWxvZy5jbG9zZSgpOwogIHJlbmRlcigpOwogIGZsYXNoKHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHVwZGF0aW5nKHRhc2spewogIHNhdmluZz10cnVlO3dy',
  'aXRlU2VxdWVuY2UrKzsKICB0cnl7YXdhaXQgdGFzaygpO31maW5hbGx5e3NhdmluZz1mYWxzZTt9Cn0KYXN5bmMgZnVuY3Rpb24gY29tbWl0KG5leHQsdGV4',
  'dCxjbG9zZT10cnVlLGVudHJ5PScnLHNldHRpbmdzPXByZWZlcmVuY2VzKXsKICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICBjb25zdCByZXNwb25z',
  'ZT1hd2FpdCBjYWxsKCdzZXR0aW5nc1VwZGF0ZScsc2V0dGluZ3NWZXJzaW9uLHtwbGFjZXM6c2V0dGluZ3MucGxhY2VzLG1ldGhvZHM6c2V0dGluZ3MubWV0',
  'aG9kcyxyb3V0ZXM6c2V0dGluZ3Mucm91dGVzfSk7CiAgICBzZXR0aW5nc1ZlcnNpb249cmVzcG9uc2UudmVyc2lvbjsKICAgIHByZWZlcmVuY2VzPXsuLi5w',
  'cmVmZXJlbmNlcywuLi5yZXNwb25zZS5zZXR0aW5ncyxsb2c6W3thdDpEYXRlLm5vdygpLHRleHR9LC4uLnByZWZlcmVuY2VzLmxvZ119OwogICAgaWYoY2xv',
  'c2UpZGlkU2F2ZSh0ZXh0KTsKICB9KTsKfQpmdW5jdGlvbiBhY2NlcHRJdGVtKGl0ZW0sdGV4dCl7CiAgaXRlbXM9W2l0ZW0sLi4uaXRlbXMuZmlsdGVyKGk9',
  'PmkuaWQhPT1pdGVtLmlkKV0uc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgZGlkU2F2ZSh0ZXh0KTsKfQphc3luYyBmdW5jdGlvbiBwdXQo',
  'aXRlbSx0ZXh0LG9wZXJhdGlvbj0ndHJhbnNpdGlvbicpewogIGF3YWl0IHVwZGF0aW5nKGFzeW5jKCk9PmFjY2VwdEl0ZW0oYXdhaXQgY2FsbCgnb3JkZXJV',
  'cGRhdGUnLGl0ZW0udmVyc2lvbj8/MCxpdGVtLG9wZXJhdGlvbiksdGV4dCkpOwp9CmZ1bmN0aW9uIHNoYXJlTGluZShpdGVtKXsKICBjb25zdCB0aXRsZT1y',
  'b2xlPT09J2FkbWluJz8n55m66YCB5L6d6aC8Jzon55m66YCB5a6M5LqGJzsKICBjb25zdCB0ZXh0PVt0aXRsZSxpdGVtLmNvZGUrJyAnK2l0ZW0ubmFtZSxp',
  'dGVtLnN0b3JlKycgwrcgJytpdGVtLm1ldGhvZCwn55m66YCB566h55CG44Gn56K66KqN77yaJywnaHR0cHM6Ly9zY3JpcHQuZ29vZ2xlLmNvbS9tYWNyb3Mv',
  'cy9BS2Z5Y2J6VDNRWG9uYWVUNmdSanhHYVVubWFPQ0tJT2Q2ck1mSHYxWmFyV1BSLWVZWEQ5VkZiczktcGtlanlQb1A4NlZiQmNyUS9leGVjJ10uam9pbign',
  'XG4nKTsKICBjb25zdCBsaW5rPSdodHRwczovL2xpbmUubWUvUi9zaGFyZT90ZXh0PScrZW5jb2RlVVJJQ29tcG9uZW50KHRleHQpOwogIHNob3coJ0xJTkXj',
  'gaflhbHmnIknLCc8cD5MSU5F44Gn6YCB5L+h5YWI44KS6YG444KT44Gn44GP44Gg44GV44GE44CCPC9wPjxsYWJlbD7lhbHmnInjgZnjgovmlofnq6A8dGV4',
  'dGFyZWEgcm93cz0iNiIgcmVhZG9ubHk+Jytlc2ModGV4dCkrJzwvdGV4dGFyZWE+PC9sYWJlbD48ZGl2IGNsYXNzPSJhY3Rpb25zIj48YSBjbGFzcz0ic2hh',
  'cmUtbGluayIgdGFyZ2V0PSJfYmxhbmsiIHJlbD0ibm9vcGVuZXIgbm9yZWZlcnJlciIgaHJlZj0iJytlc2MobGluaykrJyI+TElOReOCkumWi+OBjzwvYT4n',
  'K2J0bignY29weS1saW5lJywn5paH56ug44KS44Kz44OU44O8JykrJzwvZGl2PicpOwogIGNvbnN0IGZpZWxkPWRpYWxvZy5xdWVyeVNlbGVjdG9yKCd0ZXh0',
  'YXJlYScpOwogIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbZGF0YS1hY3Rpb249Y29weS1saW5lXScpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxhc3luYygp',
  'PT57CiAgICBmaWVsZC5mb2N1cygpO2ZpZWxkLnNlbGVjdCgpOwogICAgdHJ5e2lmKCFkb2N1bWVudC5leGVjQ29tbWFuZCgnY29weScpKWF3YWl0IG5hdmln',
  'YXRvci5jbGlwYm9hcmQud3JpdGVUZXh0KHRleHQpO2ZsYXNoKCfmlofnq6DjgpLjgrPjg5Tjg7zjgZfjgb7jgZfjgZ8nKTt9CiAgICBjYXRjaHtkaWFsb2cu',
  'cXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4dENvbnRlbnQ9J+mBuOaKnuOBleOCjOOBn+aWh+eroOOCkuerr+acq+OBruOCs+ODlOODvOaTjeS9nOOBp+OC',
  's+ODlOODvOOBl+OBpuOBj+OBoOOBleOBhOOAgic7fQogIH0pOwp9CmZ1bmN0aW9uIGNvbmZpcm1BY3Rpb24odGl0bGUsYm9keSxsYWJlbCxoYW5kbGVyKXsK',
  'ICBzaG93KHRpdGxlLGA8Zm9ybT48ZGl2PiR7Ym9keX08L2Rpdj48YnV0dG9uIHR5cGU9InN1Ym1pdCIgY2xhc3M9InByaW1hcnkiPiR7bGFiZWx9PC9idXR0',
  'b24+PC9mb3JtPmApOwogIGhhbmRsZUZvcm0oaGFuZGxlcik7Cn0KZnVuY3Rpb24gdXBsb2FkKGl0ZW0pewogIHNob3coaXRlbS5mbG93LnFyQnk9PT0nd29y',
  'a2VyJz8n566h55CG6ICF44Gr5rih44GZUVLjgpLnmbvpjLInOifnmbrpgIHmi4XlvZPogIXjgavmuKHjgZlRUuOCkueZu+mMsicsYCR7aXRlbUluZm8oaXRl',
  'bSl9PGZvcm0+PGxhYmVsPlFS55S75YOP77yIUE5H77yPSlBFR++8j1dlYlDjg7s1IE1C44G+44Gn77yJPGlucHV0IHR5cGU9ImZpbGUiIG5hbWU9ImltYWdl',
  'IiBhY2NlcHQ9ImltYWdlL3BuZyxpbWFnZS9qcGVnLGltYWdlL3dlYnAiIHJlcXVpcmVkPjwvbGFiZWw+PGJ1dHRvbiBjbGFzcz0icHJpbWFyeSIgdHlwZT0i',
  'c3VibWl0Ij7nlLvlg4/jgpLkv53lrZjjgZnjgos8L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShhc3luYyBmb3JtPT57CiAgICBjb25zdCBmaWxl',
  'PWZvcm0uZWxlbWVudHMuaW1hZ2UuZmlsZXNbMF07CiAgICBpZighZmlsZXx8IVsnaW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNs',
  'dWRlcyhmaWxlLnR5cGUpfHxmaWxlLnNpemU+NTAwMDAwMCkgdGhyb3cgRXJyb3IoJzUgTULku6XkuIvjga5QTkfjgIFKUEVH44CBV2ViUOeUu+WDj+OCkumB',
  'uOOCk+OBp+OBj+OBoOOBleOBhOOAgicpOwogICAgdHJ5e2NvbnN0IGJpdG1hcD1hd2FpdCBjcmVhdGVJbWFnZUJpdG1hcChmaWxlKTtiaXRtYXAuY2xvc2Uo',
  'KTt9CiAgICBjYXRjaHt0aHJvdyBFcnJvcign55S75YOP44KS6ZaL44GR44G+44Gb44KT44Gn44GX44Gf44CC5Yil44Gu55S75YOP44KS6YG444KT44Gn44GP',
  '44Gg44GV44GE44CCJyk7fQogICAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+ewogICAgICBjb25zdCBiYXNlNjQ9YXdhaXQgbmV3IFByb21pc2UoKHJlc29s',
  'dmUscmVqZWN0KT0+ewogICAgICAgIGNvbnN0IHJlYWRlcj1uZXcgRmlsZVJlYWRlcigpOwogICAgICAgIHJlYWRlci5vbmxvYWQ9KCk9PnJlc29sdmUoU3Ry',
  'aW5nKHJlYWRlci5yZXN1bHQpLnNwbGl0KCcsJylbMV0pOwogICAgICAgIHJlYWRlci5vbmVycm9yPSgpPT5yZWplY3QoRXJyb3IoJ+eUu+WDj+OCkuiqreOB',
  'v+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OAgicpKTsKICAgICAgICByZWFkZXIucmVhZEFzRGF0YVVSTChmaWxlKTsKICAgICAgfSk7CiAgICAgIGFjY2Vw',
  'dEl0ZW0oYXdhaXQgY2FsbCgncXJVcGxvYWQnLGl0ZW0uaWQsaXRlbS52ZXJzaW9uLGZpbGUudHlwZSxiYXNlNjQpLCdRUueUu+WDj+OCkuS/neWtmOOBl+OB',
  'vuOBl+OBnycpOwogICAgfSk7CiAgfSk7Cn0KYXN5bmMgZnVuY3Rpb24gaW1hZ2UoaXRlbSl7CiAgc2hvdygn55m66YCB55SoUVLjgrPjg7zjg4knLGl0ZW1J',
  'bmZvKGl0ZW0pKyc8cCByb2xlPSJzdGF0dXMiPueUu+WDj+OCkuiqreOBv+i+vOOBv+S4reKApjwvcD4nKTsKICBjb25zdCBoZWFkaW5nPWRpYWxvZy5xdWVy',
  'eVNlbGVjdG9yKCcjZGlhbG9nLXRpdGxlJyk7CiAgdHJ5ewogICAgY29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3FyUmVhZCcsaXRlbS5pZCk7CiAgICBpZigh',
  'ZGlhbG9nLm9wZW58fCFoZWFkaW5nLmlzQ29ubmVjdGVkKXJldHVybjsKICAgIGlmKCFbJ2ltYWdlL3BuZycsJ2ltYWdlL2pwZWcnLCdpbWFnZS93ZWJwJ10u',
  'aW5jbHVkZXMocmVzdWx0Lm1pbWUpKXRocm93IEVycm9yKCfnlLvlg4/lvaLlvI/jgYzmraPjgZfjgY/jgYLjgorjgb7jgZvjgpPjgIInKTsKICAgIGNvbnN0',
  'IGltZz1kb2N1bWVudC5jcmVhdGVFbGVtZW50KCdpbWcnKTsKICAgIGltZy5hbHQ9J+eZuumAgeeUqFFS44Kz44O844OJJzsKICAgIGltZy5zcmM9J2RhdGE6',
  'JytyZXN1bHQubWltZSsnO2Jhc2U2NCwnK3Jlc3VsdC5iYXNlNjQ7CiAgICBkaWFsb2cucXVlcnlTZWxlY3RvcignW3JvbGU9c3RhdHVzXScpLnJlcGxhY2VX',
  'aXRoKGltZyk7CiAgfWNhdGNoKGVycm9yKXsKICAgIGlmKGhlYWRpbmcuaXNDb25uZWN0ZWQpe2RpYWxvZy5xdWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNd',
  'JykudGV4dENvbnRlbnQ9Jyc7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQogIH0KfQpkaWFsb2cu',
  'YWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbj1jbG9zZV0nKSYmIXNhdmluZylk',
  'aWFsb2cuY2xvc2UoKTt9KTsKZGlhbG9nLmFkZEV2ZW50TGlzdGVuZXIoJ2NhbmNlbCcsZXZlbnQ9PntpZihzYXZpbmcpZXZlbnQucHJldmVudERlZmF1bHQo',
  'KTt9KTsKY29uc3QgdHJhbnNpdGlvbnM9ewogIHBhY2s6WydwYWNrZWQnLCfmorHljIXlrozkuoYnLCfmorHljIXlrozkuobjgavjgZnjgosnXSwKICBzaGlw',
  'OlsnZG9uZScsJ+eZuumAgeWujOS6huOBrueiuuiqjScsJ+eZuumAgeWujOS6huOBq+OBmeOCiyddLAogIG5vdGlmeTpbJ25vdGlmaWVkJywn55m66YCB6YCa',
  '55+l44Gu56K66KqNJywn6YCa55+l5riI44G/44Gr44GZ44KLJ10sCiAgY2FuY2VsOlsnY2FuY2VsbGVkJywn55m66YCB5L6d6aC844Gu44Kt44Oj44Oz44K7',
  '44OrJywn44Kt44Oj44Oz44K744Or44GZ44KLJ10KfTsKYXN5bmMgZnVuY3Rpb24gYWN0aW9uKGV2ZW50KXsKICBjb25zdCBidXR0b249ZXZlbnQudGFyZ2V0',
  'LmNsb3Nlc3QoJ1tkYXRhLWFjdGlvbl0nKTsKICBpZighYnV0dG9ufHxzYXZpbmcpcmV0dXJuOwogIGNvbnN0IG5hbWU9YnV0dG9uLmRhdGFzZXQuYWN0aW9u',
  'OwogIGNvbnN0IGl0ZW09aXRlbXMuZmluZChpPT5pLmlkPT09YnV0dG9uLmNsb3Nlc3QoJ1tkYXRhLWlkXScpPy5kYXRhc2V0LmlkKTsKICBpZihuYW1lPT09',
  'J3N0YXQnKXtmaWx0ZXI9YnV0dG9uLmRhdGFzZXQuZmlsdGVyO2xpbWl0PTI0O3JlbmRlcigpO2FwcC5xdWVyeVNlbGVjdG9yKGBbZGF0YS1maWx0ZXI9IiR7',
  'ZmlsdGVyfSJdYCkuZm9jdXMoKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbW9yZScpe2xpbWl0Kz0yNDtyZW5kZXJDYXJkcygpO3JldHVybjt9CiAgaWYobmFt',
  'ZT09PSdwbGFjZScpewogICAgc3RvcmVGaWx0ZXI9YnV0dG9uLmRhdGFzZXQucGxhY2U7bGltaXQ9MjQ7CiAgICBmb3IoY29uc3QgY2hvaWNlIG9mIGFwcC5x',
  'dWVyeVNlbGVjdG9yQWxsKCdbZGF0YS1hY3Rpb249cGxhY2VdJykpY2hvaWNlLnNldEF0dHJpYnV0ZSgnYXJpYS1wcmVzc2VkJyxTdHJpbmcoY2hvaWNlPT09',
  'YnV0dG9uKSk7CiAgICByZW5kZXJDYXJkcygpO3JldHVybjsKICB9CiAgaWYobmFtZS5zdGFydHNXaXRoKCdzZXR0aW5ncy0nKSl7dXBkYXRlU2V0dGluZyhi',
  'dXR0b24pO3JldHVybjt9CiAgaWYobmFtZT09PSdhZGQnKXtlZGl0KCk7cmV0dXJuO30KICBpZighaXRlbSlyZXR1cm47CiAgaWYobmFtZT09PSdlZGl0Jyl7',
  'ZWRpdChpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ncXInKXtpbWFnZShpdGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0nbGluZScpe3NoYXJlTGluZShp',
  'dGVtKTtyZXR1cm47fQogIGlmKG5hbWU9PT0ndXBsb2FkJyYmaXRlbS5mbG93LnFyQnk9PT1yb2xlKXt1cGxvYWQoaXRlbSk7cmV0dXJuO30KICBpZihuYW1l',
  'PT09J3VuZG8nKXsKICAgIGNvbnN0IHByZXZpb3VzPSFpdGVtLmZsb3cucGFjayYmaXRlbS5zdGF0ZT09PSdkb25lJz8nd2FpdGluZyc6c3RhdHVzZXNbc3Rh',
  'dHVzZXMuaW5kZXhPZihpdGVtLnN0YXRlKS0xXTsKICAgIGlmKHByZXZpb3VzKWNvbmZpcm1BY3Rpb24oJ+eKtuaFi+OCkuaIu+OBmScsYCR7aXRlbUluZm8o',
  'aXRlbSl9PHA+44CMJHtzdGF0ZXNbcHJldmlvdXNdfeOAjeOBq+aIu+OBl+OBvuOBmeOAgjwvcD5gLCfnirbmhYvjgpLmiLvjgZknLCgpPT5wdXQoey4uLml0',
  'ZW0sc3RhdGU6cHJldmlvdXN9LCfnirbmhYvjgpLmiLvjgZfjgb7jgZfjgZ8nKSk7CiAgICByZXR1cm47CiAgfQogIGlmKG5hbWU9PT0nc2hpcCcmJm5lZWRz',
  'UXIoaXRlbSkpe2ZsYXNoKCflhYjjgasnK3FyUm9sZXNbaXRlbS5mbG93LnFyQnldKyfjgYxRUueUu+WDj+OCkueZu+mMsuOBl+OBpuOBj+OBoOOBleOBhCcp',
  'O3JldHVybjt9CiAgY29uc3QgW25leHQsdGl0bGUsbGFiZWxdPXRyYW5zaXRpb25zW25hbWVdOwogIGlmKG5hbWU9PT0ncGFjaycpe2F3YWl0IHB1dCh7Li4u',
  'aXRlbSxzdGF0ZTpuZXh0fSwn5qKx5YyF5riI44G/44Gr44GX44G+44GX44GfJyk7cmV0dXJuO30KICBjb25zdCBwcm9tcHQ9bmFtZT09PSdub3RpZnknPyfo',
  'sqnlo7LjgrXjgqTjg4jjgafnmbrpgIHpgJrnn6XjgpLpgIHkv6HmuIjjgb/jgafjgZnjgYvvvJ8nOm5hbWU9PT0nc2hpcCc/KHBvc3QoaXRlbSk/J+OBk+OB',
  'ruWVhuWTgeOCkuODneOCueODiOOBq+aKleWHveOBl+OBvuOBl+OBn+OBi++8nyc6J+OBk+OBruWVhuWTgeOBrueZuumAgeOBr+WujOS6huOBl+OBvuOBl+OB',
  'n+OBi++8nycpOifjgZPjga7nmbrpgIHkvp3poLzjgpLjgq3jg6Pjg7Pjgrvjg6vjgZfjgb7jgZnjgYvvvJ8nOwogIGNvbmZpcm1BY3Rpb24odGl0bGUsYCR7',
  'aXRlbUluZm8oaXRlbSl9PHA+JHtwcm9tcHR9PC9wPmAsbGFiZWwsKCk9PnB1dCh7Li4uaXRlbSxzdGF0ZTpuZXh0fSxgJHtzdGF0ZXNbbmV4dF1944Gr44GX',
  '44G+44GX44GfYCkpOwp9CmNvbnN0IGxvZ2luPWRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dpbicpOwpjb25zdCBzaGVsbD1kb2N1bWVudC5xdWVyeVNl',
  'bGVjdG9yKCcjc2hlbGwnKTsKY29uc3Qgc3luY1N0YXR1cz1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjc3luYy1zdGF0dXMnKTsKZnVuY3Rpb24gdXNlU25h',
  'cHNob3QocmVzdWx0KXsKICBpdGVtcz1yZXN1bHQuaXRlbXMuc29ydCgoYSxiKT0+Yi5jcmVhdGVkLWEuY3JlYXRlZCk7CiAgaWYocmVzdWx0LnJvbGU9PT0n',
  'YWRtaW4nKXsKICAgIHNldHRpbmdzVmVyc2lvbj1yZXN1bHQudmVyc2lvbjsKICAgIHByZWZlcmVuY2VzPXsuLi5kZWZhdWx0cygpLHJvdXRlczpkZWZhdWx0',
  'Um91dGVzKCksLi4ucmVzdWx0LnNldHRpbmdzLGxvZzpyZXN1bHQubG9nfTsKICB9Cn0KYXN5bmMgZnVuY3Rpb24gc3luYyhtYW51YWw9ZmFsc2UpewogIGlm',
  'KCFhY2NvdW50fHxzYXZpbmd8fHJlZnJlc2hJblByb2dyZXNzfHxkaWFsb2cub3BlbilyZXR1cm47CiAgY29uc3Qgc2VxdWVuY2U9d3JpdGVTZXF1ZW5jZSwg',
  'YWN0aXZlS2V5PWtleTsKICByZWZyZXNoSW5Qcm9ncmVzcz10cnVlOwogIHRyeXsKICAgIGNvbnN0IHJlc3VsdD1hd2FpdCBjYWxsKCdzbmFwc2hvdCcpOwog',
  'ICAgaWYoYWNjb3VudCYmYWN0aXZlS2V5PT09a2V5JiZzZXF1ZW5jZT09PXdyaXRlU2VxdWVuY2UmJiFzYXZpbmcmJiFkaWFsb2cub3Blbil7CiAgICAgIGNv',
  'bnN0IHVwZGF0ZT1KU09OLnN0cmluZ2lmeShpdGVtcykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQuaXRlbXMpfHxzZXR0aW5nc1ZlcnNpb24hPT0ocmVzdWx0',
  'LnZlcnNpb24/P3NldHRpbmdzVmVyc2lvbil8fEpTT04uc3RyaW5naWZ5KHByZWZlcmVuY2VzLmxvZykhPT1KU09OLnN0cmluZ2lmeShyZXN1bHQubG9nPz9w',
  'cmVmZXJlbmNlcy5sb2cpOwogICAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgICBpZih1cGRhdGUmJmRvY3VtZW50LmFjdGl2ZUVsZW1lbnQ/LmlkIT09',
  'J3NlYXJjaCcpcmVuZGVyKCk7CiAgICAgIGVsc2UgaWYodXBkYXRlJiZyb2xlIT09J3NldHRpbmdzJylyZW5kZXJDYXJkcygpOwogICAgICBzeW5jU3RhdHVz',
  'LnRleHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIH0KICB9Y2F0Y2goZXJyb3Ipe2lmKGFjY291bnQpc3luY1N0YXR1',
  'cy50ZXh0Q29udGVudD0n5ZCM5pyf44Gn44GN44G+44Gb44KT44Gn44GX44Gf44CC5YaN6Kmm6KGM44GX44Gm44GP44Gg44GV44GE44CCJzt9CiAgZmluYWxs',
  'eXtyZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZTt9CiAgaWYobWFudWFsKWZsYXNoKHN5bmNTdGF0dXMudGV4dENvbnRlbnQpOwp9CmZ1bmN0aW9uIHNpZ25PdXQo',
  'KXsKICBhY2NvdW50PW51bGw7a2V5PScnO2l0ZW1zPVtdO3Nlc3Npb25TdG9yYWdlLnJlbW92ZUl0ZW0oJ3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5Jyk7CiAg',
  'aWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7YXBwLnJlcGxhY2VDaGlsZHJlbigpO3NoZWxsLmhpZGRlbj10cnVlOwogIGRvY3VtZW50LnF1ZXJ5U2Vs',
  'ZWN0b3IoJ25hdicpLmhpZGRlbj10cnVlOwogIGxvZ2luLmhpZGRlbj1mYWxzZTtsb2dpbi5lbGVtZW50cy5rZXkudmFsdWU9Jyc7bG9naW4uZWxlbWVudHMu',
  'a2V5LmZvY3VzKCk7Cn0KYXN5bmMgZnVuY3Rpb24gc2lnbkluKHZhbHVlKXsKICBrZXk9dmFsdWUudHJpbSgpLnRvTG93ZXJDYXNlKCk7CiAgdHJ5ewogICAg',
  'Y29uc3QgcmVzdWx0PWF3YWl0IGNhbGwoJ3NuYXBzaG90Jyk7CiAgICBhY2NvdW50PXJlc3VsdC5yb2xlO3JvbGU9YWNjb3VudDtmaWx0ZXI9cm9sZT09PSdh',
  'ZG1pbic/J2FsbCc6J29wZW4nOwogICAgcXVlcnk9Jyc7c3RvcmVGaWx0ZXI9Jyc7bGltaXQ9MjQ7CiAgICB1c2VTbmFwc2hvdChyZXN1bHQpOwogICAgc2Vz',
  'c2lvblN0b3JhZ2Uuc2V0SXRlbSgnc2hpcHBpbmctcHJvZHVjdGlvbi1rZXknLGtleSk7CiAgICBsb2dpbi5oaWRkZW49dHJ1ZTtzaGVsbC5oaWRkZW49ZmFs',
  'c2U7ZG9jdW1lbnQucXVlcnlTZWxlY3RvcignbmF2JykuaGlkZGVuPWZhbHNlOwogICAgbG9naW4uZWxlbWVudHMua2V5LnZhbHVlPScnOwogICAgc3luY1N0',
  'YXR1cy50ZXh0Q29udGVudD0n5ZCM5pyfICcrZGF0ZS5mb3JtYXQoRGF0ZS5ub3coKSk7CiAgICByZW5kZXIoKTsKICAgIG9wZW5JbXBvcnQoKTsKICB9Y2F0',
  'Y2goZXJyb3Ipe2tleT0nJztsb2dpbi5xdWVyeVNlbGVjdG9yKCdbcm9sZT1hbGVydF0nKS50ZXh0Q29udGVudD1lcnJvci5tZXNzYWdlO30KfQpsb2dpbi5h',
  'ZGRFdmVudExpc3RlbmVyKCdzdWJtaXQnLGFzeW5jIGV2ZW50PT57CiAgZXZlbnQucHJldmVudERlZmF1bHQoKTtjb25zdCBidXR0b249bG9naW4ucXVlcnlT',
  'ZWxlY3RvcignYnV0dG9uJyk7CiAgYnV0dG9uLmRpc2FibGVkPXRydWU7bG9naW4ucXVlcnlTZWxlY3RvcignW3JvbGU9YWxlcnRdJykudGV4dENvbnRlbnQ9',
  'Jyc7CiAgdHJ5e2F3YWl0IHNpZ25Jbihsb2dpbi5lbGVtZW50cy5rZXkudmFsdWUpO31maW5hbGx5e2J1dHRvbi5kaXNhYmxlZD1mYWxzZTt9Cn0pOwpkb2N1',
  'bWVudC5xdWVyeVNlbGVjdG9yKCcjbG9nb3V0JykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT57aWYoIXNhdmluZylzaWduT3V0KCk7fSk7CmRvY3Vt',
  'ZW50LnF1ZXJ5U2VsZWN0b3IoJyNzeW5jJykuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLCgpPT5zeW5jKHRydWUpKTsKcm9sZXMuZm9yRWFjaChuYW1lPT5k',
  'b2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnsKICBpZihhY2NvdW50IT09J2FkbWluJ3x8cm9s',
  'ZT09PW5hbWV8fHNhdmluZylyZXR1cm47CiAgcm9sZT1uYW1lO2ZpbHRlcj1yb2xlPT09J2FkbWluJz8nYWxsJzonb3Blbic7cXVlcnk9Jyc7c3RvcmVGaWx0',
  'ZXI9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7Cn0pKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJyxldmVudD0+YWN0aW9uKGV2ZW50KS5jYXRjaChlcnJv',
  'cj0+Zmxhc2goZXJyb3IubWVzc2FnZSkpKTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2lucHV0JyxldmVudD0+e2lmKGV2ZW50LnRhcmdldC5pZD09PSdzZWFy',
  'Y2gnKXtxdWVyeT1ldmVudC50YXJnZXQudmFsdWU7bGltaXQ9MjQ7cmVuZGVyQ2FyZHMoKTt9fSk7CmFwcC5hZGRFdmVudExpc3RlbmVyKCdjaGFuZ2UnLGV2',
  'ZW50PT57CiAgaWYoZXZlbnQudGFyZ2V0LmlkPT09J3N0YXRlJyl7ZmlsdGVyPWV2ZW50LnRhcmdldC52YWx1ZTtsaW1pdD0yNDtyZW5kZXIoKTt9Cn0pOwpm',
  'dW5jdGlvbiBvcGVuSW1wb3J0KCl7CiAgaWYoYWNjb3VudCE9PSdhZG1pbid8fCFwZW5kaW5nSW1wb3J0fHxkaWFsb2cub3BlbilyZXR1cm47CiAgdHJ5e2Vk',
  'aXQobnVsbCxwZW5kaW5nSW1wb3J0KTt9Y2F0Y2goZXJyb3Ipe2ZsYXNoKGVycm9yLm1lc3NhZ2UpO30KfQpnb29nbGUuc2NyaXB0LnVybC5nZXRMb2NhdGlv',
  'bihsb2NhdGlvbj0+ewogIGNvbnN0IHZhbHVlPWxvY2F0aW9uLmhhc2g7CiAgaWYoIXZhbHVlPy5zdGFydHNXaXRoKCdpbnN0cnVtZW50PScpfHx2YWx1ZS5s',
  'ZW5ndGg+ODAwMClyZXR1cm47CiAgdHJ5ewogICAgY29uc3QgZGF0YT1KU09OLnBhcnNlKGRlY29kZVVSSUNvbXBvbmVudCh2YWx1ZS5zbGljZSgnaW5zdHJ1',
  'bWVudD0nLmxlbmd0aCkpKTsKICAgIGlmKCFkYXRhfHx0eXBlb2YgZGF0YS5zb3VyY2VPcmRlcklkIT09J3N0cmluZyd8fHR5cGVvZiBkYXRhLmNvZGUhPT0n',
  'c3RyaW5nJ3x8dHlwZW9mIGRhdGEubmFtZSE9PSdzdHJpbmcnKXRocm93IEVycm9yKCfnmbrpgIHkvp3poLzjga7lvaLlvI/jgYznhKHlirnjgafjgZnjgIIn',
  'KTsKICAgIHBlbmRpbmdJbXBvcnQ9e3NvdXJjZU9yZGVySWQ6ZGF0YS5zb3VyY2VPcmRlcklkLGNvZGU6ZGF0YS5jb2RlLG5hbWU6ZGF0YS5uYW1lLHBsYXRm',
  'b3JtOmRhdGEucGxhdGZvcm0sbWV0aG9kOmRhdGEubWV0aG9kLHBob3RvVXJsOnNhZmVVcmwoZGF0YS5waG90b1VybCl9OwogICAgb3BlbkltcG9ydCgpOwog',
  'IH1jYXRjaChlcnJvcil7Zmxhc2goJ+alveWZqOeuoeeQhuOBi+OCieOBrueZuumAgeS+nemgvOOCkuiqreOBv+i+vOOCgeOBvuOBm+OCk+OBp+OBl+OBn+OA',
  'gicpO30KfSk7CmNvbnN0IHNhdmVkS2V5PXNlc3Npb25TdG9yYWdlLmdldEl0ZW0oJ3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5Jyk7CmlmKHNhdmVkS2V5KWF3',
  'YWl0IHNpZ25JbihzYXZlZEtleSk7CnNldEludGVydmFsKCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50LmFkZEV2',
  'ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48L2h0bWw+',
  'Cg=='
].join('');

