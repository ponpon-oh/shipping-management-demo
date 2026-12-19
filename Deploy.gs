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
function orderUpdate(key,version,input,operation) {
  const ctx=context_(key);
  const id=id_(input.id);
  return locked_(()=>{
    const record=find_(ctx.orders,id);
    if((record?.version??0)!==version)throw Error('別の端末でこの依頼が更新されました。同期してからやり直してください。');
    const old=record?.item;
    const action=input.state;
    let item;
    if(operation==='edit'){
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
    return result;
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
  'ZGluZzoxM3B4fX0NCi5waG90b3tmb250LXNpemU6Ljg3NXJlbTttYXJnaW46LTNweCAwIDhweH0ucGhvdG8gYXtjb2xvcjojMTI1NThjfS5jYXJkIGRldGFp',
  'bHMsZGV0YWlscy5jYXJke21hcmdpbi10b3A6MTJweH1zdW1tYXJ5e21pbi1oZWlnaHQ6MzhweDtjdXJzb3I6cG9pbnRlcjtmb250LXdlaWdodDo3MDB9DQoK',
  'LnBsYWNlc3tkaXNwbGF5OmZsZXg7ZmxleC13cmFwOndyYXA7Z2FwOjhweDttYXJnaW46MTJweCAwfS5wbGFjZXMgYnV0dG9ue2ZsZXg6bm9uZX0uY2F0YWxv',
  'Z3tsaXN0LXN0eWxlOm5vbmU7cGFkZGluZzowO21hcmdpbjowIDAgMTJweH0uY2F0YWxvZyBsaXtkaXNwbGF5OmZsZXg7YWxpZ24taXRlbXM6Y2VudGVyO2dh',
  'cDo4cHg7cGFkZGluZzo4cHggMDtib3JkZXItYm90dG9tOjFweCBzb2xpZCAjZGNlNGVhfS5jYXRhbG9nIGxpIHNwYW57ZmxleDoxO292ZXJmbG93LXdyYXA6',
  'YW55d2hlcmV9LnNldHRpbmdzLXJvdXRlc3ttYXJnaW4tdG9wOjEycHh9QG1lZGlhKG1heC13aWR0aDo3NjdweCl7LmNhcmRze2dyaWQtdGVtcGxhdGUtY29s',
  'dW1uczptaW5tYXgoMCwxZnIpfX0KI2NhcmRze2dyaWQtdGVtcGxhdGUtY29sdW1uczptaW5tYXgoMCwxZnIpfQ0KCltoaWRkZW5de2Rpc3BsYXk6bm9uZSFp',
  'bXBvcnRhbnR9I2xvZ2lue21heC13aWR0aDo0MDBweDttYXJnaW46MzBweCBhdXRvO2Rpc3BsYXk6Z3JpZDtnYXA6MTJweH0jc2hlbGwgLnRvb2xiYXJ7ZGlz',
  'cGxheTpmbGV4O2dhcDo4cHg7YWxpZ24taXRlbXM6Y2VudGVyO2ZsZXgtd3JhcDp3cmFwO21hcmdpbi1ib3R0b206MThweH08L3N0eWxlPjwvaGVhZD4KPGJv',
  'ZHk+PGhlYWRlcj48ZGl2IGNsYXNzPSJiYXIiPjxzdHJvbmcgY2xhc3M9ImJyYW5kIj7nmbrpgIHnrqHnkIY8L3N0cm9uZz48bmF2IGhpZGRlbiBhcmlhLWxh',
  'YmVsPSLnlLvpnaLliIfjgormm7/jgYgiPjxidXR0b24gaWQ9ImFkbWluIj7nrqHnkIbogIU8L2J1dHRvbj48YnV0dG9uIGlkPSJzZXR0aW5ncyI+6Kit5a6a',
  'PC9idXR0b24+PC9uYXY+PC9kaXY+PC9oZWFkZXI+CjxtYWluPjxmb3JtIGlkPSJsb2dpbiIgY2xhc3M9ImNhcmQiPjxoMT7nmbrpgIHnrqHnkIbjgavjg63j',
  'grDjgqTjg7M8L2gxPjxsYWJlbD7lkIjoqIDokYk8aW5wdXQgbmFtZT0ia2V5IiB0eXBlPSJwYXNzd29yZCIgYXV0b2NvbXBsZXRlPSJjdXJyZW50LXBhc3N3',
  'b3JkIiByZXF1aXJlZCBtYXhsZW5ndGg9IjY0Ij48L2xhYmVsPjxidXR0b24gdHlwZT0ic3VibWl0IiBjbGFzcz0icHJpbWFyeSI+44Ot44Kw44Kk44OzPC9i',
  'dXR0b24+PHAgcm9sZT0iYWxlcnQiIGNsYXNzPSJlcnJvciI+PC9wPjwvZm9ybT4KPHNlY3Rpb24gaWQ9InNoZWxsIiBoaWRkZW4+PGRpdiBjbGFzcz0idG9v',
  'bGJhciI+PHN0cm9uZyBpZD0iYWN0b3IiPjwvc3Ryb25nPjxidXR0b24gaWQ9InN5bmMiPuacgOaWsOOBq+OBmeOCizwvYnV0dG9uPjxidXR0b24gaWQ9Imxv',
  'Z291dCI+44Ot44Kw44Ki44Km44OIPC9idXR0b24+PHNwYW4gaWQ9InN5bmMtc3RhdHVzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9z',
  'cGFuPjwvZGl2PjxkaXYgaWQ9ImFwcCI+PC9kaXY+PC9zZWN0aW9uPjwvbWFpbj4KPGRpdiBpZD0ic3RhdHVzIiByb2xlPSJzdGF0dXMiPjwvZGl2PjxkaWFs',
  'b2cgaWQ9ImRpYWxvZyIgYXJpYS1sYWJlbGxlZGJ5PSJkaWFsb2ctdGl0bGUiPjwvZGlhbG9nPgo8c2NyaXB0IHR5cGU9Im1vZHVsZSI+Y29uc3Qgc3RvcmVz',
  'ID0gWyfjgrvjg5bjg7PjgqTjg6zjg5bjg7MnLCfjg5XjgqHjg5/jg6rjg7zjg57jg7zjg4gnLCfjg63jg7zjgr3jg7MnLCfjg53jgrnjg4jmipXlh70nXTsK',
  'Y29uc3QgcGxhdGZvcm1zID0gWyfjg6Hjg6vjgqvjg6onLCfjg6Hjg6vjgqvjg6pTaG9wcycsJ+ODpOODleOCquOCrycsJ+OBneOBruS7liddOwpjb25zdCBz',
  'dGF0ZXMgPSB7d2FpdGluZzon5qKx5YyF5b6F44GhJyxwYWNrZWQ6J+aiseWMhea4iOOBvycsZG9uZTon55m66YCB5riI44G/Jyxub3RpZmllZDon44OV44Oq',
  '44Oe44K144Kk44OI55m66YCB6YCa55+l5riI44G/JyxjYW5jZWxsZWQ6J+OCreODo+ODs+OCu+ODqyd9Owpjb25zdCBzdGF0dXNlcyA9IFsnd2FpdGluZycs',
  'J3BhY2tlZCcsJ2RvbmUnLCdub3RpZmllZCddOwpjb25zdCBpc1NoaXBwZWQgPSBpdGVtID0+IFsnZG9uZScsJ25vdGlmaWVkJ10uaW5jbHVkZXMoaXRlbS5z',
  'dGF0ZSk7CmNvbnN0IGlzT3BlbiA9IGl0ZW0gPT4gWyd3YWl0aW5nJywncGFja2VkJ10uaW5jbHVkZXMoaXRlbS5zdGF0ZSk7CgoKY29uc3QgYXBwID0gZG9j',
  'dW1lbnQucXVlcnlTZWxlY3RvcignI2FwcCcpOwpjb25zdCBkaWFsb2cgPSBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjZGlhbG9nJyk7CmNvbnN0IG5vdGlj',
  'ZSA9IGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNzdGF0dXMnKTsKY29uc3Qgcm9sZXMgPSBbJ2FkbWluJywnc2V0dGluZ3MnXTsKY29uc3QgZGF0ZSA9IG5l',
  'dyBJbnRsLkRhdGVUaW1lRm9ybWF0KCdqYS1KUCcse2RhdGVTdHlsZTonc2hvcnQnLHRpbWVTdHlsZTonc2hvcnQnfSk7CmxldCBpdGVtcz1bXSwgcm9sZT0n',
  'd29ya2VyJywgYWNjb3VudD1udWxsLCBrZXk9JycsIHNldHRpbmdzVmVyc2lvbj0wLCByZWZyZXNoSW5Qcm9ncmVzcz1mYWxzZSwgd3JpdGVTZXF1ZW5jZT0w',
  'OwpsZXQgZmlsdGVyID0gcm9sZSA9PT0gJ2FkbWluJyA/ICdhbGwnIDogJ29wZW4nLCBzdG9yZUZpbHRlciA9ICcnLCBxdWVyeSA9ICcnLCBsaW1pdCA9IDI0',
  'OwpsZXQgc2F2aW5nID0gZmFsc2UsIG5vdGljZVRpbWVyOwpjb25zdCBlc2MgPSB2YWx1ZSA9PiBTdHJpbmcodmFsdWUgPz8gJycpLnJlcGxhY2UoL1smPD4i',
  'J10vZywgYyA9PiAoeycmJzonJmFtcDsnLCc8JzonJmx0OycsJz4nOicmZ3Q7JywnIic6JyZxdW90OycsIiciOicmIzM5Oyd9W2NdKSk7CmNvbnN0IGJ0biA9',
  'IChhY3Rpb24sbGFiZWwsc3R5bGU9JycpID0+IGA8YnV0dG9uIHR5cGU9ImJ1dHRvbiIgZGF0YS1hY3Rpb249IiR7YWN0aW9ufSIgY2xhc3M9IiR7c3R5bGV9',
  'Ij4ke2xhYmVsfTwvYnV0dG9uPmA7CmNvbnN0IG9wdGlvbnMgPSAodmFsdWVzLGN1cnJlbnQpID0+IHZhbHVlcy5tYXAoKFt2YWx1ZSxsYWJlbF0pID0+IGA8',
  'b3B0aW9uIHZhbHVlPSIke2VzYyh2YWx1ZSl9IiAke3ZhbHVlPT09Y3VycmVudD8nc2VsZWN0ZWQnOicnfT4ke2VzYyhsYWJlbCl9PC9vcHRpb24+YCkuam9p',
  'bignJyk7CmNvbnN0IG5vcm1hbGl6ZSA9IHZhbHVlID0+IHZhbHVlLm5vcm1hbGl6ZSgnTkZLQycpLnRvTG93ZXJDYXNlKCk7CmNvbnN0IG5lZWRzUXIgPSBp',
  'dGVtID0+IGlzT3BlbihpdGVtKSAmJiBpdGVtLmZsb3cucXJCeSAhPT0gJ25vbmUnICYmICFpdGVtLnFyOwpjb25zdCBmaWx0ZXJzID0gewogIGFsbDpbJ+OB',
  'meOBueOBpicsICgpID0+IHRydWVdLG9wZW46WyfmnKrnmbrpgIHjgZnjgbnjgaYnLGlzT3Blbl0sCiAgd2FpdGluZzpbc3RhdGVzLndhaXRpbmcsaT0+aS5z',
  'dGF0ZT09PSd3YWl0aW5nJ10scGFja2VkOltzdGF0ZXMucGFja2VkLGk9Pmkuc3RhdGU9PT0ncGFja2VkJ10sCiAgZG9uZTpbc3RhdGVzLmRvbmUsaT0+aS5z',
  'dGF0ZT09PSdkb25lJ10sbm90aWZpZWQ6W3N0YXRlcy5ub3RpZmllZCxpPT5pLnN0YXRlPT09J25vdGlmaWVkJ10sCiAgcXI6WydRUuOCs+ODvOODieacqueZ',
  'u+mMsicsbmVlZHNRcl0sCiAgbm90aWZpY2F0aW9uOlsn55m66YCB6YCa55+l5pyq5Yem55CGJyxpPT5pLnN0YXRlPT09J2RvbmUnXSxjYW5jZWxsZWQ6W3N0',
  'YXRlcy5jYW5jZWxsZWQsaT0+aS5zdGF0ZT09PSdjYW5jZWxsZWQnXQp9Owpjb25zdCBwb3N0ID0gaXRlbSA9PiBpdGVtLnN0b3JlID09PSAn44Od44K544OI',
  '5oqV5Ye9JzsKY29uc3Qgc2FmZVVybCA9IHZhbHVlID0+IHsKICB0cnkge2NvbnN0IHVybD1uZXcgVVJMKHZhbHVlKTtyZXR1cm4gWydodHRwOicsJ2h0dHBz',
  'OiddLmluY2x1ZGVzKHVybC5wcm90b2NvbCk/dXJsLmhyZWY6Jyc7fQogIGNhdGNoe3JldHVybiAnJzt9Cn07CmNvbnN0IGJhZGdlcyA9IGl0ZW0gPT4gJzxz',
  'cGFuIGNsYXNzPSJiYWRnZSI+JysoaXRlbS5xcj8nUVLnmbvpjLLmuIjjgb8nOml0ZW0uZmxvdy5xckJ5PT09J25vbmUnPydRUuS4jeimgSc6J1FS5pyq55m7',
  '6YyyIMK3ICcrcXJSb2xlc1tpdGVtLmZsb3cucXJCeV0pKyc8L3NwYW4+JzsKY29uc3QgZGVmYXVsdHMgPSAoKSA9PiAoe3BsYWNlczpbLi4uc3RvcmVzXSxt',
  'ZXRob2RzOlsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJywn44KG44GG44OR44Kx44OD44OIJywn44KG44GG44OR44OD44KvJywn44KG',
  '44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddLGxvZzpbXX0pOwpjb25zdCBxclJvbGVzPXthZG1p',
  'bjon566h55CG6ICFJyx3b3JrZXI6J+eZuumAgeaLheW9k+iAhScsbm9uZTon55m76Yyy5LiN6KaBJ307CmNvbnN0IGRlZmF1bHRGbG93PXN0b3JlPT5zdG9y',
  'ZT09PSfjg53jgrnjg4jmipXlh70nP3txckJ5Oid3b3JrZXInLHBhY2s6ZmFsc2V9OntxckJ5OidhZG1pbicscGFjazp0cnVlfTsKY29uc3Qgd2l0aEZsb3c9',
  'aXRlbT0+KHsuLi5pdGVtLGZsb3c6aXRlbS5mbG93Pz97Li4uZGVmYXVsdEZsb3coaXRlbS5zdG9yZSksLi4uKGl0ZW0ucXJSZXF1aXJlZD09PWZhbHNlJiYh',
  'cG9zdChpdGVtKT97cXJCeTonbm9uZSd9Ont9KX19KTsKY29uc3QgZmxvd0xhYmVsPWZsb3c9PmZsb3cucGFjaz8n5qKx5YyF5riI44G/44KS57WM55SxJzon',
  '55u05o6l55m66YCB5riI44G/JzsKY29uc3QgZGVmYXVsdFJvdXRlcz0oKT0+WwogIFsn5a6F5oCl5L6/Jywn5a6F5oCl5L6/44Kz44Oz44OR44Kv44OIJ10s',
  'WyflroXmgKXkvr8nLCflroXmgKXkvr/jgrPjg7Pjg5Hjgq/jg4gnLCfjgobjgYbjg5HjgrHjg4Pjg4gnXSxbJ+OChuOBhuODkeOCseODg+ODiCcsJ+OChuOB',
  'huODkeODg+OCryddLFsn44KG44GG44OR44Kx44OD44OI44Od44K544OIJywn44KG44GG44OR44Kx44OD44OI44Od44K544OIbWluaSddCl0uZmxhdE1hcCgo',
  'bWV0aG9kcyxpbmRleCk9Pm1ldGhvZHMubWFwKG1ldGhvZD0+KHtzdG9yZTpzdG9yZXNbaW5kZXhdLG1ldGhvZCwuLi5kZWZhdWx0RmxvdyhzdG9yZXNbaW5k',
  'ZXhdKX0pKSk7CmxldCBwcmVmZXJlbmNlcz17Li4uZGVmYXVsdHMoKSxyb3V0ZXM6ZGVmYXVsdFJvdXRlcygpfTsKZnVuY3Rpb24gY2FyZChpdGVtKXsKICBj',
  'b25zdCBhY3Rpb25zID0gW107CiAgaWYoaXRlbS5mbG93LnFyQnk9PT1yb2xlJiYhWydub3RpZmllZCcsJ2NhbmNlbGxlZCddLmluY2x1ZGVzKGl0ZW0uc3Rh',
  'dGUpKWFjdGlvbnMucHVzaChidG4oJ3VwbG9hZCcsaXRlbS5xcj8nUVLjgpLlt67jgZfmm7/jgYgnOidRUuOCkueZu+mMsicpKTsKICBpZihpdGVtLnFyKSBh',
  'Y3Rpb25zLnB1c2goYnRuKCdxcicsJ1FS44Kz44O844OJ6KGo56S6Jyxyb2xlPT09J3dvcmtlcicmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8ncHJpbWFyeSc6',
  'JycpKTsKICBpZihyb2xlPT09J3dvcmtlcicpewogICAgaWYoaXRlbS5zdGF0ZT09PSd3YWl0aW5nJyYmaXRlbS5mbG93LnBhY2spIGFjdGlvbnMucHVzaChi',
  'dG4oJ3BhY2snLCfmorHljIXlrozkuoYnLCdwcmltYXJ5JykpOwogICAgaWYoaXRlbS5zdGF0ZT09PSdwYWNrZWQnfHwoIWl0ZW0uZmxvdy5wYWNrJiZpc09w',
  'ZW4oaXRlbSkpKSBhY3Rpb25zLnB1c2gobmVlZHNRcihpdGVtKSA/ICc8YnV0dG9uIGRpc2FibGVkPueZuumAgeWujOS6hu+8iFFS5pyq55m76Yyy77yJPC9i',
  'dXR0b24+JyA6IGJ0bignc2hpcCcsJ+eZuumAgeWujOS6hicsaXRlbS5xcj8nJzoncHJpbWFyeScpKTsKICB9ZWxzZSBpZihpdGVtLnN0YXRlIT09J2NhbmNl',
  'bGxlZCcpewogICAgYWN0aW9ucy5wdXNoKGJ0bignZWRpdCcsJ+e3qOmbhicpKTsKICAgIGlmKGl0ZW0uc3RhdGU9PT0nZG9uZScpIGFjdGlvbnMucHVzaChi',
  'dG4oJ25vdGlmeScsJ+eZuumAgemAmuefpea4iOOBv+OBq+OBmeOCiycsJ3ByaW1hcnknKSk7CiAgICBpZihpdGVtLnN0YXRlIT09J3dhaXRpbmcnKSBhY3Rp',
  'b25zLnB1c2goYnRuKCd1bmRvJywn54q25oWL44KS5oi744GZJykpOwogICAgaWYoaXNPcGVuKGl0ZW0pKSBhY3Rpb25zLnB1c2goYnRuKCdjYW5jZWwnLCfj',
  'gq3jg6Pjg7Pjgrvjg6snLCdkYW5nZXInKSk7CiAgfQogIHJldHVybiBgPGFydGljbGUgY2xhc3M9ImNhcmQiIGRhdGEtaWQ9IiR7aXRlbS5pZH0iPjxkaXYg',
  'Y2xhc3M9ImxpbmUiPjxzcGFuIGNsYXNzPSJiYWRnZSAke2l0ZW0uc3RhdGV9Ij4ke3N0YXRlc1tpdGVtLnN0YXRlXX08L3NwYW4+PHNwYW4gY2xhc3M9InN1',
  'YnRsZSI+JHtlc2MoaXRlbS5jb2RlKX08L3NwYW4+PC9kaXY+CiAgPGgyPiR7ZXNjKGl0ZW0ubmFtZSl9PC9oMj4ke3NhZmVVcmwoaXRlbS5waG90b1VybCk/',
  'YDxwIGNsYXNzPSJwaG90byI+PGEgaHJlZj0iJHtlc2Moc2FmZVVybChpdGVtLnBob3RvVXJsKSl9IiB0YXJnZXQ9Il9ibGFuayIgcmVsPSJub29wZW5lciBu',
  'b3JlZmVycmVyIj4ke2VzYyhzYWZlVXJsKGl0ZW0ucGhvdG9VcmwpKX08L2E+PC9wPmA6IiJ9PGRpdj4ke2VzYyhpdGVtLnN0b3JlKX0gwrcgJHtlc2MoaXRl',
  'bS5tZXRob2QpfTwvZGl2PjxkaXYgY2xhc3M9InN1YnRsZSI+JHtlc2MoaXRlbS5wbGF0Zm9ybSl9JHtpdGVtLmxvY2F0aW9uID8gYCDCtyDkv53nrqHloLTm',
  'iYAgJHtlc2MoaXRlbS5sb2NhdGlvbil9YCA6ICcnfTwvZGl2PgogICR7aXRlbS5pbnN0cnVjdGlvbnMgPyBgPHAgY2xhc3M9Imluc3RydWN0aW9ucyI+JHtl',
  'c2MoaXRlbS5pbnN0cnVjdGlvbnMpfTwvcD5gIDogJyd9PGRpdiBjbGFzcz0iYmFkZ2VzIj4ke2JhZGdlcyhpdGVtKX08L2Rpdj48ZGl2IGNsYXNzPSJhY3Rp',
  'b25zIj4ke2FjdGlvbnMuam9pbignJyl9PC9kaXY+PC9hcnRpY2xlPmA7Cn0KZnVuY3Rpb24gdmlzaWJsZUl0ZW1zKCl7cmV0dXJuIGl0ZW1zLmZpbHRlcihp',
  'dGVtPT5yb2xlPT09J2FkbWluJ3x8aXRlbS5zdGF0ZSE9PSdjYW5jZWxsZWQnKTt9CmZ1bmN0aW9uIHJlbmRlcigpewogIGZvcihjb25zdCBuYW1lIG9mIHJv',
  'bGVzKXsKICAgIGNvbnN0IHRhYj1kb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjJytuYW1lKTsKICAgIHRhYi5oaWRkZW49YWNjb3VudCE9PSdhZG1pbic7CiAg',
  'ICB0YWIuc2V0QXR0cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhyb2xlPT09bmFtZSkpOwogIH0KICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjYWN0',
  'b3InKS50ZXh0Q29udGVudD1hY2NvdW50PT09J2FkbWluJz8n566h55CG6ICFJzon55m66YCB5ouF5b2T6ICFJzsKICBpZihyb2xlPT09J3NldHRpbmdzJyl7',
  'cmVuZGVyU2V0dGluZ3MoKTtyZXR1cm47fQogIGNvbnN0IGNvdW50ZXJLZXlzID0gcm9sZT09PSdhZG1pbic/Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZScs',
  'J3FyJywnbm90aWZpY2F0aW9uJ106Wyd3YWl0aW5nJywncGFja2VkJywnZG9uZSddOwogIGNvbnN0IGZpbHRlcktleXMgPSByb2xlPT09J2FkbWluJz9bJ2Fs',
  'bCcsJ29wZW4nLC4uLmNvdW50ZXJLZXlzLCdub3RpZmllZCcsJ2NhbmNlbGxlZCddOlsnb3BlbicsLi4uY291bnRlcktleXNdOwogIGFwcC5pbm5lckhUTUwg',
  'PSBgPGRpdiBjbGFzcz0iaGVhZGluZyI+PGgxPiR7cm9sZT09PSdhZG1pbic/J+eZuumAgeeuoeeQhic6J+eZuumAgeOBmeOCi+WVhuWTgSd9PC9oMT4ke3Jv',
  'bGU9PT0nYWRtaW4nP2J0bignYWRkJywn77yLIOeZuumAgeS+nemgvOOCkui/veWKoCcsJ3ByaW1hcnknKTonJ308L2Rpdj4KICA8ZGl2IGNsYXNzPSJzdGF0',
  'cyI+JHtjb3VudGVyS2V5cy5tYXAoa2V5PT5gPGJ1dHRvbiBkYXRhLWFjdGlvbj0ic3RhdCIgZGF0YS1maWx0ZXI9IiR7a2V5fSIgYXJpYS1wcmVzc2VkPSIk',
  'e2ZpbHRlcj09PWtleX0iPiR7ZmlsdGVyc1trZXldWzBdfTxzdHJvbmc+JHt2aXNpYmxlSXRlbXMoKS5maWx0ZXIoZmlsdGVyc1trZXldWzFdKS5sZW5ndGh9',
  '5Lu2PC9zdHJvbmc+PC9idXR0b24+YCkuam9pbignJyl9PC9kaXY+CiAgPGRpdiBjbGFzcz0icGxhY2VzIiByb2xlPSJncm91cCIgYXJpYS1sYWJlbD0i55m6',
  '6YCB5YWIIj4ke1tbJycsJ+WFqOeZuumAgeWFiCddLC4uLlsuLi5uZXcgU2V0KFsuLi5wcmVmZXJlbmNlcy5wbGFjZXMsLi4uaXRlbXMubWFwKGk9Pmkuc3Rv',
  'cmUpXSldLm1hcCh2PT5bdix2XSldLm1hcCgoW3ZhbHVlLGxhYmVsXSk9Pic8YnV0dG9uIGRhdGEtYWN0aW9uPSJwbGFjZSIgZGF0YS1wbGFjZT0iJytlc2Mo',
  'dmFsdWUpKyciIGFyaWEtcHJlc3NlZD0iJysoc3RvcmVGaWx0ZXI9PT12YWx1ZSkrJyI+Jytlc2MobGFiZWwpKyc8L2J1dHRvbj4nKS5qb2luKCcnKX08L2Rp',
  'dj4KICA8ZGl2IGNsYXNzPSJmaWx0ZXJzIj48aW5wdXQgaWQ9InNlYXJjaCIgdHlwZT0ic2VhcmNoIiBhcmlhLWxhYmVsPSLllYblk4HlkI3jg7vllYblk4FJ',
  'ROOBp+aknOe0oiIgcGxhY2Vob2xkZXI9IuWVhuWTgeWQjeODu+WVhuWTgUlE44Gn5qSc57SiIiB2YWx1ZT0iJHtlc2MocXVlcnkpfSI+PHNlbGVjdCBpZD0i',
  'c3RhdGUiIGFyaWEtbGFiZWw9IueZuumAgeeKtuazgSI+JHtvcHRpb25zKGZpbHRlcktleXMubWFwKGtleT0+W2tleSxmaWx0ZXJzW2tleV1bMF1dKSxmaWx0',
  'ZXIpfTwvc2VsZWN0PjwvZGl2PgogIDxwIGlkPSJyZXN1bHRzIiBjbGFzcz0ic3VidGxlIiBhcmlhLWxpdmU9InBvbGl0ZSI+PC9wPjxkaXYgaWQ9ImNhcmRz',
  'IiBjbGFzcz0iY2FyZHMiPjwvZGl2PjxkaXYgaWQ9Im1vcmUiIGNsYXNzPSJ0b29scyI+PC9kaXY+CmA7CiAgcmVuZGVyQ2FyZHMoKTsKfQpmdW5jdGlvbiBy',
  'ZW5kZXJTZXR0aW5ncygpewogIGNvbnN0IG5hbWVzPShrZXksbGFiZWwpPT4nPHNlY3Rpb24gY2xhc3M9ImNhcmQiPjxoMj4nK2xhYmVsKyc8L2gyPjx1bCBj',
  'bGFzcz0iY2F0YWxvZyI+JytwcmVmZXJlbmNlc1trZXldLm1hcCgodmFsdWUsaSk9Pic8bGk+PHNwYW4+Jytlc2ModmFsdWUpKyc8L3NwYW4+JytzZXR0aW5n',
  'QnV0dG9uKCdlZGl0JyxrZXksaSwn5aSJ5pu0Jykrc2V0dGluZ0J1dHRvbignZGVsZXRlJyxrZXksaSwn5YmK6ZmkJykrJzwvbGk+Jykuam9pbignJykrJzwv',
  'dWw+JytzZXR0aW5nQnV0dG9uKCdlZGl0JyxrZXksLTEsJ+i/veWKoCcpKyc8L3NlY3Rpb24+JzsKICBjb25zdCByb3V0ZXM9cHJlZmVyZW5jZXMucm91dGVz',
  'Lm1hcCgocixpKT0+JzxsaT48c3Bhbj48c3Ryb25nPicrZXNjKHIuc3RvcmUpKycgwrcgJytlc2Moci5tZXRob2QpKyc8L3N0cm9uZz48YnI+UVLvvJonK3Fy',
  'Um9sZXNbci5xckJ5XSsnIO+8jyAnK2Zsb3dMYWJlbChyKSsnPC9zcGFuPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsaSwn5aSJ5pu0Jykrc2V0',
  'dGluZ0J1dHRvbignZGVsZXRlJywncm91dGVzJyxpLCfliYrpmaQnKSsnPC9saT4nKS5qb2luKCcnKTsKICBjb25zdCBsb2dzPXByZWZlcmVuY2VzLmxvZy5t',
  'YXAoZT0+JzxkaXYgY2xhc3M9ImVudHJ5Ij4nK2VzYyhkYXRlLmZvcm1hdChlLmF0KSkrJyDCtyAnK2VzYyhlLnRleHQpKyc8L2Rpdj4nKS5qb2luKCcnKTsK',
  'ICBhcHAuaW5uZXJIVE1MPSc8aDE+6Kit5a6aPC9oMT48ZGl2IGNsYXNzPSJjYXJkcyI+JytuYW1lcygncGxhY2VzJywn55m66YCB5aC05omAJykrbmFtZXMo',
  'J21ldGhvZHMnLCfnmbrpgIHmlrnms5UnKSsnPC9kaXY+PHNlY3Rpb24gY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48aDI+55m66YCB44Or44O844Or',
  'PC9oMj48cD7nmbrpgIHloLTmiYDjg7vmlrnms5XjgZTjgajjgatRUueZu+mMsuaLheW9k+OBqOmAsuOBv+aWueOCkuioreWumuOBl+OBvuOBmeOAgjwvcD48',
  'dWwgY2xhc3M9ImNhdGFsb2ciPicrcm91dGVzKyc8L3VsPicrc2V0dGluZ0J1dHRvbignZWRpdCcsJ3JvdXRlcycsLTEsJ+eZuumAgeODq+ODvOODq+OCkui/',
  'veWKoCcpKyc8L3NlY3Rpb24+PGRldGFpbHMgY2xhc3M9ImNhcmQgc2V0dGluZ3Mtcm91dGVzIj48c3VtbWFyeT7mk43kvZzjg63jgrDvvIgnK3ByZWZlcmVu',
  'Y2VzLmxvZy5sZW5ndGgrJ+S7tu+8iTwvc3VtbWFyeT4nKyhsb2dzfHwnPHA+5pON5L2c44Ot44Kw44Gv44GC44KK44G+44Gb44KT44CCPC9wPicpKyc8L2Rl',
  'dGFpbHM+JzsKfQpmdW5jdGlvbiBzZXR0aW5nQnV0dG9uKGFjdGlvbixrZXksaW5kZXgsbGFiZWwpewogIHJldHVybiAnPGJ1dHRvbiBkYXRhLWFjdGlvbj0i',
  'c2V0dGluZ3MtJythY3Rpb24rJyIgZGF0YS1rZXk9Iicra2V5KyciIGRhdGEtaW5kZXg9IicraW5kZXgrJyI+JytsYWJlbCsnPC9idXR0b24+JzsKfQpmdW5j',
  'dGlvbiB1cGRhdGVTZXR0aW5nKGJ1dHRvbil7CiAgY29uc3Qge2tleSxhY3Rpb259PWJ1dHRvbi5kYXRhc2V0OwogIGNvbnN0IGluZGV4PU51bWJlcihidXR0',
  'b24uZGF0YXNldC5pbmRleCksIGxpc3Q9cHJlZmVyZW5jZXNba2V5XSwgZW50cnk9bGlzdFtpbmRleF07CiAgY29uc3QgbGFiZWw9e3BsYWNlczon55m66YCB',
  '5aC05omAJyxtZXRob2RzOifnmbrpgIHmlrnms5UnLHJvdXRlczon55m66YCB44Or44O844OrJ31ba2V5XTsKICBjb25zdCBmaWVsZD1rZXk9PT0ncGxhY2Vz',
  'Jz8nc3RvcmUnOidtZXRob2QnOwogIGNvbnN0IHBlcnNpc3Q9KGNoYW5nZXMsdGV4dCk9PmNvbW1pdChpdGVtcyx0ZXh0LHRydWUsdGV4dCx7Li4ucHJlZmVy',
  'ZW5jZXMsLi4uY2hhbmdlc30pOwogIGlmKGFjdGlvbj09PSdzZXR0aW5ncy1kZWxldGUnKXsKICAgIGNvbnN0IHRpdGxlPWtleT09PSdyb3V0ZXMnP2VudHJ5',
  'LnN0b3JlKycgwrcgJytlbnRyeS5tZXRob2Q6ZW50cnk7CiAgICBjb25zdCBjaGFuZ2VzPXtba2V5XTpsaXN0LmZpbHRlcigoXyxpKT0+aSE9PWluZGV4KX07',
  'CiAgICBpZihrZXkhPT0ncm91dGVzJyljaGFuZ2VzLnJvdXRlcz1wcmVmZXJlbmNlcy5yb3V0ZXMuZmlsdGVyKHJvdXRlPT5yb3V0ZVtmaWVsZF0hPT1lbnRy',
  'eSk7CiAgICBjb25maXJtQWN0aW9uKGxhYmVsKyfjgpLliYrpmaQnLCc8cD4nK2VzYyh0aXRsZSkrJzwvcD48cD7mlrDopo/kvp3poLzjga7pgbjmip7ogqLj',
  'gajlr77lv5zjg6vjg7zjg6vjgYvjgonlpJbjgZfjgb7jgZnjgILnmbvpjLLmuIjjgb/jga7kvp3poLzjgavjga/kv53lrZjmmYLjga7oqK3lrprjgYzmrovj',
  'gorjgb7jgZnjgII8L3A+Jywn5YmK6Zmk44GZ44KLJywoKT0+cGVyc2lzdChjaGFuZ2VzLGxhYmVsKyfjgpLliYrpmaQg4oCUICcrdGl0bGUpKTsKICAgIHJl',
  'dHVybjsKICB9CiAgY29uc3QgcmVwbGFjZT12YWx1ZT0+aW5kZXg8MD9bLi4ubGlzdCx2YWx1ZV06bGlzdC5tYXAoKHYsaSk9Pmk9PT1pbmRleD92YWx1ZTp2',
  'KTsKICBpZihrZXk9PT0ncm91dGVzJyl7CiAgICBpZighcHJlZmVyZW5jZXMucGxhY2VzLmxlbmd0aHx8IXByZWZlcmVuY2VzLm1ldGhvZHMubGVuZ3RoKXRo',
  'cm93IEVycm9yKCflhYjjgavnmbrpgIHloLTmiYDjgajnmbrpgIHmlrnms5XjgpLnmbvpjLLjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGN1',
  'cnJlbnQ9ZW50cnk/P2RlZmF1bHRGbG93KHByZWZlcmVuY2VzLnBsYWNlc1swXSk7CiAgICBjb25zdCBmaWVsZHM9Zm9ybUZpZWxkcyhbWyfnmbrpgIHloLTm',
  'iYAnLCdzdG9yZScsZW50cnk/LnN0b3JlLHByZWZlcmVuY2VzLnBsYWNlc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLGVudHJ5Py5tZXRob2QscHJlZmVy',
  'ZW5jZXMubWV0aG9kc11dKTsKICAgIHNob3coZW50cnk/J+eZuumAgeODq+ODvOODq+OCkuWkieabtCc6J+eZuumAgeODq+ODvOODq+OCkui/veWKoCcsJzxm',
  'b3JtPicrZmllbGRzKyc8bGFiZWw+UVLnmbvpjLLmi4XlvZM8c2VsZWN0IG5hbWU9InFyQnkiPicrb3B0aW9ucyhPYmplY3QuZW50cmllcyhxclJvbGVzKSxj',
  'dXJyZW50LnFyQnkpKyc8L3NlbGVjdD48L2xhYmVsPjxsYWJlbD7jgrnjg4bjg7zjgr/jgrnjga7pgLLjgb/mlrk8c2VsZWN0IG5hbWU9InBhY2siPicrb3B0',
  'aW9ucyhbWyd5ZXMnLCfmorHljIXlvoXjgaEg4oaSIOaiseWMhea4iOOBvyDihpIg55m66YCB5riI44G/J10sWydubycsJ+aiseWMheW+heOBoSDihpIg55m6',
  '6YCB5riI44G/J11dLGN1cnJlbnQucGFjaz8neWVzJzonbm8nKSsnPC9zZWxlY3Q+PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJt',
  'aXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICAgIGhhbmRsZUZvcm0oZm9ybT0+ewogICAgICBjb25zdCB2YWx1ZXM9T2JqZWN0LmZyb21F',
  'bnRyaWVzKG5ldyBGb3JtRGF0YShmb3JtKSk7CiAgICAgIGlmKGxpc3Quc29tZSgocixpKT0+aSE9PWluZGV4JiZyLnN0b3JlPT09dmFsdWVzLnN0b3JlJiZy',
  'Lm1ldGhvZD09PXZhbHVlcy5tZXRob2QpKXRocm93IEVycm9yKCfjgZPjga7ntYTjgb/lkIjjgo/jgZvjga/jgZnjgafjgavnmbvpjLLjgZXjgozjgabjgYTj',
  'gb7jgZnjgIInKTsKICAgICAgY29uc3Qgcm91dGU9ey4uLnZhbHVlcyxwYWNrOnZhbHVlcy5wYWNrPT09J3llcyd9OwogICAgICByZXR1cm4gcGVyc2lzdCh7',
  'cm91dGVzOnJlcGxhY2Uocm91dGUpfSwn55m66YCB44Or44O844Or44KS5L+d5a2YIOKAlCAnK3JvdXRlLnN0b3JlKycgwrcgJytyb3V0ZS5tZXRob2QpOwog',
  'ICAgfSk7CiAgICByZXR1cm47CiAgfQogIHNob3cobGFiZWwrKGVudHJ5PyfjgpLlpInmm7QnOifjgpLov73liqAnKSwnPGZvcm0+PGxhYmVsPicrbGFiZWwr',
  'JzxpbnB1dCBuYW1lPSJ2YWx1ZSIgdmFsdWU9IicrZXNjKGVudHJ5KSsnIiByZXF1aXJlZCBtYXhsZW5ndGg9IjEwMCI+PC9sYWJlbD48YnV0dG9uIGNsYXNz',
  'PSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT4nKTsKICBoYW5kbGVGb3JtKGZvcm09PnsKICAgIGNvbnN0IHZh',
  'bHVlPWZvcm0uZWxlbWVudHMudmFsdWUudmFsdWUudHJpbSgpOwogICAgaWYoIXZhbHVlfHxsaXN0LnNvbWUoKHYsaSk9PmkhPT1pbmRleCYmdj09PXZhbHVl',
  'KSl0aHJvdyBFcnJvcign5pyq55m76Yyy44Gu5ZCN56ew44KS5YWl5Yqb44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCByb3V0ZXM9ZW50cnk/',
  'cHJlZmVyZW5jZXMucm91dGVzLm1hcChyPT5yW2ZpZWxkXT09PWVudHJ5P3suLi5yLFtmaWVsZF06dmFsdWV9OnIpOnByZWZlcmVuY2VzLnJvdXRlczsKICAg',
  'IHJldHVybiBwZXJzaXN0KHtba2V5XTpyZXBsYWNlKHZhbHVlKSxyb3V0ZXN9LGxhYmVsKyfjgpLkv53lrZgg4oCUICcrdmFsdWUpOwogIH0pOwp9CgpmdW5j',
  'dGlvbiByZW5kZXJDYXJkcygpewogIGNvbnN0IHNlYXJjaCA9IG5vcm1hbGl6ZShxdWVyeS50cmltKCkpOwogIGNvbnN0IGZvdW5kID0gdmlzaWJsZUl0ZW1z',
  'KCkuZmlsdGVyKGl0ZW09PmZpbHRlcnNbZmlsdGVyXVsxXShpdGVtKSYmKCFzdG9yZUZpbHRlcnx8c3RvcmVGaWx0ZXI9PT1pdGVtLnN0b3JlKSYmbm9ybWFs',
  'aXplKGl0ZW0uY29kZSsnICcraXRlbS5uYW1lKS5pbmNsdWRlcyhzZWFyY2gpKTsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjcmVzdWx0cycpLnRleHRD',
  'b250ZW50ID0gZm91bmQubGVuZ3RoKyfku7YnOwogIGRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNjYXJkcycpLmlubmVySFRNTCA9IGZvdW5kLnNsaWNlKDAs',
  'bGltaXQpLm1hcChjYXJkKS5qb2luKCcnKSB8fCAnPHAgY2xhc3M9ImVtcHR5Ij7oqbLlvZPjgZnjgovllYblk4Hjga/jgYLjgorjgb7jgZvjgpPjgII8L3A+',
  'JzsKICBkb2N1bWVudC5xdWVyeVNlbGVjdG9yKCcjbW9yZScpLmlubmVySFRNTCA9IGZvdW5kLmxlbmd0aD5saW1pdCA/IGJ0bignbW9yZScsYOOCguOBo+OB',
  'qOihqOekuu+8iOaui+OCiiAke2ZvdW5kLmxlbmd0aC1saW1pdH3ku7bvvIlgKSA6ICcnOwp9CmZ1bmN0aW9uIGZsYXNoKHRleHQpewogIG5vdGljZS50ZXh0',
  'Q29udGVudD10ZXh0OwogIGNsZWFyVGltZW91dChub3RpY2VUaW1lcik7CiAgbm90aWNlVGltZXI9c2V0VGltZW91dCgoKT0+bm90aWNlLnRleHRDb250ZW50',
  'PScnLDMzMDApOwp9CmZ1bmN0aW9uIHNob3codGl0bGUsYm9keSl7CiAgY29uc3Qgb3BlbiA9IGRpYWxvZy5vcGVuOwogIGRpYWxvZy5pbm5lckhUTUw9YDxk',
  'aXYgY2xhc3M9ImhlYWRpbmciPjxoMiBpZD0iZGlhbG9nLXRpdGxlIj4ke3RpdGxlfTwvaDI+JHtidG4oJ2Nsb3NlJywn6ZaJ44GY44KLJyl9PC9kaXY+JHti',
  'b2R5fTxwIGNsYXNzPSJlcnJvciIgcm9sZT0iYWxlcnQiPjwvcD5gOwogIGlmKCFvcGVuKSBkaWFsb2cuc2hvd01vZGFsKCk7Cn0KZnVuY3Rpb24gaXRlbUlu',
  'Zm8oaXRlbSl7cmV0dXJuIGA8cD4ke2VzYyhpdGVtLm5hbWUpfSDCtyAke2VzYyhpdGVtLmNvZGUpfTxicj4ke2VzYyhpdGVtLnN0b3JlKX08L3A+YDt9CmZ1',
  'bmN0aW9uIGZvcm1GaWVsZHMoZmllbGRzKXtyZXR1cm4gZmllbGRzLm1hcCgoW2xhYmVsLG5hbWUsdmFsdWUsY2hvaWNlc10pPT5gPGxhYmVsPiR7bGFiZWx9',
  'JHtjaG9pY2VzP2A8c2VsZWN0IG5hbWU9IiR7bmFtZX0iPiR7b3B0aW9ucyhjaG9pY2VzLm1hcChzPT5bcyxzXSksdmFsdWUpfTwvc2VsZWN0PmA6YDxpbnB1',
  'dCBuYW1lPSIke25hbWV9IiB2YWx1ZT0iJHtlc2ModmFsdWUpfSIgbWF4bGVuZ3RoPSIke25hbWU9PT0ncGhvdG9VcmwnPzIwNDg6MTAwfSIgJHtbJ2NvZGUn',
  'LCduYW1lJywnbWV0aG9kJ10uaW5jbHVkZXMobmFtZSk/J3JlcXVpcmVkJzonJ30+YH08L2xhYmVsPmApLmpvaW4oJycpO30KZnVuY3Rpb24gZWRpdChpdGVt',
  'KXsKICBjb25zdCB4PWl0ZW18fHt9OwogIGlmKCFpdGVtJiYhcHJlZmVyZW5jZXMucm91dGVzLmxlbmd0aCl0aHJvdyBFcnJvcign5YWI44Gr6Kit5a6a44Gn',
  '55m66YCB44Or44O844Or44KS55m76Yyy44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgY29uc3QgbG9jYXRpb25zPVsuLi5uZXcgU2V0KFsuLi5wcmVmZXJl',
  'bmNlcy5yb3V0ZXMubWFwKHI9PnIuc3RvcmUpLC4uLih4LnN0b3JlP1t4LnN0b3JlXTpbXSldKV07CiAgc2hvdyhpdGVtPyfnmbrpgIHkvp3poLzjgpLnt6jp',
  'm4YnOifnmbrpgIHkvp3poLzjgpLov73liqAnLGA8Zm9ybSBpZD0iZWRpdC1mb3JtIj4KICAke2Zvcm1GaWVsZHMoW1sn5ZWG5ZOBSUQnLCdjb2RlJyx4LmNv',
  'ZGVdLFsn5ZWG5ZOB5ZCNJywnbmFtZScseC5uYW1lXSxbJ+iyqeWjsuWFiCcsJ3BsYXRmb3JtJyx4LnBsYXRmb3JtPz9wbGF0Zm9ybXNbMF0scGxhdGZvcm1z',
  'XSxbJ+eZuumAgeWgtOaJgCcsJ3N0b3JlJyx4LnN0b3JlLGxvY2F0aW9uc10sWyfnmbrpgIHmlrnms5UnLCdtZXRob2QnLHgubWV0aG9kLFtdXSxbJ+WVhuWT',
  'geWGmeecn1VSTO+8iOS7u+aEj++8iScsJ3Bob3RvVXJsJyx4LnBob3RvVXJsXSxbJ+S/neeuoeWgtOaJgO+8iOS7u+aEj++8iScsJ2xvY2F0aW9uJyx4Lmxv',
  'Y2F0aW9uXV0pfQogIDxwIGlkPSJmbG93LXByZXZpZXciIGNsYXNzPSJzdWJ0bGUiPjwvcD4KICA8bGFiZWw+55m66YCB44Oh44Oi77yI5Lu75oSP77yJPHRl',
  'eHRhcmVhIG5hbWU9Imluc3RydWN0aW9ucyIgbWF4bGVuZ3RoPSIxMDAwIiByb3dzPSIyIj4ke2VzYyh4Lmluc3RydWN0aW9ucyl9PC90ZXh0YXJlYT48L2xh',
  'YmVsPgogIDxidXR0b24gY2xhc3M9InByaW1hcnkiIHR5cGU9InN1Ym1pdCI+5L+d5a2Y44GZ44KLPC9idXR0b24+PC9mb3JtPmApOwogIGNvbnN0IHBsYWNl',
  'PWRpYWxvZy5xdWVyeVNlbGVjdG9yKCdbbmFtZT1zdG9yZV0nKTsKICBjb25zdCBtZXRob2Q9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tuYW1lPW1ldGhvZF0n',
  'KTsKICBjb25zdCBzZWxlY3RlZEZsb3c9KCk9Pml0ZW0mJnBsYWNlLnZhbHVlPT09aXRlbS5zdG9yZSYmbWV0aG9kLnZhbHVlPT09aXRlbS5tZXRob2Q/aXRl',
  'bS5mbG93OnByZWZlcmVuY2VzLnJvdXRlcy5maW5kKHI9PnIuc3RvcmU9PT1wbGFjZS52YWx1ZSYmci5tZXRob2Q9PT1tZXRob2QudmFsdWUpOwogIGNvbnN0',
  'IHNob3dGbG93PSgpPT57Y29uc3QgZmxvdz1zZWxlY3RlZEZsb3coKTtkaWFsb2cucXVlcnlTZWxlY3RvcignI2Zsb3ctcHJldmlldycpLnRleHRDb250ZW50',
  'PWZsb3c/J1FS77yaJytxclJvbGVzW2Zsb3cucXJCeV0rJyDvvI8gJytmbG93TGFiZWwoZmxvdyk6Jyc7fTsKICBjb25zdCB1cGRhdGVNZXRob2RzPSgpPT57',
  'CiAgICBjb25zdCBjaG9pY2VzPXByZWZlcmVuY2VzLnJvdXRlcy5maWx0ZXIocj0+ci5zdG9yZT09PXBsYWNlLnZhbHVlKS5tYXAocj0+ci5tZXRob2QpOwog',
  'ICAgaWYoaXRlbSYmaXRlbS5zdG9yZT09PXBsYWNlLnZhbHVlKWNob2ljZXMucHVzaChpdGVtLm1ldGhvZCk7CiAgICBtZXRob2QuaW5uZXJIVE1MPW9wdGlv',
  'bnMoWy4uLm5ldyBTZXQoY2hvaWNlcyldLm1hcCh2PT5bdix2XSksaXRlbT8uc3RvcmU9PT1wbGFjZS52YWx1ZT9pdGVtLm1ldGhvZDp1bmRlZmluZWQpOwog',
  'ICAgc2hvd0Zsb3coKTsKICB9OwogIHBsYWNlLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsdXBkYXRlTWV0aG9kcyk7CiAgbWV0aG9kLmFkZEV2ZW50TGlz',
  'dGVuZXIoJ2NoYW5nZScsc2hvd0Zsb3cpOwogIGlmKGl0ZW0mJiFpc09wZW4oaXRlbSkpe3BsYWNlLmRpc2FibGVkPXRydWU7bWV0aG9kLmRpc2FibGVkPXRy',
  'dWU7fQogIHVwZGF0ZU1ldGhvZHMoKTsKICBoYW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IHZhbHVlcz1PYmplY3QuZnJvbUVudHJpZXMoWy4u',
  'Lm5ldyBGb3JtRGF0YShmb3JtKV0ubWFwKChba2V5LHZhbHVlXSk9PltrZXksdmFsdWUudHJpbSgpXSkpOwogICAgdmFsdWVzLnN0b3JlPXBsYWNlLnZhbHVl',
  'O3ZhbHVlcy5tZXRob2Q9bWV0aG9kLnZhbHVlOwogICAgaWYoIXZhbHVlcy5jb2RlfHwhdmFsdWVzLm5hbWV8fCF2YWx1ZXMubWV0aG9kKSB0aHJvdyBFcnJv',
  'cign5ZWG5ZOBSUTjg7vllYblk4HlkI3jg7vnmbrpgIHmlrnms5XjgpLlhaXlipvjgZfjgabjgY/jgaDjgZXjgYTjgIInKTsKICAgIGNvbnN0IGZsb3c9c2Vs',
  'ZWN0ZWRGbG93KCk7CiAgICBpZighZmxvdyl0aHJvdyBFcnJvcign6YG45oqe44GX44Gf57WE44G/5ZCI44KP44Gb44Gu55m66YCB44Or44O844Or44KS6Kit',
  '5a6a44GX44Gm44GP44Gg44GV44GE44CCJyk7CiAgICB2YWx1ZXMuZmxvdz17cXJCeTpmbG93LnFyQnkscGFjazpmbG93LnBhY2t9OwogICAgaWYodmFsdWVz',
  'LnBob3RvVXJsJiYhc2FmZVVybCh2YWx1ZXMucGhvdG9VcmwpKXRocm93IEVycm9yKCflhpnnnJ9VUkzjga8gaHR0cDovLyDjgb7jgZ/jga8gaHR0cHM6Ly8g',
  '44Gn5aeL44KB44Gm44GP44Gg44GV44GE44CCJyk7CiAgICBjb25zdCBjaGFuZ2VkUm91dGU9aXRlbSYmKGl0ZW0uc3RvcmUhPT12YWx1ZXMuc3RvcmV8fGl0',
  'ZW0ubWV0aG9kIT09dmFsdWVzLm1ldGhvZCk7CiAgICBjb25zdCBuZXh0PWl0ZW0gPyB7Li4uaXRlbSwuLi52YWx1ZXMscXI6Y2hhbmdlZFJvdXRlP251bGw6',
  'aXRlbS5xcixzdGF0ZTpjaGFuZ2VkUm91dGUmJml0ZW0uc3RhdGU9PT0ncGFja2VkJz8nd2FpdGluZyc6aXRlbS5zdGF0ZX0gOiB7Li4udmFsdWVzLGlkOmNy',
  'eXB0by5yYW5kb21VVUlEKCksY3JlYXRlZDpEYXRlLm5vdygpLHN0YXRlOid3YWl0aW5nJyxxcjpudWxsfTsKICAgIGF3YWl0IHB1dChuZXh0LGl0ZW0/J+eZ',
  'uumAgeS+nemgvOOCkuabtOaWsOOBl+OBvuOBl+OBnyc6J+eZuumAgeS+nemgvOOCkui/veWKoOOBl+OBvuOBl+OBnycsJ2VkaXQnKTsKICAgIGlmKCFpdGVt',
  'KXtmaWx0ZXI9J2FsbCc7c3RvcmVGaWx0ZXI9Jyc7cXVlcnk9Jyc7bGltaXQ9MjQ7cmVuZGVyKCk7fQogIH0pOwp9CmZ1bmN0aW9uIGhhbmRsZUZvcm0oaGFu',
  'ZGxlcil7CiAgY29uc3QgZm9ybT1kaWFsb2cucXVlcnlTZWxlY3RvcignZm9ybScpOwogIGZvcm0uYWRkRXZlbnRMaXN0ZW5lcignc3VibWl0Jyxhc3luYyBl',
  'dmVudD0+ewogICAgZXZlbnQucHJldmVudERlZmF1bHQoKTsKICAgIGlmKHNhdmluZylyZXR1cm47CiAgICBjb25zdCBzdWJtaXQ9Zm9ybS5xdWVyeVNlbGVj',
  'dG9yKCdidXR0b25bdHlwZT1zdWJtaXRdJyk7CiAgICBzdWJtaXQuZGlzYWJsZWQ9dHJ1ZTsKICAgIGRpYWxvZy5xdWVyeVNlbGVjdG9yKCcuZXJyb3InKS50',
  'ZXh0Q29udGVudD0nJzsKICAgIHRyeXthd2FpdCBoYW5kbGVyKGZvcm0pO31jYXRjaChlcnJvcil7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJy5lcnJvcicpLnRl',
  'eHRDb250ZW50PWVycm9yLm1lc3NhZ2V8fCfmk43kvZzjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInO30KICAgIGZpbmFsbHl7c3VibWl0LmRpc2FibGVkPWZh',
  'bHNlO30KICB9KTsKfQpmdW5jdGlvbiBjYWxsKG1ldGhvZCwuLi5hcmdzKXsKICByZXR1cm4gbmV3IFByb21pc2UoKHJlc29sdmUscmVqZWN0KT0+ewogICAg',
  'Z29vZ2xlLnNjcmlwdC5ydW4ud2l0aFN1Y2Nlc3NIYW5kbGVyKHJlc29sdmUpLndpdGhGYWlsdXJlSGFuZGxlcihlcnJvcj0+cmVqZWN0KEVycm9yKGVycm9y',
  'Lm1lc3NhZ2V8fCfpgJrkv6HjgavlpLHmlZfjgZfjgb7jgZfjgZ/jgIInKSkpW21ldGhvZF0oa2V5LC4uLmFyZ3MpOwogIH0pOwp9CmZ1bmN0aW9uIGRpZFNh',
  'dmUodGV4dCl7CiAgaWYoZGlhbG9nLm9wZW4pZGlhbG9nLmNsb3NlKCk7CiAgcmVuZGVyKCk7CiAgZmxhc2godGV4dCk7Cn0KYXN5bmMgZnVuY3Rpb24gdXBk',
  'YXRpbmcodGFzayl7CiAgc2F2aW5nPXRydWU7d3JpdGVTZXF1ZW5jZSsrOwogIHRyeXthd2FpdCB0YXNrKCk7fWZpbmFsbHl7c2F2aW5nPWZhbHNlO30KfQph',
  'c3luYyBmdW5jdGlvbiBjb21taXQobmV4dCx0ZXh0LGNsb3NlPXRydWUsZW50cnk9Jycsc2V0dGluZ3M9cHJlZmVyZW5jZXMpewogIGF3YWl0IHVwZGF0aW5n',
  'KGFzeW5jKCk9PnsKICAgIGNvbnN0IHJlc3BvbnNlPWF3YWl0IGNhbGwoJ3NldHRpbmdzVXBkYXRlJyxzZXR0aW5nc1ZlcnNpb24se3BsYWNlczpzZXR0aW5n',
  'cy5wbGFjZXMsbWV0aG9kczpzZXR0aW5ncy5tZXRob2RzLHJvdXRlczpzZXR0aW5ncy5yb3V0ZXN9KTsKICAgIHNldHRpbmdzVmVyc2lvbj1yZXNwb25zZS52',
  'ZXJzaW9uOwogICAgcHJlZmVyZW5jZXM9ey4uLnByZWZlcmVuY2VzLC4uLnJlc3BvbnNlLnNldHRpbmdzLGxvZzpbe2F0OkRhdGUubm93KCksdGV4dH0sLi4u',
  'cHJlZmVyZW5jZXMubG9nXX07CiAgICBpZihjbG9zZSlkaWRTYXZlKHRleHQpOwogIH0pOwp9CmZ1bmN0aW9uIGFjY2VwdEl0ZW0oaXRlbSx0ZXh0KXsKICBp',
  'dGVtcz1baXRlbSwuLi5pdGVtcy5maWx0ZXIoaT0+aS5pZCE9PWl0ZW0uaWQpXS5zb3J0KChhLGIpPT5iLmNyZWF0ZWQtYS5jcmVhdGVkKTsKICBkaWRTYXZl',
  'KHRleHQpOwp9CmFzeW5jIGZ1bmN0aW9uIHB1dChpdGVtLHRleHQsb3BlcmF0aW9uPSd0cmFuc2l0aW9uJyl7CiAgYXdhaXQgdXBkYXRpbmcoYXN5bmMoKT0+',
  'YWNjZXB0SXRlbShhd2FpdCBjYWxsKCdvcmRlclVwZGF0ZScsaXRlbS52ZXJzaW9uPz8wLGl0ZW0sb3BlcmF0aW9uKSx0ZXh0KSk7Cn0KZnVuY3Rpb24gY29u',
  'ZmlybUFjdGlvbih0aXRsZSxib2R5LGxhYmVsLGhhbmRsZXIpewogIHNob3codGl0bGUsYDxmb3JtPjxkaXY+JHtib2R5fTwvZGl2PjxidXR0b24gdHlwZT0i',
  'c3VibWl0IiBjbGFzcz0icHJpbWFyeSI+JHtsYWJlbH08L2J1dHRvbj48L2Zvcm0+YCk7CiAgaGFuZGxlRm9ybShoYW5kbGVyKTsKfQpmdW5jdGlvbiB1cGxv',
  'YWQoaXRlbSl7CiAgc2hvdyhpdGVtLmZsb3cucXJCeT09PSd3b3JrZXInPyfnrqHnkIbogIXjgavmuKHjgZlRUuOCkueZu+mMsic6J+eZuumAgeaLheW9k+iA',
  'heOBq+a4oeOBmVFS44KS55m76YyyJyxgJHtpdGVtSW5mbyhpdGVtKX08Zm9ybT48bGFiZWw+UVLnlLvlg4/vvIhQTkfvvI9KUEVH77yPV2ViUOODuzUgTULj',
  'gb7jgafvvIk8aW5wdXQgdHlwZT0iZmlsZSIgbmFtZT0iaW1hZ2UiIGFjY2VwdD0iaW1hZ2UvcG5nLGltYWdlL2pwZWcsaW1hZ2Uvd2VicCIgcmVxdWlyZWQ+',
  'PC9sYWJlbD48YnV0dG9uIGNsYXNzPSJwcmltYXJ5IiB0eXBlPSJzdWJtaXQiPueUu+WDj+OCkuS/neWtmOOBmeOCizwvYnV0dG9uPjwvZm9ybT5gKTsKICBo',
  'YW5kbGVGb3JtKGFzeW5jIGZvcm09PnsKICAgIGNvbnN0IGZpbGU9Zm9ybS5lbGVtZW50cy5pbWFnZS5maWxlc1swXTsKICAgIGlmKCFmaWxlfHwhWydpbWFn',
  'ZS9wbmcnLCdpbWFnZS9qcGVnJywnaW1hZ2Uvd2VicCddLmluY2x1ZGVzKGZpbGUudHlwZSl8fGZpbGUuc2l6ZT41MDAwMDAwKSB0aHJvdyBFcnJvcignNSBN',
  'QuS7peS4i+OBrlBOR+OAgUpQRUfjgIFXZWJQ55S75YOP44KS6YG444KT44Gn44GP44Gg44GV44GE44CCJyk7CiAgICB0cnl7Y29uc3QgYml0bWFwPWF3YWl0',
  'IGNyZWF0ZUltYWdlQml0bWFwKGZpbGUpO2JpdG1hcC5jbG9zZSgpO30KICAgIGNhdGNoe3Rocm93IEVycm9yKCfnlLvlg4/jgpLplovjgZHjgb7jgZvjgpPj',
  'gafjgZfjgZ/jgILliKXjga7nlLvlg4/jgpLpgbjjgpPjgafjgY/jgaDjgZXjgYTjgIInKTt9CiAgICBhd2FpdCB1cGRhdGluZyhhc3luYygpPT57CiAgICAg',
  'IGNvbnN0IGJhc2U2ND1hd2FpdCBuZXcgUHJvbWlzZSgocmVzb2x2ZSxyZWplY3QpPT57CiAgICAgICAgY29uc3QgcmVhZGVyPW5ldyBGaWxlUmVhZGVyKCk7',
  'CiAgICAgICAgcmVhZGVyLm9ubG9hZD0oKT0+cmVzb2x2ZShTdHJpbmcocmVhZGVyLnJlc3VsdCkuc3BsaXQoJywnKVsxXSk7CiAgICAgICAgcmVhZGVyLm9u',
  'ZXJyb3I9KCk9PnJlamVjdChFcnJvcign55S75YOP44KS6Kqt44G/6L6844KB44G+44Gb44KT44Gn44GX44Gf44CCJykpOwogICAgICAgIHJlYWRlci5yZWFk',
  'QXNEYXRhVVJMKGZpbGUpOwogICAgICB9KTsKICAgICAgYWNjZXB0SXRlbShhd2FpdCBjYWxsKCdxclVwbG9hZCcsaXRlbS5pZCxpdGVtLnZlcnNpb24sZmls',
  'ZS50eXBlLGJhc2U2NCksJ1FS55S75YOP44KS5L+d5a2Y44GX44G+44GX44GfJyk7CiAgICB9KTsKICB9KTsKfQphc3luYyBmdW5jdGlvbiBpbWFnZShpdGVt',
  'KXsKICBzaG93KCfnmbrpgIHnlKhRUuOCs+ODvOODiScsaXRlbUluZm8oaXRlbSkrJzxwIHJvbGU9InN0YXR1cyI+55S75YOP44KS6Kqt44G/6L6844G/5Lit',
  '4oCmPC9wPicpOwogIGNvbnN0IGhlYWRpbmc9ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJyNkaWFsb2ctdGl0bGUnKTsKICB0cnl7CiAgICBjb25zdCByZXN1bHQ9',
  'YXdhaXQgY2FsbCgncXJSZWFkJyxpdGVtLmlkKTsKICAgIGlmKCFkaWFsb2cub3Blbnx8IWhlYWRpbmcuaXNDb25uZWN0ZWQpcmV0dXJuOwogICAgaWYoIVsn',
  'aW1hZ2UvcG5nJywnaW1hZ2UvanBlZycsJ2ltYWdlL3dlYnAnXS5pbmNsdWRlcyhyZXN1bHQubWltZSkpdGhyb3cgRXJyb3IoJ+eUu+WDj+W9ouW8j+OBjOat',
  'o+OBl+OBj+OBguOCiuOBvuOBm+OCk+OAgicpOwogICAgY29uc3QgaW1nPWRvY3VtZW50LmNyZWF0ZUVsZW1lbnQoJ2ltZycpOwogICAgaW1nLmFsdD0n55m6',
  '6YCB55SoUVLjgrPjg7zjg4knOwogICAgaW1nLnNyYz0nZGF0YTonK3Jlc3VsdC5taW1lKyc7YmFzZTY0LCcrcmVzdWx0LmJhc2U2NDsKICAgIGRpYWxvZy5x',
  'dWVyeVNlbGVjdG9yKCdbcm9sZT1zdGF0dXNdJykucmVwbGFjZVdpdGgoaW1nKTsKICB9Y2F0Y2goZXJyb3IpewogICAgaWYoaGVhZGluZy5pc0Nvbm5lY3Rl',
  'ZCl7ZGlhbG9nLnF1ZXJ5U2VsZWN0b3IoJ1tyb2xlPXN0YXR1c10nKS50ZXh0Q29udGVudD0nJztkaWFsb2cucXVlcnlTZWxlY3RvcignLmVycm9yJykudGV4',
  'dENvbnRlbnQ9ZXJyb3IubWVzc2FnZTt9CiAgfQp9CmRpYWxvZy5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsZXZlbnQ9PntpZihldmVudC50YXJnZXQuY2xv',
  'c2VzdCgnW2RhdGEtYWN0aW9uPWNsb3NlXScpJiYhc2F2aW5nKWRpYWxvZy5jbG9zZSgpO30pOwpkaWFsb2cuYWRkRXZlbnRMaXN0ZW5lcignY2FuY2VsJyxl',
  'dmVudD0+e2lmKHNhdmluZylldmVudC5wcmV2ZW50RGVmYXVsdCgpO30pOwpjb25zdCB0cmFuc2l0aW9ucz17CiAgcGFjazpbJ3BhY2tlZCcsJ+aiseWMheWu',
  'jOS6hicsJ+aiseWMheWujOS6huOBq+OBmeOCiyddLAogIHNoaXA6Wydkb25lJywn55m66YCB5a6M5LqG44Gu56K66KqNJywn55m66YCB5a6M5LqG44Gr44GZ',
  '44KLJ10sCiAgbm90aWZ5Olsnbm90aWZpZWQnLCfnmbrpgIHpgJrnn6Xjga7norroqo0nLCfpgJrnn6XmuIjjgb/jgavjgZnjgosnXSwKICBjYW5jZWw6Wydj',
  'YW5jZWxsZWQnLCfnmbrpgIHkvp3poLzjga7jgq3jg6Pjg7Pjgrvjg6snLCfjgq3jg6Pjg7Pjgrvjg6vjgZnjgosnXQp9Owphc3luYyBmdW5jdGlvbiBhY3Rp',
  'b24oZXZlbnQpewogIGNvbnN0IGJ1dHRvbj1ldmVudC50YXJnZXQuY2xvc2VzdCgnW2RhdGEtYWN0aW9uXScpOwogIGlmKCFidXR0b258fHNhdmluZylyZXR1',
  'cm47CiAgY29uc3QgbmFtZT1idXR0b24uZGF0YXNldC5hY3Rpb247CiAgY29uc3QgaXRlbT1pdGVtcy5maW5kKGk9PmkuaWQ9PT1idXR0b24uY2xvc2VzdCgn',
  'W2RhdGEtaWRdJyk/LmRhdGFzZXQuaWQpOwogIGlmKG5hbWU9PT0nc3RhdCcpe2ZpbHRlcj1idXR0b24uZGF0YXNldC5maWx0ZXI7bGltaXQ9MjQ7cmVuZGVy',
  'KCk7YXBwLnF1ZXJ5U2VsZWN0b3IoYFtkYXRhLWZpbHRlcj0iJHtmaWx0ZXJ9Il1gKS5mb2N1cygpO3JldHVybjt9CiAgaWYobmFtZT09PSdtb3JlJyl7bGlt',
  'aXQrPTI0O3JlbmRlckNhcmRzKCk7cmV0dXJuO30KICBpZihuYW1lPT09J3BsYWNlJyl7CiAgICBzdG9yZUZpbHRlcj1idXR0b24uZGF0YXNldC5wbGFjZTts',
  'aW1pdD0yNDsKICAgIGZvcihjb25zdCBjaG9pY2Ugb2YgYXBwLnF1ZXJ5U2VsZWN0b3JBbGwoJ1tkYXRhLWFjdGlvbj1wbGFjZV0nKSljaG9pY2Uuc2V0QXR0',
  'cmlidXRlKCdhcmlhLXByZXNzZWQnLFN0cmluZyhjaG9pY2U9PT1idXR0b24pKTsKICAgIHJlbmRlckNhcmRzKCk7cmV0dXJuOwogIH0KICBpZihuYW1lLnN0',
  'YXJ0c1dpdGgoJ3NldHRpbmdzLScpKXt1cGRhdGVTZXR0aW5nKGJ1dHRvbik7cmV0dXJuO30KICBpZihuYW1lPT09J2FkZCcpe2VkaXQoKTtyZXR1cm47fQog',
  'IGlmKCFpdGVtKXJldHVybjsKICBpZihuYW1lPT09J2VkaXQnKXtlZGl0KGl0ZW0pO3JldHVybjt9CiAgaWYobmFtZT09PSdxcicpe2ltYWdlKGl0ZW0pO3Jl',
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
  'eHRDb250ZW50PSflkIzmnJ8gJytkYXRlLmZvcm1hdChEYXRlLm5vdygpKTsKICAgIHJlbmRlcigpOwogIH1jYXRjaChlcnJvcil7a2V5PScnO2xvZ2luLnF1',
  'ZXJ5U2VsZWN0b3IoJ1tyb2xlPWFsZXJ0XScpLnRleHRDb250ZW50PWVycm9yLm1lc3NhZ2U7fQp9CmxvZ2luLmFkZEV2ZW50TGlzdGVuZXIoJ3N1Ym1pdCcs',
  'YXN5bmMgZXZlbnQ9PnsKICBldmVudC5wcmV2ZW50RGVmYXVsdCgpO2NvbnN0IGJ1dHRvbj1sb2dpbi5xdWVyeVNlbGVjdG9yKCdidXR0b24nKTsKICBidXR0',
  'b24uZGlzYWJsZWQ9dHJ1ZTtsb2dpbi5xdWVyeVNlbGVjdG9yKCdbcm9sZT1hbGVydF0nKS50ZXh0Q29udGVudD0nJzsKICB0cnl7YXdhaXQgc2lnbkluKGxv',
  'Z2luLmVsZW1lbnRzLmtleS52YWx1ZSk7fWZpbmFsbHl7YnV0dG9uLmRpc2FibGVkPWZhbHNlO30KfSk7CmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyNsb2dv',
  'dXQnKS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PntpZighc2F2aW5nKXNpZ25PdXQoKTt9KTsKZG9jdW1lbnQucXVlcnlTZWxlY3RvcignI3N5bmMn',
  'KS5hZGRFdmVudExpc3RlbmVyKCdjbGljaycsKCk9PnN5bmModHJ1ZSkpOwpyb2xlcy5mb3JFYWNoKG5hbWU9PmRvY3VtZW50LnF1ZXJ5U2VsZWN0b3IoJyMn',
  'K25hbWUpLmFkZEV2ZW50TGlzdGVuZXIoJ2NsaWNrJywoKT0+ewogIGlmKGFjY291bnQhPT0nYWRtaW4nfHxyb2xlPT09bmFtZXx8c2F2aW5nKXJldHVybjsK',
  'ICByb2xlPW5hbWU7ZmlsdGVyPXJvbGU9PT0nYWRtaW4nPydhbGwnOidvcGVuJztxdWVyeT0nJztzdG9yZUZpbHRlcj0nJztsaW1pdD0yNDtyZW5kZXIoKTsK',
  'fSkpOwphcHAuYWRkRXZlbnRMaXN0ZW5lcignY2xpY2snLGV2ZW50PT5hY3Rpb24oZXZlbnQpLmNhdGNoKGVycm9yPT5mbGFzaChlcnJvci5tZXNzYWdlKSkp',
  'OwphcHAuYWRkRXZlbnRMaXN0ZW5lcignaW5wdXQnLGV2ZW50PT57aWYoZXZlbnQudGFyZ2V0LmlkPT09J3NlYXJjaCcpe3F1ZXJ5PWV2ZW50LnRhcmdldC52',
  'YWx1ZTtsaW1pdD0yNDtyZW5kZXJDYXJkcygpO319KTsKYXBwLmFkZEV2ZW50TGlzdGVuZXIoJ2NoYW5nZScsZXZlbnQ9PnsKICBpZihldmVudC50YXJnZXQu',
  'aWQ9PT0nc3RhdGUnKXtmaWx0ZXI9ZXZlbnQudGFyZ2V0LnZhbHVlO2xpbWl0PTI0O3JlbmRlcigpO30KfSk7CmNvbnN0IHNhdmVkS2V5PXNlc3Npb25TdG9y',
  'YWdlLmdldEl0ZW0oJ3NoaXBwaW5nLXByb2R1Y3Rpb24ta2V5Jyk7CmlmKHNhdmVkS2V5KWF3YWl0IHNpZ25JbihzYXZlZEtleSk7CnNldEludGVydmFsKCgp',
  'PT57aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSwxNTAwMCk7CmRvY3VtZW50LmFkZEV2ZW50TGlzdGVuZXIoJ3Zpc2liaWxpdHljaGFuZ2UnLCgpPT57',
  'aWYoIWRvY3VtZW50LmhpZGRlbilzeW5jKCk7fSk7Cjwvc2NyaXB0PjwvYm9keT48L2h0bWw+DQo='
].join('');

