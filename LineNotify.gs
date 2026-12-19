// Standalone Apps Script project. Do not copy channel access tokens to GitHub.
const SHIP_APP_URL = 'https://script.google.com/macros/s/AKfycbzT3QXonaeT6gRjxGaUnmaOCKIOd6rMfHv1ZarWPR-eYXD9VFbs9-pkejyPoP86VbBcrQ/exec';
const ZONE = 'Asia/Tokyo';
const GROUPS = [
  {type:'request',title:'発送依頼',recipient:'LINE_WORKER_ID',time:'LINE_REQUEST_TIME',isEligible:item=>['waiting','packed'].includes(item.state)},
  {type:'done',title:'発送完了',recipient:'LINE_ADMIN_ID',time:'LINE_DONE_TIME',isEligible:item=>item.state==='done'}
];

// Execute from the owner’s editor after the properties are set.
function enableLineNotifications() {
  const config = lineConfig_();
  const triggers = ScriptApp.getProjectTriggers().filter(t=>t.getHandlerFunction()==='lineNotificationTick');
  if (!triggers.length) ScriptApp.newTrigger('lineNotificationTick').timeBased().everyMinutes(15).create();
  if(!config.props.getProperty('LINE_START_MS')) config.props.setProperty('LINE_START_MS',String(Date.now()));
  config.props.setProperty('LINE_ENABLED','yes');
}

// Time-trigger entry point. This script has no public web app deployment.
function lineNotificationTick() {
  const props = PropertiesService.getScriptProperties();
  if(props.getProperty('LINE_ENABLED')!=='yes')return;
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))return;
  try{
    const config=lineConfig_();
    const start=Number(props.getProperty('LINE_START_MS'));
    if(!Number.isFinite(start)||start<=0)throw Error('LINE通知の開始日時が設定されていません。');
    const now=new Date();
    const items=loadLineOrders_(config.bookId).filter(item=>item.created>=start);
    const book=SpreadsheetApp.openById(config.bookId);
    const receipt=book.getSheetByName('LINE通知履歴')??createReceipt_(book);
    const sent=loadReceipt_(receipt);
    for(const group of GROUPS) {
      try{sendGroup_(config,receipt,sent,group,items,now);}
      catch(error){console.error(group.type+': '+error.message);}
    }
  }finally{lock.releaseLock();}
}
function lineConfig_() {
  const props=PropertiesService.getScriptProperties();
  const token=(props.getProperty('LINE_CHANNEL_TOKEN')??'').trim();
  const bookId=(props.getProperty('SHIPPING_SHEET_ID')??'').trim();
  if(!token||!/^[A-Za-z0-9_-]+$/.test(bookId))throw Error('LINE接続と発送管理の保存先を設定してください。');
  const targets={}, times={};
  for(const group of GROUPS){
    const id=(props.getProperty(group.recipient)??'').trim();
    const time=(props.getProperty(group.time)??'').trim();
    if(!/^U[0-9a-f]{32}$/i.test(id)||!/^(?:[01][0-9]|2[0-3]):[0-5][0-9]$/.test(time))throw Error('通知先IDと通知時刻を確認してください。');
    targets[group.type]=id;
    times[group.type]=time;
  }
  if(targets.request===targets.done)throw Error('管理者と発送担当者のLINE通知先を区別してください。');
  return {props,token,bookId,targets,times};
}
function loadLineOrders_(bookId) {
  const sheet=SpreadsheetApp.openById(bookId).getSheetByName('発送依頼');
  if(!sheet)throw Error('発送依頼シートが見つかりません。');
  const n=sheet.getLastRow()-1;
  return n>0?sheet.getRange(2,3,n,1).getValues().filter(([cell])=>cell).map(([cell])=>JSON.parse(cell)):[];
}
function createReceipt_(book){
  const sheet=book.insertSheet('LINE通知履歴');
  sheet.appendRow(['種別','発送依頼ID','LINE受付時刻','バッチID']);
  return sheet;
}
function loadReceipt_(sheet){
  const n=sheet.getLastRow()-1;
  return new Set(n>0?sheet.getRange(2,1,n,2).getValues().map(([type,id])=>type+':'+id):[]);
}
function notificationText_(group,orders) {
  const clean=value=>String(value??'').replace(/[\r\n]+/g,' ').slice(0,100);
  const lines=orders.slice(0,10).map(item=>'・'+clean(item.code)+' '+clean(item.name));
  if(orders.length>10)lines.push('ほか '+(orders.length-10)+'件');
  return ['【'+group.title+'】'+orders.length+'件',...lines,SHIP_APP_URL].join('\n');
}
function sendGroup_(config,sheet,sent,group,items,now) {
  const {props,targets,times}=config;
  const day=Utilities.formatDate(now,ZONE,'yyyy-MM-dd');
  const time=Utilities.formatDate(now,ZONE,'HH:mm');
  const pendingKey='LINE_PENDING_'+group.type;
  const lastDayKey='LINE_LAST_DAY_'+group.type;
  const saved=props.getProperty(pendingKey);
  let batch=saved?JSON.parse(saved):null;
  if(!batch){
    if(time<times[group.type]||props.getProperty(lastDayKey)===day)return;
    const eligible=items.filter(item=>group.isEligible(item)&&!sent.has(group.type+':'+item.id)).slice(0,100);
    if(!eligible.length)return;
    batch={id:Utilities.getUuid(),day,at:now.getTime(),target:targets[group.type],orders:eligible.map(item=>item.id),text:notificationText_(group,eligible)};
    props.setProperty(pendingKey,JSON.stringify(batch));
  }
  if(batch.target!==targets[group.type])throw Error('保留中の通知には以前の宛先が設定されています。送信履歴を確認してください。');
  // A LINE retry key is valid for 24 hours. Stop rather than create a new key for an uncertain delivery.
  if(now.getTime()-batch.at>=23*60*60*1000)throw Error('保留した通知の再試行期限です。LINEの送信履歴を確認してください。');
  if(batch.orders.every(id=>sent.has(group.type+':'+id))){
    props.setProperty(lastDayKey,day);
    props.deleteProperty(pendingKey);
    return;
  }
  const response=UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push',{
    method:'post',contentType:'application/json',
    headers:{Authorization:'Bearer '+config.token,'X-Line-Retry-Key':batch.id},
    payload:JSON.stringify({to:batch.target,messages:[{type:'text',text:batch.text}]}),
    muteHttpExceptions:true
  });
  const status=response.getResponseCode();
  const accepted=Object.keys(response.getAllHeaders()).some(name=>name.toLowerCase()==='x-line-accepted-request-id');
  if(!(status>=200&&status<300)&&!(status===409&&accepted)){
    if(status===401||status===403)throw Error('LINEチャネルの認証に失敗しました（'+status+'）。');
    throw Error('LINEが通知を受け付けませんでした（'+status+'）。');
  }
  const rows=batch.orders.filter(id=>!sent.has(group.type+':'+id)).map(id=>[group.type,id,now.getTime(),batch.id]);
  if(rows.length)sheet.getRange(sheet.getLastRow()+1,1,rows.length,4).setValues(rows);
  SpreadsheetApp.flush();
  props.setProperty(lastDayKey,day);
  props.deleteProperty(pendingKey);
}


// Owner-only utilities for the unpublished notification script.
function verifyLineRecipients() {
  const config=lineConfig_();
  console.log('発送依頼の宛先：'+lineRecipientName_(config,'request'));
  console.log('発送完了の宛先：'+lineRecipientName_(config,'done'));
}
function lineRecipientName_(config,type) {
  const response=UrlFetchApp.fetch('https://api.line.me/v2/bot/profile/'+config.targets[type],{
    headers:{Authorization:'Bearer '+config.token},muteHttpExceptions:true
  });
  if(response.getResponseCode()!==200)throw Error('LINE通知先を確認できません（'+type+'・HTTP '+response.getResponseCode()+'）。');
  return String(JSON.parse(response.getContentText()).displayName??'').slice(0,100);
}
function sendLineSetupTest() {
  const config=lineConfig_();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('ほかのLINEテストが実行中です。');
  try{
    for(const group of GROUPS)lineRecipientName_(config,group.type);
    const slot='LINE_SETUP_TEST';
    const saved=config.props.getProperty(slot);
    const batch=saved?JSON.parse(saved):{
      at:Date.now(),recipients:{...config.targets},
      request:Utilities.getUuid(),done:Utilities.getUuid(),
      accepted:config.props.getProperty('LINE_ADMIN_TEST_ACCEPTED')?['done']:[]
    };
    if(batch.recipients.request!==config.targets.request||batch.recipients.done!==config.targets.done)throw Error('テスト途中で通知先が変更されました。');
    if(Date.now()-batch.at>=23*60*60*1000)throw Error('テストの再試行期限を過ぎています。受信状況を確認してください。');
    config.props.setProperty(slot,JSON.stringify(batch));
    for(const group of GROUPS){
      if(batch.accepted.includes(group.type))continue;
      const response=UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push',{
        method:'post',contentType:'application/json',
        headers:{Authorization:'Bearer '+config.token,'X-Line-Retry-Key':batch[group.type]},
        payload:JSON.stringify({to:batch.recipients[group.type],messages:[{type:'text',text:'【発送管理 LINEテスト】'+group.title+'の通知先確認です。実際の発送はありません。'}]}),
        muteHttpExceptions:true
      });
      const code=response.getResponseCode();
      const accepted=Object.keys(response.getAllHeaders()).some(name=>name.toLowerCase()==='x-line-accepted-request-id');
      if(!(code>=200&&code<300)&&!(code===409&&accepted))throw Error(group.title+'のテスト送信が受理されませんでした（HTTP '+code+'）。');
      batch.accepted.push(group.type);
      config.props.setProperty(slot,JSON.stringify(batch));
      console.log(group.title+'のテストをLINEが受理しました。');
    }
  }finally{lock.releaseLock();}
}

