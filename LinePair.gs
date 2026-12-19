// Deploy this as its own Apps Script web app. It enrolls one shipping worker.
function doGet(event) {
  const params = event?.parameter ?? {};
  const props = PropertiesService.getScriptProperties();
  try {
    const config = pairConfig_(props);
    if (params.state || params.code || params.error) {
      if (params.error) return pairPage_('LINEでの登録がキャンセルされました。登録リンクからやり直してください。');
      const profile = finishPair_(props,config,params);
      return pairPage_(profile.name+' さんのLINEを登録しました。これでページを閉じられます。');
    }
    if (props.getProperty('LINE_WORKER_ID')) return pairPage_('発送担当者のLINEは登録済みです。');
    if (!params.pair || params.pair!==config.pair || Date.now()>config.expires) return pairPage_('発送管理者から受け取った有効な登録リンクを開いてください。');
    const state = pairNonce_(), nonce = pairNonce_();
    CacheService.getScriptCache().put('pair_'+state,JSON.stringify({nonce,expires:Date.now()+600000}),600);
    const authorize = 'https://access.line.me/oauth2/v2.1/authorize?'+pairQuery_({
      response_type:'code',client_id:config.client,redirect_uri:config.callback,state,scope:'openid profile',nonce
    });
    return pairPage_('本人のLINEで、発送依頼の通知先を初回だけ登録します。',authorize);
  } catch (error) {
    return pairPage_('LINEの登録を完了できませんでした。登録リンクからやり直すか、発送管理者に連絡してください。');
  }
}
function pairConfig_(props) {
  const [client,secret,callback,pair,expires] = ['LINE_LOGIN_ID','LINE_LOGIN_SECRET','LINE_CALLBACK','WORKER_PAIR_CODE','WORKER_PAIR_EXPIRES'].map(k=>props.getProperty(k));
  if(!/^\d{6,20}$/.test(client??'')||!secret||!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(callback??'')||!pair||!Number(expires))throw Error('登録設定が必要です。');
  return {client,secret,callback,pair,expires:Number(expires)};
}
function finishPair_(props,config,params) {
  if(!/^[a-f0-9]{64}$/.test(params.state??'')||typeof params.code!=='string'||!params.code||params.code.length>1024||Date.now()>config.expires)throw Error('無効なLINE認証です。');
  const cache=CacheService.getScriptCache();
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(1000))throw Error('登録操作が処理中です。');
  try {
    if(props.getProperty('LINE_WORKER_ID'))throw Error('登録済みです。');
    const key='pair_'+params.state;
    const data=cache.get(key);
    cache.remove(key);
    if(!data)throw Error('LINE認証の有効期限が切れました。');
    const session=JSON.parse(data);
    if(Date.now()>session.expires)throw Error('LINE認証の有効期限が切れました。');
    const tokens=pairLine_('token',{grant_type:'authorization_code',code:params.code,redirect_uri:config.callback,client_id:config.client,client_secret:config.secret});
    if(typeof tokens.id_token!=='string')throw Error('LINEの本人確認ができません。');
    const profile=pairLine_('verify',{id_token:tokens.id_token,client_id:config.client,nonce:session.nonce});
    if(!/^U[0-9a-f]{32}$/i.test(profile.sub??'')||profile.nonce!==session.nonce||String(profile.aud)!==config.client)throw Error('LINEの本人確認ができません。');
    const name=String(profile.name??'LINE').slice(0,100);
    props.setProperties({LINE_WORKER_ID:profile.sub,LINE_WORKER_NAME:name,LINE_WORKER_LINKED_AT:String(Date.now())});
    return {name};
  }finally{lock.releaseLock();}
}
function pairLine_(action,fields) {
  const response=UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/'+action,{method:'post',contentType:'application/x-www-form-urlencoded',payload:pairQuery_(fields),muteHttpExceptions:true});
  if(response.getResponseCode()!==200)throw Error('LINE認証エラー');
  return JSON.parse(response.getContentText());
}
function pairQuery_(fields) {
  return Object.entries(fields).map(([key,value])=>encodeURIComponent(key)+'='+encodeURIComponent(value)).join('&');
}
function pairNonce_(){
  return (Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,'').toLowerCase();
}
function pairPage_(message,url) {
  const escape=value=>String(value).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c]);
  const link=url?'<a target="_top" href="'+escape(url)+'">LINEで登録する</a>':'';
  return HtmlService.createHtmlOutput('<!doctype html><html lang="ja"><meta charset="utf-8"><title>発送通知先の登録</title><style>body{font:18px system-ui,sans-serif;margin:28px;line-height:1.6}main{max-width:560px;margin:auto}a{display:inline-block;padding:12px 18px;background:#136165;color:#fff;border-radius:8px}</style><main><h1>発送通知先の登録</h1><p>'+escape(message)+'</p>'+link+'</main></html>')
    .setTitle('発送通知先の登録').addMetaTag('viewport','width=device-width, initial-scale=1');
}

