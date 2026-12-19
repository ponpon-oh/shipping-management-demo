import {stores,platforms,states,statuses,isOpen,samples,load,save} from './data.js?v=3';

const app = document.querySelector('#app');
const dialog = document.querySelector('#dialog');
const notice = document.querySelector('#status');
const roles = ['worker','admin','settings'];
const date = new Intl.DateTimeFormat('ja-JP',{dateStyle:'short',timeStyle:'short'});
let items, role = sessionStorage.getItem('shipping-role') === 'admin' ? 'admin' : 'worker';
let filter = role === 'admin' ? 'all' : 'open', storeFilter = '', query = '', limit = 24;
let saving = false, imageUrl, noticeTimer;
const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const btn = (action,label,style='') => `<button type="button" data-action="${action}" class="${style}">${label}</button>`;
const options = (values,current) => values.map(([value,label]) => `<option value="${esc(value)}" ${value===current?'selected':''}>${esc(label)}</option>`).join('');
const normalize = value => value.normalize('NFKC').toLowerCase();
const needsQr = item => isOpen(item) && item.flow.qrBy !== 'none' && !item.qr;
const filters = {
  all:['すべて', () => true],open:['未発送すべて',isOpen],
  waiting:[states.waiting,i=>i.state==='waiting'],packed:[states.packed,i=>i.state==='packed'],
  done:[states.done,i=>i.state==='done'],notified:[states.notified,i=>i.state==='notified'],
  qr:['QRコード未登録',needsQr],
  notification:['発送通知未処理',i=>i.state==='done'],cancelled:[states.cancelled,i=>i.state==='cancelled']
};
const post = item => item.store === 'ポスト投函';
const safeUrl = value => {
  try {const url=new URL(value);return ['http:','https:'].includes(url.protocol)?url.href:'';}
  catch{return '';}
};
const badges = item => '<span class="badge">'+(item.qr?'QR登録済み':item.flow.qrBy==='none'?'QR不要':'QR未登録 · '+qrRoles[item.flow.qrBy])+'</span>';
const defaults = () => ({places:[...stores],methods:['宅急便','宅急便コンパクト','ゆうパケット','ゆうパック','ゆうパケットポスト','ゆうパケットポストmini'],log:[]});
const qrRoles={admin:'管理者',worker:'発送担当者',none:'登録不要'};
const defaultFlow=store=>store==='ポスト投函'?{qrBy:'worker',pack:false}:{qrBy:'admin',pack:true};
const withFlow=item=>({...item,flow:item.flow??{...defaultFlow(item.store),...(item.qrRequired===false&&!post(item)?{qrBy:'none'}:{})}});
const flowLabel=flow=>flow.pack?'梱包済みを経由':'直接発送済み';
const defaultRoutes=()=>[
  ['宅急便','宅急便コンパクト'],['宅急便','宅急便コンパクト','ゆうパケット'],['ゆうパケット','ゆうパック'],['ゆうパケットポスト','ゆうパケットポストmini']
].flatMap((methods,index)=>methods.map(method=>({store:stores[index],method,...defaultFlow(stores[index])})));
let preferences={...defaults(),routes:defaultRoutes()};
function card(item){
  const actions = [];
  if(item.flow.qrBy===role&&!['notified','cancelled'].includes(item.state))actions.push(btn('upload',item.qr?'QRを差し替え':'QRを登録'));
  if(item.qr) actions.push(btn('qr','QRコード表示',role==='worker'&&item.state==='packed'?'primary':''));
  if(role==='worker'){
    if(item.state==='waiting'&&item.flow.pack) actions.push(btn('pack','梱包完了','primary'));
    if(item.state==='packed'||(!item.flow.pack&&isOpen(item))) actions.push(needsQr(item) ? '<button disabled>発送完了（QR未登録）</button>' : btn('ship','発送完了',item.qr?'':'primary'));
  }else if(item.state!=='cancelled'){
    actions.push(btn('edit','編集'));
    if(item.state==='done') actions.push(btn('notify','発送通知済みにする','primary'));
    if(item.state!=='waiting') actions.push(btn('undo','状態を戻す'));
    if(isOpen(item)) actions.push(btn('cancel','キャンセル','danger'));
  }
  return `<article class="card" data-id="${item.id}"><div class="line"><span class="badge ${item.state}">${states[item.state]}</span><span class="subtle">${esc(item.code)}</span></div>
  <h2>${esc(item.name)}</h2>${safeUrl(item.photoUrl)?`<p class="photo"><a href="${esc(safeUrl(item.photoUrl))}" target="_blank" rel="noopener noreferrer">${esc(safeUrl(item.photoUrl))}</a></p>`:""}<div>${esc(item.store)} · ${esc(item.method)}</div><div class="subtle">${esc(item.platform)}${item.location ? ` · 保管場所 ${esc(item.location)}` : ''}</div>
  ${item.instructions ? `<p class="instructions">${esc(item.instructions)}</p>` : ''}<div class="badges">${badges(item)}</div><div class="actions">${actions.join('')}</div></article>`;
}
function visibleItems(){return items.filter(item=>role==='admin'||item.state!=='cancelled');}
function render(){
  for(const name of roles) document.querySelector('#'+name).setAttribute('aria-pressed',String(role===name));
  if(role==='settings'){renderSettings();return;}
  const counterKeys = role==='admin'?['waiting','packed','done','qr','notification']:['waiting','packed','done'];
  const filterKeys = role==='admin'?['all','open',...counterKeys,'notified','cancelled']:['open',...counterKeys];
  app.innerHTML = `<div class="heading"><h1>${role==='admin'?'発送管理':'発送する商品'}</h1>${role==='admin'?btn('add','＋ 発送依頼を追加','primary'):''}</div>
  <div class="stats">${counterKeys.map(key=>`<button data-action="stat" data-filter="${key}" aria-pressed="${filter===key}">${filters[key][0]}<strong>${visibleItems().filter(filters[key][1]).length}件</strong></button>`).join('')}</div>
  <div class="places" role="group" aria-label="発送先">${[['','全発送先'],...[...new Set([...preferences.places,...items.map(i=>i.store)])].map(v=>[v,v])].map(([value,label])=>'<button data-action="place" data-place="'+esc(value)+'" aria-pressed="'+(storeFilter===value)+'">'+esc(label)+'</button>').join('')}</div>
  <div class="filters"><input id="search" type="search" aria-label="商品名・商品IDで検索" placeholder="商品名・商品IDで検索" value="${esc(query)}"><select id="state" aria-label="発送状況">${options(filterKeys.map(key=>[key,filters[key][0]]),filter)}</select></div>
  <p id="results" class="subtle" aria-live="polite"></p><div id="cards" class="cards"></div><div id="more" class="tools"></div>
  ${role==='admin'?'<div class="tools">'+btn('bulk','ダミー300件を追加')+btn('reset','デモを初期化','danger')+'</div>':''}`;
  renderCards();
}
function renderSettings(){
  const names=(key,label)=>'<section class="card"><h2>'+label+'</h2><ul class="catalog">'+preferences[key].map((value,i)=>'<li><span>'+esc(value)+'</span>'+settingButton('edit',key,i,'変更')+settingButton('delete',key,i,'削除')+'</li>').join('')+'</ul>'+settingButton('edit',key,-1,'追加')+'</section>';
  const routes=preferences.routes.map((r,i)=>'<li><span><strong>'+esc(r.store)+' · '+esc(r.method)+'</strong><br>QR：'+qrRoles[r.qrBy]+' ／ '+flowLabel(r)+'</span>'+settingButton('edit','routes',i,'変更')+settingButton('delete','routes',i,'削除')+'</li>').join('');
  const logs=preferences.log.map(e=>'<div class="entry">'+esc(date.format(e.at))+' · '+esc(e.text)+'</div>').join('');
  app.innerHTML='<h1>設定</h1><div class="cards">'+names('places','発送場所')+names('methods','発送方法')+'</div><section class="card settings-routes"><h2>発送ルール</h2><p>発送場所・方法ごとにQR登録担当と進み方を設定します。</p><ul class="catalog">'+routes+'</ul>'+settingButton('edit','routes',-1,'発送ルールを追加')+'</section><details class="card settings-routes"><summary>操作ログ（'+preferences.log.length+'件）</summary>'+(logs||'<p>操作ログはありません。</p>')+'</details>';
}
function settingButton(action,key,index,label){
  return '<button data-action="settings-'+action+'" data-key="'+key+'" data-index="'+index+'">'+label+'</button>';
}
function updateSetting(button){
  const {key,action}=button.dataset;
  const index=Number(button.dataset.index), list=preferences[key], entry=list[index];
  const label={places:'発送場所',methods:'発送方法',routes:'発送ルール'}[key];
  const field=key==='places'?'store':'method';
  const persist=(changes,text)=>commit(items,text,true,text,{...preferences,...changes});
  if(action==='settings-delete'){
    const title=key==='routes'?entry.store+' · '+entry.method:entry;
    const changes={[key]:list.filter((_,i)=>i!==index)};
    if(key!=='routes')changes.routes=preferences.routes.filter(route=>route[field]!==entry);
    confirmAction(label+'を削除','<p>'+esc(title)+'</p><p>新規依頼の選択肢と対応ルールから外します。登録済みの依頼には保存時の設定が残ります。</p>','削除する',()=>persist(changes,label+'を削除 — '+title));
    return;
  }
  const replace=value=>index<0?[...list,value]:list.map((v,i)=>i===index?value:v);
  if(key==='routes'){
    if(!preferences.places.length||!preferences.methods.length)throw Error('先に発送場所と発送方法を登録してください。');
    const current=entry??defaultFlow(preferences.places[0]);
    const fields=formFields([['発送場所','store',entry?.store,preferences.places],['発送方法','method',entry?.method,preferences.methods]]);
    show(entry?'発送ルールを変更':'発送ルールを追加','<form>'+fields+'<label>QR登録担当<select name="qrBy">'+options(Object.entries(qrRoles),current.qrBy)+'</select></label><label>ステータスの進み方<select name="pack">'+options([['yes','梱包待ち → 梱包済み → 発送済み'],['no','梱包待ち → 発送済み']],current.pack?'yes':'no')+'</select></label><button class="primary" type="submit">保存する</button></form>');
    handleForm(form=>{
      const values=Object.fromEntries(new FormData(form));
      if(list.some((r,i)=>i!==index&&r.store===values.store&&r.method===values.method))throw Error('この組み合わせはすでに登録されています。');
      const route={...values,pack:values.pack==='yes'};
      return persist({routes:replace(route)},'発送ルールを保存 — '+route.store+' · '+route.method);
    });
    return;
  }
  show(label+(entry?'を変更':'を追加'),'<form><label>'+label+'<input name="value" value="'+esc(entry)+'" required maxlength="100"></label><button class="primary" type="submit">保存する</button></form>');
  handleForm(form=>{
    const value=form.elements.value.value.trim();
    if(!value||list.some((v,i)=>i!==index&&v===value))throw Error('未登録の名称を入力してください。');
    const routes=entry?preferences.routes.map(r=>r[field]===entry?{...r,[field]:value}:r):preferences.routes;
    return persist({[key]:replace(value),routes},label+'を保存 — '+value);
  });
}

function renderCards(){
  const search = normalize(query.trim());
  const found = visibleItems().filter(item=>filters[filter][1](item)&&(!storeFilter||storeFilter===item.store)&&normalize(item.code+' '+item.name).includes(search));
  document.querySelector('#results').textContent = found.length+'件';
  document.querySelector('#cards').innerHTML = found.slice(0,limit).map(card).join('') || '<p class="empty">該当する商品はありません。</p>';
  document.querySelector('#more').innerHTML = found.length>limit ? btn('more',`もっと表示（残り ${found.length-limit}件）`) : '';
}
function flash(text){
  notice.textContent=text;
  clearTimeout(noticeTimer);
  noticeTimer=setTimeout(()=>notice.textContent='',3300);
}
function show(title,body){
  const open = dialog.open;
  dialog.innerHTML=`<div class="heading"><h2 id="dialog-title">${title}</h2>${btn('close','閉じる')}</div>${body}<p class="error" role="alert"></p>`;
  if(!open) dialog.showModal();
}
function itemInfo(item){return `<p>${esc(item.name)} · ${esc(item.code)}<br>${esc(item.store)}</p>`;}
function formFields(fields){return fields.map(([label,name,value,choices])=>`<label>${label}${choices?`<select name="${name}">${options(choices.map(s=>[s,s]),value)}</select>`:`<input name="${name}" value="${esc(value)}" maxlength="${name==='photoUrl'?2048:100}" ${['code','name','method'].includes(name)?'required':''}>`}</label>`).join('');}
function edit(item){
  const x=item||{};
  if(!item&&!preferences.routes.length)throw Error('先に設定で発送ルールを登録してください。');
  const locations=[...new Set([...preferences.routes.map(r=>r.store),...(x.store?[x.store]:[])])];
  show(item?'発送依頼を編集':'発送依頼を追加',`<form id="edit-form">
  ${formFields([['商品ID','code',x.code],['商品名','name',x.name],['販売先','platform',x.platform??platforms[0],platforms],['発送場所','store',x.store,locations],['発送方法','method',x.method,[]],['商品写真URL（任意）','photoUrl',x.photoUrl],['保管場所（任意）','location',x.location]])}
  <p id="flow-preview" class="subtle"></p>
  <label>発送メモ（任意）<textarea name="instructions" maxlength="1000" rows="2">${esc(x.instructions)}</textarea></label>
  <button class="primary" type="submit">保存する</button></form>`);
  const place=dialog.querySelector('[name=store]');
  const method=dialog.querySelector('[name=method]');
  const selectedFlow=()=>item&&place.value===item.store&&method.value===item.method?item.flow:preferences.routes.find(r=>r.store===place.value&&r.method===method.value);
  const showFlow=()=>{const flow=selectedFlow();dialog.querySelector('#flow-preview').textContent=flow?'QR：'+qrRoles[flow.qrBy]+' ／ '+flowLabel(flow):'';};
  const updateMethods=()=>{
    const choices=preferences.routes.filter(r=>r.store===place.value).map(r=>r.method);
    if(item&&item.store===place.value)choices.push(item.method);
    method.innerHTML=options([...new Set(choices)].map(v=>[v,v]),item?.store===place.value?item.method:undefined);
    showFlow();
  };
  place.addEventListener('change',updateMethods);
  method.addEventListener('change',showFlow);
  if(item&&!isOpen(item)){place.disabled=true;method.disabled=true;}
  updateMethods();
  handleForm(async form=>{
    const values=Object.fromEntries([...new FormData(form)].map(([key,value])=>[key,value.trim()]));
    values.store=place.value;values.method=method.value;
    if(!values.code||!values.name||!values.method) throw Error('商品ID・商品名・発送方法を入力してください。');
    const flow=selectedFlow();
    if(!flow)throw Error('選択した組み合わせの発送ルールを設定してください。');
    values.flow={qrBy:flow.qrBy,pack:flow.pack};
    if(values.photoUrl&&!safeUrl(values.photoUrl))throw Error('写真URLは http:// または https:// で始めてください。');
    const changedRoute=item&&(item.store!==values.store||item.method!==values.method);
    const next=item ? {...item,...values,qr:changedRoute?null:item.qr,state:changedRoute&&item.state==='packed'?'waiting':item.state} : {...values,id:crypto.randomUUID(),created:Date.now(),state:'waiting',qr:null};
    await put(next,item?'発送依頼を更新しました':'発送依頼を追加しました');
    if(!item){filter='all';storeFilter='';query='';limit=24;render();}
  });
}
function handleForm(handler){
  const form=dialog.querySelector('form');
  form.addEventListener('submit',async event=>{
    event.preventDefault();
    if(saving)return;
    const submit=form.querySelector('button[type=submit]');
    submit.disabled=true;
    dialog.querySelector('.error').textContent='';
    try{await handler(form);}catch(error){dialog.querySelector('.error').textContent=error.message||'操作に失敗しました。';}
    finally{submit.disabled=false;}
  });
}
async function commit(next,text,close=true,entry='',settings=preferences){
  saving=true;
  const updated=entry?{...settings,log:[{at:Date.now(),text:entry},...settings.log]}:settings;
  try{await save({items:next,settings:updated});}
  catch{throw Error('端末に保存できませんでした。空き容量やブラウザー設定を確認してください。');}
  finally{saving=false;}
  items=next;preferences=updated;
  if(close&&dialog.open)dialog.close();
  render();
  flash(text);
}
const put=(item,text,close)=>commit([item,...items.filter(i=>i.id!==item.id)].sort((a,b)=>b.created-a.created),text,close,item.code+' '+item.name+' — '+text);
function confirmAction(title,body,label,handler){
  show(title,`<form><div>${body}</div><button type="submit" class="primary">${label}</button></form>`);
  handleForm(handler);
}
function upload(item){
  show(post(item)?'管理者に渡す返送QRを登録':'QRコード画像を登録',`${itemInfo(item)}<form><label>練習用の画像（PNG／JPEG／WebP・15 MBまで）<input type="file" name="image" accept="image/png,image/jpeg,image/webp" required></label><button class="primary" type="submit">画像を保存する</button></form>`);
  handleForm(async form=>{
    const file=form.elements.image.files[0];
    if(!file||!['image/png','image/jpeg','image/webp'].includes(file.type)||file.size>15000000) throw Error('15 MB以下のPNG、JPEG、WebP画像を選んでください。');
    try{const bitmap=await createImageBitmap(file);bitmap.close();}
    catch{throw Error('画像を開けませんでした。別の画像を選んでください。');}
    await put({...item,qr:file},post(item)?'返送QRを登録しました':'QR画像を保存しました');
  });
}
function image(item){
  imageUrl=typeof item.qr==='string'?null:URL.createObjectURL(item.qr);
  show(post(item)?'ポスト投函の返送QR':'発送用QRコード',`${itemInfo(item)}<img src="${esc(imageUrl||item.qr)}" alt="練習用の発送QR画像"><p class="subtle">練習用です。実際の発送には使えません。</p>`);
}
dialog.addEventListener('click',event=>{if(event.target.closest('[data-action=close]')&&!saving)dialog.close();});
dialog.addEventListener('cancel',event=>{if(saving)event.preventDefault();});
dialog.addEventListener('close',()=>{if(imageUrl)URL.revokeObjectURL(imageUrl);imageUrl=null;});
const transitions={
  pack:['packed','梱包完了','梱包完了にする'],
  ship:['done','発送完了の確認','発送完了にする'],
  notify:['notified','発送通知の確認','通知済みにする'],
  cancel:['cancelled','発送依頼のキャンセル','キャンセルする']
};
async function action(event){
  const button=event.target.closest('[data-action]');
  if(!button||saving)return;
  const name=button.dataset.action;
  const item=items.find(i=>i.id===button.closest('[data-id]')?.dataset.id);
  if(name==='stat'){filter=button.dataset.filter;limit=24;render();app.querySelector(`[data-filter="${filter}"]`).focus();return;}
  if(name==='more'){limit+=24;renderCards();return;}
  if(name==='place'){
    storeFilter=button.dataset.place;limit=24;
    for(const choice of app.querySelectorAll('[data-action=place]'))choice.setAttribute('aria-pressed',String(choice===button));
    renderCards();return;
  }
  if(name.startsWith('settings-')){updateSetting(button);return;}
  if(name==='add'){edit();return;}
  if(name==='reset'){
    confirmAction('デモを初期化','このブラウザーの発送依頼・画像・設定・操作ログを消去し、サンプル6件に戻します。','初期化する',async()=>{
      await commit(samples().map(withFlow),'初期化しました',true,'',{...defaults(),routes:defaultRoutes()});filter='all';limit=24;query='';storeFilter='';render();
    });
    return;
  }
  if(name==='bulk'){
    confirmAction('ダミー300件を追加','検索や絞り込みを試すための架空の商品を追加します。','300件を追加する',async()=>{
      const group=Date.now();
      const extra=Array.from({length:300},(_,i)=>({
        id:crypto.randomUUID(),code:`D-${group}-${String(i+1).padStart(3,'0')}`,name:`練習用商品 ${String(i+1).padStart(3,'0')}`,
        platform:platforms[i%3],store:stores[i%3],method:'宅急便',location:`棚 ${i%10+1}`,instructions:'',state:statuses[i%4],
        qrRequired:true,qr:i%5===0?null:'demo-qr.svg',created:group
      }));
      await commit([...extra.map(withFlow),...items],'ダミー300件を追加しました');filter='all';query='';storeFilter='';limit=24;render();
    });
    return;
  }
  if(!item)return;
  if(name==='edit'){edit(item);return;}
  if(name==='qr'){image(item);return;}
  if(name==='upload'&&item.flow.qrBy===role){upload(item);return;}
  if(name==='undo'){
    const previous=!item.flow.pack&&item.state==='done'?'waiting':statuses[statuses.indexOf(item.state)-1];
    if(previous)confirmAction('状態を戻す',`${itemInfo(item)}<p>「${states[previous]}」に戻します。</p>`,'状態を戻す',()=>put({...item,state:previous},'状態を戻しました'));
    return;
  }
  if(name==='ship'&&needsQr(item)){flash('先に'+qrRoles[item.flow.qrBy]+'がQR画像を登録してください');return;}
  const [next,title,label]=transitions[name];
  if(name==='pack'){await put({...item,state:next},'梱包済みにしました');return;}
  const prompt=name==='notify'?'販売サイトで発送通知を送信済みですか？':name==='ship'?(post(item)?'この商品をポストに投函しましたか？':'この商品の発送は完了しましたか？'):'この発送依頼をキャンセルしますか？';
  confirmAction(title,`${itemInfo(item)}<p>${prompt}</p>`,label,()=>put({...item,state:next},`${states[next]}にしました`));
}
try{
  const stored=await load();
  items=(Array.isArray(stored)?stored:stored?.items??samples()).map(withFlow);
  if(stored?.settings){
    preferences={...preferences,...stored.settings};
    if(!stored.settings.routes){
      const routes=[...preferences.routes,...items.map(item=>({store:item.store,method:item.method,...defaultFlow(item.store)}))];
      preferences.routes=routes.filter((route,index)=>routes.findIndex(r=>r.store===route.store&&r.method===route.method)===index);
    }
  }
  if(!stored)await save({items,settings:preferences});
  roles.forEach(name=>document.querySelector('#'+name).addEventListener('click',()=>{
    if(role===name||saving)return;
    role=name;if(role!=='settings')sessionStorage.setItem('shipping-role',role);
    filter=role==='admin'?'all':'open';query='';storeFilter='';limit=24;render();
  }));
  app.addEventListener('click',event=>action(event).catch(error=>flash(error.message)));
  app.addEventListener('input',event=>{if(event.target.id==='search'){query=event.target.value;limit=24;renderCards();}});
  app.addEventListener('change',event=>{
    if(event.target.id==='state'){filter=event.target.value;render();}
    limit=24;renderCards();
  });
  render();
}catch{
  app.textContent='端末の保存領域を開けませんでした。通常のブラウザー画面で開き直してください。';
}finally{app.removeAttribute('aria-busy');}



