import {stores,platforms,states,statuses,isOpen,needsQr,samples,load,save} from './data.js?v=2';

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
const badges = item => '<span class="badge">'+(post(item)?(item.qr?'返送QRあり':'返送QR未登録'):(item.qr?'QR登録済み':item.qrRequired?'QR未登録':'QR不要'))+'</span>';
const defaults = () => ({places:[...stores],methods:['宅急便','宅急便コンパクト','ゆうパケット','ゆうパック','ゆうパケットポスト','ゆうパケットポストmini'],log:[]});
let preferences = defaults();
function card(item){
  const actions = [];
  if(item.qr) actions.push(btn('qr','QRコード表示',role==='worker'&&item.state==='packed'?'primary':''));
  if(role==='worker'){
    if(item.state==='waiting'&&!post(item)) actions.push(btn('pack','梱包完了','primary'));
    if(post(item)&&item.state!=='notified') actions.push(btn('upload',item.qr?'返送QRを差し替え':'返送QRを登録'));
    if(item.state==='packed'||(post(item)&&isOpen(item))) actions.push(post(item)&&!item.qr ? '<button disabled>発送完了（返送QR未登録）</button>' : needsQr(item) ? '<button disabled>発送完了（QR未登録）</button>' : btn('ship','発送完了',item.qr?'':'primary'));
  }else if(item.state!=='cancelled'){
    actions.push(btn('edit','編集'));
    if(!post(item))actions.push(btn('upload',item.qr?'QR差し替え':'QR登録'));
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
  <div class="filters"><input id="search" type="search" aria-label="商品名・商品IDで検索" placeholder="商品名・商品IDで検索" value="${esc(query)}"><select id="state" aria-label="発送状況">${options(filterKeys.map(key=>[key,filters[key][0]]),filter)}</select><select id="store" aria-label="発送場所">${options([['','全発送場所'],...[...new Set([...preferences.places,...items.map(i=>i.store)])].map(s=>[s,s])],storeFilter)}</select></div>
  <p id="results" class="subtle" aria-live="polite"></p><div id="cards" class="cards"></div><div id="more" class="tools"></div>
  ${role==='admin'?'<div class="tools">'+btn('bulk','ダミー300件を追加')+btn('reset','デモを初期化','danger')+'</div>':''}`;
  renderCards();
}
function renderSettings(){
  const list=values=>'<ul>'+values.map(value=>'<li>'+esc(value)+'</li>').join('')+'</ul>';
  app.innerHTML='<h1>設定</h1><div class="cards"><section class="card"><h2>発送場所</h2>'+list(preferences.places)+btn('add-place','発送場所を登録','primary')+'</section><section class="card"><h2>発送方法</h2>'+list(preferences.methods)+btn('add-method','発送方法を登録','primary')+'</section></div><details class="card"><summary>操作ログ（'+preferences.log.length+'件）</summary>'+(preferences.log.length?preferences.log.map(entry=>'<div class="entry">'+esc(date.format(entry.at))+' · '+esc(entry.text)+'</div>').join(''):'<p>操作ログはありません。</p>')+'</details>';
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
  show(item?'発送依頼を編集':'発送依頼を追加',`<form id="edit-form">
  ${formFields([['商品ID','code',x.code],['商品名','name',x.name],['販売先','platform',x.platform??platforms[0],platforms],['発送場所','store',x.store??preferences.places[0],[...new Set([...preferences.places,...(x.store?[x.store]:[])])]],['発送方法','method',x.method??preferences.methods[0],[...new Set([...preferences.methods,...(x.method?[x.method]:[])])]],['商品写真URL（任意）','photoUrl',x.photoUrl],['保管場所（任意）','location',x.location]])}
  <label class="check"><input type="checkbox" name="qrRequired" ${x.qrRequired!==false?'checked':''}>QRコードを使う</label>
  <label>発送メモ（任意）<textarea name="instructions" maxlength="1000" rows="2">${esc(x.instructions)}</textarea></label>
  <button class="primary" type="submit">保存する</button></form>`);
  handleForm(async form=>{
    const values=Object.fromEntries([...new FormData(form)].map(([key,value])=>[key,value.trim()]));
    if(!values.code||!values.name||!values.method) throw Error('商品ID・商品名・発送方法を入力してください。');
    values.qrRequired=form.elements.qrRequired.checked;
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
  if(name==='add-place'||name==='add-method'){
    const key=name==='add-place'?'places':'methods';
    const label=key==='places'?'発送場所':'発送方法';
    show(label+'を登録','<form><label>'+label+'<input name="value" required maxlength="100"></label><button class="primary" type="submit">登録する</button></form>');
    handleForm(async form=>{
      const value=form.elements.value.value.trim();
      if(!value||preferences[key].includes(value))throw Error('未登録の名称を入力してください。');
      await commit(items,label+'を登録しました',true,label+'を登録 — '+value,{...preferences,[key]:[...preferences[key],value]});
    });
    return;
  }
  if(name==='add'){edit();return;}
  if(name==='reset'){
    confirmAction('デモを初期化','このブラウザーの発送依頼・画像・設定・操作ログを消去し、サンプル6件に戻します。','初期化する',async()=>{
      await commit(samples(),'初期化しました',true,'',defaults());filter='all';limit=24;query='';storeFilter='';render();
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
      await commit([...extra,...items],'ダミー300件を追加しました');filter='all';query='';storeFilter='';limit=24;render();
    });
    return;
  }
  if(!item)return;
  if(name==='edit'){edit(item);return;}
  if(name==='qr'){image(item);return;}
  if(name==='upload'){upload(item);return;}
  if(name==='undo'){
    const previous=post(item)&&item.state==='done'?'waiting':statuses[statuses.indexOf(item.state)-1];
    if(previous)confirmAction('状態を戻す',`${itemInfo(item)}<p>「${states[previous]}」に戻します。</p>`,'状態を戻す',()=>put({...item,state:previous},'状態を戻しました'));
    return;
  }
  if(name==='ship'&&(needsQr(item)||(post(item)&&!item.qr))){flash(post(item)?'先に返送QRを登録してください':'先に管理者がQR画像を登録してください');return;}
  const [next,title,label]=transitions[name];
  if(name==='pack'){await put({...item,state:next},'梱包済みにしました');return;}
  const prompt=name==='notify'?'販売サイトで発送通知を送信済みですか？':name==='ship'?(post(item)?'この商品をポストに投函しましたか？':'コンビニでこの商品の発送を受け付けてもらいましたか？'):'この発送依頼をキャンセルしますか？';
  confirmAction(title,`${itemInfo(item)}<p>${prompt}</p>`,label,()=>put({...item,state:next},`${states[next]}にしました`));
}
try{
  const stored=await load();
  items=Array.isArray(stored)?stored:stored?.items??samples();
  if(stored?.settings)preferences=stored.settings;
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
    if(event.target.id==='store'){storeFilter=event.target.value;}
    limit=24;renderCards();
  });
  render();
}catch{
  app.textContent='端末の保存領域を開けませんでした。通常のブラウザー画面で開き直してください。';
}finally{app.removeAttribute('aria-busy');}



