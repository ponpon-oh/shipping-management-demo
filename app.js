import {stores,platforms,states,statuses,isShipped,isOpen,needsQr,unanswered,message,samples,load,save} from './data.js';

const app = document.querySelector('#app');
const dialog = document.querySelector('#dialog');
const notice = document.querySelector('#status');
const roles = ['worker','admin'];
const kinds = {question:'発送担当者・質問',answer:'管理者・回答',instruction:'管理者・追加指示'};
const date = new Intl.DateTimeFormat('ja-JP',{dateStyle:'short',timeStyle:'short'});
let items, role = sessionStorage.getItem('shipping-role') === 'admin' ? 'admin' : 'worker';
let filter = role === 'admin' ? 'all' : 'open', storeFilter = '', query = '', limit = 24;
let saving = false, imageUrl, noticeTimer;
const esc = value => String(value ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const btn = (action,label,style='') => `<button type="button" data-action="${action}" class="${style}">${label}</button>`;
const options = (values,current) => values.map(([value,label]) => `<option value="${esc(value)}" ${value===current?'selected':''}>${esc(label)}</option>`).join('');
const normalize = value => value.normalize('NFKC').toLowerCase();
const pending = item => item.messages.filter(m => !m.seen && (role === 'admin' ? m.kind === 'question' : m.kind !== 'question'));
const filters = {
  all:['すべて', () => true],open:['未発送すべて',isOpen],
  waiting:[states.waiting,i=>i.state==='waiting'],packed:[states.packed,i=>i.state==='packed'],
  done:[states.done,isShipped],notified:[states.notified,i=>i.state==='notified'],
  qr:['QRコード未登録',needsQr],question:['質問への回答待ち',i=>i.state!=='cancelled'&&unanswered(i)],
  notification:['発送通知未処理',i=>i.state==='done'],cancelled:[states.cancelled,i=>i.state==='cancelled']
};
const badges = item => [
  item.qr ? 'QR登録済み' : item.qrRequired ? 'QR未登録' : 'QR不要',
  unanswered(item) ? '回答待ち' : '',
  pending(item).length ? `未確認 ${pending(item).length}件` : ''
].filter(Boolean).map(text=>`<span class="badge">${text}</span>`).join(' ');
function card(item){
  const actions = [];
  if(item.qr) actions.push(btn('qr','QRコード表示',role==='worker'&&item.state==='packed'?'primary':''));
  if(role==='worker'){
    if(item.state==='waiting') actions.push(btn('pack','梱包完了','primary'));
    if(item.state==='packed') actions.push(needsQr(item) ? '<button disabled>発送完了（QR未登録）</button>' : btn('ship','発送完了',item.qr?'':'primary'));
  }else if(item.state!=='cancelled'){
    actions.push(btn('edit','編集'),btn('upload',item.qr?'QR差し替え':'QR登録'));
    if(item.state==='done') actions.push(btn('notify','発送通知済みにする','primary'));
    if(item.state!=='waiting') actions.push(btn('undo','状態を戻す'));
    if(isOpen(item)) actions.push(btn('cancel','キャンセル','danger'));
  }
  actions.push(btn('chat',`質問・連絡${item.messages.length ? `（${item.messages.length}）` : ''}`));
  return `<article class="card" data-id="${item.id}"><div class="line"><span class="badge ${item.state}">${role==='worker'&&isShipped(item)?states.done:states[item.state]}</span><span class="subtle">${esc(item.code)}</span></div>
  <h2>${esc(item.name)}</h2><div>${esc(item.store)} · ${esc(item.method)}</div><div class="subtle">${esc(item.platform)}${item.location ? ` · 保管場所 ${esc(item.location)}` : ''}</div>
  ${item.instructions ? `<p class="instructions">${esc(item.instructions)}</p>` : ''}<div class="badges">${badges(item)}</div><div class="actions">${actions.join('')}</div></article>`;
}
function visibleItems(){return items.filter(item=>role==='admin'||item.state!=='cancelled');}
function render(){
  for(const name of roles) document.querySelector('#'+name).setAttribute('aria-pressed',String(role===name));
  const counterKeys = role==='admin'?['waiting','packed','done','qr','question','notification']:['waiting','packed','done'];
  const filterKeys = role==='admin'?['all','open',...counterKeys,'notified','cancelled']:['open',...counterKeys];
  app.innerHTML = `<div class="heading"><h1>${role==='admin'?'発送管理':'発送する商品'}</h1>${role==='admin'?btn('add','＋ 発送依頼を追加','primary'):''}</div>
  <div class="stats">${counterKeys.map(key=>`<button data-action="stat" data-filter="${key}" aria-pressed="${filter===key}">${filters[key][0]}<strong>${visibleItems().filter(filters[key][1]).length}件</strong></button>`).join('')}</div>
  <div class="filters"><input id="search" type="search" aria-label="商品名・商品IDで検索" placeholder="商品名・商品IDで検索" value="${esc(query)}"><select id="state" aria-label="発送状況">${options(filterKeys.map(key=>[key,filters[key][0]]),filter)}</select><select id="store" aria-label="コンビニ">${options([['','全コンビニ'],...stores.map(s=>[s,s])],storeFilter)}</select></div>
  <p id="results" class="subtle" aria-live="polite"></p><div id="cards" class="cards"></div><div id="more" class="tools"></div>
  ${role==='admin'?'<div class="tools">'+btn('bulk','ダミー300件を追加')+btn('reset','デモを初期化','danger')+'</div>':''}`;
  renderCards();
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
function formFields(fields){return fields.map(([label,name,value,choices])=>`<label>${label}${choices?`<select name="${name}">${options(choices.map(s=>[s,s]),value)}</select>`:`<input name="${name}" value="${esc(value)}" maxlength="100" ${['code','name','method'].includes(name)?'required':''}>`}</label>`).join('');}
function edit(item){
  const x=item||{};
  show(item?'発送依頼を編集':'発送依頼を追加',`<form id="edit-form">
  ${formFields([['商品ID','code',x.code],['商品名','name',x.name],['販売先','platform',x.platform??platforms[0],platforms],['コンビニ','store',x.store??stores[0],stores],['発送方法','method',x.method],['保管場所（任意）','location',x.location]])}
  <label class="check"><input type="checkbox" name="qrRequired" ${x.qrRequired!==false?'checked':''}>QRコードを使う</label>
  <label>追加指示（任意）<textarea name="instructions" maxlength="1000" rows="2">${esc(x.instructions)}</textarea></label>
  <button class="primary" type="submit">保存する</button></form>`);
  handleForm(async form=>{
    const values=Object.fromEntries([...new FormData(form)].map(([key,value])=>[key,value.trim()]));
    if(!values.code||!values.name||!values.method) throw Error('商品ID・商品名・発送方法を入力してください。');
    values.qrRequired=form.elements.qrRequired.checked;
    const next=item ? {...item,...values} : {...values,id:crypto.randomUUID(),created:Date.now(),state:'waiting',qr:null,messages:[]};
    if(item&&values.instructions&&values.instructions!==item.instructions)
      next.messages=[...item.messages,message('instruction',values.instructions)];
    if(item&&(values.method!==item.method||values.store!==item.store))
      next.messages=[...next.messages,message('instruction',`発送先・方法を変更しました。 ${values.store} · ${values.method}`)];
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
async function commit(next,text,close=true){
  saving=true;
  try{await save(next);}
  catch{throw Error('端末に保存できませんでした。空き容量やブラウザー設定を確認してください。');}
  finally{saving=false;}
  items=next;
  if(close&&dialog.open)dialog.close();
  render();
  flash(text);
}
const put=(item,text,close)=>commit([item,...items.filter(i=>i.id!==item.id)].sort((a,b)=>b.created-a.created),text,close);
function confirmAction(title,body,label,handler){
  show(title,`<form><div>${body}</div><button type="submit" class="primary">${label}</button></form>`);
  handleForm(handler);
}
function upload(item){
  show('QRコード画像を登録',`${itemInfo(item)}<form><label>練習用の画像（PNG／JPEG／WebP・15 MBまで）<input type="file" name="image" accept="image/png,image/jpeg,image/webp" required></label><button class="primary" type="submit">画像を保存する</button></form>`);
  handleForm(async form=>{
    const file=form.elements.image.files[0];
    if(!file||!['image/png','image/jpeg','image/webp'].includes(file.type)||file.size>15000000) throw Error('15 MB以下のPNG、JPEG、WebP画像を選んでください。');
    try{const bitmap=await createImageBitmap(file);bitmap.close();}
    catch{throw Error('画像を開けませんでした。別の画像を選んでください。');}
    await put({...item,qr:file},'QR画像を保存しました');
  });
}
function chat(item){
  const unread=new Set(pending(item).map(m=>m.id));
  const questions=item.messages.filter(m=>m.kind==='question'&&!item.messages.some(reply=>reply.replyTo===m.id));
  const history=item.messages.map(m=>`<div class="entry"><div class="subtle">${kinds[m.kind]} · ${date.format(m.at)} ${unread.has(m.id)?'· 未確認':''}</div>${m.replyTo?`<div class="subtle">質問「${esc(item.messages.find(q=>q.id===m.replyTo)?.body)}」への回答</div>`:''}<div>${esc(m.body)}</div></div>`).join('');
  show('質問・連絡',`${itemInfo(item)}${history||'<p class="subtle">メッセージはまだありません。</p>'}
  ${unread.size?btn('read','未確認の連絡を確認済みにする'):''}
  ${item.state!=='cancelled'?`<form><label>${role==='admin'?'連絡の種類':'質問する'}${role==='admin'?`<select name="kind"><option value="">追加指示</option>${options(questions.map(q=>[q.id,'回答 · '+q.body]),null)}</select>`:''}<textarea name="body" required maxlength="1000" rows="3"></textarea></label><button class="primary" type="submit">送信する</button></form>`:''}`);
  dialog.querySelector('[data-action=read]')?.addEventListener('click',async()=>{
    if(saving)return;
    const next={...item,messages:item.messages.map(m=>unread.has(m.id)?{...m,seen:true}:m)};
    try{await put(next,'確認済みにしました',false);chat(next);}
    catch(error){dialog.querySelector('.error').textContent=error.message;}
  });
  if(item.state!=='cancelled')handleForm(async form=>{
    const body=form.elements.body.value.trim();
    if(!body)throw Error('本文を入力してください。');
    const reply=form.elements.kind?.value??'';
    const kind=role==='worker'?'question':reply?'answer':'instruction';
    const messages=item.messages.map(m=>m.id===reply?{...m,seen:true}:m);
    const next={...item,messages:[...messages,message(kind,body,reply)]};
    await put(next,'メッセージを送信しました',false);
    chat(next);
  });
}
function image(item){
  imageUrl=typeof item.qr==='string'?null:URL.createObjectURL(item.qr);
  show('発送用QRコード',`${itemInfo(item)}<img src="${esc(imageUrl||item.qr)}" alt="練習用の発送QR画像"><p class="subtle">練習用です。実際の発送には使えません。</p>`);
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
  if(name==='add'){edit();return;}
  if(name==='reset'){
    confirmAction('デモを初期化','このブラウザーの発送依頼・画像・連絡を消去し、サンプル6件に戻します。','初期化する',async()=>{
      await commit(samples(),'初期化しました');filter='all';limit=24;query='';storeFilter='';render();
    });
    return;
  }
  if(name==='bulk'){
    confirmAction('ダミー300件を追加','検索や絞り込みを試すための架空の商品を追加します。','300件を追加する',async()=>{
      const group=Date.now();
      const extra=Array.from({length:300},(_,i)=>({
        id:crypto.randomUUID(),code:`D-${group}-${String(i+1).padStart(3,'0')}`,name:`練習用商品 ${String(i+1).padStart(3,'0')}`,
        platform:platforms[i%3],store:stores[i%3],method:'宅急便',location:`棚 ${i%10+1}`,instructions:'',state:statuses[i%4],
        qrRequired:true,qr:i%5===0?null:'demo-qr.svg',messages:[],created:group
      }));
      await commit([...extra,...items],'ダミー300件を追加しました');filter='all';query='';storeFilter='';limit=24;render();
    });
    return;
  }
  if(!item)return;
  if(name==='edit'){edit(item);return;}
  if(name==='qr'){image(item);return;}
  if(name==='upload'){upload(item);return;}
  if(name==='chat'){chat(item);return;}
  if(name==='undo'){
    const previous=statuses[statuses.indexOf(item.state)-1];
    if(previous)confirmAction('状態を戻す',`${itemInfo(item)}<p>「${states[previous]}」に戻します。</p>`,'状態を戻す',()=>put({...item,state:previous},'状態を戻しました'));
    return;
  }
  if(name==='ship'&&needsQr(item)){flash('先に管理者がQR画像を登録してください');return;}
  const [next,title,label]=transitions[name];
  if(name==='pack'){await put({...item,state:next},'梱包済みにしました');return;}
  const prompt=name==='notify'?'販売サイトで発送通知を送信済みですか？':name==='ship'?'コンビニでこの商品の発送を受け付けてもらいましたか？':'この発送依頼をキャンセルしますか？';
  confirmAction(title,`${itemInfo(item)}<p>${prompt}</p>`,label,()=>put({...item,state:next},`${states[next]}にしました`));
}
try{
  items=await load();
  if(!items){items=samples();await save(items);}
  roles.forEach(name=>document.querySelector('#'+name).addEventListener('click',()=>{
    if(role===name||saving)return;
    role=name;sessionStorage.setItem('shipping-role',role);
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

