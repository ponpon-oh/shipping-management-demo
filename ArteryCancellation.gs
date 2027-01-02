// Artery -> 発送管理。RPC 公開関数には含めない。
const CANCEL_LEDGER_ = 'Artery取消履歴';
const CANCEL_KEY_ = 'ARTERY_CANCEL_SECRET';

function prepareArterySecret_() {
  locked_(()=>{
    const props=PropertiesService.getScriptProperties();
    if(!props.getProperty(CANCEL_KEY_)){
      props.setProperty(CANCEL_KEY_,(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,''));
    }
  });
}

function cancelError_(code) {
  const error=new Error(code);
  error.cancelCode=code;
  throw error;
}

function cancelId_(value) {
  if(typeof value!=='string'||!/^[A-Za-z0-9_-]{1,128}$/.test(value))cancelError_('INVALID_EVENT');
  return value;
}

function signedCancel_(raw,secret,now) {
  if(!secret||secret.length<32)cancelError_('NOT_CONFIGURED');
  if(!raw||typeof raw.payload!=='string'||raw.payload.length>16000||
     !Number.isSafeInteger(raw.timestamp)||Math.abs(now-raw.timestamp)>300000||
     typeof raw.signature!=='string'||!/^[a-f0-9]{64}$/.test(raw.signature))cancelError_('UNAUTHORIZED');
  const message='artery.cancel.v1\n'+raw.timestamp+'\n'+raw.payload;
  const mac=Utilities.computeHmacSha256Signature(message,secret,Utilities.Charset.UTF_8);
  let diff=0;
  for(let i=0;i<32;i++)diff|=(mac[i]&255)^parseInt(raw.signature.slice(i*2,i*2+2),16);
  if(diff!==0)cancelError_('UNAUTHORIZED');
  let data;
  try {data=JSON.parse(raw.payload);}catch(e){cancelError_('INVALID_EVENT');}
  if(data?.version===1&&data.source==='artery'&&data.scope==='ping'&&Object.keys(data).length===3)
    return {scope:'ping'};
  if(!data||data.version!==1||data.source!=='artery'||!['order','group','partial'].includes(data.scope))
    cancelError_('INVALID_EVENT');
  const lines=data.cancelledLineIds??[];
  if(!Array.isArray(lines)||lines.length>100||data.scope==='partial'&&!lines.length)cancelError_('INVALID_EVENT');
  const group=data.scope==='order'?'':cancelId_(data.parcelGroupId);
  if(data.scope==='order'&&data.parcelGroupId)cancelError_('INVALID_EVENT');
  if(data.parcelCount!=null&&(data.scope==='order'||!Number.isInteger(data.parcelCount)||data.parcelCount<1||data.parcelCount>20))
    cancelError_('INVALID_EVENT');
  return {version:1,source:'artery',eventId:cancelId_(data.eventId),sourceOrderId:cancelId_(data.sourceOrderId),
    scope:data.scope,parcelGroupId:group,cancelledLineIds:[...new Set(lines.map(cancelId_))].sort(),parcelCount:data.parcelCount??null};
}

function cancelPost_(e) {
  try {
    const props=PropertiesService.getScriptProperties();
    const raw=e.postData.contents;
    if(raw.length>60000)cancelError_('INVALID_EVENT');
    let body;
    try {body=JSON.parse(raw);}catch(err){cancelError_('INVALID_EVENT');}
    const event=signedCancel_(body,props.getProperty(CANCEL_KEY_),TS());
    if(event.scope==='ping')return {ok:true,scope:'ping',version:1};
    return locked_(()=>{
      const book=SpreadsheetApp.openById(props.getProperty('ORDERS_DB'));
      return acceptCancel_({orders:book.getSheetByName('発送依頼')},event);
    });
  }catch(error){
    return {ok:false,error:error.cancelCode||'RETRY',retryable:!error.cancelCode||error.cancelCode==='NOT_CONFIGURED'};
  }
}

function cancelLog_(ctx) {
  return ctx.orders.getParent().getSheetByName(CANCEL_LEDGER_);
}
function cancelRows_(sheet) {
  return sheet&&sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,3).getValues():[];
}
function cancelMatches_(event,ext) {
  return ext?.source==='artery'&&ext.sourceOrderId===event.sourceOrderId&&
    (event.scope==='order'||ext.parcelGroupId===event.parcelGroupId);
}
function checkArteryDraft_(ctx,payload) {
  const events=cancelRows_(cancelLog_(ctx));
  if(events.some(([,json])=>cancelMatches_(JSON.parse(json),payload)))
    throw Error('Arteryで取消済みの出荷または荷物です。以前の下書きは登録できません。管理者が要確認を確認してください。');
}

function cancellationPlan_(rows,event) {
  const result={ok:true,eventId:event.eventId,duplicate:false,cancelled:0,alreadyCancelled:0,
    unregistered:0,needsReview:0,changed:0,parcelIds:[],orderIds:[],missingParcelIds:[]};
  const steps=[];
  const present=new Set();
  let count=event.parcelCount||0;
  for(const [id,,json] of rows){
    const order=JSON.parse(json), ext=order.external;
    if(!cancelMatches_(event,ext))continue;
    present.add(ext.number);
    if(event.scope!=='order')count=Math.max(count,ext.parcelCount||ext.assignment?.length||0);
    const partial=event.scope==='partial';
    const unknown=partial&&(!ext.items?.length||ext.items.some(item=>!item.lineId));
    const ids=partial?event.cancelledLineIds:[];
    if(partial&&!unknown&&!ext.items.some(item=>ids.includes(item.lineId)))continue;
    result.parcelIds.push(ext.parcelId);
    result.orderIds.push(id);
    if(order.state==='cancelled'){result.alreadyCancelled++;continue;}
    const shipped=['done','notified'].includes(order.state);
    const action=shipped?'shipped':partial?'hold':'cancel';
    const past=order.arteryCancel;
    if(action==='cancel')result.cancelled++;
    else result.needsReview++;
    if(past&&(past.full||partial&&ids.every(k=>past.lines.includes(k))))continue;
    steps.push({id,action,unknown});
  }
  if(!present.size&&!count)result.unregistered=1;
  if(event.scope==='partial'&&present.size&&!result.orderIds.length)result.lineMismatch=true;
  for(let n=1;n<=count;n++)if(!present.has(n)){
    result.unregistered++;
    result.missingParcelIds.push(event.parcelGroupId+':'+n);
  }
  result.changed=steps.length;
  return {event,at:TS(),steps,result};
}

function cancelState_(item,state,kind,by,eventId) {
  const from=item.state;
  item.state=state;
  item.stateRevision=(item.stateRevision||0)+1;
  item.statusHistory=[{at:TS(),by,from,to:state,kind,eventId},...(item.statusHistory||[])].slice(0,20);
}

function applyCancelPlan_(ctx,plan) {
  for(const step of plan.steps){
    const record=find_(ctx.orders,step.id);
    if(!record||!cancelMatches_(plan.event,record.item.external))throw Error('荷物を再確認してください。');
    const item=record.item;
    const old=item.arteryCancel;
    if(old?.eventId===plan.event.eventId)continue;
    item.arteryCancel={eventId:plan.event.eventId,at:plan.at,full:plan.event.scope!=='partial',
      lines:[...new Set([...(old?.lines||[]),...plan.event.cancelledLineIds])],
      unknown:!!step.unknown,review:step.action==='cancel'?'':step.action};
    const next=step.action==='cancel'?'cancelled':step.action==='hold'?'hold':item.state;
    cancelState_(item,next,'arteryCancel','artery',plan.event.eventId);
    writeOrder_(ctx,record,item);
  }
}

// Write-ahead receipt. Only one pending row can exist under the script lock.
// Before allowing the next edit, replay interrupted writes using the per-parcel event marker.
function finishCancel_(ctx,sheet) {
  const end=sheet?.getLastRow()||0;
  if(end<2)return;
  const [status,,json]=sheet.getRange(end,1,1,3).getValues()[0];
  if(status==='pending'){
    applyCancelPlan_(ctx,JSON.parse(json));
    sheet.getRange(end,1).setValue('committed');
    SpreadsheetApp.flush();
  }
}

function acceptCancel_(ctx,event) {
  let sheet=cancelLog_(ctx);
  if(!sheet){
    sheet=ctx.orders.getParent().insertSheet(CANCEL_LEDGER_);
  }
  if(!sheet.getLastRow())sheet.appendRow(['状態','取消情報','処理結果と対象','受信日時']);
  finishCancel_(ctx,sheet);
  const encoded=JSON.stringify(event);
  const prior=cancelRows_(sheet).find(([,body])=>JSON.parse(body).eventId===event.eventId);
  if(prior){
    if(prior[1]!==encoded)cancelError_('EVENT_CONFLICT');
    return {...JSON.parse(prior[2]).result,duplicate:true,changed:0,cancelled:0};
  }
  const plan=cancellationPlan_(rows_(ctx.orders),event);
  const data=JSON.stringify(plan);
  if(data.length>48000)cancelError_('EVENT_TOO_LARGE');
  sheet.appendRow(['pending',encoded,data,plan.at]);
  SpreadsheetApp.flush();
  finishCancel_(ctx,sheet);
  return plan.result;
}

function cancellationGuard_(item) {
  if(item?.arteryCancel?.review||item?.arteryCancel&&item.state==='cancelled')
    throw Error('Arteryの出荷取消が届いています。最新の一覧を確認してください。');
}

// Operator confirms remaining quantities. No SKU/name matching for legacy imports.
function reviewArtery(key,id,version,action,quantities,note) {
  const ctx=context_(key);
  if(ctx.role!=='admin')throw Error('管理者のみ確認できます。');
  return locked_(()=>{
    finishCancel_(ctx,cancelLog_(ctx));
    const record=find_(ctx.orders,id_(id));
    const item=record?.item, cancel=item?.arteryCancel;
    if(!cancel?.review||record.version!==version||item.external?.source!=='artery')
      throw Error('状態が変わりました。再度確認してください。');
    const reason=text_(note,240,true);
    const previousState=item.state;
    if(cancel.review==='shipped'){
      if(action!=='ack'||!['done','notified'].includes(item.state))throw Error('発送後は確認のみ可能です。');
    }else if(item.state==='hold'&&action==='cancel'){
      item.state='cancelled';
    }else if(item.state==='hold'&&action==='resume'){
      const parts=item.external.items;
      if(!Array.isArray(quantities)||quantities.length!==parts.length)throw Error('全明細の残数を入力してください。');
      const remain=parts.flatMap((part,i)=>{
        const n=quantities[i];
        if(!Number.isInteger(n)||n<0||n>part.quantity||n&&cancel.lines.includes(part.lineId))
          throw Error('取消明細は0、他の明細は元の数量以下にしてください。');
        if(!n)return [];
        const components=part.components.map(c=>{
          const units=c.quantity*n/part.quantity;
          if(!Number.isInteger(units))throw Error('構成SKUの数量が割り切れません。');
          return {...c,quantity:units};
        });
        return [{...part,quantity:n,components}];
      });
      if(!remain.length)throw Error('残る商品がなければ荷物をキャンセルしてください。');
      if(cancel.unknown&&remain.every((r,i)=>r.quantity===parts[i].quantity)&&remain.length===parts.length&&
         !reason.startsWith('対象外確認:'))throw Error('旧明細で変更なしの場合は「対象外確認:」から始まる確認理由が必要です。');
      const memo=remain.map(r=>[r.label+'｜商品コード '+r.code+'｜販売コード '+r.salesCode+'｜数量 '+r.quantity,
        ...r.components.map(c=>'  '+c.skuCode+' '+c.name+' '+c.quantity+'点')].join('\n')).join('\n');
      if(memo.length>ARTERY_MEMO_LIMIT)throw Error('発送メモが長すぎます。');
      if(parts[0].lineId!==remain[0].lineId||parts[0].code!==remain[0].code){
        item.color=remain[0].color||'';
        item.size=remain[0].size||'';
      }
      item.external.items=remain;
      item.code=remain[0].code;
      item.name=remain[0].name;
      item.instructions=memo;
      if(!remain.some(r=>r.photoUrl===item.photoUrl))item.photoUrl=remain[0].photoUrl||'';
      item.qrRevision=(item.qrRevision??(item.qr?1:0))+1;
      item.qr=null;
      item.state='waiting';
    }else throw Error('確認操作が不正です。');
    const target=item.state;
    item.state=previousState;
    item.arteryCancel={...cancel,review:'',resolvedAt:TS(),note:reason};
    cancelState_(item,target,'arteryReview','admin',cancel.eventId);
    if(JSON.stringify(item).length>49000)throw Error('データ容量を確認してください。');
    const saved=writeOrder_(ctx,record,item);
    audit_(ctx,'Artery 取消確認 '+cancel.eventId+' '+action+' '+item.id+' '+reason);
    return saved;
  });
}
