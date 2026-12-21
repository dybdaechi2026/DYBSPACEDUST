/**
 * DYB 우주먼지 — Google Apps Script backend (운영용 1차)
 * setup() 1회 실행 → Web App 배포(나로 실행) → ADMIN_TOKEN은 Script Properties에 보관
 */
const TAB = { students:'Students', ledger:'Ledger', orders:'Orders', shop:'Shop', settings:'Settings' };

function setup() {
  const props=PropertiesService.getScriptProperties();
  let id=props.getProperty('SPREADSHEET_ID'), ss;
  if(id) ss=SpreadsheetApp.openById(id);
  else { ss=SpreadsheetApp.create('DYB 우주먼지 데이터베이스'); id=ss.getId(); props.setProperty('SPREADSHEET_ID',id); }
  ensureSheet_(ss,TAB.students,['studentId','realName','className','nickname','pinHash','color','shape','createdAt','active']);
  ensureSheet_(ss,TAB.ledger,['transactionId','createdAt','studentId','category','delta','reason','source','uniqueKey','teacher']);
  ensureSheet_(ss,TAB.orders,['orderId','createdAt','studentId','itemId','itemName','cost','status','reviewedAt','reviewedBy']);
  ensureSheet_(ss,TAB.shop,['itemId','itemName','cost','description','active']);
  ensureSheet_(ss,TAB.settings,['settingKey','settingValue']);
  const shop=ss.getSheetByName(TAB.shop);
  if(shop.getLastRow()===1) shop.getRange(2,1,4,5).setValues([
    ['homework1','숙제 1개 면제권',120,'숙제 하나를 면제받을 수 있어요.',true],
    ['vocab','단어시험 면제권',250,'선생님 확인 후 사용할 수 있어요.',true],
    ['retest','재시험 면제권',400,'재시험 대상일 때 신청할 수 있어요.',true],
    ['oral','구두 면제권',180,'구두 확인을 한 번 면제받아요.',true]
  ]);
  const settings=ss.getSheetByName(TAB.settings);
  if(settings.getLastRow()===1) settings.getRange(2,1,5,2).setValues([['stage_dust',0],['stage_meteor',500],['stage_comet',1500],['stage_star',3000],['stage_supernova',6000]]);
  if(!props.getProperty('ADMIN_TOKEN')) props.setProperty('ADMIN_TOKEN',Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,''));
  Logger.log('스프레드시트: '+ss.getUrl());
  Logger.log('ADMIN_TOKEN은 프로젝트 설정 > 스크립트 속성에서 확인(절대 학생에게 공유 금지)');
  return ss.getUrl();
}
function ensureSheet_(ss,name,headers){
  let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name);
  if(sh.getLastRow()===0) sh.appendRow(headers);
  else if(sh.getLastRow()===1&&sh.getLastColumn()===1&&!sh.getRange(1,1).getValue()) sh.getRange(1,1,1,headers.length).setValues([headers]);
  sh.setFrozenRows(1); sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#e8e7ff');
}
function doGet(e){
  const p=(e&&e.parameter)||{}, action=p.action||'health'; let out;
  try{
    if(action==='health') out={ok:true,service:'DYB Space Dust API',version:'1.1'};
    else if(action==='public') out=publicData_();
    else if(action==='teacher'){requireAdmin_(p.token);out=teacherData_();}
    else throw new Error('지원하지 않는 요청입니다.');
  }catch(err){out={ok:false,error:String(err.message||err)};}
  const json=JSON.stringify(out);
  if(p.callback&&/^[a-zA-Z_$][0-9a-zA-Z_$\.]*$/.test(p.callback)) return ContentService.createTextOutput(p.callback+'('+json+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e){
  let b={}, out;
  try{
    const raw=(e&&e.postData&&e.postData.contents)||'';
    if(e&&e.parameter&&e.parameter.payload) b=JSON.parse(e.parameter.payload);
    else if(raw.indexOf('payload=')===0) b=JSON.parse(decodeURIComponent(raw.slice(8).replace(/\+/g,' ')));
    else b=JSON.parse(raw||'{}');
    const a=b.action;
    if(a==='register') out=registerStudent_(b);
    else if(a==='login') out=studentData_(b.studentId,b.pin);
    else if(a==='profile') out=updateProfile_(b);
    else if(a==='order') out=createOrder_(b);
    else if(a==='teacherPoint'){requireAdmin_(b.token);out=addPoints_(b);}
    else if(a==='reviewOrder'){requireAdmin_(b.token);out=reviewOrder_(b);}
    else if(a==='toggleStudent'){requireAdmin_(b.token);out=toggleStudent_(b);}
    else throw new Error('지원하지 않는 요청입니다.');
  }catch(err){out={ok:false,error:String(err.message||err)};}
  // Form-targeted iframe transport: return the result to the calling page without exposing it in a URL.
  const nonce=String(b.nonce||'').replace(/[^a-zA-Z0-9_-]/g,'');
  const payload=JSON.stringify({nonce:nonce,result:out}).replace(/</g,'\\u003c');
  return HtmlService.createHtmlOutput('<!doctype html><meta charset="utf-8"><script>parent.postMessage('+payload+',"*");</script>');
}
function db_(){const id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');if(!id)throw new Error('서버 초기화가 필요합니다.');return SpreadsheetApp.openById(id);}
function rows_(name){const sh=db_().getSheetByName(name);if(!sh)return [];const v=sh.getDataRange().getValues();return v.length<2?[]:v.slice(1);}
function balance_(id){return rows_(TAB.ledger).filter(r=>String(r[2])===String(id)).reduce((s,r)=>s+Number(r[4]||0),0);}
function active_(v){return v===true||String(v).toUpperCase()==='TRUE';}
function stage_(points){const s=rows_(TAB.settings).map(r=>[String(r[0]),Number(r[1])]);let result='먼지';for(const [k,n] of s){if(points>=n)result=({stage_dust:'먼지',stage_meteor:'운석',stage_comet:'혜성',stage_star:'별',stage_supernova:'초신성'})[k]||result;}return result;}
function publicData_(){
  const students=rows_(TAB.students).filter(r=>active_(r[8])&&r[3]).map(r=>({studentId:String(r[0]),nickname:String(r[3]),color:String(r[5]||'#8f9ff0'),shape:String(r[6]||'round'),points:balance_(r[0]),stage:stage_(balance_(r[0]))}));
  students.sort((a,b)=>b.points-a.points);
  const today=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');
  const daily=rows_(TAB.ledger).filter(r=>r[1] instanceof Date&&Utilities.formatDate(r[1],Session.getScriptTimeZone(),'yyyy-MM-dd')===today);
  const totals={};daily.forEach(r=>{const id=String(r[2]);totals[id]=(totals[id]||0)+Number(r[4]||0);});
  const byId={};rows_(TAB.students).forEach(r=>byId[String(r[0])]=String(r[3]||''));
  const todayTop=Object.keys(totals).map(id=>({nickname:byId[id]||'우주먼지',points:totals[id]})).sort((a,b)=>b.points-a.points)[0]||null;
  const shop=rows_(TAB.shop).filter(r=>active_(r[4])).map(r=>({itemId:String(r[0]),itemName:String(r[1]),cost:Number(r[2]),description:String(r[3]||'')}));
  return {ok:true,students:students,todayTop:todayTop,shop:shop};
}
function teacherData_(){
  const students=rows_(TAB.students).map(r=>({studentId:r[0],realName:r[1],className:r[2],nickname:r[3],active:active_(r[8]),points:balance_(r[0])}));
  const ledger=rows_(TAB.ledger).map(r=>({transactionId:r[0],createdAt:r[1],studentId:r[2],category:r[3],delta:r[4],reason:r[5],teacher:r[8]}));
  const orders=rows_(TAB.orders).map(r=>({orderId:r[0],createdAt:r[1],studentId:r[2],itemName:r[4],cost:r[5],status:r[6]}));
  return {ok:true,students:students,ledger:ledger,orders:orders,shop:rows_(TAB.shop)};
}
function requireAdmin_(token){const saved=PropertiesService.getScriptProperties().getProperty('ADMIN_TOKEN');if(!saved||!token||token!==saved)throw new Error('선생님 인증에 실패했습니다.');}
function hashPin_(pin,salt){return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+pin,Utilities.Charset.UTF_8));}
function findStudent_(id){const sh=db_().getSheetByName(TAB.students),v=sh.getDataRange().getValues();for(let i=1;i<v.length;i++)if(String(v[i][0])===String(id))return {sheet:sh,row:i+1,data:v[i]};return null;}
function verifyStudent_(id,pin){const found=findStudent_(id);if(!found||!active_(found.data[8]))throw new Error('학생 정보를 찾을 수 없거나 비활성 상태입니다.');const parts=String(found.data[4]||'').split('$');if(parts.length!==2||hashPin_(String(pin||''),parts[0])!==parts[1])throw new Error('학생 번호 또는 PIN이 올바르지 않습니다.');return found;}
function registerStudent_(b){
  const name=String(b.realName||'').trim(),cls=String(b.className||'').trim(),nick=String(b.nickname||'').trim(),pin=String(b.pin||'');
  if(!name||!cls||!nick||!/^\d{4}$/.test(pin))throw new Error('이름, 반, 별 이름과 숫자 4자리 PIN을 입력해 주세요.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const sh=db_().getSheetByName(TAB.students),all=sh.getDataRange().getValues();
    if(all.slice(1).some(r=>String(r[1]).trim()===name&&String(r[2]).trim()===cls))throw new Error('같은 반에 동일한 이름으로 등록된 학생이 있습니다. 선생님께 확인해 주세요.');
    if(all.slice(1).some(r=>String(r[3]).trim().toLowerCase()===nick.toLowerCase()))throw new Error('이미 사용 중인 별 이름입니다.');
    const id='S'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase(),salt=Utilities.getUuid();
    sh.appendRow([id,name,cls,nick,salt+'$'+hashPin_(pin,salt),'#8f9ff0','round',new Date(),true]);
    return {ok:true,studentId:id,nickname:nick,message:'등록이 완료되었습니다. 학생 번호를 꼭 저장해 주세요.'};
  }finally{lock.releaseLock();}
}
function studentData_(id,pin){
  const f=verifyStudent_(id,pin),p=balance_(id),pending=rows_(TAB.orders).filter(r=>String(r[2])===String(id)&&String(r[6])==='pending').reduce((s,r)=>s+Number(r[5]||0),0);
  return {ok:true,student:{studentId:String(id),nickname:String(f.data[3]),color:String(f.data[5]||'#8f9ff0'),shape:String(f.data[6]||'round'),points:p,availablePoints:p-pending,stage:stage_(p)}};
}
function updateProfile_(b){
  const f=verifyStudent_(b.studentId,b.pin),nick=String(b.nickname||f.data[3]).trim(),color=String(b.color||f.data[5]),shape=String(b.shape||f.data[6]);
  if(!nick||nick.length>10)throw new Error('별 이름은 1~10자로 입력해 주세요.');
  if(!/^#[0-9a-fA-F]{6}$/.test(color))throw new Error('색상 값이 올바르지 않습니다.');
  if(!['round','star','crystal','heart','ring','comet','flower','moon'].includes(shape))throw new Error('별 모양이 올바르지 않습니다.');
  const dupe=rows_(TAB.students).some(r=>String(r[0])!==String(b.studentId)&&String(r[3]).toLowerCase()===nick.toLowerCase());
  if(dupe)throw new Error('이미 사용 중인 별 이름입니다.');
  f.sheet.getRange(f.row,4,1,4).setValues([[nick,f.data[4],color,shape]]);
  return studentData_(b.studentId,b.pin);
}
function createOrder_(b){
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const f=verifyStudent_(b.studentId,b.pin),item=rows_(TAB.shop).find(r=>String(r[0])===String(b.itemId)&&active_(r[4]));
    if(!item)throw new Error('판매 중인 상품이 아닙니다.');
    const cost=Number(item[2]),balance=balance_(b.studentId);
    const pending=rows_(TAB.orders).filter(r=>String(r[2])===String(b.studentId)&&String(r[6])==='pending').reduce((s,r)=>s+Number(r[5]||0),0);
    if(balance-pending<cost)throw new Error('사용 가능한 포인트가 부족합니다.');
    const id='O'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
    db_().getSheetByName(TAB.orders).appendRow([id,new Date(),b.studentId,item[0],item[1],cost,'pending','','']);
    return {ok:true,orderId:id,status:'pending',message:'신청 완료! 선생님 승인 후 포인트가 차감됩니다.',student:studentData_(b.studentId,b.pin).student};
  }finally{lock.releaseLock();}
}
function addPoints_(b){
  const id=String(b.studentId||''),delta=Number(b.delta),reason=String(b.reason||'').trim(),key=String(b.uniqueKey||'');
  if(!id||!findStudent_(id))throw new Error('학생 정보를 찾을 수 없습니다.');
  if(!Number.isFinite(delta)||delta===0||Math.abs(delta)>10000||!reason)throw new Error('포인트(±1~10,000)와 사유를 확인해 주세요.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    if(key&&rows_(TAB.ledger).some(r=>String(r[7])===key))return {ok:true,duplicate:true,message:'이미 처리된 중복 요청입니다.'};
    db_().getSheetByName(TAB.ledger).appendRow(['T'+Utilities.getUuid().replace(/-/g,'').slice(0,10),new Date(),id,String(b.category||'manual'),delta,reason,'teacher',key,String(b.teacher||'teacher')]);
    return {ok:true,balance:balance_(id)};
  }finally{lock.releaseLock();}
}
function reviewOrder_(b){
  const id=String(b.orderId||''),decision=String(b.decision||'');
  if(!['approved','rejected'].includes(decision))throw new Error('승인 또는 반려만 가능합니다.');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try{
    const ss=db_(),sh=ss.getSheetByName(TAB.orders),data=sh.getDataRange().getValues();
    for(let i=1;i<data.length;i++)if(String(data[i][0])===id){
      if(String(data[i][6])!=='pending')throw new Error('이미 처리된 주문입니다.');
      const sid=String(data[i][2]),cost=Number(data[i][5]);
      if(decision==='approved'){
        const pendingOther=rows_(TAB.orders).filter(r=>String(r[2])===sid&&String(r[6])==='pending'&&String(r[0])!==id).reduce((s,r)=>s+Number(r[5]||0),0);
        if(balance_(sid)-pendingOther<cost)throw new Error('잔여 포인트가 부족합니다.');
        sh.getRange(i+1,7,1,3).setValues([['approved',new Date(),String(b.teacher||'teacher')]]);
        ss.getSheetByName(TAB.ledger).appendRow(['T'+Utilities.getUuid().replace(/-/g,'').slice(0,10),new Date(),sid,'purchase',-cost,'구매 승인: '+data[i][4],'shop',id,String(b.teacher||'teacher')]);
      }else sh.getRange(i+1,7,1,3).setValues([['rejected',new Date(),String(b.teacher||'teacher')]]);
      return {ok:true};
    }
    throw new Error('주문을 찾을 수 없습니다.');
  }finally{lock.releaseLock();}
}
function toggleStudent_(b){
  const f=findStudent_(b.studentId);if(!f)throw new Error('학생 정보를 찾을 수 없습니다.');
  f.sheet.getRange(f.row,9).setValue(b.active===true);return {ok:true};
}
