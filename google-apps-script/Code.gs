/**
 * DYB 우주먼지 — Google Apps Script backend
 * 1) Paste this file into script.google.com
 * 2) Run setup() once and approve permissions
 * 3) Deploy as Web app (Execute as: Me)
 *
 * IMPORTANT: Keep ADMIN_TOKEN in Script Properties. Never put it in GitHub/frontend.
 */
const TAB = {
  students: 'Students',
  ledger: 'Ledger',
  orders: 'Orders',
  shop: 'Shop',
  settings: 'Settings'
};

function setup() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SPREADSHEET_ID');
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('DYB 우주먼지 데이터베이스');
    id = ss.getId();
    props.setProperty('SPREADSHEET_ID', id);
  }
  ensureSheet_(ss, TAB.students, ['studentId','realName','className','nickname','pinHash','color','shape','createdAt','active']);
  ensureSheet_(ss, TAB.ledger, ['transactionId','createdAt','studentId','category','delta','reason','source','uniqueKey','teacher']);
  ensureSheet_(ss, TAB.orders, ['orderId','createdAt','studentId','itemId','itemName','cost','status','reviewedAt','reviewedBy']);
  ensureSheet_(ss, TAB.shop, ['itemId','itemName','cost','description','active']);
  ensureSheet_(ss, TAB.settings, ['settingKey','settingValue']);
  const shop = ss.getSheetByName(TAB.shop);
  if (shop.getLastRow() === 1) {
    shop.getRange(2,1,4,5).setValues([
      ['homework1','숙제 1개 면제권',120,'숙제 하나를 면제받을 수 있어요.',true],
      ['vocab','단어시험 면제권',250,'선생님 확인 후 사용할 수 있어요.',true],
      ['retest','재시험 면제권',400,'재시험 대상일 때 신청할 수 있어요.',true],
      ['oral','구두 면제권',180,'구두 확인을 한 번 면제받아요.',true]
    ]);
  }
  const settings = ss.getSheetByName(TAB.settings);
  if (settings.getLastRow() === 1) {
    settings.getRange(2,1,5,2).setValues([
      ['stage_dust',0],['stage_meteor',500],['stage_comet',1500],['stage_star',3000],['stage_supernova',6000]
    ]);
  }
  if (!props.getProperty('ADMIN_TOKEN')) {
    props.setProperty('ADMIN_TOKEN', Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,''));
  }
  Logger.log('스프레드시트 생성 완료: ' + ss.getUrl());
  Logger.log('선생님 인증 토큰은 Apps Script > 프로젝트 설정 > 스크립트 속성에서 ADMIN_TOKEN을 확인하세요. 외부에 공유하지 마세요.');
  return ss.getUrl();
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  else if (sh.getLastRow() === 1 && sh.getLastColumn() === 1 && !sh.getRange(1,1).getValue()) sh.getRange(1,1,1,headers.length).setValues([headers]);
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,headers.length).setFontWeight('bold').setBackground('#e8e7ff');
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  const action = p.action || 'health';
  let result;
  try {
    if (action === 'health') result = {ok:true, service:'DYB Space Dust API'};
    else if (action === 'public') result = publicData_();
    else if (action === 'teacher') {
      requireAdmin_(p.token);
      result = teacherData_();
    } else throw new Error('지원하지 않는 요청입니다.');
  } catch (err) {
    result = {ok:false, error:String(err.message || err)};
  }
  const json = JSON.stringify(result);
  if (p.callback && /^[a-zA-Z_$][0-9a-zA-Z_$\.]*$/.test(p.callback)) {
    return ContentService.createTextOutput(p.callback + '(' + json + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let body = {};
  try {
    const raw = (e.postData && e.postData.contents) || '';
    if (e.parameter && e.parameter.payload) body = JSON.parse(e.parameter.payload);
    else if (raw.indexOf('payload=') === 0) body = JSON.parse(decodeURIComponent(raw.slice(8).replace(/\\+/g, ' ')));
    else body = JSON.parse(raw || '{}');
    const a = body.action;
    let result;
    if (a === 'register') result = registerStudent_(body);
    else if (a === 'profile') result = updateProfile_(body);
    else if (a === 'order') result = createOrder_(body);
    else if (a === 'teacherPoint') { requireAdmin_(body.token); result = addPoints_(body); }
    else if (a === 'reviewOrder') { requireAdmin_(body.token); result = reviewOrder_(body); }
    else throw new Error('지원하지 않는 요청입니다.');
    return json_(result);
  } catch (err) {
    return json_({ok:false,error:String(err.message || err)});
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function db_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')); }
function rows_(sheetName) {
  const v = db_().getSheetByName(sheetName).getDataRange().getValues();
  return v.length < 2 ? [] : v.slice(1);
}
function publicData_() {
  const students = rows_(TAB.students).filter(r => r[8] !== false && r[8] !== 'FALSE' && r[3]).map(r => ({
    nickname:String(r[3]), color:String(r[5] || '#8f9ff0'), shape:String(r[6] || 'round')
  }));
  return {ok:true, students:students};
}
function teacherData_() {
  const students = rows_(TAB.students).map(r => ({studentId:r[0],realName:r[1],className:r[2],nickname:r[3],active:r[8]}));
  const ledger = rows_(TAB.ledger).map(r => ({createdAt:r[1],studentId:r[2],category:r[3],delta:r[4],reason:r[5]}));
  const orders = rows_(TAB.orders).map(r => ({orderId:r[0],createdAt:r[1],studentId:r[2],itemName:r[4],cost:r[5],status:r[6]}));
  return {ok:true,students:students,ledger:ledger,orders:orders};
}
function requireAdmin_(token) {
  const saved = PropertiesService.getScriptProperties().getProperty('ADMIN_TOKEN');
  if (!saved || !token || token !== saved) throw new Error('선생님 인증에 실패했습니다.');
}
function hashPin_(pin, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}
function registerStudent_(b) {
  const name = String(b.realName || '').trim(), cls = String(b.className || '').trim();
  const nick = String(b.nickname || '').trim(), pin = String(b.pin || '');
  if (!name || !cls || !nick || !/^\d{4}$/.test(pin)) throw new Error('이름, 반, 별 이름, 숫자 4자리 PIN을 입력해 주세요.');
  const sh = db_().getSheetByName(TAB.students);
  const id = 'S' + Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  const salt = Utilities.getUuid();
  sh.appendRow([id,name,cls,nick,salt + '$' + hashPin_(pin,salt),'#8f9ff0','round',new Date(),true]);
  return {ok:true,studentId:id,message:'등록 신청이 완료되었습니다.'};
}
function updateProfile_(b) {
  const id = String(b.studentId || ''), pin = String(b.pin || '');
  const sh = db_().getSheetByName(TAB.students), data = sh.getDataRange().getValues();
  for (let i=1;i<data.length;i++) if (String(data[i][0])===id) {
    const stored=String(data[i][4]||'').split('$');
    if (stored.length!==2 || hashPin_(pin,stored[0])!==stored[1]) throw new Error('학생 인증 정보가 올바르지 않습니다.');
    sh.getRange(i+1,4,1,4).setValues([[String(b.nickname||data[i][3]).trim(),stored.join('$'),String(b.color||data[i][5]),String(b.shape||data[i][6])]]);
    return {ok:true};
  }
  throw new Error('학생 정보를 찾을 수 없습니다.');
}
function createOrder_(b) {
  const id=String(b.studentId||''), pin=String(b.pin||''), itemId=String(b.itemId||'');
  const ss=db_(), students=ss.getSheetByName(TAB.students).getDataRange().getValues();
  let student=null;
  for(let i=1;i<students.length;i++) if(String(students[i][0])===id) student=students[i];
  if(!student) throw new Error('학생 정보를 찾을 수 없습니다.');
  const s=String(student[4]||'').split('$');
  if(s.length!==2 || hashPin_(pin,s[0])!==s[1]) throw new Error('학생 인증 정보가 올바르지 않습니다.');
  const shop=rows_(TAB.shop).find(r=>String(r[0])===itemId && (r[4]===true || r[4]==='TRUE'));
  if(!shop) throw new Error('판매 중인 상품이 아닙니다.');
  const orderId='O'+Utilities.getUuid().replace(/-/g,'').slice(0,10).toUpperCase();
  ss.getSheetByName(TAB.orders).appendRow([orderId,new Date(),id,itemId,shop[1],Number(shop[2]),'pending','','']);
  return {ok:true,orderId,status:'pending',message:'선생님 승인 대기 중입니다.'};
}
function addPoints_(b) {
  const id=String(b.studentId||''), delta=Number(b.delta), reason=String(b.reason||'').trim();
  if(!id || !Number.isFinite(delta) || delta===0 || !reason) throw new Error('학생, 포인트, 사유를 확인해 주세요.');
  db_().getSheetByName(TAB.ledger).appendRow(['T'+Utilities.getUuid().slice(0,8),new Date(),id,String(b.category||'manual'),delta,reason,'teacher',String(b.uniqueKey||''),String(b.teacher||'')]);
  return {ok:true};
}
function reviewOrder_(b) {
  const id=String(b.orderId||''), decision=String(b.decision||'');
  if(!['approved','rejected'].includes(decision)) throw new Error('승인 또는 반려만 가능합니다.');
  const ss=db_(), sh=ss.getSheetByName(TAB.orders), data=sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++) if(String(data[i][0])===id) {
    if(String(data[i][6])!=='pending') throw new Error('이미 처리된 주문입니다.');
    if(decision==='approved') {
      const studentId=String(data[i][2]), cost=Number(data[i][5]);
      const ledger=rows_(TAB.ledger).filter(r=>String(r[2])===studentId).reduce((sum,r)=>sum+Number(r[4]||0),0);
      if(ledger<cost) throw new Error('잔여 포인트가 부족합니다.');
      sh.getRange(i+1,7,1,3).setValues([['approved',new Date(),String(b.teacher||'teacher')]]);
      ss.getSheetByName(TAB.ledger).appendRow(['T'+Utilities.getUuid().slice(0,8),new Date(),studentId,'purchase',-cost,'구매 승인: '+data[i][4],'shop',id,String(b.teacher||'teacher')]);
    } else sh.getRange(i+1,7,1,3).setValues([['rejected',new Date(),String(b.teacher||'teacher')]]);
    return {ok:true};
  }
  throw new Error('주문을 찾을 수 없습니다.');
}
