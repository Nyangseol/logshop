const ORDER_SHEET_NAME = 'orders';
const FEEDBACK_SHEET_NAME = 'feedback';
const STATUS_SHEET_NAME = 'status';
const ORDER_HEADERS = ['orderCode','nickname','quantity','unitPrice','totalPrice','status','createdAt','itemsJson','pinHash','requestNote'];

function doGet(e) {
  const p=(e&&e.parameter)||{};
  if(String(p.mode||'')==='lookup') return lookupOrder(p);
  if(String(p.mode||'')==='repeat') return repeatCheck(p);
  const sh=getSheet(STATUS_SHEET_NAME,['status','updatedAt']);
  const last=sh.getLastRow();
  const status=last>=2?String(sh.getRange(last,1).getValue()||'접속종료'):'접속종료';
  return json({ok:true,status});
}
function doPost(e) {
  const lock=LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const data=JSON.parse((e&&e.postData&&e.postData.contents)||'{}');
    if(data.type==='feedback') {
      const sh=getSheet(FEEDBACK_SHEET_NAME,['createdAt','nickname','requestedItem','suggestion']);
      sh.appendRow([new Date(),String(data.nickname||'익명'),String(data.requestedItem||''),String(data.suggestion||'')]);
      notifyDiscord('📩 **벚꽃 숲속 상점 건의사항**\n닉네임: '+(data.nickname||'익명')+'\n내용: '+(data.suggestion||'-'));
      return json({ok:true,type:'feedback'});
    }
    const nick=String(data.nickname||'').trim();
    const pin=String(data.pin||'');
    const code=String(data.orderCode||'').trim();
    const items=Array.isArray(data.items)?data.items:[];
    if(!nick||!/^\d{4}$/.test(pin)||!/^\d{4}$/.test(code)||!items.length) return json({ok:false,error:'필수 주문 정보가 누락되었습니다.'});
    const cleanItems=items.map(x=>({id:String(x.id||''),name:String(x.name||''),quantity:Math.max(1,Number(x.quantity)||1),unitPrice:Math.max(0,Number(x.unitPrice)||0),totalPrice:Math.max(0,Number(x.totalPrice)||0)}));
    const total=cleanItems.reduce((s,x)=>s+x.totalPrice,0);
    const sh=getSheet(ORDER_SHEET_NAME,ORDER_HEADERS);
    ensureHeaders(sh);
    const count=cleanItems.reduce((s,x)=>s+x.quantity,0);
    sh.appendRow([code,nick,count,0,total,'주문 접수',new Date(),JSON.stringify(cleanItems),hashPin(pin),String(data.requestNote||'').slice(0,300)]);
    const detail=cleanItems.map(x=>x.name+' '+x.quantity+'개').join(', ');
    notifyDiscord('🌸 **벚꽃 숲속 상점 새 주문**\n주문번호: '+code+'\n닉네임: '+nick+'\n상품: '+detail+'\n금액: '+total.toLocaleString('ko-KR')+'G\n요청사항: '+(data.requestNote||'없음'));
    return json({ok:true,orderCode:code});
  } catch(err) {
    return json({ok:false,error:String(err)});
  } finally { try{lock.releaseLock();}catch(_){} }
}
function getSheet(name,headers) {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  let sh=ss.getSheetByName(name);
  if(!sh){sh=ss.insertSheet(name);sh.appendRow(headers);}
  return sh;
}
function ensureHeaders(sh) {
  const current=sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1)).getValues()[0];
  ORDER_HEADERS.forEach((h,i)=>{if(String(current[i]||'')!==h) sh.getRange(1,i+1).setValue(h);});
}
function hashPin(pin) {
  const props=PropertiesService.getScriptProperties();
  let salt=props.getProperty('ORDER_PIN_SALT');
  if(!salt){salt=Utilities.getUuid()+Utilities.getUuid();props.setProperty('ORDER_PIN_SALT',salt);}
  const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,salt+':'+pin);
  return bytes.map(b=>(b+256).toString(16).slice(-2)).join('');
}
function lookupOrder(p) {
  const nick=String(p.name||'').trim().toLowerCase(), pin=String(p.pin||'');
  if(!nick||!/^\d{4}$/.test(pin)) return json({ok:false,orders:[]});
  const sh=getSheet(ORDER_SHEET_NAME,ORDER_HEADERS); ensureHeaders(sh);
  const rows=sh.getDataRange().getValues(), found=[];
  for(let i=1;i<rows.length;i++){
    const r=rows[i], status=String(r[5]||'주문 접수');
    if(String(r[1]||'').trim().toLowerCase()!==nick||String(r[8]||'')!==hashPin(pin)) continue;
    if(['완료','취소','보관'].some(k=>status.includes(k))) continue;
    let items=[];try{items=JSON.parse(String(r[7]||'[]'));}catch(_){}
    found.push({orderCode:String(r[0]),nickname:String(r[1]),items,totalPrice:Number(r[4]||0),status,requestNote:String(r[9]||''),createdAt:r[6]});
  }
  return json({ok:true,orders:found});
}
function repeatCheck(p) {
  const nick=String(p.name||'').trim().toLowerCase();
  const sh=getSheet(ORDER_SHEET_NAME,ORDER_HEADERS), rows=sh.getDataRange().getValues();
  let count=0;for(let i=1;i<rows.length;i++)if(String(rows[i][1]||'').trim().toLowerCase()===nick)count++;
  return json({ok:true,isRepeat:count>0,orderCount:count});
}
function notifyDiscord(message) {
  const url=PropertiesService.getScriptProperties().getProperty('DISCORD_WEBHOOK_URL');
  if(!url) return;
  try{UrlFetchApp.fetch(url,{method:'post',contentType:'application/json',payload:JSON.stringify({content:message}),muteHttpExceptions:true});}catch(_){}
}
function json(obj){return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);}
