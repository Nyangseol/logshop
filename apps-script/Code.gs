const ORDER_SHEET_NAME = 'orders';
const FEEDBACK_SHEET_NAME = 'feedback';
const STATUS_SHEET_NAME = 'status';
const ORDER_HEADERS = ['orderCode','nickname','quantity','unitPrice','totalPrice','status','createdAt','itemsJson','pinHash','requestNote'];
const CATALOG = {
  cherry_log: { name: '벚나무 원목', price: 120000 },
  pale_log: { name: '창백나무 원목', price: 60000 },
  mangrove_log: { name: '맹그로브 원목', price: 350000 },
  apple: { name: '사과', price: 65000 },
  dark_oak_leaves: { name: '짙은 참나무 잎', price: 65000 },
  oak_leaves: { name: '참나무 잎', price: 65000 },
  spruce_leaves: { name: '가문비나무 잎', price: 65000 },
  cherry_leaves: { name: '벚나무 잎', price: 65000 }
};

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.mode === 'lookup') return lookupOrder(p);
  if (p.mode === 'repeat') return repeatCheck(p);
  const sh = getSheet(STATUS_SHEET_NAME, ['status','updatedAt']);
  const last = sh.getLastRow();
  const status = last >= 2 ? String(sh.getRange(last, 1).getValue() || '접속종료') : '접속종료';
  return json({ ok: true, status: status });
}

function doPost(e) {
  let locked = false;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    locked = true;
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (data.type === 'feedback') {
      const suggestion = String(data.suggestion || '').trim().slice(0, 500);
      if (!suggestion) return json({ ok: false, error: '건의사항을 입력해 주세요.' });
      const sh = getSheet(FEEDBACK_SHEET_NAME, ['createdAt','nickname','requestedItem','suggestion']);
      sh.appendRow([new Date(), String(data.nickname || '익명').trim().slice(0,32), String(data.requestedItem || '').slice(0,100), suggestion]);
      notifyDiscord('📩 벚꽃 숲속 상점 건의사항\n닉네임: ' + String(data.nickname || '익명') + '\n내용: ' + suggestion);
      return json({ ok: true, type: 'feedback' });
    }

    if (data.type !== 'order') return json({ ok: false, error: '지원하지 않는 요청입니다.' });
    const nickname = String(data.nickname || '').trim();
    const pin = String(data.pin || '');
    if (!nickname || nickname.length > 32 || !/^\d{4}$/.test(pin)) {
      return json({ ok: false, error: '닉네임 또는 비밀번호를 확인해 주세요.' });
    }
    if (!Array.isArray(data.items) || data.items.length < 1 || data.items.length > 8) {
      return json({ ok: false, error: '주문 상품을 확인해 주세요.' });
    }

    const items = data.items.map(function(item) {
      const product = CATALOG[String(item.id || '')];
      const quantity = Number(item.quantity);
      if (!product || !Number.isInteger(quantity) || quantity < 1 || quantity > 99) throw new Error('상품 또는 수량이 올바르지 않습니다.');
      return { id: String(item.id), name: product.name, quantity: quantity, unitPrice: product.price, totalPrice: product.price * quantity };
    });
    const total = items.reduce(function(sum, item) { return sum + item.totalPrice; }, 0);
    const orderCode = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
    const sh = getSheet(ORDER_SHEET_NAME, ORDER_HEADERS);
    ensureOrderHeaders(sh);
    const count = items.reduce(function(sum, item) { return sum + item.quantity; }, 0);
    sh.appendRow([orderCode, nickname, count, 0, total, '주문 접수', new Date(), JSON.stringify(items), hashPin(pin), String(data.requestNote || '').slice(0,300)]);
    const detail = items.map(function(item) { return item.name + ' ' + item.quantity + '개'; }).join(', ');
    notifyDiscord('🌸 벚꽃 숲속 상점 새 주문\n주문번호: ' + orderCode + '\n닉네임: ' + nickname + '\n상품: ' + detail + '\n금액: ' + total.toLocaleString('ko-KR') + 'G\n요청사항: ' + String(data.requestNote || '없음'));
    return json({ ok: true, orderCode: orderCode, totalPrice: total });
  } catch (err) {
    return json({ ok: false, error: String(err && err.message || err) });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function getSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
  } else if (sh.getLastRow() === 0) {
    sh.appendRow(headers);
  }
  return sh;
}

// Keep the original seven order columns intact; append new fields to the right.
function ensureOrderHeaders(sh) {
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const current = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  ORDER_HEADERS.forEach(function(header, i) {
    if (String(current[i] || '') !== header) sh.getRange(1, i + 1).setValue(header);
  });
}

function hashPin(pin) {
  const props = PropertiesService.getScriptProperties();
  let salt = props.getProperty('ORDER_PIN_SALT');
  if (!salt) {
    salt = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('ORDER_PIN_SALT', salt);
  }
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + pin);
  return bytes.map(function(b) { return (b + 256).toString(16).slice(-2); }).join('');
}

function lookupOrder(p) {
  const nickname = String(p.name || '').trim().toLowerCase();
  const pin = String(p.pin || '');
  if (!nickname || !/^\d{4}$/.test(pin)) return json({ ok: false, orders: [] });
  const sh = getSheet(ORDER_SHEET_NAME, ORDER_HEADERS);
  ensureOrderHeaders(sh);
  const rows = sh.getDataRange().getValues();
  const found = [];
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const status = String(row[5] || '주문 접수');
    if (String(row[1] || '').trim().toLowerCase() !== nickname) continue;
    if (!row[8] || String(row[8]) !== hashPin(pin)) continue;
    if (['완료','취소','보관'].some(function(word) { return status.includes(word); })) continue;
    let items = [];
    try { items = JSON.parse(String(row[7] || '[]')); } catch (_) {}
    found.push({ orderCode: String(row[0]), nickname: String(row[1]), items: items, totalPrice: Number(row[4] || 0), status: status, requestNote: String(row[9] || ''), createdAt: row[6] });
  }
  return json({ ok: true, orders: found });
}

function repeatCheck(p) {
  const nickname = String(p.name || '').trim().toLowerCase();
  const sh = getSheet(ORDER_SHEET_NAME, ORDER_HEADERS);
  const rows = sh.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < rows.length; i++) if (String(rows[i][1] || '').trim().toLowerCase() === nickname) count++;
  return json({ ok: true, isRepeat: count > 0, orderCount: count });
}

function notifyDiscord(message) {
  const url = PropertiesService.getScriptProperties().getProperty('DISCORD_WEBHOOK_URL');
  if (!url) return;
  try {
    UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', payload: JSON.stringify({ content: message.slice(0,1900) }), muteHttpExceptions: true });
  } catch (_) {}
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}