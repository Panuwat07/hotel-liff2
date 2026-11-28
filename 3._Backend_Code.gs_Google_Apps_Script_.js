const SS = SpreadsheetApp.getActiveSpreadsheet();
const TZ = 'Asia/Bangkok';
const HOLD_MINUTES = 30;   // เวลาล็อกห้องระหว่างรอชำระเงิน
const MAX_NIGHTS = 30;

/* ================= ROUTER ================= */
function doGet(e) {
  const p = e.parameter || {};
  return handle(() => {
    switch (p.action) {
      case 'availability': return getAvailability(p.checkIn, p.checkOut);
      case 'booking':      return getBooking(p.code);
      default: throw new Error('Unknown action');
    }
  });
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents || '{}');
  return handle(() => {
    const adminActions = { updateRoom, uploadImage, listBookings, updateBooking, adminLogin: () => ({ ok: true }) };
    if (adminActions[d.action]) { checkAdmin(d.password); return adminActions[d.action](d); }
    switch (d.action) {
      case 'createBooking':  return createBooking(d);
      case 'submitPayment':  return submitPayment(d);
      case 'requestReceipt': return requestReceipt(d);
      default: throw new Error('Unknown action');
    }
  });
}

function handle(fn) {
  let out;
  try { out = fn(); } catch (err) { out = { error: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= SHEET HELPERS ================= */
function sh(name) { return SS.getSheetByName(name); }
function headers(name) { const s = sh(name); return s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0]; }
function readTable(name) {
  const v = sh(name).getDataRange().getValues();
  const h = v.shift();
  return v.map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; });
}
function appendObj(name, obj) { sh(name).appendRow(headers(name).map(k => obj[k] ?? '')); }
function updateObj(name, row, obj) {
  const h = headers(name), s = sh(name);
  Object.keys(obj).forEach(k => { const c = h.indexOf(k); if (c > -1) s.getRange(row, c + 1).setValue(obj[k]); });
  SpreadsheetApp.flush();
}
function setting(key) { const r = readTable('Settings').find(x => x.key === key); return r ? String(r.value) : ''; }
function ds(d) { return d instanceof Date ? Utilities.formatDate(d, TZ, 'yyyy-MM-dd') : String(d); }
function nightsBetween(a, b) { return Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 86400000); }
function esc(s) { return String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }

function validateDates(checkIn, checkOut) {
  const re = /^\d{4}-\d{2}-\d{2}$/;
  if (!re.test(checkIn) || !re.test(checkOut)) throw new Error('รูปแบบวันที่ไม่ถูกต้อง');
  if (checkOut <= checkIn) throw new Error('วันที่ออกต้องหลังวันที่เข้าพัก');
  if (nightsBetween(checkIn, checkOut) > MAX_NIGHTS) throw new Error(`จองได้สูงสุด ${MAX_NIGHTS} คืน`);
}

/* ================= ROOMS & AVAILABILITY ================= */
function getRoomTypes() {
  return readTable('RoomTypes').map(r => ({
    id: String(r.id), name: r.name, price: Number(r.price), total_rooms: Number(r.total_rooms),
    max_guests: Number(r.max_guests), description: r.description,
    images: String(r.images || '').split(',').map(s => s.trim()).filter(Boolean)
  }));
}

function isActive(b) {
  if (b.status === 'pending_payment')
    return Date.now() - new Date(b.created_at).getTime() < HOLD_MINUTES * 60000;
  return ['confirmed', 'checked_in'].includes(b.status);
}

// นับห้องว่าง โดยดูว่าคืนไหนในช่วงที่เลือกมีห้องถูกใช้มากที่สุด
function availableCount(type, checkIn, checkOut, bookings) {
  const list = bookings.filter(b => String(b.room_type) === type.id && isActive(b));
  let maxUsed = 0;
  for (let d = new Date(checkIn + 'T00:00:00'); ds(d) < checkOut; d.setDate(d.getDate() + 1)) {
    const day = ds(d);
    const used = list.filter(b => ds(b.check_in) <= day && ds(b.check_out) > day).length;
    maxUsed = Math.max(maxUsed, used);
  }
  return Math.max(0, type.total_rooms - maxUsed);
}

function getAvailability(checkIn, checkOut) {
  checkIn = checkIn || ds(new Date());
  if (!checkOut) { const t = new Date(checkIn + 'T00:00:00'); t.setDate(t.getDate() + 1); checkOut = ds(t); }
  validateDates(checkIn, checkOut);
  const bookings = readTable('Bookings');
  return {
    checkIn, checkOut, hotelName: setting('hotel_name'),
    rooms: getRoomTypes().map(t => ({ ...t, available: availableCount(t, checkIn, checkOut, bookings) }))
  };
}

/* ================= BOOKING ================= */
function createBooking(d) {
  ['name', 'phone', 'checkIn', 'checkOut', 'roomType', 'guests'].forEach(k => {
    if (!d[k]) throw new Error('กรุณากรอกข้อมูลให้ครบถ้วน');
  });
  if (!/^0\d{8,9}$/.test(d.phone)) throw new Error('เบอร์โทรศัพท์ไม่ถูกต้อง');
  validateDates(d.checkIn, d.checkOut);
  if (d.checkIn < ds(new Date())) throw new Error('ไม่สามารถจองย้อนหลังได้');

  const lock = LockService.getScriptLock();   // กันคนจองชนกันพร้อมกัน
  lock.waitLock(20000);
  try {
    const type = getRoomTypes().find(t => t.id === d.roomType);
    if (!type) throw new Error('ไม่พบประเภทห้องพัก');
    if (+d.guests > type.max_guests) throw new Error(`ห้อง ${type.name} รองรับสูงสุด ${type.max_guests} ท่าน`);
    if (availableCount(type, d.checkIn, d.checkOut, readTable('Bookings')) < 1)
      throw new Error('ขออภัย ห้องประเภทนี้เต็มในช่วงวันที่เลือก');

    const n = nightsBetween(d.checkIn, d.checkOut);
    const code = 'HB' + Utilities.formatDate(new Date(), TZ, 'yyMMdd') +
                 Math.random().toString(36).slice(2, 6).toUpperCase();
    appendObj('Bookings', {
      code, created_at: new Date(), line_user_id: d.userId || '', name: d.name, phone: d.phone,
      room_type: type.id, check_in: d.checkIn, check_out: d.checkOut, nights: n, guests: d.guests,
      amount: n * type.price, pay_status: 'unpaid', status: 'pending_payment'
    });
    SpreadsheetApp.flush();
    return { code };
  } finally { lock.releaseLock(); }
}

function findBooking(code) {
  const b = readTable('Bookings').find(x => x.code === code);
  if (!b) throw new Error('ไม่พบข้อมูลการจอง');
  return b;
}

function getBooking(code) {
  const b = findBooking(code);
  const type = getRoomTypes().find(t => t.id === String(b.room_type)) || {};
  const expiresAt = new Date(b.created_at).getTime() + HOLD_MINUTES * 60000;
  let status = b.status;
  if (status === 'pending_payment' && Date.now() > expiresAt) status = 'expired';
  return {
    code: b.code, name: b.name, phone: String(b.phone), roomType: b.room_type, roomName: type.name,
    checkIn: ds(b.check_in), checkOut: ds(b.check_out), nights: Number(b.nights), guests: b.guests,
    amount: Number(b.amount), payMethod: b.pay_method, payStatus: b.pay_status, status, expiresAt,
    receiptType: b.receipt_type, receiptEmail: b.receipt_email, receiptSent: !!b.receipt_sent,
    hotelName: setting('hotel_name'), promptpay: setting('promptpay_id')
  };
}

/* ================= PAYMENT ================= */
function submitPayment(d) {
  const b = findBooking(d.code);
  if (b.status !== 'pending_payment') throw new Error('การจองนี้ดำเนินการชำระเงินไปแล้ว');
  if (!isActive(b)) throw new Error('หมดเวลาชำระเงิน กรุณาทำการจองใหม่');

  const upd = { status: 'confirmed', pay_method: d.method };
  if (d.method === 'transfer') {
    if (!d.slip) throw new Error('กรุณาแนบสลิปการโอนเงิน');
    upd.slip_url = saveFile(d.slip, 'slip-' + b.code, false);
    upd.pay_status = 'verifying';
  } else if (d.method === 'hotel') {
    upd.pay_status = 'unpaid';
  } else throw new Error('วิธีชำระเงินไม่ถูกต้อง');

  updateObj('Bookings', b._row, upd);
  try { pushBookingMessage(b.code); } catch (e) { console.error(e); }
  return { ok: true };
}

function saveFile(dataUrl, name, isPublic) {
  const i = dataUrl.indexOf(',');
  const mime = dataUrl.slice(5, dataUrl.indexOf(';'));
  const blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.slice(i + 1)), mime, name);
  const file = DriveApp.getFolderById(setting('drive_folder_id')).createFile(blob);
  if (isPublic) {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1600';
  }
  return file.getUrl();   // สลิปไม่เปิดสาธารณะ
}

/* ================= LINE MESSAGING ================= */
function pushLine(to, messages) {
  if (!to) return;
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + setting('line_token') },
    payload: JSON.stringify({ to, messages })
  });
}

function pushBookingMessage(code) {
  const userId = findBooking(code).line_user_id;
  if (!userId) return;
  const b = getBooking(code);
  const url = `https://liff.line.me/${setting('liff_id')}/success.html?code=${b.code}`;
  const qr = 'https://api.qrserver.com/v1/create-qr-code/?size=400x400&data=' + b.code;
  const row = (k, v) => ({ type: 'box', layout: 'horizontal', contents: [
    { type: 'text', text: k, size: 'sm', color: '#888888', flex: 2 },
    { type: 'text', text: String(v), size: 'sm', wrap: true, flex: 4 } ] });

  pushLine(userId, [{
    type: 'flex', altText: `ยืนยันการจอง ${b.code}`,
    contents: {
      type: 'bubble',
      hero: { type: 'image', url: qr, size: 'full', aspectRatio: '1:1' },
      body: { type: 'box', layout: 'vertical', spacing: 'sm', contents: [
        { type: 'text', text: 'ยืนยันการจองสำเร็จ', weight: 'bold', size: 'lg', color: '#06C755' },
        { type: 'text', text: b.hotelName, size: 'xs', color: '#888888' },
        { type: 'separator', margin: 'md' },
        row('รหัสจอง', b.code), row('ห้อง', b.roomName),
        row('เข้าพัก', b.checkIn), row('ออก', b.checkOut),
        row('ยอดเงิน', b.amount.toLocaleString() + ' บาท'),
        row('ชำระ', b.payMethod === 'transfer' ? 'โอนแล้ว (รอตรวจสอบ)' : 'ชำระที่โรงแรม'),
        { type: 'text', text: 'แสดง QR นี้ที่เคาน์เตอร์เพื่อเช็คอิน', size: 'xs', color: '#888888', wrap: true, margin: 'md' } ] },
      footer: { type: 'box', layout: 'vertical', contents: [
        { type: 'button', style: 'primary', color: '#06C755',
          action: { type: 'uri', label: 'ดูการจอง / ขอใบเสร็จ', uri: url } } ] }
    }
  }]);
}

/* ================= RECEIPT ================= */
function requestReceipt(d) {
  const b = findBooking(d.code);
  if (!['confirmed', 'checked_in', 'checked_out'].includes(b.status)) throw new Error('ยังไม่สามารถขอใบเสร็จได้');
  if (!['paper', 'email'].includes(d.type)) throw new Error('กรุณาเลือกรูปแบบใบเสร็จ');
  if (d.type === 'email' && !/^\S+@\S+\.\S+$/.test(d.email || '')) throw new Error('อีเมลไม่ถูกต้อง');

  updateObj('Bookings', b._row, { receipt_type: d.type, receipt_email: d.type === 'email' ? d.email : '' });
  if (d.type === 'email' && b.pay_status === 'paid') { sendReceiptEmail(d.code); return { ok: true, sent: true }; }
  return { ok: true, sent: false };   // ถ้ายังไม่ได้รับเงิน จะส่งอัตโนมัติเมื่อแอดมินกดยืนยันรับเงิน
}

function sendReceiptEmail(code) {
  const b = getBooking(code);
  const html = receiptHtml(b);
  const pdf = Utilities.newBlob(html, 'text/html', 'r.html').getAs('application/pdf').setName(`Receipt-${b.code}.pdf`);
  MailApp.sendEmail({ to: b.receiptEmail, subject: `ใบเสร็จรับเงิน ${b.code} - ${b.hotelName}`, htmlBody: html, attachments: [pdf] });
  updateObj('Bookings', findBooking(code)._row, { receipt_sent: new Date() });
}

function receiptHtml(b) {
  const f = n => Number(n).toLocaleString('th-TH', { minimumFractionDigits: 2 });
  return `<div style="font-family:Tahoma,sans-serif;max-width:600px;margin:auto">
    <h2 style="margin:0">${esc(b.hotelName)}</h2>
    <p style="color:#666;margin:4px 0 16px">${esc(setting('hotel_address'))}<br>เลขประจำตัวผู้เสียภาษี ${esc(setting('tax_id'))}</p>
    <h3>ใบเสร็จรับเงิน / Receipt</h3>
    <p>เลขที่: RC-${b.code}<br>วันที่: ${Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy')}<br>
       ได้รับเงินจาก: ${esc(b.name)} (โทร ${esc(b.phone)})</p>
    <table width="100%" cellpadding="8" border="1" style="border-collapse:collapse">
      <tr style="background:#f3f3f3"><th align="left">รายการ</th><th>จำนวนคืน</th><th align="right">ราคา/คืน</th><th align="right">รวม</th></tr>
      <tr><td>ห้อง ${esc(b.roomName)}<br><small>${b.checkIn} ถึง ${b.checkOut}</small></td>
          <td align="center">${b.nights}</td><td align="right">${f(b.amount / b.nights)}</td><td align="right">${f(b.amount)}</td></tr>
      <tr><td colspan="3" align="right"><b>รวมทั้งสิ้น (บาท)</b></td><td align="right"><b>${f(b.amount)}</b></td></tr>
    </table>
    <p>ชำระโดย: ${b.payMethod === 'transfer' ? 'โอนเงิน (PromptPay)' : 'ชำระที่โรงแรม'}</p>
    <p style="color:#666">ขอบคุณที่ใช้บริการ</p></div>`;
}

/* ================= ADMIN ================= */
function checkAdmin(pw) { if (!pw || pw !== setting('admin_password')) throw new Error('รหัสผ่านไม่ถูกต้อง'); }

function updateRoom(d) {
  const r = readTable('RoomTypes').find(x => String(x.id) === d.room.id);
  if (!r) throw new Error('ไม่พบประเภทห้อง');
  const { name, price, total_rooms, max_guests, description, images } = d.room;
  if (+price < 0 || +total_rooms < 0 || +max_guests < 1) throw new Error('ตัวเลขไม่ถูกต้อง');
  updateObj('RoomTypes', r._row, {
    name, price: +price, total_rooms: +total_rooms, max_guests: +max_guests, description, images: images.join(',')
  });
  return { ok: true };
}

function uploadImage(d) { return { url: saveFile(d.image, 'room-' + Date.now(), true) }; }

function listBookings() {
  const names = Object.fromEntries(getRoomTypes().map(t => [t.id, t.name]));
  return readTable('Bookings').reverse().slice(0, 200).map(b => ({
    code: b.code, name: b.name, phone: String(b.phone), roomName: names[b.room_type] || b.room_type,
    checkIn: ds(b.check_in), checkOut: ds(b.check_out), amount: Number(b.amount),
    payMethod: b.pay_method, payStatus: b.pay_status, slipUrl: b.slip_url,
    status: b.status === 'pending_payment' && !isActive(b) ? 'expired' : b.status,
    receiptType: b.receipt_type, receiptSent: !!b.receipt_sent
  }));
}

function updateBooking(d) {
  const b = findBooking(d.code);
  const allowed = { status: ['confirmed', 'checked_in', 'checked_out', 'cancelled'], pay_status: ['unpaid', 'verifying', 'paid'] };
  const upd = {};
  for (const k in allowed) if (d[k]) {
    if (!allowed[k].includes(d[k])) throw new Error('สถานะไม่ถูกต้อง');
    upd[k] = d[k];
  }
  updateObj('Bookings', b._row, upd);

  if (upd.pay_status === 'paid' && b.pay_status !== 'paid') {
    if (b.receipt_type === 'email' && !b.receipt_sent) sendReceiptEmail(b.code);
    pushLine(b.line_user_id, [{ type: 'text', text: `ได้รับชำระเงินสำหรับการจอง ${b.code} เรียบร้อยแล้ว ขอบคุณค่ะ` }]);
  }
  return { ok: true };
}

/* รันฟังก์ชันนี้ 1 ครั้งใน Editor เพื่อให้สิทธิ์ Drive / Mail / UrlFetch */
function authorize() { DriveApp.getRootFolder(); MailApp.getRemainingDailyQuota(); UrlFetchApp.fetch('https://api.line.me'); }