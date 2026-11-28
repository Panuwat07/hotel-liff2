const CONFIG = {
  API_URL: 'https://script.google.com/macros/s/XXXXXXXXXXXX/exec',  // URL จากการ Deploy Apps Script
  LIFF_ID: '2000000000-XXXXXXXX',
};

async function apiGet(action, params = {}) {
  const res = await fetch(`${CONFIG.API_URL}?${new URLSearchParams({ action, ...params })}`);
  const data = await res.json();
  if (data.error) throw new Error(data.error);
  return data;
}
async function apiPost(action, body = {}) {
  // ไม่ใส่ Content-Type เพื่อเลี่ยง CORS preflight ของ Apps Script
  const res = await fetch(CONFIG.API_URL, { method: 'POST', body: JSON.stringify({ action, ...body }) });
  const data = await res.json();
  if (data.error) throw new Error(data.error);
  return data;
}

async function initLiff() {
  try {
    await liff.init({ liffId: CONFIG.LIFF_ID });
    if (!liff.isLoggedIn()) { liff.login({ redirectUri: location.href }); return null; }
    return await liff.getProfile();
  } catch (e) { console.warn('LIFF:', e); return null; }
}
function closeApp() { try { if (liff.isInClient()) return liff.closeWindow(); } catch (e) {} location.href = 'index.html'; }

const $ = id => document.getElementById(id);
const qs = k => new URLSearchParams(location.search).get(k);
const baht = n => Number(n).toLocaleString('th-TH') + ' บาท';
const thDate = s => new Date(s + 'T00:00:00').toLocaleDateString('th-TH', { day: 'numeric', month: 'short', year: 'numeric' });
const addDays = (s, n) => { const d = new Date(s + 'T00:00:00'); d.setDate(d.getDate() + n); return d.toLocaleDateString('sv-SE'); };
const todayStr = (n = 0) => addDays(new Date().toLocaleDateString('sv-SE'), n);
const nightsBetween = (a, b) => Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 86400000);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

const STATUS = {
  pending_payment: ['รอชำระเงิน', 'yellow'], confirmed: ['ยืนยันแล้ว', 'green'], checked_in: ['เช็คอินแล้ว', 'green'],
  checked_out: ['เช็คเอาท์แล้ว', ''], cancelled: ['ยกเลิก', 'red'], expired: ['หมดเวลาชำระ', 'red'] };
const PAY = { unpaid: ['ยังไม่ชำระ', 'yellow'], verifying: ['รอตรวจสอบสลิป', 'yellow'], paid: ['ชำระเงินแล้ว', 'green'] };
const badge = (map, k) => { const [t, c] = map[k] || [k || '-', '']; return `<span class="badge ${c}">${t}</span>`; };

function showLoading(on, text = 'กำลังโหลด...') {
  let el = $('loading');
  if (!el) { el = document.createElement('div'); el.id = 'loading'; document.body.appendChild(el); }
  el.textContent = text; el.classList.toggle('hidden', !on);
}

// ย่อรูปก่อนอัปโหลด เพื่อให้ไฟล์เล็กและส่งได้เร็ว
function compressImage(file, maxW = 1280, quality = 0.8) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      const s = Math.min(1, maxW / img.width), c = document.createElement('canvas');
      c.width = img.width * s; c.height = img.height * s;
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      URL.revokeObjectURL(img.src);
      resolve(c.toDataURL('image/jpeg', quality));
    };
    img.onerror = reject;
    img.src = URL.createObjectURL(file);
  });
}

/* ===== PromptPay QR (มาตรฐาน EMVCo) แบบระบุจำนวนเงิน ===== */
function crc16(s) {
  let crc = 0xFFFF;
  for (let i = 0; i < s.length; i++) {
    crc ^= s.charCodeAt(i) << 8;
    for (let j = 0; j < 8; j++) crc = (crc & 0x8000 ? (crc << 1) ^ 0x1021 : crc << 1) & 0xFFFF;
  }
  return crc.toString(16).toUpperCase().padStart(4, '0');
}
function promptPayPayload(id, amount) {
  const f = (tag, v) => tag + String(v.length).padStart(2, '0') + v;
  const n = String(id).replace(/\D/g, '');
  const target = n.length === 15 ? f('03', n)                    // e-Wallet
               : n.length === 13 ? f('02', n)                    // เลขบัตร ปชช. / เลขผู้เสียภาษี
               : f('01', ('0000000000000' + n.replace(/^0/, '66')).slice(-13));  // เบอร์โทร
  const p = f('00', '01') + f('01', '12') + f('29', f('00', 'A000000677010111') + target) +
            f('58', 'TH') + f('53', '764') + f('54', Number(amount).toFixed(2)) + '6304';
  return p + crc16(p);
}