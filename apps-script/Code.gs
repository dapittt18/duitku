// ===== Duitku — backend (Google Apps Script, bound ke Google Sheet) =====
const SH = { tx: 'Transactions', acc: 'Accounts', cat: 'Categories' };
const TX_HEAD = ['id', 'date', 'type', 'amount', 'account', 'to_account', 'category', 'note', 'created_at', 'subcategory', 'source'];
const CAT_HEAD = ['name', 'type', 'icon', 'parent'];
const DEFAULT_SUBS = [
  ['Wifi', 'expense', '📶', 'Tagihan'], ['Pulsa & Data', 'expense', '📱', 'Tagihan'],
  ['Listrik', 'expense', '⚡', 'Tagihan'], ['Air', 'expense', '🚰', 'Tagihan'],
  ['Bensin', 'expense', '⛽', 'Transport'], ['Ojol', 'expense', '🛵', 'Transport'], ['Parkir', 'expense', '🅿️', 'Transport'],
];

// Jalanin SEKALI dari editor Apps Script buat bikin sheet + data default
function setup() {
  const ss = ss_();
  const mk = (name, head, rows) => {
    let s = ss.getSheetByName(name) || ss.insertSheet(name);
    if (s.getLastRow() === 0) {
      s.appendRow(head);
      s.setFrozenRows(1);
      if (rows && rows.length) s.getRange(2, 1, rows.length, head.length).setValues(rows);
    }
    return s;
  };
  mk(SH.acc, ['name', 'initial_balance'], [['Cash', 0], ['BCA', 0], ['GoPay', 0]]);
  mk(SH.cat, CAT_HEAD, [
    ['Makan', 'expense', '🍜'], ['Transport', 'expense', '🛵'], ['Belanja', 'expense', '🛒'],
    ['Tagihan', 'expense', '💡'], ['Hiburan', 'expense', '🎮'], ['Kesehatan', 'expense', '💊'],
    ['Lainnya', 'expense', '📦'],
    ['Gaji', 'income', '💼'], ['Bonus', 'income', '🎁'], ['Usaha', 'income', '🧶'], ['Lainnya', 'income', '💰'],
  ].map(r => r.concat('')).concat(DEFAULT_SUBS));
  const tx = mk(SH.tx, TX_HEAD);
  tx.getRange('B:B').setNumberFormat('@'); // simpan tanggal sbg teks yyyy-MM-dd
  tx.getRange('I:I').setNumberFormat('@');
}

// Jalanin SEKALI dari editor: bikin token API random, simpan di Script Properties, token muncul di log
function setToken() {
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('API_TOKEN', token);
  Logger.log('API_TOKEN: ' + token);
  return token;
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Duitku')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

// ---------- JSON API (dipanggil dari PWA di GitHub Pages) ----------
// Body: {token, fn, args}. Dikirim sbg text/plain biar browser gak kirim CORS preflight.
const API_FNS_ = ['getData', 'saveTransaction', 'deleteTransaction', 'addAccount', 'addCategory', 'syncBcaEmails'];

function doPost(e) {
  let res;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
    if (!token || req.token !== token) throw new Error('unauthorized');
    if (API_FNS_.indexOf(req.fn) < 0) throw new Error('unknown fn: ' + req.fn);
    const fns = { getData, saveTransaction, deleteTransaction, addAccount, addCategory, syncBcaEmails };
    res = { ok: true, data: fns[req.fn].apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- Auto-catat dari email BCA (trigger tiap 5 menit) ----------
// Sekali jalan dari editor: testBcaEmails() buat cek hasil baca (gak nulis apa-apa), lalu installBcaTrigger().
const BCA_ACCOUNT = 'BCA';
const BCA_SINCE = '2026-10-27T00:00:00';   // email sebelum ini gak dicatat
const NEED_CHECK = 'Perlu dicek';           // kategori buat merchant yang belum dikenal
const CC_ACCOUNT = 'CC BCA';
// Transfer myBCA ke rekening sendiri: 4 digit terakhir rekening tujuan → dompet di Duitku
const OWN_ACCOUNTS = { '0844': 'Tabungan', '4321': 'BCA' };
const SINARMAS_ACCOUNT = 'Sinarmas';
// Transfer ke orang lain (bukan rekening sendiri) → pengeluaran 'Transferan Temen', mulai dari waktu ini
const FRIEND_TF_CATEGORY = 'Transferan Temen';
const FRIEND_TF_SINCE = '2026-12-08T22:43:00';
const SINARMAS_APP_LIVE = true;             // email SimobiPlus (QRIS & transfer) ikut dicatat
const SINARMAS_LIVE = true;                 // email transfer masuk Sinarmas (gaji XLSMART) ikut dicatat
const CC_LIVE = true;                       // email kartu kredit ikut dicatat ke CC BCA
// [pola merchant, kategori, sub kategori, catatan]. Sub 'MEAL' = Pagi/Siang/Malam sesuai jam; catatan kosong = nama merchant.
const MERCHANT_RULES = [
  [/^grab/i, 'Transportation', 'Ojek Online', 'Grab'],
  [/gojek|goride|gocar/i, 'Transportation', 'Ojek Online', 'Gojek'],
  [/indomaret|indomart/i, 'Belanja', 'Indomart', 'Indomaret'],
  [/shopeepay/i, 'Transportation', 'Public Transportation', 'ShopeePay'],
  [/shopee/i, 'Belanja', 'Shopee', 'Shopee'],
  [/blibli/i, 'Belanja', 'Blibli', 'Blibli'],
  [/spotify/i, 'Tagihan', 'Spotify', 'Spotify'],
  [/netflix/i, 'Tagihan', 'Netflix', 'Netflix'],
  [/vidio/i, 'Tagihan', 'Vidio', 'Vidio'],
  [/ohaio/i, 'Jajan', 'Kopi', 'OHAIO'],
  [/kerinduanku/i, 'Gereja', '', 'Kerinduanku'],
  [/common\s*grounds?/i, 'Jajan', 'Kopi', 'Common Grounds'],
  [/maple/i, 'Food', 'Siang', 'The Maple'],
  [/samsung/i, 'Belanja', '', 'Samsung'],
  [/buana bakery/i, 'Jajan', 'Kopi', 'Buana Bakery'],
  [/fmi\s*cyber|familymart/i, 'Food', 'Malam', ''],
  [/sbux|cotti|starling/i, 'Jajan', 'Kopi', ''],
  [/drink\s*&\s*chill/i, 'Food', 'Siang', ''],
  [/itemku/i, 'TopUp', 'Claude', 'Itemku'],
  [/gopaylinking/i, 'Tagihan', 'Admin', 'GoPay linking'],
  [/jpcc/i, 'Gereja', '', 'JPCC'],
  [/bluebird/i, 'Transportation', 'Ojek Online', ''],
  [/\bshell\b|pertamina/i, 'Kendaraan', 'Bensin Motor', ''],
  [/\bpuma\b/i, 'Belanja', '', ''],
  [/gorengan|aneka kue|porotato|bakery|krispy|bonbon|insight unlimited/i, 'Jajan', 'Kecil', ''],
  [/waroeng|kedai|bistro|food city|\bsop\b|nasgor|suwe ora jamu|rusty rabbit|kooma/i, 'Food', 'MEAL', ''],
  [/tiket\.?com|traveloka/i, 'Travel', '', ''],
  [/\btuku\b/i, 'Jajan', 'Kopi', 'Tuku'],
  [/tianlala/i, 'Food', 'Malam', 'Tianlala'],
  [/kopi|coffee|caf[eé]|starbucks|janji jiwa|tomoro|\bfore\b/i, 'Jajan', 'Kopi', ''],
  [/restaurant|resto|rumah makan|\brm\b|warung|warteg|bakmi|\bmie\b|ayam|sate|nasi|padang|seafood|sushi|ramen|bakso|soto|pizza|burger|kfc|mcd|hokben|solaria|geprek|kitchen|dapur|eatery|grill/i, 'Food', 'MEAL', ''],
];
const MONTHS_ = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, mei: 5, jun: 6, jul: 7, aug: 8, agu: 8, sep: 9, oct: 10, okt: 10, nov: 11, dec: 12, des: 12 };

const field_ = (text, k) => { const m = text.match(new RegExp(k + '\\s*:\\s*([^\\n\\r]+)', 'i')); return m ? decodeHtml_(m[1]).trim() : ''; };

// "MCDONALD&#39;S" → "MCDONALD'S"
function decodeHtml_(s) {
  return String(s).replace(/&#(\d+);/g, (_, n) => String.fromCharCode(n)).replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCharCode(parseInt(n, 16)))
    .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');
}

// "IDR 78.995" / "IDR 1.250.000,00" / "IDR 70,600.00" → angka rupiah
function toAmount_(s) {
  s = String(s).replace(/^[A-Z]{3}\s*/i, '').trim();
  const dec = s.match(/^(.*\d)[.,]\d{2}$/);
  return Number((dec ? dec[1] : s).replace(/\D/g, ''));
}

// {date, created_at, amount, merchant} → tambah category, subcategory, note
function categorize_(t) {
  const hour = Number(t.created_at.slice(11, 13)), meal = hour < 11 ? 'Pagi' : hour < 14 ? 'Siang' : 'Malam';
  // Grab > 50rb pasti makan
  const rule = /^grab/i.test(t.merchant) && t.amount > 50000 ? [null, 'Food', 'MEAL', 'Grab']
    : MERCHANT_RULES.find(r => r[0].test(t.merchant));
  t.category = rule ? rule[1] : NEED_CHECK;
  t.subcategory = !rule ? '' : rule[2] === 'MEAL' ? meal : rule[2];
  // jajan kecil di atas 20rb itu udah makan, sesuai jamnya
  if (t.category === 'Jajan' && t.subcategory === 'Kecil' && t.amount > 20000) { t.category = 'Food'; t.subcategory = meal; }
  t.note = rule && rule[3] ? rule[3] : t.merchant;
  return t;
}

// Email "Informasi Transaksi Online - Debit BCA [BERHASIL]" / "Pengembalian Dana" (PasporBCA@klikbca.com)
function parseBcaDebit_(text) {
  const merchant = field_(text, 'Merchant'), w = field_(text, 'Waktu').match(/(\d{2})-(\d{2})-(\d{4})\s+(\d{2}:\d{2}:\d{2})/);
  const amount = toAmount_(field_(text, 'Nilai Transaksi'));
  if (!merchant || !w || !amount) return null;
  const date = w[3] + '-' + w[2] + '-' + w[1];
  return categorize_({ date, created_at: date + 'T' + w[4], amount, merchant, account: BCA_ACCOUNT });
}

// Email "Internet Transaction Journal" (bca@bca.co.id, myBCA) yang Successful:
// QRIS Payment (merchant = "Payment to") dan Transfer to BCA Virtual Account (merchant = "Company/Product Name",
// mis. top up ShopeePay). Jenis lain (transfer ke rekening orang) → {skip: alasan}, kelihatan di log tapi gak dicatat.
function parseBcaQris_(text) {
  const status = field_(text, 'Status'), type = field_(text, 'Transaction Type') || field_(text, 'Transfer Type');
  if (!status && !type) return null;
  if (!/^successful/i.test(status)) return { skip: (type || '?') + ' status ' + (status || '?') };
  const w = field_(text, 'Transaction Date').match(/(\d{1,2})\s+([A-Za-z]{3})\w*\s+(\d{4})\s+(\d{2}:\d{2}:\d{2})/);
  const mon = w && MONTHS_[w[2].toLowerCase()];
  const date = mon ? w[3] + '-' + ('0' + mon).slice(-2) + '-' + ('0' + w[1]).slice(-2) : '';
  // transfer ke rekening BCA sendiri (mis. Tabungan) → transfer antar dompet
  if (/transfer to bca account/i.test(type)) {
    const to = OWN_ACCOUNTS[field_(text, 'Beneficiary Account').replace(/\D/g, '').slice(-4)];
    const amount = toAmount_(field_(text, 'Transfer Amount')), name = field_(text, 'Beneficiary Name') || '?';
    if (!date || !amount) return to ? null : { skip: type + ' → ' + name };
    if (!to) return date + 'T' + w[4] < FRIEND_TF_SINCE ? { skip: type + ' → ' + name }
      : { date, created_at: date + 'T' + w[4], amount, merchant: name, account: BCA_ACCOUNT,
          category: FRIEND_TF_CATEGORY, subcategory: '', note: name };
    return { date, created_at: date + 'T' + w[4], amount, merchant: 'Transfer ke ' + to, account: BCA_ACCOUNT,
             type: 'transfer', to, category: '', subcategory: '', note: '' };
  }
  // tarik tunai (Cardless - Withdraw Cash) → untuk sekarang selalu Gajian Mama
  if (/withdraw cash/i.test(type)) {
    const amount = toAmount_(field_(text, 'Amount'));
    if (!date || !amount) return null;
    return { date, created_at: date + 'T' + w[4], amount, merchant: 'Tarik tunai', account: BCA_ACCOUNT,
             category: 'Gajian Mama', subcategory: '', note: 'Tarik tunai' };
  }
  // bayar tagihan kartu kredit BCA dari myBCA → transfer BCA → CC BCA (belanjaannya udah kecatat waktu gesek)
  if (/credit card/i.test(type)) {
    const amount = toAmount_(field_(text, 'Total Payment'));
    if (!date || !amount) return null;
    return { date, created_at: date + 'T' + w[4], amount, merchant: 'Bayar CC BCA', account: BCA_ACCOUNT,
             type: 'transfer', to: CC_ACCOUNT, category: '', subcategory: '', note: 'Bayar tagihan CC' };
  }
  const merchant = /qris/i.test(type) ? field_(text, 'Payment to')
    : /virtual account/i.test(type) ? field_(text, 'Company/Product Name') : '';
  if (!merchant) return { skip: type || '?' };
  const amount = toAmount_(field_(text, 'Total Payment'));
  if (!amount || !date) return null;
  return categorize_({ date, created_at: date + 'T' + w[4], amount, merchant, account: BCA_ACCOUNT });
}

// Email "Credit Card Transaction Notification" (kartukreditbca@bca.co.id) → pengeluaran dari CC BCA
function parseBcaCC_(text) {
  const merchant = field_(text, 'Merchant / ATM'), kind = field_(text, 'Jenis Transaksi');
  const w = field_(text, 'Pada Tanggal').match(/(\d{2})-(\d{2})-(\d{4})\s+(\d{2}:\d{2}:\d{2})/);
  const amount = toAmount_(field_(text, 'Sejumlah'));
  if (!merchant || !w || !amount) return null;
  const date = w[3] + '-' + w[2] + '-' + w[1];
  return categorize_({ date, created_at: date + 'T' + w[4], amount, merchant, account: CC_ACCOUNT, kind });
}

// Email notifikasi Bank Sinarmas (noreply.care@banksinarmas.com) transfer masuk.
// Gaji dari XLSMART → pemasukan Sinarmas · Gajian. Transfer masuk lain → dilewati (kelihatan di tes).
function parseSinarmas_(text) {
  const kind = field_(text, 'Jenis Transaksi'), sender = field_(text, 'Pengirim');
  const w = field_(text, 'Tanggal').match(/(\d{2})-(\d{2})-(\d{4})/), amount = toAmount_(field_(text, 'Nilai Transaksi'));
  if (!kind && !w) return null;
  if (!/incoming|masuk/i.test(kind)) return { skip: 'Sinarmas ' + (kind || '?') };
  if (!/xlsmart/i.test(sender)) return { skip: 'Sinarmas masuk dari ' + (sender || '?') };
  if (!w || !amount) return null;
  const date = w[3] + '-' + w[2] + '-' + w[1];
  return { date, created_at: date + 'T00:00:00', amount, merchant: sender, account: SINARMAS_ACCOUNT, type: 'income',
           category: 'Gajian', subcategory: '', note: 'Gaji XLSMART', kind };
}

// Email SimobiPlus (qris-transaction@ / transaction@banksinarmas.com): label di satu baris, nilainya di baris berikutnya.
const nextField_ = (text, label) => {
  const lines = String(text).split('\n').map(l => decodeHtml_(l).replace(/\|/g, ' ').replace(/^#+\s*/, '').trim()).filter(Boolean);
  const i = lines.findIndex(l => l.toLowerCase() === label.toLowerCase());
  return i >= 0 && i + 1 < lines.length ? lines[i + 1] : '';
};
// "Pembayaran berhasil!" (QRIS) → pengeluaran Sinarmas. "Transfer berhasil!" ke rekening sendiri → transfer antar dompet.
function parseSinarmasApp_(text) {
  // transfer online: "Transfer berhasil!"; transfer SKN/antarbank: "Dana sudah didebit & diteruskan ke jaringan SKN"
  const qris = /pembayaran berhasil/i.test(text), tf = /transfer berhasil|dana sudah didebit|diteruskan ke jaringan/i.test(text);
  if (!qris && !tf) return null;
  const w = nextField_(text, 'Tanggal transaksi').match(/(\d{1,2})\s+([A-Za-z]{3})\w*\s+(\d{4}),?\s+(\d{2}:\d{2}:\d{2})/);
  const mon = w && MONTHS_[w[2].toLowerCase()];
  const amount = toAmount_(nextField_(text, qris ? 'Total pembayaran' : 'Total') || nextField_(text, 'Nominal'));
  const to = nextField_(text, 'Dibayarkan ke');
  if (!mon || !amount || !to) return null;
  const date = w[3] + '-' + ('0' + mon).slice(-2) + '-' + ('0' + w[1]).slice(-2), created_at = date + 'T' + w[4];
  if (qris) return categorize_({ date, created_at, amount, merchant: to.split(' - ')[0].trim(), account: SINARMAS_ACCOUNT });
  const own = /^MICHAEL DAVID\b/i.test(to) && OWN_ACCOUNTS[to.replace(/\D/g, '').slice(-4)];
  if (!own) return created_at < FRIEND_TF_SINCE ? { skip: 'Transfer Sinarmas → ' + to.split(' - ')[0] }
    : { date, created_at, amount: toAmount_(nextField_(text, 'Nominal')) || amount, merchant: to.split(' - ')[0].trim(),
        account: SINARMAS_ACCOUNT, category: FRIEND_TF_CATEGORY, subcategory: '', note: to.split(' - ')[0].trim() };
  // yang pindah ke rekening tujuan = Nominal; selisih Total - Nominal = biaya admin (pengeluaran terpisah)
  const nominal = toAmount_(nextField_(text, 'Nominal')) || amount, fee = Math.max(0, amount - nominal);
  return { date, created_at, amount: nominal, fee, merchant: 'Transfer ke ' + own, account: SINARMAS_ACCOUNT,
           type: 'transfer', to: own, category: '', subcategory: '', note: '' };
}

function htmlText_(html) {
  return html.replace(/<br\s*\/?>|<\/(p|div|tr|td|th|li)>/gi, '\n').replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/[ \t]+/g, ' ');
}

// Logika murni (tanpa Gmail/Sheet). items: [{id, refund, t}] urut waktu; existing: [{row, source, amount}] dari sheet.
// Debit → transaksi baru. Pengembalian dana → debit dengan merchant + nominal sama gak dicatat (atau dihapus kalau
// udah terlanjur). Dihitung ulang tiap jalan, jadi aman walau debit & refund kebaca di run yang beda.
// Refund yang debitnya gak ketemu sama sekali dicatat jadi pemasukan biar saldo tetap bener.
// Notif dobel (merchant + nominal sama, selisih ≤ 2 menit) cuma dicatat sekali. ignored = email yang barisnya dihapus manual.
function planBcaSync_(items, existing, refundsDone, ignored, manual) {
  ignored = ignored || []; manual = manual || [];
  const idOf = src => String(src).split('|')[0].replace(/^gmail:/, '');
  const merchantOf = src => { src = String(src); return src.indexOf('|') < 0 ? '' : decodeHtml_(src.slice(src.indexOf('|') + 1)); };
  const seen = {}; existing.forEach(r => { seen[idOf(r.source)] = true; });
  const debits = items.filter(x => !x.refund), cancel = {};
  const add = [], del = [], refunds = [], log = [];
  const tag = t => t.created_at + '  Rp' + t.amount + '  ' + (t.account === CC_ACCOUNT ? '[CC] ' : '') + t.merchant + (t.kind ? ' (' + t.kind + ')' : '');
  items.filter(x => x.refund).forEach(({ id, t }) => {
    const d = debits.filter(x => !cancel[x.id] && x.t.merchant === t.merchant && x.t.amount === t.amount && x.t.created_at <= t.created_at).pop();
    if (d) { cancel[d.id] = true; return; }
    if (seen[id] || refundsDone.indexOf(id) >= 0) return;
    const ex = existing.find(r => merchantOf(r.source) === t.merchant && Number(r.amount) === t.amount && del.indexOf(r.row) < 0);
    if (ex) { del.push(ex.row); refunds.push(id); log.push(tag(t) + '  ↩︎ refund  →  debitnya dihapus'); return; }
    if (t.created_at < BCA_SINCE) return;
    add.push([Utilities.getUuid(), t.date, 'income', t.amount, t.account || BCA_ACCOUNT, '', 'Lainnya', 'Refund ' + t.note, t.created_at, '', 'gmail:' + id + '|' + t.merchant]);
    log.push(tag(t) + '  ↩︎ refund tanpa pasangan  →  pemasukan Lainnya');
  });
  const dup = {}, kept = [];
  debits.forEach(x => {
    if (cancel[x.id] || ignored.indexOf(x.id) >= 0) return;
    const prev = kept.find(k => k.t.merchant === x.t.merchant && k.t.amount === x.t.amount &&
      Math.abs(Date.parse(x.t.created_at) - Date.parse(k.t.created_at)) <= 120000);
    if (prev) dup[x.id] = true; else kept.push(x);
  });
  debits.forEach(({ id, t }) => {
    if (ignored.indexOf(id) >= 0) return;
    if (dup[id]) {
      const ex = existing.find(r => idOf(r.source) === id);
      if (ex && del.indexOf(ex.row) < 0) { del.push(ex.row); log.push(tag(t) + '  ✗ notif dobel  →  dihapus dari catatan'); }
      else if (!ex) log.push(tag(t) + '  ✗ notif dobel  →  gak dicatat');
      return;
    }
    if (cancel[id]) {
      const ex = existing.find(r => idOf(r.source) === id);
      if (ex && del.indexOf(ex.row) < 0) { del.push(ex.row); log.push(tag(t) + '  ✗ di-refund  →  dihapus dari catatan'); }
      else if (!ex) log.push(tag(t) + '  ✗ di-refund  →  gak dicatat');
      return;
    }
    if (seen[id] || t.created_at < BCA_SINCE) return;
    // udah dicatat manual (akun, tanggal, jenis, nominal sama) → jangan dobel
    if (manual.some(r => r.account === (t.account || BCA_ACCOUNT) && r.date === t.date && r.type === (t.type || 'expense') && Number(r.amount) === t.amount))
      return log.push(tag(t) + '  =  udah ada catatan manual, gak dicatat');
    add.push([Utilities.getUuid(), t.date, t.type || 'expense', t.amount, t.account || BCA_ACCOUNT, t.to || '', t.category, t.note, t.created_at, t.subcategory, 'gmail:' + id + '|' + t.merchant]);
    if (t.fee) {
      add.push([Utilities.getUuid(), t.date, 'expense', t.fee, t.account, '', 'Tagihan', 'Biaya transfer', t.created_at, 'Admin', 'gmail:' + id + '#fee|' + t.merchant]);
      log.push(tag(t) + '  +  biaya admin Rp' + t.fee + '  →  Tagihan › Admin');
    }
    log.push(tag(t) + '  →  ' + (t.type === 'transfer' ? 'Transfer ' + t.account + ' → ' + t.to
      : (t.type === 'income' ? '+ pemasukan ' + t.account + ' · ' : '') + t.category + (t.subcategory ? ' › ' + t.subcategory : '')));
  });
  return { add, del, refunds, log };
}

function syncBcaEmails(dryRun) {
  dryRun = dryRun === true; // dari trigger, argumennya event object
  // 7 hari terakhir: cukup buat nangkep refund yang telat, dan debit pasangannya ikut kebaca
  const items = [], log = [], skipped = {}, found = {}, samples = [];
  const read = (q, parse, isRefund) => GmailApp.search(q + ' newer_than:7d', 0, 50).forEach(th => th.getMessages().forEach(m => {
    found[q] = (found[q] || 0) + 1;
    const t = parse(m.getPlainBody()) || parse(htmlText_(m.getBody()));
    if (!t) return log.push('⚠️ gak kebaca: ' + m.getSubject() + ' (' + m.getDate() + ')');
    if (t.skip) {
      skipped[t.skip] = (skipped[t.skip] || 0) + 1;
      // buat tes: contoh isi email yang dilewati (45 baris pertama, nomor panjang disensor)
      if (dryRun && samples.length < 3) samples.push(m.getDate() + ' | ' + m.getSubject() + '\n' + htmlText_(m.getBody()).split('\n')
        .map(l => decodeHtml_(l).trim()).filter(l => l && !/^(©|copyright)/i.test(l)).slice(0, 45)
        .map(l => '    ' + l.replace(/\d{6,}/g, d => '••••' + d.slice(-4))).join('\n'));
      return;
    }
    items.push({ id: m.getId(), refund: isRefund(m), t });
  }));
  read('from:PasporBCA@klikbca.com (subject:BERHASIL OR subject:"Pengembalian Dana")', parseBcaDebit_, m => /Pengembalian Dana/i.test(m.getSubject()));
  read('from:bca@bca.co.id (subject:"Internet Transaction Journal" OR subject:"Cash Withdrawal Successful")', parseBcaQris_, () => false);
  if (CC_LIVE || dryRun) read('from:kartukreditbca@bca.co.id subject:"Credit Card Transaction Notification"', parseBcaCC_, () => false);
  if (SINARMAS_LIVE || dryRun) read('from:noreply.care@banksinarmas.com', parseSinarmas_, () => false);
  if (SINARMAS_APP_LIVE || dryRun) read('from:(qris-transaction@banksinarmas.com OR transaction@banksinarmas.com)', parseSinarmasApp_, () => false);
  items.sort((a, b) => a.t.created_at.localeCompare(b.t.created_at));

  const props = PropertiesService.getScriptProperties();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_(SH.tx), v = s.getDataRange().getValues(), h = v[0];
    const iS = h.indexOf('source'), iA = h.indexOf('amount'), iD = h.indexOf('date'), iT = h.indexOf('type'), iAc = h.indexOf('account');
    const existing = v.slice(1).map((r, k) => ({ row: k + 2, source: r[iS], amount: r[iA] })).filter(r => r.source);
    const tz = Session.getScriptTimeZone();
    const manual = v.slice(1).filter(r => r[0] !== '' && !r[iS]).map(r => ({
      date: r[iD] instanceof Date ? Utilities.formatDate(r[iD], tz, 'yyyy-MM-dd') : String(r[iD]), type: r[iT], amount: r[iA], account: r[iAc] }));
    const done = JSON.parse(props.getProperty('BCA_REFUNDS_DONE') || '[]');
    const p = planBcaSync_(items, existing, done, JSON.parse(props.getProperty('BCA_IGNORED') || '[]'), manual);
    log.push.apply(log, p.log);
    if (!dryRun) {
      if (p.add.some(r => r[6] === NEED_CHECK) && !rows_(SH.cat).some(c => c.name === NEED_CHECK && c.type === 'expense'))
        sheet_(SH.cat).appendRow([NEED_CHECK, 'expense', '❓', '']);
      p.del.sort((a, b) => b - a).forEach(r => s.deleteRow(r));
      if (p.add.length) {
        const start = s.getLastRow() + 1;
        s.getRange(start, 2, p.add.length, 1).setNumberFormat('@');
        s.getRange(start, 9, p.add.length, 1).setNumberFormat('@');
        s.getRange(start, 1, p.add.length, p.add[0].length).setValues(p.add);
      }
      if (p.refunds.length) props.setProperty('BCA_REFUNDS_DONE', JSON.stringify(done.concat(p.refunds).slice(-300)));
    }
  } finally { lock.releaseLock(); }
  const perDay = {};
  items.forEach(({ t }) => { if (t.created_at >= BCA_SINCE) { const d = perDay[t.date] = perDay[t.date] || [0, 0]; d[0]++; d[1] += t.amount; } });
  const summary = Object.keys(perDay).sort().map(d => '  ' + d + ': ' + perDay[d][0] + ' email, Rp' + perDay[d][1])
    .concat(Object.keys(skipped).map(k => '  dilewati: ' + k + ' (' + skipped[k] + 'x)'));
  Logger.log((dryRun ? '[TES, gak ada yang dicatat]\n' : '') + (log.join('\n') || 'Gak ada perubahan.') +
    (dryRun && summary.length ? '\n\nEmail BCA per hari (sebelum dicoret refund):\n' + summary.join('\n') : ''));
  return dryRun ? log.concat(['', 'Email per hari:'], summary, Object.keys(found).map(q => '  ' + found[q] + ' email: ' + q), samples.length ? ['', 'Contoh email yang dilewati:'] : [], samples) : log;
}

function testBcaEmails() { return syncBcaEmails(true); }

function installBcaTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'syncBcaEmails').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncBcaEmails').timeBased().everyMinutes(5).create();
  sheet_(SH.tx).getRange('B:B').setNumberFormat('@'); // tanggal tetap teks yyyy-MM-dd
  sheet_(SH.tx).getRange('I:I').setNumberFormat('@');
  syncBcaEmails();
}

// ---------- helpers ----------
// Pake Sheet tempat script nempel; kalau script-nya standalone, buka Sheet dari Script Property SHEET_ID.
// Sheet baru cuma dibikin kalau SHEET_ID belum pernah ada. Kalau SHEET_ID ada tapi gagal dibuka (gangguan
// sementara di Google), coba lagi lalu ERROR — jangan pernah diem-diem bikin sheet kosong baru.
// Sheet data Duitku yang asli. Dikunci di sini biar gak bisa ketuker lagi lewat Script Properties.
// (ID-nya aja gak ngasih akses: Sheet-nya private.)
const DATA_SHEET_ID = '1d-5pFhe1rg9CmoyKMJ1n7IJNi1_S3bBUSvoM7mhdumo';
let ss_cache_ = null;
function ss_() {
  if (ss_cache_) return ss_cache_;
  const active = SpreadsheetApp.getActive();
  if (active) return (ss_cache_ = active);
  const props = PropertiesService.getScriptProperties();
  const id = DATA_SHEET_ID || props.getProperty('SHEET_ID');
  if (id) {
    let err;
    for (let i = 0; i < 3; i++) {
      try { return (ss_cache_ = SpreadsheetApp.openById(id)); } catch (e) { err = e; Utilities.sleep(1500 * (i + 1)); }
    }
    throw new Error('Gagal buka Sheet ' + id + ': ' + (err && err.message));
  }
  const ss = SpreadsheetApp.create('Duitku Data');
  props.setProperty('SHEET_ID', ss.getId());
  return (ss_cache_ = ss);
}

// Upgrade sheet lama: tambah kolom yang belum ada (subcategory, parent) + sub kategori default
let migrated_ = false;
function migrate_() {
  if (migrated_) return;
  migrated_ = true;
  const ss = ss_();
  const addCols = (name, head) => {
    const s = ss.getSheetByName(name);
    if (!s || s.getLastRow() === 0) return [];
    const lc = s.getLastColumn();
    const cur = s.getRange(1, 1, 1, lc).getValues()[0];
    const add = head.filter(h => cur.indexOf(h) < 0);
    if (add.length) s.getRange(1, lc + 1, 1, add.length).setValues([add]);
    return add;
  };
  addCols(SH.tx, TX_HEAD);
  if (addCols(SH.cat, CAT_HEAD).indexOf('parent') >= 0) {
    const s = ss.getSheetByName(SH.cat);
    const names = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().map(r => r[0]) : [];
    const rows = DEFAULT_SUBS.filter(r => names.indexOf(r[3]) >= 0);
    if (rows.length) s.getRange(s.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
  }
}

// Kalau sheet belum ada (setup belum dijalanin), bikin otomatis
function sheet_(name) {
  migrate_();
  let s = ss_().getSheetByName(name);
  if (!s) { setup(); s = ss_().getSheetByName(name); }
  return s;
}

function rows_(name) {
  const v = sheet_(name).getDataRange().getValues();
  const h = v.shift();
  const tz = Session.getScriptTimeZone();
  return v.filter(r => r[0] !== '').map(r => {
    const o = {};
    h.forEach((k, i) => {
      o[k] = r[i] instanceof Date ? Utilities.formatDate(r[i], tz, 'yyyy-MM-dd') : r[i];
    });
    return o;
  });
}

function findRow_(s, id) {
  if (!id) return 0;
  const ids = s.getRange(1, 1, s.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (ids[i][0] === id) return i + 1;
  return 0;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { fn(); } finally { lock.releaseLock(); }
  return getData();
}

// ---------- API (dipanggil dari frontend) ----------
function getData() {
  return { accounts: rows_(SH.acc), categories: rows_(SH.cat), transactions: rows_(SH.tx),
           lastDate: PropertiesService.getUserProperties().getProperty('lastDate') || '' };
}

function saveTransaction(t) {
  if (!t.id && t.date) PropertiesService.getUserProperties().setProperty('lastDate', String(t.date));
  return withLock_(() => {
    const s = sheet_(SH.tx);
    const row = [
      t.id || Utilities.getUuid(), String(t.date), t.type, Number(t.amount),
      t.account, t.type === 'transfer' ? t.to_account : '',
      t.type === 'transfer' ? '' : t.category, t.note || '', new Date().toISOString(),
      t.type === 'transfer' ? '' : (t.subcategory || ''),
    ];
    const r = findRow_(s, t.id);
    if (r) s.getRange(r, 1, 1, row.length).setValues([row]);
    else s.appendRow(row);
  });
}

function deleteTransaction(id) {
  return withLock_(() => {
    const s = sheet_(SH.tx);
    const r = findRow_(s, id);
    if (!r) return;
    // transaksi dari email yang dihapus manual: inget ID email-nya biar gak dicatat ulang sama trigger
    const iS = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].indexOf('source');
    const src = iS >= 0 ? String(s.getRange(r, iS + 1).getValue()) : '';
    if (/^gmail:/.test(src)) {
      const props = PropertiesService.getScriptProperties();
      const ig = JSON.parse(props.getProperty('BCA_IGNORED') || '[]');
      ig.push(src.split('|')[0].replace(/^gmail:/, ''));
      props.setProperty('BCA_IGNORED', JSON.stringify(ig.slice(-300)));
    }
    s.deleteRow(r);
  });
}

function addAccount(name, initial) {
  return withLock_(() => sheet_(SH.acc).appendRow([String(name).trim(), Number(initial) || 0]));
}

function addCategory(name, type, icon, parent) {
  return withLock_(() => sheet_(SH.cat).appendRow([String(name).trim(), type, icon || '🏷️', parent || '']));
}
