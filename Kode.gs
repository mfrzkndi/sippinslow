
// =====================================================
// KONFIGURASI (isi semua bagian ini)
// =====================================================
const TOKEN = '2211';          // token di URL webhook Fonnte (?token=...)
const ID_GRUP = '120363413521327031@g.us';          // id grup order (dari field "sender" di Log)
const FONNTE_TOKEN = '8bSjV3E923DGeu4rnev7';         // token device dari dashboard Fonnte
const RAHASIA_LINK = 'inv_511010175103****'; // huruf/angka, min. 20 karakter
const NAMA_TOKO = "Sippin'Slow";
const INFO_BAYAR = 'Transfer Bank Jago 103951912025 a.n. Rizka Ayu Prastiwi';
const WARNA = '#d5571c';                            // warna utama invoice (kode hex)
const WARNA_LOGO = '#ffffff'; // warna logo (kode hex). Warna asli logo: '#d5571c'
const ADMIN = ['62895323374045','6281298131856','6287812426954','6285657398767'];                                    // contoh: ['62812xxxxxxx']. Kosong = semua anggota grup boleh minta invoice
const BALAS_HANYA_ADMIN = true;


// =====================================================
// MENU & PENCATATAN ORDER
// =====================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Order')
    .addItem('Proses order dari sheet Tempel', 'prosesOrder')
    .addToUi();
}

// Hapus keterangan jam/pengirim bawaan WhatsApp di awal baris
function bersihkan(baris) {
  return baris
    .replace(/^\[[^\]]+\]\s*[^:]+:\s*/, '')
    .replace(/^\d{1,2}\/\d{1,2}\/\d{2,4}[,.]?\s+\d{1,2}[.:]\d{2}\s*-\s*[^:]+:\s*/, '')
    .trim();
}

function seragamkanDelivery(teks) {
  const t = teks.toLowerCase().trim();
  if (!t) return '';
  if (/^(ya|y|yes|antar|delivery|kirim|diantar)/.test(t)) return 'Delivery';
  if (/^(tidak|tdk|no|ga|gak|nggak|ambil|pickup|take\s*away|diambil)/.test(t)) return 'Ambil sendiri';
  return teks.trim();
}

// Pecah teks menjadi daftar order
function parseOrders(teks) {
  const lines = teks.split('\n').map(bersihkan).filter(String);
  const polaKunci = /^(customer|notes?|alamat|delivery|wa|whatsapp|nomor[_\s]*(?:wa|whatsapp|hp)|no\.?\s*(?:wa|whatsapp|hp))\s*:\s*(.*)$/i;
  const orders = [];
  const dilewati = [];
  let order = null;

  lines.forEach(l => {
    const m = l.match(polaKunci);
    if (m) {
      const kunci = m[1].toLowerCase();
      const nilai = m[2].trim();
      if (kunci === 'customer') {
        order = { customer: nilai, items: [], notes: '', wa: '', alamat: '', delivery: '' };
        orders.push(order);
        return;
      }
      if (!order) return;
      if (kunci.startsWith('notes')) order.notes = nilai;
      else if (kunci === 'alamat') order.alamat = nilai;
      else if (kunci === 'delivery') order.delivery = seragamkanDelivery(nilai);
      else order.wa = nilai;
      return;
    }
    if (!order) return;

    const isiItem = l.replace(/^[-•*]\s*|^\d+[.)]\s*/, '');
    const mi = isiItem.match(/^(.+?)\s*[xX×=]\s*(\d+)\s*(?:pcs|pc|buah)?$/i);
    if (mi) {
      order.items.push({ nama: mi[1].trim().toUpperCase(), qty: Number(mi[2]) });
      return;
    }
    dilewati.push(l);
  });

  return { orders, dilewati };
}

// Tulis order ke sheet Orderan (satu chat = satu id, satu item = satu baris)
function catatOrders(orders, dilewati) {
  const ss = SpreadsheetApp.getActive();
  const hasil = ss.getSheetByName('Orderan');
  const zona = ss.getSpreadsheetTimeZone();

  const peringatan = [];
  orders.forEach(o => {
    if (o.items.length === 0) dilewati.push('(Customer "' + o.customer + '" tidak punya item yang terbaca)');
    if (o.delivery === 'Delivery' && !o.alamat) peringatan.push(o.customer + ': delivery tapi alamat kosong');
    if (!o.wa) peringatan.push(o.customer + ': nomor WA kosong');
  });

  const lastRow = hasil.getLastRow();
  let idTerakhir = 0;
  const sudahAda = [];
  const hariIni = Utilities.formatDate(new Date(), zona, 'yyyy-MM-dd');
  if (lastRow > 1) {
    hasil.getRange(2, 1, lastRow - 1, 9).getValues().forEach(r => {
      if (Number(r[0]) > idTerakhir) idTerakhir = Number(r[0]);
      const tgl = r[1] instanceof Date ? Utilities.formatDate(r[1], zona, 'yyyy-MM-dd') : '';
      sudahAda.push([tgl, r[2], r[3], r[4]].join('|').toLowerCase());
    });
  }

  const sekarang = new Date();
  const rows = [];
  const duplikat = [];
  const daftarId = [];
  orders.forEach(o => {
    if (o.items.length === 0) return;
    idTerakhir++; // satu id untuk satu chat
    daftarId.push({ id: idTerakhir, customer: o.customer, jumlahItem: o.items.length });
    o.items.forEach(it => {
      rows.push([idTerakhir, sekarang, it.nama, it.qty, o.customer, o.notes, o.wa, o.alamat, o.delivery]);
      const kunci = [hariIni, it.nama, it.qty, o.customer].join('|').toLowerCase();
      duplikat.push(sudahAda.includes(kunci));
    });
  });

  if (rows.length > 0) {
    const mulai = hasil.getLastRow() + 1;
    hasil.getRange(mulai, 7, rows.length, 1).setNumberFormat('@');
    hasil.getRange(mulai, 1, rows.length, 9).setValues(rows);
    hasil.getRange(mulai, 2, rows.length, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    duplikat.forEach((d, i) => {
      if (d) hasil.getRange(mulai + i, 1, 1, 9).setBackground('#fff2cc'); // kuning = kemungkinan duplikat
    });
  }

  return {
    jumlahItem: rows.length,
    jumlahOrder: orders.length,
    jumlahDuplikat: duplikat.filter(Boolean).length,
    daftarId,
    peringatan, dilewati
  };
}

// Jalur manual (menu Order)
function prosesOrder() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();
  const tempel = ss.getSheetByName('Tempel');
  const hasil = ss.getSheetByName('Orderan');
  if (!tempel || !hasil) {
    ui.alert('Sheet tidak ditemukan: ' + (!tempel ? '"Tempel" ' : '') + (!hasil ? '"Orderan"' : '') +
      '\n\nPeriksa nama tab sheet (huruf besar-kecil dan spasi harus persis sama).');
    return;
  }

  const teks = tempel.getRange('A:A').getValues().flat().join('\n');
  if (!teks.trim()) { ui.alert('Sheet Tempel masih kosong.'); return; }

  const { orders, dilewati } = parseOrders(teks);
  const r = catatOrders(orders, dilewati);
  if (r.jumlahItem === 0) {
    ui.alert('Tidak ada item yang terbaca. Cek formatnya.\n\nBaris dilewati:\n' + r.dilewati.slice(0, 5).join('\n'));
    return;
  }
  tempel.getRange('A:A').clearContent();

  let pesan = r.jumlahItem + ' item dari ' + r.jumlahOrder + ' order berhasil dicatat.';
  if (r.jumlahDuplikat) pesan += '\n\n' + r.jumlahDuplikat + ' baris ditandai kuning (kemungkinan duplikat).';
  if (r.peringatan.length) pesan += '\n\nPerlu dicek:\n' + r.peringatan.slice(0, 8).join('\n');
  if (r.dilewati.length) pesan += '\n\nBaris tidak terbaca (cek formatnya):\n' + r.dilewati.slice(0, 5).join('\n');
  ui.alert(pesan);
}

// =====================================================
// UTILITAS
// =====================================================
function tulisLog(payload, hasilTeks) {
  const ss = SpreadsheetApp.getActive();
  let log = ss.getSheetByName('Log');
  if (!log) {
    log = ss.insertSheet('Log');
    log.appendRow(['waktu', 'data_mentah', 'hasil']);
  }
  log.appendRow([new Date(), String(payload).slice(0, 3000), String(hasilTeks).slice(0, 3000)]);
}

function jawab(teks) {
  return ContentService.createTextOutput(teks);
}

function rupiah(n) {
  return 'Rp' + Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

// 081234567890 -> 0812*****890
function samarkanWA(nomor) {
  const s = String(nomor).replace(/[^\d+]/g, '');
  if (s.length <= 7) return s ? s.slice(0, 2) + '*'.repeat(Math.max(s.length - 2, 0)) : '';
  return s.slice(0, 4) + '*'.repeat(s.length - 7) + s.slice(-3);
}

function kirimWA(target, pesan) {
  const res = UrlFetchApp.fetch('https://api.fonnte.com/send', {
    method: 'post',
    headers: { Authorization: FONNTE_TOKEN },
    payload: { target: target, message: pesan },
    muteHttpExceptions: true
  });
  return res.getContentText();
}

// Mengembalikan true kalau pesan yang sama sudah pernah diproses
// (misalnya karena webhook dikirim ulang oleh Fonnte). Diingat 6 jam.
function sudahDiproses(data, teks) {
  const mentah = [
    data.sender,
    data.member || data.pengirim || '',
    data.timestamp || Math.floor(Date.now() / 60000),
    teks
  ].join('|');
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, mentah, Utilities.Charset.UTF_8);
  const kunci = 'msg_' + Utilities.base64EncodeWebSafe(digest);

  const cache = CacheService.getScriptCache();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (cache.get(kunci)) return true;
    cache.put(kunci, '1', 21600);
    return false;
  } finally {
    lock.releaseLock();
  }
}

// =====================================================
// INVOICE
// =====================================================
function ambilHarga() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Harga');
  const peta = {};
  if (!sh || sh.getLastRow() < 2) return peta;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
    const nama = String(r[0]).toLowerCase().replace(/\s+/g, ' ').trim();
    if (nama && r[1] !== '') peta[nama] = Number(r[1]);
  });
  return peta;
}

// Kumpulkan data satu order
function dataInvoice(id) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Orderan');
  if (!sh || sh.getLastRow() < 2) return null;
  const baris = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().filter(r => Number(r[0]) === Number(id) && Number(r[9]) !== 1);
  if (baris.length === 0) return null;

  const harga = ambilHarga();
  let total = 0;
  const tanpaHarga = [];
  const items = baris.map(r => {
    const nama = String(r[2]);
    const qty = Number(r[3]);
    const key = nama.toLowerCase().replace(/\s+/g, ' ').trim();
    const h = harga[key];
    if (h === undefined) { tanpaHarga.push(nama); return { nama, qty, harga: null, sub: null }; }
    total += h * qty;
    return { nama, qty, harga: h, sub: h * qty };
  });
  return { h: baris[0], items, total, tanpaHarga };
}

// Tanda tangan link: dihitung dari id + RAHASIA_LINK
function tandatangan(id) {
  const sig = Utilities.computeHmacSha256Signature('invoice:' + Number(id), RAHASIA_LINK);
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 16);
}

function linkInvoice(id) {
  return ScriptApp.getService().getUrl() + '?inv=' + Number(id) + '&k=' + tandatangan(id);
}

function halamanInvoice(id) {
  const d = dataInvoice(id);
  if (!d) return null;
  const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  const h = d.h;
  const tgl = h[1] instanceof Date ? Utilities.formatDate(h[1], zona, 'dd/MM/yyyy') : '';
  const noInv = 'INV-' + String(id).padStart(4, '0');

  const baris = d.items.map(it =>
    '<tr><td>' + esc(it.nama) + '</td>' +
    '<td class="c">' + it.qty + '</td>' +
    '<td class="r">' + (it.harga === null ? '<i>belum diisi</i>' : rupiah(it.harga)) + '</td>' +
    '<td class="r">' + (it.sub === null ? '-' : rupiah(it.sub)) + '</td></tr>'
  ).join('');

  return `<!DOCTYPE html>
<html lang="id"><head><meta charset="utf-8">
<style>
  *{box-sizing:border-box}
  body{margin:0;background:#eef1f0;font-family:Arial,Helvetica,sans-serif;color:#222;font-size:14px}
  .wrap{max-width:720px;margin:0 auto;padding:16px}
  .bar{display:flex;justify-content:flex-end;margin-bottom:12px}
  .btn{background:${WARNA};color:#fff;border:0;border-radius:8px;padding:10px 16px;font-size:14px;cursor:pointer}
  .kertas{background:#fff;border-radius:10px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.12)}
  .head{background:${WARNA};color:#fff;padding:22px 24px;display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap}
  .head .toko{font-size:22px;font-weight:bold}
  .head .no{font-size:20px;font-weight:bold;text-align:right}
  .head small{display:block;margin-top:4px;font-size:12px;opacity:.9}
  .logo{display:block;width:120px;height:56px;color:${WARNA_LOGO}}
  .logo path{fill:currentColor}
  .isi{padding:20px 24px}
  .info{display:flex;justify-content:space-between;gap:16px;flex-wrap:wrap;margin-bottom:18px}
  .lbl{color:#888;font-size:11px;letter-spacing:.04em}
  .nama{font-size:16px;font-weight:bold;margin:3px 0}
  .tabel{overflow-x:auto}
  table{width:100%;border-collapse:collapse}
  th{background:${WARNA};color:#fff;padding:9px 10px;text-align:left}
  td{padding:9px 10px;border-bottom:1px solid #eee}
  tr:nth-child(even) td{background:#f6f8f7}
  .c{text-align:center}.r{text-align:right}
  th.c{text-align:center}th.r{text-align:right}
  .total td{border-top:2px solid ${WARNA};border-bottom:0;font-weight:bold;font-size:16px;background:#fff!important}
  .total .nilai{color:${WARNA}}
  .warn{margin-top:6px;color:#b00020;font-size:12px}
  .bayar{margin-top:24px;padding:12px 14px;background:#f6f8f7;border-left:4px solid ${WARNA}}
  .foot{margin-top:24px;text-align:center;color:#888;font-size:12px}
  @media print{
    body{background:#fff}.wrap{padding:0;max-width:none}.bar{display:none}
    .kertas{box-shadow:none;border-radius:0}
    *{-webkit-print-color-adjust:exact;print-color-adjust:exact}
  }
</style></head><body>
<div class="wrap">
  <div class="bar"><button class="btn" onclick="window.print()">Cetak / Simpan PDF</button></div>
  <div class="kertas">
    <div class="head">
      <div>${LOGO_SVG}<small>Invoice Pesanan</small></div>      
      <div class="no">${noInv}<small>${tgl}</small></div>
    </div>
    <div class="isi">
      <div class="info">
        <div>
          <div class="lbl">DITAGIHKAN KEPADA</div>
          <div class="nama">${esc(h[4])}</div>
          ${h[6] ? '<div>WA: ' + esc(samarkanWA(h[6])) + '</div>' : ''}
          ${h[7] ? '<div>' + esc(h[7]) + '</div>' : ''}
        </div>
        <div style="text-align:right">
          <div class="lbl">PENGIRIMAN</div>
          <div class="nama">${esc(h[8] || '-')}</div>
        </div>
      </div>
      <div class="tabel"><table>
        <tr><th>Item</th><th class="c">Qty</th><th class="r">Harga</th><th class="r">Subtotal</th></tr>
        ${baris}
        <tr class="total"><td colspan="3" class="r">TOTAL</td><td class="r nilai">${rupiah(d.total)}</td></tr>
      </table></div>
      ${d.tanpaHarga.length ? '<div class="warn">* Total belum termasuk item tanpa harga.</div>' : ''}
      ${h[5] ? '<div style="margin-top:16px"><b>Catatan:</b> ' + esc(h[5]) + '</div>' : ''}
      <div class="bayar"><div class="lbl">PEMBAYARAN</div><div style="margin-top:3px">${esc(INFO_BAYAR)}</div></div>
      <div class="foot">Terima kasih telah berbelanja di ${esc(NAMA_TOKO)}</div>
    </div>
  </div>
</div>
</body></html>`;
}

// =====================================================
// WEB APP: webhook (doPost) & halaman invoice (doGet)
// =====================================================
function doGet(e) {
  const p = (e && e.parameter) || {};

  // Dashboard (khusus admin, link dari perintah "dashboard")
  if (p.dash) {
    const exp = Number(p.exp);
    const valid = exp && exp > Date.now() / 1000 && p.k === tandatanganDash(exp);
    if (!valid) return pesanHtml('Link dashboard tidak valid atau sudah kedaluwarsa. Ketik "dashboard" di grup untuk meminta link baru.');
    return HtmlService.createHtmlOutput(halamanDashboard(p, exp))
      .setTitle('Dashboard')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  if (!p.inv) return jawab('web app aktif');

  const id = Number(p.inv);
  const html = (id && p.k === tandatangan(id)) ? halamanInvoice(id) : null;
  if (!html) {
    return HtmlService
      .createHtmlOutput('<p style="font-family:Arial;padding:24px">Invoice tidak ditemukan atau link tidak valid.</p>')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  return HtmlService.createHtmlOutput(html)
    .setTitle('Invoice')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    if (!e.parameter || e.parameter.token !== TOKEN) {
      tulisLog('ditolak', 'unauthorized: token tidak cocok');
      return jawab('unauthorized');
    }

    let data = {};
    const tipe = (e.postData && e.postData.type) || '';
    if (tipe.indexOf('json') >= 0) data = JSON.parse(e.postData.contents);
    else data = e.parameter || {};

    const teks = String(data.message || data.text || '');
    if (ID_GRUP && String(data.sender) !== ID_GRUP) {
      tulisLog(JSON.stringify(data), 'diabaikan: bukan dari grup target');
      return jawab('ignored');
    }

    // Abaikan pesan yang sama kalau webhook dikirim ulang
    if (sudahDiproses(data, teks)) {
      tulisLog(JSON.stringify(data), 'diabaikan: pesan duplikat (webhook dikirim ulang)');
      return jawab('duplikat');
    }

    // Perintah: dashboard (khusus admin, link dikirim ke chat pribadi)
    if (/^dashboard$/i.test(teks.trim())) {
      const pengirimDash = String(data.member || '').replace(/\D/g, '');
      if (!pengirimDash || ADMIN.indexOf(pengirimDash) < 0) {
        tulisLog(JSON.stringify(data), 'dashboard ditolak: pengirim bukan admin');
        return jawab('ignored');
      }
      const pesanDash = '📊 *Dashboard ' + NAMA_TOKO + '*\n' + linkDashboard() +
        '\n\nLink berlaku ' + Math.round(DASHBOARD_JAM * 60) + ' menit.';
      const responDash = kirimWA(data.sender, pesanDash);
      tulisLog(JSON.stringify(data), 'dashboard dikirim ke grup | fonnte: ' + responDash);
      return jawab('ok');
    }

    // Perintah: invoice 5
    const cmd = teks.trim().match(/^invoice\s+#?(\d+)$/i);
    if (cmd) {
      const pengirim = String(data.member || '').replace(/\D/g, '');
      if (ADMIN.length && ADMIN.indexOf(pengirim) < 0) {
        tulisLog(JSON.stringify(data), 'invoice ditolak: pengirim bukan admin');
        return jawab('ignored');
      }

      let respon = '';
      let mode = 'link web';
      const d = dataInvoice(cmd[1]);
      if (!d) {
        respon = kirimWA(data.sender, 'Order dengan id ' + cmd[1] + ' tidak ditemukan.');
        mode = 'tidak ditemukan';
      } else {
        const noInv = 'INV-' + String(cmd[1]).padStart(4, '0');
        // sengaja tidak memakai kata "Customer:" agar balasan bot tidak terbaca sebagai order
        const pesan = '*' + noInv + '* | ' + NAMA_TOKO + '\n' +
          'Atas nama: ' + d.h[4] + '\n' +
          'Total: ' + rupiah(d.total) + '\n\n' +
          'Lihat / cetak invoice:\n' + linkInvoice(cmd[1]) + '\n\n' +
          '*PEMBAYARAN*'+'\n'+'Transfer Bank Jago 103951912025 a.n. Rizka Ayu Prastiwi' +
          (d.tanpaHarga.length ? '\n\n⚠️ Ada item tanpa harga: ' + d.tanpaHarga.join(', ') : '');
        respon = kirimWA(data.sender, pesan);
      }
      tulisLog(JSON.stringify(data), 'invoice ' + cmd[1] + ' | mode: ' + mode + ' | fonnte: ' + respon);
      return jawab('ok');
    }

    // Perintah: hapus 5 (memberi remark 1 pada kolom J / isDeleted)
    const cmdHapus = teks.trim().match(/^hapus\s+#?(\d+)$/i);
    if (cmdHapus) {
      const pengirim = String(data.member || '').replace(/\D/g, '');
      if (ADMIN.length && ADMIN.indexOf(pengirim) < 0) {
        tulisLog(JSON.stringify(data), 'hapus ditolak: pengirim bukan admin');
        return jawab('ignored');
      }

      const idTarget = Number(cmdHapus[1]);
      const ss = SpreadsheetApp.getActive();
      const sh = ss.getSheetByName('Orderan');
      let terhapus = false;

      if (sh && sh.getLastRow() >= 2) {
        const dataRow = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
        for (let i = 0; i < dataRow.length; i++) {
          if (Number(dataRow[i][0]) === idTarget) {
            sh.getRange(i + 2, 10).setValue(1); // Mengisi angka 1 pada kolom J (ke-10)
            terhapus = true;
          }
        }
      }

      const pesan = terhapus 
        ? '✅ Order dengan ID ' + idTarget + ' berhasil dihapus (isDeleted = 1).' 
        : '⚠️ Order dengan ID ' + idTarget + ' tidak ditemukan.';
      const respon = kirimWA(data.sender, pesan);
      tulisLog(JSON.stringify(data), 'hapus ' + idTarget + ' | fonnte: ' + respon);
      return jawab('ok');
    }

    if (!/customer\s*:/i.test(teks)) {
      tulisLog(JSON.stringify(data), 'diabaikan: bukan format order');
      return jawab('bukan order');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    let r;
    try {
      const hasilParse = parseOrders(teks);
      r = catatOrders(hasilParse.orders, hasilParse.dilewati);
    } finally {
      lock.releaseLock();
    }

    let ringkas = r.jumlahItem + ' item dari ' + r.jumlahOrder + ' order dicatat';
    if (r.daftarId.length) ringkas += ' | id: ' + r.daftarId.map(o => o.id).join(', ');
    if (r.jumlahDuplikat) ringkas += ' | duplikat: ' + r.jumlahDuplikat;
    if (r.peringatan.length) ringkas += ' | cek: ' + r.peringatan.join('; ');
    if (r.dilewati.length) ringkas += ' | tidak terbaca: ' + r.dilewati.join('; ');

    
    // Balasan bot berisi id order
    const pengirimOrder = String(data.member || '').replace(/\D/g, '');
    const bolehBalas = !BALAS_HANYA_ADMIN || ADMIN.length === 0 || ADMIN.indexOf(pengirimOrder) >= 0;
    let responKirim = 'tidak membalas';

    if (bolehBalas) {
      let pesan;
      if (r.daftarId.length) {
        pesan = '✅ *Order tercatat*\n' +
          r.daftarId.map(o => 'ID ' + o.id + ' | ' + o.customer + ' (' + o.jumlahItem + ' item)').join('\n');
        if (r.jumlahDuplikat) pesan += '\n\n⚠️ ' + r.jumlahDuplikat + ' baris mirip order yang sudah ada hari ini (kemungkinan duplikat).';
        if (r.peringatan.length) pesan += '\n\nPerlu dicek:\n' + r.peringatan.slice(0, 5).join('\n');
        if (r.dilewati.length) pesan += '\n\nBaris tidak terbaca:\n' + r.dilewati.slice(0, 5).join('\n');
      } else {
        pesan = '⚠️ Order tidak tercatat. Cek formatnya.' +
          (r.dilewati.length ? '\n\nBaris tidak terbaca:\n' + r.dilewati.slice(0, 5).join('\n') : '');
      }
      responKirim = kirimWA(data.sender, pesan);
    }

    tulisLog(JSON.stringify(data), ringkas + ' | balasan: ' + responKirim);
    return jawab('ok');
  } catch (err) {
    tulisLog('error', String(err));
    return jawab('error');
  }
}

// =====================================================
// FUNGSI UJI (jalankan dari editor, lihat hasil di Log eksekusi)
// =====================================================
function ujiWebhook() {
  const contoh = 'Customer: Uji Coba\nWA: 081200000000\nDelivery: Ambil\nKaos hitam L x2\nTopi putih x1';
  const { orders, dilewati } = parseOrders(contoh);
  const r = catatOrders(orders, dilewati);
  tulisLog('uji manual', r.jumlahItem + ' item dicatat');
}

function ujiLink() {
  Logger.log(linkInvoice(1)); // ganti 1 dengan id yang ada di Orderan
}

function ujiKirim() {
  Logger.log(kirimWA(ID_GRUP, 'Tes bot: koneksi OK'));
}

function ujiDaftarGrup() {
  const res = UrlFetchApp.fetch('https://api.fonnte.com/get-whatsapp-group', {
    method: 'post',
    headers: { Authorization: FONNTE_TOKEN },
    muteHttpExceptions: true
  });
  Logger.log(res.getContentText());
}

// Jalankan SEKALI SAJA (dan lagi hanya kalau bot masuk ke grup baru).
// Setelah berhasil, sebaiknya beri komentar atau hapus fungsi ini.
function perbaruiDaftarGrup() {
  const res = UrlFetchApp.fetch('https://api.fonnte.com/fetch-group', {
    method: 'post',
    headers: { Authorization: FONNTE_TOKEN },
    muteHttpExceptions: true
  });
  Logger.log(res.getContentText());
}

// Logo SippinSlow (SVG inline). Warna diatur lewat CSS: .logo path { fill: currentColor }
// dan .logo { color: ... } di halamanInvoice, nilainya dari WARNA_LOGO.
const LOGO_SVG = `<svg class="logo" role="img" aria-label="SippinSlow" viewBox="0 0 1080 503" xmlns="http://www.w3.org/2000/svg" style="fill-rule:evenodd;clip-rule:evenodd;stroke-linejoin:round;stroke-miterlimit:2;"><g transform="matrix(1,0,0,1,-8566.46,-1.31772)"><g id="logo_typo_ori" transform="matrix(0.656354,0,0,0.656354,9782.98,-101.806)"><rect x="-1853.45" y="157.116" width="1645.45" height="765.768" style="fill:none;"/><clipPath id="logoClip"><rect x="-1853.45" y="157.116" width="1645.45" height="765.768"/></clipPath><g clip-path="url(#logoClip)"><g transform="matrix(4.37778,0,0,4.37778,-2199.9,-1380.39)"><g><g transform="matrix(1,0,0,1,-10.657,34.4534)"><path d="M192.588,363.48C190.416,364.665 185.414,370.784 179.411,376.109C173.887,381.01 164.49,386.826 159.613,388.761C154.475,390.799 149.11,386.737 151.401,381.422C154.325,374.639 162.071,367.482 162.071,367.482C162.071,367.482 169.878,360.586 174.147,355.192C177.177,351.364 179.722,346.371 174.992,342.248C171.588,339.281 166.155,339.284 162.071,344.637C159.032,348.62 151.984,364.291 151.984,364.291C151.984,364.291 139.928,385.554 138.546,389.6C137.02,394.066 137.628,398.645 141.18,401.424C145.419,404.74 149.851,404.089 155.568,401.424C160.866,398.954 167.575,393.992 174.992,387.844C182.393,381.71 192.024,371.094 194.956,367.033C195.79,365.88 193.837,362.799 192.588,363.48ZM180.744,336.41C183.339,336.945 188.95,335.592 191.403,333.702C193.857,331.813 195.774,327.781 195.464,325.074C195.154,322.367 191.573,318.701 189.542,317.46C187.761,316.371 185.179,316.758 183.282,317.629C181.195,318.588 178.263,321.069 177.022,323.212C175.791,325.339 175.217,328.288 175.838,330.488C176.458,332.687 178.234,335.891 180.744,336.41Z" /></g><g transform="matrix(1,0,0,1,165.561,34.4534)"><path d="M192.588,363.48C190.416,364.665 185.414,370.784 179.411,376.109C173.887,381.01 164.49,386.826 159.613,388.761C154.475,390.799 149.11,386.737 151.401,381.422C154.325,374.639 162.071,367.482 162.071,367.482C162.071,367.482 169.878,360.586 174.147,355.192C177.177,351.364 179.722,346.371 174.992,342.248C171.588,339.281 166.155,339.284 162.071,344.637C159.032,348.62 151.984,364.291 151.984,364.291C151.984,364.291 139.928,385.554 138.546,389.6C137.02,394.066 137.628,398.645 141.18,401.424C145.419,404.74 149.851,404.089 155.568,401.424C160.866,398.954 167.575,393.992 174.992,387.844C182.393,381.71 192.024,371.094 194.956,367.033C195.79,365.88 193.837,362.799 192.588,363.48ZM180.744,336.41C183.339,336.945 188.95,335.592 191.403,333.702C193.857,331.813 195.774,327.781 195.464,325.074C195.154,322.367 191.573,318.701 189.542,317.46C187.761,316.371 185.179,316.758 183.282,317.629C181.195,318.588 178.263,321.069 177.022,323.212C175.791,325.339 175.217,328.288 175.838,330.488C176.458,332.687 178.234,335.891 180.744,336.41Z" /></g><g transform="matrix(-5.55112e-17,1,1,5.55112e-17,82.6852,172.308)"><path d="M183.97,371.87C186.467,372.552 190.302,372.902 192.282,371.8C192.569,371.64 192.852,371.443 193.13,371.214C193.594,370.831 194.041,370.358 194.455,369.826C198.243,365.815 201.474,362.047 202.968,359.979C203.801,358.825 201.848,355.745 200.599,356.426C199.679,356.928 198.251,358.315 196.454,360.153C195.723,357.428 194.266,354.476 192.916,353.232C191.032,351.493 187.394,351.917 185.245,352.695C183.096,353.473 181.033,355.657 180.023,357.897C179.004,360.154 178.696,363.983 179.133,366.238C179.53,368.287 180.721,370.611 182.644,371.424C183.013,371.58 183.464,371.732 183.97,371.87Z" /></g><g transform="matrix(1,0,0,1,-87.4706,34.4534)"><path d="M285.816,334.543C289.642,327.735 297.383,329.955 300.58,332.648C304.428,335.89 304.209,341.2 301.442,344.801C297.857,349.466 283.559,364.271 285.136,364.496C289.063,360.092 297.486,350.353 303.371,346.091C311.465,340.23 319.817,341.032 324.354,344.801C328.839,348.527 329.529,355.793 325.066,362.921C321.817,368.11 313.884,377.496 307.108,384.794C308.687,386.852 332.915,365.821 336.778,363.48C337.996,362.743 339.981,365.88 339.147,367.033C336.214,371.094 295.475,406.049 281.562,408.824C274.523,410.228 266.241,408.215 261.141,404.882C257.626,402.585 255.942,397.84 255.942,397.84C255.942,397.84 243.401,415.254 234.151,428.463C230.49,439.901 226.482,448.051 223.358,449.702C214.905,454.166 206.788,447.086 211.6,439.342C226.504,415.356 261.712,377.429 285.816,334.543ZM290.689,367.693C284.856,373.917 270.441,389.282 274.846,393.039C279.674,397.157 297.045,386.595 302.877,380.371C308.331,374.551 317.295,360.716 312.059,356.708C308.017,353.613 295.197,362.883 290.689,367.693Z" /></g><g transform="matrix(1,0,0,1,-18.3297,34.4534)"><path d="M285.816,334.543C289.642,327.735 297.383,329.955 300.58,332.648C304.428,335.89 304.209,341.2 301.442,344.801C297.857,349.466 283.559,364.271 285.136,364.496C289.063,360.092 297.486,350.353 303.371,346.091C311.465,340.23 319.817,341.032 324.354,344.801C328.839,348.527 329.529,355.793 325.066,362.921C321.817,368.11 313.884,377.496 307.108,384.794C308.687,386.852 332.915,365.821 336.778,363.48C337.996,362.743 339.981,365.88 339.147,367.033C336.214,371.094 295.475,406.049 281.562,408.824C274.523,410.228 266.241,408.215 261.141,404.882C257.626,402.585 255.942,397.84 255.942,397.84C255.942,397.84 243.401,415.254 234.151,428.463C230.49,439.901 226.482,448.051 223.358,449.702C214.905,454.166 206.788,447.086 211.6,439.342C226.504,415.356 261.712,377.429 285.816,334.543ZM290.689,367.693C284.856,373.917 270.441,389.282 274.846,393.039C279.674,397.157 297.045,386.595 302.877,380.371C308.331,374.551 317.295,360.716 312.059,356.708C308.017,353.613 295.197,362.883 290.689,367.693Z" /></g><g transform="matrix(1,0,0,1,-28.93,34.4534)"><path d="M454.99,374.986C453.896,376.08 451.024,378.569 449.017,380.358C438.548,389.693 431.157,385.928 429.256,383.614C427.221,381.137 429.58,377.167 432.469,374.14C438.104,368.236 442.616,364.01 445.671,359.425C449.467,353.728 449.137,346.984 444.041,343.109C438.552,338.935 428.633,338.352 422.928,345.434C417.658,351.975 411.863,363.935 402.895,373.463C399.272,377.312 395.621,380.945 393.007,382.935C390.984,384.476 387.531,385.221 385.806,383.614C384.064,381.991 386.027,377.64 389.988,371.932C394.233,365.816 404.534,360.531 408.647,355.698C411.853,351.93 414.77,345.14 410.151,341.692C405.297,338.068 398.923,342.536 395.455,346.426C391.48,350.886 385.806,363.48 385.806,363.48C385.806,363.48 375.391,381.661 372.269,387.631C369.011,393.859 369.257,398.516 374.534,401.929C379.645,405.235 386.861,404.555 392.167,399.404C398.541,393.217 401.795,382.768 408.647,374.986C414.98,367.793 427.389,353.291 431.657,356.721C438.544,362.255 423.439,371.758 418.46,376.677C411.964,383.096 408.177,395.413 414.4,400.703C420.7,406.058 429.521,403.48 433.261,400.703C445.323,391.749 450.775,385.496 457.706,378.635C459.325,377.032 456.419,373.557 454.99,374.986Z" /></g><g transform="matrix(1,0,0,1,65.2149,37.8685)"><path d="M77.125,360.065C74.953,361.25 57.216,381.299 54.114,379.015C55.813,371.504 51.485,361.146 47.854,357.02C46.284,355.235 44.068,352.54 45.147,350.421C46.67,347.432 52.669,346.51 55.781,343.38C59.981,339.155 59.131,334.88 56.991,332.255C54.891,329.681 49.391,328.581 44.312,333.837C39.084,339.247 37.703,343.823 37.703,343.823C37.703,343.823 36.307,348.87 28.504,356.154C25.987,358.504 24.685,359.414 22.674,361.425C21.604,362.495 24.743,365.611 25.687,364.768C26.727,363.838 38.041,353.636 38.041,353.636C38.041,353.636 41.57,357.706 42.778,359.722C45.374,364.051 44.733,372.217 41.594,378.338C39.403,382.612 32.565,383.504 29.243,380.707C25.21,377.31 29.722,371.091 27.382,371.401C25.041,371.711 18.758,373.308 15.2,382.568C12.632,389.253 15.233,393.987 20.445,397.965C27.199,403.119 36.096,402.224 42.778,398.472C52.423,393.057 76.532,367.679 79.493,363.618C80.332,362.468 78.374,359.384 77.125,360.065Z" /></g><g transform="matrix(1,0,0,1,115.206,131.597)"><path d="M75.86,353.038C73.688,354.223 55.951,374.272 52.849,371.988C54.548,364.477 50.22,354.119 46.589,349.993C45.019,348.208 42.803,345.513 43.882,343.394C45.405,340.405 51.404,339.483 54.516,336.353C58.716,332.128 57.866,327.852 55.726,325.228C53.626,322.654 48.126,321.554 43.047,326.81C37.819,332.219 36.438,336.796 36.438,336.796C36.438,336.796 35.042,341.843 27.239,349.127C24.722,351.477 23.42,352.387 21.409,354.398C20.339,355.468 23.478,358.584 24.422,357.741C25.462,356.811 36.776,346.609 36.776,346.609C36.776,346.609 40.305,350.679 41.513,352.695C44.109,357.024 43.468,365.189 40.329,371.311C38.138,375.585 31.3,376.477 27.978,373.68C23.945,370.283 28.457,364.064 26.117,364.374C23.776,364.684 17.493,366.28 13.935,375.541C11.366,382.226 13.968,386.96 19.18,390.937C25.934,396.092 34.831,395.197 41.513,391.445C51.158,386.03 75.267,360.652 78.228,356.591C79.067,355.441 77.109,352.357 75.86,353.038Z" /></g><g transform="matrix(1,0,0,1,116.063,131.726)"><path d="M87.534,348.808C100.703,338.492 82.966,341.702 82.966,341.702C82.966,341.702 70.579,356.67 65.708,363.697C59.671,372.408 57.374,383.34 66.554,390.091C76.119,397.126 88.628,390.493 95.822,384.376C103.855,377.546 115.907,361.104 119.681,355.745C120.45,354.652 118.944,351.468 117.819,352.192C114.492,354.335 105.891,365.305 99.716,368.604C94.056,371.628 85.577,376.719 80.766,371.988C75.502,366.811 83.003,355.461 87.534,348.808Z" style="fill-rule:nonzero;"/></g><g transform="matrix(1,0,0,1,116.063,131.726)"><path d="M182.451,353.038C178.503,354.307 172.198,363.489 166.508,357.684C169.277,353.337 174.877,343.896 164.755,335.025C154.581,326.107 135.21,332.046 123.741,343.225C113.149,353.549 97.975,375.157 108.725,387.046C128.203,408.586 154.077,376.323 156.057,372.834C162.208,375.249 185.553,357.465 186.173,355.745C186.694,354.302 183.912,352.569 182.451,353.038ZM159.61,354.223C159.61,354.223 157.668,354.186 153.903,356.078C151.668,357.201 149.239,361.007 148.996,363.94C148.79,366.424 148.443,369.45 148.443,369.45C148.443,369.45 132.825,381.837 126.956,375.033C120.582,367.645 124.17,355.582 130.781,349.277C141.951,338.625 154.427,338.524 158.588,343.225C163.356,348.611 159.61,354.223 159.61,354.223Z" style="fill-rule:nonzero;"/></g><g transform="matrix(1,0,0,1,114.76,131.726)"><path d="M289.484,352.552C287.454,352.947 276,368.533 262.956,368.809C253.258,369.015 255.543,360.99 255.543,360.99C255.543,360.99 267.835,352.42 274.548,344.816C278.337,340.525 279.832,336.534 275.472,332.863C271.464,329.49 266.491,332.015 263.533,334.822C255.502,342.446 248.944,358.791 248.944,358.791C248.944,358.791 240.389,368.604 236.635,371.166C220.848,381.943 217.18,374.159 221.873,364.543C222.905,362.429 225.448,358.791 225.448,358.791C225.448,358.791 237.324,347.571 242.098,340.98C247.42,333.63 238.171,328.02 232.723,333.904C225.579,341.62 216.967,358.114 216.967,358.114C216.967,358.114 206.813,368.238 197.281,373.736C188.779,378.64 183.345,374.643 184.512,369.732C187.002,359.252 193.374,355.664 193.374,355.664C193.374,355.664 214.784,334.333 208.129,329.015C201.994,324.113 197.039,327.913 191.418,335.544C184.849,344.463 183.297,353.038 183.297,353.038C183.297,353.038 173.755,366.736 170.006,376.329C167.495,382.752 166.73,388.646 170.603,391.98C175.642,396.318 182.287,393.041 186.93,389.776C192.309,385.994 206.903,375.611 206.903,375.611C206.903,375.611 202.091,384.604 206.307,390.43C209.956,395.472 217.716,395.531 223.44,391.501C228.974,387.605 247.76,368.096 247.76,368.096C247.76,368.096 246.058,374.944 251.451,378.702C255.901,381.803 260.936,380.904 266.12,378.192C274.583,373.766 289.561,357.561 291.213,355.224C292.352,353.615 291.419,352.175 289.484,352.552Z" style="fill-rule:nonzero;"/></g></g></g></g></g></g></svg>`;
