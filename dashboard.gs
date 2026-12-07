// =====================================================
// DASHBOARD (khusus admin)
// Tempel seluruh isi file ini di bagian paling bawah kode Apps Script.
// =====================================================
const DASHBOARD_JAM = 1; // masa berlaku link dashboard (jam)
function angkaAtauNull(v) {
if (v === '' || v === null || v === undefined) return null;
const n = Number(v);
return isNaN(n) ? null : n;
}
// Sheet Harga: kolom A = nama_item, B = harga (jual), C = hpp (modal per item)
function ambilHargaHpp() {
const sh = SpreadsheetApp.getActive().getSheetByName('Harga');
const peta = {};
if (!sh || sh.getLastRow() < 2) return peta;
sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(r => {
const nama = String(r[0]).toLowerCase().replace(/\s+/g, ' ').trim();
if (!nama) return;
peta[nama] = { harga: angkaAtauNull(r[1]), hpp: angkaAtauNull(r[2]) };
  });
return peta;
}
// "ROASTED MILK TEA 250ML" -> 250 ; "ES TEH 1L" -> 1000 ; tanpa volume -> null
function parseVolumeMl(nama) {
const m = String(nama).match(/(\d+(?:[.,]\d+)?)\s*(ml|l|lt|liter)\b/i);
if (!m) return null;
const n = parseFloat(m[1].replace(',', '.'));
return /^(l|lt|liter)$/i.test(m[2]) ? n * 1000 : n;
}
function fmtNum(n) {
return Math.round(n).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}
function fmtTgl(s) {
const p = String(s).split('-');
return p[2] + '/' + p[1] + '/' + p[0];
}
function fmtVol(ml) {
if (ml === null || ml === undefined) return '-';
if (ml >= 1000) return (Math.round(ml / 10) / 100).toString().replace('.', ',') + ' L';
return fmtNum(ml) + ' ML';
}
function rupiahTanda(n) {
return (n < 0 ? '-' : '') + rupiah(Math.abs(n));
}
// ----- Link dashboard (bertanda tangan + kedaluwarsa) -----
function tandatanganDash(exp) {
const sig = Utilities.computeHmacSha256Signature('dashboard:' + Number(exp), RAHASIA_LINK);
return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 16);
}
function linkDashboard() {
const exp = Math.floor(Date.now() / 1000) + DASHBOARD_JAM * 3600;
return ScriptApp.getService().getUrl() + '?dash=1&exp=' + exp + '&k=' + tandatanganDash(exp);
}
function pesanHtml(teks) {
return HtmlService
    .createHtmlOutput('<p style="font-family:Arial;padding:24px;line-height:1.5">' + esc(teks) + '</p>')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
// ----- Hitung data dashboard untuk rentang tanggal (yyyy-MM-dd) -----
function dataDashboard(dari, sampai) {
const ss = SpreadsheetApp.getActive();
const zona = ss.getSpreadsheetTimeZone();
const sh = ss.getSheetByName('Orderan');
const out = { items: [], recentOrders: [], jumlahOrder: 0, totalQty: 0, totalMl: 0, omzet: 0, modal: 0, laba: 0, omzetBerHpp: 0, tanpaHarga: [], tanpaHpp: [], tanpaVolume: [] };
if (!sh || sh.getLastRow() < 2) return out;
const hargaPeta = ambilHargaHpp();
const peta = {};
const idUnik = {};
sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(r => {
if (!(r[1] instanceof Date)) return;
if (Number(r[9]) === 1) return;
const tgl = Utilities.formatDate(r[1], zona, 'yyyy-MM-dd');
if (tgl < dari || tgl > sampai) return;
const nama = String(r[2]).trim();
const qty = Number(r[3]);
if (!nama || !(qty > 0)) return;
out.recentOrders.push({
id: r[0],
tanggal: Utilities.formatDate(r[1], zona, 'yyyy-MM-dd HH:mm:ss'),
customer: String(r[4]).trim(),
nama: nama,
qty: qty,
notes: String(r[5]).trim()
    });
const key = nama.toUpperCase().replace(/\s+/g, ' ');
if (!peta[key]) peta[key] = { nama: key, qty: 0 };
peta[key].qty += qty;
idUnik[r[0]] = true;
  });
Object.keys(peta).forEach(key => {
const it = peta[key];
const hp = hargaPeta[key.toLowerCase()] || {};
const ml = parseVolumeMl(it.nama);
it.mlSatuan = ml;
it.totalMl = ml === null ? null : ml * it.qty;
it.omzet = hp.harga != null ? hp.harga * it.qty : null;
it.laba = (hp.harga != null && hp.hpp != null) ? (hp.harga - hp.hpp) * it.qty : null;
out.totalQty += it.qty;
if (it.totalMl !== null) out.totalMl += it.totalMl; else out.tanpaVolume.push(it.nama);
if (it.omzet !== null) out.omzet += it.omzet; else out.tanpaHarga.push(it.nama);
if (it.laba !== null) {
out.laba += it.laba;
out.modal += hp.hpp * it.qty;
out.omzetBerHpp += it.omzet;
    } else if (hp.harga != null) {
out.tanpaHpp.push(it.nama);
    }
out.items.push(it);
  });
out.items.sort((a, b) => b.qty - a.qty || a.nama.localeCompare(b.nama));
out.jumlahOrder = Object.keys(idUnik).length;
out.recentOrders.sort((a, b) => b.id - a.id);
return out;
}
// Daftar tanggal (yyyy-MM-dd) yang punya order, urut naik. Dipakai untuk slider.
function daftarTanggalOrder() {
const ss = SpreadsheetApp.getActive();
const zona = ss.getSpreadsheetTimeZone();
const sh = ss.getSheetByName('Orderan');
if (!sh || sh.getLastRow() < 2) return [];
const set = {};
sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().forEach(r => {
if (r[0] instanceof Date) set[Utilities.formatDate(r[0], zona, 'yyyy-MM-dd')] = true;
  });
return Object.keys(set).sort();
}
// ----- Halaman dashboard -----
function halamanDashboard(p, exp) {
const zona = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
const hariIni = Utilities.formatDate(new Date(), zona, 'yyyy-MM-dd');
const pola = /^\d{4}-\d{2}-\d{2}$/;
let dari = pola.test(p.dari || '') ? p.dari : hariIni.slice(0, 8) + '01';
let sampai = pola.test(p.sampai || '') ? p.sampai : hariIni;
if (dari > sampai) { const t = dari; dari = sampai; sampai = t; }
const d = dataDashboard(dari, sampai);
const tanggalList = daftarTanggalOrder();
// tautan cepat rentang tanggal
const urlDasar = ScriptApp.getService().getUrl();
const base = urlDasar + '?dash=1&exp=' + exp + '&k=' + encodeURIComponent(p.k);
const lnk = (a, b) => esc(base + '&dari=' + a + '&sampai=' + b);
const pad = n => String(n).padStart(2, '0');
const y = Number(hariIni.slice(0, 4));
const m = Number(hariIni.slice(5, 7));
const tujuhHari = Utilities.formatDate(new Date(Date.now() - 6 * 86400000), zona, 'yyyy-MM-dd');
const akhirLalu = new Date(y, m - 1, 0);
const lbl = akhirLalu.getFullYear() + '-' + pad(akhirLalu.getMonth() + 1);
const lnkHariIni = lnk(hariIni, hariIni);
const lnk7 = lnk(tujuhHari, hariIni);
const lnkBulanIni = lnk(hariIni.slice(0, 8) + '01', hariIni);
const lnkBulanLalu = lnk(lbl + '-01', lbl + '-' + pad(akhirLalu.getDate()));
const lnkSemua = lnk('2000-01-01', hariIni);
const margin = d.omzetBerHpp > 0 ? (Math.round(d.laba / d.omzetBerHpp * 1000) / 10) : null;
// chart: item terlaris -> paling sedikit
const maxQty = d.items.length ? d.items[0].qty : 1;
const chart = d.items.length
    ? d.items.map((it, i) =>
'<div class="row"><div class="rank">' + (i + 1) + '</div>' +
'<div class="mid"><div class="lab">' + esc(it.nama) + '</div>' +
'<div class="track"><div class="fill" style="width:' + Math.max(2, Math.round(it.qty / maxQty * 100)) + '%"></div></div></div>' +
'<div class="val">' + fmtNum(it.qty) + '</div></div>'
      ).join('')
    : '<div class="kosong">Tidak ada order pada rentang tanggal ini.</div>';
const baris = d.items.map((it, i) =>
'<tr><td class="c">' + (i + 1) + '</td><td>' + esc(it.nama) + '</td>' +
'<td class="r">' + fmtNum(it.qty) + '</td>' +
'<td class="r">' + (it.mlSatuan === null ? '-' : fmtVol(it.mlSatuan)) + '</td>' +
'<td class="r">' + fmtVol(it.totalMl) + '</td>' +
'<td class="r">' + (it.omzet === null ? '-' : rupiah(it.omzet)) + '</td>' +
'<td class="r">' + (it.laba === null ? '-' : rupiahTanda(it.laba)) + '</td></tr>'
  ).join('');
const barisOrder = d.recentOrders.map(ro => 
'<tr>' + 
'<td class="c"><input type="checkbox" style="transform: scale(1.5); cursor: pointer;" onchange="this.closest(\'tr\').style.textDecoration = this.checked ? \'line-through\' : \'none\'; this.closest(\'tr\').style.opacity = this.checked ? \'0.5\' : \'1\';"></td>' + 
'<td class="c">' + ro.id + '</td>' + 
'<td>' + esc(ro.tanggal) + '</td>' +
'<td>' + esc(ro.customer) + '</td>' + 
'<td>' + esc(ro.nama) + '</td>' + 
'<td class="c">' + ro.qty + '</td>' + 
'<td>' + esc(ro.notes) + '</td>' + 
'</tr>'
  ).join('');
const peringatan = [];
if (d.tanpaVolume.length) peringatan.push('Volume tidak terbaca dari nama item (tidak masuk total volume): ' + d.tanpaVolume.join(', '));
if (d.tanpaHarga.length) peringatan.push('Harga belum diisi di sheet Harga (tidak masuk omzet dan laba): ' + d.tanpaHarga.join(', '));
if (d.tanpaHpp.length) peringatan.push('HPP belum diisi di sheet Harga (tidak masuk laba): ' + d.tanpaHpp.join(', '));
return `<!DOCTYPE html>
<html lang="id"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
  *{box-sizing:border-box}
  body{margin:0;background:#eef1f0;font-family:Arial,Helvetica,sans-serif;color:#222;font-size:14px}
  .wrap{max-width:960px;margin:0 auto;padding:16px}
  .head{background:${WARNA};color:#fff;border-radius:10px;padding:18px 22px;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
  .logo{display:block;width:120px;height:56px;color:${WARNA_LOGO}}
  .logo path{fill:currentColor}
  .head .jdl{font-size:20px;font-weight:bold;text-align:right}
  .head small{display:block;margin-top:4px;font-size:12px;opacity:.9;font-weight:normal}
  .card{background:#fff;border-radius:10px;box-shadow:0 1px 4px rgba(0,0,0,.12);padding:16px 18px;margin-top:14px}
  .card h2{margin:0 0 12px;font-size:15px}
  form.filter{display:flex;gap:10px;flex-wrap:wrap;align-items:flex-end}
  form.filter label{font-size:11px;color:#888;display:block;margin-bottom:3px}
  form.filter input[type=date]{padding:8px;border:1px solid #ccd3d0;border-radius:6px;font-size:14px}
  .btn{background:${WARNA};color:#fff;border:0;border-radius:6px;padding:9px 16px;font-size:14px;cursor:pointer}
  .cepat{margin-top:12px;display:flex;gap:8px;flex-wrap:wrap}
  .cepat a{font-size:12px;color:${WARNA};border:1px solid ${WARNA};border-radius:999px;padding:5px 12px;text-decoration:none}
  .cards{display:flex;flex-wrap:wrap;gap:12px;margin-top:14px}
  .stat{flex:1 1 calc(20% - 10px);min-width:120px;background:#fff;border-radius:10px;box-shadow:0 1px 4px rgba(0,0,0,.12);padding:14px 16px}
  .stat .l{color:#888;font-size:11px;letter-spacing:.04em}
  .stat .v{font-size:clamp(16px,4.8vw,20px);font-weight:bold;margin-top:4px;color:${WARNA};overflow-wrap:anywhere}
  .stat .s{font-size:11px;color:#888;margin-top:2px}
  .row{display:grid;grid-template-columns:26px 1fr 54px;gap:8px;align-items:center;margin-bottom:10px}
  .rank{color:#888;font-size:12px;text-align:center}
  .lab{font-size:12px;margin-bottom:3px;overflow-wrap:anywhere}
  .track{background:#eef1f0;border-radius:4px;height:14px;overflow:hidden}
  .fill{background:${WARNA};height:100%;border-radius:4px}
  .val{text-align:right;font-weight:bold}
  .kosong{color:#888;padding:8px 0}
  .tabel{overflow-x:auto}
  table{width:100%;border-collapse:collapse;min-width:560px}
  th{position: sticky; top:0; z-index:5; background:${WARNA};color:#fff;padding:8px 10px;text-align:left;font-size:12px}
  td{padding:8px 10px;border-bottom:1px solid #eee}
  tr:nth-child(even) td{background:#f6f8f7}
  .c{text-align:center}.r{text-align:right}
  th.c{text-align:center}th.r{text-align:right}
  .warn{background:#fff7e0;border-left:4px solid #e0a800;padding:10px 12px;margin-top:8px;font-size:12px;border-radius:4px}
  @media (max-width:759px){.stat{flex-basis:calc(33.333% - 9px)}}
  @media (max-width:479px){.stat{flex-basis:calc(50% - 7px);padding:12px 14px}}
  @media (max-width:599px){
    .head{flex-direction:column;align-items:flex-start;gap:10px;padding:16px 18px}
    .head .jdl{text-align:left;font-size:18px}
    .logo{width:100px;height:47px}
  }
  .orderan{display:flex;gap:14px;align-items:flex-start}
  .orderan .table{flex:1 1 0;max-height:90vh;min-width:0;overflow-x:auto}
  .pending{flex:0 0 210px;width:210px}
  .plabel{color:#888;font-size:11px;letter-spacing:.04em;margin-bottom:8px}
  .plist{display:flex;flex-direction:column;gap:8px}
  .pcard{user-select:none;background:#f6f8f7;border-left:4px solid ${WARNA};border-radius:8px;padding:9px 12px;display:flex; flex-direction:column;justify-content:space-between;align-items:center;gap:10px}
  .pcard .pn{font-size:12px;font-weight:bold;overflow-wrap:anywhere;min-width:0}
  .pcard .pq{font-size:50px;font-weight:bold;color:${WARNA};white-space:nowrap;text-align:center}
  .pcard .pq small{display:block;font-size:10px;font-weight:normal;color:#888;letter-spacing:.04em}
  .pkosong{color:#888;font-size:12px;padding:4px 0}
  @media (max-width:759px){
    .orderan{flex-direction:column;align-items:stretch}
    .orderan .table{min-height:400px; overflow-y:auto}
    .pending{flex:none;width:100%}
    .plist{flex-direction:row;flex-wrap:wrap}
    .pcard{flex-direction:row;flex:1 1 calc(50% - 4px);min-width:140px}
    .pcard .pq{font-size:20px; text-align:right}
  }
</style></head><body>
<div class="wrap">
  <div class="head">
    <div>${LOGO_SVG}</div>
    <div class="jdl">Dashboard Penjualan<small>${fmtTgl(dari)} &ndash; ${fmtTgl(sampai)}</small></div>
  </div>
  <div class="card">
    <form class="filter" id="frm" method="get" action="${esc(urlDasar)}" target="_top">
      <input type="hidden" name="dash" value="1">
      <input type="hidden" name="exp" value="${esc(String(exp))}">
      <input type="hidden" name="k" value="${esc(p.k)}">
      <div><label>DARI TANGGAL</label><input type="date" id="in-dari" name="dari" value="${esc(dari)}"></div>
      <div><label>SAMPAI TANGGAL</label><input type="date" id="in-sampai" name="sampai" value="${esc(sampai)}"></div>
      <button class="btn" type="submit">Terapkan</button>
    </form>
    <div class="cepat">
      <a href="${lnkHariIni}" target="_top">Hari ini</a>
      <a href="${lnk7}" target="_top">7 hari terakhir</a>
      <a href="${lnkBulanIni}" target="_top">Bulan ini</a>
      <a href="${lnkBulanLalu}" target="_top">Bulan lalu</a>
      <a href="${lnkSemua}" target="_top">Semua</a>
    </div>
  </div>
  <div class="cards">
    <div class="stat"><div class="l">JUMLAH ORDER</div><div class="v">${fmtNum(d.jumlahOrder)}</div></div>
    <div class="stat"><div class="l">TOTAL QTY</div><div class="v">${fmtNum(d.totalQty)}</div></div>
    <div class="stat"><div class="l">TOTAL VOLUME</div><div class="v">${fmtVol(d.totalMl)}</div><div class="s">&Sigma; volume &times; qty</div></div>
    <div class="stat"><div class="l">OMZET</div><div class="v">${rupiah(d.omzet)}</div></div>
    <div class="stat"><div class="l">ESTIMASI LABA</div><div class="v">${rupiahTanda(d.laba)}</div><div class="s">${margin === null ? 'HPP belum diisi' : 'Margin ' + String(margin).replace('.', ',') + '%'}</div></div>
  </div>
  <div class="card">
    <h2>ITEM TERLARIS</h2>
${chart}
  </div>
  <div class="card">
    <h2>RINCIAN PER ITEM</h2>
    <div class="tabel"><table>
      <tr><th class="c">#</th><th>Item</th><th class="r">Qty</th><th class="r">Volume/item</th><th class="r">Total volume</th><th class="r">Omzet</th><th class="r">Est. laba</th></tr>
${baris || '<tr><td colspan="7" class="kosong">Tidak ada data.</td></tr>'}
    </table></div>
${peringatan.map(t => '<div class="warn">' + esc(t) + '</div>').join('')}
  </div>
  <div class="card">
    <h2>DAFTAR ORDERAN</h2>
    <div class="orderan">
      <div class="pending">
        <div class="plabel">BELUM TERCEKLIS</div>
        <div class="plist" id="pend-list"></div>
      </div>
    <div class="table">
      <table>
        <thead style="background: #f1f1f1;">
          <tr>
            <th class="c">Status</th>
            <th class="c">ID</th>
            <th class="c">Waktu Order</th>
            <th class="c">Customer</th>
            <th class="c">Item</th>
            <th class="c">Qty</th>
            <th class="c">Notes</th>
          </tr>
        </thead>
        <tbody>
${barisOrder.length ? barisOrder : '<tr><td colspan="7" style="text-align: center; padding: 10px;">Tidak ada order</td></tr>'}
        </tbody>
      </table>
    </div>
    </div>
  </div>
</div>
<script>
(function () {
  var body = document.querySelector('.orderan tbody');
  var list = document.getElementById('pend-list');
  if (!body || !list) return;

  var tampilVol = {}; // nama item -> true kalau sedang menampilkan volume

  function parseMl(nama) {
    var m = String(nama).match(/([0-9]+(?:[.,][0-9]+)?)[ ]*(ml|l|lt|liter)(?![a-z])/i);
    if (!m) return null;
    var n = parseFloat(m[1].replace(',', '.'));
    return /^(l|lt|liter)$/i.test(m[2]) ? n * 1000 : n;
  }

  function fmtVolume(ml) {
    if (ml >= 1000) return { n: String(Math.round(ml / 10) / 100).replace('.', ','), u: 'LITER' };
    return { n: String(Math.round(ml)), u: 'ML' };
  }

  function hitung() {
    var peta = {};
    var rows = body.querySelectorAll('tr');
    for (var i = 0; i < rows.length; i++) {
      var cb = rows[i].querySelector('input[type="checkbox"]');
      if (!cb || cb.checked) continue;
      var td = rows[i].querySelectorAll('td');
      if (td.length < 6) continue;
      var nama = td[4].textContent.split(' ').filter(String).join(' ').toUpperCase();
      var qty = Number(td[5].textContent) || 0;
      if (!nama || !(qty > 0)) continue;
      if (!peta[nama]) peta[nama] = { nama: nama, qty: 0 };
      peta[nama].qty += qty;
    }

    var arr = Object.keys(peta).map(function (k) { return peta[k]; });
    arr.sort(function (x, y) { return y.qty - x.qty || x.nama.localeCompare(y.nama); });
    list.textContent = '';
    if (!arr.length) {
      var kosong = document.createElement('div');
      kosong.className = 'pkosong';
      kosong.textContent = body.querySelectorAll('input[type="checkbox"]').length ? 'Semua order sudah terceklis' : 'Tidak ada order';
      list.appendChild(kosong);
      return;
    }
    arr.forEach(function (it) {
    var ml = parseMl(it.nama);
    var modeVol = ml !== null && tampilVol[it.nama];

    var c = document.createElement('div');
    c.className = 'pcard';
    var n = document.createElement('div');
    n.className = 'pn';
    n.textContent = it.nama;
    var q = document.createElement('div');
    q.className = 'pq';
    var s = document.createElement('small');

    if (modeVol) {
      var v = fmtVolume(ml * it.qty);
      q.textContent = v.n;
      s.textContent = v.u;
    } else {
      q.textContent = String(it.qty);
      s.textContent = 'QTY';
    }

    if (ml !== null) {
      c.style.cursor = 'pointer';
      c.title = 'Klik untuk ganti qty / volume';
      c.addEventListener('click', function () {
        tampilVol[it.nama] = !tampilVol[it.nama];
        hitung();
      });
    }

    q.appendChild(s);
    c.appendChild(n);
    c.appendChild(q);
    list.appendChild(c);
  });
  }
  body.addEventListener('change', function (e) {
    if (e.target && e.target.type === 'checkbox') hitung();
  });
  hitung();
})();
</script>
<script>
(function () {
  var tgl = ${JSON.stringify(tanggalList)};
  if (tgl.length < 2) return;
  var dari = ${JSON.stringify(dari)}, sampai = ${JSON.stringify(sampai)};
  var $ = function (id) { return document.getElementById(id); };
  var a = $('sl-a'), b = $('sl-b'), lb1 = $('sl-dari'), lb2 = $('sl-sampai'), rg = $('sl-range'),
      f1 = $('in-dari'), f2 = $('in-sampai'), frm = $('frm');
  var max = tgl.length - 1;
  function fmt(s) { var p = s.split('-'); return p[2] + '/' + p[1] + '/' + p[0]; }
  function garis() {
    var pa = a.value / max  100, pb = b.value / max  100;
    rg.style.left = 'calc(' + pa + '% + ' + (12 - 24 * pa / 100) + 'px)';
    rg.style.right = 'calc(' + (100 - pb) + '% + ' + (12 - 24 * (100 - pb) / 100) + 'px)';
    if (+a.value === +b.value) {
      var kanan = +a.value > max / 2;
      a.style.zIndex = kanan ? 3 : 1;
      b.style.zIndex = kanan ? 1 : 3;
    } else { a.style.zIndex = 2; b.style.zIndex = 2; }
  }
  function geser(sumber) {
    var va = +a.value, vb = +b.value;
    if (va > vb) {
      if (sumber === a) { a.value = vb; va = vb; } else { b.value = va; vb = va; }
    }
    f1.value = tgl[va]; f2.value = tgl[vb];
    lb1.textContent = fmt(tgl[va]); lb2.textContent = fmt(tgl[vb]);
    garis();
  }
  function terapkan() { if (frm.requestSubmit) frm.requestSubmit(); else frm.submit(); }
  a.max = max; b.max = max;
$('sl-min').textContent = fmt(tgl[0]);
$('sl-max').textContent = fmt(tgl[max]);
  // posisi awal: tanggal data terdekat di dalam rentang yang sedang dipakai
  var ia = max, ib = 0, i;
  for (i = 0; i <= max; i++) { if (tgl[i] >= dari) { ia = i; break; } }
  for (i = max; i >= 0; i--) { if (tgl[i] <= sampai) { ib = i; break; } }
  if (ia > ib) ia = ib;
  a.value = ia; b.value = ib;
  lb1.textContent = fmt(dari === '2000-01-01' ? tgl[0] : dari);
  lb2.textContent = fmt(sampai);
  garis();
  a.addEventListener('input', function () { geser(a); });
  b.addEventListener('input', function () { geser(b); });
  a.addEventListener('change', terapkan);
  b.addEventListener('change', terapkan);
})();
</script>
</body></html>`;
}
