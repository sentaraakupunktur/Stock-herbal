/**
 * STOK HERBAL — Sinkron Google Sheet
 * 1. Ganti KUNCI di bawah dengan kata sandi buatan sendiri (sama dengan yang diisi di aplikasi).
 * 2. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 3. Salin URL Web App ke aplikasi (menu Lainnya > Simpan ke Google Sheet).
 *
 * Sheet "Produk" dan "Transaksi" bisa dibaca & dicetak. Harga, nama, kategori di sheet Produk
 * boleh diedit langsung; perubahan ikut masuk ke aplikasi saat sinkron berikutnya.
 * Kolom Stok dihitung otomatis dari transaksi (jangan diedit di sheet).
 * Menghapus produk/transaksi lakukan dari aplikasi, bukan menghapus baris di sheet.
 */
var KUNCI = 'ganti-kunci-ini';

var P_HEAD = ['ID','Nama','Kategori','Satuan','Harga modal','Harga jual','Stok','Stok min','Pemasok','Catatan','Nonaktif','Diubah (kode)'];
var T_HEAD = ['ID','Waktu','Jenis','Terapis','Produk','Jumlah','Harga','Modal','Total','Untung','Biaya pakai','Catatan','ID produk','Dari (koreksi)','Waktu (kode)','Diubah (kode)'];
var JENIS = {out:'Jual', use:'Pakai', in:'Masuk', adj:'Koreksi'};
var KODE = {Jual:'out', Pakai:'use', Masuk:'in', Koreksi:'adj'};

function doGet() { return out_({ok:true, app:'stok-herbal'}); }

function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ok:false, err:'Data tidak valid'}); }
  if (body.kunci !== KUNCI) return out_({ok:false, err:'Kunci salah'});
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var m = mergeData(read_(), body.data || {});
    write_(m);
    return out_({ok:true, data:m, at:Date.now()});
  } catch (err) {
    return out_({ok:false, err:String(err)});
  } finally { lock.releaseLock(); }
}

/** Mencatat waktu ubah saat sheet diedit manual, supaya perubahan ikut ke aplikasi. */
function onEdit(e) {
  var s = e.range.getSheet(), col = {Produk:12, Transaksi:16}[s.getName()];
  if (!col || e.range.getRow() < 2) return;
  var n = e.range.getNumRows(), v = [];
  for (var i = 0; i < n; i++) v.push([Date.now()]);
  s.getRange(e.range.getRow(), col, n, 1).setValues(v);
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function rows_(ss, name) {
  var s = ss.getSheetByName(name);
  if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, s.getLastColumn()).getValues();
}

function read_() {
  var ss = SpreadsheetApp.getActive();
  var N = function (x) { return Number(x) || 0; }, S = function (x) { return x == null ? '' : String(x); };
  var items = rows_(ss, 'Produk').filter(function (r) { return r[0]; }).map(function (r) {
    return {id:S(r[0]), nama:S(r[1]), kat:S(r[2]), sat:S(r[3]), modal:N(r[4]), jual:N(r[5]), stok:N(r[6]), min:N(r[7]),
      sup:S(r[8]), ket:S(r[9]), off:(r[10] === true || String(r[10]).toLowerCase() === 'ya'), u:N(r[11])};
  });
  var tx = rows_(ss, 'Transaksi').filter(function (r) { return r[0]; }).map(function (r) {
    return {id:S(r[0]), t:N(r[14]) || new Date(r[1]).getTime(), tipe:KODE[r[2]] || 'out', terapis:S(r[3]), nama:S(r[4]),
      qty:N(r[5]), harga:N(r[6]), modal:N(r[7]), ket:S(r[11]), itemId:S(r[12]), from:N(r[13]), u:N(r[15])};
  });
  var del = {};
  rows_(ss, '_hapus').forEach(function (r) { if (r[0]) del[S(r[0])] = N(r[1]); });
  var set = null, s = ss.getSheetByName('_setelan');
  if (s) { try { set = JSON.parse(s.getRange(1, 1).getValue()); } catch (err) {} }
  return {items:items, tx:tx, set:set, del:del};
}

function write_(m) {
  var ss = SpreadsheetApp.getActive();
  var P = m.items.slice().sort(function (a, b) { return String(a.nama).localeCompare(String(b.nama)); }).map(function (i) {
    return [i.id, i.nama, i.kat || '', i.sat || '', i.modal || 0, i.jual || 0, i.stok || 0, i.min || 0, i.sup || '', i.ket || '', i.off ? 'ya' : '', i.u || 0];
  });
  put_(ss, 'Produk', P_HEAD, P, function (s, n) {
    s.getRange(2, 5, n, 2).setNumberFormat('"Rp"#,##0');
  });
  var T = m.tx.map(function (t) {
    return [t.id, new Date(t.t), JENIS[t.tipe] || t.tipe, t.terapis || '', t.nama, t.qty, t.harga || 0, t.modal || 0,
      (t.tipe === 'out' || t.tipe === 'in') ? t.qty * t.harga : '', t.tipe === 'out' ? t.qty * (t.harga - t.modal) : '',
      t.tipe === 'use' ? t.qty * t.modal : '', t.ket || '', t.itemId, t.from || 0, t.t, t.u || 0];
  });
  put_(ss, 'Transaksi', T_HEAD, T, function (s, n) {
    s.getRange(2, 2, n, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    s.getRange(2, 7, n, 5).setNumberFormat('"Rp"#,##0');
  });
  put_(ss, '_hapus', ['ID', 'Waktu'], Object.keys(m.del).map(function (k) { return [k, m.del[k]]; }));
  var st = ss.getSheetByName('_setelan') || ss.insertSheet('_setelan');
  st.getRange(1, 1).setValue(JSON.stringify(m.set || {}));
}

function put_(ss, name, head, rows, fmt) {
  var s = ss.getSheetByName(name) || ss.insertSheet(name);
  s.clearContents();
  s.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  s.setFrozenRows(1);
  if (rows.length) {
    s.getRange(2, 1, rows.length, head.length).setValues(rows);
    if (fmt) fmt(s, rows.length);
  }
}

/* ===== penggabungan data (sama persis dengan di aplikasi) ===== */
function mergeData(a,b){
  a=JSON.parse(JSON.stringify(a||{}));b=JSON.parse(JSON.stringify(b||{}));
  var del=Object.assign({},a.del||{});
  Object.keys(b.del||{}).forEach(function(k){if(!(del[k]>=b.del[k]))del[k]=b.del[k]});
  function m(x,y){var M={};(x||[]).concat(y||[]).forEach(function(r){if(!r||!r.id)return;var o=M[r.id];if(!o||(r.u||0)>(o.u||0))M[r.id]=r});
    return Object.keys(M).map(function(k){return M[k]}).filter(function(r){return !(del[r.id]>=(r.u||0))})}
  var items=m(a.items,b.items),tx=m(a.tx,b.tx).sort(function(p,q){return p.t-q.t});
  var g={};items.forEach(function(i){var k=String(i.nama||'').trim().toLowerCase();(g[k]=g[k]||[]).push(i)});
  var remap={};
  Object.keys(g).forEach(function(k){var L=g[k];if(L.length<2)return;
    L.sort(function(p,q){return p.id<q.id?-1:1});
    var keep=L[0],newest=L.slice().sort(function(p,q){return (q.u||0)-(p.u||0)})[0];
    Object.keys(newest).forEach(function(f){if(f!=='id')keep[f]=newest[f]});
    L.slice(1).forEach(function(x){remap[x.id]=keep.id;del[x.id]=Math.max(del[x.id]||0,x.u||0)})});
  tx.forEach(function(t){if(remap[t.itemId])t.itemId=remap[t.itemId]});
  items=items.filter(function(i){return !remap[i.id]});
  var eff=function(t){return t.tipe==='in'?t.qty:t.tipe==='adj'?(t.qty-(t.from||0)):-t.qty};
  var sum={};tx.forEach(function(t){sum[t.itemId]=(sum[t.itemId]||0)+(+eff(t)||0)});
  items.forEach(function(i){i.stok=Math.round((sum[i.id]||0)*1000)/1000});
  var sa=a.set||null,sb=b.set||null,set=(sb&&(!sa||(sb.u||0)>(sa.u||0)))?sb:sa;
  return {items:items,tx:tx,set:set,del:del};
}
