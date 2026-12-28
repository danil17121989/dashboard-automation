// Backend antrean dashboard client — Google Apps Script (gratis, tanpa kartu).
// Upload langsung: client pilih foto/video di dashboard (https), file dikirim
// per potongan (chunk base64) ke sini, disimpan ke Drive pemilik script di
// folder "Antrean Client Automation/<nama produk> [<id>]", lalu 1 baris
// antrean ditulis ke Sheet dengan link folder job itu. Watcher membaca
// antrean seperti biasa. Payload lama (link folder Drive client) tetap
// diterima untuk masa transisi.
//
// Deploy: Extensions > Apps Script dari Google Sheet antrean, paste file ini,
// Deploy > Manage deployments > Edit > Version: New version (URL /exec tetap).
// Izin Drive baru akan diminta sekali saat authorize.
//
// Ganti TOKEN di bawah dengan kata sandi acak panjang buatan sendiri.
// Token hanya untuk membaca antrean (doGet), client tidak pernah melihatnya
// karena dashboard hanya POST. Jangan bagikan URL+token ke client.
var TOKEN = "GANTI_DENGAN_TOKEN_RAHASIA_PANJANG";
var SHEET_NAME = "Antrean";
var ROOT_FOLDER = "Antrean Client Automation";
var HEADERS = ["id","waktu_masuk","nama_produk","deskripsi_detail","link_toko",
  "link_folder_drive","jenis_konten","platform","request_khusus","status","ringkasan",
  "harapan_video","link_hasil","catatan_status","update_terakhir","job_asal",
  "mode_edit","prompt_manual","preview_files","client_id","link_contoh_style",
  "connect_platform","connect_status","connect_diminta_pada","connect_update","connect_map",
  "paket","trial_mode","trial_ke","workflow_status","produksi_dimulai_pada","revisi_ke",
  "prompt_draft","chatgpt_review","prompt_final","validator_status","qc_status","pilihan_edit","estimasi_proses"];
var CONNECT_PLATFORM_VALID = ["TikTok","Threads"];
var CONNECT_STATUS_VALID = ["Connect diminta","Sesi disiapkan",
  "Menunggu login client","Terconnect","Sesi terputus"];
var MODE_EDIT_VALID = ["Auto Edit","Manual Edit"]; var PILIHAN_EDIT_ESTIMASI = {"Edit Foto":"5 menit","Video 30 detik":"10–15 menit","Video 60 detik":"20–30 menit"};
var STATUS_VALID = ["Menunggu Diproses","Dalam Produksi","Review","Selesai",
  "Sudah Publish","Ada Kendala"];
var MAX_FILES = 20;
var MAX_FILE_BYTES = 50 * 1024 * 1024;   // per file
var MAX_TOTAL_BYTES = 100 * 1024 * 1024; // per produk
var MAX_CHUNK_B64 = 6 * 1024 * 1024;     // per potongan terkirim
var MAX_PREVIEW_FILES = 20;
var MAX_PREVIEW_BYTES = 30 * 1024 * 1024; // per file preview hasil
var PREVIEW_PART_BYTES = 2 * 1024 * 1024; // per potongan unduh preview
// Trial: link dashboard hanya bisa 5x generate per client. Yang dihitung
// job generate (job_asal kosong); revisi TIDAK mengurangi kuota. Setelah
// 5, submit baru ditolak server (link nonaktif untuk generate baru).
var TRIAL_LIMIT = 3; var TRIAL_RESET_PADA = "2026-12-28T20:06:53+07:00";
var PAKET_VALID = ["Edit Only","Full Generate"];
var PESAN_LIMIT = "Generate limit habis: trial 3x edit sudah terpakai semua, link ini nonaktif untuk generate baru. Hasil dan revisi job sebelumnya tetap bisa dilihat. Lanjut berlangganan untuk generate lagi ya.";

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  // Sheet lama: tambahkan header kolom baru di ujung baris 1.
  if (sh.getLastColumn() < HEADERS.length) {
    sh.getRange(1, sh.getLastColumn() + 1, 1,
      HEADERS.length - sh.getLastColumn())
      .setValues([HEADERS.slice(sh.getLastColumn())]);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function bersih_(s, maks) {
  return String(s || "").replace(/[\\\/:*?"<>|]/g, "-").trim().slice(0, maks || 80) || "produk";
}

function rootFolder_() {
  var it = DriveApp.getFoldersByName(ROOT_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(ROOT_FOLDER);
}

// Folder job dicari dari penanda [id] di namanya supaya chunk + finish
// selalu mendarat di folder yang sama walau nama produk berubah.
function jobFolder_(id, nama, buat) {
  var root = rootFolder_();
  var tanda = "[" + id + "]";
  var it = root.getFolders();
  while (it.hasNext()) {
    var f = it.next();
    if (f.getName().indexOf(tanda) !== -1) return f;
  }
  return buat ? root.createFolder(bersih_(nama) + " " + tanda) : null;
}

function subFolder_(parent, nama, buat) {
  var it = parent.getFoldersByName(nama);
  if (it.hasNext()) return it.next();
  return buat ? parent.createFolder(nama) : null;
}

function idValid_(id) { return /^[\w-]{6,64}$/.test(String(id || "")); }
function mimeValid_(m) { return /^(image|video)\//.test(String(m || "")); }

// Terima 1 potongan file. Idempoten: potongan sama dikirim ulang = ditimpa.
function terimaChunk_(d) {
  if (!idValid_(d.jobId) || !mimeValid_(d.mime)) return json_({ ok: false, error: "chunk tidak valid" });
  var fi = Number(d.fileIndex), ci = Number(d.chunkIndex), total = Number(d.totalChunks);
  if (!(fi >= 0 && fi < MAX_FILES && ci >= 0 && total >= 1 && ci < total && total <= 40)) {
    return json_({ ok: false, error: "indeks chunk tidak valid" });
  }
  var data = String(d.data || "");
  if (!data || data.length > MAX_CHUNK_B64) return json_({ ok: false, error: "ukuran chunk tidak valid" });
  if (!idValid_(d.clientId)) return json_({ ok: false, error: "client tidak valid" });
  var shChunk = sheet_();
  if (!sudahAda_(shChunk, String(d.jobId)) &&
      hitungSemuaJob_(shChunk, String(d.clientId)) >= trialLimitEfektif_(shChunk, String(d.clientId)))
    return json_({ ok: false, error: PESAN_LIMIT, trial: trialInfo_(shChunk, String(d.clientId)) });
  var bytes = Utilities.base64Decode(data);
  var job = jobFolder_(String(d.jobId), d.nama, true);
  var parts = subFolder_(job, "_parts", true);
  var namaPart = "f" + fi + "_c" + ci + ".part";
  var lama = parts.getFilesByName(namaPart);
  while (lama.hasNext()) lama.next().setTrashed(true);
  parts.createFile(Utilities.newBlob(bytes, "application/octet-stream", namaPart));
  return json_({ ok: true, fileIndex: fi, chunkIndex: ci });
}

// Gabung potongan jadi file utuh di folder job, buang potongannya.
function gabungFile_(job, parts, meta, fi, dest) {
  var semua = [];
  for (var ci = 0; ci < meta.chunks; ci++) {
    var it = parts.getFilesByName("f" + fi + "_c" + ci + ".part");
    if (!it.hasNext()) throw new Error("potongan hilang: " + meta.name + " bagian " + (ci + 1));
    var b = it.next().getBlob().getBytes();
    for (var s = 0; s < b.length; s += 100000) {
      Array.prototype.push.apply(semua, b.slice(s, s + 100000));
    }
  }
  if (meta.size && semua.length !== Number(meta.size)) {
    throw new Error("ukuran file tidak cocok: " + meta.name);
  }
  var namaFile = bersih_(meta.name, 120);
  var tujuan = dest || job;
  var lama = tujuan.getFilesByName(namaFile);
  while (lama.hasNext()) lama.next().setTrashed(true);
  var fileBaru = tujuan.createFile(Utilities.newBlob(semua, meta.mime, namaFile));
  return { name: namaFile, id: fileBaru.getId(), mime: meta.mime,
           size: semua.length };
}

function sudahAda_(sh, id) {
  if (sh.getLastRow() <= 1) return false;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String);
  return ids.indexOf(id) !== -1;
}

// Hitung generate terpakai client ini: baris client_id sama, bukan revisi.
function hitungGenerate_(sh, clientId) {
  if (sh.getLastRow() <= 1) return 0;
  var rows = sh.getDataRange().getValues();
  var kolClient = HEADERS.indexOf("client_id"), kolAsal = HEADERS.indexOf("job_asal");
  var kolPaket = HEADERS.indexOf("paket"), kolMulai = HEADERS.indexOf("produksi_dimulai_pada");
  var n = 0;
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][kolClient] || "") !== String(clientId) || String(rows[i][kolAsal] || "")) continue;
    if ((!String(rows[i][kolPaket] || "") || String(rows[i][kolMulai] || "")) && new Date(rows[i][HEADERS.indexOf("waktu_masuk")]) >= new Date(TRIAL_RESET_PADA)) n++;
  }
  return n;
}
function hitungSemuaJob_(sh, clientId) {
  if (sh.getLastRow() <= 1) return 0;
  var rows = sh.getDataRange().getValues();
  var kolClient = HEADERS.indexOf("client_id"), kolAsal = HEADERS.indexOf("job_asal"), n = 0;
  for (var i = 1; i < rows.length; i++)
    if (String(rows[i][kolClient] || "") === String(clientId) && !String(rows[i][kolAsal] || "") && new Date(rows[i][HEADERS.indexOf("waktu_masuk")]) >= new Date(TRIAL_RESET_PADA)) n++;
  return n;
}
function trialLimitEfektif_(sh, clientId) {
  // Grandfather: client lama yang sudah memakai >3 tetap boleh sampai 5.
  return hitungSemuaJob_(sh, clientId) > TRIAL_LIMIT ? 5 : TRIAL_LIMIT;
}
function trialInfo_(sh, clientId) {
  var terpakai = hitungGenerate_(sh, clientId);
  var limit = trialLimitEfektif_(sh, clientId);
  return { limit: limit, terpakai: terpakai,
           sisa: Math.max(0, limit - hitungSemuaJob_(sh, clientId)),
           aktif: hitungSemuaJob_(sh, clientId) < limit };
}

// Selesai upload (atau kiriman lama link Drive): tulis baris antrean.
function terimaFinish_(d) {
  var lock = null;
  try {
    var id = String(d.id || d.jobId || Utilities.getUuid());
    if (!d.nama) return json_({ ok: false, error: "nama kosong" });
    if (!idValid_(d.clientId)) return json_({ ok: false, error: "client tidak valid" });
    var sh = sheet_();
    if (!sudahAda_(sh, id) &&
        hitungSemuaJob_(sh, String(d.clientId)) >= trialLimitEfektif_(sh, String(d.clientId)))
      return json_({ ok: false, error: PESAN_LIMIT, trial: trialInfo_(sh, String(d.clientId)) });
    var folderUrl = String(d.driveLink || "");
    var daftarFile = [];
    if (Array.isArray(d.files) && d.files.length) {
      if (d.files.length > MAX_FILES) return json_({ ok: false, error: "file kebanyakan" });
      var totalBytes = 0;
      for (var i = 0; i < d.files.length; i++) {
        var m = d.files[i];
        if (!mimeValid_(m.mime) || !(Number(m.size) > 0) || Number(m.size) > MAX_FILE_BYTES ||
            !(Number(m.chunks) >= 1 && Number(m.chunks) <= 40)) {
          return json_({ ok: false, error: "file tidak valid: " + (m.name || i) });
        }
        totalBytes += Number(m.size);
      }
      if (totalBytes > MAX_TOTAL_BYTES) return json_({ ok: false, error: "total file terlalu besar" });
      var job = jobFolder_(id, d.nama, false);
      if (!job) return json_({ ok: false, error: "upload belum sampai" });
      var parts = subFolder_(job, "_parts", false);
      if (parts) {
        for (var j = 0; j < d.files.length; j++) {
          daftarFile.push(gabungFile_(job, parts, d.files[j], j).name);
        }
        parts.setTrashed(true);
      } else {
        // Finish terkirim ulang setelah gabung berhasil: file sudah utuh.
        var ada = job.getFiles();
        while (ada.hasNext()) daftarFile.push(ada.next().getName());
        if (!daftarFile.length) return json_({ ok: false, error: "file tidak ditemukan" });
      }
      folderUrl = job.getUrl();
    } else if (!/^https:\/\/drive\.google\.com\//.test(folderUrl)) {
      return json_({ ok: false, error: "data tidak lengkap" });
    }
    if (sudahAda_(sh, id)) return json_({ ok: true, id: id, duplikat: true, folderUrl: folderUrl });
    var ringkasan = String(d.ringkasan || "");
    if (daftarFile.length) ringkasan += "\nBahan terupload: " + daftarFile.join(", ") +
      "\nFolder bahan: " + folderUrl;
    var paket = PAKET_VALID.indexOf(d.paket) !== -1 ? d.paket : "Edit Only";
    var modeEdit = MODE_EDIT_VALID.indexOf(d.modeEdit) !== -1 ? d.modeEdit : "Auto Edit";
    var promptManual = modeEdit === "Manual Edit"
      ? String(d.promptManual || "").trim().slice(0, 3000) : "";
    if (modeEdit === "Manual Edit" && !promptManual)
      return json_({ ok: false, error: "prompt manual kosong" });
    var jenisKonten = String(d.jenis || "").trim();
    if (!jenisKonten) return json_({ ok: false, error: "jenis konten wajib dipilih" }); var pilihanEdit = String(d.pilihanEdit || d.pilihan_edit || "").trim(); var estimasiProses = PILIHAN_EDIT_ESTIMASI[pilihanEdit] || ""; if (!estimasiProses) return json_({ ok: false, error: "pilihan edit wajib dipilih: Edit Foto (estimasi 5 menit), Video 30 detik (proses 10-15 menit), atau Video 60 detik (proses 20-30 menit)" }); if (ringkasan.indexOf("Pilihan edit:") === -1) ringkasan += String.fromCharCode(10) + "Pilihan edit: " + pilihanEdit + " (estimasi proses " + estimasiProses + ")";
    if (modeEdit === "Auto Edit" && jenisKonten.indexOf("Video AI") === 0 &&
        !String(d.harapanVideo || "").trim())
      return json_({ ok: false, error: "harapan video wajib diisi" });
    var linkContoh = String(d.linkContoh || "").trim().slice(0, 500);
    if (linkContoh &&
        !/^https:\/\/(www\.|m\.|vm\.|vt\.)?(instagram\.com|tiktok\.com)\//i.test(linkContoh))
      return json_({ ok: false, error: "link contoh editing harus Instagram atau TikTok" });
    lock = LockService.getScriptLock(); lock.waitLock(30000);
    if (sudahAda_(sh, id)) return json_({ ok: true, id: id, duplikat: true, folderUrl: folderUrl });
    if (hitungSemuaJob_(sh, String(d.clientId)) >= trialLimitEfektif_(sh, String(d.clientId))) return json_({ ok: false, error: PESAN_LIMIT, trial: trialInfo_(sh, String(d.clientId)) });
    sh.appendRow([id, new Date(), d.nama, d.deskripsi || "", d.link || "",
      folderUrl, jenisKonten, (d.platforms || []).join(", "),
      d.request || "", "Menunggu Diproses", ringkasan,
      String(d.harapanVideo || "").slice(0, 2000), "", "", new Date(), "",
      modeEdit, promptManual, "", String(d.clientId), linkContoh,
      "", "", "", "", "", paket, paket, hitungSemuaJob_(sh, String(d.clientId)) + 1,
      "Menunggu produksi", "", 0, "", "", "", "", "", pilihanEdit, estimasiProses]);
    return json_({ ok: true, id: id, folderUrl: folderUrl, files: daftarFile,
                   trial: trialInfo_(sh, String(d.clientId)) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// Watcher/pipeline update status job (butuh token, client tidak tahu).
function terimaStatusUpdate_(d) {
  if (d.token !== TOKEN) return json_({ ok: false, error: "token salah" });
  if (!idValid_(d.id)) return json_({ ok: false, error: "id tidak valid" });
  if (STATUS_VALID.indexOf(d.status) === -1)
    return json_({ ok: false, error: "status tidak valid" });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheet_();
    var ids = sh.getLastRow() > 1
      ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String) : [];
    var i = ids.indexOf(String(d.id));
    if (i === -1) return json_({ ok: false, error: "job tidak ditemukan" });
    var row = i + 2;
    sh.getRange(row, HEADERS.indexOf("status") + 1).setValue(d.status);
    if (d.linkHasil !== undefined)
      sh.getRange(row, HEADERS.indexOf("link_hasil") + 1)
        .setValue(String(d.linkHasil || "").slice(0, 500));
    if (d.catatan !== undefined)
      sh.getRange(row, HEADERS.indexOf("catatan_status") + 1)
        .setValue(String(d.catatan || "").slice(0, 1000));
    sh.getRange(row, HEADERS.indexOf("update_terakhir") + 1).setValue(new Date());
    return json_({ ok: true, id: d.id, status: d.status });
  } finally {
    lock.releaseLock();
  }
}

function cariBaris_(sh, id) {
  var rows = sh.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++)
    if (String(rows[i][0]) === String(id)) return { row: i + 1, values: rows[i], rows: rows };
  return null;
}

// Client minta revisi: job revisi baru terhubung job asal, masuk antrean.
// Bahan/platform/jenis disalin dari job asal, komentar revisi jadi request.
function terimaRevisi_(d) {
  if (!idValid_(d.jobId) || !idValid_(d.id))
    return json_({ ok: false, error: "id tidak valid" });
  var komentar = String(d.komentar || "").trim().slice(0, 2000);
  if (!komentar) return json_({ ok: false, error: "komentar revisi kosong" });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheet_();
    var asal = cariBaris_(sh, d.jobId);
    if (!asal) return json_({ ok: false, error: "job asal tidak ditemukan" });
    if (sudahAda_(sh, String(d.id)))
      return json_({ ok: true, id: d.id, duplikat: true });
    var jumlahRevisi = asal.rows.filter(function (r) {
      return String(r[HEADERS.indexOf("job_asal")] || "") === String(d.jobId);
    }).length;
    if (jumlahRevisi >= 5)
      return json_({ ok: false, error: "revisi sudah 5 kali, hubungi tim ya" });
    var v = asal.values;
    function kol(n) { return v[HEADERS.indexOf(n)] || ""; }
    sh.appendRow([String(d.id), new Date(), kol("nama_produk"),
      kol("deskripsi_detail"), kol("link_toko"), kol("link_folder_drive"),
      kol("jenis_konten"), kol("platform"),
      "REVISI: " + komentar, "Menunggu Diproses",
      "Job revisi dari " + d.jobId + "\nKomentar revisi client: " + komentar +
        "\nHasil sebelumnya: " + kol("link_hasil"),
      kol("harapan_video"), "", "", new Date(), String(d.jobId),
      kol("mode_edit") || "Auto Edit", kol("prompt_manual"), "",
      kol("client_id"), kol("link_contoh_style"),
      kol("connect_platform"), kol("connect_status"),
      kol("connect_diminta_pada"), kol("connect_update"), kol("connect_map"),
      kol("paket"), kol("trial_mode"), kol("trial_ke"), "Revisi menunggu prompting",
      "", jumlahRevisi + 1, "", "", "", "", "", kol("pilihan_edit"), kol("estimasi_proses")]);
    // Job asal kembali Dalam Produksi supaya status client bergerak lagi.
    sh.getRange(asal.row, HEADERS.indexOf("status") + 1).setValue("Dalam Produksi");
    sh.getRange(asal.row, HEADERS.indexOf("catatan_status") + 1)
      .setValue("Revisi diminta, sedang kami kerjakan: " + komentar.slice(0, 300));
    sh.getRange(asal.row, HEADERS.indexOf("update_terakhir") + 1).setValue(new Date());
    return json_({ ok: true, id: d.id, jobAsal: d.jobId });
  } finally {
    lock.releaseLock();
  }
}

// Client memilih tidak revisi: hasil diterima, status Selesai.
function terimaHasil_(d) {
  if (!idValid_(d.jobId)) return json_({ ok: false, error: "id tidak valid" });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheet_();
    var asal = cariBaris_(sh, d.jobId);
    if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
    sh.getRange(asal.row, HEADERS.indexOf("status") + 1).setValue("Selesai");
    sh.getRange(asal.row, HEADERS.indexOf("catatan_status") + 1)
      .setValue("Hasil diterima client, tanpa revisi.");
    sh.getRange(asal.row, HEADERS.indexOf("update_terakhir") + 1).setValue(new Date());
    return json_({ ok: true, id: d.jobId, status: "Selesai" });
  } finally {
    lock.releaseLock();
  }
}

// ---------- connect TikTok/Threads tanpa password client ----------
// Tombol dashboard TIDAK membuka login di browser client (sesi itu tidak
// pindah ke tim). Tombol hanya mengirim request connect ke backend.
// Tim menyiapkan sesi browser, Danil meneruskan link sesi aman ke client,
// client login sendiri di sesi itu, lalu sesi tinggal di browser tim
// untuk publish + keep-alive 5 menit. Password/OTP tidak pernah masuk
// dashboard, backend, atau tim.
function connectInfo_(values) {
  function tgl(v) { return v instanceof Date ? v.toISOString() : (v || ""); }
  return {
    platform: values[HEADERS.indexOf("connect_platform")] || "",
    status: values[HEADERS.indexOf("connect_status")] || "",
    dimintaPada: tgl(values[HEADERS.indexOf("connect_diminta_pada")]),
    update: tgl(values[HEADERS.indexOf("connect_update")])
  };
}
function connectMap_(values){var map={};try{map=JSON.parse(values[HEADERS.indexOf("connect_map")]||"{}")||{};}catch(err){map={};}var legacy=connectInfo_(values);if(legacy.platform&&legacy.status&&!map[legacy.platform])map[legacy.platform]=legacy;return map;}
function simpanConnect_(sh,row,platform,status,diminta){var sekarang=new Date();var values=sh.getRange(row,1,1,HEADERS.length).getValues()[0];var map=connectMap_(values);var lama=map[platform]||{};map[platform]={platform:platform,status:status,dimintaPada:diminta?sekarang.toISOString():(lama.dimintaPada||sekarang.toISOString()),update:sekarang.toISOString()};sh.getRange(row,HEADERS.indexOf("connect_platform")+1).setValue(platform);sh.getRange(row,HEADERS.indexOf("connect_status")+1).setValue(status);if(diminta)sh.getRange(row,HEADERS.indexOf("connect_diminta_pada")+1).setValue(sekarang);sh.getRange(row,HEADERS.indexOf("connect_update")+1).setValue(sekarang);sh.getRange(row,HEADERS.indexOf("connect_map")+1).setValue(JSON.stringify(map));sh.getRange(row,HEADERS.indexOf("update_terakhir")+1).setValue(sekarang);return map;}
function terimaConnectRequest_(d) {
  if (!idValid_(d.jobId)) return json_({ ok: false, error: "id tidak valid" });
  if (CONNECT_PLATFORM_VALID.indexOf(d.platform) === -1)
    return json_({ ok: false, error: "platform connect tidak valid" });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheet_();
    var asal = cariBaris_(sh, d.jobId);
    if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
    var status = String(asal.values[HEADERS.indexOf("status")] || "");
    var catatan = String(asal.values[HEADERS.indexOf("catatan_status")] || "");
    if (catatan.indexOf("Hasil diterima") !== 0 &&
        status !== "Selesai" && status !== "Sudah Publish")
      return json_({ ok: false, error: "approve hasil dulu sebelum connect ya" });
    var mapReq=simpanConnect_(sh,asal.row,d.platform,"Connect diminta",true);return json_({ok:true,id:d.jobId,connect:mapReq[d.platform],connects:mapReq});
  } finally {
    lock.releaseLock();
  }
}
// Tim update tahap connect (butuh token): Sesi disiapkan ->
// Menunggu login client -> Terconnect / Sesi terputus.
function terimaConnectUpdate_(d) {
  if (d.token !== TOKEN) return json_({ ok: false, error: "token salah" });
  if (!idValid_(d.id)) return json_({ ok: false, error: "id tidak valid" });
  if (CONNECT_STATUS_VALID.indexOf(d.status) === -1)
    return json_({ ok: false, error: "status connect tidak valid" });
  if (d.platform && CONNECT_PLATFORM_VALID.indexOf(d.platform) === -1)
    return json_({ ok: false, error: "platform connect tidak valid" });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sh = sheet_();
    var asal = cariBaris_(sh, d.id);
    if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
    var plat=d.platform||asal.values[HEADERS.indexOf("connect_platform")]||"TikTok";var mapUpd=simpanConnect_(sh,asal.row,plat,d.status,false);return json_({ok:true,id:d.id,connect:mapUpd[plat],connects:mapUpd});
  } finally {
    lock.releaseLock();
  }
}

// ---------- preview draft native di dashboard (tanpa Drive) ----------
// File hasil disimpan privat di folder job subfolder "_hasil" (TIDAK
// anyone-with-link). Dashboard client hanya tahu job id miliknya; backend
// menyajikan byte file hasil per potongan base64 lewat endpoint yang sama,
// dashboard merakitnya jadi Blob lalu tampil sebagai <img>/<video> native.
// Client tidak pernah melihat link/ID Drive, folder antrean tidak terbuka,
// job lain tidak bisa diakses tanpa id acaknya. Job lama yang link_hasil-nya
// masih link file Drive tetap jalan: backend membaca file itu di sisi
// server dan menyajikannya dengan cara yang sama.
function previewManifest_(values) {
  var raw = values[HEADERS.indexOf("preview_files")] || "";
  if (raw) {
    try {
      var arr = JSON.parse(raw);
      if (Array.isArray(arr) && arr.length) return arr;
    } catch (err) { /* jatuh ke link lama di bawah */ }
  }
  var link = String(values[HEADERS.indexOf("link_hasil")] || "");
  var out = [], m, re = /drive\.google\.com\/(?:file\/d\/|open\?id=|uc\?(?:export=\w+&)?id=)([\w-]+)/g;
  while ((m = re.exec(link)) !== null) out.push({ id: m[1] });
  return out;
}

function resolvePreview_(values) {
  var out = [];
  previewManifest_(values).slice(0, MAX_PREVIEW_FILES).forEach(function (e) {
    try {
      var f = DriveApp.getFileById(String(e.id || ""));
      var mime = f.getMimeType() || e.mime || "";
      var size = f.getSize();
      if (!/^(image|video)\//.test(mime) || size > MAX_PREVIEW_BYTES) return;
      out.push({ id: f.getId(), name: e.name || f.getName(), mime: mime, size: size });
    } catch (err) { /* file hilang/tidak terakses: lewati */ }
  });
  return out;
}

function publicPreview_(values) {
  // Yang client lihat: hanya urutan + jenis file. Tanpa ID/link Drive.
  return resolvePreview_(values).map(function (p, i) {
    return { index: i, name: p.name, mime: p.mime, size: p.size,
             kind: p.mime.indexOf("video/") === 0 ? "video" : "image" };
  });
}

// Watcher upload file hasil (butuh token): potongan masuk _hasil_parts.
function terimaHasilChunk_(d) {
  if (d.token !== TOKEN) return json_({ ok: false, error: "token salah" });
  if (!idValid_(d.jobId) || !mimeValid_(d.mime))
    return json_({ ok: false, error: "chunk hasil tidak valid" });
  var sh = sheet_();
  var asal = cariBaris_(sh, d.jobId);
  if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
  var fi = Number(d.fileIndex), ci = Number(d.chunkIndex), total = Number(d.totalChunks);
  if (!(fi >= 0 && fi < MAX_PREVIEW_FILES && ci >= 0 && total >= 1 && ci < total && total <= 40))
    return json_({ ok: false, error: "indeks chunk hasil tidak valid" });
  var data = String(d.data || "");
  if (!data || data.length > MAX_CHUNK_B64)
    return json_({ ok: false, error: "ukuran chunk hasil tidak valid" });
  var job = jobFolder_(String(d.jobId),
    asal.values[HEADERS.indexOf("nama_produk")], true);
  var parts = subFolder_(job, "_hasil_parts", true);
  var namaPart = "f" + fi + "_c" + ci + ".part";
  var lama = parts.getFilesByName(namaPart);
  while (lama.hasNext()) lama.next().setTrashed(true);
  parts.createFile(Utilities.newBlob(
    Utilities.base64Decode(data), "application/octet-stream", namaPart));
  return json_({ ok: true, fileIndex: fi, chunkIndex: ci });
}

// Gabung file hasil ke _hasil (privat), tulis manifest + status Review.
function terimaHasilFinish_(d) {
  if (d.token !== TOKEN) return json_({ ok: false, error: "token salah" });
  if (!idValid_(d.jobId)) return json_({ ok: false, error: "id tidak valid" });
  var status = d.status || "Review";
  if (STATUS_VALID.indexOf(status) === -1)
    return json_({ ok: false, error: "status tidak valid" });
  if (!Array.isArray(d.files) || !d.files.length || d.files.length > MAX_PREVIEW_FILES)
    return json_({ ok: false, error: "file hasil tidak valid" });
  var lock = null;
  try {
    var sh = sheet_();
    var asal = cariBaris_(sh, d.jobId);
    if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
    for (var i = 0; i < d.files.length; i++) {
      var m = d.files[i];
      if (!mimeValid_(m.mime) || !(Number(m.size) > 0) ||
          Number(m.size) > MAX_PREVIEW_BYTES ||
          !(Number(m.chunks) >= 1 && Number(m.chunks) <= 40))
        return json_({ ok: false, error: "file hasil tidak valid: " + (m.name || i) });
    }
    var job = jobFolder_(String(d.jobId),
      asal.values[HEADERS.indexOf("nama_produk")], true);
    var parts = subFolder_(job, "_hasil_parts", false);
    if (!parts) return json_({ ok: false, error: "upload hasil belum sampai" });
    var hasil = subFolder_(job, "_hasil", true);
    var lamaHasil = hasil.getFiles();
    while (lamaHasil.hasNext()) lamaHasil.next().setTrashed(true);
    var manifest = [];
    for (var j = 0; j < d.files.length; j++)
      manifest.push(gabungFile_(job, parts, d.files[j], j, hasil));
    parts.setTrashed(true);
    lock = LockService.getScriptLock(); lock.waitLock(30000);
    sh.getRange(asal.row, HEADERS.indexOf("preview_files") + 1)
      .setValue(JSON.stringify(manifest));
    sh.getRange(asal.row, HEADERS.indexOf("link_hasil") + 1).setValue("");
    sh.getRange(asal.row, HEADERS.indexOf("status") + 1).setValue(status);
      sh.getRange(asal.row, HEADERS.indexOf("catatan_status") + 1)
        .setValue(d.catatan !== undefined ? String(d.catatan || '').slice(0, 1000) : '');
    sh.getRange(asal.row, HEADERS.indexOf("update_terakhir") + 1).setValue(new Date());
    return json_({ ok: true, id: d.jobId, status: status,
                   preview: manifest.map(function (p, k) {
                     return { index: k, name: p.name, mime: p.mime, size: p.size };
                   }) });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// Dashboard ambil byte preview job miliknya, per potongan base64.
function sajikanPreview_(jobId, idx, part) {
  if (!idValid_(jobId)) return json_({ ok: false, error: "id tidak valid" });
  var sh = sheet_();
  var asal = cariBaris_(sh, jobId);
  if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
  var list = resolvePreview_(asal.values);
  var p = list[Number(idx)];
  if (!p) return json_({ ok: false, error: "preview tidak ditemukan" });
  var totalParts = Math.max(1, Math.ceil(p.size / PREVIEW_PART_BYTES));
  var n = Number(part) || 0;
  if (n < 0 || n >= totalParts) return json_({ ok: false, error: "potongan tidak valid" });
  var bytes = DriveApp.getFileById(p.id).getBlob().getBytes();
  var slice = bytes.slice(n * PREVIEW_PART_BYTES, (n + 1) * PREVIEW_PART_BYTES);
  return json_({ ok: true, index: Number(idx), part: n, totalParts: totalParts,
                 name: p.name, mime: p.mime, size: p.size,
                 data: Utilities.base64Encode(slice) });
}

// Dashboard POST ke sini. Body text/plain berisi JSON (menghindari preflight CORS).
function terimaJobStartProduction_(d) {
  if (d.token !== TOKEN) return json_({ ok: false, error: "token salah" });
  if (!idValid_(d.id)) return json_({ ok: false, error: "id tidak valid" });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = sheet_(), asal = cariBaris_(sh, d.id);
    if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
    if (!String(asal.values[HEADERS.indexOf("produksi_dimulai_pada")] || ""))
      sh.getRange(asal.row, HEADERS.indexOf("produksi_dimulai_pada") + 1).setValue(new Date());
    sh.getRange(asal.row, HEADERS.indexOf("workflow_status") + 1).setValue("Dalam produksi");
    sh.getRange(asal.row, HEADERS.indexOf("status") + 1).setValue("Dalam Produksi");
    sh.getRange(asal.row, HEADERS.indexOf("update_terakhir") + 1).setValue(new Date());
    return json_({ ok: true, id: d.id, trial: trialInfo_(sh, String(asal.values[HEADERS.indexOf("client_id")] || "")) });
  } finally { lock.releaseLock(); }
}
function terimaWorkflowUpdate_(d) {
  if (d.token !== TOKEN) return json_({ ok: false, error: "token salah" });
  if (!idValid_(d.id)) return json_({ ok: false, error: "id tidak valid" });
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = sheet_(), asal = cariBaris_(sh, d.id);
    if (!asal) return json_({ ok: false, error: "job tidak ditemukan" });
    var map = { workflowStatus: "workflow_status", promptDraft: "prompt_draft",
      chatgptReview: "chatgpt_review", promptFinal: "prompt_final",
      validatorStatus: "validator_status", qcStatus: "qc_status" };
    for (var k in map) if (d[k] !== undefined)
      sh.getRange(asal.row, HEADERS.indexOf(map[k]) + 1).setValue(String(d[k] || "").slice(0, 8000));
    sh.getRange(asal.row, HEADERS.indexOf("update_terakhir") + 1).setValue(new Date());
    return json_({ ok: true, id: d.id });
  } finally { lock.releaseLock(); }
}
function doPost(e) {
  try {
    var d = JSON.parse(e.postData.contents);
    if (d.action === "chunk") return terimaChunk_(d);
    if (d.action === "job-start-production") return terimaJobStartProduction_(d);
    if (d.action === "workflow-update") return terimaWorkflowUpdate_(d);
    if (d.action === "status-update") return terimaStatusUpdate_(d);
    if (d.action === "revisi") return terimaRevisi_(d);
    if (d.action === "terima-hasil") return terimaHasil_(d);
    if (d.action === "connect-request") return terimaConnectRequest_(d);
    if (d.action === "connect-update") return terimaConnectUpdate_(d);
    if (d.action === "hasil-chunk") return terimaHasilChunk_(d);
    if (d.action === "hasil-finish") return terimaHasilFinish_(d);
    return terimaFinish_(d); // action "finish" atau payload lama
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// pipeline.py membaca antrean dari sini: GET ?token=... [&status=Menunggu Diproses]
// Catatan internal tim tidak pernah dikirim ke dashboard client.
function catatanClient_(txt) {
  var t = String(txt || "").trim();
  if (!t) return "";
  if (/hasil diterima|google drive|drive|signed out|sandi|password|login|akun kedua|watcher|endpoint|token|nexabot|watermark|preview dashboard belum/i.test(t))
    return "";
  return t;
}

function doGet(e) {
  // Sisa trial client ini (id acak dari browser client, tanpa token):
  // hanya angka terpakai/sisa, tidak membuka antrean.
  if (e.parameter && e.parameter.client) {
    if (!idValid_(e.parameter.client))
      return json_({ ok: false, error: "client tidak valid" });
    return json_({ ok: true,
                   trial: trialInfo_(sheet_(), String(e.parameter.client)) });
  }
  // Status 1 job untuk dashboard client: cukup id acak job itu sendiri,
  // tanpa token dan tanpa membuka antrean lain.
  if (e.parameter && e.parameter.job && e.parameter.previewFile !== undefined) {
    return sajikanPreview_(e.parameter.job, e.parameter.previewFile,
                           e.parameter.part);
  }
  if (e.parameter && e.parameter.job) {
    if (!idValid_(e.parameter.job)) return json_({ ok: false, error: "id tidak valid" });
    var shj = sheet_();
    var rowsj = shj.getDataRange().getValues();
    for (var k = 1; k < rowsj.length; k++) {
      if (String(rowsj[k][0]) === String(e.parameter.job)) {
        var upd = rowsj[k][HEADERS.indexOf("update_terakhir")];
        return json_({ ok: true, job: {
          id: String(rowsj[k][0]),
          nama: rowsj[k][HEADERS.indexOf("nama_produk")] || "",
          status: rowsj[k][HEADERS.indexOf("status")] || "Menunggu Diproses",
          // Link Drive lama tidak pernah dikirim ke client: preview-nya
          // disajikan native lewat daftar preview di bawah.
          linkHasil: /drive\.google\.com/.test(
            String(rowsj[k][HEADERS.indexOf("link_hasil")] || ""))
            ? "" : (rowsj[k][HEADERS.indexOf("link_hasil")] || ""),
          preview: publicPreview_(rowsj[k]),
          approved: String(rowsj[k][HEADERS.indexOf("catatan_status")] || "")
            .indexOf("Hasil diterima") === 0,
          connect: connectInfo_(rowsj[k]),
          connects: connectMap_(rowsj[k]),
          catatan: catatanClient_(rowsj[k][HEADERS.indexOf("catatan_status")]), pilihanEdit: rowsj[k][HEADERS.indexOf("pilihan_edit")] || "", estimasiProses: rowsj[k][HEADERS.indexOf("estimasi_proses")] || "",
          updateTerakhir: upd instanceof Date ? upd.toISOString() : (upd || "")
        }});
      }
    }
    return json_({ ok: false, error: "job tidak ditemukan" });
  }
  if (!e.parameter || e.parameter.token !== TOKEN) {
    return json_({ ok: false, error: "token salah" });
  }
  var sh = sheet_();
  var rows = sh.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = {};
    HEADERS.forEach(function (h, j) { r[h] = rows[i][j] === undefined ? "" : rows[i][j]; });
    r.waktu_masuk = r.waktu_masuk instanceof Date ? r.waktu_masuk.toISOString() : r.waktu_masuk;
    r.update_terakhir = r.update_terakhir instanceof Date
      ? r.update_terakhir.toISOString() : r.update_terakhir;
    if (!e.parameter.status || r.status === e.parameter.status) out.push(r);
  }
  return json_({ ok: true, items: out });
}

// Jalankan SEKALI dari editor Apps Script (pilih fungsi ini > Run > Allow)
// untuk memberi izin Drive. Tanpa ini upload ditolak server.
function authorizeDrive() {
  DriveApp.createFolder("tes-izin").setTrashed(true);
  return "izin Drive OK";
}
