// ============================================================
//  YIPPI! – Google Apps Script Web App
//  Deploy sebagai: Web App → "Anyone" can access
//  Tujuan: Menerima data klaim diskon dari landing page,
//          menyimpan ke Google Sheets, dan menghitung kuota harian

//https://script.google.com/macros/s/AKfycbyFqt_KdR7vtwRnrBk_qLq1MjPjup60oC9m7kSlbiCxlqJ5YB52T-6_PHcVO9-3EkHP2A/exec
// ============================================================

// ── KONFIGURASI ──────────────────────────────────────────────
var SHEET_NAME_LEADS   = "Leads";        // Sheet utama data pengunjung
var SHEET_NAME_KUOTA   = "Kuota";        // Sheet ringkasan kuota per hari
var KUOTA_HARIAN       = 100;            // Batas diskon per hari
var SS_ID              = "1AZlaeVU96RhUGfguMbHcP7RGHI2f5OlEjMj5tVLOvTg"
// ─────────────────────────────────────────────────────────────


// ============================================================
//  doPost — menerima data dari landing page (fetch/XHR)
// ============================================================
function doPost(e) {
  try {
    var params = JSON.parse(e.postData.contents);

    var nama       = params.nama       || "";
    var noWa       = params.noWa       || "";
    var hariRencana = params.hariRencana || "";   // contoh: "Sabtu"
    var tglRencana  = params.tglRencana  || "";   // contoh: "2026-04-12"
    var timestamp  = new Date();

    // ── Simpan ke sheet Leads ──
    var ss         = SpreadsheetApp.openById(SS_ID)
    var sheetLeads = getOrCreateSheet(ss, SHEET_NAME_LEADS);
    
    // Buat header kalau sheet baru
    if (sheetLeads.getLastRow() === 0) {
      sheetLeads.appendRow([
        "Timestamp", "Nama", "No. WA", "Hari Rencana", "Tanggal Rencana",
        "Tanggal (formatted)", "Nomor Urut Hari", "Status Kuota"
      ]);
      sheetLeads.getRange(1, 1, 1, 8).setFontWeight("bold").setBackground("#ff5555").setFontColor("#ffffff");
    }

    // Hitung nomor urut untuk tanggal rencana tersebut
    var nomorUrut   = getNomorUrut(ss, tglRencana);
    var statusKuota = nomorUrut <= KUOTA_HARIAN ? "✅ Dapat Diskon" : "❌ Kuota Penuh";
    var tglFormatted = tglRencana ? Utilities.formatDate(new Date(tglRencana + "T00:00:00"), "Asia/Jakarta", "dd/MM/yyyy") : "";

    sheetLeads.appendRow([
      timestamp, nama, noWa, hariRencana, tglRencana,
      tglFormatted, nomorUrut, statusKuota
    ]);

    // ── Update sheet Kuota ──
    updateKuotaSheet(ss, tglRencana, hariRencana);

    // ── Kirim respons ──
    var sisaKuota   = Math.max(0, KUOTA_HARIAN - nomorUrut);
    var responseData = {
      success     : true,
      nomorUrut   : nomorUrut,
      statusKuota : statusKuota,
      sisaKuota   : sisaKuota,
      tanggal     : tglFormatted
    };

    return ContentService
      .createTextOutput(JSON.stringify(responseData))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}


// ============================================================
//  doGet — cek sisa kuota untuk tanggal tertentu
//  Panggil: ?action=cekKuota&tanggal=2026-04-12 https://docs.google.com/spreadsheets/d/1AZlaeVU96RhUGfguMbHcP7RGHI2f5OlEjMj5tVLOvTg/edit?gid=0#gid=0
// ============================================================
function doGet(e) {
  try {
    var action  = e.parameter.action  || "";
    var tanggal = e.parameter.tanggal || "";

    if (action === "cekKuota" && tanggal) {
      var ss      = SpreadsheetApp.openById(SS_ID)
      var jumlah  = getNomorUrut(ss, tanggal) - 1; // sudah terdaftar
      jumlah      = Math.max(0, jumlah);
      var sisa    = Math.max(0, KUOTA_HARIAN - jumlah);

      return ContentService
        .createTextOutput(JSON.stringify({
          success  : true,
          tanggal  : tanggal,
          terdaftar: jumlah,
          sisa     : sisa,
          kuotaMax : KUOTA_HARIAN,
          penuh    : sisa === 0
        }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: "Action tidak dikenali" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}


// ============================================================
//  HELPER: hitung nomor urut pendaftar untuk tanggal tertentu
// ============================================================
function getNomorUrut(ss, tanggal) {
  if (!tanggal) return 1;
  var sheet = getOrCreateSheet(ss, SHEET_NAME_LEADS);
  var data  = sheet.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < data.length; i++) {           // mulai baris 2 (skip header)
    if (data[i][4] === tanggal) count++;             // kolom E = Tanggal Rencana
  }
  return count + 1;  // nomor urut berikutnya
}


// ============================================================
//  HELPER: update / insert baris di sheet Kuota
// ============================================================
function updateKuotaSheet(ss, tanggal, hari) {
  if (!tanggal) return;
  var sheet = getOrCreateSheet(ss, SHEET_NAME_KUOTA);

  // Header
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["Tanggal", "Hari", "Tanggal (formatted)", "Jumlah Terdaftar", "Sisa Kuota", "Status"]);
    sheet.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#1a1a2e").setFontColor("#ffffff");
  }

  // Cari baris yang cocok
  var data     = sheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === tanggal) { rowIndex = i + 1; break; }
  }

  var tglFormatted = Utilities.formatDate(new Date(tanggal + "T00:00:00"), "Asia/Jakarta", "dd/MM/yyyy");
  var jumlah       = getNomorUrut(ss, tanggal) - 1;
  var sisa         = Math.max(0, KUOTA_HARIAN - jumlah);
  var status       = sisa > 20 ? "🟢 Tersedia"
                   : sisa > 0  ? "🟡 Hampir Penuh"
                   :             "🔴 Penuh";

  if (rowIndex > 0) {
    // Update baris existing
    sheet.getRange(rowIndex, 4, 1, 3).setValues([[jumlah, sisa, status]]);
  } else {
    // Tambah baris baru
    sheet.appendRow([tanggal, hari, tglFormatted, jumlah, sisa, status]);
    // Sort berdasarkan tanggal
    var lastRow = sheet.getLastRow();
    if (lastRow > 2) {
      sheet.getRange(2, 1, lastRow - 1, 6).sort(1);
    }
  }
}


// ============================================================
//  HELPER: ambil sheet, buat kalau belum ada
// ============================================================
function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}


// ============================================================
//  OPSIONAL: Jalankan manual sekali untuk setup awal sheet
// ============================================================
function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // Sheet Leads
  var leads = getOrCreateSheet(ss, SHEET_NAME_LEADS);
  leads.clearContents();
  leads.appendRow(["Timestamp", "Nama", "No. WA", "Hari Rencana", "Tanggal Rencana",
                   "Tanggal (formatted)", "Nomor Urut Hari", "Status Kuota"]);
  leads.getRange(1, 1, 1, 8).setFontWeight("bold").setBackground("#ff5555").setFontColor("#ffffff");
  leads.setColumnWidth(1, 160);
  leads.setColumnWidth(2, 150);
  leads.setColumnWidth(3, 130);
  leads.setColumnWidth(7, 120);
  leads.setColumnWidth(8, 130);

  // Sheet Kuota
  var kuota = getOrCreateSheet(ss, SHEET_NAME_KUOTA);
  kuota.clearContents();
  kuota.appendRow(["Tanggal", "Hari", "Tanggal (formatted)", "Jumlah Terdaftar", "Sisa Kuota", "Status"]);
  kuota.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#1a1a2e").setFontColor("#ffffff");
  kuota.setColumnWidth(3, 140);
  kuota.setColumnWidth(6, 130);

  SpreadsheetApp.getUi().alert("✅ Setup selesai! Sheet 'Leads' dan 'Kuota' siap digunakan.");
}