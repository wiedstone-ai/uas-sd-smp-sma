/**
 * Google Apps Script untuk Portal Belajar & UAS (SD / SMP / SMA)
 * Spreadsheet Target ID: 1nNFPzRCanJPvd-2HGlSNBWAtWuy5yu5MePI1fdf-zUw
 *
 * Cara Pasang:
 * 1. Buka Google Sheet -> Menu Ekstensi (Extensions) -> Apps Script.
 * 2. Hapus kode default, tempel seluruh kode ini, lalu Simpan.
 * 3. Klik Terapkan (Deploy) -> Deployment Baru (New deployment).
 * 4. Pilih jenis: Aplikasi Web (Web app).
 *    - Jalankan sebagai (Execute as): Saya (Me)
 *    - Yang memiliki akses (Who has access): Siapa saja (Anyone)
 * 5. Salin URL Aplikasi Web yang muncul, lalu tempelkan di menu "Koneksi Google Sheets" pada halaman HTML.
 */

const SPREADSHEET_ID = "1nNFPzRCanJPvd-2HGlSNBWAtWuy5yu5MePI1fdf-zUw";

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return jsonResponse({ status: "ok", message: "Portal UAS Apps Script Aktif" });
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    const shUsers = getOrCreateSheet(ss, "Identitas_Siswa", [
      "Timestamp", "Email", "Password", "Nama Lengkap", "Tanggal Lahir", "Jenjang", "Tingkat"
    ]);
    const shIpk = getOrCreateSheet(ss, "Pencapaian_IPK", [
      "Timestamp", "Email", "Jenjang", "Tingkat", "Semester", "Mata Pelajaran", "Kode IPK", "Keterangan IPK", "Skor (%)", "Status Penguasaan"
    ]);
    // Pastikan kolom H adalah "Keterangan IPK" jika sheet sudah terlanjur dibuat dengan 9 kolom sebelumnya
    if (shIpk.getRange(1, 8).getValue() !== "Keterangan IPK") {
      shIpk.insertColumnAfter(7);
      shIpk.getRange(1, 8).setValue("Keterangan IPK").setFontWeight("bold");
    }
    const shUas = getOrCreateSheet(ss, "Nilai_UAS", [
      "Timestamp", "Email", "Jenjang", "Tingkat", "Semester", "Jenis Ujian", "Skor", "Benar", "Total Soal"
    ]);

    const now = new Date();

    if (action === "register") {
      const u = body.user || {};
      const rows = shUsers.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][1]).toLowerCase() === String(u.email).toLowerCase()) {
          return jsonResponse({ status: "error", message: "Email sudah terdaftar. Silakan masuk (Login)." });
        }
      }
      shUsers.appendRow([now, u.email, u.password, u.nama, u.tglLahir, u.jenjang, u.tingkat]);
      return jsonResponse({ status: "ok", message: "Registrasi berhasil disimpan ke Google Sheets." });
    }

    if (action === "login") {
      const u = body.user || {};
      const rows = shUsers.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (
          String(rows[i][1]).toLowerCase() === String(u.email).toLowerCase() &&
          String(rows[i][2]) === String(u.password)
        ) {
          return jsonResponse({
            status: "ok",
            user: {
              email: rows[i][1],
              nama: rows[i][3],
              tglLahir: rows[i][4],
              jenjang: rows[i][5],
              tingkat: rows[i][6]
            }
          });
        }
      }
      return jsonResponse({ status: "error", message: "Email atau password tidak sesuai." });
    }

    if (action === "save_ipk") {
      const d = body.data || {};
      shIpk.appendRow([
        now, d.email, d.jenjang, d.tingkat, d.semester, d.mapel, d.kode_ipk, d.keterangan_ipk || "", d.skor, d.status
      ]);
      return jsonResponse({ status: "ok" });
    }

    if (action === "save_uas") {
      const d = body.data || {};
      shUas.appendRow([
        now, d.email, d.jenjang, d.tingkat, d.semester, d.jenis_ujian, d.skor, d.benar, d.total
      ]);
      return jsonResponse({ status: "ok" });
    }

    return jsonResponse({ status: "error", message: "Aksi tidak dikenal." });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}
