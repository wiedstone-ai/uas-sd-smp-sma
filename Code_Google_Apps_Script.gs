/**
 * Google Apps Script untuk Portal Belajar & UAS (SD / SMP / SMA)
 * Spreadsheet Target ID: 1nNFPzRCanJPvd-2HGlSNBWAtWuy5yu5MePI1fdf-zUw
 *
 * Fitur:
 * - Sign Up & Sign In siswa pada sheet Identitas_Siswa
 * - Auto-Update (Upsert) nilai terakhir pada Pencapaian_IPK & Nilai_UAS (tidak duplikat)
 * - Perhitungan XP otomatis & Leaderboard Peringkat Siswa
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

function ensureColumnHeaders(ss) {
  const shUsers = getOrCreateSheet(ss, "Identitas_Siswa", [
    "Timestamp", "Email", "Password", "Nama Lengkap", "Tanggal Lahir", "Jenjang", "Tingkat", "Total XP"
  ]);
  if (shUsers.getRange(1, 8).getValue() !== "Total XP") {
    shUsers.getRange(1, 8).setValue("Total XP").setFontWeight("bold");
  }

  const shIpk = getOrCreateSheet(ss, "Pencapaian_IPK", [
    "Timestamp", "Email", "Jenjang", "Tingkat", "Semester", "Mata Pelajaran", "Kode IPK", "Keterangan IPK", "Skor (%)", "Status Penguasaan", "XP"
  ]);
  if (shIpk.getRange(1, 8).getValue() !== "Keterangan IPK") {
    shIpk.insertColumnAfter(7);
    shIpk.getRange(1, 8).setValue("Keterangan IPK").setFontWeight("bold");
  }
  if (shIpk.getRange(1, 11).getValue() !== "XP") {
    shIpk.getRange(1, 11).setValue("XP").setFontWeight("bold");
  }

  const shUas = getOrCreateSheet(ss, "Nilai_UAS", [
    "Timestamp", "Email", "Jenjang", "Tingkat", "Semester", "Mata Pelajaran", "Jenis Ujian", "Skor", "Benar", "Total Soal", "XP"
  ]);
  if (shUas.getRange(1, 6).getValue() !== "Mata Pelajaran") {
    shUas.insertColumnAfter(5);
    shUas.getRange(1, 6).setValue("Mata Pelajaran").setFontWeight("bold");
  }
  if (shUas.getRange(1, 11).getValue() !== "XP") {
    shUas.getRange(1, 11).setValue("XP").setFontWeight("bold");
  }

  return { shUsers, shIpk, shUas };
}

function calcIpkXp(skor, status) {
  const s = Number(skor) || 0;
  const bonus = String(status) === "Dikuasai" ? 50 : 0;
  return s + bonus;
}

function calcUasXp(skor) {
  return (Number(skor) || 0) * 2;
}

function recomputeUserXp(shUsers, shIpk, shUas, email) {
  const target = String(email).toLowerCase().trim();
  let totalXp = 0;

  const ipkRows = shIpk.getDataRange().getValues();
  for (let i = 1; i < ipkRows.length; i++) {
    if (String(ipkRows[i][1]).toLowerCase().trim() === target) {
      let rowXp = Number(ipkRows[i][10]);
      if (isNaN(rowXp) || ipkRows[i][10] === "") {
        rowXp = calcIpkXp(ipkRows[i][8], ipkRows[i][9]);
        shIpk.getRange(i + 1, 11).setValue(rowXp);
      }
      totalXp += rowXp;
    }
  }

  const uasRows = shUas.getDataRange().getValues();
  for (let i = 1; i < uasRows.length; i++) {
    if (String(uasRows[i][1]).toLowerCase().trim() === target) {
      let rowXp = Number(uasRows[i][10]);
      if (isNaN(rowXp) || uasRows[i][10] === "") {
        rowXp = calcUasXp(uasRows[i][7]);
        shUas.getRange(i + 1, 11).setValue(rowXp);
      }
      totalXp += rowXp;
    }
  }

  const userRows = shUsers.getDataRange().getValues();
  for (let i = 1; i < userRows.length; i++) {
    if (String(userRows[i][1]).toLowerCase().trim() === target) {
      shUsers.getRange(i + 1, 8).setValue(totalXp);
      break;
    }
  }
  return totalXp;
}

function getStudentRecordsAndLeaderboard(shUsers, shIpk, shUas, email) {
  const target = String(email || "").toLowerCase().trim();
  const userRows = shUsers.getDataRange().getValues();
  const ipkRows = shIpk.getDataRange().getValues();
  const uasRows = shUas.getDataRange().getValues();

  // Hitung XP per user dari sheet agar selalu akurat
  const xpMap = {};
  const ipkCountMap = {};
  const ipkList = [];
  for (let i = 1; i < ipkRows.length; i++) {
    const em = String(ipkRows[i][1]).toLowerCase().trim();
    const xpVal = Number(ipkRows[i][10]) || calcIpkXp(ipkRows[i][8], ipkRows[i][9]);
    xpMap[em] = (xpMap[em] || 0) + xpVal;
    if (String(ipkRows[i][9]) === "Dikuasai") {
      ipkCountMap[em] = (ipkCountMap[em] || 0) + 1;
    }
    if (em === target) {
      ipkList.push({
        timestamp: ipkRows[i][0],
        jenjang: ipkRows[i][2],
        tingkat: ipkRows[i][3],
        semester: ipkRows[i][4],
        mapel: ipkRows[i][5],
        kode_ipk: ipkRows[i][6],
        keterangan_ipk: ipkRows[i][7],
        skor: Number(ipkRows[i][8]) || 0,
        status: ipkRows[i][9],
        xp: xpVal
      });
    }
  }

  const uasList = [];
  for (let i = 1; i < uasRows.length; i++) {
    const em = String(uasRows[i][1]).toLowerCase().trim();
    const xpVal = Number(uasRows[i][10]) || calcUasXp(uasRows[i][7]);
    xpMap[em] = (xpMap[em] || 0) + xpVal;
    if (em === target) {
      uasList.push({
        timestamp: uasRows[i][0],
        jenjang: uasRows[i][2],
        tingkat: uasRows[i][3],
        semester: uasRows[i][4],
        mapel: uasRows[i][5] || "Umum",
        jenis_ujian: uasRows[i][6],
        skor: Number(uasRows[i][7]) || 0,
        benar: Number(uasRows[i][8]) || 0,
        total: Number(uasRows[i][9]) || 0,
        xp: xpVal
      });
    }
  }

  const leaderboard = [];
  for (let i = 1; i < userRows.length; i++) {
    const em = String(userRows[i][1]).toLowerCase().trim();
    if (!em) continue;
    const totalXp = xpMap[em] !== undefined ? xpMap[em] : (Number(userRows[i][7]) || 0);
    leaderboard.push({
      email: userRows[i][1],
      nama: userRows[i][3],
      jenjang: userRows[i][5],
      tingkat: userRows[i][6],
      totalXp: totalXp,
      ipkDikuasai: ipkCountMap[em] || 0
    });
  }

  leaderboard.sort((a, b) => b.totalXp - a.totalXp || b.ipkDikuasai - a.ipkDikuasai);
  let myRank = null;
  let myXp = xpMap[target] || 0;
  leaderboard.forEach((row, idx) => {
    row.rank = idx + 1;
    if (String(row.email).toLowerCase().trim() === target) {
      myRank = row.rank;
      myXp = row.totalXp;
    }
  });

  return { ipkList, uasList, leaderboard, myRank, myXp, totalStudents: leaderboard.length };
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
    const { shUsers, shIpk, shUas } = ensureColumnHeaders(ss);
    const now = new Date();

    if (action === "register") {
      const u = body.user || {};
      const emailLow = String(u.email || "").toLowerCase().trim();
      const rows = shUsers.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (String(rows[i][1]).toLowerCase().trim() === emailLow) {
          return jsonResponse({ status: "error", message: "Email sudah terdaftar. Silakan gunakan tab Sign In." });
        }
      }
      shUsers.appendRow([now, u.email, u.password, u.nama, u.tglLahir, u.jenjang, u.tingkat, 0]);
      const dash = getStudentRecordsAndLeaderboard(shUsers, shIpk, shUas, u.email);
      return jsonResponse({ status: "ok", message: "Sign Up berhasil disimpan ke Google Sheets.", ...dash });
    }

    if (action === "login") {
      const u = body.user || {};
      const emailLow = String(u.email || "").toLowerCase().trim();
      const rows = shUsers.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        if (
          String(rows[i][1]).toLowerCase().trim() === emailLow &&
          String(rows[i][2]) === String(u.password)
        ) {
          const user = {
            email: rows[i][1],
            nama: rows[i][3],
            tglLahir: rows[i][4],
            jenjang: rows[i][5],
            tingkat: rows[i][6]
          };
          const dash = getStudentRecordsAndLeaderboard(shUsers, shIpk, shUas, user.email);
          return jsonResponse({ status: "ok", user, ...dash });
        }
      }
      return jsonResponse({ status: "error", message: "Email atau password tidak sesuai." });
    }

    if (action === "save_ipk") {
      const d = body.data || {};
      const emailLow = String(d.email || "").toLowerCase().trim();
      const xpVal = calcIpkXp(d.skor, d.status);
      const rows = shIpk.getDataRange().getValues();
      let updatedRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (
          String(rows[i][1]).toLowerCase().trim() === emailLow &&
          String(rows[i][2]) === String(d.jenjang) &&
          String(rows[i][3]) === String(d.tingkat) &&
          String(rows[i][4]) === String(d.semester) &&
          String(rows[i][6]) === String(d.kode_ipk)
        ) {
          updatedRow = i + 1;
          break;
        }
      }
      const rowData = [
        now, d.email, d.jenjang, d.tingkat, d.semester, d.mapel, d.kode_ipk, d.keterangan_ipk || "", d.skor, d.status, xpVal
      ];
      if (updatedRow > 0) {
        shIpk.getRange(updatedRow, 1, 1, rowData.length).setValues([rowData]);
      } else {
        shIpk.appendRow(rowData);
      }
      const totalXp = recomputeUserXp(shUsers, shIpk, shUas, d.email);
      const dash = getStudentRecordsAndLeaderboard(shUsers, shIpk, shUas, d.email);
      return jsonResponse({ status: "ok", totalXp, ...dash });
    }

    if (action === "save_uas") {
      const d = body.data || {};
      const emailLow = String(d.email || "").toLowerCase().trim();
      const mapelVal = String(d.mapel || "Umum");
      const xpVal = calcUasXp(d.skor);
      const rows = shUas.getDataRange().getValues();
      let updatedRow = -1;
      for (let i = 1; i < rows.length; i++) {
        if (
          String(rows[i][1]).toLowerCase().trim() === emailLow &&
          String(rows[i][2]) === String(d.jenjang) &&
          String(rows[i][3]) === String(d.tingkat) &&
          String(rows[i][4]) === String(d.semester) &&
          String(rows[i][5]) === mapelVal &&
          String(rows[i][6]) === String(d.jenis_ujian)
        ) {
          updatedRow = i + 1;
          break;
        }
      }
      const rowData = [
        now, d.email, d.jenjang, d.tingkat, d.semester, mapelVal, d.jenis_ujian, d.skor, d.benar, d.total, xpVal
      ];
      if (updatedRow > 0) {
        shUas.getRange(updatedRow, 1, 1, rowData.length).setValues([rowData]);
      } else {
        shUas.appendRow(rowData);
      }
      const totalXp = recomputeUserXp(shUsers, shIpk, shUas, d.email);
      const dash = getStudentRecordsAndLeaderboard(shUsers, shIpk, shUas, d.email);
      return jsonResponse({ status: "ok", totalXp, ...dash });
    }

    if (action === "get_dashboard") {
      const dash = getStudentRecordsAndLeaderboard(shUsers, shIpk, shUas, body.email || "");
      return jsonResponse({ status: "ok", ...dash });
    }

    return jsonResponse({ status: "error", message: "Aksi tidak dikenal." });
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}
