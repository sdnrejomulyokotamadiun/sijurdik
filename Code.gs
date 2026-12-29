function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('SiJURDIK')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no, shrink-to-fit=no')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSheet(sheetName) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
}

// HELPER NORMALISASI DATA
function normStr(val) {
  return String(val || '').trim();
}

function normMonth(val) {
  const s = normStr(val);
  return s.length === 1 ? '0' + s : s;
}

function normBool(val) {
  return val === true || String(val).toUpperCase() === 'TRUE' || val === 1;
}

// 1. AUTHENTICATION & INITIAL DATA
function loginUser(username, password) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (normStr(row[1]) === normStr(username) && normStr(row[2]) === normStr(password)) {
      return {
        id: normStr(row[0]),
        username: normStr(row[1]),
        name: normStr(row[3]),
        nip: normStr(row[4]),
        jabatan: normStr(row[5]),
        role: normStr(row[6]),
        ttd: normStr(row[7])
      };
    }
  }
  return null;
}

function verifyUserPassword(userId, passphrase) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(userId)) {
      return normStr(data[i][2]) === normStr(passphrase);
    }
  }
  return false;
}

function getAppData() {
  const settingsSheet = getSheet('Settings').getDataRange().getValues();
  const settings = {};
  for (let i = 1; i < settingsSheet.length; i++) {
    settings[settingsSheet[i][0]] = settingsSheet[i][1];
  }
  return { settings: settings };
}

// 2. ADMIN FUNCTIONS
function saveSchoolSettings(schoolName, schoolAddress, logoBase64, kopBase64, stempelBase64) {
  const sheet = getSheet('Settings');
  const data = sheet.getDataRange().getValues();
  
  let nameExists = false, addressExists = false, logoExists = false, kopExists = false, stempelExists = false;

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === 'schoolName') {
      sheet.getRange(i + 1, 2).setValue(schoolName);
      nameExists = true;
    }
    if (data[i][0] === 'schoolAddress') {
      sheet.getRange(i + 1, 2).setValue(schoolAddress);
      addressExists = true;
    }
    if (logoBase64 && data[i][0] === 'logo') {
      sheet.getRange(i + 1, 2).setValue(logoBase64);
      logoExists = true;
    }
    if (kopBase64 && data[i][0] === 'kop') {
      sheet.getRange(i + 1, 2).setValue(kopBase64);
      kopExists = true;
    }
    if (stempelBase64 && data[i][0] === 'stempel') {
      sheet.getRange(i + 1, 2).setValue(stempelBase64);
      stempelExists = true;
    }
  }

  if (!nameExists) sheet.appendRow(['schoolName', schoolName]);
  if (!addressExists) sheet.appendRow(['schoolAddress', schoolAddress]);
  if (logoBase64 && !logoExists) sheet.appendRow(['logo', logoBase64]);
  if (kopBase64 && !kopExists) sheet.appendRow(['kop', kopBase64]);
  if (stempelBase64 && !stempelExists) sheet.appendRow(['stempel', stempelBase64]);

  return true;
}

function getUsersList() {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < data.length; i++) {
    users.push({
      id: normStr(data[i][0]),
      username: normStr(data[i][1]),
      name: normStr(data[i][3]),
      nip: normStr(data[i][4]),
      jabatan: normStr(data[i][5]),
      role: normStr(data[i][6]),
      ttd: normStr(data[i][7])
    });
  }
  return users;
}

function addUser(userObj) {
  const sheet = getSheet('Users');
  const id = Date.now().toString();
  sheet.appendRow([id, userObj.username, userObj.password, userObj.name, userObj.nip, userObj.jabatan, userObj.role, ""]);
  return true;
}

// UPDATE USER OPTIMIZED
function updateUser(userObj) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(userObj.id)) {
      const updatedRow = [
        data[i][0],
        userObj.username,
        data[i][2],
        userObj.name,
        userObj.nip,
        userObj.jabatan,
        userObj.role,
        data[i][7]
      ];
      sheet.getRange(i + 1, 1, 1, updatedRow.length).setValues([updatedRow]);
      return true;
    }
  }
  return false;
}

function resetUserPassword(userId, newPassword) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(userId)) {
      sheet.getRange(i + 1, 3).setValue(newPassword);
      return true;
    }
  }
  return false;
}

function deleteUser(userId) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(userId)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function resetJournalsByAdmin(adminUserId, adminPassword, month, tendikId) {
  const userSheet = getSheet('Users');
  const userData = userSheet.getDataRange().getValues();
  let isAdminValid = false;

  for (let i = 1; i < userData.length; i++) {
    if (normStr(userData[i][0]) === normStr(adminUserId) && normStr(userData[i][2]) === normStr(adminPassword) && normStr(userData[i][6]) === 'Admin') {
      isAdminValid = true;
      break;
    }
  }

  if (!isAdminValid) {
    return { success: false, message: "Password Admin tidak valid / salah!" };
  }

  const journalSheet = getSheet('Journals');
  const journalData = journalSheet.getDataRange().getValues();
  let deletedCount = 0;
  const timeZone = Session.getScriptTimeZone();

  for (let i = journalData.length - 1; i >= 1; i--) {
    let rawDate = journalData[i][2];
    let formattedDate = "";
    if (rawDate instanceof Date) {
      formattedDate = Utilities.formatDate(rawDate, timeZone, "yyyy-MM-dd");
    } else {
      formattedDate = normStr(rawDate);
    }

    const parts = formattedDate.split('-');
    const journalMonth = parts.length > 1 ? normMonth(parts[1]) : '';
    const rowTendikId = normStr(journalData[i][1]);

    const monthMatch = (journalMonth === normMonth(month));
    const tendikMatch = (!tendikId || tendikId === "" || rowTendikId === normStr(tendikId));

    if (monthMatch && tendikMatch) {
      journalSheet.deleteRow(i + 1);
      deletedCount++;
    }
  }

  return { success: true, count: deletedCount, message: `Berhasil menghapus ${deletedCount} entri jurnal.` };
}

// 3. PROFILE & PASSWORD
function changePasswordWithOld(userId, oldPassword, newPassword) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(userId)) {
      if (normStr(data[i][2]) !== normStr(oldPassword)) {
        return { success: false, message: "Password lama tidak sesuai!" };
      }
      sheet.getRange(i + 1, 3).setValue(newPassword);
      return { success: true, message: "Password berhasil diperbarui!" };
    }
  }
  return { success: false, message: "Pengguna tidak ditemukan!" };
}

function changePassword(userId, newPassword) {
  return resetUserPassword(userId, newPassword);
}

function uploadUserSignature(userId, base64TTD) {
  const sheet = getSheet('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(userId)) {
      sheet.getRange(i + 1, 8).setValue(base64TTD);
      return true;
    }
  }
  return false;
}

// 4. MANAGEMENT TTE
function getTTESheet() {
  let sheet = getSheet('TTE');
  if (!sheet) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    sheet = ss.insertSheet('TTE');
    sheet.appendRow(['id', 'tendikId', 'month', 'year', 'tendikSigned', 'tendikSignDate', 'ksSigned', 'ksSignDate']);
  }
  return sheet;
}

function getMonthlyTTEStatus(tendikId, month, year) {
  const sheet = getTTESheet();
  const data = sheet.getDataRange().getValues();
  const timeZone = Session.getScriptTimeZone();

  const reqTendikId = normStr(tendikId);
  const reqMonth = normMonth(month);
  const reqYear = normStr(year);

  for (let i = 1; i < data.length; i++) {
    const rowTendikId = normStr(data[i][1]);
    const rowMonth = normMonth(data[i][2]);
    const rowYear = normStr(data[i][3]);

    if (rowTendikId === reqTendikId && rowMonth === reqMonth && rowYear === reqYear) {
      return {
        id: normStr(data[i][0]),
        tendikId: rowTendikId,
        month: rowMonth,
        year: rowYear,
        tendikSigned: normBool(data[i][4]),
        tendikSignDate: data[i][5] ? Utilities.formatDate(new Date(data[i][5]), timeZone, "dd-MM-yyyy HH:mm") : "",
        ksSigned: normBool(data[i][6]),
        ksSignDate: data[i][7] ? Utilities.formatDate(new Date(data[i][7]), timeZone, "dd-MM-yyyy HH:mm") : ""
      };
    }
  }
  return { tendikSigned: false, ksSigned: false };
}

function submitTendikTTE(tendikId, month, year, passphrase) {
  if (!verifyUserPassword(tendikId, passphrase)) {
    return { success: false, message: "Passphrase / Password TTE Anda salah!" };
  }

  const sheet = getTTESheet();
  const data = sheet.getDataRange().getValues();
  const now = new Date();

  const reqTendikId = normStr(tendikId);
  const reqMonth = normMonth(month);
  const reqYear = normStr(year);

  for (let i = 1; i < data.length; i++) {
    const rowTendikId = normStr(data[i][1]);
    const rowMonth = normMonth(data[i][2]);
    const rowYear = normStr(data[i][3]);

    if (rowTendikId === reqTendikId && rowMonth === reqMonth && rowYear === reqYear) {
      sheet.getRange(i + 1, 5).setValue(true);
      sheet.getRange(i + 1, 6).setValue(now);
      return { success: true, message: "TTE berhasil disimpan untuk bulan ini." };
    }
  }

  const id = Date.now().toString();
  sheet.appendRow([id, reqTendikId, reqMonth, reqYear, true, now, false, ""]);
  return { success: true, message: "TTE berhasil disimpan untuk bulan ini." };
}

function submitKsTTE(ksUserId, tendikId, month, year, passphrase) {
  if (!verifyUserPassword(ksUserId, passphrase)) {
    return { success: false, message: "Passphrase / Password TTE Kepala Sekolah salah!" };
  }

  const users = getUsersList();
  const tendik = users.find(u => normStr(u.id) === normStr(tendikId));
  const tendikName = tendik ? tendik.name : "Pegawai";

  const reqTendikId = normStr(tendikId);
  const reqMonth = normMonth(month);
  const reqYear = normStr(year);

  const tteStatus = getMonthlyTTEStatus(reqTendikId, reqMonth, reqYear);
  if (!tteStatus.tendikSigned) {
    return {
      success: false,
      message: `atas nama ${tendikName} tersebut belum melakukan TTE.`
    };
  }

  const sheet = getTTESheet();
  const data = sheet.getDataRange().getValues();
  const now = new Date();

  for (let i = 1; i < data.length; i++) {
    const rowTendikId = normStr(data[i][1]);
    const rowMonth = normMonth(data[i][2]);
    const rowYear = normStr(data[i][3]);

    if (rowTendikId === reqTendikId && rowMonth === reqMonth && rowYear === reqYear) {
      sheet.getRange(i + 1, 7).setValue(true);
      sheet.getRange(i + 1, 8).setValue(now);
      return { success: true, message: "TTE Kepala Sekolah berhasil disetujui." };
    }
  }
  
  const id = Date.now().toString();
  sheet.appendRow([id, reqTendikId, reqMonth, reqYear, true, tteStatus.tendikSignDate || now, true, now]);
  return { success: true, message: "TTE Kepala Sekolah berhasil disetujui." };
}

// 5. JOURNAL & DASHBOARD STATS (OPTIMIZED DENGAN FILTER BULAN)
function getJournalsData(filterMonth, filterYear) {
  const sheet = getSheet('Journals');
  const data = sheet.getDataRange().getValues();
  const journals = [];
  const timeZone = Session.getScriptTimeZone();
  
  const reqMonth = filterMonth ? normMonth(filterMonth) : '';
  const reqYear = filterYear ? normStr(filterYear) : '';

  for (let i = 1; i < data.length; i++) {
    let rawDate = data[i][2];
    let formattedDate = "";
    if (rawDate instanceof Date) {
      formattedDate = Utilities.formatDate(rawDate, timeZone, "yyyy-MM-dd");
    } else {
      formattedDate = normStr(rawDate);
    }

    if (reqMonth || reqYear) {
      const parts = formattedDate.split('-');
      const rowYear = parts[0] || '';
      const rowMonth = parts.length > 1 ? normMonth(parts[1]) : '';
      
      if (reqMonth && rowMonth !== reqMonth) continue;
      if (reqYear && rowYear !== reqYear) continue;
    }

    let rawKelas = data[i][13];
    let finalKelas = "";
    if (rawKelas instanceof Date) {
      finalKelas = rawKelas.getDate() + " / " + (rawKelas.getMonth() + 1);
    } else {
      finalKelas = rawKelas !== undefined ? normStr(rawKelas) : "";
    }

    journals.push({
      id: normStr(data[i][0]),
      tendikId: normStr(data[i][1]),
      date: formattedDate,
      time: normStr(data[i][3]),
      activity: normStr(data[i][4]),
      issue: normStr(data[i][5]),
      status: normStr(data[i][6]),
      year: normStr(data[i][7]),
      note: normStr(data[i][8]),
      docPhoto: normStr(data[i][9]),
      mapel: data[i][10] !== undefined ? normStr(data[i][10]) : "",
      materi: data[i][11] !== undefined ? normStr(data[i][11]) : "",
      ket: data[i][12] !== undefined ? normStr(data[i][12]) : "",
      kelas: finalKelas,
      tapel: data[i][14] !== undefined ? normStr(data[i][14]) : "",
      kurikulum: data[i][15] !== undefined ? normStr(data[i][15]) : ""
    });
  }

  journals.sort((a, b) => {
    const dtA = a.date + ' ' + a.time;
    const dtB = b.date + ' ' + b.time;
    return dtA.localeCompare(dtB);
  });

  return journals;
}

function getAdminDashboardStats() {
  const users = getUsersList();
  const journals = getJournalsData();

  const totalKepsek = users.filter(u => u.role === 'Kepala Sekolah').length;
  const tendiksAndGurus = users.filter(u => u.role === 'Tendik' || u.role === 'Guru'); 
  const totalTendik = tendiksAndGurus.length;

  const tendikProgress = tendiksAndGurus.map(t => {
    const userJournals = journals.filter(j => normStr(j.tendikId) === normStr(t.id));
    const total = userJournals.length;
    const approved = userJournals.filter(j => j.status === 'Disetujui').length;
    const pending = userJournals.filter(j => j.status === 'Menunggu').length;
    const rejected = userJournals.filter(j => j.status === 'Ditolak').length;

    return {
      id: t.id,
      name: t.name,
      nip: t.nip,
      jabatan: t.jabatan,
      role: t.role,
      totalJournals: total,
      approved: approved,
      pending: pending,
      rejected: rejected,
      percentage: total > 0 ? Math.round((approved / total) * 100) : 0
    };
  });

  return {
    totalKepsek: totalKepsek,
    totalTendik: totalTendik,
    tendikProgress: tendikProgress
  };
}

// SAVE JOURNAL OPTIMIZED
function saveJournalEntry(entry) {
  const sheet = getSheet('Journals');
  const data = sheet.getDataRange().getValues();
  
  const mapel = entry.mapel || "";
  const materi = entry.materi || "";
  const ket = entry.ket || "";
  const kelas = entry.kelas ? "'" + entry.kelas : "";
  const tapel = entry.tapel ? "'" + entry.tapel : "";
  const kurikulum = entry.kurikulum || "";

  if (entry.id) {
    for (let i = 1; i < data.length; i++) {
      if (normStr(data[i][0]) === normStr(entry.id)) {
        if (normStr(data[i][6]) === 'Disetujui') {
          return { success: false, message: 'Jurnal sudah disetujui dan terkunci!' };
        }
        
        const updatedRow = [
          data[i][0],
          data[i][1],
          entry.date, 
          entry.time, 
          entry.activity, 
          entry.issue, 
          "Menunggu",
          data[i][7],
          "",
          entry.docPhoto !== undefined ? entry.docPhoto : data[i][9],
          mapel, materi, ket, kelas, tapel, kurikulum
        ];
        
        sheet.getRange(i + 1, 1, 1, updatedRow.length).setValues([updatedRow]);
        return { success: true };
      }
    }
  } else {
    const id = Date.now().toString();
    sheet.appendRow([id, entry.tendikId, entry.date, entry.time, entry.activity, entry.issue, "Menunggu", entry.year, "", entry.docPhoto || "", mapel, materi, ket, kelas, tapel, kurikulum]);
    return { success: true };
  }
}

// UPDATE JOURNAL STATUS OPTIMIZED
function updateJournalStatus(journalId, status, note) {
  const sheet = getSheet('Journals');
  const lastRow = sheet.getLastRow();
  
  if (lastRow < 2) return false;

  const idValues = sheet.getRange(1, 1, lastRow, 7).getValues();
  
  for (let i = 1; i < idValues.length; i++) {
    if (normStr(idValues[i][0]) === normStr(journalId)) {
      const rowIndex = i + 1;
      sheet.getRange(rowIndex, 7).setValue(status);
      sheet.getRange(rowIndex, 9).setValue(note || "");
      return true;
    }
  }
  return false;
}

function deleteJournalEntry(journalId) {
  const sheet = getSheet('Journals');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (normStr(data[i][0]) === normStr(journalId)) {
      if (normStr(data[i][6]) === 'Disetujui') {
        return false;
      }
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

// FUNGSI UNTUK RESET TTE OLEH ADMIN
function resetTTEByAdmin(adminId, adminPass, month, tendikId, year, targetType) {
  const userSheet = getSheet('Users');
  const userData = userSheet.getDataRange().getValues();
  let isAdminValid = false;

  for (let i = 1; i < userData.length; i++) {
    if (normStr(userData[i][0]) === normStr(adminId) && 
        normStr(userData[i][2]) === normStr(adminPass) && 
        normStr(userData[i][6]) === 'Admin') {
      isAdminValid = true;
      break;
    }
  }

  if (!isAdminValid) {
    return { success: false, message: "Password Admin tidak valid / salah!" };
  }

  const tteSheet = getTTESheet();
  const tteData = tteSheet.getDataRange().getValues();
  
  const reqTendikId = normStr(tendikId);
  const reqMonth = normMonth(month);
  const reqYear = normStr(year);
  
  let isUpdated = false;

  for (let i = 1; i < tteData.length; i++) {
    const rowTendikId = normStr(tteData[i][1]);
    const rowMonth = normMonth(tteData[i][2]);
    const rowYear = normStr(tteData[i][3]);

    if (rowTendikId === reqTendikId && rowMonth === reqMonth && rowYear === reqYear) {
      let tendikSigned = tteData[i][4];
      let tendikSignDate = tteData[i][5];
      let ksSigned = tteData[i][6];
      let ksSignDate = tteData[i][7];

      if (targetType === "ALL" || targetType === "TENDIK") {
         tendikSigned = false;
         tendikSignDate = "";
         isUpdated = true;
      }
      
      if (targetType === "ALL" || targetType === "KS") {
         ksSigned = false;
         ksSignDate = "";
         isUpdated = true;
      }

      if (isUpdated) {
        const updatedRow = [tteData[i][0], tteData[i][1], tteData[i][2], tteData[i][3], tendikSigned, tendikSignDate, ksSigned, ksSignDate];
        tteSheet.getRange(i + 1, 1, 1, updatedRow.length).setValues([updatedRow]);
      }

      break;
    }
  }

  if (isUpdated) {
    return { success: true, message: "Status TTE berhasil dibatalkan sesuai pilihan." };
  } else {
    return { success: false, message: "Data TTE tidak ditemukan untuk bulan dan pengguna tersebut." };
  }
}

// FILTER JOURNAL DI BACKEND OPTIMIZED
function getDashboardInitialData(userId, month, year) {
  const filteredJournals = getJournalsData(month, year);

  return {
    users: getUsersList(),
    journals: filteredJournals,
    tteStatus: getMonthlyTTEStatus(userId, month, year)
  };
}
function saveSchoolTheme(themeKey) {
  const allowed = ['sage-stone', 'ocean-slate', 'forest-emerald', 'warm-terracotta', 'graphite-minimal'];
  const cleanTheme = allowed.indexOf(themeKey) !== -1 ? themeKey : 'sage-stone';
  PropertiesService.getScriptProperties().setProperty('SIJURDIK_THEME', cleanTheme);
  return { success: true, theme: cleanTheme };
}

function getSavedSchoolTheme_() {
  return PropertiesService.getScriptProperties().getProperty('SIJURDIK_THEME') || 'sage-stone';
}