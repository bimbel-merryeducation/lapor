var SPREADSHEET_ID = '1LJ2N1Tk_xaTOcUpRgFyGgT__ZXBKicJzuPfLaQksFm4';
var TARGET_FOLDER_ID = '1_joSrod3DRepg1BliVEQQYVGMKDTQ54M'; // Folder ID untuk menyimpan foto profil

function getSheet(sheetName) {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(sheetName);
}

function doOptions(e) {
  var headers = {
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Methods": "POST, GET, OPTIONS",
    "Access-Control-Allow-Headers": "Content-Type"
  };
  return ContentService.createTextOutput("").setHeaders(headers);
}

function doPost(e) {
  try {
    var request = JSON.parse(e.postData.contents);
    var action = request.action;
    var payload = request.payload || {};
    var result;
    
    if (action === 'login') {
      result = authenticateUser(payload.username, payload.password);
      return ContentService.createTextOutput(result).setMimeType(ContentService.MimeType.JSON);
    }
    
    var username = request.username;
    var userInfo = verifyUserSession(username);

    if (!userInfo.found) {
      return ContentService.createTextOutput(JSON.stringify({ error: 'Sesi tidak valid atau username tidak ditemukan.' })).setMimeType(ContentService.MimeType.JSON);
    }
    
    switch(action) {
      case 'getAllDataForApp': result = getAllDataForApp(userInfo); break;
      case 'submitKehadiran': result = submitKehadiran(payload); break;
      case 'submitLaporan': result = submitLaporan(payload); break;
      case 'submitKomentar': result = submitKomentar(payload); break;
      case 'submitJadwalUlangan': result = submitJadwalUlangan(payload); break;
      case 'submitNilai': result = updateNilaiSiswa(payload); break;
      case 'addNewSiswa': result = addNewSiswa(payload); break;
      case 'editSiswa': result = editSiswa(payload); break;
      case 'toggleSiswaStatus': result = updateSiswaStatus(payload.siswaId, payload.status); break;
      case 'updateProfile': result = updateProfile(userInfo.username, payload); break;
      default: result = JSON.stringify({ error: 'Action tidak ditemukan.' });
    }

    return ContentService.createTextOutput(result).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ error: err.message })).setMimeType(ContentService.MimeType.JSON);
  }
}

function authenticateUser(username, password) {
  var sheet = getSheet('Data Guru');
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase() === username.toLowerCase() && data[i][3].toString() === password) {
      return JSON.stringify({
        success: true,
        user: { username: data[i][0], nama: data[i][1], role: data[i][2], foto: data[i][4] || '' }
      });
    }
  }
  return JSON.stringify({ error: 'Username atau Password salah!' });
}

function verifyUserSession(username) {
  if (!username) return { found: false };
  var sheet = getSheet('Data Guru');
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase() === username.toLowerCase()) {
      return { found: true, username: data[i][0], nama: data[i][1], role: data[i][2], foto: data[i][4] || '' };
    }
  }
  return { found: false };
}

function updateProfile(username, payload) {
  var sheet = getSheet('Data Guru');
  var data = sheet.getDataRange().getValues();
  var fotoUrl = null;
  
  if (payload && payload.fileData && payload.fileName) {
    try {
      var folder = DriveApp.getFolderById(TARGET_FOLDER_ID);
      var blob = Utilities.newBlob(Utilities.base64Decode(payload.fileData), payload.mimeType, payload.fileName);
      var file = folder.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch(e) {}
      fotoUrl = 'https://lh3.googleusercontent.com/d/' + file.getId();
    } catch(e) {
      return JSON.stringify({ error: 'Gagal mengupload foto. Pastikan Folder ID benar. ' + e.message });
    }
  }
  
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString().toLowerCase() === username.toLowerCase()) {
      if (payload.newPassword) sheet.getRange(i + 1, 4).setValue(payload.newPassword);
      if (fotoUrl) sheet.getRange(i + 1, 5).setValue(fotoUrl);
      return JSON.stringify({ message: 'Profil berhasil diperbarui!', foto: fotoUrl });
    }
  }
  return JSON.stringify({ error: 'Gagal memperbarui profil.' });
}

function getAllDataForApp(userInfo) {
  var sheetsData = {};
  var sheetNames = ['Data Guru', 'Data Siswa', 'Log Kehadiran', 'Laporan Belajar', 'Nilai Siswa', 'Komentar'];
  sheetNames.forEach(name => {
    var sheet = getSheet(name);
    sheetsData[name] = sheet ? sheet.getDataRange().getValues() : [];
  });

  var allSiswaData = sheetsData['Data Siswa'];
  var jadwalData = sheetsData['Nilai Siswa'].slice(1);
  
  var today = new Date();
  var tomorrow = new Date(today); tomorrow.setDate(today.getDate() + 1);
  var lusa = new Date(today); lusa.setDate(today.getDate() + 2);
  var todayStr = today.toLocaleDateString();
  var tmStr = tomorrow.toLocaleDateString();
  var lusaStr = lusa.toLocaleDateString();
  
  var urgentSiswaIds = new Set();
  jadwalData.forEach(n => {
    if (n[5] === '') { 
      var dStr = new Date(n[1]).toLocaleDateString();
      if (dStr === todayStr || dStr === tmStr || dStr === lusaStr) {
        urgentSiswaIds.add(n[2].toString());
      }
    }
  });

  var myJenjangs = new Set();
  if (userInfo.role !== 'Pemilik' && !userInfo.role.startsWith('Pengawas')) {
    allSiswaData.slice(1).forEach(s => {
      if (s.length >= 5) {
        const gurus = s[3].toString().toLowerCase().split(',').map(u => u.trim());
        if (gurus.includes(userInfo.username.toLowerCase())) {
          myJenjangs.add(s[2].toString().toLowerCase());
        }
      }
    });
  }

  var filteredSiswaData = allSiswaData.slice(1).filter(siswa => {
    if (siswa.length < 5) return false;
    if (userInfo.role === 'Pemilik' || userInfo.role.startsWith('Pengawas')) return true;
    
    const gurus = siswa[3].toString().toLowerCase().split(',').map(u => u.trim());
    if (gurus.includes(userInfo.username.toLowerCase())) return true;
    
    if (urgentSiswaIds.has(siswa[0].toString()) && myJenjangs.has(siswa[2].toString().toLowerCase())) {
      return true;
    }
    return false;
  });

  return JSON.stringify({
    userInfo: userInfo,
    allSiswaData: [allSiswaData[0]].concat(filteredSiswaData),
    allKehadiranData: sheetsData['Log Kehadiran'],
    allLaporanData: sheetsData['Laporan Belajar'],
    allNilaiData: sheetsData['Nilai Siswa'],
    allGuruData: sheetsData['Data Guru'],
    uniqueMapel: [...new Set(sheetsData['Nilai Siswa'].slice(1).map(row => row[4]))].filter(m => m !== '')
  });
}

function submitKehadiran(kehadiran) {
  var sheet = getSheet('Log Kehadiran');
  var newRow = [Utilities.getUuid(), new Date(), kehadiran.siswaId, kehadiran.siswaNama, kehadiran.jenjang, kehadiran.status, kehadiran.keterangan || '-'];
  sheet.appendRow(newRow);
  return JSON.stringify({ message: 'Kehadiran berhasil disimpan.', newRow: newRow });
}

function submitLaporan(laporan) {
  var sheet = getSheet('Laporan Belajar');
  var newRow = [Utilities.getUuid(), new Date(), laporan.siswaId, laporan.siswaNama, laporan.materi, laporan.catatan, laporan.usernameGuru, ''];
  sheet.appendRow(newRow);
  return JSON.stringify({ message: 'Laporan belajar disimpan.', newRow: newRow });
}

function submitKomentar(komentarData) {
  var sheet = getSheet('Laporan Belajar');
  var data = sheet.getDataRange().getValues();
  var rowIndex = data.findIndex(row => row[0] === komentarData.laporanId) + 1;
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 8).setValue(komentarData.komentar);
    return JSON.stringify({ message: 'Komentar ditambahkan.' });
  }
  return JSON.stringify({ error: 'ID Laporan tidak ditemukan.' });
}

function submitJadwalUlangan(jadwal) {
  var sheet = getSheet('Nilai Siswa');
  var newRow = [Utilities.getUuid(), new Date(jadwal.tanggal), jadwal.siswaId, jadwal.siswaNama, jadwal.mapel, '', jadwal.keterangan || '-', jadwal.usernameGuru];
  sheet.appendRow(newRow);
  return JSON.stringify({ message: 'Jadwal ulangan disimpan.', newRow: newRow });
}

function updateNilaiSiswa(nilaiUpdate) {
  var sheet = getSheet('Nilai Siswa');
  var data = sheet.getDataRange().getValues();
  var rowIndex = data.findIndex(row => row[0] === nilaiUpdate.jadwalId) + 1;
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 6).setValue(nilaiUpdate.nilai);
    return JSON.stringify({ message: 'Nilai berhasil disimpan.', newRow: sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0] });
  }
  return JSON.stringify({ error: 'Jadwal ulangan tidak ditemukan.' });
}

function addNewSiswa(siswaData) {
  var sheet = getSheet('Data Siswa');
  var newRow = [Utilities.getUuid(), siswaData.nama, siswaData.jenjang, siswaData.guruUsernames, 'Aktif', siswaData.paketLes];
  sheet.appendRow(newRow);
  return JSON.stringify({ message: 'Siswa baru ditambahkan.', newRow: newRow });
}

function editSiswa(payload) {
  var sheet = getSheet('Data Siswa');
  var data = sheet.getDataRange().getValues();
  var rowIndex = data.findIndex(row => row[0] == payload.id) + 1;
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 2).setValue(payload.nama);
    sheet.getRange(rowIndex, 3).setValue(payload.jenjang);
    sheet.getRange(rowIndex, 4).setValue(payload.guruUsernames);
    sheet.getRange(rowIndex, 6).setValue(payload.paketLes);
    return JSON.stringify({ message: 'Data siswa berhasil diperbarui.', newRow: sheet.getRange(rowIndex, 1, 1, sheet.getLastColumn()).getValues()[0] });
  }
  return JSON.stringify({ error: 'Siswa tidak ditemukan.' });
}

function updateSiswaStatus(siswaId, status) {
  var sheet = getSheet('Data Siswa');
  var data = sheet.getDataRange().getValues();
  var rowIndex = data.findIndex(row => row[0] == siswaId) + 1;
  if (rowIndex > 0) {
    sheet.getRange(rowIndex, 5).setValue(status);
    return JSON.stringify({ message: 'Status siswa diperbarui.' });
  }
  return JSON.stringify({ error: 'Siswa tidak ditemukan.' });
}
