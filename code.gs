const ADMIN_DEFAULT_PASSWORD = '123456';
const USER_DEFAULT_PASSWORD = '123456';

const USERS_SHEET = 'Users';
const PERANGKAT_SHEET = 'Perangkat';

const PERANGKAT_HEADERS = [
  'ID',
  'Main Branch',
  'Branch Office',
  'Kode Branch',
  'Unit Kerja',
  'Nama Perangkat',
  'Serial Number',
  'Merk',
  'Model',
  'Processor',
  'RAM',
  'Operating System',
  'Tahun Penerimaan',
  'Kondisi',
  'Status',
  'Timestamp'
];

const ALLOWED_USER_BRANCH_CODES = new Set([
  '920','7239','921','828','4858','7957','4861','7812','7425','3850','437','1184','536','1144','1658','1812',
  '2136','393','521','2235','509','2171','1185','1143','1581','1760','1236','1234','3470','3862','832','3863',
  '831','4803','3864','7371','830','7370','188','1164','8009','994','924','8131','7164','824','382','524',
  '1511','8080','7165','7813','829','820','4860','819','7592','917','1145','2135','1790','3325','520','1439',
  '962','3327','3323','3321','952','958','7113','379','332','526','653','2038','2039','1390','788','3244',
  '7807','863','3241','3322','3310','3312','418','864','7853','3319','8081','916','7625','7111','798','7423',
  '7089','7424','396','1106','1697','2137','2139','996','3242','7753','959','3225','3243','7626','840','3224',
  '963','7195','2187','1767','399','2040','2045','1122','377','2041','539','1618','19','1172','1387','1202',
  '1386','397','2172','1253','1118','398','1177','417','1120','1562','1512','915','7138','818','7144','7207',
  '3848','821','918','7486','7955','7956','4863','7112','7194','120','1129','1226','1803','2126','438','2011',
  '2010','1791','7819','7487','826','822','825','817','7349','7369','3849','823','4862','7211','827','838',
  '445','1132','956','957','3316','592','7740','954','3320','7281','3315','3317','395','505','1210','1660',
  '3865','4815','4816','3866','3867','4817','166','998','1173','7620','4859','7621','919','7238','1127','4824',
  '4825','3868','3869','4826','4827','62','4833','3702','4834','4835','8167','4836','7411','3621','3698',
  '8168','3851','4832','80','2258','1609','833','3852','4843','7386','3853','4844','4845','4846','4847',
  '4848','8020','7954','7122','3854','4849','8021','7793','3855','84','1166','1411','1412','1617','1868'
]);

function doGet(e) {
  const action = e && e.parameter ? String(e.parameter.action || '').trim() : '';

  if (!action) {
    return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Monitoring Perangkat IT - BRI')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  return outputJson(routeAction(action, e.parameter || {}));
}

function doPost(e) {
  try {
    const payload = e && e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents)
      : {};

    const action = String(payload.action || '').trim();
    return outputJson(routeAction(action, payload));
  } catch (error) {
    return outputJson({
      success: false,
      message: error.message || 'Request body tidak valid.'
    });
  }
}

function doOptions() {
  return ContentService
    .createTextOutput('')
    .setMimeType(ContentService.MimeType.TEXT);
}

function outputJson(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function routeAction(action, payload) {
  try {
    switch (action) {
      case 'login':
        return loginUser(payload);

      case 'getPerangkat':
        return getPerangkat();

      case 'savePerangkat':
        return simpanPerangkat(payload);

      case 'deletePerangkat':
        return hapusPerangkat(payload.id, payload.role);

      case 'bulkInsertPerangkat':
        return bulkInsertPerangkat(payload.rows || []);

      case 'setupDatabase':
        return {
          success: true,
          message: setupDatabase()
        };

      default:
        return {
          success: false,
          message: 'Action tidak dikenali.'
        };
    }
  } catch (error) {
    return {
      success: false,
      message: error.message || 'Terjadi kesalahan pada server.'
    };
  }
}

// ==========================================
// SETUP DATABASE
// ==========================================
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sheetUsers = ss.getSheetByName(USERS_SHEET);
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet(USERS_SHEET);
  }
  ensureUsersSheet(sheetUsers);
  ensureAdminUser(sheetUsers);

  let sheetPerangkat = ss.getSheetByName(PERANGKAT_SHEET);
  if (!sheetPerangkat) {
    sheetPerangkat = ss.insertSheet(PERANGKAT_SHEET);
  }
  ensurePerangkatSheet(sheetPerangkat);

  return 'Setup database selesai.';
}

function ensureUsersSheet(sheetUsers) {
  const headers = ['Username', 'Password', 'Nama', 'Role', 'Kode Branch', 'Branch Office'];
  const currentLastCol = Math.max(sheetUsers.getLastColumn(), headers.length);

  if (sheetUsers.getLastRow() === 0) {
    sheetUsers.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    sheetUsers.getRange(1, 1, 1, headers.length).setValues([headers]);
  }

  sheetUsers.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  sheetUsers.setFrozenRows(1);

  if (currentLastCol > headers.length) {
    // tidak menghapus kolom ekstra agar aman
  }
}

function ensurePerangkatSheet(sheet) {
  const currentLastCol = Math.max(sheet.getLastColumn(), PERANGKAT_HEADERS.length);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, PERANGKAT_HEADERS.length).setValues([PERANGKAT_HEADERS]);
  } else {
    sheet.getRange(1, 1, 1, PERANGKAT_HEADERS.length).setValues([PERANGKAT_HEADERS]);
  }

  sheet.getRange(1, 1, 1, PERANGKAT_HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#f3f4f6');

  sheet.setFrozenRows(1);

  if (currentLastCol > PERANGKAT_HEADERS.length) {
    // aman, tidak dipaksa hapus kolom ekstra
  }
}

function ensureAdminUser(sheetUsers) {
  const data = sheetUsers.getDataRange().getValues();
  let adminFound = false;

  for (let i = 1; i < data.length; i++) {
    const username = String(data[i][0] || '').trim().toLowerCase();
    if (username === 'admin') {
      adminFound = true;
      sheetUsers.getRange(i + 1, 1, 1, 6).setValues([[
        'admin',
        ADMIN_DEFAULT_PASSWORD,
        'Administrator',
        'Admin',
        '',
        ''
      ]]);
      break;
    }
  }

  if (!adminFound) {
    sheetUsers.appendRow([
      'admin',
      ADMIN_DEFAULT_PASSWORD,
      'Administrator',
      'Admin',
      '',
      ''
    ]);
  }
}

// ==========================================
// LOGIN
// ==========================================
function loginUser(formData) {
  try {
    setupDatabase();

    const username = String(formData.username || '').trim();
    const password = String(formData.password || '').trim();

    if (!username || !password) {
      return {
        success: false,
        message: 'Username dan password wajib diisi.'
      };
    }

    const lowerUsername = username.toLowerCase();

    if (lowerUsername === 'admin') {
      return loginAdmin(password);
    }

    if (!ALLOWED_USER_BRANCH_CODES.has(username)) {
      return {
        success: false,
        message: 'Kode Branch tidak terdaftar sebagai user.'
      };
    }

    if (password !== USER_DEFAULT_PASSWORD) {
      return {
        success: false,
        message: 'Password user salah!'
      };
    }

    const perangkatInfo = findPerangkatInfoByKodeBranch(username);

    return {
      success: true,
      message: 'Login berhasil.',
      user: {
        username: username,
        nama: perangkatInfo.namaUker
          ? 'User ' + perangkatInfo.namaUker
          : 'User Branch (' + username + ')',
        role: 'User',
        kodeBranch: username,
        branchOffice: perangkatInfo.branchOffice || '',
        namaUker: perangkatInfo.namaUker || '',
        mainBranch: perangkatInfo.mainBranch || ''
      }
    };
  } catch (error) {
    return {
      success: false,
      message: error.message || 'Login gagal.'
    };
  }
}

function loginAdmin(password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(USERS_SHEET);

  ensureAdminUser(sheet);

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const dbUser = String(data[i][0] || '').trim().toLowerCase();
    const dbPass = String(data[i][1] || '').trim();

    if (dbUser === 'admin' && dbPass === password) {
      return {
        success: true,
        message: 'Login berhasil.',
        user: {
          username: 'admin',
          nama: String(data[i][2] || 'Administrator'),
          role: 'Admin',
          kodeBranch: '',
          branchOffice: '',
          namaUker: '',
          mainBranch: ''
        }
      };
    }
  }

  return {
    success: false,
    message: 'Username atau password admin salah!'
  };
}

function findPerangkatInfoByKodeBranch(kodeBranch) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(PERANGKAT_SHEET);
    if (!sheet || sheet.getLastRow() <= 1) {
      return {
        mainBranch: '',
        branchOffice: '',
        namaUker: ''
      };
    }

    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][3] || '').trim() === String(kodeBranch).trim()) {
        return {
          mainBranch: String(values[i][1] || '').trim(),
          branchOffice: String(values[i][2] || '').trim(),
          namaUker: String(values[i][4] || '').trim()
        };
      }
    }

    return {
      mainBranch: '',
      branchOffice: '',
      namaUker: ''
    };
  } catch (error) {
    return {
      mainBranch: '',
      branchOffice: '',
      namaUker: ''
    };
  }
}

// ==========================================
// GET DATA
// ==========================================
function getPerangkat() {
  try {
    setupDatabase();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(PERANGKAT_SHEET);
    if (!sheet) throw new Error('Sheet Perangkat tidak ditemukan.');

    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return { success: true, data: [] };
    }

    const rows = values.slice(1).map(function(row) {
      return mapPerangkatRow(row);
    });

    return {
      success: true,
      data: rows
    };
  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

function mapPerangkatRow(row) {
  return {
    id: row[0] || '',
    main_branch: row[1] || '',
    branch_office: row[2] || '',
    kode_branch: row[3] || '',
    nama_uker: row[4] || '',
    nama_perangkat: row[5] || '',
    serial_number: row[6] || '',
    merk: row[7] || '',
    model: row[8] || '',
    processor: row[9] || '',
    ram: row[10] || '',
    os: row[11] || '',
    tahun_penerimaan: row[12] || '',
    kondisi: row[13] || '',
    status: row[14] || '',
    timestamp: row[15] || ''
  };
}

// ==========================================
// SIMPAN / UPDATE
// ==========================================
function simpanPerangkat(formData) {
  try {
    setupDatabase();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(PERANGKAT_SHEET);
    if (!sheet) throw new Error('Sheet Perangkat tidak ditemukan.');

    const payload = normalizePerangkatPayload(formData);
    validatePerangkatPayload(payload);

    if (payload.id) {
      return updatePerangkat(sheet, payload);
    }

    return insertPerangkat(sheet, payload);
  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

function normalizePerangkatPayload(formData) {
  return {
    id: String(formData.id || '').trim(),
    main_branch: String(formData.main_branch || '').trim().toUpperCase(),
    branch_office: String(formData.branch_office || '').trim(),
    kode_branch: String(formData.kode_branch || '').trim(),
    nama_uker: String(formData.nama_uker || '').trim().toUpperCase(),
    nama_perangkat: String(formData.nama_perangkat || '').trim(),
    serial_number: String(formData.serial_number || '').trim().toUpperCase(),
    merk: String(formData.merk || '').trim(),
    model: String(formData.model || '').trim(),
    processor: String(formData.processor || '').trim(),
    ram: String(formData.ram || '').trim(),
    os: String(formData.os || '').trim(),
    tahun_penerimaan: String(formData.tahun_penerimaan || '').trim(),
    kondisi: String(formData.kondisi || '').trim(),
    status: String(formData.status || '').trim()
  };
}

function validatePerangkatPayload(payload) {
  if (!payload.main_branch) throw new Error('Main Branch wajib diisi.');
  if (!payload.branch_office) throw new Error('Branch Office wajib diisi.');
  if (!payload.kode_branch) throw new Error('Kode Branch wajib diisi.');
  if (!payload.nama_uker) throw new Error('Unit Kerja wajib diisi.');
  if (!payload.nama_perangkat) throw new Error('Nama Perangkat wajib diisi.');
  if (!payload.serial_number) throw new Error('Serial Number wajib diisi.');
  if (!payload.tahun_penerimaan) throw new Error('Tahun Penerimaan wajib diisi.');
  if (!/^\d{4}$/.test(payload.tahun_penerimaan)) {
    throw new Error('Tahun Penerimaan harus 4 digit.');
  }
  if (!payload.kondisi) throw new Error('Kondisi wajib diisi.');
  if (!payload.status) throw new Error('Status wajib diisi.');
}

function updatePerangkat(sheet, payload) {
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim() === String(payload.id).trim()) {
      const rowNum = i + 1;

      sheet.getRange(rowNum, 2, 1, 14).setValues([[
        payload.main_branch,
        payload.branch_office,
        payload.kode_branch,
        payload.nama_uker,
        payload.nama_perangkat,
        payload.serial_number,
        payload.merk,
        payload.model,
        payload.processor,
        payload.ram,
        payload.os,
        payload.tahun_penerimaan,
        payload.kondisi,
        payload.status
      ]]);

      return {
        success: true,
        message: 'Data berhasil diperbarui.'
      };
    }
  }

  return {
    success: false,
    message: 'Data tidak ditemukan untuk diupdate.'
  };
}

function insertPerangkat(sheet, payload) {
  const newId = 'PRG-' + new Date().getTime();
  const timestamp = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    'yyyy-MM-dd HH:mm:ss'
  );

  sheet.appendRow([
    newId,
    payload.main_branch,
    payload.branch_office,
    payload.kode_branch,
    payload.nama_uker,
    payload.nama_perangkat,
    payload.serial_number,
    payload.merk,
    payload.model,
    payload.processor,
    payload.ram,
    payload.os,
    payload.tahun_penerimaan,
    payload.kondisi,
    payload.status,
    timestamp
  ]);

  return {
    success: true,
    message: 'Data berhasil ditambahkan.'
  };
}

// ==========================================
// HAPUS
// ==========================================
function hapusPerangkat(id, role) {
  try {
    if (String(role || '').trim() !== 'Admin') {
      return {
        success: false,
        message: 'Hanya admin yang boleh menghapus data.'
      };
    }

    if (!id) {
      return {
        success: false,
        message: 'ID wajib diisi.'
      };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(PERANGKAT_SHEET);
    if (!sheet) throw new Error('Sheet Perangkat tidak ditemukan.');

    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0] || '').trim() === String(id).trim()) {
        sheet.deleteRow(i + 1);
        return {
          success: true,
          message: 'Data berhasil dihapus.'
        };
      }
    }

    return {
      success: false,
      message: 'Data tidak ditemukan.'
    };
  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}

// ==========================================
// BULK INSERT
// ==========================================
function bulkInsertPerangkat(rows) {
  try {
    setupDatabase();

    if (!rows || !rows.length) {
      return {
        success: false,
        message: 'Tidak ada data untuk disimpan.'
      };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(PERANGKAT_SHEET);
    if (!sheet) throw new Error('Sheet Perangkat tidak ditemukan.');

    const tz = Session.getScriptTimeZone();
    const now = new Date();

    const values = rows.map(function(row, index) {
      const payload = normalizePerangkatPayload(row);
      validatePerangkatPayload(payload);

      return [
        payload.id || ('UPL-' + now.getTime() + '-' + index),
        payload.main_branch,
        payload.branch_office,
        payload.kode_branch,
        payload.nama_uker,
        payload.nama_perangkat,
        payload.serial_number,
        payload.merk,
        payload.model,
        payload.processor,
        payload.ram,
        payload.os,
        payload.tahun_penerimaan,
        payload.kondisi,
        payload.status,
        Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss')
      ];
    });

    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, values.length, values[0].length).setValues(values);

    return {
      success: true,
      message: values.length + ' data berhasil ditambahkan.'
    };
  } catch (error) {
    return {
      success: false,
      message: error.message
    };
  }
}