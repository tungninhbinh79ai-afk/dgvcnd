/**
 * GOOGLE APPS SCRIPT (v15) — LƯU TRỮ DỮ LIỆU ĐÁNH GIÁ & ĐĂNG NHẬP ĐA THIẾT BỊ
 * TRƯỜNG THPT NGUYỄN DU, TỈNH NINH BÌNH (Theo QĐ 444/QĐ-THPTND)
 *
 * Tính năng:
 * 1. Sheet USERS_AUTH (EMAIL | PASSWORD | UPDATED_AT): Lưu tài khoản & mật khẩu độc lập,
 *    dùng LockService chống ghi đè — 1 tên đăng nhập + 1 mật khẩu dùng chung trên mọi thiết bị.
 * 2. Sheet KPI_RECORDS (RECORD_KEY | UPDATED_BY | UPDATED_AT | JSON_VALUE): Lưu phân mảnh
 *    theo từng hồ sơ viên chức/tổ/cấu hình (không bao giờ vượt giới hạn 50.000 ký tự/ô của Google Sheets
 *    và không ghi đè khi nhiều giáo viên chấm điểm cùng lúc).
 * 3. Sheet KPI_STATE_CHUNKS: Dự phòng lưu trọn gói chia mảnh 45.000 ký tự/ô.
 * 4. Google Drive: Tự động lưu tệp minh chứng vào thư mục riêng từng viên chức và trả link xem trực tiếp.
 */
const AUTH_SHEET_NAME = 'USERS_AUTH';
const RECORDS_SHEET_NAME = 'KPI_RECORDS';
const CHUNKS_SHEET_NAME = 'KPI_STATE_CHUNKS';
const DRIVE_ROOT_FOLDER_ID = '1GMFZOBshzZSNf8B-i73tasq_ykhlYdDw';
const DRIVE_ROOT_FOLDER_NAME = 'Minh chứng đánh giá viên chức - THPT Nguyễn Du';

const DANH_SACH_54_VIEN_CHUC = [
  'Nguyễn Thanh Tùng', 'Đỗ Văn Biền', 'Bùi Văn Trọng', 'Phạm Thị Thoa', 'Vũ Hùng Phấn',
  'Trần Thị Trang', 'Trần Thị Tươi', 'Phạm Thị Thùy Dương', 'Phùng Thị Thu Hiền', 'Nguyễn Thị Kim Ngân',
  'Tô Đức Anh', 'Trần Thị Diệu Linh', 'Cao Thị Nguyệt', 'Đoàn Văn Đối', 'Trần Đại An',
  'Hoàng Thị Ánh', 'Nguyễn Thị Bích', 'Nguyễn Thị Chầm', 'Nguyễn Thị Thu Cúc', 'Đoàn Đức Duy',
  'Đoàn Hương Giang', 'Đặng Thị Thu Hà', 'Mai Thị Thu Hằng', 'Nguyễn Thị Hồng Hạnh', 'Vũ Thị Hiên',
  'Nguyễn Hoàng Hiệu', 'Vũ Thị Hoa', 'Lê Thị Hoài', 'Nguyễn Thị Hoan', 'Đào Thị Huệ',
  'Phan Thị Huế', 'Đoàn Thị Hương', 'Vũ Thị Hường', 'Đào Thị Huyền', 'Lê Thị Lam',
  'Đặng Thị Linh', 'Mai Thị Lý', 'Phạm Thị Mai', 'Nguyễn Thị Nga', 'Nguyễn Thị Phương Ngân',
  'Phạm Thị Ánh Ngọc', 'Nguyễn Thị Thanh Ngọc', 'Vũ Ngọc Phan', 'Chu Quang Phát', 'Nguyễn Thế Phúc',
  'Trần Thị Phượng', 'Trần Thị Quý', 'Đỗ Đức Thái', 'Đoàn Văn Thắng', 'Đỗ Thị Thanh',
  'Lê Thị Thi', 'Ngô Thị Thư', 'Nguyễn Thị Thương', 'Nguyễn Thị Thanh Thủy'
];

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    }
  }
  return sh;
}

function nowVn_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss');
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- 1. XÁC THỰC ĐA THIẾT BỊ (SHEET USERS_AUTH) ----------
function readAuthMap_() {
  const sh = getOrCreateSheet_(AUTH_SHEET_NAME, ['EMAIL', 'PASSWORD', 'UPDATED_AT']);
  const data = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const em = String(data[i][0] || '').trim().toLowerCase();
    const pw = String(data[i][1] || '');
    if (em && pw) map[em] = pw;
  }
  return map;
}

function writeUserPassword_(email, password) {
  const em = String(email || '').trim().toLowerCase();
  if (!em || !password) return false;
  const sh = getOrCreateSheet_(AUTH_SHEET_NAME, ['EMAIL', 'PASSWORD', 'UPDATED_AT']);
  const data = sh.getDataRange().getValues();
  const ts = nowVn_();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0] || '').trim().toLowerCase() === em) {
      sh.getRange(i + 1, 2, 1, 2).setValues([[password, ts]]);
      return true;
    }
  }
  sh.appendRow([em, password, ts]);
  return true;
}

function deleteUserPassword_(email) {
  const em = String(email || '').trim().toLowerCase();
  if (!em) return false;
  const sh = getOrCreateSheet_(AUTH_SHEET_NAME, ['EMAIL', 'PASSWORD', 'UPDATED_AT']);
  const data = sh.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (String(data[i][0] || '').trim().toLowerCase() === em) {
      sh.deleteRow(i + 1);
    }
  }
  return true;
}

// ---------- 2. LƯU DỮ LIỆU ĐÁNH GIÁ (CHIA MẢNH + PHÂN BẢN GHI) ----------
function readStateChunks_() {
  const sh = getOrCreateSheet_(CHUNKS_SHEET_NAME, ['CHUNK_INDEX', 'JSON_PART']);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return null;
  const vals = sh.getRange(2, 2, lastRow - 1, 1).getValues();
  const joined = vals.map(r => String(r[0] || '')).join('');
  if (!joined) return null;
  try { return JSON.parse(joined); } catch (e) { return null; }
}

function writeStateChunks_(stateObj) {
  const sh = getOrCreateSheet_(CHUNKS_SHEET_NAME, ['CHUNK_INDEX', 'JSON_PART']);
  const raw = JSON.stringify(stateObj);
  const chunkSize = 45000;
  const rows = [];
  for (let i = 0; i < raw.length; i += chunkSize) {
    rows.push([rows.length + 1, raw.slice(i, i + chunkSize)]);
  }
  sh.clearContents();
  sh.getRange(1, 1, 1, 2).setValues([['CHUNK_INDEX', 'JSON_PART']]);
  if (rows.length > 0) {
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
  }
}

function readRecordsMap_() {
  const sh = getOrCreateSheet_(RECORDS_SHEET_NAME, ['RECORD_KEY', 'UPDATED_BY', 'UPDATED_AT', 'JSON_VALUE']);
  const data = sh.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0] || '').trim();
    const raw = String(data[i][3] || '');
    if (key && raw) {
      try { map[key] = JSON.parse(raw); } catch (e) {}
    }
  }
  return map;
}

function upsertRecordsBatch_(recordsMap, updatedBy) {
  const sh = getOrCreateSheet_(RECORDS_SHEET_NAME, ['RECORD_KEY', 'UPDATED_BY', 'UPDATED_AT', 'JSON_VALUE']);
  const data = sh.getDataRange().getValues();
  const rowMap = {};
  for (let i = 1; i < data.length; i++) {
    rowMap[String(data[i][0] || '').trim()] = i + 1;
  }
  const ts = nowVn_();
  const keys = Object.keys(recordsMap || {});
  keys.forEach(k => {
    const str = JSON.stringify(recordsMap[k]);
    if (str.length > 49000) return; // Tránh lỗi giới hạn ô 50.000 ký tự
    if (rowMap[k]) {
      sh.getRange(rowMap[k], 2, 1, 3).setValues([[updatedBy || 'User', ts, str]]);
    } else {
      sh.appendRow([k, updatedBy || 'User', ts, str]);
      rowMap[k] = sh.getLastRow();
    }
  });
}

// ---------- 3. LƯU MINH CHỨNG GOOGLE DRIVE ----------
function getOrCreateRootFolder_() {
  try {
    if (DRIVE_ROOT_FOLDER_ID) return DriveApp.getFolderById(DRIVE_ROOT_FOLDER_ID);
  } catch (e) {}
  const it = DriveApp.getFoldersByName(DRIVE_ROOT_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(DRIVE_ROOT_FOLDER_NAME);
}

function getOrCreateStaffFolder_(staffName) {
  const root = getOrCreateRootFolder_();
  const clean = String(staffName || 'Khac').replace(/[\\/:*?"<>|]/g, '_').trim();
  const it = root.getFoldersByName(clean);
  return it.hasNext() ? it.next() : root.createFolder(clean);
}

function khoiTaoTatCaThuMucVienChuc() {
  const root = getOrCreateRootFolder_();
  let created = 0, existing = 0;
  DANH_SACH_54_VIEN_CHUC.forEach(name => {
    const it = root.getFoldersByName(name);
    if (it.hasNext()) existing++;
    else { root.createFolder(name); created++; }
  });
  return { ok: true, rootName: root.getName(), created, existing };
}

// ---------- 4. API WEB APP (doGet & doPost) ----------
function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getAll';
    const passwords = readAuthMap_();
    if (action === 'getAuth' || action === 'ping') {
      return jsonOut_({ ok: true, serverTime: nowVn_(), passwords: passwords });
    }
    const stateObj = readStateChunks_();
    const records = readRecordsMap_();
    if (stateObj) {
      stateObj.passwords = Object.assign({}, stateObj.passwords || {}, passwords);
    }
    return jsonOut_({ ok: true, serverTime: nowVn_(), passwords: passwords, state: stateObj, records: records });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const payload = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');

    if (payload.action === 'setPassword') {
      const ok = writeUserPassword_(payload.email, payload.password);
      return jsonOut_({ ok: ok, serverTime: nowVn_() });
    }

    if (payload.action === 'resetPassword') {
      deleteUserPassword_(payload.email);
      return jsonOut_({ ok: true, serverTime: nowVn_() });
    }

    if (payload.action === 'saveBatch' && payload.records) {
      upsertRecordsBatch_(payload.records, payload.updatedBy || 'User');
      return jsonOut_({ ok: true, serverTime: nowVn_() });
    }

    if (payload.action === 'saveAll' && payload.state) {
      // Đồng bộ mật khẩu vào USERS_AUTH (không bao giờ xóa mất mật khẩu người khác)
      const pws = payload.state.passwords || {};
      const existingAuth = readAuthMap_();
      Object.keys(pws).forEach(em => {
        if (pws[em] && !existingAuth[em.toLowerCase()]) {
          writeUserPassword_(em, pws[em]);
        }
      });
      writeStateChunks_(payload.state);
      if (payload.records) {
        upsertRecordsBatch_(payload.records, payload.updatedBy || 'User');
      }
      return jsonOut_({ ok: true, serverTime: nowVn_() });
    }

    if (payload.action === 'uploadEvidence') {
      const staffFolder = getOrCreateStaffFolder_(payload.staffName);
      const bytes = Utilities.base64Decode(payload.base64 || '');
      const blob = Utilities.newBlob(bytes, payload.mimeType || 'application/octet-stream', payload.fileName || 'minh_chung');
      const file = staffFolder.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (permErr) {}
      return jsonOut_({ ok: true, fileName: file.getName(), fileUrl: file.getUrl(), folderName: staffFolder.getName() });
    }

    return jsonOut_({ ok: false, error: 'Invalid action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
