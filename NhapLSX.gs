/**
 * Nhập lệnh sản xuất từ file Excel trong thư mục Drive "LSX Mới"
 * Cần bật dịch vụ nâng cao: Drive API
 */
const LSX_CONFIG = {
  FOLDER_MOI: 'LSX Mới',
  FOLDER_DA_NHAP: 'LSX Đã nhập',
  FOLDER_LOI: 'LSX Lỗi'
};

/** Hàm chính, dùng cho trigger 15 phút, menu và nút "Nhập LSX" */
function importLSXFromFolder() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { imported: 0, errors: ['Đang có tiến trình khác chạy, thử lại sau.'] };
  }
  try {
    const folderMoi = getOrCreateFolder_(LSX_CONFIG.FOLDER_MOI);
    const folderDaNhap = getOrCreateFolder_(LSX_CONFIG.FOLDER_DA_NHAP);
    const folderLoi = getOrCreateFolder_(LSX_CONFIG.FOLDER_LOI);
    const files = folderMoi.getFiles();
    const summary = { imported: 0, errors: [] };

    while (files.hasNext()) {
      const file = files.next();
      const fileName = file.getName();
      const mimeType = file.getMimeType();
      const isExcel = /\.(xlsx|xls)$/i.test(fileName) ||
        mimeType === 'application/vnd.ms-excel' ||
        mimeType === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      // Bỏ qua file khóa tạm "~$..." mà Excel tạo khi đang mở trên máy tính
      if (!isExcel || fileName.indexOf('~$') === 0) continue;

      let tempId = null;
      try {
        tempId = convertExcelToTempSheet_(file);
        const record = extractLSXData_(SpreadsheetApp.openById(tempId), fileName);
        upsertDonHang_(record);
        SpreadsheetApp.flush();
        file.moveTo(folderDaNhap);
        summary.imported += 1;
      } catch (err) {
        const msg = err && err.message ? err.message : String(err);
        summary.errors.push(fileName + ': ' + msg);
        try {
          file.setDescription('Lỗi nhập LSX (' + now_() + '): ' + msg);
          file.moveTo(folderLoi);
        } catch (moveErr) {
          Logger.log('Không thể chuyển file lỗi ' + fileName + ': ' + moveErr);
        }
      } finally {
        if (tempId) {
          try { Drive.Files.remove(tempId); } catch (e) { Logger.log('Không xóa được file tạm ' + tempId + ': ' + e); }
        }
      }
    }
    Logger.log(JSON.stringify(summary));
    return summary;
  } finally {
    lock.releaseLock();
  }
}

function convertExcelToTempSheet_(file) {
  const blob = file.getBlob();
  const resource = { name: '[TEMP_IMPORT] ' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS };
  if (typeof Drive.Files.create === 'function') {
    return Drive.Files.create(resource, blob, { supportsAllDrives: true }).id;
  }
  return Drive.Files.insert({ title: resource.name, mimeType: resource.mimeType }, blob).id;
}

/** Đọc dữ liệu từ 2 sheet LENH SAN XUAT và NHAP TIEN DO (giữ đúng vị trí ô như bản cũ) */
function extractLSXData_(tempSS, fileName) {
  const sheetLSX = tempSS.getSheetByName('LENH SAN XUAT');
  const sheetTD = tempSS.getSheetByName('NHAP TIEN DO');
  if (!sheetLSX && !sheetTD) throw new Error('Thiếu cả 2 sheet LENH SAN XUAT và NHAP TIEN DO');

  const valLSX = sheetLSX ? sheetLSX.getDataRange().getValues() : [];
  const valTD = sheetTD ? sheetTD.getDataRange().getValues() : [];
  const cell = (grid, r, c) => (grid[r - 1] && grid[r - 1][c - 1] !== undefined ? grid[r - 1][c - 1] : '');

  let soLenhSX = str_(cell(valLSX, 2, 5));       // E2
  let soHD = str_(cell(valLSX, 2, 7));           // G2
  let tenKH = str_(cell(valLSX, 6, 2));          // B6
  let yeuCauKT = str_(cell(valLSX, 13, 6));      // F13
  const ngayGiao = cell(valLSX, 13, 2);          // B13
  const mayInLSX = str_(cell(valLSX, 30, 2));    // B30

  const baiIn = [];
  const mayText = [];
  for (let r = 1; r < valTD.length; r++) {
    const row = valTD[r];
    const maLSX = str_(row[0]);
    const sp = str_(row[3]);
    const sl = row[4];
    const dvt = str_(row[6]);
    const may = str_(row[8]);
    if (!soLenhSX && maLSX) soLenhSX = maLSX;
    if (!soHD) soHD = str_(row[1]);
    if (!tenKH) tenKH = str_(row[2]);
    if (!yeuCauKT) yeuCauKT = str_(row[7]);
    if (may && may !== '0') mayText.push(may);
    if (sp) baiIn.push(sp + quantity_(sl, dvt));
  }
  if (!baiIn.length) {
    for (let r = 8; r <= 10; r++) {
      const prefix = str_(cell(valLSX, r, 2));
      const name = str_(cell(valLSX, r, 3));
      if (name) baiIn.push((prefix ? prefix + ' ' : '') + name + quantity_(cell(valLSX, r, 9), str_(cell(valLSX, r, 11))));
    }
  }
  if (!soLenhSX) throw new Error('Không đọc được Số LSX từ file "' + fileName + '"');

  const rawMachine = mayText.length ? mayText.join(' + ') : mayInLSX;
  const machines = parseMachines_(rawMachine);
  return {
    SoLenhSX: soLenhSX, SoHD: soHD, TenKhachHang: tenKH, TenBaiIn: baiIn.join('; '),
    YeuCauKyThuat: yeuCauKT,
    MayIn: machines.length ? machines.join(' + ') : rawMachine,
    NgayGiaoHang: importDate_(ngayGiao)
  };
}

function quantity_(qty, unit) {
  if (qty === '' || qty === null || qty === undefined || isNaN(Number(qty))) return '';
  return ' (' + Number(qty).toLocaleString('vi-VN') + (unit ? ' ' + unit : '') + ')';
}

function importDate_(v) {
  if (typeof v === 'number' && v > 20000 && v < 90000) {
    const d = new Date(Math.round((v - 25569) * 86400000));
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate(), 12);
  }
  return v ? toDate_(v) : '';
}

/** Có Số LSX rồi thì cập nhật thông tin (giữ nguyên tiến độ), chưa có thì thêm dòng mới */
function upsertDonHang_(record) {
  const t = table_(SH.ORDERS);
  requireCols_(t, orderColumns_());
  const i = t.rows.findIndex(r => str_(r[t.col.SoLenhSX]) === record.SoLenhSX);
  if (i !== -1) {
    const changes = {};
    Object.keys(record).forEach(k => { if (record[k] !== '') changes[k] = record[k]; });
    writeCells_(t, i + 2, changes);
    return;
  }
  const row = Object.assign({ STT: nextStt_(t) }, record);
  STAGES.forEach(s => { row[s.key] = NOT_DONE; });
  parseMachines_(record.MayIn).forEach(m => { row['In_' + m] = NOT_DONE; });
  appendObject_(t, row);
}

function getOrCreateFolder_(name) {
  const folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}
