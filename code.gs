const DEFAULT_TEMPLATE_SHEET = 'Desember';
const CALC_SHEET_NAME = 'Calc_Data';
const DASHBOARD_SHEET_NAME = 'Dashboard';
const EVIDEN_FOLDER_NAME = 'Eviden Gangguan CSO';

function doGet() {
  const template = HtmlService.createTemplateFromFile('Index');
  template.spreadsheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();

  return template.evaluate()
    .setTitle('CSO Incident & Support Web App (2026)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Mengambil data KPI dan grafik dari tab Calc_Data untuk tampilan Dashboard
 */
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const calcSheet = ss.getSheetByName(CALC_SHEET_NAME);
  if (!calcSheet) {
    throw new Error('Tab "' + CALC_SHEET_NAME + '" tidak ditemukan.');
  }

  const dashSheet = ss.getSheetByName(DASHBOARD_SHEET_NAME);
  const title = dashSheet ? dashSheet.getRange('B2').getDisplayValue() : 'CSO Incident & Support Dashboard (2026)';
  const subtitle = dashSheet ? dashSheet.getRange('B3').getDisplayValue() : 'Operational Overview: Monthly Incident Trends, Issue Categories, TS Workload & CSO Impact';

  const kpiRaw = calcSheet.getRange('A2:B6').getDisplayValues();
  const kpis = kpiRaw
    .filter(row => row[0] !== '')
    .map(row => ({ label: row[0], value: row[1] }));

  const readTwoColTable = (rangeA1) => {
    const vals = calcSheet.getRange(rangeA1).getValues();
    return vals
      .filter(r => r[0] !== '' && r[0] !== null)
      .map(r => ({ label: String(r[0]), count: Number(r[1]) || 0 }));
  };

  const monthlyRaw = calcSheet.getRange('D2:F7').getValues();
  const monthly = monthlyRaw
    .filter(r => r[0] !== '' && r[0] !== null)
    .map(r => ({
      month: String(r[0]),
      total: Number(r[1]) || 0,
      resolved: Number(r[2]) || 0
    }));

  return {
    title,
    subtitle,
    kpis,
    monthly,
    categories: readTwoColTable('H2:I14'),
    tsWorkload: readTwoColTable('K2:L8'),
    csoImpact: readTwoColTable('N2:O10')
  };
}

/**
 * Mengambil daftar semua tab bulan (tab yang sel A1-nya berisi 'NO')
 */
function getMonthSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const monthSheets = [];

  sheets.forEach(sheet => {
    const a1 = sheet.getRange('A1').getValue().toString().trim().toUpperCase();
    if (a1 === 'NO') {
      monthSheets.push(sheet.getName());
    }
  });

  return monthSheets;
}

/**
 * Mengambil daftar pilihan dropdown dari tab yang dipilih (fallback ke Desember jika kosong)
 */
function getDropdownOptions(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName) || ss.getSheetByName(DEFAULT_TEMPLATE_SHEET);
  const templateSheet = ss.getSheetByName(DEFAULT_TEMPLATE_SHEET);

  if (!sheet) throw new Error('Sheet tidak ditemukan.');

  const getListFromCell = (targetSheet, a1Notation) => {
    if (!targetSheet) return [];
    const rule = targetSheet.getRange(a1Notation).getDataValidation();
    if (rule && rule.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
      return rule.getCriteriaValues()[0];
    }
    return [];
  };

  const getWithFallback = (a1Notation) => {
    const list = getListFromCell(sheet, a1Notation);
    return list.length > 0 ? list : getListFromCell(templateSheet, a1Notation);
  };

  return {
    namaCso: getWithFallback('B2'),
    jenisGangguan: getWithFallback('C2'),
    ts: getWithFallback('G2')
  };
}

/**
 * Membuat tab bulan baru dengan menduplikasi format dari tab Desember
 */
function buatBulanBaru(namaBulanBaru) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const cleanName = (namaBulanBaru || '').trim();
    if (!cleanName) {
      return { success: false, message: 'Nama bulan tidak boleh kosong.' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const existing = ss.getSheets().find(
      s => s.getName().toLowerCase() === cleanName.toLowerCase()
    );
    if (existing) {
      return { success: false, message: 'Tab "' + existing.getName() + '" sudah ada.' };
    }

    const template = ss.getSheetByName(DEFAULT_TEMPLATE_SHEET);
    if (!template) {
      return { success: false, message: 'Tab template "' + DEFAULT_TEMPLATE_SHEET + '" tidak ditemukan.' };
    }

    const newSheet = template.copyTo(ss);
    newSheet.setName(cleanName);

    ss.setActiveSheet(newSheet);
    ss.moveActiveSheet(1);

    // Kosongkan isi data pada kolom B sampai H mulai baris 2
    const maxRows = newSheet.getMaxRows();
    if (maxRows >= 2) {
      newSheet.getRange(2, 2, maxRows - 1, 7).clearContent();
    }

    return {
      success: true,
      newSheetName: cleanName,
      sheets: getMonthSheets(),
      message: 'Tab "' + cleanName + '" berhasil dibuat.'
    };
  } catch (err) {
    return { success: false, message: 'Gagal membuat tab baru: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Menyimpan file gambar base64 ke Google Drive dan mengembalikan URL file
 */
function saveEvidenToDrive(evidenObj, sheetName, nomorUrut, namaCso) {
  if (!evidenObj || !evidenObj.base64) return '';

  const folders = DriveApp.getFoldersByName(EVIDEN_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(EVIDEN_FOLDER_NAME);

  const mimeType = evidenObj.mimeType || 'image/jpeg';
  const ext = mimeType.includes('png') ? 'png' : 'jpg';
  const safeCso = (namaCso || 'CSO').replace(/[^a-zA-Z0-9_-]/g, '_');
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
  const fileName = `Eviden_${sheetName}_No${nomorUrut}_${safeCso}_${timestamp}.${ext}`;

  const decoded = Utilities.base64Decode(evidenObj.base64);
  const blob = Utilities.newBlob(decoded, mimeType, fileName);
  const file = folder.createFile(blob);

  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return file.getUrl();
}

/**
 * Menyimpan data dari form Web App ke baris kosong pertama pada tab bulan yang dipilih
 */
function simpanData(formData) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const targetSheetName = formData.sheetName || DEFAULT_TEMPLATE_SHEET;
    const sheet = ss.getSheetByName(targetSheetName);
    if (!sheet) throw new Error('Sheet "' + targetSheetName + '" tidak ditemukan.');

    const lastRow = sheet.getLastRow();
    let targetRow = -1;

    if (lastRow >= 2) {
      const colBValues = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
      for (let i = 0; i < colBValues.length; i++) {
        if (colBValues[i][0] === '' || colBValues[i][0] === null) {
          targetRow = i + 2;
          break;
        }
      }
    }

    let nomorUrut;
    if (targetRow === -1) {
      targetRow = lastRow + 1;
      const prevNo = targetRow > 2 ? Number(sheet.getRange(targetRow - 1, 1).getValue()) || 0 : 0;
      nomorUrut = prevNo + 1;
      sheet.getRange(targetRow, 1).setValue(nomorUrut);
    } else {
      nomorUrut = sheet.getRange(targetRow, 1).getValue();
    }

    const tanggalParts = formData.tanggal.split('-');
    const tanggalDate = new Date(
      Number(tanggalParts[0]),
      Number(tanggalParts[1]) - 1,
      Number(tanggalParts[2])
    );

    let evidenUrl = '';
    if (formData.eviden && formData.eviden.base64) {
      evidenUrl = saveEvidenToDrive(formData.eviden, targetSheetName, nomorUrut, formData.namaCso);
      if (sheet.getRange('H1').getValue() === '') {
        sheet.getRange('H1').setValue('EVIDEN / FOTO');
      }
    }

    const rowValues = [[
      formData.namaCso,
      formData.jenisGangguan,
      formData.detilGangguan,
      formData.penyelesaian,
      tanggalDate,
      formData.ts,
      evidenUrl
    ]];

    sheet.getRange(targetRow, 2, 1, 7).setValues(rowValues);
    sheet.getRange(targetRow, 6).setNumberFormat('yyyy-mm-dd');

    return {
      success: true,
      message: 'Data berhasil disimpan ke "' + targetSheetName + '" baris ' + targetRow + ' (No. ' + nomorUrut + ')' + (evidenUrl ? ' beserta foto eviden.' : '.')
    };
  } catch (err) {
    return {
      success: false,
      message: 'Gagal menyimpan data: ' + err.message
    };
  } finally {
    lock.releaseLock();
  }
}