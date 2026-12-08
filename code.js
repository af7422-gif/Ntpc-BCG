function triggerAuth() {
  MailApp.sendEmail("test@example.com", "test", "test");
}
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('新北市卡介苗工作人員查詢系統')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function normalizeText(value) {
  return String(value || '').replace(/\s+/g, '').trim();
}

function normalizeIdentityNumber(value) {
  return String(value || '').replace(/\s+/g, '').toUpperCase();
}

let cachedSpreadsheetTimeZone = '';

function getSpreadsheetTimeZone() {
  if (!cachedSpreadsheetTimeZone) {
    cachedSpreadsheetTimeZone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || 'Asia/Taipei';
  }
  return cachedSpreadsheetTimeZone;
}

function normalizeDateValue(value) {
  if (!value) return '';
  if (typeof value === 'string') {
    const dateText = value.trim();
    if (/^\d{4}-\d{2}-\d{2}$/.test(dateText)) return dateText;
  }
  if (value instanceof Date) {
    return Utilities.formatDate(value, getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  const date = new Date(value);
  if (!isNaN(date.getTime())) {
    return Utilities.formatDate(date, getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  return String(value).trim();
}

function toRocYearFromDateValue(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  if (isNaN(date.getTime())) return '';
  return String(Number(Utilities.formatDate(date, 'Asia/Taipei', 'yyyy')) - 1911);
}

function toGregorianYearFromDateValue(value) {
  if (!value) return '';
  const date = value instanceof Date ? value : new Date(value);
  if (isNaN(date.getTime())) return '';
  return Utilities.formatDate(date, 'Asia/Taipei', 'yyyy');
}

function toGregorianYear(value) {
  const yearText = String(value == null ? '' : value).trim();
  const match = yearText.match(/^(?:民國\s*)?(\d{1,4})(?:年)?$/);
  if (!match) return yearText;
  const year = Number(match[1]);
  return String(year > 0 && year < 1911 ? year + 1911 : year);
}

function toRocYear(value) {
  const gregorianYear = Number(toGregorianYear(value));
  return Number.isInteger(gregorianYear) && gregorianYear > 1911
    ? String(gregorianYear - 1911)
    : String(value == null ? '' : value).trim();
}

function maskIdentityNumber(value) {
  const identityNumber = String(value || '').trim();
  if (!identityNumber) return '';
  if (identityNumber.length < 5) return '*'.repeat(identityNumber.length);
  return `${identityNumber.slice(0, 3)}*****${identityNumber.slice(-2)}`;
}

function normalizeUnit(value) {
  return String(value || '').replace(/\s+/g, '').trim();
}

function isValidTesterSession(testToken) {
  if (!testToken) return false;
  return CacheService.getScriptCache().get(`tester:${testToken}`) === '1';
}

function revokeTesterSession(testToken) {
  if (testToken) CacheService.getScriptCache().remove(`tester:${testToken}`);
}

function getUserAccessProfile(searchName, searchBirthday, testToken) {
  if (isValidTesterSession(testToken)) {
    return { role: 'superAdmin', unit: '全部單位', isSuperAdmin: true, isTester: true };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const profileSheet = ss.getSheetByName('權限管理') || ss.getSheetByName('UserAccess') || ss.getSheetByName('使用者權限');
  const staffSheet = ss.getSheetByName('新北市在職清冊');
  if (!staffSheet) {
    return { role: 'user', unit: '', isSuperAdmin: false, error: 'SHEET_NOT_FOUND' };
  }

  const nameKey = normalizeText(searchName);
  const birthdayKey = normalizeDateValue(searchBirthday);

  if (profileSheet) {
    const lastRow = profileSheet.getLastRow();
    if (lastRow >= 2) {
      const headers = profileSheet.getRange(1, 1, 1, profileSheet.getLastColumn()).getValues()[0];
      const data = profileSheet.getRange(2, 1, lastRow - 1, headers.length).getValues();

      const nameIdx = headers.indexOf('姓名');
      const bdayIdx = headers.indexOf('生日');
      const unitIdx = headers.indexOf('服務單位');
      const activeIdx = headers.indexOf('啟用狀態');

      for (let i = 0; i < data.length; i++) {
        const rowName = normalizeText(data[i][nameIdx]);
        const rowBirthday = normalizeDateValue(data[i][bdayIdx]);
        const rowActive = String(data[i][activeIdx] || '').trim();

        if (rowName === nameKey && rowBirthday === birthdayKey) {
          const unit = String(data[i][unitIdx] || '').trim();
          const isActive = activeIdx === -1 || rowActive === '' || rowActive === '啟用' || rowActive === 'Y' || rowActive === '是';

          if (!isActive) {
            return { role: 'user', unit: unit || '', isSuperAdmin: false, error: 'ACCOUNT_DISABLED' };
          }

          return {
            role: 'user',
            unit: unit || '',
            isSuperAdmin: false,
            name: searchName,
            birthday: searchBirthday
          };
        }
      }
    }
  }

  const headers = staffSheet.getRange(2, 1, 1, staffSheet.getLastColumn()).getValues()[0];
  const data = staffSheet.getRange(3, 1, staffSheet.getLastRow() - 2, headers.length).getValues();
  const nameIdx = headers.indexOf('姓名');
  const bdayIdx = headers.indexOf('生日');
  const unitIdx = headers.indexOf('服務單位');

  for (let i = 0; i < data.length; i++) {
    const rowName = normalizeText(data[i][nameIdx]);
    const rowBirthday = normalizeDateValue(data[i][bdayIdx]);
    if (rowName === nameKey && rowBirthday === birthdayKey) {
      const unit = String(data[i][unitIdx] || '').trim();
      return {
        role: 'user',
        unit: unit || '',
        isSuperAdmin: false,
        name: searchName,
        birthday: searchBirthday
      };
    }
  }

  return { role: 'user', unit: '', isSuperAdmin: false, error: 'NOT_FOUND' };
}

function getUserAccessProfileByIdentity(searchName, identityNumber) {
  const nameKey = normalizeText(searchName);
  const identityKey = normalizeIdentityNumber(identityNumber);
  if (!nameKey || !identityKey) return { role: 'user', unit: '', isSuperAdmin: false, error: 'NOT_FOUND' };

  const staffSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('新北市在職清冊');
  if (!staffSheet || staffSheet.getLastRow() < 3) {
    return { role: 'user', unit: '', isSuperAdmin: false, error: 'SHEET_NOT_FOUND' };
  }
  const headers = staffSheet.getRange(2, 1, 1, staffSheet.getLastColumn()).getValues()[0];
  const nameIdx = headers.indexOf('姓名');
  const birthdayIdx = headers.indexOf('生日');
  const identityIdx = headers.findIndex(header => ['身分證號', '身分證字號'].includes(String(header || '').trim()));
  if ([nameIdx, birthdayIdx, identityIdx].includes(-1)) {
    return { role: 'user', unit: '', isSuperAdmin: false, error: 'IDENTITY_FIELD_NOT_FOUND' };
  }

  const data = staffSheet.getRange(3, 1, staffSheet.getLastRow() - 2, headers.length).getValues();
  const matchingRow = data.find(row =>
    normalizeText(row[nameIdx]) === nameKey &&
    normalizeIdentityNumber(row[identityIdx]) === identityKey
  );
  if (!matchingRow) return { role: 'user', unit: '', isSuperAdmin: false, error: 'NOT_FOUND' };

  const birthday = normalizeDateValue(matchingRow[birthdayIdx]);
  if (!birthday) return { role: 'user', unit: '', isSuperAdmin: false, error: 'NOT_FOUND' };
  const access = getUserAccessProfile(searchName, birthday);
  if (access.error) return access;
  return { ...access, name: String(searchName || '').trim(), birthday };
}

function getTesterStaffCandidates() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('新北市在職清冊');
  if (!sheet || sheet.getLastRow() < 3) return { error: 'SHEET_NOT_FOUND' };

  const headers = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
  const data = sheet.getRange(3, 1, sheet.getLastRow() - 2, headers.length).getValues();
  const nameIdx = headers.indexOf('姓名');
  const unitIdx = headers.indexOf('服務單位');
  if (unitIdx === -1) return { error: 'SHEET_NOT_FOUND' };

  const candidates = data.reduce((list, row, index) => {
    if (normalizeUnit(row[unitIdx]) !== '測試單位') return list;
    list.push({
      rowNumber: index + 3,
      name: nameIdx === -1 || !String(row[nameIdx] || '').trim()
        ? `測試人員（第 ${index + 3} 列）`
        : String(row[nameIdx]).trim(),
      unit: String(row[unitIdx] || '').trim()
    });
    return list;
  }, []);
  return { sheet, headers, data, nameIdx, birthdayIdx: headers.indexOf('生日'), candidates };
}

function getTesterLoginCandidates(password) {
  if (String(password || '') !== '1971') {
    return { error: 'INVALID_TESTER_PASSWORD' };
  }

  const result = getTesterStaffCandidates();
  if (result.error) return result;
  if (!result.candidates.length) return { error: 'NO_TEST_STAFF' };
  return { candidates: result.candidates };
}

function getTesterLoginProfile(password, selectedRowNumber) {
  if (String(password || '') !== '1971') {
    return { error: 'INVALID_TESTER_PASSWORD' };
  }
  const rowNumber = Number(selectedRowNumber);
  if (!Number.isInteger(rowNumber) || rowNumber < 3) return { error: 'TEST_STAFF_NOT_FOUND' };

  const result = getTesterStaffCandidates();
  if (result.error) return result;
  const candidate = result.candidates.find(item => item.rowNumber === rowNumber);
  if (!candidate) return { error: 'TEST_STAFF_NOT_FOUND' };
  const row = result.data[rowNumber - 3];
  const testToken = Utilities.getUuid();
  CacheService.getScriptCache().put(`tester:${testToken}`, '1', 21600);
  return {
    role: 'superAdmin',
    unit: '全部單位',
    isSuperAdmin: true,
    isTester: true,
    testToken,
    name: candidate.name,
    birthday: result.birthdayIdx === -1 ? '' : normalizeDateValue(row[result.birthdayIdx])
  };
}

//查詢當年度參訓成績
function searchAnnualResults(searchName, searchBirthday) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("新北市在職清冊"); 
  
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  
  const headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  const nameIdx = headers.indexOf("姓名");
  const bdayIdx = headers.indexOf("生日");
  
  if (nameIdx === -1 || bdayIdx === -1) return { error: "找不到姓名或生日欄位" };
  const rowCount = lastRow - 2;
  if (rowCount <= 0) return null;

  const names = sheet.getRange(3, nameIdx + 1, rowCount, 1).getValues();
  const birthdays = sheet.getRange(3, bdayIdx + 1, rowCount, 1).getValues();

  // 2. 尋找符合的資料行索引
  let matchedRow = -1;
  for (let i = 0; i < rowCount; i++) {
    if (normalizeText(names[i][0]) === normalizeText(searchName) &&
        normalizeDateValue(birthdays[i][0]) === normalizeDateValue(searchBirthday)) {
      matchedRow = i + 3;
      break;
    }
  }

  // 找不到人員回傳 null
  if (matchedRow === -1) return null;

  const rowRange = sheet.getRange(matchedRow, 1, 1, lastCol);
  const rowData = rowRange.getValues()[0];
  const rowColors = rowRange.getFontColors()[0];
  
  // 3. 修改輔助函式：現在同時回傳「值」與「顏色」
  const getValueAndColor = (colName) => {
    const idx = headers.indexOf(colName);
    if (idx !== -1 && rowData[idx] !== "") {
      return { 
        val: rowData[idx], 
        color: rowColors[idx] // 將對應的顏色一併存入
      };
    }
    return { val: null, color: "" };
  };

  // 將資料分好類別回傳給前端
  return {
    master: {
      read: getValueAndColor("師資統合-判讀成績"),
      inject: getValueAndColor("師資統合-皮內注射技術成績"),
      pass: getValueAndColor("師資統合-是否合格")
    },
    seed: {
      written: getValueAndColor("種子師資-筆試"),
      teaching: getValueAndColor("種子師資-教學評量"),
      total: getValueAndColor("種子師資-總成績"),
      pass: getValueAndColor("種子師資-是否合格")
    },
    skill: {
      read: getValueAndColor("技術評價-判讀成績"),
      readMakeup: getValueAndColor("技術評價-判讀成績（補考）"),
      inject: getValueAndColor("技術評價-皮內注射技術成績"),
      injectMakeup: getValueAndColor("技術評價-皮內注射技術成績（補考）"),
      pass: getValueAndColor("技術評價-是否合格")
    }
  };
}

function searchData(searchName, searchBirthday, testToken) {
  const access = getUserAccessProfile(searchName, searchBirthday, testToken);
  if (access.error) return { error: access.error };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("新北市在職清冊");

  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();

  const headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  const dataRange = sheet.getRange(3, 1, lastRow - 2, lastCol);
  const dataValues = dataRange.getValues();
  const dataColors = dataRange.getFontColors();

  const displayOrder = [
    "師資統合獲證年度",
    "種子師資獲證年度",
    "最近一次帶初訓日",
    "師資年限",
    "技術評價獲證年度",
    "初訓獲證年度",
    "施打年限",
    "檢核",
    "建議參訓項目"
  ];

  const nameIdx = headers.indexOf("姓名");
  const bdayIdx = headers.indexOf("生日");

  if (nameIdx === -1 || bdayIdx === -1) return { error: "找不到姓名或生日欄位" };

  let rowIndex = -1;
  for (let i = 0; i < dataValues.length; i++) {
    const rowName = normalizeText(dataValues[i][nameIdx]);
    const rowBday = normalizeDateValue(dataValues[i][bdayIdx]);

    if (rowName === normalizeText(searchName) && rowBday === normalizeDateValue(searchBirthday)) {
      rowIndex = i;
      break;
    }
  }

  if (rowIndex === -1) return null;

  let output = [];
  displayOrder.forEach(field => {
    const colIdx = headers.indexOf(field);
    if (colIdx !== -1) {
      let value = dataValues[rowIndex][colIdx];
      if (value instanceof Date) {
        value = Utilities.formatDate(value, "GMT+8", "yyyy-MM-dd");
      }
      output.push({
        label: field,
        value: value || "",
        color: dataColors[rowIndex][colIdx]
      });
    }
  });

  return output;
}

  function getUnitStaffList(searchName, searchBirthday, testToken) {
    const access = getUserAccessProfile(searchName, searchBirthday, testToken);
    if (access.error) return { error: access.error };

    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName("新北市在職清冊");
    const headers = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
    const data = sheet.getRange(3, 1, sheet.getLastRow() - 2, headers.length).getValues();

    const nameIdx = headers.indexOf("姓名");
    const bdayIdx = headers.indexOf("生日");
    const unitIdx = headers.indexOf("服務單位");
    const activeIdx = headers.indexOf("目前是否執行業務");

    const ownRowIndex = data.findIndex(row =>
      nameIdx !== -1 && bdayIdx !== -1 &&
      normalizeText(row[nameIdx]) === normalizeText(searchName) &&
      normalizeDateValue(row[bdayIdx]) === normalizeDateValue(searchBirthday)
    );

    if (!access.isSuperAdmin && ownRowIndex === -1) return { error: "NOT_FOUND" };

    const row = ownRowIndex === -1 ? null : data[ownRowIndex];
    const unit = row && unitIdx !== -1 ? String(row[unitIdx] || '').trim() : '';
    const isActive = row && activeIdx !== -1 ? String(row[activeIdx] || '').trim() : '';

    const identityIdx = headers.findIndex(header => ["身分證號", "身分證字號"].includes(header));
    const visibleRows = access.isSuperAdmin
      ? data
      : isActive === "否"
        ? [row]
        : data.filter((staffRow, index) =>
            index === ownRowIndex ||
            (unit && normalizeUnit(staffRow[unitIdx]) === normalizeUnit(unit))
          );
    const result = visibleRows.map(staffRow => {
      const obj = {};
      headers.forEach((header, index) => {
        let value = staffRow[index];
        if (value instanceof Date) {
          value = Utilities.formatDate(value, "GMT+8", "yyyy-MM-dd");
        }
        if (!access.isSuperAdmin && index === identityIdx) {
          value = staffRow === row ? value : "";
        }
        obj[header] = value;
      });
      return obj;
    });

    return { unit: access.isSuperAdmin ? '全部單位' : unit, list: result, role: access.role, isSuperAdmin: access.isSuperAdmin };
  }

function bulkUpdateStaffFromExcel(sourceHeaders, sourceRows, testToken) {
  if (!isValidTesterSession(testToken)) {
    throw new Error("只有 Super Admin 可以批次更新名冊。");
  }
  if (!Array.isArray(sourceHeaders) || !Array.isArray(sourceRows) || !sourceRows.length) {
    throw new Error("Excel 資料格式不正確或沒有資料列。");
  }

  const normalizeHeader = value => String(value || '').replace(/\s+/g, '').toLowerCase();
  const identityHeaders = new Set(["身分證字號", "身分證號"]);
  const formulaHeaders = new Set([
    "師資獲證年度", "師資年限", "施打年限", "師資",
    "參加下屆師統資格", "檢核", "師資統合", "技術評價",
    "種子師資", "初訓", "建議參訓項目"
  ]);
  const blankOverwriteHeaders = new Set(["補考備註"]);
  const headers = sourceHeaders.map(header => String(header || '').trim());
  const normalizedHeaders = headers.map(normalizeHeader);
  const identitySourceIndex = normalizedHeaders.findIndex(header => identityHeaders.has(header));
  if (identitySourceIndex === -1) {
    throw new Error("Excel 第 1 列找不到「身分證字號」欄位。");
  }

  const seenSourceHeaders = new Set();
  normalizedHeaders.forEach((header, index) => {
    if (!header) return;
    if (seenSourceHeaders.has(header)) {
      throw new Error(`Excel 第 1 列有重複標題：「${headers[index]}」。`);
    }
    seenSourceHeaders.add(header);
  });
  if (sourceRows.some(row => !Array.isArray(row) || row.length > headers.length)) {
    throw new Error("Excel 資料列格式不正確。");
  }
  const records = sourceRows.filter(row =>
    row.some(value => String(value == null ? '' : value).trim() !== '')
  );
  if (!records.length) throw new Error("Excel 中沒有可更新的資料列。");
  const failureRows = [];
  const recordEntries = records.map((row, index) => ({
    row,
    sheetRow: index + 2,
    identity: normalizeIdentityNumber(row[identitySourceIndex])
  }));
  const identityCounts = new Map();
  recordEntries.forEach(({ identity }) => {
    if (identity) identityCounts.set(identity, (identityCounts.get(identity) || 0) + 1);
  });
  const validEntries = recordEntries.filter(entry => {
    if (!entry.identity) {
      failureRows.push({ row: entry.sheetRow, reason: "缺少身分證字號" });
      return false;
    }
    if (identityCounts.get(entry.identity) > 1) {
      failureRows.push({ row: entry.sheetRow, reason: "Excel 中身分證字號重複" });
      return false;
    }
    return true;
  });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error("名冊目前正在更新，請稍後再試。");
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("新北市在職清冊");
    if (!sheet) throw new Error("找不到「新北市在職清冊」工作表。");
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    if (lastRow < 3 || lastColumn < 1) throw new Error("清冊中沒有可更新的工作人員資料。");

    const destinationHeaders = sheet.getRange(2, 1, 1, lastColumn).getValues()[0];
    const destinationIdentityIndex = destinationHeaders.findIndex(header =>
      identityHeaders.has(normalizeHeader(header))
    );
    if (destinationIdentityIndex === -1) {
      throw new Error("後端工作表第 2 列找不到「身分證字號」欄位。");
    }

    const formulaColumns = [];
    destinationHeaders.forEach((header, index) => {
      if (!formulaHeaders.has(normalizeHeader(header))) return;
      if (!sheet.getRange(3, index + 1).getFormula()) {
        throw new Error(`「${String(header).trim()}」第 3 列沒有公式，無法向下填滿。`);
      }
      formulaColumns.push({ column: index + 1 });
    });

    const destinationColumnByHeader = new Map();
    destinationHeaders.forEach((header, index) => {
      const normalizedHeader = normalizeHeader(header);
      if (!normalizedHeader) return;
      if (destinationColumnByHeader.has(normalizedHeader)) {
        destinationColumnByHeader.set(normalizedHeader, null);
      } else {
        destinationColumnByHeader.set(normalizedHeader, index);
      }
    });
    const ignoredHeaders = [];
    const writableMappings = [];
    normalizedHeaders.forEach((header, sourceIndex) => {
      if (!header || identityHeaders.has(header)) return;
      const destinationIndex = destinationColumnByHeader.get(header);
      if (destinationIndex == null || formulaHeaders.has(normalizeHeader(destinationHeaders[destinationIndex]))) {
        ignoredHeaders.push(headers[sourceIndex]);
        return;
      }
      writableMappings.push({ sourceIndex, destinationIndex });
    });
    const data = sheet.getRange(3, 1, lastRow - 2, lastColumn).getValues();
    const destinationRowsByIdentity = new Map();
    data.forEach((row, index) => {
      const identity = normalizeIdentityNumber(row[destinationIdentityIndex]);
      if (!identity) return;
      if (!destinationRowsByIdentity.has(identity)) destinationRowsByIdentity.set(identity, []);
      destinationRowsByIdentity.get(identity).push(index + 3);
    });
    const eligibleEntries = validEntries.filter(entry => {
      if ((destinationRowsByIdentity.get(entry.identity) || []).length > 1) {
        failureRows.push({ row: entry.sheetRow, reason: "後端清冊有重複的身分證字號" });
        return false;
      }
      return true;
    });

    const valuesByColumn = new Map();
    const newRows = [];
    let updatedRows = 0;
    eligibleEntries.forEach(({ row, identity }) => {
      const matches = destinationRowsByIdentity.get(identity) || [];
      if (!matches.length) {
        const newRow = Array(lastColumn).fill('');
        newRow[destinationIdentityIndex] = identity;
        writableMappings.forEach(mapping => {
          const value = row[mapping.sourceIndex] == null ? '' : row[mapping.sourceIndex];
          if (typeof value === 'string' && !value.trim()) return;
          newRow[mapping.destinationIndex] =
            typeof value === 'string' && /^[=+\-@]/.test(value) ? `'${value}` : value;
        });
        newRows.push(newRow);
        return;
      }
      updatedRows++;
      writableMappings.forEach(mapping => {
        const value = row[mapping.sourceIndex] == null ? '' : row[mapping.sourceIndex];
        const isBlank = typeof value === 'string' && !value.trim();
        if (isBlank && !blankOverwriteHeaders.has(normalizedHeaders[mapping.sourceIndex])) return;
        const safeValue = isBlank ? '' : typeof value === 'string' && /^[=+\-@]/.test(value) ? `'${value}` : value;
        if (!valuesByColumn.has(mapping.destinationIndex)) valuesByColumn.set(mapping.destinationIndex, []);
        valuesByColumn.get(mapping.destinationIndex).push({
          rowNumber: matches[0],
          value: safeValue
        });
      });
    });

    valuesByColumn.forEach((updates, destinationIndex) => {
      updates.sort((left, right) => left.rowNumber - right.rowNumber);
      let group = [];
      const writeGroup = () => {
        if (!group.length) return;
        sheet.getRange(group[0].rowNumber, destinationIndex + 1, group.length, 1)
          .setValues(group.map(update => [update.value]));
        group = [];
      };
      updates.forEach(update => {
        if (group.length && update.rowNumber !== group[group.length - 1].rowNumber + 1) writeGroup();
        group.push(update);
      });
      writeGroup();
    });

    const lastRosterRow = data.reduce((lastRowWithIdentity, row, index) =>
      normalizeIdentityNumber(row[destinationIdentityIndex]) ? index + 3 : lastRowWithIdentity
    , 2);
    let firstNewRow = Math.max(lastRow, lastRosterRow) + 1;
    if (newRows.length) {
      const requiredLastRow = firstNewRow + newRows.length - 1;
      if (requiredLastRow > sheet.getMaxRows()) {
        sheet.insertRowsAfter(sheet.getMaxRows(), requiredLastRow - sheet.getMaxRows());
      }
      sheet.getRange(firstNewRow, 1, newRows.length, lastColumn).setValues(newRows);
    }
    const finalRosterRow = newRows.length ? firstNewRow + newRows.length - 1 : lastRosterRow;
    if (finalRosterRow > 3) {
      formulaColumns.forEach(({ column }) => {
        sheet.getRange(3, column).copyTo(
          sheet.getRange(4, column, finalRosterRow - 3, 1),
          SpreadsheetApp.CopyPasteType.PASTE_FORMULA,
          false
        );
      });
    }
    SpreadsheetApp.flush();
    return {
      updatedRows,
      addedRows: newRows.length,
      failedCount: failureRows.length,
      failedRows: failureRows,
      ignoredHeaders,
      formulaColumnsFilled: formulaColumns.length
    };
  } finally {
    lock.releaseLock();
  }
}

  function getTrainingRegistrationStaffRecord(searchName, searchBirthday, testToken) {
    const access = getUserAccessProfile(searchName, searchBirthday, testToken);
    if (access.error) return { error: access.error };

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('新北市在職清冊');
    if (!sheet || sheet.getLastRow() < 3) return { error: 'NOT_FOUND' };

    const headers = sheet.getRange(2, 1, 1, sheet.getLastColumn()).getValues()[0];
    const data = sheet.getRange(3, 1, sheet.getLastRow() - 2, headers.length).getValues();
    const nameIdx = headers.indexOf('姓名');
    const birthdayIdx = headers.indexOf('生日');
    if (nameIdx === -1 || birthdayIdx === -1) return { error: 'SHEET_NOT_FOUND' };

    const row = data.find(staffRow =>
      normalizeText(staffRow[nameIdx]) === normalizeText(searchName) &&
      normalizeDateValue(staffRow[birthdayIdx]) === normalizeDateValue(searchBirthday)
    );
    return row ? { headers, row } : { error: 'NOT_FOUND' };
  }

  function getOwnTrainingRegistrationProfile(searchName, searchBirthday, testToken) {
    const record = getTrainingRegistrationStaffRecord(searchName, searchBirthday, testToken);
    if (record.error) return record;

    const settingsResult = getSettingsMap();
    const headerIndex = name => record.headers.findIndex(header =>
      String(header || '').trim().toLowerCase().replace(/[^a-z]/g, '') === name
    );
    const identityIndex = record.headers.findIndex(header => ['身分證號', '身分證字號'].includes(String(header || '').trim()));
    const value = index => {
      const field = index < 0 ? '' : record.row[index];
      return field instanceof Date ? Utilities.formatDate(field, 'GMT+8', 'yyyy-MM-dd') : String(field || '').trim();
    };
    return {
      unit: value(record.headers.indexOf('服務單位')),
      name: value(record.headers.indexOf('姓名')),
      birthday: value(record.headers.indexOf('生日')),
      identityNumber: value(identityIndex),
      phone: value(record.headers.indexOf('聯絡電話')),
      email: value(headerIndex('email')),
      initialTrainingYear: toRocYear(value(record.headers.indexOf('初訓獲證年度'))),
      masterInstructorYear: toRocYear(value(record.headers.indexOf('師資統合獲證年度'))),
      seedInstructorYear: toRocYear(value(record.headers.indexOf('種子師資獲證年度'))),
      skillEvaluationYear: toRocYear(value(record.headers.indexOf('技術評價獲證年度'))),
      latestTrainingYear: toRocYearFromDateValue(record.row[record.headers.indexOf('最近一次帶初訓日')]),
      check: value(record.headers.indexOf('檢核')),
      recommendations: value(record.headers.indexOf('建議參訓項目')),
      registrationWindow: settingsResult.error
        ? { open: false, error: settingsResult.error }
        : getFormDateRange(settingsResult.values, '報名年度訓練起日', '報名年度訓練迄日')
    };
  }

  function getSettingsMap() {
    const settingsSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('設定');
    if (!settingsSheet || settingsSheet.getLastRow() < 1 || settingsSheet.getLastColumn() < 2) {
      return { error: 'SETTINGS_NOT_FOUND' };
    }
    const settingsRows = settingsSheet.getRange(1, 1, settingsSheet.getLastRow(), 2).getValues();
    const values = new Map(settingsRows.map(([name, value]) => [
      String(name || '').trim(),
      value instanceof Date ? Utilities.formatDate(value, 'Asia/Taipei', 'yyyy-MM-dd') : String(value || '').trim()
    ]));
    return { values };
  }

  function getFormDateRange(settings, startSetting, endSetting) {
    const startValue = settings.get(startSetting) || '';
    const endValue = settings.get(endSetting) || '';
    const missingSettings = [
      !startValue && startSetting,
      !endValue && endSetting
    ].filter(Boolean);
    if (missingSettings.length) return { open: false, error: 'SETTINGS_FIELDS_MISSING', missingSettings };

    const startDate = normalizeDateValue(startValue);
    const endDate = normalizeDateValue(endValue);
    const isValidDate = value => {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
      const [year, month, day] = value.split('-').map(Number);
      const date = new Date(Date.UTC(year, month - 1, day));
      return date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day;
    };
    if (!isValidDate(startDate) || !isValidDate(endDate) || startDate > endDate) {
      return { open: false, error: 'SETTINGS_DATE_RANGE_INVALID' };
    }

    const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
    return {
      open: startDate <= today && today <= endDate,
      status: today < startDate ? 'NOT_STARTED' : today > endDate ? 'ENDED' : 'OPEN',
      startDate,
      endDate
    };
  }

  function requireOpenFormDateRange(settings, startSetting, endSetting, formName) {
    const range = getFormDateRange(settings, startSetting, endSetting);
    if (range.error === 'SETTINGS_NOT_FOUND') {
      throw new Error('找不到「設定」工作表，無法確認表單開放期間。');
    }
    if (range.error === 'SETTINGS_FIELDS_MISSING') {
      throw new Error(`「設定」工作表缺少欄位：${range.missingSettings.join('、')}，無法提交${formName}。`);
    }
    if (range.error) {
      throw new Error(`「設定」工作表中的${formName}日期區間無效，請聯絡系統管理人員。`);
    }
    if (!range.open) {
      throw new Error(`${formName}目前未開放（開放期間：${range.startDate} 至 ${range.endDate}）。`);
    }
    return range;
  }

  function getAssistedTrainingSurveyProfile(searchName, searchBirthday, testToken) {
    const record = getTrainingRegistrationStaffRecord(searchName, searchBirthday, testToken);
    if (record.error) return record;

    const headerIndex = name => record.headers.indexOf(name);
    const fieldValue = name => {
      const index = headerIndex(name);
      if (index < 0) return '';
      const value = record.row[index];
      return value instanceof Date ? Utilities.formatDate(value, 'Asia/Taipei', 'yyyy-MM-dd') : String(value || '').trim();
    };
    if (headerIndex('目前是否執行業務') < 0 || headerIndex('師資') < 0) {
      return { error: 'STAFF_FIELDS_NOT_FOUND' };
    }
    const eligible = fieldValue('目前是否執行業務') === '是' && fieldValue('師資') === '◯';
    if (!eligible) return { eligible: false };

    const settingsResult = getSettingsMap();
    if (settingsResult.error) return { eligible: true, error: settingsResult.error };
    const settingsMap = settingsResult.values;
    const settingValue = name => {
      return settingsMap.get(name) || '';
    };
    const settings = {
      firstBatch: settingValue('第一梯次'),
      secondBatch: settingValue('第二梯次'),
      firstDemo: settingValue('第一梯回覆示教'),
      secondDemo: settingValue('第二梯回覆示教')
    };
    const missingSettings = [
      ['第一梯次', settings.firstBatch],
      ['第二梯次', settings.secondBatch],
      ['第一梯回覆示教', settings.firstDemo],
      ['第二梯回覆示教', settings.secondDemo],
      ['協助初訓調查起日', settingValue('協助初訓調查起日')],
      ['協助初訓調查迄日', settingValue('協助初訓調查迄日')]
    ].filter(([, value]) => !value).map(([name]) => name);
    if (missingSettings.length) return { eligible: true, error: 'SETTINGS_FIELDS_MISSING', missingSettings };

    const surveyWindow = getFormDateRange(settingsMap, '協助初訓調查起日', '協助初訓調查迄日');
    return {
      eligible: true,
      unit: fieldValue('服務單位'),
      name: fieldValue('姓名'),
      latestTrainingDate: fieldValue('最近一次帶初訓日'),
      nextMasterEligibility: fieldValue('參加下屆師統資格'),
      instructorYears: fieldValue('師資年限'),
      firstBatch: settings.firstBatch,
      secondBatch: settings.secondBatch,
      firstDemo: settings.firstDemo,
      secondDemo: settings.secondDemo,
      surveyWindow
    };
  }

  function submitAssistedTrainingSurvey(searchName, searchBirthday, formData, testToken) {
    const record = getTrainingRegistrationStaffRecord(searchName, searchBirthday, testToken);
    if (record.error) throw new Error('無法確認登入者資料，請重新登入後再試。');
    const indexOf = name => record.headers.indexOf(name);
    const value = name => {
      const index = indexOf(name);
      return index < 0 ? '' : record.row[index];
    };
    if (indexOf('目前是否執行業務') < 0 || indexOf('師資') < 0 ||
        String(value('目前是否執行業務') || '').trim() !== '是' || String(value('師資') || '').trim() !== '◯') {
      throw new Error('此調查僅限在職師資填寫。');
    }
    const settingsResult = getSettingsMap();
    if (settingsResult.error) throw new Error('找不到「設定」工作表，無法確認表單開放期間。');
    requireOpenFormDateRange(settingsResult.values, '協助初訓調查起日', '協助初訓調查迄日', '協助初訓調查');

    const data = formData || {};
    if (!['是', '否'].includes(data.canAttendTraining)) throw new Error('請選擇是否可配合辦理本年度初訓。');
    let batch = '';
    let canAttendDemo = '';
    let attendanceType = '';
    let unavailableReason = '';
    let otherReason = '';
    if (data.canAttendTraining === '是') {
      if (!['第一梯', '第二梯', '兩梯都可以'].includes(data.availableBatch)) throw new Error('請選擇可配合出席的梯次。');
      if (!['是', '否'].includes(data.canAttendDemo)) throw new Error('請選擇是否可配合辦理當梯回覆示教。');
      if (!['自假', '公假'].includes(data.attendanceType)) throw new Error('請選擇自假或公假出席。');
      batch = data.availableBatch;
      canAttendDemo = data.canAttendDemo;
      attendanceType = data.attendanceType;
    } else {
      const allowedReasons = ['排班無法配合', '已安排其他行程', '已無報名師資統合需求', '其他'];
      if (!allowedReasons.includes(data.unavailableReason)) throw new Error('請選擇無法配合的原因。');
      unavailableReason = data.unavailableReason;
      if (unavailableReason === '其他') {
        otherReason = String(data.otherReason || '').trim();
        if (!otherReason) throw new Error('請填寫其他無法配合的原因。');
      }
    }

    const headers = [
      '提交時間', '服務單位', '姓名', '最近一次帶初訓日', '參加下屆師統資格', '師資年限',
      '是否可配合辦理本年度初訓', '可配合出席的梯次', '是否可配合辦理當梯回覆示教',
      '自假或公假出席', '無法配合的原因', '其他原因'
    ];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('協助初訓調查');
    if (!sheet) sheet = ss.insertSheet('協助初訓調查');
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (sheet.getLastRow() === 0) {
        sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      } else {
        const existingHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
        if (headers.some((header, index) => existingHeaders[index] !== header)) {
          throw new Error('協助初訓調查工作表欄位不符，請聯絡系統管理人員。');
        }
      }
      const nextRow = sheet.getLastRow() + 1;
      sheet.getRange(nextRow, 1).setNumberFormat('@');
      sheet.getRange(nextRow, 4).setNumberFormat('yyyy-MM-dd');
      sheet.getRange(nextRow, 1, 1, headers.length).setValues([[
        Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
        value('服務單位'), value('姓名'), value('最近一次帶初訓日'), value('參加下屆師統資格'), value('師資年限'),
        data.canAttendTraining, batch, canAttendDemo, attendanceType, unavailableReason, otherReason
      ]]);
    } finally {
      lock.releaseLock();
    }
    return { success: true };
  }

  function submitSkillEvaluationRegistration(searchName, searchBirthday, formData, testToken) {
    return submitAnnualTrainingRegistration(searchName, searchBirthday, formData, testToken, '技術評價報名');
  }

  function submitSeedInstructorRegistration(searchName, searchBirthday, formData, testToken) {
    return submitAnnualTrainingRegistration(searchName, searchBirthday, formData, testToken, '種子師資報名');
  }

  function submitMasterInstructorRegistration(searchName, searchBirthday, formData, testToken) {
    return submitAnnualTrainingRegistration(searchName, searchBirthday, formData, testToken, '師資統合報名');
  }

  function submitAnnualTrainingRegistration(searchName, searchBirthday, formData, testToken, sheetName) {
    const record = getTrainingRegistrationStaffRecord(searchName, searchBirthday, testToken);
    if (record.error) throw new Error('無法確認登入者資料，請重新登入後再試。');
    const settingsResult = getSettingsMap();
    if (settingsResult.error) throw new Error('找不到「設定」工作表，無法確認表單開放期間。');
    requireOpenFormDateRange(settingsResult.values, '報名年度訓練起日', '報名年度訓練迄日', '報名年度訓練');

    const headerIndex = name => record.headers.findIndex(header =>
      String(header || '').trim().toLowerCase().replace(/[^a-z]/g, '') === name
    );
    const identityIndex = record.headers.findIndex(header => ['身分證號', '身分證字號'].includes(String(header || '').trim()));
    const personalValue = index => String(index < 0 ? '' : record.row[index] || '').trim();
    const identityNumber = personalValue(identityIndex);
    const phone = personalValue(record.headers.indexOf('聯絡電話'));
    const email = personalValue(headerIndex('email'));
    if (!identityNumber || !phone || !email) {
      throw new Error('身分證字號、聯絡電話或 Email 尚未填寫，請先至「檢視個人資料」維護。');
    }

    const data = formData || {};
    if (!['葷', '素'].includes(data.mealPreference)) throw new Error('請選擇葷素。');
    const recentServiceYear = Number(data.recentServiceYear);
    const currentRocYear = Number(Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy')) - 1911;
    if (!Number.isInteger(recentServiceYear) || recentServiceYear < 1 || recentServiceYear > currentRocYear) {
      throw new Error('請填寫有效的最近一次執行年度（民國年）。');
    }
    const note = String(data.note || '').trim();
    if (note.length > 500) throw new Error('備註不可超過 500 個字元。');

    const isMasterInstructorRegistration = sheetName === '師資統合報名';
    const registrationHeaders = isMasterInstructorRegistration
      ? [
          '提交時間', '服務單位', '姓名', '身分證字號', '聯絡電話', 'E-MAIL', '初訓合格年度',
          '師資統合獲證年度', '種子師資獲證年度', '技術評價獲證年度', '最近一次帶初訓年度',
          '最近一次執行BCG接種或TST年度', '葷素', '備註'
        ]
      : [
          '提交時間', '服務單位', '姓名', '身分證字號', '聯絡電話', 'E-MAIL', '初訓合格年度',
          '近次技術評價合格年度', '最近一次執行BCG接種或TST年度', '葷素', '備註'
        ];
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let registrationSheet = ss.getSheetByName(sheetName);
    if (!registrationSheet) registrationSheet = ss.insertSheet(sheetName);

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (registrationSheet.getLastRow() === 0) {
        registrationSheet.getRange(1, 1, 1, registrationHeaders.length).setValues([registrationHeaders]);
      } else {
        const existingHeaders = registrationSheet.getRange(1, 1, 1, registrationHeaders.length).getValues()[0];
        const previousHeaders = registrationHeaders.slice(0, -1);
        if (previousHeaders.every((header, index) => existingHeaders[index] === header) && !existingHeaders[registrationHeaders.length - 1]) {
          registrationSheet.getRange(1, registrationHeaders.length).setValue(registrationHeaders[registrationHeaders.length - 1]);
        } else if (registrationHeaders.some((header, index) => existingHeaders[index] !== header)) {
          throw new Error(`${sheetName}工作表欄位不符，請聯絡系統管理人員。`);
        }
      }
      const nextRow = registrationSheet.getLastRow() + 1;
      registrationSheet.getRange(nextRow, 1).setNumberFormat('@');
      registrationSheet.getRange(nextRow, 5).setNumberFormat('@');
      const submittedValues = isMasterInstructorRegistration
        ? [
            Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
            personalValue(record.headers.indexOf('服務單位')), personalValue(record.headers.indexOf('姓名')),
            identityNumber, phone, email,
            toGregorianYear(personalValue(record.headers.indexOf('初訓獲證年度'))),
            toGregorianYear(personalValue(record.headers.indexOf('師資統合獲證年度'))),
            toGregorianYear(personalValue(record.headers.indexOf('種子師資獲證年度'))),
            toGregorianYear(personalValue(record.headers.indexOf('技術評價獲證年度'))),
            toGregorianYearFromDateValue(record.row[record.headers.indexOf('最近一次帶初訓日')]),
            recentServiceYear + 1911, data.mealPreference, note
          ]
        : [
        Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'), personalValue(record.headers.indexOf('服務單位')), personalValue(record.headers.indexOf('姓名')),
        identityNumber, phone, email,
        toGregorianYear(personalValue(record.headers.indexOf('初訓獲證年度'))),
        toGregorianYear(personalValue(record.headers.indexOf('技術評價獲證年度'))),
        recentServiceYear + 1911, data.mealPreference, note
      ];
      registrationSheet.getRange(nextRow, 1, 1, registrationHeaders.length).setValues([submittedValues]);
    } finally {
      lock.releaseLock();
    }
    return { success: true };
  }

  function updateStaffFieldAsSuperAdmin(editorName, editorBirthday, targetUnit, targetName, targetBirthday, fieldName, newValue, testToken) {
    return updateStaffFieldInternal(editorName, editorBirthday, targetUnit, targetName, targetBirthday, fieldName, newValue, false, testToken);
  }

  function updateStaffField(editorName, editorBirthday, targetUnit, targetName, targetBirthday, fieldName, newValue, testToken) {
    return updateStaffFieldInternal(editorName, editorBirthday, targetUnit, targetName, targetBirthday, fieldName, newValue, true, testToken);
  }

  function updateStaffFieldInternal(editorName, editorBirthday, targetUnit, targetName, targetBirthday, fieldName, newValue, allowSelfEdit, testToken) {
    const access = getUserAccessProfile(editorName, editorBirthday, testToken);
    const selfEditableFields = new Set(["姓名", "生日", "聯絡電話", "E-Mail", "身分證號", "身分證字號"]);
    const isOwnIdentity = normalizeText(editorName) === normalizeText(targetName) &&
      normalizeDateValue(editorBirthday) === normalizeDateValue(targetBirthday);
    const isOwnUnit = normalizeUnit(access.unit) === normalizeUnit(targetUnit);
    if (access.error || (!access.isSuperAdmin &&
        (!allowSelfEdit || !isOwnIdentity || !isOwnUnit || !selfEditableFields.has(fieldName)))) {
      throw new Error("沒有權限直接修改此筆資料。");
    }

    const fieldTypes = {
      "姓名": "text",
      "生日": "date",
      "聯絡電話": "text",
      "E-Mail": "text",
      "身分證號": "text",
      "身分證字號": "text",
      "師資統合獲證年度": "number",
      "種子師資獲證年度": "number",
      "最近一次帶初訓日": "date",
      "技術評價獲證年度": "number",
      "初訓獲證年度": "number",
      "歷年指導紀錄": "json",
      "目前是否執行業務": "select",
      "未執行業務原因": "text"
    };
    const fieldType = fieldTypes[fieldName];
    if (!fieldType) throw new Error("此欄位不開放直接修改。");

    let value = String(newValue == null ? "" : newValue).trim();
    if (!value && fieldType !== "json") throw new Error("修改內容不可空白。");
    if (fieldType === "json") {
      let history;
      try {
        history = JSON.parse(value);
      } catch (error) {
        throw new Error("歷年指導紀錄不是有效的 JSON 格式。");
      }
      if (!history || typeof history !== "object" || Array.isArray(history) ||
          !Array.isArray(history.assistantRecords) || !Array.isArray(history.traineeRecords)) {
        throw new Error("歷年指導紀錄格式不正確，請確認 assistantRecords 與 traineeRecords 均為陣列。");
      }
      if ([...history.assistantRecords, ...history.traineeRecords].some(record =>
        !record || typeof record !== "object" || Array.isArray(record)
      )) {
        throw new Error("歷年指導紀錄包含格式不正確的項目。");
      }
      value = JSON.stringify(history);
    } else if (fieldType === "number") {
      value = Number(value);
      if (!Number.isFinite(value)) throw new Error("請輸入有效的數字。");
    } else if (fieldType === "date") {
      if (!/^\d{4}-\d{2}-\d{2}$/.test(value)) throw new Error("日期格式不正確。");
      const date = Utilities.parseDate(value, getSpreadsheetTimeZone(), "yyyy-MM-dd");
      if (Utilities.formatDate(date, getSpreadsheetTimeZone(), "yyyy-MM-dd") !== value) {
        throw new Error("日期格式不正確。");
      }
      value = date;
    } else if (fieldType === "select" && !["是", "否"].includes(value)) {
      throw new Error("業務狀態僅可設定為「是」或「否」。");
    }

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("新北市在職清冊");
    if (!sheet) throw new Error("找不到工作表。");
    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    if (lastRow < 3) throw new Error("找不到工作人員資料。");

    const headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
    const nameIdx = headers.indexOf("姓名");
    const birthdayIdx = headers.indexOf("生日");
    const unitIdx = headers.indexOf("服務單位");
    const fieldIdx = headers.indexOf(fieldName);
    if ([nameIdx, birthdayIdx, unitIdx, fieldIdx].includes(-1)) {
      throw new Error("找不到必要欄位。");
    }

    const data = sheet.getRange(3, 1, lastRow - 2, lastCol).getValues();
    const matchedRows = [];
    data.forEach((row, index) => {
      if (normalizeText(row[nameIdx]) === normalizeText(targetName) &&
          normalizeDateValue(row[birthdayIdx]) === normalizeDateValue(targetBirthday) &&
          normalizeUnit(row[unitIdx]) === normalizeUnit(targetUnit)) {
        matchedRows.push(index + 3);
      }
    });
    if (matchedRows.length !== 1) {
      throw new Error(matchedRows.length ? "符合條件的資料不唯一，未進行修改。" : "找不到對應人員資料。");
    }
    const editorRows = data.reduce((matches, row, index) => {
      if (normalizeText(row[nameIdx]) === normalizeText(editorName) &&
          normalizeDateValue(row[birthdayIdx]) === normalizeDateValue(editorBirthday)) {
        matches.push(index + 3);
      }
      return matches;
    }, []);
    const isOwnRecord = isOwnIdentity && (access.isSuperAdmin
      ? editorRows.length === 1 && editorRows[0] === matchedRows[0]
      : isOwnUnit);

    const profileSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("權限管理") ||
      SpreadsheetApp.getActiveSpreadsheet().getSheetByName("UserAccess") ||
      SpreadsheetApp.getActiveSpreadsheet().getSheetByName("使用者權限");
    let profileRow = -1;
    let profileNameIdx = -1;
    let profileBirthdayIdx = -1;
    if (profileSheet && ["姓名", "生日"].includes(fieldName)) {
      const profileLastRow = profileSheet.getLastRow();
      const profileLastCol = profileSheet.getLastColumn();
      if (profileLastRow >= 2 && profileLastCol > 0) {
        const profileHeaders = profileSheet.getRange(1, 1, 1, profileLastCol).getValues()[0];
        profileNameIdx = profileHeaders.indexOf("姓名");
        profileBirthdayIdx = profileHeaders.indexOf("生日");
        if (profileNameIdx !== -1 && profileBirthdayIdx !== -1) {
          const profileData = profileSheet.getRange(2, 1, profileLastRow - 1, profileLastCol).getValues();
          const matchedProfiles = [];
          profileData.forEach((row, index) => {
            if (normalizeText(row[profileNameIdx]) === normalizeText(targetName) &&
                normalizeDateValue(row[profileBirthdayIdx]) === normalizeDateValue(targetBirthday)) {
              matchedProfiles.push(index + 2);
            }
          });
          if (matchedProfiles.length > 1) throw new Error("權限資料符合條件的帳號不唯一，未進行修改。");
          if (matchedProfiles.length === 1) profileRow = matchedProfiles[0];
        }
      }
    }

    sheet.getRange(matchedRows[0], fieldIdx + 1).setValue(value);
    if (profileRow !== -1) {
      const profileFieldIdx = fieldName === "姓名" ? profileNameIdx : profileBirthdayIdx;
      profileSheet.getRange(profileRow, profileFieldIdx + 1).setValue(value);
    }
    const updatedName = fieldName === "姓名" ? String(value) : String(targetName);
    const updatedBirthday = fieldName === "生日"
      ? Utilities.formatDate(value, getSpreadsheetTimeZone(), "yyyy-MM-dd")
      : normalizeDateValue(targetBirthday);
    return {
      updated: true,
      currentUserName: isOwnRecord ? updatedName : "",
      currentUserBirthday: isOwnRecord ? updatedBirthday : ""
    };
  }

  function addEditCommentByName(unit, targetName, fieldName, newValue, requesterName) {
    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName("新北市在職清冊");
      if (!sheet) throw new Error("找不到工作表");

      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow < 3) return false;

      const headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
      const nameIdx = headers.indexOf("姓名");
      const unitIdx = headers.indexOf("服務單位");
      const fieldIdx = headers.indexOf(fieldName);

      if (nameIdx === -1 || unitIdx === -1 || fieldIdx === -1) {
        throw new Error("欄位名稱不存在");
      }

      const data = sheet.getRange(3, 1, lastRow - 2, lastCol).getValues();

      for (let i = 0; i < data.length; i++) {
        const rowUnit = String(data[i][unitIdx]).trim();
        const rowName = String(data[i][nameIdx]).trim();

        if (rowUnit === String(unit).trim() &&
            rowName === String(targetName).trim()) {

          const rowNum = i + 3;
          const colNum = fieldIdx + 1;
          const fileId = ss.getId();
          const sheetId = sheet.getSheetId();

          // 1. 準備註解內容
          const content =
            `${unit}-${requesterName} 申請修改\n` +
            `對象：${targetName}\n` +
            `欄位：「${fieldName}」\n` +
            `建議值：${newValue}`;

          const anchorObj = {
            type: "spreadsheets#region",
            data: {
              range: {
                sheetId: sheetId,
                startRowIndex: rowNum - 1,
                endRowIndex: rowNum,
                startColumnIndex: colNum - 1,
                endColumnIndex: colNum
              }
            }
          };

          // 2. 建立 Drive 註解
          const resp = Drive.Comments.create(
            {
              content: content,
              anchor: JSON.stringify(anchorObj)
            },
            fileId,
            { fields: "id,anchor,content" }
          );

          // 3. 新增：發送 Email 通知承辦人
          // 建立一個簡單的 HTML 表格讓郵件好閱讀
          const emailHtml = `
            <div style="font-family: sans-serif; border: 1px solid #ccc; padding: 15px; border-radius: 10px;">
              <h3 style="color: #d9534f;">資料修改申請通知</h3>
              <p>來自 <b>${unit}</b> 的 <b>${requesterName}</b> 提出了一項修改申請：</p>
              <table style="border-collapse: collapse; width: 100%;">
                <tr><td style="padding: 8px; border-bottom: 1px solid #eee;"><b>修改對象</b></td><td style="padding: 8px; border-bottom: 1px solid #eee;">${targetName}</td></tr>
                <tr><td style="padding: 8px; border-bottom: 1px solid #eee;"><b>修改欄位</b></td><td style="padding: 8px; border-bottom: 1px solid #eee;">${fieldName}</td></tr>
                <tr><td style="padding: 8px; border-bottom: 1px solid #eee;"><b>建議新值</b></td><td style="padding: 8px; border-bottom: 1px solid #eee; color: blue;">${newValue}</td></tr>
              </table>
            </div>
          `;

          MailApp.sendEmail({
            to: "AF7422@ntpc.gov.tw",
            subject: `【BCG在職清冊內容修改申請】`,
            htmlBody: emailHtml
          });

          console.log(`註解建立並郵件發送成功：ID=${resp.id}`);
          return true;
        }
      }
      return false;
    } catch (e) {
      console.error("addEditCommentByName 錯誤：", e);
      throw new Error("申請失敗：" + e.message);
    }
  }

  function getStaffDetail(searchName, searchBirthday) {
    const ss = SpreadsheetApp.getActive();
    const sheet = ss.getSheetByName("新北市在職清冊");
    const lastCol = sheet.getLastColumn();

    const headers = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
    const data = sheet.getRange(3, 1, sheet.getLastRow() - 2, lastCol).getValues();

    const nameIdx = headers.indexOf("姓名");
    const bdayIdx = headers.indexOf("生日");

    for (let i = 0; i < data.length; i++) {
      const name = data[i][nameIdx];
      const bday = Utilities.formatDate(
        new Date(data[i][bdayIdx]),
        "GMT+8",
        "yyyy-MM-dd"
      );

      if (name === searchName && bday === searchBirthday) {
        let result = {};
        headers.forEach((h, idx) => {
          let v = data[i][idx];
          if (v instanceof Date) {
            v = Utilities.formatDate(v, "GMT+8", "yyyy-MM-dd");
          }
          result[h] = v;
        });
        return result;
      }
    }
    return null;
  }


  function sendNewStaffRequest(formData) {
    try {
      // 1. 定義固定的欄位順序
      const fieldOrder = [
        "服務單位",
        "姓名",
        "生日",
        "師資統合獲證年度",
        "種子師資獲證年度",
        "最近一次帶初訓日",
        "技術評價獲證年度",
        "初訓獲證年度",
        "目前是否執行業務",
        "未執行業務原因"
      ];

      // 2. 依照排序模板建立 HTML 表格內容
      // 如果 formData 裡面缺少某個欄位，會顯示 "—"
      let rowsHtml = fieldOrder.map(key => {
        const value = formData[key] || "—";
        return `
          <tr>
            <td style="padding: 12px; border: 1px solid #dee2e6; background-color: #f8f9fa; width: 40%; color: #495057;">
              <b>${key}</b>
            </td>
            <td style="padding: 12px; border: 1px solid #dee2e6; color: #212529;">
              ${value}
            </td>
          </tr>`;
      }).join("");

      // 3. 組合美化過的 HTML 郵件內容
      const htmlBody = `
        <div style="font-family: 'Microsoft JhengHei', sans-serif; max-width: 600px; margin: auto; border: 1px solid #e0e0e0; border-radius: 8px; overflow: hidden;">
          <div style="background-color: #007bff; color: #ffffff; padding: 20px; text-align: center;">
            <h2 style="margin: 0; font-size: 24px;">📌 新增工作人員申請</h2>
          </div>
          <div style="padding: 20px;">
            <p style="color: #666; font-size: 14px;">此郵件由系統自動發送，申請明細如下：</p>
            <table style="width: 100%; border-collapse: collapse; margin-top: 10px;">
              ${rowsHtml}
            </table>
            <div style="margin-top: 25px; padding-top: 15px; border-top: 1px dashed #ccc; font-size: 12px; color: #888;">
              發送時間：${new Date().toLocaleString('zh-TW', { timeZone: 'Asia/Taipei' })}
            </div>
          </div>
        </div>
      `;

      // 4. 使用 GmailApp 發送郵件 (比 MailApp 更穩定)
      MailApp.sendEmail({
        to: "AF7422@ntpc.gov.tw",
        subject: "【BCG在職清冊內容新增申請】新增工作人員申請 - " + (formData["姓名"] || ""),
        htmlBody: htmlBody // 依然可以使用美化後的表格
      });
      console.log("郵件發送成功！欄位已按指定順序排列。");
      return "SUCCESS";

    } catch (e) {
      console.error("發送失敗詳細資訊: " + e.toString());
      // 如果還是權限錯誤，這裡會拋出明確訊息
      throw new Error("發送失敗，請確保已在腳本編輯器中點擊「執行」並通過授權!");
    }
  }
