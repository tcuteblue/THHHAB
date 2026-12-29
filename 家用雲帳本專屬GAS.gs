// ======== 版本與交接範圍 ========
// HANDOFF-20261227-01（原選卡預覽）＋ HANDOFF-20261229-02（正式扣款 API 改由電子票證管家唯一執行）
// 本批版號註記：HOUSEHOLD-GAS-2026.12.29-02；僅更新整合契約註記，未更動 GAS 業務邏輯。
// 本 GAS 仍只負責家用／工作室帳本資料寫入、同步及 mutationId 冪等保護；不執行電子票證正式扣款或自動儲值。
// 家用來源固定 household-cloud-ledger；transit_get_card_balances、transit_preview_ledger_deduction、
// claim_transit_handoff、transit_execute_ledger_deduction、transit_get_ledger_deduction_result
// 全部由前端呼叫電子票證管家專屬 GAS，正式交易只以該 API 回傳 receipt 為準。
// 選卡預覽與票證交易 API 由家用雲帳本前端依下列欄位契約保存／送交票證服務：
// cardId, balance, balanceUpdatedAt, transactionId, actualDeductedAmount, finalBalance。
// 預估欄位：estimatedBalanceAfterDeduction、estimatedAutoTopupAmount、
// estimatedBalanceAfterAutoTopup、estimatedAutoTopupUnit、estimatedAutoTopupRule。
// 預估欄位只供預覽，不能當作已扣款或已自動儲值；真正結果以 actual* 欄位及交易紀錄為準。
// 本批不改變帳本工作表結構或試算表公式；以下 GAS 業務邏輯保持原樣。

// ======== 📂 雙帳本資料夾 ID 設定 ========
var FOLDER_ID_HOME = "1Lqh5cmXY0lFxlGqu5OAP9r9isTqbs6lJ";
var FOLDER_ID_STUDIO = "1uOxOWuPNC8z2MKCCUQJWl0ZgyyKi2WiJ";

// ======== 🛡️ 離線補傳與重送冪等保護 ========
// 前端每筆新增／修改／刪除均帶固定 mutationId。
// 相同 mutationId 重送時，回傳第一次結果，不再次執行帳目寫入。
// 家用與工作室各自使用自己的資料夾保存操作紀錄，不改動年度帳本資料表。
var HOUSEHOLD_MUTATION_LOG_NAME = '家用雲帳本_操作冪等紀錄';

function householdJsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getHouseholdMutationLogSheet_(ledgerName) {
  var folderId = ledgerName === 'studio' ? FOLDER_ID_STUDIO : FOLDER_ID_HOME;
  var folder = DriveApp.getFolderById(folderId);
  var files = folder.getFilesByName(HOUSEHOLD_MUTATION_LOG_NAME);
  var spreadsheet;

  if (files.hasNext()) {
    spreadsheet = SpreadsheetApp.openById(files.next().getId());
  } else {
    spreadsheet = SpreadsheetApp.create(HOUSEHOLD_MUTATION_LOG_NAME);
    DriveApp.getFileById(spreadsheet.getId()).moveTo(folder);
  }

  var sheet = spreadsheet.getSheetByName('操作紀錄');
  if (!sheet) {
    sheet = spreadsheet.getSheets()[0];
    sheet.setName('操作紀錄');
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 6).setValues([[
      'mutationId', 'ledger', 'action', 'status', 'updatedAt', 'responseJson'
    ]]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function findHouseholdMutationRow_(sheet, mutationId) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  var found = sheet.getRange(2, 1, lastRow - 1, 1)
    .createTextFinder(mutationId)
    .matchEntireCell(true)
    .findNext();
  return found ? found.getRow() : -1;
}

function doPost(e) {
  var data;
  try {
    if (!e || !e.postData || !e.postData.contents) return doPostCore_(e);
    data = JSON.parse(e.postData.contents);
  } catch (parseError) {
    return doPostCore_(e);
  }

  var action = String(data.action || '');
  var isMutation = ['add', 'edit', 'delete'].indexOf(action) !== -1;
  var mutationId = String(data.mutationId || '').trim();

  // 非新增／修改／刪除動作，以及舊版前端未帶 mutationId 的請求，
  // 完全沿用原本後端處理方式，包含 list_years、sync、備份及還原。
  if (!isMutation || !mutationId) return doPostCore_(e);

  if (!/^[A-Za-z0-9_-]{8,128}$/.test(mutationId)) {
    return householdJsonOutput_({
      status: 'error',
      message: '操作識別碼格式錯誤，請重新操作。'
    });
  }

  var lock = LockService.getScriptLock();
  var mutationRowCreated = false;
  try {
    lock.waitLock(25000);

    var ledgerName = data.ledger === 'studio' ? 'studio' : 'home';
    var sheet = getHouseholdMutationLogSheet_(ledgerName);
    var row = findHouseholdMutationRow_(sheet, mutationId);

    if (row >= 0) {
      var old = sheet.getRange(row, 1, 1, 6).getValues()[0];
      var oldLedger = String(old[1] || '');
      var oldAction = String(old[2] || '');
      var oldStatus = String(old[3] || '');
      var oldResponse = String(old[5] || '');

      // ID 已存在但帳本或動作不同，視為不確定狀態，不可重複執行。
      if (oldLedger !== ledgerName || oldAction !== action) {
        return householdJsonOutput_({
          status: 'pending',
          message: '操作識別碼與既有紀錄不一致。為避免重複寫入，請先核對雲端帳目。'
        });
      }

      if ((oldStatus === 'done' || oldStatus === 'failed') && oldResponse) {
        try {
          return householdJsonOutput_(JSON.parse(oldResponse));
        } catch (storedResponseError) {
          return householdJsonOutput_({
            status: 'pending',
            message: '既有操作紀錄的回應無法讀取。為避免重複寫入，請先核對雲端帳目。'
          });
        }
      }

      // processing 代表前次可能已寫入帳目、但尚未成功留下完成回應。
      // 不可再次呼叫核心寫入，避免重複新增或重複執行修改／刪除。
      return householdJsonOutput_({
        status: 'pending',
        message: '前次操作已開始但未留下完成回應。為避免重複記帳，系統暫停重送，請先核對雲端帳目。'
      });
    }

    row = sheet.getLastRow() + 1;
    sheet.getRange(row, 1, 1, 6).setValues([[
      mutationId,
      ledgerName,
      action,
      'processing',
      new Date().toISOString(),
      ''
    ]]);
    mutationRowCreated = true;
    SpreadsheetApp.flush();

    // 只在首次收到此 ID 時執行原本的帳目處理程式。
    var response = doPostCore_(e);
    var result;
    try {
      result = JSON.parse(response.getContent());
    } catch (responseError) {
      result = {
        status: 'pending',
        message: '雲端已收到操作，但回應格式無法確認；請先核對雲端帳目。'
      };
    }

    var finalStatus = result && result.status === 'success'
      ? 'done'
      : (result && result.status === 'error' ? 'failed' : 'processing');

    sheet.getRange(row, 4, 1, 3).setValues([[
      finalStatus,
      new Date().toISOString(),
      JSON.stringify(result)
    ]]);
    SpreadsheetApp.flush();
    return householdJsonOutput_(result);

  } catch (error) {
    // 已建立 processing 紀錄後若發生例外，核心操作可能已部分或全部完成，
    // 因此回傳 pending，讓前端停止自動重送並要求人工核對，不做盲目重試。
    return householdJsonOutput_({
      status: mutationRowCreated ? 'pending' : 'error',
      message: mutationRowCreated
        ? '雲端操作已開始，但完成狀態尚未確認。為避免重複寫入，請先核對雲端帳目。'
        : '安全補傳保護發生錯誤：' + (error && error.message ? error.message : String(error))
    });
  } finally {
    try { lock.releaseLock(); } catch (releaseError) {}
  }
}

function doPostCore_(e) {
  var requestStartedAt = new Date().getTime();
  var output = { status: 'success', message: '' };
  // 一旦開始修改年度試算表（含插入資料列），後續錯誤就不能宣稱完全未寫入。
  // 此旗標只用於區分「可安全回復」與「結果不確定」，不會改變原有帳本格式。
  var mutationWriteStarted = false;

  try {
    if (!e || !e.postData) throw new Error('沒有接收到資料');

    var data;
    try {
      data = JSON.parse(e.postData.contents);
    } catch (parseError) {
      throw new Error('資料格式錯誤');
    }
    if (!data.action) throw new Error('缺少 action 參數');

    var isStudio = data.ledger === 'studio';
    var targetFolderId = isStudio ? FOLDER_ID_STUDIO : FOLDER_ID_HOME;
    var fileSuffix = isStudio ? '年葛洛爾收支簿' : '年記帳本';

    // ======== 共用資料處理 ========
    function cellText(value) {
      return value === undefined || value === null ? '' : String(value).trim();
    }

    function isBlank(value) {
      return value === undefined || value === null || String(value).trim() === '';
    }

    // 金額可為數字、數字文字或空白。非空白但非數字（例如「暫停」）仍不當作金額。
    function parseAmount(value) {
      if (value === undefined || value === null || String(value).trim() === '') {
        return { blank: true, valid: false, number: null, raw: '' };
      }
      if (typeof value === 'number') {
        return isFinite(value)
          ? { blank: false, valid: true, number: value, raw: String(value) }
          : { blank: false, valid: false, number: null, raw: String(value) };
      }
      var raw = String(value).trim();
      var cleaned = raw.replace(/,/g, '').replace(/元$/,'').replace(/^NT\$/i, '').replace(/^\$/,'').trim();
      if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(cleaned)) {
        return { blank: false, valid: false, number: null, raw: raw };
      }
      var number = Number(cleaned);
      return isFinite(number)
        ? { blank: false, valid: true, number: number, raw: raw }
        : { blank: false, valid: false, number: null, raw: raw };
    }

    // 文字金額只允許家用帳本使用者明確選擇 amountMode='text' 時寫入；
    // 工作室帳本維持數字／空白規則。同步讀取舊表內的中文金額則另以 amountText 輸出。
    function resolveAmountForWrite(value, mode) {
      var parsed = parseAmount(value);
      if (parsed.blank) return parsed;
      if (mode === 'text') {
        if (isStudio) throw new Error('工作室帳本不支援文字金額，請輸入數字或留白。');
        var numericCandidate = String(parsed.raw || '').replace(/,/g, '').replace(/元$/, '').replace(/^NT\$/i, '').replace(/^\$/, '').trim();
        if (parsed.valid || (numericCandidate !== '' && isFinite(Number(numericCandidate)))) {
          throw new Error('文字模式請輸入中文或非數字文字；數字請切回數字模式。');
        }
        return { blank: false, valid: false, isText: true, number: 0, raw: parsed.raw };
      }
      return parsed;
    }

    function setAmountCell(range, value, resolvedInfo) {
      var parsed = resolvedInfo || parseAmount(value);
      if (parsed.blank) {
        range.clearContent();
      } else if (parsed.isText) {
        // 中文內容以字串寫入原本金額格，不改動試算表欄位結構或公式欄位。
        var textValue = String(parsed.raw == null ? value : parsed.raw);
        // 避免文字內容以公式起始字元開頭時，被試算表解析成公式。
        if (/^[=+\-@]/.test(textValue)) textValue = "'" + textValue;
        range.setValue(textValue);
      } else if (parsed.valid) {
        range.setValue(parsed.number);
      } else {
        throw new Error('金額請輸入數字、文字模式內容，或留白表示尚未填寫金額');
      }
    }

    function amountMatches(sheetValue, requestedValue) {
      var left = parseAmount(sheetValue);
      var right = parseAmount(requestedValue);
      if (left.blank && right.blank) return true;
      if (left.valid && right.valid) return Math.abs(left.number - right.number) < 0.000001;
      // 供舊資料相容：非數字文字僅在兩邊文字完全相同時才相符。
      return !left.blank && !right.blank && left.raw === right.raw;
    }

    function findExactRow(allData, columnIndex, targetText, startRow, endRow) {
      var first = Math.max(0, startRow || 0);
      var end = Math.min(allData.length, endRow === undefined || endRow === null ? allData.length : endRow);
      for (var r = first; r < end; r++) {
        if (cellText(allData[r][columnIndex]) === targetText) return r;
      }
      return -1;
    }

    function findLastTotalRow(allData, columnIndex, startRow) {
      var last = -1;
      for (var r = Math.max(0, startRow || 0); r < allData.length; r++) {
        if (cellText(allData[r][columnIndex]) === '合計') last = r;
      }
      if (last >= 0) return last;
      // 新增分類若尚未把「合計」公式擴展到該欄，改用整張表的最後一個合計列作為安全界線，避免寫到總計列。
      var globalLast = -1;
      for (var rr = Math.max(0, startRow || 0); rr < allData.length; rr++) {
        var row = allData[rr] || [];
        for (var cc = 0; cc < row.length; cc++) {
          if (cellText(row[cc]) === '合計') { globalLast = rr; break; }
        }
      }
      return globalLast >= 0 ? globalLast : allData.length;
    }

    function findExpenseSectionRow(allData) {
      for (var r = 0; r < allData.length; r++) {
        if (cellText(allData[r][0]) === '固定支出' && cellText(allData[r][2]) === '一般支出') return r;
      }
      return -1;
    }

    function findIncomeTotalRow(allData, sectionRow) {
      var end = sectionRow >= 0 ? sectionRow : allData.length;
      return findExactRow(allData, 0, '合計', 0, end);
    }

    // 依工作表固定結構找分類：收入是 A/B 的上方區段；固定支出是 A/B 的下方區段；
    // 一般支出分類則直接讀「一般支出」下一列 C、E、G... 等文字欄的標題。
    // startRow、totalRow 均採 0-based row index；col 為 Google Sheets 的 1-based 欄號。
    function findCategoryInfo(allData, categoryName) {
      var wanted = cellText(categoryName);
      if (!wanted) return null;

      var sectionRow = findExpenseSectionRow(allData);
      if (sectionRow >= 0) {
        var incomeTotalRow = findIncomeTotalRow(allData, sectionRow);
        if (wanted === '收入') {
          if (incomeTotalRow < 0) return null;
          return { name: wanted, col: 1, startRow: 1, totalRow: incomeTotalRow, headerRow: 0, section: 'income' };
        }

        var dataStartRow = sectionRow + 2;
        if (wanted === '固定支出') {
          return {
            name: wanted,
            col: 1,
            startRow: dataStartRow,
            totalRow: findLastTotalRow(allData, 0, dataStartRow),
            headerRow: sectionRow,
            section: 'fixed'
          };
        }

        var categoryHeaderRow = sectionRow + 1;
        var maxCols = allData.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
        for (var c = 2; c < maxCols; c += 2) {
          if (cellText(allData[categoryHeaderRow] && allData[categoryHeaderRow][c]) === wanted) {
            return {
              name: wanted,
              col: c + 1,
              startRow: categoryHeaderRow + 1,
              totalRow: findLastTotalRow(allData, c, categoryHeaderRow + 1),
              headerRow: categoryHeaderRow,
              section: 'general'
            };
          }
        }
        return null;
      }

      // 備援：若工作室帳本仍採舊版版型，沿用舊式定位方式，避免破壞另一個帳本。
      return findLegacyCategoryInfo(allData, wanted);
    }

    function findLegacyCategoryInfo(allData, categoryName) {
      var maxCols = allData.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
      for (var c = 0; c < maxCols; c += 2) {
        var totalRows = [];
        for (var r = 0; r < allData.length; r++) {
          if (cellText(allData[r][c]) === '合計') totalRows.push(r);
        }
        for (var i = 0; i < totalRows.length; i++) {
          var totalRow = totalRows[i];
          var searchStartRow = i === 0 ? 0 : totalRows[i - 1] + 1;
          if (c === 0 && i === 0) {
            if (categoryName === '收入') return { name: categoryName, col: c + 1, startRow: 1, headerRow: 0, totalRow: totalRow, section: 'legacy' };
            if (searchStartRow === 0) continue;
          }
          for (var rr = searchStartRow; rr < totalRow; rr++) {
            if (cellText(allData[rr][c]) === categoryName) {
              var dataStart = rr + 1;
              // 舊版分類標題仍可能是以「標題下第一筆有數字的資料」為起點。
              for (var scan = rr + 1; scan < totalRow; scan++) {
                var t = cellText(allData[scan][c]);
                var a = parseAmount(allData[scan][c + 1]);
                if (t && (a.valid || (!isStudio && !a.blank))) { dataStart = scan; break; }
              }
              return { name: categoryName, col: c + 1, startRow: dataStart, headerRow: rr, totalRow: totalRow, section: 'legacy' };
            }
          }
        }
      }
      return null;
    }

    function findEmptyDataRow(allData, info) {
      if (!info) return -1;
      var end = Math.min(info.totalRow, allData.length);
      for (var r = info.startRow; r < end; r++) {
        var detail = allData[r] ? allData[r][info.col - 1] : '';
        var amount = allData[r] ? allData[r][info.col] : '';
        // 必須文字欄與金額欄都空白，才可寫入，避免覆蓋只有金額或其他未完成資料的列。
        if (isBlank(detail) && isBlank(amount)) return r;
      }
      return -1;
    }

    // 預防分類用盡空白列：只剩 1 列時，就在該空白列上方插入 10 列；
    // 若舊帳本已沒有空白列，則改在合計列上方插入 10 列，不在工作表底部追加。
    // 新列從既有資料列複製整列格式（字體、底色、數字格式等），但不複製內容或公式；
    // 在合計列上方插入整列可讓 Google 試算表自行調整合計公式範圍，避免手動覆蓋公式。
    function ensureCategoryRows(sheet, allData, info) {
      if (!info) throw new Error('找不到要新增帳目的分類');
      var emptyRows = [];
      var end = Math.min(info.totalRow, allData.length);
      for (var r = info.startRow; r < end; r++) {
        var row = allData[r] || [];
        if (isBlank(row[info.col - 1]) && isBlank(row[info.col])) emptyRows.push(r);
      }

      if (emptyRows.length > 1) {
        return { allData: allData, info: info, emptyRow: emptyRows[0], expanded: false };
      }

      var insertBeforeRow;
      var formatSourceRow;
      if (emptyRows.length === 1) {
        // 1-based 列號：在最後一列空白資料列前插入 10 列。
        insertBeforeRow = emptyRows[0] + 1;
        formatSourceRow = emptyRows[0] + 1;
      } else {
        // 相容已經用盡空白列的舊帳本：在合計列前插入，避免覆蓋合計列。
        insertBeforeRow = Math.max(info.startRow + 1, info.totalRow + 1);
        formatSourceRow = Math.max(info.startRow + 1, info.totalRow);
      }

      var lastColumn = Math.max(sheet.getLastColumn(), info.col + 1);
      sheet.insertRowsBefore(insertBeforeRow, 10);
      // 插入後，原格式來源列會隨著插入位置向下移動（若來源在插入點或其下方）。
      var shiftedFormatSourceRow = formatSourceRow >= insertBeforeRow ? formatSourceRow + 10 : formatSourceRow;
      shiftedFormatSourceRow = Math.max(1, Math.min(shiftedFormatSourceRow, sheet.getMaxRows()));
      sheet.getRange(shiftedFormatSourceRow, 1, 1, lastColumn).copyTo(
        sheet.getRange(insertBeforeRow, 1, 10, lastColumn),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );

      // 先將插列、格式複製及公式參照調整提交，再重新讀取分類位置。
      SpreadsheetApp.flush();
      var refreshedData = sheet.getDataRange().getValues();
      var refreshedInfo = findCategoryInfo(refreshedData, info.name);
      if (!refreshedInfo) throw new Error('已新增 10 列，但重新辨識分類失敗：「' + info.name + '」');
      var refreshedEmptyRow = findEmptyDataRow(refreshedData, refreshedInfo);
      if (refreshedEmptyRow < 0) throw new Error('已新增 10 列，但仍找不到可用空白列，請檢查帳本格式。');
      return { allData: refreshedData, info: refreshedInfo, emptyRow: refreshedEmptyRow, expanded: true };
    }

    function getSpreadsheetFile(folder, fileName, exactMatch) {
      var files = exactMatch
        ? folder.getFilesByName(fileName)
        : folder.searchFiles("title contains '" + fileName.replace(/'/g, "\\'") + "'");
      if (!files.hasNext()) throw new Error('找不到試算表：' + fileName);
      return files.next();
    }

    function pushBlockRecords(records, allData, yearLabel, monthLabel, info, recycleBin) {
      if (!info) return;
      var end = Math.min(info.totalRow, allData.length);
      for (var r = info.startRow; r < end; r++) {
        var row = allData[r] || [];
        var detail = cellText(row[info.col - 1]);
        if (!detail) continue;
        var amountInfo = parseAmount(row[info.col]);
        var isTextAmount = !amountInfo.blank && !amountInfo.valid && !isStudio;
        if (!amountInfo.blank && !amountInfo.valid && !isTextAmount) continue;
        if (recycleBin.indexOf(info.name) !== -1) continue;
        records.push({
          month: yearLabel + ' ' + monthLabel,
          category: info.name,
          detail: detail,
          amount: amountInfo.blank ? '' : (isTextAmount ? '0' : String(amountInfo.number)),
          ...(isTextAmount ? { amountText: amountInfo.raw } : {})
        });
      }
    }

    // ======== 動作 0A：列出年度試算表名稱、ID 與可直接開啟的網址 ========
    // 與舊版 list_years 分開，避免改變既有前端預期的純年度字串陣列。
    if (data.action === 'list_year_files') {
      var linkFolder = DriveApp.getFolderById(targetFolderId);
      var linkFiles = linkFolder.getFiles();
      var linkPattern = new RegExp('^(\\d+)' + fileSuffix + '$');
      var linkYears = [];
      while (linkFiles.hasNext()) {
        var linkFile = linkFiles.next();
        if (linkFile.getMimeType() !== 'application/vnd.google-apps.spreadsheet') continue;
        var linkMatch = linkFile.getName().match(linkPattern);
        if (!linkMatch) continue;
        linkYears.push({
          year: linkMatch[1],
          name: linkFile.getName(),
          fileId: linkFile.getId(),
          url: linkFile.getUrl(),
          updatedAt: linkFile.getLastUpdated().toISOString()
        });
      }
      linkYears.sort(function (a, b) { return Number(b.year) - Number(a.year); });
      output.data = linkYears;
      output.message = '已讀取年度帳本試算表清單';
    }

    // ======== 動作 0：列出此帳本資料夾中實際存在的年度試算表 ========
    else if (data.action === 'list_years') {
      var yearFolder = DriveApp.getFolderById(targetFolderId);
      var yearFiles = yearFolder.getFiles();
      var yearPattern = new RegExp('^(\\d+)' + fileSuffix + '$');
      var foundYears = {};
      while (yearFiles.hasNext()) {
        var yearFile = yearFiles.next();
        if (yearFile.getMimeType() !== 'application/vnd.google-apps.spreadsheet') continue;
        var yearMatch = yearFile.getName().match(yearPattern);
        if (yearMatch) foundYears[yearMatch[1]] = true;
      }
      output.data = Object.keys(foundYears).sort(function (a, b) { return Number(b) - Number(a); });
      output.message = '已讀取此帳本實際存在的年度檔案';
    }

    // ======== 動作 1：新增帳目 ========
    else if (data.action === 'add') {
      if (!data.date || !data.category || !cellText(data.item)) throw new Error('請填寫日期、分類及項目說明');
      var dateMatch = String(data.date).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      if (!dateMatch) throw new Error('日期格式錯誤');
      var yearAD = Number(dateMatch[1]);
      var monthNumber = Number(dateMatch[2]);
      var dayNumber = Number(dateMatch[3]);
      if (monthNumber < 1 || monthNumber > 12 || dayNumber < 1 || dayNumber > 31) throw new Error('日期超出有效範圍');
      var twYear = yearAD - 1911;
      var mm = ('0' + monthNumber).slice(-2);
      var dd = ('0' + dayNumber).slice(-2);
      var amountInfo = resolveAmountForWrite(data.amount, data.amountMode);
      if (!amountInfo.blank && !amountInfo.valid && !amountInfo.isText) throw new Error('金額請輸入數字、文字模式內容，或留白表示尚未填寫金額');

      var folder = DriveApp.getFolderById(targetFolderId);
      var expectedFileName = twYear + fileSuffix;
      var file = getSpreadsheetFile(folder, expectedFileName, true);
      var sheet = SpreadsheetApp.openById(file.getId()).getSheetByName(monthNumber + '月');
      if (!sheet) throw new Error('找不到工作表：' + monthNumber + '月');

      var allData = sheet.getDataRange().getValues();
      var colInfo = findCategoryInfo(allData, data.category);
      if (!colInfo) throw new Error('找不到分類：「' + data.category + '」。請確認它位於分類標題列，且欄位格式符合帳本結構。');

      mutationWriteStarted = true;
      var rowResult = ensureCategoryRows(sheet, allData, colInfo);
      allData = rowResult.allData;
      colInfo = rowResult.info;
      var emptyRow = rowResult.emptyRow;

      var textToWrite;
      // 固定支出維持原格式；家用帳本收入與一般支出一致，
      // 將民國日期、項目說明及數字金額寫入同一個說明欄。工作室舊式收入不改變。
      var keepPlainDetail = data.category === '固定支出' || (isStudio && data.category === '收入');
      if (keepPlainDetail) {
        textToWrite = cellText(data.item);
      } else {
        textToWrite = twYear + '/' + mm + '/' + dd + ' ' + cellText(data.item);
        if (amountInfo.valid) textToWrite += ' ' + String(amountInfo.number) + '元';
      }
      sheet.getRange(emptyRow + 1, colInfo.col).setValue(textToWrite);
      setAmountCell(sheet.getRange(emptyRow + 1, colInfo.col + 1), data.amount, amountInfo);
      output.message = (rowResult.expanded ? '已增加 10 列空欄位。' : '') + (amountInfo.blank ? '記帳成功（尚未填寫金額）' : (amountInfo.isText ? '記帳成功（文字金額）' : '記帳成功'));
    }

    // ======== 動作 2：同步下載資料 ========
    else if (data.action === 'sync_custom' || data.action === 'sync' || data.action === 'compare_records') {
      var allRecords = [];
      var folder = DriveApp.getFolderById(targetFolderId);
      // 可一次指定多個年度（前端預設每批 1 年），並以完整檔名比對，避免「10年」誤配到「110年」。
      var filesToSync = [];
      if (Array.isArray(data.targetYears) && data.targetYears.length) {
        var uniqueTargetYears = {};
        data.targetYears.forEach(function (yearValue) {
          var yearText = String(yearValue).trim();
          if (!/^\d+$/.test(yearText)) throw new Error('年度格式錯誤：' + yearText);
          if (uniqueTargetYears[yearText]) return;
          uniqueTargetYears[yearText] = true;
          filesToSync.push(getSpreadsheetFile(folder, yearText + fileSuffix, true));
        });
      } else if (data.targetYear) {
        filesToSync.push(getSpreadsheetFile(folder, String(data.targetYear).trim() + fileSuffix, true));
      } else {
        var allYearFiles = folder.getFiles();
        var suffixPattern = new RegExp('^(\\d+)' + fileSuffix + '$');
        while (allYearFiles.hasNext()) {
          var candidateFile = allYearFiles.next();
          if (candidateFile.getMimeType() === 'application/vnd.google-apps.spreadsheet' && suffixPattern.test(candidateFile.getName())) {
            filesToSync.push(candidateFile);
          }
        }
      }
      var recycleBin = ['不記帳', '給家用', '紅包收入(均記在各人帳上)：'];

      for (var fileIndex = 0; fileIndex < filesToSync.length; fileIndex++) {
        var file = filesToSync[fileIndex];
        var fileName = file.getName();
        var ssToSearch = SpreadsheetApp.openById(file.getId());
        var sheets = ssToSearch.getSheets();
        var rawYear = fileName.replace(fileSuffix, '').replace(/[^0-9]/g, '');
        var yearLabel = rawYear ? rawYear + '年' : fileName.replace(fileSuffix, '').trim();

        for (var s = 0; s < sheets.length; s++) {
          var sheet = sheets[s];
          var sheetName = sheet.getName().trim();
          var rawMonthNum = sheetName.replace(/[^0-9]/g, '');
          if (!rawMonthNum) continue;
          var monthNum = Number(rawMonthNum);
          if (monthNum < 1 || monthNum > 12) continue;
          var cleanMonthName = monthNum + '月';

          if (data.targetMonth && data.targetMonth !== '全部') {
            var targetMonths = Array.isArray(data.targetMonth) ? data.targetMonth : [data.targetMonth];
            if (targetMonths.indexOf(cleanMonthName) === -1) continue;
          }

          var allData = sheet.getDataRange().getValues();
          if (!allData || allData.length === 0) continue;
          var sectionRow = findExpenseSectionRow(allData);

          if (sectionRow >= 0) {
            // 收入：只讀取頂端「收入」區段，金額空白的說明也保留。
            var incomeTotal = findIncomeTotalRow(allData, sectionRow);
            if (incomeTotal >= 0) {
              pushBlockRecords(allRecords, allData, yearLabel, cleanMonthName, {
                name: '收入', col: 1, startRow: 1, totalRow: incomeTotal, headerRow: 0, section: 'income'
              }, recycleBin);
            }

            // 固定支出：標題在「固定支出／一般支出」區段列，資料從分類標題列下一行開始。
            var fixedInfo = {
              name: '固定支出', col: 1, startRow: sectionRow + 2,
              totalRow: findLastTotalRow(allData, 0, sectionRow + 2),
              headerRow: sectionRow, section: 'fixed'
            };
            pushBlockRecords(allRecords, allData, yearLabel, cleanMonthName, fixedInfo, recycleBin);

            // 一般支出：直接讀取「一般支出」下一列的各分類名稱，不看右側是否有金額。
            var categoryHeaderRow = sectionRow + 1;
            var maxCols = allData.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
            for (var c = 2; c < maxCols; c += 2) {
              var categoryName = cellText(allData[categoryHeaderRow] && allData[categoryHeaderRow][c]);
              if (!categoryName || categoryName === '一般支出' || categoryName === '固定支出' || categoryName === '合計') continue;
              var categoryInfo = {
                name: categoryName,
                col: c + 1,
                startRow: categoryHeaderRow + 1,
                totalRow: findLastTotalRow(allData, c, categoryHeaderRow + 1),
                headerRow: categoryHeaderRow,
                section: 'general'
              };
              pushBlockRecords(allRecords, allData, yearLabel, cleanMonthName, categoryInfo, recycleBin);
            }
          } else {
            // 沒有新式區段標記的舊工作室格式，使用舊版方式作備援，降低另一個帳本的相容風險。
            extractLegacyRecords(allRecords, allData, yearLabel, cleanMonthName, recycleBin, !isStudio);
          }

          // 圖表用的系統彙總資料維持原有格式。
          var summaryData = { income: 0, expense: 0, balance: 0 };
          var foundSummary = false;
          for (var r = 0; r < allData.length - 1; r++) {
            var rowStr = allData[r].join('');
            if (rowStr.indexOf('總收入') !== -1 || rowStr.indexOf('總支出') !== -1 || rowStr.indexOf('結餘') !== -1) {
              for (var cc = 0; cc < allData[r].length; cc++) {
                if (allData[r][cc] === undefined || allData[r][cc] === null) continue;
                var label = cellText(allData[r][cc]);
                if (allData[r + 1][cc] === undefined || allData[r + 1][cc] === null) continue;
                var targetValue = parseFloat(String(allData[r + 1][cc]).replace(/[^0-9.-]+/g, ''));
                if (!isNaN(targetValue)) {
                  if (label === '總收入' || label === '總收入:') { summaryData.income = targetValue; foundSummary = true; }
                  else if (label === '總支出' || label === '總支出:') { summaryData.expense = targetValue; foundSummary = true; }
                  else if (label === '結餘' || label === '結餘:' || label.indexOf('結餘(給家用)') !== -1) { summaryData.balance = targetValue; foundSummary = true; }
                }
              }
            }
          }
          if (foundSummary) {
            allRecords.push({ month: yearLabel + ' ' + cleanMonthName, category: '系統彙總', detail: '圖表統計用', amount: JSON.stringify(summaryData) });
          }
        }
      }
      if (data.action === 'compare_records') {
        // 只回傳差異，不把雲端資料寫回本機；前端必須先確認本機快取是完整歷年資料。
        if (!Array.isArray(data.localData)) throw new Error('本機比對資料格式錯誤');

        function comparisonAmountKey(value, textValue) {
          if (textValue !== undefined && textValue !== null && String(textValue).trim() !== '') return 'T:' + String(textValue).trim();
          var parsed = parseAmount(value);
          if (parsed.blank) return '';
          if (parsed.valid) return 'N:' + String(Math.round(parsed.number * 1000000) / 1000000);
          return 'T:' + parsed.raw;
        }
        function comparisonDateKey(record) {
          var match = String(record && record.detail || '').trim().match(/^(\d{2,4})[\/.-](\d{1,2})[\/.-](\d{1,2})(?:\s|$)/);
          if (!match) return '';
          return String(Number(match[1])) + '/' + ('0' + Number(match[2])).slice(-2) + '/' + ('0' + Number(match[3])).slice(-2);
        }
        function comparisonRecordKey(record) {
          return JSON.stringify([
            cellText(record && record.month),
            cellText(record && record.category),
            cellText(record && record.detail),
            comparisonAmountKey(record && record.amount, record && record.amountText)
          ]);
        }
        function comparisonGroupKey(record) {
          return JSON.stringify([
            cellText(record && record.month),
            cellText(record && record.category),
            comparisonDateKey(record)
          ]);
        }
        function comparisonRecordIsValid(record) {
          return !!record && cellText(record.month) && cellText(record.category) &&
            cellText(record.category) !== '系統彙總' && cellText(record.detail) !== '';
        }

        var localRowsForCompare = data.localData.filter(comparisonRecordIsValid);
        var cloudRowsForCompare = allRecords.filter(comparisonRecordIsValid);
        var usedLocal = {};
        var usedCloud = {};
        var exactCount = 0;
        var changedPairs = [];
        var ambiguousGroups = [];

        // 第一步：用完整四欄建立多重集合，先抵銷完全相同的紀錄；不會把相同帳目去重。
        var cloudByExactKey = {};
        cloudRowsForCompare.forEach(function (record, index) {
          var key = comparisonRecordKey(record);
          if (!cloudByExactKey[key]) cloudByExactKey[key] = [];
          cloudByExactKey[key].push(index);
        });
        localRowsForCompare.forEach(function (record, index) {
          var key = comparisonRecordKey(record);
          var candidates = cloudByExactKey[key];
          if (candidates && candidates.length) {
            usedLocal[index] = true;
            usedCloud[candidates.shift()] = true;
            exactCount++;
          }
        });

        // 第二步：只在同月份、同分類、同日期（一般支出說明內含日期）且雙方各剩一筆時，判定為可安全配對的內容差異。
        var localGroups = {};
        var cloudGroups = {};
        localRowsForCompare.forEach(function (record, index) {
          if (usedLocal[index]) return;
          var key = comparisonGroupKey(record);
          if (!localGroups[key]) localGroups[key] = [];
          localGroups[key].push(index);
        });
        cloudRowsForCompare.forEach(function (record, index) {
          if (usedCloud[index]) return;
          var key = comparisonGroupKey(record);
          if (!cloudGroups[key]) cloudGroups[key] = [];
          cloudGroups[key].push(index);
        });
        var groupKeys = {};
        Object.keys(localGroups).forEach(function (key) { groupKeys[key] = true; });
        Object.keys(cloudGroups).forEach(function (key) { groupKeys[key] = true; });

        Object.keys(groupKeys).forEach(function (key) {
          var left = localGroups[key] || [];
          var right = cloudGroups[key] || [];
          // 日期是唯一可用的舊資料身分線索；若說明沒有日期前綴，不能只靠「剛好各一筆」就猜成同一筆。
          var groupParts = JSON.parse(key);
          var hasDateIdentity = !!(groupParts && groupParts.length >= 3 && groupParts[2]);
          if (left.length === 1 && right.length === 1) {
            var li = left[0];
            var ci = right[0];
            var localCandidate = localRowsForCompare[li];
            var cloudCandidate = cloudRowsForCompare[ci];
            var sameDetail = cellText(localCandidate.detail) === cellText(cloudCandidate.detail);
            var sameAmount = comparisonAmountKey(localCandidate.amount, localCandidate.amountText) === comparisonAmountKey(cloudCandidate.amount, cloudCandidate.amountText);
            // 至少保留說明或金額其中一項相同，才接受為「同一筆內容遭修改」；兩者都不同時不冒險配對。
            if (sameDetail || (hasDateIdentity && sameAmount)) {
              usedLocal[li] = true;
              usedCloud[ci] = true;
              changedPairs.push({
                localIndex: li,
                cloudIndex: ci,
                localRecord: localCandidate,
                cloudRecord: cloudCandidate,
                reason: hasDateIdentity
                  ? '同月份、同分類、同日期，且說明或金額至少一項相同'
                  : '沒有日期前綴，但同月份、同分類、項目說明唯一相同（僅金額不同）'
              });
            } else {
              ambiguousGroups.push({
                localCount: 1,
                cloudCount: 1,
                localSamples: [localCandidate],
                cloudSamples: [cloudCandidate],
                reason: '日期相同，但說明及金額都不同，無法確定是修改同一筆或刪除後新增另一筆'
              });
              usedLocal[li] = true;
              usedCloud[ci] = true;
            }
          } else if (left.length && right.length) {
            ambiguousGroups.push({
              localCount: left.length,
              cloudCount: right.length,
              localSamples: left.map(function (i) { return localRowsForCompare[i]; }),
              cloudSamples: right.map(function (i) { return cloudRowsForCompare[i]; }),
              reason: !hasDateIdentity
                ? '紀錄沒有可辨識日期，無法確認是否為同一筆資料'
                : '同一月份／分類／日期有多筆候選，無法安全判斷是哪一筆被修改'
            });
            // 保持未配對狀態，避免把不確定項目誤列成可修復。
            left.forEach(function (i) { usedLocal[i] = true; });
            right.forEach(function (i) { usedCloud[i] = true; });
          }
        });

        var localOnly = [];
        var cloudOnly = [];
        localRowsForCompare.forEach(function (record, index) {
          if (!usedLocal[index]) localOnly.push(record);
        });
        cloudRowsForCompare.forEach(function (record, index) {
          if (!usedCloud[index]) cloudOnly.push(record);
        });

        output.data = {
          localTotal: localRowsForCompare.length,
          cloudTotal: cloudRowsForCompare.length,
          exactCount: exactCount,
          changed: changedPairs,
          localOnlyCount: localOnly.length,
          localOnly: localOnly,
          cloudOnlyCount: cloudOnly.length,
          cloudOnly: cloudOnly,
          ambiguousCount: ambiguousGroups.length,
          ambiguous: ambiguousGroups
        };
        output.message = '本機與雲端差異檢查完成';
      } else {
        output.data = allRecords;
        output.message = '同步資料讀取成功';
      }
    }

    // ======== 動作 3、4：編輯與刪除紀錄 ========
    else if (data.action === 'edit' || data.action === 'delete') {
      var monthMatch = String(data.month || '').match(/(\d+)年\s*(\d+)月/);
      if (!monthMatch) throw new Error('月份格式錯誤');
      var targetYear = monthMatch[1];
      var targetMonth = Number(monthMatch[2]);
      if (targetMonth < 1 || targetMonth > 12) throw new Error('月份超出有效範圍');

      var folder = DriveApp.getFolderById(targetFolderId);
      var file = getSpreadsheetFile(folder, targetYear + fileSuffix, true);
      var sheet = SpreadsheetApp.openById(file.getId()).getSheetByName(targetMonth + '月');
      if (!sheet) throw new Error('找不到工作表：' + targetMonth + '月');

      var allData = sheet.getDataRange().getValues();
      var oldCategory = data.action === 'edit' ? data.oldCategory : data.category;
      var oldDetail = data.action === 'edit' ? data.oldDetail : data.detail;
      var oldAmount = data.action === 'edit' ? data.oldAmount : data.amount;
      var oldInfo = findCategoryInfo(allData, oldCategory);
      if (!oldInfo) throw new Error('找不到原分類：「' + oldCategory + '」');

      var matchingRows = [];
      for (var r = oldInfo.startRow; r < Math.min(oldInfo.totalRow, allData.length); r++) {
        var row = allData[r] || [];
        if (cellText(row[oldInfo.col - 1]) === cellText(oldDetail) && amountMatches(row[oldInfo.col], oldAmount)) {
          matchingRows.push(r);
        }
      }
      if (matchingRows.length < 1) throw new Error('找不到該筆紀錄；雲端資料可能已改變，請重新檢查同步差異。');
      if (data.requireUniqueMatch === true && matchingRows.length !== 1) {
        throw new Error('雲端目前有 ' + matchingRows.length + ' 筆資料符合修復條件，無法確認唯一目標。為避免改錯帳，系統沒有修改任何資料。');
      }
      var rowTarget = matchingRows[0];

      if (data.action === 'delete') {
        // 不搬移其他資料列，保留使用者刻意留下的空白列；同步時會跳過空白列並繼續讀取下方資料。
        mutationWriteStarted = true;
        sheet.getRange(rowTarget + 1, oldInfo.col, 1, 2).clearContent();
        output.message = '刪除成功';
      } else {
        if (!cellText(data.newDetail)) throw new Error('項目說明不可空白');
        var newAmountInfo = resolveAmountForWrite(data.newAmount, data.amountMode);
        if (!newAmountInfo.blank && !newAmountInfo.valid && !newAmountInfo.isText) throw new Error('新金額請輸入數字、文字模式內容，或留白表示尚未填寫金額');

        if (cellText(data.newCategory) === cellText(data.oldCategory)) {
          mutationWriteStarted = true;
          sheet.getRange(rowTarget + 1, oldInfo.col).setValue(cellText(data.newDetail));
          setAmountCell(sheet.getRange(rowTarget + 1, oldInfo.col + 1), data.newAmount, newAmountInfo);
        } else {
          // 先確認新分類與可寫入列，再搬移資料，避免新分類已滿時先清掉原紀錄。
          var newInfo = findCategoryInfo(allData, data.newCategory);
          if (!newInfo) throw new Error('找不到新分類：「' + data.newCategory + '」');
          mutationWriteStarted = true;
          var rowResult = ensureCategoryRows(sheet, allData, newInfo);
          allData = rowResult.allData;
          newInfo = rowResult.info;
          var newRow = rowResult.emptyRow;

          sheet.getRange(newRow + 1, newInfo.col).setValue(cellText(data.newDetail));
          setAmountCell(sheet.getRange(newRow + 1, newInfo.col + 1), data.newAmount, newAmountInfo);
          sheet.getRange(rowTarget + 1, oldInfo.col, 1, 2).clearContent();
        }
        output.message = (typeof rowResult !== 'undefined' && rowResult.expanded ? '已增加 10 列空欄位。' : '') + '修改成功';
      }
    }

    // ======== 動作 5：自動背景備份 ========
    else if (data.action === 'auto_backup') {
      var folder = DriveApp.getFolderById(targetFolderId);
      var backupFileName = (isStudio ? '工作室帳本' : '家用雲帳本') + '_最新自動備份.json';
      var backupFiles = folder.getFilesByName(backupFileName);
      if (backupFiles.hasNext()) backupFiles.next().setContent(JSON.stringify(data.data));
      else folder.createFile(backupFileName, JSON.stringify(data.data), MimeType.PLAIN_TEXT);
      output.message = '自動備份成功';
    }

    // ======== 動作 6：從雲端還原 ========
    else if (data.action === 'restore_from_cloud') {
      var folder = DriveApp.getFolderById(targetFolderId);
      var backupFileName = (isStudio ? '工作室帳本' : '家用雲帳本') + '_最新自動備份.json';
      var backupFiles = folder.getFilesByName(backupFileName);
      if (backupFiles.hasNext()) {
        output.data = backupFiles.next().getBlob().getDataAsString();
        output.message = '雲端備份檔讀取成功';
      } else {
        throw new Error('雲端找不到備份檔：' + backupFileName);
      }
    }

    else {
      throw new Error('未知的動作：' + data.action);
    }

  } catch (error) {
    output.status = mutationWriteStarted ? 'pending' : 'error';
    output.message = mutationWriteStarted
      ? '雲端操作可能已部分寫入，系統已暫停重送。請先核對雲端帳目；確認前不要重複執行。'
      : (error && error.message ? error.message : String(error));
  }

  output.elapsedMs = new Date().getTime() - requestStartedAt;
  return ContentService.createTextOutput(JSON.stringify(output)).setMimeType(ContentService.MimeType.JSON);
}

// 舊版工作室帳本相容備援：只有在工作表沒有「固定支出／一般支出」新式區段時才會使用。
function extractLegacyRecords(allRecords, allData, yearLabel, monthLabel, recycleBin, allowTextAmounts) {
  function txt(value) { return value === undefined || value === null ? '' : String(value).trim(); }
  function amt(value) {
    if (value === undefined || value === null || String(value).trim() === '') return { blank: true, valid: false, number: null, raw: '' };
    var cleaned = String(value).replace(/,/g, '').replace(/元$/, '').trim();
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(cleaned)) return { blank: false, valid: false, number: null, raw: String(value).trim() };
    var number = Number(cleaned);
    return isFinite(number) ? { blank: false, valid: true, number: number, raw: String(value).trim() } : { blank: false, valid: false, number: null, raw: String(value).trim() };
  }

  var maxCols = allData.reduce(function (max, row) { return Math.max(max, row.length); }, 0);
  for (var c = 0; c < maxCols; c += 2) {
    var totals = [];
    for (var r = 0; r < allData.length; r++) if (txt(allData[r][c]) === '合計') totals.push(r);
    for (var i = 0; i < totals.length; i++) {
      var totalRow = totals[i];
      var searchStart = i === 0 ? 0 : totals[i - 1] + 1;
      var category = '';
      var startData = searchStart;
      if (c === 0 && i === 0) {
        category = '收入';
        startData = 1;
      } else {
        var potentialTitle = '';
        for (var rr = searchStart; rr < totalRow; rr++) {
          var detail = txt(allData[rr][c]);
          var amount = amt(allData[rr][c + 1]);
          if (detail) {
            if (!amount.valid && !(allowTextAmounts && !amount.blank)) potentialTitle = detail;
            else if (!category && potentialTitle) { category = potentialTitle; startData = rr; break; }
          }
        }
        if (!category) continue;
      }
      if (recycleBin.indexOf(category) !== -1) continue;
      for (var rowIndex = startData; rowIndex < totalRow; rowIndex++) {
        var textCell = txt(allData[rowIndex][c]);
        var amountInfo = amt(allData[rowIndex][c + 1]);
        var isTextAmount = !amountInfo.blank && !amountInfo.valid && !!allowTextAmounts;
        if (!textCell || (!amountInfo.blank && !amountInfo.valid && !isTextAmount)) continue;
        allRecords.push({
          month: yearLabel + ' ' + monthLabel,
          category: category,
          detail: textCell,
          amount: amountInfo.blank ? '' : (isTextAmount ? '0' : String(amountInfo.number)),
          ...(isTextAmount ? { amountText: amountInfo.raw } : {})
        });
      }
    }
  }
}
