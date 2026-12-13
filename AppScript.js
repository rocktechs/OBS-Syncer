const TARGET_SHEET_NAME = '團序表 (自動發布)';
const CHECKBOX_HEADERS = ['準備中', '正在演出'];
// 選填：若想加上簡單存取保護，可自訂任意英數字串（HTML 面板需填相同密鑰）
const API_TOKEN = '';

function onEdit(e) {
  if (!e || !e.range) return;

  const range = e.range;
  // 只在單一核取方塊被打勾時觸發
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;
  if (e.value !== 'TRUE' && e.value !== true) return;

  const sheet = range.getSheet();
  if (sheet.getName() !== TARGET_SHEET_NAME) return;

  const editedRow = range.getRow();
  const editedCol = range.getColumn();
  if (editedRow < 2) return;

  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const targetCols = CHECKBOX_HEADERS
    .map(name => headers.indexOf(name) + 1)
    .filter(col => col > 0);

  if (!targetCols.includes(editedCol)) return;

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(5000)) return;

  try {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    const numRows = lastRow - 1;
    targetCols.forEach(col => {
      const colRange = sheet.getRange(2, col, numRows, 1);
      const values = colRange.getValues();
      let changed = false;

      for (let i = 0; i < values.length; i++) {
        const row = i + 2;
        if (col === editedCol && row === editedRow) {
          if (values[i][0] !== true) {
            values[i][0] = true;
            changed = true;
          }
          continue;
        }
        if (values[i][0] === true) {
          values[i][0] = false;
          changed = true;
        }
      }

      if (changed) {
        colRange.setValues(values);
      }
    });

    // 確保寫入完成後才釋放鎖，讓 doGet 讀到最終單選狀態
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  try {
    if (API_TOKEN && (!e || !e.parameter || e.parameter.token !== API_TOKEN)) {
      return jsonResponse({ ok: false, error: 'Unauthorized: 存取密鑰不符' });
    }

    // 與 onEdit 共用文件鎖，確保等 onEdit 清空其餘核取方塊後才讀取
    const lock = LockService.getDocumentLock();
    if (!lock.tryLock(3000)) {
      return jsonResponse({ ok: true, status: 'updating', scene: null });
    }

    try {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet = ss.getSheetByName(TARGET_SHEET_NAME);
      if (!sheet) {
        return jsonResponse({ ok: false, error: '找不到工作表：' + TARGET_SHEET_NAME });
      }

      const lastRow = sheet.getLastRow();
      const lastCol = sheet.getLastColumn();
      if (lastRow < 2 || lastCol < 1) {
        return jsonResponse({ ok: true, status: 'idle', scene: null });
      }

      const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      const headers = values[0];

      const prepIdx = headers.indexOf('準備中');
      const liveIdx = headers.indexOf('正在演出');
      if (prepIdx === -1 && liveIdx === -1) {
        return jsonResponse({ ok: false, error: '找不到「準備中」或「正在演出」欄位' });
      }

      const checked = [];
      for (let r = 1; r < values.length; r++) {
        if (prepIdx !== -1 && values[r][prepIdx] === true) {
          checked.push({ row: r + 1, scene: '準備中' });
        }
        if (liveIdx !== -1 && values[r][liveIdx] === true) {
          checked.push({ row: r + 1, scene: '正在演出' });
        }
      }

      // 若當下有超過 1 格為 TRUE，代表 onEdit 正在執行中，通知本機端等下一輪
      if (checked.length > 1) {
        return jsonResponse({ ok: true, status: 'updating', scene: null, checkedCount: checked.length });
      }

      if (checked.length === 0) {
        return jsonResponse({ ok: true, status: 'idle', scene: null });
      }

      const active = checked[0];
      const displayRow = sheet.getRange(active.row, 1, 1, lastCol).getDisplayValues()[0];
      const getField = (name) => {
        const idx = headers.indexOf(name);
        return idx !== -1 ? displayRow[idx] : '';
      };

      return jsonResponse({
        ok: true,
        status: 'ready',
        scene: active.scene,
        row: active.row,
        time: getField('時間'),
        company: getField('公司'),
        band: getField('樂團名稱'),
        displayName: getField('完整團名'),
        timestamp: Date.now()
      });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
