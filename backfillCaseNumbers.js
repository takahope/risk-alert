/**
 * 補填 SystemLogs 近一個月內的案件編號 (M 欄)
 * 依據 G 欄的 Message ID 從 Gmail 取得信件主旨，擷取 5 碼案件編號（例如 #11111 或 ＃11111）並回填至 M 欄 (Case Number)
 * 可直接在 Google Apps Script 編輯器上方函式選單中選擇此函式並點擊「執行」
 *
 * @returns {string} 執行結果統計摘要
 */
function backfillRecentCaseNumbers() {
  const ONE_MONTH_MS = 30 * 24 * 60 * 60 * 1000;
  const now = Date.now();

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) {
    console.error('找不到 Log 工作表: ' + CONFIG.LOG_SHEET_NAME);
    return '錯誤：找不到 Log 工作表';
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    console.log('沒有任何資料記錄');
    return '無資料';
  }

  // 確保 M1 欄位標題為 Case Number
  const headerM = sheet.getRange(1, 13).getValue();
  if (!headerM || headerM === '') {
    sheet.getRange(1, 13).setValue('Case Number');
  }

  const data = sheet.getRange(2, 1, lastRow - 1, 13).getDisplayValues();
  let updatedCount = 0;
  let skippedAlreadyFilled = 0;
  let skippedOlderThanMonth = 0;
  let skippedNoMsgId = 0;
  let notFoundInSubject = 0;
  let fetchFailed = 0;

  console.log(`開始掃描 SystemLogs，共 ${data.length} 筆紀錄...`);

  for (let i = 0; i < data.length; i++) {
    const actualRow = i + 2;
    const emailDateStr = data[i][5];    // F 欄 (Email Date)
    const msgId = data[i][6];           // G 欄 (Message ID)
    const existingCaseNo = data[i][12]; // M 欄 (Case Number)

    // 1. 檢查有無 Message ID
    if (!msgId || msgId.trim() === '') {
      skippedNoMsgId++;
      continue;
    }

    // 2. 檢查是否已填入案件編號
    if (existingCaseNo && existingCaseNo.trim() !== '') {
      skippedAlreadyFilled++;
      continue;
    }

    // 3. 解析信件日期並檢查是否在近一個月內
    if (!emailDateStr) {
      skippedOlderThanMonth++;
      continue;
    }
    const parsedDate = new Date(String(emailDateStr).trim().replace(' ', 'T'));
    if (isNaN(parsedDate.getTime()) || (now - parsedDate.getTime() > ONE_MONTH_MS)) {
      skippedOlderThanMonth++;
      continue;
    }

    // 4. 透過 Message ID 讀取 Gmail 原始信件並擷取案件編號
    try {
      const message = GmailApp.getMessageById(msgId);
      if (!message) {
        fetchFailed++;
        console.warn(`⚠️ 第 ${actualRow} 列 (${emailDateStr}): 找不到對應的 Gmail 郵件 (Message ID: ${msgId})`);
        continue;
      }

      const subject = message.getSubject() || '';
      const match = subject.match(/[#＃](\d{5})/);
      if (match) {
        const caseNumber = `#${match[1]}`;
        sheet.getRange(actualRow, 13).setValue(caseNumber);
        updatedCount++;
        console.log(`✅ 第 ${actualRow} 列 [${emailDateStr}] 補填成功: ${caseNumber} (主旨: ${subject})`);
      } else {
        notFoundInSubject++;
        console.log(`ℹ️ 第 ${actualRow} 列 [${emailDateStr}] 主旨無 5 碼案件編號 (主旨: ${subject})`);
      }
    } catch (e) {
      fetchFailed++;
      console.warn(`⚠️ 第 ${actualRow} 列讀取信件失敗: ${e.message}`);
    }
  }

  // 確保試算表寫入立即刷新
  SpreadsheetApp.flush();

  const summary = `\n===== 補填案件編號完成 =====\n` +
    `- 成功補填案件編號：${updatedCount} 筆\n` +
    `- 主旨未包含案件編號：${notFoundInSubject} 筆\n` +
    `- 已有編號略過：${skippedAlreadyFilled} 筆\n` +
    `- 超過一個月略過：${skippedOlderThanMonth} 筆\n` +
    `- 缺少 Message ID：${skippedNoMsgId} 筆\n` +
    `- 讀取信件失敗/信件已刪除：${fetchFailed} 筆\n` +
    `============================`;

  console.log(summary);
  return summary;
}
