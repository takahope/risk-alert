/**
 * @fileoverview Gmail 自動回覆與轉寄處理器 (含儀表板後端)
 * @description 讀取郵件 -> 比對資產 -> 建立草稿 -> 寫入Log -> 提供儀表板資料。
 * @author Google Apps Script Expert
 */

// ==========================================
// 2. 網頁應用程式與設定 API (Web App & Settings)
// ==========================================

const ALERT_FORWARD_SENDER_NAME = '[資安預警情資通報]';
const ALERT_REPLY_SENDER_NAME = '臺灣人體生物資料庫';

function withAlertSenderName(options) {
  const mergedOptions = options ? Object.assign({}, options) : {};
  mergedOptions.name = ALERT_FORWARD_SENDER_NAME;
  return mergedOptions;
}

function withAlertReplySenderName(options) {
  const mergedOptions = options ? Object.assign({}, options) : {};
  mergedOptions.name = ALERT_REPLY_SENDER_NAME;
  return mergedOptions;
}

function doGet(e) {
  // 依 e.parameter 路由：互動信按鈕點擊 → 執行回信動作並回傳確認頁；否則顯示儀表板
  if (e && e.parameter && e.parameter.action === 'usageReply') {
    return handleEmailButtonReply(e.parameter);
  }
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('資安預警即時儀表板')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

// ==========================================
// 2.1 互動式（動態）確認郵件 - Web App 動作處理
// ==========================================

/**
 * 取得本 Web App 的 /exec 網址，用於組合互動信按鈕連結
 * 優先使用 CONFIG.WEB_APP_URL（固定網址），確保觸發器執行時網址一致
 */
function getWebAppUrl() {
  // 優先使用 env.js 中的固定網址
  if (CONFIG.WEB_APP_URL && CONFIG.WEB_APP_URL.trim() !== '') {
    return CONFIG.WEB_APP_URL.trim();
  }
  
  // 回退至動態取得（可能因觸發器版本不同而不一致）
  console.warn('⚠️ 未設定 CONFIG.WEB_APP_URL，使用動態取得的網址（可能不穩定）');
  return ScriptApp.getService().getUrl();
}

/**
 * 以 HMAC-SHA256 + Base64 對 payload 簽章，防止偽造按鈕連結參數
 * @param {string} payload - 例如 `${msgId}|${status}`
 * @returns {string} URL-safe Base64 token
 */
function makeActionToken(payload) {
  const raw = Utilities.computeHmacSha256Signature(payload, CONFIG.ACTION_SECRET || '');
  return Utilities.base64EncodeWebSafe(raw);
}

/**
 * 驗證 token 是否與 payload 相符
 */
function verifyActionToken(payload, token) {
  if (!token) return false;
  return makeActionToken(payload) === token;
}

/**
 * 透過 Gmail Message ID 在 SystemLogs 找到對應列（G 欄為 Message ID）
 * @param {string} msgId
 * @returns {{row:number, data:string[]}|null}
 */
function findLogRowByMessageId(msgId) {
  if (!msgId) return null;
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) return null;
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return null;
  // 一次讀取 A:M，G 欄（index 6）為 Message ID
  const values = sheet.getRange(2, 1, lastRow - 1, 13).getDisplayValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][6]) === String(msgId)) {
      return { row: i + 2, data: values[i] };
    }
  }
  return null;
}

/**
 * 產生互動信的確認結果頁（HtmlService）
 */
function renderActionResultPage(title, message, isError) {
  const color = isError ? '#c5221f' : '#188038';
  const icon = isError ? '⚠️' : '✅';
  const html = `
    <!DOCTYPE html><html><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <style>
      body { font-family: -apple-system, "Microsoft JhengHei", sans-serif; background:#f5f7fa; margin:0; padding:40px 16px; }
      .card { max-width:480px; margin:0 auto; background:#fff; border-radius:12px; padding:32px 28px; box-shadow:0 4px 16px rgba(0,0,0,0.08); text-align:center; }
      .icon { font-size:48px; }
      h2 { color:${color}; margin:12px 0 8px; }
      p { color:#444; line-height:1.7; white-space:pre-wrap; word-break:break-word; }
    </style></head><body>
      <div class="card">
        <div class="icon">${icon}</div>
        <h2>${title}</h2>
        <p>${message}</p>
        <p style="color:#999; font-size:13px;">您可以關閉此視窗。</p>
      </div>
    </body></html>`;
  return HtmlService.createHtmlOutput(html).setTitle(title);
}

/**
 * 處理互動信按鈕點擊：以部署者身分將原始信件回覆給原始寄件者（模擬資訊組同仁回覆），
 * 並更新 SystemLogs 該列使用狀態。
 * @param {Object} params - e.parameter（action, status, msgId, op, token, test, testId）
 */
function handleEmailButtonReply(params) {
  try {
    const status = params.status;
    const msgId = params.msgId || '';
    const op = params.op || '';

    if (status !== '未使用' && status !== '已處理') {
      return renderActionResultPage('連結無效', '無法辨識的動作參數。', true);
    }

    // 測試信走測試分支；testId 會把同一輪測試信的多個按鈕鎖在同一個防重複群組。
    const testId = params.testId || '';
    if (params.test === '1' && !testId) {
      return renderActionResultPage('測試連結無效', '此測試連結缺少測試批次 ID，請重新寄送測試互動信。', true);
    }
    const payload = params.test === '1' ? `TEST|${testId}|${status}` : `${msgId}|${status}`;
    if (!verifyActionToken(payload, params.token)) {
      return renderActionResultPage('驗證失敗', '此連結的簽章不正確或已被竄改，動作已拒絕。', true);
    }

    if (params.test === '1') {
      return handleTestButtonReply(params);
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      // 正式流程
      const logRow = findLogRowByMessageId(msgId);
      if (!logRow) {
        return renderActionResultPage('找不到紀錄', '找不到對應的警訊紀錄，可能已被刪除。', true);
      }
      const warningName = logRow.data[2];   // C 欄
      const matchedAsset = logRow.data[3];  // D 欄
      const existingUsageStatus = String(logRow.data[8] || '').trim(); // I 欄
      const existingOperator = String(logRow.data[9] || '').trim();    // J 欄

      if (existingUsageStatus === '未使用' || existingUsageStatus === '已處理') {
        const handledBy = existingOperator || '其他同仁';
        return renderActionResultPage(
          '此警訊已處理',
          `「${warningName}」已由 ${handledBy} 標記為「${existingUsageStatus}」。\n本次點擊未再次寄信，也未覆寫原紀錄。`,
          false
        );
      }

      const originalMessage = findMessageById(msgId);
      if (!originalMessage) {
        return renderActionResultPage('找不到原始信件', '無法在信箱中找到原始信件，可能已被刪除或封存。', true);
      }

      // 操作者以點擊當下的登入帳號為準（同網域時 getActiveUser 會回傳點擊者本人），
      // 取不到時才退回按鈕 URL 內的 op 參數。注意：不可退回 getEffectiveUser，否則會誤記成擁有者本人。
      const operatorEmail = Session.getActiveUser().getEmail() || op || '';
      const opInfo = operatorEmail ? getUserDisplayName(operatorEmail) : { displayName: '資訊組同仁' };
      const opDisplayName = opInfo.displayName || operatorEmail || '資訊組同仁';

      // 回信帶入原信的完整內容說明（SystemLogs 的警訊名稱只含第一行）
      const contentDescription = getContentDescriptionFromMessage(originalMessage);

      let replyBody;
      let replyHtmlBody;
      if (status === '未使用') {
        replyBody = buildNotInUseReplyBody(warningName, matchedAsset, opDisplayName, contentDescription);
        replyHtmlBody = buildNotInUseReplyHtml(warningName, matchedAsset, opDisplayName, contentDescription);
      } else {
        const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
        replyBody = buildProcessedReplyBody(warningName, matchedAsset, opDisplayName, timestamp, contentDescription);
        replyHtmlBody = buildProcessedReplyHtml(warningName, matchedAsset, opDisplayName, timestamp, contentDescription);
      }

      // 依狀態套用對應 CC 設定（未使用 → K 欄 notInUseCc；已處理 → L 欄 processedCc）
      const settings = getSystemSettings();
      const ccList = status === '未使用' ? settings.notInUseCc : settings.processedCc;
      const replyOptions = { htmlBody: replyHtmlBody };
      if (ccList && ccList.trim()) {
        replyOptions.cc = ccList.trim();
      }

      // 回覆原始寄件者（模擬資訊組回覆）
      originalMessage.reply(replyBody, withAlertReplySenderName(replyOptions));

      // 更新 SystemLogs 該列使用狀態與操作者
      const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
      markLogRowUsage(sheet, logRow.row, status, operatorEmail || '互動信回覆');

      if (settings.chatNotify) {
        const ccInfo = replyOptions.cc ? `\nCC：${replyOptions.cc}` : '';
        sendToChat(`📨 **[互動信回覆] 已回覆原始寄件者**\n警訊：${warningName}\n動作：${status}\n操作者：${opDisplayName}${ccInfo}`);
      }

      return renderActionResultPage(
        `已回覆：${status}`,
        `已將「${warningName}」以「${status}」回覆給原始寄件者。\n操作者：${opDisplayName}`,
        false
      );
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error('處理互動信按鈕失敗: ' + err.message);
    return renderActionResultPage('處理失敗', '系統處理時發生錯誤：' + err.message, true);
  }
}

/**
 * 處理測試互動信按鈕點擊：不回覆真實原始寄件者，而是把「將回覆給原始寄件者的內容」
 * 模擬僅寄一封到 PERSON_A_EMAIL（不附加 CC），方便端到端驗證且不打擾他人。
 */
function handleTestButtonReply(params) {
  try {
    const status = params.status;
    const op = params.op || CONFIG.PERSON_B_EMAIL || CONFIG.PERSON_A_EMAIL;
    const testId = params.testId || '';

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const handledTestClick = getHandledTestClick(testId);
      if (handledTestClick) {
        return renderActionResultPage(
          '測試已處理',
          `此輪測試已由 ${handledTestClick.operator || '其他同仁'} 點選「${handledTestClick.status || '未知狀態'}」。\n本次點擊未再次寄送模擬回覆信。`,
          false
        );
      }

      const personAEmail = String(CONFIG.PERSON_A_EMAIL || '').trim();
      if (!personAEmail) {
        return renderActionResultPage(
          '測試設定未完成',
          '尚未在 env.js 設定 CONFIG.PERSON_A_EMAIL，無法寄送測試模擬回覆信。',
          true
        );
      }

      const opInfo = getUserDisplayName(op);
      const opDisplayName = opInfo.displayName || op;

      // 實際點擊者：以 getActiveUser 解析（同網域時應回傳點擊者本人），用於驗證身分解析是否如預期
      const clickerEmail = Session.getActiveUser().getEmail();
      const clickerInfo = clickerEmail ? getUserDisplayName(clickerEmail) : null;
      const clickerLabel = clickerEmail
        ? `${(clickerInfo && clickerInfo.displayName) || clickerEmail}（${clickerEmail}）`
        : '（取不到 —— 可能跨網域、未登入網域帳號，或瀏覽器同時登入多個 Google 帳號）';
      const handledOperator = (clickerInfo && clickerInfo.displayName) || clickerEmail || opDisplayName;

      const sampleWarning = '【測試】Apache HTTP Server 多個安全漏洞 (CVE-2024-TEST)';
      const sampleAsset = 'Apache HTTP Server';
      // 範例內容說明（多行），用來驗證正式回信中「內容說明」區塊的版面
      const sampleContent = extractContentDescription(
        '內容說明：\n' +
        '研究人員發現Apache HTTP Server存在2項高風險安全漏洞(CVE-2024-TEST1及CVE-2024-TEST2)，請儘速確認並進行處置。\n' +
        '【CVE-2024-TEST1】\n' +
        '範例漏洞一的說明文字。\n\n' +
        '【CVE-2024-TEST2】\n' +
        '範例漏洞二的說明文字。\n' +
        '影響平台：Apache HTTP Server 2.4.0 至 2.4.58'
      );

      let replyBody;
      let replyHtmlBody;
      if (status === '未使用') {
        replyBody = buildNotInUseReplyBody(sampleWarning, sampleAsset, handledOperator, sampleContent);
        replyHtmlBody = buildNotInUseReplyHtml(sampleWarning, sampleAsset, handledOperator, sampleContent);
      } else {
        const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
        replyBody = buildProcessedReplyBody(sampleWarning, sampleAsset, handledOperator, timestamp, sampleContent);
        replyHtmlBody = buildProcessedReplyHtml(sampleWarning, sampleAsset, handledOperator, timestamp, sampleContent);
      }

      // 測試模式絕不實際寄送 CC，僅於信件內文列出正式流程預期會套用的 CC 設定供核對
      const settings = getSystemSettings();
      const plannedCc = String((status === '未使用' ? settings.notInUseCc : settings.processedCc) || '').trim();
      const sendOptions = {};
      const ccInfo = plannedCc
        ? `\n預期正式流程 CC：${plannedCc}（測試模式不實際寄送 CC）`
        : '\n預期正式流程 CC：（未設定）';

      const subject = `[測試回覆模擬] 資訊組點選「${status}」將回覆給原始寄件者的內容`;
      const body = `這是一封「測試模擬」郵件（非正式回覆）。

資訊組同仁（最終署名：${handledOperator}）在測試互動信中點了「${status}」。
實際點擊者（getActiveUser 解析）：${clickerLabel}
在正式流程中，系統會以下列內容回覆原始寄件者：${ccInfo}

----------（將回覆給原始寄件者的內容）----------
${replyBody}
------------------------------------------------

若以上內容正確，表示互動信回覆流程運作正常。`;

      sendOptions.htmlBody = buildReplyEmailHtmlWrapper([
        '<p style="margin:0 0 12px 0;">這是一封「測試模擬」郵件（非正式回覆）。</p>',
        `<p style="margin:0 0 12px 0;">資訊組同仁（最終署名：${escapeHtmlForEmail(handledOperator)}）在測試互動信中點了「${escapeHtmlForEmail(status)}」。<br>實際點擊者（getActiveUser 解析）：${escapeHtmlForEmail(clickerLabel)}<br>在正式流程中，系統會以下列內容回覆原始寄件者：${escapeHtmlForEmail(ccInfo.trim())}</p>`,
        '<p style="margin:0 0 8px 0;color:#475569;font-size:13px;">----------（將回覆給原始寄件者的內容）----------</p>',
        '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;margin:16px 0;"><tr><td bgcolor="#f8fafc" style="background-color:#f8fafc;border:1px solid #cbd5e1;padding:16px;">' + replyHtmlBody + '</td></tr></table>',
        '<p style="margin:0;">若以上內容正確，表示互動信回覆流程運作正常。</p>'
      ].join(''));

      GmailApp.sendEmail(personAEmail, subject, body, withAlertReplySenderName(sendOptions));
      markTestClickHandled(testId, status, handledOperator);

      return renderActionResultPage(
        `測試成功：${status}`,
        `已將模擬回覆內容僅寄到 ${personAEmail}（不附加 CC），請至該信箱確認回覆樣態。\n實際點擊者（getActiveUser 解析）：${clickerLabel}`,
        false
      );
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    console.error('處理測試互動信按鈕失敗: ' + err.message);
    return renderActionResultPage('測試失敗', '系統處理時發生錯誤：' + err.message, true);
  }
}

function getHandledTestClick(testId) {
  const raw = PropertiesService.getScriptProperties().getProperty(getTestClickPropertyKey(testId));
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return { status: '已處理', operator: '其他同仁' };
  }
}

function markTestClickHandled(testId, status, operator) {
  const payload = {
    status: status,
    operator: operator,
    handledAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
  };
  PropertiesService.getScriptProperties().setProperty(getTestClickPropertyKey(testId), JSON.stringify(payload));
}

function getTestClickPropertyKey(testId) {
  return 'INTERACTIVE_TEST_CLICK_' + String(testId || '').replace(/[^A-Za-z0-9_-]/g, '');
}

/**
 * 後端 HTML 跳脫（避免警訊/原信內容破壞郵件 HTML）
 */
function escapeHtmlForEmail(text) {
  return String(text == null ? '' : text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * 將多行文字跳脫後轉成 HTML <br> 換行（相容 Classic Outlook，不依賴 white-space: pre-line）
 */
function formatMultilineForEmailHtml(text) {
  return escapeHtmlForEmail(text).replace(/\r\n|\r|\n/g, '<br>');
}

/**
 * 組合單顆互動按鈕連結（Gmail 相容的 <a> 樣式按鈕）
 */
function buildActionButton(label, color, status, msgId, op, isTest, testId) {
  const payload = isTest ? `TEST|${testId || ''}|${status}` : `${msgId}|${status}`;
  const token = makeActionToken(payload);
  const params = [
    'action=usageReply',
    'status=' + encodeURIComponent(status),
    'msgId=' + encodeURIComponent(msgId),
    'op=' + encodeURIComponent(op || ''),
    'token=' + encodeURIComponent(token)
  ];
  if (isTest) {
    params.push('test=1');
    params.push('testId=' + encodeURIComponent(testId || ''));
  }
  const url = getWebAppUrl() + '?' + params.join('&');
  return `<a href="${url}" target="_blank" style="display:inline-block; margin:6px 8px; padding:12px 28px; background:${color}; color:#ffffff; text-decoration:none; border-radius:6px; font-size:15px; font-weight:bold;">${label}</a>`;
}

/**
 * 產生互動確認信的 HTML 內容
 * @param {Object} opts - { warningName, matchedAsset, originalMessage, op, isTest, testId, reminderType }
 */
function buildInteractiveNotifyHtml(opts) {
  const warningName = escapeHtmlForEmail(opts.warningName);
  const assetLine = opts.matchedAsset
    ? `命中資產：<strong>${escapeHtmlForEmail(opts.matchedAsset)}</strong>`
    : '命中資產：<strong>無命中（一律轉寄確認）</strong>';

  let from = '', date = '', subject = '', originalBody = '';
  if (opts.originalMessage) {
    from = escapeHtmlForEmail(opts.originalMessage.getFrom());
    date = escapeHtmlForEmail(opts.originalMessage.getDate());
    subject = escapeHtmlForEmail(opts.originalMessage.getSubject());
    originalBody = escapeHtmlForEmail(opts.originalMessage.getPlainBody());
  } else {
    subject = warningName;
    originalBody = '（測試信，無真實原始信件內容）';
  }

  const msgId = opts.originalMessage ? opts.originalMessage.getId() : '';
  const notUseBtn = buildActionButton('未使用', '#e8710a', '未使用', msgId, opts.op, opts.isTest, opts.testId);
  const doneBtn = buildActionButton('已處理', '#188038', '已處理', msgId, opts.op, opts.isTest, opts.testId);

  const testBanner = opts.isTest
    ? `<div style="background:#fff3cd; color:#8a6d00; padding:10px 14px; border-radius:6px; margin-bottom:16px; font-size:14px;">這是一封<strong>測試互動信</strong>（僅寄給測試收件人，不附加 CC）。第一個有效點擊會將「將回覆給原始寄件者的內容」僅模擬寄到 ${escapeHtmlForEmail(CONFIG.PERSON_A_EMAIL)}（不附加 CC）；同一輪測試後續點擊只會顯示已處理，不會再次寄信。</div>`
    : '';

  let reminderBanner = '';
  if (opts.reminderType === 'twoWeeks') {
    reminderBanner = `
        <div style="background:#fff3cd; border-left:4px solid #f57c00; color:#8a6d00; padding:12px 16px; border-radius:4px; margin-bottom:18px; font-size:14px; line-height:1.6;">
          <strong>⚠️【即將逾期提醒】</strong><br>
          此資安預警案件自收到日起已<strong>超過兩星期</strong>尚未回覆處理狀況。<br>
          <span style="color:#b26a00; font-weight:bold;">※ 若再 2 週未回覆處理，資服處將會寄送逾期通知。</span><br>
          請儘速於本信確認處置狀態，點擊下方「未使用」或「已處理」按鈕回覆。
        </div>`;
  } else if (opts.reminderType === 'oneMonth') {
    reminderBanner = `
        <div style="background:#fce8e6; border-left:4px solid #d93025; color:#a50e0e; padding:12px 16px; border-radius:4px; margin-bottom:18px; font-size:14px; line-height:1.6;">
          <strong>⏰【逾期一個月提醒】</strong><br>
          此資安預警案件自收到日起已<strong>超過一個月</strong>尚未回覆處理狀況，請儘速確認並點擊下方按鈕處置。
        </div>`;
  }

  return `
  <!DOCTYPE html>
  <html>
    <head>
      <meta charset="UTF-8">
    </head>
    <body>
      <div style="font-family:-apple-system,'Microsoft JhengHei',sans-serif; max-width:640px; margin:0 auto; color:#333;">
        ${testBanner}
        ${reminderBanner}
        <h2 style="color:#1a73e8; font-size:20px;">資安預警 - 請確認此資產處理狀態</h2>
        <p style="line-height:1.7;">親愛的資訊組同仁您好，系統偵測到以下漏洞預警，請於本信中直接確認此資產的處理狀態。點擊按鈕後，系統會以您的名義回覆原始寄件者。</p>
        <table style="width:100%; border-collapse:collapse; margin:16px 0; font-size:14px;">
          <tr><td style="padding:8px 0; width:90px; color:#666;">警訊名稱</td><td style="padding:8px 0;"><strong>${warningName}</strong></td></tr>
          <tr><td style="padding:8px 0; color:#666;">資產比對</td><td style="padding:8px 0;">${assetLine}</td></tr>
          <tr><td style="padding:8px 0; color:#666;">原始寄件者</td><td style="padding:8px 0;">${from}</td></tr>
          <tr><td style="padding:8px 0; color:#666;">原始主旨</td><td style="padding:8px 0;">${subject}</td></tr>
          <tr><td style="padding:8px 0; color:#666;">收件時間</td><td style="padding:8px 0;">${date}</td></tr>
        </table>
        <div style="text-align:center; margin:24px 0;">
          ${notUseBtn}
          ${doneBtn}
        </div>
        <p style="color:#888; font-size:13px;">未使用：本單位無相關資產、無需處理。<br>已處理：已完成必要之風險處置。</p>
        <hr style="border:none; border-top:1px solid #eee; margin:20px 0;">
        <p style="color:#666; font-size:13px;">---------- 原始信件內容 ----------</p>
        <pre style="background:#f7f9fc; border:1px solid #e0e4ea; border-radius:6px; padding:14px; white-space:pre-wrap; word-break:break-word; font-family:inherit; font-size:13px; line-height:1.6; color:#444; max-height:360px; overflow:auto;">${originalBody}</pre>
      </div>
    </body>
  </html>`;
}

/**
 * 寄送互動確認信給主要收件人(+CC)
 * @param {string} warningName
 * @param {string} matchedAsset - 無命中傳空字串
 * @param {GmailMessage} originalMessage
 * @param {Object} settings
 * @param {string|null} [reminderType=null]
 */
function sendInteractiveNotify(warningName, matchedAsset, originalMessage, settings, reminderType = null, caseNumber = null) {
  try {
    deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, reminderType, caseNumber);
    return true;
  } catch (e) {
    console.error('寄送互動確認信失敗: ' + e.message);
    return false;
  }
}

/**
 * 組出互動確認信主旨：壓成單行並截斷，避免超過 Gmail 主旨長度上限（引數過大：subject）
 * @param {string} warningName - 可能含換行與附帶說明的長字串
 * @param {string} [prefix='【請確認】'] - 主旨前綴
 * @param {string} [caseNumber=''] - 案件編號（例如 '#11111'）
 * @returns {string}
 */
function buildInteractiveSubject(warningName, prefix, caseNumber = '') {
  const MAX_NAME_LEN = 120;  // 主旨保留給警訊名稱的字數，加前綴後仍遠低於 Gmail 上限
  const tag = prefix || '【請確認】';
  const oneLine = String(warningName || '').replace(/\s+/g, ' ').trim() || '資安預警';
  const caseTag = (caseNumber && !oneLine.startsWith(caseNumber)) ? `${caseNumber} ` : '';
  const clipped = oneLine.length > MAX_NAME_LEN ? oneLine.slice(0, MAX_NAME_LEN) + '…' : oneLine;
  return `${tag}${caseTag}${clipped}`;
}

/**
 * 互動確認信寄送核心（會拋出例外）。
 * sendInteractiveNotify 包一層 try/catch 回傳 boolean 供 trigger 流程使用；
 * 需要把真實錯誤回報給前端的路徑（如補寄）則直接呼叫本函式。
 * @param {string} warningName
 * @param {string} matchedAsset - 無命中傳空字串
 * @param {GmailMessage} originalMessage
 * @param {Object} settings
 * @param {string|null} [reminderType=null]
 * @param {string|null} [explicitCaseNumber=null]
 */
function deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, reminderType = null, explicitCaseNumber = null) {
  const recipientInfo = getPrimaryRecipientInfo(settings);
  
  // 取得案件編號：優先使用外部傳入值，次之從原始信件主旨擷取
  let caseNumber = explicitCaseNumber || '';
  if (!caseNumber && originalMessage) {
    caseNumber = extractCaseNumber(originalMessage.getSubject());
  }

  // warningName 可能含換行且很長（附帶說明/平台/等級），主旨有長度上限，需壓成單行並截斷
  const subjectPrefix = reminderType === 'twoWeeks' ? '【案件即將逾期】' : '【請確認】';
  const subject = buildInteractiveSubject(warningName, subjectPrefix, caseNumber);
  const plainBody = `資安預警 - 請確認此資產處理狀態\n警訊名稱：${warningName}\n（此信件需以支援 HTML 的郵件用戶端開啟以顯示確認按鈕）`;
  const sendMode = normalizeInteractiveSendMode(settings.interactiveSendMode);

  if (sendMode === 'perRecipient') {
    recipientInfo.list.forEach(recipient => {
      const htmlBody = buildInteractiveNotifyHtml({
        warningName: warningName,
        matchedAsset: matchedAsset,
        originalMessage: originalMessage,
        op: recipient,
        isTest: false,
        reminderType: reminderType
      });
      GmailApp.sendEmail(recipient, subject, plainBody, buildInteractiveEmailOptions(htmlBody, settings));
    });
  } else {
    const htmlBody = buildInteractiveNotifyHtml({
      warningName: warningName,
      matchedAsset: matchedAsset,
      originalMessage: originalMessage,
      op: recipientInfo.primary,
      isTest: false,
      reminderType: reminderType
    });
    GmailApp.sendEmail(recipientInfo.display, subject, plainBody, buildInteractiveEmailOptions(htmlBody, settings));
  }

  if (settings.chatNotify) {
    const ccInfo = settings.assetHitCc ? `\nCC：${settings.assetHitCc}` : '';
    const modeLabel = sendMode === 'perRecipient' ? '逐一寄送' : '單封群發';
    const reminderTag = reminderType === 'twoWeeks' ? ' [兩週即將逾期補寄]' : (reminderType === 'oneMonth' ? ' [逾期一月補寄]' : '');
    sendToChat(`📧 **[互動確認信${reminderTag}] 已寄出**\n模式：${modeLabel}\n收件者：${recipientInfo.display}\n警訊：${warningName}${ccInfo}`);
  }
}

/**
 * 寄送互動「測試」信給 CONFIG.PERSON_B_EMAIL（不附加 CC，供 google.script.run 呼叫）
 * @returns {Object} { success, recipient, error }
 */
function sendTestInteractiveEmail() {
  try {
    const settings = getSystemSettings();
    const recipientInfo = getTestRecipientInfo();
    const sendMode = normalizeInteractiveSendMode(settings.interactiveSendMode);
    const testId = Utilities.getUuid();

    const subject = '【測試】資安預警互動確認信';
    const plainBody = '這是一封測試互動確認信，請以支援 HTML 的郵件用戶端開啟以顯示確認按鈕。';

    // 測試信絕不呼叫 buildInteractiveEmailOptions，確保不附加任何 CC
    if (sendMode === 'perRecipient') {
      recipientInfo.list.forEach(recipient => {
        const htmlBody = buildInteractiveNotifyHtml({
          warningName: '【測試】Apache HTTP Server 多個安全漏洞 (CVE-2024-TEST)',
          matchedAsset: 'Apache HTTP Server',
          originalMessage: null,
          op: recipient,
          isTest: true,
          testId: testId
        });
        GmailApp.sendEmail(recipient, subject, plainBody, withAlertSenderName({ htmlBody: htmlBody }));
      });
    } else {
      const htmlBody = buildInteractiveNotifyHtml({
        warningName: '【測試】Apache HTTP Server 多個安全漏洞 (CVE-2024-TEST)',
        matchedAsset: 'Apache HTTP Server',
        originalMessage: null,
        op: recipientInfo.primary,
        isTest: true,
        testId: testId
      });
      GmailApp.sendEmail(recipientInfo.display, subject, plainBody, withAlertSenderName({ htmlBody: htmlBody }));
    }

    return { success: true, recipient: recipientInfo.display };
  } catch (e) {
    console.error('寄送測試互動信失敗: ' + e.message);
    return { success: false, error: e.message };
  }
}

function buildInteractiveEmailOptions(htmlBody, settings) {
  const options = { htmlBody: htmlBody };
  if (settings.assetHitCc && settings.assetHitCc.trim()) {
    options.cc = settings.assetHitCc.trim();
  }
  return withAlertSenderName(options);
}

function getPrimaryRecipientInfo(settings) {
  const source = (settings && settings.assetHitRecipients) || CONFIG.PERSON_A_EMAIL || '';
  const list = parseEmailList(source);
  if (list.length === 0) throw new Error('尚未設定主要收件人');
  return {
    list: list,
    primary: list[0],
    display: list.join(', ')
  };
}

/**
 * 取得互動測試信專用收件人（僅讀取 CONFIG.PERSON_B_EMAIL，絕不退回正式主要收件人清單）
 * @returns {{list: string[], primary: string, display: string}}
 */
function getTestRecipientInfo() {
  const list = parseEmailList(CONFIG.PERSON_B_EMAIL || '');
  if (list.length === 0) {
    throw new Error('尚未在 env.js 設定 CONFIG.PERSON_B_EMAIL（測試收件人）');
  }
  return {
    list: list,
    primary: list[0],
    display: list.join(', ')
  };
}

function parseEmailList(emailText) {
  return String(emailText || '')
    .split(',')
    .map(email => email.trim())
    .filter(email => email.length > 0);
}

function normalizeInteractiveSendMode(mode) {
  return mode === 'perRecipient' ? 'perRecipient' : 'groupTo';
}

function getSystemSettings() {
  ensureSettingsSheetExists();
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  const values = sheet.getRange("A2:I2").getDisplayValues()[0];
  
  // 讀取 J, K, L, M 欄的多列資料（從第 2 列開始）
  const lastRow = Math.max(sheet.getLastRow(), 2);
  const numRows = lastRow - 1; // 從第 2 列開始的行數
  
  // 讀取各欄的所有 email（J, K, L, M 欄 = 第 10, 11, 12, 13 欄）
  const assetHitCcList = readColumnEmails(sheet, 10, 2, numRows);      // J 欄
  const notInUseCcList = readColumnEmails(sheet, 11, 2, numRows);      // K 欄
  const processedCcList = readColumnEmails(sheet, 12, 2, numRows);     // L 欄
  const assetHitRecipientsList = readColumnEmails(sheet, 13, 2, numRows); // M 欄

  // 讀取 N2~Q2：三個獨立自動草稿開關 + 一律轉寄資訊組確認開關
  const draftFlags = sheet.getRange("N2:Q2").getDisplayValues()[0];
  const interactiveSendMode = normalizeInteractiveSendMode(sheet.getRange("R2").getDisplayValue());

  return {
    scanRead: values[0] === "是",
    autoDraft: values[1] === "是",
    chatNotify: values[2] === "是",
    notInUseSendEmail: values[6] === "是",      // G2: 未使用寄信通知（無命中資產時）
    processedSendEmail: values[7] === "是",     // H2: 已處理寄信通知
    assetHitNotify: values[8] === "是",         // I2: 命中資產通知
    assetHitAutoDraft: draftFlags[0] === "是",  // N2: 命中資產自動草稿
    notInUseAutoDraft: draftFlags[1] === "是",  // O2: 未使用自動草稿
    processedAutoDraft: draftFlags[2] === "是", // P2: 已處理自動草稿
    confirmForwardNotify: draftFlags[3] === "是", // Q2: 一律轉寄資訊組確認（互動信）
    interactiveSendMode: interactiveSendMode,     // R2: 互動信寄送模式
    autoResendInteractive: sheet.getRange("S2").getDisplayValue() === "是", // S2: 逾期一個月自動補寄
    autoResendTwoWeeksInteractive: sheet.getRange("T2").getDisplayValue() === "是", // T2: 逾期兩週自動補寄
    dedupeByCaseNumber: sheet.getRange("U2").getDisplayValue() === "是", // U2: 案件編號去重
    assetHitCc: assetHitCcList.join(', '),                              // J 欄: 命中資產通知 CC
    notInUseCc: notInUseCcList.join(', '),                              // K 欄: 未使用寄信通知 CC
    processedCc: processedCcList.join(', '),                            // L 欄: 已處理寄信通知 CC
    assetHitRecipients: assetHitRecipientsList.length > 0
      ? assetHitRecipientsList.join(', ')
      : CONFIG.PERSON_A_EMAIL                                           // M 欄: 命中資產主要收件人
  };
}

/**
 * 讀取指定欄位的所有 email 地址
 * @param {Sheet} sheet - 工作表
 * @param {number} column - 欄位編號（1-based）
 * @param {number} startRow - 起始列（1-based）
 * @param {number} numRows - 讀取行數
 * @returns {string[]} email 陣列
 */
function readColumnEmails(sheet, column, startRow, numRows) {
  if (numRows <= 0) return [];
  const values = sheet.getRange(startRow, column, numRows, 1).getDisplayValues();
  return values
    .map(row => row[0].trim())
    .filter(email => email.length > 0);
}

function updateSystemSetting(key, isEnabled) {
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  const val = isEnabled ? "是" : "否";
  
  if (key === 'scanRead') sheet.getRange("A2").setValue(val);
  if (key === 'autoDraft') sheet.getRange("B2").setValue(val);
  if (key === 'chatNotify') sheet.getRange("C2").setValue(val);
  if (key === 'notInUseSendEmail') sheet.getRange("G2").setValue(val);   // G2: 未使用寄信通知（無命中資產時）
  if (key === 'processedSendEmail') sheet.getRange("H2").setValue(val);  // H2: 已處理寄信通知
  if (key === 'assetHitNotify') sheet.getRange("I2").setValue(val);      // I2: 命中資產通知
  if (key === 'assetHitAutoDraft') sheet.getRange("N2").setValue(val);   // N2: 命中資產自動草稿
  if (key === 'notInUseAutoDraft') sheet.getRange("O2").setValue(val);   // O2: 未使用自動草稿
  if (key === 'processedAutoDraft') sheet.getRange("P2").setValue(val);  // P2: 已處理自動草稿
  if (key === 'confirmForwardNotify') sheet.getRange("Q2").setValue(val); // Q2: 一律轉寄資訊組確認
  if (key === 'autoResendInteractive') sheet.getRange("S2").setValue(val); // S2: 逾期一個月自動補寄
  if (key === 'autoResendTwoWeeksInteractive') sheet.getRange("T2").setValue(val); // T2: 逾期兩週自動補寄
  if (key === 'dedupeByCaseNumber') sheet.getRange("U2").setValue(val); // U2: 案件編號去重

  SpreadsheetApp.flush();
  return { success: true };
}

function updateInteractiveSendMode(mode) {
  if (mode !== 'perRecipient' && mode !== 'groupTo') {
    throw new Error('無效的互動信寄送模式');
  }
  const normalizedMode = mode;
  ensureSettingsSheetExists();
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  sheet.getRange("R2").setValue(normalizedMode); // R2: 互動信寄送模式
  SpreadsheetApp.flush();
  return { success: true, mode: normalizedMode };
}

/**
 * 更新 CC 副本收件人設定（寫入多列）
 * @param {string} key - 設定項目（assetHitCc, notInUseCc, processedCc）
 * @param {string} ccEmails - CC 郵件地址（多個以逗號分隔）
 * @returns {Object} { success: boolean }
 */
function updateCcSetting(key, ccEmails) {
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  
  // 將逗號分隔的 email 轉換為陣列
  const emailList = ccEmails.split(',')
    .map(email => email.trim())
    .filter(email => email.length > 0);
  
  // 根據 key 決定要寫入的欄位
  let column;
  if (key === 'assetHitCc') column = 10;      // J 欄
  if (key === 'notInUseCc') column = 11;      // K 欄
  if (key === 'processedCc') column = 12;     // L 欄
  
  if (column) {
    writeColumnEmails(sheet, column, emailList);
  }
  
  return { success: true };
}

/**
 * 更新命中資產主要收件人設定（寫入多列）
 * @param {string} recipients - 主要收件人郵件地址（多個以逗號分隔）
 * @returns {Object} { success: boolean }
 */
function updateAssetHitRecipients(recipients) {
  const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  
  // 將逗號分隔的 email 轉換為陣列
  const emailList = recipients.split(',')
    .map(email => email.trim())
    .filter(email => email.length > 0);
  
  // 寫入 M 欄（第 13 欄）
  writeColumnEmails(sheet, 13, emailList);
  
  return { success: true };
}

/**
 * 將 email 陣列寫入指定欄位（從第 2 列開始，每個 email 一列）
 * @param {Sheet} sheet - 工作表
 * @param {number} column - 欄位編號（1-based）
 * @param {string[]} emailList - email 陣列
 */
function writeColumnEmails(sheet, column, emailList) {
  // 先清除該欄從第 2 列開始的所有資料
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const numRowsToClear = lastRow - 1;
    sheet.getRange(2, column, numRowsToClear, 1).clearContent();
  }
  
  // 寫入新的 email 列表
  if (emailList.length > 0) {
    const values = emailList.map(email => [email]);
    sheet.getRange(2, column, emailList.length, 1).setValues(values);
  }
}

/**
 * 預覽點擊「未使用 / 已處理」後將寄出（或建立草稿、或供手動複製）的信件內容
 * 供前端在實際執行前彈窗顯示，內容與 applyUsageStatusUpdate 實際使用的 builder 一致。
 * @param {number} sheetRow - SystemLogs 工作表的實際列號（含標題列）
 * @param {string} usageStatus - 使用狀態（'未使用' 或 '已處理'）
 * @returns {Object} { success, mode: 'send'|'draft'|'none', body, usageStatus, hasOriginal, error }
 */
function previewUsageStatusEmail(sheetRow, usageStatus) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) throw new Error('找不到 Log 工作表');

    const actualRow = normalizeSheetRow(sheetRow, sheet.getLastRow());
    const rowData = sheet.getRange(actualRow, 1, 1, 10).getDisplayValues()[0];
    const warningName = rowData[2];   // C 欄
    const matchedAsset = rowData[3];  // D 欄
    const messageId = rowData[6];     // G 欄

    const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '未知使用者';
    const userInfo = getUserDisplayName(userEmail);
    const settings = getSystemSettings();

    // 與實際寄出相同：從原信取完整內容說明（找不到原信時為空字串，退回無內容說明的版面）
    const contentDescription = messageId ? getContentDescriptionFromMessage(findMessageById(messageId)) : '';

    // 與 applyUsageStatusUpdate 相同的優先序：寄信 > 自動草稿 > 僅標記
    let mode = 'none';
    let body = '';
    let htmlBody = '';
    if (usageStatus === '未使用') {
      if (settings.notInUseSendEmail) mode = 'send';
      else if (settings.notInUseAutoDraft) mode = 'draft';
      body = buildNotInUseReplyBody(warningName, matchedAsset, userInfo.displayName, contentDescription);
      htmlBody = buildNotInUseReplyHtml(warningName, matchedAsset, userInfo.displayName, contentDescription);
    } else if (usageStatus === '已處理') {
      if (settings.processedSendEmail) mode = 'send';
      else if (settings.processedAutoDraft) mode = 'draft';
      const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
      body = buildProcessedReplyBody(warningName, matchedAsset, userInfo.displayName, timestamp, contentDescription);
      htmlBody = buildProcessedReplyHtml(warningName, matchedAsset, userInfo.displayName, timestamp, contentDescription);
    } else {
      throw new Error('未知的使用狀態：' + usageStatus);
    }

    // 找不到原始信件時無法自動寄信/建草稿，與 applyUsageStatusUpdate 行為一致，降為手動複製
    if (!messageId) mode = 'none';

    return {
      success: true,
      mode: mode,
      body: body,
      htmlBody: htmlBody,
      usageStatus: usageStatus,
      displayName: userInfo.displayName,
      hasOriginal: Boolean(messageId)
    };
  } catch (e) {
    console.error('預覽信件內容失敗: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 預覽「補寄通知信」將寄給誰、用哪種寄送模式（供前端確認視窗顯示）
 * @param {number} sheetRow - SystemLogs 工作表的實際列號（含標題列）
 * @returns {Object} { success, warningName, matchedAsset, recipient, mode, hasOriginal, error }
 */
function previewResendNotify(sheetRow) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) throw new Error('找不到 Log 工作表');

    const actualRow = normalizeSheetRow(sheetRow, sheet.getLastRow());
    const rowData = sheet.getRange(actualRow, 1, 1, 13).getDisplayValues()[0];
    const warningName = rowData[2];   // C 欄
    const matchedAsset = rowData[3];  // D 欄
    const messageId = rowData[6];     // G 欄
    const caseNumber = rowData[12] || ''; // M 欄 (Case Number)

    const settings = getSystemSettings();
    const recipientInfo = getPrimaryRecipientInfo(settings);

    return {
      success: true,
      warningName: warningName,
      matchedAsset: matchedAsset,
      subject: buildInteractiveSubject(warningName, '【請確認】', caseNumber),  // 與實際寄出的主旨一致（已壓成單行並截斷）
      recipient: recipientInfo.display,
      cc: (settings.assetHitCc || '').trim(),   // J 欄 assetHitCc，與 buildInteractiveEmailOptions 一致
      mode: normalizeInteractiveSendMode(settings.interactiveSendMode),
      hasOriginal: Boolean(messageId)
    };
  } catch (e) {
    console.error('預覽補寄資訊失敗: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 補寄「互動確認信」：依系統設定的寄送方式，對指定 SystemLogs 記錄重新寄出。
 * 與 processSingleMessage 的互動信分支共用 sendInteractiveNotify，僅換一個觸發點。
 * @param {number} sheetRow - SystemLogs 工作表的實際列號（含標題列）
 * @returns {Object} { success, recipient, error }
 */
function resendInteractiveNotify(sheetRow) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) throw new Error('找不到 Log 工作表');

    const actualRow = normalizeSheetRow(sheetRow, sheet.getLastRow());
    const rowData = sheet.getRange(actualRow, 1, 1, 13).getDisplayValues()[0];
    const warningName = rowData[2];   // C 欄
    const matchedAsset = rowData[3];  // D 欄
    const messageId = rowData[6];     // G 欄
    const caseNumber = rowData[12] || ''; // M 欄 (Case Number)

    if (!messageId) {
      return { success: false, error: '此記錄無原始信件 ID，無法補寄' };
    }

    // 互動信按鈕需帶原始 msgId 才能運作，找不到原信時直接擋下，不寄出破損信件
    const originalMessage = findMessageById(messageId);
    if (!originalMessage) {
      return { success: false, error: '找不到原始信件（可能已刪除），無法補寄' };
    }

    const settings = getSystemSettings();
    // 直接呼叫會拋錯的核心，讓真實錯誤訊息回報給前端（而非泛用的「寄送失敗」）
    deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, null, caseNumber);
    return {
      success: true,
      recipient: getPrimaryRecipientInfo(settings).display,
      error: ''
    };
  } catch (e) {
    console.error('補寄互動確認信失敗: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 檢查 SystemLogs 記錄，執行逾期互動信階梯式自動補寄（逾期兩週/逾期一個月）。
 * @param {Object} settings - 系統設定
 * @returns {Object} { twoWeeksCount: number, oneMonthCount: number, total: number }
 */
function autoResendOverdueInteractiveEmails(settings) {
  const result = { twoWeeksCount: 0, oneMonthCount: 0, total: 0 };
  if (!settings) return result;

  const enable2W = Boolean(settings.autoResendTwoWeeksInteractive);
  const enable1M = Boolean(settings.autoResendInteractive);
  if (!enable2W && !enable1M) return result;

  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) return result;

    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return result;

    // 讀取第 2 列至末列，第 1 至 10 欄資料
    const data = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
    const TWO_WEEKS_MS = 14 * 24 * 60 * 60 * 1000;
    const ONE_MONTH_MS = 30 * 24 * 60 * 60 * 1000;
    const now = Date.now();

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const status = row[1];
      const warningName = row[2];
      const matchedAsset = row[3];
      let action = row[4] || '';
      const emailDateStr = row[5];
      const msgId = row[6];
      const operator = row[9];

      // 1. 已由人工處理（有 Operator）則跳過
      if (operator && operator.trim() !== '') continue;

      // 2. 重複案件紀錄由同案首次紀錄負責通知，不補寄
      if (status === 'DUPLICATE') continue;

      // 3. 缺少信件時間或 Message ID 則跳過
      if (!msgId || !emailDateStr) continue;

      // 4. 解析信件時間與計算經過時間
      const parsedDate = new Date(String(emailDateStr).trim().replace(' ', 'T'));
      if (isNaN(parsedDate.getTime())) continue;
      const elapsed = now - parsedDate.getTime();

      const actualRow = i + 2;
      let originalMessage = null;
      let fetchedMessage = false;

      // 輔助函式：取得原始信件（快取避免重複 API 請求）
      function getOriginalMessage() {
        if (!fetchedMessage) {
          originalMessage = findMessageById(msgId);
          fetchedMessage = true;
        }
        return originalMessage;
      }

      // 階段一（超過 14 天）
      if (enable2W && elapsed > TWO_WEEKS_MS) {
        if (!action.includes('逾期兩週自動補寄') && !action.includes('逾期兩週補寄停止')) {
          const msg = getOriginalMessage();
          if (!msg) {
            action = action ? `${action} | 逾期兩週補寄停止(原信已移除)` : '逾期兩週補寄停止(原信已移除)';
            sheet.getRange(actualRow, 5).setValue(action);
            SpreadsheetApp.flush();
          } else {
            try {
              deliverInteractiveNotify(warningName, matchedAsset, msg, settings, 'twoWeeks');
              action = action ? `${action} | 逾期兩週自動補寄` : '逾期兩週自動補寄';
              sheet.getRange(actualRow, 5).setValue(action);
              SpreadsheetApp.flush();
              result.twoWeeksCount++;
              result.total++;
            } catch (err) {
              console.error(`逾期兩週自動補寄第 ${actualRow} 列記錄失敗: ` + err.message);
            }
          }
        }
      }

      // 階段二（超過 30 天）
      if (enable1M && elapsed > ONE_MONTH_MS) {
        if (!action.includes('逾期一個月自動補寄') && !action.includes('逾期一月補寄停止')) {
          const msg = getOriginalMessage();
          if (!msg) {
            action = action ? `${action} | 逾期一月補寄停止(原信已移除)` : '逾期一月補寄停止(原信已移除)';
            sheet.getRange(actualRow, 5).setValue(action);
            SpreadsheetApp.flush();
          } else {
            try {
              deliverInteractiveNotify(warningName, matchedAsset, msg, settings, 'oneMonth');
              action = action ? `${action} | 逾期一個月自動補寄` : '逾期一個月自動補寄';
              sheet.getRange(actualRow, 5).setValue(action);
              SpreadsheetApp.flush();
              result.oneMonthCount++;
              result.total++;
            } catch (err) {
              console.error(`逾期一個月自動補寄第 ${actualRow} 列記錄失敗: ` + err.message);
            }
          }
        }
      }
    }

    if (result.total > 0 && settings.chatNotify) {
      let chatMsg = `⏰ **[逾期自動補寄通知]**\n本次已完成自動補寄：`;
      if (result.twoWeeksCount > 0) chatMsg += `\n- 逾期兩週即將逾期確認信：${result.twoWeeksCount} 封`;
      if (result.oneMonthCount > 0) chatMsg += `\n- 逾期一個月確認信：${result.oneMonthCount} 封`;
      sendToChat(chatMsg);
    }

    result.success = true;
    return result;
  } catch (e) {
    console.error("執行逾期互動信自動補寄流程失敗: " + e.message);
    result.success = false;
    return result;
  }
}

/**
 * 獨立手動或由排程觸發器調用的頂層檢查函數（僅逾期兩週）
 * @returns {string} 檢查執行結果摘要
 */
function checkAndAutoResendTwoWeeksInteractiveEmails() {
  const settings = getSystemSettings();
  if (!settings.autoResendTwoWeeksInteractive) {
    console.log("「逾期兩週自動補寄」功能開關未啟用。");
    return "已跳過 (逾期兩週自動補寄設定未啟用)";
  }
  const res = autoResendOverdueInteractiveEmails({
    ...settings,
    autoResendInteractive: false // 僅檢查兩週
  });
  return `逾期兩週補寄檢查完成，共發送 ${res.twoWeeksCount} 封互動確認信。`;
}

/**
 * 獨立手動或由排程觸發器調用的頂層檢查函數（僅逾期一個月）
 * @returns {string} 檢查執行結果摘要
 */
function checkAndAutoResendInteractiveEmails() {
  const settings = getSystemSettings();
  if (!settings.autoResendInteractive) {
    console.log("「逾期一個月自動補寄」功能開關未啟用。");
    return "已跳過 (逾期一個月自動補寄設定未啟用)";
  }
  const res = autoResendOverdueInteractiveEmails({
    ...settings,
    autoResendTwoWeeksInteractive: false // 僅檢查一個月
  });
  return `逾期一個月補寄檢查完成，共發送 ${res.oneMonthCount} 封互動確認信。`;
}

/**
 * 更新使用狀態（未使用/已處理）
 * @param {number} sheetRow - SystemLogs 工作表的實際列號（含標題列）
 * @param {string} usageStatus - 使用狀態（'未使用' 或 '已處理'）
 */
function updateUsageStatus(sheetRow, usageStatus) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) throw new Error('找不到 Log 工作表');
    
    const actualRow = normalizeSheetRow(sheetRow, sheet.getLastRow());
    const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '未知使用者';
    const userInfo = getUserDisplayName(userEmail);
    const settings = getSystemSettings();
    const result = applyUsageStatusUpdate(sheet, actualRow, usageStatus, settings, userEmail, userInfo);
    
    return { success: true, operator: userEmail, displayName: userInfo.displayName, draftCreated: result.draftCreated, emailSent: result.emailSent };
  } catch (e) {
    console.error('更新使用狀態失敗: ' + e.message);
    return { success: false, error: e.message };
  }
}

/**
 * 批次更新使用狀態
 * @param {number[]} sheetRows - SystemLogs 工作表的實際列號陣列
 * @param {string} usageStatus - 使用狀態（'未使用' 或 '已處理'）
 */
function updateUsageStatuses(sheetRows, usageStatus) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) throw new Error('找不到 Log 工作表');

    const lastRow = sheet.getLastRow();
    const normalizedRows = [...new Set((sheetRows || []).map(row => normalizeSheetRow(row, lastRow)))];
    if (normalizedRows.length === 0) {
      throw new Error('沒有可更新的資料');
    }

    const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '未知使用者';
    const userInfo = getUserDisplayName(userEmail);
    const settings = getSystemSettings();
    const updatedRows = [];
    const failedRows = [];
    let draftCreatedCount = 0;
    let emailSentCount = 0;

    normalizedRows.forEach(actualRow => {
      try {
        const result = applyUsageStatusUpdate(sheet, actualRow, usageStatus, settings, userEmail, userInfo);
        updatedRows.push(actualRow);
        if (result.draftCreated) draftCreatedCount++;
        if (result.emailSent) emailSentCount++;
      } catch (rowError) {
        failedRows.push({ sheetRow: actualRow, error: rowError.message });
      }
    });

    return {
      success: updatedRows.length > 0,
      operator: userEmail,
      displayName: userInfo.displayName,
      updatedRows: updatedRows,
      failedRows: failedRows,
      draftCreatedCount: draftCreatedCount,
      emailSentCount: emailSentCount,
      error: updatedRows.length === 0 ? '批次更新失敗' : ''
    };
  } catch (e) {
    console.error('批次更新使用狀態失敗: ' + e.message);
    return { success: false, error: e.message, updatedRows: [], failedRows: [] };
  }
}

function normalizeSheetRow(sheetRow, maxRow) {
  const actualRow = Number(sheetRow);
  if (!actualRow || actualRow < 2 || (maxRow && actualRow > maxRow)) {
    throw new Error('無效的資料列號');
  }
  return actualRow;
}

/**
 * 將某列的使用狀態欄位寫入（I 使用狀態、J 操作者、L False Positive、B 狀態 ALERT→SAFE）
 * Dashboard 點擊與信件按鈕點擊兩條路徑共用，確保寫入一致。
 * @param {Sheet} sheet - SystemLogs 工作表
 * @param {number} actualRow - 實際列號
 * @param {string} usageStatus - '未使用' 或 '已處理'
 * @param {string} operatorEmail - 操作者 email
 */
function markLogRowUsage(sheet, actualRow, usageStatus, operatorEmail) {
  // I 欄 (使用狀態)
  sheet.getRange(actualRow, 9).setValue(usageStatus);
  // J 欄 (操作者)
  sheet.getRange(actualRow, 10).setValue(operatorEmail);
  // L 欄：未使用代表命中資產未被自動排除，記為 false positive
  sheet.getRange(actualRow, 12).setValue(usageStatus === '未使用' ? 'V' : '');
  // B 欄狀態：無論未使用或已處理，皆將 ALERT 改為 SAFE
  const currentStatus = sheet.getRange(actualRow, 2).getValue();
  if (currentStatus === 'ALERT') {
    sheet.getRange(actualRow, 2).setValue('SAFE');
  }
}

function applyUsageStatusUpdate(sheet, actualRow, usageStatus, settings, userEmail, userInfo) {
  // 讀取該列的資料（Warning Name, Message ID）
  const rowData = sheet.getRange(actualRow, 1, 1, 10).getDisplayValues()[0];
  const warningName = rowData[2];  // C 欄
  const matchedAsset = rowData[3]; // D 欄
  const messageId = rowData[6];    // G 欄

  // 寫入使用狀態、操作者、False Positive、安全狀態
  markLogRowUsage(sheet, actualRow, usageStatus, userEmail);

  let draftCreated = false;
  let emailSent = false;

  if (messageId) {
    // 嘗試透過 Message ID 找到原始郵件
    const originalMessage = findMessageById(messageId);
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    if (usageStatus === '未使用') {
      // 未使用情境：優先判斷 notInUseSendEmail
      if (settings.notInUseSendEmail) {
        // 直接寄信回覆寄件者
        emailSent = sendEmailForNotInUse(warningName, matchedAsset, userInfo, originalMessage, settings);
      } else if (settings.notInUseAutoDraft) {
        // 建立草稿
        draftCreated = createDraftForNotInUse(warningName, matchedAsset, userInfo, originalMessage, settings);
      }
    } else if (usageStatus === '已處理') {
      // 已處理情境：優先判斷 processedSendEmail
      if (settings.processedSendEmail) {
        // 直接寄信回覆寄件者
        emailSent = sendEmailForProcessed(warningName, matchedAsset, userInfo, timestamp, originalMessage, settings);
      } else if (settings.processedAutoDraft) {
        // 建立草稿
        draftCreated = createDraftForProcessed(warningName, matchedAsset, userInfo, timestamp, originalMessage, settings);
      }
    }

    // 更新 E 欄 (Action) 加上草稿/寄信資訊
    if (draftCreated || emailSent) {
      const currentAction = sheet.getRange(actualRow, 5).getValue();
      const actionType = emailSent ? '郵件已發送' : '草稿已建立';
      const newAction = currentAction + ` | ${usageStatus}${actionType}`;
      sheet.getRange(actualRow, 5).setValue(newAction);
    }
  }

  return { draftCreated: draftCreated, emailSent: emailSent };
}

/**
 * 透過 Message ID 查找原始郵件
 * @param {string} messageId - Gmail Message ID (內部 ID)
 * @returns {GmailMessage|null}
 */
function findMessageById(messageId) {
  try {
    if (!messageId) return null;
    
    // [修正] 直接使用 Gmail 內部 ID 取得郵件
    // message.getId() 回傳的是 Gmail 內部 ID，應使用 getMessageById 而非 rfc822msgid 搜尋
    const message = GmailApp.getMessageById(messageId);
    return message || null;
  } catch (e) {
    console.error('查找郵件失敗: ' + e.message);
    return null;
  }
}

function getDashboardData() {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) return [];
    
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return [];
    
    // [修改] 讀取所有資料供前端篩選與統計
    const numRows = lastRow - 1;
    
    // 讀取 A:M 欄 (共 13 欄)
    // 欄位: [0:Timestamp, 1:Status, 2:WarningName, 3:MatchedAsset, 4:Action, 5:Email Date, 6:Message ID, 7:Has Reply, 8:Not In Use, 9:Operator, 10:Email Content, 11:False Positive, 12:Case Number]
    // 映射為前端陣列: [0:Time, 1:Status, 2:WarningName, 3:Asset, 4:Action, 5:EmailDate, 6:MsgId, 7:HasReply, 8:NotInUse, 9:Operator, 10:CaseNumber, 11:sheetRow]
    const rawValues = sheet.getRange(2, 1, numRows, 13).getDisplayValues();
    const values = rawValues.map((row, index) => [
      row[0],        // 0: Timestamp
      row[1],        // 1: Status
      row[2],        // 2: Warning Name
      row[3],        // 3: Matched Asset
      row[4],        // 4: Action
      row[5],        // 5: Email Date
      row[6],        // 6: Message ID
      row[7],        // 7: Has Reply
      row[8],        // 8: Not In Use
      row[9],        // 9: Operator
      row[12] || '', // 10: Case Number (M 欄)
      index + 2      // 11: sheetRow (實際列號)
    ]);
    
    // 依照 Email Date (index 5) 降序排列 (由近到遠)
    values.sort((a, b) => {
      const dateA = a[5] ? new Date(a[5]).getTime() : 0;
      const dateB = b[5] ? new Date(b[5]).getTime() : 0;
      return dateB - dateA; // 降序
    });
    
    return values;
  } catch (e) {
    console.error("獲取儀表板資料失敗: " + e.message);
    return [];
  }
}

/**
 * 取得指定紀錄的郵件內容（漸進式載入）
 * 如果 K 欄已有內容則直接回傳，否則透過 Message ID 從 Gmail 讀取並存入 K 欄
 * @param {number} rowIndex - 資料列索引（從 0 開始，對應前端 filteredData 的索引）
 * @param {string} msgId - Message ID（從前端傳入）
 * @returns {Object} { success: boolean, content: string, error?: string }
 */
function getEmailContent(rowIndex, msgId) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) throw new Error('找不到 Log 工作表');
    
    // 由於前端資料經過排序，我們需要透過 msgId 找到正確的列
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) throw new Error('沒有資料');
    
    // 讀取所有 Message ID (G 欄) 和 Email Content (K 欄)
    const allData = sheet.getRange(2, 7, lastRow - 1, 5).getValues(); // G 到 K 欄
    
    // 找到對應 msgId 的列
    let targetRow = -1;
    for (let i = 0; i < allData.length; i++) {
      if (allData[i][0] === msgId) { // G 欄是 Message ID
        targetRow = i + 2; // 實際列號 (加上標題列)
        
        // 檢查 K 欄 (index 4) 是否已有內容
        const existingContent = allData[i][4];
        if (existingContent && existingContent.trim() !== '') {
          return { success: true, content: existingContent };
        }
        break;
      }
    }
    
    if (targetRow === -1) {
      throw new Error('找不到對應的紀錄');
    }
    
    // K 欄為空，需要從 Gmail 讀取
    if (!msgId) {
      return { success: false, content: '', error: '此紀錄沒有關聯的郵件 ID' };
    }
    
    // 透過 Message ID 查找郵件
    const message = findMessageById(msgId);
    if (!message) {
      return { success: false, content: '', error: '無法找到對應的郵件，可能已被刪除' };
    }
    
    // 取得郵件內容
    const emailContent = message.getPlainBody();
    const contentToSave = emailContent.substring(0, 10000); // 限制最大 10000 字
    
    // 儲存到 K 欄
    sheet.getRange(targetRow, 11).setValue(contentToSave);
    
    return { success: true, content: contentToSave };
    
  } catch (e) {
    console.error('取得郵件內容失敗: ' + e.message);
    return { success: false, content: '', error: e.message };
  }
}

// ==========================================
// 3. 主控制器 (Main Controller)
// ==========================================

function processIncomingEmails() {
  // 1. 讀取當前設定
  const settings = getSystemSettings();
  
  // 2. 構建搜尋語法 (支援多個寄件者和多個標題關鍵字)
  const fromClause = CONFIG.SENDER_B_EMAILS.length === 1
    ? `from:${CONFIG.SENDER_B_EMAILS[0]}`
    : `{${CONFIG.SENDER_B_EMAILS.map(e => `from:${e}`).join(' ')}}`;
  
  const subjectClause = CONFIG.SUBJECT_KEYWORDS.length === 1
    ? `subject:"${CONFIG.SUBJECT_KEYWORDS[0]}"`
    : `{${CONFIG.SUBJECT_KEYWORDS.map(k => `subject:"${k}"`).join(' ')}}`;
  
  let query = `${fromClause} ${subjectClause}`;
  
  // 加入時間限制，避免開啟「掃描已讀信件」時搜尋範圍過大導致超時 (預設掃描近 30 天)
  query += ` newer_than:30d`;
  
  // 如果設定 A2="否" (預設)，則只抓未讀；若 A2="是"，則不加限制(會掃描所有信，靠 MessageID 去重)
  if (!settings.scanRead) {
    query += ` is:unread`;
  }

  const threads = GmailApp.search(query);
  if (threads.length === 0) {
    console.log("目前沒有符合條件的信件。");
    // 回傳結果給前端顯示 (可選)
    return "無符合條件信件";
  }

  ensureLogSheetExists();
  const assetList = fetchComparisonData();
  const processedMessageIds = fetchProcessedMessageIds();
  // U2 開啟時載入已處理案件編號；關閉時傳 null，維持只用 Message ID 去重的原行為
  const processedCaseNumbers = settings.dedupeByCaseNumber ? fetchProcessedCaseNumbers() : null;
  let processCount = 0;

  threads.forEach(thread => {
    const messages = thread.getMessages();
    messages.forEach(message => {
      // 去重檢查
      if (processedMessageIds.has(message.getId())) return;
      
      // 雙重防護：如果設定只掃未讀，但信已讀，則跳過
      if (!settings.scanRead && !message.isUnread()) return;

      processSingleMessage(message, assetList, settings, processedCaseNumbers);
      processCount++;
      
      if (message.isUnread()) {
        GmailApp.markMessageRead(message);
      }
    });
  });
  
  return `掃描完成，處理了 ${processCount} 封新信件`;
}

/**
 * 專門給「時間驅動觸發器 (Time-driven trigger)」每日呼叫的逾期檢查排程函式。
 * 請在 Apps Script 後台設定為「日計時器 (例如每天半夜)」。
 */
function scheduledDailyOverdueCheck() {
  const settings = getSystemSettings();
  let resendSummary = '逾期信件掃描完成。';
  
  if (settings.autoResendTwoWeeksInteractive || settings.autoResendInteractive) {
    const res = autoResendOverdueInteractiveEmails(settings);
    const parts = [];
    if (res.twoWeeksCount > 0) parts.push(`${res.twoWeeksCount} 封逾期兩週`);
    if (res.oneMonthCount > 0) parts.push(`${res.oneMonthCount} 封逾期一月`);
    
    if (parts.length > 0) {
      resendSummary += `本次共自動補寄了 ${parts.join('、')} 互動信。`;
    } else {
      resendSummary += `本次無需要自動補寄的信件。`;
    }
  } else {
    resendSummary = '系統設定未啟用逾期自動補寄功能，已跳過檢查。';
  }
  
  console.log(resendSummary);
  return resendSummary;
}

/**
 * @param {Map<string, number>|null} [processedCaseNumbers=null] - 已處理案件編號（U2 案件編號去重開啟時才有值）；
 *   本函式會把新成功處理的案號加入，讓同一次掃描內的同案重送也會被去重
 */
function processSingleMessage(message, assetList, settings, processedCaseNumbers = null) {
  const body = message.getPlainBody();
  const subject = message.getSubject() || '';
  const warningInfo = extractWarningInfo(body, subject);
  const warningName = warningInfo.displayName;
  const matchFields = warningInfo.matchFields;
  const msgId = message.getId();
  
  // [新增] 提取信件主旨中的案件編號（如 ＃13875 或 #13875）
  const caseNumber = extractCaseNumber(subject);

  // [新增] 提取信件收到時間並格式化
  const emailDate = Utilities.formatDate(message.getDate(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
  
  // [新增] 檢查討論串資訊
  const thread = message.getThread();
  const allMessages = thread.getMessages();
  const threadMessageCount = allMessages.length;
  const hasReply = threadMessageCount > 1 ? '有回覆' : '';
  
  // [新增] 檢查最新討論串內容是否包含「未使用」
  let notInUse = '';
  if (threadMessageCount > 1) {
    // 取得最新的訊息（最後一封）
    const latestMessage = allMessages[allMessages.length - 1];
    const latestSender = latestMessage.getFrom();
    
    // 檢查回覆者是否為原始篩選的寄件者（若是則略過）
    const isFromOriginalSender = CONFIG.SENDER_B_EMAILS.some(email => 
      latestSender.toLowerCase().includes(email.toLowerCase())
    );
    
    // 只有當回覆者不是原始寄件者時，才檢查「未使用」
    if (!isFromOriginalSender) {
      const latestBody = latestMessage.getPlainBody();
      if (latestBody.includes('未使用')) {
        notInUse = '未使用';
      }
    }
  }

  // 寫入紀錄；成功處理（ALERT/SAFE）的案號同步加入去重清單
  function logResult(status, name, asset, action, notInUseValue) {
    const sheetRow = logExecutionResult(status, name, asset, action, msgId, emailDate, hasReply, notInUseValue, '', '', caseNumber);
    const isProcessed = status === 'ALERT' || status === 'SAFE';
    if (processedCaseNumbers && caseNumber && isProcessed && !processedCaseNumbers.has(caseNumber)) {
      processedCaseNumbers.set(caseNumber, sheetRow);
    }
  }

  // 案件去重：同案號已成功處理過時只記錄 DUPLICATE、不觸發任何通知，回傳 true 供呼叫端略過
  function skipIfDuplicateCase(name, asset) {
    if (!processedCaseNumbers || !caseNumber || !processedCaseNumbers.has(caseNumber)) return false;
    const firstRow = processedCaseNumbers.get(caseNumber);
    const firstRowNote = firstRow ? `（同案首次紀錄：第 ${firstRow} 列）` : '';
    logResult('DUPLICATE', name, asset, `重複案件，略過通知${firstRowNote}`, '');
    return true;
  }
  
  // [新增] 特殊處理：如果包含「DN 與 IP 黑名單」關鍵字，直接使用固定值
  if (warningInfo.isBlacklistAlert && !warningName) {
    const fixedWarningName = 'DN 與 IP 黑名單更新';
    const fixedAsset = 'DN 與 IP 黑名單';

    if (skipIfDuplicateCase(fixedWarningName, fixedAsset)) return;

    // 一律轉寄資訊組確認（互動信）開啟時取代原邏輯
    if (settings.confirmForwardNotify) {
      // 寄送失敗記為 ERROR（不列入案件去重），讓同案重送時仍會重新通知
      const sent = sendInteractiveNotify(fixedWarningName, fixedAsset, message, settings, null, caseNumber);
      logResult(sent ? 'ALERT' : 'ERROR', fixedWarningName, fixedAsset, sent ? '已寄出互動確認信' : '互動確認信寄送失敗', '');
      return;
    }

    let actionLog = '僅紀錄 (自動草稿已關閉)';
    if (settings.assetHitNotify) {
      // 轉寄給主要收件人；寄送失敗記為 ERROR（不列入案件去重）
      if (!sendEmailForPersonA(fixedWarningName, fixedAsset, message, settings)) {
        logResult('ERROR', fixedWarningName, fixedAsset, '轉寄給 Person A 失敗', '');
        return;
      }
      actionLog = '已轉寄給 Person A';
    } else if (settings.assetHitAutoDraft) {
      // 建立通知草稿給 Person A
      createDraftForPersonA(fixedWarningName, fixedAsset, message, settings);
      actionLog = '已建立通知草稿';
    } else if (settings.chatNotify) {
      sendToChat(`🚨 **[DN 與 IP 黑名單更新]**\n已偵測到黑名單更新通知`);
    }
    logResult('ALERT', fixedWarningName, fixedAsset, actionLog, notInUse);
    return;
  }
  
  if (!warningName) {
    if (skipIfDuplicateCase('解析失敗', 'N/A')) return;

    const errorMsg = `無法提取警訊名稱或漏洞說明`;
    // [修改] 不自動存入郵件內容，改為用戶點擊時才載入
    logResult('ERROR', '解析失敗', 'N/A', errorMsg, notInUse);
    if (settings.chatNotify) sendToChat(`⚠️ 錯誤報告：${errorMsg}`);
    return; 
  }

  // 搜尋所有命中的資產（比對所有提取的欄位：警訊名稱、漏洞說明、內容說明、影響平台、影響等級）
  let matchedAssets = assetList.filter(asset => 
    matchFields.some(field => field.toLowerCase().includes(asset.toLowerCase()))
  );
  
  // [新增] 去除重複的資產（不區分大小寫）
  const uniqueAssets = [...new Set(matchedAssets.map(a => a.toLowerCase()))]
    .map(lowerAsset => matchedAssets.find(a => a.toLowerCase() === lowerAsset));
  const matchedAssetStr = uniqueAssets.join(', ');

  // 重複案件也記下警訊名稱與命中資產，必要時可從 Dashboard「補寄」重新通知
  if (skipIfDuplicateCase(warningName, matchedAssetStr || '無相關資產')) return;

  // ===== 一律轉寄資訊組確認（互動信）：開啟時取代原有命中/未使用邏輯 =====
  if (settings.confirmForwardNotify) {
    const sent = sendInteractiveNotify(warningName, matchedAssetStr, message, settings, null, caseNumber);
    // 不自動標記未使用，保留待資訊組於信中確認（Dashboard 顯示待確認）
    // 寄送失敗記為 ERROR（不列入案件去重），讓同案重送時仍會重新通知
    const status = !sent ? 'ERROR' : (uniqueAssets.length ? 'ALERT' : 'SAFE');
    logResult(status, warningName, matchedAssetStr || '無相關資產', sent ? '已寄出互動確認信' : '互動確認信寄送失敗', '');
    return;
  }

  if (uniqueAssets.length > 0) {
    // ===== 有命中資產：通知 Person A（由 assetHitNotify 控制）=====
    let actionLog = '僅紀錄';
    
    // 判斷 assetHitNotify（命中資產通知 Person A）
    if (settings.assetHitNotify) {
      // 轉寄給 Person A；寄送失敗記為 ERROR（不列入案件去重）
      if (!sendEmailForPersonA(warningName, matchedAssetStr, message, settings)) {
        logResult('ERROR', warningName, matchedAssetStr, '轉寄給 Person A 失敗', '');
        return;
      }
      actionLog = '已轉寄給 Person A';
    } else if (settings.assetHitAutoDraft) {
      // 建立轉寄草稿給 Person A（但不自動寄出）
      createDraftForPersonA(warningName, matchedAssetStr, message, settings);
      actionLog = '已建立轉寄草稿';
    } else if (settings.chatNotify) {
      sendToChat(`🚨 **[資產命中] (通知功能未啟用)**\n偵測資產：${matchedAssetStr}\n警訊資訊：${warningName}`);
    }
    // 記錄結果（有命中資產 = 有使用，不標記「未使用」）
    logResult('ALERT', warningName, matchedAssetStr, actionLog, '');
  } else {
    // ===== 無命中資產 = 未使用此資產：由 notInUseSendEmail 控制 =====
    let actionLog = '僅紀錄';
    
    // 判斷 notInUseSendEmail（未使用寄信通知）
    if (settings.notInUseSendEmail) {
      // 直接寄信回覆寄件者；寄送失敗記為 ERROR（不列入案件去重）
      if (!sendEmailReplyToSenderB(warningName, message, settings)) {
        logResult('ERROR', warningName, '無相關資產', '回覆寄件者失敗 (未使用)', '');
        return;
      }
      actionLog = '已直接寄信回覆 (未使用)';
    } else if (settings.notInUseAutoDraft) {
      // 建立回覆草稿
      createDraftReplyToSenderB(warningName, message, settings);
      actionLog = '已建立回覆草稿';
    }
    // 記錄結果（無命中資產 = 未使用）
    logResult('SAFE', warningName, '無相關資產', actionLog, '未使用');
  }
}

// ==========================================
// 4. 資料提取與資料庫服務
// ==========================================

/**
 * 從信件主旨擷取案件編號（支援全形/半形井字號接 5 位以上數字，如 ＃13875 或 #13875）
 * @param {string} subject - 信件主旨
 * @returns {string} 標準化案件編號（例如 '#13875'），找不到時回傳空字串
 */
function extractCaseNumber(subject) {
  const match = String(subject || '').match(/[#＃](\d{5,})/);
  return match ? `#${match[1]}` : '';
}

function extractWarningInfo(text, subject = '') {
  const safeText = String(text || '');
  const safeSubject = String(subject || '').trim();
  // 警訊名稱
  const nameRegex = /警訊名稱[：:]\s*(.+)/i;
  // 漏洞說明
  const descRegex = /漏洞說明[：:]\s*(.+)/i;
  // [新增] 內容說明
  const contentRegex = /內容說明[：:]\s*(.+)/i;
  // [新增] 影響平台
  const platformRegex = /影響平台[：:]\s*(.+)/i;
  // [新增] 影響等級
  const levelRegex = /影響等級[：:]\s*(.+)/i;
  // [新增] 純文字「【漏洞預警】」同行標題（去除前導空白與全形/半形冒號，不跨換行）
  const vulnAlertLineRegex = /【漏洞預警】[^\S\r\n]*(?:[：:][^\S\r\n]*)?([^\s：:][^\r\n]*)/;
  
  const nameMatch = safeText.match(nameRegex);
  const descMatch = safeText.match(descRegex);
  const contentMatch = safeText.match(contentRegex);
  const platformMatch = safeText.match(platformRegex);
  const levelMatch = safeText.match(levelRegex);
  
  const name = (nameMatch && nameMatch[1]) ? nameMatch[1].trim() : null;
  const desc = (descMatch && descMatch[1]) ? descMatch[1].trim() : null;
  const content = (contentMatch && contentMatch[1]) ? contentMatch[1].trim() : null;
  const platform = (platformMatch && platformMatch[1]) ? platformMatch[1].trim() : null;
  const level = (levelMatch && levelMatch[1]) ? levelMatch[1].trim() : null;
  
  // [修改] 檢查內文或主旨是否包含「DN 與 IP 黑名單」關鍵字（不需要冒號格式）
  const hasBlacklistKeyword = /DN\s*與\s*IP\s*黑名單/i.test(safeText) || /DN\s*與\s*IP\s*黑名單/i.test(safeSubject);
  
  // 組合顯示結果
  let displayName = '';
  let matchFields = [name, desc, content, platform, level].filter(Boolean);
  
  // 優先使用警訊名稱，其次是漏洞說明、內容說明
  if (name) {
    displayName = name;
  } else if (desc) {
    displayName = desc;
  } else if (content) {
    displayName = content;
  }
  
  // 如果有結果，附加額外資訊
  if (displayName) {
    const extras = [];
    if (desc && name) extras.push(`說明: ${desc}`);
    if (content && !displayName.includes(content)) extras.push(`內容: ${content}`);
    if (platform) extras.push(`平台: ${platform}`);
    if (level) extras.push(`等級: ${level}`);
    
    if (extras.length > 0) {
      displayName += ` (${extras.join(' | ')})`;
    }
  } else if (safeText.includes('【漏洞預警】')) {
    // [新增] 備援：純文字含「【漏洞預警】」時，優先取同行後方文字（去除前導冒號），
    // 同行無文字則改用信件主旨作為警訊名稱，並以整封純文字內文比對資產
    const vulnAlertMatch = safeText.match(vulnAlertLineRegex);
    const vulnAlertTitle = (vulnAlertMatch && vulnAlertMatch[1]) ? vulnAlertMatch[1].trim() : '';
    const fallbackTitle = vulnAlertTitle || safeSubject;
    if (fallbackTitle) {
      displayName = fallbackTitle;
      matchFields = [safeText];
    }
  }
  
  // 返回物件：包含顯示名稱、主要匹配欄位和是否為黑名單警示
  return {
    displayName: displayName || null,
    matchFields: matchFields,
    isBlacklistAlert: hasBlacklistKeyword  // [新增] 標記是否包含黑名單關鍵字
  };
}

// 警訊信中的欄位標題；擷取多行欄位內容時，遇到行首的這些標題即視為該欄位結束
const ALERT_FIELD_LABELS = ['警訊名稱', '漏洞說明', '內容說明', '影響平台', '影響等級'];
// 回信中帶入的「內容說明」字數上限，超過會截斷
const CONTENT_DESCRIPTION_MAX_LENGTH = 2000;

/**
 * 擷取「內容說明」的完整多行文字（extractWarningInfo 只取第一行，僅用於顯示名稱與資產比對）。
 * 從「內容說明：」之後開始，到下一個欄位標題（行首）為止；供回覆原始寄件者的信件本文使用。
 * @param {string} text - 信件純文字內容
 * @returns {string} 整理後的內容說明；找不到或內容為空時回傳空字串
 */
function extractContentDescription(text) {
  if (!text) return '';
  const lines = String(text).replace(/\r\n?/g, '\n').split('\n');
  const startRegex = /內容說明[：:]/;
  const stopRegex = new RegExp('^\\s*(?:' + ALERT_FIELD_LABELS.join('|') + ')\\s*[：:]');

  const startIndex = lines.findIndex(line => startRegex.test(line));
  if (startIndex === -1) return '';

  // 起始行只取冒號之後的文字（冒號後可能直接換行，此時為空字串）
  const startLine = lines[startIndex];
  const collected = [startLine.slice(startLine.search(startRegex)).replace(startRegex, '')];
  for (let i = startIndex + 1; i < lines.length; i++) {
    if (stopRegex.test(lines[i])) break; // 行首遇到下一個欄位標題即結束
    collected.push(lines[i]);
  }

  let content = collected
    .map(line => line.replace(/\s+$/, ''))
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  if (content.length > CONTENT_DESCRIPTION_MAX_LENGTH) {
    content = content.slice(0, CONTENT_DESCRIPTION_MAX_LENGTH).replace(/\s+$/, '') + '\n（以下省略，詳見原信）';
  }
  return content;
}

/**
 * 從 Gmail 訊息取出完整內容說明；訊息不存在或讀取失敗時回傳空字串（回信退回無內容說明的版面）。
 * @param {GmailMessage|null} message
 * @returns {string}
 */
function getContentDescriptionFromMessage(message) {
  if (!message) return '';
  try {
    return extractContentDescription(message.getPlainBody());
  } catch (e) {
    console.error('擷取內容說明失敗: ' + e.message);
    return '';
  }
}

/**
 * [修改] 從 Google Sheet 獲取資產清單 (擴大為 A, B, C 三欄)
 */
function fetchComparisonData() {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SHEET_NAME);
    if (!sheet) throw new Error("找不到資產清單工作表");
    const lastRow = sheet.getLastRow();
    if (lastRow === 0) return [];
    
    // 修改處：讀取 3 欄 (A, B, C)，從第 1 欄開始，讀 3 欄寬度
    return sheet.getRange(1, 1, lastRow, 3)
      .getValues()
      .flat() // 將 [[A1,B1,C1], [A2,B2,C2]] 攤平成 [A1,B1,C1,A2...]
      .map(String)
      .map(s => s.trim())
      .filter(s => s.length > 0); // 過濾空字串
  } catch (e) {
    console.error("讀取試算表失敗: " + e.message);
    return [];
  }
}

function fetchProcessedMessageIds() {
  const ids = new Set();
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) return ids;
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return ids;
    // [修改] Message ID 現在位於第 7 欄 (G欄)，因為第 6 欄變成了 Email Date
    const data = sheet.getRange(2, 7, lastRow - 1, 1).getValues();
    data.flat().forEach(id => { if(id) ids.add(String(id)); });
  } catch (e) {
    console.error("讀取 Processed IDs 失敗: " + e.message);
  }
  return ids;
}

/**
 * 讀取已成功處理（ALERT/SAFE）的案件編號，供案件去重使用。
 * ERROR（解析失敗/寄送失敗）與 DUPLICATE 列不列入，讓同案重送時仍會重新處理。
 * 讀取失敗時回傳空 Map（不去重），寧可重複通知也不漏掉警訊。
 * @returns {Map<string, number>} 案件編號 → 首次紀錄的實際列號（含標題列）
 */
function fetchProcessedCaseNumbers() {
  const caseRows = new Map();
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) return caseRows;
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) return caseRows;
    // 分開讀取 B 欄 (Status) 與 M 欄 (Case Number)，避免連帶讀入 K 欄的大量信件內容
    const statuses = sheet.getRange(2, 2, lastRow - 1, 1).getDisplayValues();
    const caseNumbers = sheet.getRange(2, 13, lastRow - 1, 1).getDisplayValues();
    for (let i = 0; i < statuses.length; i++) {
      const status = statuses[i][0];
      const caseNumber = String(caseNumbers[i][0] || '').trim();
      if (!caseNumber || (status !== 'ALERT' && status !== 'SAFE')) continue;
      if (!caseRows.has(caseNumber)) caseRows.set(caseNumber, i + 2);
    }
  } catch (e) {
    console.error("讀取已處理案件編號失敗: " + e.message);
  }
  return caseRows;
}

function ensureSettingsSheetExists() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let settingSheet = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!settingSheet) {
    settingSheet = ss.insertSheet(CONFIG.SETTINGS_SHEET_NAME);
    settingSheet.appendRow(['掃描已讀信件 (A2)', '開啟自動草稿 (B2)', '開啟Chat通知 (C2)', '授權使用者 (D欄)', '使用者姓名 (E欄)', '保留欄位 (F欄)', '未使用寄信通知 (G2)', '已處理寄信通知 (H2)', '命中資產通知 (I2)', '命中資產CC (J2)', '未使用CC (K2)', '已處理CC (L2)', '命中資產主要收件人 (M2)', '命中資產自動草稿 (N2)', '未使用自動草稿 (O2)', '已處理自動草稿 (P2)', '一律轉寄資訊組確認 (Q2)', '互動信寄送模式 (R2)', '逾期一個月自動補寄 (S2)', '逾期兩週自動補寄 (T2)', '案件編號去重 (U2)']);
    settingSheet.appendRow(['否', '是', '是', '', '', '', '否', '否', '是', '', '', '', CONFIG.PERSON_A_EMAIL, '否', '否', '否', '否', 'groupTo', '否', '否', '是']);
    SpreadsheetApp.flush();
    return;
  }

  if (settingSheet.getLastColumn() < 18 || !settingSheet.getRange("R1").getDisplayValue()) {
    settingSheet.getRange("R1").setValue('互動信寄送模式 (R2)');
  }
  if (!settingSheet.getRange("R2").getDisplayValue()) {
    settingSheet.getRange("R2").setValue('groupTo');
  } else {
    settingSheet.getRange("R2").setValue(normalizeInteractiveSendMode(settingSheet.getRange("R2").getDisplayValue()));
  }
  if (settingSheet.getLastColumn() < 19 || !settingSheet.getRange("S1").getDisplayValue()) {
    settingSheet.getRange("S1").setValue('逾期一個月自動補寄 (S2)');
  }
  if (!settingSheet.getRange("S2").getDisplayValue()) {
    settingSheet.getRange("S2").setValue('否');
  }
  if (settingSheet.getLastColumn() < 20 || !settingSheet.getRange("T1").getDisplayValue()) {
    settingSheet.getRange("T1").setValue('逾期兩週自動補寄 (T2)');
  }
  if (!settingSheet.getRange("T2").getDisplayValue()) {
    settingSheet.getRange("T2").setValue('否');
  }
  if (settingSheet.getLastColumn() < 21 || !settingSheet.getRange("U1").getDisplayValue()) {
    settingSheet.getRange("U1").setValue('案件編號去重 (U2)');
  }
  // 既有試算表升級時 U2 為空，預設開啟案件編號去重
  if (!settingSheet.getRange("U2").getDisplayValue()) {
    settingSheet.getRange("U2").setValue('是');
  }
  SpreadsheetApp.flush();
}

/**
 * 取得使用者顯示名稱（姓名 + email）
 * @param {string} email - 使用者 email
 * @returns {Object} { displayName: string, name: string, email: string }
 */
function getUserDisplayName(email) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
    if (!sheet) {
      return { displayName: email, name: '', email: email };
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { displayName: email, name: '', email: email };
    }
    
    // 讀取 D 欄 (email) 和 E 欄 (姓名)
    const userData = sheet.getRange(2, 4, lastRow - 1, 2).getDisplayValues();
    
    for (let i = 0; i < userData.length; i++) {
      const userEmail = userData[i][0].trim().toLowerCase();
      const userName = userData[i][1].trim();
      
      if (userEmail === email.toLowerCase() && userName) {
        return {
          displayName: `${userName} (${email})`,
          name: userName,
          email: email
        };
      }
    }
    
    return { displayName: email, name: '', email: email };
  } catch (e) {
    console.error('取得使用者名稱失敗: ' + e.message);
    return { displayName: email, name: '', email: email };
  }
}

/**
 * 檢查當前使用者是否有權限
 * @returns {Object} { authorized: boolean, email: string, message: string }
 */
function checkUserAuthorization() {
  try {
    const userEmail = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
    
    if (!userEmail) {
      return { authorized: false, email: '', message: '無法取得使用者資訊' };
    }
    
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
    if (!sheet) {
      return { authorized: false, email: userEmail, message: '無法讀取設定' };
    }
    
    // 讀取 D 欄所有授權使用者
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { authorized: false, email: userEmail, message: '尚未設定授權使用者' };
    }
    
    const authorizedUsers = sheet.getRange(2, 4, lastRow - 1, 1).getDisplayValues()
      .flat()
      .map(email => email.trim().toLowerCase())
      .filter(email => email.length > 0);
    
    // 如果 D 欄為空，允許所有使用者
    if (authorizedUsers.length === 0) {
      return { authorized: true, email: userEmail, message: '歡迎使用' };
    }
    
    const isAuthorized = authorizedUsers.includes(userEmail.toLowerCase());
    
    return {
      authorized: isAuthorized,
      email: userEmail,
      message: isAuthorized ? '歡迎使用' : '您沒有權限使用此系統'
    };
  } catch (e) {
    console.error('權限檢查失敗: ' + e.message);
    return { authorized: false, email: '', message: '權限檢查失敗: ' + e.message };
  }
}

function ensureLogSheetExists() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  
  // 標準標題列
  const headers = ['Timestamp', 'Status', 'Warning Name', 'Matched Asset', 'Action', 'Email Date', 'Message ID', 'Has Reply', 'Not In Use', 'Operator', 'Email Content', 'False Positive', 'Case Number'];
  
  if (!sheet) {
    // 工作表不存在，建立新的
    sheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    // 工作表已存在，檢查第一列是否有標題
    const firstRowValue = sheet.getRange(1, 1).getValue();
    
    // 如果第一列第一格為空或不是 'Timestamp'，則寫入標題
    if (!firstRowValue || firstRowValue !== 'Timestamp') {
      // 在第一列插入新行作為標題
      sheet.insertRowBefore(1);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    } else {
      // 補齊新增欄位標題，避免既有工作表缺少 L/M 欄標頭
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
}

/**
 * @returns {number|null} 新增紀錄的實際列號（含標題列），寫入失敗時為 null
 */
function logExecutionResult(status, warningName, asset, action, msgId, emailDate, hasReply = '', notInUse = '', emailContent = '', falsePositive = '', caseNumber = '') {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID).getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (sheet) {
      const time = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
      // 寫入順序：K 欄為 Email Content，L 欄為 False Positive，M 欄為 Case Number
      sheet.appendRow([time, status, warningName, asset, action, emailDate, msgId, hasReply, notInUse, '', emailContent, falsePositive, caseNumber]);
      return sheet.getLastRow();
    }
  } catch (e) {
    console.error("寫入 Log 失敗: " + e.message);
  }
  return null;
}

// ==========================================
// 5. 通知與草稿服務
// ==========================================

function createDraftForPersonA(warningName, matchedAsset, originalMessage, settings) {
  // 使用轉寄格式，讓收件人看到完整原始信件
  const originalSubject = originalMessage.getSubject();
  const subject = `Fwd: ${originalSubject}`;
  
  // 取得主要收件人（支援多個，以逗號分隔）
  const recipients = settings.assetHitRecipients || CONFIG.PERSON_A_EMAIL;
  
  // 組合轉寄郵件內容
  const forwardBody = `
親愛的同仁：

系統檢測到最新的漏洞預警通報內容與資訊資產名稱 "${matchedAsset}" 有相關性。
警訊名稱：${warningName}

請儘速確認並評估影響範圍。

---------- Forwarded message ---------
From: ${originalMessage.getFrom()}
Date: ${originalMessage.getDate()}
Subject: ${originalSubject}

${originalMessage.getPlainBody()}
  `.trim();
  
  GmailApp.createDraft(recipients, subject, forwardBody, withAlertSenderName());
  
  if (settings.chatNotify) {
    sendToChat(`🚨 **[資產命中] 已建立轉寄草稿**\n收件者：${recipients}\n偵測資產：${matchedAsset}\n警訊名稱：${warningName}`);
  }
}

function createDraftReplyToSenderB(warningName, originalMessage, settings) {
  // [修復] 恢復完整的信件內容
  const replyBody = `
    您好，
    
    已收到漏洞預警通知：
    "${warningName}"
    
    經確認，無相關軟硬體資產，無需處理。
    感謝通知。
  `;
  
  originalMessage.getThread().createDraftReply(replyBody, withAlertSenderName());
  
  if (settings.chatNotify) {
    sendToChat(`✅ **[無相關資產] 已建立回覆草稿**\n警訊名稱：${warningName}`);
  }
}

// ==========================================
// 5.1 直接寄信服務（未使用寄信通知功能）
// ==========================================

/**
 * 轉寄郵件給 Person A（資產命中時）
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {GmailMessage} originalMessage - 原始郵件
 * @param {Object} settings - 系統設定
 */
function sendEmailForPersonA(warningName, matchedAsset, originalMessage, settings) {
  try {
    // 使用 forward() 直接轉寄原始郵件，並附加前言說明
    const forwardNote = `
親愛的 A：

系統檢測到最新的漏洞預警通報內容與資訊資產名稱 "${matchedAsset}" 有相關性。
警訊名稱：${warningName}

請儘速確認並評估影響範圍。

此郵件由系統自動轉寄。
    `.trim();
    
    // 組合轉寄選項，包含 CC
    const forwardOptions = {
      body: forwardNote
    };
    
    // 如果有設定 CC 副本收件人
    if (settings.assetHitCc && settings.assetHitCc.trim()) {
      forwardOptions.cc = settings.assetHitCc.trim();
    }
    
    // 取得主要收件人（支援多個，以逗號分隔）
    const recipients = settings.assetHitRecipients || CONFIG.PERSON_A_EMAIL;
    
    // 使用 GmailMessage.forward() 轉寄原始郵件
    originalMessage.forward(recipients, withAlertSenderName(forwardOptions));
    
    if (settings.chatNotify) {
      const ccInfo = settings.assetHitCc ? `\nCC：${settings.assetHitCc}` : '';
      sendToChat(`📧 **[資產命中] 已轉寄通知**\n收件者：${recipients}\n偵測資產：${matchedAsset}\n警訊名稱：${warningName}${ccInfo}`);
    }
    
    return true;
  } catch (e) {
    console.error('轉寄給主要收件人失敗: ' + e.message);
    return false;
  }
}

/**
 * 直接回覆寄件者（無相關資產時）
 * @param {string} warningName - 警訊名稱
 * @param {GmailMessage} originalMessage - 原始郵件
 * @param {Object} settings - 系統設定
 */
function sendEmailReplyToSenderB(warningName, originalMessage, settings) {
  try {
    const replyBody = `
您好，

已收到漏洞預警通知：
「${warningName}」

經確認，無相關軟硬體資產，無需處理。
感謝通知。

此郵件由系統自動發送。
    `.trim();
    
    // 組合回覆選項，包含 CC
    const replyOptions = {};
    if (settings.notInUseCc && settings.notInUseCc.trim()) {
      replyOptions.cc = settings.notInUseCc.trim();
    }
    
    originalMessage.reply(replyBody, withAlertReplySenderName(replyOptions));
    
    if (settings.chatNotify) {
      const ccInfo = settings.notInUseCc ? `\nCC：${settings.notInUseCc}` : '';
      sendToChat(`📧 **[無相關資產] 已直接寄信回覆**\n警訊名稱：${warningName}${ccInfo}`);
    }
    
    return true;
  } catch (e) {
    console.error('回覆寄件者失敗: ' + e.message);
    return false;
  }
}

const NOT_IN_USE_STATUS_TEXT = '【未使用】經人工確認，未使用相關產品。';
const PROCESSED_STATUS_TEXT = '【已處理】經評估確認影響範圍，已依防護建議和建議措施，完成必要之風險處置措施和更新修補。';

/**
 * 產生回覆本文中的「內容說明」區塊；沒有內容時回傳空字串，讓本文與未帶內容說明時完全相同。
 * @param {string} [contentDescription] - extractContentDescription 的結果
 * @returns {string}
 */
function formatContentDescriptionBlock(contentDescription) {
  const content = String(contentDescription || '').trim();
  return content ? `內容說明：\n${content}\n\n` : '';
}

/**
 * 建立「未使用」情境的回覆本文（模擬點擊者本人回信樣態）
 * 寄信、草稿、預覽彈窗三處共用，確保內容一致。
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {string} userDisplayName - 操作者顯示名稱
 * @param {string} [contentDescription] - 原信的完整內容說明；有值時插入警訊名稱下方
 * @returns {string} 回覆本文
 */
function buildNotInUseReplyBody(warningName, matchedAsset, userDisplayName, contentDescription) {
  return `
您好，

已收到漏洞預警通知：
「${warningName}」

${formatContentDescriptionBlock(contentDescription)}${NOT_IN_USE_STATUS_TEXT}
感謝通知。

處理人員：${userDisplayName}

克霖敬上`.trim();
}

/**
 * 建立「已處理」情境的回覆本文（模擬點擊者本人回信樣態）
 * 寄信、草稿、預覽彈窗三處共用，確保內容一致。
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {string} userDisplayName - 操作者顯示名稱
 * @param {string} timestamp - 處理時間
 * @param {string} [contentDescription] - 原信的完整內容說明；有值時插入警訊名稱下方
 * @returns {string} 回覆本文
 */
function buildProcessedReplyBody(warningName, matchedAsset, userDisplayName, timestamp, contentDescription) {
  return `
您好，

關於漏洞預警通知：
「${warningName}」

${formatContentDescriptionBlock(contentDescription)}${PROCESSED_STATUS_TEXT}

處理人員：${userDisplayName}
處理時間：${timestamp}

如有任何問題，請隨時聯繫。

克霖敬上`.trim();
}

/**
 * 包裝回覆信件的 Inline HTML 外殼（相容 Outlook / Gmail）
 * @param {string} innerHtml
 * @returns {string}
 */
function buildReplyEmailHtmlWrapper(innerHtml) {
  return `<div style="font-family:'Microsoft JhengHei','PingFang TC',Arial,sans-serif;font-size:14px;line-height:1.75;color:#1f2937;">${innerHtml}</div>`;
}

/**
 * 產生「未使用 / 已處理」狀態的語意雙色重點框 HTML（方案 C）
 * @param {string} text
 * @param {'notInUse'|'processed'} variant
 * @returns {string}
 */
function buildReplyHighlightHtml(text, variant) {
  const isNotInUse = variant === 'notInUse';
  const bg = isNotInUse ? '#fef08a' : '#dcfce7';
  const border = isNotInUse ? '#d97706' : '#15803d';
  const textColor = isNotInUse ? '#111827' : '#14532d';
  return `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;margin:14px 0;"><tr><td bgcolor="${bg}" style="background-color:${bg};border-left:4px solid ${border};padding:10px 14px;font-family:'Microsoft JhengHei','PingFang TC',Arial,sans-serif;font-size:15px;line-height:1.65;color:${textColor};"><span style="font-weight:700;text-decoration:underline;color:${textColor};"><strong><u>${escapeHtmlForEmail(text)}</u></strong></span></td></tr></table>`;
}

/**
 * 產生 HTML 回覆信件中的「內容說明」段落；沒有內容時回傳空字串
 * @param {string} [contentDescription]
 * @returns {string}
 */
function formatContentDescriptionHtmlBlock(contentDescription) {
  const content = String(contentDescription || '').trim();
  return content
    ? `<p style="margin:0 0 12px 0;">內容說明：<br>${formatMultilineForEmailHtml(content)}</p>`
    : '';
}

/**
 * 建立「未使用」情境的 HTML 回覆本文（方案 C）
 */
function buildNotInUseReplyHtml(warningName, matchedAsset, userDisplayName, contentDescription) {
  const innerHtml = [
    '<p style="margin:0 0 12px 0;">您好，</p>',
    `<p style="margin:0 0 12px 0;">已收到漏洞預警通知：<br>「${escapeHtmlForEmail(warningName)}」</p>`,
    formatContentDescriptionHtmlBlock(contentDescription),
    buildReplyHighlightHtml(NOT_IN_USE_STATUS_TEXT, 'notInUse'),
    '<p style="margin:0 0 12px 0;">感謝通知。</p>',
    `<p style="margin:0 0 12px 0;">處理人員：${escapeHtmlForEmail(userDisplayName)}</p>`,
    '<p style="margin:0;">克霖敬上</p>'
  ].join('');
  return buildReplyEmailHtmlWrapper(innerHtml);
}

/**
 * 建立「已處理」情境的 HTML 回覆本文（方案 C）
 */
function buildProcessedReplyHtml(warningName, matchedAsset, userDisplayName, timestamp, contentDescription) {
  const innerHtml = [
    '<p style="margin:0 0 12px 0;">您好，</p>',
    `<p style="margin:0 0 12px 0;">關於漏洞預警通知：<br>「${escapeHtmlForEmail(warningName)}」</p>`,
    formatContentDescriptionHtmlBlock(contentDescription),
    buildReplyHighlightHtml(PROCESSED_STATUS_TEXT, 'processed'),
    `<p style="margin:0 0 12px 0;">處理人員：${escapeHtmlForEmail(userDisplayName)}<br>處理時間：${escapeHtmlForEmail(timestamp)}</p>`,
    '<p style="margin:0 0 12px 0;">如有任何問題，請隨時聯繫。</p>',
    '<p style="margin:0;">克霖敬上</p>'
  ].join('');
  return buildReplyEmailHtmlWrapper(innerHtml);
}

/**
 * 直接寄信回覆（未使用情境 - 手動操作）
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {Object} userInfo - 操作者資訊
 * @param {GmailMessage|null} originalMessage - 原始郵件
 * @param {Object} settings - 系統設定
 * @returns {boolean} 是否成功寄信
 */
function sendEmailForNotInUse(warningName, matchedAsset, userInfo, originalMessage, settings) {
  try {
    const contentDescription = getContentDescriptionFromMessage(originalMessage);
    const replyBody = buildNotInUseReplyBody(warningName, matchedAsset, userInfo.displayName, contentDescription);
    const replyHtmlBody = buildNotInUseReplyHtml(warningName, matchedAsset, userInfo.displayName, contentDescription);

    // 組合回覆選項，包含 CC 與 HTML 內文
    const replyOptions = { htmlBody: replyHtmlBody };
    if (settings.notInUseCc && settings.notInUseCc.trim()) {
      replyOptions.cc = settings.notInUseCc.trim();
    }
    
    if (originalMessage) {
      // 直接回覆原始郵件
      originalMessage.reply(replyBody, withAlertReplySenderName(replyOptions));
    } else {
      // 無法找到原始郵件，發送獨立郵件
      const subject = `[無需處理] ${warningName}`;
      const sendOptions = { htmlBody: replyHtmlBody };
      if (settings.notInUseCc && settings.notInUseCc.trim()) {
        sendOptions.cc = settings.notInUseCc.trim();
      }
      GmailApp.sendEmail(CONFIG.SENDER_B_EMAILS[0] || '', subject, replyBody, withAlertReplySenderName(sendOptions));
    }
    
    if (settings.chatNotify) {
      const ccInfo = settings.notInUseCc ? `\nCC：${settings.notInUseCc}` : '';
      sendToChat(`📧 **[未使用] 已直接寄信回覆**\n警訊：${warningName}\n資產：${matchedAsset}\n處理者：${userInfo.displayName}${ccInfo}`);
    }
    
    return true;
  } catch (e) {
    console.error('寄信回覆失敗: ' + e.message);
    return false;
  }
}

/**
 * 直接寄信回覆（已處理情境 - 手動操作）
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {Object} userInfo - 操作者資訊
 * @param {string} timestamp - 處理時間
 * @param {GmailMessage|null} originalMessage - 原始郵件
 * @param {Object} settings - 系統設定
 * @returns {boolean} 是否成功寄信
 */
function sendEmailForProcessed(warningName, matchedAsset, userInfo, timestamp, originalMessage, settings) {
  try {
    const contentDescription = getContentDescriptionFromMessage(originalMessage);
    const replyBody = buildProcessedReplyBody(warningName, matchedAsset, userInfo.displayName, timestamp, contentDescription);
    const replyHtmlBody = buildProcessedReplyHtml(warningName, matchedAsset, userInfo.displayName, timestamp, contentDescription);

    // 組合回覆選項，包含 CC 與 HTML 內文
    const replyOptions = { htmlBody: replyHtmlBody };
    if (settings.processedCc && settings.processedCc.trim()) {
      replyOptions.cc = settings.processedCc.trim();
    }
    
    if (originalMessage) {
      // 直接回覆原始郵件
      originalMessage.reply(replyBody, withAlertReplySenderName(replyOptions));
    } else {
      // 無法找到原始郵件，發送獨立郵件
      const subject = `[已處理] ${warningName}`;
      const sendOptions = { htmlBody: replyHtmlBody };
      if (settings.processedCc && settings.processedCc.trim()) {
        sendOptions.cc = settings.processedCc.trim();
      }
      GmailApp.sendEmail(CONFIG.SENDER_B_EMAILS[0] || '', subject, replyBody, withAlertReplySenderName(sendOptions));
    }
    
    if (settings.chatNotify) {
      const ccInfo = settings.processedCc ? `\nCC：${settings.processedCc}` : '';
      sendToChat(`📧 **[已處理] 已直接寄信回覆**\n警訊：${warningName}\n資產：${matchedAsset}\n處理者：${userInfo.displayName}\n時間：${timestamp}${ccInfo}`);
    }
    
    return true;
  } catch (e) {
    console.error('已處理寄信回覆失敗: ' + e.message);
    return false;
  }
}

/**
 * 建立「未使用」情境的回覆草稿
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {Object} userInfo - 操作者資訊
 * @param {GmailMessage|null} originalMessage - 原始郵件
 * @param {Object} settings - 系統設定
 * @returns {boolean} 是否成功建立草稿
 */
function createDraftForNotInUse(warningName, matchedAsset, userInfo, originalMessage, settings) {
  try {
    const contentDescription = getContentDescriptionFromMessage(originalMessage);
    const replyBody = buildNotInUseReplyBody(warningName, matchedAsset, userInfo.displayName, contentDescription);
    const replyHtmlBody = buildNotInUseReplyHtml(warningName, matchedAsset, userInfo.displayName, contentDescription);

    if (originalMessage) {
      // 在原始執行緒建立回覆草稿
      originalMessage.getThread().createDraftReply(replyBody, withAlertSenderName({ htmlBody: replyHtmlBody }));
    } else {
      // 無法找到原始郵件，建立獨立草稿
      const subject = `[無需處理] ${warningName}`;
      GmailApp.createDraft(CONFIG.SENDER_B_EMAILS[0] || '', subject, replyBody, withAlertSenderName({ htmlBody: replyHtmlBody }));
    }
    
    if (settings.chatNotify) {
      sendToChat(`🚫 **[未使用] 已建立回覆草稿**\n警訊：${warningName}\n資產：${matchedAsset}\n處理者：${userInfo.displayName}`);
    }
    
    return true;
  } catch (e) {
    console.error('建立未使用草稿失敗: ' + e.message);
    return false;
  }
}

/**
 * 建立「已處理」情境的通知草稿
 * @param {string} warningName - 警訊名稱
 * @param {string} matchedAsset - 命中資產
 * @param {Object} userInfo - 操作者資訊
 * @param {string} timestamp - 處理時間
 * @param {GmailMessage|null} originalMessage - 原始郵件
 * @param {Object} settings - 系統設定
 * @returns {boolean} 是否成功建立草稿
 */
function createDraftForProcessed(warningName, matchedAsset, userInfo, timestamp, originalMessage, settings) {
  try {
    const contentDescription = getContentDescriptionFromMessage(originalMessage);
    const replyBody = buildProcessedReplyBody(warningName, matchedAsset, userInfo.displayName, timestamp, contentDescription);
    const replyHtmlBody = buildProcessedReplyHtml(warningName, matchedAsset, userInfo.displayName, timestamp, contentDescription);

    if (originalMessage) {
      // 在原始執行緒建立回覆草稿
      originalMessage.getThread().createDraftReply(replyBody, withAlertSenderName({ htmlBody: replyHtmlBody }));
    } else {
      // 無法找到原始郵件，建立獨立草稿
      const subject = `[已處理] ${warningName}`;
      GmailApp.createDraft(CONFIG.SENDER_B_EMAILS[0] || '', subject, replyBody, withAlertSenderName({ htmlBody: replyHtmlBody }));
    }
    
    if (settings.chatNotify) {
      sendToChat(`✅ **[已處理] 已建立通知草稿**\n警訊：${warningName}\n資產：${matchedAsset}\n處理者：${userInfo.displayName}\n時間：${timestamp}`);
    }
    
    return true;
  } catch (e) {
    console.error('建立已處理草稿失敗: ' + e.message);
    return false;
  }
}
function sendToChat(text) {
  if (!CONFIG.GOOGLE_CHAT_WEBHOOK_URL || CONFIG.GOOGLE_CHAT_WEBHOOK_URL.includes('YOUR_KEY')) {
    console.log("模擬 Chat 通知: " + text);
    return;
  }
  try {
    UrlFetchApp.fetch(CONFIG.GOOGLE_CHAT_WEBHOOK_URL, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({ text: text }),
      muteHttpExceptions: true
    });
  } catch (e) {
    console.error("Chat 通知失敗: " + e.message);
  }
}

// ==========================================
// 6. 測試函式 (Test Functions)
// ==========================================

/**
 * 📧 寄信測試函式 - 預覽所有郵件類型的內容
 * 在 Apps Script 編輯器中執行此函式，可在「執行紀錄」中查看郵件預覽
 * ⚠️ 此函式不會實際發送郵件，僅供測試預覽用
 */
function testEmailPreview() {
  console.log('='.repeat(60));
  console.log('📧 寄信測試函式 - 郵件內容預覽');
  console.log('='.repeat(60));
  console.log('⚠️ 注意：此函式不會實際發送郵件，僅供預覽測試');
  console.log('');
  
  // 模擬資料
  const testData = {
    warningName: 'Apache HTTP Server 多個安全漏洞 (CVE-2024-XXXX)',
    matchedAsset: 'Apache, HTTP Server',
    userEmail: Session.getActiveUser().getEmail() || 'test@example.com',
    timestamp: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"),
    originalEmailBody: '這是原始郵件內容的模擬摘要...\n警訊名稱：Apache HTTP Server 多個安全漏洞\n影響平台：Apache HTTP Server 2.4.x\n影響等級：高'
  };
  
  const userInfo = {
    displayName: `測試使用者 (${testData.userEmail})`,
    name: '測試使用者',
    email: testData.userEmail
  };
  
  // 讀取當前設定
  const settings = getSystemSettings();
  console.log('📋 當前系統設定：');
  console.log(`   - 掃描已讀信件: ${settings.scanRead ? '是' : '否'}`);
  console.log(`   - Chat 通知: ${settings.chatNotify ? '是' : '否'}`);
  console.log(`   - 命中資產通知 (I2): ${settings.assetHitNotify ? '是' : '否'}`);
  console.log(`   - 未使用寄信通知 (G2): ${settings.notInUseSendEmail ? '是' : '否'}`);
  console.log(`   - 已處理寄信通知 (H2): ${settings.processedSendEmail ? '是' : '否'}`);
  console.log(`   - 命中資產自動草稿 (N2): ${settings.assetHitAutoDraft ? '是' : '否'}`);
  console.log(`   - 未使用自動草稿 (O2): ${settings.notInUseAutoDraft ? '是' : '否'}`);
  console.log(`   - 已處理自動草稿 (P2): ${settings.processedAutoDraft ? '是' : '否'}`);
  console.log('');
  
  // ====== 情境 1: 資產命中 - 轉寄給 Person A ======
  console.log('-'.repeat(60));
  console.log('📬 情境 1: 資產命中 - 轉寄給 Person A');
  console.log('-'.repeat(60));
  console.log(`觸發條件: assetHitNotify=${settings.assetHitNotify ? '是' : '否'} (命中資產時轉寄給 Person A)`);
  console.log(`收件者: ${CONFIG.PERSON_A_EMAIL}`);
  console.log(`方式: 轉寄原始郵件 (Forward)，Person A 可看到完整原始信件內容`);
  console.log(`主旨: Fwd: [原始郵件主旨]`);
  console.log('');
  console.log('郵件內容 (轉寄前言 + 原始郵件):');
  console.log('---');
  console.log(`親愛的 A：

系統檢測到最新的漏洞預警通報內容與資訊資產名稱 "${testData.matchedAsset}" 有相關性。
警訊名稱：${testData.warningName}

請儘速確認並評估影響範圍。

此郵件由系統自動轉寄。

---------- Forwarded message ---------
From: [原始寄件者]
Date: [原始日期]
Subject: [原始主旨]

${testData.originalEmailBody}
...（完整原始郵件內容）`);
  console.log('---');
  console.log('');
  
  // ====== 情境 2: 無相關資產 (未使用) - 回覆寄件者 ======
  console.log('-'.repeat(60));
  console.log('📬 情境 2: 無相關資產 (未使用) - 回覆原寄件者');
  console.log('-'.repeat(60));
  console.log(`觸發條件: notInUseSendEmail=${settings.notInUseSendEmail ? '是' : '否'} (無命中資產時自動回覆)`);
  console.log(`收件者: ${CONFIG.SENDER_B_EMAILS[0]} (回覆原始郵件)`);
  console.log('');
  console.log('郵件內容:');
  console.log('---');
  console.log(`您好，

已收到漏洞預警通知：
「${testData.warningName}」

經確認，無相關軟硬體資產，無需處理。
感謝通知。

此郵件由系統自動發送。`);
  console.log('---');
  console.log('');
  
  // ====== 情境 3: 手動標記「未使用」======
  console.log('-'.repeat(60));
  console.log('📬 情境 3: 手動標記「未使用」- 回覆寄件者');
  console.log('-'.repeat(60));
  console.log(`收件者: ${CONFIG.SENDER_B_EMAILS[0]} (回覆原始郵件)`);
  console.log(`觸發條件: 使用者在儀表板點選「未使用」且 notInUseSendEmail=${settings.notInUseSendEmail ? '是' : '否'}`);
  console.log('');
  console.log('郵件內容:');
  console.log('---');
  console.log(buildNotInUseReplyBody(testData.warningName, testData.matchedAsset, userInfo.displayName));
  console.log('---');
  console.log('');
  
  // ====== 情境 4: 手動標記「已處理」======
  console.log('-'.repeat(60));
  console.log('📬 情境 4: 手動標記「已處理」- 回覆寄件者');
  console.log('-'.repeat(60));
  console.log(`收件者: ${CONFIG.SENDER_B_EMAILS[0]} (回覆原始郵件)`);
  console.log(`觸發條件: 使用者在儀表板點選「已處理」且 processedSendEmail=${settings.processedSendEmail ? '是' : '否'}`);
  console.log('');
  console.log('郵件內容:');
  console.log('---');
  console.log(buildProcessedReplyBody(testData.warningName, testData.matchedAsset, userInfo.displayName, testData.timestamp));
  console.log('---');
  console.log('');
  
  // ====== 設定摘要 ======
  console.log('='.repeat(60));
  console.log('📊 郵件發送邏輯摘要');
  console.log('='.repeat(60));
  console.log('');
  console.log('【自動掃描時】');
  console.log(`  資產命中 → ${settings.assetHitNotify ? '轉寄給 Person A (含完整原始信件)' : (settings.assetHitAutoDraft ? '建立轉寄草稿' : '僅紀錄')}`);
  console.log(`  無命中   → ${settings.notInUseSendEmail ? '直接回覆寄件者' : (settings.notInUseAutoDraft ? '建立回覆草稿' : '僅紀錄')}`);
  console.log('');
  console.log('【手動操作時】');
  console.log(`  點選「未使用」→ ${settings.notInUseSendEmail ? '直接寄信回覆' : (settings.notInUseAutoDraft ? '建立草稿' : '僅更新狀態')}`);
  console.log(`  點選「已處理」→ ${settings.processedSendEmail ? '直接寄信回覆' : (settings.processedAutoDraft ? '建立草稿' : '僅更新狀態')}`);
  console.log('');
  console.log('='.repeat(60));
  console.log('✅ 測試完成！以上為郵件內容預覽，未實際發送任何郵件。');
  console.log('='.repeat(60));
}

/**
 * 📧 實際發送測試郵件（給自己）
 * ⚠️ 此函式會實際發送一封測試郵件到你的信箱
 */
function testSendEmailToMyself() {
  const myEmail = Session.getActiveUser().getEmail();
  
  if (!myEmail) {
    console.error('❌ 無法取得你的 Email 地址');
    return;
  }
  
  console.log('='.repeat(60));
  console.log('📧 實際發送測試郵件');
  console.log('='.repeat(60));
  console.log(`收件者: ${myEmail}`);
  console.log('');
  
  const subject = '[測試郵件] 資安預警系統寄信功能測試';
  const body = `
這是一封測試郵件。

系統資訊：
- 發送時間: ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")}
- Person A Email: ${CONFIG.PERSON_A_EMAIL}
- 寄件者 Email: ${CONFIG.SENDER_B_EMAILS.join(', ')}

如果你收到這封郵件，表示寄信功能運作正常。

此郵件由系統自動發送。
  `.trim();
  
  try {
    GmailApp.sendEmail(myEmail, subject, body, withAlertSenderName());
    console.log('✅ 測試郵件已發送！請檢查你的收件匣。');
  } catch (e) {
    console.error('❌ 發送失敗: ' + e.message);
  }
}

/**
 * 📋 列出所有設定值
 * 用於快速檢視當前系統設定
 */
function testShowCurrentSettings() {
  console.log('='.repeat(60));
  console.log('📋 當前系統設定');
  console.log('='.repeat(60));
  
  const settings = getSystemSettings();
  
  console.log('');
  console.log('【基本設定】');
  console.log(`  掃描已讀信件 (A2): ${settings.scanRead ? '✅ 是' : '❌ 否'}`);
  console.log(`  Chat 通知 (C2): ${settings.chatNotify ? '✅ 是' : '❌ 否'}`);
  console.log('');
  console.log('【命中資產通知設定】');
  console.log(`  命中資產通知 Person A (I2): ${settings.assetHitNotify ? '✅ 是' : '❌ 否'}`);
  console.log(`  命中資產自動草稿 (N2): ${settings.assetHitAutoDraft ? '✅ 是' : '❌ 否'}`);
  console.log('');
  console.log('【自動寄信設定】');
  console.log(`  未使用寄信通知 (G2): ${settings.notInUseSendEmail ? '✅ 是' : '❌ 否'}`);
  console.log(`  未使用自動草稿 (O2): ${settings.notInUseAutoDraft ? '✅ 是' : '❌ 否'}`);
  console.log(`  已處理寄信通知 (H2): ${settings.processedSendEmail ? '✅ 是' : '❌ 否'}`);
  console.log(`  已處理自動草稿 (P2): ${settings.processedAutoDraft ? '✅ 是' : '❌ 否'}`);
  console.log('');
  console.log('【郵件收件者設定】');
  console.log(`  Person A: ${CONFIG.PERSON_A_EMAIL}`);
  console.log(`  Person B (測試互動信收件人): ${CONFIG.PERSON_B_EMAIL || '（未設定）'}`);
  console.log(`  寄件者篩選: ${CONFIG.SENDER_B_EMAILS.join(', ')}`);
  console.log(`  標題關鍵字: ${CONFIG.SUBJECT_KEYWORDS.join(', ')}`);
  console.log('');
  console.log('='.repeat(60));
}


// ==========================================
// 7. 觸發器版本測試與驗證
// ==========================================

/**
 * 測試觸發器執行時使用的部署版本
 * 執行方式：
 * 1. 手動執行：在編輯器中選擇此函式並點「執行」
 * 2. 觸發器執行：讓觸發器自動執行後，查看 SystemLogs 的記錄
 */
function testTriggerDeploymentVersion() {
  console.log('='.repeat(60));
  console.log('🔍 觸發器版本檢查');
  console.log('='.repeat(60));
  console.log('');
  
  // 取得執行環境資訊
  const scriptId = ScriptApp.getScriptId();
  const dynamicUrl = ScriptApp.getService().getUrl();
  const configUrl = CONFIG.WEB_APP_URL || '（未設定）';
  const finalUrl = getWebAppUrl();
  
  console.log('【執行環境資訊】');
  console.log(`Script ID: ${scriptId}`);
  console.log(`執行時間: ${new Date().toLocaleString('zh-TW', {timeZone: 'Asia/Taipei'})}`);
  console.log('');
  
  console.log('【網址資訊】');
  console.log(`動態取得 (ScriptApp): ${dynamicUrl}`);
  console.log(`CONFIG 設定: ${configUrl}`);
  console.log(`最終使用 (getWebAppUrl): ${finalUrl}`);
  console.log('');
  
  // 提取部署 ID
  const extractDeploymentId = (url) => {
    const match = url.match(/\/s\/([^\/\?]+)/);
    return match ? match[1] : '未知';
  };
  
  const dynamicDeployId = extractDeploymentId(dynamicUrl);
  const configDeployId = extractDeploymentId(configUrl);
  const finalDeployId = extractDeploymentId(finalUrl);
  
  console.log('【部署 ID】');
  console.log(`動態取得的部署 ID: ${dynamicDeployId}`);
  console.log(`CONFIG 設定的部署 ID: ${configDeployId}`);
  console.log(`最終使用的部署 ID: ${finalDeployId}`);
  console.log('');
  
  // 檢查一致性
  const allMatch = (dynamicDeployId === configDeployId) && (configDeployId === finalDeployId);
  const configMatch = (configDeployId === finalDeployId);
  
  console.log('【一致性檢查】');
  console.log(`所有網址一致: ${allMatch ? '✅ 是' : '❌ 否'}`);
  console.log(`CONFIG 與實際使用一致: ${configMatch ? '✅ 是' : '❌ 否'}`);
  console.log('');
  
  // 檢查 ACTION_SECRET
  const secret = CONFIG.ACTION_SECRET || '';
  const isDefault = secret === 'REPLACE_WITH_RANDOM_SECRET' || secret === '';
  
  console.log('【安全性檢查】');
  console.log(`ACTION_SECRET 長度: ${secret.length} 字元`);
  console.log(`是否為預設值: ${isDefault ? '❌ 是（不安全）' : '✅ 否'}`);
  console.log('');
  
  // 測試互動信按鈕生成
  const testMsgId = 'TEST_MSG_' + Date.now();
  const testStatus = '已處理';
  const testPayload = `${testMsgId}|${testStatus}`;
  const testToken = makeActionToken(testPayload);
  
  const buttonParams = [
    'action=usageReply',
    'status=' + encodeURIComponent(testStatus),
    'msgId=' + encodeURIComponent(testMsgId),
    'op=test@as.edu.tw',
    'token=' + encodeURIComponent(testToken)
  ];
  const testButtonUrl = finalUrl + '?' + buttonParams.join('&');
  
  console.log('【互動信按鈕測試】');
  console.log(`測試按鈕網址:\n${testButtonUrl}`);
  console.log('');
  
  // 總結
  console.log('='.repeat(60));
  console.log('📊 診斷結果');
  console.log('='.repeat(60));
  console.log('');
  
  const issues = [];
  const warnings = [];
  
  if (configUrl === '（未設定）') {
    warnings.push('⚠️ 未設定 CONFIG.WEB_APP_URL（建議設定以確保網址穩定）');
  }
  
  if (!allMatch && configUrl !== '（未設定）') {
    warnings.push('⚠️ 動態網址與 CONFIG 不一致（可能是舊部署，建議更新 CONFIG.WEB_APP_URL）');
  }
  
  if (isDefault) {
    issues.push('❌ ACTION_SECRET 仍為預設值（不安全，請改為隨機字串）');
  }
  
  if (dynamicDeployId === '未知') {
    issues.push('❌ 無法取得部署 ID（可能未正確部署為 Web App）');
  }
  
  if (issues.length === 0 && warnings.length === 0) {
    console.log('✅ 所有檢查通過！觸發器版本設定正確。');
  } else {
    if (issues.length > 0) {
      console.log('❌ 發現以下問題：');
      issues.forEach(issue => console.log(`   ${issue}`));
      console.log('');
    }
    if (warnings.length > 0) {
      console.log('⚠️ 發現以下警告：');
      warnings.forEach(warning => console.log(`   ${warning}`));
      console.log('');
    }
  }
  
  console.log('建議動作：');
  if (configUrl === '（未設定）') {
    console.log('1. 在 env.js 的 CONFIG 中加入:');
    console.log(`   WEB_APP_URL: '${dynamicUrl}',`);
  } else if (!allMatch) {
    console.log('1. 更新 env.js 的 CONFIG.WEB_APP_URL 為:');
    console.log(`   WEB_APP_URL: '${dynamicUrl}',`);
    console.log('2. 儲存後重新部署');
  }
  
  if (isDefault) {
    console.log('2. 修改 env.js 的 CONFIG.ACTION_SECRET 為隨機字串');
    console.log('   產生方式：在瀏覽器 console 執行');
    console.log("   Array.from(crypto.getRandomValues(new Uint8Array(32))).map(b => b.toString(16).padStart(2, '0')).join('')");
  }
  
  console.log('');
  console.log('='.repeat(60));
  
  // 寫入測試記錄到 SystemLogs（方便觀察觸發器執行時的版本）
  try {
    const executionType = Session.getActiveUser().getEmail() ? '手動執行' : '觸發器執行';
    logExecutionResult(
      'TEST',
      `觸發器版本測試 - ${executionType}`,
      `部署 ID: ${finalDeployId}`,
      `動態: ${dynamicDeployId} | 設定: ${configDeployId} | 使用: ${finalDeployId}`,
      '',
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"),
      '',
      '',
      '',
      ''
    );
    console.log('✅ 測試記錄已寫入 SystemLogs 工作表');
  } catch (e) {
    console.log('⚠️ 無法寫入 SystemLogs: ' + e.message);
  }
}

/**
 * 簡化版觸發器測試（只記錄到 Log，不輸出 console）
 * 適合加入到實際的觸發器流程中
 */
function logTriggerVersion() {
  try {
    const dynamicUrl = ScriptApp.getService().getUrl();
    const configUrl = CONFIG.WEB_APP_URL || '未設定';
    const finalUrl = getWebAppUrl();
    
    const extractId = (url) => {
      const match = url.match(/\/s\/([^\/\?]+)/);
      return match ? match[1] : '未知';
    };
    
    const info = `動態:${extractId(dynamicUrl)} | 設定:${extractId(configUrl)} | 使用:${extractId(finalUrl)}`;
    
    logExecutionResult(
      'INFO',
      '觸發器版本記錄',
      '部署 ID 追蹤',
      info,
      '',
      Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss"),
      '',
      '',
      '',
      ''
    );
  } catch (e) {
    console.error('記錄觸發器版本失敗: ' + e.message);
  }
}
