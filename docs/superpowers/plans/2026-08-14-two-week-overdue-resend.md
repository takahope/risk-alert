# 兩週逾期自動補寄通知信 (Two-Week Overdue Resend) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 在 Google Apps Script 與 Dashboard 前端中新增「逾期兩週自動補寄互動確認信」功能，採用兩階段階梯催辦機制（14天提醒 + 30天提醒），兩週信件中明確標示「若再 2 週未回覆處理，資服處將會寄送逾期通知」。

**Architecture:** 
1. `Settings` 工作表擴充 T 欄儲存 `autoResendTwoWeeksInteractive` 開關狀態。
2. 後端 `code.js` 擴充郵件產生範本支援 `reminderType`（加入即將逾期警示框與主旨前綴 `【案件即將逾期】`），並以單次全表掃描實作 14 天與 30 天雙階段逾期判定與發信防重機制。
3. 前端 `Dashboard.html` 系統設定抽屜新增獨立開關與手動檢查按鈕。

**Tech Stack:** Google Apps Script (JavaScript ES6+), Google Sheets API, GmailApp, HTML5 / CSS3 / Vanilla JavaScript.

## Global Constraints

- **GAS 部署聲明**：依據專案規範，修改 GAS 相關檔案後需於完成時提供部署說明，禁止主動執行 `clasp push`。
- **無模組包裝**：`code.js` 暴露給前端 `google.script.run` 調用之函式必須保持在全域頂層範圍（Top-level scope）。
- **即時落地**：每次發送信件更新 `SystemLogs` Action 欄位後，必須立即調用 `SpreadsheetApp.flush()` 以防止超時重複寄信。
- **縮排風格**：JavaScript 與 HTML 統一採用 2 格空白縮排。

---

### Task 1: 後端系統設定與工作表 Schema 擴充 (Settings Schema)

**Files:**
- Modify: `code.js:568-644`, `code.js:1515-1541`

**Interfaces:**
- Consumes: Google Sheets `Settings` 工作表
- Produces: `settings.autoResendTwoWeeksInteractive` (Boolean), `updateSystemSetting('autoResendTwoWeeksInteractive', isEnabled)`

- [ ] **Step 1: 更新 `ensureSettingsSheetExists` 函式**

在 `code.js` 的 `ensureSettingsSheetExists` 函式中，新增 T1 標題 `逾期兩週自動補寄 (T2)` 與 T2 預設值 `否`：

```javascript
// 在 ensureSettingsSheetExists 中：
// 1. 初始化新工作表時 appendRow 加入 T 欄
settingSheet.appendRow(['掃描已讀信件 (A2)', '開啟自動草稿 (B2)', '開啟Chat通知 (C2)', '授權使用者 (D欄)', '使用者姓名 (E欄)', '保留欄位 (F欄)', '未使用寄信通知 (G2)', '已處理寄信通知 (H2)', '命中資產通知 (I2)', '命中資產CC (J2)', '未使用CC (K2)', '已處理CC (L2)', '命中資產主要收件人 (M2)', '命中資產自動草稿 (N2)', '未使用自動草稿 (O2)', '已處理自動草稿 (P2)', '一律轉寄資訊組確認 (Q2)', '互動信寄送模式 (R2)', '逾期一個月自動補寄 (S2)', '逾期兩週自動補寄 (T2)']);
settingSheet.appendRow(['否', '是', '是', '', '', '', '否', '否', '是', '', '', '', CONFIG.PERSON_A_EMAIL, '否', '否', '否', '否', 'groupTo', '否', '否']);

// 2. 對於既有工作表，補齊 T1 與 T2
if (settingSheet.getLastColumn() < 20 || !settingSheet.getRange("T1").getDisplayValue()) {
  settingSheet.getRange("T1").setValue('逾期兩週自動補寄 (T2)');
}
if (!settingSheet.getRange("T2").getDisplayValue()) {
  settingSheet.getRange("T2").setValue('否');
}
```

- [ ] **Step 2: 更新 `getSystemSettings` 與 `updateSystemSetting`**

在 `code.js` 中擴充：
1. `getSystemSettings()` 新增讀取 T2：
```javascript
autoResendTwoWeeksInteractive: sheet.getRange("T2").getDisplayValue() === "是", // T2: 逾期兩週自動補寄
```
2. `updateSystemSetting(key, isEnabled)` 支援 T2 寫入：
```javascript
if (key === 'autoResendTwoWeeksInteractive') sheet.getRange("T2").setValue(val); // T2: 逾期兩週自動補寄
```

- [ ] **Step 3: 驗證 Settings 讀寫邏輯**

檢查 `code.js` 語法正確性，確認 key 名稱與儲存格參照（`T2`）一致。

- [ ] **Step 4: Commit**

```bash
git add code.js
git commit -m "Add autoResendTwoWeeksInteractive setting schema and getters"
```

---

### Task 2: 郵件範本產生與發送函式擴充 (Email Template & Delivery)

**Files:**
- Modify: `code.js:367-495`

**Interfaces:**
- Consumes: `warningName`, `matchedAsset`, `originalMessage`, `settings`, `reminderType`
- Produces: `buildInteractiveSubject(warningName, prefix)`, `buildInteractiveNotifyHtml(opts)`, `deliverInteractiveNotify(...)`

- [ ] **Step 1: 更新 `buildInteractiveSubject` 支援自訂主旨前綴**

```javascript
function buildInteractiveSubject(warningName, prefix) {
  const MAX_NAME_LEN = 120;  // 主旨保留給警訊名稱的字數，加前綴後仍遠低於 Gmail 上限
  const tag = prefix || '【請確認】';
  const oneLine = String(warningName || '').replace(/\s+/g, ' ').trim() || '資安預警';
  const clipped = oneLine.length > MAX_NAME_LEN ? oneLine.slice(0, MAX_NAME_LEN) + '…' : oneLine;
  return `${tag}${clipped}`;
}
```

- [ ] **Step 2: 更新 `buildInteractiveNotifyHtml` 支援警示橫幅**

在 `opts` 接收 `reminderType`（`'twoWeeks'` 或 `'oneMonth'` 或 `null`），產生對應的警告 HTML：

```javascript
let reminderBanner = '';
if (opts.reminderType === 'twoWeeks') {
  reminderBanner = `
    <div style="background:#fff3cd; border-left:4px solid #f57c00; color:#8a6d00; padding:12px 16px; border-radius:4px; margin-bottom:18px; font-size:14px; line-height:1.6;">
      <strong>⚠️【即將逾期提醒】</strong><br>
      此資安預警案件自收到日起已<strong>超過兩星期</strong>尚未回覆處理狀況。<br>
      <span style="color:#b26a00; font-weight:bold;">※ 若再 2 週未回覆處理，資服處將會寄送逾期通知。</span><br>
      請儘速於本信確認處置狀態，點擊下方「未使用」或「已處理」按鈕回覆。
    </div>
  `;
} else if (opts.reminderType === 'oneMonth') {
  reminderBanner = `
    <div style="background:#fce8e6; border-left:4px solid #d93025; color:#a50e0e; padding:12px 16px; border-radius:4px; margin-bottom:18px; font-size:14px; line-height:1.6;">
      <strong>⏰【逾期一個月提醒】</strong><br>
      此資安預警案件自收到日起已<strong>超過一個月</strong>尚未回覆處理狀況，請儘速確認並點擊下方按鈕處置。
    </div>
  `;
}
```
將 `reminderBanner` 置於 HTML body 的 `testBanner` 之後、`h2` 之前。

- [ ] **Step 3: 更新 `deliverInteractiveNotify` 與 `sendInteractiveNotify`**

```javascript
function deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, reminderType = null) {
  const recipientInfo = getPrimaryRecipientInfo(settings);
  const subjectPrefix = reminderType === 'twoWeeks' ? '【案件即將逾期】' : '【請確認】';
  const subject = buildInteractiveSubject(warningName, subjectPrefix);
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
```

- [ ] **Step 4: Commit**

```bash
git add code.js
git commit -m "Add reminder banner and custom subject prefix support for interactive emails"
```

---

### Task 3: 階梯式逾期掃描核心與 API 端點實作 (Backend Scanning Logic)

**Files:**
- Modify: `code.js:855-946`, `code.js:1270-1278`

**Interfaces:**
- Consumes: `SystemLogs` 工作表資料、`settings.autoResendTwoWeeksInteractive`、`settings.autoResendInteractive`
- Produces: `autoResendOverdueInteractiveEmails(settings)`, `checkAndAutoResendTwoWeeksInteractiveEmails()`, `checkAndAutoResendInteractiveEmails()`

- [ ] **Step 1: 重構 `autoResendOverdueInteractiveEmails` 支援 14 天與 30 天階梯掃描**

```javascript
/**
 * 檢查 SystemLogs 記錄，將逾期超過兩週或一個月且尚未處理之項目進行階梯式互動信自動補寄。
 * @param {Object} settings - 系統設定
 * @returns {Object} { twoWeeksCount, oneMonthCount, total } 補寄數量統計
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

    const data = sheet.getRange(2, 1, lastRow - 1, 10).getDisplayValues();
    const TWO_WEEKS_MS = 14 * 24 * 60 * 60 * 1000;
    const ONE_MONTH_MS = 30 * 24 * 60 * 60 * 1000;
    const now = Date.now();

    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const warningName = row[2];
      const matchedAsset = row[3];
      let action = row[4] || '';
      const emailDateStr = row[5];
      const msgId = row[6];
      const operator = row[9];

      // 1. 已由人工處理（有 Operator）或資料不完整則跳過
      if (operator && operator.trim() !== '') continue;
      if (!msgId || !emailDateStr) continue;

      const parsedDate = new Date(String(emailDateStr).trim().replace(' ', 'T'));
      if (isNaN(parsedDate.getTime())) continue;

      const elapsed = now - parsedDate.getTime();
      const actualRow = i + 2;

      // 階段一：超過 14 天兩週補寄檢查
      if (enable2W && elapsed > TWO_WEEKS_MS) {
        const already2W = action.includes('逾期兩週自動補寄') || action.includes('逾期兩週補寄停止');
        if (!already2W) {
          const originalMessage = findMessageById(msgId);
          if (!originalMessage) {
            action = action ? `${action} | 逾期兩週補寄停止(原信已移除)` : '逾期兩週補寄停止(原信已移除)';
            sheet.getRange(actualRow, 5).setValue(action);
            SpreadsheetApp.flush();
          } else {
            try {
              deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, 'twoWeeks');
              action = action ? `${action} | 逾期兩週自動補寄` : '逾期兩週自動補寄';
              sheet.getRange(actualRow, 5).setValue(action);
              SpreadsheetApp.flush();
              result.twoWeeksCount++;
              result.total++;
            } catch (err) {
              console.error(`兩週自動補寄第 ${actualRow} 列失敗: ` + err.message);
            }
          }
        }
      }

      // 階段二：超過 30 天一個月補寄檢查
      if (enable1M && elapsed > ONE_MONTH_MS) {
        const already1M = action.includes('逾期一個月自動補寄') || action.includes('逾期一月補寄停止');
        if (!already1M) {
          const originalMessage = findMessageById(msgId);
          if (!originalMessage) {
            action = action ? `${action} | 逾期一月補寄停止(原信已移除)` : '逾期一月補寄停止(原信已移除)';
            sheet.getRange(actualRow, 5).setValue(action);
            SpreadsheetApp.flush();
          } else {
            try {
              deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, 'oneMonth');
              action = action ? `${action} | 逾期一個月自動補寄` : '逾期一個月自動補寄';
              sheet.getRange(actualRow, 5).setValue(action);
              SpreadsheetApp.flush();
              result.oneMonthCount++;
              result.total++;
            } catch (err) {
              console.error(`一個月自動補寄第 ${actualRow} 列失敗: ` + err.message);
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

    return result;
  } catch (e) {
    console.error("執行逾期互動信自動補寄流程失敗: " + e.message);
    return result;
  }
}
```

- [ ] **Step 2: 實作獨立 API 端點與更新收信掃描調用**

```javascript
/**
 * 獨立手動或由排程觸發器調用的頂層檢查函數（兩週）
 * @returns {string} 檢查執行結果摘要
 */
function checkAndAutoResendTwoWeeksInteractiveEmails() {
  const settings = getSystemSettings();
  if (!settings.autoResendTwoWeeksInteractive) {
    return "已跳過 (逾期兩週自動補寄設定未啟用)";
  }
  const res = autoResendOverdueInteractiveEmails({
    ...settings,
    autoResendInteractive: false // 僅檢查兩週
  });
  return `逾期兩週補寄檢查完成，共發送 ${res.twoWeeksCount} 封互動確認信。`;
}

/**
 * 獨立手動或由排程觸發器調用的頂層檢查函數（一個月）
 * @returns {string} 檢查執行結果摘要
 */
function checkAndAutoResendInteractiveEmails() {
  const settings = getSystemSettings();
  if (!settings.autoResendInteractive) {
    return "已跳過 (逾期一個月自動補寄設定未啟用)";
  }
  const res = autoResendOverdueInteractiveEmails({
    ...settings,
    autoResendTwoWeeksInteractive: false // 僅檢查一個月
  });
  return `逾期一個月補寄檢查完成，共發送 ${res.oneMonthCount} 封互動確認信。`;
}
```

更新 `processIncomingEmails()` (code.js:1271-1278)：
```javascript
  // 執行逾期互動信自動補寄檢查（兩週與一個月）
  let resendSummary = '';
  if (settings.autoResendTwoWeeksInteractive || settings.autoResendInteractive) {
    const res = autoResendOverdueInteractiveEmails(settings);
    const parts = [];
    if (res.twoWeeksCount > 0) parts.push(`${res.twoWeeksCount} 封逾期兩週`);
    if (res.oneMonthCount > 0) parts.push(`${res.oneMonthCount} 封逾期一月`);
    if (parts.length > 0) {
      resendSummary = `，並自動補寄了 ${parts.join('、')} 互動信`;
    }
  }
  
  return `掃描完成，處理了 ${processCount} 封新信件` + resendSummary;
```

- [ ] **Step 3: Commit**

```bash
git add code.js
git commit -m "Implement two-tier overdue scanning and top-level check functions"
```

---

### Task 4: 前端 Dashboard 介面與控制項整合 (Dashboard UI & Client Logic)

**Files:**
- Modify: `Dashboard.html:2120-2150`, `Dashboard.html:3605-3625`, `Dashboard.html:3715-3745`

**Interfaces:**
- Consumes: `google.script.run.updateSystemSetting`, `google.script.run.checkAndAutoResendTwoWeeksInteractiveEmails`
- Produces: UI toggle `#setting-autoResendTwoWeeksInteractive`, button `#btn-resend-2w`, `triggerTwoWeeksAutoResendCheck(btn)`

- [ ] **Step 1: 在設定面板新增「逾期兩週自動補寄」開關與手動檢查按鈕**

在 `Dashboard.html` 的設定抽屜區塊（`autoResendInteractive` 上方或下方）加入：

```html
              <!-- 逾期兩週自動補寄開關 -->
              <div class="setting-item">
                <div class="setting-item-left">
                  <div class="setting-title">⏰ 逾期兩週自動補寄</div>
                  <div class="setting-desc">啟用後，若案件超過 14 天尚未確認處理，系統將自動補寄即將逾期互動確認信</div>
                </div>
                <input type="checkbox" id="setting-autoResendTwoWeeksInteractive" onchange="updateSettingValue('autoResendTwoWeeksInteractive')">
              </div>
```
並在手動觸發按鈕群中新增：
```html
              <button type="button" class="settings-test-btn" onclick="triggerTwoWeeksAutoResendCheck(this)">⏰ 立即檢查並補寄逾期兩週信件</button>
```

- [ ] **Step 2: 前端 JavaScript 同步設定與實作手動觸發處理**

在 `Dashboard.html` 中：
1. `loadSettings` / `initSettings` 中加入：
```javascript
document.getElementById('setting-autoResendTwoWeeksInteractive').checked = Boolean(settings.autoResendTwoWeeksInteractive);
```
2. 實作 `triggerTwoWeeksAutoResendCheck(btn)`：
```javascript
function triggerTwoWeeksAutoResendCheck(btn) {
  const originalText = btn.innerHTML;
  btn.disabled = true;
  btn.innerHTML = '<span class="spinner" style="display:inline-block;width:14px;height:14px;border:2px solid #ccc;border-top-color:#333;border-radius:50%;animation:spin 1s linear infinite;vertical-align:middle;margin-right:6px;"></span>檢查中...';
  
  google.script.run
    .withSuccessHandler(function(result) {
      btn.disabled = false;
      btn.innerHTML = originalText;
      showToast(result || '檢查完成', 'success');
      loadLogs(); // 重新整理表格以取得更新之 Action 狀態
    })
    .withFailureHandler(function(err) {
      btn.disabled = false;
      btn.innerHTML = originalText;
      showToast('檢查失敗: ' + err.message, 'error');
    })
    .checkAndAutoResendTwoWeeksInteractiveEmails();
}
```

- [ ] **Step 3: Commit**

```bash
git add Dashboard.html
git commit -m "Add two-week overdue auto-resend toggle and manual check button in Dashboard"
```

---

### Task 5: 完整端到端驗證與部署記錄 (Verification & Walkthrough)

**Files:**
- Modify: `docs/superpowers/plans/2026-08-14-two-week-overdue-resend.md`

- [ ] **Step 1: 程式碼語法與引數比對檢查**
  - 使用 `grep_search` 確認 `code.js` 與 `Dashboard.html` 中所有函式名稱、設定 key 名稱（`autoResendTwoWeeksInteractive`）無拼字錯誤。
  - 檢查 Sheet 欄位編號與欄位名稱一致性（T 欄 = 第 20 欄）。

- [ ] **Step 2: 建立 Walkthrough 文件**
  - 產出詳細修改摘要、測試結果與 Google Apps Script 部署步驟說明。

- [ ] **Step 3: 最終 Commit**

```bash
git commit --allow-empty -m "Complete implementation plan for two-week overdue resend feature"
```
