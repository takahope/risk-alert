# 兩週逾期自動補寄通知信功能設計規格書 (Design Spec)

- **建立日期**: 2026-08-14
- **狀態**: 設計已確認 (Approved)
- **實作目標**: 在現有「一個月自動補寄」機制基礎上，擴充「兩星期（14天）逾期自動補寄通知信」功能，採兩階段階梯式提醒機制，並於兩週通知信中標註警示「若再 2 週未回覆處理，資服處將會寄送逾期通知」。

---

## 1. 需求與目標 (Requirements & Goals)

### 1.1 背景與目的
目前系統具備：
1. 前端儀表板即時標記 14 天逾期未處理案件（紅色高亮與標籤）。
2. 後端定期檢查超過 30 天未處理案件並自動補寄互動確認信。

為了提升同仁處理資安預警的時效性，並在案件達到一個月逾期前建立前置預警催辦機制，需新增「逾期兩週自動補寄」功能。

### 1.2 核心目標 (Goals)
1. **階梯式兩階段自動催辦**：
   - 階段一（> 14 天）：若案件收到超過 14 天且無人處理（無 Operator），自動補寄「兩星期提醒信」，主旨冠上 `【案件即將逾期】`，內文頂部置入醒目警示框（說明再 2 週未回覆將由資服處發送逾期通知）。
   - 階段二（> 30 天）：若案件超過 30 天仍未處理，自動補寄「一個月提醒信」，維持既有一個月催辦機制。
2. **獨立設定與控制**：
   - `Settings` 工作表新增獨立欄位 `T 欄`（`逾期兩週自動補寄 (T2)`）。
   - 儀表板系統設定面板提供獨立的開關與手動立即檢查按鈕。
3. **單次掃描高效能架構**：
   - 後端在收信掃描或排程時，對 `SystemLogs` 進行單次全表遍歷，依據天數門檻與 Action 歷史紀錄分別判定與執行，避免重複讀取試算表。
4. **嚴格防重複發信與原信防禦**：
   - Action 欄位分別以 `逾期兩週自動補寄` 與 `逾期一個月自動補寄` 進行永久記錄。
   - 每次發信後立即呼叫 `SpreadsheetApp.flush()` 確保狀態即時落地。
   - 若 Gmail 原信已被刪除，標記 `逾期兩週補寄停止(原信已移除)` 避免無限重試。

---

## 2. 系統架構與資料流 (Architecture & Data Flow)

```mermaid
flowchart TD
    Start([觸發掃描/排程/手動檢查]) --> ReadSettings[讀取 Settings 工作表]
    ReadSettings --> CheckSheet[讀取 SystemLogs 資料]
    CheckSheet --> Loop[逐列分析紀錄]

    Loop --> CheckOperator{是否有 Operator?<br>或無 MsgID / EmailDate}
    CheckOperator -- 是(已人工決定/無效) --> Next[跳過，檢查下一列]
    
    CheckOperator -- 否(待處理) --> Check14Days{是否滿 14 天?<br>且開關啟用?}
    Check14Days -- 是 --> Check2WAction{Action 是否已包含<br>逾期兩週補寄或停止?}
    Check2WAction -- 否(尚未補寄) --> Send2WEmail[寄送兩週提醒信<br>主旨: 【案件即將逾期】...<br>頂部帶即將逾期警示框]
    Send2WEmail --> Update2WAction[Action 追加: 逾期兩週自動補寄<br>SpreadsheetApp.flush 立即落地]
    Update2WAction --> Check30Days
    Check2WAction -- 是 --> Check30Days
    Check14Days -- 否 --> Next

    Check30Days{是否滿 30 天?<br>且開關啟用?}
    Check30Days -- 是 --> Check1MAction{Action 是否已包含<br>逾期一個月補寄或停止?}
    Check1MAction -- 否(尚未補寄) --> Send1MEmail[寄送一個月提醒信<br>主旨: 【請確認】...<br>頂部帶逾期警示框]
    Send1MEmail --> Update1MAction[Action 追加: 逾期一個月自動補寄<br>SpreadsheetApp.flush 立即落地]
    Update1MAction --> Next
    Check1MAction -- 是 --> Next
    Check30Days -- 否 --> Next

    Next --> HasMore{還有下一列?}
    HasMore -- 是 --> Loop
    HasMore -- 否 --> ChatNotify{有寄信 且<br>啟用 ChatNotify?}
    ChatNotify -- 是 --> SendChat[發送 Google Chat 通知]
    ChatNotify -- 否 --> Done([結束流程])
    SendChat --> Done
```

---

## 3. 詳細模組設計 (Detailed Component Design)

### 3.1 試算表結構定義 (Google Sheets Schema)

#### A. `Settings` 工作表擴充
* **新增欄位 (第 20 欄 / T 欄)**：
  * `T1` 儲存格：`逾期兩週自動補寄 (T2)`
  * `T2` 儲存格：預設值 `否`（有效值為 `是` 或 `否`）

#### B. `SystemLogs` 工作表 Action 欄位狀態字串
| 動作狀態 | Action 欄位寫入字串 | 說明 |
| :--- | :--- | :--- |
| **兩週補寄成功** | `... \| 逾期兩週自動補寄` | 表示已成功寄出逾期 14 天提醒信 |
| **兩週補寄原信遺失** | `... \| 逾期兩週補寄停止(原信已移除)` | Gmail 找不到原信，永久停止重試 |
| **一月補寄成功** | `... \| 逾期一個月自動補寄` | 表示已成功寄出逾期 30 天提醒信 |
| **一月補寄原信遺失** | `... \| 逾期一月補寄停止(原信已移除)` | Gmail 找不到原信，永久停止重試 |

---

### 3.2 後端核心邏輯變更 (`code.js`)

#### A. 系統設定讀取與維護
1. **`ensureSettingsSheetExists()`**：
   - 檢查 `Settings` 表若無 `T1` 欄頭，自動寫入 `逾期兩週自動補寄 (T2)`。
   - 若 `T2` 為空，預設填入 `否`。
2. **`getSystemSettings()`**：
   - 新增回傳屬性：`autoResendTwoWeeksInteractive: sheet.getRange("T2").getDisplayValue() === "是"`。
3. **`updateSystemSetting(key, isEnabled)`**：
   - 支援 `key === 'autoResendTwoWeeksInteractive'` 時寫入 `T2` 儲存格。

#### B. 郵件主旨與 HTML 範本產生器擴充
1. **`buildInteractiveSubject(warningName, prefix)`**：
   ```javascript
   function buildInteractiveSubject(warningName, prefix) {
     const MAX_NAME_LEN = 120;
     const tag = prefix || '【請確認】';
     const oneLine = String(warningName || '').replace(/\s+/g, ' ').trim() || '資安預警';
     const clipped = oneLine.length > MAX_NAME_LEN ? oneLine.slice(0, MAX_NAME_LEN) + '…' : oneLine;
     return `${tag}${clipped}`;
   }
   ```
2. **`buildInteractiveNotifyHtml(opts)`**：
   - 支援傳入 `opts.reminderType`（可為 `'twoWeeks'`、`'oneMonth'`、`null`）。
   - 當 `opts.reminderType === 'twoWeeks'` 時，於信件頂部渲染黃橘色警示框：
     ```html
     <div style="background:#fff3cd; border-left:4px solid #f57c00; color:#8a6d00; padding:12px 16px; border-radius:4px; margin-bottom:18px; font-size:14px; line-height:1.6;">
       <strong>⚠️【即將逾期提醒】</strong><br>
       此資安預警案件自收到日起已<strong>超過兩星期</strong>尚未回覆處理狀況。<br>
       <span style="color:#b26a00; font-weight:bold;">※ 若再 2 週未回覆處理，資服處將會寄送逾期通知。</span><br>
       請儘速於下方確認並點擊「未使用」或「已處理」按鈕回覆。
     </div>
     ```
   - 當 `opts.reminderType === 'oneMonth'` 時，渲染一個月逾期警示框：
     ```html
     <div style="background:#fce8e6; border-left:4px solid #d93025; color:#a50e0e; padding:12px 16px; border-radius:4px; margin-bottom:18px; font-size:14px; line-height:1.6;">
       <strong>⏰【逾期一個月提醒】</strong><br>
       此資安預警案件自收到日起已<strong>超過一個月</strong>尚未回覆處理狀況，請儘速確認並點擊下方按鈕處置。
     </div>
     ```
3. **`deliverInteractiveNotify(warningName, matchedAsset, originalMessage, settings, reminderType)`**：
   - 依據 `reminderType` 決定主旨前綴：
     - `reminderType === 'twoWeeks'` $\rightarrow$ 前綴為 `【案件即將逾期】`。
     - 其它 $\rightarrow$ 預設前綴為 `【請確認】`。
   - 透傳 `reminderType` 至 `buildInteractiveNotifyHtml`。

#### C. 逾期補寄檢查核心 (`autoResendOverdueInteractiveEmails`)
```javascript
function autoResendOverdueInteractiveEmails(settings) {
  if (!settings) return { twoWeeksCount: 0, oneMonthCount: 0, total: 0 };
  
  const enable2W = Boolean(settings.autoResendTwoWeeksInteractive);
  const enable1M = Boolean(settings.autoResendInteractive);
  if (!enable2W && !enable1M) return { twoWeeksCount: 0, oneMonthCount: 0, total: 0 };

  const TWO_WEEKS_MS = 14 * 24 * 60 * 60 * 1000;
  const ONE_MONTH_MS = 30 * 24 * 60 * 60 * 1000;
  const now = Date.now();
  let twoWeeksCount = 0;
  let oneMonthCount = 0;

  // 1. 讀取 SystemLogs
  // 2. 遍歷每筆資料
  //    - 跳過已有人工 Operator 者
  //    - 跳過無 Message ID / 信件時間者
  //    - 計算 diff = now - parsedDate
  //    - 階段一：diff > TWO_WEEKS_MS 且 enable2W 且 Action 未包含 兩週補寄/停止
  //        -> 發送 reminderType = 'twoWeeks' 信件
  //        -> 更新 Action: | 逾期兩週自動補寄 並 flush()
  //    - 階段二：diff > ONE_MONTH_MS 且 enable1M 且 Action 未包含 一月補寄/停止
  //        -> 發送 reminderType = 'oneMonth' 信件
  //        -> 更新 Action: | 逾期一個月自動補寄 並 flush()
  // 3. Google Chat 通知統整回報
}
```

#### D. API 頂層函式與排程支援
- **`checkAndAutoResendTwoWeeksInteractiveEmails()`**：專供前端手動檢查兩週逾期或獨立排程調用。
- **`checkAndAutoResendInteractiveEmails()`**：專供前端手動檢查一個月逾期或獨立排程調用。
- **`processIncomingEmails()`**：在收信掃描結束時，若兩週或一月任一開關啟用，自動調用補寄流程。

---

### 3.3 前端儀表板介面變更 (`Dashboard.html`)

1. **系統設定抽屜 (Settings Panel)**：
   - 新增開關：
     ```html
     <div class="setting-item">
       <label class="setting-switch">
         <input type="checkbox" id="setting-autoResendTwoWeeksInteractive" onchange="updateSettingValue('autoResendTwoWeeksInteractive')">
         <span class="setting-slider"></span>
       </label>
       <div class="setting-info">
         <div class="setting-title">逾期兩週自動補寄</div>
         <div class="setting-desc">啟用後，若案件超過 14 天尚未確認處理，系統將自動補寄互動確認信（附即將逾期警示）</div>
       </div>
     </div>
     ```
   - 新增手動觸發按鈕：
     ```html
     <button type="button" class="settings-test-btn" onclick="triggerTwoWeeksAutoResendCheck(this)">
       ⏰ 立即檢查並補寄逾期兩週信件
     </button>
     ```
2. **JavaScript 事件綁定**：
   - 載入設定時同步 `#setting-autoResendTwoWeeksInteractive` 之核取狀態。
   - 實作 `triggerTwoWeeksAutoResendCheck(btn)` 呼叫後端 `google.script.run.checkAndAutoResendTwoWeeksInteractiveEmails()`。

---

## 4. 異常處理與邊界情況 (Error Handling & Edge Cases)

1. **防重複發送機制**：
   - 嚴格比對 Action 內文字串（`逾期兩週自動補寄`、`逾期一個月自動補寄`），確保每筆紀錄在各階段最多發送一次。
2. **Gmail 原始郵件遺失**：
   - 透過 `findMessageById` 若無法取得郵件，分別標記 `逾期兩週補寄停止(原信已移除)` 或 `逾期一月補寄停止(原信已移除)`，避免無限重複請求 Gmail API。
3. **即時 Flush 落地**：
   - 每寄出一封信立即調用 `SpreadsheetApp.flush()`，防範 GAS 執行逾時導致的重發風險。
4. **既有逾期案件相容性**：
   - 若功能啟用時案件已超過 30 天，單次掃描會依序寄送兩週提醒與一月提醒（或在下次排程觸發），不會造成資料衝突。

---

## 5. 驗證與測試計畫 (Verification & Testing Plan)

### 5.1 手動與邏輯驗證步驟
1. **設定開關驗證**：
   - 在前端儀表板切換「逾期兩週自動補寄」，確認 `Settings` 工作表 `T2` 正確變更為 `是` / `否`。
2. **14天未滿案件測試**：
   - 信件時間在 14 天以內之案件，執行手動補寄檢查，確認不觸發寄信。
3. **14~29天逾期案件測試**：
   - 信件時間在 15 天前且未處理之案件，執行「立即檢查並補寄逾期兩週信件」：
     - 確認收到主旨為 `【案件即將逾期】...` 之互動信。
     - 確認信件頂部帶有醒目橘黃色警示框（「若再 2 週未回覆處理，資服處將會寄送逾期通知」）。
     - 確認信中按鈕「未使用」與「已處理」正常可用。
     - 確認 `SystemLogs` 工作表該筆資料之 Action 欄位追加 `| 逾期兩週自動補寄`。
     - 再次執行手動檢查，確認不會重複寄信。
4. **30天以上逾期案件階梯測試**：
   - 承上案件，若信件時間超過 30 天，執行補寄檢查：
     - 確認收到一個月催辦信。
     - 確認 `SystemLogs` 之 Action 欄位包含 `| 逾期兩週自動補寄 | 逾期一個月自動補寄`。
5. **已人工處理案件測試**：
   - Operator 有值之案件，確認完全跳過不補寄。
