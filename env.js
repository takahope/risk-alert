// ==========================================
// 1. 全局設定 (Configuration)
// ==========================================
const CONFIG = {
  // [修改] 支援多個寄件者信箱 (陣列格式)
  SENDER_B_EMAILS: [
    'actix@siu.tw',
    // 可在此新增更多信箱地址
  ],
  
  // [修改] 支援多個標題關鍵字 (陣列格式)
  SUBJECT_KEYWORDS: [
    '【漏洞預警】',
    'DN 與 IP 黑名單',
    // 可在此新增更多標題關鍵字
  ],
  
  PERSON_A_EMAIL: 'eric@du.tw',
  PERSON_B_EMAIL: 'test@example.com', // 互動測試信專用收件人（僅寄給此信箱，不附加 CC）
  SPREADSHEET_ID: '1uRyOZecs0GoQ7QMI', 
  SHEET_NAME: 'Sheet1', // 資產清單
  LOG_SHEET_NAME: 'SystemLogs', // [新增] 用於儲存比對紀錄的工作表名稱
  SETTINGS_SHEET_NAME: 'Settings', // [新增] 設定表
  DATA_COLUMN_INDEX: 0, 
  
  GOOGLE_CHAT_WEBHOOK_URL: 'https://chat.googleapis.coWEfRqtgS9oggV4qis8',

  // ========== 互動信相關設定 ==========
  
  // [新增] Web App 部署網址（互動信按鈕會使用此固定網址）
  // ⚠️ 重新部署後請更新此網址，確保與最新部署的 ID 一致
  // 取得方式：部署 → 管理部署 → 複製「網頁應用程式」網址
  WEB_APP_URL: 'https://script.google.com/a/macros/as.edu.tw/s/AKfycbww0JBQ/exec',
  
  // [新增] 互動信按鈕連結的 HMAC 簽章金鑰
  // ⚠️ 請替換為隨機字串（勿外洩、勿提交真實值到公開儲存庫）
  // 產生方式：在瀏覽器 console 執行以下指令
  // Array.from(crypto.getRandomValues(new Uint8Array(32))).map(b => b.toString(16).padStart(2, '0')).join('')
  ACTION_SECRET: 'REPLACE_WITH_RANDOM_SECRET',
  
  // [修改] 搜尋語法：支援多個寄件者和多個標題關鍵字
  getSearchQuery: function() {
    // 寄件者條件
    const fromClause = this.SENDER_B_EMAILS.length === 1
      ? `from:${this.SENDER_B_EMAILS[0]}`
      : `{${this.SENDER_B_EMAILS.map(e => `from:${e}`).join(' ')}}`;
    
    // 標題關鍵字條件
    const subjectClause = this.SUBJECT_KEYWORDS.length === 1
      ? `subject:"${this.SUBJECT_KEYWORDS[0]}"`
      : `{${this.SUBJECT_KEYWORDS.map(k => `subject:"${k}"`).join(' ')}}`;
    
    return `${fromClause} ${subjectClause} newer_than:30d is:unread`;
  }
};