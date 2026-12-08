/**
 * confirmReply.gs — 確認信：寄給正取 → 老師直接回覆 → 自動發放授權並寄開通說明
 *
 * 流程：
 *   1. 選單「確認信 → 寄送確認信給正取」：每個有正取 (尚未發放) 的 Google 帳號寄一封確認信，
 *      主旨帶 6 碼確認碼，回覆期限為寄出日起 3 天 (當天 23:59)。紀錄寫在「確認追蹤」分頁。
 *   2. 每 10 分鐘的觸發器 (以管理者帳號執行) 在 Gmail 搜尋帶確認碼的回覆：
 *      - 登記的帳號 (或其學校帳號) 回覆、內容空白或沒有更改／疑問的字眼 → 勾選核准並發放，寄出開通說明。
 *      - 內容提到更改、取消、疑問，或寄件者不是登記的帳號 → 標「授權確認/待人工處理」並加星號，不發放。
 *      - 自動回覆 (休假通知) 不處理；退信標為待人工處理。
 *   3. 選單「逾期未確認：取消並遞補備取」：期限已過仍未回覆的正取改為取消，備取依序遞補，可接著寄確認信給遞補的人。
 */

const CONFIRM_SHEET_NAME = '確認追蹤';
const CONFIRM_HEADERS = ['寄出時間', '姓名', 'Google 帳號', '學校帳號', '確認碼', '軟體', '回覆期限', '狀態', '回覆時間', '回覆內容', '備註'];
const CF = { SENT: 1, NAME: 2, EMAIL: 3, WORKSPACE: 4, CODE: 5, SOFTWARE: 6, DEADLINE: 7, STATE: 8, REPLIED: 9, REPLY: 10, NOTE: 11 };
const CONFIRM_STATE = { WAITING: '待回覆', DONE: '已確認', MANUAL: '待人工處理', EXPIRED: '逾期取消' };
const CONFIRM_DAYS = 3;
const CONFIRM_SUBJECT = '【請回覆確認】立人國小教學軟體授權';
const CONFIRM_CODE_RE = /確認碼[\s:：]*([A-Z0-9]{6})/;
const CONFIRM_CODE_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
const CONFIRM_LABEL = { PARENT: '授權確認', DONE: '授權確認/已處理', MANUAL: '授權確認/待人工處理' };
const CONFIRM_HANDLER = 'checkConfirmReplies';
const CONFIRM_TRIGGER_MINUTES = 10;
const PROP_CONFIRM_SEEN = 'CONFIRM_SEEN_IDS';
const CONFIRM_SOFTWARE_SEP = '、';

const TAIPEI_OFFSET_MS = 8 * 3600000; // 台灣沒有日光節約時間
const DAY_MS = 86400000;

// 回覆內容出現這些字就交給管理者 (「沒問題」「沒錯」等先拿掉，以免誤判)
const REPLY_OK_PHRASES = /沒有?問題|没有?问题|無誤|沒錯|没错|不錯|不会错|不會錯/g;
const REPLY_NEEDS_REVIEW = /改|換|更正|錯|不要|不需|不用了|不用申請|取消|放棄|問題|请问|請問|疑問|[?？]|不對|不正確|退出|wrong|change|cancel/i;
// 回覆裡引用原信的開頭 (各家郵件軟體的寫法)
const REPLY_QUOTE_MARKERS = [
  /^>/m,
  /^.*\bwrote:\s*$/im,
  /^.*寫道[:：]?\s*$/m,
  /^-{2,}\s*(Original Message|Forwarded message|原始郵件|原始訊息|轉寄的郵件)/im,
  /^\s*(From|寄件者|寄件人|發件人)\s*[:：]/im,
  /^_{5,}/m,
  /^-- ?$/m,
  /親愛的.*老師，您好/
];
const REPLY_SIGNOFF = /^(sent from|從我的|寄自我的|透過.*傳送|get outlook|取得 outlook|使用.*傳送)/i;

// =====================================================================
// 選單動作
// =====================================================================

function menuSendConfirmations() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let input;
  try {
    const ui = SpreadsheetApp.getUi();
    const answer = ui.prompt('寄送確認信',
      '要寄給哪些 Google 帳號？（多個以逗號、空白或換行分隔）\n留空＝所有尚未寄過確認信的正取。', ui.ButtonSet.OK_CANCEL);
    if (answer.getSelectedButton() !== ui.Button.OK) return;
    input = answer.getResponseText();
  } catch (error) {
    Logger.log('此功能需要從試算表選單「授權管理」執行。');
    return;
  }
  const emails = String(input || '').split(/[\s,，;；]+/).filter(function (text) { return text; });
  const state = recalcAll_(ss);
  const plan = planConfirmations_(state.rows, readConfirms_(getConfirmSheet_(ss)), state.softwareList, emails);
  sendConfirmationsWithPreview_(ss, plan, '');
}

function menuCheckConfirmReplies() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let result;
  try {
    result = processConfirmReplies_(SpreadsheetApp.getActiveSpreadsheet(), new Date());
  } finally {
    lock.releaseLock();
  }
  notify_(result.text);
}

function menuManualConfirm() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let input;
  try {
    const ui = SpreadsheetApp.getUi();
    const answer = ui.prompt('手動確認並發放',
      '輸入已確認的 Google 帳號（多個以逗號、空白或換行分隔）。\n只處理「確認追蹤」狀態為「' + CONFIRM_STATE.WAITING + '」或「' +
      CONFIRM_STATE.MANUAL + '」的確認信。', ui.ButtonSet.OK_CANCEL);
    if (answer.getSelectedButton() !== ui.Button.OK) return;
    input = answer.getResponseText();
  } catch (error) {
    Logger.log('此功能需要從試算表選單「授權管理」執行。');
    return;
  }
  const wanted = String(input || '').split(/[\s,，;；]+/).filter(function (text) { return text; }).map(normalize_);
  const sheet = getConfirmSheet_(ss);
  const targets = readConfirms_(sheet).filter(function (c) {
    if (c.state !== CONFIRM_STATE.WAITING && c.state !== CONFIRM_STATE.MANUAL) return false;
    return wanted.indexOf(normalize_(c.email)) >= 0 || (c.workspace && wanted.indexOf(normalize_(c.workspace)) >= 0);
  });
  if (targets.length === 0) {
    notify_('「' + CONFIRM_SHEET_NAME + '」沒有這些帳號待處理的確認信。\n尚未寄確認信的正取可直接勾選「核准」後用「發放已核准授權」。');
    return;
  }
  const lines = targets.map(function (c) { return '・' + c.name + '（' + c.email + '）：' + c.software.join(CONFIRM_SOFTWARE_SEP); });
  if (!confirm_('手動確認並發放', '將視為已確認，發放並寄出開通說明：\n' + lines.join('\n') + '\n\n要繼續嗎？')) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let text;
  try {
    const now = new Date();
    targets.forEach(function (c) {
      c.replied = now;
      c.reply = '（管理者手動確認）';
    });
    const issued = issueForConfirms_(ss, targets);
    writeConfirmUpdates_(sheet, targets);
    recalcAll_(ss);
    text = issued.text;
  } finally {
    lock.releaseLock();
  }
  notify_(text);
}

function menuExpireUnconfirmed() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getConfirmSheet_(ss);
  const now = new Date();
  const confirms = readConfirms_(sheet);
  const expired = expiredConfirms_(confirms, now);
  const waiting = confirms.filter(function (c) { return c.state === CONFIRM_STATE.WAITING; }).length - expired.length;
  const manual = confirms.filter(function (c) { return c.state === CONFIRM_STATE.MANUAL; });
  const manualText = manual.length
    ? '\n\n「' + CONFIRM_STATE.MANUAL + '」' + manual.length + ' 筆不會取消（已回覆，請人工處理）：' +
      manual.map(function (c) { return c.name; }).join('、')
    : '';
  if (expired.length === 0) {
    notify_('沒有已過期限仍未回覆的確認信。' + (waiting > 0 ? '\n尚在期限內待回覆：' + waiting + ' 筆。' : '') + manualText);
    return;
  }
  const lines = expired.map(function (c) {
    return '・' + c.name + '（' + c.email + '，期限 ' + deadlineText_(c.deadline) + '）：' + c.software.join(CONFIRM_SOFTWARE_SEP);
  });
  if (!confirm_('逾期未確認：取消並遞補', '下列 ' + expired.length + ' 個帳號超過回覆期限仍未回覆，將把這些正取改為「' + STATUS.CANCEL +
    '」，再依登記先後遞補備取：\n' + lines.join('\n') + manualText + '\n\n要繼續嗎？')) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let result;
  try {
    result = expireConfirms_(ss, expired, now);
  } finally {
    lock.releaseLock();
  }
  const promotedLines = result.promoted.map(function (row) { return '・' + row.name + '（' + row.email + '）：' + row.software; });
  let text = '已取消 ' + result.canceled + ' 筆逾期未確認的正取。' +
    (promotedLines.length ? '\n\n遞補為正取 ' + promotedLines.length + ' 筆：\n' + promotedLines.join('\n') : '\n\n沒有備取可遞補。');
  if (result.promoted.length === 0) {
    notify_(text);
    return;
  }
  const emails = result.promoted.map(function (row) { return row.email; });
  const plan = planConfirmations_(result.rows, readConfirms_(sheet), getSoftwareList_(ss), emails);
  sendConfirmationsWithPreview_(ss, plan, text + '\n\n');
}

function menuStartConfirmTrigger() {
  const created = ensureConfirmTrigger_();
  notify_(created ? '已開啟自動檢查：每 ' + CONFIRM_TRIGGER_MINUTES + ' 分鐘檢查一次確認信的回覆。'
    : '自動檢查已經開啟（每 ' + CONFIRM_TRIGGER_MINUTES + ' 分鐘）。');
}

function menuStopConfirmTrigger() {
  const removed = removeConfirmTriggers_();
  notify_(removed ? '已停止自動檢查確認信回覆。' : '自動檢查原本就沒有開啟。');
}

/** 時間觸發器：檢查確認信回覆並自動發放。沒有 UI，結果寫在執行紀錄與「確認追蹤」分頁。 */
function checkConfirmReplies() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) {
    Logger.log('其他作業進行中，下次再檢查。');
    return;
  }
  try {
    const result = processConfirmReplies_(SpreadsheetApp.getActiveSpreadsheet(), new Date());
    Logger.log(result.text);
  } finally {
    lock.releaseLock();
  }
}

// =====================================================================
// 寄出確認信
// =====================================================================

/**
 * 決定要寄確認信的帳號 (純邏輯)。
 * 對象：狀態為正取 (尚未發放) 的軟體登記，平板借用除外；已有「待回覆」或「待人工處理」確認信涵蓋的軟體不重複寄。
 * @param {string[]} filterEmails 只寄這些帳號；空陣列＝全部
 * @returns {{send: {email, name, workspace, software: string[]}[], missing: string[]}}
 */
function planConfirmations_(rows, confirms, softwareList, filterEmails) {
  const order = {};
  softwareList.forEach(function (sw, i) { order[sw.name] = i; });
  const covered = {};
  confirms.forEach(function (c) {
    if (c.state !== CONFIRM_STATE.WAITING && c.state !== CONFIRM_STATE.MANUAL) return;
    c.software.forEach(function (name) { covered[normalize_(c.email) + '|' + name] = true; });
  });
  const wanted = (filterEmails || []).map(normalize_);
  const byEmail = {};
  const keys = [];
  rows.forEach(function (row) {
    if (row.status !== STATUS.OK || row.software === TABLET_ITEM || !isEmail_(row.email)) return;
    const key = normalize_(row.email);
    if (wanted.length && wanted.indexOf(key) < 0) return;
    if (covered[key + '|' + row.software]) return;
    if (!byEmail[key]) {
      byEmail[key] = { email: row.email, name: row.name, workspace: '', software: [] };
      keys.push(key);
    }
    const item = byEmail[key];
    if (!item.workspace && isEmail_(row.workspace)) item.workspace = row.workspace;
    if (item.software.indexOf(row.software) < 0) item.software.push(row.software);
  });
  const send = keys.map(function (key) {
    const item = byEmail[key];
    item.software.sort(function (a, b) { return (order[a] === undefined ? 99 : order[a]) - (order[b] === undefined ? 99 : order[b]); });
    return item;
  });
  const missing = [];
  wanted.forEach(function (email, i) {
    if (!byEmail[email] && missing.indexOf(filterEmails[i]) < 0) missing.push(filterEmails[i]);
  });
  return { send: send, missing: missing };
}

/** 顯示名單、檢查寄信額度、確認後寄出。prefix：前一個動作的結果 (遞補時)。 */
function sendConfirmationsWithPreview_(ss, plan, prefix) {
  const missingText = plan.missing.length
    ? '\n\n沒有待確認的正取 (或已寄過確認信)，不寄：' + plan.missing.join('、') : '';
  if (plan.send.length === 0) {
    notify_(prefix + '沒有需要寄確認信的正取。' + missingText);
    return;
  }
  const deadline = confirmDeadline_(new Date());
  const lines = plan.send.map(function (item) {
    const cc = ccFor_(item.email, item.workspace);
    return '・' + item.name + '（' + item.email + (cc ? '，副本 ' + cc : '') + '）：' + item.software.join(CONFIRM_SOFTWARE_SEP);
  });
  const addresses = plan.send.reduce(function (sum, item) { return sum + 1 + (ccFor_(item.email, item.workspace) ? 1 : 0); }, 0);
  const quota = MailApp.getRemainingDailyQuota();
  if (addresses > quota) {
    notify_(prefix + '今日剩餘寄信額度為 ' + quota + ' 個收件人，不足以寄出確認信（共 ' + addresses + ' 個收件人）。請明天再寄。');
    return;
  }
  if (!confirm_('寄送確認信', prefix + '將寄出 ' + plan.send.length + ' 封確認信（回覆期限 ' + deadlineText_(deadline) + '）：\n' +
    lines.join('\n') + missingText + '\n\n老師直接按「回覆」送出即確認，系統會自動發放並寄出開通說明。要寄出嗎？')) {
    if (prefix) notify_(prefix + '未寄確認信，之後可用「寄送確認信給正取」寄出。');
    return;
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let result;
  try {
    result = sendConfirmations_(ss, plan.send, new Date());
  } finally {
    lock.releaseLock();
  }
  let triggerText = '';
  try {
    if (ensureConfirmTrigger_()) triggerText = '\n已開啟自動檢查回覆（每 ' + CONFIRM_TRIGGER_MINUTES + ' 分鐘）。';
  } catch (error) {
    triggerText = '\n【注意】無法開啟自動檢查回覆：' + error + '。請用選單「開啟自動檢查回覆」或「立即檢查確認回覆」。';
  }
  notify_('已寄出 ' + result.sent.length + ' 封確認信' + (result.sent.length ? '：' + result.sent.join('、') : '') + '。' +
    (result.failed.length ? '\n寄送失敗：' + result.failed.join('、') : '') + triggerText);
}

/** 寄出確認信並寫入「確認追蹤」。 */
function sendConfirmations_(ss, items, now) {
  const sheet = getConfirmSheet_(ss);
  const existing = readConfirms_(sheet).map(function (c) { return c.code; });
  const deadline = confirmDeadline_(now);
  const sent = [];
  const failed = [];
  items.forEach(function (item) {
    const code = newConfirmCode_(existing);
    existing.push(code);
    try {
      MailApp.sendEmail(withCc_({
        to: item.email,
        subject: CONFIRM_SUBJECT + '（確認碼 ' + code + '）',
        htmlBody: buildConfirmHtml_(item, code, deadline)
      }, item.email, item.workspace));
    } catch (error) {
      failed.push(item.name + '（' + error + '）');
      return;
    }
    const row = sheet.getLastRow() + 1;
    sheet.getRange(row, 1, 1, CONFIRM_HEADERS.length).setValues([[now, item.name, item.email, item.workspace || '', code,
      item.software.join(CONFIRM_SOFTWARE_SEP), deadline, CONFIRM_STATE.WAITING, '', '', '']]);
    sheet.getRange(row, CF.SENT).setNumberFormat('yyyy/MM/dd HH:mm');
    sheet.getRange(row, CF.DEADLINE).setNumberFormat('yyyy/MM/dd HH:mm');
    sent.push(item.name);
  });
  return { sent: sent, failed: failed };
}

function buildConfirmHtml_(item, code, deadline) {
  const list = item.software.map(function (name) {
    const ws = name === WORKSPACE_ACCOUNT_SOFTWARE && isEmail_(item.workspace) ? '（開通於學校帳號 ' + escapeHtml_(item.workspace) + '）' : '';
    return '<li>' + escapeHtml_(name) + ws + '</li>';
  }).join('');
  return '<p>親愛的 ' + escapeHtml_(item.name) + ' 老師，您好：</p>' +
    '<p>教學軟體授權登記已截止。您以 Google 帳號 <b>' + escapeHtml_(item.email) + '</b> 登記的下列軟體已列為正取：</p>' +
    '<ul>' + list + '</ul>' +
    '<p>請在 <b>' + escapeHtml_(deadlineText_(deadline)) + '</b> 前，<b>直接按「回覆」送出本信</b>即完成確認，<b>不用輸入任何文字</b>。' +
    '確認後系統會自動寄出各軟體的開通方式（HiTeach 為授權序號）。</p>' +
    '<p>帳號有誤，或不需要其中某項軟體，請在回覆中寫明，資訊組會另行處理。</p>' +
    '<p>逾期未回覆將取消登記，名額由備取依序遞補。</p>' +
    '<br><p>' + SCHOOL_SIGNATURE + '</p>' +
    '<p style="color: grey; font-size: 12px;">確認碼：' + escapeHtml_(code) + '（請勿修改信件主旨）</p>';
}

/** 回覆期限：寄出當天 (台灣時間) 起算第 3 天的 23:59:59。 */
function confirmDeadline_(sent) {
  const localMidnight = Math.floor((sent.getTime() + TAIPEI_OFFSET_MS) / DAY_MS) * DAY_MS - TAIPEI_OFFSET_MS;
  return new Date(localMidnight + (CONFIRM_DAYS + 1) * DAY_MS - 1000);
}

function deadlineText_(deadline) {
  const d = deadline instanceof Date ? deadline : new Date(deadline);
  if (isNaN(d.getTime())) return String(deadline || '');
  const local = new Date(d.getTime() + TAIPEI_OFFSET_MS);
  const week = '日一二三四五六'.charAt(local.getUTCDay());
  return (local.getUTCMonth() + 1) + '/' + local.getUTCDate() + '（' + week + '）' +
    ('0' + local.getUTCHours()).slice(-2) + ':' + ('0' + local.getUTCMinutes()).slice(-2);
}

function newConfirmCode_(existing) {
  for (let attempt = 0; attempt < 100; attempt++) {
    let code = '';
    for (let i = 0; i < 6; i++) code += CONFIRM_CODE_CHARS.charAt(Math.floor(Math.random() * CONFIRM_CODE_CHARS.length));
    if (existing.indexOf(code) < 0) return code;
  }
  throw new Error('無法產生不重複的確認碼');
}

// =====================================================================
// 檢查回覆
// =====================================================================

/**
 * 在 Gmail 找出確認信的回覆並處理。
 * @returns {{text: string, confirmed: number, manual: number}}
 */
function processConfirmReplies_(ss, now) {
  const sheet = getConfirmSheet_(ss);
  const confirms = readConfirms_(sheet);
  const open = confirms.filter(function (c) { return c.state === CONFIRM_STATE.WAITING; });
  if (open.length === 0) return { text: '沒有待回覆的確認信。', confirmed: 0, manual: 0 };

  const oldest = Math.min.apply(null, open.map(function (c) { return timeValue_(c.sent) || now.getTime(); }));
  const days = Math.min(60, Math.max(1, Math.ceil((now.getTime() - oldest) / DAY_MS) + 1));
  const messages = searchReplyMessages_(open.map(function (c) { return c.code; }), days);
  const seen = loadSeenIds_();
  const admins = [normalize_(ADMIN_EMAIL)];

  const changed = [];
  const toIssue = [];
  const labels = [];
  let manual = 0;
  messages.sort(function (a, b) { return a.date - b.date; });
  messages.forEach(function (msg) {
    if (seen[msg.id]) return;
    const decision = classifyReply_(msg, confirms, admins);
    if (decision.action === 'self') return;
    seen[msg.id] = true;
    const c = decision.confirm;
    if (decision.action === 'confirm') {
      c.state = CONFIRM_STATE.DONE;
      c.replied = msg.date;
      c.reply = decision.text || '（空白回覆）';
      toIssue.push(c);
      changed.push(c);
      labels.push({ msg: msg, label: CONFIRM_LABEL.DONE });
    } else if (decision.action === 'manual') {
      if (c && c.state === CONFIRM_STATE.WAITING) {
        c.state = CONFIRM_STATE.MANUAL;
        c.replied = msg.date;
        c.reply = decision.text || '';
        c.note = appendNote_(c.note, decision.reason);
        if (changed.indexOf(c) < 0) changed.push(c);
      }
      manual++;
      labels.push({ msg: msg, label: CONFIRM_LABEL.MANUAL, star: true });
    } else if (decision.action === 'duplicate') {
      labels.push({ msg: msg, label: CONFIRM_LABEL.DONE });
    }
  });

  let issueText = '';
  if (toIssue.length > 0) {
    issueText = issueForConfirms_(ss, toIssue).text;
  }
  writeConfirmUpdates_(sheet, changed);
  if (toIssue.length > 0) recalcAll_(ss);
  saveSeenIds_(seen);
  labels.forEach(function (item) { labelMessage_(item.msg, item.label, item.star); });

  const lines = ['檢查確認信回覆：已確認 ' + toIssue.length + ' 位，待人工處理 ' + manual + ' 封，仍待回覆 ' +
    confirms.filter(function (c) { return c.state === CONFIRM_STATE.WAITING; }).length + ' 位。'];
  if (manual > 0) lines.push('待人工處理的回覆已在 Gmail 加上「' + CONFIRM_LABEL.MANUAL + '」標籤與星號。');
  if (issueText) lines.push('', issueText);
  return { text: lines.join('\n'), confirmed: toIssue.length, manual: manual };
}

/**
 * 判斷一封郵件 (純邏輯)。
 * msg: {from, subject, body, date, autoSubmitted}
 * @returns {{action: 'self'|'ignore'|'confirm'|'manual'|'duplicate', confirm?: Object, reason?: string, text?: string}}
 */
function classifyReply_(msg, confirms, adminEmails) {
  const sender = emailOf_(msg.from);
  if (adminEmails.indexOf(sender) >= 0) return { action: 'self' };
  const codeMatch = CONFIRM_CODE_RE.exec(String(msg.subject || '')) || CONFIRM_CODE_RE.exec(String(msg.body || ''));
  const c = codeMatch ? confirms.filter(function (x) { return x.code === codeMatch[1]; })[0] : null;
  if (!c) return { action: 'ignore', reason: '沒有對應的確認碼' };
  if (/mailer-daemon|postmaster/i.test(sender)) {
    return { action: 'manual', confirm: c, reason: '退信，帳號可能有誤', text: '' };
  }
  if (isAutoReply_(msg)) return { action: 'ignore', confirm: c, reason: '自動回覆' };
  if (timeValue_(msg.date) && timeValue_(c.sent) && timeValue_(msg.date) < timeValue_(c.sent)) {
    return { action: 'ignore', confirm: c, reason: '早於確認信' };
  }
  const text = ownReplyText_(msg.body);
  const allowed = [normalize_(c.email)];
  if (isEmail_(c.workspace)) allowed.push(normalize_(c.workspace));
  if (allowed.indexOf(sender) < 0) {
    return { action: 'manual', confirm: c, reason: '寄件者 ' + sender + ' 不是登記的帳號', text: text };
  }
  if (c.state === CONFIRM_STATE.DONE) return { action: 'duplicate', confirm: c };
  if (c.state !== CONFIRM_STATE.WAITING) {
    return { action: 'manual', confirm: c, reason: c.state === CONFIRM_STATE.EXPIRED ? '逾期後才回覆' : '先前的回覆待人工處理', text: text };
  }
  if (REPLY_NEEDS_REVIEW.test(text.replace(REPLY_OK_PHRASES, ''))) {
    return { action: 'manual', confirm: c, reason: '回覆內容需人工確認', text: text };
  }
  return { action: 'confirm', confirm: c, text: text };
}

/** 回覆者自己寫的文字：去掉引用的原信、簽名與「從我的 iPhone 傳送」之類的字。 */
function ownReplyText_(body) {
  let text = String(body || '').replace(/\r/g, '');
  let cut = text.length;
  REPLY_QUOTE_MARKERS.forEach(function (re) {
    const m = re.exec(text);
    if (m && m.index < cut) cut = m.index;
  });
  return text.slice(0, cut).split('\n')
    .map(function (line) { return line.trim(); })
    .filter(function (line) { return line && !REPLY_SIGNOFF.test(line) && !/寫道|wrote:?$/i.test(line); })
    .join(' ')
    .slice(0, 200);
}

function isAutoReply_(msg) {
  const header = String(msg.autoSubmitted || '').trim().toLowerCase();
  if (header && header !== 'no') return true;
  return /^\s*(自動回覆|自動回復|自动回复|automatic reply|auto[- ]?reply|out of office|不在辦公室)/i.test(String(msg.subject || ''));
}

function emailOf_(from) {
  const text = String(from || '');
  const m = /<([^>]+)>/.exec(text);
  return normalize_(m ? m[1] : text);
}

/** 已確認的確認信：勾選核准並只發放這些軟體，寫回每筆確認信的結果。 */
function issueForConfirms_(ss, list) {
  const regSheet = getRegSheet_(ss);
  const rows = readRegistrations_(regSheet);
  const wanted = {};
  const notes = list.map(function () { return []; });
  list.forEach(function (c, i) {
    c.software.forEach(function (name) {
      const matches = rows.filter(function (row) {
        return normalize_(row.email) === normalize_(c.email) && row.software === name;
      });
      const okRow = matches.filter(function (row) { return row.status === STATUS.OK; })[0];
      if (!okRow) {
        const issued = matches.some(function (row) { return row.status === STATUS.ISSUED; });
        if (!issued) notes[i].push(name + '：目前不是正取，未發放');
        return;
      }
      if (!okRow.approved) {
        regSheet.getRange(okRow.rowIndex, COL.APPROVED).setValue(true);
        okRow.approved = true;
      }
      wanted[issueKey_(okRow)] = i;
    });
  });

  const plan = planIssue_(rows, getSoftwareList_(ss), readSerials_(ss.getSheetByName(LICENSE_SHEET_NAME)));
  plan.issue = plan.issue.filter(function (item) { return wanted[issueKey_(item.row)] !== undefined; });
  plan.skipped = plan.skipped.filter(function (item) { return wanted[issueKey_(item.row)] !== undefined; });
  plan.skipped.forEach(function (item) {
    notes[wanted[issueKey_(item.row)]].push(item.row.software + '：' + item.reason);
  });

  const result = plan.issue.length > 0 ? executeIssue_(ss, plan) : { text: '', failedEmails: [] };
  list.forEach(function (c, i) {
    const issuedNames = plan.issue.filter(function (item) { return wanted[issueKey_(item.row)] === i; })
      .map(function (item) { return item.row.software; });
    if (issuedNames.length) c.note = appendNote_(c.note, '已發放：' + issuedNames.join(CONFIRM_SOFTWARE_SEP));
    if (result.failedEmails.indexOf(normalize_(c.email)) >= 0) notes[i].push('開通說明信寄送失敗，請人工通知');
    if (notes[i].length) {
      c.state = CONFIRM_STATE.MANUAL;
      c.note = appendNote_(c.note, '未完成：' + notes[i].join('；'));
    } else {
      c.state = CONFIRM_STATE.DONE;
    }
  });
  const problems = list.filter(function (c) { return c.state === CONFIRM_STATE.MANUAL; });
  const text = (result.text || '沒有可發放的授權。') +
    (problems.length ? '\n\n需人工處理：\n' + problems.map(function (c) { return '・' + c.name + '：' + c.note; }).join('\n') : '');
  return { text: text };
}

// =====================================================================
// 逾期
// =====================================================================

/** 已過回覆期限仍是「待回覆」的確認信 (純邏輯)。 */
function expiredConfirms_(confirms, now) {
  return confirms.filter(function (c) {
    const deadline = timeValue_(c.deadline);
    return c.state === CONFIRM_STATE.WAITING && deadline > 0 && deadline < now.getTime();
  });
}

/** 把逾期確認信涵蓋的正取改為取消，重新排序遞補。回傳取消筆數與遞補為正取的登記。 */
function expireConfirms_(ss, expired, now) {
  const regSheet = getRegSheet_(ss);
  const rows = readRegistrations_(regSheet);
  const waitingBefore = {};
  rows.forEach(function (row) { if (row.status === STATUS.WAIT) waitingBefore[row.rowIndex] = true; });
  let canceled = 0;
  expired.forEach(function (c) {
    const note = '逾期未回覆確認信（期限 ' + deadlineText_(c.deadline) + '）';
    rows.forEach(function (row) {
      if (normalize_(row.email) !== normalize_(c.email) || c.software.indexOf(row.software) < 0 || row.status !== STATUS.OK) return;
      regSheet.getRange(row.rowIndex, COL.STATUS, 1, 2).setValues([[STATUS.CANCEL, '']]);
      regSheet.getRange(row.rowIndex, COL.NOTE).setValue(appendNote_(row.note, note));
      canceled++;
    });
    c.state = CONFIRM_STATE.EXPIRED;
    c.note = appendNote_(c.note, '已取消（' + Utilities.formatDate(now, 'Asia/Taipei', 'MM/dd HH:mm') + '）');
  });
  writeConfirmUpdates_(getConfirmSheet_(ss), expired);
  const state = recalcAll_(ss);
  const promoted = state.rows.filter(function (row) { return waitingBefore[row.rowIndex] && row.status === STATUS.OK; });
  return { canceled: canceled, promoted: promoted, rows: state.rows };
}

// =====================================================================
// 試算表與 Gmail
// =====================================================================

function getConfirmSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIRM_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIRM_SHEET_NAME);
    sheet.getRange(1, 1, 1, CONFIRM_HEADERS.length).setValues([CONFIRM_HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readConfirms_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, CONFIRM_HEADERS.length).getValues().map(function (v, i) {
    return {
      rowIndex: i + 2,
      sent: v[CF.SENT - 1],
      name: String(v[CF.NAME - 1]).trim(),
      email: String(v[CF.EMAIL - 1]).trim(),
      workspace: String(v[CF.WORKSPACE - 1]).trim(),
      code: String(v[CF.CODE - 1]).trim().toUpperCase(),
      software: String(v[CF.SOFTWARE - 1]).split(/[、,，]/).map(function (x) { return x.trim(); }).filter(function (x) { return x; }),
      deadline: v[CF.DEADLINE - 1],
      state: String(v[CF.STATE - 1]).trim(),
      replied: v[CF.REPLIED - 1],
      reply: String(v[CF.REPLY - 1]),
      note: String(v[CF.NOTE - 1]).trim()
    };
  }).filter(function (c) { return c.code; });
}

function writeConfirmUpdates_(sheet, list) {
  list.forEach(function (c) {
    sheet.getRange(c.rowIndex, CF.STATE, 1, 4).setValues([[c.state, c.replied || '', c.reply || '', c.note || '']]);
    if (c.replied) sheet.getRange(c.rowIndex, CF.REPLIED).setNumberFormat('yyyy/MM/dd HH:mm');
  });
}

/** 用確認碼搜尋 Gmail (信件主旨與引用的原信都有確認碼)。 */
function searchReplyMessages_(codes, days) {
  const out = [];
  const seenThreads = {};
  for (let i = 0; i < codes.length; i += 15) {
    const query = 'newer_than:' + days + 'd -in:trash -in:spam {' + codes.slice(i, i + 15).join(' ') + '}';
    GmailApp.search(query, 0, 200).forEach(function (thread) {
      const id = thread.getId();
      if (seenThreads[id]) return;
      seenThreads[id] = true;
      thread.getMessages().forEach(function (m) {
        let auto = '';
        try { auto = m.getHeader('Auto-Submitted'); } catch (error) { auto = ''; }
        out.push({ id: m.getId(), message: m, thread: thread, from: m.getFrom(), subject: m.getSubject(),
          date: m.getDate(), body: m.getPlainBody(), autoSubmitted: auto });
      });
    });
  }
  return out;
}

function labelMessage_(msg, name, star) {
  try {
    if (!GmailApp.getUserLabelByName(CONFIRM_LABEL.PARENT)) GmailApp.createLabel(CONFIRM_LABEL.PARENT);
    const label = GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name);
    msg.thread.addLabel(label);
    if (star) msg.message.star();
  } catch (error) {
    Logger.log('Gmail 標籤設定失敗：' + error);
  }
}

function loadSeenIds_() {
  const seen = {};
  const text = PropertiesService.getScriptProperties().getProperty(PROP_CONFIRM_SEEN);
  if (text) {
    try {
      JSON.parse(text).forEach(function (id) { seen[id] = true; });
    } catch (error) {
      Logger.log('已處理郵件清單讀取失敗：' + error);
    }
  }
  return seen;
}

function saveSeenIds_(seen) {
  // Script Properties 每個值最多 9 KB；只是避免重複判斷 (已處理的確認碼不會再被搜尋)，留最近 300 筆即可
  const ids = Object.keys(seen).slice(-300);
  PropertiesService.getScriptProperties().setProperty(PROP_CONFIRM_SEEN, JSON.stringify(ids));
}

/** 建立每 10 分鐘的檢查觸發器；已存在回傳 false。 */
function ensureConfirmTrigger_() {
  const exists = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === CONFIRM_HANDLER; });
  if (exists) return false;
  ScriptApp.newTrigger(CONFIRM_HANDLER).timeBased().everyMinutes(CONFIRM_TRIGGER_MINUTES).create();
  return true;
}

function removeConfirmTriggers_() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === CONFIRM_HANDLER) {
      ScriptApp.deleteTrigger(t);
      removed++;
    }
  });
  return removed;
}
