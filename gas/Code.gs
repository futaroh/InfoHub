// ============================================================
// InfoHub — GAS Web App（マルチテナント版）
//
// ★ デプロイ設定（重要）:
//   実行ユーザー         : ウェブアプリにアクセスしているユーザー
//   アクセスできるユーザー: 全員（または組織内）
//
//   → お客様が自分のスプレッドシートに自分の権限でアクセスするため
//      「自分のスプレッドシートを共有する」手順が不要になる
//
// セットアップ手順（開発者）:
//   1. 任意のスプレッドシートの Apps Script を開く
//   2. このファイルの内容を Code.gs に貼り付ける
//   3. communications.html / init.html をファイルとして追加
//   4. スクリプトプロパティに GEMINI_API_KEY を設定（任意）
//   5. 上記デプロイ設定で Web App としてデプロイ
//   6. 発行した URL をお客様に配布する
//
// お客様がやること:
//   1. 空の Google スプレッドシートを作成
//   2. Web App URL を開く
//   3. スプレッドシートの URL を init.html に入力
//      → 以降は自動
// ============================================================

// ────────────────────────────────────────
// 設定シート定数
// ────────────────────────────────────────
const CONFIG_SHEET_NAME = "設定";

// 設定キー一覧
const CONFIG_KEYS = ["labelName", "sheetName", "geminiApiKey"];

// デフォルト値（設定シートに値がない場合のフォールバック）
const CONFIG_DEFAULTS = {
  labelName:    "InfoHub",
  sheetName:    "InfoHub",
  geminiApiKey: "",
};

/**
 * 設定シートから config を読み込む。
 * シートがなければデフォルト値を返す。
 */
function readConfig_(ss) {
  const sheet = ss.getSheetByName(CONFIG_SHEET_NAME);
  if (!sheet) return { ...CONFIG_DEFAULTS };

  const values = sheet.getDataRange().getValues();
  const config = { ...CONFIG_DEFAULTS };
  values.forEach(([key, value]) => {
    if (CONFIG_KEYS.includes(key) && value !== "") config[key] = String(value);
  });
  return config;
}

/**
 * 設定シートに config を保存（上書き）。
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {Object} configData - { labelName, sheetName, geminiApiKey }
 */
function saveConfig_(ss, configData) {
  let sheet = ss.getSheetByName(CONFIG_SHEET_NAME);

  if (!sheet) {
    // 「設定」シートが存在しない → スプレッドシートの最初のシートをリネームして使用
    // （新規シートは作成しない）
    sheet = ss.getSheets()[0];
    sheet.setName(CONFIG_SHEET_NAME);
    sheet.clearContents();
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 320);
    sheet.getRange(1, 1, 1, 2).setValues([["キー", "値"]]);
    sheet.getRange(1, 1, 1, 2).setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else {
    // 既存の「設定」シート → ヘッダ以外をクリアして上書き
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) sheet.getRange(2, 1, lastRow - 1, 2).clearContent();
  }

  const rows = CONFIG_KEYS
    .filter(k => configData[k] !== undefined && configData[k] !== "")
    .map(k => [k, configData[k]]);

  if (rows.length > 0) sheet.getRange(2, 1, rows.length, 2).setValues(rows);
}

/**
 * spreadsheetId から実行時 config を組み立てる。
 * 設定シートの値を優先し、なければデフォルト値を使用。
 */
function buildConfig_(spreadsheetId) {
  const ss         = SpreadsheetApp.openById(spreadsheetId);
  const configData = readConfig_(ss);
  return { ...configData, spreadsheet: ss };
}

/**
 * 現在の設定値を JSON 文字列で返す（init.html の再編集用）。
 */
function getConfig(spreadsheetId) {
  const ss = SpreadsheetApp.openById(spreadsheetId);
  return JSON.stringify(readConfig_(ss));
}

// ============================================================
// 定数
// ============================================================

const GEMINI_MODEL    = "gemini-2.5-flash";
const GEMINI_ENDPOINT = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent`;

const COL_ID        = 1;
const COL_TYPE      = 2;
const COL_SUBJECT   = 3;
const COL_BODY      = 4;
const COL_FROM      = 5;
const COL_MARK_READ = 6;
const COL_PARTNER   = 7;
const COL_SUMMARIZE = 8;
const COL_STATUS    = 9;
const COL_HANDLER   = 10;
const COL_UPDATED   = 11;
const COL_MSG_COUNT = 12;
const COL_THREAD_ID = 13;

const HEADERS = [
  "ID", "種別", "タイトル", "最新メール本文", "送信者 / 送信日時", "既読にする",
  "コミュニケーション相手", "サマリを作成", "現在のステータス", "ハンドリング担当者",
  "最終更新", "メッセージ数", "スレッドID",
];

// ============================================================
// Web App エントリポイント
// ============================================================

function doGet(e) {
  const allowed = ["communications", "init"];
  const page    = (e && allowed.includes(e.parameter.page))
    ? e.parameter.page
    : "communications";

  return HtmlService.createHtmlOutputFromFile(page)
    .setTitle("InfoHub")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ============================================================
// google.script.run エンドポイント
// すべて spreadsheetId を第1引数で受け取る
// ============================================================

/** シートデータを JSON 文字列で返す */
function loadRows(spreadsheetId) {
  return loadRows_(buildConfig_(spreadsheetId));
}

/** Gmail ラベルをシートに同期する */
function syncGmail(spreadsheetId) {
  return syncLabelToSheet_(buildConfig_(spreadsheetId));
}

/** 指定行を既読にする */
function markRowRead(spreadsheetId, row) {
  const config = buildConfig_(spreadsheetId);
  getOrCreateSheet_(config.spreadsheet, config.sheetName)
    .getRange(row, COL_MARK_READ).setValue(true);
  return markCheckedAsRead_(config);
}

/** 指定行を Gemini で要約し JSON 文字列で返す */
function summarizeRow(spreadsheetId, row) {
  const config = buildConfig_(spreadsheetId);
  summarizeRow_(config, row);
  const sheet = getOrCreateSheet_(config.spreadsheet, config.sheetName);
  return JSON.stringify({
    partner: String(sheet.getRange(row, COL_PARTNER).getValue()),
    status:  String(sheet.getRange(row, COL_STATUS) .getValue()),
    handler: String(sheet.getRange(row, COL_HANDLER).getValue()),
  });
}

/**
 * スプレッドシートを初期化する。
 * _設定 シートをデフォルト値で作成し、ユーザーがスプレッドシート上で直接編集できるようにする。
 * init.html の「送信」ボタンから呼び出す。
 * @param {string} spreadsheetId
 * @returns {{ created: boolean, spreadsheetUrl: string }}
 */
function initSpreadsheet(spreadsheetId) {
  const ss     = SpreadsheetApp.openById(spreadsheetId);
  const sheets = ss.getSheets();

  // ── 1枚目 → 「設定」シート ──────────────────────────────
  if (!ss.getSheetByName(CONFIG_SHEET_NAME)) {
    // 「設定」シートがまだ存在しない場合のみ最初のシートをリネーム
    saveConfig_(ss, CONFIG_DEFAULTS);   // 内部で sheets[0] をリネーム
  }

  // ── 2枚目 → 「InfoHub」データシート ────────────────────
  const dataSheetName = CONFIG_DEFAULTS.sheetName;  // "InfoHub"
  if (!ss.getSheetByName(dataSheetName)) {
    // 「設定」以外の既存シートを探してリネーム（新規作成しない）
    const spare = sheets.find(s => s.getName() !== CONFIG_SHEET_NAME);
    if (spare) {
      spare.setName(dataSheetName);
      spare.clearContents();
      spare.appendRow(HEADERS);
      spare.setFrozenRows(1);
      spare.setColumnWidth(COL_ID,         60);
      spare.setColumnWidth(COL_TYPE,       70);
      spare.setColumnWidth(COL_SUBJECT,   300);
      spare.setColumnWidth(COL_BODY,      400);
      spare.setColumnWidth(COL_FROM,      220);
      spare.setColumnWidth(COL_MARK_READ,  80);
      spare.setColumnWidth(COL_PARTNER,   200);
      spare.setColumnWidth(COL_SUMMARIZE,  90);
      spare.setColumnWidth(COL_STATUS,    150);
      spare.setColumnWidth(COL_HANDLER,   200);
      spare.setColumnWidth(COL_UPDATED,   140);
      spare.setColumnWidth(COL_MSG_COUNT,  80);
      spare.setColumnWidth(COL_THREAD_ID, 180);
    }
    // 既存シートが1枚しかない場合は InfoHub シートなし（syncGmail 実行まで待機）
  }

  // スプレッドシートのタイトルを「InfoHub」に変更
  ss.rename('InfoHub');

  // Script Properties にユーザーごとの spreadsheetId を保存
  PropertiesService.getUserProperties().setProperty('spreadsheetId', spreadsheetId);

  return { spreadsheetUrl: ss.getUrl() };
}

/**
 * ユーザー別スプレッドシートIDを Script Properties から取得する。
 * @returns {string} spreadsheetId（未設定なら空文字）
 */
function getSpreadsheetId() {
  return PropertiesService.getUserProperties().getProperty('spreadsheetId') || '';
}

/**
 * ユーザー別スプレッドシートIDを Script Properties に保存する。
 * @param {string} spreadsheetId
 */
function setSpreadsheetId(spreadsheetId) {
  if (!spreadsheetId) throw new Error('spreadsheetId が空です');
  PropertiesService.getUserProperties().setProperty('spreadsheetId', spreadsheetId);
  return { ok: true };
}

/**
 * ユーザー別スプレッドシートIDを Script Properties から削除する。
 * スプレッドシートが削除・アクセス不能になった場合に再設定を促すために使用。
 */
function clearSpreadsheetId() {
  PropertiesService.getUserProperties().deleteProperty('spreadsheetId');
  return { ok: true };
}

/**
 * スプレッドシートの現在の状態を確認する。
 * @param {string} spreadsheetId
 * @returns {{ status: 'ok' | 'trashed' | 'deleted' }}
 *   ok      : 正常にアクセス可能
 *   trashed : Google ドライブのゴミ箱にある
 *   deleted : 完全削除済み、またはアクセス不可
 */
function checkSpreadsheetStatus(spreadsheetId) {
  if (!spreadsheetId) return { status: 'deleted' };
  try {
    const file = DriveApp.getFileById(spreadsheetId);
    if (file.isTrashed()) return { status: 'trashed' };
    return { status: 'ok' };
  } catch (e) {
    return { status: 'deleted' };
  }
}

// ============================================================
// トリガー（各お客様のスプレッドシートに個別設定する場合）
// ============================================================

// ※ マルチテナント構成では onEdit トリガーは使用できないため省略。
//    H列サマリ機能は communications.html のボタンから手動実行。

// ============================================================
// コアロジック
// ============================================================

function syncLabelToSheet_(config) {
  const sheet   = getOrCreateSheet_(config.spreadsheet, config.sheetName);
  const threads = getThreadsByLabel_(config.labelName, 50);

  if (threads.length === 0) {
    Logger.log(`ラベル「${config.labelName}」にメールがありません`);
    return { added: 0, updated: 0, skipped: 0 };
  }

  const { bySubject, nextId } = getExistingRowIndex_(sheet);
  const processedThreadIds = {};
  let idCounter = nextId;
  let added = 0, updated = 0, skipped = 0;

  threads.forEach(thread => {
    const threadId = thread.getId();
    const msgCount = thread.getMessageCount();
    const subject  = normalizeSubject_(thread.getFirstMessageSubject());

    if (processedThreadIds[threadId]) return;

    const existing = bySubject[subject] || null;
    if (existing && existing.msgCount === msgCount) { skipped++; return; }

    const now      = formatNow_();
    const messages = thread.getMessages();
    const latest   = messages[messages.length - 1];
    const body     = latest.getPlainBody().slice(0, 200).trim();
    const fromInfo = "From: " + latest.getFrom() + "\n/ " +
                     Utilities.formatDate(latest.getDate(), "Asia/Tokyo", "yyyy/MM/dd HH:mm");

    if (existing) {
      sheet.getRange(existing.row, COL_BODY)     .setValue(body);
      sheet.getRange(existing.row, COL_FROM)     .setValue(fromInfo);
      sheet.getRange(existing.row, COL_UPDATED)  .setValue(now);
      sheet.getRange(existing.row, COL_MSG_COUNT).setValue(msgCount);
      sheet.getRange(existing.row, COL_THREAD_ID).setValue(threadId);
      bySubject[subject].msgCount = msgCount;
      updated++;
    } else {
      const newId = "#" + String(idCounter).padStart(3, "0");
      idCounter++;
      sheet.appendRow([newId, "mail", subject, body, fromInfo, false, "", false, "", "", now, msgCount, threadId]);
      sheet.getRange(sheet.getLastRow(), COL_MARK_READ).insertCheckboxes();
      sheet.getRange(sheet.getLastRow(), COL_SUMMARIZE).insertCheckboxes();
      bySubject[subject] = { row: sheet.getLastRow(), msgCount, id: newId };
      added++;
    }

    processedThreadIds[threadId] = true;
  });

  Logger.log(`同期完了：追加 ${added} 件 / 更新 ${updated} 件 / スキップ ${skipped} 件`);
  return { added, updated, skipped };
}

function markCheckedAsRead_(config) {
  const sheet  = getOrCreateSheet_(config.spreadsheet, config.sheetName);
  const values = sheet.getDataRange().getValues();
  let count = 0;

  for (let i = 1; i < values.length; i++) {
    if (values[i][COL_MARK_READ - 1] !== true) continue;
    const threadId = String(values[i][COL_THREAD_ID - 1]);
    if (!threadId) continue;
    const thread = GmailApp.getThreadById(threadId);
    if (thread) { thread.markRead(); count++; }
    sheet.getRange(i + 1, COL_MARK_READ).setValue(false);
  }

  Logger.log(`${count} 件のスレッドを既読にしました。`);
  return count;
}

function summarizeRow_(config, row) {
  const sheet    = getOrCreateSheet_(config.spreadsheet, config.sheetName);
  const threadId = sheet.getRange(row, COL_THREAD_ID).getValue();
  const subject  = sheet.getRange(row, COL_SUBJECT).getValue();

  if (!threadId) throw new Error(`行 ${row}：スレッドIDなし。同期を先に実行してください。`);

  const thread = GmailApp.getThreadById(threadId);
  if (!thread) throw new Error(`行 ${row}：スレッドが見つかりません（${threadId}）`);

  const threadText = thread.getMessages().map(m =>
    `From: ${m.getFrom()}\nTo: ${m.getTo()}\nDate: ${m.getDate()}\n${m.getPlainBody()}`
  ).join("\n\n---\n\n").slice(0, 8000);

  const analysis = analyzeThread_(config.geminiApiKey, subject, threadText);
  sheet.getRange(row, COL_PARTNER).setValue(analysis.partner);
  sheet.getRange(row, COL_STATUS) .setValue(analysis.status);
  sheet.getRange(row, COL_HANDLER).setValue(analysis.handler);
  sheet.getRange(row, COL_UPDATED).setValue(formatNow_());
  Logger.log(`要約完了：行 ${row} / ${subject}`);
}

function loadRows_(config) {
  const sheet  = getOrCreateSheet_(config.spreadsheet, config.sheetName);
  const values = sheet.getDataRange().getValues();
  const rows   = values.slice(1).map((r, i) => ({
    _row:     i + 2,
    id:       String(r[COL_ID        - 1] || ""),
    tool:     toolLabel_(String(r[COL_TYPE     - 1] || "")),
    subject:  String(r[COL_SUBJECT   - 1] || ""),
    excerpt:  String(r[COL_BODY      - 1] || "").replace(/\n/g, " ").slice(0, 200),
    sender:   String(r[COL_FROM      - 1] || "").split("\n")[0].replace(/^From:\s*/i, ""),
    partner:  String(r[COL_PARTNER   - 1] || ""),
    status:   String(r[COL_STATUS    - 1] || "") || "新規",
    handler:  String(r[COL_HANDLER   - 1] || ""),
    date:     String(r[COL_UPDATED   - 1] || ""),
    unread:   false,
    summary:  "",
    messages: Number(r[COL_MSG_COUNT - 1]) || 1,
    threadId: String(r[COL_THREAD_ID - 1] || ""),
  })).filter(r => r.id);
  return JSON.stringify(rows);
}

// ============================================================
// 内部ユーティリティ
// ============================================================

function getOrCreateSheet_(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(COL_ID,         60);
    sheet.setColumnWidth(COL_TYPE,       70);
    sheet.setColumnWidth(COL_SUBJECT,   300);
    sheet.setColumnWidth(COL_BODY,      400);
    sheet.setColumnWidth(COL_FROM,      220);
    sheet.setColumnWidth(COL_MARK_READ,  80);
    sheet.setColumnWidth(COL_PARTNER,   200);
    sheet.setColumnWidth(COL_SUMMARIZE,  90);
    sheet.setColumnWidth(COL_STATUS,    150);
    sheet.setColumnWidth(COL_HANDLER,   200);
    sheet.setColumnWidth(COL_UPDATED,   140);
    sheet.setColumnWidth(COL_MSG_COUNT,  80);
    sheet.setColumnWidth(COL_THREAD_ID, 180);
    sheet.getRange(1, COL_MSG_COUNT).setFontColor("#aaaaaa");
    sheet.getRange(1, COL_THREAD_ID).setFontColor("#aaaaaa");
  }
  return sheet;
}

function getExistingRowIndex_(sheet) {
  const values    = sheet.getDataRange().getValues();
  const bySubject = {};
  let maxId = 0;
  for (let i = 1; i < values.length; i++) {
    const id       = String(values[i][COL_ID       - 1]);
    const subject  = String(values[i][COL_SUBJECT  - 1]);
    const msgCount = Number(values[i][COL_MSG_COUNT - 1]) || 0;
    const num      = parseInt(id.replace("#", ""), 10);
    if (!isNaN(num) && num > maxId) maxId = num;
    if (subject) bySubject[subject] = { row: i + 1, msgCount, id };
  }
  return { bySubject, nextId: maxId + 1 };
}

function getThreadsByLabel_(labelName, count) {
  const label = GmailApp.getUserLabelByName(labelName);
  if (!label) { Logger.log("ラベル「" + labelName + "」が見つかりません"); return []; }
  return label.getThreads(0, count);
}

function normalizeSubject_(subject) {
  if (!subject) return "（件名なし）";
  return subject.trim().replace(/^(Re\s*[：:]\s*)+/i, "").trim() || "（件名なし）";
}

function formatNow_() {
  return Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm");
}

function toolLabel_(type) {
  if (!type) return "Gmail";
  const map = { mail:"Gmail", gmail:"Gmail", slack:"Slack", teams:"Teams", chatwork:"Chatwork", line:"LINE" };
  return map[type.toLowerCase()] || type;
}

function analyzeThread_(apiKey, subject, threadText) {
  const prompt = `以下のメールスレッドを分析してください。

件名: ${subject}

メールスレッド:
${threadText}

下記のJSON形式だけで回答してください（説明文・コードブロック不要）:
{
  "partner": "社外の場合「〇〇株式会社 〇〇様」、社内のみの場合「内部」",
  "status": "現在の状況（例：返信待ち、お客様対応中、社内確認中、完了）",
  "handler": "現在ボールを持っている人（社外なら「〇〇株式会社 〇〇様」、社内なら氏名）"
}`;

  const raw = callGemini_(apiKey, prompt);
  try {
    return JSON.parse(raw.replace(/```json\s*/g, "").replace(/```\s*/g, "").trim());
  } catch (e) {
    Logger.log("JSON パース失敗: " + raw);
    return { partner: "解析失敗", status: "解析失敗", handler: "解析失敗" };
  }
}

function callGemini_(apiKey, prompt) {
  const url      = GEMINI_ENDPOINT + "?key=" + apiKey;
  const response = UrlFetchApp.fetch(url, {
    method: "post", contentType: "application/json",
    payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
    muteHttpExceptions: true,
  });
  if (response.getResponseCode() !== 200) {
    throw new Error("Gemini API エラー " + response.getResponseCode() + ": " + response.getContentText());
  }
  return JSON.parse(response.getContentText()).candidates[0].content.parts[0].text;
}
