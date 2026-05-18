/**
 * infohub.js  —  Browser版 InfoHub Library
 *
 * Google Apps Script (Code.gs) をブラウザ向け JavaScript に変換したもの。
 *
 * 依存:
 *   Google Identity Services (GIS)
 *   <script src="https://accounts.google.com/gsi/client" async></script>
 *
 * 使い方:
 *   const hub = new InfoHub({
 *     clientId:      'YOUR_OAUTH_CLIENT_ID',
 *     spreadsheetId: 'YOUR_SPREADSHEET_ID',
 *     sheetName:     'シート名',
 *     geminiApiKey:  'YOUR_GEMINI_API_KEY',  // サマリ機能を使う場合のみ
 *   });
 *
 *   await hub.init();                          // 認証 (GIS ポップアップ)
 *   await hub.syncLabelToSheet('ラベル名');    // Gmail → Sheets 同期
 *   const rows = await hub.loadData();         // Sheets → JS 配列
 *   await hub.markCheckedAsRead();             // 既読処理
 *   await hub.summarizeRow(2);                 // 行 2 を Gemini 要約
 */

// ============================================================
// 定数
// ============================================================

const GEMINI_MODEL    = "gemini-2.5-flash";
const GEMINI_ENDPOINT = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent`;
const SHEETS_BASE     = "https://sheets.googleapis.com/v4/spreadsheets";
const GMAIL_BASE      = "https://gmail.googleapis.com/gmail/v1/users/me";

/** 列インデックス（0始まり）— Code.gs の COL_* と対応 */
const COL = {
  ID:        0,  // A
  TYPE:      1,  // B
  SUBJECT:   2,  // C
  BODY:      3,  // D
  FROM:      4,  // E
  MARK_READ: 5,  // F
  PARTNER:   6,  // G
  SUMMARIZE: 7,  // H
  STATUS:    8,  // I
  HANDLER:   9,  // J
  UPDATED:   10, // K
  MSG_COUNT: 11, // L
  THREAD_ID: 12, // M
};

const HEADERS = [
  "ID", "種別", "タイトル", "最新メール本文", "送信者 / 送信日時", "既読にする",
  "コミュニケーション相手", "サマリを作成", "現在のステータス", "ハンドリング担当者",
  "最終更新", "メッセージ数", "スレッドID",
];

const SCOPES = [
  "https://www.googleapis.com/auth/gmail.modify",
  "https://www.googleapis.com/auth/spreadsheets",
].join(" ");

// ============================================================
// InfoHub クラス
// ============================================================

class InfoHub {
  /**
   * @param {object} config
   * @param {string} config.clientId       - Google OAuth クライアント ID
   * @param {string} config.spreadsheetId  - スプレッドシート ID
   * @param {string} config.sheetName      - シート名
   * @param {string} [config.geminiApiKey] - Gemini API キー（サマリ機能用）
   */
  constructor(config) {
    this._config      = config;
    this._accessToken = null;
    this._tokenClient = null;
    this._labelCache  = {};   // labelName → labelId
  }

  // ============================================================
  // 認証
  // ============================================================

  /**
   * GIS トークンクライアントを初期化し、アクセストークンを取得する。
   * GIS スクリプト (<script src="https://accounts.google.com/gsi/client">) の
   * ロード完了後に呼び出すこと。
   * @returns {Promise<void>}
   */
  init() {
    return new Promise((resolve, reject) => {
      if (typeof google === "undefined" || !google.accounts) {
        reject(new Error("Google Identity Services が読み込まれていません。"));
        return;
      }

      this._tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: this._config.clientId,
        scope: SCOPES,
        callback: (response) => {
          if (response.error) {
            reject(new Error(`OAuth エラー: ${response.error}`));
          } else {
            this._accessToken = response.access_token;
            console.log("InfoHub: 認証成功");
            resolve();
          }
        },
      });

      // 即座にポップアップを開く
      this._tokenClient.requestAccessToken({ prompt: "consent" });
    });
  }

  /**
   * トークンを再取得する（期限切れ時など）。
   * @returns {Promise<void>}
   */
  refreshToken() {
    return new Promise((resolve, reject) => {
      if (!this._tokenClient) {
        reject(new Error("init() を先に呼び出してください。"));
        return;
      }
      this._tokenClient.requestAccessToken({ prompt: "" });
      // callback は init() で登録済み
      resolve();
    });
  }

  // ============================================================
  // 公開 API  ―  Code.gs と同じシグネチャ
  // ============================================================

  /**
   * ラベル付きスレッドをシートに同期する。
   * [Code.gs] syncLabelToSheet(config)
   *
   * @param {string} [labelName] - config.labelName のフォールバック
   * @returns {Promise<{added:number, updated:number, skipped:number}>}
   */
  async syncLabelToSheet(labelName) {
    const label = labelName || this._config.labelName;
    this._log(`syncLabelToSheet: ラベル「${label}」`);

    // シートデータ取得（なければヘッダのみ作成）
    let sheetRows = await this._getSheetData();
    if (sheetRows.length === 0) {
      await this._appendRow(HEADERS);
      sheetRows = [HEADERS];
    }

    const threads = await this._getThreadsByLabel(label, 50);
    if (threads.length === 0) {
      this._log(`ラベル「${label}」にメールがありません`);
      return { added: 0, updated: 0, skipped: 0 };
    }

    const { bySubject, nextId } = this._buildRowIndex(sheetRows);
    const processedIds = new Set();
    let idCounter = nextId;
    let added = 0, updated = 0, skipped = 0;

    for (const thread of threads) {
      const threadId = thread.id;
      if (processedIds.has(threadId)) continue;

      const detail   = await this._getThread(threadId);
      const messages = detail.messages || [];
      const msgCount = messages.length;
      const subject  = this._normalizeSubject(this._extractSubject(messages[0]));
      const existing = bySubject[subject] || null;

      if (existing && existing.msgCount === msgCount) {
        skipped++;
        processedIds.add(threadId);
        continue;
      }

      const latest  = messages[messages.length - 1];
      const body    = this._getPlainBody(latest).slice(0, 200).trim();
      const fromVal = "From: " + this._extractHeader(latest, "From") +
                      "\n/ " + this._formatDate(new Date(Number(latest.internalDate)));
      const now     = this._formatNow();

      if (existing) {
        // 既存行の更新
        await this._batchUpdateRow(existing.row, {
          [COL.BODY]:      body,
          [COL.FROM]:      fromVal,
          [COL.UPDATED]:   now,
          [COL.MSG_COUNT]: msgCount,
          [COL.THREAD_ID]: threadId,
        });
        bySubject[subject].msgCount = msgCount;
        updated++;
      } else {
        // 新規行の追加
        const newId = "#" + String(idCounter).padStart(3, "0");
        idCounter++;
        await this._appendRow([
          newId, "mail", subject, body, fromVal,
          false, "", false, "", "", now, msgCount, threadId,
        ]);
        added++;
      }

      processedIds.add(threadId);
    }

    this._log(`同期完了：追加 ${added} 件 / 更新 ${updated} 件 / スキップ ${skipped} 件`);
    return { added, updated, skipped };
  }

  /**
   * F列（既読にする）が TRUE の行のスレッドを既読にする。
   * [Code.gs] markCheckedAsRead(config)
   *
   * @returns {Promise<number>} 既読にした件数
   */
  async markCheckedAsRead() {
    const rows = await this._getSheetData();
    let count  = 0;
    const updates = [];

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (row[COL.MARK_READ] !== true && row[COL.MARK_READ] !== "TRUE") continue;

      const threadId = String(row[COL.THREAD_ID] || "").trim();
      if (!threadId) continue;

      await this._markThreadRead(threadId);
      count++;

      // F列チェックを FALSE に戻す（シート行番号は 1始まり + ヘッダ 1行 = i+1）
      updates.push({ row: i + 1, col: COL.MARK_READ, value: false });
    }

    if (updates.length > 0) await this._batchUpdateCells(updates);
    this._log(`${count} 件のスレッドを既読にしました。`);
    return count;
  }

  /**
   * 指定行を Gemini で要約してシートに書き込む。
   * [Code.gs] summarizeRow(config, row)
   *
   * @param {number} row - シートの行番号（1始まり、ヘッダ行=1）
   * @returns {Promise<{partner:string, status:string, handler:string}>}
   */
  async summarizeRow(row) {
    const rows     = await this._getSheetData();
    const dataRow  = rows[row - 1];  // row=2 → index=1

    if (!dataRow) throw new Error(`行 ${row} が見つかりません。`);

    const threadId = String(dataRow[COL.THREAD_ID] || "").trim();
    const subject  = String(dataRow[COL.SUBJECT]   || "").trim();

    if (!threadId) throw new Error(`行 ${row}：スレッドIDなし。同期を先に実行してください。`);

    const detail   = await this._getThread(threadId);
    const messages = detail.messages || [];

    const threadText = messages.map(m => {
      const from = this._extractHeader(m, "From");
      const to   = this._extractHeader(m, "To");
      const date = new Date(Number(m.internalDate)).toLocaleString("ja-JP");
      const body = this._getPlainBody(m);
      return `From: ${from}\nTo: ${to}\nDate: ${date}\n${body}`;
    }).join("\n\n---\n\n").slice(0, 8000);

    const analysis = await this._analyzeThread(subject, threadText);
    const now      = this._formatNow();

    await this._batchUpdateCells([
      { row, col: COL.PARTNER, value: analysis.partner },
      { row, col: COL.STATUS,  value: analysis.status  },
      { row, col: COL.HANDLER, value: analysis.handler  },
      { row, col: COL.UPDATED, value: now               },
    ]);

    this._log(`要約完了：行 ${row} / ${subject}`);
    return analysis;
  }

  /**
   * H列チェックイベントハンドラ（確認ダイアログ付き）。
   * [Code.gs] handleSummarizeCheckbox(e, config)
   *
   * @param {number} row - チェックされた行番号（1始まり）
   * @returns {Promise<boolean>} 要約を実行した場合 true
   */
  async handleSummarizeCheckbox(row) {
    if (row <= 1) return false;

    const msg = "次のようなサマリを作成しますか？\n\n" +
      "　メール内容（例。問い合わせなどの状態）\n" +
      "　　→ 返信メール内容（例。返信済などの状態）\n" +
      "　　　→ ...";

    if (!window.confirm(msg)) {
      // チェックを戻す
      await this._batchUpdateCells([{ row, col: COL.SUMMARIZE, value: false }]);
      return false;
    }

    await this.summarizeRow(row);
    await this._batchUpdateCells([{ row, col: COL.SUMMARIZE, value: false }]);
    return true;
  }

  /**
   * Sheets の内容を communications.html の DATA 形式で返す。
   * [Code.gs に対応するメソッドなし — フロントエンド専用]
   *
   * @returns {Promise<Array<object>>}
   */
  async loadData() {
    const rows = await this._getSheetData();
    // ヘッダ行をスキップ
    return rows.slice(1).map((r, i) => ({
      _row:    i + 2,                          // シート行番号（1始まり + ヘッダ）
      id:      String(r[COL.ID]        || ""),
      tool:    this._toolLabel(String(r[COL.TYPE] || "")),
      subject: String(r[COL.SUBJECT]   || ""),
      excerpt: String(r[COL.BODY]      || "").replace(/\n/g, " "),
      sender:  String(r[COL.FROM]      || "").split("\n")[0].replace(/^From:\s*/i, ""),
      partner: String(r[COL.PARTNER]   || ""),
      status:  String(r[COL.STATUS]    || "") || "新規",
      handler: String(r[COL.HANDLER]   || ""),
      date:    String(r[COL.UPDATED]   || ""),
      unread:  false,
      summary: "",
      messages: Number(r[COL.MSG_COUNT]) || 1,
      threadId: String(r[COL.THREAD_ID] || ""),
    })).filter(r => r.id);
  }

  // ============================================================
  // Google Sheets REST API ラッパー
  // ============================================================

  /** シート全データを 2D 配列で返す（ヘッダ含む） */
  async _getSheetData() {
    const range = encodeURIComponent(`${this._config.sheetName}!A:M`);
    const url   = `${SHEETS_BASE}/${this._config.spreadsheetId}/values/${range}`;
    const res   = await this._sheetsGet(url);
    return res.values || [];
  }

  /** 末尾に 1 行追加する */
  async _appendRow(values) {
    const range = encodeURIComponent(`${this._config.sheetName}!A:M`);
    const url   = `${SHEETS_BASE}/${this._config.spreadsheetId}/values/${range}:append` +
                  `?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`;
    return this._sheetsPost(url, { values: [values] });
  }

  /**
   * 複数セルを一括更新する。
   * @param {Array<{row:number, col:number, value:*}>} cells - row/col は 1始まり
   */
  async _batchUpdateCells(cells) {
    const data = cells.map(c => ({
      range:  `${this._config.sheetName}!${this._colLetter(c.col + 1)}${c.row}`,
      values: [[c.value]],
    }));
    const url = `${SHEETS_BASE}/${this._config.spreadsheetId}/values:batchUpdate`;
    return this._sheetsPost(url, { valueInputOption: "USER_ENTERED", data });
  }

  /**
   * 指定行の複数列を一括更新する。
   * @param {number} row - シート行番号（1始まり）
   * @param {object} colValueMap - { [COL定数]: value }
   */
  async _batchUpdateRow(row, colValueMap) {
    const cells = Object.entries(colValueMap).map(([col, value]) => ({
      row, col: Number(col), value,
    }));
    return this._batchUpdateCells(cells);
  }

  async _sheetsGet(url) {
    const res = await fetch(url, { headers: this._authHeader() });
    if (!res.ok) await this._throwApiError("Sheets GET", res);
    return res.json();
  }

  async _sheetsPost(url, body) {
    const res = await fetch(url, {
      method:  "POST",
      headers: { ...this._authHeader(), "Content-Type": "application/json" },
      body:    JSON.stringify(body),
    });
    if (!res.ok) await this._throwApiError("Sheets POST", res);
    return res.json();
  }

  // ============================================================
  // Gmail REST API ラッパー
  // ============================================================

  /** ラベル名 → ラベル ID（キャッシュ付き） */
  async _getLabelId(labelName) {
    if (this._labelCache[labelName]) return this._labelCache[labelName];

    const res    = await this._gmailGet(`${GMAIL_BASE}/labels`);
    const labels = res.labels || [];
    const found  = labels.find(l => l.name === labelName);
    if (!found) throw new Error(`ラベル「${labelName}」が見つかりません`);

    this._labelCache[labelName] = found.id;
    return found.id;
  }

  /** ラベルに属するスレッド一覧を取得する */
  async _getThreadsByLabel(labelName, maxResults = 50) {
    const labelId = await this._getLabelId(labelName);
    const url     = `${GMAIL_BASE}/threads?labelIds=${labelId}&maxResults=${maxResults}`;
    const res     = await this._gmailGet(url);
    return res.threads || [];
  }

  /**
   * スレッド詳細（メッセージ全文）を取得する。
   * [Code.gs] GmailApp.getThreadById(threadId).getMessages()
   */
  async _getThread(threadId) {
    return this._gmailGet(`${GMAIL_BASE}/threads/${threadId}?format=full`);
  }

  /**
   * スレッドを既読にする。
   * [Code.gs] thread.markRead()
   */
  async _markThreadRead(threadId) {
    const res = await fetch(`${GMAIL_BASE}/threads/${threadId}/modify`, {
      method:  "POST",
      headers: { ...this._authHeader(), "Content-Type": "application/json" },
      body:    JSON.stringify({ removeLabelIds: ["UNREAD"] }),
    });
    if (!res.ok) await this._throwApiError("Gmail markRead", res);
    return res.json();
  }

  async _gmailGet(url) {
    const res = await fetch(url, { headers: this._authHeader() });
    if (!res.ok) await this._throwApiError("Gmail GET", res);
    return res.json();
  }

  // ============================================================
  // Gemini API
  // ============================================================

  /**
   * Gemini でスレッドを分析する。
   * [Code.gs] analyzeThread_()
   */
  async _analyzeThread(subject, threadText) {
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

    const raw = await this._callGemini(prompt);
    try {
      const cleaned = raw.replace(/```json\s*/g, "").replace(/```\s*/g, "").trim();
      return JSON.parse(cleaned);
    } catch (e) {
      this._log("JSON パース失敗: " + raw);
      return { partner: "解析失敗", status: "解析失敗", handler: "解析失敗" };
    }
  }

  /**
   * Gemini API を呼び出してテキストを返す。
   * [Code.gs] callGemini_()
   */
  async _callGemini(prompt) {
    if (!this._config.geminiApiKey) throw new Error("geminiApiKey が設定されていません。");

    const url = `${GEMINI_ENDPOINT}?key=${this._config.geminiApiKey}`;
    const res = await fetch(url, {
      method:  "post",
      headers: { "Content-Type": "application/json" },
      body:    JSON.stringify({ contents: [{ parts: [{ text: prompt }] }] }),
    });

    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Gemini API エラー ${res.status}: ${text}`);
    }

    const json = await res.json();
    return json.candidates[0].content.parts[0].text;
  }

  // ============================================================
  // ユーティリティ
  // ============================================================

  /**
   * 件名の正規化（Re: などを除去）。
   * [Code.gs] normalizeSubject_()
   */
  _normalizeSubject(subject) {
    if (!subject) return "（件名なし）";
    return subject.trim().replace(/^(Re\s*[：:]\s*)+/i, "").trim() || "（件名なし）";
  }

  /**
   * 現在時刻を JST 文字列で返す。
   * [Code.gs] formatNow_()  ←  Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyy/MM/dd HH:mm")
   */
  _formatNow() {
    return this._formatDate(new Date());
  }

  _formatDate(date) {
    return new Intl.DateTimeFormat("ja-JP", {
      timeZone:     "Asia/Tokyo",
      year:         "numeric",
      month:        "2-digit",
      day:          "2-digit",
      hour:         "2-digit",
      minute:       "2-digit",
      hour12:       false,
    }).format(date).replace(/\//g, "/");
  }

  /**
   * Gmail API メッセージから件名ヘッダを取得する。
   * [Code.gs] thread.getFirstMessageSubject()
   */
  _extractSubject(message) {
    return this._extractHeader(message, "Subject") || "（件名なし）";
  }

  /**
   * Gmail API メッセージからヘッダ値を取得する。
   */
  _extractHeader(message, name) {
    const headers = message?.payload?.headers || [];
    const found   = headers.find(h => h.name.toLowerCase() === name.toLowerCase());
    return found ? found.value : "";
  }

  /**
   * Gmail API メッセージからプレーンテキスト本文を取得する。
   * [Code.gs] message.getPlainBody()
   *
   * Gmail API では本文が base64url エンコードされているため、デコードが必要。
   */
  _getPlainBody(message) {
    const payload = message?.payload;
    if (!payload) return "";

    // シングルパート（text/plain）
    if (payload.mimeType === "text/plain" && payload.body?.data) {
      return this._decodeBase64Url(payload.body.data);
    }

    // マルチパートから text/plain を探す（再帰）
    const plain = this._findPart(payload, "text/plain");
    if (plain) return this._decodeBase64Url(plain.body.data || "");

    // text/html にフォールバック
    const html = this._findPart(payload, "text/html");
    if (html) return this._decodeBase64Url(html.body.data || "").replace(/<[^>]+>/g, " ").trim();

    return "";
  }

  /** ペイロードツリーを再帰探索して mimeType が一致するパートを返す */
  _findPart(part, mimeType) {
    if (!part) return null;
    if (part.mimeType === mimeType && part.body?.data) return part;
    for (const child of (part.parts || [])) {
      const found = this._findPart(child, mimeType);
      if (found) return found;
    }
    return null;
  }

  /**
   * Base64url デコード。
   * Gmail API は標準 base64 の代わりに base64url を使用する。
   */
  _decodeBase64Url(str) {
    if (!str) return "";
    // base64url → base64 に変換してからデコード
    const base64 = str.replace(/-/g, "+").replace(/_/g, "/");
    try {
      return decodeURIComponent(
        atob(base64).split("").map(c =>
          "%" + ("00" + c.charCodeAt(0).toString(16)).slice(-2)
        ).join("")
      );
    } catch {
      return atob(base64);
    }
  }

  /**
   * シートデータからサブジェクト索引を構築する。
   * [Code.gs] getExistingRowIndex_()
   */
  _buildRowIndex(rows) {
    const bySubject = {};
    let maxId = 0;

    for (let i = 1; i < rows.length; i++) {
      const row      = rows[i];
      const id       = String(row[COL.ID]        || "");
      const subject  = String(row[COL.SUBJECT]   || "");
      const msgCount = Number(row[COL.MSG_COUNT]) || 0;
      const num      = parseInt(id.replace("#", ""), 10);

      if (!isNaN(num) && num > maxId) maxId = num;
      if (subject) bySubject[subject] = { row: i + 1, msgCount, id };
    }

    return { bySubject, nextId: maxId + 1 };
  }

  /**
   * 列番号（1始まり）→ A1記法の列文字（例: 1→A, 13→M）
   * Z(26)列を超える場合は2文字に対応。
   */
  _colLetter(col) {
    let letter = "";
    while (col > 0) {
      const rem = (col - 1) % 26;
      letter    = String.fromCharCode(65 + rem) + letter;
      col       = Math.floor((col - 1) / 26);
    }
    return letter;
  }

  /**
   * GAS の種別 "mail" などを communications.html の tool 名に変換する。
   */
  _toolLabel(type) {
    const map = { mail: "Gmail", gmail: "Gmail", slack: "Slack", teams: "Teams", chatwork: "Chatwork" };
    return map[type.toLowerCase()] || type || "Gmail";
  }

  /** Authorization ヘッダを返す */
  _authHeader() {
    return { Authorization: `Bearer ${this._accessToken}` };
  }

  async _throwApiError(label, res) {
    let msg = `${label} エラー ${res.status}`;
    try { const j = await res.json(); msg += ": " + (j.error?.message || JSON.stringify(j)); } catch {}
    throw new Error(msg);
  }

  _log(msg) { console.log(`[InfoHub] ${msg}`); }
}

// ============================================================
// エクスポート（ES Modules / CommonJS / グローバル）
// ============================================================
if (typeof module !== "undefined" && module.exports) {
  module.exports = { InfoHub };
} else {
  window.InfoHub = InfoHub;
}
