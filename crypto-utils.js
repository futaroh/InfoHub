/**
 * crypto-utils.js  —  可逆暗号ユーティリティ
 *
 * アルゴリズム:
 *   鍵導出 : PBKDF2 (SHA-256, 200,000 反復)
 *   暗号化 : AES-GCM 256-bit（認証付き暗号）
 *
 * Cookie 保存形式（base64url）:
 *   [ salt(16B) | iv(12B) | ciphertext ]
 *   ↑ 毎回ランダム生成するため、同じ平文でも暗号文は毎回異なる
 *
 * 使い方:
 *   const crypto = new CookieCrypto('任意のパスフレーズ');
 *
 *   // 暗号化・復号
 *   const enc = await crypto.encrypt('my-spreadsheet-id');
 *   const dec = await crypto.decrypt(enc);   // → 'my-spreadsheet-id'
 *
 *   // Cookie への保存・読み出し
 *   await crypto.save('spreadsheetId', 'my-spreadsheet-id', { days: 30 });
 *   const id = await crypto.load('spreadsheetId');  // → 'my-spreadsheet-id' or null
 *   crypto.remove('spreadsheetId');
 */

class CookieCrypto {
  /**
   * @param {string} passphrase - 暗号化・復号に使うパスフレーズ
   */
  constructor(passphrase) {
    if (!passphrase) throw new Error('CookieCrypto: passphrase は必須です');
    this._passphrase = passphrase;
  }

  // ──────────────────────────────────────────────
  // 公開 API
  // ──────────────────────────────────────────────

  /**
   * 平文を暗号化して base64url 文字列を返す。
   * @param {string} plaintext
   * @returns {Promise<string>} base64url エンコードされた暗号文
   */
  async encrypt(plaintext) {
    const salt       = crypto.getRandomValues(new Uint8Array(16));
    const iv         = crypto.getRandomValues(new Uint8Array(12));
    const key        = await this._deriveKey(salt);
    const encoded    = new TextEncoder().encode(plaintext);
    const cipherBuf  = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, key, encoded);
    const ciphertext = new Uint8Array(cipherBuf);

    // [ salt(16) | iv(12) | ciphertext ] を結合して base64url に変換
    const combined = new Uint8Array(salt.length + iv.length + ciphertext.length);
    combined.set(salt,       0);
    combined.set(iv,         salt.length);
    combined.set(ciphertext, salt.length + iv.length);

    return this._toBase64Url(combined);
  }

  /**
   * base64url 暗号文を復号して平文を返す。
   * @param {string} encryptedBase64Url
   * @returns {Promise<string>} 平文
   * @throws パスフレーズが異なる、または改ざんされている場合
   */
  async decrypt(encryptedBase64Url) {
    const combined = this._fromBase64Url(encryptedBase64Url);

    const salt       = combined.slice(0,  16);
    const iv         = combined.slice(16, 28);
    const ciphertext = combined.slice(28);

    const key       = await this._deriveKey(salt);
    const plainBuf  = await crypto.subtle.decrypt({ name: 'AES-GCM', iv }, key, ciphertext)
      .catch(() => { throw new Error('復号失敗: パスフレーズが違うか、データが破損しています'); });

    return new TextDecoder().decode(plainBuf);
  }

  /**
   * 値を暗号化して Cookie に保存する。
   * @param {string} name    - Cookie 名
   * @param {string} value   - 保存する値（スプレッドシート ID など）
   * @param {object} [opts]
   * @param {number} [opts.days=30]    - 有効期限（日数）
   * @param {string} [opts.path='/']   - Cookie パス
   * @param {string} [opts.sameSite='Strict']
   */
  async save(name, value, { days = 30, path = '/', sameSite = 'Strict' } = {}) {
    const encrypted = await this.encrypt(value);
    const expires   = new Date(Date.now() + days * 864e5).toUTCString();
    document.cookie = [
      `${encodeURIComponent(name)}=${encodeURIComponent(encrypted)}`,
      `expires=${expires}`,
      `path=${path}`,
      `SameSite=${sameSite}`,
      // `Secure`,  // HTTPS 環境では有効化推奨
    ].join('; ');
  }

  /**
   * Cookie から値を読み出して復号する。
   * @param {string} name - Cookie 名
   * @returns {Promise<string|null>} 復号された値、または Cookie がなければ null
   */
  async load(name) {
    const raw = this._getCookieRaw(name);
    if (raw === null) return null;
    return this.decrypt(raw);
  }

  /**
   * Cookie を削除する。
   * @param {string} name
   * @param {string} [path='/']
   */
  remove(name, path = '/') {
    document.cookie = `${encodeURIComponent(name)}=; expires=Thu, 01 Jan 1970 00:00:00 UTC; path=${path}`;
  }

  // ──────────────────────────────────────────────
  // 内部ユーティリティ
  // ──────────────────────────────────────────────

  /**
   * パスフレーズ + ソルトから AES-GCM 鍵を導出する（PBKDF2）。
   * @param {Uint8Array} salt
   * @returns {Promise<CryptoKey>}
   */
  async _deriveKey(salt) {
    const baseKey = await crypto.subtle.importKey(
      'raw',
      new TextEncoder().encode(this._passphrase),
      'PBKDF2',
      false,
      ['deriveKey']
    );
    return crypto.subtle.deriveKey(
      { name: 'PBKDF2', salt, iterations: 200_000, hash: 'SHA-256' },
      baseKey,
      { name: 'AES-GCM', length: 256 },
      false,
      ['encrypt', 'decrypt']
    );
  }

  /** Uint8Array → base64url 文字列 */
  _toBase64Url(bytes) {
    const base64 = btoa(String.fromCharCode(...bytes));
    return base64.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }

  /** base64url 文字列 → Uint8Array */
  _fromBase64Url(str) {
    const base64 = str.replace(/-/g, '+').replace(/_/g, '/');
    const padded = base64.padEnd(base64.length + (4 - base64.length % 4) % 4, '=');
    return Uint8Array.from(atob(padded), c => c.charCodeAt(0));
  }

  /** Cookie から生の暗号値（base64url）を取得する */
  _getCookieRaw(name) {
    const key   = encodeURIComponent(name) + '=';
    const parts = document.cookie.split(';');
    for (const part of parts) {
      const p = part.trim();
      if (p.startsWith(key)) {
        return decodeURIComponent(p.slice(key.length));
      }
    }
    return null;
  }
}

// ──────────────────────────────────────────────
// エクスポート
// ──────────────────────────────────────────────
if (typeof module !== 'undefined' && module.exports) {
  module.exports = { CookieCrypto };
} else {
  window.CookieCrypto = CookieCrypto;
}
