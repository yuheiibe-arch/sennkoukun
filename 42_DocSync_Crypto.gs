/**
 * 役割: mnys同期用の定数定義、HMAC-SHA256署名＋ストリーム暗号化・Gzip圧縮／復号、ScriptProperties保存ヘルパー
 * 依存: 01_Util_Text.gs
 */
const DocSyncCrypto = (() => {
  const DEFAULT_SECRET = 'CAPS_MNYS_DOCSYNC_PROD_2026_KEY_V1_9f8e7d6c5b4a';
  const DEFAULT_MNYS_EMAIL = 'dr.saiyo@mnys.jp';
  const DEFAULT_MIRROR_URL = 'https://docs.google.com/spreadsheets/d/1fljRCDNXgZQyV69QdhMcu3q6fBb5AuDA808JHJo7HB0/edit';
  const SUBJECT_PREFIX = '[CAPS-DOCINFO-SYNC]';

  const OLD_MNYS_IDS = new Set([
    '14RbsDcv0nXfEwweki8-9cK3lQUg1XUuhozLNF9u2qAs',
    '1aEjphEv_63SeWQmwiOy9sx7IrMfawU01sHbKd_Ki4iA',
    '13PlAElj8SODdBNME28TIDpifxG0oxS3wAnKIsFTa53k',
    '1-Ss0Zo1TZkl01d208_zVpG9DSLWOwLh7DntsvvK81Fc',
    '1cbeXWojsxNMhQUo1c6VflF5hLUJUyfuOXCFbGP5jJEA',
    '1sKAo07c9xwk6oR2rb-Z_uCi8cindAtpQPYACxlnVwtU'
  ]);

  const PROPS = Object.freeze({
    SECRET: 'DOC_SYNC_SHARED_SECRET',
    MNYS_EMAIL: 'DOC_SYNC_MNYS_EMAIL',
    UNIFIED_MIRROR_ID: 'DOC_SYNC_UNIFIED_MIRROR_ID_V2',
    PENDING_REQS: 'DOC_SYNC_PENDING_REQS_V1',
    APPLIED_REQS: 'DOC_SYNC_APPLIED_REQS_V1',
    LAST_STATUS: 'DOC_SYNC_LAST_STATUS_V1'
  });

  function getSecret() {
    return UtilText.cleanText(PropertiesService.getScriptProperties().getProperty(PROPS.SECRET)) || DEFAULT_SECRET;
  }

  function getMnysEmail() {
    return UtilText.cleanText(PropertiesService.getScriptProperties().getProperty(PROPS.MNYS_EMAIL)) || DEFAULT_MNYS_EMAIL;
  }

  function keyStreamTransform(inputBytes, secret, saltStr) {
    const out = new Array(inputBytes.length);
    let blockIdx = 0;
    let keyBlock = [];
    for (let i = 0; i < inputBytes.length; i++) {
      if (i % 32 === 0) {
        keyBlock = Utilities.computeHmacSha256Signature(`${saltStr}:${blockIdx++}`, secret);
      }
      out[i] = inputBytes[i] ^ keyBlock[i % 32];
    }
    return out;
  }

  function packEncrypted(obj) {
    const secret = getSecret();
    const jsonBytes = Utilities.newBlob(JSON.stringify(obj), 'application/json').getBytes();
    const gzBytes = Utilities.gzip(Utilities.newBlob(jsonBytes, 'application/json', 'req.json')).getBytes();
    const ts = Date.now();
    const nonce = Utilities.getUuid();
    const salt = `${ts}.${nonce}`;
    const encBytes = keyStreamTransform(gzBytes, secret, salt);
    const cipherB64 = Utilities.base64Encode(encBytes);
    const sigRaw = Utilities.computeHmacSha256Signature(`${salt}.${cipherB64}`, secret);
    const sigHex = sigRaw.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
    return JSON.stringify({ v: 1, ts, nonce, cipherB64, sigHex });
  }

  function unpackEncrypted(rawText) {
    const secret = getSecret();
    const p = JSON.parse(rawText);
    const salt = `${p.ts}.${p.nonce}`;
    const expRaw = Utilities.computeHmacSha256Signature(`${salt}.${p.cipherB64}`, secret);
    const expHex = expRaw.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
    if (expHex !== p.sigHex) throw new Error('暗号化データのHMAC署名が一致しません。');
    if (Math.abs(Date.now() - Number(p.ts)) > 24 * 60 * 60 * 1000) throw new Error('応答データの有効期限（24時間）が切れています。');

    const encBytes = Utilities.base64Decode(p.cipherB64);
    const gzBytes = keyStreamTransform(encBytes, secret, salt);
    const ungzBlob = Utilities.ungzip(Utilities.newBlob(gzBytes, 'application/x-gzip', 'res.json.gz'));
    return JSON.parse(ungzBlob.getDataAsString('UTF-8'));
  }

  function readJsonProp(key, fallbackVal) {
    try {
      const raw = PropertiesService.getScriptProperties().getProperty(key);
      return raw ? JSON.parse(raw) : fallbackVal;
    } catch (e) {
      return fallbackVal;
    }
  }

  function writeJsonProp(key, val) {
    PropertiesService.getScriptProperties().setProperty(key, JSON.stringify(val));
  }

  return Object.freeze({
    DEFAULT_MIRROR_URL,
    SUBJECT_PREFIX,
    OLD_MNYS_IDS,
    PROPS,
    getMnysEmail,
    packEncrypted,
    unpackEncrypted,
    readJsonProp,
    writeJsonProp
  });
})();