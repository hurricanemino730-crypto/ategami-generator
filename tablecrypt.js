// 配布テーブルの暗号化・復号（AES-256-GCM / PBKDF2-SHA256）
// table.enc.json の形式:
// { v: 1, name, updated, iter, salt, iv, data }  ※ salt / iv / data は base64
// data を復号すると { name, aoa } の JSON（aoa はシートの2次元配列）
const TableCrypto = (() => {
  const ITER = 250000;
  const enc = new TextEncoder();
  const dec = new TextDecoder();
  const b64 = (u8) => {
    let s = "";
    for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000));
    return btoa(s);
  };
  const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

  async function deriveKey(password, salt, iter) {
    const base = await crypto.subtle.importKey("raw", enc.encode(password), "PBKDF2", false, ["deriveKey"]);
    return crypto.subtle.deriveKey(
      { name: "PBKDF2", hash: "SHA-256", salt, iterations: iter },
      base,
      { name: "AES-GCM", length: 256 },
      false,
      ["encrypt", "decrypt"]
    );
  }

  async function encrypt(payload, password) {
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const key = await deriveKey(password, salt, ITER);
    const ct = new Uint8Array(
      await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, enc.encode(JSON.stringify(payload)))
    );
    return {
      v: 1,
      name: payload.name,
      updated: new Date().toISOString(),
      iter: ITER,
      salt: b64(salt),
      iv: b64(iv),
      data: b64(ct),
    };
  }

  // パスワードが違うときは例外になる
  async function decrypt(file, password) {
    const key = await deriveKey(password, unb64(file.salt), file.iter);
    const pt = await crypto.subtle.decrypt({ name: "AES-GCM", iv: unb64(file.iv) }, key, unb64(file.data));
    return JSON.parse(dec.decode(pt));
  }

  return { encrypt, decrypt };
})();
if (typeof module !== "undefined") module.exports = TableCrypto;
