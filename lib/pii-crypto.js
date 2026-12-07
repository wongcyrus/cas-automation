const crypto = require('crypto');

const PREFIX = 'ENC1:';
const KEY_LEN = 32; // AES-256
const SALT_LEN = 16;
const IV_LEN = 12; // Recommended 96-bit IV for GCM

function deriveKey(password, saltBuf, cache = null) {
  const saltHex = saltBuf.toString('hex');
  if (cache && cache.has(saltHex)) {
    return cache.get(saltHex);
  }
  const key = crypto.scryptSync(String(password), saltBuf, KEY_LEN, { N: 16384, r: 8, p: 1 });
  if (cache) {
    cache.set(saltHex, key);
  }
  return key;
}

function isEncryptedValue(value) {
  return typeof value === 'string' && value.startsWith(PREFIX);
}

function encryptText(plaintext, password, options = {}) {
  if (!password) {
    throw new Error('Password is required for encryption.');
  }
  const str = plaintext === null || plaintext === undefined ? '' : String(plaintext);
  if (!str || str === '-' || isEncryptedValue(str)) {
    return str;
  }

  const salt = options.salt || crypto.randomBytes(SALT_LEN);
  const key = deriveKey(password, salt, options.keyCache || null);
  const iv = crypto.randomBytes(IV_LEN);

  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  const encrypted = Buffer.concat([cipher.update(str, 'utf8'), cipher.final()]);
  const tag = cipher.getAuthTag();

  return `${PREFIX}${salt.toString('base64url')}:${iv.toString('base64url')}:${tag.toString('base64url')}:${encrypted.toString('base64url')}`;
}

function decryptText(cipherText, password, options = {}) {
  if (!password) {
    throw new Error('Password is required for decryption.');
  }
  if (typeof cipherText !== 'string' || !isEncryptedValue(cipherText)) {
    return cipherText;
  }

  const payload = cipherText.slice(PREFIX.length);
  const parts = payload.split(':');
  if (parts.length !== 4) {
    throw new Error('Invalid encrypted cell format.');
  }

  const [saltB64, ivB64, tagB64, dataB64] = parts;
  const salt = Buffer.from(saltB64, 'base64url');
  const iv = Buffer.from(ivB64, 'base64url');
  const tag = Buffer.from(tagB64, 'base64url');
  const data = Buffer.from(dataB64, 'base64url');

  const key = deriveKey(password, salt, options.keyCache || null);
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, iv);
  decipher.setAuthTag(tag);

  try {
    const decrypted = Buffer.concat([decipher.update(data), decipher.final()]);
    return decrypted.toString('utf8');
  } catch (_) {
    throw new Error('Decryption failed: incorrect password or corrupted data.');
  }
}

module.exports = {
  PREFIX,
  SALT_LEN,
  isEncryptedValue,
  encryptText,
  decryptText,
};
