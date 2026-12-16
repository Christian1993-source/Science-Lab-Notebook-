// The notebook can seal a paused draft with the public key. Only a teacher's
// separate passphrase can unlock the private key used for recovery.
const ReviewCrypto = (() => {
  const { subtle } = globalThis.crypto;
  const encoder = new TextEncoder();
  const rsa = { name: "RSA-OAEP", hash: "SHA-256" };
  const aes = { name: "AES-GCM", length: 256 };
  const nonce = () => crypto.getRandomValues(new Uint8Array(12));
  const encode = buffer => btoa(String.fromCharCode(...new Uint8Array(buffer)));
  const decode = text => Uint8Array.from(atob(text), char => char.charCodeAt(0));

  async function passwordKey(passphrase, salt) {
    const base = await subtle.importKey("raw", encoder.encode(passphrase), "PBKDF2", false, ["deriveKey"]);
    return subtle.deriveKey({ name: "PBKDF2", salt, iterations: 600000, hash: "SHA-256" },
      base, aes, false, ["wrapKey", "unwrapKey"]);
  }

  async function provision(passphrase) {
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const iv = nonce();
    const keys = await subtle.generateKey({
      ...rsa, modulusLength: 3072, publicExponent: new Uint8Array([1, 0, 1])
    }, true, ["wrapKey", "unwrapKey"]);
    const wrapped = await subtle.wrapKey("pkcs8", keys.privateKey, await passwordKey(passphrase, salt), { name: aes.name, iv });
    return { salt: encode(salt), iv: encode(iv), wrapped: encode(wrapped),
      publicKey: encode(await subtle.exportKey("spki", keys.publicKey)) };
  }

  async function unlock(config, passphrase) {
    const key = await passwordKey(passphrase, decode(config.salt));
    return subtle.unwrapKey("pkcs8", decode(config.wrapped), key,
      { name: aes.name, iv: decode(config.iv) }, rsa, false, ["unwrapKey"]);
  }

  async function seal(config, id, report) {
    const key = await subtle.generateKey(aes, true, ["encrypt"]);
    const iv = nonce();
    const publicKey = await subtle.importKey("spki", decode(config.publicKey), rsa, false, ["wrapKey"]);
    const wrapped = await subtle.wrapKey("raw", key, publicKey, rsa.name);
    const content = await subtle.encrypt({ name: aes.name, iv, additionalData: encoder.encode(id) },
      key, encoder.encode(JSON.stringify(report)));
    return { id, iv, wrapped, content };
  }

  async function open(privateKey, record) {
    const key = await subtle.unwrapKey("raw", record.wrapped, privateKey, rsa.name, aes, false, ["decrypt"]);
    const bytes = await subtle.decrypt({ name: aes.name, iv: record.iv,
      additionalData: encoder.encode(record.id) }, key, record.content);
    return JSON.parse(new TextDecoder().decode(bytes));
  }

  return { seal, open, unlock, provision };
})();
if (typeof module !== "undefined" && module.exports) module.exports = ReviewCrypto;
