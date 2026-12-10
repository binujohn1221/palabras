// Encrypt readings for the Palabras library.
// Usage: node tools/encrypt.mjs <readings.json> [public-key.json]
// Writes readings/<id>.json (encrypted) and updates readings/index.json.
// Only the public key is needed; it can lock readings but not open them.
import { webcrypto as crypto } from 'node:crypto';
import fs from 'node:fs';
import { createHash } from 'node:crypto';
const [src, pubPath = 'readings/public-key.json'] = process.argv.slice(2);
const pub = JSON.parse(fs.readFileSync(pubPath, 'utf8'));
const key = await crypto.subtle.importKey('jwk', pub, { name: 'RSA-OAEP', hash: 'SHA-256' }, false, ['encrypt']);
const b64 = b => Buffer.from(b).toString('base64');
const idh = id => createHash('sha256').update(id).digest('hex').slice(0, 16); // index never shows titles or topics
fs.mkdirSync('readings', { recursive: true });
const idxPath = 'readings/index.json';
const idx = fs.existsSync(idxPath) ? JSON.parse(fs.readFileSync(idxPath, 'utf8')) : [];
for (const r of JSON.parse(fs.readFileSync(src, 'utf8'))) {
  const aes = crypto.getRandomValues(new Uint8Array(32)), iv = crypto.getRandomValues(new Uint8Array(12));
  const aesKey = await crypto.subtle.importKey('raw', aes, 'AES-GCM', false, ['encrypt']);
  const ct = await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, aesKey, new TextEncoder().encode(JSON.stringify(r)));
  const ek = await crypto.subtle.encrypt({ name: 'RSA-OAEP' }, key, aes);
  // file name is random so it doesn't reveal the topic
  const old = idx.find(x => x.id === idh(r.id));
  const file = old ? old.file : b64(crypto.getRandomValues(new Uint8Array(9))).replace(/[+/=]/g, c => ({ '+': 'x', '/': 'y', '=': '' })[c]) + '.json';
  fs.writeFileSync('readings/' + file, JSON.stringify({ v: 1, ek: b64(ek), iv: b64(iv), ct: b64(ct) }));
  if (old) old.v = (old.v || 1) + 1; else idx.push({ id: idh(r.id), file, v: 1, added: new Date().toISOString().slice(0, 10) });
  console.log('encrypted', r.id, '->', file);
}
fs.writeFileSync(idxPath, JSON.stringify(idx, null, 1));
