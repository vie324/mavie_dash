// Claude 連携（MCP）の鍵（APIキー）
//   オーナーが設定タブで発行する。鍵そのものは保存せず、SHA-256 の値だけを vie_kv（vie:mcp:key）に保存する。
//   作り直すと古い鍵は使えなくなる。無効にすると、新しく発行するまで Claude からは使えない。
//   Claude（claude.ai のカスタムコネクタ）は「Authorization: Bearer <鍵>」で送ってくる。

'use strict';

const crypto = require('crypto');
const { kvAvailable, kvGet, kvSet } = require('../kv');

const KEY = 'vie:mcp:key';
const PREFIX = 'vie_mcp_';

function hashKey(key) {
    return crypto.createHash('sha256').update(String(key)).digest('hex');
}

function newKey() {
    return PREFIX + crypto.randomBytes(24).toString('base64url');
}

/** 鍵を発行する（前の鍵は使えなくなる）。平文の鍵はこの戻り値でだけ返す */
async function issueKey() {
    const key = newKey();
    await kvSet(KEY, { hash: hashKey(key), hint: key.slice(0, PREFIX.length + 4), createdAt: new Date().toISOString() });
    return key;
}

async function revokeKey() {
    await kvSet(KEY, { revokedAt: new Date().toISOString() });
}

/** 画面に出す状態（鍵そのものは返さない） */
async function keyStatus() {
    if (!kvAvailable()) return { storage: 'none', issued: false };
    const rec = await kvGet(KEY);
    return rec && rec.hash
        ? { storage: 'kv', issued: true, hint: rec.hint || null, createdAt: rec.createdAt || null }
        : { storage: 'kv', issued: false, revokedAt: rec?.revokedAt || null };
}

/** Authorization ヘッダーの鍵が発行済みの鍵と一致するか */
async function verifyBearer(authorization) {
    const m = /^Bearer\s+(\S+)$/i.exec(String(authorization || '').trim());
    if (!m || !m[1].startsWith(PREFIX) || !kvAvailable()) return false;
    const rec = await kvGet(KEY);
    if (!rec || !rec.hash) return false;
    const a = Buffer.from(hashKey(m[1]), 'hex');
    const b = Buffer.from(rec.hash, 'hex');
    return a.length === b.length && crypto.timingSafeEqual(a, b);
}

module.exports = { issueKey, revokeKey, keyStatus, verifyBearer, hashKey, KEY, PREFIX };
