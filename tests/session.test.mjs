// ログインの保持（既定30日・使っている間は延長）と、パスワード変更・アカウント削除で古いログインが使えなくなることのテスト
// （実行: npm test）。SalonOne はデモデータ・保存は一時ファイル（DEV_KV_FILE）で動かし、本番にはつながない。

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { createHmac, scryptSync } from 'node:crypto';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

for (const k of ['SALONONE_API_KEY', 'AUTH_SECRET', 'SUPABASE_URL', 'SUPABASE_SERVICE_ROLE_KEY', 'SUPABASE_SERVICE_KEY', 'KV_REST_API_URL', 'KV_REST_API_TOKEN', 'UPSTASH_REDIS_REST_URL', 'UPSTASH_REDIS_REST_TOKEN',
    'ADMIN_PASSWORD', 'MANAGER_PASSWORD', 'STORE_PASSWORDS', 'STAFF_PASSWORDS', 'SESSION_TTL_DAYS']) delete process.env[k];
const KV_FILE = join(mkdtempSync(join(tmpdir(), 'vie-session-test-')), 'kv.json');
writeFileSync(KV_FILE, '{}');
process.env.DEV_KV_FILE = KV_FILE;
process.env.DEV_SERVER = '1';

const require = createRequire(import.meta.url);
const login = require('../api/auth/login.js');
const sessionApi = require('../api/auth/session.js');
const dataHandler = require('../api/_lib/data-handler.js');
const { readSession, sessionTtlSec, invalidateAccountsCache } = require('../api/_lib/auth.js');
const { kvSet } = require('../api/_lib/kv.js');

const DAY = 86400;

function fakeRes() {
    return { statusCode: 200, headers: {}, data: '', setHeader(k, v) { this.headers[k.toLowerCase()] = v; }, end(d = '') { this.data = d; } };
}

async function doLogin(body) {
    const res = fakeRes();
    await login({ method: 'POST', headers: {}, body }, res);
    return res;
}

const cookieOf = res => String(res.headers['set-cookie'] || '').split(';')[0];
const reqWith = cookie => ({ headers: { cookie } });
const payloadOf = cookie => JSON.parse(Buffer.from(cookie.split('=')[1].split('.')[0].replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString());

// 署名つきのセッションを直接作る（発行から日数がたったもの・この仕組みの前の形式）
function b64url(buf) {
    return Buffer.from(buf).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
function forge(payload) {
    const body = b64url(JSON.stringify(payload));
    const mac = b64url(createHmac('sha256', 'vie-dash-demo-insecure-secret').update(body).digest());
    return `vie_session=${encodeURIComponent(`${body}.${mac}`)}`;
}

async function setAccount(key, password) {
    const salt = 'salt-' + password;
    const accounts = { ...(globalThis.__accounts || {}) };
    if (password === null) delete accounts[key];
    else accounts[key] = { salt, hash: scryptSync(password, salt, 64).toString('hex'), updatedAt: Date.now() };
    globalThis.__accounts = accounts;
    await kvSet('vie:accounts', accounts);
    invalidateAccountsCache();
}

async function openApp(cookie, query = '') {
    const res = fakeRes();
    await sessionApi({ method: 'GET', url: `/api/auth/session${query}`, headers: { cookie } }, res);
    return { res, body: JSON.parse(res.data) };
}

test('ログインの保持: 既定30日、SESSION_TTL_DAYS で1〜365日', () => {
    assert.equal(sessionTtlSec(), 30 * DAY);
    process.env.SESSION_TTL_DAYS = '7';
    assert.equal(sessionTtlSec(), 7 * DAY);
    process.env.SESSION_TTL_DAYS = '9999';
    assert.equal(sessionTtlSec(), 365 * DAY);
    process.env.SESSION_TTL_DAYS = 'abc';
    assert.equal(sessionTtlSec(), 30 * DAY);
    delete process.env.SESSION_TTL_DAYS;
});

test('パスワードでログイン → 30日のクッキー。ログイン画面にも日数を返す', async () => {
    process.env.ADMIN_PASSWORD = 'owner-pass';
    const res = await doLogin({ password: 'owner-pass' });
    assert.equal(res.statusCode, 200, res.data);
    assert.match(String(res.headers['set-cookie']), /Max-Age=2592000;/);
    const p = payloadOf(cookieOf(res));
    assert.equal(p.exp - p.iat, 30 * DAY);
    assert.ok(p.cv, '資格情報の版つき');
    assert.equal((await readSession(reqWith(cookieOf(res))))?.role, 'admin');

    const { body } = await openApp('');
    assert.equal(body.loginDays, 30);
    assert.equal(body.authenticated, false);
});

test('オーナーのパスワードを変えると、それまでのログインは使えない', async () => {
    process.env.ADMIN_PASSWORD = 'owner-pass';
    const cookie = cookieOf(await doLogin({ password: 'owner-pass' }));
    assert.ok(await readSession(reqWith(cookie)));
    process.env.ADMIN_PASSWORD = 'owner-pass-2';
    assert.equal(await readSession(reqWith(cookie)), null);
    const { body } = await openApp(cookie);
    assert.equal(body.authenticated, false);
    assert.equal(body.needsPassword, true);
    // データの取得も 401
    const res = fakeRes();
    await dataHandler({ method: 'GET', url: '/api/data/shops', headers: { cookie }, query: { path: 'shops' } }, res);
    assert.equal(res.statusCode, 401);
});

test('スタッフのアカウント: パスワードの再発行・削除で、それまでのログインは使えない', async () => {
    process.env.ADMIN_PASSWORD = 'owner-pass';
    await setAccount('staff:1003', 'staff-pass-1');
    const res = await doLogin({ password: 'staff-pass-1' });
    assert.equal(res.statusCode, 200, res.data);
    const cookie = cookieOf(res);
    const s = await readSession(reqWith(cookie));
    assert.equal(s.role, 'staff');
    assert.equal(String(s.staffId), '1003');

    // 別のスタッフのアカウントを発行しても影響しない
    await setAccount('staff:1004', 'other-pass');
    assert.ok(await readSession(reqWith(cookie)));

    await setAccount('staff:1003', 'staff-pass-2'); // 再発行
    assert.equal(await readSession(reqWith(cookie)), null);

    const again = cookieOf(await doLogin({ password: 'staff-pass-2' }));
    assert.ok(await readSession(reqWith(again)));
    await setAccount('staff:1003', null); // 削除
    assert.equal(await readSession(reqWith(again)), null);
});

test('専用URLのログイン（店長）も30日。開くたびに1日1回だけ期限を延ばす', async () => {
    await setAccount('store:101', 'store-pass');
    const res = await doLogin({ store: '101', password: 'store-pass' });
    assert.equal(res.statusCode, 200, res.data);
    const cookie = cookieOf(res);

    // 発行直後に開く → 延長しない（クッキーを出し直さない）
    const fresh = await openApp(cookie, '?store=101');
    assert.equal(fresh.body.authenticated, true);
    assert.equal(fresh.res.headers['set-cookie'], undefined);

    // 発行から2日たったセッションで開く → 30日に延長
    const p = payloadOf(cookie);
    const now = Math.floor(Date.now() / 1000);
    const old = forge({ ...p, iat: now - 2 * DAY, exp: now + 28 * DAY });
    const renewed = await openApp(old, '?store=101');
    assert.equal(renewed.body.authenticated, true);
    const np = payloadOf(cookieOf(renewed.res));
    assert.ok(np.exp - now >= 30 * DAY - 5, '期限が30日先に延びる');
    assert.equal(np.cv, p.cv);
    assert.equal(String(np.shopId), '101');

    // データの取得でも延長される（画面を開いたままの人）
    const dres = fakeRes();
    await dataHandler({ method: 'GET', url: '/api/data/shops', headers: { cookie: old }, query: { path: 'shops' } }, dres);
    assert.equal(dres.statusCode, 200, dres.data);
    assert.match(String(dres.headers['set-cookie']), /Max-Age=2592000;/);
});

test('期限切れ・署名の改ざんは使えない', async () => {
    process.env.ADMIN_PASSWORD = 'owner-pass';
    const p = payloadOf(cookieOf(await doLogin({ password: 'owner-pass' })));
    const now = Math.floor(Date.now() / 1000);
    assert.equal(await readSession(reqWith(forge({ ...p, iat: now - 31 * DAY, exp: now - DAY }))), null);
    const tampered = forge({ ...p, role: 'admin' }).replace(/.$/, c => (c === 'A' ? 'B' : 'A'));
    assert.equal(await readSession(reqWith(tampered)), null);
});

test('この仕組みの前に出したセッション（版なし・24時間）は期限までそのまま使え、開いたときに30日のものへ出し直す', async () => {
    process.env.ADMIN_PASSWORD = 'owner-pass';
    const now = Math.floor(Date.now() / 1000);
    const legacy = forge({ role: 'admin', exp: now + 3600 });
    assert.equal((await readSession(reqWith(legacy)))?.role, 'admin');
    const { res, body } = await openApp(legacy);
    assert.equal(body.authenticated, true);
    const np = payloadOf(cookieOf(res));
    assert.ok(np.cv);
    assert.equal(np.exp - np.iat, 30 * DAY);
    assert.ok(await readSession(reqWith(cookieOf(res))));
});
