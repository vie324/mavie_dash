// Claude 連携（MCP）のテスト（実行: npm test）
// 本番の Supabase・SalonOne には絶対につながらないよう、最初に接続の設定を外し、
// SalonOne はデモデータ・保存は一時ファイル（DEV_KV_FILE）で動かす。

import { test, before } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtempSync, writeFileSync, readFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

for (const k of ['SALONONE_API_KEY', 'SUPABASE_URL', 'SUPABASE_SERVICE_ROLE_KEY', 'SUPABASE_SERVICE_KEY', 'KV_REST_API_URL', 'KV_REST_API_TOKEN', 'UPSTASH_REDIS_REST_URL', 'UPSTASH_REDIS_REST_TOKEN']) delete process.env[k];
const KV_FILE = join(mkdtempSync(join(tmpdir(), 'vie-mcp-test-')), 'kv.json');
writeFileSync(KV_FILE, '{}');
process.env.DEV_KV_FILE = KV_FILE;

// 環境を整えてから読む（require は実行時に読むので、上の設定が効く）
const require = createRequire(import.meta.url);
const keys = require('../api/_lib/mcp/keys.js');
const server = require('../api/_lib/mcp/server.js');
const tools = require('../api/_lib/mcp/tools.js');
const goalsCore = require('../api/_lib/goals-core.js');

const rpc = (method, params, id = 1) => server._internal.handleMessage({ jsonrpc: '2.0', id, method, params });
const kv = () => JSON.parse(readFileSync(KV_FILE, 'utf8'));

/** handler を Node の req/res の代わりの簡単なオブジェクトで呼ぶ */
async function httpCall({ method = 'POST', auth, body }) {
    const req = { method, headers: auth ? { authorization: auth } : {}, body };
    const res = { statusCode: 200, headers: {}, data: '', setHeader(k, v) { this.headers[k.toLowerCase()] = v; }, end(d = '') { this.data = d; } };
    await server(req, res);
    return { status: res.statusCode, headers: res.headers, json: res.data ? JSON.parse(res.data) : null };
}

let KEY;
before(async () => { KEY = await keys.issueKey(); });

// ---- 鍵 ----
test('鍵: 発行した鍵だけが通り、鍵そのものは保存しない（ハッシュだけ）', async () => {
    assert.match(KEY, /^vie_mcp_[A-Za-z0-9_-]{32}$/);
    assert.equal(await keys.verifyBearer(`Bearer ${KEY}`), true);
    assert.equal(await keys.verifyBearer(`bearer ${KEY}`), true);
    assert.equal(await keys.verifyBearer(`Bearer ${KEY}x`), false);
    assert.equal(await keys.verifyBearer(KEY), false, 'Bearer がないと通らない');
    assert.equal(await keys.verifyBearer(''), false);
    const saved = JSON.stringify(kv()['vie:mcp:key']);
    assert.ok(!saved.includes(KEY), '平文の鍵は保存しない');
    assert.equal(kv()['vie:mcp:key'].hash, keys.hashKey(KEY));
});

test('鍵: 作り直すと古い鍵は使えず、無効にするとどの鍵も使えない', async () => {
    const old = KEY;
    KEY = await keys.issueKey();
    assert.equal(await keys.verifyBearer(`Bearer ${old}`), false);
    assert.equal(await keys.verifyBearer(`Bearer ${KEY}`), true);
    await keys.revokeKey();
    assert.equal(await keys.verifyBearer(`Bearer ${KEY}`), false);
    assert.equal((await keys.keyStatus()).issued, false);
    KEY = await keys.issueKey();
    const st = await keys.keyStatus();
    assert.equal(st.issued, true);
    assert.equal(st.key, undefined, '状態の取得では鍵そのものは返さない');
});

// ---- HTTP ----
test('HTTP: 鍵がない・違う鍵は 401、POST 以外は 405、通知だけなら 202', async () => {
    assert.equal((await httpCall({ body: { jsonrpc: '2.0', id: 1, method: 'tools/list' } })).status, 401);
    assert.equal((await httpCall({ auth: 'Bearer vie_mcp_xxxxxxxx', body: { jsonrpc: '2.0', id: 1, method: 'tools/list' } })).status, 401);
    assert.equal((await httpCall({ method: 'GET', auth: `Bearer ${KEY}` })).status, 405);
    assert.equal((await httpCall({ auth: `Bearer ${KEY}`, body: { jsonrpc: '2.0', method: 'notifications/initialized' } })).status, 202);
    const ok = await httpCall({ auth: `Bearer ${KEY}`, body: { jsonrpc: '2.0', id: 7, method: 'ping' } });
    assert.equal(ok.status, 200);
    assert.deepEqual(ok.json, { jsonrpc: '2.0', id: 7, result: {} });
    const batch = await httpCall({ auth: `Bearer ${KEY}`, body: [{ jsonrpc: '2.0', id: 1, method: 'ping' }, { jsonrpc: '2.0', id: 2, method: 'nope' }] });
    assert.equal(batch.json.length, 2);
    assert.equal(batch.json[1].error.code, -32601);
    assert.equal((await httpCall({ auth: `Bearer ${KEY}`, body: {} })).status, 400);
});

// ---- プロトコル ----
test('initialize: 対応しているバージョンはそのまま返し、知らないバージョンには最新を返す', async () => {
    const a = await rpc('initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '1' } });
    assert.equal(a.result.protocolVersion, '2025-06-18');
    assert.deepEqual(a.result.capabilities, { tools: { listChanged: false } });
    assert.equal(a.result.serverInfo.name, 'vie-dashboard');
    assert.ok(a.result.instructions.includes('set_monthly_goals'));
    const b = await rpc('initialize', { protocolVersion: '1999-01-01' });
    assert.equal(b.result.protocolVersion, server._internal.SUPPORTED_VERSIONS[0]);
});

test('tools/list: 見るツールは読み取り専用、変更できるのは目標の入力だけ', async () => {
    const { result } = await rpc('tools/list');
    const names = result.tools.map(t => t.name);
    assert.deepEqual(names, ['get_salon_info', 'get_sales_summary', 'get_monthly_trend', 'get_goal_progress', 'get_daily_reports', 'get_payroll', 'set_monthly_goals']);
    const writable = result.tools.filter(t => !t.annotations.readOnlyHint).map(t => t.name);
    assert.deepEqual(writable, ['set_monthly_goals']);
    for (const t of result.tools) {
        assert.equal(t.inputSchema.type, 'object');
        assert.equal(t.run, undefined, '実装（run）は見せない');
    }
});

test('tools/call: 知らないツール・使い方の誤りはエラーの結果（isError）で返す', async () => {
    const r = await rpc('tools/call', { name: 'delete_everything', arguments: {} });
    assert.equal(r.result.isError, true);
    const bad = await rpc('tools/call', { name: 'get_sales_summary', arguments: { from: '2026/11/01', to: '2026-11-30' } });
    assert.equal(bad.result.isError, true);
    assert.match(bad.result.content[0].text, /YYYY-MM-DD/);
});

// ---- ツール（デモデータ）----
const call = async (name, args) => {
    const r = await rpc('tools/call', { name, arguments: args });
    if (r.result.isError) throw new Error(r.result.content[0].text);
    return JSON.parse(r.result.content[0].text);
};

test('get_salon_info: 店舗とスタッフの一覧と今日の日付', async () => {
    const info = await call('get_salon_info', {});
    assert.match(info.today, /^\d{4}-\d{2}-\d{2}$/);
    assert.ok(info.shops.length > 0 && info.staff.length > 0);
    assert.ok(info.staff.every(s => s.id && s.name));
});

test('get_sales_summary: 合計・平均・スタッフ別（客単価・1日平均・1人平均の計算）', async () => {
    const s = await call('get_sales_summary', { from: '2026-10-01', to: '2026-10-31' });
    assert.equal(s.scope, '全店舗');
    assert.ok(s.totals.sales > 0);
    assert.equal(s.totals.unitPrice, Math.round(s.totals.sales / s.totals.visits));
    assert.equal(s.averages.salesPerBusinessDay, Math.round(s.totals.sales / s.averages.businessDays));
    assert.equal(s.averages.staffWithSales, s.byStaff.length);
    assert.equal(s.averages.salesPerStaff, Math.round(s.byStaff.reduce((a, r) => a + r.sales, 0) / s.byStaff.length));
    for (const r of s.byStaff) assert.equal(r.unitPrice, r.visits ? Math.round(r.sales / r.visits) : null);
    assert.ok(s.byStaff[0].sales >= s.byStaff[s.byStaff.length - 1].sales, '売上の多い順');
});

test('get_sales_summary: 名前（一部）や ID で絞り込め、曖昧・見つからないときは候補を返す', async () => {
    const info = await call('get_salon_info', {});
    const staff = info.staff[0];
    const byName = await call('get_sales_summary', { from: '2026-10-01', to: '2026-10-31', staff: staff.name.slice(0, 3) }).catch(e => e);
    const byId = await call('get_sales_summary', { from: '2026-10-01', to: '2026-10-31', staff: String(staff.id) });
    assert.equal(byId.scope, staff.name);
    if (!(byName instanceof Error)) assert.equal(byName.scope, staff.name);
    await assert.rejects(call('get_sales_summary', { from: '2026-10-01', to: '2026-10-31', staff: 'いない人' }), /見つかりません/);
    await assert.rejects(call('get_sales_summary', { from: '2026-10-31', to: '2026-10-01' }), /from 以降/);
});

test('get_monthly_trend: 今月は途中なので平均から除く', async () => {
    const t = await call('get_monthly_trend', { months: 3 });
    assert.equal(t.months.length, 3);
    const cur = t.months[t.months.length - 1];
    assert.equal(cur.partial, true);
    assert.ok(!t.averages.monthsUsed.includes(cur.month));
    const used = t.months.filter(m => t.averages.monthsUsed.includes(m.month));
    if (used.length) assert.equal(t.averages.sales, Math.round(used.reduce((a, m) => a + m.sales, 0) / used.length));
});

// ---- 目標の入力 ----
test('set_monthly_goals: 画面と同じ形で保存。書かなかった項目は残り、0 の項目は消える', async () => {
    const info = await call('get_salon_info', {});
    const staff = info.staff[0];
    const shop = info.shops[0];
    const r1 = await call('set_monthly_goals', { goals: [
        { month: '2027-01', target: 'staff', name: String(staff.id), sales: 800000, new_visits: 18 },
        { month: '2027-01', target: 'shop', name: shop.name, sales: 4500000 },
        { month: '2027-01', target: 'all', next_bookings: 600 },
    ] });
    assert.equal(r1.saved, 3);
    assert.deepEqual(kv()['vie:goals']['2027-01'], {
        [`staff:${staff.id}`]: { sales: 800000, newVisits: 18 },
        [`shop:${shop.id}`]: { sales: 4500000 },
        all: { nextBookings: 600 },
    });
    const r2 = await call('set_monthly_goals', { goals: [{ month: '2027-01', target: 'staff', name: String(staff.id), next_bookings: 40, new_visits: 0 }] });
    assert.deepEqual(r2.results[0].before, { sales: 800000, newVisits: 18 });
    assert.deepEqual(kv()['vie:goals']['2027-01'][`staff:${staff.id}`], { sales: 800000, nextBookings: 40 });
});

test('set_monthly_goals: 不正な入力は保存しない（月・対象・数値）', async () => {
    const before = JSON.stringify(kv()['vie:goals']);
    await assert.rejects(call('set_monthly_goals', { goals: [{ month: '2027-13', target: 'all', sales: 1 }] }), /YYYY-MM/);
    await assert.rejects(call('set_monthly_goals', { goals: [{ month: '2027-01', target: 'staff', sales: 1 }] }), /name/);
    await assert.rejects(call('set_monthly_goals', { goals: [{ month: '2027-01', target: 'all' }] }), /どれか/);
    await assert.rejects(call('set_monthly_goals', { goals: [{ month: '2027-01', target: 'all', sales: -5 }] }), /0以上/);
    await assert.rejects(call('set_monthly_goals', { goals: [] }), /1〜60/);
    assert.equal(JSON.stringify(kv()['vie:goals']), before);
});

test('get_goal_progress: 目標・実績・達成率。店舗の目標がなければ所属スタッフの目標の合計', async () => {
    const info = await call('get_salon_info', {});
    const shop = info.shops[0];
    const shopStaff = info.staff.filter(s => s.shop === shop.name);
    await call('set_monthly_goals', { goals: shopStaff.slice(0, 2).map(s => ({ month: '2027-02', target: 'staff', name: String(s.id), sales: 500000 })) });
    const g = await call('get_goal_progress', { month: '2027-02', shop: shop.name });
    assert.equal(g.goal.sales, 500000 * Math.min(2, shopStaff.length));
    assert.equal(g.goal.source, '所属スタッフの目標の合計');
    assert.equal(g.goalsSetForMonth.length, Math.min(2, shopStaff.length));
});

test('get_payroll: 旧ルールの月は計算しない', async () => {
    await assert.rejects(call('get_payroll', { month: '2026-10' }), /旧ルール/);
});

test('目標の保存ルールは画面の API と共通（スタッフは他人の目標を変えられない）', () => {
    assert.throws(() => goalsCore.applyGoalsPatch({}, { '2027-01': { 'staff:1': { sales: 1 } } }, { role: 'staff', staffId: 2 }));
    const g = {};
    goalsCore.applyGoalsPatch(g, { '2027-01': { all: { sales: '100' } } }, { role: 'admin' });
    assert.deepEqual(g, { '2027-01': { all: { sales: 100 } } });
});

test('名前の解決: 空白や大文字小文字の違いは無視、ID が優先', () => {
    const { resolveOne } = tools._internal;
    const items = [{ id: 1, name: '枝松 希生' }, { id: 2, name: '國井 風鈴' }, { id: 12, name: 'Kanon' }];
    assert.equal(resolveOne('スタッフ', items, '枝松希生').id, 1);
    assert.equal(resolveOne('スタッフ', items, 'kanon').id, 12);
    assert.equal(resolveOne('スタッフ', items, '12').id, 12);
    assert.equal(resolveOne('スタッフ', items, ''), null);
    assert.throws(() => resolveOne('スタッフ', items, '山田'), /見つかりません/);
});
