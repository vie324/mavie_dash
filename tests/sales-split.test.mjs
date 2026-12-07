// 売上の施術・物販の内訳と、スタッフのランキング（店舗内 / 全店舗）のテスト（実行: npm test）
// 本番の Supabase・SalonOne には絶対につながらないよう、最初に接続の設定を外し、
// SalonOne はデモデータ・保存は一時ファイル（DEV_KV_FILE）で動かす。

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { mkdtempSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

for (const k of ['SALONONE_API_KEY', 'SUPABASE_URL', 'SUPABASE_SERVICE_ROLE_KEY', 'SUPABASE_SERVICE_KEY', 'KV_REST_API_URL', 'KV_REST_API_TOKEN', 'UPSTASH_REDIS_REST_URL', 'UPSTASH_REDIS_REST_TOKEN',
    'ADMIN_PASSWORD', 'MANAGER_PASSWORD', 'STORE_PASSWORDS', 'STAFF_PASSWORDS']) delete process.env[k];
const KV_FILE = join(mkdtempSync(join(tmpdir(), 'vie-split-test-')), 'kv.json');
writeFileSync(KV_FILE, '{}');
process.env.DEV_KV_FILE = KV_FILE;
process.env.DEV_SERVER = '1';

const require = createRequire(import.meta.url);
const { buildRanking, splitAmounts: serverSplit, monthsBetween } = require('../api/_lib/ranking.js');
const dataHandler = require('../api/_lib/data-handler.js');
const login = require('../api/auth/login.js');
const { kvSet } = require('../api/_lib/kv.js');

const { splitAmounts, summarySplit, staffSplit } = await import('../assets/js/data/split.js');
const { state } = await import('../assets/js/core/state.js');

// ---- 施術・物販の分け方 ----

test('物販: 1ヶ月は SalonOne の物販があればそれ、無ければ手入力（給与計算と同じ）', () => {
    for (const split of [splitAmounts, serverSplit]) {
        assert.deepEqual(split({ total: 100000, api: 8000, manual: 5000, singleMonth: true }), { total: 100000, retail: 8000, service: 92000, source: 'salonone' });
        assert.deepEqual(split({ total: 100000, api: 0, manual: 5000, singleMonth: true }), { total: 100000, retail: 5000, service: 95000, source: 'manual' });
        assert.deepEqual(split({ total: 100000, api: 0, manual: 0, singleMonth: true }), { total: 100000, retail: 0, service: 100000, source: 'none' });
    }
});

test('物販: 複数月は SalonOne の物販 + 手入力。物販は合計を超えない', () => {
    for (const split of [splitAmounts, serverSplit]) {
        assert.deepEqual(split({ total: 300000, api: 3749, manual: 5280, singleMonth: false }), { total: 300000, retail: 9029, service: 290971, source: 'mixed' });
        assert.deepEqual(split({ total: 4000, api: 0, manual: 5000, singleMonth: true }), { total: 4000, retail: 4000, service: 0, source: 'manual' });
        // 返金で売上がマイナスの月: 物販は 0、施術 = 合計
        assert.deepEqual(split({ total: -2000, api: 0, manual: 5000, singleMonth: true }), { total: -2000, retail: 0, service: -2000, source: 'manual' });
    }
});

test('monthsBetween: 期間に含まれる月', () => {
    assert.deepEqual(monthsBetween('2026-11-01', '2027-01-31'), ['2026-11', '2026-12', '2027-01']);
    assert.deepEqual(monthsBetween('2026-12-01', '2026-12-31'), ['2026-12']);
});

// ---- 画面の内訳（data/split.js）: 店舗・スタッフ・全体 ----

function seedClient() {
    state.masters.staffs = [
        { id: 1, shop_id: 10, name: 'A' },
        { id: 2, shop_id: 10, name: 'B' },
        { id: 3, shop_id: 20, name: 'C' },
    ];
    state.data.manual = {
        '2026-11': { daily: {}, monthly: { 2: { productSales: 6000 }, 3: { productSales: 4000 } }, adCosts: {}, recon: {} },
    };
}

const SUMMARY = {
    digest_sales: 500000, gross_sales: 510000, product_sales: 9000,
    by_staff: [
        { staff_id: 1, staff_name: 'A', digest_sales: 200000, product_sales: 7000 },
        { staff_id: 2, staff_name: 'B', digest_sales: 150000, product_sales: 0 },
        { staff_id: 3, staff_name: 'C', digest_sales: 140000, product_sales: 0 },
    ],
};

test('画面の内訳: 全体 = スタッフ別の物販 + 担当なしの SalonOne の物販', () => {
    seedClient();
    const s = summarySplit(SUMMARY, { months: ['2026-11'], shopId: 'all', staffId: 'all' });
    // 物販 = 7000(A: SalonOne) + 6000(B: 手入力) + 4000(C: 手入力) + 2000(担当なし: 9000 − 7000)
    assert.deepEqual(s, { total: 500000, retail: 19000, service: 481000, source: 'mixed' });
});

test('画面の内訳: 店舗を選んでいるときは、その店舗に所属するスタッフの手入力だけ数える', () => {
    seedClient();
    // 店舗10の集計に、店舗20のスタッフ C がヘルプで入っていた場合でも C の手入力は数えない
    const s = summarySplit(SUMMARY, { months: ['2026-11'], shopId: 10, staffId: 'all' });
    assert.equal(s.retail, 7000 + 6000 + 2000);
    assert.equal(staffSplit(SUMMARY.by_staff[2], { months: ['2026-11'], shopId: 10 }).retail, 0);
    assert.equal(staffSplit(SUMMARY.by_staff[2], { months: ['2026-11'], shopId: 20 }).retail, 4000);
});

test('画面の内訳: スタッフを選んでいるときはその人の分', () => {
    seedClient();
    assert.deepEqual(summarySplit(SUMMARY, { months: ['2026-11'], shopId: 'all', staffId: 2 }), { total: 150000, retail: 6000, service: 144000, source: 'manual' });
    // 集計に行がないスタッフは 0
    assert.deepEqual(summarySplit(SUMMARY, { months: ['2026-11'], shopId: 'all', staffId: 99 }), { total: 0, retail: 0, service: 0, source: 'none' });
});

// ---- ランキング（api/_lib/ranking.js）----

const STAFFS = [{ id: 1, shop_id: 10 }, { id: 2, shop_id: 10 }, { id: 3, shop_id: 20 }, { id: 4, shop_id: 20 }, { id: 5, shop_id: 20 }];
const SHOPS = [{ id: 10, name: '千葉店' }, { id: 20, name: '本厚木店' }];
const RANK_SUMMARY = {
    by_staff: [
        { staff_id: 1, staff_name: 'A', digest_sales: 300000, gross_sales: 100000, product_sales: 0, new_visit_count: 5, repeat_visit_count: 25 },
        { staff_id: 2, staff_name: 'B', digest_sales: 250000, gross_sales: 400000, product_sales: 12000, new_visit_count: 8, repeat_visit_count: 17 },
        { staff_id: 3, staff_name: 'C', digest_sales: 280000, gross_sales: 280000, product_sales: 0, new_visit_count: 8, repeat_visit_count: 20 },
        { staff_id: 4, staff_name: 'D', digest_sales: 90000, gross_sales: 90000, product_sales: 0, new_visit_count: 2, repeat_visit_count: 8 },
        { staff_id: 5, staff_name: 'E（休職中）', digest_sales: 0, gross_sales: 0, product_sales: 0, new_visit_count: 0, repeat_visit_count: 0 },
        { staff_id: null, staff_name: '担当なし', digest_sales: 5000 },
    ],
};
const PREV_SUMMARY = {
    by_staff: [
        { staff_id: 1, digest_sales: 200000, new_visit_count: 3, repeat_visit_count: 20 },
        { staff_id: 2, digest_sales: 260000, new_visit_count: 9, repeat_visit_count: 20 },
        { staff_id: 4, digest_sales: 50000, new_visit_count: 1, repeat_visit_count: 5 },
    ],
};
const MANUAL = { '2026-11': { 1: { productSales: 20000 }, 3: { productSales: 15000 } } };

function rank(opts = {}) {
    return buildRanking({ summary: RANK_SUMMARY, prevSummary: PREV_SUMMARY, staffs: STAFFS, shops: SHOPS, manualByMonth: MANUAL, months: ['2026-11'], basis: 'digest', shopId: null, viewer: { role: 'admin' }, ...opts });
}

test('ランキング（全店舗）: 店舗名つきで売上順。休職中・担当なしは並べない。前期間の順位と NEW', () => {
    const r = rank();
    assert.equal(r.scope, 'all');
    assert.equal(r.count, 4);
    assert.deepEqual(r.metrics.total.rows.map(x => [x.rank, x.staff_name, x.shop_name, x.value, x.prevRank]), [
        [1, 'A', '千葉店', 300000, 2],
        [2, 'C', '本厚木店', 280000, null],
        [3, 'B', '千葉店', 250000, 1],
        [4, 'D', '本厚木店', 90000, 3],
    ]);
});

test('ランキング: 施術・物販（物販は SalonOne か手入力。0 の人は物販ランキングに出さない）', () => {
    const r = rank();
    assert.deepEqual(r.metrics.retail.rows.map(x => [x.staff_name, x.value]), [['A', 20000], ['C', 15000], ['B', 12000]]);
    assert.equal(r.metrics.retail.count, 3);
    assert.deepEqual(r.metrics.service.rows.map(x => [x.staff_name, x.value]), [['A', 280000], ['C', 265000], ['B', 238000], ['D', 90000]]);
    // 施術・物販・客単価には前期間の順位を付けない
    assert.equal(r.metrics.service.rows[0].prevRank, undefined);
    assert.equal(r.retailSource, 'mixed');
});

test('ランキング: 同じ値は同じ順位（新規来店 8名が2人）', () => {
    const r = rank();
    assert.deepEqual(r.metrics.new.rows.map(x => [x.rank, x.staff_name, x.value]), [[1, 'C', 8], [1, 'B', 8], [3, 'A', 5], [4, 'D', 2]]);
});

test('ランキング（店舗内）: 手入力の物販はその店舗に所属するスタッフの分だけ', () => {
    const r = rank({ shopId: 10 });
    assert.equal(r.scope, 'shop');
    const retail = Object.fromEntries(r.metrics.retail.rows.map(x => [x.staff_name, x.value]));
    assert.equal(retail.A, 20000);
    assert.equal(retail.C, undefined, '店舗20のスタッフの手入力は店舗10のランキングに数えない');
});

test('ランキング: 売上の基準（粗売上）で並べ替わる', () => {
    const r = rank({ basis: 'gross' });
    assert.deepEqual(r.metrics.total.rows.map(x => x.staff_name), ['B', 'C', 'A', 'D']);
});

test('ランキング: スタッフには上位3名と本人の順位だけ', () => {
    const r = rank({ viewer: { role: 'staff', staffId: 4 } });
    assert.equal(r.limited, true);
    for (const m of Object.values(r.metrics)) assert.ok(m.rows.length <= 3);
    assert.deepEqual(r.metrics.total.me, { rank: 4, value: 90000, prevRank: 3 });
    assert.equal(r.metrics.total.count, 4);
    // 物販の記録がない本人は物販ランキングの順位なし
    assert.equal(r.metrics.retail.me, null);
});

// ---- /api/data/sales/ranking（ログイン → 呼び出し。デモデータ）----

function fakeRes() {
    return { statusCode: 200, headers: {}, data: '', setHeader(k, v) { this.headers[k.toLowerCase()] = v; }, end(d = '') { this.data = d; } };
}

async function cookieFor(body) {
    const res = fakeRes();
    await login({ method: 'POST', headers: {}, body }, res);
    assert.equal(res.statusCode, 200, res.data);
    return String(res.headers['set-cookie']).split(';')[0];
}

async function getRanking(cookie, query) {
    const res = fakeRes();
    await dataHandler({ method: 'GET', url: `/api/data/sales/ranking?${query}`, headers: { cookie }, query: { path: 'sales/ranking' } }, res);
    return { status: res.statusCode, body: JSON.parse(res.data) };
}

const Q = 'from=2026-11-01&to=2026-11-30&prev_from=2026-10-01&prev_to=2026-10-31';

test('API: 店長は全店舗のランキングを見られる。店舗内は自店舗に固定（他店舗の shop_id は無視）', async () => {
    const cookie = await cookieFor({ store: '101' });
    const all = await getRanking(cookie, `${Q}&scope=all`);
    assert.equal(all.status, 200);
    assert.equal(all.body.scope, 'all');
    const shops = new Set(all.body.metrics.total.rows.map(r => r.shop_name));
    assert.ok(shops.size > 1, '複数店舗のスタッフが並ぶ');
    const own = await getRanking(cookie, `${Q}&scope=shop&shop_id=102`);
    assert.equal(own.body.shop_id, 101);
    assert.ok(own.body.metrics.total.rows.every(r => r.shop_id === 101));
});

test('API: スタッフは全店舗の上位3名と自分の順位（物販の手入力が保存されていても読める）', async () => {
    await kvSet('vie:manual:2026-11', { daily: {}, monthly: { 1009: { productSales: 1 } }, adCosts: {}, recon: {} });
    const cookie = await cookieFor({ store: '101', staff: '1003' });
    const { status, body } = await getRanking(cookie, `${Q}&scope=all`);
    assert.equal(status, 200);
    assert.equal(body.limited, true);
    for (const m of Object.values(body.metrics)) assert.ok(m.rows.length <= 3);
    assert.ok(body.metrics.total.me && body.metrics.total.me.rank >= 1);
    assert.ok(body.count > 3);
});

test('API: 期間の指定が無いと 400', async () => {
    const cookie = await cookieFor({ mode: 'admin' });
    const { status } = await getRanking(cookie, 'scope=all');
    assert.equal(status, 400);
});
