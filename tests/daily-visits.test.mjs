// 日報入力の来店数（次回予約の分母）が古いまま残らないことのテスト（実行: npm test）
// SalonOne の来店数は会計が済んだお客様だけを数えるため、今日の分は会計が進むと増える。
//   - サーバー: 今日1日だけの売上集計はキャッシュを短く（60秒）
//   - 画面: apiGetCached の fresh で取り直した値がキャッシュを置き換える（保存前の取り直しのあと、古い値に戻らない）
// SalonOne にはつながない（キーを外し、fetch は差し替える）。

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';

delete process.env.SALONONE_API_KEY;

const require = createRequire(import.meta.url);
const { ttlSeconds, jstToday } = require('../api/_lib/salonone.js');

test('今日（日本時間）の日付: UTC の 15:00 以降は翌日', () => {
    assert.equal(jstToday(Date.parse('2026-12-09T09:18:00Z')), '2026-12-09');
    assert.equal(jstToday(Date.parse('2026-12-09T14:59:59Z')), '2026-12-09');
    assert.equal(jstToday(Date.parse('2026-12-09T15:00:00Z')), '2026-12-10');
});

test('サーバーのキャッシュ: 今日1日だけの売上集計は60秒、それ以外はこれまでどおり', () => {
    const now = Date.parse('2026-12-09T09:18:00Z'); // 日本時間 18:18
    assert.equal(ttlSeconds('sales/summary', { from: '2026-12-09', to: '2026-12-09', shop_id: 352 }, now), 60);
    assert.equal(ttlSeconds('sales/summary', { from: '2026-12-09', to: '2026-12-09' }, now), 60);
    // 過去の日・月の集計・ほかのデータは変えない
    assert.equal(ttlSeconds('sales/summary', { from: '2026-12-08', to: '2026-12-08' }, now), 300);
    assert.equal(ttlSeconds('sales/summary', { from: '2026-12-01', to: '2026-12-31' }, now), 300);
    assert.equal(ttlSeconds('staffs', {}, now), 3600);
    assert.equal(ttlSeconds('appointments', { from: '2026-12-09', to: '2026-12-09' }, now), 300);
});

test('画面のキャッシュ: fresh で取り直した値がキャッシュを置き換える', async () => {
    let repeat = 1;
    let calls = 0;
    globalThis.location = { origin: 'http://localhost' };
    globalThis.fetch = async () => {
        calls++;
        const body = { by_staff: [{ staff_id: 293, new_visit_count: 1, repeat_visit_count: repeat }] };
        return { ok: true, status: 200, json: async () => body };
    };
    const { apiGetCached, clearApiCache } = await import('../assets/js/core/api.js');
    clearApiCache();
    const params = { from: '2026-12-09', to: '2026-12-09', shop_id: 352 };
    const repOf = s => s.by_staff[0].repeat_visit_count;

    assert.equal(repOf(await apiGetCached('sales/summary', params, 60000)), 1);
    repeat = 2; // 2人目の会計が済んだ
    assert.equal(repOf(await apiGetCached('sales/summary', params, 60000)), 1, '期限内はキャッシュ');
    assert.equal(calls, 1);
    assert.equal(repOf(await apiGetCached('sales/summary', params, 60000, { fresh: true })), 2, 'fresh は取り直す');
    assert.equal(calls, 2);
    assert.equal(repOf(await apiGetCached('sales/summary', params, 60000)), 2, '取り直したあとは新しい値（古い値に戻らない）');
    assert.equal(calls, 2);
    clearApiCache();
});
