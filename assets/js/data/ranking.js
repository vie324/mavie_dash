// スタッフのランキング（/api/data/sales/ranking）。サマリーのランキングとマイ成績の「全店舗での順位」で共通
//   cross = true: 全店舗のスタッフで並べる（店長・スタッフも見られる。スタッフには上位3名と本人の順位だけ返る）
//   cross = false: 表示中の店舗のスタッフで並べる
// 順位・物販の決め方はサーバー（api/_lib/ranking.js）。売上の基準（設定タブ）と表示期間は画面と同じものを渡す。

import { apiGetCached } from '../core/api.js';
import { currentShopId, isLocked } from '../core/state.js';
import { prevRange } from '../core/format.js';
import { currentRange, salesBasis } from './salonone.js';

const TTL = 120000; // 自動更新（5分）のたびに取り直せるよう短め。更新ボタンでも消える

export function rankingParams({ cross }) {
    const range = currentRange();
    const prev = prevRange(range);
    const params = { from: range.from, to: range.to, prev_from: prev.from, prev_to: prev.to, basis: salesBasis(), scope: cross ? 'all' : 'shop' };
    // 店長・スタッフの店舗はサーバーが決める
    if (!cross && !isLocked() && currentShopId() !== 'all') params.shop_id = currentShopId();
    return params;
}

export function loadRanking({ cross }) {
    return apiGetCached('sales/ranking', rankingParams({ cross }), TTL);
}

/** あるスタッフの順位（スタッフ本人は me、ほかの役割は一覧から探す）→ {rank, value, count} | null */
export function rankOf(data, metricKey, staffId) {
    const m = data?.metrics?.[metricKey];
    if (!m) return null;
    const row = m.rows.find(r => String(r.staff_id) === String(staffId));
    const hit = row || (m.me ? m.me : null);
    return hit ? { rank: hit.rank, value: hit.value, count: m.count } : null;
}
