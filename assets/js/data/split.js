// 売上の内訳: 施術売上 / 物販売上 / 合計（施術＋物販）
//   合計 = 売上（設定タブの「売上の基準」。既定は会計済み売上）
//   物販 = SalonOne の物販売上（by_staff の product_sales）。SalonOne に物販が無いときは日報入力タブの「物販売上（月次）」の手入力
//          1ヶ月の表示は給与計算（payroll/calc.js の salesForPayroll）と同じく「SalonOne に物販があればそれ、無ければ手入力」。
//          複数月の表示は月ごとの SalonOne の物販が分からないため「SalonOne の物販 + 手入力」（手入力は SalonOne に物販が無い月だけ入れる運用）
//   施術 = 合計 − 物販（物販は合計を超えない）
// SalonOne の日別（by_day）には物販が無く、手入力も月単位のため、内訳は期間・スタッフ単位で出す（日別・カレンダーは合計のみ）。
// 手入力の物販はスタッフの所属店舗の売上として数える（店舗を選んでいるときは、その店舗に所属するスタッフの分だけ）。
// サーバーのランキング（api/_lib/ranking.js の splitAmounts）も同じ規則。

import { state, currentShopId } from '../core/state.js';
import { yen, yenShort } from '../core/format.js';
import { getManual, isManualLoaded, monthsBetween } from './manual.js';
import { salesOf, currentRange } from './salonone.js';

const num = v => {
    const x = Number(v);
    return isFinite(x) ? x : 0;
};

/**
 * 売上を施術・物販に分ける（純粋関数）
 * @returns {{total:number, retail:number, service:number, source:'salonone'|'manual'|'mixed'|'none'}}
 */
export function splitAmounts({ total, api = 0, manual = 0, singleMonth = true }) {
    const t = Math.round(num(total));
    const a = Math.max(0, num(api));
    const m = Math.max(0, num(manual));
    const raw = singleMonth ? (a > 0 ? a : m) : a + m;
    const retail = Math.min(Math.round(raw), Math.max(0, t));
    const source = a > 0 && m > 0 && !singleMonth ? 'mixed' : a > 0 ? 'salonone' : m > 0 ? 'manual' : 'none';
    return { total: t, retail, service: t - retail, source };
}

/** 表示中の期間の月 → ['YYYY-MM', ...] */
export function rangeMonths(range = currentRange()) {
    return monthsBetween(range.from, range.to);
}

/** 内訳に使う手入力（日報入力の物販）がすべて読み込み済みか */
export function splitReady(months = rangeMonths()) {
    return months.every(isManualLoaded);
}

/** 日報入力の物販売上（手入力）の合計 */
export function manualRetailOf(staffId, months) {
    let sum = 0;
    for (const m of months) sum += Math.max(0, num(getManual(m).monthly?.[String(staffId)]?.productSales));
    return sum;
}

// 手入力の物販をこのスタッフの行に数えるか（店舗を選んでいるときは所属スタッフだけ）
function manualCounts(staffId, shopId) {
    if (shopId === 'all' || shopId === null || shopId === undefined) return true;
    const s = state.masters.staffs.find(x => String(x.id) === String(staffId));
    return !!s && String(s.shop_id) === String(shopId);
}

/** by_staff の1行の内訳 */
export function staffSplit(row, { months = rangeMonths(), shopId = currentShopId() } = {}) {
    const id = row?.staff_id;
    const hasId = id !== undefined && id !== null && id !== '';
    const manual = hasId && manualCounts(id, shopId) ? manualRetailOf(id, months) : 0;
    return splitAmounts({ total: salesOf(row), api: row?.product_sales, manual, singleMonth: months.length <= 1 });
}

/**
 * sales/summary 全体（またはスタッフ1人）の内訳
 * 全体の物販 = スタッフ別の物販の合計 + 担当スタッフのいない SalonOne の物販（全体の物販 − スタッフ別の合計）
 */
export function summarySplit(summary, { months = rangeMonths(), shopId = currentShopId(), staffId = 'all' } = {}) {
    if (!summary) return splitAmounts({ total: 0 });
    if (staffId !== 'all' && staffId !== null && staffId !== undefined) {
        const row = (summary.by_staff || []).find(r => String(r.staff_id) === String(staffId));
        return staffSplit(row || { staff_id: staffId }, { months, shopId });
    }
    let retail = 0, apiByStaff = 0;
    const sources = new Set();
    for (const r of summary.by_staff || []) {
        const s = staffSplit(r, { months, shopId });
        retail += s.retail;
        apiByStaff += Math.max(0, num(r.product_sales));
        if (s.source !== 'none') sources.add(s.source);
    }
    const unassigned = Math.max(0, num(summary.product_sales) - apiByStaff);
    if (unassigned > 0) sources.add('salonone');
    const total = Math.round(salesOf(summary));
    retail = Math.min(retail + unassigned, Math.max(0, total));
    return { total, retail, service: total - retail, source: sources.size > 1 ? 'mixed' : ([...sources][0] || 'none') };
}

/** 物販の出どころの説明（画面の注記用） */
export function retailSourceLabel(source) {
    return {
        salonone: 'SalonOneの物販売上',
        manual: '日報入力の物販売上（手入力）',
        mixed: 'SalonOneの物販売上 + 日報入力の手入力',
        none: '物販の記録なし',
    }[source] || '';
}

/** 「● 施術 ¥X ● 物販 ¥Y」の1行（KPIカード・マイ成績） */
export function splitInlineHtml(s, { short = false } = {}) {
    const f = short ? yenShort : yen;
    return `<span class="kpi-split-item"><span class="kpi-split-dot service"></span>施術 <b>${f(s.service)}</b></span>`
        + `<span class="kpi-split-item"><span class="kpi-split-dot retail"></span>物販 <b>${f(s.retail)}</b></span>`;
}
