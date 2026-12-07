// スタッフのランキング（店舗内 / 全店舗）と、売上の施術・物販の内訳
// GET /api/data/sales/ranking（api/_lib/data-handler.js）から使う。ここは計算だけ（通信なし・テスト用に公開）。
//
// 売上の内訳（画面の assets/js/data/split.js の splitAmounts と同じ規則）:
//   合計 = 売上（設定タブの「売上の基準」。既定は会計済み売上）
//   物販 = SalonOne の物販売上（by_staff の product_sales）。SalonOne に物販が無いときは日報入力タブの「物販売上（月次）」の手入力
//          1ヶ月なら給与計算（payroll/calc.js の salesForPayroll）と同じく「SalonOne に物販があればそれ、無ければ手入力」
//          複数月は月ごとの SalonOne の物販が分からないため「SalonOne の物販 + 手入力」（手入力は SalonOne に物販が無い月だけ入れる運用）
//   施術 = 合計 − 物販（物販は合計を超えない）
//   手入力の物販はスタッフの所属店舗の売上として数える（店舗内のランキングでは、その店舗に所属するスタッフの分だけ）
//
// 全店舗のランキングは店長・スタッフも見られる。スタッフには各ランキングの上位3名と本人の順位だけを返す
// （画面のスタッフ向けの表示と同じ範囲。ほかのスタッフの数字をそれ以上は渡さない）。

'use strict';

const BASIS_FIELDS = { digest: 'digest_sales', gross: 'gross_sales', consumed: 'consumed_sales' };
const STAFF_ROLE_LIMIT = 3;

function n(v) {
    const x = Number(v);
    return isFinite(x) ? x : 0;
}

/** 'YYYY-MM-DD' の範囲に含まれる月 → ['YYYY-MM', ...]（最大24ヶ月） */
function monthsBetween(from, to) {
    const out = [];
    let [y, m] = String(from).slice(0, 7).split('-').map(Number);
    const [ty, tm] = String(to).slice(0, 7).split('-').map(Number);
    while ((y < ty || (y === ty && m <= tm)) && out.length < 24) {
        out.push(`${y}-${String(m).padStart(2, '0')}`);
        if (++m > 12) { m = 1; y++; }
    }
    return out;
}

/**
 * 売上を施術・物販に分ける
 * @param {object} p
 * @param {number} p.total        売上（合計）
 * @param {number} [p.api]        SalonOne の物販売上
 * @param {number} [p.manual]     日報入力の物販売上（手入力・対象の月の合計）
 * @param {boolean} [p.singleMonth] 1ヶ月の集計か
 * @returns {{total:number, retail:number, service:number, source:'salonone'|'manual'|'mixed'|'none'}}
 */
function splitAmounts({ total, api = 0, manual = 0, singleMonth = true }) {
    const t = Math.round(n(total));
    const a = Math.max(0, n(api));
    const m = Math.max(0, n(manual));
    const raw = singleMonth ? (a > 0 ? a : m) : a + m;
    const retail = Math.min(Math.round(raw), Math.max(0, t));
    const source = a > 0 && m > 0 && !singleMonth ? 'mixed' : a > 0 ? 'salonone' : m > 0 ? 'manual' : 'none';
    return { total: t, retail, service: t - retail, source };
}

// ランキングの種類: total = 売上（合計）/ service = 施術売上 / retail = 物販売上 / new = 新規来店 / unit = 客単価
// prev: 前期間の順位（順位の上下バッジ）を出すか。positiveOnly: 0 の人は並べない
const METRICS = {
    total: { value: r => r.total, prev: true },
    service: { value: r => r.service },
    retail: { value: r => r.retail, positiveOnly: true },
    new: { value: r => r.newVisits, prev: true },
    unit: { value: r => r.unitPrice, positiveOnly: true },
};

/** 値の大きい順に並べて順位をつける（同じ値は同じ順位: 1, 2, 2, 4） */
function ranked(rows, valueOf, positiveOnly) {
    const list = rows
        .map(r => ({ r, v: valueOf(r) }))
        .filter(x => !positiveOnly || x.v > 0)
        .sort((a, b) => b.v - a.v || b.r.total - a.r.total || String(a.r.staff_id).localeCompare(String(b.r.staff_id)));
    let lastV = null, lastRank = 0;
    return list.map((x, i) => {
        const rank = x.v === lastV ? lastRank : i + 1;
        lastV = x.v;
        lastRank = rank;
        return { ...x, rank };
    });
}

const hasStaffId = r => r && r.staff_id !== null && r.staff_id !== undefined && r.staff_id !== '';

/**
 * ランキングを作る
 * @param {object} p
 * @param {object} p.summary          正規化済みの sales/summary（by_staff を使う）
 * @param {object} [p.prevSummary]    前期間の sales/summary（順位の上下に使う。無ければバッジなし）
 * @param {Array}  [p.staffs]         SalonOne のスタッフ一覧（id → 所属店舗）
 * @param {Array}  [p.shops]          SalonOne の店舗一覧（id → 店舗名）
 * @param {object} [p.manualByMonth]  {'YYYY-MM': {"<staffId>": {productSales}}}（日報入力の物販）
 * @param {string[]} [p.months]       集計する月
 * @param {string} [p.basis]          売上の基準 digest | gross | consumed
 * @param {string|number|null} [p.shopId] 店舗内のランキングなら店舗ID、全店舗なら null
 * @param {{role?:string, staffId?:string|number|null}} [p.viewer]
 */
function buildRanking({ summary, prevSummary = null, staffs = [], shops = [], manualByMonth = {}, months = [], basis = 'digest', shopId = null, viewer = {} }) {
    const field = BASIS_FIELDS[basis] || BASIS_FIELDS.digest;
    const salesOf = r => (r[field] !== undefined && r[field] !== null ? n(r[field]) : n(r.gross_sales));
    const homeShop = new Map((staffs || []).map(s => [String(s.id), s.shop_id ?? null]));
    const shopNames = new Map((shops || []).map(s => [String(s.id), s.name || '']));
    const single = months.length <= 1;
    const manualOf = id => months.reduce((a, m) => a + Math.max(0, n(manualByMonth[m]?.[id]?.productSales)), 0);

    const toRow = r => {
        const id = String(r.staff_id);
        const home = homeShop.has(id) ? homeShop.get(id) : null;
        const countsManual = shopId === null || shopId === undefined || (home !== null && String(home) === String(shopId));
        const s = splitAmounts({ total: salesOf(r), api: r.product_sales, manual: countsManual ? manualOf(id) : 0, singleMonth: single });
        const newVisits = n(r.new_visit_count);
        const visits = newVisits + n(r.repeat_visit_count);
        return {
            staff_id: r.staff_id,
            staff_name: r.staff_name || '',
            shop_id: home,
            shop_name: home !== null ? (shopNames.get(String(home)) || '') : '',
            total: s.total,
            service: s.service,
            retail: s.retail,
            retailSource: s.source,
            newVisits,
            visits,
            unitPrice: visits > 0 ? Math.round(s.total / visits) : 0,
        };
    };
    // 期間内に売上も来店もないスタッフ（休職中・退職者など）は並べない
    const active = r => r.total !== 0 || r.visits > 0;
    const rows = (summary?.by_staff || []).filter(hasStaffId).map(toRow).filter(active);
    const prevRows = prevSummary
        ? (prevSummary.by_staff || []).filter(hasStaffId).map(r => {
            const newVisits = n(r.new_visit_count);
            return { staff_id: r.staff_id, total: salesOf(r), newVisits, visits: newVisits + n(r.repeat_visit_count) };
        }).filter(active)
        : null;

    const isStaff = viewer.role === 'staff';
    const viewerId = viewer.staffId !== undefined && viewer.staffId !== null ? String(viewer.staffId) : null;
    const metrics = {};
    for (const [key, def] of Object.entries(METRICS)) {
        const list = ranked(rows, def.value, def.positiveOnly);
        let prevRank = null;
        if (def.prev && prevRows) {
            prevRank = new Map(ranked(prevRows, def.value, def.positiveOnly).map(x => [String(x.r.staff_id), x.rank]));
        }
        const out = list.map(x => {
            const row = {
                rank: x.rank,
                staff_id: x.r.staff_id,
                staff_name: x.r.staff_name,
                shop_id: x.r.shop_id,
                shop_name: x.r.shop_name,
                value: x.v,
            };
            // null = 前期間に記録なし（NEW）。前期間のデータが無い・順位の上下を出さない種類は項目なし
            if (prevRank) row.prevRank = prevRank.get(String(x.r.staff_id)) ?? null;
            return row;
        });
        const mine = viewerId ? out.find(r => String(r.staff_id) === viewerId) : null;
        metrics[key] = {
            count: out.length,
            rows: isStaff ? out.slice(0, STAFF_ROLE_LIMIT) : out,
            me: mine ? { rank: mine.rank, value: mine.value, ...(mine.prevRank !== undefined ? { prevRank: mine.prevRank } : {}) } : null,
        };
    }

    const sources = new Set(rows.map(r => r.retailSource).filter(s => s !== 'none'));
    return {
        scope: shopId === null || shopId === undefined ? 'all' : 'shop',
        shop_id: shopId === null || shopId === undefined ? null : Number(shopId),
        basis: BASIS_FIELDS[basis] ? basis : 'digest',
        months,
        count: rows.length,
        limited: isStaff,
        retailSource: sources.size > 1 ? 'mixed' : ([...sources][0] || 'none'),
        metrics,
    };
}

module.exports = { buildRanking, splitAmounts, monthsBetween, BASIS_FIELDS, STAFF_ROLE_LIMIT };
