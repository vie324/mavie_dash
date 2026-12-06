// Claude 連携（MCP）のツール。Claude が呼べるのは、ここに定義したものだけ。
//   見るだけ: 店舗・スタッフ / 売上・来店・客単価と平均 / 月ごとの推移 / 目標と達成状況 / 日報の集計 / 給与・インセンティブ
//   変更できる: 月次目標（set_monthly_goals）だけ
//   お客様の個人情報（顧客名・連絡先など）は扱わない。売上は SalonOne の会計済み売上（税込）。

'use strict';

const { fetchSalonOne } = require('../salonone');
const { normalizeSummary } = require('../data-handler')._internal;
const { kvAvailable, kvGet, kvUpdate } = require('../kv');
const { GOALS_KEY, applyGoalsPatch } = require('../goals-core');
const payrollLib = require('../payroll')._internal;

/** ツールの使い方の誤り（Claude にそのまま返して、直して呼び直してもらう） */
class ToolError extends Error {}

const MONTH_RE = /^\d{4}-(0[1-9]|1[0-2])$/;
const DATE_RE = /^\d{4}-(0[1-9]|1[0-2])-(0[1-9]|[12]\d|3[01])$/;
const PAYROLL_START = '2026-11';
const BASIS = 'SalonOneの会計済み売上（税込・円）';

const pad = n => String(n).padStart(2, '0');
const num = v => { const n = Number(v); return isFinite(n) ? n : 0; };
const list = raw => (Array.isArray(raw) ? raw : (raw && raw.data) || []);
const pct = (a, b) => (b > 0 ? Math.round((a / b) * 1000) / 10 : null);

function todayJst() {
    const d = new Date(Date.now() + 9 * 3600 * 1000);
    return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate(), iso: d.toISOString().slice(0, 10) };
}
function currentMonth() {
    const t = todayJst();
    return `${t.y}-${pad(t.m)}`;
}
function daysInMonth(month) {
    const [y, m] = month.split('-').map(Number);
    return new Date(Date.UTC(y, m, 0)).getUTCDate();
}
function monthRange(month) {
    return { from: `${month}-01`, to: `${month}-${pad(daysInMonth(month))}` };
}
function addMonths(month, delta) {
    const [y, m] = month.split('-').map(Number);
    const d = new Date(Date.UTC(y, m - 1 + delta, 1));
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}`;
}
function checkMonth(month, name = 'month') {
    if (!MONTH_RE.test(String(month))) throw new ToolError(`${name} は "YYYY-MM" の形で指定してください（例: ${currentMonth()}）。受け取った値: ${month}`);
    return month;
}

// ---- 店舗・スタッフ ----
async function masters() {
    const [shopsRaw, staffRaw] = await Promise.all([fetchSalonOne('shops', {}), fetchSalonOne('staffs', {})]);
    const shops = list(shopsRaw).filter(s => !s.deleted_at).map(s => ({ id: s.id, name: s.name }));
    const staffs = list(staffRaw).filter(s => !s.deleted_at).map(s => ({ id: s.id, name: s.name, shopId: s.shop_id }));
    return { shops, staffs };
}

const norm = s => String(s || '').replace(/[\s　]/g, '').toLowerCase();

/** 名前（一部でも可）か ID から店舗・スタッフを1つに決める。見つからない・複数あるときは候補を返す */
function resolveOne(kind, items, input) {
    if (input === undefined || input === null || String(input).trim() === '') return null;
    const s = String(input).trim();
    const byId = items.find(x => String(x.id) === s);
    if (byId) return byId;
    const hits = items.filter(x => norm(x.name).includes(norm(s)));
    if (hits.length === 1) return hits[0];
    const show = arr => arr.map(x => `${x.name}（id: ${x.id}）`).join('、');
    if (!hits.length) throw new ToolError(`${kind}「${s}」が見つかりません。候補: ${show(items)}`);
    throw new ToolError(`${kind}「${s}」に当てはまるものが複数あります: ${show(hits)}。id で指定してください`);
}

// ---- SalonOne の集計 ----
async function summary(from, to, shopId) {
    const params = shopId ? { from, to, shop_id: shopId } : { from, to };
    return normalizeSummary(await fetchSalonOne('sales/summary', params));
}

function kpis(row) {
    const r = row || {};
    const sales = num(r.digest_sales);
    const newVisits = num(r.new_visit_count);
    const repeatVisits = num(r.repeat_visit_count);
    const visits = newVisits + repeatVisits;
    return {
        sales,
        visits,
        newVisits,
        repeatVisits,
        unitPrice: visits > 0 ? Math.round(sales / visits) : null,
        productSales: num(r.product_sales),
        cancels: num(r.cancel_count),
        noShows: num(r.no_show_count),
    };
}

function staffRow(sum, staffId) {
    return (sum.by_staff || []).find(r => String(r.staff_id) === String(staffId)) || {};
}

// ---- 日報（手入力）----
async function manualMonth(month) {
    return (await kvGet(`vie:manual:${month}`)) || {};
}

function reportTotals(daily) {
    const totals = {};
    for (const [key, e] of Object.entries(daily || {})) {
        const staffId = key.split(':')[1];
        const t = totals[staffId] || (totals[staffId] = { nextNew: 0, nextRepeat: 0, repeatNo: 0, blog: 0, sns: 0, reviews: 0, days: 0, src: {} });
        t.nextNew += num(e.nextNew); t.nextRepeat += num(e.nextRepeat); t.repeatNo += num(e.repeatNo);
        t.blog += num(e.blog); t.sns += num(e.sns); t.reviews += num(e.reviews);
        if (['blog', 'sns', 'reviews', 'nextNew', 'nextRepeat', 'repeatNo'].some(f => e[f] !== undefined && e[f] !== null)) t.days++;
        for (const [src, v] of Object.entries(e.src || {})) t.src[src] = (t.src[src] || 0) + num(v && v.n);
    }
    return totals;
}

// ---- 目標（画面の getGoal と同じ考え方: 店舗・全体は明示の目標がなければ下の合計）----
function goalFor(monthGoals, scope, m) {
    const g = monthGoals || {};
    const pick = v => (v ? { sales: v.sales ?? null, newVisits: v.newVisits ?? null, nextBookings: v.nextBookings ?? null } : null);
    const sumOf = arr => {
        const valid = arr.filter(Boolean);
        if (!valid.length) return null;
        const out = { sales: 0, newVisits: 0, nextBookings: 0 };
        for (const v of valid) for (const k of Object.keys(out)) out[k] += num(v[k]);
        for (const k of Object.keys(out)) if (!out[k]) out[k] = null;
        return out;
    };
    if (scope.type === 'staff') {
        const v = pick(g[`staff:${scope.id}`]);
        return v ? { ...v, source: 'スタッフの目標' } : null;
    }
    if (scope.type === 'shop') {
        const v = pick(g[`shop:${scope.id}`]);
        if (v) return { ...v, source: '店舗の目標' };
        const s = sumOf(m.staffs.filter(x => String(x.shopId) === String(scope.id)).map(x => pick(g[`staff:${x.id}`])));
        return s ? { ...s, source: '所属スタッフの目標の合計' } : null;
    }
    const v = pick(g.all);
    if (v) return { ...v, source: '全体の目標' };
    const s = sumOf(m.shops.map(sh => goalFor(g, { type: 'shop', id: sh.id }, m)));
    return s ? { ...s, source: '各店舗の目標の合計' } : null;
}

function scopeOf(m, { shop, staff }) {
    const staffObj = resolveOne('スタッフ', m.staffs, staff);
    if (staffObj) return { type: 'staff', id: staffObj.id, label: staffObj.name, staffIds: [String(staffObj.id)] };
    const shopObj = resolveOne('店舗', m.shops, shop);
    if (shopObj) {
        return { type: 'shop', id: shopObj.id, label: shopObj.name, staffIds: m.staffs.filter(x => String(x.shopId) === String(shopObj.id)).map(x => String(x.id)) };
    }
    return { type: 'all', id: null, label: '全店舗', staffIds: m.staffs.map(x => String(x.id)) };
}

/** スコープ（全体・店舗・スタッフ）の実績。スタッフは全店舗の合計（2店舗で働く人も漏れない） */
async function actualFor(scope, from, to) {
    if (scope.type === 'staff') return kpis(staffRow(await summary(from, to), scope.id));
    return kpis(await summary(from, to, scope.type === 'shop' ? scope.id : null));
}

// ---- 給与の計算（画面と同じ calc.js を使う。ES モジュールなので import で読む）----
async function payrollModules() {
    const [calc, config] = await Promise.all([
        import('../../../assets/js/payroll/calc.js'),
        import('../../../assets/js/payroll/config.js'),
    ]);
    return { calc, config };
}

function requireStorage() {
    if (!kvAvailable()) throw new ToolError('サーバー保存（Supabase）が未設定のため、この情報は使えません');
}

// =====================================================================
// ツールの定義
// =====================================================================

const shopProp = { type: 'string', description: '店舗の名前（一部でも可。例: "千葉"）または店舗ID。省略すると全店舗' };
const staffProp = { type: 'string', description: 'スタッフの名前（一部でも可。例: "國井"）またはスタッフID。指定するとそのスタッフだけ（全店舗の合計）' };
const monthProp = { type: 'string', pattern: '^\\d{4}-(0[1-9]|1[0-2])$', description: '対象月 "YYYY-MM"（省略すると今月）' };
const READ = { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false };

const TOOLS = [
    {
        name: 'get_salon_info',
        title: '店舗・スタッフの一覧',
        description: '店舗とスタッフの一覧（名前とID・所属店舗）、今日の日付（日本時間）、数字の定義を返します。ほかのツールで店舗・スタッフを指定する前の確認に使います。',
        inputSchema: { type: 'object', properties: {}, additionalProperties: false },
        annotations: READ,
        async run() {
            const m = await masters();
            const shopName = id => m.shops.find(s => String(s.id) === String(id))?.name || null;
            return {
                today: todayJst().iso,
                currentMonth: currentMonth(),
                shops: m.shops,
                staff: m.staffs.map(s => ({ id: s.id, name: s.name, shop: shopName(s.shopId) })),
                definitions: {
                    sales: BASIS,
                    newVisits: 'SalonOneの新規来店（延べ）',
                    unitPrice: '客単価 = 売上 ÷ 来店数',
                    nextBookings: '次回予約数 = スタッフの日報の手入力（新規 + 2回目以降）',
                    payroll: `給与・インセンティブは ${PAYROLL_START} 分からの制度のみ`,
                },
            };
        },
    },
    {
        name: 'get_sales_summary',
        title: '売上・来店・客単価の集計',
        description: '指定した期間の売上・来店数（新規/再来）・客単価・物販・キャンセルを集計します。全店・店舗ではスタッフ別の内訳、営業日（売上のあった日）あたりの平均、スタッフ1人あたりの平均も返します。期間は最長366日。',
        inputSchema: {
            type: 'object',
            properties: {
                from: { type: 'string', pattern: '^\\d{4}-\\d{2}-\\d{2}$', description: '開始日 "YYYY-MM-DD"' },
                to: { type: 'string', pattern: '^\\d{4}-\\d{2}-\\d{2}$', description: '終了日 "YYYY-MM-DD"（この日を含む）' },
                shop: shopProp,
                staff: staffProp,
            },
            required: ['from', 'to'],
            additionalProperties: false,
        },
        annotations: READ,
        async run({ from, to, shop, staff }) {
            if (!DATE_RE.test(String(from)) || !DATE_RE.test(String(to))) throw new ToolError('from / to は "YYYY-MM-DD" の形で指定してください');
            const span = (new Date(to) - new Date(from)) / 86400000;
            if (span < 0) throw new ToolError('to は from 以降の日付にしてください');
            if (span > 365) throw new ToolError('期間は最長366日です。get_monthly_trend で月ごとの推移を見られます');
            const m = await masters();
            const scope = scopeOf(m, { shop, staff });
            const out = { period: { from, to }, scope: scope.label, basis: BASIS };
            if (scope.type === 'staff') {
                out.totals = kpis(staffRow(await summary(from, to), scope.id));
                return out;
            }
            const sum = await summary(from, to, scope.type === 'shop' ? scope.id : null);
            const totals = kpis(sum);
            const businessDays = (sum.by_day || []).filter(d => num(d.digest_sales) > 0).length;
            const byStaff = (sum.by_staff || [])
                .filter(r => r.staff_id !== null && r.staff_id !== undefined && (num(r.digest_sales) > 0 || num(r.treatment_count) > 0))
                .map(r => ({ id: r.staff_id, name: r.staff_name, ...kpis(r) }))
                .sort((a, b) => b.sales - a.sales);
            const unassigned = (sum.by_staff || []).find(r => r.staff_id === null || r.staff_id === undefined);
            out.totals = totals;
            out.averages = {
                businessDays,
                salesPerBusinessDay: businessDays ? Math.round(totals.sales / businessDays) : null,
                visitsPerBusinessDay: businessDays ? Math.round((totals.visits / businessDays) * 10) / 10 : null,
                staffWithSales: byStaff.length,
                salesPerStaff: byStaff.length ? Math.round(byStaff.reduce((a, r) => a + r.sales, 0) / byStaff.length) : null,
                visitsPerStaff: byStaff.length ? Math.round((byStaff.reduce((a, r) => a + r.visits, 0) / byStaff.length) * 10) / 10 : null,
            };
            out.byStaff = byStaff;
            if (unassigned && num(unassigned.digest_sales) > 0) out.unassignedSales = num(unassigned.digest_sales);
            return out;
        },
    },
    {
        name: 'get_monthly_trend',
        title: '月ごとの推移と月平均',
        description: '月ごとの売上・来店・新規・客単価の推移と、その平均（月平均）を返します。今月は途中のため平均から除きます（partial: true）。データのない月も平均から除きます。目標を考えるときの土台に使います。',
        inputSchema: {
            type: 'object',
            properties: {
                months: { type: 'integer', minimum: 1, maximum: 24, description: '何か月分を見るか（1〜24、省略すると6）' },
                end_month: { type: 'string', pattern: '^\\d{4}-(0[1-9]|1[0-2])$', description: '最後の月 "YYYY-MM"（省略すると今月）' },
                shop: shopProp,
                staff: staffProp,
            },
            additionalProperties: false,
        },
        annotations: READ,
        async run({ months = 6, end_month, shop, staff }) {
            const n = Math.max(1, Math.min(24, Math.floor(num(months) || 6)));
            const end = end_month ? checkMonth(end_month, 'end_month') : currentMonth();
            const m = await masters();
            const scope = scopeOf(m, { shop, staff });
            const keys = Array.from({ length: n }, (_, i) => addMonths(end, i - n + 1));
            const cur = currentMonth();
            const rows = await Promise.all(keys.map(async month => {
                if (month > cur) return { month, future: true };
                const { from, to } = monthRange(month);
                const k = await actualFor(scope, from, to);
                return { month, partial: month === cur, noData: k.sales === 0 && k.visits === 0, ...k };
            }));
            const done = rows.filter(r => !r.future && !r.partial && !r.noData);
            const avg = f => (done.length ? Math.round(done.reduce((a, r) => a + r[f], 0) / done.length) : null);
            const sales = done.reduce((a, r) => a + r.sales, 0);
            const visits = done.reduce((a, r) => a + r.visits, 0);
            return {
                scope: scope.label,
                basis: BASIS,
                months: rows,
                averages: {
                    monthsUsed: done.map(r => r.month),
                    sales: avg('sales'),
                    visits: avg('visits'),
                    newVisits: avg('newVisits'),
                    repeatVisits: avg('repeatVisits'),
                    unitPrice: visits > 0 ? Math.round(sales / visits) : null,
                },
            };
        },
    },
    {
        name: 'get_goal_progress',
        title: '目標と達成状況',
        description: '月の目標（売上・新規来店・次回予約数）と実績・達成率を返します。今月なら残りの日数と、達成に必要な1日あたりの数、今のペースでの月末見込みも返します。あわせて、その月に設定されている目標の一覧（全体・店舗・スタッフ）も返します。',
        inputSchema: {
            type: 'object',
            properties: { month: monthProp, shop: shopProp, staff: staffProp },
            additionalProperties: false,
        },
        annotations: READ,
        async run({ month, shop, staff }) {
            requireStorage();
            const mon = month ? checkMonth(month) : currentMonth();
            const m = await masters();
            const scope = scopeOf(m, { shop, staff });
            const [goals, manual] = await Promise.all([kvGet(GOALS_KEY), manualMonth(mon)]);
            const monthGoals = (goals || {})[mon] || {};
            const { from, to } = monthRange(mon);
            const actual = await actualFor(scope, from, to);
            const rep = reportTotals(manual.daily);
            const nextBookings = scope.staffIds.reduce((a, id) => a + (rep[id] ? rep[id].nextNew + rep[id].nextRepeat : 0), 0);
            const goal = goalFor(monthGoals, scope, m);
            const result = {
                month: mon,
                scope: scope.label,
                basis: BASIS,
                goal,
                actual: { sales: actual.sales, newVisits: actual.newVisits, nextBookings },
                achievementPercent: goal ? {
                    sales: pct(actual.sales, goal.sales), newVisits: pct(actual.newVisits, goal.newVisits), nextBookings: pct(nextBookings, goal.nextBookings),
                } : null,
            };
            const t = todayJst();
            if (mon === currentMonth()) {
                const dim = daysInMonth(mon);
                const daysLeft = dim - t.d + 1;
                result.calendar = { today: t.iso, daysInMonth: dim, daysLeftIncludingToday: daysLeft };
                result.paceForecast = { sales: Math.round((actual.sales / t.d) * dim), newVisits: Math.round((actual.newVisits / t.d) * dim), note: '今月の経過日数あたりの実績から計算した月末の見込み' };
                if (goal) {
                    const need = (g, a) => (g ? Math.max(0, g - a) : null);
                    const perDay = v => (v === null ? null : Math.ceil(v / daysLeft));
                    const remaining = { sales: need(goal.sales, actual.sales), newVisits: need(goal.newVisits, actual.newVisits), nextBookings: need(goal.nextBookings, nextBookings) };
                    result.remaining = remaining;
                    result.perDayNeeded = { sales: perDay(remaining.sales), newVisits: perDay(remaining.newVisits), nextBookings: perDay(remaining.nextBookings) };
                }
            }
            const nameOf = key => {
                if (key === 'all') return '全体';
                const [type, id] = key.split(':');
                const items = type === 'shop' ? m.shops : m.staffs;
                return `${type === 'shop' ? '店舗' : 'スタッフ'}: ${items.find(x => String(x.id) === id)?.name || id}`;
            };
            result.goalsSetForMonth = Object.entries(monthGoals).map(([key, v]) => ({ target: nameOf(key), sales: v.sales ?? null, newVisits: v.newVisits ?? null, nextBookings: v.nextBookings ?? null }));
            return result;
        },
    },
    {
        name: 'get_daily_reports',
        title: '日報の集計',
        description: 'スタッフの日報（手入力）の月の集計を返します: 次回予約（新規・2回目以降・2回目以降で取れなかった人数）、次回予約率（分母はSalonOneの同じ月の来店数）、ブログ・SNS更新数、★5口コミ数、入力した日数、新規の次回予約の媒体別の内訳。',
        inputSchema: {
            type: 'object',
            properties: { month: monthProp, shop: shopProp, staff: staffProp },
            additionalProperties: false,
        },
        annotations: READ,
        async run({ month, shop, staff }) {
            requireStorage();
            const mon = month ? checkMonth(month) : currentMonth();
            const m = await masters();
            const scope = scopeOf(m, { shop, staff });
            const { from, to } = monthRange(mon);
            const [manual, sum, sourcesRaw] = await Promise.all([
                manualMonth(mon),
                summary(from, to),
                fetchSalonOne('visit-sources', {}).catch(() => []),
            ]);
            const rep = reportTotals(manual.daily);
            const srcName = id => (id === 'other' ? 'その他・不明' : list(sourcesRaw).find(s => String(s.id) === String(id))?.name || `媒体${id}`);
            const staffName = id => m.staffs.find(s => String(s.id) === String(id))?.name || staffRow(sum, id).staff_name || `スタッフ${id}`;
            const ids = new Set(scope.staffIds.filter(id => rep[id] || num(staffRow(sum, id).digest_sales) > 0));
            const bySource = {};
            const staffList = [...ids].map(id => {
                const r = rep[id] || { nextNew: 0, nextRepeat: 0, repeatNo: 0, blog: 0, sns: 0, reviews: 0, days: 0, src: {} };
                const k = kpis(staffRow(sum, id));
                for (const [src, n] of Object.entries(r.src)) bySource[srcName(src)] = (bySource[srcName(src)] || 0) + n;
                return {
                    id: Number(id), name: staffName(id), daysEntered: r.days,
                    nextBookingsNew: r.nextNew, nextBookingsRepeat: r.nextRepeat, repeatNotBooked: r.repeatNo,
                    newVisits: k.newVisits, repeatVisits: k.repeatVisits,
                    nextBookingRateNewPercent: pct(r.nextNew, k.newVisits), nextBookingRateRepeatPercent: pct(r.nextRepeat, k.repeatVisits),
                    blogPosts: r.blog, snsPosts: r.sns, fiveStarReviews: r.reviews,
                };
            }).sort((a, b) => a.name.localeCompare(b.name, 'ja'));
            const total = f => staffList.reduce((a, r) => a + r[f], 0);
            return {
                month: mon,
                scope: scope.label,
                staff: staffList,
                totals: {
                    nextBookingsNew: total('nextBookingsNew'), nextBookingsRepeat: total('nextBookingsRepeat'), repeatNotBooked: total('repeatNotBooked'),
                    nextBookingRateNewPercent: pct(total('nextBookingsNew'), total('newVisits')), nextBookingRateRepeatPercent: pct(total('nextBookingsRepeat'), total('repeatVisits')),
                    blogPosts: total('blogPosts'), snsPosts: total('snsPosts'), fiveStarReviews: total('fiveStarReviews'),
                },
                newNextBookingsBySource: bySource,
            };
        },
    },
    {
        name: 'get_payroll',
        title: '給与・インセンティブ（見るだけ）',
        description: `スタッフの給与・インセンティブを返します（${PAYROLL_START} 分からの制度のみ・見るだけ）: 給与パターン、基本給、固定残業代、税込施術売上、到達した率、インセンティブ、次の段階、物販手当、残業の追加支給（勤怠が入力済みの月のみ）、総支給。今月なら「インセンティブ対象まであと何円」「次の段階に届くといくら増えるか」「今のペースでの月末見込み」も返します。給与パターンが未設定のスタッフは計算しません。`,
        inputSchema: {
            type: 'object',
            properties: { month: monthProp, staff: staffProp },
            additionalProperties: false,
        },
        annotations: READ,
        async run({ month, staff }) {
            requireStorage();
            const mon = month ? checkMonth(month) : currentMonth();
            if (mon < PAYROLL_START) throw new ToolError(`${mon} は旧ルールの月のため、このツールでは計算しません（${PAYROLL_START} 分から対応）`);
            const { calc, config } = await payrollModules();
            const rule = config.ruleForMonth(mon);
            if (!rule) throw new ToolError(`${mon} の給与ルールが見つかりません`);
            const m = await masters();
            const staffObj = resolveOne('スタッフ', m.staffs, staff);
            const [settings, hours, manual, sales] = await Promise.all([
                kvGet(payrollLib.SETTINGS_KEY), kvGet(payrollLib.hoursKey(mon)), manualMonth(mon), payrollLib.payrollSales(mon),
            ]);
            if (!sales) throw new ToolError('SalonOne から売上を取得できませんでした。少し時間をおいて試してください');
            const isCurrent = mon === currentMonth();
            const t = todayJst();
            const ids = staffObj ? [String(staffObj.id)] : [...new Set([...m.staffs.map(s => String(s.id)), ...Object.keys(sales)])];
            const rows = ids.map(id => {
                const name = m.staffs.find(s => String(s.id) === id)?.name || sales[id]?.staff_name || `スタッフ${id}`;
                const setting = calc.settingForMonth((settings || {})[id], mon);
                if (!setting || !calc.getPattern(rule, setting.pattern)) return { id: Number(id), name, status: '給与パターン未設定（計算の対象外）' };
                const s = calc.salesForPayroll(sales[id] || {}, rule, num(manual.monthly?.[id]?.productSales));
                const pay = calc.calcMonthlyPay(rule, {
                    patternKey: setting.pattern, storeDuty: setting.storeDuty, customRates: setting.rates, baseSalary: setting.baseSalary,
                    serviceSales: s.service, retailSales: s.retail, hours: (hours || {})[id] || null,
                });
                const row = {
                    id: Number(id), name,
                    pattern: pay.patternLabel,
                    storeDuty: pay.storeDuty,
                    customBaseSalary: pay.customBaseSalary,
                    customRates: pay.customRates,
                    baseSalary: pay.baseSalary,
                    fixedOvertimePay: pay.fixedOtPay,
                    serviceSalesTaxIncluded: pay.serviceSales,
                    ratePercent: pay.rate,
                    incentive: pay.incentive,
                    nextTier: pay.nextLabel,
                    retailSalesTaxIncluded: pay.retailSales,
                    retailAllowance: pay.retailAllowance,
                    overtimeTopUp: pay.hoursEntered ? pay.overtimeTopUp : null,
                    overtimeNote: pay.hoursEntered ? null : '勤怠が未入力のため0円で計算',
                    totalPay: pay.total,
                };
                if (isCurrent) {
                    const o = calc.incentiveOutlook(rule, {
                        patternKey: setting.pattern, storeDuty: setting.storeDuty, customRates: setting.rates,
                        serviceSales: s.service, dayOfMonth: t.d, daysInMonth: daysInMonth(mon),
                    });
                    row.outlook = {
                        untilIncentiveStarts: o.toStart || 0,
                        nextTier: o.next ? { threshold: o.next.threshold, ratePercent: o.next.rate, remaining: o.next.remaining, incentiveIfReached: o.incentiveAtNext, gainIfReached: o.gainAtNext } : null,
                        perDayToNextTier: o.perDayToNext,
                        paceForecast: o.pace,
                    };
                }
                return row;
            });
            return {
                month: mon,
                note: '売上は SalonOne の会計済み売上（税込）から計算した見込み。確定額は給与明細',
                staff: rows,
            };
        },
    },
    {
        name: 'set_monthly_goals',
        title: '月の目標を入力',
        description: '月の目標（売上・新規来店・次回予約数）を入力します。全体・店舗・スタッフごとに、まとめて最大60件。書かなかった項目は今の値のまま残り、0 を入れた項目は消えます。入力する前に、計算の根拠（平均・前年・達成率など）と入力する値をユーザーに見せて、了承を得てから使ってください。',
        inputSchema: {
            type: 'object',
            properties: {
                goals: {
                    type: 'array',
                    minItems: 1,
                    maxItems: 60,
                    items: {
                        type: 'object',
                        properties: {
                            month: { type: 'string', pattern: '^\\d{4}-(0[1-9]|1[0-2])$', description: '対象月 "YYYY-MM"' },
                            target: { type: 'string', enum: ['all', 'shop', 'staff'], description: '"all"（全体）/ "shop"（店舗）/ "staff"（スタッフ）' },
                            name: { type: 'string', description: 'target が shop / staff のときの名前（一部でも可）またはID' },
                            sales: { type: 'integer', minimum: 0, description: '売上の目標（円・税込）。0で削除' },
                            new_visits: { type: 'integer', minimum: 0, description: '新規来店の目標（人）。0で削除' },
                            next_bookings: { type: 'integer', minimum: 0, description: '次回予約数の目標（件・新規+2回目以降）。0で削除' },
                        },
                        required: ['month', 'target'],
                        additionalProperties: false,
                    },
                },
            },
            required: ['goals'],
            additionalProperties: false,
        },
        annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false },
        async run({ goals }) {
            requireStorage();
            if (!Array.isArray(goals) || goals.length < 1 || goals.length > 60) throw new ToolError('goals は1〜60件の配列で指定してください');
            const m = await masters();
            const entries = goals.map((g, i) => {
                const where = `goals[${i}]`;
                checkMonth(g.month, `${where}.month`);
                let scope, label;
                if (g.target === 'all') { scope = 'all'; label = '全体'; }
                else if (g.target === 'shop' || g.target === 'staff') {
                    if (!g.name) throw new ToolError(`${where}: target が ${g.target} のときは name を指定してください`);
                    const obj = resolveOne(g.target === 'shop' ? '店舗' : 'スタッフ', g.target === 'shop' ? m.shops : m.staffs, g.name);
                    scope = `${g.target}:${obj.id}`; label = `${g.target === 'shop' ? '店舗' : 'スタッフ'}: ${obj.name}`;
                } else throw new ToolError(`${where}: target は "all" / "shop" / "staff" のどれかにしてください`);
                const changes = {};
                for (const [inKey, field] of [['sales', 'sales'], ['new_visits', 'newVisits'], ['next_bookings', 'nextBookings']]) {
                    if (g[inKey] === undefined || g[inKey] === null) continue;
                    const n = Number(g[inKey]);
                    if (!Number.isInteger(n) || n < 0 || n > 1e10) throw new ToolError(`${where}.${inKey} は0以上の整数にしてください`);
                    changes[field] = n;
                }
                if (!Object.keys(changes).length) throw new ToolError(`${where}: sales / new_visits / next_bookings のどれかを指定してください`);
                return { month: g.month, scope, label, changes };
            });
            const results = [];
            let rejected = null;
            await kvUpdate(GOALS_KEY, current => {
                const next = JSON.parse(JSON.stringify(current || {}));
                try {
                    for (const e of entries) {
                        const before = { ...(next[e.month]?.[e.scope] || {}) };
                        const merged = { ...before };
                        for (const [f, v] of Object.entries(e.changes)) { if (v === 0) delete merged[f]; else merged[f] = v; }
                        applyGoalsPatch(next, { [e.month]: { [e.scope]: Object.keys(merged).length ? merged : null } }, { role: 'admin' });
                        results.push({ month: e.month, target: e.label, before, after: next[e.month]?.[e.scope] || {} });
                    }
                } catch (err) {
                    if (err && err.code) { rejected = err; return null; }
                    throw err;
                }
                return next;
            });
            if (rejected) throw new ToolError(`目標を保存できませんでした: ${rejected.detail || rejected.code}`);
            return { saved: results.length, results, note: 'ダッシュボードの「売上目標設定」タブとホーム・マイ成績の目標リングに反映されます' };
        },
    },
];

/** Claude に見せる定義（run は除く） */
function toolDefinitions() {
    return TOOLS.map(({ run, ...def }) => def);
}

async function callTool(name, args) {
    const tool = TOOLS.find(t => t.name === name);
    if (!tool) throw new ToolError(`ツール「${name}」はありません`);
    return tool.run(args && typeof args === 'object' ? args : {});
}

module.exports = { toolDefinitions, callTool, ToolError, _internal: { resolveOne, goalFor, reportTotals, kpis, monthRange, addMonths } };
