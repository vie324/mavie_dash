// /api/goals — 月次目標（売上・新規来店・次回予約数）と基本給のサーバー保存
//
// 保存構造:
//   vie:goals    → { "YYYY-MM": { "all" | "shop:<shopId>" | "staff:<staffId>": { sales, newVisits, nextBookings } } }
//                  nextBookings = 次回予約数（新規 + 2回目以降・件）。旧バージョンの joins（入会数）も受け付ける（画面では使わない）
//   vie:salaries → { "<staffId>": 基本給（円/月） }
//
// 権限:
//   閲覧 … admin/manager = 全体、store = 自店舗 + 所属スタッフ、staff = 自店舗 + 自分
//   更新 … admin/manager = 全体、store = 自店舗 + 所属スタッフ、staff = 不可
//   基本給 … admin のみ（閲覧・更新とも）
// 保存先はSupabase / Upstash（api/_lib/kv.js）。未設定時は storage:'none' を返し、クライアントはlocalStorageに退避する。
//
// ?kind=payroll のときは給与・インセンティブ（2026年11月分〜）の設定・勤怠を扱う api/_lib/payroll.js に振り分ける
// ?kind=mcp は Claude 連携（MCP サーバー・api/_lib/mcp/server.js）、?kind=mcp-key はその鍵の管理（オーナー専用）
// （Vercel の Hobby プランは関数が12個までのため、新しい関数ファイルを増やさずここに同居させている）

'use strict';

const { readSession, readJsonBody } = require('./_lib/auth');
const { kvAvailable, kvGet, kvUpdate } = require('./_lib/kv');
const { fetchSalonOne } = require('./_lib/salonone');
const payrollHandler = require('./_lib/payroll');
const mcpHandler = require('./_lib/mcp/server');
const mcpKeyHandler = require('./_lib/mcp/key-api');
const { GOALS_KEY, isAdminLike, validNum, scopeAllowed, applyGoalsPatch } = require('./_lib/goals-core');

const SALARIES_KEY = 'vie:salaries';

function bad(res, status, error, extra) {
    res.statusCode = status;
    res.end(JSON.stringify({ error, ...extra }));
}

async function shopStaffIds(shopId) {
    const raw = await fetchSalonOne('staffs', { shop_id: shopId });
    const staffs = Array.isArray(raw) ? raw : (raw.data || []);
    return new Set(staffs.filter(s => !s.deleted_at).map(s => String(s.id)));
}

function scopeGoals(goals, session, allowedStaffIds) {
    if (isAdminLike(session)) return goals;
    const out = {};
    for (const [month, scopes] of Object.entries(goals || {})) {
        for (const [scope, goal] of Object.entries(scopes || {})) {
            if (!scopeAllowed(scope, session, allowedStaffIds)) continue;
            if (!out[month]) out[month] = {};
            out[month][scope] = goal;
        }
    }
    return out;
}

// patch: { "<staffId>": 金額 | null }
function applySalariesPatch(salaries, patch) {
    for (const [staffId, v] of Object.entries(patch || {})) {
        if (!/^\d+$/.test(staffId)) throw { code: 'invalid_request', detail: `salary key: ${staffId}` };
        if (v === null || v === '' || v === 0) { delete salaries[staffId]; continue; }
        const n = validNum(v);
        if (n === null) throw { code: 'invalid_request', detail: 'salary value' };
        salaries[staffId] = n;
    }
}

function requestKind(req) {
    const q = req.query && req.query.kind;
    if (typeof q === 'string') return q;
    return new URL(req.url, 'http://localhost').searchParams.get('kind') || '';
}

module.exports = async (req, res) => {
    const kind = requestKind(req);
    if (kind === 'payroll') return payrollHandler(req, res);
    if (kind === 'mcp') return mcpHandler(req, res);          // Claude 連携（MCP）: /api/mcp から振り分け
    if (kind === 'mcp-key') return mcpKeyHandler(req, res);   // Claude 連携の鍵の管理（オーナー）
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Cache-Control', 'no-store');

    const session = await readSession(req);
    if (!session) return bad(res, 401, 'auth_required');

    try {
        if (!kvAvailable()) {
            if (req.method === 'GET') return res.end(JSON.stringify({ storage: 'none', goals: {}, salaries: {} }));
            return bad(res, 501, 'storage_unconfigured', {
                detail: 'Supabase（または Upstash）のサーバー保存を設定すると全端末で共有保存できます（docs/SALONONE_INTEGRATION.md 参照）',
            });
        }

        const allowed = session.role === 'store' ? await shopStaffIds(session.shopId) : null;

        if (req.method === 'GET') {
            const [goals, salaries] = await Promise.all([
                kvGet(GOALS_KEY),
                session.role === 'admin' ? kvGet(SALARIES_KEY) : Promise.resolve(null),
            ]);
            return res.end(JSON.stringify({
                storage: 'kv',
                goals: scopeGoals(goals || {}, session, allowed),
                salaries: session.role === 'admin' ? (salaries || {}) : undefined,
            }));
        }

        if (req.method !== 'POST') return bad(res, 405, 'method_not_allowed');
        if (session.role === 'staff') return bad(res, 403, 'forbidden', { detail: '目標の変更は店長・マネージャー・オーナーのみ可能です' });

        const body = await readJsonBody(req);
        const patch = body.patch || {};
        let rejected = null;
        let goals = null;
        if (patch.goals && Object.keys(patch.goals).length) {
            goals = await kvUpdate(GOALS_KEY, current => {
                const next = { ...(current || {}) };
                try {
                    applyGoalsPatch(next, patch.goals, session, allowed);
                } catch (e) {
                    if (e.code) { rejected = e; return null; }
                    throw e;
                }
                if (JSON.stringify(next).length > 512 * 1024) { rejected = { code: 'too_large' }; return null; }
                return next;
            });
            if (rejected) return bad(res, rejected.code === 'forbidden' ? 403 : rejected.code === 'too_large' ? 413 : 400, rejected.code, { detail: rejected.detail });
        }
        let salaries = null;
        if (patch.salaries && Object.keys(patch.salaries).length) {
            if (session.role !== 'admin') return bad(res, 403, 'forbidden', { detail: '基本給はオーナーのみ設定できます' });
            salaries = await kvUpdate(SALARIES_KEY, current => {
                const next = { ...(current || {}) };
                try {
                    applySalariesPatch(next, patch.salaries);
                } catch (e) {
                    if (e.code) { rejected = e; return null; }
                    throw e;
                }
                return next;
            });
            if (rejected) return bad(res, 400, rejected.code, { detail: rejected.detail });
        }
        if (goals === null) goals = (await kvGet(GOALS_KEY)) || {};
        if (salaries === null && session.role === 'admin') salaries = (await kvGet(SALARIES_KEY)) || {};
        return res.end(JSON.stringify({
            ok: true,
            storage: 'kv',
            goals: scopeGoals(goals, session, allowed),
            salaries: session.role === 'admin' ? (salaries || {}) : undefined,
        }));
    } catch (e) {
        console.error('goals api error', e);
        return bad(res, 500, 'internal_error');
    }
};
