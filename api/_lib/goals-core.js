// 月次目標の保存ルール（/api/goals の画面用APIと、Claude 用の MCP の両方から使う）
//   保存構造: vie:goals → { "YYYY-MM": { "all" | "shop:<shopId>" | "staff:<staffId>": { sales, newVisits, nextBookings } } }
//   nextBookings = 次回予約数（新規 + 2回目以降・件）。旧バージョンの joins（入会数）も受け付ける（画面では使わない）

'use strict';

const GOALS_KEY = 'vie:goals';
const MONTH_RE = /^\d{4}-\d{2}$/;
const SCOPE_RE = /^(all|shop:\d+|staff:\d+)$/;
const GOAL_FIELDS = new Set(['sales', 'newVisits', 'nextBookings', 'joins']);

function isAdminLike(session) {
    return session.role === 'admin' || session.role === 'manager';
}

function validNum(v) {
    const n = Number(v);
    return isFinite(n) && n >= 0 && n <= 1e10 ? Math.round(n) : null;
}

// そのスコープの目標を扱えるか（閲覧・更新共通）
function scopeAllowed(scope, session, allowedStaffIds) {
    if (isAdminLike(session)) return true;
    if (scope === `shop:${session.shopId}`) return true;
    if (session.role === 'store') return scope.startsWith('staff:') && !!allowedStaffIds && allowedStaffIds.has(scope.slice(6));
    if (session.role === 'staff') return scope === `staff:${session.staffId}`;
    return false;
}

// patch: { "YYYY-MM": { "<scope>": {sales,newVisits,nextBookings} | null } | null }
// スコープ単位で置き換える（空の目標は削除）。
function applyGoalsPatch(goals, patch, session, allowedStaffIds) {
    for (const [month, scopes] of Object.entries(patch || {})) {
        if (!MONTH_RE.test(month)) throw { code: 'invalid_request', detail: `month: ${month}` };
        if (scopes === null) {
            if (!isAdminLike(session)) throw { code: 'forbidden', detail: '月単位の削除は管理者のみ可能です' };
            delete goals[month];
            continue;
        }
        if (typeof scopes !== 'object') throw { code: 'invalid_request', detail: `month value: ${month}` };
        for (const [scope, goal] of Object.entries(scopes)) {
            if (!SCOPE_RE.test(scope)) throw { code: 'invalid_request', detail: `scope: ${scope}` };
            if (!scopeAllowed(scope, session, allowedStaffIds)) throw { code: 'forbidden', detail: '権限のない目標です' };
            if (!goals[month]) goals[month] = {};
            if (goal === null) {
                delete goals[month][scope];
            } else {
                if (typeof goal !== 'object') throw { code: 'invalid_request', detail: `goal: ${scope}` };
                const cleaned = {};
                for (const [f, v] of Object.entries(goal)) {
                    if (!GOAL_FIELDS.has(f)) throw { code: 'invalid_request', detail: `field: ${f}` };
                    if (v === null || v === '' || v === undefined) continue;
                    const n = validNum(v);
                    if (n === null) throw { code: 'invalid_request', detail: `value: ${f}` };
                    if (n > 0) cleaned[f] = n;
                }
                if (Object.keys(cleaned).length) goals[month][scope] = cleaned;
                else delete goals[month][scope];
            }
            if (Object.keys(goals[month]).length === 0) delete goals[month];
        }
    }
}

module.exports = { GOALS_KEY, MONTH_RE, SCOPE_RE, GOAL_FIELDS, isAdminLike, validNum, scopeAllowed, applyGoalsPatch };
