// Claude 連携の鍵の管理（オーナー専用）: /api/goals?kind=mcp-key
//   GET  → 発行状態（鍵そのものは返さない）
//   POST { action: "issue" }  → 鍵を発行（作り直し）。平文の鍵はこの応答でだけ返す
//   POST { action: "revoke" } → 鍵を無効にする

'use strict';

const { readSession, readJsonBody } = require('../auth');
const { kvAvailable } = require('../kv');
const { issueKey, revokeKey, keyStatus } = require('./keys');

function send(res, status, body) {
    res.statusCode = status;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Cache-Control', 'no-store');
    res.end(JSON.stringify(body));
}

module.exports = async function mcpKeyHandler(req, res) {
    const session = await readSession(req);
    if (!session) return send(res, 401, { error: 'auth_required' });
    if (session.role !== 'admin') return send(res, 403, { error: 'forbidden', detail: 'Claude 連携の設定はオーナーのみ可能です' });
    try {
        if (req.method === 'GET') return send(res, 200, await keyStatus());
        if (req.method !== 'POST') return send(res, 405, { error: 'method_not_allowed' });
        if (!kvAvailable()) return send(res, 501, { error: 'storage_unconfigured', detail: 'Claude 連携の鍵の保存にはサーバー保存（Supabase）が必要です' });
        const body = await readJsonBody(req);
        if (body.action === 'issue') {
            const key = await issueKey();
            return send(res, 200, { ...(await keyStatus()), key });
        }
        if (body.action === 'revoke') {
            await revokeKey();
            return send(res, 200, await keyStatus());
        }
        return send(res, 400, { error: 'invalid_request', detail: 'action は issue / revoke' });
    } catch (e) {
        console.error('mcp key api error', e && e.message);
        return send(res, 500, { error: 'internal_error' });
    }
};
