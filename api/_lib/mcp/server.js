// Claude 連携（MCP サーバー）: POST /api/mcp（vercel.json で /api/goals?kind=mcp に振り分け）
//   Claude（claude.ai のカスタムコネクタ・Claude Desktop・Claude Code）から、ダッシュボードの数字を読んだり
//   月の目標を入力したりするための入口。MCP の Streamable HTTP（状態を持たない・JSON で返す）で動く。
//   認証: 設定タブで発行した鍵を「Authorization: Bearer <鍵>」で送ってもらう（keys.js）。セッションのクッキーは使わない。

'use strict';

const { readJsonBody } = require('../auth');
const { verifyBearer } = require('./keys');
const { toolDefinitions, callTool, ToolError } = require('./tools');

const SUPPORTED_VERSIONS = ['2025-11-25', '2025-06-18', '2025-03-26', '2024-11-05'];
const SERVER_INFO = { name: 'vie-dashboard', title: 'vie ダッシュボード（Mavie）', version: '1.0.0' };
const INSTRUCTIONS = [
    'vie（Mavie アイラッシュサロン）の経営ダッシュボードのデータを読み、月の目標を入力できます。',
    '売上は SalonOne の会計済み売上（税込・円）、新規来店は SalonOne の新規来店（延べ）、次回予約数はスタッフの日報（手入力）です。',
    '店舗やスタッフは名前（一部でも可）かIDで指定できます。わからないときは先に get_salon_info を使ってください。',
    '平均や推移は get_monthly_trend / get_sales_summary、目標と達成状況は get_goal_progress、日報は get_daily_reports、給与は get_payroll（見るだけ）。',
    '目標を入力するとき（set_monthly_goals）は、計算の根拠と入力する値を先にユーザーに見せて、了承を得てから入力してください。',
    'お客様の個人情報は扱いません。給与の数字は確定額ではなく見込みです。',
].join('\n');

function rpcResult(id, result) {
    return { jsonrpc: '2.0', id, result };
}
function rpcError(id, code, message, data) {
    return { jsonrpc: '2.0', id: id ?? null, error: { code, message, ...(data ? { data } : {}) } };
}

function textResult(value, isError = false) {
    const text = typeof value === 'string' ? value : JSON.stringify(value, null, 2);
    return { content: [{ type: 'text', text }], ...(isError ? { isError: true } : {}) };
}

/** JSON-RPC のメッセージ1件を処理する。通知（id なし）は null を返す */
async function handleMessage(msg) {
    if (!msg || typeof msg !== 'object' || msg.jsonrpc !== '2.0' || typeof msg.method !== 'string') {
        return rpcError(msg && msg.id, -32600, 'Invalid Request');
    }
    const isNotification = msg.id === undefined || msg.id === null;
    if (isNotification) return null; // notifications/initialized など: 返事はしない

    const params = msg.params || {};
    switch (msg.method) {
        case 'initialize': {
            const requested = params.protocolVersion;
            return rpcResult(msg.id, {
                protocolVersion: SUPPORTED_VERSIONS.includes(requested) ? requested : SUPPORTED_VERSIONS[0],
                capabilities: { tools: { listChanged: false } },
                serverInfo: SERVER_INFO,
                instructions: INSTRUCTIONS,
            });
        }
        case 'ping':
            return rpcResult(msg.id, {});
        case 'tools/list':
            return rpcResult(msg.id, { tools: toolDefinitions() });
        case 'tools/call': {
            if (!params || typeof params.name !== 'string') return rpcError(msg.id, -32602, 'Invalid params: name is required');
            try {
                const value = await callTool(params.name, params.arguments || {});
                return rpcResult(msg.id, textResult(value));
            } catch (e) {
                if (e instanceof ToolError) return rpcResult(msg.id, textResult(e.message, true));
                console.error('mcp tool error', params.name, e && e.message);
                const status = e && e.status;
                const detail = status === 429 ? 'SalonOne へのアクセスが集中しています。少し時間をおいて試してください'
                    : 'データの取得中にエラーが起きました。少し時間をおいて試してください';
                return rpcResult(msg.id, textResult(detail, true));
            }
        }
        default:
            return rpcError(msg.id, -32601, `Method not found: ${msg.method}`);
    }
}

module.exports = async function mcpHandler(req, res) {
    res.setHeader('Cache-Control', 'no-store');
    if (req.method !== 'POST') {
        // 状態を持たないサーバーなので、サーバーからの通知用ストリーム（GET）やセッションの終了（DELETE）は受け付けない
        res.statusCode = 405;
        res.setHeader('Allow', 'POST');
        res.setHeader('Content-Type', 'application/json; charset=utf-8');
        return res.end(JSON.stringify(rpcError(null, -32000, 'Method not allowed')));
    }
    if (!(await verifyBearer(req.headers && req.headers.authorization))) {
        res.statusCode = 401;
        res.setHeader('WWW-Authenticate', 'Bearer realm="vie-dashboard"');
        res.setHeader('Content-Type', 'application/json; charset=utf-8');
        return res.end(JSON.stringify(rpcError(null, -32001, 'Unauthorized: ダッシュボードの設定タブで発行した鍵を Authorization: Bearer で送ってください')));
    }

    let body;
    try {
        body = await readJsonBody(req);
    } catch (_) {
        body = undefined;
    }
    if (body === undefined || body === null || (typeof body === 'object' && !Array.isArray(body) && !Object.keys(body).length)) {
        res.statusCode = 400;
        res.setHeader('Content-Type', 'application/json; charset=utf-8');
        return res.end(JSON.stringify(rpcError(null, -32700, 'Parse error')));
    }

    const batch = Array.isArray(body);
    const replies = (await Promise.all((batch ? body : [body]).map(handleMessage))).filter(Boolean);
    if (!replies.length) {
        res.statusCode = 202; // 通知だけのときは本文なし
        return res.end();
    }
    res.statusCode = 200;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    return res.end(JSON.stringify(batch ? replies : replies[0]));
};

module.exports._internal = { handleMessage, SUPPORTED_VERSIONS };
