// POST /api/auth/login  { store?, staff?, mode?, password? }
// パスワードを照合してセッションクッキーを発行する。
// URLに店舗・スタッフ・モードの指定がないとき（トップURL・ホーム画面から開いたとき）は、
// パスワードだけでオーナー / マネージャー / 店長 / スタッフの誰かを特定してログインする。

'use strict';

const {
    setSessionCookie, resolveContext, requiredAuthFor, verifyCredential, identifyByPassword,
    readJsonBody,
} = require('../_lib/auth');

const FAIL_DELAY_MS = 400; // 総当たりを遅くする（トップURLは全アカウントが対象になるため）
const sleep = ms => new Promise(r => setTimeout(r, ms));

module.exports = async (req, res) => {
    res.setHeader('Cache-Control', 'no-store');
    if (req.method !== 'POST') {
        res.statusCode = 405;
        return res.end(JSON.stringify({ error: 'method_not_allowed' }));
    }
    try {
        const { store = '', staff = '', mode = '', password = '' } = await readJsonBody(req);

        if (!store && !staff && !mode) {
            // トップURL: パスワードで本人を特定（オーナー → マネージャー → 発行済みの店長・スタッフ）
            let matches;
            try {
                matches = await identifyByPassword(password);
            } catch (e) {
                res.statusCode = 502;
                return res.end(JSON.stringify({ error: 'upstream_unreachable' }));
            }
            if (matches.length === 0) {
                await sleep(FAIL_DELAY_MS);
                res.statusCode = 401;
                return res.end(JSON.stringify({ error: 'invalid_password' }));
            }
            if (matches.length > 1) {
                res.statusCode = 409;
                return res.end(JSON.stringify({ error: 'ambiguous', detail: '同じパスワードのアカウントが複数あります。LINEで届いた専用URLから開いてログインしてください' }));
            }
            const payload = matches[0];
            await setSessionCookie(res, payload);
            res.statusCode = 200;
            return res.end(JSON.stringify({ ok: true, session: payload }));
        }

        let ctx;
        try {
            ctx = await resolveContext(store, staff, mode);
        } catch (e) {
            res.statusCode = 502;
            return res.end(JSON.stringify({ error: 'upstream_unreachable' }));
        }
        if (ctx.role === 'invalid') {
            res.statusCode = 404;
            return res.end(JSON.stringify({ error: 'unknown_target', reason: ctx.reason }));
        }

        const auth = await requiredAuthFor(ctx);
        if (!verifyCredential(auth, password)) {
            await sleep(FAIL_DELAY_MS);
            res.statusCode = 401;
            return res.end(JSON.stringify({ error: 'invalid_password' }));
        }

        const payload = (ctx.role === 'admin' || ctx.role === 'manager')
            ? { role: ctx.role }
            : { role: ctx.role, shopId: ctx.shopId, shopName: ctx.shopName, staffId: ctx.staffId ?? null, staffName: ctx.staffName ?? null };
        // URLの店舗・スタッフ指定も残す（環境変数のパスワードの照合に使う。画面には返さない）
        await setSessionCookie(res, { ...payload, storeParam: ctx.storeParam, staffParam: ctx.staffParam });
        res.statusCode = 200;
        return res.end(JSON.stringify({ ok: true, session: payload }));
    } catch (e) {
        console.error('login error', e);
        res.statusCode = 500;
        return res.end(JSON.stringify({ error: 'internal_error' }));
    }
};
