// エントリポイント: 認証 → マスタ取得 → 初期表示 → 自動更新
import { ensureAuthenticated } from './core/auth.js';
import { state, emit, on, isLocked, isStaffLocked, currentShopId } from './core/state.js';
import { apiGet, clearApiCache, ApiError, authLogout } from './core/api.js';
import { loadMasters, loadCore, loadMarketing, loadAgeDist, currentRange } from './data/salonone.js';
import { initChartDefaults, refreshChartsTheme } from './core/charts.js';
import { setLiveIndicator, toast } from './core/engage.js';
import { initNav, renderNav, switchTab, defaultTab, TOOL_TABS } from './ui/nav.js';
import { initShell } from './ui/shell.js';
import { todayJst, esc } from './core/format.js';

import * as overview from './views/overview.js';
import * as staffView from './views/staff.js';
import * as salesView from './views/sales.js';
import * as marketingView from './views/marketing.js';
import * as customersView from './views/customers.js';
import * as calendarView from './views/calendar.js';
import * as incentiveView from './views/incentive.js';
import * as goalView from './views/goal.js';
import * as settingsView from './views/settings.js';
import * as inputView from './views/input.js';
import * as reconView from './views/recon.js';
import * as cashbookView from './views/cashbook.js';
import * as shiftView from './views/shift.js';
import * as homeView from './views/home.js';
import * as guideView from './views/guide.js';
import { loadManual, monthKeyOf, monthsBetween, isManualLoaded } from './data/manual.js';
import { loadGoals } from './data/goals.js';
import { loadInsightsForMonth } from './data/insights.js';
import { loadPayroll } from './data/payroll.js';

const VIEWS = [homeView, guideView, overview, staffView, salesView, marketingView, customersView, calendarView, incentiveView, goalView, settingsView, inputView, reconView, cashbookView, shiftView];

const REFRESH_INTERVAL = 5 * 60 * 1000;

// ---- ダークモード ----
function initDarkMode() {
    const saved = localStorage.getItem('darkMode');
    const prefer = matchMedia('(prefers-color-scheme: dark)').matches;
    const dark = saved === null ? prefer : saved === 'true';
    document.documentElement.classList.toggle('dark', dark);
    updateDarkToggle(dark);
}

function updateDarkToggle(dark) {
    // ヘッダー（PC）と絞り込みシート（スマホ）の両方の切替ボタンを更新
    for (const icon of document.querySelectorAll('.js-dark-icon')) icon.setAttribute('data-lucide', dark ? 'sun' : 'moon');
    for (const label of document.querySelectorAll('.js-dark-label')) {
        label.textContent = label.closest('#filter-panel') ? (dark ? 'ライトモードにする' : 'ダークモードにする') : (dark ? 'ライト' : 'ダーク');
    }
    if (window.lucide) lucide.createIcons();
}

function toggleDarkMode() {
    const dark = !document.documentElement.classList.contains('dark');
    document.documentElement.classList.toggle('dark', dark);
    localStorage.setItem('darkMode', String(dark));
    updateDarkToggle(dark);
    refreshChartsTheme();
    emit('theme');
}

// ---- フィルタUI ----
function populateSelectors() {
    const shopSel = document.getElementById('store-selector');
    if (shopSel) {
        shopSel.innerHTML = '<option value="all">全店舗</option>' +
            state.masters.shops.map(s => `<option value="${s.id}">${esc(s.name)}</option>`).join('');
        shopSel.value = String(state.filters.shopId);
    }
    populateStaffSelector();
    populateDateSelector();
}

function populateStaffSelector() {
    const sel = document.getElementById('staff-selector');
    if (!sel) return;
    if (isStaffLocked()) {
        sel.innerHTML = `<option value="${state.session.staffId}">自分の成績</option><option value="all">店舗全体</option>`;
        sel.value = state.filters.staffId === 'all' ? 'all' : String(state.session.staffId);
        return;
    }
    const shopId = currentShopId();
    const staffs = shopId === 'all'
        ? state.masters.staffs
        : state.masters.staffs.filter(s => String(s.shop_id) === String(shopId));
    sel.innerHTML = '<option value="all">店舗合計</option>' +
        staffs.map(s => `<option value="${s.id}">${esc(s.name)}</option>`).join('');
    sel.value = staffs.some(s => String(s.id) === String(state.filters.staffId)) ? String(state.filters.staffId) : 'all';
    if (sel.value === 'all') state.filters.staffId = 'all';
}

function populateDateSelector() {
    const sel = document.getElementById('date-selector');
    if (!sel) return;
    const t = todayJst();
    const options = [];
    // 過去24ヶ月〜今月
    for (let i = 0; i < 24; i++) {
        let y = t.y, m = t.m - i;
        while (m < 1) { m += 12; y -= 1; }
        options.push({ y, m });
    }
    sel.innerHTML = options.map(o => `<option value="${o.y}-${o.m}">${o.y}年${o.m}月</option>`).join('');
    sel.value = `${state.filters.anchor.y}-${state.filters.anchor.m}`;
}

function applyRoleUi() {
    const session = state.session;
    const badge = document.getElementById('staff-mode-badge');
    const shopWrap = document.getElementById('store-selector-wrap');

    if (session.role === 'staff') {
        badge?.classList.remove('hidden');
        if (badge) badge.textContent = `${session.staffName}`;
        shopWrap?.classList.add('hidden');
        // スタッフは「自分 / 店舗全体」の2択で切り替え可能
        state.filters.shopId = session.shopId;
        state.filters.staffId = session.staffId;
    } else if (session.role === 'store') {
        badge?.classList.remove('hidden');
        if (badge) badge.textContent = `${session.shopName} 店長`;
        shopWrap?.classList.add('hidden');
        state.filters.shopId = session.shopId;
    } else if (session.role === 'manager') {
        badge?.classList.remove('hidden');
        if (badge) badge.textContent = 'マネージャー';
    }

    if (state.demo) {
        document.getElementById('demo-badge')?.classList.remove('hidden');
    }
}

// ---- データロード ----
let loading = false;

async function refreshAll({ silent = false } = {}) {
    if (loading) return;
    loading = true;
    setLiveIndicator('syncing');
    if (!silent) document.body.classList.add('is-loading');
    try {
        await loadCore();
        state.ui.loadError = null;
        setLiveIndicator('ok', Date.now());
        // 表示中のタブが遅延データを使うなら追加ロード
        await loadTabData(state.ui.activeTab, { force: true });
    } catch (e) {
        console.error('データ取得エラー', e);
        state.ui.loadError = e;
        setLiveIndicator('error');
        if (e instanceof ApiError && e.status === 401) {
            // ログインの期限切れ（30日使わなかった）・パスワードの変更やアカウントの削除: 再読み込みで再認証する
            toast('ログインの有効期限が切れたか、パスワードが変わりました。再読み込みします', 'warn');
            setTimeout(() => location.reload(), 1500);
        } else if (e instanceof ApiError && e.code === 'rate_limited') {
            toast(`アクセスが集中しています。${e.body.retryAfter || 30}秒後に自動再試行します`, 'warn');
            setTimeout(() => refreshAll({ silent: true }), (e.body.retryAfter || 30) * 1000);
        } else if (e instanceof ApiError && e.code === 'upstream_auth') {
            toast('SalonOne APIキーが無効です。設定を確認してください', 'error');
        } else if (!silent) {
            toast('データの取得に失敗しました。時間をおいて再度お試しください', 'error');
        }
    } finally {
        loading = false;
        document.body.classList.remove('is-loading');
    }
}

// 遅延ロードの失敗処理: レート制限は自動再試行、それ以外は警告のみ
const lazyRetryTimers = {};
function lazyCatch(name, retryFn) {
    return (e) => {
        if (e instanceof ApiError && e.code === 'rate_limited') {
            const wait = (e.body.retryAfter || 30) * 1000;
            toast(`アクセスが集中しています。${Math.round(wait / 1000)}秒後に再取得します`, 'warn');
            clearTimeout(lazyRetryTimers[name]);
            lazyRetryTimers[name] = setTimeout(() => retryFn().catch(err => console.warn(`${name} retry`, err)), wait);
        } else if (e instanceof ApiError && e.status === 403) {
            // 役割制限で見えないデータ（正常系）
        } else {
            console.warn(`${name} load`, e);
        }
    };
}

// 手入力データを読む月: 今月 + 表示中の対象月（単月表示のとき）
function manualMonths() {
    const t = todayJst();
    const months = new Set([monthKeyOf(t.y, t.m)]);
    if (state.filters.periodKind === 'month') months.add(monthKeyOf(state.filters.anchor.y, state.filters.anchor.m));
    return [...months];
}

async function loadTabData(tabId, { force = false } = {}) {
    const need = [];
    if (['marketing', 'staff-dashboard', 'overview', 'home'].includes(tabId)) {
        if (force || !state.data.mkStaff) need.push(loadMarketing().catch(lazyCatch('marketing', loadMarketing)));
    }
    if (tabId === 'customers') {
        if (force || !state.data.ageDist) need.push(loadAgeDist().catch(lazyCatch('agedist', loadAgeDist)));
    }
    // 手入力データ: サマリー/マイダッシュボードは今月+対象月、インセンティブ/マーケ/入金突合は対象月
    if (['overview', 'staff-dashboard'].includes(tabId)) {
        for (const m of manualMonths()) need.push(loadManual(m).catch(e => console.warn('manual load', e)));
    }
    // 売上の施術・物販の内訳（KPIカードの出るタブ）: 表示期間の各月の物販の手入力。読み込み済みの月は読み直さない
    if (!TOOL_TABS.has(tabId)) {
        const r = currentRange();
        for (const m of monthsBetween(r.from, r.to)) {
            if (!isManualLoaded(m)) need.push(loadManual(m).catch(e => console.warn('manual load', e)));
        }
    }
    if (tabId === 'home') need.push(homeView.loadHomeData({ force }).catch(e => console.warn('home load', e)));
    // 予約データからの推定（β）: 日報サマリ（対象月）とマイ成績（今月）
    if (['overview', 'staff-dashboard'].includes(tabId)) {
        const t = todayJst();
        const month = tabId === 'overview' && state.filters.periodKind === 'month'
            ? monthKeyOf(state.filters.anchor.y, state.filters.anchor.m)
            : monthKeyOf(t.y, t.m);
        need.push(loadInsightsForMonth(month, { force }).catch(e => console.warn('insights load', e)));
    }
    if (tabId === 'settings') {
        const t = todayJst();
        need.push(loadInsightsForMonth(monthKeyOf(t.y, t.m), { force }).catch(e => console.warn('insights load', e)));
        need.push(loadManual(monthKeyOf(t.y, t.m)).catch(e => console.warn('manual load', e)));
    }
    // 出納帳・入金突合は各タブが表示時に読み込む。更新ボタンのときだけ読み直す
    if (force && tabId === 'cashbook') need.push(cashbookView.reload().catch(e => console.warn('cashbook load', e)));
    if (force && tabId === 'recon') need.push(reconView.reload().catch(e => console.warn('recon load', e)));
    if (['incentive', 'recon', 'goal'].includes(tabId)) {
        need.push(loadManual(monthKeyOf(state.filters.anchor.y, state.filters.anchor.m)).catch(e => console.warn('manual load', e)));
    }
    // 給与（2026年11月分〜の制度）: インセンティブタブ（オーナー）とマイ成績（本人の見込み）は対象月の設定・勤怠を読む
    if (['incentive', 'staff-dashboard'].includes(tabId) && state.filters.periodKind === 'month') {
        need.push(loadPayroll(monthKeyOf(state.filters.anchor.y, state.filters.anchor.m)).catch(e => console.warn('payroll load', e)));
    }
    // スタッフのホーム: 今月のインセンティブ（今時点・あといくら）を出すため今月の分を読む
    if (tabId === 'home' && isStaffLocked()) {
        const t = todayJst();
        need.push(loadPayroll(monthKeyOf(t.y, t.m)).catch(e => console.warn('payroll load', e)));
    }
    // マーケ: 媒体別の次回予約（日報）は表示期間のすべての月を集計する
    if (tabId === 'marketing') {
        const r = currentRange();
        for (const m of monthsBetween(r.from, r.to)) need.push(loadManual(m).catch(e => console.warn('manual load', e)));
    }
    await Promise.all(need);
}

// ---- フィルタ変更 ----
function bindFilterEvents() {
    document.getElementById('store-selector')?.addEventListener('change', ev => {
        state.filters.shopId = ev.target.value === 'all' ? 'all' : Number(ev.target.value);
        state.filters.staffId = 'all';
        populateStaffSelector();
        renderNav();
        emit('filters');
        onFiltersChanged();
    });
    document.getElementById('staff-selector')?.addEventListener('change', ev => {
        state.filters.staffId = ev.target.value === 'all' ? 'all' : Number(ev.target.value);
        renderNav();
        if (isStaffLocked()) {
            // 自分 → マイダッシュボード、店舗全体 → サマリー
            switchTab(state.filters.staffId === 'all' ? 'overview' : 'staff-dashboard');
        } else if (state.filters.staffId !== 'all') {
            // スタッフを選んだらマイダッシュボードへ誘導（作業用タブを開いている間はそのまま）
            if (!['home', 'guide', 'input', 'shift', 'recon', 'cashbook', 'goal', 'settings', 'incentive'].includes(state.ui.activeTab)) switchTab('staff-dashboard');
        } else if (state.ui.activeTab === 'staff-dashboard') {
            switchTab('overview');
        }
        emit('filters');
        emit('data:core');
        emit('data:marketing');
        emit('data:manual');
        emit('data:goals');
    });
    document.querySelectorAll('.period-btn[data-period]').forEach(btn => {
        btn.addEventListener('click', () => {
            state.filters.periodKind = btn.dataset.period;
            document.querySelectorAll('.period-btn[data-period]').forEach(b => {
                const active = b === btn;
                b.classList.toggle('active', active);
                b.classList.toggle('text-surface-600', !active);
            });
            onFiltersChanged();
        });
    });
    document.getElementById('date-selector')?.addEventListener('change', ev => {
        const [y, m] = ev.target.value.split('-').map(Number);
        state.filters.anchor = { y, m };
        onFiltersChanged();
    });
    document.getElementById('refresh-data-btn')?.addEventListener('click', () => {
        clearApiCache();
        refreshAll();
    });
    for (const btn of document.querySelectorAll('.js-dark-toggle')) btn.addEventListener('click', toggleDarkMode);
    for (const btn of document.querySelectorAll('.js-logout')) btn.addEventListener('click', logout);
}

// ログアウト: この端末のログインを終える（共用の端末・別の人に替わるとき）
async function logout() {
    if (!window.confirm('ログアウトしますか？\n次に開くときはパスワードの入力が必要です。')) return;
    try {
        await authLogout();
    } catch (e) {
        console.error('logout', e);
        toast('ログアウトできませんでした。通信を確認してください', 'error');
        return;
    }
    clearApiCache();
    location.reload();
}

function onFiltersChanged() {
    state.data.channels = null;
    state.data.mkStaff = null;
    emit('filters');
    refreshAll();
}

// ---- 自動更新（LIVE）----
function startLiveRefresh() {
    setInterval(() => {
        if (document.visibilityState === 'visible') refreshAll({ silent: true });
    }, REFRESH_INTERVAL);
    document.addEventListener('visibilitychange', () => {
        if (document.visibilityState === 'visible' && state.ui.lastFetchAt && Date.now() - state.ui.lastFetchAt > REFRESH_INTERVAL) {
            refreshAll({ silent: true });
        }
    });
    // オフライン/オンラインの切り替えを知らせる
    window.addEventListener('offline', () => { setLiveIndicator('error'); toast('オフラインです。接続が戻ると自動で更新します', 'warn'); });
    window.addEventListener('online', () => refreshAll({ silent: true }));
}

// ---- スプラッシュ ----
function removeSplash() {
    const overlay = document.getElementById('loading-overlay');
    if (overlay) {
        overlay.classList.add('opacity-0');
        setTimeout(() => overlay.remove(), 450);
    }
    document.body.classList.remove('is-booting');
}

function setSplashText(text) {
    const el = document.getElementById('loading-text');
    if (el) el.textContent = text;
    const bar = document.getElementById('splash-progress-bar');
    if (bar) bar.style.width = `${Math.min((parseFloat(bar.style.width) || 10) + 22, 90)}%`;
}

// ---- 起動 ----
async function boot() {
    initDarkMode();
    initChartDefaults();

    setSplashText('認証を確認しています…');
    await ensureAuthenticated();

    setSplashText('マスタデータを取得しています…');
    try {
        await loadMasters();
    } catch (e) {
        console.error('マスタ取得失敗', e);
        toast('店舗情報の取得に失敗しました', 'error');
    }

    applyRoleUi();
    populateSelectors();
    bindFilterEvents();
    for (const v of VIEWS) {
        try { v.init(); } catch (e) { console.error('view init error', e); }
    }
    initNav();
    initShell({ onRefresh: () => { clearApiCache(); return refreshAll({ silent: true }); } });
    on('tab:shown', id => loadTabData(id));

    setSplashText('目標を読み込んでいます…');
    await loadGoals().catch(e => console.warn('goals load', e));

    setSplashText('データを読み込んでいます…');
    await refreshAll();
    removeSplash();
    startLiveRefresh();

    // メタ情報（デモ/AI可否）
    apiGet('meta').then(meta => {
        state.aiAvailable = !!meta.aiAvailable;
        state.demo = !!meta.demo;
        state.meta = meta;
        if (state.demo) document.getElementById('demo-badge')?.classList.remove('hidden');
        emit('meta');
    }).catch(() => {});
}

// PWA: Service Worker登録 + 新バージョン検知
function registerServiceWorker() {
    if (!('serviceWorker' in navigator) || location.protocol !== 'https:') return;
    navigator.serviceWorker.register('./sw.js').then(reg => {
        const notify = () => toast('新しいバージョンがあります', 'info', {
            duration: 0,
            action: { label: '再読み込み', onClick: () => location.reload() },
        });
        // 既に新しいSWが待機中
        if (reg.waiting && navigator.serviceWorker.controller) notify();
        reg.addEventListener('updatefound', () => {
            const nw = reg.installing;
            nw?.addEventListener('statechange', () => {
                if (nw.state === 'installed' && navigator.serviceWorker.controller) notify();
            });
        });
        // 1時間ごとに更新を確認（開きっぱなしの店内端末向け）
        setInterval(() => reg.update().catch(() => {}), 60 * 60 * 1000);
    }).catch(e => console.warn('SW登録失敗', e));
}

document.addEventListener('DOMContentLoaded', () => {
    registerServiceWorker();
    boot().catch(e => {
        console.error('boot error', e);
    });
});
