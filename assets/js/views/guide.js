// 使い方・業務分担: SalonOneでやること / このツールでやること / 役割別ルーティン / 見る数字の定義
// 内容は docs/OPERATIONS.md と同じ（現場でスマホからすぐ確認できるようアプリ内にも置く）。

import { state, on } from '../core/state.js';
import { switchTab } from '../ui/nav.js';

// SalonOneでやること（入力の正）と、それがこのツールのどこに効くか
const SALONONE_TASKS = [
    { what: '予約の登録・変更（担当スタッフを必ず設定）', why: 'スタッフ別の新規数・次回予約率、次回予約の自動推定' },
    { what: '会計（支払い方法を正しく選ぶ・物販は物販として登録）', why: '売上・客単価・入金突合・出納帳の現金売上・物販インセンティブ' },
    { what: '次回予約は会計時にSalonOneで予約登録', why: '次回予約率の自動推定（β）。日報の数字と突き合わせ' },
    { what: 'キャンセル・無断キャンセルの処理（当日中）', why: 'キャンセル率。処理漏れはホームに「会計未処理」として出ます' },
    { what: '初回来店の顧客に流入元（媒体）・生年を登録。電話・知人の紹介なども流入元として作っておく', why: '媒体別の集客効果（CPA）と次回予約、年代分析。日報の媒体の選択肢になります' },
    { what: 'スタッフの入退社・メニュー・店舗の登録', why: 'スタッフ一覧・各集計（このツール側での登録は不要）' },
    { what: '予約台帳・カルテ・顧客対応', why: 'このツールでは扱いません（個人情報は表示しない設計）' },
];

const TOOL_TASKS = [
    { head: '見る', items: ['売上・来店・客単価と目標の進捗、着地予測', 'スタッフ別・店舗別の比較', '新規 → 次回予約 → リピートの流れ、媒体別の集客効果と次回予約'] },
    { head: '入れる（SalonOneにない数字だけ）', items: ['日報: 次回予約（媒体別 × 新規/2回目以降）・ブログ・SNS・★5口コミ', '出納帳: 経費・預け入れ・釣り銭の出し入れ、レジの実査と日次締め（現金売上はSalonOneから自動）', '入金突合: カード/QRの端末集計（現金は出納帳の締めから自動）', '目標、給与パターンと勤怠（オーナー）、HPBなどAPIにない広告費'] },
    { head: '決める・回す', items: ['シフト: 希望休の申請 → 自動分配 → 承認', '給与・インセンティブの確認（月初に先月分の勤怠を入力）', 'ホームの「やること」で抜け漏れをゼロに'] },
];

const ROUTINES = {
    staff: {
        label: 'スタッフ',
        daily: ['退勤前に日報を入力（次回予約を媒体ごとに新規/2回目以降で・ブログ・SNS・★5口コミ）', 'ホームで今日の実績と今月の進捗を確認'],
        weekly: ['マイ成績で次回予約率・客単価を振り返る', 'SalonOneで次回予約を会計時に入れているか確認'],
        monthly: ['翌月の希望休を締切日までに申請', '月初に今月の目標（店長が設定）を確認'],
        numbers: ['今月の売上と目標までの残り', '次回予約率（新規・2回目以降）と次回予約数', '店内順位・客単価'],
    },
    store: {
        label: '店長',
        daily: ['現金で払った経費・預け入れ・釣り銭の補充はその場で出納帳に記録', '閉店後にレジの現金を数えて出納帳を締める（過不足があれば理由を入力）', 'カード/QRは入金突合に端末の日計を入力', 'ホームで日報の未入力者を確認して声かけ', 'SalonOneの会計未処理・担当者未設定をなくす'],
        weekly: ['スタッフ別の次回予約率（新規・2回目以降）・客単価・キャンセル率を確認', '着地予測と目標の差を見て打ち手を決める'],
        monthly: ['月末までに翌月の目標（売上・新規来店・次回予約数）を設定', '申請締切後にシフトを自動分配 → 調整 → 承認', '月末に今月の未突合・出納帳の未締めをゼロにし、出納帳CSVを経理へ'],
        numbers: ['店舗の目標進捗・着地予測', '日報の入力率', '次回予約率（新規・2回目以降）', '媒体別の次回予約・キャンセル率', '現金過不足（出納帳）'],
    },
    manager: {
        label: 'マネージャー',
        daily: ['ホームで全店舗の未突合・出納帳の未締め・日報未入力を確認'],
        weekly: ['店舗比較（目標達成率・客単価・新規・キャンセル率）', '媒体別の新規獲得と次回予約（マーケ）'],
        monthly: ['店舗目標の設定', '来店回数の分布（顧客分析）でリピートの状況を確認'],
        numbers: ['店舗別の目標達成率', '媒体別の新規・次回予約率・CPA', '1回だけのお客様の割合'],
    },
    admin: {
        label: 'オーナー',
        daily: ['ホームの「やること」（未突合・出納帳の未締めや締め後の変更・設定の不足）を確認'],
        weekly: ['全店舗の着地予測と目標の差', 'SalonOneで確認すること（入力漏れ）が残っていないか', '出納帳の過不足と理由・締めの取消を操作ログで確認'],
        monthly: ['月初に先月分の勤怠を入力して給与・インセンティブを確認（対象月を先月に）', '媒体別のCPA・ROAS・次回予約と広告予算', 'スタッフアカウントの発行・パスワード管理（設定）'],
        numbers: ['ブランド全体の売上・着地予測', '店舗別の達成率', '媒体別CPA・ROAS・次回予約率', 'スタッフ別の次回予約数（新規・2回目以降）'],
    },
};

const METRICS = [
    { name: '売上（会計済み）', def: '会計が完了した売上。日別・スタッフ別・支払い内訳と一致する基準', guide: '目標に対する進捗と着地予測で見る' },
    { name: '施術売上 / 物販売上', def: '物販 = SalonOneの物販売上（無い月は日報入力の物販の手入力）、施術 = 売上 − 物販。合計（施術＋物販）= 売上', guide: 'サマリー・売上詳細・マイ成績で内訳を見る（日別は合計のみ）' },
    { name: '客単価', def: '売上 ÷ 来店数', guide: '前期間・前年と比べる' },
    { name: 'スタッフランキング', def: '売上（合計 / 施術 / 物販）・新規来店・客単価の順位。「この店舗 / 全店舗」で切替', guide: '全店舗では店舗名つき。スタッフは上位3名と自分の順位' },
    { name: '次回予約率', def: '次回予約を取れた人数 ÷ 来店数（新規 = 初回来店、2回目以降 = 再来 のそれぞれ）。分子は日報、分母はSalonOne', guide: '70%以上=緑、50%以上=黄、50%未満=赤で表示' },
    { name: '次回予約数', def: '日報の次回予約（新規 + 2回目以降）の合計。スタッフ評価・目標に使う', guide: '目標設定で月の目標件数を入れるとリングに出ます' },
    { name: '媒体別の次回予約', def: '次回予約を、お客様が最初に来たきっかけ（SalonOneの流入元）ごとに集計', guide: 'マーケで「どの媒体のお客様が次につながるか」を比べる' },
    { name: 'キャンセル率', def: '（キャンセル＋無断）÷（来店＋キャンセル＋無断）', guide: '15%以上で注意表示' },
    { name: '日報の入力率', def: '日報を入力した人日 ÷（スタッフ数 × 経過日数）', guide: '100%を目指す（ホームで未入力者を表示）' },
    { name: '着地予測', def: '今月の実績 + 残り日数を曜日別の平均売上で見込んだ値', guide: '目標との差を見て打ち手を決める' },
];

export function init() {
    on('tab:shown', id => { if (id === 'guide') render(); });
    document.getElementById('guide-body')?.addEventListener('click', ev => {
        const btn = ev.target.closest('button[data-goto]');
        if (btn) switchTab(btn.dataset.goto);
    });
}

function list(items) {
    return `<ul class="guide-list">${items.map(i => `<li>${i}</li>`).join('')}</ul>`;
}

function routineBody(key) {
    const r = ROUTINES[key];
    return `
        <div class="guide-routine">
            <div><p class="guide-sub">毎日</p>${list(r.daily)}</div>
            <div><p class="guide-sub">毎週</p>${list(r.weekly)}</div>
            <div><p class="guide-sub">毎月</p>${list(r.monthly)}</div>
            <div><p class="guide-sub">見る数字</p>${list(r.numbers)}</div>
        </div>`;
}

function routineCard(key) {
    return `
    <details class="guide-details">
        <summary><span class="guide-role-chip">${ROUTINES[key].label}</span>のルーティン</summary>
        ${routineBody(key)}
    </details>`;
}

function render() {
    const el = document.getElementById('guide-body');
    if (!el) return;
    const role = state.session?.role || 'admin';
    const others = ['staff', 'store', 'manager', 'admin'].filter(k => k !== role);
    el.innerHTML = `
    <div class="premium-card home-card">
        <div class="home-card-head">
            <div class="flex items-center gap-2.5 min-w-0">
                <span class="home-card-icon gradient-primary"><i data-lucide="book-open" class="w-4 h-4 text-white"></i></span>
                <h3 class="home-card-title">使い方・業務分担</h3>
            </div>
        </div>
        <div class="guide-split">
            <div class="guide-split-col">
                <p class="guide-split-head">SalonOne</p>
                <p class="guide-split-lead">お客様の予約・会計を<b>記録する</b>場所（数字の出どころ）</p>
            </div>
            <div class="guide-split-arrow" aria-hidden="true">→</div>
            <div class="guide-split-col tool">
                <p class="guide-split-head">このダッシュボード</p>
                <p class="guide-split-lead">記録から<b>見る・振り返る・決める</b>場所。SalonOneにない数字だけ入力</p>
            </div>
        </div>
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">あなた（${ROUTINES[role].label}）のルーティン</p>
        ${routineBody(role)}
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">SalonOneでやること</p>
        <p class="guide-note">ここが正しく入力されていれば、このツールの数字は自動で揃います。</p>
        <ul class="guide-task-list">
            ${SALONONE_TASKS.map(t => `<li><p class="guide-task-what">${t.what}</p><p class="guide-task-why">→ ${t.why}</p></li>`).join('')}
        </ul>
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">このツールでやること</p>
        <div class="guide-tool-grid">
            ${TOOL_TASKS.map(g => `<div><p class="guide-sub">${g.head}</p>${list(g.items)}</div>`).join('')}
        </div>
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">数字の定義と目安</p>
        <dl class="guide-metrics">
            ${METRICS.map(m => `<div><dt>${m.name}</dt><dd>${m.def}<span>${m.guide}</span></dd></div>`).join('')}
        </dl>
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">日報の次回予約（媒体別）の入れ方</p>
        <p class="guide-note">その日に次回の予約を取れたお客様を、<b>お客様が最初に来たきっかけ（SalonOneの流入元）</b>ごとに「新規」「2回目以降」で数えて入れます。合計は自動で出ます。媒体がわからないときは「その他・不明」へ（SalonOneの顧客情報の流入元で確認できます）。</p>
        <ul class="guide-list">
            <li>新規 = 今日が初めての来店だったお客様 / 2回目以降 = 2回目以上の来店のお客様</li>
            <li>次回予約 = お帰りの前に次の予約を取れた（SalonOneに次の予約を入れた）お客様</li>
            <li>SalonOneの来店数が目安として出ます。来店数より多いと注意が出ます</li>
        </ul>
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">次回予約の自動推定（β）</p>
        <p class="guide-note">SalonOneの予約データから「来店した日の終わりまでに次の予約が入っていたか」を数えて、次回予約率を推定します（SalonOneの分析APIには次回予約数そのものの項目がないため、予約明細からの推定です）。会計時にSalonOneで次回予約を登録していれば、日報の手入力とほぼ同じ値になります。日報入力の画面に確認用の目安として出ます（媒体まではわからないため、入力は日報で行います）。数字が大きく違う場合は、SalonOneでの予約登録の仕方を見直すきっかけになります。</p>
    </div>

    <div class="premium-card home-card">
        <p class="guide-title">ほかの役割のルーティン</p>
        ${others.map(k => routineCard(k)).join('')}
    </div>`;
    if (window.lucide) lucide.createIcons();
}
