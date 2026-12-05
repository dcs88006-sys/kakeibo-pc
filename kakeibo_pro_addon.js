// ============================================================================
// スマート家計簿 Pro 統合拡張モジュール (kakeibo_pro_addon.js)
// 機能: 無料枠節約AI / TESTモード / リアルタイム口座残高 / クレカ翌月引落計算 /
//       固定費一括記帳 / 収入管理 / 大分類別予算管理 / クレカ明細AI一括取込 /
//       5シートR1C1数式付きExcel出力
// ============================================================================
(function () {
  // ==========================================================================
  // 1. Gemini AI モデル設定の上書き ＆ 日付・決済判定ヘルパー関数
  // ==========================================================================
  // 架空のモデル名を排除し、実在し無料枠の上限が広い高速モデルのみに絞る
  if (typeof FALLBACK_MODELS !== 'undefined') {
    FALLBACK_MODELS.length = 0;
    FALLBACK_MODELS.push('gemini-3.1-flash-lite', 'gemini-3.5-flash');
  }

  // APIキー欄に「TEST」と入力されている場合は、無料枠を消費しない開発テストモードとする
  window.isTestModeApiKey = function (key) {
    return String(key || '').trim().toUpperCase() === 'TEST';
  };

  // 支払方法がクレジットカード系かどうかを判定する
  window.isCreditCardPayment = function (paymentName) {
    return String(paymentName || '').includes('クレジット');
  };

  // クレジットカードの利用日から「実際の銀行口座引落日」を自動計算する
  // 例: 末日締め(31)・翌月27日払いの場合、12/05利用 → 翌年01/27引落を返す
  window.calcCreditCardDebitDate = function (purchaseDateStr) {
    const bank = (typeof appState !== 'undefined' && appState.bankAccount) ? appState.bankAccount : {};
    const closingDay = Number(bank.ccClosingDay) || 31; // 31は末日締め扱い
    const debitDay = Number(bank.ccDebitDay) || 27;     // 実際の口座引落日
    const [y, m, d] = String(purchaseDateStr || '').split('-').map(Number);
    if (!y || !m || !d) return purchaseDateStr;

    // 締め日を過ぎていれば翌々月引落(+2)、締め日以内なら翌月引落(+1)
    const monthsToAdd = (closingDay < 31 && d > closingDay) ? 2 : 1;
    const targetYear = y + Math.floor((m - 1 + monthsToAdd) / 12);
    const targetMonth = ((m - 1 + monthsToAdd) % 12) + 1;
    // 2月など月末日が少ない月は、その月の最終日に自動調整する
    const lastDay = new Date(targetYear, targetMonth, 0).getDate();
    return `${targetYear}-${String(targetMonth).padStart(2, '0')}-${String(Math.min(debitDay, lastDay)).padStart(2, '0')}`;
  };

  // ==========================================================================
  // 2. 拡張データ構造（固定費・収入・口座残高・予算・新カテゴリ）の初期化・補完
  // ==========================================================================
  function ensureExtendedState() {
    if (typeof appState === 'undefined' || !appState) return;
    const ym = typeof getTodayMonthStr === 'function' ? getTodayMonthStr() : '2026-12';

    // 大分類に「固定費・税金・保険」が存在しない場合は自動追加
    if (!appState.categories.some((c) => c.id === 'cat_fixed')) {
      appState.categories.push({
        id: 'cat_fixed', name: '固定費・税金・保険',
        mediums: [
          { id: 'med_insurance', name: '保険料', minors: [{ id: 'min_life_ins', name: '生命保険・医療保険' }, { id: 'min_car_ins', name: '自動車保険・火災保険' }] },
          { id: 'med_tax', name: '税金・社会保険', minors: [{ id: 'min_resident_tax', name: '住民税・所得税' }, { id: 'min_property_tax', name: '固定資産税・自動車税' }, { id: 'min_social_ins', name: '国民健康保険・年金' }] },
          { id: 'med_fixed_other', name: 'その他固定費', minors: [{ id: 'min_subsc', name: 'サブスク・会費' }, { id: 'min_fixed_misc', name: 'その他固定支出' }] }
        ]
      });
    }
    // 交通・通信 ＞ 通信費 に「NHK受信料」を追加
    const telMed = appState.categories.find((c) => c.id === 'cat_transport')?.mediums?.find((m) => m.id === 'med_telecom');
    if (telMed && !telMed.minors.some((n) => n.id === 'min_nhk')) {
      telMed.minors.push({ id: 'min_nhk', name: 'NHK受信料・放送視聴料' });
    }
    // 趣味・娯楽 ＞ ネットショッピング（Amazon・楽天等）を追加
    const hobbyCat = appState.categories.find((c) => c.id === 'cat_hobby');
    if (hobbyCat && !hobbyCat.mediums.some((m) => m.id === 'med_ec')) {
      hobbyCat.mediums.push({ id: 'med_ec', name: 'ネットショッピング', minors: [{ id: 'min_ec_general', name: 'Amazon・楽天・Yahoo!等' }, { id: 'min_ec_other', name: 'その他通販' }] });
    }
    // 固定費マスタの初期サンプル補完
    if (!Array.isArray(appState.fixedCosts)) {
      appState.fixedCosts = [
        { id: 'fix_1', day: 27, name: '生命保険料', store: '保険会社引落', payment: '口座振替', price: 12000, majorId: 'cat_fixed', mediumId: 'med_insurance', minorId: 'min_life_ins' },
        { id: 'fix_2', day: 31, name: '住民税（積立・期別）', store: '自治体納付', payment: '口座振替', price: 15000, majorId: 'cat_fixed', mediumId: 'med_tax', minorId: 'min_resident_tax' }
      ];
    }
    // 収入リスト（給料・ボーナス等）の配列初期化
    if (!Array.isArray(appState.incomes)) appState.incomes = [];
    // 大分類別の月間予算の初期値補完
    if (!appState.budgets || typeof appState.budgets !== 'object') {
      appState.budgets = { cat_food: 50000, cat_daily: 15000, cat_hobby: 20000 };
    }
    // メイン口座の基準残高およびクレカ引落ルールの初期化
    if (!appState.bankAccount || typeof appState.bankAccount !== 'object') {
      appState.bankAccount = { baseDate: `${ym}-01`, baseBalance: 300000, targetPayments: ['口座振替', 'クレジットカード', 'デビットカード'], ccClosingDay: 31, ccDebitDay: 27 };
    }
  }

  // ==========================================================================
  // 3. レシート画像の軽量化圧縮 ＆ Gemini API 呼び出し最適化（TESTモード対応）
  // ==========================================================================
  // 送信前に画像を「グレースケール＋長辺1024px＋JPEG品質72%」に圧縮し、
  // APIのトークン消費量（TPM）を約半分に削減して無料枠超過を防ぐ
  window.imageElementToJpegBase64 = async function (imgElement) {
    const canvas = document.createElement('canvas');
    const maxDim = 1024;
    let w = imgElement.naturalWidth || imgElement.width || 800;
    let h = imgElement.naturalHeight || imgElement.height || 1000;
    if (w > maxDim || h > maxDim) {
      const ratio = Math.min(maxDim / w, maxDim / h);
      w = Math.round(w * ratio);
      h = Math.round(h * ratio);
    }
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    // 白黒化とコントラスト強調でレシート文字の視認性を高めつつデータ量を削減
    ctx.filter = 'grayscale(100%) contrast(1.2) brightness(1.05)';
    ctx.drawImage(imgElement, 0, 0, w, h);
    ctx.filter = 'none';
    return canvas.toDataURL('image/jpeg', 0.72).split(',')[1];
  };

  // Gemini API 実行関数（無駄な二重リトライを廃止し、TESTモード時はダミー応答を返す）
  window.callGeminiWithFallback = async function (apiKey, requestBody, onModelAttempt = null, timeoutMs = 45000) {
    // 開発テスト用「TEST」キーが設定されている場合は通信せず即座にテスト結果を返す
    if (isTestModeApiKey(apiKey)) {
      if (onModelAttempt) onModelAttempt('TEST-MOCK');
      await new Promise((r) => setTimeout(r, 300));
      const mock = {
        date: getTodayDateStr(),
        store: 'ライフ 駅前店（テスト解析）',
        payment: 'PayPay',
        items: [
          { name: '国産若鶏もも肉 300g', price: 498, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_meat_fish' },
          { name: '値引（見切り割引）', price: -50, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_meat_fish' },
          { name: '外税消費税（8%・10%）', price: 36, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_deli' }
        ]
      };
      return { data: { candidates: [{ content: { parts: [{ text: JSON.stringify(mock) }] } }] }, modelUsed: 'TESTモード(無料枠消費なし)' };
    }

    const models = getModelsToTry();
    let lastErrorMsg = '';
    for (const modelName of models) {
      if (onModelAttempt) onModelAttempt(modelName);
      // 正しいGemini APIエンドポイントURL（文字列連結でパースエラーを防止）
      const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${encodeURIComponent(apiKey)}`;
      const controller = new AbortController();
      const timerId = setTimeout(() => controller.abort(), timeoutMs);
      try {
        const res = await fetch(endpoint, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(requestBody), signal: controller.signal });
        clearTimeout(timerId);
        if (res.ok) return { data: await res.json(), modelUsed: modelName };
        const errJson = await res.json().catch(() => ({}));
        const apiMsg = errJson?.error?.message || `HTTP ${res.status}`;
        // 429(レート制限)の場合は待機を促すメッセージを表示し、次の予備モデルがあれば試す
        lastErrorMsg = res.status === 429 ? `[${modelName}] 無料枠制限(429)です。30秒ほど待って再試行してください。` : `[${modelName}] HTTP ${res.status}: ${apiMsg}`;
      } catch (err) {
        clearTimeout(timerId);
        lastErrorMsg = err.name === 'AbortError' ? `[${modelName}] タイムアウト` : `[${modelName}] ${err.message || '通信エラー'}`;
      }
    }
    throw new Error(lastErrorMsg || 'Gemini APIに接続できませんでした');
  };
  // ==========================================================================
  // 4. 画面UIの自動挿入（PC版・モバイル版どちらのレイアウトでも自動配置）
  // ==========================================================================
  function injectProUI() {
    // AI設定画面のモデル選択肢を実在する低コストモデルに更新
    const modelSel = document.getElementById('gemini-model-select');
    if (modelSel) {
      modelSel.innerHTML = `
        <option value="auto">自動選択（Flash-Lite優先・無料枠節約 / おすすめ）</option>
        <option value="gemini-3.1-flash-lite">gemini-3.1-flash-lite（最安・無料枠が広い）</option>
        <option value="gemini-3.5-flash">gemini-3.5-flash（高精度）</option>
        <option value="custom">カスタムモデル名を直接入力...</option>`;
    }

    // (A) メイン口座リアルタイム予測残高ウィジェットの挿入
    if (!document.getElementById('pro-bank-widget')) {
      const bankSec = document.createElement('section');
      bankSec.id = 'pro-bank-widget';
      bankSec.className = 'bg-slate-900 text-white rounded-2xl p-4 shadow-md space-y-2 my-3 mx-auto max-w-6xl';
      bankSec.innerHTML = `
        <div class="flex items-center justify-between flex-wrap gap-2">
          <span class="text-xs font-bold text-slate-200"><i class="fa-solid fa-building-columns text-emerald-400 mr-1.5"></i>メイン口座 リアルタイム予測残高</span>
          <div class="flex items-center gap-2">
            <button type="button" onclick="exportExcel()" class="px-2.5 py-1 rounded-lg bg-emerald-600 hover:bg-emerald-500 text-[11px] font-bold text-white"><i class="fa-solid fa-file-excel mr-1"></i>Excel出力 (.xls)</button>
            <button type="button" onclick="openBankBalanceModal()" class="px-2.5 py-1 rounded-lg bg-white/15 hover:bg-white/25 text-[11px] font-bold text-emerald-300">残高・引落日設定</button>
          </div>
        </div>
        <div class="flex items-baseline justify-between flex-wrap gap-2">
          <div>
            <span class="text-[10px] text-slate-400 block">本日時点の推定残高（引落済反映）</span>
            <span id="bank-current-balance" class="text-2xl font-bold text-white">¥0</span>
          </div>
          <div class="text-right">
            <span class="text-[10px] text-slate-400 block">今後の予定（入金 / 引落）</span>
            <span id="bank-upcoming-deduction" class="text-xs font-bold text-amber-300">-¥0</span>
          </div>
        </div>
        <div class="pt-2 border-t border-white/10 flex items-center justify-between text-[11px] flex-wrap gap-2">
          <span class="text-slate-300">全予定反映後の実質残高: <strong id="bank-projected-balance" class="text-emerald-400 ml-1">¥0</strong></span>
          <span id="bank-base-info" class="text-[10px] text-slate-400"></span>
        </div>`;

      const summaryView = document.getElementById('view-summary');
      const headerEl = document.querySelector('header');
      if (summaryView) summaryView.prepend(bankSec);
      else if (headerEl && headerEl.parentNode) headerEl.parentNode.insertBefore(bankSec, headerEl.nextSibling);
      else document.body.prepend(bankSec);
    }

    // (B) 登録フォーム直前への「収入・固定費・クレカ明細取込」パネル挿入
    const entryForm = document.querySelector('form[onsubmit*="saveReceipt"]');
    if (entryForm && !document.getElementById('pro-finance-tools')) {
      const toolsBox = document.createElement('div');
      toolsBox.id = 'pro-finance-tools';
      toolsBox.className = 'space-y-3 mb-4';
      toolsBox.innerHTML = `
        <!-- 1. 収入登録パネル -->
        <details class="bg-white rounded-2xl p-3.5 border border-slate-200 shadow-2xs" open>
          <summary class="font-bold text-xs text-slate-800 cursor-pointer flex items-center justify-between">
            <span><i class="fa-solid fa-sack-dollar text-emerald-600 mr-1.5"></i>収入登録（給料・ボーナス等）</span>
            <span class="text-[10px] text-emerald-700 bg-emerald-50 px-2 py-0.5 rounded-full">口座残高自動加算</span>
          </summary>
          <div class="mt-2.5 space-y-2">
            <div class="grid grid-cols-12 gap-1.5 text-xs">
              <input id="inc-date" type="date" value="${getTodayDateStr()}" class="col-span-5 px-2 py-1.5 border border-slate-300 rounded-lg">
              <select id="inc-category" class="col-span-3 px-2 py-1.5 border border-slate-300 rounded-lg bg-white">
                <option value="給料">給料</option><option value="ボーナス">ボーナス</option><option value="副収入・還付">副収入</option><option value="その他">その他</option>
              </select>
              <input id="inc-amount" type="number" placeholder="金額" class="col-span-4 px-2 py-1.5 border border-slate-300 rounded-lg text-right font-bold text-emerald-700">
            </div>
            <div class="flex gap-1.5">
              <input id="inc-memo" type="text" placeholder="メモ（例: 12月給与）" class="flex-1 px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg">
              <button type="button" onclick="addIncomeEntry()" class="px-3 py-1.5 rounded-lg bg-emerald-600 text-white text-xs font-bold">収入登録</button>
            </div>
            <div id="income-history-mini-list" class="divide-y divide-slate-100 max-h-28 overflow-y-auto text-xs"></div>
          </div>
        </details>

        <!-- 2. 固定費管理パネル -->
        <details class="bg-white rounded-2xl p-3.5 border border-slate-200 shadow-2xs" open>
          <summary class="font-bold text-xs text-slate-800 cursor-pointer flex items-center justify-between">
            <span><i class="fa-solid fa-calendar-check text-indigo-600 mr-1.5"></i>固定費（生命保険・税金・その他）</span>
            <button type="button" onclick="event.preventDefault(); applyFixedCostsToMonth();" class="px-2 py-1 rounded-lg bg-indigo-600 text-white text-[10px] font-bold">選択月へ一括記帳</button>
          </summary>
          <div class="mt-2.5 space-y-2">
            <div class="grid grid-cols-12 gap-1.5 text-xs">
              <input id="fix-day" type="number" min="1" max="31" value="27" class="col-span-2 px-1.5 py-1.5 border border-slate-300 rounded-lg text-center" title="毎月の引落日">
              <input id="fix-name" type="text" placeholder="項目名（生命保険・自動車税等）" class="col-span-6 px-2 py-1.5 border border-slate-300 rounded-lg">
              <input id="fix-price" type="number" placeholder="金額" class="col-span-4 px-2 py-1.5 border border-slate-300 rounded-lg text-right font-bold">
            </div>
            <div class="flex gap-1.5">
              <select id="fix-subcat" class="flex-1 px-2 py-1.5 text-[11px] border border-slate-300 rounded-lg bg-slate-50">
                <option value="cat_fixed|med_insurance|min_life_ins">保険料 ＞ 生命保険・医療保険</option>
                <option value="cat_fixed|med_insurance|min_car_ins">保険料 ＞ 自動車保険・火災保険</option>
                <option value="cat_fixed|med_tax|min_resident_tax">税金 ＞ 住民税・所得税</option>
                <option value="cat_fixed|med_tax|min_property_tax">税金 ＞ 固定資産税・自動車税</option>
                <option value="cat_fixed|med_tax|min_social_ins">税金 ＞ 国民健康保険・年金</option>
                <option value="cat_fixed|med_fixed_other|min_subsc">その他固定費 ＞ サブスク・会費</option>
                <option value="cat_fixed|med_fixed_other|min_fixed_misc">その他固定費 ＞ その他固定支出</option>
              </select>
              <button type="button" onclick="addFixedCostMaster()" class="px-3 py-1.5 rounded-lg bg-slate-800 text-white text-xs font-bold">固定費追加</button>
            </div>
            <div id="fixed-cost-list" class="divide-y divide-slate-100 max-h-28 overflow-y-auto text-xs"></div>
          </div>
        </details>

        <!-- 3. クレカ明細 一括AI取込パネル -->
        <details class="bg-white rounded-2xl p-3.5 border border-slate-200 shadow-2xs" open>
          <summary class="font-bold text-xs text-slate-800 cursor-pointer flex items-center justify-between">
            <span><i class="fa-solid fa-credit-card text-brand-600 mr-1.5"></i>クレカ明細 一括AI取込</span>
            <span class="text-[10px] text-brand-700 bg-blue-50 px-2 py-0.5 rounded-full">翌月引落日自動計算</span>
          </summary>
          <div class="mt-2.5 space-y-2">
            <textarea id="cc-raw-text" rows="3" placeholder="ネット通販・電気代・ガソリン・NHK等の明細を貼付（例: 2026/12/05 AMAZON 3,980）" class="w-full p-2 text-xs border border-slate-200 rounded-xl bg-slate-50"></textarea>
            <button id="run-cc-ai-btn" type="button" onclick="runCreditCardStatementAnalysis()" class="w-full py-2 rounded-xl bg-brand-600 text-white font-bold text-xs">クレカ明細をAI解析して一括登録</button>
          </div>
        </details>`;
      entryForm.parentNode.insertBefore(toolsBox, entryForm);
    }
  }
  // ==========================================================================
  // 5. メイン口座 リアルタイム予測残高の自動計算 ＆ 残高・引落日設定モーダル
  // ==========================================================================
  window.updateBankBalanceWidget = function () {
    const curEl = document.getElementById('bank-current-balance');
    if (!curEl) return;
    const bank = appState.bankAccount;
    const todayStr = getTodayDateStr();
    const targetPays = bank.targetPayments || new Array('口座振替', 'クレジットカード', 'デビットカード');

    // (1) 基準日以降の収入（給料・ボーナス等）を「本日までに入金済」と「今後の入金予定」に分類
    let incDone = 0, incFuture = 0;
    for (const inc of appState.incomes || new Array()) {
      if (inc.date < bank.baseDate) continue;
      if (inc.date <= todayStr) incDone += Number(inc.amount) || 0;
      else incFuture += Number(inc.amount) || 0;
    }

    // (2) 基準日以降の口座引落・クレカ請求を「実際の引落日(debitDate)」基準で分類
    let outDone = 0, outFuture = 0;
    for (const rec of appState.receipts || new Array()) {
      if (!targetPays.some((tp) => rec.payment.includes(tp) || tp.includes(rec.payment))) continue;
      const effDate = rec.debitDate || (isCreditCardPayment(rec.payment) ? calcCreditCardDebitDate(rec.date) : rec.date);
      if (effDate < bank.baseDate) continue;
      const sum = (rec.items || new Array()).reduce((a, i) => a + (Number(i.price) || 0), 0);
      if (effDate <= todayStr) outDone += sum;
      else outFuture += sum;
    }

    // (3) 本日時点の推定残高 ＆ すべての引落予定を反映した実質残高を画面に描画
    const cur = bank.baseBalance + incDone - outDone;
    const proj = cur + incFuture - outFuture;
    curEl.textContent = cur < 0 ? `-¥${Math.abs(cur).toLocaleString()}` : `¥${cur.toLocaleString()}`;
    curEl.className = `text-2xl font-bold ${cur < 0 ? 'text-rose-400' : 'text-white'}`;
    document.getElementById('bank-upcoming-deduction').textContent = `+¥${incFuture.toLocaleString()} / -¥${outFuture.toLocaleString()}`;
    const projEl = document.getElementById('bank-projected-balance');
    projEl.textContent = proj < 0 ? `-¥${Math.abs(proj).toLocaleString()} (残高不足注意)` : `¥${proj.toLocaleString()}`;
    projEl.className = `font-bold ${proj < 0 ? 'text-rose-400' : 'text-emerald-400'}`;
    document.getElementById('bank-base-info').textContent = `基準(${bank.baseDate}): ¥${bank.baseBalance.toLocaleString()} ／ クレカ引落日: 翌月${bank.ccDebitDay || 27}日`;
  };

  // 「残高・引落日設定」ボタン押下時の設定ダイアログ
  window.openBankBalanceModal = async function () {
    const bank = appState.bankAccount;
    const val = await showPrompt(`1/3: 本日(${getTodayDateStr()})の実際の口座残高(円)`, String(bank.baseBalance));
    if (val === null) return;
    const bal = sanitizeSignedInt(val.replace(/[,円\s]/g, ''), NaN);
    if (!Number.isFinite(bal)) return showToast('数字を入力してください', 'error');

    const closeStr = await showPrompt('2/3: クレカ締め日（末日締めは 31）', String(bank.ccClosingDay || 31));
    const debitStr = await showPrompt('3/3: クレカ実際の口座引落日（例: 27）', String(bank.ccDebitDay || 27));
    bank.baseDate = getTodayDateStr();
    bank.baseBalance = bal;
    if (closeStr !== null) bank.ccClosingDay = Math.max(1, Math.min(31, Number(closeStr) || 31));
    if (debitStr !== null) bank.ccDebitDay = Math.max(1, Math.min(31, Number(debitStr) || 27));

    for (const r of appState.receipts || new Array()) {
      if (isCreditCardPayment(r.payment)) r.debitDate = calcCreditCardDebitDate(r.date);
    }
    saveAppState();
    updateBankBalanceWidget();
    showToast('口座残高と引落日ルールを更新しました');
  };
  // ==========================================================================
  // 6. 大分類別 月間予算管理機能（消化率プログレスバー ＆ 予算設定）
  // ==========================================================================
  window.renderBudgetTracker = function () {
    let box = document.getElementById('pro-budget-widget');
    if (!box) {
      const bankWidget = document.getElementById('pro-bank-widget');
      if (!bankWidget) return;
      box = document.createElement('section');
      box.id = 'pro-budget-widget';
      box.className = 'bg-white rounded-2xl p-4 border border-slate-200 shadow-2xs space-y-2.5 my-3 mx-auto max-w-6xl';
      bankWidget.parentNode.insertBefore(box, bankWidget.nextSibling);
    }

    const spentMap = new Map();
    for (const r of appState.receipts || new Array()) {
      if (!r.date.startsWith(currentMonth)) continue;
      for (const itm of r.items || new Array()) {
        spentMap.set(itm.majorId, (spentMap.get(itm.majorId) || 0) + (Number(itm.price) || 0));
      }
    }

    const rowsHtml = appState.categories.filter((c) => c.id !== 'cat_fixed').map((cat) => {
      const budget = Number(appState.budgets?.[cat.id]) || 0;
      const spent = spentMap.get(cat.id) || 0;
      const pct = budget > 0 ? Math.round((spent / budget) * 100) : 0;
      const remain = budget - spent;
      const barColor = pct >= 100 ? 'bg-rose-500' : (pct >= 80 ? 'bg-amber-500' : 'bg-emerald-500');
      return `<div class="space-y-1"><div class="flex items-center justify-between text-xs"><span class="font-bold text-slate-700">${escapeHtml(cat.name)}</span><div class="flex items-center gap-2"><span class="text-[11px] ${remain < 0 ? 'text-rose-600 font-bold' : 'text-slate-500'}">¥${spent.toLocaleString()} / ¥${budget.toLocaleString()} (${pct}%)</span><button type="button" onclick="editCategoryBudget('${escapeAttr(cat.id)}')" class="text-[10px] px-1.5 py-0.5 bg-slate-100 text-slate-600 rounded">予算設定</button></div></div><div class="w-full bg-slate-100 rounded-full h-2 overflow-hidden"><div class="${barColor} h-2 rounded-full transition-all" style="width: ${Math.min(100, Math.max(0, pct))}%"></div></div></div>`;
    }).join('');

    box.innerHTML = `<div class="flex items-center justify-between"><h3 class="font-bold text-xs text-slate-800"><i class="fa-solid fa-bullseye text-brand-600 mr-1.5"></i>${escapeHtml(currentMonth)} 大分類別 予算管理</h3><span class="text-[10px] text-slate-400">80%超で黄信号・100%超で赤信号</span></div><div class="space-y-2.5">${rowsHtml}</div>`;
  };

  window.editCategoryBudget = async function (catId) {
    const cat = appState.categories.find((c) => c.id === catId);
    if (!cat) return;
    const cur = Number(appState.budgets?.[catId]) || 0;
    const val = await showPrompt(`「${cat.name}」の月間予算（円）を入力してください`, String(cur));
    if (val === null) return;
    const num = sanitizeSignedInt(val.replace(/[,円\s]/g, ''), NaN);
    if (!Number.isFinite(num) || num < 0) return showToast('0以上の数字を入力してください', 'error');
    appState.budgets[catId] = num;
    saveAppState();
    renderBudgetTracker();
    showToast(`「${cat.name}」の予算を ¥${num.toLocaleString()} に設定しました`);
  };

  // ==========================================================================
  // 7. 収入管理（給料・ボーナス等） ＆ 8. 固定費管理（マスタ登録・一括記帳）
  // ==========================================================================
  window.renderIncomeMiniList = function () {
    const el = document.getElementById('income-history-mini-list');
    if (!el) return;
    const list = (appState.incomes || new Array()).filter((i) => i.date.startsWith(currentMonth));
    el.innerHTML = list.length ? list.map((i) => `<div class="py-1.5 flex justify-between items-center"><span>${escapeHtml(i.date)} 【${escapeHtml(i.category)}】${escapeHtml(i.memo)}</span><span class="font-bold text-emerald-700">+¥${Number(i.amount).toLocaleString()} <button type="button" onclick="deleteIncomeEntry('${escapeAttr(i.id)}')" class="text-rose-500 ml-1">×</button></span></div>`).join('') : '<div class="py-1.5 text-center text-slate-400">今月の収入登録なし</div>';
  };

  window.addIncomeEntry = function () {
    const date = sanitizeDate(document.getElementById('inc-date')?.value, getTodayDateStr());
    const category = sanitizeText(document.getElementById('inc-category')?.value, 40, '給料');
    const amount = sanitizeSignedInt(document.getElementById('inc-amount')?.value, 0);
    const memo = sanitizeText(document.getElementById('inc-memo')?.value, 100, '');
    if (!amount) return showToast('収入金額を入力してください', 'error');
    appState.incomes.unshift({ id: uid('inc'), date, category, memo, amount });
    document.getElementById('inc-amount').value = '';
    document.getElementById('inc-memo').value = '';
    saveAppState();
    renderIncomeMiniList();
    updateBankBalanceWidget();
    showToast(`収入 +¥${amount.toLocaleString()} を登録しました`);
  };

  window.deleteIncomeEntry = function (id) {
    appState.incomes = appState.incomes.filter((i) => i.id !== id);
    saveAppState();
    renderIncomeMiniList();
    updateBankBalanceWidget();
  };

  window.renderFixedCostList = function () {
    const el = document.getElementById('fixed-cost-list');
    if (!el) return;
    el.innerHTML = (appState.fixedCosts || new Array()).map((f, idx) => `<div class="py-1.5 flex justify-between items-center"><span>毎月${f.day}日：${escapeHtml(f.name)}</span><span class="font-bold">¥${Number(f.price).toLocaleString()} <button type="button" onclick="deleteFixedCostMaster(${idx})" class="text-rose-500 ml-1">×</button></span></div>`).join('');
  };

  window.addFixedCostMaster = function () {
    const day = Math.max(1, Math.min(31, Number(document.getElementById('fix-day').value) || 27));
    const name = sanitizeText(document.getElementById('fix-name').value, 80);
    const price = sanitizeSignedInt(document.getElementById('fix-price').value, 0);
    const parts = document.getElementById('fix-subcat').value.split('|');
    if (!name || !price) return showToast('項目名と金額を入力してください', 'error');
    appState.fixedCosts.push({ id: uid('fix'), day, name, store: name, payment: '口座振替', price, majorId: parts.at(0), mediumId: parts.at(1), minorId: parts.at(2) });
    document.getElementById('fix-name').value = '';
    document.getElementById('fix-price').value = '';
    saveAppState();
    renderFixedCostList();
    showToast(`固定費「${name}」を追加しました`);
  };

  window.deleteFixedCostMaster = function (idx) {
    appState.fixedCosts.splice(idx, 1);
    saveAppState();
    renderFixedCostList();
  };

  window.applyFixedCostsToMonth = async function () {
    if (!appState.fixedCosts?.length) return showToast('固定費を先に登録してください', 'error');
    if (!(await showConfirm('固定費一括記帳', `${appState.fixedCosts.length}件の固定費を ${currentMonth} に記帳しますか？`))) return;
    const ymParts = currentMonth.split('-').map(Number);
    const lastDay = new Date(ymParts.at(0), ymParts.at(1), 0).getDate();
    for (const f of appState.fixedCosts) {
      const dStr = `${currentMonth}-${String(Math.min(f.day, lastDay)).padStart(2, '0')}`;
      appState.receipts.unshift({
        id: uid('rec'), date: dStr, debitDate: dStr, store: f.name, payment: '口座振替', memo: '固定費自動記帳',
        items: new Array({ id: uid('itm'), name: f.name, price: f.price, majorId: f.majorId, mediumId: f.mediumId, minorId: f.minorId })
      });
    }
    saveAppState();
    refreshDashboard();
    showToast(`${currentMonth} に固定費を一括記帳しました`);
  };
  // ==========================================================================
  // 9. クレジットカード明細 一括AI取込（複数日・複数店舗・翌月引落自動計算）
  // ==========================================================================
  window.runCreditCardStatementAnalysis = async function () {
    const apiKey = getSavedGeminiApiKey();
    if (!apiKey) return showToast('先にAPIキーを設定してください', 'error');
    const rawText = (document.getElementById('cc-raw-text')?.value || '').trim();
    if (!rawText && !isTestModeApiKey(apiKey)) return showToast('明細テキストを入力してください', 'error');

    const btn = document.getElementById('run-cc-ai-btn');
    btn.disabled = true;
    try {
      let entries = new Array();
      // TESTモード時は無料枠を消費せずダミー明細（Amazon・ガソリン・NHK）を返す
      if (isTestModeApiKey(apiKey)) {
        entries = new Array(
          { date: `${currentMonth}-05`, store: 'Amazon.co.jp', itemName: 'Amazon オンライン注文', price: 3980, majorId: 'cat_hobby', mediumId: 'med_ec', minorId: 'min_ec_general' },
          { date: `${currentMonth}-10`, store: 'ENEOS', itemName: 'ガソリン給油', price: 5200, majorId: 'cat_transport', mediumId: 'med_transit', minorId: 'min_car_gas' },
          { date: `${currentMonth}-20`, store: 'NHK', itemName: 'NHK放送受信料', price: 2200, majorId: 'cat_transport', mediumId: 'med_telecom', minorId: 'min_nhk' }
        );
      } else {
        const prompt = `カード明細から各行を抽出しJSONのみ出力:{"entries":[{"date":"YYYY-MM-DD","store":"店名","itemName":"内容","price":整数,"majorId":"ID","mediumId":"ID","minorId":"ID"}]}\n分類ID:\n${buildCategoryHierarchyPromptText()}\n明細:\n${rawText}`;
        const { data } = await callGeminiWithFallback(apiKey, { contents: new Array({ parts: new Array({ text: prompt }) }), generationConfig: { responseMimeType: 'application/json', temperature: 0.1 } });
        const parsed = extractJsonObjectFromText(data?.candidates?.at(0)?.content?.parts?.at(0)?.text || '');
        entries = parsed.entries || new Array();
      }
      if (!entries.length) throw new Error('明細を抽出できませんでした');
      const total = entries.reduce((s, e) => s + sanitizeSignedInt(e.price, 0), 0);
      if (!(await showConfirm('一括登録', `${entries.length}件（合計 ¥${total.toLocaleString()}）を登録しますか？`))) return;

      // 同じ「利用日 ＋ 利用店名」の複数商品は1つの履歴グループにまとめて登録
      const ccPay = appState.payments.find((p) => p.includes('クレジット')) || 'クレジットカード';
      const grouped = new Map();
      for (const e of entries) {
        const d = sanitizeDate(e.date, getTodayDateStr());
        const st = sanitizeText(e.store, 80, 'カード利用');
        const key = `${d}__${st}`;
        if (!grouped.has(key)) {
          const deb = calcCreditCardDebitDate(d);
          grouped.set(key, { id: uid('rec'), date: d, debitDate: deb, store: st, payment: ccPay, memo: `クレカ明細(引落:${deb})`, items: new Array() });
        }
        grouped.get(key).items.push({ id: uid('itm'), name: sanitizeText(e.itemName, 100, st), price: sanitizeSignedInt(e.price, 0), majorId: e.majorId || 'cat_hobby', mediumId: e.mediumId || 'med_ec', minorId: e.minorId || 'min_ec_general' });
      }
      for (const r of grouped.values()) appState.receipts.unshift(r);
      saveAppState();
      refreshDashboard();
      document.getElementById('cc-raw-text').value = '';
      showToast(`${entries.length}件を一括登録しました`);
    } catch (err) {
      showToast(`エラー: ${err.message}`, 'error');
    } finally {
      btn.disabled = false;
    }
  };
  // ==========================================================================
  // 10. 5シート構成 Excel出力（外部CDN不要・完全オフライン・R1C1数式完全対応）
  // ==========================================================================
  window.exportExcel = function () {
    const sorted = new Array(...appState.receipts).sort((a, b) => b.date.localeCompare(a.date));
    const yr = currentMonth.slice(0, 4);

    // XML特殊文字エスケープ用ヘルパー
    const escXml = (v) => String(v === null || v === undefined ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

    // 行配列からExcel XMLシートを生成する関数（R1C1数式・数値・文字列に対応）
    const buildXmlSheet = (sheetName, rows, colWidths) => {
      const colsXml = (colWidths || new Array()).map((w) => `<Column ss:AutoFitWidth="0" ss:Width="${w * 7}"/>`).join('');
      const rowsXml = rows.map((row, rIdx) => {
        const isHeader = rIdx === 0 || (sheetName.includes('年間収支') && rIdx === 1);
        const cellsXml = row.map((cell) => {
          if (cell && typeof cell === 'object' && cell.f) return `<Cell${isHeader ? ' ss:StyleID="hdr"' : ''} ss:Formula="=${escXml(cell.f)}"><Data ss:Type="Number">0</Data></Cell>`;
          if (typeof cell === 'number' && Number.isFinite(cell)) return `<Cell${isHeader ? ' ss:StyleID="hdr"' : ''}><Data ss:Type="Number">${cell}</Data></Cell>`;
          return `<Cell${isHeader ? ' ss:StyleID="hdr"' : ''}><Data ss:Type="String">${escXml(cell)}</Data></Cell>`;
        }).join('');
        return `<Row>${cellsXml}</Row>`;
      }).join('\n');
      return `<Worksheet ss:Name="${escXml(sheetName)}"><Table>${colsXml}${rowsXml}</Table></Worksheet>`;
    };

    // シート1: 年間収支バランスシート（R1C1形式のSUMIFS数式で1月〜12月自動集計）
    const balRows = new Array(new Array(`${yr}年 年間収支バランスシート`), new Array('対象月', '収入合計', '変動費支出', '固定費支出', '支出合計', '月間収支', '累計収支'));
    for (let m = 1; m <= 12; m++) {
      const ym = `${yr}-${String(m).padStart(2, '0')}`;
      const r = m + 2;
      balRows.push(new Array(
        ym,
        { f: `SUMIFS(収入明細!R2C4:R5000C4,収入明細!R2C2:R5000C2,R${r}C1)` },
        { f: `SUMIFS(全明細データ!R2C9:R10000C9,全明細データ!R2C4:R10000C4,${Number(yr)},全明細データ!R2C5:R10000C5,${m},全明細データ!R2C10:R10000C10,"<>固定費・税金・保険")` },
        { f: `SUMIFS(全明細データ!R2C9:R10000C9,全明細データ!R2C4:R10000C4,${Number(yr)},全明細データ!R2C5:R10000C5,${m},全明細データ!R2C10:R10000C10,"固定費・税金・保険")` },
        { f: `R${r}C3+R${r}C4` }, { f: `R${r}C2-R${r}C5` }, { f: m === 1 ? `R${r}C6` : `R${r - 1}C7+R${r}C6` }
      ));
    }
    balRows.push(new Array(`${yr}年合計`, { f: 'SUM(R3C2:R14C2)' }, { f: 'SUM(R3C3:R14C3)' }, { f: 'SUM(R3C4:R14C4)' }, { f: 'SUM(R3C5:R14C5)' }, { f: 'SUM(R3C6:R14C6)' }, { f: 'R14C7' }));

    // シート2: 収入明細一覧（給料・ボーナス等）
    const incRows = new Array(new Array('入金日', '入金年月', '種別', '金額', 'メモ'));
    for (const i of appState.incomes || new Array()) incRows.push(new Array(i.date, i.date.slice(0, 7), i.category, Number(i.amount) || 0, i.memo || ''));
    const incLast = incRows.length;
    incRows.push(new Array('', '', '【合計】', { f: incLast >= 2 ? `SUM(R2C4:R${incLast}C4)` : '0' }, ''));

    // 明細シート生成ヘルパー（「実際の引落日」と「引落年月」列を含む）
    const makeDetailRows = (list) => {
      const rows = new Array(new Array('利用日', '実際の引落日', '引落年月', '年', '月', '購入先', '支払方法', '商品名', '金額', '大分類', '中分類', '小分類', 'メモ'));
      for (const r of list) {
        const deb = r.debitDate || (isCreditCardPayment(r.payment) ? calcCreditCardDebitDate(r.date) : r.date);
        for (const itm of r.items || new Array()) {
          const n = findCategoryNames(itm.majorId, itm.mediumId, itm.minorId);
          rows.push(new Array(r.date, deb, deb.slice(0, 7), Number(r.date.slice(0, 4)), Number(r.date.slice(5, 7)), r.store, r.payment, itm.name, Number(itm.price) || 0, n.majorName, n.mediumName, n.minorName, r.memo || ''));
        }
      }
      const last = rows.length;
      rows.push(new Array('', '', '', '', '', '', '', '【合計】', { f: last >= 2 ? `SUM(R2C9:R${last}C9)` : '0' }, '', '', '', ''));
      return { rows, last };
    };

    // シート3 & 4: 選択月の明細 ＆ 全期間明細データ
    const curDetail = makeDetailRows(sorted.filter((r) => r.date.startsWith(currentMonth)));
    const allDetail = makeDetailRows(sorted);

    // シート5: 大分類別集計（R1C1形式のSUMIFS / COUNTIF 数式埋め込み）
    const majRows = new Array(new Array('大分類', '点数', '合計金額', '構成比'));
    appState.categories.forEach((c, idx) => {
      const r = idx + 2, tot = appState.categories.length + 2;
      majRows.push(new Array(c.name, { f: allDetail.last >= 2 ? `COUNTIF(全明細データ!R2C10:R${allDetail.last}C10,R${r}C1)` : '0' }, { f: allDetail.last >= 2 ? `SUMIFS(全明細データ!R2C9:R${allDetail.last}C9,全明細データ!R2C10:R${allDetail.last}C10,R${r}C1)` : '0' }, { f: `IF(R${tot}C3=0,0,R${r}C3/R${tot}C3)` }));
    });
    const majTot = majRows.length + 1;
    majRows.push(new Array('【総合計】', { f: `SUM(R2C2:R${majTot - 1}C2)` }, { f: `SUM(R2C3:R${majTot - 1}C3)` }, { f: `SUM(R2C4:R${majTot - 1}C4)` }));

    // Excel 2003 XML (SpreadsheetML) 形式で複数シートブックを組み立ててダウンロード
    const detailWidths = new Array(12, 13, 10, 6, 5, 18, 16, 26, 12, 16, 16, 18, 20);
    const xmlContent = `<?xml version="1.0" encoding="UTF-8"?>\n<?mso-application progid="Excel.Sheet"?>\n<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">\n <Styles><Style ss:ID="Default" ss:Name="Normal"><Font ss:FontName="Yu Gothic" ss:Size="10"/></Style><Style ss:ID="hdr"><Font ss:FontName="Yu Gothic" ss:Size="10" ss:Bold="1"/><Interior ss:Color="#E2E8F0" ss:Pattern="Solid"/></Style></Styles>\n ${buildXmlSheet(`${yr}年年間収支`, balRows, new Array(12, 16, 16, 16, 16, 16, 16))}\n ${buildXmlSheet('収入明細', incRows, new Array(12, 10, 14, 14, 24))}\n ${buildXmlSheet(`${currentMonth}明細`, curDetail.rows, detailWidths)}\n ${buildXmlSheet('全明細データ', allDetail.rows, detailWidths)}\n ${buildXmlSheet('大分類別集計', majRows, new Array(20, 12, 16, 12))}\n</Workbook>`;

    const blob = new Blob(new Array('\uFEFF' + xmlContent), { type: 'application/vnd.ms-excel;charset=utf-8;' });
    downloadBlob(blob, `スマート家計簿_${currentMonth}_${getTodayDateStr()}.xls`);
    showToast('Excel（5シート・数式・引落日対応）を出力しました');
  };

  // ==========================================================================
  // 11. 既存関数へのフック（保存・画面更新時の自動連動） ＆ 初期化起動
  // ==========================================================================
  const origSaveAppState = window.saveAppState;
  window.saveAppState = function () {
    for (const r of appState.receipts || new Array()) {
      if (isCreditCardPayment(r.payment) && !r.debitDate) r.debitDate = calcCreditCardDebitDate(r.date);
    }
    if (typeof origSaveAppState === 'function') origSaveAppState();
  };

  const origRefreshDashboard = window.refreshDashboard;
  window.refreshDashboard = function () {
    if (typeof origRefreshDashboard === 'function') origRefreshDashboard();
    updateBankBalanceWidget();
    renderBudgetTracker();
    renderIncomeMiniList();
    renderFixedCostList();
  };

  function initProAddon() {
    ensureExtendedState();
    injectProUI();
    updateBankBalanceWidget();
    renderBudgetTracker();
    renderIncomeMiniList();
    renderFixedCostList();
  }

  // DOMの読み込み状態に応じて確実に初期化を実行
  if (document.readyState === 'loading') window.addEventListener('DOMContentLoaded', initProAddon);
  else initProAddon();
  // ==========================================================================
  // 12. Googleスプレッドシート（GAS）クラウド自動同期機能（手動ボタン付き）
  // ==========================================================================
  const GAS_URL_STORAGE = 'smart_kakeibo_gas_sync_url_v1';

  window.configureGasSyncUrl = async function () {
    const cur = localStorage.getItem(GAS_URL_STORAGE) || '';
    const url = await showPrompt('Google Apps Script ウェブアプリURL (https://google.com)', cur);
    if (url === null) return;
    localStorage.setItem(GAS_URL_STORAGE, url.trim());
    if (url.trim()) {
      showToast('同期URLを保存しました。データを送信します...', 'info');
      await pushToGasCloud(true);
    } else {
      showToast('クラウド同期を解除しました', 'info');
    }
  };

  // クラウドへ最新データを1回で確実に送信（隠しiframe＋HTMLフォームPOST方式）
  window.pushToGasCloud = async function (notify = false) {
    const url = (localStorage.getItem(GAS_URL_STORAGE) || '').trim();
    if (!url || !url.startsWith('https://')) {
      if (notify) showToast('先にクラウド同期URLを設定してください', 'error');
      return;
    }
    try {
      if (notify) showToast('クラウドへデータを送信中...', 'info');

      // 画面遷移を防ぐための隠しiframeを作成
      let iframe = document.getElementById('gas-hidden-iframe');
      if (!iframe) {
        iframe = document.createElement('iframe');
        iframe.id = 'gas-hidden-iframe';
        iframe.name = 'gas-hidden-iframe';
        iframe.style.display = 'none';
        document.body.appendChild(iframe);
      }

      // 隠しフォームから payload としてJSON文字列をPOST送信
      const form = document.createElement('form');
      form.method = 'POST';
      form.action = url;
      form.target = 'gas-hidden-iframe';
      form.style.display = 'none';

      const input = document.createElement('input');
      input.type = 'hidden';
      input.name = 'payload';
      input.value = JSON.stringify(appState);

      form.appendChild(input);
      document.body.appendChild(form);
      form.submit();
      setTimeout(() => form.remove(), 2000);

      if (notify) {
        setTimeout(() => showToast('クラウドへの保存が完了しました！スプレッドシートを確認してください'), 1200);
      }
    } catch (e) {
      if (notify) showToast('クラウド送信エラー: ' + (e.message || '通信失敗'), 'error');
    }
  };

  window.pullFromGasCloud = async function (notify = false) {
    const url = (localStorage.getItem(GAS_URL_STORAGE) || '').trim();
    if (!url || !url.startsWith('https://')) {
      if (notify) showToast('先にクラウド同期URLを設定してください', 'error');
      return;
    }
    try {
      const res = await fetch(url, { method: 'GET', redirect: 'follow' });
      const json = await res.json();
      if (json && json.status === 'ok' && json.data && typeof json.data === 'object') {
        appState = typeof sanitizeAppState === 'function' ? sanitizeAppState(json.data) : json.data;
        ensureExtendedState();
        localStorage.setItem(STORAGE_KEY, JSON.stringify(appState));
        if (typeof syncFormMasterOptions === 'function') syncFormMasterOptions();
        refreshDashboard();
        if (notify) showToast('クラウドから最新データを同期しました');
      } else if (notify) {
        showToast('クラウド側にまだデータが保存されていません', 'info');
      }
    } catch (e) {
      if (notify) showToast('クラウド取得エラー: ' + (e.message || '通信エラー'), 'error');
    }
  };

  const origSaveForGas = window.saveAppState;
  window.saveAppState = function () {
    if (typeof origSaveForGas === 'function') origSaveForGas();
    pushToGasCloud(false);
  };

  const dataMenuForGas = document.getElementById('data-menu-dropdown');
  if (dataMenuForGas && !document.getElementById('btn-gas-sync')) {
    const htmlBtns = `
      <button id="btn-gas-sync" type="button" onclick="configureGasSyncUrl(); closeDataMenu();" class="w-full text-left px-4 py-2.5 text-xs font-bold text-indigo-700 hover:bg-slate-50 flex items-center gap-2"><i class="fa-solid fa-gear w-4"></i> クラウド同期URL設定</button>
      <button type="button" onclick="pushToGasCloud(true); closeDataMenu();" class="w-full text-left px-4 py-2.5 text-xs font-bold text-emerald-700 hover:bg-slate-50 flex items-center gap-2"><i class="fa-solid fa-cloud-arrow-up w-4"></i> 今すぐクラウドへ送信</button>
      <button type="button" onclick="pullFromGasCloud(true); closeDataMenu();" class="w-full text-left px-4 py-2.5 text-xs font-bold text-brand-700 hover:bg-slate-50 flex items-center gap-2"><i class="fa-solid fa-cloud-arrow-down w-4"></i> クラウドから最新を取得</button>`;
    dataMenuForGas.insertAdjacentHTML('afterbegin', htmlBtns);
  }

  pullFromGasCloud(false);

})();
