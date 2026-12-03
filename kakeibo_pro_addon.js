// ============================================================================
// スマート家計簿 Pro 統合拡張モジュール (kakeibo_pro_addon.js)
// 機能: 無料枠節約AI / TESTモード / リアルタイム口座残高 / クレカ翌月引落計算 /
//       固定費一括記帳 / 収入管理 / クレカ明細AI一括取込 / 7シートExcel出力
// ============================================================================

(function () {
  // 1. 実在・低コストモデルへの上書き
  if (typeof FALLBACK_MODELS !== 'undefined') {
    FALLBACK_MODELS.length = 0;
    FALLBACK_MODELS.push('gemini-3.1-flash-lite', 'gemini-3.5-flash');
  }

  window.isTestModeApiKey = function (key) {
    return String(key || '').trim().toUpperCase() === 'TEST';
  };

  window.isCreditCardPayment = function (paymentName) {
    return String(paymentName || '').includes('クレジット');
  };

  // クレカ利用日から実際の口座引落日を自動計算
  window.calcCreditCardDebitDate = function (purchaseDateStr) {
    const bank = appState.bankAccount || {};
    const closingDay = Number(bank.ccClosingDay) || 31;
    const debitDay = Number(bank.ccDebitDay) || 27;
    const [y, m, d] = String(purchaseDateStr || '').split('-').map(Number);
    if (!y || !m || !d) return purchaseDateStr;

    const monthsToAdd = (closingDay < 31 && d > closingDay) ? 2 : 1;
    const targetYear = y + Math.floor((m - 1 + monthsToAdd) / 12);
    const targetMonth = ((m - 1 + monthsToAdd) % 12) + 1;
    const lastDay = new Date(targetYear, targetMonth, 0).getDate();
    return `${targetYear}-${String(targetMonth).padStart(2, '0')}-${String(Math.min(debitDay, lastDay)).padStart(2, '0')}`;
  };

  // 2. 拡張データ（固定費・収入・口座残高・新カテゴリ）の初期化補完
  function ensureExtendedState() {
    if (!appState || typeof appState !== 'object') return;
    const ym = typeof getTodayMonthStr === 'function' ? getTodayMonthStr() : '2026-12';

    // 固定費・NHK・ネット通販カテゴリの自動追加
    if (!appState.categories.some((c) => c.id === 'cat_fixed')) {
      appState.categories.push({
        id: 'cat_fixed',
        name: '固定費・税金・保険',
        mediums: [
          { id: 'med_insurance', name: '保険料', minors: [{ id: 'min_life_ins', name: '生命保険・医療保険' }, { id: 'min_car_ins', name: '自動車保険・火災保険' }] },
          { id: 'med_tax', name: '税金・社会保険', minors: [{ id: 'min_resident_tax', name: '住民税・所得税' }, { id: 'min_property_tax', name: '固定資産税・自動車税' }, { id: 'min_social_ins', name: '国民健康保険・年金' }] },
          { id: 'med_fixed_other', name: 'その他固定費', minors: [{ id: 'min_subsc', name: 'サブスク・会費' }, { id: 'min_fixed_misc', name: 'その他固定支出' }] }
        ]
      });
    }
    const transCat = appState.categories.find((c) => c.id === 'cat_transport');
    const telMed = transCat?.mediums?.find((m) => m.id === 'med_telecom');
    if (telMed && !telMed.minors.some((n) => n.id === 'min_nhk')) {
      telMed.minors.push({ id: 'min_nhk', name: 'NHK受信料・放送視聴料' });
    }
    const hobbyCat = appState.categories.find((c) => c.id === 'cat_hobby');
    if (hobbyCat && !hobbyCat.mediums.some((m) => m.id === 'med_ec')) {
      hobbyCat.mediums.push({
        id: 'med_ec',
        name: 'ネットショッピング',
        minors: [{ id: 'min_ec_general', name: 'Amazon・楽天・Yahoo!等' }, { id: 'min_ec_other', name: 'その他通販' }]
      });
    }

    if (!Array.isArray(appState.fixedCosts)) {
      appState.fixedCosts = [
        { id: 'fix_1', day: 27, name: '生命保険料', store: '保険会社引落', payment: '口座振替', price: 12000, majorId: 'cat_fixed', mediumId: 'med_insurance', minorId: 'min_life_ins' },
        { id: 'fix_2', day: 31, name: '住民税（積立・期別）', store: '自治体納付', payment: '口座振替', price: 15000, majorId: 'cat_fixed', mediumId: 'med_tax', minorId: 'min_resident_tax' }
      ];
    }
    if (!Array.isArray(appState.incomes)) {
      appState.incomes = [];
    }
    if (!appState.bankAccount || typeof appState.bankAccount !== 'object') {
      appState.bankAccount = {
        baseDate: `${ym}-01`,
        baseBalance: 300000,
        targetPayments: ['口座振替', 'クレジットカード', 'デビットカード'],
        ccClosingDay: 31,
        ccDebitDay: 27
      };
    }
  }

  // 3. 画像軽量化＆AI呼び出しの最適化（無料枠節約・TESTモード対応）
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
    ctx.filter = 'grayscale(100%) contrast(1.2) brightness(1.05)';
    ctx.drawImage(imgElement, 0, 0, w, h);
    ctx.filter = 'none';
    return canvas.toDataURL('image/jpeg', 0.72).split(',')[1];
  };

  window.callGeminiWithFallback = async function (apiKey, requestBody, onModelAttempt = null, timeoutMs = 45000) {
    if (isTestModeApiKey(apiKey)) {
      if (onModelAttempt) onModelAttempt('TEST-MOCK');
      await new Promise((r) => setTimeout(r, 350));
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
      const endpoint = 'https://googleapis.com' + encodeURIComponent(modelName) + ':generateContent?key=' + encodeURIComponent(apiKey);
      const controller = new AbortController();
      const timerId = setTimeout(() => controller.abort(), timeoutMs);
      try {
        const res = await fetch(endpoint, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(requestBody), signal: controller.signal });
        clearTimeout(timerId);
        if (res.ok) return { data: await res.json(), modelUsed: modelName };
        const errJson = await res.json().catch(() => ({}));
        const apiMsg = errJson?.error?.message || `HTTP ${res.status}`;
        lastErrorMsg = res.status === 429 ? `[${modelName}] 無料枠制限(429)です。30秒ほど待って再試行してください。` : `[${modelName}] HTTP ${res.status}: ${apiMsg}`;
      } catch (err) {
        clearTimeout(timerId);
        lastErrorMsg = err.name === 'AbortError' ? `[${modelName}] タイムアウト` : `[${modelName}] ${err.message || '通信エラー'}`;
      }
    }
    throw new Error(lastErrorMsg || 'Gemini APIに接続できませんでした');
  };

  // 4. UIの自動注入（口座残高パネル・収入管理・固定費・クレカ明細一括取込・Excelボタン）
  function injectProUI() {
    // モデル選択肢の書き換え
    const modelSel = document.getElementById('gemini-model-select');
    if (modelSel) {
      modelSel.innerHTML = `
        <option value="auto">自動選択（Flash-Lite優先・無料枠節約 / おすすめ）</option>
        <option value="gemini-3.1-flash-lite">gemini-3.1-flash-lite（最安・無料枠が広い）</option>
        <option value="gemini-3.5-flash">gemini-3.5-flash（高精度）</option>
        <option value="custom">カスタムモデル名を直接入力...</option>`;
    }

    // Excel出力ボタンをデータメニュー、または既存の「CSV出力」ボタンの隣に追加
    const dataMenu = document.getElementById('data-menu-dropdown');
    if (dataMenu && !document.getElementById('btn-export-excel')) {
      const btn = document.createElement('button');
      btn.id = 'btn-export-excel';
      btn.type = 'button';
      btn.className = 'w-full text-left px-4 py-2.5 hover:bg-slate-50 flex items-center gap-2 font-bold text-emerald-700';
      btn.innerHTML = '<i class="fa-solid fa-file-excel w-4"></i> Excel形式で出力 (.xlsx)';
      btn.onclick = () => { exportExcel(); if (typeof closeDataMenu === 'function') closeDataMenu(); };
      dataMenu.prepend(btn);
    }

    // パソコン版など、ヘッダーにCSV出力ボタンが直接並んでいる場合の自動追加
    const csvBtn = document.querySelector('button[onclick*="exportCSV"]');
    if (csvBtn && !dataMenu && !document.getElementById('btn-export-excel-pc')) {
      const pcBtn = document.createElement('button');
      pcBtn.id = 'btn-export-excel-pc';
      pcBtn.type = 'button';
      pcBtn.className = csvBtn.className;
      pcBtn.innerHTML = '<i class="fa-solid fa-file-excel text-emerald-600 mr-1"></i> Excel出力 (.xlsx)';
      pcBtn.onclick = () => exportExcel();
      csvBtn.parentNode.insertBefore(pcBtn, csvBtn);
    }

    // 集計画面にリアルタイム口座残高ウィジェットを注入
    const summaryView = document.getElementById('view-summary');
    if (summaryView && !document.getElementById('pro-bank-widget')) {
      const bankSec = document.createElement('section');
      bankSec.id = 'pro-bank-widget';
      bankSec.className = 'bg-slate-900 text-white rounded-2xl p-4 shadow-md space-y-2.5';
      bankSec.innerHTML = `
        <div class="flex items-center justify-between">
          <span class="text-xs font-bold text-slate-200"><i class="fa-solid fa-building-columns text-emerald-400 mr-1.5"></i>メイン口座 リアルタイム予測残高</span>
          <button type="button" onclick="openBankBalanceModal()" class="px-2.5 py-1 rounded-lg bg-white/10 text-[11px] font-bold text-emerald-300">残高・引落日設定</button>
        </div>
        <div class="flex items-baseline justify-between">
          <div>
            <span class="text-[10px] text-slate-400 block">本日時点の推定残高（引落済反映）</span>
            <span id="bank-current-balance" class="text-2xl font-bold text-white">¥0</span>
          </div>
          <div class="text-right">
            <span class="text-[10px] text-slate-400 block">今後の予定（入金 / 引落）</span>
            <span id="bank-upcoming-deduction" class="text-xs font-bold text-amber-300">-¥0</span>
          </div>
        </div>
        <div class="pt-2 border-t border-white/10 flex items-center justify-between text-[11px]">
          <span class="text-slate-300">全予定反映後の実質残高:</span>
          <span id="bank-projected-balance" class="font-bold text-emerald-400">¥0</span>
        </div>
        <div id="bank-base-info" class="text-[10px] text-slate-400"></div>`;
      summaryView.prepend(bankSec);
    }

    // 登録画面に「収入管理」「固定費一括記帳」「クレカ明細一括AI取込」を注入
    const entryForm = document.querySelector('#view-entry form, form[onsubmit*="saveReceipt"]');
    if (entryForm && !document.getElementById('pro-finance-tools')) {
      const toolsBox = document.createElement('div');
      toolsBox.id = 'pro-finance-tools';
      toolsBox.className = 'space-y-4 mb-4';
    }
  }
})();