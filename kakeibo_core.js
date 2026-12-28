/**
 * スマート家計簿 Pro - PC版・モバイル版 共通コアロジック (kakeibo_core.js)
 * データ管理・サニタイズ・集計・レシートAI解析/OCR・マスタ管理・Excel出力・クラウド同期・パスキー認証を統合
 */

// =========================================================================
// 1. 定数・ユーティリティ・サニタイズ関数
// =========================================================================
const STORAGE_KEY = 'smart_kakeibo_pro_v1';
const GEMINI_KEY_STORAGE = 'smart_kakeibo_gemini_api_key_v1';
const GEMINI_MODEL_STORAGE = 'smart_kakeibo_gemini_model_v1';
const DEFAULT_GEMINI_MODEL = 'auto';
const ALLOWED_GEMINI_MODELS = [
  'gemini-3.1-flash-lite',
  'gemini-3.5-flash'
];
const FALLBACK_MODELS = [...ALLOWED_GEMINI_MODELS];
const EXTRA_FINANCE_STORAGE = 'smart_kakeibo_extra_finance_v1';
const CLOUD_SYNC_STORAGE = 'smart_kakeibo_cloud_sync_v1';
const PASSKEY_LOCK_STORAGE = 'smart_kakeibo_passkey_lock_v1';
const MAX_STRING_LEN = 120;
const MAX_MEMO_LEN = 500;
const MAX_ITEMS_PER_RECEIPT = 200;

function uid(prefix = 'id') {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

function escapeHtml(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function escapeAttr(str) {
  return escapeHtml(str);
}

function sanitizeText(val, maxLen = MAX_STRING_LEN, fallback = '') {
  if (typeof val !== 'string') return fallback;
  const trimmed = val.trim();
  return trimmed ? trimmed.slice(0, maxLen) : fallback;
}

function sanitizeDate(val, fallback = '') {
  if (typeof val !== 'string') return fallback;
  const m = val.trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return fallback;
  const d = new Date(`${m[1]}-${m[2]}-${m[3]}T00:00:00`);
  return Number.isNaN(d.getTime()) ? fallback : `${m[1]}-${m[2]}-${m[3]}`;
}

function sanitizePositiveInt(val, fallback = 0, max = 100000000) {
  const n = Number(val);
  if (!Number.isFinite(n)) return fallback;
  const rounded = Math.round(n);
  return rounded < 0 ? 0 : Math.min(rounded, max);
}

function sanitizeSignedInt(val, fallback = 0, min = -100000000, max = 100000000) {
  const n = Number(val);
  if (!Number.isFinite(n)) return fallback;
  const rounded = Math.round(n);
  return Math.max(min, Math.min(rounded, max));
}

function getTodayDateStr() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function getTodayMonthStr() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
}

// =========================================================================
// 2. 初期データ生成 & 状態サニタイズ
// =========================================================================
function createDefaultData() {
  const today = new Date();
  const yyyy = today.getFullYear();
  const mm = String(today.getMonth() + 1).padStart(2, '0');
  const d1 = `${yyyy}-${mm}-03`;
  const d2 = `${yyyy}-${mm}-08`;
  const d3 = `${yyyy}-${mm}-12`;

  const categories = [
    {
      id: 'cat_food',
      name: '食費',
      mediums: [
        {
          id: 'med_groceries',
          name: '食料品',
          minors: [
            { id: 'min_veg', name: '野菜・果物' },
            { id: 'min_meat_fish', name: '肉・魚介' },
            { id: 'min_dairy_egg', name: '乳製品・卵・豆腐' },
            { id: 'min_staple', name: '米・パン・麺類' },
            { id: 'min_seasoning', name: '調味料・油・乾物' },
            { id: 'min_snack_drink', name: 'お菓子・飲料・お酒' },
            { id: 'min_deli', name: '惣菜・冷凍食品' }
          ]
        },
        {
          id: 'med_dining',
          name: '外食・カフェ',
          minors: [
            { id: 'min_lunch', name: 'ランチ・定食' },
            { id: 'min_dinner', name: 'ディナー・居酒屋' },
            { id: 'min_cafe', name: 'カフェ・軽食' }
          ]
        }
      ]
    },
    {
      id: 'cat_daily',
      name: '日用品・雑貨',
      mediums: [
        {
          id: 'med_consumables',
          name: '消耗品',
          minors: [
            { id: 'min_kitchen_bath', name: '洗剤・キッチン・バス用品' },
            { id: 'min_paper', name: 'ティッシュ・紙類' },
            { id: 'min_cosme', name: 'スキンケア・衛生用品' }
          ]
        },
        {
          id: 'med_goods',
          name: '生活雑貨',
          minors: [
            { id: 'min_interior', name: '収納・インテリア' },
            { id: 'min_stationery', name: '文房具・事務用品' }
          ]
        }
      ]
    },
    {
      id: 'cat_medical',
      name: '医療・健康',
      mediums: [
        {
          id: 'med_hospital',
          name: '病院・薬局',
          minors: [
            { id: 'min_clinic', name: '診察・治療費' },
            { id: 'min_medicine', name: '処方薬・市販薬' }
          ]
        }
      ]
    },
    {
      id: 'cat_transport',
      name: '交通・通信',
      mediums: [
        {
          id: 'med_transit',
          name: '交通費',
          minors: [
            { id: 'min_train_bus', name: '電車・バス・ICチャージ' },
            { id: 'min_car_gas', name: 'ガソリン・駐車場・高速' }
          ]
        },
        {
          id: 'med_telecom',
          name: '通信費',
          minors: [
            { id: 'min_mobile', name: '携帯電話・スマホ' },
            { id: 'min_internet', name: 'インターネット回線' }
          ]
        }
      ]
    },
    {
      id: 'cat_hobby',
      name: '趣味・娯楽・衣服',
      mediums: [
        {
          id: 'med_hobby_sub',
          name: '趣味・教養',
          minors: [
            { id: 'min_books', name: '書籍・雑誌・音楽' },
            { id: 'min_leisure', name: 'レジャー・映画・サブスク' }
          ]
        },
        {
          id: 'med_fashion',
          name: '衣服・美容',
          minors: [
            { id: 'min_clothes', name: '洋服・靴・バッグ' },
            { id: 'min_salon', name: '美容院・理容室' }
          ]
        }
      ]
    },
    {
      id: 'cat_utility',
      name: '住居・水道光熱',
      mediums: [
        {
          id: 'med_utilities',
          name: '水道光熱費',
          minors: [
            { id: 'min_electric', name: '電気代' },
            { id: 'min_gas', name: 'ガス代' },
            { id: 'min_water', name: '水道代' }
          ]
        },
        {
          id: 'med_housing',
          name: '住居費',
          minors: [
            { id: 'min_rent', name: '家賃・住宅ローン・管理費' }
          ]
        }
      ]
    }
  ];

  const stores = ['イオン', 'ライフ', '業務スーパー', 'セブン-イレブン', 'ファミリーマート', 'マツモトキヨシ', 'ウエルシア', 'Amazon', '楽天市場', 'スターバックス'];
  const payments = ['現金', 'クレジットカード', 'PayPay', '交通系IC (Suica等)', 'デビットカード', '口座振替'];

  const receipts = [
    {
      id: 'rec_sample_1',
      date: d1,
      store: 'ライフ',
      payment: 'クレジットカード',
      memo: '今週分のまとめ買い',
      items: [
        { id: 'itm_1', name: '国産豚こま切れ 350g', price: 498, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_meat_fish' },
        { id: 'itm_2', name: 'キャベツ 1玉', price: 198, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_veg' },
        { id: 'itm_3', name: 'おいしい牛乳 1000ml', price: 238, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_dairy_egg' },
        { id: 'itm_4', name: '食器用洗剤 詰替特大', price: 328, majorId: 'cat_daily', mediumId: 'med_consumables', minorId: 'min_kitchen_bath' }
      ]
    },
    {
      id: 'rec_sample_2',
      date: d2,
      store: 'マツモトキヨシ',
      payment: 'PayPay',
      memo: '日用品と常備薬',
      items: [
        { id: 'itm_5', name: 'ボックスティッシュ 5箱パック', price: 398, majorId: 'cat_daily', mediumId: 'med_consumables', minorId: 'min_paper' },
        { id: 'itm_6', name: '総合感冒薬', price: 1280, majorId: 'cat_medical', mediumId: 'med_hospital', minorId: 'min_medicine' }
      ]
    },
    {
      id: 'rec_sample_3',
      date: d3,
      store: 'スターバックス',
      payment: '交通系IC (Suica等)',
      memo: '打ち合わせ前の休憩',
      items: [
        { id: 'itm_7', name: 'ドリップコーヒー Tall', price: 420, majorId: 'cat_food', mediumId: 'med_dining', minorId: 'min_cafe' },
        { id: 'itm_8', name: 'ハム＆マリボーチーズ 石窯フィローネ', price: 480, majorId: 'cat_food', mediumId: 'med_dining', minorId: 'min_cafe' }
      ]
    }
  ];

  return { categories, stores, payments, receipts };
}

function sanitizeAppState(raw) {
  const defaults = createDefaultData();
  if (!raw || typeof raw !== 'object') return defaults;

  const categories = [];
  if (Array.isArray(raw.categories)) {
    for (const maj of raw.categories.slice(0, 60)) {
      if (!maj || typeof maj !== 'object') continue;
      const majId = sanitizeText(maj.id, 60, uid('cat'));
      const majName = sanitizeText(maj.name, 60);
      if (!majName) continue;

      const mediums = [];
      if (Array.isArray(maj.mediums)) {
        for (const med of maj.mediums.slice(0, 60)) {
          if (!med || typeof med !== 'object') continue;
          const medId = sanitizeText(med.id, 60, uid('med'));
          const medName = sanitizeText(med.name, 60);
          if (!medName) continue;

          const minors = [];
          if (Array.isArray(med.minors)) {
            for (const min of med.minors.slice(0, 80)) {
              if (!min || typeof min !== 'object') continue;
              const minId = sanitizeText(min.id, 60, uid('min'));
              const minName = sanitizeText(min.name, 60);
              if (!minName) continue;
              minors.push({ id: minId, name: minName });
            }
          }
          if (minors.length === 0) minors.push({ id: uid('min'), name: 'その他' });
          mediums.push({ id: medId, name: medName, minors });
        }
      }
      if (mediums.length === 0) {
        mediums.push({ id: uid('med'), name: '一般', minors: [{ id: uid('min'), name: 'その他' }] });
      }
      categories.push({ id: majId, name: majName, mediums });
    }
  }
  if (categories.length === 0) categories.push(...defaults.categories);

  const stores = Array.isArray(raw.stores)
    ? Array.from(new Set(raw.stores.map((s) => sanitizeText(s, 80)).filter(Boolean))).slice(0, 300)
    : defaults.stores;

  const payments = Array.isArray(raw.payments)
    ? Array.from(new Set(raw.payments.map((p) => sanitizeText(p, 60)).filter(Boolean))).slice(0, 100)
    : defaults.payments;
  if (payments.length === 0) payments.push('現金');

  const receipts = [];
  if (Array.isArray(raw.receipts)) {
    for (const rec of raw.receipts.slice(0, 10000)) {
      if (!rec || typeof rec !== 'object') continue;
      const date = sanitizeDate(rec.date);
      const store = sanitizeText(rec.store, 80);
      const payment = sanitizeText(rec.payment, 60, payments[0]);
      if (!date || !store) continue;

      const items = [];
      if (Array.isArray(rec.items)) {
        for (const itm of rec.items.slice(0, MAX_ITEMS_PER_RECEIPT)) {
          if (!itm || typeof itm !== 'object') continue;
          items.push({
            id: sanitizeText(itm.id, 60, uid('itm')),
            name: sanitizeText(itm.name, 100, '商品'),
            price: sanitizeSignedInt(itm.price, 0),
            majorId: sanitizeText(itm.majorId, 60, categories[0].id),
            mediumId: sanitizeText(itm.mediumId, 60, ''),
            minorId: sanitizeText(itm.minorId, 60, '')
          });
        }
      }

      receipts.push({
        id: sanitizeText(rec.id, 60, uid('rec')),
        date,
        store,
        payment,
        memo: sanitizeText(rec.memo, MAX_MEMO_LEN, ''),
        items
      });
    }
  }

  return { categories, stores, payments, receipts };
}

// =========================================================================
// 3. 共通アプリケーション状態 & ダイアログ・通知ヘルパー
// =========================================================================
let appState = loadAppState();
let currentMonth = getTodayMonthStr();
let expandedNodes = new Set();
let expandedReceipts = new Set();
let categoryChartInstance = null;

let selectedMasterMajorId = appState.categories[0]?.id || '';
let selectedMasterMediumId = appState.categories[0]?.mediums[0]?.id || '';

function loadAppState() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) {
      const initial = createDefaultData();
      localStorage.setItem(STORAGE_KEY, JSON.stringify(initial));
      return initial;
    }
    return sanitizeAppState(JSON.parse(raw));
  } catch (e) {
    console.error('Failed to load state:', e);
    return createDefaultData();
  }
}

function saveAppState() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(appState));
  } catch (e) {
    showToast('データの保存に失敗しました（容量上限の可能性があります）', 'error');
  }
}

function showToast(message, type = 'success') {
  const container = document.getElementById('toast-container');
  if (!container) return;
  const el = document.createElement('div');
  const colors = {
    success: 'bg-slate-900 text-white border-slate-700',
    error: 'bg-rose-600 text-white border-rose-500',
    info: 'bg-brand-600 text-white border-brand-500'
  };
  const icons = {
    success: 'fa-circle-check text-emerald-400',
    error: 'fa-circle-exclamation text-white',
    info: 'fa-circle-info text-white'
  };
  el.className = `pointer-events-auto flex items-center gap-2.5 px-4 py-2.5 rounded-xl shadow-lg border text-xs sm:text-sm font-medium transition-all duration-300 ${colors[type] || colors.success}`;
  el.innerHTML = `<i class="fa-solid ${icons[type] || icons.success}"></i><span>${escapeHtml(message)}</span>`;
  container.appendChild(el);
  setTimeout(() => {
    el.style.opacity = '0';
    el.style.transform = 'translateY(8px)';
    setTimeout(() => el.remove(), 300);
  }, 2800);
}

function showConfirm(title, message) {
  return new Promise((resolve) => {
    const modal = document.getElementById('confirm-modal');
    document.getElementById('confirm-title').textContent = title;
    document.getElementById('confirm-message').textContent = message;
    modal.classList.remove('hidden');
    modal.classList.add('flex');

    const okBtn = document.getElementById('confirm-ok-btn');
    const cancelBtn = document.getElementById('confirm-cancel-btn');

    const cleanup = (result) => {
      modal.classList.add('hidden');
      modal.classList.remove('flex');
      okBtn.onclick = null;
      cancelBtn.onclick = null;
      resolve(result);
    };

    okBtn.onclick = () => cleanup(true);
    cancelBtn.onclick = () => cleanup(false);
  });
}

function showPrompt(title, defaultValue = '') {
  return new Promise((resolve) => {
    const modal = document.getElementById('prompt-modal');
    const input = document.getElementById('prompt-input');
    document.getElementById('prompt-title').textContent = title;
    input.value = defaultValue;
    modal.classList.remove('hidden');
    modal.classList.add('flex');
    setTimeout(() => {
      input.focus();
      input.select();
    }, 30);

    const okBtn = document.getElementById('prompt-ok-btn');
    const cancelBtn = document.getElementById('prompt-cancel-btn');

    const cleanup = (val) => {
      modal.classList.add('hidden');
      modal.classList.remove('flex');
      okBtn.onclick = null;
      cancelBtn.onclick = null;
      resolve(val);
    };

    okBtn.onclick = () => cleanup(input.value.trim());
    cancelBtn.onclick = () => cleanup(null);
  });
}

// =========================================================================
// 4. 集計・年月操作・グラフ・フィルタ共通ロジック
// =========================================================================
function findCategoryNames(majorId, mediumId, minorId) {
  const maj = appState.categories.find((c) => c.id === majorId);
  if (!maj) return { majorName: '未分類', mediumName: '未分類', minorName: '未分類' };
  const med = maj.mediums.find((m) => m.id === mediumId);
  if (!med) return { majorName: maj.name, mediumName: '未分類', minorName: '未分類' };
  const min = med.minors.find((n) => n.id === minorId);
  return { majorName: maj.name, mediumName: med.name, minorName: min ? min.name : '未分類' };
}

function changeMonth(delta) {
  const [y, m] = currentMonth.split('-').map(Number);
  const d = new Date(y, m - 1 + delta, 1);
  currentMonth = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  document.getElementById('current-month-picker').value = currentMonth;
  refreshDashboard();
}

function onMonthPickerChange(val) {
  if (/^\d{4}-\d{2}$/.test(val)) {
    currentMonth = val;
    refreshDashboard();
  }
}

function setTodayMonth() {
  currentMonth = getTodayMonthStr();
  document.getElementById('current-month-picker').value = currentMonth;
  refreshDashboard();
}

function computeMonthlyAggregation() {
  const monthlyReceipts = getMonthlyReceipts();
  let totalAmount = 0;
  let totalItemCount = 0;

  const majorMap = new Map();
  for (const maj of appState.categories) {
    const medMap = new Map();
    for (const med of maj.mediums) {
      const minMap = new Map();
      for (const min of med.minors) {
        minMap.set(min.id, { id: min.id, name: min.name, amount: 0, count: 0 });
      }
      medMap.set(med.id, { id: med.id, name: med.name, amount: 0, count: 0, minors: minMap });
    }
    majorMap.set(maj.id, { id: maj.id, name: maj.name, amount: 0, count: 0, mediums: medMap });
  }

  const paymentMap = new Map();

  for (const rec of monthlyReceipts) {
    let recSum = 0;
    for (const itm of rec.items || []) {
      const price = Number(itm.price) || 0;
      recSum += price;
      totalAmount += price;
      totalItemCount += 1;

      const names = findCategoryNames(itm.majorId, itm.mediumId, itm.minorId);
      const majKey = majorMap.has(itm.majorId) ? itm.majorId : '__uncategorized__';
      if (!majorMap.has(majKey)) {
        majorMap.set(majKey, { id: majKey, name: names.majorName, amount: 0, count: 0, mediums: new Map() });
      }
      const majNode = majorMap.get(majKey);
      majNode.amount += price;
      majNode.count += 1;

      const medKey = majNode.mediums.has(itm.mediumId) ? itm.mediumId : '__uncat_med__';
      if (!majNode.mediums.has(medKey)) {
        majNode.mediums.set(medKey, { id: medKey, name: names.mediumName, amount: 0, count: 0, minors: new Map() });
      }
      const medNode = majNode.mediums.get(medKey);
      medNode.amount += price;
      medNode.count += 1;

      const minKey = medNode.minors.has(itm.minorId) ? itm.minorId : '__uncat_min__';
      if (!medNode.minors.has(minKey)) {
        medNode.minors.set(minKey, { id: minKey, name: names.minorName, amount: 0, count: 0 });
      }
      const minNode = medNode.minors.get(minKey);
      minNode.amount += price;
      minNode.count += 1;
    }
    const payKey = rec.payment || '未指定';
    paymentMap.set(payKey, (paymentMap.get(payKey) || 0) + recSum);
  }

  return { monthlyReceipts, totalAmount, totalItemCount, majorMap, paymentMap };
}

function expandAllCategories(expand) {
  expandedNodes.clear();
  if (expand) {
    for (const maj of appState.categories) {
      expandedNodes.add(`maj:${maj.id}`);
      for (const med of maj.mediums) {
        expandedNodes.add(`med:${maj.id}:${med.id}`);
      }
    }
  }
  refreshDashboard();
}

function expandAllReceipts(expand) {
  expandedReceipts.clear();
  if (expand) {
    for (const rec of getMonthlyReceipts()) {
      expandedReceipts.add(rec.id);
    }
  }
  renderHistory();
}

function renderCategoryChart(majorMap) {
  const canvas = document.getElementById('category-chart');
  const emptyMsg = document.getElementById('chart-empty-msg');
  if (!canvas || !emptyMsg) return;
  const activeMajors = Array.from(majorMap.values()).filter((m) => m.amount > 0);

  if (categoryChartInstance) {
    categoryChartInstance.destroy();
    categoryChartInstance = null;
  }

  if (activeMajors.length === 0) {
    canvas.classList.add('hidden');
    emptyMsg.classList.remove('hidden');
    return;
  }

  canvas.classList.remove('hidden');
  emptyMsg.classList.add('hidden');

  const palette = ['#2563eb', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', '#06b6d4', '#f97316', '#64748b'];

  categoryChartInstance = new Chart(canvas, {
    type: 'doughnut',
    data: {
      labels: activeMajors.map((m) => m.name),
      datasets: [{
        data: activeMajors.map((m) => m.amount),
        backgroundColor: activeMajors.map((_, idx) => palette[idx % palette.length]),
        borderWidth: 2,
        borderColor: '#ffffff'
      }]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      cutout: '62%',
      plugins: {
        legend: {
          position: 'right',
          labels: {
            boxWidth: 11,
            font: { size: 11, family: '"Noto Sans JP", sans-serif' },
            color: '#334155'
          }
        }
      }
    }
  });
}

function renderPaymentSummary(paymentMap, totalAmount) {
  const container = document.getElementById('payment-summary-container');
  if (!container) return;
  const entries = Array.from(paymentMap.entries()).sort((a, b) => b[1] - a[1]);

  if (entries.length === 0) {
    container.innerHTML = `<div class="text-xs text-slate-400 text-center py-4">データなし</div>`;
    return;
  }

  container.innerHTML = entries.map(([pay, amt]) => {
    const pct = totalAmount > 0 ? Math.max(0, Math.round((amt / totalAmount) * 100)) : 0;
    return `
      <div>
        <div class="flex items-center justify-between text-xs mb-1">
          <span class="font-medium text-slate-700">${escapeHtml(pay)}</span>
          <span class="font-bold text-slate-800">¥${amt.toLocaleString()} <span class="text-[11px] font-normal text-slate-400">(${pct}%)</span></span>
        </div>
        <div class="w-full bg-slate-100 rounded-full h-1.5">
          <div class="bg-brand-600 h-1.5 rounded-full" style="width: ${Math.min(100, pct)}%"></div>
        </div>
      </div>`;
  }).join('');
}

function updateFilterSelectOptions() {
  const majorSelect = document.getElementById('filter-major-cat');
  if (majorSelect) {
    const prevMajor = majorSelect.value;
    majorSelect.innerHTML = `<option value="">すべての大分類</option>` +
      appState.categories.map((c) => `<option value="${escapeAttr(c.id)}">${escapeHtml(c.name)}</option>`).join('');
    majorSelect.value = prevMajor;
  }

  const paySelect = document.getElementById('filter-payment');
  if (paySelect) {
    const prevPay = paySelect.value;
    paySelect.innerHTML = `<option value="">すべての支払方法</option>` +
      appState.payments.map((p) => `<option value="${escapeAttr(p)}">${escapeHtml(p)}</option>`).join('');
    paySelect.value = prevPay;
  }
}

// =========================================================================
// 5. フォーム選択肢・商品明細行・登録/削除共通ロジック
// =========================================================================
function syncFormMasterOptions() {
  const storeList = document.getElementById('store-datalist');
  if (storeList) {
    storeList.innerHTML = appState.stores.map((s) => `<option value="${escapeAttr(s)}"></option>`).join('');
  }

  const paySelect = document.getElementById('form-payment');
  if (paySelect) {
    const prev = paySelect.value;
    paySelect.innerHTML = appState.payments.map((p) => `<option value="${escapeAttr(p)}">${escapeHtml(p)}</option>`).join('');
    if (prev && appState.payments.includes(prev)) paySelect.value = prev;
  }
}

function buildMajorOptionsHtml(selectedId) {
  return appState.categories.map((c) => `<option value="${escapeAttr(c.id)}" ${c.id === selectedId ? 'selected' : ''}>${escapeHtml(c.name)}</option>`).join('');
}

function buildMediumOptionsHtml(majorId, selectedMedId) {
  const maj = appState.categories.find((c) => c.id === majorId) || appState.categories[0];
  if (!maj) return '';
  return maj.mediums.map((m) => `<option value="${escapeAttr(m.id)}" ${m.id === selectedMedId ? 'selected' : ''}>${escapeHtml(m.name)}</option>`).join('');
}

function buildMinorOptionsHtml(majorId, mediumId, selectedMinId) {
  const maj = appState.categories.find((c) => c.id === majorId) || appState.categories[0];
  if (!maj) return '';
  const med = maj.mediums.find((m) => m.id === mediumId) || maj.mediums[0];
  if (!med) return '';
  return med.minors.map((n) => `<option value="${escapeAttr(n.id)}" ${n.id === selectedMinId ? 'selected' : ''}>${escapeHtml(n.name)}</option>`).join('');
}

function addItemRow(initial = null) {
  const container = document.getElementById('item-rows-container');
  if (!container) return;
  const rowId = uid('row');

  const defaultMaj = appState.categories[0];
  const majorId = initial?.majorId && appState.categories.some((c) => c.id === initial.majorId) ? initial.majorId : (defaultMaj?.id || '');
  const majObj = appState.categories.find((c) => c.id === majorId) || defaultMaj;
  const mediumId = initial?.mediumId && majObj?.mediums.some((m) => m.id === initial.mediumId) ? initial.mediumId : (majObj?.mediums[0]?.id || '');
  const medObj = majObj?.mediums.find((m) => m.id === mediumId) || majObj?.mediums[0];
  const minorId = initial?.minorId && medObj?.minors.some((n) => n.id === initial.minorId) ? initial.minorId : (medObj?.minors[0]?.id || '');

  const card = document.createElement('div');
  card.id = rowId;
  card.className = 'p-2.5 sm:p-3 rounded-xl border border-slate-200 bg-slate-50 space-y-2';
  const initialPrice = initial?.price !== undefined ? Number(initial.price) : '';
  const isNegative = initialPrice !== '' && initialPrice < 0;

  card.innerHTML = `
    <div class="flex items-center gap-1.5 sm:gap-2">
      <input type="text" data-field="name" value="${escapeAttr(initial?.name || '')}" placeholder="商品名・値引き等" required class="flex-1 min-w-0 px-2.5 py-1.5 sm:py-2 text-xs border border-slate-300 rounded-xl bg-white">
      <div class="relative w-24 sm:w-28 shrink-0">
        <span class="text-xs text-slate-400 absolute left-2 top-1/2 -translate-y-1/2">¥</span>
        <input type="number" data-field="price" value="${initialPrice}" step="1" placeholder="金額(-可)" required oninput="updateFormTotal()" class="w-full pl-5 pr-2 py-1.5 sm:py-2 text-xs font-bold text-right border border-slate-300 rounded-xl bg-white ${isNegative ? 'text-rose-600' : 'text-slate-800'}">
      </div>
      <button type="button" data-action="remove-row" data-row-id="${escapeAttr(rowId)}" class="w-7 h-7 sm:w-8 sm:h-8 rounded-xl text-slate-400 hover:text-rose-600 hover:bg-rose-50 flex items-center justify-center shrink-0">
        <i class="fa-solid fa-xmark text-xs"></i>
      </button>
    </div>
    <div class="grid grid-cols-3 gap-1.5">
      <select data-field="majorId" class="px-2 py-1 sm:py-1.5 text-[11px] border border-slate-300 rounded-lg bg-white">
        ${buildMajorOptionsHtml(majorId)}
      </select>
      <select data-field="mediumId" class="px-2 py-1 sm:py-1.5 text-[11px] border border-slate-300 rounded-lg bg-white">
        ${buildMediumOptionsHtml(majorId, mediumId)}
      </select>
      <select data-field="minorId" class="px-2 py-1 sm:py-1.5 text-[11px] border border-slate-300 rounded-lg bg-white">
        ${buildMinorOptionsHtml(majorId, mediumId, minorId)}
      </select>
    </div>
  `;

  const majSelect = card.querySelector('select[data-field="majorId"]');
  const medSelect = card.querySelector('select[data-field="mediumId"]');
  const minSelect = card.querySelector('select[data-field="minorId"]');

  majSelect.addEventListener('change', () => {
    const newMaj = appState.categories.find((c) => c.id === majSelect.value);
    const firstMed = newMaj?.mediums[0]?.id || '';
    const firstMin = newMaj?.mediums[0]?.minors[0]?.id || '';
    medSelect.innerHTML = buildMediumOptionsHtml(majSelect.value, firstMed);
    minSelect.innerHTML = buildMinorOptionsHtml(majSelect.value, firstMed, firstMin);
  });

  medSelect.addEventListener('change', () => {
    const newMaj = appState.categories.find((c) => c.id === majSelect.value);
    const newMed = newMaj?.mediums.find((m) => m.id === medSelect.value);
    const firstMin = newMed?.minors[0]?.id || '';
    minSelect.innerHTML = buildMinorOptionsHtml(majSelect.value, medSelect.value, firstMin);
  });

  container.appendChild(card);
  updateFormTotal();
}

function removeItemRow(rowId) {
  const container = document.getElementById('item-rows-container');
  if (!container) return;
  if (container.children.length <= 1) {
    showToast('最低1つの商品が必要です', 'error');
    return;
  }
  const el = document.getElementById(rowId);
  if (el) el.remove();
  updateFormTotal();
}

function updateFormTotal() {
  const container = document.getElementById('item-rows-container');
  if (!container) return;
  const cards = Array.from(container.children);
  let sum = 0;
  for (const card of cards) {
    const priceInput = card.querySelector('input[data-field="price"]');
    const p = Number(priceInput?.value || 0);
    if (Number.isFinite(p)) {
      sum += Math.round(p);
      if (priceInput) {
        priceInput.classList.toggle('text-rose-600', p < 0);
        priceInput.classList.toggle('text-slate-800', p >= 0);
      }
    }
  }
  document.getElementById('form-item-count').textContent = String(cards.length);
  document.getElementById('form-total-amount').textContent = sum < 0 ? `-¥${Math.abs(sum).toLocaleString()}` : `¥${sum.toLocaleString()}`;
}

function resetReceiptForm() {
  document.getElementById('editing-receipt-id').value = '';
  document.getElementById('editing-badge').classList.add('hidden');
  const titleEl = document.getElementById('form-panel-title');
  if (titleEl) titleEl.textContent = '購入データの登録';
  document.getElementById('submit-btn-label').textContent = 'この内容で家計簿に登録する';
  document.getElementById('form-date').value = getTodayDateStr();
  document.getElementById('form-store').value = '';
  document.getElementById('form-memo').value = '';
  if (appState.payments.length > 0) document.getElementById('form-payment').value = appState.payments[0];
  const container = document.getElementById('item-rows-container');
  container.innerHTML = '';
  addItemRow();
}

function saveReceipt(event) {
  event.preventDefault();
  const editingId = document.getElementById('editing-receipt-id').value.trim();
  const date = sanitizeDate(document.getElementById('form-date').value);
  const store = sanitizeText(document.getElementById('form-store').value, 80);
  const payment = sanitizeText(document.getElementById('form-payment').value, 60);
  const memo = sanitizeText(document.getElementById('form-memo').value, MAX_MEMO_LEN);

  if (!date || !store || !payment) {
    showToast('購入日・購入先・支払方法を入力してください', 'error');
    return;
  }

  const cards = Array.from(document.getElementById('item-rows-container').children);
  const items = [];
  for (const card of cards) {
    const name = sanitizeText(card.querySelector('input[data-field="name"]')?.value, 100);
    const rawPriceStr = card.querySelector('input[data-field="price"]')?.value;
    const price = rawPriceStr === '' || rawPriceStr === null ? NaN : sanitizeSignedInt(rawPriceStr, NaN);
    const majorId = card.querySelector('select[data-field="majorId"]')?.value || '';
    const mediumId = card.querySelector('select[data-field="mediumId"]')?.value || '';
    const minorId = card.querySelector('select[data-field="minorId"]')?.value || '';
    if (!name || !Number.isFinite(price)) {
      showToast('すべての商品名と金額（値引きはマイナス）を入力してください', 'error');
      return;
    }
    items.push({ id: uid('itm'), name, price, majorId, mediumId, minorId });
  }

  if (!appState.stores.includes(store)) {
    appState.stores.unshift(store);
    syncFormMasterOptions();
  }

  if (editingId) {
    const idx = appState.receipts.findIndex((r) => r.id === editingId);
    if (idx !== -1) {
      appState.receipts[idx] = { id: editingId, date, store, payment, memo, items };
      showToast('購入履歴を更新しました');
    }
  } else {
    appState.receipts.unshift({ id: uid('rec'), date, store, payment, memo, items });
    showToast('新しい購入を登録しました');
  }

  saveAppState();
  currentMonth = date.slice(0, 7);
  document.getElementById('current-month-picker').value = currentMonth;
  resetReceiptForm();

  if (typeof switchMobileView === 'function') {
    switchMobileView('summary');
  } else {
    refreshDashboard();
  }
}

async function deleteReceipt(receiptId) {
  const rec = appState.receipts.find((r) => r.id === receiptId);
  if (!rec) return;
  const ok = await showConfirm('購入履歴の削除', `${rec.date}「${rec.store}」を削除しますか？`);
  if (!ok) return;
  appState.receipts = appState.receipts.filter((r) => r.id !== receiptId);
  saveAppState();
  if (document.getElementById('editing-receipt-id').value === receiptId) resetReceiptForm();
  refreshDashboard();
  showToast('削除しました');
}

// =========================================================================
// 6. レシート画像プレビュー・OCR・Gemini AI解析・テキスト解析共通ロジック
// =========================================================================
let activeCameraStream = null;
let queuedReceiptDataUrls = [];

async function startReceiptCamera(facingMode = 'environment') {
  const box = document.getElementById('camera-capture-box');
  const video = document.getElementById('camera-video');
  const switchBtn = document.getElementById('switch-camera-btn');

  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
    showToast('カメラを起動できない環境です（HTTPSまたはlocalhostで開いてください）。画像ファイル選択をご利用ください', 'error');
    return;
  }

  stopReceiptCamera(false);
  if (box) box.classList.remove('hidden');

  try {
    try {
      activeCameraStream = await navigator.mediaDevices.getUserMedia({
        video: {
          facingMode: { ideal: facingMode },
          width: { ideal: 1920 },
          height: { ideal: 1080 }
        },
        audio: false
      });
    } catch (firstErr) {
      activeCameraStream = await navigator.mediaDevices.getUserMedia({
        video: true,
        audio: false
      });
    }

    if (video) {
      video.srcObject = activeCameraStream;
      await video.play();
    }

    if (switchBtn) {
      try {
        const devices = await navigator.mediaDevices.enumerateDevices();
        const videoInputs = devices.filter((d) => d.kind === 'videoinput');
        switchBtn.classList.toggle('hidden', videoInputs.length < 2);
      } catch (e) {
        switchBtn.classList.add('hidden');
      }
    }
  } catch (err) {
    if (box) box.classList.add('hidden');
    showToast(`カメラを起動できませんでした (${err.name || '許可エラー'})。画像選択をご利用ください`, 'error');
  }
}

function stopReceiptCamera(hideBox = true) {
  if (activeCameraStream) {
    activeCameraStream.getTracks().forEach((t) => t.stop());
    activeCameraStream = null;
  }
  const video = document.getElementById('camera-video');
  if (video) video.srcObject = null;
  if (hideBox) {
    const box = document.getElementById('camera-capture-box');
    if (box) box.classList.add('hidden');
  }
}

function captureReceiptPhoto() {
  const video = document.getElementById('camera-video');
  const canvas = document.getElementById('camera-capture-canvas');
  if (!video || !canvas) {
    showToast('カメラ要素が見つかりません', 'error');
    return;
  }
  const vw = video.videoWidth || video.clientWidth || 1280;
  const vh = video.videoHeight || video.clientHeight || 720;
  if (!vw || !vh) {
    showToast('カメラ映像の準備中です。少し待って再度押してください', 'error');
    return;
  }
  canvas.width = vw;
  canvas.height = vh;
  canvas.getContext('2d').drawImage(video, 0, 0, canvas.width, canvas.height);

  const dataUrl = canvas.toDataURL('image/jpeg', 0.92);
  stopReceiptCamera(true);
  setReceiptPreviewImage(dataUrl);
  showToast('レシートを撮影しました。「このレシートを一度保存」または「保存して次を撮影」を押してください', 'info');
}

function setReceiptPreviewImage(dataUrl) {
  const img = document.getElementById('receipt-preview-img');
  const wrapper = document.getElementById('receipt-preview-wrapper');
  if (img) img.src = dataUrl;
  if (wrapper) wrapper.classList.remove('hidden');
  updateGeminiKeyBadge();
}

function renderReceiptQueueUI() {
  const count = queuedReceiptDataUrls.length;
  const countEl = document.getElementById('queued-receipt-count');
  const analyzeCountEl = document.getElementById('queued-analyze-count');
  const thumbsEl = document.getElementById('queued-receipt-thumbnails');
  const analyzeBtn = document.getElementById('analyze-queued-receipts-btn');
  const clearBtn = document.getElementById('clear-receipt-queue-btn');
  const queueWrapper = document.getElementById('receipt-queue-panel');

  if (countEl) countEl.textContent = String(count);
  if (analyzeCountEl) analyzeCountEl.textContent = String(count);
  if (clearBtn) clearBtn.classList.toggle('hidden', count === 0);
  if (analyzeBtn) analyzeBtn.classList.toggle('hidden', count === 0);
  if (queueWrapper && count > 0) queueWrapper.classList.remove('hidden');

  if (!thumbsEl) return;
  if (count === 0) {
    thumbsEl.classList.add('hidden');
    thumbsEl.innerHTML = '';
    return;
  }
  thumbsEl.classList.remove('hidden');
  thumbsEl.innerHTML = queuedReceiptDataUrls
    .map((url, idx) => `
      <div class="relative shrink-0 w-14 h-16 rounded-lg border border-indigo-300 overflow-hidden bg-white group">
        <img src="${url}" alt="保存済み${idx + 1}" class="w-full h-full object-cover">
        <button type="button" onclick="removeQueuedReceiptAt(${idx})" class="absolute top-0.5 right-0.5 w-4 h-4 rounded-full bg-rose-600/90 text-white text-[9px] flex items-center justify-center" title="この画像を削除">×</button>
        <span class="absolute bottom-0 inset-x-0 bg-indigo-900/80 text-white text-[9px] text-center">${idx + 1}枚目</span>
      </div>
    `)
    .join('');
}

function removeQueuedReceiptAt(index) {
  if (index >= 0 && index < queuedReceiptDataUrls.length) {
    queuedReceiptDataUrls.splice(index, 1);
    renderReceiptQueueUI();
    showToast('保存リストから画像を1枚削除しました', 'info');
  }
}

function saveCurrentPreviewToQueue(reopenCamera = false) {
  const img = document.getElementById('receipt-preview-img');
  if (!img || !img.src || !img.src.startsWith('data:')) {
    showToast('先にレシート画像を撮影または選択してください', 'error');
    return;
  }
  if (queuedReceiptDataUrls.length >= 10) {
    showToast('レシートの保存は最大10枚まで追加できます', 'error');
    return;
  }
  queuedReceiptDataUrls.push(img.src);
  renderReceiptQueueUI();
  clearReceiptImage();
  if (reopenCamera) {
    showToast(`${queuedReceiptDataUrls.length}枚目を保存しました。次のレシートを撮影してください`, 'info');
    if (typeof startReceiptCamera === 'function') startReceiptCamera();
  } else {
    showToast(`${queuedReceiptDataUrls.length}枚目を保存しました。すべて保存後に「AI解析」を押してください`, 'success');
  }
}

function addCurrentPreviewToQueueAndCamera() {
  saveCurrentPreviewToQueue(true);
}

function clearReceiptQueue() {
  queuedReceiptDataUrls = [];
  renderReceiptQueueUI();
  showToast('保存したレシート画像をすべてクリアしました', 'info');
}

function handleReceiptImageUpload(event) {
  const files = Array.from(event.target.files || []);
  if (files.length === 0) return;

  if (files.length === 1) {
    const reader = new FileReader();
    reader.onload = () => {
      setReceiptPreviewImage(reader.result);
      showToast('レシート画像を読み込みました。「このレシートを一度保存」を押して追加できます', 'info');
    };
    reader.readAsDataURL(files[0]);
  } else {
    let added = 0;
    Promise.all(
      files.slice(0, 10 - queuedReceiptDataUrls.length).map(
        (file) =>
          new Promise((resolve) => {
            const reader = new FileReader();
            reader.onload = () => resolve(reader.result);
            reader.onerror = () => resolve(null);
            reader.readAsDataURL(file);
          })
      )
    ).then((results) => {
      for (const dataUrl of results) {
        if (dataUrl && typeof dataUrl === 'string') {
          queuedReceiptDataUrls.push(dataUrl);
          added++;
        }
      }
      renderReceiptQueueUI();
      if (added > 0) {
        showToast(`${added}枚のレシート画像を保存リストに追加しました。「AI解析」ボタンで一括解析できます`, 'success');
      }
    });
  }
  event.target.value = '';
}

function clearReceiptImage() {
  document.getElementById('receipt-image-input').value = '';
  document.getElementById('receipt-preview-img').src = '';
  document.getElementById('receipt-preview-wrapper').classList.add('hidden');
  document.getElementById('ocr-progress-box').classList.add('hidden');
}

function buildEnhancedCanvasFromImage(imgElement, enhanceContrast = true) {
  const canvas = document.createElement('canvas');
  const maxDim = 2200;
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
  ctx.drawImage(imgElement, 0, 0, w, h);

  if (enhanceContrast) {
    const imgData = ctx.getImageData(0, 0, w, h);
    const data = imgData.data;
    for (let i = 0; i < data.length; i += 4) {
      const gray = 0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2];
      const contrasted = Math.min(255, Math.max(0, (gray - 128) * 1.45 + 135));
      data[i] = contrasted;
      data[i + 1] = contrasted;
      data[i + 2] = contrasted;
    }
    ctx.putImageData(imgData, 0, 0);
  }
  return canvas;
}

async function runReceiptOCR() {
  const img = document.getElementById('receipt-preview-img');
  if (!img.src) {
    showToast('先にレシート画像を撮影または選択してください', 'error');
    return;
  }
  if (typeof Tesseract === 'undefined') {
    showToast('OCRエンジン読込中です。少し待って再度お試しください', 'error');
    return;
  }

  const btn = document.getElementById('run-ocr-btn');
  const progressBox = document.getElementById('ocr-progress-box');
  const statusText = document.getElementById('ocr-status-text');
  const percentText = document.getElementById('ocr-percent-text');
  const progressBar = document.getElementById('ocr-progress-bar');

  btn.disabled = true;
  progressBox.classList.remove('hidden');
  statusText.textContent = '標準OCR処理中...';
  percentText.textContent = '0%';
  progressBar.style.width = '0%';

  try {
    const enhance = document.getElementById('ocr-enhance-contrast')?.checked ?? true;
    const canvas = buildEnhancedCanvasFromImage(img, enhance);
    const result = await Tesseract.recognize(canvas, 'jpn+eng', {
      logger: (m) => {
        if (m.status) statusText.textContent = m.status === 'recognizing text' ? '文字認識中...' : 'データ準備中...';
        if (typeof m.progress === 'number') {
          const pct = Math.round(m.progress * 100);
          percentText.textContent = `${pct}%`;
          progressBar.style.width = `${pct}%`;
        }
      }
    });
    document.getElementById('receipt-raw-text').value = (result?.data?.text || '').trim();
    if (typeof switchReceiptImportTab === 'function') {
      switchReceiptImportTab('text');
    } else {
      document.getElementById('text-paste-box')?.classList.remove('hidden');
    }
    parseReceiptTextToForm();
    showToast('レシートの読み取りが完了しました');
  } catch (e) {
    showToast('文字認識に失敗しました', 'error');
  } finally {
    btn.disabled = false;
  }
}

function getSavedGeminiApiKey() {
  try {
    return (localStorage.getItem(GEMINI_KEY_STORAGE) || '').trim();
  } catch (e) {
    return '';
  }
}

function getSavedGeminiModel() {
  try {
    const val = (localStorage.getItem(GEMINI_MODEL_STORAGE) || '').trim();
    if (val === 'auto' || ALLOWED_GEMINI_MODELS.includes(val)) return val;
    return DEFAULT_GEMINI_MODEL;
  } catch (e) {
    return DEFAULT_GEMINI_MODEL;
  }
}

function getModelsToTry() {
  const configured = getSavedGeminiModel();
  if (configured === 'auto') {
    return [...ALLOWED_GEMINI_MODELS];
  }
  return ALLOWED_GEMINI_MODELS.includes(configured) ? [configured] : [...ALLOWED_GEMINI_MODELS];
}

function onGeminiModelSelectChange() {
  const sel = document.getElementById('gemini-model-select');
  if (!sel) return;
  if (sel.value !== 'auto' && !ALLOWED_GEMINI_MODELS.includes(sel.value)) {
    sel.value = DEFAULT_GEMINI_MODEL;
  }
}

function updateGeminiKeyBadge() {
  const key = getSavedGeminiApiKey();
  const model = getSavedGeminiModel();
  const badge = document.getElementById('gemini-key-status-badge');
  if (!badge) return;
  const modelLabel = model === 'auto' ? '自動選択' : model;
  if (key) {
    badge.innerHTML = `<span class="text-emerald-600 font-bold"><i class="fa-solid fa-circle-check mr-0.5"></i>API設定済 (${escapeHtml(modelLabel)})</span>`;
  } else {
    badge.innerHTML = `<span class="text-amber-600 font-medium"><i class="fa-solid fa-circle-exclamation mr-0.5"></i>APIキー未設定</span>`;
  }
}

function loadGeminiKeyToInput() {
  const input = document.getElementById('gemini-api-key-input');
  if (input) input.value = getSavedGeminiApiKey();

  const modelSelect = document.getElementById('gemini-model-select');
  if (modelSelect) {
    const savedModel = getSavedGeminiModel();
    modelSelect.value = (savedModel === 'auto' || ALLOWED_GEMINI_MODELS.includes(savedModel)) ? savedModel : DEFAULT_GEMINI_MODEL;
  }
}

function toggleGeminiKeyVisibility() {
  const input = document.getElementById('gemini-api-key-input');
  if (!input) return;
  input.type = input.type === 'password' ? 'text' : 'password';
}

async function saveGeminiApiKey() {
  const input = document.getElementById('gemini-api-key-input');
  const val = (input?.value || '').trim();
  if (!val) {
    showToast('APIキーを入力してください（テスト時は TEST と入力）', 'error');
    return;
  }

  const modelSelect = document.getElementById('gemini-model-select');
  let selectedModel = modelSelect ? modelSelect.value : DEFAULT_GEMINI_MODEL;
  if (selectedModel !== 'auto' && !ALLOWED_GEMINI_MODELS.includes(selectedModel)) {
    selectedModel = DEFAULT_GEMINI_MODEL;
  }

  const modelLabel = selectedModel === 'auto' ? '自動選択' : selectedModel;
  const ok = await showConfirm('AI設定の保存', `Gemini APIキーと使用モデル（${modelLabel}）を保存しますか？`);
  if (!ok) return;

  try {
    localStorage.setItem(GEMINI_KEY_STORAGE, val);
    localStorage.setItem(GEMINI_MODEL_STORAGE, selectedModel);
    updateGeminiKeyBadge();
    showToast(`Gemini API設定を保存しました (${modelLabel})`);
  } catch (e) {
    showToast('API設定の保存に失敗しました', 'error');
  }
}

async function clearGeminiApiKey() {
  const ok = await showConfirm('AI設定の削除', '保存されているGemini APIキーおよびモデル設定を削除しますか？');
  if (!ok) return;

  try {
    localStorage.removeItem(GEMINI_KEY_STORAGE);
    localStorage.removeItem(GEMINI_MODEL_STORAGE);
    const input = document.getElementById('gemini-api-key-input');
    if (input) input.value = '';
    const modelSelect = document.getElementById('gemini-model-select');
    if (modelSelect) modelSelect.value = DEFAULT_GEMINI_MODEL;
    onGeminiModelSelectChange();
    updateGeminiKeyBadge();
    showToast('Gemini API設定を削除しました', 'info');
  } catch (e) {
    console.error(e);
  }
}

async function callGeminiWithFallback(apiKey, requestBody, onModelAttempt = null, timeoutMs = 45000) {
  if (String(apiKey || '').trim().toUpperCase() === 'TEST') {
    if (onModelAttempt) onModelAttempt('TEST-MODE');
    await new Promise((r) => setTimeout(r, 250));
    const promptStr = JSON.stringify(requestBody || {});
    if (promptStr.includes('クレジットカード')) {
      const d = getTodayDateStr();
      return {
        modelUsed: 'TEST-MODE',
        data: {
          candidates: [{
            content: {
              parts: [{
                text: JSON.stringify({
                  transactions: [
                    { date: d, store: 'Amazon.co.jp (TEST)', amount: 3480, majorId: 'cat_daily', mediumId: 'med_goods', minorId: 'min_stationery' },
                    { date: d, store: '東京電力 (TEST)', amount: 7850, majorId: 'cat_utility', mediumId: 'med_utilities', minorId: 'min_electric' }
                  ]
                })
              }]
            }
          }]
        }
      };
    }
    return {
      modelUsed: 'TEST-MODE',
      data: {
        candidates: [{
          content: {
            parts: [{
              text: JSON.stringify({
                date: getTodayDateStr(),
                store: 'テストスーパー駅前店',
                payment: 'クレジットカード',
                items: [
                  { name: 'テスト国産豚こま切れ', price: 540, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_meat_fish' },
                  { name: 'テスト値引きクーポン', price: -50, majorId: 'cat_food', mediumId: 'med_groceries', minorId: 'min_meat_fish' },
                  { name: 'テストボックスティッシュ', price: 328, majorId: 'cat_daily', mediumId: 'med_consumables', minorId: 'min_paper' }
                ]
              })
            }]
          }
        }]
      }
    };
  }

  const models = getModelsToTry();
  let lastErrorMsg = '';
  const isFileProtocol = window.location.protocol === 'file:';

  for (const modelName of models) {
    if (onModelAttempt) onModelAttempt(modelName);
    const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(modelName)}:generateContent?key=${encodeURIComponent(apiKey)}`;

    const bodiesToTry = [];
    const useHighAccuracy = Boolean(document.getElementById('gemini-high-accuracy-mode')?.checked);
    if (requestBody.generationConfig) {
      if (!useHighAccuracy) {
        bodiesToTry.push({
          ...requestBody,
          generationConfig: {
            ...requestBody.generationConfig,
            thinkingConfig: { thinkingBudget: 0 }
          }
        });
      } else {
        bodiesToTry.push({
          ...requestBody,
          generationConfig: {
            ...requestBody.generationConfig,
            thinkingConfig: { thinkingBudget: 512 }
          }
        });
      }
    }
    bodiesToTry.push(requestBody);

    for (let attemptIdx = 0; attemptIdx < bodiesToTry.length; attemptIdx++) {
      const currentBody = bodiesToTry[attemptIdx];
      const controller = new AbortController();
      const timerId = setTimeout(() => controller.abort(), timeoutMs);
      try {
        const response = await fetch(endpoint, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(currentBody),
          signal: controller.signal
        });
        clearTimeout(timerId);
        if (response.ok) {
          const data = await response.json();
          return { data, modelUsed: modelName };
        }
        const errJson = await response.json().catch(() => ({}));
        const apiMsg = errJson?.error?.message || `HTTP ${response.status}`;
        lastErrorMsg = `[${modelName}] HTTP ${response.status}: ${apiMsg}`;

        if (response.status === 400 && apiMsg.toLowerCase().includes('api key not valid')) {
          throw new Error(lastErrorMsg);
        }
        if (attemptIdx === 0 && bodiesToTry.length > 1 && apiMsg.toLowerCase().includes('thinking')) {
          continue;
        }
        break;
      } catch (err) {
        clearTimeout(timerId);
        if (err.name === 'AbortError') {
          lastErrorMsg = `[${modelName}] タイムアウト（${Math.round(timeoutMs / 1000)}秒経過）`;
          break;
        } else if (err.message && err.message.includes('API key not valid')) {
          throw err;
        } else {
          const hint = isFileProtocol ? '（※HTMLをfile://で直接開いているためブラウザが通信を制限している可能性があります）' : '';
          lastErrorMsg = `${err.message || '通信エラー'} ${hint}`.trim();
          break;
        }
      }
    }
  }
  throw new Error(lastErrorMsg || '利用可能なGeminiモデルに接続できませんでした');
}

async function testGeminiConnection() {
  const keyInput = document.getElementById('gemini-api-key-input');
  const apiKey = (keyInput?.value || getSavedGeminiApiKey()).trim();
  const resultBox = document.getElementById('ai-test-result-box');
  const testBtn = document.getElementById('test-gemini-btn');

  if (!apiKey) {
    showToast('先にGemini APIキーを入力してください', 'error');
    return;
  }

  const modelSelect = document.getElementById('gemini-model-select');
  const customInput = document.getElementById('gemini-custom-model-input');
  let selectedModel = modelSelect ? modelSelect.value : DEFAULT_GEMINI_MODEL;
  if (selectedModel === 'custom') {
    selectedModel = (customInput?.value || '').trim() || DEFAULT_GEMINI_MODEL;
  }
  localStorage.setItem(GEMINI_KEY_STORAGE, apiKey);
  localStorage.setItem(GEMINI_MODEL_STORAGE, selectedModel);
  updateGeminiKeyBadge();

  testBtn.disabled = true;
  resultBox.className = 'rounded-xl p-3 text-xs bg-blue-50 border border-blue-200 text-blue-700';
  resultBox.textContent = 'Gemini APIへ接続テスト中（最大12秒で応答確認）...';
  resultBox.classList.remove('hidden');

  try {
    const { modelUsed } = await callGeminiWithFallback(
      apiKey,
      { contents: [{ parts: [{ text: 'Reply with OK' }] }] },
      (m) => { resultBox.textContent = `接続テスト中... (${m})`; },
      12000
    );
    resultBox.className = 'rounded-xl p-3 text-xs bg-emerald-50 border border-emerald-200 text-emerald-700 font-medium';
    resultBox.textContent = `接続成功！使用可能モデル: ${modelUsed}`;
    showToast(`Gemini接続テスト成功 (${modelUsed})`);
  } catch (err) {
    resultBox.className = 'rounded-xl p-3 text-xs bg-rose-50 border border-rose-200 text-rose-700 break-all';
    resultBox.textContent = `接続エラー: ${err.message}`;
    showToast('接続テストに失敗しました。エラー詳細を確認してください', 'error');
  } finally {
    testBtn.disabled = false;
  }
}

function buildCategoryHierarchyPromptText() {
  const lines = [];
  for (const maj of appState.categories) {
    for (const med of maj.mediums) {
      for (const min of med.minors) {
        lines.push(`${maj.id}|${med.id}|${min.id}:${maj.name}>${med.name}>${min.name}`);
      }
    }
  }
  return lines.join('\n');
}

async function imageElementToJpegBase64(imgElement) {
  const canvas = document.createElement('canvas');
  const maxDim = 1500;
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
  ctx.filter = 'contrast(1.12) brightness(1.03)';
  ctx.drawImage(imgElement, 0, 0, w, h);
  ctx.filter = 'none';
  const dataUrl = canvas.toDataURL('image/jpeg', 0.85);
  return dataUrl.split(',')[1];
}

function buildReceiptAnalysisPrompt(categoryListText) {
  return `添付レシート画像を注意深く読み取り、購入日・店舗名・支払方法・レシートの最終支払合計金額・商品明細を抽出し、以下のJSON形式のみを出力してください（マークダウン装飾や説明文は一切不要）。
{"date":"YYYY-MM-DD","store":"店舗名","payment":"支払方法","receiptTotal":最終支払合計の整数,"items":[{"name":"商品名","price":整数,"majorId":"ID","mediumId":"ID","minorId":"ID"}]}

【高精度読み取り・個別行保持・外税・検算ルール】
1. レシートに印字された商品名・単価・数量・値引きを1行ずつ正確に読み取ってください（数字の「0/6/8/9」や「1/7」の誤読に注意）。
2. 【重要・同一商品の個別保持】同じ商品名がレシート上で複数行に分かれて印字されている場合は、絶対に1つに合算・まとめず、印字されている行数分そのまま個別の明細要素として出力してください（1行内に「2個 @150」とまとめられている場合のみ 300 として計算）。
3. 値引き・割引・クーポン・ポイント利用は必ずマイナス整数（例: -50, -100）として出力してください。
4. 【重要・外税対応】外税方式のレシート（各商品が税抜価格で記載され、下部に「外税」「消費税」「8%対象 税○○円」「10%対象 税○○円」等があるレシート）の場合は、各商品は税抜価格のまま抽出し、必ず「消費税（外税8%）」「消費税（外税10%）」または「消費税（外税）」という独立した明細行を追加してください（その際の分類IDは最も購入金額が多い商品の分類ID、または日用品・食料品のIDを選択）。
5. 内税方式（各商品が税込価格で、下部に「(内消費税等 ○○円)」と括弧書きされているだけの場合）は、重複計上になるため消費税行は追加しないでください。
6. 最終的に items の price の合計が、レシートに印字された最終支払合計金額（receiptTotal）と1円単位で完全に一致するように検算してから出力してください。
7. 小計・合計・お預り・お釣り・会員番号・レシートNo.・税対象額（税抜小計）の行は商品明細から除外してください。
8. majorId / mediumId / minorId は必ず以下の【分類ID一覧】から最も適切なIDを選んでください。

【分類ID一覧】
${categoryListText}`;
}

function extractJsonObjectFromText(rawText) {
  const cleaned = String(rawText || '').replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
  const firstBrace = cleaned.indexOf('{');
  const lastBrace = cleaned.lastIndexOf('}');
  if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
    return JSON.parse(cleaned.slice(firstBrace, lastBrace + 1));
  }
  return JSON.parse(cleaned);
}

function dataUrlToCompressedJpegBase64(dataUrl) {
  return new Promise((resolve, reject) => {
    const tempImg = new Image();
    tempImg.onload = async () => {
      try {
        const b64 = await imageElementToJpegBase64(tempImg);
        resolve(b64);
      } catch (e) {
        reject(e);
      }
    };
    tempImg.onerror = () => reject(new Error('画像の変換に失敗しました'));
    tempImg.src = dataUrl;
  });
}

function applyParsedReceiptJsonToForm(parsed, modelUsed) {
  if (parsed.date && /^\d{4}-\d{2}-\d{2}$/.test(parsed.date)) {
    document.getElementById('form-date').value = parsed.date;
  }
  if (parsed.store) {
    document.getElementById('form-store').value = sanitizeText(parsed.store, 80);
  }
  if (parsed.payment) {
    const matchedPay = appState.payments.find((p) => p.includes(parsed.payment) || parsed.payment.includes(p));
    if (matchedPay) document.getElementById('form-payment').value = matchedPay;
  }

  const rawItems = Array.isArray(parsed.items) ? parsed.items : [];
  if (rawItems.length === 0) throw new Error('商品明細を抽出できませんでした');

  const normalizedItems = rawItems.map((itm) => ({
    name: sanitizeText(itm.name, 100, '商品'),
    price: sanitizeSignedInt(itm.price, 0),
    majorId: itm.majorId,
    mediumId: itm.mediumId,
    minorId: itm.minorId
  }));

  // レシート支払合計(receiptTotal)と明細合計の差額（外税の取りこぼし等）を自動検算・補完
  const receiptTotal = sanitizeSignedInt(parsed.receiptTotal, 0);
  const itemsSum = normalizedItems.reduce((acc, i) => acc + i.price, 0);
  const diff = receiptTotal - itemsSum;
  const hasTaxLine = normalizedItems.some((i) => /外税|消費税/.test(i.name));

  if (receiptTotal > 0 && diff > 0 && diff <= Math.ceil(receiptTotal * 0.15) && !hasTaxLine) {
    const topItem = [...normalizedItems].sort((a, b) => b.price - a.price)[0] || normalizedItems[0];
    normalizedItems.push({
      name: '消費税（外税自動補完）',
      price: diff,
      majorId: topItem?.majorId || appState.categories[0]?.id || '',
      mediumId: topItem?.mediumId || '',
      minorId: topItem?.minorId || ''
    });
  }

  const container = document.getElementById('item-rows-container');
  container.innerHTML = '';
  for (const itm of normalizedItems) {
    addItemRow(itm);
  }

  document.getElementById('receipt-raw-text').value = normalizedItems
    .map((i) => `${i.name} ¥${Number(i.price).toLocaleString()}`)
    .join('\n');

  showToast(`AIが${normalizedItems.length}点の明細と分類を自動抽出しました (${modelUsed})`);
}

function openAiSettingsViewOrModal() {
  if (typeof openAiKeySettings === 'function') {
    openAiKeySettings();
  } else if (typeof openAiKeySettingsFromEntry === 'function') {
    openAiKeySettingsFromEntry();
  }
}

async function analyzeQueuedReceiptsWithGemini() {
  const apiKey = getSavedGeminiApiKey();
  if (!apiKey) {
    showToast('先にAPIキーを設定してください', 'error');
    openAiSettingsViewOrModal();
    return;
  }

  const imagesToSend = [...queuedReceiptDataUrls];
  const currentImg = document.getElementById('receipt-preview-img');
  if (currentImg && currentImg.src && currentImg.src.startsWith('data:') && !imagesToSend.includes(currentImg.src)) {
    imagesToSend.push(currentImg.src);
  }

  if (imagesToSend.length === 0) {
    showToast('保存されたレシート画像がありません', 'error');
    return;
  }

  const aiBtn = document.getElementById('analyze-queued-receipts-btn');
  const progressBox = document.getElementById('ocr-progress-box');
  const statusText = document.getElementById('ocr-status-text');
  const percentText = document.getElementById('ocr-percent-text');
  const progressBar = document.getElementById('ocr-progress-bar');
  const errDetailBox = document.getElementById('ai-error-detail-box');

  if (aiBtn) aiBtn.disabled = true;
  if (errDetailBox) {
    errDetailBox.classList.add('hidden');
    errDetailBox.textContent = '';
  }
  if (progressBox) progressBox.classList.remove('hidden');
  if (statusText) statusText.textContent = `保存済みレシート(${imagesToSend.length}枚)をまとめてGemini AIへ送信中...`;
  if (percentText) percentText.textContent = '40%';
  if (progressBar) progressBar.style.width = '40%';

  try {
    const imageParts = [];
    for (const dataUrl of imagesToSend) {
      const base64Data = await dataUrlToCompressedJpegBase64(dataUrl);
      imageParts.push({
        inlineData: {
          mimeType: 'image/jpeg',
          data: base64Data
        }
      });
    }

    const categoryListText = buildCategoryHierarchyPromptText();
    const promptText = `添付の保存済みレシート画像（${imagesToSend.length}枚）からすべての商品明細を読み取り、以下のJSON形式のみを出力してください（マークダウン不要）。
{"date":"YYYY-MM-DD","store":"店舗名","payment":"支払方法","receiptTotal":最終支払合計の整数,"items":[{"name":"商品名","price":整数,"majorId":"ID","mediumId":"ID","minorId":"ID"}]}
ルール:
1. 【重要・同一商品の個別保持】同じ商品名が複数行に分かれて印字されている場合（または複数枚のレシートに同じ商品がある場合）でも、絶対に1つに合算・まとめず、1行ずつ個別の明細としてそのまま出力してください。
2. 値引きはマイナス整数(例:-50)。
3. 外税方式のレシートで各商品が税抜表示の場合は、必ず「消費税（外税8%）」「消費税（外税10%）」または「消費税（外税）」を独立した明細行として追加し、itemsの合計がレシートの最終支払合計(receiptTotal)と一致するようにしてください（内税の括弧書きは追加不要）。
4. 小計・合計・お釣り・税対象額まとめ行は除外。IDは下記一覧から選択。

【分類ID一覧】
${categoryListText}`;

    const { data, modelUsed } = await callGeminiWithFallback(
      apiKey,
      {
        contents: [{
          parts: [
            { text: promptText },
            ...imageParts
          ]
        }],
        generationConfig: {
          responseMimeType: 'application/json',
          temperature: 0.1
        }
      },
      (m) => {
        if (statusText) statusText.textContent = `保存済み画像(${imagesToSend.length}枚)を高速AI解析中 (${m})...`;
        if (percentText) percentText.textContent = '75%';
        if (progressBar) progressBar.style.width = '75%';
      },
      90000
    );

    const rawJsonText = data?.candidates?.[0]?.content?.parts?.[0]?.text || '';
    const parsed = extractJsonObjectFromText(rawJsonText);

    if (percentText) percentText.textContent = '100%';
    if (progressBar) progressBar.style.width = '100%';
    if (statusText) statusText.textContent = `AI一括解析完了！(${modelUsed})`;

    applyParsedReceiptJsonToForm(parsed, modelUsed);
    queuedReceiptDataUrls = [];
    renderReceiptQueueUI();
  } catch (err) {
    console.error('Gemini Multi-Receipt Error:', err);
    if (statusText) statusText.textContent = 'AI一括解析エラー';
    if (errDetailBox) {
      errDetailBox.textContent = `詳細エラー: ${err.message}`;
      errDetailBox.classList.remove('hidden');
    }
    showToast('保存済み画像のAI解析に失敗しました。エラー詳細を確認してください', 'error');
  } finally {
    if (aiBtn) aiBtn.disabled = false;
  }
}

async function runGeminiReceiptAnalysis() {
  const apiKey = getSavedGeminiApiKey();
  if (!apiKey) {
    showToast('先に「APIキー・モデル設定」からGemini APIキーを登録してください', 'error');
    openAiSettingsViewOrModal();
    return;
  }

  const img = document.getElementById('receipt-preview-img');
  if (!img.src) {
    showToast('先にレシート画像を撮影または選択してください', 'error');
    return;
  }

  const aiBtn = document.getElementById('run-ai-ocr-btn');
  const progressBox = document.getElementById('ocr-progress-box');
  const statusText = document.getElementById('ocr-status-text');
  const percentText = document.getElementById('ocr-percent-text');
  const progressBar = document.getElementById('ocr-progress-bar');
  const errDetailBox = document.getElementById('ai-error-detail-box');

  aiBtn.disabled = true;
  if (errDetailBox) {
    errDetailBox.classList.add('hidden');
    errDetailBox.textContent = '';
  }
  progressBox.classList.remove('hidden');
  statusText.textContent = 'Gemini AIへレシート画像を送信中...';
  percentText.textContent = '35%';
  progressBar.style.width = '35%';

  try {
    const base64Data = await imageElementToJpegBase64(img);
    const categoryListText = buildCategoryHierarchyPromptText();
    const promptText = buildReceiptAnalysisPrompt(categoryListText);

    const { data, modelUsed } = await callGeminiWithFallback(
      apiKey,
      {
        contents: [{
          parts: [
            { text: promptText },
            {
              inlineData: {
                mimeType: 'image/jpeg',
                data: base64Data
              }
            }
          ]
        }],
        generationConfig: {
          responseMimeType: 'application/json',
          temperature: 0.1
        }
      },
      (m) => {
        statusText.textContent = `高速AI解析中 (${m})...`;
        percentText.textContent = '70%';
        progressBar.style.width = '70%';
      },
      90000
    );

    const rawJsonText = data?.candidates?.[0]?.content?.parts?.[0]?.text || '';
    const parsed = extractJsonObjectFromText(rawJsonText);

    percentText.textContent = '100%';
    progressBar.style.width = '100%';
    statusText.textContent = `AI解析完了！(${modelUsed})`;

    applyParsedReceiptJsonToForm(parsed, modelUsed);
  } catch (err) {
    console.error('Gemini OCR Error:', err);
    statusText.textContent = 'AI解析エラー';
    if (errDetailBox) {
      errDetailBox.textContent = `詳細エラー: ${err.message}`;
      errDetailBox.classList.remove('hidden');
    }
    showToast('AI解析に失敗しました。エラー詳細を確認してください', 'error');
  } finally {
    aiBtn.disabled = false;
  }
}

function insertSampleReceiptText() {
  document.getElementById('receipt-raw-text').value = [
    `${getTodayDateStr().replace(/-/g, '/')} ライフ 駅前店`,
    '国産若鶏もも肉 648',
    'トマト 3個 298',
    'おいしい牛乳 238',
    '値引き -50',
    'ボックスティッシュ 5箱 398',
    '小計 1,532',
    '合計 1,532',
    'PayPay支払い'
  ].join('\n');
}

function guessCategoryByProductName(productName) {
  const rules = [
    { keywords: ['野菜', 'キャベツ', 'トマト', 'きゅうり', '玉ねぎ', 'りんご', 'バナナ', '果物', 'サラダ'], maj: '食費', med: '食料品', min: '野菜' },
    { keywords: ['肉', '豚', '牛', '鶏', '魚', '鮭', 'さば', '刺身', 'ハム', 'ソーセージ'], maj: '食費', med: '食料品', min: '肉' },
    { keywords: ['牛乳', '卵', 'たまご', '豆腐', '納豆', 'ヨーグルト', 'チーズ'], maj: '食費', med: '食料品', min: '乳製品' },
    { keywords: ['パン', '米', 'おにぎり', 'うどん', 'そば', 'パスタ', '麺'], maj: '食費', med: '食料品', min: '米' },
    { keywords: ['茶', '水', 'コーヒー', 'ジュース', 'ビール', '酒', '菓子', 'チョコ', 'アイス'], maj: '食費', med: '食料品', min: 'お菓子' },
    { keywords: ['弁当', '惣菜', '唐揚げ', 'コロッケ', '冷凍'], maj: '食費', med: '食料品', min: '惣菜' },
    { keywords: ['ランチ', '定食', 'ラーメン', 'カフェ', 'スタバ', 'マック'], maj: '食費', med: '外食', min: 'ランチ' },
    { keywords: ['洗剤', 'シャンプー', '石鹸', 'スポンジ', '歯磨き'], maj: '日用品', med: '消耗品', min: '洗剤' },
    { keywords: ['ティッシュ', 'トイレットペーパー', 'キッチンペーパー', 'ゴミ袋'], maj: '日用品', med: '消耗品', min: 'ティッシュ' },
    { keywords: ['薬', 'マスク', '絆創膏', '病院', 'クリニック'], maj: '医療', med: '病院', min: '処方薬' }
  ];

  for (const r of rules) {
    if (r.keywords.some((kw) => productName.includes(kw))) {
      const maj = appState.categories.find((c) => c.name.includes(r.maj));
      if (maj) {
        const med = maj.mediums.find((m) => m.name.includes(r.med)) || maj.mediums[0];
        const min = med?.minors.find((n) => n.name.includes(r.min)) || med?.minors[0];
        return { majorId: maj.id, mediumId: med?.id || '', minorId: min?.id || '' };
      }
    }
  }
  const defMaj = appState.categories[0];
  return {
    majorId: defMaj?.id || '',
    mediumId: defMaj?.mediums[0]?.id || '',
    minorId: defMaj?.mediums[0]?.minors[0]?.id || ''
  };
}

function parseReceiptTextToForm() {
  const raw = document.getElementById('receipt-raw-text').value || '';
  const lines = raw.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  if (lines.length === 0) {
    showToast('解析するテキストを入力してください', 'error');
    return;
  }

  const fullText = lines.join('\n');
  const dateMatch = fullText.match(/(20\d{2})[\/\-\.年](\d{1,2})[\/\-\.月](\d{1,2})/);
  if (dateMatch) {
    const parsedDate = `${dateMatch[1]}-${String(dateMatch[2]).padStart(2, '0')}-${String(dateMatch[3]).padStart(2, '0')}`;
    if (sanitizeDate(parsedDate)) document.getElementById('form-date').value = parsedDate;
  }

  const matchedStore = appState.stores.find((s) => fullText.includes(s));
  if (matchedStore) {
    document.getElementById('form-store').value = matchedStore;
  } else {
    const firstNonNumLine = lines.find((l) => !/\d{3,}/.test(l) && l.length >= 2 && l.length <= 24);
    if (firstNonNumLine) document.getElementById('form-store').value = sanitizeText(firstNonNumLine, 60);
  }

  const matchedPay = appState.payments.find((p) => fullText.includes(p.split(' ')[0]));
  if (matchedPay) document.getElementById('form-payment').value = matchedPay;

  const ignoreWords = ['小計', '合計', 'お預', 'お釣', '釣銭', '外税', '内税', '消費税', '対象', 'クレジット', '現金', 'PayPay', 'ポイント', '領収', 'TEL', '電話', 'No.'];
  const extractedItems = [];

  for (const line of lines) {
    if (ignoreWords.some((w) => line.includes(w))) continue;
    const m = line.match(/^(.+?)\s+[¥￥]?\s*([\-▲△]?\s*\d{1,3}(?:,\d{3})*|\d+)\s*円?\s*[*※軽]?$/);
    if (m) {
      const itemName = sanitizeText(m[1].replace(/[*※軽]$/, '').trim(), 80);
      const rawNumStr = m[2].replace(/[,円\s]/g, '').replace(/^[▲△]/, '-');
      const price = Number(rawNumStr);
      if (itemName && Number.isFinite(price) && price !== 0 && Math.abs(price) < 1000000) {
        const cat = guessCategoryByProductName(itemName);
        extractedItems.push({ name: itemName, price, ...cat });
      }
    }
  }

  if (extractedItems.length === 0) {
    showToast('商品行と金額を自動抽出できませんでした。手動で入力してください', 'error');
    return;
  }

  const container = document.getElementById('item-rows-container');
  container.innerHTML = '';
  for (const itm of extractedItems) addItemRow(itm);
  showToast(`${extractedItems.length}点の商品を抽出してフォームに反映しました`);
}

// =========================================================================
// 7. マスタ管理（大・中・小分類 / 購入先 / 支払方法）共通操作
// =========================================================================
function renderAllMasterViews() {
  renderMasterCategories();
  renderMasterStores();
  renderMasterPayments();
}

async function addMajorCategory() {
  const input = document.getElementById('new-major-name');
  const name = sanitizeText(input.value, 50);
  if (!name) {
    showToast('大分類名を入力してください', 'error');
    return;
  }
  const ok = await showConfirm('大分類の追加', `大分類「${name}」を追加しますか？`);
  if (!ok) return;

  const newMaj = {
    id: uid('cat'),
    name,
    mediums: [{ id: uid('med'), name: '一般', minors: [{ id: uid('min'), name: 'その他' }] }]
  };
  appState.categories.push(newMaj);
  selectedMasterMajorId = newMaj.id;
  selectedMasterMediumId = newMaj.mediums[0].id;
  input.value = '';
  saveAppState();
  renderMasterCategories();
  showToast(`大分類「${name}」を追加しました`);
}

async function addMediumCategory() {
  const currentMajor = appState.categories.find((c) => c.id === selectedMasterMajorId);
  if (!currentMajor) return;
  const input = document.getElementById('new-medium-name');
  const name = sanitizeText(input.value, 50);
  if (!name) {
    showToast('中分類名を入力してください', 'error');
    return;
  }
  const ok = await showConfirm('中分類の追加', `大分類「${currentMajor.name}」に中分類「${name}」を追加しますか？`);
  if (!ok) return;

  const newMed = {
    id: uid('med'),
    name,
    minors: [{ id: uid('min'), name: 'その他' }]
  };
  currentMajor.mediums.push(newMed);
  selectedMasterMediumId = newMed.id;
  input.value = '';
  saveAppState();
  renderMasterCategories();
  showToast(`中分類「${name}」を追加しました`);
}

async function addMinorCategory() {
  const currentMajor = appState.categories.find((c) => c.id === selectedMasterMajorId);
  const currentMedium = currentMajor?.mediums.find((m) => m.id === selectedMasterMediumId);
  if (!currentMedium) return;
  const input = document.getElementById('new-minor-name');
  const name = sanitizeText(input.value, 50);
  if (!name) {
    showToast('小分類名を入力してください', 'error');
    return;
  }
  const ok = await showConfirm('小分類の追加', `中分類「${currentMedium.name}」に小分類「${name}」を追加しますか？`);
  if (!ok) return;

  currentMedium.minors.push({ id: uid('min'), name });
  input.value = '';
  saveAppState();
  renderMasterCategories();
  showToast(`小分類「${name}」を追加しました`);
}

async function renameCategoryNode(level, id) {
  if (level === 'major') {
    const maj = appState.categories.find((c) => c.id === id);
    if (!maj) return;
    const nextName = await showPrompt('大分類の名称変更', maj.name);
    if (nextName && nextName !== maj.name) {
      const ok = await showConfirm('大分類の変更', `大分類「${maj.name}」を「${nextName}」に変更しますか？`);
      if (!ok) return;
      maj.name = sanitizeText(nextName, 50, maj.name);
      saveAppState();
      renderMasterCategories();
      showToast('大分類名を変更しました');
    }
  } else if (level === 'medium') {
    const maj = appState.categories.find((c) => c.id === selectedMasterMajorId);
    const med = maj?.mediums.find((m) => m.id === id);
    if (!med) return;
    const nextName = await showPrompt('中分類の名称変更', med.name);
    if (nextName && nextName !== med.name) {
      const ok = await showConfirm('中分類の変更', `中分類「${med.name}」を「${nextName}」に変更しますか？`);
      if (!ok) return;
      med.name = sanitizeText(nextName, 50, med.name);
      saveAppState();
      renderMasterCategories();
      showToast('中分類名を変更しました');
    }
  } else if (level === 'minor') {
    const maj = appState.categories.find((c) => c.id === selectedMasterMajorId);
    const med = maj?.mediums.find((m) => m.id === selectedMasterMediumId);
    const min = med?.minors.find((n) => n.id === id);
    if (!min) return;
    const nextName = await showPrompt('小分類の名称変更', min.name);
    if (nextName && nextName !== min.name) {
      const ok = await showConfirm('小分類の変更', `小分類「${min.name}」を「${nextName}」に変更しますか？`);
      if (!ok) return;
      min.name = sanitizeText(nextName, 50, min.name);
      saveAppState();
      renderMasterCategories();
      showToast('小分類名を変更しました');
    }
  }
}

async function deleteCategoryNode(level, id) {
  if (level === 'major') {
    if (appState.categories.length <= 1) {
      showToast('大分類は最低1つ残す必要があります', 'error');
      return;
    }
    const target = appState.categories.find((c) => c.id === id);
    const ok = await showConfirm('大分類の削除', `大分類「${target?.name || ''}」とその配下の中・小分類を削除しますか？`);
    if (!ok) return;
    appState.categories = appState.categories.filter((c) => c.id !== id);
  } else if (level === 'medium') {
    const maj = appState.categories.find((c) => c.id === selectedMasterMajorId);
    if (!maj || maj.mediums.length <= 1) {
      showToast('中分類は最低1つ残す必要があります', 'error');
      return;
    }
    const target = maj.mediums.find((m) => m.id === id);
    const ok = await showConfirm('中分類の削除', `中分類「${target?.name || ''}」を削除しますか？`);
    if (!ok) return;
    maj.mediums = maj.mediums.filter((m) => m.id !== id);
  } else if (level === 'minor') {
    const maj = appState.categories.find((c) => c.id === selectedMasterMajorId);
    const med = maj?.mediums.find((m) => m.id === selectedMasterMediumId);
    if (!med || med.minors.length <= 1) {
      showToast('小分類は最低1つ残す必要があります', 'error');
      return;
    }
    const target = med.minors.find((n) => n.id === id);
    const ok = await showConfirm('小分類の削除', `小分類「${target?.name || ''}」を削除しますか？`);
    if (!ok) return;
    med.minors = med.minors.filter((n) => n.id !== id);
  }
  saveAppState();
  renderMasterCategories();
  showToast('分類を削除しました');
}

async function addStoreMaster() {
  const input = document.getElementById('new-store-name');
  const name = sanitizeText(input.value, 60);
  if (!name) return;
  if (appState.stores.includes(name)) {
    showToast('すでに登録済みの店舗名です', 'error');
    return;
  }
  const ok = await showConfirm('購入先の追加', `購入先（店舗）「${name}」を追加しますか？`);
  if (!ok) return;

  appState.stores.unshift(name);
  input.value = '';
  saveAppState();
  syncFormMasterOptions();
  renderMasterStores();
  showToast(`購入先「${name}」を追加しました`);
}

async function addPaymentMaster() {
  const input = document.getElementById('new-payment-name');
  const name = sanitizeText(input.value, 50);
  if (!name) return;
  if (appState.payments.includes(name)) {
    showToast('すでに登録済みの支払方法です', 'error');
    return;
  }
  const ok = await showConfirm('支払方法の追加', `支払方法「${name}」を追加しますか？`);
  if (!ok) return;

  appState.payments.push(name);
  input.value = '';
  saveAppState();
  syncFormMasterOptions();
  renderMasterPayments();
  showToast(`支払方法「${name}」を追加しました`);
}

async function quickAddMaster(type) {
  if (type === 'stores') {
    const name = await showPrompt('新しい購入先（店舗名）を追加');
    if (name) {
      const clean = sanitizeText(name, 60);
      if (!clean) return;
      const ok = await showConfirm('購入先の追加', `購入先「${clean}」を追加しますか？`);
      if (!ok) return;
      if (!appState.stores.includes(clean)) appState.stores.unshift(clean);
      saveAppState();
      syncFormMasterOptions();
      document.getElementById('form-store').value = clean;
      showToast(`店舗「${clean}」を追加しました`);
    }
  } else if (type === 'payments') {
    const name = await showPrompt('新しい支払方法を追加');
    if (name) {
      const clean = sanitizeText(name, 50);
      if (!clean) return;
      const ok = await showConfirm('支払方法の追加', `支払方法「${clean}」を追加しますか？`);
      if (!ok) return;
      if (!appState.payments.includes(clean)) appState.payments.push(clean);
      saveAppState();
      syncFormMasterOptions();
      document.getElementById('form-payment').value = clean;
      showToast(`支払方法「${clean}」を追加しました`);
    }
  }
}

// =========================================================================
// 8. データ入出力（CSV / JSON / サンプル復元 / 初期化） & 共通イベント委譲
// =========================================================================
function toggleDataMenu(event) {
  if (event) event.stopPropagation();
  const dropdown = document.getElementById('data-menu-dropdown');
  const btn = document.getElementById('data-menu-btn');
  if (!dropdown) return;
  const isHidden = dropdown.classList.contains('hidden');
  dropdown.classList.toggle('hidden', !isHidden);
  if (btn) btn.setAttribute('aria-expanded', String(isHidden));
}

function closeDataMenu() {
  const dropdown = document.getElementById('data-menu-dropdown');
  const btn = document.getElementById('data-menu-btn');
  if (dropdown) dropdown.classList.add('hidden');
  if (btn) btn.setAttribute('aria-expanded', 'false');
}

function exportCSV() {
  const rows = [['レシートID', '購入日', '購入先', '支払方法', '商品名', '金額', '大分類', '中分類', '小分類', 'メモ']];
  for (const rec of appState.receipts) {
    for (const itm of rec.items || []) {
      const names = findCategoryNames(itm.majorId, itm.mediumId, itm.minorId);
      rows.push([
        rec.id,
        rec.date,
        rec.store,
        rec.payment,
        itm.name,
        String(itm.price),
        names.majorName,
        names.mediumName,
        names.minorName,
        rec.memo || ''
      ]);
    }
  }
  const csvContent = '\uFEFF' + rows
    .map((r) => r.map((cell) => `"${String(cell).replace(/"/g, '""')}"`).join(','))
    .join('\r\n');

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  downloadBlob(blob, `kakeibo_${currentMonth}.csv`);
  showToast('CSVファイルを出力しました');
}

function exportJSON() {
  const blob = new Blob([JSON.stringify(appState, null, 2)], { type: 'application/json' });
  downloadBlob(blob, `kakeibo_backup_${getTodayDateStr()}.json`);
  showToast('JSONバックアップを保存しました');
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function importJSON(event) {
  const file = event.target.files?.[0];
  if (!file) return;
  try {
    const text = await file.text();
    const parsed = JSON.parse(text);
    const ok = await showConfirm('バックアップの復元', '現在の家計簿データをバックアップファイルの内容で上書きしますか？');
    if (!ok) return;
    appState = sanitizeAppState(parsed);
    saveAppState();
    syncFormMasterOptions();
    resetReceiptForm();
    refreshDashboard();
    showToast('バックアップデータを復元しました');
  } catch (e) {
    showToast('不正なJSONファイルです', 'error');
  } finally {
    event.target.value = '';
  }
}

async function resetToSampleData() {
  const ok = await showConfirm('サンプルデータの再投入', '現在のデータを初期サンプルデータに置き換えますか？');
  if (!ok) return;
  appState = createDefaultData();
  saveAppState();
  currentMonth = getTodayMonthStr();
  document.getElementById('current-month-picker').value = currentMonth;
  syncFormMasterOptions();
  resetReceiptForm();
  refreshDashboard();
  showToast('サンプルデータを再投入しました');
}

async function clearAllData() {
  const ok = await showConfirm('全データの初期化', 'すべての購入履歴を削除し、空の状態に初期化しますか？（分類・店舗マスタは保持されます）');
  if (!ok) return;
  appState.receipts = [];
  saveAppState();
  resetReceiptForm();
  refreshDashboard();
  showToast('購入履歴をすべて初期化しました');
}

document.addEventListener('click', async (e) => {
  const dataMenuContainer = document.getElementById('data-menu-container');
  if (dataMenuContainer && !dataMenuContainer.contains(e.target)) {
    closeDataMenu();
  }

  const btn = e.target.closest('[data-action]');
  if (!btn) return;
  const action = btn.dataset.action;

  if (action === 'toggle-node') {
    const key = btn.dataset.key;
    if (expandedNodes.has(key)) expandedNodes.delete(key);
    else expandedNodes.add(key);
    refreshDashboard();
  } else if (action === 'toggle-receipt-detail') {
    const id = btn.dataset.id;
    if (expandedReceipts.has(id)) expandedReceipts.delete(id);
    else expandedReceipts.add(id);
    renderHistory();
  } else if (action === 'edit-receipt') {
    startEditReceipt(btn.dataset.id);
  } else if (action === 'copy-receipt') {
    copyReceiptToForm(btn.dataset.id);
  } else if (action === 'delete-receipt') {
    await deleteReceipt(btn.dataset.id);
  } else if (action === 'remove-row') {
    removeItemRow(btn.dataset.rowId);
  } else if (action === 'select-master-major') {
    selectedMasterMajorId = btn.dataset.id;
    const maj = appState.categories.find((c) => c.id === selectedMasterMajorId);
    selectedMasterMediumId = maj?.mediums[0]?.id || '';
    renderMasterCategories();
  } else if (action === 'select-master-medium') {
    selectedMasterMediumId = btn.dataset.id;
    renderMasterCategories();
  } else if (action === 'rename-major') {
    await renameCategoryNode('major', btn.dataset.id);
  } else if (action === 'delete-major') {
    await deleteCategoryNode('major', btn.dataset.id);
  } else if (action === 'rename-medium') {
    await renameCategoryNode('medium', btn.dataset.id);
  } else if (action === 'delete-medium') {
    await deleteCategoryNode('medium', btn.dataset.id);
  } else if (action === 'rename-minor') {
    await renameCategoryNode('minor', btn.dataset.id);
  } else if (action === 'delete-minor') {
    await deleteCategoryNode('minor', btn.dataset.id);
  } else if (action === 'rename-store') {
    const idx = Number(btn.dataset.idx);
    const cur = appState.stores[idx];
    if (!cur) return;
    const next = await showPrompt('購入先名の変更', cur);
    if (next && next !== cur) {
      const clean = sanitizeText(next, 60, cur);
      const ok = await showConfirm('購入先の変更', `購入先「${cur}」を「${clean}」に変更しますか？`);
      if (!ok) return;
      appState.stores[idx] = clean;
      saveAppState();
      syncFormMasterOptions();
      renderMasterStores();
      showToast('購入先名を変更しました');
    }
  } else if (action === 'delete-store') {
    const idx = Number(btn.dataset.idx);
    const target = appState.stores[idx];
    const ok = await showConfirm('購入先の削除', `購入先「${target || ''}」を削除しますか？`);
    if (!ok) return;
    appState.stores.splice(idx, 1);
    saveAppState();
    syncFormMasterOptions();
    renderMasterStores();
    showToast('購入先を削除しました');
  } else if (action === 'rename-payment') {
    const idx = Number(btn.dataset.idx);
    const cur = appState.payments[idx];
    if (!cur) return;
    const next = await showPrompt('支払方法の変更', cur);
    if (next && next !== cur) {
      const clean = sanitizeText(next, 50, cur);
      const ok = await showConfirm('支払方法の変更', `支払方法「${cur}」を「${clean}」に変更しますか？`);
      if (!ok) return;
      appState.payments[idx] = clean;
      saveAppState();
      syncFormMasterOptions();
      renderMasterPayments();
      showToast('支払方法名を変更しました');
    }
  } else if (action === 'delete-payment') {
    const idx = Number(btn.dataset.idx);
    if (appState.payments.length <= 1) {
      showToast('支払方法は最低1つ残す必要があります', 'error');
      return;
    }
    const target = appState.payments[idx];
    const ok = await showConfirm('支払方法の削除', `支払方法「${target || ''}」を削除しますか？`);
    if (!ok) return;
    appState.payments.splice(idx, 1);
    saveAppState();
    syncFormMasterOptions();
    renderMasterPayments();
    showToast('支払方法を削除しました');
  }
});

// =========================================================================
// 9. 拡張機能（口座残高予測・収入・固定費・クレカAI・予算・5シートExcel・GAS同期）
// =========================================================================
let extraFinanceState = loadExtraFinanceState();

function loadExtraFinanceState() {
  try {
    const raw = localStorage.getItem(EXTRA_FINANCE_STORAGE);
    if (raw) {
      const p = JSON.parse(raw);
      return {
        bank: {
          baseBalance: Number(p?.bank?.baseBalance) || 350000,
          baseDate: sanitizeDate(p?.bank?.baseDate, getTodayDateStr()),
          cardClosingDay: Math.min(31, Math.max(1, Number(p?.bank?.cardClosingDay) || 2)),
          cardDebitDay: Math.min(31, Math.max(1, Number(p?.bank?.cardDebitDay) || 2)),
          cardReserveNextMonth: p?.bank?.cardReserveNextMonth !== false,
          cardRules: (p?.bank?.cardRules && typeof p.bank.cardRules === 'object') ? p.bank.cardRules : {}
        },
        incomes: Array.isArray(p?.incomes) ? p.incomes : [],
        fixedCosts: Array.isArray(p?.fixedCosts) && p.fixedCosts.length > 0 ? p.fixedCosts : [
          { id: 'fix_1', name: '生命保険料', amount: 12000, day: 27, payment: '口座振替', majorId: 'cat_medical', mediumId: 'med_hospital', minorId: 'min_clinic' },
          { id: 'fix_2', name: '住民税・税金積立', amount: 15000, day: 25, payment: '口座振替', majorId: 'cat_utility', mediumId: 'med_housing', minorId: 'min_rent' }
        ],
        atmHistory: Array.isArray(p?.atmHistory) ? p.atmHistory : [],
        budgets: (p?.budgets && typeof p.budgets === 'object') ? p.budgets : {
          cat_food: 45000,
          cat_daily: 12000,
          cat_medical: 8000,
          cat_transport: 15000,
          cat_hobby: 15000,
          cat_utility: 65000
        }
      };
    }
  } catch (e) {}
  return {
    bank: { baseBalance: 350000, baseDate: getTodayDateStr(), cardClosingDay: 2, cardDebitDay: 2, cardReserveNextMonth: true, cardRules: {} },
    incomes: [],
    fixedCosts: [
      { id: 'fix_1', name: '生命保険料', amount: 12000, day: 27, payment: '口座振替', majorId: 'cat_medical', mediumId: 'med_hospital', minorId: 'min_clinic' },
      { id: 'fix_2', name: '住民税・税金積立', amount: 15000, day: 25, payment: '口座振替', majorId: 'cat_utility', mediumId: 'med_housing', minorId: 'min_rent' }
    ],
    atmHistory: [],
    budgets: { cat_food: 45000, cat_daily: 12000, cat_medical: 8000, cat_transport: 15000, cat_hobby: 15000, cat_utility: 65000 }
  };
}

function saveExtraFinanceState(triggerSync = true) {
  try {
    localStorage.setItem(EXTRA_FINANCE_STORAGE, JSON.stringify(extraFinanceState));
    if (triggerSync) pushToCloudSyncSilent();
  } catch (e) {}
}

function isCreditCardPayment(paymentName) {
  const p = String(paymentName || '').toLowerCase();
  return p.includes('クレジット') || p.includes('カード') || p.includes('credit');
}

function isCashPayment(paymentName) {
  const p = String(paymentName || '').toLowerCase();
  return p.includes('現金') || p.includes('cash');
}

function isBankDirectDebitPayment(paymentName) {
  const p = String(paymentName || '').toLowerCase();
  return p.includes('口座振替') || p.includes('振替') || p.includes('引落') || p.includes('デビット') || p.includes('固定費');
}

// 1) 集計対象月を返すヘルパー（budgetMonth が設定されていればそれを優先、なければ date の YYYY-MM）
function getReceiptBudgetMonth(rec) {
  if (rec && typeof rec.budgetMonth === 'string' && /^\d{4}-\d{2}$/.test(rec.budgetMonth)) {
    return rec.budgetMonth;
  }
  return String(rec?.date || '').slice(0, 7);
}

// 2) sanitizeAppState の receipts ループ内を拡張（budgetMonth を保持）
      const budgetMonth = (typeof rec.budgetMonth === 'string' && /^\d{4}-\d{2}$/.test(rec.budgetMonth))
        ? rec.budgetMonth
        : date.slice(0, 7);

      receipts.push({
        id: sanitizeText(rec.id, 60, uid('rec')),
        date,
        budgetMonth,
        store,
        payment,
        memo: sanitizeText(rec.memo, MAX_MEMO_LEN, ''),
        items
      });

// 3) getMonthlyReceipts() を「集計対象月 (budgetMonth)」ベースに変更
function getMonthlyReceipts() {
  return appState.receipts
    .filter((r) => getReceiptBudgetMonth(r) === currentMonth)
    .sort((a, b) => b.date.localeCompare(a.date));
}

// 4) postFixedCostsForSelectedMonth() で「実際の引落日 (date)」と「集計対象月 (budgetMonth)」を分離して記帳
function postFixedCostsForSelectedMonth() {
  let addedCount = 0;
  for (const f of extraFinanceState.fixedCosts) {
    const resolved = resolveBankDebitDate(currentMonth, f.day);
    const date = resolved.actualDate;          // 通帳から実際にお金が動く日（翌営業日調整済）
    const budgetMonth = currentMonth;          // いつの予算・生活費としてカウントするか
    const memoNote = resolved.isShifted
      ? `固定費一括記帳 (対象月:${budgetMonth} / 本来日:${resolved.scheduledDate}→翌営業日引落)`
      : `固定費一括記帳 (対象月:${budgetMonth})`;
    const already = appState.receipts.some(
      (r) => getReceiptBudgetMonth(r) === budgetMonth && r.store === f.name && String(r.memo || '').startsWith('固定費一括記帳')
    );
    if (already) continue;
    appState.receipts.unshift({
      id: uid('rec'),
      date,
      budgetMonth,
      store: f.name,
      payment: f.payment || '口座振替',
      memo: memoNote,
      items: [{ id: uid('itm'), name: f.name, price: Number(f.amount), majorId: f.majorId, mediumId: f.mediumId, minorId: f.minorId }]
    });
    addedCount++;
  }
  if (addedCount > 0) {
    saveAppState();
    refreshDashboard();
    showToast(`${currentMonth} 分の固定費 ${addedCount}件を記帳しました（引落日と集計対象月を分離）`);
  } else {
    showToast(`${currentMonth} 分の固定費はすでに記帳済みです`, 'info');
  }
}

function isLeapYear(year) {
  return (year % 4 === 0 && year % 100 !== 0) || (year % 400 === 0);
}

function getDaysInMonth(year, month1to12) {
  if (month1to12 === 2) return isLeapYear(year) ? 29 : 28;
  if ([4, 6, 9, 11].includes(month1to12)) return 30;
  return 31;
}

function getNthWeekdayOfMonth(year, month1to12, weekday0to6, nth) {
  const firstDow = new Date(year, month1to12 - 1, 1).getDay();
  const offset = (weekday0to6 - firstDow + 7) % 7;
  return 1 + offset + (nth - 1) * 7;
}

function getVernalEquinoxDay(year) {
  // 春分の日（1980〜2099年対応）
  return Math.floor(20.8431 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4));
}

function getAutumnalEquinoxDay(year) {
  // 秋分の日（1980〜2099年対応）
  return Math.floor(23.2488 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4));
}

const japaneseBankHolidayCache = new Map();

function getJapaneseBankHolidaySet(year) {
  if (japaneseBankHolidayCache.has(year)) return japaneseBankHolidayCache.get(year);

  const fmt = (y, m, d) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  const nationalHolidays = new Set();

  // 固定祝日
  nationalHolidays.add(fmt(year, 1, 1));   // 元日
  nationalHolidays.add(fmt(year, 2, 11));  // 建国記念の日
  nationalHolidays.add(fmt(year, 2, 23));  // 天皇誕生日
  nationalHolidays.add(fmt(year, 4, 29));  // 昭和の日
  nationalHolidays.add(fmt(year, 5, 3));   // 憲法記念日
  nationalHolidays.add(fmt(year, 5, 4));   // みどりの日
  nationalHolidays.add(fmt(year, 5, 5));   // こどもの日
  nationalHolidays.add(fmt(year, 8, 11));  // 山の日
  nationalHolidays.add(fmt(year, 11, 3));  // 文化の日
  nationalHolidays.add(fmt(year, 11, 23)); // 勤労感謝の日

  // ハッピーマンデー
  nationalHolidays.add(fmt(year, 1, getNthWeekdayOfMonth(year, 1, 1, 2)));   // 成人の日 (1月第2月曜)
  nationalHolidays.add(fmt(year, 7, getNthWeekdayOfMonth(year, 7, 1, 3)));   // 海の日 (7月第3月曜)
  nationalHolidays.add(fmt(year, 9, getNthWeekdayOfMonth(year, 9, 1, 3)));   // 敬老の日 (9月第3月曜)
  nationalHolidays.add(fmt(year, 10, getNthWeekdayOfMonth(year, 10, 1, 2))); // スポーツの日 (10月第2月曜)

  // 春分の日・秋分の日
  nationalHolidays.add(fmt(year, 3, getVernalEquinoxDay(year)));
  nationalHolidays.add(fmt(year, 9, getAutumnalEquinoxDay(year)));

  // 国民の休日（祝日に挟まれた平日）
  const baseSorted = Array.from(nationalHolidays).sort();
  for (const ds of baseSorted) {
    const [yy, mm, dd] = ds.split('-').map(Number);
    const next1 = new Date(yy, mm - 1, dd + 1);
    const next2 = new Date(yy, mm - 1, dd + 2);
    const s1 = fmt(next1.getFullYear(), next1.getMonth() + 1, next1.getDate());
    const s2 = fmt(next2.getFullYear(), next2.getMonth() + 1, next2.getDate());
    if (!nationalHolidays.has(s1) && nationalHolidays.has(s2) && next1.getDay() !== 0) {
      nationalHolidays.add(s1);
    }
  }

  // 振替休日（祝日が日曜日にあたる場合、その日後において最も近い国民の祝日でない日）
  const bankHolidays = new Set(nationalHolidays);
  for (const ds of Array.from(nationalHolidays).sort()) {
    const [yy, mm, dd] = ds.split('-').map(Number);
    const dt = new Date(yy, mm - 1, dd);
    if (dt.getDay() === 0) {
      let sub = new Date(yy, mm - 1, dd + 1);
      while (bankHolidays.has(fmt(sub.getFullYear(), sub.getMonth() + 1, sub.getDate()))) {
        sub.setDate(sub.getDate() + 1);
      }
      bankHolidays.add(fmt(sub.getFullYear(), sub.getMonth() + 1, sub.getDate()));
    }
  }

  // 銀行法施行令に基づく年末年始休業日（12月31日、1月1日〜1月3日）
  bankHolidays.add(fmt(year, 1, 2));
  bankHolidays.add(fmt(year, 1, 3));
  bankHolidays.add(fmt(year, 12, 31));

  japaneseBankHolidayCache.set(year, bankHolidays);
  return bankHolidays;
}

function isJapaneseBankHoliday(dateObj) {
  const dow = dateObj.getDay();
  if (dow === 0 || dow === 6) return true; // 土日
  const y = dateObj.getFullYear();
  const ds = `${y}-${String(dateObj.getMonth() + 1).padStart(2, '0')}-${String(dateObj.getDate()).padStart(2, '0')}`;
  return getJapaneseBankHolidaySet(y).has(ds);
}

/**
 * 指定日(YYYY-MM-DD)が銀行休業日の場合、翌営業日(YYYY-MM-DD)へ繰り越す
 */
function adjustToNextBankBusinessDay(dateStr) {
  const m = String(dateStr || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return dateStr;
  const dt = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  let guard = 0;
  while (isJapaneseBankHoliday(dt) && guard < 15) {
    dt.setDate(dt.getDate() + 1);
    guard++;
  }
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
}

/**
 * 指定年月(YYYY-MM)と指定日(1〜30, または31/99=月末)から
 * うるう年・月末および銀行休業日（翌営業日繰越）を考慮した実際の引落日を算出する
 */
function resolveBankDebitDate(yearMonthStr, configuredDay) {
  const [y, m] = yearMonthStr.split('-').map(Number);
  const lastDay = getDaysInMonth(y, m);
  const rawDay = Number(configuredDay) || 27;
  // 31または99以上は「月末指定」として扱う（平年2月は28日、うるう年2月は29日、小の月は30日）
  const targetDay = (rawDay >= 31) ? lastDay : Math.min(rawDay, lastDay);
  const scheduledDate = `${y}-${String(m).padStart(2, '0')}-${String(targetDay).padStart(2, '0')}`;
  const actualDate = adjustToNextBankBusinessDay(scheduledDate);
  return {
    scheduledDate,
    actualDate,
    isShifted: scheduledDate !== actualDate,
    isEndOfMonth: rawDay >= 31
  };
}

function calcCardDebitMonth(purchaseDateStr, closingDay = 15) {
  const [y, m, d] = purchaseDateStr.split('-').map(Number);
  const lastDayOfPurchaseMonth = getDaysInMonth(y, m);
  const effectiveClosing = (Number(closingDay) >= 31) ? lastDayOfPurchaseMonth : Math.min(Number(closingDay) || 15, lastDayOfPurchaseMonth);
  const addMonths = d <= effectiveClosing ? 1 : 2;
  const dt = new Date(y, m - 1 + addMonths, 1);
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}`;
}

/**
 * 支払方法（カード名）ごとの締日・引落日・翌月引当設定を取得する
 */
function getCardRuleForPayment(paymentName) {
  const rules = extraFinanceState.bank.cardRules || {};
  const specific = rules[paymentName];
  if (specific && typeof specific === 'object') {
    return {
      closingDay: Math.min(31, Math.max(1, Number(specific.closingDay) || 2)),
      debitDay: Math.min(31, Math.max(1, Number(specific.debitDay) || 2)),
      reserveNextMonth: specific.reserveNextMonth !== false
    };
  }
  return {
    closingDay: Math.min(31, Math.max(1, Number(extraFinanceState.bank.cardClosingDay) || 2)),
    debitDay: Math.min(31, Math.max(1, Number(extraFinanceState.bank.cardDebitDay) || 2)),
    reserveNextMonth: extraFinanceState.bank.cardReserveNextMonth !== false
  };
}

/**
 * クレジットカード利用日から、締日・引落日（月末/うるう年対応）・銀行休業日（翌営業日繰越）を考慮した
 * 実際の口座引落日(YYYY-MM-DD)と引落年月(YYYY-MM)を返す
 */
function calcCardActualDebitInfo(purchaseDateStr, closingDay = 15, debitDay = 10) {
  const baseDebitMonth = calcCardDebitMonth(purchaseDateStr, closingDay);
  const resolved = resolveBankDebitDate(baseDebitMonth, debitDay);
  return {
    baseDebitMonth,
    scheduledDate: resolved.scheduledDate,
    actualDate: resolved.actualDate,
    actualMonth: resolved.actualDate.slice(0, 7),
    isShifted: resolved.isShifted
  };
}

function getNextYearMonthStr(yearMonthStr) {
  const [y, m] = yearMonthStr.split('-').map(Number);
  const dt = new Date(y, m, 1);
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}`;
}

function updateBankAndBudgetUI() {
  const baseBal = Number(extraFinanceState.bank.baseBalance) || 0;
  const baseDate = extraFinanceState.bank.baseDate || '2000-01-01';
  const nextMonth = getNextYearMonthStr(currentMonth);

  const monthlyIncomes = extraFinanceState.incomes.filter((inc) => String(inc.date || '').startsWith(currentMonth));
  const monthIncomeSum = monthlyIncomes.reduce((acc, i) => acc + (Number(i.amount) || 0), 0);

  let nonCardOutThisMonth = 0;
  let cardDebitReservedForThisMonth = 0;

  // ATM利用履歴をメイン口座予測残高に反映（引き出しは支出集計と二重計上せず残高のみ増減）
  let atmNetThisMonth = 0;
  for (const atm of extraFinanceState.atmHistory || []) {
    if (!atm.date || !String(atm.date).startsWith(currentMonth)) continue;
    const amt = Number(atm.amount) || 0;
    const fee = Number(atm.fee) || 0;
    if (atm.type === 'deposit') {
      atmNetThisMonth += amt - fee;
    } else {
      atmNetThisMonth -= amt + fee;
    }
  }

  for (const rec of appState.receipts) {
    const recSum = (rec.items || []).reduce((a, i) => a + (Number(i.price) || 0), 0);
    if (isCreditCardPayment(rec.payment)) {
      const rule = getCardRuleForPayment(rec.payment);
      const debitInfo = calcCardActualDebitInfo(rec.date, rule.closingDay, rule.debitDay);
      // 翌月引当（例：11/3〜12/2利用→翌年1/2引落を12月残高から差し引く）が有効なら翌月引落分を当月引当額に含める
      const targetDebitMonth = rule.reserveNextMonth ? nextMonth : currentMonth;
      if (debitInfo.baseDebitMonth === targetDebitMonth) {
        cardDebitReservedForThisMonth += recSum;
      }
    } else if (isBankDirectDebitPayment(rec.payment)) {
      // 口座振替・固定費・デビットカード等（口座から直接引き落とされるもの）は当月分をすべて計上
      if (String(rec.date || '').startsWith(currentMonth)) {
        nonCardOutThisMonth += recSum;
      }
    } else {
      // 現金・PayPay・交通系IC等（口座から直接引落とされない支払い）は除外
      continue;
    }
  }

  // 計算式: (基準残高 + 当月収入 + 当月ATM純増減) - (当月口座振替・固定費等 + 当月引当のクレカ引落額)
  const projected = baseBal + monthIncomeSum + atmNetThisMonth - (nonCardOutThisMonth + cardDebitReservedForThisMonth);
  const projEl = document.getElementById('bank-projected-balance');
  if (projEl) {
    projEl.textContent = projected < 0 ? `-¥${Math.abs(projected).toLocaleString()}` : `¥${projected.toLocaleString()}`;
    projEl.classList.toggle('text-rose-400', projected < 0);
    projEl.classList.toggle('text-emerald-400', projected >= 0);
  }
  const baseEl = document.getElementById('bank-base-display');
  if (baseEl) baseEl.textContent = `¥${baseBal.toLocaleString()}`;
  const incEl = document.getElementById('bank-income-display');
  if (incEl) incEl.textContent = `+¥${monthIncomeSum.toLocaleString()}`;
  const cardEl = document.getElementById('bank-card-debit-display');
  if (cardEl) {
    const defaultDebitDay = Number(extraFinanceState.bank.cardDebitDay) || 2;
    const debitSample = resolveBankDebitDate(nextMonth, defaultDebitDay);
    const shiftNote = debitSample.isShifted ? ` (${debitSample.actualDate.slice(5)}引落)` : ` (${nextMonth.slice(5)}/${defaultDebitDay}引落)`;
    cardEl.textContent = `-¥${cardDebitReservedForThisMonth.toLocaleString()}${shiftNote}`;
  }

  renderBudgetProgressBars();
}

function renderBudgetProgressBars() {
  const container = document.getElementById('budget-progress-list');
  if (!container) return;
  const monthlyReceipts = getMonthlyReceipts();
  const spentByMajor = {};
  for (const rec of monthlyReceipts) {
    for (const itm of rec.items || []) {
      spentByMajor[itm.majorId] = (spentByMajor[itm.majorId] || 0) + (Number(itm.price) || 0);
    }
  }

  const rows = appState.categories.map((cat) => {
    const budget = Number(extraFinanceState.budgets[cat.id]) || 0;
    const spent = spentByMajor[cat.id] || 0;
    if (budget <= 0 && spent <= 0) return '';
    const pct = budget > 0 ? Math.round((spent / budget) * 100) : (spent > 0 ? 100 : 0);
    const barColor = pct > 100 ? 'bg-rose-500' : pct >= 80 ? 'bg-amber-500' : 'bg-emerald-500';
    const diff = budget - spent;
    return `
      <div class="p-3 rounded-xl border border-slate-100 bg-slate-50/70">
        <div class="flex items-center justify-between text-xs mb-1.5">
          <span class="font-bold text-slate-700">${escapeHtml(cat.name)}</span>
          <span class="font-bold ${diff < 0 ? 'text-rose-600' : 'text-slate-700'}">
            ¥${spent.toLocaleString()} / ¥${budget.toLocaleString()} (${pct}%)
          </span>
        </div>
        <div class="w-full bg-slate-200 rounded-full h-2 overflow-hidden">
          <div class="${barColor} h-2 rounded-full transition-all" style="width: ${Math.min(100, Math.max(0, pct))}%"></div>
        </div>
      </div>`;
  }).filter(Boolean);

  container.innerHTML = rows.length > 0
    ? rows.join('')
    : `<div class="col-span-2 text-xs text-slate-400 text-center py-3">「月間予算を設定」から大分類ごとの予算を設定できます</div>`;
}

function injectExtendedModals() {
  if (document.getElementById('ext-modals-root')) return;
  const root = document.createElement('div');
  root.id = 'ext-modals-root';
  root.innerHTML = `
    <!-- 口座残高・引落日設定モーダル -->
    <div id="bank-settings-modal" class="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
      <div class="bg-white rounded-2xl shadow-xl max-w-md w-full p-5 sm:p-6 border border-slate-200 space-y-4">
        <div class="flex items-center justify-between border-b border-slate-100 pb-3">
          <h3 class="text-sm sm:text-base font-bold text-slate-800"><i class="fa-solid fa-building-columns text-brand-600 mr-2"></i>メイン口座・引落日設定</h3>
          <button type="button" onclick="closeExtModal('bank-settings-modal')" class="text-slate-400 hover:text-slate-600"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">基準時点の口座残高 (円)</label>
          <input type="number" id="ext-bank-balance" class="w-full px-3.5 py-2 text-sm border border-slate-300 rounded-xl">
        </div>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">基準日（この日以降の入出金を自動計算）</label>
          <input type="date" id="ext-bank-date" class="w-full px-3.5 py-2 text-sm border border-slate-300 rounded-xl">
        </div>
        <div class="grid grid-cols-2 gap-3">
          <div>
            <label class="block text-xs font-bold text-slate-700 mb-1">既定クレカ締日 (31=末日)</label>
            <input type="number" id="ext-card-closing" min="1" max="31" class="w-full px-3.5 py-2 text-sm border border-slate-300 rounded-xl">
          </div>
          <div>
            <label class="block text-xs font-bold text-slate-700 mb-1">既定クレカ引落日 (31=末日)</label>
            <input type="number" id="ext-card-debit" min="1" max="31" class="w-full px-3.5 py-2 text-sm border border-slate-300 rounded-xl">
          </div>
        </div>
        <label class="inline-flex items-center gap-2 text-xs font-bold text-slate-700">
          <input type="checkbox" id="ext-card-reserve-next" class="rounded text-brand-600">
          <span>翌月引落し分を当月の口座残高からあらかじめ差し引く</span>
        </label>
        <div id="ext-card-rules-section" class="pt-2 border-t border-slate-100 space-y-2">
          <div class="text-xs font-bold text-slate-700">クレジットカード別の個別設定（複数社対応）</div>
          <div id="ext-card-rules-container" class="space-y-2 max-h-40 overflow-y-auto pr-1"></div>
        </div>
        <p class="text-[11px] text-slate-500 leading-relaxed">
          ※「31」を指定すると毎月の末日（うるう年の2月29日含む）として計算され、土日・祝日・年末年始に当たる場合は自動的に翌営業日へ繰り越されます。
        </p>
        <button type="button" onclick="saveBankSettings()" class="w-full py-2.5 bg-brand-600 hover:bg-brand-700 text-white text-sm font-bold rounded-xl">設定を保存する</button>
      </div>
    </div>

    <!-- 月間予算設定モーダル -->
    <div id="budget-settings-modal" class="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
      <div class="bg-white rounded-2xl shadow-xl max-w-md w-full p-5 sm:p-6 border border-slate-200 space-y-4">
        <div class="flex items-center justify-between border-b border-slate-100 pb-3">
          <h3 class="text-sm sm:text-base font-bold text-slate-800"><i class="fa-solid fa-bullseye text-rose-500 mr-2"></i>大分類別 月間予算設定</h3>
          <button type="button" onclick="closeExtModal('budget-settings-modal')" class="text-slate-400 hover:text-slate-600"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div id="budget-inputs-container" class="space-y-2.5 max-h-80 overflow-y-auto"></div>
        <button type="button" onclick="saveBudgetSettings()" class="w-full py-2.5 bg-brand-600 hover:bg-brand-700 text-white text-sm font-bold rounded-xl">月間予算を保存する</button>
      </div>
    </div>

    <!-- 収入・固定費・クレカ一括AI取込モーダル -->
    <div id="finance-manager-modal" class="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
      <div class="bg-white rounded-2xl shadow-2xl max-w-xl w-full max-h-[88vh] flex flex-col overflow-hidden border border-slate-200">
        <div class="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between">
          <h3 class="text-xs sm:text-sm font-bold">収入・固定費・クレカ・ATM管理</h3>
          <button type="button" onclick="closeExtModal('finance-manager-modal')" class="text-slate-300 hover:text-white"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div class="grid grid-cols-4 bg-slate-100 p-1.5 gap-1 border-b border-slate-200">
          <button type="button" id="fin-tab-income" onclick="switchFinTab('income')" class="py-2 rounded-xl text-[11px] sm:text-xs font-bold bg-brand-600 text-white">収入</button>
          <button type="button" id="fin-tab-fixed" onclick="switchFinTab('fixed')" class="py-2 rounded-xl text-[11px] sm:text-xs font-bold text-slate-600">固定費</button>
          <button type="button" id="fin-tab-atm" onclick="switchFinTab('atm')" class="py-2 rounded-xl text-[11px] sm:text-xs font-bold text-slate-600">ATM履歴</button>
          <button type="button" id="fin-tab-card" onclick="switchFinTab('card')" class="py-2 rounded-xl text-[11px] sm:text-xs font-bold text-slate-600">クレカAI</button>
        </div>
        <div class="p-5 overflow-y-auto space-y-4 text-sm">
          <!-- 収入管理 -->
          <div id="fin-pane-income" class="space-y-3">
            <div class="flex items-center justify-between">
              <div id="inc-form-title" class="text-xs font-bold text-slate-700">収入の新規登録</div>
              <button type="button" id="inc-cancel-edit-btn" onclick="cancelEditIncomeEntry()" class="hidden text-[10px] font-bold text-slate-500 underline">編集をキャンセル</button>
            </div>
            <input type="hidden" id="inc-editing-id" value="">
            <div class="grid grid-cols-2 gap-2.5">
              <input type="date" id="inc-date" class="px-3 py-2 text-xs border border-slate-300 rounded-xl">
              <select id="inc-type" class="px-3 py-2 text-xs border border-slate-300 rounded-xl bg-white">
                <option value="給料">給料</option>
                <option value="ボーナス">ボーナス</option>
                <option value="年金">年金</option>
                <option value="副収入・その他">副収入・その他</option>
              </select>
            </div>
            <div class="flex gap-2">
              <input type="number" id="inc-amount" placeholder="入金額 (円)" class="flex-1 px-3 py-2 text-xs border border-slate-300 rounded-xl">
              <button type="button" id="inc-submit-btn" onclick="addIncomeEntry()" class="px-5 py-2 bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold rounded-xl">収入を登録</button>
            </div>
            <div id="income-list-container" class="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden text-xs"></div>
          </div>

          <!-- 固定費マスタ＆選択月一括記帳 -->
          <div id="fin-pane-fixed" class="hidden space-y-3 text-xs">
            <button type="button" onclick="postFixedCostsForSelectedMonth()" class="w-full py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white font-bold rounded-xl shadow-xs">
              <i class="fa-solid fa-wand-magic-sparkles mr-1.5"></i>選択月 (<span id="fixed-target-month-label"></span>) に固定費を一括記帳する
            </button>
            <div class="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2">
              <div class="flex items-center justify-between">
                <div id="fix-form-title" class="font-bold text-slate-700">固定費マスタ新規追加</div>
                <button type="button" id="fix-cancel-edit-btn" onclick="cancelEditFixedCostMaster()" class="hidden text-[10px] font-bold text-slate-500 underline">編集をキャンセル</button>
              </div>
              <input type="hidden" id="fix-editing-id" value="">
              <div class="grid grid-cols-3 gap-2">
                <input type="text" id="fix-name" placeholder="項目名（生命保険料・税金等）" class="col-span-2 px-3 py-2 border border-slate-300 rounded-lg bg-white">
                <input type="number" id="fix-amount" placeholder="金額" class="px-3 py-2 border border-slate-300 rounded-lg bg-white">
              </div>
              <div class="grid grid-cols-3 gap-2">
                <select id="fix-day" class="px-2.5 py-2 border border-slate-300 rounded-lg bg-white">
                  <option value="1">1日</option>
                  <option value="5">5日</option>
                  <option value="10">10日</option>
                  <option value="15">15日</option>
                  <option value="20">20日</option>
                  <option value="25" selected>25日</option>
                  <option value="26">26日</option>
                  <option value="27">27日</option>
                  <option value="28">28日</option>
                  <option value="31">末日 (月末/うるう年対応)</option>
                </select>
                <select id="fix-major" class="col-span-2 px-3 py-2 border border-slate-300 rounded-lg bg-white"></select>
              </div>
              <p class="text-[10px] text-slate-500">※引落日が土日・祝日・年末年始に当たる場合は翌営業日へ自動調整されます。</p>
              <button type="button" id="fix-submit-btn" onclick="addFixedCostMaster()" class="w-full py-2 bg-slate-800 hover:bg-slate-900 text-white font-bold rounded-lg">固定費マスタに追加</button>
            </div>
            <div id="fixed-cost-list-container" class="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden"></div>
          </div>

          <!-- ATM利用履歴（引き出し・預け入れ・振込・手数料） -->
          <div id="fin-pane-atm" class="hidden space-y-3 text-xs">
            <div class="bg-slate-50 p-3 rounded-xl border border-slate-200 space-y-2.5">
              <div class="flex items-center justify-between">
                <div id="atm-form-title" class="font-bold text-slate-700"><i class="fa-solid fa-building-columns text-brand-600 mr-1.5"></i>ATM利用履歴を登録</div>
                <button type="button" id="atm-cancel-edit-btn" onclick="cancelEditAtmEntry()" class="hidden text-[10px] font-bold text-slate-500 underline">編集をキャンセル</button>
              </div>
              <input type="hidden" id="atm-editing-id" value="">
              <div class="grid grid-cols-2 gap-2">
                <input type="date" id="atm-date" class="px-3 py-2 border border-slate-300 rounded-lg bg-white">
                <select id="atm-type" class="px-2.5 py-2 border border-slate-300 rounded-lg bg-white">
                  <option value="withdraw">引き出し（出金）</option>
                  <option value="deposit">預け入れ（入金）</option>
                  <option value="transfer">振込</option>
                </select>
              </div>
              <input type="text" id="atm-bank" placeholder="銀行・ATM名（例：セブン銀行ATM、ゆうちょ）" class="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white">
              <div class="grid grid-cols-2 gap-2">
                <input type="number" id="atm-amount" placeholder="取引金額 (円)" min="0" class="px-3 py-2 border border-slate-300 rounded-lg bg-white">
                <input type="number" id="atm-fee" placeholder="ATM手数料 (円・任意)" min="0" class="px-3 py-2 border border-slate-300 rounded-lg bg-white">
              </div>
              <input type="text" id="atm-memo" placeholder="メモ（任意）" class="w-full px-3 py-2 border border-slate-300 rounded-lg bg-white">
              <p class="text-[10px] text-slate-500">※口座予測残高には自動反映されますが、「引き出し」は支出集計グラフには含まれないため二重計上を防ぎます。</p>
              <button type="button" id="atm-submit-btn" onclick="addAtmEntry()" class="w-full py-2 bg-brand-600 hover:bg-brand-700 text-white font-bold rounded-lg">ATM履歴を登録</button>
            </div>
            <div id="atm-list-container" class="divide-y divide-slate-100 border border-slate-200 rounded-xl overflow-hidden"></div>
          </div>

          <!-- クレジットカード明細 一括AI取込 -->
          <div id="fin-pane-card" class="hidden space-y-3 text-xs">
            <p class="text-slate-600 leading-relaxed">
              クレジットカード利用明細の画像・スクリーンショットを選択すると、複数日・複数店舗の利用履歴と<strong>翌月引落予定日</strong>を自動計算して一括登録します。
            </p>
            <input type="file" id="card-statement-input" accept="image/*" class="w-full border border-slate-300 rounded-xl p-2.5 bg-slate-50">
            <button type="button" id="run-card-ai-btn" onclick="importCreditCardStatementWithAI()" class="w-full py-2.5 bg-brand-600 hover:bg-brand-700 text-white font-bold rounded-xl">
              <i class="fa-solid fa-credit-card mr-1.5"></i>クレカ明細をAI一括解析＆登録
            </button>
            <div id="card-ai-status" class="hidden p-3 rounded-xl bg-blue-50 text-blue-800"></div>
          </div>
        </div>
      </div>
    </div>

    <!-- Googleスプレッドシート(GAS) クラウド同期モーダル -->
    <div id="cloud-sync-modal" class="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
      <div class="bg-white rounded-2xl shadow-xl max-w-md w-full p-5 sm:p-6 border border-slate-200 space-y-4">
        <div class="flex items-center justify-between border-b border-slate-100 pb-3">
          <h3 class="text-sm sm:text-base font-bold text-slate-800"><i class="fa-solid fa-cloud-arrow-up text-indigo-600 mr-2"></i>スマホ⇔PC 自動同期設定 (GAS)</h3>
          <button type="button" onclick="closeExtModal('cloud-sync-modal')" class="text-slate-400 hover:text-slate-600"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <p class="text-xs text-slate-600 leading-relaxed">
          Google Apps Script (<code>kakeibo_sync_gas.gs</code>) をデプロイしたウェブアプリURLを設定すると、スマホ版とPC版の間でデータが完全自動同期されます。
        </p>
        <div>
          <label class="block text-xs font-bold text-slate-700 mb-1">GAS ウェブアプリ URL</label>
          <input type="url" id="gas-sync-url-input" placeholder="https://script.google.com/macros/s/.../exec" class="w-full px-3.5 py-2 text-xs border border-slate-300 rounded-xl font-mono">
        </div>
        <label class="inline-flex items-center gap-2 text-xs font-medium text-slate-700">
          <input type="checkbox" id="gas-auto-sync-check" checked class="rounded text-brand-600">
          <span>保存・変更時に自動でクラウド同期する</span>
        </label>
        <div class="grid grid-cols-2 gap-2.5 pt-1">
          <button type="button" onclick="pullFromCloudSync()" class="py-2.5 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-xs rounded-xl">クラウドから取得</button>
          <button type="button" onclick="pushToCloudSyncManual()" class="py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-xs rounded-xl">今すぐ送信・保存</button>
        </div>
      </div>
    </div>
  `;
  document.body.appendChild(root);
}

function closeExtModal(id) {
  const el = document.getElementById(id);
  if (el) {
    el.classList.add('hidden');
    el.classList.remove('flex');
  }
}

function openBankSettingsModal() {
  const m = document.getElementById('bank-settings-modal');
  document.getElementById('ext-bank-balance').value = extraFinanceState.bank.baseBalance;
  document.getElementById('ext-bank-date').value = extraFinanceState.bank.baseDate;
  document.getElementById('ext-card-closing').value = extraFinanceState.bank.cardClosingDay;
  document.getElementById('ext-card-debit').value = extraFinanceState.bank.cardDebitDay;
  const reserveChk = document.getElementById('ext-card-reserve-next');
  if (reserveChk) reserveChk.checked = extraFinanceState.bank.cardReserveNextMonth !== false;

  const rulesContainer = document.getElementById('ext-card-rules-container');
  if (rulesContainer) {
    const cardPayments = appState.payments.filter((p) => isCreditCardPayment(p));
    if (cardPayments.length === 0) {
      rulesContainer.innerHTML = `<div class="text-[11px] text-slate-400">支払方法マスタにクレジットカードが登録されていません</div>`;
    } else {
      rulesContainer.innerHTML = cardPayments.map((pay) => {
        const rule = getCardRuleForPayment(pay);
        return `
          <div class="p-2.5 rounded-xl bg-slate-50 border border-slate-200 space-y-1.5 text-[11px]" data-card-rule-pay="${escapeAttr(pay)}">
            <div class="font-bold text-slate-800">${escapeHtml(pay)}</div>
            <div class="grid grid-cols-3 gap-1.5 items-center">
              <label class="flex items-center gap-1">締日 <input type="number" data-field="closingDay" min="1" max="31" value="${rule.closingDay}" class="w-12 px-1.5 py-1 border border-slate-300 rounded bg-white text-right"></label>
              <label class="flex items-center gap-1">引落 <input type="number" data-field="debitDay" min="1" max="31" value="${rule.debitDay}" class="w-12 px-1.5 py-1 border border-slate-300 rounded bg-white text-right"></label>
              <label class="flex items-center gap-1 cursor-pointer"><input type="checkbox" data-field="reserveNextMonth" ${rule.reserveNextMonth ? 'checked' : ''} class="rounded text-brand-600">翌月引当</label>
            </div>
          </div>`;
      }).join('');
    }
  }

  m.classList.remove('hidden');
  m.classList.add('flex');
}

function saveBankSettings() {
  extraFinanceState.bank.baseBalance = Number(document.getElementById('ext-bank-balance').value) || 0;
  extraFinanceState.bank.baseDate = sanitizeDate(document.getElementById('ext-bank-date').value, getTodayDateStr());
  extraFinanceState.bank.cardClosingDay = Math.min(31, Math.max(1, Number(document.getElementById('ext-card-closing').value) || 2));
  extraFinanceState.bank.cardDebitDay = Math.min(31, Math.max(1, Number(document.getElementById('ext-card-debit').value) || 2));
  const reserveChk = document.getElementById('ext-card-reserve-next');
  extraFinanceState.bank.cardReserveNextMonth = reserveChk ? reserveChk.checked : true;

  const newRules = {};
  document.querySelectorAll('[data-card-rule-pay]').forEach((row) => {
    const pay = row.dataset.cardRulePay;
    const closingDay = Math.min(31, Math.max(1, Number(row.querySelector('[data-field="closingDay"]')?.value) || 2));
    const debitDay = Math.min(31, Math.max(1, Number(row.querySelector('[data-field="debitDay"]')?.value) || 2));
    const reserveNextMonth = Boolean(row.querySelector('[data-field="reserveNextMonth"]')?.checked);
    newRules[pay] = { closingDay, debitDay, reserveNextMonth };
  });
  extraFinanceState.bank.cardRules = newRules;

  saveExtraFinanceState();
  updateBankAndBudgetUI();
  closeExtModal('bank-settings-modal');
  showToast('口座・引落日・カード別ルールを保存しました');
}

function saveBankSettings() {
  extraFinanceState.bank.baseBalance = Number(document.getElementById('ext-bank-balance').value) || 0;
  extraFinanceState.bank.baseDate = sanitizeDate(document.getElementById('ext-bank-date').value, getTodayDateStr());
  extraFinanceState.bank.cardClosingDay = Math.min(31, Math.max(1, Number(document.getElementById('ext-card-closing').value) || 15));
  extraFinanceState.bank.cardDebitDay = Math.min(31, Math.max(1, Number(document.getElementById('ext-card-debit').value) || 10));
  saveExtraFinanceState();
  updateBankAndBudgetUI();
  closeExtModal('bank-settings-modal');
  showToast('口座・引落日設定を保存しました');
}

function openBudgetModal() {
  const m = document.getElementById('budget-settings-modal');
  const box = document.getElementById('budget-inputs-container');
  box.innerHTML = appState.categories.map((c) => `
    <div class="flex items-center justify-between gap-2">
      <span class="text-xs font-bold text-slate-700 truncate">${escapeHtml(c.name)}</span>
      <input type="number" data-budget-cat="${escapeAttr(c.id)}" value="${Number(extraFinanceState.budgets[c.id]) || 0}" class="w-32 px-3 py-1.5 text-xs text-right border border-slate-300 rounded-lg">
    </div>`).join('');
  m.classList.remove('hidden');
  m.classList.add('flex');
}

function saveBudgetSettings() {
  document.querySelectorAll('[data-budget-cat]').forEach((inp) => {
    extraFinanceState.budgets[inp.dataset.budgetCat] = Math.max(0, Number(inp.value) || 0);
  });
  saveExtraFinanceState();
  updateBankAndBudgetUI();
  closeExtModal('budget-settings-modal');
  showToast('月間予算を保存しました');
}

function openFinanceManagerModal(tab = 'income') {
  const m = document.getElementById('finance-manager-modal');
  document.getElementById('inc-date').value = getTodayDateStr();
  const atmDateEl = document.getElementById('atm-date');
  if (atmDateEl) atmDateEl.value = getTodayDateStr();
  document.getElementById('fixed-target-month-label').textContent = currentMonth;
  const fixMaj = document.getElementById('fix-major');
  fixMaj.innerHTML = appState.categories.map((c) => `<option value="${escapeAttr(c.id)}">${escapeHtml(c.name)}</option>`).join('');
  renderIncomeList();
  renderFixedCostList();
  renderAtmList();
  switchFinTab(tab);
  m.classList.remove('hidden');
  m.classList.add('flex');
}

function switchFinTab(tab) {
  ['income', 'fixed', 'atm', 'card'].forEach((t) => {
    const pane = document.getElementById(`fin-pane-${t}`);
    const btn = document.getElementById(`fin-tab-${t}`);
    if (pane) pane.classList.toggle('hidden', t !== tab);
    if (btn) {
      btn.className = t === tab
        ? 'py-2 rounded-xl text-[11px] sm:text-xs font-bold bg-brand-600 text-white'
        : 'py-2 rounded-xl text-[11px] sm:text-xs font-bold text-slate-600';
    }
  });
}

function addAtmEntry() {
  const editingId = (document.getElementById('atm-editing-id')?.value || '').trim();
  const date = sanitizeDate(document.getElementById('atm-date')?.value, getTodayDateStr());
  const type = document.getElementById('atm-type')?.value || 'withdraw';
  const bank = sanitizeText(document.getElementById('atm-bank')?.value, 60, 'ATM');
  const amount = Math.max(0, Math.round(Number(document.getElementById('atm-amount')?.value) || 0));
  const fee = Math.max(0, Math.round(Number(document.getElementById('atm-fee')?.value) || 0));
  const memo = sanitizeText(document.getElementById('atm-memo')?.value, 120, '');

  if (amount <= 0 && fee <= 0) {
    showToast('取引金額または手数料を入力してください', 'error');
    return;
  }

  if (!Array.isArray(extraFinanceState.atmHistory)) {
    extraFinanceState.atmHistory = [];
  }

  if (editingId) {
    const target = extraFinanceState.atmHistory.find((a) => a.id === editingId);
    if (target) {
      target.date = date;
      target.type = type;
      target.bank = bank;
      target.amount = amount;
      target.fee = fee;
      target.memo = memo;
      showToast(`ATM履歴（${bank}）を更新しました`);
    }
    cancelEditAtmEntry();
  } else {
    extraFinanceState.atmHistory.unshift({ id: uid('atm'), date, type, bank, amount, fee, memo });
    document.getElementById('atm-amount').value = '';
    document.getElementById('atm-fee').value = '';
    document.getElementById('atm-memo').value = '';
    showToast(`ATM履歴（${bank}）を登録しました`);
  }
  saveExtraFinanceState();
  renderAtmList();
  updateBankAndBudgetUI();
}

function startEditAtmEntry(id) {
  const list = Array.isArray(extraFinanceState.atmHistory) ? extraFinanceState.atmHistory : [];
  const target = list.find((a) => a.id === id);
  if (!target) return;

  document.getElementById('atm-editing-id').value = target.id;
  document.getElementById('atm-date').value = target.date || getTodayDateStr();
  const typeEl = document.getElementById('atm-type');
  if (typeEl) typeEl.value = target.type || 'withdraw';
  document.getElementById('atm-bank').value = target.bank || '';
  document.getElementById('atm-amount').value = target.amount || '';
  document.getElementById('atm-fee').value = target.fee || '';
  document.getElementById('atm-memo').value = target.memo || '';

  const titleEl = document.getElementById('atm-form-title');
  if (titleEl) titleEl.innerHTML = `<i class="fa-solid fa-pen text-brand-600 mr-1.5"></i>ATM利用履歴を編集中 (${escapeHtml(target.bank)})`;
  const submitBtn = document.getElementById('atm-submit-btn');
  if (submitBtn) submitBtn.textContent = '変更を保存する';
  const cancelBtn = document.getElementById('atm-cancel-edit-btn');
  if (cancelBtn) cancelBtn.classList.remove('hidden');
}

function cancelEditAtmEntry() {
  const idEl = document.getElementById('atm-editing-id');
  if (idEl) idEl.value = '';
  const dateEl = document.getElementById('atm-date');
  if (dateEl) dateEl.value = getTodayDateStr();
  const bankEl = document.getElementById('atm-bank');
  if (bankEl) bankEl.value = '';
  const amtEl = document.getElementById('atm-amount');
  if (amtEl) amtEl.value = '';
  const feeEl = document.getElementById('atm-fee');
  if (feeEl) feeEl.value = '';
  const memoEl = document.getElementById('atm-memo');
  if (memoEl) memoEl.value = '';

  const titleEl = document.getElementById('atm-form-title');
  if (titleEl) titleEl.innerHTML = `<i class="fa-solid fa-building-columns text-brand-600 mr-1.5"></i>ATM利用履歴を登録`;
  const submitBtn = document.getElementById('atm-submit-btn');
  if (submitBtn) submitBtn.textContent = 'ATM履歴を登録';
  const cancelBtn = document.getElementById('atm-cancel-edit-btn');
  if (cancelBtn) cancelBtn.classList.add('hidden');
}

function deleteAtmEntry(id) {
  if (!Array.isArray(extraFinanceState.atmHistory)) return;
  extraFinanceState.atmHistory = extraFinanceState.atmHistory.filter((a) => a.id !== id);
  if (document.getElementById('atm-editing-id')?.value === id) {
    cancelEditAtmEntry();
  }
  saveExtraFinanceState();
  renderAtmList();
  updateBankAndBudgetUI();
  showToast('ATM履歴を削除しました');
}

function renderAtmList() {
  const box = document.getElementById('atm-list-container');
  if (!box) return;
  const list = Array.isArray(extraFinanceState.atmHistory) ? extraFinanceState.atmHistory : [];
  if (list.length === 0) {
    box.innerHTML = `<div class="p-4 text-center text-slate-400">ATM利用履歴がありません</div>`;
    return;
  }
  const typeLabelMap = { withdraw: '引き出し', deposit: '預け入れ', transfer: '振込' };
  const badgeColorMap = {
    withdraw: 'bg-amber-50 text-amber-700',
    deposit: 'bg-emerald-50 text-emerald-700',
    transfer: 'bg-indigo-50 text-indigo-700'
  };
  box.innerHTML = list.slice(0, 50).map((a) => {
    const tLabel = typeLabelMap[a.type] || '引き出し';
    const bColor = badgeColorMap[a.type] || 'bg-slate-100 text-slate-700';
    const sign = a.type === 'deposit' ? '+' : '-';
    const amtColor = a.type === 'deposit' ? 'text-emerald-600' : 'text-slate-800';
    const feeText = Number(a.fee) > 0 ? `<div class="text-[10px] text-rose-500">手数料 -¥${Number(a.fee).toLocaleString()}</div>` : '';
    return `
      <div class="flex items-center justify-between gap-2 px-3.5 py-2.5 bg-white">
        <div class="min-w-0">
          <div class="flex items-center gap-1.5 flex-wrap">
            <span class="text-slate-400 text-[11px]">${escapeHtml(a.date)}</span>
            <span class="px-1.5 py-0.5 rounded text-[10px] font-bold ${bColor}">${tLabel}</span>
            <span class="font-bold text-slate-800 truncate">${escapeHtml(a.bank)}</span>
          </div>
          ${a.memo ? `<div class="text-[10px] text-slate-400 mt-0.5 truncate">${escapeHtml(a.memo)}</div>` : ''}
        </div>
        <div class="flex items-center gap-2 shrink-0">
          <div class="text-right">
            <div class="font-bold ${amtColor}">${sign}¥${Number(a.amount || 0).toLocaleString()}</div>
            ${feeText}
          </div>
          <button type="button" onclick="startEditAtmEntry('${escapeAttr(a.id)}')" class="text-brand-600 px-1" title="編集"><i class="fa-solid fa-pen"></i></button>
          <button type="button" onclick="deleteAtmEntry('${escapeAttr(a.id)}')" class="text-rose-500 px-1" title="削除"><i class="fa-solid fa-trash"></i></button>
        </div>
      </div>`;
  }).join('');
}

function addIncomeEntry() {
  const editingId = (document.getElementById('inc-editing-id')?.value || '').trim();
  const date = sanitizeDate(document.getElementById('inc-date')?.value, getTodayDateStr());
  const type = sanitizeText(document.getElementById('inc-type')?.value, 40, '給料');
  const amount = Math.max(0, Math.round(Number(document.getElementById('inc-amount')?.value) || 0));
  if (amount <= 0) {
    showToast('入金額を1円以上で入力してください', 'error');
    return;
  }
  if (editingId) {
    const target = extraFinanceState.incomes.find((i) => i.id === editingId);
    if (target) {
      target.date = date;
      target.type = type;
      target.amount = amount;
      showToast(`収入（${type} ¥${amount.toLocaleString()}）を更新しました`);
    }
    cancelEditIncomeEntry();
  } else {
    extraFinanceState.incomes.unshift({ id: uid('inc'), date, type, amount });
    document.getElementById('inc-amount').value = '';
    showToast(`収入（${type} ¥${amount.toLocaleString()}）を登録しました`);
  }
  saveExtraFinanceState();
  renderIncomeList();
  updateBankAndBudgetUI();
}

function startEditIncomeEntry(id) {
  const target = extraFinanceState.incomes.find((i) => i.id === id);
  if (!target) return;
  document.getElementById('inc-editing-id').value = target.id;
  document.getElementById('inc-date').value = target.date || getTodayDateStr();
  const typeEl = document.getElementById('inc-type');
  if (typeEl) typeEl.value = target.type || '給料';
  document.getElementById('inc-amount').value = target.amount || '';

  const titleEl = document.getElementById('inc-form-title');
  if (titleEl) titleEl.textContent = `収入の編集中 (${target.date} ${target.type})`;
  const submitBtn = document.getElementById('inc-submit-btn');
  if (submitBtn) submitBtn.textContent = '変更を保存';
  const cancelBtn = document.getElementById('inc-cancel-edit-btn');
  if (cancelBtn) cancelBtn.classList.remove('hidden');
}

function cancelEditIncomeEntry() {
  const idEl = document.getElementById('inc-editing-id');
  if (idEl) idEl.value = '';
  const amtEl = document.getElementById('inc-amount');
  if (amtEl) amtEl.value = '';
  const dateEl = document.getElementById('inc-date');
  if (dateEl) dateEl.value = getTodayDateStr();
  const titleEl = document.getElementById('inc-form-title');
  if (titleEl) titleEl.textContent = '収入の新規登録';
  const submitBtn = document.getElementById('inc-submit-btn');
  if (submitBtn) submitBtn.textContent = '収入を登録';
  const cancelBtn = document.getElementById('inc-cancel-edit-btn');
  if (cancelBtn) cancelBtn.classList.add('hidden');
}

function deleteIncomeEntry(id) {
  extraFinanceState.incomes = extraFinanceState.incomes.filter((i) => i.id !== id);
  if (document.getElementById('inc-editing-id')?.value === id) {
    cancelEditIncomeEntry();
  }
  saveExtraFinanceState();
  renderIncomeList();
  updateBankAndBudgetUI();
  showToast('収入履歴を削除しました');
}

function renderIncomeList() {
  const box = document.getElementById('income-list-container');
  if (!box) return;
  if (!Array.isArray(extraFinanceState.incomes) || extraFinanceState.incomes.length === 0) {
    box.innerHTML = `<div class="p-4 text-center text-slate-400">収入データがありません</div>`;
    return;
  }
  box.innerHTML = extraFinanceState.incomes.slice(0, 50).map((i) => `
    <div class="flex items-center justify-between gap-2 px-3.5 py-2.5 bg-white">
      <div class="min-w-0">
        <span class="text-slate-400 text-[11px] mr-2">${escapeHtml(i.date)}</span>
        <span class="font-bold text-slate-800">${escapeHtml(i.type)}</span>
      </div>
      <div class="flex items-center gap-2 shrink-0">
        <span class="font-bold text-emerald-600">+¥${Number(i.amount || 0).toLocaleString()}</span>
        <button type="button" onclick="startEditIncomeEntry('${escapeAttr(i.id)}')" class="text-brand-600 px-1" title="編集"><i class="fa-solid fa-pen"></i></button>
        <button type="button" onclick="deleteIncomeEntry('${escapeAttr(i.id)}')" class="text-rose-500 px-1" title="削除"><i class="fa-solid fa-trash"></i></button>
      </div>
    </div>`).join('');
}

function addFixedCostMaster() {
  const editingId = (document.getElementById('fix-editing-id')?.value || '').trim();
  const name = sanitizeText(document.getElementById('fix-name')?.value, 60);
  const amount = Math.max(0, Math.round(Number(document.getElementById('fix-amount')?.value) || 0));
  const day = Number(document.getElementById('fix-day')?.value) || 25;
  const majorId = document.getElementById('fix-major')?.value || appState.categories[0]?.id || '';
  if (!name || amount <= 0) {
    showToast('項目名と金額を入力してください', 'error');
    return;
  }
  const maj = appState.categories.find((c) => c.id === majorId);
  const mediumId = maj?.mediums[0]?.id || '';
  const minorId = maj?.mediums[0]?.minors[0]?.id || '';

  if (editingId) {
    const target = extraFinanceState.fixedCosts.find((f) => f.id === editingId);
    if (target) {
      target.name = name;
      target.amount = amount;
      target.day = day;
      target.majorId = majorId;
      target.mediumId = mediumId;
      target.minorId = minorId;
      showToast(`固定費「${name}」を更新しました`);
    }
    cancelEditFixedCostMaster();
  } else {
    extraFinanceState.fixedCosts.push({
      id: uid('fix'),
      name,
      amount,
      day,
      payment: '口座振替',
      majorId,
      mediumId,
      minorId
    });
    document.getElementById('fix-name').value = '';
    document.getElementById('fix-amount').value = '';
    showToast(`固定費「${name}」をマスタに追加しました`);
  }
  saveExtraFinanceState();
  renderFixedCostList();
}

function startEditFixedCostMaster(id) {
  const target = extraFinanceState.fixedCosts.find((f) => f.id === id);
  if (!target) return;
  document.getElementById('fix-editing-id').value = target.id;
  document.getElementById('fix-name').value = target.name;
  document.getElementById('fix-amount').value = target.amount;
  document.getElementById('fix-day').value = String(Number(target.day) >= 31 ? 31 : target.day);
  document.getElementById('fix-major').value = target.majorId || appState.categories[0]?.id || '';

  const titleEl = document.getElementById('fix-form-title');
  if (titleEl) titleEl.textContent = `固定費マスタ編集中 (${target.name})`;
  const submitBtn = document.getElementById('fix-submit-btn');
  if (submitBtn) submitBtn.textContent = '変更を保存する';
  const cancelBtn = document.getElementById('fix-cancel-edit-btn');
  if (cancelBtn) cancelBtn.classList.remove('hidden');
}

function cancelEditFixedCostMaster() {
  const idEl = document.getElementById('fix-editing-id');
  if (idEl) idEl.value = '';
  const nameEl = document.getElementById('fix-name');
  if (nameEl) nameEl.value = '';
  const amtEl = document.getElementById('fix-amount');
  if (amtEl) amtEl.value = '';
  const titleEl = document.getElementById('fix-form-title');
  if (titleEl) titleEl.textContent = '固定費マスタ新規追加';
  const submitBtn = document.getElementById('fix-submit-btn');
  if (submitBtn) submitBtn.textContent = '固定費マスタに追加';
  const cancelBtn = document.getElementById('fix-cancel-edit-btn');
  if (cancelBtn) cancelBtn.classList.add('hidden');
}

function deleteFixedCostMaster(id) {
  extraFinanceState.fixedCosts = extraFinanceState.fixedCosts.filter((f) => f.id !== id);
  if (document.getElementById('fix-editing-id')?.value === id) {
    cancelEditFixedCostMaster();
  }
  saveExtraFinanceState();
  renderFixedCostList();
  showToast('固定費マスタから削除しました');
}

function renderFixedCostList() {
  const box = document.getElementById('fixed-cost-list-container');
  if (!box) return;
  if (!Array.isArray(extraFinanceState.fixedCosts) || extraFinanceState.fixedCosts.length === 0) {
    box.innerHTML = `<div class="p-4 text-center text-slate-400">固定費マスタが登録されていません</div>`;
    return;
  }
  box.innerHTML = extraFinanceState.fixedCosts.map((f) => {
    const dayLabel = Number(f.day) >= 31 ? '末日' : `${f.day}日`;
    return `
      <div class="flex items-center justify-between gap-2 px-3.5 py-2.5 bg-white">
        <div class="min-w-0">
          <div class="font-bold text-slate-800 truncate">${escapeHtml(f.name)}</div>
          <div class="text-[10px] text-slate-400">毎月${dayLabel}引落</div>
        </div>
        <div class="flex items-center gap-2 shrink-0">
          <span class="font-bold text-slate-800">¥${Number(f.amount || 0).toLocaleString()}</span>
          <button type="button" onclick="startEditFixedCostMaster('${escapeAttr(f.id)}')" class="text-brand-600 px-1" title="編集"><i class="fa-solid fa-pen"></i></button>
          <button type="button" onclick="deleteFixedCostMaster('${escapeAttr(f.id)}')" class="text-rose-500 px-1" title="削除"><i class="fa-solid fa-trash"></i></button>
        </div>
      </div>`;
  }).join('');
}

async function importCreditCardStatementWithAI() {
  const apiKey = getSavedGeminiApiKey();
  if (!apiKey) {
    showToast('先にAI設定からGemini APIキーを設定してください', 'error');
    return;
  }
  const file = document.getElementById('card-statement-input').files?.[0];
  if (!file) {
    showToast('クレジットカード明細の画像を選択してください', 'error');
    return;
  }
  const statusEl = document.getElementById('card-ai-status');
  const btn = document.getElementById('run-card-ai-btn');
  btn.disabled = true;
  statusEl.classList.remove('hidden');
  statusEl.textContent = 'クレジットカード明細をAI解析中...';

  try {
    const dataUrl = await new Promise((res, rej) => {
      const r = new FileReader();
      r.onload = () => res(r.result);
      r.onerror = rej;
      r.readAsDataURL(file);
    });
    const b64 = await dataUrlToCompressedJpegBase64(dataUrl);
    const catList = buildCategoryHierarchyPromptText();
    const prompt = `添付のクレジットカード利用明細画像から各利用行を抽出し、以下のJSON形式のみ出力してください。
{"transactions":[{"date":"YYYY-MM-DD","store":"利用店名","amount":整数,"majorId":"ID","mediumId":"ID","minorId":"ID"}]}
【分類ID一覧】
${catList}`;
    const { data } = await callGeminiWithFallback(apiKey, {
      contents: [{ parts: [{ text: prompt }, { inlineData: { mimeType: 'image/jpeg', data: b64 } }] }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0.1 }
    });
    const parsed = extractJsonObjectFromText(data?.candidates?.[0]?.content?.parts?.[0]?.text || '');
    const txs = Array.isArray(parsed.transactions) ? parsed.transactions : [];
    if (txs.length === 0) throw new Error('利用明細を抽出できませんでした');

    const closingDay = extraFinanceState.bank.cardClosingDay || 15;
    const debitDay = extraFinanceState.bank.cardDebitDay || 10;
    for (const tx of txs) {
      const d = sanitizeDate(tx.date, getTodayDateStr());
      const debitInfo = calcCardActualDebitInfo(d, closingDay, debitDay);
      const debitMemo = debitInfo.isShifted
        ? `引落予定: ${debitInfo.actualDate} (本来${debitInfo.scheduledDate}→翌営業日)`
        : `引落予定: ${debitInfo.actualDate}`;
      appState.receipts.unshift({
        id: uid('rec'),
        date: d,
        store: sanitizeText(tx.store, 80, 'カード利用'),
        payment: 'クレジットカード',
        memo: debitMemo,
        items: [{
          id: uid('itm'),
          name: sanitizeText(tx.store, 80, 'カード利用'),
          price: sanitizeSignedInt(tx.amount, 0),
          majorId: tx.majorId || appState.categories[0].id,
          mediumId: tx.mediumId || '',
          minorId: tx.minorId || ''
        }]
      });
    }
    saveAppState();
    refreshDashboard();
    statusEl.textContent = `${txs.length}件のカード利用明細を登録しました（月末・うるう年・銀行営業日調整済）`;
    showToast(`クレカ明細 ${txs.length}件を一括登録しました`);
  } catch (err) {
    statusEl.textContent = `エラー: ${err.message}`;
    showToast('クレカ明細のAI解析に失敗しました', 'error');
  } finally {
    btn.disabled = false;
  }
}

// =========================================================================
// 10. 5シート構成 完全オフライン Excel (.xlsx) 数式付きエクスポーター
// =========================================================================
function xmlEsc(v) {
  return String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function colLetter(idx) {
  let s = '';
  let n = idx + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function buildSheetXml(rows) {
  let xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>`;
  rows.forEach((row, rIdx) => {
    const rNum = rIdx + 1;
    xml += `<row r="${rNum}">`;
    row.forEach((cell, cIdx) => {
      const ref = `${colLetter(cIdx)}${rNum}`;
      if (cell && typeof cell === 'object' && cell.f) {
        xml += `<c r="${ref}"><f>${xmlEsc(cell.f)}</f></c>`;
      } else if (typeof cell === 'number' && Number.isFinite(cell)) {
        xml += `<c r="${ref}" t="n"><v>${cell}</v></c>`;
      } else {
        xml += `<c r="${ref}" t="inlineStr"><is><t>${xmlEsc(cell ?? '')}</t></is></c>`;
      }
    });
    xml += `</row>`;
  });
  xml += `</sheetData></worksheet>`;
  return xml;
}

function buildOfflineXlsxBlob(sheets) {
  const encoder = new TextEncoder();
  const files = [];
  const addFile = (path, content) => files.push({ path, data: encoder.encode(content) });

  addFile('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  ${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}
</Types>`);

  addFile('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`);

  addFile('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheets.map((s, i) => `<sheet name="${xmlEsc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}
  </sheets>
</workbook>`);

  addFile('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}
</Relationships>`);

  sheets.forEach((s, i) => addFile(`xl/worksheets/sheet${i + 1}.xml`, buildSheetXml(s.rows)));

  const crcTable = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    crcTable[i] = c;
  }
  const crc32 = (buf) => {
    let crc = 0xffffffff;
    for (let i = 0; i < buf.length; i++) crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  };

  const chunks = [];
  const centralDir = [];
  let offset = 0;

  for (const f of files) {
    const nameBytes = encoder.encode(f.path);
    const crc = crc32(f.data);
    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(8, 0, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, f.data.length, true);
    lv.setUint32(22, f.data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    localHeader.set(nameBytes, 30);

    chunks.push(localHeader, f.data);

    const cdHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(cdHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, f.data.length, true);
    cv.setUint32(24, f.data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    cdHeader.set(nameBytes, 46);
    centralDir.push(cdHeader);

    offset += localHeader.length + f.data.length;
  }

  const cdSize = centralDir.reduce((a, b) => a + b.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, cdSize, true);
  ev.setUint32(16, offset, true);

  return new Blob([...chunks, ...centralDir, eocd], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  });
}

function exportExcel5Sheets() {
  const targetYear = currentMonth.slice(0, 4);
  const allItemRows = [];
  const monthItemRows = [];
  const closingDay = extraFinanceState.bank.cardClosingDay || 15;
  const debitDay = extraFinanceState.bank.cardDebitDay || 10;

  for (const rec of appState.receipts) {
    const debitMonth = isCreditCardPayment(rec.payment)
      ? calcCardActualDebitInfo(rec.date, closingDay, debitDay).actualMonth
      : rec.date.slice(0, 7);
    for (const itm of rec.items || []) {
      const names = findCategoryNames(itm.majorId, itm.mediumId, itm.minorId);
      const row = [
        rec.date,
        rec.date.slice(0, 7),
        debitMonth,
        rec.store,
        rec.payment,
        itm.name,
        Number(itm.price) || 0,
        names.majorName,
        names.mediumName,
        names.minorName,
        rec.memo || ''
      ];
      allItemRows.push(row);
      if (rec.date.startsWith(currentMonth)) monthItemRows.push(row);
    }
  }

  const maxAllRow = Math.max(2, allItemRows.length + 1);
  const maxIncRow = Math.max(2, extraFinanceState.incomes.length + 1);

  const sheet1Rows = [
    [`${targetYear}年 年間収支バランスシート`, '収入合計', '支出合計(発生ベース)', 'クレカ引落予定額', '月間収支差額']
  ];
  for (let m = 1; m <= 12; m++) {
    const ym = `${targetYear}-${String(m).padStart(2, '0')}`;
    const r = m + 1;
    sheet1Rows.push([
      ym,
      { f: `SUMIFS('収入明細一覧'!$D$2:$D$${maxIncRow},'収入明細一覧'!$B$2:$B$${maxIncRow},A${r})` },
      { f: `SUMIFS('全期間明細データ'!$G$2:$G$${maxAllRow},'全期間明細データ'!$B$2:$B$${maxAllRow},A${r})` },
      { f: `SUMIFS('全期間明細データ'!$G$2:$G$${maxAllRow},'全期間明細データ'!$C$2:$C$${maxAllRow},A${r},'全期間明細データ'!$E$2:$E$${maxAllRow},"*カード*")` },
      { f: `B${r}-C${r}` }
    ]);
  }
  sheet1Rows.push([
    '年間合計',
    { f: 'SUM(B2:B13)' },
    { f: 'SUM(C2:C13)' },
    { f: 'SUM(D2:D13)' },
    { f: 'SUM(E2:E13)' }
  ]);

  const sheet2Rows = [
    ['入金日', '対象年月', '種別', '金額'],
    ...extraFinanceState.incomes.map((i) => [i.date, String(i.date || '').slice(0, 7), i.type, Number(i.amount) || 0])
  ];

  const headers = ['購入日', '利用年月', '引落予定年月', '購入先', '支払方法', '商品名', '金額', '大分類', '中分類', '小分類', 'メモ'];
  const sheet3Rows = [headers, ...monthItemRows];
  const sheet4Rows = [headers, ...allItemRows];

  const sheet5Rows = [
    ['大分類名', '月間予算', `${currentMonth} 支出合計`, '予算残高', '全期間件数']
  ];
  appState.categories.forEach((cat, idx) => {
    const r = idx + 2;
    sheet5Rows.push([
      cat.name,
      Number(extraFinanceState.budgets[cat.id]) || 0,
      { f: `SUMIFS('全期間明細データ'!$G$2:$G$${maxAllRow},'全期間明細データ'!$H$2:$H$${maxAllRow},A${r},'全期間明細データ'!$B$2:$B$${maxAllRow},"${currentMonth}")` },
      { f: `B${r}-C${r}` },
      { f: `COUNTIF('全期間明細データ'!$H$2:$H$${maxAllRow},A${r})` }
    ]);
  });

  const blob = buildOfflineXlsxBlob([
    { name: '年間収支バランスシート', rows: sheet1Rows },
    { name: '収入明細一覧', rows: sheet2Rows },
    { name: '選択月の明細', rows: sheet3Rows },
    { name: '全期間明細データ', rows: sheet4Rows },
    { name: '大分類別集計', rows: sheet5Rows }
  ]);
  downloadBlob(blob, `kakeibo_5sheets_${currentMonth}.xlsx`);
  showToast('数式入り5シートExcel (.xlsx) を出力しました');
}

// =========================================================================
// 11. Google Apps Script (GAS) クラウド自動同期
// =========================================================================
function getCloudSyncConfig() {
  try {
    return JSON.parse(localStorage.getItem(CLOUD_SYNC_STORAGE) || '{}');
  } catch (e) {
    return {};
  }
}

function openCloudSyncModal() {
  const cfg = getCloudSyncConfig();
  document.getElementById('gas-sync-url-input').value = cfg.url || '';
  document.getElementById('gas-auto-sync-check').checked = cfg.autoSync !== false;
  const m = document.getElementById('cloud-sync-modal');
  m.classList.remove('hidden');
  m.classList.add('flex');
}

async function pushToCloudSyncSilent() {
  const cfg = getCloudSyncConfig();
  if (!cfg.url || cfg.autoSync === false) return;
  try {
    await fetch(cfg.url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'push',
        updatedAt: Date.now(),
        appState,
        extraFinanceState
      })
    });
  } catch (e) {}
}

async function pushToCloudSyncManual() {
  const url = (document.getElementById('gas-sync-url-input').value || '').trim();
  const autoSync = document.getElementById('gas-auto-sync-check').checked;
  if (!url) {
    showToast('GAS ウェブアプリURLを入力してください', 'error');
    return;
  }
  const ok = await showConfirm(
    'クラウドへ送信・保存の確認',
    '現在の端末の家計簿データでクラウド（Googleスプレッドシート）のデータを上書き保存しますか？'
  );
  if (!ok) return;

  localStorage.setItem(CLOUD_SYNC_STORAGE, JSON.stringify({ url, autoSync }));
  try {
    const res = await fetch(url, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({
        action: 'push',
        updatedAt: Date.now(),
        appState,
        extraFinanceState
      })
    });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    // GAS側のレスポンス本文を確認し、内部エラーがあれば画面に通知する
    const text = await res.text();
    let json = null;
    try { json = JSON.parse(text); } catch (e) {}
    if (json && json.status === 'error') {
      throw new Error(json.message || 'GAS側でエラーが発生しました');
    }
    closeExtModal('cloud-sync-modal');
    showToast('クラウドへデータを同期送信しました');
  } catch (e) {
    showToast(`同期エラー: ${e.message}`, 'error');
  }
}

async function pullFromCloudSync() {
  const url = (document.getElementById('gas-sync-url-input').value || getCloudSyncConfig().url || '').trim();
  if (!url) {
    showToast('GAS ウェブアプリURLを入力してください', 'error');
    return;
  }
  const ok = await showConfirm(
    'クラウドから取得の確認',
    'クラウド（Googleスプレッドシート）の最新データを取得し、現在の端末のデータを上書きしますか？'
  );
  if (!ok) return;

  try {
    const res = await fetch(`${url}?action=pull&t=${Date.now()}`);
    const json = await res.json();
    if (json?.appState) {
      appState = sanitizeAppState(json.appState);
      localStorage.setItem(STORAGE_KEY, JSON.stringify(appState));
    }
    if (json?.extraFinanceState) {
      localStorage.setItem(EXTRA_FINANCE_STORAGE, JSON.stringify(json.extraFinanceState));
      extraFinanceState = loadExtraFinanceState();
    }
    syncFormMasterOptions();
    refreshDashboard();
    closeExtModal('cloud-sync-modal');
    showToast('クラウドから最新データを取得しました');
  } catch (e) {
    showToast(`取得エラー: ${e.message}`, 'error');
  }
}

function initExtendedKakeiboFeatures() {
  injectExtendedModals();
  initPasskeySecurityLock();
  const origSave = saveAppState;
  saveAppState = function() {
    origSave();
    pushToCloudSyncSilent();
  };
  const origRefresh = refreshDashboard;
  refreshDashboard = function() {
    origRefresh();
    updateBankAndBudgetUI();
  };
  updateBankAndBudgetUI();
  const cfg = getCloudSyncConfig();
  if (cfg.url && cfg.autoSync !== false) {
    pullFromCloudSync().catch(() => {});
  }
}

// =========================================================================
// 12. 起動時 パスキー（WebAuthn 指紋・顔認証）＆ 予備 PIN ロック機能
// =========================================================================
let isAppUnlocked = false;

function getPasskeyLockConfig() {
  try {
    const raw = localStorage.getItem(PASSKEY_LOCK_STORAGE);
    if (raw) {
      const p = JSON.parse(raw);
      return {
        enabled: Boolean(p?.enabled),
        credentialId: typeof p?.credentialId === 'string' ? p.credentialId : '',
        pinHash: typeof p?.pinHash === 'string' ? p.pinHash : ''
      };
    }
  } catch (e) {}
  return { enabled: false, credentialId: '', pinHash: '' };
}

function savePasskeyLockConfig(cfg) {
  try {
    localStorage.setItem(PASSKEY_LOCK_STORAGE, JSON.stringify(cfg));
  } catch (e) {}
}

function bufferToBase64Url(buf) {
  const bytes = new Uint8Array(buf);
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function base64UrlToBuffer(b64url) {
  const b64 = String(b64url || '').replace(/-/g, '+').replace(/_/g, '/');
  const pad = b64.length % 4 ? '='.repeat(4 - (b64.length % 4)) : '';
  const bin = atob(b64 + pad);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes.buffer;
}

async function hashPinCode(pin) {
  const text = `kakeibo_pin_salt_${String(pin || '').trim()}`;
  if (window.crypto && window.crypto.subtle) {
    const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text));
    return Array.from(new Uint8Array(digest)).map((b) => b.toString(16).padStart(2, '0')).join('');
  }
  return btoa(text);
}

function injectPasskeyModalsAndOverlay() {
  if (document.getElementById('passkey-lock-overlay')) return;
  const wrapper = document.createElement('div');
  wrapper.innerHTML = `
    <!-- 起動時ロック画面オーバーレイ -->
    <div id="passkey-lock-overlay" class="fixed inset-0 bg-slate-950/95 backdrop-blur-md z-[100] hidden items-center justify-center p-4">
      <div class="bg-slate-900 border border-slate-700 rounded-3xl shadow-2xl max-w-sm w-full p-6 text-center text-white space-y-5">
        <div class="w-16 h-16 mx-auto rounded-2xl bg-gradient-to-br from-brand-500 to-indigo-600 flex items-center justify-center text-3xl shadow-lg">
          <i class="fa-solid fa-fingerprint"></i>
        </div>
        <div>
          <h2 class="text-lg font-bold tracking-tight">スマート家計簿 Pro ロック中</h2>
          <p class="text-xs text-slate-400 mt-1">指紋・顔認証（パスキー）または予備PINでロックを解除してください</p>
        </div>

        <button type="button" id="unlock-with-passkey-btn" onclick="authenticateWithPasskey()" class="w-full py-3.5 px-4 bg-gradient-to-r from-brand-600 to-indigo-600 hover:from-brand-500 hover:to-indigo-500 text-white font-bold text-sm rounded-2xl shadow-md flex items-center justify-center gap-2 transition">
          <i class="fa-solid fa-fingerprint text-lg"></i>
          <span>パスキー（指紋・顔認証）で解除</span>
        </button>

        <div id="unlock-pin-section" class="pt-3 border-t border-slate-800 space-y-2.5">
          <label class="block text-[11px] text-slate-400">予備PINコードで解除</label>
          <div class="flex gap-2">
            <input type="password" id="unlock-pin-input" inputmode="numeric" maxlength="8" placeholder="PINコードを入力" onkeydown="if(event.key==='Enter')unlockWithPin()" class="flex-1 px-3.5 py-2.5 text-sm text-center tracking-widest bg-slate-800 border border-slate-700 rounded-xl text-white focus:outline-none focus:border-brand-500">
            <button type="button" onclick="unlockWithPin()" class="px-4 py-2.5 bg-slate-700 hover:bg-slate-600 text-white text-xs font-bold rounded-xl transition">解除</button>
          </div>
        </div>
        <p id="passkey-unlock-error" class="hidden text-xs text-rose-400 font-medium"></p>
      </div>
    </div>

    <!-- パスキー・セキュリティ設定モーダル -->
    <div id="passkey-settings-modal" class="fixed inset-0 bg-slate-900/50 backdrop-blur-xs z-50 hidden items-center justify-center p-4">
      <div class="bg-white rounded-2xl shadow-2xl max-w-md w-full p-5 sm:p-6 border border-slate-200 space-y-4">
        <div class="flex items-center justify-between border-b border-slate-100 pb-3">
          <h3 class="text-sm sm:text-base font-bold text-slate-800">
            <i class="fa-solid fa-fingerprint text-indigo-600 mr-2"></i>起動時パスキー・ロック設定
          </h3>
          <button type="button" onclick="closeExtModal('passkey-settings-modal')" class="text-slate-400 hover:text-slate-600">
            <i class="fa-solid fa-xmark"></i>
          </button>
        </div>

        <div id="passkey-env-notice" class="bg-slate-50 border border-slate-200 rounded-xl p-3 text-[11px] text-slate-600 leading-relaxed"></div>

        <div class="space-y-2.5">
          <div class="flex items-center justify-between">
            <span class="text-xs font-bold text-slate-700">1. パスキー（指紋・顔認証）</span>
            <span id="passkey-status-badge" class="text-[11px] font-bold px-2 py-0.5 rounded-full bg-slate-100 text-slate-600">未登録</span>
          </div>
          <button type="button" onclick="registerDevicePasskey()" class="w-full py-2.5 px-4 bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-bold rounded-xl flex items-center justify-center gap-2 transition">
            <i class="fa-solid fa-fingerprint"></i>
            <span>この端末の指紋・顔認証を登録する</span>
          </button>
        </div>

        <div class="space-y-2 pt-2 border-t border-slate-100">
          <div class="flex items-center justify-between">
            <span class="text-xs font-bold text-slate-700">2. 予備PINコード（4〜8桁の数字）</span>
            <span id="pin-status-badge" class="text-[11px] font-bold px-2 py-0.5 rounded-full bg-slate-100 text-slate-600">未設定</span>
          </div>
          <div class="flex gap-2">
            <input type="password" id="new-pin-code-input" inputmode="numeric" maxlength="8" placeholder="例: 1234" class="flex-1 px-3 py-2 text-xs border border-slate-300 rounded-xl">
            <button type="button" onclick="saveNewPinCode()" class="px-4 py-2 bg-slate-800 hover:bg-slate-900 text-white text-xs font-bold rounded-xl">PIN設定</button>
          </div>
        </div>

        <div class="pt-2 border-t border-slate-100 flex items-center justify-between gap-2">
          <button type="button" onclick="disablePasskeyLock()" class="px-3 py-2 text-xs font-bold text-rose-600 bg-rose-50 hover:bg-rose-100 rounded-xl transition">
            ロックを無効化
          </button>
          <button type="button" onclick="lockAppNow()" class="px-4 py-2 text-xs font-bold text-white bg-brand-600 hover:bg-brand-700 rounded-xl transition">
            <i class="fa-solid fa-lock mr-1"></i>今すぐロックする
          </button>
        </div>
      </div>
    </div>
  `;
  document.body.appendChild(wrapper);
}

function initPasskeySecurityLock() {
  injectPasskeyModalsAndOverlay();
  const cfg = getPasskeyLockConfig();
  if (cfg.enabled && (cfg.credentialId || cfg.pinHash)) {
    isAppUnlocked = false;
    showPasskeyLockOverlay(true);
  } else {
    isAppUnlocked = true;
  }
}

function showPasskeyLockOverlay(autoTriggerPrompt = false) {
  const overlay = document.getElementById('passkey-lock-overlay');
  if (!overlay) return;
  const cfg = getPasskeyLockConfig();
  const passkeyBtn = document.getElementById('unlock-with-passkey-btn');
  const pinSection = document.getElementById('unlock-pin-section');
  const errEl = document.getElementById('passkey-unlock-error');
  if (errEl) errEl.classList.add('hidden');

  if (passkeyBtn) passkeyBtn.classList.toggle('hidden', !cfg.credentialId);
  if (pinSection) pinSection.classList.toggle('hidden', !cfg.pinHash);

  overlay.classList.remove('hidden');
  overlay.classList.add('flex');

  if (autoTriggerPrompt && cfg.credentialId) {
    setTimeout(() => {
      authenticateWithPasskey().catch(() => {});
    }, 250);
  }
}

function hidePasskeyLockOverlay() {
  const overlay = document.getElementById('passkey-lock-overlay');
  if (!overlay) return;
  overlay.classList.add('hidden');
  overlay.classList.remove('flex');
  isAppUnlocked = true;
}

function openPasskeySettingsModal() {
  injectPasskeyModalsAndOverlay();
  const cfg = getPasskeyLockConfig();
  const isSecure = window.isSecureContext && Boolean(window.PublicKeyCredential);
  const envNotice = document.getElementById('passkey-env-notice');
  if (envNotice) {
    envNotice.innerHTML = isSecure
      ? '<span class="text-emerald-700 font-bold"><i class="fa-solid fa-shield-check mr-1"></i>このブラウザ環境はパスキー（WebAuthn生体認証）に対応しています。</span>'
      : '<span class="text-amber-700 font-bold"><i class="fa-solid fa-triangle-exclamation mr-1"></i>現在の環境（file:// または非HTTPS）ではOSの生体認証APIが制限されます。HTTPSで公開するか、下の「予備PINコード」をご利用ください。</span>';
  }

  const pkBadge = document.getElementById('passkey-status-badge');
  if (pkBadge) {
    pkBadge.textContent = cfg.credentialId ? '登録済み・有効' : '未登録';
    pkBadge.className = cfg.credentialId
      ? 'text-[11px] font-bold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700'
      : 'text-[11px] font-bold px-2 py-0.5 rounded-full bg-slate-100 text-slate-600';
  }

  const pinBadge = document.getElementById('pin-status-badge');
  if (pinBadge) {
    pinBadge.textContent = cfg.pinHash ? '設定済み' : '未設定';
    pinBadge.className = cfg.pinHash
      ? 'text-[11px] font-bold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700'
      : 'text-[11px] font-bold px-2 py-0.5 rounded-full bg-slate-100 text-slate-600';
  }

  const modal = document.getElementById('passkey-settings-modal');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
}
window.openPasskeySettingsModal = openPasskeySettingsModal;
async function registerDevicePasskey() {
  if (!window.isSecureContext || !navigator.credentials || !window.PublicKeyCredential) {
    showToast('このURL環境ではパスキーを登録できません（HTTPSまたはlocalhostが必要です）。予備PINをご利用ください', 'error');
    return;
  }

  try {
    const challenge = new Uint8Array(32);
    crypto.getRandomValues(challenge);
    const userId = new Uint8Array(16);
    crypto.getRandomValues(userId);

    const cred = await navigator.credentials.create({
      publicKey: {
        challenge,
        rp: { name: 'スマート家計簿 Pro' },
        user: {
          id: userId,
          name: 'kakeibo-user',
          displayName: 'スマート家計簿ユーザー'
        },
        pubKeyCredParams: [
          { type: 'public-key', alg: -7 },
          { type: 'public-key', alg: -257 }
        ],
        authenticatorSelection: {
          authenticatorAttachment: 'platform',
          userVerification: 'required'
        },
        timeout: 60000
      }
    });

    if (!cred || !cred.rawId) throw new Error('認証情報の取得に失敗しました');
    const cfg = getPasskeyLockConfig();
    cfg.enabled = true;
    cfg.credentialId = bufferToBase64Url(cred.rawId);
    savePasskeyLockConfig(cfg);
    openPasskeySettingsModal();
    showToast('パスキー（指紋・顔認証）を登録しました！次回起動時からロックが有効になります');
  } catch (err) {
    console.error('Passkey registration error:', err);
    showToast(`パスキー登録がキャンセルまたは失敗しました (${err.name || 'エラー'})`, 'error');
  }
}

async function authenticateWithPasskey() {
  const cfg = getPasskeyLockConfig();
  const errEl = document.getElementById('passkey-unlock-error');
  if (!cfg.credentialId) return;

  if (!window.isSecureContext || !navigator.credentials) {
    if (errEl) {
      errEl.textContent = 'このURLでは生体認証を呼び出せません。予備PINで解除してください。';
      errEl.classList.remove('hidden');
    }
    return;
  }

  try {
    const challenge = new Uint8Array(32);
    crypto.getRandomValues(challenge);
    const assertion = await navigator.credentials.get({
      publicKey: {
        challenge,
        allowCredentials: [{
          type: 'public-key',
          id: base64UrlToBuffer(cfg.credentialId)
        }],
        userVerification: 'required',
        timeout: 60000
      }
    });
    if (assertion) {
      hidePasskeyLockOverlay();
      showToast('生体認証でロックを解除しました');
    }
  } catch (err) {
    if (errEl) {
      errEl.textContent = '認証がキャンセルされたか失敗しました。再度お試しいただくか予備PINを入力してください。';
      errEl.classList.remove('hidden');
    }
  }
}

async function saveNewPinCode() {
  const input = document.getElementById('new-pin-code-input');
  const pin = (input?.value || '').trim();
  if (!/^\d{4,8}$/.test(pin)) {
    showToast('4〜8桁の半角数字でPINコードを入力してください', 'error');
    return;
  }
  const cfg = getPasskeyLockConfig();
  cfg.enabled = true;
  cfg.pinHash = await hashPinCode(pin);
  savePasskeyLockConfig(cfg);
  if (input) input.value = '';
  openPasskeySettingsModal();
  showToast('予備PINコードを保存し、起動時ロックを有効化しました');
}

async function unlockWithPin() {
  const input = document.getElementById('unlock-pin-input');
  const errEl = document.getElementById('passkey-unlock-error');
  const pin = (input?.value || '').trim();
  const cfg = getPasskeyLockConfig();
  const hashed = await hashPinCode(pin);
  if (cfg.pinHash && hashed === cfg.pinHash) {
    if (input) input.value = '';
    hidePasskeyLockOverlay();
    showToast('PINコードでロックを解除しました');
  } else {
    if (errEl) {
      errEl.textContent = 'PINコードが正しくありません';
      errEl.classList.remove('hidden');
    }
  }
}

async function disablePasskeyLock() {
  const ok = await showConfirm('ロックの無効化', '起動時のパスキー・PINロックを解除しますか？');
  if (!ok) return;
  savePasskeyLockConfig({ enabled: false, credentialId: '', pinHash: '' });
  openPasskeySettingsModal();
  showToast('起動時ロックを無効化しました', 'info');
}

function lockAppNow() {
  const cfg = getPasskeyLockConfig();
  if (!cfg.enabled || (!cfg.credentialId && !cfg.pinHash)) {
    showToast('先にパスキーまたは予備PINを登録してください', 'error');
    return;
  }
  closeExtModal('passkey-settings-modal');
  showPasskeyLockOverlay(false);
}

function copyReceiptToForm(receiptId) {
  const rec = appState.receipts.find((r) => r.id === receiptId);
  if (!rec) return;

  document.getElementById('editing-receipt-id').value = '';
  document.getElementById('editing-badge').classList.add('hidden');
  const titleEl = document.getElementById('form-panel-title');
  if (titleEl) titleEl.textContent = '購入データの登録（コピー作成）';
  document.getElementById('submit-btn-label').textContent = 'この内容で新規登録する';

  document.getElementById('form-date').value = getTodayDateStr();
  document.getElementById('form-store').value = rec.store;
  if (appState.payments.includes(rec.payment)) {
    document.getElementById('form-payment').value = rec.payment;
  }
  document.getElementById('form-memo').value = rec.memo || '';

  const container = document.getElementById('item-rows-container');
  container.innerHTML = '';
  const items = rec.items || [];
  if (items.length > 0) {
    for (const itm of items) {
      addItemRow({
        name: itm.name,
        price: itm.price,
        majorId: itm.majorId,
        mediumId: itm.mediumId,
        minorId: itm.minorId
      });
    }
  } else {
    addItemRow();
  }

  if (typeof switchMobileView === 'function') {
    switchMobileView('entry');
  } else {
    const formEl = document.getElementById('receipt-form');
    if (formEl) formEl.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
  showToast(`「${rec.store}」の内容をコピーしました（日付は本日に設定）`, 'info');
}