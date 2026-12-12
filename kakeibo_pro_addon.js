// ==========================================================================
// スマート家計簿 Pro（PC版・モバイル版 共通ビジネスロジック JS版）
// ==========================================================================

const kakeibo_pro_addon = {
  MAX_STRING_LEN: 120,
  MAX_MEMO_LEN: 500,
  MAX_ITEMS_PER_RECEIPT: 200,
  MAX_AMOUNT_LIMIT: 100000000,

  // =========================================================================
  // 1. サニタイズ＆ID生成共通メソッド
  // =========================================================================

  /**
   * ユニークIDを生成します（例: rec_m1a2b3_9f8e7）
   */
  generateUid(prefix = 'id') {
    const p = (!prefix || String(prefix).trim() === '') ? 'id' : String(prefix).trim();
    const timePart = Date.now().toString(36);
    const randPart = Math.random().toString(36).substring(2, 8).padEnd(6, '0');
    return `${p}_${timePart}_${randPart}`;
  },

  /**
   * 文字列の前後空白除去・最大文字数制限を行います。
   */
  sanitizeText(val, maxLen = 120, fallback = '') {
    if (val === null || val === undefined) return fallback;
    const trimmed = String(val).trim();
    if (trimmed === '') return fallback;
    return trimmed.length > maxLen ? trimmed.substring(0, maxLen) : trimmed;
  },

  /**
   * 日付文字列 (yyyy-MM-dd) を検証・正規化します。不正な場合は fallback を返します。
   */
  sanitizeDate(val, fallback = '2000-01-01') {
    if (!val || typeof val !== 'string') return fallback;
    const trimmed = val.trim();
    const match = trimmed.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!match) return fallback;

    const y = Number(match[1]);
    const m = Number(match[2]);
    const d = Number(match[3]);
    const dt = new Date(y, m - 1, d);
    if (dt.getFullYear() === y && dt.getMonth() === m - 1 && dt.getDate() === d) {
      return trimmed;
    }
    return fallback;
  },

  /**
   * 符号付き整数金額（値引きのマイナス値を含む）を安全な範囲内に丸めます。
   */
  sanitizeSignedInt(val) {
    const num = Math.trunc(Number(val) || 0);
    if (num < -this.MAX_AMOUNT_LIMIT) return -this.MAX_AMOUNT_LIMIT;
    if (num > this.MAX_AMOUNT_LIMIT) return this.MAX_AMOUNT_LIMIT;
    return num;
  },

  // =========================================================================
  // 2. 3階層カテゴリ検索・自動推測・集計ロジック
  // =========================================================================

  /**
   * 大分類ID・中分類ID・小分類IDから表示用名称を解決します。
   */
  findCategoryNames(categories, majorId, mediumId, minorId) {
    if (!Array.isArray(categories)) {
      return { majorName: '未分類', mediumName: '未分類', minorName: '未分類' };
    }
    const maj = categories.find(c => c && c.id === majorId);
    if (!maj) {
      return { majorName: '未分類', mediumName: '未分類', minorName: '未分類' };
    }
    const med = (maj.mediums || []).find(m => m && m.id === mediumId);
    if (!med) {
      return { majorName: maj.name, mediumName: '未分類', minorName: '未分類' };
    }
    const min = (med.minors || []).find(n => n && n.id === minorId);
    return {
      majorName: maj.name,
      mediumName: med.name,
      minorName: min ? min.name : '未分類'
    };
  },

  /**
   * 商品名から大分類・中分類・小分類のIDを自動推測します。
   */
  guessCategoryByProductName(categories, productName) {
    if (!Array.isArray(categories) || categories.length === 0) {
      return { majorId: '', mediumId: '', minorId: '' };
    }
    const name = productName ? String(productName) : '';

    const rules = [
      ['食費', '食料品', '野菜', ['野菜', 'キャベツ', 'トマト', 'きゅうり', '玉ねぎ', 'りんご', 'バナナ', '果物', 'サラダ']],
      ['食費', '食料品', '肉', ['肉', '豚', '牛', '鶏', '魚', '鮭', 'さば', '刺身', 'ハム', 'ソーセージ']],
      ['食費', '食料品', '乳製品', ['牛乳', '卵', 'たまご', '豆腐', '納豆', 'ヨーグルト', 'チーズ']],
      ['食費', '食料品', '米', ['パン', '米', 'おにぎり', 'うどん', 'そば', 'パスタ', '麺']],
      ['食費', '食料品', 'お菓子', ['茶', '水', 'コーヒー', 'ジュース', 'ビール', '酒', '菓子', 'チョコ', 'アイス']],
      ['食費', '食料品', '惣菜', ['弁当', '惣菜', '唐揚げ', 'コロッケ', '冷凍']],
      ['食費', '外食', 'ランチ', ['ランチ', '定食', 'ラーメン', 'カフェ', 'スタバ', 'マック']],
      ['日用品', '消耗品', '洗剤', ['洗剤', 'シャンプー', '石鹸', 'スポンジ', '歯磨き']],
      ['日用品', '消耗品', 'ティッシュ', ['ティッシュ', 'トイレットペーパー', 'キッチンペーパー', 'ゴミ袋']],
      ['医療', '病院', '処方薬', ['薬', 'マスク', '絆創膏', '病院', 'クリニック']]
    ];

    for (const [majKw, medKw, minKw, keywords] of rules) {
      const matched = keywords.some(kw => name.includes(kw));
      if (matched) {
        for (const maj of categories) {
          if (maj.name && maj.name.includes(majKw)) {
            const mediums = maj.mediums || [];
            const med = mediums.find(m => m.name && m.name.includes(medKw)) || mediums[0] || null;
            const minors = med ? (med.minors || []) : [];
            const min = minors.find(n => n.name && n.name.includes(minKw)) || minors[0] || null;
            return {
              majorId: maj.id,
              mediumId: med ? med.id : '',
              minorId: min ? min.id : ''
            };
          }
        }
      }
    }

    const defMaj = categories[0];
    const defMed = (defMaj.mediums && defMaj.mediums.length > 0) ? defMaj.mediums[0] : null;
    const defMin = (defMed && defMed.minors && defMed.minors.length > 0) ? defMed.minors[0] : null;
    return {
      majorId: defMaj.id,
      mediumId: defMed ? defMed.id : '',
      minorId: defMin ? defMin.id : ''
    };
  },

  /**
   * 指定年月 (yyyy-MM) のレシート一覧から、3階層集計・支払方法別集計を実行します。
   */
  buildMonthlySummary(categories, allReceipts, targetMonth) {
    const report = {
      targetMonth,
      totalAmount: 0,
      receiptCount: 0,
      itemCount: 0,
      majorTree: {},
      paymentTotals: {}
    };

    if (Array.isArray(categories)) {
      for (const maj of categories) {
        const majNode = { id: maj.id, name: maj.name, amount: 0, count: 0, children: {} };
        for (const med of (maj.mediums || [])) {
          const medNode = { id: med.id, name: med.name, amount: 0, count: 0, children: {} };
          for (const min of (med.minors || [])) {
            medNode.children[min.id] = { id: min.id, name: min.name, amount: 0, count: 0, children: {} };
          }
          majNode.children[med.id] = medNode;
        }
        report.majorTree[maj.id] = majNode;
      }
    }

    if (!Array.isArray(allReceipts)) return report;

    for (const rec of allReceipts) {
      if (!rec.date || !rec.date.startsWith(targetMonth)) continue;
      report.receiptCount++;
      let recSum = 0;

      for (const itm of (rec.items || [])) {
        const price = Number(itm.price) || 0;
        recSum += price;
        report.totalAmount += price;
        report.itemCount++;

        const names = this.findCategoryNames(categories, itm.majorId, itm.mediumId, itm.minorId);
        const majKey = report.majorTree[itm.majorId] ? itm.majorId : '__uncategorized__';
        if (!report.majorTree[majKey]) {
          report.majorTree[majKey] = { id: majKey, name: names.majorName, amount: 0, count: 0, children: {} };
        }
        const majNode = report.majorTree[majKey];
        majNode.amount += price;
        majNode.count++;

        const medKey = majNode.children[itm.mediumId] ? itm.mediumId : '__uncat_med__';
        if (!majNode.children[medKey]) {
          majNode.children[medKey] = { id: medKey, name: names.mediumName, amount: 0, count: 0, children: {} };
        }
        const medNode = majNode.children[medKey];
        medNode.amount += price;
        medNode.count++;

        const minKey = medNode.children[itm.minorId] ? itm.minorId : '__uncat_min__';
        if (!medNode.children[minKey]) {
          medNode.children[minKey] = { id: minKey, name: names.minorName, amount: 0, count: 0, children: {} };
        }
        const minNode = medNode.children[minKey];
        minNode.amount += price;
        minNode.count++;
      }

      const payKey = (!rec.payment || String(rec.payment).trim() === '') ? '未指定' : rec.payment;
      report.paymentTotals[payKey] = (report.paymentTotals[payKey] || 0) + recSum;
    }

    return report;
  },

  // =========================================================================
  // 3. クレジットカード引落年月＆メイン口座予測残高計算
  // =========================================================================

  /**
   * 支払方法がクレジットカード系かどうかを判定します。
   */
  isCreditCardPayment(paymentName) {
    if (!paymentName) return false;
    const lower = String(paymentName).toLowerCase();
    return lower.includes('クレジット') || lower.includes('カード') || lower.includes('credit');
  },

  /**
   * 購入日とカード締日から、引き落とし予定年月 (yyyy-MM) を算出します。
   */
  calcCardDebitMonth(purchaseDateStr, closingDay = 15) {
    const [y, m, d] = purchaseDateStr.split('-').map(Number);
    const validClosing = Math.min(31, Math.max(1, Number(closingDay) || 15));
    const addMonths = d <= validClosing ? 1 : 2;
    const dt = new Date(y, (m - 1) + addMonths, 1);
    const resY = dt.getFullYear();
    const resM = String(dt.getMonth() + 1).padStart(2, '0');
    return `${resY}-${resM}`;
  },

  /**
   * 基準残高・基準日以降の収入および支出から、現在のメイン口座リアルタイム予測残高を算出します。
   */
  calculateProjectedBankBalance(bank, incomes, receipts) {
    if (!bank) return 0;
    const baseDate = this.sanitizeDate(bank.baseDate, '2000-01-01');

    let incomeAfterBase = 0;
    if (Array.isArray(incomes)) {
      for (const inc of incomes) {
        if (inc.date && inc.date >= baseDate) {
          incomeAfterBase += Number(inc.amount) || 0;
        }
      }
    }

    let expenseAfterBase = 0;
    if (Array.isArray(receipts)) {
      for (const rec of receipts) {
        if (rec.date && rec.date >= baseDate) {
          const recTotal = (rec.items || []).reduce((sum, itm) => sum + (Number(itm.price) || 0), 0);
          expenseAfterBase += recTotal;
        }
      }
    }

    return (Number(bank.baseBalance) || 0) + incomeAfterBase - expenseAfterBase;
  }
};
