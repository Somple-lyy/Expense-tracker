(() => {
  "use strict";

  // 双引擎架构：
  // 1) 直接双击 记账入口.html (无需先开后台服务) 时，内置本地引擎立即可用，数据实时保存在本地 LocalStorage，且纯前端可直接生成标准 .xlsx 银行对账单；
  // 2) 当本地 Python 服务 (127.0.0.1:8765) 开启时，自动双向同步至 data/ledger.db，并在 报表/ 目录自动归档 Excel。
  const API_BASE = window.location.protocol === "file:" ? "http://127.0.0.1:8765" : "";
  const LOCAL_STORAGE_KEY = "personal_monthly_ledger_v1";
  const LANG_STORAGE_KEY = "personal_monthly_ledger_lang_v1";
  const EN_MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  // ==================== 中英文双语词典（默认英文 en） ====================
  const I18N = {
    en: {
      htmlLang: "en",
      pageTitle: "Personal Monthly Reconciliation Ledger",
      brandIconAlt: "Monthly Ledger Icon",
      brandTitle: "Monthly Reconciliation Ledger",
      brandSub: "Monthly Reconciliation · Auto Carry-Forward · Bank-Style Statement",
      langToggleTitle: "切换为中文 (Switch to Chinese)",
      storageConnected: "● Local SQLite DB Connected",
      storageLocal: "● Browser Local Storage (Standalone)",

      monthNavAria: "Statement Month Navigation",
      prevMonthBtn: "◀ Prev",
      prevMonthTitle: "Previous Month",
      selectMonthAria: "Select Month",
      currentMonthBtn: "This Month",
      currentMonthTitle: "Jump to Current Month",
      nextMonthBtn: "Next ▶",
      nextMonthTitle: "Next Month",
      recordedMonthsAria: "Jump to Recorded Month",
      recordedMonthsPlaceholder: "Recorded Months...",

      backupExportBtn: "Backup Data",
      backupExportTitle: "Export local JSON backup file",
      backupImportBtn: "Import Backup",
      backupImportTitle: "Restore data from local JSON backup file",
      exportExcelBtn: "Export Monthly Excel",

      kpiGridAria: "Monthly Reconciliation Overview",
      kpiOpeningLabel: "Opening Balance",
      badgeManual: "Manual Override",
      badgeAuto: "Auto Rollover",
      editOpeningBtn: "✎ Edit Opening",
      resetOpeningBtn: "Restore Rollover",
      resetOpeningTitle: (amt) => `Restore rollover from previous month closing (${amt})`,

      kpiIncomeLabel: "Monthly Income (Credit +)",
      kpiIncomeHint: "Added to monthly closing balance",
      kpiExpenseLabel: "Monthly Expense (Debit -)",
      kpiExpenseHint: "Deducted from monthly closing balance",
      kpiClosingLabel: "Closing Balance",
      netChangeText: (amt) => `Net ${amt}`,
      carryForwardText: (nextMonth) => `Carried to ${nextMonth} opening`,
      jumpNextMonthBtn: "Next Month ▶",

      entryPanelAria: "Quick Entry Panel",
      entryPanelTitle: "Quick Entry",
      entryPanelTag: "Press Enter to Save",
      fieldTypeLabel: "Type",
      txTypeAria: "Transaction Type",
      segExpense: "Expense (-)",
      segIncome: "Income (+)",
      fieldDateLabel: "Date",
      fieldAmountLabel: "Amount (¥)",
      fieldPurposeLabel: "Purpose",
      purposePlaceholder: "e.g., Dining, Rent, Groceries, Salary...",
      chipsCaption: "Frequent (click to fill):",
      submitExpenseBtn: "Add Expense (Enter)",
      submitIncomeBtn: "Add Income (Enter)",

      statementTitle: (m) => `${m} Transaction Statement`,
      statementCountSub: (total, inc, exp) =>
        `${total} ${total === 1 ? "entry" : "entries"} this month (${inc} income, ${exp} expense)`,
      filterGroupAria: "Filter by transaction type",
      filterAll: "All",
      filterExpense: "Expense",
      filterIncome: "Income",
      searchPlaceholder: "Search purpose...",
      searchAria: "Search purpose",

      thSeq: "#",
      thDate: "Date",
      thType: "Type",
      thPurpose: "Purpose",
      thExpense: "Expense (-)",
      thIncome: "Income (+)",
      thBalance: "Balance",
      thActions: "Actions",

      typeOpening: "Opening",
      typeExpense: "Expense",
      typeIncome: "Income",
      openingNoteManual: "Manual opening balance",
      openingNoteAuto: "Carried forward from previous month",
      actionEditOpening: "Edit",
      actionEdit: "Edit",
      actionDel: "Delete",
      actionConfirmDel: "Confirm?",
      emptyMonthMsg: "No transactions recorded this month yet. Add your first entry on the left.",
      emptyFilterMsg: "No transactions match the current filter.",
      tableFootLabel: (nextMonth) => `Closing Total (Auto carried forward to ${nextMonth} opening)`,

      summaryTitle: "Monthly Summary by Purpose",
      summaryTag: "Included at bottom of Excel report",
      summaryEmptyAll: "No income or expense data this month. Entries will automatically be grouped by purpose here.",
      summaryColExpense: "Expenses by Purpose",
      summaryColIncome: "Income by Purpose",
      summaryColTotal: (amt) => `Total ${amt}`,
      summaryEmptyExpense: "No expense entries this month",
      summaryEmptyIncome: "No income entries this month",
      summaryItemMeta: (cnt, pct) => `${cnt} ${cnt === 1 ? "entry" : "entries"} · ${pct}%`,

      closeAria: "Close",
      openingModalTitle: (m) => `Set ${m} Opening Balance`,
      openingModalHint:
        'Once set, the closing balance is automatically calculated as "Opening + Income - Expense" and carried forward to next month.',
      openingModalInputLabel: "Opening Balance (¥)",
      openingPrevRef: (amt) => `Previous month auto-rollover reference: ${amt}`,
      cancelBtn: "Cancel",
      saveOpeningBtn: "Save Opening Balance",

      editModalTitle: "Edit Transaction",
      saveEditBtn: "Save Changes",

      errEnterAmount: "Please enter an amount",
      errInvalidAmount: "Invalid amount format (up to 2 decimal places, e.g. 128.50)",
      errAmountPositive: "Transaction amount must be greater than 0",
      errEnterPurpose: "Please enter a purpose",
      errTxNotFound: "Transaction record not found",
      errFillRequired: "Please fill in date, amount, and purpose",
      errBackupStructure: "Invalid backup file structure",
      errRequestFailed: (status) => `Request failed (${status})`,

      toastOpeningSaved: (m) => `${m} opening balance saved`,
      toastOpeningReset: "Restored automatic rollover from previous month",
      toastTxAdded: (m, typeWord, amt, purpose) => `Added to ${m}: ${typeWord} ¥${amt} (${purpose})`,
      toastTxDeleted: "Transaction deleted",
      toastTxUpdated: "Changes saved",
      toastBackupExported: "Exported local JSON backup file",
      toastBackupRestored: "Backup data restored successfully",
      toastImportFailed: (msg) => `Import failed: ${msg}`,
      toastExcelArchived: (path) => `Archived to ${path} and downloading`,
      toastExcelDownloaded: (name) => `Generated and downloaded ${name}`,
      backupFilePrefix: "ledger_backup",
    },
    zh: {
      htmlLang: "zh-CN",
      pageTitle: "个人月度收支对账账本",
      brandIconAlt: "月度账本图标",
      brandTitle: "月度收支对账账本",
      brandSub: "按月独立对账 · 月末余额自动结转下月初 · 银行式对账单",
      langToggleTitle: "Switch to English (切换为英文)",
      storageConnected: "● 本地 SQLite 数据库已连接",
      storageLocal: "● 网页本地存储已启用（直开模式）",

      monthNavAria: "账期月份切换",
      prevMonthBtn: "◀ 上月",
      prevMonthTitle: "上个月",
      selectMonthAria: "选择月份",
      currentMonthBtn: "本月",
      currentMonthTitle: "跳回当前自然月",
      nextMonthBtn: "下月 ▶",
      nextMonthTitle: "下个月",
      recordedMonthsAria: "历史账期快速跳转",
      recordedMonthsPlaceholder: "已记账月份...",

      backupExportBtn: "备份数据",
      backupExportTitle: "导出本地 JSON 数据备份文件",
      backupImportBtn: "导入备份",
      backupImportTitle: "从本地 JSON 备份文件恢复数据",
      exportExcelBtn: "导出本月 Excel 对账单",

      kpiGridAria: "本月对账概览",
      kpiOpeningLabel: "月初余额（期初）",
      badgeManual: "手动设定",
      badgeAuto: "自动结转上月",
      editOpeningBtn: "✎ 修改月初余额",
      resetOpeningBtn: "恢复继承上月",
      resetOpeningTitle: (amt) => `恢复继承上月期末余额 (${amt})`,

      kpiIncomeLabel: "本月总收入（贷方 +）",
      kpiIncomeHint: "计入当月期末余额增加项",
      kpiExpenseLabel: "本月总支出（借方 -）",
      kpiExpenseHint: "计入当月期末余额扣减项",
      kpiClosingLabel: "月末余额（期末结余）",
      netChangeText: (amt) => `净收支 ${amt}`,
      carryForwardText: (nextMonth) => `自动作为 ${nextMonth}初余额`,
      jumpNextMonthBtn: "查看下月 ▶",

      entryPanelAria: "快速记账小窗口",
      entryPanelTitle: "快速记账小窗口",
      entryPanelTag: "回车连续录入",
      fieldTypeLabel: "项目类型",
      txTypeAria: "收支类型",
      segExpense: "支出 (-)",
      segIncome: "收入 (+)",
      fieldDateLabel: "账单日期",
      fieldAmountLabel: "账单金额（元）",
      fieldPurposeLabel: "用途",
      purposePlaceholder: "自由输入，如：餐饮、房租、超市、工资...",
      chipsCaption: "历史常用（点击快填）：",
      submitExpenseBtn: "记入支出账单 (Enter)",
      submitIncomeBtn: "记入收入账单 (Enter)",

      statementTitle: (m) => `${m} 收支对账流水单`,
      statementCountSub: (total, inc, exp) => `本月共 ${total} 笔账单（收入 ${inc} 笔，支出 ${exp} 笔）`,
      filterGroupAria: "按收支类型过滤",
      filterAll: "全部",
      filterExpense: "仅支出",
      filterIncome: "仅收入",
      searchPlaceholder: "搜索用途...",
      searchAria: "搜索用途",

      thSeq: "序号",
      thDate: "日期",
      thType: "类型",
      thPurpose: "用途",
      thExpense: "支出金额 (-)",
      thIncome: "收入金额 (+)",
      thBalance: "实时余额",
      thActions: "操作",

      typeOpening: "期初余额",
      typeExpense: "支出",
      typeIncome: "收入",
      openingNoteManual: "手动设定月初余额",
      openingNoteAuto: "上月月末自动结转",
      actionEditOpening: "修改期初",
      actionEdit: "编辑",
      actionDel: "删除",
      actionConfirmDel: "确认删?",
      emptyMonthMsg: "本月还没有记账记录，在左侧小窗口输入第一笔账单吧",
      emptyFilterMsg: "没有符合当前筛选条件的账单记录",
      tableFootLabel: (nextMonth) => `月末结余合计（自动结转为 ${nextMonth}初余额）`,

      summaryTitle: "本月按【用途】分类汇总",
      summaryTag: "同步写入 Excel 报表底部",
      summaryEmptyAll: "本月暂无收支数据，录入账单后将自动按“用途”生成分类汇总与占比",
      summaryColExpense: "支出用途分类",
      summaryColIncome: "收入用途分类",
      summaryColTotal: (amt) => `共 ${amt}`,
      summaryEmptyExpense: "本月无支出记录",
      summaryEmptyIncome: "本月无收入记录",
      summaryItemMeta: (cnt, pct) => `${cnt} 笔 · ${pct}%`,

      closeAria: "关闭",
      openingModalTitle: (m) => `设置 ${m} 月初余额`,
      openingModalHint:
        "设置当月期初余额后，系统将按「月初余额 + 本月收入 - 本月支出」自动计算月末余额并结转至下月。",
      openingModalInputLabel: "月初余额（元）",
      openingPrevRef: (amt) => `上月期末自然结转参考值：${amt}`,
      cancelBtn: "取消",
      saveOpeningBtn: "保存月初余额",

      editModalTitle: "修改账单记录",
      saveEditBtn: "保存修改",

      errEnterAmount: "请输入金额",
      errInvalidAmount: "金额格式不正确（最多保留两位小数，如 128.50）",
      errAmountPositive: "单笔账单金额必须大于 0",
      errEnterPurpose: "请输入账单用途",
      errTxNotFound: "未找到该笔账单记录",
      errFillRequired: "请完整填写日期、金额与用途",
      errBackupStructure: "备份文件结构不正确",
      errRequestFailed: (status) => `请求失败 (${status})`,

      toastOpeningSaved: (m) => `${m} 月初余额已保存`,
      toastOpeningReset: "已恢复自动继承上月月末余额",
      toastTxAdded: (m, typeWord, amt, purpose) => `已记入 ${m}：${typeWord} ¥${amt}（${purpose}）`,
      toastTxDeleted: "已删除该笔账单记录",
      toastTxUpdated: "账单修改已保存",
      toastBackupExported: "已导出本地 JSON 数据备份文件",
      toastBackupRestored: "已成功恢复备份数据",
      toastImportFailed: (msg) => `导入失败：${msg}`,
      toastExcelArchived: (path) => `已归档至 ${path} 并开始下载`,
      toastExcelDownloaded: (name) => `已生成并下载 ${name}`,
      backupFilePrefix: "记账本本地备份",
    },
  };

  function loadSavedLang() {
    try {
      const saved = localStorage.getItem(LANG_STORAGE_KEY);
      if (saved === "zh" || saved === "en") return saved;
    } catch (_) {
      // 忽略本地存储读取异常，默认英文
    }
    return "en";
  }

  function saveLang(lang) {
    try {
      localStorage.setItem(LANG_STORAGE_KEY, lang);
    } catch (_) {
      // 忽略隐私模式限制
    }
  }

  function getDict(lang) {
    return I18N[lang || state.lang] || I18N.en;
  }

  function translateServerError(msg) {
    const raw = String(msg || "");
    if (state.lang !== "en" || !raw) return raw;
    const exactMap = {
      请输入金额: "Please enter an amount",
      金额数值无效: "Invalid amount value",
      "金额最多精确到小数点后两位（分）": "Amount can have at most 2 decimal places",
      "单笔账单金额必须大于 0": "Transaction amount must be greater than 0",
      "账单金额必须大于 0": "Transaction amount must be greater than 0",
      请输入账单用途: "Please enter a purpose",
      账单用途不能为空: "Please enter a purpose",
      "用途说明请控制在 60 个字符以内": "Purpose must be 60 characters or fewer",
      "收支类型必须为支出（expense）或收入（income）": "Transaction type must be expense or income",
      "请求 JSON 格式错误": "Invalid JSON format in request",
      "请求体必须为 JSON 对象": "Request body must be a JSON object",
      "缺少有效的 snapshot 数据": "Missing valid snapshot data",
    };
    if (exactMap[raw]) return exactMap[raw];
    if (raw.startsWith("月份格式不正确")) return "Invalid month format (expected YYYY-MM)";
    if (raw.startsWith("日期格式不正确")) return "Invalid date format (expected YYYY-MM-DD)";
    if (raw.startsWith("金额格式无效")) return "Invalid amount format";
    if (raw.startsWith("未找到编号为")) return "Transaction record not found";
    if (raw.startsWith("无效的收支类型")) return "Invalid transaction type";
    if (raw.startsWith("服务器内部错误：")) return `Internal server error: ${raw.slice(8)}`;
    return raw;
  }

  // ==================== 日期与金额精确工具（整数分运算） ====================
  function getNowStr() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const d = String(now.getDate()).padStart(2, "0");
    const hh = String(now.getHours()).padStart(2, "0");
    const mm = String(now.getMinutes()).padStart(2, "0");
    const ss = String(now.getSeconds()).padStart(2, "0");
    return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  }

  function getTodayStr() {
    return getNowStr().slice(0, 10);
  }

  function getCurrentMonthStr() {
    return getTodayStr().slice(0, 7);
  }

  function shiftMonth(monthStr, delta) {
    const [y, m] = monthStr.split("-").map(Number);
    const date = new Date(y, m - 1 + delta, 1);
    return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
  }

  function formatMonth(monthStr, lang) {
    const activeLang = lang || state.lang;
    const [y, m] = monthStr.split("-");
    if (activeLang === "zh") {
      return `${y}年${m}月`;
    }
    const idx = Math.max(0, Math.min(11, parseInt(m, 10) - 1));
    return `${EN_MONTH_NAMES[idx]} ${y}`;
  }

  function formatEntryCount(count, lang) {
    const activeLang = lang || state.lang;
    if (activeLang === "zh") return `${count} 笔`;
    return `${count} ${count === 1 ? "entry" : "entries"}`;
  }

  function parseYuanToCents(raw, allowZeroOrNegative = false) {
    const dict = getDict();
    const cleaned = String(raw === undefined || raw === null ? "" : raw)
      .trim()
      .replace(/[,，¥￥\s]/g, "");
    if (!cleaned) {
      throw new Error(dict.errEnterAmount);
    }
    if (!/^[+-]?\d+(\.\d{1,2})?$/.test(cleaned)) {
      throw new Error(dict.errInvalidAmount);
    }
    const negative = cleaned.startsWith("-");
    const unsigned = cleaned.replace(/^[+-]/, "");
    const parts = unsigned.split(".");
    const intPart = parseInt(parts[0] || "0", 10);
    const decPart = parseInt((parts[1] || "").padEnd(2, "0"), 10);
    const cents = (negative ? -1 : 1) * (intPart * 100 + decPart);
    if (!allowZeroOrNegative && cents <= 0) {
      throw new Error(dict.errAmountPositive);
    }
    return cents;
  }

  function centsToYuan(cents) {
    return Math.round(cents) / 100;
  }

  function centsToYuanStr(cents) {
    const sign = cents < 0 ? "-" : "";
    const abs = Math.abs(Math.round(cents));
    const yuan = Math.floor(abs / 100);
    const fen = String(abs % 100).padStart(2, "0");
    return `${sign}${yuan}.${fen}`;
  }

  function formatCurrency(yuanNum, withPlusSign = false) {
    const num = Number(yuanNum || 0);
    const absFormatted = Math.abs(num).toLocaleString("zh-CN", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });
    if (num < 0) return `-¥${absFormatted}`;
    if (withPlusSign && num > 0) return `+¥${absFormatted}`;
    return `¥${absFormatted}`;
  }

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  // ==================== 内置本地账本存储与跨月结算引擎 ====================
  function loadLocalStore() {
    try {
      const raw = localStorage.getItem(LOCAL_STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.overrides) && Array.isArray(parsed.transactions)) {
          return {
            overrides: parsed.overrides,
            transactions: parsed.transactions,
            nextId: Number(parsed.nextId) || (parsed.transactions.reduce((m, t) => Math.max(m, t.id || 0), 0) + 1),
            dirty: Boolean(parsed.dirty),
          };
        }
      }
    } catch (_) {
      // 忽略损坏缓存，初始化空账本
    }
    return { overrides: [], transactions: [], nextId: 1, dirty: false };
  }

  function saveLocalStore(store) {
    try {
      localStorage.setItem(LOCAL_STORAGE_KEY, JSON.stringify(store));
    } catch (_) {
      // 忽略隐私模式配额限制
    }
  }

  function saveServerSnapshotToLocal(snapshot) {
    if (!snapshot) return;
    const maxId = (snapshot.transactions || []).reduce((m, t) => Math.max(m, Number(t.id) || 0), 0);
    saveLocalStore({
      overrides: snapshot.overrides || [],
      transactions: snapshot.transactions || [],
      nextId: maxId + 1,
      dirty: false,
    });
  }

  function computeLocalPayload(store, targetMonth) {
    const sortedOverrides = [...store.overrides].sort((a, b) => a.month.localeCompare(b.month));
    let anchor = null;
    for (const ov of sortedOverrides) {
      if (ov.month < targetMonth) anchor = ov;
    }

    let prevClosingCents = 0;
    if (anchor) {
      prevClosingCents = Number(anchor.opening_balance_cents);
      for (const tx of store.transactions) {
        if (tx.month >= anchor.month && tx.month < targetMonth) {
          prevClosingCents += tx.tx_type === "income" ? tx.amount_cents : -tx.amount_cents;
        }
      }
    } else {
      for (const tx of store.transactions) {
        if (tx.month < targetMonth) {
          prevClosingCents += tx.tx_type === "income" ? tx.amount_cents : -tx.amount_cents;
        }
      }
    }

    const currentOv = sortedOverrides.find((ov) => ov.month === targetMonth);
    const isManual = Boolean(currentOv);
    const openingCents = isManual ? Number(currentOv.opening_balance_cents) : prevClosingCents;

    const monthTxs = store.transactions
      .filter((tx) => tx.month === targetMonth)
      .sort((a, b) => (a.tx_date === b.tx_date ? a.id - b.id : a.tx_date.localeCompare(b.tx_date)));

    let runningCents = openingCents;
    let totalIncomeCents = 0;
    let incomeCount = 0;
    let totalExpenseCents = 0;
    let expenseCount = 0;
    const grouped = new Map();

    const txList = monthTxs.map((tx, idx) => {
      const amt = Number(tx.amount_cents);
      if (tx.tx_type === "income") {
        runningCents += amt;
        totalIncomeCents += amt;
        incomeCount += 1;
      } else {
        runningCents -= amt;
        totalExpenseCents += amt;
        expenseCount += 1;
      }

      const key = `${tx.tx_type}::${tx.purpose}`;
      if (!grouped.has(key)) {
        grouped.set(key, {
          tx_type: tx.tx_type,
          tx_type_label: tx.tx_type === "income" ? "收入" : "支出",
          purpose: tx.purpose,
          count: 0,
          total_cents: 0,
        });
      }
      const g = grouped.get(key);
      g.count += 1;
      g.total_cents += amt;

      return {
        seq: idx + 1,
        id: tx.id,
        tx_date: tx.tx_date,
        month: tx.month,
        tx_type: tx.tx_type,
        tx_type_label: tx.tx_type === "income" ? "收入" : "支出",
        amount_cents: amt,
        amount: centsToYuan(amt),
        amount_str: centsToYuanStr(amt),
        purpose: tx.purpose,
        running_balance_cents: runningCents,
        running_balance: centsToYuan(runningCents),
        running_balance_str: centsToYuanStr(runningCents),
        created_at: tx.created_at,
      };
    });

    const netChangeCents = totalIncomeCents - totalExpenseCents;
    const closingCents = openingCents + netChangeCents;

    const purposeSummary = [...grouped.values()]
      .sort((a, b) => {
        if (a.tx_type !== b.tx_type) return a.tx_type === "expense" ? -1 : 1;
        if (b.total_cents !== a.total_cents) return b.total_cents - a.total_cents;
        return a.purpose.localeCompare(b.purpose);
      })
      .map((item) => {
        const typeTotal = item.tx_type === "expense" ? totalExpenseCents : totalIncomeCents;
        const pct = typeTotal > 0 ? Math.round((item.total_cents * 10000) / typeTotal) / 100 : 0;
        return {
          ...item,
          total: centsToYuan(item.total_cents),
          total_str: centsToYuanStr(item.total_cents),
          percentage: pct,
        };
      });

    // 历史用途频次统计
    const suggestionMap = new Map();
    for (const tx of store.transactions) {
      const k = `${tx.tx_type}::${tx.purpose}`;
      if (!suggestionMap.has(k)) {
        suggestionMap.set(k, { purpose: tx.purpose, tx_type: tx.tx_type, use_count: 0, last_id: 0 });
      }
      const s = suggestionMap.get(k);
      s.use_count += 1;
      s.last_id = Math.max(s.last_id, tx.id);
    }
    const purposeSuggestions = [...suggestionMap.values()].sort((a, b) =>
      b.use_count !== a.use_count ? b.use_count - a.use_count : b.last_id - a.last_id
    );

    const monthSet = new Set();
    store.transactions.forEach((t) => monthSet.add(t.month));
    store.overrides.forEach((o) => monthSet.add(o.month));
    const recordedMonths = [...monthSet].sort().reverse();

    return {
      ok: true,
      statement: {
        month: targetMonth,
        next_month: shiftMonth(targetMonth, 1),
        opening_balance_cents: openingCents,
        opening_balance: centsToYuan(openingCents),
        opening_balance_str: centsToYuanStr(openingCents),
        is_opening_manual: isManual,
        prev_closing_balance_cents: prevClosingCents,
        prev_closing_balance: centsToYuan(prevClosingCents),
        prev_closing_balance_str: centsToYuanStr(prevClosingCents),
        total_income_cents: totalIncomeCents,
        total_income: centsToYuan(totalIncomeCents),
        total_income_str: centsToYuanStr(totalIncomeCents),
        income_count: incomeCount,
        total_expense_cents: totalExpenseCents,
        total_expense: centsToYuan(totalExpenseCents),
        total_expense_str: centsToYuanStr(totalExpenseCents),
        expense_count: expenseCount,
        net_change_cents: netChangeCents,
        net_change: centsToYuan(netChangeCents),
        net_change_str: centsToYuanStr(netChangeCents),
        closing_balance_cents: closingCents,
        closing_balance: centsToYuan(closingCents),
        closing_balance_str: centsToYuanStr(closingCents),
        transaction_count: txList.length,
        transactions: txList,
        purpose_summary: purposeSummary,
      },
      purpose_suggestions: purposeSuggestions,
      recorded_months: recordedMonths,
    };
  }

  // ==================== 纯前端标准 .xlsx 银行对账单生成器（零外部依赖） ====================
  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32Bytes(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  function buildStoreZipBlob(files) {
    const encoder = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const file of files) {
      const nameBytes = encoder.encode(file.name);
      const dataBytes = typeof file.content === "string" ? encoder.encode(file.content) : file.content;
      const crc = crc32Bytes(dataBytes);
      const size = dataBytes.length;

      const localHeader = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(localHeader.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true); // UTF-8 文件名标志
      lv.setUint16(8, 0, true); // STORE 无压缩
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0x21, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, size, true);
      lv.setUint32(22, size, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      localHeader.set(nameBytes, 30);

      localParts.push(localHeader, dataBytes);

      const centralHeader = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(centralHeader.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0x21, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, size, true);
      cv.setUint32(24, size, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      centralHeader.set(nameBytes, 46);

      centralParts.push(centralHeader);
      offset += localHeader.length + size;
    }

    const centralSize = centralParts.reduce((acc, p) => acc + p.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(8, files.length, true);
    ev.setUint16(10, files.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);

    return new Blob([...localParts, ...centralParts, eocd], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    });
  }

  function xmlEsc(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function colLetter(colIdx) {
    return String.fromCharCode(65 + colIdx);
  }

  function generateLocalExcelBlob(st, lang = "en") {
    const isEn = lang === "en";
    const [year, mon] = st.month.split("-");
    const [ny, nm] = st.next_month.split("-");
    const monthEn = formatMonth(st.month, "en");
    const nextMonthEn = formatMonth(st.next_month, "en");
    const sheetName = isEn ? `${year}-${mon} Statement` : `${year}年${mon}月对账单`;
    const generatedAt = getNowStr();
    const openingSource = isEn
      ? st.is_opening_manual
        ? "Manual Opening Balance"
        : "Auto Rollover from Prev Month"
      : st.is_opening_manual
        ? "手动设定月初余额"
        : "自动结转上月月末余额";

    // 样式索引定义 (与 styles.xml cellXfs 严格一一对应):
    // 0: 默认
    // 1: 顶部大标题 (深蓝底白字 15pt 居中)
    // 2: 元信息左对齐 (浅灰底小字)
    // 3: 元信息右对齐
    // 4: KPI 标签格 (浅灰底加粗带边框)
    // 5: KPI 普通金额 (白底加粗货币)
    // 6: KPI 期末高亮金额 (浅蓝底深蓝加粗货币)
    // 7: KPI 收入金额 (绿字加粗货币)
    // 8: KPI 支出金额 (红字加粗货币)
    // 9: 分区横幅标题 (灰蓝底左对齐加粗)
    // 10: 表头居中 (深蓝底白字)
    // 11: 表头左对齐
    // 12: 表头右对齐
    // 13: 数据居中
    // 14: 数据左对齐
    // 15: 数据支出类型 (红字居中加粗)
    // 16: 数据收入类型 (绿字居中加粗)
    // 17: 数据支出金额 (红字货币)
    // 18: 数据收入金额 (绿字货币)
    // 19: 数据实时余额 (黑字加粗货币)
    // 20: 期初行居中 (浅黄底)
    // 21: 期初行左对齐 (浅黄底)
    // 22: 期初行实时余额 (浅黄底加粗货币)
    // 23: 合计行标签 (灰底加粗)
    // 24: 合计行支出 (灰底红字加粗货币)
    // 25: 合计行收入 (灰底绿字加粗货币)
    // 26: 合计行期末余额 (蓝底深蓝加粗货币)
    // 27: 占比百分比 (0.00%)

    const rowsXml = [];
    const merges = [];

    function makeStrCell(r1, c0, text, styleIdx) {
      const ref = `${colLetter(c0)}${r1}`;
      return `<c r="${ref}" s="${styleIdx}" t="inlineStr"><is><t xml:space="preserve">${xmlEsc(text)}</t></is></c>`;
    }
    function makeNumCell(r1, c0, val, styleIdx) {
      const ref = `${colLetter(c0)}${r1}`;
      return `<c r="${ref}" s="${styleIdx}"><v>${Number(val)}</v></c>`;
    }
    function makeBlankCell(r1, c0, styleIdx) {
      const ref = `${colLetter(c0)}${r1}`;
      return `<c r="${ref}" s="${styleIdx}"/>`;
    }
    function makeFormulaCell(r1, c0, formulaNoEq, cachedVal, styleIdx) {
      const ref = `${colLetter(c0)}${r1}`;
      return `<c r="${ref}" s="${styleIdx}"><f>${xmlEsc(formulaNoEq)}</f><v>${Number(cachedVal)}</v></c>`;
    }
    function addMergedRow(r1, cStart, cEnd, firstCellXml, styleIdx) {
      const cells = [firstCellXml];
      for (let c = cStart + 1; c <= cEnd; c++) {
        cells.push(makeBlankCell(r1, c, styleIdx));
      }
      merges.push(`${colLetter(cStart)}${r1}:${colLetter(cEnd)}${r1}`);
      return cells.join("");
    }

    // Row 1: 标题
    const titleStr = isEn
      ? `${monthEn} Monthly Reconciliation Statement`
      : `${year}年${mon}月 月度收支对账单`;
    rowsXml.push(
      `<row r="1" ht="34" customHeight="1">${addMergedRow(
        1,
        0,
        6,
        makeStrCell(1, 0, titleStr, 1),
        1
      )}</row>`
    );

    // Row 2: 账本信息与生成时间
    const metaLeftStr = isEn
      ? ` Ledger: Personal General Ledger (CNY ¥) | Opening Source: ${openingSource}`
      : ` 账本：个人总账本（人民币 ¥） | 期初来源：${openingSource}`;
    const metaRightStr = isEn ? `Generated: ${generatedAt} ` : `生成时间：${generatedAt} `;
    rowsXml.push(
      `<row r="2" ht="20" customHeight="1">${addMergedRow(2, 0, 3, makeStrCell(2, 0, metaLeftStr, 2), 2) +
      addMergedRow(2, 4, 6, makeStrCell(2, 4, metaRightStr, 3), 3)
      }</row>`
    );

    // Row 4 & Row 5: 2x2 对账摘要框
    const incUnit = st.income_count === 1 ? "entry" : "entries";
    const expUnit = st.expense_count === 1 ? "entry" : "entries";
    rowsXml.push(
      `<row r="4" ht="25" customHeight="1">${addMergedRow(
        4,
        0,
        1,
        makeStrCell(4, 0, isEn ? " Opening Balance" : " 期初余额（月初余额）", 4),
        4
      ) +
      addMergedRow(4, 2, 3, makeNumCell(4, 2, st.opening_balance, 5), 5) +
      addMergedRow(
        4,
        4,
        5,
        makeStrCell(
          4,
          4,
          isEn ? ` Closing Balance (To ${nextMonthEn})` : ` 期末余额（结转 ${ny}年${nm}月初）`,
          4
        ),
        4
      ) +
      makeNumCell(4, 6, st.closing_balance, 6)
      }</row>`
    );
    rowsXml.push(
      `<row r="5" ht="25" customHeight="1">${addMergedRow(
        5,
        0,
        1,
        makeStrCell(
          5,
          0,
          isEn
            ? ` Monthly Income (${st.income_count} ${incUnit})`
            : ` 本月总收入（共 ${st.income_count} 笔）`,
          4
        ),
        4
      ) +
      addMergedRow(5, 2, 3, makeNumCell(5, 2, st.total_income, 7), 7) +
      addMergedRow(
        5,
        4,
        5,
        makeStrCell(
          5,
          4,
          isEn
            ? ` Monthly Expense (${st.expense_count} ${expUnit})`
            : ` 本月总支出（共 ${st.expense_count} 笔）`,
          4
        ),
        4
      ) +
      makeNumCell(5, 6, st.total_expense, 8)
      }</row>`
    );

    // Row 7: 分区一标题
    rowsXml.push(
      `<row r="7" ht="24" customHeight="1">${addMergedRow(
        7,
        0,
        6,
        makeStrCell(
          7,
          0,
          isEn
            ? " 1. Chronological Transaction Details"
            : " 一、本月逐笔收支流水明细（按日期顺序排列）",
          9
        ),
        9
      )}</row>`
    );

    // Row 8: 表头
    rowsXml.push(
      `<row r="8" ht="24" customHeight="1">${[
        makeStrCell(8, 0, isEn ? "#" : "序号", 10),
        makeStrCell(8, 1, isEn ? "Date" : "交易日期", 10),
        makeStrCell(8, 2, isEn ? "Type" : "收支类型", 10),
        makeStrCell(8, 3, isEn ? "Purpose" : "用途", 11),
        makeStrCell(8, 4, isEn ? "Expense (-)" : "支出金额 (-)", 12),
        makeStrCell(8, 5, isEn ? "Income (+)" : "收入金额 (+)", 12),
        makeStrCell(8, 6, isEn ? "Balance" : "实时余额", 12),
      ].join("")}</row>`
    );

    // Row 9: 期初余额基准行
    let r = 9;
    rowsXml.push(
      `<row r="${r}" ht="22" customHeight="1">${[
        makeStrCell(r, 0, "-", 20),
        makeStrCell(r, 1, `${st.month}-01`, 20),
        makeStrCell(r, 2, isEn ? "Opening" : "期初余额", 20),
        makeStrCell(r, 3, openingSource, 21),
        makeBlankCell(r, 4, 22),
        makeBlankCell(r, 5, 22),
        makeNumCell(r, 6, st.opening_balance, 22),
      ].join("")}</row>`
    );

    const expLabel = isEn ? "Expense" : "支出";
    const incLabel = isEn ? "Income" : "收入";

    if (st.transactions.length > 0) {
      const firstTxRow = r + 1;
      for (const tx of st.transactions) {
        r += 1;
        const isExp = tx.tx_type === "expense";
        rowsXml.push(
          `<row r="${r}" ht="22" customHeight="1">${[
            makeNumCell(r, 0, tx.seq, 13),
            makeStrCell(r, 1, tx.tx_date, 13),
            makeStrCell(r, 2, isExp ? expLabel : incLabel, isExp ? 15 : 16),
            makeStrCell(r, 3, tx.purpose, 14),
            isExp ? makeNumCell(r, 4, tx.amount, 17) : makeBlankCell(r, 4, 17),
            !isExp ? makeNumCell(r, 5, tx.amount, 18) : makeBlankCell(r, 5, 18),
            makeFormulaCell(r, 6, `G${r - 1}-E${r}+F${r}`, tx.running_balance, 19),
          ].join("")}</row>`
        );
      }
      const lastTxRow = r;
      r += 1;
      const totalUnit = st.transactions.length === 1 ? "entry" : "entries";
      const sumText = isEn
        ? ` Monthly Total (${st.transactions.length} ${totalUnit}: ${st.income_count} income, ${st.expense_count} expense)`
        : ` 本月流水合计（共 ${st.transactions.length} 笔：收入 ${st.income_count} 笔，支出 ${st.expense_count} 笔）`;
      rowsXml.push(
        `<row r="${r}" ht="25" customHeight="1">${addMergedRow(r, 0, 3, makeStrCell(r, 0, sumText, 23), 23) +
        makeFormulaCell(r, 4, `SUM(E${firstTxRow}:E${lastTxRow})`, st.total_expense, 24) +
        makeFormulaCell(r, 5, `SUM(F${firstTxRow}:F${lastTxRow})`, st.total_income, 25) +
        makeFormulaCell(r, 6, `G${lastTxRow}`, st.closing_balance, 26)
        }</row>`
      );
    } else {
      const openRow = r;
      r += 1;
      rowsXml.push(
        `<row r="${r}" ht="24" customHeight="1">${addMergedRow(
          r,
          0,
          6,
          makeStrCell(r, 0, isEn ? "No transactions recorded this month" : "本月暂无收支流水记录", 13),
          13
        )}</row>`
      );
      r += 1;
      rowsXml.push(
        `<row r="${r}" ht="25" customHeight="1">${addMergedRow(
          r,
          0,
          3,
          makeStrCell(r, 0, isEn ? " Monthly Total (0 entries)" : " 本月流水合计（共 0 笔）", 23),
          23
        ) +
        makeNumCell(r, 4, 0, 24) +
        makeNumCell(r, 5, 0, 25) +
        makeFormulaCell(r, 6, `G${openRow}`, st.closing_balance, 26)
        }</row>`
      );
    }

    // 分区二：底部用途分类汇总表
    r += 2;
    rowsXml.push(
      `<row r="${r}" ht="24" customHeight="1">${addMergedRow(
        r,
        0,
        6,
        makeStrCell(r, 0, isEn ? " 2. Monthly Summary by Purpose" : " 二、本月按【用途】分类汇总明细", 9),
        9
      )}</row>`
    );
    r += 1;
    rowsXml.push(
      `<row r="${r}" ht="24" customHeight="1">${[
        makeStrCell(r, 0, isEn ? "#" : "序号", 10),
        makeStrCell(r, 1, isEn ? "Type" : "收支类型", 10),
        makeStrCell(r, 2, isEn ? "Count" : "笔数", 10),
        makeStrCell(r, 3, isEn ? "Purpose" : "用途", 11),
        makeStrCell(r, 4, isEn ? "Expense Total (-)" : "支出汇总 (-)", 12),
        makeStrCell(r, 5, isEn ? "Income Total (+)" : "收入汇总 (+)", 12),
        makeStrCell(r, 6, isEn ? "Share of Type" : "占同类总额比例", 12),
      ].join("")}</row>`
    );

    if (st.purpose_summary.length > 0) {
      st.purpose_summary.forEach((item, idx) => {
        r += 1;
        const isExp = item.tx_type === "expense";
        rowsXml.push(
          `<row r="${r}" ht="22" customHeight="1">${[
            makeNumCell(r, 0, idx + 1, 13),
            makeStrCell(r, 1, isExp ? expLabel : incLabel, isExp ? 15 : 16),
            makeNumCell(r, 2, item.count, 13),
            makeStrCell(r, 3, item.purpose, 14),
            isExp ? makeNumCell(r, 4, item.total, 17) : makeBlankCell(r, 4, 17),
            !isExp ? makeNumCell(r, 5, item.total, 18) : makeBlankCell(r, 5, 18),
            makeNumCell(r, 6, item.percentage / 100, 27),
          ].join("")}</row>`
        );
      });
    } else {
      r += 1;
      rowsXml.push(
        `<row r="${r}" ht="24" customHeight="1">${addMergedRow(
          r,
          0,
          6,
          makeStrCell(r, 0, isEn ? "No category summary data this month" : "本月暂无用途分类统计数据", 13),
          13
        )}</row>`
      );
    }

    const mergeXml = merges.length
      ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>`
      : "";

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <cols>
    <col min="1" max="1" width="9" customWidth="1"/>
    <col min="2" max="2" width="15" customWidth="1"/>
    <col min="3" max="3" width="12" customWidth="1"/>
    <col min="4" max="4" width="28" customWidth="1"/>
    <col min="5" max="5" width="17" customWidth="1"/>
    <col min="6" max="6" width="17" customWidth="1"/>
    <col min="7" max="7" width="19" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml.join("")}</sheetData>
  ${mergeXml}
  <pageMargins left="0.45" right="0.45" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>
</worksheet>`;

    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="&quot;¥&quot;#,##0.00;-&quot;¥&quot;#,##0.00;&quot;¥&quot;0.00"/>
    <numFmt numFmtId="165" formatCode="0.00%"/>
  </numFmts>
  <fonts count="10">
    <font><sz val="10"/><color rgb="FF0F172A"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="16"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/></font>
    <font><sz val="9"/><color rgb="FF475569"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="10"/><color rgb="FF1E293B"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="12"/><color rgb="FF0F172A"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="12"/><color rgb="FF1B365D"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="10"/><color rgb="FF047857"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="10"/><color rgb="FFB91C1C"/><name val="Microsoft YaHei"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Microsoft YaHei"/></font>
    <font><sz val="10"/><color rgb="FF334155"/><name val="Microsoft YaHei"/></font>
  </fonts>
  <fills count="9">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1B365D"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF2C4C7E"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEFCE8"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="28">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="7" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="9" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="6" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="7" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="9" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="3" fillId="8" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="7" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="165" fontId="9" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
</styleSheet>`;

    const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`;

    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

    const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="${xmlEsc(sheetName)}" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`;

    const workbookRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

    return buildStoreZipBlob([
      { name: "[Content_Types].xml", content: contentTypesXml },
      { name: "_rels/.rels", content: relsXml },
      { name: "xl/workbook.xml", content: workbookXml },
      { name: "xl/_rels/workbook.xml.rels", content: workbookRelsXml },
      { name: "xl/styles.xml", content: stylesXml },
      { name: "xl/worksheets/sheet1.xml", content: sheetXml },
    ]);
  }

  // ==================== 全局 UI 状态与 DOM ====================
  const state = {
    lang: loadSavedLang(),
    currentMonth: getCurrentMonthStr(),
    entryType: "expense",
    editType: "expense",
    filterType: "all",
    searchKeyword: "",
    statement: null,
    purposeSuggestions: [],
    recordedMonths: [],
    lastAddedTxId: null,
    pendingDeleteId: null,
    backendConnected: false,
    localStore: loadLocalStore(),
  };

  const els = {
    langToggleBtn: document.getElementById("langToggleBtn"),
    storageModeBadge: document.getElementById("storageModeBadge"),
    prevMonthBtn: document.getElementById("prevMonthBtn"),
    nextMonthBtn: document.getElementById("nextMonthBtn"),
    currentMonthBtn: document.getElementById("currentMonthBtn"),
    monthPicker: document.getElementById("monthPicker"),
    recordedMonthsSelect: document.getElementById("recordedMonthsSelect"),
    backupExportBtn: document.getElementById("backupExportBtn"),
    backupImportInput: document.getElementById("backupImportInput"),
    exportExcelBtn: document.getElementById("exportExcelBtn"),

    openingSourceBadge: document.getElementById("openingSourceBadge"),
    openingBalanceText: document.getElementById("openingBalanceText"),
    editOpeningBtn: document.getElementById("editOpeningBtn"),
    resetOpeningBtn: document.getElementById("resetOpeningBtn"),

    openingModalBackdrop: document.getElementById("openingModalBackdrop"),
    openingModalTitle: document.getElementById("openingModalTitle"),
    closeOpeningModalBtn: document.getElementById("closeOpeningModalBtn"),
    cancelOpeningModalBtn: document.getElementById("cancelOpeningModalBtn"),
    modalResetOpeningBtn: document.getElementById("modalResetOpeningBtn"),
    openingModalForm: document.getElementById("openingModalForm"),
    openingModalInput: document.getElementById("openingModalInput"),
    openingPrevRefText: document.getElementById("openingPrevRefText"),

    incomeCountText: document.getElementById("incomeCountText"),
    totalIncomeText: document.getElementById("totalIncomeText"),
    expenseCountText: document.getElementById("expenseCountText"),
    totalExpenseText: document.getElementById("totalExpenseText"),
    netChangeBadge: document.getElementById("netChangeBadge"),
    closingBalanceText: document.getElementById("closingBalanceText"),
    carryForwardHint: document.getElementById("carryForwardHint"),
    jumpNextMonthBtn: document.getElementById("jumpNextMonthBtn"),

    txEntryForm: document.getElementById("txEntryForm"),
    typeExpenseBtn: document.getElementById("typeExpenseBtn"),
    typeIncomeBtn: document.getElementById("typeIncomeBtn"),
    txDateInput: document.getElementById("txDateInput"),
    txAmountInput: document.getElementById("txAmountInput"),
    txPurposeInput: document.getElementById("txPurposeInput"),
    purposeDatalist: document.getElementById("purposeDatalist"),
    purposeChipsWrap: document.getElementById("purposeChipsWrap"),
    purposeChipsList: document.getElementById("purposeChipsList"),
    submitTxBtn: document.getElementById("submitTxBtn"),

    statementTableTitle: document.getElementById("statementTableTitle"),
    statementCountSub: document.getElementById("statementCountSub"),
    purposeSearchInput: document.getElementById("purposeSearchInput"),
    ledgerTableBody: document.getElementById("ledgerTableBody"),
    ledgerTableFoot: document.getElementById("ledgerTableFoot"),
    purposeSummaryContainer: document.getElementById("purposeSummaryContainer"),

    editModalBackdrop: document.getElementById("editModalBackdrop"),
    closeEditModalBtn: document.getElementById("closeEditModalBtn"),
    cancelEditModalBtn: document.getElementById("cancelEditModalBtn"),
    editTxForm: document.getElementById("editTxForm"),
    editTxId: document.getElementById("editTxId"),
    editTypeExpenseBtn: document.getElementById("editTypeExpenseBtn"),
    editTypeIncomeBtn: document.getElementById("editTypeIncomeBtn"),
    editDateInput: document.getElementById("editDateInput"),
    editAmountInput: document.getElementById("editAmountInput"),
    editPurposeInput: document.getElementById("editPurposeInput"),

    toastContainer: document.getElementById("toastContainer"),
  };

  function showToast(message, type = "info") {
    const div = document.createElement("div");
    div.className = `toast ${type === "success" ? "toast-success" : type === "error" ? "toast-error" : ""}`;
    div.textContent = message;
    els.toastContainer.appendChild(div);
    setTimeout(() => {
      div.remove();
    }, 3600);
  }

  function updateStorageBadge(connected) {
    state.backendConnected = connected;
    const dict = getDict();
    if (connected) {
      els.storageModeBadge.textContent = dict.storageConnected;
      els.storageModeBadge.className = "storage-badge";
    } else {
      els.storageModeBadge.textContent = dict.storageLocal;
      els.storageModeBadge.className = "storage-badge storage-badge-local";
    }
  }

  function applyLanguage(lang) {
    state.lang = lang === "zh" ? "zh" : "en";
    saveLang(state.lang);
    const dict = getDict();

    document.documentElement.lang = dict.htmlLang;
    document.title = dict.pageTitle;

    document.querySelectorAll("[data-i18n]").forEach((el) => {
      const key = el.getAttribute("data-i18n");
      if (key && typeof dict[key] === "string") {
        el.textContent = dict[key];
      }
    });

    document.querySelectorAll("[data-i18n-title]").forEach((el) => {
      const key = el.getAttribute("data-i18n-title");
      if (key && typeof dict[key] === "string") {
        el.title = dict[key];
      }
    });

    document.querySelectorAll("[data-i18n-placeholder]").forEach((el) => {
      const key = el.getAttribute("data-i18n-placeholder");
      if (key && typeof dict[key] === "string") {
        el.placeholder = dict[key];
      }
    });

    document.querySelectorAll("[data-i18n-aria-label]").forEach((el) => {
      const key = el.getAttribute("data-i18n-aria-label");
      if (key && typeof dict[key] === "string") {
        el.setAttribute("aria-label", dict[key]);
      }
    });

    document.querySelectorAll("[data-i18n-alt]").forEach((el) => {
      const key = el.getAttribute("data-i18n-alt");
      if (key && typeof dict[key] === "string") {
        el.setAttribute("alt", dict[key]);
      }
    });

    if (els.langToggleBtn) {
      els.langToggleBtn.title = dict.langToggleTitle;
      els.langToggleBtn.setAttribute("aria-label", dict.langToggleTitle);
      els.langToggleBtn.querySelectorAll("[data-lang-opt]").forEach((opt) => {
        const isCurrent = opt.getAttribute("data-lang-opt") === state.lang;
        opt.classList.toggle("active", isCurrent);
      });
    }

    updateStorageBadge(state.backendConnected);
    setEntryType(state.entryType);

    if (state.statement) {
      renderKpiCards();
      renderRecordedMonthsDropdown();
      renderPurposeSuggestions();
      renderLedgerTable();
      renderPurposeSummary();
      if (!els.openingModalBackdrop.classList.contains("hidden")) {
        els.openingModalTitle.textContent = dict.openingModalTitle(formatMonth(state.statement.month));
        els.openingPrevRefText.textContent = dict.openingPrevRef(
          formatCurrency(state.statement.prev_closing_balance)
        );
      }
    }
  }

  async function backendFetch(path, options = {}) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 1500);
    try {
      const fetchOpts = {
        method: options.method || "GET",
        headers: { ...(options.headers || {}) },
        signal: controller.signal,
      };
      if (options.body !== undefined) {
        fetchOpts.headers["Content-Type"] = "application/json";
        fetchOpts.body = JSON.stringify(options.body);
      }
      const resp = await fetch(`${API_BASE}${path}`, fetchOpts);
      const data = await resp.json();
      if (!resp.ok || data.ok === false) {
        const errMsg = data.error ? translateServerError(data.error) : getDict().errRequestFailed(resp.status);
        const err = new Error(errMsg);
        err.isBusinessError = true;
        throw err;
      }
      updateStorageBadge(true);
      if (data.snapshot) {
        saveServerSnapshotToLocal(data.snapshot);
        state.localStore = loadLocalStore();
      }
      return data;
    } finally {
      clearTimeout(timer);
    }
  }

  function syncDefaultDateForMonth(monthStr) {
    const today = getTodayStr();
    if (today.startsWith(monthStr)) {
      els.txDateInput.value = today;
    } else if (!els.txDateInput.value || !els.txDateInput.value.startsWith(monthStr)) {
      els.txDateInput.value = `${monthStr}-01`;
    }
  }

  function applyPayload(payload) {
    state.statement = payload.statement;
    state.currentMonth = payload.statement.month;
    state.purposeSuggestions = payload.purpose_suggestions || [];
    state.recordedMonths = payload.recorded_months || [];

    els.monthPicker.value = state.currentMonth;
    syncDefaultDateForMonth(state.currentMonth);

    renderKpiCards();
    renderRecordedMonthsDropdown();
    renderPurposeSuggestions();
    renderLedgerTable();
    renderPurposeSummary();
  }

  function refreshFromLocal(monthStr) {
    const payload = computeLocalPayload(state.localStore, monthStr);
    applyPayload(payload);
    return payload;
  }

  async function tryConnectAndSyncBackend(monthStr) {
    try {
      const localHasData =
        state.localStore.overrides.length > 0 || state.localStore.transactions.length > 0;

      if (state.localStore.dirty) {
        const synced = await backendFetch("/api/sync", {
          method: "POST",
          body: {
            view_month: monthStr,
            snapshot: {
              overrides: state.localStore.overrides,
              transactions: state.localStore.transactions,
            },
          },
        });
        applyPayload(synced);
        return;
      }

      const payload = await backendFetch(`/api/statement?month=${encodeURIComponent(monthStr)}`);
      const serverSnap = payload.snapshot || { overrides: [], transactions: [] };
      const serverEmpty =
        (serverSnap.overrides || []).length === 0 && (serverSnap.transactions || []).length === 0;

      if (serverEmpty && localHasData) {
        // 本地浏览器已有记账数据而数据库为空时，自动把浏览器数据同步写入 SQLite
        const synced = await backendFetch("/api/sync", {
          method: "POST",
          body: {
            view_month: monthStr,
            snapshot: {
              overrides: state.localStore.overrides,
              transactions: state.localStore.transactions,
            },
          },
        });
        applyPayload(synced);
      } else {
        applyPayload(payload);
      }
    } catch (_) {
      updateStorageBadge(false);
    }
  }

  async function loadMonthlyStatement(monthStr) {
    // 先毫秒级本地渲染，确保任何时候切换或点击按钮零延迟
    refreshFromLocal(monthStr);
    if (state.backendConnected) {
      try {
        const payload = await backendFetch(`/api/statement?month=${encodeURIComponent(monthStr)}`);
        applyPayload(payload);
      } catch (err) {
        if (!err.isBusinessError) updateStorageBadge(false);
      }
    }
  }

  // ==================== 写操作（同时支持后端 SQLite 与纯网页直开本地存储） ====================
  async function saveOpeningBalance(monthStr, rawAmount) {
    const cents = parseYuanToCents(rawAmount, true);
    if (state.backendConnected) {
      try {
        const payload = await backendFetch("/api/opening-balance", {
          method: "PUT",
          body: { month: monthStr, amount: centsToYuanStr(cents) },
        });
        applyPayload(payload);
        return;
      } catch (err) {
        if (err.isBusinessError) throw err;
        updateStorageBadge(false);
      }
    }

    const now = getNowStr();
    const existing = state.localStore.overrides.find((o) => o.month === monthStr);
    if (existing) {
      existing.opening_balance_cents = cents;
      existing.updated_at = now;
    } else {
      state.localStore.overrides.push({
        month: monthStr,
        opening_balance_cents: cents,
        updated_at: now,
      });
    }
    state.localStore.dirty = true;
    saveLocalStore(state.localStore);
    refreshFromLocal(monthStr);
  }

  async function clearOpeningBalance(monthStr) {
    if (state.backendConnected) {
      try {
        const payload = await backendFetch(`/api/opening-balance?month=${encodeURIComponent(monthStr)}`, {
          method: "DELETE",
        });
        applyPayload(payload);
        return;
      } catch (err) {
        if (err.isBusinessError) throw err;
        updateStorageBadge(false);
      }
    }

    state.localStore.overrides = state.localStore.overrides.filter((o) => o.month !== monthStr);
    state.localStore.dirty = true;
    saveLocalStore(state.localStore);
    refreshFromLocal(monthStr);
  }

  async function createTransaction(txDate, txType, rawAmount, purpose) {
    const cents = parseYuanToCents(rawAmount, false);
    const cleanPurpose = purpose.trim();
    if (!cleanPurpose) throw new Error(getDict().errEnterPurpose);
    const targetMonth = txDate.slice(0, 7);

    if (state.backendConnected) {
      try {
        const payload = await backendFetch("/api/transactions", {
          method: "POST",
          body: {
            tx_date: txDate,
            tx_type: txType,
            amount: centsToYuanStr(cents),
            purpose: cleanPurpose,
            view_month: targetMonth,
          },
        });
        state.lastAddedTxId = payload.transaction ? payload.transaction.id : null;
        applyPayload(payload);
        return centsToYuanStr(cents);
      } catch (err) {
        if (err.isBusinessError) throw err;
        updateStorageBadge(false);
      }
    }

    const newTx = {
      id: state.localStore.nextId++,
      tx_date: txDate,
      month: targetMonth,
      tx_type: txType,
      amount_cents: cents,
      purpose: cleanPurpose,
      created_at: getNowStr(),
    };
    state.localStore.transactions.push(newTx);
    state.localStore.dirty = true;
    saveLocalStore(state.localStore);
    state.lastAddedTxId = newTx.id;
    refreshFromLocal(targetMonth);
    return centsToYuanStr(cents);
  }

  async function modifyTransaction(txId, txDate, txType, rawAmount, purpose) {
    const cents = parseYuanToCents(rawAmount, false);
    const cleanPurpose = purpose.trim();
    if (!cleanPurpose) throw new Error(getDict().errEnterPurpose);

    if (state.backendConnected) {
      try {
        const payload = await backendFetch(`/api/transactions/${txId}`, {
          method: "PUT",
          body: {
            tx_date: txDate,
            tx_type: txType,
            amount: centsToYuanStr(cents),
            purpose: cleanPurpose,
            view_month: state.currentMonth,
          },
        });
        applyPayload(payload);
        return;
      } catch (err) {
        if (err.isBusinessError) throw err;
        updateStorageBadge(false);
      }
    }

    const target = state.localStore.transactions.find((t) => t.id === txId);
    if (!target) throw new Error(getDict().errTxNotFound);
    target.tx_date = txDate;
    target.month = txDate.slice(0, 7);
    target.tx_type = txType;
    target.amount_cents = cents;
    target.purpose = cleanPurpose;
    state.localStore.dirty = true;
    saveLocalStore(state.localStore);
    refreshFromLocal(state.currentMonth);
  }

  async function removeTransaction(txId) {
    if (state.backendConnected) {
      try {
        const payload = await backendFetch(
          `/api/transactions/${txId}?view_month=${encodeURIComponent(state.currentMonth)}`,
          { method: "DELETE" }
        );
        applyPayload(payload);
        return;
      } catch (err) {
        if (err.isBusinessError) throw err;
        updateStorageBadge(false);
      }
    }

    state.localStore.transactions = state.localStore.transactions.filter((t) => t.id !== txId);
    state.localStore.dirty = true;
    saveLocalStore(state.localStore);
    refreshFromLocal(state.currentMonth);
  }

  // ==================== 界面渲染 ====================
  function renderKpiCards() {
    const st = state.statement;
    if (!st) return;
    const dict = getDict();

    els.openingBalanceText.textContent = formatCurrency(st.opening_balance);
    if (st.is_opening_manual) {
      els.openingSourceBadge.textContent = dict.badgeManual;
      els.openingSourceBadge.className = "badge badge-manual";
      els.resetOpeningBtn.classList.remove("hidden");
      els.resetOpeningBtn.title = dict.resetOpeningTitle(formatCurrency(st.prev_closing_balance));
    } else {
      els.openingSourceBadge.textContent = dict.badgeAuto;
      els.openingSourceBadge.className = "badge badge-auto";
      els.resetOpeningBtn.classList.add("hidden");
    }

    els.incomeCountText.textContent = formatEntryCount(st.income_count);
    els.totalIncomeText.textContent = `+${formatCurrency(st.total_income)}`;

    els.expenseCountText.textContent = formatEntryCount(st.expense_count);
    els.totalExpenseText.textContent = `-${formatCurrency(st.total_expense)}`;

    els.closingBalanceText.textContent = formatCurrency(st.closing_balance);
    els.netChangeBadge.textContent = dict.netChangeText(formatCurrency(st.net_change, true));
    els.carryForwardHint.textContent = dict.carryForwardText(formatMonth(st.next_month));
  }

  function renderRecordedMonthsDropdown() {
    const dict = getDict();
    const current = state.currentMonth;
    const options = [`<option value="">${escapeHtml(dict.recordedMonthsPlaceholder)}</option>`];
    state.recordedMonths.forEach((m) => {
      const selected = m === current ? "selected" : "";
      options.push(`<option value="${escapeHtml(m)}" ${selected}>${escapeHtml(formatMonth(m))}</option>`);
    });
    els.recordedMonthsSelect.innerHTML = options.join("");
  }

  function renderPurposeSuggestions() {
    const seen = new Set();
    const datalistHtml = [];
    state.purposeSuggestions.forEach((item) => {
      if (!seen.has(item.purpose)) {
        seen.add(item.purpose);
        datalistHtml.push(`<option value="${escapeHtml(item.purpose)}"></option>`);
      }
    });
    els.purposeDatalist.innerHTML = datalistHtml.join("");

    const typedItems = state.purposeSuggestions.filter((item) => item.tx_type === state.entryType);
    const fallbackItems = state.purposeSuggestions.filter((item) => item.tx_type !== state.entryType);
    const combined = [];
    const chipSeen = new Set();
    [...typedItems, ...fallbackItems].forEach((item) => {
      if (!chipSeen.has(item.purpose) && combined.length < 10) {
        chipSeen.add(item.purpose);
        combined.push(item.purpose);
      }
    });

    if (combined.length === 0) {
      els.purposeChipsWrap.classList.add("hidden");
      els.purposeChipsList.innerHTML = "";
      return;
    }

    els.purposeChipsWrap.classList.remove("hidden");
    els.purposeChipsList.innerHTML = combined
      .map(
        (p) =>
          `<button type="button" class="chip-btn" data-chip-purpose="${escapeHtml(p)}">${escapeHtml(p)}</button>`
      )
      .join("");
  }

  function renderLedgerTable() {
    const st = state.statement;
    if (!st) return;
    const dict = getDict();

    els.statementTableTitle.textContent = dict.statementTitle(formatMonth(st.month));
    els.statementCountSub.textContent = dict.statementCountSub(
      st.transaction_count,
      st.income_count,
      st.expense_count
    );

    const keyword = state.searchKeyword.trim().toLowerCase();
    const filtered = st.transactions.filter((tx) => {
      if (state.filterType !== "all" && tx.tx_type !== state.filterType) return false;
      if (keyword && !tx.purpose.toLowerCase().includes(keyword)) return false;
      return true;
    });

    const rowsHtml = [];
    const openingNote = st.is_opening_manual ? dict.openingNoteManual : dict.openingNoteAuto;
    rowsHtml.push(`
      <tr class="row-opening">
        <td class="col-seq">-</td>
        <td class="col-date">${escapeHtml(st.month)}-01</td>
        <td class="col-type"><span class="type-pill type-pill-opening">${escapeHtml(dict.typeOpening)}</span></td>
        <td class="col-purpose">${escapeHtml(openingNote)}</td>
        <td class="col-money">—</td>
        <td class="col-money">—</td>
        <td class="col-money money-balance">${formatCurrency(st.opening_balance)}</td>
        <td class="col-actions">
          <button type="button" class="action-btn action-edit" data-action="edit-opening">${escapeHtml(dict.actionEditOpening)}</button>
        </td>
      </tr>
    `);

    if (filtered.length === 0) {
      const emptyMsg = st.transactions.length === 0 ? dict.emptyMonthMsg : dict.emptyFilterMsg;
      rowsHtml.push(`
        <tr>
          <td colspan="8" class="empty-row-cell">${escapeHtml(emptyMsg)}</td>
        </tr>
      `);
    } else {
      filtered.forEach((tx) => {
        const isExpense = tx.tx_type === "expense";
        const highlightClass = tx.id === state.lastAddedTxId ? "row-highlight" : "";
        const isConfirmingDel = state.pendingDeleteId === tx.id;

        rowsHtml.push(`
          <tr class="${highlightClass}" data-tx-row="${tx.id}">
            <td class="col-seq">${tx.seq}</td>
            <td class="col-date">${escapeHtml(tx.tx_date)}</td>
            <td class="col-type">
              <span class="type-pill ${isExpense ? "type-pill-expense" : "type-pill-income"}">
                ${escapeHtml(isExpense ? dict.typeExpense : dict.typeIncome)}
              </span>
            </td>
            <td class="col-purpose">${escapeHtml(tx.purpose)}</td>
            <td class="col-money ${isExpense ? "money-expense" : ""}">
              ${isExpense ? `-${formatCurrency(tx.amount)}` : "—"}
            </td>
            <td class="col-money ${!isExpense ? "money-income" : ""}">
              ${!isExpense ? `+${formatCurrency(tx.amount)}` : "—"}
            </td>
            <td class="col-money money-balance">${formatCurrency(tx.running_balance)}</td>
            <td class="col-actions">
              <button type="button" class="action-btn action-edit" data-action="edit-tx" data-id="${tx.id}">${escapeHtml(dict.actionEdit)}</button>
              ${isConfirmingDel
            ? `<button type="button" class="action-btn action-confirm-del" data-action="confirm-del-tx" data-id="${tx.id}">${escapeHtml(dict.actionConfirmDel)}</button>`
            : `<button type="button" class="action-btn action-del" data-action="del-tx" data-id="${tx.id}">${escapeHtml(dict.actionDel)}</button>`
          }
            </td>
          </tr>
        `);
      });
    }

    els.ledgerTableBody.innerHTML = rowsHtml.join("");
    els.ledgerTableFoot.innerHTML = `
      <tr>
        <td colspan="4">${escapeHtml(dict.tableFootLabel(formatMonth(st.next_month)))}</td>
        <td class="col-money money-expense">-${formatCurrency(st.total_expense)}</td>
        <td class="col-money money-income">+${formatCurrency(st.total_income)}</td>
        <td class="col-money money-closing-cell">${formatCurrency(st.closing_balance)}</td>
        <td></td>
      </tr>
    `;

    state.lastAddedTxId = null;
  }

  function renderPurposeSummary() {
    const st = state.statement;
    if (!st) return;
    const dict = getDict();

    const expenses = st.purpose_summary.filter((i) => i.tx_type === "expense");
    const incomes = st.purpose_summary.filter((i) => i.tx_type === "income");

    if (expenses.length === 0 && incomes.length === 0) {
      els.purposeSummaryContainer.innerHTML = `<div class="summary-empty">${escapeHtml(dict.summaryEmptyAll)}</div>`;
      return;
    }

    function buildColumn(title, items, isExpense, totalAmount) {
      if (items.length === 0) {
        return `
          <div>
            <div class="summary-col-title">
              <span>${escapeHtml(title)}</span>
              <span class="tabular-nums">${formatCurrency(0)}</span>
            </div>
            <div class="summary-empty">${escapeHtml(isExpense ? dict.summaryEmptyExpense : dict.summaryEmptyIncome)}</div>
          </div>
        `;
      }
      const listHtml = items
        .map(
          (item) => `
          <div class="summary-item">
            <div class="summary-item-top">
              <div>
                <span class="summary-purpose-name">${escapeHtml(item.purpose)}</span>
                <span class="summary-meta">${escapeHtml(dict.summaryItemMeta(item.count, item.percentage.toFixed(2)))}</span>
              </div>
              <strong class="tabular-nums ${isExpense ? "money-expense" : "money-income"}">
                ${isExpense ? "-" : "+"}${formatCurrency(item.total)}
              </strong>
            </div>
            <div class="progress-track">
              <div
                class="${isExpense ? "progress-bar-expense" : "progress-bar-income"}"
                style="width: ${Math.min(100, Math.max(2, item.percentage))}%"
              ></div>
            </div>
          </div>
        `
        )
        .join("");

      return `
        <div>
          <div class="summary-col-title">
            <span>${escapeHtml(title)}</span>
            <span class="tabular-nums ${isExpense ? "money-expense" : "money-income"}">
              ${escapeHtml(dict.summaryColTotal(formatCurrency(totalAmount)))}
            </span>
          </div>
          <div class="summary-list">${listHtml}</div>
        </div>
      `;
    }

    els.purposeSummaryContainer.innerHTML = `
      <div class="summary-split">
        ${buildColumn(dict.summaryColExpense, expenses, true, st.total_expense)}
        ${buildColumn(dict.summaryColIncome, incomes, false, st.total_income)}
      </div>
    `;
  }

  function setEntryType(txType) {
    state.entryType = txType;
    const dict = getDict();
    if (txType === "expense") {
      els.typeExpenseBtn.className = "seg-btn active-expense";
      els.typeIncomeBtn.className = "seg-btn";
      els.submitTxBtn.className = "btn btn-submit-expense btn-block";
      els.submitTxBtn.textContent = dict.submitExpenseBtn;
    } else {
      els.typeExpenseBtn.className = "seg-btn";
      els.typeIncomeBtn.className = "seg-btn active-income";
      els.submitTxBtn.className = "btn btn-submit-income btn-block";
      els.submitTxBtn.textContent = dict.submitIncomeBtn;
    }
    renderPurposeSuggestions();
  }

  function setEditModalType(txType) {
    state.editType = txType;
    if (txType === "expense") {
      els.editTypeExpenseBtn.className = "seg-btn active-expense";
      els.editTypeIncomeBtn.className = "seg-btn";
    } else {
      els.editTypeExpenseBtn.className = "seg-btn";
      els.editTypeIncomeBtn.className = "seg-btn active-income";
    }
  }

  // ==================== 月初余额设置弹窗 ====================
  function openOpeningModal() {
    if (!state.statement) {
      refreshFromLocal(state.currentMonth);
    }
    const st = state.statement;
    const dict = getDict();
    els.openingModalTitle.textContent = dict.openingModalTitle(formatMonth(st.month));
    els.openingModalInput.value = st.opening_balance_str;
    els.openingPrevRefText.textContent = dict.openingPrevRef(formatCurrency(st.prev_closing_balance));
    if (st.is_opening_manual) {
      els.modalResetOpeningBtn.classList.remove("hidden");
    } else {
      els.modalResetOpeningBtn.classList.add("hidden");
    }
    els.openingModalBackdrop.classList.remove("hidden");
    setTimeout(() => {
      els.openingModalInput.focus();
      els.openingModalInput.select();
    }, 20);
  }

  function closeOpeningModal() {
    els.openingModalBackdrop.classList.add("hidden");
  }

  function openEditModal(tx) {
    els.editTxId.value = String(tx.id);
    setEditModalType(tx.tx_type);
    els.editDateInput.value = tx.tx_date;
    els.editAmountInput.value = tx.amount_str;
    els.editPurposeInput.value = tx.purpose;
    els.editModalBackdrop.classList.remove("hidden");
    setTimeout(() => {
      els.editAmountInput.focus();
      els.editAmountInput.select();
    }, 20);
  }

  function closeEditModal() {
    els.editModalBackdrop.classList.add("hidden");
  }

  function triggerBlobDownload(blob, filename) {
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  // ==================== 事件绑定 ====================
  function bindEvents() {
    // 一键中英文切换
    if (els.langToggleBtn) {
      els.langToggleBtn.addEventListener("click", () => {
        applyLanguage(state.lang === "en" ? "zh" : "en");
      });
    }

    // 月份切换
    els.prevMonthBtn.addEventListener("click", () => {
      loadMonthlyStatement(shiftMonth(state.currentMonth, -1));
    });
    els.nextMonthBtn.addEventListener("click", () => {
      loadMonthlyStatement(shiftMonth(state.currentMonth, 1));
    });
    els.jumpNextMonthBtn.addEventListener("click", () => {
      loadMonthlyStatement(shiftMonth(state.currentMonth, 1));
    });
    els.currentMonthBtn.addEventListener("click", () => {
      loadMonthlyStatement(getCurrentMonthStr());
    });
    els.monthPicker.addEventListener("change", () => {
      if (els.monthPicker.value) loadMonthlyStatement(els.monthPicker.value);
    });
    els.recordedMonthsSelect.addEventListener("change", () => {
      if (els.recordedMonthsSelect.value) loadMonthlyStatement(els.recordedMonthsSelect.value);
    });

    // 月初余额弹窗开关与保存
    els.editOpeningBtn.addEventListener("click", openOpeningModal);
    els.closeOpeningModalBtn.addEventListener("click", closeOpeningModal);
    els.cancelOpeningModalBtn.addEventListener("click", closeOpeningModal);
    els.openingModalBackdrop.addEventListener("click", (e) => {
      if (e.target === els.openingModalBackdrop) closeOpeningModal();
    });

    els.openingModalForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      try {
        await saveOpeningBalance(state.currentMonth, els.openingModalInput.value);
        closeOpeningModal();
        showToast(getDict().toastOpeningSaved(formatMonth(state.currentMonth)), "success");
      } catch (err) {
        showToast(err.message, "error");
      }
    });

    async function handleResetOpening() {
      try {
        await clearOpeningBalance(state.currentMonth);
        closeOpeningModal();
        showToast(getDict().toastOpeningReset, "success");
      } catch (err) {
        showToast(err.message, "error");
      }
    }

    els.resetOpeningBtn.addEventListener("click", handleResetOpening);
    els.modalResetOpeningBtn.addEventListener("click", handleResetOpening);

    // 全局 Esc 关闭弹窗
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        closeOpeningModal();
        closeEditModal();
      }
    });

    // 左侧小窗口收支类型与用途快选
    els.typeExpenseBtn.addEventListener("click", () => setEntryType("expense"));
    els.typeIncomeBtn.addEventListener("click", () => setEntryType("income"));

    els.purposeChipsList.addEventListener("click", (e) => {
      const btn = e.target.closest("[data-chip-purpose]");
      if (!btn) return;
      els.txPurposeInput.value = btn.getAttribute("data-chip-purpose") || "";
      if (!els.txAmountInput.value.trim()) {
        els.txAmountInput.focus();
      } else {
        els.txPurposeInput.focus();
      }
    });

    // 提交新增单笔账单
    els.txEntryForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const txDate = els.txDateInput.value;
      const amount = els.txAmountInput.value;
      const purpose = els.txPurposeInput.value.trim();

      if (!txDate || !amount || !purpose) {
        showToast(getDict().errFillRequired, "error");
        return;
      }

      const targetMonth = txDate.slice(0, 7);
      els.submitTxBtn.disabled = true;
      try {
        const formattedAmt = await createTransaction(txDate, state.entryType, amount, purpose);
        els.txAmountInput.value = "";
        els.txPurposeInput.value = "";
        els.txAmountInput.focus();
        const dict = getDict();
        const typeWord = state.entryType === "expense" ? dict.typeExpense : dict.typeIncome;
        showToast(dict.toastTxAdded(formatMonth(targetMonth), typeWord, formattedAmt, purpose), "success");
      } catch (err) {
        showToast(err.message, "error");
      } finally {
        els.submitTxBtn.disabled = false;
      }
    });

    // 筛选与搜索
    document.querySelectorAll(".pill-btn[data-filter]").forEach((btn) => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".pill-btn[data-filter]").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        state.filterType = btn.getAttribute("data-filter") || "all";
        renderLedgerTable();
      });
    });

    els.purposeSearchInput.addEventListener("input", () => {
      state.searchKeyword = els.purposeSearchInput.value;
      renderLedgerTable();
    });

    // 流水表格行操作
    els.ledgerTableBody.addEventListener("click", async (e) => {
      const btn = e.target.closest("[data-action]");
      if (!btn || !state.statement) return;

      const action = btn.getAttribute("data-action");
      const id = Number(btn.getAttribute("data-id"));

      if (action === "edit-opening") {
        openOpeningModal();
        return;
      }

      if (action === "edit-tx") {
        const tx = state.statement.transactions.find((item) => item.id === id);
        if (tx) openEditModal(tx);
        return;
      }

      if (action === "del-tx") {
        state.pendingDeleteId = id;
        renderLedgerTable();
        setTimeout(() => {
          if (state.pendingDeleteId === id) {
            state.pendingDeleteId = null;
            renderLedgerTable();
          }
        }, 3500);
        return;
      }

      if (action === "confirm-del-tx") {
        state.pendingDeleteId = null;
        try {
          await removeTransaction(id);
          showToast(getDict().toastTxDeleted, "success");
        } catch (err) {
          showToast(err.message, "error");
        }
      }
    });

    // 编辑账单弹窗
    els.editTypeExpenseBtn.addEventListener("click", () => setEditModalType("expense"));
    els.editTypeIncomeBtn.addEventListener("click", () => setEditModalType("income"));
    els.closeEditModalBtn.addEventListener("click", closeEditModal);
    els.cancelEditModalBtn.addEventListener("click", closeEditModal);
    els.editModalBackdrop.addEventListener("click", (e) => {
      if (e.target === els.editModalBackdrop) closeEditModal();
    });

    els.editTxForm.addEventListener("submit", async (e) => {
      e.preventDefault();
      const txId = Number(els.editTxId.value);
      try {
        await modifyTransaction(
          txId,
          els.editDateInput.value,
          state.editType,
          els.editAmountInput.value,
          els.editPurposeInput.value
        );
        closeEditModal();
        showToast(getDict().toastTxUpdated, "success");
      } catch (err) {
        showToast(err.message, "error");
      }
    });

    // JSON 本地备份导出与恢复
    els.backupExportBtn.addEventListener("click", () => {
      const dict = getDict();
      const payload = {
        exported_at: getNowStr(),
        overrides: state.localStore.overrides,
        transactions: state.localStore.transactions,
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json;charset=utf-8" });
      triggerBlobDownload(blob, `${dict.backupFilePrefix}_${getTodayStr()}.json`);
      showToast(dict.toastBackupExported, "success");
    });

    els.backupImportInput.addEventListener("change", async () => {
      const file = els.backupImportInput.files && els.backupImportInput.files[0];
      if (!file) return;
      try {
        const text = await file.text();
        const data = JSON.parse(text);
        if (!Array.isArray(data.overrides) || !Array.isArray(data.transactions)) {
          throw new Error(getDict().errBackupStructure);
        }
        const maxId = data.transactions.reduce((m, t) => Math.max(m, Number(t.id) || 0), 0);
        state.localStore = {
          overrides: data.overrides,
          transactions: data.transactions,
          nextId: maxId + 1,
          dirty: true,
        };
        saveLocalStore(state.localStore);
        refreshFromLocal(state.currentMonth);
        if (state.backendConnected) {
          await tryConnectAndSyncBackend(state.currentMonth);
        }
        showToast(getDict().toastBackupRestored, "success");
      } catch (err) {
        showToast(getDict().toastImportFailed(err.message), "error");
      } finally {
        els.backupImportInput.value = "";
      }
    });

    // 导出本月 Excel 对账单（后端在线时归档至 报表/ + 下载；直开离线时纯前端生成标准 .xlsx 下载）
    els.exportExcelBtn.addEventListener("click", async () => {
      els.exportExcelBtn.disabled = true;
      try {
        if (state.backendConnected) {
          try {
            const res = await backendFetch("/api/export-excel", {
              method: "POST",
              body: { month: state.currentMonth, lang: state.lang },
            });
            const link = document.createElement("a");
            link.href = `${API_BASE}${res.download_url}`;
            link.download = res.filename || "";
            document.body.appendChild(link);
            link.click();
            link.remove();
            showToast(getDict().toastExcelArchived(res.saved_path), "success");
            return;
          } catch (err) {
            if (err.isBusinessError) throw err;
            updateStorageBadge(false);
          }
        }

        // 纯网页直开模式：直接本地构建带公式与样式的 .xlsx 文件下载
        if (!state.statement) refreshFromLocal(state.currentMonth);
        const [y, m] = state.currentMonth.split("-");
        const filename =
          state.lang === "en" ? `${y}-${m}_Monthly_Statement.xlsx` : `${y}年${m}月_月度收支对账单.xlsx`;
        const blob = generateLocalExcelBlob(state.statement, state.lang);
        triggerBlobDownload(blob, filename);
        showToast(getDict().toastExcelDownloaded(filename), "success");
      } catch (err) {
        showToast(err.message, "error");
      } finally {
        els.exportExcelBtn.disabled = false;
      }
    });
  }

  // ==================== 启动初始化 ====================
  function init() {
    els.monthPicker.value = state.currentMonth;
    syncDefaultDateForMonth(state.currentMonth);
    applyLanguage(state.lang);
    // 1. 立即基于本地引擎完成首屏渲染（保证直接双击 HTML 打开时 100% 按钮与弹窗即时响应）
    refreshFromLocal(state.currentMonth);
    bindEvents();
    // 2. 异步探测本地 Python SQLite 服务，若在线则自动连接并双向同步
    tryConnectAndSyncBackend(state.currentMonth);
  }

  init();
})();
