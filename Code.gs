const INVENTORY_SHEET_NAMES = ["剩餘數量", "庫存", "Inventory"];
const SUMMARY_SHEET = "管理總表";

// 庫存分頁仍沿用原本舊品名，避免已存在的庫存資料對不到。
// displayGift 是前台與管理總表顯示的新名稱。
// 2024 更新：依最新募款方案調整各組合金額（庫存仍沿用舊品名比對，displayGift 為前台顯示名稱）。
const PLANS = [
  { name: "微光守護", amount: 500,  gift: "小燈箱隨機×1", displayGift: "小燈箱隨機×1" },
  { name: "暖伴守護", amount: 1000, gift: "暖伴熊×1", displayGift: "暖伴熊×1" },
  { name: "星光守護", amount: 2000, gift: "小燈箱大全套×1", displayGift: "小燈箱大全套×1" },
  { name: "星光暖伴", amount: 3000, gift: "小燈箱大全套×1、暖伴熊×1", displayGift: "小燈箱大全套×1、暖伴熊×1" },
  { name: "暖心守護", amount: 4000, gift: "暖心杯×1", displayGift: "暖心杯×1" },
  { name: "暖心相伴", amount: 5000, gift: "暖心杯×1、暖伴熊×1", displayGift: "暖心杯×1、暖伴熊×1" },
  { name: "星光暖心", amount: 6000, gift: "暖心杯×1、小燈箱大全套×1", displayGift: "暖心杯×1、小燈箱大全套×1" },
  { name: "暖光典藏", amount: 7000, gift: "暖心杯×1、暖伴熊×1、小燈箱大全套×1", displayGift: "暖心杯×1、暖伴熊×1、小燈箱大全套×1" }
];

// 高額捐款級距：每一組都會扣除 1 組「暖光典藏（原 6,000 元紀念品）」的共用庫存。
const HIGH_DONATION_TIERS = [
  { id: "tier_10000", label: "捐款 1 萬元以上未滿 10 萬元", minAmount: 10000, reward: "長庚大學感謝狀一只" },
  { id: "tier_100000", label: "捐款 10 萬元以上未滿 50 萬元", minAmount: 100000, reward: "長庚水晶紀念牌一只" },
  { id: "tier_500000", label: "捐款 50 萬元以上未滿 100 萬元", minAmount: 500000, reward: "長庚紀念座一只" },
  { id: "tier_1000000", label: "捐款 100 萬元以上", minAmount: 1000000, reward: "專案致謝" }
];

const SIX_THOUSAND_GIFT = "暖心杯×1、暖伴熊×1、小燈箱大全套×1"; // 對應「暖光典藏」組合

function doGet() {
  return HtmlService
    .createHtmlOutputFromFile("Index")
    .setTitle("長庚大學愛心捐款暨紀念品預選系統")
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getInventorySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  for (let i = 0; i < INVENTORY_SHEET_NAMES.length; i++) {
    const sheet = ss.getSheetByName(INVENTORY_SHEET_NAMES[i]);
    if (sheet) return sheet;
  }
  throw new Error("找不到庫存分頁，請將庫存分頁命名為：剩餘數量、庫存 或 Inventory");
}

function getSummarySheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SUMMARY_SHEET);
  if (!sheet) throw new Error("找不到管理總表分頁");
  return sheet;
}

// 若管理總表尚無「紀念品領取方式」「領取資訊」「校內捐款者所屬單位」欄位標題，自動補上（V、W、X 欄），不影響既有資料。
function ensureGiftSummaryHeaders_(sheet) {
  const lastColumn = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastColumn).getValues()[0].map(v => String(v || "").trim());
  if (headers.indexOf("紀念品領取方式") === -1) {
    sheet.getRange(1, 22).setValue("紀念品領取方式");
  }
  if (headers.indexOf("領取資訊") === -1) {
    sheet.getRange(1, 23).setValue("領取資訊");
  }
  if (headers.indexOf("校內捐款者所屬單位") === -1) {
    sheet.getRange(1, 24).setValue("校內捐款者所屬單位");
  }
  if (headers.indexOf("畢業系所") === -1) {
    sheet.getRange(1, 25).setValue("畢業系所");
  }
}

function normalizeGiftName_(name) {
  return String(name || "").trim().replace(/\*/g, "×").replace(/,/g, "、");
}

// 僅「小燈箱隨機」單次最多可選 40 組，其餘方案單次最多 10 組。
function planMaxQty_(plan) {
  return (plan.gift === "小燈箱隨機×1") ? 40 : 10;
}

function getInventory() {
  const data = getInventorySheet_().getDataRange().getValues();
  const stockMap = {};

  for (let i = 1; i < data.length; i++) {
    const gift = normalizeGiftName_(data[i][0]);
    const stock = Number(data[i][1]) || 0;
    if (gift) stockMap[gift] = stock;
  }

  return PLANS.map(plan => ({
    name: plan.name,
    amount: plan.amount,
    gift: plan.gift,
    displayGift: plan.displayGift,
    stock: stockMap[plan.gift] || 0
  }));
}

function submitOrder(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const inventorySheet = getInventorySheet_();
    const summarySheet = getSummarySheet_();
    const inventoryData = inventorySheet.getDataRange().getValues();
    const stockMap = {};
    const rowMap = {};

    for (let i = 1; i < inventoryData.length; i++) {
      const gift = normalizeGiftName_(inventoryData[i][0]);
      if (!gift) continue;
      stockMap[gift] = Number(inventoryData[i][1]) || 0;
      rowMap[gift] = i + 1;
    }

    const paymentMethod = String(data.paymentMethod || "").trim();
    const items = Array.isArray(data.items) ? data.items : [];
    // 高額捐款回饋方案已改為純文字說明，前台不再提供互動選擇，故固定為空陣列。
    const highDonationItems = [];
    const secretaryService = !!data.secretaryService;
    const selectedItems = [];
    const selectedHighTiers = [];
    const requiredStock = {};
    let planTotal = 0;

    items.forEach(item => {
      const gift = normalizeGiftName_(item.gift || "");
      const qty = Number(item.qty || 0);
      const plan = PLANS.find(p => p.gift === gift);
      if (plan && qty > 0) {
        const maxQty = planMaxQty_(plan);
        if (qty > maxQty) {
          throw new Error((plan.name || plan.gift) + " 單次最多可選 " + maxQty + " 組。");
        }
        selectedItems.push({ name: plan.name, gift: plan.gift, displayGift: plan.displayGift, amount: plan.amount, qty: qty });
        planTotal += plan.amount * qty;
        requiredStock[plan.gift] = (requiredStock[plan.gift] || 0) + qty;
      }
    });

    highDonationItems.forEach(item => {
      const id = String(item.id || "");
      const qty = Number(item.qty || 0);
      const tier = HIGH_DONATION_TIERS.find(t => t.id === id);
      if (tier && qty > 0) {
        selectedHighTiers.push({ id: tier.id, label: tier.label, minAmount: tier.minAmount, reward: tier.reward, qty: qty });
        planTotal += tier.minAmount * qty;
        requiredStock[SIX_THOUSAND_GIFT] = (requiredStock[SIX_THOUSAND_GIFT] || 0) + qty;
      }
    });

    const donateAmount = Number(data.donateAmount || 0);

    if (selectedItems.length === 0 && selectedHighTiers.length === 0) {
      throw new Error("請至少選擇一項捐款回饋方案。");
    }
    if (!paymentMethod) {
      throw new Error("請選擇付款方式。");
    }
    if (String(data.identity || "").trim() === "校友" && !String(data.graduateDept || "").trim()) {
      throw new Error("請填寫畢業系所。");
    }
    if (donateAmount < planTotal) {
      throw new Error("捐款金額不得低於系統計算的總捐款金額。");
    }
    if (paymentMethod === "信用卡" && !/^\d{4}$/.test(String(data.cardLast4 || ""))) {
      throw new Error("請填寫正確的信用卡末 4 碼。");
    }
    if (paymentMethod === "匯款／轉帳" && !/^\d{5}$/.test(String(data.transferLast5 || ""))) {
      throw new Error("請填寫正確的匯款帳號末 5 碼。");
    }

    const pickupMethod = String(data.pickupMethod || "").trim();
    if (!pickupMethod) {
      throw new Error("請選擇紀念品領取方式。");
    }
    if (pickupMethod === "系辦、行政單位領取" && (!String(data.pickupUnit || "").trim() || !String(data.pickupCampusUnit || "").trim() || !String(data.pickupPickerName || "").trim() || !String(data.pickupDate || "").trim())) {
      throw new Error("請填寫領取單位、欲領取紀念品之校內單位、領取人姓名與預定日期。");
    }
    if (pickupMethod === "郵局小包郵寄" && (!String(data.pickupRecipient || "").trim() || !String(data.pickupAddress || "").trim())) {
      throw new Error("請填寫收件人姓名與寄送地址。");
    }

    let pickupInfo = "";
    if (pickupMethod === "系辦、行政單位領取") {
      pickupInfo = "單位：" + (data.pickupUnit || "") + "／欲領取紀念品之校內單位：" + (data.pickupCampusUnit || "") + "／領取人：" + (data.pickupPickerName || "") + "／預定日期：" + (data.pickupDate || "");
    } else if (pickupMethod === "郵局小包郵寄") {
      pickupInfo = "收件人：" + (data.pickupRecipient || "") + "／地址：" + (data.pickupAddress || "");
    }

    Object.keys(requiredStock).forEach(gift => {
      if (!rowMap[gift]) {
        throw new Error("庫存表找不到方案：" + gift);
      }
      if ((stockMap[gift] || 0) < requiredStock[gift]) {
        throw new Error("庫存不足：" + (gift === SIX_THOUSAND_GIFT ? "暖光典藏紀念品組" : gift));
      }
    });

    Object.keys(requiredStock).forEach(gift => {
      const current = Number(stockMap[gift] || 0);
      inventorySheet.getRange(rowMap[gift], 2).setValue(current - requiredStock[gift]);
    });

    const normalText = selectedItems.map(item =>
      (item.name ? item.name + "・" : "") + item.amount + "元方案（" + item.displayGift + "） × " + item.qty + "組"
    );
    const highText = selectedHighTiers.map(tier =>
      tier.label + " × " + tier.qty + "組（" + tier.reward + "＋暖光典藏紀念品組）"
    );
    const planText = normalText.concat(highText).join("、");

    // 目前管理總表欄位：A~U 為原有 21 欄，V、W 為紀念品領取方式與領取資訊，X 為校內捐款者所屬單位。
    const row = [
      new Date(),
      data.name || "",
      data.phone || "",
      data.email || "",
      data.identity || "",
      data.referrer || "",
      data.receiptTitle || "",
      data.publicCredit || "",
      data.receiptMethod || "",
      data.receiptAddress || "",
      data.idNumber || "",
      planText,
      paymentMethod,
      data.cardLast4 || "",
      data.transferLast5 || "",
      planTotal,
      donateAmount,
      "待確認",
      "",
      "",
      secretaryService ? "需要秘書室專人服務聯繫（10萬元以上捐款者選項）" : "",
      pickupMethod,
      pickupInfo,
      data.internalUnit || "",
      data.graduateDept || ""
    ];
    ensureGiftSummaryHeaders_(summarySheet);
    summarySheet.appendRow(row);

    return {
      success: true,
      planText: planText,
      planTotal: planTotal,
      donateAmount: donateAmount,
      paymentMethod: paymentMethod
    };
  } finally {
    lock.releaseLock();
  }
}

function onEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SUMMARY_SHEET) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  if (row === 1) return;

  // R 欄：付款狀態
  if (col !== 18) return;
  if (String(e.range.getValue()).trim() !== "已取消") return;

  // T 欄：庫存已回補；已回補過則不重複加回。
  if (String(sheet.getRange(row, 20).getValue()).trim() === "是") return;

  const planText = String(sheet.getRange(row, 12).getValue() || "");
  if (!planText) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    const inventorySheet = getInventorySheet_();
    const inventoryData = inventorySheet.getDataRange().getValues();
    const rowMap = {};
    const restoreMap = {};

    for (let i = 1; i < inventoryData.length; i++) {
      const gift = normalizeGiftName_(inventoryData[i][0]);
      if (gift) rowMap[gift] = i + 1;
    }

    // 一般方案：相容舊品名與新版前台顯示名稱。
    PLANS.forEach(plan => {
      const labels = [plan.gift, plan.displayGift];
      labels.forEach(label => {
        const pattern = new RegExp(escapeRegExp_(plan.amount + "元方案（" + label + "）") + "\\s*×\\s*(\\d+)組");
        const match = planText.match(pattern);
        if (match) restoreMap[plan.gift] = (restoreMap[plan.gift] || 0) + (Number(match[1]) || 0);
      });
    });

    // 高額捐款方案：每一組都只回補一組暖光典藏紀念品庫存。
    HIGH_DONATION_TIERS.forEach(tier => {
      const pattern = new RegExp(escapeRegExp_(tier.label) + "\\s*×\\s*(\\d+)組");
      const match = planText.match(pattern);
      if (match) restoreMap[SIX_THOUSAND_GIFT] = (restoreMap[SIX_THOUSAND_GIFT] || 0) + (Number(match[1]) || 0);
    });

    Object.keys(restoreMap).forEach(gift => {
      const qty = restoreMap[gift];
      const inventoryRow = rowMap[gift];
      if (!inventoryRow || qty <= 0) return;
      const current = Number(inventorySheet.getRange(inventoryRow, 2).getValue()) || 0;
      inventorySheet.getRange(inventoryRow, 2).setValue(current + qty);
    });

    // S 欄：取消日期；T 欄：庫存已回補
    sheet.getRange(row, 19).setValue(new Date());
    sheet.getRange(row, 20).setValue("是");
  } finally {
    lock.releaseLock();
  }
}

function escapeRegExp_(text) {
  return String(text).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}
