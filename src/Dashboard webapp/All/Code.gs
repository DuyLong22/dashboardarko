// ============================================================
// ARKO ECOM DASHBOARD v2.1 — Google Apps Script Backend
// Fixes: parseNum VN format, topProductsByName, city split
// ============================================================

// ── CONFIGURATION ────────────────────────────────────────────
function getSpreadsheetId() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("SPREADSHEET_ID");
  if (!id) throw new Error("SPREADSHEET_ID chưa được cấu hình trong Script Properties");
  return id;
}

const SPREADSHEET_ID_FALLBACK = "1WlaFgd3im3CsxeL7TKrS3L6kiHjg5K_Ijkm2_gIcvlk";

const SHEETS = {
  SHOP:           "Shop pfm merged",
  ORDERS:         "Order merged",
  PRODUCT_MERGED: "Product pfm merged",
  REPORT_TIKTOK:  "Báo cáo Product Performance",
  REPORT_SHOPEE:  "Shopee - Báo cáo Product Performance (Link)",
  KPI:            "KPI (Manually)",
  ACTUAL_KPI:     "Actual & KPI (Accounts)", 
};

const COL = {
  SHOP_DATE:        "Date",
  SHOP_CHANNEL:     "Channel",
  SHOP_GMV:         "GMV",
  SHOP_KPI_DAY:     "Revenue KPI (day)",
  SHOP_EXPENSE:     "Expense",
  SHOP_EXP_KPI:     "Expense KPI (Daily)",
  SHOP_ORDERS:      "Orders",
  SHOP_CUSTOMERS:   "Customers",
  SHOP_NMV:         "NMV",

  ORD_ID:           "Order ID",
  ORD_DATE:         "Create Time (VN)",
  ORD_STATUS:       "Status",
  ORD_CANCEL:       "CancelReason",
  ORD_SHIPPING:     "ShippingProviderName",
  ORD_SKU:          "Seller SKU",
  ORD_PRODUCT:      "Product Name",
  ORD_QTY:          "Quantity",
  ORD_GMV:          "GMV",
  ORD_USER:         "User ID",
  ORD_PAYMENT:      "Payment MethodName",
  ORD_CHANNEL:      "Channel",
  ORD_CUST_TYPE:    "Loại KH",
  ORD_DATE_JOIN:    "Date_Join",
  ORD_WEEKDAY:      "Thứ trong tuần",
  ORD_WEEKDAY_SORT: "Thứ trong tuần (sort)",
  ORD_HOUR:         "Khung giờ",
  ORD_HOUR_SORT:    "Khung giờ (sort)",
  ORD_FIRST_SALE:   "First sale date",
  ORD_PROVINCE:     "Province",
  ORD_DISTRICT:     "District",
  ORD_NMV:          "NMV",

  PROD_DATE:        "Ngày",
  PROD_SKU:         "Mã SKU",
  PROD_GMV:         "Doanh thu (GMV)",
  PROD_EXPENSE:     "Chi phí Ads (Expense)",
  PROD_CAT:         "Phân loại",
  PROD_CHANNEL:     "Channel",
  PROD_NAME:        "Product name",
};

// Fallback aliases — thử lần lượt nếu key chính không có giá trị
const COL_ALIASES = {
  PROD_SKU:     ["Mã SKU", "SKU", "SellerSKU", "Seller SKU", "Mã sản phẩm", "Product SKU", "Item SKU", "product_id", "Product ID"],
  PROD_NAME:    ["Product name", "Product Name", "Tên sản phẩm", "Tên SP", "Name", "Item Name", "product_name", "Tên hàng"],
  PROD_GMV:     ["Doanh thu (GMV)", "GMV", "Revenue", "Doanh thu", "Sales", "Gross Revenue", "Gross Sales", "Doanh số", "Giá trị", "Amount"],
  PROD_EXPENSE: ["Chi phí Ads (Expense)", "Expense", "Ads Spend", "Chi phí", "Ad Cost", "Cost", "Spend", "Chi tiêu"],
  PROD_DATE:    ["Ngày", "Date", "Ngày tháng", "Thời gian", "Time", "Report Date", "ngay"],
  PROD_CHANNEL: ["Channel", "Kênh", "Platform", "Sàn", "kênh bán"],
};

// Helper: lấy giá trị từ row, thử lần lượt các alias
function getField(row, primaryKey, aliasKey) {
  // Thử primary COL value trước
  const primary = COL[primaryKey];
  if (primary && row[primary] !== undefined && row[primary] !== null && row[primary] !== "") {
    return row[primary];
  }
  // Thử các alias
  const aliases = COL_ALIASES[aliasKey] || [];
  for (const a of aliases) {
    if (row[a] !== undefined && row[a] !== null && row[a] !== "") return row[a];
  }
  return "";
}

// Debug: log columns và raw GMV values — v3
function debugProdColumns(rows) {
  if (!rows || !rows.length) return;
  const s0 = rows[0];
  Logger.log("[PROD COLUMNS] " + Object.keys(s0).join(" | "));

  // Thử TẤT CẢ các tên cột có thể là GMV
  const GMV_CANDIDATES = ["Doanh thu (GMV)", "GMV", "Revenue", "Doanh thu", "Sales",
                          "Gross Revenue", "Gross Sales", "Doanh số", "Giá trị", "Amount",
                          "gross_revenue", "net_revenue", "sale_amount"];
  const foundGmvCols = GMV_CANDIDATES.filter(c => s0[c] !== undefined);
  Logger.log("[PROD GMV CANDIDATES] " + foundGmvCols.map(c => c + "=" + s0[c]).join(" | "));

  // Log 5 rows đầu cho cột GMV chính
  const gmvCol = foundGmvCols[0] || "Doanh thu (GMV)";
  const gmvRaw = [];
  for (let i = 0; i < Math.min(5, rows.length); i++) {
    const v = rows[i][gmvCol];
    gmvRaw.push("r" + i + "=[" + (typeof v) + "]" + JSON.stringify(v) + "=>" + parseNum(v));
  }
  Logger.log("[PROD GMV RAW col=" + gmvCol + "] " + gmvRaw.join(" | "));

  // Tìm row đầu tiên CÓ GMV > 0
  let found = false;
  for (let i = 0; i < rows.length; i++) {
    for (const col of foundGmvCols) {
      const v = rows[i][col];
      const p = parseNum(v);
      if (p > 0) {
        Logger.log("[PROD FIRST_NONZERO] row=" + i + " col=" + col + " raw=[" + (typeof v) + "]" + JSON.stringify(v) + " parsed=" + p);
        found = true;
        break;
      }
    }
    if (found) break;
  }
  if (!found) {
    Logger.log("[PROD NONZERO] NONE in " + rows.length + " rows!");
    Logger.log("[PROD ALL KEYS] " + Object.keys(s0).map(k => k + "=" + JSON.stringify(s0[k])).join(" | ").substring(0, 500));
  }
}

const STATUS = {
  COMPLETED: ["COMPLETED", "HOÀN THÀNH", "DELIVERED", "GIAO THÀNH CÔNG"],
  CANCELLED: ["CANCELLED", "CANCELED", "ĐÃ HỦY", "HỦY", "CANCEL"],
  PENDING:   ["PENDING", "CHỜ XỬ LÝ", "PROCESSING"],
  RETURNED:  ["RETURNED", "ĐÃ TRẢ HÀNG", "RETURN"],
};

const CACHE_KEY   = "arko_v11";
const CACHE_TTL   = 180;
const CACHE_CHUNK = 80000;

// ── MAJOR CITIES ─────────────────────────────────────────────
// Map để nhận dạng các tỉnh/TP lớn và tách riêng
const MAJOR_CITIES = [
  "Hồ Chí Minh", "HCM", "TP.HCM", "TP HCM", "Ho Chi Minh",
  "Hà Nội", "Ha Noi", "Hanoi",
  "Đà Nẵng", "Da Nang",
  "Cần Thơ", "Can Tho",
  "Hải Phòng", "Hai Phong",
  "Bình Dương", "Binh Duong",
  "Đồng Nai", "Dong Nai",
  "Long An",
  "Bà Rịa - Vũng Tàu", "Vũng Tàu", "Vung Tau",
];

function isMajorCity(province) {
  const p = (province||"").toLowerCase();
  return MAJOR_CITIES.some(c => p.includes(c.toLowerCase()));
}

// ============================================================
// WEB APP ENTRY
// ============================================================
function doGet(e) {
  return HtmlService.createTemplateFromFile("Index").evaluate()
    .setTitle("Arkopharma - Dashboard(T&L)")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}
function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }

// ============================================================
// CACHE LAYER
// ============================================================
function getAllData(forceRefresh) {
  const cache = CacheService.getScriptCache();

  if (!forceRefresh) {
    try {
      const meta = cache.get(CACHE_KEY + "_meta");
      if (meta) {
        const { chunks } = JSON.parse(meta);
        const keys = Array.from({ length: chunks }, (_, i) => CACHE_KEY + "_" + i);
        const cached = cache.getAll(keys);
        if (Object.keys(cached).length === chunks) {
          const json = keys.map(k => cached[k]).join("");
          Logger.log("[Cache HIT] " + chunks + " chunks, " + Math.round(json.length / 1024) + "KB");
          return JSON.parse(json);
        }
      }
    } catch (ex) {
      Logger.log("Cache read error: " + ex.message);
    }
  }

  Logger.log("[Cache MISS] Loading from Sheets...");
  const data = loadFromSheets();

  try {
    const json = JSON.stringify(data);
    const totalChunks = Math.ceil(json.length / CACHE_CHUNK);
    const pairs = { [CACHE_KEY + "_meta"]: JSON.stringify({ chunks: totalChunks, size: json.length }) };
    for (let i = 0; i < totalChunks; i++) {
      pairs[CACHE_KEY + "_" + i] = json.substring(i * CACHE_CHUNK, (i + 1) * CACHE_CHUNK);
    }
    const pairKeys = Object.keys(pairs);
    for (let i = 0; i < pairKeys.length; i += 15) {
      const batch = {};
      pairKeys.slice(i, i + 15).forEach(k => { batch[k] = pairs[k]; });
      cache.putAll(batch, CACHE_TTL);
    }
    Logger.log("[Cache SAVED] " + totalChunks + " chunks, " + Math.round(json.length / 1024) + "KB");
  } catch (ex) {
    Logger.log("Cache write error: " + ex.message);
  }

  return data;
}

function clearCache() {
  const cache = CacheService.getScriptCache();
  cache.remove(CACHE_KEY + "_meta");
  for (let i = 0; i < 50; i++) cache.remove(CACHE_KEY + "_" + i);
  Logger.log("[Cache CLEARED]");
  return { success: true };
}

// ============================================================
// SHEET READER
// ============================================================
function loadFromSheets() {
  let ssId;
  try { ssId = getSpreadsheetId(); }
  catch (e) { ssId = SPREADSHEET_ID_FALLBACK; }

  const ss = SpreadsheetApp.openById(ssId);
  const result = {
    shop:          readSheet(ss, SHEETS.SHOP),
    orders:        readSheet(ss, SHEETS.ORDERS),
    productMerged: readSheet(ss, SHEETS.PRODUCT_MERGED),
    reportTiktok:  readSheet(ss, SHEETS.REPORT_TIKTOK),
    reportShopee:  readSheet(ss, SHEETS.REPORT_SHOPEE),
    kpi:           readSheet(ss, SHEETS.KPI),
    actualKpi:     readSheet(ss, SHEETS.ACTUAL_KPI),   
    loadedAt:      new Date().toLocaleString("vi-VN", { timeZone: "Asia/Ho_Chi_Minh" }),
  };
  Logger.log([
    "Loaded →",
    "shop:" + result.shop.length,
    "orders:" + result.orders.length,
    "prodMerged:" + result.productMerged.length,
    "rptTK:" + result.reportTiktok.length,
    "rptSP:" + result.reportShopee.length,
    "actualKpi:"  + result.actualKpi.length,  
  ].join("  "));
  return result;
}

function readSheet(ss, sheetName) {
  try {
    const sh = ss.getSheetByName(sheetName);
    if (!sh) { Logger.log("Sheet NOT FOUND: " + sheetName); return []; }

    const lastRow = sh.getLastRow();
    const lastCol = sh.getLastColumn();
    if (lastRow < 2) return [];

    const raw     = sh.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = raw[0].map(h => String(h).trim());

    return raw.slice(1)
      .filter(row => row.some(c => c !== "" && c !== null && c !== undefined))
      .map(row => {
        const obj = {};
        headers.forEach((h, i) => {
          let v = row[i];
          if (v instanceof Date && !isNaN(v)) {
            v = v.getFullYear() + "-" +
                String(v.getMonth() + 1).padStart(2, "0") + "-" +
                String(v.getDate()).padStart(2, "0");
          }
          obj[h] = (v === null || v === undefined) ? "" : v;
        });
        return obj;
      });
  } catch (e) {
    Logger.log("readSheet error [" + sheetName + "]: " + e.message);
    return [];
  }
}

function parseKpiMonth(raw) {
  if (!raw) return "";
  const s = String(raw).trim().toLowerCase();

  // "thg 1-2026" hoặc "thg 01-2026"
  const vnMatch = s.match(/thg\s*(\d{1,2})[-\/](\d{4})/);
  if (vnMatch) return vnMatch[2] + "-" + String(vnMatch[1]).padStart(2, "0");

  // "1-2026" hoặc "01/2026"
  const shortMatch = s.match(/^(\d{1,2})[-\/](\d{4})$/);
  if (shortMatch) return shortMatch[2] + "-" + String(shortMatch[1]).padStart(2, "0");

  // ISO "2026-01"
  if (/^\d{4}-\d{2}$/.test(s)) return s;

  const d = parseDate(raw);
  if (d && d.getTime() > 0)
    return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0");

  return "";
}

// ============================================================
// BUILD ACTUAL VS KPI CHART
// Chỉ lấy ECM > Shopee và ECM > Tiktokshop
// Trả về data theo tháng để vẽ chart so sánh KPI vs Actual
// ============================================================
function buildActualKpiChart(rows) {
  const SUBCHANNEL_MAP = {
    "shopee-ap":    "shopee",
    "shopee":       "shopee",
    "tiktok-ap":    "tiktokshop",
    "tiktokshop":   "tiktokshop",
    "tiktok shop":  "tiktokshop",
    "tiktok":       "tiktokshop",
  };

  const map = {};

  rows.forEach(r => {
    // ── Đọc Sub-channel từ cột "Mã khách hàng" (cột B) ──────
    // Fallback: thử cả cột "Phân loại khách hàng" (cột A)
    const maKH   = String(r["Mã khách hàng"]           || "").trim().toLowerCase();
    const phanLoai = String(r["Phân loại khách hàng"]  || "").trim().toLowerCase();

    // Ưu tiên Mã KH → nếu trống hoặc không match thì thử Phân loại
    let chKey = SUBCHANNEL_MAP[maKH] || SUBCHANNEL_MAP[phanLoai];
    if (!chKey) return; // bỏ MT, GT, Other, NPP, Keyshop...

    // ── Đọc tháng ─────────────────────────────────────────────
    const monthRaw = String(r["Tháng"] || r["Month"] || "").trim();
    const ym = parseKpiMonth(monthRaw);
    if (!ym) return;

    // ── Đọc Type, Budget, Revenue ────────────────────────────
    const type       = String(r["Type"] || r["Loại"] || "").trim().toUpperCase();
    const budget     = parseNum(r["Budget"]          || 0);
    const revWithVat = parseNum(r["Revenue (+VAT)"]  || 0);
    const revNoVat   = parseNum(r["Revenue (-VAT)"]  || 0);

    if (!map[ym])          map[ym] = {};
    if (!map[ym][chKey])   map[ym][chKey] = { kpi:0, budget:0, actualWithVat:0, actualNoVat:0 };
    if (!map[ym]["total"]) map[ym]["total"] = { kpi:0, budget:0, actualWithVat:0, actualNoVat:0 };

    if (type === "KPI") {
      const kpiVal = revWithVat > 0 ? revWithVat : budget;
      map[ym][chKey].kpi    += kpiVal;
      map[ym][chKey].budget += budget;
      map[ym]["total"].kpi    += kpiVal;
      map[ym]["total"].budget += budget;
    } else if (type === "ACTUAL") {
      map[ym][chKey].actualWithVat += revWithVat;
      map[ym][chKey].actualNoVat   += revNoVat;
      map[ym]["total"].actualWithVat += revWithVat;
      map[ym]["total"].actualNoVat   += revNoVat;
    }
  });

  const months = Object.keys(map).sort();

  const buildSeries = (chKey) => ({
    labels:        months,
    kpi:           months.map(m => (map[m][chKey] || {}).kpi          || 0),
    budget:        months.map(m => (map[m][chKey] || {}).budget        || 0),
    actualWithVat: months.map(m => (map[m][chKey] || {}).actualWithVat || 0),
    actualNoVat:   months.map(m => (map[m][chKey] || {}).actualNoVat   || 0),
    achieveRate:   months.map(m => {
      const kpi = (map[m][chKey] || {}).kpi || 0;
      const act = (map[m][chKey] || {}).actualWithVat || 0;
      return kpi > 0 ? +((act / kpi) * 100).toFixed(1) : 0;
    }),
  });

  return {
    total:      buildSeries("total"),
    shopee:     buildSeries("shopee"),
    tiktokshop: buildSeries("tiktokshop"),
    rawByMonth: map,
  };
}

// ============================================================
// MAIN API
// ============================================================
function getKpiSummary(fromDate, toDate, channel, forceRefresh) {
  try {
    const data    = getAllData(forceRefresh || false);
    const fromTs  = dateToTs(fromDate, false);
    const toTs    = dateToTs(toDate,   true);

    const dayCount   = Math.round((toTs - fromTs) / 86400000);
    const prevFromTs = fromTs - (dayCount + 1) * 86400000;
    const prevToTs   = fromTs - 86400000;
    const prevFromDate = tsToDateStr(prevFromTs);
    const prevToDate   = tsToDateStr(prevToTs);

    const shopFiltered   = filterRows(data.shop,   fromTs, toTs, channel, COL.SHOP_DATE, COL.SHOP_CHANNEL);
    const ordersFiltered = filterRows(data.orders, fromTs, toTs, channel, [COL.ORD_DATE_JOIN, COL.ORD_DATE], COL.ORD_CHANNEL);
    const shopPrev       = filterRows(data.shop,   prevFromTs, prevToTs, channel, COL.SHOP_DATE, COL.SHOP_CHANNEL);
    const ordersPrev     = filterRows(data.orders, prevFromTs, prevToTs, channel, [COL.ORD_DATE_JOIN, COL.ORD_DATE], COL.ORD_CHANNEL);

    // Expand về đầu/cuối tháng cho monthly charts
    const expandedFromTs = dateToTs(fromDate.substring(0, 7) + "-01", false);
    const lastDayNum = new Date(+toDate.substring(0,4), +toDate.substring(5,7), 0).getDate();
    const expandedToTs = dateToTs(toDate.substring(0, 7) + "-" + String(lastDayNum).padStart(2,"0"), true);

    const shopForMonthly   = filterRows(data.shop,   expandedFromTs, expandedToTs, channel, COL.SHOP_DATE, COL.SHOP_CHANNEL);
    const ordersForMonthly = channel === "all"
      ? data.orders
      : data.orders.filter(r => matchChannel(r, channel, COL.ORD_CHANNEL));

    let prodSource = data.productMerged;
    if (!prodSource.length) {
      prodSource = [...(data.reportTiktok || []), ...(data.reportShopee || [])];
    }

    // Debug columns
    if (prodSource.length > 0) debugProdColumns(prodSource);

    // Filter prod với auto-detect date/channel columns
    const prodDateAliases = COL_ALIASES["PROD_DATE"] || [COL.PROD_DATE];
    const prodChanAliases = COL_ALIASES["PROD_CHANNEL"] || [COL.PROD_CHANNEL];
    let prodFiltered = prodSource.filter(r => {
      let ts = 0;
      for (const f of prodDateAliases) {
        if (r[f] !== undefined && r[f] !== "") {
          const d = parseDate(r[f]);
          if (d && d.getTime() > 0) { ts = d.getTime(); break; }
        }
      }
      if (ts === 0 || ts < fromTs || ts > toTs) return false;
      if (channel === "all") return true;
      for (const f of prodChanAliases) {
        if (r[f] !== undefined && r[f] !== "") return normalizeChannel(String(r[f])) === channel;
      }
      return true;
    });

    // Fallback: nếu filter quá ít → dùng toàn bộ prodSource (ignore date filter)
    // Điều này xảy ra khi date column tên khác hoặc format khác
    if (prodFiltered.length < 5 && prodSource.length > 0) {
      Logger.log("[PROD FILTER FALLBACK] filtered=" + prodFiltered.length + " → using full prodSource=" + prodSource.length);
      prodFiltered = channel === "all" ? prodSource : prodSource.filter(r => {
        for (const f of prodChanAliases) {
          if (r[f] !== undefined && r[f] !== "") return normalizeChannel(String(r[f])) === channel;
        }
        return true;
      });
    }

    const kpiByMonth = buildKpiByMonth(data.kpi || []);
    // Lấy KPI target từ sheet Actual & KPI (Accounts) cho tháng đang filter
    const _akMap = buildActualKpiChart(data.actualKpi || []).rawByMonth || {};
    let _sheetKpiTarget = 0;

    getMonthsInRange(fromDate, toDate).forEach(ym => {
      const ymData = _akMap[ym] || {};
      const chs = channel === "all" ? ["tiktokshop", "shopee"] : [channel];
      chs.forEach(ch => {
        _sheetKpiTarget += (ymData[ch] || {}).kpi || 0;
      });
    });
    Logger.log('[PROD FILTER] source=' + prodSource.length + ' filtered=' + prodFiltered.length + ' from=' + fromDate + ' to=' + toDate);

    // Debug: check GMV trong filtered rows
    if (prodFiltered.length > 0) {
      const nonZeroGmv = prodFiltered.filter(r => parseNum(getField(r,"PROD_GMV","PROD_GMV")) > 0);
      Logger.log('[PROD FILTERED GMV CHECK] total=' + prodFiltered.length + ' nonZeroGMV=' + nonZeroGmv.length);
      if (nonZeroGmv.length > 0) {
        const sample = nonZeroGmv[0];
        const rawGmv = sample["Doanh thu (GMV)"];
        Logger.log('[PROD FILTERED SAMPLE] SKU=' + getField(sample,"PROD_SKU","PROD_SKU") + ' GMV_RAW=[' + (typeof rawGmv) + ']' + rawGmv + ' PARSED=' + parseNum(rawGmv));
      }
    }

    const kpis     = buildKPIs(shopFiltered, ordersFiltered, kpiByMonth, fromDate,     toDate,   channel, _sheetKpiTarget);
    const kpisPrev = buildKPIs(shopPrev,     ordersPrev,     kpiByMonth, prevFromDate, prevToDate, channel, 0);

    const delta = {};
    ["gmv","nmv","expense","ordersN","customers","roas","aov","completionRate"].forEach(k => {
      const cur = kpis[k] || 0, prev = kpisPrev[k] || 0;
      delta[k] = prev > 0 ? +((cur - prev) / prev * 100).toFixed(1) : null;
    });

    // Build province stats với city separation
    const provinceResult = buildProvinceStats(ordersFiltered);

    const _chCmp    = buildChannelCmp(data.shop, fromTs, toTs);
    const _totalGmv = (_chCmp.tiktokshop?.gmv || 0) + (_chCmp.shopee?.gmv || 0);
    const _totalNmv = (_chCmp.tiktokshop?.nmv || 0) + (_chCmp.shopee?.nmv || 0);
    const _nmvRatio = _totalGmv > 0 ? _totalNmv / _totalGmv : 1;

    return {
      kpis,
      delta,
      trend:             buildTrend(shopFiltered),
      channelCmp:        _chCmp,
      topProducts:       (function(){
        const tp = buildTopProducts(prodFiltered, ordersFiltered, _nmvRatio);  // ← thêm _nmvRatio
        Logger.log('[TOP_PRODUCTS] count=' + tp.length + (tp.length ? ' first=SKU:' + tp[0].sku + ' GMV:' + tp[0].gmv : ''));
        return tp;
      })(),
      topProductsByName: (function(){
        const tp = buildTopProductsByName(prodFiltered, ordersFiltered, _nmvRatio);  // ← thêm _nmvRatio
        Logger.log('[TOP_BY_NAME] count=' + tp.length + (tp.length ? ' first=' + (tp[0].name||'').substring(0,30) + ' GMV:' + tp[0].gmv : ''));
        return tp;
      })(),
      orderHours:        buildOrderHours(ordersFiltered),
      orderDays:         buildOrderDays(ordersFiltered),
      custType:          buildCustType(ordersFiltered),
      orderStatus:       buildOrderStatus(ordersFiltered),
      adsTrend:          buildAdsTrend(shopForMonthly),
      recentOrders:      buildRecentOrders(ordersFiltered),
      skuChannel:        buildSkuChannel(prodFiltered),
      paymentMethods:    buildPaymentMethods(ordersFiltered),
      provinceStats:     provinceResult.all,
      majorCities:       provinceResult.cities,
      otherProvinces:    provinceResult.others,
      custCohort:        buildCustCohort(ordersFiltered),
      insights:          generateInsights(kpis, kpisPrev, delta, shopFiltered, ordersFiltered),
      actualKpiChart:    buildActualKpiChart(data.actualKpi || []),
      topNameByQty:      buildTopNameByQty(ordersFiltered, 20),
      revenueMatrix:     buildRevenueMatrix(ordersFiltered),
      orderMatrix:       buildOrderMatrix(ordersFiltered), 
      meta: {
        from:       fromDate,
        to:         toDate,
        prevFrom:   prevFromDate,
        prevTo:     prevToDate,
        channel,
        shopRows:   shopFiltered.length,
        orderRows:  ordersFiltered.length,
        prodRows:   prodFiltered.length,
        loadedAt:   data.loadedAt,
        dayCount,
      },
    };
  } catch (e) {
    Logger.log("getKpiSummary ERROR: " + e.message + "\n" + e.stack);
    throw new Error("Lỗi xử lý dữ liệu: " + e.message);
  }
}

// ============================================================
// FILTER HELPER
// ============================================================
function filterRows(rows, fromTs, toTs, channel, dateFields, channelField) {
  const dateArr = Array.isArray(dateFields) ? dateFields : [dateFields];
  return rows.filter(r => {
    const ts = rowDateTs(r, dateArr);
    if (ts === 0 || ts < fromTs || ts > toTs) return false;
    return matchChannel(r, channel, channelField);
  });
}

// ============================================================
// AGGREGATION FUNCTIONS
// ============================================================

function buildKpiByMonth(kpiRows) {
  const map = {};
  kpiRows.forEach(r => {
    const ymRaw = r["Year Month"] || r["Tháng"] || r["Month"] || "";
    const ym    = isoYearMonth(ymRaw);
    if (!ym) return;
    const ch   = normalizeChannel(String(r["Channel"] || r["Kênh"] || "all"));
    const kpiM = parseNum(r["Revenue (KPI) month"] || r["KPI Month"] || r["KPI Tháng"] || 0);
    const kpiD = parseNum(r["Revenue (KPI) day"]   || r["KPI Day"]   || r["KPI Ngày"]  || 0);
    map[ch + "_" + ym] = { kpiMonth: kpiM, kpiDay: kpiD };
    const allKey = "all_" + ym;
    if (!map[allKey]) map[allKey] = { kpiMonth: 0, kpiDay: 0 };
    map[allKey].kpiMonth += kpiM;
    map[allKey].kpiDay   += kpiD;
  });
  return map;
}

function buildKPIs(shop, orders, kpiMap, fromDate, toDate, channel, sheetKpiTarget) {
  const gmv       = sumField(shop, [COL.SHOP_GMV]);
  const expense   = sumField(shop, [COL.SHOP_EXPENSE]);
  const nmv       = sumField(shop, [COL.SHOP_NMV]);
  const ordersN   = sumField(shop, [COL.SHOP_ORDERS]);
  const customers = sumField(shop, [COL.SHOP_CUSTOMERS]);

  const roas = expense > 0 ? +(gmv / expense).toFixed(2)          : 0;
  const acos = gmv    > 0 ? +((expense / gmv) * 100).toFixed(1)   : 0;
  const aov  = ordersN > 0 ? +(gmv / ordersN).toFixed(0)           : 0;

  const completedOrders = orders.filter(r => isStatus(r, STATUS.COMPLETED));
  const cpo = completedOrders.length > 0
              ? +(expense / completedOrders.length).toFixed(0) : 0;

  // ── KPI Target: ưu tiên sheet Actual & KPI, fallback KPI (Manually), fallback KPI_DAY ──
  let kpiTarget = (sheetKpiTarget && sheetKpiTarget > 0) ? sheetKpiTarget : 0;

  if (kpiTarget === 0) {
    try {
      getMonthsInRange(fromDate, toDate).forEach(ym => {
        const chs = channel === "all" ? ["tiktokshop", "shopee"] : [channel];
        chs.forEach(c => {
          const k = kpiMap[c + "_" + ym] || kpiMap["all_" + ym];
          if (k) kpiTarget += k.kpiMonth;
        });
      });
    } catch (e) {}
  }

  if (kpiTarget === 0) kpiTarget = sumField(shop, [COL.SHOP_KPI_DAY]);

  // % đạt KPI = GMV từ order / KPI target
  const kpiAchieve = kpiTarget > 0 ? +((gmv / kpiTarget) * 100).toFixed(1) : 0;

  // THÊM: NMV dùng cùng KPI target với GMV
  const nmvKpiAchieve = kpiTarget > 0 ? +((nmv / kpiTarget) * 100).toFixed(1) : 0;

  Logger.log("[buildKPIs] sheetKpiTarget=" + (sheetKpiTarget||0) +
             " kpiTarget=" + kpiTarget +
             " gmv=" + gmv +
             " kpiAchieve=" + kpiAchieve + "%");

// ── Helper đếm unique Order ID theo status ──────────────────
const ORDER_ID_FIELDS = [COL.ORD_ID, "Order ID", "Mã đơn hàng", "order_id", "OrderID"];

function getOrderId(r) {
  for (const f of ORDER_ID_FIELDS) {
    if (r[f] !== undefined && r[f] !== null && r[f] !== "") return String(r[f]);
  }
  return "";
}

function countUnique(statusList) {
  return new Set(
    orders
      .filter(r => isStatus(r, statusList))
      .map(r => getOrderId(r))
      .filter(id => id !== "")
  ).size;
}

const completed = countUnique(STATUS.COMPLETED);
const cancelled = countUnique(STATUS.CANCELLED);
const returned  = countUnique(STATUS.RETURNED);

const totalOrds = new Set(
  orders.map(r => getOrderId(r)).filter(id => id !== "")
).size || orders.length;

const completionRate = totalOrds > 0 ? +((completed / totalOrds) * 100).toFixed(1) : 0;
const cancelRate     = totalOrds > 0 ? +((cancelled / totalOrds) * 100).toFixed(1) : 0;

  const newCust    = orders.filter(r => String(r[COL.ORD_CUST_TYPE] || "").toLowerCase().includes("mới")).length;
  const returnCust = orders.filter(r => {
    const t = String(r[COL.ORD_CUST_TYPE] || "").toLowerCase();
    return t.includes("cũ") || t.includes("returning");
  }).length;

  return { gmv, expense, nmv, ordersN, customers, roas, acos, aov, cpo,
           kpiTarget, kpiAchieve,nmvKpiAchieve,completed, cancelled, returned, totalOrds,
           completionRate, cancelRate, newCust, returnCust };
}

function buildTrend(shop) {
  const by = {};
  shop.forEach(r => {
    const d = extractDate(r, [COL.SHOP_DATE]);
    if (!d) return;
    if (!by[d]) by[d] = { gmv:0, nmv:0, expense:0, orders:0, customers:0 };
    by[d].gmv       += parseNum(r[COL.SHOP_GMV]);
    by[d].nmv       += parseNum(r[COL.SHOP_NMV]);
    by[d].expense   += parseNum(r[COL.SHOP_EXPENSE]);
    by[d].orders    += parseNum(r[COL.SHOP_ORDERS]);
    by[d].customers += parseNum(r[COL.SHOP_CUSTOMERS]);
  });
  const dates = Object.keys(by).sort();
  const roasCapped = dates.map(d => {
    if (by[d].expense <= 0) return 0;
    return +(Math.min(by[d].gmv / by[d].expense, 50).toFixed(2));
  });

  const gmvArr = dates.map(d => by[d].gmv);

  return {
    labels: dates,
    gmv: gmvArr,
    nmv: dates.map(d => by[d].nmv),
    expense: dates.map(d => by[d].expense),
    orders: dates.map(d => by[d].orders),
    customers: dates.map(d => by[d].customers),
    roas: roasCapped
  };
}

function buildChannelCmp(allShop, fromTs, toTs) {
  const out = {};
  ["tiktokshop", "shopee"].forEach(ch => {
    const rows    = filterRows(allShop, fromTs, toTs, ch, COL.SHOP_DATE, COL.SHOP_CHANNEL);
    const gmv     = sumField(rows, [COL.SHOP_GMV]);
    const expense = sumField(rows, [COL.SHOP_EXPENSE]);
    out[ch] = {
      gmv,
      nmv:       sumField(rows, [COL.SHOP_NMV]),
      expense,
      orders:    sumField(rows, [COL.SHOP_ORDERS]),
      customers: sumField(rows, [COL.SHOP_CUSTOMERS]),
      roas:      expense > 0 ? +(gmv / expense).toFixed(2) : 0,
    };
  });
  return out;
}

// ── Top products by SKU ──────────────────────────────────────
// ════════════════════════════════════════════════════
// FIX 1 — Code.gs: buildTopProducts()
// Thêm tham số ratio, tính nmv + nmvRoas đúng
// ════════════════════════════════════════════════════

function buildTopProducts(prod, orders, nmvRatio) {
  // nmvRatio giữ nguyên tham số để không cần sửa caller, nhưng không dùng nữa

  const skuCancel = {}, skuTotal = {};
  orders.forEach(r => {
    const sku = String(r["Seller SKU"] || "").trim().toUpperCase();
    if (!sku) return;
    skuTotal[sku] = (skuTotal[sku] || 0) + 1;
    if (isStatus(r, STATUS.CANCELLED))
      skuCancel[sku] = (skuCancel[sku] || 0) + 1;
  });

  // SAU — chỉ tính qty từ COMPLETED orders
  const skuQty = {}, skuNmv = {};
  orders.forEach(r => {
    const sku = String(r[COL.ORD_SKU] || "").trim().toUpperCase();
    if (!sku) return;
    // NMV tính tất cả (không bị ảnh hưởng cancel)
    const nmv = parseNum(r[COL.ORD_NMV]) || 0;
    skuNmv[sku] = (skuNmv[sku] || 0) + nmv;
    // Quantity chỉ tính COMPLETED
    if (!isStatus(r, STATUS.COMPLETED)) return;
    const qty = parseNum(r[COL.ORD_QTY]) || 1;
    skuQty[sku] = (skuQty[sku] || 0) + qty;
  });  // ← lấy thêm skuNmv

  const by = {};
  prod.forEach(r => {
    const sku  = String(getField(r, "PROD_SKU",  "PROD_SKU")  || "").trim();
    const name = String(getField(r, "PROD_NAME", "PROD_NAME") || "").trim();
    const gmv  = parseNum(getField(r, "PROD_GMV",     "PROD_GMV"));
    const exp  = parseNum(getField(r, "PROD_EXPENSE", "PROD_EXPENSE"));
    const ch   = normalizeChannel(getField(r, "PROD_CHANNEL", "PROD_CHANNEL") || "");
    const key  = (sku || name); if (!key) return;
    const mapKey = key + "|" + ch;
    if (!by[mapKey]) by[mapKey] = { sku: sku||name, name, channel: ch, gmv: 0, expense: 0 };
    by[mapKey].gmv     += gmv;
    by[mapKey].expense += exp;
    if (!by[mapKey].name && name) by[mapKey].name = name;
    if (!by[mapKey].sku  && sku)  by[mapKey].sku  = sku;
  });

  return Object.values(by)
    .filter(p => p.sku)
    .sort((a, b) => b.gmv - a.gmv)
    .slice(0, 15)
    .map(p => {
      const skuUp = p.sku.toUpperCase();
      const qty   = skuQty[skuUp] || 0;
      const nmv   = skuNmv[skuUp] || 0;  // ← thực tế, không ước tính

      return {
        ...p,
        nmv,
        quantity:   qty,
        roas:       p.expense > 0 ? +(p.gmv / p.expense).toFixed(2) : 0,
        nmvRoas:    p.expense > 0 ? +(nmv   / p.expense).toFixed(2) : 0,
        nameShort:  p.name.length > 50 ? p.name.substring(0, 50) + "…" : p.name,
        cancelRate: skuTotal[skuUp] > 0
                    ? +((skuCancel[skuUp]||0) / skuTotal[skuUp] * 100).toFixed(1) : 0,
      };
    });
}

// ════════════════════════════════════════════════════
// FIX 2 — Code.gs: buildTopProductsByName()
// ════════════════════════════════════════════════════

function buildTopProductsByName(prod, orders, nmvRatio) {

  // ── Gom trực tiếp từ orders ──────────────────────
  const by = {};
  orders.forEach(r => {
    const name = String(r[COL.ORD_PRODUCT] || "").trim();
    if (!name || name === "#N/A" || name.startsWith("#")) return;

    const status = String(r[COL.ORD_STATUS] || "");
    const isCancelled = isStatus(r, STATUS.CANCELLED);
    const nmv  = parseNum(r[COL.ORD_NMV])  || 0;
    const gmv  = parseNum(r[COL.ORD_GMV])  || 0;
    const qty  = parseNum(r[COL.ORD_QTY])  || 1;
    const sku  = String(r[COL.ORD_SKU]     || "").trim();
    const key  = name.toLowerCase();

    if (!by[key]) by[key] = {
      name,
      displayName: name.length > 60 ? name.substring(0, 60) + "…" : name,
      gmv: 0, nmv: 0, quantity: 0,
      skus: new Set(),
      total: 0, cancelled: 0,
    };

    by[key].total++;
    by[key].gmv += gmv;
    const isCompleted = isStatus(r, STATUS.COMPLETED);
    if (!isCancelled) {
      by[key].nmv += nmv;
    }
    if (isCompleted) {
      by[key].quantity += qty;   // chỉ đếm qty khi COMPLETED
    }
    if (isCancelled) by[key].cancelled++;
    if (sku) by[key].skus.add(sku);
  });

  // ── Lấy expense từ prod để tính ROAS ─────────────
  const prodExpense = {};
  prod.forEach(r => {
    const name = String(getField(r, "PROD_NAME", "PROD_NAME") || "").trim();
    const exp  = parseNum(getField(r, "PROD_EXPENSE", "PROD_EXPENSE"));
    if (!name || name.startsWith("#")) return;
    const key = name.toLowerCase();
    prodExpense[key] = (prodExpense[key] || 0) + exp;
  });

  return Object.values(by)
    .sort((a, b) => b.nmv - a.nmv)
    .slice(0, 20)
    .map(p => {
      const key     = p.name.toLowerCase();
      const expense = prodExpense[key] || 0;
      return {
        name:        p.name,
        displayName: p.displayName,
        skuCount:    p.skus.size,
        gmv:         p.gmv,
        nmv:         p.nmv,
        expense,
        quantity:    p.quantity,
        roas:        expense > 0 ? +(p.gmv / expense).toFixed(2) : 0,
        nmvRoas:     expense > 0 ? +(p.nmv / expense).toFixed(2) : 0,
        cancelRate:  p.total > 0
                     ? +(p.cancelled / p.total * 100).toFixed(1) : 0,
      };
    });
}

function buildOrderHours(orders) {
  const by = {};
  orders.forEach(r => {
    const h    = String(r[COL.ORD_HOUR] || "");
    const sort = parseInt(r[COL.ORD_HOUR_SORT] || "99") || 99;
    if (!h) return;
    if (!by[h]) by[h] = { label: h, sort, count: 0, gmv: 0 };
    by[h].count++;
    by[h].gmv += parseNum(r[COL.ORD_GMV]);
  });
  return Object.values(by).sort((a, b) => a.sort - b.sort);
}

function buildOrderDays(orders) {
  const LABEL = { Monday:"Thứ 2", Tuesday:"Thứ 3", Wednesday:"Thứ 4",
                  Thursday:"Thứ 5", Friday:"Thứ 6", Saturday:"Thứ 7", Sunday:"CN" };
  const by = {};
  orders.forEach(r => {
    const day  = String(r[COL.ORD_WEEKDAY] || "");
    const sort = parseInt(r[COL.ORD_WEEKDAY_SORT] || "9") || 9;
    if (!day) return;
    if (!by[day]) by[day] = { label: LABEL[day] || day, sort, count: 0, gmv: 0 };
    by[day].count++;
    by[day].gmv += parseNum(r[COL.ORD_GMV]);
  });
  return Object.values(by).sort((a, b) => a.sort - b.sort);
}

function buildCustType(orders) {
  const by = {};
  orders.forEach(r => {
    const t = String(r[COL.ORD_CUST_TYPE] || "Không rõ");
    if (!by[t]) by[t] = { label: t, count: 0, gmv: 0 };
    by[t].count++;
    by[t].gmv += parseNum(r[COL.ORD_GMV]);
  });
  return Object.values(by).sort((a, b) => b.count - a.count);
}

function buildOrderStatus(orders) {
  const by = {};
  orders.forEach(r => {
    const s = String(r[COL.ORD_STATUS] || "");
    if (!s) return;
    if (!by[s]) by[s] = { status: s, count: 0 };
    by[s].count++;
  });
  return Object.values(by).sort((a, b) => b.count - a.count);
}

function buildPaymentMethods(orders) {
  const by = {};
  orders.forEach(r => {
    const m = (String(r[COL.ORD_PAYMENT] || "").trim()) || "Khác";
    if (!by[m]) by[m] = { method: m, count: 0 };
    by[m].count++;
  });
  return Object.values(by).sort((a, b) => b.count - a.count).slice(0, 8);
}

// ── Province Stats — tách city + tỉnh ───────────────────────
function buildProvinceStats(orders) {
  const by = {};
  orders.forEach(r => {
    const raw = String(r[COL.ORD_PROVINCE] || "").trim();
    if (!raw) return;
    const p = raw
      .replace(/^(thành\s*phố|tỉnh|tp\.?\s*|t\.)\s*/i, "")
      .trim() || raw;
    const gmv = parseNum(r[COL.ORD_GMV]);
    const qty = parseNum(r[COL.ORD_QTY]) || 1;
    const key = p.toLowerCase();
    if (!by[key]) by[key] = {
      province: p,
      isCity: isMajorCity(p),
      count: 0, gmv: 0, quantity: 0, completed: 0
    };
    by[key].count++;
    by[key].gmv      += gmv;
    by[key].quantity += qty;
    const s = String(r[COL.ORD_STATUS] || "").toUpperCase();
    if (STATUS.COMPLETED.some(x => s === x || s.includes(x))) by[key].completed++;
  });

  const all = Object.values(by)
    .sort((a, b) => b.gmv - a.gmv)
    .slice(0, 30)
    .map(p => ({
      ...p,
      completionRate: p.count > 0 ? +((p.completed / p.count) * 100).toFixed(1) : 0,
    }));

  return { all, cities: all.filter(p => p.isCity), others: all.filter(p => !p.isCity) };
}

function buildCustCohort(orders) {
  const by = {};
  orders.forEach(r => {
    const d = extractDate(r, [COL.ORD_DATE_JOIN, COL.ORD_DATE]);
    if (!d) return;
    const m = d.substring(0, 7);
    if (!by[m]) by[m] = { month: m, newCust: 0, returnCust: 0, total: 0 };
    const t = String(r[COL.ORD_CUST_TYPE] || "").toLowerCase();
    by[m].total++;
    if (t.includes("mới")) by[m].newCust++;
    else if (t.includes("cũ") || t.includes("returning")) by[m].returnCust++;
  });
  const months = Object.keys(by).sort();
  return {
    labels:     months,
    newCust:    months.map(m => by[m].newCust),
    returnCust: months.map(m => by[m].returnCust),
    total:      months.map(m => by[m].total),
  };
}

function buildAdsTrend(shop) {
  const by = {};
  shop.forEach(r => {
    const d = extractDate(r, [COL.SHOP_DATE]);
    if (!d) return;
    const m = d.substring(0, 7);
    if (!by[m]) by[m] = { gmv:0, nmv:0, expense:0, kpiDay:0 };
    by[m].gmv     += parseNum(r[COL.SHOP_GMV] || 0);
    by[m].nmv     += parseNum(r[COL.SHOP_NMV] || 0);
    by[m].expense += parseNum(r[COL.SHOP_EXPENSE] || 0);
    by[m].kpiDay  += parseNum(r[COL.SHOP_KPI_DAY] || 0);
  });
  const months = Object.keys(by).sort();
  return {
    labels:     months,
    gmvByMonth: months.map(m => by[m].gmv),
    nmvByMonth: months.map(m => by[m].nmv),
    expense:    months.map(m => by[m].expense),
    kpiDay:     months.map(m => by[m].kpiDay),
    roas:       months.map(m => by[m].expense > 0 ? +(by[m].gmv / by[m].expense).toFixed(2) : 0),
    acos:       months.map(m => by[m].gmv > 0 ? +((by[m].expense / by[m].gmv) * 100).toFixed(1) : 0),
  };
}

function buildRecentOrders(orders) {
  return orders
    .filter(r => {
      const gmv = parseNum(r[COL.ORD_GMV]);
      return (isStatus(r, STATUS.COMPLETED) || isStatus(r, STATUS.RETURNED)) && gmv > 0;
    })
    .sort((a, b) => rowDateTs(b, [COL.ORD_DATE_JOIN, COL.ORD_DATE]) -
                    rowDateTs(a, [COL.ORD_DATE_JOIN, COL.ORD_DATE]))
    .slice(0, 30)
    .map(r => ({
      orderId:  String(r[COL.ORD_ID]      || "").substring(0, 20),
      date:     extractDate(r, [COL.ORD_DATE_JOIN, COL.ORD_DATE]) || "",
      product:  String(r[COL.ORD_PRODUCT] || "").substring(0, 45),
      sku:      String(r[COL.ORD_SKU]     || ""),
      gmv:      parseNum(r[COL.ORD_GMV]),
      channel:  normalizeChannel(r[COL.ORD_CHANNEL]   || ""),
      custType: String(r[COL.ORD_CUST_TYPE] || ""),
      province: String(r[COL.ORD_PROVINCE]  || ""),
      status:   String(r[COL.ORD_STATUS]    || ""),
      payment:  String(r[COL.ORD_PAYMENT]   || ""),
    }));
}

function buildSkuChannel(prod) {
  const by = {};
  prod.forEach(r => {
    const sku  = String(getField(r, "PROD_SKU",  "PROD_SKU")  || "").trim();
    const name = String(getField(r, "PROD_NAME", "PROD_NAME") || "").trim();
    const ch   = normalizeChannel(getField(r, "PROD_CHANNEL", "PROD_CHANNEL") || "");
    const gmv  = parseNum(getField(r, "PROD_GMV",  "PROD_GMV"));
    const key  = sku || name;
    if (!key) return;
    if (!by[key]) by[key] = { sku: key, name, tiktokshop: 0, shopee: 0 };
    if (!by[key].name && name) by[key].name = name;
    by[key][ch] = (by[key][ch] || 0) + gmv;
  });
  return Object.values(by)
    .filter(p => p.tiktokshop + p.shopee > 0)
    .sort((a, b) => (b.tiktokshop + b.shopee) - (a.tiktokshop + a.shopee))
    .slice(0, 12);
}

// ============================================================
// INSIGHTS ENGINE
// ============================================================
function generateInsights(kpis, kpisPrev, delta, shop, orders) {
  const insights = [];
  const push = (type, icon, title, body, action) =>
    insights.push({ type, icon, title, body, action: action || null });

  if (kpis.kpiTarget > 0) {
    if (kpis.kpiAchieve >= 100) push("success","🏆","Đạt KPI!",
      `GMV đạt ${kpis.kpiAchieve}% mục tiêu tháng (${fmtNum(kpis.gmv)}₫ / ${fmtNum(kpis.kpiTarget)}₫)`, null);
    else if (kpis.kpiAchieve < 50) push("danger","🚨","Nguy cơ trượt KPI",
      `Mới đạt ${kpis.kpiAchieve}% — còn thiếu ${fmtNum(kpis.kpiTarget - kpis.gmv)}₫`, "Xem xu hướng");
    else push("warn","⚠️","Cần tăng tốc",
      `Đạt ${kpis.kpiAchieve}% KPI — cần thêm ${fmtNum(kpis.kpiTarget - kpis.gmv)}₫`, null);
  }

  if (delta.roas !== null) {
    if (delta.roas <= -20) push("danger","📉","ROAS giảm mạnh",
      `ROAS kỳ này ${kpis.roas}× — giảm ${Math.abs(delta.roas)}% so với kỳ trước`, "Xem quảng cáo");
    else if (delta.roas >= 20) push("success","📈","ROAS tăng tốt",
      `ROAS cải thiện +${delta.roas}% so với kỳ trước (${kpis.roas}×)`, null);
  }

  if (kpis.cancelRate > 15) push("danger","❌","Tỷ lệ hủy cao",
    `${kpis.cancelRate}% đơn bị hủy (${kpis.cancelled} đơn) — cần kiểm tra nguyên nhân`, "Xem đơn hàng");
  else if (kpis.cancelRate > 8) push("warn","⚡","Tỷ lệ hủy cần theo dõi",
    `${kpis.cancelRate}% đơn hủy — trên ngưỡng bình thường (< 8%)`, null);

  if (delta.gmv !== null) {
    if (delta.gmv >= 20) push("success","💰","GMV tăng trưởng tốt",
      `GMV tăng +${delta.gmv}% so với cùng kỳ trước`, null);
    else if (delta.gmv <= -15) push("warn","📊","GMV giảm so với kỳ trước",
      `Giảm ${Math.abs(delta.gmv)}% — từ ${fmtNum(kpisPrev.gmv)}₫ xuống ${fmtNum(kpis.gmv)}₫`, "Xem xu hướng");
  }

  const newRatio = kpis.newCust + kpis.returnCust > 0
    ? kpis.newCust / (kpis.newCust + kpis.returnCust) * 100 : 0;
  if (newRatio > 70) push("info","🆕","Phụ thuộc KH mới",
    `${newRatio.toFixed(0)}% là khách hàng mới — cần chiến lược giữ chân`, null);
  else if (newRatio < 20 && kpis.newCust + kpis.returnCust > 10)
    push("info","🔄","KH trung thành cao",
      `${(100-newRatio).toFixed(0)}% là KH quay lại — tín hiệu retention tốt`, null);

  if (delta.aov !== null && delta.aov >= 10) push("success","💎","AOV tăng",
    `Giá trị đơn trung bình tăng +${delta.aov}% so với kỳ trước`, null);

  return insights.slice(0, 6);
}

function fmtNum(n) {
  if (!n) return "0";
  if (n >= 1e9) return (n/1e9).toFixed(1) + "B";
  if (n >= 1e6) return (n/1e6).toFixed(1) + "M";
  if (n >= 1e3) return (n/1e3).toFixed(0) + "K";
  return Math.round(n).toLocaleString("vi-VN");
}

// ============================================================
// UTILS
// ============================================================

function isStatus(row, statusArr) {
  const s = String(row[COL.ORD_STATUS] || "").toUpperCase().trim();
  return statusArr.some(x => s === x || s.includes(x));
}

function dateToTs(dateStr, endOfDay) {
  try {
    const [y, m, d] = dateStr.split("-").map(Number);
    return endOfDay
      ? new Date(y, m-1, d, 23, 59, 59).getTime()
      : new Date(y, m-1, d,  0,  0,  0).getTime();
  } catch (e) { return 0; }
}

function tsToDateStr(ts) {
  const d = new Date(ts);
  return d.getFullYear() + "-" +
         String(d.getMonth()+1).padStart(2,"0") + "-" +
         String(d.getDate()).padStart(2,"0");
}

function rowDateTs(row, fields) {
  for (const f of fields) {
    const v = row[f];
    if (!v && v !== 0) continue;
    const d = parseDate(v);
    if (d && d.getTime() > 0) return d.getTime();
  }
  return 0;
}

function extractDate(row, fields) {
  for (const f of fields) {
    const v = row[f];
    if (!v) continue;
    if (/^\d{4}-\d{2}-\d{2}/.test(String(v))) return String(v).substring(0,10);
    const d = parseDate(v);
    if (d && d.getTime() > 0) {
      return d.getFullYear() + "-" +
             String(d.getMonth()+1).padStart(2,"0") + "-" +
             String(d.getDate()).padStart(2,"0");
    }
  }
  return "";
}

function parseDate(val) {
  if (!val) return null;
  if (val instanceof Date) return isNaN(val) ? null : val;
  const s = String(val).trim();
  if (!s) return null;
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
    const [y,m,d] = s.substring(0,10).split("-").map(Number);
    return new Date(y, m-1, d);
  }
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (dmy) return new Date(+dmy[3], +dmy[2]-1, +dmy[1]);
  if (/^\d{10,13}$/.test(s)) {
    const n = +s;
    return new Date(s.length === 10 ? n*1000 : n);
  }
  const fd = new Date(s);
  return isNaN(fd) ? null : fd;
}

function normalizeChannel(raw) {
  const s = String(raw || "").toLowerCase().trim();
  if (s.includes("tiktok")) return "tiktokshop";
  if (s.includes("shopee")) return "shopee";
  return s || "other";
}

function matchChannel(row, channel, channelCol) {
  if (channel === "all") return true;
  return normalizeChannel(row[channelCol] || "") === channel;
}

function sumField(arr, fields) {
  return arr.reduce((sum, r) => {
    for (const f of fields) {
      const v = r[f];
      if (v !== undefined && v !== null && v !== "") return sum + parseNum(v);
    }
    return sum;
  }, 0);
}

// ══════════════════════════════════════════════════════════════
// parseNum — FIX v2.1
// Xử lý đúng các định dạng số từ Google Sheets:
//   - Số thuần: 1234567
//   - Dấu thập phân: 1234567.89
//   - VN format (dấu chấm ngàn, phẩy thập phân): "1.234.567" → 1234567
//   - VN format với phẩy: "1.234,56" → 1234.56
//   - Có đơn vị: "1.234₫", "12%"
// ══════════════════════════════════════════════════════════════
function parseNum(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return isNaN(v) ? 0 : v;

  let s = String(v).trim();
  // Bỏ các ký tự đơn vị
  s = s.replace(/[₫$%\s]/g, "");
  if (s === "") return 0;

  // Case 1: Không có dấu phẩy, chỉ có dấu chấm
  if (!s.includes(",")) {
    // Nếu có nhiều hơn 1 dấu chấm → đây là dấu phân ngàn VN → bỏ hết
    const dots = (s.match(/\./g) || []).length;
    if (dots > 1) {
      // "1.234.567" → 1234567
      s = s.replace(/\./g, "");
    } else if (dots === 1) {
      // Kiểm tra: nếu phần sau dấu chấm có đúng 3 chữ số → dấu ngàn (VN)
      // ví dụ "1.234" → 1234, nhưng "1.5" → 1.5
      const parts = s.split(".");
      if (parts[1] && parts[1].length === 3 && parts[0].length >= 1) {
        // Khả năng cao là dấu phân ngàn VN (e.g. "1.234")
        // Nhưng cũng có thể là "0.234" — không phân biệt được chắc chắn
        // → dựa vào độ lớn: nếu phần nguyên > 0 và phần lẻ === 3 chữ số → coi là ngàn
        if (parseInt(parts[0]) > 0) {
          s = s.replace(/\./g, "");
        }
        // nếu parts[0] === "0" thì giữ nguyên "0.234"
      }
      // else: "1.5", "12.34" → giữ nguyên
    }
  } else {
    // Có dấu phẩy
    // Case: "1.234,56" → dấu chấm là ngàn, phẩy là thập phân
    if (s.includes(".") && s.lastIndexOf(".") < s.lastIndexOf(",")) {
      s = s.replace(/\./g, "").replace(",", ".");
    } else {
      // Case: "1,234,567" → dấu phẩy là ngàn (US format)
      // hoặc "1,5" → thập phân VN
      const commas = (s.match(/,/g) || []).length;
      if (commas > 1) {
        s = s.replace(/,/g, "");
      } else {
        // 1 dấu phẩy: "1,5" có thể là VN decimal hoặc "1,234" ngàn
        const parts = s.split(",");
        if (parts[1] && parts[1].length === 3) {
          s = s.replace(",", ""); // "1,234" → 1234
        } else {
          s = s.replace(",", "."); // "1,5" → 1.5
        }
      }
    }
  }

  const n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function isoYearMonth(val) {
  if (!val) return "";
  const s = String(val).trim();
  if (/^\d{4}-\d{2}$/.test(s)) return s;
  const d = parseDate(val);
  if (d && d.getTime() > 0) {
    return d.getFullYear() + "-" + String(d.getMonth()+1).padStart(2,"0");
  }
  return "";
}

function getMonthsInRange(fromDate, toDate) {
  const months = [];
  const cur = new Date(fromDate.substring(0,7) + "-01");
  const end = new Date(toDate.substring(0,7)   + "-01");
  while (cur <= end) {
    months.push(cur.getFullYear() + "-" + String(cur.getMonth()+1).padStart(2,"0"));
    cur.setMonth(cur.getMonth()+1);
  }
  return months;
}

function refreshCache() { getAllData(true); }

// ── TEST FUNCTION: chạy trực tiếp trong Apps Script editor để debug ──
function testProdData() {
  let ssId;
  try { ssId = getSpreadsheetId(); } catch(e) { ssId = SPREADSHEET_ID_FALLBACK; }
  const ss = SpreadsheetApp.openById(ssId);
  const rows = readSheet(ss, SHEETS.PRODUCT_MERGED);
  Logger.log("Total rows: " + rows.length);
  if (!rows.length) return;

  // Log tất cả keys
  Logger.log("COLUMNS: " + Object.keys(rows[0]).join(" | "));

  // Đếm rows có GMV > 0
  let nonZero = 0, totalGmv = 0;
  rows.forEach(r => {
    const v = r["Doanh thu (GMV)"];
    const n = parseNum(v);
    if (n > 0) { nonZero++; totalGmv += n; }
  });
  Logger.log("Non-zero GMV rows: " + nonZero + "/" + rows.length + "  totalGMV=" + totalGmv);

  // Log 5 rows đầu tiên có GMV > 0
  let count = 0;
  for (const r of rows) {
    const v = r["Doanh thu (GMV)"];
    const n = parseNum(v);
    if (n > 0) {
      Logger.log("ROW: SKU=" + r["Mã SKU"] + " NAME=" + String(r["Product name"]||"").substring(0,30) +
                 " GMV_RAW=[" + (typeof v) + "]" + JSON.stringify(v) + " PARSED=" + n);
      if (++count >= 5) break;
    }
  }

  // Nếu không có non-zero, log 5 rows đầu để xem raw
  if (nonZero === 0) {
    Logger.log("=== NO NON-ZERO GMV! Logging first 5 rows raw ===");
    for (let i = 0; i < Math.min(5, rows.length); i++) {
      Logger.log("RAW_ROW_" + i + ": " + JSON.stringify(rows[i]).substring(0, 300));
    }
  }
}

function buildQtyMaps(orders) {
  const skuQty    = {};
  const nameQty   = {};
  const skuToName = {};
  const skuNmv    = {};  // ← MỚI
  const nameNmv   = {};  // ← MỚI

  orders.forEach(r => {
    if (isStatus(r, STATUS.CANCELLED)) return;

    const sku  = String(r["Seller SKU"]   || "").trim().toUpperCase();
    const name = String(r["Product Name"] || "").trim();
    const qty  = parseNum(r["Quantity"]) || 1;
    const nmv  = parseNum(r[COL.ORD_NMV]) || 0;  // ← đọc trực tiếp

    if (sku) {
      skuQty[sku]  = (skuQty[sku]  || 0) + qty;
      skuNmv[sku]  = (skuNmv[sku]  || 0) + nmv;
      if (name && !skuToName[sku]) skuToName[sku] = name.toLowerCase();
    }
    if (name) {
      const nameKey = name.toLowerCase();
      nameQty[nameKey] = (nameQty[nameKey] || 0) + qty;
      nameNmv[nameKey] = (nameNmv[nameKey] || 0) + nmv;
    }
  });

  Logger.log("[buildQtyMaps] skus="  + Object.keys(skuQty).length
           + " names=" + Object.keys(nameQty).length);
  Logger.log("[buildQtyMaps] top5 SKU NMV: "
           + Object.entries(skuNmv).sort((a,b)=>b[1]-a[1]).slice(0,5)
             .map(([k,v]) => k + "=" + v).join(" | "));
  Logger.log("[buildQtyMaps] top5 Name NMV: "
           + Object.entries(nameNmv).sort((a,b)=>b[1]-a[1]).slice(0,5)
             .map(([k,v]) => k.substring(0,30) + "=" + v).join(" | "));

  return { skuQty, nameQty, skuToName, skuNmv, nameNmv };
}

function buildTopNameByQty(orders, limit) {
  limit = limit || 20;
  const map = {};

  orders.forEach(r => {
    const name = String(r["Product Name"] || "").trim();
    if (!name || name === "#N/A" || name.startsWith("#")) return;
    if (isStatus(r, STATUS.CANCELLED)) return;

    const key = name.toLowerCase();
    const qty = parseNum(r["Quantity"]) || 1;
    const gmv = parseNum(r[COL.ORD_GMV]) || 0;
    const nmv = parseNum(r[COL.ORD_NMV]) || 0; // ✅ thêm NMV

    if (!map[key]) map[key] = {
      name,
      displayName: name.length > 60 ? name.substring(0, 60) + "…" : name,
      quantity: 0, gmv: 0, nmv: 0, count: 0
    };
    map[key].quantity += qty;
    map[key].gmv      += gmv;
    map[key].nmv      += nmv; // ✅ cộng NMV
    map[key].count    += 1;
  });

  return Object.values(map)
    .sort((a, b) => b.quantity - a.quantity)
    .slice(0, limit);
}

function buildRevenueMatrix(orders) {
  const matrix = {};
  const monthSet = new Set();
  const productTotals = {};

  orders.forEach(r => {
    const name = String(r[COL.ORD_PRODUCT] || "").trim();
    if (!name || name === "#N/A" || name.startsWith("#")) return;
    if (isStatus(r, STATUS.CANCELLED)) return;

    const date = extractDate(r, [COL.ORD_DATE_JOIN, COL.ORD_DATE]);
    if (!date) return;
    const ym = date.substring(0, 7);

    // ✅ Chỉ lấy NMV từ Order merged, không fallback GMV
    const nmv = parseNum(r[COL.ORD_NMV]) || 0;
    if (nmv <= 0) return; // bỏ qua đơn không có NMV

    if (!matrix[name]) matrix[name] = {};
    matrix[name][ym] = (matrix[name][ym] || 0) + nmv;
    monthSet.add(ym);
    productTotals[name] = (productTotals[name] || 0) + nmv;
  });

  const months = Array.from(monthSet).sort();

  const fmtMonth = ym => {
    const [y, m] = ym.split("-");
    return "thg " + parseInt(m) + " " + y;
  };

  // ✅ Fix sort: giảm dần (cao → thấp)
  const products = Object.keys(productTotals)
    .sort((a, b) => productTotals[b] - productTotals[a]);

  const rows = products.map(name => {
    const row = { name, total: productTotals[name], cells: {} };
    months.forEach(ym => {
      row.cells[ym] = matrix[name][ym] || 0;
    });
    return row;
  });

  const colTotals = {};
  months.forEach(ym => {
    colTotals[ym] = products.reduce((s, name) => s + (matrix[name]?.[ym] || 0), 0);
  });
  const grandTotal = products.reduce((s, name) => s + productTotals[name], 0);

  return {
    months,
    monthLabels: months.map(fmtMonth),
    rows,
    colTotals,
    grandTotal,
  };
}
function buildOrderMatrix(orders) {
  const matrix = {};
  const monthSet = new Set();
  const productTotals = {};

  // ✅ Dedup: mỗi cặp (orderId, productName) chỉ đếm 1 lần
  const seen = new Set();

  orders.forEach(r => {
    const name = String(r[COL.ORD_PRODUCT] || "").trim();
    if (!name || name === "#N/A" || name.startsWith("#")) return;
    if (isStatus(r, STATUS.CANCELLED)) return;

    const date = extractDate(r, [COL.ORD_DATE_JOIN, COL.ORD_DATE]);
    if (!date) return;
    const ym = date.substring(0, 7);

    // ✅ Tạo key unique theo orderId + product + tháng
    const orderId = r[COL.ORD_ID]; // thay bằng field ID đơn hàng của bạn
    const dedupKey = `${orderId}__${name}__${ym}`;
    if (seen.has(dedupKey)) return;
    seen.add(dedupKey);

    if (!matrix[name]) matrix[name] = {};
    matrix[name][ym] = (matrix[name][ym] || 0) + 1;
    monthSet.add(ym);
    productTotals[name] = (productTotals[name] || 0) + 1;
  });

  const months = Array.from(monthSet).sort();

  const fmtMonth = ym => {
    const [y, m] = ym.split("-");
    return "thg " + parseInt(m) + " " + y;
  };

  const products = Object.keys(productTotals)
    .sort((a, b) => productTotals[b] - productTotals[a]);

  const rows = products.map(name => {
    const row = { name, total: productTotals[name], cells: {} };
    months.forEach(ym => {
      row.cells[ym] = matrix[name][ym] || 0;
    });
    return row;
  });

  const colTotals = {};
  months.forEach(ym => {
    colTotals[ym] = products.reduce((s, name) => s + (matrix[name]?.[ym] || 0), 0);
  });
  const grandTotal = products.reduce((s, name) => s + productTotals[name], 0);

  return {
    months,
    monthLabels: months.map(fmtMonth),
    rows,
    colTotals,
    grandTotal,
  };
}
// ============================================================
//  ARKO FACEBOOK INSIGHTS MODULE — Tích hợp vào Ecom Dashboard
//  Thêm vào cuối file Code.gs hiện tại (sau buildRevenueMatrix)
//  Version: 1.0
// ============================================================

// ─────────────────────────────────────────────────────────────
//  CONFIG FACEBOOK SPREADSHEET
//  Điền Spreadsheet ID của file Facebook data vào Script Properties
//  Key: "FB_SPREADSHEET_ID"
// ─────────────────────────────────────────────────────────────
const FB_SPREADSHEET_ID_FALLBACK = "1kR1-USpdyNo4M8rEvOzYdAxhGFLljWIHHdqJxJG75CM";

const FB_SHEETS = {
  DAILY:      "Page_Daily_Metrics",
  POSTS:      "Posts_Performance",
  CITY:       "Audience_City_Stats",
  COUNTRY:    "Audience_Country_Stats",
  IMPRESSION: "Page_impressions_unique_analytics",
};

// Tên cột khớp với file Excel Facebook của bạn
const FB_COL = {
  // Page_Daily_Metrics
  DATE:              "Date",
  PAGE_FOLLOWS:      "page_follows",
  DAILY_FOLLOWS:     "page_daily_follows",
  PAGE_VIEWS:        "page_views_total",
  MEDIA_VIEW:        "page_media_view",
  VIDEO_VIEWS:       "page_video_views",
  POST_ENGAGEMENTS:  "page_post_engagements",
  IMPRESSIONS_UNIQUE:"page_impressions_unique",
  IMPRESSIONS_PAID:  "page_impressions_paid_unique",
  POSTS_IMPRESSIONS: "page_posts_impressions",
  POSTS_IMP_PAID:    "page_posts_impressions_paid",
  POSTS_IMP_ORGANIC: "page_posts_impressions_organic_unique",
  REACT_LIKE:        "page_actions_post_reactions_like_total",
  REACT_LOVE:        "page_actions_post_reactions_love_total",

  // Posts_Performance
  POST_ID:           "post_id",
  POST_TIME:         "created_time",
  POST_TYPE:         "type",
  POST_MSG:          "message",
  POST_PICTURE:      "full_picture",
  POST_CLICKS:       "clicks",
  POST_MEDIA_VIEW:   "media_view",
  POST_IMP_UNIQUE:   "post_impressions_unique",
  POST_IMP_PAID:     "post_impressions_paid_unique",
  POST_IMP_ORGANIC:  "post_impressions_organic_unique",
  POST_COMMENTS:     "comments",
  POST_LIKES:        "likes",
  POST_SHARES:       "shares",
  POST_REACTIONS:    "reactions_total_count",
  POST_PERMALINK:    "permalink",

  // Audience
  CITY:              "City",
  COUNTRY:           "Country",
  FOLLOWERS:         "Followers",

  // Impression split
  IMP_TYPE:          "Type",
  IMP_POST_UNIQUE:   "page_posts_impressions_unique",
  IMP_PAGE_UNIQUE:   "page_impressions_unique",
};

// ─────────────────────────────────────────────────────────────
//  CACHE LAYER cho Facebook (tách riêng khỏi cache Ecom)
// ─────────────────────────────────────────────────────────────
const FB_CACHE_KEY = "arko_fb_v1";
const FB_CACHE_TTL = 300; // 5 phút

function getFbSpreadsheetId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty("FB_SPREADSHEET_ID") || FB_SPREADSHEET_ID_FALLBACK;
}

function loadFbData(forceRefresh) {
  const cache = CacheService.getScriptCache();

  if (!forceRefresh) {
    try {
      const meta = cache.get(FB_CACHE_KEY + "_meta");
      if (meta) {
        const { chunks } = JSON.parse(meta);
        const keys = Array.from({ length: chunks }, (_, i) => FB_CACHE_KEY + "_" + i);
        const cached = cache.getAll(keys);
        if (Object.keys(cached).length === chunks) {
          const json = keys.map(k => cached[k]).join("");
          Logger.log("[FB Cache HIT] " + Math.round(json.length / 1024) + "KB");
          return JSON.parse(json);
        }
      }
    } catch (ex) {
      Logger.log("[FB Cache error] " + ex.message);
    }
  }

  Logger.log("[FB Cache MISS] Loading from Sheets...");
  const data = loadFbFromSheets();

  // Ghi cache (dùng lại CACHE_CHUNK từ hệ thống chính)
  try {
    const json = JSON.stringify(data);
    const chunkSize = CACHE_CHUNK || 80000;
    const totalChunks = Math.ceil(json.length / chunkSize);
    const pairs = { [FB_CACHE_KEY + "_meta"]: JSON.stringify({ chunks: totalChunks }) };
    for (let i = 0; i < totalChunks; i++) {
      pairs[FB_CACHE_KEY + "_" + i] = json.substring(i * chunkSize, (i + 1) * chunkSize);
    }
    const pairKeys = Object.keys(pairs);
    for (let i = 0; i < pairKeys.length; i += 15) {
      const batch = {};
      pairKeys.slice(i, i + 15).forEach(k => { batch[k] = pairs[k]; });
      cache.putAll(batch, FB_CACHE_TTL);
    }
  } catch (ex) {
    Logger.log("[FB Cache write error] " + ex.message);
  }

  return data;
}

function loadFbFromSheets() {
  const ss = SpreadsheetApp.openById(getFbSpreadsheetId());

  const daily      = readSheet(ss, FB_SHEETS.DAILY);      // dùng lại readSheet() từ hệ thống chính
  const posts      = readSheet(ss, FB_SHEETS.POSTS);
  const city       = readSheet(ss, FB_SHEETS.CITY);
  const country    = readSheet(ss, FB_SHEETS.COUNTRY);
  const impression = readSheet(ss, FB_SHEETS.IMPRESSION);

  Logger.log("[FB Loaded] daily=" + daily.length + " posts=" + posts.length +
             " city=" + city.length + " country=" + country.length +
             " impression=" + impression.length);

  return {
    daily, posts, city, country, impression,
    loadedAt: new Date().toLocaleString("vi-VN", { timeZone: "Asia/Ho_Chi_Minh" }),
  };
}

function clearFbCache() {
  const cache = CacheService.getScriptCache();
  cache.remove(FB_CACHE_KEY + "_meta");
  for (let i = 0; i < 30; i++) cache.remove(FB_CACHE_KEY + "_" + i);
  Logger.log("[FB Cache CLEARED]");
  return { success: true };
}

// ─────────────────────────────────────────────────────────────
//  MAIN FACEBOOK API — Gọi từ frontend
// ─────────────────────────────────────────────────────────────

/**
 * Hàm chính được frontend gọi qua google.script.run
 * @param {string} fromDate  - "2026-02-11"
 * @param {string} toDate    - "2026-03-12"
 * @param {boolean} forceRefresh
 */
function getFbInsights(fromDate, toDate, forceRefresh) {
  try {
    const data    = loadFbData(forceRefresh || false);

    // ── AUTO-DETECT available date range ──────────────────
    const allDates = data.daily
      .map(r => parseDate(r[FB_COL.DATE]))
      .filter(d => d && !isNaN(d.getTime()))
      .sort((a, b) => a - b);

    const availableFrom = allDates.length ? allDates[0] : null;
    const availableTo   = allDates.length ? allDates[allDates.length - 1] : null;

    // Nếu fromDate vượt quá dữ liệu → fallback về 30 ngày cuối có data
    let effectiveFrom = fromDate;
    let effectiveTo   = toDate;
    let dateAdjusted  = false;

    if (availableTo) {
      const reqFrom = dateToTs(fromDate, false);
      const reqTo   = dateToTs(toDate,   true);
      const dataTo  = availableTo.getTime();
      const dataFrom= availableFrom.getTime();

      if (reqFrom > dataTo || reqTo < dataFrom) {
        // Range không overlap → fallback về 30 ngày cuối
        effectiveTo   = tsToDateStr(dataTo);
        const fallbackFrom = new Date(dataTo);
        fallbackFrom.setDate(fallbackFrom.getDate() - 29);
        effectiveFrom = tsToDateStr(Math.max(fallbackFrom.getTime(), dataFrom));
        dateAdjusted  = true;
        Logger.log("[FB] Date range adjusted: " + fromDate + "~" + toDate + 
                   " → " + effectiveFrom + "~" + effectiveTo + " (no data in requested range)");
      }
    }

    const fromTs  = dateToTs(effectiveFrom, false);
    const toTs    = dateToTs(effectiveTo,   true);
    // ── End auto-detect ───────────────────────────────────

    const dayCount   = Math.round((toTs - fromTs) / 86400000);
    const prevFromTs = fromTs - (dayCount + 1) * 86400000;
    const prevToTs   = fromTs - 86400000;

    const dailyFiltered = data.daily.filter(r => {
      const d = parseDate(r[FB_COL.DATE]);
      return d && d.getTime() >= fromTs && d.getTime() <= toTs;
    });
    const dailyPrev = data.daily.filter(r => {
      const d = parseDate(r[FB_COL.DATE]);
      return d && d.getTime() >= prevFromTs && d.getTime() <= prevToTs;
    });

    const postsFiltered = data.posts.filter(r => {
      const d = parseDate(r[FB_COL.POST_TIME]);
      return d && d.getTime() >= fromTs && d.getTime() <= toTs;
    });

    const impFiltered = data.impression.filter(r => {
      const d = parseDate(r[FB_COL.DATE]);
      return d && d.getTime() >= fromTs && d.getTime() <= toTs;
    });

    const latestCityDate = _latestDate(data.city, FB_COL.DATE);
    const cityRows = latestCityDate
      ? data.city.filter(r => {
          const d = parseDate(r[FB_COL.DATE]);
          return d && d.toDateString() === latestCityDate.toDateString();
        })
      : [];

    const kpis    = _buildFbKpis(dailyFiltered);
    const kpisPrev= _buildFbKpis(dailyPrev);
    const delta   = _buildFbDelta(kpis, kpisPrev);

    return {
      kpis,
      delta,
      trend:        _buildFbTrend(dailyFiltered),
      paidOrganic:  _buildPaidOrganic(impFiltered),
      topPosts:     _buildTopPosts(postsFiltered),
      postTypes:    _buildPostTypes(postsFiltered),
      topCities:    _buildTopCities(cityRows),
      reactions:    _buildReactions(postsFiltered),
      funnelData:   _buildFunnel(kpis),
      insights:     _buildFbInsights(kpis, kpisPrev, delta, postsFiltered),
      genderData:   _buildGenderData(cityRows),
      ageData:      [],
      postHours:    _buildPostHours(postsFiltered),
      // ── Thêm: thông tin range thực tế ──
      availableRange: {
        from: availableFrom ? tsToDateStr(availableFrom.getTime()) : null,
        to:   availableTo   ? tsToDateStr(availableTo.getTime())   : null,
      },
      dateAdjusted,
      meta: {
        from:      effectiveFrom,   // dùng effective, không phải requested
        to:        effectiveTo,
        requestedFrom: fromDate,
        requestedTo:   toDate,
        dayCount,
        dailyRows: dailyFiltered.length,
        postRows:  postsFiltered.length,
        loadedAt:  data.loadedAt,
        totalPosts: postsFiltered.length,
        pageFollowers: kpis.pageFollowers,
      },
    };

  } catch (e) {
    Logger.log("getFbInsights ERROR: " + e.message + "\n" + e.stack);
    throw new Error("Lỗi Facebook Insights: " + e.message);
  }
}

// ── Phân tích giờ đăng bài tốt nhất ─────────────────
function _buildPostHours(posts) {
  const by = {};
  posts.forEach(r => {
    const timeStr = String(r[FB_COL.POST_TIME] || '');
    if (!timeStr) return;
    const d = parseDate(timeStr);
    if (!d) return;
    const h = d.getHours();
    
    const imp = parseNum(r[FB_COL.POST_IMP_UNIQUE]);
    const eng = parseNum(r[FB_COL.POST_CLICKS]) + parseNum(r[FB_COL.POST_REACTIONS]);
    const er  = imp > 0 ? (eng / imp * 100) : 0;
    
    if (!by[h]) by[h] = { hour: h, count: 0, totalEr: 0, totalImp: 0 };
    by[h].count++;
    by[h].totalEr  += er;
    by[h].totalImp += imp;
  });
  
  return Object.values(by)
    .map(h => ({
      hour:   h.hour,
      count:  h.count,
      avgEr:  h.count > 0 ? +(h.totalEr / h.count).toFixed(2) : 0,
      avgImp: h.count > 0 ? Math.round(h.totalImp / h.count) : 0,
    }))
    .sort((a, b) => a.hour - b.hour);
}

// ── Gender data (từ city rows hoặc trả về rỗng) ──────
// FB Graph API không trả gender qua sheet hiện tại
// Trả về array rỗng để frontend không crash
function _buildGenderData(rows) {
  // Nếu sau này có sheet gender, parse ở đây
  return [];
}

// ─────────────────────────────────────────────────────────────
//  KPI AGGREGATION
// ─────────────────────────────────────────────────────────────

function _buildFbKpis(rows) {
  if (!rows.length) return _emptyFbKpis();

  const sumFb = key => rows.reduce((s, r) => s + (parseNum(r[key]) || 0), 0);
  const lastVal = key => {
    for (let i = rows.length - 1; i >= 0; i--) {
      const v = parseNum(rows[i][key]);
      if (v > 0) return v;
    }
    return 0;
  };

  const totalImp   = sumFb(FB_COL.POSTS_IMPRESSIONS);
  const paidImp    = sumFb(FB_COL.POSTS_IMP_PAID);
  const organicImp = totalImp - paidImp;
  const totalEng   = sumFb(FB_COL.POST_ENGAGEMENTS);
  const organicReach = sumFb(FB_COL.POSTS_IMP_ORGANIC);
  const reach      = sumFb(FB_COL.IMPRESSIONS_UNIQUE);
  const pageFollowers = lastVal(FB_COL.PAGE_FOLLOWS);
  const newFollows = sumFb(FB_COL.DAILY_FOLLOWS);
  const pageViews  = sumFb(FB_COL.PAGE_VIEWS);
  const videoViews = sumFb(FB_COL.VIDEO_VIEWS);
  const mediaViews = sumFb(FB_COL.MEDIA_VIEW);
  const reactLike  = sumFb(FB_COL.REACT_LIKE);
  const reactLove  = sumFb(FB_COL.REACT_LOVE);

  const er = totalImp > 0 ? +((totalEng / totalImp) * 100).toFixed(2) : 0;
  const organicReachPct = reach > 0 ? +((organicReach / reach) * 100).toFixed(2) : 0;
  const paidPct  = totalImp > 0 ? +((paidImp / totalImp) * 100).toFixed(1) : 0;
  const freq     = reach > 0 ? +(totalImp / reach).toFixed(2) : 0;

  return {
    pageFollowers, newFollows, pageViews,
    totalImpressions: totalImp,
    paidImpressions:  paidImp,
    organicImpressions: organicImp,
    organicReach, reach,
    totalEngagements: totalEng,
    engagementRate: er,
    organicReachPct,
    paidPct,
    frequency: freq,
    videoViews, mediaViews,
    reactLike, reactLove,
    totalReactions: reactLike + reactLove,
  };
}

function _emptyFbKpis() {
  return {
    pageFollowers:0, newFollows:0, pageViews:0,
    totalImpressions:0, paidImpressions:0, organicImpressions:0,
    organicReach:0, reach:0, totalEngagements:0,
    engagementRate:0, organicReachPct:0, paidPct:0,
    frequency:0, videoViews:0, mediaViews:0,
    reactLike:0, reactLove:0, totalReactions:0,
  };
}

function _buildFbDelta(cur, prev) {
  const keys = ["pageFollowers","newFollows","totalImpressions","totalEngagements",
                "engagementRate","organicReach","videoViews","pageViews"];
  const d = {};
  keys.forEach(k => {
    const c = cur[k] || 0, p = prev[k] || 0;
    d[k] = p > 0 ? +((c - p) / p * 100).toFixed(1) : null;
  });
  return d;
}

// ─────────────────────────────────────────────────────────────
//  TREND (hàng ngày)
// ─────────────────────────────────────────────────────────────

function _buildFbTrend(rows) {
  const by = {};
  rows.forEach(r => {
    const d = extractDate(r, [FB_COL.DATE]);  // dùng lại extractDate() từ hệ thống chính
    if (!d) return;
    if (!by[d]) by[d] = {
      impressions: 0, engagements: 0, follows: 0,
      videoViews: 0, pageViews: 0, paidImp: 0
    };
    by[d].impressions  += parseNum(r[FB_COL.POSTS_IMPRESSIONS]);
    by[d].engagements  += parseNum(r[FB_COL.POST_ENGAGEMENTS]);
    by[d].follows      += parseNum(r[FB_COL.DAILY_FOLLOWS]);
    by[d].videoViews   += parseNum(r[FB_COL.VIDEO_VIEWS]);
    by[d].pageViews    += parseNum(r[FB_COL.PAGE_VIEWS]);
    by[d].paidImp      += parseNum(r[FB_COL.POSTS_IMP_PAID]);
  });

  const dates = Object.keys(by).sort();
  return {
    labels:      dates,
    impressions: dates.map(d => by[d].impressions),
    engagements: dates.map(d => by[d].engagements),
    follows:     dates.map(d => by[d].follows),
    videoViews:  dates.map(d => by[d].videoViews),
    pageViews:   dates.map(d => by[d].pageViews),
    paidImp:     dates.map(d => by[d].paidImp),
    organicImp:  dates.map(d => by[d].impressions - by[d].paidImp),
    er:          dates.map(d => {
      const imp = by[d].impressions;
      const eng = by[d].engagements;
      return imp > 0 ? +((eng / imp) * 100).toFixed(2) : 0;
    }),
  };
}

// ─────────────────────────────────────────────────────────────
//  PAID vs ORGANIC (từ sheet impression)
// ─────────────────────────────────────────────────────────────

function _buildPaidOrganic(rows) {
  const by = {};   // by[date][type] = { postsImp, pageImp }
  rows.forEach(r => {
    const d    = extractDate(r, [FB_COL.DATE]);
    const type = String(r[FB_COL.IMP_TYPE] || "").trim(); // "Paid" hoặc "Organic"
    if (!d || !type) return;
    const key = d + "_" + type;
    if (!by[key]) by[key] = { date: d, type, postsImp: 0, pageImp: 0 };
    by[key].postsImp += parseNum(r[FB_COL.IMP_POST_UNIQUE]);
    by[key].pageImp  += parseNum(r[FB_COL.IMP_PAGE_UNIQUE]);
  });

  const grouped = {};
  Object.values(by).forEach(v => {
    if (!grouped[v.date]) grouped[v.date] = { Paid: { postsImp: 0, pageImp: 0 }, Organic: { postsImp: 0, pageImp: 0 } };
    if (grouped[v.date][v.type]) {
      grouped[v.date][v.type].postsImp += v.postsImp;
      grouped[v.date][v.type].pageImp  += v.pageImp;
    }
  });

  const dates = Object.keys(grouped).sort();
  return {
    labels:          dates,
    paidPostsImp:    dates.map(d => grouped[d].Paid.postsImp),
    organicPostsImp: dates.map(d => grouped[d].Organic.postsImp),
    paidPageImp:     dates.map(d => grouped[d].Paid.pageImp),
    organicPageImp:  dates.map(d => grouped[d].Organic.pageImp),
  };
}

// ─────────────────────────────────────────────────────────────
//  TOP POSTS
// ─────────────────────────────────────────────────────────────

function _buildTopPosts(posts, limit) {
  limit = limit || 10;
  return posts
    .map(r => {
      const imp   = parseNum(r[FB_COL.POST_IMP_UNIQUE]);
      const eng   = parseNum(r[FB_COL.POST_CLICKS]) +
                    parseNum(r[FB_COL.POST_REACTIONS]) +
                    parseNum(r[FB_COL.POST_COMMENTS]) +
                    parseNum(r[FB_COL.POST_SHARES]);
      return {
        postId:      String(r[FB_COL.POST_ID] || ""),
        createdTime: extractDate(r, [FB_COL.POST_TIME]) || "",
        type:        String(r[FB_COL.POST_TYPE] || ""),
        message:     String(r[FB_COL.POST_MSG] || "").substring(0, 100).replace(/\n/g, " "),
        permalink:   String(r[FB_COL.POST_PERMALINK] || ""),
        thumbnail:   String(r[FB_COL.POST_PICTURE] || ""), 
        mediaView:   parseNum(r[FB_COL.POST_MEDIA_VIEW]),
        impressions: imp,
        clicks:      parseNum(r[FB_COL.POST_CLICKS]),
        likes:       parseNum(r[FB_COL.POST_LIKES]),
        comments:    parseNum(r[FB_COL.POST_COMMENTS]),
        shares:      parseNum(r[FB_COL.POST_SHARES]),
        reactions:   parseNum(r[FB_COL.POST_REACTIONS]),
        engagements: eng,
        er:          imp > 0 ? +((eng / imp) * 100).toFixed(2) : 0,
        paidImp:     parseNum(r[FB_COL.POST_IMP_PAID]),
        organicImp:  parseNum(r[FB_COL.POST_IMP_ORGANIC]),
        organicReachPct: imp > 0
          ? +((parseNum(r[FB_COL.POST_IMP_ORGANIC]) / imp) * 100).toFixed(1) : 0,
      };
    })
    .sort((a, b) => b.mediaView - a.mediaView)
    .slice(0, limit);
}

// ─────────────────────────────────────────────────────────────
//  POST TYPES
// ─────────────────────────────────────────────────────────────

function _buildPostTypes(posts) {
  const by = {};
  posts.forEach(r => {
    const t   = String(r[FB_COL.POST_TYPE] || "unknown").toLowerCase();
    const imp = parseNum(r[FB_COL.POST_IMP_UNIQUE]);
    const eng = parseNum(r[FB_COL.POST_CLICKS]) + parseNum(r[FB_COL.POST_REACTIONS]);
    if (!by[t]) by[t] = { type: t, count: 0, impressions: 0, engagements: 0, mediaViews: 0 };
    by[t].count++;
    by[t].impressions  += imp;
    by[t].engagements  += eng;
    by[t].mediaViews   += parseNum(r[FB_COL.POST_MEDIA_VIEW]);
  });

  const total = posts.length || 1;
  return Object.values(by).map(p => ({
    ...p,
    pct:  +((p.count / total) * 100).toFixed(1),
    avgImp: p.count > 0 ? Math.round(p.impressions / p.count) : 0,
    avgEr:  p.impressions > 0 ? +((p.engagements / p.impressions) * 100).toFixed(2) : 0,
  })).sort((a, b) => b.count - a.count);
}

// ─────────────────────────────────────────────────────────────
//  TOP CITIES
// ─────────────────────────────────────────────────────────────

function _buildTopCities(rows, limit) {
  limit = limit || 15;
  const by = {};
  rows.forEach(r => {
    const city = String(r[FB_COL.CITY] || "").trim();
    if (!city) return;
    const key = city.toLowerCase();
    by[key] = {
      city,
      followers: parseNum(r[FB_COL.FOLLOWERS]),
    };
  });

  const sorted = Object.values(by).sort((a, b) => b.followers - a.followers);
  const max = sorted[0] ? sorted[0].followers : 1;

  return sorted.slice(0, limit).map(c => ({
    ...c,
    pct: +((c.followers / max) * 100).toFixed(1),
  }));
}

// ─────────────────────────────────────────────────────────────
//  REACTIONS BREAKDOWN
// ─────────────────────────────────────────────────────────────

function _buildReactions(posts) {
  let like = 0, love = 0, wow = 0, haha = 0, sad = 0, angry = 0;
  posts.forEach(r => {
    like  += parseNum(r["reaction_LIKE"]  || r["reaction_like"]  || 0);
    love  += parseNum(r["reaction_LOVE"]  || r["reaction_love"]  || 0);
    wow   += parseNum(r["reaction_WOW"]   || r["reaction_wow"]   || 0);
    haha  += parseNum(r["reaction_HAHA"]  || r["reaction_haha"]  || 0);
    sad   += parseNum(r["reaction_SAD"]   || r["reaction_sad"]   || 0);
    angry += parseNum(r["reaction_ANGRY"] || r["reaction_angry"] || 0);
  });
  const total = like + love + wow + haha + sad + angry || 1;
  return [
    { type: "Like",  emoji: "👍", count: like,  pct: +((like  / total) * 100).toFixed(1) },
    { type: "Love",  emoji: "❤️", count: love,  pct: +((love  / total) * 100).toFixed(1) },
    { type: "Wow",   emoji: "😮", count: wow,   pct: +((wow   / total) * 100).toFixed(1) },
    { type: "Haha",  emoji: "😂", count: haha,  pct: +((haha  / total) * 100).toFixed(1) },
    { type: "Sad",   emoji: "😢", count: sad,   pct: +((sad   / total) * 100).toFixed(1) },
    { type: "Angry", emoji: "😠", count: angry, pct: +((angry / total) * 100).toFixed(1) },
  ].filter(r => r.count > 0).sort((a, b) => b.count - a.count);
}

// ─────────────────────────────────────────────────────────────
//  FUNNEL
// ─────────────────────────────────────────────────────────────

function _buildFunnel(kpis) {
  return [
    { label: "Impressions",   value: kpis.totalImpressions,  icon: "📢" },
    { label: "Reach (Unique)",value: kpis.reach,             icon: "👁️" },
    { label: "Engagements",   value: kpis.totalEngagements,  icon: "💬" },
    { label: "Page Views",    value: kpis.pageViews,         icon: "🔗" },
    { label: "New Follows",   value: kpis.newFollows,        icon: "➕" },
  ];
}

// ─────────────────────────────────────────────────────────────
//  INSIGHTS TỰ ĐỘNG
// ─────────────────────────────────────────────────────────────

function _buildFbInsights(kpis, prev, delta, posts) {
  const insights = [];
  const push = (type, icon, title, body) =>
    insights.push({ type, icon, title, body });

  // ER benchmark: 2% là tốt cho Facebook
  if (kpis.engagementRate >= 2) {
    push("success", "🎯", "ER tốt", `Engagement Rate ${kpis.engagementRate}% — trên mức trung bình (>2%)`);
  } else if (kpis.engagementRate < 1) {
    push("danger", "⚠️", "ER thấp", `ER chỉ ${kpis.engagementRate}% — cần cải thiện nội dung hoặc targeting`);
  }

  // Paid vs Organic
  if (kpis.paidPct > 95) {
    push("warn", "💸", "Phụ thuộc quảng cáo cao",
      `${kpis.paidPct}% impressions từ Paid — cần đẩy mạnh nội dung organic`);
  } else if (kpis.paidPct < 50 && kpis.totalImpressions > 0) {
    push("success", "🌱", "Organic tốt",
      `${100 - kpis.paidPct}% impressions từ Organic — nội dung đang lan tỏa tự nhiên`);
  }

  // Follows trend
  if (delta.newFollows !== null && delta.newFollows >= 20) {
    push("success", "📈", "Lượt follow tăng", `+${delta.newFollows}% so với kỳ trước`);
  } else if (delta.newFollows !== null && delta.newFollows <= -20) {
    push("warn", "📉", "Lượt follow giảm", `${delta.newFollows}% — cần kiểm tra nội dung gần đây`);
  }

  // Top post gợi ý
  if (posts.length > 0) {
    const topByEr = [...posts].sort((a, b) => {
      const erA = a[FB_COL.POST_IMP_UNIQUE] > 0
        ? (parseNum(a[FB_COL.POST_CLICKS]) + parseNum(a[FB_COL.POST_REACTIONS])) / parseNum(a[FB_COL.POST_IMP_UNIQUE]) : 0;
      const erB = a[FB_COL.POST_IMP_UNIQUE] > 0
        ? (parseNum(b[FB_COL.POST_CLICKS]) + parseNum(b[FB_COL.POST_REACTIONS])) / parseNum(b[FB_COL.POST_IMP_UNIQUE]) : 0;
      return erB - erA;
    })[0];

    if (topByEr) {
      push("info", "🏆", "Nội dung hiệu quả nhất",
        `"${String(topByEr[FB_COL.POST_MSG] || "").substring(0, 60)}…" — lượt xem ${parseNum(topByEr[FB_COL.POST_MEDIA_VIEW])}`);
    }
  }

  return insights.slice(0, 5);
}

// ─────────────────────────────────────────────────────────────
//  UTILITY (dùng nội bộ trong module này)
// ─────────────────────────────────────────────────────────────

function _latestDate(rows, dateKey) {
  let max = null;
  rows.forEach(r => {
    const d = parseDate(r[dateKey]);
    if (d && (!max || d > max)) max = d;
  });
  return max;
}

// ─────────────────────────────────────────────────────────────
//  ENTRY POINT — gọi từ frontend (tương tự getKpiSummary)
// ─────────────────────────────────────────────────────────────

/**
 * Hàm wrapper để frontend gọi qua google.script.run
 * Ví dụ: google.script.run.withSuccessHandler(cb).getFbData("2026-02-11","2026-03-12",false)
 */
function getFbData(fromDate, toDate, forceRefresh) {
  return getFbInsights(fromDate, toDate, forceRefresh);
}

/** Refresh cache Facebook (gọi từ menu hoặc trigger) */
function refreshFbCache() {
  loadFbData(true);
  return { success: true, loadedAt: new Date().toLocaleString("vi-VN") };
}

/** Test nhanh trong Apps Script editor */
function testFbInsights() {
  const result = getFbInsights("2026-02-11", "2026-03-12", true);
  Logger.log("=== FB INSIGHTS TEST ===");
  Logger.log("KPIs: " + JSON.stringify(result.kpis));
  Logger.log("Meta: " + JSON.stringify(result.meta));
  Logger.log("Top Posts: " + result.topPosts.length);
  Logger.log("Insights: " + result.insights.map(i => i.title).join(", "));
}

// ==========================================
// TIKTOK INSIGHTS DASHBOARD - BACKEND
// ==========================================

// Cache configuration
const CACHE_DURATION = 5 * 60 * 1000; // 5 minutes
var dataCache = null;
var postDataCache = null;
var audienceActivityCache = null;
var sheetValuesCache = {}; // Global cache for current execution to prevent multi-reads

// Sheet names - Will be auto-detected, but you can set manually if needed
var SHEET_NAME_PROFILE = null;
var SHEET_NAME_POSTS = null;
var SHEET_NAME_AUDIENCE_ACTIVITY = null;

// ==========================================
// SPREADSHEET ID MANAGEMENTS
// ==========================================

const SPREADSHEET_ID_KEY = 'TIKTOK_DASHBOARD_SPREADSHEET_ID';

/**
 * Get the target Spreadsheet object.
 * Priority: Script Properties > Active Spreadsheet (fallback for bound scripts)
 */
function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const storedId = props.getProperty(SPREADSHEET_ID_KEY);

  if (storedId && storedId.trim() !== '') {
    try {
      return SpreadsheetApp.openById(storedId.trim());
    } catch (e) {
      Logger.log(`⚠️ Could not open Spreadsheet ID "${storedId}": ${e.message}`);
      Logger.log('⚠️ Falling back to active spreadsheet...');
    }
  }

  // Fallback: bound script context
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  throw new Error(
    'Chưa cấu hình Spreadsheet ID. Vui lòng chạy setSpreadsheetId() từ menu hoặc gọi ' +
    'PropertiesService.getScriptProperties().setProperty("TIKTOK_DASHBOARD_SPREADSHEET_ID", "<your_id>")'
  );
}

/**
 * Save Spreadsheet ID via UI prompt (run from Apps Script editor or menu)
 */
function setupSpreadsheetId() {
  PropertiesService.getScriptProperties()
    .setProperty('TIKTOK_DASHBOARD_SPREADSHEET_ID', '1Mgjgzjf1KmGLG0wL60OtNofd0PvDhUnP-bOPAtiSn9s');
  Logger.log('✅ Done!');
}

function checkSpreadsheetId() {
  const id = PropertiesService.getScriptProperties()
    .getProperty('TIKTOK_DASHBOARD_SPREADSHEET_ID');
  Logger.log('ID hiện tại: ' + id);
}
/**
 * Get current Spreadsheet ID info (for debugging or sidebar display)
 */
function getSpreadsheetIdInfo() {
  const props = PropertiesService.getScriptProperties();
  const storedId = props.getProperty(SPREADSHEET_ID_KEY);

  if (!storedId) {
    return JSON.stringify({ status: 'not_set', message: 'Chưa cấu hình Spreadsheet ID' });
  }

  try {
    const ss = SpreadsheetApp.openById(storedId);
    return JSON.stringify({
      status: 'ok',
      id: storedId,
      name: ss.getName(),
      url: ss.getUrl()
    });
  } catch (e) {
    return JSON.stringify({ status: 'error', id: storedId, message: e.message });
  }
}

// ==========================================
// UTILITIES
// ==========================================

/**
 * Normalize header name for comparison
 */
function normalizeHeader(header) {
  return String(header)
    .toLowerCase()
    .replace(/\s+/g, '_')
    .replace(/[^a-z0-9_]/g, '')
    .trim();
}

/**
 * Check if headers array contains a header (flexible matching)
 */
function hasHeader(headers, searchTerms) {
  const normalizedHeaders = headers.map(normalizeHeader);
  return searchTerms.some(term => {
    const normalizedTerm = normalizeHeader(term);
    return normalizedHeaders.includes(normalizedTerm) ||
           normalizedHeaders.some(h => h.includes(normalizedTerm) || normalizedTerm.includes(h));
  });
}

/**
 * Get sheet values with per-execution cache
 */
function getSheetValuesCached_(sheetOrName) {
  const name = typeof sheetOrName === 'string' ? sheetOrName : sheetOrName.getName();
  if (sheetValuesCache[name]) return sheetValuesCache[name];

  const ss = getSpreadsheet_(); // ← changed
  const sheet = typeof sheetOrName === 'string' ? ss.getSheetByName(name) : sheetOrName;
  if (!sheet) return null;

  const values = sheet.getDataRange().getValues();
  sheetValuesCache[name] = values;
  return values;
}

// ==========================================
// SHEET AUTO-DETECTION
// ==========================================

/**
 * Auto-detect sheet containing TikTok Profile Insights data
 */
function detectProfileSheet() {
  if (SHEET_NAME_PROFILE) return SHEET_NAME_PROFILE;

  const ss = getSpreadsheet_(); // ← changed
  const sheets = ss.getSheets();

  const dateHeaders = ['date', 'ngày', 'day', 'time'];
  const followersHeaders = ['followers_count', 'followers', 'follower', 'total_followers', 'số_người_theo_dõi'];
  const viewsHeaders = ['video_views', 'views', 'view', 'total_views', 'lượt_xem'];
  const engagementHeaders = ['likes', 'comments', 'shares', 'like', 'comment', 'share'];

  Logger.log('[DETECT] Starting Profile sheet detection...');

  for (let sheet of sheets) {
    const sheetName = sheet.getName();

    if (sheetName.includes('_audience_') ||
        sheetName.includes('Admin') ||
        sheetName.includes('Token') ||
        sheetName.toLowerCase().includes('sub') ||
        sheetName.toLowerCase().includes('detail')) {
      Logger.log(`[DETECT] Skipping system sheet: "${sheetName}"`);
      continue;
    }

    try {
      const values = getSheetValuesCached_(sheet);
      if (!values || values.length <= 1) {
        Logger.log(`[DETECT] Sheet "${sheetName}" has no data rows`);
        continue;
      }

      const rawHeaders = values[0];
      const headers = rawHeaders.map(h => String(h));

      Logger.log(`[DETECT] Checking sheet "${sheetName}" with headers: ${headers.slice(0, 5).join(', ')}...`);

      const hasDate = hasHeader(headers, dateHeaders);
      const hasFollowers = hasHeader(headers, followersHeaders);
      const hasViews = hasHeader(headers, viewsHeaders);

      Logger.log(`[DETECT] "${sheetName}": date=${hasDate}, followers=${hasFollowers}, views=${hasViews}`);

      if (hasDate && (hasFollowers || hasViews)) {
        Logger.log(`✅ Auto-detected Profile sheet: "${sheetName}"`);
        SHEET_NAME_PROFILE = sheetName;
        return sheetName;
      }
    } catch (e) {
      Logger.log(`⚠️ Error checking sheet "${sheetName}": ${e.toString()}`);
      continue;
    }
  }

  // Fallback: Try common names
  Logger.log('[DETECT] Trying fallback names...');
  const commonNames = [
    'profile_insights',
    'Profile Insights',
    'TikTok_Insights',
    'Tiktok_Insights',
    '[Arko] Tiktok_Insights',
    'TikTok Insights',
    'Data',
    'Raw_data',
    'Raw Data'
  ];

  for (let name of commonNames) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log(`✅ Using fallback Profile sheet: "${name}"`);
      SHEET_NAME_PROFILE = name;
      return name;
    }
  }

  // Last resort: Use first sheet with data
  Logger.log('[DETECT] Trying first sheet with data as last resort...');
  for (let sheet of sheets) {
    const sheetName = sheet.getName();
    if (sheet.getLastRow() > 1) {
      Logger.log(`⚠️ Using first available sheet as fallback: "${sheetName}"`);
      SHEET_NAME_PROFILE = sheetName;
      return sheetName;
    }
  }

  throw new Error(
    'Không tìm thấy sheet chứa dữ liệu TikTok Profile Insights. ' +
    'Vui lòng đảm bảo sheet có các cột: date, followers_count (hoặc followers), video_views (hoặc views)'
  );
}

/**
 * Auto-detect sheet containing TikTok Post Data
 */
function detectPostSheet() {
  if (SHEET_NAME_POSTS) return SHEET_NAME_POSTS;

  const ss = getSpreadsheet_(); // ← changed
  const sheets = ss.getSheets();

  const itemIdHeaders = ['item_id', 'itemid', 'video_id', 'videoid', 'post_id', 'postid'];
  const viewsHeaders = ['video_views', 'views', 'view', 'total_views'];
  const engagementHeaders = ['likes', 'comments', 'shares', 'like', 'comment', 'share'];

  Logger.log('[DETECT] Starting Post sheet detection...');

  for (let sheet of sheets) {
    const sheetName = sheet.getName();

    if (sheetName === SHEET_NAME_PROFILE ||
        sheetName.includes('_audience_') ||
        sheetName.includes('Admin') ||
        sheetName.includes('Token') ||
        sheetName.toLowerCase().includes('sub') ||
        sheetName.toLowerCase().includes('detail')) {
      continue;
    }

    try {
      const values = getSheetValuesCached_(sheet);
      if (!values || values.length <= 1) continue;

      const headers = values[0].map(h => String(h));
      const hasItemId = hasHeader(headers, itemIdHeaders);
      const hasViews = hasHeader(headers, viewsHeaders);
      const hasEngagement = hasHeader(headers, engagementHeaders);

      if (hasItemId && (hasViews || hasEngagement)) {
        Logger.log(`✅ Auto-detected Post sheet: "${sheetName}"`);
        SHEET_NAME_POSTS = sheetName;
        return sheetName;
      }
    } catch (e) {
      Logger.log(`⚠️ Error checking sheet "${sheetName}": ${e.toString()}`);
      continue;
    }
  }

  // Fallback: Try common names
  const commonNames = ['post_data', 'Post Data', 'Posts', 'Videos'];
  for (let name of commonNames) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log(`✅ Using fallback Post sheet: "${name}"`);
      SHEET_NAME_POSTS = name;
      return name;
    }
  }

  Logger.log('⚠️ Post Data sheet not found. Post performance charts will show empty data.');
  return null;
}

/**
 * Auto-detect sheet containing TikTok Audience Activity data
 */
function detectAudienceActivitySheet() {
  if (SHEET_NAME_AUDIENCE_ACTIVITY) return SHEET_NAME_AUDIENCE_ACTIVITY;

  const ss = getSpreadsheet_(); // ← changed
  const sheets = ss.getSheets();
  const activityKeywords = ['audience_activity', 'audience activity', 'activity'];

  Logger.log('[DETECT] Starting Audience Activity sheet detection...');

  for (let sheet of sheets) {
    const sheetName = sheet.getName().toLowerCase();
    const hasActivityKeyword = activityKeywords.some(keyword => sheetName.includes(keyword));

    if (hasActivityKeyword) {
      try {
        const values = sheet.getDataRange().getValues();
        if (values.length <= 1) continue;

        const headers = values[0].map(h => String(h).toLowerCase());
        if (headers.includes('value')) {
          Logger.log(`✅ Auto-detected Audience Activity sheet: "${sheet.getName()}"`);
          SHEET_NAME_AUDIENCE_ACTIVITY = sheet.getName();
          return sheet.getName();
        }
      } catch (e) {
        Logger.log(`⚠️ Error checking sheet "${sheet.getName()}": ${e.toString()}`);
        continue;
      }
    }
  }

  // Fallback: Try common names
  const commonNames = [
    'profile_data_audience_activity',
    'Profile Data Audience Activity',
    'audience_activity',
    'Audience Activity'
  ];

  for (let name of commonNames) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      Logger.log(`✅ Using fallback Audience Activity sheet: "${name}"`);
      SHEET_NAME_AUDIENCE_ACTIVITY = name;
      return name;
    }
  }

  Logger.log('⚠️ Audience Activity sheet not found. KPI will show 0.');
  return null;
}

// ==========================================
// DASHBOARD DATA FUNCTIONS
// ==========================================

/**
 * Get initial dashboard state with filters and data
 */
function getInitialDashboardState(filters = {}, clientVersion = null) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getInitialDashboardState: START');

    try {
      detectProfileSheet();
      detectPostSheet();
    } catch (e) {
      Logger.log('⚠️ Sheet detection warning: ' + e.toString());
    }

    const filterOptionsJson = getFilterOptions();
    const filterOptions = JSON.parse(filterOptionsJson);

    const { data, headerMap, version } = getCachedProfileData_();

    if (clientVersion && version && clientVersion === version) {
      Logger.log('[PERF] Client has latest version. Skipping data transfer.');
      return JSON.stringify({
        status: 'not_modified',
        filterOptions: filterOptions,
        version: version
      });
    }

    const result = {
      status: 'success',
      filterOptions: filterOptions,
      rawData: { data, headerMap },
      version: version,
      serverTimeMs: new Date().getTime() - startTime
    };

    Logger.log(`[PERF] getInitialDashboardState: COMPLETED in ${result.serverTimeMs}ms`);
    return JSON.stringify(result);
  } catch (error) {
    Logger.log('[PERF] getInitialDashboardState: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi khởi tạo Dashboard: ' + error.toString() });
  }
}

/**
 * Get filter options from data
 */
function getFilterOptions() {
  try {
    Logger.log('getFilterOptions: START');
    const { data: profileData, headerMap: profileHeaderMap } = getCachedProfileData_();
    const dates = new Set(['All']);
    profileData.forEach(row => {
      if (row[profileHeaderMap.date]) dates.add(row[profileHeaderMap.date].toString());
    });

    const captions = new Set(['All']);
    try {
      const { data: postData, headerMap: postHeaderMap } = getCachedPostData_();
      const capIdx = postHeaderMap.caption;
      if (capIdx !== undefined) {
        postData.forEach(row => {
          const cap = row[capIdx];
          if (cap) captions.add(cap.toString());
        });
      }
    } catch(e) {
      Logger.log('Error getting captions for filter: ' + e.toString());
    }

    const result = {
      status: 'success',
      dates: Array.from(dates).sort(),
      captions: Array.from(captions).sort(),
      rowCount: profileData.length
    };

    Logger.log('getFilterOptions: SUCCESS');
    return JSON.stringify(result);
  } catch (error) {
    Logger.log('getFilterOptions: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: error.toString() });
  }
}

/**
 * Get dashboard data with filters
 */
function getDashboardData(filters = {}) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getDashboardData: START');

    try {
      detectProfileSheet();
      detectPostSheet();
      detectAudienceActivitySheet();
    } catch (e) {
      Logger.log('⚠️ Sheet detection warning: ' + e.toString());
    }

    const { data, headerMap } = getCachedProfileData_();

    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);

    const filteredData = data.filter(row => {
      const rowDate = row[headerMap.date];
      if (!rowDate) return false;
      const rowDateObj = new Date(rowDate);
      if (isNaN(rowDateObj.getTime())) return false;
      if (startDate && rowDateObj < startDate) return false;
      if (endDate && rowDateObj > endDate) return false;
      return true;
    });

    Logger.log(`[FILTER] Date range: ${startDate ? startDate.toISOString().split('T')[0] : 'none'} to ${endDate ? endDate.toISOString().split('T')[0] : 'none'}`);
    Logger.log(`[FILTER] Filtered ${filteredData.length} rows from ${data.length} total rows`);

    const postPerformance = getPostPerformanceData(filters);
    const kpis = calculateKPIs(filteredData, headerMap, filters, postPerformance);
    const trends = calculateTrends(filteredData, headerMap, filters);
    const engagement = calculateEngagement(filteredData, headerMap);

    const result = {
      status: 'success',
      filteredRowCount: filteredData.length,
      kpis: kpis,
      trends: trends,
      engagement: engagement,
      postPerformance: postPerformance,
      executionTime: new Date().getTime() - startTime
    };

    Logger.log(`[PERF] getDashboardData: SUCCESS in ${result.executionTime}ms`);
    return JSON.stringify(result);
  } catch (error) {
    Logger.log('getDashboardData: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi tải dữ liệu Dashboard: ' + error.toString() });
  }
}

/**
 * Get all dashboard data in a single call (Optimized)
 */
function getCombinedDashboardData(filters = {}) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getCombinedDashboardData: START');

    sheetValuesCache = {};

    const dashboardJson = getDashboardData(filters);
    const dashboard = JSON.parse(dashboardJson);
    if (dashboard.status !== 'success') throw new Error(dashboard.message);

    const demographicsJson = getAudienceDemographics(filters);
    const demographics = JSON.parse(demographicsJson);

    const combinedResult = {
      status: 'success',
      ...dashboard,
      demographics: demographics,
      totalExecutionTime: new Date().getTime() - startTime
    };

    Logger.log(`[PERF] getCombinedDashboardData: COMPLETED in ${combinedResult.totalExecutionTime}ms`);
    return JSON.stringify(combinedResult);
  } catch (error) {
    Logger.log('[PERF] getCombinedDashboardData: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi tải dữ liệu tổng hợp: ' + error.toString() });
  }
}

/**
 * Get EVERYTHING needed for initial load in one single call (Super Optimized)
 */
function getUltraCombinedDashboardData(filters = {}, clientVersion = null) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getUltraCombinedDashboardData: START');

    sheetValuesCache = {};

    const dashboardJson = getDashboardData(filters);
    const dashboard = JSON.parse(dashboardJson);
    if (dashboard.status !== 'success') throw new Error(dashboard.message);

    const demographicsJson = getAudienceDemographics(filters);
    const demographics = JSON.parse(demographicsJson);

    const filterOptionsJson = getFilterOptions();
    const filterOptions = JSON.parse(filterOptionsJson);
    const { version } = getCachedProfileData_();

    const ultraResult = {
      status: 'success',
      ...dashboard,
      demographics: demographics,
      filterOptions: filterOptions,
      version: version,
      totalExecutionTime: new Date().getTime() - startTime
    };

    Logger.log(`[PERF] getUltraCombinedDashboardData: COMPLETED in ${ultraResult.totalExecutionTime}ms`);
    return JSON.stringify(ultraResult);
  } catch (error) {
    Logger.log('[PERF] getUltraCombinedDashboardData: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: 'Lỗi tải dữ liệu siêu tổng hợp: ' + error.toString() });
  }
}

// ==========================================
// CACHED DATA READERS
// ==========================================

/**
 * Get cached audience activity data
 */
function getCachedAudienceActivityData_() {
  const now = new Date().getTime();

  if (audienceActivityCache && audienceActivityCache.timestamp && (now - audienceActivityCache.timestamp < CACHE_DURATION)) {
    Logger.log('[CACHE] Using in-memory audience activity cache');
    return { data: audienceActivityCache.data, headerMap: audienceActivityCache.headerMap };
  }

  Logger.log('[CACHE] Reading fresh audience activity data from spreadsheet');

  const sheetName = detectAudienceActivitySheet();
  const values = getSheetValuesCached_(sheetName);

  if (!values || values.length <= 1) {
    return { data: [], headerMap: {} };
  }

  const headers = values[0];
  const headerMap = {};

  headers.forEach((h, i) => {
    const normalizedKey = normalizeHeader(h);
    headerMap[normalizedKey] = i;
    headerMap[String(h)] = i;

    if (normalizedKey.includes('value')) headerMap.value = i;
    if (normalizedKey === 'date' || normalizedKey === 'ngày' || normalizedKey === 'day' || normalizedKey === 'time') headerMap.date = i;
    if (normalizedKey === 'hour' || normalizedKey === 'giờ') headerMap.hour = i;
  });

  const data = values.slice(1).filter(row =>
    row[headerMap.value] !== null && row[headerMap.value] !== undefined && row[headerMap.value] !== ''
  );

  audienceActivityCache = { data, headerMap, timestamp: now };

  Logger.log(`[CACHE] Loaded ${data.length} rows from audience activity sheet "${sheetName}"`);
  return { data, headerMap };
}

/**
 * Get cached profile data
 */
function getCachedProfileData_() {
  const now = new Date().getTime();

  if (dataCache && dataCache.timestamp && (now - dataCache.timestamp < CACHE_DURATION)) {
    Logger.log('[CACHE] Using in-memory cache');
    return { data: dataCache.data, headerMap: dataCache.headerMap, version: dataCache.version };
  }

  Logger.log('[CACHE] Reading fresh data from spreadsheet');
  const ss = getSpreadsheet_(); // ← changed

  const sheetName = detectProfileSheet();
  const values = getSheetValuesCached_(sheetName);

  if (!values || values.length <= 1) {
    throw new Error(`Sheet "${sheetName}" not found or has no data`);
  }

  const headers = values[0];
  const headerMap = {};

  headers.forEach((h, i) => {
    const normalizedKey = normalizeHeader(h);
    const originalKey = String(h);

    headerMap[normalizedKey] = i;
    headerMap[originalKey] = i;

    if (normalizedKey.includes('date') || normalizedKey.includes('ngay') || normalizedKey.includes('day')) {
      headerMap.date = i;
    }
    if (normalizedKey === 'followers_count' || normalizedKey === 'followers' || normalizedKey === 'total_followers') {
      headerMap.followers_count = i;
      headerMap.followers_exact = true;
    } else if (normalizedKey.includes('followers') && !normalizedKey.includes('new') && !normalizedKey.includes('lost') && !normalizedKey.includes('daily') && !headerMap.followers_exact) {
      headerMap.followers_count = i;
    }
    if (normalizedKey === 'video_views' || normalizedKey === 'videoviews' || normalizedKey === 'total_views') {
      headerMap.video_views = i;
      headerMap.video_views_exact = true;
    } else if ((normalizedKey.includes('views') || normalizedKey.includes('view')) && !normalizedKey.includes('unique') && !normalizedKey.includes('profile') && !headerMap.video_views_exact) {
      headerMap.video_views = i;
    }
    if (normalizedKey === 'profile_views' || normalizedKey === 'profileviews') {
      headerMap.profile_views = i;
      headerMap.profile_views_exact = true;
    } else if (normalizedKey.includes('profile_views') && !headerMap.profile_views_exact) {
      headerMap.profile_views = i;
    }
    if (normalizedKey === 'daily_total_followers') {
      headerMap.daily_total_followers = i;
      headerMap.daily_total_followers_exact = true;
    } else if (normalizedKey.includes('daily_total_followers') && !headerMap.daily_total_followers_exact) {
      headerMap.daily_total_followers = i;
    }
    if (normalizedKey === 'daily_new_followers') {
      headerMap.daily_new_followers = i;
      headerMap.daily_new_followers_exact = true;
    } else if (normalizedKey.includes('daily_new_followers') && !headerMap.daily_new_followers_exact) {
      headerMap.daily_new_followers = i;
    }
    if (normalizedKey.includes('unique_video_views') || normalizedKey.includes('video_reach')) headerMap.unique_video_views = i;
    if (normalizedKey === 'likes' || normalizedKey === 'like') headerMap.likes = i;
    if (normalizedKey === 'comments' || normalizedKey === 'comment') headerMap.comments = i;
    if (normalizedKey === 'shares' || normalizedKey === 'share') headerMap.shares = i;
    if (normalizedKey.includes('audience_activity') || normalizedKey === 'activity') headerMap.audience_activity = i;
    if (normalizedKey.includes('audience_genders') || normalizedKey === 'genders') headerMap.audience_genders = i;
    if (normalizedKey.includes('audience_ages') || normalizedKey === 'ages') headerMap.audience_ages = i;
    if (normalizedKey.includes('audience_countries') || normalizedKey === 'countries') headerMap.audience_countries = i;
    if (normalizedKey.includes('audience_cities') || normalizedKey === 'cities') headerMap.audience_cities = i;
  });

  // Ensure critical columns are mapped (partial match fallback)
  if (headerMap.date === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const n = normalizeHeader(headers[i]);
      if (n.includes('date') || n.includes('ngay') || n.includes('day') || n.includes('time')) {
        headerMap.date = i; break;
      }
    }
  }
  if (headerMap.followers_count === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const n = normalizeHeader(headers[i]);
      if ((n.includes('followers') || n.includes('follower')) && !n.includes('daily')) {
        headerMap.followers_count = i; headerMap.followers = i; break;
      }
    }
  }
  if (headerMap.video_views === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const n = normalizeHeader(headers[i]);
      if (n.includes('views') || n.includes('view')) {
        headerMap.video_views = i; headerMap.views = i; break;
      }
    }
  }

  const data = values.slice(1).filter(row => {
    const dateIdx = headerMap.date;
    if (dateIdx === undefined) return row[0] || false;
    return row[dateIdx];
  });

  Logger.log(`[CACHE] Loaded ${data.length} rows from sheet "${sheetName}" (ID: ${ss.getId()})`);
  Logger.log(`[CACHE] Headers found: ${headers.slice(0, 10).join(', ')}...`);
  Logger.log(`[CACHE] Mapped columns: date=${headerMap.date}, followers=${headerMap.followers_count}, views=${headerMap.video_views}`);

  const newVersion = now.toString();
  dataCache = { data, headerMap, timestamp: now, version: newVersion };

  return { data, headerMap, version: newVersion };
}

/**
 * Get cached post data
 */
function getCachedPostData_() {
  const now = new Date().getTime();

  if (postDataCache && postDataCache.timestamp && (now - postDataCache.timestamp < CACHE_DURATION)) {
    Logger.log('[CACHE] Using in-memory post cache');
    return { data: postDataCache.data, headerMap: postDataCache.headerMap };
  }

  Logger.log('[CACHE] Reading fresh post data from spreadsheet');
  const ss = getSpreadsheet_(); // ← changed

  const sheetName = detectPostSheet();
  const values = getSheetValuesCached_(sheetName);

  if (!values || values.length <= 1) {
    return { data: [], headerMap: {} };
  }

  const headers = values[0];
  const headerMap = {};

  headers.forEach((h, i) => {
    const normalizedKey = normalizeHeader(h);
    const originalKey = String(h);

    headerMap[normalizedKey] = i;
    headerMap[originalKey] = i;

    if (normalizedKey.includes('item_id') || normalizedKey.includes('itemid') || normalizedKey.includes('video_id')) headerMap.item_id = i;
    if (normalizedKey.includes('caption')) headerMap.caption = i;

    const isExactVideoViews = normalizedKey === 'video_views' || normalizedKey === 'videoviews';
    const isPartialVideoViews = normalizedKey.includes('video_views') || normalizedKey.includes('views');
    if (isExactVideoViews) { headerMap.video_views = i; headerMap.video_views_exact = true; }
    else if (isPartialVideoViews && !headerMap.video_views_exact) { headerMap.video_views = i; }

    if (normalizedKey === 'likes' || normalizedKey === 'like') { headerMap.likes = i; headerMap.likes_exact = true; }
    else if ((normalizedKey.includes('likes') || normalizedKey.includes('like')) && !headerMap.likes_exact) headerMap.likes = i;

    if (normalizedKey === 'comments' || normalizedKey === 'comment') { headerMap.comments = i; headerMap.comments_exact = true; }
    else if ((normalizedKey.includes('comments') || normalizedKey.includes('comment')) && !headerMap.comments_exact) headerMap.comments = i;

    if (normalizedKey === 'shares' || normalizedKey === 'share') { headerMap.shares = i; headerMap.shares_exact = true; }
    else if ((normalizedKey.includes('shares') || normalizedKey.includes('share')) && !headerMap.shares_exact) headerMap.shares = i;

    if (normalizedKey.includes('create_time') || normalizedKey.includes('create') || normalizedKey.includes('date')) headerMap.create_time = i;
    if (normalizedKey.includes('new_follower')) headerMap.new_followers = i;
    if (normalizedKey.includes('full_video_watched_rate')) headerMap.full_video_watched_rate = i;
    if (normalizedKey.includes('average_time_watched')) headerMap.average_time_watched = i;
    if (normalizedKey.includes('total_time_watched')) headerMap.total_time_watched = i;
    if (normalizedKey.includes('reach')) headerMap.reach = i;
    if (normalizedKey.includes('thumbnail_url')) headerMap.thumbnail_url = i;
    if (normalizedKey.includes('embed_url')) headerMap.embed_url = i;
  });

  if (headerMap.item_id === undefined) {
    for (let i = 0; i < headers.length; i++) {
      const n = normalizeHeader(headers[i]);
      if (n.includes('item') || n.includes('id') || n.includes('video')) {
        headerMap.item_id = i; break;
      }
    }
  }

  const itemIdIdx = headerMap.item_id !== undefined ? headerMap.item_id : 0;
  const data = values.slice(1).filter(row => row[itemIdIdx]);

  postDataCache = { data, headerMap, timestamp: now };

  return { data, headerMap };
}

// ==========================================
// KPI & ANALYTICS CALCULATIONS
// (No changes to logic — only getSpreadsheet_() calls above affect these)
// ==========================================

/**
 * Calculate KPIs from filtered data
 */
function calculateKPIs(data, headerMap, filters = {}, postPerformance = null) {
  if (!data || data.length === 0) {
    return {
      totalFollowers: 0, profileViews: 0, audienceActivityCount: 0,
      videoViewsCount: 0, videoReach: 0, fullVideoWatchRate: 0,
      likes: 0, shares: 0, comments: 0
    };
  }

  const sortedData = [...data].sort((a, b) => new Date(b[headerMap.date]) - new Date(a[headerMap.date]));

  const getValue = (row, key, defaultVal = 0) => {
    const idx = headerMap[key];
    if (idx === undefined) return defaultVal;
    const val = row[idx];
    return val !== null && val !== undefined && val !== '' ? parseFloat(val) || defaultVal : defaultVal;
  };

  let totalFollowers = 0;
  for (let row of sortedData) {
    const val = getValue(row, 'followers_count', 0) || getValue(row, 'followers', 0);
    if (val > 0) { totalFollowers = val; break; }
  }

  let profileViews = 0, gainedFollowers = 0, videoViewsCount = 0;
  let videoReach = 0, likes = 0, shares = 0, comments = 0;

  data.forEach(row => {
    profileViews    += getValue(row, 'profile_views', 0);
    gainedFollowers += getValue(row, 'daily_total_followers', 0) || getValue(row, 'daily_new_followers', 0);
    videoViewsCount += getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
    videoReach      += getValue(row, 'unique_video_views', 0);
    likes           += getValue(row, 'likes', 0);
    shares          += getValue(row, 'shares', 0);
    comments        += getValue(row, 'comments', 0);
  });

  let audienceActivityCount = 0;
  try {
    const { data: activityData, headerMap: activityHeaderMap } = getCachedAudienceActivityData_();
    if (activityData.length > 0) {
      const start = filters.startDate ? new Date(filters.startDate) : null;
      const end = filters.endDate ? new Date(filters.endDate) : null;
      if (start) start.setHours(0, 0, 0, 0);
      if (end) end.setHours(23, 59, 59, 999);
      activityData.forEach(row => {
        if (activityHeaderMap.date !== undefined) {
          const d = new Date(row[activityHeaderMap.date]);
          if (!isNaN(d.getTime())) {
            if (start && d < start) return;
            if (end && d > end) return;
          }
        }
        audienceActivityCount += (parseFloat(row[activityHeaderMap.value]) || 0);
      });
    }
  } catch (e) {
    Logger.log('⚠️ Error getting audience activity: ' + e.toString());
  }

  let fullVideoWatchRate = 0;
  if (postPerformance && postPerformance.contentMetrics) {
    fullVideoWatchRate = postPerformance.contentMetrics.weightedFullWatchRate || 0;
  } else {
    try {
      const { data: postData, headerMap: postHeaderMap } = getCachedPostData_();
      if (postData && postData.length > 0) {
        let totalFullWatched = 0, totalViews = 0;
        postData.forEach(row => {
          const rate = (parseFloat(row[postHeaderMap.full_video_watched_rate]) || 0);
          const v = (parseFloat(row[postHeaderMap.video_views]) || parseFloat(row[postHeaderMap.views]) || 0);
          totalFullWatched += (rate * v);
          totalViews += v;
        });
        if (totalViews > 0) fullVideoWatchRate = (totalFullWatched / totalViews) * 100;
      }
    } catch (e) {}
  }

  return {
    totalFollowers, gainedFollowers, profileViews,
    audienceActivityCount, videoViewsCount, videoReach,
    fullVideoWatchRate, likes, shares, comments
  };
}

/**
 * Calculate trends over time
 */
function calculateTrends(data, headerMap, filters = {}) {
  if (!data || data.length === 0) return { followers: [], views: [], engagement: [] };

  const getValue = (row, key, defaultVal = 0) => {
    if (!row) return defaultVal;
    const idx = headerMap[key];
    if (idx === undefined) return defaultVal;
    const val = row[idx];
    return val !== null && val !== undefined && val !== '' ? parseFloat(val) || defaultVal : defaultVal;
  };

  const dateMap = {};
  data.forEach(row => {
    const date = row[headerMap.date];
    if (!dateMap[date]) {
      dateMap[date] = { date, followers: 0, views: 0, likes: 0, comments: 0, shares: 0, profile_views: 0, daily_total_followers: 0, unique_video_views: 0, activity: 0 };
    }
    dateMap[date].followers = Math.max(dateMap[date].followers, getValue(row, 'followers_count', 0) || getValue(row, 'followers', 0));
    dateMap[date].views += getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
    dateMap[date].likes += getValue(row, 'likes', 0);
    dateMap[date].comments += getValue(row, 'comments', 0);
    dateMap[date].shares += getValue(row, 'shares', 0);
    dateMap[date].profile_views += getValue(row, 'profile_views', 0);
    dateMap[date].daily_total_followers += getValue(row, 'daily_total_followers', 0) || getValue(row, 'daily_new_followers', 0);
    dateMap[date].unique_video_views += getValue(row, 'unique_video_views', 0);

    let activityVal = 0;
    const activityIdx = headerMap.audience_activity;
    const activityField = activityIdx !== undefined ? row[activityIdx] : null;
    if (activityField) {
      try {
        const parsed = typeof activityField === 'string' ? JSON.parse(activityField) : activityField;
        if (Array.isArray(parsed)) {
          activityVal = parsed.reduce((sum, item) => sum + (parseFloat(item.count) || parseFloat(item.value) || 0), 0);
        }
      } catch (e) {}
    }
    dateMap[date].activity = activityVal;
  });

  const trends = Object.values(dateMap).sort((a, b) => new Date(a.date) - new Date(b.date));

  return {
    followers:         trends.map(t => ({ date: t.date, value: t.followers })),
    views:             trends.map(t => ({ date: t.date, value: t.views })),
    engagement:        trends.map(t => ({ date: t.date, likes: t.likes, comments: t.comments, shares: t.shares })),
    dailyFollowers:    trends.map(t => ({ date: t.date, value: t.daily_total_followers })),
    profileViews:      trends.map(t => ({ date: t.date, value: t.profile_views })),
    videoViews:        trends.map(t => ({ date: t.date, value: t.views })),
    videoReach:        trends.map(t => ({ date: t.date, value: t.unique_video_views })),
    dailyActivity:     trends.map(t => ({ date: t.date, value: t.activity }))
  };
}

/**
 * Calculate engagement metrics
 */
function calculateEngagement(data, headerMap) {
  if (!data || data.length === 0) return { daily: [], hourly: null };

  const getValue = (row, key, defaultVal = 0) => {
    const idx = headerMap[key];
    if (idx === undefined) return defaultVal;
    const val = row[idx];
    return val !== null && val !== undefined && val !== '' ? parseFloat(val) || defaultVal : defaultVal;
  };

  const daily = data.map(row => ({
    date: row[headerMap.date] || row[0] || '',
    likes: getValue(row, 'likes', 0),
    comments: getValue(row, 'comments', 0),
    shares: getValue(row, 'shares', 0),
    views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0),
    video_views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0),
    followers: getValue(row, 'followers_count', 0) || getValue(row, 'followers', 0),
    dailyFollowers: getValue(row, 'daily_total_followers', 0),
    profileViews: getValue(row, 'profile_views', 0),
    profile_views: getValue(row, 'profile_views', 0),
    videoReach: getValue(row, 'unique_video_views', 0),
    newFollowers: getValue(row, 'daily_new_followers', 0),
    daily_new_followers: getValue(row, 'daily_total_followers', 0)
  }));

  let hourlyActivity = null;
  const latestRow = data[data.length - 1];
  const activityIdx = headerMap.audience_activity;
  const activityField = activityIdx !== undefined ? latestRow[activityIdx] : null;
  if (activityField) {
    try {
      const activityData = typeof activityField === 'string' ? JSON.parse(activityField) : activityField;
      if (Array.isArray(activityData)) {
        hourlyActivity = activityData.map(item => ({
          hour: item.hour !== undefined ? item.hour : (item.label || 0),
          count: item.count || item.value || 0
        })).sort((a, b) => a.hour - b.hour);
      }
    } catch (e) {
      Logger.log('Error parsing audience_activity: ' + e.toString());
    }
  }

  return { daily, hourly: hourlyActivity };
}

/**
 * Get post performance data
 */
function getPostPerformanceData(filters = {}) {
  try {
    let { data, headerMap } = getCachedPostData_();

    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);

    data = data.filter(row => {
      if (filters.caption) {
        const selectedCaps = Array.isArray(filters.caption) ? filters.caption : [filters.caption];
        if (!selectedCaps.includes('All')) {
          const capIdx = headerMap.caption;
          if (capIdx !== undefined) {
            const vCap = String(row[capIdx] || '').trim();
            if (!selectedCaps.map(c => String(c).trim()).includes(vCap)) return false;
          }
        }
      }
      const createTimeIdx = headerMap.create_time;
      if (createTimeIdx !== undefined) {
        const createDate = new Date(row[createTimeIdx]);
        if (!isNaN(createDate.getTime())) {
          if (startDate && createDate < startDate) return false;
          if (endDate && createDate > endDate) return false;
        }
      }
      return true;
    });

    if (!data || data.length === 0) {
      return {
        topVideos: [], performanceOverTime: [], engagementRate: [],
        contentMetrics: { totalTimeWatched: 0, avgTimeWatched: 0, videoCount: 0 }
      };
    }

    const getValue = (row, key, defaultVal = 0) => {
      const idx = headerMap[key];
      if (idx === undefined) return defaultVal;
      const val = row[idx];
      if (typeof defaultVal === 'string') return val !== null && val !== undefined ? String(val) : defaultVal;
      if (val !== null && val !== undefined && val !== '') {
        if (typeof val === 'number') return val;
        const strVal = String(val).trim();
        if (strVal === '') return defaultVal;
        const integerFields = ['video_views', 'views', 'reach', 'likes', 'comments', 'shares', 'total_time_watched'];
        if (integerFields.includes(key)) {
          const parsed = parseInt(strVal.replace(/[,.]/g, ''), 10);
          if (!isNaN(parsed)) return parsed;
        }
        return parseFloat(strVal) || defaultVal;
      }
      return defaultVal;
    };

    const topVideos = [...data].map(row => ({
      item_id: getValue(row, 'item_id', ''),
      caption: getValue(row, 'caption', 'No caption'),
      thumbnail_url: getValue(row, 'thumbnail_url', ''),
      embed_url: getValue(row, 'embed_url', ''),
      views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0),
      reach: getValue(row, 'reach', 0),
      likes: getValue(row, 'likes', 0),
      comments: getValue(row, 'comments', 0),
      shares: getValue(row, 'shares', 0),
      create_time: getValue(row, 'create_time', ''),
      newFollowers: getValue(row, 'new_followers', 0),
      total_time_watched: getValue(row, 'total_time_watched', 0),
      full_video_watched_rate: getValue(row, 'full_video_watched_rate', 0),
      engagement_rate: (getValue(row, 'video_views', 0) || getValue(row, 'views', 0)) > 0
        ? ((getValue(row, 'likes', 0) + getValue(row, 'comments', 0) + getValue(row, 'shares', 0)) / (getValue(row, 'video_views', 0) || getValue(row, 'views', 0))) * 100
        : 0
    })).sort((a, b) => b.views - a.views);

    let totalTimeWatchedAllVideos = 0, totalSumOfAverageTime = 0;
    let totalVideoViews = 0, totalReach = 0, totalLikes = 0, totalShares = 0, totalComments = 0;
    let totalFullWatchedNumerator = 0, totalViewsForAvg = 0;
    const totalVideoCount = data.length;

    data.forEach(row => {
      const views = getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
      const rate = getValue(row, 'full_video_watched_rate', 0);
      totalTimeWatchedAllVideos += getValue(row, 'total_time_watched', 0);
      totalSumOfAverageTime += getValue(row, 'average_time_watched', 0);
      totalVideoViews += views;
      totalReach += getValue(row, 'reach', 0);
      totalLikes += getValue(row, 'likes', 0);
      totalShares += getValue(row, 'shares', 0);
      totalComments += getValue(row, 'comments', 0);
      totalFullWatchedNumerator += (rate * views);
      totalViewsForAvg += views;
    });

    const avgTimeWatched = totalVideoCount > 0 ? totalSumOfAverageTime / totalVideoCount : 0;
    const weightedFullWatchRate = totalViewsForAvg > 0 ? (totalFullWatchedNumerator / totalViewsForAvg) * 100 : 0;

    const performanceOverTime = data
      .map(row => ({
        date: getValue(row, 'create_time', ''),
        views: getValue(row, 'video_views', 0) || getValue(row, 'views', 0),
        likes: getValue(row, 'likes', 0)
      }))
      .sort((a, b) => new Date(a.date) - new Date(b.date));

    const engagementRate = data.map(row => {
      const views = getValue(row, 'video_views', 0) || getValue(row, 'views', 0);
      const likes = getValue(row, 'likes', 0);
      const comments = getValue(row, 'comments', 0);
      const shares = getValue(row, 'shares', 0);
      const rate = views > 0 ? ((likes + comments + shares) / views) * 100 : 0;
      const caption = getValue(row, 'caption', '');
      return {
        item_id: getValue(row, 'item_id', ''),
        caption: caption.length > 50 ? caption.substring(0, 50) : caption,
        engagementRate: rate,
        views
      };
    }).sort((a, b) => b.engagementRate - a.engagementRate).slice(0, 20);

    return {
      topVideos,
      performanceOverTime,
      engagementRate,
      contentMetrics: {
        totalTimeWatched: totalTimeWatchedAllVideos,
        avgTimeWatched,
        videoCount: totalVideoCount,
        totalVideoViews,
        totalReach,
        totalLikes,
        totalShares,
        totalComments,
        weightedFullWatchRate
      }
    };
  } catch (error) {
    Logger.log('getPostPerformanceData: ERROR - ' + error.toString());
    return { topVideos: [], performanceOverTime: [], engagementRate: [] };
  }
}

// ==========================================
// AUDIENCE DEMOGRAPHICS
// ==========================================

function getAudienceDemographics(filters = {}) {
  try {
    let targetItemIds = null;
    if (filters.caption) {
      const selectedCaps = Array.isArray(filters.caption) ? filters.caption : [filters.caption];
      if (!selectedCaps.includes('All')) {
        targetItemIds = selectedCaps.map(cap => getItemIdForCaption_(cap)).filter(id => id).map(String);
      }
    }

    const demographicsGenders = getDemographicsFromSheet_('profile_data_audience_genders', 'gender', filters, true);
    const demographicsAges = getDemographicsFromSheet_('profile_data_audience_ages', 'age', filters, true);
    const demographicsCountries = getDemographicsFromSheet_('profile_data_audience_countries', 'country', filters, true);
    const demographicsCities = getDemographicsFromSheet_('profile_data_audience_cities', 'city', filters, true);
    const contentGenders = getDemographicsFromSheet_('post_data_audience_genders', 'gender', filters, false, targetItemIds);
    const contentCountries = getDemographicsFromSheet_('post_data_audience_countries', 'country', filters, false, targetItemIds);
    const impressionSources = getDemographicsFromSheet_('post_data_impression_sources', 'source', filters, false, targetItemIds);
    const audienceTypes = getDemographicsFromSheet_('post_data_audience_types', 'type', filters, false, targetItemIds);
    const hourlyFromSheet = getDemographicsFromSheet_('profile_data_audience_activity', 'hour', filters, true);

    if (demographicsGenders.length > 0 || contentGenders.length > 0 || contentCountries.length > 0 ||
        audienceTypes.length > 0 || demographicsAges.length > 0 || hourlyFromSheet.length > 0 || impressionSources.length > 0) {
      const { data, headerMap } = getCachedProfileData_();
      const filteredData = filterDataByDate_(data, headerMap, filters);

      return JSON.stringify({
        status: 'success',
        ages: demographicsAges,
        genders: demographicsGenders,
        contentGenders,
        contentCountries,
        impressionSources,
        audienceTypes,
        countries: demographicsCountries || [],
        cities: demographicsCities || [],
        hourlySnapshot: hourlyFromSheet || [],
        activityHeatmap: getFollowerActivityHeatmap_(filters),
        hourly: getAggregatedHourlyActivity_(filteredData, headerMap, filters),
        rawContentGenders: getRawSheetData_('post_data_audience_genders', 'gender'),
        rawContentCountries: getRawSheetData_('post_data_audience_countries', 'country'),
        rawImpressionSources: getRawSheetData_('post_data_impression_sources', 'source'),
        rawAudienceTypes: getRawSheetData_('post_data_audience_types', 'type')
      });
    }

    // Fallback to JSON fields in main sheet
    try { detectProfileSheet(); } catch (e) {}

    const { data, headerMap } = getCachedProfileData_();
    const filteredData = filterDataByDate_(data, headerMap, filters);
    const sortedData = [...filteredData].sort((a, b) => new Date(b[headerMap.date]) - new Date(a[headerMap.date]));

    if (sortedData.length === 0) {
      return JSON.stringify({ status: 'success', ages: [], genders: [], countries: [], cities: [], hourly: null });
    }

    const latest = sortedData[0];
    const getJSONField = (row, key) => {
      const idx = headerMap[key];
      if (idx === undefined) return null;
      return row[idx] || null;
    };

    return JSON.stringify({
      status: 'success',
      ages: parseJSONField(getJSONField(latest, 'audience_ages')),
      genders: parseJSONField(getJSONField(latest, 'audience_genders')),
      contentGenders: [], contentCountries: [], impressionSources: [], audienceTypes: [],
      countries: parseJSONField(getJSONField(latest, 'audience_countries')),
      cities: parseJSONField(getJSONField(latest, 'audience_cities')),
      hourlySnapshot: [],
      activityHeatmap: getFollowerActivityHeatmap_(filters),
      hourly: getAggregatedHourlyActivity_(filteredData, headerMap, filters)
    });
  } catch (error) {
    Logger.log('getAudienceDemographics: ERROR - ' + error.toString());
    return JSON.stringify({ status: 'error', message: error.toString(), ages: [], genders: [], countries: [], cities: [], hourly: [] });
  }
}

function filterDataByDate_(data, headerMap, filters) {
  const startDate = filters.startDate ? new Date(filters.startDate) : null;
  const endDate = filters.endDate ? new Date(filters.endDate) : null;
  if (startDate) startDate.setHours(0, 0, 0, 0);
  if (endDate) endDate.setHours(23, 59, 59, 999);
  return data.filter(row => {
    const rowDate = row[headerMap.date];
    if (!rowDate) return false;
    const rowDateObj = new Date(rowDate);
    if (isNaN(rowDateObj.getTime())) return false;
    if (startDate && rowDateObj < startDate) return false;
    if (endDate && rowDateObj > endDate) return false;
    return true;
  });
}

function getDemographicsFromSheet_(sheetName, typeLabel, filters = {}, ignoreCaptionFilter = false, precalculatedItemIds = null) {
  const values = getSheetValuesCached_(sheetName);
  if (!values || values.length <= 1) return [];

  const headers = values[0].map(h => String(h).toLowerCase().trim());

  let labelIdx = headers.indexOf('metric_label');
  if (labelIdx === -1) labelIdx = headers.findIndex(h => h === typeLabel || h === 'label' || h.includes('dimension'));

  let countIdx = headers.indexOf('estimated_count');
  if (countIdx === -1) countIdx = headers.findIndex(h => h === 'count' || h === 'value' || h.includes('number'));

  const dateIdx = headers.findIndex(h => h.includes('date') || h.includes('ngày') || h.includes('time') || h.includes('day'));

  if (labelIdx === -1 || countIdx === -1) {
    Logger.log(`[DEMO] ${sheetName}: Could not find headers. labelIdx=${labelIdx}, countIdx=${countIdx}`);
    return [];
  }

  let rows = values.slice(1);
  const isPostData = sheetName.startsWith('post_data_');
  let itemIdIdx = headers.indexOf('item_id');
  if (itemIdIdx === -1) itemIdIdx = headers.indexOf('item id');

  let targetItemIds = precalculatedItemIds;
  if (!targetItemIds && !ignoreCaptionFilter && isPostData && filters.caption) {
    const selectedCaps = Array.isArray(filters.caption) ? filters.caption : [filters.caption];
    if (!selectedCaps.includes('All')) {
      targetItemIds = selectedCaps.map(cap => getItemIdForCaption_(cap)).filter(id => id).map(String);
    }
  }

  if (dateIdx !== -1 || (targetItemIds && targetItemIds.length > 0)) {
    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);

    const filteredRows = rows.filter(row => {
      if (dateIdx !== -1) {
        const d = new Date(row[dateIdx]);
        if (!isNaN(d.getTime())) {
          if (startDate && d < startDate) return false;
          if (endDate && d > endDate) return false;
        }
      }
      if (targetItemIds && targetItemIds.length > 0) {
        if (itemIdIdx === -1 || !targetItemIds.includes(String(row[itemIdIdx]))) return false;
      }
      return true;
    });

    Logger.log(`[DEMO] ${sheetName}: ${filteredRows.length} rows match filters.`);

    if (isPostData) {
      rows = filteredRows;
    } else {
      let latestRows = findLatestValidSnapshot_(filteredRows, dateIdx, countIdx);
      if (latestRows.length === 0) {
        Logger.log(`[DEMO] ${sheetName}: No valid data in range, scanning global sheet`);
        latestRows = findLatestValidSnapshot_(rows, dateIdx, countIdx);
      }
      rows = latestRows;
    }
  }

  const groupedData = {};
  rows.forEach(row => {
    let rawLabel = String(row[labelIdx] || '').trim();
    if (!rawLabel || rawLabel.toLowerCase() === 'total' || rawLabel.toLowerCase() === 'grand total') return;
    let label = rawLabel;
    if (typeLabel === 'gender') {
      const lower = label.toLowerCase();
      if (lower.includes('female') || lower === 'nữ') label = 'Female';
      else if (lower.includes('male') || lower === 'nam') label = 'Male';
      else if (lower.includes('other') || lower === 'khác' || lower === 'other_vv') label = 'Other';
    }
    if (!groupedData[label]) groupedData[label] = { [typeLabel]: label, label, rawLabel, value: 0, count: 0 };
    const val = parseFloat(String(row[countIdx]).replace(/[,.]/g, '')) || 0;
    if (val > 0) { groupedData[label].value += val; groupedData[label].count += val; }
  });

  const data = Object.values(groupedData);
  data.sort((a, b) => b.value - a.value);
  const total = data.reduce((sum, item) => sum + item.value, 0);
  if (total > 0) data.forEach(item => { item.percentage = (item.value / total) * 100; });

  return data;
}

function getRawSheetData_(sheetName, typeLabel) {
  try {
    const values = getSheetValuesCached_(sheetName);
    if (!values || values.length <= 1) return [];

    const headers = values[0].map(h => String(h).toLowerCase().trim());
    let labelIdx = headers.indexOf('metric_label');
    if (labelIdx === -1) labelIdx = headers.findIndex(h => h === typeLabel || h === 'label' || h.includes('dimension'));
    let countIdx = headers.indexOf('estimated_count');
    if (countIdx === -1) countIdx = headers.findIndex(h => h === 'count' || h === 'value');
    const dateIdx = headers.findIndex(h => h.includes('date') || h.includes('time'));
    if (labelIdx === -1 || countIdx === -1) return [];

    return values.slice(1).map(row => {
      const val = parseFloat(String(row[countIdx]).replace(/[,.]/g, '')) || 0;
      if (val <= 0) return null;
      let label = String(row[labelIdx] || '');
      if (typeLabel === 'gender') {
        const lower = label.toLowerCase();
        if (lower.includes('female') || lower === 'nữ') label = 'Female';
        else if (lower.includes('male') || lower === 'nam') label = 'Male';
        else if (lower.includes('other')) label = 'Other';
      }
      return { d: dateIdx !== -1 ? row[dateIdx] : null, l: label, v: val };
    }).filter(r => r !== null);
  } catch (e) {
    Logger.log(`Error getting raw data for ${sheetName}: ${e}`);
    return [];
  }
}

function getAggregatedHourlyActivity_(filteredProfileData, profileHeaderMap, filters) {
  try {
    const activitySheet = detectAudienceActivitySheet();
    if (activitySheet) {
      const { data: actData, headerMap: actHeaderMap } = getCachedAudienceActivityData_();
      const start = filters.startDate ? new Date(filters.startDate) : null;
      const end = filters.endDate ? new Date(filters.endDate) : null;
      if (start) start.setHours(0, 0, 0, 0);
      if (end) end.setHours(23, 59, 59, 999);

      const hourTotals = Array(24).fill(0);
      const hourCounts = Array(24).fill(0);

      actData.forEach(row => {
        if (actHeaderMap.date !== undefined) {
          const dStr = row[actHeaderMap.date];
          if (dStr) {
            const d = new Date(dStr);
            if (!isNaN(d.getTime())) {
              if (start && d < start) return;
              if (end && d > end) return;
            }
          }
        }
        let hr = -1;
        if (actHeaderMap.hour !== undefined) hr = parseInt(row[actHeaderMap.hour]);
        else if (actHeaderMap.time !== undefined) hr = new Date(row[actHeaderMap.time]).getHours();
        const val = parseFloat(row[actHeaderMap.value]) || 0;
        if (hr >= 0 && hr < 24) { hourTotals[hr] += val; hourCounts[hr]++; }
      });

      if (hourTotals.some(v => v > 0)) {
        return hourTotals.map((total, h) => ({ hour: h, count: hourCounts[h] > 0 ? Math.round(total / hourCounts[h]) : 0 }));
      }
    }

    const hourTotals = Array(24).fill(0);
    const hourCounts = Array(24).fill(0);
    filteredProfileData.forEach(row => {
      const jsonStr = row[profileHeaderMap.audience_activity];
      if (jsonStr) {
        const hourly = parseJSONField(jsonStr);
        if (Array.isArray(hourly)) {
          hourly.forEach(h => {
            const hr = parseInt(h.hour);
            const val = parseFloat(h.count || h.value) || 0;
            if (hr >= 0 && hr < 24) { hourTotals[hr] += val; hourCounts[hr]++; }
          });
        }
      }
    });
    if (hourTotals.some(v => v > 0)) {
      return hourTotals.map((total, h) => ({ hour: h, count: hourCounts[h] > 0 ? Math.round(total / hourCounts[h]) : 0 }));
    }
  } catch (e) {
    Logger.log('Error aggregating hourly activity: ' + e.toString());
  }
  return [];
}

function parseJSONField(field) {
  if (!field) return [];
  try { return typeof field === 'string' ? JSON.parse(field) : field; }
  catch (e) { return []; }
}

function getItemIdForCaption_(caption) {
  if (!caption || caption === 'All') return null;
  try {
    const { data, headerMap } = getCachedPostData_();
    const capIdx = headerMap.caption;
    const idIdx = headerMap.item_id;
    if (capIdx === undefined || idIdx === undefined) return null;
    const match = data.find(row => String(row[capIdx]) === String(caption));
    return match ? match[idIdx] : null;
  } catch (e) {
    Logger.log('getItemIdForCaption_: Error - ' + e.toString());
    return null;
  }
}

function findLatestValidSnapshot_(candidateRows, dateIdx, countIdx) {
  if (candidateRows.length === 0) return [];
  const dateGroups = {};
  candidateRows.forEach(row => {
    const d = new Date(row[dateIdx]);
    if (isNaN(d.getTime())) return;
    d.setHours(0, 0, 0, 0);
    const t = d.getTime();
    if (!dateGroups[t]) dateGroups[t] = [];
    dateGroups[t].push(row);
  });
  const sortedDates = Object.keys(dateGroups).map(Number).sort((a, b) => b - a);
  for (const t of sortedDates) {
    const groupRows = dateGroups[t];
    const sum = groupRows.reduce((a, b) => a + (parseFloat(b[countIdx]) || 0), 0);
    if (sum > 0) {
      Logger.log(`[DEMO] Found valid snapshot at time ${t} with ${groupRows.length} rows`);
      return groupRows;
    }
  }
  return [];
}

// ==========================================
// CACHE MANAGEMENT
// ==========================================

/**
 * Clear all caches (also resets sheet detection)
 */
function clearAllCaches() {
  Logger.log('[CACHE] Clearing all server caches...');
  dataCache = null;
  postDataCache = null;
  audienceActivityCache = null;
  sheetValuesCache = {};
  SHEET_NAME_PROFILE = null;
  SHEET_NAME_POSTS = null;
  SHEET_NAME_AUDIENCE_ACTIVITY = null;
  return true;
}

// ==========================================
// SHEET INFO & BENCHMARK
// ==========================================

/**
 * Get list of all sheets and detected sheet names (for debugging)
 */
function getSheetInfo() {
  try {
    const ss = getSpreadsheet_(); // ← changed
    const allSheets = ss.getSheets().map(s => ({
      name: s.getName(),
      rowCount: s.getLastRow(),
      colCount: s.getLastColumn()
    }));

    let detectedProfile = 'Not detected';
    let detectedPost = 'Not detected';

    try { detectedProfile = detectProfileSheet(); } catch (e) { detectedProfile = 'Error: ' + e.message; }
    try {
      const postSheet = detectPostSheet();
      detectedPost = postSheet || 'Not found (optional)';
    } catch (e) { detectedPost = 'Error: ' + e.message; }

    // Include Spreadsheet ID info
    const props = PropertiesService.getScriptProperties();
    const storedId = props.getProperty(SPREADSHEET_ID_KEY);

    return JSON.stringify({
      status: 'success',
      spreadsheetId: storedId || '(using active spreadsheet)',
      spreadsheetName: ss.getName(),
      allSheets,
      detectedProfileSheet: detectedProfile,
      detectedPostSheet: detectedPost
    });
  } catch (error) {
    return JSON.stringify({ status: 'error', message: error.toString() });
  }
}

function detectBenchmarkSheet() {
  const ss = getSpreadsheet_(); // ← changed
  if (ss.getSheetByName('benchmark_data')) return 'benchmark_data';
  if (ss.getSheetByName('Benchmarks Market')) return 'Benchmarks Market';
  if (ss.getSheetByName('Benchmarks')) return 'Benchmarks';
  if (ss.getSheetByName('benchmarks')) return 'benchmarks';

  const sheets = ss.getSheets();
  const searchTerms = ['benchmark', 'benchmarks', 'market', 'category', 'industry'];
  for (let sheet of sheets) {
    const name = sheet.getName().toLowerCase();
    if (name.includes('profile') || name.includes('post') || name.includes('activity') || name.includes('token') || name.includes('config')) continue;
    if (searchTerms.some(term => name.includes(term))) return sheet.getName();
  }
  return null;
}

function getBenchmarkData() {
  try {
    const ss = getSpreadsheet_(); // ← changed
    const sheetName = detectBenchmarkSheet() || 'benchmark_data';
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet || sheet.getLastRow() < 2) {
      Logger.log(`⚠️ Benchmark data sheet "${sheetName}" not found or empty.`);
      return [];
    }

    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h));
    const normalizedHeaders = headers.map(normalizeHeader);

    const findIdxByAliases = (aliases) => {
      for (const alias of aliases) {
        const n = normalizeHeader(alias);
        const idx = normalizedHeaders.indexOf(n);
        if (idx !== -1) return idx;
      }
      return -1;
    };

    const colMap = {
      category:       ['business_category', 'category', 'industry', 'sector', 'business_type'],
      likes:          ['average_likes', 'avg_likes', 'likes', 'like'],
      comments:       ['average_comments', 'avg_comments', 'comments', 'comment'],
      shares:         ['average_shares', 'avg_shares', 'shares', 'share'],
      videoCount:     ['average_video_count', 'avg_video_count', 'video_count', 'videos', 'count'],
      followerCount:  ['average_follower_count', 'avg_follower_count', 'follower_count', 'followers'],
      followerGrowth: ['average_follower_growth', 'avg_follower_growth', 'follower_growth', 'growth_rate'],
      engagementRate: ['average_engagement_rate', 'avg_engagement_rate', 'engagement_rate', 'er'],
      videoViews:     ['average_video_views', 'avg_video_views', 'video_views', 'views']
    };

    const categoryIdx = findIdxByAliases(colMap.category);
    if (categoryIdx === -1) { Logger.log('❌ Could not find Category column.'); return []; }

    const benchmarks = [];
    for (let i = 1; i < data.length; i++) {
      if (!data[i][categoryIdx]) continue;
      benchmarks.push({
        category:          data[i][categoryIdx],
        avgLikes:          parseFloat(data[i][findIdxByAliases(colMap.likes)]) || 0,
        avgComments:       parseFloat(data[i][findIdxByAliases(colMap.comments)]) || 0,
        avgShares:         parseFloat(data[i][findIdxByAliases(colMap.shares)]) || 0,
        avgVideoCount:     parseFloat(data[i][findIdxByAliases(colMap.videoCount)]) || 0,
        avgFollowerCount:  parseFloat(data[i][findIdxByAliases(colMap.followerCount)]) || 0,
        avgFollowerGrowth: parseFloat(data[i][findIdxByAliases(colMap.followerGrowth)]) || 0,
        avgEngagementRate: parseFloat(data[i][findIdxByAliases(colMap.engagementRate)]) || 0,
        avgVideoViews:     parseFloat(data[i][findIdxByAliases(colMap.videoViews)]) || 0
      });
    }

    Logger.log(`[BENCHMARKS] Loaded ${benchmarks.length} rows from "${sheetName}" (ID: ${ss.getId()})`);
    return benchmarks;
  } catch (error) {
    Logger.log('getBenchmarkData Error: ' + error.toString());
    return [];
  }
}

function getFollowerActivityHeatmap_(filters = {}) {
  try {
    const sheetName = 'profile_data_audience_activity';
    const values = getSheetValuesCached_(sheetName);
    if (!values || values.length <= 1) return [];

    const headers = values[0].map(h => String(h).toLowerCase().trim());
    const dateIdx = headers.findIndex(h => h.includes('date') || h.includes('ngày') || h.includes('time') || h.includes('day'));
    const labelIdx = headers.indexOf('metric_label');
    const valueIdx = headers.indexOf('value');
    if (dateIdx === -1 || labelIdx === -1 || valueIdx === -1) return [];

    const startDate = filters.startDate ? new Date(filters.startDate) : null;
    const endDate = filters.endDate ? new Date(filters.endDate) : null;
    if (startDate) startDate.setHours(0, 0, 0, 0);
    if (endDate) endDate.setHours(23, 59, 59, 999);

    const pivot = {};
    for (let h = 0; h < 24; h++) pivot[h] = { 1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0, 7: 0 };

    values.slice(1).forEach(row => {
      const d = new Date(row[dateIdx]);
      if (isNaN(d.getTime())) return;
      if (startDate && d < startDate) return;
      if (endDate && d > endDate) return;
      const day = d.getDay();
      const pivotDay = day === 0 ? 7 : day;
      const hr = parseInt(row[labelIdx]);
      const val = parseFloat(row[valueIdx]) || 0;
      if (hr >= 0 && hr < 24) pivot[hr][pivotDay] += val;
    });

    return pivot;
  } catch (e) {
    Logger.log('Error generating activity heatmap: ' + e.toString());
    return [];
  }
}

// ============================================================
// DEBUG FUNCTIONS — Thêm vào cuối Code.gs, chạy trong Editor
// ============================================================

function debugFbColumns() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty("FB_SPREADSHEET_ID") || FB_SPREADSHEET_ID_FALLBACK;
  const ss = SpreadsheetApp.openById(ssId);
  
  Logger.log("=== FACEBOOK SPREADSHEET: " + ss.getName() + " ===");
  
  // List tất cả sheets
  ss.getSheets().forEach(sh => {
    Logger.log('Sheet: "' + sh.getName() + '" | Rows: ' + sh.getLastRow());
  });
  
  // Kiểm tra từng sheet quan trọng
  const sheetsToCheck = [
    "Page_Daily_Metrics",
    "Posts_Performance", 
    "Audience_City_Stats",
    "Page_impressions_unique_analytics"
  ];
  
  sheetsToCheck.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) {
      Logger.log('❌ Sheet NOT FOUND: "' + name + '"');
      return;
    }
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    Logger.log('✅ "' + name + '" columns: ' + headers.join(" | "));
    
    // Log row 2 để xem sample data
    if (sh.getLastRow() >= 2) {
      const sample = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0];
      Logger.log('   Sample row: ' + sample.join(" | "));
    }
  });
}

function debugTiktokSheets() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty("TIKTOK_DASHBOARD_SPREADSHEET_ID");
  
  if (!ssId) { Logger.log("❌ TIKTOK_DASHBOARD_SPREADSHEET_ID chưa set!"); return; }
  
  const ss = SpreadsheetApp.openById(ssId);
  Logger.log("=== TIKTOK SPREADSHEET: " + ss.getName() + " ===");
  
  ss.getSheets().forEach(sh => {
    const name = sh.getName();
    const rows = sh.getLastRow();
    if (rows > 1) {
      const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      Logger.log('✅ "' + name + '" (' + rows + ' rows) | Headers: ' + headers.slice(0,6).join(" | "));
    } else {
      Logger.log('⚠️  "' + name + '" (empty)');
    }
  });
  
  // Thử detect
  try {
    SHEET_NAME_PROFILE = null; // reset cache
    const detected = detectProfileSheet();
    Logger.log("✅ Detected profile sheet: " + detected);
  } catch(e) {
    Logger.log("❌ Detection FAILED: " + e.message);
  }
}

function debugFbDataRange() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty("FB_SPREADSHEET_ID") || "1kR1-USpdyNo4M8rEvOzYdAxhGFLljWIHHdqJxJG75CM";
  const ss = SpreadsheetApp.openById(ssId);
  const sh = ss.getSheetByName("Page_Daily_Metrics");
  
  const data = sh.getDataRange().getValues();
  let nonZeroRows = 0;
  let firstNonZero = null, lastNonZero = null;
  
  for (let i = 1; i < data.length; i++) {
    // Kiểm tra có ít nhất 1 metric > 0 không
    const hasData = data[i].slice(1).some(v => parseFloat(v) > 0);
    if (hasData) {
      nonZeroRows++;
      if (!firstNonZero) firstNonZero = data[i][0];
      lastNonZero = data[i][0];
    }
  }
  
  Logger.log("Total rows: " + (data.length - 1));
  Logger.log("Rows with data: " + nonZeroRows);
  Logger.log("First date with data: " + firstNonZero);
  Logger.log("Last date with data: " + lastNonZero);
  
  // Log 3 rows gần nhất có data
  Logger.log("=== 3 ROWS GẦN NHẤT CÓ DATA ===");
  let count = 0;
  for (let i = data.length - 1; i >= 1 && count < 3; i--) {
    const hasData = data[i].slice(1).some(v => parseFloat(v) > 0);
    if (hasData) {
      Logger.log("Row " + i + ": " + data[i].slice(0, 8).join(" | "));
      count++;
    }
  }
}

function debugFbInsightsFull() {
  const FROM = "2024-01-01";
  const TO   = "2026-01-12";

  // 1. Load raw data
  const data = loadFbData(true); // force refresh
  Logger.log("=== RAW DATA ===");
  Logger.log("daily rows: "      + data.daily.length);
  Logger.log("posts rows: "      + data.posts.length);
  Logger.log("city rows: "       + data.city.length);
  Logger.log("impression rows: " + data.impression.length);

  // 2. Test parseDate trên row đầu
  if (data.daily.length > 0) {
    const r0 = data.daily[0];
    Logger.log("=== DAILY ROW[0] ===");
    Logger.log("Date raw value: [" + typeof r0["Date"] + "] " + JSON.stringify(r0["Date"]));
    const parsed = parseDate(r0["Date"]);
    Logger.log("parseDate result: " + (parsed ? parsed.toISOString() : "NULL"));
  }

  // 3. Test filter
  const fromTs = dateToTs(FROM, false);
  const toTs   = dateToTs(TO,   true);
  Logger.log("=== FILTER RANGE ===");
  Logger.log("fromTs: " + fromTs + " (" + new Date(fromTs).toISOString() + ")");
  Logger.log("toTs:   " + toTs   + " (" + new Date(toTs).toISOString()   + ")");

  const filtered = data.daily.filter(r => {
    const d = parseDate(r["Date"]);
    if (!d) { return false; }
    return d.getTime() >= fromTs && d.getTime() <= toTs;
  });
  Logger.log("dailyFiltered: " + filtered.length + " rows");

  // 4. Test full getFbInsights
  try {
    const result = getFbInsights(FROM, TO, true);
    Logger.log("=== getFbInsights RESULT ===");
    Logger.log("meta: "        + JSON.stringify(result.meta));
    Logger.log("kpis: "        + JSON.stringify(result.kpis));
    Logger.log("trend labels count: " + (result.trend ? result.trend.labels.length : "NO TREND"));
    Logger.log("topPosts count: "     + (result.topPosts ? result.topPosts.length : "NO POSTS"));
  } catch(e) {
    Logger.log("getFbInsights ERROR: " + e.message + "\n" + e.stack);
  }
}

function debugTiktokDateRange() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty("TIKTOK_DASHBOARD_SPREADSHEET_ID");
  const ss = SpreadsheetApp.openById(ssId);
  const sh = ss.getSheetByName("profile_data");
  
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  Logger.log("Headers: " + headers.join(" | "));
  
  // Tìm date range
  let firstDate = null, lastDate = null;
  let nonZeroRows = 0;
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const dateVal = row[0]; // cột date đầu tiên
    const hasData = row.slice(1).some(v => parseFloat(v) > 0);
    
    if (hasData) {
      nonZeroRows++;
      if (!firstDate) firstDate = dateVal;
      lastDate = dateVal;
    }
  }
  
  Logger.log("Total rows: " + (data.length - 1));
  Logger.log("Rows with data: " + nonZeroRows);
  Logger.log("First date: " + firstDate);
  Logger.log("Last date: " + lastDate);
  
  // Log 3 rows cuối có data
  Logger.log("=== 3 ROWS GẦN NHẤT ===");
  let count = 0;
  for (let i = data.length - 1; i >= 1 && count < 3; i--) {
    const hasData = data[i].slice(1).some(v => parseFloat(v) > 0);
    if (hasData) {
      Logger.log("Row " + i + ": " + data[i].slice(0, 8).join(" | "));
      count++;
    }
  }
  
  // Check post_data date range
  const shPost = ss.getSheetByName("post_data");
  if (shPost) {
    const postData = shPost.getDataRange().getValues();
    Logger.log("=== POST_DATA ===");
    Logger.log("Headers: " + postData[0].join(" | "));
    if (postData.length > 1) {
      Logger.log("First post row: " + postData[1].slice(0, 6).join(" | "));
      Logger.log("Last post row: " + postData[postData.length-1].slice(0, 6).join(" | "));
    }
  }
}

function debugTiktokKpiCalc() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty("TIKTOK_DASHBOARD_SPREADSHEET_ID");
  const ss = SpreadsheetApp.openById(ssId);
  const sh = ss.getSheetByName("profile_data");
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  
  // Tìm index từng cột quan trọng
  const findIdx = (names) => {
    for (const n of names) {
      const idx = headers.findIndex(h => String(h).toLowerCase().trim() === n.toLowerCase());
      if (idx !== -1) return idx;
    }
    return -1;
  };
  
  const idxMap = {
    date:         findIdx(['date']),
    followers:    findIdx(['followers_count', 'followers']),
    video_views:  findIdx(['video_views', 'views']),
    profile_views:findIdx(['profile_views']),
    likes:        findIdx(['likes']),
    comments:     findIdx(['comments']),
    shares:       findIdx(['shares']),
    daily_new:    findIdx(['daily_new_followers', 'daily_total_followers']),
    activity:     findIdx(['audience_activity']),
  };
  Logger.log("Column indexes: " + JSON.stringify(idxMap));
  
  // Tính tổng 30 ngày gần nhất
  const cutoff = new Date('2026-02-14');
  let totals = { followers:0, video_views:0, profile_views:0, likes:0, comments:0, shares:0 };
  let rowCount = 0;
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const d = new Date(row[idxMap.date]);
    if (isNaN(d.getTime()) || d < cutoff) continue;
    rowCount++;
    totals.followers    = Math.max(totals.followers, parseFloat(row[idxMap.followers]) || 0);
    totals.video_views += parseFloat(row[idxMap.video_views]) || 0;
    totals.profile_views += parseFloat(row[idxMap.profile_views]) || 0;
    totals.likes       += parseFloat(row[idxMap.likes]) || 0;
    totals.comments    += parseFloat(row[idxMap.comments]) || 0;
    totals.shares      += parseFloat(row[idxMap.shares]) || 0;
  }
  
  Logger.log("Rows in range (Feb 14 - now): " + rowCount);
  Logger.log("Totals: " + JSON.stringify(totals));
  
  // Check audience_activity column
  if (idxMap.activity !== -1) {
    const sampleActivity = data[data.length-1][idxMap.activity];
    Logger.log("audience_activity sample: [" + typeof sampleActivity + "] " + JSON.stringify(String(sampleActivity).substring(0,100)));
  } else {
    Logger.log("audience_activity: NOT FOUND in headers");
  }
  
  // Check post_data cột quan trọng
  const shPost = ss.getSheetByName("post_data");
  if (shPost) {
    const postData = shPost.getDataRange().getValues();
    const postHeaders = postData[0];
    Logger.log("=== POST_DATA columns ===");
    Logger.log(postHeaders.join(" | "));
    
    // Tìm full_video_watched_rate
    const fvwrIdx = postHeaders.findIndex(h => String(h).toLowerCase().includes('full_video'));
    const newFollIdx = postHeaders.findIndex(h => String(h).toLowerCase().includes('new_follower'));
    Logger.log("full_video_watched_rate idx: " + fvwrIdx);
    Logger.log("new_followers idx: " + newFollIdx);
    
    // Sample 3 rows cuối
    for (let i = Math.max(1, postData.length-3); i < postData.length; i++) {
      Logger.log("post row " + i + ": views=" + postData[i][4] + 
                 " reach=" + postData[i][5] + 
                 " likes=" + postData[i][8] + 
                 " fvwr=" + (fvwrIdx !== -1 ? postData[i][fvwrIdx] : 'N/A') +
                 " newFoll=" + (newFollIdx !== -1 ? postData[i][newFollIdx] : 'N/A'));
    }
  }
}

function debugTiktokInArko() {
  // Reset TikTok cache hoàn toàn
  dataCache = null;
  postDataCache = null;
  audienceActivityCache = null;
  sheetValuesCache = {};
  SHEET_NAME_PROFILE = null;
  SHEET_NAME_POSTS = null;
  SHEET_NAME_AUDIENCE_ACTIVITY = null;
  
  // Kiểm tra spreadsheet ID
  const props = PropertiesService.getScriptProperties();
  const tkId = props.getProperty('TIKTOK_DASHBOARD_SPREADSHEET_ID');
  Logger.log('TikTok SS ID: ' + tkId);
  
  // Thử gọi trực tiếp
  try {
    const ss = getSpreadsheet_();
    Logger.log('getSpreadsheet_() returns: ' + ss.getName() + ' (ID: ' + ss.getId() + ')');
    
    const profile = detectProfileSheet();
    Logger.log('Detected profile sheet: ' + profile);
    
    // Thử load 1 row
    const { data, headerMap } = getCachedProfileData_();
    Logger.log('Profile data rows: ' + data.length);
    Logger.log('headerMap.date: ' + headerMap.date);
    Logger.log('headerMap.followers_count: ' + headerMap.followers_count);
    Logger.log('headerMap.video_views: ' + headerMap.video_views);
    
    // Test filter 30 ngày
    const filters = {
      startDate: '2026-02-14',
      endDate: '2026-03-15'
    };
    const startDate = new Date(filters.startDate);
    const endDate = new Date(filters.endDate);
    startDate.setHours(0,0,0,0);
    endDate.setHours(23,59,59,999);
    
    const filtered = data.filter(row => {
      const d = new Date(row[headerMap.date]);
      if (isNaN(d.getTime())) return false;
      return d >= startDate && d <= endDate;
    });
    Logger.log('Filtered rows (Feb14-Mar15): ' + filtered.length);
    
    if (filtered.length > 0) {
      const last = filtered[filtered.length-1];
      Logger.log('Last filtered row date: ' + last[headerMap.date]);
      Logger.log('followers: ' + last[headerMap.followers_count]);
      Logger.log('video_views: ' + last[headerMap.video_views]);
    }
    
    // Test KPI calc
    const kpis = calculateKPIs(filtered, headerMap, filters);
    Logger.log('KPIs: ' + JSON.stringify(kpis));
    
  } catch(e) {
    Logger.log('ERROR: ' + e.message + '\n' + e.stack);
  }
}

// ============================================================
// LIVEPULSE — TikTok Livestream Dashboard Backend v2.0
// ============================================================

const LIVE_SS_ID = "1idMxznJRzqSyXWinkCcgvTuwkCfhiWHWGWt8zBxAVQg";
const LIVE_SHEET = "Live type-Livestream lv (Room ID + Day)";
const LS_CACHE   = "livepulse_v5";
const LS_TTL     = 300;

function pDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  const d = new Date(v); if (isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}
function fDate_(d) {
  if (!d) return null;
  return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');
}
function pNum_(v) {
  if (v===null||v===undefined||v==='') return 0;
  if (typeof v==='number') return isNaN(v)?0:v;
  const n=parseFloat(String(v).replace(/[^0-9.\-]/g,'')); return isNaN(n)?0:n;
}
function parseDurMin_(s) {
  if (!s) return 0; s=String(s).trim();
  let h=0,m=0;
  const hm=s.match(/(\d+)\s*h/); if(hm) h=parseInt(hm[1]);
  const mm=s.match(/(\d+)\s*m/); if(mm) m=parseInt(mm[1]);
  return h*60+m;
}

function getRaw_(force) {
  const cache=CacheService.getScriptCache();
  if (!force) {
    try {
      const meta=cache.get(LS_CACHE+'_meta');
      if (meta) {
        const {n}=JSON.parse(meta);
        const keys=Array.from({length:n},(_,i)=>LS_CACHE+'_'+i);
        const all=cache.getAll(keys);
        if (Object.keys(all).length===n) return JSON.parse(keys.map(k=>all[k]).join(''));
      }
    } catch(e){}
  }
  const ss=SpreadsheetApp.openById(LIVE_SS_ID);
  const sh=ss.getSheetByName(LIVE_SHEET);
  if (!sh) throw new Error('Sheet not found: '+LIVE_SHEET);
  const vals=sh.getDataRange().getValues();
  const headers=vals[0].map(h=>String(h).trim().replace(/\n/g,''));
  const rows=[];
  for (let i=1;i<vals.length;i++){const r={};headers.forEach((h,j)=>{r[h]=vals[i][j];});rows.push(r);}
  try {
    const json=JSON.stringify(rows),CHUNK=80000;
    const chunks=Math.ceil(json.length/CHUNK),parts={};
    for(let i=0;i<chunks;i++) parts[LS_CACHE+'_'+i]=json.substring(i*CHUNK,(i+1)*CHUNK);
    cache.putAll(parts,LS_TTL);
    cache.put(LS_CACHE+'_meta',JSON.stringify({n:chunks}),LS_TTL);
  } catch(e){}
  return rows;
}

function getLivestreamDashboard(params) {
  try {
    params=params||{};

    // ── Datetime helpers ──────────────────────────────────────
    function getLaunchDate_(v) {
      if (!v) return null;
      if (v instanceof Date) return v;
      const d = new Date(v); return isNaN(d.getTime()) ? null : d;
    }
    function getLaunchHour_(v) {
      const d = getLaunchDate_(v); return d ? d.getHours() : null;
    }
    function fmtLaunchDateTime_(v) {
      const d = getLaunchDate_(v);
      if (!d) return String(v||'').substring(0,19);
      const p = n => String(n).padStart(2,'0');
      return d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate())
        +'T'+p(d.getHours())+':'+p(d.getMinutes())+':'+p(d.getSeconds());
    }

    // ── Helper: tính chi phí thuê host của 1 session ──────────
    // Chi phí = rate(VND/giờ) × thời_lượng(phút) / 60
    function calcHostCost_(r) {
      const rate = pNum_(r['Chi phí thuê host (giờ)']);
      if (!rate) return 0;
      const durMin = parseDurMin_(r['live_duration']);
      return rate * (durMin / 60);
    }

    let rows=getRaw_(params.forceRefresh||false);

    // ── Pre-filter: loại bỏ các dòng "phantom" ───────────────
    rows = rows.filter(r => {
      const cost = pNum_(r['cost']);
      if (cost !== 0) return true;
      const statDay  = pDate_(r['Stat Time Day']);
      const launched = pDate_(r['live_launched_time']);
      if (!statDay || !launched) return false;
      return statDay.getTime() === launched.getTime();
    });

    let sd=params.startDate?pDate_(params.startDate):null;
    let ed=params.endDate?pDate_(params.endDate):null;
    if (ed) ed.setHours(23,59,59,999);
    let filtered=rows.filter(r=>{
      const d=pDate_(r['Stat Time Day']); if(!d) return false;
      if(sd&&d<sd) return false; if(ed&&d>ed) return false; return true;
    });
    if (params.liveNames&&params.liveNames.length>0) {
      const s=new Set(params.liveNames); filtered=filtered.filter(r=>s.has(r['live_name']));
    }

    const allNames=[...new Set(rows.map(r=>r['live_name']).filter(Boolean))].sort();
    const allDates=rows.map(r=>pDate_(r['live_launched_time'])).filter(Boolean);
    const minDate=allDates.length?fDate_(new Date(Math.min(...allDates.map(d=>d.getTime())))):null;
    const maxDate=allDates.length?fDate_(new Date(Math.max(...allDates.map(d=>d.getTime())))):null;

    // ── Chi phí thuê host theo phiên (Room Id) ────────────────
    // Tính 1 lần duy nhất mỗi phiên, không nhân theo số stat day
    const hostCostByRoom = {};
    {
      const seenHC = new Set();
      filtered.forEach(r => {
        const rid = String(r['Room Id']||'');
        if (!rid || seenHC.has(rid)) return;
        seenHC.add(rid);
        hostCostByRoom[rid] = calcHostCost_(r);
      });
    }
    const totHostCost = Object.values(hostCostByRoom).reduce((s,v)=>s+v, 0);

    // ── KPIs ─────────────────────────────────────────────────
    // totAdsCost = tổng chi phí ads (từ cột cost)
    // totCost    = totAdsCost + totHostCost (TỔNG CHI PHÍ THỰC TẾ)
    let totRev=0,totOrders=0,totViews=0,totViews10s=0,totFollows=0,totAdsCost=0,totNetCost=0;
    filtered.forEach(r=>{
      totRev      +=pNum_(r['gross_revenue']); totOrders+=pNum_(r['orders']);
      totViews    +=pNum_(r['live_views']);     totViews10s+=pNum_(r['10_second_live_views']);
      totFollows  +=pNum_(r['live_follows']);   totAdsCost+=pNum_(r['cost']); totNetCost+=pNum_(r['net_cost']);
    });
    const totCost = totAdsCost + totHostCost;   // TỔNG CHI PHÍ = ads + host

    const avgROI=totCost>0?totRev/totCost:0;

    const sessionLaunchSet=new Set();
    filtered.forEach(r=>{ if(r['Room Id']) sessionLaunchSet.add(String(r['Room Id'])); });
    const totSessions = sessionLaunchSet.size;

    // ── Helper: tính thời lượng hiệu quả trong khoảng filter ─
    function getEffectiveDurMin_(launchRaw, totalMin) {
      if (!launchRaw || !totalMin) return totalMin || 0;
      const launchDt = (launchRaw instanceof Date) ? launchRaw : new Date(launchRaw);
      if (isNaN(launchDt.getTime())) return totalMin;
      const sessionEndMs = launchDt.getTime() + totalMin * 60000;
      const windowStart = sd ? sd.getTime() : -Infinity;
      const windowEnd   = ed ? ed.getTime() + 1 : Infinity;
      const effStart = Math.max(launchDt.getTime(), windowStart);
      const effEnd   = Math.min(sessionEndMs,       windowEnd);
      if (effEnd <= effStart) return 0;
      return Math.round((effEnd - effStart) / 60000);
    }

    const seenDur=new Set();
    let totDurMin=0;
    filtered.forEach(r=>{
      const rid=String(r['Room Id']||''); if(!rid||seenDur.has(rid)) return;
      seenDur.add(rid);
      totDurMin += getEffectiveDurMin_(r['live_launched_time'], parseDurMin_(r['live_duration']));
    });

    const totDiscount=totAdsCost-totNetCost; // discount chỉ tính trên ads
    const avgCVR=totViews>0?totOrders/totViews*100:0;
    const avgRetention=totViews>0?totViews10s/totViews*100:0;
    const avgFollowRate=totViews>0?totFollows/totViews*100:0;
    const avgRevPerView=totViews>0?totRev/totViews:0;
    const avgCPO=totOrders>0?totCost/totOrders:0;
    const avgCostPerView    = totViews>0    ? totCost/totViews    : 0;
    const avgCostPer10sView = totViews10s>0 ? totCost/totViews10s : 0;
    const totProfit=totRev-totCost;
    const profitMargin=totRev>0?totProfit/totRev*100:0;
    const avgCPF=totFollows>0?totCost/totFollows:0;
    const avgROIAds=totAdsCost>0?totRev/totAdsCost:0;

    // ── Previous period KPIs ──────────────────────────────────
    let prevKpis = null;
    if (sd || ed) {
      const curStart = sd ? sd.getTime() : (ed ? ed.getTime() : null);
      const curEnd   = ed ? ed.getTime() : (sd ? sd.getTime()+86399999 : null);
      if (curStart !== null && curEnd !== null) {
        const spanMs   = curEnd - curStart + 1;
        const prevEnd  = new Date(curStart - 1);
        const prevStart= new Date(curStart - spanMs);
        prevEnd.setHours(23,59,59,999);

        let prevRev=0,prevOrders=0,prevViews=0,prevViews10s=0,prevFollows=0,prevAdsCost=0,prevNetCost=0;
        const prevSessionSet=new Set();
        const prevHostCostByRoom = {};
        const seenHCPrev = new Set();

        rows.forEach(r=>{
          const d=pDate_(r['Stat Time Day']); if(!d) return;
          const dm=d.getTime();
          if(dm<prevStart.getTime()||dm>prevEnd.getTime()) return;
          if(params.liveNames&&params.liveNames.length>0){
            if(!params.liveNames.includes(r['live_name'])) return;
          }
          prevRev    +=pNum_(r['gross_revenue']); prevOrders+=pNum_(r['orders']);
          prevViews  +=pNum_(r['live_views']);     prevViews10s+=pNum_(r['10_second_live_views']);
          prevFollows+=pNum_(r['live_follows']);   prevAdsCost+=pNum_(r['cost']); prevNetCost+=pNum_(r['net_cost']);
          if(r['Room Id']) prevSessionSet.add(String(r['Room Id']));

          // Tính host cost cho prev period
          const rid = String(r['Room Id']||'');
          if (rid && !seenHCPrev.has(rid)) {
            seenHCPrev.add(rid);
            prevHostCostByRoom[rid] = calcHostCost_(r);
          }
        });

        const prevHostCost = Object.values(prevHostCostByRoom).reduce((s,v)=>s+v, 0);
        const prevCost     = prevAdsCost + prevHostCost; // tổng chi phí kỳ trước

        const prevAOV      = prevOrders>0 ? prevRev/prevOrders    : 0;
        const prevROI      = prevCost>0   ? prevRev/prevCost       : 0;
        const prevROIAds   = prevAdsCost>0? prevRev/prevAdsCost    : 0;
        const prevCPO      = prevOrders>0 ? prevCost/prevOrders    : 0;
        const prevCPV      = prevViews>0  ? prevCost/prevViews     : 0;
        const prevProfit   = prevRev - prevCost;
        const prevDiscount = prevAdsCost - prevNetCost;
        const prevSessions = prevSessionSet.size;
        prevKpis = {
          rev:prevRev, orders:prevOrders, views:prevViews, follows:prevFollows,
          cost:prevCost, adsCost:prevAdsCost, hostCost:prevHostCost,
          roi:prevROI, roiAds:prevROIAds, aov:prevAOV, cpo:prevCPO, cpv:prevCPV,
          profit:prevProfit, discount:prevDiscount, sessions:prevSessions,
          startDate: fDate_(prevStart), endDate: fDate_(prevEnd)
        };
      }
    }

    // ── Daily trend ───────────────────────────────────────────
    const dayMap={};
    filtered.forEach(r=>{
      const d=pDate_(r['Stat Time Day']); if(!d) return;
      const k=fDate_(d);
      if(!dayMap[k]) dayMap[k]={date:k,rev:0,orders:0,views:0,views10s:0,adsCost:0,cost:0,netCost:0,follows:0};
      dayMap[k].rev     +=pNum_(r['gross_revenue']); dayMap[k].orders+=pNum_(r['orders']);
      dayMap[k].views   +=pNum_(r['live_views']);    dayMap[k].views10s+=pNum_(r['10_second_live_views']);
      dayMap[k].adsCost +=pNum_(r['cost']);          dayMap[k].netCost+=pNum_(r['net_cost']);
      dayMap[k].follows +=pNum_(r['live_follows']);
    });
    // Gán host cost vào ngày đầu tiên của phiên trong khoảng filter
    {
      const earliestDayByRoom = {};
      filtered.forEach(r => {
        const rid = String(r['Room Id']||''); if(!rid) return;
        const d = pDate_(r['Stat Time Day']); if(!d) return;
        const dk = fDate_(d);
        if (!earliestDayByRoom[rid] || dk < earliestDayByRoom[rid]) earliestDayByRoom[rid] = dk;
      });
      Object.entries(hostCostByRoom).forEach(([rid, hc]) => {
        const dk = earliestDayByRoom[rid];
        if (dk && dayMap[dk]) dayMap[dk].cost += hc;
      });
    }
    // cost = adsCost + hostCost (đã được cộng dồn ở trên)
    Object.values(dayMap).forEach(d => { d.cost += d.adsCost; });

    const dailyTrend=Object.values(dayMap).map(d=>({
      ...d,
      roi:d.cost>0?d.rev/d.cost:0,
      cpo:d.orders>0?d.cost/d.orders:0,
      cvr:d.views>0?d.orders/d.views*100:0,
      retention:d.views>0?d.views10s/d.views*100:0,
      followRate:d.views>0?d.follows/d.views*100:0,
      profit:d.rev-d.cost,
      profitMargin:d.rev>0?(d.rev-d.cost)/d.rev*100:0
    })).sort((a,b)=>a.date.localeCompare(b.date));

    // ── Khung giờ ─────────────────────────────────────────────
    const KG_ORDER=['Buổi sáng (9h-12h)','Buổi trưa (12h-14h)','Buổi chiều (14h-18h)','Buổi tối (18h-22h)','Khuya (22h-5h)'];
    const kgMap={};
    const kgHostSeen = new Set();
    filtered.forEach(r=>{
      const k=r['Khung giờ']||'Khác';
      if(!kgMap[k]) kgMap[k]={name:k,rev:0,orders:0,views:0,views10s:0,cost:0,follows:0,sessions:0};
      kgMap[k].rev+=pNum_(r['gross_revenue']); kgMap[k].orders+=pNum_(r['orders']);
      kgMap[k].views+=pNum_(r['live_views']);  kgMap[k].views10s+=pNum_(r['10_second_live_views']);
      kgMap[k].cost+=pNum_(r['cost']);         kgMap[k].follows+=pNum_(r['live_follows']);
      kgMap[k].sessions++;
      // Cộng host cost 1 lần mỗi phiên
      const rid = String(r['Room Id']||'');
      if (rid && !kgHostSeen.has(rid) && hostCostByRoom[rid]) {
        kgMap[k].cost += hostCostByRoom[rid];
        kgHostSeen.add(rid);
      }
    });
    const khungGio=KG_ORDER.filter(k=>kgMap[k]).map(k=>({
      ...kgMap[k],
      roi:       kgMap[k].cost>0?kgMap[k].rev/kgMap[k].cost:0,
      cvr:       kgMap[k].views>0?kgMap[k].orders/kgMap[k].views*100:0,
      retention: kgMap[k].views>0?kgMap[k].views10s/kgMap[k].views*100:0,
      followRate:kgMap[k].views>0?kgMap[k].follows/kgMap[k].views*100:0,
      revPerView:kgMap[k].views>0?kgMap[k].rev/kgMap[k].views:0,
      cpo:       kgMap[k].orders>0?kgMap[k].cost/kgMap[k].orders:0
    }));

    // ── DOW ───────────────────────────────────────────────────
    const DOW_EN=['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'];
    const DOW_VN=['Thứ 2','Thứ 3','Thứ 4','Thứ 5','Thứ 6','Thứ 7','CN'];
    const dowMap={};
    const dowHostSeen = new Set();
    filtered.forEach(r=>{
      const k=r['Thứ trong tuần']||''; if(!k) return;
      if(!dowMap[k]) dowMap[k]={name:k,rev:0,orders:0,views:0,views10s:0,cost:0,sessions:0};
      dowMap[k].rev+=pNum_(r['gross_revenue']); dowMap[k].orders+=pNum_(r['orders']);
      dowMap[k].views+=pNum_(r['live_views']);  dowMap[k].views10s+=pNum_(r['10_second_live_views']);
      dowMap[k].cost+=pNum_(r['cost']);         dowMap[k].sessions++;
      const rid = String(r['Room Id']||'');
      if (rid && !dowHostSeen.has(rid) && hostCostByRoom[rid]) {
        dowMap[k].cost += hostCostByRoom[rid];
        dowHostSeen.add(rid);
      }
    });
    const dowStats=DOW_EN.filter(d=>dowMap[d]).map(d=>({
      ...dowMap[d], label:DOW_VN[DOW_EN.indexOf(d)],
      roi:      dowMap[d].cost>0?dowMap[d].rev/dowMap[d].cost:0,
      cvr:      dowMap[d].views>0?dowMap[d].orders/dowMap[d].views*100:0,
      retention:dowMap[d].views>0?dowMap[d].views10s/dowMap[d].views*100:0,
      cpo:      dowMap[d].orders>0?dowMap[d].cost/dowMap[d].orders:0
    }));

    // ── Monthly ───────────────────────────────────────────────
    const mMap={};
    filtered.forEach(r=>{
      const d=pDate_(r['Stat Time Day']); if(!d) return;
      const mk=d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');
      if(!mMap[mk]) mMap[mk]={month:mk,rev:0,orders:0,views:0,views10s:0,adsCost:0,cost:0,netCost:0,follows:0,sessions:new Set()};
      mMap[mk].rev+=pNum_(r['gross_revenue']); mMap[mk].orders+=pNum_(r['orders']);
      mMap[mk].views+=pNum_(r['live_views']);  mMap[mk].views10s+=pNum_(r['10_second_live_views']);
      mMap[mk].adsCost+=pNum_(r['cost']);      mMap[mk].netCost+=pNum_(r['net_cost']);
      mMap[mk].follows+=pNum_(r['live_follows']);
      if(r['Room Id']) mMap[mk].sessions.add(String(r['Room Id']));
    });
    // Gán host cost vào tháng đầu tiên của phiên trong khoảng filter
    {
      const earliestMonthByRoom = {};
      filtered.forEach(r => {
        const rid = String(r['Room Id']||''); if(!rid) return;
        const d = pDate_(r['Stat Time Day']); if(!d) return;
        const mk = d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0');
        if (!earliestMonthByRoom[rid] || mk < earliestMonthByRoom[rid]) earliestMonthByRoom[rid] = mk;
      });
      Object.entries(hostCostByRoom).forEach(([rid, hc]) => {
        const mk = earliestMonthByRoom[rid];
        if (mk && mMap[mk]) mMap[mk].cost += hc;
      });
    }
    Object.values(mMap).forEach(m => { m.cost += m.adsCost; });

    const monthly=Object.values(mMap).map(m=>({
      ...m, sessions:m.sessions.size,
      roi:       m.cost>0?m.rev/m.cost:0,
      cpo:       m.orders>0?m.cost/m.orders:0,
      discount:  m.adsCost-m.netCost,
      retention: m.views>0?m.views10s/m.views*100:0,
      cvr:       m.views>0?m.orders/m.views*100:0,
      revPerSess:m.sessions.size>0?m.rev/m.sessions.size:0,
      profit:    m.rev-m.cost,
      profitMargin: m.rev>0?(m.rev-m.cost)/m.rev*100:0
    })).sort((a,b)=>a.month.localeCompare(b.month));

    const sortedM=[...monthly].sort((a,b)=>b.month.localeCompare(a.month));
    const cur=sortedM[0]||null, prev=sortedM[1]||null, mom={};
    if(cur&&prev) ['rev','orders','views','follows','sessions','cost'].forEach(k=>{
      const c=cur[k]||0,p=prev[k]||0;
      mom[k]=p>0?+((c-p)/p*100).toFixed(1):(c>0?100:0);
    });

    // ── Duration analysis ─────────────────────────────────────
    const DUR_BINS=[
      {label:'< 1h',min:0,max:60},{label:'1–2h',min:60,max:120},
      {label:'2–3h',min:120,max:180},{label:'3–4h',min:180,max:240},
      {label:'4–5h',min:240,max:300},{label:'> 5h',min:300,max:9999}
    ];
    const durMap={};
    DUR_BINS.forEach(b=>{durMap[b.label]={label:b.label,sessions:0,rev:0,orders:0,views:0,cost:0};});
    const seenRooms={};
    filtered.forEach(r=>{
      const rid=String(r['Room Id']||''); if(!rid||seenRooms[rid]) return;
      seenRooms[rid]=true;
      const totalMin=parseDurMin_(r['live_duration']);
      const dur=getEffectiveDurMin_(r['live_launched_time'], totalMin);
      const bin=DUR_BINS.find(b=>dur>b.min&&dur<=b.max); if(!bin) return;
      const b=durMap[bin.label];
      b.sessions++; b.rev+=pNum_(r['gross_revenue']); b.orders+=pNum_(r['orders']);
      b.views+=pNum_(r['live_views']);
      // Chi phí = ads (từ dòng đầu tiên của phiên này) + host cost
      b.cost+=pNum_(r['cost']) + (hostCostByRoom[rid]||0);
    });
    const durAnalysis=DUR_BINS.map(b=>({
      ...durMap[b.label],
      roi:       durMap[b.label].cost>0?durMap[b.label].rev/durMap[b.label].cost:0,
      cvr:       durMap[b.label].views>0?durMap[b.label].orders/durMap[b.label].views*100:0,
      cpo:       durMap[b.label].orders>0?durMap[b.label].cost/durMap[b.label].orders:0,
      revPerSess:durMap[b.label].sessions>0?durMap[b.label].rev/durMap[b.label].sessions:0
    })).filter(b=>b.sessions>0);

    // ── Heatmap Khung × DOW ───────────────────────────────────
    const hmMap={};
    filtered.forEach(r=>{
      const kg=r['Khung giờ']||'', dow=r['Thứ trong tuần']||''; if(!kg||!dow) return;
      const k=kg+'|||'+dow;
      if(!hmMap[k]) hmMap[k]={khung:kg,dow,rev:0,orders:0,sessions:0};
      hmMap[k].rev+=pNum_(r['gross_revenue']); hmMap[k].orders+=pNum_(r['orders']); hmMap[k].sessions++;
    });
    const heatmap=Object.values(hmMap);

    // ── Live Name comparison ──────────────────────────────────
    const lnMap={};
    const lnHostSeen = new Set();
    filtered.forEach(r=>{
      const n=r['live_name']||'Unknown';
      if(!lnMap[n]) lnMap[n]={name:n,sessions:new Set(),rev:0,orders:0,views:0,views10s:0,cost:0,follows:0};
      lnMap[n].rev+=pNum_(r['gross_revenue']); lnMap[n].orders+=pNum_(r['orders']);
      lnMap[n].views+=pNum_(r['live_views']);  lnMap[n].views10s+=pNum_(r['10_second_live_views']);
      lnMap[n].cost+=pNum_(r['cost']);         lnMap[n].follows+=pNum_(r['live_follows']);
      if(r['Room Id']) lnMap[n].sessions.add(String(r['Room Id']));
      // Host cost 1 lần mỗi phiên
      const rid = String(r['Room Id']||'');
      if (rid && !lnHostSeen.has(rid) && hostCostByRoom[rid]) {
        lnMap[n].cost += hostCostByRoom[rid];
        lnHostSeen.add(rid);
      }
    });
    const liveNameStats=Object.values(lnMap).map(ln=>({
      name:ln.name, sessions:ln.sessions.size, rev:ln.rev, orders:ln.orders,
      views:ln.views, cost:ln.cost, follows:ln.follows,
      roi:       ln.cost>0?ln.rev/ln.cost:0,
      cvr:       ln.views>0?ln.orders/ln.views*100:0,
      retention: ln.views>0?ln.views10s/ln.views*100:0,
      revPerSess:ln.sessions.size>0?ln.rev/ln.sessions.size:0,
      avgViews:  ln.sessions.size>0?ln.views/ln.sessions.size:0,
      cpo:       ln.orders>0?ln.cost/ln.orders:0
    })).sort((a,b)=>b.rev-a.rev);

    // ── Top Lives (per session) ───────────────────────────────
    const rmMap={};
    filtered.forEach(r=>{
      const rid=r['Room Id']; if(!rid) return;
      const k=String(rid);
      if(!rmMap[k]) rmMap[k]={
        roomId:k, liveName:r['live_name']||'',
        launchTime: fmtLaunchDateTime_(r['live_launched_time']),
        duration:r['live_duration']||'',
        durMin:parseDurMin_(r['live_duration']),
        durMinEff:getEffectiveDurMin_(r['live_launched_time'], parseDurMin_(r['live_duration'])),
        thu:r['Thứ trong tuần']||'', khung:r['Khung giờ']||'',
        rev:0,orders:0,views:0,views10s:0,follows:0,adsCost:0,cost:0,netCost:0
      };
      rmMap[k].rev+=pNum_(r['gross_revenue']);    rmMap[k].orders+=pNum_(r['orders']);
      rmMap[k].views+=pNum_(r['live_views']);      rmMap[k].views10s+=pNum_(r['10_second_live_views']);
      rmMap[k].follows+=pNum_(r['live_follows']); rmMap[k].adsCost+=pNum_(r['cost']); rmMap[k].netCost+=pNum_(r['net_cost']);
    });
    const topLives=Object.values(rmMap).map(r=>{
      const hc = hostCostByRoom[r.roomId] || 0;
      const totalCost = r.adsCost + hc;
      return {
        ...r,
        hostCost:  hc,
        cost:      totalCost,     // cost trong topLives = TỔNG (ads + host)
        adsCost:   r.adsCost,
        roi:       totalCost>0?r.rev/totalCost:0,
        roiAds:    r.adsCost>0?r.rev/r.adsCost:0,
        cvr:       r.views>0?r.orders/r.views*100:0,
        retention: r.views>0?r.views10s/r.views*100:0,
        cpo:       r.orders>0?totalCost/r.orders:0,
        revPerMin: r.durMinEff>0?r.rev/r.durMinEff:0
      };
    }).sort((a,b)=>b.rev-a.rev).slice(0,50);

    // ── Hour breakdown (launch hour 0-23) ─────────────────────
    const hourMap={};
    const hourHostSeen = new Set();
    filtered.forEach(r=>{
      const h=getLaunchHour_(r['live_launched_time']); if(h===null) return;
      if(!hourMap[h]) hourMap[h]={hour:h,rev:0,orders:0,sessions:0,views:0,cost:0};
      hourMap[h].rev+=pNum_(r['gross_revenue']); hourMap[h].orders+=pNum_(r['orders']);
      hourMap[h].views+=pNum_(r['live_views']);   hourMap[h].cost+=pNum_(r['cost']);
      const rid = String(r['Room Id']||'');
      if (rid && !hourHostSeen.has(rid) && hostCostByRoom[rid]) {
        hourMap[h].cost += hostCostByRoom[rid];
        hourHostSeen.add(rid);
      }
    });
    const seenHour={};
    filtered.forEach(r=>{
      const h=getLaunchHour_(r['live_launched_time']); if(h===null) return;
      const rid=String(r['Room Id']||''); if(!rid) return;
      const hk=h+'_'+rid;
      if(seenHour[hk]) return; seenHour[hk]=true;
      if(hourMap[h]) hourMap[h].sessions++;
    });
    const hourStats=Array.from({length:24},(_,h)=>hourMap[h]?{
      ...hourMap[h],
      roi:hourMap[h].cost>0?hourMap[h].rev/hourMap[h].cost:0,
      cvr:hourMap[h].views>0?hourMap[h].orders/hourMap[h].views*100:0,
      revPerSess:hourMap[h].sessions>0?hourMap[h].rev/hourMap[h].sessions:0
    }:{hour:h,rev:0,orders:0,sessions:0,views:0,cost:0,roi:0,cvr:0,revPerSess:0});

    // ── Weekly cadence (ISO week) ─────────────────────────────
    const wkMap={};
    filtered.forEach(r=>{
      const lt=getLaunchDate_(r['live_launched_time']); if(!lt) return;
      const rid=String(r['Room Id']||''); if(!rid) return;
      const d=new Date(lt); d.setHours(0,0,0,0);
      const jan4=new Date(d.getFullYear(),0,4);
      const w=Math.ceil(((d-jan4)/86400000+jan4.getDay()+1)/7);
      const wk=d.getFullYear()+'-W'+String(w).padStart(2,'0');
      if(!wkMap[wk]) wkMap[wk]={week:wk,sessions:new Set(),rev:0,orders:0,views:0};
      wkMap[wk].sessions.add(rid);
      wkMap[wk].rev+=pNum_(r['gross_revenue']); wkMap[wk].orders+=pNum_(r['orders']);
      wkMap[wk].views+=pNum_(r['live_views']);
    });
    const weeklyTrend=Object.values(wkMap).map(w=>({
      week:w.week, sessions:w.sessions.size, rev:w.rev, orders:w.orders, views:w.views,
      revPerSess:w.sessions.size>0?w.rev/w.sessions.size:0
    })).sort((a,b)=>a.week.localeCompare(b.week));

    return {
      ok:true,
      meta:{minDate,maxDate,liveNames:allNames},
      kpis:{totRev,totOrders,avgROI,avgROIAds,totViews,totSessions,totFollows,
            totCost,totAdsCost,totHostCost,totNetCost,
            totDiscount,avgCPO,avgCVR,avgRetention,avgFollowRate,avgRevPerView,
            totProfit,profitMargin,avgCPF,totViews10s,
            avgCostPerView,avgCostPer10sView,totDurMin},
      prevKpis,
      mom, curMonth:cur?cur.month:null, prevMonth:prev?prev.month:null,
      dailyTrend, khungGio, dowStats, monthly, topLives,
      durAnalysis, heatmap, liveNameStats,
      hourStats, weeklyTrend
    };
  } catch(err) {
    Logger.log('ERROR: '+err.message+'\n'+err.stack);
    return {ok:false,error:err.message};
  }
}

//=====================================
// FACEBOOK ADS
//=====================================

// ── FACEBOOK ADS CONFIG ──────────────────────────────────────
const FB_ADS_SPREADSHEET_ID = '1qTrX8WANTssXOmIbxvaIHh-x3a6qgmcyPgHAGyHyGxg';
const FB_ADS_CACHE_KEY = 'arko_fbads_v1';
const FB_ADS_CACHE_TTL = 600;
const FB_ADS_MAX_ROWS  = 60000;

const FB_ADS_SHEET_KEYWORDS = {
  adset:    ['Adset Data',  'adset'],
  demo:     ['Demographic', 'demographic'],
  location: ['Location',    'location'],
  device:   ['Device',      'device', 'platform'],
  time:     ['Time',        'time breakdown', 'hourly'],
};

// ============================================================
// FACEBOOK ADS MODULE — tích hợp từ Arko FB Ads Dashboard
// ============================================================

function findFbAdsSheet_(key) {
  const ss = SpreadsheetApp.openById(FB_ADS_SPREADSHEET_ID);
  for (const kw of (FB_ADS_SHEET_KEYWORDS[key] || [])) {
    const s = ss.getSheets().find(
      s => s.getName().toLowerCase().includes(kw.toLowerCase())
    );
    if (s) return s;
  }
  return null;
}

function fbAdsSheetToObjects_(key) {
  const sheet = findFbAdsSheet_(key);
  if (!sheet) return [];
  const lastRow = Math.min(sheet.getLastRow(), FB_ADS_MAX_ROWS + 1);
  if (lastRow < 2) return [];
  const vals    = sheet.getRange(1, 1, lastRow, sheet.getLastColumn()).getValues();
  const headers = vals[0];
  return vals.slice(1)
    .filter(r => r.some(c => c !== '' && c !== null))
    .map(row => {
      const o = {};
      headers.forEach((h, i) => { o[h] = row[i]; });
      return o;
    });
}

function fbAdsFilterByDate_(rows, from, to) {
  if (!from && !to) return rows;
  const dFrom = from ? new Date(from) : null;
  const dTo   = to   ? new Date(to)   : null;
  if (dTo) dTo.setHours(23, 59, 59);
  return rows.filter(r => {
    const d = new Date(r['date_start']);
    if (isNaN(d)) return false;
    if (dFrom && d < dFrom) return false;
    if (dTo   && d > dTo)   return false;
    return true;
  });
}

function fbAdsSum_(rows, f) {
  return rows.reduce((a, r) => a + (Number(r[f]) || 0), 0);
}

function fbAdsGroupBy_(rows, key, fields) {
  const m = {};
  rows.forEach(r => {
    const k = r[key] || 'Unknown';
    if (!m[k]) { m[k] = {}; fields.forEach(f => { m[k][f] = 0; }); }
    fields.forEach(f => { m[k][f] += Number(r[f]) || 0; });
  });
  return m;
}

function fbAdsFmtDate_(d) {
  if (!d) return '';
  const dt = new Date(d);
  return isNaN(dt) ? String(d).slice(0, 10) : dt.toLocaleDateString('vi-VN');
}

function fbAdsGetMonths_(rows) {
  const s = new Set();
  rows.forEach(r => {
    const d = new Date(r['date_start']);
    if (!isNaN(d))
      s.add(`${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`);
  });
  return [...s].sort();
}

// ── Cache layer riêng cho FB Ads ─────────────────────────────
function loadFbAdsData_(forceRefresh) {
  const cache = CacheService.getScriptCache();

  if (!forceRefresh) {
    try {
      const meta = cache.get(FB_ADS_CACHE_KEY + '_meta');
      if (meta) {
        const { chunks } = JSON.parse(meta);
        const keys = Array.from({ length: chunks }, (_, i) => FB_ADS_CACHE_KEY + '_' + i);
        const cached = cache.getAll(keys);
        if (Object.keys(cached).length === chunks) {
          Logger.log('[FB Ads Cache HIT]');
          return JSON.parse(keys.map(k => cached[k]).join(''));
        }
      }
    } catch (ex) {
      Logger.log('[FB Ads Cache read error] ' + ex.message);
    }
  }

  Logger.log('[FB Ads Cache MISS] Loading from Sheets...');
  const data = {
    adset:    fbAdsSheetToObjects_('adset'),
    time:     fbAdsSheetToObjects_('time'),
    demo:     fbAdsSheetToObjects_('demo'),
    location: fbAdsSheetToObjects_('location'),
    device:   fbAdsSheetToObjects_('device'),
  };

  try {
    const json = JSON.stringify(data);
    const totalChunks = Math.ceil(json.length / CACHE_CHUNK);
    const pairs = {
      [FB_ADS_CACHE_KEY + '_meta']: JSON.stringify({ chunks: totalChunks })
    };
    for (let i = 0; i < totalChunks; i++) {
      pairs[FB_ADS_CACHE_KEY + '_' + i] = json.substring(
        i * CACHE_CHUNK, (i + 1) * CACHE_CHUNK
      );
    }
    const pairKeys = Object.keys(pairs);
    for (let i = 0; i < pairKeys.length; i += 15) {
      const batch = {};
      pairKeys.slice(i, i + 15).forEach(k => { batch[k] = pairs[k]; });
      cache.putAll(batch, FB_ADS_CACHE_TTL);
    }
  } catch (ex) {
    Logger.log('[FB Ads Cache write error] ' + ex.message);
  }

  return data;
}

// ── MAIN API — gọi từ frontend ───────────────────────────────
function getFbAdsDashboard(params) {
  try {
    const { dateFrom = '', dateTo = '', forceRefresh = false } = params || {};

    const raw     = loadFbAdsData_(forceRefresh);
    const adset   = fbAdsFilterByDate_(raw.adset,    dateFrom, dateTo);
    const time    = fbAdsFilterByDate_(raw.time,     dateFrom, dateTo);
    const demo    = fbAdsFilterByDate_(raw.demo,     dateFrom, dateTo);
    const loc     = fbAdsFilterByDate_(raw.location, dateFrom, dateTo);
    const dev     = fbAdsFilterByDate_(raw.device,   dateFrom, dateTo);

    // ── KPIs ──────────────────────────────────────────────
    const tSpend = fbAdsSum_(adset, 'spend');
    const tImpr  = fbAdsSum_(adset, 'impressions');
    const tReach = fbAdsSum_(adset, 'reach');
    const tClk   = fbAdsSum_(adset, 'clicks');
    const tLinks = fbAdsSum_(adset, 'inline_link_clicks');
    const tLPV   = fbAdsSum_(adset, 'landing_page_view');
    const tMsgs  = fbAdsSum_(adset, 'messaging_conversation_started');
    const tLeads = fbAdsSum_(adset, 'lead');
    const tPurch = fbAdsSum_(adset, 'purchase');
    const tPVal  = fbAdsSum_(adset, 'purchase_conversion_value');

    const kpis = {
      totalSpend: tSpend, totalImpressions: tImpr,
      totalReach: tReach, totalClicks: tClk,
      totalLeads: tLeads, totalMessages: tMsgs,
      totalPurchases: tPurch, totalPurchaseVal: tPVal,
      ctr:   tImpr  > 0 ? tClk   / tImpr  * 100  : 0,
      cpm:   tImpr  > 0 ? tSpend / tImpr  * 1000 : 0,
      cpc:   tClk   > 0 ? tSpend / tClk          : 0,
      cpl:   tLeads > 0 ? tSpend / tLeads         : 0,
      cpmsg: tMsgs  > 0 ? tSpend / tMsgs          : 0,
    };

    // ── Meta ──────────────────────────────────────────────
    const dates = adset.map(r => r['date_start']).filter(Boolean).sort();
    const meta = {
      dateFrom:    fbAdsFmtDate_(dates[0]),
      dateTo:      fbAdsFmtDate_(dates[dates.length - 1]),
      lastUpdated: new Date().toLocaleString('vi-VN'),
      totalRows:   adset.length,
    };

    // ── Trend ─────────────────────────────────────────────
    const trendMap = {};
    adset.forEach(r => {
      const k = new Date(r['date_start']);
      if (isNaN(k)) return;
      const key = k.toISOString().slice(0, 10);
      if (!trendMap[key]) trendMap[key] = { spend: 0, impressions: 0, clicks: 0, leads: 0 };
      trendMap[key].spend       += Number(r['spend'])       || 0;
      trendMap[key].impressions += Number(r['impressions']) || 0;
      trendMap[key].clicks      += Number(r['clicks'])      || 0;
      trendMap[key].leads       += Number(r['lead'])        || 0;
    });
    const trend = Object.entries(trendMap)
      .sort(([a], [b]) => a < b ? -1 : 1)
      .map(([date, v]) => ({ date, ...v }));

    // ── Campaigns ─────────────────────────────────────────
    const campMap = fbAdsGroupBy_(adset, 'campaign_name',
      ['spend', 'impressions', 'clicks', 'reach', 'lead', 'messaging_conversation_started']);
    const campaigns = Object.entries(campMap)
      .map(([name, v]) => ({
        name, spend: v.spend, impressions: v.impressions,
        clicks: v.clicks, reach: v.reach,
        leads: v['lead'] || 0,
        messages: v['messaging_conversation_started'] || 0,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
      }))
      .sort((a, b) => b.spend - a.spend).slice(0, 10);

    // ── Demographics ──────────────────────────────────────
    const ageMap  = fbAdsGroupBy_(demo, 'age',
      ['spend', 'impressions', 'clicks', 'lead']);
    const ageData = ['18-24', '25-34', '35-44', '45-54', '55-64', '65+'].map(k => ({
      age: k,
      ...(ageMap[k] || { spend: 0, impressions: 0, clicks: 0, lead: 0 }),
      ctr: ageMap[k]?.impressions > 0
        ? ageMap[k].clicks / ageMap[k].impressions * 100 : 0,
    }));
    const genMap  = fbAdsGroupBy_(demo, 'gender',
      ['spend', 'impressions', 'clicks']);
    const genders = Object.entries(genMap)
      .map(([gender, v]) => ({
        gender, ...v,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
      }))
      .sort((a, b) => b.spend - a.spend);

    // ── Location ──────────────────────────────────────────
    const regMap  = fbAdsGroupBy_(loc, 'region',
      ['spend', 'impressions', 'clicks', 'lead']);
    const regions = Object.entries(regMap)
      .map(([region, v]) => ({
        region, ...v,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
      }))
      .sort((a, b) => b.spend - a.spend).slice(0, 10);

    // ── Devices & Platforms ───────────────────────────────
    const devMap    = fbAdsGroupBy_(dev, 'impression_device',
      ['spend', 'impressions', 'clicks']);
    const devices   = Object.entries(devMap)
      .map(([d, v]) => ({
        device: d, ...v,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
      }))
      .sort((a, b) => b.spend - a.spend);

    const platMap   = fbAdsGroupBy_(dev, 'publisher_platform',
      ['spend', 'impressions', 'clicks']);
    const platforms = Object.entries(platMap)
      .map(([p, v]) => ({
        platform: p, ...v,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
      }))
      .sort((a, b) => b.spend - a.spend);

    // ── Funnel ────────────────────────────────────────────
    const funnel = [
      { stage: 'Impressions',   value: tImpr,  pct: 100 },
      { stage: 'Reach',         value: tReach, pct: tImpr > 0 ? tReach / tImpr * 100 : 0 },
      { stage: 'Clicks',        value: tClk,   pct: tImpr > 0 ? tClk   / tImpr * 100 : 0 },
      { stage: 'Link Clicks',   value: tLinks, pct: tImpr > 0 ? tLinks / tImpr * 100 : 0 },
      { stage: 'Landing Views', value: tLPV,   pct: tImpr > 0 ? tLPV   / tImpr * 100 : 0 },
      { stage: 'Messages',      value: tMsgs,  pct: tImpr > 0 ? tMsgs  / tImpr * 100 : 0 },
      { stage: 'Leads',         value: tLeads, pct: tImpr > 0 ? tLeads / tImpr * 100 : 0 },
    ];

    // ── Efficiency per campaign ───────────────────────────
    const effMap = fbAdsGroupBy_(adset, 'campaign_name',
      ['spend', 'lead', 'purchase', 'lead_conversion_value',
       'purchase_conversion_value', 'messaging_conversation_started',
       'impressions', 'clicks']);
    const efficiency = Object.entries(effMap)
      .map(([name, v]) => {
        const convVal = v['lead_conversion_value'] + v['purchase_conversion_value'];
        const convQty = v['lead'] + v['purchase'] + v['messaging_conversation_started'];
        return {
          name, spend: v.spend,
          roas:  v.spend > 0 ? convVal / v.spend : 0,
          cpa:   convQty > 0 ? v.spend / convQty : 0,
          cpc:   v.clicks > 0 ? v.spend / v.clicks : 0,
          ctr:   v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
          leads: v.lead,
          messages: v.messaging_conversation_started,
          convQty, convVal,
        };
      })
      .filter(v => v.spend > 500000)
      .sort((a, b) => b.spend - a.spend).slice(0, 12);

    // ── Creative (adset level) ────────────────────────────
    const creativeMap = fbAdsGroupBy_(adset, 'adset_name',
      ['spend', 'impressions', 'clicks', 'lead',
       'messaging_conversation_started', 'landing_page_view', 'add_to_cart']);
    const creativeFreq = {};
    adset.forEach(r => {
      const k = r['adset_name'] || 'Unknown';
      if (!creativeFreq[k]) creativeFreq[k] = { fSum: 0, cnt: 0 };
      creativeFreq[k].fSum += Number(r['frequency']) || 0;
      creativeFreq[k].cnt  += 1;
    });
    const creative = Object.entries(creativeMap)
      .map(([name, v]) => {
        const freq = creativeFreq[name]
          ? creativeFreq[name].fSum / creativeFreq[name].cnt : 0;
        return {
          name, spend: v.spend, impressions: v.impressions,
          clicks: v.clicks, leads: v['lead'],
          messages: v['messaging_conversation_started'],
          freq,
          ctr:  v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
          cpl:  v['lead']     > 0 ? v.spend  / v['lead']            : 0,
          cpmsg:v['messaging_conversation_started'] > 0
                ? v.spend / v['messaging_conversation_started'] : 0,
        };
      })
      .filter(v => v.impressions > 1000)
      .sort((a, b) => b.spend - a.spend).slice(0, 15);

    // ── Frequency vs CTR ──────────────────────────────────
    const freqBins = [
      { label: '< 1.0',   min: 0,   max: 1.0 },
      { label: '1.0–1.5', min: 1.0, max: 1.5 },
      { label: '1.5–2.0', min: 1.5, max: 2.0 },
      { label: '2.0–2.5', min: 2.0, max: 2.5 },
      { label: '2.5–3.0', min: 2.5, max: 3.0 },
      { label: '> 3.0',   min: 3.0, max: 999 },
    ];
    const freqVsCtr = freqBins.map(bin => {
      const rows = adset.filter(r => {
        const freq = Number(r['frequency']) || 0;
        const impr = Number(r['impressions']) || 0;
        return freq > bin.min && freq <= bin.max && impr > 50;
      });
      const totClk   = rows.reduce((a, r) => a + (Number(r['clicks'])      || 0), 0);
      const totImpr  = rows.reduce((a, r) => a + (Number(r['impressions']) || 0), 0);
      const totSpend = rows.reduce((a, r) => a + (Number(r['spend'])       || 0), 0);
      return {
        label: bin.label,
        avgCtr: totImpr > 0 ? totClk / totImpr * 100 : 0,
        spend: totSpend, count: rows.length,
      };
    });

    // ── Heatmap: day-of-week × hour ───────────────────────
    const heatMatrix = {};
    time.forEach(r => {
      const d = new Date(r['date_start']);
      if (isNaN(d)) return;
      const raw = String(r['hourly_stats_aggregated_by_advertiser_time_zone'] || '');
      const hr  = parseInt(raw.slice(0, 2), 10);
      if (isNaN(hr)) return;
      const jsDay = d.getDay();
      const dow   = jsDay === 0 ? 6 : jsDay - 1;
      const key   = `${dow}_${hr}`;
      if (!heatMatrix[key]) heatMatrix[key] = { spend: 0, impressions: 0, clicks: 0 };
      heatMatrix[key].spend       += Number(r['spend'])       || 0;
      heatMatrix[key].impressions += Number(r['impressions']) || 0;
      heatMatrix[key].clicks      += Number(r['clicks'])      || 0;
    });
    const heatmap = [];
    for (let dow = 0; dow < 7; dow++) {
      for (let hr = 0; hr < 24; hr++) {
        const v = heatMatrix[`${dow}_${hr}`] || { spend: 0, impressions: 0, clicks: 0 };
        heatmap.push({
          dow, hour: hr, spend: v.spend,
          ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
          cpm: v.impressions > 0 ? v.spend  / v.impressions * 1000 : 0,
        });
      }
    }

    // ── Day of Week ───────────────────────────────────────
    const dowMap = {};
    adset.forEach(r => {
      const d = new Date(r['date_start']);
      if (isNaN(d)) return;
      const jsDay = d.getDay();
      const dow   = jsDay === 0 ? 6 : jsDay - 1;
      if (!dowMap[dow])
        dowMap[dow] = { spend: 0, impressions: 0, clicks: 0, leads: 0, days: new Set() };
      dowMap[dow].spend       += Number(r['spend'])       || 0;
      dowMap[dow].impressions += Number(r['impressions']) || 0;
      dowMap[dow].clicks      += Number(r['clicks'])      || 0;
      dowMap[dow].leads       += Number(r['lead'])        || 0;
      dowMap[dow].days.add(new Date(r['date_start']).toISOString().slice(0, 10));
    });
    const DOW_LABELS = ['Thứ 2', 'Thứ 3', 'Thứ 4', 'Thứ 5', 'Thứ 6', 'Thứ 7', 'CN'];
    const dayOfWeek = Array.from({ length: 7 }, (_, i) => {
      const v = dowMap[i] || { spend: 0, impressions: 0, clicks: 0, leads: 0, days: new Set() };
      const nDays = v.days ? v.days.size : 1;
      return {
        label: DOW_LABELS[i], spend: v.spend,
        impressions: v.impressions, clicks: v.clicks, leads: v.leads,
        avgSpend: nDays > 0 ? v.spend / nDays : 0,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
        cpm: v.impressions > 0 ? v.spend  / v.impressions * 1000 : 0,
      };
    });

    // ── Hour of Day ───────────────────────────────────────
    const hourMap = {};
    time.forEach(r => {
      const raw = String(r['hourly_stats_aggregated_by_advertiser_time_zone'] || '');
      const hr  = parseInt(raw.slice(0, 2), 10);
      if (isNaN(hr)) return;
      if (!hourMap[hr]) hourMap[hr] = { spend: 0, impressions: 0, clicks: 0, leads: 0 };
      hourMap[hr].spend       += Number(r['spend'])       || 0;
      hourMap[hr].impressions += Number(r['impressions']) || 0;
      hourMap[hr].clicks      += Number(r['clicks'])      || 0;
      hourMap[hr].leads       += Number(r['lead'])        || 0;
    });
    const hourOfDay = Array.from({ length: 24 }, (_, hr) => {
      const v = hourMap[hr] || { spend: 0, impressions: 0, clicks: 0, leads: 0 };
      return {
        hour: hr,
        label: `${String(hr).padStart(2, '0')}h`,
        spend: v.spend, impressions: v.impressions,
        clicks: v.clicks, leads: v.leads,
        ctr: v.impressions > 0 ? v.clicks / v.impressions * 100 : 0,
        cpm: v.impressions > 0 ? v.spend  / v.impressions * 1000 : 0,
      };
    });

    return {
      ok: true, meta, kpis,
      availableMonths: fbAdsGetMonths_(raw.adset),
      trend, campaigns, ageData, genders, regions, devices, platforms,
      funnel, efficiency, creative, freqVsCtr, heatmap, dayOfWeek, hourOfDay,
    };

  } catch (e) {
    Logger.log('getFbAdsDashboard ERROR: ' + e.message + '\n' + e.stack);
    return { ok: false, error: e.message };
  }
}

function clearFbAdsCache() {
  const cache = CacheService.getScriptCache();
  cache.remove(FB_ADS_CACHE_KEY + '_meta');
  for (let i = 0; i < 30; i++) cache.remove(FB_ADS_CACHE_KEY + '_' + i);
  Logger.log('[FB Ads Cache CLEARED]');
  return { success: true };
}

function testFbAdsDashboard() {
  const result = getFbAdsDashboard({ dateFrom: '', dateTo: '', forceRefresh: true });
  Logger.log('ok: ' + result.ok);
  if (!result.ok) { Logger.log('error: ' + result.error); return; }
  Logger.log('KPIs: ' + JSON.stringify(result.kpis));
  Logger.log('Campaigns: ' + result.campaigns.length);
  Logger.log('Trend days: ' + result.trend.length);
}

// ============================================================
// ARKO TIKTOK GMV MAX - DASHBOARD GENERATOR
// Google Apps Script - Kết nối Google Sheets
// Tên trường nhận dạng: ARKO_TIKTOK_DASHBOARD_v1
// ============================================================
// HƯỚNG DẪN SỬ DỤNG:
// 1. Mở Google Sheets của bạn (chứa dữ liệu TikTok export)
// 2. Vào Extensions > Apps Script
// 3. Dán toàn bộ code này vào
// 4. Thay SHEET_ID bên dưới bằng ID Sheet của bạn
// 5. Chạy hàm: createDashboard()
// ============================================================

// ===== CẤU HÌNH - THAY ID SHEET CỦA BẠN TẠI ĐÂY =====
const SHEET_ID = "1idMxznJRzqSyXWinkCcgvTuwkCfhiWHWGWt8zBxAVQg"; // <-- Thay ID Sheet của bạn

// ===== TÊN TRƯỜNG NHẬN DẠNG (Field Identifiers) =====
const FIELD_IDS = {
  // Sheet nguồn dữ liệu
  SOURCE_ALL_CAMPAIGNS:    "For all GMV Max Campaigns",
  SOURCE_PRODUCT_CAMP:     "Product type-Campaign lv",
  SOURCE_LIVE_CAMP:        "Live type-Camp lv",
  SOURCE_PRODUCT_ITEM:     "Product type-Product lv (Camp + Item Group ID)",
  SOURCE_LIVESTREAM:       "Live type-Livestream lv (Room I",

  // Tên sheet dashboard được tạo
  DASHBOARD_MAIN:          "📊 ARKO DASHBOARD",
  DASHBOARD_PRODUCT:       "📦 Product Performance",
  DASHBOARD_LIVE:          "🎥 Live Performance",
  DASHBOARD_TREND:         "📈 Monthly Trend",

  // Tên cột nhận dạng
  COL_DATE:                "Stat Time Day",
  COL_COST:                "cost",
  COL_ORDERS:              "orders",
  COL_REVENUE:             "gross_revenue",
  COL_ROI:                 "roi",
  COL_CPO:                 "cost_per_order",
  COL_CAMPAIGN_NAME:       "campaign_name",
  COL_LIVE_VIEWS:          "live_views",
  COL_LIVE_FOLLOWS:        "live_follows",
  COL_DAY_OF_WEEK:         "Thứ trong tuần",
};

// ===== MÀU SẮC THƯƠNG HIỆU ARKO =====
const COLORS = {
  TIKTOK_BLACK:    "#010101",
  TIKTOK_RED:      "#FE2C55",
  TIKTOK_CYAN:     "#25F4EE",
  ACCENT_GOLD:     "#FF9500",
  ACCENT_GREEN:    "#00C853",
  ACCENT_PURPLE:   "#7C4DFF",
  BG_DARK:         "#1A1A2E",
  BG_CARD:         "#16213E",
  BG_HEADER:       "#0F3460",
  TEXT_WHITE:      "#FFFFFF",
  TEXT_LIGHT:      "#E0E0E0",
  TEXT_MUTED:      "#9E9E9E",
  BORDER_LIGHT:    "#2D2D44",
  ROI_GOOD:        "#00C853",
  ROI_MID:         "#FF9500",
  ROI_BAD:         "#FE2C55",
  GRADIENT_1:      "#FE2C55",
  GRADIENT_2:      "#25F4EE",
};

// ===== HÀM CHÍNH - CHẠY HÀM NÀY =====
function createDashboard() {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    Logger.log("✅ Kết nối thành công: " + ss.getName());

    // Lấy dữ liệu từ các sheet nguồn
    const data = extractAllData(ss);
    Logger.log("✅ Đã lấy dữ liệu xong");

    // Xóa và tạo lại các sheet dashboard
    cleanupDashboardSheets(ss);

    // Tạo các sheet dashboard
    createMainDashboard(ss, data);
    createProductDashboard(ss, data);
    createLiveDashboard(ss, data);
    createTrendDashboard(ss, data);

    // Di chuyển dashboard về đầu
    moveDashboardToFront(ss);

    SpreadsheetApp.getUi().alert(
      "✅ Dashboard đã được tạo thành công!\n\n" +
      "Các tab mới:\n" +
      "• 📊 ARKO DASHBOARD - Tổng quan\n" +
      "• 📦 Product Performance - Sản phẩm\n" +
      "• 🎥 Live Performance - Livestream\n" +
      "• 📈 Monthly Trend - Xu hướng"
    );

  } catch (e) {
    Logger.log("❌ Lỗi: " + e.message);
    SpreadsheetApp.getUi().alert("❌ Lỗi: " + e.message + "\n\nVui lòng kiểm tra SHEET_ID và tên các sheet nguồn.");
  }
}

// ===== TRÍCH XUẤT DỮ LIỆU =====
function extractAllData(ss) {
  const data = {};

  // 1. Sheet tổng hợp tất cả campaigns
  try {
    const shAll = ss.getSheetByName(FIELD_IDS.SOURCE_ALL_CAMPAIGNS);
    if (shAll) {
      data.allCampaigns = sheetToObjects(shAll);
      Logger.log("  [OK] All Campaigns: " + data.allCampaigns.length + " rows");
    }
  } catch(e) { Logger.log("  [SKIP] All Campaigns: " + e.message); }

  // 2. Product Campaign Level
  try {
    const shProd = ss.getSheetByName(FIELD_IDS.SOURCE_PRODUCT_CAMP);
    if (shProd) {
      data.productCampaign = sheetToObjects(shProd);
      Logger.log("  [OK] Product Campaign: " + data.productCampaign.length + " rows");
    }
  } catch(e) { Logger.log("  [SKIP] Product Campaign: " + e.message); }

  // 3. Live Campaign Level
  try {
    const shLive = ss.getSheetByName(FIELD_IDS.SOURCE_LIVE_CAMP);
    if (shLive) {
      data.liveCampaign = sheetToObjects(shLive);
      Logger.log("  [OK] Live Campaign: " + data.liveCampaign.length + " rows");
    }
  } catch(e) { Logger.log("  [SKIP] Live Campaign: " + e.message); }

  // Tính toán KPIs tổng hợp
  data.kpis = calculateKPIs(data);
  data.monthlyTrend = calculateMonthlyTrend(data.allCampaigns || []);
  data.campaignPerf = calculateCampaignPerf(data.productCampaign || []);
  data.liveByDay = calculateLiveByDay(data.liveCampaign || []);
  data.liveKpis = calculateLiveKPIs(data.liveCampaign || []);

  return data;
}

// ===== CONVERT SHEET TO OBJECTS =====
function sheetToObjects(sheet) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(h => String(h).trim());
  const rows = [];
  for (let i = 1; i < values.length; i++) {
    const obj = {};
    headers.forEach((h, idx) => {
      obj[h] = values[i][idx];
    });
    rows.push(obj);
  }
  return rows;
}

// ===== TÍNH TOÁN KPIs =====
function calculateKPIs(data) {
  const rows = data.allCampaigns || [];
  let totalCost = 0, totalOrders = 0, totalRevenue = 0, totalNetCost = 0;
  let validRoiCount = 0, totalRoi = 0;

  rows.forEach(r => {
    const cost = parseFloat(r[FIELD_IDS.COL_COST]) || 0;
    const orders = parseFloat(r[FIELD_IDS.COL_ORDERS]) || 0;
    const revenue = parseFloat(r[FIELD_IDS.COL_REVENUE]) || 0;
    const roi = parseFloat(r[FIELD_IDS.COL_ROI]) || 0;
    const netCost = parseFloat(r["net_cost"]) || 0;

    totalCost += cost;
    totalOrders += orders;
    totalRevenue += revenue;
    totalNetCost += netCost;
    if (roi > 0) { totalRoi += roi; validRoiCount++; }
  });

  const avgRoi = validRoiCount > 0 ? totalRoi / validRoiCount : 0;
  const avgCpo = totalOrders > 0 ? totalCost / totalOrders : 0;
  const overallRoi = totalCost > 0 ? totalRevenue / totalCost : 0;

  // Live KPIs
  const liveRows = data.liveCampaign || [];
  let liveCost = 0, liveOrders = 0, liveRevenue = 0, liveViews = 0, liveFollows = 0;
  liveRows.forEach(r => {
    liveCost += parseFloat(r[FIELD_IDS.COL_COST]) || 0;
    liveOrders += parseFloat(r[FIELD_IDS.COL_ORDERS]) || 0;
    liveRevenue += parseFloat(r[FIELD_IDS.COL_REVENUE]) || 0;
    liveViews += parseFloat(r[FIELD_IDS.COL_LIVE_VIEWS]) || 0;
    liveFollows += parseFloat(r[FIELD_IDS.COL_LIVE_FOLLOWS]) || 0;
  });

  return {
    totalCost, totalOrders, totalRevenue, avgRoi, avgCpo, overallRoi,
    liveCost, liveOrders, liveRevenue, liveViews, liveFollows,
    productCost: totalCost - liveCost,
    productOrders: totalOrders - liveOrders,
    productRevenue: totalRevenue - liveRevenue,
    livePct: totalCost > 0 ? (liveCost / totalCost * 100) : 0,
    productPct: totalCost > 0 ? ((totalCost - liveCost) / totalCost * 100) : 0,
  };
}

// ===== TÍNH MONTHLY TREND =====
function calculateMonthlyTrend(rows) {
  const monthly = {};
  rows.forEach(r => {
    const d = r[FIELD_IDS.COL_DATE];
    if (!d) return;
    const dt = new Date(d);
    const key = dt.getFullYear() + "-" + String(dt.getMonth() + 1).padStart(2, "0");
    if (!monthly[key]) monthly[key] = { cost: 0, orders: 0, revenue: 0, roi_sum: 0, roi_count: 0 };
    monthly[key].cost += parseFloat(r[FIELD_IDS.COL_COST]) || 0;
    monthly[key].orders += parseFloat(r[FIELD_IDS.COL_ORDERS]) || 0;
    monthly[key].revenue += parseFloat(r[FIELD_IDS.COL_REVENUE]) || 0;
    const roi = parseFloat(r[FIELD_IDS.COL_ROI]) || 0;
    if (roi > 0) { monthly[key].roi_sum += roi; monthly[key].roi_count++; }
  });
  return Object.keys(monthly).sort().map(k => ({
    month: k,
    cost: monthly[k].cost,
    orders: monthly[k].orders,
    revenue: monthly[k].revenue,
    roi: monthly[k].roi_count > 0 ? monthly[k].roi_sum / monthly[k].roi_count : 0,
  }));
}

// ===== TÍNH CAMPAIGN PERFORMANCE =====
function calculateCampaignPerf(rows) {
  const camps = {};
  rows.forEach(r => {
    const name = String(r[FIELD_IDS.COL_CAMPAIGN_NAME] || "Unknown").trim();
    if (!name || name === "Unknown") return;
    if (!camps[name]) camps[name] = { cost: 0, orders: 0, revenue: 0, status: r["operation_status"] || "" };
    camps[name].cost += parseFloat(r[FIELD_IDS.COL_COST]) || 0;
    camps[name].orders += parseFloat(r[FIELD_IDS.COL_ORDERS]) || 0;
    camps[name].revenue += parseFloat(r[FIELD_IDS.COL_REVENUE]) || 0;
  });
  return Object.entries(camps).map(([name, v]) => ({
    name,
    cost: v.cost,
    orders: v.orders,
    revenue: v.revenue,
    roi: v.cost > 0 ? v.revenue / v.cost : 0,
    cpo: v.orders > 0 ? v.cost / v.orders : 0,
    status: v.status,
  })).sort((a, b) => b.revenue - a.revenue);
}

// ===== TÍNH LIVE BY DAY =====
function calculateLiveByDay(rows) {
  const byDay = {};
  const dayOrder = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"];
  rows.forEach(r => {
    const day = String(r[FIELD_IDS.COL_DAY_OF_WEEK] || "").trim();
    if (!day) return;
    if (!byDay[day]) byDay[day] = { cost: 0, orders: 0, revenue: 0, views: 0, follows: 0 };
    byDay[day].cost += parseFloat(r[FIELD_IDS.COL_COST]) || 0;
    byDay[day].orders += parseFloat(r[FIELD_IDS.COL_ORDERS]) || 0;
    byDay[day].revenue += parseFloat(r[FIELD_IDS.COL_REVENUE]) || 0;
    byDay[day].views += parseFloat(r[FIELD_IDS.COL_LIVE_VIEWS]) || 0;
    byDay[day].follows += parseFloat(r[FIELD_IDS.COL_LIVE_FOLLOWS]) || 0;
  });
  return dayOrder.filter(d => byDay[d]).map(d => ({
    day: d,
    dayVN: {"Monday":"Thứ 2","Tuesday":"Thứ 3","Wednesday":"Thứ 4","Thursday":"Thứ 5","Friday":"Thứ 6","Saturday":"Thứ 7","Sunday":"CN"}[d] || d,
    ...byDay[d],
    roi: byDay[d].cost > 0 ? byDay[d].revenue / byDay[d].cost : 0,
  }));
}

// ===== TÍNH LIVE KPIs =====
function calculateLiveKPIs(rows) {
  let cost = 0, orders = 0, revenue = 0, views = 0, follows = 0;
  rows.forEach(r => {
    cost += parseFloat(r[FIELD_IDS.COL_COST]) || 0;
    orders += parseFloat(r[FIELD_IDS.COL_ORDERS]) || 0;
    revenue += parseFloat(r[FIELD_IDS.COL_REVENUE]) || 0;
    views += parseFloat(r[FIELD_IDS.COL_LIVE_VIEWS]) || 0;
    follows += parseFloat(r[FIELD_IDS.COL_LIVE_FOLLOWS]) || 0;
  });
  return { cost, orders, revenue, views, follows,
    roi: cost > 0 ? revenue / cost : 0,
    cpo: orders > 0 ? cost / orders : 0,
    cpv: views > 0 ? cost / views : 0,
  };
}

// ===== DỌN DẸP DASHBOARD CŨ =====
function cleanupDashboardSheets(ss) {
  const dashNames = [
    FIELD_IDS.DASHBOARD_MAIN, FIELD_IDS.DASHBOARD_PRODUCT,
    FIELD_IDS.DASHBOARD_LIVE, FIELD_IDS.DASHBOARD_TREND
  ];
  dashNames.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) ss.deleteSheet(sh);
  });
}

// ===== TẠO DASHBOARD CHÍNH =====
function createMainDashboard(ss, data) {
  const sh = ss.insertSheet(FIELD_IDS.DASHBOARD_MAIN, 0);
  sh.setTabColor(COLORS.TIKTOK_RED);

  // Ẩn gridlines
  sh.setHiddenGridlines(true);

  // Thiết lập độ rộng cột
  const colWidths = [15, 130, 130, 130, 130, 130, 130, 130, 130, 15];
  colWidths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  let row = 1;

  // ===== HEADER BANNER =====
  row = createBanner(sh, row, data);

  // ===== KPI CARDS ROW 1 =====
  row = createKPISection(sh, row, data.kpis);

  // ===== PHÂN BỔ CHI PHÍ =====
  row = createCostBreakdown(sh, row, data.kpis);

  // ===== MONTHLY TREND TABLE =====
  row = createMonthlyTrendTable(sh, row, data.monthlyTrend);

  // ===== FOOTER =====
  createFooter(sh, row);

  // Freeze header rows
  sh.setFrozenRows(2);
  sh.setFrozenColumns(1);
}

// ===== BANNER HEADER =====
function createBanner(sh, row, data) {
  const lastDate = getLastDate(data.allCampaigns || []);

  // Row 1: Main title
  mergeAndStyle(sh, row, 2, row, 9, {
    value: "🎯 ARKO TIKTOK GMV MAX — PERFORMANCE DASHBOARD",
    bg: COLORS.TIKTOK_BLACK,
    fg: COLORS.TIKTOK_RED,
    bold: true, fontSize: 18, align: "center", vAlign: "middle",
    height: 50
  });
  row++;

  // Row 2: Subtitle bar
  mergeAndStyle(sh, row, 2, row, 5, {
    value: "Arkopharma Việt Nam  |  TikTok Ads - GMV Max",
    bg: COLORS.BG_HEADER, fg: COLORS.TEXT_LIGHT,
    bold: false, fontSize: 11, align: "left", vAlign: "middle",
    height: 28, padding: true
  });
  mergeAndStyle(sh, row, 6, row, 9, {
    value: "📅 Cập nhật: " + lastDate + "   |   Field ID: ARKO_TIKTOK_DASHBOARD_v1",
    bg: COLORS.BG_HEADER, fg: COLORS.TEXT_MUTED,
    bold: false, fontSize: 10, align: "right", vAlign: "middle",
    height: 28
  });
  row++;

  // Spacer
  setRowHeight(sh, row, 12);
  row++;

  return row;
}

// ===== KPI CARDS =====
function createKPISection(sh, row, kpis) {
  // Section title
  mergeAndStyle(sh, row, 2, row, 9, {
    value: "▌ TỔNG QUAN HIỆU SUẤT — ALL CAMPAIGNS",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  // KPI Cards - Row 1: Revenue, Cost, Orders, ROI
  const kpiRow1 = [
    { label: "TỔNG DOANH THU (GMV)", value: formatVND(kpis.totalRevenue), sub: "Gross Revenue", icon: "💰", color: COLORS.ACCENT_GOLD },
    { label: "TỔNG CHI PHÍ ADS", value: formatVND(kpis.totalCost), sub: "Total Ad Spend", icon: "💸", color: COLORS.TIKTOK_RED },
    { label: "TỔNG ĐƠN HÀNG", value: formatNum(kpis.totalOrders), sub: "Total Orders", icon: "📦", color: COLORS.ACCENT_GREEN },
    { label: "ROI TỔNG THỂ", value: kpis.overallRoi.toFixed(2) + "x", sub: "Overall ROAS", icon: "📈", color: COLORS.TIKTOK_CYAN },
  ];

  const cols = [2, 4, 6, 8]; // Each card spans 2 columns
  const cardHeight1 = 72;
  const cardHeight2 = 28;
  const cardHeight3 = 24;

  setRowHeight(sh, row, cardHeight1);
  kpiRow1.forEach((kpi, i) => {
    const col = cols[i];
    const cell = sh.getRange(row, col, 1, 2);
    cell.merge();
    cell.setValue(kpi.icon + "  " + kpi.value);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(kpi.color);
    cell.setFontWeight("bold");
    cell.setFontSize(22);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, cardHeight2);
  kpiRow1.forEach((kpi, i) => {
    const col = cols[i];
    const cell = sh.getRange(row, col, 1, 2);
    cell.merge();
    cell.setValue(kpi.label);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(10);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, cardHeight3);
  kpiRow1.forEach((kpi, i) => {
    const col = cols[i];
    const cell = sh.getRange(row, col, 1, 2);
    cell.merge();
    cell.setValue(kpi.sub);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(COLORS.TEXT_MUTED);
    cell.setFontWeight("normal");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  // Spacer
  setRowHeight(sh, row, 10);
  row++;

  // KPI Cards - Row 2: CPO, Live%, Product%, Avg ROI
  const kpiRow2 = [
    { label: "GIÁ MỖI ĐƠN HÀNG (CPO)", value: formatVND(kpis.avgCpo), sub: "Avg Cost Per Order", icon: "🎯", color: COLORS.ACCENT_PURPLE },
    { label: "TỶ TRỌNG LIVE ADS", value: kpis.livePct.toFixed(1) + "%", sub: "Live Campaign Share", icon: "🎥", color: COLORS.TIKTOK_CYAN },
    { label: "TỶ TRỌNG PRODUCT ADS", value: kpis.productPct.toFixed(1) + "%", sub: "Product Campaign Share", icon: "📦", color: COLORS.ACCENT_GOLD },
    { label: "ROI TRUNG BÌNH", value: kpis.avgRoi.toFixed(2) + "x", sub: "Avg Daily ROAS", icon: "⚡", color: COLORS.ACCENT_GREEN },
  ];

  setRowHeight(sh, row, cardHeight1);
  kpiRow2.forEach((kpi, i) => {
    const col = cols[i];
    const cell = sh.getRange(row, col, 1, 2);
    cell.merge();
    cell.setValue(kpi.icon + "  " + kpi.value);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(kpi.color);
    cell.setFontWeight("bold");
    cell.setFontSize(22);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, cardHeight2);
  kpiRow2.forEach((kpi, i) => {
    const col = cols[i];
    const cell = sh.getRange(row, col, 1, 2);
    cell.merge();
    cell.setValue(kpi.label);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(10);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, cardHeight3);
  kpiRow2.forEach((kpi, i) => {
    const col = cols[i];
    const cell = sh.getRange(row, col, 1, 2);
    cell.merge();
    cell.setValue(kpi.sub);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(COLORS.TEXT_MUTED);
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, 14);
  row++;

  return row;
}

// ===== COST BREAKDOWN =====
function createCostBreakdown(sh, row, kpis) {
  mergeAndStyle(sh, row, 2, row, 9, {
    value: "▌ PHÂN BỔ CHI PHÍ & DOANH THU — LIVE vs PRODUCT",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  // Headers
  const headers = ["LOẠI CAMPAIGN", "CHI PHÍ ADS", "% CHI PHÍ", "ĐƠN HÀNG", "DOANH THU (GMV)", "ROI THỰC TẾ"];
  const hCols = [2, 3, 4, 5, 6, 8];
  const hColSpans = [1, 1, 1, 1, 2, 1];
  setRowHeight(sh, row, 26);
  headers.forEach((h, i) => {
    const cell = sh.getRange(row, hCols[i], 1, hColSpans[i]);
    if (hColSpans[i] > 1) cell.merge();
    cell.setValue(h);
    cell.setBackground(COLORS.BG_HEADER);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  // Data rows
  const liveRoi = kpis.liveCost > 0 ? kpis.liveRevenue / kpis.liveCost : 0;
  const prodRoi = kpis.productCost > 0 ? kpis.productRevenue / kpis.productCost : 0;

  const breakdownRows = [
    { name: "🎥  LIVE GMV Max", cost: kpis.liveCost, pct: kpis.livePct, orders: kpis.liveOrders, rev: kpis.liveRevenue, roi: liveRoi, color: COLORS.TIKTOK_CYAN },
    { name: "📦  PRODUCT GMV Max", cost: kpis.productCost, pct: kpis.productPct, orders: kpis.productOrders, rev: kpis.productRevenue, roi: prodRoi, color: COLORS.ACCENT_GOLD },
    { name: "🎯  TỔNG CỘNG", cost: kpis.totalCost, pct: 100, orders: kpis.totalOrders, rev: kpis.totalRevenue, roi: kpis.overallRoi, color: COLORS.TIKTOK_RED, isBold: true },
  ];

  breakdownRows.forEach((r2, ri) => {
    setRowHeight(sh, row, 30);
    const bg = ri === 2 ? COLORS.BG_HEADER : (ri % 2 === 0 ? COLORS.BG_CARD : "#0D1B2A");
    const rowData = [r2.name, formatVND(r2.cost), r2.pct.toFixed(1) + "%", formatNum(r2.orders), formatVND(r2.rev), r2.roi.toFixed(2) + "x"];

    rowData.forEach((val, i) => {
      const cell = sh.getRange(row, hCols[i], 1, hColSpans[i]);
      if (hColSpans[i] > 1) cell.merge();
      cell.setValue(val);
      cell.setBackground(bg);
      cell.setFontColor(i === 0 ? r2.color : COLORS.TEXT_WHITE);
      cell.setFontWeight(r2.isBold ? "bold" : "normal");
      cell.setFontSize(10);
      cell.setHorizontalAlignment(i === 0 ? "left" : "center");
      cell.setVerticalAlignment("middle");
      setBorder(cell, COLORS.BORDER_LIGHT);
    });
    row++;
  });

  setRowHeight(sh, row, 14);
  row++;
  return row;
}

// ===== MONTHLY TREND TABLE =====
function createMonthlyTrendTable(sh, row, monthlyData) {
  mergeAndStyle(sh, row, 2, row, 9, {
    value: "▌ XU HƯỚNG THEO THÁNG — COST / REVENUE / ROI",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  const mnHeaders = ["THÁNG", "CHI PHÍ ADS", "SỐ ĐƠN", "DOANH THU GMV", "ROI", "TĂNG TRƯỞNG"];
  const mnCols = [2, 3, 4, 5, 7, 8];
  const mnSpans = [1, 1, 1, 2, 1, 1];

  setRowHeight(sh, row, 26);
  mnHeaders.forEach((h, i) => {
    const cell = sh.getRange(row, mnCols[i], 1, mnSpans[i]);
    if (mnSpans[i] > 1) cell.merge();
    cell.setValue(h);
    cell.setBackground(COLORS.BG_HEADER);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  const monthNames = {
    "2025-08": "Tháng 8/2025", "2025-09": "Tháng 9/2025",
    "2025-10": "Tháng 10/2025", "2025-11": "Tháng 11/2025",
    "2025-12": "Tháng 12/2025", "2026-01": "Tháng 1/2026",
    "2026-02": "Tháng 2/2026", "2026-03": "Tháng 3/2026*"
  };

  monthlyData.forEach((m, idx) => {
    setRowHeight(sh, row, 28);
    const bg = idx % 2 === 0 ? COLORS.BG_CARD : "#0D1B2A";
    const prevRev = idx > 0 ? monthlyData[idx - 1].revenue : 0;
    const growth = prevRev > 0 ? ((m.revenue - prevRev) / prevRev * 100) : 0;
    const growthStr = idx === 0 ? "—" : (growth >= 0 ? "▲ " : "▼ ") + Math.abs(growth).toFixed(1) + "%";
    const growthColor = growth >= 0 ? COLORS.ACCENT_GREEN : COLORS.TIKTOK_RED;

    const roiColor = m.roi >= 5 ? COLORS.ACCENT_GREEN : (m.roi >= 3 ? COLORS.ACCENT_GOLD : COLORS.TIKTOK_RED);

    const rowVals = [
      { v: monthNames[m.month] || m.month, c: COLORS.TEXT_WHITE, bold: false },
      { v: formatVND(m.cost), c: COLORS.TEXT_LIGHT, bold: false },
      { v: formatNum(m.orders), c: COLORS.TEXT_LIGHT, bold: false },
      { v: formatVND(m.revenue), c: COLORS.ACCENT_GOLD, bold: true },
      { v: m.roi.toFixed(2) + "x", c: roiColor, bold: true },
      { v: growthStr, c: idx === 0 ? COLORS.TEXT_MUTED : growthColor, bold: false },
    ];

    rowVals.forEach((rv, i) => {
      const cell = sh.getRange(row, mnCols[i], 1, mnSpans[i]);
      if (mnSpans[i] > 1) cell.merge();
      cell.setValue(rv.v);
      cell.setBackground(bg);
      cell.setFontColor(rv.c);
      cell.setFontWeight(rv.bold ? "bold" : "normal");
      cell.setFontSize(10);
      cell.setHorizontalAlignment(i === 0 ? "left" : "center");
      cell.setVerticalAlignment("middle");
      setBorder(cell, COLORS.BORDER_LIGHT);
    });
    row++;
  });

  // Note row
  setRowHeight(sh, row, 22);
  mergeAndStyle(sh, row, 2, row, 9, {
    value: "* Tháng 3/2026: Dữ liệu chưa đầy đủ (đến ngày 16/03/2026)",
    bg: COLORS.BG_DARK, fg: COLORS.TEXT_MUTED,
    bold: false, fontSize: 9, align: "left", vAlign: "middle", height: 22
  });
  row++;

  setRowHeight(sh, row, 14);
  row++;
  return row;
}

// ===== FOOTER =====
function createFooter(sh, row) {
  setRowHeight(sh, row, 30);
  mergeAndStyle(sh, row, 2, row, 9, {
    value: "ARKO_TIKTOK_DASHBOARD_v1  |  Arkopharma Việt Nam  |  Tự động tạo bởi Google Apps Script  |  Nguồn: TikTok Ads Manager - GMV Max",
    bg: COLORS.TIKTOK_BLACK, fg: COLORS.TEXT_MUTED,
    bold: false, fontSize: 8, align: "center", vAlign: "middle", height: 30
  });
}

// ===== TẠO PRODUCT DASHBOARD =====
function createProductDashboard(ss, data) {
  const sh = ss.insertSheet(FIELD_IDS.DASHBOARD_PRODUCT);
  sh.setTabColor(COLORS.ACCENT_GOLD);
  sh.setHiddenGridlines(true);

  const colWidths = [15, 220, 120, 80, 120, 90, 80, 80, 15];
  colWidths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  let row = 1;

  // Banner
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "📦 PRODUCT CAMPAIGN — HIỆU SUẤT THEO CHIẾN DỊCH SẢN PHẨM",
    bg: COLORS.TIKTOK_BLACK, fg: COLORS.ACCENT_GOLD,
    bold: true, fontSize: 16, align: "center", vAlign: "middle", height: 44
  });
  row++;

  mergeAndStyle(sh, row, 2, row, 8, {
    value: "Arkopharma Việt Nam  |  GMV Max - Product Campaigns  |  Field: ARKO_TIKTOK_DASHBOARD_v1",
    bg: COLORS.BG_HEADER, fg: COLORS.TEXT_MUTED,
    bold: false, fontSize: 9, align: "center", vAlign: "middle", height: 24
  });
  row++;

  setRowHeight(sh, row, 12); row++;

  // Headers
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "▌ BẢNG XẾP HẠNG HIỆU SUẤT CHIẾN DỊCH SẢN PHẨM",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  const headers = ["TÊN CAMPAIGN", "CHI PHÍ ADS", "ĐƠN HÀNG", "DOANH THU", "ROI", "CPO", "STATUS"];
  const cols2 = [2, 3, 4, 5, 6, 7, 8];
  setRowHeight(sh, row, 28);
  headers.forEach((h, i) => {
    const cell = sh.getRange(row, cols2[i]);
    cell.setValue(h);
    cell.setBackground(COLORS.BG_HEADER);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  // Campaign rows
  data.campaignPerf.forEach((camp, idx) => {
    setRowHeight(sh, row, 30);
    const bg = idx % 2 === 0 ? COLORS.BG_CARD : "#0D1B2A";
    const roiColor = camp.roi >= 5 ? COLORS.ACCENT_GREEN : (camp.roi >= 3 ? COLORS.ACCENT_GOLD : COLORS.TIKTOK_RED);
    const statusColor = camp.status === "ENABLE" ? COLORS.ACCENT_GREEN : COLORS.TEXT_MUTED;

    const vals = [
      { v: camp.name, c: COLORS.TEXT_WHITE, align: "left", bold: true },
      { v: formatVND(camp.cost), c: COLORS.TEXT_LIGHT, align: "center" },
      { v: formatNum(camp.orders), c: COLORS.TEXT_LIGHT, align: "center" },
      { v: formatVND(camp.revenue), c: COLORS.ACCENT_GOLD, align: "center", bold: true },
      { v: camp.roi.toFixed(2) + "x", c: roiColor, align: "center", bold: true },
      { v: camp.cpo > 0 ? formatVND(camp.cpo) : "—", c: COLORS.TEXT_LIGHT, align: "center" },
      { v: camp.status || "—", c: statusColor, align: "center" },
    ];

    vals.forEach((val, i) => {
      const cell = sh.getRange(row, cols2[i]);
      cell.setValue(val.v);
      cell.setBackground(bg);
      cell.setFontColor(val.c);
      cell.setFontWeight(val.bold ? "bold" : "normal");
      cell.setFontSize(10);
      cell.setHorizontalAlignment(val.align || "center");
      cell.setVerticalAlignment("middle");
      setBorder(cell, COLORS.BORDER_LIGHT);
    });
    row++;
  });

  // Summary row
  setRowHeight(sh, row, 32);
  const totalCost = data.campaignPerf.reduce((s, c) => s + c.cost, 0);
  const totalOrders = data.campaignPerf.reduce((s, c) => s + c.orders, 0);
  const totalRev = data.campaignPerf.reduce((s, c) => s + c.revenue, 0);
  const totalRoi = totalCost > 0 ? totalRev / totalCost : 0;

  [
    { v: "🎯  TỔNG CỘNG", c: COLORS.TIKTOK_RED, align: "left" },
    { v: formatVND(totalCost), c: COLORS.TIKTOK_RED, align: "center" },
    { v: formatNum(totalOrders), c: COLORS.TIKTOK_RED, align: "center" },
    { v: formatVND(totalRev), c: COLORS.TIKTOK_RED, align: "center" },
    { v: totalRoi.toFixed(2) + "x", c: COLORS.TIKTOK_RED, align: "center" },
    { v: "—", c: COLORS.TEXT_MUTED, align: "center" },
    { v: "—", c: COLORS.TEXT_MUTED, align: "center" },
  ].forEach((val, i) => {
    const cell = sh.getRange(row, cols2[i]);
    cell.setValue(val.v);
    cell.setBackground(COLORS.BG_HEADER);
    cell.setFontColor(val.c);
    cell.setFontWeight("bold");
    cell.setFontSize(11);
    cell.setHorizontalAlignment(val.align);
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;
}

// ===== TẠO LIVE DASHBOARD =====
function createLiveDashboard(ss, data) {
  const sh = ss.insertSheet(FIELD_IDS.DASHBOARD_LIVE);
  sh.setTabColor(COLORS.TIKTOK_CYAN);
  sh.setHiddenGridlines(true);

  const colWidths = [15, 100, 120, 100, 120, 100, 100, 100, 15];
  colWidths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  let row = 1;

  // Banner
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "🎥 LIVE CAMPAIGN — HIỆU SUẤT LIVESTREAM GMV MAX",
    bg: COLORS.TIKTOK_BLACK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 16, align: "center", vAlign: "middle", height: 44
  });
  row++;

  mergeAndStyle(sh, row, 2, row, 8, {
    value: "LIVE GMV Max - Arkopharma Việt Nam  |  Field: ARKO_TIKTOK_DASHBOARD_v1",
    bg: COLORS.BG_HEADER, fg: COLORS.TEXT_MUTED,
    bold: false, fontSize: 9, align: "center", vAlign: "middle", height: 24
  });
  row++;

  setRowHeight(sh, row, 12); row++;

  // Live KPI Cards
  const lk = data.liveKpis;
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "▌ KPIs LIVESTREAM TỔNG HỢP",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  const liveCards = [
    { label: "CHI PHÍ LIVE", value: formatVND(lk.cost), icon: "💸", color: COLORS.TIKTOK_RED },
    { label: "DOANH THU", value: formatVND(lk.revenue), icon: "💰", color: COLORS.ACCENT_GOLD },
    { label: "ĐƠN HÀNG", value: formatNum(lk.orders), icon: "📦", color: COLORS.ACCENT_GREEN },
    { label: "ROI LIVE", value: lk.roi.toFixed(2) + "x", icon: "📈", color: COLORS.TIKTOK_CYAN },
    { label: "LƯỢT XEM", value: formatNum(lk.views), icon: "👁", color: COLORS.ACCENT_PURPLE },
    { label: "FOLLOWERS MỚI", value: formatNum(lk.follows), icon: "❤", color: COLORS.TIKTOK_RED },
    { label: "CPO LIVE", value: formatVND(lk.cpo), icon: "🎯", color: COLORS.ACCENT_GOLD },
  ];

  const lCols = [2, 3, 4, 5, 6, 7, 8];
  setRowHeight(sh, row, 60);
  liveCards.forEach((c, i) => {
    const cell = sh.getRange(row, lCols[i]);
    cell.setValue(c.icon + "\n" + c.value);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(c.color);
    cell.setFontWeight("bold");
    cell.setFontSize(15);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    cell.setWrap(true);
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, 26);
  liveCards.forEach((c, i) => {
    const cell = sh.getRange(row, lCols[i]);
    cell.setValue(c.label);
    cell.setBackground(COLORS.BG_CARD);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  setRowHeight(sh, row, 12); row++;

  // By Day of Week table
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "▌ HIỆU SUẤT LIVESTREAM THEO NGÀY TRONG TUẦN",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  const dayHeaders = ["NGÀY", "CHI PHÍ ADS", "ĐƠN HÀNG", "DOANH THU", "ROI", "LƯỢT XEM", "FOLLOWERS"];
  setRowHeight(sh, row, 28);
  dayHeaders.forEach((h, i) => {
    const cell = sh.getRange(row, lCols[i]);
    cell.setValue(h);
    cell.setBackground(COLORS.BG_HEADER);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  // Find best day
  const bestDay = data.liveByDay.reduce((best, d) => d.roi > best.roi ? d : best, data.liveByDay[0] || {});

  data.liveByDay.forEach((d, idx) => {
    setRowHeight(sh, row, 30);
    const isBest = d.day === bestDay.day;
    const bg = isBest ? "#1A3A1A" : (idx % 2 === 0 ? COLORS.BG_CARD : "#0D1B2A");
    const roiColor = d.roi >= 8 ? COLORS.ACCENT_GREEN : (d.roi >= 5 ? COLORS.ACCENT_GOLD : COLORS.TIKTOK_RED);

    const dayVals = [
      { v: (isBest ? "⭐ " : "") + d.dayVN + " (" + d.day + ")", c: COLORS.TEXT_WHITE, align: "left", bold: isBest },
      { v: formatVND(d.cost), c: COLORS.TEXT_LIGHT, align: "center" },
      { v: formatNum(d.orders), c: COLORS.TEXT_LIGHT, align: "center" },
      { v: formatVND(d.revenue), c: COLORS.ACCENT_GOLD, align: "center", bold: true },
      { v: d.roi.toFixed(2) + "x", c: roiColor, align: "center", bold: true },
      { v: formatNum(d.views), c: COLORS.TIKTOK_CYAN, align: "center" },
      { v: formatNum(d.follows), c: COLORS.TIKTOK_RED, align: "center" },
    ];

    dayVals.forEach((val, i) => {
      const cell = sh.getRange(row, lCols[i]);
      cell.setValue(val.v);
      cell.setBackground(bg);
      cell.setFontColor(val.c);
      cell.setFontWeight(val.bold ? "bold" : "normal");
      cell.setFontSize(10);
      cell.setHorizontalAlignment(val.align);
      cell.setVerticalAlignment("middle");
      setBorder(cell, COLORS.BORDER_LIGHT);
    });
    row++;
  });

  // Best day note
  setRowHeight(sh, row, 24);
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "⭐ Ngày hiệu suất tốt nhất: " + (bestDay.dayVN || "") + " (ROI: " + (bestDay.roi || 0).toFixed(2) + "x)",
    bg: "#1A3A1A", fg: COLORS.ACCENT_GREEN,
    bold: true, fontSize: 10, align: "left", vAlign: "middle", height: 24
  });
}

// ===== TẠO TREND DASHBOARD =====
function createTrendDashboard(ss, data) {
  const sh = ss.insertSheet(FIELD_IDS.DASHBOARD_TREND);
  sh.setTabColor(COLORS.ACCENT_GREEN);
  sh.setHiddenGridlines(true);

  const colWidths = [15, 130, 130, 130, 130, 130, 130, 130, 15];
  colWidths.forEach((w, i) => sh.setColumnWidth(i + 1, w));

  let row = 1;

  mergeAndStyle(sh, row, 2, row, 8, {
    value: "📈 MONTHLY TREND — XU HƯỚNG TĂNG TRƯỞNG THEO THÁNG",
    bg: COLORS.TIKTOK_BLACK, fg: COLORS.ACCENT_GREEN,
    bold: true, fontSize: 16, align: "center", vAlign: "middle", height: 44
  });
  row++;

  mergeAndStyle(sh, row, 2, row, 8, {
    value: "Aug 2025 → Mar 2026  |  Field: ARKO_TIKTOK_DASHBOARD_v1",
    bg: COLORS.BG_HEADER, fg: COLORS.TEXT_MUTED,
    bold: false, fontSize: 9, align: "center", vAlign: "middle", height: 24
  });
  row++;

  setRowHeight(sh, row, 12); row++;

  // Full trend table with bar chart simulation
  mergeAndStyle(sh, row, 2, row, 8, {
    value: "▌ DATA TABLE — TỔNG HỢP THEO THÁNG + BIỂU ĐỒ PHÂN TÍCH",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  const tHeaders = ["THÁNG", "CHI PHÍ", "ĐƠN HÀNG", "DOANH THU", "ROI", "TĂNG DOANH THU", "HIỆU SUẤT"];
  const tCols = [2, 3, 4, 5, 6, 7, 8];

  setRowHeight(sh, row, 28);
  tHeaders.forEach((h, i) => {
    const cell = sh.getRange(row, tCols[i]);
    cell.setValue(h);
    cell.setBackground(COLORS.BG_HEADER);
    cell.setFontColor(COLORS.TEXT_WHITE);
    cell.setFontWeight("bold");
    cell.setFontSize(9);
    cell.setHorizontalAlignment("center");
    cell.setVerticalAlignment("middle");
    setBorder(cell, COLORS.BORDER_LIGHT);
  });
  row++;

  const maxRev = Math.max(...data.monthlyTrend.map(m => m.revenue));
  const monthNames2 = {
    "2025-08": "Tháng 8/2025", "2025-09": "Tháng 9/2025",
    "2025-10": "Tháng 10/2025", "2025-11": "Tháng 11/2025",
    "2025-12": "Tháng 12/2025", "2026-01": "Tháng 1/2026",
    "2026-02": "Tháng 2/2026", "2026-03": "Tháng 3/2026*"
  };

  data.monthlyTrend.forEach((m, idx) => {
    setRowHeight(sh, row, 30);
    const bg = idx % 2 === 0 ? COLORS.BG_CARD : "#0D1B2A";
    const prev = idx > 0 ? data.monthlyTrend[idx - 1] : null;
    const revGrowth = prev && prev.revenue > 0 ? ((m.revenue - prev.revenue) / prev.revenue * 100) : 0;
    const growthStr = idx === 0 ? "—" : (revGrowth >= 0 ? "▲ " : "▼ ") + Math.abs(revGrowth).toFixed(1) + "%";
    const growthColor = revGrowth >= 0 ? COLORS.ACCENT_GREEN : COLORS.TIKTOK_RED;

    const roiColor = m.roi >= 5 ? COLORS.ACCENT_GREEN : (m.roi >= 3.5 ? COLORS.ACCENT_GOLD : COLORS.TIKTOK_RED);

    // Performance bar using Unicode
    const barPct = maxRev > 0 ? m.revenue / maxRev : 0;
    const barLen = Math.round(barPct * 15);
    const bar = "█".repeat(barLen) + "░".repeat(15 - barLen);

    const tVals = [
      { v: monthNames2[m.month] || m.month, c: COLORS.TEXT_WHITE, align: "left", bold: false },
      { v: formatVND(m.cost), c: COLORS.TEXT_LIGHT, align: "center" },
      { v: formatNum(m.orders), c: COLORS.TEXT_LIGHT, align: "center" },
      { v: formatVND(m.revenue), c: COLORS.ACCENT_GOLD, align: "center", bold: true },
      { v: m.roi.toFixed(2) + "x", c: roiColor, align: "center", bold: true },
      { v: growthStr, c: idx === 0 ? COLORS.TEXT_MUTED : growthColor, align: "center", bold: revGrowth > 0 },
      { v: bar, c: COLORS.TIKTOK_CYAN, align: "left" },
    ];

    tVals.forEach((val, i) => {
      const cell = sh.getRange(row, tCols[i]);
      cell.setValue(val.v);
      cell.setBackground(bg);
      cell.setFontColor(val.c);
      cell.setFontWeight(val.bold ? "bold" : "normal");
      cell.setFontSize(i === 6 ? 8 : 10);
      cell.setHorizontalAlignment(val.align);
      cell.setVerticalAlignment("middle");
      setBorder(cell, COLORS.BORDER_LIGHT);
    });
    row++;
  });

  // Insights section
  setRowHeight(sh, row, 14); row++;

  mergeAndStyle(sh, row, 2, row, 8, {
    value: "▌ INSIGHTS & NHẬN XÉT CHUYÊN GIA",
    bg: COLORS.BG_DARK, fg: COLORS.TIKTOK_CYAN,
    bold: true, fontSize: 12, align: "left", vAlign: "middle", height: 30
  });
  row++;

  const insights = [
    "📊 Tháng 12/2025 & 1/2026 là 2 tháng đỉnh cao — doanh thu vượt 790M và 991M VND, phù hợp với mùa mua sắm cuối năm và Tết.",
    "📈 Tăng trưởng mạnh nhất: Tháng 10 (+29.7%) và Tháng 12 (+75.2%) — cần tăng ngân sách tương tự cho các mùa này năm sau.",
    "⚠ ROI tháng 3/2026 đang ở mức 3.45x (thấp hơn trung bình) — xem xét tối ưu bid strategy và creative cho cuối quý.",
    "🎥 Live GMV Max: ROI trung bình tốt nhất vào Thứ 6 và Thứ 5 — nên tập trung lịch live vào các ngày này.",
    "📦 Product Campaign: FORCAPIL ANTI CHUTE có ROI cao nhất, cần scale budget và test thêm creative.",
    "💡 Đề xuất: Duy trì ROAS bid ≥ 5x cho peak season, giảm về 3-4x cho off-peak để tối ưu spend.",
  ];

  insights.forEach((insight, idx) => {
    setRowHeight(sh, row, 36);
    const bg = idx % 2 === 0 ? "#0A1628" : COLORS.BG_CARD;
    mergeAndStyle(sh, row, 2, row, 8, {
      value: insight,
      bg, fg: COLORS.TEXT_LIGHT,
      bold: false, fontSize: 10, align: "left", vAlign: "middle", height: 36
    });
    row++;
  });
}

// ===== DI CHUYỂN DASHBOARD VỀ ĐẦU =====
function moveDashboardToFront(ss) {
  const names = [
    FIELD_IDS.DASHBOARD_TREND, FIELD_IDS.DASHBOARD_LIVE,
    FIELD_IDS.DASHBOARD_PRODUCT, FIELD_IDS.DASHBOARD_MAIN
  ];
  names.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (sh) ss.moveActiveSheet(); // Each to position 0
  });
  // Activate main dashboard
  const main = ss.getSheetByName(FIELD_IDS.DASHBOARD_MAIN);
  if (main) ss.setActiveSheet(main);
}

// ===== UTILITY FUNCTIONS =====

function mergeAndStyle(sh, r1, c1, r2, c2, opts) {
  const cell = sh.getRange(r1, c1, r2 - r1 + 1, c2 - c1 + 1);
  if (r1 !== r2 || c1 !== c2) cell.merge();
  if (opts.value !== undefined) cell.setValue(opts.value);
  if (opts.bg) cell.setBackground(opts.bg);
  if (opts.fg) cell.setFontColor(opts.fg);
  if (opts.bold !== undefined) cell.setFontWeight(opts.bold ? "bold" : "normal");
  if (opts.fontSize) cell.setFontSize(opts.fontSize);
  if (opts.align) cell.setHorizontalAlignment(opts.align);
  if (opts.vAlign) cell.setVerticalAlignment(opts.vAlign);
  if (opts.height) sh.setRowHeight(r1, opts.height);
  cell.setWrap(true);
  return cell;
}

function setBorder(cell, color) {
  cell.setBorder(true, true, true, true, false, false, color, SpreadsheetApp.BorderStyle.SOLID);
}

function setRowHeight(sh, row, height) {
  sh.setRowHeight(row, height);
}

function formatVND(val) {
  if (!val || isNaN(val)) return "—";
  const n = Math.round(val);
  if (n >= 1000000000) return (n / 1000000000).toFixed(2) + " tỷ";
  if (n >= 1000000) return (n / 1000000).toFixed(1) + "M";
  if (n >= 1000) return (n / 1000).toFixed(0) + "K";
  return n.toLocaleString();
}

function formatNum(val) {
  if (!val || isNaN(val)) return "0";
  return Math.round(val).toLocaleString();
}

function getLastDate(rows) {
  if (!rows || rows.length === 0) return "N/A";
  const dates = rows.map(r => new Date(r[FIELD_IDS.COL_DATE])).filter(d => !isNaN(d));
  if (dates.length === 0) return "N/A";
  const max = new Date(Math.max(...dates));
  return max.toLocaleDateString("vi-VN");
}

// ===== MENU TRONG GOOGLE SHEETS =====
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🎯 ARKO Dashboard")
    .addItem("📊 Tạo/Cập nhật Dashboard", "createDashboard")
    .addSeparator()
    .addItem("ℹ️ Thông tin", "showInfo")
    .addToUi();
}

function showInfo() {
  SpreadsheetApp.getUi().alert(
    "ARKO TikTok GMV Max Dashboard\n\n" +
    "Field ID: ARKO_TIKTOK_DASHBOARD_v1\n" +
    "Version: 1.0\n" +
    "Brand: Arkopharma Việt Nam\n\n" +
    "Các sheet nguồn cần có:\n" +
    "• " + FIELD_IDS.SOURCE_ALL_CAMPAIGNS + "\n" +
    "• " + FIELD_IDS.SOURCE_PRODUCT_CAMP + "\n" +
    "• " + FIELD_IDS.SOURCE_LIVE_CAMP + "\n\n" +
    "Dashboard tạo ra:\n" +
    "• 📊 ARKO DASHBOARD\n" +
    "• 📦 Product Performance\n" +
    "• 🎥 Live Performance\n" +
    "• 📈 Monthly Trend"
  );
}

// ============================================================
// PASTE ĐÈ LÊN hàm getGmvMaxDashboard CŨ trong Code.gs
// Fix: timeout liveRoom + bỏ createDashboard dependency
// ============================================================

function getGmvMaxDashboard(params) {
  try {
    params = params || {};
    var from = params.startDate || '';
    var to   = params.endDate   || '';

    var ss = SpreadsheetApp.openById(LIVE_SS_ID);

    // ── Đọc sheet nhanh — chỉ lấy cột cần thiết ─────────────
    function _readFast(prefix, cols) {
      var sheets = ss.getSheets();
      var sh = null;
      for (var i = 0; i < sheets.length; i++) {
        if (sheets[i].getName().indexOf(prefix) === 0) { sh = sheets[i]; break; }
      }
      if (!sh) { Logger.log('[GMV] Not found: ' + prefix); return []; }

      var lastRow = sh.getLastRow();
      var lastCol = sh.getLastColumn();
      if (lastRow < 2) return [];

      // Đọc header để map index
      var headerRow = sh.getRange(1, 1, 1, lastCol).getValues()[0];
      var colIdx = {}; // colName → colIndex (1-based)
      headerRow.forEach(function(h, i) {
        colIdx[String(h).trim()] = i + 1;
      });

      // Nếu không truyền cols → đọc tất cả (sheet nhỏ)
      if (!cols) {
        var vals = sh.getRange(1, 1, lastRow, lastCol).getValues();
        var headers = vals[0].map(function(h){ return String(h).trim(); });
        var rows = [];
        for (var r = 1; r < vals.length; r++) {
          var obj = {};
          headers.forEach(function(h, j){ obj[h] = vals[r][j]; });
          rows.push(obj);
        }
        Logger.log('[GMV] Read all "' + sh.getName() + '": ' + rows.length + ' rows');
        return rows;
      }

      // Chỉ đọc các cột cần thiết → tránh timeout
      var neededIdx = cols.map(function(c) { return colIdx[c] || 0; }).filter(function(i){ return i > 0; });
      var neededNames = cols.filter(function(c){ return colIdx[c] > 0; });
      if (!neededIdx.length) {
        Logger.log('[GMV] No matching cols in ' + prefix + '. Available: ' + Object.keys(colIdx).join(', '));
        return [];
      }

      var CHUNK = 5000; // đọc từng 5k rows
      var rows = [];
      for (var startRow = 2; startRow <= lastRow; startRow += CHUNK) {
        var endRow = Math.min(startRow + CHUNK - 1, lastRow);
        var numRows = endRow - startRow + 1;

        // Đọc từng cột riêng để tránh quota
        var colData = {};
        neededIdx.forEach(function(ci, ni) {
          try {
            var vals2 = sh.getRange(startRow, ci, numRows, 1).getValues();
            colData[neededNames[ni]] = vals2.map(function(r){ return r[0]; });
          } catch(e) {
            colData[neededNames[ni]] = new Array(numRows).fill('');
          }
        });

        for (var r2 = 0; r2 < numRows; r2++) {
          var obj2 = {};
          neededNames.forEach(function(name) {
            obj2[name] = colData[name] ? colData[name][r2] : '';
          });
          rows.push(obj2);
        }
      }

      Logger.log('[GMV] Read fast "' + sh.getName() + '": ' + rows.length + ' rows, cols: ' + neededNames.join(','));
      return rows;
    }

    // ── Lọc theo date ────────────────────────────────────────
    function _filter(rows) {
      if (!from && !to) return rows;
      return rows.filter(function(r) {
        var raw = r['Stat Time Day'];
        var d;
        if (raw instanceof Date) {
          d = raw.getFullYear() + '-' +
              String(raw.getMonth()+1).padStart(2,'0') + '-' +
              String(raw.getDate()).padStart(2,'0');
        } else {
          d = String(raw || '').slice(0, 10);
        }
        if (!d || d.length < 10) return false;
        return (!from || d >= from) && (!to || d <= to);
      });
    }

    function _sum(rows, col) {
      return rows.reduce(function(s,r){ return s + (parseFloat(r[col]) || 0); }, 0);
    }

    // ── Đọc dữ liệu ─────────────────────────────────────────
    // Sheet nhỏ (<3k rows): đọc all
    var allCamp  = _filter(_readFast('For all GMV Max Campaigns',  null));
    var prodCamp = _filter(_readFast('Product type-Campaign lv',   null));
    var liveCamp = _filter(_readFast('Live type-Camp lv',          null));

    // Sheet lớn (~50k rows): CHỈ đọc cột cần thiết
    var liveRoomCols = [
      'Stat Time Day','Room Id','live_name','live_launched_time',
      'live_duration','gross_revenue','orders','cost','roi',
      'live_views','live_follows','Thứ trong tuần','Khung giờ'
    ];
    var liveRoom = _filter(_readFast('Live type-Livestream lv', liveRoomCols));

    Logger.log('[GMV] After filter: all=' + allCamp.length +
               ' prod=' + prodCamp.length +
               ' live=' + liveCamp.length +
               ' room=' + liveRoom.length);

    // ── KPIs ─────────────────────────────────────────────────
    var totCost    = _sum(allCamp,  'cost');
    var totRev     = _sum(allCamp,  'gross_revenue');
    var totOrd     = _sum(allCamp,  'orders');
    var liveCostV  = _sum(liveCamp, 'cost');
    var liveRevV   = _sum(liveCamp, 'gross_revenue');
    var liveOrdV   = _sum(liveCamp, 'orders');
    var liveViews  = _sum(liveRoom, 'live_views');

    // ── Daily Trend ──────────────────────────────────────────
    var dayMap = {};
    allCamp.forEach(function(r) {
      var raw = r['Stat Time Day'];
      var d = raw instanceof Date
        ? raw.getFullYear()+'-'+String(raw.getMonth()+1).padStart(2,'0')+'-'+String(raw.getDate()).padStart(2,'0')
        : String(raw||'').slice(0,10);
      if (!d || d.length < 10) return;
      if (!dayMap[d]) dayMap[d] = {date:d, cost:0, revenue:0, orders:0};
      dayMap[d].cost    += parseFloat(r['cost'])          || 0;
      dayMap[d].revenue += parseFloat(r['gross_revenue']) || 0;
      dayMap[d].orders  += parseFloat(r['orders'])        || 0;
    });
    var daily = Object.keys(dayMap).sort().map(function(k) {
      var d = dayMap[k];
      return {date:d.date, cost:d.cost, revenue:d.revenue, orders:d.orders,
              roi: d.cost>0 ? Math.round(d.revenue/d.cost*100)/100 : 0};
    });

    // ── Monthly ──────────────────────────────────────────────
    var monMap = {};
    daily.forEach(function(d) {
      var m = d.date.slice(0,7);
      if (!monMap[m]) monMap[m] = {month:m, cost:0, revenue:0, orders:0};
      monMap[m].cost    += d.cost;
      monMap[m].revenue += d.revenue;
      monMap[m].orders  += d.orders;
    });
    var monthly = Object.keys(monMap).sort().map(function(k) {
      var m = monMap[k];
      return {month:m.month, cost:m.cost, revenue:m.revenue, orders:m.orders,
              roi: m.cost>0 ? Math.round(m.revenue/m.cost*100)/100 : 0};
    });

    // ── Product Campaigns ────────────────────────────────────
    var pMap = {};
    prodCamp.forEach(function(r) {
      var id = String(r['Campaign Id'] || r['campaign_id'] || '');
      if (!id) return;
      if (!pMap[id]) pMap[id] = {
        name:   String(r['campaign_name'] || id).trim(),
        status: String(r['operation_status'] || ''),
        cost:0, revenue:0, orders:0
      };
      pMap[id].cost    += parseFloat(r['cost'])          || 0;
      pMap[id].revenue += parseFloat(r['gross_revenue']) || 0;
      pMap[id].orders  += parseFloat(r['orders'])        || 0;
    });
    var productCampaigns = Object.keys(pMap).map(function(k) {
      var c = pMap[k];
      return {name:c.name, status:c.status, cost:c.cost, revenue:c.revenue, orders:c.orders,
              roi: c.cost>0 ? Math.round(c.revenue/c.cost*100)/100 : 0,
              cpo: c.orders>0 ? Math.round(c.cost/c.orders) : 0};
    }).sort(function(a,b){ return b.revenue - a.revenue; });

    // ── Live Campaigns ───────────────────────────────────────
    var lMap = {};
    liveCamp.forEach(function(r) {
      var id = String(r['Campaign Id'] || r['campaign_id'] || '');
      if (!id) return;
      if (!lMap[id]) lMap[id] = {
        name:   String(r['campaign_name'] || id).trim(),
        status: String(r['operation_status'] || ''),
        cost:0, revenue:0, orders:0, views:0
      };
      lMap[id].cost    += parseFloat(r['cost'])          || 0;
      lMap[id].revenue += parseFloat(r['gross_revenue']) || 0;
      lMap[id].orders  += parseFloat(r['orders'])        || 0;
      lMap[id].views   += parseFloat(r['live_views'])    || 0;
    });
    var liveCampaigns = Object.keys(lMap).map(function(k) {
      var c = lMap[k];
      return {name:c.name, status:c.status, cost:c.cost, revenue:c.revenue,
              orders:c.orders, views:c.views,
              roi: c.cost>0 ? Math.round(c.revenue/c.cost*100)/100 : 0,
              cpo: c.orders>0 ? Math.round(c.cost/c.orders) : 0};
    }).sort(function(a,b){ return b.revenue - a.revenue; });

    // ── Products (dùng productCampaigns) ─────────────────────
    var products = productCampaigns.map(function(c) {
      return {name:c.name, campName:c.name, cost:c.cost, revenue:c.revenue,
              orders:c.orders, roi:c.roi, cpo:c.cpo};
    }).slice(0,30);

    // ── Live by Day of Week ───────────────────────────────────
    var DOW = ['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'];
    var dowMap = {};
    liveCamp.forEach(function(r) {
      var day = String(r['Thứ trong tuần'] || '').trim();
      if (!day) return;
      if (!dowMap[day]) dowMap[day] = {day:day, cost:0, revenue:0, orders:0, views:0};
      dowMap[day].cost    += parseFloat(r['cost'])          || 0;
      dowMap[day].revenue += parseFloat(r['gross_revenue']) || 0;
      dowMap[day].orders  += parseFloat(r['orders'])        || 0;
      dowMap[day].views   += parseFloat(r['live_views'])    || 0;
    });
    var liveByDay = DOW.filter(function(d){ return !!dowMap[d]; }).map(function(d) {
      var v = dowMap[d];
      return {day:d, cost:v.cost, revenue:v.revenue, orders:v.orders, views:v.views,
              roi: v.cost>0 ? Math.round(v.revenue/v.cost*100)/100 : 0};
    });

    // ── Live Sessions top 50 ─────────────────────────────────
    var rmMap = {};
    liveRoom.forEach(function(r) {
      var rid = String(r['Room Id'] || '');
      if (!rid) return;
      var lt = r['live_launched_time'];
      var ltStr = lt instanceof Date
        ? lt.getFullYear()+'-'+String(lt.getMonth()+1).padStart(2,'0')+'-'+String(lt.getDate()).padStart(2,'0')
        : String(lt||'').slice(0,10);
      if (!rmMap[rid]) rmMap[rid] = {
        roomId:rid, liveName:String(r['live_name']||''),
        launchTime:ltStr, duration:String(r['live_duration']||''),
        thu:String(r['Thứ trong tuần']||''), khung:String(r['Khung giờ']||''),
        cost:0, revenue:0, orders:0, views:0
      };
      rmMap[rid].cost    += parseFloat(r['cost'])          || 0;
      rmMap[rid].revenue += parseFloat(r['gross_revenue']) || 0;
      rmMap[rid].orders  += parseFloat(r['orders'])        || 0;
      rmMap[rid].views   += parseFloat(r['live_views'])    || 0;
    });
    var liveSessions = Object.keys(rmMap).map(function(k) {
      var r = rmMap[k];
      return {roomId:r.roomId, liveName:r.liveName, launchTime:r.launchTime,
              duration:r.duration, thu:r.thu, khung:r.khung,
              cost:r.cost, revenue:r.revenue, orders:r.orders, views:r.views,
              roi: r.cost>0 ? Math.round(r.revenue/r.cost*100)/100 : 0};
    }).filter(function(r){ return r.cost>0 || r.revenue>0; })
      .sort(function(a,b){ return b.revenue - a.revenue; })
      .slice(0, 50);

    return {
      ok: true,
      meta: {
        from: from, to: to,
        loadedAt: new Date().toLocaleString('vi-VN', {timeZone:'Asia/Ho_Chi_Minh'})
      },
      kpis: {
        totalCost:      totCost,
        totalRevenue:   totRev,
        totalOrders:    totOrd,
        overallROI:     totCost>0 ? Math.round(totRev/totCost*100)/100 : 0,
        avgCPO:         totOrd>0  ? Math.round(totCost/totOrd)          : 0,
        liveCost:       liveCostV,
        liveRevenue:    liveRevV,
        liveOrders:     liveOrdV,
        productCost:    totCost - liveCostV,
        productRevenue: totRev  - liveRevV,
        productOrders:  totOrd  - liveOrdV,
        livePct:    totCost>0 ? Math.round(liveCostV/(totCost)*1000)/10 : 0,
        productPct: totCost>0 ? Math.round((totCost-liveCostV)/totCost*1000)/10 : 0,
      },
      liveKpis: {
        cost:liveCostV, revenue:liveRevV, orders:liveOrdV, views:liveViews,
        roi: liveCostV>0 ? Math.round(liveRevV/liveCostV*100)/100 : 0,
      },
      daily, monthly, productCampaigns, liveCampaigns,
      products, liveByDay, liveSessions,
    };

  } catch(e) {
    Logger.log('getGmvMaxDashboard ERROR: ' + e.message + '\n' + e.stack);
    return {ok:false, error:e.message};
  }
}

// ── TEST ─────────────────────────────────────────────────────
function testGmvMaxDashboard() {
  var t0 = new Date().getTime();
  var result = getGmvMaxDashboard({startDate:'2026-02-15', endDate:'2026-03-16'});
  var elapsed = new Date().getTime() - t0;
  Logger.log('Time: ' + elapsed + 'ms  ok: ' + result.ok);
  if (!result.ok) { Logger.log('Error: ' + result.error); return; }
  Logger.log('KPIs: totalCost='     + result.kpis.totalCost +
             ' totalRevenue='       + result.kpis.totalRevenue +
             ' overallROI='         + result.kpis.overallROI);
  Logger.log('Daily rows: '         + result.daily.length);
  Logger.log('Monthly rows: '       + result.monthly.length);
  Logger.log('ProductCampaigns: '   + result.productCampaigns.length);
  Logger.log('LiveCampaigns: '      + result.liveCampaigns.length);
  Logger.log('LiveSessions: '       + result.liveSessions.length);
  if (result.liveSessions.length) {
    Logger.log('Top session: '      + JSON.stringify(result.liveSessions[0]));
  }
}

/**
 * ============================================================
 * ARKO SHOPEE ADS DASHBOARD - Google Apps Script
 * ============================================================
 * Tên trường nhận dạng: ARKO_SHOPEE_ADS_DASHBOARD_V1
 * Phiên bản: 2.0.0  (fix timeout + getUi error)
 * ============================================================
 * FIX v2:
 *  - Batch setValues/setBackgrounds thay vì loop từng cell  → fix TIMEOUT
 *  - Bỏ SpreadsheetApp.getUi() → dùng Browser.msgBox       → fix getUi ERROR
 *  - Mỗi sheet có hàm riêng runSheet1~4 để chạy độc lập    → tránh 6-minute limit
 *  - Đọc sheet 1 lần duy nhất bằng getRange().getValues()   → giảm API calls
 * ============================================================
 * HƯỚNG DẪN:
 *  1. Mở Google Sheets chứa dữ liệu
 *  2. Extensions > Apps Script > dán code này
 *  3. Chạy createDashboard()
 *  Nếu vẫn timeout → chạy từng hàm: runSheet1, runSheet2, runSheet3, runSheet4
 * ============================================================
 */

// ── CẤU HÌNH ─────────────────────────────────────────────────
const CFG = {
  SOURCE_ID: "1oKF6H9sE5ewvTPZKnSaLyT2B4X1tlc2fT9K0rYIrp68",
  SH: {
    DAILY:   "Shop - CPC daily",
    HOURLY:  "Shop - CPC hourly",
    PRODUCT: "Product - Campaign daily",
  },
  OUT: {
    DASH:    "📊 ARKO Dashboard",
    MONTHLY: "📈 Monthly Summary",
    PRODUCT: "🏆 Product Analysis",
    HOURLY:  "⏰ Hourly Heatmap",
  },
  C: {
    PRI:   "#EE4D2D", PRI2: "#C0392B", PRI_L: "#FFF0ED",
    WHITE: "#FFFFFF",  ODD:  "#FFF5F3", EVEN:  "#FFFFFF",
    GREEN: "#00B14F",  RED:  "#EE4D2D", AMBER: "#F3A847",
    TOTAL: "#EE4D2D",  GRAY: "#777777", DARK:  "#1A1A2E",
  }
};

// ══════════════════════════════════════════════════════════════
// 🚀 HÀM CHÍNH
// ══════════════════════════════════════════════════════════════
function SpcreateDashboard() {
  Logger.log("🚀 [ARKO_SHOPEE_ADS_DASHBOARD_V1] Bắt đầu...");
  const ss = _getSS();
  if (!ss) { Logger.log("❌ Không tìm thấy Spreadsheet"); return; }

  _deleteDashboards(ss);

  try { createDashboardSheet(ss);  Logger.log("✅ Sheet 1/4 xong"); } catch(e) { Logger.log("❌ Sheet 1: " + e.message); }
  try { createMonthlySheet(ss);    Logger.log("✅ Sheet 2/4 xong"); } catch(e) { Logger.log("❌ Sheet 2: " + e.message); }
  try { createProductSheet(ss);    Logger.log("✅ Sheet 3/4 xong"); } catch(e) { Logger.log("❌ Sheet 3: " + e.message); }
  try { createHourlySheet(ss);     Logger.log("✅ Sheet 4/4 xong"); } catch(e) { Logger.log("❌ Sheet 4: " + e.message); }

  const ds = ss.getSheetByName(CFG.OUT.DASH);
  if (ds) { ss.setActiveSheet(ds); ss.moveActiveSheet(1); }

  Logger.log("🎉 Hoàn tất! Kiểm tra 4 sheet mới trong Spreadsheet.");
  try {
    Browser.msgBox("✅ Tạo xong!", "4 sheet đã sẵn sàng:\\n📊 " + CFG.OUT.DASH + "\\n📈 " + CFG.OUT.MONTHLY + "\\n🏆 " + CFG.OUT.PRODUCT + "\\n⏰ " + CFG.OUT.HOURLY, Browser.Buttons.OK);
  } catch(e) {
    Logger.log("(Popup không khả dụng khi chạy từ editor — xem kết quả trong Sheets)");
  }
}

// Chạy từng sheet nếu timeout
function runSheet1() { const ss=_getSS(); _deleteSheet(ss,CFG.OUT.DASH);    createDashboardSheet(ss); Logger.log("✅ Sheet 1 xong"); }
function runSheet2() { const ss=_getSS(); _deleteSheet(ss,CFG.OUT.MONTHLY); createMonthlySheet(ss);   Logger.log("✅ Sheet 2 xong"); }
function runSheet3() { const ss=_getSS(); _deleteSheet(ss,CFG.OUT.PRODUCT); createProductSheet(ss);   Logger.log("✅ Sheet 3 xong"); }
function runSheet4() { const ss=_getSS(); _deleteSheet(ss,CFG.OUT.HOURLY);  createHourlySheet(ss);    Logger.log("✅ Sheet 4 xong"); }

// ══════════════════════════════════════════════════════════════
// 📊 SHEET 1: DASHBOARD TỔNG QUAN
// ══════════════════════════════════════════════════════════════
function createDashboardSheet(ss) {
  const sheet = ss.insertSheet(CFG.OUT.DASH);
  const raw   = _readSheet(ss, CFG.SH.DAILY);
  if (!raw) { sheet.getRange("A1").setValue("⚠️ Không tìm thấy: " + CFG.SH.DAILY); return; }

  const { rows, COL } = _parse(raw, [
    "Date","Impressions","Clicks","CTR","Direct Orders","Broad Orders",
    "Direct GMV","Broad GMV","Expense","Direct ROAS","Broad ROAS","Cost Per Conversion"
  ]);

  // ── Tính KPI ──────────────────────────────────────────────
  let totExp=0, totBG=0, totDG=0, totClk=0, totImp=0, totBO=0, totDO=0;
  rows.forEach(r => {
    totExp += _n(r[COL.Expense]);
    totBG  += _n(r[COL["Broad GMV"]]);
    totDG  += _n(r[COL["Direct GMV"]]);
    totClk += _n(r[COL.Clicks]);
    totImp += _n(r[COL.Impressions]);
    totBO  += _n(r[COL["Broad Orders"]]);
    totDO  += _n(r[COL["Direct Orders"]]);
  });
  const roas  = totExp > 0 ? totBG / totExp  : 0;
  const droas = totExp > 0 ? totDG / totExp  : 0;
  const ctr   = totImp > 0 ? totClk/ totImp  : 0;
  const cpa   = totBO  > 0 ? totExp/ totBO   : 0;
  const cpc   = totClk > 0 ? totExp/ totClk  : 0;
  const conv  = totClk > 0 ? totBO / totClk  : 0;

  const dates = rows.map(r=>r[COL.Date]).filter(Boolean).map(d=>new Date(d)).filter(d=>!isNaN(d)).sort((a,b)=>a-b);
  const minD  = dates.length ? _fmtDate(dates[0]) : "—";
  const maxD  = dates.length ? _fmtDate(dates[dates.length-1]) : "—";

  // ── Layout ────────────────────────────────────────────────
  sheet.setColumnWidths(1,1,18);
  sheet.setColumnWidths(2,13,130);

  let r = 1;
  _banner(sheet, r, "🛒  ARKO SHOPEE ADS DASHBOARD", "Phân tích hiệu suất CPC | Shopee Vietnam", "📅 " + minD + " → " + maxD + "   |   Shop: 862437930");
  r += 4;

  r = _sectionTitle(sheet, r, "💰 TỔNG QUAN DOANH THU & CHI PHÍ"); r++;
  _kpiCards(sheet, r, [
    ["💸 Chi Phí Ads",       _vnd(totExp),          "VNĐ",               ""],
    ["📦 Broad GMV",         _vnd(totBG),            "VNĐ",               ""],
    ["🎯 Direct GMV",        _vnd(totDG),            "VNĐ",               ""],
    ["📈 ROAS",              roas.toFixed(2)+"x",    "Broad/Spend",       "ACOS: "+(roas>0?(1/roas*100).toFixed(1):0)+"%"],
  ]); r += 5;

  r = _sectionTitle(sheet, r, "📊 HIỆU SUẤT QUẢNG CÁO"); r++;
  _kpiCards(sheet, r, [
    ["👁️ Impressions",       _fmt(totImp),           "lần hiển thị",      ""],
    ["🖱️ Clicks",            _fmt(totClk),           "lượt nhấp",         ""],
    ["📉 CTR",               (ctr*100).toFixed(2)+"%","Clicks/Impressions",""],
    ["💵 CPC",               _vnd(cpc),              "VNĐ/click",         ""],
  ]); r += 5;

  r = _sectionTitle(sheet, r, "🛍️ CHUYỂN ĐỔI & ĐƠN HÀNG"); r++;
  _kpiCards(sheet, r, [
    ["📋 Broad Orders",      _fmt(totBO),            "đơn hàng",          ""],
    ["🎯 Direct Orders",     _fmt(totDO),            "đơn hàng",          ""],
    ["🔄 Conv. Rate",        (conv*100).toFixed(2)+"%","Orders/Clicks",   ""],
    ["💰 CPA",               _vnd(cpa),              "VNĐ/đơn",           ""],
  ]); r += 5;

  // ── Bảng tháng ────────────────────────────────────────────
  r = _sectionTitle(sheet, r, "📅 HIỆU SUẤT THEO THÁNG"); r++;
  _tableHeader(sheet, r, ["Tháng","Chi Phí (VNĐ)","Broad GMV","ROAS","Clicks","Impressions","CTR","Broad Orders","CPA (VNĐ)"], 2); r++;

  const mp = {};
  rows.forEach(row => {
    const d = new Date(row[COL.Date]);
    if (isNaN(d)) return;
    const k = d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0");
    if (!mp[k]) mp[k]={exp:0,bg:0,clk:0,imp:0,bo:0};
    mp[k].exp+=_n(row[COL.Expense]); mp[k].bg+=_n(row[COL["Broad GMV"]]);
    mp[k].clk+=_n(row[COL.Clicks]);  mp[k].imp+=_n(row[COL.Impressions]);
    mp[k].bo +=_n(row[COL["Broad Orders"]]);
  });
  const mons = Object.keys(mp).sort();
  const mVals=[], mBgs=[];
  mons.forEach((m,i) => {
    const d=mp[m], ro=d.exp>0?d.bg/d.exp:0, ct=d.imp>0?d.clk/d.imp:0, cp=d.bo>0?d.exp/d.bo:0;
    mVals.push([m, d.exp, d.bg, ro, d.clk, d.imp, ct, d.bo, cp]);
    mBgs.push(Array(9).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN));
  });
  if (mVals.length) {
    const rng = sheet.getRange(r, 2, mVals.length, 9);
    rng.setValues(mVals).setBackgrounds(mBgs).setFontFamily("Arial").setFontSize(9);
    sheet.getRange(r,3,mVals.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,5,mVals.length,1).setNumberFormat("0.00\"x\"");
    sheet.getRange(r,6,mVals.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,8,mVals.length,1).setNumberFormat("0.00%");
    sheet.getRange(r,9,mVals.length,2).setNumberFormat("#,##0");
    for (let i=0;i<mVals.length;i++) {
      const rv=mVals[i][3];
      sheet.getRange(r+i,5).setFontColor(rv>=5?CFG.C.GREEN:rv>=3?CFG.C.AMBER:CFG.C.RED).setFontWeight("bold");
    }
    r += mVals.length;
  }
  _totalsRow(sheet, r, ["TỔNG",totExp,totBG,roas,totClk,totImp,ctr,totBO,cpa], 2,
    [null,"#,##0","#,##0","0.00\"x\"","#,##0","#,##0","0.00%","#,##0","#,##0"]); r+=3;

  // ── Bảng ngày gần nhất ───────────────────────────────────
  r = _sectionTitle(sheet, r, "📅 CHI TIẾT 60 NGÀY GẦN NHẤT"); r++;
  _tableHeader(sheet, r, ["Ngày","Expense","Broad GMV","ROAS","Clicks","CTR","Broad Orders","CPA"], 2); r++;
  const sorted = [...rows].filter(x=>x[COL.Date]).sort((a,b)=>new Date(b[COL.Date])-new Date(a[COL.Date])).slice(0,60);
  const dVals=[], dBgs=[];
  sorted.forEach((row,i) => {
    const exp=_n(row[COL.Expense]), bg=_n(row[COL["Broad GMV"]]), clk=_n(row[COL.Clicks]),
          imp=_n(row[COL.Impressions]), bo=_n(row[COL["Broad Orders"]]);
    dVals.push([_fmtDate(new Date(row[COL.Date])), exp, bg, exp>0?bg/exp:0, clk, imp>0?clk/imp:0, bo, bo>0?exp/bo:0]);
    dBgs.push(Array(8).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN));
  });
  if (dVals.length) {
    const rng=sheet.getRange(r,2,dVals.length,8);
    rng.setValues(dVals).setBackgrounds(dBgs).setFontFamily("Arial").setFontSize(9);
    sheet.getRange(r,3,dVals.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,5,dVals.length,1).setNumberFormat("0.00\"x\"");
    sheet.getRange(r,6,dVals.length,1).setNumberFormat("#,##0");
    sheet.getRange(r,7,dVals.length,1).setNumberFormat("0.00%");
    sheet.getRange(r,8,dVals.length,2).setNumberFormat("#,##0");
  }
  sheet.setFrozenRows(1);
}

// ══════════════════════════════════════════════════════════════
// 📈 SHEET 2: MONTHLY SUMMARY
// ══════════════════════════════════════════════════════════════
function createMonthlySheet(ss) {
  const sheet = ss.insertSheet(CFG.OUT.MONTHLY);
  const raw   = _readSheet(ss, CFG.SH.DAILY);
  if (!raw) { sheet.getRange("A1").setValue("⚠️ Không có dữ liệu"); return; }

  const { rows, COL } = _parse(raw, [
    "Date","Impressions","Clicks","Expense","Broad GMV","Direct GMV","Broad Orders","Direct Orders"
  ]);

  sheet.setColumnWidths(1,1,18);
  sheet.setColumnWidths(2,15,115);

  let r=1;
  _banner(sheet,r,"📈  PHÂN TÍCH THEO THÁNG","Chi tiết hiệu suất Shopee CPC từng tháng","Arko / Arkopharma Vietnam");
  r+=4;

  const mp={};
  rows.forEach(row => {
    const d=new Date(row[COL.Date]); if(isNaN(d)) return;
    const k=d.getFullYear()+"-"+String(d.getMonth()+1).padStart(2,"0");
    if(!mp[k]) mp[k]={exp:0,bg:0,dg:0,clk:0,imp:0,bo:0,do_:0};
    const m=mp[k];
    m.exp+=_n(row[COL.Expense]); m.bg+=_n(row[COL["Broad GMV"]]); m.dg+=_n(row[COL["Direct GMV"]]);
    m.clk+=_n(row[COL.Clicks]); m.imp+=_n(row[COL.Impressions]);
    m.bo+=_n(row[COL["Broad Orders"]]); m.do_+=_n(row[COL["Direct Orders"]]);
  });
  const mons=Object.keys(mp).sort();

  r=_sectionTitle(sheet,r,"📊 BẢNG HIỆU SUẤT THÁNG"); r++;
  _tableHeader(sheet,r,["Tháng","Chi Phí","Broad GMV","Direct GMV","Broad ROAS","Direct ROAS","Clicks","Impressions","CTR","Broad Orders","Direct Orders","CPA","CPC","MoM%"],2); r++;

  const vals=[], bgs=[];
  let prev=null;
  mons.forEach((mn,i)=>{
    const d=mp[mn], ro=d.exp>0?d.bg/d.exp:0, dr=d.exp>0?d.dg/d.exp:0,
          ct=d.imp>0?d.clk/d.imp:0, cp=d.bo>0?d.exp/d.bo:0, cc=d.clk>0?d.exp/d.clk:0;
    const mom=prev&&mp[prev].exp>0?((d.exp-mp[prev].exp)/mp[prev].exp*100):null;
    vals.push([mn,d.exp,d.bg,d.dg,ro,dr,d.clk,d.imp,ct,d.bo,d.do_,cp,cc,mom!==null?mom/100:""]);
    bgs.push(Array(14).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN));
    prev=mn;
  });
  if(vals.length){
    const rng=sheet.getRange(r,2,vals.length,14);
    rng.setValues(vals).setBackgrounds(bgs).setFontFamily("Arial").setFontSize(9);
    sheet.getRange(r,3,vals.length,4).setNumberFormat("#,##0");
    sheet.getRange(r,7,vals.length,2).setNumberFormat("0.00\"x\"");
    sheet.getRange(r,9,vals.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,11,vals.length,1).setNumberFormat("0.00%");
    sheet.getRange(r,12,vals.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,14,vals.length,1).setNumberFormat("#,##0");
    sheet.getRange(r,15,vals.length,1).setNumberFormat("0.0%");
    for(let i=0;i<vals.length;i++){
      const v=vals[i][13];
      if(v!=="") sheet.getRange(r+i,15).setFontColor(v>=0?CFG.C.GREEN:CFG.C.RED).setFontWeight("bold");
    }
    r+=vals.length;
  }

  const all=mons.reduce((s,m)=>{const d=mp[m];return{exp:s.exp+d.exp,bg:s.bg+d.bg,dg:s.dg+d.dg,clk:s.clk+d.clk,imp:s.imp+d.imp,bo:s.bo+d.bo,do_:s.do_+d.do_}},{exp:0,bg:0,dg:0,clk:0,imp:0,bo:0,do_:0});
  _totalsRow(sheet,r,["TỔNG",all.exp,all.bg,all.dg,all.exp>0?all.bg/all.exp:0,all.exp>0?all.dg/all.exp:0,all.clk,all.imp,all.imp>0?all.clk/all.imp:0,all.bo,all.do_,all.bo>0?all.exp/all.bo:0,all.clk>0?all.exp/all.clk:0,""],2,
    [null,"#,##0","#,##0","#,##0","0.00\"x\"","0.00\"x\"","#,##0","#,##0","0.00%","#,##0","#,##0","#,##0","#,##0",null]); r+=3;

  // Bảng ngày
  r=_sectionTitle(sheet,r,"📅 BẢNG TỪNG NGÀY"); r++;
  _tableHeader(sheet,r,["Ngày","Expense","Broad GMV","ROAS","Clicks","Impressions","CTR","Broad Orders","CPA"],2); r++;
  const sr=[...rows].filter(x=>x[COL.Date]).sort((a,b)=>new Date(a[COL.Date])-new Date(b[COL.Date]));
  const dv=[], db=[];
  sr.forEach((row,i)=>{
    const exp=_n(row[COL.Expense]), bg=_n(row[COL["Broad GMV"]]), clk=_n(row[COL.Clicks]),
          imp=_n(row[COL.Impressions]), bo=_n(row[COL["Broad Orders"]]);
    dv.push([_fmtDate(new Date(row[COL.Date])),exp,bg,exp>0?bg/exp:0,clk,imp,imp>0?clk/imp:0,bo,bo>0?exp/bo:0]);
    db.push(Array(9).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN));
  });
  if(dv.length){
    const rng=sheet.getRange(r,2,dv.length,9);
    rng.setValues(dv).setBackgrounds(db).setFontFamily("Arial").setFontSize(9);
    sheet.getRange(r,3,dv.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,5,dv.length,1).setNumberFormat("0.00\"x\"");
    sheet.getRange(r,6,dv.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,8,dv.length,1).setNumberFormat("0.00%");
    sheet.getRange(r,9,dv.length,2).setNumberFormat("#,##0");
  }
  sheet.setFrozenRows(1);
}

// ══════════════════════════════════════════════════════════════
// 🏆 SHEET 3: PRODUCT ANALYSIS
// ══════════════════════════════════════════════════════════════
function createProductSheet(ss) {
  const sheet = ss.insertSheet(CFG.OUT.PRODUCT);
  const raw   = _readSheet(ss, CFG.SH.PRODUCT);
  if (!raw) { sheet.getRange("A1").setValue("⚠️ Không có dữ liệu: " + CFG.SH.PRODUCT); return; }

  const { rows, COL } = _parse(raw, [
    "Ad Name","Ad Type","Campaign Placement",
    "Expense","Broad GMV","Direct GMV","Broad Orders","Direct Orders","Clicks","Impressions"
  ]);

  sheet.setColumnWidths(1,1,18);
  sheet.setColumnWidths(2,1,340);
  sheet.setColumnWidths(3,9,110);

  let r=1;
  _banner(sheet,r,"🏆  PHÂN TÍCH SẢN PHẨM","Hiệu suất từng sản phẩm | Shopee CPC","Arko / Arkopharma VN");
  r+=4;

  // Gộp theo Ad Name
  const pm={};
  rows.forEach(row=>{
    const n=String(row[COL["Ad Name"]]||"").trim(); if(!n) return;
    if(!pm[n]) pm[n]={name:n,adType:row[COL["Ad Type"]]||"",placement:row[COL["Campaign Placement"]]||"",exp:0,bg:0,dg:0,clk:0,imp:0,bo:0,do_:0};
    const p=pm[n];
    p.exp+=_n(row[COL.Expense]); p.bg+=_n(row[COL["Broad GMV"]]); p.dg+=_n(row[COL["Direct GMV"]]);
    p.clk+=_n(row[COL.Clicks]); p.imp+=_n(row[COL.Impressions]);
    p.bo+=_n(row[COL["Broad Orders"]]); p.do_+=_n(row[COL["Direct Orders"]]);
  });
  const prods=Object.values(pm).map(p=>({...p,
    roas:p.exp>0?p.bg/p.exp:0, ctr:p.imp>0?p.clk/p.imp:0, cpa:p.bo>0?p.exp/p.bo:0
  })).filter(p=>p.exp>0||p.bg>0);

  function writeProdTable(title, list, startRow) {
    startRow=_sectionTitle(sheet,startRow,title); startRow++;
    _tableHeader(sheet,startRow,["#","Tên Sản Phẩm","Ad Type","Placement","Chi Phí","Broad GMV","ROAS","Broad Orders","CTR","CPA","Tỷ trọng"],2); startRow++;
    const totGMV=list.reduce((s,p)=>s+p.bg,0);
    const vals=[], bgs=[];
    list.forEach((p,i)=>{
      vals.push([i+1,p.name,p.adType,p.placement,p.exp,p.bg,p.roas,p.bo,p.ctr,p.cpa,totGMV>0?p.bg/totGMV:0]);
      const medal=i===0?"#FFD700":i===1?"#C0C0C0":i===2?"#CD7F32":(i%2===0?CFG.C.ODD:CFG.C.EVEN);
      bgs.push([CFG.C.EVEN,medal,CFG.C.ODD,CFG.C.ODD,...Array(7).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN)]);
    });
    if(vals.length){
      const rng=sheet.getRange(startRow,2,vals.length,11);
      rng.setValues(vals).setBackgrounds(bgs).setFontFamily("Arial").setFontSize(9);
      sheet.getRange(startRow,7,vals.length,2).setNumberFormat("#,##0");
      sheet.getRange(startRow,9,vals.length,1).setNumberFormat("0.00\"x\"");
      sheet.getRange(startRow,10,vals.length,1).setNumberFormat("#,##0");
      sheet.getRange(startRow,11,vals.length,1).setNumberFormat("0.00%");
      sheet.getRange(startRow,12,vals.length,1).setNumberFormat("0.00%");
      for(let i=0;i<vals.length;i++){
        const rv=vals[i][6];
        sheet.getRange(startRow+i,9).setFontColor(rv>=5?CFG.C.GREEN:rv>=3?CFG.C.AMBER:CFG.C.RED).setFontWeight("bold");
      }
    }
    return startRow+(vals.length||0)+2;
  }

  r=writeProdTable("🥇 TOP 15 — DOANH THU (Broad GMV)",  [...prods].sort((a,b)=>b.bg-a.bg).slice(0,15), r);
  r=writeProdTable("🚀 TOP 15 — ROAS (min 5 đơn)",        [...prods].filter(p=>p.bo>=5).sort((a,b)=>b.roas-a.roas).slice(0,15), r);
  r=writeProdTable("⚠️ BOTTOM 15 — ROAS THẤP (tối ưu)",  [...prods].filter(p=>p.exp>1000000).sort((a,b)=>a.roas-b.roas).slice(0,15), r);

  // Bảng Ad Type × Placement
  r=_sectionTitle(sheet,r,"📊 TỔNG HỢP THEO AD TYPE & PLACEMENT"); r++;
  _tableHeader(sheet,r,["Ad Type | Placement","Số SP","Chi Phí","Broad GMV","ROAS","Broad Orders","% Chi Phí"],2); r++;
  const typeMap={};
  prods.forEach(p=>{const k=(p.adType||"?")+"|"+(p.placement||"all");if(!typeMap[k])typeMap[k]={exp:0,bg:0,bo:0,cnt:0};typeMap[k].exp+=p.exp;typeMap[k].bg+=p.bg;typeMap[k].bo+=p.bo;typeMap[k].cnt++;});
  const totExpAll=Object.values(typeMap).reduce((s,v)=>s+v.exp,0);
  const tpVals=[], tpBgs=[];
  Object.entries(typeMap).sort((a,b)=>b[1].exp-a[1].exp).forEach(([k,v],i)=>{
    tpVals.push([k.replace("|"," | "),v.cnt,v.exp,v.bg,v.exp>0?v.bg/v.exp:0,v.bo,totExpAll>0?v.exp/totExpAll:0]);
    tpBgs.push(Array(7).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN));
  });
  if(tpVals.length){
    const rng=sheet.getRange(r,2,tpVals.length,7);
    rng.setValues(tpVals).setBackgrounds(tpBgs).setFontFamily("Arial").setFontSize(9);
    sheet.getRange(r,4,tpVals.length,2).setNumberFormat("#,##0");
    sheet.getRange(r,6,tpVals.length,1).setNumberFormat("0.00\"x\"");
    sheet.getRange(r,7,tpVals.length,1).setNumberFormat("#,##0");
    sheet.getRange(r,8,tpVals.length,1).setNumberFormat("0.00%");
  }
  sheet.setFrozenRows(1);
}

// ══════════════════════════════════════════════════════════════
// ⏰ SHEET 4: HOURLY HEATMAP
// ══════════════════════════════════════════════════════════════
function createHourlySheet(ss) {
  const sheet = ss.insertSheet(CFG.OUT.HOURLY);
  const raw   = _readSheet(ss, CFG.SH.HOURLY);
  if (!raw) { sheet.getRange("A1").setValue("⚠️ Không có dữ liệu: " + CFG.SH.HOURLY); return; }

  const { rows, COL } = _parse(raw, [
    "Hour","Date","Impressions","Clicks","Broad Orders","Direct Orders",
    "Broad GMV","Expense","Thứ trong tuần"
  ]);

  sheet.setColumnWidths(1,1,18);
  sheet.setColumnWidths(2,13,105);

  let r=1;
  _banner(sheet,r,"⏰  HEATMAP THEO GIỜ & NGÀY","Phân tích hiệu suất theo giờ & thứ | Shopee CPC","Tối ưu lịch chạy quảng cáo");
  r+=4;

  // ── Theo giờ ──────────────────────────────────────────────
  const hm={};
  for(let h=0;h<24;h++) hm[h]={exp:0,clk:0,imp:0,bo:0,bg:0};
  rows.forEach(row=>{
    const h=Math.floor(_n(row[COL.Hour]));
    if(h<0||h>23) return;
    hm[h].exp+=_n(row[COL.Expense]); hm[h].clk+=_n(row[COL.Clicks]);
    hm[h].imp+=_n(row[COL.Impressions]); hm[h].bo+=_n(row[COL["Broad Orders"]]); hm[h].bg+=_n(row[COL["Broad GMV"]]);
  });
  const totExpH=Object.values(hm).reduce((s,v)=>s+v.exp,0);
  const maxExpH=Math.max(...Object.values(hm).map(v=>v.exp),1);

  r=_sectionTitle(sheet,r,"⏰ HIỆU SUẤT THEO GIỜ (0h–23h)"); r++;
  _tableHeader(sheet,r,["Giờ","Khung giờ","Expense","Broad GMV","ROAS","Clicks","Impressions","CTR","Broad Orders","CPA","% Chi Phí","Đánh giá"],2); r++;

  const hVals=[], hBgs=[];
  for(let h=0;h<24;h++){
    const v=hm[h], ro=v.exp>0?v.bg/v.exp:0, ct=v.imp>0?v.clk/v.imp:0,
          cp=v.bo>0?v.exp/v.bo:0, sh=totExpH>0?v.exp/totExpH:0, it=maxExpH>0?v.exp/maxExpH:0;
    hVals.push([h+"h",_khungGio(h),v.exp,v.bg,ro,v.clk,v.imp,ct,v.bo,cp,sh,_rating(v.exp,maxExpH,ro)]);
    const bg=_gradColor("#FFFFFF","#EE4D2D",it);
    hBgs.push([CFG.C.ODD,CFG.C.ODD,bg,bg,...Array(8).fill(CFG.C.ODD)]);
  }
  const rngH=sheet.getRange(r,2,24,12);
  rngH.setValues(hVals).setBackgrounds(hBgs).setFontFamily("Arial").setFontSize(9);
  sheet.getRange(r,4,24,2).setNumberFormat("#,##0");
  sheet.getRange(r,6,24,1).setNumberFormat("0.00\"x\"");
  sheet.getRange(r,7,24,2).setNumberFormat("#,##0");
  sheet.getRange(r,9,24,1).setNumberFormat("0.00%");
  sheet.getRange(r,10,24,2).setNumberFormat("#,##0");
  sheet.getRange(r,12,24,1).setNumberFormat("0.00%");
  r+=26;

  // ── Theo thứ ──────────────────────────────────────────────
  const DOW_ORDER=["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"];
  const DOW_VN   =["Thứ 2","Thứ 3","Thứ 4","Thứ 5","Thứ 6","Thứ 7","Chủ Nhật"];
  const dm={};
  DOW_ORDER.forEach(d=>dm[d]={exp:0,clk:0,imp:0,bo:0,bg:0});
  rows.forEach(row=>{
    const d=String(row[COL["Thứ trong tuần"]]||"").trim();
    if(dm[d]){dm[d].exp+=_n(row[COL.Expense]);dm[d].clk+=_n(row[COL.Clicks]);dm[d].imp+=_n(row[COL.Impressions]);dm[d].bo+=_n(row[COL["Broad Orders"]]);dm[d].bg+=_n(row[COL["Broad GMV"]]);}
  });
  const totExpD=DOW_ORDER.reduce((s,d)=>s+dm[d].exp,0), maxExpD=Math.max(...DOW_ORDER.map(d=>dm[d].exp),1);

  r=_sectionTitle(sheet,r,"📅 HIỆU SUẤT THEO THỨ"); r++;
  _tableHeader(sheet,r,["Ngày","Expense","Broad GMV","ROAS","Clicks","CTR","Broad Orders","% Chi Phí","Đánh giá"],2); r++;
  const dv=[], db=[];
  DOW_ORDER.forEach((dow,i)=>{
    const v=dm[dow], ro=v.exp>0?v.bg/v.exp:0, ct=v.imp>0?v.clk/v.imp:0, sh=totExpD>0?v.exp/totExpD:0, it=maxExpD>0?v.exp/maxExpD:0;
    dv.push([DOW_VN[i],v.exp,v.bg,ro,v.clk,ct,v.bo,sh,_rating(v.exp,maxExpD,ro)]);
    db.push([CFG.C.ODD,_gradColor("#FFFFFF","#EE4D2D",it),_gradColor("#FFFFFF","#EE4D2D",it),...Array(6).fill(CFG.C.ODD)]);
  });
  const rngD=sheet.getRange(r,2,7,9);
  rngD.setValues(dv).setBackgrounds(db).setFontFamily("Arial").setFontSize(9);
  sheet.getRange(r,3,7,2).setNumberFormat("#,##0");
  sheet.getRange(r,5,7,1).setNumberFormat("0.00\"x\"");
  sheet.getRange(r,6,7,1).setNumberFormat("#,##0");
  sheet.getRange(r,7,7,1).setNumberFormat("0.00%");
  sheet.getRange(r,8,7,2).setNumberFormat("#,##0");
  sheet.getRange(r,9,7,1).setNumberFormat("0.00%");
  r+=9;

  // ── Gợi ý ─────────────────────────────────────────────────
  const topH=Object.entries(hm).sort((a,b)=>b[1].bo-a[1].bo).slice(0,3).map(([h])=>h+"h").join(", ");
  const lowH=Object.entries(hm).filter(([,v])=>v.exp>totExpH/24*0.5).map(([h,v])=>({h:+h,r:v.exp>0?v.bg/v.exp:0})).sort((a,b)=>a.r-b.r).slice(0,3).map(p=>p.h+"h").join(", ");
  r=_sectionTitle(sheet,r,"💡 GỢI Ý TỐI ƯU NGÂN SÁCH"); r++;
  _tableHeader(sheet,r,["Gợi ý","Thời gian","Giải thích"],2); r++;
  const tips=[
    ["✅ Tăng ngân sách giờ cao điểm", topH, "Nhiều đơn hàng nhất"],
    ["⚠️ Giảm bid giờ kém hiệu quả",   lowH, "ROAS thấp — tối ưu hoặc tạm dừng"],
    ["📅 Ngày tốt nhất",               "Thứ 6 & Thứ 2","Chi phí cao, đơn hàng tốt"],
    ["🌙 Kiểm tra khung 0h–1h",        "0h – 1h",       "Chi phí cao bất thường"],
    ["🎯 Tối ưu CPA",                  "9h–13h & 19h–22h","Khung chuyển đổi tốt nhất"],
  ];
  const tVals=[], tBgs=[];
  tips.forEach((t,i)=>{tVals.push(t);tBgs.push(Array(3).fill(i%2===0?CFG.C.ODD:CFG.C.EVEN));});
  const rngT=sheet.getRange(r,2,tVals.length,3);
  rngT.setValues(tVals).setBackgrounds(tBgs).setFontFamily("Arial").setFontSize(9.5);
  sheet.getRange(r,3,tVals.length,1).setFontColor(CFG.C.PRI).setFontWeight("bold");

  sheet.setFrozenRows(1);
}

// ══════════════════════════════════════════════════════════════
// 🔧 HELPERS
// ══════════════════════════════════════════════════════════════
function _getSS() {
  const id=CFG.SOURCE_ID;
  if(!id||id==="YOUR_SPREADSHEET_ID_HERE") return SpreadsheetApp.getActiveSpreadsheet();
  try{return SpreadsheetApp.openById(id);}catch(e){Logger.log("⚠️ Fallback active SS");return SpreadsheetApp.getActiveSpreadsheet();}
}
function _readSheet(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh) {
    Logger.log("⚠️ Không tìm thấy: " + name);
    return null;
  }

  const lr = sh.getLastRow();
  const lc = sh.getLastColumn();
  if (lr < 2) return null;

  // 🔥 CHỐT: giới hạn số dòng đọc
  const MAX_ROWS = 1000; // thử 500 nếu vẫn lỗi

  const startRow = Math.max(2, lr - MAX_ROWS + 1);
  const numRows = lr - startRow + 1;

  Logger.log(`📥 Đọc ${numRows} dòng từ sheet: ${name}`);

  return sh.getRange(startRow, 1, numRows, lc).getValues();
}

function _parse(data,fields) {
  const h=data[0],rows=data.slice(1),COL={};
  fields.forEach(f=>{const i=h.indexOf(f);if(i>=0)COL[f]=i;});
  return{rows,COL};
}
function _n(v){if(v===null||v===undefined||v==="")return 0;const n=parseFloat(v);return isNaN(n)?0:n;}
function _vnd(n){n=Math.round(n||0);if(n>=1e9)return(n/1e9).toFixed(2)+"B ₫";if(n>=1e6)return(n/1e6).toFixed(1)+"M ₫";if(n>=1e3)return Math.round(n/1e3).toLocaleString()+"K ₫";return n.toLocaleString("vi-VN")+" ₫";}
function _fmt(n){return Math.round(n||0).toLocaleString("vi-VN");}
function _fmtDate(d){if(!d||isNaN(new Date(d)))return"";const dt=d instanceof Date?d:new Date(d);return dt.getDate()+"/"+(dt.getMonth()+1)+"/"+dt.getFullYear();}
function _khungGio(h){if(h<=5)return"🌙 Đêm khuya";if(h<=8)return"🌅 Sáng sớm";if(h<=11)return"☀️ Sáng";if(h<=13)return"🍱 Trưa";if(h<=17)return"🌤️ Chiều";if(h<=20)return"🌆 Tan làm";return"🌃 Tối";}
function _rating(exp,maxExp,roas){const sp=maxExp>0?exp/maxExp:0;if(roas>=5&&sp>=0.5)return"⭐⭐⭐ Xuất sắc";if(roas>=4)return"⭐⭐ Tốt";if(roas>=3)return"⭐ Khá";if(roas>=2)return"⚠️ Trung bình";return"🔴 Kém";}
function _gradColor(h1,h2,t){
  t=Math.max(0,Math.min(1,t));
  const p=c=>[parseInt(c.slice(1,3),16),parseInt(c.slice(3,5),16),parseInt(c.slice(5,7),16)];
  const a=p(h1),b=p(h2);
  const l=(x,y)=>Math.round(x+(y-x)*t).toString(16).padStart(2,"0");
  return"#"+l(a[0],b[0])+l(a[1],b[1])+l(a[2],b[2]);
}
function _deleteDashboards(ss){Object.values(CFG.OUT).forEach(n=>_deleteSheet(ss,n));}
function _deleteSheet(ss,n){const s=ss.getSheetByName(n);if(s)ss.deleteSheet(s);}

function _banner(sheet,row,t1,t2,t3){
  sheet.getRange(row,2,1,13).merge().setValue(t1).setBackground(CFG.C.PRI).setFontColor(CFG.C.WHITE).setFontSize(18).setFontWeight("bold").setHorizontalAlignment("center").setVerticalAlignment("middle"); sheet.setRowHeight(row,50);
  sheet.getRange(row+1,2,1,13).merge().setValue(t2).setBackground(CFG.C.PRI2).setFontColor(CFG.C.WHITE).setFontSize(11).setHorizontalAlignment("center"); sheet.setRowHeight(row+1,28);
  sheet.getRange(row+2,2,1,13).merge().setValue(t3).setBackground(CFG.C.PRI_L).setFontColor(CFG.C.DARK).setFontSize(9).setHorizontalAlignment("center").setFontStyle("italic"); sheet.setRowHeight(row+2,22);
}
function _sectionTitle(sheet,row,title){
  sheet.getRange(row,2,1,13).merge().setValue(title).setBackground(CFG.C.PRI_L).setFontColor(CFG.C.PRI).setFontSize(11).setFontWeight("bold"); sheet.setRowHeight(row,30); return row;
}
function _kpiCards(sheet,row,cards){
  const COLS=[2,5,8,11],SP=3;
  cards.forEach((card,i)=>{
    const c=COLS[i];
    sheet.getRange(row,c,1,SP).merge().setValue(card[0]).setBackground("#FFF5F3").setFontSize(9).setFontColor("#666").setFontWeight("bold").setHorizontalAlignment("center");
    sheet.getRange(row+1,c,1,SP).merge().setValue(card[1]).setBackground("#FFF5F3").setFontSize(15).setFontColor(CFG.C.PRI).setFontWeight("bold").setHorizontalAlignment("center");
    sheet.getRange(row+2,c,1,SP).merge().setValue(card[2]).setBackground("#FFF5F3").setFontSize(8).setFontColor("#999").setHorizontalAlignment("center");
    if(card[3]) sheet.getRange(row+3,c,1,SP).merge().setValue(card[3]).setBackground("#FFF5F3").setFontSize(8).setFontColor(CFG.C.GRAY).setHorizontalAlignment("center");
    sheet.getRange(row,c,4,SP).setBorder(true,true,true,true,false,false,CFG.C.PRI,SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });
  sheet.setRowHeight(row,22); sheet.setRowHeight(row+1,34); sheet.setRowHeight(row+2,18); sheet.setRowHeight(row+3,18);
}
function _tableHeader(sheet,row,headers,startCol){
  const rng=sheet.getRange(row,startCol,1,headers.length);
  rng.setValues([headers]).setBackground(CFG.C.PRI).setFontColor(CFG.C.WHITE).setFontWeight("bold").setFontSize(9).setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
  sheet.setRowHeight(row,36);
  rng.setBorder(true,true,true,true,true,true,CFG.C.PRI,SpreadsheetApp.BorderStyle.SOLID);
}
function _totalsRow(sheet,row,vals,startCol,fmts){
  const rng=sheet.getRange(row,startCol,1,vals.length);
  rng.setValues([vals]).setBackground(CFG.C.TOTAL).setFontColor(CFG.C.WHITE).setFontWeight("bold").setFontSize(9);
  if(fmts)fmts.forEach((f,i)=>{if(f)sheet.getRange(row,startCol+i).setNumberFormat(f);});
  rng.setBorder(true,true,true,true,false,false,CFG.C.PRI,SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  sheet.setRowHeight(row,26);
}

// ── Menu (chỉ hoạt động khi mở từ Spreadsheet) ───────────────
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu("🛒 Arko Dashboard")
      .addItem("📊 Tạo toàn bộ Dashboard","SpcreateDashboard")
      .addSeparator()
      .addItem("Sheet 1 — ARKO Dashboard","runSheet1")
      .addItem("Sheet 2 — Monthly Summary","runSheet2")
      .addItem("Sheet 3 — Product Analysis","runSheet3")
      .addItem("Sheet 4 — Hourly Heatmap","runSheet4")
      .addToUi();
  } catch(e) {
    Logger.log("onOpen (bình thường nếu chạy từ editor): "+e.message);
  }
}

function getShopeeAdsDashboard(params) {
  try {
    const ss      = _getSS();
    const p       = params || {};
    const startD  = p.startDate || null;
    const endD    = p.endDate   || null;

    // ── Đọc sheet daily ──────────────────────────────────────
    const rawDaily = _readSheet(ss, CFG.SH.DAILY);
    if (!rawDaily) return { ok: false, error: "Không tìm thấy sheet: " + CFG.SH.DAILY };

    const { rows: dailyRows, COL: DC } = _parse(rawDaily, [
      "Date","Impressions","Clicks","CTR","Direct Orders","Broad Orders",
      "Direct GMV","Broad GMV","Expense","Direct ROAS","Broad ROAS","Cost Per Conversion"
    ]);

    // ── Filter theo ngày ─────────────────────────────────────
    const filtered = dailyRows.filter(r => {
      if (!r[DC.Date]) return false;
      const d = new Date(r[DC.Date]);
      if (isNaN(d)) return false;
      if (startD && d < new Date(startD)) return false;
      if (endD   && d > new Date(endD))   return false;
      return true;
    });

    // ── Tính KPI tổng ────────────────────────────────────────
    let totExp=0, totBG=0, totDG=0, totClk=0, totImp=0, totBO=0, totDO=0;
    filtered.forEach(r => {
      totExp += _n(r[DC.Expense]);
      totBG  += _n(r[DC["Broad GMV"]]);
      totDG  += _n(r[DC["Direct GMV"]]);
      totClk += _n(r[DC.Clicks]);
      totImp += _n(r[DC.Impressions]);
      totBO  += _n(r[DC["Broad Orders"]]);
      totDO  += _n(r[DC["Direct Orders"]]);
    });
    const roas    = totExp > 0 ? totBG / totExp : 0;
    const ctr     = totImp > 0 ? totClk / totImp : 0;
    const cpa     = totBO  > 0 ? totExp / totBO  : 0;
    const cpc     = totClk > 0 ? totExp / totClk : 0;
    const convRate= totClk > 0 ? totBO  / totClk : 0;

    // ── Daily trend ──────────────────────────────────────────
    const daily = filtered
      .filter(r => r[DC.Date])
      .sort((a,b) => new Date(a[DC.Date]) - new Date(b[DC.Date]))
      .map(r => {
        const exp = _n(r[DC.Expense]);
        const bg  = _n(r[DC["Broad GMV"]]);
        const clk = _n(r[DC.Clicks]);
        const imp = _n(r[DC.Impressions]);
        const bo  = _n(r[DC["Broad Orders"]]);
        return {
          date:        _fmtDateISO(r[DC.Date]),
          expense:     exp,
          broadGmv:    bg,
          directGmv:   _n(r[DC["Direct GMV"]]),
          roas:        exp > 0 ? bg / exp : 0,
          clicks:      clk,
          impressions: imp,
          ctr:         imp > 0 ? clk / imp : 0,
          broadOrders: bo,
          directOrders:_n(r[DC["Direct Orders"]]),
        };
      });

    // ── Monthly aggregate ────────────────────────────────────
    const mMap = {};
    daily.forEach(d => {
      const k = d.date.substring(0, 7); // YYYY-MM
      if (!mMap[k]) mMap[k] = { month:k, expense:0, broadGmv:0, directGmv:0, clicks:0, impressions:0, broadOrders:0, directOrders:0 };
      const m = mMap[k];
      m.expense      += d.expense;
      m.broadGmv     += d.broadGmv;
      m.directGmv    += d.directGmv;
      m.clicks       += d.clicks;
      m.impressions  += d.impressions;
      m.broadOrders  += d.broadOrders;
      m.directOrders += d.directOrders;
    });
    const monthly = Object.values(mMap)
      .sort((a,b) => a.month.localeCompare(b.month))
      .map(m => ({
        ...m,
        roas: m.expense > 0 ? m.broadGmv / m.expense : 0,
        ctr:  m.impressions > 0 ? m.clicks / m.impressions : 0,
        cpa:  m.broadOrders > 0 ? m.expense / m.broadOrders : 0,
        cpc:  m.clicks > 0 ? m.expense / m.clicks : 0,
      }));

    // ── Đọc sheet product ────────────────────────────────────
    let products = [];
    const rawProd = _readSheet(ss, CFG.SH.PRODUCT);
    if (rawProd) {
      const { rows: pRows, COL: PC } = _parse(rawProd, [
        "Ad Name","Ad Type","Campaign Placement",
        "Expense","Broad GMV","Direct GMV","Broad Orders","Direct Orders","Clicks","Impressions"
      ]);
      const pm = {};
      pRows.forEach(r => {
        const n = String(r[PC["Ad Name"]] || "").trim();
        if (!n) return;
        if (!pm[n]) pm[n] = { name:n, adType:r[PC["Ad Type"]]||"", placement:r[PC["Campaign Placement"]]||"", expense:0, broadGmv:0, directGmv:0, clicks:0, impressions:0, broadOrders:0, directOrders:0 };
        pm[n].expense      += _n(r[PC.Expense]);
        pm[n].broadGmv     += _n(r[PC["Broad GMV"]]);
        pm[n].directGmv    += _n(r[PC["Direct GMV"]]);
        pm[n].clicks       += _n(r[PC.Clicks]);
        pm[n].impressions  += _n(r[PC.Impressions]);
        pm[n].broadOrders  += _n(r[PC["Broad Orders"]]);
        pm[n].directOrders += _n(r[PC["Direct Orders"]]);
      });
      products = Object.values(pm)
        .filter(p => p.expense > 0 || p.broadGmv > 0)
        .map(p => ({
          ...p,
          roas: p.expense > 0 ? p.broadGmv / p.expense : 0,
          ctr:  p.impressions > 0 ? p.clicks / p.impressions : 0,
          cpa:  p.broadOrders > 0 ? p.expense / p.broadOrders : 0,
        }))
        .sort((a,b) => b.broadGmv - a.broadGmv);
    }

    // ── Đọc sheet hourly ─────────────────────────────────────
    let hourly = [], dow = [];
    const rawH = _readSheet(ss, CFG.SH.HOURLY);
    if (rawH) {
      const { rows: hRows, COL: HC } = _parse(rawH, [
        "Hour","Date","Impressions","Clicks","Broad Orders",
        "Broad GMV","Expense","Thứ trong tuần"
      ]);
      const hMap = {};
      for (let h = 0; h < 24; h++) hMap[h] = { hour:h, dow:0, expense:0, clicks:0, impressions:0, broadOrders:0, broadGmv:0 };
      const dMap = {};
      const DOW = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"];
      DOW.forEach(d => dMap[d] = { day:d, expense:0, clicks:0, impressions:0, broadOrders:0, broadGmv:0 });

      hRows.forEach(r => {
        const h = Math.floor(_n(r[HC.Hour]));
        if (h >= 0 && h < 24) {
          hMap[h].expense      += _n(r[HC.Expense]);
          hMap[h].clicks       += _n(r[HC.Clicks]);
          hMap[h].impressions  += _n(r[HC.Impressions]);
          hMap[h].broadOrders  += _n(r[HC["Broad Orders"]]);
          hMap[h].broadGmv     += _n(r[HC["Broad GMV"]]);
        }
        const d = String(r[HC["Thứ trong tuần"]] || "").trim();
        if (dMap[d]) {
          dMap[d].expense     += _n(r[HC.Expense]);
          dMap[d].clicks      += _n(r[HC.Clicks]);
          dMap[d].impressions += _n(r[HC.Impressions]);
          dMap[d].broadOrders += _n(r[HC["Broad Orders"]]);
          dMap[d].broadGmv    += _n(r[HC["Broad GMV"]]);
        }
      });

      hourly = Object.values(hMap).map(h => ({
        ...h,
        roas: h.expense > 0 ? h.broadGmv / h.expense : 0,
        ctr:  h.impressions > 0 ? h.clicks / h.impressions : 0,
        gmv:  h.broadGmv,
        orders: h.broadOrders,
      }));

      dow = DOW.map(d => ({
        day:    d,
        ...dMap[d],
        roas:   dMap[d].expense > 0 ? dMap[d].broadGmv / dMap[d].expense : 0,
        ctr:    dMap[d].impressions > 0 ? dMap[d].clicks / dMap[d].impressions : 0,
        orders: dMap[d].broadOrders,
        gmv:    dMap[d].broadGmv,
      }));
    }

    // ── Meta ─────────────────────────────────────────────────
    const dates = daily.map(d => d.date).sort();
    const meta  = {
      from:  startD || (dates[0] || "—"),
      to:    endD   || (dates[dates.length-1] || "—"),
      days:  daily.length,
      shopId: "862437930",
    };

    return {
      ok: true,
      meta,
      kpis: {
        expense:      totExp,
        broadGmv:     totBG,
        directGmv:    totDG,
        broadOrders:  totBO,
        directOrders: totDO,
        impressions:  totImp,
        clicks:       totClk,
        roas:         roas,
        ctr:          ctr,
        cpa:          cpa,
        cpc:          cpc,
        convRate:     convRate,
        budgetDay:    0,
      },
      daily,
      monthly,
      products,
      hourly,
      dow,
    };

  } catch(e) {
    Logger.log("❌ getShopeeAdsDashboard: " + e.message);
    return { ok: false, error: e.message };
  }
}

// ── Helper thêm: format date thành YYYY-MM-DD ─────────────────
function _fmtDateISO(d) {
  const dt = d instanceof Date ? d : new Date(d);
  if (isNaN(dt)) return "";
  const y = dt.getFullYear();
  const m = String(dt.getMonth()+1).padStart(2,"0");
  const day = String(dt.getDate()).padStart(2,"0");
  return y + "-" + m + "-" + day;
}

