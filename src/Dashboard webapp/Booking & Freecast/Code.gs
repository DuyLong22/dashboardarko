// ============================================================
// ARKOPHARMA — TikTok Booking & Freecast Dashboard v1.2
// v1.2: Previous period comparison (KPI + Pipeline + Trend)
// ============================================================

const BK_SS_ID  = "1cwxM_addG3n9FrS6t1bmzNYKasxGQZp1jC2IdC-6tac";
const BK_SHEET  = "Booking raw data";
const FC_SHEET  = "Freecast raw data";
const KOL_SHEET = "KOL-KOC Profile raw data";
const BK_CACHE  = "arko_booking_v1";
const BK_TTL    = 300;

function doGet(e) {
  return HtmlService.createTemplateFromFile("Index").evaluate()
    .setTitle("Arkopharma — TikTok Booking")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}
function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }

// ── Helpers ────────────────────────────────────────────────
function pNum_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, '')); return isNaN(n) ? 0 : n;
}

function pDate_(v) {
  if (!v) return null;
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), 1);
  const d = new Date(v); if (isNaN(d.getTime())) return null;
  return new Date(d.getFullYear(), d.getMonth(), 1);
}

function fMonth_(d) {
  if (!d) return null;
  return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
}

function parseFollowers_(v) {
  if (!v) return 0;
  if (typeof v === 'number') return isNaN(v) ? 0 : v;
  const s = String(v).trim();
  const m = s.match(/^([\d.]+)\s*([KMB]?)$/i);
  if (!m) return 0;
  const n = parseFloat(m[1]);
  const mult = { K: 1000, M: 1000000, B: 1000000000 }[(m[2] || '').toUpperCase()] || 1;
  return Math.round(n * mult);
}

// ── v1.2: Previous Period Helper ───────────────────────────
// Tính period liền trước có cùng độ dài với current period.
// Ví dụ: current 2025-10 → 2025-12 (3 tháng)
//         → prev   2025-07 → 2025-09 (3 tháng)
function getPrevPeriod_(startMonth, endMonth) {
  if (!startMonth || !endMonth) return null;
  function parse(m) { const p = m.split('-'); return parseInt(p[0]) * 12 + parseInt(p[1]); }
  function toStr(n) {
    const y = Math.floor((n - 1) / 12);
    const mo = ((n - 1) % 12) + 1;
    return y + '-' + String(mo).padStart(2, '0');
  }
  const sn = parse(startMonth), en = parse(endMonth), span = en - sn + 1;
  return {
    prevStart : toStr(sn - span),
    prevEnd   : toStr(sn - 1),
    label     : toStr(sn - span) + ' → ' + toStr(sn - 1)
  };
}

// ── v1.2: Booking KPI Calculator (reusable) ────────────────
function calcBkKpis_(rows) {
  const isBooked  = r => r['Status Liên hệ'] === 'Chốt Booking' || r['Status Liên hệ'] === 'FINISH';
  const hasSent   = r => ['Đã gửi Sample','Đang vận chuyển','Đã nhận'].includes(r['Tình trạng nhận SP']);
  const hasRecvd  = r => r['Tình trạng nhận SP'] === 'Đã nhận';
  const hasPosted = r => r['Content status'] === 'Đã đăng' || (r['Link post Video'] && String(r['Link post Video']).startsWith('http'));
  const total           = rows.length;
  const totalBooked     = rows.filter(isBooked).length;
  const totalSent       = rows.filter(hasSent).length;
  const totalReceived   = rows.filter(hasRecvd).length;
  const totalPosted     = rows.filter(hasPosted).length;
  const totalCastBudget = rows.reduce((s, r) => s + pNum_(r['TOTAL CAST (VNĐ)']), 0);
  const rowsWithCast    = rows.filter(r => pNum_(r['TOTAL CAST (VNĐ)']) > 0).length;
  const avgCast         = rowsWithCast > 0 ? totalCastBudget / rowsWithCast : 0;
  const bookingRate     = total > 0 ? totalBooked / total * 100 : 0;
  const deliveryRate    = totalBooked > 0 ? totalSent / totalBooked * 100 : 0;
  const postingRate     = totalReceived > 0 ? totalPosted / totalReceived * 100 : 0;
  return { total, totalBooked, totalSent, totalReceived, totalPosted,
           totalCastBudget, avgCast, rowsWithCast, bookingRate, deliveryRate, postingRate };
}

// ── v1.2: Freecast KPI Calculator (reusable) ──────────────
function calcFcKpis_(rows) {
  const total         = rows.length;
  const totalPosted   = rows.filter(r => r['Content status'] === 'Đã đăng').length;
  const totalNotPost  = rows.filter(r => r['Content status'] === 'Chưa đăng').length;
  const totalReceived = rows.filter(r => r['Tình trạng nhận SP'] === 'Đã nhận').length;
  const totalTransit  = rows.filter(r => r['Tình trạng nhận SP'] === 'Đang vận chuyển').length;
  const totalSent     = rows.filter(r => r['Tình trạng nhận SP']).length;
  const completionRate = total > 0 ? totalPosted / total * 100 : 0;
  const receiveRate    = totalTransit + totalReceived > 0 ? totalReceived / (totalTransit + totalReceived) * 100 : 0;
  const postRate       = totalReceived > 0 ? totalPosted / totalReceived * 100 : 0;
  return { total, totalPosted, totalNotPost, totalReceived, totalTransit, totalSent,
           completionRate, receiveRate, postRate };
}

// ── Cache & raw fetch ────────────────────────────────────────
function getRaw_(force) {
  const cache = CacheService.getScriptCache();
  const cKey = BK_CACHE + '_all';
  if (!force) {
    try {
      const meta = cache.get(cKey + '_meta');
      if (meta) {
        const { n } = JSON.parse(meta);
        const keys = Array.from({ length: n }, (_, i) => cKey + '_' + i);
        const all = cache.getAll(keys);
        if (Object.keys(all).length === n) return JSON.parse(keys.map(k => all[k]).join(''));
      }
    } catch (e) {}
  }
  const ss = SpreadsheetApp.openById(BK_SS_ID);
  const result = {};
  for (const sName of [BK_SHEET, FC_SHEET, KOL_SHEET]) {
    const sh = ss.getSheetByName(sName); if (!sh) continue;
    const vals = sh.getDataRange().getValues();
    const headers = vals[0].map(h => String(h).trim().replace(/\n/g, ''));
    const rows = [];
    for (let i = 1; i < vals.length; i++) {
      const r = {}; headers.forEach((h, j) => { r[h] = vals[i][j]; }); rows.push(r);
    }
    result[sName] = rows;
  }
  try {
    const json = JSON.stringify(result), CHUNK = 80000;
    const chunks = Math.ceil(json.length / CHUNK), parts = {};
    for (let i = 0; i < chunks; i++) parts[cKey + '_' + i] = json.substring(i * CHUNK, (i + 1) * CHUNK);
    cache.putAll(parts, BK_TTL);
    cache.put(cKey + '_meta', JSON.stringify({ n: chunks }), BK_TTL);
  } catch (e) {}
  return result;
}

// ── Booking Dashboard ─────────────────────────────────────────
function getBookingDashboard(params) {
  try {
    params = params || {};
    const raw = getRaw_(params.forceRefresh || false);
    let rows = raw[BK_SHEET] || [];

    // ── Date filter (by Tháng LH) ──
    const sd = params.startMonth ? pDate_(params.startMonth + '-01') : null;
    const ed = params.endMonth   ? pDate_(params.endMonth   + '-01') : null;
    if (sd || ed) {
      rows = rows.filter(r => {
        const d = pDate_(r['Tháng LH (MM-YYYY)']); if (!d) return true;
        if (sd && d < sd) return false;
        if (ed && d > ed) return false;
        return true;
      });
    }

    // ── Product category filter ──
    if (params.productCats && params.productCats.length > 0) {
      const s = new Set(params.productCats);
      rows = rows.filter(r => s.has(r['Product Category']));
    }

    // Thêm mới: 6 filter
    // 1. Tên sản phẩm
    if (params.productNames && params.productNames.length > 0) {
      const s = new Set(params.productNames);
      rows = rows.filter(r => s.has(r['Tên sản phẩm']));
    }

    // 2. Status Liên hệ
    if (params.contactStatuses && params.contactStatuses.length > 0) {
      const s = new Set(params.contactStatuses);
      rows = rows.filter(r => s.has(r['Status Liên hệ']));
    }

    // 3. Creator Tier
    if (params.tiers && params.tiers.length > 0) {
      const s = new Set(params.tiers);
      rows = rows.filter(r => s.has(r['Tier']));
    }

    // 4. Giới tính
    if (params.genders && params.genders.length > 0) {
      const s = new Set(params.genders);
      rows = rows.filter(r => s.has(r['Giới tính']));
    }

    // 5. City/Region
    if (params.cities && params.cities.length > 0) {
      const s = new Set(params.cities);
      rows = rows.filter(r => s.has(r['City/Region']));
    }

    // 6. Creator Category
    if (params.creatorCats && params.creatorCats.length > 0) {
      const s = new Set(params.creatorCats);
      rows = rows.filter(r => s.has(r['Category']));
    }

    // ── Current KPIs ──
    const kpis = calcBkKpis_(rows);
    const { total, totalBooked, totalSent, totalReceived, totalPosted } = kpis;

    // ── Local predicates (for pipeline / trend / approval sections) ──
    const isBooked  = r => r['Status Liên hệ'] === 'Chốt Booking' || r['Status Liên hệ'] === 'FINISH';
    const hasSent   = r => ['Đã gửi Sample','Đang vận chuyển','Đã nhận'].includes(r['Tình trạng nhận SP']);
    const hasRecvd  = r => r['Tình trạng nhận SP'] === 'Đã nhận';
    const hasPosted = r => r['Content status'] === 'Đã đăng' || (r['Link post Video'] && String(r['Link post Video']).startsWith('http'));

    // ── Pipeline stages ──
    const pipeline = [
      { stage: 'Tiếp cận',     count: total,         pct: 100,                                               color: '#60a5fa' },
      { stage: 'Chốt Booking', count: totalBooked,   pct: total>0?totalBooked/total*100:0,                   color: '#a78bfa' },
      { stage: 'Đã gửi hàng', count: totalSent,     pct: totalBooked>0?totalSent/totalBooked*100:0,         color: '#fbbf24' },
      { stage: 'Đã nhận hàng',count: totalReceived, pct: totalSent>0?totalReceived/totalSent*100:0,         color: '#34d399' },
      { stage: 'Đã đăng',     count: totalPosted,   pct: totalReceived>0?totalPosted/totalReceived*100:0,   color: '#e87040' },
    ];

    // ── Monthly trend ──
    const monthMap = {};
    rows.forEach(r => {
      const d = pDate_(r['Tháng LH (MM-YYYY)']); if (!d) return;
      const m = fMonth_(d);
      if (!monthMap[m]) monthMap[m] = { month: m, total: 0, booked: 0, cast: 0 };
      monthMap[m].total++;
      if (isBooked(r)) monthMap[m].booked++;
      monthMap[m].cast += pNum_(r['TOTAL CAST (VNĐ)']);
    });
    const monthlyTrend = Object.values(monthMap).sort((a, b) => a.month.localeCompare(b.month));

    // ── Tier breakdown ──
    const tierMap = {};
    rows.forEach(r => {
      const t = r['Tier'] || 'Unknown';
      if (!tierMap[t]) tierMap[t] = { tier: t, count: 0, booked: 0, cast: 0 };
      tierMap[t].count++;
      if (isBooked(r)) tierMap[t].booked++;
      tierMap[t].cast += pNum_(r['TOTAL CAST (VNĐ)']);
    });
    const TIER_ORDER = ['≥ 1M', '100K – 999K', '10K – 99K', '< 10K', 'Unknown'];
    const tierBreakdown = TIER_ORDER.filter(t => tierMap[t]).map(t => tierMap[t]);

    // ── Creator category ──
    const catMap = {};
    rows.forEach(r => {
      const c = r['Category'] || 'Unknown';
      if (!catMap[c]) catMap[c] = { category: c, count: 0, cast: 0 };
      catMap[c].count++;
      catMap[c].cast += pNum_(r['TOTAL CAST (VNĐ)']);
    });
    const categoryBreakdown = Object.values(catMap).sort((a, b) => b.count - a.count);

    // ── Product category breakdown ──
    const prodMap = {};
    rows.forEach(r => {
      const p = r['Product Category'] || 'Unknown';
      if (!prodMap[p]) prodMap[p] = { productCat: p, count: 0, booked: 0, cast: 0 };
      prodMap[p].count++;
      if (isBooked(r)) prodMap[p].booked++;
      prodMap[p].cast += pNum_(r['TOTAL CAST (VNĐ)']);
    });
    const productCatBreakdown = Object.values(prodMap)
      .filter(p => p.productCat !== 'Unknown')
      .sort((a, b) => b.count - a.count);

    // ── Gender ──
    const genderMap = {};
    rows.forEach(r => {
      const g = r['Giới tính'] || 'Unknown';
      genderMap[g] = (genderMap[g] || 0) + 1;
    });
    const genderBreakdown = Object.entries(genderMap).map(([g, c]) => ({ gender: g, count: c })).sort((a, b) => b.count - a.count);

    // ── City/Region ──
    const cityMap = {};
    rows.forEach(r => {
      const c = r['City/Region']; if (!c) return;
      cityMap[c] = (cityMap[c] || 0) + 1;
    });
    const cityBreakdown = Object.entries(cityMap).map(([c, n]) => ({ city: c, count: n })).sort((a, b) => b.count - a.count).slice(0, 12);

    // ── Approval flow ──
    const revuMap = {}, brandMap = {}, reviewerMap = {};
    rows.forEach(r => {
      if (r['Revu đề xuất'])      revuMap[r['Revu đề xuất']]           = (revuMap[r['Revu đề xuất']] || 0) + 1;
      if (r['Brand chọn'])        brandMap[r['Brand chọn']]             = (brandMap[r['Brand chọn']] || 0) + 1;
      if (r['Reviewer xác nhận']) reviewerMap[r['Reviewer xác nhận']]   = (reviewerMap[r['Reviewer xác nhận']] || 0) + 1;
    });
    const approvalFlow = {
      revu:     Object.entries(revuMap).map(([k,v])=>({label:k,count:v})),
      brand:    Object.entries(brandMap).map(([k,v])=>({label:k,count:v})),
      reviewer: Object.entries(reviewerMap).map(([k,v])=>({label:k,count:v}))
    };

    // ── Content type ──
    const ctMap = {};
    rows.forEach(r => {
      const v = r['Hình thức content'] || 'N/A';
      ctMap[v] = (ctMap[v] || 0) + 1;
    });
    const contentTypeBreakdown = Object.entries(ctMap).map(([t,c])=>({type:t,count:c})).filter(x=>x.type!=='N/A');

    // ── Product name (top 10) ──
    const prodNameMap = {};
    rows.forEach(r => {
      const p = r['Tên sản phẩm']; if (!p) return;
      if (!prodNameMap[p]) prodNameMap[p] = { product: p, count: 0, cast: 0 };
      prodNameMap[p].count++;
      prodNameMap[p].cast += pNum_(r['TOTAL CAST (VNĐ)']);
    });
    const productNameBreakdown = Object.values(prodNameMap).sort((a, b) => b.count - a.count).slice(0, 10);

    // ── KOC List ──
    const kocList = rows.map(r => ({
      handle:          r['KOL_ID (@handle)'] || '',
      nickname:        r['Nickname'] || '',
      profile:         r['Profile TikTok'] || '',
      followersRaw:    String(r['Followers'] || ''),
      followers:       parseFollowers_(r['Followers']),
      tier:            r['Tier'] || '',
      category:        r['Category'] || '',
      gender:          r['Giới tính'] || '',
      city:            r['City/Region'] || '',
      monthLH:         fMonth_(pDate_(r['Tháng LH (MM-YYYY)'])) || '',
      monthBook:       fMonth_(pDate_(r['Tháng Book (MM-YYYY)'])) || '',
      status:          r['Status Liên hệ'] || '',
      productCat:      r['Product Category'] || '',
      product:         r['Tên sản phẩm'] || '',
      qty:             pNum_(r['Số lượng mẫu']),
      revuChoice:      r['Revu đề xuất'] || '',
      brandChoice:     r['Brand chọn'] || '',
      reviewerConfirm: r['Reviewer xác nhận'] || '',
      shippingStatus:  r['Tình trạng nhận SP'] || '',
      contentStatus:   r['Content status'] || '',
      contentType:     r['Hình thức content'] || '',
      cast:            pNum_(r['TOTAL CAST (VNĐ)']),
      linkPost:        r['Link post Video'] || '',
    }));

    const allRows_           = raw[BK_SHEET] || [];
    const allMonths          = [...new Set(allRows_.map(r => fMonth_(pDate_(r['Tháng LH (MM-YYYY)']))).filter(Boolean))].sort();
    const allProdCats        = [...new Set(allRows_.map(r => r['Product Category']).filter(Boolean))].sort();
    const allProductNames    = [...new Set(allRows_.map(r => r['Tên sản phẩm']).filter(Boolean))].sort();
    const allContactStatuses = [...new Set(allRows_.map(r => r['Status Liên hệ']).filter(Boolean))].sort();
    const allTiers_          = ['≥ 1M','100K – 999K','10K – 99K','< 10K'].filter(t => allRows_.some(r => r['Tier'] === t));
    const allGenders_        = [...new Set(allRows_.map(r => r['Giới tính']).filter(Boolean))].sort();
    const allCities_         = [...new Set(allRows_.map(r => r['City/Region']).filter(Boolean))].sort();
    const allCreatorCats_    = [...new Set(allRows_.map(r => r['Category']).filter(Boolean))].sort();

    // ── v1.5: Previous Period ───────────────────────────────
    let prevKpis = null, prevPipelineCounts = null, prevMonthlyTrend = null, prevLabel = null;
    let prevTierCounts = null, prevCatCounts = null, prevProdCatData = null;
    let prevGenderCounts = null, prevCityCounts = null, prevProdNameCounts = null;

    if (params.startMonth && params.endMonth) {
      const prev = getPrevPeriod_(params.startMonth, params.endMonth);
      prevLabel = prev.label;
      const prevSd = pDate_(prev.prevStart + '-01');
      const prevEd = pDate_(prev.prevEnd   + '-01');
      const prevRows = (raw[BK_SHEET] || []).filter(r => {
        if (params.productCats && params.productCats.length > 0) {
          const s = new Set(params.productCats);
          if (!s.has(r['Product Category'])) return false;
        }
        const d = pDate_(r['Tháng LH (MM-YYYY)']); if (!d) return false;
        return d >= prevSd && d <= prevEd;
      });

      prevKpis = calcBkKpis_(prevRows);
      prevPipelineCounts = [
        prevRows.length,
        prevRows.filter(isBooked).length,
        prevRows.filter(hasSent).length,
        prevRows.filter(hasRecvd).length,
        prevRows.filter(hasPosted).length
      ];
      const prevMMap = {};
      prevRows.forEach(r => {
        const d = pDate_(r['Tháng LH (MM-YYYY)']); if (!d) return;
        const m = fMonth_(d);
        if (!prevMMap[m]) prevMMap[m] = { month: m, total: 0, booked: 0, cast: 0 };
        prevMMap[m].total++;
        if (isBooked(r)) prevMMap[m].booked++;
        prevMMap[m].cast += pNum_(r['TOTAL CAST (VNĐ)']);
      });
      prevMonthlyTrend = Object.values(prevMMap).sort((a, b) => a.month.localeCompare(b.month));

      // Tier: { tierName → count }
      prevTierCounts = {};
      prevRows.forEach(r => {
        const t = r['Tier'] || 'Unknown';
        prevTierCounts[t] = (prevTierCounts[t] || 0) + 1;
      });

      // Creator category: { catName → count }
      prevCatCounts = {};
      prevRows.forEach(r => {
        const c = r['Category'] || 'Unknown';
        prevCatCounts[c] = (prevCatCounts[c] || 0) + 1;
      });

      // Product category: { prodCat → { count, cast } }
      prevProdCatData = {};
      prevRows.forEach(r => {
        const p = r['Product Category'] || 'Unknown';
        if (!prevProdCatData[p]) prevProdCatData[p] = { count: 0, cast: 0 };
        prevProdCatData[p].count++;
        prevProdCatData[p].cast += pNum_(r['TOTAL CAST (VNĐ)']);
      });

      // Gender: { genderName → count }
      prevGenderCounts = {};
      prevRows.forEach(r => {
        const g = r['Giới tính'] || 'Unknown';
        prevGenderCounts[g] = (prevGenderCounts[g] || 0) + 1;
      });

      // City: { cityName → count }
      prevCityCounts = {};
      prevRows.forEach(r => {
        const c = r['City/Region']; if (!c) return;
        prevCityCounts[c] = (prevCityCounts[c] || 0) + 1;
      });

      // Product name top 10: { productName → count }
      prevProdNameCounts = {};
      prevRows.forEach(r => {
        const p = r['Tên sản phẩm']; if (!p) return;
        prevProdNameCounts[p] = (prevProdNameCounts[p] || 0) + 1;
      });
    }

    return {
      ok: true,
      meta: { months: allMonths, productCats: allProdCats, productNames: allProductNames, contactStatuses: allContactStatuses, tiers: allTiers_, genders: allGenders_, cities: allCities_, creatorCats: allCreatorCats_ },
      kpis, prevKpis, prevPipelineCounts, prevMonthlyTrend, prevLabel,
      prevTierCounts, prevCatCounts, prevProdCatData,
      prevGenderCounts, prevCityCounts, prevProdNameCounts,
      pipeline, monthlyTrend, tierBreakdown, categoryBreakdown, productCatBreakdown,
      genderBreakdown, cityBreakdown, approvalFlow, contentTypeBreakdown,
      productNameBreakdown, kocList
    };
  } catch (err) {
    Logger.log('ERROR booking: ' + err.message + '\n' + err.stack);
    return { ok: false, error: err.message };
  }
}

// ── Freecast Dashboard ─────────────────────────────────────────
function getFreecastDashboard(params) {
  try {
    params = params || {};
    const raw = getRaw_(params.forceRefresh || false);
    let rows = raw[FC_SHEET] || [];

    const sd = params.startMonth ? pDate_(params.startMonth + '-01') : null;
    const ed = params.endMonth   ? pDate_(params.endMonth   + '-01') : null;
    if (sd || ed) {
      rows = rows.filter(r => {
        const d = pDate_(r['Tháng (MM-YYYY)']); if (!d) return true;
        if (sd && d < sd) return false;
        if (ed && d > ed) return false;
        return true;
      });
    }

    if (params.productCats && params.productCats.length > 0) {
      const s = new Set(params.productCats);
      rows = rows.filter(r => s.has(r['Product Category']));
    }

    // ── Current KPIs ──
    const kpis = calcFcKpis_(rows);
    const { total, totalPosted, totalNotPost, totalReceived, totalTransit, totalSent } = kpis;

    // ── Pipeline ──
    const pipeline = [
      { stage: 'Tổng danh sách',   count: total,         pct: 100,                                           color: '#60a5fa' },
      { stage: 'Đã gửi hàng',     count: totalSent,     pct: total>0?totalSent/total*100:0,                 color: '#fbbf24' },
      { stage: 'Đang vận chuyển', count: totalTransit,  pct: totalSent>0?totalTransit/totalSent*100:0,      color: '#f472b6' },
      { stage: 'Đã nhận hàng',    count: totalReceived, pct: totalSent>0?totalReceived/totalSent*100:0,     color: '#34d399' },
      { stage: 'Đã đăng',         count: totalPosted,   pct: totalReceived>0?totalPosted/totalReceived*100:0, color: '#e87040' },
    ];

    // ── Monthly trend ──
    const monthMap = {};
    rows.forEach(r => {
      const d = pDate_(r['Tháng (MM-YYYY)']); if (!d) return;
      const m = fMonth_(d);
      if (!monthMap[m]) monthMap[m] = { month: m, total: 0, posted: 0, received: 0, transit: 0 };
      monthMap[m].total++;
      if (r['Content status'] === 'Đã đăng') monthMap[m].posted++;
      if (r['Tình trạng nhận SP'] === 'Đã nhận') monthMap[m].received++;
      if (r['Tình trạng nhận SP'] === 'Đang vận chuyển') monthMap[m].transit++;
    });
    const monthlyTrend = Object.values(monthMap).sort((a, b) => a.month.localeCompare(b.month));

    // ── Source ──
    const sourceMap = {};
    rows.forEach(r => {
      const s = r['Source'] || 'Unknown';
      sourceMap[s] = (sourceMap[s] || 0) + 1;
    });
    const sourceBreakdown = Object.entries(sourceMap).map(([k,v])=>({source:k,count:v})).sort((a,b)=>b.count-a.count);

    // ── Tier ──
    const tierMap = {};
    rows.forEach(r => {
      const t = r['Tier'] || 'Unknown';
      if (!tierMap[t]) tierMap[t] = { tier: t, count: 0, posted: 0 };
      tierMap[t].count++;
      if (r['Content status'] === 'Đã đăng') tierMap[t].posted++;
    });
    const TIER_ORDER = ['≥ 1M', '100K – 999K', '10K – 99K', '< 10K', 'Unknown'];
    const tierBreakdown = TIER_ORDER.filter(t => tierMap[t]).map(t => tierMap[t]);

    // ── Category ──
    const catMap = {};
    rows.forEach(r => {
      const c = r['Category'] || 'Unknown';
      if (!catMap[c]) catMap[c] = { category: c, count: 0, posted: 0 };
      catMap[c].count++;
      if (r['Content status'] === 'Đã đăng') catMap[c].posted++;
    });
    const categoryBreakdown = Object.values(catMap).sort((a, b) => b.count - a.count);

    // ── Product category ──
    const prodMap = {};
    rows.forEach(r => {
      const p = r['Product Category'] || 'Unknown';
      if (!prodMap[p]) prodMap[p] = { productCat: p, count: 0, posted: 0 };
      prodMap[p].count++;
      if (r['Content status'] === 'Đã đăng') prodMap[p].posted++;
    });
    const productCatBreakdown = Object.values(prodMap).filter(p=>p.productCat!=='Unknown').sort((a,b)=>b.count-a.count);

    // ── Gender ──
    const genderMap = {};
    rows.forEach(r => {
      const g = r['Giới tính'] || 'Unknown';
      genderMap[g] = (genderMap[g] || 0) + 1;
    });
    const genderBreakdown = Object.entries(genderMap).map(([g,c])=>({gender:g,count:c})).sort((a,b)=>b.count-a.count);

    // ── Product name ──
    const prodNameMap = {};
    rows.forEach(r => {
      const p = r['Tên sản phẩm']; if (!p) return;
      if (!prodNameMap[p]) prodNameMap[p] = { product: p, count: 0, posted: 0 };
      prodNameMap[p].count++;
      if (r['Content status'] === 'Đã đăng') prodNameMap[p].posted++;
    });
    const productNameBreakdown = Object.values(prodNameMap).sort((a,b)=>b.count-a.count).slice(0,10);

    // ── Content type ──
    const ctMap = {};
    rows.forEach(r => {
      const v = r['Hình thức content'] || 'N/A';
      ctMap[v] = (ctMap[v] || 0) + 1;
    });
    const contentTypeBreakdown = Object.entries(ctMap).map(([t,c])=>({type:t,count:c})).filter(x=>x.type!=='N/A');

    // ── Creator list ──
    const creatorList = rows.map(r => ({
      handle:         r['KOL_ID (@handle)'] || '',
      nickname:       r['Nickname'] || '',
      profile:        r['Profile TikTok'] || '',
      followersRaw:   String(r['Followers'] || ''),
      followers:      parseFollowers_(r['Followers']),
      tier:           r['Tier'] || '',
      category:       r['Category'] || '',
      gender:         r['Giới tính'] || '',
      city:           r['City/Region'] || '',
      month:          fMonth_(pDate_(r['Tháng (MM-YYYY)'])) || '',
      source:         r['Source'] || '',
      productCat:     r['Product Category'] || '',
      product:        r['Tên sản phẩm'] || '',
      qty:            pNum_(r['Số lượng mẫu']),
      shippingStatus: r['Tình trạng nhận SP'] || '',
      contentStatus:  r['Content status'] || '',
      contentType:    r['Hình thức content'] || '',
      linkPost:       r['Link post Video'] || '',
    }));

    const allRows_    = raw[FC_SHEET] || [];
    const allMonths   = [...new Set(allRows_.map(r => fMonth_(pDate_(r['Tháng (MM-YYYY)']))).filter(Boolean))].sort();
    const allProdCats = [...new Set(allRows_.map(r => r['Product Category']).filter(Boolean))].sort();

    // ── v1.5: Previous Period ───────────────────────────────
    let prevKpis = null, prevPipelineCounts = null, prevMonthlyTrend = null, prevLabel = null;
    let prevTierCounts = null, prevCatCounts = null, prevProdCatData = null;
    let prevGenderCounts = null, prevProdNameCounts = null, prevSourceCounts = null;

    if (params.startMonth && params.endMonth) {
      const prev = getPrevPeriod_(params.startMonth, params.endMonth);
      prevLabel = prev.label;
      const prevSd = pDate_(prev.prevStart + '-01');
      const prevEd = pDate_(prev.prevEnd   + '-01');
      const prevRows = (raw[FC_SHEET] || []).filter(r => {
        if (params.productCats && params.productCats.length > 0) {
          const s = new Set(params.productCats);
          if (!s.has(r['Product Category'])) return false;
        }
        const d = pDate_(r['Tháng (MM-YYYY)']); if (!d) return false;
        return d >= prevSd && d <= prevEd;
      });

      prevKpis = calcFcKpis_(prevRows);
      prevPipelineCounts = [
        prevRows.length,
        prevRows.filter(r => r['Tình trạng nhận SP']).length,
        prevRows.filter(r => r['Tình trạng nhận SP'] === 'Đang vận chuyển').length,
        prevRows.filter(r => r['Tình trạng nhận SP'] === 'Đã nhận').length,
        prevRows.filter(r => r['Content status'] === 'Đã đăng').length
      ];
      const prevMMap = {};
      prevRows.forEach(r => {
        const d = pDate_(r['Tháng (MM-YYYY)']); if (!d) return;
        const m = fMonth_(d);
        if (!prevMMap[m]) prevMMap[m] = { month: m, total: 0, posted: 0, received: 0, transit: 0 };
        prevMMap[m].total++;
        if (r['Content status'] === 'Đã đăng') prevMMap[m].posted++;
        if (r['Tình trạng nhận SP'] === 'Đã nhận') prevMMap[m].received++;
        if (r['Tình trạng nhận SP'] === 'Đang vận chuyển') prevMMap[m].transit++;
      });
      prevMonthlyTrend = Object.values(prevMMap).sort((a, b) => a.month.localeCompare(b.month));

      // Source: { sourceName → count }
      prevSourceCounts = {};
      prevRows.forEach(r => {
        const s = r['Source'] || 'Unknown';
        prevSourceCounts[s] = (prevSourceCounts[s] || 0) + 1;
      });

      // Tier: { tierName → count }
      prevTierCounts = {};
      prevRows.forEach(r => {
        const t = r['Tier'] || 'Unknown';
        prevTierCounts[t] = (prevTierCounts[t] || 0) + 1;
      });

      // Creator category: { catName → count }
      prevCatCounts = {};
      prevRows.forEach(r => {
        const c = r['Category'] || 'Unknown';
        prevCatCounts[c] = (prevCatCounts[c] || 0) + 1;
      });

      // Product category: { prodCat → { count } }
      prevProdCatData = {};
      prevRows.forEach(r => {
        const p = r['Product Category'] || 'Unknown';
        if (!prevProdCatData[p]) prevProdCatData[p] = { count: 0 };
        prevProdCatData[p].count++;
      });

      // Gender: { genderName → count }
      prevGenderCounts = {};
      prevRows.forEach(r => {
        const g = r['Giới tính'] || 'Unknown';
        prevGenderCounts[g] = (prevGenderCounts[g] || 0) + 1;
      });

      // Product name: { productName → count }
      prevProdNameCounts = {};
      prevRows.forEach(r => {
        const p = r['Tên sản phẩm']; if (!p) return;
        prevProdNameCounts[p] = (prevProdNameCounts[p] || 0) + 1;
      });
    }

    return {
      ok: true,
      meta: { months: allMonths, productCats: allProdCats },
      kpis, prevKpis, prevPipelineCounts, prevMonthlyTrend, prevLabel,
      prevTierCounts, prevCatCounts, prevProdCatData,
      prevGenderCounts, prevProdNameCounts, prevSourceCounts,
      pipeline, monthlyTrend, sourceBreakdown, tierBreakdown, categoryBreakdown,
      productCatBreakdown, genderBreakdown, contentTypeBreakdown, productNameBreakdown,
      creatorList
    };
  } catch (err) {
    Logger.log('ERROR freecast: ' + err.message + '\n' + err.stack);
    return { ok: false, error: err.message };
  }
}
