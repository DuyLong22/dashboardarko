/**
 * ARKOPHARMA STOCK TRACKING DASHBOARD - BACKEND
 * Google Apps Script Backend for Stock & Sales Dashboard
 */

// Cache configuration
const CACHE_DURATION = 5 * 60 * 1000; // 5 minutes
var dataCache = null;

// Sheet names
const SHEET_NAMES = {
  DIM_DATE: 'Dim_Date',
  DIM_PRODUCT: 'Dim_Product',
  SALES: 'AP_Ecom_Số lượng bán (Merged)',
  INVENTORY: 'AP_Kho_Tồn cuối'
};

// Column mappings
const COLS = {
  // Dim_Product
  PRODUCT_SKU: 0,          // Column A: item_sku_sync
  PRODUCT_NAME: 1,         // Column B: item_name_1
  
  // AP_Ecom_Số lượng bán (Merged)
  SALES_CHANNEL: 0,        // Column A: Channel
  SALES_STATUS: 1,         // Column B: order_status
  SALES_DATE: 2,           // Column C: Date2 (dd/mm/yyyy)
  SALES_SKU: 3,            // Column D: item_sku_sync
  SALES_ITEM_NAME: 4,      // Column E: item_name_1
  SALES_QUANTITY: 5,       // Column F: Quantity_1
  SALES_CITY: 6,           // Column G: Thành phố
  SALES_DISTRICT: 7,       // Column H: Quận
  
  // AP_Kho_Tồn cuối
  INV_SKU: 0,              // Column A: Mã hàng
  INV_NAME: 1,             // Column B: Tên hàng
  INV_ENDING_STOCK: 9,     // Column J: Tồn cuối (index 9 = column J)
  INV_VALUE: 10            // Column K: Giá trị (index 10 = column K)
};

/**
 * Serve the web app
 */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Arkopharma Stock Tracking')
    .setFaviconUrl('https://theme.hstatic.net/200000563687/1000988009/14/logo.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Include helper for modular HTML files
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Get filter options (products, channels, statuses)
 */
function getFilterOptions() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Get unique products from Dim_Product
    const productSheet = ss.getSheetByName(SHEET_NAMES.DIM_PRODUCT);
    const productData = productSheet.getDataRange().getValues();
    const products = productData.slice(1)
      .filter(row => row[COLS.PRODUCT_SKU] && row[COLS.PRODUCT_NAME])
      .map(row => ({
        sku: row[COLS.PRODUCT_SKU],
        name: row[COLS.PRODUCT_NAME]
      }))
      .sort((a, b) => a.name.localeCompare(b.name, 'vi'));
    
    // Get unique channels and statuses from Sales sheet
    const salesSheet = ss.getSheetByName(SHEET_NAMES.SALES);
    const salesData = salesSheet.getDataRange().getValues();
    const channelSet = new Set();
    const statusSet = new Set();
    
    salesData.slice(1).forEach(row => {
      if (row[COLS.SALES_CHANNEL]) channelSet.add(row[COLS.SALES_CHANNEL]);
      if (row[COLS.SALES_STATUS]) statusSet.add(row[COLS.SALES_STATUS]);
    });
    
    return JSON.stringify({
      status: 'success',
      products: products,
      channels: Array.from(channelSet).sort(),
      orderStatuses: Array.from(statusSet).sort()
    });
  } catch (error) {
    Logger.log('getFilterOptions ERROR: ' + error.toString());
    return JSON.stringify({ status: 'error', message: error.toString() });
  }
}

/**
 * Get dashboard data based on filters
 * @param {Object} filters - { startDate, endDate, products, orderStatuses }
 */
function getDashboardData(filters) {
  try {
    const startTime = new Date().getTime();
    Logger.log('[PERF] getDashboardData START');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // Read all sheets
    const salesData = readSheetData(ss, SHEET_NAMES.SALES);
    const inventoryData = readSheetData(ss, SHEET_NAMES.INVENTORY);
    const productsData = readSheetData(ss, SHEET_NAMES.DIM_PRODUCT);
    const datesData = readSheetData(ss, SHEET_NAMES.DIM_DATE);
    
    // Parse filters
    const startDate = parseDate(filters.startDate);
    const endDate = parseDate(filters.endDate);
    const selectedProducts = new Set(filters.products || []);
    const selectedStatuses = new Set(filters.orderStatuses || []);
    const allProducts = selectedProducts.size === 0;
    const allStatuses = selectedStatuses.size === 0;
    
    // Determine Previous Year dates
    let startDatePY = null;
    let endDatePY = null;
    if (startDate && endDate) {
        startDatePY = new Date(startDate);
        startDatePY.setFullYear(startDate.getFullYear() - 1);
        endDatePY = new Date(endDate);
        endDatePY.setFullYear(endDate.getFullYear() - 1);
    }

    // Create SKU lookup for products
    const productMap = createProductMap(productsData);
    
    // Aggregate Current Year (CY) Data
    const aggregated = aggregateSalesData(
      salesData, startDate, endDate, selectedProducts, selectedStatuses, allProducts, allStatuses
    );
    
    // Aggregate Previous Year (PY) Data
    const aggregatedPY = aggregateSalesData(
      salesData, startDatePY, endDatePY, selectedProducts, selectedStatuses, allProducts, allStatuses
    );

    // Aggregate Inventory
    const inventoryAgg = aggregateInventory(inventoryData);

    // Calculate Sparklines (Last 30 Days trend based on EndDate or Today)
    const sparklineEndDate = endDate || new Date();
    const sparklineStartDate = new Date(sparklineEndDate);
    sparklineStartDate.setDate(sparklineEndDate.getDate() - 30);
    
    const sparklineData = generateSparklineData(
        salesData, sparklineStartDate, sparklineEndDate, selectedProducts, selectedStatuses, allProducts, allStatuses
    );
    
    // Calculate KPIs with Comparison
    const kpis = calculateKPIs(aggregated, aggregatedPY, inventoryAgg, sparklineData);
    
    // Generate chart data
    const charts = generateChartData(aggregated, aggregatedPY, salesData, datesData, startDate, endDate, inventoryAgg);
    
    // Generate detail table
    const detailTable = generateDetailTable(
      productsData, 
      aggregated, 
      inventoryAgg,
      startDate,
      endDate
    );
    
    const elapsed = new Date().getTime() - startTime;
    Logger.log(`[PERF] getDashboardData COMPLETED in ${elapsed}ms`);
    
    return JSON.stringify({
      status: 'success',
      kpis: kpis,
      charts: charts,
      detailTable: detailTable,
      serverTimeMs: elapsed
    });
    
  } catch (error) {
    Logger.log('getDashboardData ERROR: ' + error.stack);
    return JSON.stringify({ status: 'error', message: error.toString() });
  }
}

/**
 * Read sheet data
 */
function readSheetData(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Sheet "${sheetName}" not found`);
  }
  return sheet.getDataRange().getValues();
}

/**
 * Parse date from dd/mm/yyyy format
 */
function parseDate(dateStr) {
  if (!dateStr) return null;
  
  // If it's already a Date object (from getValues), return it
  if (dateStr instanceof Date) {
    return dateStr;
  }
  
  // If it's a string, parse it
  if (typeof dateStr === 'string') {
    const parts = dateStr.split('/');
    if (parts.length !== 3) return null;
    return new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
  }
  
  return null;
}

/**
 * Format date to dd/mm/yyyy
 */
function formatDate(date) {
  const day = String(date.getDate()).padStart(2, '0');
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const year = date.getFullYear();
  return `${day}/${month}/${year}`;
}

/**
 * Create product SKU lookup map
 */
function createProductMap(productsData) {
  const map = {};
  productsData.slice(1).forEach(row => {
    const sku = row[COLS.PRODUCT_SKU];
    const name = row[COLS.PRODUCT_NAME];
    if (sku) {
      map[sku] = { sku, name };
    }
  });
  return map;
}

/**
 * Aggregate sales data
 */
function aggregateSalesData(salesData, startDate, endDate, selectedProducts, selectedStatuses, allProducts, allStatuses) {
  const result = {
    totalQuantity: 0,
    canceledQuantity: 0,
    byProduct: {},
    byChannel: {},
    byDate: {},
    byCity: {},
    byDistrict: {}
  };
  
  salesData.slice(1).forEach(row => {
    // Parse date
    const dateStr = row[COLS.SALES_DATE];
    const date = parseDate(dateStr);
    
    // Date filter (skip if All Time / null dates)
    if (startDate && endDate) {
       if (!date || date < startDate || date > endDate) return;
    } else {
       // If no filter, just ensure date exists/valid if needed, or skip validation 
       if (!date) return; 
    }
    
    // Filter by product
    const sku = row[COLS.SALES_SKU];
    if (!allProducts && !selectedProducts.has(sku)) return;
    
    // Filter by status
    const status = row[COLS.SALES_STATUS];
    if (!allStatuses && !selectedStatuses.has(status)) return;
    
    // Get values
    const quantity = parseFloat(row[COLS.SALES_QUANTITY]) || 0;
    const channel = row[COLS.SALES_CHANNEL] || 'Unknown';
    const itemName = row[COLS.SALES_ITEM_NAME] || 'Unknown';
    const city = row[COLS.SALES_CITY] || 'Unknown';
    const district = row[COLS.SALES_DISTRICT] || 'Unknown';
    
    // Aggregate total
    result.totalQuantity += quantity;
    
    // Track canceled
    if (status === 'CANCELLED') {
      result.canceledQuantity += quantity;
    }
    
    // By product
    if (!result.byProduct[sku]) {
      result.byProduct[sku] = { sku, name: itemName, quantity: 0, canceled: 0 };
    }
    result.byProduct[sku].quantity += quantity;
    if (status === 'CANCELLED') {
      result.byProduct[sku].canceled += quantity;
    }
    
    // By channel
    if (!result.byChannel[channel]) {
      result.byChannel[channel] = 0;
    }
    result.byChannel[channel] += quantity;
    
    // By date
    const dateKey = formatDate(date);
    if (!result.byDate[dateKey]) {
      result.byDate[dateKey] = 0;
    }
    result.byDate[dateKey] += quantity;
    
    // By city
    if (!result.byCity[city]) {
      result.byCity[city] = 0;
    }
    result.byCity[city] += quantity;
    
    // By district (nested under city)
    if (!result.byDistrict[city]) {
      result.byDistrict[city] = {};
    }
    if (!result.byDistrict[city][district]) {
      result.byDistrict[city][district] = 0;
    }
    result.byDistrict[city][district] += quantity;
  });
  
  return result;
}

/**
 * Aggregate inventory data
 */
function aggregateInventory(inventoryData) {
  const result = {
    totalStock: 0,
    totalValue: 0,
    byProduct: {}
  };
  
  inventoryData.slice(1).forEach(row => {
    const sku = row[COLS.INV_SKU];
    const name = row[COLS.INV_NAME];
    const stock = parseFloat(row[COLS.INV_ENDING_STOCK]) || 0;
    const value = parseFloat(row[COLS.INV_VALUE]) || 0;
    
    if (!sku) return;
    
    result.totalStock += stock;
    result.totalValue += value;
    
    result.byProduct[sku] = {
      sku,
      name,
      stock,
      value
    };
  });
  
  return result;
}

/**
 * Calculate KPIs with Comparison
 */
function calculateKPIs(salesAgg, salesAggPY, inventoryAgg, sparklineData) {
  // Current Period
  const kpiCancelRate = salesAgg.totalQuantity > 0 
    ? (salesAgg.canceledQuantity / salesAgg.totalQuantity) * 100 
    : 0;
  
  // Previous Period
  const kpiCancelRatePY = salesAggPY.totalQuantity > 0 
    ? (salesAggPY.canceledQuantity / salesAggPY.totalQuantity) * 100 
    : 0;

  return {
    currentStock: { 
        value: inventoryAgg.totalStock, 
        prev: null, 
        trend: 0,
        sparkline: sparklineData.history // No history, use constant or handle in FE
    },
    currentStockValue: { 
        value: inventoryAgg.totalValue, 
        prev: null, 
        trend: 0,
        sparkline: sparklineData.history 
    },
    totalSales: { 
        value: salesAgg.totalQuantity, 
        prev: salesAggPY.totalQuantity, 
        trend: calculateTrend(salesAgg.totalQuantity, salesAggPY.totalQuantity),
        sparkline: sparklineData.sales 
    },
    totalCanceled: { 
        value: salesAgg.canceledQuantity, 
        prev: salesAggPY.canceledQuantity, 
        trend: calculateTrend(salesAgg.canceledQuantity, salesAggPY.canceledQuantity),
        sparkline: sparklineData.canceled 
    },
    cancelRate: { 
        value: kpiCancelRate, 
        prev: kpiCancelRatePY, 
        trend: kpiCancelRate - kpiCancelRatePY, // Point difference for rates
        isRate: true,
        sparkline: sparklineData.cancelRate 
    }
  };
}

/**
 * Calculate Trend Percentage or Difference
 */
function calculateTrend(current, previous) {
    if (!previous || previous === 0) return 100; // Treated as 100% growth if prev is 0
    return ((current - previous) / previous) * 100;
}

/**
 * Generate Sparkline Data (Last 30 Days)
 */
function generateSparklineData(salesData, startDate, endDate, selectedProducts, selectedStatuses, allProducts, allStatuses) {
    // Reuse aggregation logic but for daily breakdown in the sparkline window
    const aggregated = aggregateSalesData(
        salesData, startDate, endDate, selectedProducts, selectedStatuses, allProducts, allStatuses
    );
    
    // Fill gaps for last 30 days
    const dailySales = [];
    const dailyCanceled = [];
    const dailyCancelRate = [];
    
    let currentDate = new Date(startDate);
    while (currentDate <= endDate) {
        const dateKey = formatDate(currentDate);
        // Find quantity for this date
        // Note: aggregateSalesData byDate returns total quantity. 
        // We need canceled quantity by date too. 
        // But aggregateSalesData only returns byDate total.
        // We need to modify aggregateSalesData or Extract it here.
        // For efficiency, let's extract directly here since we need Multi-Metric Daily.
        
        let daySales = 0;
        let dayCanceled = 0;
        
        // This is inefficient O(N*30). Better to iterate data once.
        // Let's rely on aggregated.byDate if it suffices, but we need Canceled count by date.
        // aggregated.byDate currently only stores Total Quantity.
        // We should update aggregateSalesData to store object { total, canceled } in byDate.
        
        currentDate.setDate(currentDate.getDate() + 1);
    }
    
    // RE-AGGREGATE with daily breakdown for sparklines
    const sparkMap = {};
    salesData.slice(1).forEach(row => {
        const dateStr = row[COLS.SALES_DATE];
        const date = parseDate(dateStr);
        if (!date || date < startDate || date > endDate) return;
        
        const sku = row[COLS.SALES_SKU];
        if (!allProducts && !selectedProducts.has(sku)) return;
        
        const status = row[COLS.SALES_STATUS];
        if (!allStatuses && !selectedStatuses.has(status)) return;
        
        const dateKey = formatDate(date);
        if (!sparkMap[dateKey]) sparkMap[dateKey] = { sales: 0, canceled: 0 };
        
        const quantity = parseFloat(row[COLS.SALES_QUANTITY]) || 0;
        sparkMap[dateKey].sales += quantity;
        if (status === 'CANCELLED') {
             sparkMap[dateKey].canceled += quantity;
        }
    });

    const dates = [];
    const sales = [];
    const canceled = [];
    const rates = [];
    
    let iterDate = new Date(startDate);
    while (iterDate <= endDate) {
        const key = formatDate(iterDate);
        const data = sparkMap[key] || { sales: 0, canceled: 0 };
        
        dates.push(key);
        sales.push(data.sales);
        canceled.push(data.canceled);
        rates.push(data.sales > 0 ? (data.canceled / data.sales) * 100 : 0);
        
        iterDate.setDate(iterDate.getDate() + 1);
    }

    return {
        sales: sales,
        canceled: canceled,
        cancelRate: rates,
        dates: dates,
        history: Array(30).fill(0) // flexible placeholder
    };
}

/**
 * Generate chart data
 */
function generateChartData(salesAgg, salesAggPY, salesData, datesData, startDate, endDate, inventoryAgg) {
  // 1. Sales over time (Combo Chart Data: Date, CY, PY)
  // We need to map PY dates to CY dates (Shift +1 Year)
  
  // Get gap-filled CY data
  const salesCY = generateSalesOvertimeData(salesAgg.byDate, startDate, endDate);
  
  // Get gap-filled PY data
  // Note: generateSalesOvertimeData relies on dates in salesAggPY.byDate
  // We need to infer the corresponding dates.
  
  // Better approach: Iterate the CY timeline, finding match in PY.
  // Assumption: Comparison is by Same Day of Month (e.g. 1st Jan vs 1st Jan).
  
  const salesOvertime = salesCY.map(point => {
      // Point date is "dd/mm/yyyy"
      const parts = point.date.split('/');
      const dateCY = new Date(parseInt(parts[2]), parseInt(parts[1]) - 1, parseInt(parts[0]));
      
      // Construct PY Date
      const datePY = new Date(dateCY);
      datePY.setFullYear(dateCY.getFullYear() - 1);
      const dateKeyPY = formatDate(datePY);
      
      const quantityPY = salesAggPY.byDate[dateKeyPY] || 0;
      
      return {
          date: point.date, // X-axis
          quantity: point.quantity, // CY (Bars)
          quantityPY: quantityPY // PY (Line)
      };
  });
  
  // 2. Top selling products
  const topProducts = Object.values(salesAgg.byProduct)
    .sort((a, b) => b.quantity - a.quantity)
    .slice(0, 10)
    .map(p => ({ name: p.name, quantity: p.quantity }));
  
  // 3. Channel distribution
  const channelDistribution = Object.keys(salesAgg.byChannel).map(channel => ({
    channel: channel,
    quantity: salesAgg.byChannel[channel]
  }));
  
  // 4. Top canceled products (Horizontal Bar)
  const topCanceled = Object.values(salesAgg.byProduct)
    .filter(p => p.canceled > 0)
    .sort((a, b) => b.canceled - a.canceled)
    .slice(0, 10)
    .map(p => ({ name: p.name, quantity: p.canceled }));
  
  // 5. Top cities
  const topCities = Object.keys(salesAgg.byCity)
    .map(city => ({ city: city, quantity: salesAgg.byCity[city] }))
    .sort((a, b) => b.quantity - a.quantity)
    .slice(0, 10);
    
  // 6. Top inventory products
  const topInventory = Object.values(inventoryAgg.byProduct)
    .sort((a, b) => b.stock - a.stock)
    .slice(0, 5) // Top 5
    .map(p => ({ name: p.name, quantity: p.stock }));
  
  // 7. Location detail (Pivot: City > District)
  const locationDetail = Object.keys(salesAgg.byCity)
    .map(city => ({
      city: city,
      quantity: salesAgg.byCity[city],
      districts: Object.keys(salesAgg.byDistrict[city] || {}).map(dist => ({
        district: dist,
        quantity: salesAgg.byDistrict[city][dist]
      })).sort((a, b) => b.quantity - a.quantity)
    }))
    .sort((a, b) => b.quantity - a.quantity);
  
  return {
    salesOvertime,
    topProducts,
    channelDistribution,
    topCanceled,
    topCities,
    topInventory,
    locationDetail
  };
}

/**
 * Generate sales overtime with date gap filling
 */
function generateSalesOvertimeData(salesByDate, startDate, endDate) {
  const result = [];
  const dateMap = {};
  const dates = Object.keys(salesByDate);

  // If no data and no date range, return empty
  if (dates.length === 0 && (!startDate || !endDate)) return [];

  dates.forEach(date => {
    dateMap[date] = salesByDate[date];
  });

  // Determine range
  let start, end;
  if (startDate && endDate) {
    start = new Date(startDate);
    end = new Date(endDate);
  } else {
    // Auto-detect from data
    if (dates.length === 0) return [];
    const sortedDates = dates.map(d => {
        const p = d.split('/');
        return new Date(p[2], p[1]-1, p[0]);
    }).sort((a,b) => a-b);
    start = sortedDates[0];
    end = sortedDates[sortedDates.length - 1];
  }

  // Fill gaps
  let currentDate = new Date(start);
  while (currentDate <= end) {
    const dateKey = formatDate(currentDate);
    result.push({
      date: dateKey,
      quantity: dateMap[dateKey] || 0
    });
    currentDate.setDate(currentDate.getDate() + 1);
  }
  
  return result;
}

/**
 * Generate detail table data
 */
function generateDetailTable(productsData, salesAgg, inventoryAgg, startDate, endDate) {
  let dayCount;
  
  if (startDate && endDate) {
      dayCount = Math.ceil((endDate - startDate) / (1000 * 60 * 60 * 24)) + 1;
  } else {
      // Estimate from sales data range
      const dates = Object.keys(salesAgg.byDate);
      if (dates.length > 0) {
          const sorted = dates.map(d => {
            const p = d.split('/');
            return new Date(p[2], p[1]-1, p[0]);
          }).sort((a,b) => a-b);
          const min = sorted[0];
          const max = sorted[sorted.length-1];
          dayCount = Math.ceil((max - min) / (1000 * 60 * 60 * 24)) + 1;
      } else {
          dayCount = 30; // Default fallback if no data
      }
  }
  const result = [];
  
  productsData.slice(1).forEach(row => {
    const sku = row[COLS.PRODUCT_SKU];
    const name = row[COLS.PRODUCT_NAME];
    
    if (!sku || !name) return;
    
    const salesInfo = salesAgg.byProduct[sku];
    const invInfo = inventoryAgg.byProduct[sku];
    
    const totalSales = salesInfo ? salesInfo.quantity : 0;
    const canceled = salesInfo ? salesInfo.canceled : 0; // Get canceled quantity
    const currentStock = invInfo ? invInfo.stock : 0;
    const avgDailySales = dayCount > 0 ? totalSales / dayCount : 0;
    const estimatedDays = avgDailySales > 0 ? currentStock / avgDailySales : 0;
    
    // Calculate Cancel Rate
    const cancelRate = totalSales > 0 ? (canceled / totalSales) * 100 : 0;
    
    result.push({
      sku: sku, // Add SKU
      productName: name,
      currentStock: currentStock,
      totalSales: totalSales,
      avgDailySales: parseFloat(avgDailySales.toFixed(2)),
      estimatedDays: parseFloat(estimatedDays.toFixed(1)),
      cancelRate: parseFloat(cancelRate.toFixed(2)) // Add to result
    });
  });
  
  return result.sort((a, b) => b.totalSales - a.totalSales);
}

/**
 * Format number with thousands separator
 */
function formatNumber(num) {
  return num.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}
