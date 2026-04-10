// ===== CẤU HÌNH =====
const CONFIG = {
  API_URL: 'https://apis.haravan.com/com/orders.json',
  ACCESS_TOKEN: 'E1049A51AC20748E058B55CF8E69F4E1387A5B21F45771E3E0D9A4F5B307B68D',
  PAGE_SIZE: 50, // Haravan max limit per page
  MAX_EXECUTION_TIME: 5 * 60 * 1000, // 5 minutes
  CHECKPOINT_INTERVAL: 50 // Save progress every 50 pages
};

// ===== ĐỊNH NGHĨA CÁC TRƯỜNG CÓ SẴN =====
const AVAILABLE_FIELDS = {
  'basic_info': {
    label: '📋 Basic Order Info',
    fields: [
      { key: 'id', label: 'Order ID', type: 'number' },
      { key: 'name', label: 'Order Name (e.g., #100020)', type: 'text' },
      { key: 'order_number', label: 'Order Number', type: 'text' },
      { key: 'created_at', label: 'Created At', type: 'datetime' },
      { key: 'updated_at', label: 'Updated At', type: 'datetime' }
    ]
  },
  
  'status': {
    label: '🔔 Status Fields',
    fields: [
      { key: 'financial_status', label: 'Financial Status', type: 'text' },
      { key: 'fulfillment_status', label: 'Fulfillment Status', type: 'text' },
      { key: 'confirmed_status', label: 'Confirmed Status', type: 'text' },
      { key: 'closed_status', label: 'Closed Status', type: 'text' },
      { key: 'cancelled_status', label: 'Cancelled Status', type: 'text' }
    ]
  },
  
  'pricing': {
    label: '💰 Pricing & Totals',
    fields: [
      { key: 'currency', label: 'Currency', type: 'text' },
      { key: 'total_price', label: 'Total Price', type: 'number' },
      { key: 'subtotal_price', label: 'Subtotal Price', type: 'number' },
      { key: 'total_discounts', label: 'Total Discounts', type: 'number' },
      { key: 'total_line_items_price', label: 'Total Line Items Price', type: 'number' },
      { key: 'total_tax', label: 'Total Tax', type: 'number' }
    ]
  },
  
  'customer': {
  label: '👤 Customer Info',
  fields: [
    { key: 'customer.id', label: 'Customer ID', type: 'number', nested: true },
    { key: 'user_id', label: 'User ID', type: 'number' },
    { key: 'customer.last_order_name', label: 'Last Order Name', type: 'text', nested: true }
  ]
},
  
  'shipping_address': {
    label: '📦 Shipping Address',
    fields: [
      { key: 'shipping_address.province', label: 'Province', type: 'text', nested: true },
      { key: 'shipping_address.district', label: 'District', type: 'text', nested: true },
      { key: 'shipping_address.ward', label: 'Ward', type: 'text', nested: true }
    ]
  },
  
  'line_items': {
    label: '🛍️ Line Items (Products)',
    fields: [
      { key: 'line_items_count', label: 'Total Items Count', type: 'calculated' },
      { key: 'line_items_titles', label: 'Product Titles', type: 'calculated' },
      { key: 'line_items_quantities', label: 'Quantities', type: 'calculated' }
    ]
  },
  
  'line_items': {
  label: '🛍️ Line Items (Products) - Each product becomes a separate row',
  fields: [
    { key: 'line_item.sku', label: 'SKU', type: 'text', nested: true },
    { key: 'line_item.title', label: 'Product Title', type: 'text', nested: true },
    { key: 'line_item.name', label: 'Product Name', type: 'text', nested: true },
    { key: 'line_item.variant_title', label: 'Variant Title', type: 'text', nested: true },
    { key: 'line_item.quantity', label: 'Quantity', type: 'number', nested: true },
    { key: 'line_item.price', label: 'Price', type: 'number', nested: true },
    { key: 'line_item.price_original', label: 'Original Price', type: 'number', nested: true },
    { key: 'line_item.image_src', label: 'Image URL', type: 'text', nested: true }
  ]
},
  
  'additional_info': {
    label: '📝 Additional Info',
    fields: [
      { key: 'tags', label: 'Tags', type: 'text' },
      { key: 'cancel_reason', label: 'Cancel Reason', type: 'text' },
      { key: 'number', label: 'Numeric ID', type: 'number' }
    ]
  },
  
  'detailed_address': {
    label: '📍 Detailed Address Fields',
    fields: [
      { key: 'shipping_address.address2', label: 'Address Line 2', type: 'text', nested: true },
      { key: 'shipping_address.province_code', label: 'Province Code', type: 'text', nested: true },
      { key: 'shipping_address.district_code', label: 'District Code', type: 'text', nested: true },
      { key: 'shipping_address.ward_code', label: 'Ward Code', type: 'text', nested: true },
      { key: 'shipping_address.country', label: 'Country', type: 'text', nested: true },
      { key: 'billing_address.province', label: 'Billing Province', type: 'text', nested: true },
      { key: 'billing_address.district', label: 'Billing District', type: 'text', nested: true }
    ]
  },
  
  'technical': {
    label: '⚙️ Technical Fields',
    fields: [
      { key: 'source_name', label: 'Source Name', type: 'text' },
      { key: 'gateway_code', label: 'Gateway Code', type: 'text' }
    ]
  }
};

// ===== ĐỊNH NGHĨA CÁC LỌC =====
const FILTER_OPTIONS = {
  'financial_status': {
    label: 'Financial Status',
    options: [
      { value: 'pending', label: 'Pending' },
      { value: 'paid', label: 'Paid' },
      { value: 'partially_paid', label: 'Partially Paid' },
      { value: 'refunded', label: 'Refunded' },
      { value: 'voided', label: 'Voided' },
      { value: 'partially_refunded', label: 'Partially Refunded' }
    ]
  },
 
  'fulfillment_status': {
    label: 'Fulfillment Status',
    options: [
      { value: 'unshipped', label: 'Unshipped' },
      { value: 'shipped', label: 'Shipped' },
      { value: 'partial', label: 'Partial' }
    ]
  },
 
  'status': {
    label: 'Order Status',
    type: 'radio', // Only one can be selected
    options: [
      { value: 'any', label: 'Any (All orders)' },
      { value: 'open', label: 'Open' },
      { value: 'closed', label: 'Closed' },
      { value: 'cancelled', label: 'Cancelled' }
    ],
    default: 'any'
  }
};

// ===== THỨ TỰ FIELDS MONG MUỐN =====
const DESIRED_FIELD_ORDER = [
  // Basic Order Info
  'id',
  'order_number',
  'created_at',
  'updated_at',
  
  // Status Fields
  'financial_status',
  'fulfillment_status',
  'confirmed_status',
  'closed_status',
  'cancelled_status',
  'cancel_reason',
  
  // Pricing & Totals
  'total_price',
  'subtotal_price',
  'total_discounts',
  'total_tax',
  'total_line_items_price',
  'currency',
  
  // Customer Info
  'customer.id',
  'user_id',
  'customer.last_order_name',
  
  // Shipping Address
  'shipping_address.country',
  'shipping_address.province',
  'shipping_address.district',
  'shipping_address.ward',
  
  
  // Line Items (Products)
  'line_item.sku',
  'line_item.title',
  'line_item.name',
  'line_item.variant_title',
  'line_item.quantity',
  'line_item.price',
  'line_item.price_original',
  'line_item.image_src',
  
  // Source & Tracking
  'source',
  'gateway',
  'gateway_code',
  'tags',
  'utm_source',
  'utm_medium',
  'utm_campaign'
];

// ===== HÀM HỖ TRỢ =====
// ===== MỞ SIDEBAR =====
function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('haravan-panel')
    .setTitle('Haravan Orders Sync')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

// ===== TẠO MENU =====
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Haravan Orders')
    .addItem('📥 Open Sync Panel', 'showSidebar')
    .addSeparator()
    .addItem('⚙️ Schedule Auto Sync', 'setupAutoSync')
    .addItem('� Manual Refresh Now', 'manualRefreshNow')
    .addItem('�📋 View Active Schedules', 'viewActiveSchedules')
    .addItem('🗑️ Clear All Schedules', 'clearAllSchedules')
    .addSeparator()
    .addItem('🧪 Test API Connection', 'testHaravanAPI')
    .addToUi();
}

// ===== ĐỊNH DẠNG NGÀY =====
function formatDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

// ===== TÍNH SỐ NGÀY KHÁC BIỆT =====
function getDaysDifference(start, end) {
  const startDate = new Date(start);
  const endDate = new Date(end);
  return Math.floor((endDate - startDate) / (1000 * 60 * 60 * 24));
}

// ===== TẠO MẢNG NGÀY =====
function generateDateArray(startDateStr, endDateStr) {
  const dates = [];
  const currentDate = new Date(startDateStr + 'T00:00:00');
  const endDate = new Date(endDateStr + 'T00:00:00');
 
  while (currentDate <= endDate) {
    dates.push(formatDate(currentDate));
    currentDate.setDate(currentDate.getDate() + 1);
  }
 
  return dates;
}

// ===== LẤY ĐỊNH NGHĨA TRƯỜNG CHO SIDEBAR =====
function getAvailableFields() {
  return AVAILABLE_FIELDS;
}

// ===== LẤY TÙY CHỌN LỌC CHO SIDEBAR =====
function getFilterOptions() {
  return FILTER_OPTIONS;
}

// ===== SẮP XẾP FIELDS THEO THỨ TỰ MONG MUỐN =====
function sortFieldsByDesiredOrder(selectedFields) {
  // Create a map of field -> order index
  const orderMap = {};
  DESIRED_FIELD_ORDER.forEach((field, index) => {
    orderMap[field] = index;
  });
  
  // Sort selected fields by desired order
  // Fields not in DESIRED_FIELD_ORDER will be placed at the end
  return selectedFields.sort((a, b) => {
    const orderA = orderMap[a] !== undefined ? orderMap[a] : 9999;
    const orderB = orderMap[b] !== undefined ? orderMap[b] : 9999;
    return orderA - orderB;
  });
}

// ===== XỬ LÝ PHÂN TRANG =====
// ===== LẤY TẤT CẢ ĐƠN HÀNG VỚI PHÂN TRANG =====
function fetchAllOrders(params) {
  const {
    startDate,
    endDate,
    dateField,
    filters,
    selectedFields,
    resumeFrom
  } = params;
 
  let allOrders = [];
  
  // ✅ Resume from saved page if available
  let currentPage = resumeFrom?.page || 1;
  
  if (resumeFrom?.page) {
    Logger.log(`📍 Resuming from page ${currentPage}`);
  }
  let hasMorePages = true;
  let consecutiveEmptyPages = 0;
  const executionStartTime = Date.now();
 
  Logger.log(`Starting pagination from ${startDate} to ${endDate}`);
  Logger.log(`Using date field: ${dateField}`);
 
  while (hasMorePages) {
// ===== TIMEOUT PROTECTION WITH PROGRESSIVE WRITE =====
    const elapsed = Date.now() - executionStartTime;
    if (elapsed > CONFIG.MAX_EXECUTION_TIME) {
      Logger.log('⏱️ Approaching timeout, writing data and saving progress...');
      
      // Write current batch to sheet BEFORE timeout
      if (allOrders.length > 0 && params.sheet) {
        Logger.log(`   📝 Writing ${allOrders.length} orders before timeout...`);
        
        // ✅ FLATTEN: Convert orders with line items into separate rows
        const flattenedData = flattenOrdersWithLineItems(allOrders, params.selectedFields);
        appendDataToSheet(params.sheet, flattenedData, params.selectedFields);
        Logger.log(`   ✅ Wrote ${allOrders.length} orders to sheet`);
      }
      
      // Save progress with retry tracking
      const props = PropertiesService.getUserProperties();
      const retryCount = parseInt(props.getProperty('HARAVAN_RETRY_COUNT') || '0');
      
      props.setProperty('HARAVAN_PROGRESS_page', String(currentPage));
      props.setProperty('HARAVAN_PROGRESS_params', JSON.stringify({
        startDate: params.startDate,
        endDate: params.endDate,
        dateField: params.dateField,
        filters: params.filters,
        selectedFields: params.selectedFields,
        sheetName: params.sheetName
      }));
      props.setProperty('HARAVAN_RETRY_COUNT', String(retryCount + 1));
      props.setProperty('HARAVAN_LAST_TIMEOUT', new Date().toISOString());
      
      Logger.log(`   📊 Retry count: ${retryCount + 1}`);
      
      // ✅ Delete old triggers first (prevent duplicates)
      clearAllHaravanResumeTriggers();
      
      // Create resume trigger
      ScriptApp.newTrigger('resumeHaravanFetch')
        .timeBased()
        .after(60 * 1000)  // Wait 1 minute (not 30s)
        .create();
      
      Logger.log(`   ⏰ Resume trigger created (will fire in 60 seconds)`);
      
      return {
        partial: true,
        orders: [],  // Already written to sheet
        totalWritten: allOrders.length,
        nextPage: currentPage,
        message: `⏱️ Timeout at page ${currentPage}. Retry ${retryCount + 1}. Will resume in 60 seconds.`
      };
    }
   
    // ===== FETCH CURRENT PAGE =====
    Logger.log(`Fetching page ${currentPage}...`);
   
    const pageOrders = fetchHaravanOrdersPage({
      page: currentPage,
      limit: CONFIG.PAGE_SIZE,
      startDate: startDate,
      endDate: endDate,
      dateField: dateField,
      filters: filters,
      selectedFields: selectedFields
    });
   
    // ===== CHECK IF PAGE HAS DATA =====
    if (!pageOrders || pageOrders.length === 0) {
      consecutiveEmptyPages++;
      Logger.log(` Page ${currentPage}: Empty (${consecutiveEmptyPages} consecutive)`);
     
      // Stop if 3 consecutive empty pages (safety check)
      if (consecutiveEmptyPages >= 3) {
        Logger.log(' Reached end of data (3 consecutive empty pages)');
        hasMorePages = false;
      } else {
        currentPage++;
      }
     
      continue;
    }
   
    // ===== ADD ORDERS TO COLLECTION =====
    consecutiveEmptyPages = 0;
    allOrders = allOrders.concat(pageOrders);
    Logger.log(` Page ${currentPage}: ${pageOrders.length} orders (Total: ${allOrders.length})`);
   
    // ===== CHECK IF LESS THAN PAGE_SIZE (Last page indicator) =====
    if (pageOrders.length < CONFIG.PAGE_SIZE) {
      Logger.log(` Last page detected (${pageOrders.length} < ${CONFIG.PAGE_SIZE})`);
      hasMorePages = false;
    } else {
      currentPage++;
      Utilities.sleep(300); // Rate limiting: 300ms between requests
    }
   
    // ===== CHECKPOINT: Save progress every N pages =====
    if (currentPage % CONFIG.CHECKPOINT_INTERVAL === 0) {
      Logger.log(` 📍 Checkpoint: ${allOrders.length} orders fetched so far`);
    }
    // ===== PROGRESSIVE WRITE: Write to sheet every 50 pages =====
    if (currentPage % 50 === 0 && allOrders.length > 0 && params.sheet) {
      Logger.log(`  📝 Progressive write at page ${currentPage}: Writing ${allOrders.length} orders...`);
      
      // ✅ FLATTEN: Convert orders with line items into separate rows
      const flattenedData = flattenOrdersWithLineItems(allOrders, params.selectedFields);
      appendDataToSheet(params.sheet, flattenedData, params.selectedFields);
      Logger.log(` âœ… Wrote ${allOrders.length} orders to sheet`);
      
      // Clear memory - reset allOrders after writing
      allOrders = [];
      Logger.log(` 🗑️ Cleared memory buffer`);
    }
  }
 
  Logger.log(`\n✅ Pagination complete: ${allOrders.length} total orders from ${currentPage - 1} pages`);
 
  return {
    partial: false,
    orders: allOrders,
    totalPages: currentPage - 1
  };
}

// ===== LẤY MỘT TRANG TỪ HARAVAN API =====
function fetchHaravanOrdersPage(params) {
  const {
    page,
    limit,
    startDate,
    endDate,
    dateField,
    filters,
    selectedFields
  } = params;
 
  // ===== BUILD QUERY PARAMETERS =====
  let queryParams = [];
 
  // Pagination
  queryParams.push(`page=${page}`);
  queryParams.push(`limit=${limit}`);
 
  // Date range (based on selected date field)
  if (startDate && endDate) {
    // ✅ FIX: Use UTC to avoid timezone issues (GMT+7 Vietnam)
    // Start date: midnight UTC
    const startDateObj = new Date(startDate);
    startDateObj.setUTCHours(0, 0, 0, 0);
    const startISO = startDateObj.toISOString();
    
    // End date: midnight of NEXT day UTC (to include all of end date)
    // This avoids the bug where "2026-02-01T23:59:59+07:00" becomes "2026-02-01T16:59:59Z"
    const endDateObj = new Date(endDate);
    endDateObj.setUTCDate(endDateObj.getUTCDate() + 1);
    endDateObj.setUTCHours(0, 0, 0, 0);
    const endISO = endDateObj.toISOString();
   
    if (dateField === 'created_at') {
      queryParams.push(`created_at_min=${encodeURIComponent(startISO)}`);
      queryParams.push(`created_at_max=${encodeURIComponent(endISO)}`);
    } else if (dateField === 'updated_at') {
      queryParams.push(`updated_at_min=${encodeURIComponent(startISO)}`);
      queryParams.push(`updated_at_max=${encodeURIComponent(endISO)}`);
    } else if (dateField === 'processed_at') {
      queryParams.push(`processed_at_min=${encodeURIComponent(startISO)}`);
      queryParams.push(`processed_at_max=${encodeURIComponent(endISO)}`);
    }
  }
 
  // Filters
  if (filters) {
    if (filters.financial_status && filters.financial_status.length > 0) {
      queryParams.push(`financial_status=${filters.financial_status[0]}`);
    }
   
    if (filters.fulfillment_status && filters.fulfillment_status.length > 0) {
      queryParams.push(`fulfillment_status=${filters.fulfillment_status[0]}`);
    }
   
    if (filters.status && filters.status !== 'any') {
      queryParams.push(`status=${filters.status}`);
    }
  }
 
  // Sort by date field descending (newest first)
  queryParams.push(`order=${dateField}%20asc`);
 
  // Build final URL
  const url = `${CONFIG.API_URL}?${queryParams.join('&')}`;
 
  // ===== API REQUEST WITH RETRY LOGIC =====
  const options = {
    method: 'get',
    headers: {
      'Authorization': 'Bearer ' + CONFIG.ACCESS_TOKEN,
      'Content-Type': 'application/json'
    },
    muteHttpExceptions: true
  };
 
  const MAX_RETRIES = 3;
  let lastError = null;
  
  for (let retryCount = 0; retryCount <= MAX_RETRIES; retryCount++) {
    try {
      const response = UrlFetchApp.fetch(url, options);
      const responseCode = response.getResponseCode();
     
      if (responseCode !== 200) {
        throw new Error(`HTTP ${responseCode}: ${response.getContentText()}`);
      }
     
      const json = JSON.parse(response.getContentText());
      return json.orders || [];
      
    } catch (error) {
      lastError = error;
      
      if (retryCount < MAX_RETRIES) {
        const waitTime = Math.pow(2, retryCount) * 1000;  // 1s, 2s, 4s
        Logger.log(`⚠️ API error on page ${page} (attempt ${retryCount + 1}/${MAX_RETRIES + 1}): ${error.message}`);
        Logger.log(`   Retrying in ${waitTime/1000}s...`);
        Utilities.sleep(waitTime);
      } else {
        Logger.log(`❌ API failed on page ${page} after ${MAX_RETRIES + 1} attempts: ${error.message}`);
      }
    }
  }
  
  // All retries failed - return empty to continue with other pages
  Logger.log(`⚠️ Skipping page ${page} due to repeated failures`);
  return [];
}

// ===== MAIN FETCH FROM SIDEBAR =====
function fetchHaravanOrdersFromSidebar(params) {
  try {
    Logger.clear();
    Logger.log('📥 HARAVAN ORDERS SYNC STARTED');
    Logger.log('Params: ' + JSON.stringify(params));
   
    const executionStartTime = Date.now();
    const {
      startDate,
      endDate,
      dateField,
      filters,
      selectedFields,
      sheetName,
      updateMode
    } = params;
   
    // ===== VALIDATE INPUTS =====
    if (!sheetName || sheetName.trim() === '') {
      throw new Error('Sheet name is required');
    }
   
    if (!selectedFields || selectedFields.length === 0) {
      throw new Error('Please select at least one field');
    }

    // ===== SORT FIELDS BY DESIRED ORDER =====
    const sortedFields = sortFieldsByDesiredOrder([...selectedFields]);
    Logger.log(`✅ Sorted ${sortedFields.length} fields by desired order`);
   
    // ===== GET OR CREATE SHEET =====
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(sheetName);
   
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      Logger.log(`✅ Created new sheet: ${sheetName}`);
    } else {
      Logger.log(`✅ Using existing sheet: ${sheetName}`);
    }
   
    // ===== FETCH DATA WITH PAGINATION =====
    Logger.log(`\n📡 Fetching orders from ${startDate} to ${endDate}`);
    Logger.log(` Date field: ${dateField}`);
    Logger.log(` Selected fields: ${sortedFields.length}`);
   
    const fetchStartTime = new Date();
    
    // Add sheet object to params for progressive write
    const fetchParams = {
      ...params,
      selectedFields: sortedFields,  // ✅ Use sorted fields
      sheet: sheet  // Pass sheet object for progressive writing
    };
    
    const result = fetchAllOrders(fetchParams);
   
    if (result.partial) {
      // Timeout protection triggered
      return {
        success: false,
        partial: true,
        message: result.message,
        recordsSoFar: result.orders.length
      };
    }
   
    const orders = result.orders;
    const fetchTime = (new Date() - fetchStartTime) / 1000;
   
    Logger.log(`\n✅ Fetch complete: ${orders.length} orders in ${fetchTime}s`);
   
    // ===== WRITE REMAINING DATA (if any in buffer) =====
    const writeStartTime = new Date();
    
    if (orders.length > 0) {
      Logger.log('\n📝 Writing remaining buffered data...');
      
      // ✅ FLATTEN: Convert orders with line items into separate rows
      const flattenedData = flattenOrdersWithLineItems(orders, sortedFields);
      
      if (updateMode === 'rolling_30') {
        handleRolling30DayUpdate(sheet, flattenedData, sortedFields, dateField);
      } else {
        appendDataToSheet(sheet, flattenedData, sortedFields);
      }
    } else {
      Logger.log('\n✅ All data already written progressively');
    }
   
    // ===== SAVE CONFIG FOR AUTO-REFRESH =====
    if (updateMode !== 'rolling_30') {
      const props = PropertiesService.getUserProperties();
      const configKey = 'haravan_config_' + sheetName;
     
      props.setProperty(configKey, JSON.stringify({
        startDate,
        endDate,
        dateField,
        filters,
        selectedFields: sortedFields,  // ✅ Save sorted fields
        sheetName,
        timestamp: new Date().toISOString()
      }));
     
      Logger.log(`✅ Saved config for auto-refresh: ${sheetName}`);
    }
   
    const writeTime = (new Date() - writeStartTime) / 1000;
   
    // ===== FORMAT SHEET ===== (REMOVED to prevent timeout on large sheets)
    // formatSheet(sheet);
    Logger.log('ℹ️ Sheet formatting skipped (prevents timeout on large datasets)');
    
    // ===== CLEANUP: Clear all progress on successful completion =====
    const props = PropertiesService.getUserProperties();
    clearAllHaravanResumeTriggers();
    props.deleteProperty('HARAVAN_RETRY_COUNT');
    props.deleteProperty('HARAVAN_PROGRESS_page');
    props.deleteProperty('HARAVAN_PROGRESS_params');
    props.deleteProperty('HARAVAN_LAST_TIMEOUT');
    Logger.log('🗑️ Cleared all progress properties and triggers');
   
    // ===== RETURN SUCCESS =====
    const stats = {
      orders: orders.length,
      pages: result.totalPages,
      fetchTime: Math.round(fetchTime),
      writeTime: Math.round(writeTime),
      totalTime: Math.round((new Date() - fetchStartTime) / 1000)
    };
   
    return {
      success: true,
      message: `Successfully fetched ${orders.length} orders!`,
      sheetName,
      stats
    };
   
  } catch (error) {
    Logger.log(`❌ Error: ${error.toString()}`);
    Logger.log(`Stack: ${error.stack}`);
   
    return {
      success: false,
      message: error.message || 'Unknown error. Check logs for details.'
    };
  }
}

// ===== EXTRACT FIELDS FROM ORDER OBJECT =====
// NOTE: This function is now replaced by extractOrderFields in flattenOrdersWithLineItems
// Keeping for backward compatibility if needed
function extractSelectedFields(order, selectedFields) {
  return extractOrderFields(order, selectedFields, null);
}

function flattenOrdersWithLineItems(orders, selectedFields) {
  Logger.log(`\nðŸ"„ Flattening ${orders.length} orders with line items...`);
  
  const flattenedRows = [];
  const hasLineItemFields = selectedFields.some(f => f.startsWith('line_item.'));
  
  orders.forEach(order => {
    if (!order.line_items || order.line_items.length === 0) {
      // Order has no line items - create one row with empty line item data
      const rowData = extractOrderFields(order, selectedFields);
      flattenedRows.push(rowData);
      return;
    }
    
    // âœ… FIXED: Create a separate row for EACH line item (no grouping)
    // This ensures each product/variant becomes its own row
    order.line_items.forEach(lineItem => {
      const rowData = extractOrderFields(order, selectedFields, lineItem);
      flattenedRows.push(rowData);
    });
  });
  
  Logger.log(`âœ… Flattened to ${flattenedRows.length} rows (each line item = separate row)`);
  return flattenedRows;
}

// ===== EXTRACT ORDER FIELDS (UPDATED FOR FLATTENING) =====
function extractOrderFields(order, selectedFields, lineItem = null) {
  const row = {};
  
  selectedFields.forEach(fieldKey => {
    // Handle line_item fields
    if (fieldKey.startsWith('line_item.')) {
      const itemField = fieldKey.replace('line_item.', '');
      
      if (!lineItem) {
        row[fieldKey] = '';
        return;
      }
      
      // Special handling for nested fields
      if (itemField === 'image_src') {
        row[fieldKey] = (lineItem.image && lineItem.image.src) ? lineItem.image.src : '';
      } else if (itemField === 'applied_discounts') {
        if (lineItem.applied_discounts && lineItem.applied_discounts.length > 0) {
          row[fieldKey] = JSON.stringify(lineItem.applied_discounts);
        } else {
          row[fieldKey] = '';
        }
      } else {
        row[fieldKey] = lineItem[itemField] || '';
      }
      return;
    }
    
    // Handle nested fields (e.g., "customer.email")
    if (fieldKey.includes('.')) {
      const parts = fieldKey.split('.');
      let value = order;
      
      for (let part of parts) {
        value = value ? value[part] : null;
      }
      
      row[fieldKey] = value || '';
    } else {
      // Handle direct fields
      row[fieldKey] = order[fieldKey] || '';
    }
  });
  
  return row;
}

// ===== WRITE DATA TO SHEET =====
function writeDataToSheet(sheet, data, selectedFields) {
  Logger.log(`\n📝 Writing ${data.length} orders to sheet...`);
 
  // ===== BUILD HEADERS =====
  const headers = selectedFields.map(field => formatHeaderName(field));
 
  // ===== CLEAR ONLY DATA COLUMNS (preserve formulas) =====
  const lastRow = sheet.getMaxRows();
  if (lastRow > 0 && headers.length > 0) {
    sheet.getRange(1, 1, lastRow, headers.length).clearContent();
  }
 
  // ===== WRITE HEADERS =====
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
 
  // ===== PREPARE ROWS =====
  const idFields = ['id', 'order_number', 'customer.id'];
 
  const rows = data.map(orderData => {
    return selectedFields.map(field => {
      let value = orderData[field];
     
      // Format ID fields as text (prevent scientific notation)
      if (idFields.includes(field) && value) {
        return "'" + value;
      }
     
      // Format dates
      if (field.includes('_at') && value) {
        return new Date(value);
      }
     
      // Format numbers
      if (typeof value === 'number') {
        return value;
      }
     
      return value || '';
    });
  });
 
  // ===== WRITE DATA =====
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    Logger.log(` ✅ Wrote ${rows.length} rows`);
  }
 
  // ===== FORMAT ID COLUMNS =====
  formatIDColumns(sheet, headers, selectedFields);
}

// ===== APPEND DATA TO EXISTING SHEET (FOR PROGRESSIVE WRITE) =====
function appendDataToSheet(sheet, data, selectedFields) {
  if (!data || data.length === 0) return;
  
  const lastRow = sheet.getLastRow();
  
  // If sheet is empty or only has header, use regular write
  if (lastRow <= 1) {
    writeDataToSheet(sheet, data, selectedFields);
    return;
  }
  
  // Prepare rows for appending
  const idFields = ['id', 'order_number', 'customer.id'];
  
  const rows = data.map(orderData => {
    return selectedFields.map(field => {
      let value = orderData[field];
      
      // Format ID fields as text (prevent scientific notation)
      if (idFields.includes(field) && value) {
        return "'" + value;
      }
      
      // Format dates
      if (field.includes('_at') && value) {
        return new Date(value);
      }
      
      // Format numbers
      if (typeof value === 'number') {
        return value;
      }
      
      return value || '';
    });
  });
  
  // Append rows after last row
  const startRow = lastRow + 1;
  sheet.getRange(startRow, 1, rows.length, selectedFields.length).setValues(rows);
  
  Logger.log(`   ✅ Appended ${rows.length} rows starting at row ${startRow}`);
}

// ===== FORMAT HEADER NAME =====
function formatHeaderName(fieldKey) {
  // Convert "customer.email" → "Customer Email"
  return fieldKey
    .split('.')
    .map(part => part.replace(/_/g, ' '))
    .map(part => part.charAt(0).toUpperCase() + part.slice(1))
    .join(' ');
}

// ===== FORMAT ID COLUMNS AS TEXT =====
function formatIDColumns(sheet, headers, selectedFields) {
  const idFields = ['id', 'order_number', 'customer.id'];
  const lastRow = sheet.getLastRow();
 
  if (lastRow < 2) return;
 
  selectedFields.forEach((field, index) => {
    if (idFields.includes(field)) {
      const colIndex = index + 1;
      try {
        sheet.getRange(2, colIndex, lastRow - 1, 1).setNumberFormat('@');
      } catch (e) {
        Logger.log(` ⚠️ Could not format column ${colIndex}: ${e}`);
      }
    }
  });
 
  Logger.log(' ✅ ID columns formatted as TEXT');
}

// ===== HANDLE ROLLING 30-DAY UPDATE (SMART OVERWRITE - NO ROW DELETION) =====
function handleRolling30DayUpdate(sheet, newData, selectedFields, dateField) {
  Logger.log(`\n🔄 ROLLING 30-DAY UPDATE V2 (Smart Overwrite)`);
  const startTime = Date.now();
  
  const headers = selectedFields.map(field => formatHeaderName(field));
  
  // ===== CALCULATE DYNAMIC 30-DAY WINDOW =====
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  
  const windowStart = new Date(today);
  windowStart.setDate(today.getDate() - 30);
  
  const windowStartStr = formatDate(windowStart);
  const windowEndStr = formatDate(today);
  
  Logger.log(` ✅ Window: ${windowStartStr} → ${windowEndStr} (last 30 days)`);
  Logger.log(` 📌 Strategy: KEEP old data (>30d) + REPLACE new data (≤30d)`);
  
  // ===== HANDLE EMPTY SHEET =====
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    Logger.log(' ℹ️ Sheet is empty, doing initial write');
    writeDataToSheet(sheet, newData, selectedFields);
    return;
  }
  
  // ===== FIND DATE COLUMN =====
  const dateColumnIndex = selectedFields.findIndex(f => f === dateField);
  
  if (dateColumnIndex === -1) {
    Logger.log(' ⚠️ Date column not found, falling back to full replace');
    writeDataToSheet(sheet, newData, selectedFields);
    return;
  }
  
  // ===== READ ALL EXISTING DATA INTO MEMORY =====
  Logger.log(` 📖 Reading ${lastRow - 1} existing rows into memory...`);
  const readStartTime = Date.now();
  
  const existingData = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  
  const readTime = ((Date.now() - readStartTime) / 1000).toFixed(1);
  Logger.log(`   ✅ Read complete in ${readTime}s`);
  
  // ===== FILTER: KEEP ONLY OLD DATA (>30 DAYS) =====
  Logger.log(` 🔍 Filtering data...`);
  const filterStartTime = Date.now();
  
  const oldDataToKeep = [];
  
  existingData.forEach(row => {
    const dateValue = row[dateColumnIndex];
    let rowDate;
    
    if (dateValue instanceof Date) {
      rowDate = dateValue;
    } else if (typeof dateValue === 'string') {
      rowDate = new Date(dateValue);
    } else {
      // Keep rows without valid date
      oldDataToKeep.push(row);
      return;
    }
    
    // Keep if OUTSIDE 30-day window (older than 30 days)
    if (rowDate < windowStart) {
      oldDataToKeep.push(row);
    }
  });
  
  const filterTime = ((Date.now() - filterStartTime) / 1000).toFixed(1);
  Logger.log(`   ✅ Filter complete in ${filterTime}s`);
  
  Logger.log(` 📊 Analysis:`);
  Logger.log(`   Total existing: ${existingData.length} rows`);
  Logger.log(`   📌 OLD data to KEEP (>30d): ${oldDataToKeep.length} rows`);
  Logger.log(`   🔄 OLD data to REPLACE (≤30d): ${existingData.length - oldDataToKeep.length} rows`);
  Logger.log(`   ⬇️ NEW data: ${newData.length} orders`);
  
  // ===== PREPARE NEW ROWS =====
  const idFields = ['id', 'order_number', 'customer.id', 'line_item.product_id'];
  
  const newRows = newData.map(orderData => {
    return selectedFields.map(field => {
      let value = orderData[field];
      
      if (idFields.includes(field) && value) {
        return "'" + value;
      }
      
      if (field.includes('_at') && value) {
        return new Date(value);
      }
      
      if (typeof value === 'number') {
        return value;
      }
      
      return value || '';
    });
  });
  
  // ===== COMBINE OLD + NEW DATA =====
  Logger.log(` 🔗 Combining old data with new data...`);
  const combineStartTime = Date.now();
  
  const combinedData = oldDataToKeep.concat(newRows);
  
  const combineTime = ((Date.now() - combineStartTime) / 1000).toFixed(1);
  Logger.log(`   ✅ Combined total: ${combinedData.length} rows (${oldDataToKeep.length} old + ${newRows.length} new) in ${combineTime}s`);
  
  // ===== CLEAR SHEET (FAST!) =====
  Logger.log(` 🗑️ Clearing sheet...`);
  const clearStartTime = Date.now();
  
  const maxRows = sheet.getMaxRows();
  if (maxRows > 0 && headers.length > 0) {
    sheet.getRange(1, 1, maxRows, headers.length).clearContent();
  }
  
  const clearTime = ((Date.now() - clearStartTime) / 1000).toFixed(1);
  Logger.log(`   ✅ Sheet cleared in ${clearTime}s`);
  
  // ===== WRITE HEADERS =====
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  
  // ===== WRITE COMBINED DATA (IN CHUNKS) =====
  let writeTime = '0.0';  // Default value
  
  if (combinedData.length > 0) {
    Logger.log(` 📝 Writing ${combinedData.length} rows...`);
    const writeStartTime = Date.now();
    
    const CHUNK_SIZE = 1000;
    for (let i = 0; i < combinedData.length; i += CHUNK_SIZE) {
      const chunk = combinedData.slice(i, Math.min(i + CHUNK_SIZE, combinedData.length));
      const startRow = 2 + i;
      
      sheet.getRange(startRow, 1, chunk.length, headers.length).setValues(chunk);
      
      if (i % 5000 === 0 && i > 0) {
        Logger.log(`   Wrote ${i} rows so far...`);
      }
      
      // Timeout check during writing (safety)
      const elapsedWrite = Date.now() - startTime;
      if (elapsedWrite > 4.5 * 60 * 1000) {
        Logger.log(`⏱️ Timeout during write at row ${i}, ${i} rows written`);
        throw new Error(`Timeout during write at row ${i}`);
      }
    }
    
    writeTime = ((Date.now() - writeStartTime) / 1000).toFixed(1);
    Logger.log(`   ✅ Write complete in ${writeTime}s`);
    
    // Format ID columns
    formatIDColumns(sheet, headers, selectedFields);
  }
  
  const totalTime = (Date.now() - startTime) / 1000;
  const finalRowCount = sheet.getLastRow() - 1;
  
  Logger.log(` 📊 Final sheet: ${finalRowCount} total rows`);
  Logger.log(` ⏱️ Total time: ${totalTime.toFixed(1)}s (read: ${readTime}s, filter: ${filterTime}s, clear: ${clearTime}s, write: ${writeTime}s)`);
  Logger.log(` ✅ Rolling 30-day update complete!`);
}


// ===== CLEAR RESUME TRIGGERS =====
function clearAllHaravanResumeTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let deletedCount = 0;
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'resumeHaravanFetch') {
      ScriptApp.deleteTrigger(trigger);
      deletedCount++;
    }
  });
  
  if (deletedCount > 0) {
    Logger.log(`🗑️ Deleted ${deletedCount} old resume trigger(s)`);
  }
  
  return deletedCount;
}

// ===== RESUME FUNCTION FOR TIMEOUT PROTECTION =====
function resumeHaravanFetch() {
  try {
    const props = PropertiesService.getUserProperties();
    
    // ✅ CHECK: Retry limit
    const retryCount = parseInt(props.getProperty('HARAVAN_RETRY_COUNT') || '0');
    const maxRetries = 20;  // Allow up to 20 retries (5 min each = ~100 min max)
    
    if (retryCount >= maxRetries) {
      Logger.log(`❌ Max retry limit reached (${maxRetries}). Aborting.`);
      Logger.log(`   Last timeout: ${props.getProperty('HARAVAN_LAST_TIMEOUT')}`);
      Logger.log(`   Last page attempted: ${props.getProperty('HARAVAN_PROGRESS_page')}`);
      
      // Clean up
      clearAllHaravanResumeTriggers();
      props.deleteProperty('HARAVAN_RETRY_COUNT');
      props.deleteProperty('HARAVAN_PROGRESS_page');
      props.deleteProperty('HARAVAN_PROGRESS_params');
      props.deleteProperty('HARAVAN_LAST_TIMEOUT');
      
      // Notify user
      try {
        SpreadsheetApp.getUi().alert(
          '❌ Haravan Sync Failed',
          `Max retry limit reached after ${maxRetries} attempts.\\n\\n` +
          `Please check if:\\n` +
          `1. API is responding correctly\\n` +
          `2. Date range is too large\\n` +
          `3. Network connection is stable\\n\\n` +
          `Check View → Logs for details.`,
          SpreadsheetApp.getUi().ButtonSet.OK
        );
      } catch (e) {
        Logger.log('Could not show alert (headless execution)');
      }
      
      return;
    }
    
    const savedParams = props.getProperty('HARAVAN_PROGRESS_params');
    if (!savedParams) {
      Logger.log('ℹ️ No saved progress found. Nothing to resume.');
      clearAllHaravanResumeTriggers();
      return;
    }
    
    Logger.log('═══════════════════════════════════════');
    Logger.log(`🔄 RESUMING from saved progress (Retry ${retryCount}/${maxRetries})`);
    Logger.log(`   Last timeout: ${props.getProperty('HARAVAN_LAST_TIMEOUT')}`);
    
    const params = JSON.parse(savedParams);
    const savedPage = parseInt(props.getProperty('HARAVAN_PROGRESS_page') || '1');
    
    Logger.log(`   Resuming from page: ${savedPage}`);
    
    params.resumeFrom = {
      page: savedPage
    };
    
    // Resume execution
    const result = fetchHaravanOrdersFromSidebar(params);
    
    // ✅ CLEANUP on success
    if (result.success) {
      Logger.log('✅ Fetch completed successfully!');
      
      clearAllHaravanResumeTriggers();
      props.deleteProperty('HARAVAN_RETRY_COUNT');
      props.deleteProperty('HARAVAN_PROGRESS_page');
      props.deleteProperty('HARAVAN_PROGRESS_params');
      props.deleteProperty('HARAVAN_LAST_TIMEOUT');
      
      Logger.log('🗑️ Cleared all progress and triggers');
    } else if (result.partial) {
      Logger.log(`⏸️ Partial completion: ${result.message}`);
      // Trigger will be created again by fetchAllOrders
    } else {
      Logger.log(`❌ Resume failed: ${result.message}`);
    }
    
  } catch (error) {
    Logger.log('❌ Resume error: ' + error.toString());
    Logger.log(`   Stack: ${error.stack}`);
    
    // Don't delete triggers on error - let it retry
  }
}

// ===== FORMAT SHEET =====
function formatSheet(sheet) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
 
  if (lastRow < 1) return;
 
  Logger.log(`Formatting sheet...`);
 
  // Header styling
  const headerRange = sheet.getRange(1, 1, 1, lastCol);
  headerRange.setBackground('#4285f4')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center');
 
  // Auto-resize columns (if not too many)
  if (lastCol <= 20) {
    for (let i = 1; i <= lastCol; i++) {
      sheet.autoResizeColumn(i);
    }
  } else {
    sheet.setColumnWidths(1, lastCol, 120);
  }
 
  // Freeze header row
  sheet.setFrozenRows(1);
 
  // Add filter
  if (lastRow > 1) {
    const existingFilter = sheet.getFilter();
    if (existingFilter) existingFilter.remove();
    sheet.getRange(1, 1, lastRow, lastCol).createFilter();
  }
 
  Logger.log(`Sheet formatted successfully`);
}

// ===== AUTO REFRESH WITH TIMEOUT PROTECTION =====
function autoRefreshHaravanData(e) {
  try {
    const props = PropertiesService.getUserProperties();
    
    let sheetName = null;
    
    // ===== HANDLE DIFFERENT INPUT TYPES =====
    if (typeof e === 'string') {
      // Direct call with sheet name (from manual refresh)
      sheetName = e;
      Logger.log(`📋 Manual refresh requested for: ${sheetName}`);
    } else if (e && e.triggerUid) {
      // Called from scheduled trigger
      sheetName = props.getProperty('haravan_trigger_' + e.triggerUid);
    }
    
    if (!sheetName) {
      Logger.log('No sheet name found for trigger');
      return;
    }
    
    Logger.log(`\n🤖 AUTO REFRESH: ${sheetName}`);
    
    const configKey = 'haravan_config_' + sheetName;
    const savedConfigJson = props.getProperty(configKey);
    
    if (!savedConfigJson) {
      Logger.log(`No saved config found for ${sheetName}`);
      return;
    }
    
    const savedConfig = JSON.parse(savedConfigJson);
    
    // Calculate rolling 30-day window
    const today = new Date();
    const thirtyDaysAgo = new Date(today);
    thirtyDaysAgo.setDate(today.getDate() - 30);
    
    const newDateStart = formatDate(thirtyDaysAgo);
    const newDateEnd = formatDate(today);
    
    Logger.log(`📅 Rolling 30-day window: ${newDateStart} → ${newDateEnd}`);
    
    const refreshConfig = {
      startDate: newDateStart,
      endDate: newDateEnd,
      dateField: savedConfig.dateField,
      filters: savedConfig.filters || {},
      selectedFields: savedConfig.selectedFields,
      sheetName: sheetName,
      updateMode: 'rolling_30'
    };
    
    Logger.log('Starting auto refresh...');
    
    // ✅ WRAP IN TRY-CATCH TO HANDLE TIMEOUT
    try {
      const result = fetchHaravanOrdersFromSidebar(refreshConfig);
      
      if (result.success) {
        Logger.log(`✅ Auto refresh completed: ${result.message}`);
      } else if (result.partial) {
        Logger.log(`⏸️ Partial refresh: ${result.message}`);
        // Trigger will resume automatically
      } else {
        Logger.log(`❌ Auto refresh failed: ${result.message}`);
      }
    } catch (timeoutError) {
      // If timeout during rolling update, log and retry next cycle
      Logger.log(`⏱️ Timeout during rolling update: ${timeoutError.message}`);
      Logger.log(`Will retry in next scheduled run`);
    }
    
  } catch (error) {
    Logger.log(`❌ Auto refresh error: ${error.toString()}`);
  }
}

// ===== MANUAL REFRESH NOW =====
function manualRefreshNow() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  // Get list of sheets with saved Haravan configs
  const props = PropertiesService.getUserProperties();
  const availableSheets = [];
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    const configKey = 'haravan_config_' + sheetName;
    const config = props.getProperty(configKey);
    
    if (config) {
      availableSheets.push(sheetName);
    }
  });
  
  if (availableSheets.length === 0) {
    ui.alert(
      '⚠️ No Auto-Sync Configured',
      'Please fetch data manually first (📥 Open Sync Panel) to configure auto-refresh.',
      ui.ButtonSet.OK
    );
    return;
  }
  
  // Prompt user to select sheet
  let sheetListText = 'Select sheet to refresh:\n\n';
  availableSheets.forEach((name, index) => {
    sheetListText += `${index + 1}. ${name}\n`;
  });
  sheetListText += '\nEnter sheet number:';
  
  const response = ui.prompt(
    '🔄 Manual Refresh',
    sheetListText,
    ui.ButtonSet.OK_CANCEL
  );
  
  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const sheetIndex = parseInt(response.getResponseText()) - 1;
  
  if (isNaN(sheetIndex) || sheetIndex < 0 || sheetIndex >= availableSheets.length) {
    ui.alert('Invalid selection');
    return;
  }
  
  const selectedSheet = availableSheets[sheetIndex];
  
  // Show confirmation
  const confirm = ui.alert(
    '🔄 Confirm Manual Refresh',
    `Refresh "${selectedSheet}" with rolling 30-day window?\n\nThis will:\n- Fetch last 30 days of data\n- Keep historical data (>30 days)\n- Update recent data (≤30 days)`,
    ui.ButtonSet.YES_NO
  );
  
  if (confirm !== ui.Button.YES) {
    return;
  }
  
  // Show processing message
  ui.alert(
    '⏳ Refresh Started',
    `Refreshing "${selectedSheet}"...\n\nThis may take 20-60 seconds.\nCheck execution logs for progress.`,
    ui.ButtonSet.OK
  );
  
  // Trigger refresh
  try {
    Logger.clear();
    Logger.log(`🔄 MANUAL REFRESH TRIGGERED`);
    Logger.log(`Sheet: ${selectedSheet}`);
    
    autoRefreshHaravanData(selectedSheet);
    
    ui.alert(
      '✅ Refresh Complete',
      `Successfully refreshed "${selectedSheet}"!\n\nCheck sheet for updated data.`,
      ui.ButtonSet.OK
    );
    
  } catch (error) {
    Logger.log(`❌ Manual refresh error: ${error.toString()}`);
    ui.alert(
      '❌ Refresh Failed',
      `Error: ${error.message}\n\nCheck execution logs for details.`,
      ui.ButtonSet.OK
    );
  }
}


// ===== SETUP AUTO-REFRESH TRIGGERS =====
function setupAutoSync() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  
  // Get list of sheets with saved Haravan configs
  const props = PropertiesService.getUserProperties();
  const availableSheets = [];
  
  sheets.forEach(sheet => {
    const sheetName = sheet.getName();
    const configKey = 'haravan_config_' + sheetName;
    const config = props.getProperty(configKey);
    
    if (config) {
      availableSheets.push(sheetName);
    }
  });
  
  if (availableSheets.length === 0) {
    ui.alert(
      '⚠️ No Configured Sheets',
      'No sheets found with saved Haravan configurations.\n\n' +
      'Please fetch data at least once using the Sync Panel first.',
      ui.ButtonSet.OK
    );
    return;
  }
  
  // Show dialog to select sheet
  const sheetPrompt = ui.prompt(
    '📋 Select Sheet for Auto-Sync',
    'Available sheets with Haravan configs:\n' +
    availableSheets.map((s, i) => `${i + 1}. ${s}`).join('\n') +
    '\n\nEnter sheet name:',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (sheetPrompt.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const selectedSheet = sheetPrompt.getResponseText().trim();
  
  if (!availableSheets.includes(selectedSheet)) {
    ui.alert('❌ Error', 'Sheet not found or not configured.', ui.ButtonSet.OK);
    return;
  }
  
  // Show dialog to select frequency
  const frequencyPrompt = ui.prompt(
    '⏰ Set Refresh Frequency',
    'Choose refresh frequency:\n' +
    '1. Every 1 hour\n' +
    '2. Every 6 hours\n' +
    '3. Every 12 hours\n' +
    '4. Daily at midnight\n' +
    '5. Daily at 6 AM\n\n' +
    'Enter number (1-5):',
    ui.ButtonSet.OK_CANCEL
  );
  
  if (frequencyPrompt.getSelectedButton() !== ui.Button.OK) {
    return;
  }
  
  const choice = frequencyPrompt.getResponseText().trim();
  
  // Delete existing triggers for this sheet first
  deleteTriggersForSheet(selectedSheet);
  
  // Create new trigger
  let trigger;
  
  switch(choice) {
    case '1':
      trigger = ScriptApp.newTrigger('autoRefreshHaravanData')
        .timeBased()
        .everyHours(1)
        .create();
      break;
    case '2':
      trigger = ScriptApp.newTrigger('autoRefreshHaravanData')
        .timeBased()
        .everyHours(6)
        .create();
      break;
    case '3':
      trigger = ScriptApp.newTrigger('autoRefreshHaravanData')
        .timeBased()
        .everyHours(12)
        .create();
      break;
    case '4':
      trigger = ScriptApp.newTrigger('autoRefreshHaravanData')
        .timeBased()
        .atHour(0)
        .everyDays(1)
        .create();
      break;
    case '5':
      trigger = ScriptApp.newTrigger('autoRefreshHaravanData')
        .timeBased()
        .atHour(6)
        .everyDays(1)
        .create();
      break;
    default:
      ui.alert('❌ Error', 'Invalid choice. Please enter 1-5.', ui.ButtonSet.OK);
      return;
  }
  
  // Save trigger UID mapped to sheet name
  const triggerUid = trigger.getUniqueId();
  props.setProperty('haravan_trigger_' + triggerUid, selectedSheet);
  
  const frequencies = {
    '1': 'Every 1 hour',
    '2': 'Every 6 hours',
    '3': 'Every 12 hours',
    '4': 'Daily at midnight',
    '5': 'Daily at 6 AM'
  };
  
  ui.alert(
    '✅ Auto-Sync Scheduled',
    `Sheet: ${selectedSheet}\n` +
    `Frequency: ${frequencies[choice]}\n` +
    `Mode: Rolling 30-Day Window\n\n` +
    `Data will be automatically refreshed!`,
    ui.ButtonSet.OK
  );
  
  Logger.log(`✅ Created trigger for ${selectedSheet} with frequency: ${frequencies[choice]}`);
}



// ===== DELETE TRIGGERS FOR A SPECIFIC SHEET =====
function deleteTriggersForSheet(sheetName) {
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshHaravanData') {
      const triggerUid = trigger.getUniqueId();
      const mappedSheet = props.getProperty('haravan_trigger_' + triggerUid);
      
      if (mappedSheet === sheetName) {
        ScriptApp.deleteTrigger(trigger);
        props.deleteProperty('haravan_trigger_' + triggerUid);
        Logger.log(`🗑️ Deleted old trigger for ${sheetName}`);
      }
    }
  });
}

// ===== VIEW ACTIVE SCHEDULES =====
function viewActiveSchedules() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  const haravanTriggers = [];
  
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshHaravanData') {
      const triggerUid = trigger.getUniqueId();
      const sheetName = props.getProperty('haravan_trigger_' + triggerUid);
      
      if (sheetName) {
        // Get trigger type
        const eventType = trigger.getEventType();
        let frequency = 'Unknown';
        
        if (eventType === ScriptApp.EventType.CLOCK) {
          // Try to describe the frequency
          frequency = 'Time-based trigger';
        }
        
        haravanTriggers.push({
          sheet: sheetName,
          frequency: frequency,
          uid: triggerUid
        });
      }
    }
  });
  
  if (haravanTriggers.length === 0) {
    ui.alert(
      '📋 Active Schedules',
      'No active auto-sync schedules found.\n\n' +
      'Use "Schedule Auto Sync" to create one.',
      ui.ButtonSet.OK
    );
    return;
  }
  
  let message = '📋 ACTIVE AUTO-SYNC SCHEDULES\n\n';
  message += `Total: ${haravanTriggers.length} schedule(s)\n\n`;
  
  haravanTriggers.forEach((t, index) => {
    message += `${index + 1}. Sheet: ${t.sheet}\n`;
    message += `   Type: ${t.frequency}\n`;
    message += `   Mode: Rolling 30-Day Window\n\n`;
  });
  
  message += 'Use "Clear All Schedules" to remove all triggers.';
  
  ui.alert('📋 Active Schedules', message, ui.ButtonSet.OK);
  
  Logger.log(`Found ${haravanTriggers.length} active Haravan triggers`);
}

// ===== CLEAR ALL SCHEDULES =====
function clearAllSchedules() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getUserProperties();
  const triggers = ScriptApp.getProjectTriggers();
  
  // Count Haravan triggers
  let count = 0;
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshHaravanData') {
      count++;
    }
  });
  
  if (count === 0) {
    ui.alert(
      '📋 No Schedules',
      'No auto-sync schedules found to clear.',
      ui.ButtonSet.OK
    );
    return;
  }
  
  // Confirm deletion
  const response = ui.alert(
    '⚠️ Confirm Clear All',
    `Found ${count} auto-sync schedule(s).\n\n` +
    'Are you sure you want to delete ALL schedules?',
    ui.ButtonSet.YES_NO
  );
  
  if (response !== ui.Button.YES) {
    return;
  }
  
  // Delete all Haravan triggers
  let deleted = 0;
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === 'autoRefreshHaravanData') {
      const triggerUid = trigger.getUniqueId();
      ScriptApp.deleteTrigger(trigger);
      props.deleteProperty('haravan_trigger_' + triggerUid);
      deleted++;
    }
  });
  
  ui.alert(
    '✅ Schedules Cleared',
    `Successfully deleted ${deleted} auto-sync schedule(s).`,
    ui.ButtonSet.OK
  );
  
  Logger.log(`🗑️ Cleared ${deleted} Haravan triggers`);
}

// ===== TEST API CONNECTION =====
function testHaravanAPI() {
  Logger.clear();
  Logger.log('🧪 TESTING HARAVAN API CONNECTION\n');
 
  const testParams = {
    page: 1,
    limit: 5,
    startDate: formatDate(new Date(Date.now() - 7 * 24 * 60 * 60 * 1000)),
    endDate: formatDate(new Date()),
    dateField: 'created_at',
    filters: { status: 'any' },
    selectedFields: ['id', 'name', 'created_at']
  };
 
  const orders = fetchHaravanOrdersPage(testParams);
 
  if (orders && orders.length > 0) {
    Logger.log(`✅ API Connection Successful!`);
    Logger.log(` Fetched ${orders.length} sample orders`);
    Logger.log(`\nSample order:`);
    Logger.log(JSON.stringify(orders[0], null, 2));
   
    SpreadsheetApp.getUi().alert(
      '✅ API Test Successful',
      `Connected to Haravan API successfully!\n\nFetched ${orders.length} sample orders.\n\nCheck View → Logs for details.`,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } else {
    Logger.log(`❌ API Test Failed - No orders returned`);
   
    SpreadsheetApp.getUi().alert(
      '❌ API Test Failed',
      'Could not fetch orders from Haravan API.\n\nCheck View → Logs for details.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}

// ===== OPTIMIZED: BATCH DELETE ROWS (FASTER FOR LARGE DELETIONS) =====
function batchDeleteRows(sheet, rowIndices) {
  if (rowIndices.length === 0) return;
  
  Logger.log(` 🗑️ Batch deleting ${rowIndices.length} rows...`);
  
  // Sort descending to delete from bottom to top
  rowIndices.sort((a, b) => b - a);
  
  // Group consecutive rows for faster deletion
  const groups = [];
  let currentGroup = [rowIndices[0]];
  
  for (let i = 1; i < rowIndices.length; i++) {
    if (rowIndices[i] === currentGroup[0] - 1) {
      currentGroup.unshift(rowIndices[i]);
    } else {
      groups.push(currentGroup);
      currentGroup = [rowIndices[i]];
    }
  }
  groups.push(currentGroup);
  
  // Delete each group
  let deletedCount = 0;
  groups.forEach((group, index) => {
    const startRow = group[0];
    const numRows = group.length;
    
    sheet.deleteRows(startRow, numRows);
    deletedCount += numRows;
    
    if (index % 10 === 0 && index > 0) {
      Logger.log(`   Deleted ${deletedCount}/${rowIndices.length} rows...`);
    }
  });
  
  Logger.log(` ✅ Batch deleted ${deletedCount} rows`);
}

// ===== ALTERNATIVE: HANDLE ROLLING UPDATE WITH FILTER-BASED APPROACH =====
// This version keeps old data and only updates the 30-day window
// More efficient for large datasets
function handleRolling30DayUpdateV2(sheet, newData, selectedFields, dateField) {
  Logger.log(`\n🔄 ROLLING 30-DAY UPDATE V2 (Filter-based)`);
  const startTime = Date.now();
  
  const headers = selectedFields.map(field => formatHeaderName(field));
  
  // Calculate 30-day window
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const windowStart = new Date(today);
  windowStart.setDate(today.getDate() - 30);
  
  Logger.log(` ✅ Window: ${formatDate(windowStart)} → ${formatDate(today)}`);
  
  // Handle empty sheet
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    writeDataToSheet(sheet, newData, selectedFields);
    return;
  }
  
  // Find date column
  const dateColumnIndex = selectedFields.findIndex(f => f === dateField);
  if (dateColumnIndex === -1) {
    Logger.log(' ⚠️ Date column not found, falling back to append');
    appendDataToSheet(sheet, newData, selectedFields);
    return;
  }
  
  // Strategy: Use FILTER formula to separate old and new data
  // 1. Create a temp sheet with only data OLDER than 30 days
  // 2. Clear main sheet
  // 3. Copy old data back + append new data
  
  Logger.log(' 📋 Using filter-based approach for better performance...');
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tempSheetName = 'TEMP_' + sheet.getName() + '_' + Date.now();
  let tempSheet = ss.insertSheet(tempSheetName);
  
  try {
    // Copy headers to temp sheet
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.copyTo(tempSheet.getRange(1, 1));
    
    // Read all data
    const allData = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    
    // Filter: Keep only OLD data (outside 30-day window)
    const oldData = allData.filter((row, index) => {
      const dateValue = row[dateColumnIndex];
      let rowDate;
      
      if (dateValue instanceof Date) {
        rowDate = dateValue;
      } else if (typeof dateValue === 'string') {
        rowDate = new Date(dateValue);
      } else {
        return false;
      }
      
      return rowDate < windowStart; // Keep if older than window
    });
    
    Logger.log(` ✅ Filtered ${oldData.length} old rows to keep`);
    
    // Write old data to temp sheet
    if (oldData.length > 0) {
      tempSheet.getRange(2, 1, oldData.length, headers.length).setValues(oldData);
    }
    
    // Clear main sheet (keep header)
    if (lastRow > 1) {
      sheet.deleteRows(2, lastRow - 1);
    }
    
    // Copy old data back from temp sheet
    if (oldData.length > 0) {
      const oldDataRange = tempSheet.getRange(2, 1, oldData.length, headers.length);
      oldDataRange.copyTo(sheet.getRange(2, 1));
      Logger.log(` ✅ Copied ${oldData.length} old rows back`);
    }
    
    // Append new data
    appendDataToSheet(sheet, newData, selectedFields);
    Logger.log(` ✅ Appended ${newData.length} new rows`);
    
    // Delete temp sheet
    ss.deleteSheet(tempSheet);
    
    const totalTime = (Date.now() - startTime) / 1000;
    Logger.log(` ⏱️ Completed in ${totalTime.toFixed(1)}s`);
    
  } catch (error) {
    // Cleanup temp sheet on error
    try {
      ss.deleteSheet(tempSheet);
    } catch (e) {
      Logger.log(` ⚠️ Could not delete temp sheet: ${e}`);
    }
    throw error;
  }
}
