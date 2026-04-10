/************ CẤU HÌNH ************/
var APP_KEY = '6icoqpi3murfg';
var APP_SECRET = '98aa9b06cfe35b217ab124f72166dd98c853dbf4';

var BASE_URL = 'https://open-api.tiktokglobalshop.com';
var LOCK_KEY = 'TIKTOK_ORDER_FETCH_LOCK';

// ⚙️ CẤU HÌNH TIMEOUT & BATCH
var MAX_EXECUTION_TIME = 4.5 * 60 * 1000; // 4.5 phút
var ROWS_PER_BATCH = 100; // Số rows ghi mỗi batch vào sheet
var PROPERTY_PREFIX = 'TIKTOK_';

/************ ✅ HELPER: GET LATEST ACCESS_TOKEN FROM SHEET ************/
function getLatestAccessToken() {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheetName = 'RefreshAccessToken(Link)';
        var sheet = ss.getSheetByName(sheetName);

        if (!sheet) {
            throw new Error('SHEET_NOT_FOUND: Sheet "' + sheetName + '" not found in this spreadsheet. Please ensure IMPORTRANGE is working correctly.');
        }

        var dataRange = sheet.getDataRange();
        var values = dataRange.getValues();

        if (values.length < 2) {
            throw new Error('NO_DATA: Sheet "' + sheetName + '" has no data. Please check if IMPORTRANGE is importing data correctly.');
        }

        // Find row with latest access_token_expire_in (Column F)
        var latestRow = null;
        var latestExpireTime = null;

        for (var i = 1; i < values.length; i++) { // Skip header row
            var expireTimeCell = values[i][5]; // Column F (index 5)

            if (!expireTimeCell) continue; // Skip empty rows

            var expireTime;
            if (expireTimeCell instanceof Date) {
                expireTime = expireTimeCell;
            } else if (typeof expireTimeCell === 'string') {
                expireTime = new Date(expireTimeCell);
            } else {
                continue;
            }

            if (isNaN(expireTime.getTime())) continue; // Invalid date

            if (!latestExpireTime || expireTime > latestExpireTime) {
                latestExpireTime = expireTime;
                latestRow = i;
            }
        }

        if (latestRow === null) {
            throw new Error('NO_VALID_DATA: No valid expire time found in column F of sheet "' + sheetName + '". Please check data format (expected: mm/dd/yyyy hh:mm:ss).');
        }

        var accessToken = values[latestRow][3]; // Column D (index 3)

        if (!accessToken || accessToken === '') {
            throw new Error('EMPTY_TOKEN: Access token is empty in the latest row (expire time: ' + latestExpireTime + '). Please refresh the token.');
        }

        Logger.log('✅ Using access_token with expire time: ' + latestExpireTime);

        return String(accessToken).trim();

    } catch (error) {
        if (error.message.startsWith('SHEET_NOT_FOUND') ||
            error.message.startsWith('NO_DATA') ||
            error.message.startsWith('NO_VALID_DATA') ||
            error.message.startsWith('EMPTY_TOKEN')) {
            throw error; // Rethrow custom errors
        }

        throw new Error('TOKEN_FETCH_ERROR: Failed to get access token from sheet "RefreshAccessToken(Link)". Error: ' + error.toString() + '\n\nPlease check:\n1. Sheet exists\n2. IMPORTRANGE is working\n3. Data format is correct');
    }
}

/************ HÀM TẠO SIGN ************/
function generateSign(appSecret, baseUrl, path, queryParams, bodyObj, contentType) {
    var keys = Object.keys(queryParams)
        .filter(function (k) { return k !== 'sign' && k !== 'access_token'; })
        .sort();

    var paramString = '';
    keys.forEach(function (k) {
        paramString += k + String(queryParams[k]);
    });

    var signString = path + paramString;

    if (contentType !== 'multipart/form-data' && bodyObj && Object.keys(bodyObj).length > 0) {
        var bodyStr = JSON.stringify(bodyObj);
        signString += bodyStr;
    }

    var wrapped = appSecret + signString + appSecret;

    var signatureBytes = Utilities.computeHmacSha256Signature(wrapped, appSecret);
    var sign = signatureBytes.map(function (b) {
        var v = (b < 0 ? b + 256 : b);
        return ('0' + v.toString(16)).slice(-2);
    }).join('');

    return sign;
}


/************ HÀM LẤY SHOP_CIPHER ************/
function getFirstShopCipher() {
    var timestamp = Math.floor(Date.now() / 1000);

    var queryParams = {
        app_key: APP_KEY,
        timestamp: timestamp
    };

    var path = '/authorization/202309/shops';
    var bodyObj = {};
    var contentType = 'application/json';

    var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, contentType);
    queryParams.sign = sign;

    var queryStr = Object.keys(queryParams)
        .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]); })
        .join('&');
    var url = BASE_URL + path + '?' + queryStr;

    var headers = {
        'content-type': contentType,
        'x-tts-access-token': getLatestAccessToken() // ✅ Dynamic token
    };

    var options = {
        method: 'get',
        headers: headers,
        muteHttpExceptions: true
    };

    var res = UrlFetchApp.fetch(url, options);

    if (res.getResponseCode() !== 200) {
        throw new Error('GetAuthorizedShops failed: ' + res.getContentText());
    }

    var data = JSON.parse(res.getContentText());

    if (!data.data || !data.data.shops || data.data.shops.length === 0) {
        throw new Error('No shops returned from GetAuthorizedShops');
    }

    return data.data.shops[0].cipher;
}


/************ HÀM GỌI 1 PAGE ORDER LIST ************/
function fetchOrderListPage(shopCipher, pageToken) {
    var timestamp = Math.floor(Date.now() / 1000);

    var queryParams = {
        app_key: APP_KEY,
        timestamp: timestamp,
        page_size: 100,
        sort_field: 'create_time',
        sort_order: 'ASC',  // ✅ ASCENDING: Orders cũ nhất trước
        shop_cipher: shopCipher
    };

    if (pageToken) {
        queryParams.page_token = pageToken;
    }

    var path = '/order/202309/orders/search';
    var contentType = 'application/json';

    // ✅ CHECK FOR CUSTOM DATE RANGE
    var props = PropertiesService.getScriptProperties();
    var customFromTime = props.getProperty(PROPERTY_PREFIX + 'customFromTime');
    var customToTime = props.getProperty(PROPERTY_PREFIX + 'customToTime');

    var fromTime, toTime;

    if (customFromTime && customToTime) {
        // Use custom range
        fromTime = parseInt(customFromTime);
        toTime = parseInt(customToTime);
        Logger.log('   📅 Using custom date range: ' + new Date(fromTime * 1000) + ' to ' + new Date(toTime * 1000));
    } else {
        // Default: 3 years
        var now = Math.floor(Date.now() / 1000);
        fromTime = now - (3 * 365 * 24 * 60 * 60);
        toTime = now;
    }

    var bodyObj = {
        create_time_ge: fromTime,
        create_time_lt: toTime
    };

    var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, contentType);
    queryParams.sign = sign;

    var queryStr = Object.keys(queryParams)
        .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]); })
        .join('&');
    var url = BASE_URL + path + '?' + queryStr;

    var headers = {
        'content-type': contentType,
        'x-tts-access-token': getLatestAccessToken() // ✅ Dynamic token
    };

    var options = {
        method: 'post',
        headers: headers,
        payload: JSON.stringify(bodyObj),
        muteHttpExceptions: true
    };

    var res = UrlFetchApp.fetch(url, options);

    if (res.getResponseCode() !== 200) {
        throw new Error('GetOrderList failed: ' + res.getContentText());
    }

    return JSON.parse(res.getContentText());
}


/************ ✅ HELPER: CHUYỂN UNIX TIMESTAMP → DATE OBJECT ************/
function unixToVietnamTime(timestamp) {
    if (!timestamp) return '';

    // Google Sheets sẽ tự động hiển thị theo timezone của spreadsheet
    // KHÔNG cần cộng thêm UTC offset
    return new Date(timestamp * 1000);
}


/************ ✅ HELPER: LẤY GIÁ TRỊ NESTED OBJECT AN TOÀN ************/
function safeGet(obj, path, defaultValue) {
    if (!obj) return defaultValue || '';

    var keys = path.split('.');
    var result = obj;

    for (var i = 0; i < keys.length; i++) {
        if (result && typeof result === 'object' && keys[i] in result) {
            result = result[keys[i]];
        } else {
            return defaultValue || '';
        }
    }

    return result !== null && result !== undefined ? result : (defaultValue || '');
}


/************ 🆕 PROPERTIES SERVICE - LƯU/ĐỌC STATE NHỎ ************/
function saveProgress(data) {
    var props = PropertiesService.getScriptProperties();
    props.setProperty(PROPERTY_PREFIX + 'nextPageToken', data.nextPageToken || '');
    props.setProperty(PROPERTY_PREFIX + 'currentPage', String(data.currentPage));
    props.setProperty(PROPERTY_PREFIX + 'totalRowsWritten', String(data.totalRowsWritten));
    props.setProperty(PROPERTY_PREFIX + 'shopCipher', data.shopCipher);
    props.setProperty(PROPERTY_PREFIX + 'isHeaderCreated', String(data.isHeaderCreated));
}

function getProgress() {
    var props = PropertiesService.getScriptProperties();
    var nextPageToken = props.getProperty(PROPERTY_PREFIX + 'nextPageToken');

    if (nextPageToken === null) {
        return null;
    }

    return {
        nextPageToken: nextPageToken,
        currentPage: parseInt(props.getProperty(PROPERTY_PREFIX + 'currentPage') || '0'),
        totalRowsWritten: parseInt(props.getProperty(PROPERTY_PREFIX + 'totalRowsWritten') || '0'),
        shopCipher: props.getProperty(PROPERTY_PREFIX + 'shopCipher'),
        isHeaderCreated: props.getProperty(PROPERTY_PREFIX + 'isHeaderCreated') === 'true'
    };
}

function clearProgress() {
    var props = PropertiesService.getScriptProperties();

    // ✅ WHITELIST: Only delete specific progress keys
    // DO NOT delete metadata like 'lastSyncTime' which persists across runs
    var progressKeys = [
        PROPERTY_PREFIX + 'nextPageToken',
        PROPERTY_PREFIX + 'currentPage',
        PROPERTY_PREFIX + 'totalRowsWritten',
        PROPERTY_PREFIX + 'shopCipher',
        PROPERTY_PREFIX + 'isHeaderCreated',
        PROPERTY_PREFIX + 'customFromTime',
        PROPERTY_PREFIX + 'customToTime',
        PROPERTY_PREFIX + 'pendingFetch'
    ];

    var deletedCount = 0;
    progressKeys.forEach(function (key) {
        if (props.getProperty(key) !== null) {
            props.deleteProperty(key);
            deletedCount++;
        }
    });

    Logger.log('🗑️ Cleared ' + deletedCount + ' progress keys (preserved lastSyncTime)');
}

/************ 🔍 DEBUG: View all stored properties ************/
function debugViewAllProperties() {
    var props = PropertiesService.getScriptProperties();
    var keys = props.getKeys();

    Logger.log('📊 ALL STORED PROPERTIES:');
    Logger.log('═══════════════════════════════════════');

    if (keys.length === 0) {
        Logger.log('  (No properties stored)');
    } else {
        keys.sort(); // Sort alphabetically for easier reading
        keys.forEach(function (key) {
            var value = props.getProperty(key);

            // Mask sensitive data if it's an access token
            if (key.indexOf('token') !== -1 || key.indexOf('Token') !== -1) {
                value = value.substring(0, 12) + '...' + value.substring(value.length - 8);
            }

            Logger.log('  ' + key + ' = ' + value);
        });
    }

    Logger.log('═══════════════════════════════════════');
    Logger.log('Total keys: ' + keys.length);
}

/************ 🆕 CHUYỂN ĐỔI ORDERS → ROWS - FIXED ************/
function convertOrdersToRows(orders) {
    var allRows = [];

    orders.forEach(function (order) {
        var orderId = order.id || '';
        var status = order.status || '';
        var displayStatus = order.display_status || '';
        var orderType = order.order_type || '';
        var createTime = order.create_time || '';
        var updateTime = order.update_time || '';
        var paidTime = order.paid_time || '';
        var rtsTime = order.rts_time || '';
        var deliveryTime = order.delivery_time || '';
        var cancelTime = order.cancel_time || '';
        var cancellationInitiator = order.cancellation_initiator || '';
        var cancelReason = order.cancel_reason || '';
        var fulfillmentType = order.fulfillment_type || '';
        var buyerMessage = order.buyer_message || '';
        var paymentMethodName = order.payment_method_name || '';
        var deliveryType = order.delivery_type || '';
        var shippingType = order.shipping_type || '';
        var isCod = order.is_cod || '';
        var regionCode = order.region_code || '';
        var rtsSlaTime = order.rts_sla_time || '';
        var userId = order.user_id || '';
        var warehouseId = order.warehouse_id || '';

        var payment = order.payment || {};
        var totalAmount = payment.total_amount || 0;
        var currency = payment.currency || '';
        var shippingFee = payment.shipping_fee || 0;
        var originalShippingFee = payment.original_shipping_fee || 0;
        var shippingFeeSellerDiscount = payment.shipping_fee_seller_discount || 0;
        var shippingFeePlatformDiscount = payment.shipping_fee_platform_discount || 0;
        var tax = payment.tax || 0;
        var paymentCardType = payment.card_type || '';

        var recipient = order.recipient_address || {};
        var recipientName = recipient.name || '';
        var phoneNumber = recipient.phone_number || '';
        var fullAddress = recipient.full_address || '';

        var districtInfo = recipient.district_info || [];
        var country = '';
        var province = '';
        var district = '';

        districtInfo.forEach(function (info) {
            if (info.address_level === 'L0') {
                country = info.address_name || '';
            } else if (info.address_level === 'L1') {
                province = info.address_name || '';
            } else if (info.address_level === 'L2') {
                district = info.address_name || '';
            }
        });

        var deliveryOptionName = order.delivery_option_name || '';
        var shippingProviderName = order.shipping_provider || '';
        var shippingProviderId = order.shipping_provider_id || '';
        var orderTrackingNumber = order.tracking_number || '';

        var packages = order.packages || [];
        var packageId = packages.length > 0 ? (packages[0].id || '') : '';

        var items = order.line_items || [];

        if (items.length === 0) {
            allRows.push([
                orderId, status,
                '', '', '', '', '', '', '', '',
                shippingFee, originalShippingFee, shippingFeeSellerDiscount, shippingFeePlatformDiscount,
                tax, totalAmount,
                createTime, createTime ? unixToVietnamTime(createTime) : '',
                paidTime, paidTime ? unixToVietnamTime(paidTime) : '',
                rtsTime, rtsTime ? unixToVietnamTime(rtsTime) : '',
                deliveryTime, deliveryTime ? unixToVietnamTime(deliveryTime) : '',
                cancelTime, cancelTime ? unixToVietnamTime(cancelTime) : '',
                cancellationInitiator, cancelReason,
                shippingProviderName,
                userId,
                province, district, fullAddress,
                paymentMethodName,
                updateTime, updateTime ? unixToVietnamTime(updateTime) : '',  // ✅ THÊM Update Time (VN)
                '', '', '', '',
                shippingProviderId, '', '', '',
                isCod
            ]);
        } else {
            items.forEach(function (item) {
                var skuId = item.sku_id || '';
                var sellerSku = item.seller_sku || '';
                var productName = item.product_name || '';
                var skuName = item.sku_name || '';
                var productId = item.product_id || '';
                var skuImage = item.sku_image || '';
                var skuType = item.sku_type || '';
                var itemDisplayStatus = item.display_status || '';
                var cancelUser = item.cancel_user || '';
                var isGift = item.is_gift || '';
                var giftRetailPrice = item.gift_retail_price || '';

                var originalPrice = item.original_price || 0;
                var platformDiscount = item.platform_discount || 0;
                var sellerDiscount = item.seller_discount || 0;
                var salePrice = item.sale_price || 0;

                var itemTrackingNumber = item.tracking_number || orderTrackingNumber;
                var itemShippingProviderName = item.shipping_provider_name || shippingProviderName;
                var itemShippingProviderId = item.shipping_provider_id || shippingProviderId;

                var packageStatus = item.package_status || '';

                allRows.push([
                    orderId, status,
                    skuId, sellerSku, productName, skuName,
                    originalPrice, platformDiscount, sellerDiscount, salePrice,
                    shippingFee, originalShippingFee, shippingFeeSellerDiscount, shippingFeePlatformDiscount,
                    tax, totalAmount,
                    createTime, createTime ? unixToVietnamTime(createTime) : '',
                    paidTime, paidTime ? unixToVietnamTime(paidTime) : '',
                    rtsTime, rtsTime ? unixToVietnamTime(rtsTime) : '',
                    deliveryTime, deliveryTime ? unixToVietnamTime(deliveryTime) : '',
                    cancelTime, cancelTime ? unixToVietnamTime(cancelTime) : '',
                    cancellationInitiator, cancelReason,
                    itemShippingProviderName,
                    userId,
                    province, district, fullAddress,
                    paymentMethodName,
                    updateTime, updateTime ? unixToVietnamTime(updateTime) : '',  // ✅ THÊM Update Time (VN)
                    productId, skuImage, itemDisplayStatus, cancelUser,
                    itemShippingProviderId, packageStatus, isGift, giftRetailPrice,
                    isCod
                ]);
            });
        }
    });

    return allRows;
}


/************ 🆕 SETUP SHEET VỚI HEADER - IMPROVED WITH SAFETY ************/
function setupSheetWithHeader() {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = 'TikTok Orders';
    var sheet = ss.getSheetByName(sheetName);

    var headers = [
        'Order ID', 'Status',
        'SKU ID', 'Seller SKU', 'Product Name', 'SKU Name',
        'Original Price', 'Platform Discount', 'Seller Discount', 'Sale Price',
        'Shipping Fee', 'Original Shipping Fee', 'Shipping Fee Seller Discount', 'Shipping Fee Platform Discount',
        'Tax', 'Total Amount',
        'Create Time (Unix)', 'Create Time (VN)',
        'Paid Time (Unix)', 'Paid Time (VN)',
        'RTS Time (Unix)', 'RTS Time (VN)',
        'Delivery Time (Unix)', 'Delivery Time (VN)',
        'Cancel Time (Unix)', 'Cancel Time (VN)',
        'Cancellation Initiator', 'Cancel Reason',
        'Shipping Provider Name',
        'User ID',
        'Province', 'District', 'Full Address',
        'Payment Method Name',
        'Update Time (Unix)', 'Update Time (VN)',
        'Product ID', 'SKU Image', 'Item Status', 'Cancel User',
        'Shipping Provider ID', 'Package Status', 'Is Gift', 'Gift Retail Price',
        'Is COD'
    ];

    // ✅ QUAN TRỌNG: Số cột này xác định phạm vi clear/write
    // Các cột từ 46 trở đi sẽ KHÔNG bị ảnh hưởng
    var numHeaderColumns = headers.length; // Currently 45 columns

    if (!sheet) {
        sheet = ss.insertSheet(sheetName);
        Logger.log('📄 Created new sheet: ' + sheetName);
    } else {
        var lastRow = sheet.getLastRow();
        if (lastRow > 0) {
            // ⚠️ CHỈ XÓA DỮ LIỆU TỪ CỘT 1-45
            // ✅ CÁC CỘT TỪ 46 TRỞ ĐI (formulas, calculations) SẼ ĐƯỢC GIỮ NGUYÊN
            sheet.getRange(1, 1, lastRow, numHeaderColumns).clearContent();
            Logger.log('🗑️ Cleared data in columns 1-' + numHeaderColumns + ' (keeping columns ' + (numHeaderColumns + 1) + '+ intact for formulas)');
        }
    }

    // Write headers chỉ vào 45 cột đầu
    sheet.getRange(1, 1, 1, numHeaderColumns).setValues([headers]);

    var headerRange = sheet.getRange(1, 1, 1, numHeaderColumns);
    headerRange.setBackground('#4285f4')
        .setFontColor('#ffffff')
        .setFontWeight('bold')
        .setHorizontalAlignment('center')
        .setVerticalAlignment('middle')
        .setWrap(true);

    sheet.setFrozenRows(1);

    Logger.log('✅ Sheet header created (' + numHeaderColumns + ' columns). Columns ' + (numHeaderColumns + 1) + '+ remain untouched.');

    return sheet;
}

/************ 🆕 GHI ROWS VÀO SHEET THEO BATCH - WITH SAFETY CHECK ************/
function writeRowsToSheet(sheet, rows, startRow) {
    if (rows.length === 0) return 0;

    var batchCount = 0;
    var totalWritten = 0;

    for (var i = 0; i < rows.length; i += ROWS_PER_BATCH) {
        var batchRows = rows.slice(i, Math.min(i + ROWS_PER_BATCH, rows.length));
        var currentStartRow = startRow + i;

        // ✅ Safety check: Đảm bảo chỉ ghi vào 45 cột đầu
        var numCols = batchRows[0].length; // Should be 45

        // ✅ Thêm retry logic
        var maxRetries = 3;
        var retryDelay = 1000;
        var success = false;

        for (var retry = 0; retry < maxRetries && !success; retry++) {
            try {
                // ⚠️ CHỈ GHI VÀO numCols CỘT ĐẦU (currently 45)
                // ✅ CÁC CỘT SAU ĐÓ (formulas) KHÔNG BỊ OVERWRITE
                sheet.getRange(currentStartRow, 1, batchRows.length, numCols).setValues(batchRows);

                // ✅ QUAN TRỌNG: Flush data ngay lập tức
                SpreadsheetApp.flush();

                success = true;
                totalWritten += batchRows.length;
                batchCount++;

                Logger.log('   📝 Batch ' + batchCount + ': Wrote ' + batchRows.length + ' rows x ' + numCols + ' cols (starting at row ' + currentStartRow + ')');

            } catch (e) {
                Logger.log('   ⚠️ Retry ' + (retry + 1) + '/' + maxRetries + ': ' + e.toString());
                if (retry < maxRetries - 1) {
                    Utilities.sleep(retryDelay);
                    retryDelay *= 2;
                } else {
                    throw e;
                }
            }
        }

        if (i + ROWS_PER_BATCH < rows.length) {
            Utilities.sleep(500);
        }
    }

    return totalWritten;
}

/************ 🆕 FORMAT TIMESTAMP COLUMNS - WITH SAFETY ************/
function formatTimestampColumns(sheet, totalRows) {
    if (totalRows < 1) return;

    // ✅ CHỈ FORMAT CÁC CỘT TIMESTAMP CỤ THỂ (NẰM TRONG 45 CỘT ĐẦU)
    // ⚠️ KHÔNG FORMAT CÁC CỘT SAU CỘT 45
    var timestampCols = [18, 20, 22, 24, 26, 32]; // All within first 45 columns

    timestampCols.forEach(function (col) {
        try {
            sheet.getRange(2, col, totalRows, 1).setNumberFormat('dd/mm/yyyy hh:mm:ss');
        } catch (e) {
            Logger.log('⚠️ Could not format column ' + col + ': ' + e.toString());
        }
    });

    Logger.log('✅ Timestamp columns formatted (cols: ' + timestampCols.join(', ') + ')');
}

/************ 🆕 AUTO RESIZE COLUMNS - WITH SAFETY ************/
function autoResizeColumns(sheet, numColumns) {
    // ✅ CHỈ RESIZE numColumns CỘT ĐẦU (currently 45)
    // ⚠️ CÁC CỘT SAU ĐÓ (formulas) GIỮ NGUYÊN WIDTH
    for (var i = 1; i <= numColumns; i++) {
        try {
            sheet.autoResizeColumn(i);
        } catch (e) {
            // Ignore errors
        }
    }
    Logger.log('✅ Columns 1-' + numColumns + ' auto-resized. Columns ' + (numColumns + 1) + '+ remain unchanged.');
}


/************ 🆕 HÀM XỬ LÝ CHÍNH - FETCH & WRITE STREAMING ************/
function fetchAndWriteOrders(startTime) {
    var progress = getProgress();
    var shopCipher;
    var nextPageToken = '';
    var currentPage = 0;
    var totalRowsWritten = 0;
    var isHeaderCreated = false;
    var sheet;

    if (progress) {
        Logger.log('🔄 Resuming from saved progress...');
        shopCipher = progress.shopCipher;
        nextPageToken = progress.nextPageToken;
        currentPage = progress.currentPage;
        totalRowsWritten = progress.totalRowsWritten;
        isHeaderCreated = progress.isHeaderCreated;

        var ss = SpreadsheetApp.getActiveSpreadsheet();
        sheet = ss.getSheetByName('TikTok Orders');

        Logger.log('   📊 Current state: Page ' + currentPage + ', ' + totalRowsWritten + ' rows written');
    } else {
        Logger.log('🚀 Starting fresh...');
        shopCipher = getFirstShopCipher();
        sheet = setupSheetWithHeader();
        isHeaderCreated = true;
    }

    var maxPages = 100;
    var hasMorePages = true;

    while (hasMorePages && currentPage < maxPages) {
        var elapsed = Date.now() - startTime;
        if (elapsed > MAX_EXECUTION_TIME) {
            Logger.log('⏱️ Approaching timeout limit, pausing...');

            saveProgress({
                nextPageToken: nextPageToken,
                currentPage: currentPage,
                totalRowsWritten: totalRowsWritten,
                shopCipher: shopCipher,
                isHeaderCreated: isHeaderCreated
            });

            createContinueTrigger();

            return {
                completed: false,
                currentPage: currentPage,
                totalRowsWritten: totalRowsWritten,
                message: 'Paused due to timeout protection'
            };
        }

        currentPage++;
        Logger.log('\n📄 Fetching page ' + currentPage + '...');

        try {
            var json = fetchOrderListPage(shopCipher, nextPageToken);

            if (json.code !== 0) {
                Logger.log('❌ API Error - code: ' + json.code + ', message: ' + json.message);
                break;
            }

            var orders = json.data.orders || [];
            Logger.log('   ✅ Got ' + orders.length + ' orders');

            if (orders.length > 0) {
                var rows = convertOrdersToRows(orders);
                Logger.log('   📊 Converted to ' + rows.length + ' rows');

                var startRow = totalRowsWritten + 2;
                var written = writeRowsToSheet(sheet, rows, startRow);
                totalRowsWritten += written;

                SpreadsheetApp.flush();

                Logger.log('   ✅ Total rows written so far: ' + totalRowsWritten);
            }

            nextPageToken = json.data.next_page_token || '';

            if (!nextPageToken) {
                Logger.log('   ✅ No more pages');
                hasMorePages = false;
            } else {
                Logger.log('   ↪ Has more pages, continuing...');
                Utilities.sleep(500);

                if (currentPage % 10 === 0) {
                    Logger.log('   ⏸️ Pausing 2s after page ' + currentPage + ' to let Sheets breathe...');
                    Utilities.sleep(2000);
                    SpreadsheetApp.flush();
                }
            }

        } catch (error) {
            Logger.log('❌ Error fetching page ' + currentPage + ': ' + error.toString());
            throw error;
        }
    }

    if (currentPage >= maxPages) {
        Logger.log('⚠️ Reached max pages limit (' + maxPages + ')');
    }

    Logger.log('\n🎉 All pages fetched and written!');

    var numHeaderColumns = 45;
    formatTimestampColumns(sheet, totalRowsWritten);
    // ⚠️ AUTO-RESIZE DISABLED - Causes timeout with large datasets (7000+ rows)
    // Users can manually resize columns by double-clicking column headers if needed
    // autoResizeColumns(sheet, numHeaderColumns);

    // ✅ TỰ ĐỘNG LƯU THỜI GIAN SYNC - KHÔNG CẦN CHẠY THỦ CÔNG
    saveLastSyncTime();

    // ✅ FINAL SORT by Create Time (Unix) ASC
    Logger.log('\n🔄 Sorting by Create Time...');
    sortSheetByCreateTime(sheet);

    clearProgress();

    return {
        completed: true,
        totalPages: currentPage,
        totalRowsWritten: totalRowsWritten,
        message: 'Successfully completed'
    };
}

/************ 🆕 TẠO TRIGGER ĐỂ TIẾP TỤC ************/
function createContinueTrigger() {
    deleteContinueTriggers();

    ScriptApp.newTrigger('continueFetchAndWrite')
        .timeBased()
        .after(60 * 1000)
        .create();

    Logger.log('⏰ Created continue trigger (will run in 1 minute)');
}

function deleteContinueTriggers() {
    var triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(function (trigger) {
        if (trigger.getHandlerFunction() === 'continueFetchAndWrite') {
            ScriptApp.deleteTrigger(trigger);
        }
    });
}


/************ 🆕 HÀM TIẾP TỤC (GỌI BỞI TRIGGER) ************/
function continueFetchAndWrite() {
    var lock = acquireLock();
    if (!lock) {
        Logger.log('⚠️ Another instance is running. Will retry...');
        return;
    }

    try {
        Logger.log('═══════════════════════════════════════');
        Logger.log('🔄 RESUMING TIKTOK ORDER FETCH');
        Logger.log('═══════════════════════════════════════\n');

        var startTime = Date.now();
        var result = fetchAndWriteOrders(startTime);

        // ✅ STORE ALERT DATA
        var alertTitle, alertMessage, shouldShowAlert = false;

        if (result.completed) {
            var duration = (Date.now() - startTime) / 1000;

            Logger.log('\n═══════════════════════════════════════');
            Logger.log('✅ FULLY COMPLETED!');
            Logger.log('   Total pages: ' + result.totalPages);
            Logger.log('   Total rows: ' + result.totalRowsWritten);
            Logger.log('   Duration: ' + duration.toFixed(2) + 's');
            Logger.log('═══════════════════════════════════════');

            deleteContinueTriggers();

            shouldShowAlert = true;
            alertTitle = '✅ Complete!';
            alertMessage = 'Successfully wrote ' + result.totalRowsWritten + ' rows from ' + result.totalPages + ' pages.';

        } else {
            Logger.log('\n⏸️ Paused again at page ' + result.currentPage);
            Logger.log('   Will continue automatically...');
        }

    } catch (error) {
        Logger.log('❌ ERROR: ' + error.toString());
        Logger.log('Stack: ' + error.stack);

        // ✅ Show error alert BEFORE releasing lock
        try {
            SpreadsheetApp.getUi().alert('❌ Error: ' + error.toString());
        } catch (e) {
            Logger.log('ℹ️ Cannot show alert: ' + e.toString());
        }

    } finally {
        // ✅ Clear custom range
        var props = PropertiesService.getScriptProperties();
        props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
        props.deleteProperty(PROPERTY_PREFIX + 'customToTime');

        if (lock) {
            lock.releaseLock();
            Logger.log('🔓 Lock released');
        }
    }

    // ✅ Script completed successfully
    Logger.log('✅ Sync function completed');
}


/************ HÀM CHECK VÀ TẠO LOCK ************/
function acquireLock() {
    var lock = LockService.getScriptLock();
    try {
        if (lock.tryLock(10000)) {
            return lock;
        } else {
            return null;
        }
    } catch (e) {
        Logger.log('❌ Error acquiring lock: ' + e.toString());
        return null;
    }
}

/************ 🆕 DIALOG ĐƠN GIẢN CHỌN DATE RANGE ************/
function showDateRangeDialog() {
    var ui = SpreadsheetApp.getUi();

    // Show preset options
    var response = ui.alert(
        '📅 Select Date Range',
        'Choose a preset or select Custom:',
        ui.ButtonSet.YES_NO_CANCEL
    );

    var daysAgo;

    if (response == ui.Button.YES) {
        // Show more options
        var presetResponse = ui.prompt(
            '📅 Quick Presets',
            'Enter number:\n' +
            '1 = Last 30 days\n' +
            '2 = Last 90 days\n' +
            '3 = Last 1 year\n' +
            '4 = Last 3 years\n' +
            '5 = Custom dates',
            ui.ButtonSet.OK_CANCEL
        );

        if (presetResponse.getSelectedButton() != ui.Button.OK) {
            return; // User cancelled
        }

        var choice = parseInt(presetResponse.getResponseText());

        if (choice == 1) {
            daysAgo = 30;
        } else if (choice == 2) {
            daysAgo = 90;
        } else if (choice == 3) {
            daysAgo = 365;
        } else if (choice == 4) {
            daysAgo = 1095;
        } else if (choice == 5) {
            // Custom dates
            var fromResponse = ui.prompt(
                'From Date',
                'Enter date in format: YYYY-MM-DD\nExample: 2024-01-01',
                ui.ButtonSet.OK_CANCEL
            );

            if (fromResponse.getSelectedButton() != ui.Button.OK) return;

            var toResponse = ui.prompt(
                'To Date',
                'Enter date in format: YYYY-MM-DD\nExample: 2024-12-31',
                ui.ButtonSet.OK_CANCEL
            );

            if (toResponse.getSelectedButton() != ui.Button.OK) return;

            var fromDate = new Date(fromResponse.getResponseText());
            var toDate = new Date(toResponse.getResponseText());

            if (isNaN(fromDate.getTime()) || isNaN(toDate.getTime())) {
                ui.alert('❌ Invalid date format. Please use YYYY-MM-DD');
                return;
            }

            if (fromDate > toDate) {
                ui.alert('❌ From date must be before To date');
                return;
            }

            saveDateRange(fromDate, toDate);

            ui.alert(
                '✅ Date Range Saved',
                'From: ' + fromDate.toDateString() + '\n' +
                'To: ' + toDate.toDateString() + '\n\n' +
                'Now click "▶️ Start Fetch" from menu to begin.',
                ui.ButtonSet.OK
            );
            return;
        } else {
            ui.alert('❌ Invalid choice. Please enter 1-5');
            return;
        }

    } else if (response == ui.Button.NO) {
        // Default: 3 years
        daysAgo = 1095;
    } else {
        return; // User cancelled
    }

    // Calculate dates for preset
    var toDate = new Date();
    var fromDate = new Date();
    fromDate.setDate(toDate.getDate() - daysAgo);

    saveDateRange(fromDate, toDate);

    ui.alert(
        '✅ Date Range Saved',
        'Last ' + daysAgo + ' days\n' +
        'From: ' + fromDate.toDateString() + '\n' +
        'To: ' + toDate.toDateString() + '\n\n' +
        'Now click "▶️ Start Fetch" from menu to begin.',
        ui.ButtonSet.OK
    );
}

/************ 🆕 LƯU DATE RANGE ************/
function saveDateRange(fromDate, toDate) {
    var fromTimestamp = Math.floor(fromDate.getTime() / 1000);
    var toTimestamp = Math.floor(toDate.getTime() / 1000);

    var props = PropertiesService.getScriptProperties();
    props.setProperty(PROPERTY_PREFIX + 'customFromTime', String(fromTimestamp));
    props.setProperty(PROPERTY_PREFIX + 'customToTime', String(toTimestamp));
    props.setProperty(PROPERTY_PREFIX + 'pendingFetch', 'true');

    Logger.log('✅ Date range saved: ' + fromDate + ' to ' + toDate);
}

/************ 🆕 START PENDING FETCH ************/
function startPendingFetch() {
    var props = PropertiesService.getScriptProperties();
    var hasPending = props.getProperty(PROPERTY_PREFIX + 'pendingFetch') === 'true';
    var hasCustomRange = props.getProperty(PROPERTY_PREFIX + 'customFromTime') !== null;

    if (!hasPending || !hasCustomRange) {
        SpreadsheetApp.getUi().alert(
            '⚠️ No Pending Fetch',
            'Please configure date range first using "Fetch All Orders" menu.',
            SpreadsheetApp.getUi().ButtonSet.OK
        );
        return;
    }

    // Clear pending flag
    props.deleteProperty(PROPERTY_PREFIX + 'pendingFetch');

    Logger.log('🚀 Starting pending fetch...');

    // Start fetch immediately
    mainFetchAllOrders();
}

/************ 🆕 HÀM MAIN - BẮT ĐẦU FETCH & WRITE ************/
function mainFetchAllOrders() {
    // ✅ CHECK IF CALLED FROM DIALOG (has custom range set)
    var props = PropertiesService.getScriptProperties();
    var hasCustomRange = props.getProperty(PROPERTY_PREFIX + 'customFromTime') !== null;

    // If no custom range, show dialog first
    if (!hasCustomRange) {
        showDateRangeDialog();
        return;
    }

    var lock = acquireLock();
    if (!lock) {
        Logger.log('⚠️ Another instance is already running. Exiting...');
        // Clear custom range
        props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
        props.deleteProperty(PROPERTY_PREFIX + 'customToTime');
        return;
    }

    try {
        setSyncStatus('BUSY'); // 🚦 Đặt trạng thái bận
        Logger.clear();

        Logger.log('═══════════════════════════════════════');
        Logger.log('🛍️ TIKTOK SHOP - FETCH ALL ORDERS');
        Logger.log('═══════════════════════════════════════\n');

        var startTime = Date.now();
        var result = fetchAndWriteOrders(startTime);

        // ... existing alert logic ...
    } catch (error) {
        Logger.log('❌ ERROR: ' + error.toString());
        alertTitle = '❌ Error';
        alertMessage = error.toString();
    } finally {
        setSyncStatus('READY'); // 🟢 Giải phóng trạng thái
        // ✅ Clear custom range
        props.deleteProperty(PROPERTY_PREFIX + 'customFromTime');
        props.deleteProperty(PROPERTY_PREFIX + 'customToTime');

        if (lock) {
            lock.releaseLock();
            Logger.log('🔓 Lock released');
        }
    }
}


/************ HÀM TẠO MENU TRONG GOOGLE SHEET ************/
function onOpen() {
    var ui = SpreadsheetApp.getUi();
    ui.createMenu('🛍️ TikTok Shop')
        .addItem('📥 Fetch All Orders', 'mainFetchAllOrders')
        .addItem('▶️ Start Fetch', 'startPendingFetch')
        .addSeparator()
        .addItem('🔄 Sync Updated Orders', 'syncIncrementalOrders')
        .addSeparator()
        .addItem('⏰ Enable Auto Sync', 'setupDailySync')
        .addItem('⏹️ Disable Auto Sync', 'removeDailySync')
        .addItem('👁️ View Auto Sync', 'viewAutoSyncTriggers')  // ✅ NEW
        .addSeparator()
        .addItem('🔑 View Access Token', 'viewCurrentAccessToken')  // ✅ NEW
        .addSeparator()
        .addItem('🔁 Resume (Manual)', 'continueFetchAndWrite')
        .addItem('⚙️ View Logs', 'showLogs')
        .addItem('🗑️ Clear All Data', 'clearAllData')
        .addItem('🔍 Debug: View Properties', 'debugViewAllProperties')
        .addToUi();
}

function showLogs() {
    var ui = SpreadsheetApp.getUi();
    ui.alert('📋 Logs', 'Check: Extensions → Apps Script → Execution log', ui.ButtonSet.OK);
}

function clearAllData() {
    var ui = SpreadsheetApp.getUi();
    var response = ui.alert(
        '⚠️ Confirm',
        'This will clear:\n- All saved progress\n- All triggers\n\nContinue?',
        ui.ButtonSet.YES_NO
    );

    if (response === ui.Button.YES) {
        clearProgress();
        deleteContinueTriggers();
        ui.alert('✅ Cleared', 'All progress and triggers have been cleared.', ui.ButtonSet.OK);
    }
}

/************ 🆕 LƯU THỜI GIAN SYNC CUỐI CÙNG ************/
function saveLastSyncTime() {
    var props = PropertiesService.getScriptProperties();
    var timestamp = Math.floor(Date.now() / 1000);
    props.setProperty(PROPERTY_PREFIX + 'lastSyncTime', String(timestamp));
    Logger.log('💾 Saved last sync time: ' + timestamp);
}

function getLastSyncTime() {
    var props = PropertiesService.getScriptProperties();
    var lastSync = props.getProperty(PROPERTY_PREFIX + 'lastSyncTime');
    return lastSync ? parseInt(lastSync) : null;
}

/************ 🆕 GET CREATE TIME RANGE FOR SYNC ************/
function getCreateTimeRange(sheet) {
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
        throw new Error('No data in sheet. Please run "Fetch All Orders" first.');
    }
    
    // Get all Create Time (Unix) values (Column 17, index 16)
    var createTimeRange = sheet.getRange(2, 17, lastRow - 1, 1);
    var createTimeValues = createTimeRange.getValues();
    
    // Find max create time
    var maxCreateTime = 0;
    for (var i = 0; i < createTimeValues.length; i++) {
        var createTime = createTimeValues[i][0];
        if (createTime && createTime > maxCreateTime) {
            maxCreateTime = createTime;
        }
    }
    
    if (maxCreateTime === 0) {
        throw new Error('No valid Create Time found in sheet.');
    }
    
    var BUFFER_DAYS = 40;
    var fromTime = maxCreateTime - (BUFFER_DAYS * 24 * 60 * 60);
    var toTime = Math.floor(Date.now() / 1000);
    
    Logger.log('📅 Sync Range:');
    Logger.log('   Max Create Time: ' + new Date(maxCreateTime * 1000));
    Logger.log('   From: ' + new Date(fromTime * 1000) + ' (' + BUFFER_DAYS + '-day buffer)');
    Logger.log('   To: ' + new Date(toTime * 1000));
    
    return {
        fromTime: fromTime,
        toTime: toTime,
        maxCreateTime: maxCreateTime
    };
}

/************ 🆕 DELETE ORDERS IN CREATE TIME RANGE - OPTIMIZED ************/
/**
 * OPTIMIZED: Sử dụng chiến lược "filter and rewrite" thay vì xóa từng row
 * - Đọc toàn bộ data 1 lần
 * - Filter giữ lại rows NGOÀI range
 * - Clear và write lại 1 lần
 * 
 * Giải quyết vấn đề timeout khi có nhiều rows (3000+ rows)
 */
function deleteOrdersInRange(sheet, fromTime, toTime) {
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    
    if (lastRow <= 1) return { deletedCount: 0, keptRows: [] };
    
    // Step 1: Đọc toàn bộ data (chỉ cột 1-45, không đọc formula columns)
    var numDataCols = Math.min(45, lastCol);
    var dataRange = sheet.getRange(2, 1, lastRow - 1, numDataCols);
    var allValues = dataRange.getValues();
    
    Logger.log('   📊 Scanning ' + allValues.length + ' rows...');
    
    // Step 2: Filter - giữ lại rows NGOÀI range cần xóa
    var rowsToKeep = [];
    var deletedCount = 0;
    
    for (var i = 0; i < allValues.length; i++) {
        var createTime = allValues[i][16]; // Create Time (Unix) - Column 17, index 16
        
        if (createTime >= fromTime && createTime <= toTime) {
            // Row nằm trong range → sẽ bị xóa
            deletedCount++;
        } else {
            // Row nằm ngoài range → giữ lại
            rowsToKeep.push(allValues[i]);
        }
    }
    
    if (deletedCount === 0) {
        Logger.log('   ℹ️ No orders to delete in range');
        return { deletedCount: 0, keptRows: null };
    }
    
    Logger.log('   🗑️ Found ' + deletedCount + ' rows to delete, keeping ' + rowsToKeep.length + ' rows');
    
    // Step 3: Clear vùng data cũ (1 lần, nhanh hơn nhiều so với deleteRow nhiều lần)
    Logger.log('   🧹 Clearing old data...');
    dataRange.clearContent();
    
    // Step 4: Write lại rows được giữ lại (nếu có)
    if (rowsToKeep.length > 0) {
        Logger.log('   📝 Writing back ' + rowsToKeep.length + ' kept rows...');
        sheet.getRange(2, 1, rowsToKeep.length, numDataCols).setValues(rowsToKeep);
    }
    
    SpreadsheetApp.flush();
    Logger.log('   ✅ Deleted ' + deletedCount + ' rows (kept ' + rowsToKeep.length + ' rows outside range)');
    
    return { deletedCount: deletedCount, keptRows: rowsToKeep };
}

/************ 🆕 FETCH ORDERS BY CREATE TIME RANGE ************/
function fetchOrderListPageByCreateTime(shopCipher, pageToken, fromTime, toTime) {
    var timestamp = Math.floor(Date.now() / 1000);

    var queryParams = {
        app_key: APP_KEY,
        timestamp: timestamp,
        page_size: 100,
        sort_field: 'create_time',
        sort_order: 'ASC',
        shop_cipher: shopCipher
    };

    if (pageToken) {
        queryParams.page_token = pageToken;
    }

    var path = '/order/202309/orders/search';
    var contentType = 'application/json';

    var bodyObj = {
        create_time_ge: fromTime,  // ✅ Use create_time range
        create_time_lt: toTime
    };

    var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, contentType);
    queryParams.sign = sign;

    var queryStr = Object.keys(queryParams)
        .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]); })
        .join('&');
    var url = BASE_URL + path + '?' + queryStr;

    var headers = {
        'content-type': contentType,
        'x-tts-access-token': getLatestAccessToken()
    };

    var options = {
        method: 'post',
        headers: headers,
        payload: JSON.stringify(bodyObj),
        muteHttpExceptions: true
    };

    var res = UrlFetchApp.fetch(url, options);

    if (res.getResponseCode() !== 200) {
        throw new Error('GetOrderList failed: ' + res.getContentText());
    }

    return JSON.parse(res.getContentText());
}


/************ ❌ DEPRECATED - Use fetchOrderListPageByCreateTime() instead ************/
/************ 🆕 FETCH CHỈ ORDERS ĐÃ THAY ĐỔI ************/
function fetchUpdatedOrdersPage(shopCipher, pageToken, updateTimeFrom) {
    var timestamp = Math.floor(Date.now() / 1000);

    var queryParams = {
        app_key: APP_KEY,
        timestamp: timestamp,
        page_size: 100,
        sort_field: 'update_time',
        sort_order: 'ASC',  // ✅ ASCENDING: Orders cũ nhất trước
        shop_cipher: shopCipher
    };

    if (pageToken) {
        queryParams.page_token = pageToken;
    }

    var path = '/order/202309/orders/search';
    var contentType = 'application/json';

    var now = Math.floor(Date.now() / 1000);

    var bodyObj = {
        update_time_ge: updateTimeFrom,  // ✅ Chỉ lấy orders update sau thời điểm này
        update_time_lt: now
    };

    var sign = generateSign(APP_SECRET, BASE_URL, path, queryParams, bodyObj, contentType);
    queryParams.sign = sign;

    var queryStr = Object.keys(queryParams)
        .map(function (k) { return encodeURIComponent(k) + '=' + encodeURIComponent(queryParams[k]); })
        .join('&');
    var url = BASE_URL + path + '?' + queryStr;

    var headers = {
        'content-type': contentType,
        'x-tts-access-token': getLatestAccessToken() // ✅ Dynamic token
    };

    var options = {
        method: 'post',
        headers: headers,
        payload: JSON.stringify(bodyObj),
        muteHttpExceptions: true
    };

    var res = UrlFetchApp.fetch(url, options);

    if (res.getResponseCode() !== 200) {
        throw new Error('GetOrderList failed: ' + res.getContentText());
    }

    return JSON.parse(res.getContentText());
}


/************ ❌ DEPRECATED - No longer used with new Create Time range sync ************/
/************ 🆕 TÌM VÀ CẬP NHẬT ORDER TRONG SHEET ************/
function updateOrderInSheet(sheet, orderId, newRows) {
    var dataRange = sheet.getDataRange();
    var values = dataRange.getValues();

    var updatedCount = 0;
    var rowsToDelete = [];

    // Tìm tất cả rows có order ID này (có thể nhiều rows nếu order có nhiều items)
    for (var i = 1; i < values.length; i++) { // Bỏ qua header row
        if (values[i][0] === orderId) {
            rowsToDelete.push(i + 1); // +1 vì sheet index bắt đầu từ 1
        }
    }

    if (rowsToDelete.length > 0) {
        // Xóa các rows cũ (xóa từ dưới lên để không bị lệch index)
        for (var j = rowsToDelete.length - 1; j >= 0; j--) {
            sheet.deleteRow(rowsToDelete[j]);
        }

        // Insert rows mới vào vị trí của row đầu tiên
        var insertRow = rowsToDelete[0];
        sheet.insertRowsAfter(insertRow - 1, newRows.length);
        sheet.getRange(insertRow, 1, newRows.length, newRows[0].length).setValues(newRows);

        updatedCount = newRows.length;
        Logger.log('   ✏️ Updated Order ' + orderId + ': Replaced ' + rowsToDelete.length + ' rows with ' + newRows.length + ' rows');
    } else {
        // Order không tồn tại, append vào cuối
        var lastRow = sheet.getLastRow();
        sheet.getRange(lastRow + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
        updatedCount = newRows.length;
        Logger.log('   ➕ Added new Order ' + orderId + ': ' + newRows.length + ' rows');
    }

    return updatedCount;
}


/************ 🆕 AUTO SYNC - CREATE TIME RANGE STRATEGY ************/
function syncIncrementalOrders() {
    var lock = acquireLock();
    if (!lock) {
        Logger.log('⚠️ Another instance is already running. Exiting...');
        return;
    }

    var isManualRun = false;
    try {
        SpreadsheetApp.getUi();
        isManualRun = true;
    } catch (e) {
        isManualRun = false;
    }

    try {
        setSyncStatus('BUSY');
        Logger.log('═══════════════════════════════════════');
        Logger.log('🔄 AUTO SYNC - CREATE TIME RANGE (40 DAYS)');
        Logger.log('═══════════════════════════════════════\n');

        var startTime = Date.now();
        
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheet = ss.getSheetByName('TikTok Orders');

        if (!sheet) {
            throw new Error('Sheet "TikTok Orders" not found. Please run "Fetch All Orders" first.');
        }

        // Step 1: Get create time range
        var range = getCreateTimeRange(sheet);
        
        // Step 2: Delete orders in range (using optimized filter-and-rewrite)
        var deleteResult = deleteOrdersInRange(sheet, range.fromTime, range.toTime);
        var deletedCount = deleteResult.deletedCount;
        
        // Step 3: Fetch fresh data from API
        var shopCipher = getFirstShopCipher();
        var nextPageToken = '';
        var currentPage = 0;
        var totalRowsWritten = 0;
        var maxPages = 100;

        while (currentPage < maxPages) {
            currentPage++;
            Logger.log('\n📄 Fetching page ' + currentPage + '...');

            var json = fetchOrderListPageByCreateTime(shopCipher, nextPageToken, range.fromTime, range.toTime);

            if (json.code !== 0) {
                Logger.log('❌ API Error - code: ' + json.code + ', message: ' + json.message);
                break;
            }

            var orders = json.data.orders || [];
            Logger.log('   ✅ Got ' + orders.length + ' orders');

            if (orders.length > 0) {
                var rows = convertOrdersToRows(orders);
                var lastRow = sheet.getLastRow();
                var startRow = lastRow + 1;
                
                var written = writeRowsToSheet(sheet, rows, startRow);
                totalRowsWritten += written;
                
                Logger.log('   ✅ Total rows written so far: ' + totalRowsWritten);
            }

            nextPageToken = json.data.next_page_token || '';

            if (!nextPageToken) {
                Logger.log('   ✅ No more pages');
                break;
            }
            
            Utilities.sleep(500);
        }

        // Step 4: Sort by Create Time
        Logger.log('\n🔄 Sorting by Create Time...');
        sortSheetByCreateTime(sheet);
        
        // Step 5: Format timestamp columns
        var lastRow = sheet.getLastRow();
        if (lastRow > 1) {
            formatTimestampColumns(sheet, lastRow - 1);
        }

        // Step 6: Save sync time
        saveLastSyncTime();

        var duration = (Date.now() - startTime) / 1000;

        Logger.log('\n╔════════════════════════════════════════╗');
        Logger.log('✅ AUTO SYNC COMPLETED');
        Logger.log('   Deleted: ' + deletedCount + ' orders');
        Logger.log('   Fetched: ' + totalRowsWritten + ' rows');
        Logger.log('   Pages: ' + currentPage);
        Logger.log('   Duration: ' + duration.toFixed(2) + 's');
        Logger.log('╚════════════════════════════════════════╝');

        if (isManualRun) {
            SpreadsheetApp.getUi().alert(
                '✅ Auto Sync Completed\n\n' +
                'Deleted: ' + deletedCount + ' orders\n' +
                'Fetched: ' + totalRowsWritten + ' rows\n' +
                'Duration: ' + duration.toFixed(2) + 's'
            );
        }

    } catch (error) {
        Logger.log('❌ ERROR: ' + error.toString());
        if (isManualRun) {
            SpreadsheetApp.getUi().alert('❌ Error: ' + error.toString());
        }
    } finally {
        setSyncStatus('READY');
        if (lock) {
            lock.releaseLock();
            Logger.log('🔓 Lock released');
        }
    }
    Logger.log('✅ Sync function completed');
}

/************ 🆕 SETUP AUTO SYNC - SIMPLE DIALOG ************/
function setupDailySync() {
    var ui = SpreadsheetApp.getUi();

    // Bước 1: Chọn loại trigger
    var typeResponse = ui.prompt(
        '⏰ Setup Auto Sync',
        'Choose sync interval type:\n\n' +
        '1 = Every X Minutes (starts now)\n' +
        '2 = Every X Hours (starts now)\n' +
        '3 = Every X Days (runs at 2:00 AM)\n\n' +
        'Enter number (1-3):',
        ui.ButtonSet.OK_CANCEL
    );

    if (typeResponse.getSelectedButton() != ui.Button.OK) {
        return; // User cancelled
    }

    var typeChoice = parseInt(typeResponse.getResponseText());

    if (typeChoice < 1 || typeChoice > 3 || isNaN(typeChoice)) {
        ui.alert('❌ Invalid choice. Please enter 1, 2, or 3');
        return;
    }

    // Bước 2: Nhập interval value
    var promptText, minValue, maxValue, type;

    if (typeChoice == 1) {
        promptText = 'Enter interval in MINUTES (1-1440):';
        minValue = 1;
        maxValue = 1440;
        type = 'minutes';
    } else if (typeChoice == 2) {
        promptText = 'Enter interval in HOURS (1-24):';
        minValue = 1;
        maxValue = 24;
        type = 'hours';
    } else {
        promptText = 'Enter interval in DAYS (1-365):\n(Will run at 2:00 AM)';
        minValue = 1;
        maxValue = 365;
        type = 'days';
    }

    var valueResponse = ui.prompt(
        '⏰ Setup Auto Sync',
        promptText,
        ui.ButtonSet.OK_CANCEL
    );

    if (valueResponse.getSelectedButton() != ui.Button.OK) {
        return; // User cancelled
    }

    var value = parseInt(valueResponse.getResponseText());

    if (isNaN(value) || value < minValue || value > maxValue) {
        ui.alert('❌ Invalid value. Must be between ' + minValue + ' and ' + maxValue);
        return;
    }

    // Bước 3: Tạo trigger
    try {
        var message = createAutoSyncTrigger(type, value);
        ui.alert('✅ Success!', message, ui.ButtonSet.OK);
    } catch (error) {
        ui.alert('❌ Error', 'Failed to create trigger: ' + error.toString(), ui.ButtonSet.OK);
    }
}

/************ 🆕 TẠO AUTO SYNC TRIGGER ************/
function createAutoSyncTrigger(type, value) {
    // Xóa tất cả trigger cũ của syncIncrementalOrders
    var triggers = ScriptApp.getProjectTriggers();
    var removedCount = 0;

    triggers.forEach(function (trigger) {
        if (trigger.getHandlerFunction() === 'syncIncrementalOrders') {
            ScriptApp.deleteTrigger(trigger);
            removedCount++;
        }
    });

    if (removedCount > 0) {
        Logger.log('🗑️ Removed ' + removedCount + ' old sync trigger(s)');
    }

    var trigger;
    var message;

    if (type === 'minutes') {
        trigger = ScriptApp.newTrigger('syncIncrementalOrders')
            .timeBased()
            .everyMinutes(value)
            .create();
        message = 'Syncs every ' + value + ' minute(s)\nStarts from now.';

    } else if (type === 'hours') {
        trigger = ScriptApp.newTrigger('syncIncrementalOrders')
            .timeBased()
            .everyHours(value)
            .create();
        message = 'Syncs every ' + value + ' hour(s)\nStarts from now.';

    } else if (type === 'days') {
        trigger = ScriptApp.newTrigger('syncIncrementalOrders')
            .timeBased()
            .everyDays(value)
            .atHour(2)
            .create();
        message = 'Syncs every ' + value + ' day(s)\nRuns at 2:00 AM.';
    } else {
        throw new Error('Invalid trigger type: ' + type);
    }

    Logger.log('✅ Auto sync trigger created: ' + type + ' = ' + value);

    return message;
}

function removeDailySync() {
    var triggers = ScriptApp.getProjectTriggers();
    var removed = 0;

    triggers.forEach(function (trigger) {
        if (trigger.getHandlerFunction() === 'syncIncrementalOrders') {
            ScriptApp.deleteTrigger(trigger);
            removed++;
        }
    });

    Logger.log('🗑️ Removed ' + removed + ' daily sync triggers');

    SpreadsheetApp.getUi().alert(
        '✅ Auto Sync Disabled',
        'Removed ' + removed + ' daily sync triggers',
        SpreadsheetApp.getUi().ButtonSet.OK
    );
}

/************ 🆕 VIEW: Display current access_token ************/
function viewCurrentAccessToken() {
    var ui = SpreadsheetApp.getUi();

    try {
        var accessToken = getLatestAccessToken();

        // Get expire time info
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheet = ss.getSheetByName('RefreshAccessToken(Link)');
        var dataRange = sheet.getDataRange();
        var values = dataRange.getValues();

        var latestRow = null;
        var latestExpireTime = null;

        for (var i = 1; i < values.length; i++) {
            var expireTimeCell = values[i][5]; // Column F
            if (!expireTimeCell) continue;

            var expireTime = (expireTimeCell instanceof Date) ? expireTimeCell : new Date(expireTimeCell);
            if (isNaN(expireTime.getTime())) continue;

            if (!latestExpireTime || expireTime > latestExpireTime) {
                latestExpireTime = expireTime;
                latestRow = i;
            }
        }

        var refreshTime = values[latestRow][0] || 'N/A'; // Column A - timestamp_call

        var maskedToken = accessToken.substring(0, 12) + '...' + accessToken.substring(accessToken.length - 12);

        ui.alert(
            '🔑 Current Access Token',
            'Token (masked): ' + maskedToken + '\n\n' +
            'Full token: ' + accessToken + '\n\n' +
            'Refreshed at: ' + refreshTime + '\n' +
            'Expires at: ' + latestExpireTime + '\n\n' +
            'Source: Sheet "RefreshAccessToken(Link)"',
            ui.ButtonSet.OK
        );

    } catch (error) {
        ui.alert(
            '❌ Error',
            'Failed to get access token:\n\n' + error.message + '\n\n' +
            'Please check:\n' +
            '1. Sheet "RefreshAccessToken(Link)" exists\n' +
            '2. IMPORTRANGE is working\n' +
            '3. Data is being refreshed',
            ui.ButtonSet.OK
        );
    }
}


/************ 🆕 VIEW: Display active auto sync triggers ************/
function viewAutoSyncTriggers() {
    var ui = SpreadsheetApp.getUi();

    try {
        var triggers = ScriptApp.getProjectTriggers();
        var syncTriggers = [];

        triggers.forEach(function (trigger) {
            if (trigger.getHandlerFunction() === 'syncIncrementalOrders') {
                var eventType = trigger.getEventType();

                if (eventType === ScriptApp.EventType.CLOCK) {
                    // Time-based trigger
                    var triggerSource = trigger.getTriggerSource();

                    if (triggerSource === ScriptApp.TriggerSource.CLOCK) {
                        syncTriggers.push({
                            id: trigger.getUniqueId(),
                            handler: trigger.getHandlerFunction(),
                            type: 'Time-based'
                        });
                    }
                }
            }
        });

        if (syncTriggers.length === 0) {
            ui.alert(
                'ℹ️ No Auto Sync Triggers',
                'No automatic sync triggers found.\n\n' +
                'To enable auto sync:\n' +
                '1. Click "⏰ Enable Auto Sync" from menu\n' +
                '2. Choose interval (minutes/hours/days)',
                ui.ButtonSet.OK
            );
            return;
        }

        var message = 'Found ' + syncTriggers.length + ' active auto sync trigger(s):\n\n';

        syncTriggers.forEach(function (trigger, index) {
            message += (index + 1) + '. ' + trigger.handler + '\n';
            message += '   Type: ' + trigger.type + '\n';
            message += '   ID: ' + trigger.id.substring(0, 16) + '...\n\n';
        });

        message += 'To disable auto sync:\n';
        message += 'Click "⏹️ Disable Auto Sync" from menu';

        ui.alert(
            '⏰ Active Auto Sync Triggers',
            message,
            ui.ButtonSet.OK
        );

    } catch (error) {
        ui.alert(
            '❌ Error',
            'Failed to retrieve triggers:\n\n' + error.toString(),
            ui.ButtonSet.OK
        );
    }
}

/************ 🆕 OPTIMIZED: Build Order Index for Fast Lookup ************/
function buildOrderIndex(sheet) {
    var dataRange = sheet.getDataRange();
    var values = dataRange.getValues();
    var orderIndex = {};

    // Skip header row (index 0)
    for (var i = 1; i < values.length; i++) {
        var orderId = values[i][0]; // Column A = Order ID
        if (!orderId) continue;

        if (!orderIndex[orderId]) {
            // Store row numbers AND Update Time from FIRST row of this order
            orderIndex[orderId] = {
                rows: [],
                updateTime: values[i][48] || 0 // Column 48 = Update Time (Unix)
            };
        }
        orderIndex[orderId].rows.push(i + 1); // Store sheet row number (1-based)
    }

    Logger.log('📊 Built index for ' + Object.keys(orderIndex).length + ' unique orders');
    return orderIndex;
}

/************ 🆕 Compare and Categorize Orders ************/
function compareAndCategorizeOrders(ordersFromAPI, orderIndex) {
    var ordersToReplace = [];
    var ordersToAppend = [];
    var ordersSkipped = 0;

    ordersFromAPI.forEach(function (order) {
        var orderId = order.id;
        var updateTimeFromAPI = order.update_time || 0;

        if (orderIndex[orderId]) {
            // Order exists in sheet
            var updateTimeInSheet = orderIndex[orderId].updateTime;

            if (updateTimeFromAPI > updateTimeInSheet) {
                // API has newer data → REPLACE
                ordersToReplace.push({
                    order: order,
                    oldRows: orderIndex[orderId].rows // Rows to delete
                });
            } else {
                // Sheet is up-to-date → SKIP
                ordersSkipped++;
            }
        } else {
            // New order → APPEND
            ordersToAppend.push(order);
        }
    });

    Logger.log('   📊 Categorized: ' + ordersToReplace.length + ' to replace, ' +
        ordersToAppend.length + ' to append, ' + ordersSkipped + ' skipped');

    return {
        toReplace: ordersToReplace,
        toAppend: ordersToAppend,
        skipped: ordersSkipped
    };
}

/************ 🆕 SORT SHEET BY CREATE TIME ************/
function sortSheetByCreateTime(sheet) {
    var lastRow = sheet.getLastRow();
    if (lastRow <= 1) return; // No data rows

    var dataRange = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());

    // Sort by Create Time (Unix) ASC (column 17)
    dataRange.sort({ column: 17, ascending: true });

    SpreadsheetApp.flush();
    Logger.log('   ✅ Sheet sorted by Create Time (Unix) ASC');
}

/************ 🆕 OPTIMIZED: Batch Update Orders (ATOMIC VERSION) ************/
function batchUpdateOrders(sheet, categorizedOrders) {
    var toReplace = categorizedOrders.toReplace;
    var toAppend = categorizedOrders.toAppend;
    
    if (toReplace.length === 0 && toAppend.length === 0) {
        return { replaced: 0, appended: 0, totalRows: 0 };
    }

    // Lấy toàn bộ dữ liệu hiện tại
    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    var allData = (lastRow > 1) ? sheet.getRange(2, 1, lastRow - 1, lastCol).getValues() : [];
    
    // Tạo Set các row indices cần thay thế (1-based sheet row number -> 0-based array index)
    var rowsToDeleteIndices = [];
    toReplace.forEach(function(item) {
        item.oldRows.forEach(function(rowNum) {
            rowsToDeleteIndices.push(rowNum - 2); 
        });
    });
    var deleteSet = new Set(rowsToDeleteIndices);

    // Bước 1: Giữ lại những dòng KHÔNG bị thay thế
    var finalRows = allData.filter(function(row, idx) {
        return !deleteSet.has(idx);
    });

    // Bước 2: Thêm các dòng MỚI (bao gồm cả dòng cập nhật và dòng append)
    var updatedOrders = toReplace.map(function(item) { return item.order; });
    var appendedOrders = toAppend;
    var newRowsFromAPI = convertOrdersToRows(updatedOrders.concat(appendedOrders));
    
    finalRows = finalRows.concat(newRowsFromAPI);

    // Bước 3: Ghi đè lại toàn bộ sheet (Atomic update)
    if (lastRow > 1) {
        // Xóa sạch vùng dữ liệu cũ (chỉ các cột dữ liệu 1-45)
        sheet.getRange(2, 1, lastRow - 1, Math.min(45, lastCol)).clearContent();
    }
    
    if (finalRows.length > 0) {
        // Ghi lại dữ liệu mới theo batch
        var BATCH_SIZE = 4000;
        for (var i = 0; i < finalRows.length; i += BATCH_SIZE) {
            var chunk = finalRows.slice(i, Math.min(i + BATCH_SIZE, finalRows.length));
            sheet.getRange(i + 2, 1, chunk.length, chunk[0].length).setValues(chunk);
        }
    }

    SpreadsheetApp.flush();
    
    return {
        replaced: toReplace.length,
        appended: toAppend.length,
        totalRows: finalRows.length
    };
}

/**
 * Cập nhật trạng thái đồng bộ để Project B biết đường mà chờ
 */
function setSyncStatus(status) {
    try {
        var ss = SpreadsheetApp.getActiveSpreadsheet();
        var sheetName = "Sync Processing Status";
        var sheet = ss.getSheetByName(sheetName);
        if (!sheet) {
            sheet = ss.insertSheet(sheetName);
            sheet.getRange("A1").setValue("Status");
            sheet.hideSheet(); // Ẩn sheet này đi cho gọn
        }
        sheet.getRange("A2").setValue(status);
        SpreadsheetApp.flush();
        Logger.log('🚦 Sync Status updated to: ' + status);
    } catch (e) {
        Logger.log('⚠️ Error setting status: ' + e.message);
    }
}

/************ 🆕 SAVE/LOAD SYNC PROGRESS ************/
function saveSyncProgress(data) {
    var props = PropertiesService.getScriptProperties();
    props.setProperty(PROPERTY_PREFIX + 'syncPageToken', data.nextPageToken || '');
    props.setProperty(PROPERTY_PREFIX + 'syncCurrentPage', String(data.currentPage));
    props.setProperty(PROPERTY_PREFIX + 'syncTotalUpdated', String(data.totalUpdated));
    props.setProperty(PROPERTY_PREFIX + 'syncShopCipher', data.shopCipher);
    props.setProperty(PROPERTY_PREFIX + 'syncFromTime', String(data.syncFromTime));
    props.setProperty(PROPERTY_PREFIX + 'syncNeedsDedupe', 'true'); // Flag for cleanup
}

function getSyncProgress() {
    var props = PropertiesService.getScriptProperties();
    var token = props.getProperty(PROPERTY_PREFIX + 'syncPageToken');

    if (token === null) return null;

    return {
        nextPageToken: token,
        currentPage: parseInt(props.getProperty(PROPERTY_PREFIX + 'syncCurrentPage') || '0'),
        totalUpdated: parseInt(props.getProperty(PROPERTY_PREFIX + 'syncTotalUpdated') || '0'),
        shopCipher: props.getProperty(PROPERTY_PREFIX + 'syncShopCipher'),
        syncFromTime: parseInt(props.getProperty(PROPERTY_PREFIX + 'syncFromTime') || '0'),
        needsDedupe: props.getProperty(PROPERTY_PREFIX + 'syncNeedsDedupe') === 'true'
    };
}

function clearSyncProgress() {
    var props = PropertiesService.getScriptProperties();
    var syncKeys = [
        PROPERTY_PREFIX + 'syncPageToken',
        PROPERTY_PREFIX + 'syncCurrentPage',
        PROPERTY_PREFIX + 'syncTotalUpdated',
        PROPERTY_PREFIX + 'syncShopCipher',
        PROPERTY_PREFIX + 'syncFromTime',
        PROPERTY_PREFIX + 'syncNeedsDedupe'
    ];

    syncKeys.forEach(function (key) {
        if (props.getProperty(key) !== null) {
            props.deleteProperty(key);
        }
    });

    Logger.log('🗑️ Cleared sync progress');
}

/************ 🆕 CREATE CONTINUE SYNC TRIGGER ************/
function createContinueSyncTrigger() {
    deleteContinueSyncTriggers();

    ScriptApp.newTrigger('continueSyncIncrementalOrders')
        .timeBased()
        .after(60 * 1000)
        .create();

    Logger.log('⏰ Created continue sync trigger (will run in 1 minute)');
}

function deleteContinueSyncTriggers() {
    var triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(function (trigger) {
        if (trigger.getHandlerFunction() === 'continueSyncIncrementalOrders') {
            ScriptApp.deleteTrigger(trigger);
        }
    });
}

/************ 🆕 MAIN SYNC WITH SMART REPLACE STRATEGY ************/
function syncIncrementalOrdersOptimized(startTime) {
    var progress = getSyncProgress();
    var shopCipher, nextPageToken = '', currentPage = 0, syncFromTime;
    var totalReplaced = 0, totalAppended = 0, totalSkipped = 0;

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName('TikTok Orders');

    if (!sheet) {
        throw new Error('Sheet "TikTok Orders" not found. Please run "Fetch All Orders" first.');
    }

    if (progress) {
        Logger.log('🔄 Resuming sync from page ' + progress.currentPage);
        shopCipher = progress.shopCipher;
        nextPageToken = progress.nextPageToken;
        currentPage = progress.currentPage;
        totalReplaced = parseInt(progress.totalUpdated) || 0;
        syncFromTime = progress.syncFromTime;
    } else {
        Logger.log('🚀 Starting fresh sync...');

        var lastSyncTime = getLastSyncTime();
        if (!lastSyncTime) {
            throw new Error('No previous sync found. Please run "Fetch All Orders" first.');
        }

        var BUFFER_DAYS = 40;
        syncFromTime = lastSyncTime - (BUFFER_DAYS * 24 * 60 * 60);
        var syncFromDate = new Date(syncFromTime * 1000);
        Logger.log('📅 Syncing orders updated since: ' + syncFromDate.toString() + ' (40-day buffer)');

        shopCipher = getFirstShopCipher();
    }

    // Build order index ONCE at start
    Logger.log('📊 Building order index...');
    var orderIndex = buildOrderIndex(sheet);

    var maxPages = 100;
    var hasMorePages = true;
    var BATCH_SIZE = 500; // Process 500 orders per batch
    var ordersBatch = [];

    while (hasMorePages && currentPage < maxPages) {
        var elapsed = Date.now() - startTime;

        if (elapsed > MAX_EXECUTION_TIME) {
            Logger.log('⏱️ Approaching timeout, pausing...');

            saveSyncProgress({
                nextPageToken: nextPageToken,
                currentPage: currentPage,
                totalUpdated: totalReplaced + totalAppended,
                shopCipher: shopCipher,
                syncFromTime: syncFromTime
            });

            createContinueSyncTrigger();

            return {
                completed: false,
                currentPage: currentPage,
                totalReplaced: totalReplaced,
                totalAppended: totalAppended,
                totalSkipped: totalSkipped,
                message: 'Paused due to timeout'
            };
        }

        currentPage++;
        Logger.log('\n📄 Fetching page ' + currentPage + '...');

        var json = fetchUpdatedOrdersPage(shopCipher, nextPageToken, syncFromTime);

        if (json.code !== 0) {
            Logger.log('❌ API Error - code: ' + json.code + ', message: ' + json.message);
            break;
        }

        var orders = json.data.orders || [];
        Logger.log('   ✅ Got ' + orders.length + ' orders');

        if (orders.length > 0) {
            ordersBatch = ordersBatch.concat(orders);

            // Process batch when size reached
            if (ordersBatch.length >= BATCH_SIZE) {
                Logger.log('\n🔧 Processing batch of ' + ordersBatch.length + ' orders...');

                var categorized = compareAndCategorizeOrders(ordersBatch, orderIndex);
                var result = batchUpdateOrders(sheet, categorized);

                totalReplaced += result.replaced;
                totalAppended += result.appended;
                totalSkipped += categorized.skipped;

                // Sort sheet after batch
                sortSheetByCreateTime(sheet);

                // Rebuild index after batch update
                orderIndex = buildOrderIndex(sheet);

                ordersBatch = []; // Clear batch

                Logger.log('   ✅ Batch complete: ' + result.replaced + ' replaced, ' +
                    result.appended + ' appended, ' + categorized.skipped + ' skipped');

                Utilities.sleep(1000);
            }
        }

        nextPageToken = json.data.next_page_token || '';

        if (!nextPageToken) {
            Logger.log('   ✅ No more pages');
            hasMorePages = false;
        } else {
            Utilities.sleep(300);
        }
    }

    // Process remaining orders in batch
    if (ordersBatch.length > 0) {
        Logger.log('\n🔧 Processing final batch of ' + ordersBatch.length + ' orders...');

        var categorized = compareAndCategorizeOrders(ordersBatch, orderIndex);
        var result = batchUpdateOrders(sheet, categorized);

        totalReplaced += result.replaced;
        totalAppended += result.appended;
        totalSkipped += categorized.skipped;

        sortSheetByCreateTime(sheet);

        Logger.log('   ✅ Final batch complete: ' + result.replaced + ' replaced, ' +
            result.appended + ' appended, ' + categorized.skipped + ' skipped');
    }

    // Format timestamp columns
    var lastRow = sheet.getLastRow();
    if (lastRow > 1) {
        formatTimestampColumns(sheet, lastRow - 1);
    }

    // Save last sync time
    saveLastSyncTime();

    clearSyncProgress();
    deleteContinueSyncTriggers();

    Logger.log('\n🎉 Sync completed!');

    return {
        completed: true,
        totalPages: currentPage,
        totalReplaced: totalReplaced,
        totalAppended: totalAppended,
        totalSkipped: totalSkipped,
        message: 'Successfully completed'
    };
}

/************ 🆕 CONTINUE SYNC (Called by trigger) ************/
function continueSyncIncrementalOrders() {
    var lock = acquireLock();
    if (!lock) {
        Logger.log('⚠️ Another instance is running. Will retry...');
        return;
    }

    try {
        Logger.log('═══════════════════════════════════════');
        Logger.log('🔄 RESUMING INCREMENTAL SYNC');
        Logger.log('═══════════════════════════════════════\n');

        var startTime = Date.now();
        var result = syncIncrementalOrdersOptimized(startTime);

        if (result.completed) {
            var duration = (Date.now() - startTime) / 1000;

            Logger.log('\n╔════════════════════════════════════════╗');
            Logger.log('✅ SYNC FULLY COMPLETED');
            Logger.log('   Total pages: ' + result.totalPages);
            Logger.log('   Orders replaced: ' + result.totalReplaced);
            Logger.log('   Orders appended: ' + result.totalAppended);
            Logger.log('   Orders skipped: ' + result.totalSkipped);
            Logger.log('   Duration: ' + duration.toFixed(2) + 's');
            Logger.log('╚════════════════════════════════════════╝');

        } else {
            Logger.log('\n⏸️ Paused at page ' + result.currentPage);
            Logger.log('   Will continue automatically...');
        }

    } catch (error) {
        Logger.log('❌ ERROR: ' + error.toString());
        Logger.log('Stack: ' + error.stack);
        clearSyncProgress();
        deleteContinueSyncTriggers();

    } finally {
        if (lock) {
            lock.releaseLock();
            Logger.log('🔓 Lock released');
        }
    }
}


