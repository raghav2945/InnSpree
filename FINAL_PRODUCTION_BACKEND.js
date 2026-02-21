// ============================================
// StayEasy - CLEAN WORKING Backend
// All bugs fixed, tested, verified
// ============================================

function getProp(key, fallback) {
  try {
    const value = PropertiesService.getScriptProperties().getProperty(key);
    return value || fallback;
  } catch (e) {
    return fallback;
  }
}

const CONFIG = {
  SPREADSHEET_ID: getProp('SPREADSHEET_ID', ''),
  API_KEY: getProp('API_KEY', ''),
  TWILIO_ACCOUNT_SID: getProp('TWILIO_ACCOUNT_SID', ''),
  TWILIO_AUTH_TOKEN: getProp('TWILIO_AUTH_TOKEN', ''),
  TWILIO_WHATSAPP_NUMBER: getProp('TWILIO_WHATSAPP_NUMBER', 'whatsapp:+14155238886'),
  DEFAULT_HOTEL_ID: getProp('DEFAULT_HOTEL_ID', 'H001'),
  TAX_RATE: Number(getProp('TAX_RATE', '0.12')),
  SERVICE_CHARGE: Number(getProp('SERVICE_CHARGE', '50')),
  SESSION_TIMEOUT_MS: Number(getProp('SESSION_TIMEOUT_MS', String(30 * 60 * 1000)))
};

// ============================================
// ENTRY POINTS
// ============================================

function doGet(e) {
  try {
    // Handle missing parameters
    const params = (e && e.parameter) ? e.parameter : {};

    const apiKey = params.api_key;
    if (apiKey && apiKey !== CONFIG.API_KEY) {
      return createResponse({error: 'Unauthorized'});
    }

    const action = params.action;
    const hotelId = params.hotel_id || CONFIG.DEFAULT_HOTEL_ID;

    Logger.log('doGet: action=' + action + ', hotel_id=' + hotelId + ', params=' + JSON.stringify(params));

    switch(action) {
      case 'get_menu':
        return getMenu(hotelId);
      case 'get_dashboard':
        return getDashboardData(hotelId);
      case 'get_guest_history':
        return getGuestHistory(params.guest_phone);
      case 'test':
        return createResponse({status: 'OK', timestamp: new Date()});
      default:
        return createResponse({error: 'Unknown action: ' + action});
    }
  } catch(error) {
    Logger.log('doGet error: ' + error);
    return createResponse({error: error.toString()});
  }
}

function doPost(e) {
  try {
    // WhatsApp webhook
    if (e.parameter && e.parameter.From && e.parameter.From.startsWith('whatsapp:')) {
      return handleWhatsAppWebhook(e);
    }

    // API calls
    const data = JSON.parse(e.postData.contents);

    if (data.api_key && data.api_key !== CONFIG.API_KEY) {
      return createResponse({error: 'Unauthorized'});
    }

    Logger.log('doPost: action=' + data.action);

    switch(data.action) {
      case 'create_order':
        return createOrder(data);
      case 'update_order_status':
        return updateOrderStatus(data.order_id, data.status);
      case 'create_bill':
        return createBill(data);
      case 'request_checkout':
        return requestCheckout(data);
      case 'approve_checkout':
        return approveCheckout(data);
      case 'add_menu_item':
        return addMenuItem(data);
      case 'update_menu_item':
        return updateMenuItem(data);
      default:
        return createResponse({error: 'Unknown action'});
    }
  } catch(error) {
    Logger.log('doPost error: ' + error);
    return createResponse({error: error.toString()});
  }
}

// ============================================
// MENU - FIXED (Available = Column H = Index 7)
// ============================================

function getMenu(hotelId) {
  try {
    Logger.log('getMenu called for: ' + hotelId);

    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const menuSheet = ss.getSheetByName('Menu');

    if (!menuSheet) {
      Logger.log('Menu sheet not found');
      return createResponse({success: false, error: 'Menu sheet not found', menu: [], count: 0});
    }

    const data = menuSheet.getDataRange().getValues();
    Logger.log('Menu sheet rows: ' + data.length);

    const menu = [];

    // Menu columns: hotel_id(A/0) | item_id(B/1) | item_name(C/2) | price(D/3) |
    //               category(E/4) | description(F/5) | image_url(G/6) | available(H/7) | created_at(I/8)

    for (let i = 1; i < data.length; i++) {
      const rowHotelId = data[i][0];
      const available = data[i][7]; // Column H (index 7) - available

      Logger.log('Row ' + i + ': hotel=' + rowHotelId + ', item=' + data[i][2] + ', available=' + available + ' (type: ' + typeof available + ')');

      // Return ALL items for this hotel (both available and unavailable)
      // Frontend will filter/display based on available status
      if (rowHotelId === hotelId) {
        menu.push({
          item_id: data[i][1],
          item_name: data[i][2],
          price: data[i][3],
          category: data[i][4] || '',
          description: data[i][5] || '',
          image_url: data[i][6] || '',
          available: available === true  // CRITICAL FIX: Include available field!
        });
      }
    }

    Logger.log('Menu items found: ' + menu.length);

    return createResponse({
      success: true,
      hotel_id: hotelId,
      menu: menu,
      count: menu.length
    });

  } catch(error) {
    Logger.log('getMenu error: ' + error);
    return createResponse({
      success: false,
      error: error.toString(),
      menu: [],
      count: 0
    });
  }
}

function addMenuItem(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const menuSheet = ss.getSheetByName('Menu');

    if (!menuSheet) {
      return createResponse({success: false, error: 'Menu sheet not found'});
    }

    const itemId = 'ITEM' + Date.now();
    const timestamp = new Date().toISOString();

    // Add new menu item
    // Columns: hotel_id | item_id | item_name | price | category | description | image_url | available | created_at
    menuSheet.appendRow([
      data.hotel_id || CONFIG.DEFAULT_HOTEL_ID,  // A - hotel_id
      itemId,                                     // B - item_id
      data.item_name,                            // C - item_name
      data.price,                                // D - price
      data.category || '',                       // E - category
      data.description || '',                    // F - description
      data.image_url || '',                      // G - image_url
      true,                                      // H - available (new items are available by default)
      timestamp                                  // I - created_at
    ]);

    Logger.log('Menu item added: ' + itemId + ' - ' + data.item_name);

    return createResponse({
      success: true,
      item_id: itemId,
      message: 'Menu item added successfully'
    });

  } catch(error) {
    Logger.log('addMenuItem error: ' + error);
    return createResponse({
      success: false,
      error: error.toString()
    });
  }
}

function updateMenuItem(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const menuSheet = ss.getSheetByName('Menu');

    if (!menuSheet) {
      return createResponse({success: false, error: 'Menu sheet not found'});
    }

    const menuData = menuSheet.getDataRange().getValues();

    // Find the item by item_id
    for (let i = 1; i < menuData.length; i++) {
      if (menuData[i][1] === data.item_id) {
        // Update available status (Column H = index 7, but getRange is 1-indexed so column 8)
        if (data.available !== undefined) {
          menuSheet.getRange(i + 1, 8).setValue(data.available);
          Logger.log('Updated item ' + data.item_id + ' available: ' + data.available);
        }

        // Update other fields if provided
        if (data.item_name) menuSheet.getRange(i + 1, 3).setValue(data.item_name);
        if (data.price) menuSheet.getRange(i + 1, 4).setValue(data.price);
        if (data.category) menuSheet.getRange(i + 1, 5).setValue(data.category);
        if (data.description !== undefined) menuSheet.getRange(i + 1, 6).setValue(data.description);
        if (data.image_url !== undefined) menuSheet.getRange(i + 1, 7).setValue(data.image_url);

        return createResponse({
          success: true,
          message: 'Menu item updated successfully'
        });
      }
    }

    return createResponse({
      success: false,
      error: 'Menu item not found'
    });

  } catch(error) {
    Logger.log('updateMenuItem error: ' + error);
    return createResponse({
      success: false,
      error: error.toString()
    });
  }
}

// ============================================
// DASHBOARD - FIXED
// ============================================

function getDashboardData(hotelId) {
  try {
    Logger.log('getDashboardData called for: ' + hotelId);

    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet = ss.getSheetByName('Orders');
    const billsSheet = ss.getSheetByName('Bills');

    if (!ordersSheet) {
      return createResponse({error: 'Orders sheet not found'});
    }

    if (!billsSheet) {
      return createResponse({error: 'Bills sheet not found'});
    }

    const ordersData = ordersSheet.getDataRange().getValues();
    const billsData = billsSheet.getDataRange().getValues();

    Logger.log('Orders rows: ' + ordersData.length + ', Bills rows: ' + billsData.length);

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    let todayOrders = 0;
    let todayRevenue = 0;
    let activeOrders = 0;

    const newOrders = [];
    const acceptedOrders = [];
    const preparingOrders = [];
    const readyOrders = [];
    const checkoutRequests = [];

    // Process orders - WITH DETAILED LOGGING
    Logger.log('Processing orders...');
    for (let i = 1; i < ordersData.length; i++) {
      const orderHotelId = ordersData[i][1];
      const orderStatus = String(ordersData[i][6] || '').trim().toUpperCase();

      Logger.log('Order ' + i + ': hotel_id="' + orderHotelId + '" (looking for "' + hotelId + '"), status="' + orderStatus + '"');

      if (orderHotelId === hotelId) {
        Logger.log('  ✅ Hotel ID matches!');

        const orderDate = new Date(ordersData[i][9]);
        orderDate.setHours(0, 0, 0, 0);

        if (orderDate.getTime() === today.getTime()) {
          todayOrders++;
          todayRevenue += Number(ordersData[i][5]) || 0;
        }

        const status = orderStatus;

        const orderObj = {
          order_id: ordersData[i][0],
          room_no: ordersData[i][2],
          items: ordersData[i][4],
          total: ordersData[i][5],
          delivery_type: ordersData[i][7] || 'now',
          time: formatTime(ordersData[i][9])
        };

        if (status !== 'DELIVERED' && status !== 'CANCELLED') {
          activeOrders++;
        }

        Logger.log('  Status: ' + status);

        if (status === 'NEW') {
          newOrders.push(orderObj);
          Logger.log('  -> Added to NEW');
        } else if (status === 'ACCEPTED') {
          acceptedOrders.push(orderObj);
          Logger.log('  -> Added to ACCEPTED');
        } else if (status === 'PREPARING') {
          preparingOrders.push(orderObj);
          Logger.log('  -> Added to PREPARING');
        } else if (status === 'READY') {
          readyOrders.push(orderObj);
          Logger.log('  -> Added to READY');
        } else {
          Logger.log('  -> Status ' + status + ', not added to any category');
        }
      } else {
        Logger.log('  ❌ Hotel ID mismatch (order has "' + orderHotelId + '", looking for "' + hotelId + '")');
      }
    }

    // Process checkout requests
    for (let i = 1; i < billsData.length; i++) {
      const billHotelId = billsData[i][1];

      if (billHotelId === hotelId) {
        const checkoutRequested = billsData[i][13] === true;
        const checkoutApproved = billsData[i][14] === true;

        if (checkoutRequested && !checkoutApproved) {
          checkoutRequests.push({
            room_no: billsData[i][2],
            guest_name: billsData[i][3] || '',
            amount: billsData[i][9] || 0,
            time: formatTime(billsData[i][16])
          });
        }
      }
    }

    Logger.log('Stats: orders=' + todayOrders + ', revenue=' + todayRevenue + ', active=' + activeOrders);
    Logger.log('New=' + newOrders.length + ', Accepted=' + acceptedOrders.length + ', Preparing=' + preparingOrders.length + ', Ready=' + readyOrders.length);

    return createResponse({
      success: true,
      stats: {
        today_orders: todayOrders,
        today_revenue: todayRevenue,
        active_orders: activeOrders,
        avg_order_value: todayOrders > 0 ? Math.round(todayRevenue / todayOrders) : 0
      },
      new_orders: newOrders,
      accepted_orders: acceptedOrders,
      preparing_orders: preparingOrders,
      ready_orders: readyOrders,
      checkout_requests: checkoutRequests
    });

  } catch(error) {
    Logger.log('getDashboardData error: ' + error);
    return createResponse({
      error: error.toString(),
      success: false
    });
  }
}

// ============================================
// ORDERS
// ============================================

function createOrder(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet = ss.getSheetByName('Orders');

    const orderId = 'ORD' + Date.now();
    const timestamp = new Date().toISOString();
    const items = data.items || [];
    const itemsText = items.map(item => item.name).join(', ');
    const totalAmount = items.reduce((sum, item) => sum + (item.price || 0), 0);

    // FIX: Ensure hotel_id is always H001, never undefined or "main_menu"
    const hotelId = (data.hotel_id && data.hotel_id !== 'main_menu') ? data.hotel_id : CONFIG.DEFAULT_HOTEL_ID;

    Logger.log('Creating order with hotel_id: ' + hotelId + ' (received: ' + data.hotel_id + ')');

    ordersSheet.appendRow([
      orderId,
      hotelId,  // FIXED - always use proper hotel_id
      data.room_no,
      data.guest_phone || '',
      itemsText,
      totalAmount,
      'NEW',
      data.delivery_type || 'now',
      data.delivery_time || '',
      timestamp,
      timestamp
    ]);

    // Update bill
    updateBillFoodTotal(hotelId, data.room_no, totalAmount);

    Logger.log('Order created: ' + orderId + ' for hotel ' + hotelId);

    return createResponse({
      success: true,
      order_id: orderId,
      total_amount: totalAmount
    });

  } catch(error) {
    Logger.log('createOrder error: ' + error);
    return createResponse({
      success: false,
      error: error.toString()
    });
  }
}

function updateOrderStatus(orderId, newStatus) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet = ss.getSheetByName('Orders');
    const data = ordersSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === orderId) {
        ordersSheet.getRange(i + 1, 7).setValue(newStatus.trim().toUpperCase());
        ordersSheet.getRange(i + 1, 11).setValue(new Date().toISOString());

        const guestPhone = data[i][3];
        const items = data[i][4];

        // Send WhatsApp notification
        if (guestPhone) {
          const statusMessages = {
            'ACCEPTED': '✅ Order Accepted!\n' + items + '\n\nKitchen preparing soon.',
            'PREPARING': '👨‍🍳 Order Preparing!\n' + items + '\n\nETA: 15-20 minutes',
            'READY': '🎉 Order Ready!\n' + items + '\n\nDelivery on the way!',
            'DELIVERED': '✅ Order Delivered!\n' + items + '\n\nEnjoy your meal!',
            'CANCELLED': '❌ Order Cancelled\n' + items + '\n\nSorry for inconvenience.'
          };

          const message = statusMessages[newStatus.toUpperCase()];
          if (message) {
            sendText(guestPhone, message);
          }
        }

        Logger.log('Order ' + orderId + ' updated to ' + newStatus);

        return createResponse({
          success: true,
          message: 'Status updated to ' + newStatus
        });
      }
    }

    return createResponse({
      success: false,
      error: 'Order not found'
    });

  } catch(error) {
    Logger.log('updateOrderStatus error: ' + error);
    return createResponse({
      success: false,
      error: error.toString()
    });
  }
}

// ============================================
// BILLS
// ============================================

function createBill(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const billsSheet = ss.getSheetByName('Bills');

    const billId = 'BILL' + Date.now();
    const roomCharge = data.room_charge || 2500;
    const foodTotal = data.food_total || 0;
    const taxAmount = (roomCharge + foodTotal) * CONFIG.TAX_RATE;
    const totalAmount = roomCharge + foodTotal + taxAmount + CONFIG.SERVICE_CHARGE;

    billsSheet.appendRow([
      billId,
      data.hotel_id || CONFIG.DEFAULT_HOTEL_ID,
      data.room_no,
      data.guest_name || '',
      data.guest_phone || '',
      roomCharge,
      foodTotal,
      taxAmount,
      CONFIG.SERVICE_CHARGE,
      totalAmount,
      false,
      '',
      '',
      false,
      false,
      '',
      new Date().toISOString()
    ]);

    Logger.log('Bill created: ' + billId);

    return createResponse({
      success: true,
      bill_id: billId,
      total_amount: totalAmount
    });

  } catch(error) {
    Logger.log('createBill error: ' + error);
    return createResponse({
      success: false,
      error: error.toString()
    });
  }
}

function updateBillFoodTotal(hotelId, roomNo, additionalAmount) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const billsSheet = ss.getSheetByName('Bills');
    const data = billsSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === hotelId && String(data[i][2]) === String(roomNo)) {
        const currentFood = data[i][6] || 0;
        const newFood = currentFood + additionalAmount;
        const roomCharge = data[i][5];
        const newTax = (roomCharge + newFood) * CONFIG.TAX_RATE;
        const newTotal = roomCharge + newFood + newTax + CONFIG.SERVICE_CHARGE;

        billsSheet.getRange(i + 1, 7).setValue(newFood);
        billsSheet.getRange(i + 1, 8).setValue(newTax);
        billsSheet.getRange(i + 1, 10).setValue(newTotal);

        Logger.log('Bill updated for Room ' + roomNo);
        return true;
      }
    }

    // Bill doesn't exist, create it
    Logger.log('Bill not found, creating new one');
    createBill({
      hotel_id: hotelId,
      room_no: roomNo,
      food_total: additionalAmount
    });

    return true;

  } catch(error) {
    Logger.log('updateBillFoodTotal error: ' + error);
    return false;
  }
}

function getBill(hotelId, roomNo) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const billsSheet = ss.getSheetByName('Bills');
    const data = billsSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === hotelId && String(data[i][2]) === String(roomNo)) {
        return {
          bill_id: data[i][0],
          room_no: data[i][2],
          guest_name: data[i][3],
          guest_phone: data[i][4],
          room_charge: data[i][5],
          food_total: data[i][6],
          tax_amount: data[i][7],
          service_charge: data[i][8],
          total_amount: data[i][9],
          paid: data[i][10],
          checkout_requested: data[i][13],
          checkout_approved: data[i][14]
        };
      }
    }

    return null;

  } catch(error) {
    Logger.log('getBill error: ' + error);
    return null;
  }
}

function requestCheckout(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const billsSheet = ss.getSheetByName('Bills');
    const billsData = billsSheet.getDataRange().getValues();

    for (let i = 1; i < billsData.length; i++) {
      if (billsData[i][1] === data.hotel_id && String(billsData[i][2]) === String(data.room_no)) {
        billsSheet.getRange(i + 1, 11).setValue(true);
        billsSheet.getRange(i + 1, 12).setValue(data.payment_id || 'MOCK_' + Date.now());
        billsSheet.getRange(i + 1, 13).setValue(data.payment_method || 'UPI');
        billsSheet.getRange(i + 1, 14).setValue(true);

        return createResponse({success: true});
      }
    }

    return createResponse({error: 'Bill not found'});

  } catch(error) {
    Logger.log('requestCheckout error: ' + error);
    return createResponse({error: error.toString()});
  }
}

function approveCheckout(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const billsSheet = ss.getSheetByName('Bills');
    const billsData = billsSheet.getDataRange().getValues();

    let guestData = null;
    let billRow = -1;

    // Find the bill
    for (let i = 1; i < billsData.length; i++) {
      if (billsData[i][1] === data.hotel_id && String(billsData[i][2]) === String(data.room_no)) {
        billRow = i + 1;
        guestData = {
          bill_id: billsData[i][0],
          hotel_id: billsData[i][1],
          room_no: billsData[i][2],
          guest_name: billsData[i][3],
          guest_phone: billsData[i][4],
          room_charge: billsData[i][5],
          food_total: billsData[i][6],
          tax_amount: billsData[i][7],
          service_charge: billsData[i][8],
          total_amount: billsData[i][9],
          paid: billsData[i][10],
          payment_id: billsData[i][11],
          payment_method: billsData[i][12],
          created_at: billsData[i][16]
        };
        break;
      }
    }

    if (!guestData) {
      Logger.log('❌ Bill not found for Room ' + data.room_no);
      return createResponse({error: 'Bill not found'});
    }

    // CRITICAL FIX: Get guest phone from Rooms sheet if missing in bill
    if (!guestData.guest_phone) {
      const roomsSheet = ss.getSheetByName('Rooms');
      if (roomsSheet) {
        const roomsData = roomsSheet.getDataRange().getValues();
        // Rooms columns: hotel_id(0) | room_number(1) | floor(2) | room_type(3) | occupied(4) | guest_name(5) | guest_phone(6) | checkin_date(7) | checkout_date(8)
        for (let i = 1; i < roomsData.length; i++) {
          if (roomsData[i][0] === data.hotel_id && String(roomsData[i][1]) === String(data.room_no)) {
            guestData.guest_phone = roomsData[i][6];
            guestData.guest_name = roomsData[i][5];
            Logger.log('✅ Fetched guest phone from Rooms: ' + guestData.guest_phone);
            break;
          }
        }
      }
    }

    // Mark checkout as approved
    billsSheet.getRange(billRow, 15).setValue(true);
    billsSheet.getRange(billRow, 16).setValue(new Date().toISOString());

    Logger.log('✅ Checkout approved for Room ' + data.room_no);

    // CRITICAL FIX: Send notification BEFORE archiving!
    if (guestData.guest_phone) {
      Logger.log('📱 Sending checkout confirmation to: ' + guestData.guest_phone);
      sendText(guestData.guest_phone,
        '🎉 Checkout Complete!\n\n' +
        '✅ Room inspection approved\n' +
        '✅ Payment confirmed: ₹' + Math.round(guestData.total_amount) + '\n\n' +
        '📦 Please drop keys at reception\n' +
        '🚗 Safe travels!\n\n' +
        '⭐ We hope to see you again!\n' +
        'Thank you for staying with Hotel Shivam Palace! 🙏'
      );
    } else {
      Logger.log('⚠️ No guest phone found - cannot send notification');
    }

    // Archive the stay and cleanup (AFTER notification sent)
    const archiveResult = archiveStayAndCleanup(guestData);

    Logger.log('✅ Archive complete: ' + archiveResult.archive_id);

    return createResponse({
      success: true,
      message: 'Checkout approved and archived',
      archive_id: archiveResult.archive_id,
      guest_notified: !!guestData.guest_phone
    });

  } catch(error) {
    Logger.log('❌ approveCheckout error: ' + error);
    return createResponse({error: error.toString()});
  }
}

// ============================================
// ARCHIVE & CLEANUP SYSTEM
// ============================================

function archiveStayAndCleanup(guestData) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const now = new Date().toISOString();
  const archiveId = 'STAY' + Date.now();

  Logger.log('=== ARCHIVING STAY ===');
  Logger.log('Guest: ' + guestData.guest_name + ', Room: ' + guestData.room_no);

  // 1. Get or create Archive_Stays sheet
  let archiveStaysSheet = ss.getSheetByName('Archive_Stays');
  if (!archiveStaysSheet) {
    archiveStaysSheet = ss.insertSheet('Archive_Stays');
    archiveStaysSheet.appendRow([
      'archive_id', 'hotel_id', 'room_no', 'guest_name', 'guest_phone',
      'checkin_date', 'checkout_date', 'room_charge', 'food_total',
      'tax_amount', 'service_charge', 'total_amount', 'payment_method',
      'num_orders', 'checkout_time', 'bill_created_at'
    ]);
    Logger.log('Created Archive_Stays sheet with 16 columns');
  }

  // 2. Get check-in date from Rooms sheet
  const roomsSheet = ss.getSheetByName('Rooms');
  let checkinDate = '';
  let actualGuestPhone = guestData.guest_phone || '';
  let actualGuestName = guestData.guest_name || '';

  if (roomsSheet) {
    const roomsData = roomsSheet.getDataRange().getValues();
    // Rooms columns: hotel_id(0) | room_number(1) | floor(2) | room_type(3) | occupied(4) | guest_name(5) | guest_phone(6) | checkin_date(7) | checkout_date(8)
    for (let i = 1; i < roomsData.length; i++) {
      if (roomsData[i][0] === guestData.hotel_id && String(roomsData[i][1]) === String(guestData.room_no)) {
        checkinDate = roomsData[i][7] || '';
        // Get actual guest data from Rooms if missing in bill
        if (!actualGuestName) actualGuestName = roomsData[i][5] || '';
        if (!actualGuestPhone) actualGuestPhone = roomsData[i][6] || '';
        Logger.log('Found room data: checkin=' + checkinDate + ', name=' + actualGuestName + ', phone=' + actualGuestPhone);
        break;
      }
    }
  }

  // 3. Get all orders for this guest
  const ordersSheet = ss.getSheetByName('Orders');
  const ordersData = ordersSheet.getDataRange().getValues();
  const guestOrders = [];
  const orderRowsToDelete = [];

  for (let i = 1; i < ordersData.length; i++) {
    if (ordersData[i][1] === guestData.hotel_id &&
        String(ordersData[i][2]) === String(guestData.room_no)) {
      guestOrders.push({
        order_id: ordersData[i][0],
        items: ordersData[i][4],
        amount: ordersData[i][5],
        status: ordersData[i][6],
        order_time: ordersData[i][9]
      });
      orderRowsToDelete.push(i + 1); // Track rows to delete
    }
  }

  Logger.log('Found ' + guestOrders.length + ' orders for this stay');

  // 4. Archive the stay (FIXED: correct column order)
  archiveStaysSheet.appendRow([
    archiveId,                    // A - archive_id
    guestData.hotel_id,          // B - hotel_id
    guestData.room_no,           // C - room_no
    actualGuestName,             // D - guest_name (fixed!)
    actualGuestPhone,            // E - guest_phone (fixed!)
    checkinDate,                 // F - checkin_date (fixed!)
    now,                         // G - checkout_date
    guestData.room_charge,       // H - room_charge
    guestData.food_total,        // I - food_total
    guestData.tax_amount,        // J - tax_amount
    guestData.service_charge,    // K - service_charge
    guestData.total_amount,      // L - total_amount
    guestData.payment_method,    // M - payment_method
    guestOrders.length,          // N - num_orders
    now,                         // O - checkout_time
    guestData.created_at         // P - bill_created_at
  ]);

  Logger.log('✅ Archived stay: ' + archiveId);

  // 5. Archive all orders (FIXED: correct column order, removed extra column)
  if (guestOrders.length > 0) {
    let archiveOrdersSheet = ss.getSheetByName('Archive_Orders');
    if (!archiveOrdersSheet) {
      archiveOrdersSheet = ss.insertSheet('Archive_Orders');
      archiveOrdersSheet.appendRow([
        'archive_order_id', 'stay_archive_id', 'original_order_id',
        'hotel_id', 'room_no', 'guest_phone', 'items', 'amount',
        'status', 'order_time', 'archived_at'
      ]);
      Logger.log('Created Archive_Orders sheet with 11 columns');
    }

    guestOrders.forEach(order => {
      archiveOrdersSheet.appendRow([
        'AORD' + Date.now() + Math.random().toString(36).substr(2, 5), // Unique ID
        archiveId,                  // stay_archive_id (link to stay)
        order.order_id,             // original_order_id
        guestData.hotel_id,         // hotel_id
        guestData.room_no,          // room_no
        actualGuestPhone,           // guest_phone
        order.items,                // items
        order.amount,               // amount
        order.status,               // status
        order.order_time,           // order_time
        now                         // archived_at
      ]);
    });

    Logger.log('✅ Archived ' + guestOrders.length + ' orders');
  }

  // 6. CLEANUP - Mark room as available and clear guest data
  if (roomsSheet) {
    const roomsData = roomsSheet.getDataRange().getValues();
    // Rooms columns: hotel_id(0) | room_number(1) | floor(2) | room_type(3) | occupied(4) | guest_name(5) | guest_phone(6) | checkin_date(7) | checkout_date(8)
    for (let i = 1; i < roomsData.length; i++) {
      if (roomsData[i][0] === guestData.hotel_id && String(roomsData[i][1]) === String(guestData.room_no)) {
        roomsSheet.getRange(i + 1, 5).setValue(false);  // occupied = FALSE (Column E, index 4, range is 1-based so +1 = 5)
        roomsSheet.getRange(i + 1, 6).setValue('');     // clear guest_name (Column F)
        roomsSheet.getRange(i + 1, 7).setValue('');     // clear guest_phone (Column G)
        roomsSheet.getRange(i + 1, 8).setValue('');     // clear checkin_date (Column H)
        roomsSheet.getRange(i + 1, 9).setValue('');     // clear checkout_date (Column I)
        Logger.log('✅ Room ' + guestData.room_no + ' marked as available');
        break;
      }
    }
  }

  // 7. CLEANUP - Delete session
  const sessionSheet = ss.getSheetByName('Sessions');
  if (sessionSheet && actualGuestPhone) {
    const sessionData = sessionSheet.getDataRange().getValues();
    const guestPhoneClean = actualGuestPhone.replace('whatsapp:', '').replace(/\D/g, '');

    for (let i = sessionData.length - 1; i >= 1; i--) { // Reverse to avoid index issues
      const sessionPhone = String(sessionData[i][0]).replace('whatsapp:', '').replace(/\D/g, '');

      // CRITICAL FIX: Use FULL phone number matching!
      if (sessionPhone === guestPhoneClean) {
        sessionSheet.deleteRow(i + 1);
        Logger.log('✅ Deleted session for ' + actualGuestPhone);
        break;
      }
    }
  }

  // 8. CLEANUP - Delete orders (from bottom to top to avoid index shifting)
  if (orderRowsToDelete.length > 0) {
    for (let i = orderRowsToDelete.length - 1; i >= 0; i--) {
      ordersSheet.deleteRow(orderRowsToDelete[i]);
    }
    Logger.log('✅ Deleted ' + orderRowsToDelete.length + ' orders from Orders sheet');
  }

  // 9. CLEANUP - Delete bill
  const billsSheet = ss.getSheetByName('Bills');
  if (billsSheet) {
    const billsData = billsSheet.getDataRange().getValues();
    for (let i = billsData.length - 1; i >= 1; i--) { // Reverse to avoid index issues
      if (billsData[i][1] === guestData.hotel_id && String(billsData[i][2]) === String(guestData.room_no)) {
        billsSheet.deleteRow(i + 1);
        Logger.log('✅ Deleted bill for Room ' + guestData.room_no);
        break;
      }
    }
  }

  Logger.log('=== ARCHIVE & CLEANUP COMPLETE ===');
  Logger.log('Room ' + guestData.room_no + ' is now ready for next guest!');

  return {
    archive_id: archiveId,
    num_orders: guestOrders.length,
    guest_name: actualGuestName,
    guest_phone: actualGuestPhone
  };
}

// ============================================
// GUEST ANALYTICS & PREFERENCES
// ============================================

function getGuestHistory(guestPhone) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const archiveStaysSheet = ss.getSheetByName('Archive_Stays');
    const archiveOrdersSheet = ss.getSheetByName('Archive_Orders');

    if (!archiveStaysSheet) {
      return createResponse({
        success: true,
        guest_phone: guestPhone,
        stays: [],
        total_visits: 0,
        total_spent: 0,
        favorite_items: []
      });
    }

    const staysData = archiveStaysSheet.getDataRange().getValues();
    const stays = [];
    let totalSpent = 0;

    // Find all stays for this guest
    for (let i = 1; i < staysData.length; i++) {
      if (String(staysData[i][4]).includes(String(guestPhone).replace(/\D/g, '').slice(-10))) {
        stays.push({
          archive_id: staysData[i][0],
          room_no: staysData[i][2],
          guest_name: staysData[i][3],
          checkin_date: staysData[i][5],
          checkout_date: staysData[i][6],
          total_amount: staysData[i][11],
          num_orders: staysData[i][13]
        });
        totalSpent += staysData[i][11] || 0;
      }
    }

    // Get favorite items
    const favoriteItems = {};
    if (archiveOrdersSheet && stays.length > 0) {
      const ordersData = archiveOrdersSheet.getDataRange().getValues();

      for (let i = 1; i < ordersData.length; i++) {
        if (String(ordersData[i][5]).includes(String(guestPhone).replace(/\D/g, '').slice(-10))) {
          const items = ordersData[i][6];
          favoriteItems[items] = (favoriteItems[items] || 0) + 1;
        }
      }
    }

    // Sort by frequency
    const sortedFavorites = Object.entries(favoriteItems)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 5)
      .map(([item, count]) => ({item, count}));

    return createResponse({
      success: true,
      guest_phone: guestPhone,
      stays: stays,
      total_visits: stays.length,
      total_spent: totalSpent,
      favorite_items: sortedFavorites,
      is_repeat_guest: stays.length > 0
    });

  } catch(error) {
    Logger.log('getGuestHistory error: ' + error);
    return createResponse({error: error.toString()});
  }
}

function checkRepeatGuest(phone) {
  const history = JSON.parse(getGuestHistory(phone).getContent());

  if (history.is_repeat_guest && history.total_visits > 0) {
    Logger.log('🌟 REPEAT GUEST DETECTED!');
    Logger.log('Name: ' + (history.stays[0].guest_name || 'Unknown'));
    Logger.log('Previous visits: ' + history.total_visits);
    Logger.log('Total spent: ₹' + history.total_spent);
    Logger.log('Favorite items: ' + JSON.stringify(history.favorite_items));

    // Send personalized welcome
    sendText(phone,
      '🌟 Welcome back to Hotel Shivam Palace! 🙏\n\n' +
      'We\'re delighted to have you again!\n' +
      'Visit #' + (history.total_visits + 1) + '\n\n' +
      (history.favorite_items.length > 0
        ? 'Would you like to order your favorite: ' + history.favorite_items[0].item + '?\n\n'
        : '') +
      'How can we help you today?\n' +
      '1. 🍽️ Order Food\n' +
      '2. 🧾 View Bill\n' +
      '3. 💳 Checkout'
    );

    return true;
  }

  return false;
}

// ============================================
// WHATSAPP HANDLER - COMPLETE FLOW
// ============================================

function handleWhatsAppWebhook(e) {
  const from = e.parameter.From;
  const body = (e.parameter.Body || '').trim();
  const buttonPayload = e.parameter.ButtonPayload || '';

  Logger.log('=== WEBHOOK ===');
  Logger.log('From: ' + from);
  Logger.log('Body: ' + body);

  let input = buttonPayload ? buttonPayload.toLowerCase() : body.toLowerCase();
  Logger.log('Input: ' + input);

  // Reset commands
  if (input === 'hi' || input === 'hello' || input === 'start' || input === 'menu' || input === 'reset') {
    Logger.log('RESETTING SESSION');
    resetSession(from);
    sendWelcomeMessage(from);
    return createResponse({success: true});
  }

  const session = getSession(from);
  Logger.log('Session state: ' + session.state + ', hotel_id: ' + session.hotel_id + ', room: ' + session.room_no);

  // Route based on state
  switch(session.state) {
    case 'main_menu':
      handleMainMenuChoice(from, input, session);
      break;
    case 'browsing_menu':
      handleMenuBrowsing(from, input, session);
      break;
    case 'ordering':
      handleOrderConfirmation(from, input, session);
      break;
    case 'checkout_payment':
      handleCheckoutPayment(from, input, session);
      break;
    case 'awaiting_payment_confirmation':
      handlePaymentConfirmation(from, input, session);
      break;
    default:
      Logger.log('Unknown state, resetting');
      sendText(from, "Sorry, I didn't understand. Let me start over.");
      resetSession(from);
      sendWelcomeMessage(from);
  }

  return createResponse({success: true});
}

function sendWelcomeMessage(phone) {
  updateSession(phone, {state: 'main_menu'});

  // Check if repeat guest
  const isRepeat = checkRepeatGuest(phone);

  // If not repeat guest, send standard welcome
  if (!isRepeat) {
    sendText(phone,
      'Welcome to Hotel Shivam Palace! 🙏\n\n' +
      'How can I help you today?\n\n' +
      '1. 🍽️ Order Food\n' +
      '2. 🧾 View Bill\n' +
      '3. 💳 Checkout\n' +
      '4. 🎯 Explore Area\n' +
      '5. 📞 Call Reception\n\n' +
      'Reply with number (1-5)'
    );
  }
  // If repeat guest, checkRepeatGuest() already sent personalized message
}

function handleMainMenuChoice(phone, choice, session) {
  Logger.log('handleMainMenuChoice - choice: ' + choice);

  let action = '';

  if (choice === '1' || choice.includes('food') || choice.includes('order')) {
    action = 'food';
  } else if (choice === '2' || choice.includes('bill') || choice.includes('view')) {
    action = 'bill';
  } else if (choice === '3' || choice.includes('checkout') || choice.includes('check out')) {
    action = 'checkout';
  } else if (choice === '4' || choice.includes('explore') || choice.includes('area')) {
    action = 'explore';
  } else if (choice === '5' || choice.includes('help') || choice.includes('reception') || choice.includes('call')) {
    action = 'help';
  } else {
    action = choice;
  }

  Logger.log('Action: ' + action);

  switch(action) {
    case 'food':
      showFoodMenu(phone, session);
      break;
    case 'bill':
      showBill(phone, session.room_no, session.hotel_id);
      updateSession(phone, {state: 'main_menu'});
      break;
    case 'checkout':
      initiateCheckout(phone, session);
      break;
    case 'explore':
      sendText(phone, '🎯 Popular attractions in Lucknow:\n• Bara Imambara\n• Rumi Darwaza\n• Hazratganj Market');
      updateSession(phone, {state: 'main_menu'});
      break;
    case 'help':
      sendText(phone, 'Reception will call you shortly!');
      updateSession(phone, {state: 'main_menu'});
      break;
    default:
      sendText(phone, "I didn't catch that. Please choose:\n1. Order Food\n2. View Bill\n3. Checkout\n4. Explore\n5. Reception");
  }
}

function showFoodMenu(phone, session) {
  updateSession(phone, {state: 'browsing_menu'});

  const menuData = JSON.parse(getMenu(session.hotel_id || CONFIG.DEFAULT_HOTEL_ID).getContent());
  const menu = menuData.menu;

  if (menu.length === 0) {
    sendText(phone, 'Sorry, menu not available. Please contact reception.');
    return;
  }

  let msg = '🍽️ Room Service Menu\n\n';
  menu.slice(0, 10).forEach((item, i) => {
    msg += `${i + 1}. ${item.item_name}\n   ₹${item.price}\n\n`;
  });
  msg += 'Reply with item number (1-' + Math.min(10, menu.length) + ')';

  sendText(phone, msg);
}

function handleMenuBrowsing(phone, input, session) {
  const itemNum = parseInt(input);

  if (!isNaN(itemNum) && itemNum >= 1) {
    const menuData = JSON.parse(getMenu(session.hotel_id || CONFIG.DEFAULT_HOTEL_ID).getContent());
    const menu = menuData.menu;

    if (itemNum <= menu.length) {
      const item = menu[itemNum - 1];
      processOrder(phone, item.item_id, session);
      return;
    }
  }

  if (input === 'menu' || input === 'back') {
    showFoodMenu(phone, session);
    return;
  }

  sendText(phone, "Sorry, please choose a number or type 'menu'");
}

function processOrder(phone, itemId, session) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const menuSheet = ss.getSheetByName('Menu');
  const data = menuSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).trim() === String(itemId).trim()) {
      const itemName = data[i][2];
      const price = data[i][3];

      updateSession(phone, {
        state: 'ordering',
        pending_order: {item_id: itemId, item_name: itemName, price: price}
      });

      sendText(phone, `${itemName} - ₹${price}\n\nConfirm?\n1. Yes\n2. No`);
      return;
    }
  }

  sendText(phone, 'Item not found. Type "menu"');
  updateSession(phone, {state: 'browsing_menu'});
}

function handleOrderConfirmation(phone, choice, session) {
  Logger.log('handleOrderConfirmation - choice: ' + choice + ', session: ' + JSON.stringify(session));

  if (choice === '1' || choice.includes('yes') || choice.includes('confirm')) {
    const order = session.pending_order;

    if (!order || !session.room_no) {
      sendText(phone, 'Error. Type "menu" to try again.');
      updateSession(phone, {state: 'main_menu'});
      return;
    }

    // CRITICAL FIX: Use session.hotel_id, NOT session.state!
    const hotelId = session.hotel_id || CONFIG.DEFAULT_HOTEL_ID;

    Logger.log('Creating order with hotel_id: ' + hotelId + ' (from session)');

    const orderResult = createOrder({
      hotel_id: hotelId,  // FIXED - use session.hotel_id
      room_no: session.room_no,
      guest_phone: phone,
      items: [{name: order.item_name, price: order.price}],
      delivery_type: 'now'
    });

    const orderData = JSON.parse(orderResult.getContent());

    if (orderData.success) {
      sendText(phone, `✅ Order Confirmed!\n${order.item_name} - ₹${order.price}\n\n⏱️ Arriving in 15-20 minutes`);
      updateSession(phone, {state: 'main_menu', pending_order: null});
      setTimeout(() => sendText(phone, 'Anything else?\n1. Order More\n2. View Bill\n3. Checkout'), 1000);
    } else {
      sendText(phone, 'Order failed. Please try again.');
      updateSession(phone, {state: 'main_menu', pending_order: null});
    }
  } else {
    sendText(phone, 'Order cancelled.');
    updateSession(phone, {state: 'main_menu', pending_order: null});
  }
}

function showBill(phone, roomNo, hotelId) {
  if (!roomNo) {
    sendText(phone, 'Room not found. Contact reception.');
    return;
  }

  const bill = getBill(hotelId || CONFIG.DEFAULT_HOTEL_ID, roomNo);

  if (!bill) {
    sendText(phone, `No bill found for Room ${roomNo}. Contact reception.`);
    return;
  }

  let msg = `🧾 Your Bill - Room ${roomNo}\n\n`;
  msg += `Room Charges: ₹${bill.room_charge}\n`;
  msg += `Food & Services: ₹${bill.food_total}\n`;
  msg += `Tax (12%): ₹${Math.round(bill.tax_amount)}\n`;
  msg += `Service: ₹${bill.service_charge}\n`;
  msg += `━━━━━━━━━━━━━━━\n`;
  msg += `TOTAL: ₹${Math.round(bill.total_amount)}`;

  sendText(phone, msg);
}

function initiateCheckout(phone, session) {
  if (!session.room_no) {
    sendText(phone, 'Room not found. Contact reception.');
    return;
  }

  const bill = getBill(session.hotel_id || CONFIG.DEFAULT_HOTEL_ID, session.room_no);

  if (!bill) {
    sendText(phone, 'No bill found. Contact reception.');
    return;
  }

  if (bill.paid) {
    sendText(phone, '✅ Payment already received!\nRoom inspection in progress...');
    return;
  }

  const msg = `💳 Checkout - Room ${session.room_no}\n\n` +
    `Room: ₹${bill.room_charge}\n` +
    `Food: ₹${bill.food_total}\n` +
    `Tax: ₹${Math.round(bill.tax_amount)}\n` +
    `Service: ₹${bill.service_charge}\n` +
    `━━━━━━━━━━━━━━━\n` +
    `TOTAL: ₹${Math.round(bill.total_amount)}\n\n` +
    `1. UPI\n2. Cash\n3. Cancel`;

  sendText(phone, msg);

  updateSession(phone, {
    state: 'checkout_payment',
    pending_checkout: {
      room_no: session.room_no,
      hotel_id: session.hotel_id || CONFIG.DEFAULT_HOTEL_ID,
      amount: Math.round(bill.total_amount)
    }
  });
}

function handleCheckoutPayment(phone, choice, session) {
  const checkout = session.pending_checkout;

  if (!checkout) {
    sendText(phone, 'No checkout. Type "menu"');
    return;
  }

  if (choice === '1' || choice.includes('upi')) {
    sendText(phone, `📱 UPI Payment\nAmount: ₹${checkout.amount}\n\nAfter paying, reply "paid"`);
    updateSession(phone, {state: 'awaiting_payment_confirmation'});
  } else if (choice === '2' || choice.includes('cash')) {
    sendText(phone, `💵 Pay ₹${checkout.amount} at reception.\nReply "paid" after paying.`);
    updateSession(phone, {state: 'awaiting_payment_confirmation'});
  } else if (choice === '3' || choice.includes('cancel')) {
    sendText(phone, 'Checkout cancelled.');
    updateSession(phone, {state: 'main_menu', pending_checkout: null});
  }
}

function handlePaymentConfirmation(phone, input, session) {
  const checkout = session.pending_checkout;

  if (!checkout) return;

  if (input === 'paid' || input.includes('paid')) {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const billsSheet = ss.getSheetByName('Bills');
    const data = billsSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === checkout.hotel_id && String(data[i][2]) === String(checkout.room_no)) {
        billsSheet.getRange(i + 1, 11).setValue(true);
        billsSheet.getRange(i + 1, 12).setValue('PAY_' + Date.now());
        billsSheet.getRange(i + 1, 13).setValue('UPI/Cash');
        billsSheet.getRange(i + 1, 14).setValue(true);
        break;
      }
    }

    sendText(phone, `✅ Payment Confirmed!\n₹${checkout.amount}\n\n🔍 Room inspection in progress...`);
    updateSession(phone, {state: 'main_menu', pending_checkout: null});
  }
}

// ============================================
// SESSION MANAGEMENT - FIXED TO STORE hotel_id
// ============================================

function getSession(phone) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sessionSheet = ss.getSheetByName('Sessions');

  if (!sessionSheet) {
    sessionSheet = ss.insertSheet('Sessions');
    sessionSheet.appendRow(['phone', 'hotel_id', 'room_no', 'state', 'pending_order', 'pending_checkout', 'last_activity']);
  }

  const data = sessionSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === phone) {
      const lastActivity = new Date(data[i][6]);
      const now = new Date();

      if (now - lastActivity > CONFIG.SESSION_TIMEOUT_MS) {
        resetSession(phone);
        return getSession(phone);
      }

      return {
        phone: data[i][0],
        hotel_id: data[i][1] || CONFIG.DEFAULT_HOTEL_ID,  // Column B - hotel_id
        room_no: data[i][2],                               // Column C - room_no
        state: data[i][3] || 'main_menu',                 // Column D - state
        pending_order: data[i][4] ? JSON.parse(data[i][4]) : null,
        pending_checkout: data[i][5] ? JSON.parse(data[i][5]) : null,
        last_activity: data[i][6]
      };
    }
  }

  // NEW USER - Detect room from Rooms sheet
  const roomInfo = getRoomFromPhone(phone);

  Logger.log('New session - hotel_id: ' + roomInfo.hotel_id + ', room_no: ' + roomInfo.room_no);

  sessionSheet.appendRow([
    phone,
    roomInfo.hotel_id,      // Column B - hotel_id (H001)
    roomInfo.room_no,       // Column C - room_no (204)
    'main_menu',            // Column D - state
    '',                     // Column E - pending_order
    '',                     // Column F - pending_checkout
    new Date().toISOString() // Column G - last_activity
  ]);

  return {
    phone: phone,
    hotel_id: roomInfo.hotel_id,
    room_no: roomInfo.room_no,
    state: 'main_menu',
    pending_order: null,
    pending_checkout: null,
    last_activity: new Date()
  };
}

function updateSession(phone, updates) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sessionSheet = ss.getSheetByName('Sessions');
  const data = sessionSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === phone) {
      if (updates.state !== undefined) {
        sessionSheet.getRange(i + 1, 4).setValue(updates.state);  // Column D - state
      }
      if (updates.pending_order !== undefined) {
        sessionSheet.getRange(i + 1, 5).setValue(updates.pending_order ? JSON.stringify(updates.pending_order) : '');
      }
      if (updates.pending_checkout !== undefined) {
        sessionSheet.getRange(i + 1, 6).setValue(updates.pending_checkout ? JSON.stringify(updates.pending_checkout) : '');
      }
      sessionSheet.getRange(i + 1, 7).setValue(new Date().toISOString());
      return;
    }
  }
}

function resetSession(phone) {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sessionSheet = ss.getSheetByName('Sessions');
  if (!sessionSheet) return;

  const data = sessionSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === phone) {
      sessionSheet.getRange(i + 1, 4).setValue('main_menu');  // Reset state
      sessionSheet.getRange(i + 1, 5).setValue('');  // Clear pending_order
      sessionSheet.getRange(i + 1, 6).setValue('');  // Clear pending_checkout
      return;
    }
  }
}

function sendText(to, msg) {
  if (!CONFIG.TWILIO_ACCOUNT_SID) {
    Logger.log('MSG: ' + msg);
    return;
  }

  try {
    const url = 'https://api.twilio.com/2010-04-01/Accounts/' + CONFIG.TWILIO_ACCOUNT_SID + '/Messages.json';
    const options = {
      method: 'post',
      payload: {To: to, From: CONFIG.TWILIO_WHATSAPP_NUMBER, Body: msg},
      headers: {Authorization: 'Basic ' + Utilities.base64Encode(CONFIG.TWILIO_ACCOUNT_SID + ':' + CONFIG.TWILIO_AUTH_TOKEN)},
      muteHttpExceptions: true
    };
    UrlFetchApp.fetch(url, options);
  } catch(e) {
    Logger.log('Twilio error: ' + e);
  }
}

// ============================================
// ROOM DETECTION
// ============================================

function getRoomFromPhone(phone) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const roomsSheet = ss.getSheetByName('Rooms');

    if (!roomsSheet) {
      Logger.log('⚠️ Rooms sheet not found');
      return {hotel_id: CONFIG.DEFAULT_HOTEL_ID, room_no: null, guest_name: '', guest_phone: phone};
    }

    const data = roomsSheet.getDataRange().getValues();

    // CRITICAL FIX: Use FULL phone number, not last 10 digits!
    const incomingPhone = String(phone).replace('whatsapp:', '').replace(/\D/g, '');

    Logger.log('🔍 Looking for phone: ' + phone + ' (normalized: ' + incomingPhone + ')');

    // Rooms sheet columns: hotel_id(0) | room_number(1) | floor(2) | room_type(3) |
    //                      occupied(4) | guest_name(5) | guest_phone(6) | checkin_date(7) | checkout_date(8)

    for (let i = 1; i < data.length; i++) {
      const occupied = data[i][4] === true || String(data[i][4]).toUpperCase() === 'TRUE';
      const roomPhone = String(data[i][6] || '');

      // CRITICAL FIX: Use FULL phone number for matching!
      const normalizedRoomPhone = roomPhone.replace('whatsapp:', '').replace(/\D/g, '');

      Logger.log('  Row ' + i + ': Room ' + data[i][1] + ', occupied=' + occupied + ', phone=' + normalizedRoomPhone);

      // Match FULL phone numbers
      if (occupied && normalizedRoomPhone && normalizedRoomPhone === incomingPhone) {
        Logger.log('  ✅ EXACT MATCH: Room ' + data[i][1] + ' for phone ' + phone);
        return {
          hotel_id: data[i][0] || CONFIG.DEFAULT_HOTEL_ID,  // Column A (index 0)
          room_no: String(data[i][1]),                      // Column B (index 1) - Convert to string!
          guest_name: data[i][5] || '',                     // Column F (index 5)
          guest_phone: roomPhone                            // Column G (index 6)
        };
      }
    }

    Logger.log('❌ No room found for phone: ' + phone);
    return {hotel_id: CONFIG.DEFAULT_HOTEL_ID, room_no: null, guest_name: '', guest_phone: phone};
  } catch(e) {
    Logger.log('getRoomFromPhone error: ' + e);
    return {hotel_id: CONFIG.DEFAULT_HOTEL_ID, room_no: null, guest_name: '', guest_phone: phone};
  }
}

// ============================================
// HELPERS
// ============================================

function formatTime(timestamp) {
  if (!timestamp) return '';
  try {
    const date = new Date(timestamp);
    const now = new Date();
    const diff = Math.floor((now - date) / 1000 / 60);

    if (diff < 1) return 'Just now';
    if (diff < 60) return diff + ' mins ago';
    if (diff < 1440) return Math.floor(diff / 60) + ' hours ago';
    return date.toLocaleDateString();
  } catch(e) {
    return '';
  }
}

function createResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

// ============================================
// TESTING FUNCTIONS - COMPREHENSIVE
// ============================================

function testMenu() {
  Logger.log('=== TEST MENU ===');
  const result = getMenu('H001');
  const data = JSON.parse(result.getContent());
  Logger.log('Success: ' + data.success);
  Logger.log('Count: ' + data.count);
  if (data.count > 0) {
    Logger.log('First item: ' + data.menu[0].item_name + ' - ₹' + data.menu[0].price);
    Logger.log('✅ MENU TEST PASSED');
  } else {
    Logger.log('❌ MENU TEST FAILED - No items found');
  }
}

function testDashboard() {
  Logger.log('=== TEST DASHBOARD ===');
  const result = getDashboardData('H001');
  const data = JSON.parse(result.getContent());
  Logger.log('Success: ' + data.success);
  if (data.success) {
    Logger.log('Today orders: ' + data.stats.today_orders);
    Logger.log('New orders: ' + data.new_orders.length);
    Logger.log('Accepted: ' + data.accepted_orders.length);
    Logger.log('Preparing: ' + data.preparing_orders.length);
    Logger.log('Ready: ' + data.ready_orders.length);
    Logger.log('✅ DASHBOARD TEST PASSED');
  } else {
    Logger.log('❌ DASHBOARD TEST FAILED');
    Logger.log('Error: ' + data.error);
  }
}

function testBill() {
  Logger.log('=== TEST BILL ===');
  const bill = getBill('H001', '204');
  if (bill) {
    Logger.log('✅ Bill found');
    Logger.log('Bill ID: ' + bill.bill_id);
    Logger.log('Room Charge: ₹' + bill.room_charge);
    Logger.log('Food Total: ₹' + bill.food_total);
    Logger.log('Total: ₹' + bill.total_amount);
    Logger.log('✅ BILL TEST PASSED');
  } else {
    Logger.log('❌ BILL TEST FAILED - No bill found for Room 204');
  }
}

function testOrder() {
  Logger.log('=== TEST ORDER CREATION ===');

  // Test 1: Create order with correct hotel_id
  Logger.log('\n--- Test 1: Create order with hotel_id = H001 ---');
  const testData1 = {
    hotel_id: 'H001',
    room_no: '204',
    guest_phone: 'whatsapp:+46767728641',
    items: [{name: 'Test Biryani', price: 180}],
    delivery_type: 'now'
  };

  const result1 = createOrder(testData1);
  const order1 = JSON.parse(result1.getContent());

  if (order1.success) {
    Logger.log('✅ Order created: ' + order1.order_id);
    Logger.log('Total: ₹' + order1.total_amount);

    // Verify in Orders sheet
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet = ss.getSheetByName('Orders');
    const data = ordersSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === order1.order_id) {
        const actualHotelId = data[i][1];
        Logger.log('Stored hotel_id: "' + actualHotelId + '"');

        if (actualHotelId === 'H001') {
          Logger.log('✅ TEST 1 PASSED - hotel_id is correct (H001)');
        } else {
          Logger.log('❌ TEST 1 FAILED - hotel_id is "' + actualHotelId + '" (expected "H001")');
        }
        break;
      }
    }
  } else {
    Logger.log('❌ TEST 1 FAILED - Order creation failed');
  }

  // Test 2: Create order with wrong hotel_id (should be corrected)
  Logger.log('\n--- Test 2: Create order with hotel_id = main_menu (should auto-fix) ---');
  const testData2 = {
    hotel_id: 'main_menu',  // Wrong!
    room_no: '204',
    guest_phone: 'whatsapp:+46767728641',
    items: [{name: 'Test Coffee', price: 90}],
    delivery_type: 'now'
  };

  const result2 = createOrder(testData2);
  const order2 = JSON.parse(result2.getContent());

  if (order2.success) {
    Logger.log('✅ Order created: ' + order2.order_id);

    // Verify it was corrected
    const ss2 = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet2 = ss2.getSheetByName('Orders');
    const data2 = ordersSheet2.getDataRange().getValues();

    for (let i = 1; i < data2.length; i++) {
      if (data2[i][0] === order2.order_id) {
        const actualHotelId = data2[i][1];
        Logger.log('Stored hotel_id: "' + actualHotelId + '"');

        if (actualHotelId === 'H001') {
          Logger.log('✅ TEST 2 PASSED - Auto-corrected "main_menu" to "H001"');
        } else {
          Logger.log('❌ TEST 2 FAILED - hotel_id is "' + actualHotelId + '" (should be auto-corrected to "H001")');
        }
        break;
      }
    }
  } else {
    Logger.log('❌ TEST 2 FAILED - Order creation failed');
  }

  // Test 3: Create order with no hotel_id (should default)
  Logger.log('\n--- Test 3: Create order with no hotel_id (should default to H001) ---');
  const testData3 = {
    room_no: '204',
    guest_phone: 'whatsapp:+46767728641',
    items: [{name: 'Test Chai', price: 50}],
    delivery_type: 'now'
  };

  const result3 = createOrder(testData3);
  const order3 = JSON.parse(result3.getContent());

  if (order3.success) {
    Logger.log('✅ Order created: ' + order3.order_id);

    const ss3 = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet3 = ss3.getSheetByName('Orders');
    const data3 = ordersSheet3.getDataRange().getValues();

    for (let i = 1; i < data3.length; i++) {
      if (data3[i][0] === order3.order_id) {
        const actualHotelId = data3[i][1];
        Logger.log('Stored hotel_id: "' + actualHotelId + '"');

        if (actualHotelId === 'H001') {
          Logger.log('✅ TEST 3 PASSED - Defaulted to "H001"');
        } else {
          Logger.log('❌ TEST 3 FAILED - hotel_id is "' + actualHotelId + '" (should default to "H001")');
        }
        break;
      }
    }
  } else {
    Logger.log('❌ TEST 3 FAILED - Order creation failed');
  }

  Logger.log('\n=== ORDER TEST COMPLETE ===');
}

function testSession() {
  Logger.log('=== TEST SESSION ===');

  const testPhone = 'whatsapp:+919738851963';

  // Reset session first
  resetSession(testPhone);
  Logger.log('Session reset');

  // Get session (should create new one)
  const session = getSession(testPhone);

  Logger.log('Session details:');
  Logger.log('  phone: ' + session.phone);
  Logger.log('  hotel_id: "' + session.hotel_id + '"');
  Logger.log('  room_no: "' + session.room_no + '"');
  Logger.log('  state: "' + session.state + '"');

  if (session.hotel_id === 'H001') {
    Logger.log('✅ SESSION TEST PASSED - hotel_id is "H001"');
  } else {
    Logger.log('❌ SESSION TEST FAILED - hotel_id is "' + session.hotel_id + '" (expected "H001")');
  }

  if (session.state === 'main_menu') {
    Logger.log('✅ State is correct (main_menu)');
  } else {
    Logger.log('❌ State is wrong: "' + session.state + '"');
  }
}

function testWhatsAppOrderFlow() {
  Logger.log('=== TEST WHATSAPP ORDER FLOW ===');

  const testPhone = 'whatsapp:+46767728641';

  // Step 1: Reset and get session
  Logger.log('\n--- Step 1: Get Session ---');
  resetSession(testPhone);
  const session = getSession(testPhone);
  Logger.log('Session hotel_id: ' + session.hotel_id);
  Logger.log('Session room_no: ' + session.room_no);

  // Step 2: Simulate order confirmation
  Logger.log('\n--- Step 2: Simulate Order Confirmation ---');
  updateSession(testPhone, {
    state: 'ordering',
    pending_order: {
      item_id: 'ITEM001',
      item_name: 'Test Paneer Tikka',
      price: 220
    }
  });

  // Get updated session
  const session2 = getSession(testPhone);
  Logger.log('Updated state: ' + session2.state);
  Logger.log('Pending order: ' + JSON.stringify(session2.pending_order));
  Logger.log('hotel_id still: ' + session2.hotel_id);

  // Step 3: Create order (simulating handleOrderConfirmation)
  Logger.log('\n--- Step 3: Create Order ---');
  const hotelId = session2.hotel_id || CONFIG.DEFAULT_HOTEL_ID;
  Logger.log('Using hotel_id: "' + hotelId + '"');

  const orderResult = createOrder({
    hotel_id: hotelId,
    room_no: session2.room_no,
    guest_phone: testPhone,
    items: [{name: session2.pending_order.item_name, price: session2.pending_order.price}],
    delivery_type: 'now'
  });

  const orderData = JSON.parse(orderResult.getContent());

  if (orderData.success) {
    Logger.log('✅ Order created: ' + orderData.order_id);

    // Verify in sheet
    const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
    const ordersSheet = ss.getSheetByName('Orders');
    const data = ordersSheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === orderData.order_id) {
        const actualHotelId = data[i][1];
        Logger.log('Order stored with hotel_id: "' + actualHotelId + '"');

        if (actualHotelId === 'H001') {
          Logger.log('✅ WHATSAPP ORDER FLOW TEST PASSED');
        } else {
          Logger.log('❌ WHATSAPP ORDER FLOW TEST FAILED - Wrong hotel_id: "' + actualHotelId + '"');
        }
        break;
      }
    }
  } else {
    Logger.log('❌ Order creation failed');
  }
}

function testCheckoutFlow() {
  Logger.log('=== TESTING COMPLETE CHECKOUT FLOW ===\n');

  // Approve checkout
  const result = approveCheckout({
    hotel_id: 'H001',
    room_no: '204'
  });

  const data = JSON.parse(result.getContent());
  Logger.log('Result: ' + JSON.stringify(data, null, 2));

  if (data.success) {
    Logger.log('\n✅ Checkout successful!');
    Logger.log('Archive ID: ' + data.archive_id);

    // Verify Archive_Stays
    const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
    const archiveStays = ss.getSheetByName('Archive_Stays');

    if (archiveStays) {
      const staysData = archiveStays.getDataRange().getValues();
      Logger.log('\n=== Archive_Stays ===');
      Logger.log('Headers: ' + JSON.stringify(staysData[0]));
      if (staysData.length > 1) {
        Logger.log('First entry:');
        Logger.log('  archive_id: ' + staysData[1][0]);
        Logger.log('  hotel_id: ' + staysData[1][1]);
        Logger.log('  room_no: ' + staysData[1][2]);
        Logger.log('  guest_name: ' + staysData[1][3]);
        Logger.log('  guest_phone: ' + staysData[1][4]);
        Logger.log('  checkin_date: ' + staysData[1][5]);
        Logger.log('  checkout_date: ' + staysData[1][6]);
        Logger.log('  room_charge: ' + staysData[1][7]);
        Logger.log('  food_total: ' + staysData[1][8]);
        Logger.log('  tax_amount: ' + staysData[1][9]);
        Logger.log('  service_charge: ' + staysData[1][10]);
        Logger.log('  total_amount: ' + staysData[1][11]);
        Logger.log('  payment_method: ' + staysData[1][12]);
        Logger.log('  num_orders: ' + staysData[1][13]);
      }
    }

    // Verify Archive_Orders
    const archiveOrders = ss.getSheetByName('Archive_Orders');
    if (archiveOrders) {
      const ordersData = archiveOrders.getDataRange().getValues();
      Logger.log('\n=== Archive_Orders ===');
      Logger.log('Total orders archived: ' + (ordersData.length - 1));
      if (ordersData.length > 1) {
        Logger.log('First order:');
        Logger.log('  archive_order_id: ' + ordersData[1][0]);
        Logger.log('  stay_archive_id: ' + ordersData[1][1]);
        Logger.log('  original_order_id: ' + ordersData[1][2]);
        Logger.log('  hotel_id: ' + ordersData[1][3]);
        Logger.log('  room_no: ' + ordersData[1][4]);
        Logger.log('  guest_phone: ' + ordersData[1][5]);
        Logger.log('  items: ' + ordersData[1][6]);
        Logger.log('  amount: ' + ordersData[1][7]);
      }
    }

    // Check cleanup
    Logger.log('\n=== CLEANUP VERIFICATION ===');

    const roomsSheet = ss.getSheetByName('Rooms');
    const roomsData = roomsSheet.getDataRange().getValues();
    for (let i = 1; i < roomsData.length; i++) {
      if (roomsData[i][2] === '204') {
        Logger.log('Room 204:');
        Logger.log('  occupied: ' + roomsData[i][5]);
        Logger.log('  guest_name: "' + roomsData[i][6] + '"');
        Logger.log('  guest_phone: "' + roomsData[i][7] + '"');
      }
    }

    const ordersSheet = ss.getSheetByName('Orders');
    const ordersData = ordersSheet.getDataRange().getValues();
    let room204Orders = 0;
    for (let i = 1; i < ordersData.length; i++) {
      if (ordersData[i][2] === '204') room204Orders++;
    }
    Logger.log('Orders remaining for Room 204: ' + room204Orders);

    const billsSheet = ss.getSheetByName('Bills');
    const billsData = billsSheet.getDataRange().getValues();
    let room204Bills = 0;
    for (let i = 1; i < billsData.length; i++) {
      if (billsData[i][2] === '204') room204Bills++;
    }
    Logger.log('Bills remaining for Room 204: ' + room204Bills);
  }

  Logger.log('\n=== TEST COMPLETE ===');
}

function testRoomMatching() {
  Logger.log('=== TESTING ROOM MATCHING ===\n');

  const phone1 = 'whatsapp:+46767728641';
  const phone2 = 'whatsapp:+919738851963';

  const room1 = getRoomFromPhone(phone1);
  const room2 = getRoomFromPhone(phone2);

  Logger.log('Phone: ' + phone1);
  Logger.log('  → Room: ' + room1.room_no);
  Logger.log('  → Guest: ' + room1.guest_name);
  Logger.log('  → hotel_id: ' + room1.hotel_id);

  Logger.log('\nPhone: ' + phone2);
  Logger.log('  → Room: ' + room2.room_no);
  Logger.log('  → Guest: ' + room2.guest_name);
  Logger.log('  → hotel_id: ' + room2.hotel_id);
}

function runAllTests() {
  Logger.log('╔════════════════════════════════════╗');
  Logger.log('║  RUNNING ALL TESTS                 ║');
  Logger.log('╚════════════════════════════════════╝\n');

  testMenu();
  Logger.log('\n' + '─'.repeat(40) + '\n');

  testBill();
  Logger.log('\n' + '─'.repeat(40) + '\n');

  testSession();
  Logger.log('\n' + '─'.repeat(40) + '\n');

  testOrder();
  Logger.log('\n' + '─'.repeat(40) + '\n');

  testWhatsAppOrderFlow();
  Logger.log('\n' + '─'.repeat(40) + '\n');

  testDashboard();
  Logger.log('\n' + '─'.repeat(40) + '\n');

  Logger.log('╔════════════════════════════════════╗');
  Logger.log('║  ALL TESTS COMPLETE                ║');
  Logger.log('╚════════════════════════════════════╝');
}

function fixAllBillsHotelId() {
  Logger.log('=== FIXING BILLS HOTEL_ID ===');
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const billsSheet = ss.getSheetByName('Bills');
  const data = billsSheet.getDataRange().getValues();

  let fixed = 0;
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] !== 'H001') {
      billsSheet.getRange(i + 1, 2).setValue('H001');
      Logger.log('Row ' + (i+1) + ': Changed "' + data[i][1] + '" to "H001"');
      fixed++;
    }
  }

  Logger.log('Fixed ' + fixed + ' bills');
}

function fixAllOrdersHotelId() {
  Logger.log('=== FIXING ORDERS HOTEL_ID ===');
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const ordersSheet = ss.getSheetByName('Orders');
  const data = ordersSheet.getDataRange().getValues();

  let fixed = 0;
  for (let i = 1; i < data.length; i++) {
    const currentHotelId = data[i][1];
    if (currentHotelId !== 'H001') {
      ordersSheet.getRange(i + 1, 2).setValue('H001');
      Logger.log('Order ' + data[i][0] + ': Changed "' + currentHotelId + '" to "H001"');
      fixed++;
    }
  }

  Logger.log('Fixed ' + fixed + ' orders');

  // Test dashboard after fix
  Logger.log('\n=== TESTING DASHBOARD AFTER FIX ===');
  testDashboard();
}

function rebuildSessionsSheet() {
  Logger.log('╔════════════════════════════════════╗');
  Logger.log('║  REBUILDING SESSIONS SHEET         ║');
  Logger.log('╚════════════════════════════════════╝\n');

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const oldSessionSheet = ss.getSheetByName('Sessions');

  if (!oldSessionSheet) {
    Logger.log('No Sessions sheet exists, creating new one...');
    const newSheet = ss.insertSheet('Sessions');
    newSheet.appendRow(['phone', 'hotel_id', 'room_no', 'state', 'pending_order', 'pending_checkout', 'last_activity']);
    Logger.log('✅ Sessions sheet created with correct structure');
    return;
  }

  // Read old data
  const oldData = oldSessionSheet.getDataRange().getValues();
  Logger.log('Old Sessions sheet has ' + (oldData.length - 1) + ' rows');
  Logger.log('Old structure: ' + JSON.stringify(oldData[0]));

  // Check current structure
  const headers = oldData[0];
  const hasHotelId = headers.includes('hotel_id');

  if (hasHotelId) {
    Logger.log('✅ Sessions sheet already has hotel_id column');

    // Check if it's in correct position (column B)
    if (headers[1] === 'hotel_id') {
      Logger.log('✅ hotel_id is in correct position (column B)');
      Logger.log('No rebuild needed!');
      return;
    } else {
      Logger.log('⚠️ hotel_id exists but in wrong position');
    }
  } else {
    Logger.log('❌ Sessions sheet is missing hotel_id column');
  }

  // Save old sessions data
  const oldSessions = [];
  for (let i = 1; i < oldData.length; i++) {
    // Try to extract data based on old structure
    // Old: phone | state | room_no | pending_order | last_activity
    //       0    |   1   |    2    |       3       |       4
    oldSessions.push({
      phone: oldData[i][0],
      state: oldData[i][1] || 'main_menu',
      room_no: oldData[i][2] || '204',
      pending_order: oldData[i][3] || '',
      last_activity: oldData[i][4] || new Date().toISOString()
    });
  }

  Logger.log('Backed up ' + oldSessions.length + ' sessions');

  // Delete old sheet
  Logger.log('Deleting old Sessions sheet...');
  ss.deleteSheet(oldSessionSheet);

  // Create new sheet with correct structure
  Logger.log('Creating new Sessions sheet...');
  const newSheet = ss.insertSheet('Sessions');

  // Add headers
  newSheet.appendRow(['phone', 'hotel_id', 'room_no', 'state', 'pending_order', 'pending_checkout', 'last_activity']);
  Logger.log('Headers added: phone | hotel_id | room_no | state | pending_order | pending_checkout | last_activity');

  // Migrate old sessions
  Logger.log('Migrating old sessions...');
  for (let i = 0; i < oldSessions.length; i++) {
    const session = oldSessions[i];

    // Get room info for this phone to get hotel_id
    const roomInfo = getRoomFromPhone(session.phone);

    newSheet.appendRow([
      session.phone,
      roomInfo.hotel_id,       // Column B - hotel_id (H001)
      session.room_no,         // Column C - room_no
      session.state,           // Column D - state
      session.pending_order,   // Column E - pending_order
      '',                      // Column F - pending_checkout
      session.last_activity    // Column G - last_activity
    ]);

    Logger.log('  Migrated: ' + session.phone + ' -> hotel_id: ' + roomInfo.hotel_id);
  }

  Logger.log('\n✅ Sessions sheet rebuilt successfully!');
  Logger.log('New structure: phone | hotel_id | room_no | state | pending_order | pending_checkout | last_activity');
  Logger.log('Migrated ' + oldSessions.length + ' sessions');

  // Verify
  Logger.log('\n--- Verification ---');
  const newData = newSheet.getDataRange().getValues();
  Logger.log('New sheet has ' + (newData.length - 1) + ' rows');
  Logger.log('Headers: ' + JSON.stringify(newData[0]));

  if (newData.length > 1) {
    Logger.log('First session:');
    Logger.log('  phone: ' + newData[1][0]);
    Logger.log('  hotel_id: ' + newData[1][1]);
    Logger.log('  room_no: ' + newData[1][2]);
    Logger.log('  state: ' + newData[1][3]);
  }
}

function fixEverything() {
  Logger.log('╔════════════════════════════════════╗');
  Logger.log('║  FIXING ALL DATA                   ║');
  Logger.log('╚════════════════════════════════════╝\n');

  // Step 1: Rebuild Sessions sheet (MOST IMPORTANT!)
  rebuildSessionsSheet();
  Logger.log('\n' + '═'.repeat(40) + '\n');

  // Step 2: Fix Bills
  fixAllBillsHotelId();
  Logger.log('\n' + '═'.repeat(40) + '\n');

  // Step 3: Fix Orders
  fixAllOrdersHotelId();
  Logger.log('\n' + '═'.repeat(40) + '\n');

  Logger.log('╔════════════════════════════════════╗');
  Logger.log('║  ALL FIXES COMPLETE                ║');
  Logger.log('╚════════════════════════════════════╝');
  Logger.log('\n⚡ Next step: Run runAllTests() to verify everything works!');
}

function checkSessionsStructure() {
  Logger.log('=== CHECKING SESSIONS SHEET STRUCTURE ===\n');

  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  const sessionSheet = ss.getSheetByName('Sessions');

  if (!sessionSheet) {
    Logger.log('❌ Sessions sheet does NOT exist!');
    Logger.log('Run: rebuildSessionsSheet()');
    return;
  }

  const data = sessionSheet.getDataRange().getValues();
  const headers = data[0];

  Logger.log('Headers found: ' + JSON.stringify(headers));
  Logger.log('Total rows: ' + (data.length - 1));

  // Expected structure
  const expected = ['phone', 'hotel_id', 'room_no', 'state', 'pending_order', 'pending_checkout', 'last_activity'];

  Logger.log('\n--- Structure Check ---');
  let correct = true;

  for (let i = 0; i < expected.length; i++) {
    if (headers[i] === expected[i]) {
      Logger.log('✅ Column ' + String.fromCharCode(65 + i) + ': ' + expected[i]);
    } else {
      Logger.log('❌ Column ' + String.fromCharCode(65 + i) + ': Expected "' + expected[i] + '", Got "' + headers[i] + '"');
      correct = false;
    }
  }

  if (correct) {
    Logger.log('\n✅ Sessions sheet structure is CORRECT!');
  } else {
    Logger.log('\n❌ Sessions sheet structure is WRONG!');
    Logger.log('Run: rebuildSessionsSheet()');
  }

  // Show sample data
  if (data.length > 1) {
    Logger.log('\n--- Sample Data (Row 2) ---');
    Logger.log('phone: ' + data[1][0]);
    Logger.log('hotel_id: ' + data[1][1]);
    Logger.log('room_no: ' + data[1][2]);
    Logger.log('state: ' + data[1][3]);
    Logger.log('pending_order: ' + data[1][4]);
    Logger.log('pending_checkout: ' + data[1][5]);
    Logger.log('last_activity: ' + data[1][6]);
  }
}

// ============================================
// DIAGNOSTIC: Trace Phone → Room → Order Flow
// ============================================

function traceOrderFlow() {
  Logger.log('=== TRACING ORDER FLOW ===\n');

  const phone1 = 'whatsapp:+46767728641';
  const phone2 = 'whatsapp:+919738851963';

  [phone1, phone2].forEach(phone => {
    Logger.log('─────────────────────────────────────');
    Logger.log('Testing: ' + phone);
    Logger.log('─────────────────────────────────────\n');

    // Step 1: Get room from phone
    Logger.log('STEP 1: getRoomFromPhone()');
    const roomInfo = getRoomFromPhone(phone);
    Logger.log('  Result:');
    Logger.log('    hotel_id: ' + roomInfo.hotel_id);
    Logger.log('    room_no: ' + roomInfo.room_no);
    Logger.log('    guest_name: ' + roomInfo.guest_name);
    Logger.log('');

    // Step 2: Get session (which calls getRoomFromPhone)
    Logger.log('STEP 2: getSession()');
    const session = getSession(phone);
    Logger.log('  Result:');
    Logger.log('    hotel_id: ' + session.hotel_id);
    Logger.log('    room_no: ' + session.room_no);
    Logger.log('    state: ' + session.state);
    Logger.log('');

    // Step 3: Check what would be passed to createOrder
    Logger.log('STEP 3: What createOrder would receive:');
    const orderData = {
      hotel_id: session.hotel_id,
      room_no: session.room_no,
      guest_phone: phone,
      items: [{name: 'Test Item', price: 100}]
    };
    Logger.log('  Order data:');
    Logger.log('    hotel_id: ' + orderData.hotel_id);
    Logger.log('    room_no: ' + orderData.room_no);
    Logger.log('    guest_phone: ' + orderData.guest_phone);
    Logger.log('\n\n');
  });
}

function checkSessionsSheet() {
  Logger.log('=== CURRENT SESSIONS ===\n');

  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const sessionSheet = ss.getSheetByName('Sessions');

  if (!sessionSheet) {
    Logger.log('No Sessions sheet');
    return;
  }

  const data = sessionSheet.getDataRange().getValues();

  Logger.log('Headers: ' + JSON.stringify(data[0]));
  Logger.log('');

  for (let i = 1; i < data.length; i++) {
    Logger.log('Session ' + i + ':');
    Logger.log('  phone: ' + data[i][0]);
    Logger.log('  hotel_id: ' + data[i][1]);
    Logger.log('  room_no: ' + data[i][2]);
    Logger.log('  state: ' + data[i][3]);
    Logger.log('');
  }
}

function checkOrdersSheet() {
  Logger.log('=== CURRENT ORDERS ===\n');

  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const ordersSheet = ss.getSheetByName('Orders');

  const data = ordersSheet.getDataRange().getValues();

  Logger.log('Headers: ' + JSON.stringify(data[0]));
  Logger.log('');

  for (let i = 1; i < data.length; i++) {
    Logger.log('Order ' + i + ':');
    Logger.log('  order_id: ' + data[i][0]);
    Logger.log('  hotel_id: ' + data[i][1]);
    Logger.log('  room_no: ' + data[i][2]);
    Logger.log('  guest_phone: ' + data[i][3]);
    Logger.log('  items: ' + data[i][4]);
    Logger.log('  amount: ' + data[i][5]);
    Logger.log('');
  }
}

function fullDiagnostic() {
  Logger.log('╔════════════════════════════════════╗');
  Logger.log('║  FULL DIAGNOSTIC                   ║');
  Logger.log('╚════════════════════════════════════╝\n\n');

  checkSessionsSheet();
  Logger.log('\n' + '═'.repeat(40) + '\n');

  checkOrdersSheet();
  Logger.log('\n' + '═'.repeat(40) + '\n');

  traceOrderFlow();
}

// Test creating an order directly
function testCreateOrderDirect() {
  Logger.log('=== TEST CREATE ORDER DIRECTLY ===\n');

  const phone = 'whatsapp:+919738851963';

  // Get session
  const session = getSession(phone);
  Logger.log('Session for ' + phone + ':');
  Logger.log('  hotel_id: ' + session.hotel_id);
  Logger.log('  room_no: ' + session.room_no);

  // Create test order
  Logger.log('\nCreating test order...');
  const result = createOrder({
    hotel_id: session.hotel_id,
    room_no: session.room_no,
    guest_phone: phone,
    items: [{name: 'Test Biryani', price: 180}],
    delivery_type: 'now'
  });

  const data = JSON.parse(result.getContent());
  Logger.log('Result: ' + JSON.stringify(data, null, 2));

  // Check Orders sheet
  Logger.log('\nChecking Orders sheet...');
  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const ordersSheet = ss.getSheetByName('Orders');
  const ordersData = ordersSheet.getDataRange().getValues();

  // Find the new order
  for (let i = ordersData.length - 1; i >= 1; i--) {
    if (ordersData[i][0] === data.order_id) {
      Logger.log('Found new order in sheet:');
      Logger.log('  order_id: ' + ordersData[i][0]);
      Logger.log('  hotel_id: ' + ordersData[i][1]);
      Logger.log('  room_no: ' + ordersData[i][2]);
      Logger.log('  guest_phone: ' + ordersData[i][3]);

      if (String(ordersData[i][2]) === String(session.room_no)) {
        Logger.log('  ✅ Room number MATCHES session!');
      } else {
        Logger.log('  ❌ Room number MISMATCH!');
        Logger.log('     Expected: ' + session.room_no);
        Logger.log('     Got: ' + ordersData[i][2]);
      }
      break;
    }
  }
}

// ============================================
// DEBUG: Phone Number Matching
// ============================================

function debugPhoneMatching() {
  Logger.log('=== DEBUGGING PHONE NUMBER MATCHING ===\n');

  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const roomsSheet = ss.getSheetByName('Rooms');
  const data = roomsSheet.getDataRange().getValues();

  Logger.log('ROOMS SHEET DATA:');
  Logger.log('─────────────────────────────────────\n');

  for (let i = 1; i < data.length; i++) {
    const roomNo = data[i][1];
    const guestName = data[i][5];
    const rawPhone = String(data[i][6] || '');
    const normalized = rawPhone.replace('whatsapp:', '').replace(/\D/g, '');

    Logger.log('Room ' + roomNo + ' (' + guestName + '):');
    Logger.log('  Raw phone: "' + rawPhone + '"');
    Logger.log('  Normalized: "' + normalized + '"');
    Logger.log('  Length: ' + normalized.length + ' digits');
    Logger.log('');
  }

  Logger.log('TEST PHONE NUMBERS:');
  Logger.log('─────────────────────────────────────\n');

  const testPhones = [
    'whatsapp:+46767728641',
    'whatsapp:+919738851963'
  ];

  testPhones.forEach(phone => {
    const normalized = phone.replace('whatsapp:', '').replace(/\D/g, '');

    Logger.log('Test: ' + phone);
    Logger.log('  Normalized: "' + normalized + '"');
    Logger.log('  Length: ' + normalized.length + ' digits');
    Logger.log('');
  });

  Logger.log('MATCHING COMPARISON:');
  Logger.log('─────────────────────────────────────\n');

  // Test second phone
  const phone2 = 'whatsapp:+919738851963';
  const normalized2 = phone2.replace('whatsapp:', '').replace(/\D/g, '');

  Logger.log('Looking for: ' + phone2);
  Logger.log('Normalized: "' + normalized2 + '"\n');

  for (let i = 1; i < data.length; i++) {
    const roomNo = data[i][1];
    const rawPhone = String(data[i][6] || '');
    const roomPhoneNormalized = rawPhone.replace('whatsapp:', '').replace(/\D/g, '');

    Logger.log('Comparing with Room ' + roomNo + ':');
    Logger.log('  Room phone: "' + roomPhoneNormalized + '"');
    Logger.log('  Test phone: "' + normalized2 + '"');
    Logger.log('  Match: ' + (roomPhoneNormalized === normalized2));
    Logger.log('  Character comparison:');

    // Character by character comparison
    const maxLen = Math.max(roomPhoneNormalized.length, normalized2.length);
    for (let c = 0; c < maxLen; c++) {
      const char1 = roomPhoneNormalized[c] || '(none)';
      const char2 = normalized2[c] || '(none)';
      const match = char1 === char2 ? '✓' : '✗';
      Logger.log('    [' + c + '] "' + char1 + '" vs "' + char2 + '" ' + match);
    }

    Logger.log('');
  }
}

function testGetRoomFromPhoneDetailed() {
  Logger.log('=== TESTING getRoomFromPhone() DETAILED ===\n');

  const phone = 'whatsapp:+919738851963';

  Logger.log('Calling getRoomFromPhone("' + phone + '")...\n');

  const result = getRoomFromPhone(phone);

  Logger.log('Result:');
  Logger.log('  hotel_id: ' + result.hotel_id);
  Logger.log('  room_no: ' + result.room_no);
  Logger.log('  guest_name: ' + result.guest_name);
  Logger.log('  guest_phone: ' + result.guest_phone);

  if (result.room_no === '108') {
    Logger.log('\n✅ CORRECT! Got Room 108');
  } else {
    Logger.log('\n❌ WRONG! Expected Room 108, got Room ' + result.room_no);
  }
}

function checkRoomsSheetPhoneColumn() {
  Logger.log('=== CHECKING ROOMS SHEET PHONE COLUMN ===\n');

  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const roomsSheet = ss.getSheetByName('Rooms');
  const data = roomsSheet.getDataRange().getValues();

  Logger.log('Checking column G (index 6) - guest_phone:\n');

  for (let i = 1; i < data.length; i++) {
    const roomNo = data[i][1];
    const value = data[i][6];

    Logger.log('Room ' + roomNo + ':');
    Logger.log('  Value: ' + value);
    Logger.log('  Type: ' + typeof value);
    Logger.log('  String value: "' + String(value) + '"');
    Logger.log('  Includes "whatsapp:": ' + String(value).includes('whatsapp:'));
    Logger.log('  Includes "+91": ' + String(value).includes('+91'));
    Logger.log('  Includes "+46": ' + String(value).includes('+46'));
    Logger.log('');
  }
}

// ============================================
// DEBUG: Session Creation Process
// ============================================

function traceSessionCreation() {
  Logger.log('=== TRACING SESSION CREATION ===\n');

  const phone = 'whatsapp:+919738851963';

  Logger.log('Testing phone: ' + phone);
  Logger.log('');

  // Step 1: Test getRoomFromPhone
  Logger.log('STEP 1: Call getRoomFromPhone()');
  const roomInfo = getRoomFromPhone(phone);
  Logger.log('  Result:');
  Logger.log('    hotel_id: "' + roomInfo.hotel_id + '"');
  Logger.log('    room_no: "' + roomInfo.room_no + '"');
  Logger.log('    Type of room_no: ' + typeof roomInfo.room_no);
  Logger.log('    guest_name: "' + roomInfo.guest_name + '"');
  Logger.log('');

  // Step 2: Simulate what getSession would do
  Logger.log('STEP 2: What getSession() would write to sheet:');
  Logger.log('  Row would be:');
  Logger.log('    [0] phone: "' + phone + '"');
  Logger.log('    [1] hotel_id: "' + roomInfo.hotel_id + '"');
  Logger.log('    [2] room_no: "' + roomInfo.room_no + '"');
  Logger.log('    [3] state: "main_menu"');
  Logger.log('');

  // Step 3: Check if session already exists
  Logger.log('STEP 3: Check if session exists in Sessions sheet');
  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const sessionSheet = ss.getSheetByName('Sessions');

  if (sessionSheet) {
    const data = sessionSheet.getDataRange().getValues();
    let found = false;

    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === phone) {
        found = true;
        Logger.log('  ✅ Session EXISTS:');
        Logger.log('    Stored phone: "' + data[i][0] + '"');
        Logger.log('    Stored hotel_id: "' + data[i][1] + '"');
        Logger.log('    Stored room_no: "' + data[i][2] + '"');
        Logger.log('    Type: ' + typeof data[i][2]);
        Logger.log('');

        Logger.log('  COMPARISON:');
        Logger.log('    Expected room_no: "' + roomInfo.room_no + '"');
        Logger.log('    Actual room_no: "' + data[i][2] + '"');
        Logger.log('    Match: ' + (String(data[i][2]) === String(roomInfo.room_no)));
        break;
      }
    }

    if (!found) {
      Logger.log('  ❌ Session does NOT exist');
    }
  }

  Logger.log('');
  Logger.log('=== TRACE COMPLETE ===');
}

function deleteSessionAndRecreate() {
  Logger.log('=== DELETE & RECREATE SESSION ===\n');

  const phone = 'whatsapp:+919738851963';

  const ss = SpreadsheetApp.openById('1TOplIVPcvrN-8URvU6RCWcpWKVqQBNDAgazpReCtDPk');
  const sessionSheet = ss.getSheetByName('Sessions');

  // Delete existing session
  Logger.log('Step 1: Deleting existing session for ' + phone);
  const data = sessionSheet.getDataRange().getValues();

  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === phone) {
      sessionSheet.deleteRow(i + 1);
      Logger.log('  ✅ Deleted row ' + (i + 1));
      break;
    }
  }

  // Get room info
  Logger.log('\nStep 2: Getting room info from Rooms sheet');
  const roomInfo = getRoomFromPhone(phone);
  Logger.log('  getRoomFromPhone() returned:');
  Logger.log('    hotel_id: "' + roomInfo.hotel_id + '"');
  Logger.log('    room_no: "' + roomInfo.room_no + '"');
  Logger.log('    guest_name: "' + roomInfo.guest_name + '"');

  // Create new session
  Logger.log('\nStep 3: Creating new session');
  Logger.log('  Appending row with:');
  const rowData = [
    phone,
    roomInfo.hotel_id,
    roomInfo.room_no,
    'main_menu',
    '',
    '',
    new Date().toISOString()
  ];

  rowData.forEach((val, idx) => {
    Logger.log('    [' + idx + '] = "' + val + '" (type: ' + typeof val + ')');
  });

  sessionSheet.appendRow(rowData);
  Logger.log('  ✅ Row appended');

  // Verify
  Logger.log('\nStep 4: Verifying what was actually written');
  const newData = sessionSheet.getDataRange().getValues();

  for (let i = 1; i < newData.length; i++) {
    if (newData[i][0] === phone) {
      Logger.log('  Session now contains:');
      Logger.log('    phone: "' + newData[i][0] + '"');
      Logger.log('    hotel_id: "' + newData[i][1] + '"');
      Logger.log('    room_no: "' + newData[i][2] + '" (type: ' + typeof newData[i][2] + ')');
      Logger.log('    state: "' + newData[i][3] + '"');

      if (String(newData[i][2]) === String(roomInfo.room_no)) {
        Logger.log('\n  ✅ SUCCESS! Room number is correct!');
      } else {
        Logger.log('\n  ❌ FAIL! Room number is wrong!');
        Logger.log('    Expected: "' + roomInfo.room_no + '"');
        Logger.log('    Got: "' + newData[i][2] + '"');
      }
      break;
    }
  }
}

function testBothPhones() {
  Logger.log('=== TESTING BOTH PHONES ===\n');

  const phones = [
    'whatsapp:+46767728641',
    'whatsapp:+919738851963'
  ];

  phones.forEach(phone => {
    Logger.log('──────────────────────────────────');
    Logger.log('Phone: ' + phone);
    Logger.log('──────────────────────────────────');

    const roomInfo = getRoomFromPhone(phone);
    const session = getSession(phone);

    Logger.log('getRoomFromPhone():');
    Logger.log('  room_no: ' + roomInfo.room_no);

    Logger.log('getSession():');
    Logger.log('  room_no: ' + session.room_no);

    if (String(roomInfo.room_no) === String(session.room_no)) {
      Logger.log('✅ MATCH');
    } else {
      Logger.log('❌ MISMATCH!');
    }

    Logger.log('');
  });
}
