const MENU_SHEET_NAME = 'Menu';
const ORDER_SHEET_NAME = 'Order';
const TZ = Session.getScriptTimeZone() || 'Asia/Kuala_Lumpur';

function doGet() {
  try {
    return json_(getMenuData());
  } catch (err) {
    return json_({ error: err.message });
  }
}

function doPost(e) {
  try {
    return json_(submitOrder(JSON.parse(e.postData.contents)));
  } catch (err) {
    return json_({ success: false, message: 'Ralat sistem: ' + err.message });
  }
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Mengambil senarai menu beserta baki hari ini
 */
function getMenuData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const menuSheet = ss.getSheetByName(MENU_SHEET_NAME);
  const orderSheet = ss.getSheetByName(ORDER_SHEET_NAME);

  if (!menuSheet || !orderSheet) {
    throw new Error('Pastikan tab "Menu" dan "Order" wujud dalam Google Sheet.');
  }

  const orderedTodayMap = getOrderedTodayMap_(orderSheet);
  const menuValues = menuSheet.getDataRange().getValues();
  const items = [];

  // Mula dari baris 2 (andaikan baris 1 adalah header)
  for (let i = 1; i < menuValues.length; i++) {
    const itemName = String(menuValues[i][0] || '').trim();
    const price = Number(menuValues[i][1]) || 0;
    const quota = Number(menuValues[i][2]) || 0;

    if (!itemName) continue;

    const ordered = orderedTodayMap[itemName.toLowerCase()] || 0;
    const remaining = Math.max(0, quota - ordered);

    items.push({
      item: itemName,
      price: price,
      quota: quota,
      remaining: remaining
    });
  }

  return items;
}

/**
 * Menghantar order baru dengan semakan semula baki di server (LockService)
 */
function submitOrder(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // Elak dua pelanggan bertembung kuota serentak
  } catch (e) {
    return { success: false, message: 'Sistem sibuk sebentar. Sila cuba hantar semula.' };
  }

  try {
    const nama = String(payload.nama || '').trim();
    const telefon = String(payload.telefon || '').trim();
    const cart = Array.isArray(payload.items) ? payload.items : [];

    if (!nama || !telefon) {
      return { success: false, message: 'Sila isi Nama dan No. Telefon anda.' };
    }

    const validCart = cart.filter(c => Number(c.qty) > 0);
    if (validCart.length === 0) {
      return { success: false, message: 'Sila pilih sekurang-kurangnya satu item.' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const menuSheet = ss.getSheetByName(MENU_SHEET_NAME);
    const orderSheet = ss.getSheetByName(ORDER_SHEET_NAME);

    // Semak baki terkini daripada Sheet
    const orderedTodayMap = getOrderedTodayMap_(orderSheet);
    const menuValues = menuSheet.getDataRange().getValues();
    const menuMap = {};

    for (let i = 1; i < menuValues.length; i++) {
      const name = String(menuValues[i][0] || '').trim();
      if (!name) continue;
      const price = Number(menuValues[i][1]) || 0;
      const quota = Number(menuValues[i][2]) || 0;
      menuMap[name.toLowerCase()] = { name, price, quota };
    }

    // Validasi setiap item dalam bakul terhadap baki semasa
    const rowsToPrepare = [];
    for (let i = 0; i < validCart.length; i++) {
      const c = validCart[i];
      const key = String(c.item || '').trim().toLowerCase();
      const qty = Math.floor(Number(c.qty));
      const menuInfo = menuMap[key];

      if (!menuInfo) {
        return { success: false, message: `Item "${c.item}" tidak dijumpai dalam menu.` };
      }

      const alreadyOrdered = orderedTodayMap[key] || 0;
      const remaining = Math.max(0, menuInfo.quota - alreadyOrdered);

      if (qty > remaining) {
        const msg = remaining === 0
          ? `Maaf, "${menuInfo.name}" sudah penuh hari ini.`
          : `Maaf, baki "${menuInfo.name}" hanya tinggal ${remaining} sahaja.`;
        return {
          success: false,
          message: msg,
          menu: getMenuData() // Hantar baki terkini ke frontend
        };
      }

      rowsToPrepare.push({
        item: menuInfo.name,
        qty: qty,
        total: Number((menuInfo.price * qty).toFixed(2))
      });
    }

    // Jana No. Order seterusnya (contoh: ORD-001)
    const orderId = getNextOrderId_(orderSheet);
    const now = new Date();

    const newRows = rowsToPrepare.map(r => [
      orderId,       // A: No. Order
      now,           // B: Masa
      nama,          // C: Nama
      "'" + telefon, // D: Telefon (simpan sebagai teks supaya 0 di depan tak hilang)
      r.item,        // E: Item
      r.qty,         // F: Kuantiti
      r.total,       // G: Jumlah
      'Baru'         // H: Status
    ]);

    const startRow = orderSheet.getLastRow() + 1;
    orderSheet.getRange(startRow, 1, newRows.length, 8).setValues(newRows);
    // Format kolum Masa
    orderSheet.getRange(startRow, 2, newRows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

    const grandTotal = rowsToPrepare.reduce((sum, r) => sum + r.total, 0);

    return {
      success: true,
      orderId: orderId,
      grandTotal: grandTotal,
      message: `Terima kasih ${nama}! Order ${orderId} berjaya dihantar (Jumlah: RM ${grandTotal.toFixed(2)}).`,
      menu: getMenuData()
    };

  } catch (err) {
    return { success: false, message: 'Ralat sistem: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Kira jumlah kuantiti item yang sudah ditempah hari ini (Status bukan "Batal")
 */
function getOrderedTodayMap_(orderSheet) {
  const map = {};
  const lastRow = orderSheet.getLastRow();
  if (lastRow < 2) return map;

  const todayStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const values = orderSheet.getRange(2, 1, lastRow - 1, 8).getValues();

  for (let i = 0; i < values.length; i++) {
    const masaVal = values[i][1];       // B: Masa
    const itemName = String(values[i][4] || '').trim(); // E: Item
    const qty = Number(values[i][5]) || 0;              // F: Kuantiti
    const status = String(values[i][7] || '').trim().toLowerCase(); // H: Status

    if (!itemName || status === 'batal') continue;

    let rowDateStr = '';
    if (masaVal instanceof Date && !isNaN(masaVal)) {
      rowDateStr = Utilities.formatDate(masaVal, TZ, 'yyyy-MM-dd');
    } else if (typeof masaVal === 'string' && masaVal.trim()) {
      const parsed = new Date(masaVal);
      if (!isNaN(parsed)) {
        rowDateStr = Utilities.formatDate(parsed, TZ, 'yyyy-MM-dd');
      } else {
        rowDateStr = masaVal.slice(0, 10);
      }
    }

    if (rowDateStr === todayStr) {
      const key = itemName.toLowerCase();
      map[key] = (map[key] || 0) + qty;
    }
  }

  return map;
}

/**
 * Jana ID order berurutan: ORD-001, ORD-002, ...
 */
function getNextOrderId_(orderSheet) {
  const lastRow = orderSheet.getLastRow();
  if (lastRow < 2) return 'ORD-001';

  const ids = orderSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  let maxNum = 0;

  for (let i = 0; i < ids.length; i++) {
    const str = String(ids[i][0] || '').trim();
    const match = str.match(/ORD-(\d+)/i);
    if (match) {
      const num = parseInt(match[1], 10);
      if (num > maxNum) maxNum = num;
    }
  }

  const nextNum = maxNum + 1;
  return 'ORD-' + String(nextNum).padStart(3, '0');
}
