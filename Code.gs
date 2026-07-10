// ═══════════════════════════════════════════════════════════════════
//  Lucky & Lux Chair — Google Apps Script  v2.6
//
//  Changes from v2.5 → v2.6:
//  + FIX: sale+swap now writes BOTH the OUT (source color) AND the
//    IN (destination color) to Stock Ledger. Previously only the OUT
//    was written, so the destination SKU went negative when sold —
//    it was debited by the sale OUT but never credited by a swap IN.
//    Root cause of MM-LB / MM-RP negative stock (June 2026).
//  + Swap entries (sale+swap AND standalone swap_only) now populate
//    Product Name / Frame / Seat Color via prodMap — same convention
//    as normal sale OUT rows (previously left blank).
//  + doPost now expects data.swap.in_sku (+ optional in_qty) for
//    sale+swap. Requires the matching index.html update (destination
//    SKU dropdown) — see separate patch notes.
//
//  Full data flow:
//  ┌─────────────┐   doPost (sale)   ┌──────────────────────┐
//  │  Web App    │ ────────────────► │  Sales Transactions  │
//  └─────────────┘                   └──────────────────────┘
//         │                                    │
//         │  ledger writes per item            │ (XLOOKUP formulas)
//         ▼                                    ▼
//  ┌──────────────┐  SUMIF formula   ┌──────────────────────┐
//  │ Stock Ledger │ ◄──────────────  │    Stock Summary     │
//  └──────────────┘                  └──────────────────────┘
//         ▲
//         │  processStockUpdates() — ADJ (recount) / IN (restock)
//  ┌──────────────┐
//  │ Stock Updates│  ← Mon fills this tab manually
//  └──────────────┘
//
//  Stock Ledger column map (1-based):
//  A=1 Date  B=2 Product_ID  C=3 Product Name  D=4 Frame
//  E=5 Seat Color  F=6 Type(IN/OUT/ADJ)  G=7 Qty(+/-)
//  H=8 Ref/Batch   I=9 Order No.  J=10 Remarks
//
//  Sales Transactions column map (1-based, data from row 4):
//  A=1  Order No.       B=2  Sale Date      C=3  Timestamp
//  D=4  Product_ID      E=5  Product Name*  F=6  Frame*
//  G=7  Seat Color TH*  H=8  Qty            I=9  Unit Price ฿
//  J=10 Discount %      K=11 Disc. ฿/ord   L=12 Net Unit ฿*
//  M=13 Net Total ฿*    N=14 Unit Cost ฿*  O=15 Total Cost ฿*
//  P=16 Gross Profit*   Q=17 Customer       R=18 Cus. Type
//  S=19 Channel         T=20 Use/Segment    U=21 Notes
//  (* = formula / XLOOKUP, not static value)
//
//  Stock Updates column map (data from row 3):
//  A=1 Type (RECOUNT/RESTOCK)  B=2 Product_ID  C=3 Qty
//  D=4 Note/Lot Name           E=5 Date         F=6 Status  G=7 Processed At
// ═══════════════════════════════════════════════════════════════════

// ── Shared constant ──────────────────────────────────────────────────
// Max rows scanned when finding the next empty row in Stock Ledger.
// Increase if your ledger ever exceeds this.
const LEDGER_SCAN_LIMIT = 3000;


// ════════════════════════════════════════════════════════════════════
//  doGet — return product list grouped by frame
// ════════════════════════════════════════════════════════════════════
function doGet(e) {
  const ss       = SpreadsheetApp.getActiveSpreadsheet();
  const data     = ss.getSheetByName("Products").getDataRange().getValues();
  const products = { MM: [], OR: [], LUX: [] };

  for (let i = 2; i < data.length; i++) {
    const pid   = data[i][0];
    const frame = data[i][2];
    if (!pid || !frame || products[frame] === undefined) continue;
    products[frame].push({
      id   : pid,
      color: data[i][4] || data[i][5],  // TH name, fall back to EN
      cost : data[i][6],
      sell : data[i][7]
    });
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true, products }))
    .setMimeType(ContentService.MimeType.JSON);
}


// ════════════════════════════════════════════════════════════════════
//  doPost — record a sale and/or cushion swap
// ════════════════════════════════════════════════════════════════════
function doPost(e) {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const data = JSON.parse(e.postData.contents);

  // ── Swap only (no sale) ─────────────────────────────────────────
  if (data.type === "swap_only") {
    writeSwap(ss, data);
    return ContentService
      .createTextOutput(JSON.stringify({ success: true }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // ── Sale ────────────────────────────────────────────────────────
  const prodMap  = buildProductMap(ss);
  const saleSh   = ss.getSheetByName("Sales Transactions");
  const ledger   = ss.getSheetByName("Stock Ledger");

  // Next Order No. — scan col A for the current max
  const colAVals  = saleSh.getRange("A4:A500").getValues().flat()
                          .filter(v => v !== "" && !isNaN(Number(v)));
  const nextOrder = colAVals.length === 0 ? 1 : Math.max(...colAVals.map(Number)) + 1;

  // First empty row in Sales Transactions — scan col D
  const colDVals = saleSh.getRange("D4:D500").getValues().flat();
  let firstEmpty = 4;
  for (let i = 0; i < colDVals.length; i++) {
    if (colDVals[i] === "") { firstEmpty = i + 4; break; }
  }

  const discPct = (data.discount_pct || 0) / 100;
  const discThb = data.discount_thb  || 0;

  // Grab ledger next-row ONCE before the loop so each write
  // doesn't re-scan the sheet from scratch on every iteration.
  let ledgerNextRow = getLedgerNextRow(ledger);

  data.items.forEach((item, i) => {
    const r   = firstEmpty + i;
    const pid = item.product_id;

    // ── 1. Static values ─────────────────────────────────────────
    saleSh.getRange(r, 1, 1, 4).setValues([[
      nextOrder, data.date, new Date(), pid
    ]]);
    saleSh.getRange(r, 8, 1, 4).setValues([[
      item.qty, item.unit_price, discPct, discThb
    ]]);
    saleSh.getRange(r, 17, 1, 5).setValues([[
      data.customer    || "",
      data.cus_type    || "",
      data.channel     || "",
      data.use_segment || "",
      data.notes       || ""
    ]]);

    // ── 2. Formula columns ───────────────────────────────────────
    writeSaleFormulas(saleSh, r);

    // ── 3. Stock Ledger OUT ──────────────────────────────────────
    const prod = prodMap[pid] || {};
    ledger.getRange(ledgerNextRow, 1, 1, 10).setValues([[
      data.date,
      pid,
      prod.name  || "",
      prod.frame || "",
      prod.color || "",
      "OUT",
      -item.qty,
      `SALE-ORDER-${nextOrder}-${pid}`,
      nextOrder,
      data.customer ? `ขายให้ ${data.customer}` : "sale"
    ]]);
    ledgerNextRow++;
  });

  // ── Optional: cushion swap (OUT source + IN destination) ───────
  // alongside the sale. FIXED in v2.6: previously only wrote the OUT
  // for the source color — the destination SKU never got credited
  // with stock before being debited by the sale's own OUT above,
  // which is exactly what caused MM-LB / MM-RP to go negative.
  if (data.swap && data.swap.out_sku) {
    const swapRef  = `SWAP-ORDER-${nextOrder}`;
    const swapNote = data.swap.note || "สลับเบาะพร้อม sale";

    // 1) OUT from source color (cushion/frame removed from this SKU)
    const outProd = prodMap[data.swap.out_sku] || {};
    ledger.getRange(ledgerNextRow, 1, 1, 10).setValues([[
      data.date,
      data.swap.out_sku,
      outProd.name  || "",
      outProd.frame || "",
      outProd.color || "",
      "OUT",
      -(data.swap.out_qty || 1),
      swapRef,
      nextOrder,
      swapNote
    ]]);
    ledgerNextRow++;

    // 2) IN to destination color (the SKU actually sold)
    if (data.swap.in_sku) {
      const inProd = prodMap[data.swap.in_sku] || {};
      ledger.getRange(ledgerNextRow, 1, 1, 10).setValues([[
        data.date,
        data.swap.in_sku,
        inProd.name  || "",
        inProd.frame || "",
        inProd.color || "",
        "IN",
        (data.swap.in_qty || data.swap.out_qty || 1),
        swapRef,
        nextOrder,
        swapNote
      ]]);
      ledgerNextRow++;
    }
  }

  return ContentService
    .createTextOutput(JSON.stringify({ success: true, order: nextOrder }))
    .setMimeType(ContentService.MimeType.JSON);
}


// ════════════════════════════════════════════════════════════════════
//  installRowFormulas
//  Run ONCE from menu to (re)install all formulas on existing rows.
//  Uses batch setFormulas() — much faster than cell-by-cell.
// ════════════════════════════════════════════════════════════════════
function installRowFormulas() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const sheet   = ss.getSheetByName("Sales Transactions");
  const lastRow = Math.max(sheet.getLastRow(), 4);
  const numRows = lastRow - 3;  // rows 4 → lastRow

  // ── Fill missing Order No. values ───────────────────────────────
  const colAVals  = sheet.getRange(4, 1, numRows, 1).getValues().flat();
  let   lastOrder = "";
  for (let i = 0; i < numRows; i++) {
    const v = colAVals[i];
    if (v !== "" && v !== null && !isNaN(Number(v))) {
      lastOrder = v;
    } else if ((v === "" || v === null) && lastOrder !== "") {
      sheet.getRange(i + 4, 1).setValue(lastOrder);
    }
  }

  // ── Build formula arrays (one entry per row, batched by column) ──
  const colE  = [], colF  = [], colG  = [];
  const colL  = [], colM  = [];
  const colN  = [], colO  = [], colP  = [];

  for (let i = 0; i < numRows; i++) {
    const r = i + 4;
    colE.push([`=IFERROR(XLOOKUP(D${r},Products!$A:$A,Products!$B:$B),"")`]);
    colF.push([`=IFERROR(XLOOKUP(D${r},Products!$A:$A,Products!$C:$C),"")`]);
    colG.push([
      `=IFERROR(IF(XLOOKUP(D${r},Products!$A:$A,Products!$E:$E,"")<>"",` +
      `XLOOKUP(D${r},Products!$A:$A,Products!$E:$E,""),` +
      `XLOOKUP(D${r},Products!$A:$A,Products!$F:$F,"")),"")`
    ]);
    colL.push([`=IFERROR(IF(H${r}=0,"",I${r}*(1-J${r})-IF(H${r}>0,K${r}/H${r},0)),"")`]);
    colM.push([`=IFERROR(IF(H${r}=0,"",L${r}*H${r}),"")`]);
    colN.push([`=IFERROR(XLOOKUP(D${r},Products!$A:$A,Products!$G:$G),"")`]);
    colO.push([`=IFERROR(IF(OR(H${r}="",N${r}=""),"",N${r}*H${r}),"")`]);
    colP.push([`=IFERROR(IF(H${r}=0,"",(L${r}-N${r})*H${r}),"")`]);
  }

  sheet.getRange(4, 5,  numRows, 1).setFormulas(colE);
  sheet.getRange(4, 6,  numRows, 1).setFormulas(colF);
  sheet.getRange(4, 7,  numRows, 1).setFormulas(colG);
  sheet.getRange(4, 12, numRows, 1).setFormulas(colL);
  sheet.getRange(4, 13, numRows, 1).setFormulas(colM);
  sheet.getRange(4, 14, numRows, 1).setFormulas(colN);
  sheet.getRange(4, 15, numRows, 1).setFormulas(colO);
  sheet.getRange(4, 16, numRows, 1).setFormulas(colP);

  SpreadsheetApp.getUi().alert(
    `✅ Done! Formulas installed on rows 4–${lastRow}.\n\n` +
    `• Order No. filled in all blank rows\n` +
    `• Col E, F, G → XLOOKUP from Products\n` +
    `• Col L, M    → Net Unit / Net Total\n` +
    `• Col N       → Unit Cost (XLOOKUP)\n` +
    `• Col O       → Total Cost (N×H)\n` +
    `• Col P       → Gross Profit`
  );
}


// ════════════════════════════════════════════════════════════════════
//  backfillStockLedger
//  Run ONCE to write OUT entries for all sales recorded before v2.4.
//  Safe: checks existing ledger refs — no duplicates.
// ════════════════════════════════════════════════════════════════════
function backfillStockLedger() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const saleSh  = ss.getSheetByName("Sales Transactions");
  const ledger  = ss.getSheetByName("Stock Ledger");
  const prodMap = buildProductMap(ss);

  // Existing ledger refs (col H) — used to skip already-written rows
  const ledgerRefs = new Set(
    ledger.getRange("H4:H1000").getValues().flat()
          .filter(v => v !== "").map(String)
  );

  const lastRow = saleSh.getLastRow();
  if (lastRow < 4) { SpreadsheetApp.getUi().alert("No sales rows found."); return; }

  const salesData = saleSh.getRange(4, 1, lastRow - 3, 8).getValues();
  let written = 0, skipped = 0;
  let ledgerNextRow = getLedgerNextRow(ledger);

  salesData.forEach(row => {
    const orderNo = row[0];
    const date    = row[1];
    const pid     = row[3];
    const qty     = row[7];
    if (!pid || !qty || qty <= 0) return;

    const ref = `SALE-ORDER-${orderNo}-${pid}`;
    if (ledgerRefs.has(ref)) { skipped++; return; }

    const prod = prodMap[pid] || {};
    ledger.getRange(ledgerNextRow, 1, 1, 10).setValues([[
      date, pid,
      prod.name  || "",
      prod.frame || "",
      prod.color || "",
      "OUT", -qty, ref, orderNo,
      "sale"
    ]]);
    ledgerRefs.add(ref);
    ledgerNextRow++;
    written++;
  });

  SpreadsheetApp.getUi().alert(
    `✅ Stock Ledger backfill complete!\n\n` +
    `• ${written} OUT entries written\n` +
    `• ${skipped} already existed (skipped)\n\n` +
    `Stock Summary will now reflect all past sales.`
  );
}


// ════════════════════════════════════════════════════════════════════
//  syncStockSummary — adds any SKUs from Products not yet in Summary
// ════════════════════════════════════════════════════════════════════
function syncStockSummary() {
  const ss        = SpreadsheetApp.getActiveSpreadsheet();
  const prodSheet = ss.getSheetByName("Products");
  const sumSheet  = ss.getSheetByName("Stock Summary");

  // All products from Products sheet
  const prodData = prodSheet.getDataRange().getValues();
  const products = [];
  for (let i = 2; i < prodData.length; i++) {
    const pid = prodData[i][0], frame = prodData[i][2];
    if (!pid || !frame) continue;
    products.push({
      id   : pid,
      name : prodData[i][1],
      frame,
      color: prodData[i][4] || prodData[i][5],
      cost : prodData[i][6]
    });
  }

  // Existing SKUs in Stock Summary
  const sumData     = sumSheet.getDataRange().getValues();
  const existingIds = new Set();
  for (let i = 2; i < sumData.length; i++) {
    if (sumData[i][0]) existingIds.add(String(sumData[i][0]));
  }

  const toAdd = products.filter(p => !existingIds.has(p.id));
  if (toAdd.length === 0) {
    SpreadsheetApp.getUi().alert("✅ Stock Summary is already in sync — nothing to add.");
    return;
  }

  // Find last data row in Stock Summary
  let lastDataRow = 2;
  for (let i = 2; i < sumData.length; i++) {
    if (sumData[i][0]) lastDataRow = i + 1;
  }
  const insertRow = lastDataRow + 1;

  toAdd.forEach((p, offset) => {
    const r = insertRow + offset;
    sumSheet.getRange(r, 1, 1, 5).setValues([[p.id, p.name, p.frame, p.color, p.cost]]);
    sumSheet.getRange(r, 6).setFormula(
      `=IFERROR(SUMIF('Stock Ledger'!$B:$B,A${r},'Stock Ledger'!$G:$G),0)`
    );
    sumSheet.getRange(r, 7).setFormula(`=IFERROR(IF(F${r}=0,0,F${r}*E${r}),0)`);
    sumSheet.getRange(r, 8).setFormula(`=IF(F${r}<=0,"⛔ OUT",IF(F${r}<=3,"⚠️ LOW","✓ OK"))`);
  });

  formatStockSummary();
  SpreadsheetApp.getUi().alert(
    `✅ Synced! Added ${toAdd.length} new SKU(s):\n` + toAdd.map(p => p.id).join(", ")
  );
}


// ════════════════════════════════════════════════════════════════════
//  Stock Updates Pipeline  (v2.5)
// ════════════════════════════════════════════════════════════════════

/**
 * setupStockUpdatesSheet
 * Run ONCE from the menu to create the "Stock Updates" input tab.
 */
function setupStockUpdatesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let ws   = ss.getSheetByName('Stock Updates');

  if (ws) {
    const ui   = SpreadsheetApp.getUi();
    const resp = ui.alert(
      'Sheet "Stock Updates" already exists.',
      'Reset it? (all existing data will be cleared)',
      ui.ButtonSet.YES_NO
    );
    if (resp !== ui.Button.YES) return;
    ws.clear();
  } else {
    ws = ss.insertSheet('Stock Updates');
  }

  // Title row
  ws.getRange('A1:G1').merge()
    .setValue('📋 STOCK UPDATES — Lucky & Lux')
    .setBackground('#1a1510').setFontColor('#ffffff')
    .setFontSize(14).setFontWeight('bold');

  // Header row
  ws.getRange(2, 1, 1, 7)
    .setValues([['Type', 'Product_ID', 'Qty', 'Note / Lot Name', 'Date', 'Status', 'Processed At']])
    .setFontWeight('bold').setBackground('#f5a623').setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  // Column widths
  [110, 110, 70, 200, 110, 200, 160].forEach((w, i) => ws.setColumnWidth(i + 1, w));

  // Dropdown validation on Type column
  ws.getRange('A3:A200').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['RECOUNT', 'RESTOCK'], true)
      .setAllowInvalid(false).build()
  );

  ws.setFrozenRows(2);

  // Example rows (italicised so they look like placeholders)
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  ws.getRange(3, 1, 3, 5).setValues([
    ['RECOUNT', 'MM-GO',  10, 'นับจริง มิ.ย. 2026', today],
    ['RESTOCK', 'OR-GH',   8, 'LOT-JUN2026',         today],
    ['RECOUNT', 'LUX-FT',  5, 'นับจริง มิ.ย. 2026', today],
  ]).setBackground('#fff8e1').setFontColor('#5d4037').setFontStyle('italic');

  // Usage note in cell tooltip
  ws.getRange('A1').setNote(
    'RECOUNT: ใส่ยอดจริงที่นับได้ → script คำนวณผลต่างและเขียน ADJ\n' +
    'RESTOCK: ใส่จำนวนที่รับเข้าใหม่ → script เขียน IN ตรงๆ\n\n' +
    'กรอกข้อมูลตั้งแต่แถว 3 แล้วรัน "🔄 Process Stock Updates" จากเมนู'
  );

  SpreadsheetApp.getUi().alert(
    '✅ Sheet "Stock Updates" ready!\n\n' +
    'วิธีใช้:\n' +
    '1. ลบ 3 แถวตัวอย่าง แล้วกรอกข้อมูลจริงตั้งแต่แถว 3\n' +
    '2. รัน "🔄 Process Stock Updates" จากเมนู 🪑 Lucky & Lux\n' +
    '3. คอลัมน์ Status จะแสดง ✅ DONE หรือ ⛔ ERROR\n' +
    '4. แถวที่ ✅ แล้วจะถูกข้ามอัตโนมัติเมื่อรันครั้งถัดไป'
  );
}


/**
 * processStockUpdates
 * Main pipeline — run from the menu whenever there are new rows to process.
 * RECOUNT → calculates diff vs live ledger balance, writes ADJ entry.
 * RESTOCK → writes IN entry directly with the qty provided.
 * Rows already marked ✅ are skipped automatically (safe to re-run).
 */
function processStockUpdates() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const updSh   = ss.getSheetByName('Stock Updates');
  const ledger  = ss.getSheetByName('Stock Ledger');
  const prodMap = buildProductMap(ss);

  if (!updSh) {
    SpreadsheetApp.getUi().alert('❌ ไม่พบ sheet "Stock Updates"\nรัน "⚙️ Setup Stock Updates Sheet" ก่อน');
    return;
  }

  const lastRow = updSh.getLastRow();
  if (lastRow < 3) {
    SpreadsheetApp.getUi().alert('ไม่มีข้อมูลใน Stock Updates (ยังไม่มีแถวข้อมูล)');
    return;
  }

  // ── Read the entire input range at once ─────────────────────────
  const rows = updSh.getRange(3, 1, lastRow - 2, 7).getValues();

  // ── Build live balance map from Stock Ledger (col B = pid, col G = qty) ──
  const ledgerData = ledger.getRange(`B4:G${LEDGER_SCAN_LIMIT}`).getValues();
  const balanceMap = {};
  ledgerData.forEach(row => {
    const pid = String(row[0]).trim();
    const qty = Number(row[5]);
    if (pid) balanceMap[pid] = (balanceMap[pid] || 0) + qty;
  });

  // ── Starting row for new ledger entries ─────────────────────────
  let ledgerNextRow = getLedgerNextRow(ledger);

  const tz     = Session.getScriptTimeZone();
  const now    = new Date();
  const today  = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const nowStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');

  let doneCount = 0, skipCount = 0, errorCount = 0;
  const errorDetails = [];

  rows.forEach((row, i) => {
    const sheetRow = i + 3;
    const type     = String(row[0]).trim().toUpperCase();
    const pid      = String(row[1]).trim().toUpperCase();
    const qtyRaw   = row[2];
    const note     = String(row[3]).trim();
    const dateRaw  = row[4];
    const status   = String(row[5]).trim();

    // Skip completely blank rows
    if (!type && !pid) return;

    // Skip rows already processed
    if (status.startsWith('✅')) { skipCount++; return; }

    // ── Validate ────────────────────────────────────────────────
    const errs = [];
    if (type !== 'RECOUNT' && type !== 'RESTOCK')
      errs.push('Type ต้องเป็น RECOUNT หรือ RESTOCK');
    if (!pid)
      errs.push('ไม่มี Product_ID');
    if (qtyRaw === '' || qtyRaw === null || isNaN(Number(qtyRaw)))
      errs.push('Qty ไม่ถูกต้อง');
    if (type === 'RESTOCK' && !note)
      errs.push('RESTOCK ต้องมี Note / Lot Name');

    const qty  = Number(qtyRaw);
    const prod = prodMap[pid];

    if (!errs.length && qty < 0 && type === 'RESTOCK')
      errs.push('RESTOCK Qty ต้องเป็นบวก');
    if (!errs.length && !prod)
      errs.push(`Product_ID "${pid}" ไม่พบใน Products`);

    if (errs.length) {
      updSh.getRange(sheetRow, 6).setValue('⛔ ERROR: ' + errs.join(' | '))
           .setBackground('#fde8e6').setFontColor('#c0392b');
      updSh.getRange(sheetRow, 7).setValue(nowStr);
      errorCount++;
      errorDetails.push(`แถว ${sheetRow} (${pid}): ${errs.join(', ')}`);
      return;
    }

    // ── Resolve date ────────────────────────────────────────────
    const entryDate = (dateRaw instanceof Date && !isNaN(dateRaw))
      ? Utilities.formatDate(dateRaw, tz, 'yyyy-MM-dd')
      : (dateRaw ? String(dateRaw).trim() : today);

    // ── Build ledger entry values ────────────────────────────────
    let ledgerType, ledgerQty, ref, remarks;

    if (type === 'RECOUNT') {
      const current = balanceMap[pid] || 0;
      const diff    = qty - current;

      if (diff === 0) {
        updSh.getRange(sheetRow, 6).setValue('✅ DONE (ยอดตรง ไม่มีผลต่าง)')
             .setBackground('#d4edda').setFontColor('#1a5c2e');
        updSh.getRange(sheetRow, 7).setValue(nowStr);
        doneCount++;
        return;
      }

      ledgerType = 'ADJ';
      ledgerQty  = diff;
      ref        = note || `RECOUNT-${entryDate}`;
      remarks    = `นับจริง: ${qty} | ระบบ: ${current} | ผลต่าง: ${diff > 0 ? '+' : ''}${diff}`;

      // Update in-memory balance so subsequent RECOUNT rows for the
      // same SKU in this batch are calculated against the new value.
      balanceMap[pid] = current + diff;

    } else {
      // RESTOCK
      ledgerType = 'IN';
      ledgerQty  = qty;
      ref        = note;   // lot name goes in Ref / Batch column
      remarks    = `รับเข้า: ${qty} ชิ้น — ${note}`;
      balanceMap[pid] = (balanceMap[pid] || 0) + qty;
    }

    // ── Write to Stock Ledger ────────────────────────────────────
    ledger.getRange(ledgerNextRow, 1, 1, 10).setValues([[
      entryDate,   // A Date
      pid,         // B Product_ID
      prod.name,   // C Product Name
      prod.frame,  // D Frame
      prod.color,  // E Seat Color
      ledgerType,  // F Type
      ledgerQty,   // G Qty
      ref,         // H Ref / Batch
      '',          // I Order No. (not applicable for stock ops)
      remarks      // J Remarks
    ]]);
    ledgerNextRow++;

    // ── Mark done ────────────────────────────────────────────────
    const doneLabel = type === 'RECOUNT'
      ? `✅ DONE — ADJ ${ledgerQty >= 0 ? '+' : ''}${ledgerQty}`
      : `✅ DONE — IN +${ledgerQty}`;
    updSh.getRange(sheetRow, 6).setValue(doneLabel)
         .setBackground('#d4edda').setFontColor('#1a5c2e');
    updSh.getRange(sheetRow, 7).setValue(nowStr);
    doneCount++;
  });

  // ── Summary ──────────────────────────────────────────────────────
  let msg = `✅ เสร็จแล้ว!\n\n` +
    `• บันทึกสำเร็จ : ${doneCount} แถว\n` +
    `• ข้ามแล้ว (✅) : ${skipCount} แถว\n` +
    `• Error         : ${errorCount} แถว`;
  if (errorDetails.length) msg += '\n\nError details:\n' + errorDetails.join('\n');
  msg += '\n\nStock Summary อัปเดตอัตโนมัติแล้ว';
  SpreadsheetApp.getUi().alert(msg);
}


// ════════════════════════════════════════════════════════════════════
//  Helpers
// ════════════════════════════════════════════════════════════════════

/**
 * buildProductMap — Product_ID → {name, frame, color, cost, sell}
 * Reads the Products sheet once and returns a lookup object.
 */
function buildProductMap(ss) {
  const data = ss.getSheetByName("Products").getDataRange().getValues();
  const map  = {};
  for (let i = 2; i < data.length; i++) {
    const pid = data[i][0];
    if (!pid) continue;
    map[pid] = {
      name  : data[i][1],
      frame : data[i][2],
      color : data[i][4] || data[i][5],
      cost  : data[i][6],
      sell  : data[i][7]
    };
  }
  return map;
}

/**
 * getLedgerNextRow — scan col B of Stock Ledger and return the first empty row index.
 * Centralised so no function needs to repeat this scan internally.
 */
function getLedgerNextRow(ledger) {
  const colB = ledger.getRange(`B4:B${LEDGER_SCAN_LIMIT}`).getValues().flat();
  for (let i = 0; i < colB.length; i++) {
    if (colB[i] === '') return i + 4;
  }
  return LEDGER_SCAN_LIMIT + 4;  // fallback if ledger is completely full
}

/**
 * writeSaleFormulas — set all formula columns for one row in Sales Transactions.
 * Extracted so both doPost() and installRowFormulas() share the same formula strings.
 */
function writeSaleFormulas(sheet, r) {
  sheet.getRange(r, 5).setFormula(
    `=IFERROR(XLOOKUP(D${r},Products!$A:$A,Products!$B:$B),"")`
  );
  sheet.getRange(r, 6).setFormula(
    `=IFERROR(XLOOKUP(D${r},Products!$A:$A,Products!$C:$C),"")`
  );
  sheet.getRange(r, 7).setFormula(
    `=IFERROR(IF(XLOOKUP(D${r},Products!$A:$A,Products!$E:$E,"")<>"",` +
    `XLOOKUP(D${r},Products!$A:$A,Products!$E:$E,""),` +
    `XLOOKUP(D${r},Products!$A:$A,Products!$F:$F,"")),"")`
  );
  sheet.getRange(r, 12).setFormula(
    `=IFERROR(IF(H${r}=0,"",I${r}*(1-J${r})-IF(H${r}>0,K${r}/H${r},0)),"")`
  );
  sheet.getRange(r, 13).setFormula(
    `=IFERROR(IF(H${r}=0,"",L${r}*H${r}),"")`
  );
  sheet.getRange(r, 14).setFormula(
    `=IFERROR(XLOOKUP(D${r},Products!$A:$A,Products!$G:$G),"")`
  );
  sheet.getRange(r, 15).setFormula(
    `=IFERROR(IF(OR(H${r}="",N${r}=""),"",N${r}*H${r}),"")`
  );
  sheet.getRange(r, 16).setFormula(
    `=IFERROR(IF(H${r}=0,"",(L${r}-N${r})*H${r}),"")`
  );
}

/**
 * writeSwap — write a cushion swap pair (OUT + IN) for a standalone swap (no sale).
 * v2.6: now looks up Product Name/Frame/Color via prodMap (was blank before).
 */
function writeSwap(ss, data) {
  const ledger  = ss.getSheetByName("Stock Ledger");
  const prodMap = buildProductMap(ss);
  const nextRow = getLedgerNextRow(ledger);
  const ref     = `SWAP-${data.date}`;
  const note    = data.swap.note || "สลับเบาะ";

  const outProd = prodMap[data.swap.out_sku] || {};
  const inProd  = prodMap[data.swap.in_sku]  || {};

  ledger.getRange(nextRow, 1, 1, 10).setValues([[
    data.date, data.swap.out_sku, outProd.name || "", outProd.frame || "", outProd.color || "",
    "OUT", -(data.swap.out_qty || 1), ref, "", note
  ]]);
  ledger.getRange(nextRow + 1, 1, 1, 10).setValues([[
    data.date, data.swap.in_sku, inProd.name || "", inProd.frame || "", inProd.color || "",
    "IN", (data.swap.in_qty || 1), ref, "", note
  ]]);
}


// ════════════════════════════════════════════════════════════════════
//  Triggers & Formatting
// ════════════════════════════════════════════════════════════════════

// ════════════════════════════════════════════════════════════════════
//  repairStockSummaryFormulas
//  Run ONCE to ensure every row in Stock Summary has:
//  - The correct SUMIF formula in col F
//  - The correct IF formula in col H (status label)
//  - The correct color formatting
//  Safe to run multiple times — just overwrites formulas in place.
// ════════════════════════════════════════════════════════════════════
function repairStockSummaryFormulas() {
  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  const ws  = ss.getSheetByName("Stock Summary");
  if (!ws) { SpreadsheetApp.getUi().alert("Stock Summary sheet not found."); return; }

  const lastRow = ws.getLastRow();
  if (lastRow < 3) { SpreadsheetApp.getUi().alert("No data rows found."); return; }

  const numRows = lastRow - 2;  // rows 3 → lastRow
  const colA    = ws.getRange(3, 1, numRows, 1).getValues().flat();

  const formulasF = [];  // SUMIF  — current stock
  const formulasG = [];  // stock value
  const formulasH = [];  // status label

  for (let i = 0; i < numRows; i++) {
    const r = i + 3;
    if (!colA[i]) {
      formulasF.push(['']);
      formulasG.push(['']);
      formulasH.push(['']);
      continue;
    }
    formulasF.push([`=IFERROR(SUMIF('Stock Ledger'!$B:$B,A${r},'Stock Ledger'!$G:$G),0)`]);
    formulasG.push([`=IFERROR(IF(F${r}=0,0,F${r}*E${r}),0)`]);
    formulasH.push([`=IF(F${r}<=0,"⛔ OUT",IF(F${r}<=3,"⚠️ LOW","✓ OK"))`]);
  }

  ws.getRange(3, 6, numRows, 1).setFormulas(formulasF);
  ws.getRange(3, 7, numRows, 1).setFormulas(formulasG);
  ws.getRange(3, 8, numRows, 1).setFormulas(formulasH);

  // Repaint all colors with the corrected logic
  formatStockSummary();

  SpreadsheetApp.getUi().alert(
    `✅ Stock Summary repaired!\n\n` +
    `• Col F → SUMIF formula reinstalled (${numRows} rows)\n` +
    `• Col G → Stock value formula reinstalled\n` +
    `• Col H → Status formula reinstalled\n` +
    `• Colors repainted to match actual stock numbers`
  );
}


function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🪑 Lucky & Lux')
    .addItem('Sync Stock Summary ← Products', 'syncStockSummary')
    .addItem('🔧 Repair Stock Summary Formulas & Colors', 'repairStockSummaryFormulas')
    .addSeparator()
    .addItem('🔄 Process Stock Updates', 'processStockUpdates')
    .addItem('⚙️ Setup Stock Updates Sheet (run once)', 'setupStockUpdatesSheet')
    .addSeparator()
    .addItem('⚡ Install Row Formulas (fix Sales Transactions)', 'installRowFormulas')
    .addItem('⚡ Backfill Stock Ledger (fix past sales)', 'backfillStockLedger')
    .addToUi();
}

function onEdit(e) {
  const name = e.range.getSheet().getName();
  if (name === "Products" || name === "Stock Summary") {
    formatStockSummary();
  }
}

/**
 * formatStockSummary — apply row colours and status cell formatting.
 * Reads the whole sheet in one call to minimise Sheets API usage.
 * Uses col F (stock number) for status colour — more reliable than
 * matching emoji strings from the formula output in col H.
 * Thresholds mirror the col H formula: <=0 = OUT, 1-3 = LOW, 4+ = OK.
 */
function formatStockSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ws = ss.getSheetByName("Stock Summary");
  if (!ws) return;

  const lastRow = ws.getLastRow();
  if (lastRow < 3) return;

  const numRows = lastRow - 2;
  // Read cols A-H for all data rows in one call (row 3 onwards)
  const values = ws.getRange(3, 1, numRows, 8).getValues();

  values.forEach((row, i) => {
    const r     = i + 3;
    const frame = row[2];         // col C - frame type
    const stock = Number(row[5]); // col F - current stock (numeric, always reliable)

    if (!frame) return;

    // Row background by frame type
    const rowBg = frame === "MM"  ? "#C6EFCE"
                : frame === "OR"  ? "#FFEB9C"
                : frame === "LUX" ? "#FCE4D6"
                : "#FFFFFF";

    ws.getRange(r, 1, 1, 5).setBackground(rowBg);    // cols A-E: frame colour
    ws.getRange(r, 6, 1, 2).setBackground("#EBF5FB"); // cols F-G: stock qty / value

    // Status cell (col H) colour - driven by the actual number in col F
    const statusCell = ws.getRange(r, 8);
    if (stock <= 0) {
      statusCell.setBackground("#FFE0E0").setFontColor("#C0392B").setFontWeight("bold"); // red - OUT
    } else if (stock <= 3) {
      statusCell.setBackground("#FFF3CD").setFontColor("#7B4F00").setFontWeight("bold"); // yellow - LOW
    } else {
      statusCell.setBackground("#D4EDDA").setFontColor("#1E6B3C").setFontWeight("bold"); // green - OK
    }

    ws.getRange(r, 1, 1, 8)
      .setFontFamily("Arial").setFontSize(10).setHorizontalAlignment("center");
    ws.getRange(r, 2).setHorizontalAlignment("left");
    ws.getRange(r, 4).setHorizontalAlignment("left");
  });
}


// ════════════════════════════════════════════════════════════════════
//  Test helpers
// ════════════════════════════════════════════════════════════════════
function testDoPost() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        date        : "2026-06-04",
        customer    : "Test Customer",
        cus_type    : "ใหม่ | New",
        channel     : "walk-in",
        use_segment : "บ้าน | Home",
        notes       : "test v2.6",
        discount_pct: 0,
        discount_thb: 0,
        items: [
          { product_id: "OR-GO", qty: 1, unit_price: 1950 },
          { product_id: "OR-GH", qty: 2, unit_price: 1950 }
        ],
        swap: null
      })
    }
  };
  const result = doPost(fakeEvent);
  Logger.log(result.getContent());
  Logger.log("✅ Check Sales Transactions col Q for customer, Stock Ledger for OUT entries");
}

/**
 * testDoPostWithSwap — verifies the v2.6 fix: confirms BOTH an OUT
 * (source) AND an IN (destination) row land in Stock Ledger.
 */
function testDoPostWithSwap() {
  const fakeEvent = {
    postData: {
      contents: JSON.stringify({
        date        : "2026-06-25",
        customer    : "Test Swap Customer",
        cus_type    : "ใหม่ | New",
        channel     : "walk-in",
        use_segment : "บ้าน | Home",
        notes       : "test swap fix v2.6",
        discount_pct: 0,
        discount_thb: 0,
        items: [
          { product_id: "MM-LB", qty: 1, unit_price: 2590 }
        ],
        swap: { out_sku: "MM-MU", out_qty: 1, in_sku: "MM-LB", in_qty: 1, note: "test swap" }
      })
    }
  };
  const result = doPost(fakeEvent);
  Logger.log(result.getContent());
  Logger.log("✅ Check Stock Ledger: should see MM-MU OUT -1 AND MM-LB IN +1 AND MM-LB OUT -1");
}
