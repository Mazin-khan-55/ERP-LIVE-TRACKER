/**
 * ERP LIVE MASTER SYNC
 * FINAL AUTO-UPDATING VERSION
 * ---------------------------------
 * ✅ Live Sync
 * ✅ Updates Existing Rows
 * ✅ Rejected Status = Cost 0
 * ✅ Outstanding Never Negative
 * ✅ Fixed Dates
 * ✅ Fixed Cost
 * ✅ Dashboard Ready
 * ✅ Manual Data Auto Updated
 */

const CONFIG = {
  BASE: "https://marcom-erp.vedantu.com",
  COOKIE: "connect.sid=s%3ABS1Sqp1oHanW-OTioZnNEKELp5WTdLY9.54xQU%2F7hyPuEsLRxPVXOulPYj2jFkaFDcc17w3UJN8g; session_id=766bcb9c-ef95-4db0-9f2a-a390ae36b17d",
  LIMIT: 100
};

function ERP_LIVE_SYNC() {

  const lock = LockService.getScriptLock();

  try {

    lock.waitLock(10000);

  } catch (e) {

    Logger.log("Another sync already running");

    return;

  }

  try {

    const sheet = getOrCreateSheet("ERP_RAW");

    const headers = [
      "Request ID",
      "PO Number",
      "PO Date",
      "Title",
      "Vendor",
      "Centre",
      "Cost",
      "Payment Terms",
      "Requester",
      "Status",
      "Created Date",
      "Outstanding",
      "Last Sync"
    ];

    /**
     * CREATE HEADERS
     */

    if (sheet.getLastRow() === 0) {

      sheet.appendRow(headers);

      styleHeader(sheet);

    }

    /**
     * EXISTING DATA MAP
     */

    const existingData = sheet.getDataRange().getValues();

    const existingMap = {};

    for (let i = 1; i < existingData.length; i++) {

      existingMap[String(existingData[i][0]).trim()] = i + 1;

    }

    /**
     * FETCH REQUESTS
     */

    Logger.log("Fetching Requests...");

    const requests = fetchAPI(
      `${CONFIG.BASE}/api/requests?page=1&limit=${CONFIG.LIMIT}`,
      CONFIG.COOKIE
    );

    /**
     * FETCH PO DATA
     */

    Logger.log("Fetching PO Data...");

    const pos = fetchAPI(
      `${CONFIG.BASE}/api/po?page=1&limit=500`,
      CONFIG.COOKIE
    );

    /**
     * FETCH PAYMENTS
     */

    Logger.log("Fetching Payments...");

    const payments = fetchAPI(
      `${CONFIG.BASE}/api/payment-breakups-summary?page=1&limit=500`,
      CONFIG.COOKIE
    );

    /**
     * CREATE MAPS
     */

    const poMap = {};

    pos.forEach(p => {

      if (p.requestId) {

        poMap[p.requestId] = p;

      }

    });

    const payMap = {};

    payments.forEach(p => {

      if (p.requestId) {

        payMap[p.requestId] = p;

      }

    });

    /**
     * PROCESS ROWS
     */

    const newRows = [];

    requests.forEach(req => {

      try {

        const id = req.id;

        const rowId = "#" + id;

        const po = poMap[id] || {};

        const pay = payMap[id] || {};

        /**
         * PAID AMOUNT
         */

        let paid = 0;

        if (
          pay.breakups &&
          Array.isArray(pay.breakups)
        ) {

          pay.breakups.forEach(b => {

            if (b.paidDate) {

              paid += Number(b.amount || 0);

            }

          });

        }

        /**
         * COST CALCULATION
         */

        let cost = 0;

        if (po.amount) {

          cost = Number(po.amount);

        } else if (req.amount) {

          cost = Number(req.amount);

        } else if (
          req.quotation_files &&
          Array.isArray(req.quotation_files)
        ) {

          cost = req.quotation_files.reduce((sum, q) => {

            return sum + Number(q.amount || 0);

          }, 0);

        }

        /**
         * REJECTED STATUS = COST 0
         */

        if (
          req.status &&
          String(req.status)
            .trim()
            .toUpperCase() === "REJECTED"
        ) {

          cost = 0;

        }

        /**
         * OUTSTANDING
         */

        const outstanding = Math.max(
          0,
          cost - paid
        );

        /**
         * ROW DATA
         */

        const row = [

          rowId,

          po.poNumber || "-",

          formatDate(po.createdAt),

          req.title || "-",

          po.vendorName || "-",

          req.specific_details?.centre_name || "-",

          cost,

          po.paymentTerms || "-",

          req.requester?.name || "-",

          req.status || "-",

          formatDate(req.created_at),

          outstanding,

          formatDateTime(new Date())

        ];

        /**
         * UPDATE EXISTING ROW
         */

        if (existingMap[rowId]) {

          const rowNumber = existingMap[rowId];

          sheet
            .getRange(
              rowNumber,
              1,
              1,
              row.length
            )
            .setValues([row]);

        } else {

          /**
           * NEW ROW
           */

          newRows.push(row);

        }

      } catch (err) {

        Logger.log(
          "ROW ERROR: " + err
        );

      }

    });

   /**
 * INSERT NEW ROWS AT TOP
 */

if (newRows.length > 0) {

  // Insert rows below header
  sheet.insertRowsAfter(1, newRows.length);

  // Add new data at top
  sheet
    .getRange(
      2,
      1,
      newRows.length,
      newRows[0].length
    )
    .setValues(newRows);

}

    /**
     * AUTO FORMAT
     */

    autoFormat(sheet);

    Logger.log(
      "ERP LIVE SYNC COMPLETED"
    );

  } catch (err) {

    Logger.log(
      "MAIN ERROR: " + err
    );

  } finally {

    lock.releaseLock();

  }

}

/**
 * FETCH API
 */

function fetchAPI(url, cookie) {

  const res = UrlFetchApp.fetch(url, {

    method: "get",

    headers: {

      "Cookie": cookie,

      "Accept": "*/*",

      "Accept-Encoding":
        "gzip, deflate, br",

      "Accept-Language":
        "en-US,en;q=0.9",

      "Referer":
        "https://marcom-erp.vedantu.com/payments",

      "User-Agent":
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36"

    },

    muteHttpExceptions: true

  });

  const code =
    res.getResponseCode();

  Logger.log(
    "HTTP CODE: " + code
  );

  if (code === 401) {

    throw new Error(
      "COOKIE EXPIRED"
    );

  }

  if (
    code !== 200 &&
    code !== 304
  ) {

    Logger.log(
      res.getContentText()
    );

    throw new Error(
      "API FAILED"
    );

  }

  const text =
    res.getContentText();

  if (!text) return [];

  const json =
    JSON.parse(text);

  return json.data || json;

}

/**
 * FORMAT DATE
 */

function formatDate(dateValue) {

  if (!dateValue)
    return "-";

  try {

    dateValue = String(dateValue)
      .replace(" IST", "")
      .replace(" UTC", "");

    const d = new Date(
      dateValue
    );

    if (
      isNaN(d.getTime())
    )
      return "-";

    const day = String(
      d.getDate()
    ).padStart(2, "0");

    const months = [
      "JAN","FEB","MAR",
      "APR","MAY","JUN",
      "JUL","AUG","SEP",
      "OCT","NOV","DEC"
    ];

    const month =
      months[d.getMonth()];

    const year =
      d.getFullYear();

    return `${day}-${month}-${year}`;

  } catch (e) {

    Logger.log(
      "DATE ERROR: " + e
    );

    return "-";

  }

}

/**
 * FORMAT DATE TIME
 */

function formatDateTime(
  dateValue
) {

  try {

    return Utilities.formatDate(
      new Date(dateValue),
      "Asia/Kolkata",
      "dd-MMM-yyyy hh:mm a"
    );

  } catch (e) {

    return "-";

  }

}

/**
 * GET OR CREATE SHEET
 */

function getOrCreateSheet(
  name
) {

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  return (
    ss.getSheetByName(name) ||
    ss.insertSheet(name)
  );

}

/**
 * HEADER STYLE
 */

function styleHeader(sheet) {

  sheet
    .getRange(
      1,
      1,
      1,
      sheet.getLastColumn()
    )
    .setFontWeight("bold")
    .setBackground("#111827")
    .setFontColor("white")
    .setHorizontalAlignment(
      "center"
    );

}

/**
 * AUTO FORMAT
 */

function autoFormat(sheet) {

  sheet.autoResizeColumns(
    1,
    sheet.getLastColumn()
  );

  if (
    sheet.getLastRow() > 1
  ) {

    /**
     * COST FORMAT
     */

    sheet
      .getRange(
        2,
        7,
        sheet.getLastRow(),
        1
      )
      .setNumberFormat(
        "₹#,##0"
      );

    /**
     * OUTSTANDING FORMAT
     */

    sheet
      .getRange(
        2,
        12,
        sheet.getLastRow(),
        1
      )
      .setNumberFormat(
        "₹#,##0"
      );

  }

}

/**
 * MANUAL REFRESH
 */

function MANUAL_REFRESH() {

  ERP_LIVE_SYNC();

}

/**
 * RESET DATA
 */

function RESET_ERP_DATA() {

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getSheetByName(
      "ERP_RAW"
    );

  if (sheet) {

    sheet.clear();

  }

  Logger.log(
    "ERP DATA RESET DONE"
  );

}

/**
 * TEST CONNECTION
 */

function TEST_ERP_CONNECTION() {

  const url =
    "https://marcom-erp.vedantu.com/api/requests?page=1&limit=1";

  const res =
    UrlFetchApp.fetch(url, {

      headers: {

        "Cookie":
          CONFIG.COOKIE,

        "Referer":
          "https://marcom-erp.vedantu.com/payments",

        "User-Agent":
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/147.0.0.0 Safari/537.36"

      },

      muteHttpExceptions: true

    });

  Logger.log(
    "STATUS: " +
    res.getResponseCode()
  );

  Logger.log(
    res.getContentText()
  );

}

function REFRESH_DASHBOARD() {

  ERP_LIVE_SYNC();

  SpreadsheetApp.flush();

}