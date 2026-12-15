// SIA Halal Western — reports sheet web app.
// Paste into the reports spreadsheet: Extensions → Apps Script.
// Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone.
// Rows are accepted only with a valid sign-in token for the staff account.

var STAFF_EMAIL = "staff@sia-western-pos.local";
var FIREBASE_WEB_KEY = "AIzaSyBreYFFG_ifJCPah-rCXkt2WCcIb8ehlz0"; // public web key from the till page

function isStaff_(idToken) {
  if (!idToken) return false;
  var res = UrlFetchApp.fetch(
    "https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=" + FIREBASE_WEB_KEY, {
      method: "post", contentType: "application/json",
      payload: JSON.stringify({ idToken: idToken }), muteHttpExceptions: true
    });
  if (res.getResponseCode() !== 200) return false;
  var users = JSON.parse(res.getContentText()).users || [];
  return users.length === 1 && users[0].email === STAFF_EMAIL;
}

// Run once from the editor: grants permission to check logins, and must log "OK".
function authorizeLoginCheck() {
  Logger.log(isStaff_("not-a-real-token") ? "UNEXPECTED: fake login accepted" : "OK: fake login refused");
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(name, headers) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#C4572A").setFontColor("#ffffff");
    sh.setFrozenRows(1);
  }
  return sh;
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    if (!isStaff_(data.idToken)) return reply_({ status: "unauthorized", message: "Staff sign-in not accepted" });
    delete data.idToken;

    if (data.type === "daily") {
      sheet_("Daily Sales", ["Date", "Total Revenue", "NETS/PayNow", "Cash", "Orders", "Dine In", "Take Away",
                             "Float", "Payouts", "Cash in Box", "Top 1", "Top 2", "Top 3", "Top 4", "Top 5"])
        .appendRow([data.date, data.totalRevenue, data.nets, data.cash, data.orders, data.dineIn, data.takeAway,
                    data.float, data.payoutTotal, data.cashInBox,
                    data.top1 || "", data.top2 || "", data.top3 || "", data.top4 || "", data.top5 || ""]);
    } else if (data.type === "payout") {
      sheet_("Supplier Payouts", ["Date", "Supplier", "Item", "Amount", "Notes"])
        .appendRow([data.date, data.supplier, data.item, data.amount, data.notes || ""]);
    } else {
      return reply_({ status: "error", message: "Unknown row type" });
    }
    return reply_({ status: "ok" });
  } catch (err) {
    return reply_({ status: "error", message: String(err) });
  }
}
