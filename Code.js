const SHEET_ASSET = "Asset";
const SHEET_LOGS = "Audit Logs";
const SHEET_USERS = "Users";

function doGet(e) {
  return HtmlService.createTemplateFromFile("Index")
    .evaluate()
    .setTitle("PERTSERV, INC. | IT Asset Inventory System")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function ensureUsersSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let userSheet = ss.getSheetByName(SHEET_USERS);
  if (!userSheet) {
    userSheet = ss.insertSheet(SHEET_USERS);
    userSheet.getRange(1, 1, 1, 6)
      .setValues([["Username", "Password", "Full Name", "Role", "Status", "Created At"]])
      .setFontWeight("bold")
      .setBackground("#1f3864")
      .setFontColor("#ffffff");
    userSheet.setFrozenRows(1);

    userSheet.appendRow(["admin", "pertserv2026", "IT Administrator", "IT Admin", "Active", new Date()]);
    SpreadsheetApp.flush();
  } else if (userSheet.getLastRow() < 2) {
    userSheet.appendRow(["admin", "pertserv2026", "IT Administrator", "IT Admin", "Active", new Date()]);
    SpreadsheetApp.flush();
  }
  return userSheet;
}

function apiLogin(username, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let assetSheet = ss.getSheetByName(SHEET_ASSET);
  if (!assetSheet || getLastAssetRow_(assetSheet) < 8) {
    initializePertservSystem();
  }

  const userSheet = ensureUsersSheet_();
  const lastRow = userSheet.getLastRow();
  const users = userSheet.getRange(2, 1, lastRow - 1, 5).getValues();

  const cleanUser = String(username || "").trim().toLowerCase();
  const cleanPass = String(password || "").trim();

  for (let i = 0; i < users.length; i++) {
    const dbUser = String(users[i][0]).trim().toLowerCase();
    const dbPass = String(users[i][1]).trim();
    const fullName = String(users[i][2]).trim();
    const role = String(users[i][3]).trim() || "IT Admin";
    const status = String(users[i][4]).trim() || "Active";

    if (dbUser === cleanUser && dbPass === cleanPass) {
      if (status.toLowerCase() !== "active") {
        return { success: false, message: "This account is currently disabled." };
      }
      logAction_("USER_LOGIN", "AUTH", fullName + " (@" + users[i][0] + ")", role, "PERTSERV, INC.", "User signed in to the web system.");
      return {
        success: true,
        user: {
          username: String(users[i][0]).trim(),
          fullName: fullName,
          role: role
        }
      };
    }
  }

  return { success: false, message: "Invalid username or password." };
}

function apiLogout(userObj) {
  if (userObj && userObj.username) {
    logAction_("USER_LOGOUT", "AUTH", userObj.fullName + " (@" + userObj.username + ")", userObj.role || "IT Admin", "PERTSERV, INC.", "User signed out of the web system.");
  }
  return true;
}

function apiVerifyUserPassword(username, password) {
  const userSheet = ensureUsersSheet_();
  const lastRow = userSheet.getLastRow();
  if (lastRow < 2) {
    return { success: false, message: "No registered accounts found." };
  }

  const cleanUser = String(username || "").trim().toLowerCase();
  const cleanPass = String(password || "").trim();
  const users = userSheet.getRange(2, 1, lastRow - 1, 5).getValues();

  for (let i = 0; i < users.length; i++) {
    const dbUser = String(users[i][0]).trim().toLowerCase();
    const dbPass = String(users[i][1]).trim();
    const status = String(users[i][4]).trim() || "Active";

    if (dbUser === cleanUser && dbPass === cleanPass) {
      if (status.toLowerCase() !== "active") {
        return { success: false, message: "This account is disabled." };
      }
      return { success: true };
    }
  }

  return { success: false, message: "Incorrect password. Verification failed." };
}

function apiSaveUser(form) {
  const userSheet = ensureUsersSheet_();
  const lastRow = userSheet.getLastRow();
  const cleanUsername = String(form.username || "").trim();
  const cleanPass = String(form.password || "").trim();
  const cleanName = String(form.fullName || "").trim();
  const cleanRole = String(form.role || "IT Admin").trim();
  const cleanStatus = String(form.status || "Active").trim();

  if (!cleanUsername) {
    throw new Error("Username is required.");
  }

  if (lastRow >= 2) {
    const existing = userSheet.getRange(2, 1, lastRow - 1, 1).getValues().flat();
    const idx = existing.findIndex(u => String(u).trim().toLowerCase() === cleanUsername.toLowerCase());
    if (idx !== -1) {
      const targetRow = idx + 2;
      const currentPass = userSheet.getRange(targetRow, 2).getValue();
      const finalPass = cleanPass || currentPass;
      userSheet.getRange(targetRow, 1, 1, 5).setValues([[cleanUsername, finalPass, cleanName, cleanRole, cleanStatus]]);
      logAction_("UPDATE_USER", "AUTH", cleanName, cleanRole, "PERTSERV, INC.", "Updated user account @" + cleanUsername);
      SpreadsheetApp.flush();
      return apiGetSystemData();
    }
  }

  if (!cleanPass) {
    throw new Error("Password is required for new accounts.");
  }

  userSheet.appendRow([cleanUsername, cleanPass, cleanName, cleanRole, cleanStatus, new Date()]);
  logAction_("CREATE_USER", "AUTH", cleanName, cleanRole, "PERTSERV, INC.", "Created new user account @" + cleanUsername);
  SpreadsheetApp.flush();
  return apiGetSystemData();
}

function apiDeleteUser(rowNumber) {
  const userSheet = ensureUsersSheet_();
  if (userSheet.getLastRow() <= 2) {
    throw new Error("Cannot delete the last remaining administrator account.");
  }
  const targetRow = Number(rowNumber);
  const uVals = userSheet.getRange(targetRow, 1, 1, 4).getValues()[0];
  userSheet.deleteRow(targetRow);
  logAction_("DELETE_USER", "AUTH", uVals[2], uVals[3], "PERTSERV, INC.", "Deleted user account @" + uVals[0]);
  SpreadsheetApp.flush();
  return apiGetSystemData();
}

function initializePertservSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_ASSET);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_ASSET, 0);
  } else {
    sheet.clear();
  }

  if (sheet.getMaxColumns() < 22) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), 22 - sheet.getMaxColumns());
  }

  sheet.getRange("B1:T1").merge().setValue("Asset Inventory").setFontSize(16).setFontWeight("bold");
  sheet.getRange("B3").setValue("Company:");
  sheet.getRange("C3").setValue("PERTSERV, INC.").setFontWeight("bold");
  sheet.getRange("B4").setValue("Date:");
  sheet.getRange("C4").setValue(new Date()).setNumberFormat("m/d/yyyy");
  sheet.getRange("N4:O4").merge().setValue("Total Inventory Value:").setFontWeight("bold");
  sheet.getRange("P4:Q4").merge().setFormula("=SUM(Q8:Q1000)").setFontWeight("bold").setNumberFormat("₱#,##0.00");

  sheet.getRange("B6:E6").merge().setValue("Item Description").setFontWeight("bold");
  sheet.getRange("F6:I6").merge().setValue("Location").setFontWeight("bold");
  sheet.getRange("J6:M6").merge().setValue("Purchase Information").setFontWeight("bold");
  sheet.getRange("N6:Q6").merge().setValue("Quantity and Value").setFontWeight("bold");
  sheet.getRange("R6:U6").merge().setValue("Item Details & Status").setFontWeight("bold");

  const headers = [
    "#", "Name", "Description", "ID Tag", "Category",
    "Dept/Area", "Room", "Date Issued", "Date Return",
    "Date", "Supplier", "Warranty Expiration", "Price",
    "Condition", "Unit Value", "Qty", "Value",
    "Model No.", "Serial No.", "Photo/Info Link", "Status"
  ];
  sheet.getRange(7, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#1f3864").setFontColor("#ffffff");

  const rawRecords = [
    ["Al Galario", "AMD Ryzen 5 ASUS Vivobook Laptop", "PSV-2025-001", "LAPTOP", "PERTSERV, INC.", "Manager's Office", "2025-09-19", "", "2025-09-19", "JOYO", "2026-09-19", 32000, "Brand New", 32000, 1, "", "", ""],
    ["Arnold Suarez", "Intel core i3 10gen ASUS", "PSV-2025-007", "Desktop", "HISUMPCO", "", "2025-09-27", "", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Dano Catalino", "Ryzen 5 4000 series Asus", "PSV-2025-009", "LAPTOP", "PERTSERV, INC.", "", "2025-10-27", "2026-03-06", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Ime Cadajon", "Asus Expert Book Intel core i5 (2nd hand)", "PSV-2025-012", "LAPTOP", "EAUC", "", "2025-11-18", "", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Edward Mendoza", "huawie Intel I5 13 Gen", "PSV-2025-16", "LAPTOP", "PERTSERV, INC.", "", "2025-11-28", "", "2025-11-28", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["Edward Mendoza", "DELL Intel I5 11 Gen", "PSV-2025-17", "LAPTOP", "EAUC", "", "2025-12-01", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Jimmarie Jorello", "Amd Ryzen 5 5600GT", "PSV-2025-18", "Desktop", "PERTSERV, INC.", "", "", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Rosemarie Alegria", "Amd Ryzen 5 5600GT", "PSV-2025-19", "Desktop", "PERTSERV, INC.", "", "", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Irene Saragento", "Amd Ryzen 5 5600GT", "PSV-2025-20", "Desktop", "PERTSERV, INC.", "", "2025-08-07", "", "", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["Michelle Deroy", "Amd Ryzen 5 5600GT", "PSV-2025-21", "Desktop", "PERTSERV, INC.", "", "2025-08-04", "", "", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["Cindy Aquilos", "Amd Ryzen 5 5600GT", "PSV-2025-22", "Desktop", "PERTSERV, INC.", "", "2025-07-04", "", "", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["April Grace Sabala", "Amd Ryzen 5 5600GT", "PSV-2025-23", "Desktop", "PERTSERV, INC.", "", "2025-08-12", "", "", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["Neil John Supangan", "Amd Ryzen 5 5600GT", "PSV-2025-24", "Desktop", "PERTSERV, INC.", "", "", "", "", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["Regino Ramos", "Amd Ryzen 5 5600GT", "PSV-2025-25", "Desktop", "PERTSERV, INC.", "", "2025-07-01", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Annie Rose Managay", "Amd Ryzen 5 5600GT", "PSV-2025-26", "Desktop", "PERTSERV, INC.", "", "2025-07-05", "", "", "", "", 25500, "Brand New", 25500, 1, "", "", ""],
    ["Caryl Ann Tabañag", "Intel Core i5-12400", "PSV-2025-27", "Desktop", "PERTSERV, INC.", "", "", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Maricor Caballero", "Amd Ryzen 3 Pro 4350G", "PSV-2025-28", "Desktop", "PERTSERV, INC.", "", "", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Lilian Eben", "Intel Core I5 -11500", "PSV-2025-29", "Desktop", "PERTSERV, INC.", "", "2025-08-04", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Jessa Mae Ruiz", "Intel Core I5 -11500", "PSV-2025-30", "Desktop", "PERTSERV, INC.", "", "2025-07-07", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Richmond Regala", "Ryzen", "PSV-2025-31", "LAPTOP", "PERTSERV, INC.", "", "", "", "", "", "", "", "Brand New", 0, 1, "", "", ""],
    ["Rogie Pedida", "Intel core i3 10gen Lenovo", "PSV-2026-01", "LAPTOP", "PERTSERV, INC.", "", "2025-01-02", "", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Santos Baronda", "Ryzen 5 5000 series", "PSV-2026-02", "Desktop", "PERTSERV, INC.", "", "2026-01-12", "", "2025-12-16", "wharles trade and services", "", "", "Brand New", 0, 1, "", "", ""],
    ["Roey Basco", "Asus Intel Core i3 (2nd Hand)", "PSV-2026-05", "LAPTOP", "La Carlota", "", "2026-01-20", "", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Neil Wayne Galamiton", "Ryzen 5 4000 series Asus", "PSV-2025-009", "LAPTOP", "PERTSERV, INC.", "", "2026-03-09", "", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Arnold Suarez", "Acer Intel Celeron", "PSV-2026-09", "LAPTOP", "GMC", "", "2026-03-23", "", "", "", "", "", "2nd hand", 0, 1, "", "", ""],
    ["Jade Michael Arenilla", "Intel Core i3-8100", "PSV-2026-10", "Desktop", "PERTSERV, INC.", "", "", "", "", "", "", "", "Brand New", 0, 1, "", "", ""]
  ];

  const rows = rawRecords.map((r, i) => {
    const rowNum = i + 8;
    return [
      i + 1, r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7],
      r[8], r[9], r[10], r[11], r[12], r[13], r[14],
      `=O${rowNum}*P${rowNum}`,
      r[15], r[16], r[17],
      `=IF(I${rowNum}<>"", "Returned", IF(B${rowNum}="", "In Stock", "Active"))`
    ];
  });

  sheet.getRange(8, 1, rows.length, headers.length).setValues(rows);
  sheet.getRange(8, 13, 200, 1).setNumberFormat("₱#,##0");
  sheet.getRange(8, 15, 200, 1).setNumberFormat("₱#,##0.00");
  sheet.getRange(8, 17, 200, 1).setNumberFormat("₱#,##0.00");
  sheet.setFrozenRows(7);

  let logSheet = ss.getSheetByName(SHEET_LOGS);
  if (!logSheet) {
    logSheet = ss.insertSheet(SHEET_LOGS);
  } else {
    logSheet.clear();
  }
  logSheet.getRange(1, 1, 1, 7)
    .setValues([["Timestamp", "Action", "ID Tag", "Employee / Custodian", "Category", "Dept/Area", "Details / Notes"]])
    .setFontWeight("bold").setBackground("#1f3864").setFontColor("#ffffff");
  logSheet.setFrozenRows(1);

  ensureUsersSheet_();

  logAction_("SYSTEM_INIT", "ALL", "System Admin", "System", "PERTSERV, INC.", "Database initialized with 26 PERTSERV hardware records.");
  SpreadsheetApp.flush();
  return true;
}

function getLastAssetRow_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 8) return 7;
  const vals = sheet.getRange(8, 2, lastRow - 7, 3).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (vals[i][0] !== "" || vals[i][1] !== "" || vals[i][2] !== "") {
      return i + 8;
    }
  }
  return 7;
}

function toIsoDate_(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val)) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  const str = String(val).trim();
  const parsed = new Date(str);
  if (!isNaN(parsed.getTime()) && str.length >= 6) {
    return Utilities.formatDate(parsed, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return str;
}

function getNextAssetId_(sheet, yearStr) {
  const prefix = "PSV-" + yearStr + "-";
  const lastRow = getLastAssetRow_(sheet);
  if (lastRow < 8) return prefix + "01";

  const tags = sheet.getRange(8, 4, lastRow - 7, 1).getValues().flat();
  let maxNum = 0;
  tags.forEach(t => {
    const clean = String(t).trim().toUpperCase();
    if (clean.indexOf(prefix) === 0) {
      const n = parseInt(clean.replace(prefix, ""), 10);
      if (!isNaN(n) && n > maxNum) maxNum = n;
    }
  });
  const next = maxNum + 1;
  return prefix + (next < 10 ? "0" + next : next);
}

function apiGetSystemData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_ASSET);

  if (!sheet || getLastAssetRow_(sheet) < 8) {
    initializePertservSystem();
    sheet = ss.getSheetByName(SHEET_ASSET);
  }

  const userSheet = ensureUsersSheet_();
  const lastRow = getLastAssetRow_(sheet);
  let assets = [];

  if (lastRow >= 8) {
    const rawVals = sheet.getRange(8, 1, lastRow - 7, 21).getValues();
    const dispVals = sheet.getRange(8, 1, lastRow - 7, 21).getDisplayValues();

    assets = rawVals.map((r, i) => {
      const d = dispVals[i];
      const unitVal = Number(r[14]) || 0;
      const qty = Number(r[15]) || 1;
      const price = r[12] !== "" ? Number(r[12]) : "";
      const dateReturnIso = toIsoDate_(r[8]);
      const nameStr = String(r[1]).trim();
      const computedStatus = dateReturnIso ? "Returned" : (nameStr === "" ? "In Stock" : "Active");

      return {
        rowNumber: i + 8,
        itemNo: i + 1,
        name: nameStr,
        description: String(r[2]).trim(),
        idTag: String(r[3]).trim().toUpperCase(),
        category: String(r[4]).trim() || "Desktop",
        dept: String(r[5]).trim() || "PERTSERV, INC.",
        room: String(r[6]).trim(),
        dateIssued: toIsoDate_(r[7]),
        dateIssuedDisplay: d[7],
        dateReturn: dateReturnIso,
        dateReturnDisplay: d[8],
        purchaseDate: toIsoDate_(r[9]),
        purchaseDateDisplay: d[9],
        supplier: String(r[10]).trim(),
        warrantyExp: toIsoDate_(r[11]),
        warrantyExpDisplay: d[11],
        price: price,
        condition: String(r[13]).trim() || "Brand New",
        unitValue: unitVal,
        qty: qty,
        totalValue: unitVal * qty,
        modelNo: String(r[17]).trim(),
        serialNo: String(r[18]).trim(),
        photoLink: String(r[19]).trim(),
        status: computedStatus
      };
    });
  }

  const logSheet = ss.getSheetByName(SHEET_LOGS);
  let logs = [];
  if (logSheet && logSheet.getLastRow() > 1) {
    const numLogs = Math.min(logSheet.getLastRow() - 1, 100);
    const logDisp = logSheet.getRange(2, 1, numLogs, 7).getDisplayValues();
    logs = logDisp.reverse().map(l => ({
      timestamp: l[0],
      action: l[1],
      idTag: l[2],
      custodian: l[3],
      category: l[4],
      dept: l[5],
      notes: l[6]
    }));
  }

  let users = [];
  if (userSheet && userSheet.getLastRow() > 1) {
    const uDisp = userSheet.getRange(2, 1, userSheet.getLastRow() - 1, 6).getDisplayValues();
    users = uDisp.map((u, idx) => ({
      rowNumber: idx + 2,
      username: u[0],
      fullName: u[2],
      role: u[3],
      status: u[4],
      createdAt: u[5]
    }));
  }

  return {
    assets: assets,
    logs: logs,
    users: users,
    nextId2026: getNextAssetId_(sheet, "2026"),
    nextId2025: getNextAssetId_(sheet, "2025"),
    sheetUrl: ss.getUrl()
  };
}

function apiSaveAsset(form) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ASSET);
  const isEdit = Boolean(form.rowNumber);
  const targetRow = isEdit ? Number(form.rowNumber) : (getLastAssetRow_(sheet) + 1);
  const itemNo = targetRow - 7;

  const cleanId = String(form.idTag || "").trim().toUpperCase();
  const unitVal = Number(form.unitValue) || 0;
  const priceVal = form.price !== "" && form.price !== null ? Number(form.price) : (unitVal > 0 ? unitVal : "");
  const qtyVal = Number(form.qty) || 1;

  const rowData = [
    itemNo,
    String(form.name || "").trim(),
    String(form.description || "").trim(),
    cleanId,
    String(form.category || "Desktop").trim(),
    String(form.dept || "PERTSERV, INC.").trim(),
    String(form.room || "").trim(),
    form.dateIssued || "",
    form.dateReturn || "",
    form.purchaseDate || "",
    String(form.supplier || "").trim(),
    form.warrantyExp || "",
    priceVal,
    String(form.condition || "Brand New").trim(),
    unitVal,
    qtyVal,
    `=O${targetRow}*P${targetRow}`,
    String(form.modelNo || "").trim(),
    String(form.serialNo || "").trim(),
    String(form.photoLink || "").trim(),
    `=IF(I${targetRow}<>"", "Returned", IF(B${targetRow}="", "In Stock", "Active"))`
  ];

  sheet.getRange(targetRow, 1, 1, rowData.length).setValues([rowData]);
  SpreadsheetApp.flush();

  const actionType = isEdit ? "UPDATE_ASSET" : "CREATE_ASSET";
  logAction_(
    actionType,
    cleanId,
    form.name || "In Stock",
    form.category,
    form.dept,
    `${isEdit ? "Updated" : "Added"} ${form.description} (Unit Value: ₱${unitVal.toLocaleString()})`
  );

  return apiGetSystemData();
}

function apiReturnOrTransfer(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ASSET);
  const targetRow = Number(payload.rowNumber);
  const rowValues = sheet.getRange(targetRow, 1, 1, 21).getValues()[0];

  const oldHolder = String(rowValues[1]).trim() || "In Stock";
  const desc = String(rowValues[2]).trim();
  const idTag = String(rowValues[3]).trim().toUpperCase();
  const cat = String(rowValues[4]).trim();

  sheet.getRange(targetRow, 9).setValue(payload.returnDate);

  if (payload.actionType === "RETURN_ONLY") {
    logAction_("RETURN_ASSET", idTag, oldHolder, cat, rowValues[5], `Returned on ${payload.returnDate}. ${payload.notes || ""}`);
  } else if (payload.actionType === "REISSUE") {
    const nextRow = getLastAssetRow_(sheet) + 1;
    const itemNo = nextRow - 7;
    const newRow = [
      itemNo,
      String(payload.newEmployee || "").trim(),
      desc,
      idTag,
      cat,
      payload.newDept || "PERTSERV, INC.",
      String(payload.newRoom || "").trim(),
      payload.reissueDate || payload.returnDate,
      "",
      rowValues[9],
      rowValues[10],
      rowValues[11],
      "",
      "2nd hand",
      0,
      1,
      `=O${nextRow}*P${nextRow}`,
      rowValues[17],
      rowValues[18],
      rowValues[19],
      `=IF(I${nextRow}<>"", "Returned", IF(B${nextRow}="", "In Stock", "Active"))`
    ];
    sheet.getRange(nextRow, 1, 1, newRow.length).setValues([newRow]);
    logAction_(
      "TRANSFER_REISSUE",
      idTag,
      `${oldHolder} -> ${payload.newEmployee}`,
      cat,
      payload.newDept,
      `Returned ${payload.returnDate} & Re-issued ${payload.reissueDate}. ${payload.notes || ""}`
    );
  }

  SpreadsheetApp.flush();
  return apiGetSystemData();
}

function apiDeleteAsset(rowNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ASSET);
  const targetRow = Number(rowNumber);
  const rowVals = sheet.getRange(targetRow, 1, 1, 6).getValues()[0];

  sheet.deleteRow(targetRow);

  const lastRow = getLastAssetRow_(sheet);
  for (let r = 8; r <= lastRow; r++) {
    sheet.getRange(r, 1).setValue(r - 7);
    sheet.getRange(r, 17).setFormula(`=O${r}*P${r}`);
    sheet.getRange(r, 21).setFormula(`=IF(I${r}<>"", "Returned", IF(B${r}="", "In Stock", "Active"))`);
  }

  logAction_("DELETE_ASSET", rowVals[3], rowVals[1] || "N/A", rowVals[4], rowVals[5], `Deleted asset ${rowVals[2]}`);
  SpreadsheetApp.flush();
  return apiGetSystemData();
}

function logAction_(action, idTag, custodian, category, dept, notes) {
  const logSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOGS);
  if (!logSheet) return;
  logSheet.appendRow([new Date(), action, idTag, custodian, category, dept, notes]);
}
