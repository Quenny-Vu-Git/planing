var DAILY_PLAN_CSV_URL = "https://docs.google.com/spreadsheets/d/1PPXU0sCZHKJqF6qFPxjVqhhIHRChTyqz/export?format=csv&gid=1346208060";
var WEEKLY_REPORT_SPREADSHEET_ID = "1FTh9KY2dDdCOf-pNwDoge2-_OYnNYCuMmomgSTuK3rw";
var WEEKLY_REPORT_SHEET_IDS = { W1: 225565968, W2: 2052330832 };
var WEEK_RANGES = {
  W1: { start: "2027-01-04", end: "2027-01-10" },
  W2: { start: "2027-01-11", end: "2027-01-17" }
};
var WEEKLY_SYNC_HANDLER = "syncWeeklyPlanReports";
var PROGRESS_SPREADSHEET_ID = "1FYtyiDVKBRO-YXauqVSCZo_Cb-vx6LWxxha8g19_42U";
var PROGRESS_SHEET_NAME = "Progress Updates";
var PROGRESS_HEADERS = [
  "Task ID",
  "Plan Date",
  "Shift",
  "Department",
  "Process Group",
  "Item",
  "Planned Qty",
  "PIC",
  "Completed Qty",
  "Employee Notes",
  "Status",
  "Updated By",
  "Updated At"
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile("WebApp")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .setTitle("Shared Production Dashboard");
}

function setupProgressUpdates() {
  var spreadsheet = SpreadsheetApp.openById(PROGRESS_SPREADSHEET_ID);
  var sheet = spreadsheet.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet) {
    var sheets = spreadsheet.getSheets();
    if (sheets.length === 1 && sheets[0].getName() === "Sheet1" && sheets[0].getLastRow() === 0) {
      sheet = sheets[0];
      sheet.setName(PROGRESS_SHEET_NAME);
    } else {
      sheet = spreadsheet.insertSheet(PROGRESS_SHEET_NAME);
    }
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, PROGRESS_HEADERS.length).setValues([PROGRESS_HEADERS]);
    sheet.setFrozenRows(1);
  } else {
    var existingHeaders = sheet.getRange(1, 1, 1, PROGRESS_HEADERS.length).getDisplayValues()[0];
    if (PROGRESS_HEADERS.some(function (header, index) {
      return existingHeaders[index] !== header;
    })) {
      throw new Error('The "' + PROGRESS_SHEET_NAME + '" tab already exists with different headers.');
    }
  }
  return 'The "' + PROGRESS_SHEET_NAME + '" tab is ready.';
}

function getDashboardData(weekKey) {
  requireSignedInUser_();
  requireWeekKey_(weekKey);
  var planCsv = fetchDailyPlanCsv_();
  var progressSpreadsheet = SpreadsheetApp.openById(PROGRESS_SPREADSHEET_ID);

  return {
    weekKey: weekKey,
    planRows: Utilities.parseCsv(planCsv),
    progress: getProgressUpdates_(getProgressSheet_(progressSpreadsheet))
  };
}

function setupWeeklyPlanSync() {
  var result = syncWeeklyPlanReports();
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === WEEKLY_SYNC_HANDLER) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  ScriptApp.newTrigger(WEEKLY_SYNC_HANDLER).timeBased().everyMinutes(15).create();
  return result + " Automatic W1/W2 sync is scheduled every 15 minutes.";
}

function syncWeeklyPlanReports() {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sourceRows = Utilities.parseCsv(fetchDailyPlanCsv_());
    var aggregates = aggregateWeeklyPlan_(sourceRows);
    var report = SpreadsheetApp.openById(WEEKLY_REPORT_SPREADSHEET_ID);
    var updates = [];
    var warnings = aggregates.warnings.slice();

    ["W1", "W2"].forEach(function (weekKey) {
      var sheet = getWeeklyReportSheet_(report, weekKey);
      var layout = getWeeklyReportLayout_(sheet);
      aggregates.values[weekKey].forEach(function (aggregate) {
        var matchingRows = layout.productRows[normalizeProduct_(aggregate.item)] || [];
        if (matchingRows.length === 0) {
          warnings.push(weekKey + ": no exact product match for \"" + aggregate.item + "\".");
          return;
        }
        if (matchingRows.length > 1) {
          warnings.push(weekKey + ": product \"" + aggregate.item + "\" appears in multiple report rows; skipped.");
          return;
        }
        updates.push({
          sheet: sheet,
          row: matchingRows[0],
          column: layout.quantityColumns[aggregate.column],
          value: aggregate.unit ? formatQuantity_(aggregate.amount, aggregate.unit) : Number(aggregate.amount.toFixed(6))
        });
      });
    });

    updates.forEach(function (update) {
      update.sheet.getRange(update.row, update.column).setValue(update.value);
    });
    warnings.forEach(function (warning) { Logger.log("Weekly sync warning: " + warning); });
    var summary = "Updated " + updates.length + " W1/W2 planned-quantity cells.";
    if (warnings.length) summary += " " + warnings.length + " warning(s) were logged; check Apps Script executions.";
    Logger.log(summary);
    return summary;
  } finally {
    lock.releaseLock();
  }
}

function getProgressUpdates() {
  requireSignedInUser_();
  var spreadsheet = SpreadsheetApp.openById(PROGRESS_SPREADSHEET_ID);
  return getProgressUpdates_(getProgressSheet_(spreadsheet));
}

function saveProgressUpdate(payload) {
  var email = requireSignedInUser_();
  validateUpdate_(payload);
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var spreadsheet = SpreadsheetApp.openById(PROGRESS_SPREADSHEET_ID);
    var sheet = getProgressSheet_(spreadsheet);
    if (!sheet.canEdit()) {
      throw new Error("You need Editor access to this Google Sheet to submit progress.");
    }

    var rowIndex = findTaskRow_(sheet, payload.taskId);
    var row = rowIndex
      ? sheet.getRange(rowIndex, 1, 1, PROGRESS_HEADERS.length).getValues()[0]
      : newProgressRow_(payload);

    row[1] = safeCellText_(payload.date, 30);
    row[2] = safeCellText_(payload.shift, 80);
    row[3] = safeCellText_(payload.department, 150);
    row[4] = safeCellText_(payload.task, 200);
    row[5] = safeCellText_(payload.item, 300);
    row[6] = safeCellText_(payload.quantity, 100);

    if (payload.field === "pic") row[7] = safeCellText_(payload.value, 250);
    if (payload.field === "actualQuantity") {
      row[8] = safeCellText_(payload.value, 100);
      if (String(payload.value).trim()) row[10] = "completed";
    }
    if (payload.field === "employeeNotes") row[9] = safeCellText_(payload.value, 1000);
    if (payload.field === "status") row[10] = payload.value;
    row[11] = safeCellText_(email, 320);
    row[12] = new Date();

    if (rowIndex) {
      sheet.getRange(rowIndex, 1, 1, PROGRESS_HEADERS.length).setValues([row]);
    } else {
      row[0] = safeCellText_(payload.taskId, 100);
      sheet.appendRow(row);
    }
    return progressRecord_(row);
  } finally {
    lock.releaseLock();
  }
}

function requireSignedInUser_() {
  var email = Session.getActiveUser().getEmail();
  if (!email) throw new Error("Sign in with an authorized Google account to view or update progress.");
  return email;
}

function getProgressSheet_(spreadsheet) {
  var sheet = spreadsheet.getSheetByName(PROGRESS_SHEET_NAME);
  if (!sheet) {
    throw new Error('The owner must run setupProgressUpdates() to create the "' + PROGRESS_SHEET_NAME + '" tab.');
  }
  var existingHeaders = sheet.getRange(1, 1, 1, PROGRESS_HEADERS.length).getDisplayValues()[0];
  if (PROGRESS_HEADERS.some(function (header, index) {
    return existingHeaders[index] !== header;
  })) {
    throw new Error('The "' + PROGRESS_SHEET_NAME + '" tab has unexpected headers.');
  }
  return sheet;
}

function getProgressUpdates_(sheet) {
  var values = sheet.getDataRange().getValues();
  var progress = {};
  for (var index = 1; index < values.length; index += 1) {
    var record = progressRecord_(values[index]);
    if (record.taskId) progress[record.taskId] = record;
  }
  return progress;
}

function findTaskRow_(sheet, taskId) {
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var matches = sheet.getRange(2, 1, lastRow - 1, 1).createTextFinder(taskId).matchEntireCell(true).findNext();
  return matches ? matches.getRow() : 0;
}

function newProgressRow_(payload) {
  return [
    safeCellText_(payload.taskId, 100),
    safeCellText_(payload.date, 30),
    safeCellText_(payload.shift, 80),
    safeCellText_(payload.department, 150),
    safeCellText_(payload.task, 200),
    safeCellText_(payload.item, 300),
    safeCellText_(payload.quantity, 100),
    safeCellText_(payload.pic, 250),
    "",
    "",
    "pending",
    "",
    ""
  ];
}

function progressRecord_(row) {
  var updatedAt = row[12] instanceof Date
    ? Utilities.formatDate(row[12], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss")
    : String(row[12] || "");
  return {
    taskId: String(row[0] || ""),
    pic: String(row[7] || ""),
    actualQuantity: String(row[8] || ""),
    employeeNotes: String(row[9] || ""),
    status: String(row[10] || "pending"),
    updatedBy: String(row[11] || ""),
    updatedAt: updatedAt
  };
}

function validateUpdate_(payload) {
  if (!payload || typeof payload !== "object") throw new Error("The progress update is invalid.");
  if (typeof payload.taskId !== "string" || !payload.taskId.trim() || payload.taskId.length > 100) {
    throw new Error("The task identifier is invalid.");
  }
  var fields = ["pic", "actualQuantity", "employeeNotes", "status"];
  if (fields.indexOf(payload.field) < 0) throw new Error("That field cannot be updated.");
  if (typeof payload.value !== "string") throw new Error("The update value must be text.");
  if (payload.field === "status" && ["pending", "preparing", "completed"].indexOf(payload.value) < 0) {
    throw new Error("The task status is invalid.");
  }
  var maxLength = payload.field === "employeeNotes" ? 1000 : payload.field === "pic" ? 250 : 100;
  if (payload.value.length > maxLength) throw new Error("The update is too long.");
}

function safeCellText_(value, maxLength) {
  var text = value === null || value === undefined ? "" : String(value);
  if (text.length > maxLength) throw new Error("A task detail exceeds the allowed length.");
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

function fetchDailyPlanCsv_() {
  var response = UrlFetchApp.fetch(DAILY_PLAN_CSV_URL + "&_=" + new Date().getTime(), {
    muteHttpExceptions: true,
    followRedirects: true
  });
  if (response.getResponseCode() !== 200) {
    throw new Error("The daily production plan could not be loaded from its published CSV (HTTP " +
      response.getResponseCode() + ").");
  }
  return response.getContentText().replace(/^\uFEFF/, "");
}

function requireWeekKey_(weekKey) {
  if (!Object.prototype.hasOwnProperty.call(WEEK_RANGES, weekKey)) {
    throw new Error("Select W1 or W2 before loading the production plan.");
  }
}

function aggregateWeeklyPlan_(rows) {
  var values = { W1: [], W2: [] };
  var indexes = { W1: {}, W2: {} };
  var warnings = [];
  var activeDate = "";
  var department = "";
  var taskName = "";

  rows.forEach(function (row, rowIndex) {
    var dateKey = parsePlanDate_(row[1] || "");
    if (dateKey) {
      activeDate = dateKey;
      department = "";
      taskName = "";
      return;
    }
    if (String(row[0] || "").trim().toLowerCase() === "no") {
      department = "";
      taskName = "";
      return;
    }
    if (!activeDate || !/^\d+$/.test(String(row[0] || "").trim())) return;

    var rowDepartment = normalizeWords_(row[1] || "");
    var rowTask = normalizeWords_(row[2] || "");
    if (rowDepartment) department = rowDepartment;
    if (rowTask) taskName = rowTask;

    var weekKey = getWeekForDate_(activeDate);
    if (!weekKey) return;
    var column = getWeeklyQuantityColumn_(department, taskName);
    if (!column) return;

    var item = normalizeWords_(row[4] || "");
    if (!item || /^\.+$/.test(item)) return;
    var rawQuantity = String(row[5] || "").trim();
    if (!rawQuantity) return;

    var parsed = parsePlanQuantity_(rawQuantity, weekKey, item, rowIndex + 1);
    if (parsed.note) warnings.push(weekKey + " row " + (rowIndex + 1) +
      ": ignored non-quantity note \"" + parsed.note + "\" for " + item + ".");

    var key = normalizeProduct_(item) + "\u0000" + column;
    var aggregate = indexes[weekKey][key];
    if (!aggregate) {
      aggregate = { item: item, column: column, amount: 0, unit: parsed.unit };
      indexes[weekKey][key] = aggregate;
      values[weekKey].push(aggregate);
    } else if (aggregate.unit !== parsed.unit) {
      throw new Error(weekKey + " has incompatible units for " + item + " in " + column +
        " (" + (aggregate.unit || "no unit") + " and " + (parsed.unit || "no unit") + ").");
    }
    aggregate.amount += parsed.amount;
  });
  return { values: values, warnings: warnings };
}

function parsePlanDate_(value) {
  var match = String(value).trim().match(/^(\d{1,2})\s+([A-Za-z]{3,})\s+(\d{4})$/);
  if (!match) return "";
  var month = match[2].slice(0, 3).toLowerCase();
  var monthIndex = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"].indexOf(month);
  if (monthIndex < 0) return "";
  var day = Number(match[1]);
  var year = Number(match[3]);
  var date = new Date(Date.UTC(year, monthIndex, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== monthIndex || date.getUTCDate() !== day) return "";
  return year + "-" + ("0" + (monthIndex + 1)).slice(-2) + "-" + ("0" + day).slice(-2);
}

function getWeekForDate_(dateKey) {
  var weekKeys = Object.keys(WEEK_RANGES);
  for (var index = 0; index < weekKeys.length; index += 1) {
    var weekKey = weekKeys[index];
    var range = WEEK_RANGES[weekKey];
    if (dateKey >= range.start && dateKey <= range.end) return weekKey;
  }
  return "";
}

function getWeeklyQuantityColumn_(department, taskName) {
  if (taskName === "mixing") return "Plan Qty";
  if (taskName === "filling") return "Filling Qty";
  if (taskName === "printing") return "Printing&lable Qty";
  if (department === "finished good" || taskName.indexOf("packing") >= 0) return "Finished Qty";
  return "";
}

function parsePlanQuantity_(value, weekKey, item, rowNumber) {
  var lines = value.split(/\r?\n/).map(function (line) { return line.trim(); }).filter(Boolean);
  var match = lines[0].match(/^((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)\s*([A-Za-z]+)?$/);
  if (!match) {
    throw new Error(weekKey + " row " + rowNumber + " has an unsupported quantity for " + item +
      ": \"" + lines[0] + "\". No weekly values were written.");
  }
  return {
    amount: Number(match[1].replace(/,/g, "")),
    unit: String(match[2] || "").toUpperCase(),
    note: lines.slice(1).join(" / ")
  };
}

function getWeeklyReportSheet_(spreadsheet, weekKey) {
  var sheetId = WEEKLY_REPORT_SHEET_IDS[weekKey];
  var matches = spreadsheet.getSheets().filter(function (sheet) {
    return sheet.getSheetId() === sheetId;
  });
  if (matches.length !== 1) {
    throw new Error("Could not find the " + weekKey + " report tab (sheet ID " + sheetId + ").");
  }
  return matches[0];
}

function getWeeklyReportLayout_(sheet) {
  var lastColumn = sheet.getLastColumn();
  var lastRow = sheet.getLastRow();
  if (lastRow < 1 || lastColumn < 1) throw new Error(sheet.getName() + " is empty.");

  var headers = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  var headerColumns = {};
  headers.forEach(function (header, index) {
    var key = normalizeHeader_(header);
    if (key) {
      if (!headerColumns[key]) headerColumns[key] = [];
      headerColumns[key].push(index + 1);
    }
  });
  var required = {
    task: "task",
    planqty: "Plan Qty",
    fillingqty: "Filling Qty",
    printinglableqty: "Printing&lable Qty",
    finishedqty: "Finished Qty"
  };
  Object.keys(required).forEach(function (key) {
    if (!headerColumns[key]) throw new Error(sheet.getName() + " is missing the \"" + required[key] + "\" column.");
    if (headerColumns[key].length > 1) throw new Error(sheet.getName() + " has duplicate \"" + required[key] + "\" columns.");
  });

  var productRows = {};
  if (lastRow > 1) {
    sheet.getRange(2, headerColumns.task[0], lastRow - 1, 1).getDisplayValues().forEach(function (row, index) {
      var product = normalizeProduct_(row[0]);
      if (product) {
        if (!productRows[product]) productRows[product] = [];
        productRows[product].push(index + 2);
      }
    });
  }
  return {
    productRows: productRows,
    quantityColumns: {
      "Plan Qty": headerColumns.planqty[0],
      "Filling Qty": headerColumns.fillingqty[0],
      "Printing&lable Qty": headerColumns.printinglableqty[0],
      "Finished Qty": headerColumns.finishedqty[0]
    }
  };
}

function normalizeWords_(value) {
  return String(value || "").trim().replace(/\s+/g, " ").toLowerCase();
}

function normalizeProduct_(value) {
  return normalizeWords_(value);
}

function normalizeHeader_(value) {
  return String(value || "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function formatQuantity_(amount, unit) {
  var rounded = Number(amount.toFixed(6));
  var value = String(rounded);
  return unit ? value + unit : value;
}
