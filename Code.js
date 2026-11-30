// ===== SETTINGS =====
const COMPANY = "FastWiFi";
const ADMIN_EMAIL = "admin@example.invalid";
const APPLICATIONS_TAB = "Applications";
const VERIFICATIONS_TAB = "Verifications";
const TECHNICIANS_TAB = "Technicians";
const DASHBOARD_TAB = "Dashboard";
const VERIFY_FORM_URL = "https://example.invalid/verification";
const TRACKING_ENTRY = "entry.DEMO_TRACKING_ID";
const DISPATCH_DAYS_AHEAD = 0;   // 0 = today only, 1 = today and tomorrow
const WA_API_VERSION = "v21.0";  // check Meta's docs for the current version
const TEST_ROW = 2;              // row used by testApprovalEmail

// Script properties (Project Settings), all optional except WhatsApp ones:
//   WA_TOKEN, WA_PHONE_ID, WA_TEMPLATE, WA_LANG  (WhatsApp)
//   WEB_APP_URL  (only if the Complete buttons do not appear)

// ===== ONE TRIGGER FOR BOTH FORMS =====
function onFormSubmit(e) {
  if (!e || !e.range) {
    console.log("Do not run this manually. Submit a form to trigger it.");
    return;
  }
  try {
    const tab = e.range.getSheet().getName();
    console.log("Submission on tab: [" + tab + "]");
    if (tab === APPLICATIONS_TAB) handleApplication_(e);
    else if (tab === VERIFICATIONS_TAB) handleVerification_(e);
    else console.error("Unknown tab name: [" + tab + "]");
  } catch (err) {
    console.error("FAILED: " + err + "\n" + err.stack);
    throw err;
  }
}

// ===== FORM 1: verification email with button =====
function handleApplication_(e) {
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const values = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
  const c = extractCustomer_(headers, values);
  console.log("Name [" + c.name + "] Email [" + c.email + "]");

  const idCol = getCol_(sheet, "Application ID");
  const statusCol = getCol_(sheet, "Status");

  if (c.surveyReady.toLowerCase().startsWith("no")) {
    sheet.getRange(row, statusCol).setValue("Inquiry Only");
    console.log("Inquiry only, no email sent");
    return;
  }

  const year = new Date().getFullYear();
  const appId = "INS-" + year + "-" + String(row - 1).padStart(4, "0");
  sheet.getRange(row, idCol).setValue(appId);
  sheet.getRange(row, statusCol).setValue("Pending Verification");
  applyRowDropdowns_(sheet, row, 1);

  if (!c.email) {
    console.error("No email found in this row, nothing sent");
    return;
  }

  let link = VERIFY_FORM_URL;
  if (TRACKING_ENTRY.indexOf("entry.") === 0) {
    link += "?usp=pp_url&" + TRACKING_ENTRY + "=" + encodeURIComponent(appId);
  } else {
    console.warn("TRACKING_ENTRY not set, link will not prefill the ID");
  }
  const safeLink = esc_(link);

  const htmlBody = [
    "<div style='font-family:Arial,sans-serif;max-width:520px;",
    "margin:auto;color:#222;line-height:1.5'>",
    "<h2 style='color:#031e82;margin-bottom:8px'>",
    COMPANY + " Application</h2>",
    "<p>Dear " + esc_(c.name) + ",</p>",
    "<p>Thank you for applying for " + COMPANY,
    ". Your tracking ID is <b>" + appId + "</b>.</p>",
    "<p>Please verify your request by clicking the button below:</p>",
    "<p style='text-align:center;margin:28px 0'>",
    "<a href='" + safeLink + "' style='background:#031e82;",
    "color:#ffffff;padding:14px 28px;text-decoration:none;",
    "border-radius:6px;font-weight:bold;display:inline-block'>",
    "Verify My Application</a></p>",
    "<p style='font-size:12px;color:#666'>",
    "If the button does not work, copy and paste this link ",
    "into your browser:<br>" + safeLink + "</p>",
    "<p>Best regards,<br>" + COMPANY + " Support Team</p>",
    "</div>"
  ].join("");

  const plainBody =
    "Dear " + c.name + ",\n\n" +
    "Thank you for applying for " + COMPANY +
    ". Your tracking ID is " + appId + ".\n\n" +
    "Please verify your request using this link:\n" + link + "\n\n" +
    "Best regards,\n" + COMPANY + " Support Team";

  MailApp.sendEmail({
    to: c.email,
    subject: "Action Required: Verify Your " + COMPANY +
      " Application - " + appId,
    body: plainBody,
    htmlBody: htmlBody,
    name: COMPANY
  });
  console.log("Verification email sent to " + c.email + " for " + appId);
}

// ===== FORM 2: success email to applicant AND admin =====
function handleVerification_(e) {
  let appId = "";
  (e.values || []).forEach(function (v) {
    const m = String(v).toUpperCase().match(/INS-\d{4}-\d{4}/);
    if (m) appId = m[0];
  });
  if (!appId) {
    console.error("No tracking ID found in the verification submission");
    return;
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActive()
      .getSheetByName(APPLICATIONS_TAB);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idIdx = headers.indexOf("Application ID");
    const statusIdx = headers.indexOf("Status");
    if (idIdx === -1 || statusIdx === -1) {
      console.error("Application ID / Status columns missing. Run setup.");
      return;
    }

    for (let r = 1; r < data.length; r++) {
      const rowId = String(data[r][idIdx]).trim().toUpperCase();
      if (rowId !== appId) continue;
      if (data[r][statusIdx] === "Verified") {
        console.log(appId + " already verified, skipping");
        return;
      }

      const row = data[r];
      sheet.getRange(r + 1, statusIdx + 1).setValue("Verified");
      const c = extractCustomer_(headers, row);

      const skip = [
        "timestamp", "application id", "status", "approval",
        "installation status", "installation date", "technician",
        "dispatch status", "dispatch time", "approval email sent"
      ];
      let details = "";
      headers.forEach(function (h, i) {
        const key = String(h).trim();
        let val = row[i];
        if (!key || val === "" || val === null) return;
        if (skip.indexOf(key.toLowerCase()) !== -1) return;
        if (val instanceof Date) {
          val = Utilities.formatDate(
            val, Session.getScriptTimeZone(), "dd MMM yyyy");
        }
        details += key + ": " + val + "\n";
      });

      if (c.email) {
        MailApp.sendEmail({
          to: c.email,
          subject: "Application Submitted Successfully - " + appId,
          body:
            "Dear " + c.name + ",\n\n" +
            "Your application has been verified and submitted " +
            "successfully.\n" +
            "Tracking ID: " + appId + "\n\n" +
            "Your details:\n" + details + "\n" +
            "Our team will contact you to confirm availability " +
            "and installation arrangements.\n\n" +
            "Best regards,\n" + COMPANY + " Support Team",
          name: COMPANY
        });
      }
      MailApp.sendEmail({
        to: ADMIN_EMAIL,
        subject: "VERIFIED APPLICATION - " + appId + " - " + c.name,
        body: "A customer has verified their application.\n\n" +
          "Tracking ID: " + appId + "\n" + details,
        name: COMPANY
      });
      console.log("Success emails sent for " + appId);
      return;
    }
    console.error("No application found with tracking ID " + appId);
  } finally {
    lock.releaseLock();
  }
}

// ===== HELPERS =====
function getCol_(sheet, header) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const i = headers.indexOf(header);
  if (i === -1) {
    sheet.getRange(1, lastCol + 1).setValue(header);
    return lastCol + 1;
  }
  return i + 1;
}

function extractCustomer_(headers, values) {
  let email = "", name = "Customer", surveyReady = "";
  for (let i = 0; i < headers.length; i++) {
    const h = String(headers[i]).toLowerCase();
    const val = String(values[i] || "").trim();
    if (h.indexOf("email") !== -1 && val.indexOf("@") !== -1) {
      email = val;
    } else if (h.indexOf("name") !== -1 && val) {
      name = val;
    } else if (h.indexOf("survey") !== -1 ||
               h.indexOf("24 hours") !== -1) {
      surveyReady = val;
    }
  }
  return { email: email, name: name, surveyReady: surveyReady };
}

function esc_(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function safeValidate_(range, rule) {
  try {
    range.setDataValidation(rule);
  } catch (err) {
    console.warn("Skipped dropdown: " + err.message);
  }
}

// Column number to letter (1 = A, 27 = AA)
function colLetter_(n) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

// Finds a column by header, trying each pattern in order (1-based, 0 = none)
function findHeaderCol_(headers, patterns) {
  for (let p = 0; p < patterns.length; p++) {
    for (let i = 0; i < headers.length; i++) {
      if (patterns[p].test(String(headers[i]).toLowerCase().trim())) {
        return i + 1;
      }
    }
  }
  return 0;
}

// ===== RUN THIS ONCE: creates triggers and a test email =====
function setup() {
  const ss = SpreadsheetApp.getActive();
  const apps = ss.getSheetByName(APPLICATIONS_TAB);
  const ver = ss.getSheetByName(VERIFICATIONS_TAB);
  if (!apps) throw new Error("Tab not found: " + APPLICATIONS_TAB);
  if (!ver) throw new Error("Tab not found: " + VERIFICATIONS_TAB);

  getCol_(apps, "Application ID");
  getCol_(apps, "Status");

  ScriptApp.getProjectTriggers().forEach(function (t) {
    ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("onFormSubmit")
    .forSpreadsheet(ss).onFormSubmit().create();
  ScriptApp.newTrigger("onApprovalEdit")
    .forSpreadsheet(ss).onEdit().create();

  MailApp.sendEmail(ADMIN_EMAIL, COMPANY + " setup test", "Setup complete.");
  console.log("Setup done.");
}

// ===== DASHBOARD BUILDER =====
function R_(header) {
  return "INDEX(" + APPLICATIONS_TAB + "!A:ZZ,0,MATCH(\"" + header +
    "\"," + APPLICATIONS_TAB + "!1:1,0))";
}

function ruleText_(sheet, col, text, bg) {
  const rows = Math.max(sheet.getMaxRows() - 1, 1);
  return SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(text)
    .setBackground(bg)
    .setRanges([sheet.getRange(2, col, rows, 1)])
    .build();
}

// Colors for every status column that exists in the Applications tab
function applyStatusColors_(apps) {
  const lastCol = apps.getLastColumn();
  const headers = apps.getRange(1, 1, 1, lastCol).getValues()[0];
  const rules = [];
  const add = function (header, text, bg) {
    const i = headers.indexOf(header);
    if (i !== -1) rules.push(ruleText_(apps, i + 1, text, bg));
  };
  add("Status", "Verified", "#b7e1cd");
  add("Status", "Pending Verification", "#fff2cc");
  add("Status", "Inquiry Only", "#d9d9d9");
  add("Approval", "Approved", "#b7e1cd");
  add("Approval", "Rejected", "#f4c7c3");
  add("Installation Status", "Scheduled", "#c9daf8");
  add("Installation Status", "Completed", "#b7e1cd");
  add("Installation Status", "Postponed", "#f9cb9c");
  add("Dispatch Status", "Sent", "#b7e1cd");
  add("Dispatch Status", "Link prepared", "#fff2cc");
  add("Dispatch Status", "Failed", "#f4c7c3");
  apps.setConditionalFormatRules(rules);
}

// Adds admin columns, dropdowns (data rows only) and colors
function prepareApplicationsTab_(apps) {
  getCol_(apps, "Status");
  const approvalCol = getCol_(apps, "Approval");
  getCol_(apps, "Installation Status");
  const dateCol = getCol_(apps, "Installation Date");
  refreshDropdowns();

  try {
    const total = Math.max(apps.getMaxRows() - 1, 1);
    apps.getRange(2, dateCol, total, 1).setNumberFormat("dd mmm yyyy");
    apps.getRange(1, approvalCol, 1, 3).setFontWeight("bold");
    apps.setFrozenRows(1);
    applyStatusColors_(apps);
  } catch (err) {
    console.warn("Skipped formatting: " + err.message);
  }
}

// Upcoming installations table, columns found by header name
function buildUpcomingTable_(sh) {
  const apps = SpreadsheetApp.getActive().getSheetByName(APPLICATIONS_TAB);
  const headers = apps.getRange(1, 1, 1, apps.getLastColumn()).getValues()[0];
  const c = {
    id: findHeaderCol_(headers, [/^application id$/]),
    name: findHeaderCol_(headers, [/^full name$/, /name/]),
    town: findHeaderCol_(headers, [/^town$/, /town|city|area/]),
    date: findHeaderCol_(headers, [/^installation date$/]),
    status: findHeaderCol_(headers, [/^installation status$/]),
    tech: findHeaderCol_(headers, [/^technician$/])
  };
  const rng = function (n) {
    const L = colLetter_(n);
    return "'" + APPLICATIONS_TAB + "'!$" + L + "$2:$" + L;
  };

  sh.getRange("A6").setValue("Upcoming installations")
    .setFontSize(14).setFontWeight("bold").setFontColor("#031e82");
  sh.getRange("A7:F7").setValues([[
    "Application ID", "Customer", "Town",
    "Installation Date", "Days Remaining", "Technician"]])
    .setBackground("#031e82").setFontColor("#ffffff").setFontWeight("bold");

  const missing = ["id", "name", "town", "date", "status"]
    .filter(function (k) { return !c[k]; });
  if (missing.length) {
    sh.getRange("A8").setValue("Column not found in Applications tab: " +
      missing.join(", "));
  } else {
    sh.getRange("A8").setFormula(
      "=IFERROR(ARRAY_CONSTRAIN(SORT(FILTER({" +
      rng(c.id) + "," + rng(c.name) + "," + rng(c.town) + "," +
      rng(c.date) + "}," + rng(c.status) + "=\"Scheduled\"," +
      rng(c.date) + "<>\"\"),4,TRUE),15,4)," +
      "\"No scheduled installations\")");
  }
  sh.getRange("D8:D22").setNumberFormat("dd mmm yyyy")
    .setHorizontalAlignment("center");

  const days = [], techs = [];
  for (let r = 8; r <= 22; r++) {
    days.push(["=IF(ISNUMBER(D" + r + "),D" + r + "-TODAY(),\"\")"]);
    techs.push([c.tech && c.id
      ? "=IF(A" + r + "=\"\",\"\",IFERROR(INDEX(" + rng(c.tech) +
        ",MATCH(A" + r + "," + rng(c.id) + ",0)),\"\"))"
      : ""]);
  }
  sh.getRange("E8:E22").setValues(days).setNumberFormat("0")
    .setHorizontalAlignment("center");
  sh.getRange("F8:F22").setValues(techs);
  sh.getRange("A7:F22")
    .setBorder(true, true, true, true, true, true, "#d9d9d9",
      SpreadsheetApp.BorderStyle.SOLID);
}

function buildDashboard() {
  const ss = SpreadsheetApp.getActive();
  const apps = ss.getSheetByName(APPLICATIONS_TAB);
  if (!apps) throw new Error("Tab not found: " + APPLICATIONS_TAB);
  prepareApplicationsTab_(apps);

  let sh = ss.getSheetByName(DASHBOARD_TAB);
  if (sh) {
    sh.getCharts().forEach(function (ch) { sh.removeChart(ch); });
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
    sh.clear();
    sh.clearConditionalFormatRules();
  } else {
    sh = ss.insertSheet(DASHBOARD_TAB);
  }
  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 7, 150);
  sh.setColumnWidth(10, 170);

  // Title
  sh.getRange("A1:G1").merge().setValue(COMPANY + " ISP Dashboard")
    .setBackground("#031e82").setFontColor("#ffffff").setFontSize(22)
    .setFontWeight("bold").setHorizontalAlignment("center")
    .setVerticalAlignment("middle");
  sh.setRowHeight(1, 50);
  sh.getRange("A2").setValue("Live summary of applications and installations")
    .setFontColor("#666666").setFontStyle("italic");

  // KPI cards
  const kpis = [
    ["Total applications",
      "=COUNTA(" + R_("Application ID") + ")-1"],
    ["New (last 24 hours)",
      "=COUNTIFS(" + R_("Timestamp") + ",\">=\"&(NOW()-1)," +
      R_("Application ID") + ",\"<>\")"],
    ["Awaiting approval",
      "=COUNTIFS(" + R_("Status") + ",\"Verified\"," +
      R_("Approval") + ",\"<>Approved\"," +
      R_("Approval") + ",\"<>Rejected\")"],
    ["Scheduled installations",
      "=COUNTIF(" + R_("Installation Status") + ",\"Scheduled\")"],
    ["Today's installations",
      "=COUNTIFS(" + R_("Installation Status") + ",\"Scheduled\"," +
      R_("Installation Date") + ",TODAY())"],
    ["Completed installations",
      "=COUNTIF(" + R_("Installation Status") + ",\"Completed\")"],
    ["Postponed installations",
      "=COUNTIF(" + R_("Installation Status") + ",\"Postponed\")"]
  ];
  sh.getRange(3, 1, 1, 7)
    .setValues([kpis.map(function (k) { return k[0]; })])
    .setFontSize(11).setFontColor("#555555")
    .setHorizontalAlignment("center").setVerticalAlignment("middle")
    .setWrap(true);
  sh.getRange(4, 1, 1, 7)
    .setValues([kpis.map(function (k) { return k[1]; })])
    .setFontSize(30).setFontWeight("bold").setFontColor("#031e82")
    .setHorizontalAlignment("center").setVerticalAlignment("middle");
  sh.getRange("A3:G4").setBackground("#e8f0fe")
    .setBorder(true, true, true, true, true, true, "#ffffff",
      SpreadsheetApp.BorderStyle.SOLID_THICK);
  sh.setRowHeight(3, 36);
  sh.setRowHeight(4, 60);

  // Upcoming installations table
  buildUpcomingTable_(sh);

  // Days Remaining colors
  const dRange = sh.getRange("E8:E22");
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0)
      .setBackground("#f4c7c3").setFontColor("#a61c00")
      .setRanges([dRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberBetween(0, 2)
      .setBackground("#fce8b2").setFontColor("#7f6000")
      .setRanges([dRange]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(2)
      .setBackground("#b7e1cd").setFontColor("#137333")
      .setRanges([dRange]).build()
  ]);

  // Chart data
  const IS = R_("Installation Status");
  sh.getRange("J2").setValue("Chart data (do not delete)")
    .setFontColor("#888888").setFontStyle("italic");
  sh.getRange("J3:K7").setValues([
    ["Installation status", "Count"],
    ["Scheduled", "=COUNTIF(" + IS + ",\"Scheduled\")"],
    ["Completed", "=COUNTIF(" + IS + ",\"Completed\")"],
    ["Postponed", "=COUNTIF(" + IS + ",\"Postponed\")"],
    ["Not scheduled yet",
      "=COUNTIFS(" + R_("Status") + ",\"Verified\"," + IS + ",\"\")"]
  ]);
  sh.getRange("J3:K3").setFontWeight("bold");

  const PK = R_("*package*");
  const pk = [
    ["4 Mbps", "4 Mbps*"], ["7 Mbps", "7 Mbps*"],
    ["10 Mbps", "10 Mbps*"], ["15 Mbps", "15 Mbps*"],
    ["20 Mbps", "20 Mbps*"], ["25 Mbps", "25 Mbps*"],
    ["30 Mbps", "30 Mbps*"], ["Above 30 Mbps", "Above 30*"],
    ["Hotspot", "Hotspot*"]
  ];
  sh.getRange("J10:K10").setValues([["Package", "Applications"]])
    .setFontWeight("bold");
  sh.getRange(11, 10, pk.length, 2).setValues(
    pk.map(function (p) {
      return [p[0], "=COUNTIF(" + PK + ",\"" + p[1] + "\")"];
    }));

  // Charts
  sh.insertChart(sh.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(sh.getRange("J3:K7"))
    .setNumHeaders(1)
    .setPosition(25, 1, 0, 0)
    .setOption("title", "Installation status")
    .setOption("width", 440)
    .setOption("height", 300)
    .setOption("legend.position", "right")
    .build());

  sh.insertChart(sh.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sh.getRange("J10:K19"))
    .setNumHeaders(1)
    .setPosition(25, 4, 0, 0)
    .setOption("title", "Applications by package")
    .setOption("width", 600)
    .setOption("height", 300)
    .setOption("legend.position", "none")
    .build());

  addDispatchPanel_(sh);
  ss.setActiveSheet(sh);
  console.log("Dashboard built.");
}

// Today's installations panel on the Dashboard
function addDispatchPanel_(sh) {
  const apps = SpreadsheetApp.getActive().getSheetByName(APPLICATIONS_TAB);
  const headers = apps.getRange(1, 1, 1, apps.getLastColumn()).getValues()[0];
  let phone = findHeaderCol_(headers, [/primary.*phone|phone.*primary/]);
  if (!phone) phone = findHeaderCol_(headers, [/phone|mobile/]);
  const c = {
    id: findHeaderCol_(headers, [/^application id$/]),
    name: findHeaderCol_(headers, [/^full name$/, /name/]),
    phone: phone,
    town: findHeaderCol_(headers, [/^town$/, /town|city|area/]),
    pkg: findHeaderCol_(headers, [/package/]),
    tech: findHeaderCol_(headers, [/^technician$/]),
    disp: findHeaderCol_(headers, [/^dispatch status$/]),
    status: findHeaderCol_(headers, [/^installation status$/]),
    date: findHeaderCol_(headers, [/^installation date$/]),
    approval: findHeaderCol_(headers, [/^approval$/])
  };
  const rng = function (n) {
    const L = colLetter_(n);
    return "'" + APPLICATIONS_TAB + "'!$" + L + "$2:$" + L;
  };

  sh.getRange("A42").setValue("Today's installations")
    .setFontSize(14).setFontWeight("bold").setFontColor("#031e82");
  sh.getRange("E42").setValue("Ready to send:")
    .setHorizontalAlignment("right").setFontColor("#555555");

  const need = ["id", "status", "date", "approval", "tech", "disp"]
    .filter(function (k) { return !c[k]; });
  if (need.length) {
    sh.getRange("F42").setValue(0);
  } else {
    sh.getRange("F42").setFormula(
      "=IFERROR(COUNTIFS(" + rng(c.approval) + ",\"Approved\"," +
      rng(c.status) + ",\"Scheduled\"," +
      rng(c.date) + ",TODAY()," +
      rng(c.tech) + ",\"<>\"," +
      rng(c.disp) + ",\"<>Sent\"," +
      rng(c.disp) + ",\"<>Link prepared\"),0)");
  }
  sh.getRange("F42").setFontWeight("bold").setFontSize(14)
    .setFontColor("#031e82");

  sh.getRange("A43:G43").setValues([[
    "Application ID", "Customer", "Phone", "Town",
    "Package", "Technician", "Dispatch Status"]])
    .setBackground("#031e82").setFontColor("#ffffff").setFontWeight("bold");

  const cols = ["id", "name", "phone", "town", "pkg", "tech", "disp"];
  const missing = cols.concat(["status", "date"])
    .filter(function (k) { return !c[k]; });
  if (missing.length) {
    sh.getRange("A44").setValue("Column not found in Applications tab: " +
      missing.join(", "));
  } else {
    sh.getRange("A44").setFormula(
      "=IFERROR(FILTER({" +
      cols.map(function (k) { return rng(c[k]); }).join(",") + "}," +
      rng(c.status) + "=\"Scheduled\"," +
      rng(c.date) + "=TODAY()),\"No installations today\")");
  }
  sh.getRange("A43:G58")
    .setBorder(true, true, true, true, true, true, "#d9d9d9",
      SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange("A59").setValue(
    "Assign a technician in the Applications tab, " +
    "then use the FastWiFi menu > Send technicians.")
    .setFontColor("#888888").setFontStyle("italic");
}

// ===== DROPDOWNS (data rows only) =====
function applyRowDropdowns_(sheet, firstRow, numRows) {
  if (numRows < 1) return;
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const tech = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB);
  const rules = [
    ["Approval", SpreadsheetApp.newDataValidation()
      .requireValueInList(["Approved", "Rejected"], true)
      .setAllowInvalid(false).build()],
    ["Installation Status", SpreadsheetApp.newDataValidation()
      .requireValueInList(["Scheduled", "Completed", "Postponed"], true)
      .setAllowInvalid(false).build()],
    ["Installation Date", SpreadsheetApp.newDataValidation()
      .requireDate().setAllowInvalid(false).build()]
  ];
  if (tech) {
    rules.push(["Technician", SpreadsheetApp.newDataValidation()
      .requireValueInRange(tech.getRange("D2:D100"), true)
      .setAllowInvalid(false).build()]);
  }
  rules.forEach(function (r) {
    const i = headers.indexOf(r[0]);
    if (i === -1) return;
    safeValidate_(sheet.getRange(firstRow, i + 1, numRows, 1), r[1]);
  });
}

// Removes dropdowns from empty rows, keeps them on rows with data
function refreshDropdowns() {
  const sheet = SpreadsheetApp.getActive()
    .getSheetByName(APPLICATIONS_TAB);
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const total = Math.max(sheet.getMaxRows() - 1, 1);
  const names = ["Approval", "Installation Status",
                 "Installation Date", "Technician"];
  names.forEach(function (name) {
    const i = headers.indexOf(name);
    if (i === -1) return;
    try {
      sheet.getRange(2, i + 1, total, 1).clearDataValidations();
    } catch (err) {
      console.warn("Could not clear " + name + ": " + err.message);
    }
  });
  applyRowDropdowns_(sheet, 2, sheet.getLastRow() - 1);
}

// Live list of active technicians
function ensureTechnicianList_() {
  const tech = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB);
  if (!tech) return;
  tech.getRange("D1").setValue("Active List (auto)")
    .setFontWeight("bold").setFontColor("#888888");
  tech.getRange("D2").setFormula(
    '=IFERROR(FILTER(A2:A100,A2:A100<>"","C2:C100<>"No"),"")');
}

// Yes/No dropdown for one row of the Technicians tab
function setActiveDropdown_(tech, row) {
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Yes", "No"], true)
    .setAllowInvalid(false).build();
  const cell = tech.getRange(row, 3);
  safeValidate_(cell, rule);
  if (String(cell.getValue()).trim() === "") cell.setValue("Yes");
}

// Active dropdowns only on rows that have a technician name
function refreshTechnicianDropdown() {
  const tech = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB);
  if (!tech) throw new Error("Technicians tab not found.");
  const total = Math.max(tech.getMaxRows() - 1, 1);
  try {
    tech.getRange(2, 3, total, 1).clearDataValidations();
  } catch (err) {
    console.warn("Could not clear old dropdowns: " + err.message);
  }
  const names = tech.getRange(2, 1, total, 1).getValues();
  for (let i = 0; i < names.length; i++) {
    if (String(names[i][0]).trim() !== "") {
      setActiveDropdown_(tech, i + 2);
    }
  }
}

function handleTechnicianEdit_(e) {
  const sheet = e.range.getSheet();
  if (e.range.getColumn() > 1) return;
  const first = Math.max(e.range.getRow(), 2);
  for (let r = first; r <= e.range.getLastRow(); r++) {
    const name = String(sheet.getRange(r, 1).getValue()).trim();
    if (name !== "") setActiveDropdown_(sheet, r);
  }
}

// ===== AUTO-SCHEDULE: Approved + date = Scheduled =====
function autoSchedule_(sheet, firstRow, lastRow) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const apr = headers.indexOf("Approval");
  const ins = headers.indexOf("Installation Status");
  const dt = headers.indexOf("Installation Date");
  if (apr === -1 || ins === -1 || dt === -1) return;

  for (let r = Math.max(firstRow, 2); r <= lastRow; r++) {
    const vals = sheet.getRange(r, 1, 1, lastCol).getValues()[0];
    const approved = String(vals[apr]).trim() === "Approved";
    const hasDate = vals[dt] instanceof Date;
    const blank = String(vals[ins]).trim() === "";
    if (approved && hasDate && blank) {
      sheet.getRange(r, ins + 1).setValue("Scheduled");
    }
  }
}

// ===== TIMESTAMP & TECHNICIAN LOGGING FOR COMPLETED TASKS =====
function handleCompletionEdit_(sheet, range) {
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const instCol = headers.indexOf("Installation Status") + 1;
  const timeCol = headers.indexOf("Completion Time") + 1;
  const techCol = headers.indexOf("Technician") + 1;
  const byCol = headers.indexOf("Complete By") + 1;

  if (instCol === 0 || timeCol === 0) return;

  // Check if edited range touches Installation Status
  if (instCol >= range.getColumn() && instCol <= range.getLastColumn()) {
    const startRow = Math.max(range.getRow(), 2);
    const endRow = range.getLastRow();
    const tz = Session.getScriptTimeZone();
    const stamp = Utilities.formatDate(new Date(), tz, "dd MMM yyyy HH:mm");

    for (let r = startRow; r <= endRow; r++) {
      const statusVal = String(sheet.getRange(r, instCol).getValue()).trim();
      const timeCell = sheet.getRange(r, timeCol);
      if (statusVal === "Completed") {
        if (!timeCell.getValue()) {
          timeCell.setValue(stamp);
        }
        if (byCol !== 0 && techCol !== 0) {
          const byCell = sheet.getRange(r, byCol);
          const techVal = sheet.getRange(r, techCol).getValue();
          if (techVal && !byCell.getValue()) {
            byCell.setValue(techVal);
          }
        }
      }
    }
  }
}

// Backfills Completion Time and Complete By for any existing Completed rows
function fixCompletedTimestamps() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(APPLICATIONS_TAB);
  if (!sheet) return;
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const instCol = headers.indexOf("Installation Status") + 1;
  const timeCol = headers.indexOf("Completion Time") + 1;
  const techCol = headers.indexOf("Technician") + 1;
  const byCol = headers.indexOf("Complete By") + 1;

  if (instCol === 0 || timeCol === 0) return;
  const totalRows = sheet.getLastRow();
  const tz = Session.getScriptTimeZone();
  const stamp = Utilities.formatDate(new Date(), tz, "dd MMM yyyy HH:mm");

  for (let r = 2; r <= totalRows; r++) {
    const statusVal = String(sheet.getRange(r, instCol).getValue()).trim();
    if (statusVal === "Completed") {
      const timeCell = sheet.getRange(r, timeCol);
      if (!timeCell.getValue()) {
        timeCell.setValue(stamp);
      }
      if (byCol !== 0 && techCol !== 0) {
        const byCell = sheet.getRange(r, byCol);
        const techVal = sheet.getRange(r, techCol).getValue();
        if (techVal && !byCell.getValue()) {
          byCell.setValue(techVal);
        }
      }
    }
  }
  SpreadsheetApp.getActive().toast("Completed rows updated!", "FastWiFi");
}

function fixScheduledStatus() {
  const sheet = SpreadsheetApp.getActive()
    .getSheetByName(APPLICATIONS_TAB);
  autoSchedule_(sheet, 2, sheet.getLastRow());
  console.log("Existing rows updated.");
}

// ===== EMAIL THE CUSTOMER WHEN ADMIN APPROVES =====
function sendApprovalForRow_(sheet, r, force) {
  const sentCol = getCol_(sheet, "Approval Email Sent");
  const lastCol = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const rowVals = sheet.getRange(r, 1, 1, lastCol).getValues()[0];

  const approvalIdx = headers.indexOf("Approval");
  if (approvalIdx === -1) {
    console.error("No column named exactly Approval. Headers: " +
      headers.join(" | "));
    return;
  }

  const approval = String(rowVals[approvalIdx]).trim();
  console.log("Row " + r + " Approval value: [" + approval + "]");
  if (approval !== "Approved") {
    console.log("Skipped: value is not exactly Approved");
    return;
  }

  const alreadySent = String(rowVals[sentCol - 1] || "").trim();
  if (!force && alreadySent !== "") {
    console.log("Skipped: already sent [" + alreadySent + "]");
    return;
  }

  const c = extractCustomer_(headers, rowVals);
  console.log("Customer [" + c.name + "] email [" + c.email + "]");

  if (!c.email) {
    sheet.getRange(r, sentCol).setValue("No email address");
    console.error("Row " + r + " has no readable email address");
    return;
  }

  const appIdIdx = headers.indexOf("Application ID");
  let pkgIdx = -1;
  headers.forEach(function (h, i) {
    if (String(h).toLowerCase().indexOf("package") !== -1) pkgIdx = i;
  });
  const appId = appIdIdx === -1 ? "" : String(rowVals[appIdIdx]);
  const pkg = pkgIdx === -1 ? "" : String(rowVals[pkgIdx]);

  const html = [
    "<div style='font-family:Arial,sans-serif;max-width:520px;",
    "margin:auto;color:#222;line-height:1.5'>",
    "<h2 style='color:#031e82;margin-bottom:8px'>",
    "Application Approved</h2>",
    "<p>Dear " + esc_(c.name) + ",</p>",
    "<p>Good news! Your " + COMPANY + " internet installation ",
    "application has been <b>approved</b>.</p>",
    appId ? "<p>Tracking ID: <b>" + esc_(appId) + "</b></p>" : "",
    pkg ? "<p>Package: <b>" + esc_(pkg) + "</b></p>" : "",
    "<p>Our team will contact you shortly to confirm your ",
    "installation date and arrangements.</p>",
    "<p>Best regards,<br>" + COMPANY + " Support Team</p>",
    "</div>"
  ].join("");

  const plain =
    "Dear " + c.name + ",\n\n" +
    "Good news! Your " + COMPANY +
    " internet installation application has been approved.\n" +
    (appId ? "Tracking ID: " + appId + "\n" : "") +
    (pkg ? "Package: " + pkg + "\n" : "") +
    "\nOur team will contact you shortly to confirm your " +
    "installation date and arrangements.\n\n" +
    "Best regards,\n" + COMPANY + " Support Team";

  MailApp.sendEmail({
    to: c.email,
    subject: "Your " + COMPANY + " Application Is Approved" +
      (appId ? " - " + appId : ""),
    body: plain,
    htmlBody: html,
    name: COMPANY
  });

  sheet.getRange(r, sentCol).setValue(
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(),
      "dd MMM yyyy HH:mm"));
  console.log("Approval email sent to " + c.email);
}

// Edit trigger: approval emails, auto-schedule, completion stamping
function onApprovalEdit(e) {
  if (!e || !e.range) {
    console.log("Do not run this manually. It runs automatically when the sheet is edited.");
    return;
  }
  const sheet = e.range.getSheet();
  if (sheet.getName() === TECHNICIANS_TAB) {
    handleTechnicianEdit_(e);
    return;
  }
  if (sheet.getName() !== APPLICATIONS_TAB) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    autoSchedule_(sheet, e.range.getRow(), e.range.getLastRow());
    handleCompletionEdit_(sheet, e.range);

    const lastCol = sheet.getLastColumn();
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    const approvalCol = headers.indexOf("Approval") + 1;
    if (approvalCol === 0) {
      console.error("No column named exactly Approval");
      return;
    }
    if (approvalCol < e.range.getColumn()) return;
    if (approvalCol > e.range.getLastColumn()) return;
    const first = Math.max(e.range.getRow(), 2);
    for (let r = first; r <= e.range.getLastRow(); r++) {
      sendApprovalForRow_(sheet, r, false);
    }
  } catch (err) {
    console.error("FAILED: " + err + "\n" + err.stack);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

function testApprovalEmail() {
  const sheet = SpreadsheetApp.getActive()
    .getSheetByName(APPLICATIONS_TAB);
  sendApprovalForRow_(sheet, TEST_ROW, true);
}

// ===== TECHNICIAN DISPATCH =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu("FastWiFi")
    .addItem("Send technicians", "sendTechnicians")
    .addItem("Send technicians (Email)", "sendTechniciansEmail")
    .addItem("Email technicians their task-list link", "sendPortalLinks")
    .addItem("Refresh dashboard", "buildDashboard")
    .addItem("Refresh dropdowns", "refreshDropdowns")
    .addItem("Refresh technician dropdown", "refreshTechnicianDropdown")
    .addItem("Backfill completed timestamps", "fixCompletedTimestamps")
    .addToUi();
}

function setupTechnicians() {
  const ss = SpreadsheetApp.getActive();
  const apps = ss.getSheetByName(APPLICATIONS_TAB);
  if (!apps) throw new Error("Tab not found: " + APPLICATIONS_TAB);

  let tech = ss.getSheetByName(TECHNICIANS_TAB);
  if (!tech) {
    tech = ss.insertSheet(TECHNICIANS_TAB);
    tech.getRange("A1:C1")
      .setValues([["Technician Name", "WhatsApp Number", "Active"]])
      .setFontWeight("bold").setBackground("#031e82")
      .setFontColor("#ffffff");
    tech.getRange("A2:C2")
      .setValues([["Example Technician", "0000000000", "Yes"]]);
    tech.getRange("B2:B100").setNumberFormat("@");
    tech.setColumnWidths(1, 3, 170);
  }
  refreshTechnicianDropdown();
  ensureTechnicianList_();

  getCol_(apps, "Approval");
  getCol_(apps, "Installation Status");
  getCol_(apps, "Installation Date");
  getCol_(apps, "Technician");
  getCol_(apps, "Dispatch Status");
  getCol_(apps, "Dispatch Time");
  getCol_(apps, "Complete By");
  getCol_(apps, "Completion Time");
  refreshDropdowns();

  try {
    const lastCol = apps.getLastColumn();
    const hdr = apps.getRange(1, 1, 1, lastCol).getValues()[0];
    const di = hdr.indexOf("Installation Date");
    const total = Math.max(apps.getMaxRows() - 1, 1);
    if (di !== -1) {
      apps.getRange(2, di + 1, total, 1).setNumberFormat("dd mmm yyyy");
    }
    applyStatusColors_(apps);
  } catch (err) {
    console.warn("Skipped formatting: " + err.message);
  }
  console.log("Technician setup done. Add technicians on their tab.");
}

function normalizePhone_(raw) {
  let d = String(raw || "").replace(/\D/g, "");
  if (d.length === 10 && d.charAt(0) === "0") {
    d = "254" + d.substring(1);
  } else if (d.length === 9 &&
             (d.charAt(0) === "7" || d.charAt(0) === "1")) {
    d = "254" + d;
  }
  return d.length >= 11 ? d : "";
}

function getTechnicianMap_() {
  const tech = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB);
  const map = {};
  if (!tech) return map;
  const data = tech.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0]).trim();
    const active = String(data[i][2] || "Yes").trim().toLowerCase();
    if (!name || active === "no") continue;
    map[name.toLowerCase()] = normalizePhone_(data[i][1]);
  }
  return map;
}

function collectJobs_(sheet) {
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const find = function (re) {
    for (let i = 0; i < h.length; i++) {
      if (re.test(String(h[i]).toLowerCase())) return i;
    }
    return -1;
  };
  let phoneIdx = find(/primary.*phone|phone.*primary/);
  if (phoneIdx === -1) phoneIdx = find(/phone|mobile/);
  const nameIdx = h.indexOf("Full name") !== -1
    ? h.indexOf("Full name") : find(/name/);
  const col = {
    id: h.indexOf("Application ID"), name: nameIdx,
    approval: h.indexOf("Approval"),
    inst: h.indexOf("Installation Status"),
    date: h.indexOf("Installation Date"),
    tech: h.indexOf("Technician"),
    disp: h.indexOf("Dispatch Status"),
    town: h.indexOf("Town"), loc: find(/location|landmark|estate/),
    phone: phoneIdx, pkg: find(/package/)
  };
  const required = {
    id: "Application ID", approval: "Approval",
    inst: "Installation Status", date: "Installation Date",
    tech: "Technician", disp: "Dispatch Status"
  };
  for (const k in required) {
    if (col[k] === -1) {
      throw new Error("Missing column " + required[k] +
        ". Run setupTechnicians first.");
    }
  }

  const tz = Session.getScriptTimeZone();
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const last = new Date(today);
  last.setDate(last.getDate() + DISPATCH_DAYS_AHEAD);

  const skip = [
    "timestamp", "application id", "status", "approval",
    "installation status", "installation date", "technician",
    "dispatch status", "dispatch time", "approval email sent"
  ];

  const get = function (v, i) { return i === -1 ? "" : v[i]; };
  const jobs = [];
  for (let r = 1; r < data.length; r++) {
    const v = data[r];
    if (String(v[col.approval]).trim() !== "Approved") continue;
    if (String(v[col.inst]).trim() !== "Scheduled") continue;
    const techName = String(v[col.tech]).trim();
    if (!techName) continue;
    const d = v[col.date];
    if (!(d instanceof Date)) continue;
    const dd = new Date(d);
    dd.setHours(0, 0, 0, 0);
    if (dd < today || dd > last) continue;
    const ds = String(v[col.disp]).trim();
    if (ds === "Sent" || ds === "Link prepared") continue;

    const details = [];
    h.forEach(function (name, i) {
      const key = String(name).trim();
      let val = v[i];
      if (!key || val === "" || val === null) return;
      const low = key.toLowerCase();
      if (skip.indexOf(low) !== -1) return;
      if (/prefer/.test(low) && /date|time|day/.test(low)) return;
      if (val instanceof Date) {
        val = Utilities.formatDate(val, tz, "dd MMM yyyy");
      }
      details.push([key, String(val)]);
    });

    jobs.push({
      row: r + 1,
      id: String(v[col.id]),
      name: String(get(v, col.name)),
      phone: String(get(v, col.phone)),
      town: String(get(v, col.town)),
      loc: String(get(v, col.loc)),
      pkg: String(get(v, col.pkg)),
      tech: techName,
      date: Utilities.formatDate(d, tz, "dd MMM yyyy"),
      details: details
    });
  }
  return jobs;
}

function buildTechMessage_(techName, list, oneLine) {
  const parts = list.map(function (j, i) {
    const lines = [
      (i + 1) + ". " + j.id + " - " + j.name,
      "Phone: " + j.phone,
      "Town: " + j.town + (j.loc ? " (" + j.loc + ")" : ""),
      "Package: " + j.pkg,
      "Date: " + j.date
    ];
    return oneLine ? lines.join(", ") : lines.join("\n");
  });
  if (oneLine) return parts.join(" | ");
  return COMPANY + " installations for " + techName + ":\n\n" +
    parts.join("\n\n");
}

// ===== SEND JOBS TO TECHNICIANS ON WHATSAPP =====
function sendTechnicians() {
  const ui = SpreadsheetApp.getUi();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActive()
      .getSheetByName(APPLICATIONS_TAB);
    const jobs = collectJobs_(sheet);
    if (!jobs.length) {
      ui.alert("No jobs ready to send.");
      return;
    }

    const props = PropertiesService.getScriptProperties();
    const token = props.getProperty("WA_TOKEN");
    const phoneId = props.getProperty("WA_PHONE_ID");
    const template = props.getProperty("WA_TEMPLATE");
    const lang = props.getProperty("WA_LANG") || "en";
    const useApi = !!(token && phoneId);

    const dispCol = getCol_(sheet, "Dispatch Status");
    const timeCol = getCol_(sheet, "Dispatch Time");
    const techMap = getTechnicianMap_();
    const stamp = function () {
      return Utilities.formatDate(new Date(), Session.getScriptTimeZone(),
        "dd MMM yyyy HH:mm");
    };

    const groups = {};
    jobs.forEach(function (j) {
      const key = j.tech.toLowerCase();
      (groups[key] = groups[key] || []).push(j);
    });

    const links = [];
    let sent = 0, failed = 0;

    Object.keys(groups).forEach(function (key) {
      const list = groups[key];
      const techName = list[0].tech;
      const phone = techMap[key];

      const setStatus = function (status) {
        list.forEach(function (j) {
          sheet.getRange(j.row, dispCol).setValue(status);
          sheet.getRange(j.row, timeCol).setValue(stamp());
        });
      };

      if (!phone) {
        console.error("No valid phone for technician: " + techName);
        setStatus("Failed");
        failed++;
        return;
      }

      const text = buildTechMessage_(techName, list, false);

      if (!useApi) {
        links.push({
          tech: techName,
          url: "https://wa.me/" + phone + "?text=" + encodeURIComponent(text)
        });
        setStatus("Link prepared");
        return;
      }

      const res = template
        ? sendWhatsAppTemplate_(phoneId, token, phone, template, lang,
            [techName, buildTechMessage_(techName, list, true)])
        : sendWhatsAppText_(phoneId, token, phone, text);

      if (res.ok) {
        setStatus("Sent");
        sent++;
      } else {
        console.error("WhatsApp failed for " + techName + ": " +
          res.code + " " + res.text);
        setStatus("Failed");
        failed++;
      }
    });

    if (useApi) {
      ui.alert("WhatsApp dispatch finished.\nSent: " + sent +
        "\nFailed: " + failed +
        (failed ? "\n\nCheck View > Executions for details." : ""));
    } else {
      showLinksDialog_(links);
    }
  } catch (err) {
    console.error("FAILED: " + err + "\n" + err.stack);
    ui.alert("Dispatch error: " + err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

// ===== EMAIL DISPATCH TO TECHNICIANS =====
function ensureTechnicianEmailColumn_() {
  const tech = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB);
  if (!tech) throw new Error("Technicians tab not found. Run setupTechnicians.");
  const lastCol = Math.max(tech.getLastColumn(), 1);
  const h = tech.getRange(1, 1, 1, lastCol).getValues()[0]
    .map(function (x) { return String(x).trim().toLowerCase(); });
  if (h.indexOf("email") === -1) {
    const col = Math.max(lastCol + 1, 5);
    tech.getRange(1, col).setValue("Email")
      .setFontWeight("bold").setBackground("#031e82")
      .setFontColor("#ffffff");
    tech.setColumnWidth(col, 220);
    return false;
  }
  return true;
}

function getTechnicianEmailMap_() {
  const tech = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB);
  const map = {};
  if (!tech) return map;
  const data = tech.getDataRange().getValues();
  const h = data[0].map(function (x) { return String(x).trim().toLowerCase(); });
  const ei = h.indexOf("email");
  if (ei === -1) return map;
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0]).trim();
    const active = String(data[i][2] || "Yes").trim().toLowerCase();
    const email = String(data[i][ei] || "").trim();
    if (!name || active === "no") continue;
    if (email.indexOf("@") !== -1) map[name.toLowerCase()] = email;
  }
  return map;
}

function sendTechniciansEmail() {
  const ui = SpreadsheetApp.getUi();
  if (!ensureTechnicianEmailColumn_()) {
    ui.alert("An Email column was added on the Technicians tab.\n" +
      "Enter each technician's email address there, then run this again.");
    return;
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActive()
      .getSheetByName(APPLICATIONS_TAB);
    const jobs = collectJobs_(sheet);
    if (!jobs.length) {
      ui.alert("No jobs ready to send.");
      return;
    }

    const dispCol = getCol_(sheet, "Dispatch Status");
    const timeCol = getCol_(sheet, "Dispatch Time");
    const emailMap = getTechnicianEmailMap_();
    const stamp = Utilities.formatDate(new Date(),
      Session.getScriptTimeZone(), "dd MMM yyyy HH:mm") + " (email)";

    const groups = {};
    jobs.forEach(function (j) {
      const key = j.tech.toLowerCase();
      (groups[key] = groups[key] || []).push(j);
    });

    let sent = 0, failed = 0;
    Object.keys(groups).forEach(function (key) {
      const list = groups[key];
      const techName = list[0].tech;
      const email = emailMap[key];

      const setStatus = function (status) {
        list.forEach(function (j) {
          sheet.getRange(j.row, dispCol).setValue(status);
          sheet.getRange(j.row, timeCol).setValue(stamp);
        });
      };

      if (!email) {
        console.error("No email for technician: " + techName);
        setStatus("Failed");
        failed++;
        return;
      }

      try {
        MailApp.sendEmail({
          to: email,
          subject: COMPANY + " tasks - " + list[0].date + " (" +
            list.length + (list.length === 1 ? " job" : " jobs") + ")",
          body: buildTechEmailText_(techName, list),
          htmlBody: buildTechEmailHtml_(techName, list),
          name: COMPANY
        });
        setStatus("Sent");
        sent++;
      } catch (err) {
        console.error("Email failed for " + techName + ": " + err);
        setStatus("Failed");
        failed++;
      }
    });

    ui.alert("Email dispatch finished.\nSent: " + sent +
      "\nFailed: " + failed +
      (failed ? "\n\nFailed usually means no email on the Technicians tab." : "") +
      (getWebAppUrl_() ? "" :
        "\n\nNote: no web app link found, so the Complete buttons were left out. Deploy the web app first."));
  } catch (err) {
    console.error("FAILED: " + err + "\n" + err.stack);
    ui.alert("Dispatch error: " + err.message);
    throw err;
  } finally {
    lock.releaseLock();
  }
}

// ===== TECHNICIAN EMAIL CONTENT =====
function buildTechEmailHtml_(techName, list) {
  const multi = list.length > 1;
  let html = "<div style='font-family:Arial,sans-serif;max-width:640px;" +
    "margin:auto;color:#222;line-height:1.45'>" +
    "<h2 style='color:#031e82;margin-bottom:4px'>" + COMPANY +
    " tasks for " + esc_(techName) + "</h2>" +
    "<p style='margin-top:0;color:#555'>" + list[0].date + " - " +
    list.length + (multi ? " jobs" : " job") + "</p>";

  const portal = portalUrl_(techName);
  if (portal) {
    html += "<p style='text-align:center;margin:12px 0 20px'><a href='" +
      esc_(portal) + "' style='background:#031e82;color:#fff;" +
      "padding:12px 26px;text-decoration:none;border-radius:6px;" +
      "font-weight:bold;display:inline-block'>Open my task list</a></p>";
  }

  if (multi) {
    html += "<table cellpadding='6' cellspacing='0' width='100%' " +
      "style='border-collapse:collapse;font-size:13px;margin-bottom:16px'>" +
      "<tr style='background:#031e82;color:#fff;text-align:left'>" +
      "<th>#</th><th>ID</th><th>Customer</th><th>Town</th></tr>";
    list.forEach(function (j, i) {
      html += "<tr style='border-bottom:1px solid #ddd'><td>" + (i + 1) +
        "</td><td>" + esc_(j.id) + "</td><td>" + esc_(j.name) +
        "</td><td>" + esc_(j.town) + "</td></tr>";
    });
    html += "</table>";
  }

  list.forEach(function (j, i) {
    html += "<div style='border:1px solid #c9d3f0;border-radius:8px;" +
      "margin:16px 0;overflow:hidden'>" +
      "<div style='background:#031e82;color:#fff;padding:10px 14px;" +
      "font-weight:bold'>" +
      (multi ? "Task " + (i + 1) + " of " + list.length + " - " : "") +
      esc_(j.id) + " - " + esc_(j.name) + "</div>" +
      "<table cellpadding='6' cellspacing='0' width='100%' " +
      "style='border-collapse:collapse;font-size:13px'>";
    j.details.forEach(function (d, k) {
      html += "<tr style='background:" + (k % 2 ? "#f6f8fe" : "#fff") +
        "'><td style='width:38%;color:#555;vertical-align:top'>" +
        esc_(d[0]) + "</td><td><b>" + esc_(d[1]) + "</b></td></tr>";
    });
    html += "</table>";
    const url = completeUrl_(j.id);
    if (url) {
      html += "<div style='text-align:center;padding:14px'>" +
        "<a href='" + esc_(url) + "' style='background:#137333;" +
        "color:#fff;padding:12px 26px;text-decoration:none;" +
        "border-radius:6px;font-weight:bold;display:inline-block'>" +
        "Mark " + esc_(j.id) + " as Completed</a></div>";
    }
    html += "</div>";
  });
  return html + "</div>";
}

function buildTechEmailText_(techName, list) {
  let t = COMPANY + " tasks for " + techName + " (" + list[0].date +
    ")\n" + list.length + (list.length > 1 ? " jobs" : " job") + "\n";
  if (portalUrl_(techName)) {
    t += "\nMy task list: " + portalUrl_(techName) + "\n";
  }
  list.forEach(function (j, i) {
    t += "\n--- Task " + (i + 1) + " of " + list.length + ": " + j.id +
      " ---\n";
    j.details.forEach(function (d) { t += d[0] + ": " + d[1] + "\n"; });
    const url = completeUrl_(j.id);
    if (url) t += "Mark completed: " + url + "\n";
  });
  return t;
}

// ===== COMPLETE BUTTON (web app) =====
function getWebAppUrl_() {
  const p = PropertiesService.getScriptProperties().getProperty("WEB_APP_URL");
  if (p) return p;
  try {
    const u = ScriptApp.getService().getUrl();
    return u && /\/exec$/.test(u) ? u : "";
  } catch (e) {
    return "";
  }
}

function signId_(id) {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty("LINK_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("LINK_SECRET", secret);
  }
  const sig = Utilities.computeHmacSha256Signature(id, secret);
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, "")
    .substring(0, 24);
}

function completeUrl_(id) {
  const base = getWebAppUrl_();
  if (!base) return "";
  return base + "?id=" + encodeURIComponent(id) + "&t=" + signId_(id);
}

function page_(title, msg, linkUrl, linkText) {
  const html = "<div style='font-family:Arial,sans-serif;max-width:420px;" +
    "margin:40px auto;padding:0 16px;text-align:center'>" +
    "<h2 style='color:#031e82'>" + esc_(title) + "</h2>" +
    "<p style='font-size:16px'>" + esc_(msg) + "</p>" +
    (linkUrl ? "<p><a href='" + esc_(linkUrl) + "' style='background:" +
      "#137333;color:#fff;padding:14px 28px;text-decoration:none;" +
      "border-radius:6px;font-weight:bold;display:inline-block'>" +
      esc_(linkText) + "</a></p>" : "") + "</div>";
  return HtmlService.createHtmlOutput(html)
    .addMetaTag("viewport", "width=device-width, initial-scale=1")
    .setTitle(COMPANY);
}

// Opened when the technician taps a link in the email
function doGet(e) {
  // Technician task-list portal
  if (e && e.parameter && e.parameter.tech) {
    return portalPage_(String(e.parameter.tech).trim(),
      String(e.parameter.t || ""));
  }

  const p = (e && e.parameter) || {};
  const id = String(p.id || "").trim();
  if (!id || p.t !== signId_(id)) {
    return page_("Invalid link", "This link is not valid.");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActive()
      .getSheetByName(APPLICATIONS_TAB);
    const data = sheet.getDataRange().getValues();
    const h = data[0];
    const idIdx = h.indexOf("Application ID");
    const instIdx = h.indexOf("Installation Status");
    if (idIdx === -1 || instIdx === -1) {
      return page_("Error", "Sheet columns are missing.");
    }
    const nameIdx = h.indexOf("Full name") !== -1
      ? h.indexOf("Full name")
      : h.findIndex(function (x) {
          return /name/.test(String(x).toLowerCase());
        });

    for (let r = 1; r < data.length; r++) {
      if (String(data[r][idIdx]).trim().toUpperCase() !==
          id.toUpperCase()) continue;
      const name = nameIdx === -1 ? "" : String(data[r][nameIdx]);

      if (String(data[r][instIdx]).trim() === "Completed") {
        return page_("Already completed", id + " is already marked as completed.");
      }
      if (p.confirm !== "1") {
        return page_("Confirm completion",
          "Mark " + id + (name ? " (" + name + ")" : "") +
          " as completed?",
          completeUrl_(id) + "&confirm=1", "Yes, mark completed");
      }

      // Mark completed
      sheet.getRange(r + 1, instIdx + 1).setValue("Completed");

      // Auto-stamp Completion Time and Complete By
      const tz = Session.getScriptTimeZone();
      const compTimeCol = getCol_(sheet, "Completion Time");
      const compTimeCell = sheet.getRange(r + 1, compTimeCol);
      if (!compTimeCell.getValue()) {
        compTimeCell.setValue(Utilities.formatDate(new Date(), tz, "dd MMM yyyy HH:mm"));
      }
      const techCol = getCol_(sheet, "Technician");
      const completeByCol = getCol_(sheet, "Complete By");
      const techVal = sheet.getRange(r + 1, techCol).getValue();
      if (techVal && !sheet.getRange(r + 1, completeByCol).getValue()) {
        sheet.getRange(r + 1, completeByCol).setValue(techVal);
      }

      try {
        MailApp.sendEmail({
          to: ADMIN_EMAIL,
          subject: "INSTALLATION COMPLETED - " + id +
            (name ? " - " + name : ""),
          body: "A technician marked this installation as completed.\n" +
            "Tracking ID: " + id + "\n" +
            (name ? "Customer: " + name + "\n" : "") +
            "Time: " + Utilities.formatDate(new Date(), tz, "dd MMM yyyy HH:mm"),
          name: COMPANY
        });
      } catch (err) {
        console.warn("Admin notice failed: " + err);
      }
      return page_("Done", id + " has been marked as completed. Thank you!");
    }
    return page_("Not found", "No application found for " + id + ".");
  } finally {
    lock.releaseLock();
  }
}

// ===== TECHNICIAN PORTAL (task list, offline queue) =====
function portalUrl_(techName) {
  const base = getWebAppUrl_();
  if (!base) return "";
  return base + "?tech=" + encodeURIComponent(techName) +
    "&t=" + signId_("tech:" + techName.toLowerCase());
}

function portalPage_(tech, sig) {
  if (!tech || sig !== signId_("tech:" + tech.toLowerCase())) {
    return page_("Invalid link", "This link is not valid.");
  }
  const t = HtmlService.createTemplateFromFile("Portal");
  t.techJson = JSON.stringify(tech).replace(/</g, "\\u003c");
  t.sigJson = JSON.stringify(sig);
  return t.evaluate()
    .setTitle(COMPANY + " Tasks")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function portalTasks_(tech) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(APPLICATIONS_TAB);
  const data = sheet.getDataRange().getValues();
  const h = data[0];
  const find = function (re) {
    for (let i = 0; i < h.length; i++) {
      if (re.test(String(h[i]).toLowerCase())) return i;
    }
    return -1;
  };
  let phoneIdx = find(/primary.*phone|phone.*primary/);
  if (phoneIdx === -1) phoneIdx = find(/phone|mobile/);
  const col = {
    id: h.indexOf("Application ID"),
    tech: h.indexOf("Technician"),
    inst: h.indexOf("Installation Status"),
    date: h.indexOf("Installation Date"),
    done: h.indexOf("Completion Time"),
    name: h.indexOf("Full name") !== -1 ? h.indexOf("Full name") : find(/name/),
    phone: phoneIdx,
    town: h.indexOf("Town"),
    loc: find(/location|landmark|estate/),
    pkg: find(/package/)
  };
  if (col.id === -1 || col.tech === -1 || col.inst === -1) return [];

  const tz = Session.getScriptTimeZone();
  const skip = [
    "timestamp", "application id", "status", "approval",
    "installation status", "installation date", "technician",
    "dispatch status", "dispatch time", "approval email sent",
    "completion time"
  ];
  const get = function (v, i) { return i === -1 ? "" : String(v[i] || ""); };
  const want = tech.toLowerCase();
  const tasks = [];

  for (let r = 1; r < data.length; r++) {
    const v = data[r];
    if (String(v[col.tech]).trim().toLowerCase() !== want) continue;
    const id = String(v[col.id]).trim();
    if (!id) continue;

    const details = [];
    h.forEach(function (name, i) {
      const key = String(name).trim();
      let val = v[i];
      if (!key || val === "" || val === null) return;
      if (skip.indexOf(key.toLowerCase()) !== -1) return;
      if (/prefer/.test(key.toLowerCase()) &&
          /date|time|day/.test(key.toLowerCase())) return;
      if (val instanceof Date) {
        val = Utilities.formatDate(val, tz, "dd MMM yyyy");
      }
      details.push([key, String(val)]);
    });

    const d = col.date === -1 ? "" : v[col.date];
    let done = col.done === -1 ? "" : v[col.done];
    if (done instanceof Date) {
      done = Utilities.formatDate(done, tz, "dd MMM yyyy HH:mm");
    }
    tasks.push({
      id: id,
      status: String(v[col.inst]).trim() || "Not scheduled",
      date: d instanceof Date ? Utilities.formatDate(d, tz, "dd MMM yyyy") : "",
      ts: d instanceof Date ? d.getTime() : 0,
      done: String(done || ""),
      name: get(v, col.name),
      phone: get(v, col.phone),
      town: get(v, col.town),
      loc: get(v, col.loc),
      pkg: get(v, col.pkg),
      details: details
    });
  }

  // Pending first (soonest date first), then completed (newest first)
  tasks.sort(function (a, b) {
    const ac = a.status === "Completed", bc = b.status === "Completed";
    if (ac !== bc) return ac ? 1 : -1;
    if (ac) return b.ts - a.ts;
    return (a.ts || 9e15) - (b.ts || 9e15);
  });
  return tasks;
}

// Called by the portal page (google.script.run)
function portalData(tech, sig) {
  tech = String(tech || "").trim();
  if (!tech || sig !== signId_("tech:" + tech.toLowerCase())) {
    return { error: "invalid" };
  }
  const cache = CacheService.getScriptCache();
  const key = "ptasks:" + tech.toLowerCase();
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const out = { tasks: portalTasks_(tech), at: new Date().toISOString() };
  try { cache.put(key, JSON.stringify(out), 20); } catch (e) {}
  return out;
}

// Called by the portal page; whenIso is the real tap time (for offline use)
function portalComplete(tech, sig, id, whenIso) {
  tech = String(tech || "").trim();
  id = String(id || "").trim();
  if (!tech || !id || sig !== signId_("tech:" + tech.toLowerCase())) {
    return { ok: false, error: "invalid" };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = SpreadsheetApp.getActive().getSheetByName(APPLICATIONS_TAB);
    const data = sheet.getDataRange().getValues();
    const h = data[0];
    const idIdx = h.indexOf("Application ID");
    const instIdx = h.indexOf("Installation Status");
    const techIdx = h.indexOf("Technician");
    const nameIdx = h.indexOf("Full name") !== -1
      ? h.indexOf("Full name")
      : h.findIndex(function (x) { return /name/.test(String(x).toLowerCase()); });
    if (idIdx === -1 || instIdx === -1 || techIdx === -1) {
      return { ok: false, error: "columns missing" };
    }

    for (let r = 1; r < data.length; r++) {
      if (String(data[r][idIdx]).trim().toUpperCase() !== id.toUpperCase()) continue;
      if (String(data[r][techIdx]).trim().toLowerCase() !== tech.toLowerCase()) {
        return { ok: false, error: "not assigned to you" };
      }
      if (String(data[r][instIdx]).trim() === "Completed") {
        return { ok: true, already: true };
      }

      // Use the technician's real tap time, but never future or older than 7 days
      const now = new Date();
      let when = whenIso ? new Date(whenIso) : now;
      if (isNaN(when.getTime()) || when > now ||
          now - when > 7 * 24 * 3600 * 1000) when = now;
      const tz = Session.getScriptTimeZone();
      const stamp = Utilities.formatDate(when, tz, "dd MMM yyyy HH:mm");
      const name = nameIdx === -1 ? "" : String(data[r][nameIdx]);

      sheet.getRange(r + 1, instIdx + 1).setValue("Completed");
      const timeCell = sheet.getRange(r + 1, getCol_(sheet, "Completion Time"));
      if (!timeCell.getValue()) timeCell.setValue(stamp);
      const byCell = sheet.getRange(r + 1, getCol_(sheet, "Complete By"));
      if (!byCell.getValue()) byCell.setValue(String(data[r][techIdx]).trim());

      try {
        MailApp.sendEmail({
          to: ADMIN_EMAIL,
          subject: "INSTALLATION COMPLETED - " + id + (name ? " - " + name : ""),
          body: "A technician marked this installation as completed.\n" +
            "Tracking ID: " + id + "\n" +
            (name ? "Customer: " + name + "\n" : "") +
            "Technician: " + tech + "\n" +
            "Time: " + stamp,
          name: COMPANY
        });
      } catch (err) {
        console.warn("Admin notice failed: " + err);
      }
      CacheService.getScriptCache().remove("ptasks:" + tech.toLowerCase());
      return { ok: true };
    }
    return { ok: false, error: "not found" };
  } finally {
    lock.releaseLock();
  }
}

// Menu action: emails every active technician their permanent portal link
function sendPortalLinks() {
  const ui = SpreadsheetApp.getUi();
  if (!getWebAppUrl_()) {
    ui.alert("No web app link found. Deploy the web app first.");
    return;
  }
  if (!ensureTechnicianEmailColumn_()) {
    ui.alert("An Email column was added on the Technicians tab.\n" +
      "Enter each technician's email address there, then run this again.");
    return;
  }
  const emails = getTechnicianEmailMap_();
  const names = SpreadsheetApp.getActive().getSheetByName(TECHNICIANS_TAB)
    .getDataRange().getValues()
    .map(function (r) { return String(r[0]).trim(); });
  let sent = 0, skipped = 0;
  Object.keys(emails).forEach(function (key) {
    const tech = names.filter(function (n) {
      return n.toLowerCase() === key;
    })[0];
    const url = tech && portalUrl_(tech);
    if (!url) { skipped++; return; }
    MailApp.sendEmail({
      to: emails[key],
      subject: COMPANY + " - your task list link",
      body: "Hello " + tech + ",\n\nOpen your task list here (bookmark it " +
        "or add it to your home screen):\n" + url + "\n\n" + COMPANY,
      name: COMPANY
    });
    sent++;
  });
  ui.alert("Portal links sent: " + sent + (skipped ? "\nSkipped: " + skipped : ""));
}

// ===== WHATSAPP CLOUD API =====
function waPost_(phoneId, token, payload) {
  const resp = UrlFetchApp.fetch(
    "https://graph.facebook.com/" + WA_API_VERSION + "/" +
      phoneId + "/messages", {
      method: "post",
      contentType: "application/json",
      headers: { Authorization: "Bearer " + token },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  const code = resp.getResponseCode();
  return { ok: code >= 200 && code < 300, code: code,
           text: resp.getContentText() };
}

function sendWhatsAppText_(phoneId, token, to, text) {
  return waPost_(phoneId, token, {
    messaging_product: "whatsapp",
    to: to,
    type: "text",
    text: { body: text }
  });
}

function sendWhatsAppTemplate_(phoneId, token, to, name, lang, vars) {
  return waPost_(phoneId, token, {
    messaging_product: "whatsapp",
    to: to,
    type: "template",
    template: {
      name: name,
      language: { code: lang },
      components: [{
        type: "body",
        parameters: vars.map(function (v) {
          return { type: "text", text: String(v) };
        })
      }]
    }
  });
}

function showLinksDialog_(links) {
  const rows = links.map(function (l) {
    return "<p><a href='" + esc_(l.url) + "' target='_blank'>Send to " +
      esc_(l.tech) + "</a></p>";
  }).join("");
  const html = HtmlService.createHtmlOutput(
    "<div style='font-family:Arial;padding:8px'>" +
    "<p>Tap each link to open WhatsApp with the message ready:</p>" +
    (rows || "<p>No links (check technician phone numbers).</p>") +
    "</div>").setWidth(380).setHeight(300);
  SpreadsheetApp.getUi().showModalDialog(html, "Send technicians");
}

// ===== WHATSAPP TEST =====
function testWhatsApp() {
  const NUMBER = "2547XXXXXXXX";
  const p = PropertiesService.getScriptProperties();
  const token = p.getProperty("WA_TOKEN");
  const phoneId = p.getProperty("WA_PHONE_ID");

  let msg = "WA_TOKEN: " + (token ? "found (" + token.length + " chars)" : "MISSING") +
    "\nWA_PHONE_ID: " + (phoneId ? "found" : "MISSING");

  if (token && phoneId) {
    const res = waPost_(phoneId, token, {
      messaging_product: "whatsapp",
      to: NUMBER,
      type: "template",
      template: { name: "hello_world", language: { code: "en_US" } }
    });
    msg += "\n\nMeta replied: " + res.code + "\n" + res.text.substring(0, 400);
  }
  console.log(msg);
  SpreadsheetApp.getUi().alert(msg);
}

function showWebAppUrl() {
  const u = getWebAppUrl_();
  const msg = "Link base: " + (u || "NONE");
  console.log(msg);
  try { SpreadsheetApp.getUi().alert(msg); } catch (e) {}
}