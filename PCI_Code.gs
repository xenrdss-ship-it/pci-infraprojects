/**
 * PCI INFRAPROJECTS LTD - Secure Store Management Backend
 * Bound to the "PCI Store Database" Google Spreadsheet.
 * Do not put passwords in this file.
 */

const PCI_HEADERS = {
  Inward: ["Date", "Project", "Material Name", "Code", "Quantity", "Unit", "Supplier"],
  Issue: ["Date", "Project", "Material Name", "Code", "Quantity", "Unit", "Engineer", "Contractor", "Approved By"],
  Stock: ["Material Name", "Code", "Total Inward", "Total Issue", "Available Stock", "Unit"],
  Engineer: ["Engineer Name", "Mobile Number", "Project", "Designation", "Address"]
};

const PCI_SESSION_SECONDS = 21600; // 6 hours
const PCI_HASH_ROUNDS = 5000;

/** Serves the secure application from Apps Script (not GitHub Pages). */
function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("PCI INFRAPROJECTS LTD - Store Management")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/** Adds a setup menu to the bound Google Sheet. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("PCI Admin")
    .addItem("Create Secure Accounts", "setupAccountsDialog")
    .addToUi();
}

/** Run once if any of the four tabs do not have their header row. */
function getSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("PCI_SPREADSHEET_ID");
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (!active) throw new Error("Spreadsheet ID सेट नहीं है। पहले setupDatabase चलाएँ।");
  props.setProperty("PCI_SPREADSHEET_ID", active.getId());
  return active;
}

function setupDatabase() {
  const ss = getSpreadsheet_();
  if (!ss) throw new Error("इस Apps Script को PCI Store Database Google Sheet से खोलें।");
  PropertiesService.getScriptProperties().setProperty("PCI_SPREADSHEET_ID", ss.getId());
  Object.keys(PCI_HEADERS).forEach(function(name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, PCI_HEADERS[name].length).setValues([PCI_HEADERS[name]]);
      sh.setFrozenRows(1);
    }
  });
  return "PCI database tabs checked successfully.";
}

/**
 * Run this from the Apps Script editor BEFORE deploying the web app.
 * It opens a password-masked setup dialog. Usernames are fixed:
 * Admin = pciadmin; Store Incharge = pcistore.
 */
function setupAccountsDialog() {
  const html = HtmlService.createHtmlOutputFromFile("Setup")
    .setWidth(430)
    .setHeight(440);
  SpreadsheetApp.getUi().showModalDialog(html, "PCI - Create Secure User Accounts");
}

/** Called only by the setup dialog. It can succeed only once. */
function createInitialUsers(adminPassword, storePassword) {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty("PCI_USERS")) {
    return { ok: false, message: "User accounts are already created. Setup is locked." };
  }

  adminPassword = String(adminPassword || "");
  storePassword = String(storePassword || "");
  if (adminPassword.length < 12 || storePassword.length < 12) {
    return { ok: false, message: "दोनों पासवर्ड कम से कम 12 अक्षर के होने चाहिए।" };
  }
  if (adminPassword === storePassword) {
    return { ok: false, message: "Admin और Store Incharge के पासवर्ड अलग-अलग रखें।" };
  }

  const users = {
    pciadmin: {
      role: "Admin",
      displayName: "Rajendra Singh Rathore",
      salt: Utilities.getUuid(),
      hash: ""
    },
    pcistore: {
      role: "Store Incharge",
      displayName: "Babli Kumar Verma",
      salt: Utilities.getUuid(),
      hash: ""
    }
  };

  users.pciadmin.hash = hashPassword_(adminPassword, users.pciadmin.salt);
  users.pcistore.hash = hashPassword_(storePassword, users.pcistore.salt);
  props.setProperty("PCI_USERS", JSON.stringify(users));
  return { ok: true, message: "दोनों सुरक्षित अकाउंट बन गए। अब यह सेटअप दोबारा नहीं चलेगा।" };
}

/** Password hashing is server-side; the original passwords are never stored. */
function hashPassword_(password, salt) {
  let bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt) + ":" + String(password),
    Utilities.Charset.UTF_8
  );
  for (let i = 1; i < PCI_HASH_ROUNDS; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, bytes);
  }
  return bytes.map(function(b) {
    const v = (b + 256) % 256;
    return ("0" + v.toString(16)).slice(-2);
  }).join("");
}

/** Server-side login. No role or permission is trusted from the browser. */
function login(username, password, selectedRole) {
  username = String(username || "").trim().toLowerCase();
  password = String(password || "");
  const cache = CacheService.getScriptCache();
  const failKey = "login_fail_" + username;
  const failCount = Number(cache.get(failKey) || 0);

  if (failCount >= 5) {
    return { ok: false, message: "कई गलत प्रयास हुए हैं। 15 मिनट बाद दोबारा प्रयास करें।" };
  }

  const rawUsers = PropertiesService.getScriptProperties().getProperty("PCI_USERS");
  if (!rawUsers) return { ok: false, message: "अकाउंट सेटअप अभी पूरा नहीं हुआ है।" };

  const users = JSON.parse(rawUsers);
  const user = users[username];
  const valid = user &&
    user.role === String(selectedRole || "") &&
    user.hash === hashPassword_(password, user.salt);

  if (!valid) {
    cache.put(failKey, String(failCount + 1), 900);
    return { ok: false, message: "यूज़रनेम, पासवर्ड या User Type गलत है।" };
  }

  cache.remove(failKey);
  const token = Utilities.getUuid() + Utilities.getUuid();
  cache.put("session_" + token, JSON.stringify({
    username: username,
    role: user.role,
    displayName: user.displayName
  }), PCI_SESSION_SECONDS);

  return {
    ok: true,
    token: token,
    role: user.role,
    displayName: user.displayName,
    expiresIn: PCI_SESSION_SECONDS
  };
}

function getSession_(token) {
  token = String(token || "");
  if (!token || token.length > 200) throw new Error("लॉगिन समाप्त हो गया है। कृपया दोबारा Login करें।");
  const raw = CacheService.getScriptCache().get("session_" + token);
  if (!raw) throw new Error("लॉगिन समाप्त हो गया है। कृपया दोबारा Login करें।");
  return JSON.parse(raw);
}

function logout(token) {
  token = String(token || "");
  if (token) CacheService.getScriptCache().remove("session_" + token);
  return { ok: true };
}

function cellText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return value === null || value === undefined ? "" : value;
}

function readRows_(sheetName) {
  const sh = getSpreadsheet_().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, PCI_HEADERS[sheetName].length).getValues();
  return values.map(function(row, i) {
    const obj = { rowNumber: i + 2 };
    PCI_HEADERS[sheetName].forEach(function(header, j) {
      obj[header] = cellText_(row[j]);
    });
    return obj;
  });
}

function stockSummary_(inward, issues) {
  const map = {};
  inward.forEach(function(r) {
    const material = String(r["Material Name"] || "");
    const code = String(r.Code || "");
    const key = (code || material).toLowerCase().trim();
    if (!key) return;
    if (!map[key]) map[key] = { material: material, code: code, inward: 0, issued: 0, unit: String(r.Unit || "") };
    map[key].inward += Number(r.Quantity || 0);
  });
  issues.forEach(function(r) {
    const material = String(r["Material Name"] || "");
    const code = String(r.Code || "");
    const key = (code || material).toLowerCase().trim();
    if (!key) return;
    if (!map[key]) map[key] = { material: material, code: code, inward: 0, issued: 0, unit: String(r.Unit || "") };
    map[key].issued += Number(r.Quantity || 0);
  });
  return Object.keys(map).sort().map(function(key) {
    const s = map[key];
    return {
      material: s.material,
      code: s.code,
      inward: s.inward,
      issued: s.issued,
      available: s.inward - s.issued,
      unit: s.unit
    };
  });
}

function writeStockSheet_(summary) {
  const sh = getSpreadsheet_().getSheetByName("Stock");
  if (!sh) throw new Error("Stock tab नहीं मिली।");
  sh.clearContents();
  sh.getRange(1, 1, 1, PCI_HEADERS.Stock.length).setValues([PCI_HEADERS.Stock]);
  if (summary.length) {
    const rows = summary.map(function(s) {
      return [s.material, s.code, s.inward, s.issued, s.available, s.unit];
    });
    sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  }
  sh.setFrozenRows(1);
}

/** Returns records only after validating the server-side session. */
function getData(token) {
  const session = getSession_(token);
  const inward = readRows_("Inward");
  const issue = readRows_("Issue");
  const engineers = readRows_("Engineer");
  const stock = stockSummary_(inward, issue);
  writeStockSheet_(stock);
  return {
    ok: true,
    user: { role: session.role, displayName: session.displayName },
    inward: inward,
    issue: issue,
    engineers: engineers,
    stock: stock
  };
}

function addRecord(token, type, record) {
  const session = getSession_(token);
  record = record || {};
  const ss = getSpreadsheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    let sheetName, row;
    if (type === "Inward") {
      sheetName = "Inward";
      const qty = Number(record.quantity);
      if (!String(record.material || "").trim() || !Number.isFinite(qty) || qty <= 0) {
        throw new Error("Material और सही Quantity भरें।");
      }
      row = [
        String(record.date || ""),
        String(record.project || ""),
        String(record.material || "").trim(),
        String(record.code || "").trim(),
        qty,
        String(record.unit || ""),
        String(record.supplier || "")
      ];
    } else if (type === "Issue") {
      sheetName = "Issue";
      const qty = Number(record.quantity);
      if (!String(record.material || "").trim() || !Number.isFinite(qty) || qty <= 0) {
        throw new Error("Material और सही Quantity भरें।");
      }
      const inward = readRows_("Inward");
      const issues = readRows_("Issue");
      const summary = stockSummary_(inward, issues);
      const key = (String(record.code || "") || String(record.material || "")).toLowerCase().trim();
      const stockItem = summary.find(function(s) {
        return ((s.code || s.material).toLowerCase().trim() === key);
      });
      const available = stockItem ? stockItem.available : 0;
      if (qty > available) throw new Error("पर्याप्त स्टॉक नहीं है। उपलब्ध मात्रा: " + available);
      row = [
        String(record.date || ""),
        String(record.project || ""),
        String(record.material || "").trim(),
        String(record.code || "").trim(),
        qty,
        String(record.unit || ""),
        String(record.engineer || ""),
        String(record.contractor || ""),
        session.displayName
      ];
    } else if (type === "Engineer") {
      sheetName = "Engineer";
      if (!String(record.name || "").trim()) throw new Error("Engineer का नाम भरें।");
      row = [
        String(record.name || "").trim(),
        String(record.mobile || ""),
        String(record.project || ""),
        String(record.designation || ""),
        String(record.address || "")
      ];
    } else {
      throw new Error("अमान्य रिकॉर्ड प्रकार।");
    }

    const sh = ss.getSheetByName(sheetName);
    if (!sh) throw new Error(sheetName + " tab नहीं मिली।");
    sh.appendRow(row);

    if (type === "Inward" || type === "Issue") {
      const stock = stockSummary_(readRows_("Inward"), readRows_("Issue"));
      writeStockSheet_(stock);
    }
    return { ok: true, message: "रिकॉर्ड Google Sheet में सेव हो गया।" };
  } finally {
    lock.releaseLock();
  }
}

/** Only Admin can delete an individual record. */
function deleteRecord(token, sheetName, rowNumber) {
  const session = getSession_(token);
  if (session.role !== "Admin") throw new Error("यह काम केवल Admin कर सकता है।");
  if (!["Inward", "Issue", "Engineer"].includes(sheetName)) throw new Error("अमान्य Sheet।");
  rowNumber = Number(rowNumber);
  const sh = getSpreadsheet_().getSheetByName(sheetName);
  if (!sh || !Number.isInteger(rowNumber) || rowNumber < 2 || rowNumber > sh.getLastRow()) {
    throw new Error("रिकॉर्ड नहीं मिला। पेज रीफ्रेश करके फिर प्रयास करें।");
  }
  sh.deleteRow(rowNumber);
  if (sheetName === "Inward" || sheetName === "Issue") {
    writeStockSheet_(stockSummary_(readRows_("Inward"), readRows_("Issue")));
  }
  return { ok: true, message: "रिकॉर्ड हटा दिया गया।" };
}

/** Only Admin can clear Inward records. */
function clearInward(token) {
  const session = getSession_(token);
  if (session.role !== "Admin") throw new Error("यह काम केवल Admin कर सकता है।");
  const sh = getSpreadsheet_().getSheetByName("Inward");
  if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  writeStockSheet_(stockSummary_(readRows_("Inward"), readRows_("Issue")));
  return { ok: true, message: "सभी Inward रिकॉर्ड हटा दिए गए।" };
}
