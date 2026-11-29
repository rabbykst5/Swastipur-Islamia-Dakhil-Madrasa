var PHOTO_FOLDER_ID = "1-kAEVjWPb5t-3JWVikOqms6bde39NWyF";
var PAYMENT_FOLDER_ID = "1hf89fvix6aOMIl8-qQ7sq1VuTdg4DQki";
var REGISTRATION_FEE = 1000;
var EXTRA_GUEST_FEE = 400;
var ADMIN_PASSWORD = "R@bby2026";

var BASE_HEADERS = [
  "রেজিস্ট্রেশন তারিখ ও সময়", "ছবি", "নাম", "পিতার নাম", "মাতার নাম",
  "ব্যাচ", "দাখিল/এসএসসি পাসের সন", "বর্তমান পেশা", "বর্তমান ঠিকানা",
  "মোবাইল নাম্বার", "পেমেন্ট মাধ্যম", "TrxID", "পেমেন্ট স্লিপ লিঙ্ক", "স্ট্যাটাস", "ছবির লিঙ্ক"
];
var EXTRA_HEADERS = [
  "অতিরিক্ত অতিথিদের নাম", "অতিরিক্ত অতিথির সংখ্যা", "মোট ফি", "টিকিট টোকেন",
  "সকালের নাশতা গ্রহণ", "দুপুরের খাবার গ্রহণ", "বিকেলের নাশতা গ্রহণ"
];
var MEAL_HEADERS = {
  breakfast: "সকালের নাশতা গ্রহণ",
  lunch: "দুপুরের খাবার গ্রহণ",
  afternoonSnack: "বিকেলের নাশতা গ্রহণ"
};

function getRegistrationSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName("All_Registrations") || ss.getActiveSheet();
}

function ensureRegistrationSchema_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(BASE_HEADERS.concat(EXTRA_HEADERS));
  } else {
    var lastColumn = sheet.getLastColumn();
    var headers = lastColumn > 0 ? sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0] : [];
    EXTRA_HEADERS.forEach(function (header) {
      if (headers.indexOf(header) === -1) {
        headers.push(header);
        sheet.getRange(1, headers.length).setValue(header);
      }
    });
  }

  var lastColumnNow = sheet.getLastColumn();
  var headersNow = sheet.getRange(1, 1, 1, lastColumnNow).getDisplayValues()[0];
  var columns = {};
  headersNow.forEach(function (header, index) {
    if (header) columns[header] = index + 1;
  });

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return columns;

  var rowCount = lastRow - 1;
  var nameValues = sheet.getRange(2, 3, rowCount, 1).getValues();
  var phoneValues = sheet.getRange(2, 10, rowCount, 1).getValues();
  var changed = false;

  EXTRA_HEADERS.forEach(function (header) {
    var column = columns[header];
    var values = sheet.getRange(2, column, rowCount, 1).getValues();
    var columnChanged = false;

    for (var i = 0; i < rowCount; i++) {
      if (!nameValues[i][0] && !phoneValues[i][0]) continue;
      if (values[i][0] !== "" && values[i][0] !== null) continue;

      if (Object.keys(MEAL_HEADERS).some(function (meal) { return MEAL_HEADERS[meal] === header; })) continue;
      if (header === "অতিরিক্ত অতিথিদের নাম") values[i][0] = "[]";
      else if (header === "অতিরিক্ত অতিথির সংখ্যা") values[i][0] = 0;
      else if (header === "মোট ফি") values[i][0] = REGISTRATION_FEE;
      else if (header === "টিকিট টোকেন") values[i][0] = Utilities.getUuid();
      else values[i][0] = "";
      columnChanged = true;
    }

    if (columnChanged) {
      sheet.getRange(2, column, rowCount, 1).setValues(values);
      changed = true;
    }
  });

  var guestColumn = columns["অতিরিক্ত অতিথিদের নাম"];
  var guestValues = sheet.getRange(2, guestColumn, rowCount, 1).getValues();
  var guestColumnChanged = false;
  for (var guestRow = 0; guestRow < rowCount; guestRow++) {
    if (!nameValues[guestRow][0] && !phoneValues[guestRow][0]) continue;
    var normalizedGuests = parseGuests_(guestValues[guestRow][0]);
    var hasMissingGuestToken = false;
    normalizedGuests.forEach(function (guest) {
      if (!guest.ticketToken) {
        guest.ticketToken = Utilities.getUuid();
        hasMissingGuestToken = true;
      }
    });
    if (hasMissingGuestToken || (guestValues[guestRow][0] && typeof guestValues[guestRow][0] !== "string")) {
      guestValues[guestRow][0] = JSON.stringify(normalizedGuests);
      guestColumnChanged = true;
    } else if (guestValues[guestRow][0]) {
      try {
        var storedGuests = JSON.parse(guestValues[guestRow][0].toString());
        if (storedGuests.some(function (guest) { return typeof guest === "string"; })) {
          guestValues[guestRow][0] = JSON.stringify(normalizedGuests);
          guestColumnChanged = true;
        }
      } catch (error) {
        guestValues[guestRow][0] = JSON.stringify(normalizedGuests);
        guestColumnChanged = true;
      }
    }
  }
  if (guestColumnChanged) {
    sheet.getRange(2, guestColumn, rowCount, 1).setValues(guestValues);
    changed = true;
  }

  var legacyMealColumns = {};
  Object.keys(MEAL_HEADERS).forEach(function (meal) {
    legacyMealColumns[meal] = columns[MEAL_HEADERS[meal]];
  });
  var legacyMealsExist = Object.keys(legacyMealColumns).some(function (meal) {
    var values = sheet.getRange(2, legacyMealColumns[meal], rowCount, 1).getValues();
    return values.some(function (value) { return value[0] !== "" && value[0] !== null; });
  });
  if (legacyMealsExist) {
    var receiptSheet = getMealReceiptSheet_();
    var receiptLastRow = receiptSheet.getLastRow();
    var existingKeys = {};
    if (receiptLastRow > 1) {
      receiptSheet.getRange(2, 1, receiptLastRow - 1, 2).getValues().forEach(function (receipt) {
        existingKeys[(receipt[0] || "").toString() + "|" + (receipt[1] || "").toString()] = true;
      });
    }

    var legacyRows = sheet.getRange(2, 1, rowCount, sheet.getLastColumn()).getValues();
    legacyRows.forEach(function (row, index) {
      var applicantToken = (row[columns["টিকিট টোকেন"] - 1] || "").toString();
      if (!applicantToken) return;
      Object.keys(legacyMealColumns).forEach(function (meal) {
        var receivedAt = row[legacyMealColumns[meal] - 1];
        var key = applicantToken + "|" + meal;
        if (!receivedAt || existingKeys[key]) return;
        var phone = (row[9] || "").toString().trim().replace(/^'+/, "");
        var name = (row[2] || "").toString();
        receiptSheet.appendRow([applicantToken, meal, name, "আবেদনকারী", phone, receivedAt]);
        existingKeys[key] = true;
        changed = true;
      });
    });
  }

  if (changed) CacheService.getScriptCache().remove("all_students_cache");
  return columns;
}

function parseGuests_(value) {
  if (!value) return [];
  try {
    var guests = JSON.parse(value.toString());
    if (!Array.isArray(guests)) return [];
    return guests.map(function (guest) {
      if (typeof guest === "string") return { name: guest, ticketToken: "" };
      return {
        name: (guest && guest.name || "").toString(),
        ticketToken: (guest && guest.ticketToken || "").toString()
      };
    }).filter(function (guest) {
      return guest.name;
    });
  } catch (error) {
    return [];
  }
}

function formatSheetValue_(value) {
  if (value instanceof Date) return value.toLocaleString("bn-BD");
  return (value || "").toString();
}

function getMealReceipts_(row, columns) {
  return {
    breakfast: formatSheetValue_(row[columns[MEAL_HEADERS.breakfast] - 1]),
    lunch: formatSheetValue_(row[columns[MEAL_HEADERS.lunch] - 1]),
    afternoonSnack: formatSheetValue_(row[columns[MEAL_HEADERS.afternoonSnack] - 1])
  };
}

function getMealReceiptSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Meal_Receipts");
  if (!sheet) sheet = ss.insertSheet("Meal_Receipts");
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["টিকিট টোকেন", "খাবার", "অতিথির নাম", "ধরন", "আবেদনকারীর মোবাইল", "গ্রহণের সময়"]);
  }
  return sheet;
}

function emptyMealReceipts_() {
  return { breakfast: "", lunch: "", afternoonSnack: "" };
}

function getMealReceiptMap_() {
  var sheet = getMealReceiptSheet_();
  var lastRow = sheet.getLastRow();
  var receipts = {};
  if (lastRow <= 1) return receipts;

  var rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  rows.forEach(function (row) {
    var token = (row[0] || "").toString();
    var meal = (row[1] || "").toString();
    if (!token || !MEAL_HEADERS[meal]) return;
    if (!receipts[token]) receipts[token] = emptyMealReceipts_();
    receipts[token][meal] = formatSheetValue_(row[5]);
  });
  return receipts;
}

function attachMealReceipts_(student, receiptMap) {
  student.mealReceipts = receiptMap[student.ticketToken] || emptyMealReceipts_();
  student.guests.forEach(function (guest) {
    guest.mealReceipts = receiptMap[guest.ticketToken] || emptyMealReceipts_();
  });
  return student;
}

function createJsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function isAdminAuthorized_(token) {
  if (!token) return false;
  return CacheService.getScriptCache().get("admin_session_" + token) === "authorized";
}

function createStudentFromRow_(row, columns) {
  var phone = (row[9] || "").toString().trim().replace(/^'+/, "");
  if (phone.length === 10 && phone.startsWith("1")) phone = "0" + phone;

  var guests = parseGuests_(row[columns["অতিরিক্ত অতিথিদের নাম"] - 1]);
  return {
    timestamp: (row[0] || "").toString(),
    name: (row[2] || "").toString(),
    fatherName: (row[3] || "").toString(),
    motherName: (row[4] || "").toString(),
    batch: (row[5] || "").toString(),
    passingYear: (row[6] || "").toString(),
    profession: (row[7] || "").toString(),
    address: (row[8] || "").toString(),
    phone: phone,
    payMethod: (row[10] || "").toString(),
    trxId: (row[11] || "").toString(),
    payProofLink: (row[12] || "").toString(),
    status: (row[13] || "Pending").toString(),
    photoLink: (row[14] || "").toString(),
    guests: guests,
    guestCount: Number(row[columns["অতিরিক্ত অতিথির সংখ্যা"] - 1]) || guests.length,
    totalFee: Number(row[columns["মোট ফি"] - 1]) || REGISTRATION_FEE,
    ticketToken: (row[columns["টিকিট টোকেন"] - 1] || "").toString(),
    mealReceipts: getMealReceipts_(row, columns)
  };
}

function getStudentList_(sheet, columns) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  var receiptMap = getMealReceiptMap_();
  var studentList = [];
  rows.forEach(function (row) {
    if (row[2] || row[9]) {
      studentList.push(attachMealReceipts_(createStudentFromRow_(row, columns), receiptMap));
    }
  });
  return studentList;
}

function markMealReceived_(sheet, columns, data) {
  var token = (data.ticketToken || "").toString().trim();
  var meal = (data.meal || "").toString();
  if (!token || !MEAL_HEADERS[meal]) {
    return createJsonResponse_({ status: "error", message: "টিকিট বা খাবারের তথ্য সঠিক নয়।" });
  }

  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return createJsonResponse_({ status: "error", message: "ডাটাবেজে কোনো নিবন্ধন পাওয়া যায়নি।" });
  }

  var rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  var attendee = null;
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i];
    if (!row[2] && !row[9]) continue;

    if ((row[columns["টিকিট টোকেন"] - 1] || "").toString() === token) {
      attendee = {
        row: row,
        name: (row[2] || "").toString(),
        type: "আবেদনকারী"
      };
      break;
    }

    var guests = parseGuests_(row[columns["অতিরিক্ত অতিথিদের নাম"] - 1]);
    var guest = guests.find(function (item) { return item.ticketToken === token; });
    if (guest) {
      attendee = {
        row: row,
        name: guest.name,
        type: "অতিরিক্ত অতিথি"
      };
      break;
    }
  }
  if (!attendee) {
    return createJsonResponse_({ status: "error", message: "এই QR টিকিটটি ডাটাবেজে পাওয়া যায়নি।" });
  }

  if ((attendee.row[13] || "").toString() !== "Received") {
    return createJsonResponse_({
      status: "error",
      message: "পেমেন্ট অনুমোদিত (Received) না হওয়া পর্যন্ত খাবার গ্রহণ চিহ্নিত করা যাবে না।"
    });
  }

  var receiptSheet = getMealReceiptSheet_();
  var receiptLastRow = receiptSheet.getLastRow();
  var existingReceipts = receiptLastRow > 1
    ? receiptSheet.getRange(2, 1, receiptLastRow - 1, 2).getValues()
    : [];
  var alreadyReceived = existingReceipts.some(function (receipt) {
    return (receipt[0] || "").toString() === token && (receipt[1] || "").toString() === meal;
  });
  if (alreadyReceived) {
    return createJsonResponse_({
      status: "already_received",
      message: "এই ব্যক্তির খাবার গ্রহণ আগেই নথিভুক্ত হয়েছে।",
      mealReceipts: getMealReceiptMap_()[token] || emptyMealReceipts_()
    });
  }

  var receivedAt = new Date();
  var phone = (attendee.row[9] || "").toString().trim().replace(/^'+/, "");
  receiptSheet.appendRow([token, meal, attendee.name, attendee.type, phone, receivedAt]);
  SpreadsheetApp.flush();
  CacheService.getScriptCache().remove("all_students_cache");

  return createJsonResponse_({
    status: "success",
    message: "খাবার গ্রহণের তথ্য সংরক্ষিত হয়েছে।",
    receivedAt: formatSheetValue_(receivedAt),
    mealReceipts: getMealReceiptMap_()[token] || emptyMealReceipts_()
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var locked = false;

  try {
    lock.waitLock(10000);
    locked = true;

    var data = JSON.parse(e.postData.contents);
    if (data.action === "adminLogin") {
      if ((data.password || "").toString() !== ADMIN_PASSWORD) {
        return createJsonResponse_({ status: "error", message: "ভুল পাসওয়ার্ড।" });
      }

      var sessionToken = Utilities.getUuid();
      CacheService.getScriptCache().put("admin_session_" + sessionToken, "authorized", 21600);
      return createJsonResponse_({ status: "success", authToken: sessionToken });
    }

    var sheet = getRegistrationSheet_();
    var columns = ensureRegistrationSchema_(sheet);

    if (data.action === "loadRegistrations") {
      if (!isAdminAuthorized_(data.authToken)) {
        return createJsonResponse_({ error: "অ্যাডমিন লগইন প্রয়োজন।" });
      }

      var registrationCache = CacheService.getScriptCache();
      var cachedRegistrations = registrationCache.get("all_students_cache");
      if (cachedRegistrations && !data.nocache) return createJsonResponse_(JSON.parse(cachedRegistrations));

      var registrations = getStudentList_(sheet, columns);
      registrationCache.put("all_students_cache", JSON.stringify(registrations), 120);
      return createJsonResponse_(registrations);
    }

    if (data.action === "markMealReceived") {
      if (!isAdminAuthorized_(data.authToken)) {
        return createJsonResponse_({ status: "error", message: "অ্যাডমিন লগইন মেয়াদ শেষ হয়েছে। আবার লগইন করুন।" });
      }
      return markMealReceived_(sheet, columns, data);
    }

    if (data.action === "updateStatus") {
      if (!isAdminAuthorized_(data.authToken)) {
        return createJsonResponse_({ status: "error", message: "অ্যাডমিন লগইন মেয়াদ শেষ হয়েছে। আবার লগইন করুন।" });
      }
      if (["Pending", "Received", "Rejected"].indexOf(data.newStatus) === -1) {
        return createJsonResponse_({ status: "error", message: "স্ট্যাটাস সঠিক নয়।" });
      }

      var rows = sheet.getDataRange().getValues();
      var targetRow = -1;
      var searchPhone = (data.phone || "").toString().trim().replace(/^'+/, "");
      var searchName = (data.name || "").toString().trim();

      for (var i = 1; i < rows.length; i++) {
        var rowPhone = (rows[i][9] || "").toString().trim().replace(/^'+/, "");
        var rowName = (rows[i][2] || "").toString().trim();
        if ((searchPhone && rowPhone === searchPhone) || (searchName && rowName === searchName)) {
          targetRow = i + 1;
          break;
        }
      }

      if (targetRow === -1) {
        return createJsonResponse_({ status: "error", message: "নিবন্ধনকারীকে পাওয়া যায়নি।" });
      }

      sheet.getRange(targetRow, 14).setValue(data.newStatus);
      SpreadsheetApp.flush();
      CacheService.getScriptCache().remove("all_students_cache");
      return createJsonResponse_({ status: "success", message: "স্ট্যাটাস আপডেট হয়েছে।" });
    }

    var guestInputs = data.guests === undefined ? [] : data.guests;
    if (!Array.isArray(guestInputs)) {
      return createJsonResponse_({ status: "error", message: "অতিরিক্ত অতিথিদের নামের তথ্য সঠিক নয়।" });
    }
    var guests = guestInputs.map(function (guest) {
      return (guest || "").toString().trim();
    });
    if (guests.some(function (guest) { return !guest; })) {
      return createJsonResponse_({ status: "error", message: "প্রত্যেক অতিরিক্ত অতিথির নাম লিখুন।" });
    }

    var inputTrx = (data.trxId || "").toString().trim().toUpperCase();
    if (inputTrx && inputTrx !== "N/A") {
      var lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        var trxValues = sheet.getRange(2, 12, lastRow - 1, 1).getValues();
        for (var k = 0; k < trxValues.length; k++) {
          var existingTrx = (trxValues[k][0] || "").toString().trim().toUpperCase();
          if (existingTrx === inputTrx) {
            return createJsonResponse_({
              status: "error",
              message: "এই TrxID (" + inputTrx + ") দিয়ে ইতিপূর্বে রেজিস্ট্রেশন সম্পন্ন হয়েছে! নতুন ট্রানজেকশন আইডি দিন।"
            });
          }
        }
      }
    }

    if (!data.photoData || data.photoData.indexOf(",") === -1) {
      return createJsonResponse_({ status: "error", message: "শিক্ষার্থীর ছবি পাওয়া যায়নি।" });
    }

    var totalFee = REGISTRATION_FEE + guests.length * EXTRA_GUEST_FEE;
    var guestRecords = guests.map(function (guestName) {
      return { name: guestName, ticketToken: Utilities.getUuid() };
    });
    var photoFolder = DriveApp.getFolderById(PHOTO_FOLDER_ID);
    var photoFile = Utilities.base64Decode(data.photoData.split(",")[1]);
    var photoName = "Photo_" + data.name.replace(/\s+/g, "_") + "_" + data.phone + ".jpg";
    var photoBlob = Utilities.newBlob(photoFile, data.photoType || "image/jpeg", photoName);
    var photoDriveFile = photoFolder.createFile(photoBlob);
    var photoId = photoDriveFile.getId();
    var photoViewLink = photoDriveFile.getUrl();
    var photoFormula = '=IMAGE("https://lh3.googleusercontent.com/d/' + photoId + '", 1)';

    var payProofLink = "N/A";
    if (data.payProofData) {
      var payFolder = DriveApp.getFolderById(PAYMENT_FOLDER_ID);
      var proofFile = Utilities.base64Decode(data.payProofData.split(",")[1]);
      var proofName = "PaySlip_" + data.phone + "_" + (data.trxId || "manual") + ".jpg";
      var proofBlob = Utilities.newBlob(proofFile, data.payProofType || "image/jpeg", proofName);
      payProofLink = payFolder.createFile(proofBlob).getUrl();
    }

    var formattedPhone = (data.phone || "").toString().trim();
    if (formattedPhone.length === 10 && formattedPhone.startsWith("1")) {
      formattedPhone = "0" + formattedPhone;
    }

    var ticketToken = Utilities.getUuid();
    var newRow = new Array(sheet.getLastColumn()).fill("");
    newRow[0] = new Date().toLocaleString("bn-BD");
    newRow[1] = photoFormula;
    newRow[2] = data.name;
    newRow[3] = data.fatherName;
    newRow[4] = data.motherName;
    newRow[5] = data.batch;
    newRow[6] = data.passingYear;
    newRow[7] = data.profession;
    newRow[8] = data.address;
    newRow[9] = "'" + formattedPhone;
    newRow[10] = data.payMethod;
    newRow[11] = inputTrx || "N/A";
    newRow[12] = payProofLink;
    newRow[13] = "Pending";
    newRow[14] = photoViewLink;
    newRow[columns["অতিরিক্ত অতিথিদের নাম"] - 1] = JSON.stringify(guestRecords);
    newRow[columns["অতিরিক্ত অতিথির সংখ্যা"] - 1] = guests.length;
    newRow[columns["মোট ফি"] - 1] = totalFee;
    newRow[columns["টিকিট টোকেন"] - 1] = ticketToken;

    sheet.appendRow(newRow);
    CacheService.getScriptCache().remove("all_students_cache");

    return createJsonResponse_({
      status: "success",
      message: "রেজিস্ট্রেশন ও পেমেন্ট তথ্য সফলভাবে জমা হয়েছে। মোট ফি: " + totalFee + " টাকা।"
    });
  } catch (error) {
    return createJsonResponse_({ status: "error", message: error.toString() });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function doGet(e) {
  var lock = LockService.getScriptLock();
  var locked = false;

  try {
    lock.waitLock(10000);
    locked = true;

    var sheet = getRegistrationSheet_();
    var columns = ensureRegistrationSchema_(sheet);

    if (e && e.parameter && e.parameter.checkTrx) {
      var checkTrx = e.parameter.checkTrx.toString().trim().toUpperCase();
      var lastRow = sheet.getLastRow();
      var isDuplicate = false;

      if (lastRow > 1) {
        var trxValues = sheet.getRange(2, 12, lastRow - 1, 1).getValues();
        for (var k = 0; k < trxValues.length; k++) {
          var existingTrx = (trxValues[k][0] || "").toString().trim().toUpperCase();
          if (existingTrx === checkTrx) {
            isDuplicate = true;
            break;
          }
        }
      }
      return createJsonResponse_({ status: "success", isDuplicate: isDuplicate });
    }

    if (e && e.parameter && e.parameter.lookupPhone) {
      var lookupPhone = e.parameter.lookupPhone.toString().trim().replace(/^'+/, "");
      if (lookupPhone.length === 10 && lookupPhone.startsWith("1")) lookupPhone = "0" + lookupPhone;
      var lookupLastRow = sheet.getLastRow();
      if (lookupLastRow <= 1) return createJsonResponse_({ student: null });

      var lookupRows = sheet.getRange(2, 1, lookupLastRow - 1, sheet.getLastColumn()).getValues();
      for (var i = 0; i < lookupRows.length; i++) {
        var storedPhone = (lookupRows[i][9] || "").toString().trim().replace(/^'+/, "");
        if (storedPhone.length === 10 && storedPhone.startsWith("1")) storedPhone = "0" + storedPhone;
        if (storedPhone === lookupPhone) {
          var receiptMap = getMealReceiptMap_();
          return createJsonResponse_({
            student: attachMealReceipts_(createStudentFromRow_(lookupRows[i], columns), receiptMap)
          });
        }
      }
      return createJsonResponse_({ student: null });
    }

    return createJsonResponse_([]);
  } catch (error) {
    return createJsonResponse_({ error: error.toString() });
  } finally {
    if (locked) lock.releaseLock();
  }
}
