var PHOTO_FOLDER_ID = "1-kAEVjWPb5t-3JWVikOqms6bde39NWyF";
var PAYMENT_FOLDER_ID = "1hf89fvix6aOMIl8-qQ7sq1VuTdg4DQki";
var REGISTRATION_FEE = 1000;
var EXTRA_GUEST_FEE = 400;
var BKASH_FIXED_PAYMENT_FEE = 20;
var NAGAD_FIXED_PAYMENT_FEE = 15;
var BKASH_GUEST_PAYMENT_RATE = 0.02;
var NAGAD_GUEST_PAYMENT_RATE = 0.015;
var ADMIN_PASSWORD = "R@bby2026";

var BASE_HEADERS = [
  "রেজিস্ট্রেশন তারিখ ও সময়", "ছবি", "নাম", "পিতার নাম", "মাতার নাম",
  "ব্যাচ", "দাখিল/এসএসসি পাসের সন", "বর্তমান পেশা", "বর্তমান ঠিকানা",
  "মোবাইল নাম্বার", "পেমেন্ট মাধ্যম", "TrxID", "পেমেন্ট স্লিপ লিঙ্ক", "স্ট্যাটাস", "ছবির লিঙ্ক"
];
var EXTRA_HEADERS = [
  "লিঙ্গ", "অতিরিক্ত অতিথিদের নাম", "অতিরিক্ত অতিথির সংখ্যা", "মোট ফি"
];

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

      if (header === "লিঙ্গ") values[i][0] = "";
      else if (header === "অতিরিক্ত অতিথিদের নাম") values[i][0] = "[]";
      else if (header === "অতিরিক্ত অতিথির সংখ্যা") values[i][0] = 0;
      else if (header === "মোট ফি") values[i][0] = REGISTRATION_FEE;
      columnChanged = true;
    }

    if (columnChanged) {
      sheet.getRange(2, column, rowCount, 1).setValues(values);
      changed = true;
    }
  });

  if (changed) {
    CacheService.getScriptCache().remove("registration_list_cache_v2");
    CacheService.getScriptCache().remove("registration_list_cache_v3");
  }
  return columns;
}

function parseGuests_(value) {
  if (!value) return [];
  try {
    var guests = JSON.parse(value.toString());
    if (!Array.isArray(guests)) return [];
    return guests.map(function (guest) {
      return { name: (typeof guest === "string" ? guest : guest && guest.name || "").toString() };
    }).filter(function (guest) {
      return guest.name;
    });
  } catch (error) {
    return [];
  }
}

function normalizePhone_(value) {
  var bengaliDigits = "০১২৩৪৫৬৭৮৯";
  var phone = (value || "").toString().trim().replace(/^'+/, "");
  phone = phone.replace(/[০-৯]/g, function (digit) {
    return String(bengaliDigits.indexOf(digit));
  }).replace(/\D/g, "");

  if (phone.length === 13 && phone.indexOf("880") === 0) phone = "0" + phone.slice(3);
  if (phone.length === 10 && phone.charAt(0) === "1") phone = "0" + phone;
  return phone;
}

function isPhoneRegistered_(sheet, phone) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;

  return sheet.getRange(2, 10, lastRow - 1, 1).getValues().some(function (row) {
    return normalizePhone_(row[0]) === phone;
  });
}

function createJsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function calculatePaymentTotal_(payMethod, guestCount) {
  var baseFee = REGISTRATION_FEE + guestCount * EXTRA_GUEST_FEE;
  var paymentFee;

  if (payMethod === "বিকাশ (bKash)") {
    paymentFee = guestCount > 0
      ? Math.round(baseFee * BKASH_GUEST_PAYMENT_RATE)
      : BKASH_FIXED_PAYMENT_FEE;
  } else if (payMethod === "নগদ (Nagad)") {
    paymentFee = guestCount > 0
      ? Math.round(baseFee * NAGAD_GUEST_PAYMENT_RATE)
      : NAGAD_FIXED_PAYMENT_FEE;
  } else {
    return null;
  }

  return {
    baseFee: baseFee,
    paymentFee: paymentFee,
    totalFee: baseFee + paymentFee
  };
}

function isAdminAuthorized_(token) {
  if (!token) return false;
  return CacheService.getScriptCache().get("admin_session_" + token) === "authorized";
}

function createStudentFromRow_(row, columns) {
  var phone = normalizePhone_(row[9]);

  var guests = parseGuests_(row[columns["অতিরিক্ত অতিথিদের নাম"] - 1]);
  return {
    timestamp: (row[0] || "").toString(),
    name: (row[2] || "").toString(),
    gender: (row[columns["লিঙ্গ"] - 1] || "").toString(),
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
    totalFee: Number(row[columns["মোট ফি"] - 1]) || REGISTRATION_FEE
  };
}

function getStudentList_(sheet, columns) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var rows = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
  var studentList = [];
  rows.forEach(function (row) {
    if (row[2] || row[9]) {
      studentList.push(createStudentFromRow_(row, columns));
    }
  });
  return studentList;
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
      var cachedRegistrations = registrationCache.get("registration_list_cache_v3");
      if (cachedRegistrations && !data.nocache) return createJsonResponse_(JSON.parse(cachedRegistrations));

      var registrations = getStudentList_(sheet, columns);
      registrationCache.put("registration_list_cache_v3", JSON.stringify(registrations), 120);
      return createJsonResponse_(registrations);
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
      var searchPhone = normalizePhone_(data.phone);
      var searchName = (data.name || "").toString().trim();

      for (var i = 1; i < rows.length; i++) {
        var rowPhone = normalizePhone_(rows[i][9]);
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
      CacheService.getScriptCache().remove("registration_list_cache_v2");
      CacheService.getScriptCache().remove("registration_list_cache_v3");
      return createJsonResponse_({ status: "success", message: "স্ট্যাটাস আপডেট হয়েছে।" });
    }

    var guestInputs = data.guests === undefined ? [] : data.guests;
    if (!Array.isArray(guestInputs)) {
      return createJsonResponse_({ status: "error", message: "অতিরিক্ত অতিথিদের নামের তথ্য সঠিক নয়।" });
    }
    var gender = (data.gender || "").toString().trim();
    if (["পুরুষ", "মহিলা"].indexOf(gender) === -1) {
      return createJsonResponse_({ status: "error", message: "লিঙ্গ সঠিকভাবে নির্বাচন করুন।" });
    }
    var guests = guestInputs.map(function (guest) {
      return (guest || "").toString().trim();
    });
    if (guests.some(function (guest) { return !guest; })) {
      return createJsonResponse_({ status: "error", message: "প্রত্যেক অতিরিক্ত অতিথির নাম লিখুন।" });
    }

    var formattedPhone = normalizePhone_(data.phone);
    if (!/^01\d{9}$/.test(formattedPhone)) {
      return createJsonResponse_({ status: "error", message: "সঠিক ১১ সংখ্যার মোবাইল নম্বর দিন।" });
    }
    if (isPhoneRegistered_(sheet, formattedPhone)) {
      return createJsonResponse_({
        status: "error",
        message: "এই মোবাইল নম্বর দিয়ে ইতিপূর্বে আবেদন করা হয়েছে। প্রতিটি মোবাইল নম্বর দিয়ে একবারই আবেদন করা যাবে।"
      });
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

    var payment = calculatePaymentTotal_(data.payMethod, guests.length);
    if (!payment) {
      return createJsonResponse_({ status: "error", message: "পেমেন্ট মাধ্যম সঠিক নয়।" });
    }
    var totalFee = payment.totalFee;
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
    newRow[columns["লিঙ্গ"] - 1] = gender;
    newRow[columns["অতিরিক্ত অতিথিদের নাম"] - 1] = JSON.stringify(guests);
    newRow[columns["অতিরিক্ত অতিথির সংখ্যা"] - 1] = guests.length;
    newRow[columns["মোট ফি"] - 1] = totalFee;

    sheet.appendRow(newRow);
    CacheService.getScriptCache().remove("registration_list_cache_v2");
    CacheService.getScriptCache().remove("registration_list_cache_v3");

    return createJsonResponse_({
      status: "success",
      message: "রেজিস্ট্রেশন ও পেমেন্ট তথ্য সফলভাবে জমা হয়েছে। মূল ফি: " +
        payment.baseFee + " টাকা, পেমেন্ট খরচ: " + payment.paymentFee +
        " টাকা, মোট পরিশোধ: " + totalFee + " টাকা।"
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

    if (e && e.parameter && e.parameter.checkPhone) {
      var checkPhone = normalizePhone_(e.parameter.checkPhone);
      if (!/^01\d{9}$/.test(checkPhone)) {
        return createJsonResponse_({ status: "error", message: "সঠিক ১১ সংখ্যার মোবাইল নম্বর দিন।" });
      }
      return createJsonResponse_({
        status: "success",
        isDuplicate: isPhoneRegistered_(sheet, checkPhone)
      });
    }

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
      var lookupPhone = normalizePhone_(e.parameter.lookupPhone);
      var lookupLastRow = sheet.getLastRow();
      if (lookupLastRow <= 1) return createJsonResponse_({ student: null });

      var lookupRows = sheet.getRange(2, 1, lookupLastRow - 1, sheet.getLastColumn()).getValues();
      for (var i = 0; i < lookupRows.length; i++) {
        var storedPhone = normalizePhone_(lookupRows[i][9]);
        if (storedPhone === lookupPhone) {
          return createJsonResponse_({
            student: createStudentFromRow_(lookupRows[i], columns)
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
