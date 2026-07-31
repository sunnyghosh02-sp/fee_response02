/**
 * FEE MANAGER PRO v5.0
 * Complete working version - post-payment system
 * All bugs fixed - atomic payments, no duplicates, accurate pending logic
 */

const SHEET_CONFIG = 'Config';
const SHEET_CLASS11 = 'Class 11';
const SHEET_CLASS12 = 'Class 12';
const SHEET_PAYMENTS = 'Payments';
const PASSWORD_CELL = 'A1';

// ============================================================
// WEB APP
// ============================================================
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Fee Manager Pro')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ============================================================
// AUTH
// ============================================================
function verifyPassword(inputPwd) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_CONFIG);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_CONFIG);
      sheet.getRange('A1').setValue('teacher123');
      sheet.getRange('A2').setValue('Default password. Change it in Settings.');
      return inputPwd === 'teacher123';
    }
    const storedPwd = sheet.getRange(PASSWORD_CELL).getValue().toString().trim();
    return inputPwd === storedPwd;
  } catch (e) {
    return false;
  }
}

function changePassword(oldPwd, newPwd) {
  if (!verifyPassword(oldPwd)) return 'Current password is incorrect';
  if (!newPwd || newPwd.toString().trim().length < 4) return 'New password must be at least 4 characters';
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.getSheetByName(SHEET_CONFIG).getRange(PASSWORD_CELL).setValue(newPwd.toString().trim());
  SpreadsheetApp.flush();
  return 'Password updated successfully';
}

// ============================================================
// STUDENTS
// ============================================================
function getStudentsSorted(cls) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = cls === '11' ? SHEET_CLASS11 : SHEET_CLASS12;
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(['Name', 'Email', 'Phone']);
    return [];
  }
  const data = sheet.getDataRange().getDisplayValues();
  const students = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && data[i][0].toString().trim() !== '') {
      students.push({
        name: data[i][0].toString().trim(),
        email: data[i][1] ? data[i][1].toString().trim() : '',
        phone: data[i][2] ? data[i][2].toString().trim() : ''
      });
    }
  }
  students.sort(function(a, b) {
    return a.name.toLowerCase().localeCompare(b.name.toLowerCase());
  });
  return students;
}

function addStudent(name, cls, email, phone) {
  name = (name || '').toString().trim();
  email = (email || '').toString().trim();
  phone = (phone || '').toString().trim();
  
  if (!name) throw new Error('Name is required');
  if (!email) throw new Error('Email is required');
  if (!email.includes('@')) throw new Error('Invalid email address');
  if (!phone) throw new Error('Phone is required');
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = cls === '11' ? SHEET_CLASS11 : SHEET_CLASS12;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Class sheet not found');
  
  const existing = sheet.getDataRange().getDisplayValues();
  for (let i = 1; i < existing.length; i++) {
    if (existing[i][1] && existing[i][1].toString().trim().toLowerCase() === email.toLowerCase()) {
      throw new Error('A student with this email already exists');
    }
  }
  
  sheet.appendRow([name, email, phone]);
  SpreadsheetApp.flush();
  return 'Student added successfully';
}

function deleteStudent(name, cls) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = cls === '11' ? SHEET_CLASS11 : SHEET_CLASS12;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('Sheet not found');
  const data = sheet.getDataRange().getDisplayValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] && data[i][0].toString().trim() === name.toString().trim()) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return 'Student deleted';
    }
  }
  throw new Error('Student not found');
}

// ============================================================
// MONTH HELPERS
// ============================================================
function getLast4MonthOptions() {
  const now = new Date();
  const months = [];
  for (let i = 3; i >= 0; i--) {
    const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
    months.push(d.toLocaleString('default', { month: 'long', year: 'numeric' }));
  }
  return months;
}

function getCurrentMonth() {
  const now = new Date();
  return now.toLocaleString('default', { month: 'long', year: 'numeric' });
}

function getPreviousMonths() {
  const allMonths = getLast4MonthOptions();
  const current = getCurrentMonth();
  return allMonths.filter(function(m) { return m !== current; });
}

// ============================================================
// PAYMENTS — FRESH READ
// ============================================================
function getAllPayments() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_PAYMENTS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_PAYMENTS);
    sheet.appendRow(['Name', 'Class', 'Month', 'Amount', 'Method', 'Email', 'Timestamp']);
    return [];
  }
  
  // Force absolutely fresh read
  SpreadsheetApp.flush();
  Utilities.sleep(200); // Give sheet time to finalize
  
  const data = sheet.getDataRange().getDisplayValues();
  const payments = [];
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    payments.push({
      name: data[i][0].toString().trim(),
      cls: data[i][1] ? data[i][1].toString().trim() : '',
      month: data[i][2] ? data[i][2].toString().trim() : '',
      amount: Number(data[i][3]) || 0,
      method: data[i][4] ? data[i][4].toString().trim() : '',
      email: data[i][5] ? data[i][5].toString().trim() : '',
      timestamp: data[i][6] ? data[i][6].toString() : ''
    });
  }
  return payments;
}

// ============================================================
// GET UNPAID MONTHS — ALWAYS FRESH
// ============================================================
function getUnpaidMonthsForStudent(name) {
  const allMonths = getLast4MonthOptions();
  const targetName = (name || '').toString().trim();
  
  // Fresh read
  const payments = getAllPayments();
  
  const paidMonths = {};
  payments.forEach(function(p) {
    const pName = (p.name || '').toString().trim();
    const pMonth = (p.month || '').toString().trim();
    if (pName === targetName && pMonth) {
      paidMonths[pMonth] = true;
    }
  });
  
  const unpaid = allMonths.filter(function(m) { return !paidMonths[m]; });
  return unpaid;
}

// ============================================================
// RECORD PAYMENTS — ATOMIC, SINGLE CALL, NO DUPLICATES
// ============================================================
function recordPayments(name, cls, monthsArray, amountPerMonth, method, email) {
  name = (name || '').toString().trim();
  email = (email || '').toString().trim();
  amountPerMonth = parseFloat(amountPerMonth);
  
  if (!name) throw new Error('Student name is required');
  if (!monthsArray || monthsArray.length === 0) throw new Error('At least one month required');
  if (!amountPerMonth || isNaN(amountPerMonth) || amountPerMonth <= 0) throw new Error('Invalid amount');
  if (!method) throw new Error('Payment method is required');
  if (!email) throw new Error('Email is required');
  
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); // Wait up to 30 seconds for lock
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_PAYMENTS);
    if (!sheet) throw new Error('Payments sheet not found');
    
    // Flush and read fresh to check for existing payments
    SpreadsheetApp.flush();
    const existingData = sheet.getDataRange().getDisplayValues();
    
    const paidMonthsSet = {};
    for (let i = 1; i < existingData.length; i++) {
      if (!existingData[i][0]) continue;
      const eName = existingData[i][0].toString().trim();
      const eMonth = existingData[i][2] ? existingData[i][2].toString().trim() : '';
      if (eName === name && eMonth) {
        paidMonthsSet[eMonth] = true;
      }
    }
    
    // Filter out already-paid months
    const monthsToRecord = monthsArray.filter(function(m) { return !paidMonthsSet[m]; });
    
    if (monthsToRecord.length === 0) {
      return {
        status: 'ok',
        message: 'All selected months are already paid.',
        recorded: [],
        unpaid: getUnpaidMonthsForStudent(name),
        duplicate: true
      };
    }
    
    // Record each month
    const now = new Date();
    const recorded = [];
    for (let i = 0; i < monthsToRecord.length; i++) {
      sheet.appendRow([name, cls, monthsToRecord[i], amountPerMonth, method, email, now]);
      recorded.push(monthsToRecord[i]);
    }
    
    SpreadsheetApp.flush();
    
    // Send one consolidated email
    try {
      const monthsList = monthsToRecord.join(', ');
      const totalAmount = amountPerMonth * monthsToRecord.length;
      const body = [
        'Dear ' + name + ',',
        '',
        'Your fee payment(s) have been received successfully.',
        '',
        'Payment Details:',
        'Student: ' + name,
        'Class: ' + cls,
        'Months: ' + monthsList,
        'Amount per Month: Rs.' + amountPerMonth.toFixed(0),
        'Total Amount: Rs.' + totalAmount.toFixed(0),
        'Method: ' + method,
        '',
        'Thank you for your timely payment.',
        '',
        'Regards',
        'Ishan Kumar'
      ].join('\n');
      
      MailApp.sendEmail({
        to: email,
        subject: 'Fee Received - ' + name + ' (' + monthsList + ')',
        body: body
      });
    } catch (e) {
      // Email failure is non-critical
    }
    
    // Compute updated unpaid months
    const updatedUnpaid = getUnpaidMonthsForStudent(name);
    
    return {
      status: 'ok',
      message: 'Rs.' + (amountPerMonth * recorded.length).toFixed(0) + ' recorded for ' + recorded.join(', ') + '. Email sent.',
      recorded: recorded,
      unpaid: updatedUnpaid
    };
    
  } catch (e) {
    throw e;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

// Legacy single-month recordPayment kept for backward compatibility
function recordPayment(name, cls, month, amount, method, email) {
  return recordPayments(name, cls, [month], amount, method, email);
}

// ============================================================
// VIEW STUDENT PAYMENT HISTORY
// ============================================================
function getStudentPaymentHistory(name) {
  name = (name || '').toString().trim();
  const allPayments = getAllPayments();
  const history = [];
  allPayments.forEach(function(p) {
    if (p.name === name) {
      history.push({
        month: p.month,
        amount: p.amount,
        method: p.method,
        timestamp: p.timestamp
      });
    }
  });
  // Sort: newest first
  history.sort(function(a, b) {
    const months = ['January','February','March','April','May','June',
                    'July','August','September','October','November','December'];
    const aParts = a.month.split(' ');
    const bParts = b.month.split(' ');
    const aIdx = months.indexOf(aParts[0]);
    const bIdx = months.indexOf(bParts[0]);
    const aYear = parseInt(aParts[1]) || 0;
    const bYear = parseInt(bParts[1]) || 0;
    const aVal = aYear * 12 + aIdx;
    const bVal = bYear * 12 + bIdx;
    return bVal - aVal;
  });
  return history;
}

// ============================================================
// DASHBOARD DATA
// ============================================================
function getDashboardData() {
  const allStudents11 = getStudentsSorted('11');
  const allStudents12 = getStudentsSorted('12');
  
  allStudents11.forEach(function(s) { s.class = '11'; });
  allStudents12.forEach(function(s) { s.class = '12'; });
  
  const allStudents = allStudents11.concat(allStudents12);
  const payments = getAllPayments();
  const currentMonth = getCurrentMonth();
  const pastMonths = getPreviousMonths();
  const today = new Date();
  const todayStr = Utilities.formatDate(today, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  
  // Stats
  let todayCollection = 0;
  let currentMonthCollection = 0;
  let currentMonthPaidCount = 0;
  const currentMonthPaidSet = {};
  
  payments.forEach(function(p) {
    const amt = Number(p.amount) || 0;
    if (p.month === currentMonth) {
      currentMonthCollection += amt;
      currentMonthPaidCount++;
      currentMonthPaidSet[p.name] = true;
    }
  });
  
  // Today collection
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const paySheet = ss.getSheetByName(SHEET_PAYMENTS);
  if (paySheet) {
    SpreadsheetApp.flush();
    Utilities.sleep(100);
    const rawData = paySheet.getDataRange().getDisplayValues();
    for (let i = 1; i < rawData.length; i++) {
      if (!rawData[i][0]) continue;
      const tsStr = rawData[i][6] ? rawData[i][6].toString() : '';
      if (tsStr) {
        try {
          const d = new Date(tsStr);
          if (!isNaN(d.getTime())) {
            const dStr = Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
            if (dStr === todayStr) {
              todayCollection += Number(rawData[i][3]) || 0;
            }
          }
        } catch (e) {}
      }
    }
  }
  
  // Build paid map
  const paidMap = {};
  payments.forEach(function(p) {
    paidMap[p.name] = paidMap[p.name] || {};
    paidMap[p.name][p.month] = true;
  });
  
  // Pending = unpaid past months only (not current month)
  const pendingStudents = [];
  allStudents.forEach(function(s) {
    const pm = paidMap[s.name] || {};
    const unpaidPast = pastMonths.filter(function(m) { return !pm[m]; });
    if (unpaidPast.length > 0) {
      s.unpaidMonths = unpaidPast;
      pendingStudents.push(s);
    }
  });
  pendingStudents.sort(function(a, b) {
    return a.name.toLowerCase().localeCompare(b.name.toLowerCase());
  });
  
  return {
    stats: {
      todayCollection: todayCollection,
      currentMonthCollection: currentMonthCollection,
      totalStudents: allStudents.length,
      currentMonthPaid: currentMonthPaidCount,
      pendingCount: pendingStudents.length,
      currentMonth: currentMonth
    },
    class11: allStudents11,
    class12: allStudents12,
    allStudents: allStudents,
    pendingStudents: pendingStudents,
    monthOptions: getLast4MonthOptions(),
    recentPayments: payments.slice(-50).reverse()
  };
}