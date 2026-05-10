/**
 * PennyWise - Google Apps Script Backend
 * 
 * Deploy as Web App:
 *   - Execute as: Me
 *   - Who has access: Anyone
 * 
 * Sheets expected:
 *   1. Transactions
 *   2. Savings_Goals
 *   3. Social_Ledger
 *   4. user_profile
 *   5. Master_Categories
 */

// ─── CONFIG ────────────────────────────────────────────────────────────────────
const SPREADSHEET_ID = ''; // <-- Paste your Google Sheets ID here after uploading Pennywise.xlsx

function getSpreadsheet() {
  if (SPREADSHEET_ID) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

// ─── UTILITIES ─────────────────────────────────────────────────────────────────

/**
 * Convert a sheet to an array of objects using the header row as keys
 */
function sheetToObjects(sheetName) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  
  const headers = data[0];
  const rows = [];
  
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    for (let j = 0; j < headers.length; j++) {
      let val = data[i][j];
      // Convert Date objects to ISO strings
      if (val instanceof Date) {
        val = val.toISOString();
      }
      obj[headers[j]] = val;
    }
    rows.push(obj);
  }
  return rows;
}

/**
 * Generate a unique ID with a prefix
 */
function generateId(prefix) {
  const ss = getSpreadsheet();
  const sheetMap = {
    'TXN': 'Transactions',
    'SAV': 'Savings_Goals',
    'SOC': 'Social_Ledger'
  };
  const sheet = ss.getSheetByName(sheetMap[prefix]);
  const lastRow = sheet.getLastRow();
  const num = String(lastRow).padStart(3, '0');
  return prefix + '-' + num;
}

/**
 * Format a number as Rupiah string
 */
function formatRupiah(num) {
  return 'Rp ' + Number(num).toLocaleString('id-ID');
}

/**
 * Create a JSON response with CORS headers
 */
function createJsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Convert Excel serial date to JS Date
 */
function parseDate(val) {
  if (val instanceof Date) return val;
  if (typeof val === 'string' && val) return new Date(val);
  return new Date();
}

// ─── GET HANDLERS ──────────────────────────────────────────────────────────────

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : 'getDashboard';
  
  try {
    switch (action) {
      case 'getDashboard':
        return createJsonResponse({ success: true, data: getDashboardData() });
      case 'getTransactions':
        return createJsonResponse({ success: true, data: getTransactions() });
      case 'getSavingsGoals':
        return createJsonResponse({ success: true, data: getSavingsGoals() });
      case 'getSocialLedger':
        return createJsonResponse({ success: true, data: getSocialLedger() });
      case 'getUserProfile':
        return createJsonResponse({ success: true, data: getUserProfile() });
      case 'getCategories':
        return createJsonResponse({ success: true, data: getCategories() });
      default:
        return createJsonResponse({ success: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return createJsonResponse({ success: false, error: err.message });
  }
}

/**
 * Get all transactions, sorted by date descending
 */
function getTransactions() {
  const rows = sheetToObjects('Transactions');
  // Sort by date descending (newest first)
  rows.sort(function(a, b) {
    return new Date(b.date) - new Date(a.date);
  });
  return rows;
}

/**
 * Get all savings goals with computed current_saved from Transactions
 */
function getSavingsGoals() {
  const goals = sheetToObjects('Savings_Goals');
  const txns = sheetToObjects('Transactions');
  
  goals.forEach(function(goal) {
    // Sum amounts from transactions linked to this goal
    let saved = 0;
    txns.forEach(function(txn) {
      if (txn.linked_goal_id === goal.id) {
        saved += Number(txn.amount) || 0;
      }
    });
    goal.current_saved = saved;
    goal.percentage = goal.target_amount > 0 
      ? Math.round((saved / goal.target_amount) * 100) 
      : 0;
  });
  
  return goals;
}

/**
 * Get social ledger entries
 */
function getSocialLedger() {
  const entries = sheetToObjects('Social_Ledger');
  const txns = sheetToObjects('Transactions');
  
  entries.forEach(function(entry) {
    // Sum amounts paid from transactions linked to this social entry
    let paid = 0;
    txns.forEach(function(txn) {
      if (txn.linked_social_id === entry.id) {
        paid += Number(txn.amount) || 0;
      }
    });
    entry.amount_paid = paid;
    entry.remaining = Number(entry.amount) - paid;
  });
  
  // Split into receivables and payables
  const receivables = entries.filter(function(e) { return e.entry_type === 'Receivable'; });
  const payables = entries.filter(function(e) { return e.entry_type === 'Payable'; });
  
  const totalReceivable = receivables.reduce(function(sum, e) { return sum + (Number(e.amount) - e.amount_paid); }, 0);
  const totalPayable = payables.reduce(function(sum, e) { return sum + (Number(e.amount) - e.amount_paid); }, 0);
  
  return {
    receivables: receivables,
    payables: payables,
    totalReceivable: totalReceivable,
    totalPayable: totalPayable,
    all: entries
  };
}

/**
 * Get user profile
 */
function getUserProfile() {
  const rows = sheetToObjects('user_profile');
  return rows.length > 0 ? rows[0] : null;
}

/**
 * Get master categories
 */
function getCategories() {
  return sheetToObjects('Master_Categories');
}

/**
 * Get aggregated dashboard data
 */
function getDashboardData() {
  const txns = getTransactions();
  const goals = getSavingsGoals();
  const social = getSocialLedger();
  const profile = getUserProfile();
  const categories = getCategories();
  
  // Calculate total balance (Income - Expense)
  let totalIncome = 0;
  let totalExpense = 0;
  txns.forEach(function(txn) {
    const amt = Number(txn.amount) || 0;
    if (txn.type === 'Income') {
      totalIncome += amt;
    } else if (txn.type === 'Expense') {
      totalExpense += amt;
    }
  });
  const balance = totalIncome - totalExpense;
  
  // Recent transactions (last 5)
  const recentTxns = txns.slice(0, 5);
  
  // Top savings goal
  const activeGoals = goals.filter(function(g) { return g.status === 'Active'; });
  const topGoal = activeGoals.length > 0 ? activeGoals[0] : null;
  
  return {
    profile: profile,
    balance: balance,
    totalIncome: totalIncome,
    totalExpense: totalExpense,
    recentTransactions: recentTxns,
    topSavingsGoal: topGoal,
    savingsGoals: goals,
    social: social,
    categories: categories
  };
}

// ─── POST HANDLERS ─────────────────────────────────────────────────────────────

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;
    
    switch (action) {
      case 'addTransaction':
        return createJsonResponse({ success: true, data: addTransaction(body.data) });
      case 'addSocialEntry':
        return createJsonResponse({ success: true, data: addSocialEntry(body.data) });
      case 'updateStatus':
        return createJsonResponse({ success: true, data: updateStatus(body.data) });
      default:
        return createJsonResponse({ success: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return createJsonResponse({ success: false, error: err.message });
  }
}

/**
 * Add a new transaction
 * Expected data: { type, amount, merchant_name, category, note, date, time, linked_goal_id, linked_social_id }
 */
function addTransaction(data) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Transactions');
  const id = generateId('TXN');
  const now = new Date();
  
  const dateVal = data.date ? new Date(data.date) : now;
  const timeVal = data.time || Utilities.formatDate(now, Session.getScriptTimeZone(), 'HH:mm');
  
  const row = [
    id,
    dateVal,
    timeVal,
    data.type || 'Expense',
    Number(data.amount) || 0,
    data.merchant_name || '',
    data.category || '',
    data.note || '',
    data.status || 'Paid',
    data.linked_goal_id || '',
    data.linked_social_id || '',
    now
  ];
  
  sheet.appendRow(row);
  
  return { id: id, message: 'Transaction added successfully' };
}

/**
 * Add a new social ledger entry
 * Expected data: { entry_type, person_name, person_initials, person_color, amount, purpose, date_incurred, note }
 */
function addSocialEntry(data) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName('Social_Ledger');
  const id = generateId('SOC');
  
  const dateVal = data.date_incurred ? new Date(data.date_incurred) : new Date();
  
  const row = [
    id,
    data.entry_type || 'Receivable',
    data.person_name || '',
    data.person_initials || '',
    data.person_color || 'gray-100',
    Number(data.amount) || 0,
    data.purpose || '',
    dateVal,
    data.note || '',
    'Unpaid',
    0  // amount_paid starts at 0
  ];
  
  sheet.appendRow(row);
  
  return { id: id, message: 'Social entry added successfully' };
}

/**
 * Update the status of a transaction or social entry
 * Expected data: { sheet, id, status }
 */
function updateStatus(data) {
  const ss = getSpreadsheet();
  const sheet = ss.getSheetByName(data.sheet);
  if (!sheet) throw new Error('Sheet not found: ' + data.sheet);
  
  const dataRange = sheet.getDataRange().getValues();
  const headers = dataRange[0];
  const idCol = headers.indexOf('id');
  const statusCol = headers.indexOf('status');
  
  if (idCol === -1 || statusCol === -1) throw new Error('Required columns not found');
  
  for (let i = 1; i < dataRange.length; i++) {
    if (dataRange[i][idCol] === data.id) {
      sheet.getRange(i + 1, statusCol + 1).setValue(data.status);
      return { message: 'Status updated to ' + data.status };
    }
  }
  
  throw new Error('Entry not found: ' + data.id);
}

// ─── TEST FUNCTION ─────────────────────────────────────────────────────────────

/**
 * Test function - run this in the Apps Script editor to verify setup
 */
function testSetup() {
  const ss = getSpreadsheet();
  const sheets = ss.getSheets();
  Logger.log('Found ' + sheets.length + ' sheets:');
  sheets.forEach(function(s) {
    Logger.log('  - ' + s.getName() + ' (' + s.getLastRow() + ' rows)');
  });
  
  const dashboard = getDashboardData();
  Logger.log('Dashboard data:');
  Logger.log('  Balance: ' + formatRupiah(dashboard.balance));
  Logger.log('  Transactions: ' + dashboard.recentTransactions.length);
  Logger.log('  Savings Goals: ' + dashboard.savingsGoals.length);
  Logger.log('  Receivables: ' + dashboard.social.receivables.length);
  Logger.log('  Payables: ' + dashboard.social.payables.length);
}
