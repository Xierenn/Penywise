/**
 * PennyWise API Client
 * Shared module for all HTML pages to communicate with the Apps Script backend.
 * 
 * SETUP: Replace SCRIPT_URL with your deployed Apps Script Web App URL.
 */

const SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbxbUgc3Myt2PicFvoFWkZW1lCzu2jgoJguill99bktjZOsctnzf3NFqMCkK9LQqqAIG/exec';
// Example: 'https://script.google.com/macros/s/AKfycbx.../exec'

// ─── CURRENCY FORMATTER ────────────────────────────────────────────────────────

function formatRupiah(number) {
  if (number === null || number === undefined || isNaN(number)) return 'Rp 0';
  const num = Math.abs(Number(number));
  const formatted = num.toLocaleString('id-ID', { maximumFractionDigits: 0 });
  return 'Rp ' + formatted;
}

function formatRupiahCompact(number) {
  const num = Math.abs(Number(number));
  if (num >= 1000000000) {
    return 'Rp ' + (num / 1000000000).toFixed(1).replace('.', ',') + ' M';
  }
  if (num >= 1000000) {
    const jt = num / 1000000;
    return 'Rp ' + (jt % 1 === 0 ? jt : jt.toFixed(1).replace('.', ',')) + ' jt';
  }
  return formatRupiah(num);
}

function formatRupiahSigned(number) {
  const num = Number(number);
  const prefix = num >= 0 ? '+' : '-';
  return prefix + formatRupiah(Math.abs(num));
}

// ─── DATE FORMATTER ────────────────────────────────────────────────────────────

function formatDate(dateStr) {
  if (!dateStr) return '';
  const d = new Date(dateStr);
  if (isNaN(d.getTime())) return dateStr;
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  return months[d.getMonth()] + ' ' + d.getDate() + ', ' + d.getFullYear();
}

function formatTime(timeVal) {
  if (!timeVal) return '';
  if (typeof timeVal === 'string' && timeVal.includes(':')) return timeVal;
  // Handle decimal time from Excel (0.395833... = 09:30)
  const totalMinutes = Math.round(Number(timeVal) * 24 * 60);
  const hours = Math.floor(totalMinutes / 60);
  const minutes = totalMinutes % 60;
  const ampm = hours >= 12 ? 'PM' : 'AM';
  const h12 = hours % 12 || 12;
  return String(h12).padStart(2, '0') + ':' + String(minutes).padStart(2, '0') + ' ' + ampm;
}

function isToday(dateStr) {
  const d = new Date(dateStr);
  const today = new Date();
  return d.toDateString() === today.toDateString();
}

function isYesterday(dateStr) {
  const d = new Date(dateStr);
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  return d.toDateString() === yesterday.toDateString();
}

function getDateLabel(dateStr) {
  if (isToday(dateStr)) return 'TODAY';
  if (isYesterday(dateStr)) return 'YESTERDAY';
  return formatDate(dateStr).toUpperCase();
}

// ─── API CLIENT ────────────────────────────────────────────────────────────────

const PennyWiseAPI = {

  async get(action) {
    try {
      const url = SCRIPT_URL + '?action=' + encodeURIComponent(action);
      const response = await fetch(url);
      const result = await response.json();
      if (!result.success) throw new Error(result.error || 'API error');
      return result.data;
    } catch (err) {
      console.error('API GET error (' + action + '):', err);
      throw err;
    }
  },

  async post(action, data) {
    try {
      const response = await fetch(SCRIPT_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({ action: action, data: data })
      });
      const result = await response.json();
      if (!result.success) throw new Error(result.error || 'API error');
      return result.data;
    } catch (err) {
      console.error('API POST error (' + action + '):', err);
      throw err;
    }
  },

  getDashboard() { return this.get('getDashboard'); },
  getTransactions() { return this.get('getTransactions'); },
  getSavingsGoals() { return this.get('getSavingsGoals'); },
  getSocialLedger() { return this.get('getSocialLedger'); },
  getUserProfile() { return this.get('getUserProfile'); },
  getCategories() { return this.get('getCategories'); },

  addTransaction(data) { return this.post('addTransaction', data); },
  addSocialEntry(data) { return this.post('addSocialEntry', data); },
  updateStatus(data) { return this.post('updateStatus', data); },
};

// ─── CATEGORY HELPERS ──────────────────────────────────────────────────────────

const CATEGORY_ICONS = {
  'Food': 'lucide:coffee',
  'Transport': 'lucide:bus',
  'Income': 'lucide:arrow-down-left',
  'Subscriptions': 'lucide:clapperboard',
  'Shopping': 'lucide:shopping-bag',
  'Social': 'lucide:hand-metal',
  'Study': 'lucide:book-open',
  'Gaming': 'lucide:gamepad-2',
  'Other': 'lucide:more-horizontal'
};

const CATEGORY_COLORS = {
  'Food': { bg: 'bg-rose-50', text: 'text-rose-500' },
  'Transport': { bg: 'bg-gray-50', text: 'text-gray-600' },
  'Income': { bg: 'bg-emerald-50', text: 'text-emerald-600' },
  'Subscriptions': { bg: 'bg-gray-50', text: 'text-gray-600' },
  'Shopping': { bg: 'bg-rose-50', text: 'text-rose-500' },
  'Social': { bg: 'bg-emerald-50', text: 'text-emerald-600' },
  'Study': { bg: 'bg-blue-50', text: 'text-blue-600' },
  'Gaming': { bg: 'bg-indigo-50', text: 'text-indigo-600' },
  'Other': { bg: 'bg-gray-50', text: 'text-gray-600' }
};

function getCategoryIcon(category) {
  return CATEGORY_ICONS[category] || 'lucide:circle';
}

function getCategoryColors(category, type) {
  if (type === 'Income') return { bg: 'bg-emerald-50', text: 'text-emerald-600' };
  return CATEGORY_COLORS[category] || { bg: 'bg-gray-50', text: 'text-gray-600' };
}

// ─── LOADING SKELETON ──────────────────────────────────────────────────────────

function showLoading(containerId) {
  const el = document.getElementById(containerId);
  if (!el) return;
  el.innerHTML = `
    <div class="animate-pulse space-y-4 p-4">
      <div class="h-4 bg-gray-200 rounded w-3/4"></div>
      <div class="h-4 bg-gray-200 rounded w-1/2"></div>
      <div class="h-4 bg-gray-200 rounded w-5/6"></div>
    </div>
  `;
}

function showError(containerId, message) {
  const el = document.getElementById(containerId);
  if (!el) return;
  el.innerHTML = `
    <div class="p-6 text-center">
      <iconify-icon icon="lucide:alert-circle" class="text-3xl text-rose-400 mb-2"></iconify-icon>
      <p class="text-gray-500 text-sm">${message}</p>
      <button onclick="location.reload()" class="mt-3 text-sm font-bold text-black hover:underline">Retry</button>
    </div>
  `;
}

// ─── CHECK API CONNECTION ──────────────────────────────────────────────────────

function isAPIConfigured() {
  return SCRIPT_URL && SCRIPT_URL !== 'YOUR_APPS_SCRIPT_DEPLOY_URL_HERE';
}
