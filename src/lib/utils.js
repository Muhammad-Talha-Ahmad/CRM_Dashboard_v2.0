export const emptyData = {
  clients: [],
  products: [],
  orders: [],
  payments: [],
  expenses: [],
  followups: [],
};

export const paymentMethods = ['Cash', 'Bank Transfer', 'JazzCash', 'Easypaisa', 'Card', 'Cheque', 'Other'];
export const expenseCategories = ['Product cost', 'Delivery', 'Marketing / Ads', 'Salary', 'Office', 'Software / Tools', 'Commission', 'Refund', 'Other'];
export const orderStatuses = ['Pending', 'Processing', 'Completed', 'Cancelled', 'Renewed'];
export const paymentStatuses = ['Unpaid', 'Partial', 'Paid'];
export const clientStatuses = ['Active', 'Lead', 'VIP', 'Inactive'];
export const followupTypes = ['Renewal', 'Payment', 'Delivery', 'Call', 'WhatsApp', 'Complaint', 'Other'];
export const followupStatuses = ['Open', 'Done', 'Snoozed'];
export const priorities = ['Low', 'Normal', 'High', 'Urgent'];
export const productCategories = ['Main Product', 'Add-on', 'Service', 'Bundle', 'Other'];
export const orderSources = ['Direct', 'Referral', 'WhatsApp', 'Facebook', 'Instagram', 'Website', 'Other'];

export function uid(prefix = 'id') {
  if (globalThis.crypto?.randomUUID) return `${prefix}_${crypto.randomUUID()}`;
  return `${prefix}_${Date.now()}_${Math.random().toString(36).slice(2)}`;
}

export function todayISO() {
  const d = new Date();
  const offset = d.getTimezoneOffset();
  const local = new Date(d.getTime() - offset * 60 * 1000);
  return local.toISOString().slice(0, 10);
}

export function addDays(dateValue, days = 30) {
  const date = toDate(dateValue) || toDate(todayISO());
  date.setDate(date.getDate() + Number(days || 30));
  return toISO(date);
}

export function subtractDays(dateValue, days = 3) {
  const date = toDate(dateValue) || toDate(todayISO());
  date.setDate(date.getDate() - Number(days || 3));
  return toISO(date);
}

export function toDate(value) {
  if (!value) return null;
  const date = new Date(`${String(value).slice(0, 10)}T00:00:00`);
  return Number.isNaN(date.getTime()) ? null : date;
}

export function toISO(date) {
  const offset = date.getTimezoneOffset();
  const local = new Date(date.getTime() - offset * 60 * 1000);
  return local.toISOString().slice(0, 10);
}

export function daysBetween(fromValue, toValue = todayISO()) {
  const from = toDate(fromValue);
  const to = toDate(toValue);
  if (!from || !to) return 0;
  return Math.ceil((from.getTime() - to.getTime()) / (1000 * 60 * 60 * 24));
}

export function toNumber(value) {
  const n = Number(String(value ?? '').replace(/,/g, ''));
  return Number.isFinite(n) ? n : 0;
}

function optionalNumber(value) {
  if (value === '' || value === null || value === undefined) return '';
  return toNumber(value);
}

export function normalizeData(input = {}) {
  const data = { ...emptyData, ...input };

  data.clients = Array.isArray(data.clients) ? data.clients.map((c) => ({
    id: c.id || uid('client'),
    name: c.name || '',
    phone: c.phone || '',
    email: c.email || '',
    address: c.address || '',
    city: c.city || '',
    source: c.source || '',
    tags: c.tags || '',
    status: c.status || 'Active',
    notes: c.notes || '',
    createdAt: c.createdAt || '',
    updatedAt: c.updatedAt || '',
  })) : [];

  data.products = Array.isArray(data.products) ? data.products.map((p) => ({
    id: p.id || uid('product'),
    name: p.name || '',
    sku: p.sku || '',
    category: p.category || 'Main Product',
    salePrice: toNumber(p.salePrice),
    costPrice: toNumber(p.costPrice),
    durationDays: toNumber(p.durationDays) || 30,
    stockQty: optionalNumber(p.stockQty),
    lowStockAt: optionalNumber(p.lowStockAt),
    active: String(p.active).toLowerCase() !== 'false',
    notes: p.notes || '',
    createdAt: p.createdAt || '',
    updatedAt: p.updatedAt || '',
  })) : [];

  data.orders = Array.isArray(data.orders) ? data.orders.map((o) => {
    const total = toNumber(o.totalAmount);
    const paid = toNumber(o.paidAmount);
    const remaining = Math.max(total - paid, 0);
    return {
      id: o.id || uid('order'),
      clientId: o.clientId || '',
      productId: o.productId || '',
      productName: o.productName || '',
      quantity: toNumber(o.quantity) || 1,
      deliveryDate: o.deliveryDate || todayISO(),
      expiryDate: o.expiryDate || addDays(o.deliveryDate || todayISO(), 30),
      totalAmount: total,
      costAmount: toNumber(o.costAmount),
      paidAmount: paid,
      remainingAmount: toNumber(o.remainingAmount) || remaining,
      paymentStatus: o.paymentStatus || (paid >= total && total > 0 ? 'Paid' : paid > 0 ? 'Partial' : 'Unpaid'),
      orderStatus: o.orderStatus || 'Pending',
      priority: o.priority || 'Normal',
      source: o.source || '',
      notes: o.notes || '',
      createdAt: o.createdAt || '',
      updatedAt: o.updatedAt || '',
    };
  }) : [];

  data.payments = Array.isArray(data.payments) ? data.payments.map((p) => ({
    id: p.id || uid('payment'),
    orderId: p.orderId || '',
    clientId: p.clientId || '',
    amount: toNumber(p.amount),
    method: p.method || 'Cash',
    paymentDate: p.paymentDate || todayISO(),
    notes: p.notes || '',
    createdAt: p.createdAt || '',
  })) : [];

  data.expenses = Array.isArray(data.expenses) ? data.expenses.map((e) => ({
    id: e.id || uid('expense'),
    title: e.title || '',
    category: e.category || 'Other',
    vendor: e.vendor || '',
    paymentMethod: e.paymentMethod || '',
    amount: toNumber(e.amount),
    expenseDate: e.expenseDate || todayISO(),
    notes: e.notes || '',
    createdAt: e.createdAt || '',
    updatedAt: e.updatedAt || '',
  })) : [];

  data.followups = Array.isArray(data.followups) ? data.followups.map((f) => ({
    id: f.id || uid('followup'),
    clientId: f.clientId || '',
    orderId: f.orderId || '',
    type: f.type || 'Call',
    priority: f.priority || 'Normal',
    dueDate: f.dueDate || todayISO(),
    status: f.status || 'Open',
    notes: f.notes || '',
    result: f.result || '',
    createdAt: f.createdAt || '',
    updatedAt: f.updatedAt || '',
    completedAt: f.completedAt || '',
  })) : [];

  return data;
}

export function buildOrderAmounts(product, quantity = 1, paidAmount = 0) {
  const qty = toNumber(quantity) || 1;
  const totalAmount = toNumber(product?.salePrice) * qty;
  const costAmount = toNumber(product?.costPrice) * qty;
  const paid = toNumber(paidAmount);
  const remainingAmount = Math.max(totalAmount - paid, 0);
  const paymentStatus = paid >= totalAmount && totalAmount > 0 ? 'Paid' : paid > 0 ? 'Partial' : 'Unpaid';
  return { totalAmount, costAmount, paidAmount: paid, remainingAmount, paymentStatus };
}

export function recalcOrderFromPayments(order, payments) {
  const paidAmount = payments.filter((p) => p.orderId === order.id).reduce((sum, p) => sum + toNumber(p.amount), 0);
  const remainingAmount = Math.max(toNumber(order.totalAmount) - paidAmount, 0);
  const paymentStatus = paidAmount >= toNumber(order.totalAmount) && toNumber(order.totalAmount) > 0 ? 'Paid' : paidAmount > 0 ? 'Partial' : 'Unpaid';
  return { ...order, paidAmount, remainingAmount, paymentStatus, updatedAt: new Date().toISOString() };
}

export function getClient(data, clientId) {
  return normalizeData(data).clients.find((client) => client.id === clientId);
}

export function getProduct(data, productId) {
  return normalizeData(data).products.find((product) => product.id === productId);
}

export function getClientName(data, clientId) {
  return getClient(data, clientId)?.name || 'Unknown client';
}

export function getProductName(data, productId, fallback = '') {
  return getProduct(data, productId)?.name || fallback || 'Unknown product';
}

export function formatMoney(value) {
  return new Intl.NumberFormat('en-PK', { style: 'currency', currency: 'PKR', maximumFractionDigits: 0 }).format(toNumber(value));
}

export function formatNumber(value) {
  return new Intl.NumberFormat('en-PK', { maximumFractionDigits: 0 }).format(toNumber(value));
}

export function formatDate(value) {
  if (!value) return '-';
  const date = toDate(value);
  if (!date) return value;
  return new Intl.DateTimeFormat('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }).format(date);
}

export function monthKey(value) {
  if (!value) return todayISO().slice(0, 7);
  return String(value).slice(0, 7);
}

export function monthLabel(key) {
  const [year, month] = String(key || todayISO().slice(0, 7)).split('-');
  const date = new Date(Number(year), Number(month) - 1, 1);
  return new Intl.DateTimeFormat('en-GB', { month: 'long', year: 'numeric' }).format(date);
}

export function uniqueMonths(data) {
  const normalized = normalizeData(data);
  const set = new Set([todayISO().slice(0, 7)]);
  normalized.orders.forEach((order) => set.add(monthKey(order.deliveryDate)));
  normalized.payments.forEach((payment) => set.add(monthKey(payment.paymentDate)));
  normalized.expenses.forEach((expense) => set.add(monthKey(expense.expenseDate)));
  normalized.followups.forEach((followup) => set.add(monthKey(followup.dueDate)));
  return [...set].filter(Boolean).sort().reverse();
}

function inMonth(value, key) {
  return monthKey(value) === key;
}

export function calculateDashboard(data, selectedMonth = todayISO().slice(0, 7)) {
  const normalized = normalizeData(data);
  const orders = normalized.orders.filter((order) => inMonth(order.deliveryDate, selectedMonth));
  const payments = normalized.payments.filter((payment) => inMonth(payment.paymentDate, selectedMonth));
  const expenses = normalized.expenses.filter((expense) => inMonth(expense.expenseDate, selectedMonth));

  const sales = orders.reduce((sum, order) => sum + toNumber(order.totalAmount), 0);
  const income = payments.reduce((sum, payment) => sum + toNumber(payment.amount), 0);
  const costOfOrders = orders.reduce((sum, order) => sum + toNumber(order.costAmount), 0);
  const extraExpenses = expenses.reduce((sum, expense) => sum + toNumber(expense.amount), 0);
  const totalExpenses = costOfOrders + extraExpenses;
  const profit = income - totalExpenses;
  const grossProfit = sales - costOfOrders;
  const margin = income ? (profit / income) * 100 : 0;

  const activeOrders = normalized.orders.filter((order) => !['Renewed', 'Cancelled'].includes(order.orderStatus));
  const pendingAmount = activeOrders.reduce((sum, order) => sum + Math.max(toNumber(order.totalAmount) - toNumber(order.paidAmount), 0), 0);
  const today = toDate(todayISO());
  const soon = toDate(addDays(todayISO(), 7));

  const renewalBase = activeOrders;
  const expiringSoon = renewalBase.filter((order) => {
    const expiry = toDate(order.expiryDate);
    return expiry && expiry >= today && expiry <= soon;
  }).sort((a, b) => String(a.expiryDate).localeCompare(String(b.expiryDate)));

  const expired = renewalBase.filter((order) => {
    const expiry = toDate(order.expiryDate);
    return expiry && expiry < today;
  }).sort((a, b) => String(a.expiryDate).localeCompare(String(b.expiryDate)));

  const openFollowups = normalized.followups.filter((f) => f.status !== 'Done');
  const dueFollowups = openFollowups.filter((f) => {
    const due = toDate(f.dueDate);
    return due && due <= today;
  }).sort((a, b) => String(a.dueDate).localeCompare(String(b.dueDate)));

  const lowStock = normalized.products
    .filter((p) => p.active && isStockTracked(p) && toNumber(p.stockQty) <= toNumber(p.lowStockAt || 0))
    .sort((a, b) => toNumber(a.stockQty) - toNumber(b.stockQty));

  return {
    orders,
    payments,
    expenses,
    sales,
    income,
    costOfOrders,
    extraExpenses,
    totalExpenses,
    profit,
    grossProfit,
    margin,
    pendingAmount,
    pendingOrders: normalized.orders.filter((order) => order.orderStatus === 'Pending').length,
    processingOrders: normalized.orders.filter((order) => order.orderStatus === 'Processing').length,
    completedOrders: normalized.orders.filter((order) => order.orderStatus === 'Completed').length,
    activeClients: normalized.clients.filter((client) => client.status !== 'Inactive').length,
    newClients: normalized.clients.filter((client) => inMonth(client.createdAt || todayISO(), selectedMonth)).length,
    expiringSoon,
    expired,
    dueFollowups,
    openFollowups,
    lowStock,
  };
}

export function monthRange(count = 6, endingMonth = todayISO().slice(0, 7)) {
  const [year, month] = String(endingMonth).split('-').map(Number);
  const result = [];
  for (let i = count - 1; i >= 0; i -= 1) {
    const date = new Date(year, month - 1 - i, 1);
    result.push(`${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}`);
  }
  return result;
}

export function trendData(data, selectedMonth = todayISO().slice(0, 7), count = 6) {
  const normalized = normalizeData(data);
  return monthRange(count, selectedMonth).map((key) => {
    const stats = calculateDashboard(normalized, key);
    return { key, label: monthLabel(key).split(' ')[0], sales: stats.sales, income: stats.income, expenses: stats.totalExpenses, profit: stats.profit };
  });
}

export function productPerformance(data, orders = normalizeData(data).orders) {
  const normalized = normalizeData(data);
  const map = new Map();
  orders.forEach((order) => {
    const name = getProductName(normalized, order.productId, order.productName);
    const current = map.get(name) || { name, qty: 0, sales: 0, cost: 0, profit: 0, orders: 0 };
    current.qty += toNumber(order.quantity);
    current.sales += toNumber(order.totalAmount);
    current.cost += toNumber(order.costAmount);
    current.profit = current.sales - current.cost;
    current.orders += 1;
    map.set(name, current);
  });
  return [...map.values()].sort((a, b) => b.sales - a.sales);
}

export function clientPerformance(data, orders = normalizeData(data).orders) {
  const normalized = normalizeData(data);
  const map = new Map();
  orders.forEach((order) => {
    const client = getClient(normalized, order.clientId);
    const key = client?.id || order.clientId || 'unknown';
    const current = map.get(key) || { id: key, name: client?.name || 'Unknown client', phone: client?.phone || '', orders: 0, sales: 0, paid: 0, due: 0 };
    current.orders += 1;
    current.sales += toNumber(order.totalAmount);
    current.paid += toNumber(order.paidAmount);
    current.due += Math.max(toNumber(order.totalAmount) - toNumber(order.paidAmount), 0);
    map.set(key, current);
  });
  return [...map.values()].sort((a, b) => b.sales - a.sales);
}

export function expenseBreakdown(expenses = []) {
  const map = new Map();
  expenses.forEach((expense) => map.set(expense.category, (map.get(expense.category) || 0) + toNumber(expense.amount)));
  return [...map.entries()].map(([label, value]) => ({ label, value })).sort((a, b) => b.value - a.value);
}

export function paymentMethodBreakdown(payments = []) {
  const map = new Map();
  payments.forEach((payment) => map.set(payment.method, (map.get(payment.method) || 0) + toNumber(payment.amount)));
  return [...map.entries()].map(([label, value]) => ({ label, value })).sort((a, b) => b.value - a.value);
}

export function isStockTracked(product) {
  return product && product.stockQty !== '' && product.stockQty !== null && product.stockQty !== undefined;
}

export function stockTone(product) {
  if (!isStockTracked(product)) return '';
  const stock = toNumber(product.stockQty);
  const low = toNumber(product.lowStockAt || 0);
  if (stock <= 0) return 'bad';
  if (stock <= low) return 'warn';
  return 'good';
}

export function stockLabel(product) {
  if (!isStockTracked(product)) return 'Not tracked';
  const stock = toNumber(product.stockQty);
  const low = toNumber(product.lowStockAt || 0);
  if (stock <= 0) return 'Out of stock';
  if (stock <= low) return 'Low stock';
  return 'In stock';
}

export function whatsappLink(phone, text = '') {
  const digits = String(phone || '').replace(/\D/g, '');
  if (!digits) return '';
  const normalized = digits.startsWith('92') ? digits : digits.startsWith('0') ? `92${digits.slice(1)}` : digits;
  return `https://wa.me/${normalized}${text ? `?text=${encodeURIComponent(text)}` : ''}`;
}

export function emailLink(email, subject = '', body = '') {
  if (!email) return '';
  const params = new URLSearchParams();
  if (subject) params.set('subject', subject);
  if (body) params.set('body', body);
  return `mailto:${email}${params.toString() ? `?${params.toString()}` : ''}`;
}

export function percent(value, total) {
  const t = toNumber(total);
  if (!t) return 0;
  return Math.round((toNumber(value) / t) * 100);
}
