import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  addDays,
  buildOrderAmounts,
  calculateDashboard,
  clientPerformance,
  clientStatuses,
  emailLink,
  emptyData,
  expenseBreakdown,
  expenseCategories,
  followupStatuses,
  followupTypes,
  formatDate,
  formatMoney,
  formatNumber,
  getClient,
  getClientName,
  getProduct,
  getProductName,
  isStockTracked,
  monthLabel,
  normalizeData,
  orderSources,
  orderStatuses,
  paymentMethodBreakdown,
  paymentMethods,
  priorities,
  productCategories,
  productPerformance,
  recalcOrderFromPayments,
  stockLabel,
  stockTone,
  subtractDays,
  todayISO,
  toNumber,
  trendData,
  uid,
  uniqueMonths,
  whatsappLink,
} from './lib/utils.js';
import { isLoggedIn, loadLocalData, saveLocalData, setLoggedIn } from './lib/storage.js';
import { deleteRow, isSheetsConfigured, pullFromSheets, replaceAll, setupSheets, upsertRow } from './lib/sheetsApi.js';

const APP_PASSWORD = import.meta.env.VITE_APP_PASSWORD || 'admin123';
const APP_PASSWORD_HASH = (import.meta.env.VITE_APP_PASSWORD_HASH || '').trim();
const APP_NAME = import.meta.env.VITE_APP_NAME || 'ZMT Command Center';

const tabs = [
  ['dashboard', 'Command', '⌘'],
  ['clients', 'Clients', '👥'],
  ['products', 'Products', '📦'],
  ['orders', 'Orders', '🧾'],
  ['payments', 'Payments', '💳'],
  ['expenses', 'Expenses', '💸'],
  ['followups', 'Follow-ups', '🔔'],
  ['renewals', 'Renewals', '♻️'],
  ['reports', 'Reports', '📊'],
  ['settings', 'Settings', '⚙️'],
];

async function sha256Hex(value) {
  const buffer = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value));
  return [...new Uint8Array(buffer)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
}

const blankClient = () => ({ id: '', name: '', phone: '', email: '', address: '', city: '', source: '', tags: '', status: 'Active', notes: '' });
const blankProduct = () => ({ id: '', name: '', sku: '', category: 'Main Product', salePrice: '', costPrice: '', durationDays: 30, stockQty: '', lowStockAt: '', active: true, notes: '' });
const blankOrder = () => ({ id: '', clientId: '', productId: '', quantity: 1, deliveryDate: todayISO(), paidAmount: '', paymentMethod: 'Cash', orderStatus: 'Pending', priority: 'Normal', source: 'Direct', notes: '' });
const blankPayment = () => ({ id: '', orderId: '', amount: '', method: 'Cash', paymentDate: todayISO(), notes: '' });
const blankExpense = () => ({ id: '', title: '', category: 'Other', vendor: '', paymentMethod: 'Cash', amount: '', expenseDate: todayISO(), notes: '' });
const blankFollowup = () => ({ id: '', clientId: '', orderId: '', type: 'Call', priority: 'Normal', dueDate: todayISO(), status: 'Open', notes: '', result: '' });

export default function App() {
  const [authenticated, setAuthenticated] = useState(isLoggedIn());
  const [data, setData] = useState(loadLocalData());
  const [activeTab, setActiveTab] = useState('dashboard');
  const [selectedMonth, setSelectedMonth] = useState(todayISO().slice(0, 7));
  const [query, setQuery] = useState('');
  const [theme, setTheme] = useState(localStorage.getItem('business_dashboard_theme_v2') || 'light');
  const [sync, setSync] = useState({
    connected: isSheetsConfigured(),
    loading: false,
    message: isSheetsConfigured() ? 'Google Sheets connected' : 'Local mode: .env me Apps Script URL/token add karo',
    lastSynced: null,
    error: false,
  });

  const normalized = useMemo(() => normalizeData(data), [data]);
  const months = useMemo(() => uniqueMonths(normalized), [normalized]);
  const title = tabs.find(([id]) => id === activeTab)?.[1] || 'Dashboard';

  useEffect(() => {
    saveLocalData(normalized);
  }, [normalized]);

  useEffect(() => {
    document.documentElement.dataset.theme = theme;
    localStorage.setItem('business_dashboard_theme_v2', theme);
  }, [theme]);

  useEffect(() => {
    if (!authenticated || !isSheetsConfigured()) return;
    pullLatest(false);
    const timer = window.setInterval(() => pullLatest(false), 30000);
    return () => window.clearInterval(timer);
  }, [authenticated]);

  async function pullLatest(showMessage = true) {
    if (!isSheetsConfigured()) return;
    setSync((s) => ({ ...s, loading: true, error: false, message: showMessage ? 'Syncing from Google Sheets...' : s.message }));
    try {
      const fresh = await pullFromSheets();
      setData(fresh);
      setSync({ connected: true, loading: false, error: false, lastSynced: new Date().toLocaleTimeString(), message: 'Google Sheets synced' });
    } catch (error) {
      setSync((s) => ({ ...s, loading: false, error: true, message: error.message }));
    }
  }

  async function pushSetup() {
    if (!isSheetsConfigured()) return;
    setSync((s) => ({ ...s, loading: true, error: false, message: 'Setting up Google Sheet tabs...' }));
    try {
      await setupSheets();
      await replaceAll(normalized);
      setSync({ connected: true, loading: false, error: false, lastSynced: new Date().toLocaleTimeString(), message: 'Google Sheet setup complete' });
    } catch (error) {
      setSync((s) => ({ ...s, loading: false, error: true, message: error.message }));
    }
  }

  async function saveRecord(table, record) {
    const next = normalizeData({ ...normalized, [table]: upsertLocal(normalized[table], record) });
    setData(next);
    if (isSheetsConfigured()) {
      try {
        setSync((s) => ({ ...s, loading: true, error: false, message: `Saving ${table}...` }));
        await upsertRow(table, record);
        setSync({ connected: true, loading: false, error: false, lastSynced: new Date().toLocaleTimeString(), message: 'Saved to Google Sheets' });
      } catch (error) {
        setSync((s) => ({ ...s, loading: false, error: true, message: error.message }));
      }
    }
  }

  async function saveMultiple(records) {
    const next = normalizeData({ ...normalized });
    records.forEach(({ table, record }) => {
      next[table] = upsertLocal(next[table], record);
    });
    setData(next);
    if (isSheetsConfigured()) {
      try {
        setSync((s) => ({ ...s, loading: true, error: false, message: 'Saving changes...' }));
        for (const item of records) await upsertRow(item.table, item.record);
        setSync({ connected: true, loading: false, error: false, lastSynced: new Date().toLocaleTimeString(), message: 'Saved to Google Sheets' });
      } catch (error) {
        setSync((s) => ({ ...s, loading: false, error: true, message: error.message }));
      }
    }
  }

  async function removeRecord(table, id) {
    const ok = window.confirm('Delete karna confirm hai? Ye action backup ke baghair undo nahi hoga.');
    if (!ok) return;
    const next = normalizeData({ ...normalized, [table]: normalized[table].filter((item) => item.id !== id) });
    setData(next);
    if (isSheetsConfigured()) {
      try {
        setSync((s) => ({ ...s, loading: true, error: false, message: `Deleting ${table}...` }));
        await deleteRow(table, id);
        setSync({ connected: true, loading: false, error: false, lastSynced: new Date().toLocaleTimeString(), message: 'Deleted from Google Sheets' });
      } catch (error) {
        setSync((s) => ({ ...s, loading: false, error: true, message: error.message }));
      }
    }
  }

  async function replaceDataset(nextData) {
    const next = normalizeData(nextData);
    setData(next);
    if (isSheetsConfigured()) {
      try {
        setSync((s) => ({ ...s, loading: true, error: false, message: 'Replacing Google Sheet data...' }));
        await replaceAll(next);
        setSync({ connected: true, loading: false, error: false, lastSynced: new Date().toLocaleTimeString(), message: 'All data synced' });
      } catch (error) {
        setSync((s) => ({ ...s, loading: false, error: true, message: error.message }));
      }
    }
  }

  function handleLogout() {
    setLoggedIn(false);
    setAuthenticated(false);
  }

  if (!authenticated) return <LoginScreen onLogin={() => setAuthenticated(true)} />;

  return (
    <div className="appShell">
      <aside className="sidebar">
        <div className="brand">
          <div className="brandMark">Z</div>
          <div>
            <h1>{APP_NAME}</h1>
            <span>Business CRM · Finance · Renewals</span>
          </div>
        </div>

        <nav>
          {tabs.map(([id, label, icon]) => (
            <button key={id} className={activeTab === id ? 'active' : ''} onClick={() => setActiveTab(id)}>
              <span className="navIcon">{icon}</span>{label}
            </button>
          ))}
        </nav>

        <div className={`syncBox ${sync.error ? 'syncError' : ''}`}>
          <strong>{sync.connected ? 'Cloud sync' : 'Local mode'}</strong>
          <span>{sync.message}</span>
          <small>{sync.lastSynced ? `Last sync: ${sync.lastSynced}` : 'Not synced yet'}</small>
          <button className="small ghost" onClick={() => pullLatest(true)} disabled={!isSheetsConfigured() || sync.loading}>Sync now</button>
        </div>

        <button className="ghost" onClick={handleLogout}>Logout</button>
      </aside>

      <main className="main">
        <header className="topbar">
          <div>
            <div className="eyebrow">{monthLabel(selectedMonth)}</div>
            <h2>{title}</h2>
            <p>{title === 'Command' ? 'Complete business control center — sales, clients, cashflow, renewals and spending.' : 'Record update karo, sheet ke sath sync rakho, aur monthly report track karo.'}</p>
          </div>
          <div className="topActions">
            <select className="monthSelect" value={selectedMonth} onChange={(e) => setSelectedMonth(e.target.value)}>
              {months.map((m) => <option key={m} value={m}>{monthLabel(m)}</option>)}
            </select>
            <input className="search" placeholder="Search client, product, phone, status..." value={query} onChange={(e) => setQuery(e.target.value)} />
            <button className="ghost iconBtn" title="Toggle theme" onClick={() => setTheme(theme === 'dark' ? 'light' : 'dark')}>{theme === 'dark' ? '☀️' : '🌙'}</button>
          </div>
        </header>

        {activeTab === 'dashboard' && <Dashboard data={normalized} selectedMonth={selectedMonth} setActiveTab={setActiveTab} />}
        {activeTab === 'clients' && <Clients data={normalized} query={query} saveRecord={saveRecord} removeRecord={removeRecord} setActiveTab={setActiveTab} />}
        {activeTab === 'products' && <Products data={normalized} query={query} saveRecord={saveRecord} removeRecord={removeRecord} />}
        {activeTab === 'orders' && <Orders data={normalized} query={query} saveMultiple={saveMultiple} saveRecord={saveRecord} removeRecord={removeRecord} setActiveTab={setActiveTab} />}
        {activeTab === 'payments' && <Payments data={normalized} query={query} saveMultiple={saveMultiple} removeRecord={removeRecord} replaceDataset={replaceDataset} />}
        {activeTab === 'expenses' && <Expenses data={normalized} query={query} saveRecord={saveRecord} removeRecord={removeRecord} />}
        {activeTab === 'followups' && <Followups data={normalized} query={query} saveRecord={saveRecord} removeRecord={removeRecord} />}
        {activeTab === 'renewals' && <Renewals data={normalized} saveMultiple={saveMultiple} saveRecord={saveRecord} setActiveTab={setActiveTab} />}
        {activeTab === 'reports' && <Reports data={normalized} selectedMonth={selectedMonth} setSelectedMonth={setSelectedMonth} />}
        {activeTab === 'settings' && <Settings data={normalized} replaceDataset={replaceDataset} pushSetup={pushSetup} sync={sync} />}
      </main>
    </div>
  );
}

function LoginScreen({ onLogin }) {
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');

  async function submit(e) {
    e.preventDefault();
    setError('');
    const ok = APP_PASSWORD_HASH ? (await sha256Hex(password)) === APP_PASSWORD_HASH : password === APP_PASSWORD;
    if (!ok) {
      setError('Password incorrect hai.');
      return;
    }
    setLoggedIn(true);
    onLogin();
  }

  return (
    <div className="loginPage">
      <div className="loginAura" />
      <form className="loginCard" onSubmit={submit}>
        <div className="brandMark large">Z</div>
        <div>
          <div className="eyebrow">Private dashboard</div>
          <h1>{APP_NAME}</h1>
          <p>Business records, payments, renewals aur expenses ek jagah.</p>
        </div>
        <label className="field">
          <span>Password</span>
          <input type="password" autoFocus value={password} onChange={(e) => setPassword(e.target.value)} placeholder="Enter password" />
        </label>
        {error && <div className="formError">{error}</div>}
        <button type="submit" className="fullWidth">Open dashboard</button>
        <small>Tip: strong password hash use karo aur Google Sheet private rakho.</small>
      </form>
    </div>
  );
}

function Dashboard({ data, selectedMonth, setActiveTab }) {
  const stats = calculateDashboard(data, selectedMonth);
  const trends = trendData(data, selectedMonth, 6);
  const topProducts = productPerformance(data, stats.orders).slice(0, 5);
  const topClients = clientPerformance(data, data.orders).slice(0, 5);
  const maxTrend = Math.max(...trends.flatMap((item) => [item.income, item.expenses, item.profit].map((n) => Math.abs(n))), 1);
  const cashHealth = stats.income > 0 ? Math.max(0, Math.min(100, Math.round(((stats.income - stats.totalExpenses) / stats.income) * 100))) : 0;

  return (
    <section className="dashboardGrid">
      <div className="heroPanel">
        <div>
          <div className="eyebrow">Business command center</div>
          <h3>{monthLabel(selectedMonth)} performance</h3>
          <p>Income, profit, pending payments aur renewal workload ka instant snapshot.</p>
        </div>
        <div className="heroStats">
          <div><span>Cash health</span><strong>{cashHealth}%</strong></div>
          <div><span>Due follow-ups</span><strong>{stats.dueFollowups.length}</strong></div>
          <div><span>Renewal alerts</span><strong>{stats.expired.length + stats.expiringSoon.length}</strong></div>
        </div>
      </div>

      <div className="cards wide">
        <StatCard label="Sales value" value={formatMoney(stats.sales)} hint="Orders value this month" />
        <StatCard label="Received cash" value={formatMoney(stats.income)} hint="Payments collected" tone="good" />
        <StatCard label="Total expenses" value={formatMoney(stats.totalExpenses)} hint="Product cost + spending" tone="warn" />
        <StatCard label="Net profit" value={formatMoney(stats.profit)} hint={`${Math.round(stats.margin)}% margin`} tone={stats.profit >= 0 ? 'good' : 'bad'} />
        <StatCard label="Pending dues" value={formatMoney(stats.pendingAmount)} hint="All unpaid balance" tone={stats.pendingAmount > 0 ? 'warn' : 'good'} />
        <StatCard label="Active clients" value={formatNumber(stats.activeClients)} hint={`${stats.newClients} new this month`} />
        <StatCard label="Open orders" value={formatNumber(stats.pendingOrders + stats.processingOrders)} hint="Pending + Processing" tone="warn" />
        <StatCard label="Low stock" value={formatNumber(stats.lowStock.length)} hint="Products needing attention" tone={stats.lowStock.length ? 'bad' : 'good'} />
      </div>

      <div className="panel x2">
        <div className="panelHeader">
          <div><h3>6-month cashflow trend</h3><p>Income vs expenses vs profit.</p></div>
        </div>
        <div className="barChart">
          {trends.map((item) => (
            <div className="barGroup" key={item.key}>
              <div className="bars">
                <span title={`Income ${formatMoney(item.income)}`} style={{ height: `${Math.max(8, Math.abs(item.income) / maxTrend * 100)}%` }} />
                <span title={`Expenses ${formatMoney(item.expenses)}`} style={{ height: `${Math.max(8, Math.abs(item.expenses) / maxTrend * 100)}%` }} />
                <span title={`Profit ${formatMoney(item.profit)}`} className={item.profit < 0 ? 'negative' : ''} style={{ height: `${Math.max(8, Math.abs(item.profit) / maxTrend * 100)}%` }} />
              </div>
              <strong>{item.label}</strong>
            </div>
          ))}
        </div>
        <div className="legend"><span>Income</span><span>Expenses</span><span>Profit</span></div>
      </div>

      <div className="panel">
        <div className="panelHeader">
          <div><h3>Action center</h3><p>Jo cheezen aaj attention maangti hain.</p></div>
          <button className="small" onClick={() => setActiveTab('followups')}>View all</button>
        </div>
        <ListOrEmpty empty="No urgent action right now.">
          {stats.dueFollowups.slice(0, 5).map((f) => <ActionRow key={f.id} title={`${f.type}: ${getClientName(data, f.clientId)}`} meta={`Due ${formatDate(f.dueDate)} · ${f.priority}`} tone={f.priority === 'Urgent' ? 'bad' : 'warn'} />)}
          {stats.expired.slice(0, 3).map((o) => <ActionRow key={o.id} title={`Expired: ${getClientName(data, o.clientId)}`} meta={`${getProductName(data, o.productId, o.productName)} · ${formatDate(o.expiryDate)}`} tone="bad" />)}
          {stats.lowStock.slice(0, 3).map((p) => <ActionRow key={p.id} title={`Low stock: ${p.name}`} meta={`${formatNumber(p.stockQty)} left · alert ${p.lowStockAt || 0}`} tone="bad" />)}
        </ListOrEmpty>
      </div>

      <div className="panel">
        <div className="panelHeader"><div><h3>Top products</h3><p>Revenue leaders this month.</p></div></div>
        <ListOrEmpty empty="No product sales this month.">
          {topProducts.map((p) => <RankRow key={p.name} title={p.name} value={formatMoney(p.sales)} meta={`${formatNumber(p.qty)} qty · ${formatMoney(p.profit)} gross`} />)}
        </ListOrEmpty>
      </div>

      <div className="panel">
        <div className="panelHeader"><div><h3>Top clients</h3><p>Lifetime customers by sales.</p></div></div>
        <ListOrEmpty empty="No client orders yet.">
          {topClients.map((c) => <RankRow key={c.id} title={c.name} value={formatMoney(c.sales)} meta={`${c.orders} orders · due ${formatMoney(c.due)}`} />)}
        </ListOrEmpty>
      </div>

      <div className="panel">
        <div className="panelHeader">
          <div><h3>Renewals coming</h3><p>Next 7 days and expired products.</p></div>
          <button className="small" onClick={() => setActiveTab('renewals')}>Open</button>
        </div>
        <ListOrEmpty empty="No renewal needed right now.">
          {[...stats.expired, ...stats.expiringSoon].slice(0, 6).map((order) => {
            const expired = new Date(`${order.expiryDate}T00:00:00`) < new Date(`${todayISO()}T00:00:00`);
            return <ActionRow key={order.id} title={getClientName(data, order.clientId)} meta={`${getProductName(data, order.productId, order.productName)} · ${formatDate(order.expiryDate)}`} tone={expired ? 'bad' : 'warn'} />;
          })}
        </ListOrEmpty>
      </div>
    </section>
  );
}

function Clients({ data, query, saveRecord, removeRecord, setActiveTab }) {
  const [form, setForm] = useState(blankClient());
  const [selectedId, setSelectedId] = useState(data.clients[0]?.id || '');
  const filtered = data.clients.filter((c) => matches(query, [c.name, c.phone, c.email, c.city, c.source, c.tags, c.status, c.notes]));
  const selected = data.clients.find((c) => c.id === selectedId) || filtered[0] || data.clients[0];
  const orders = selected ? data.orders.filter((o) => o.clientId === selected.id) : [];
  const payments = selected ? data.payments.filter((p) => p.clientId === selected.id) : [];
  const totalSales = orders.reduce((sum, o) => sum + toNumber(o.totalAmount), 0);
  const paid = payments.reduce((sum, p) => sum + toNumber(p.amount), 0);
  const due = orders.reduce((sum, o) => sum + Math.max(toNumber(o.totalAmount) - toNumber(o.paidAmount), 0), 0);
  const nextRenewal = orders
    .filter((o) => !['Renewed', 'Cancelled'].includes(o.orderStatus))
    .sort((a, b) => String(a.expiryDate).localeCompare(String(b.expiryDate)))[0];

  function submit(e) {
    e.preventDefault();
    if (!form.name.trim()) return;
    saveRecord('clients', {
      ...form,
      id: form.id || uid('client'),
      createdAt: form.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    });
    setForm(blankClient());
  }

  function quickFollowup(client, type = 'Call') {
    saveRecord('followups', {
      ...blankFollowup(),
      id: uid('followup'),
      clientId: client.id,
      type,
      priority: type === 'Payment' ? 'High' : 'Normal',
      dueDate: todayISO(),
      notes: `${type} follow-up for ${client.name}`,
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    });
    setActiveTab('followups');
  }

  return (
    <section className="splitPage proSplit">
      <FormPanel title={form.id ? 'Edit client' : 'Add client / lead'} onSubmit={submit} onReset={() => setForm(blankClient())}>
        <div className="formGrid2">
          <Field label="Client name" value={form.name} onChange={(v) => setForm({ ...form, name: v })} required />
          <Select label="Status" value={form.status} onChange={(v) => setForm({ ...form, status: v })} options={clientStatuses.map((s) => [s, s])} />
        </div>
        <div className="formGrid2">
          <Field label="Phone / WhatsApp" value={form.phone} onChange={(v) => setForm({ ...form, phone: v })} />
          <Field label="Email" type="email" value={form.email} onChange={(v) => setForm({ ...form, email: v })} />
        </div>
        <div className="formGrid2">
          <Field label="City" value={form.city} onChange={(v) => setForm({ ...form, city: v })} />
          <Field label="Source" value={form.source} onChange={(v) => setForm({ ...form, source: v })} placeholder="Referral, Facebook..." />
        </div>
        <Field label="Tags" value={form.tags} onChange={(v) => setForm({ ...form, tags: v })} placeholder="VIP, monthly, wholesale..." />
        <Field label="Address" value={form.address} onChange={(v) => setForm({ ...form, address: v })} />
        <TextArea label="Notes" value={form.notes} onChange={(v) => setForm({ ...form, notes: v })} />
      </FormPanel>

      <div className="stack">
        <div className="panel client360">
          <div className="panelHeader">
            <div>
              <h3>{selected?.name || 'Client 360'}</h3>
              <p>{selected ? `${selected.phone || 'No phone'} · ${selected.status}` : 'Client select karo.'}</p>
            </div>
            {selected && <Pill tone={selected.status === 'VIP' ? 'good' : selected.status === 'Inactive' ? 'bad' : ''}>{selected.status}</Pill>}
          </div>
          {selected ? (
            <>
              <div className="cards compact">
                <StatCard label="Total sales" value={formatMoney(totalSales)} />
                <StatCard label="Paid" value={formatMoney(paid)} tone="good" />
                <StatCard label="Due" value={formatMoney(due)} tone={due > 0 ? 'warn' : 'good'} />
                <StatCard label="Orders" value={orders.length} />
              </div>
              <div className="buttonRow">
                {whatsappLink(selected.phone) && <a className="buttonLike secondary" href={whatsappLink(selected.phone, `Salam ${selected.name}, aapka product/follow-up update.`)} target="_blank" rel="noreferrer">WhatsApp</a>}
                {emailLink(selected.email) && <a className="buttonLike secondary" href={emailLink(selected.email, 'Business update', `Hi ${selected.name},`)}>Email</a>}
                <button className="secondary" onClick={() => quickFollowup(selected, 'Call')}>Add call follow-up</button>
                <button onClick={() => setActiveTab('orders')}>Create order</button>
              </div>
              <div className="miniTimeline">
                <InfoLine label="Next renewal" value={nextRenewal ? `${formatDate(nextRenewal.expiryDate)} · ${getProductName(data, nextRenewal.productId, nextRenewal.productName)}` : 'No active renewal'} />
                <InfoLine label="City / source" value={`${selected.city || '-'} / ${selected.source || '-'}`} />
                <InfoLine label="Tags" value={selected.tags || '-'} />
              </div>
            </>
          ) : <p className="emptyText">No clients yet.</p>}
        </div>

        <div className="panel tablePanel">
          <div className="panelHeader"><h3>Clients</h3><span>{filtered.length} records</span></div>
          <table>
            <thead><tr><th>Client</th><th>Contact</th><th>Stats</th><th>Status</th><th>Actions</th></tr></thead>
            <tbody>
              {filtered.map((client) => {
                const clientOrders = data.orders.filter((o) => o.clientId === client.id);
                const clientDue = clientOrders.reduce((sum, o) => sum + Math.max(toNumber(o.totalAmount) - toNumber(o.paidAmount), 0), 0);
                return (
                  <tr key={client.id} className={selected?.id === client.id ? 'selectedRow' : ''}>
                    <td><strong>{client.name}</strong><small>{client.city || client.tags || client.notes}</small></td>
                    <td>{client.phone || '-'}<small>{client.email}</small></td>
                    <td>{clientOrders.length} orders<small>Due {formatMoney(clientDue)}</small></td>
                    <td><Pill tone={client.status === 'VIP' ? 'good' : client.status === 'Inactive' ? 'bad' : ''}>{client.status}</Pill></td>
                    <td className="rowActions">
                      <button className="small" onClick={() => setSelectedId(client.id)}>View</button>
                      <button className="small" onClick={() => setForm(client)}>Edit</button>
                      <button className="small secondary" onClick={() => quickFollowup(client, 'Payment')}>Follow-up</button>
                      <button className="small dangerBtn" onClick={() => removeRecord('clients', client.id)}>Delete</button>
                    </td>
                  </tr>
                );
              })}
              {!filtered.length && <tr><td colSpan="5" className="emptyCell">No clients yet.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </section>
  );
}

function Products({ data, query, saveRecord, removeRecord }) {
  const [form, setForm] = useState(blankProduct());
  const filtered = data.products.filter((p) => matches(query, [p.name, p.sku, p.category, p.salePrice, p.costPrice, p.stockQty, p.notes]));
  const lowStock = data.products.filter((p) => stockTone(p) === 'bad' || stockTone(p) === 'warn');

  function submit(e) {
    e.preventDefault();
    if (!form.name.trim()) return;
    saveRecord('products', {
      ...form,
      id: form.id || uid('product'),
      salePrice: toNumber(form.salePrice),
      costPrice: toNumber(form.costPrice),
      durationDays: toNumber(form.durationDays) || 30,
      stockQty: form.stockQty === '' ? '' : toNumber(form.stockQty),
      lowStockAt: form.lowStockAt === '' ? '' : toNumber(form.lowStockAt),
      active: Boolean(form.active),
      createdAt: form.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    });
    setForm(blankProduct());
  }

  return (
    <section className="splitPage">
      <FormPanel title={form.id ? 'Edit product' : 'Add product'} onSubmit={submit} onReset={() => setForm(blankProduct())}>
        <Field label="Product name" value={form.name} onChange={(v) => setForm({ ...form, name: v })} required />
        <div className="formGrid2">
          <Field label="SKU / code" value={form.sku} onChange={(v) => setForm({ ...form, sku: v })} />
          <Select label="Category" value={form.category} onChange={(v) => setForm({ ...form, category: v })} options={productCategories.map((c) => [c, c])} />
        </div>
        <div className="formGrid2">
          <Field label="Sale price" type="number" value={form.salePrice} onChange={(v) => setForm({ ...form, salePrice: v })} />
          <Field label="Cost price" type="number" value={form.costPrice} onChange={(v) => setForm({ ...form, costPrice: v })} />
        </div>
        <div className="formGrid3">
          <Field label="Duration days" type="number" value={form.durationDays} onChange={(v) => setForm({ ...form, durationDays: v })} />
          <Field label="Stock quantity" type="number" value={form.stockQty} onChange={(v) => setForm({ ...form, stockQty: v })} placeholder="Optional" />
          <Field label="Low stock alert" type="number" value={form.lowStockAt} onChange={(v) => setForm({ ...form, lowStockAt: v })} />
        </div>
        <label className="checkRow"><input type="checkbox" checked={!!form.active} onChange={(e) => setForm({ ...form, active: e.target.checked })} /> Active product</label>
        <TextArea label="Notes" value={form.notes} onChange={(v) => setForm({ ...form, notes: v })} />
      </FormPanel>

      <div className="stack">
        <div className="panel insightPanel">
          <div className="panelHeader"><div><h3>Inventory alerts</h3><p>Stock optional hai. Agar stock fill karoge to alerts yahan aayenge.</p></div></div>
          <ListOrEmpty empty="No low stock items.">
            {lowStock.slice(0, 6).map((p) => <ActionRow key={p.id} title={p.name} meta={`${formatNumber(p.stockQty)} left · ${stockLabel(p)}`} tone={stockTone(p) === 'bad' ? 'bad' : 'warn'} />)}
          </ListOrEmpty>
        </div>

        <div className="panel tablePanel">
          <div className="panelHeader"><h3>Products</h3><span>{filtered.length} records</span></div>
          <table>
            <thead><tr><th>Product</th><th>Pricing</th><th>Margin</th><th>Duration</th><th>Stock</th><th>Actions</th></tr></thead>
            <tbody>
              {filtered.map((p) => {
                const margin = toNumber(p.salePrice) - toNumber(p.costPrice);
                const marginPercent = toNumber(p.salePrice) ? Math.round((margin / toNumber(p.salePrice)) * 100) : 0;
                return (
                  <tr key={p.id}>
                    <td><strong>{p.name}</strong><small>{p.sku || p.category} {p.active ? '' : '· inactive'}</small></td>
                    <td>{formatMoney(p.salePrice)}<small>Cost {formatMoney(p.costPrice)}</small></td>
                    <td>{formatMoney(margin)}<small>{marginPercent}% margin</small></td>
                    <td>{p.durationDays} days</td>
                    <td><Pill tone={stockTone(p)}>{stockLabel(p)}</Pill><small>{isStockTracked(p) ? `${formatNumber(p.stockQty)} available` : ''}</small></td>
                    <td className="rowActions"><button className="small" onClick={() => setForm(p)}>Edit</button><button className="small dangerBtn" onClick={() => removeRecord('products', p.id)}>Delete</button></td>
                  </tr>
                );
              })}
              {!filtered.length && <tr><td colSpan="6" className="emptyCell">No products yet.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </section>
  );
}

function Orders({ data, query, saveMultiple, removeRecord, setActiveTab }) {
  const [form, setForm] = useState(blankOrder());
  const [statusFilter, setStatusFilter] = useState('All');
  const selectedProduct = data.products.find((p) => p.id === form.productId);
  const activeProducts = data.products.filter((p) => p.active);
  const filtered = data.orders.filter((o) => {
    const statusOk = statusFilter === 'All' || o.orderStatus === statusFilter;
    return statusOk && matches(query, [getClientName(data, o.clientId), getProductName(data, o.productId, o.productName), o.orderStatus, o.paymentStatus, o.notes, o.source]);
  });
  const preview = selectedProduct ? buildOrderAmounts(selectedProduct, form.quantity, form.paidAmount) : null;
  const expiryDate = selectedProduct ? addDays(form.deliveryDate, selectedProduct.durationDays || 30) : '';

  function submit(e) {
    e.preventDefault();
    if (!form.clientId || !form.productId) return;
    const isNew = !form.id;
    const product = data.products.find((p) => p.id === form.productId);
    const amounts = buildOrderAmounts(product, form.quantity, form.paidAmount);
    const paidAmount = isNew ? amounts.paidAmount : toNumber(form.paidAmount);
    const totalAmount = amounts.totalAmount;
    const remainingAmount = Math.max(totalAmount - paidAmount, 0);
    const order = {
      ...form,
      id: form.id || uid('order'),
      productName: product?.name || '',
      quantity: toNumber(form.quantity) || 1,
      deliveryDate: form.deliveryDate || todayISO(),
      expiryDate: addDays(form.deliveryDate || todayISO(), product?.durationDays || 30),
      totalAmount,
      costAmount: amounts.costAmount,
      paidAmount,
      remainingAmount,
      paymentStatus: paidAmount >= totalAmount && totalAmount > 0 ? 'Paid' : paidAmount > 0 ? 'Partial' : 'Unpaid',
      createdAt: form.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };

    const records = [{ table: 'orders', record: order }];

    if (isNew && toNumber(form.paidAmount) > 0) {
      records.push({
        table: 'payments',
        record: {
          id: uid('payment'),
          orderId: order.id,
          clientId: order.clientId,
          amount: toNumber(form.paidAmount),
          method: form.paymentMethod || 'Cash',
          paymentDate: form.deliveryDate || todayISO(),
          notes: 'Initial payment from order form',
          createdAt: new Date().toISOString(),
        },
      });
    }

    if (isNew && product && isStockTracked(product)) {
      records.push({
        table: 'products',
        record: { ...product, stockQty: Math.max(toNumber(product.stockQty) - toNumber(order.quantity), 0), updatedAt: new Date().toISOString() },
      });
    }

    if (isNew) {
      records.push({
        table: 'followups',
        record: {
          id: uid('followup'),
          clientId: order.clientId,
          orderId: order.id,
          type: 'Renewal',
          priority: 'High',
          dueDate: subtractDays(order.expiryDate, 3),
          status: 'Open',
          notes: `Renewal reminder for ${order.productName}. Expiry: ${formatDate(order.expiryDate)}`,
          result: '',
          createdAt: new Date().toISOString(),
          updatedAt: new Date().toISOString(),
          completedAt: '',
        },
      });
    }

    saveMultiple(records);
    setForm(blankOrder());
  }

  function markStatus(order, status) {
    saveMultiple([{ table: 'orders', record: { ...order, orderStatus: status, updatedAt: new Date().toISOString() } }]);
  }

  function createRenewal(order) {
    const product = data.products.find((p) => p.id === order.productId);
    const amounts = buildOrderAmounts(product, order.quantity || 1, 0);
    const newOrder = {
      ...order,
      id: uid('order'),
      deliveryDate: todayISO(),
      expiryDate: addDays(todayISO(), product?.durationDays || 30),
      totalAmount: amounts.totalAmount,
      costAmount: amounts.costAmount,
      paidAmount: 0,
      remainingAmount: amounts.totalAmount,
      paymentStatus: 'Unpaid',
      orderStatus: 'Pending',
      notes: `Renewal created from order ${order.id}`,
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };
    const oldOrder = { ...order, orderStatus: 'Renewed', updatedAt: new Date().toISOString() };
    const records = [{ table: 'orders', record: oldOrder }, { table: 'orders', record: newOrder }];
    if (product && isStockTracked(product)) {
      records.push({ table: 'products', record: { ...product, stockQty: Math.max(toNumber(product.stockQty) - toNumber(newOrder.quantity), 0), updatedAt: new Date().toISOString() } });
    }
    records.push({
      table: 'followups',
      record: {
        id: uid('followup'),
        clientId: newOrder.clientId,
        orderId: newOrder.id,
        type: 'Renewal',
        priority: 'High',
        dueDate: subtractDays(newOrder.expiryDate, 3),
        status: 'Open',
        notes: `Renewal reminder for ${newOrder.productName}. Expiry: ${formatDate(newOrder.expiryDate)}`,
        result: '',
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
        completedAt: '',
      },
    });
    saveMultiple(records);
    setActiveTab('orders');
  }

  return (
    <section className="splitPage">
      <FormPanel title={form.id ? 'Edit order' : 'Create order'} onSubmit={submit} onReset={() => setForm(blankOrder())}>
        <Select label="Client" value={form.clientId} onChange={(v) => setForm({ ...form, clientId: v })} options={data.clients.map((c) => [c.id, `${c.name} ${c.phone ? `· ${c.phone}` : ''}`])} required />
        <Select label="Product" value={form.productId} onChange={(v) => setForm({ ...form, productId: v })} options={activeProducts.map((p) => [p.id, `${p.name} - ${formatMoney(p.salePrice)}`])} required />
        <div className="formGrid2">
          <Field label="Quantity" type="number" value={form.quantity} onChange={(v) => setForm({ ...form, quantity: v })} />
          <Field label="Delivery date" type="date" value={form.deliveryDate} onChange={(v) => setForm({ ...form, deliveryDate: v })} />
        </div>
        <div className="formGrid2">
          <Select label="Order status" value={form.orderStatus} onChange={(v) => setForm({ ...form, orderStatus: v })} options={orderStatuses.map((s) => [s, s])} />
          <Select label="Priority" value={form.priority} onChange={(v) => setForm({ ...form, priority: v })} options={priorities.map((p) => [p, p])} />
        </div>
        <Select label="Order source" value={form.source} onChange={(v) => setForm({ ...form, source: v })} options={orderSources.map((s) => [s, s])} />
        {!form.id && (
          <div className="formGrid2">
            <Field label="Initial paid amount" type="number" value={form.paidAmount} onChange={(v) => setForm({ ...form, paidAmount: v })} />
            <Select label="Payment method" value={form.paymentMethod} onChange={(v) => setForm({ ...form, paymentMethod: v })} options={paymentMethods.map((m) => [m, m])} />
          </div>
        )}
        {form.id && <Field label="Paid amount" type="number" value={form.paidAmount} onChange={(v) => setForm({ ...form, paidAmount: v })} />}
        <div className="calcBox">
          <span>Expiry date: <b>{expiryDate ? formatDate(expiryDate) : 'Select product'}</b></span>
          <span>Sale value: <b>{preview ? formatMoney(preview.totalAmount) : formatMoney(0)}</b></span>
          <span>Cost / margin: <b>{preview ? `${formatMoney(preview.costAmount)} / ${formatMoney(preview.totalAmount - preview.costAmount)}` : '-'}</b></span>
        </div>
        <TextArea label="Notes" value={form.notes} onChange={(v) => setForm({ ...form, notes: v })} />
      </FormPanel>

      <div className="panel tablePanel">
        <div className="panelHeader">
          <div><h3>Orders</h3><p>{filtered.length} records</p></div>
          <select value={statusFilter} onChange={(e) => setStatusFilter(e.target.value)}>
            {['All', ...orderStatuses].map((s) => <option key={s} value={s}>{s}</option>)}
          </select>
        </div>
        <table>
          <thead><tr><th>Order</th><th>Client</th><th>Dates</th><th>Payment</th><th>Status</th><th>Actions</th></tr></thead>
          <tbody>
            {filtered.map((o) => {
              const due = Math.max(toNumber(o.totalAmount) - toNumber(o.paidAmount), 0);
              return (
                <tr key={o.id}>
                  <td><strong>{getProductName(data, o.productId, o.productName)}</strong><small>Qty {o.quantity} · {formatMoney(o.totalAmount)}</small></td>
                  <td>{getClientName(data, o.clientId)}<small>{o.source || o.priority}</small></td>
                  <td>{formatDate(o.deliveryDate)}<small>Expiry {formatDate(o.expiryDate)}</small></td>
                  <td>{formatMoney(o.paidAmount)}<small>Due {formatMoney(due)}</small></td>
                  <td><Pill tone={o.orderStatus === 'Completed' ? 'good' : o.orderStatus === 'Cancelled' ? 'bad' : o.orderStatus === 'Processing' ? 'warn' : ''}>{o.orderStatus}</Pill><small>{o.paymentStatus}</small></td>
                  <td className="rowActions">
                    <button className="small" onClick={() => setForm({ ...o, paymentMethod: 'Cash' })}>Edit</button>
                    <button className="small secondary" onClick={() => printInvoice(o, data)}>Invoice</button>
                    {o.orderStatus !== 'Completed' && <button className="small" onClick={() => markStatus(o, 'Completed')}>Complete</button>}
                    {o.orderStatus !== 'Renewed' && <button className="small secondary" onClick={() => createRenewal(o)}>Renew</button>}
                    <button className="small dangerBtn" onClick={() => removeRecord('orders', o.id)}>Delete</button>
                  </td>
                </tr>
              );
            })}
            {!filtered.length && <tr><td colSpan="6" className="emptyCell">No orders yet.</td></tr>}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function Payments({ data, query, saveMultiple, replaceDataset }) {
  const [form, setForm] = useState(blankPayment());
  const filtered = data.payments.filter((p) => matches(query, [getClientName(data, p.clientId), p.method, p.amount, p.notes]));
  const selectedOrder = data.orders.find((o) => o.id === form.orderId);

  function submit(e) {
    e.preventDefault();
    if (!form.orderId || !toNumber(form.amount)) return;
    const order = data.orders.find((o) => o.id === form.orderId);
    if (!order) return;
    const payment = {
      ...form,
      id: form.id || uid('payment'),
      clientId: order.clientId,
      amount: toNumber(form.amount),
      createdAt: form.createdAt || new Date().toISOString(),
    };
    const nextPayments = upsertLocal(data.payments, payment);
    const updatedOrder = recalcOrderFromPayments(order, nextPayments);
    saveMultiple([{ table: 'payments', record: payment }, { table: 'orders', record: updatedOrder }]);
    setForm(blankPayment());
  }

  async function deletePayment(payment) {
    const ok = window.confirm('Payment delete karna confirm hai? Order balance recalculate ho jayega.');
    if (!ok) return;
    const nextPayments = data.payments.filter((p) => p.id !== payment.id);
    const order = data.orders.find((o) => o.id === payment.orderId);
    if (!order) return;
    const updatedOrder = recalcOrderFromPayments(order, nextPayments);
    await replaceDataset({ ...data, payments: nextPayments, orders: data.orders.map((o) => o.id === order.id ? updatedOrder : o) });
  }

  return (
    <section className="splitPage">
      <FormPanel title="Add payment received" onSubmit={submit} onReset={() => setForm(blankPayment())}>
        <Select label="Order" value={form.orderId} onChange={(v) => setForm({ ...form, orderId: v })} options={data.orders.map((o) => [o.id, `${getClientName(data, o.clientId)} - ${getProductName(data, o.productId, o.productName)} - Due ${formatMoney(Math.max(toNumber(o.totalAmount) - toNumber(o.paidAmount), 0))}`])} required />
        <div className="formGrid2">
          <Field label="Amount received" type="number" value={form.amount} onChange={(v) => setForm({ ...form, amount: v })} />
          <Select label="Method" value={form.method} onChange={(v) => setForm({ ...form, method: v })} options={paymentMethods.map((m) => [m, m])} />
        </div>
        <Field label="Payment date" type="date" value={form.paymentDate} onChange={(v) => setForm({ ...form, paymentDate: v })} />
        {selectedOrder && <div className="calcBox"><span>Client: <b>{getClientName(data, selectedOrder.clientId)}</b></span><span>Order total: <b>{formatMoney(selectedOrder.totalAmount)}</b></span><span>Current due: <b>{formatMoney(Math.max(toNumber(selectedOrder.totalAmount) - toNumber(selectedOrder.paidAmount), 0))}</b></span></div>}
        <TextArea label="Notes" value={form.notes} onChange={(v) => setForm({ ...form, notes: v })} />
      </FormPanel>
      <div className="panel tablePanel">
        <div className="panelHeader"><h3>Payments ledger</h3><span>{filtered.length} records</span></div>
        <table>
          <thead><tr><th>Date</th><th>Client</th><th>Order</th><th>Method</th><th>Amount</th><th>Actions</th></tr></thead>
          <tbody>
            {filtered.map((p) => {
              const order = data.orders.find((o) => o.id === p.orderId);
              return (
                <tr key={p.id}>
                  <td>{formatDate(p.paymentDate)}</td>
                  <td>{getClientName(data, p.clientId)}</td>
                  <td>{order ? getProductName(data, order.productId, order.productName) : '-'}</td>
                  <td>{p.method}</td>
                  <td><strong>{formatMoney(p.amount)}</strong></td>
                  <td className="rowActions"><button className="small dangerBtn" onClick={() => deletePayment(p)}>Delete</button></td>
                </tr>
              );
            })}
            {!filtered.length && <tr><td colSpan="6" className="emptyCell">No payments yet.</td></tr>}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function Expenses({ data, query, saveRecord, removeRecord }) {
  const [form, setForm] = useState(blankExpense());
  const filtered = data.expenses.filter((e) => matches(query, [e.title, e.category, e.vendor, e.paymentMethod, e.amount, e.notes]));

  function submit(e) {
    e.preventDefault();
    if (!form.title.trim() || !toNumber(form.amount)) return;
    saveRecord('expenses', {
      ...form,
      id: form.id || uid('expense'),
      amount: toNumber(form.amount),
      createdAt: form.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    });
    setForm(blankExpense());
  }

  return (
    <section className="splitPage">
      <FormPanel title={form.id ? 'Edit expense' : 'Add spending / expense'} onSubmit={submit} onReset={() => setForm(blankExpense())}>
        <Field label="Expense title" value={form.title} onChange={(v) => setForm({ ...form, title: v })} required />
        <div className="formGrid2">
          <Select label="Category" value={form.category} onChange={(v) => setForm({ ...form, category: v })} options={expenseCategories.map((c) => [c, c])} />
          <Select label="Payment method" value={form.paymentMethod} onChange={(v) => setForm({ ...form, paymentMethod: v })} options={paymentMethods.map((m) => [m, m])} />
        </div>
        <div className="formGrid2">
          <Field label="Amount" type="number" value={form.amount} onChange={(v) => setForm({ ...form, amount: v })} />
          <Field label="Expense date" type="date" value={form.expenseDate} onChange={(v) => setForm({ ...form, expenseDate: v })} />
        </div>
        <Field label="Vendor / person" value={form.vendor} onChange={(v) => setForm({ ...form, vendor: v })} />
        <TextArea label="Notes" value={form.notes} onChange={(v) => setForm({ ...form, notes: v })} />
      </FormPanel>
      <div className="panel tablePanel">
        <div className="panelHeader"><h3>Expenses</h3><span>{filtered.length} records</span></div>
        <table>
          <thead><tr><th>Date</th><th>Title</th><th>Category</th><th>Method</th><th>Amount</th><th>Actions</th></tr></thead>
          <tbody>
            {filtered.map((e) => (
              <tr key={e.id}>
                <td>{formatDate(e.expenseDate)}</td>
                <td><strong>{e.title}</strong><small>{e.vendor || e.notes}</small></td>
                <td>{e.category}</td>
                <td>{e.paymentMethod || '-'}</td>
                <td><strong>{formatMoney(e.amount)}</strong></td>
                <td className="rowActions"><button className="small" onClick={() => setForm(e)}>Edit</button><button className="small dangerBtn" onClick={() => removeRecord('expenses', e.id)}>Delete</button></td>
              </tr>
            ))}
            {!filtered.length && <tr><td colSpan="6" className="emptyCell">No expenses yet.</td></tr>}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function Followups({ data, query, saveRecord, removeRecord }) {
  const [form, setForm] = useState(blankFollowup());
  const [status, setStatus] = useState('Open');
  const filtered = data.followups.filter((f) => {
    const statusOk = status === 'All' || f.status === status;
    return statusOk && matches(query, [getClientName(data, f.clientId), f.type, f.priority, f.status, f.notes, f.result]);
  }).sort((a, b) => String(a.dueDate).localeCompare(String(b.dueDate)));

  function submit(e) {
    e.preventDefault();
    if (!form.clientId) return;
    saveRecord('followups', {
      ...form,
      id: form.id || uid('followup'),
      createdAt: form.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      completedAt: form.status === 'Done' ? (form.completedAt || new Date().toISOString()) : '',
    });
    setForm(blankFollowup());
  }

  function markDone(followup) {
    saveRecord('followups', { ...followup, status: 'Done', completedAt: new Date().toISOString(), updatedAt: new Date().toISOString() });
  }

  function snooze(followup, days = 3) {
    saveRecord('followups', { ...followup, status: 'Snoozed', dueDate: addDays(todayISO(), days), updatedAt: new Date().toISOString() });
  }

  return (
    <section className="splitPage">
      <FormPanel title={form.id ? 'Edit follow-up' : 'Add follow-up'} onSubmit={submit} onReset={() => setForm(blankFollowup())}>
        <Select label="Client" value={form.clientId} onChange={(v) => setForm({ ...form, clientId: v })} options={data.clients.map((c) => [c.id, `${c.name} ${c.phone ? `· ${c.phone}` : ''}`])} required />
        <Select label="Linked order" value={form.orderId} onChange={(v) => setForm({ ...form, orderId: v })} options={data.orders.map((o) => [o.id, `${getClientName(data, o.clientId)} - ${getProductName(data, o.productId, o.productName)}`])} />
        <div className="formGrid2">
          <Select label="Type" value={form.type} onChange={(v) => setForm({ ...form, type: v })} options={followupTypes.map((t) => [t, t])} />
          <Select label="Priority" value={form.priority} onChange={(v) => setForm({ ...form, priority: v })} options={priorities.map((p) => [p, p])} />
        </div>
        <div className="formGrid2">
          <Field label="Due date" type="date" value={form.dueDate} onChange={(v) => setForm({ ...form, dueDate: v })} />
          <Select label="Status" value={form.status} onChange={(v) => setForm({ ...form, status: v })} options={followupStatuses.map((s) => [s, s])} />
        </div>
        <TextArea label="Notes" value={form.notes} onChange={(v) => setForm({ ...form, notes: v })} />
        <TextArea label="Result / response" value={form.result} onChange={(v) => setForm({ ...form, result: v })} />
      </FormPanel>

      <div className="panel tablePanel">
        <div className="panelHeader">
          <div><h3>Follow-up board</h3><p>{filtered.length} records</p></div>
          <select value={status} onChange={(e) => setStatus(e.target.value)}>{['All', ...followupStatuses].map((s) => <option key={s}>{s}</option>)}</select>
        </div>
        <table>
          <thead><tr><th>Due</th><th>Client</th><th>Type</th><th>Priority</th><th>Status</th><th>Actions</th></tr></thead>
          <tbody>
            {filtered.map((f) => {
              const client = getClient(data, f.clientId);
              const overdue = new Date(`${f.dueDate}T00:00:00`) < new Date(`${todayISO()}T00:00:00`) && f.status !== 'Done';
              return (
                <tr key={f.id}>
                  <td>{formatDate(f.dueDate)}<small>{overdue ? 'Overdue' : ''}</small></td>
                  <td><strong>{client?.name || 'Unknown client'}</strong><small>{f.notes}</small></td>
                  <td>{f.type}</td>
                  <td><Pill tone={f.priority === 'Urgent' ? 'bad' : f.priority === 'High' ? 'warn' : ''}>{f.priority}</Pill></td>
                  <td><Pill tone={f.status === 'Done' ? 'good' : overdue ? 'bad' : f.status === 'Snoozed' ? 'warn' : ''}>{f.status}</Pill></td>
                  <td className="rowActions">
                    {client && whatsappLink(client.phone) && <a className="buttonLike small secondary" href={whatsappLink(client.phone, f.notes || `Salam ${client.name}, follow-up reminder.`)} target="_blank" rel="noreferrer">WhatsApp</a>}
                    <button className="small" onClick={() => setForm(f)}>Edit</button>
                    {f.status !== 'Done' && <button className="small" onClick={() => markDone(f)}>Done</button>}
                    {f.status !== 'Done' && <button className="small secondary" onClick={() => snooze(f)}>Snooze</button>}
                    <button className="small dangerBtn" onClick={() => removeRecord('followups', f.id)}>Delete</button>
                  </td>
                </tr>
              );
            })}
            {!filtered.length && <tr><td colSpan="6" className="emptyCell">No follow-ups yet.</td></tr>}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function Renewals({ data, saveMultiple, saveRecord, setActiveTab }) {
  const stats = calculateDashboard(data, todayISO().slice(0, 7));
  const all = [...stats.expired, ...stats.expiringSoon].filter((order, index, arr) => arr.findIndex((o) => o.id === order.id) === index);

  function renew(order) {
    const product = data.products.find((p) => p.id === order.productId);
    const amounts = buildOrderAmounts(product, order.quantity || 1, 0);
    const newOrder = {
      ...order,
      id: uid('order'),
      deliveryDate: todayISO(),
      expiryDate: addDays(todayISO(), product?.durationDays || 30),
      totalAmount: amounts.totalAmount,
      costAmount: amounts.costAmount,
      paidAmount: 0,
      remainingAmount: amounts.totalAmount,
      paymentStatus: 'Unpaid',
      orderStatus: 'Pending',
      notes: `Renewal created from order ${order.id}`,
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
    };
    const oldOrder = { ...order, orderStatus: 'Renewed', updatedAt: new Date().toISOString() };
    const records = [{ table: 'orders', record: oldOrder }, { table: 'orders', record: newOrder }];
    if (product && isStockTracked(product)) {
      records.push({ table: 'products', record: { ...product, stockQty: Math.max(toNumber(product.stockQty) - toNumber(newOrder.quantity), 0), updatedAt: new Date().toISOString() } });
    }
    records.push({
      table: 'followups',
      record: {
        id: uid('followup'),
        clientId: newOrder.clientId,
        orderId: newOrder.id,
        type: 'Renewal',
        priority: 'High',
        dueDate: subtractDays(newOrder.expiryDate, 3),
        status: 'Open',
        notes: `Renewal reminder for ${newOrder.productName}. Expiry: ${formatDate(newOrder.expiryDate)}`,
        result: '',
        createdAt: new Date().toISOString(),
        updatedAt: new Date().toISOString(),
        completedAt: '',
      },
    });
    saveMultiple(records);
    setActiveTab('orders');
  }

  function markContacted(order) {
    saveRecord('followups', {
      id: uid('followup'),
      clientId: order.clientId,
      orderId: order.id,
      type: 'Renewal',
      priority: 'High',
      dueDate: todayISO(),
      status: 'Done',
      notes: `Renewal follow-up contacted for ${getProductName(data, order.productId, order.productName)}`,
      result: 'Contacted from renewals board',
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString(),
      completedAt: new Date().toISOString(),
    });
  }

  return (
    <section className="panel wideTable">
      <div className="panelHeader"><div><h3>Renewal engine</h3><p>Expired aur next 7 days expiry wale clients. Renew par click karne se same client ke under new order banega.</p></div></div>
      <table>
        <thead><tr><th>Client</th><th>Phone</th><th>Product</th><th>Delivery</th><th>Expiry</th><th>Amount</th><th>Status</th><th>Action</th></tr></thead>
        <tbody>
          {all.map((o) => {
            const client = data.clients.find((c) => c.id === o.clientId);
            const expired = new Date(`${o.expiryDate}T00:00:00`) < new Date(`${todayISO()}T00:00:00`);
            return (
              <tr key={o.id}>
                <td><strong>{client?.name || 'Unknown client'}</strong><small>{client?.email}</small></td>
                <td>{client?.phone || '-'}</td>
                <td>{getProductName(data, o.productId, o.productName)}</td>
                <td>{formatDate(o.deliveryDate)}</td>
                <td>{formatDate(o.expiryDate)}</td>
                <td>{formatMoney(o.totalAmount)}</td>
                <td><Pill tone={expired ? 'bad' : 'warn'}>{expired ? 'Expired' : 'Expiring soon'}</Pill></td>
                <td className="rowActions">
                  {client && whatsappLink(client.phone) && <a className="buttonLike small secondary" href={whatsappLink(client.phone, `Salam ${client.name}, aapka ${getProductName(data, o.productId, o.productName)} renewal due hai.`)} target="_blank" rel="noreferrer">WhatsApp</a>}
                  <button className="small secondary" onClick={() => markContacted(o)}>Contacted</button>
                  <button className="small" onClick={() => renew(o)}>Create renewal</button>
                </td>
              </tr>
            );
          })}
          {!all.length && <tr><td colSpan="8" className="emptyCell">No renewal follow-up needed right now.</td></tr>}
        </tbody>
      </table>
    </section>
  );
}

function Reports({ data, selectedMonth, setSelectedMonth }) {
  const months = uniqueMonths(data);
  const stats = calculateDashboard(data, selectedMonth);
  const products = productPerformance(data, stats.orders);
  const clients = clientPerformance(data, stats.orders);
  const categorySpend = expenseBreakdown(stats.expenses);
  const methods = paymentMethodBreakdown(stats.payments);
  const trends = trendData(data, selectedMonth, 6);
  const outstanding = data.orders
    .filter((o) => Math.max(toNumber(o.totalAmount) - toNumber(o.paidAmount), 0) > 0 && !['Renewed', 'Cancelled'].includes(o.orderStatus))
    .sort((a, b) => Math.max(toNumber(b.totalAmount) - toNumber(b.paidAmount), 0) - Math.max(toNumber(a.totalAmount) - toNumber(a.paidAmount), 0));

  return (
    <section className="pageGrid">
      <div className="panel wide">
        <div className="panelHeader">
          <div><h3>Executive monthly report</h3><p>Income, expenses, product performance, outstanding dues.</p></div>
          <div className="buttonRow">
            <select value={selectedMonth} onChange={(e) => setSelectedMonth(e.target.value)}>{months.map((m) => <option key={m} value={m}>{monthLabel(m)}</option>)}</select>
            <button className="secondary" onClick={() => printReport(data, selectedMonth)}>Print report</button>
          </div>
        </div>
        <div className="cards">
          <StatCard label="Sales value" value={formatMoney(stats.sales)} />
          <StatCard label="Received" value={formatMoney(stats.income)} tone="good" />
          <StatCard label="Product cost" value={formatMoney(stats.costOfOrders)} tone="warn" />
          <StatCard label="Other expenses" value={formatMoney(stats.extraExpenses)} tone="warn" />
          <StatCard label="Net profit" value={formatMoney(stats.profit)} tone={stats.profit >= 0 ? 'good' : 'bad'} />
          <StatCard label="Pending balance" value={formatMoney(stats.pendingAmount)} tone={stats.pendingAmount ? 'warn' : 'good'} />
        </div>
      </div>

      <div className="panel">
        <div className="panelHeader"><h3>Monthly trend</h3></div>
        <div className="statusBars">
          {trends.map((t) => <Progress key={t.key} label={`${t.label} profit`} value={t.profit} max={Math.max(...trends.map((x) => Math.abs(x.profit)), 1)} money />)}
        </div>
      </div>

      <div className="panel">
        <div className="panelHeader"><h3>Expense categories</h3></div>
        <ListOrEmpty empty="No expenses this month.">
          {categorySpend.map((item) => <RankRow key={item.label} title={item.label} value={formatMoney(item.value)} meta={`${stats.extraExpenses ? Math.round((item.value / stats.extraExpenses) * 100) : 0}% of spending`} />)}
        </ListOrEmpty>
      </div>

      <div className="panel">
        <div className="panelHeader"><h3>Payment methods</h3></div>
        <ListOrEmpty empty="No payments this month.">
          {methods.map((item) => <RankRow key={item.label} title={item.label} value={formatMoney(item.value)} meta={`${stats.income ? Math.round((item.value / stats.income) * 100) : 0}% of received`} />)}
        </ListOrEmpty>
      </div>

      <div className="panel">
        <div className="panelHeader"><h3>Top clients</h3></div>
        <ListOrEmpty empty="No client sales this month.">
          {clients.slice(0, 7).map((c) => <RankRow key={c.id} title={c.name} value={formatMoney(c.sales)} meta={`${c.orders} orders · due ${formatMoney(c.due)}`} />)}
        </ListOrEmpty>
      </div>

      <div className="panel wide tablePanel">
        <div className="panelHeader"><h3>Product performance in {monthLabel(selectedMonth)}</h3></div>
        <table>
          <thead><tr><th>Product</th><th>Orders</th><th>Qty</th><th>Sales</th><th>Cost</th><th>Gross profit</th></tr></thead>
          <tbody>
            {products.map((p) => <tr key={p.name}><td><strong>{p.name}</strong></td><td>{p.orders}</td><td>{formatNumber(p.qty)}</td><td>{formatMoney(p.sales)}</td><td>{formatMoney(p.cost)}</td><td>{formatMoney(p.profit)}</td></tr>)}
            {!products.length && <tr><td colSpan="6" className="emptyCell">No product sales in this month.</td></tr>}
          </tbody>
        </table>
      </div>

      <div className="panel wide tablePanel">
        <div className="panelHeader"><h3>Outstanding payments</h3></div>
        <table>
          <thead><tr><th>Client</th><th>Product</th><th>Delivery</th><th>Total</th><th>Paid</th><th>Due</th></tr></thead>
          <tbody>
            {outstanding.map((o) => {
              const due = Math.max(toNumber(o.totalAmount) - toNumber(o.paidAmount), 0);
              return <tr key={o.id}><td>{getClientName(data, o.clientId)}</td><td>{getProductName(data, o.productId, o.productName)}</td><td>{formatDate(o.deliveryDate)}</td><td>{formatMoney(o.totalAmount)}</td><td>{formatMoney(o.paidAmount)}</td><td><strong>{formatMoney(due)}</strong></td></tr>;
            })}
            {!outstanding.length && <tr><td colSpan="6" className="emptyCell">No outstanding payments.</td></tr>}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function Settings({ data, replaceDataset, pushSetup, sync }) {
  const fileRef = useRef(null);

  function exportExcel() {
    const workbook = XLSX.utils.book_new();
    Object.entries(data).forEach(([table, rows]) => {
      const sheet = XLSX.utils.json_to_sheet(rows);
      XLSX.utils.book_append_sheet(workbook, sheet, table);
    });
    XLSX.writeFile(workbook, `zmt-business-dashboard-${todayISO()}.xlsx`);
  }

  function exportJson() {
    const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `zmt-dashboard-backup-${todayISO()}.json`;
    link.click();
    URL.revokeObjectURL(url);
  }

  async function importFile(event) {
    const file = event.target.files?.[0];
    if (!file) return;
    const confirmed = window.confirm('Import karne se current data replace ho jayega. Continue? Backup export pehle kar lena better hai.');
    if (!confirmed) return;
    const ext = file.name.split('.').pop().toLowerCase();
    if (ext === 'json') {
      const text = await file.text();
      replaceDataset(JSON.parse(text));
      return;
    }
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array' });
    const imported = { ...emptyData };
    Object.keys(imported).forEach((table) => {
      const sheetName = workbook.SheetNames.find((name) => name.toLowerCase() === table.toLowerCase());
      if (sheetName) imported[table] = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { defval: '' });
    });
    replaceDataset(imported);
  }

  return (
    <section className="pageGrid">
      <div className="panel wide">
        <div className="panelHeader"><div><h3>Google Sheets sync</h3><p>Apps Script URL/token .env me add karne ke baad yahan setup/sync test karo.</p></div></div>
        <div className="settingsGrid">
          <InfoLine label="Mode" value={sync.connected ? 'Google Sheets connected' : 'Local browser storage'} />
          <InfoLine label="Last sync" value={sync.lastSynced || 'Not synced yet'} />
          <InfoLine label="Status" value={sync.message} />
        </div>
        <div className="buttonRow">
          <button onClick={pushSetup} disabled={!isSheetsConfigured() || sync.loading}>Create/Update Google Sheet tabs</button>
        </div>
      </div>

      <div className="panel">
        <h3>Backup / Excel</h3>
        <p>Excel workbook me clients, products, orders, payments, expenses aur followups alag sheets me export honge.</p>
        <div className="buttonStack">
          <button onClick={exportExcel}>Export Excel</button>
          <button className="secondary" onClick={exportJson}>Export JSON backup</button>
          <button className="secondary" onClick={() => fileRef.current.click()}>Import Excel / JSON</button>
          <input ref={fileRef} type="file" accept=".xlsx,.xls,.json" hidden onChange={importFile} />
        </div>
      </div>

      <div className="panel">
        <h3>Data summary</h3>
        <div className="settingsGrid">
          <InfoLine label="Clients" value={data.clients.length} />
          <InfoLine label="Products" value={data.products.length} />
          <InfoLine label="Orders" value={data.orders.length} />
          <InfoLine label="Payments" value={data.payments.length} />
          <InfoLine label="Expenses" value={data.expenses.length} />
          <InfoLine label="Follow-ups" value={data.followups.length} />
        </div>
      </div>

      <div className="panel wide">
        <h3>Pro features included</h3>
        <div className="featureGrid">
          <Feature title="Client 360" text="Client history, total sales, due balance, WhatsApp/email quick actions." />
          <Feature title="Inventory alerts" text="Optional stock quantity, low-stock threshold, and auto decrement on new order." />
          <Feature title="Renewal engine" text="30-day product expiry, auto renewal reminders and create-renewal flow." />
          <Feature title="Follow-up board" text="Payment, renewal, delivery and call followups with due dates and priorities." />
          <Feature title="Finance reports" text="Monthly sales, cash received, costs, expenses, profit, trends and ledgers." />
          <Feature title="Backup safety" text="Excel and JSON import/export so data can be recovered/moved anytime." />
        </div>
      </div>
    </section>
  );
}

function StatCard({ label, value, hint = '', tone = '' }) {
  return <div className={`statCard ${tone}`}><span>{label}</span><strong>{value}</strong>{hint && <small>{hint}</small>}</div>;
}

function Progress({ label, value, max, money = false }) {
  const width = `${Math.min(100, Math.round((Math.abs(toNumber(value)) / Math.max(Math.abs(toNumber(max)), 1)) * 100))}%`;
  return <div className="progressWrap"><div className="progressLabel"><span>{label}</span><b>{money ? formatMoney(value) : value}</b></div><div className="progress"><div className={toNumber(value) < 0 ? 'negative' : ''} style={{ width }} /></div></div>;
}

function FormPanel({ title, children, onSubmit, onReset }) {
  return (
    <form className="panel formPanel" onSubmit={onSubmit}>
      <div className="panelHeader"><h3>{title}</h3></div>
      {children}
      <div className="buttonRow"><button type="submit">Save record</button><button type="button" className="secondary" onClick={onReset}>Clear</button></div>
    </form>
  );
}

function Field({ label, value, onChange, type = 'text', required = false, placeholder = '' }) {
  return <label className="field"><span>{label}</span><input type={type} value={value ?? ''} placeholder={placeholder} onChange={(e) => onChange(e.target.value)} required={required} /></label>;
}

function TextArea({ label, value, onChange }) {
  return <label className="field"><span>{label}</span><textarea value={value ?? ''} onChange={(e) => onChange(e.target.value)} rows="3" /></label>;
}

function Select({ label, value, onChange, options, required = false }) {
  return (
    <label className="field"><span>{label}</span><select value={value ?? ''} onChange={(e) => onChange(e.target.value)} required={required}>
      <option value="">Select...</option>
      {options.map(([id, text]) => <option key={id} value={id}>{text}</option>)}
    </select></label>
  );
}

function Pill({ children, tone = '' }) {
  return <span className={`pill ${tone}`}>{children}</span>;
}

function InfoLine({ label, value }) {
  return <div className="infoLine"><span>{label}</span><strong>{value}</strong></div>;
}

function ListOrEmpty({ children, empty }) {
  const list = React.Children.toArray(children).filter(Boolean);
  if (!list.length) return <p className="emptyText">{empty}</p>;
  return <div className="miniList">{list}</div>;
}

function RankRow({ title, value, meta }) {
  return <div className="miniRow"><div><strong>{title}</strong><span>{meta}</span></div><b>{value}</b></div>;
}

function ActionRow({ title, meta, tone = '' }) {
  return <div className={`miniRow action ${tone}`}><div><strong>{title}</strong><span>{meta}</span></div><Pill tone={tone}>{tone === 'bad' ? 'Urgent' : tone === 'warn' ? 'Due' : 'OK'}</Pill></div>;
}

function Feature({ title, text }) {
  return <div className="feature"><strong>{title}</strong><span>{text}</span></div>;
}

function upsertLocal(items, record) {
  const exists = items.some((item) => item.id === record.id);
  if (exists) return items.map((item) => item.id === record.id ? record : item);
  return [record, ...items];
}

function matches(query, values) {
  if (!query.trim()) return true;
  const q = query.toLowerCase();
  return values.some((value) => String(value || '').toLowerCase().includes(q));
}

function escapeHtml(value) {
  return String(value ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&#039;');
}

function printInvoice(order, data) {
  const client = getClient(data, order.clientId);
  const product = getProductName(data, order.productId, order.productName);
  const due = Math.max(toNumber(order.totalAmount) - toNumber(order.paidAmount), 0);
  const html = `<!doctype html><html><head><title>Invoice</title><style>
    body{font-family:Arial,sans-serif;padding:36px;color:#111827} .top{display:flex;justify-content:space-between;align-items:start;border-bottom:2px solid #111827;padding-bottom:18px;margin-bottom:28px}
    h1{margin:0;font-size:34px}.muted{color:#6b7280}.box{border:1px solid #e5e7eb;border-radius:14px;padding:16px;margin:16px 0}
    table{width:100%;border-collapse:collapse;margin-top:20px}td,th{border-bottom:1px solid #e5e7eb;padding:12px;text-align:left}.total{font-size:20px;font-weight:700}
    @media print{button{display:none}}
  </style></head><body>
    <button onclick="window.print()">Print</button>
    <div class="top"><div><h1>Invoice</h1><p class="muted">Order ID: ${escapeHtml(order.id)}</p></div><div><strong>ZMT Business</strong><br/><span class="muted">${escapeHtml(formatDate(todayISO()))}</span></div></div>
    <div class="box"><strong>Client</strong><br/>${escapeHtml(client?.name || 'Unknown client')}<br/>${escapeHtml(client?.phone || '')}<br/>${escapeHtml(client?.email || '')}</div>
    <table><thead><tr><th>Product</th><th>Qty</th><th>Delivery</th><th>Expiry</th><th>Amount</th></tr></thead>
    <tbody><tr><td>${escapeHtml(product)}</td><td>${escapeHtml(order.quantity)}</td><td>${escapeHtml(formatDate(order.deliveryDate))}</td><td>${escapeHtml(formatDate(order.expiryDate))}</td><td>${escapeHtml(formatMoney(order.totalAmount))}</td></tr></tbody></table>
    <div class="box"><p>Total: <span class="total">${escapeHtml(formatMoney(order.totalAmount))}</span></p><p>Paid: ${escapeHtml(formatMoney(order.paidAmount))}</p><p>Due: ${escapeHtml(formatMoney(due))}</p><p>Status: ${escapeHtml(order.paymentStatus)} / ${escapeHtml(order.orderStatus)}</p></div>
  </body></html>`;
  const win = window.open('', '_blank');
  if (win) {
    win.document.write(html);
    win.document.close();
  }
}

function printReport(data, selectedMonth) {
  const stats = calculateDashboard(data, selectedMonth);
  const products = productPerformance(data, stats.orders).slice(0, 10);
  const html = `<!doctype html><html><head><title>Monthly Report</title><style>
    body{font-family:Arial,sans-serif;padding:36px;color:#111827} h1{margin:0 0 8px}.cards{display:grid;grid-template-columns:repeat(3,1fr);gap:12px;margin:20px 0}.card{border:1px solid #e5e7eb;border-radius:14px;padding:14px}.card span{color:#6b7280}.card strong{display:block;font-size:22px;margin-top:6px}
    table{width:100%;border-collapse:collapse;margin-top:20px}td,th{border-bottom:1px solid #e5e7eb;padding:10px;text-align:left}@media print{button{display:none}}
  </style></head><body>
    <button onclick="window.print()">Print</button>
    <h1>${escapeHtml(monthLabel(selectedMonth))} Report</h1><p>Generated: ${escapeHtml(formatDate(todayISO()))}</p>
    <div class="cards"><div class="card"><span>Sales</span><strong>${escapeHtml(formatMoney(stats.sales))}</strong></div><div class="card"><span>Received</span><strong>${escapeHtml(formatMoney(stats.income))}</strong></div><div class="card"><span>Profit</span><strong>${escapeHtml(formatMoney(stats.profit))}</strong></div><div class="card"><span>Expenses</span><strong>${escapeHtml(formatMoney(stats.totalExpenses))}</strong></div><div class="card"><span>Pending dues</span><strong>${escapeHtml(formatMoney(stats.pendingAmount))}</strong></div><div class="card"><span>Orders</span><strong>${escapeHtml(stats.orders.length)}</strong></div></div>
    <h2>Top products</h2><table><thead><tr><th>Product</th><th>Qty</th><th>Sales</th><th>Profit</th></tr></thead><tbody>${products.map((p) => `<tr><td>${escapeHtml(p.name)}</td><td>${escapeHtml(p.qty)}</td><td>${escapeHtml(formatMoney(p.sales))}</td><td>${escapeHtml(formatMoney(p.profit))}</td></tr>`).join('')}</tbody></table>
  </body></html>`;
  const win = window.open('', '_blank');
  if (win) {
    win.document.write(html);
    win.document.close();
  }
}
