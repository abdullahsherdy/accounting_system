/* ============================================================
 * Accounting System — pure client-side SPA
 * Data lives in localStorage; seeded from data/seed.json on first run.
 * Excel import/export via SheetJS (global `XLSX`).
 * ============================================================ */

const STORAGE_KEY = 'accounting_app_v2_data';

const State = {
  accounts: [],   // { code: string, name: string }
  entries: [],    // { date, code, dr, cr, journal_no, explanation, cost_centre }
};

/* ---------- escaping + formatting helpers ---------- */
const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({
  '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
}[c]));

const fmt = (n) => {
  const v = Number(n) || 0;
  return v === 0 ? '—' : v.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
};

const toast = (msg, ok = true) => {
  const t = document.getElementById('toast');
  t.textContent = msg;
  t.style.background = ok ? 'var(--accent3)' : 'var(--danger)';
  t.classList.add('show');
  setTimeout(() => t.classList.remove('show'), 2600);
};

/* ---------- persistence ---------- */
function save() {
  localStorage.setItem(STORAGE_KEY, JSON.stringify({
    accounts: State.accounts,
    entries: State.entries,
  }));
}

const SEED_XLSX_PATH = 'data/Accounting_System_Styled.xlsx';

function ensureXLSX() {
  if (typeof XLSX === 'undefined') throw new Error('SheetJS (XLSX) not loaded yet');
}

/**
 * Parse an XLSX ArrayBuffer into { accounts, entries }.
 * Same logic is used for the initial seed load and for user-uploaded files.
 */
function parseWorkbook(arrayBuffer) {
  ensureXLSX();
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: true });

  const accSheet = wb.Sheets['Accounts Codes (2)'] || wb.Sheets[wb.SheetNames[0]];
  const accRows = XLSX.utils.sheet_to_json(accSheet, { header: 1 });
  const accounts = [];
  for (const r of accRows) {
    if (r[0] === undefined || r[0] === null || r[0] === '') continue;
    if (String(r[0]).toLowerCase() === 'code') continue;
    accounts.push({ code: String(r[0]).trim(), name: String(r[1] || '').trim() });
  }

  const entries = [];
  const entSheet = wb.Sheets['Entry'];
  if (entSheet) {
    const rows = XLSX.utils.sheet_to_json(entSheet, { header: 1 });
    let started = false;
    for (const r of rows) {
      if (!started) { if (r[0] === 'Date') started = true; continue; }
      if ((r[0] === undefined || r[0] === null || r[0] === '') &&
          (r[1] === undefined || r[1] === null || r[1] === '')) continue;
      let d = r[0];
      if (d instanceof Date) d = d.toISOString().slice(0, 10);
      else if (typeof d === 'number') {
        const dt = new Date(Date.UTC(1899, 11, 30) + d * 86400000);
        d = dt.toISOString().slice(0, 10);
      }
      entries.push({
        date: String(d || ''),
        code: String(r[1] || '').trim(),
        dr: Number(r[3]) || 0,
        cr: Number(r[4]) || 0,
        journal_no: r[5] || '',
        explanation: r[6] || '',
        cost_centre: r[7] || '',
      });
    }
  }
  return { accounts, entries };
}

async function loadInitial() {
  const stored = localStorage.getItem(STORAGE_KEY);
  if (stored) {
    try {
      const d = JSON.parse(stored);
      State.accounts = d.accounts || [];
      State.entries = d.entries || [];
      return;
    } catch (e) { /* fall through to seed */ }
  }
  // First visit (or cleared data): parse the shipped .xlsx directly in the browser.
  const res = await fetch(SEED_XLSX_PATH, { cache: 'no-store' });
  if (!res.ok) throw new Error(`Failed to fetch ${SEED_XLSX_PATH}: ${res.status}`);
  const buf = await res.arrayBuffer();
  const { accounts, entries } = parseWorkbook(buf);
  State.accounts = accounts;
  State.entries = entries;
  save();
}

function waitForXLSX(timeoutMs = 8000) {
  return new Promise((resolve, reject) => {
    if (typeof XLSX !== 'undefined') return resolve();
    const start = Date.now();
    const iv = setInterval(() => {
      if (typeof XLSX !== 'undefined') { clearInterval(iv); resolve(); }
      else if (Date.now() - start > timeoutMs) { clearInterval(iv); reject(new Error('XLSX failed to load')); }
    }, 50);
  });
}

/* ---------- computations (ported from Python) ---------- */
function accountMap() {
  const m = {};
  for (const a of State.accounts) m[String(a.code).trim()] = a.name;
  return m;
}

function totals() {
  let dr = 0, cr = 0;
  for (const e of State.entries) { dr += Number(e.dr) || 0; cr += Number(e.cr) || 0; }
  return { dr, cr };
}

function computeTrialBalance() {
  const movements = {};
  for (const e of State.entries) {
    const code = String(e.code).trim();
    if (!movements[code]) movements[code] = { dr: 0, cr: 0 };
    movements[code].dr += Number(e.dr) || 0;
    movements[code].cr += Number(e.cr) || 0;
  }
  return State.accounts.map((acc) => {
    const code = String(acc.code).trim();
    const m = movements[code] || { dr: 0, cr: 0 };
    let lvl = 4;
    if (code.length === 1) lvl = 1;
    else if (code.length === 3) lvl = 2;
    else if (code.length === 6) lvl = 3;
    return {
      code, name: acc.name, level: lvl,
      mov_dr: m.dr, mov_cr: m.cr,
      bal_dr: Math.max(m.dr - m.cr, 0),
      bal_cr: Math.max(m.cr - m.dr, 0),
    };
  });
}

function movementsByPrefix(prefixLen) {
  const mov = {};
  for (const e of State.entries) {
    const code = String(e.code).trim();
    const key = code.length >= prefixLen ? code.slice(0, prefixLen) : code;
    if (!mov[key]) mov[key] = { dr: 0, cr: 0 };
    mov[key].dr += Number(e.dr) || 0;
    mov[key].cr += Number(e.cr) || 0;
  }
  return mov;
}

function computeIncomeStatement() {
  const mov = movementsByPrefix(6);
  let revenue = 0, cogs = 0, ga = 0;
  for (const [k, v] of Object.entries(mov)) {
    if (k.startsWith('4')) revenue += (v.cr - v.dr);
    if (k.startsWith('301')) cogs += (v.dr - v.cr);
    if (k.startsWith('302')) ga += (v.dr - v.cr);
  }
  return { revenue, cogs, ga_expenses: ga, net_income: revenue - cogs - ga };
}

function computeBalanceSheet() {
  const mov = movementsByPrefix(3);
  const netDr = (prefix) => Object.entries(mov).reduce(
    (s, [k, v]) => k.startsWith(prefix) ? s + (v.dr - v.cr) : s, 0);
  const netCr = (prefix) => Object.entries(mov).reduce(
    (s, [k, v]) => k.startsWith(prefix) ? s + (v.cr - v.dr) : s, 0);

  const fixed_assets = netDr('101');
  const banks_cash = netDr('102');
  const customers = netDr('103');
  const misc_debtors = netDr('104');
  const inventory = netDr('105');
  const total_assets = fixed_assets + banks_cash + customers + misc_debtors + inventory;

  const capital = netCr('201');
  const non_current_liab = netCr('202');
  const current_liab = netCr('203');
  const { net_income } = computeIncomeStatement();
  const total_liab_equity = capital + non_current_liab + current_liab + net_income;
  const balance_check = total_assets - total_liab_equity;

  return {
    fixed_assets, banks_cash, customers, misc_debtors, inventory, total_assets,
    capital, non_current_liab, current_liab, net_income, total_liab_equity, balance_check,
  };
}

/* ---------- router ---------- */
const routes = {
  '/': renderDashboard,
  '/accounts': renderAccounts,
  '/entries': renderEntries,
  '/trial-balance': renderTrialBalance,
  '/income-statement': renderIncomeStatement,
  '/balance-sheet': renderBalanceSheet,
};

function currentPath() {
  const h = location.hash || '#/';
  return h.replace(/^#/, '').split('?')[0] || '/';
}

function navigate(path) { location.hash = '#' + path; }

function route() {
  const path = currentPath();
  const handler = routes[path] || render404;
  handler();
  document.querySelectorAll('#nav a').forEach((a) => {
    a.classList.toggle('active', a.dataset.route === path);
  });
  window.scrollTo(0, 0);
}

/* ---------- view: dashboard ---------- */
function renderDashboard() {
  const t = totals();
  const balanced = Math.abs(t.dr - t.cr) < 0.01;
  const is_ = computeIncomeStatement();
  const bs = computeBalanceSheet();
  const bsOk = Math.abs(bs.balance_check) < 0.01;

  document.getElementById('main').innerHTML = `
    <div class="topbar">
      <div>
        <h2>لوحة التحكم</h2>
        <div class="topbar-sub">ملخص عام للنظام المحاسبي</div>
      </div>
      <div class="topbar-actions">
        <a href="#/entries" class="btn btn-primary">➕ قيد جديد</a>
      </div>
    </div>
    <div class="content">
      <div class="stat-grid">
        <div class="stat-card" style="--accent-c: var(--accent)">
          <div class="stat-icon">📋</div>
          <div class="stat-val">${State.accounts.length}</div>
          <div class="stat-label">عدد الحسابات</div>
        </div>
        <div class="stat-card" style="--accent-c: var(--accent2)">
          <div class="stat-icon">📝</div>
          <div class="stat-val">${State.entries.length}</div>
          <div class="stat-label">عدد القيود</div>
        </div>
        <div class="stat-card" style="--accent-c: var(--danger)">
          <div class="stat-icon">📤</div>
          <div class="stat-val">${fmt(t.dr)}</div>
          <div class="stat-label">إجمالي مدين</div>
        </div>
        <div class="stat-card" style="--accent-c: var(--accent3)">
          <div class="stat-icon">📥</div>
          <div class="stat-val">${fmt(t.cr)}</div>
          <div class="stat-label">إجمالي دائن</div>
        </div>
        <div class="stat-card" style="--accent-c: var(--accent3)">
          <div class="stat-icon">💰</div>
          <div class="stat-val">${fmt(is_.net_income)}</div>
          <div class="stat-label">صافي الربح</div>
        </div>
        <div class="stat-card" style="--accent-c: ${bsOk ? 'var(--accent3)' : 'var(--danger)'}">
          <div class="stat-icon">${bsOk ? '✅' : '⚠️'}</div>
          <div class="stat-val">${fmt(bs.total_assets)}</div>
          <div class="stat-label">إجمالي الأصول ${bsOk ? '(متوازن)' : '(غير متوازن)'}</div>
        </div>
      </div>

      <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap:16px;">
        <div class="card">
          <div class="card-title">حالة الميزان</div>
          <div class="fin-row">
            <span>الفرق بين المدين والدائن</span>
            <span class="fin-amount ${balanced ? 'amount-zero' : 'amount-dr'}">${fmt(Math.abs(t.dr - t.cr))}</span>
          </div>
          <div class="fin-row">
            <span>الحالة</span>
            <span class="badge ${balanced ? 'badge-ok' : 'badge-err'}">${balanced ? 'متوازن' : 'غير متوازن'}</span>
          </div>
        </div>
        <div class="card">
          <div class="card-title">روابط سريعة</div>
          <div style="display:flex;flex-direction:column;gap:8px;">
            <a href="#/trial-balance" class="btn btn-outline" style="justify-content:center;">عرض ميزان المراجعة</a>
            <a href="#/income-statement" class="btn btn-outline" style="justify-content:center;">📈 قائمة الدخل</a>
            <a href="#/balance-sheet" class="btn btn-outline" style="justify-content:center;">🏦 الميزانية العمومية</a>
          </div>
        </div>
      </div>
    </div>
  `;
}

/* ---------- view: accounts ---------- */
function renderAccounts() {
  const qs = new URLSearchParams(location.hash.split('?')[1] || '');
  const q = qs.get('q') || '';
  const list = q
    ? State.accounts.filter((a) => String(a.code).includes(q) || a.name.includes(q))
    : State.accounts.slice();

  document.getElementById('main').innerHTML = `
    <div class="topbar">
      <div>
        <h2>دليل الحسابات</h2>
        <div class="topbar-sub">${State.accounts.length} حساب في الدليل</div>
      </div>
      <div class="topbar-actions">
        <input type="text" class="search-input" id="acc-search" placeholder="بحث بالكود أو الاسم..." value="${esc(q)}">
        ${q ? '<a href="#/accounts" class="btn btn-outline">✕ مسح</a>' : ''}
        <button class="btn btn-primary" id="btn-add-acc">➕ إضافة حساب</button>
      </div>
    </div>
    <div class="content">
      <div class="card" style="padding:0;">
        <div class="table-wrap">
          <table>
            <thead><tr><th>الكود</th><th>الاسم</th><th>إجراءات</th></tr></thead>
            <tbody>
              ${list.length === 0 ? `<tr><td colspan="3" style="text-align:center;padding:40px;color:var(--muted);">لا توجد نتائج</td></tr>` :
                list.map((a) => `
                  <tr>
                    <td class="mono">${esc(a.code)}</td>
                    <td>${esc(a.name)}</td>
                    <td>
                      <button class="btn btn-outline btn-sm" data-edit="${esc(a.code)}">✏️ تعديل</button>
                      <button class="btn btn-danger btn-sm" data-del="${esc(a.code)}">🗑 حذف</button>
                    </td>
                  </tr>
                `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  `;

  document.getElementById('acc-search').addEventListener('input', (e) => {
    const v = e.target.value.trim();
    location.hash = v ? `#/accounts?q=${encodeURIComponent(v)}` : '#/accounts';
  });

  document.getElementById('btn-add-acc').addEventListener('click', () => openAccountModal());
  document.querySelectorAll('[data-edit]').forEach((b) => b.addEventListener('click', () => {
    const acc = State.accounts.find((a) => String(a.code) === b.dataset.edit);
    openAccountModal(acc);
  }));
  document.querySelectorAll('[data-del]').forEach((b) => b.addEventListener('click', () => deleteAccount(b.dataset.del)));
}

function openAccountModal(existing) {
  const isEdit = !!existing;
  showModal(`
    <h3>${isEdit ? 'تعديل حساب' : 'إضافة حساب جديد'}</h3>
    <div class="form-group">
      <label class="form-label">الكود</label>
      <input type="text" class="form-control" id="acc-code" value="${esc(existing?.code || '')}">
    </div>
    <div class="form-group">
      <label class="form-label">اسم الحساب</label>
      <input type="text" class="form-control" id="acc-name" value="${esc(existing?.name || '')}">
    </div>
    <div class="modal-actions">
      <button class="btn btn-primary" id="acc-save">💾 حفظ</button>
      <button class="btn btn-outline" id="acc-cancel">إلغاء</button>
    </div>
  `);
  document.getElementById('acc-cancel').onclick = closeModal;
  document.getElementById('acc-save').onclick = () => {
    const code = document.getElementById('acc-code').value.trim();
    const name = document.getElementById('acc-name').value.trim();
    if (!code || !name) return toast('الكود والاسم مطلوبان', false);
    if (isEdit) {
      if (code !== existing.code && State.accounts.some((a) => String(a.code) === code)) {
        return toast('الكود موجود بالفعل', false);
      }
      const idx = State.accounts.findIndex((a) => String(a.code) === existing.code);
      State.accounts[idx] = { code, name };
      if (code !== existing.code) {
        for (const e of State.entries) if (String(e.code) === existing.code) e.code = code;
      }
    } else {
      if (State.accounts.some((a) => String(a.code) === code)) return toast('الكود موجود بالفعل', false);
      State.accounts.push({ code, name });
    }
    save();
    closeModal();
    toast(isEdit ? 'تم التعديل' : 'تمت الإضافة');
    route();
  };
}

function deleteAccount(code) {
  if (State.entries.some((e) => String(e.code) === code)) {
    return toast('لا يمكن الحذف — الحساب مستخدم في قيود', false);
  }
  if (!confirm('هل أنت متأكد من حذف هذا الحساب؟')) return;
  State.accounts = State.accounts.filter((a) => String(a.code) !== code);
  save();
  toast('تم الحذف');
  route();
}

/* ---------- view: entries ---------- */
function renderEntries() {
  const qs = new URLSearchParams(location.hash.split('?')[1] || '');
  const code = qs.get('code') || '';
  const list = code ? State.entries.filter((e) => String(e.code) === code) : State.entries.slice();
  const map = accountMap();

  document.getElementById('main').innerHTML = `
    <div class="topbar">
      <div>
        <h2>القيود اليومية</h2>
        <div class="topbar-sub">${list.length} قيد${code ? ` — مفلتر على الكود ${esc(code)}` : ''}</div>
      </div>
      <div class="topbar-actions">
        ${code ? '<a href="#/entries" class="btn btn-outline">✕ إلغاء الفلتر</a>' : ''}
        <button class="btn btn-primary" id="btn-add-entry">➕ قيد جديد</button>
      </div>
    </div>
    <div class="content">
      <div class="card" style="padding:0;">
        <div class="table-wrap">
          <table>
            <thead><tr>
              <th>التاريخ</th><th>الكود</th><th>اسم الحساب</th>
              <th>مدين</th><th>دائن</th><th>رقم القيد</th><th>البيان</th><th>مركز التكلفة</th>
            </tr></thead>
            <tbody>
              ${list.length === 0 ? `<tr><td colspan="8" style="text-align:center;padding:40px;color:var(--muted);">لا توجد قيود</td></tr>` :
                list.map((e) => `
                  <tr>
                    <td class="mono">${esc(e.date)}</td>
                    <td><a href="#/entries?code=${encodeURIComponent(e.code)}" class="mono">${esc(e.code)}</a></td>
                    <td>${esc(map[String(e.code).trim()] || '')}</td>
                    <td class="mono ${(Number(e.dr) || 0) > 0 ? 'amount-dr' : 'amount-zero'}">${fmt(e.dr)}</td>
                    <td class="mono ${(Number(e.cr) || 0) > 0 ? 'amount-cr' : 'amount-zero'}">${fmt(e.cr)}</td>
                    <td class="mono">${esc(e.journal_no)}</td>
                    <td>${esc(e.explanation)}</td>
                    <td>${esc(e.cost_centre)}</td>
                  </tr>
                `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  `;

  document.getElementById('btn-add-entry').addEventListener('click', openEntryModal);
}

function accountOptions(selected) {
  return '<option value=""></option>' +
    State.accounts.map((a) => `<option value="${esc(a.code)}" ${String(a.code) === String(selected) ? 'selected' : ''}>${esc(a.code)} — ${esc(a.name)}</option>`).join('');
}

function entryLineHTML(idx, row = {}) {
  return `
    <div class="entry-line" data-line="${idx}">
      <input type="date" class="form-control" name="date" value="${esc(row.date || '')}">
      <select class="form-control" name="code">${accountOptions(row.code)}</select>
      <input type="number" step="0.01" class="form-control" name="dr" placeholder="مدين" value="${row.dr || ''}">
      <input type="number" step="0.01" class="form-control" name="cr" placeholder="دائن" value="${row.cr || ''}">
      <input type="text" class="form-control" name="explanation" placeholder="البيان" value="${esc(row.explanation || '')}">
      <button type="button" class="entry-line-remove" data-remove="${idx}">✕</button>
    </div>
  `;
}

function openEntryModal() {
  if (State.accounts.length === 0) return toast('أضف حسابات أولاً', false);
  const today = new Date().toISOString().slice(0, 10);
  let nextIdx = 0;
  const makeLine = () => entryLineHTML(nextIdx++, { date: today });

  showModal(`
    <h3>قيد محاسبي جديد</h3>
    <div class="form-row" style="margin-bottom:16px;">
      <div class="form-group" style="margin:0;">
        <label class="form-label">رقم القيد</label>
        <input type="text" class="form-control" id="ent-journal-no">
      </div>
      <div class="form-group" style="margin:0;">
        <label class="form-label">مركز التكلفة</label>
        <input type="text" class="form-control" id="ent-cost-centre">
      </div>
    </div>
    <div id="ent-lines">${makeLine()}${makeLine()}</div>
    <div style="display:flex; justify-content:space-between; align-items:center; margin-top:8px;">
      <button class="btn btn-outline btn-sm" id="ent-add-line">➕ إضافة سطر</button>
      <div class="mono" id="ent-totals" style="font-size:0.85rem;"></div>
    </div>
    <div class="modal-actions">
      <button class="btn btn-primary" id="ent-save">💾 حفظ القيد</button>
      <button class="btn btn-outline" id="ent-cancel">إلغاء</button>
    </div>
  `);

  const linesEl = document.getElementById('ent-lines');
  const totalsEl = document.getElementById('ent-totals');

  const recalc = () => {
    let dr = 0, cr = 0;
    linesEl.querySelectorAll('.entry-line').forEach((ln) => {
      dr += Number(ln.querySelector('[name=dr]').value) || 0;
      cr += Number(ln.querySelector('[name=cr]').value) || 0;
    });
    const bal = Math.abs(dr - cr) < 0.01;
    totalsEl.innerHTML = `مدين: <span class="amount-dr">${fmt(dr)}</span> &nbsp; دائن: <span class="amount-cr">${fmt(cr)}</span> &nbsp; <span class="badge ${bal ? 'badge-ok' : 'badge-err'}">${bal ? 'متوازن' : 'غير متوازن'}</span>`;
  };
  recalc();
  linesEl.addEventListener('input', recalc);
  linesEl.addEventListener('click', (e) => {
    const rm = e.target.closest('[data-remove]');
    if (rm) { rm.closest('.entry-line').remove(); recalc(); }
  });

  document.getElementById('ent-add-line').onclick = () => {
    linesEl.insertAdjacentHTML('beforeend', makeLine());
    recalc();
  };
  document.getElementById('ent-cancel').onclick = closeModal;
  document.getElementById('ent-save').onclick = () => {
    const journal_no = document.getElementById('ent-journal-no').value.trim();
    const cost_centre = document.getElementById('ent-cost-centre').value.trim();
    const rows = [];
    let dr = 0, cr = 0;
    for (const ln of linesEl.querySelectorAll('.entry-line')) {
      const date = ln.querySelector('[name=date]').value;
      const code = ln.querySelector('[name=code]').value.trim();
      const rDr = Number(ln.querySelector('[name=dr]').value) || 0;
      const rCr = Number(ln.querySelector('[name=cr]').value) || 0;
      const explanation = ln.querySelector('[name=explanation]').value.trim();
      if (!code && !rDr && !rCr) continue;
      if (!code || !date) return toast('التاريخ والحساب مطلوبان', false);
      if (rDr === 0 && rCr === 0) return toast('أدخل قيمة مدين أو دائن', false);
      rows.push({ date, code, dr: rDr, cr: rCr, journal_no, explanation, cost_centre });
      dr += rDr; cr += rCr;
    }
    if (rows.length === 0) return toast('لا توجد أسطر لحفظها', false);
    if (Math.abs(dr - cr) >= 0.01) return toast('القيد غير متوازن', false);
    State.entries.push(...rows);
    save();
    closeModal();
    toast(`تم حفظ ${rows.length} سطر`);
    route();
  };
}

/* ---------- view: trial balance ---------- */
function renderTrialBalance() {
  const rows = computeTrialBalance();
  const totalDr = rows.reduce((s, r) => s + r.mov_dr, 0);
  const totalCr = rows.reduce((s, r) => s + r.mov_cr, 0);
  const balDr = rows.reduce((s, r) => s + r.bal_dr, 0);
  const balCr = rows.reduce((s, r) => s + r.bal_cr, 0);

  document.getElementById('main').innerHTML = `
    <div class="topbar">
      <div>
        <h2>ميزان المراجعة</h2>
        <div class="topbar-sub">تحليل شامل بمستويات الحسابات</div>
      </div>
    </div>
    <div class="content">
      <div class="card" style="padding:0;">
        <div class="table-wrap">
          <table>
            <thead><tr>
              <th>الكود</th><th>الاسم</th>
              <th>مدين (حركة)</th><th>دائن (حركة)</th>
              <th>مدين (رصيد)</th><th>دائن (رصيد)</th>
            </tr></thead>
            <tbody>
              ${rows.map((r) => `
                <tr>
                  <td class="mono lvl-${r.level}">${esc(r.code)}</td>
                  <td class="lvl-${r.level}">${esc(r.name)}</td>
                  <td class="mono ${r.mov_dr > 0 ? 'amount-dr' : 'amount-zero'}">${fmt(r.mov_dr)}</td>
                  <td class="mono ${r.mov_cr > 0 ? 'amount-cr' : 'amount-zero'}">${fmt(r.mov_cr)}</td>
                  <td class="mono ${r.bal_dr > 0 ? 'amount-dr' : 'amount-zero'}">${fmt(r.bal_dr)}</td>
                  <td class="mono ${r.bal_cr > 0 ? 'amount-cr' : 'amount-zero'}">${fmt(r.bal_cr)}</td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot>
              <tr style="font-weight:900; background:var(--bg3);">
                <td colspan="2">الإجماليات</td>
                <td class="mono amount-dr">${fmt(totalDr)}</td>
                <td class="mono amount-cr">${fmt(totalCr)}</td>
                <td class="mono amount-dr">${fmt(balDr)}</td>
                <td class="mono amount-cr">${fmt(balCr)}</td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  `;
}

/* ---------- view: income statement ---------- */
function renderIncomeStatement() {
  const d = computeIncomeStatement();
  document.getElementById('main').innerHTML = `
    <div class="topbar">
      <div>
        <h2>قائمة الدخل</h2>
        <div class="topbar-sub">Income Statement</div>
      </div>
    </div>
    <div class="content">
      <div class="card">
        <div class="fin-row section-head">الإيرادات</div>
        <div class="fin-row">
          <span>إجمالي الإيرادات</span>
          <span class="fin-amount amount-cr">${fmt(d.revenue)}</span>
        </div>
        <div class="fin-row section-head">المصروفات</div>
        <div class="fin-row">
          <span>تكلفة البضاعة المباعة (COGS)</span>
          <span class="fin-amount amount-dr">${fmt(d.cogs)}</span>
        </div>
        <div class="fin-row">
          <span>مصروفات عمومية وإدارية</span>
          <span class="fin-amount amount-dr">${fmt(d.ga_expenses)}</span>
        </div>
        <div class="fin-row total">
          <span>إجمالي المصروفات</span>
          <span class="fin-amount">${fmt(d.cogs + d.ga_expenses)}</span>
        </div>
        <div class="fin-row net-income">
          <span>صافي الربح</span>
          <span class="fin-amount">${fmt(d.net_income)}</span>
        </div>
      </div>
    </div>
  `;
}

/* ---------- view: balance sheet ---------- */
function renderBalanceSheet() {
  const d = computeBalanceSheet();
  const ok = Math.abs(d.balance_check) < 0.01;
  document.getElementById('main').innerHTML = `
    <div class="topbar">
      <div>
        <h2>الميزانية العمومية</h2>
        <div class="topbar-sub">Balance Sheet — <span class="badge ${ok ? 'badge-ok' : 'badge-err'}">${ok ? 'متوازنة' : 'غير متوازنة'}</span></div>
      </div>
    </div>
    <div class="content">
      <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap:16px;">
        <div class="card">
          <div class="fin-row section-head">الأصول</div>
          <div class="fin-row"><span>الأصول الثابتة</span><span class="fin-amount">${fmt(d.fixed_assets)}</span></div>
          <div class="fin-row"><span>البنوك والنقدية</span><span class="fin-amount">${fmt(d.banks_cash)}</span></div>
          <div class="fin-row"><span>العملاء</span><span class="fin-amount">${fmt(d.customers)}</span></div>
          <div class="fin-row"><span>مدينون متنوعون</span><span class="fin-amount">${fmt(d.misc_debtors)}</span></div>
          <div class="fin-row"><span>المخزون</span><span class="fin-amount">${fmt(d.inventory)}</span></div>
          <div class="fin-row total"><span>إجمالي الأصول</span><span class="fin-amount">${fmt(d.total_assets)}</span></div>
        </div>
        <div class="card">
          <div class="fin-row section-head">حقوق الملكية والالتزامات</div>
          <div class="fin-row"><span>رأس المال</span><span class="fin-amount">${fmt(d.capital)}</span></div>
          <div class="fin-row"><span>الالتزامات طويلة الأجل</span><span class="fin-amount">${fmt(d.non_current_liab)}</span></div>
          <div class="fin-row"><span>الالتزامات قصيرة الأجل</span><span class="fin-amount">${fmt(d.current_liab)}</span></div>
          <div class="fin-row"><span>صافي الربح</span><span class="fin-amount amount-cr">${fmt(d.net_income)}</span></div>
          <div class="fin-row total"><span>إجمالي الالتزامات وحقوق الملكية</span><span class="fin-amount">${fmt(d.total_liab_equity)}</span></div>
        </div>
      </div>
      <div class="alert ${ok ? 'alert-success' : 'alert-danger'}" style="margin-top:16px;">
        ${ok ? '✅ الميزانية متوازنة' : `⚠️ الميزانية غير متوازنة (فرق: ${fmt(d.balance_check)})`}
      </div>
    </div>
  `;
}

/* ---------- view: 404 ---------- */
function render404() {
  document.getElementById('main').innerHTML = `
    <div class="content">
      <div class="card" style="text-align:center; padding:48px 24px;">
        <div style="font-size:4rem; margin-bottom:12px;">🔍</div>
        <h3 style="font-size:1.4rem; font-weight:900; margin-bottom:8px; color:var(--accent);">الصفحة غير موجودة</h3>
        <p style="color:var(--muted); margin-bottom:24px;">الرابط غير صحيح.</p>
        <a href="#/" class="btn btn-primary">🏠 العودة للوحة التحكم</a>
      </div>
    </div>
  `;
}

/* ---------- modal helpers ---------- */
function showModal(html) {
  const overlay = document.getElementById('modal-overlay');
  document.getElementById('modal').innerHTML = html;
  overlay.classList.add('open');
}
function closeModal() { document.getElementById('modal-overlay').classList.remove('open'); }
document.getElementById('modal-overlay').addEventListener('click', (e) => {
  if (e.target.id === 'modal-overlay') closeModal();
});

/* ---------- Excel import / export / reset ---------- */
function exportExcel() {
  if (typeof XLSX === 'undefined') return toast('مكتبة Excel لم تُحمَّل بعد', false);
  const wb = XLSX.utils.book_new();

  const accountsSheet = XLSX.utils.aoa_to_sheet([
    ['code', 'name'],
    ...State.accounts.map((a) => [a.code, a.name]),
  ]);
  XLSX.utils.book_append_sheet(wb, accountsSheet, 'Accounts Codes (2)');

  const entriesSheet = XLSX.utils.aoa_to_sheet([
    ['Date', 'Code', 'Name', 'DR', 'CR', 'Journal No', 'Explanation', 'Cost Centre'],
    ...State.entries.map((e) => [
      e.date, e.code, accountMap()[String(e.code).trim()] || '',
      e.dr || '', e.cr || '', e.journal_no || '', e.explanation || '', e.cost_centre || '',
    ]),
  ]);
  XLSX.utils.book_append_sheet(wb, entriesSheet, 'Entry');

  XLSX.writeFile(wb, `Accounting_${new Date().toISOString().slice(0, 10)}.xlsx`);
  toast('تم التصدير');
}

function importExcel(file) {
  if (typeof XLSX === 'undefined') return toast('مكتبة Excel لم تُحمَّل بعد', false);
  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      const { accounts, entries } = parseWorkbook(ev.target.result);
      if (!accounts.length) return toast('لا توجد حسابات في الملف', false);
      if (!confirm(`سيتم استبدال البيانات الحالية بـ ${accounts.length} حساب و ${entries.length} قيد. متابعة؟`)) return;
      State.accounts = accounts;
      State.entries = entries;
      save();
      toast('تم الاستيراد بنجاح');
      route();
    } catch (err) {
      console.error(err);
      toast('فشل قراءة الملف', false);
    }
  };
  reader.readAsArrayBuffer(file);
}

function resetData() {
  if (!confirm('سيتم مسح جميع البيانات المحلية والعودة للبيانات الافتراضية. متابعة؟')) return;
  localStorage.removeItem(STORAGE_KEY);
  location.reload();
}

/* ---------- bootstrap ---------- */
(async function init() {
  try {
    await waitForXLSX();
    await loadInitial();
  } catch (err) {
    console.error('Failed to load initial data', err);
    document.getElementById('main').innerHTML = `
      <div class="content">
        <div class="alert alert-danger">
          ⚠️ فشل تحميل البيانات الأولية.<br>
          تأكد من وجود الملف <code>data/Accounting_System_Styled.xlsx</code> ومن اتصال الإنترنت (مطلوب مرة واحدة لتحميل مكتبة SheetJS).
          <br><small style="opacity:0.7">${esc(err.message || err)}</small>
        </div>
      </div>`;
    return;
  }
  window.addEventListener('hashchange', route);
  document.getElementById('btn-export').addEventListener('click', exportExcel);
  document.getElementById('btn-reset').addEventListener('click', resetData);
  document.getElementById('import-input').addEventListener('change', (e) => {
    const f = e.target.files[0];
    if (f) importExcel(f);
    e.target.value = '';
  });
  if (!location.hash) location.hash = '#/';
  route();
})();
