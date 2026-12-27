// ZeraSalon — Cổng Quản Trị Tổng (Super Admin) quản lý tập trung mọi Chủ Salon & kết nối Supabase Cloud
(function () {
  'use strict';

  const Sec = window.ZeraSecurity;
  const Cloud = window.ZeraCloud;
  const SA_AUTH_KEY = 'zerasalon_superadmin_owner_v3';
  const SA_SESSION_KEY = 'zerasalon_superadmin_sess_v1';
  const SA_CLOUD_ID = '__zera_master_auth__';
  const SEPAY_CLOUD_ID = '__zera_sepay_config__';
  const isSystemTenant = (t) => t && (t.id === SA_CLOUD_ID || t.id === SEPAY_CLOUD_ID);
  const EYE_SVG = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>`;

  // Tài khoản Chủ Hệ Thống duy nhất (chỉ lưu mã băm SHA-256 + Salt, tuyệt đối không lưu mật khẩu gốc, KHÔNG cho đăng ký thêm)
  const LOCKED_MASTER_ACCOUNT = {
    username: 'kingbox_tnb',
    salt: 'zera_master_s9k2m7',
    hash: 'bdf22a8c00ee00bf20c8dae044c09ef0dea197df5ffd074645dc81363a8a0b51',
    recoverySalt: 'zera_rec_p4x8v1',
    recoveryHash: '7a91173e2c5cd862db6c80ec0f64b6114628c02572f0f7d953191d5e0dc0ecac',
  };

  function bindPassToggles(el) {
    if (!el) return;
    el.querySelectorAll('.pass-toggle').forEach((btn) => {
      btn.addEventListener('click', () => {
        const inp = btn.parentElement?.querySelector('input');
        if (!inp) return;
        inp.type = inp.type === 'password' ? 'text' : 'password';
        btn.style.color = inp.type === 'text' ? 'var(--primary)' : '';
      });
    });
  }

  async function getSuperAdminAccount() {
    // Ưu tiên lấy bản mới nhất từ Supabase Cloud (nếu Chủ đã đổi mật khẩu trên máy khác)
    if (Cloud && Cloud.isEnabled()) {
      try {
        const cloudRec = await Cloud.fetchTenantByCode(SA_CLOUD_ID);
        if (cloudRec && Array.isArray(cloudRec.users) && cloudRec.users[0]?.hash) {
          localStorage.setItem(SA_AUTH_KEY, JSON.stringify(cloudRec.users[0]));
          return cloudRec.users[0];
        }
      } catch (_) {}
    }
    try {
      const raw = localStorage.getItem(SA_AUTH_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && parsed.username && parsed.hash && parsed.salt) return parsed;
      }
    } catch (_) {}
    return { ...LOCKED_MASTER_ACCOUNT };
  }

  async function saveSuperAdminAccount(acc) {
    localStorage.setItem(SA_AUTH_KEY, JSON.stringify(acc));
    if (Cloud && Cloud.isEnabled()) {
      try {
        await Cloud.upsertTenant({
          id: SA_CLOUD_ID,
          salonCode: SA_CLOUD_ID,
          salonName: '__SYSTEM_MASTER__',
          ownerName: acc.username,
          phone: '',
          plan: 'system',
          status: 'locked',
          expiresAt: '',
          autoLockMinutes: 0,
          users: [acc],
          auditLogs: [],
        });
      } catch (_) {}
    }
  }

  async function verifySuperAdminCredentials(username, pass) {
    const acc = await getSuperAdminAccount();
    if (String(username || '').trim().toLowerCase() !== acc.username.toLowerCase()) return false;
    const h = await Sec.hashPassword(pass, acc.salt);
    return h === acc.hash;
  }

  async function verifySuperAdminPassOnly(pass) {
    const acc = await getSuperAdminAccount();
    const h = await Sec.hashPassword(pass, acc.salt);
    return h === acc.hash;
  }

  const esc = (str) =>
    String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

  const todayISO = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const addDaysISO = (days) => {
    const d = new Date();
    d.setDate(d.getDate() + days);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const formatDateVN = (iso) => {
    if (!iso) return 'Vĩnh viễn';
    const [y, m, d] = String(iso).slice(0, 10).split('-');
    return `${d}/${m}/${y}`;
  };

  const formatMoney = (n) => `${Math.round(Number(n) || 0).toLocaleString('vi-VN')} đ`;

  const addDaysFromISO = (baseISO, days) => {
    const today = todayISO();
    const startStr = baseISO && baseISO > today ? baseISO : today;
    const d = new Date(startStr + 'T00:00:00');
    d.setDate(d.getDate() + Number(days || 30));
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  function showToast(msg, type = 'success') {
    const container = document.getElementById('toast-container');
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    el.textContent = msg;
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transform = 'translateY(8px)';
      el.style.transition = 'all 0.2s ease';
      setTimeout(() => el.remove(), 220);
    }, 2800);
  }

  // Modal helpers (không tự đóng khi click ra ngoài)
  const modalRoot = document.getElementById('modal-root');
  const modalCard = document.getElementById('modal-card');
  const modalTitle = document.getElementById('modal-title');
  const modalBody = document.getElementById('modal-body');
  const modalFooter = document.getElementById('modal-footer');

  function openModal({ title, bodyHTML, footerHTML, wide = false, onOpen }) {
    modalCard.classList.toggle('wide', wide);
    modalTitle.textContent = title;
    modalBody.innerHTML = bodyHTML;
    modalFooter.innerHTML = footerHTML || '';
    modalRoot.classList.remove('hidden');
    if (typeof onOpen === 'function') onOpen(modalBody, modalFooter);
  }

  function closeModal() {
    modalRoot.classList.add('hidden');
    modalBody.innerHTML = '';
    modalFooter.innerHTML = '';
  }

  document.getElementById('modal-close').addEventListener('click', closeModal);

  const ui = {
    tab: 'tenants', // 'tenants' | 'sepay' | 'cloud' | 'security'
    search: '',
    statusFilter: 'all',
    tenants: [],
    orders: [],
    sepayCfg: Cloud ? Cloud.getLocalSePayConfig() : { bankCode: 'MB', accountNo: '', accountName: '', webhookSecret: '' },
    loading: false,
    cloudConnected: false,
  };

  async function loadSePayData() {
    if (!Cloud) return;
    try {
      ui.sepayCfg = await Cloud.fetchSePayConfig();
    } catch (_) {}
    if (Cloud.isEnabled()) {
      try {
        ui.orders = await Cloud.fetchPaymentOrders();
      } catch (_) {
        ui.orders = [];
      }
    }
  }

  async function loadTenants() {
    ui.loading = true;
    await Sec.ensureDefaultTenant();
    const localReg = Sec.loadRegistry();

    if (Cloud && Cloud.isEnabled()) {
      try {
        const cloudList = (await Cloud.fetchAllTenants()).filter((t) => !isSystemTenant(t));
        ui.cloudConnected = true;
        ui.tenants = cloudList;
        Sec.saveRegistry({ tenants: cloudList.length ? cloudList : localReg.tenants.filter((t) => !isSystemTenant(t)) });
        await loadSePayData();
        ui.loading = false;
        return;
      } catch (err) {
        ui.cloudConnected = false;
        showToast(`Không tải được từ Supabase: ${err.message}`, 'error');
      }
    } else {
      ui.cloudConnected = false;
    }

    ui.tenants = (localReg.tenants || []).filter((t) => !isSystemTenant(t));
    ui.loading = false;
  }

  async function saveTenantChange(tenant) {
    const reg = Sec.loadRegistry();
    const idx = reg.tenants.findIndex((t) => t.id === tenant.id);
    if (idx >= 0) reg.tenants[idx] = tenant;
    else reg.tenants.push(tenant);
    Sec.saveRegistry(reg);

    if (Cloud && Cloud.isEnabled()) {
      await Cloud.upsertTenant(tenant);
    }
  }

  async function deleteTenantEverywhere(tenantId) {
    const reg = Sec.loadRegistry();
    reg.tenants = reg.tenants.filter((t) => t.id !== tenantId);
    Sec.saveRegistry(reg);
    localStorage.removeItem(`zerasalon_tenant_${tenantId}`);

    if (Cloud && Cloud.isEnabled()) {
      await Cloud.deleteTenant(tenantId);
    }
  }

  function renderLogin(mode = 'login') {
    const gate = document.getElementById('sa-auth-gate');
    const root = document.getElementById('sa-root');
    root.innerHTML = '';
    gate.classList.remove('hidden');

    // CHỈ CÓ ĐĂNG NHẬP & QUÊN MẬT KHẨU — TUYỆT ĐỐI KHÔNG CÓ ĐĂNG KÝ
    if (mode === 'forgot') {
      gate.innerHTML = `
        <div class="auth-card" style="max-width:400px">
          <div class="auth-brand" style="margin-bottom:18px">
            <div class="brand-mark"><img src="logo.svg" alt="ZeraSalon" class="brand-logo" /></div>
            <div>
              <div class="auth-title">Khôi phục mật khẩu</div>
              <div class="auth-sub">ZeraSalon Admin</div>
            </div>
          </div>
          <form id="sa-forgot-form" class="form-grid" style="grid-template-columns:1fr;gap:12px">
            <div class="form-group">
              <label class="form-label">Tên đăng nhập</label>
              <input class="input" id="f-saf-user" placeholder="Tên đăng nhập của bạn" required />
            </div>
            <div class="form-group">
              <label class="form-label">Mã khôi phục Master</label>
              <input class="input" id="f-saf-code" placeholder="ZERA-XXXX-XXXX" required />
            </div>
            <div class="form-group">
              <label class="form-label">Mật khẩu mới (>= 8 ký tự)</label>
              <div class="pass-wrap">
                <input type="password" class="input" id="f-saf-pass" placeholder="Nhập mật khẩu mới" required />
                <button type="button" class="pass-toggle" title="Hiện / ẩn mật khẩu">${EYE_SVG}</button>
              </div>
            </div>
            <div id="sa-err" class="alert-inline error hidden" style="margin-top:0"></div>
            <button type="submit" class="btn btn-primary btn-full" style="height:44px">Đặt lại mật khẩu</button>
            <button type="button" class="btn btn-secondary btn-full" id="btn-back-salogin">Quay lại đăng nhập</button>
          </form>
        </div>
      `;
      bindPassToggles(gate);
      gate.querySelector('#btn-back-salogin').addEventListener('click', () => renderLogin('login'));
      gate.querySelector('#sa-forgot-form').addEventListener('submit', async (e) => {
        e.preventDefault();
        const err = gate.querySelector('#sa-err');
        const lockMsg = Sec.checkLockoutMessage('superadmin');
        if (lockMsg) { err.textContent = lockMsg; err.classList.remove('hidden'); return; }
        const existingAcc = await getSuperAdminAccount();
        const uname = gate.querySelector('#f-saf-user').value.trim().toLowerCase();
        const code = gate.querySelector('#f-saf-code').value.trim().toUpperCase();
        const newP = gate.querySelector('#f-saf-pass').value;
        if (newP.length < 8) { err.textContent = 'Mật khẩu mới tối thiểu 8 ký tự.'; err.classList.remove('hidden'); return; }
        const h = await Sec.hashPassword(code, existingAcc.recoverySalt);
        if (uname !== existingAcc.username.toLowerCase() || h !== existingAcc.recoveryHash) {
          Sec.recordLoginAttempt('superadmin', false, 5, 10);
          err.textContent = 'Tên đăng nhập hoặc Mã khôi phục không đúng.';
          err.classList.remove('hidden');
          return;
        }
        Sec.recordLoginAttempt('superadmin', true);
        const newSalt = Sec.randomSalt();
        const newHash = await Sec.hashPassword(newP, newSalt);
        const nextCode = Sec.generateRecoveryCode();
        const nextRSalt = Sec.randomSalt();
        const nextRHash = await Sec.hashPassword(nextCode, nextRSalt);
        await saveSuperAdminAccount({
          ...existingAcc,
          salt: newSalt,
          hash: newHash,
          recoverySalt: nextRSalt,
          recoveryHash: nextRHash,
        });
        renderLogin('login');
        showToast('Đặt lại mật khẩu thành công!');
        alert(`Đặt lại mật khẩu thành công!\n\nMã khôi phục Master MỚI của bạn (lưu lại ngay):\n${nextCode}`);
      });
      return;
    }

    gate.innerHTML = `
      <div class="auth-card" style="max-width:400px">
        <div class="auth-brand" style="margin-bottom:20px">
          <div class="brand-mark"><img src="logo.svg" alt="ZeraSalon" class="brand-logo" /></div>
          <div>
            <div class="auth-title">ZeraSalon Admin</div>
            <div class="auth-sub">Quản trị hệ thống</div>
          </div>
        </div>
        <form id="sa-login-form" class="form-grid" style="grid-template-columns:1fr;gap:14px">
          <div class="form-group">
            <label class="form-label">Tên đăng nhập</label>
            <input class="input" id="f-sa-user" placeholder="Nhập tên đăng nhập" autocomplete="username" autofocus required />
          </div>
          <div class="form-group">
            <label class="form-label">Mật khẩu</label>
            <div class="pass-wrap">
              <input type="password" class="input" id="f-sa-pass" placeholder="Nhập mật khẩu" autocomplete="current-password" required />
              <button type="button" class="pass-toggle" title="Hiện / ẩn mật khẩu">${EYE_SVG}</button>
            </div>
          </div>
          <div id="sa-err" class="alert-inline error hidden" style="margin-top:0"></div>
          <button type="submit" class="btn btn-primary btn-full" style="height:44px;font-size:15px">Đăng nhập</button>
          <div style="text-align:center">
            <button type="button" id="btn-sa-forgot" style="border:0;background:none;color:var(--primary);font-size:13px;font-weight:600;cursor:pointer">Quên mật khẩu?</button>
          </div>
        </form>
      </div>
    `;

    bindPassToggles(gate);
    gate.querySelector('#btn-sa-forgot').addEventListener('click', () => renderLogin('forgot'));
    gate.querySelector('#sa-login-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      const err = gate.querySelector('#sa-err');
      const lockMsg = Sec.checkLockoutMessage('superadmin');
      if (lockMsg) { err.textContent = lockMsg; err.classList.remove('hidden'); return; }

      const ok = await verifySuperAdminCredentials(
        gate.querySelector('#f-sa-user').value,
        gate.querySelector('#f-sa-pass').value
      );
      if (!ok) {
        const st = Sec.recordLoginAttempt('superadmin', false, 5, 10);
        const remain = Math.max(0, 5 - st.fails);
        err.textContent = st.lockedUntil
          ? 'Nhập sai quá 5 lần. Tạm khóa 10 phút để bảo mật.'
          : `Sai tên đăng nhập hoặc mật khẩu. (Còn ${remain} lần thử)`;
        err.classList.remove('hidden');
        return;
      }
      Sec.recordLoginAttempt('superadmin', true);
      sessionStorage.setItem(SA_SESSION_KEY, '1');
      await loadTenants();
      renderDashboard();
      showToast('Đăng nhập quản trị thành công!');
    });
  }

  function getTenantStatus(t) {
    if (t.status === 'locked') return { key: 'locked', label: 'Đã khóa', cls: 'badge-cancelled' };
    if (Sec.isTenantExpired(t)) return { key: 'expired', label: 'Hết hạn', cls: 'badge-pending' };
    return { key: 'active', label: 'Đang hoạt động', cls: 'badge-completed' };
  }

  const SCHEMA_SQL_SNIPPET = `create table if not exists public.zera_tenants (
  id text primary key,
  salon_code text unique not null,
  salon_name text not null,
  owner_name text not null,
  phone text default '',
  plan text default 'Dùng thử 14 ngày',
  status text default 'active',
  expires_at date,
  auto_lock_minutes integer default 15,
  users jsonb not null default '[]'::jsonb,
  audit_logs jsonb not null default '[]'::jsonb,
  created_at timestamptz default now(),
  updated_at timestamptz default now()
);

create table if not exists public.zera_salon_states (
  tenant_id text primary key references public.zera_tenants(id) on delete cascade,
  data jsonb not null default '{}'::jsonb,
  updated_at timestamptz default now()
);

alter table public.zera_tenants enable row level security;
alter table public.zera_salon_states enable row level security;

drop policy if exists "zera_tenants_all" on public.zera_tenants;
create policy "zera_tenants_all" on public.zera_tenants for all using (true) with check (true);

drop policy if exists "zera_salon_states_all" on public.zera_salon_states;
create policy "zera_salon_states_all" on public.zera_salon_states for all using (true) with check (true);

create table if not exists public.zera_payment_orders (
  id text primary key,
  order_code text unique not null,
  tenant_id text not null,
  salon_code text not null,
  salon_name text not null,
  plan_key text not null,
  plan_name text not null,
  days integer not null default 30,
  amount integer not null default 99000,
  status text not null default 'pending',
  sepay_tx_id text default '',
  paid_at timestamptz,
  created_at timestamptz default now()
);

alter table public.zera_payment_orders enable row level security;
drop policy if exists "zera_orders_all" on public.zera_payment_orders;
create policy "zera_orders_all" on public.zera_payment_orders for all using (true) with check (true);

grant usage on schema public to anon, authenticated;
grant all on table public.zera_tenants to anon, authenticated;
grant all on table public.zera_salon_states to anon, authenticated;
grant all on table public.zera_payment_orders to anon, authenticated;`;

  function renderDashboard() {
    const gate = document.getElementById('sa-auth-gate');
    gate.classList.add('hidden');
    gate.innerHTML = '';

    const root = document.getElementById('sa-root');
    const all = ui.tenants || [];
    const activeCount = all.filter((t) => getTenantStatus(t).key === 'active').length;
    const lockedOrExpCount = all.filter((t) => getTenantStatus(t).key !== 'active').length;
    const totalUsers = all.reduce((s, t) => s + (t.users || []).length, 0);

    const filtered = all.filter((t) => {
      const st = getTenantStatus(t).key;
      if (ui.statusFilter !== 'all' && st !== ui.statusFilter) return false;
      if (ui.search) {
        const q = ui.search.toLowerCase();
        if (
          !(t.salonName || '').toLowerCase().includes(q) &&
          !(t.salonCode || '').toLowerCase().includes(q) &&
          !(t.ownerName || '').toLowerCase().includes(q) &&
          !(t.phone || '').includes(q)
        ) return false;
      }
      return true;
    });

    let tabBody = '';
    if (ui.tab === 'tenants') {
      tabBody = `
        <div class="kpi-grid">
          <div class="kpi-card">
            <div class="kpi-label">Tổng Chủ Salon đăng ký</div>
            <div class="kpi-value">${all.length}</div>
            <div class="kpi-foot"><strong>${totalUsers}</strong> tài khoản (Chủ + Lễ tân + Thợ)</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Salon đang hoạt động</div>
            <div class="kpi-value" style="color:var(--success)">${activeCount}</div>
            <div class="kpi-foot">Đang trong thời hạn sử dụng</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Bị khóa / Hết hạn</div>
            <div class="kpi-value" style="color:var(--danger)">${lockedOrExpCount}</div>
            <div class="kpi-foot">Cần gia hạn hoặc mở khóa</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Trạng thái Cloud</div>
            <div class="kpi-value" style="font-size:18px;color:${ui.cloudConnected ? 'var(--success)' : 'var(--warn)'}">
              ${ui.cloudConnected ? '● Đã kết nối Supabase' : '○ Đang chạy cục bộ'}
            </div>
            <div class="kpi-foot">${ui.cloudConnected ? 'Đồng bộ thời gian thực đa máy' : 'Vào tab Supabase Cloud để bật đồng bộ'}</div>
          </div>
        </div>

        <div class="toolbar">
          <div class="toolbar-group">
            <div class="search-box">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
              <input class="input" id="sa-search" placeholder="Tìm tên Salon, mã, chủ, SĐT..." value="${esc(ui.search)}" />
            </div>
            <select class="select" id="sa-filter">
              <option value="all" ${ui.statusFilter === 'all' ? 'selected' : ''}>Tất cả trạng thái</option>
              <option value="active" ${ui.statusFilter === 'active' ? 'selected' : ''}>Đang hoạt động</option>
              <option value="expired" ${ui.statusFilter === 'expired' ? 'selected' : ''}>Đã hết hạn</option>
              <option value="locked" ${ui.statusFilter === 'locked' ? 'selected' : ''}>Đã khóa</option>
            </select>
          </div>
          <div class="toolbar-group">
            <button class="btn btn-secondary" id="btn-sa-reload">Tải lại danh sách</button>
            <button class="btn btn-secondary" id="btn-sa-export">Xuất Excel</button>
            <button class="btn btn-primary" id="btn-sa-create">+ Tạo Salon mới</button>
          </div>
        </div>

        <div class="card">
          <div class="table-wrap">
            <table class="table">
              <thead>
                <tr>
                  <th>Mã Salon</th>
                  <th>Tên Salon &amp; Chủ sở hữu</th>
                  <th>Số điện thoại</th>
                  <th>Gói dịch vụ</th>
                  <th>Hạn sử dụng</th>
                  <th class="text-right">Tài khoản</th>
                  <th>Trạng thái</th>
                  <th class="text-right">Thao tác quản trị</th>
                </tr>
              </thead>
              <tbody>
                ${
                  filtered.length === 0
                    ? `<tr><td colspan="8" class="empty-state"><strong>Không có Chủ Salon phù hợp</strong></td></tr>`
                    : filtered
                        .map((t) => {
                          const st = getTenantStatus(t);
                          return `<tr>
                            <td><code>${esc(t.salonCode)}</code></td>
                            <td><div class="fw-600">${esc(t.salonName)}</div><div class="text-small text-muted">Chủ: ${esc(t.ownerName)}</div></td>
                            <td>${esc(t.phone || '—')}</td>
                            <td><span class="badge no-dot badge-regular">${esc(t.plan || 'Dùng thử 14 ngày')}</span></td>
                            <td class="fw-600">${formatDateVN(t.expiresAt)}</td>
                            <td class="text-right">${(t.users || []).length}</td>
                            <td><span class="badge ${st.cls}">${st.label}</span></td>
                            <td>
                              <div class="actions-cell">
                                <button class="btn btn-secondary btn-xs" data-sa-plan="${t.id}">Gia hạn / Gói</button>
                                <button class="btn btn-secondary btn-xs" data-sa-reset="${t.id}">Đặt lại MK</button>
                                <button class="btn ${t.status === 'locked' ? 'btn-success' : 'btn-danger-soft'} btn-xs" data-sa-toggle="${t.id}">${t.status === 'locked' ? 'Mở khóa' : 'Khóa'}</button>
                                ${t.id !== 'zera_demo' ? `<button class="btn btn-danger-soft btn-xs" data-sa-del="${t.id}">Xóa</button>` : ''}
                              </div>
                            </td>
                          </tr>`;
                        })
                        .join('')
                }
              </tbody>
            </table>
          </div>
        </div>
      `;
    } else if (ui.tab === 'sepay') {
      const sp = ui.sepayCfg || { bankCode: 'MB', accountNo: '', accountName: '', webhookSecret: '' };
      const orders = ui.orders || [];
      const paidOrders = orders.filter((o) => o.status === 'paid');
      const pendingOrders = orders.filter((o) => o.status !== 'paid');
      const totalRevenue = paidOrders.reduce((s, o) => s + (Number(o.amount) || 0), 0);
      const banks = ['MB', 'VCB', 'TCB', 'ACB', 'BIDV', 'VPB', 'TPB', 'VIB', 'OCB', 'CTG', 'SHB', 'MSB', 'HDB', 'SACOMBANK'];
      const previewUrl = sp.accountNo
        ? Cloud.buildSePayQRUrl({ bankCode: sp.bankCode, accountNo: sp.accountNo, amount: 99000, orderCode: 'ZERA123456' })
        : '';

      tabBody = `
        <div class="kpi-grid">
          <div class="kpi-card">
            <div class="kpi-label">Tổng doanh thu SePay đã thu</div>
            <div class="kpi-value" style="color:var(--primary)">${formatMoney(totalRevenue)}</div>
            <div class="kpi-foot"><strong>${paidOrders.length}</strong> đơn đã kích hoạt thành công</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Đơn chờ thanh toán</div>
            <div class="kpi-value" style="color:var(--warn)">${pendingOrders.length}</div>
            <div class="kpi-foot">Đang chờ chuyển khoản hoặc duyệt tay</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Đơn giá chuẩn hiện hành</div>
            <div class="kpi-value">99.000 đ</div>
            <div class="kpi-foot">Tháng 99k · 6 Tháng 549k · Năm 990k</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Tài khoản nhận SePay</div>
            <div class="kpi-value" style="font-size:16px;color:${sp.accountNo ? 'var(--success)' : 'var(--danger)'}">
              ${sp.accountNo ? `${esc(sp.bankCode)} · ${esc(sp.accountNo)}` : 'Chưa cấu hình'}
            </div>
            <div class="kpi-foot">${esc(sp.accountName || 'Nhập số tài khoản bên dưới')}</div>
          </div>
        </div>

        <div class="grid-2-1" style="margin-bottom:18px">
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Cấu hình tài khoản ngân hàng nhận tiền SePay</div>
                <div class="card-sub">Đồng bộ tự động lên Supabase Cloud để mọi Chủ Salon quét đúng QR của bạn</div>
              </div>
            </div>
            <div class="card-body">
              <div class="form-grid">
                <div class="form-group">
                  <label class="form-label">Mã Ngân hàng (theo chuẩn SePay) *</label>
                  <select class="select" id="f-sp-bank">
                    ${banks.map((b) => `<option value="${b}" ${sp.bankCode === b ? 'selected' : ''}>${b}</option>`).join('')}
                  </select>
                </div>
                <div class="form-group">
                  <label class="form-label">Số tài khoản ngân hàng *</label>
                  <input class="input" id="f-sp-acc" value="${esc(sp.accountNo)}" placeholder="Ví dụ: 0987654321" />
                </div>
                <div class="form-group">
                  <label class="form-label">Tên Chủ tài khoản (không dấu) *</label>
                  <input class="input" id="f-sp-name" value="${esc(sp.accountName)}" placeholder="NGUYEN VAN A" />
                </div>
                <div class="form-group">
                  <label class="form-label">Webhook API Key (tùy chọn bảo mật)</label>
                  <input class="input" id="f-sp-secret" value="${esc(sp.webhookSecret)}" placeholder="Ví dụ: zera_sepay_2026" />
                </div>
              </div>
              <div style="display:flex;gap:10px;margin-top:14px;flex-wrap:wrap">
                <button class="btn btn-primary" id="btn-sp-save">Lưu cấu hình SePay &amp; Đồng bộ Cloud</button>
                <button class="btn btn-secondary" id="btn-sp-reload">Làm mới đơn thanh toán</button>
              </div>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Xem trước mã VietQR SePay (99.000 đ)</div>
                <div class="card-sub">Thử quét bằng app ngân hàng để kiểm tra đúng STK</div>
              </div>
            </div>
            <div class="card-body" style="text-align:center">
              ${
                previewUrl
                  ? `<img src="${previewUrl}" alt="QR Test SePay" style="width:190px;max-width:100%;border-radius:10px;border:1px solid var(--border);margin:0 auto 8px;display:block" />
                     <div class="text-small text-muted">${esc(sp.bankCode)} · <strong>${esc(sp.accountNo)}</strong> · ${esc(sp.accountName)}</div>`
                  : `<div class="empty-state" style="padding:28px 10px">Nhập Số tài khoản và bấm <strong>Lưu cấu hình SePay</strong> để xem mã QR thật.</div>`
              }
            </div>
          </div>
        </div>

        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Danh sách đơn thanh toán SePay (${orders.length})</div>
              <div class="card-sub">Tự động chuyển sang "Đã thanh toán" khi Webhook SePay nhận tiền, hoặc bấm "Duyệt &amp; Gia hạn ngay" để kích hoạt thủ công</div>
            </div>
          </div>
          <div class="table-wrap">
            <table class="table">
              <thead>
                <tr>
                  <th>Mã đơn (Nội dung CK)</th>
                  <th>Salon</th>
                  <th>Gói cước</th>
                  <th class="text-right">Số tiền</th>
                  <th>Trạng thái</th>
                  <th>Mã GD SePay</th>
                  <th>Ngày tạo</th>
                  <th class="text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                ${
                  orders.length === 0
                    ? `<tr><td colspan="8" class="empty-state"><strong>Chưa có đơn thanh toán nào</strong><br/><span class="text-small text-muted">Khi Chủ Salon bấm "Gia hạn / Nâng cấp gói", đơn sẽ xuất hiện tại đây theo thời gian thực.</span></td></tr>`
                    : orders
                        .map((o) => {
                          const paid = o.status === 'paid';
                          return `<tr>
                            <td><code>${esc(o.order_code)}</code></td>
                            <td><div class="fw-600">${esc(o.salon_name)}</div><div class="text-small text-muted">#${esc(o.salon_code)}</div></td>
                            <td>${esc(o.plan_name)} (+${o.days} ngày)</td>
                            <td class="text-right fw-600" style="color:var(--primary)">${formatMoney(o.amount)}</td>
                            <td><span class="badge ${paid ? 'badge-completed' : 'badge-pending'}">${paid ? 'Đã thanh toán' : 'Chờ thanh toán'}</span></td>
                            <td class="text-small text-muted">${esc(o.sepay_tx_id || '—')}</td>
                            <td class="text-small text-muted">${o.created_at ? formatDateVN(o.created_at) : '—'}</td>
                            <td class="text-right">
                              ${
                                paid
                                  ? `<span class="text-small text-muted">Hoàn tất</span>`
                                  : `<button class="btn btn-success btn-xs" data-sp-approve="${esc(o.id)}">Duyệt &amp; Gia hạn ngay</button>`
                              }
                            </td>
                          </tr>`;
                        })
                        .join('')
                }
              </tbody>
            </table>
          </div>
        </div>
      `;
    } else if (ui.tab === 'cloud') {
      const cfg = Cloud.getConfig();
      tabBody = `
        <div class="grid-2-1">
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Kết nối Supabase Cloud (Quản lý tập trung đa thiết bị)</div>
                <div class="card-sub">Dán Project URL và Anon Public Key từ Supabase Dashboard → Project Settings → API</div>
              </div>
            </div>
            <div class="card-body">
              <div class="form-grid" style="grid-template-columns:1fr;gap:12px">
                <div class="form-group">
                  <label class="form-label">Supabase Project URL *</label>
                  <input class="input" id="f-sb-url" value="${esc(cfg.url)}" placeholder="https://xxxxxxxxxxxx.supabase.co" />
                </div>
                <div class="form-group">
                  <label class="form-label">Supabase Anon Public Key *</label>
                  <input class="input" id="f-sb-key" value="${esc(cfg.anonKey)}" placeholder="eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9..." />
                </div>
                <div style="display:flex;gap:8px;flex-wrap:wrap">
                  <button class="btn btn-primary" id="btn-sb-save">Lưu &amp; Kiểm tra kết nối</button>
                  <button class="btn btn-secondary" id="btn-sb-push-local">Đẩy toàn bộ Salon từ máy lên Cloud</button>
                </div>
                <div class="alert-inline info">
                  <strong>Mẹo thương mại hóa:</strong> Sau khi kiểm tra kết nối thành công, bạn dán 2 dòng <code>url</code> và <code>anonKey</code> này vào file <code>supabase-config.js</code> rồi đẩy lên GitHub/Vercel để <strong>mọi Chủ Salon truy cập website đều tự động kết nối về Supabase của bạn</strong>!
                </div>
              </div>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Bước 1: Tạo bảng trên Supabase</div>
                <div class="card-sub">Copy đoạn SQL này dán vào SQL Editor → bấm Run</div>
              </div>
              <button class="btn btn-secondary btn-xs" id="btn-copy-sql">Sao chép SQL</button>
            </div>
            <div class="card-body">
              <div class="sql-box">${esc(SCHEMA_SQL_SNIPPET)}</div>
            </div>
          </div>
        </div>
      `;
    } else {
      tabBody = `
        <div class="card" style="max-width:560px">
          <div class="card-header">
            <div>
              <div class="card-title">Đổi mật khẩu Super Admin</div>
              <div class="card-sub">Bảo vệ cổng quản trị tổng khỏi truy cập trái phép</div>
            </div>
          </div>
          <div class="card-body">
            <div class="form-grid" style="grid-template-columns:1fr;gap:12px">
              <div class="form-group">
                <label class="form-label">Mật khẩu hiện tại</label>
                <input type="password" class="input" id="f-sa-old" placeholder="••••••" />
              </div>
              <div class="form-group">
                <label class="form-label">Mật khẩu mới (>= 6 ký tự)</label>
                <input type="password" class="input" id="f-sa-new" placeholder="Nhập mật khẩu mạnh" />
              </div>
              <button class="btn btn-primary" id="btn-sa-chgpass">Cập nhật mật khẩu Super Admin</button>
            </div>
          </div>
        </div>
      `;
    }

    root.innerHTML = `
      <header class="sa-topbar">
        <div style="display:flex;align-items:center;gap:12px">
          <div class="brand-mark" style="width:38px;height:38px">
            <img src="logo.svg" alt="ZeraSalon" class="brand-logo" />
          </div>
          <div>
            <div style="font-weight:700;font-size:16px">ZeraSalon Super Admin</div>
            <div style="font-size:12px;color:#9dcbb6">Quản trị toàn bộ Chủ Salon thương mại</div>
          </div>
        </div>
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
          <a href="quanly.html" class="btn btn-secondary btn-sm" style="text-decoration:none">Mở ZeraSalon</a>
          <button class="btn btn-secondary btn-sm" id="btn-sa-logout">Đăng xuất</button>
        </div>
      </header>

      <main class="sa-main">
        <div class="segmented" style="margin-bottom:18px">
          <button class="${ui.tab === 'tenants' ? 'active' : ''}" data-sa-tab="tenants">Danh sách Chủ Salon (${all.length})</button>
          <button class="${ui.tab === 'sepay' ? 'active' : ''}" data-sa-tab="sepay">Thanh toán SePay (${(ui.orders || []).length})</button>
          <button class="${ui.tab === 'cloud' ? 'active' : ''}" data-sa-tab="cloud">Cấu hình Supabase Cloud</button>
          <button class="${ui.tab === 'security' ? 'active' : ''}" data-sa-tab="security">Bảo mật Super Admin</button>
        </div>
        ${tabBody}
      </main>
    `;

    root.querySelector('#btn-sa-logout').addEventListener('click', () => {
      sessionStorage.removeItem(SA_SESSION_KEY);
      renderLogin();
    });

    root.querySelectorAll('[data-sa-tab]').forEach((b) =>
      b.addEventListener('click', () => {
        ui.tab = b.dataset.saTab;
        renderDashboard();
      })
    );

    // Events tab Danh sách Chủ Salon
    const sEl = root.querySelector('#sa-search');
    if (sEl) {
      sEl.addEventListener('input', (e) => {
        ui.search = e.target.value;
        renderDashboard();
        const nf = root.querySelector('#sa-search');
        if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
      });
    }
    const fEl = root.querySelector('#sa-filter');
    if (fEl) fEl.addEventListener('change', (e) => { ui.statusFilter = e.target.value; renderDashboard(); });

    const reloadBtn = root.querySelector('#btn-sa-reload');
    if (reloadBtn) reloadBtn.addEventListener('click', async () => { await loadTenants(); renderDashboard(); showToast('Đã làm mới danh sách Chủ Salon'); });

    const expBtn = root.querySelector('#btn-sa-export');
    if (expBtn) expBtn.addEventListener('click', () => exportTenantsExcel(filtered));

    const createBtn = root.querySelector('#btn-sa-create');
    if (createBtn) createBtn.addEventListener('click', openCreateTenantModal);

    root.querySelectorAll('[data-sa-plan]').forEach((b) =>
      b.addEventListener('click', () => openPlanModal(b.dataset.saPlan))
    );
    root.querySelectorAll('[data-sa-reset]').forEach((b) =>
      b.addEventListener('click', () => openResetOwnerPassModal(b.dataset.saReset))
    );
    root.querySelectorAll('[data-sa-toggle]').forEach((b) =>
      b.addEventListener('click', async () => {
        const t = ui.tenants.find((x) => x.id === b.dataset.saToggle);
        if (!t) return;
        const locking = t.status !== 'locked';
        if (!confirm(`${locking ? 'Khóa' : 'Mở khóa'} salon "${t.salonName}" (${t.salonCode})?`)) return;
        t.status = locking ? 'locked' : 'active';
        try {
          await saveTenantChange(t);
          showToast(locking ? `Đã khóa salon "${t.salonName}"` : `Đã mở khóa salon "${t.salonName}"`);
          renderDashboard();
        } catch (err) {
          showToast(err.message, 'error');
        }
      })
    );
    root.querySelectorAll('[data-sa-del]').forEach((b) =>
      b.addEventListener('click', async () => {
        const t = ui.tenants.find((x) => x.id === b.dataset.saDel);
        if (!t) return;
        if (!confirm(`XÓA VĨNH VIỄN salon "${t.salonName}" (${t.salonCode}) và toàn bộ dữ liệu của salon này?`)) return;
        try {
          await deleteTenantEverywhere(t.id);
          ui.tenants = ui.tenants.filter((x) => x.id !== t.id);
          showToast(`Đã xóa salon "${t.salonName}"`);
          renderDashboard();
        } catch (err) {
          showToast(err.message, 'error');
        }
      })
    );

    // Events tab Thanh toán SePay
    const spSaveBtn = root.querySelector('#btn-sp-save');
    if (spSaveBtn) {
      spSaveBtn.addEventListener('click', async () => {
        const bankCode = root.querySelector('#f-sp-bank').value;
        const accountNo = root.querySelector('#f-sp-acc').value.trim();
        const accountName = root.querySelector('#f-sp-name').value.trim();
        const webhookSecret = root.querySelector('#f-sp-secret').value.trim();
        if (!accountNo) { showToast('Vui lòng nhập Số tài khoản ngân hàng!', 'error'); return; }
        try {
          ui.sepayCfg = await Cloud.saveSePayConfig({ bankCode, accountNo, accountName, webhookSecret });
          showToast('Đã lưu cấu hình SePay và đồng bộ lên Supabase Cloud!');
          renderDashboard();
        } catch (err) {
          showToast(`Lỗi lưu cấu hình SePay: ${err.message}`, 'error');
        }
      });
    }
    const spReloadBtn = root.querySelector('#btn-sp-reload');
    if (spReloadBtn) {
      spReloadBtn.addEventListener('click', async () => {
        await loadSePayData();
        renderDashboard();
        showToast('Đã làm mới danh sách đơn thanh toán SePay');
      });
    }
    root.querySelectorAll('[data-sp-approve]').forEach((b) =>
      b.addEventListener('click', async () => {
        const ord = (ui.orders || []).find((x) => x.id === b.dataset.spApprove);
        if (!ord) return;
        if (!confirm(`Xác nhận đã nhận ${formatMoney(ord.amount)} cho đơn ${ord.order_code} (${ord.salon_name}) và cộng +${ord.days} ngày sử dụng?`)) return;
        try {
          await Cloud.markPaymentOrderPaid(ord.id, 'MANUAL_ADMIN');
          const t = ui.tenants.find((x) => x.id === ord.tenant_id);
          if (t) {
            t.plan = ord.plan_name;
            t.expiresAt = addDaysFromISO(t.expiresAt, ord.days);
            t.status = 'active';
            await saveTenantChange(t);
          }
          await loadTenants();
          renderDashboard();
          showToast(`Đã duyệt đơn ${ord.order_code} và gia hạn cho ${ord.salon_name}!`);
        } catch (err) {
          showToast(`Lỗi duyệt đơn: ${err.message}`, 'error');
        }
      })
    );

    // Events tab Cloud
    const copySqlBtn = root.querySelector('#btn-copy-sql');
    if (copySqlBtn) {
      copySqlBtn.addEventListener('click', async () => {
        try {
          await navigator.clipboard.writeText(SCHEMA_SQL_SNIPPET);
          showToast('Đã sao chép mã SQL! Dán vào Supabase SQL Editor và bấm Run.');
        } catch (_) {
          showToast('Hãy bôi đen và copy đoạn SQL trong khung', 'error');
        }
      });
    }
    const saveSbBtn = root.querySelector('#btn-sb-save');
    if (saveSbBtn) {
      saveSbBtn.addEventListener('click', async () => {
        const url = root.querySelector('#f-sb-url').value.trim();
        const anonKey = root.querySelector('#f-sb-key').value.trim();
        Cloud.saveConfig({ url, anonKey });
        const check = await Cloud.testConnection();
        if (!check.ok) {
          showToast(`Kết nối thất bại: ${check.error}`, 'error');
          return;
        }
        showToast('Kết nối Supabase Cloud thành công!');
        await loadTenants();
        renderDashboard();
      });
    }
    const pushLocalBtn = root.querySelector('#btn-sb-push-local');
    if (pushLocalBtn) {
      pushLocalBtn.addEventListener('click', async () => {
        if (!Cloud.isEnabled()) { showToast('Hãy lưu & kiểm tra kết nối Supabase trước!', 'error'); return; }
        const reg = Sec.loadRegistry();
        try {
          for (const t of reg.tenants) {
            await Cloud.upsertTenant(t);
            const rawState = localStorage.getItem(`zerasalon_tenant_${t.id}`);
            if (rawState) {
              await Cloud.saveSalonStateNow(t.id, JSON.parse(rawState));
            }
          }
          await loadTenants();
          renderDashboard();
          showToast(`Đã đồng bộ ${reg.tenants.length} salon lên Supabase Cloud!`);
        } catch (err) {
          showToast(`Lỗi đồng bộ: ${err.message}`, 'error');
        }
      });
    }

    // Events tab Security
    const chgPassBtn = root.querySelector('#btn-sa-chgpass');
    if (chgPassBtn) {
      chgPassBtn.addEventListener('click', async () => {
        const oldP = root.querySelector('#f-sa-old').value;
        const newP = root.querySelector('#f-sa-new').value;
        if (!(await verifySuperAdminPassOnly(oldP))) { showToast('Mật khẩu hiện tại không đúng!', 'error'); return; }
        if (newP.length < 8) { showToast('Mật khẩu mới tối thiểu 8 ký tự!', 'error'); return; }
        const acc = await getSuperAdminAccount();
        const salt = Sec.randomSalt();
        const hash = await Sec.hashPassword(newP, salt);
        await saveSuperAdminAccount({ ...acc, salt, hash });
        showToast('Đã đổi mật khẩu quản trị và đồng bộ Cloud thành công!');
        renderDashboard();
      });
    }
  }

  function openPlanModal(tenantId) {
    const t = ui.tenants.find((x) => x.id === tenantId);
    if (!t) return;
    openModal({
      title: `Gia hạn & Gói dịch vụ — ${t.salonName}`,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <label class="form-label">Chọn gói dịch vụ</label>
            <select class="select" id="f-pl-preset">
              <option value="trial">Dùng thử 14 ngày — 0 đ (+14 ngày)</option>
              <option value="month" selected>Gói Tháng — 99.000 đ (+30 ngày)</option>
              <option value="6m">Gói 6 Tháng — 549.000 đ (+180 ngày)</option>
              <option value="year">Gói Trọn Năm — 990.000 đ (+365 ngày)</option>
              <option value="lifetime">Gói Vĩnh viễn (Không giới hạn)</option>
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Tên gói hiển thị</label>
            <input class="input" id="f-pl-name" value="${esc(t.plan || 'Gói Tháng')}" />
          </div>
          <div class="form-group">
            <label class="form-label">Ngày hết hạn (trống = vĩnh viễn)</label>
            <input type="date" class="input" id="f-pl-exp" value="${esc(t.expiresAt || addDaysISO(30))}" />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu gia hạn</button>`,
      onOpen: (body, footer) => {
        const preset = body.querySelector('#f-pl-preset');
        const nameInp = body.querySelector('#f-pl-name');
        const expInp = body.querySelector('#f-pl-exp');
        preset.addEventListener('change', () => {
          const map = {
            trial: ['Dùng thử 14 ngày', addDaysISO(14)],
            month: ['Gói Tháng', addDaysISO(30)],
            '6m': ['Gói 6 Tháng', addDaysISO(180)],
            year: ['Gói Năm', addDaysISO(365)],
            lifetime: ['Gói Vĩnh viễn', ''],
          };
          const [n, d] = map[preset.value];
          nameInp.value = n;
          expInp.value = d;
        });
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', async () => {
          t.plan = nameInp.value.trim() || 'Gói Tháng';
          t.expiresAt = expInp.value || '';
          t.status = 'active';
          try {
            await saveTenantChange(t);
            closeModal();
            showToast(`Đã cập nhật gói "${t.plan}" cho ${t.salonName}`);
            renderDashboard();
          } catch (err) {
            showToast(err.message, 'error');
          }
        });
      },
    });
  }

  function openResetOwnerPassModal(tenantId) {
    const t = ui.tenants.find((x) => x.id === tenantId);
    if (!t) return;
    const ownerUser = (t.users || []).find((u) => u.role === 'owner') || t.users?.[0];
    if (!ownerUser) return;
    openModal({
      title: `Đặt lại mật khẩu Chủ Salon — ${t.salonName}`,
      bodyHTML: `
        <div class="form-grid" style="grid-template-columns:1fr">
          <div class="text-small text-muted">Tài khoản Chủ: <strong>${esc(ownerUser.displayName)}</strong> (<code>${esc(ownerUser.username)}</code>)</div>
          <div class="form-group">
            <label class="form-label">Mật khẩu mới (>= 4 ký tự) *</label>
            <input type="text" class="input" id="f-rp-pass" placeholder="Ví dụ: 123456" />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Đặt lại mật khẩu</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', async () => {
          const newP = body.querySelector('#f-rp-pass').value.trim();
          if (newP.length < 4) { showToast('Mật khẩu phải từ 4 ký tự trở lên', 'error'); return; }
          ownerUser.salt = Sec.randomSalt();
          ownerUser.passwordHash = await Sec.hashPassword(newP, ownerUser.salt);
          try {
            await saveTenantChange(t);
            closeModal();
            showToast(`Đã đặt lại mật khẩu mới cho "${t.salonName}"`);
          } catch (err) {
            showToast(err.message, 'error');
          }
        });
      },
    });
  }

  function openCreateTenantModal() {
    openModal({
      title: 'Cấp mới tài khoản Chủ Salon',
      wide: true,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group">
            <label class="form-label">Mã Salon *</label>
            <input class="input" id="f-ct-code" placeholder="vd: salonlinh" />
          </div>
          <div class="form-group">
            <label class="form-label">Tên Salon *</label>
            <input class="input" id="f-ct-name" placeholder="Salon Linh Chi" />
          </div>
          <div class="form-group">
            <label class="form-label">Tên Chủ Salon *</label>
            <input class="input" id="f-ct-owner" placeholder="Nguyễn Linh Chi" />
          </div>
          <div class="form-group">
            <label class="form-label">Số điện thoại</label>
            <input class="input" id="f-ct-phone" placeholder="0901 234 567" />
          </div>
          <div class="form-group">
            <label class="form-label">Tên đăng nhập *</label>
            <input class="input" id="f-ct-user" value="admin" />
          </div>
          <div class="form-group">
            <label class="form-label">Mật khẩu ban đầu *</label>
            <input class="input" id="f-ct-pass" value="123456" />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Tạo Salon mới</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', async () => {
          const res = await Sec.registerSalon({
            salonCode: body.querySelector('#f-ct-code').value,
            salonName: body.querySelector('#f-ct-name').value,
            ownerName: body.querySelector('#f-ct-owner').value,
            phone: body.querySelector('#f-ct-phone').value,
            username: body.querySelector('#f-ct-user').value,
            password: body.querySelector('#f-ct-pass').value,
          });
          if (!res.ok) { showToast(res.error, 'error'); return; }
          closeModal();
          await loadTenants();
          renderDashboard();
          showToast(`Đã cấp mới Salon "${res.tenant.salonName}" (trắng sạch)!`);
        });
      },
    });
  }

  function exportTenantsExcel(list) {
    const headers = ['Mã Salon', 'Tên Salon', 'Chủ sở hữu', 'Số điện thoại', 'Gói dịch vụ', 'Hạn sử dụng', 'Số tài khoản', 'Trạng thái', 'Ngày đăng ký'];
    const rows = list.map((t) => [
      t.salonCode,
      t.salonName,
      t.ownerName,
      t.phone || '',
      t.plan || '',
      formatDateVN(t.expiresAt),
      (t.users || []).length,
      getTenantStatus(t).label,
      t.createdAt ? formatDateVN(t.createdAt) : '',
    ]);
    if (window.XLSX && window.XLSX.utils) {
      const wb = window.XLSX.utils.book_new();
      const ws = window.XLSX.utils.aoa_to_sheet([headers, ...rows]);
      ws['!cols'] = headers.map(() => ({ wch: 20 }));
      window.XLSX.utils.book_append_sheet(wb, ws, 'ChuSalon');
      window.XLSX.writeFile(wb, `danh-sach-chu-salon-${todayISO()}.xlsx`);
      showToast('Đã xuất danh sách Chủ Salon ra Excel!');
    }
  }

  async function init() {
    if (sessionStorage.getItem(SA_SESSION_KEY) === '1') {
      await loadTenants();
      renderDashboard();
    } else {
      renderLogin('login');
    }
  }

  init();
})();
