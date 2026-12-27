// ZeraSalon — Module kết nối Supabase Cloud (REST API chuẩn, không cần thư viện ngoài)
(function () {
  'use strict';

  const CLOUD_CFG_KEY = 'zerasalon_supabase_cfg_v1';
  const SEPAY_CFG_KEY = 'zerasalon_sepay_cfg_v1';
  const SEPAY_CLOUD_ID = '__zera_sepay_config__';

  // Bảng giá chính thức ZeraSalon (99.000 đ/tháng)
  window.ZERA_PLANS = [
    { key: 'month', name: 'Gói 1 Tháng', days: 30, price: 99000, amount: 99000, badge: 'Phổ biến', desc: 'Đầy đủ tính năng · 99.000 đ/tháng', sub: 'Đầy đủ tính năng · 99.000 đ/tháng' },
    { key: '6m', name: 'Gói 6 Tháng', days: 180, price: 549000, amount: 549000, badge: 'Tiết kiệm 8%', desc: 'Chỉ ~91.500 đ/tháng · Tiết kiệm 45.000 đ', sub: 'Chỉ ~91.500 đ/tháng · Tiết kiệm 45.000 đ' },
    { key: 'year', name: 'Gói 1 Năm', days: 365, price: 990000, amount: 990000, badge: 'Tặng 2 tháng', desc: 'Chỉ ~82.500 đ/tháng · Tiết kiệm 198.000 đ', sub: 'Chỉ ~82.500 đ/tháng · Tiết kiệm 198.000 đ' },
  ];

  // Điền sẵn thông tin dự án Supabase & SePay của bạn tại đây
  const DEFAULT_CONFIG = {
    url: 'https://ufvsmunxwxawmogeajje.supabase.co',
    anonKey: 'sb_publishable_NdXFaLYtSumrce6FVbfZwQ_8mm7busK',
  };

  // Cấu hình mặc định tài khoản ngân hàng nhận tiền SePay (có thể sửa trực tiếp trong Super Admin -> Thanh toán SePay)
  const DEFAULT_SEPAY = {
    bankCode: 'MB',       // Mã ngân hàng chuẩn VietQR/SePay: MB, VCB, ACB, TCB, BIDV, VPB, TPB...
    accountNo: '',        // Số tài khoản nhận tiền đã liên kết SePay
    accountName: 'ZERA SALON',
    webhookSecret: '',    // API Key Webhook trong SePay (tùy chọn tăng bảo mật)
  };

  function getConfig() {
    try {
      const raw = localStorage.getItem(CLOUD_CFG_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && (parsed.url || parsed.anonKey)) {
          return {
            url: String(parsed.url || '').trim().replace(/\/+$/, ''),
            anonKey: String(parsed.anonKey || '').trim(),
          };
        }
      }
    } catch (_) {}
    return {
      url: String(DEFAULT_CONFIG.url || '').trim().replace(/\/+$/, ''),
      anonKey: String(DEFAULT_CONFIG.anonKey || '').trim(),
    };
  }

  function saveConfig({ url, anonKey }) {
    const clean = {
      url: String(url || '').trim().replace(/\/+$/, ''),
      anonKey: String(anonKey || '').trim(),
    };
    localStorage.setItem(CLOUD_CFG_KEY, JSON.stringify(clean));
    return clean;
  }

  function isEnabled() {
    const cfg = getConfig();
    return Boolean(cfg.url && cfg.anonKey && cfg.url.startsWith('http'));
  }

  async function request(path, options = {}) {
    const cfg = getConfig();
    if (!cfg.url || !cfg.anonKey) {
      throw new Error('Chưa cấu hình Supabase URL & Anon Key');
    }
    const headers = {
      apikey: cfg.anonKey,
      Authorization: `Bearer ${cfg.anonKey}`,
      'Content-Type': 'application/json',
      ...(options.headers || {}),
    };
    const res = await fetch(`${cfg.url}/rest/v1/${path}`, {
      ...options,
      headers,
    });
    if (!res.ok) {
      const txt = await res.text().catch(() => '');
      throw new Error(`Supabase lỗi ${res.status}: ${txt || res.statusText}`);
    }
    if (res.status === 204) return null;
    const text = await res.text();
    return text ? JSON.parse(text) : null;
  }

  function tenantToRow(t) {
    return {
      id: t.id,
      salon_code: t.salonCode,
      salon_name: t.salonName,
      owner_name: t.ownerName,
      phone: t.phone || '',
      plan: t.plan || 'Dùng thử 14 ngày',
      status: t.status || 'active',
      expires_at: t.expiresAt || null,
      auto_lock_minutes: Number(t.autoLockMinutes ?? 15),
      users: Array.isArray(t.users) ? t.users : [],
      audit_logs: Array.isArray(t.auditLogs) ? t.auditLogs : [],
      created_at: t.createdAt || new Date().toISOString(),
      updated_at: new Date().toISOString(),
    };
  }

  function rowToTenant(r) {
    return {
      id: r.id,
      salonCode: r.salon_code,
      salonName: r.salon_name,
      ownerName: r.owner_name,
      phone: r.phone || '',
      plan: r.plan || 'Dùng thử 14 ngày',
      status: r.status || 'active',
      expiresAt: r.expires_at || '',
      autoLockMinutes: Number(r.auto_lock_minutes ?? 15),
      users: Array.isArray(r.users) ? r.users : [],
      auditLogs: Array.isArray(r.audit_logs) ? r.audit_logs : [],
      createdAt: r.created_at || new Date().toISOString(),
    };
  }

  async function testConnection() {
    if (!isEnabled()) return { ok: false, error: 'Chưa nhập Supabase URL hoặc Anon Key.' };
    try {
      await request('zera_tenants?select=id&limit=1');
      return { ok: true };
    } catch (err) {
      return { ok: false, error: err.message };
    }
  }

  async function fetchAllTenants() {
    const rows = await request('zera_tenants?select=*&order=created_at.desc');
    return (rows || []).map(rowToTenant);
  }

  async function fetchTenantByCode(salonCode) {
    const code = encodeURIComponent(String(salonCode || '').trim().toLowerCase());
    const rows = await request(`zera_tenants?salon_code=ilike.${code}&limit=1`);
    return rows && rows[0] ? rowToTenant(rows[0]) : null;
  }

  async function upsertTenant(tenant) {
    await request('zera_tenants?on_conflict=id', {
      method: 'POST',
      headers: { Prefer: 'resolution=merge-duplicates,return=minimal' },
      body: JSON.stringify(tenantToRow(tenant)),
    });
  }

  async function deleteTenant(tenantId) {
    await request(`zera_tenants?id=eq.${encodeURIComponent(tenantId)}`, {
      method: 'DELETE',
    });
  }

  async function fetchSalonState(tenantId) {
    const rows = await request(`zera_salon_states?tenant_id=eq.${encodeURIComponent(tenantId)}&select=data&limit=1`);
    return rows && rows[0] && rows[0].data && Object.keys(rows[0].data).length > 0 ? rows[0].data : null;
  }

  let saveTimers = {};
  function saveSalonStateDebounced(tenantId, stateObj) {
    if (!isEnabled() || !tenantId) return;
    if (saveTimers[tenantId]) clearTimeout(saveTimers[tenantId]);
    saveTimers[tenantId] = setTimeout(() => {
      saveSalonStateNow(tenantId, stateObj).catch(() => {});
    }, 650);
  }

  async function saveSalonStateNow(tenantId, stateObj) {
    if (!isEnabled() || !tenantId) return;
    await request('zera_salon_states?on_conflict=tenant_id', {
      method: 'POST',
      headers: { Prefer: 'resolution=merge-duplicates,return=minimal' },
      body: JSON.stringify({
        tenant_id: tenantId,
        data: stateObj,
        updated_at: new Date().toISOString(),
      }),
    });
  }

  // ===== SePay Config & Payment Orders (Đồng bộ toàn hệ thống qua Supabase) =====
  function getLocalSePayConfig() {
    try {
      const raw = localStorage.getItem(SEPAY_CFG_KEY);
      if (raw) return { ...DEFAULT_SEPAY, ...JSON.parse(raw) };
    } catch (_) {}
    return { ...DEFAULT_SEPAY };
  }

  async function fetchSePayConfig() {
    if (isEnabled()) {
      try {
        const rec = await fetchTenantByCode(SEPAY_CLOUD_ID);
        if (rec && Array.isArray(rec.users) && rec.users[0]?.accountNo !== undefined) {
          const merged = { ...DEFAULT_SEPAY, ...rec.users[0] };
          localStorage.setItem(SEPAY_CFG_KEY, JSON.stringify(merged));
          return merged;
        }
      } catch (_) {}
    }
    return getLocalSePayConfig();
  }

  async function saveSePayConfig(cfg) {
    const clean = {
      bankCode: String(cfg.bankCode || 'MB').trim().toUpperCase(),
      accountNo: String(cfg.accountNo || '').trim().replace(/\s+/g, ''),
      accountName: String(cfg.accountName || '').trim().toUpperCase(),
      webhookSecret: String(cfg.webhookSecret || '').trim(),
    };
    localStorage.setItem(SEPAY_CFG_KEY, JSON.stringify(clean));
    if (isEnabled()) {
      await upsertTenant({
        id: SEPAY_CLOUD_ID,
        salonCode: SEPAY_CLOUD_ID,
        salonName: '__SYSTEM_SEPAY__',
        ownerName: 'system',
        phone: '',
        plan: 'system',
        status: 'locked',
        expiresAt: '',
        autoLockMinutes: 0,
        users: [clean],
        auditLogs: [],
      });
    }
    return clean;
  }

  function buildSePayQRUrl({ bankCode, accountNo, amount, orderCode }) {
    const acc = encodeURIComponent(accountNo || '');
    const bank = encodeURIComponent(bankCode || 'MB');
    const amt = Math.max(0, Math.round(Number(amount) || 0));
    const des = encodeURIComponent(orderCode || '');
    return `https://qr.sepay.vn/img?acc=${acc}&bank=${bank}&amount=${amt}&des=${des}&template=compact`;
  }

  async function createPaymentOrder(order) {
    if (!isEnabled()) throw new Error('Chưa kết nối Supabase Cloud');
    await request('zera_payment_orders', {
      method: 'POST',
      headers: { Prefer: 'return=minimal' },
      body: JSON.stringify({
        id: order.id,
        order_code: order.orderCode,
        tenant_id: order.tenantId,
        salon_code: order.salonCode,
        salon_name: order.salonName,
        plan_key: order.planKey,
        plan_name: order.planName,
        days: order.days,
        amount: order.amount,
        status: 'pending',
      }),
    });
  }

  async function fetchPaymentOrders(tenantId = '') {
    if (!isEnabled()) return [];
    const filter = tenantId ? `tenant_id=eq.${encodeURIComponent(tenantId)}&` : '';
    const rows = await request(`zera_payment_orders?${filter}select=*&order=created_at.desc&limit=100`);
    return rows || [];
  }

  async function fetchPaymentOrderByCode(orderCode) {
    if (!isEnabled()) return null;
    const rows = await request(`zera_payment_orders?order_code=eq.${encodeURIComponent(orderCode)}&select=*&limit=1`);
    return rows && rows[0] ? rows[0] : null;
  }

  async function markPaymentOrderPaid(orderId, sepayTxId = 'MANUAL') {
    if (!isEnabled()) return;
    await request(`zera_payment_orders?id=eq.${encodeURIComponent(orderId)}`, {
      method: 'PATCH',
      headers: { Prefer: 'return=minimal' },
      body: JSON.stringify({
        status: 'paid',
        sepay_tx_id: String(sepayTxId || 'MANUAL'),
        paid_at: new Date().toISOString(),
      }),
    });
  }

  window.ZeraCloud = {
    getConfig,
    saveConfig,
    isEnabled,
    testConnection,
    fetchAllTenants,
    fetchTenantByCode,
    upsertTenant,
    deleteTenant,
    fetchSalonState,
    saveSalonStateDebounced,
    saveSalonStateNow,
    getLocalSePayConfig,
    fetchSePayConfig,
    saveSePayConfig,
    buildSePayQRUrl,
    createPaymentOrder,
    fetchPaymentOrders,
    fetchPaymentOrderByCode,
    markPaymentOrderPaid,
    SEPAY_CLOUD_ID,
  };
})();
