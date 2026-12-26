// ZeraSalon — Module kết nối Supabase Cloud (REST API chuẩn, không cần thư viện ngoài)
(function () {
  'use strict';

  const CLOUD_CFG_KEY = 'zerasalon_supabase_cfg_v1';

  // Điền sẵn thông tin dự án Supabase của bạn tại đây trước khi đẩy lên Vercel
  // (Hoặc nhập trực tiếp trong trang superadmin.html -> Cấu hình Supabase Cloud)
  const DEFAULT_CONFIG = {
    url: '',      // Ví dụ: 'https://abcdefghijkl.supabase.co'
    anonKey: '',  // Ví dụ: 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9...'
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
  };
})();
