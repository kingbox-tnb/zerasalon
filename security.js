// ZeraSalon — Hệ thống Bảo mật Đa Chủ Salon (Multi-Tenant, SHA-256, Phân quyền RBAC, Khóa máy & Nhật ký)
(function () {
  'use strict';

  const REGISTRY_KEY = 'zerasalon_tenants_registry_v1';
  const SESSION_KEY =
    typeof location !== 'undefined' && location.pathname.includes('nhanvien')
      ? 'zerasalon_staff_session_v1'
      : 'zerasalon_manager_session_v1';
  const LEGACY_KEY = 'lumisalon_vn_state_v1';
  const LOCKOUT_KEY = 'zerasalon_login_lockout_v1';

  function generateRecoveryCode() {
    const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    const seg = () => Array.from({ length: 4 }, () => chars[Math.floor(Math.random() * chars.length)]).join('');
    return `ZERA-${seg()}-${seg()}`;
  }

  function getLockoutState(scope = 'user') {
    try {
      const all = JSON.parse(localStorage.getItem(LOCKOUT_KEY) || '{}');
      return all[scope] || { fails: 0, lockedUntil: 0 };
    } catch (_) {
      return { fails: 0, lockedUntil: 0 };
    }
  }

  function recordLoginAttempt(scope, success, maxFails = 5, lockMinutes = 5) {
    let all = {};
    try { all = JSON.parse(localStorage.getItem(LOCKOUT_KEY) || '{}'); } catch (_) {}
    if (success) {
      all[scope] = { fails: 0, lockedUntil: 0 };
    } else {
      const cur = all[scope] || { fails: 0, lockedUntil: 0 };
      const nextFails = (cur.fails || 0) + 1;
      all[scope] = {
        fails: nextFails,
        lockedUntil: nextFails >= maxFails ? Date.now() + lockMinutes * 60 * 1000 : 0,
      };
    }
    localStorage.setItem(LOCKOUT_KEY, JSON.stringify(all));
    return all[scope];
  }

  function checkLockoutMessage(scope = 'user') {
    const st = getLockoutState(scope);
    if (st.lockedUntil && st.lockedUntil > Date.now()) {
      const secs = Math.ceil((st.lockedUntil - Date.now()) / 1000);
      const mins = Math.floor(secs / 60);
      const rem = secs % 60;
      return `Nhập sai quá nhiều lần. Vui lòng thử lại sau ${mins > 0 ? `${mins} phút ` : ''}${rem} giây.`;
    }
    return '';
  }

  // Băm mật khẩu an toàn bằng Web Crypto SHA-256 + Salt (có fallback cho môi trường không có crypto.subtle)
  async function hashPassword(password, salt) {
    const text = `${salt}::${password}::zera_v1`;
    try {
      if (window.crypto && window.crypto.subtle) {
        const data = new TextEncoder().encode(text);
        const buf = await window.crypto.subtle.digest('SHA-256', data);
        return Array.from(new Uint8Array(buf))
          .map((b) => b.toString(16).padStart(2, '0'))
          .join('');
      }
    } catch (_) {}
    // Fallback deterministic hash (FNV-1a 64-bit style)
    let h1 = 0xdeadbeef ^ text.length;
    let h2 = 0x41c6ce57 ^ text.length;
    for (let i = 0; i < text.length; i++) {
      const ch = text.charCodeAt(i);
      h1 = Math.imul(h1 ^ ch, 2654435761);
      h2 = Math.imul(h2 ^ ch, 1597334677);
    }
    h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
    h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
    return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(16).padStart(16, '0');
  }

  function normalizeUsername(raw) {
    return String(raw || '')
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/\s+/g, '');
  }

  function legacyStripUsername(raw) {
    return String(raw || '').trim().toLowerCase().replace(/[^a-z0-9_.-]/g, '');
  }

  function randomSalt() {
    return `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
  }

  function loadRegistry() {
    try {
      const raw = localStorage.getItem(REGISTRY_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.tenants)) return parsed;
      }
    } catch (_) {}
    return { tenants: [] };
  }

  function saveRegistry(reg) {
    localStorage.setItem(REGISTRY_KEY, JSON.stringify(reg));
  }

  const ROLE_LABELS = {
    owner: 'Chủ Salon (Admin)',
    cashier: 'Thu ngân / Lễ tân',
    senior_stylist: 'Thợ chính',
    assistant: 'Thợ phụ',
  };

  function syncTenantToCloud(tenant) {
    if (window.ZeraCloud && window.ZeraCloud.isEnabled() && tenant) {
      window.ZeraCloud.upsertTenant(tenant).catch(() => {});
    }
  }

  function todayISODate() {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function addDaysISO(days) {
    const d = new Date();
    d.setDate(d.getDate() + days);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }

  function isTenantExpired(tenant) {
    if (!tenant || !tenant.expiresAt) return false;
    return tenant.expiresAt < todayISODate();
  }

  function isStaffPortalRole(role) {
    return role === 'senior_stylist' || role === 'assistant';
  }

  async function ensureDefaultTenant() {
    const reg = loadRegistry();
    if (reg.tenants.length === 0) {
      const ownerSalt = randomSalt();
      const ownerHash = await hashPassword('123456', ownerSalt);
      const cashierSalt = randomSalt();
      const cashierHash = await hashPassword('1234', cashierSalt);
      const seniorSalt = randomSalt();
      const seniorHash = await hashPassword('1234', seniorSalt);
      const assistSalt = randomSalt();
      const assistHash = await hashPassword('1234', assistSalt);

      const demoTenant = {
        id: 'zera_demo',
        salonCode: 'demo',
        salonName: 'ZeraSalon Flagship',
        ownerName: 'Chủ Salon Mẫu',
        phone: '0901 888 999',
        plan: 'Gói Vĩnh viễn (Demo)',
        status: 'active',
        expiresAt: '',
        autoLockMinutes: 15,
        createdAt: new Date().toISOString(),
        users: [
          {
            id: 'u_owner',
            username: 'admin',
            displayName: 'Chủ Salon (Admin)',
            role: 'owner',
            linkedStaffId: '',
            salt: ownerSalt,
            passwordHash: ownerHash,
            active: true,
          },
          {
            id: 'u_cashier',
            username: 'letan',
            displayName: 'Lễ tân / Thu ngân',
            role: 'cashier',
            linkedStaffId: '',
            salt: cashierSalt,
            passwordHash: cashierHash,
            active: true,
          },
          {
            id: 'u_senior',
            username: 'thochinh',
            displayName: 'Nguyễn Minh Tuấn',
            role: 'senior_stylist',
            linkedStaffId: 'st1',
            salt: seniorSalt,
            passwordHash: seniorHash,
            active: true,
          },
          {
            id: 'u_assist',
            username: 'thophu',
            displayName: 'Phạm Ngọc Hân',
            role: 'assistant',
            linkedStaffId: 'st4',
            salt: assistSalt,
            passwordHash: assistHash,
            active: true,
          },
        ],
        auditLogs: [
          {
            time: new Date().toLocaleString('vi-VN'),
            user: 'Hệ thống',
            action: 'Khởi tạo không gian ZeraSalon mẫu tách biệt dữ liệu',
          },
        ],
      };

      reg.tenants.push(demoTenant);
      saveRegistry(reg);

      // Giữ lại dữ liệu cũ nếu người dùng đã nhập trước khi nâng cấp sang ZeraSalon
      const tenantKey = `zerasalon_tenant_${demoTenant.id}`;
      if (!localStorage.getItem(tenantKey)) {
        const legacy = localStorage.getItem(LEGACY_KEY);
        if (legacy) {
          localStorage.setItem(tenantKey, legacy);
        }
      }
    } else {
      // Bổ sung sẵn 2 tài khoản demo Thợ chính & Thợ phụ nếu salon demo đã tồn tại từ trước
      const demo = reg.tenants.find((t) => t.id === 'zera_demo');
      if (demo && Array.isArray(demo.users)) {
        let changed = false;
        if (!demo.users.some((u) => u.username === 'thochinh')) {
          const s1 = randomSalt();
          demo.users.push({
            id: 'u_senior',
            username: 'thochinh',
            displayName: 'Nguyễn Minh Tuấn',
            role: 'senior_stylist',
            linkedStaffId: 'st1',
            salt: s1,
            passwordHash: await hashPassword('1234', s1),
            active: true,
          });
          changed = true;
        }
        if (!demo.users.some((u) => u.username === 'thophu')) {
          const s2 = randomSalt();
          demo.users.push({
            id: 'u_assist',
            username: 'thophu',
            displayName: 'Phạm Ngọc Hân',
            role: 'assistant',
            linkedStaffId: 'st4',
            salt: s2,
            passwordHash: await hashPassword('1234', s2),
            active: true,
          });
          changed = true;
        }
        if (changed) saveRegistry(reg);
      }
    }
    return reg;
  }

  function getSession() {
    try {
      const raw = sessionStorage.getItem(SESSION_KEY) || localStorage.getItem(SESSION_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (parsed && parsed.tenantId && parsed.userId) return parsed;
    } catch (_) {}
    return null;
  }

  function setSession(session, remember = true) {
    if (!session) {
      sessionStorage.removeItem(SESSION_KEY);
      localStorage.removeItem(SESSION_KEY);
      return;
    }
    const str = JSON.stringify(session);
    sessionStorage.setItem(SESSION_KEY, str);
    if (remember) localStorage.setItem(SESSION_KEY, str);
    else localStorage.removeItem(SESSION_KEY);
  }

  function getCurrentContext() {
    const sess = getSession();
    if (!sess) return null;
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === sess.tenantId);
    if (!tenant) return null;
    const user = (tenant.users || []).find((u) => u.id === sess.userId && u.active !== false);
    if (!user) return null;
    return { sess, tenant, user };
  }

  function getTenantStorageKey() {
    const ctx = getCurrentContext();
    return ctx ? `zerasalon_tenant_${ctx.tenant.id}` : 'zerasalon_tenant_zera_demo';
  }

  function logAudit(action) {
    const ctx = getCurrentContext();
    if (!ctx) return;
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    if (!tenant) return;
    if (!Array.isArray(tenant.auditLogs)) tenant.auditLogs = [];
    tenant.auditLogs.unshift({
      time: new Date().toLocaleString('vi-VN'),
      user: `${ctx.user.displayName} (${ROLE_LABELS[ctx.user.role] || ctx.user.role})`,
      action,
    });
    if (tenant.auditLogs.length > 120) tenant.auditLogs = tenant.auditLogs.slice(0, 120);
    saveRegistry(reg);
    syncTenantToCloud(tenant);
  }

  function hasPermission(perm) {
    const ctx = getCurrentContext();
    if (!ctx) return false;
    if (ctx.user.role === 'owner') return true;
    // Thợ chính & Thợ phụ chỉ dùng Cổng Nhân Viên (xem lương, lịch hẹn & đánh giá của riêng mình)
    if (isStaffPortalRole(ctx.user.role)) {
      return perm === 'view_own_salary' || perm === 'view_own_schedule';
    }
    // Quyền của Lễ tân / Thu ngân (cashier) — bảo vệ dữ liệu nhạy cảm của chủ salon
    const cashierDenied = new Set([
      'view_payroll',
      'delete_invoice',
      'export_all_excel',
      'export_customers',
      'manage_security',
      'manage_settings',
      'delete_staff',
    ]);
    return !cashierDenied.has(perm);
  }

  async function login({ salonCode = '', username, password, remember = true }) {
    const lockMsg = checkLockoutMessage('user');
    if (lockMsg) return { ok: false, error: lockMsg };

    const reg = await ensureDefaultTenant();
    const code = String(salonCode || '').trim().toLowerCase();
    const uname = normalizeUsername(username);
    const unameLegacy = legacyStripUsername(username);

    // Đồng bộ danh sách Salon mới nhất từ Supabase Cloud (nếu đã bật)
    if (window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        const cloudList = code
          ? [await window.ZeraCloud.fetchTenantByCode(code)].filter(Boolean)
          : await window.ZeraCloud.fetchAllTenants();
        if (Array.isArray(cloudList) && cloudList.length > 0) {
          cloudList.forEach((ct) => {
            const idx = reg.tenants.findIndex((t) => t.id === ct.id);
            if (idx >= 0) reg.tenants[idx] = ct;
            else reg.tenants.push(ct);
          });
          saveRegistry(reg);
        }
      } catch (_) {}
    }

    const candidates = (code
      ? reg.tenants.filter((t) => t.salonCode.toLowerCase() === code)
      : reg.tenants).filter((t) => t.id !== '__zera_master_auth__' && t.id !== '__zera_sepay_config__');

    let matchedTenant = null;
    let matchedUser = null;
    let foundUserWrongPass = false;

    for (const t of candidates) {
      const u = (t.users || []).find((x) => {
        const xu = normalizeUsername(x.username);
        return xu === uname || (unameLegacy && xu === unameLegacy);
      });
      if (!u) continue;
      if (u.active === false) {
        foundUserWrongPass = true;
        continue;
      }
      const checkHash = await hashPassword(password, u.salt);
      if (checkHash === u.passwordHash) {
        matchedTenant = t;
        matchedUser = u;
        break;
      }
      foundUserWrongPass = true;
    }

    if (!matchedTenant || !matchedUser) {
      const st = recordLoginAttempt('user', false, 5, 5);
      const remain = Math.max(0, 5 - st.fails);
      return {
        ok: false,
        error: st.lockedUntil
          ? 'Nhập sai quá 5 lần. Tài khoản tạm khóa 5 phút để bảo mật.'
          : `${foundUserWrongPass ? 'Mật khẩu không chính xác.' : 'Tên đăng nhập không tồn tại.'} (Còn ${remain} lần thử)`,
      };
    }
    if (matchedTenant.status === 'locked') {
      return { ok: false, error: `Tài khoản "${matchedTenant.salonName}" đang tạm khóa.` };
    }
    if (isTenantExpired(matchedTenant)) {
      return { ok: false, error: `Gói sử dụng đã hết hạn (${matchedTenant.expiresAt}).` };
    }

    recordLoginAttempt('user', true);
    setSession({ tenantId: matchedTenant.id, userId: matchedUser.id, locked: false, loginAt: Date.now() }, remember);
    logAudit(`Đăng nhập thành công (${matchedTenant.salonCode})`);
    return { ok: true, tenant: matchedTenant, user: matchedUser };
  }

  async function sendEmailOtp({ email, purpose = 'register', salonName = '' }) {
    const res = await fetch('/api/send-otp', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email, purpose, salonName }),
    });
    const data = await res.json().catch(() => ({ ok: false, error: 'Lỗi kết nối máy chủ gửi Email.' }));
    if (!res.ok || !data.ok) {
      return { ok: false, error: data.error || 'Không gửi được mã xác thực Email.' };
    }
    return { ok: true, token: data.token, expiresInMinutes: data.expiresInMinutes || 10 };
  }

  async function verifyEmailOtp({ email, code, purpose = 'register', token }) {
    const res = await fetch('/api/verify-otp', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ email, code, purpose, token }),
    });
    const data = await res.json().catch(() => ({ ok: false, error: 'Lỗi kiểm tra mã OTP.' }));
    if (!res.ok || !data.ok) {
      return { ok: false, error: data.error || 'Mã xác thực không đúng hoặc đã hết hạn.' };
    }
    return { ok: true };
  }

  async function registerSalon({ salonCode = '', salonName, ownerName, phone = '', email = '', username, password }) {
    const reg = await ensureDefaultTenant();
    const uname = normalizeUsername(username);
    const cleanEmail = String(email || '').trim().toLowerCase();
    const autoSlug = String(salonCode || uname || salonName || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '')
      .slice(0, 18);
    let code = autoSlug || `salon${Date.now().toString(36).slice(-4)}`;
    while (reg.tenants.some((t) => t.salonCode.toLowerCase() === code)) {
      code = `${autoSlug || 'salon'}${Math.random().toString(36).slice(2, 5)}`;
    }
    if (!salonName.trim() || !ownerName.trim() || !uname || uname.length < 3 || password.length < 4) {
      return { ok: false, error: 'Vui lòng nhập đầy đủ thông tin (tên đăng nhập >= 3 ký tự, mật khẩu >= 4 ký tự).' };
    }
    if (reg.tenants.some((t) => (t.users || []).some((u) => normalizeUsername(u.username) === uname))) {
      return { ok: false, error: `Tên đăng nhập "${uname}" đã được sử dụng.` };
    }
    if (cleanEmail && reg.tenants.some((t) => (t.users || []).some((u) => String(u.email || '').toLowerCase() === cleanEmail))) {
      return { ok: false, error: `Email "${cleanEmail}" đã được đăng ký cho một Salon khác.` };
    }
    if (window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        const cloudList = await window.ZeraCloud.fetchAllTenants();
        if (cloudList.some((t) => (t.users || []).some((u) => normalizeUsername(u.username) === uname))) {
          return { ok: false, error: `Tên đăng nhập "${uname}" đã tồn tại trên hệ thống.` };
        }
        if (cleanEmail && cloudList.some((t) => (t.users || []).some((u) => String(u.email || '').toLowerCase() === cleanEmail))) {
          return { ok: false, error: `Email "${cleanEmail}" đã tồn tại trên hệ thống.` };
        }
      } catch (_) {}
    }

    const salt = randomSalt();
    const passwordHash = await hashPassword(password, salt);
    const recoveryCode = generateRecoveryCode();
    const recoverySalt = randomSalt();
    const recoveryHash = await hashPassword(recoveryCode, recoverySalt);
    const tenantId = `zera_${Date.now().toString(36)}`;
    const newTenant = {
      id: tenantId,
      salonCode: code,
      salonName: salonName.trim(),
      ownerName: ownerName.trim(),
      phone: phone.trim(),
      plan: 'Dùng thử 14 ngày',
      status: 'active',
      expiresAt: addDaysISO(14),
      autoLockMinutes: 15,
      recoverySalt,
      recoveryHash,
      createdAt: new Date().toISOString(),
      users: [
        {
          id: 'u_owner',
          username: uname,
          displayName: ownerName.trim(),
          email: cleanEmail,
          role: 'owner',
          linkedStaffId: '',
          salt,
          passwordHash,
          recoverySalt,
          recoveryHash,
          active: true,
        },
      ],
      auditLogs: [
        {
          time: new Date().toLocaleString('vi-VN'),
          user: ownerName.trim(),
          action: `Đăng ký salon mới "${salonName.trim()}" (mã: ${code})`,
        },
      ],
    };

    reg.tenants.push(newTenant);
    saveRegistry(reg);

    // Khởi tạo không gian dữ liệu TRẮNG SẠCH hoàn toàn cho chủ salon mới (không có dữ liệu mẫu)
    const emptyData = window.buildEmptySalonData(salonName.trim(), phone.trim());
    localStorage.setItem(`zerasalon_tenant_${tenantId}`, JSON.stringify(emptyData));

    // Đẩy ngay lên Supabase Cloud để Super Admin nhìn thấy lập tức
    if (window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        await window.ZeraCloud.upsertTenant(newTenant);
        await window.ZeraCloud.saveSalonStateNow(tenantId, emptyData);
      } catch (_) {}
    }

    setSession({ tenantId, userId: 'u_owner', locked: false, loginAt: Date.now() }, true);
    return { ok: true, tenant: newTenant, user: newTenant.users[0], recoveryCode };
  }

  async function resetOwnerPasswordWithRecovery({ username, recoveryCode, newPassword }) {
    const lockMsg = checkLockoutMessage('recovery');
    if (lockMsg) return { ok: false, error: lockMsg };
    const uname = normalizeUsername(username);
    const unameLegacy = legacyStripUsername(username);
    const code = String(recoveryCode || '').trim().toUpperCase();
    if (!uname || !code || String(newPassword || '').length < 4) {
      return { ok: false, error: 'Nhập đầy đủ tên đăng nhập, mã khôi phục và mật khẩu mới (>= 4 ký tự).' };
    }
    const reg = await ensureDefaultTenant();
    if (window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        const cloudList = await window.ZeraCloud.fetchAllTenants();
        if (Array.isArray(cloudList) && cloudList.length > 0) {
          cloudList.forEach((ct) => {
            const idx = reg.tenants.findIndex((t) => t.id === ct.id);
            if (idx >= 0) reg.tenants[idx] = ct;
            else reg.tenants.push(ct);
          });
          saveRegistry(reg);
        }
      } catch (_) {}
    }
    let matchedTenant = null;
    let matchedUser = null;
    for (const t of reg.tenants) {
      const u = (t.users || []).find((x) => {
        const xu = normalizeUsername(x.username);
        return x.role === 'owner' && (xu === uname || (unameLegacy && xu === unameLegacy));
      });
      const rHash = u?.recoveryHash || t.recoveryHash;
      const rSalt = u?.recoverySalt || t.recoverySalt;
      if (!u || !rHash || !rSalt) continue;
      const h = await hashPassword(code, rSalt);
      if (h === rHash) {
        matchedTenant = t;
        matchedUser = u;
        break;
      }
    }
    if (!matchedTenant || !matchedUser) {
      recordLoginAttempt('recovery', false, 5, 5);
      return { ok: false, error: 'Tên đăng nhập hoặc Mã khôi phục không đúng.' };
    }
    recordLoginAttempt('recovery', true);
    matchedUser.salt = randomSalt();
    matchedUser.passwordHash = await hashPassword(newPassword, matchedUser.salt);
    const nextRecovery = generateRecoveryCode();
    const nextRSalt = randomSalt();
    const nextRHash = await hashPassword(nextRecovery, nextRSalt);
    matchedTenant.recoverySalt = nextRSalt;
    matchedTenant.recoveryHash = nextRHash;
    matchedUser.recoverySalt = nextRSalt;
    matchedUser.recoveryHash = nextRHash;
    saveRegistry(reg);
    syncTenantToCloud(matchedTenant);
    return { ok: true, newRecoveryCode: nextRecovery };
  }

  async function findOwnerByEmail(email) {
    const cleanEmail = String(email || '').trim().toLowerCase();
    if (!cleanEmail) return null;
    const reg = await ensureDefaultTenant();
    if (window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        const cloudList = await window.ZeraCloud.fetchAllTenants();
        if (Array.isArray(cloudList) && cloudList.length > 0) {
          cloudList.forEach((ct) => {
            const idx = reg.tenants.findIndex((t) => t.id === ct.id);
            if (idx >= 0) reg.tenants[idx] = ct;
            else reg.tenants.push(ct);
          });
          saveRegistry(reg);
        }
      } catch (_) {}
    }
    for (const t of reg.tenants) {
      if (t.id === '__zera_master_auth__' || t.id === '__zera_sepay_config__') continue;
      const u = (t.users || []).find((x) => x.role === 'owner' && String(x.email || '').toLowerCase() === cleanEmail);
      if (u) return { tenant: t, user: u };
    }
    return null;
  }

  async function resetOwnerPasswordByEmail({ email, newPassword }) {
    const cleanEmail = String(email || '').trim().toLowerCase();
    if (!cleanEmail || String(newPassword || '').length < 4) {
      return { ok: false, error: 'Nhập đầy đủ Email và mật khẩu mới (>= 4 ký tự).' };
    }
    const found = await findOwnerByEmail(cleanEmail);
    if (!found) {
      return { ok: false, error: 'Không tìm thấy tài khoản Chủ Salon nào gắn với Email này.' };
    }
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === found.tenant.id);
    const user = tenant && (tenant.users || []).find((u) => u.id === found.user.id);
    if (!tenant || !user) return { ok: false, error: 'Không tìm thấy tài khoản.' };
    user.salt = randomSalt();
    user.passwordHash = await hashPassword(newPassword, user.salt);
    saveRegistry(reg);
    if (window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        await window.ZeraCloud.upsertTenant(tenant);
      } catch (_) {}
    }
    return { ok: true, username: user.username, salonName: tenant.salonName };
  }

  function updateOwnerEmail(email) {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return { ok: false, error: 'Chỉ Chủ Salon mới được cập nhật Email.' };
    const cleanEmail = String(email || '').trim().toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
      return { ok: false, error: 'Địa chỉ Email không hợp lệ.' };
    }
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    const user = tenant && (tenant.users || []).find((u) => u.id === ctx.user.id);
    if (!tenant || !user) return { ok: false, error: 'Không tìm thấy tài khoản.' };
    user.email = cleanEmail;
    saveRegistry(reg);
    logAudit(`Cập nhật Email bảo mật: ${cleanEmail}`);
    return { ok: true, email: cleanEmail };
  }

  async function regenerateRecoveryCode() {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return { ok: false, error: 'Chỉ Chủ Salon mới được tạo mã khôi phục.' };
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    const code = generateRecoveryCode();
    const rSalt = randomSalt();
    const rHash = await hashPassword(code, rSalt);
    tenant.recoverySalt = rSalt;
    tenant.recoveryHash = rHash;
    const ownerU = (tenant.users || []).find((u) => u.id === ctx.user.id);
    if (ownerU) {
      ownerU.recoverySalt = rSalt;
      ownerU.recoveryHash = rHash;
    }
    saveRegistry(reg);
    syncTenantToCloud(tenant);
    logAudit('Tạo mới Mã khôi phục mật khẩu');
    return { ok: true, recoveryCode: code };
  }

  async function resetSubUserPassword(userId, newPassword) {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return { ok: false, error: 'Chỉ Chủ Salon mới được cấp lại mật khẩu nhân viên.' };
    if (String(newPassword || '').length < 4) return { ok: false, error: 'Mật khẩu mới phải từ 4 ký tự trở lên.' };
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    const target = (tenant.users || []).find((u) => u.id === userId);
    if (!target) return { ok: false, error: 'Không tìm thấy tài khoản.' };
    target.salt = randomSalt();
    target.passwordHash = await hashPassword(newPassword, target.salt);
    saveRegistry(reg);
    syncTenantToCloud(tenant);
    logAudit(`Cấp lại mật khẩu cho "${target.displayName}"`);
    return { ok: true };
  }

  async function addSubUser({ username, displayName, role, password, linkedStaffId = '' }) {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return { ok: false, error: 'Chỉ Chủ Salon mới được tạo tài khoản.' };
    const uname = normalizeUsername(username);
    const validRoles = ['owner', 'cashier', 'senior_stylist', 'assistant'];
    const safeRole = validRoles.includes(role) ? role : 'cashier';
    if (!uname || !displayName.trim() || password.length < 4) {
      return { ok: false, error: 'Nhập đầy đủ tên đăng nhập, tên hiển thị và mật khẩu (>= 4 ký tự).' };
    }
    if (isStaffPortalRole(safeRole) && !linkedStaffId) {
      return { ok: false, error: 'Tài khoản Thợ chính / Thợ phụ bắt buộc phải liên kết với 1 hồ sơ nhân viên để xem đúng bảng lương!' };
    }
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    if (tenant.users.some((u) => u.username.toLowerCase() === uname)) {
      return { ok: false, error: `Tên đăng nhập "${uname}" đã tồn tại trong salon.` };
    }
    const salt = randomSalt();
    const passwordHash = await hashPassword(password, salt);
    tenant.users.push({
      id: `u_${Date.now().toString(36)}`,
      username: uname,
      displayName: displayName.trim(),
      role: safeRole,
      linkedStaffId: isStaffPortalRole(safeRole) ? linkedStaffId : '',
      salt,
      passwordHash,
      active: true,
    });
    saveRegistry(reg);
    logAudit(`Tạo tài khoản "${displayName.trim()}" (${ROLE_LABELS[safeRole]})`);
    return { ok: true };
  }

  async function changePassword(oldPassword, newPassword) {
    const ctx = getCurrentContext();
    if (!ctx) return { ok: false, error: 'Chưa đăng nhập.' };
    if (String(newPassword || '').length < 4) {
      return { ok: false, error: 'Mật khẩu mới phải có ít nhất 4 ký tự.' };
    }
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    const user = tenant.users.find((u) => u.id === ctx.user.id);
    const checkOld = await hashPassword(oldPassword, user.salt);
    if (checkOld !== user.passwordHash) {
      return { ok: false, error: 'Mật khẩu hiện tại không đúng.' };
    }
    user.salt = randomSalt();
    user.passwordHash = await hashPassword(newPassword, user.salt);
    saveRegistry(reg);
    logAudit('Đổi mật khẩu tài khoản');
    return { ok: true };
  }

  function removeSubUser(userId) {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return { ok: false, error: 'Không đủ quyền.' };
    if (userId === ctx.user.id) return { ok: false, error: 'Không thể tự xóa tài khoản đang đăng nhập.' };
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    const target = tenant.users.find((u) => u.id === userId);
    tenant.users = tenant.users.filter((u) => u.id !== userId);
    saveRegistry(reg);
    if (target) logAudit(`Xóa tài khoản "${target.displayName}"`);
    return { ok: true };
  }

  function updateAutoLock(minutes) {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return;
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    tenant.autoLockMinutes = Math.max(0, Number(minutes) || 0);
    saveRegistry(reg);
    logAudit(`Cập nhật tự khóa màn hình: ${tenant.autoLockMinutes > 0 ? `${tenant.autoLockMinutes} phút` : 'Tắt'}`);
  }

  function updateTenantProfile({ salonName, phone }) {
    const ctx = getCurrentContext();
    if (!ctx || ctx.user.role !== 'owner') return;
    const reg = loadRegistry();
    const tenant = reg.tenants.find((t) => t.id === ctx.tenant.id);
    if (!tenant) return;
    if (salonName && salonName.trim()) tenant.salonName = salonName.trim();
    if (typeof phone === 'string') tenant.phone = phone.trim();
    saveRegistry(reg);
    syncTenantToCloud(tenant);
  }

  function lockScreen() {
    const sess = getSession();
    if (!sess) return;
    sess.locked = true;
    setSession(sess, Boolean(localStorage.getItem(SESSION_KEY)));
    logAudit('Khóa màn hình bảo mật');
  }

  async function unlockScreen(password) {
    const ctx = getCurrentContext();
    if (!ctx) return { ok: false, error: 'Phiên đăng nhập không hợp lệ.' };
    const check = await hashPassword(password, ctx.user.salt);
    if (check !== ctx.user.passwordHash) {
      return { ok: false, error: 'Mật khẩu mở khóa không đúng.' };
    }
    ctx.sess.locked = false;
    setSession(ctx.sess, Boolean(localStorage.getItem(SESSION_KEY)));
    logAudit('Mở khóa màn hình');
    return { ok: true };
  }

  function logout() {
    logAudit('Đăng xuất khỏi hệ thống');
    setSession(null);
  }

  window.ZeraSecurity = {
    ROLE_LABELS,
    isStaffPortalRole,
    isTenantExpired,
    hashPassword,
    randomSalt,
    generateRecoveryCode,
    checkLockoutMessage,
    recordLoginAttempt,
    sendEmailOtp,
    verifyEmailOtp,
    findOwnerByEmail,
    resetOwnerPasswordByEmail,
    updateOwnerEmail,
    resetOwnerPasswordWithRecovery,
    regenerateRecoveryCode,
    resetSubUserPassword,
    ensureDefaultTenant,
    getSession,
    getCurrentContext,
    getTenantStorageKey,
    hasPermission,
    logAudit,
    login,
    registerSalon,
    addSubUser,
    removeSubUser,
    changePassword,
    updateAutoLock,
    updateTenantProfile,
    lockScreen,
    unlockScreen,
    logout,
    loadRegistry,
    saveRegistry,
  };
})();
