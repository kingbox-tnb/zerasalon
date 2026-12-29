// ZeraSalon — Ứng dụng dành riêng cho Nhân viên (Thợ chính / Thợ phụ)
// Bảo mật: chỉ xem lương, hoa hồng, lịch hẹn & đánh giá của chính mình; ẩn SĐT đầy đủ khách hàng.
(function () {
  'use strict';

  const Sec = window.ZeraSecurity;

  const esc = (str) =>
    String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

  const formatVND = (n) => `${Math.round(Number(n) || 0).toLocaleString('vi-VN')} đ`;

  const todayISO = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const formatDateVN = (iso) => {
    if (!iso) return '—';
    const [y, m, d] = iso.split('-');
    return `${d}/${m}/${y}`;
  };

  const formatMonthVN = (ym) => {
    if (!ym) return '—';
    const [y, m] = ym.split('-');
    return `Tháng ${m}/${y}`;
  };

  const maskPhone = (phone) => {
    const digits = String(phone || '').replace(/\s+/g, '');
    if (digits.length < 7) return '***';
    return `${digits.slice(0, 4)} *** ${digits.slice(-3)}`;
  };

  const renderStars = (score) => {
    const n = Math.round(Number(score) || 0);
    return `<span class="star-text">${'★'.repeat(Math.max(0, Math.min(5, n)))}${'☆'.repeat(Math.max(0, 5 - n))}</span>`;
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
    }, 2600);
  }

  const ui = {
    tab: 'salary', // 'salary' | 'schedule' | 'reviews' | 'profile'
    month: todayISO().slice(0, 7),
    dayFilter: '', // '' = cả tháng, hoặc 'YYYY-MM-DD'
    itemTypeFilter: 'all', // 'all' | 'service' | 'product'
  };

  function loadTenantState(tenantId) {
    try {
      const raw = localStorage.getItem(`zerasalon_tenant_${tenantId}`);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed.staff)) {
          const defaultBase = [9000000, 7500000, 7000000, 6000000, 5000000];
          parsed.staff.forEach((s, idx) => {
            if (typeof s.baseSalary !== 'number') s.baseSalary = defaultBase[idx] ?? 6000000;
            if (typeof s.standardDays !== 'number') s.standardDays = 26;
            if (typeof s.allowance !== 'number') s.allowance = 500000;
            if (typeof s.bankAccount !== 'string') s.bankAccount = '';
          });
        }
        if (!parsed.payroll || typeof parsed.payroll !== 'object') parsed.payroll = {};
        if (!Array.isArray(parsed.reviews)) parsed.reviews = [];
        return parsed;
      }
    } catch (_) {}
    if (tenantId === 'zera_demo') {
      const seed = window.buildSeedData();
      localStorage.setItem(`zerasalon_tenant_${tenantId}`, JSON.stringify(seed));
      return seed;
    }
    return window.buildEmptySalonData('ZeraSalon', '');
  }

  function getStaffSplitEntry(inv, staffId) {
    if (Array.isArray(inv.staffSplits) && inv.staffSplits.length > 0) {
      return inv.staffSplits.find((sp) => sp.staffId === staffId) || null;
    }
    if (inv.staffId === staffId) {
      return { staffId, sharePct: 100, commissionAmount: inv.commissionAmount };
    }
    return null;
  }

  function isStaffInInvoice(inv, staffId) {
    return Boolean(getStaffSplitEntry(inv, staffId));
  }

  function getInvoiceCommission(inv, st) {
    const entry = getStaffSplitEntry(inv, st.id);
    if (!entry) return 0;
    if (typeof entry.commissionAmount === 'number') return entry.commissionAmount;
    const rate = Number(st?.commission) || 0;
    return Math.round(((inv.total || 0) * rate) / 100);
  }

  function getStaffRevenueFromInvoice(inv, staffId) {
    return isStaffInInvoice(inv, staffId) ? (Number(inv.total) || 0) : 0;
  }

  // Phân bổ hoa hồng chính xác từng đồng cho từng dịch vụ/sản phẩm (tổng luôn khớp 100% với hoa hồng hóa đơn)
  function getItemCommissionsMap(inv, st) {
    const items = inv.items || [];
    const invComm = getInvoiceCommission(inv, st);
    const totalVal = items.reduce((s, x) => s + (Number(x.price) || 0) * (Number(x.qty) || 1), 0);
    const result = items.map(() => 0);
    if (totalVal <= 0 || invComm <= 0 || items.length === 0) return result;
    let allocated = 0;
    items.forEach((it, idx) => {
      if (idx === items.length - 1) {
        result[idx] = Math.max(0, invComm - allocated);
      } else {
        const share = Math.round((invComm * (Number(it.price) || 0) * (Number(it.qty) || 1)) / totalVal);
        result[idx] = share;
        allocated += share;
      }
    });
    return result;
  }

  function calcOwnPayroll(state, month, st) {
    const rec = state.payroll?.[month]?.[st.id] || {
      workDays: st.status === 'leave' ? 0 : (Number(st.standardDays) || 26),
      allowance: Number(st.allowance) || 0,
      bonus: 0,
      bonusNote: '',
      advance: 0,
      deduction: 0,
      deductionNote: '',
      paid: false,
      paidDate: '',
      paidMethod: 'transfer',
      paidNote: '',
      snapshot: null,
    };

    const monthInvs = (state.invoices || [])
      .filter((i) => isStaffInInvoice(i, st.id) && String(i.date || '').startsWith(month))
      .sort((a, b) => `${b.date} ${b.time}`.localeCompare(`${a.date} ${a.time}`));

    const revenue = monthInvs.reduce((s, i) => s + getStaffRevenueFromInvoice(i, st.id), 0);
    const commissionTotal = monthInvs.reduce((s, i) => s + getInvoiceCommission(i, st), 0);

    if (rec.paid && rec.snapshot) {
      return { ...rec.snapshot, rec, monthInvs };
    }

    const baseSalary = Number(st.baseSalary) || 0;
    const standardDays = Math.max(1, Number(st.standardDays) || 26);
    const workDays = Math.max(0, Number(rec.workDays) ?? standardDays);
    const proratedBase = Math.round((baseSalary * workDays) / standardDays);
    const allowance = Math.max(0, Number(rec.allowance) || 0);
    const bonus = Math.max(0, Number(rec.bonus) || 0);
    const advance = Math.max(0, Number(rec.advance) || 0);
    const deduction = Math.max(0, Number(rec.deduction) || 0);
    const gross = proratedBase + commissionTotal + allowance + bonus;
    const net = Math.max(0, gross - advance - deduction);

    return {
      baseSalary,
      standardDays,
      workDays,
      proratedBase,
      invoiceCount: monthInvs.length,
      revenue,
      commissionTotal,
      allowance,
      bonus,
      advance,
      deduction,
      gross,
      net,
      rec,
      monthInvs,
    };
  }

  function renderStaffLogin() {
    const gate = document.getElementById('staff-auth-gate');
    const root = document.getElementById('staff-app-root');
    root.innerHTML = '';
    gate.classList.remove('hidden');

    const EYE_SVG = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>`;
    gate.innerHTML = `
      <div class="auth-card" style="max-width:400px">
        <div class="auth-brand" style="margin-bottom:20px">
          <div class="brand-mark"><img src="logo.svg" alt="ZeraSalon" class="brand-logo" /></div>
          <div>
            <div class="auth-title">ZeraSalon Nhân Viên</div>
            <div class="auth-sub">Cổng nhân viên</div>
          </div>
        </div>

        <form id="staff-login-form" class="form-grid" style="grid-template-columns:1fr;gap:14px">
          <div class="form-group">
            <label class="form-label">Tên đăng nhập</label>
            <input class="input" id="f-sl-user" placeholder="Nhập tên đăng nhập" autocomplete="username" autofocus required />
          </div>
          <div class="form-group">
            <label class="form-label">Mật khẩu</label>
            <div class="pass-wrap">
              <input type="password" class="input" id="f-sl-pass" placeholder="Nhập mật khẩu" autocomplete="current-password" required />
              <button type="button" class="pass-toggle" id="btn-sl-eye" title="Hiện / ẩn mật khẩu">${EYE_SVG}</button>
            </div>
          </div>
          <div id="sl-err" class="alert-inline error hidden" style="margin-top:0"></div>
          <button type="submit" class="btn btn-primary btn-full" style="height:44px;font-size:15px">Đăng nhập</button>
          <div style="text-align:center">
            <button type="button" id="btn-sl-forgot" style="border:0;background:none;color:var(--primary);font-size:13px;font-weight:600;cursor:pointer">Quên mật khẩu?</button>
          </div>
        </form>
      </div>
    `;

    gate.querySelector('#btn-sl-eye').addEventListener('click', (e) => {
      const inp = gate.querySelector('#f-sl-pass');
      inp.type = inp.type === 'password' ? 'text' : 'password';
      e.currentTarget.style.color = inp.type === 'text' ? 'var(--primary)' : '';
    });
    gate.querySelector('#btn-sl-forgot').addEventListener('click', () => {
      showToast('Vui lòng liên hệ Chủ Salon để cấp lại mật khẩu mới cho bạn.', 'info');
    });

    gate.querySelector('#staff-login-form').addEventListener('submit', async (e) => {
      e.preventDefault();
      const res = await Sec.login({
        username: gate.querySelector('#f-sl-user').value,
        password: gate.querySelector('#f-sl-pass').value,
      });
      if (!res.ok) {
        const err = gate.querySelector('#sl-err');
        err.textContent = res.error;
        err.classList.remove('hidden');
        return;
      }
      if (!Sec.isStaffPortalRole(res.user.role)) {
        window.location.href = 'quanly.html';
        return;
      }
      await syncFromCloudAndRender();
      showToast(`Xin chào ${res.user.displayName}!`);
    });
  }

  function renderStaffPortal() {
    const ctx = Sec.getCurrentContext();
    if (!ctx || !Sec.isStaffPortalRole(ctx.user.role)) {
      renderStaffLogin();
      return;
    }

    const gate = document.getElementById('staff-auth-gate');
    gate.classList.add('hidden');
    gate.innerHTML = '';

    const state = loadTenantState(ctx.tenant.id);
    const staffProfile = (state.staff || []).find((s) => s.id === ctx.user.linkedStaffId);
    const root = document.getElementById('staff-app-root');

    if (!staffProfile) {
      root.innerHTML = `
        <header class="staff-header">
          <div class="staff-header-left">
            <div class="brand-mark" style="width:36px;height:36px"><img src="logo.svg" alt="ZeraSalon" class="brand-logo" /></div>
            <div><div class="fw-600">${esc(ctx.tenant.salonName)}</div><div class="text-small" style="color:#a9d4bf">${esc(ctx.user.displayName)}</div></div>
          </div>
          <div style="display:flex;gap:6px;align-items:center">
          <button class="btn btn-primary btn-sm" data-pwa-install style="padding:0 10px">Cài App</button>
          <button class="btn btn-secondary btn-sm" id="st-logout">Đăng xuất</button>
        </div>
        </header>
        <main class="staff-main">
          <div class="card"><div class="card-body empty-state">
            <strong>Tài khoản chưa liên kết hồ sơ nhân viên</strong>
            Vui lòng báo Chủ Salon vào mục <em>Bảo mật &amp; Tài khoản</em> để liên kết tài khoản này với hồ sơ của bạn.
          </div></div>
        </main>
      `;
      root.querySelector('#st-logout').addEventListener('click', () => { Sec.logout(); renderStaffLogin(); });
      return;
    }

    const calc = calcOwnPayroll(state, ui.month, staffProfile);
    const roleLabel = Sec.ROLE_LABELS[ctx.user.role] || ctx.user.role;
    const today = todayISO();
    const myAppts = (state.appointments || [])
      .filter((a) => a.staffId === staffProfile.id && a.date >= today && a.status !== 'cancelled')
      .sort((a, b) => `${a.date} ${a.time}`.localeCompare(`${b.date} ${b.time}`));
    const myReviews = (state.reviews || [])
      .filter((r) => r.staffId === staffProfile.id)
      .sort((a, b) => `${b.date} ${b.time}`.localeCompare(`${a.date} ${a.time}`));
    const avgStar = myReviews.length
      ? myReviews.reduce((s, r) => s + (Number(r.staffRating) || 0), 0) / myReviews.length
      : 0;

    let contentHTML = '';
    if (ui.tab === 'salary') {
      const rec = calc.rec;

      // Tính hoa hồng riêng cho HÔM NAY và tách thống kê Dịch vụ vs Sản phẩm trong tháng
      const todayInvs = (state.invoices || []).filter((i) => isStaffInInvoice(i, staffProfile.id) && i.date === today);
      const todayComm = todayInvs.reduce((s, i) => s + getInvoiceCommission(i, staffProfile), 0);
      let svCountMonth = 0;
      let svCommMonth = 0;
      let prCountMonth = 0;
      let prCommMonth = 0;

      calc.monthInvs.forEach((inv) => {
        const commMap = getItemCommissionsMap(inv, staffProfile);
        (inv.items || []).forEach((item, idx) => {
          const c = commMap[idx] || 0;
          if (item.type === 'product') {
            prCountMonth += Number(item.qty) || 1;
            prCommMonth += c;
          } else {
            svCountMonth += Number(item.qty) || 1;
            svCommMonth += c;
          }
        });
      });

      // Lọc hóa đơn theo ngày cụ thể (nếu chọn) & theo loại Dịch vụ / Sản phẩm
      const filteredInvs = calc.monthInvs.filter((inv) => {
        if (ui.dayFilter && inv.date !== ui.dayFilter) return false;
        if (ui.itemTypeFilter !== 'all') {
          return (inv.items || []).some((it) =>
            ui.itemTypeFilter === 'product' ? it.type === 'product' : it.type !== 'product'
          );
        }
        return true;
      });

      // Nhóm theo từng ngày (mới nhất lên đầu)
      const dayMap = new Map();
      filteredInvs.forEach((inv) => {
        if (!dayMap.has(inv.date)) dayMap.set(inv.date, []);
        dayMap.get(inv.date).push(inv);
      });
      const dayEntries = [...dayMap.entries()].sort((a, b) => b[0].localeCompare(a[0]));

      contentHTML = `
        <div class="toolbar" style="margin-bottom:14px">
          <div class="toolbar-group">
            <label class="fw-600">Kỳ lương:</label>
            <input type="month" class="input" id="st-month" value="${esc(ui.month)}" />
          </div>
          <div class="text-small text-muted">Cập nhật theo thời gian thực</div>
        </div>

        <div class="salary-hero">
          <div class="salary-hero-top">
            <div>
              <div style="font-size:13px;opacity:.85">Thực lĩnh ${formatMonthVN(ui.month)}</div>
              <div class="salary-amount">${formatVND(calc.net)}</div>
              <div style="font-size:12.5px;opacity:.9">
                ${calc.workDays}/${calc.standardDays} ngày công · ${calc.invoiceCount} hóa đơn · Hoa hồng ${staffProfile.commission}%
              </div>
            </div>
            <span class="salary-pill">
              ${rec.paid ? `✓ Đã trả lương (${formatDateVN(rec.paidDate)})` : '⏳ Tạm tính · Chưa chốt trả'}
            </span>
          </div>
        </div>

        <div class="kpi-grid" style="grid-template-columns:repeat(3,minmax(0,1fr));margin-bottom:16px">
          <div class="kpi-card">
            <div class="kpi-label">Hoa hồng hôm nay (${formatDateVN(today)})</div>
            <div class="kpi-value" style="color:var(--primary);font-size:21px">+ ${formatVND(todayComm)}</div>
            <div class="kpi-foot"><strong>${todayInvs.length}</strong> hóa đơn hôm nay</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Hoa hồng Dịch vụ (${formatMonthVN(ui.month)})</div>
            <div class="kpi-value" style="font-size:21px">${formatVND(svCommMonth)}</div>
            <div class="kpi-foot"><strong>${svCountMonth}</strong> lượt dịch vụ đã làm</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Hoa hồng Sản phẩm (${formatMonthVN(ui.month)})</div>
            <div class="kpi-value" style="font-size:21px">${formatVND(prCommMonth)}</div>
            <div class="kpi-foot"><strong>${prCountMonth}</strong> sản phẩm đã bán</div>
          </div>
        </div>

        <div class="card" style="margin-bottom:16px">
          <div class="card-header">
            <div>
              <div class="card-title">Chi tiết bảng lương ${formatMonthVN(ui.month)}</div>
              <div class="card-sub">Đồng bộ trực tiếp từ bảng lương của Chủ Salon</div>
            </div>
          </div>
          <div class="card-body">
            <div class="breakdown-row">
              <span>1. Lương cứng theo công (${calc.workDays}/${calc.standardDays} ngày)</span>
              <strong>${formatVND(calc.proratedBase)}</strong>
            </div>
            <div class="breakdown-row">
              <span>2. Hoa hồng tháng (${calc.invoiceCount} hóa đơn)</span>
              <strong style="color:var(--primary)">+ ${formatVND(calc.commissionTotal)}</strong>
            </div>
            <div class="breakdown-row">
              <span>3. Phụ cấp cố định</span>
              <span>+ ${formatVND(calc.allowance)}</span>
            </div>
            <div class="breakdown-row">
              <span>4. Thưởng / Tip ${rec.bonusNote ? `<span class="text-small text-muted">(${esc(rec.bonusNote)})</span>` : ''}</span>
              <span style="color:var(--success)">+ ${formatVND(calc.bonus)}</span>
            </div>
            <div class="breakdown-row">
              <span>5. Đã tạm ứng trong tháng</span>
              <span style="color:var(--danger)">− ${formatVND(calc.advance)}</span>
            </div>
            <div class="breakdown-row">
              <span>6. Khấu trừ / Phạt ${rec.deductionNote ? `<span class="text-small text-muted">(${esc(rec.deductionNote)})</span>` : ''}</span>
              <span style="color:var(--danger)">− ${formatVND(calc.deduction)}</span>
            </div>
            <div class="breakdown-row" style="font-size:16px;font-weight:700;color:var(--primary)">
              <span>TỔNG THỰC LĨNH</span>
              <span>${formatVND(calc.net)}</span>
            </div>
            ${rec.paidNote ? `<div class="alert-inline info" style="margin-top:10px">Ghi chú từ Chủ Salon: ${esc(rec.paidNote)}</div>` : ''}
          </div>
        </div>

        <div class="card">
          <div class="card-header" style="flex-wrap:wrap">
            <div>
              <div class="card-title">Hoa hồng chi tiết theo từng ngày (${dayEntries.length} ngày có bill)</div>
              <div class="card-sub">Hiển thị đầy đủ từng dịch vụ, từng sản phẩm &amp; số tiền hoa hồng bạn nhận được</div>
            </div>
          </div>
          <div class="card-body">
            <div class="toolbar" style="margin-bottom:14px">
              <div class="toolbar-group">
                <button type="button" class="btn ${!ui.dayFilter ? 'btn-primary' : 'btn-secondary'} btn-sm" id="btn-day-all">Cả tháng</button>
                <button type="button" class="btn ${ui.dayFilter === today ? 'btn-primary' : 'btn-secondary'} btn-sm" id="btn-day-today">Hôm nay</button>
                <input type="date" class="input" id="st-day-picker" value="${esc(ui.dayFilter)}" style="height:32px" />
              </div>
              <div class="segmented">
                <button type="button" class="${ui.itemTypeFilter === 'all' ? 'active' : ''}" data-item-filter="all">Tất cả</button>
                <button type="button" class="${ui.itemTypeFilter === 'service' ? 'active' : ''}" data-item-filter="service">Dịch vụ</button>
                <button type="button" class="${ui.itemTypeFilter === 'product' ? 'active' : ''}" data-item-filter="product">Sản phẩm</button>
              </div>
            </div>

            ${
              dayEntries.length === 0
                ? `<div class="empty-state"><strong>Không có hóa đơn phù hợp</strong>Chưa phát sinh dịch vụ hay sản phẩm nào trong khoảng thời gian đã chọn.</div>`
                : dayEntries
                    .map(([dateISO, invsOfDay]) => {
                      const dayComm = invsOfDay.reduce((s, i) => s + getInvoiceCommission(i, staffProfile), 0);
                      const dayRev = invsOfDay.reduce((s, i) => s + (i.total || 0), 0);
                      const dayItemsCount = invsOfDay.reduce((s, i) => s + (i.items || []).reduce((a, x) => a + (x.qty || 1), 0), 0);
                      return `
                        <div class="day-group">
                          <div class="day-group-head">
                            <div>
                              <strong style="font-size:14.5px">${dateISO === today ? `Hôm nay (${formatDateVN(dateISO)})` : `Ngày ${formatDateVN(dateISO)}`}</strong>
                              <span class="text-small text-muted" style="margin-left:8px">${invsOfDay.length} hóa đơn · ${dayItemsCount} dịch vụ/SP · Doanh số ${formatVND(dayRev)}</span>
                            </div>
                            <strong style="color:var(--primary);font-size:15px">+ ${formatVND(dayComm)}</strong>
                          </div>
                          ${invsOfDay
                            .map((inv) => {
                              const invComm = getInvoiceCommission(inv, staffProfile);
                              const splitEntry = getStaffSplitEntry(inv, staffProfile.id);
                              const sharePct = Number(splitEntry?.sharePct) || 100;
                              const commMap = getItemCommissionsMap(inv, staffProfile);
                              const ruleText =
                                inv.commissionBaseMode === 'card_actual'
                                  ? `Theo đơn giá gói thẻ (${formatVND(inv.commissionBaseAmount || 0)})`
                                  : inv.commissionBaseMode === 'total'
                                  ? 'Theo thực thu hóa đơn'
                                  : 'Theo giá niêm yết';
                              const itemsToShow = (inv.items || [])
                                .map((it, origIdx) => ({ it, itemComm: commMap[origIdx] || 0 }))
                                .filter(({ it }) => {
                                  if (ui.itemTypeFilter === 'product') return it.type === 'product';
                                  if (ui.itemTypeFilter === 'service') return it.type !== 'product';
                                  return true;
                                });
                              return `
                                <div class="inv-block">
                                  <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px">
                                    <div>
                                      <span class="fw-600">${esc(inv.id)}</span>
                                      <span class="text-small text-muted"> · ${esc(inv.time || '')} · Khách: <strong>${esc(inv.customerName)}</strong></span>
                                    </div>
                                    <div class="text-small">
                                      ${Array.isArray(inv.staffSplits) && inv.staffSplits.length > 1 ? `<span class="badge no-dot badge-confirmed" style="margin-right:4px">Cùng thực hiện (${inv.staffSplits.length} NV)</span>` : ''}
                                      <span class="badge no-dot badge-regular">Hoa hồng ${splitEntry?.commissionRate ?? staffProfile.commission}%</span>
                                      <strong style="color:var(--primary);margin-left:6px">+ ${formatVND(invComm)}</strong>
                                    </div>
                                  </div>
                                  ${itemsToShow
                                    .map(({ it, itemComm }) => {
                                      const isProd = it.type === 'product';
                                      const isCard = it.type === 'card_sale' || it.type === 'card_topup';
                                      const tagCls = isProd ? 'pr' : isCard ? 'other' : 'sv';
                                      const tagTxt = isProd ? 'Sản phẩm' : isCard ? 'Thẻ' : 'Dịch vụ';
                                      const lineTotal = (Number(it.price) || 0) * (Number(it.qty) || 1);
                                      return `
                                        <div class="inv-item-line">
                                          <div>
                                            <span class="type-tag ${tagCls}">${tagTxt}</span>
                                            <strong>${esc(it.name)}</strong>
                                            <span class="text-small text-muted"> (${it.qty || 1} × ${formatVND(it.price)}${it.category ? ` · ${esc(it.category)}` : ''})</span>
                                          </div>
                                          <div style="text-align:right;white-space:nowrap">
                                            <div class="text-small text-muted">Thành tiền: ${formatVND(lineTotal)}</div>
                                            <div class="fw-600" style="color:var(--primary)">+ ${formatVND(itemComm)}</div>
                                          </div>
                                        </div>
                                      `;
                                    })
                                    .join('')}
                                </div>
                              `;
                            })
                            .join('')}
                        </div>
                      `;
                    })
                    .join('')
            }
          </div>
        </div>
      `;
    } else if (ui.tab === 'schedule') {
      contentHTML = `
        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Lịch hẹn sắp tới của bạn (${myAppts.length})</div>
              <div class="card-sub">Số điện thoại khách được che một phần để bảo mật thông tin Salon</div>
            </div>
          </div>
          <div class="table-wrap">
            ${
              myAppts.length === 0
                ? `<div class="empty-state"><strong>Chưa có lịch hẹn sắp tới</strong></div>`
                : `<table class="table">
                    <thead><tr><th>Ngày / Giờ</th><th>Khách hàng</th><th>Dịch vụ</th><th>Ghi chú</th><th>Trạng thái</th></tr></thead>
                    <tbody>
                      ${myAppts
                        .map((a) => {
                          const svNames = (a.serviceIds || []).map((id) => (state.services || []).find((s) => s.id === id)?.name).filter(Boolean).join(', ');
                          const cust = (state.customers || []).find((c) => c.id === a.customerId);
                          const tags = (cust?.customerTags || []).map((t) => `<span class="tag-pill">${esc(t)}</span>`).join(' ');
                          return `<tr>
                            <td><div class="fw-600">${esc(a.time)}</div><div class="text-small text-muted">${formatDateVN(a.date)}</div></td>
                            <td><div class="fw-600">${esc(a.customerName)}</div><div class="text-small text-muted">${esc(maskPhone(a.phone))}</div></td>
                            <td class="text-small">${esc(svNames || '—')}</td>
                            <td class="text-small text-muted">${esc(a.notes || '')} ${tags ? `<div style="margin-top:4px;display:flex;gap:4px;flex-wrap:wrap">${tags}</div>` : ''}</td>
                            <td><span class="badge badge-${a.status}">${window.STATUS_LABELS[a.status] || a.status}</span></td>
                          </tr>`;
                        })
                        .join('')}
                    </tbody>
                  </table>`
            }
          </div>
        </div>
      `;
    } else if (ui.tab === 'reviews') {
      contentHTML = `
        <div class="kpi-grid" style="grid-template-columns:repeat(2,minmax(0,1fr))">
          <div class="kpi-card">
            <div class="kpi-label">Điểm đánh giá tay nghề</div>
            <div class="kpi-value">${myReviews.length ? `${avgStar.toFixed(1)} / 5 ★` : 'Chưa có'}</div>
            <div class="kpi-foot"><strong>${myReviews.length}</strong> lượt khách hàng nhận xét</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Tỷ lệ 5 sao</div>
            <div class="kpi-value">${myReviews.length ? `${Math.round((myReviews.filter((r) => r.staffRating === 5).length / myReviews.length) * 100)}%` : '—'}</div>
            <div class="kpi-foot">Giữ phong độ để nhận thưởng KPI cuối tháng</div>
          </div>
        </div>

        <div class="card">
          <div class="card-header"><div class="card-title">Nhận xét của khách hàng về bạn</div></div>
          <div class="card-body">
            ${
              myReviews.length === 0
                ? `<div class="empty-state"><strong>Chưa có đánh giá nào</strong></div>`
                : `<div style="display:flex;flex-direction:column;gap:12px">
                    ${myReviews
                      .map(
                        (r) => `<div class="review-card">
                        <div style="display:flex;justify-content:space-between;gap:8px;flex-wrap:wrap">
                          <div><strong>${esc(r.customerName)}</strong> <span class="text-small text-muted">· ${formatDateVN(r.date)}</span></div>
                          <div>${renderStars(r.staffRating)} <strong>${r.staffRating}/5</strong></div>
                        </div>
                        ${r.comment ? `<div>${esc(r.comment)}</div>` : ''}
                        <div style="display:flex;gap:6px;flex-wrap:wrap">${(r.tags || []).map((t) => `<span class="tag-pill">${esc(t)}</span>`).join('')}</div>
                      </div>`
                      )
                      .join('')}
                  </div>`
            }
          </div>
        </div>
      `;
    } else {
      contentHTML = `
        <div class="card" style="margin-bottom:16px">
          <div class="card-header"><div class="card-title">Thông tin hợp đồng lương</div></div>
          <div class="card-body">
            <div class="breakdown-row"><span>Họ tên</span><strong>${esc(staffProfile.name)}</strong></div>
            <div class="breakdown-row"><span>Chức vụ / Vai trò</span><strong>${esc(staffProfile.role)} (${esc(roleLabel)})</strong></div>
            <div class="breakdown-row"><span>Lương cứng chuẩn / tháng</span><strong>${formatVND(staffProfile.baseSalary || 0)}</strong></div>
            <div class="breakdown-row"><span>Ngày công chuẩn</span><strong>${staffProfile.standardDays || 26} ngày / tháng</strong></div>
            <div class="breakdown-row"><span>Tỷ lệ hoa hồng</span><strong style="color:var(--primary)">${staffProfile.commission || 0}%</strong></div>
            <div class="breakdown-row"><span>Phụ cấp cố định</span><strong>${formatVND(staffProfile.allowance || 0)}</strong></div>
            <div class="breakdown-row"><span>Tài khoản ngân hàng nhận lương</span><strong>${esc(staffProfile.bankAccount || 'Chưa cập nhật')}</strong></div>
          </div>
        </div>

        <div class="card">
          <div class="card-header"><div class="card-title">Đổi mật khẩu cá nhân</div></div>
          <div class="card-body">
            <div class="form-grid" style="grid-template-columns:1fr 1fr auto;align-items:end;gap:10px">
              <div class="form-group">
                <label class="form-label">Mật khẩu hiện tại</label>
                <input type="password" class="input" id="f-sp-old" placeholder="••••••" />
              </div>
              <div class="form-group">
                <label class="form-label">Mật khẩu mới</label>
                <input type="password" class="input" id="f-sp-new" placeholder="Tối thiểu 4 ký tự" />
              </div>
              <button class="btn btn-primary" id="btn-sp-chgpass">Cập nhật</button>
            </div>
          </div>
        </div>
      `;
    }

    root.innerHTML = `
      <header class="staff-header">
        <div class="staff-header-left">
          <div class="brand-mark" style="width:38px;height:38px">
            <img src="logo.svg" alt="ZeraSalon" class="brand-logo" />
          </div>
          <div>
            <div style="font-weight:700;font-size:15px">${esc(state.settings?.salonName || ctx.tenant.salonName)}</div>
            <div style="font-size:12px;color:#9dcbb6">${esc(staffProfile.name)} · ${esc(roleLabel)}</div>
          </div>
        </div>
        <div style="display:flex;gap:6px;align-items:center">
          <button class="btn btn-primary btn-sm" data-pwa-install style="padding:0 10px">Cài App</button>
          <button class="btn btn-secondary btn-sm" id="st-logout">Đăng xuất</button>
        </div>
      </header>

      <main class="staff-main">
        <nav class="staff-nav-tabs">
          <button class="staff-nav-btn ${ui.tab === 'salary' ? 'active' : ''}" data-tab="salary">Lương &amp; Hoa hồng</button>
          <button class="staff-nav-btn ${ui.tab === 'schedule' ? 'active' : ''}" data-tab="schedule">Lịch hẹn (${myAppts.length})</button>
          <button class="staff-nav-btn ${ui.tab === 'reviews' ? 'active' : ''}" data-tab="reviews">Đánh giá (${myReviews.length})</button>
          <button class="staff-nav-btn ${ui.tab === 'profile' ? 'active' : ''}" data-tab="profile">Hồ sơ</button>
        </nav>
        ${contentHTML}
      </main>
    `;

    root.querySelector('#st-logout').addEventListener('click', () => {
      if (!confirm('Đăng xuất khỏi App Nhân viên?')) return;
      Sec.logout();
      renderStaffLogin();
    });

    root.querySelectorAll('[data-tab]').forEach((b) =>
      b.addEventListener('click', () => {
        ui.tab = b.dataset.tab;
        renderStaffPortal();
      })
    );

    const monthEl = root.querySelector('#st-month');
    if (monthEl) {
      monthEl.addEventListener('change', (e) => {
        ui.month = e.target.value || todayISO().slice(0, 7);
        ui.dayFilter = '';
        renderStaffPortal();
      });
    }

    const dayAllBtn = root.querySelector('#btn-day-all');
    if (dayAllBtn) dayAllBtn.addEventListener('click', () => { ui.dayFilter = ''; renderStaffPortal(); });
    const dayTodayBtn = root.querySelector('#btn-day-today');
    if (dayTodayBtn) {
      dayTodayBtn.addEventListener('click', () => {
        ui.month = today.slice(0, 7);
        ui.dayFilter = today;
        renderStaffPortal();
      });
    }
    const dayPicker = root.querySelector('#st-day-picker');
    if (dayPicker) {
      dayPicker.addEventListener('change', (e) => {
        const val = e.target.value;
        ui.dayFilter = val;
        if (val) ui.month = val.slice(0, 7);
        renderStaffPortal();
      });
    }
    root.querySelectorAll('[data-item-filter]').forEach((b) =>
      b.addEventListener('click', () => {
        ui.itemTypeFilter = b.dataset.itemFilter;
        renderStaffPortal();
      })
    );

    const chgBtn = root.querySelector('#btn-sp-chgpass');
    if (chgBtn) {
      chgBtn.addEventListener('click', async () => {
        const res = await Sec.changePassword(
          root.querySelector('#f-sp-old').value,
          root.querySelector('#f-sp-new').value
        );
        if (!res.ok) { showToast(res.error, 'error'); return; }
        showToast('Đổi mật khẩu thành công!');
        renderStaffPortal();
      });
    }
  }

  async function syncFromCloudAndRender() {
    const ctx = Sec.getCurrentContext();
    if (ctx && window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      try {
        const cloudData = await window.ZeraCloud.fetchSalonState(ctx.tenant.id);
        if (cloudData && Array.isArray(cloudData.staff)) {
          localStorage.setItem(`zerasalon_tenant_${ctx.tenant.id}`, JSON.stringify(cloudData));
        }
      } catch (_) {}
    }
    renderStaffPortal();
  }

  function isMobileDevice() {
    const ua = navigator.userAgent || '';
    const isPhoneOrTablet = /Android|iPhone|iPad|iPod|IEMobile|Opera Mini|Mobile/i.test(ua) ||
      (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
    return isPhoneOrTablet || window.innerWidth <= 820;
  }

  function renderDesktopOnlyBlock() {
    const root = document.getElementById('staff-app-root');
    const gate = document.getElementById('staff-auth-gate');
    gate.classList.add('hidden');
    gate.innerHTML = '';
    const staffUrl = `${location.origin}/nhanvien.html`;
    const qrSrc = `https://api.qrserver.com/v1/create-qr-code/?size=240x240&margin=8&data=${encodeURIComponent(staffUrl)}`;

    root.innerHTML = `
      <div style="min-height:100vh;display:flex;align-items:center;justify-content:center;padding:24px;background:radial-gradient(circle at top,#1d7c54 0%,#0e241b 68%)">
        <div style="background:#fff;border-radius:22px;max-width:460px;width:100%;padding:32px 28px;text-align:center;box-shadow:0 24px 60px rgba(0,0,0,0.32)">
          <div style="display:inline-flex;align-items:center;gap:10px;margin-bottom:14px">
            <img src="icon-192.png" alt="ZeraSalon" style="width:46px;height:46px;border-radius:12px" />
            <div style="text-align:left">
              <div style="font-weight:800;font-size:18px;color:#10261d">ZeraSalon Nhân Viên</div>
              <div style="font-size:12px;font-weight:700;color:#1b7f56">CHỈ DÀNH CHO ĐIỆN THOẠI iOS &amp; ANDROID</div>
            </div>
          </div>

          <p style="font-size:14px;color:#52685d;line-height:1.6;margin:0 0 18px">
            Ứng dụng xem lương &amp; hoa hồng nhân viên được thiết kế riêng cho điện thoại cá nhân. Vui lòng dùng <strong>iPhone hoặc Android</strong> quét mã QR bên dưới để mở và cài đặt App:
          </p>

          <div style="background:#f4f9f6;border:2px dashed #1b7f56;border-radius:16px;padding:18px;display:inline-block;margin-bottom:16px">
            <img src="${qrSrc}" alt="Mã QR App Nhân Viên ZeraSalon" style="width:210px;height:210px;display:block;border-radius:10px" />
          </div>

          <div style="font-size:12.5px;color:#52685d;margin-bottom:18px">
            Đường dẫn trên điện thoại: <code style="color:#1b7f56;font-weight:700">${esc(staffUrl)}</code>
          </div>

          <div style="display:flex;flex-direction:column;gap:10px">
            <button type="button" class="btn btn-primary btn-full" id="btn-copy-staff-link" style="height:44px">Sao chép link gửi Zalo cho nhân viên</button>
            <a href="quanly.html" class="btn btn-secondary btn-full" style="height:42px;text-decoration:none;display:inline-flex;align-items:center;justify-content:center">← Mở Trang Quản Lý Salon (Máy tính)</a>
          </div>
        </div>
      </div>
    `;
    const copyBtn = root.querySelector('#btn-copy-staff-link');
    if (copyBtn) {
      copyBtn.addEventListener('click', async () => {
        try {
          await navigator.clipboard.writeText(staffUrl);
          showToast('Đã sao chép link App Nhân viên để gửi cho thợ!');
        } catch (_) {
          prompt('Sao chép đường dẫn App Nhân viên:', staffUrl);
        }
      });
    }
  }

  async function init() {
    if (!isMobileDevice()) {
      renderDesktopOnlyBlock();
      return;
    }
    await Sec.ensureDefaultTenant();
    const ctx = Sec.getCurrentContext();
    if (!ctx || !Sec.isStaffPortalRole(ctx.user.role)) {
      renderStaffLogin();
      return;
    }
    await syncFromCloudAndRender();
  }

  // Đồng bộ tự động theo thời gian thực ngay khi Chủ Salon / Thu ngân cập nhật bill, chấm công hay trả lương
  window.addEventListener('storage', (e) => {
    if (!e.key) return;
    if (e.key.startsWith('zerasalon_tenant_') || e.key.startsWith('zerasalon_tenants_registry') || e.key.startsWith('zerasalon_active_session')) {
      const ctx = Sec.getCurrentContext();
      if (!ctx || !Sec.isStaffPortalRole(ctx.user.role)) {
        renderStaffLogin();
      } else {
        renderStaffPortal();
      }
    }
  });

  init();
})();
