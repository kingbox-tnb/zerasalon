// Nền tảng Quản lý Salon ZeraSalon - 100% Tiếng Việt
(function () {
  'use strict';

  const Sec = window.ZeraSecurity;

  // ===== Tiện ích chung =====
  const esc = (str) =>
    String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

  const formatVND = (n) => `${Math.round(Number(n) || 0).toLocaleString('vi-VN')} đ`;

  const parseMoney = (val) => {
    const digits = String(val ?? '').replace(/[^\d]/g, '');
    return digits ? Number(digits) : 0;
  };

  const formatMoneyInput = (val) => {
    const num = Math.max(0, Math.round(Number(val) || 0));
    return num === 0 ? '' : num.toLocaleString('en-US');
  };

  // ===== Bộ xuất Excel (.xlsx chuẩn cột, có fallback .xls XML khi offline) =====
  function exportExcelWorkbook(baseFileName, sheets) {
    // sheets: [{ name: 'SheetName', headers: [...], rows: [[...], ...] }]
    const cleanSheetName = (name) =>
      String(name || 'DuLieu')
        .replace(/[\\/?*[\]:]/g, ' ')
        .trim()
        .slice(0, 31) || 'DuLieu';

    if (window.XLSX && window.XLSX.utils) {
      const wb = window.XLSX.utils.book_new();
      sheets.forEach((sh) => {
        const aoa = [sh.headers, ...sh.rows];
        const ws = window.XLSX.utils.aoa_to_sheet(aoa);
        // Tự động căn độ rộng từng cột để không bị #### hoặc che chữ
        ws['!cols'] = sh.headers.map((h, colIdx) => {
          let maxLen = String(h ?? '').length;
          sh.rows.forEach((r) => {
            const cellStr = String(r[colIdx] ?? '');
            if (cellStr.length > maxLen) maxLen = cellStr.length;
          });
          return { wch: Math.min(55, Math.max(12, maxLen + 4)) };
        });
        window.XLSX.utils.book_append_sheet(wb, ws, cleanSheetName(sh.name));
      });
      window.XLSX.writeFile(wb, `${baseFileName}.xlsx`);
      if (Sec) Sec.logAudit(`Xuất Excel: ${baseFileName}.xlsx`);
      showToast(`Đã xuất file Excel "${baseFileName}.xlsx"`);
      return;
    }

    // Fallback offline: Excel SpreadsheetML XML (.xls) chuẩn UTF-8 nhiều sheet
    const xmlEsc = (v) =>
      String(v ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

    const sheetsXML = sheets
      .map((sh) => {
        const colDefs = sh.headers
          .map((h, i) => {
            let maxLen = String(h ?? '').length;
            sh.rows.forEach((r) => { maxLen = Math.max(maxLen, String(r[i] ?? '').length); });
            return `<Column ss:AutoFitWidth="1" ss:Width="${Math.min(320, Math.max(80, maxLen * 7 + 20))}"/>`;
          })
          .join('');
        const headerRow = `<Row>${sh.headers.map((h) => `<Cell ss:StyleID="hdr"><Data ss:Type="String">${xmlEsc(h)}</Data></Cell>`).join('')}</Row>`;
        const dataRows = sh.rows
          .map(
            (r) =>
              `<Row>${r
                .map((v) =>
                  typeof v === 'number' && Number.isFinite(v)
                    ? `<Cell ss:StyleID="num"><Data ss:Type="Number">${v}</Data></Cell>`
                    : `<Cell><Data ss:Type="String">${xmlEsc(v)}</Data></Cell>`
                )
                .join('')}</Row>`
          )
          .join('');
        return `<Worksheet ss:Name="${xmlEsc(cleanSheetName(sh.name))}"><Table>${colDefs}${headerRow}${dataRows}</Table></Worksheet>`;
      })
      .join('');

    const xml = `<?xml version="1.0" encoding="UTF-8"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Styles>
  <Style ss:ID="hdr"><Font ss:Bold="1"/><Interior ss:Color="#F3EDE6" ss:Pattern="Solid"/></Style>
  <Style ss:ID="num"><NumberFormat ss:Format="#,##0"/></Style>
 </Styles>
 ${sheetsXML}
</Workbook>`;

    const blob = new Blob([xml], { type: 'application/vnd.ms-excel;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${baseFileName}.xls`;
    a.click();
    URL.revokeObjectURL(url);
    showToast(`Đã xuất file Excel "${baseFileName}.xls"`);
  }

  // ===== Các hàm dựng bảng dữ liệu đầy đủ từng cột cho từng phân hệ =====
  function buildAppointmentsSheet(list) {
    return {
      name: 'LichHen',
      headers: ['Mã lịch', 'Ngày hẹn', 'Giờ hẹn', 'Khách hàng', 'Số điện thoại', 'Nhân viên phụ trách', 'Dịch vụ', 'Thời lượng (phút)', 'Tạm tính (VNĐ)', 'Trạng thái', 'Ghi chú'],
      rows: list.map((a) => [
        a.id,
        formatDateVN(a.date),
        a.time,
        a.customerName,
        a.phone || '',
        getStaffById(a.staffId)?.name || 'Chưa gán',
        (a.serviceIds || []).map((id) => getServiceById(id)?.name).filter(Boolean).join(', '),
        calcApptDuration(a),
        calcApptTotal(a),
        window.STATUS_LABELS[a.status] || a.status,
        a.notes || '',
      ]),
    };
  }

  function buildServicesSheet(list) {
    return {
      name: 'DichVu',
      headers: ['Mã DV', 'Tên dịch vụ', 'Nhóm dịch vụ', 'Thời lượng (phút)', 'Đơn giá (VNĐ)', 'Trạng thái'],
      rows: list.map((s) => [
        s.id,
        s.name,
        s.category,
        Number(s.duration) || 0,
        Number(s.price) || 0,
        s.active ? 'Đang áp dụng' : 'Tạm ngưng',
      ]),
    };
  }

  function buildCustomersSheet(list) {
    return {
      name: 'KhachHang',
      headers: ['Mã KH', 'Họ tên', 'Số điện thoại', 'Giới tính', 'Hạng thành viên', 'Số lượt đến', 'Tổng chi tiêu (VNĐ)', 'Lần đến gần nhất', 'Số dư ví thẻ (VNĐ)', 'Giảm giá thẻ (%)', 'Thẻ buổi đang có', 'Đánh giá nội bộ (★)', 'Nhãn lưu ý', 'Ghi chú'],
      rows: list.map((c) => [
        c.id,
        c.name,
        c.phone || '',
        c.gender || '',
        getTier(c.totalSpent).label,
        Number(c.visits) || 0,
        Number(c.totalSpent) || 0,
        c.lastVisit ? formatDateVN(c.lastVisit) : '',
        Number(c.cardBalance) || 0,
        Number(c.cardDiscount) || 0,
        (c.serviceCards || []).map((sc) => `${sc.name} (${sc.remainingSessions}/${sc.totalSessions} buổi)`).join('; '),
        Number(c.customerRating) || 5,
        (c.customerTags || []).join(', '),
        c.notes || '',
      ]),
    };
  }

  function buildStaffSheet(list) {
    return {
      name: 'NhanVien',
      headers: ['Mã NV', 'Họ tên', 'Chức vụ', 'Số điện thoại', 'Trạng thái', 'Lương cứng (VNĐ)', 'Ngày công chuẩn', 'Phụ cấp cố định (VNĐ)', 'Hoa hồng (%)', 'Số hóa đơn', 'Tổng doanh số (VNĐ)', 'Tổng hoa hồng (VNĐ)', 'Điểm đánh giá TB', 'Số lượt đánh giá', 'Tài khoản ngân hàng'],
      rows: list.map((s) => {
        const invs = state.invoices.filter((i) => isStaffInInvoice(i, s.id));
        const rev = invs.reduce((sum, i) => sum + getStaffRevenueFromInvoice(i, s.id), 0);
        const comm = invs.reduce((sum, i) => sum + getInvoiceCommission(i, s), 0);
        const rating = getStaffRatingStats(s.id);
        return [
          s.id,
          s.name,
          s.role,
          s.phone || '',
          s.status === 'active' ? 'Đang làm việc' : 'Nghỉ phép',
          Number(s.baseSalary) || 0,
          Number(s.standardDays) || 26,
          Number(s.allowance) || 0,
          Number(s.commission) || 0,
          invs.length,
          rev,
          comm,
          rating.count ? Number(rating.avg.toFixed(1)) : 0,
          rating.count,
          s.bankAccount || '',
        ];
      }),
    };
  }

  function buildPayrollSheet(month) {
    return {
      name: `BangLuong_${month}`,
      headers: ['Kỳ lương', 'Mã NV', 'Họ tên', 'Chức vụ', 'Ngày công thực tế', 'Ngày công chuẩn', 'Lương cứng chuẩn (VNĐ)', 'Lương theo công (VNĐ)', 'Số HĐ tháng', 'Doanh số tháng (VNĐ)', 'Hoa hồng tháng (VNĐ)', 'Phụ cấp (VNĐ)', 'Thưởng / Tip (VNĐ)', 'Lý do thưởng', 'Tạm ứng (VNĐ)', 'Khấu trừ / Phạt (VNĐ)', 'Lý do khấu trừ', 'Tổng thu nhập (VNĐ)', 'Thực lĩnh (VNĐ)', 'Trạng thái', 'Ngày trả', 'Hình thức trả', 'Tài khoản ngân hàng', 'Ghi chú chi trả'],
      rows: state.staff.map((st) => {
        const c = calcStaffPayroll(month, st);
        return [
          formatMonthVN(month),
          st.id,
          st.name,
          st.role,
          c.workDays,
          c.standardDays,
          c.baseSalary,
          c.proratedBase,
          c.invoiceCount,
          c.revenue,
          c.commissionTotal,
          c.allowance,
          c.bonus,
          c.rec.bonusNote || '',
          c.advance,
          c.deduction,
          c.rec.deductionNote || '',
          c.gross,
          c.net,
          c.rec.paid ? 'Đã trả' : 'Chưa trả',
          c.rec.paidDate ? formatDateVN(c.rec.paidDate) : '',
          c.rec.paid ? (c.rec.paidMethod === 'cash' ? 'Tiền mặt' : 'Chuyển khoản') : '',
          st.bankAccount || '',
          c.rec.paidNote || '',
        ];
      }),
    };
  }

  function buildInventorySheet(list) {
    return {
      name: 'KhoSanPham',
      headers: ['Mã SKU', 'Tên sản phẩm', 'Nhóm hàng', 'Đơn vị tính', 'Tồn kho', 'Tồn tối thiểu', 'Giá nhập (VNĐ)', 'Giá bán lẻ (VNĐ)', 'Giá trị tồn nhập (VNĐ)', 'Giá trị tồn bán (VNĐ)', 'Trạng thái'],
      rows: list.map((p) => [
        p.sku,
        p.name,
        p.category,
        p.unit,
        Number(p.stock) || 0,
        Number(p.minStock) || 0,
        Number(p.importPrice) || 0,
        Number(p.retailPrice) || 0,
        (Number(p.stock) || 0) * (Number(p.importPrice) || 0),
        (Number(p.stock) || 0) * (Number(p.retailPrice) || 0),
        p.stock <= 0 ? 'Hết hàng' : p.stock <= p.minStock ? 'Sắp hết' : 'Còn hàng',
      ]),
    };
  }

  function buildInvoicesSheet(list) {
    return {
      name: 'HoaDon',
      headers: ['Mã HĐ', 'Ngày', 'Giờ', 'Khách hàng', 'Nhân viên', 'Hình thức thanh toán', 'Tạm tính (VNĐ)', 'Trừ thẻ buổi (VNĐ)', 'Giảm thẻ TV (%)', 'Giảm thẻ TV (VNĐ)', 'Giảm thêm (VNĐ)', 'Tổng giảm giá (VNĐ)', 'Thành tiền (VNĐ)', 'Cách tính hoa hồng', 'Hoa hồng NV (VNĐ)', 'Số dư thẻ sau GD (VNĐ)', 'Chi tiết dịch vụ / sản phẩm', 'Ghi chú'],
      rows: list.map((inv) => [
        inv.id,
        formatDateVN(inv.date),
        inv.time || '',
        inv.customerName,
        formatInvoiceStaffNames(inv),
        window.PAYMENT_LABELS[inv.paymentMethod] || inv.paymentMethod,
        Number(inv.subtotal) || 0,
        Number(inv.sessionDiscountAmount) || 0,
        Number(inv.cardDiscountPct) || 0,
        Number(inv.cardDiscountAmount) || 0,
        Number(inv.manualDiscountAmount) || 0,
        Number(inv.discountAmount) || 0,
        Number(inv.total) || 0,
        inv.commissionBaseMode === 'card_actual'
          ? 'Giá thực/buổi thẻ'
          : inv.commissionBaseMode === 'total'
          ? 'Trên thực thu sau giảm'
          : 'Trên giá niêm yết',
        getInvoiceCommission(inv),
        typeof inv.cardBalanceAfter === 'number' ? inv.cardBalanceAfter : '',
        (inv.items || []).map((i) => `${i.name} (x${i.qty})`).join('; '),
        inv.notes || '',
      ]),
    };
  }

  function buildReviewsSheet(list) {
    return {
      name: 'DanhGia',
      headers: ['Mã ĐG', 'Ngày', 'Giờ', 'Mã HĐ', 'Khách hàng', 'Nhân viên', 'Điểm Salon (★)', 'Điểm Nhân viên (★)', 'Nhãn góp ý', 'Nhận xét chi tiết'],
      rows: list.map((r) => [
        r.id,
        formatDateVN(r.date),
        r.time || '',
        r.invoiceId || '',
        r.customerName || '',
        getStaffById(r.staffId)?.name || '',
        Number(r.salonRating) || 0,
        Number(r.staffRating) || 0,
        (r.tags || []).join(', '),
        r.comment || '',
      ]),
    };
  }

  function exportAllSalonDataExcel() {
    if (Sec && !Sec.hasPermission('export_all_excel')) {
      showToast('Chỉ Chủ Salon mới có quyền xuất toàn bộ dữ liệu Excel!', 'error');
      return;
    }
    const month = ui.payrollMonth || todayISO().slice(0, 7);
    exportExcelWorkbook(`toan-bo-du-lieu-salon-${todayISO()}`, [
      buildInvoicesSheet(state.invoices),
      buildAppointmentsSheet(state.appointments),
      buildCustomersSheet(state.customers),
      buildServicesSheet(state.services),
      buildStaffSheet(state.staff),
      buildPayrollSheet(month),
      buildInventorySheet(state.products),
      buildReviewsSheet(state.reviews || []),
    ]);
  }

  const formatShortVND = (n) => {
    const v = Number(n) || 0;
    if (v >= 1_000_000) return `${(v / 1_000_000).toFixed(v % 1_000_000 === 0 ? 0 : 1).replace('.', ',')}tr`;
    if (v >= 1_000) return `${Math.round(v / 1_000)}k`;
    return `${v}`;
  };

  const todayISO = () => {
    const d = new Date();
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  };

  const nowTime = () => {
    const d = new Date();
    return `${String(d.getHours()).padStart(2, '0')}:${String(d.getMinutes()).padStart(2, '0')}`;
  };

  const formatDateVN = (iso) => {
    if (!iso) return '—';
    const [y, m, d] = iso.split('-');
    return `${d}/${m}/${y}`;
  };

  const shortDayLabel = (iso) => {
    const [y, m, d] = iso.split('-').map(Number);
    const dt = new Date(y, m - 1, d);
    const days = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
    return `${days[dt.getDay()]} ${String(d).padStart(2, '0')}`;
  };

  const uid = (prefix) => `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;

  const initials = (name) => {
    const parts = String(name || '?').trim().split(/\s+/);
    if (parts.length === 1) return parts[0].slice(0, 2).toUpperCase();
    return (parts[0][0] + parts[parts.length - 1][0]).toUpperCase();
  };

  const getTier = (totalSpent) => {
    const t = Number(totalSpent) || 0;
    if (t >= 7_000_000) return { label: 'VIP', cls: 'badge-vip' };
    if (t >= 3_500_000) return { label: 'Vàng', cls: 'badge-gold' };
    if (t >= 1_500_000) return { label: 'Bạc', cls: 'badge-silver' };
    return { label: 'Thường', cls: 'badge-regular' };
  };

  const getStaffById = (id) => state.staff.find((s) => s.id === id);
  const getCustomerById = (id) => state.customers.find((c) => c.id === id);
  const getServiceById = (id) => state.services.find((s) => s.id === id);
  const getProductById = (id) => state.products.find((p) => p.id === id);

  const calcApptTotal = (appt) =>
    (appt.serviceIds || []).reduce((sum, id) => sum + (getServiceById(id)?.price || 0), 0);

  const calcApptDuration = (appt) =>
    (appt.serviceIds || []).reduce((sum, id) => sum + (getServiceById(id)?.duration || 0), 0);

  // ===== Quản lý State & LocalStorage (Tách biệt theo từng Chủ Salon) =====
  function getActiveStorageKey() {
    return Sec ? Sec.getTenantStorageKey() : window.SALON_STORAGE_KEY;
  }

  function loadState() {
    const key = getActiveStorageKey();
    try {
      const raw = localStorage.getItem(key);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && Array.isArray(parsed.services) && Array.isArray(parsed.appointments)) {
          if (!Array.isArray(parsed.productCategories) || parsed.productCategories.length === 0) {
            const existingCats = (parsed.products || []).map((p) => p.category).filter(Boolean);
            parsed.productCategories = [...new Set([...window.PRODUCT_CATEGORIES, ...existingCats])];
          }
          if (Array.isArray(parsed.customers)) {
            parsed.customers.forEach((c) => {
              if (!Array.isArray(c.serviceCards)) c.serviceCards = [];
              if (typeof c.customerRating !== 'number') c.customerRating = 5;
              if (!Array.isArray(c.customerTags)) c.customerTags = [];
            });
          }
          if (Array.isArray(parsed.staff)) {
            const defaultBase = [9000000, 7500000, 7000000, 6000000, 5000000];
            parsed.staff.forEach((s, idx) => {
              if (typeof s.baseSalary !== 'number') s.baseSalary = defaultBase[idx] ?? 6000000;
              if (typeof s.standardDays !== 'number') s.standardDays = 26;
              if (typeof s.allowance !== 'number') s.allowance = 500000;
              if (typeof s.bankAccount !== 'string') s.bankAccount = '';
            });
          }
          if (!parsed.payroll || typeof parsed.payroll !== 'object') {
            parsed.payroll = {};
          }
          if (!Array.isArray(parsed.reviews)) {
            parsed.reviews = window.buildSeedData().reviews || [];
          }
          return parsed;
        }
      }
    } catch (_) {}
    const ctx = Sec ? Sec.getCurrentContext() : null;
    const isDemo = !ctx || ctx.tenant.id === 'zera_demo';
    const initial = isDemo
      ? window.buildSeedData()
      : window.buildEmptySalonData(ctx.tenant.salonName, ctx.tenant.phone);
    localStorage.setItem(key, JSON.stringify(initial));
    return initial;
  }

  let state = loadState();

  function getProductCategories() {
    if (!Array.isArray(state.productCategories) || state.productCategories.length === 0) {
      state.productCategories = [...window.PRODUCT_CATEGORIES];
    }
    return state.productCategories;
  }

  function saveState() {
    localStorage.setItem(getActiveStorageKey(), JSON.stringify(state));
    const ctx = Sec ? Sec.getCurrentContext() : null;
    if (ctx && window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      window.ZeraCloud.saveSalonStateDebounced(ctx.tenant.id, state);
    }
    updateBadges();
    const brandNameEl = document.getElementById('sidebar-salon-name');
    if (brandNameEl) brandNameEl.textContent = state.settings.salonName || 'ZeraSalon';
  }

  function createEmptyDraft(seqNum) {
    const firstId = state.staff[0]?.id || '';
    return {
      id: uid('draft'),
      label: `HĐ ${seqNum}`,
      cart: [],
      customerId: '',
      usedCardMap: {},
      staffId: firstId,
      staffSplits: firstId ? [{ staffId: firstId, sharePct: 100 }] : [],
      discountType: 'percent',
      discountValue: 0,
      applyCardDiscount: true,
      commissionBaseMode: 'subtotal',
      payment: 'transfer',
      notes: '',
      linkedApptId: null,
    };
  }

  function ensurePosDrafts() {
    if (!Array.isArray(state.posDrafts) || state.posDrafts.length === 0) {
      state.posDrafts = [createEmptyDraft(1)];
      state.posDraftSeq = 2;
    }
    if (!state.posDraftSeq) state.posDraftSeq = state.posDrafts.length + 1;
    if (!ui.activeDraftId || !state.posDrafts.some((d) => d.id === ui.activeDraftId)) {
      ui.activeDraftId = state.posDrafts[0].id;
    }
    return state.posDrafts.find((d) => d.id === ui.activeDraftId);
  }

  function syncDraftToUI(draft) {
    ui.posCart = draft.cart;
    ui.posCustomerId = draft.customerId;
    ui.posUsedCardMap = draft.usedCardMap;
    ui.posStaffId = draft.staffId;
    if (!Array.isArray(draft.staffSplits) || draft.staffSplits.length === 0) {
      const sid = draft.staffId || state.staff[0]?.id || '';
      draft.staffSplits = sid ? [{ staffId: sid, sharePct: 100 }] : [];
    }
    ui.posStaffSplits = draft.staffSplits;
    ui.posDiscountType = draft.discountType;
    ui.posDiscountValue = draft.discountValue;
    ui.posApplyCardDiscount = draft.applyCardDiscount;
    ui.posCommissionBaseMode = draft.commissionBaseMode;
    ui.posPayment = draft.payment;
    ui.posNotes = draft.notes;
    ui.posLinkedApptId = draft.linkedApptId;
  }

  function syncUIToDraft() {
    const draft = ensurePosDrafts();
    draft.cart = ui.posCart;
    draft.customerId = ui.posCustomerId;
    draft.usedCardMap = ui.posUsedCardMap;
    draft.staffId = ui.posStaffId;
    draft.staffSplits = ui.posStaffSplits;
    draft.discountType = ui.posDiscountType;
    draft.discountValue = ui.posDiscountValue;
    draft.applyCardDiscount = ui.posApplyCardDiscount;
    draft.commissionBaseMode = ui.posCommissionBaseMode;
    draft.payment = ui.posPayment;
    draft.notes = ui.posNotes;
    draft.linkedApptId = ui.posLinkedApptId;
    saveState();
  }

  // State giao diện tạm thời
  const ui = {
    view: 'dashboard',
    apptMode: 'list', // 'list' | 'timeline'
    apptDate: todayISO(),
    apptStatus: 'all',
    apptStaff: 'all',
    apptSearch: '',
    posTab: 'services', // 'services' | 'products'
    posCategory: 'Tất cả',
    posSearch: '',
    activeDraftId: null,
    posCart: [],
    posCustomerId: '',
    posCustQuery: '',
    posCustOpen: false,
    posUsedCardMap: {}, // { [cartIdx]: serviceCardId }
    posStaffId: state.staff[0]?.id || '',
    posStaffSplits: state.staff[0]?.id ? [{ staffId: state.staff[0].id, sharePct: 100 }] : [],
    posDiscountType: 'percent',
    posDiscountValue: 0,
    posApplyCardDiscount: true,
    posCommissionBaseMode: 'subtotal', // 'subtotal' (giá gốc) | 'total' (thực thu sau giảm)
    posPayment: 'transfer',
    posNotes: '',
    posLinkedApptId: null,
    serviceCategory: 'Tất cả',
    serviceSearch: '',
    customerSearch: '',
    customerTier: 'all',
    inventoryCategory: 'Tất cả',
    inventoryStockFilter: 'all',
    inventorySearch: '',
    invoiceFrom: '',
    invoiceTo: '',
    invoicePayment: 'all',
    invoiceSearch: '',
    reviewStar: 'all',
    reviewStaff: 'all',
    reviewSearch: '',
    staffTab: 'list', // 'list' | 'payroll'
    payrollMonth: todayISO().slice(0, 7),
  };

  const renderStars = (score) => {
    const n = Math.round(Number(score) || 0);
    return `<span class="star-text">${'★'.repeat(Math.max(0, Math.min(5, n)))}${'☆'.repeat(Math.max(0, 5 - n))}</span>`;
  };

  const getSalonRatingStats = () => {
    const list = state.reviews || [];
    if (!list.length) return { avg: 0, count: 0 };
    const sum = list.reduce((s, r) => s + (Number(r.salonRating) || 0), 0);
    return { avg: sum / list.length, count: list.length };
  };

  const getStaffRatingStats = (staffId) => {
    const list = (state.reviews || []).filter((r) => r.staffId === staffId && r.staffRating > 0);
    if (!list.length) return { avg: 0, count: 0 };
    const sum = list.reduce((s, r) => s + (Number(r.staffRating) || 0), 0);
    return { avg: sum / list.length, count: list.length };
  };

  const getCustomerTagTone = (label) => {
    const found = (window.CUSTOMER_EVAL_TAGS || []).find((t) => t.label === label);
    return found?.tone || 'normal';
  };

  const VIEW_META = {
    dashboard: { title: 'Tổng quan', subtitle: 'Theo dõi doanh thu, lịch hẹn và tình hình salon hôm nay' },
    appointments: { title: 'Quản lý lịch hẹn', subtitle: 'Sắp xếp lịch đặt, phân công thợ và theo dõi trạng thái' },
    pos: { title: 'Thu ngân (POS)', subtitle: 'Tạo hóa đơn nhanh cho dịch vụ & sản phẩm bán lẻ' },
    services: { title: 'Danh mục dịch vụ', subtitle: 'Quản lý bảng giá, nhóm dịch vụ và thời gian thực hiện' },
    customers: { title: 'Khách hàng (CRM)', subtitle: 'Lưu trữ hồ sơ, thẻ thành viên, đánh giá và lịch sử làm đẹp' },
    staff: { title: 'Nhân viên & Hoa hồng', subtitle: 'Theo dõi lịch làm việc, doanh số, hoa hồng và đánh giá sao' },
    inventory: { title: 'Kho sản phẩm', subtitle: 'Kiểm soát tồn kho, nhập/xuất và cảnh báo sắp hết hàng' },
    invoices: { title: 'Hóa đơn & Báo cáo', subtitle: 'Tra cứu hóa đơn, in lại phiếu và xuất báo cáo Excel (CSV)' },
    reviews: { title: 'Đánh giá & Phản hồi', subtitle: 'Đánh giá chất lượng Salon, tay nghề nhân viên và hồ sơ khách hàng' },
  };

  // ===== Toast =====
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

  // ===== Modal & Drawer =====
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

  let paymentPollTimer = null;
  function clearPaymentPoll() {
    if (paymentPollTimer) {
      clearInterval(paymentPollTimer);
      paymentPollTimer = null;
    }
  }

  function closeModal() {
    clearPaymentPoll();
    modalRoot.classList.add('hidden');
    modalBody.innerHTML = '';
    modalFooter.innerHTML = '';
  }

  document.getElementById('modal-close').addEventListener('click', closeModal);
  // Không tự đóng hộp thoại nhập liệu khi click ra vùng nền ngoài để tránh mất dữ liệu đang điền dở

  const drawerRoot = document.getElementById('drawer-root');
  const drawerTitle = document.getElementById('drawer-title');
  const drawerBody = document.getElementById('drawer-body');

  function openDrawer(title, bodyHTML) {
    drawerTitle.textContent = title;
    drawerBody.innerHTML = bodyHTML;
    drawerRoot.classList.remove('hidden');
  }

  function closeDrawer() {
    drawerRoot.classList.add('hidden');
    drawerBody.innerHTML = '';
  }

  document.getElementById('drawer-close').addEventListener('click', closeDrawer);
  drawerRoot.addEventListener('click', (e) => {
    if (e.target === drawerRoot) closeDrawer();
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      if (!modalRoot.classList.contains('hidden')) closeModal();
      if (!drawerRoot.classList.contains('hidden')) closeDrawer();
    }
  });

  // ===== Mobile Sidebar =====
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('sidebar-overlay');
  const toggleSidebar = (open) => {
    sidebar.classList.toggle('open', open);
    overlay.classList.toggle('open', open);
  };
  document.getElementById('btn-menu').addEventListener('click', () => toggleSidebar(true));
  overlay.addEventListener('click', () => toggleSidebar(false));

  // ===== Navigation & Badges =====
  function updateBadges() {
    const today = todayISO();
    const activeAppts = state.appointments.filter(
      (a) => a.date === today && a.status !== 'completed' && a.status !== 'cancelled'
    ).length;
    const apptBadge = document.getElementById('badge-appointments');
    apptBadge.textContent = activeAppts;
    apptBadge.classList.toggle('zero', activeAppts === 0);

    const lowStock = state.products.filter((p) => p.stock <= p.minStock).length;
    const stockBadge = document.getElementById('badge-lowstock');
    stockBadge.textContent = lowStock;
    stockBadge.classList.toggle('zero', lowStock === 0);
  }

  function navigate(view) {
    if (!VIEW_META[view]) return;
    ui.view = view;
    toggleSidebar(false);
    document.querySelectorAll('.nav-item[data-view]').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.view === view);
    });
    document.querySelectorAll('.mnav-item[data-mview]').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.mview === view);
    });
    document.getElementById('page-title').textContent = VIEW_META[view].title;
    document.getElementById('page-subtitle').textContent = VIEW_META[view].subtitle;
    renderCurrentView();
    window.scrollTo(0, 0);
  }

  document.querySelectorAll('.nav-item[data-view]').forEach((btn) => {
    btn.addEventListener('click', () => navigate(btn.dataset.view));
  });
  document.querySelectorAll('.mnav-item[data-mview]').forEach((btn) => {
    btn.addEventListener('click', () => navigate(btn.dataset.mview));
  });
  const mnavMore = document.getElementById('mobile-nav-more');
  if (mnavMore) mnavMore.addEventListener('click', () => toggleSidebar(true));

  document.getElementById('quick-lock-screen').addEventListener('click', () => {
    if (Sec) {
      Sec.lockScreen();
      renderAuthGate();
    }
  });
  document.getElementById('quick-new-appointment').addEventListener('click', () => openAppointmentModal());
  document.getElementById('quick-new-pos').addEventListener('click', () => navigate('pos'));
  const billingBtn = document.getElementById('btn-open-billing');
  if (billingBtn) billingBtn.addEventListener('click', openUpgradePaymentModal);
  document.getElementById('btn-open-security').addEventListener('click', openSecurityModal);
  document.getElementById('btn-open-settings').addEventListener('click', () => {
    if (Sec && !Sec.hasPermission('manage_settings')) {
      showToast('Chỉ Chủ Salon mới được thay đổi Cài đặt Salon!', 'error');
      return;
    }
    openSettingsModal();
  });

  function renderCurrentView() {
    const container = document.getElementById('view-container');
    switch (ui.view) {
      case 'dashboard': renderDashboard(container); break;
      case 'appointments': renderAppointments(container); break;
      case 'pos': renderPOS(container); break;
      case 'services': renderServices(container); break;
      case 'customers': renderCustomers(container); break;
      case 'staff': renderStaff(container); break;
      case 'inventory': renderInventory(container); break;
      case 'invoices': renderInvoices(container); break;
      case 'reviews': renderReviews(container); break;
    }
  }

  // ===== 1. TỔNG QUAN (DASHBOARD) =====
  function renderDashboard(el) {
    const today = todayISO();
    const todayInvoices = state.invoices.filter((i) => i.date === today);
    const todayCardUsed = todayInvoices.filter((i) => i.paymentMethod === 'card_balance').reduce((s, i) => s + i.total, 0);
    const todayRevenue = todayInvoices.filter((i) => i.paymentMethod !== 'card_balance').reduce((s, i) => s + i.total, 0);
    const todayAppts = state.appointments
      .filter((a) => a.date === today)
      .sort((a, b) => a.time.localeCompare(b.time));
    const inProgressCount = todayAppts.filter((a) => a.status === 'in_progress').length;
    const completedCount = todayAppts.filter((a) => a.status === 'completed').length;
    const lowStockItems = state.products.filter((p) => p.stock <= p.minStock);
    const salonRating = getSalonRatingStats();

    // Thực thu 7 ngày gần nhất (không cộng trùng hóa đơn trừ thẻ TV)
    const last7 = [];
    for (let i = 6; i >= 0; i--) {
      const d = new Date();
      d.setDate(d.getDate() - i);
      const iso = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
      const rev = state.invoices
        .filter((inv) => inv.date === iso && inv.paymentMethod !== 'card_balance')
        .reduce((s, inv) => s + inv.total, 0);
      last7.push({ iso, label: shortDayLabel(iso), rev, isToday: iso === today });
    }
    const maxRev = Math.max(...last7.map((d) => d.rev), 500000);
    const total7Rev = last7.reduce((s, d) => s + d.rev, 0);

    // Cơ cấu doanh thu theo nhóm dịch vụ / sản phẩm
    const catMap = {};
    state.invoices.forEach((inv) => {
      inv.items.forEach((item) => {
        const key = item.type === 'product' ? 'Sản phẩm bán lẻ' : (item.category || 'Khác');
        catMap[key] = (catMap[key] || 0) + item.price * item.qty;
      });
    });
    const catEntries = Object.entries(catMap).sort((a, b) => b[1] - a[1]);
    const catTotal = catEntries.reduce((s, [, v]) => s + v, 0) || 1;
    const colors = ['#1b7f56', '#34b37e', '#1f648f', '#d98a1b', '#5d8a72', '#0f573a'];

    // SVG Donut
    const radius = 56;
    const circ = 2 * Math.PI * radius;
    let offset = 0;
    const donutSegs = catEntries
      .map(([name, val], idx) => {
        const pct = val / catTotal;
        const len = pct * circ;
        const seg = `<circle cx="72" cy="72" r="${radius}" fill="none" stroke="${colors[idx % colors.length]}" stroke-width="20" stroke-dasharray="${len.toFixed(2)} ${circ.toFixed(2)}" stroke-dashoffset="${(-offset).toFixed(2)}" transform="rotate(-90 72 72)" />`;
        offset += len;
        return seg;
      })
      .join('');

    // Top nhân viên
    const staffStats = state.staff
      .map((st) => {
        const invs = state.invoices.filter((inv) => isStaffInInvoice(inv, st.id));
        const rev = invs.reduce((s, inv) => s + getStaffRevenueFromInvoice(inv, st.id), 0);
        return { st, rev, cnt: invs.length };
      })
      .sort((a, b) => b.rev - a.rev)
      .slice(0, 4);

    el.innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card">
          <div class="kpi-top">
            <span class="kpi-label">Thực thu hôm nay</span>
            <span class="kpi-icon rose"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><line x1="12" y1="2" x2="12" y2="22"/><path d="M17 5H9.5a3.5 3.5 0 0 0 0 7h5a3.5 3.5 0 0 1 0 7H6"/></svg></span>
          </div>
          <div class="kpi-value">${formatVND(todayRevenue)}</div>
          <div class="kpi-foot"><strong>${todayInvoices.length}</strong> hóa đơn${todayCardUsed > 0 ? ` · Trừ thẻ: <strong>${formatShortVND(todayCardUsed)}</strong>` : ''}</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-top">
            <span class="kpi-label">Lịch hẹn hôm nay</span>
            <span class="kpi-icon blue"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg></span>
          </div>
          <div class="kpi-value">${todayAppts.length}</div>
          <div class="kpi-foot"><strong>${inProgressCount}</strong> đang làm · <strong>${completedCount}</strong> hoàn thành</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-top">
            <span class="kpi-label">Tổng khách hàng</span>
            <span class="kpi-icon sage"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/></svg></span>
          </div>
          <div class="kpi-value">${state.customers.length}</div>
          <div class="kpi-foot"><strong>${state.customers.filter((c) => c.totalSpent >= 3500000).length}</strong> khách hạng Vàng &amp; VIP</div>
        </div>
        <div class="kpi-card" style="cursor:pointer" data-goto="reviews">
          <div class="kpi-top">
            <span class="kpi-label">Đánh giá Salon</span>
            <span class="kpi-icon amber"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/></svg></span>
          </div>
          <div class="kpi-value">${salonRating.count ? `${salonRating.avg.toFixed(1)} ★` : 'Chưa có'}</div>
          <div class="kpi-foot"><strong>${salonRating.count}</strong> lượt đánh giá · <strong>${lowStockItems.length}</strong> SP sắp hết</div>
        </div>
      </div>

      <div class="grid-2-1">
        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Doanh thu 7 ngày gần nhất</div>
              <div class="card-sub">Tổng 7 ngày: <strong>${formatVND(total7Rev)}</strong></div>
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap">
              <button class="btn btn-secondary btn-sm" id="btn-export-all-dash">Xuất toàn bộ Excel</button>
              <button class="btn btn-secondary btn-sm" data-goto="invoices">Xem báo cáo</button>
            </div>
          </div>
          <div class="card-body">
            <div class="bar-chart">
              ${last7
                .map((d) => {
                  const pct = Math.round((d.rev / maxRev) * 100);
                  return `
                  <div class="bar-col ${d.isToday ? 'today' : ''}" title="${formatDateVN(d.iso)}: ${formatVND(d.rev)}">
                    <div class="bar-val">${d.rev > 0 ? formatShortVND(d.rev) : '0'}</div>
                    <div class="bar-track"><div class="bar-fill" style="height:${d.rev > 0 ? Math.max(pct, 6) : 0}%"></div></div>
                    <div class="bar-label">${d.isToday ? 'Hôm nay' : d.label}</div>
                  </div>`;
                })
                .join('')}
            </div>
          </div>
        </div>

        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Cơ cấu doanh thu</div>
              <div class="card-sub">Theo nhóm dịch vụ &amp; bán lẻ</div>
            </div>
          </div>
          <div class="card-body">
            <div class="donut-wrap">
              <svg width="144" height="144" viewBox="0 0 144 144">
                <circle cx="72" cy="72" r="${radius}" fill="none" stroke="#f0e8df" stroke-width="20"/>
                ${donutSegs}
                <text x="72" y="68" text-anchor="middle" font-size="11" fill="#6f655c">Tổng cộng</text>
                <text x="72" y="85" text-anchor="middle" font-size="14" font-weight="700" fill="#1f1b18">${formatShortVND(catTotal)}</text>
              </svg>
              <div class="donut-legend">
                ${catEntries
                  .map(
                    ([name, val], idx) => `
                  <div class="legend-row">
                    <div class="legend-left">
                      <span class="legend-dot" style="background:${colors[idx % colors.length]}"></span>
                      <span>${esc(name)}</span>
                    </div>
                    <strong>${Math.round((val / catTotal) * 100)}%</strong>
                  </div>`
                  )
                  .join('')}
              </div>
            </div>
          </div>
        </div>
      </div>

      <div class="grid-2-1">
        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Lịch hẹn hôm nay (${formatDateVN(today)})</div>
              <div class="card-sub">Thao tác nhanh tiếp nhận và thanh toán</div>
            </div>
            <button class="btn btn-secondary btn-sm" data-goto="appointments">Tất cả lịch hẹn</button>
          </div>
          <div class="table-wrap">
            ${
              todayAppts.length === 0
                ? `<div class="empty-state"><strong>Chưa có lịch hẹn hôm nay</strong>Bấm “Đặt lịch mới” để thêm khách hàng.</div>`
                : `<table class="table">
                <thead><tr><th>Giờ</th><th>Khách hàng</th><th>Dịch vụ</th><th>Thợ phụ trách</th><th>Trạng thái</th><th class="text-right">Thao tác</th></tr></thead>
                <tbody>
                  ${todayAppts
                    .map((a) => {
                      const st = getStaffById(a.staffId);
                      const svNames = a.serviceIds.map((id) => getServiceById(id)?.name).filter(Boolean).join(', ');
                      return `<tr>
                        <td class="fw-600">${esc(a.time)}</td>
                        <td><div class="fw-600">${esc(a.customerName)}</div><div class="text-small text-muted">${esc(a.phone)}</div></td>
                        <td class="text-small">${esc(svNames || '—')}</td>
                        <td>${esc(st?.name || 'Chưa gán')}</td>
                        <td><span class="badge badge-${a.status}">${window.STATUS_LABELS[a.status]}</span></td>
                        <td><div class="actions-cell">
                          ${a.status === 'pending' ? `<button class="btn btn-secondary btn-xs" data-appt-status="${a.id}:confirmed">Xác nhận</button>` : ''}
                          ${a.status === 'confirmed' ? `<button class="btn btn-secondary btn-xs" data-appt-status="${a.id}:in_progress">Nhận khách</button>` : ''}
                          ${a.status !== 'completed' && a.status !== 'cancelled' ? `<button class="btn btn-primary btn-xs" data-appt-pay="${a.id}">Thanh toán</button>` : ''}
                        </div></td>
                      </tr>`;
                    })
                    .join('')}
                </tbody>
              </table>`
            }
          </div>
        </div>

        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Nhân viên nổi bật</div>
              <div class="card-sub">Theo doanh số hóa đơn đã ghi nhận</div>
            </div>
          </div>
          <div class="card-body">
            <div class="mini-list">
              ${staffStats
                .map(
                  ({ st, rev, cnt }) => `
                <div class="mini-item">
                  <div class="person-cell">
                    <div class="avatar">${esc(initials(st.name))}</div>
                    <div>
                      <div class="fw-600">${esc(st.name)}</div>
                      <div class="text-small text-muted">${esc(st.role)} · ${cnt} hóa đơn</div>
                    </div>
                  </div>
                  <strong style="color:var(--primary)">${formatShortVND(rev)}</strong>
                </div>`
                )
                .join('')}
            </div>
          </div>
        </div>
      </div>
    `;

    const dashExpBtn = el.querySelector('#btn-export-all-dash');
    if (dashExpBtn) dashExpBtn.addEventListener('click', exportAllSalonDataExcel);
    el.querySelectorAll('[data-goto]').forEach((b) =>
      b.addEventListener('click', () => navigate(b.dataset.goto))
    );
    el.querySelectorAll('[data-appt-status]').forEach((b) =>
      b.addEventListener('click', () => {
        const [id, status] = b.dataset.apptStatus.split(':');
        updateAppointmentStatus(id, status);
      })
    );
    el.querySelectorAll('[data-appt-pay]').forEach((b) =>
      b.addEventListener('click', () => sendAppointmentToPOS(b.dataset.apptPay))
    );
  }

  // ===== 2. QUẢN LÝ LỊCH HẸN =====
  function updateAppointmentStatus(id, status) {
    const appt = state.appointments.find((a) => a.id === id);
    if (!appt) return;
    appt.status = status;
    saveState();
    showToast(`Đã cập nhật trạng thái: ${window.STATUS_LABELS[status]}`);
    renderCurrentView();
  }

  function sendAppointmentToPOS(apptId) {
    const appt = state.appointments.find((a) => a.id === apptId);
    if (!appt) return;
    ensurePosDrafts();
    // Nếu lịch hẹn này đã có sẵn trong 1 tab hóa đơn chờ, chuyển ngay sang tab đó
    let targetDraft = state.posDrafts.find((d) => d.linkedApptId === appt.id);
    if (!targetDraft) {
      const current = ensurePosDrafts();
      // Nếu tab hiện tại đang trống thì dùng luôn, ngược lại mở thêm tab mới để không ghi đè khách khác
      if (current.cart.length === 0 && !current.customerId && !current.linkedApptId) {
        targetDraft = current;
      } else {
        targetDraft = createEmptyDraft(state.posDraftSeq++);
        state.posDrafts.push(targetDraft);
      }
      targetDraft.cart = (appt.serviceIds || [])
        .map((id) => getServiceById(id))
        .filter(Boolean)
        .map((sv) => ({ type: 'service', id: sv.id, name: sv.name, category: sv.category, price: sv.price, qty: 1 }));
      targetDraft.customerId = appt.customerId || '';
      targetDraft.usedCardMap = {};
      targetDraft.applyCardDiscount = true;
      targetDraft.commissionBaseMode = 'subtotal';
      targetDraft.staffId = appt.staffId || state.staff[0]?.id || '';
      targetDraft.staffSplits = targetDraft.staffId ? [{ staffId: targetDraft.staffId, sharePct: 100 }] : [];
      targetDraft.notes = appt.notes || '';
      targetDraft.discountValue = 0;
      targetDraft.linkedApptId = appt.id;
      const cust = getCustomerById(targetDraft.customerId);
      if ((!cust || !(cust.cardBalance > 0)) && targetDraft.payment === 'card_balance') {
        targetDraft.payment = 'transfer';
      }
    }
    ui.activeDraftId = targetDraft.id;
    ui.posCustQuery = '';
    ui.posCustOpen = false;
    syncDraftToUI(targetDraft);
    saveState();
    navigate('pos');
    showToast(`Đã mở ${targetDraft.label} cho ${appt.customerName}`, 'success');
  }

  function renderAppointments(el) {
    const filtered = state.appointments
      .filter((a) => {
        if (ui.apptMode === 'timeline') return a.date === ui.apptDate;
        if (ui.apptDate && a.date !== ui.apptDate) return false;
        if (ui.apptStatus !== 'all' && a.status !== ui.apptStatus) return false;
        if (ui.apptStaff !== 'all' && a.staffId !== ui.apptStaff) return false;
        if (ui.apptSearch) {
          const q = ui.apptSearch.toLowerCase();
          if (!a.customerName.toLowerCase().includes(q) && !(a.phone || '').includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => `${a.date} ${a.time}`.localeCompare(`${b.date} ${b.time}`));

    const toolbarHTML = `
      <div class="toolbar">
        <div class="toolbar-group">
          <div class="segmented">
            <button class="${ui.apptMode === 'list' ? 'active' : ''}" data-mode="list">Danh sách</button>
            <button class="${ui.apptMode === 'timeline' ? 'active' : ''}" data-mode="timeline">Bảng theo thợ</button>
          </div>
          <input type="date" class="input" id="appt-date" value="${esc(ui.apptDate)}" />
          ${ui.apptMode === 'list' ? `<button class="btn btn-secondary btn-sm" id="appt-all-dates">Tất cả ngày</button>` : ''}
          ${
            ui.apptMode === 'list'
              ? `
            <select class="select" id="appt-status">
              <option value="all" ${ui.apptStatus === 'all' ? 'selected' : ''}>Tất cả trạng thái</option>
              ${Object.entries(window.STATUS_LABELS)
                .map(([k, v]) => `<option value="${k}" ${ui.apptStatus === k ? 'selected' : ''}>${v}</option>`)
                .join('')}
            </select>
            <select class="select" id="appt-staff">
              <option value="all" ${ui.apptStaff === 'all' ? 'selected' : ''}>Tất cả nhân viên</option>
              ${state.staff.map((s) => `<option value="${s.id}" ${ui.apptStaff === s.id ? 'selected' : ''}>${esc(s.name)}</option>`).join('')}
            </select>
            <div class="search-box">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
              <input class="input" id="appt-search" placeholder="Tìm tên hoặc SĐT khách..." value="${esc(ui.apptSearch)}" />
            </div>`
              : ''
          }
        </div>
        <div class="toolbar-group">
          <button class="btn btn-secondary" id="btn-export-appt">Xuất Excel</button>
          <button class="btn btn-primary" id="btn-add-appt">+ Đặt lịch mới</button>
        </div>
      </div>
    `;

    let contentHTML = '';
    if (ui.apptMode === 'list') {
      contentHTML = `
        <div class="card">
          <div class="table-wrap">
            ${
              filtered.length === 0
                ? `<div class="empty-state"><strong>Không tìm thấy lịch hẹn phù hợp</strong>Hãy đổi bộ lọc ngày hoặc tạo lịch hẹn mới.</div>`
                : `<table class="table">
                  <thead>
                    <tr>
                      <th>Ngày / Giờ</th>
                      <th>Khách hàng</th>
                      <th>Dịch vụ</th>
                      <th>Thợ phụ trách</th>
                      <th class="text-right">Tạm tính</th>
                      <th>Trạng thái</th>
                      <th class="text-right">Thao tác</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${filtered
                      .map((a) => {
                        const st = getStaffById(a.staffId);
                        const svNames = a.serviceIds.map((id) => getServiceById(id)?.name).filter(Boolean).join(', ');
                        const dur = calcApptDuration(a);
                        return `<tr>
                          <td><div class="fw-600">${esc(a.time)}</div><div class="text-small text-muted">${formatDateVN(a.date)}</div></td>
                          <td><div class="fw-600">${esc(a.customerName)}</div><div class="text-small text-muted">${esc(a.phone)}</div></td>
                          <td><div>${esc(svNames || '—')}</div><div class="text-small text-muted">~${dur} phút${a.notes ? ` · ${esc(a.notes)}` : ''}</div></td>
                          <td>${esc(st?.name || 'Chưa gán')}</td>
                          <td class="text-right fw-600">${formatVND(calcApptTotal(a))}</td>
                          <td><span class="badge badge-${a.status}">${window.STATUS_LABELS[a.status]}</span></td>
                          <td>
                            <div class="actions-cell">
                              ${a.status === 'pending' ? `<button class="btn btn-secondary btn-xs" data-st="${a.id}:confirmed">Xác nhận</button>` : ''}
                              ${a.status === 'confirmed' ? `<button class="btn btn-secondary btn-xs" data-st="${a.id}:in_progress">Nhận</button>` : ''}
                              ${a.status !== 'completed' && a.status !== 'cancelled' ? `<button class="btn btn-primary btn-xs" data-pay="${a.id}">Thanh toán</button>` : ''}
                              <button class="icon-btn" title="Sửa" data-edit="${a.id}"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 1 1 3 3L7 19l-4 1 1-4Z"/></svg></button>
                              <button class="icon-btn" title="Xóa" data-del="${a.id}"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/></svg></button>
                            </div>
                          </td>
                        </tr>`;
                      })
                      .join('')}
                  </tbody>
                </table>`
            }
          </div>
        </div>
      `;
    } else {
      const hours = ['09:00', '10:00', '11:00', '12:00', '13:00', '14:00', '15:00', '16:00', '17:00', '18:00', '19:00'];
      const activeStaff = state.staff.filter((s) => s.status === 'active');
      if (activeStaff.length === 0) {
        contentHTML = `<div class="card"><div class="empty-state"><strong>Chưa có nhân viên đang làm việc</strong>Hãy thêm nhân viên ở mục <em>Nhân viên</em> để xem bảng lịch theo thợ.</div></div>`;
      } else {
      const cols = `88px repeat(${activeStaff.length}, minmax(150px, 1fr))`;
      contentHTML = `
        <div class="card timeline-wrap">
          <div class="timeline-grid">
            <div class="timeline-head" style="grid-template-columns:${cols}">
              <div class="timeline-cell">Khung giờ</div>
              ${activeStaff.map((s) => `<div class="timeline-cell">${esc(s.name)}</div>`).join('')}
            </div>
            ${hours
              .map((h) => {
                const hourPrefix = h.slice(0, 2);
                return `<div class="timeline-row" style="grid-template-columns:${cols}">
                  <div class="timeline-cell timeline-time">${h}</div>
                  ${activeStaff
                    .map((s) => {
                      const items = filtered.filter((a) => a.staffId === s.id && a.time.startsWith(hourPrefix));
                      return `<div class="timeline-cell">
                        ${items
                          .map((a) => {
                            const svNames = a.serviceIds.map((id) => getServiceById(id)?.name).filter(Boolean).join(', ');
                            return `<div class="appt-pill ${a.status}" data-edit="${a.id}">
                              <strong>${esc(a.time)} · ${esc(a.customerName)}</strong>
                              <span>${esc(svNames)}</span>
                            </div>`;
                          })
                          .join('')}
                      </div>`;
                    })
                    .join('')}
                </div>`;
              })
              .join('')}
          </div>
        </div>
      `;
      }
    }

    el.innerHTML = toolbarHTML + contentHTML;

    el.querySelectorAll('[data-mode]').forEach((b) =>
      b.addEventListener('click', () => {
        ui.apptMode = b.dataset.mode;
        if (ui.apptMode === 'timeline' && !ui.apptDate) ui.apptDate = todayISO();
        renderAppointments(el);
      })
    );
    el.querySelector('#appt-date').addEventListener('change', (e) => {
      ui.apptDate = e.target.value;
      renderAppointments(el);
    });
    const allDatesBtn = el.querySelector('#appt-all-dates');
    if (allDatesBtn) {
      allDatesBtn.addEventListener('click', () => {
        ui.apptDate = '';
        renderAppointments(el);
      });
    }
    const statusSel = el.querySelector('#appt-status');
    if (statusSel) statusSel.addEventListener('change', (e) => { ui.apptStatus = e.target.value; renderAppointments(el); });
    const staffSel = el.querySelector('#appt-staff');
    if (staffSel) staffSel.addEventListener('change', (e) => { ui.apptStaff = e.target.value; renderAppointments(el); });
    const searchInput = el.querySelector('#appt-search');
    if (searchInput) {
      searchInput.addEventListener('input', (e) => {
        ui.apptSearch = e.target.value;
        renderAppointments(el);
        const nf = el.querySelector('#appt-search');
        if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
      });
    }
    el.querySelector('#btn-export-appt').addEventListener('click', () =>
      exportExcelWorkbook(`lich-hen-${ui.apptDate || todayISO()}`, [buildAppointmentsSheet(filtered)])
    );
    el.querySelector('#btn-add-appt').addEventListener('click', () => openAppointmentModal());
    el.querySelectorAll('[data-st]').forEach((b) =>
      b.addEventListener('click', () => {
        const [id, st] = b.dataset.st.split(':');
        updateAppointmentStatus(id, st);
      })
    );
    el.querySelectorAll('[data-pay]').forEach((b) =>
      b.addEventListener('click', () => sendAppointmentToPOS(b.dataset.pay))
    );
    el.querySelectorAll('[data-edit]').forEach((b) =>
      b.addEventListener('click', () => openAppointmentModal(b.dataset.edit))
    );
    el.querySelectorAll('[data-del]').forEach((b) =>
      b.addEventListener('click', () => {
        const id = b.dataset.del;
        if (confirm('Bạn có chắc muốn xóa lịch hẹn này?')) {
          state.appointments = state.appointments.filter((a) => a.id !== id);
          saveState();
          showToast('Đã xóa lịch hẹn');
          renderAppointments(el);
        }
      })
    );
  }

  function openAppointmentModal(apptId = null) {
    const existing = apptId ? state.appointments.find((a) => a.id === apptId) : null;
    const selectedSv = new Set(existing?.serviceIds || []);

    openModal({
      title: existing ? 'Chỉnh sửa lịch hẹn' : 'Đặt lịch hẹn mới',
      wide: true,
      bodyHTML: `
        <form id="appt-form" class="form-grid">
          <div class="form-group">
            <label class="form-label">Chọn khách hàng có sẵn</label>
            <select class="select" id="f-appt-customer">
              <option value="">— Khách mới / Vãng lai —</option>
              ${state.customers.map((c) => `<option value="${c.id}" ${existing?.customerId === c.id ? 'selected' : ''}>${esc(c.name)} (${esc(c.phone)})</option>`).join('')}
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Nhân viên phụ trách *</label>
            <select class="select" id="f-appt-staff" required>
              ${state.staff.map((s) => `<option value="${s.id}" ${existing?.staffId === s.id ? 'selected' : ''}>${esc(s.name)} — ${esc(s.role)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Tên khách hàng *</label>
            <input class="input" id="f-appt-name" required value="${esc(existing?.customerName || '')}" placeholder="Nhập họ tên khách" />
          </div>
          <div class="form-group">
            <label class="form-label">Số điện thoại *</label>
            <input class="input" id="f-appt-phone" required value="${esc(existing?.phone || '')}" placeholder="Ví dụ: 0901 234 567" />
          </div>
          <div class="form-group">
            <label class="form-label">Ngày hẹn *</label>
            <input type="date" class="input" id="f-appt-date" required value="${esc(existing?.date || ui.apptDate || todayISO())}" />
          </div>
          <div class="form-group">
            <label class="form-label">Giờ hẹn *</label>
            <input type="time" class="input" id="f-appt-time" required value="${esc(existing?.time || '10:00')}" />
          </div>
          <div class="form-group full">
            <label class="form-label">Chọn dịch vụ * <span id="f-appt-summary" class="text-muted" style="font-weight:400"></span></label>
            <div class="service-checklist">
              ${state.services
                .filter((s) => s.active || selectedSv.has(s.id))
                .map(
                  (s) => `
                <label class="check-item">
                  <input type="checkbox" value="${s.id}" ${selectedSv.has(s.id) ? 'checked' : ''} />
                  <div>
                    <div class="fw-600">${esc(s.name)}</div>
                    <div class="text-small text-muted">${formatVND(s.price)} · ${s.duration} phút</div>
                  </div>
                </label>`
                )
                .join('')}
            </div>
          </div>
          ${
            existing
              ? `<div class="form-group">
                <label class="form-label">Trạng thái</label>
                <select class="select" id="f-appt-status">
                  ${Object.entries(window.STATUS_LABELS)
                    .map(([k, v]) => `<option value="${k}" ${existing.status === k ? 'selected' : ''}>${v}</option>`)
                    .join('')}
                </select>
              </div>`
              : ''
          }
          <div class="form-group ${existing ? '' : 'full'}">
            <label class="form-label">Ghi chú</label>
            <input class="input" id="f-appt-notes" value="${esc(existing?.notes || '')}" placeholder="Yêu cầu đặc biệt về kiểu tóc, thuốc nhuộm..." />
          </div>
        </form>
      `,
      footerHTML: `
        <button class="btn btn-secondary" id="m-cancel">Hủy</button>
        <button class="btn btn-primary" id="m-save">${existing ? 'Lưu thay đổi' : 'Xác nhận đặt lịch'}</button>
      `,
      onOpen: (body, footer) => {
        const custSel = body.querySelector('#f-appt-customer');
        const nameEl = body.querySelector('#f-appt-name');
        const phoneEl = body.querySelector('#f-appt-phone');
        const summaryEl = body.querySelector('#f-appt-summary');

        const updateSummary = () => {
          const checked = [...body.querySelectorAll('.service-checklist input:checked')].map((i) => i.value);
          const total = checked.reduce((s, id) => s + (getServiceById(id)?.price || 0), 0);
          const dur = checked.reduce((s, id) => s + (getServiceById(id)?.duration || 0), 0);
          summaryEl.textContent = checked.length ? `(${checked.length} dịch vụ · ${formatVND(total)} · ~${dur} phút)` : '';
        };
        updateSummary();
        body.querySelectorAll('.service-checklist input').forEach((cb) => cb.addEventListener('change', updateSummary));

        custSel.addEventListener('change', () => {
          const c = getCustomerById(custSel.value);
          if (c) {
            nameEl.value = c.name;
            phoneEl.value = c.phone;
          }
        });

        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const name = nameEl.value.trim();
          const phone = phoneEl.value.trim();
          const date = body.querySelector('#f-appt-date').value;
          const time = body.querySelector('#f-appt-time').value;
          const staffId = body.querySelector('#f-appt-staff').value;
          const serviceIds = [...body.querySelectorAll('.service-checklist input:checked')].map((i) => i.value);
          const notes = body.querySelector('#f-appt-notes').value.trim();
          if (!name || !phone || !date || !time) {
            showToast('Vui lòng điền đầy đủ thông tin bắt buộc', 'error');
            return;
          }
          if (serviceIds.length === 0) {
            showToast('Vui lòng chọn ít nhất 1 dịch vụ', 'error');
            return;
          }

          let customerId = custSel.value;
          if (!customerId) {
            const match = state.customers.find((c) => c.phone.replace(/\s+/g, '') === phone.replace(/\s+/g, ''));
            if (match) customerId = match.id;
            else {
              customerId = uid('cu');
              state.customers.unshift({ id: customerId, name, phone, gender: 'Nữ', notes: '', totalSpent: 0, visits: 0, lastVisit: date });
            }
          }

          if (existing) {
            existing.customerId = customerId;
            existing.customerName = name;
            existing.phone = phone;
            existing.staffId = staffId;
            existing.date = date;
            existing.time = time;
            existing.serviceIds = serviceIds;
            existing.notes = notes;
            existing.status = body.querySelector('#f-appt-status').value;
            showToast('Đã cập nhật lịch hẹn');
          } else {
            state.appointments.push({
              id: uid('ap'),
              customerId,
              customerName: name,
              phone,
              staffId,
              serviceIds,
              date,
              time,
              status: 'confirmed',
              notes,
            });
            showToast('Đặt lịch hẹn thành công!');
          }
          saveState();
          closeModal();
          renderCurrentView();
        });
      },
    });
  }

    const getInvoiceStaffSplits = (inv) => {
      if (Array.isArray(inv.staffSplits) && inv.staffSplits.length > 0) {
        return inv.staffSplits;
      }
      if (!inv.staffId) return [];
      const st = getStaffById(inv.staffId);
      const rate = typeof inv.commissionRate === 'number' ? inv.commissionRate : (Number(st?.commission) || 0);
      const comm = typeof inv.commissionAmount === 'number' ? inv.commissionAmount : Math.round(((inv.total || 0) * rate) / 100);
      return [
        {
          staffId: inv.staffId,
          staffName: st?.name || '—',
          sharePct: 100,
          baseAmount: inv.commissionBaseAmount ?? inv.total ?? 0,
          commissionRate: rate,
          commissionAmount: comm,
        },
      ];
    };

    const isStaffInInvoice = (inv, staffId) =>
      getInvoiceStaffSplits(inv).some((sp) => sp.staffId === staffId);

    const getStaffCommissionFromInvoice = (inv, staffObj) => {
      const sid = typeof staffObj === 'string' ? staffObj : staffObj?.id;
      if (!sid) return 0;
      const found = getInvoiceStaffSplits(inv).find((sp) => sp.staffId === sid);
      return found ? (Number(found.commissionAmount) || 0) : 0;
    };

    const getStaffRevenueFromInvoice = (inv, staffId) => {
      return isStaffInInvoice(inv, staffId) ? (Number(inv.total) || 0) : 0;
    };

    const formatInvoiceStaffNames = (inv) => {
      const splits = getInvoiceStaffSplits(inv);
      if (splits.length === 0) return '—';
      return splits
        .map((sp) => getStaffById(sp.staffId)?.name || sp.staffName || '—')
        .join(', ');
    };

    const getInvoiceCommission = (inv, staffObj) => {
      if (staffObj) return getStaffCommissionFromInvoice(inv, staffObj);
      const splits = getInvoiceStaffSplits(inv);
      if (splits.length > 0) {
        return splits.reduce((s, sp) => s + (Number(sp.commissionAmount) || 0), 0);
      }
      if (typeof inv.commissionAmount === 'number') return inv.commissionAmount;
      return 0;
    };

    function distributeEqualShares(arr) {
      const n = arr.length;
      if (n === 0) return;
      const base = Math.floor(100 / n);
      let rem = 100 - base * n;
      arr.forEach((item) => {
        item.sharePct = base + (rem > 0 ? 1 : 0);
        if (rem > 0) rem -= 1;
      });
    }

    // ===== 3. THU NGÂN (POS) =====
  function renderPOS(el) {
    const activeDraft = ensurePosDrafts();
    syncDraftToUI(activeDraft);

    // Tính số lượng sản phẩm đang được giữ ở các tab hóa đơn chờ khác (chống bán vượt kho)
    const getReservedInOtherDrafts = (prodId) =>
      state.posDrafts
        .filter((d) => d.id !== activeDraft.id)
        .reduce((sum, d) => {
          const item = (d.cart || []).find((c) => c.type === 'product' && c.id === prodId);
          return sum + (item ? item.qty : 0);
        }, 0);

    const categories =
      ui.posTab === 'services'
        ? ['Tất cả', ...window.SERVICE_CATEGORIES]
        : ['Tất cả', ...getProductCategories()];

    const list =
      ui.posTab === 'services'
        ? state.services.filter((s) => s.active)
        : state.products;

    const filtered = list.filter((item) => {
      if (ui.posCategory !== 'Tất cả' && item.category !== ui.posCategory) return false;
      if (ui.posSearch && !item.name.toLowerCase().includes(ui.posSearch.toLowerCase())) return false;
      return true;
    });

    const selectedCust = getCustomerById(ui.posCustomerId);
    // Chuẩn hóa danh sách nhân viên thực hiện (hỗ trợ 1, 2, 3+ nhân viên cùng làm)
    if (!Array.isArray(ui.posStaffSplits)) ui.posStaffSplits = [];
    ui.posStaffSplits = ui.posStaffSplits.filter((sp) => sp && getStaffById(sp.staffId));
    if (ui.posStaffSplits.length === 0 && state.staff.length > 0) {
      const defaultId = getStaffById(ui.posStaffId) ? ui.posStaffId : state.staff[0].id;
      ui.posStaffSplits = [{ staffId: defaultId, sharePct: 100 }];
    }
    if (ui.posStaffSplits.length === 1) {
      ui.posStaffSplits[0].sharePct = 100;
    }
    ui.posStaffId = ui.posStaffSplits[0]?.staffId || '';
    activeDraft.staffId = ui.posStaffId;
    activeDraft.staffSplits = ui.posStaffSplits;
    const selectedStaff = getStaffById(ui.posStaffId);

    // Kiểm tra hợp lệ danh sách nhân viên thực hiện
    const uniqueStaffIds = new Set(ui.posStaffSplits.map((sp) => sp.staffId));
    let staffSplitError = '';
    if (ui.posStaffSplits.length === 0) {
      staffSplitError = 'Vui lòng thêm nhân viên trước khi thanh toán.';
    } else if (uniqueStaffIds.size !== ui.posStaffSplits.length) {
      staffSplitError = 'Không được chọn trùng cùng 1 nhân viên trên cùng hóa đơn.';
    }
    const today = todayISO();
    const cardDiscountPct = Number(selectedCust?.cardDiscount) || 0;
    const cardBalance = Number(selectedCust?.cardBalance) || 0;
    const custServiceCards = Array.isArray(selectedCust?.serviceCards) ? selectedCust.serviceCards : [];
    const activeServiceCards = custServiceCards.filter((sc) => sc.remainingSessions > 0 && (!sc.expiryDate || sc.expiryDate >= today));
    const hasCardInfo = selectedCust && (cardDiscountPct > 0 || cardBalance > 0 || custServiceCards.length > 0);
    const usingCardDiscount = Boolean(selectedCust && ui.posApplyCardDiscount && cardDiscountPct > 0);

    // Tính giảm trừ khi dùng thẻ buổi (gói cắt/gội)
    let sessionDiscountAmount = 0;
    const usedSessionEntries = [];
    const usedCardCount = {};
    ui.posCart.forEach((item, idx) => {
      const scId = ui.posUsedCardMap[idx];
      if (!scId || item.type !== 'service') return;
      const sc = custServiceCards.find((x) => x.id === scId);
      if (!sc) return;
      const already = usedCardCount[scId] || 0;
      const isExpired = sc.expiryDate && sc.expiryDate < today;
      const matches = (sc.serviceIds || []).includes(item.id);
      if (!isExpired && matches && sc.remainingSessions - already >= 1) {
        usedCardCount[scId] = already + 1;
        sessionDiscountAmount += item.price;
        const actualPerSession = typeof sc.pricePerSession === 'number'
          ? sc.pricePerSession
          : (sc.price > 0 && sc.totalSessions > 0 ? Math.round(sc.price / sc.totalSessions) : item.price);
        usedSessionEntries.push({
          cartIdx: idx,
          cardId: sc.id,
          cardName: sc.name,
          serviceName: item.name,
          value: item.price,
          actualPerSession,
        });
      }
    });

    const subtotal = ui.posCart.reduce((s, i) => s + i.price * i.qty, 0);
    const afterSessions = Math.max(0, subtotal - sessionDiscountAmount);
    const cardDiscountAmount = usingCardDiscount ? Math.round((afterSessions * cardDiscountPct) / 100) : 0;
    const afterCard = Math.max(0, afterSessions - cardDiscountAmount);
    const manualDiscountAmount =
      ui.posDiscountType === 'percent'
        ? Math.min(afterCard, Math.round((afterCard * Math.min(100, Math.max(0, Number(ui.posDiscountValue) || 0))) / 100))
        : Math.min(afterCard, Math.max(0, Number(ui.posDiscountValue) || 0));
    const discountAmount = Math.min(subtotal, sessionDiscountAmount + cardDiscountAmount + manualDiscountAmount);
    const total = Math.max(0, subtotal - discountAmount);

    // Tự động tính hoa hồng theo % hoa hồng đã cài sẵn của từng nhân viên trên hóa đơn
    const sessionActualBase = usedSessionEntries.reduce((s, u) => s + (u.actualPerSession || 0), 0);
    const commBaseAmount = usedSessionEntries.length > 0 ? afterSessions + sessionActualBase : subtotal;
    const autoCommMode = usedSessionEntries.length > 0 ? 'card_actual' : 'subtotal';
    const computedStaffSplits = ui.posStaffSplits.map((sp) => {
      const st = getStaffById(sp.staffId);
      const rate = Number(st?.commission) || 0;
      const comm = Math.round((commBaseAmount * rate) / 100);
      return {
        staffId: sp.staffId,
        staffName: st?.name || '—',
        sharePct: 100,
        baseAmount: commBaseAmount,
        commissionRate: rate,
        commissionAmount: comm,
      };
    });
    const commRate = Number(selectedStaff?.commission) || 0;
    const estimatedComm = computedStaffSplits.reduce((s, sp) => s + sp.commissionAmount, 0);
    const isCardPay = ui.posPayment === 'card_balance';

    // Kiểm soát chặt chẽ mọi tình huống thanh toán thẻ không hợp lệ
    let cardPayError = '';
    if (isCardPay) {
      if (!selectedCust) {
        cardPayError = 'Bạn chưa chọn khách hàng. Không thể chọn "Trừ thẻ TV" cho khách vãng lai.';
      } else if (cardBalance <= 0) {
        cardPayError = `Khách hàng "${selectedCust.name}" hiện không có thẻ trả trước (số dư 0 đ). Vui lòng chọn hình thức thanh toán khác hoặc nạp số dư thẻ.`;
      } else if (total > 0 && cardBalance < total) {
        cardPayError = `Số dư thẻ không đủ (thiếu ${formatVND(total - cardBalance)}). Vui lòng nạp thêm thẻ hoặc đổi phương thức thanh toán.`;
      }
    }

    const buildCustDropdownHTML = (query) => {
      const q = String(query || '').trim().toLowerCase();
      const qPhone = q.replace(/\s+/g, '');
      const matches = state.customers
        .filter((c) => !q || c.name.toLowerCase().includes(q) || (c.phone || '').replace(/\s+/g, '').includes(qPhone))
        .slice(0, 10);
      return `
        <button type="button" class="picker-option" data-pick-cust="">
          <div><strong>Khách vãng lai</strong><div class="text-small text-muted">Không tích điểm / không dùng thẻ</div></div>
        </button>
        ${
          matches.length === 0
            ? `<div class="text-small text-muted" style="padding:10px 12px">Không tìm thấy khách hàng khớp "${esc(query)}".</div>`
            : matches
                .map((c) => {
                  const tier = getTier(c.totalSpent);
                  const scCnt = (c.serviceCards || []).filter((x) => x.remainingSessions > 0 && (!x.expiryDate || x.expiryDate >= today)).length;
                  const tags = [];
                  if (c.cardBalance > 0) tags.push(`Ví ${formatShortVND(c.cardBalance)}`);
                  if (c.cardDiscount > 0) tags.push(`−${c.cardDiscount}%`);
                  if (scCnt > 0) tags.push(`${scCnt} thẻ buổi`);
                  return `<button type="button" class="picker-option" data-pick-cust="${c.id}">
                    <div>
                      <strong>${esc(c.name)}</strong>
                      <div class="text-small text-muted">${esc(c.phone)}</div>
                    </div>
                    <div style="text-align:right">
                      <span class="badge no-dot ${tier.cls}" style="font-size:11px">${tier.label}</span>
                      ${tags.length ? `<div class="text-small text-muted" style="margin-top:2px">${tags.join(' · ')}</div>` : ''}
                    </div>
                  </button>`;
                })
                .join('')
        }
        <button type="button" class="picker-option" data-quick-add-cust="${esc(String(query || '').trim())}" style="border-top:1px dashed var(--border);background:#f3fbf7;color:var(--primary)">
          <div><strong>+ Thêm khách hàng mới${String(query || '').trim() ? ` "${esc(String(query || '').trim())}"` : ''}</strong><div class="text-small text-muted">Lưu nhanh vào danh sách khách &amp; chọn ngay vào hóa đơn</div></div>
        </button>
      `;
    };

    const tabsBarHTML = `
      <div class="pos-tabs-bar">
        ${state.posDrafts
          .map((d) => {
            const c = d.customerId ? getCustomerById(d.customerId) : null;
            const shortName = c ? c.name.split(/\s+/).slice(-2).join(' ') : 'Vãng lai';
            const itemCnt = (d.cart || []).reduce((s, x) => s + x.qty, 0);
            const isAct = d.id === activeDraft.id;
            return `<div class="pos-tab ${isAct ? 'active' : ''}" data-switch-draft="${d.id}" title="${esc(d.label)} · ${esc(c ? c.name : 'Khách vãng lai')}">
              <span class="pos-tab-label">${esc(d.label)} · ${esc(shortName)}</span>
              ${itemCnt > 0 ? `<span class="pos-tab-count">${itemCnt}</span>` : ''}
              ${state.posDrafts.length > 1 ? `<button type="button" class="pos-tab-close" data-close-draft="${d.id}" title="Đóng hóa đơn chờ">✕</button>` : ''}
            </div>`;
          })
          .join('')}
        <button type="button" class="btn btn-secondary btn-xs" id="btn-new-draft" style="height:31px">+ Hóa đơn mới</button>
      </div>
    `;

    el.innerHTML = `
      ${tabsBarHTML}
      <div class="pos-layout">
        <div>
          <div class="toolbar">
            <div class="segmented">
              <button class="${ui.posTab === 'services' ? 'active' : ''}" data-pos-tab="services">Dịch vụ</button>
              <button class="${ui.posTab === 'products' ? 'active' : ''}" data-pos-tab="products">Sản phẩm bán lẻ</button>
            </div>
            <div class="search-box">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
              <input class="input" id="pos-search" placeholder="Tìm nhanh dịch vụ / sản phẩm..." value="${esc(ui.posSearch)}" />
            </div>
          </div>

          <div class="chip-row" style="margin-bottom:14px">
            ${categories
              .map((cat) => `<button class="chip ${ui.posCategory === cat ? 'active' : ''}" data-pos-cat="${esc(cat)}">${esc(cat)}</button>`)
              .join('')}
          </div>

          <div class="pos-items-grid">
            ${filtered
              .map((item) => {
                const isProd = ui.posTab === 'products';
                const price = isProd ? item.retailPrice : item.price;
                const out = isProd && item.stock <= 0;
                return `<button class="pos-item-card" data-add-item="${ui.posTab}:${item.id}" ${out ? 'disabled' : ''}>
                  <span class="pos-item-cat">${esc(item.category)}</span>
                  <span class="pos-item-name">${esc(item.name)}</span>
                  <div class="pos-item-meta">
                    <span class="pos-item-price">${formatVND(price)}</span>
                    <span class="text-small text-muted">${isProd ? (out ? 'Hết hàng' : `Còn ${item.stock}`) : `${item.duration}p`}</span>
                  </div>
                </button>`;
              })
              .join('')}
          </div>
        </div>

        <div class="card pos-cart">
          <div class="card-header">
            <div>
              <div class="card-title">Hóa đơn thanh toán</div>
              <div class="card-sub">${ui.posLinkedApptId ? 'Liên kết từ lịch hẹn' : 'Khách tại quầy'}</div>
            </div>
            ${ui.posCart.length ? `<button class="btn btn-danger-soft btn-xs" id="pos-clear">Làm mới</button>` : ''}
          </div>
          <div class="card-body">
            <div class="form-grid" style="grid-template-columns:1fr; gap:10px">
              <div class="form-group">
                <div style="display:flex;justify-content:space-between;align-items:center;gap:6px">
                  <label class="form-label">Khách hàng <span class="text-muted" style="font-weight:400">(tìm tên hoặc SĐT)</span></label>
                  <button type="button" class="btn btn-secondary btn-xs" id="pos-quick-add-cust" style="height:24px;font-size:11.5px;color:var(--primary)">+ Khách mới</button>
                </div>
                <div class="customer-picker" id="pos-cust-picker">
                  <div style="display:flex;gap:6px">
                    <input class="input" id="pos-cust-input" style="flex:1" autocomplete="off" placeholder="Tìm tên hoặc SĐT khách hàng..." value="${esc(selectedCust ? `${selectedCust.name} — ${selectedCust.phone}` : '')}" />
                    ${selectedCust ? `<button class="btn btn-secondary btn-sm" id="pos-cust-clear" type="button" title="Đổi về khách vãng lai" style="height:38px">✕</button>` : ''}
                  </div>
                  <div class="picker-dropdown hidden" id="pos-cust-dropdown">${buildCustDropdownHTML('')}</div>
                </div>
              </div>
              <div class="form-group">
                <div style="display:flex;justify-content:space-between;align-items:center;gap:6px">
                  <label class="form-label">Nhân viên thực hiện</label>
                  ${
                    state.staff.length > ui.posStaffSplits.length && ui.posStaffSplits.length < 4
                      ? `<button type="button" class="btn btn-secondary btn-xs" id="pos-add-staff" style="height:24px;font-size:11.5px">+ Thêm thợ</button>`
                      : ''
                  }
                </div>
                ${
                  state.staff.length === 0
                    ? `<select class="select" id="pos-staff"><option value="">— Chưa có nhân viên —</option></select>`
                    : `<div style="display:flex;flex-direction:column;gap:6px">
                        ${ui.posStaffSplits
                          .map(
                            (sp, idx) => `
                          <div style="display:flex;gap:6px;align-items:center">
                            <select class="select" data-split-staff="${idx}" ${idx === 0 ? 'id="pos-staff"' : ''} style="flex:1;min-width:0">
                              ${state.staff.map((s) => `<option value="${s.id}" ${sp.staffId === s.id ? 'selected' : ''}>${esc(s.name)} (${s.commission}%)</option>`).join('')}
                            </select>
                            ${
                              ui.posStaffSplits.length > 1
                                ? `<button type="button" class="btn btn-danger-soft btn-xs" data-split-rm="${idx}" style="height:34px;padding:0 9px" title="Bỏ nhân viên này">✕</button>`
                                : ''
                            }
                          </div>`
                          )
                          .join('')}
                      </div>`
                }
                ${
                  staffSplitError
                    ? `<div class="alert-inline error" style="margin-top:6px">${esc(staffSplitError)}</div>`
                    : ''
                }
              </div>
            </div>

            ${
              selectedCust
                ? `<div class="member-card-banner" style="${hasCardInfo ? '' : 'background:var(--bg);border-color:var(--border)'}">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap">
                    <strong style="color:${hasCardInfo ? '#8a5314' : 'var(--text-muted)'}">${hasCardInfo ? `Thẻ thành viên · ${esc(getTier(selectedCust.totalSpent).label)}` : 'Khách chưa có thẻ trả trước / thẻ buổi'}</strong>
                    <div style="display:flex;gap:5px;flex-wrap:wrap">
                      <button type="button" class="btn btn-secondary btn-xs" id="pos-topup-card">+ Nạp ví</button>
                      <button type="button" class="btn btn-secondary btn-xs" id="pos-issue-card">+ Cấp thẻ buổi</button>
                    </div>
                  </div>
                  ${
                    (selectedCust.customerTags || []).length > 0
                      ? `<div style="display:flex;gap:5px;flex-wrap:wrap;align-items:center">
                          <span class="text-small text-muted">Lưu ý khách:</span>
                          ${selectedCust.customerTags.map((t) => `<span class="tag-pill ${getCustomerTagTone(t)}">${esc(t)}</span>`).join('')}
                        </div>`
                      : ''
                  }
                  ${cardBalance > 0 ? `<div>Số dư ví thẻ trả trước: <strong>${formatVND(cardBalance)}</strong></div>` : ''}
                  ${
                    cardDiscountPct > 0
                      ? `<label style="display:flex;align-items:center;gap:7px;cursor:pointer;color:var(--text)">
                          <input type="checkbox" id="pos-apply-card-disc" ${ui.posApplyCardDiscount ? 'checked' : ''} style="accent-color:var(--primary)" />
                          <span>Áp dụng giảm giá thẻ <strong>−${cardDiscountPct}%</strong> (${formatVND(cardDiscountAmount)})</span>
                        </label>`
                      : ''
                  }
                  ${
                    activeServiceCards.length > 0
                      ? `<div style="border-top:1px dashed #e2c89d;padding-top:6px;margin-top:2px">
                          <div class="text-small" style="font-weight:600;color:#8a5314;margin-bottom:3px">Thẻ buổi đang hoạt động:</div>
                          ${activeServiceCards.map((sc) => `<div class="text-small">• <strong>${esc(sc.name)}</strong>: còn <strong>${sc.remainingSessions}/${sc.totalSessions}</strong> buổi${sc.expiryDate ? ` (HSD: ${formatDateVN(sc.expiryDate)})` : ''}</div>`).join('')}
                        </div>`
                      : ''
                  }
                </div>`
                : ''
            }

            <div class="cart-list">
              ${
                ui.posCart.length === 0
                  ? `<div class="empty-state" style="padding:20px 10px"><strong>Chưa có mục nào</strong>Chọn dịch vụ hoặc sản phẩm bên trái để thêm vào hóa đơn.</div>`
                  : ui.posCart
                      .map((item, idx) => {
                        const matchingCard = item.type === 'service'
                          ? activeServiceCards.find((sc) => (sc.serviceIds || []).includes(item.id))
                          : null;
                        const isUsingSession = Boolean(ui.posUsedCardMap[idx] && usedSessionEntries.some((u) => u.cartIdx === idx));
                        return `
                      <div class="cart-row" style="grid-template-columns:minmax(0,1fr) auto auto">
                        <div>
                          <div class="fw-600 text-small">${esc(item.name)}</div>
                          <div class="text-small text-muted">${isUsingSession ? `<s style="opacity:.6">${formatVND(item.price)}</s> <strong style="color:var(--success)">Trừ 1 buổi thẻ</strong>` : formatVND(item.price)}</div>
                          ${
                            matchingCard
                              ? `<button type="button" class="btn ${isUsingSession ? 'btn-success' : 'btn-secondary'} btn-xs" style="margin-top:4px;height:22px;font-size:11px" data-toggle-session="${idx}:${matchingCard.id}">
                                  ${isUsingSession ? '✓ Đang trừ thẻ buổi (bỏ chọn)' : `Dùng thẻ buổi (${matchingCard.remainingSessions} còn)`}
                                </button>`
                              : ''
                          }
                        </div>
                        <div class="qty-control">
                          <button data-qty="${idx}:-1">−</button>
                          <span>${item.qty}</span>
                          <button data-qty="${idx}:1">+</button>
                        </div>
                        <div class="text-right">
                          <div class="fw-600 text-small">${formatVND(item.price * item.qty - (isUsingSession ? item.price : 0))}</div>
                          <button style="border:0;background:none;color:var(--danger);font-size:11.5px;cursor:pointer;padding:0" data-rm="${idx}">Xóa</button>
                        </div>
                      </div>`;
                      })
                      .join('')
              }
            </div>

            <div class="form-grid" style="grid-template-columns:110px 1fr; gap:8px; margin-bottom:10px">
              <select class="select" id="pos-disc-type">
                <option value="percent" ${ui.posDiscountType === 'percent' ? 'selected' : ''}>Giảm %</option>
                <option value="amount" ${ui.posDiscountType === 'amount' ? 'selected' : ''}>Giảm đ</option>
              </select>
              ${
                ui.posDiscountType === 'amount'
                  ? `<input type="text" inputmode="numeric" class="input money-input" id="pos-disc-val" value="${formatMoneyInput(ui.posDiscountValue)}" placeholder="0" />`
                  : `<input type="number" min="0" max="100" class="input" id="pos-disc-val" value="${ui.posDiscountValue}" placeholder="0" />`
              }
            </div>

            <div class="summary-lines">
              <div class="summary-line"><span>Tạm tính</span><span>${formatVND(subtotal)}</span></div>
              ${sessionDiscountAmount > 0 ? `<div class="summary-line"><span>Trừ thẻ buổi (${usedSessionEntries.length} lượt)</span><span style="color:var(--success)">− ${formatVND(sessionDiscountAmount)}</span></div>` : ''}
              ${cardDiscountAmount > 0 ? `<div class="summary-line"><span>Giảm thẻ (${cardDiscountPct}%)</span><span>− ${formatVND(cardDiscountAmount)}</span></div>` : ''}
              ${manualDiscountAmount > 0 ? `<div class="summary-line"><span>Giảm thêm</span><span>− ${formatVND(manualDiscountAmount)}</span></div>` : ''}
              <div class="summary-line total"><span>${isCardPay ? 'Số tiền trừ thẻ' : 'Khách cần trả'}</span><span>${formatVND(total)}</span></div>
            </div>

            <div class="pay-methods">
              ${Object.entries(window.PAYMENT_LABELS)
                .map(([k, v]) => `<button type="button" class="pay-method ${ui.posPayment === k ? 'active' : ''}" data-pay-method="${k}">${v}</button>`)
                .join('')}
            </div>

            ${cardPayError ? `<div class="alert-inline error">${esc(cardPayError)}</div>` : ''}

            <input class="input" id="pos-notes" style="width:100%; margin-top:10px" placeholder="Ghi chú hóa đơn (nếu có)..." value="${esc(ui.posNotes)}" />

            <button class="btn btn-primary btn-full" id="pos-checkout" style="margin-top:12px; height:44px; font-size:15px" ${ui.posCart.length === 0 || cardPayError || staffSplitError ? 'disabled' : ''}>
              ${isCardPay ? 'Xác nhận trừ thẻ &amp; In hóa đơn' : 'Thanh toán &amp; In hóa đơn'}
            </button>
          </div>
        </div>
      </div>
    `;

    el.querySelectorAll('[data-switch-draft]').forEach((tabEl) =>
      tabEl.addEventListener('click', (e) => {
        if (e.target.closest('[data-close-draft]')) return;
        const target = state.posDrafts.find((d) => d.id === tabEl.dataset.switchDraft);
        if (!target || target.id === activeDraft.id) return;
        ui.activeDraftId = target.id;
        ui.posCustQuery = '';
        ui.posCustOpen = false;
        syncDraftToUI(target);
        renderPOS(el);
      })
    );
    el.querySelectorAll('[data-close-draft]').forEach((btn) =>
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (state.posDrafts.length <= 1) return;
        const target = state.posDrafts.find((d) => d.id === btn.dataset.closeDraft);
        if (!target) return;
        if (target.cart.length > 0 && !confirm(`Đóng "${target.label}" đang có ${target.cart.length} mục chưa thanh toán?`)) return;
        state.posDrafts = state.posDrafts.filter((d) => d.id !== target.id);
        if (ui.activeDraftId === target.id) {
          ui.activeDraftId = state.posDrafts[0].id;
          syncDraftToUI(state.posDrafts[0]);
        }
        saveState();
        renderPOS(el);
      })
    );
    el.querySelector('#btn-new-draft').addEventListener('click', () => {
      if (state.posDrafts.length >= 10) {
        showToast('Chỉ nên mở tối đa 10 hóa đơn chờ cùng lúc', 'error');
        return;
      }
      const next = createEmptyDraft(state.posDraftSeq++);
      state.posDrafts.push(next);
      ui.activeDraftId = next.id;
      ui.posCustQuery = '';
      ui.posCustOpen = false;
      syncDraftToUI(next);
      saveState();
      renderPOS(el);
      showToast(`Đã tạo ${next.label} — sẵn sàng tính tiền cho khách tiếp theo`);
    });

    el.querySelectorAll('[data-pos-tab]').forEach((b) =>
      b.addEventListener('click', () => {
        ui.posTab = b.dataset.posTab;
        ui.posCategory = 'Tất cả';
        renderPOS(el);
      })
    );
    el.querySelectorAll('[data-pos-cat]').forEach((b) =>
      b.addEventListener('click', () => {
        ui.posCategory = b.dataset.posCat;
        renderPOS(el);
      })
    );
    const searchEl = el.querySelector('#pos-search');
    searchEl.addEventListener('input', (e) => {
      ui.posSearch = e.target.value;
      renderPOS(el);
      const nf = el.querySelector('#pos-search');
      if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
    });
    el.querySelectorAll('[data-add-item]').forEach((b) =>
      b.addEventListener('click', () => {
        const [tab, id] = b.dataset.addItem.split(':');
        const isProd = tab === 'products';
        const item = isProd ? getProductById(id) : getServiceById(id);
        if (!item) return;
        const type = isProd ? 'product' : 'service';
        const availStock = isProd ? Math.max(0, item.stock - getReservedInOtherDrafts(id)) : Infinity;
        const found = ui.posCart.find((c) => c.type === type && c.id === id);
        if (found) {
          if (isProd && found.qty >= availStock) {
            showToast(`Sản phẩm chỉ còn ${availStock} ${item.unit} khả dụng (đã trừ phần giữ ở hóa đơn chờ khác)`, 'error');
            return;
          }
          found.qty += 1;
        } else {
          if (isProd && availStock <= 0) {
            showToast(`Sản phẩm này đang được giữ hết ở hóa đơn chờ khác!`, 'error');
            return;
          }
          ui.posCart.push({
            type,
            id: item.id,
            name: item.name,
            category: item.category,
            price: isProd ? item.retailPrice : item.price,
            qty: 1,
          });
        }
        syncUIToDraft();
        renderPOS(el);
      })
    );
    const removeCartItem = (rmIdx) => {
      ui.posCart.splice(rmIdx, 1);
      const nextMap = {};
      Object.entries(ui.posUsedCardMap).forEach(([k, v]) => {
        const ki = Number(k);
        if (ki < rmIdx) nextMap[ki] = v;
        else if (ki > rmIdx) nextMap[ki - 1] = v;
      });
      ui.posUsedCardMap = nextMap;
    };

    el.querySelectorAll('[data-qty]').forEach((b) =>
      b.addEventListener('click', () => {
        const [idx, delta] = b.dataset.qty.split(':').map(Number);
        const item = ui.posCart[idx];
        if (!item) return;
        if (delta > 0 && item.type === 'product') {
          const prod = getProductById(item.id);
          const avail = prod ? Math.max(0, prod.stock - getReservedInOtherDrafts(item.id)) : 0;
          if (prod && item.qty >= avail) {
            showToast(`Kho chỉ còn ${avail} ${prod.unit} khả dụng`, 'error');
            return;
          }
        }
        item.qty += delta;
        if (item.qty <= 0) removeCartItem(idx);
        syncUIToDraft();
        renderPOS(el);
      })
    );
    el.querySelectorAll('[data-toggle-session]').forEach((b) =>
      b.addEventListener('click', () => {
        const [idxStr, scId] = b.dataset.toggleSession.split(':');
        const idx = Number(idxStr);
        if (ui.posUsedCardMap[idx]) {
          delete ui.posUsedCardMap[idx];
          if (Object.keys(ui.posUsedCardMap).length === 0 && ui.posCommissionBaseMode === 'card_actual') {
            ui.posCommissionBaseMode = 'subtotal';
          }
        } else {
          ui.posUsedCardMap[idx] = scId;
          // Mặc định dùng đơn giá bình quân gói thẻ khi thanh toán bằng thẻ buổi
          ui.posCommissionBaseMode = 'card_actual';
        }
        syncUIToDraft();
        renderPOS(el);
      })
    );
    el.querySelectorAll('[data-rm]').forEach((b) =>
      b.addEventListener('click', () => {
        removeCartItem(Number(b.dataset.rm));
        syncUIToDraft();
        renderPOS(el);
      })
    );
    const clearBtn = el.querySelector('#pos-clear');
    if (clearBtn) {
      clearBtn.addEventListener('click', () => {
        ui.posCart = [];
        ui.posUsedCardMap = {};
        ui.posLinkedApptId = null;
        ui.posDiscountValue = 0;
        ui.posNotes = '';
        syncUIToDraft();
        renderPOS(el);
      });
    }

    // Searchable customer picker events (không re-render input để gõ tiếng Việt mượt mà)
    const custPicker = el.querySelector('#pos-cust-picker');
    const custInput = el.querySelector('#pos-cust-input');
    const custDropdown = el.querySelector('#pos-cust-dropdown');

    const openQuickAddFromPOS = (rawQuery = '') => {
      const q = String(rawQuery || '').trim();
      const digits = q.replace(/\D/g, '');
      const isPhoneLike = digits.length >= 6 && digits.length >= q.replace(/\s+/g, '').length - 1;
      openCustomerModal(null, {
        prefillName: isPhoneLike ? '' : q,
        prefillPhone: isPhoneLike ? q : '',
        onCreated: (newCust) => {
          ui.posCustomerId = newCust.id;
          ui.posCustQuery = '';
          ui.posCustOpen = false;
          ui.posUsedCardMap = {};
          ui.posApplyCardDiscount = true;
          ui.posCommissionBaseMode = 'subtotal';
          syncUIToDraft();
        },
      });
    };

    const quickAddCustBtn = el.querySelector('#pos-quick-add-cust');
    if (quickAddCustBtn) {
      quickAddCustBtn.addEventListener('click', () => {
        const curVal = custInput && (!selectedCust || custInput.value !== `${selectedCust.name} — ${selectedCust.phone}`) ? custInput.value : '';
        openQuickAddFromPOS(curVal);
      });
    }

    const bindDropdownPick = () => {
      if (!custDropdown) return;
      custDropdown.querySelectorAll('[data-pick-cust]').forEach((b) =>
        b.addEventListener('mousedown', (e) => {
          e.preventDefault();
          ui.posCustomerId = b.dataset.pickCust;
          ui.posCustQuery = '';
          ui.posCustOpen = false;
          ui.posUsedCardMap = {};
          ui.posApplyCardDiscount = true;
          ui.posCommissionBaseMode = 'subtotal';
          const c = getCustomerById(ui.posCustomerId);
          if (!c && ui.posPayment === 'card_balance') ui.posPayment = 'transfer';
          syncUIToDraft();
          renderPOS(el);
        })
      );
      custDropdown.querySelectorAll('[data-quick-add-cust]').forEach((b) =>
        b.addEventListener('mousedown', (e) => {
          e.preventDefault();
          custDropdown.classList.add('hidden');
          openQuickAddFromPOS(b.dataset.quickAddCust || '');
        })
      );
    };
    bindDropdownPick();

    if (custInput && custDropdown) {
      custInput.addEventListener('focus', () => {
        if (selectedCust && custInput.value === `${selectedCust.name} — ${selectedCust.phone}`) {
          custInput.select();
        }
        custDropdown.innerHTML = buildCustDropdownHTML(selectedCust && custInput.value === `${selectedCust.name} — ${selectedCust.phone}` ? '' : custInput.value);
        custDropdown.classList.remove('hidden');
        bindDropdownPick();
      });
      custInput.addEventListener('input', () => {
        custDropdown.innerHTML = buildCustDropdownHTML(custInput.value);
        custDropdown.classList.remove('hidden');
        bindDropdownPick();
      });
      custInput.addEventListener('keydown', (e) => {
        if (e.key === 'Escape') {
          custDropdown.classList.add('hidden');
          custInput.blur();
        }
      });
      custInput.addEventListener('blur', () => {
        custDropdown.classList.add('hidden');
        custInput.value = selectedCust ? `${selectedCust.name} — ${selectedCust.phone}` : '';
      });
    }

    const custClearBtn = el.querySelector('#pos-cust-clear');
    if (custClearBtn) {
      custClearBtn.addEventListener('click', () => {
        ui.posCustomerId = '';
        ui.posCustQuery = '';
        ui.posCustOpen = false;
        ui.posUsedCardMap = {};
        if (ui.posPayment === 'card_balance') {
          showToast('Đã chuyển về khách vãng lai, đổi phương thức sang Chuyển khoản', 'warn');
          ui.posPayment = 'transfer';
        }
        syncUIToDraft();
        renderPOS(el);
      });
    }
    const topUpBtn = el.querySelector('#pos-topup-card');
    if (topUpBtn && selectedCust) {
      topUpBtn.addEventListener('click', () => openCardTopUpModal(selectedCust.id));
    }
    const issueCardBtn = el.querySelector('#pos-issue-card');
    if (issueCardBtn && selectedCust) {
      issueCardBtn.addEventListener('click', () => openServiceCardModal(selectedCust.id));
    }
    const applyCardCb = el.querySelector('#pos-apply-card-disc');
    if (applyCardCb) {
      applyCardCb.addEventListener('change', (e) => {
        ui.posApplyCardDiscount = e.target.checked;
        syncUIToDraft();
        renderPOS(el);
      });
    }
    const addStaffBtn = el.querySelector('#pos-add-staff');
    if (addStaffBtn) {
      addStaffBtn.addEventListener('click', () => {
        const usedIds = new Set(ui.posStaffSplits.map((sp) => sp.staffId));
        const nextStaff = state.staff.find((s) => !usedIds.has(s.id));
        if (!nextStaff) {
          showToast('Đã chọn hết tất cả nhân viên hiện có', 'error');
          return;
        }
        ui.posStaffSplits.push({ staffId: nextStaff.id, sharePct: 100 });
        syncUIToDraft();
        renderPOS(el);
      });
    }
    el.querySelectorAll('[data-split-staff]').forEach((sel) =>
      sel.addEventListener('change', (e) => {
        const idx = Number(sel.dataset.splitStaff);
        if (ui.posStaffSplits[idx]) {
          ui.posStaffSplits[idx].staffId = e.target.value;
          if (idx === 0) ui.posStaffId = e.target.value;
          syncUIToDraft();
          renderPOS(el);
        }
      })
    );
    el.querySelectorAll('[data-split-rm]').forEach((btn) =>
      btn.addEventListener('click', () => {
        const idx = Number(btn.dataset.splitRm);
        if (ui.posStaffSplits.length <= 1) return;
        ui.posStaffSplits.splice(idx, 1);
        ui.posStaffId = ui.posStaffSplits[0]?.staffId || '';
        syncUIToDraft();
        renderPOS(el);
      })
    );
    el.querySelector('#pos-disc-type').addEventListener('change', (e) => {
      ui.posDiscountType = e.target.value;
      ui.posDiscountValue = 0;
      syncUIToDraft();
      renderPOS(el);
    });
    el.querySelector('#pos-disc-val').addEventListener('change', (e) => {
      ui.posDiscountValue = ui.posDiscountType === 'amount'
        ? parseMoney(e.target.value)
        : Math.min(100, Math.max(0, Number(e.target.value) || 0));
      syncUIToDraft();
      renderPOS(el);
    });
    el.querySelector('#pos-notes').addEventListener('input', (e) => {
      ui.posNotes = e.target.value;
      syncUIToDraft();
    });
    el.querySelectorAll('[data-pay-method]').forEach((b) =>
      b.addEventListener('click', () => {
        const nextMethod = b.dataset.payMethod;
        ui.posPayment = nextMethod;
        if (nextMethod === 'card_balance') {
          if (!selectedCust) {
            showToast('Chưa chọn khách hàng — không thể trừ thẻ TV cho khách vãng lai!', 'error');
          } else if (cardBalance <= 0) {
            showToast(`Khách "${selectedCust.name}" không có thẻ trả trước (số dư 0 đ)!`, 'error');
          } else if (total > 0 && cardBalance < total) {
            showToast(`Số dư thẻ không đủ (thiếu ${formatVND(total - cardBalance)})!`, 'error');
          }
        }
        syncUIToDraft();
        renderPOS(el);
      })
    );
    el.querySelector('#pos-checkout').addEventListener('click', () => {
      if (ui.posCart.length === 0) {
        showToast('Giỏ hàng đang trống!', 'error');
        return;
      }
      const pickedStaffId = el.querySelector('#pos-staff')?.value || ui.posStaffId;
      const pickedStaff = getStaffById(pickedStaffId);
      if (!pickedStaff) {
        showToast('Vui lòng thêm và chọn nhân viên thực hiện!', 'error');
        return;
      }
      ui.posStaffId = pickedStaff.id;
      if (staffSplitError) {
        showToast(staffSplitError, 'error');
        return;
      }
      if (cardPayError) {
        showToast(cardPayError, 'error');
        return;
      }
      const cust = getCustomerById(ui.posCustomerId);
      if (ui.posPayment === 'card_balance' && cust) {
        const bal = Number(cust.cardBalance) || 0;
        if (bal < total) {
          showToast(`Số dư thẻ không đủ (thiếu ${formatVND(total - bal)})`, 'error');
          return;
        }
        cust.cardBalance = bal - total;
      }

      // Trừ số buổi thẻ liệu trình (nếu có dùng)
      if (cust && usedSessionEntries.length > 0) {
        usedSessionEntries.forEach((u) => {
          const sc = (cust.serviceCards || []).find((x) => x.id === u.cardId);
          if (sc) sc.remainingSessions = Math.max(0, sc.remainingSessions - 1);
        });
      }

      const invoice = {
        id: `HD-${state.nextInvoiceSeq++}`,
        date: todayISO(),
        time: nowTime(),
        customerId: cust?.id || '',
        customerName: cust?.name || 'Khách vãng lai',
        staffId: ui.posStaffId,
        staffSplits: computedStaffSplits,
        paymentMethod: ui.posPayment,
        discountType: ui.posDiscountType,
        discountValue: Number(ui.posDiscountValue) || 0,
        sessionDiscountAmount,
        usedServiceCards: usedSessionEntries,
        cardDiscountPct: usingCardDiscount ? cardDiscountPct : 0,
        cardDiscountAmount,
        manualDiscountAmount,
        subtotal,
        discountAmount,
        total,
        commissionBaseMode: autoCommMode,
        commissionBaseAmount: commBaseAmount,
        commissionRate: commRate,
        commissionAmount: estimatedComm,
        cardBalanceAfter: ui.posPayment === 'card_balance' && cust ? cust.cardBalance : undefined,
        notes: ui.posNotes.trim(),
        items: ui.posCart.map((i) => ({ ...i })),
      };
      state.invoices.unshift(invoice);

      // Trừ tồn kho sản phẩm
      invoice.items.forEach((item) => {
        if (item.type === 'product') {
          const p = getProductById(item.id);
          if (p) p.stock = Math.max(0, p.stock - item.qty);
        }
      });

      // Cập nhật chi tiêu khách hàng
      if (cust) {
        cust.totalSpent = (cust.totalSpent || 0) + invoice.total;
        cust.visits = (cust.visits || 0) + 1;
        cust.lastVisit = invoice.date;
      }

      // Đánh dấu hoàn thành nếu liên kết từ lịch hẹn
      if (ui.posLinkedApptId) {
        const appt = state.appointments.find((a) => a.id === ui.posLinkedApptId);
        if (appt) appt.status = 'completed';
      }

      // Đóng tab hóa đơn vừa thanh toán và chuyển sang tab hóa đơn chờ tiếp theo
      state.posDrafts = state.posDrafts.filter((d) => d.id !== activeDraft.id);
      if (state.posDrafts.length === 0) {
        state.posDraftSeq = 2;
        state.posDrafts = [createEmptyDraft(1)];
      }
      ui.activeDraftId = state.posDrafts[0].id;
      syncDraftToUI(state.posDrafts[0]);

      saveState();
      showToast(`Đã tạo hóa đơn ${invoice.id} thành công!`);
      renderPOS(el);
      openReceiptModal(invoice);
    });
  }

  function buildReceiptHTML(inv) {
    const st = getStaffById(inv.staffId);
    const s = state.settings;
    return `
      <div class="receipt-preview">
        <div class="receipt-center">
          <img src="logo.svg" alt="ZeraSalon" style="width:42px;height:42px;border-radius:10px;margin:0 auto 6px;display:block" />
          <div class="receipt-title">${esc(s.salonName)}</div>
          <div class="text-small text-muted">${esc(s.address)}</div>
          <div class="text-small text-muted">Hotline: ${esc(s.phone)}</div>
          <div style="margin-top:8px; font-weight:700; font-size:14px">HÓA ĐƠN THANH TOÁN</div>
          <div class="text-small">Số: ${esc(inv.id)} · ${formatDateVN(inv.date)} ${esc(inv.time)}</div>
        </div>
        <div class="receipt-divider"></div>
        <div class="receipt-row"><span>Khách hàng:</span><strong>${esc(inv.customerName)}</strong></div>
        <div class="receipt-row"><span>Thực hiện:</span><span>${esc(formatInvoiceStaffNames(inv))}</span></div>
        <div class="receipt-row"><span>Thanh toán:</span><span>${window.PAYMENT_LABELS[inv.paymentMethod] || inv.paymentMethod}</span></div>
        <div class="receipt-divider"></div>
        ${inv.items
          .map(
            (i) => `
          <div style="margin:6px 0">
            <div class="fw-600">${esc(i.name)}</div>
            <div class="receipt-row text-small text-muted">
              <span>${i.qty} x ${formatVND(i.price)}</span>
              <span style="color:#1f1b18;font-weight:600">${formatVND(i.qty * i.price)}</span>
            </div>
          </div>`
          )
          .join('')}
        <div class="receipt-divider"></div>
        <div class="receipt-row"><span>Tạm tính:</span><span>${formatVND(inv.subtotal)}</span></div>
        ${inv.sessionDiscountAmount > 0 ? `<div class="receipt-row"><span>Trừ thẻ buổi (${(inv.usedServiceCards || []).length} lượt):</span><span>− ${formatVND(inv.sessionDiscountAmount)}</span></div>` : ''}
        ${inv.cardDiscountAmount > 0 ? `<div class="receipt-row"><span>Giảm thẻ (${inv.cardDiscountPct}%):</span><span>− ${formatVND(inv.cardDiscountAmount)}</span></div>` : ''}
        ${inv.manualDiscountAmount > 0 ? `<div class="receipt-row"><span>Giảm thêm:</span><span>− ${formatVND(inv.manualDiscountAmount)}</span></div>` : ''}
        ${!inv.sessionDiscountAmount && !inv.cardDiscountAmount && !inv.manualDiscountAmount && inv.discountAmount > 0 ? `<div class="receipt-row"><span>Giảm giá:</span><span>− ${formatVND(inv.discountAmount)}</span></div>` : ''}
        <div class="receipt-row" style="font-size:15px;font-weight:700;margin-top:6px"><span>${inv.paymentMethod === 'card_balance' ? 'TRỪ THẺ TV:' : 'TỔNG CỘNG:'}</span><span>${formatVND(inv.total)}</span></div>
        ${typeof inv.cardBalanceAfter === 'number' ? `<div class="receipt-row text-small text-muted"><span>Số dư thẻ còn lại:</span><strong>${formatVND(inv.cardBalanceAfter)}</strong></div>` : ''}
        ${inv.notes ? `<div class="text-small text-muted" style="margin-top:8px">Ghi chú: ${esc(inv.notes)}</div>` : ''}
        <div class="receipt-divider"></div>
        <div class="receipt-center text-small text-muted">
          <div>${esc(s.bankInfo)}</div>
          <div style="margin-top:6px">${esc(s.receiptFooter)}</div>
        </div>
      </div>
    `;
  }

  function openReceiptModal(inv) {
    const html = buildReceiptHTML(inv);
    const hasReview = (state.reviews || []).some((r) => r.invoiceId === inv.id);
    openModal({
      title: `Hóa đơn ${inv.id}`,
      bodyHTML: html,
      footerHTML: `
        <button class="btn btn-secondary" id="m-close-rec">Đóng</button>
        ${!hasReview ? `<button class="btn btn-secondary" id="m-rate-rec">★ Đánh giá dịch vụ</button>` : ''}
        <button class="btn btn-primary" id="m-print-rec">In hóa đơn</button>
      `,
      onOpen: (_, footer) => {
        footer.querySelector('#m-close-rec').addEventListener('click', closeModal);
        const rateBtn = footer.querySelector('#m-rate-rec');
        if (rateBtn) {
          rateBtn.addEventListener('click', () => {
            closeModal();
            openReviewModal(inv);
          });
        }
        footer.querySelector('#m-print-rec').addEventListener('click', () => {
          document.getElementById('print-area').innerHTML = html;
          window.print();
        });
      },
    });
  }

  // ===== 4. DỊCH VỤ =====
  function renderServices(el) {
    const cats = ['Tất cả', ...window.SERVICE_CATEGORIES];
    const filtered = state.services.filter((s) => {
      if (ui.serviceCategory !== 'Tất cả' && s.category !== ui.serviceCategory) return false;
      if (ui.serviceSearch && !s.name.toLowerCase().includes(ui.serviceSearch.toLowerCase())) return false;
      return true;
    });

    el.innerHTML = `
      <div class="toolbar">
        <div class="toolbar-group">
          <div class="search-box">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
            <input class="input" id="sv-search" placeholder="Tìm tên dịch vụ..." value="${esc(ui.serviceSearch)}" />
          </div>
          <div class="chip-row">
            ${cats.map((c) => `<button class="chip ${ui.serviceCategory === c ? 'active' : ''}" data-sv-cat="${esc(c)}">${esc(c)}</button>`).join('')}
          </div>
        </div>
        <div class="toolbar-group">
          <button class="btn btn-secondary" id="btn-export-sv">Xuất Excel</button>
          <button class="btn btn-primary" id="btn-add-sv">+ Thêm dịch vụ</button>
        </div>
      </div>
      <div class="card">
        <div class="table-wrap">
          <table class="table">
            <thead><tr><th>Tên dịch vụ</th><th>Nhóm dịch vụ</th><th>Thời lượng</th><th class="text-right">Đơn giá</th><th>Trạng thái</th><th class="text-right">Thao tác</th></tr></thead>
            <tbody>
              ${
                filtered.length === 0
                  ? `<tr><td colspan="6" class="empty-state"><strong>Không có dịch vụ phù hợp</strong></td></tr>`
                  : filtered
                      .map(
                        (s) => `<tr>
                        <td class="fw-600">${esc(s.name)}</td>
                        <td><span class="badge no-dot badge-regular">${esc(s.category)}</span></td>
                        <td>${s.duration} phút</td>
                        <td class="text-right fw-600">${formatVND(s.price)}</td>
                        <td><span class="badge ${s.active ? 'badge-completed' : 'badge-cancelled'}">${s.active ? 'Đang áp dụng' : 'Tạm ngưng'}</span></td>
                        <td><div class="actions-cell">
                          <button class="btn btn-secondary btn-xs" data-sv-edit="${s.id}">Sửa</button>
                          <button class="btn btn-danger-soft btn-xs" data-sv-del="${s.id}">Xóa</button>
                        </div></td>
                      </tr>`
                      )
                      .join('')
              }
            </tbody>
          </table>
        </div>
      </div>
    `;

    const sEl = el.querySelector('#sv-search');
    sEl.addEventListener('input', (e) => {
      ui.serviceSearch = e.target.value;
      renderServices(el);
      const nf = el.querySelector('#sv-search');
      if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
    });
    el.querySelectorAll('[data-sv-cat]').forEach((b) =>
      b.addEventListener('click', () => { ui.serviceCategory = b.dataset.svCat; renderServices(el); })
    );
    el.querySelector('#btn-export-sv').addEventListener('click', () =>
      exportExcelWorkbook(`dich-vu-${todayISO()}`, [buildServicesSheet(filtered)])
    );
    el.querySelector('#btn-add-sv').addEventListener('click', () => openServiceModal());
    el.querySelectorAll('[data-sv-edit]').forEach((b) =>
      b.addEventListener('click', () => openServiceModal(b.dataset.svEdit))
    );
    el.querySelectorAll('[data-sv-del]').forEach((b) =>
      b.addEventListener('click', () => {
        if (confirm('Xóa dịch vụ này khỏi bảng giá?')) {
          state.services = state.services.filter((s) => s.id !== b.dataset.svDel);
          saveState();
          showToast('Đã xóa dịch vụ');
          renderServices(el);
        }
      })
    );
  }

  function openServiceModal(svId = null) {
    const existing = svId ? getServiceById(svId) : null;
    openModal({
      title: existing ? 'Sửa dịch vụ' : 'Thêm dịch vụ mới',
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <label class="form-label">Tên dịch vụ *</label>
            <input class="input" id="f-sv-name" value="${esc(existing?.name || '')}" placeholder="Ví dụ: Nhuộm nâu tây thảo dược" />
          </div>
          <div class="form-group">
            <label class="form-label">Nhóm dịch vụ</label>
            <select class="select" id="f-sv-cat">
              ${window.SERVICE_CATEGORIES.map((c) => `<option value="${esc(c)}" ${existing?.category === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Thời lượng (phút) *</label>
            <input type="number" min="10" step="5" class="input" id="f-sv-dur" value="${existing?.duration || 45}" />
          </div>
          <div class="form-group">
            <label class="form-label">Đơn giá (VNĐ) *</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-sv-price" value="${formatMoneyInput(existing?.price ?? 200000)}" placeholder="200,000" />
          </div>
          <div class="form-group">
            <label class="form-label">Trạng thái</label>
            <select class="select" id="f-sv-active">
              <option value="true" ${existing?.active !== false ? 'selected' : ''}>Đang áp dụng</option>
              <option value="false" ${existing?.active === false ? 'selected' : ''}>Tạm ngưng</option>
            </select>
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu dịch vụ</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const name = body.querySelector('#f-sv-name').value.trim();
          const category = body.querySelector('#f-sv-cat').value;
          const duration = Math.max(5, Number(body.querySelector('#f-sv-dur').value) || 30);
          const price = parseMoney(body.querySelector('#f-sv-price').value);
          const active = body.querySelector('#f-sv-active').value === 'true';
          if (!name) { showToast('Vui lòng nhập tên dịch vụ', 'error'); return; }
          if (existing) {
            Object.assign(existing, { name, category, duration, price, active });
            showToast('Đã cập nhật dịch vụ');
          } else {
            state.services.push({ id: uid('sv'), name, category, duration, price, active });
            showToast('Đã thêm dịch vụ mới');
          }
          saveState();
          closeModal();
          renderCurrentView();
        });
      },
    });
  }

  // ===== 5. KHÁCH HÀNG (CRM) =====
  function renderCustomers(el) {
    const filtered = state.customers.filter((c) => {
      if (ui.customerTier !== 'all') {
        const tier = getTier(c.totalSpent).label;
        if (tier !== ui.customerTier) return false;
      }
      if (ui.customerSearch) {
        const q = ui.customerSearch.toLowerCase();
        if (!c.name.toLowerCase().includes(q) && !c.phone.includes(q)) return false;
      }
      return true;
    });

    el.innerHTML = `
      <div class="toolbar">
        <div class="toolbar-group">
          <div class="search-box">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
            <input class="input" id="cu-search" placeholder="Tìm tên hoặc SĐT khách hàng..." value="${esc(ui.customerSearch)}" />
          </div>
          <select class="select" id="cu-tier">
            <option value="all" ${ui.customerTier === 'all' ? 'selected' : ''}>Tất cả hạng</option>
            <option value="VIP" ${ui.customerTier === 'VIP' ? 'selected' : ''}>Hạng VIP</option>
            <option value="Vàng" ${ui.customerTier === 'Vàng' ? 'selected' : ''}>Hạng Vàng</option>
            <option value="Bạc" ${ui.customerTier === 'Bạc' ? 'selected' : ''}>Hạng Bạc</option>
            <option value="Thường" ${ui.customerTier === 'Thường' ? 'selected' : ''}>Thường</option>
          </select>
        </div>
        <div class="toolbar-group">
          <button class="btn btn-secondary" id="btn-export-cu">Xuất Excel</button>
          <button class="btn btn-primary" id="btn-add-cu">+ Thêm khách hàng</button>
        </div>
      </div>
      <div class="card">
        <div class="table-wrap">
          <table class="table">
            <thead><tr><th>Khách hàng</th><th>Số điện thoại</th><th>Hạng thành viên</th><th class="text-right">Lượt đến</th><th class="text-right">Tổng chi tiêu</th><th>Lần gần nhất</th><th class="text-right">Thao tác</th></tr></thead>
            <tbody>
              ${
                filtered.length === 0
                  ? `<tr><td colspan="7" class="empty-state"><strong>Chưa có khách hàng phù hợp</strong></td></tr>`
                  : filtered
                      .map((c) => {
                        const tier = getTier(c.totalSpent);
                        return `<tr class="row-clickable" data-cu-view="${c.id}">
                          <td>
                            <div class="person-cell">
                              <div class="avatar">${esc(initials(c.name))}</div>
                              <div>
                                <div class="fw-600">${esc(c.name)}</div>
                                <div class="text-small text-muted">${esc(c.gender || 'Khác')}</div>
                              </div>
                            </div>
                          </td>
                          <td>${esc(c.phone)}</td>
                          <td><span class="badge no-dot ${tier.cls}">${tier.label}</span></td>
                          <td class="text-right">${c.visits || 0}</td>
                          <td class="text-right fw-600">${formatVND(c.totalSpent)}</td>
                          <td>${formatDateVN(c.lastVisit)}</td>
                          <td onclick="event.stopPropagation()"><div class="actions-cell">
                            <button class="btn btn-secondary btn-xs" data-cu-edit="${c.id}">Sửa</button>
                            <button class="btn btn-danger-soft btn-xs" data-cu-del="${c.id}">Xóa</button>
                          </div></td>
                        </tr>`;
                      })
                      .join('')
              }
            </tbody>
          </table>
        </div>
      </div>
    `;

    const sEl = el.querySelector('#cu-search');
    sEl.addEventListener('input', (e) => {
      ui.customerSearch = e.target.value;
      renderCustomers(el);
      const nf = el.querySelector('#cu-search');
      if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
    });
    el.querySelector('#cu-tier').addEventListener('change', (e) => { ui.customerTier = e.target.value; renderCustomers(el); });
    el.querySelector('#btn-export-cu').addEventListener('click', () => {
      if (Sec && !Sec.hasPermission('export_customers')) {
        showToast('Chỉ Chủ Salon mới có quyền xuất danh sách khách hàng (bảo vệ dữ liệu KH)!', 'error');
        return;
      }
      exportExcelWorkbook(`khach-hang-${todayISO()}`, [buildCustomersSheet(filtered)]);
    });
    el.querySelector('#btn-add-cu').addEventListener('click', () => openCustomerModal());
    el.querySelectorAll('[data-cu-view]').forEach((r) =>
      r.addEventListener('click', () => openCustomerDrawer(r.dataset.cuView))
    );
    el.querySelectorAll('[data-cu-edit]').forEach((b) =>
      b.addEventListener('click', () => openCustomerModal(b.dataset.cuEdit))
    );
    el.querySelectorAll('[data-cu-del]').forEach((b) =>
      b.addEventListener('click', () => {
        const cust = getCustomerById(b.dataset.cuDel);
        if (!cust) return;
        const activeCards = (cust.serviceCards || []).filter((x) => x.remainingSessions > 0).length;
        const warn = (cust.cardBalance > 0 || activeCards > 0)
          ? `\n\nCẢNH BÁO: Khách còn ${formatVND(cust.cardBalance || 0)} số dư thẻ và ${activeCards} thẻ buổi đang còn lượt!`
          : '';
        if (confirm(`Xóa hồ sơ khách hàng "${cust.name}"?${warn}`)) {
          state.customers = state.customers.filter((c) => c.id !== cust.id);
          saveState();
          showToast('Đã xóa khách hàng');
          renderCustomers(el);
        }
      })
    );
  }

  function openCustomerDrawer(cuId) {
    const c = getCustomerById(cuId);
    if (!c) return;
    if (!Array.isArray(c.serviceCards)) c.serviceCards = [];
    const tier = getTier(c.totalSpent);
    const today = todayISO();
    const appts = state.appointments.filter((a) => a.customerId === c.id).sort((a, b) => b.date.localeCompare(a.date));
    const invs = state.invoices.filter((i) => i.customerId === c.id).sort((a, b) => b.date.localeCompare(a.date));

    openDrawer(
      'Hồ sơ khách hàng',
      `
      <div class="person-cell" style="margin-bottom:16px">
        <div class="avatar lg">${esc(initials(c.name))}</div>
        <div>
          <h3 style="font-size:18px">${esc(c.name)}</h3>
          <div class="text-muted">${esc(c.phone)} · ${esc(c.gender || 'Khác')}</div>
          <span class="badge no-dot ${tier.cls}" style="margin-top:4px">Hạng ${tier.label}</span>
        </div>
      </div>

      <div class="staff-stats" style="margin-bottom:16px">
        <div><div class="staff-stat-label">Tổng chi tiêu</div><div class="staff-stat-value">${formatVND(c.totalSpent)}</div></div>
        <div><div class="staff-stat-label">Số lượt đến</div><div class="staff-stat-value">${c.visits || 0} lượt</div></div>
        <div>
          <div class="staff-stat-label">Số dư thẻ TV</div>
          <div class="staff-stat-value" style="color:var(--primary)">${formatVND(c.cardBalance || 0)}</div>
          <button class="btn btn-secondary btn-xs" id="dr-topup-card" style="margin-top:6px">+ Nạp ví thẻ</button>
        </div>
        <div>
          <div class="staff-stat-label">Đánh giá khách</div>
          <div class="staff-stat-value" style="font-size:14px">${renderStars(c.customerRating || 5)}</div>
          <div class="text-small text-muted">Giảm thẻ: ${c.cardDiscount || 0}%</div>
        </div>
      </div>

      ${
        (c.customerTags || []).length > 0
          ? `<div style="margin-bottom:16px">
              <div class="fw-600" style="margin-bottom:6px">Nhãn đánh giá nội bộ</div>
              <div style="display:flex;gap:6px;flex-wrap:wrap">
                ${c.customerTags.map((t) => `<span class="tag-pill ${getCustomerTagTone(t)}">${esc(t)}</span>`).join('')}
              </div>
            </div>`
          : ''
      }

      <div style="margin-bottom:18px">
        <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px">
          <div class="fw-600">Thẻ buổi / Liệu trình (${c.serviceCards.length})</div>
          <button class="btn btn-primary btn-xs" id="dr-add-sc">+ Cấp thẻ buổi</button>
        </div>
        ${
          c.serviceCards.length === 0
            ? `<div class="text-small text-muted" style="background:var(--bg);padding:10px 12px;border-radius:9px">Chưa có thẻ cắt / gội. Bấm "+ Cấp thẻ buổi" để tạo gói 5 lần, 10 lần...</div>`
            : c.serviceCards
                .map((sc) => {
                  const pct = Math.round((sc.remainingSessions / (sc.totalSessions || 1)) * 100);
                  const expired = sc.expiryDate && sc.expiryDate < today;
                  const svNames = (sc.serviceIds || []).map((id) => getServiceById(id)?.name).filter(Boolean).join(', ');
                  return `<div class="service-card-item">
                    <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px">
                      <div>
                        <div class="fw-600">${esc(sc.name)}</div>
                        <div class="text-small text-muted">${esc(svNames || 'Tất cả dịch vụ')}</div>
                      </div>
                      <span class="badge ${expired ? 'badge-cancelled' : sc.remainingSessions > 0 ? 'badge-completed' : 'badge-regular'}">${expired ? 'Hết hạn' : sc.remainingSessions > 0 ? `${sc.remainingSessions}/${sc.totalSessions} buổi` : 'Đã dùng hết'}</span>
                    </div>
                    <div class="progress-track"><div class="progress-fill" style="width:${pct}%"></div></div>
                    <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;font-size:12px;flex-wrap:wrap">
                      <span class="text-muted">
                        ${sc.bonusSessions > 0 ? `${sc.paidSessions || (sc.totalSessions - sc.bonusSessions)} mua + ${sc.bonusSessions} tặng · ` : ''}
                        ${sc.pricePerSession ? `<strong>${formatVND(sc.pricePerSession)}/buổi</strong> · ` : ''}
                        ${sc.expiryDate ? `HSD: ${formatDateVN(sc.expiryDate)}` : 'Không thời hạn'}
                      </span>
                      <div style="display:flex;gap:6px">
                        ${!expired && sc.remainingSessions > 0 ? `<button class="btn btn-secondary btn-xs" data-sc-use="${sc.id}">Trừ 1 buổi</button>` : ''}
                        <button class="btn btn-danger-soft btn-xs" data-sc-del="${sc.id}">Xóa</button>
                      </div>
                    </div>
                  </div>`;
                })
                .join('')
        }
      </div>

      <div style="margin-bottom:18px">
        <div class="fw-600" style="margin-bottom:4px">Ghi chú sở thích / tóc</div>
        <div style="background:var(--bg);padding:11px 13px;border-radius:9px;font-size:13px">${esc(c.notes || 'Chưa có ghi chú.')}</div>
      </div>

      <div style="margin-bottom:18px">
        <div class="fw-600" style="margin-bottom:8px">Lịch sử hóa đơn (${invs.length})</div>
        ${
          invs.length === 0
            ? `<div class="text-small text-muted">Chưa có hóa đơn nào.</div>`
            : `<div class="mini-list">${invs
                .map(
                  (i) => `<div class="mini-item">
                    <div><div class="fw-600">${esc(i.id)} · ${formatDateVN(i.date)}</div><div class="text-small text-muted">${i.items.map((x) => x.name).join(', ')}</div></div>
                    <strong>${formatVND(i.total)}</strong>
                  </div>`
                )
                .join('')}</div>`
        }
      </div>

      <div>
        <div class="fw-600" style="margin-bottom:8px">Lịch hẹn (${appts.length})</div>
        ${
          appts.length === 0
            ? `<div class="text-small text-muted">Chưa có lịch hẹn nào.</div>`
            : `<div class="mini-list">${appts
                .map(
                  (a) => `<div class="mini-item">
                    <div><div class="fw-600">${formatDateVN(a.date)} · ${esc(a.time)}</div><div class="text-small text-muted">${a.serviceIds.map((id) => getServiceById(id)?.name).filter(Boolean).join(', ')}</div></div>
                    <span class="badge badge-${a.status}">${window.STATUS_LABELS[a.status]}</span>
                  </div>`
                )
                .join('')}</div>`
        }
      </div>
      `
    );

    const topUpDrBtn = drawerBody.querySelector('#dr-topup-card');
    if (topUpDrBtn) topUpDrBtn.addEventListener('click', () => openCardTopUpModal(c.id, () => openCustomerDrawer(c.id)));
    const addScBtn = drawerBody.querySelector('#dr-add-sc');
    if (addScBtn) addScBtn.addEventListener('click', () => openServiceCardModal(c.id, () => openCustomerDrawer(c.id)));
    drawerBody.querySelectorAll('[data-sc-use]').forEach((b) =>
      b.addEventListener('click', () => {
        const sc = c.serviceCards.find((x) => x.id === b.dataset.scUse);
        if (!sc || sc.remainingSessions <= 0) return;
        if (!confirm(`Trừ 1 buổi từ "${sc.name}"? (Còn lại sau khi trừ: ${sc.remainingSessions - 1}/${sc.totalSessions})`)) return;
        sc.remainingSessions -= 1;
        saveState();
        showToast(`Đã trừ 1 buổi. Còn lại ${sc.remainingSessions}/${sc.totalSessions} buổi.`);
        openCustomerDrawer(c.id);
      })
    );
    drawerBody.querySelectorAll('[data-sc-del]').forEach((b) =>
      b.addEventListener('click', () => {
        const sc = c.serviceCards.find((x) => x.id === b.dataset.scDel);
        if (!sc) return;
        if (!confirm(`Xóa thẻ "${sc.name}" (đang còn ${sc.remainingSessions} buổi)?`)) return;
        c.serviceCards = c.serviceCards.filter((x) => x.id !== sc.id);
        saveState();
        showToast('Đã xóa thẻ buổi');
        openCustomerDrawer(c.id);
      })
    );
  }

  function openCardTopUpModal(customerId, onDone) {
    const cust = getCustomerById(customerId);
    if (!cust) return;
    openModal({
      title: `Nạp ví thẻ trả trước — ${cust.name}`,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <div style="background:var(--bg);padding:10px 13px;border-radius:9px">Số dư hiện tại: <strong>${formatVND(cust.cardBalance || 0)}</strong></div>
          </div>
          <div class="form-group">
            <label class="form-label">Số tiền khách nộp (VNĐ) *</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-tu-paid" value="1,000,000" placeholder="1,000,000" />
          </div>
          <div class="form-group">
            <label class="form-label">Tặng thêm vào ví (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-tu-bonus" value="" placeholder="0 (vd: 100,000)" />
          </div>
          <div class="form-group">
            <label class="form-label">Hình thức thu tiền</label>
            <select class="select" id="f-tu-pay">
              <option value="transfer">Chuyển khoản</option>
              <option value="cash">Tiền mặt</option>
              <option value="card">Quẹt thẻ</option>
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Nhân viên tư vấn / thu</label>
            <select class="select" id="f-tu-staff">
              ${state.staff.map((s) => `<option value="${s.id}">${esc(s.name)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group full">
            <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-size:13px">
              <input type="checkbox" id="f-tu-record" checked style="accent-color:var(--primary)" />
              <span>Tự động tạo hóa đơn thu tiền để ghi nhận doanh thu thực tế hôm nay</span>
            </label>
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Xác nhận nạp thẻ</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const paid = parseMoney(body.querySelector('#f-tu-paid').value);
          const bonus = parseMoney(body.querySelector('#f-tu-bonus').value);
          const payMethod = body.querySelector('#f-tu-pay').value;
          const staffId = body.querySelector('#f-tu-staff').value;
          const recordInv = body.querySelector('#f-tu-record').checked;

          if (paid <= 0) {
            showToast('Vui lòng nhập số tiền nạp lớn hơn 0', 'error');
            return;
          }
          const added = paid + bonus;
          cust.cardBalance = (Number(cust.cardBalance) || 0) + added;
          cust.lastVisit = todayISO();

          let createdInv = null;
          if (recordInv) {
            createdInv = {
              id: `HD-${state.nextInvoiceSeq++}`,
              date: todayISO(),
              time: nowTime(),
              customerId: cust.id,
              customerName: cust.name,
              staffId,
              paymentMethod: payMethod,
              discountType: 'amount',
              discountValue: 0,
              subtotal: paid,
              discountAmount: 0,
              total: paid,
              commissionAmount: 0,
              invoiceKind: 'card_topup',
              topUpAdded: added,
              cardBalanceAfter: cust.cardBalance,
              notes: bonus > 0 ? `Nạp ${formatVND(paid)} + tặng ${formatVND(bonus)}` : 'Nạp ví thẻ trả trước',
              items: [
                { type: 'card_topup', id: 'topup', name: `Nạp ví thẻ thành viên (+${formatVND(added)})`, category: 'Thẻ thành viên', price: paid, qty: 1 },
              ],
            };
            state.invoices.unshift(createdInv);
            cust.totalSpent = (cust.totalSpent || 0) + paid;
          }

          saveState();
          closeModal();
          showToast(`Đã nạp ${formatVND(added)} vào thẻ của ${cust.name}!`);
          if (typeof onDone === 'function') onDone();
          else renderCurrentView();
          if (createdInv) openReceiptModal(createdInv);
        });
      },
    });
  }

  function openServiceCardModal(customerId, onDone) {
    const cust = getCustomerById(customerId);
    if (!cust) return;
    if (!Array.isArray(cust.serviceCards)) cust.serviceCards = [];
    const defaultExp = new Date();
    defaultExp.setMonth(defaultExp.getMonth() + 6);
    const expISO = `${defaultExp.getFullYear()}-${String(defaultExp.getMonth() + 1).padStart(2, '0')}-${String(defaultExp.getDate()).padStart(2, '0')}`;

    openModal({
      title: `Cấp thẻ buổi cho ${cust.name}`,
      wide: true,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <label class="form-label">Tên gói thẻ *</label>
            <input class="input" id="f-sc-name" placeholder="Ví dụ: Thẻ gội 10 tặng 2, Thẻ cắt 5 lần..." />
          </div>
          <div class="form-group">
            <label class="form-label">Số buổi khách mua (trả tiền) *</label>
            <input type="number" min="1" class="input" id="f-sc-paid" value="10" />
          </div>
          <div class="form-group">
            <label class="form-label">Số buổi tặng thêm (khuyến mãi)</label>
            <input type="number" min="0" class="input" id="f-sc-bonus" value="0" />
          </div>
          <div class="form-group">
            <label class="form-label">Giá bán gói khách trả (VNĐ) *</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-sc-price" value="1,000,000" placeholder="Ví dụ: 1,000,000" />
          </div>
          <div class="form-group">
            <label class="form-label">Hạn sử dụng (để trống nếu vô hạn)</label>
            <input type="date" class="input" id="f-sc-exp" value="${expISO}" />
          </div>
          <div class="form-group full">
            <div id="f-sc-preview" class="alert-inline info" style="margin-top:0"></div>
          </div>
          <div class="form-group">
            <label class="form-label">Hình thức thanh toán gói</label>
            <select class="select" id="f-sc-pay">
              <option value="transfer">Chuyển khoản</option>
              <option value="cash">Tiền mặt</option>
              <option value="card">Quẹt thẻ</option>
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Nhân viên bán gói</label>
            <select class="select" id="f-sc-staff">
              ${state.staff.map((s) => `<option value="${s.id}">${esc(s.name)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group full">
            <label style="display:flex;align-items:center;gap:8px;cursor:pointer;font-size:13px">
              <input type="checkbox" id="f-sc-record" checked style="accent-color:var(--primary)" />
              <span>Tự động tạo hóa đơn thu tiền (khi giá bán &gt; 0) để ghi nhận doanh thu hôm nay</span>
            </label>
          </div>
          <div class="form-group full">
            <label class="form-label">Dịch vụ áp dụng * <span class="text-muted" style="font-weight:400">(chọn 1 hoặc nhiều dịch vụ)</span></label>
            <div class="service-checklist">
              ${state.services
                .filter((s) => s.active)
                .map(
                  (s) => `
                <label class="check-item">
                  <input type="checkbox" value="${s.id}" />
                  <div>
                    <div class="fw-600">${esc(s.name)}</div>
                    <div class="text-small text-muted">${formatVND(s.price)} · ${s.duration} phút</div>
                  </div>
                </label>`
                )
                .join('')}
            </div>
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Cấp thẻ buổi</button>`,
      onOpen: (body, footer) => {
        const paidInput = body.querySelector('#f-sc-paid');
        const bonusInput = body.querySelector('#f-sc-bonus');
        const priceInput = body.querySelector('#f-sc-price');
        const previewEl = body.querySelector('#f-sc-preview');

        const updatePreview = () => {
          const paid = Math.max(1, Math.round(Number(paidInput.value) || 0));
          const bonus = Math.max(0, Math.round(Number(bonusInput.value) || 0));
          const total = paid + bonus;
          const price = parseMoney(priceInput.value);
          const perSession = total > 0 ? Math.round(price / total) : 0;
          previewEl.innerHTML = `
            Tổng số buổi: <strong>${total} buổi</strong> (${paid} mua${bonus > 0 ? ` + ${bonus} tặng` : ''}) ·
            Đơn giá bình quân: <strong>${formatVND(perSession)}/buổi</strong>
          `;
        };
        updatePreview();
        [paidInput, bonusInput, priceInput].forEach((inp) => inp.addEventListener('input', updatePreview));

        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const name = body.querySelector('#f-sc-name').value.trim();
          const paidSessions = Math.max(1, Math.round(Number(paidInput.value) || 0));
          const bonusSessions = Math.max(0, Math.round(Number(bonusInput.value) || 0));
          const totalSessions = paidSessions + bonusSessions;
          const price = parseMoney(priceInput.value);
          const pricePerSession = totalSessions > 0 ? Math.round(price / totalSessions) : 0;
          const expiryDate = body.querySelector('#f-sc-exp').value || '';
          const serviceIds = [...body.querySelectorAll('.service-checklist input:checked')].map((i) => i.value);

          if (!name) { showToast('Vui lòng nhập tên gói thẻ (vd: Thẻ gội 10 tặng 2)', 'error'); return; }
          if (totalSessions < 1) { showToast('Tổng số buổi phải lớn hơn hoặc bằng 1', 'error'); return; }
          if (serviceIds.length === 0) { showToast('Vui lòng chọn ít nhất 1 dịch vụ áp dụng', 'error'); return; }

          const newCard = {
            id: uid('sc'),
            name,
            serviceIds,
            paidSessions,
            bonusSessions,
            totalSessions,
            remainingSessions: totalSessions,
            price,
            pricePerSession,
            issuedDate: todayISO(),
            expiryDate,
          };
          cust.serviceCards.unshift(newCard);

          const recordInv = body.querySelector('#f-sc-record')?.checked;
          let createdInv = null;
          if (recordInv && price > 0) {
            const payMethod = body.querySelector('#f-sc-pay').value;
            const staffId = body.querySelector('#f-sc-staff').value;
            createdInv = {
              id: `HD-${state.nextInvoiceSeq++}`,
              date: todayISO(),
              time: nowTime(),
              customerId: cust.id,
              customerName: cust.name,
              staffId,
              paymentMethod: payMethod,
              discountType: 'amount',
              discountValue: 0,
              subtotal: price,
              discountAmount: 0,
              total: price,
              commissionAmount: 0,
              invoiceKind: 'card_sale',
              soldServiceCardId: newCard.id,
              notes: `Bán thẻ buổi (${totalSessions} lần)`,
              items: [
                { type: 'card_sale', id: newCard.id, name: `${name} (${totalSessions} buổi)`, category: 'Thẻ buổi', price, qty: 1 },
              ],
            };
            state.invoices.unshift(createdInv);
            cust.totalSpent = (cust.totalSpent || 0) + price;
            cust.lastVisit = todayISO();
          }

          saveState();
          closeModal();
          showToast(`Đã cấp thẻ "${name}" (${totalSessions} buổi) cho ${cust.name}`);
          if (typeof onDone === 'function') onDone();
          else renderCurrentView();
          if (createdInv) openReceiptModal(createdInv);
        });
      },
    });
  }

  function openCustomerModal(cuId = null, opts = null) {
    const existing = cuId ? getCustomerById(cuId) : null;
    const prefillName = !existing && opts?.prefillName ? opts.prefillName : '';
    const prefillPhone = !existing && opts?.prefillPhone ? opts.prefillPhone : '';
    openModal({
      title: existing ? 'Sửa thông tin khách hàng' : 'Thêm khách hàng mới',
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group">
            <label class="form-label">Họ tên *</label>
            <input class="input" id="f-cu-name" value="${esc(existing?.name || prefillName)}" placeholder="Nguyễn Thị A" />
          </div>
          <div class="form-group">
            <label class="form-label">Số điện thoại *</label>
            <input class="input" id="f-cu-phone" value="${esc(existing?.phone || prefillPhone)}" placeholder="0901 234 567" />
          </div>
          <div class="form-group">
            <label class="form-label">Giới tính</label>
            <select class="select" id="f-cu-gender">
              <option value="Nữ" ${existing?.gender === 'Nữ' ? 'selected' : ''}>Nữ</option>
              <option value="Nam" ${existing?.gender === 'Nam' ? 'selected' : ''}>Nam</option>
              <option value="Khác" ${existing?.gender === 'Khác' ? 'selected' : ''}>Khác</option>
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Giảm giá thẻ (%)</label>
            <input type="number" min="0" max="100" class="input" id="f-cu-card-disc" value="${existing?.cardDiscount || 0}" placeholder="0" />
          </div>
          <div class="form-group">
            <label class="form-label">Số dư thẻ trả trước (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-cu-card-bal" value="${formatMoneyInput(existing?.cardBalance || 0)}" placeholder="0" />
          </div>
          <div class="form-group">
            <label class="form-label">Đánh giá nội bộ khách hàng</label>
            <select class="select" id="f-cu-rating">
              <option value="5" ${(existing?.customerRating ?? 5) === 5 ? 'selected' : ''}>★★★★★ (5/5 — Rất tốt)</option>
              <option value="4" ${existing?.customerRating === 4 ? 'selected' : ''}>★★★★☆ (4/5 — Tốt)</option>
              <option value="3" ${existing?.customerRating === 3 ? 'selected' : ''}>★★★☆☆ (3/5 — Bình thường)</option>
              <option value="2" ${existing?.customerRating === 2 ? 'selected' : ''}>★★☆☆☆ (2/5 — Cần lưu ý)</option>
              <option value="1" ${existing?.customerRating === 1 ? 'selected' : ''}>★☆☆☆☆ (1/5 — Cảnh báo)</option>
            </select>
          </div>
          <div class="form-group full">
            <label class="form-label">Nhãn lưu ý khách hàng</label>
            <div style="display:flex;gap:8px;flex-wrap:wrap">
              ${(window.CUSTOMER_EVAL_TAGS || [])
                .map((t) => {
                  const checked = (existing?.customerTags || []).includes(t.label);
                  return `<label style="display:inline-flex;align-items:center;gap:5px;padding:5px 10px;border:1px solid var(--border);border-radius:999px;cursor:pointer;font-size:12.5px;background:var(--bg)">
                    <input type="checkbox" class="f-cu-tag" value="${esc(t.label)}" ${checked ? 'checked' : ''} style="accent-color:var(--primary)" />
                    <span>${esc(t.label)}</span>
                  </label>`;
                })
                .join('')}
            </div>
          </div>
          <div class="form-group full">
            <label class="form-label">Ghi chú sở thích / tình trạng tóc</label>
            <textarea class="textarea" id="f-cu-notes" placeholder="Dị ứng hóa chất, tone màu yêu thích...">${esc(existing?.notes || '')}</textarea>
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu thông tin</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const name = body.querySelector('#f-cu-name').value.trim();
          const phone = body.querySelector('#f-cu-phone').value.trim();
          const gender = body.querySelector('#f-cu-gender').value;
          const cardDiscount = Math.min(100, Math.max(0, Number(body.querySelector('#f-cu-card-disc').value) || 0));
          const cardBalance = parseMoney(body.querySelector('#f-cu-card-bal').value);
          const customerRating = Number(body.querySelector('#f-cu-rating').value) || 5;
          const customerTags = [...body.querySelectorAll('.f-cu-tag:checked')].map((i) => i.value);
          const notes = body.querySelector('#f-cu-notes').value.trim();
          if (!name || !phone) { showToast('Vui lòng nhập tên và số điện thoại', 'error'); return; }
          if (existing) {
            Object.assign(existing, { name, phone, gender, notes, cardDiscount, cardBalance, customerRating, customerTags });
            showToast('Đã cập nhật khách hàng');
          } else {
            const normPhone = phone.replace(/\s+/g, '');
            const dup = state.customers.find((c) => (c.phone || '').replace(/\s+/g, '') === normPhone);
            if (dup) {
              showToast(`Số điện thoại "${phone}" đã thuộc về khách "${dup.name}"`, 'error');
              return;
            }
            const newCust = { id: uid('cu'), name, phone, gender, notes, cardDiscount, cardBalance, customerRating, customerTags, serviceCards: [], totalSpent: 0, visits: 0, lastVisit: '' };
            state.customers.unshift(newCust);
            if (typeof opts?.onCreated === 'function') opts.onCreated(newCust);
            showToast(`Đã thêm khách hàng "${name}"${opts?.onCreated ? ' và chọn vào hóa đơn' : ''}`);
          }
          saveState();
          closeModal();
          renderCurrentView();
        });
      },
    });
  }

  // ===== 6. NHÂN VIÊN & BẢNG LƯƠNG THÁNG =====
  function formatMonthVN(ym) {
    if (!ym) return '—';
    const [y, m] = ym.split('-');
    return `Tháng ${m}/${y}`;
  }

  function getPayrollRecord(month, st) {
    if (!state.payroll || typeof state.payroll !== 'object') state.payroll = {};
    if (!state.payroll[month]) state.payroll[month] = {};
    if (!state.payroll[month][st.id]) {
      state.payroll[month][st.id] = {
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
    }
    return state.payroll[month][st.id];
  }

  function calcStaffPayroll(month, st) {
    const rec = getPayrollRecord(month, st);
    const monthInvs = state.invoices.filter((i) => isStaffInInvoice(i, st.id) && String(i.date || '').startsWith(month));
    const revenue = monthInvs.reduce((s, i) => s + getStaffRevenueFromInvoice(i, st.id), 0);
    const commissionTotal = monthInvs.reduce((s, i) => s + getInvoiceCommission(i, st), 0);

    // Nếu đã chốt & trả lương thì dùng số liệu đã khóa (snapshot) để không bị lệch lịch sử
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

  function renderStaff(el) {
    const month = ui.payrollMonth || todayISO().slice(0, 7);

    const headerBar = `
      <div class="toolbar">
        <div class="toolbar-group">
          <div class="segmented">
            <button class="${ui.staffTab === 'list' ? 'active' : ''}" data-st-tab="list">Đội ngũ nhân viên</button>
            <button class="${ui.staffTab === 'payroll' ? 'active' : ''}" data-st-tab="payroll">Bảng lương tháng</button>
          </div>
          ${
            ui.staffTab === 'payroll'
              ? `<input type="month" class="input" id="payroll-month" value="${esc(month)}" />`
              : `<div class="text-muted">Đang có <strong>${state.staff.filter((s) => s.status === 'active').length}</strong> nhân viên làm việc / ${state.staff.length} tổng số</div>`
          }
        </div>
        <div class="toolbar-group">
          ${ui.staffTab === 'payroll' ? `<button class="btn btn-secondary" id="btn-export-payroll">Xuất bảng lương (Excel)</button>` : `<button class="btn btn-secondary" id="btn-export-staff">Xuất Excel</button>`}
          <button class="btn btn-primary" id="btn-add-st">+ Thêm nhân viên</button>
        </div>
      </div>
    `;

    let bodyHTML = '';
    if (ui.staffTab === 'list') {
      bodyHTML = state.staff.length === 0
        ? `<div class="card"><div class="empty-state"><strong>Chưa có nhân viên nào</strong>Bấm nút <em>+ Thêm nhân viên</em> ở góc trên để tạo hồ sơ nhân viên đầu tiên.</div></div>`
        : `
        <div class="staff-grid">
          ${state.staff
            .map((s) => {
              const invs = state.invoices.filter((i) => isStaffInInvoice(i, s.id));
              const rev = invs.reduce((sum, i) => sum + getStaffRevenueFromInvoice(i, s.id), 0);
              const comm = invs.reduce((sum, i) => sum + getInvoiceCommission(i, s), 0);
              const rating = getStaffRatingStats(s.id);
              return `<div class="staff-card">
                <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px">
                  <div class="person-cell">
                    <div class="avatar lg">${esc(initials(s.name))}</div>
                    <div>
                      <div class="fw-600" style="font-size:15.5px">${esc(s.name)}</div>
                      <div class="text-small text-muted">${esc(s.role)}</div>
                      <div class="text-small text-muted">${esc(s.phone)}</div>
                      <div class="text-small" style="margin-top:3px">${rating.count ? `${renderStars(rating.avg)} <strong>${rating.avg.toFixed(1)}</strong> <span class="text-muted">(${rating.count} đánh giá)</span>` : '<span class="text-muted">Chưa có đánh giá</span>'}</div>
                    </div>
                  </div>
                  <span class="badge ${s.status === 'active' ? 'badge-completed' : 'badge-pending'}">${s.status === 'active' ? 'Làm việc' : 'Nghỉ phép'}</span>
                </div>
                <div class="staff-stats">
                  <div><div class="staff-stat-label">Lương cứng / tháng</div><div class="staff-stat-value">${formatShortVND(s.baseSalary || 0)}</div></div>
                  <div><div class="staff-stat-label">Hoa hồng (${s.commission}%)</div><div class="staff-stat-value" style="color:var(--primary)">${formatShortVND(comm)}</div></div>
                  <div><div class="staff-stat-label">Doanh số (${invs.length} HĐ)</div><div class="staff-stat-value">${formatShortVND(rev)}</div></div>
                  <div><div class="staff-stat-label">Phụ cấp cố định</div><div class="staff-stat-value">${formatShortVND(s.allowance || 0)}</div></div>
                </div>
                <div style="display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap">
                  <button class="btn btn-secondary btn-xs" data-st-slip="${s.id}">Phiếu lương</button>
                  <button class="btn btn-secondary btn-xs" data-st-edit="${s.id}">Chỉnh sửa</button>
                  <button class="btn btn-danger-soft btn-xs" data-st-del="${s.id}">Xóa</button>
                </div>
              </div>`;
            })
            .join('')}
        </div>
      `;
    } else {
      const rows = state.staff.map((st) => ({ st, calc: calcStaffPayroll(month, st) }));
      const totalFund = rows.reduce((s, r) => s + r.calc.net, 0);
      const totalPaid = rows.filter((r) => r.calc.rec.paid).reduce((s, r) => s + r.calc.net, 0);
      const totalUnpaid = Math.max(0, totalFund - totalPaid);
      const totalCommMonth = rows.reduce((s, r) => s + r.calc.commissionTotal, 0);
      const paidCount = rows.filter((r) => r.calc.rec.paid).length;

      bodyHTML = `
        <div class="kpi-grid">
          <div class="kpi-card">
            <div class="kpi-label">Tổng quỹ lương (${formatMonthVN(month)})</div>
            <div class="kpi-value">${formatVND(totalFund)}</div>
            <div class="kpi-foot"><strong>${rows.length}</strong> nhân viên trong bảng lương</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Đã thanh toán</div>
            <div class="kpi-value" style="color:var(--success)">${formatVND(totalPaid)}</div>
            <div class="kpi-foot"><strong>${paidCount}/${rows.length}</strong> nhân viên đã nhận lương</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Còn phải trả</div>
            <div class="kpi-value" style="color:var(--primary)">${formatVND(totalUnpaid)}</div>
            <div class="kpi-foot"><strong>${rows.length - paidCount}</strong> nhân viên chưa chốt trả</div>
          </div>
          <div class="kpi-card">
            <div class="kpi-label">Tổng hoa hồng tháng</div>
            <div class="kpi-value">${formatVND(totalCommMonth)}</div>
            <div class="kpi-foot">Tự tổng hợp từ hóa đơn ${formatMonthVN(month)}</div>
          </div>
        </div>

        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Bảng lương chi tiết — ${formatMonthVN(month)}</div>
              <div class="card-sub">Bấm "Chấm công / Thưởng" để chỉnh ngày công, thưởng, tạm ứng; bấm "Phiếu lương" để đối chiếu &amp; in gửi nhân viên.</div>
            </div>
          </div>
          <div class="table-wrap">
            <table class="table">
              <thead>
                <tr>
                  <th>Nhân viên</th>
                  <th class="text-right">Ngày công</th>
                  <th class="text-right">Lương cứng</th>
                  <th class="text-right">Hoa hồng</th>
                  <th class="text-right">PC &amp; Thưởng</th>
                  <th class="text-right">Ứng / Trừ</th>
                  <th class="text-right">Thực lĩnh</th>
                  <th>Trạng thái</th>
                  <th class="text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                ${rows
                  .map(({ st, calc }) => {
                    const extra = calc.allowance + calc.bonus;
                    const minus = calc.advance + calc.deduction;
                    return `<tr>
                      <td>
                        <div class="fw-600">${esc(st.name)}</div>
                        <div class="text-small text-muted">${esc(st.role)} · ${calc.invoiceCount} HĐ</div>
                      </td>
                      <td class="text-right fw-600">${calc.workDays}/${calc.standardDays}</td>
                      <td class="text-right">${formatVND(calc.proratedBase)}</td>
                      <td class="text-right">${formatVND(calc.commissionTotal)}</td>
                      <td class="text-right" style="color:var(--success)">${extra > 0 ? `+ ${formatVND(extra)}` : '—'}</td>
                      <td class="text-right" style="color:var(--danger)">${minus > 0 ? `− ${formatVND(minus)}` : '—'}</td>
                      <td class="text-right fw-600" style="color:var(--primary)">${formatVND(calc.net)}</td>
                      <td>
                        ${
                          calc.rec.paid
                            ? `<span class="badge badge-completed" title="Đã trả ngày ${formatDateVN(calc.rec.paidDate)}">Đã trả</span>`
                            : `<span class="badge badge-pending">Chưa trả</span>`
                        }
                      </td>
                      <td>
                        <div class="actions-cell">
                          ${!calc.rec.paid ? `<button class="btn btn-secondary btn-xs" data-pay-adj="${st.id}">Chấm công / Thưởng</button>` : ''}
                          <button class="btn btn-secondary btn-xs" data-st-slip="${st.id}">Phiếu lương</button>
                          ${
                            calc.rec.paid
                              ? `<button class="btn btn-danger-soft btn-xs" data-pay-undo="${st.id}">Mở lại</button>`
                              : `<button class="btn btn-primary btn-xs" data-pay-do="${st.id}">Trả lương</button>`
                          }
                        </div>
                      </td>
                    </tr>`;
                  })
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>
      `;
    }

    el.innerHTML = headerBar + bodyHTML;

    el.querySelectorAll('[data-st-tab]').forEach((b) =>
      b.addEventListener('click', () => {
        if (b.dataset.stTab === 'payroll' && Sec && !Sec.hasPermission('view_payroll')) {
          showToast('Chỉ Chủ Salon mới được xem và tính Bảng lương tháng!', 'error');
          return;
        }
        ui.staffTab = b.dataset.stTab;
        renderStaff(el);
      })
    );
    const monthEl = el.querySelector('#payroll-month');
    if (monthEl) {
      monthEl.addEventListener('change', (e) => {
        ui.payrollMonth = e.target.value || todayISO().slice(0, 7);
        renderStaff(el);
      });
    }
    const expBtn = el.querySelector('#btn-export-payroll');
    if (expBtn) expBtn.addEventListener('click', () => exportPayrollCSV(month));
    const expStBtn = el.querySelector('#btn-export-staff');
    if (expStBtn) expStBtn.addEventListener('click', () => exportExcelWorkbook(`nhan-vien-${todayISO()}`, [buildStaffSheet(state.staff)]));

    el.querySelector('#btn-add-st').addEventListener('click', () => openStaffModal());
    el.querySelectorAll('[data-st-edit]').forEach((b) => b.addEventListener('click', () => openStaffModal(b.dataset.stEdit)));
    el.querySelectorAll('[data-st-slip]').forEach((b) => b.addEventListener('click', () => openPayslipModal(month, b.dataset.stSlip)));
    el.querySelectorAll('[data-pay-adj]').forEach((b) => b.addEventListener('click', () => openPayrollAdjustModal(month, b.dataset.payAdj)));
    el.querySelectorAll('[data-pay-do]').forEach((b) => b.addEventListener('click', () => openPaySalaryModal(month, b.dataset.payDo)));
    el.querySelectorAll('[data-pay-undo]').forEach((b) =>
      b.addEventListener('click', () => {
        const st = getStaffById(b.dataset.payUndo);
        if (!st) return;
        if (!confirm(`Mở lại bảng lương ${formatMonthVN(month)} của ${st.name} để chỉnh sửa?`)) return;
        const rec = getPayrollRecord(month, st);
        rec.paid = false;
        rec.snapshot = null;
        saveState();
        showToast(`Đã mở lại bảng lương của ${st.name}`);
        renderStaff(el);
      })
    );
    el.querySelectorAll('[data-st-del]').forEach((b) =>
      b.addEventListener('click', () => {
        if (confirm('Xóa nhân viên này khỏi danh sách?')) {
          state.staff = state.staff.filter((s) => s.id !== b.dataset.stDel);
          saveState();
          showToast('Đã xóa nhân viên');
          renderStaff(el);
        }
      })
    );
  }

  function openPayrollAdjustModal(month, staffId) {
    const st = getStaffById(staffId);
    if (!st) return;
    const calc = calcStaffPayroll(month, st);
    const rec = calc.rec;

    openModal({
      title: `Chấm công & Điều chỉnh lương — ${st.name} (${formatMonthVN(month)})`,
      wide: true,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <div style="background:var(--bg);padding:10px 13px;border-radius:9px;display:flex;justify-content:space-between;flex-wrap:wrap;gap:8px">
              <span>Lương cứng chuẩn: <strong>${formatVND(st.baseSalary || 0)}</strong> / ${calc.standardDays} ngày</span>
              <span>Hoa hồng ${formatMonthVN(month)}: <strong style="color:var(--primary)">${formatVND(calc.commissionTotal)}</strong> (${calc.invoiceCount} HĐ)</span>
            </div>
          </div>
          <div class="form-group">
            <label class="form-label">Số ngày công thực tế (chuẩn ${calc.standardDays})</label>
            <input type="number" min="0" max="31" step="0.5" class="input" id="f-prl-days" value="${rec.workDays}" />
          </div>
          <div class="form-group">
            <label class="form-label">Phụ cấp tháng (ăn trưa, gửi xe...)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-prl-allow" value="${formatMoneyInput(rec.allowance)}" placeholder="0" />
          </div>
          <div class="form-group">
            <label class="form-label">Thưởng / Tip / KPI (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-prl-bonus" value="${formatMoneyInput(rec.bonus)}" placeholder="0" />
          </div>
          <div class="form-group">
            <label class="form-label">Lý do thưởng</label>
            <input class="input" id="f-prl-bnote" value="${esc(rec.bonusNote || '')}" placeholder="Vd: Đạt chỉ tiêu, khách khen 5★..." />
          </div>
          <div class="form-group">
            <label class="form-label">Đã tạm ứng trong tháng (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-prl-adv" value="${formatMoneyInput(rec.advance)}" placeholder="0" />
          </div>
          <div class="form-group">
            <label class="form-label">Phạt / Khấu trừ khác (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-prl-ded" value="${formatMoneyInput(rec.deduction)}" placeholder="0" />
          </div>
          <div class="form-group full">
            <label class="form-label">Lý do tạm ứng / khấu trừ</label>
            <input class="input" id="f-prl-dnote" value="${esc(rec.deductionNote || '')}" placeholder="Vd: Ứng ngày 15, đi muộn 2 buổi..." />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu bảng lương</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          rec.workDays = Math.max(0, Number(body.querySelector('#f-prl-days').value) || 0);
          rec.allowance = parseMoney(body.querySelector('#f-prl-allow').value);
          rec.bonus = parseMoney(body.querySelector('#f-prl-bonus').value);
          rec.bonusNote = body.querySelector('#f-prl-bnote').value.trim();
          rec.advance = parseMoney(body.querySelector('#f-prl-adv').value);
          rec.deduction = parseMoney(body.querySelector('#f-prl-ded').value);
          rec.deductionNote = body.querySelector('#f-prl-dnote').value.trim();
          saveState();
          closeModal();
          showToast(`Đã cập nhật bảng lương ${formatMonthVN(month)} cho ${st.name}`);
          renderCurrentView();
        });
      },
    });
  }

  function openPaySalaryModal(month, staffId) {
    const st = getStaffById(staffId);
    if (!st) return;
    const calc = calcStaffPayroll(month, st);
    const rec = calc.rec;

    openModal({
      title: `Xác nhận trả lương — ${st.name}`,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <div style="background:var(--bg);padding:12px 14px;border-radius:10px">
              <div class="receipt-row"><span>Kỳ lương:</span><strong>${formatMonthVN(month)}</strong></div>
              <div class="receipt-row"><span>Lương theo công (${calc.workDays}/${calc.standardDays}):</span><span>${formatVND(calc.proratedBase)}</span></div>
              <div class="receipt-row"><span>Hoa hồng (${calc.invoiceCount} HĐ):</span><span>${formatVND(calc.commissionTotal)}</span></div>
              <div class="receipt-row"><span>Phụ cấp &amp; Thưởng:</span><span>+ ${formatVND(calc.allowance + calc.bonus)}</span></div>
              <div class="receipt-row"><span>Tạm ứng &amp; Khấu trừ:</span><span>− ${formatVND(calc.advance + calc.deduction)}</span></div>
              <div class="receipt-divider"></div>
              <div class="receipt-row" style="font-size:16px;font-weight:700;color:var(--primary)"><span>THỰC LĨNH:</span><span>${formatVND(calc.net)}</span></div>
              ${st.bankAccount ? `<div class="text-small text-muted" style="margin-top:6px">STK nhận lương: <strong>${esc(st.bankAccount)}</strong></div>` : ''}
            </div>
          </div>
          <div class="form-group">
            <label class="form-label">Hình thức chi trả</label>
            <select class="select" id="f-pay-method">
              <option value="transfer" ${rec.paidMethod === 'transfer' ? 'selected' : ''}>Chuyển khoản</option>
              <option value="cash" ${rec.paidMethod === 'cash' ? 'selected' : ''}>Tiền mặt</option>
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Ngày chi trả</label>
            <input type="date" class="input" id="f-pay-date" value="${todayISO()}" />
          </div>
          <div class="form-group full">
            <label class="form-label">Ghi chú chi trả</label>
            <input class="input" id="f-pay-note" value="${esc(rec.paidNote || '')}" placeholder="Vd: Đã chuyển khoản VCB lúc 17h..." />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-success" id="m-confirm-pay">Xác nhận đã trả lương</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-confirm-pay').addEventListener('click', () => {
          rec.paid = true;
          rec.paidDate = body.querySelector('#f-pay-date').value || todayISO();
          rec.paidMethod = body.querySelector('#f-pay-method').value;
          rec.paidNote = body.querySelector('#f-pay-note').value.trim();
          rec.snapshot = {
            baseSalary: calc.baseSalary,
            standardDays: calc.standardDays,
            workDays: calc.workDays,
            proratedBase: calc.proratedBase,
            invoiceCount: calc.invoiceCount,
            revenue: calc.revenue,
            commissionTotal: calc.commissionTotal,
            allowance: calc.allowance,
            bonus: calc.bonus,
            advance: calc.advance,
            deduction: calc.deduction,
            gross: calc.gross,
            net: calc.net,
          };
          saveState();
          if (Sec) Sec.logAudit(`Chốt trả lương ${formatMonthVN(month)} cho ${st.name}: ${formatVND(calc.net)}`);
          closeModal();
          showToast(`Đã chốt trả lương ${formatVND(calc.net)} cho ${st.name}!`);
          renderCurrentView();
          openPayslipModal(month, st.id);
        });
      },
    });
  }

  function openPayslipModal(month, staffId) {
    const st = getStaffById(staffId);
    if (!st) return;
    const calc = calcStaffPayroll(month, st);
    const rec = calc.rec;
    const s = state.settings;

    const slipHTML = `
      <div class="receipt-preview" style="max-width:480px">
        <div class="receipt-center">
          <img src="logo.svg" alt="ZeraSalon" style="width:40px;height:40px;border-radius:10px;margin:0 auto 6px;display:block" />
          <div class="receipt-title">${esc(s.salonName)}</div>
          <div class="text-small text-muted">${esc(s.address)}</div>
          <div style="margin-top:8px;font-weight:700;font-size:15px">PHIẾU LƯƠNG NHÂN VIÊN</div>
          <div class="text-small">Kỳ lương: <strong>${formatMonthVN(month)}</strong></div>
        </div>
        <div class="receipt-divider"></div>
        <div class="receipt-row"><span>Họ tên:</span><strong>${esc(st.name)}</strong></div>
        <div class="receipt-row"><span>Chức vụ:</span><span>${esc(st.role)}</span></div>
        ${st.bankAccount ? `<div class="receipt-row"><span>Tài khoản nhận:</span><span>${esc(st.bankAccount)}</span></div>` : ''}
        <div class="receipt-row"><span>Trạng thái:</span><strong>${rec.paid ? `Đã trả (${formatDateVN(rec.paidDate)} · ${rec.paidMethod === 'cash' ? 'Tiền mặt' : 'Chuyển khoản'})` : 'Chưa thanh toán'}</strong></div>
        <div class="receipt-divider"></div>
        <div class="receipt-row"><span>1. Lương cứng (${calc.workDays}/${calc.standardDays} công):</span><strong>${formatVND(calc.proratedBase)}</strong></div>
        <div class="receipt-row"><span>2. Hoa hồng dịch vụ (${calc.invoiceCount} HĐ · ${st.commission}%):</span><strong>${formatVND(calc.commissionTotal)}</strong></div>
        <div class="receipt-row"><span>3. Phụ cấp cố định:</span><span>+ ${formatVND(calc.allowance)}</span></div>
        <div class="receipt-row"><span>4. Thưởng / Tip${rec.bonusNote ? ` (${esc(rec.bonusNote)})` : ''}:</span><span>+ ${formatVND(calc.bonus)}</span></div>
        <div class="receipt-row"><span>5. Đã tạm ứng:</span><span>− ${formatVND(calc.advance)}</span></div>
        <div class="receipt-row"><span>6. Khấu trừ / Phạt${rec.deductionNote ? ` (${esc(rec.deductionNote)})` : ''}:</span><span>− ${formatVND(calc.deduction)}</span></div>
        <div class="receipt-divider"></div>
        <div class="receipt-row" style="font-size:16px;font-weight:700;color:var(--primary)"><span>TỔNG THỰC LĨNH:</span><span>${formatVND(calc.net)}</span></div>
        ${rec.paidNote ? `<div class="text-small text-muted" style="margin-top:6px">Ghi chú: ${esc(rec.paidNote)}</div>` : ''}
        ${
          calc.monthInvs.length > 0
            ? `<div class="receipt-divider"></div>
               <div class="fw-600 text-small" style="margin-bottom:5px">Bảng kê hóa đơn tính hoa hồng (${calc.monthInvs.length} HĐ):</div>
               ${calc.monthInvs
                 .map((inv) => `<div class="receipt-row text-small text-muted">
                   <span>${esc(inv.id)} (${formatDateVN(inv.date)}) · ${esc(inv.customerName)}</span>
                   <strong style="color:var(--text)">${formatVND(getInvoiceCommission(inv, st))}</strong>
                 </div>`)
                 .join('')}`
            : ''
        }
        <div class="receipt-divider"></div>
        <div style="display:flex;justify-content:space-between;text-align:center;font-size:12px;margin-top:10px;padding:0 12px">
          <div><strong>Chủ Salon</strong><div style="height:28px"></div></div>
          <div><strong>Nhân viên xác nhận</strong><div style="height:28px"></div></div>
        </div>
      </div>
    `;

    openModal({
      title: `Phiếu lương ${formatMonthVN(month)} — ${st.name}`,
      wide: true,
      bodyHTML: slipHTML,
      footerHTML: `
        <button class="btn btn-secondary" id="m-close-slip">Đóng</button>
        ${!rec.paid ? `<button class="btn btn-secondary" id="m-adj-slip">Chỉnh công / thưởng</button>` : ''}
        <button class="btn btn-primary" id="m-print-slip">In phiếu lương</button>
      `,
      onOpen: (_, footer) => {
        footer.querySelector('#m-close-slip').addEventListener('click', closeModal);
        const adjBtn = footer.querySelector('#m-adj-slip');
        if (adjBtn) {
          adjBtn.addEventListener('click', () => {
            closeModal();
            openPayrollAdjustModal(month, st.id);
          });
        }
        footer.querySelector('#m-print-slip').addEventListener('click', () => {
          document.getElementById('print-area').innerHTML = slipHTML;
          window.print();
        });
      },
    });
  }

  function exportPayrollCSV(month) {
    exportExcelWorkbook(`bang-luong-${month}`, [buildPayrollSheet(month)]);
  }

  function openStaffModal(stId = null) {
    const existing = stId ? getStaffById(stId) : null;
    openModal({
      title: existing ? 'Sửa thông tin nhân viên' : 'Thêm nhân viên mới',
      wide: true,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group">
            <label class="form-label">Họ tên *</label>
            <input class="input" id="f-st-name" value="${esc(existing?.name || '')}" placeholder="Nguyễn Minh Tuấn" />
          </div>
          <div class="form-group">
            <label class="form-label">Chức vụ *</label>
            <input class="input" id="f-st-role" value="${esc(existing?.role || '')}" placeholder="Thợ chính / Chuyên viên" />
          </div>
          <div class="form-group">
            <label class="form-label">Số điện thoại</label>
            <input class="input" id="f-st-phone" value="${esc(existing?.phone || '')}" placeholder="0901 234 567" />
          </div>
          <div class="form-group">
            <label class="form-label">Tỷ lệ hoa hồng (%)</label>
            <input type="number" min="0" max="100" class="input" id="f-st-comm" value="${existing?.commission ?? 15}" />
          </div>
          <div class="form-group">
            <label class="form-label">Lương cứng / tháng (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-st-base" value="${formatMoneyInput(existing?.baseSalary ?? 6000000)}" placeholder="6,000,000" />
          </div>
          <div class="form-group">
            <label class="form-label">Ngày công chuẩn / tháng</label>
            <input type="number" min="1" max="31" class="input" id="f-st-days" value="${existing?.standardDays ?? 26}" />
          </div>
          <div class="form-group">
            <label class="form-label">Phụ cấp cố định / tháng (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-st-allow" value="${formatMoneyInput(existing?.allowance ?? 500000)}" placeholder="500,000" />
          </div>
          <div class="form-group">
            <label class="form-label">Trạng thái làm việc</label>
            <select class="select" id="f-st-status">
              <option value="active" ${existing?.status !== 'leave' ? 'selected' : ''}>Đang làm việc</option>
              <option value="leave" ${existing?.status === 'leave' ? 'selected' : ''}>Đang nghỉ phép</option>
            </select>
          </div>
          <div class="form-group full">
            <label class="form-label">Tài khoản ngân hàng nhận lương</label>
            <input class="input" id="f-st-bank" value="${esc(existing?.bankAccount || '')}" placeholder="Vd: Vietcombank · 0123 456 789" />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu nhân viên</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const name = body.querySelector('#f-st-name').value.trim();
          const role = body.querySelector('#f-st-role').value.trim();
          const phone = body.querySelector('#f-st-phone').value.trim();
          const commission = Math.min(100, Math.max(0, Number(body.querySelector('#f-st-comm').value) || 0));
          const baseSalary = parseMoney(body.querySelector('#f-st-base').value);
          const standardDays = Math.min(31, Math.max(1, Number(body.querySelector('#f-st-days').value) || 26));
          const allowance = parseMoney(body.querySelector('#f-st-allow').value);
          const bankAccount = body.querySelector('#f-st-bank').value.trim();
          const status = body.querySelector('#f-st-status').value;
          if (!name || !role) { showToast('Vui lòng nhập họ tên và chức vụ', 'error'); return; }
          if (existing) {
            Object.assign(existing, { name, role, phone, commission, baseSalary, standardDays, allowance, bankAccount, status });
            showToast('Đã cập nhật nhân viên');
          } else {
            state.staff.push({ id: uid('st'), name, role, phone, commission, baseSalary, standardDays, allowance, bankAccount, status });
            showToast('Đã thêm nhân viên mới');
          }
          saveState();
          closeModal();
          renderCurrentView();
        });
      },
    });
  }

  // ===== 7. KHO SẢN PHẨM =====
  function renderInventory(el) {
    const categories = getProductCategories();
    if (ui.inventoryCategory !== 'Tất cả' && !categories.includes(ui.inventoryCategory)) {
      ui.inventoryCategory = 'Tất cả';
    }

    const filtered = state.products.filter((p) => {
      if (ui.inventoryCategory !== 'Tất cả' && p.category !== ui.inventoryCategory) return false;
      if (ui.inventoryStockFilter === 'low' && p.stock > p.minStock) return false;
      if (ui.inventoryStockFilter === 'out' && p.stock > 0) return false;
      if (ui.inventorySearch) {
        const q = ui.inventorySearch.toLowerCase();
        if (!p.name.toLowerCase().includes(q) && !p.sku.toLowerCase().includes(q)) return false;
      }
      return true;
    });

    el.innerHTML = `
      <div class="toolbar">
        <div class="toolbar-group">
          <div class="search-box">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
            <input class="input" id="pr-search" placeholder="Tìm mã SKU hoặc tên sản phẩm..." value="${esc(ui.inventorySearch)}" />
          </div>
          <select class="select" id="pr-cat">
            <option value="Tất cả" ${ui.inventoryCategory === 'Tất cả' ? 'selected' : ''}>Tất cả nhóm hàng</option>
            ${categories.map((c) => `<option value="${esc(c)}" ${ui.inventoryCategory === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
          </select>
          <select class="select" id="pr-stock">
            <option value="all" ${ui.inventoryStockFilter === 'all' ? 'selected' : ''}>Tất cả tồn kho</option>
            <option value="low" ${ui.inventoryStockFilter === 'low' ? 'selected' : ''}>Sắp hết hàng</option>
            <option value="out" ${ui.inventoryStockFilter === 'out' ? 'selected' : ''}>Đã hết hàng</option>
          </select>
        </div>
        <div class="toolbar-group">
          <button class="btn btn-secondary" id="btn-export-pr">Xuất Excel</button>
          <button class="btn btn-secondary" id="btn-manage-pr-cats">Quản lý nhóm hàng (${categories.length})</button>
          <button class="btn btn-primary" id="btn-add-pr">+ Thêm sản phẩm</button>
        </div>
      </div>

      <div class="chip-row" style="margin-bottom:14px">
        <button class="chip ${ui.inventoryCategory === 'Tất cả' ? 'active' : ''}" data-pr-chip="Tất cả">Tất cả (${state.products.length})</button>
        ${categories
          .map((c) => {
            const cnt = state.products.filter((p) => p.category === c).length;
            return `<button class="chip ${ui.inventoryCategory === c ? 'active' : ''}" data-pr-chip="${esc(c)}">${esc(c)} (${cnt})</button>`;
          })
          .join('')}
      </div>

      <div class="card">
        <div class="table-wrap">
          <table class="table">
            <thead><tr><th>Mã SKU</th><th>Sản phẩm</th><th>Nhóm hàng</th><th class="text-right">Tồn kho</th><th class="text-right">Giá nhập</th><th class="text-right">Giá bán</th><th>Trạng thái</th><th class="text-right">Thao tác</th></tr></thead>
            <tbody>
              ${
                filtered.length === 0
                  ? `<tr><td colspan="8" class="empty-state"><strong>Không tìm thấy sản phẩm</strong>Hãy thêm sản phẩm mới hoặc chọn nhóm hàng khác.</td></tr>`
                  : filtered
                      .map((p) => {
                        const badge = p.stock <= 0 ? ['badge-cancelled', 'Hết hàng'] : p.stock <= p.minStock ? ['badge-pending', 'Sắp hết'] : ['badge-completed', 'Còn hàng'];
                        return `<tr>
                          <td class="text-muted fw-600">${esc(p.sku)}</td>
                          <td class="fw-600">${esc(p.name)}</td>
                          <td><span class="badge no-dot badge-regular">${esc(p.category)}</span></td>
                          <td class="text-right fw-600">${p.stock} ${esc(p.unit)}</td>
                          <td class="text-right">${formatVND(p.importPrice)}</td>
                          <td class="text-right fw-600">${formatVND(p.retailPrice)}</td>
                          <td><span class="badge ${badge[0]}">${badge[1]}</span></td>
                          <td><div class="actions-cell">
                            <button class="btn btn-secondary btn-xs" data-pr-adj="${p.id}">Nhập/Xuất</button>
                            <button class="btn btn-secondary btn-xs" data-pr-edit="${p.id}">Sửa</button>
                            <button class="btn btn-danger-soft btn-xs" data-pr-del="${p.id}">Xóa</button>
                          </div></td>
                        </tr>`;
                      })
                      .join('')
              }
            </tbody>
          </table>
        </div>
      </div>
    `;

    const sEl = el.querySelector('#pr-search');
    sEl.addEventListener('input', (e) => {
      ui.inventorySearch = e.target.value;
      renderInventory(el);
      const nf = el.querySelector('#pr-search');
      if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
    });
    el.querySelector('#pr-cat').addEventListener('change', (e) => { ui.inventoryCategory = e.target.value; renderInventory(el); });
    el.querySelectorAll('[data-pr-chip]').forEach((b) =>
      b.addEventListener('click', () => { ui.inventoryCategory = b.dataset.prChip; renderInventory(el); })
    );
    el.querySelector('#pr-stock').addEventListener('change', (e) => { ui.inventoryStockFilter = e.target.value; renderInventory(el); });
    el.querySelector('#btn-export-pr').addEventListener('click', () =>
      exportExcelWorkbook(`kho-san-pham-${todayISO()}`, [buildInventorySheet(filtered)])
    );
    el.querySelector('#btn-manage-pr-cats').addEventListener('click', openCategoryManagerModal);
    el.querySelector('#btn-add-pr').addEventListener('click', () => openProductModal());
    el.querySelectorAll('[data-pr-adj]').forEach((b) => b.addEventListener('click', () => openStockAdjustModal(b.dataset.prAdj)));
    el.querySelectorAll('[data-pr-edit]').forEach((b) => b.addEventListener('click', () => openProductModal(b.dataset.prEdit)));
    el.querySelectorAll('[data-pr-del]').forEach((b) =>
      b.addEventListener('click', () => {
        if (confirm('Xóa sản phẩm này khỏi kho?')) {
          state.products = state.products.filter((p) => p.id !== b.dataset.prDel);
          saveState();
          showToast('Đã xóa sản phẩm');
          renderInventory(el);
        }
      })
    );
  }

  function openCategoryManagerModal() {
    const renderBody = () => {
      const cats = getProductCategories();
      return `
        <div style="margin-bottom:16px">
          <label class="form-label" style="display:block;margin-bottom:6px">Thêm nhóm hàng mới</label>
          <div style="display:flex;gap:8px">
            <input class="input" id="f-new-cat-name" style="flex:1" placeholder="Ví dụ: Hàng vào, Hàng ra, Thuốc nhuộm, Uốn ép..." />
            <button class="btn btn-primary" id="btn-add-cat" type="button">+ Thêm nhóm</button>
          </div>
          <div class="text-small text-muted" style="margin-top:6px">Mỗi sản phẩm bắt buộc thuộc 1 nhóm hàng. Khi xóa nhóm đang có sản phẩm, bạn sẽ chọn nhóm khác để chuyển sản phẩm sang.</div>
        </div>

        <div class="card" style="box-shadow:none">
          <div class="table-wrap">
            <table class="table">
              <thead><tr><th>Tên nhóm hàng</th><th class="text-right">Số sản phẩm</th><th class="text-right">Thao tác</th></tr></thead>
              <tbody>
                ${cats
                  .map((cat, idx) => {
                    const cnt = state.products.filter((p) => p.category === cat).length;
                    return `<tr>
                      <td class="fw-600">${esc(cat)}</td>
                      <td class="text-right">${cnt}</td>
                      <td>
                        <div class="actions-cell">
                          <button class="btn btn-secondary btn-xs" type="button" data-cat-rename="${idx}">Đổi tên</button>
                          <button class="btn btn-danger-soft btn-xs" type="button" data-cat-del="${idx}" ${cats.length <= 1 ? 'disabled title="Phải giữ lại ít nhất 1 nhóm hàng"' : ''}>Xóa</button>
                        </div>
                      </td>
                    </tr>`;
                  })
                  .join('')}
              </tbody>
            </table>
          </div>
        </div>
        <div id="cat-move-box" class="hidden" style="margin-top:14px;padding:12px 14px;border-radius:10px;background:var(--warn-bg);border:1px solid #f0d7a8"></div>
      `;
    };

    openModal({
      title: 'Quản lý nhóm hàng sản phẩm',
      bodyHTML: renderBody(),
      footerHTML: `<button class="btn btn-primary" id="m-close-cats">Xong</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-close-cats').addEventListener('click', () => {
          closeModal();
          renderCurrentView();
        });

        const refresh = () => {
          body.innerHTML = renderBody();
          bindEvents();
          renderCurrentView();
        };

        const bindEvents = () => {
          const input = body.querySelector('#f-new-cat-name');
          const addBtn = body.querySelector('#btn-add-cat');

          const handleAdd = () => {
            const name = input.value.trim();
            if (!name) {
              showToast('Vui lòng nhập tên nhóm hàng', 'error');
              input.focus();
              return;
            }
            const cats = getProductCategories();
            if (cats.some((c) => c.toLowerCase() === name.toLowerCase())) {
              showToast('Nhóm hàng này đã tồn tại', 'error');
              return;
            }
            cats.push(name);
            saveState();
            showToast(`Đã thêm nhóm hàng "${name}"`);
            refresh();
          };

          addBtn.addEventListener('click', handleAdd);
          input.addEventListener('keydown', (e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              handleAdd();
            }
          });

          body.querySelectorAll('[data-cat-rename]').forEach((btn) => {
            btn.addEventListener('click', () => {
              const cats = getProductCategories();
              const idx = Number(btn.dataset.catRename);
              const oldName = cats[idx];
              const newName = prompt(`Đổi tên nhóm hàng "${oldName}" thành:`, oldName);
              if (newName === null) return;
              const trimmed = newName.trim();
              if (!trimmed) {
                showToast('Tên nhóm hàng không được để trống', 'error');
                return;
              }
              if (cats.some((c, i) => i !== idx && c.toLowerCase() === trimmed.toLowerCase())) {
                showToast('Tên nhóm hàng đã tồn tại', 'error');
                return;
              }
              cats[idx] = trimmed;
              state.products.forEach((p) => {
                if (p.category === oldName) p.category = trimmed;
              });
              if (ui.inventoryCategory === oldName) ui.inventoryCategory = trimmed;
              if (ui.posCategory === oldName) ui.posCategory = trimmed;
              saveState();
              showToast(`Đã đổi tên thành "${trimmed}"`);
              refresh();
            });
          });

          body.querySelectorAll('[data-cat-del]').forEach((btn) => {
            btn.addEventListener('click', () => {
              const cats = getProductCategories();
              if (cats.length <= 1) {
                showToast('Phải giữ lại ít nhất 1 nhóm hàng cho sản phẩm', 'error');
                return;
              }
              const idx = Number(btn.dataset.catDel);
              const target = cats[idx];
              const affected = state.products.filter((p) => p.category === target);

              if (affected.length === 0) {
                if (!confirm(`Xóa nhóm hàng "${target}"?`)) return;
                cats.splice(idx, 1);
                if (ui.inventoryCategory === target) ui.inventoryCategory = 'Tất cả';
                if (ui.posCategory === target) ui.posCategory = 'Tất cả';
                saveState();
                showToast(`Đã xóa nhóm hàng "${target}"`);
                refresh();
                return;
              }

              const otherCats = cats.filter((_, i) => i !== idx);
              const moveBox = body.querySelector('#cat-move-box');
              moveBox.classList.remove('hidden');
              moveBox.innerHTML = `
                <div class="fw-600" style="margin-bottom:6px">Nhóm "${esc(target)}" đang có ${affected.length} sản phẩm.</div>
                <div class="text-small" style="margin-bottom:10px">Vì mỗi sản phẩm phải thuộc 1 nhóm hàng, vui lòng chọn nhóm khác để chuyển toàn bộ sản phẩm này sang trước khi xóa:</div>
                <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center">
                  <select class="select" id="f-move-target" style="flex:1;min-width:180px">
                    ${otherCats.map((c) => `<option value="${esc(c)}">${esc(c)}</option>`).join('')}
                  </select>
                  <button class="btn btn-secondary btn-sm" type="button" id="btn-cancel-move">Hủy</button>
                  <button class="btn btn-danger btn-sm" type="button" id="btn-confirm-move">Chuyển &amp; Xóa nhóm</button>
                </div>
              `;
              moveBox.querySelector('#btn-cancel-move').addEventListener('click', () => moveBox.classList.add('hidden'));
              moveBox.querySelector('#btn-confirm-move').addEventListener('click', () => {
                const dest = moveBox.querySelector('#f-move-target').value;
                state.products.forEach((p) => {
                  if (p.category === target) p.category = dest;
                });
                cats.splice(idx, 1);
                if (ui.inventoryCategory === target) ui.inventoryCategory = dest;
                if (ui.posCategory === target) ui.posCategory = 'Tất cả';
                saveState();
                showToast(`Đã chuyển ${affected.length} sản phẩm sang "${dest}" và xóa "${target}"`);
                refresh();
              });
            });
          });
        };

        bindEvents();
      },
    });
  }

  function openStockAdjustModal(prId) {
    const p = getProductById(prId);
    if (!p) return;
    openModal({
      title: `Điều chỉnh kho: ${p.name}`,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <div style="background:var(--bg);padding:10px 13px;border-radius:9px">Tồn kho hiện tại: <strong>${p.stock} ${esc(p.unit)}</strong></div>
          </div>
          <div class="form-group">
            <label class="form-label">Thao tác</label>
            <select class="select" id="f-adj-type">
              <option value="in">Nhập thêm hàng (+)</option>
              <option value="out">Xuất dùng nội bộ (−)</option>
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Số lượng (${esc(p.unit)})</label>
            <input type="number" min="1" class="input" id="f-adj-qty" value="5" />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Cập nhật tồn kho</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const type = body.querySelector('#f-adj-type').value;
          const qty = Math.max(1, Number(body.querySelector('#f-adj-qty').value) || 0);
          p.stock = type === 'in' ? p.stock + qty : Math.max(0, p.stock - qty);
          saveState();
          closeModal();
          showToast(`Đã cập nhật tồn kho: ${p.stock} ${p.unit}`);
          renderCurrentView();
        });
      },
    });
  }

  function generateNextSKU(category) {
    const clean = String(category || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .replace(/[^a-zA-Z\s]/g, ' ')
      .trim()
      .split(/\s+/)
      .filter(Boolean);
    const prefix = clean.length >= 2
      ? (clean[0][0] + clean[1][0]).toUpperCase()
      : (clean[0]?.slice(0, 2).toUpperCase() || 'SP');

    let maxNum = 0;
    state.products.forEach((p) => {
      const m = String(p.sku || '').match(/(\d+)$/);
      if (m) maxNum = Math.max(maxNum, Number(m[1]));
    });
    const existingSet = new Set(state.products.map((p) => String(p.sku || '').toUpperCase()));
    let next = maxNum + 1;
    let candidate = `${prefix}-${String(next).padStart(3, '0')}`;
    while (existingSet.has(candidate)) {
      next += 1;
      candidate = `${prefix}-${String(next).padStart(3, '0')}`;
    }
    return candidate;
  }

  function openProductModal(prId = null) {
    const existing = prId ? getProductById(prId) : null;
    const cats = getProductCategories();
    const currentUnit = existing?.unit || 'Chai';
    const unitGroups = window.PRODUCT_UNITS || [];
    const allUnits = unitGroups.flatMap((g) => g.items);
    const hasCustomUnit = existing?.unit && !allUnits.includes(existing.unit);

    const unitOptionsHTML = `
      ${hasCustomUnit ? `<option value="${esc(existing.unit)}" selected>${esc(existing.unit)} (Khác)</option>` : ''}
      ${unitGroups
        .map(
          (g) => `<optgroup label="${esc(g.group)}">
            ${g.items.map((u) => `<option value="${esc(u)}" ${currentUnit === u ? 'selected' : ''}>${esc(u)}</option>`).join('')}
          </optgroup>`
        )
        .join('')}
    `;

    openModal({
      title: existing ? 'Sửa sản phẩm' : 'Thêm sản phẩm mới',
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group">
            <label class="form-label">Mã SKU (tự động nếu để trống)</label>
            <input class="input" id="f-pr-sku" value="${esc(existing?.sku || '')}" placeholder="Để trống sẽ tự tạo mã" />
          </div>
          <div class="form-group">
            <label class="form-label">Nhóm hàng *</label>
            <select class="select" id="f-pr-cat" required>
              ${cats.map((c) => `<option value="${esc(c)}" ${existing?.category === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group full">
            <label class="form-label">Tên sản phẩm *</label>
            <input class="input" id="f-pr-name" value="${esc(existing?.name || '')}" placeholder="Dầu dưỡng tóc Argan..." />
          </div>
          <div class="form-group">
            <label class="form-label">Đơn vị tính *</label>
            <select class="select" id="f-pr-unit" required>
              ${unitOptionsHTML}
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Tồn kho hiện tại</label>
            <input type="number" min="0" class="input" id="f-pr-stock" value="${existing?.stock ?? 10}" />
          </div>
          <div class="form-group">
            <label class="form-label">Cảnh báo tối thiểu</label>
            <input type="number" min="0" class="input" id="f-pr-min" value="${existing?.minStock ?? 5}" />
          </div>
          <div class="form-group">
            <label class="form-label">Giá nhập (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-pr-imp" value="${formatMoneyInput(existing?.importPrice ?? 150000)}" placeholder="150,000" />
          </div>
          <div class="form-group full">
            <label class="form-label">Giá bán lẻ (VNĐ)</label>
            <input type="text" inputmode="numeric" class="input money-input" id="f-pr-ret" value="${formatMoneyInput(existing?.retailPrice ?? 280000)}" placeholder="280,000" />
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu sản phẩm</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          let sku = body.querySelector('#f-pr-sku').value.trim();
          const name = body.querySelector('#f-pr-name').value.trim();
          const category = body.querySelector('#f-pr-cat').value;
          if (!name) { showToast('Vui lòng nhập tên sản phẩm', 'error'); return; }
          if (!category || !getProductCategories().includes(category)) {
            showToast('Sản phẩm bắt buộc phải thuộc 1 nhóm hàng hợp lệ', 'error');
            return;
          }
          if (!sku) {
            sku = generateNextSKU(category);
          } else {
            const dup = state.products.find(
              (p) => p.sku.toUpperCase() === sku.toUpperCase() && (!existing || p.id !== existing.id)
            );
            if (dup) {
              showToast(`Mã SKU "${sku}" đã tồn tại ở sản phẩm "${dup.name}"`, 'error');
              return;
            }
          }
          const data = {
            sku,
            name,
            category,
            unit: body.querySelector('#f-pr-unit').value.trim() || 'Chai',
            stock: Math.max(0, Number(body.querySelector('#f-pr-stock').value) || 0),
            minStock: Math.max(0, Number(body.querySelector('#f-pr-min').value) || 0),
            importPrice: parseMoney(body.querySelector('#f-pr-imp').value),
            retailPrice: parseMoney(body.querySelector('#f-pr-ret').value),
          };
          if (existing) {
            Object.assign(existing, data);
            showToast('Đã cập nhật sản phẩm');
          } else {
            state.products.push({ id: uid('pr'), ...data });
            showToast('Đã thêm sản phẩm mới');
          }
          saveState();
          closeModal();
          renderCurrentView();
        });
      },
    });
  }

  // ===== 8. HÓA ĐƠN & BÁO CÁO =====
  function renderInvoices(el) {
    const filtered = state.invoices
      .filter((inv) => {
        if (ui.invoiceFrom && inv.date < ui.invoiceFrom) return false;
        if (ui.invoiceTo && inv.date > ui.invoiceTo) return false;
        if (ui.invoicePayment !== 'all' && inv.paymentMethod !== ui.invoicePayment) return false;
        if (ui.invoiceSearch) {
          const q = ui.invoiceSearch.toLowerCase();
          if (!inv.id.toLowerCase().includes(q) && !inv.customerName.toLowerCase().includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => `${b.date} ${b.time}`.localeCompare(`${a.date} ${a.time}`));

    const totalRev = filtered.reduce((s, i) => s + i.total, 0);
    const cardBalSum = filtered.filter((i) => i.paymentMethod === 'card_balance').reduce((s, i) => s + i.total, 0);
    const netCashIn = totalRev - cardBalSum;
    const cashSum = filtered.filter((i) => i.paymentMethod === 'cash').reduce((s, i) => s + i.total, 0);
    const transferSum = filtered.filter((i) => i.paymentMethod === 'transfer').reduce((s, i) => s + i.total, 0);
    const cardSum = filtered.filter((i) => i.paymentMethod === 'card').reduce((s, i) => s + i.total, 0);
    const totalComm = filtered.reduce((s, i) => s + getInvoiceCommission(i), 0);

    el.innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card">
          <div class="kpi-label">Thực thu tại quầy</div>
          <div class="kpi-value">${formatVND(netCashIn)}</div>
          <div class="kpi-foot"><strong>${filtered.length}</strong> HĐ · Tổng giá trị: <strong>${formatShortVND(totalRev)}</strong></div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Tiêu dùng trừ thẻ TV</div>
          <div class="kpi-value">${formatVND(cardBalSum)}</div>
          <div class="kpi-foot">Không cộng trùng tiền mặt mới</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Tổng hoa hồng NV</div>
          <div class="kpi-value">${formatVND(totalComm)}</div>
          <div class="kpi-foot">Tự tính theo quy tắc từng hóa đơn</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Cơ cấu thực thu</div>
          <div class="kpi-value" style="font-size:16px">CK: ${formatShortVND(transferSum)}</div>
          <div class="kpi-foot">TM: <strong>${formatShortVND(cashSum)}</strong> · Quẹt thẻ: <strong>${formatShortVND(cardSum)}</strong></div>
        </div>
      </div>

      <div class="toolbar">
        <div class="toolbar-group">
          <div class="search-box">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
            <input class="input" id="inv-search" placeholder="Tìm mã HĐ hoặc tên khách..." value="${esc(ui.invoiceSearch)}" />
          </div>
          <input type="date" class="input" id="inv-from" value="${esc(ui.invoiceFrom)}" title="Từ ngày" />
          <input type="date" class="input" id="inv-to" value="${esc(ui.invoiceTo)}" title="Đến ngày" />
          <select class="select" id="inv-pay">
            <option value="all" ${ui.invoicePayment === 'all' ? 'selected' : ''}>Tất cả phương thức</option>
            ${Object.entries(window.PAYMENT_LABELS).map(([k, v]) => `<option value="${k}" ${ui.invoicePayment === k ? 'selected' : ''}>${v}</option>`).join('')}
          </select>
        </div>
        <button class="btn btn-secondary" id="btn-export-csv">Xuất Excel</button>
      </div>

      <div class="card">
        <div class="table-wrap">
          <table class="table">
            <thead><tr><th>Mã HĐ</th><th>Ngày / Giờ</th><th>Khách hàng</th><th>Nhân viên</th><th>Hình thức</th><th class="text-right">Giảm giá</th><th class="text-right">Thành tiền</th><th class="text-right">Thao tác</th></tr></thead>
            <tbody>
              ${
                filtered.length === 0
                  ? `<tr><td colspan="8" class="empty-state"><strong>Không có hóa đơn phù hợp</strong></td></tr>`
                  : filtered
                      .map((inv) => {
                        const rv = (state.reviews || []).find((r) => r.invoiceId === inv.id);
                        return `<tr>
                          <td class="fw-600">${esc(inv.id)}</td>
                          <td>${formatDateVN(inv.date)} <span class="text-muted text-small">${esc(inv.time)}</span></td>
                          <td class="fw-600">${esc(inv.customerName)}</td>
                          <td class="text-small">${esc(formatInvoiceStaffNames(inv))}</td>
                          <td><span class="badge no-dot badge-regular">${window.PAYMENT_LABELS[inv.paymentMethod] || inv.paymentMethod}</span></td>
                          <td class="text-right text-muted">${inv.discountAmount > 0 ? `− ${formatVND(inv.discountAmount)}` : '—'}</td>
                          <td class="text-right fw-600" style="color:var(--primary)">${formatVND(inv.total)}</td>
                          <td><div class="actions-cell">
                            ${rv ? `<span class="badge no-dot badge-vip" title="Khách đã đánh giá Salon ${rv.salonRating}★">${rv.salonRating}★</span>` : `<button class="btn btn-secondary btn-xs" data-inv-rate="${inv.id}">Đánh giá</button>`}
                            <button class="btn btn-secondary btn-xs" data-inv-view="${inv.id}">Xem / In</button>
                            <button class="btn btn-danger-soft btn-xs" data-inv-del="${inv.id}">Xóa</button>
                          </div></td>
                        </tr>`;
                      })
                      .join('')
              }
            </tbody>
          </table>
        </div>
      </div>
    `;

    const sEl = el.querySelector('#inv-search');
    sEl.addEventListener('input', (e) => {
      ui.invoiceSearch = e.target.value;
      renderInvoices(el);
      const nf = el.querySelector('#inv-search');
      if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
    });
    el.querySelector('#inv-from').addEventListener('change', (e) => { ui.invoiceFrom = e.target.value; renderInvoices(el); });
    el.querySelector('#inv-to').addEventListener('change', (e) => { ui.invoiceTo = e.target.value; renderInvoices(el); });
    el.querySelector('#inv-pay').addEventListener('change', (e) => { ui.invoicePayment = e.target.value; renderInvoices(el); });
    el.querySelectorAll('[data-inv-view]').forEach((b) =>
      b.addEventListener('click', () => {
        const inv = state.invoices.find((x) => x.id === b.dataset.invView);
        if (inv) openReceiptModal(inv);
      })
    );
    el.querySelectorAll('[data-inv-rate]').forEach((b) =>
      b.addEventListener('click', () => {
        const inv = state.invoices.find((x) => x.id === b.dataset.invRate);
        if (inv) openReviewModal(inv);
      })
    );
    el.querySelectorAll('[data-inv-del]').forEach((b) =>
      b.addEventListener('click', () => {
        if (Sec && !Sec.hasPermission('delete_invoice')) {
          showToast('Chỉ Chủ Salon mới có quyền xóa hóa đơn!', 'error');
          return;
        }
        const inv = state.invoices.find((x) => x.id === b.dataset.invDel);
        if (!inv) return;
        const msg = `Xóa hóa đơn ${inv.id} (${formatVND(inv.total)})?\n\nHệ thống sẽ tự động hoàn lại: tồn kho sản phẩm, số dư ví thẻ TV, số buổi thẻ liệu trình và chi tiêu khách hàng (nếu có).`;
        if (!confirm(msg)) return;

        // 1. Hoàn tồn kho sản phẩm
        (inv.items || []).forEach((item) => {
          if (item.type === 'product') {
            const p = getProductById(item.id);
            if (p) p.stock += item.qty;
          }
        });

        // 2. Hoàn số dư thẻ TV / buổi thẻ / chi tiêu khách
        const cust = inv.customerId ? getCustomerById(inv.customerId) : null;
        if (cust) {
          if (inv.paymentMethod === 'card_balance') {
            cust.cardBalance = (Number(cust.cardBalance) || 0) + (inv.total || 0);
          }
          if (inv.invoiceKind === 'card_topup' && inv.topUpAdded) {
            cust.cardBalance = Math.max(0, (Number(cust.cardBalance) || 0) - inv.topUpAdded);
          }
          if (inv.invoiceKind === 'card_sale' && inv.soldServiceCardId && Array.isArray(cust.serviceCards)) {
            cust.serviceCards = cust.serviceCards.filter((sc) => sc.id !== inv.soldServiceCardId);
          }
          if (Array.isArray(inv.usedServiceCards) && Array.isArray(cust.serviceCards)) {
            inv.usedServiceCards.forEach((u) => {
              const sc = cust.serviceCards.find((x) => x.id === u.cardId);
              if (sc) sc.remainingSessions = Math.min(sc.totalSessions, sc.remainingSessions + 1);
            });
          }
          cust.totalSpent = Math.max(0, (cust.totalSpent || 0) - (inv.total || 0));
          if (!inv.invoiceKind) {
            cust.visits = Math.max(0, (cust.visits || 0) - 1);
          }
        }

        state.invoices = state.invoices.filter((x) => x.id !== inv.id);
        saveState();
        if (Sec) Sec.logAudit(`Xóa hóa đơn ${inv.id} (${formatVND(inv.total)}) — đã hoàn kho/thẻ`);
        showToast(`Đã xóa hóa đơn ${inv.id} và hoàn trả dữ liệu liên quan`);
        renderInvoices(el);
      })
    );
    el.querySelector('#btn-export-csv').addEventListener('click', () => exportInvoicesCSV(filtered));
  }

  function exportInvoicesCSV(list) {
    exportExcelWorkbook(`bao-cao-hoa-don-${todayISO()}`, [buildInvoicesSheet(list)]);
  }

  // ===== 9. ĐÁNH GIÁ & PHẢN HỒI (SALON - NHÂN VIÊN - KHÁCH HÀNG) =====
  function renderReviews(el) {
    const reviews = state.reviews || [];
    const salonStats = getSalonRatingStats();
    const staffAvgAll = reviews.length
      ? reviews.reduce((s, r) => s + (Number(r.staffRating) || 0), 0) / reviews.length
      : 0;
    const custAvgAll = state.customers.length
      ? state.customers.reduce((s, c) => s + (Number(c.customerRating) || 5), 0) / state.customers.length
      : 5;
    const fiveStarPct = reviews.length
      ? Math.round((reviews.filter((r) => r.salonRating === 5).length / reviews.length) * 100)
      : 0;

    const filtered = reviews
      .filter((r) => {
        if (ui.reviewStar !== 'all' && String(r.salonRating) !== ui.reviewStar) return false;
        if (ui.reviewStaff !== 'all' && r.staffId !== ui.reviewStaff) return false;
        if (ui.reviewSearch) {
          const q = ui.reviewSearch.toLowerCase();
          if (
            !(r.customerName || '').toLowerCase().includes(q) &&
            !(r.comment || '').toLowerCase().includes(q) &&
            !(r.invoiceId || '').toLowerCase().includes(q)
          ) return false;
        }
        return true;
      })
      .sort((a, b) => `${b.date} ${b.time}`.localeCompare(`${a.date} ${a.time}`));

    const staffRanking = state.staff
      .map((s) => ({ s, ...getStaffRatingStats(s.id) }))
      .sort((a, b) => b.avg - a.avg || b.count - a.count);

    const flaggedCustomers = state.customers.filter(
      (c) => (c.customerRating && c.customerRating <= 3) || (c.customerTags || []).some((t) => getCustomerTagTone(t) === 'warn')
    );

    el.innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card">
          <div class="kpi-label">Điểm đánh giá Salon</div>
          <div class="kpi-value">${salonStats.count ? `${salonStats.avg.toFixed(1)} / 5 ★` : 'Chưa có'}</div>
          <div class="kpi-foot"><strong>${salonStats.count}</strong> phản hồi · <strong>${fiveStarPct}%</strong> đạt 5 sao</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Điểm tay nghề Nhân viên</div>
          <div class="kpi-value">${reviews.length ? `${staffAvgAll.toFixed(1)} / 5 ★` : 'Chưa có'}</div>
          <div class="kpi-foot">Trung bình toàn đội ngũ thợ</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Đánh giá nội bộ Khách hàng</div>
          <div class="kpi-value">${custAvgAll.toFixed(1)} / 5 ★</div>
          <div class="kpi-foot"><strong>${flaggedCustomers.length}</strong> khách có nhãn cần lưu ý</div>
        </div>
        <div class="kpi-card">
          <div class="kpi-label">Hành động nhanh</div>
          <div style="margin-top:4px">
            <button class="btn btn-primary btn-full" id="btn-new-review">+ Ghi nhận đánh giá mới</button>
          </div>
          <div class="kpi-foot">Chấm sao Salon &amp; Nhân viên sau dịch vụ</div>
        </div>
      </div>

      <div class="grid-2-1">
        <div class="card">
          <div class="card-header">
            <div>
              <div class="card-title">Phản hồi khách hàng (${filtered.length})</div>
              <div class="card-sub">Theo dõi trải nghiệm dịch vụ &amp; chất lượng salon</div>
            </div>
            <button class="btn btn-secondary btn-sm" id="btn-export-rv">Xuất Excel</button>
          </div>
          <div class="card-body">
            <div class="toolbar" style="margin-bottom:14px">
              <div class="toolbar-group">
                <div class="search-box">
                  <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>
                  <input class="input" id="rv-search" placeholder="Tìm khách, mã HĐ, nội dung..." value="${esc(ui.reviewSearch)}" />
                </div>
                <select class="select" id="rv-star">
                  <option value="all" ${ui.reviewStar === 'all' ? 'selected' : ''}>Tất cả số sao</option>
                  <option value="5" ${ui.reviewStar === '5' ? 'selected' : ''}>5 sao</option>
                  <option value="4" ${ui.reviewStar === '4' ? 'selected' : ''}>4 sao</option>
                  <option value="3" ${ui.reviewStar === '3' ? 'selected' : ''}>3 sao</option>
                  <option value="2" ${ui.reviewStar === '2' ? 'selected' : ''}>2 sao</option>
                  <option value="1" ${ui.reviewStar === '1' ? 'selected' : ''}>1 sao</option>
                </select>
                <select class="select" id="rv-staff">
                  <option value="all" ${ui.reviewStaff === 'all' ? 'selected' : ''}>Tất cả nhân viên</option>
                  ${state.staff.map((s) => `<option value="${s.id}" ${ui.reviewStaff === s.id ? 'selected' : ''}>${esc(s.name)}</option>`).join('')}
                </select>
              </div>
            </div>

            ${
              filtered.length === 0
                ? `<div class="empty-state"><strong>Chưa có đánh giá phù hợp</strong>Bấm "+ Ghi nhận đánh giá mới" để lưu phản hồi của khách hàng.</div>`
                : `<div style="display:flex;flex-direction:column;gap:12px">
                    ${filtered
                      .map((r) => {
                        const st = getStaffById(r.staffId);
                        return `<div class="review-card">
                          <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px;flex-wrap:wrap">
                            <div>
                              <span class="fw-600">${esc(r.customerName)}</span>
                              ${r.invoiceId ? `<span class="badge no-dot badge-regular" style="margin-left:6px">${esc(r.invoiceId)}</span>` : ''}
                              <div class="text-small text-muted">${formatDateVN(r.date)} ${esc(r.time || '')} · Thợ: <strong>${esc(st?.name || '—')}</strong></div>
                            </div>
                            <div style="text-align:right">
                              <div class="text-small">Salon: ${renderStars(r.salonRating)} <strong>${r.salonRating}/5</strong></div>
                              <div class="text-small">Nhân viên: ${renderStars(r.staffRating)} <strong>${r.staffRating}/5</strong></div>
                            </div>
                          </div>
                          ${r.comment ? `<div style="font-size:13.5px">${esc(r.comment)}</div>` : ''}
                          <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap">
                            <div style="display:flex;gap:6px;flex-wrap:wrap">
                              ${(r.tags || []).map((t) => `<span class="tag-pill">${esc(t)}</span>`).join('')}
                            </div>
                            <button class="btn btn-danger-soft btn-xs" data-rv-del="${r.id}">Xóa</button>
                          </div>
                        </div>`;
                      })
                      .join('')}
                  </div>`
            }
          </div>
        </div>

        <div style="display:flex;flex-direction:column;gap:16px">
          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Phân bố điểm Salon</div>
                <div class="card-sub">Thống kê từ 5★ đến 1★</div>
              </div>
            </div>
            <div class="card-body">
              ${[5, 4, 3, 2, 1]
                .map((star) => {
                  const cnt = reviews.filter((r) => r.salonRating === star).length;
                  const pct = reviews.length ? Math.round((cnt / reviews.length) * 100) : 0;
                  return `<div class="star-bar-row">
                    <span><strong>${star}</strong> ★</span>
                    <div class="progress-track" style="margin:0"><div class="progress-fill" style="width:${pct}%"></div></div>
                    <span class="text-right text-muted">${cnt}</span>
                  </div>`;
                })
                .join('')}
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Xếp hạng Nhân viên</div>
                <div class="card-sub">Theo điểm hài lòng khách hàng</div>
              </div>
            </div>
            <div class="card-body">
              <div class="mini-list">
                ${staffRanking
                  .map(
                    ({ s, avg, count }) => `
                  <div class="mini-item">
                    <div class="person-cell">
                      <div class="avatar">${esc(initials(s.name))}</div>
                      <div>
                        <div class="fw-600">${esc(s.name)}</div>
                        <div class="text-small text-muted">${esc(s.role)} · ${count} đánh giá</div>
                      </div>
                    </div>
                    <strong style="color:#d98a1b">${count ? `${avg.toFixed(1)} ★` : '—'}</strong>
                  </div>`
                  )
                  .join('')}
              </div>
            </div>
          </div>

          <div class="card">
            <div class="card-header">
              <div>
                <div class="card-title">Khách hàng cần lưu ý</div>
                <div class="card-sub">Đánh giá nội bộ để phục vụ tốt hơn</div>
              </div>
            </div>
            <div class="card-body">
              ${
                flaggedCustomers.length === 0
                  ? `<div class="text-small text-muted">Không có khách hàng nào cần lưu ý đặc biệt.</div>`
                  : `<div class="mini-list">${flaggedCustomers
                      .map(
                        (c) => `<div class="mini-item" style="cursor:pointer" data-rv-cust="${c.id}">
                          <div>
                            <div class="fw-600">${esc(c.name)} <span class="text-small">${renderStars(c.customerRating || 5)}</span></div>
                            <div style="display:flex;gap:4px;flex-wrap:wrap;margin-top:4px">
                              ${(c.customerTags || []).map((t) => `<span class="tag-pill ${getCustomerTagTone(t)}">${esc(t)}</span>`).join('')}
                            </div>
                          </div>
                        </div>`
                      )
                      .join('')}</div>`
              }
            </div>
          </div>
        </div>
      </div>
    `;

    el.querySelector('#btn-export-rv').addEventListener('click', () =>
      exportExcelWorkbook(`danh-gia-${todayISO()}`, [buildReviewsSheet(filtered)])
    );
    el.querySelector('#btn-new-review').addEventListener('click', () => openReviewModal());
    const sEl = el.querySelector('#rv-search');
    sEl.addEventListener('input', (e) => {
      ui.reviewSearch = e.target.value;
      renderReviews(el);
      const nf = el.querySelector('#rv-search');
      if (nf) { nf.focus(); nf.setSelectionRange(nf.value.length, nf.value.length); }
    });
    el.querySelector('#rv-star').addEventListener('change', (e) => { ui.reviewStar = e.target.value; renderReviews(el); });
    el.querySelector('#rv-staff').addEventListener('change', (e) => { ui.reviewStaff = e.target.value; renderReviews(el); });
    el.querySelectorAll('[data-rv-del]').forEach((b) =>
      b.addEventListener('click', () => {
        if (confirm('Xóa đánh giá này?')) {
          state.reviews = (state.reviews || []).filter((r) => r.id !== b.dataset.rvDel);
          saveState();
          showToast('Đã xóa đánh giá');
          renderReviews(el);
        }
      })
    );
    el.querySelectorAll('[data-rv-cust]').forEach((row) =>
      row.addEventListener('click', () => openCustomerDrawer(row.dataset.rvCust))
    );
  }

  function openReviewModal(prefillInv = null) {
    let salonRating = 5;
    let staffRating = 5;

    const buildStarPicker = (group, current) =>
      [1, 2, 3, 4, 5]
        .map((n) => `<button type="button" class="star-btn ${n <= current ? 'active' : ''}" data-star-group="${group}" data-star-val="${n}">★</button>`)
        .join('');

    openModal({
      title: prefillInv ? `Đánh giá hóa đơn ${prefillInv.id}` : 'Ghi nhận đánh giá mới',
      wide: true,
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group">
            <label class="form-label">Khách hàng</label>
            <select class="select" id="f-rv-cust">
              <option value="">Khách vãng lai</option>
              ${state.customers.map((c) => `<option value="${c.id}" ${prefillInv?.customerId === c.id ? 'selected' : ''}>${esc(c.name)} (${esc(c.phone)})</option>`).join('')}
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Nhân viên thực hiện</label>
            <select class="select" id="f-rv-staff">
              ${state.staff.map((s) => `<option value="${s.id}" ${prefillInv?.staffId === s.id ? 'selected' : ''}>${esc(s.name)}</option>`).join('')}
            </select>
          </div>
          <div class="form-group">
            <label class="form-label">Đánh giá Salon *</label>
            <div class="star-picker" id="picker-salon">${buildStarPicker('salon', salonRating)}</div>
          </div>
          <div class="form-group">
            <label class="form-label">Đánh giá Nhân viên *</label>
            <div class="star-picker" id="picker-staff">${buildStarPicker('staff', staffRating)}</div>
          </div>
          <div class="form-group full">
            <label class="form-label">Điểm nổi bật / Góp ý nhanh</label>
            <div style="display:flex;gap:7px;flex-wrap:wrap">
              ${(window.REVIEW_TAGS || [])
                .map((t) => `<label style="display:inline-flex;align-items:center;gap:5px;padding:5px 10px;border:1px solid var(--border);border-radius:999px;cursor:pointer;font-size:12.5px;background:var(--bg)">
                  <input type="checkbox" class="f-rv-tag" value="${esc(t)}" style="accent-color:var(--primary)" />
                  <span>${esc(t)}</span>
                </label>`)
                .join('')}
            </div>
          </div>
          <div class="form-group full">
            <label class="form-label">Nhận xét chi tiết của khách</label>
            <textarea class="textarea" id="f-rv-comment" placeholder="Khách nhận xét về kiểu tóc, thái độ phục vụ, không gian salon..."></textarea>
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Hủy</button><button class="btn btn-primary" id="m-save">Lưu đánh giá</button>`,
      onOpen: (body, footer) => {
        const updateStars = () => {
          body.querySelectorAll('[data-star-group="salon"]').forEach((b) =>
            b.classList.toggle('active', Number(b.dataset.starVal) <= salonRating)
          );
          body.querySelectorAll('[data-star-group="staff"]').forEach((b) =>
            b.classList.toggle('active', Number(b.dataset.starVal) <= staffRating)
          );
        };
        body.querySelectorAll('[data-star-group]').forEach((b) =>
          b.addEventListener('click', () => {
            if (b.dataset.starGroup === 'salon') salonRating = Number(b.dataset.starVal);
            else staffRating = Number(b.dataset.starVal);
            updateStars();
          })
        );
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        footer.querySelector('#m-save').addEventListener('click', () => {
          const custId = body.querySelector('#f-rv-cust').value;
          const cust = getCustomerById(custId);
          const staffId = body.querySelector('#f-rv-staff').value;
          const tags = [...body.querySelectorAll('.f-rv-tag:checked')].map((i) => i.value);
          const comment = body.querySelector('#f-rv-comment').value.trim();

          if (!Array.isArray(state.reviews)) state.reviews = [];
          state.reviews.unshift({
            id: uid('rv'),
            date: todayISO(),
            time: nowTime(),
            invoiceId: prefillInv?.id || '',
            customerId: cust?.id || '',
            customerName: cust?.name || prefillInv?.customerName || 'Khách vãng lai',
            staffId,
            salonRating,
            staffRating,
            tags,
            comment,
          });
          saveState();
          closeModal();
          showToast('Đã lưu đánh giá thành công!');
          renderCurrentView();
        });
      },
    });
  }

  // ===== CÀI ĐẶT SALON =====
  function openSettingsModal() {
    const s = state.settings;
    openModal({
      title: 'Cài đặt thông tin Salon',
      bodyHTML: `
        <div class="form-grid">
          <div class="form-group full">
            <label class="form-label">Tên Salon</label>
            <input class="input" id="f-set-name" value="${esc(s.salonName)}" />
          </div>
          <div class="form-group full">
            <label class="form-label">Địa chỉ</label>
            <input class="input" id="f-set-addr" value="${esc(s.address)}" />
          </div>
          <div class="form-group">
            <label class="form-label">Số điện thoại / Hotline</label>
            <input class="input" id="f-set-phone" value="${esc(s.phone)}" />
          </div>
          <div class="form-group">
            <label class="form-label">Thông tin chuyển khoản</label>
            <input class="input" id="f-set-bank" value="${esc(s.bankInfo)}" />
          </div>
          <div class="form-group full">
            <label class="form-label">Lời cảm ơn cuối hóa đơn</label>
            <textarea class="textarea" id="f-set-footer">${esc(s.receiptFooter)}</textarea>
          </div>
          <div class="form-group full" style="border-top:1px solid var(--border);padding-top:12px;display:flex;gap:10px;flex-wrap:wrap">
            <button class="btn btn-secondary btn-sm" id="btn-export-all-set" type="button">Xuất toàn bộ dữ liệu Salon (Excel 8 sheet)</button>
            <button class="btn btn-danger-soft btn-sm" id="btn-reset-demo" type="button">Khôi phục dữ liệu mẫu ban đầu</button>
          </div>
        </div>
      `,
      footerHTML: `<button class="btn btn-secondary" id="m-cancel">Đóng</button><button class="btn btn-primary" id="m-save">Lưu cài đặt</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-cancel').addEventListener('click', closeModal);
        const expAllSetBtn = body.querySelector('#btn-export-all-set');
        if (expAllSetBtn) expAllSetBtn.addEventListener('click', exportAllSalonDataExcel);
        body.querySelector('#btn-reset-demo').addEventListener('click', () => {
          if (confirm('Khôi phục toàn bộ dữ liệu mẫu? Mọi thay đổi hiện tại sẽ bị đặt lại.')) {
            state = window.buildSeedData();
            saveState();
            closeModal();
            showToast('Đã khôi phục dữ liệu mẫu');
            renderCurrentView();
          }
        });
        footer.querySelector('#m-save').addEventListener('click', () => {
          state.settings = {
            salonName: body.querySelector('#f-set-name').value.trim() || 'ZeraSalon',
            address: body.querySelector('#f-set-addr').value.trim(),
            phone: body.querySelector('#f-set-phone').value.trim(),
            bankInfo: body.querySelector('#f-set-bank').value.trim(),
            receiptFooter: body.querySelector('#f-set-footer').value.trim(),
          };
          if (Sec) Sec.updateTenantProfile({ salonName: state.settings.salonName, phone: state.settings.phone });
          saveState();
          closeModal();
          showToast('Đã lưu cài đặt salon');
        });
      },
    });
  }

  // ===== THANH TOÁN GIA HẠN THẬT QUA SEPAY VIETQR =====
  async function openUpgradePaymentModal() {
    const ctx = Sec?.getCurrentContext();
    if (!ctx) {
      showToast('Vui lòng đăng nhập tài khoản Salon trước', 'error');
      return;
    }
    const Cloud = window.ZeraCloud;
    const plans = window.ZERA_PLANS || [
      { key: 'month', name: 'Gói Tháng', days: 30, amount: 99000, sub: '99.000 đ / 30 ngày', badge: 'Phổ biến' },
      { key: '6m', name: 'Gói 6 Tháng', days: 180, amount: 549000, sub: 'Tiết kiệm 45.000 đ', badge: 'Tiết kiệm' },
      { key: 'year', name: 'Gói Trọn Năm', days: 365, amount: 990000, sub: 'Tặng 2 tháng (tiết kiệm 198k)', badge: 'Tốt nhất' },
    ];
    let selectedKey = 'month';

    openModal({
      title: 'Gia hạn & Nâng cấp gói dịch vụ',
      wide: true,
      bodyHTML: `<div class="empty-state">Đang tải thông tin thanh toán...</div>`,
      footerHTML: `<button class="btn btn-secondary" id="m-close-bill">Đóng</button>`,
      onOpen: async (body, footer) => {
        footer.querySelector('#m-close-bill').addEventListener('click', closeModal);
        let sepayCfg = { bankCode: 'MB', accountNo: '', accountName: '' };
        let history = [];
        try {
          if (Cloud && typeof Cloud.fetchSePayConfig === 'function') {
            sepayCfg = await Cloud.fetchSePayConfig();
          }
          if (Cloud && Cloud.isEnabled() && typeof Cloud.fetchPaymentOrders === 'function') {
            history = await Cloud.fetchPaymentOrders(ctx.tenant.id);
          }
        } catch (_) {}

        function renderPlanPicker() {
          clearPaymentPoll();
          const expLabel = ctx.tenant.expiresAt ? formatDateVN(ctx.tenant.expiresAt) : 'Không giới hạn';
          body.innerHTML = `
            <div class="alert-inline info" style="margin-bottom:14px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px">
              <div>
                <strong>${esc(ctx.tenant.salonName)}</strong> (<code>#${esc(ctx.tenant.salonCode)}</code>) · Gói hiện tại: <strong>${esc(ctx.tenant.plan || 'Dùng thử 14 ngày')}</strong>
              </div>
              <div>Hạn sử dụng: <strong style="color:var(--primary)">${expLabel}</strong></div>
            </div>

            ${
              !sepayCfg.accountNo
                ? `<div class="alert-inline error" style="margin-bottom:14px">
                    Hệ thống chưa cấu hình tài khoản ngân hàng nhận thanh toán. Vui lòng liên hệ quản trị viên để được hỗ trợ kích hoạt.
                  </div>`
                : ''
            }

            <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:12px;margin-bottom:16px">
              ${plans
                .map((p) => {
                  const active = p.key === selectedKey;
                  const amt = p.price ?? p.amount ?? 0;
                  const desc = p.desc || p.sub || '';
                  return `<div data-pick-plan="${p.key}" style="cursor:pointer;border:${active ? '2px solid var(--primary)' : '1px solid var(--border)'};background:${active ? '#f2fbf7' : 'var(--surface)'};border-radius:14px;padding:16px;position:relative;transition:all .15s">
                    ${p.badge ? `<span style="position:absolute;top:-10px;right:12px;background:${active ? 'var(--primary)' : '#e6f2ec'};color:${active ? '#fff' : 'var(--primary)'};font-size:11px;font-weight:700;padding:2px 10px;border-radius:999px">${esc(p.badge)}</span>` : ''}
                    <div style="font-weight:700;font-size:15px;margin-bottom:4px">${esc(p.name)}</div>
                    <div style="font-size:24px;font-weight:800;color:var(--primary);margin:4px 0">${formatVND(amt)}</div>
                    <div class="text-small text-muted">${esc(desc)}</div>
                    <div class="text-small" style="margin-top:8px;color:var(--text)">✓ Cộng thêm <strong>+${p.days} ngày</strong> sử dụng</div>
                  </div>`;
                })
                .join('')}
            </div>

            <div style="display:flex;justify-content:flex-end;gap:10px;margin-bottom:18px">
              <button class="btn btn-primary" id="btn-gen-sepay-qr" ${!sepayCfg.accountNo ? 'disabled' : ''}>Thanh toán ngay</button>
            </div>

            ${
              history.length
                ? `<div style="border-top:1px solid var(--border);padding-top:14px">
                    <div style="font-weight:700;font-size:13.5px;margin-bottom:8px">Lịch sử giao dịch gia hạn gần đây</div>
                    <div class="table-wrap">
                      <table class="table">
                        <thead><tr><th>Mã đơn</th><th>Gói</th><th class="text-right">Số tiền</th><th>Trạng thái</th><th>Thời gian</th></tr></thead>
                        <tbody>
                          ${history
                            .slice(0, 6)
                            .map((h) => {
                              const paid = h.status === 'paid';
                              return `<tr>
                                <td><code>${esc(h.order_code)}</code></td>
                                <td>${esc(h.plan_name)} (+${h.days} ngày)</td>
                                <td class="text-right fw-600">${formatVND(h.amount)}</td>
                                <td><span class="badge ${paid ? 'badge-completed' : 'badge-pending'}">${paid ? 'Đã thanh toán' : 'Chờ thanh toán'}</span></td>
                                <td class="text-small text-muted">${h.created_at ? formatDateVN(h.created_at) : '—'}</td>
                              </tr>`;
                            })
                            .join('')}
                        </tbody>
                      </table>
                    </div>
                  </div>`
                : ''
            }
          `;

          body.querySelectorAll('[data-pick-plan]').forEach((card) => {
            card.addEventListener('click', () => {
              selectedKey = card.dataset.pickPlan;
              renderPlanPicker();
            });
          });

          const genBtn = body.querySelector('#btn-gen-sepay-qr');
          if (genBtn) {
            genBtn.addEventListener('click', async () => {
              const plan = plans.find((p) => p.key === selectedKey) || plans[0];
              const planAmount = plan.price ?? plan.amount ?? 99000;
              const orderCode = 'ZERA' + String(Math.floor(100000 + Math.random() * 900000));
              const orderId = 'ord_' + Date.now() + '_' + Math.floor(Math.random() * 1000);
              genBtn.disabled = true;
              genBtn.textContent = 'Đang chuẩn bị thanh toán...';
              try {
                await Cloud.createPaymentOrder({
                  id: orderId,
                  orderCode,
                  tenantId: ctx.tenant.id,
                  salonCode: ctx.tenant.salonCode,
                  salonName: ctx.tenant.salonName,
                  planKey: plan.key,
                  planName: plan.name,
                  days: plan.days,
                  amount: planAmount,
                });
                renderQRStep({ ...plan, amount: planAmount }, orderCode);
              } catch (err) {
                genBtn.disabled = false;
                genBtn.textContent = 'Thanh toán ngay';
                showToast(`Lỗi tạo đơn thanh toán: ${err.message}`, 'error');
              }
            });
          }
        }

        function renderQRStep(plan, orderCode) {
          const qrUrl = Cloud.buildSePayQRUrl({
            bankCode: sepayCfg.bankCode,
            accountNo: sepayCfg.accountNo,
            amount: plan.amount,
            orderCode,
          });

          body.innerHTML = `
            <div class="sepay-qr-grid">
              <div style="background:#fff;border:1px solid var(--border);border-radius:16px;padding:14px;text-align:center">
                <img src="${qrUrl}" alt="Mã QR chuyển khoản" style="width:100%;max-width:230px;border-radius:10px;display:block;margin:0 auto 10px" />
                <div class="text-small text-muted">Mở ứng dụng ngân hàng bất kỳ và quét mã QR</div>
              </div>

              <div>
                <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;gap:8px;flex-wrap:wrap">
                  <div>
                    <div style="font-weight:700;font-size:16px">${esc(plan.name)} (+${plan.days} ngày)</div>
                    <div class="text-small text-muted">Tự động kích hoạt ngay sau khi chuyển khoản thành công</div>
                  </div>
                  <span class="badge badge-pending" id="sepay-poll-status">Đang chờ thanh toán...</span>
                </div>

                <div style="background:var(--bg);border:1px solid var(--border);border-radius:12px;padding:14px;display:flex;flex-direction:column;gap:10px;font-size:13.5px">
                  <div style="display:flex;justify-content:space-between;gap:8px">
                    <span class="text-muted">Ngân hàng:</span>
                    <strong>${esc(sepayCfg.bankCode)}</strong>
                  </div>
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:8px">
                    <span class="text-muted">Số tài khoản:</span>
                    <div style="display:flex;align-items:center;gap:6px">
                      <strong>${esc(sepayCfg.accountNo)}</strong>
                      <button type="button" class="btn btn-secondary btn-xs" data-copy-txt="${esc(sepayCfg.accountNo)}">Sao chép</button>
                    </div>
                  </div>
                  ${
                    sepayCfg.accountName
                      ? `<div style="display:flex;justify-content:space-between;gap:8px">
                          <span class="text-muted">Chủ tài khoản:</span>
                          <strong>${esc(sepayCfg.accountName)}</strong>
                        </div>`
                      : ''
                  }
                  <div style="display:flex;justify-content:space-between;gap:8px">
                    <span class="text-muted">Số tiền chính xác:</span>
                    <strong style="color:var(--primary);font-size:16px">${formatVND(plan.amount)}</strong>
                  </div>
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;padding-top:8px;border-top:1px dashed var(--border)">
                    <span class="text-muted">Nội dung chuyển khoản:</span>
                    <div style="display:flex;align-items:center;gap:6px">
                      <code style="font-size:15px;font-weight:800;color:#b45309;background:#fef3c7;padding:3px 8px;border-radius:6px">${esc(orderCode)}</code>
                      <button type="button" class="btn btn-secondary btn-xs" data-copy-txt="${esc(orderCode)}">Sao chép</button>
                    </div>
                  </div>
                </div>

                <div class="alert-inline info" style="margin-top:12px">
                  Giữ nguyên <strong>số tiền</strong> và <strong>nội dung chuyển khoản <code>${esc(orderCode)}</code></strong>. Hệ thống tự động kiểm tra giao dịch mỗi 4 giây và cộng hạn sử dụng ngay lập tức.
                </div>

                <div style="display:flex;gap:8px;margin-top:14px;flex-wrap:wrap">
                  <button type="button" class="btn btn-primary btn-sm" id="btn-check-sepay-now">Tôi đã chuyển khoản — Kiểm tra ngay</button>
                  <button type="button" class="btn btn-secondary btn-sm" id="btn-back-plans">← Chọn gói khác</button>
                </div>
              </div>
            </div>
          `;

          body.querySelectorAll('[data-copy-txt]').forEach((b) => {
            b.addEventListener('click', async () => {
              try {
                await navigator.clipboard.writeText(b.dataset.copyTxt);
                showToast(`Đã sao chép: ${b.dataset.copyTxt}`);
              } catch (_) {}
            });
          });

          body.querySelector('#btn-back-plans').addEventListener('click', renderPlanPicker);

          async function checkOrderPaid(manual = false) {
            try {
              const ord = await Cloud.fetchPaymentOrderByCode(orderCode);
              if (ord && ord.status === 'paid') {
                clearPaymentPoll();
                const freshTenant = await Cloud.fetchTenantByCode(ctx.tenant.salonCode);
                if (freshTenant) {
                  const reg = Sec.loadRegistry();
                  const idx = reg.tenants.findIndex((t) => t.id === freshTenant.id);
                  if (idx >= 0) reg.tenants[idx] = freshTenant;
                  else reg.tenants.push(freshTenant);
                  Sec.saveRegistry(reg);
                }
                const newExp = freshTenant?.expiresAt ? formatDateVN(freshTenant.expiresAt) : 'Đã gia hạn';
                body.innerHTML = `
                  <div style="text-align:center;padding:28px 16px">
                    <div style="width:62px;height:62px;border-radius:50%;background:#e6f6ee;color:var(--primary);display:grid;place-items:center;font-size:30px;margin:0 auto 14px">✓</div>
                    <h3 style="margin-bottom:6px;color:var(--primary)">Thanh toán thành công!</h3>
                    <p class="text-muted" style="margin-bottom:14px">
                      Đơn <code>${esc(orderCode)}</code> (${formatVND(plan.amount)}) đã được xác nhận tự động.
                    </p>
                    <div class="alert-inline info" style="max-width:420px;margin:0 auto 18px">
                      Gói dịch vụ: <strong>${esc(plan.name)}</strong><br/>
                      Hạn sử dụng mới: <strong style="color:var(--primary)">${newExp}</strong>
                    </div>
                    <button type="button" class="btn btn-primary" id="btn-sepay-done">Tiếp tục sử dụng</button>
                  </div>
                `;
                body.querySelector('#btn-sepay-done').addEventListener('click', closeModal);
                renderUserSessionBox();
                showToast(`Gia hạn ${plan.name} thành công!`);
                return true;
              } else if (manual) {
                showToast('Chưa nhận được tín hiệu chuyển khoản từ ngân hàng. Vui lòng đợi 5–10 giây rồi thử lại.', 'error');
              }
            } catch (_) {}
            return false;
          }

          body.querySelector('#btn-check-sepay-now').addEventListener('click', () => checkOrderPaid(true));
          clearPaymentPoll();
          paymentPollTimer = setInterval(() => checkOrderPaid(false), 4000);
        }

        renderPlanPicker();
      },
    });
  }

  // ===== BẢO MẬT ĐA CHỦ SALON: CỔNG ĐĂNG NHẬP, KHÓA MÁY & TRUNG TÂM BẢO MẬT =====
  function renderUserSessionBox() {
    const box = document.getElementById('sidebar-user-box');
    if (!box || !Sec) return;
    const ctx = Sec.getCurrentContext();
    if (!ctx) {
      box.innerHTML = '';
      return;
    }
    const roleLabel = Sec.ROLE_LABELS[ctx.user.role] || ctx.user.role;
    box.innerHTML = `
      <div class="user-session-meta">
        <div class="user-session-name">${esc(ctx.user.displayName)}</div>
        <div class="user-session-role">${esc(roleLabel)} · #${esc(ctx.tenant.salonCode)}</div>
      </div>
      <button class="icon-btn" id="btn-quick-logout" title="Đăng xuất / Đổi salon" style="color:#b8d7c8;width:28px;height:28px">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>
      </button>
    `;
    box.querySelector('#btn-quick-logout').addEventListener('click', () => {
      if (!confirm('Đăng xuất khỏi tài khoản hiện tại?')) return;
      Sec.logout();
      renderAuthGate();
    });
  }

  const EYE_SVG = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/><circle cx="12" cy="12" r="3"/></svg>`;

  function bindPassToggles(rootEl) {
    if (!rootEl) return;
    rootEl.querySelectorAll('.pass-toggle').forEach((btn) => {
      btn.addEventListener('click', () => {
        const inp = btn.parentElement?.querySelector('input');
        if (!inp) return;
        inp.type = inp.type === 'password' ? 'text' : 'password';
        btn.style.color = inp.type === 'text' ? 'var(--primary)' : '';
      });
    });
  }

  function renderAuthGate(mode = 'login') {
    const gate = document.getElementById('auth-gate');
    if (!gate || !Sec) return;
    const ctx = Sec.getCurrentContext();

    // Nếu đã đăng nhập và không bị khóa -> ẩn cổng đăng nhập
    if (ctx && !ctx.sess.locked) {
      gate.classList.add('hidden');
      gate.innerHTML = '';
      return;
    }

    gate.classList.remove('hidden');

    // Chế độ Màn hình Khóa nhanh
    if (ctx && ctx.sess.locked) {
      gate.innerHTML = `
        <div class="auth-card">
          <div class="auth-brand">
            <div class="brand-mark"><img src="logo.svg" alt="ZeraSalon" class="brand-logo" /></div>
            <div>
              <div class="auth-title">Màn hình đã khóa</div>
              <div class="auth-sub">${esc(ctx.tenant.salonName)} · ${esc(ctx.user.displayName)}</div>
            </div>
          </div>
          <form id="unlock-form" class="form-grid" style="grid-template-columns:1fr">
            <div class="form-group">
              <label class="form-label">Nhập mật khẩu để mở khóa</label>
              <input type="password" class="input" id="f-unlock-pass" placeholder="Nhập mật khẩu tài khoản..." autofocus required />
            </div>
            <div id="auth-err" class="alert-inline error hidden"></div>
            <button type="submit" class="btn btn-primary btn-full" style="height:42px">Mở khóa tiếp tục làm việc</button>
            <button type="button" class="btn btn-secondary btn-full" id="btn-switch-acc">Đăng xuất / Đổi tài khoản khác</button>
          </form>
        </div>
      `;
      gate.querySelector('#unlock-form').addEventListener('submit', async (e) => {
        e.preventDefault();
        const pass = gate.querySelector('#f-unlock-pass').value;
        const res = await Sec.unlockScreen(pass);
        if (!res.ok) {
          const errEl = gate.querySelector('#auth-err');
          errEl.textContent = res.error;
          errEl.classList.remove('hidden');
          return;
        }
        renderAuthGate();
        showToast('Đã mở khóa màn hình');
      });
      gate.querySelector('#btn-switch-acc').addEventListener('click', () => {
        Sec.logout();
        renderAuthGate('login');
      });
      return;
    }

    // Chế độ Đăng nhập / Đăng ký / Quên mật khẩu (gọn gàng, tối giản, bảo mật chuẩn)
    gate.innerHTML = `
      <div class="auth-card" style="max-width:410px">
        <div class="auth-brand" style="margin-bottom:20px">
          <div class="brand-mark"><img src="logo.svg" alt="ZeraSalon" class="brand-logo" /></div>
          <div>
            <div class="auth-title">ZeraSalon</div>
            <div class="auth-sub">Quản lý Salon &amp; Spa</div>
          </div>
        </div>

        ${
          mode !== 'forgot'
            ? `<div class="auth-tabs">
                <button type="button" class="${mode === 'login' ? 'active' : ''}" data-auth-tab="login">Đăng nhập</button>
                <button type="button" class="${mode === 'register' ? 'active' : ''}" data-auth-tab="register">Đăng ký</button>
              </div>`
            : ''
        }

        ${
          mode === 'login'
            ? `<form id="login-form" class="form-grid" style="grid-template-columns:1fr;gap:14px">
                <div class="form-group">
                  <label class="form-label">Tên đăng nhập</label>
                  <input class="input" id="f-lg-user" placeholder="Nhập tên đăng nhập" autocomplete="username" autofocus required />
                </div>
                <div class="form-group">
                  <label class="form-label">Mật khẩu</label>
                  <div class="pass-wrap">
                    <input type="password" class="input" id="f-lg-pass" placeholder="Nhập mật khẩu" autocomplete="current-password" required />
                    <button type="button" class="pass-toggle" title="Hiện / ẩn mật khẩu">${EYE_SVG}</button>
                  </div>
                </div>
                <div id="auth-err" class="alert-inline error hidden" style="margin-top:0"></div>
                <button type="submit" class="btn btn-primary btn-full" style="height:44px;font-size:15px">Đăng nhập</button>
                <div style="text-align:center">
                  <button type="button" id="btn-go-forgot" style="border:0;background:none;color:var(--primary);font-size:13px;font-weight:600;cursor:pointer">Quên mật khẩu?</button>
                </div>
              </form>`
            : mode === 'register'
            ? `<form id="register-form" class="form-grid" style="grid-template-columns:1fr;gap:11px">
                <div class="form-group">
                  <label class="form-label">Tên Salon</label>
                  <input class="input" id="f-rg-name" placeholder="Ví dụ: Salon Minh Anh" required />
                </div>
                <div class="form-group">
                  <label class="form-label">Họ tên Chủ Salon</label>
                  <input class="input" id="f-rg-owner" placeholder="Nhập họ tên" required />
                </div>
                <div class="form-group">
                  <label class="form-label">Số điện thoại</label>
                  <input class="input" id="f-rg-phone" placeholder="0901 234 567" />
                </div>
                <div class="form-group">
                  <label class="form-label">Email xác thực *</label>
                  <div style="display:flex;gap:8px">
                    <input type="email" class="input" id="f-rg-email" placeholder="tenban@gmail.com" required style="flex:1;min-width:0" />
                    <button type="button" class="btn btn-secondary btn-sm" id="btn-rg-send-otp" style="white-space:nowrap">Gửi mã</button>
                  </div>
                </div>
                <div class="form-group">
                  <label class="form-label">Mã xác thực Email (6 số) *</label>
                  <input class="input" id="f-rg-otp" inputmode="numeric" maxlength="6" placeholder="Nhập 6 số gửi về email" required />
                </div>
                <div class="form-group">
                  <label class="form-label">Tên đăng nhập</label>
                  <input class="input" id="f-rg-user" placeholder="Viết liền không dấu" required />
                </div>
                <div class="form-group">
                  <label class="form-label">Mật khẩu</label>
                  <div class="pass-wrap">
                    <input type="password" class="input" id="f-rg-pass" placeholder="Tối thiểu 4 ký tự" required />
                    <button type="button" class="pass-toggle" title="Hiện / ẩn mật khẩu">${EYE_SVG}</button>
                  </div>
                </div>
                <div id="auth-err" class="alert-inline error hidden" style="margin-top:0"></div>
                <div id="auth-ok" class="alert-inline info hidden" style="margin-top:0"></div>
                <button type="submit" class="btn btn-primary btn-full" id="btn-rg-submit" style="height:44px;font-size:15px">Xác minh &amp; Tạo tài khoản</button>
              </form>`
            : `<form id="forgot-form" class="form-grid" style="grid-template-columns:1fr;gap:12px">
                <div class="fw-600" style="font-size:15px">Khôi phục mật khẩu</div>
                <div class="segmented" style="width:100%">
                  <button type="button" class="active" data-fg-method="email" style="flex:1">Qua Email (OTP)</button>
                  <button type="button" data-fg-method="recovery" style="flex:1">Mã khôi phục</button>
                </div>

                <div id="fg-panel-email" class="form-grid" style="grid-template-columns:1fr;gap:11px">
                  <div class="form-group">
                    <label class="form-label">Email đã đăng ký</label>
                    <div style="display:flex;gap:8px">
                      <input type="email" class="input" id="f-fg-email" placeholder="tenban@gmail.com" style="flex:1;min-width:0" />
                      <button type="button" class="btn btn-secondary btn-sm" id="btn-fg-send-otp" style="white-space:nowrap">Gửi mã</button>
                    </div>
                  </div>
                  <div class="form-group">
                    <label class="form-label">Mã xác thực 6 số</label>
                    <input class="input" id="f-fg-otp" inputmode="numeric" maxlength="6" placeholder="Nhập 6 số trong email" />
                  </div>
                </div>

                <div id="fg-panel-recovery" class="form-grid hidden" style="grid-template-columns:1fr;gap:11px">
                  <div class="form-group">
                    <label class="form-label">Tên đăng nhập Chủ Salon</label>
                    <input class="input" id="f-fg-user" placeholder="Nhập tên đăng nhập" />
                  </div>
                  <div class="form-group">
                    <label class="form-label">Mã khôi phục</label>
                    <input class="input" id="f-fg-code" placeholder="ZERA-XXXX-XXXX" />
                  </div>
                </div>

                <div class="form-group">
                  <label class="form-label">Mật khẩu mới</label>
                  <div class="pass-wrap">
                    <input type="password" class="input" id="f-fg-pass" placeholder="Tối thiểu 4 ký tự" required />
                    <button type="button" class="pass-toggle" title="Hiện / ẩn mật khẩu">${EYE_SVG}</button>
                  </div>
                </div>
                <div id="auth-err" class="alert-inline error hidden" style="margin-top:0"></div>
                <div id="auth-ok" class="alert-inline info hidden" style="margin-top:0"></div>
                <button type="submit" class="btn btn-primary btn-full" id="btn-fg-submit" style="height:44px">Đặt lại mật khẩu</button>
                <button type="button" class="btn btn-secondary btn-full" data-auth-tab="login">Quay lại đăng nhập</button>
              </form>`
        }
      </div>
    `;

    bindPassToggles(gate);
    gate.querySelectorAll('[data-auth-tab]').forEach((b) =>
      b.addEventListener('click', () => renderAuthGate(b.dataset.authTab))
    );
    const goForgot = gate.querySelector('#btn-go-forgot');
    if (goForgot) goForgot.addEventListener('click', () => renderAuthGate('forgot'));

    const loginForm = gate.querySelector('#login-form');
    if (loginForm) {
      loginForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        const res = await Sec.login({
          username: gate.querySelector('#f-lg-user').value,
          password: gate.querySelector('#f-lg-pass').value,
        });
        if (!res.ok) {
          const errEl = gate.querySelector('#auth-err');
          errEl.textContent = res.error;
          errEl.classList.remove('hidden');
          return;
        }
        if (Sec.isStaffPortalRole(res.user.role)) {
          Sec.logout();
          const errEl = gate.querySelector('#auth-err');
          errEl.textContent = 'Ứng dụng Quản lý chỉ dành cho Chủ Salon và Thu ngân. Nhân viên vui lòng đăng nhập trên ứng dụng ZeraSalon Nhân Viên.';
          errEl.classList.remove('hidden');
          return;
        }
        bootTenantWorkspace();
        showToast(`Chào mừng ${res.user.displayName}!`);
      });
    }

    function startOtpCooldown(btn) {
      let sec = 60;
      btn.disabled = true;
      btn.textContent = `Gửi lại (${sec}s)`;
      const t = setInterval(() => {
        sec -= 1;
        if (sec <= 0 || !document.body.contains(btn)) {
          clearInterval(t);
          btn.disabled = false;
          btn.textContent = 'Gửi lại mã';
        } else {
          btn.textContent = `Gửi lại (${sec}s)`;
        }
      }, 1000);
    }

    const regForm = gate.querySelector('#register-form');
    if (regForm) {
      let regOtpToken = '';
      const errEl = gate.querySelector('#auth-err');
      const okEl = gate.querySelector('#auth-ok');
      const sendBtn = gate.querySelector('#btn-rg-send-otp');

      sendBtn.addEventListener('click', async () => {
        errEl.classList.add('hidden');
        okEl.classList.add('hidden');
        const email = gate.querySelector('#f-rg-email').value.trim();
        const salonName = gate.querySelector('#f-rg-name').value.trim();
        if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
          errEl.textContent = 'Vui lòng nhập địa chỉ Email hợp lệ trước khi gửi mã.';
          errEl.classList.remove('hidden');
          return;
        }
        sendBtn.disabled = true;
        sendBtn.textContent = 'Đang gửi...';
        const res = await Sec.sendEmailOtp({ email, purpose: 'register', salonName });
        if (!res.ok) {
          sendBtn.disabled = false;
          sendBtn.textContent = 'Gửi mã';
          errEl.textContent = res.error;
          errEl.classList.remove('hidden');
          return;
        }
        regOtpToken = res.token;
        okEl.textContent = `Đã gửi mã xác thực 6 số về ${email}. Vui lòng kiểm tra hộp thư (kể cả mục Spam).`;
        okEl.classList.remove('hidden');
        startOtpCooldown(sendBtn);
      });

      regForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        errEl.classList.add('hidden');
        const email = gate.querySelector('#f-rg-email').value.trim();
        const otpCode = gate.querySelector('#f-rg-otp').value.trim();
        const submitBtn = gate.querySelector('#btn-rg-submit');
        if (!regOtpToken) {
          errEl.textContent = 'Vui lòng bấm "Gửi mã" để nhận mã xác thực 6 số qua Email trước.';
          errEl.classList.remove('hidden');
          return;
        }
        submitBtn.disabled = true;
        submitBtn.textContent = 'Đang xác minh...';
        const vRes = await Sec.verifyEmailOtp({ email, code: otpCode, purpose: 'register', token: regOtpToken });
        if (!vRes.ok) {
          submitBtn.disabled = false;
          submitBtn.textContent = 'Xác minh & Tạo tài khoản';
          errEl.textContent = vRes.error;
          errEl.classList.remove('hidden');
          return;
        }
        const res = await Sec.registerSalon({
          salonName: gate.querySelector('#f-rg-name').value,
          ownerName: gate.querySelector('#f-rg-owner').value,
          phone: gate.querySelector('#f-rg-phone').value,
          email,
          username: gate.querySelector('#f-rg-user').value,
          password: gate.querySelector('#f-rg-pass').value,
        });
        if (!res.ok) {
          submitBtn.disabled = false;
          submitBtn.textContent = 'Xác minh & Tạo tài khoản';
          errEl.textContent = res.error;
          errEl.classList.remove('hidden');
          return;
        }
        bootTenantWorkspace();
        showToast('Xác minh Email & tạo tài khoản Salon thành công!');
      });
    }

    const forgotForm = gate.querySelector('#forgot-form');
    if (forgotForm) {
      let fgMethod = 'email';
      let fgOtpToken = '';
      const errEl = gate.querySelector('#auth-err');
      const okEl = gate.querySelector('#auth-ok');
      const panelEmail = gate.querySelector('#fg-panel-email');
      const panelRec = gate.querySelector('#fg-panel-recovery');

      gate.querySelectorAll('[data-fg-method]').forEach((btn) => {
        btn.addEventListener('click', () => {
          fgMethod = btn.dataset.fgMethod;
          gate.querySelectorAll('[data-fg-method]').forEach((b) => b.classList.toggle('active', b === btn));
          panelEmail.classList.toggle('hidden', fgMethod !== 'email');
          panelRec.classList.toggle('hidden', fgMethod !== 'recovery');
          errEl.classList.add('hidden');
          okEl.classList.add('hidden');
        });
      });

      const fgSendBtn = gate.querySelector('#btn-fg-send-otp');
      fgSendBtn.addEventListener('click', async () => {
        errEl.classList.add('hidden');
        okEl.classList.add('hidden');
        const email = gate.querySelector('#f-fg-email').value.trim();
        if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
          errEl.textContent = 'Vui lòng nhập Email đã đăng ký.';
          errEl.classList.remove('hidden');
          return;
        }
        fgSendBtn.disabled = true;
        fgSendBtn.textContent = 'Đang kiểm tra...';
        const found = await Sec.findOwnerByEmail(email);
        if (!found) {
          fgSendBtn.disabled = false;
          fgSendBtn.textContent = 'Gửi mã';
          errEl.textContent = 'Không tìm thấy tài khoản Chủ Salon nào dùng Email này.';
          errEl.classList.remove('hidden');
          return;
        }
        fgSendBtn.textContent = 'Đang gửi...';
        const res = await Sec.sendEmailOtp({ email, purpose: 'reset', salonName: found.tenant.salonName });
        if (!res.ok) {
          fgSendBtn.disabled = false;
          fgSendBtn.textContent = 'Gửi mã';
          errEl.textContent = res.error;
          errEl.classList.remove('hidden');
          return;
        }
        fgOtpToken = res.token;
        okEl.textContent = `Đã gửi mã xác thực 6 số về ${email} (Tài khoản: ${found.user.username}).`;
        okEl.classList.remove('hidden');
        startOtpCooldown(fgSendBtn);
      });

      forgotForm.addEventListener('submit', async (e) => {
        e.preventDefault();
        errEl.classList.add('hidden');
        const newPassword = gate.querySelector('#f-fg-pass').value;
        const submitBtn = gate.querySelector('#btn-fg-submit');

        if (fgMethod === 'email') {
          const email = gate.querySelector('#f-fg-email').value.trim();
          const otpCode = gate.querySelector('#f-fg-otp').value.trim();
          if (!fgOtpToken) {
            errEl.textContent = 'Vui lòng bấm "Gửi mã" để nhận mã xác thực qua Email trước.';
            errEl.classList.remove('hidden');
            return;
          }
          submitBtn.disabled = true;
          submitBtn.textContent = 'Đang xác minh...';
          const vRes = await Sec.verifyEmailOtp({ email, code: otpCode, purpose: 'reset', token: fgOtpToken });
          if (!vRes.ok) {
            submitBtn.disabled = false;
            submitBtn.textContent = 'Đặt lại mật khẩu';
            errEl.textContent = vRes.error;
            errEl.classList.remove('hidden');
            return;
          }
          const res = await Sec.resetOwnerPasswordByEmail({ email, newPassword });
          if (!res.ok) {
            submitBtn.disabled = false;
            submitBtn.textContent = 'Đặt lại mật khẩu';
            errEl.textContent = res.error;
            errEl.classList.remove('hidden');
            return;
          }
          renderAuthGate('login');
          showToast(`Đặt lại mật khẩu thành công cho tài khoản "${res.username}"!`);
          return;
        }

        const res = await Sec.resetOwnerPasswordWithRecovery({
          username: gate.querySelector('#f-fg-user').value,
          recoveryCode: gate.querySelector('#f-fg-code').value,
          newPassword,
        });
        if (!res.ok) {
          errEl.textContent = res.error;
          errEl.classList.remove('hidden');
          return;
        }
        renderAuthGate('login');
        showToast('Đặt lại mật khẩu thành công! Mã khôi phục mới đã được tạo.');
        alert(`Đặt lại mật khẩu thành công!\n\nMã khôi phục MỚI của bạn (lưu lại ngay):\n${res.newRecoveryCode}`);
      });
    }
  }

  function openSecurityModal() {
    if (!Sec) return;
    let activeSecTab = 'accounts';

    const renderSecBody = () => {
      const ctx = Sec.getCurrentContext();
      if (!ctx) return '';
      const isOwner = ctx.user.role === 'owner';
      const { tenant } = ctx;

      const tabsHTML = `
        <div class="segmented" style="margin-bottom:14px">
          <button type="button" class="${activeSecTab === 'accounts' ? 'active' : ''}" data-sec-tab="accounts">Tài khoản &amp; Phân quyền</button>
          <button type="button" class="${activeSecTab === 'audit' ? 'active' : ''}" data-sec-tab="audit">Nhật ký bảo mật</button>
          <button type="button" class="${activeSecTab === 'backup' ? 'active' : ''}" data-sec-tab="backup">Sao lưu &amp; Khôi phục</button>
        </div>
      `;

      if (activeSecTab === 'accounts') {
        return `
          ${tabsHTML}
          <div style="background:var(--primary-soft);padding:10px 13px;border-radius:10px;margin-bottom:14px;font-size:13px">
            Không gian Salon: <strong>${esc(tenant.salonName)}</strong> · Mã đăng nhập: <code>${esc(tenant.salonCode)}</code> · Gói: <strong>${esc(tenant.plan || 'Pro Thương Mại')}</strong>
          </div>

          <div style="margin-bottom:16px">
            <div class="fw-600" style="margin-bottom:8px">Đổi mật khẩu tài khoản hiện tại (${esc(ctx.user.username)})</div>
            <div class="form-grid" style="grid-template-columns:1fr 1fr auto;align-items:end;gap:8px">
              <div class="form-group">
                <label class="form-label">Mật khẩu cũ</label>
                <input type="password" class="input" id="f-sec-oldp" placeholder="••••••" />
              </div>
              <div class="form-group">
                <label class="form-label">Mật khẩu mới</label>
                <input type="password" class="input" id="f-sec-newp" placeholder="Tối thiểu 4 ký tự" />
              </div>
              <button type="button" class="btn btn-primary" id="btn-sec-chgpass">Đổi MK</button>
            </div>
          </div>

          ${
            isOwner
              ? `<div style="border-top:1px solid var(--border);padding-top:14px;margin-bottom:16px">
                  <div class="fw-600" style="margin-bottom:8px">Tự động khóa màn hình khi không thao tác</div>
                  <div style="display:flex;gap:8px;align-items:center">
                    <select class="select" id="f-sec-autolock">
                      <option value="0" ${tenant.autoLockMinutes === 0 ? 'selected' : ''}>Tắt tự khóa</option>
                      <option value="5" ${tenant.autoLockMinutes === 5 ? 'selected' : ''}>Sau 5 phút</option>
                      <option value="15" ${tenant.autoLockMinutes === 15 ? 'selected' : ''}>Sau 15 phút (Khuyên dùng)</option>
                      <option value="30" ${tenant.autoLockMinutes === 30 ? 'selected' : ''}>Sau 30 phút</option>
                    </select>
                    <button type="button" class="btn btn-secondary btn-sm" id="btn-sec-savelock">Lưu</button>
                  </div>
                </div>

                <div style="border-top:1px solid var(--border);padding-top:14px">
                  <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:8px">
                    <div class="fw-600">Quản lý tài khoản &amp; Phân quyền (${tenant.users.length})</div>
                    <a href="nhanvien.html" target="_blank" class="btn btn-secondary btn-xs" style="text-decoration:none">Mở App Nhân viên ↗</a>
                  </div>
                  <div class="text-small text-muted" style="margin-bottom:10px">
                    • <strong>Chủ Salon</strong>: Toàn quyền quản trị &amp; lương.<br/>
                    • <strong>Thu ngân / Lễ tân</strong>: Đặt lịch, POS, kho (không xem lương, không xóa HĐ, không xuất tệp KH).<br/>
                    • <strong>Thợ chính / Thợ phụ</strong>: Chỉ dùng <strong>App Nhân viên</strong> để xem bảng lương, hoa hồng, lịch hẹn &amp; đánh giá của riêng mình.
                  </div>
                  <div class="form-grid" style="grid-template-columns:1fr 1fr;gap:8px;margin-bottom:10px">
                    <div class="form-group">
                      <label class="form-label">Vai trò *</label>
                      <select class="select" id="f-su-role">
                        <option value="cashier">Thu ngân / Lễ tân</option>
                        <option value="senior_stylist">Thợ chính (App Nhân viên)</option>
                        <option value="assistant">Thợ phụ (App Nhân viên)</option>
                        <option value="owner">Chủ Salon (Admin)</option>
                      </select>
                    </div>
                    <div class="form-group" id="wrap-su-staff" style="display:none">
                      <label class="form-label">Liên kết nhân viên (để xem lương) *</label>
                      <select class="select" id="f-su-staff">
                        <option value="">${state.staff.length === 0 ? '— Chưa có nhân viên (thêm ở mục Nhân viên trước) —' : '— Chọn hồ sơ nhân viên —'}</option>
                        ${state.staff.map((s) => `<option value="${s.id}">${esc(s.name)} (${esc(s.role)})</option>`).join('')}
                      </select>
                    </div>
                    <div class="form-group">
                      <label class="form-label">Tên hiển thị *</label>
                      <input class="input" id="f-su-name" placeholder="Nguyễn Minh Tuấn" />
                    </div>
                    <div class="form-group">
                      <label class="form-label">Tên đăng nhập *</label>
                      <input class="input" id="f-su-user" placeholder="vd: tuan_tho" />
                    </div>
                    <div class="form-group">
                      <label class="form-label">Mật khẩu (>= 4 ký tự) *</label>
                      <input type="password" class="input" id="f-su-pass" placeholder="Nhập mật khẩu" />
                    </div>
                    <div class="form-group" style="justify-content:flex-end">
                      <button type="button" class="btn btn-primary" id="btn-su-add" style="height:38px">+ Tạo tài khoản</button>
                    </div>
                  </div>
                  <div class="card" style="box-shadow:none">
                    <table class="table">
                      <thead><tr><th>Tên hiển thị</th><th>Đăng nhập</th><th>Vai trò</th><th>Liên kết NV</th><th class="text-right">Thao tác</th></tr></thead>
                      <tbody>
                        ${tenant.users
                          .map((u) => {
                            const linked = u.linkedStaffId ? getStaffById(u.linkedStaffId) : null;
                            const roleCls = u.role === 'owner' ? 'badge-completed' : Sec.isStaffPortalRole(u.role) ? 'badge-confirmed' : 'badge-regular';
                            return `<tr>
                              <td class="fw-600">${esc(u.displayName)}</td>
                              <td><code>${esc(u.username)}</code></td>
                              <td><span class="badge no-dot ${roleCls}">${esc(Sec.ROLE_LABELS[u.role] || u.role)}</span></td>
                              <td class="text-small text-muted">${linked ? esc(linked.name) : '—'}</td>
                              <td class="text-right">${u.id === ctx.user.id ? '<span class="text-small text-muted">Đang dùng</span>' : `<div class="actions-cell"><button type="button" class="btn btn-secondary btn-xs" data-su-reset="${u.id}">Cấp lại MK</button><button type="button" class="btn btn-danger-soft btn-xs" data-su-del="${u.id}">Xóa</button></div>`}</td>
                            </tr>`;
                          })
                          .join('')}
                      </tbody>
                    </table>
                  </div>
                </div>`
              : `<div class="alert-inline warn">Bạn đang đăng nhập với vai trò <strong>Lễ tân / Thu ngân</strong>. Chỉ Chủ Salon mới được quản lý tài khoản, phân quyền và cấu hình tự khóa.</div>`
          }
        `;
      }

      if (activeSecTab === 'audit') {
        const logs = tenant.auditLogs || [];
        return `
          ${tabsHTML}
          <div class="text-small text-muted" style="margin-bottom:10px">Ghi nhận tự động các thao tác quan trọng (đăng nhập, xóa hóa đơn, chốt lương, xuất Excel...) để Chủ Salon kiểm soát chặt chẽ.</div>
          <div style="max-height:360px;overflow-y:auto;border:1px solid var(--border);border-radius:10px;padding:6px 14px">
            ${
              logs.length === 0
                ? `<div class="empty-state">Chưa có nhật ký nào.</div>`
                : logs
                    .map(
                      (l) => `<div class="audit-row">
                        <div><strong>${esc(l.action)}</strong><div class="text-small text-muted">${esc(l.user)}</div></div>
                        <span class="text-small text-muted" style="white-space:nowrap">${esc(l.time)}</span>
                      </div>`
                    )
                    .join('')
            }
          </div>
        `;
      }

      // Tab Backup & Restore
      return `
        ${tabsHTML}
        <div class="alert-inline info" style="margin-bottom:14px">
          Mỗi Chủ Salon có file sao lưu riêng biệt (<code>.zerabak.json</code>). Bạn nên tải bản sao lưu định kỳ cuối tuần để phòng ngừa mất dữ liệu trình duyệt.
        </div>
        <div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:14px">
          <button type="button" class="btn btn-primary" id="btn-sec-backup">Tải file sao lưu dữ liệu Salon</button>
          ${
            isOwner
              ? `<label class="btn btn-secondary" style="cursor:pointer">Khôi phục từ file sao lưu<input type="file" id="f-sec-restore" accept=".json" style="display:none" /></label>`
              : ''
          }
        </div>
      `;
    };

    openModal({
      title: 'Trung tâm Bảo mật & Tài khoản — ZeraSalon',
      wide: true,
      bodyHTML: renderSecBody(),
      footerHTML: `<button class="btn btn-primary" id="m-close-sec">Đóng</button>`,
      onOpen: (body, footer) => {
        footer.querySelector('#m-close-sec').addEventListener('click', closeModal);

        const refresh = () => {
          body.innerHTML = renderSecBody();
          bind();
        };

        const bind = () => {
          body.querySelectorAll('[data-sec-tab]').forEach((b) =>
            b.addEventListener('click', () => {
              activeSecTab = b.dataset.secTab;
              refresh();
            })
          );

          const chgBtn = body.querySelector('#btn-sec-chgpass');
          if (chgBtn) {
            chgBtn.addEventListener('click', async () => {
              const oldP = body.querySelector('#f-sec-oldp').value;
              const newP = body.querySelector('#f-sec-newp').value;
              const res = await Sec.changePassword(oldP, newP);
              if (!res.ok) { showToast(res.error, 'error'); return; }
              showToast('Đổi mật khẩu thành công!');
              refresh();
            });
          }

          const saveLockBtn = body.querySelector('#btn-sec-savelock');
          if (saveLockBtn) {
            saveLockBtn.addEventListener('click', () => {
              Sec.updateAutoLock(body.querySelector('#f-sec-autolock').value);
              showToast('Đã lưu cài đặt tự động khóa màn hình');
            });
          }

          const suRoleSel = body.querySelector('#f-su-role');
          const suStaffWrap = body.querySelector('#wrap-su-staff');
          const suStaffSel = body.querySelector('#f-su-staff');
          const suNameInput = body.querySelector('#f-su-name');
          if (suRoleSel && suStaffWrap) {
            const toggleStaffLink = () => {
              const needLink = Sec.isStaffPortalRole(suRoleSel.value);
              suStaffWrap.style.display = needLink ? '' : 'none';
            };
            toggleStaffLink();
            suRoleSel.addEventListener('change', toggleStaffLink);
          }
          if (suStaffSel && suNameInput) {
            suStaffSel.addEventListener('change', () => {
              const st = getStaffById(suStaffSel.value);
              if (st && !suNameInput.value.trim()) suNameInput.value = st.name;
            });
          }

          const addSuBtn = body.querySelector('#btn-su-add');
          if (addSuBtn) {
            addSuBtn.addEventListener('click', async () => {
              const res = await Sec.addSubUser({
                displayName: body.querySelector('#f-su-name').value,
                username: body.querySelector('#f-su-user').value,
                role: body.querySelector('#f-su-role').value,
                linkedStaffId: body.querySelector('#f-su-staff')?.value || '',
                password: body.querySelector('#f-su-pass').value,
              });
              if (!res.ok) { showToast(res.error, 'error'); return; }
              showToast('Đã tạo tài khoản mới thành công!');
              refresh();
            });
          }

          body.querySelectorAll('[data-su-reset]').forEach((b) =>
            b.addEventListener('click', async () => {
              const newP = prompt('Nhập mật khẩu mới cho tài khoản này (>= 4 ký tự):');
              if (newP === null) return;
              const res = await Sec.resetSubUserPassword(b.dataset.suReset, newP.trim());
              if (!res.ok) { showToast(res.error, 'error'); return; }
              showToast('Đã cấp lại mật khẩu mới cho nhân viên!');
              refresh();
            })
          );

          body.querySelectorAll('[data-su-del]').forEach((b) =>
            b.addEventListener('click', () => {
              if (!confirm('Xóa tài khoản này?')) return;
              const res = Sec.removeSubUser(b.dataset.suDel);
              if (!res.ok) { showToast(res.error, 'error'); return; }
              showToast('Đã xóa tài khoản');
              refresh();
            })
          );

          const backupBtn = body.querySelector('#btn-sec-backup');
          if (backupBtn) {
            backupBtn.addEventListener('click', () => {
              const ctx = Sec.getCurrentContext();
              const payload = {
                app: 'ZeraSalon',
                version: 1,
                salonCode: ctx?.tenant?.salonCode || 'salon',
                exportedAt: new Date().toISOString(),
                data: state,
              };
              const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
              const url = URL.createObjectURL(blob);
              const a = document.createElement('a');
              a.href = url;
              a.download = `zerasalon-backup-${ctx?.tenant?.salonCode || 'salon'}-${todayISO()}.zerabak.json`;
              a.click();
              URL.revokeObjectURL(url);
              Sec.logAudit('Tải file sao lưu dữ liệu (.zerabak.json)');
              showToast('Đã tải file sao lưu an toàn!');
            });
          }

          const restoreInput = body.querySelector('#f-sec-restore');
          if (restoreInput) {
            restoreInput.addEventListener('change', (e) => {
              const file = e.target.files?.[0];
              if (!file) return;
              const reader = new FileReader();
              reader.onload = () => {
                try {
                  const parsed = JSON.parse(reader.result);
                  const restored = parsed?.data || parsed;
                  if (!restored || !Array.isArray(restored.services) || !Array.isArray(restored.appointments)) {
                    showToast('File sao lưu không hợp lệ!', 'error');
                    return;
                  }
                  if (!confirm('Khôi phục dữ liệu từ file sao lưu này? Dữ liệu hiện tại của salon sẽ được thay thế.')) return;
                  state = restored;
                  saveState();
                  Sec.logAudit(`Khôi phục dữ liệu từ file "${file.name}"`);
                  closeModal();
                  bootTenantWorkspace();
                  showToast('Khôi phục dữ liệu thành công!');
                } catch (_) {
                  showToast('Không thể đọc file sao lưu!', 'error');
                }
              };
              reader.readAsText(file);
            });
          }
        };

        bind();
      },
    });
  }

  // Tự động khóa màn hình nếu không có thao tác trong thời gian cấu hình
  let lastActivityAt = Date.now();
  ['mousemove', 'keydown', 'click', 'touchstart'].forEach((evt) => {
    document.addEventListener(evt, () => { lastActivityAt = Date.now(); }, { passive: true });
  });
  setInterval(() => {
    if (!Sec) return;
    const ctx = Sec.getCurrentContext();
    if (!ctx || ctx.sess.locked) return;
    const mins = Number(ctx.tenant.autoLockMinutes) || 0;
    if (mins > 0 && Date.now() - lastActivityAt > mins * 60 * 1000) {
      Sec.lockScreen();
      renderAuthGate();
    }
  }, 30000);

  function bootTenantWorkspace() {
    state = loadState();
    ui.activeDraftId = null;
    ui.staffTab = 'list';
    ui.apptStaff = 'all';
    ui.reviewStaff = 'all';
    ui.posCustQuery = '';
    ui.posCustOpen = false;
    const firstDraft = ensurePosDrafts();
    syncDraftToUI(firstDraft);
    document.getElementById('sidebar-salon-name').textContent = state.settings.salonName || 'ZeraSalon';
    renderUserSessionBox();
    renderAuthGate();
    updateBadges();
    navigate('dashboard');

    // Kéo bản dữ liệu mới nhất từ Supabase Cloud (nếu đã kết nối) để đồng bộ đa thiết bị
    const ctx = Sec ? Sec.getCurrentContext() : null;
    if (ctx && window.ZeraCloud && window.ZeraCloud.isEnabled()) {
      window.ZeraCloud.fetchSalonState(ctx.tenant.id)
        .then((cloudData) => {
          if (cloudData && Array.isArray(cloudData.services)) {
            localStorage.setItem(getActiveStorageKey(), JSON.stringify(cloudData));
            state = loadState();
            const d = ensurePosDrafts();
            syncDraftToUI(d);
            document.getElementById('sidebar-salon-name').textContent = state.settings.salonName || 'ZeraSalon';
            updateBadges();
            renderCurrentView();
          }
        })
        .catch(() => {});
    }
  }

  // Đồng bộ tự động theo thời gian thực khi mở nhiều tab trình duyệt cùng lúc
  window.addEventListener('storage', (e) => {
    if (!e.key) return;
    if (e.key === getActiveStorageKey()) {
      state = loadState();
      const activeDraft = ensurePosDrafts();
      syncDraftToUI(activeDraft);
      updateBadges();
      renderCurrentView();
    } else if (e.key.startsWith('zerasalon_manager_session') || e.key.startsWith('zerasalon_tenants_registry')) {
      const ctx = Sec ? Sec.getCurrentContext() : null;
      if (!ctx || ctx.sess.locked) {
        renderAuthGate();
      } else if (Sec && Sec.isStaffPortalRole(ctx.user.role)) {
        Sec.logout();
        renderAuthGate('login');
      } else {
        renderUserSessionBox();
      }
    }
  });

  // ===== Tự động thêm dấu phẩy khi nhập số tiền =====
  document.addEventListener('input', (e) => {
    const el = e.target;
    if (!el || !el.classList || !el.classList.contains('money-input')) return;
    const raw = el.value;
    const cursorFromEnd = raw.length - (el.selectionStart ?? raw.length);
    const digits = raw.replace(/[^\d]/g, '');
    const formatted = digits ? Number(digits).toLocaleString('en-US') : '';
    if (raw !== formatted) {
      el.value = formatted;
      const newPos = Math.max(0, formatted.length - cursorFromEnd);
      try { el.setSelectionRange(newPos, newPos); } catch (_) {}
    }
  });

  // ===== Khởi động =====
  async function init() {
    const now = new Date();
    const dateText = now.toLocaleDateString('vi-VN', { weekday: 'long', day: '2-digit', month: '2-digit', year: 'numeric' });
    document.getElementById('sidebar-date').textContent = dateText.charAt(0).toUpperCase() + dateText.slice(1);
    if (Sec) {
      await Sec.ensureDefaultTenant();
      const ctx = Sec.getCurrentContext();
      if (!ctx) {
        renderAuthGate('login');
        return;
      }
      if (Sec.isStaffPortalRole(ctx.user.role)) {
        Sec.logout();
        renderAuthGate('login');
        return;
      }
      if (ctx.sess.locked) {
        state = loadState();
        renderUserSessionBox();
        renderAuthGate();
        return;
      }
    }
    bootTenantWorkspace();
  }

  init();
})();
