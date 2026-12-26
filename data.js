// Dữ liệu mẫu 100% tiếng Việt cho nền tảng quản lý salon ZeraSalon

(function () {
  function isoDateOffset(daysOffset) {
    const d = new Date();
    d.setDate(d.getDate() + daysOffset);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  window.SALON_STORAGE_KEY = 'zerasalon_vn_state_v1';

  window.SERVICE_CATEGORIES = [
    'Cắt & Tạo kiểu',
    'Nhuộm & Tẩy',
    'Uốn & Duỗi',
    'Phục hồi & Hấp',
    'Gội & Massage',
  ];

  window.PRODUCT_CATEGORIES = [
    'Hàng vào',
    'Hàng ra',
    'Thuốc nhuộm',
    'Uốn ép',
    'Dầu gội & Xả',
    'Hấp dầu & Mặt nạ',
    'Tinh dầu dưỡng',
    'Tạo kiểu tóc',
  ];

  window.PRODUCT_UNITS = [
    {
      group: 'Bao bì & Đóng gói',
      items: ['Chai', 'Lọ', 'Tuýp', 'Hũ', 'Hộp', 'Bộ', 'Cặp', 'Combo', 'Set', 'Túi', 'Gói', 'Bịch', 'Can', 'Bình', 'Thùng', 'Lốc', 'Ống', 'Viên'],
    },
    {
      group: 'Định lượng & Pha chế',
      items: ['ml', 'Lít', 'gram', 'kg', 'Chén', 'Lần dùng', 'Lượt pha', 'Giọt'],
    },
    {
      group: 'Vật tư & Dụng cụ salon',
      items: ['Cái', 'Chiếc', 'Cây', 'Đôi', 'Cuộn', 'Tờ', 'Miếng', 'Khăn', 'Bó', 'Vỉ', 'Hộp (100 cái)', 'Hộp (50 cái)'],
    },
  ];

  window.STATUS_LABELS = {
    pending: 'Chờ xác nhận',
    confirmed: 'Đã xác nhận',
    in_progress: 'Đang phục vụ',
    completed: 'Hoàn thành',
    cancelled: 'Đã hủy',
  };

  window.PAYMENT_LABELS = {
    cash: 'Tiền mặt',
    transfer: 'Chuyển khoản',
    card: 'Quẹt thẻ',
    card_balance: 'Trừ thẻ TV',
  };

  window.CUSTOMER_EVAL_TAGS = [
    { label: 'Đúng giờ', tone: 'good' },
    { label: 'Dễ tính', tone: 'good' },
    { label: 'Khách thân thiết', tone: 'good' },
    { label: 'Thích yên tĩnh', tone: 'normal' },
    { label: 'Kỹ tính', tone: 'warn' },
    { label: 'Tóc nhạy cảm', tone: 'warn' },
    { label: 'Hay trễ/hủy lịch', tone: 'warn' },
  ];

  window.REVIEW_TAGS = [
    'Tư vấn có tâm',
    'Làm tóc rất ưng ý',
    'Gội massage thư giãn',
    'Không gian sạch đẹp',
    'Lễ tân thân thiện',
    'Chờ hơi lâu',
    'Cần cải thiện',
  ];

  window.buildSeedData = function buildSeedData() {
    const today = isoDateOffset(0);
    const tomorrow = isoDateOffset(1);

    const services = [
      { id: 'sv1', name: 'Cắt tóc nữ thiết kế', category: 'Cắt & Tạo kiểu', price: 220000, duration: 45, active: true },
      { id: 'sv2', name: 'Cắt tóc nam chuẩn salon', category: 'Cắt & Tạo kiểu', price: 150000, duration: 30, active: true },
      { id: 'sv3', name: 'Gội đầu dưỡng sinh thảo dược', category: 'Gội & Massage', price: 250000, duration: 60, active: true },
      { id: 'sv4', name: 'Sấy tạo kiểu dự tiệc', category: 'Cắt & Tạo kiểu', price: 180000, duration: 35, active: true },
      { id: 'sv5', name: 'Nhuộm thời trang cao cấp', category: 'Nhuộm & Tẩy', price: 950000, duration: 120, active: true },
      { id: 'sv6', name: 'Balayage / Highlight nghệ thuật', category: 'Nhuộm & Tẩy', price: 1650000, duration: 180, active: true },
      { id: 'sv7', name: 'Uốn sóng lơi Hàn Quốc', category: 'Uốn & Duỗi', price: 1200000, duration: 150, active: true },
      { id: 'sv8', name: 'Duỗi phồng tự nhiên keratin', category: 'Uốn & Duỗi', price: 1100000, duration: 140, active: true },
      { id: 'sv9', name: 'Phục hồi Olaplex chuyên sâu', category: 'Phục hồi & Hấp', price: 650000, duration: 60, active: true },
      { id: 'sv10', name: 'Hấp dầu collagen siêu mượt', category: 'Phục hồi & Hấp', price: 420000, duration: 45, active: true },
      { id: 'sv11', name: 'Chân mày & tẩy tế bào chết da đầu', category: 'Gội & Massage', price: 320000, duration: 45, active: true },
      { id: 'sv12', name: 'Uốn nam texture layer', category: 'Uốn & Duỗi', price: 550000, duration: 75, active: true },
    ];

    const staff = [
      { id: 'st1', name: 'Nguyễn Minh Tuấn', role: 'Nhà tạo mẫu trưởng', phone: '0901 234 567', commission: 25, baseSalary: 9000000, standardDays: 26, allowance: 800000, bankAccount: 'VCB · 0123 456 789', status: 'active' },
      { id: 'st2', name: 'Trần Thảo Vy', role: 'Thợ chính (Chuyên màu)', phone: '0902 345 678', commission: 22, baseSalary: 7500000, standardDays: 26, allowance: 600000, bankAccount: 'TCB · 1903 888 999', status: 'active' },
      { id: 'st3', name: 'Lê Hoàng Nam', role: 'Thợ chính (Uốn & Cắt)', phone: '0903 456 789', commission: 20, baseSalary: 7000000, standardDays: 26, allowance: 600000, bankAccount: 'MB · 0903 456 789', status: 'active' },
      { id: 'st4', name: 'Phạm Ngọc Hân', role: 'Chuyên viên dưỡng sinh', phone: '0904 567 890', commission: 15, baseSalary: 6000000, standardDays: 26, allowance: 500000, bankAccount: 'ACB · 2233 4455', status: 'active' },
      { id: 'st5', name: 'Đỗ Gia Bảo', role: 'Thợ phụ kỹ thuật', phone: '0905 678 901', commission: 12, baseSalary: 5000000, standardDays: 26, allowance: 400000, bankAccount: 'BIDV · 3141 000 888', status: 'leave' },
    ];

    const customers = [
      { id: 'cu1', name: 'Nguyễn Lan Anh', phone: '0912 334 556', gender: 'Nữ', notes: 'Thích tone nâu lạnh, tóc mảnh dễ khô đuôi.', totalSpent: 4850000, visits: 7, lastVisit: isoDateOffset(-2), cardBalance: 1200000, cardDiscount: 5, customerRating: 5, customerTags: ['Đúng giờ', 'Khách thân thiết', 'Tóc nhạy cảm'], serviceCards: [
        { id: 'sc1', name: 'Thẻ gội dưỡng sinh 10 tặng 2', serviceIds: ['sv3'], paidSessions: 10, bonusSessions: 2, totalSessions: 12, remainingSessions: 9, price: 2000000, pricePerSession: 166667, issuedDate: isoDateOffset(-30), expiryDate: isoDateOffset(150) },
      ] },
      { id: 'cu2', name: 'Trần Bảo Trâm', phone: '0987 112 233', gender: 'Nữ', notes: 'Dị ứng mùi nồng, ưu tiên tinh dầu bưởi.', totalSpent: 7200000, visits: 11, lastVisit: today, cardBalance: 2500000, cardDiscount: 10, customerRating: 5, customerTags: ['Đúng giờ', 'Dễ tính', 'Khách thân thiết'], serviceCards: [
        { id: 'sc2', name: 'Thẻ cắt tóc nữ 5 lần', serviceIds: ['sv1'], paidSessions: 5, bonusSessions: 0, totalSessions: 5, remainingSessions: 4, price: 950000, pricePerSession: 190000, issuedDate: isoDateOffset(-14), expiryDate: isoDateOffset(180) },
      ] },
      { id: 'cu3', name: 'Lê Quang Huy', phone: '0938 665 441', gender: 'Nam', notes: 'Cắt 2 mái tỉa nhẹ, gội mát.', totalSpent: 1350000, visits: 6, lastVisit: isoDateOffset(-5), cardBalance: 0, cardDiscount: 0, customerRating: 4, customerTags: ['Dễ tính'], serviceCards: [] },
      { id: 'cu4', name: 'Phạm Mỹ Linh', phone: '0909 778 899', gender: 'Nữ', notes: 'Đang nuôi tóc dài, hay hấp collagen mỗi tháng.', totalSpent: 2650000, visits: 4, lastVisit: isoDateOffset(-1), cardBalance: 0, cardDiscount: 0, customerRating: 5, customerTags: ['Đúng giờ', 'Thích yên tĩnh'], serviceCards: [] },
      { id: 'cu5', name: 'Võ Thanh Hà', phone: '0976 221 098', gender: 'Nữ', notes: 'Khách VIP, thường đặt khung 10:00 cuối tuần.', totalSpent: 9450000, visits: 14, lastVisit: today, cardBalance: 5000000, cardDiscount: 15, customerRating: 5, customerTags: ['Khách thân thiết', 'Kỹ tính'], serviceCards: [] },
      { id: 'cu6', name: 'Hoàng Đức Anh', phone: '0944 883 210', gender: 'Nam', notes: 'Thường mua thêm sáp vuốt tóc Matte Clay.', totalSpent: 980000, visits: 3, lastVisit: isoDateOffset(-4), cardBalance: 0, cardDiscount: 0, customerRating: 4, customerTags: ['Dễ tính'], serviceCards: [] },
      { id: 'cu7', name: 'Đặng Khánh Ly', phone: '0965 554 321', gender: 'Nữ', notes: 'Khách mới từ Instagram.', totalSpent: 420000, visits: 1, lastVisit: isoDateOffset(-3), cardBalance: 0, cardDiscount: 0, customerRating: 4, customerTags: [], serviceCards: [] },
      { id: 'cu8', name: 'Bùi Phương Thảo', phone: '0918 400 712', gender: 'Nữ', notes: 'Tóc tẩy nền 8, cần phục hồi Olaplex định kỳ.', totalSpent: 3890000, visits: 5, lastVisit: isoDateOffset(-6), cardBalance: 0, cardDiscount: 0, customerRating: 4, customerTags: ['Tóc nhạy cảm', 'Hay trễ/hủy lịch'], serviceCards: [] },
    ];

    const products = [
      { id: 'pr1', sku: 'DG-001', name: 'Dầu gội phục hồi Keratin 500ml', category: 'Dầu gội & Xả', unit: 'Chai', stock: 18, minStock: 6, importPrice: 280000, retailPrice: 490000 },
      { id: 'pr2', sku: 'HD-002', name: 'Mặt nạ ủ tóc Collagen 1000ml', category: 'Hấp dầu & Mặt nạ', unit: 'Hũ', stock: 4, minStock: 5, importPrice: 360000, retailPrice: 650000 },
      { id: 'pr3', sku: 'TD-003', name: 'Tinh dầu dưỡng Moroccan 100ml', category: 'Tinh dầu dưỡng', unit: 'Chai', stock: 11, minStock: 5, importPrice: 420000, retailPrice: 780000 },
      { id: 'pr4', sku: 'TN-004', name: 'Tuýp thuốc nhuộm nâu trà sữa 7/7', category: 'Thuốc nhuộm', unit: 'Tuýp', stock: 3, minStock: 8, importPrice: 95000, retailPrice: 180000 },
      { id: 'pr5', sku: 'TK-005', name: 'Sáp vuốt tóc Matte Clay 85g', category: 'Tạo kiểu tóc', unit: 'Hộp', stock: 14, minStock: 5, importPrice: 145000, retailPrice: 280000 },
      { id: 'pr6', sku: 'DG-006', name: 'Dầu gội tím giữ màu tóc tẩy 300ml', category: 'Dầu gội & Xả', unit: 'Chai', stock: 0, minStock: 4, importPrice: 210000, retailPrice: 390000 },
      { id: 'pr7', sku: 'TN-007', name: 'Oxy trợ nhuộm 6% 1000ml', category: 'Thuốc nhuộm', unit: 'Chai', stock: 7, minStock: 4, importPrice: 110000, retailPrice: 220000 },
      { id: 'pr8', sku: 'TK-008', name: 'Xịt giữ nếp sóng lơi Sea Salt', category: 'Tạo kiểu tóc', unit: 'Chai', stock: 9, minStock: 4, importPrice: 130000, retailPrice: 260000 },
      { id: 'pr9', sku: 'UE-009', name: 'Bộ thuốc uốn lạnh Keratin số 1 & 2', category: 'Uốn ép', unit: 'Bộ', stock: 6, minStock: 4, importPrice: 240000, retailPrice: 450000 },
      { id: 'pr10', sku: 'HV-010', name: 'Khăn choàng cắt tóc dùng 1 lần', category: 'Hàng vào', unit: 'Gói', stock: 12, minStock: 5, importPrice: 65000, retailPrice: 120000 },
      { id: 'pr11', sku: 'HR-011', name: 'Bộ dầu gội xả mini mang về', category: 'Hàng ra', unit: 'Bộ', stock: 10, minStock: 4, importPrice: 180000, retailPrice: 320000 },
    ];

    const appointments = [
      { id: 'ap1', customerId: 'cu2', customerName: 'Trần Bảo Trâm', phone: '0987 112 233', staffId: 'st1', serviceIds: ['sv1', 'sv10'], date: today, time: '09:00', status: 'completed', notes: 'Khách quen, làm nhẹ nhàng' },
      { id: 'ap2', customerId: 'cu5', customerName: 'Võ Thanh Hà', phone: '0976 221 098', staffId: 'st2', serviceIds: ['sv5', 'sv9'], date: today, time: '10:00', status: 'in_progress', notes: 'Nhuộm nâu rêu + phục hồi' },
      { id: 'ap3', customerId: 'cu1', customerName: 'Nguyễn Lan Anh', phone: '0912 334 556', staffId: 'st3', serviceIds: ['sv7'], date: today, time: '11:00', status: 'confirmed', notes: 'Uốn sóng lơi ngang lưng' },
      { id: 'ap4', customerId: 'cu3', customerName: 'Lê Quang Huy', phone: '0938 665 441', staffId: 'st4', serviceIds: ['sv3'], date: today, time: '13:30', status: 'confirmed', notes: 'Gội dưỡng sinh 60 phút' },
      { id: 'ap5', customerId: 'cu4', customerName: 'Phạm Mỹ Linh', phone: '0909 778 899', staffId: 'st1', serviceIds: ['sv1', 'sv4'], date: today, time: '15:00', status: 'pending', notes: 'Cắt tỉa layer, sấy cụp' },
      { id: 'ap6', customerId: 'cu6', customerName: 'Hoàng Đức Anh', phone: '0944 883 210', staffId: 'st3', serviceIds: ['sv2'], date: today, time: '16:30', status: 'pending', notes: 'Khách hẹn qua điện thoại' },
      { id: 'ap7', customerId: 'cu8', customerName: 'Bùi Phương Thảo', phone: '0918 400 712', staffId: 'st2', serviceIds: ['sv6', 'sv9'], date: tomorrow, time: '10:00', status: 'confirmed', notes: 'Balayage sáng tự nhiên' },
      { id: 'ap8', customerId: 'cu7', customerName: 'Đặng Khánh Ly', phone: '0965 554 321', staffId: 'st4', serviceIds: ['sv11'], date: tomorrow, time: '14:00', status: 'pending', notes: 'Tư vấn da đầu dầu' },
    ];

    const invoices = [
      {
        id: 'HD-1001',
        date: isoDateOffset(-6),
        time: '11:20',
        customerId: 'cu8',
        customerName: 'Bùi Phương Thảo',
        staffId: 'st2',
        paymentMethod: 'transfer',
        discountType: 'percent',
        discountValue: 5,
        subtotal: 2300000,
        discountAmount: 115000,
        total: 2185000,
        notes: '',
        items: [
          { type: 'service', id: 'sv6', name: 'Balayage / Highlight nghệ thuật', category: 'Nhuộm & Tẩy', price: 1650000, qty: 1 },
          { type: 'service', id: 'sv9', name: 'Phục hồi Olaplex chuyên sâu', category: 'Phục hồi & Hấp', price: 650000, qty: 1 },
        ],
      },
      {
        id: 'HD-1002',
        date: isoDateOffset(-5),
        time: '16:05',
        customerId: 'cu3',
        customerName: 'Lê Quang Huy',
        staffId: 'st3',
        paymentMethod: 'cash',
        discountType: 'amount',
        discountValue: 0,
        subtotal: 400000,
        discountAmount: 0,
        total: 400000,
        notes: '',
        items: [
          { type: 'service', id: 'sv2', name: 'Cắt tóc nam chuẩn salon', category: 'Cắt & Tạo kiểu', price: 150000, qty: 1 },
          { type: 'service', id: 'sv3', name: 'Gội đầu dưỡng sinh thảo dược', category: 'Gội & Massage', price: 250000, qty: 1 },
        ],
      },
      {
        id: 'HD-1003',
        date: isoDateOffset(-4),
        time: '14:40',
        customerId: 'cu6',
        customerName: 'Hoàng Đức Anh',
        staffId: 'st1',
        paymentMethod: 'card',
        discountType: 'amount',
        discountValue: 0,
        subtotal: 980000,
        discountAmount: 0,
        total: 980000,
        notes: '',
        items: [
          { type: 'service', id: 'sv2', name: 'Cắt tóc nam chuẩn salon', category: 'Cắt & Tạo kiểu', price: 150000, qty: 1 },
          { type: 'service', id: 'sv12', name: 'Uốn nam texture layer', category: 'Uốn & Duỗi', price: 550000, qty: 1 },
          { type: 'product', id: 'pr5', name: 'Sáp vuốt tóc Matte Clay 85g', category: 'Tạo kiểu tóc', price: 280000, qty: 1 },
        ],
      },
      {
        id: 'HD-1004',
        date: isoDateOffset(-3),
        time: '10:30',
        customerId: 'cu7',
        customerName: 'Đặng Khánh Ly',
        staffId: 'st4',
        paymentMethod: 'transfer',
        discountType: 'amount',
        discountValue: 0,
        subtotal: 420000,
        discountAmount: 0,
        total: 420000,
        notes: '',
        items: [
          { type: 'service', id: 'sv10', name: 'Hấp dầu collagen siêu mượt', category: 'Phục hồi & Hấp', price: 420000, qty: 1 },
        ],
      },
      {
        id: 'HD-1005',
        date: isoDateOffset(-2),
        time: '15:15',
        customerId: 'cu1',
        customerName: 'Nguyễn Lan Anh',
        staffId: 'st2',
        paymentMethod: 'transfer',
        discountType: 'amount',
        discountValue: 100000,
        subtotal: 1950000,
        discountAmount: 100000,
        total: 1850000,
        notes: 'Ưu đãi khách hàng thân thiết',
        items: [
          { type: 'service', id: 'sv5', name: 'Nhuộm thời trang cao cấp', category: 'Nhuộm & Tẩy', price: 950000, qty: 1 },
          { type: 'service', id: 'sv1', name: 'Cắt tóc nữ thiết kế', category: 'Cắt & Tạo kiểu', price: 220000, qty: 1 },
          { type: 'product', id: 'pr3', name: 'Tinh dầu dưỡng Moroccan 100ml', category: 'Tinh dầu dưỡng', price: 780000, qty: 1 },
        ],
      },
      {
        id: 'HD-1006',
        date: isoDateOffset(-1),
        time: '17:00',
        customerId: 'cu4',
        customerName: 'Phạm Mỹ Linh',
        staffId: 'st3',
        paymentMethod: 'card',
        discountType: 'percent',
        discountValue: 0,
        subtotal: 1620000,
        discountAmount: 0,
        total: 1620000,
        notes: '',
        items: [
          { type: 'service', id: 'sv7', name: 'Uốn sóng lơi Hàn Quốc', category: 'Uốn & Duỗi', price: 1200000, qty: 1 },
          { type: 'service', id: 'sv10', name: 'Hấp dầu collagen siêu mượt', category: 'Phục hồi & Hấp', price: 420000, qty: 1 },
        ],
      },
      {
        id: 'HD-1007',
        date: today,
        time: '10:15',
        customerId: 'cu2',
        customerName: 'Trần Bảo Trâm',
        staffId: 'st1',
        paymentMethod: 'transfer',
        discountType: 'amount',
        discountValue: 0,
        subtotal: 1130000,
        discountAmount: 0,
        total: 1130000,
        notes: 'Cảm ơn quý khách!',
        items: [
          { type: 'service', id: 'sv1', name: 'Cắt tóc nữ thiết kế', category: 'Cắt & Tạo kiểu', price: 220000, qty: 1 },
          { type: 'service', id: 'sv10', name: 'Hấp dầu collagen siêu mượt', category: 'Phục hồi & Hấp', price: 420000, qty: 1 },
          { type: 'product', id: 'pr1', name: 'Dầu gội phục hồi Keratin 500ml', category: 'Dầu gội & Xả', price: 490000, qty: 1 },
        ],
      },
    ];

    const reviews = [
      { id: 'rv1', date: today, time: '10:30', invoiceId: 'HD-1007', customerId: 'cu2', customerName: 'Trần Bảo Trâm', staffId: 'st1', salonRating: 5, staffRating: 5, tags: ['Tư vấn có tâm', 'Làm tóc rất ưng ý', 'Không gian sạch đẹp'], comment: 'Anh Tuấn cắt layer siêu nhẹ và tự nhiên, hấp collagen xong tóc mềm mượt lắm!' },
      { id: 'rv2', date: isoDateOffset(-1), time: '17:20', invoiceId: 'HD-1006', customerId: 'cu4', customerName: 'Phạm Mỹ Linh', staffId: 'st3', salonRating: 5, staffRating: 5, tags: ['Làm tóc rất ưng ý', 'Lễ tân thân thiện'], comment: 'Uốn sóng lơi giữ nếp đẹp, không bị khô xơ. Sẽ quay lại!' },
      { id: 'rv3', date: isoDateOffset(-2), time: '15:40', invoiceId: 'HD-1005', customerId: 'cu1', customerName: 'Nguyễn Lan Anh', staffId: 'st2', salonRating: 5, staffRating: 5, tags: ['Tư vấn có tâm', 'Làm tóc rất ưng ý'], comment: 'Chị Vy pha màu nâu lạnh đúng ý luôn, không bị ám đỏ.' },
      { id: 'rv4', date: isoDateOffset(-3), time: '10:50', invoiceId: 'HD-1004', customerId: 'cu7', customerName: 'Đặng Khánh Ly', staffId: 'st4', salonRating: 4, staffRating: 5, tags: ['Gội massage thư giãn', 'Chờ hơi lâu'], comment: 'Bạn Hân gội đầu massage cực thích, cuối tuần hơi đông nên chờ khoảng 10 phút.' },
      { id: 'rv5', date: isoDateOffset(-6), time: '11:45', invoiceId: 'HD-1001', customerId: 'cu8', customerName: 'Bùi Phương Thảo', staffId: 'st2', salonRating: 5, staffRating: 5, tags: ['Tư vấn có tâm', 'Không gian sạch đẹp'], comment: 'Tẩy Balayage kèm Olaplex nên tóc vẫn bóng khỏe.' },
    ];

    return {
      settings: {
        salonName: 'ZeraSalon',
        address: '128 Nguyễn Huệ, Quận 1, TP. Hồ Chí Minh',
        phone: '028 3822 9988',
        bankInfo: 'Vietcombank · 0071 0012 34567 · ZERA SALON',
        receiptFooter: 'Cảm ơn quý khách đã tin chọn ZeraSalon. Hẹn gặp lại!',
      },
      services,
      staff,
      customers,
      productCategories: [...window.PRODUCT_CATEGORIES],
      products,
      appointments,
      invoices,
      reviews,
      payroll: {},
      nextInvoiceSeq: 1008,
    };
  };

  // Dữ liệu TRẮNG SẠCH hoàn toàn dành cho Chủ Salon mới đăng ký
  window.buildEmptySalonData = function buildEmptySalonData(salonName, phone) {
    const cleanName = (salonName || 'ZeraSalon').trim();
    return {
      settings: {
        salonName: cleanName,
        address: '',
        phone: (phone || '').trim(),
        bankInfo: '',
        receiptFooter: `Cảm ơn quý khách đã tin chọn ${cleanName}. Hẹn gặp lại!`,
      },
      services: [],
      staff: [],
      customers: [],
      productCategories: [...window.PRODUCT_CATEGORIES],
      products: [],
      appointments: [],
      invoices: [],
      reviews: [],
      payroll: {},
      posDrafts: [],
      posDraftSeq: 1,
      nextInvoiceSeq: 1001,
    };
  };
})();
