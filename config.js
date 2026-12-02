const APP_CONFIG = {
  // 1. Tệp Excel tổng hợp sản phẩm NCKH
  FILE_EXCEL_CANDIDATES: ['Tonghopsanpham_26_27.xlsx', 'Tonghopsanpham_26_27.xls'],

  // 2. Tệp Excel danh sách nhân sự DNTU (Cột: MSNS, Họ và Tên, Đơn vị)
  FILE_STAFF_CANDIDATES: ['Danhsachnhansu_DNTU.xlsx', 'Danhsachnhansu_DNTU.xls'],

  // 3. Cấu hình MoMo, Zalo QTV/Admin & Mã mở khóa tải tệp CSV
  MOMO_PHONE: '0372251694',
  ZALO_PHONE: '0372251694',
  MOMO_QR_IMAGE: 'momo_qr.jpg',
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIPDNTU'],

  // 4. Thời gian tự động bật pop-up gợi ý ủng hộ (giây) — 60 giây = 1 phút
  AUTO_POPUP_SECONDS: 60,

  // 5. Link Web App Google Apps Script ghi nhật ký truy cập & lượt tải
  LOG_WEBHOOK_URL: '',

  // 6. Danh sách 7 Khoa chuẩn của trường
  FACULTIES: [
    'Khoa Kỹ thuật',
    'Khoa Kinh tế',
    'Khoa Khoa học cơ bản',
    'Khoa Ngoại ngữ',
    'Khoa Truyền thông - Thiết kế',
    'Khoa Công nghệ',
    'Khoa Công nghệ thông tin'
  ]
};
