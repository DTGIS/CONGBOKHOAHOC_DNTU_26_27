const APP_CONFIG = {
  // 1. Tệp Excel tổng hợp đặt cùng thư mục gốc
  FILE_EXCEL_CANDIDATES: ['Tonghopsanpham_26_27.xlsx', 'Tonghopsanpham_26_27.xls'],

  // 2. Cấu hình MoMo, Zalo QTV & Mã mở khóa tải tệp CSV
  MOMO_PHONE: '0372251694',
  ZALO_PHONE: '0372251694',
  MOMO_QR_IMAGE: 'momo_qr.jpg',
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIPDNTU'],

  // 3. Thời gian tự động bật pop-up gợi ý ủng hộ (giây) — 180 giây = 3 phút
  AUTO_POPUP_SECONDS: 180,

  // 4. Link Web App Google Apps Script ghi nhật ký lượt tải (để trống '' nếu chưa dùng)
  LOG_WEBHOOK_URL: '',

  // 5. Danh sách 7 Khoa chuẩn của trường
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
