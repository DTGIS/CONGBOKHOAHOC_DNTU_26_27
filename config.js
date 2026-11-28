const APP_CONFIG = {
  // 1. Tên 2 tệp Excel dữ liệu đặt cùng thư mục gốc
  FILE_ISI_CANDIDATES: ['ISI_SCOPUS_26_27.xlsx', 'ISI_SCOPUS_26_27.xls'],
  FILE_NON_ISI_CANDIDATES: ['NON_ISI_SCOPUS_26_27.xlsx', 'NON_ISI_SCOPUS_26_27.xls'],

  // 2. Cấu hình MoMo, Zalo & Mã mở khóa tải tệp CSV
  MOMO_PHONE: '0372251694',
  ZALO_PHONE: '0372251694',
  MOMO_QR_IMAGE: 'momo_qr.jpg', // Đổi thành 'momo_qr.png' nếu ảnh của bạn đuôi .png
  DONATE_AMOUNT: 20000,
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIP20K'],

  // 3. Link Web App Google Apps Script ghi nhật ký lượt tải (để trống '' nếu chưa dùng)
  LOG_WEBHOOK_URL: '',

  // 4. Danh sách 7 Khoa chuẩn của trường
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
