const APP_CONFIG = {
  // 1. Tên duy nhất 1 tệp Excel tổng hợp đặt cùng thư mục gốc
  FILE_EXCEL_CANDIDATES: ['Tonghopsanpham_26_27.xlsx', 'Tonghopsanpham_26_27.xls'],

  // 2. Cấu hình MoMo (tùy tâm), Zalo QTV & Mã mở khóa tải tệp CSV
  MOMO_PHONE: '0372251694',
  ZALO_PHONE: '0372251694',
  MOMO_QR_IMAGE: 'momo_qr.jpg',
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIPDNTU'],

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
