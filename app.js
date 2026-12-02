const SAFE_CONFIG = (typeof APP_CONFIG !== 'undefined') ? APP_CONFIG : {
  FILE_EXCEL_CANDIDATES: ['Tonghopsanpham_26_27.xlsx', 'Tonghopsanpham_26_27.xls'],
  FILE_STAFF_CANDIDATES: ['Danhsachnhansu_DNTU.xlsx', 'Danhsachnhansu_DNTU.xls'],
  MOMO_PHONE: '0372251694',
  ZALO_PHONE: '0372251694',
  MOMO_QR_IMAGE: 'momo_qr.jpg',
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIPDNTU'],
  AUTO_POPUP_SECONDS: 60,
  LOG_WEBHOOK_URL: '',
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

const PALETTE_MULTI = [
  '#1e3a8a', '#0d9488', '#059669', '#d97706',
  '#7c3aed', '#e11d48', '#0284c7', '#4f46e5',
  '#15803d', '#b45309', '#be123c', '#475569'
];

const BADGE_THEMES = [
  'bg-blue-100 text-blue-900',
  'bg-teal-100 text-teal-900',
  'bg-emerald-100 text-emerald-900',
  'bg-amber-100 text-amber-900',
  'bg-purple-100 text-purple-900',
  'bg-rose-100 text-rose-900',
  'bg-sky-100 text-sky-900',
  'bg-indigo-100 text-indigo-900'
];

let rawRecords = [];
let staffDirectory = [];
let currentAuthenticatedUser = null;

let dynamicCategoryList = [];
let categoryColorMap = {};
let categoryBadgeMap = {};

let currentPersonalBaseRecords = [];
let currentPersonalFilteredRecords = [];
let currentPersonalFilename = 'HoSo_CaNhan';
let currentPersonalTransferTag = 'NCKH Ca nhan';

let currentUnitBaseRecords = [];
let currentUnitFilteredRecords = [];
let currentUnitFilename = 'ThongKe_DonVi';
let currentUnitTransferTag = 'NCKH Don vi';

let currentAllFilteredRecords = [];
let currentLoai2FilteredRecords = [];
let currentFundingFilteredRecords = [];
let selectedUnit = null;
let charts = {};
let pendingCsvDownload = null;

function removeAccents(str) {
  return String(str || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D');
}

function normText(str) {
  return removeAccents(str).toLowerCase().replace(/[-–—]/g, ' ').replace(/\r?\n|\r/g, ' ').replace(/\s+/g, ' ').trim();
}

function cleanPersonName(str) {
  return normText(str).replace(/^(pgs\.?\s*ts\.?|gs\.?\s*ts\.?|ts\.?|ths\.?|cn\.?|ks\.?|bs\.?)\s+/i, '').trim();
}

function formatExcelDate(val) {
  if (val === undefined || val === null || val === '') return '';
  if (val instanceof Date && !isNaN(val)) {
    return `${String(val.getDate()).padStart(2, '0')}/${String(val.getMonth() + 1).padStart(2, '0')}/${val.getFullYear()}`;
  }
  const str = String(val).trim();
  if (/^\d{5}(\.\d+)?$/.test(str)) {
    const serial = Math.floor(parseFloat(str));
    if (serial > 36500 && serial < 60000) {
      const dt = new Date((serial - 25569) * 86400 * 1000);
      return `${String(dt.getUTCDate()).padStart(2, '0')}/${String(dt.getUTCMonth() + 1).padStart(2, '0')}/${dt.getUTCFullYear()}`;
    }
  }
  return str;
}

function classifyUnit(rawUnit) {
  const raw = String(rawUnit || '').trim();
  if (!raw) return { unitType: 'UNASSIGNED', unitName: 'Chưa phân đơn vị' };
  const n = normText(raw);
  if (n.includes('nhom nghien cuu') || /\bnnc\b/.test(n)) return { unitType: 'NNC', unitName: raw };
  const nWithoutKhoa = n.replace(/^khoa\s+/, '');
  const sortedFacs = [...SAFE_CONFIG.FACULTIES].sort((a, b) => b.length - a.length);
  for (const f of sortedFacs) {
    const coreFac = normText(f).replace(/^khoa\s+/, '');
    if (nWithoutKhoa === coreFac || nWithoutKhoa.includes(coreFac)) return { unitType: 'FACULTY', unitName: f };
  }
  if (/^khoa\s+/.test(n)) return { unitType: 'FACULTY', unitName: raw };
  return { unitType: 'OTHER_UNIT', unitName: raw };
}

function getField(row, candidates) {
  const keys = Object.keys(row);
  for (const cand of candidates) {
    const normCand = normText(cand);
    const foundKey = keys.find(k => normText(k) === normCand);
    if (foundKey && row[foundKey] !== undefined && row[foundKey] !== null && String(row[foundKey]).trim() !== '') {
      return row[foundKey];
    }
  }
  return '';
}

function parseNumber(val) {
  if (val === undefined || val === null || val === '') return 0;
  const num = parseFloat(String(val).replace(/[^\d.,-]/g, '').replace(',', '.'));
  return isNaN(num) ? 0 : num;
}

function parseMoney(val) {
  if (val === undefined || val === null || val === '') return 0;
  const digitsOnly = String(val).trim().replace(/[^\d]/g, '');
  if (!digitsOnly) return 0;
  const num = parseInt(digitsOnly, 10);
  return isNaN(num) ? 0 : num;
}

function formatMoney(num) {
  return (!num || num === 0) ? '0 đ' : num.toLocaleString('vi-VN') + ' đ';
}

function formatHours(num) {
  if (!num) return '0';
  return Number.isInteger(num) ? num.toLocaleString('vi-VN') : num.toLocaleString('vi-VN', { maximumFractionDigits: 2 });
}

function isAcceptedStatus(statusStr) {
  const s = normText(statusStr);
  return s.includes('da nghiem thu') || s === 'hoan thanh' || s === 'dat';
}

function hasFundingEntry(r) {
  if (r.payment > 0) return true;
  const raw = normText(r.paymentRaw);
  return raw !== '' && !['0', '-', 'khong', 'k', 'n a', 'na'].includes(raw);
}

function calcFundingBreakdown(records) {
  let totalMoney = 0, accMoney = 0, accPaidCnt = 0, accRegCnt = 0;
  let pendMoney = 0, pendPaidCnt = 0, pendRegCnt = 0;

  records.forEach(r => {
    totalMoney += r.payment;
    const isAcc = isAcceptedStatus(r.status);
    if (isAcc) {
      accMoney += r.payment;
      if (r.payment > 0) accPaidCnt++;
      else if (hasFundingEntry(r)) accRegCnt++;
    } else {
      pendMoney += r.payment;
      if (r.payment > 0) pendPaidCnt++;
      else if (hasFundingEntry(r)) pendRegCnt++;
    }
  });

  const accText = `Đã NT: ${formatMoney(accMoney)} (${accPaidCnt} SP${accRegCnt > 0 ? ` • ${accRegCnt} ĐK` : ''})`;
  const pendText = `Chưa NT: ${formatMoney(pendMoney)} (${pendPaidCnt} SP${pendRegCnt > 0 ? ` • ${pendRegCnt} ĐK` : ''})`;
  return { totalMoney, accText, pendText };
}

function hasAwardEntry(r) {
  if (r.sheetMode !== 'LOAI2') return false;
  const aw = normText(r.award);
  return aw !== '' && !['khong', 'k', '-', '0', 'n a', 'na'].includes(aw);
}

function hasSdgEntry(r) {
  if (r.sheetMode !== 'ISI' && r.sheetMode !== 'SCOPUS') return false;
  const s = normText(r.sdg);
  return s !== '' && !['khong', 'k', '-', '0', 'n a', 'na'].includes(s);
}

function formatDoiCell(doiVal) {
  const raw = String(doiVal || '').trim();
  if (!raw) return '-';
  const href = /^https?:\/\//i.test(raw) ? raw : `https://doi.org/${raw.replace(/^doi:\s*/i, '')}`;
  return `<a href="${href}" target="_blank" rel="noopener noreferrer" class="text-blue-700 hover:underline font-mono text-[11px] break-all">${raw}</a>`;
}

function sheetToCleanObjects(sheet) {
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
  if (!matrix || matrix.length === 0) return [];
  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(matrix.length, 15); i++) {
    const rowNorm = matrix[i].map(cell => normText(cell));
    if (rowNorm.some(c => c.includes('ten bai') || c.includes('ho va ten') || c.includes('tac gia') || c === 'msns' || c === 'stt')) {
      headerRowIdx = i;
      break;
    }
  }
  const headers = matrix[headerRowIdx].map((h, idx) => String(h || '').trim() || `COL_${idx}`);
  const objects = [];
  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const rowArr = matrix[r];
    if (!rowArr || rowArr.every(v => String(v || '').trim() === '')) continue;
    const obj = {};
    headers.forEach((h, idx) => { obj[h] = rowArr[idx] !== undefined ? rowArr[idx] : ''; });
    objects.push(obj);
  }
  return objects;
}

function detectSheetMode(sheetName) {
  const n = normText(sheetName);
  if (n.includes('scopus') && !n.includes('isi')) return 'SCOPUS';
  if (n.includes('isi') || n.includes('wos')) return 'ISI';
  if (n.includes('loai 2') || n.includes('loai2') || n.includes('hoi thao') || n.includes('giai thuong')) return 'LOAI2';
  return 'LOAI1_KHAC';
}

function normalizeCategoryLabel(sheetMode, sheetLabel, rawTypeOrRank) {
  const cleanVal = String(rawTypeOrRank || '').replace(/\s+/g, ' ').trim();
  if (sheetMode === 'ISI') return 'Quốc tế (ISI)';
  if (sheetMode === 'SCOPUS') return 'Quốc tế (Scopus)';
  if (cleanVal) return cleanVal;
  return sheetLabel || 'Sản phẩm khác';
}

const UNIT_FIELD_CANDIDATES = ['Đơn vị', 'Đơn Vị', 'Khoa', 'Đơn vị công tác', 'Nhóm nghiên cứu', 'Phòng/Khoa'];

/* ================= CỔNG XÁC THỰC NHÂN SỰ DNTU (CHỈ KIỂM TRA MSNS + HỌ TÊN) ================= */
async function loadStaffDirectory() {
  const candidates = SAFE_CONFIG.FILE_STAFF_CANDIDATES || ['Danhsachnhansu_DNTU.xlsx', 'Danhsachnhansu_DNTU.xls'];
  const noteEl = document.getElementById('staffDatasetNote');
  for (const url of candidates) {
    try {
      const res = await fetch(`${url}?v=${Date.now()}`);
      if (res.ok) {
        const wb = XLSX.read(await res.arrayBuffer(), { type: 'array' });
        let list = [];
        wb.SheetNames.forEach(sName => {
          const rows = sheetToCleanObjects(wb.Sheets[sName]);
          rows.forEach(r => {
            const msns = String(getField(r, ['MSNS', 'Mã nhân sự', 'Ma nhan su', 'Mã NV', 'Ma NV']) || '').trim();
            const name = String(getField(r, ['Họ và Tên', 'Họ Và Tên', 'Họ tên', 'Tác giả', 'Cán bộ']) || '').trim();
            if (msns && name) list.push({ msns, name });
          });
        });
        staffDirectory = list;
        if (noteEl) noteEl.textContent = `Sẵn sàng xác thực (${list.length} cán bộ/giảng viên DNTU)`;
        return;
      }
    } catch (e) {}
  }
  if (noteEl) noteEl.textContent = 'Sẵn sàng xác thực theo dữ liệu hệ thống DNTU';
}

function findMatchedDntuStaff(inputMsns, inputName) {
  const mNorm = normText(inputMsns);
  const nClean = cleanPersonName(inputName);
  if (!mNorm || !nClean) return null;

  // 1. Kiểm tra trong file Danhsachnhansu_DNTU.xlsx (không lấy đơn vị từ bảng nhân sự)
  const inStaff = staffDirectory.find(s => normText(s.msns) === mNorm && cleanPersonName(s.name) === nClean);
  if (inStaff) return { msns: inStaff.msns, name: inStaff.name };

  // 2. Dự phòng kiểm tra trong file Tonghopsanpham_26_27.xlsx
  const inPubs = rawRecords.find(r => normText(r.msns) === mNorm && cleanPersonName(r.author) === nClean);
  if (inPubs) return { msns: inPubs.msns, name: inPubs.author };

  return null;
}

function unlockPortalForStaff(staffObj, isRestoredSession = false) {
  currentAuthenticatedUser = staffObj;
  sessionStorage.setItem('dntu_verified_staff', JSON.stringify(staffObj));

  document.getElementById('staffAuthGate').classList.add('hidden');
  document.getElementById('protectedMainContent').classList.remove('hidden');
  document.getElementById('protectedNavBar').classList.remove('hidden');

  const badge = document.getElementById('authUserBadge');
  badge.classList.remove('hidden');
  document.getElementById('authUserText').textContent = `${staffObj.name} (${staffObj.msns})`;

  const pInput = document.getElementById('personalQueryInput');
  if (pInput && rawRecords.length > 0) {
    pInput.value = `${staffObj.name} (${staffObj.msns})`;
    executePersonalSearch({ msns: staffObj.msns, author: staffObj.name });
  }

  if (!isRestoredSession && SAFE_CONFIG.LOG_WEBHOOK_URL) {
    fetch(SAFE_CONFIG.LOG_WEBHOOK_URL, {
      method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ type: 'Dang nhap DNTU', target: `${staffObj.msns} - ${staffObj.name}`, action: 'Xác thực thành công', count: 1 })
    }).catch(() => {});
  }
}

document.getElementById('staffAuthForm').addEventListener('submit', (e) => {
  e.preventDefault();
  const msnsVal = document.getElementById('authMsnsInput').value.trim();
  const nameVal = document.getElementById('authNameInput').value.trim();
  const errBox = document.getElementById('staffAuthErrorBox');
  const zaloBtn = document.getElementById('btnContactAdminZalo');
  const zaloPhone = SAFE_CONFIG.ZALO_PHONE || SAFE_CONFIG.MOMO_PHONE || '0372251694';

  zaloBtn.href = `https://zalo.me/${zaloPhone}`;

  const matched = findMatchedDntuStaff(msnsVal, nameVal);
  if (!matched) {
    errBox.classList.remove('hidden');
    if (SAFE_CONFIG.LOG_WEBHOOK_URL) {
      fetch(SAFE_CONFIG.LOG_WEBHOOK_URL, {
        method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ type: 'Truy cap ngoai DNTU', target: `${msnsVal} - ${nameVal}`, action: 'Từ chối truy cập', count: 0 })
      }).catch(() => {});
    }
    return;
  }

  errBox.classList.add('hidden');
  unlockPortalForStaff(matched, false);
});

document.getElementById('btnLogoutStaff').addEventListener('click', () => {
  sessionStorage.removeItem('dntu_verified_staff');
  currentAuthenticatedUser = null;
  document.getElementById('protectedMainContent').classList.add('hidden');
  document.getElementById('protectedNavBar').classList.add('hidden');
  document.getElementById('authUserBadge').classList.add('hidden');
  document.getElementById('staffAuthGate').classList.remove('hidden');
  document.getElementById('authMsnsInput').value = '';
  document.getElementById('authNameInput').value = '';
});

/* ================= ĐỌC DỮ LIỆU SẢN PHẨM NCKH ================= */
function mapSheetRow(row, sheetMode, sheetLabel) {
  const hoursRaw = String(getField(row, ['Số tiết NCKH', 'Số tiết', 'So tiet NCKH', 'So tiet']) || '').trim();
  const sharedHoursRaw = String(getField(row, ['Số tiết chia đồng tác giả DNTU', 'Số tiết chia ĐTG', 'So tiet chia dong tac gia DNTU']) || '').trim();
  const paymentRaw = String(getField(row, ['Tính tiền (nếu có)', 'Tính tiền', 'Tinh tien']) || '').trim();
  const { unitType, unitName } = classifyUnit(getField(row, UNIT_FIELD_CANDIDATES));

  if (sheetMode === 'LOAI2') {
    const author = String(getField(row, ['Tác giả', 'Họ và Tên', 'Họ Và Tên']) || '').trim();
    const product = String(getField(row, ['Sản phẩm', 'Tên bài', 'Tên sản phẩm']) || '').trim();
    const eventName = String(getField(row, ['Tên Cuộc thi/Hội thảo', 'Tên cuộc thi / Hội thảo', 'Tên tạp chí']) || '').trim();
    if (!author && !product && !eventName) return null;

    const rawType = String(getField(row, ['Loại', 'Loại/Hạng', 'Hạng']) || '').trim();
    const awardVal = String(getField(row, ['Giải thưởng', 'Giải thưởng (nếu có)', 'Giai thuong']) || '').trim();
    const categoryName = normalizeCategoryLabel(sheetMode, sheetLabel, rawType);

    return {
      sheetMode,
      sheetName: sheetLabel,
      categoryName,
      subRank: rawType || 'Khác',
      rawLoai2Type: rawType || 'Khác',
      stt: String(getField(row, ['STT']) || '').trim(),
      msns: String(getField(row, ['MSNS']) || '').trim(),
      author: author || 'Chưa rõ',
      unitType, unit: unitName,
      title: product || eventName || rawType || 'Sản phẩm NCKH',
      venue: eventName || '',
      doi: '',
      sdg: '',
      ifScore: '',
      role: String(getField(row, ['Vai trò']) || '').trim() || 'Chưa rõ',
      award: awardVal,
      pubTime: formatExcelDate(getField(row, ['Thời gian công bố', 'Thời gian'])),
      issn: '',
      hours: parseNumber(hoursRaw), hoursRaw,
      sharedHours: parseNumber(sharedHoursRaw), sharedHoursRaw,
      payment: parseMoney(paymentRaw), paymentRaw,
      coAuthorsDntu: String(getField(row, ['Đồng tác giả', 'Đồng tác giả DNTU']) || '').trim(),
      coAuthorsStudent: String(getField(row, ['Đồng tác giả sinh viên', 'Có tác giả sinh viên NTU']) || '').trim(),
      status: String(getField(row, ['Tình trạng']) || '').trim(),
      note: String(getField(row, ['Ghi chú']) || '').trim()
    };
  }

  const title = String(getField(row, ['Tên bài', 'Ten bai', 'Tên bài báo']) || '').trim();
  const author = String(getField(row, ['Họ và Tên', 'Họ Và Tên', 'Tác giả']) || '').trim();
  if (!title && !author) return null;

  const journal = String(getField(row, ['Tên tạp chí', 'Tên tạp chí/Hội thảo']) || '').trim();
  const rawRank = String(getField(row, ['Loại/Hạng', 'Loại', 'Hạng']) || '').trim();
  const doiVal = String(getField(row, ['DOI', 'Link DOI', 'Ma DOI']) || '').trim();
  const sdgVal = String(getField(row, ['17SDGs', '17SGDs', '17 SDGs', '17 SGDs', 'SDGs', 'SGDs']) || '').trim();
  const categoryName = normalizeCategoryLabel(sheetMode, sheetLabel, rawRank);

  return {
    sheetMode,
    sheetName: sheetLabel,
    categoryName,
    subRank: rawRank || 'Chưa phân hạng',
    rawLoai2Type: '',
    stt: String(getField(row, ['STT']) || '').trim(),
    msns: String(getField(row, ['MSNS']) || '').trim(),
    author: author || 'Chưa rõ',
    unitType, unit: unitName,
    title,
    venue: journal,
    doi: doiVal,
    sdg: sdgVal,
    ifScore: String(getField(row, ['IF']) || '').trim(),
    role: String(getField(row, ['Vai trò']) || '').trim() || 'Chưa rõ',
    award: '',
    pubTime: formatExcelDate(getField(row, ['Thời gian công bố'])),
    issn: String(getField(row, ['ISSN/ISBN', 'ISSN', 'ISBN']) || '').trim(),
    hours: parseNumber(hoursRaw), hoursRaw,
    sharedHours: parseNumber(sharedHoursRaw), sharedHoursRaw,
    payment: parseMoney(paymentRaw), paymentRaw,
    coAuthorsDntu: String(getField(row, ['Đồng tác giả DNTU', 'Đồng tác giả']) || '').trim(),
    coAuthorsStudent: String(getField(row, ['Có tác giả sinh viên NTU', 'Đồng tác giả sinh viên']) || '').trim(),
    status: String(getField(row, ['Tình trạng']) || '').trim(),
    note: String(getField(row, ['Ghi chú']) || '').trim()
  };
}

function parseSingleWorkbook(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  let results = [];
  wb.SheetNames.forEach((sheetName) => {
    const mode = detectSheetMode(sheetName);
    const rows = sheetToCleanObjects(wb.Sheets[sheetName]);
    results = results.concat(rows.map(r => mapSheetRow(r, mode, sheetName)).filter(Boolean));
  });
  return results;
}

function enrichMissingUnits(records) {
  const authorUnitMap = {};
  records.forEach(r => {
    if (r.unitType === 'FACULTY' || r.unitType === 'NNC' || r.unitType === 'OTHER_UNIT') {
      const info = { unitType: r.unitType, unit: r.unit };
      if (r.msns) authorUnitMap[normText(r.msns)] = info;
      if (r.author) authorUnitMap[cleanPersonName(r.author)] = info;
    }
  });
  records.forEach(r => {
    if (r.unitType === 'UNASSIGNED') {
      const inferred = authorUnitMap[normText(r.msns)] || authorUnitMap[cleanPersonName(r.author)];
      if (inferred) { r.unitType = inferred.unitType; r.unit = inferred.unit; }
    }
  });
}

function rebuildDynamicCategories(records) {
  const countMap = new Map();
  records.forEach(r => {
    countMap.set(r.categoryName, (countMap.get(r.categoryName) || 0) + 1);
  });
  dynamicCategoryList = [...countMap.entries()]
    .sort((a, b) => b[1] - a[1])
    .map(entry => entry[0]);

  categoryColorMap = {};
  categoryBadgeMap = {};
  dynamicCategoryList.forEach((cat, idx) => {
    categoryColorMap[cat] = PALETTE_MULTI[idx % PALETTE_MULTI.length];
    categoryBadgeMap[cat] = BADGE_THEMES[idx % BADGE_THEMES.length];
  });
}

async function loadFromRepo() {
  const statusEl = document.getElementById('loadStatus');
  for (const url of SAFE_CONFIG.FILE_EXCEL_CANDIDATES) {
    try {
      const res = await fetch(`${url}?v=${Date.now()}`);
      if (res.ok) {
        const rows = parseSingleWorkbook(await res.arrayBuffer());
        enrichMissingUnits(rows);
        rawRecords = rows;
        rebuildDynamicCategories(rows);
        statusEl.textContent = `Đã đồng bộ ${rows.length} sản phẩm • ${dynamicCategoryList.length} nhóm loại`;
        initPage();
        return;
      }
    } catch (e) {}
  }
  statusEl.textContent = 'Chưa tải được tự động — Chọn tệp Excel cục bộ ở cuối trang để nạp dữ liệu';
  renderUnitButtons();
}

document.getElementById('manualFiles').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const rows = parseSingleWorkbook(await file.arrayBuffer());
  enrichMissingUnits(rows);
  rawRecords = rows;
  rebuildDynamicCategories(rows);
  document.getElementById('loadStatus').textContent = `Đã nạp ${file.name}: ${rows.length} sản phẩm (${dynamicCategoryList.length} nhóm)`;
  initPage();
});

function renderChart(id, config) {
  if (charts[id]) charts[id].destroy();
  charts[id] = new Chart(document.getElementById(id).getContext('2d'), config);
}

function getFacultyList() {
  const extra = rawRecords.filter(r => r.unitType === 'FACULTY' && !SAFE_CONFIG.FACULTIES.includes(r.unit)).map(r => r.unit);
  return [...new Set([...SAFE_CONFIG.FACULTIES, ...extra])];
}

function getNncList() {
  return [...new Set(rawRecords.filter(r => r.unitType === 'NNC').map(r => r.unit))].sort((a, b) => a.localeCompare(b, 'vi'));
}

function populateSheetFilterForAll() {
  const sheetSel = document.getElementById('allSheetFilter');
  const sheetCounts = new Map();
  rawRecords.forEach(r => {
    const sName = r.sheetName || 'Khác';
    sheetCounts.set(sName, (sheetCounts.get(sName) || 0) + 1);
  });
  sheetSel.innerHTML = `<option value="ALL">Tất cả Sheet (${rawRecords.length})</option>` +
    [...sheetCounts.entries()].map(([s, cnt]) => `<option value="${s.replace(/"/g, '&quot;')}">${s} (${cnt})</option>`).join('');
}

function initPage() {
  buildLecturerSuggestions();
  populateDynamicCategoryDropdown('allCategoryFilter', rawRecords, 'Tất cả nhóm loại');
  populateSheetFilterForAll();
  renderOverview();
  renderUnitButtons();
  renderAllTable();
  renderLoai2Section();
  renderFundingTable();
}

function getCategoryBadge(r) {
  const theme = categoryBadgeMap[r.categoryName] || 'bg-slate-200 text-slate-800';
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold ${theme}">${r.categoryName}</span>`;
}

function getSubRankBadge(r) {
  if (!r.subRank || r.subRank === 'Chưa phân hạng') return '<span class="text-slate-400">-</span>';
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-medium bg-slate-100 text-slate-800 border border-slate-200">${r.subRank}</span>`;
}

function getSheetBadge(sheetName) {
  return `<span class="inline-block px-2 py-0.5 rounded text-[10px] font-medium bg-slate-100 text-slate-700 border border-slate-200">${sheetName || '-'}</span>`;
}

function getAwardBadge(awardStr) {
  if (!awardStr) return '-';
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-amber-100 text-amber-900 border border-amber-200">${awardStr}</span>`;
}

function getSdgBadge(sdgStr) {
  if (!sdgStr) return '<span class="text-slate-400">-</span>';
  return `<span class="inline-block px-2 py-0.5 rounded text-[10px] font-semibold bg-sky-100 text-sky-900 border border-sky-200">${sdgStr}</span>`;
}

function getUnitGroupLabel(r) {
  if (r.unitType === 'FACULTY') return 'Khoa';
  if (r.unitType === 'NNC') return 'NNC';
  if (r.unitType === 'OTHER_UNIT') return 'Đơn vị khác';
  return '-';
}

function populateDynamicCategoryDropdown(selectId, records, defaultLabel) {
  const sel = document.getElementById(selectId);
  const counts = new Map();
  records.forEach(r => counts.set(r.categoryName, (counts.get(r.categoryName) || 0) + 1));
  const sortedCats = [...counts.entries()].sort((a, b) => b[1] - a[1]);

  sel.innerHTML = `<option value="ALL">${defaultLabel} (${records.length})</option>` +
    sortedCats.map(([cat, cnt]) => `<option value="${cat.replace(/"/g, '&quot;')}">${cat} (${cnt})</option>`).join('');
}

function renderDynamicCategoryCards(containerId, records) {
  const container = document.getElementById(containerId);
  const statsMap = new Map();

  records.forEach(r => {
    const cur = statsMap.get(r.categoryName) || { count: 0, hours: 0, subMap: new Map() };
    cur.count += 1;
    cur.hours += r.hours;
    const subKey = r.subRank || 'Chưa phân hạng';
    cur.subMap.set(subKey, (cur.subMap.get(subKey) || 0) + 1);
    statsMap.set(r.categoryName, cur);
  });

  const sorted = [...statsMap.entries()].sort((a, b) => b[1].count - a[1].count);
  container.innerHTML = sorted.map(([cat, st], idx) => {
    const color = categoryColorMap[cat] || PALETTE_MULTI[idx % PALETTE_MULTI.length];
    const subEntries = [...st.subMap.entries()].sort((a, b) => a[0].localeCompare(b[0], 'vi'));
    const subPills = subEntries.map(([subName, cnt]) =>
      `<span class="inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-white border border-slate-200 text-[10px] font-medium text-slate-700">${subName}: <strong class="text-slate-900">${cnt}</strong></span>`
    ).join(' ');

    return `
      <div class="p-3.5 rounded-xl border border-slate-200 bg-slate-50/70 hover:bg-white transition flex flex-col justify-between" style="border-left: 4px solid ${color}">
        <div>
          <p class="text-xs font-bold text-slate-800" title="${cat}">${cat}</p>
          <div class="flex items-baseline justify-between mt-1.5">
            <span class="text-xl font-bold text-slate-900">${st.count} <span class="text-[11px] font-normal text-slate-500">SP</span></span>
            <span class="text-[11px] font-semibold text-teal-800">${formatHours(st.hours)} tiết</span>
          </div>
        </div>
        <div class="mt-2.5 pt-2 border-t border-slate-200/70 flex flex-wrap gap-1">
          ${subPills}
        </div>
      </div>
    `;
  }).join('');
}

function buildDynamicStackedDatasets(items, filterFn) {
  const activeCats = dynamicCategoryList.filter(cat =>
    items.some(it => rawRecords.some(r => filterFn(r, it) && r.categoryName === cat))
  );
  return activeCats.map((cat, idx) => ({
    label: cat,
    data: items.map(it => rawRecords.filter(r => filterFn(r, it) && r.categoryName === cat).length),
    backgroundColor: categoryColorMap[cat] || PALETTE_MULTI[idx % PALETTE_MULTI.length]
  }));
}

/* ================= MỤC I: TRA CỨU CÁ NHÂN ================= */
function buildLecturerSuggestions() {
  const dl = document.getElementById('gvSuggestions');
  const map = new Map();
  rawRecords.forEach(r => {
    if (r.author && r.author !== 'Chưa rõ') {
      const key = `${normText(r.msns)}|${cleanPersonName(r.author)}`;
      if (!map.has(key)) map.set(key, r.msns ? `${r.author} (${r.msns})` : r.author);
    }
  });
  dl.innerHTML = [...map.values()].sort((a, b) => a.localeCompare(b, 'vi')).map(v => `<option value="${v}">`).join('');
}

function executePersonalSearch(forcedProfile = null) {
  const rawInput = document.getElementById('personalQueryInput').value.trim();
  const includeCo = document.getElementById('personalIncludeCoAuthor').checked;
  document.getElementById('ambiguousMatchBox').classList.add('hidden');
  document.getElementById('personalEmptyNotice').classList.add('hidden');

  if (!rawInput && !forcedProfile) { clearPersonalResult(); return; }

  let targetMsns = forcedProfile ? normText(forcedProfile.msns) : '';
  let targetName = forcedProfile ? cleanPersonName(forcedProfile.author) : '';

  if (!forcedProfile) {
    const parenMatch = rawInput.match(/\(([^)]+)\)/);
    if (parenMatch) {
      targetMsns = normText(parenMatch[1]);
      targetName = cleanPersonName(rawInput.replace(/\(.*?\)/g, ''));
    } else {
      const cleaned = cleanPersonName(rawInput);
      if (/^\d+$/.test(cleaned)) targetMsns = cleaned;
      else targetName = cleaned;
    }
  }

  if (!forcedProfile && !targetMsns && targetName) {
    const matchedProfiles = new Map();
    rawRecords.forEach(r => {
      const rClean = cleanPersonName(r.author);
      if (rClean.includes(targetName)) {
        const pKey = `${normText(r.msns)}|${rClean}`;
        if (!matchedProfiles.has(pKey)) matchedProfiles.set(pKey, { msns: r.msns, author: r.author, unit: r.unit });
      }
    });
    if (matchedProfiles.size > 1) {
      const box = document.getElementById('ambiguousMatchBox');
      box.classList.remove('hidden');
      document.getElementById('ambiguousMatchList').innerHTML = [...matchedProfiles.values()].map(p => `
        <button type="button" onclick='selectAmbiguousLecturer(${JSON.stringify(p)})'
          class="px-3 py-1.5 bg-white border border-amber-300 hover:border-blue-900 rounded-lg text-xs font-medium text-slate-800">
          ${p.author} ${p.msns ? `(MSNS: ${p.msns})` : ''} — ${p.unit}
        </button>
      `).join('');
      document.getElementById('personalResultArea').classList.add('hidden');
      document.getElementById('btnClearPersonal').classList.remove('hidden');
      return;
    }
  }

  if (targetMsns && !targetName) {
    const foundByMsns = rawRecords.find(r => normText(r.msns) === targetMsns);
    if (foundByMsns) targetName = cleanPersonName(foundByMsns.author);
  }

  let mainCount = 0, coCount = 0;
  const records = rawRecords.filter(r => {
    const rMsns = normText(r.msns), rAuthorClean = cleanPersonName(r.author), rCoNorm = normText(r.coAuthorsDntu);
    let isMain = (targetMsns && rMsns) ? (rMsns === targetMsns) : (targetName ? (rAuthorClean === targetName || rAuthorClean.includes(targetName)) : false);
    let isCo = includeCo && rCoNorm && ((targetMsns && rCoNorm.includes(targetMsns)) || (targetName && rCoNorm.includes(targetName)));
    if (isMain) { mainCount++; r._personalRole = r.role || 'Tác giả chính'; return true; }
    if (isCo) { coCount++; r._personalRole = 'Đồng tác giả DNTU'; return true; }
    return false;
  });

  document.getElementById('btnClearPersonal').classList.remove('hidden');

  if (records.length === 0) {
    document.getElementById('personalResultArea').classList.add('hidden');
    document.getElementById('emptyNoticeTitle').textContent = `Hiện tại Quý thầy/cô (${rawInput || forcedProfile.author}) chưa có dữ liệu sản phẩm khoa học được ghi nhận trong hệ thống (giai đoạn 2026–2027).`;
    document.getElementById('personalEmptyNotice').classList.remove('hidden');
    return;
  }

  currentPersonalBaseRecords = records;
  const sample = records.find(r => (targetMsns && normText(r.msns) === targetMsns) || (targetName && cleanPersonName(r.author).includes(targetName))) || records[0];
  const displayName = forcedProfile ? forcedProfile.author : (sample ? sample.author : rawInput);
  const displayMsns = forcedProfile ? forcedProfile.msns : (sample ? sample.msns : '');
  const displayUnit = (sample && sample.unit) ? sample.unit : '';

  currentPersonalFilename = `HoSo_NCKH_${displayMsns || cleanPersonName(displayName).replace(/\s+/g, '_')}`;
  currentPersonalTransferTag = `NCKH ${displayMsns || displayName} - Zalo [SDT]`;

  document.getElementById('personalResultArea').classList.remove('hidden');
  document.getElementById('pNameTitle').textContent = displayName;
  document.getElementById('pMetaSub').textContent = `${displayMsns ? 'MSNS: ' + displayMsns + ' • ' : ''}Đơn vị: ${displayUnit || 'Chưa cập nhật'}`;

  populateDynamicCategoryDropdown('personalCategoryFilter', records, 'Tất cả loại hình cá nhân');
  renderDynamicCategoryCards('pDynamicTypeCards', records);

  const catMap = {};
  records.forEach(r => { catMap[r.categoryName] = (catMap[r.categoryName] || 0) + 1; });
  const catEntries = Object.entries(catMap).sort((a, b) => b[1] - a[1]);

  const pSdgList = records.filter(hasSdgEntry);
  const pSdgIsi = pSdgList.filter(r => r.sheetMode === 'ISI').length;
  const pSdgScopus = pSdgList.filter(r => r.sheetMode === 'SCOPUS').length;

  const pAcceptedCnt = records.filter(r => isAcceptedStatus(r.status)).length;
  const pFund = calcFundingBreakdown(records);

  document.getElementById('pTotal').textContent = records.length;
  document.getElementById('pRoleSplit').textContent = `Chính: ${mainCount} | ĐTG: ${coCount}`;
  document.getElementById('pSdgCount').textContent = `${pSdgList.length} bài`;
  document.getElementById('pSdgSplit').textContent = `ISI: ${pSdgIsi} | Scopus: ${pSdgScopus}`;
  document.getElementById('pHours').textContent = formatHours(records.reduce((s, r) => s + r.hours, 0));
  document.getElementById('pSharedHoursNote').textContent = `Chia ĐTG: ${formatHours(records.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('pAccepted').textContent = `${pAcceptedCnt} sản phẩm`;
  document.getElementById('pPendingNote').textContent = `Chưa nghiệm thu: ${records.length - pAcceptedCnt} SP`;
  document.getElementById('pMoneyMain').textContent = formatMoney(pFund.totalMoney);
  document.getElementById('pMoneyAcceptedSplit').textContent = pFund.accText;
  document.getElementById('pMoneyPendingSplit').textContent = pFund.pendText;

  renderChart('chartPersonalType', {
    type: 'doughnut',
    data: {
      labels: catEntries.map(e => e[0]),
      datasets: [{ data: catEntries.map(e => e[1]), backgroundColor: catEntries.map(e => categoryColorMap[e[0]] || '#1e3a8a'), borderWidth: 1.5, borderColor: '#ffffff' }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 11, font: { size: 11 } } } } }
  });

  const hoursMap = {};
  records.forEach(r => { hoursMap[r.categoryName] = (hoursMap[r.categoryName] || 0) + r.hours; });
  const hoursEntries = Object.entries(hoursMap).sort((a, b) => b[1] - a[1]);
  renderChart('chartPersonalHours', {
    type: 'bar',
    data: {
      labels: hoursEntries.map(e => e[0]),
      datasets: [{ label: 'Số tiết NCKH', data: hoursEntries.map(e => e[1]), backgroundColor: hoursEntries.map(e => categoryColorMap[e[0]] || '#0d9488'), borderRadius: 4 }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true } } }
  });

  const roleMap = {};
  records.forEach(r => { const lbl = r._personalRole || 'Tác giả'; roleMap[lbl] = (roleMap[lbl] || 0) + 1; });
  const roleEntries = Object.entries(roleMap);
  renderChart('chartPersonalRole', {
    type: 'polarArea',
    data: { labels: roleEntries.map(e => e[0]), datasets: [{ data: roleEntries.map(e => e[1]), backgroundColor: ['#1e3a8a88', '#0d948888', '#d9770688', '#7c3aed88'] }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 11, font: { size: 11 } } } } }
  });

  renderPersonalTableRows();
}

function renderPersonalTableRows() {
  const cat = document.getElementById('personalCategoryFilter').value;
  const filtered = currentPersonalBaseRecords.filter(r => cat === 'ALL' || r.categoryName === cat);
  currentPersonalFilteredRecords = filtered;
  document.getElementById('pTableTitle').textContent = `Danh mục sản phẩm cá nhân (${filtered.length} bản ghi)`;
  document.getElementById('personalTableBody').innerHTML = filtered.map((r, i) => `
    <tr class="hover:bg-slate-50">
      <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSubRankBadge(r)}</td>
      <td class="px-3 py-2.5 text-slate-900 font-medium">${r.title}</td>
      <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSdgBadge(r.sdg)}</td>
      <td class="px-3 py-2.5">${formatDoiCell(r.doi)}</td>
      <td class="px-3 py-2.5 text-slate-800">${r._personalRole}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-right text-slate-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.pubTime}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-slate-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-slate-500">${[r.award ? 'Giải: ' + r.award : '', r.note].filter(Boolean).join(' | ')}</td>
    </tr>
  `).join('');
}

document.getElementById('personalCategoryFilter').addEventListener('change', renderPersonalTableRows);

window.selectAmbiguousLecturer = function(profile) {
  document.getElementById('personalQueryInput').value = profile.msns ? `${profile.author} (${profile.msns})` : profile.author;
  executePersonalSearch(profile);
};

function clearPersonalResult() {
  document.getElementById('personalQueryInput').value = '';
  document.getElementById('ambiguousMatchBox').classList.add('hidden');
  document.getElementById('personalEmptyNotice').classList.add('hidden');
  document.getElementById('personalResultArea').classList.add('hidden');
  document.getElementById('btnClearPersonal').classList.add('hidden');
}

document.getElementById('personalSearchForm').addEventListener('submit', (e) => { e.preventDefault(); executePersonalSearch(); });
document.getElementById('personalIncludeCoAuthor').addEventListener('change', () => { if (document.getElementById('personalQueryInput').value.trim()) executePersonalSearch(); });
document.getElementById('btnClearPersonal').addEventListener('click', clearPersonalResult);

/* ================= MỤC II: TỔNG QUAN TOÀN TRƯỜNG ================= */
function renderOverview() {
  const total = rawRecords.length;
  const facList = getFacultyList();
  const facRecords = rawRecords.filter(r => r.unitType === 'FACULTY');
  const nncRecords = rawRecords.filter(r => r.unitType === 'NNC');
  const otherUnitCount = total - facRecords.length - nncRecords.length;
  const nncList = getNncList();

  const sdgRecords = rawRecords.filter(hasSdgEntry);
  const sdgIsiCount = sdgRecords.filter(r => r.sheetMode === 'ISI').length;
  const sdgScopusCount = sdgRecords.filter(r => r.sheetMode === 'SCOPUS').length;

  const acceptedCount = rawRecords.filter(r => isAcceptedStatus(r.status)).length;
  const pendingAcceptCount = total - acceptedCount;
  const ovFund = calcFundingBreakdown(rawRecords);

  document.getElementById('ovTotal').textContent = `${total} sản phẩm`;
  document.getElementById('ovUnique').textContent = `${new Set(rawRecords.map(r => r.title.toLowerCase().trim()).filter(Boolean)).size} tên không trùng`;
  document.getElementById('ovSdgTotal').textContent = `${sdgRecords.length} bài`;
  document.getElementById('ovSdgSplit').textContent = `ISI: ${sdgIsiCount} | Scopus: ${sdgScopusCount}`;
  document.getElementById('ovFacNnc').textContent = `${facRecords.length} / ${nncRecords.length}${otherUnitCount > 0 ? ' / ' + otherUnitCount : ''}`;
  document.getElementById('ovHours').textContent = formatHours(rawRecords.reduce((s, r) => s + r.hours, 0));
  document.getElementById('ovSharedHours').textContent = `Chia ĐTG: ${formatHours(rawRecords.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('ovAccepted').textContent = `${acceptedCount} sản phẩm`;
  document.getElementById('ovPendingAccept').textContent = `Chưa nghiệm thu: ${pendingAcceptCount} SP`;
  document.getElementById('ovMoney').textContent = formatMoney(ovFund.totalMoney);
  document.getElementById('ovMoneyAcceptedSplit').textContent = ovFund.accText;
  document.getElementById('ovMoneyPendingSplit').textContent = ovFund.pendText;

  document.getElementById('badgeFacCount').textContent = `Tổng: ${facRecords.length} SP`;
  document.getElementById('badgeNncCount').textContent = `Tổng: ${nncRecords.length} SP`;
  document.getElementById('dynamicTypeCountBadge').textContent = `${dynamicCategoryList.length} nhóm loại`;

  renderDynamicCategoryCards('dynamicTypeCards', rawRecords);

  renderChart('chartOvFaculties', {
    type: 'bar',
    data: {
      labels: facList.map(f => f.replace(/^Khoa\s+/i, '')),
      datasets: buildDynamicStackedDatasets(facList, (r, f) => r.unit === f)
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, ticks: { precision: 0 } } } }
  });

  renderChart('chartOvNnc', {
    type: 'bar',
    data: {
      labels: nncList.length ? nncList : ['Chưa có dữ liệu NNC'],
      datasets: buildDynamicStackedDatasets(nncList, (r, n) => r.unit === n)
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, beginAtZero: true, ticks: { precision: 0 } }, y: { stacked: true, grid: { display: false } } } }
  });

  const catCounts = dynamicCategoryList.map(c => rawRecords.filter(r => r.categoryName === c).length);
  renderChart('chartOvTypeShare', {
    type: 'doughnut',
    data: {
      labels: dynamicCategoryList,
      datasets: [{ data: catCounts, backgroundColor: dynamicCategoryList.map(c => categoryColorMap[c]), borderWidth: 1.5, borderColor: '#ffffff' }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'right', labels: { boxWidth: 12, font: { size: 11 } } } } }
  });

  const catHours = dynamicCategoryList.map(c => rawRecords.filter(r => r.categoryName === c).reduce((s, r) => s + r.hours, 0));
  renderChart('chartOvStatusHours', {
    type: 'bar',
    data: {
      labels: dynamicCategoryList,
      datasets: [{
        label: 'Tổng số tiết NCKH',
        data: catHours,
        backgroundColor: dynamicCategoryList.map(c => categoryColorMap[c]),
        borderRadius: 4
      }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true } } }
  });
}

document.getElementById('toggleOverviewMoney').addEventListener('change', (e) => {
  const show = e.target.checked;
  const card = document.getElementById('ovMoneyCard');
  const grid = document.getElementById('ovKpiGrid');
  card.classList.toggle('hidden', !show);
  if (show) {
    grid.className = 'grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-3.5';
  } else {
    grid.className = 'grid grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-3.5';
  }
});

/* ================= MỤC III: THỐNG KÊ THEO KHOA / NNC ================= */
function renderUnitButtons() {
  document.getElementById('facultyButtons').innerHTML = getFacultyList().map(f => {
    const count = rawRecords.filter(r => r.unit === f).length;
    const isActive = selectedUnit === f;
    return `<button onclick="openUnitStats('${f.replace(/'/g, "\\'")}', 'FACULTY')" class="px-3.5 py-2 rounded-lg text-xs font-medium border transition ${isActive ? 'bg-blue-900 text-white border-blue-900 shadow-sm' : 'bg-white text-slate-700 border-slate-300 hover:border-blue-900 hover:text-blue-900'}">${f} (${count})</button>`;
  }).join('');

  const nncList = getNncList();
  document.getElementById('nncButtons').innerHTML = !nncList.length
    ? `<span class="text-xs text-slate-500">Chưa ghi nhận Nhóm nghiên cứu nào trong cột Đơn vị.</span>`
    : nncList.map(n => {
        const count = rawRecords.filter(r => r.unit === n).length;
        const isActive = selectedUnit === n;
        return `<button onclick="openUnitStats('${n.replace(/'/g, "\\'")}', 'NNC')" class="px-3.5 py-2 rounded-lg text-xs font-medium border transition ${isActive ? 'bg-indigo-700 text-white border-indigo-700 shadow-sm' : 'bg-white text-slate-700 border-slate-300 hover:border-indigo-700 hover:text-indigo-700'}">${n} (${count})</button>`;
      }).join('');
}

window.openUnitStats = function(unitName, unitType) {
  selectedUnit = unitName;
  renderUnitButtons();
  const records = rawRecords.filter(r => r.unit === unitName);
  currentUnitBaseRecords = records;
  currentUnitFilename = `ThongKe_${unitType}_${unitName.replace(/\s+/g, '_')}`;
  currentUnitTransferTag = `NCKH ${unitName} - Zalo [SDT]`;

  document.getElementById('unitEmptyState').classList.add('hidden');
  document.getElementById('unitResultArea').classList.remove('hidden');
  document.getElementById('btnClearUnit').classList.remove('hidden');

  document.getElementById('uBadge').textContent = unitType === 'FACULTY' ? 'BÁO CÁO KHỐI KHOA' : 'BÁO CÁO NHÓM NGHIÊN CỨU (NNC)';
  document.getElementById('uSubjectTitle').textContent = unitName;
  const authorsCount = new Set(records.map(r => (r.msns || cleanPersonName(r.author)))).size;
  document.getElementById('uSubjectSub').textContent = `Tổng số ${authorsCount} thành viên có sản phẩm NCKH trong giai đoạn`;

  populateDynamicCategoryDropdown('unitCategoryFilter', records, 'Tất cả loại hình của đơn vị');
  renderDynamicCategoryCards('uDynamicTypeCards', records);

  const catMap = {};
  records.forEach(r => { catMap[r.categoryName] = (catMap[r.categoryName] || 0) + 1; });
  const catEntries = Object.entries(catMap).sort((a, b) => b[1] - a[1]);

  const uSdgList = records.filter(hasSdgEntry);
  const uSdgIsi = uSdgList.filter(r => r.sheetMode === 'ISI').length;
  const uSdgScopus = uSdgList.filter(r => r.sheetMode === 'SCOPUS').length;

  const uAcceptedCnt = records.filter(r => isAcceptedStatus(r.status)).length;
  const uFund = calcFundingBreakdown(records);

  document.getElementById('uTotal').textContent = records.length;
  document.getElementById('uMemberNote').textContent = `${authorsCount} thành viên tham gia`;
  document.getElementById('uSdgCount').textContent = `${uSdgList.length} bài`;
  document.getElementById('uSdgSplit').textContent = `ISI: ${uSdgIsi} | Scopus: ${uSdgScopus}`;
  document.getElementById('uHours').textContent = formatHours(records.reduce((s, r) => s + r.hours, 0));
  document.getElementById('uSharedHours').textContent = `Chia ĐTG: ${formatHours(records.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('uAccepted').textContent = `${uAcceptedCnt} sản phẩm`;
  document.getElementById('uPendingNote').textContent = `Chưa nghiệm thu: ${records.length - uAcceptedCnt} SP`;
  document.getElementById('uMoneyMain').textContent = formatMoney(uFund.totalMoney);
  document.getElementById('uMoneyAcceptedSplit').textContent = uFund.accText;
  document.getElementById('uMoneyPendingSplit').textContent = uFund.pendText;

  document.getElementById('uChart1Title').textContent = `Sản phẩm NCKH theo Thành viên — ${unitName}`;
  const authorTotals = {};
  records.forEach(r => { authorTotals[r.author] = (authorTotals[r.author] || 0) + 1; });
  const sortedAuthors = Object.entries(authorTotals).sort((a, b) => b[1] - a[1]).map(e => e[0]);

  renderChart('chartUnit1', {
    type: 'bar',
    data: {
      labels: sortedAuthors.length ? sortedAuthors : ['Chưa có dữ liệu'],
      datasets: buildDynamicStackedDatasets(sortedAuthors, (r, authorName) => r.unit === unitName && r.author === authorName)
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, beginAtZero: true, ticks: { precision: 0 } }, y: { stacked: true, grid: { display: false } } } }
  });

  document.getElementById('uChart2Title').textContent = `Cơ cấu theo nhóm sản phẩm — ${unitName}`;
  renderChart('chartUnit2', {
    type: 'doughnut',
    data: {
      labels: catEntries.length ? catEntries.map(e => e[0]) : ['Chưa có dữ liệu'],
      datasets: [{ data: catEntries.length ? catEntries.map(e => e[1]) : [1], backgroundColor: catEntries.length ? catEntries.map(e => categoryColorMap[e[0]] || '#1e3a8a') : ['#e5e7eb'], borderWidth: 1.5, borderColor: '#ffffff' }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 11, font: { size: 11 } } } } }
  });

  renderUnitTableRows();
};

function renderUnitTableRows() {
  const cat = document.getElementById('unitCategoryFilter').value;
  const filtered = currentUnitBaseRecords.filter(r => cat === 'ALL' || r.categoryName === cat);
  currentUnitFilteredRecords = filtered;

  const tbody = document.getElementById('unitTableBody');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="15" class="px-4 py-6 text-center text-slate-400">Đơn vị này chưa ghi nhận sản phẩm thuộc loại đã chọn.</td></tr>`;
  } else {
    tbody.innerHTML = filtered.map((r, i) => `
      <tr class="hover:bg-slate-50">
        <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${i + 1}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getSubRankBadge(r)}</td>
        <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
        <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
        <td class="px-3 py-2.5 text-slate-800">${r.title}</td>
        <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getSdgBadge(r.sdg)}</td>
        <td class="px-3 py-2.5">${formatDoiCell(r.doi)}</td>
        <td class="px-3 py-2.5 text-slate-700">${r.role}</td>
        <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
        <td class="px-3 py-2.5 text-right text-slate-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
        <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.status}</td>
        <td class="px-3 py-2.5 text-slate-600">${r.coAuthorsDntu}</td>
        <td class="px-3 py-2.5 text-slate-500">${[r.award ? 'Giải: ' + r.award : '', r.note].filter(Boolean).join(' | ')}</td>
      </tr>
    `).join('');
  }
}

document.getElementById('unitCategoryFilter').addEventListener('change', renderUnitTableRows);

function closeUnitResult() {
  selectedUnit = null;
  renderUnitButtons();
  document.getElementById('unitResultArea').classList.add('hidden');
  document.getElementById('btnClearUnit').classList.add('hidden');
  document.getElementById('unitEmptyState').classList.remove('hidden');
}

document.getElementById('tabModeFaculty').addEventListener('click', () => {
  document.getElementById('tabModeFaculty').className = 'py-3.5 text-sm tab-active transition';
  document.getElementById('tabModeNnc').className = 'py-3.5 text-sm tab-inactive transition';
  document.getElementById('inputBoxFaculty').classList.remove('hidden');
  document.getElementById('inputBoxNnc').classList.add('hidden');
  closeUnitResult();
});

document.getElementById('tabModeNnc').addEventListener('click', () => {
  document.getElementById('tabModeNnc').className = 'py-3.5 text-sm tab-active transition';
  document.getElementById('tabModeFaculty').className = 'py-3.5 text-sm tab-inactive transition';
  document.getElementById('inputBoxNnc').classList.remove('hidden');
  document.getElementById('inputBoxFaculty').classList.add('hidden');
  closeUnitResult();
});

document.getElementById('btnClearUnit').addEventListener('click', closeUnitResult);

/* ================= MỤC IV: DANH MỤC TỔNG HỢP TOÀN TRƯỜNG ================= */
function renderAllTable() {
  const sheetVal = document.getElementById('allSheetFilter').value;
  const uGroup = document.getElementById('allUnitGroupFilter').value;
  const cat = document.getElementById('allCategoryFilter').value;
  const sdgVal = document.getElementById('allSdgFilter').value;
  const q = normText(document.getElementById('allSearchInput').value);

  const list = rawRecords.filter(r => {
    if (sheetVal !== 'ALL' && (r.sheetName || 'Khác') !== sheetVal) return false;
    if (uGroup === 'FACULTY' && r.unitType !== 'FACULTY') return false;
    if (uGroup === 'NNC' && r.unitType !== 'NNC') return false;
    if (uGroup === 'OTHER_UNIT' && (r.unitType === 'FACULTY' || r.unitType === 'NNC')) return false;
    if (cat !== 'ALL' && r.categoryName !== cat) return false;
    if (sdgVal === 'HAS_SDG' && !hasSdgEntry(r)) return false;
    if (sdgVal === 'NO_SDG' && hasSdgEntry(r)) return false;
    if (q && !normText(`${r.msns} ${r.author} ${r.unit} ${r.title} ${r.venue} ${r.doi} ${r.sdg} ${r.categoryName} ${r.subRank} ${r.coAuthorsDntu} ${r.note}`).includes(q)) return false;
    return true;
  });

  currentAllFilteredRecords = list;
  document.getElementById('allTableCount').textContent = `${list.length} bản ghi`;
  document.getElementById('allTableBody').innerHTML = list.map((r, i) => `
    <tr class="hover:bg-slate-50">
      <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${r.stt || i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSheetBadge(r.sheetName)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSubRankBadge(r)}</td>
      <td class="px-3 py-2.5 text-slate-600 whitespace-nowrap">${getUnitGroupLabel(r)}</td>
      <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
      <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.unit}</td>
      <td class="px-3 py-2.5 text-slate-800">${r.title}</td>
      <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSdgBadge(r.sdg)}</td>
      <td class="px-3 py-2.5">${formatDoiCell(r.doi)}</td>
      <td class="px-3 py-2.5 text-center font-medium text-slate-800 whitespace-nowrap">${r.ifScore}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.role}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-right text-slate-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-purple-900 whitespace-nowrap">${r.payment > 0 ? formatMoney(r.payment) : (r.paymentRaw || '-')}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.pubTime}</td>
      <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.issn}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-slate-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-slate-600">${r.coAuthorsStudent}</td>
      <td class="px-3 py-2.5 text-slate-500">${r.note}</td>
    </tr>
  `).join('');
}

document.getElementById('allSheetFilter').addEventListener('change', renderAllTable);
document.getElementById('allUnitGroupFilter').addEventListener('change', renderAllTable);
document.getElementById('allCategoryFilter').addEventListener('change', renderAllTable);
document.getElementById('allSdgFilter').addEventListener('change', renderAllTable);
document.getElementById('allSearchInput').addEventListener('input', renderAllTable);

/* ================= MỤC V: THỐNG KÊ RIÊNG SẢN PHẨM LOẠI 2 & GIẢI THƯỞNG ================= */
function renderLoai2Section() {
  const l2All = rawRecords.filter(r => r.sheetMode === 'LOAI2');

  const typeSel = document.getElementById('loai2TypeFilter');
  const awardSel = document.getElementById('loai2AwardFilter');
  const prevType = typeSel.value || 'ALL';
  const prevAward = awardSel.value || 'ALL';

  const typeCounts = new Map();
  const awardCounts = new Map();
  let totalAwards = 0;

  l2All.forEach(r => {
    const tName = r.rawLoai2Type || 'Khác';
    typeCounts.set(tName, (typeCounts.get(tName) || 0) + 1);
    if (hasAwardEntry(r)) {
      const aw = String(r.award || '').trim();
      totalAwards++;
      awardCounts.set(aw, (awardCounts.get(aw) || 0) + 1);
    }
  });

  const sortedTypes = [...typeCounts.entries()].sort((a, b) => b[1] - a[1]);
  const sortedAwards = [...awardCounts.entries()].sort((a, b) => b[1] - a[1]);

  typeSel.innerHTML = `<option value="ALL">Tất cả Loại (${l2All.length})</option>` +
    sortedTypes.map(([t, cnt]) => `<option value="${t.replace(/"/g, '&quot;')}">${t} (${cnt})</option>`).join('');
  if ([...typeSel.options].some(o => o.value === prevType)) typeSel.value = prevType;

  awardSel.innerHTML =
    `<option value="ALL">Tất cả Giải thưởng (${l2All.length})</option>` +
    `<option value="HAS_AWARD">Có đạt giải thưởng (${totalAwards})</option>` +
    `<option value="NO_AWARD">Không có giải thưởng (${l2All.length - totalAwards})</option>` +
    sortedAwards.map(([aw, cnt]) => `<option value="${aw.replace(/"/g, '&quot;')}">Giải: ${aw} (${cnt})</option>`).join('');
  if ([...awardSel.options].some(o => o.value === prevAward)) awardSel.value = prevAward;

  const selType = typeSel.value;
  const selAward = awardSel.value;

  const filtered = l2All.filter(r => {
    if (selType !== 'ALL' && (r.rawLoai2Type || 'Khác') !== selType) return false;
    const hasAw = hasAwardEntry(r);
    if (selAward === 'HAS_AWARD' && !hasAw) return false;
    if (selAward === 'NO_AWARD' && hasAw) return false;
    if (!['ALL', 'HAS_AWARD', 'NO_AWARD'].includes(selAward) && String(r.award || '').trim() !== selAward) return false;
    return true;
  });

  currentLoai2FilteredRecords = filtered;

  const uniqueAuthors = new Set(filtered.map(r => r.msns || cleanPersonName(r.author))).size;
  const filteredAwards = filtered.filter(hasAwardEntry);
  const acceptedCnt = filtered.filter(r => isAcceptedStatus(r.status)).length;

  document.getElementById('l2Total').textContent = `${filtered.length} sản phẩm`;
  document.getElementById('l2AuthorCount').textContent = `${uniqueAuthors} tác giả tham gia`;
  document.getElementById('l2AwardCount').textContent = `${filteredAwards.length} sản phẩm`;
  document.getElementById('l2AwardTypes').textContent = sortedAwards.length
    ? sortedAwards.map(([aw, c]) => `${aw}: ${c}`).join(' • ')
    : 'Chưa ghi nhận giải thưởng';
  document.getElementById('l2Hours').textContent = formatHours(filtered.reduce((s, r) => s + r.hours, 0));
  document.getElementById('l2SharedHours').textContent = `Chia ĐTG: ${formatHours(filtered.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('l2Accepted').textContent = `${acceptedCnt} sản phẩm`;
  document.getElementById('l2Pending').textContent = `Chưa nghiệm thu: ${filtered.length - acceptedCnt} SP`;

  renderChart('chartLoai2Type', {
    type: 'doughnut',
    data: {
      labels: sortedTypes.length ? sortedTypes.map(e => e[0]) : ['Chưa có dữ liệu Loại 2'],
      datasets: [{
        data: sortedTypes.length ? sortedTypes.map(e => e[1]) : [1],
        backgroundColor: sortedTypes.length ? sortedTypes.map((_, i) => PALETTE_MULTI[i % PALETTE_MULTI.length]) : ['#e2e8f0'],
        borderWidth: 1.5, borderColor: '#ffffff'
      }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'right', labels: { boxWidth: 12, font: { size: 11 } } } } }
  });

  renderChart('chartLoai2Award', {
    type: 'bar',
    data: {
      labels: sortedAwards.length ? sortedAwards.map(e => e[0]) : ['Chưa ghi nhận giải thưởng'],
      datasets: [{
        label: 'Số sản phẩm đạt giải',
        data: sortedAwards.length ? sortedAwards.map(e => e[1]) : [0],
        backgroundColor: '#d97706',
        borderRadius: 4
      }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true, ticks: { precision: 0 } } } }
  });

  document.getElementById('loai2TableTitle').textContent = `Danh sách chi tiết sheet Loại 2 (${filtered.length} bản ghi)`;
  const tbody = document.getElementById('loai2TableBody');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="14" class="px-4 py-6 text-center text-slate-400">Chưa có dữ liệu trong sheet Loại 2 hoặc không khớp bộ lọc đã chọn.</td></tr>`;
    return;
  }

  tbody.innerHTML = filtered.map((r, i) => `
    <tr class="hover:bg-amber-50/30">
      <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${r.stt || i + 1}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.unit}</td>
      <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
      <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 italic text-slate-700">${r.venue}</td>
      <td class="px-3 py-2.5 text-slate-900 font-medium">${r.title}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.role}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getAwardBadge(r.award)}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-slate-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-right text-slate-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-slate-500">${r.note}</td>
    </tr>
  `).join('');
}

document.getElementById('loai2TypeFilter').addEventListener('change', renderLoai2Section);
document.getElementById('loai2AwardFilter').addEventListener('change', renderLoai2Section);

/* ================= MỤC VI: BẢNG TRÍCH XUẤT RIÊNG SẢN PHẨM CÓ KINH PHÍ ================= */
function renderFundingTable() {
  const mode = document.getElementById('fundingStatusFilter').value;
  const baseFunding = rawRecords.filter(hasFundingEntry);

  const list = baseFunding.filter(r => {
    if (mode === 'HAS_AMOUNT') return r.payment > 0;
    if (mode === 'REG_ONLY') return r.payment === 0;
    return true;
  });

  currentFundingFilteredRecords = list;
  const sumMoney = list.reduce((s, r) => s + r.payment, 0);
  const paidCnt = list.filter(r => r.payment > 0).length;
  const regCnt = list.filter(r => r.payment === 0).length;

  document.getElementById('fundingTableSummary').textContent =
    `${list.length} sản phẩm (${paidCnt} SP có số tiền • ${regCnt} SP ĐK) — Tổng kinh phí: ${formatMoney(sumMoney)}`;

  const tbody = document.getElementById('fundingTableBody');
  if (!list.length) {
    tbody.innerHTML = `<tr><td colspan="12" class="px-4 py-6 text-center text-slate-400">Không có sản phẩm nào thuộc nhóm lọc kinh phí này.</td></tr>`;
    return;
  }

  tbody.innerHTML = list.map((r, i) => `
    <tr class="hover:bg-purple-50/30">
      <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSheetBadge(r.sheetName)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
      <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.unit}</td>
      <td class="px-3 py-2.5 text-slate-800">${r.title}</td>
      <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
      <td class="px-3 py-2.5 text-right whitespace-nowrap">${
        r.payment > 0
          ? `<span class="font-bold text-purple-900">${formatMoney(r.payment)}</span>`
          : `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-medium bg-amber-100 text-amber-900">${r.paymentRaw}</span>`
      }</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-slate-500">${r.note}</td>
    </tr>
  `).join('');
}

document.getElementById('fundingStatusFilter').addEventListener('change', renderFundingTable);

/* ================= MODAL ỦNG HỘ NÂNG CẤP HỆ THỐNG & TẢI TỆP CSV ================= */
function logDownloadEvent(actionLabel) {
  if (!SAFE_CONFIG.LOG_WEBHOOK_URL) return;
  fetch(SAFE_CONFIG.LOG_WEBHOOK_URL, {
    method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      type: pendingCsvDownload ? pendingCsvDownload.reportType : 'Ung ho',
      target: pendingCsvDownload ? pendingCsvDownload.transferTag : 'Ung ho he thong',
      user: currentAuthenticatedUser ? `${currentAuthenticatedUser.msns} - ${currentAuthenticatedUser.name}` : '',
      action: actionLabel,
      count: pendingCsvDownload && pendingCsvDownload.records ? pendingCsvDownload.records.length : 0
    })
  }).catch(() => {});
}

function setupMomoModalContent(noteText) {
  const phone = SAFE_CONFIG.MOMO_PHONE || '0372251694';
  const zaloPhone = SAFE_CONFIG.ZALO_PHONE || phone;
  const qrFile = SAFE_CONFIG.MOMO_QR_IMAGE || 'momo_qr.jpg';
  const cleanNote = removeAccents(noteText).trim() || 'Ung ho NCKH DNTU - Zalo [SDT]';

  document.getElementById('momoPhoneDisplay').textContent = phone;
  document.getElementById('momoTransferNote').textContent = cleanNote;
  document.getElementById('btnZaloGetCode').href = `https://zalo.me/${zaloPhone}`;

  const qrImg = document.getElementById('momoQrImage');
  const qrCanvas = document.getElementById('momoQrCanvas');
  qrImg.src = `${qrFile}?v=${Date.now()}`;
  qrImg.classList.remove('hidden');
  qrCanvas.classList.add('hidden');

  if (qrCanvas && typeof QRCode !== 'undefined') {
    qrCanvas.innerHTML = '';
    new QRCode(qrCanvas, {
      text: `2|99|${phone}|||0|0|0|${cleanNote}|transfer_myqr`,
      width: 128, height: 128, colorDark: '#9d174d', colorLight: '#ffffff', correctLevel: QRCode.CorrectLevel.M
    });
  }
}

function executeCsvDownload(records, filename) {
  const headers = ['STT','Sheet','Nhóm loại','Loại / Hạng','Khối đơn vị','MSNS','Họ và tên / Tác giả','Đơn vị','Tên bài báo / Sản phẩm','Tạp chí / Cuộc thi / Hội thảo','17SDGs','DOI','Giải thưởng','IF','Vai trò','Số tiết NCKH','Số tiết chia ĐTG','Tính tiền (VNĐ)','Thời gian công bố','ISSN/ISBN','Tình trạng','Đồng tác giả DNTU','Tác giả sinh viên','Ghi chú'];
  const rows = records.map((r, i) => [
    r.stt || i + 1, r.sheetName, r.categoryName, r.subRank, getUnitGroupLabel(r), r.msns, r.author, r.unit,
    r.title, r.venue, r.sdg || '', r.doi || '', r.award || '', r.ifScore, r.role,
    r.hours || '', r.sharedHours || '', r.payment || r.paymentRaw || '',
    r.pubTime, r.issn, r.status, r.coAuthorsDntu, r.coAuthorsStudent, r.note
  ].map(v => `"${String(v || '').replace(/"/g, '""')}"`).join(','));
  const blob = new Blob(['\uFEFF' + [headers.join(','), ...rows].join('\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `${filename}_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function openDonateModal(records = null, filename = null, transferTag = 'Ung ho NCKH DNTU - Zalo [SDT]', reportType = 'Ung ho') {
  setupMomoModalContent(transferTag);
  const unlockSec = document.getElementById('unlockSection');
  const titleEl = document.getElementById('modalHeaderTitle');
  const subEl = document.getElementById('modalHeaderSub');

  document.getElementById('unlockCodeInput').value = '';
  document.getElementById('unlockErrorMsg').classList.add('hidden');

  if (records && filename) {
    pendingCsvDownload = { records, filename, transferTag, reportType };
    titleEl.textContent = 'Xác nhận trích xuất dữ liệu CSV';
    subEl.textContent = 'Liên hệ Zalo QTV hoặc ủng hộ nâng cấp hệ thống để nhận mã';
    unlockSec.classList.remove('hidden');
  } else {
    pendingCsvDownload = null;
    titleEl.textContent = 'Ủng hộ nâng cấp hệ thống';
    subEl.textContent = 'Đồng hành duy trì & phát triển Cổng tra cứu NCKH DNTU';
    unlockSec.classList.add('hidden');
  }

  const modal = document.getElementById('donateModal');
  modal.classList.remove('hidden');
  modal.classList.add('flex');
}

function closeDonateModal() {
  const modal = document.getElementById('donateModal');
  modal.classList.add('hidden');
  modal.classList.remove('flex');
}

function handleUnlockSubmit() {
  const entered = document.getElementById('unlockCodeInput').value.trim().toUpperCase();
  const validCodes = (SAFE_CONFIG.UNLOCK_CODES || []).map(c => String(c).trim().toUpperCase());
  const errMsg = document.getElementById('unlockErrorMsg');
  if (!validCodes.includes(entered)) { errMsg.classList.remove('hidden'); return; }
  errMsg.classList.add('hidden');
  if (pendingCsvDownload) {
    logDownloadEvent(`Mở khóa thành công (Mã: ${entered})`);
    executeCsvDownload(pendingCsvDownload.records, pendingCsvDownload.filename);
  }
  closeDonateModal();
  const toast = document.getElementById('thankYouToast');
  toast.classList.remove('hidden');
  setTimeout(() => toast.classList.add('hidden'), 4000);
}

document.getElementById('btnVerifyAndDownload').addEventListener('click', handleUnlockSubmit);
document.getElementById('unlockCodeInput').addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); handleUnlockSubmit(); } });
document.getElementById('btnCopyMomo').addEventListener('click', async () => {
  try {
    await navigator.clipboard.writeText(SAFE_CONFIG.MOMO_PHONE);
    const btn = document.getElementById('btnCopyMomo');
    btn.textContent = 'Đã chép';
    setTimeout(() => { btn.textContent = 'Chép SĐT'; }, 2000);
  } catch (e) { alert('SĐT nhận ủng hộ: ' + SAFE_CONFIG.MOMO_PHONE); }
});
document.getElementById('btnCopyNote').addEventListener('click', async () => {
  try {
    await navigator.clipboard.writeText(document.getElementById('momoTransferNote').textContent);
    const btn = document.getElementById('btnCopyNote');
    btn.textContent = 'Đã chép';
    setTimeout(() => { btn.textContent = 'Chép ND'; }, 2000);
  } catch (e) {}
});

document.getElementById('btnExportPersonalCsv').addEventListener('click', () => openDonateModal(currentPersonalFilteredRecords, currentPersonalFilename, currentPersonalTransferTag, 'Cá nhân'));
document.getElementById('btnExportUnitCsv').addEventListener('click', () => openDonateModal(currentUnitFilteredRecords, currentUnitFilename, currentUnitTransferTag, 'Đơn vị'));
document.getElementById('btnExportAllCsv').addEventListener('click', () => openDonateModal(currentAllFilteredRecords, 'TongHop_SanPham_NCKH_DNTU', 'NCKH Toan truong - Zalo [SDT]', 'Toàn trường'));
document.getElementById('btnExportLoai2Csv').addEventListener('click', () => openDonateModal(currentLoai2FilteredRecords, 'DanhMuc_Loai2_GiaiThuong_DNTU', 'NCKH Loai 2 - Zalo [SDT]', 'Loại 2'));
document.getElementById('btnExportFundingCsv').addEventListener('click', () => openDonateModal(currentFundingFilteredRecords, 'DanhMuc_SanPham_KinhPhi_DNTU', 'NCKH Kinh phi - Zalo [SDT]', 'Kinh phí'));
document.getElementById('btnFooterDonate').addEventListener('click', () => openDonateModal(null, null, 'Ung ho nang cap he thong - Zalo [SDT]', 'Footer'));
document.getElementById('btnCloseDonateModal').addEventListener('click', closeDonateModal);
document.getElementById('donateModal').addEventListener('click', (e) => { if (e.target.id === 'donateModal') closeDonateModal(); });

function scheduleAutoDonatePopup() {
  const delayMs = (SAFE_CONFIG.AUTO_POPUP_SECONDS || 60) * 1000;
  setTimeout(() => {
    const modal = document.getElementById('donateModal');
    if (currentAuthenticatedUser && modal && modal.classList.contains('hidden') && !sessionStorage.getItem('dntu_auto_donate_shown')) {
      sessionStorage.setItem('dntu_auto_donate_shown', '1');
      openDonateModal(null, null, 'Ung ho nang cap he thong - Zalo [SDT]', 'Auto1Min');
    }
  }, delayMs);
}

window.addEventListener('DOMContentLoaded', async () => {
  await Promise.all([loadStaffDirectory(), loadFromRepo()]);

  try {
    const saved = sessionStorage.getItem('dntu_verified_staff');
    if (saved) {
      const parsed = JSON.parse(saved);
      if (parsed && parsed.msns && parsed.name) {
        unlockPortalForStaff(parsed, true);
      }
    }
  } catch (e) {}

  scheduleAutoDonatePopup();
});
