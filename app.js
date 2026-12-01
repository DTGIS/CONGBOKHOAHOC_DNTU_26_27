const SAFE_CONFIG = (typeof APP_CONFIG !== 'undefined') ? APP_CONFIG : {
  FILE_EXCEL_CANDIDATES: ['Tonghopsanpham_26_27.xlsx', 'Tonghopsanpham_26_27.xls'],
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
  '#1e3a8a', '#0d9488', '#059669', '#7c3aed',
  '#d97706', '#e11d48', '#0284c7', '#4f46e5',
  '#15803d', '#b45309', '#be123c', '#475569'
];

const BADGE_THEMES = [
  'bg-blue-100 text-blue-900',
  'bg-teal-100 text-teal-900',
  'bg-emerald-100 text-emerald-900',
  'bg-purple-100 text-purple-900',
  'bg-amber-100 text-amber-900',
  'bg-rose-100 text-rose-900',
  'bg-sky-100 text-sky-900',
  'bg-indigo-100 text-indigo-900'
];

let rawRecords = [];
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
      return `${String(dt.getUTCDate()).padStart(2, '0')}/${String(dt.getUTCMonth() + 1).padStart(2, '0')}/${dt.getUTCFullYear()}`; } } return str; }  function classifyUnit(rawUnit) { const raw = String(rawUnit \vert{}\vert{} '').trim(); if (!raw) return { unitType: 'UNASSIGNED', unitName: 'Chưa phân đơn vị' }; const n = normText(raw); if (n.includes('nhom nghien cuu') \vert{}\vert{} /\bnnc\b/.test(n)) return { unitType: 'NNC', unitName: raw }; const nWithoutKhoa = n.replace(/^khoa\s+/, ''); const sortedFacs = [...SAFE_CONFIG.FACULTIES].sort((a, b) => b.length - a.length); for (const f of sortedFacs) { const coreFac = normText(f).replace(/^khoa\s+/, ''); if (nWithoutKhoa === coreFac \vert{}\vert{} nWithoutKhoa.includes(coreFac)) return { unitType: 'FACULTY', unitName: f }; } if (/^khoa\s+/.test(n)) return { unitType: 'FACULTY', unitName: raw }; return { unitType: 'OTHER_UNIT', unitName: raw }; }  function getField(row, candidates) { const keys = Object.keys(row); for (const cand of candidates) { const normCand = normText(cand); const foundKey = keys.find(k => normText(k) === normCand); if (foundKey && row[foundKey] !== undefined && row[foundKey] !== null && String(row[foundKey]).trim() !== '') { return row[foundKey]; } } return ''; }  function parseNumber(val) { if (val === undefined \vert{}\vert{} val === null \vert{}\vert{} val === '') return 0; const num = parseFloat(String(val).replace(/[^\d.,-]/g, '').replace(',', '.')); return isNaN(num) ? 0 : num; }  function parseMoney(val) { if (val === undefined \vert{}\vert{} val === null \vert{}\vert{} val === '') return 0; const digitsOnly = String(val).trim().replace(/[^\d]/g, ''); if (!digitsOnly) return 0; const num = parseInt(digitsOnly, 10); return isNaN(num) ? 0 : num; }  function formatMoney(num) { return (!num \vert{}\vert{} num === 0) ? '0 đ' : num.toLocaleString('vi-VN') + ' đ'; }  function formatHours(num) { if (!num) return '0'; return Number.isInteger(num) ? num.toLocaleString('vi-VN') : num.toLocaleString('vi-VN', { maximumFractionDigits: 2 }); }  function isAcceptedStatus(statusStr) { const s = normText(statusStr); return s.includes('da nghiem thu') \vert{}\vert{} s === 'hoan thanh' \vert{}\vert{} s === 'dat'; }  function hasFundingEntry(r) { if (r.payment > 0) return true; const raw = normText(r.paymentRaw); return raw !== '' && !['0', '-', 'khong', 'k', 'n a', 'na'].includes(raw); }  function hasAwardEntry(r) { if (r.sheetMode !== 'LOAI2') return false; const aw = normText(r.award); return aw !== '' && !['khong', 'k', '-', '0', 'n a', 'na'].includes(aw); }  function formatDoiCell(doiVal) { const raw = String(doiVal \vert{}\vert{} '').trim(); if (!raw) return '-'; const href = /^https?:\/\//i.test(raw) ? raw : `https://doi.org/${raw.replace(/^doi:\s*/i, '')}`;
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
  const headers = matrix[headerRowIdx].map((h, idx) => String(h || '').trim() || `COL_${idx}`); const objects = []; for (let r = headerRowIdx + 1; r < matrix.length; r++) { const rowArr = matrix[r]; if (!rowArr \vert{}\vert{} rowArr.every(v => String(v \vert{}\vert{} '').trim() === '')) continue; const obj = {}; headers.forEach((h, idx) => { obj[h] = rowArr[idx] !== undefined ? rowArr[idx] : ''; }); objects.push(obj); } return objects; }  function detectSheetMode(sheetName) { const n = normText(sheetName); if (n.includes('scopus') && !n.includes('isi')) return 'SCOPUS'; if (n.includes('isi') \vert{}\vert{} n.includes('wos')) return 'ISI'; if (n.includes('loai 2') \vert{}\vert{} n.includes('loai2') \vert{}\vert{} n.includes('hoi thao') \vert{}\vert{} n.includes('giai thuong')) return 'LOAI2'; return 'LOAI1_KHAC'; }  function normalizeCategoryLabel(sheetMode, sheetLabel, rawTypeOrRank) { const cleanVal = String(rawTypeOrRank \vert{}\vert{} '').replace(/\s+/g, ' ').trim(); if (sheetMode === 'ISI') { return cleanVal ? `Quốc tế ISI (${cleanVal})` : 'Quốc tế (ISI)';
  }
  if (sheetMode === 'SCOPUS') {
    return cleanVal ? `Quốc tế Scopus (${cleanVal})` : 'Quốc tế (Scopus)'; } if (cleanVal) return cleanVal; return sheetLabel \vert{}\vert{} 'Sản phẩm khác'; }  const UNIT_FIELD_CANDIDATES = ['Đơn vị', 'Đơn Vị', 'Khoa', 'Đơn vị công tác', 'Nhóm nghiên cứu'];  function mapSheetRow(row, sheetMode, sheetLabel) { const hoursRaw = String(getField(row, ['Số tiết NCKH', 'Số tiết', 'So tiet NCKH', 'So tiet']) \vert{}\vert{} '').trim(); const sharedHoursRaw = String(getField(row, ['Số tiết chia đồng tác giả DNTU', 'Số tiết chia ĐTG', 'So tiet chia dong tac gia DNTU']) \vert{}\vert{} '').trim(); const paymentRaw = String(getField(row, ['Tính tiền (nếu có)', 'Tính tiền', 'Tinh tien']) \vert{}\vert{} '').trim(); const { unitType, unitName } = classifyUnit(getField(row, UNIT_FIELD_CANDIDATES));  if (sheetMode === 'LOAI2') { const author = String(getField(row, ['Tác giả', 'Họ và Tên', 'Họ Và Tên']) \vert{}\vert{} '').trim(); const product = String(getField(row, ['Sản phẩm', 'Tên bài', 'Tên sản phẩm']) \vert{}\vert{} '').trim(); const eventName = String(getField(row, ['Tên Cuộc thi/Hội thảo', 'Tên cuộc thi / Hội thảo', 'Tên tạp chí']) \vert{}\vert{} '').trim(); if (!author && !product && !eventName) return null;  const rawType = String(getField(row, ['Loại', 'Loại/Hạng', 'Hạng']) \vert{}\vert{} '').trim(); const awardVal = String(getField(row, ['Giải thưởng', 'Giải thưởng (nếu có)', 'Giai thuong']) \vert{}\vert{} '').trim(); const categoryName = normalizeCategoryLabel(sheetMode, sheetLabel, rawType);  return { sheetMode, sheetName: sheetLabel, categoryName, rawLoai2Type: rawType \vert{}\vert{} 'Khác', stt: String(getField(row, ['STT']) \vert{}\vert{} '').trim(), msns: String(getField(row, ['MSNS']) \vert{}\vert{} '').trim(), author: author \vert{}\vert{} 'Chưa rõ', unitType, unit: unitName, title: product \vert{}\vert{} eventName \vert{}\vert{} rawType \vert{}\vert{} 'Sản phẩm NCKH', venue: eventName \vert{}\vert{} '', doi: '', ifScore: '', role: String(getField(row, ['Vai trò']) \vert{}\vert{} '').trim() \vert{}\vert{} 'Chưa rõ', award: awardVal, pubTime: formatExcelDate(getField(row, ['Thời gian công bố', 'Thời gian'])), issn: '', hours: parseNumber(hoursRaw), hoursRaw, sharedHours: parseNumber(sharedHoursRaw), sharedHoursRaw, payment: parseMoney(paymentRaw), paymentRaw, coAuthorsDntu: String(getField(row, ['Đồng tác giả', 'Đồng tác giả DNTU']) \vert{}\vert{} '').trim(), coAuthorsStudent: String(getField(row, ['Đồng tác giả sinh viên', 'Có tác giả sinh viên NTU']) \vert{}\vert{} '').trim(), status: String(getField(row, ['Tình trạng']) \vert{}\vert{} '').trim(), note: String(getField(row, ['Ghi chú']) \vert{}\vert{} '').trim() }; }  const title = String(getField(row, ['Tên bài', 'Ten bai', 'Tên bài báo']) \vert{}\vert{} '').trim(); const author = String(getField(row, ['Họ và Tên', 'Họ Và Tên', 'Tác giả']) \vert{}\vert{} '').trim(); if (!title && !author) return null;  const journal = String(getField(row, ['Tên tạp chí', 'Tên tạp chí/Hội thảo']) \vert{}\vert{} '').trim(); const rawRank = String(getField(row, ['Loại/Hạng', 'Loại', 'Hạng']) \vert{}\vert{} '').trim(); const doiVal = String(getField(row, ['DOI', 'Link DOI', 'Ma DOI']) \vert{}\vert{} '').trim(); const categoryName = normalizeCategoryLabel(sheetMode, sheetLabel, rawRank);  return { sheetMode, sheetName: sheetLabel, categoryName, rawLoai2Type: '', stt: String(getField(row, ['STT']) \vert{}\vert{} '').trim(), msns: String(getField(row, ['MSNS']) \vert{}\vert{} '').trim(), author: author \vert{}\vert{} 'Chưa rõ', unitType, unit: unitName, title, venue: journal, doi: doiVal, ifScore: String(getField(row, ['IF']) \vert{}\vert{} '').trim(), role: String(getField(row, ['Vai trò']) \vert{}\vert{} '').trim() \vert{}\vert{} 'Chưa rõ', award: '', pubTime: formatExcelDate(getField(row, ['Thời gian công bố'])), issn: String(getField(row, ['ISSN/ISBN', 'ISSN', 'ISBN']) \vert{}\vert{} '').trim(), hours: parseNumber(hoursRaw), hoursRaw, sharedHours: parseNumber(sharedHoursRaw), sharedHoursRaw, payment: parseMoney(paymentRaw), paymentRaw, coAuthorsDntu: String(getField(row, ['Đồng tác giả DNTU', 'Đồng tác giả']) \vert{}\vert{} '').trim(), coAuthorsStudent: String(getField(row, ['Có tác giả sinh viên NTU', 'Đồng tác giả sinh viên']) \vert{}\vert{} '').trim(), status: String(getField(row, ['Tình trạng']) \vert{}\vert{} '').trim(), note: String(getField(row, ['Ghi chú']) \vert{}\vert{} '').trim() }; }  function parseSingleWorkbook(arrayBuffer) { const wb = XLSX.read(arrayBuffer, { type: 'array' }); let results = []; wb.SheetNames.forEach((sheetName) => { const mode = detectSheetMode(sheetName); const rows = sheetToCleanObjects(wb.Sheets[sheetName]); results = results.concat(rows.map(r => mapSheetRow(r, mode, sheetName)).filter(Boolean)); }); return results; }  function enrichMissingUnits(records) { const authorUnitMap = {}; records.forEach(r => { if (r.unitType === 'FACULTY' \vert{}\vert{} r.unitType === 'NNC' \vert{}\vert{} r.unitType === 'OTHER_UNIT') { const info = { unitType: r.unitType, unit: r.unit }; if (r.msns) authorUnitMap[normText(r.msns)] = info; if (r.author) authorUnitMap[cleanPersonName(r.author)] = info; } }); records.forEach(r => { if (r.unitType === 'UNASSIGNED') { const inferred = authorUnitMap[normText(r.msns)] \vert{}\vert{} authorUnitMap[cleanPersonName(r.author)]; if (inferred) { r.unitType = inferred.unitType; r.unit = inferred.unit; } } }); }  function rebuildDynamicCategories(records) { const countMap = new Map(); records.forEach(r => { countMap.set(r.categoryName, (countMap.get(r.categoryName) \vert{}\vert{} 0) + 1); }); dynamicCategoryList = [...countMap.entries()] .sort((a, b) => b[1] - a[1]) .map(entry => entry[0]);  categoryColorMap = {}; categoryBadgeMap = {}; dynamicCategoryList.forEach((cat, idx) => { categoryColorMap[cat] = PALETTE_MULTI[idx \% PALETTE_MULTI.length]; categoryBadgeMap[cat] = BADGE_THEMES[idx \% BADGE_THEMES.length]; }); }  async function loadFromRepo() { const statusEl = document.getElementById('loadStatus'); for (const url of SAFE_CONFIG.FILE_EXCEL_CANDIDATES) { try { const res = await fetch(`${url}?v=${Date.now()}`); if (res.ok) { const rows = parseSingleWorkbook(await res.arrayBuffer()); enrichMissingUnits(rows); rawRecords = rows; rebuildDynamicCategories(rows); statusEl.textContent = `Đã đồng bộ ${rows.length} sản phẩm • ${dynamicCategoryList.length} loại hình`; initPage(); return; } } catch (e) {} } statusEl.textContent = 'Chưa tải được tự động — Chọn tệp Excel cục bộ ở cuối trang để nạp dữ liệu'; renderUnitButtons(); }  document.getElementById('manualFiles').addEventListener('change', async (e) => { const file = e.target.files[0]; if (!file) return; const rows = parseSingleWorkbook(await file.arrayBuffer()); enrichMissingUnits(rows); rawRecords = rows; rebuildDynamicCategories(rows); document.getElementById('loadStatus').textContent = `Đã nạp ${file.name}: ${rows.length} sản phẩm (${dynamicCategoryList.length} loại)`;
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
  populateDynamicCategoryDropdown('allCategoryFilter', rawRecords, 'Tất cả Loại / Hạng');
  populateSheetFilterForAll();
  renderOverview();
  renderUnitButtons();
  renderAllTable();
  renderLoai2Section();
  renderFundingTable();
}
/* ================= HÀM HỖ TRỢ HIỂN THỊ ĐỘNG THEO LOẠI/HẠNG ================= */
function getCategoryBadge(r) {
  const theme = categoryBadgeMap[r.categoryName] || 'bg-slate-200 text-slate-800';
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold ${theme}">${r.categoryName}</span>`;
}

function getSheetBadge(sheetName) {
  return `<span class="inline-block px-2 py-0.5 rounded text-[10px] font-medium bg-slate-100 text-slate-700 border border-slate-200">${sheetName || '-'}</span>`;
}

function getAwardBadge(awardStr) {
  if (!awardStr) return '-';
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-amber-100 text-amber-900 border border-amber-200">${awardStr}</span>`;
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
    const cur = statsMap.get(r.categoryName) || { count: 0, hours: 0 };
    cur.count += 1;
    cur.hours += r.hours;
    statsMap.set(r.categoryName, cur);
  });

  const sorted = [...statsMap.entries()].sort((a, b) => b[1].count - a[1].count);
  container.innerHTML = sorted.map(([cat, st], idx) => {
    const color = categoryColorMap[cat] || PALETTE_MULTI[idx % PALETTE_MULTI.length];
    return `
      <div class="p-3 rounded-lg border border-slate-200 bg-slate-50/60 hover:bg-white transition" style="border-left: 4px solid ${color}">
        <p class="text-[11px] font-semibold text-slate-700 line-clamp-2 min-h-[2rem]" title="${cat}">${cat}</p>
        <div class="flex items-baseline justify-between mt-1.5">
          <span class="text-lg font-bold text-slate-900">${st.count} <span class="text-[11px] font-normal text-slate-500">SP</span></span>
          <span class="text-[11px] font-semibold text-teal-800">${formatHours(st.hours)} tiết</span>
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
      const key = `${normText(r.msns)}\vert{}${cleanPersonName(r.author)}`;
      if (!map.has(key)) map.set(key, r.msns ? `${r.author} (${r.
