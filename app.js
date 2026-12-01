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
let currentFundingFilteredRecords = [];
let currentAwardFilteredRecords = [];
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

function hasAwardEntry(r) {
  const aw = normText(r.award);
  return aw !== '' && !['khong', 'k', '-', '0', 'n a', 'na'].includes(aw);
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
  if (sheetMode === 'ISI') {
    return cleanVal ? `Quốc tế ISI (${cleanVal})` : 'Quốc tế (ISI)';
  }
  if (sheetMode === 'SCOPUS') {
    return cleanVal ? `Quốc tế Scopus (${cleanVal})` : 'Quốc tế (Scopus)';
  }
  if (cleanVal) return cleanVal;
  return sheetLabel || 'Sản phẩm khác';
}

const UNIT_FIELD_CANDIDATES = ['Đơn vị', 'Đơn Vị', 'Khoa', 'Đơn vị công tác', 'Nhóm nghiên cứu'];

function mapSheetRow(row, sheetMode, sheetLabel) {
  const hoursRaw = String(getField(row, ['Số tiết NCKH', 'Số tiết', 'So tiet NCKH', 'So tiet']) || '').trim();
  const sharedHoursRaw = String(getField(row, ['Số tiết chia đồng tác giả DNTU', 'Số tiết chia ĐTG', 'So tiet chia dong tac gia DNTU']) || '').trim();
  const paymentRaw = String(getField(row, ['Tính tiền (nếu có)', 'Tính tiền', 'Tinh tien']) || '').trim();
  const awardVal = String(getField(row, ['Giải thưởng', 'Giải thưởng (nếu có)', 'Giai thuong', 'Hạng giải']) || '').trim();
  const { unitType, unitName } = classifyUnit(getField(row, UNIT_FIELD_CANDIDATES));

  if (sheetMode === 'LOAI2') {
    const author = String(getField(row, ['Tác giả', 'Họ và Tên', 'Họ Và Tên']) || '').trim();
    const product = String(getField(row, ['Sản phẩm', 'Tên bài', 'Tên sản phẩm']) || '').trim();
    const eventName = String(getField(row, ['Tên Cuộc thi/Hội thảo', 'Tên cuộc thi / Hội thảo', 'Tên tạp chí']) || '').trim();
    if (!author && !product && !eventName) return null;

    const rawType = String(getField(row, ['Loại', 'Loại/Hạng', 'Hạng']) || '').trim();
    const categoryName = normalizeCategoryLabel(sheetMode, sheetLabel, rawType);

    return {
      sheetMode,
      sheetName: sheetLabel,
      categoryName,
      stt: String(getField(row, ['STT']) || '').trim(),
      msns: String(getField(row, ['MSNS']) || '').trim(),
      author: author || 'Chưa rõ',
      unitType, unit: unitName,
      title: product || eventName || rawType || 'Sản phẩm NCKH',
      venue: eventName || '',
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
  const categoryName = normalizeCategoryLabel(sheetMode, sheetLabel, rawRank);

  return {
    sheetMode,
    sheetName: sheetLabel,
    categoryName,
    stt: String(getField(row, ['STT']) || '').trim(),
    msns: String(getField(row, ['MSNS']) || '').trim(),
    author: author || 'Chưa rõ',
    unitType, unit: unitName,
    title,
    venue: journal,
    ifScore: String(getField(row, ['IF']) || '').trim(),
    role: String(getField(row, ['Vai trò']) || '').trim() || 'Chưa rõ',
    award: awardVal,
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
        statusEl.textContent = `Đã đồng bộ ${rows.length} sản phẩm • ${dynamicCategoryList.length} loại hình`;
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
  document.getElementById('loadStatus').textContent = `Đã nạp ${file.name}: ${rows.length} sản phẩm (${dynamicCategoryList.length} loại)`;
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

function populateAllExtraFilters() {
  const sheetSel = document.getElementById('allSheetFilter');
  const sheetCounts = new Map();
  rawRecords.forEach(r => {
    const sName = r.sheetName || 'Khác';
    sheetCounts.set(sName, (sheetCounts.get(sName) || 0) + 1);
  });
  sheetSel.innerHTML = `<option value="ALL">Tất cả Sheet (${rawRecords.length})</option>` +
    [...sheetCounts.entries()].map(([s, cnt]) => `<option value="${s.replace(/"/g, '&quot;')}">${s} (${cnt})</option>`).join('');

  const awardSel = document.getElementById('allAwardFilter');
  const awardRankSel = document.getElementById('awardRankFilter');
  const awardCounts = new Map();
  let totalWithAward = 0;

  rawRecords.forEach(r => {
    if (hasAwardEntry(r)) {
      const aw = String(r.award || '').trim();
      totalWithAward++;
      awardCounts.set(aw, (awardCounts.get(aw) || 0) + 1);
    }
  });

  const sortedAwards = [...awardCounts.entries()].sort((a, b) => b[1] - a[1]);
  awardSel.innerHTML =
    `<option value="ALL">Tất cả Giải thưởng (${rawRecords.length})</option>` +
    `<option value="HAS_AWARD">Có đạt giải thưởng (${totalWithAward})</option>` +
    `<option value="NO_AWARD">Không có giải thưởng (${rawRecords.length - totalWithAward})</option>` +
    sortedAwards.map(([aw, cnt]) => `<option value="${aw.replace(/"/g, '&quot;')}">Giải: ${aw} (${cnt})</option>`).join('');

  awardRankSel.innerHTML =
    `<option value="ALL">Tất cả hạng giải thưởng (${totalWithAward})</option>` +
    sortedAwards.map(([aw, cnt]) => `<option value="${aw.replace(/"/g, '&quot;')}">${aw} (${cnt})</option>`).join('');
}

function initPage() {
  buildLecturerSuggestions();
  populateDynamicCategoryDropdown('allCategoryFilter', rawRecords, 'Tất cả Loại / Hạng');
  populateAllExtraFilters();
  renderOverview();
  renderUnitButtons();
  renderAllTable();
  renderFundingTable();
  renderAwardTable();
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
    document.getElementById('emptyNoticeTitle').textContent = `Hiện tại Quý thầy/cô (${rawInput}) chưa có dữ liệu sản phẩm khoa học được ghi nhận trong hệ thống (giai đoạn 2026–2027).`;
    document.getElementById('personalEmptyNotice').classList.remove('hidden');
    return;
  }

  currentPersonalBaseRecords = records;
  const sample = records.find(r => (targetMsns && normText(r.msns) === targetMsns) || (targetName && cleanPersonName(r.author).includes(targetName))) || records[0];
  const displayName = forcedProfile ? forcedProfile.author : (sample ? sample.author : rawInput);
  const displayMsns = forcedProfile ? forcedProfile.msns : (sample ? sample.msns : '');
  const displayUnit = forcedProfile ? forcedProfile.unit : (sample ? sample.unit : '');

  currentPersonalFilename = `HoSo_NCKH_${displayMsns || cleanPersonName(displayName).replace(/\s+/g, '_')}`;
  currentPersonalTransferTag = `NCKH ${displayMsns || displayName} - Zalo [SDT]`;

  document.getElementById('personalResultArea').classList.remove('hidden');
  document.getElementById('pNameTitle').textContent = displayName;
  document.getElementById('pMetaSub').textContent = `${displayMsns ? 'MSNS: ' + displayMsns + ' • ' : ''}Đơn vị: ${displayUnit || 'Chưa cập nhật'}`;

  populateDynamicCategoryDropdown('personalCategoryFilter', records, 'Tất cả Loại / Hạng cá nhân');
  renderDynamicCategoryCards('pDynamicTypeCards', records);

  const catMap = {};
  records.forEach(r => { catMap[r.categoryName] = (catMap[r.categoryName] || 0) + 1; });
  const catEntries = Object.entries(catMap).sort((a, b) => b[1] - a[1]);

  document.getElementById('pTotal').textContent = records.length;
  document.getElementById('pRoleSplit').textContent = `Chính: ${mainCount} | ĐTG: ${coCount}`;
  document.getElementById('pTypeCount').textContent = catEntries.length;
  document.getElementById('pTopTypeNote').textContent = catEntries.length ? `Nhiều nhất: ${catEntries[0][0]}` : '-';
  document.getElementById('pHours').textContent = formatHours(records.reduce((s, r) => s + r.hours, 0));
  document.getElementById('pSharedHoursNote').textContent = `Chia ĐTG: ${formatHours(records.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('pAccepted').textContent = `${records.filter(r => isAcceptedStatus(r.status)).length} sản phẩm`;
  document.getElementById('pMoneyNote').textContent = `Kinh phí: ${formatMoney(records.reduce((s, r) => s + r.payment, 0))}`;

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
      <td class="px-3 py-2.5 whitespace-nowrap">${getSheetBadge(r.sheetName)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 text-slate-900 font-medium">${r.title}</td>
      <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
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

  const acceptedCount = rawRecords.filter(r => isAcceptedStatus(r.status)).length;
  const pendingAcceptCount = total - acceptedCount;
  const totalMoney = rawRecords.reduce((s, r) => s + r.payment, 0);
  const paidAmountCount = rawRecords.filter(r => r.payment > 0).length;
  const regOnlyCount = rawRecords.filter(r => r.payment === 0 && hasFundingEntry(r)).length;

  document.getElementById('ovTotal').textContent = `${total} sản phẩm`;
  document.getElementById('ovUnique').textContent = `${new Set(rawRecords.map(r => r.title.toLowerCase().trim()).filter(Boolean)).size} tên không trùng`;
  document.getElementById('ovFacNnc').textContent = `${facRecords.length} / ${nncRecords.length}${otherUnitCount > 0 ? ' / ' + otherUnitCount : ''}`;
  document.getElementById('ovHours').textContent = formatHours(rawRecords.reduce((s, r) => s + r.hours, 0));
  document.getElementById('ovSharedHours').textContent = `Chia ĐTG: ${formatHours(rawRecords.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('ovAccepted').textContent = `${acceptedCount} sản phẩm`;
  document.getElementById('ovPendingAccept').textContent = `Chưa nghiệm thu: ${pendingAcceptCount} SP`;
  document.getElementById('ovMoney').textContent = formatMoney(totalMoney);
  document.getElementById('ovMoneyDetail').textContent = `${paidAmountCount} SP có số tiền • ${regOnlyCount} SP ĐK`;

  document.getElementById('badgeFacCount').textContent = `Tổng: ${facRecords.length} SP`;
  document.getElementById('badgeNncCount').textContent = `Tổng: ${nncRecords.length} SP`;
  document.getElementById('dynamicTypeCountBadge').textContent = `${dynamicCategoryList.length} loại hình`;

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
    grid.className = 'grid grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-3.5';
  } else {
    grid.className = 'grid grid-cols-2 lg:grid-cols-4 gap-3.5';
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

  populateDynamicCategoryDropdown('unitCategoryFilter', records, 'Tất cả Loại / Hạng của đơn vị');
  renderDynamicCategoryCards('uDynamicTypeCards', records);

  const catMap = {};
  records.forEach(r => { catMap[r.categoryName] = (catMap[r.categoryName] || 0) + 1; });
  const catEntries = Object.entries(catMap).sort((a, b) => b[1] - a[1]);

  document.getElementById('uTotal').textContent = records.length;
  document.getElementById('uMemberNote').textContent = `${authorsCount} thành viên tham gia`;
  document.getElementById('uTypeCount').textContent = catEntries.length;
  document.getElementById('uTopTypeNote').textContent = catEntries.length ? `Nhiều nhất: ${catEntries[0][0]}` : '-';
  document.getElementById('uHours').textContent = formatHours(records.reduce((s, r) => s + r.hours, 0));
  document.getElementById('uSharedHours').textContent = `Chia ĐTG: ${formatHours(records.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('uAccepted').textContent = `${records.filter(r => isAcceptedStatus(r.status)).length} sản phẩm`;
  document.getElementById('uMoney').textContent = `Kinh phí: ${formatMoney(records.reduce((s, r) => s + r.payment, 0))}`;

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

  document.getElementById('uChart2Title').textContent = `Cơ cấu theo cột Loại / Hạng — ${unitName}`;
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
    tbody.innerHTML = `<tr><td colspan="13" class="px-4 py-6 text-center text-slate-400">Đơn vị này chưa ghi nhận sản phẩm thuộc loại đã chọn.</td></tr>`;
  } else {
    tbody.innerHTML = filtered.map((r, i) => `
      <tr class="hover:bg-slate-50">
        <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${i + 1}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getSheetBadge(r.sheetName)}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
        <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
        <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
        <td class="px-3 py-2.5 text-slate-800">${r.title}</td>
        <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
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
  const awardVal = document.getElementById('allAwardFilter').value;
  const q = normText(document.getElementById('allSearchInput').value);

  const list = rawRecords.filter(r => {
    if (sheetVal !== 'ALL' && (r.sheetName || 'Khác') !== sheetVal) return false;
    if (uGroup === 'FACULTY' && r.unitType !== 'FACULTY') return false;
    if (uGroup === 'NNC' && r.unitType !== 'NNC') return false;
    if (uGroup === 'OTHER_UNIT' && (r.unitType === 'FACULTY' || r.unitType === 'NNC')) return false;
    if (cat !== 'ALL' && r.categoryName !== cat) return false;

    const hasAw = hasAwardEntry(r);
    if (awardVal === 'HAS_AWARD' && !hasAw) return false;
    if (awardVal === 'NO_AWARD' && hasAw) return false;
    if (!['ALL', 'HAS_AWARD', 'NO_AWARD'].includes(awardVal) && String(r.award || '').trim() !== awardVal) return false;

    if (q && !normText(`${r.msns} ${r.author} ${r.unit} ${r.title} ${r.venue} ${r.categoryName} ${r.award} ${r.coAuthorsDntu} ${r.note}`).includes(q)) return false;
    return true;
  });

  currentAllFilteredRecords = list;
  document.getElementById('allTableCount').textContent = `${list.length} bản ghi`;
  document.getElementById('allTableBody').innerHTML = list.map((r, i) => `
    <tr class="hover:bg-slate-50">
      <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${r.stt || i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getSheetBadge(r.sheetName)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 text-slate-600 whitespace-nowrap">${getUnitGroupLabel(r)}</td>
      <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
      <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.unit}</td>
      <td class="px-3 py-2.5 text-slate-800">${r.title}</td>
      <td class="px-3 py-2.5 italic text-slate-600">${r.venue}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getAwardBadge(r.award)}</td>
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
document.getElementById('allAwardFilter').addEventListener('change', renderAllTable);
document.getElementById('allSearchInput').addEventListener('input', renderAllTable);

/* ================= MỤC V: BẢNG TRÍCH XUẤT RIÊNG SẢN PHẨM CÓ KINH PHÍ ================= */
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

/* ================= MỤC VI: THỐNG KÊ GIẢI THƯỞNG CUỐI NĂM ================= */
function renderAwardTable() {
  const rankVal = document.getElementById('awardRankFilter').value;
  const baseAwards = rawRecords.filter(hasAwardEntry);

  const list = baseAwards.filter(r => rankVal === 'ALL' || String(r.award || '').trim() === rankVal);
  currentAwardFilteredRecords = list;

  const totalHours = list.reduce((s, r) => s + r.hours, 0);
  document.getElementById('awardTableSummary').textContent =
    `${list.length} sản phẩm đạt giải thưởng — Tổng số tiết NCKH: ${formatHours(totalHours)} tiết`;

  const tbody = document.getElementById('awardTableBody');
  if (!list.length) {
    tbody.innerHTML = `<tr><td colspan="12" class="px-4 py-6 text-center text-slate-400">Chưa ghi nhận sản phẩm đạt giải thưởng trong dữ liệu.</td></tr>`;
    return;
  }

  tbody.innerHTML = list.map((r, i) => `
    <tr class="hover:bg-amber-50/30">
      <td class="px-3 py-2.5 text-slate-500 whitespace-nowrap">${i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getAwardBadge(r.award)}</td>
      <td class="px-3 py-2.5 font-mono text-slate-600 whitespace-nowrap">${r.msns}</td>
      <td class="px-3 py-2.5 font-medium text-slate-900">${r.author}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.unit}</td>
      <td class="px-3 py-2.5 italic text-slate-700">${r.venue}</td>
      <td class="px-3 py-2.5 text-slate-900 font-medium">${r.title}</td>
      <td class="px-3 py-2.5 text-slate-700">${r.role}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-slate-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-slate-500">${r.note}</td>
    </tr>
  `).join('');
}

document.getElementById('awardRankFilter').addEventListener('change', renderAwardTable);

/* ================= MODAL ỦNG HỘ NÂNG CẤP HỆ THỐNG & TẢI TỆP CSV ================= */
function logDownloadEvent(actionLabel) {
  if (!SAFE_CONFIG.LOG_WEBHOOK_URL) return;
  fetch(SAFE_CONFIG.LOG_WEBHOOK_URL, {
    method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      type: pendingCsvDownload ? pendingCsvDownload.reportType : 'Ung ho',
      target: pendingCsvDownload ? pendingCsvDownload.transferTag : 'Ung ho he thong',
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
  const headers = ['STT','Sheet','Loại / Hạng','Khối đơn vị','MSNS','Họ và tên / Tác giả','Đơn vị','Tên bài báo / Sản phẩm','Tạp chí / Cuộc thi / Hội thảo','Giải thưởng','IF','Vai trò','Số tiết NCKH','Số tiết chia ĐTG','Tính tiền (VNĐ)','Thời gian công bố','ISSN/ISBN','Tình trạng','Đồng tác giả DNTU','Tác giả sinh viên','Ghi chú'];
  const rows = records.map((r, i) => [
    r.stt || i + 1, r.sheetName, r.categoryName, getUnitGroupLabel(r), r.msns, r.author, r.unit,
    r.title, r.venue, r.award || '', r.ifScore, r.role,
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
document.getElementById('btnExportFundingCsv').addEventListener('click', () => openDonateModal(currentFundingFilteredRecords, 'DanhMuc_SanPham_KinhPhi_DNTU', 'NCKH Kinh phi - Zalo [SDT]', 'Kinh phí'));
document.getElementById('btnExportAwardCsv').addEventListener('click', () => openDonateModal(currentAwardFilteredRecords, 'DanhMuc_GiaiThuong_NCKH_DNTU', 'NCKH Giai thuong - Zalo [SDT]', 'Giải thưởng'));
document.getElementById('btnFooterDonate').addEventListener('click', () => openDonateModal(null, null, 'Ung ho nang cap he thong - Zalo [SDT]', 'Footer'));
document.getElementById('btnCloseDonateModal').addEventListener('click', closeDonateModal);
document.getElementById('donateModal').addEventListener('click', (e) => { if (e.target.id === 'donateModal') closeDonateModal(); });

function scheduleAutoDonatePopup() {
  const delayMs = (SAFE_CONFIG.AUTO_POPUP_SECONDS || 60) * 1000;
  setTimeout(() => {
    const modal = document.getElementById('donateModal');
    if (modal && modal.classList.contains('hidden') && !sessionStorage.getItem('dntu_auto_donate_shown')) {
      sessionStorage.setItem('dntu_auto_donate_shown', '1');
      openDonateModal(null, null, 'Ung ho nang cap he thong - Zalo [SDT]', 'Auto1Min');
    }
  }, delayMs);
}

window.addEventListener('DOMContentLoaded', () => {
  loadFromRepo();
  scheduleAutoDonatePopup();
});
