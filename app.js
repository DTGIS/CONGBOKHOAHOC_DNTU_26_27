const SAFE_CONFIG = (typeof APP_CONFIG !== 'undefined') ? APP_CONFIG : {
  FILE_EXCEL_CANDIDATES: ['Tonghopsanpham_26_27.xlsx', 'Tonghopsanpham_26_27.xls'],
  MOMO_PHONE: '0372251694',
  ZALO_PHONE: '0372251694',
  MOMO_QR_IMAGE: 'momo_qr.jpg',
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIPDNTU'],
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

const COLOR_ISI = '#1e3a8a';
const COLOR_SCOPUS = '#0d9488';
const COLOR_HDGSNN = '#059669';
const COLOR_DNTU = '#7c3aed';
const COLOR_CONF = '#d97706';
const COLOR_AWARD = '#e11d48';
const COLOR_OTHER_DOM = '#64748b';

const PALETTE_MULTI = ['#1e3a8a', '#0d9488', '#059669', '#7c3aed', '#d97706', '#e11d48', '#0284c7', '#64748b'];

let rawRecords = [];
let currentPersonalBaseRecords = [];
let currentPersonalFilteredRecords = [];
let currentPersonalFilename = 'HoSo_CaNhan';
let currentPersonalTransferTag = 'NCKH Ca nhan';

let currentUnitBaseRecords = [];
let currentUnitFilteredRecords = [];
let currentUnitFilename = 'ThongKe_DonVi';
let currentUnitTransferTag = 'NCKH Don vi';

let currentAllFilteredRecords = [];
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

function mapSheetRow(row, sheetMode, sheetLabel) {
  const hoursRaw = String(getField(row, ['Số tiết NCKH', 'Số tiết', 'So tiet NCKH', 'So tiet']) || '').trim();
  const sharedHoursRaw = String(getField(row, ['Số tiết chia đồng tác giả DNTU', 'Số tiết chia ĐTG', 'So tiet chia dong tac gia DNTU']) || '').trim();
  const paymentRaw = String(getField(row, ['Tính tiền (nếu có)', 'Tính tiền', 'Tinh tien']) || '').trim();

  if (sheetMode === 'LOAI2') {
    const author = String(getField(row, ['Tác giả', 'Họ và Tên', 'Họ Và Tên']) || '').trim();
    const product = String(getField(row, ['Sản phẩm', 'Tên bài', 'Tên sản phẩm']) || '').trim();
    const eventName = String(getField(row, ['Tên Cuộc thi/Hội thảo', 'Tên cuộc thi / Hội thảo', 'Tên tạp chí']) || '').trim();
    if (!author && !product && !eventName) return null;

    const rawType = String(getField(row, ['Loại', 'Loại/Hạng']) || '').trim();
    const award = String(getField(row, ['Giải thưởng (nếu có)', 'Giải thưởng']) || '').trim();
    const combinedType = normText(`${rawType} ${eventName} ${award}`);
    const isConf = combinedType.includes('hoi thao') || combinedType.includes('hoi nghi') || combinedType.includes('conference') || combinedType.includes('ky yeu');
    const subType = isConf ? 'CONFERENCE' : 'AWARD_OTHER';

    const { unitType, unitName } = classifyUnit(getField(row, ['Khoa', 'Đơn vị', 'Đơn Vị']));
    return {
      majorGroup: 'LOAI2',
      subType,
      sheetName: sheetLabel,
      stt: String(getField(row, ['STT']) || '').trim(),
      msns: String(getField(row, ['MSNS']) || '').trim(),
      author: author || 'Chưa rõ',
      unitType, unit: unitName,
      title: product || eventName || rawType || 'Sản phẩm NCKH',
      venue: eventName || rawType,
      ifScore: '',
      role: String(getField(row, ['Vai trò']) || '').trim() || 'Chưa rõ',
      rankOrAward: award || rawType || (isConf ? 'Báo cáo hội thảo' : 'Sản phẩm khác'),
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
  const { unitType, unitName } = classifyUnit(getField(row, ['Đơn vị', 'Đơn Vị', 'Khoa']));

  let majorGroup = 'INTL';
  let subType = sheetMode;
  if (sheetMode === 'LOAI1_KHAC') {
    majorGroup = 'LOAI1_KHAC';
    const comb = normText(`${rawRank} ${journal}`);
    if (comb.includes('dntu') || comb.includes('cong nghe dong nai')) subType = 'DNTU';
    else if (comb.includes('hdgsnn') || comb.includes('gsnn') || comb.includes('hoi dong giao su') || comb.includes('tinh diem')) subType = 'HDGSNN';
    else subType = 'OTHER_DOM';
  }

  return {
    majorGroup,
    subType,
    sheetName: sheetLabel,
    stt: String(getField(row, ['STT']) || '').trim(),
    msns: String(getField(row, ['MSNS']) || '').trim(),
    author: author || 'Chưa rõ',
    unitType, unit: unitName,
    title,
    venue: journal,
    ifScore: String(getField(row, ['IF']) || '').trim(),
    role: String(getField(row, ['Vai trò']) || '').trim() || 'Chưa rõ',
    rankOrAward: rawRank || getCategoryLabelByCode(subType),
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
    if (r.unitType === 'FACULTY' || r.unitType === 'NNC') {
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

async function loadFromRepo() {
  const statusEl = document.getElementById('loadStatus');
  for (const url of SAFE_CONFIG.FILE_EXCEL_CANDIDATES) {
    try {
      const res = await fetch(`${url}?v=${Date.now()}`);
      if (res.ok) {
        const rows = parseSingleWorkbook(await res.arrayBuffer());
        enrichMissingUnits(rows);
        rawRecords = rows;
        const isi = rows.filter(x => x.subType === 'ISI').length;
        const sco = rows.filter(x => x.subType === 'SCOPUS').length;
        const l1 = rows.filter(x => x.majorGroup === 'LOAI1_KHAC').length;
        const l2 = rows.filter(x => x.majorGroup === 'LOAI2').length;
        statusEl.textContent = `Đã đồng bộ ${rows.length} SP (ISI: ${isi} | Scopus: ${sco} | Loại 1 khác: ${l1} | Loại 2: ${l2})`;
        initPage();
        return;
      }
    } catch (e) {}
  }
  statusEl.textContent = 'Chưa tải được tự động — Bấm "Chọn tệp Excel cục bộ" để nạp Tonghopsanpham_26_27.xlsx';
  renderUnitButtons();
}

document.getElementById('manualFiles').addEventListener('change', async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const rows = parseSingleWorkbook(await file.arrayBuffer());
  enrichMissingUnits(rows);
  rawRecords = rows;
  document.getElementById('loadStatus').textContent = `Đã nạp ${file.name}: ${rows.length} sản phẩm`;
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

function initPage() {
  buildLecturerSuggestions();
  renderOverview();
  renderUnitButtons();
  renderAllTable();
}

function getCategoryLabelByCode(code) {
  if (code === 'ISI') return 'Quốc tế (ISI)';
  if (code === 'SCOPUS') return 'Quốc tế (Scopus)';
  if (code === 'HDGSNN') return 'Tạp chí HĐGSNN';
  if (code === 'DNTU') return 'Tạp chí DNTU';
  if (code === 'CONFERENCE') return 'Hội thảo (TN & QT)';
  if (code === 'AWARD_OTHER') return 'Giải thưởng / SP khác';
  return 'Tạp chí khác (Loại 1)';
}

function getCategoryBadge(r) {
  if (r.subType === 'ISI') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-blue-100 text-blue-900">Quốc tế (ISI)</span>`;
  if (r.subType === 'SCOPUS') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-teal-100 text-teal-900">Quốc tế (Scopus)</span>`;
  if (r.subType === 'HDGSNN') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-emerald-100 text-emerald-900">Tạp chí HĐGSNN</span>`;
  if (r.subType === 'DNTU') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-purple-100 text-purple-900">Tạp chí DNTU</span>`;
  if (r.subType === 'CONFERENCE') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-amber-100 text-amber-900">Hội thảo (TN & QT)</span>`;
  if (r.subType === 'AWARD_OTHER') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-rose-100 text-rose-900">Giải thưởng / SP khác</span>`;
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-slate-200 text-slate-800">Tạp chí khác</span>`;
}

function getUnitGroupLabel(r) {
  if (r.unitType === 'FACULTY') return 'Khoa';
  if (r.unitType === 'NNC') return 'NNC';
  if (r.unitType === 'OTHER_UNIT') return 'Đơn vị khác';
  return '-';
}

function buildStackedDatasets(items, filterFn) {
  return [
    { label: 'ISI', data: items.map(it => rawRecords.filter(r => filterFn(r, it) && r.subType === 'ISI').length), backgroundColor: COLOR_ISI },
    { label: 'Scopus', data: items.map(it => rawRecords.filter(r => filterFn(r, it) && r.subType === 'SCOPUS').length), backgroundColor: COLOR_SCOPUS },
    { label: 'HĐGSNN', data: items.map(it => rawRecords.filter(r => filterFn(r, it) && r.subType === 'HDGSNN').length), backgroundColor: COLOR_HDGSNN },
    { label: 'Tạp chí DNTU', data: items.map(it => rawRecords.filter(r => filterFn(r, it) && r.subType === 'DNTU').length), backgroundColor: COLOR_DNTU },
    { label: 'Hội thảo', data: items.map(it => rawRecords.filter(r => filterFn(r, it) && r.subType === 'CONFERENCE').length), backgroundColor: COLOR_CONF },
    { label: 'Giải thưởng/Khác', data: items.map(it => rawRecords.filter(r => filterFn(r, it) && (r.subType === 'AWARD_OTHER' || r.subType === 'OTHER_DOM')).length), backgroundColor: COLOR_AWARD }
  ];
}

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
          class="px-3 py-1.5 bg-white border border-amber-300 hover:border-blue-900 rounded text-xs font-medium text-gray-800">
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
  document.getElementById('personalCategoryFilter').value = 'ALL';

  const isiCount = records.filter(r => r.subType === 'ISI').length;
  const scopusCount = records.filter(r => r.subType === 'SCOPUS').length;
  const hdgsnnCount = records.filter(r => r.subType === 'HDGSNN').length;
  const dntuCount = records.filter(r => r.subType === 'DNTU').length;
  const otherDomCount = records.filter(r => r.subType === 'OTHER_DOM').length;
  const confCount = records.filter(r => r.subType === 'CONFERENCE').length;
  const awardCount = records.filter(r => r.subType === 'AWARD_OTHER').length;

  document.getElementById('pTotal').textContent = records.length;
  document.getElementById('pRoleSplit').textContent = `Chính: ${mainCount} | ĐTG: ${coCount}`;
  document.getElementById('pIntl').textContent = isiCount + scopusCount;
  document.getElementById('pIntlSplit').textContent = `ISI: ${isiCount} | Scopus: ${scopusCount}`;
  document.getElementById('pLoai1').textContent = hdgsnnCount + dntuCount + otherDomCount;
  document.getElementById('pLoai1Split').textContent = `HĐGSNN: ${hdgsnnCount} | DNTU: ${dntuCount}`;
  document.getElementById('pLoai2').textContent = confCount + awardCount;
  document.getElementById('pLoai2Split').textContent = `HT: ${confCount} | GT/Khác: ${awardCount}`;
  document.getElementById('pHours').textContent = formatHours(records.reduce((s, r) => s + r.hours, 0));
  document.getElementById('pSharedHoursNote').textContent = `Chia ĐTG: ${formatHours(records.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('pAccepted').textContent = records.filter(r => isAcceptedStatus(r.status)).length;
  document.getElementById('pMoneyNote').textContent = `Kinh phí: ${formatMoney(records.reduce((s, r) => s + r.payment, 0))}`;

  const catMap = {};
  records.forEach(r => { const lbl = getCategoryLabelByCode(r.subType); catMap[lbl] = (catMap[lbl] || 0) + 1; });
  const catEntries = Object.entries(catMap);
  renderChart('chartPersonalType', {
    type: 'doughnut',
    data: { labels: catEntries.map(e => e[0]), datasets: [{ data: catEntries.map(e => e[1]), backgroundColor: PALETTE_MULTI, borderWidth: 1.5, borderColor: '#ffffff' }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 11, font: { size: 11 } } } } }
  });

  const hoursMap = {};
  records.forEach(r => { const lbl = getCategoryLabelByCode(r.subType); hoursMap[lbl] = (hoursMap[lbl] || 0) + r.hours; });
  const hoursEntries = Object.entries(hoursMap);
  renderChart('chartPersonalHours', {
    type: 'bar',
    data: { labels: hoursEntries.map(e => e[0]), datasets: [{ label: 'Số tiết NCKH', data: hoursEntries.map(e => e[1]), backgroundColor: PALETTE_MULTI, borderRadius: 4 }] },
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
  const filtered = currentPersonalBaseRecords.filter(r => {
    if (cat === 'ALL') return true;
    if (cat === 'AWARD_OTHER') return r.subType === 'AWARD_OTHER' || r.subType === 'OTHER_DOM';
    return r.subType === cat;
  });
  currentPersonalFilteredRecords = filtered;
  document.getElementById('pTableTitle').textContent = `Danh mục sản phẩm cá nhân (${filtered.length} bản ghi)`;
  document.getElementById('personalTableBody').innerHTML = filtered.map((r, i) => `
    <tr class="hover:bg-slate-50">
      <td class="px-3 py-2.5 text-gray-500 whitespace-nowrap">${i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 text-gray-900 font-medium">${r.title}</td>
      <td class="px-3 py-2.5 italic text-gray-600">${r.venue}</td>
      <td class="px-3 py-2.5 text-gray-800">${r._personalRole}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.rankOrAward}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-right text-gray-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.pubTime}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-gray-500">${r.note}</td>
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

function renderOverview() {
  const total = rawRecords.length;
  const facList = getFacultyList();
  const facRecords = rawRecords.filter(r => r.unitType === 'FACULTY');
  const nncRecords = rawRecords.filter(r => r.unitType === 'NNC');
  const nncList = getNncList();

  const isiCount = rawRecords.filter(r => r.subType === 'ISI').length;
  const scopusCount = rawRecords.filter(r => r.subType === 'SCOPUS').length;
  const hdgsnnCount = rawRecords.filter(r => r.subType === 'HDGSNN').length;
  const dntuCount = rawRecords.filter(r => r.subType === 'DNTU').length;
  const otherDomCount = rawRecords.filter(r => r.subType === 'OTHER_DOM').length;
  const confCount = rawRecords.filter(r => r.subType === 'CONFERENCE').length;
  const awardCount = rawRecords.filter(r => r.subType === 'AWARD_OTHER').length;

  document.getElementById('ovTotal').textContent = total;
  document.getElementById('ovUnique').textContent = `${new Set(rawRecords.map(r => r.title.toLowerCase().trim()).filter(Boolean)).size} tên không trùng`;
  document.getElementById('ovIntl').textContent = isiCount + scopusCount;
  document.getElementById('ovIntlSplit').textContent = `ISI: ${isiCount} | Scopus: ${scopusCount}`;
  document.getElementById('ovLoai1').textContent = hdgsnnCount + dntuCount + otherDomCount;
  document.getElementById('ovLoai1Split').textContent = `HĐGSNN: ${hdgsnnCount} | DNTU: ${dntuCount}`;
  document.getElementById('ovLoai2').textContent = confCount + awardCount;
  document.getElementById('ovLoai2Split').textContent = `HT: ${confCount} | GT/Khác: ${awardCount}`;
  document.getElementById('ovFacNnc').textContent = `${facRecords.length} / ${nncRecords.length}`;
  document.getElementById('ovHours').textContent = formatHours(rawRecords.reduce((s, r) => s + r.hours, 0));
  document.getElementById('ovSharedHours').textContent = `Chia ĐTG: ${formatHours(rawRecords.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('ovAccepted').textContent = `${rawRecords.filter(r => isAcceptedStatus(r.status)).length} bài`;
  document.getElementById('ovMoney').textContent = formatMoney(rawRecords.reduce((s, r) => s + r.payment, 0));

  document.getElementById('badgeFacCount').textContent = `Tổng: ${facRecords.length} SP`;
  document.getElementById('badgeNncCount').textContent = `Tổng: ${nncRecords.length} SP`;

  renderChart('chartOvFaculties', {
    type: 'bar',
    data: {
      labels: facList.map(f => f.replace(/^Khoa\s+/i, '')),
      datasets: buildStackedDatasets(facList, (r, f) => r.unit === f)
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, ticks: { precision: 0 } } } }
  });

  renderChart('chartOvNnc', {
    type: 'bar',
    data: {
      labels: nncList.length ? nncList : ['Chưa có dữ liệu NNC'],
      datasets: buildStackedDatasets(nncList, (r, n) => r.unit === n)
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, beginAtZero: true, ticks: { precision: 0 } }, y: { stacked: true, grid: { display: false } } } }
  });

  const catOrder = ['ISI', 'SCOPUS', 'HDGSNN', 'DNTU', 'CONFERENCE', 'AWARD_OTHER', 'OTHER_DOM'];
  const catLabels = catOrder.map(c => getCategoryLabelByCode(c));
  const catCounts = catOrder.map(c => rawRecords.filter(r => r.subType === c).length);
  renderChart('chartOvTypeShare', {
    type: 'doughnut',
    data: {
      labels: catLabels.filter((_, idx) => catCounts[idx] > 0),
      datasets: [{ data: catCounts.filter(v => v > 0), backgroundColor: [COLOR_ISI, COLOR_SCOPUS, COLOR_HDGSNN, COLOR_DNTU, COLOR_CONF, COLOR_AWARD, COLOR_OTHER_DOM].filter((_, idx) => catCounts[idx] > 0), borderWidth: 1.5, borderColor: '#ffffff' }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'right', labels: { boxWidth: 12 } } } }
  });

  const catHours = catOrder.map(c => rawRecords.filter(r => r.subType === c).reduce((s, r) => s + r.hours, 0));
  renderChart('chartOvStatusHours', {
    type: 'bar',
    data: {
      labels: catLabels.filter((_, idx) => catHours[idx] > 0 || catCounts[idx] > 0),
      datasets: [{
        label: 'Tổng số tiết NCKH',
        data: catHours.filter((_, idx) => catHours[idx] > 0 || catCounts[idx] > 0),
        backgroundColor: [COLOR_ISI, COLOR_SCOPUS, COLOR_HDGSNN, COLOR_DNTU, COLOR_CONF, COLOR_AWARD, COLOR_OTHER_DOM].filter((_, idx) => catHours[idx] > 0 || catCounts[idx] > 0),
        borderRadius: 4
      }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true } } }
  });
}

function renderUnitButtons() {
  document.getElementById('facultyButtons').innerHTML = getFacultyList().map(f => {
    const count = rawRecords.filter(r => r.unit === f).length;
    const isActive = selectedUnit === f;
    return `<button onclick="openUnitStats('${f.replace(/'/g, "\\'")}', 'FACULTY')" class="px-3.5 py-2 rounded text-xs font-medium border transition ${isActive ? 'bg-blue-900 text-white border-blue-900 shadow-sm' : 'bg-white text-gray-700 border-gray-300 hover:border-blue-900 hover:text-blue-900'}">${f} (${count})</button>`;
  }).join('');

  const nncList = getNncList();
  document.getElementById('nncButtons').innerHTML = !nncList.length
    ? `<span class="text-xs text-gray-500">Chưa ghi nhận Nhóm nghiên cứu nào trong cột Đơn vị.</span>`
    : nncList.map(n => {
        const count = rawRecords.filter(r => r.unit === n).length;
        const isActive = selectedUnit === n;
        return `<button onclick="openUnitStats('${n.replace(/'/g, "\\'")}', 'NNC')" class="px-3.5 py-2 rounded text-xs font-medium border transition ${isActive ? 'bg-indigo-700 text-white border-indigo-700 shadow-sm' : 'bg-white text-gray-700 border-gray-300 hover:border-indigo-700 hover:text-indigo-700'}">${n} (${count})</button>`;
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
  document.getElementById('unitCategoryFilter').value = 'ALL';

  document.getElementById('uBadge').textContent = unitType === 'FACULTY' ? 'BÁO CÁO KHỐI KHOA' : 'BÁO CÁO NHÓM NGHIÊN CỨU (NNC)';
  document.getElementById('uSubjectTitle').textContent = unitName;
  const authorsCount = new Set(records.map(r => (r.msns || cleanPersonName(r.author)))).size;
  document.getElementById('uSubjectSub').textContent = `Tổng số ${authorsCount} thành viên có sản phẩm NCKH trong giai đoạn`;

  const isiCount = records.filter(r => r.subType === 'ISI').length;
  const scopusCount = records.filter(r => r.subType === 'SCOPUS').length;
  const hdgsnnCount = records.filter(r => r.subType === 'HDGSNN').length;
  const dntuCount = records.filter(r => r.subType === 'DNTU').length;
  const otherDomCount = records.filter(r => r.subType === 'OTHER_DOM').length;
  const confCount = records.filter(r => r.subType === 'CONFERENCE').length;
  const awardCount = records.filter(r => r.subType === 'AWARD_OTHER').length;

  document.getElementById('uTotal').textContent = records.length;
  document.getElementById('uMemberNote').textContent = `${authorsCount} thành viên tham gia`;
  document.getElementById('uIntl').textContent = isiCount + scopusCount;
  document.getElementById('uIntlSplit').textContent = `ISI: ${isiCount} | Scopus: ${scopusCount}`;
  document.getElementById('uLoai1').textContent = hdgsnnCount + dntuCount + otherDomCount;
  document.getElementById('uLoai1Split').textContent = `HĐGSNN: ${hdgsnnCount} | DNTU: ${dntuCount}`;
  document.getElementById('uLoai2').textContent = confCount + awardCount;
  document.getElementById('uLoai2Split').textContent = `HT: ${confCount} | GT/Khác: ${awardCount}`;
  document.getElementById('uHours').textContent = formatHours(records.reduce((s, r) => s + r.hours, 0));
  document.getElementById('uSharedHours').textContent = `Chia ĐTG: ${formatHours(records.reduce((s, r) => s + r.sharedHours, 0))}`;
  document.getElementById('uAccepted').textContent = `${records.filter(r => isAcceptedStatus(r.status)).length} bài`;
  document.getElementById('uMoney').textContent = formatMoney(records.reduce((s, r) => s + r.payment, 0));

  document.getElementById('uChart1Title').textContent = `Sản phẩm NCKH theo Thành viên — ${unitName}`;
  const authorTotals = {};
  records.forEach(r => { authorTotals[r.author] = (authorTotals[r.author] || 0) + 1; });
  const sortedAuthors = Object.entries(authorTotals).sort((a, b) => b[1] - a[1]).map(e => e[0]);

  renderChart('chartUnit1', {
    type: 'bar',
    data: {
      labels: sortedAuthors.length ? sortedAuthors : ['Chưa có dữ liệu'],
      datasets: buildStackedDatasets(sortedAuthors, (r, authorName) => r.unit === unitName && r.author === authorName)
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, beginAtZero: true, ticks: { precision: 0 } }, y: { stacked: true, grid: { display: false } } } }
  });

  document.getElementById('uChart2Title').textContent = `Cơ cấu Phân loại Sản phẩm — ${unitName}`;
  const catMap = {};
  records.forEach(r => { const lbl = getCategoryLabelByCode(r.subType); catMap[lbl] = (catMap[lbl] || 0) + 1; });
  const catEntries = Object.entries(catMap);
  renderChart('chartUnit2', {
    type: 'doughnut',
    data: { labels: catEntries.length ? catEntries.map(e => e[0]) : ['Chưa có dữ liệu'], datasets: [{ data: catEntries.length ? catEntries.map(e => e[1]) : [1], backgroundColor: catEntries.length ? PALETTE_MULTI : ['#e5e7eb'], borderWidth: 1.5, borderColor: '#ffffff' }] },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 12 } } } }
  });

  renderUnitTableRows();
};

function renderUnitTableRows() {
  const cat = document.getElementById('unitCategoryFilter').value;
  const filtered = currentUnitBaseRecords.filter(r => {
    if (cat === 'ALL') return true;
    if (cat === 'AWARD_OTHER') return r.subType === 'AWARD_OTHER' || r.subType === 'OTHER_DOM';
    return r.subType === cat;
  });
  currentUnitFilteredRecords = filtered;

  const tbody = document.getElementById('unitTableBody');
  if (!filtered.length) {
    tbody.innerHTML = `<tr><td colspan="13" class="px-4 py-6 text-center text-gray-400">Đơn vị này chưa ghi nhận sản phẩm thuộc loại đã chọn.</td></tr>`;
  } else {
    tbody.innerHTML = filtered.map((r, i) => `
      <tr class="hover:bg-slate-50">
        <td class="px-3 py-2.5 text-gray-500 whitespace-nowrap">${i + 1}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
        <td class="px-3 py-2.5 font-mono text-gray-600 whitespace-nowrap">${r.msns}</td>
        <td class="px-3 py-2.5 font-medium text-gray-900">${r.author}</td>
        <td class="px-3 py-2.5 text-gray-800">${r.title}</td>
        <td class="px-3 py-2.5 italic text-gray-600">${r.venue}</td>
        <td class="px-3 py-2.5 text-gray-700">${r.role}</td>
        <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.rankOrAward}</td>
        <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
        <td class="px-3 py-2.5 text-right text-gray-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
        <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.status}</td>
        <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsDntu}</td>
        <td class="px-3 py-2.5 text-gray-500">${r.note}</td>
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

function renderAllTable() {
  const uGroup = document.getElementById('allUnitGroupFilter').value;
  const cat = document.getElementById('allCategoryFilter').value;
  const q = normText(document.getElementById('allSearchInput').value);

  const list = rawRecords.filter(r => {
    if (uGroup === 'FACULTY' && r.unitType !== 'FACULTY') return false;
    if (uGroup === 'NNC' && r.unitType !== 'NNC') return false;
    if (uGroup === 'OTHER_UNIT' && (r.unitType === 'FACULTY' || r.unitType === 'NNC')) return false;

    if (cat === 'INTL' && r.majorGroup !== 'INTL') return false;
    if (cat === 'ISI' && r.subType !== 'ISI') return false;
    if (cat === 'SCOPUS' && r.subType !== 'SCOPUS') return false;
    if (cat === 'LOAI1_ALL' && r.majorGroup !== 'LOAI1_KHAC') return false;
    if (cat === 'HDGSNN' && r.subType !== 'HDGSNN') return false;
    if (cat === 'DNTU' && r.subType !== 'DNTU') return false;
    if (cat === 'LOAI2_ALL' && r.majorGroup !== 'LOAI2') return false;
    if (cat === 'CONFERENCE' && r.subType !== 'CONFERENCE') return false;
    if (cat === 'AWARD_OTHER' && (r.subType !== 'AWARD_OTHER' && r.subType !== 'OTHER_DOM')) return false;

    if (q && !normText(`${r.msns} ${r.author} ${r.unit} ${r.title} ${r.venue} ${r.rankOrAward} ${r.coAuthorsDntu} ${r.note}`).includes(q)) return false;
    return true;
  });

  currentAllFilteredRecords = list;
  document.getElementById('allTableCount').textContent = `${list.length} bản ghi`;
  document.getElementById('allTableBody').innerHTML = list.map((r, i) => `
    <tr class="hover:bg-slate-50">
      <td class="px-3 py-2.5 text-gray-500 whitespace-nowrap">${r.stt || i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 text-gray-600 whitespace-nowrap">${getUnitGroupLabel(r)}</td>
      <td class="px-3 py-2.5 font-mono text-gray-600 whitespace-nowrap">${r.msns}</td>
      <td class="px-3 py-2.5 font-medium text-gray-900">${r.author}</td>
      <td class="px-3 py-2.5 text-gray-700">${r.unit}</td>
      <td class="px-3 py-2.5 text-gray-800">${r.title}</td>
      <td class="px-3 py-2.5 italic text-gray-600">${r.venue}</td>
      <td class="px-3 py-2.5 text-center font-medium text-gray-800 whitespace-nowrap">${r.ifScore}</td>
      <td class="px-3 py-2.5 text-gray-700">${r.role}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.rankOrAward}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-teal-900 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-right text-gray-700 whitespace-nowrap">${r.sharedHours ? formatHours(r.sharedHours) : '-'}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-purple-900 whitespace-nowrap">${r.payment > 0 ? formatMoney(r.payment) : (r.paymentRaw || '-')}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.pubTime}</td>
      <td class="px-3 py-2.5 font-mono text-gray-600 whitespace-nowrap">${r.issn}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsStudent}</td>
      <td class="px-3 py-2.5 text-gray-500">${r.note}</td>
    </tr>
  `).join('');
}

document.getElementById('allUnitGroupFilter').addEventListener('change', renderAllTable);
document.getElementById('allCategoryFilter').addEventListener('change', renderAllTable);
document.getElementById('allSearchInput').addEventListener('input', renderAllTable);

function logDownloadEvent(actionLabel) {
  if (!SAFE_CONFIG.LOG_WEBHOOK_URL) return;
  fetch(SAFE_CONFIG.LOG_WEBHOOK_URL, {
    method: 'POST', mode: 'no-cors', headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      type: pendingCsvDownload ? pendingCsvDownload.reportType : 'Footer',
      target: pendingCsvDownload ? pendingCsvDownload.transferTag : 'Ung ho',
      action: actionLabel,
      count: pendingCsvDownload && pendingCsvDownload.records ? pendingCsvDownload.records.length : 0
    })
  }).catch(() => {});
}

function setupMomoModalContent(noteText) {
  const phone = SAFE_CONFIG.MOMO_PHONE || '0372251694';
  const zaloPhone = SAFE_CONFIG.ZALO_PHONE || phone;
  const qrFile = SAFE_CONFIG.MOMO_QR_IMAGE || 'momo_qr.jpg';
  const cleanNote = removeAccents(noteText).trim() || 'NCKH DNTU - Zalo [SDT]';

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
  const headers = ['STT','Phân loại','Khối đơn vị','MSNS','Họ và tên / Tác giả','Đơn vị','Tên bài báo / Sản phẩm','Tạp chí / Cuộc thi / Hội thảo','IF','Vai trò','Hạng / Giải thưởng','Số tiết NCKH','Số tiết chia ĐTG','Tính tiền (VNĐ)','Thời gian công bố','ISSN/ISBN','Tình trạng','Đồng tác giả DNTU','Tác giả sinh viên','Ghi chú'];
  const rows = records.map((r, i) => [
    r.stt || i + 1, getCategoryLabelByCode(r.subType), getUnitGroupLabel(r), r.msns, r.author, r.unit,
    r.title, r.venue, r.ifScore, r.role, r.rankOrAward,
    r.hours || '', r.sharedHours || '', r.payment || r.paymentRaw || '',
    r.pubTime, r.issn, r.status, r.coAuthorsDntu, r.coAuthorsStudent, r.note
  ].map(v => `"${String(v || '').replace(/"/g, '""')}"`).join(','));
  const blob = new Blob(['\uFEFF' + [headers.join(','), ...rows].join('\n')], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `${filename}_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function openDonateModal(records = null, filename = null, transferTag = 'NCKH - Zalo [SDT]', reportType = 'Chung') {
  setupMomoModalContent(transferTag);
  const unlockSec = document.getElementById('unlockSection');
  document.getElementById('unlockCodeInput').value = '';
  document.getElementById('unlockErrorMsg').classList.add('hidden');
  if (records && filename) {
    pendingCsvDownload = { records, filename, transferTag, reportType };
    unlockSec.classList.remove('hidden');
  } else {
    pendingCsvDownload = null;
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
  } catch (e) { alert('SĐT MoMo: ' + SAFE_CONFIG.MOMO_PHONE); }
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
document.getElementById('btnFooterDonate').addEventListener('click', () => openDonateModal(null, null, 'Ung ho NCKH - Zalo [SDT]', 'Footer'));
document.getElementById('btnCloseDonateModal').addEventListener('click', closeDonateModal);
document.getElementById('donateModal').addEventListener('click', (e) => { if (e.target.id === 'donateModal') closeDonateModal(); });

window.addEventListener('DOMContentLoaded', loadFromRepo);
