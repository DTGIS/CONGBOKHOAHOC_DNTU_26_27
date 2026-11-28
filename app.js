const SAFE_CONFIG = (typeof APP_CONFIG !== 'undefined') ? APP_CONFIG : {
  FILE_ISI_CANDIDATES: ['ISI_SCOPUS_26_27.xlsx', 'ISI_SCOPUS_26_27.xls'],
  FILE_NON_ISI_CANDIDATES: ['NON_ISI_SCOPUS_26_27.xlsx', 'NON_ISI_SCOPUS_26_27.xls'],
  MOMO_PHONE: '0372251694',
  DONATE_AMOUNT: 20000,
  UNLOCK_CODES: ['DNTU2026', 'NCKH2511', 'VIP20K'],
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
const COLOR_OTHER = '#d97706';

const PALETTE_MULTI = [
  '#1e3a8a', '#0d9488', '#d97706', '#7c3aed',
  '#059669', '#be123c', '#0284c7', '#64748b'
];

let rawRecords = [];
let currentPersonalRecords = [];
let currentPersonalFilename = 'HoSo_CaNhan';
let currentPersonalTransferTag = 'NCKH Ca nhan';
let currentUnitRecords = [];
let currentUnitFilename = 'ThongKe_DonVi';
let currentUnitTransferTag = 'NCKH Don vi';
let selectedUnit = null;
let charts = {};
let pendingCsvDownload = null;

function removeAccents(str) {
  return String(str || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D');
}

function normText(str) {
  return removeAccents(str)
    .toLowerCase()
    .replace(/[-–—]/g, ' ')
    .replace(/\r?\n|\r/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function cleanPersonName(str) {
  return normText(str)
    .replace(/^(pgs\.?\s*ts\.?|gs\.?\s*ts\.?|ts\.?|ths\.?|cn\.?|ks\.?|bs\.?)\s+/i, '')
    .trim();
}

function formatExcelDate(val) {
  if (val === undefined || val === null || val === '') return '';
  if (val instanceof Date && !isNaN(val)) {
    const d = String(val.getDate()).padStart(2, '0');
    const m = String(val.getMonth() + 1).padStart(2, '0');
    const y = val.getFullYear();
    return `${d}/${m}/${y}`;
  }
  const str = String(val).trim();
  if (/^\d{5}(\.\d+)?$/.test(str)) {
    const serial = Math.floor(parseFloat(str));
    if (serial > 36500 && serial < 60000) {
      const utcDays = serial - 25569;
      const dt = new Date(utcDays * 86400 * 1000);
      const d = String(dt.getUTCDate()).padStart(2, '0');
      const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
      const y = dt.getUTCFullYear();
      return `${d}/${m}/${y}`;
    }
  }
  return str;
}

function classifyUnit(rawUnit) {
  const raw = String(rawUnit || '').trim();
  if (!raw) return { unitType: 'UNASSIGNED', unitName: 'Chưa phân đơn vị' };

  const n = normText(raw);
  if (n.includes('nhom nghien cuu') || /\bnnc\b/.test(n)) {
    return { unitType: 'NNC', unitName: raw };
  }

  const nWithoutKhoa = n.replace(/^khoa\s+/, '');
  const sortedFacs = [...SAFE_CONFIG.FACULTIES].sort((a, b) => b.length - a.length);
  for (const f of sortedFacs) {
    const coreFac = normText(f).replace(/^khoa\s+/, '');
    if (nWithoutKhoa === coreFac || nWithoutKhoa.includes(coreFac)) {
      return { unitType: 'FACULTY', unitName: f };
    }
  }

  if (/^khoa\s+/.test(n)) {
    return { unitType: 'FACULTY', unitName: raw };
  }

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
  const cleaned = String(val).replace(/[^\d.,-]/g, '').replace(',', '.');
  const num = parseFloat(cleaned);
  return isNaN(num) ? 0 : num;
}

function parseMoney(val) {
  if (val === undefined || val === null || val === '') return 0;
  const str = String(val).trim();
  const digitsOnly = str.replace(/[^\d]/g, '');
  if (!digitsOnly) return 0;
  const num = parseInt(digitsOnly, 10);
  return isNaN(num) ? 0 : num;
}

function formatMoney(num) {
  if (!num || num === 0) return '0 đ';
  return num.toLocaleString('vi-VN') + ' đ';
}

function formatHours(num) {
  if (!num) return '0';
  return Number.isInteger(num) ? num.toLocaleString('vi-VN') : num.toLocaleString('vi-VN', { maximumFractionDigits: 2 });
}

function sheetToCleanObjects(sheet) {
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true });
  if (!matrix || matrix.length === 0) return [];

  let headerRowIdx = 0;
  for (let i = 0; i < Math.min(matrix.length, 15); i++) {
    const rowNorm = matrix[i].map(cell => normText(cell));
    if (rowNorm.some(c => c.includes('ten bai') || c.includes('ho va ten') || c === 'msns' || c === 'stt')) {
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
    headers.forEach((h, idx) => {
      obj[h] = rowArr[idx] !== undefined ? rowArr[idx] : '';
    });
    objects.push(obj);
  }
  return objects;
}

function mapRow(row, subType, sheetLabel) {
  const title = String(getField(row, ['Tên bài', 'Ten bai', 'Tên bài báo']) || '').trim();
  const author = String(getField(row, ['Họ Và Tên', 'Họ và Tên', 'Ho va ten', 'Tác giả']) || '').trim();
  if (!title && !author) return null;

  const isIntl = (subType === 'ISI' || subType === 'SCOPUS');
  const rawUnit = getField(row, ['Đơn Vị', 'Đơn vị', 'Khoa', 'Nhóm nghiên cứu']);
  const { unitType, unitName } = classifyUnit(rawUnit);

  const hoursRaw = String(getField(row, ['Số tiết NCKH', 'Số tiết', 'So tiet NCKH', 'So tiet']) || '').trim();
  const paymentRaw = String(getField(row, ['Tính tiền (nếu có)', 'Tính tiền', 'Tinh tien']) || '').trim();
  const pubTimeRaw = getField(row, ['Thời gian công bố', 'Thoi gian cong bo']);

  return {
    group: isIntl ? 'INTL' : 'NON_ISI',
    subType: subType,
    sheetName: sheetLabel || '',
    stt: String(getField(row, ['STT']) || '').trim(),
    msns: String(getField(row, ['MSNS']) || '').trim(),
    author: author || 'Chưa rõ',
    unitType: unitType,
    unit: unitName,
    title: title,
    journal: String(getField(row, ['Tên tạp chí', 'Tên tạp chí/Hội thảo', 'Tên tạp chí / Hội thảo']) || '').trim(),
    ifScore: String(getField(row, ['IF']) || '').trim(),
    role: String(getField(row, ['Vai trò']) || '').trim() || 'Chưa rõ',
    pubTime: formatExcelDate(pubTimeRaw),
    issn: String(getField(row, ['ISSN/ISBN', 'ISSN', 'ISBN']) || '').trim(),
    rank: String(getField(row, ['Loại/Hạng', 'Loại', 'Hạng']) || '').trim() || (!isIntl ? 'Tạp chí/HT khác' : 'Chưa phân hạng'),
    status: String(getField(row, ['Tình trạng']) || '').trim(),
    acceptance: String(getField(row, ['Hình thức nghiệm', 'Hình thức nghiệm thu']) || '').trim(),
    hours: parseNumber(hoursRaw),
    hoursRaw: hoursRaw,
    payment: parseMoney(paymentRaw),
    paymentRaw: paymentRaw,
    sdgs: String(getField(row, ['17 SDGs', 'SDGs']) || '').trim(),
    coAuthorsDntu: String(getField(row, ['Đồng tác giả DNTU']) || '').trim(),
    coAuthorsStudent: String(getField(row, ['Đồng tác giả sinh viên']) || '').trim(),
    note: String(getField(row, ['Ghi chú', 'Ghi chu']) || '').trim()
  };
}

function parseWorkbook(arrayBuffer, isIntlFile) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  let results = [];

  if (isIntlFile) {
    wb.SheetNames.forEach((sheetName, idx) => {
      const upper = sheetName.toUpperCase();
      let subType = 'ISI';
      if (upper.includes('SCOPUS') && !upper.includes('ISI')) {
        subType = 'SCOPUS';
      } else if (upper.includes('ISI') || upper.includes('WOS')) {
        subType = 'ISI';
      } else {
        subType = idx === 1 ? 'SCOPUS' : 'ISI';
      }
      const jsonRows = sheetToCleanObjects(wb.Sheets[sheetName]);
      results = results.concat(jsonRows.map(r => mapRow(r, subType, sheetName)).filter(Boolean));
    });
  } else {
    wb.SheetNames.forEach((sheetName) => {
      const jsonRows = sheetToCleanObjects(wb.Sheets[sheetName]);
      results = results.concat(jsonRows.map(r => mapRow(r, 'NON_ISI', sheetName)).filter(Boolean));
    });
  }

  return results;
}

async function fetchFirstAvailable(candidates, isIntlFile) {
  for (const url of candidates) {
    try {
      const res = await fetch(`${url}?v=${Date.now()}`);
      if (res.ok) {
        const buf = await res.arrayBuffer();
        return { rows: parseWorkbook(buf, isIntlFile), fileName: url };
      }
    } catch (e) {}
  }
  throw new Error(`Không tìm thấy tệp (${candidates.join(' / ')})`);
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
      if (inferred) {
        r.unitType = inferred.unitType;
        r.unit = inferred.unit;
      }
    }
  });
}

async function loadFromRepo() {
  const statusEl = document.getElementById('loadStatus');
  try {
    const [isiRes, nonIsiRes] = await Promise.allSettled([
      fetchFirstAvailable(SAFE_CONFIG.FILE_ISI_CANDIDATES, true),
      fetchFirstAvailable(SAFE_CONFIG.FILE_NON_ISI_CANDIDATES, false)
    ]);

    let combined = [];
    let loaded = [];
    if (isiRes.status === 'fulfilled') {
      combined = combined.concat(isiRes.value.rows);
      const isiCnt = isiRes.value.rows.filter(x => x.subType === 'ISI').length;
      const scoCnt = isiRes.value.rows.filter(x => x.subType === 'SCOPUS').length;
      loaded.push(`Quốc tế: ${isiRes.value.rows.length} (ISI: ${isiCnt}, Scopus: ${scoCnt})`);
    }
    if (nonIsiRes.status === 'fulfilled') {
      combined = combined.concat(nonIsiRes.value.rows);
      loaded.push(`Khác: ${nonIsiRes.value.rows.length}`);
    }

    if (combined.length > 0) {
      enrichMissingUnits(combined);
      rawRecords = combined;
      statusEl.textContent = `Đã đồng bộ (${loaded.join(' | ')})`;
      initPage();
    } else {
      statusEl.textContent = 'Chưa tải được tự động — Bấm "Chọn tệp Excel cục bộ" để nạp dữ liệu';
      renderUnitButtons();
    }
  } catch (err) {
    statusEl.textContent = `Lỗi nạp dữ liệu: ${err.message}`;
  }
}

document.getElementById('manualFiles').addEventListener('change', async (e) => {
  const files = Array.from(e.target.files);
  if (!files.length) return;
  let combined = [];
  let names = [];
  for (const f of files) {
    const buf = await f.arrayBuffer();
    const isIntlFile = !f.name.toUpperCase().includes('NON_ISI');
    const rows = parseWorkbook(buf, isIntlFile);
    combined = combined.concat(rows);
    names.push(`${f.name}: ${rows.length}`);
  }
  enrichMissingUnits(combined);
  rawRecords = combined;
  document.getElementById('loadStatus').textContent = `Đã nạp (${names.join(' | ')})`;
  initPage();
});

function renderChart(id, config) {
  if (charts[id]) charts[id].destroy();
  const ctx = document.getElementById(id).getContext('2d');
  charts[id] = new Chart(ctx, config);
}

function getFacultyList() {
  const extraFacs = rawRecords
    .filter(r => r.unitType === 'FACULTY' && !SAFE_CONFIG.FACULTIES.includes(r.unit))
    .map(r => r.unit);
  return [...new Set([...SAFE_CONFIG.FACULTIES, ...extraFacs])];
}

function getNncList() {
  const set = new Set(rawRecords.filter(r => r.unitType === 'NNC').map(r => r.unit));
  return [...set].sort((a, b) => a.localeCompare(b, 'vi'));
}

function initPage() {
  buildLecturerSuggestions();
  renderOverview();
  renderUnitButtons();
  renderAllTable();
}

/* ================= MỤC I: TRA CỨU CÁ NHÂN ================= */
function buildLecturerSuggestions() {
  const dl = document.getElementById('gvSuggestions');
  const map = new Map();
  rawRecords.forEach(r => {
    if (r.author && r.author !== 'Chưa rõ') {
      const cleanName = cleanPersonName(r.author);
      const key = `${normText(r.msns)}|${cleanName}`;
      if (!map.has(key)) {
        map.set(key, r.msns ? `${r.author} (${r.msns})` : r.author);
      }
    }
  });
  dl.innerHTML = [...map.values()]
    .sort((a, b) => a.localeCompare(b, 'vi'))
    .map(v => `<option value="${v}">`)
    .join('');
}

function executePersonalSearch(forcedProfile = null) {
  const rawInput = document.getElementById('personalQueryInput').value.trim();
  const includeCo = document.getElementById('personalIncludeCoAuthor').checked;

  document.getElementById('ambiguousMatchBox').classList.add('hidden');
  document.getElementById('personalEmptyNotice').classList.add('hidden');

  if (!rawInput && !forcedProfile) {
    clearPersonalResult();
    return;
  }

  let targetMsns = forcedProfile ? normText(forcedProfile.msns) : '';
  let targetName = forcedProfile ? cleanPersonName(forcedProfile.author) : '';

  if (!forcedProfile) {
    const parenMatch = rawInput.match(/\(([^)]+)\)/);
    if (parenMatch) {
      targetMsns = normText(parenMatch[1]);
      targetName = cleanPersonName(rawInput.replace(/\(.*?\)/g, ''));
    } else {
      const cleaned = cleanPersonName(rawInput);
      if (/^\d+$/.test(cleaned)) {
        targetMsns = cleaned;
      } else {
        targetName = cleaned;
      }
    }
  }

  if (!forcedProfile && !targetMsns && targetName) {
    const matchedProfiles = new Map();
    rawRecords.forEach(r => {
      const rClean = cleanPersonName(r.author);
      if (rClean.includes(targetName)) {
        const pKey = `${normText(r.msns)}|${rClean}`;
        if (!matchedProfiles.has(pKey)) {
          matchedProfiles.set(pKey, { msns: r.msns, author: r.author, unit: r.unit });
        }
      }
    });

    if (matchedProfiles.size > 1) {
      const box = document.getElementById('ambiguousMatchBox');
      const listEl = document.getElementById('ambiguousMatchList');
      box.classList.remove('hidden');
      listEl.innerHTML = [...matchedProfiles.values()].map(p => `
        <button type="button"
          onclick='selectAmbiguousLecturer(${JSON.stringify(p)})'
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

  let mainCount = 0;
  let coCount = 0;

  const records = rawRecords.filter(r => {
    const rMsns = normText(r.msns);
    const rAuthorClean = cleanPersonName(r.author);
    const rCoNorm = normText(r.coAuthorsDntu);

    let isMain = false;
    if (targetMsns && rMsns) {
      isMain = (rMsns === targetMsns);
    } else if (targetName) {
      isMain = (rAuthorClean === targetName || rAuthorClean.includes(targetName));
    }

    let isCo = false;
    if (includeCo && rCoNorm) {
      if (targetMsns && rCoNorm.includes(targetMsns)) isCo = true;
      if (targetName && rCoNorm.includes(targetName)) isCo = true;
    }

    if (isMain) {
      mainCount++;
      r._personalRole = r.role || 'Tác giả chính';
      return true;
    }
    if (isCo) {
      coCount++;
      r._personalRole = 'Đồng tác giả DNTU';
      return true;
    }
    return false;
  });

  document.getElementById('btnClearPersonal').classList.remove('hidden');

  if (records.length === 0) {
    document.getElementById('personalResultArea').classList.add('hidden');
    const noticeBox = document.getElementById('personalEmptyNotice');
    const noticeTitle = document.getElementById('emptyNoticeTitle');
    noticeTitle.textContent = `Hiện tại Quý thầy/cô (${rawInput}) chưa có dữ liệu công bố khoa học được ghi nhận trong hệ thống (giai đoạn 2026–2027).`;
    noticeBox.classList.remove('hidden');
    return;
  }

  currentPersonalRecords = records;
  const sample = records.find(r => (targetMsns && normText(r.msns) === targetMsns) || (targetName && cleanPersonName(r.author).includes(targetName))) || records[0];
  const displayName = forcedProfile ? forcedProfile.author : (sample ? sample.author : rawInput);
  const displayMsns = forcedProfile ? forcedProfile.msns : (sample ? sample.msns : '');
  const displayUnit = forcedProfile ? forcedProfile.unit : (sample ? sample.unit : '');

  currentPersonalFilename = `HoSo_NCKH_${displayMsns || cleanPersonName(displayName).replace(/\s+/g, '_')}`;
  currentPersonalTransferTag = `NCKH ${displayMsns || displayName}`;

  document.getElementById('personalResultArea').classList.remove('hidden');
  document.getElementById('pNameTitle').textContent = displayName;
  document.getElementById('pMetaSub').textContent = `${displayMsns ? 'MSNS: ' + displayMsns + ' • ' : ''}Đơn vị: ${displayUnit || 'Chưa cập nhật'}`;

  const isiCount = records.filter(r => r.subType === 'ISI').length;
  const scopusCount = records.filter(r => r.subType === 'SCOPUS').length;
  const nonIsiCount = records.filter(r => r.group === 'NON_ISI').length;
  const totalHours = records.reduce((s, r) => s + r.hours, 0);
  const totalMoney = records.reduce((s, r) => s + r.payment, 0);

  document.getElementById('pTotal').textContent = records.length;
  document.getElementById('pRoleSplit').textContent = `Đứng tên: ${mainCount} | ĐTG: ${coCount}`;
  document.getElementById('pIntl').textContent = isiCount + scopusCount;
  document.getElementById('pIntlSplit').textContent = `ISI: ${isiCount} | Scopus: ${scopusCount}`;
  document.getElementById('pNonIsi').textContent = nonIsiCount;
  document.getElementById('pHours').textContent = formatHours(totalHours);
  document.getElementById('pMoney').textContent = formatMoney(totalMoney);

  const rankMap = {};
  records.forEach(r => { rankMap[r.rank] = (rankMap[r.rank] || 0) + 1; });
  const rankEntries = Object.entries(rankMap);

  renderChart('chartPersonalRank', {
    type: 'doughnut',
    data: {
      labels: rankEntries.map(e => e[0]),
      datasets: [{ data: rankEntries.map(e => e[1]), backgroundColor: PALETTE_MULTI, borderWidth: 1.5, borderColor: '#ffffff' }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 12 } } } }
  });

  const roleMap = {};
  records.forEach(r => {
    const lbl = r._personalRole || 'Tác giả';
    roleMap[lbl] = (roleMap[lbl] || 0) + 1;
  });
  const roleEntries = Object.entries(roleMap);

  renderChart('chartPersonalRole', {
    type: 'bar',
    data: {
      labels: roleEntries.map(e => e[0]),
      datasets: [{ label: 'Số lượng bài', data: roleEntries.map(e => e[1]), backgroundColor: roleEntries.map((_, idx) => PALETTE_MULTI[idx % PALETTE_MULTI.length]), borderRadius: 4 }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { grid: { display: false } }, y: { beginAtZero: true, ticks: { precision: 0 } } } }
  });

  const showMoney = document.getElementById('togglePersonalMoney').checked;
  document.getElementById('pTableTitle').textContent = `Danh mục bài báo của ${displayName} (${records.length} bài)`;
  document.getElementById('personalTableBody').innerHTML = records.map((r, i) => `
    <tr class="hover:bg-slate-50">
      <td class="px-3 py-2.5 text-gray-500 whitespace-nowrap">${i + 1}</td>
      <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
      <td class="px-3 py-2.5 text-gray-900 font-medium">${r.title}</td>
      <td class="px-3 py-2.5 italic text-gray-600">${r.journal}</td>
      <td class="px-3 py-2.5 text-gray-800">${r._personalRole}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.rank}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-emerald-800 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-purple-900 whitespace-nowrap p-money-col ${showMoney ? '' : 'hidden'}">${r.payment > 0 ? formatMoney(r.payment) : (r.paymentRaw || '-')}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.pubTime}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-gray-500">${r.note}</td>
    </tr>
  `).join('');
}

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
document.getElementById('togglePersonalMoney').addEventListener('change', (e) => {
  const show = e.target.checked;
  document.getElementById('pMoneyCard').classList.toggle('hidden', !show);
  document.querySelectorAll('.p-money-col').forEach(el => el.classList.toggle('hidden', !show));
});
document.getElementById('btnClearPersonal').addEventListener('click', clearPersonalResult);

/* ================= MỤC II: TỔNG QUAN TOÀN TRƯỜNG ================= */
function renderOverview() {
  const total = rawRecords.length;
  const facList = getFacultyList();
  const facRecords = rawRecords.filter(r => r.unitType === 'FACULTY');
  const nncRecords = rawRecords.filter(r => r.unitType === 'NNC');
  const nncList = getNncList();

  const isiCount = rawRecords.filter(r => r.subType === 'ISI').length;
  const scopusCount = rawRecords.filter(r => r.subType === 'SCOPUS').length;
  const intlCount = isiCount + scopusCount;
  const nonIsiCount = rawRecords.filter(r => r.group === 'NON_ISI').length;

  const totalHours = rawRecords.reduce((sum, r) => sum + r.hours, 0);
  const totalMoney = rawRecords.reduce((sum, r) => sum + r.payment, 0);
  const paidArticles = rawRecords.filter(r => r.payment > 0).length;
  const uniqueTitles = new Set(rawRecords.map(r => r.title.toLowerCase().trim()).filter(Boolean)).size;

  document.getElementById('ovTotal').textContent = total;
  document.getElementById('ovUnique').textContent = `${uniqueTitles} bài không trùng tên`;
  document.getElementById('ovFacTotal').textContent = facRecords.length;
  document.getElementById('ovFacSub').textContent = total ? `${((facRecords.length / total) * 100).toFixed(1)}% tổng số bài` : `${facList.length} Khoa trực thuộc`;
  document.getElementById('ovNncTotal').textContent = nncRecords.length;
  document.getElementById('ovNncSub').textContent = `${nncList.length} nhóm nghiên cứu`;
  document.getElementById('ovIntl').textContent = intlCount;
  document.getElementById('ovIntlSplit').textContent = `ISI: ${isiCount} | Scopus: ${scopusCount}`;
  document.getElementById('ovHours').textContent = formatHours(totalHours);
  document.getElementById('ovNonIsiNote').textContent = `Khác/HT: ${nonIsiCount} bài`;
  document.getElementById('ovMoney').textContent = formatMoney(totalMoney);
  document.getElementById('ovMoneyCount').textContent = `${paidArticles} bài có định mức kinh phí`;

  document.getElementById('badgeFacCount').textContent = `Tổng: ${facRecords.length} bài`;
  document.getElementById('badgeNncCount').textContent = `Tổng: ${nncRecords.length} bài`;

  renderChart('chartOvFaculties', {
    type: 'bar',
    data: {
      labels: facList.map(f => f.replace(/^Khoa\s+/i, '')),
      datasets: [
        { label: 'ISI', data: facList.map(f => rawRecords.filter(r => r.unit === f && r.subType === 'ISI').length), backgroundColor: COLOR_ISI },
        { label: 'Scopus', data: facList.map(f => rawRecords.filter(r => r.unit === f && r.subType === 'SCOPUS').length), backgroundColor: COLOR_SCOPUS },
        { label: 'Tạp chí khác / HT', data: facList.map(f => rawRecords.filter(r => r.unit === f && r.group === 'NON_ISI').length), backgroundColor: COLOR_OTHER }
      ]
    },
    options: { responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, ticks: { precision: 0 } } } }
  });

  const nncLabels = nncList.length ? nncList : ['Chưa có dữ liệu NNC'];
  renderChart('chartOvNnc', {
    type: 'bar',
    data: {
      labels: nncLabels,
      datasets: [
        { label: 'ISI', data: nncList.map(n => rawRecords.filter(r => r.unit === n && r.subType === 'ISI').length), backgroundColor: COLOR_ISI },
        { label: 'Scopus', data: nncList.map(n => rawRecords.filter(r => r.unit === n && r.subType === 'SCOPUS').length), backgroundColor: COLOR_SCOPUS },
        { label: 'Tạp chí khác / HT', data: nncList.map(n => rawRecords.filter(r => r.unit === n && r.group === 'NON_ISI').length), backgroundColor: COLOR_OTHER }
      ]
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, beginAtZero: true, ticks: { precision: 0 } }, y: { stacked: true, grid: { display: false } } } }
  });
}

/* ================= MỤC III: THỐNG KÊ THEO KHOA / NNC ================= */
function renderUnitButtons() {
  const facList = getFacultyList();
  document.getElementById('facultyButtons').innerHTML = facList.map(f => {
    const count = rawRecords.filter(r => r.unit === f).length;
    const isActive = selectedUnit === f;
    return `
      <button onclick="openUnitStats('${f.replace(/'/g, "\\'")}', 'FACULTY')"
        class="px-3.5 py-2 rounded text-xs font-medium border transition ${isActive ? 'bg-blue-900 text-white border-blue-900 shadow-sm' : 'bg-white text-gray-700 border-gray-300 hover:border-blue-900 hover:text-blue-900'}">
        ${f} (${count})
      </button>
    `;
  }).join('');

  const nncList = getNncList();
  const nncContainer = document.getElementById('nncButtons');
  if (!nncList.length) {
    nncContainer.innerHTML = `<span class="text-xs text-gray-500">Chưa ghi nhận Nhóm nghiên cứu nào trong cột Đơn vị.</span>`;
  } else {
    nncContainer.innerHTML = nncList.map(n => {
      const count = rawRecords.filter(r => r.unit === n).length;
      const isActive = selectedUnit === n;
      return `
        <button onclick="openUnitStats('${n.replace(/'/g, "\\'")}', 'NNC')"
          class="px-3.5 py-2 rounded text-xs font-medium border transition ${isActive ? 'bg-indigo-700 text-white border-indigo-700 shadow-sm' : 'bg-white text-gray-700 border-gray-300 hover:border-indigo-700 hover:text-indigo-700'}">
          ${n} (${count})
        </button>
      `;
    }).join('');
  }
}

window.openUnitStats = function(unitName, unitType) {
  selectedUnit = unitName;
  renderUnitButtons();

  const records = rawRecords.filter(r => r.unit === unitName);
  currentUnitRecords = records;
  currentUnitFilename = `ThongKe_${unitType}_${unitName.replace(/\s+/g, '_')}`;
  currentUnitTransferTag = `NCKH ${unitName}`;

  document.getElementById('unitEmptyState').classList.add('hidden');
  document.getElementById('unitResultArea').classList.remove('hidden');
  document.getElementById('btnClearUnit').classList.remove('hidden');

  document.getElementById('uBadge').textContent = unitType === 'FACULTY' ? 'BÁO CÁO KHỐI KHOA' : 'BÁO CÁO NHÓM NGHIÊN CỨU (NNC)';
  document.getElementById('uSubjectTitle').textContent = unitName;
  const authorsCount = new Set(records.map(r => (r.msns || cleanPersonName(r.author)))).size;
  document.getElementById('uSubjectSub').textContent = `Tổng số ${authorsCount} thành viên có công bố trong giai đoạn`;

  const isiCount = records.filter(r => r.subType === 'ISI').length;
  const scopusCount = records.filter(r => r.subType === 'SCOPUS').length;
  const nonIsiCount = records.filter(r => r.group === 'NON_ISI').length;
  const totalHours = records.reduce((s, r) => s + r.hours, 0);
  const totalMoney = records.reduce((s, r) => s + r.payment, 0);

  document.getElementById('uTotal').textContent = records.length;
  document.getElementById('uMemberNote').textContent = `${authorsCount} thành viên tham gia`;
  document.getElementById('uIntl').textContent = isiCount + scopusCount;
  document.getElementById('uIntlSplit').textContent = `ISI: ${isiCount} | Scopus: ${scopusCount}`;
  document.getElementById('uNonIsi').textContent = nonIsiCount;
  document.getElementById('uHours').textContent = formatHours(totalHours);
  document.getElementById('uMoney').textContent = formatMoney(totalMoney);
  document.getElementById('uPaidCountNote').textContent = `${records.filter(r => r.payment > 0).length} bài có tính tiền`;

  document.getElementById('uChart1Title').textContent = `Số lượng công bố theo Thành viên — ${unitName}`;
  const gvMap = {};
  records.forEach(r => {
    if (!gvMap[r.author]) gvMap[r.author] = { isi: 0, sco: 0, non: 0 };
    if (r.subType === 'ISI') gvMap[r.author].isi++;
    else if (r.subType === 'SCOPUS') gvMap[r.author].sco++;
    else gvMap[r.author].non++;
  });
  const sortedGv = Object.entries(gvMap).sort((a, b) => (b[1].isi + b[1].sco + b[1].non) - (a[1].isi + a[1].sco + a[1].non));

  renderChart('chartUnit1', {
    type: 'bar',
    data: {
      labels: sortedGv.length ? sortedGv.map(g => g[0]) : ['Chưa có dữ liệu'],
      datasets: [
        { label: 'ISI', data: sortedGv.map(g => g[1].isi), backgroundColor: COLOR_ISI },
        { label: 'Scopus', data: sortedGv.map(g => g[1].sco), backgroundColor: COLOR_SCOPUS },
        { label: 'Tạp chí khác / Hội thảo', data: sortedGv.map(g => g[1].non), backgroundColor: COLOR_OTHER }
      ]
    },
    options: { indexAxis: 'y', responsive: true, maintainAspectRatio: false, scales: { x: { stacked: true, beginAtZero: true, ticks: { precision: 0 } }, y: { stacked: true, grid: { display: false } } } }
  });

  document.getElementById('uChart2Title').textContent = `Cơ cấu Loại / Hạng — ${unitName}`;
  const rankMap = {};
  records.forEach(r => { rankMap[r.rank] = (rankMap[r.rank] || 0) + 1; });
  const rankEntries = Object.entries(rankMap);

  renderChart('chartUnit2', {
    type: 'doughnut',
    data: {
      labels: rankEntries.length ? rankEntries.map(e => e[0]) : ['Chưa có dữ liệu'],
      datasets: [{ data: rankEntries.length ? rankEntries.map(e => e[1]) : [1], backgroundColor: rankEntries.length ? PALETTE_MULTI : ['#e5e7eb'], borderWidth: 1.5, borderColor: '#ffffff' }]
    },
    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: { position: 'bottom', labels: { boxWidth: 12 } } } }
  });

  const tbody = document.getElementById('unitTableBody');
  if (!records.length) {
    tbody.innerHTML = `<tr><td colspan="13" class="px-4 py-6 text-center text-gray-400">Đơn vị này chưa ghi nhận công bố trong giai đoạn.</td></tr>`;
  } else {
    tbody.innerHTML = records.map((r, i) => `
      <tr class="hover:bg-slate-50">
        <td class="px-3 py-2.5 text-gray-500 whitespace-nowrap">${i + 1}</td>
        <td class="px-3 py-2.5 whitespace-nowrap">${getCategoryBadge(r)}</td>
        <td class="px-3 py-2.5 font-mono text-gray-600 whitespace-nowrap">${r.msns}</td>
        <td class="px-3 py-2.5 font-medium text-gray-900">${r.author}</td>
        <td class="px-3 py-2.5 text-gray-800">${r.title}</td>
        <td class="px-3 py-2.5 italic text-gray-600">${r.journal}</td>
        <td class="px-3 py-2.5 text-gray-700">${r.role}</td>
        <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.rank}</td>
        <td class="px-3 py-2.5 text-right font-semibold text-emerald-800 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
        <td class="px-3 py-2.5 text-right font-semibold text-purple-900 whitespace-nowrap">${r.payment > 0 ? formatMoney(r.payment) : (r.paymentRaw || '-')}</td>
        <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.pubTime}</td>
        <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsDntu}</td>
        <td class="px-3 py-2.5 text-gray-500">${r.note}</td>
      </tr>
    `).join('');
  }
};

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

/* ================= MỤC IV: DANH MỤC DỮ LIỆU GỐC TOÀN TRƯỜNG ================= */
function getCategoryLabel(r) {
  if (r.subType === 'ISI') return 'Quốc tế (ISI)';
  if (r.subType === 'SCOPUS') return 'Quốc tế (Scopus)';
  return 'Tạp chí khác / HT';
}

function getCategoryBadge(r) {
  if (r.subType === 'ISI') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-blue-100 text-blue-900">Quốc tế (ISI)</span>`;
  if (r.subType === 'SCOPUS') return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-teal-100 text-teal-900">Quốc tế (Scopus)</span>`;
  return `<span class="inline-block px-2 py-0.5 rounded text-[11px] font-semibold bg-amber-100 text-amber-900">Tạp chí khác / HT</span>`;
}

function getUnitGroupLabel(r) {
  if (r.unitType === 'FACULTY') return 'Khoa';
  if (r.unitType === 'NNC') return 'NNC';
  if (r.unitType === 'OTHER_UNIT') return 'Đơn vị khác';
  return '-';
}

function renderAllTable() {
  const uGroup = document.getElementById('allUnitGroupFilter').value;
  const cat = document.getElementById('allCategoryFilter').value;
  const q = normText(document.getElementById('allSearchInput').value);

  const list = rawRecords.filter(r => {
    if (uGroup === 'FACULTY' && r.unitType !== 'FACULTY') return false;
    if (uGroup === 'NNC' && r.unitType !== 'NNC') return false;
    if (uGroup === 'OTHER_UNIT' && (r.unitType === 'FACULTY' || r.unitType === 'NNC')) return false;
    if (cat === 'INTL' && r.group !== 'INTL') return false;
    if (cat === 'ISI' && r.subType !== 'ISI') return false;
    if (cat === 'SCOPUS' && r.subType !== 'SCOPUS') return false;
    if (cat === 'NON_ISI' && r.group !== 'NON_ISI') return false;
    if (q) {
      const hay = normText(`${r.msns} ${r.author} ${r.unit} ${r.title} ${r.journal} ${r.coAuthorsDntu} ${r.note}`);
      if (!hay.includes(q)) return false;
    }
    return true;
  });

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
      <td class="px-3 py-2.5 italic text-gray-600">${r.journal}</td>
      <td class="px-3 py-2.5 text-center font-medium text-gray-800 whitespace-nowrap">${r.ifScore}</td>
      <td class="px-3 py-2.5 text-gray-700">${r.role}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.rank}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-emerald-800 whitespace-nowrap">${r.hours ? formatHours(r.hours) : '-'}</td>
      <td class="px-3 py-2.5 text-right font-semibold text-purple-900 whitespace-nowrap">${r.payment > 0 ? formatMoney(r.payment) : (r.paymentRaw || '-')}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.pubTime}</td>
      <td class="px-3 py-2.5 font-mono text-gray-600 whitespace-nowrap">${r.issn}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.status}</td>
      <td class="px-3 py-2.5 text-gray-700 whitespace-nowrap">${r.sdgs}</td>
      <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsDntu}</td>
      <td class="px-3 py-2.5 text-gray-600">${r.coAuthorsStudent}</td>
      <td class="px-3 py-2.5 text-gray-500">${r.note}</td>
    </tr>
  `).join('');
}

document.getElementById('allUnitGroupFilter').addEventListener('change', renderAllTable);
document.getElementById('allCategoryFilter').addEventListener('change', renderAllTable);
document.getElementById('allSearchInput').addEventListener('input', renderAllTable);

/* ================= KHÓA TẢI TỆP BẰNG QR MOMO & MÃ XÁC NHẬN ================= */
function logDownloadEvent(actionLabel) {
  if (!SAFE_CONFIG.LOG_WEBHOOK_URL) return;
  const payload = {
    type: pendingCsvDownload ? pendingCsvDownload.reportType : 'Footer',
    target: pendingCsvDownload ? pendingCsvDownload.transferTag : 'Ung ho',
    action: actionLabel,
    count: pendingCsvDownload && pendingCsvDownload.records ? pendingCsvDownload.records.length : 0
  };
  fetch(SAFE_CONFIG.LOG_WEBHOOK_URL, {
    method: 'POST',
    mode: 'no-cors',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  }).catch(() => {});
}

function renderMomoQrWithNote(noteText) {
  const container = document.getElementById('momoQrCanvas');
  const noteEl = document.getElementById('momoTransferNote');
  const phoneEl = document.getElementById('momoPhoneDisplay');
  const appLink = document.getElementById('btnOpenMomoApp');

  const phone = SAFE_CONFIG.MOMO_PHONE;
  const amount = SAFE_CONFIG.DONATE_AMOUNT;
  const cleanNote = removeAccents(noteText).replace(/[^a-zA-Z0-9\s]/g, '').trim().slice(0, 35) || 'NCKH DNTU';

  phoneEl.textContent = phone;
  noteEl.textContent = cleanNote;
  appLink.href = `https://nhantien.momo.vn/${phone}/${amount}`;

  if (container && typeof QRCode !== 'undefined') {
    container.innerHTML = '';
    const payload = `2|99|${phone}|||0|0|${amount}|${cleanNote}|transfer_myqr`;
    new QRCode(container, {
      text: payload,
      width: 144,
      height: 144,
      colorDark: '#9d174d',
      colorLight: '#ffffff',
      correctLevel: QRCode.CorrectLevel.M
    });
  }
}

function executeCsvDownload(records, filename) {
  const headers = ['STT','Danh mục','Khối đơn vị','MSNS','Họ và tên','Đơn vị','Tên bài','Tên tạp chí/Hội thảo','IF','Vai trò','Loại/Hạng','Số tiết NCKH','Tính tiền (VNĐ)','Thời gian công bố','ISSN/ISBN','Tình trạng','17 SDGs','Đồng tác giả DNTU','Đồng tác giả sinh viên','Ghi chú'];
  const rows = records.map((r, i) => [
    r.stt || i + 1, getCategoryLabel(r), getUnitGroupLabel(r),
    r.msns, r.author, r.unit, r.title, r.journal, r.ifScore, r.role, r.rank,
    r.hours || '', r.payment || r.paymentRaw || '',
    r.pubTime, r.issn, r.status, r.sdgs, r.coAuthorsDntu, r.coAuthorsStudent, r.note
  ].map(v => `"${String(v || '').replace(/"/g, '""')}"`).join(','));

  const csvContent = '\uFEFF' + [headers.join(','), ...rows].join('\n');
  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `${filename}_${new Date().toISOString().slice(0,10)}.csv`;
  a.click();
}

function openDonateModal(records = null, filename = null, transferTag = 'NCKH DNTU', reportType = 'Chung') {
  renderMomoQrWithNote(transferTag);

  const unlockSec = document.getElementById('unlockSection');
  const codeInput = document.getElementById('unlockCodeInput');
  const errMsg = document.getElementById('unlockErrorMsg');

  codeInput.value = '';
  errMsg.classList.add('hidden');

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

  if (!validCodes.includes(entered)) {
    errMsg.classList.remove('hidden');
    return;
  }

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
document.getElementById('unlockCodeInput').addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); handleUnlockSubmit(); }
});

document.getElementById('btnCopyMomo').addEventListener('click', async () => {
  try {
    await navigator.clipboard.writeText(SAFE_CONFIG.MOMO_PHONE);
    const btn = document.getElementById('btnCopyMomo');
    btn.textContent = 'Đã chép!';
    setTimeout(() => { btn.textContent = 'Sao chép SĐT'; }, 2000);
  } catch (e) {
    alert('SĐT MoMo: ' + SAFE_CONFIG.MOMO_PHONE);
  }
});

document.getElementById('btnExportPersonalCsv').addEventListener('click', () => openDonateModal(currentPersonalRecords, currentPersonalFilename, currentPersonalTransferTag, 'Cá nhân'));
document.getElementById('btnExportUnitCsv').addEventListener('click', () => openDonateModal(currentUnitRecords, currentUnitFilename, currentUnitTransferTag, 'Đơn vị'));
document.getElementById('btnExportAllCsv').addEventListener('click', () => openDonateModal(rawRecords, 'ToanBo_NCKH_DNTU', 'NCKH Toan truong', 'Toàn trường'));
document.getElementById('btnFooterDonate').addEventListener('click', () => openDonateModal(null, null, 'Ung ho web NCKH', 'Footer'));

document.getElementById('btnCloseDonateModal').addEventListener('click', closeDonateModal);
document.getElementById('donateModal').addEventListener('click', (e) => {
  if (e.target.id === 'donateModal') closeDonateModal();
});

window.addEventListener('DOMContentLoaded', loadFromRepo);
