/* ==========================================================================
   AN VIỆT HOMES - SMOOTH HEADER, COMPACT HIERARCHICAL PTG & 3X PNG EXPORT
   ========================================================================== */
(() => {
  'use strict';

  const XLSX_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  const HF_CDN = 'https://cdn.jsdelivr.net/npm/hyperformula@2.7.1/dist/hyperformula.full.min.js';

  const workbookCache = new Map();
  let libsPromise = null;

  let currentState = {
    slug: '',
    projectName: '',
    wb: null,
    hf: null,
    sheetNames: [],
    visibleSheets: [],
    activeTabIdx: 0,
    inputsBySheet: {},
    axisRules: [],
    axisCellsBySheet: {}
  };

  // ========================================================================
  // 1. NẠP THƯ VIỆN EXCEL + HYPERFORMULA
  // ========================================================================
  function loadScriptOnce(src) {
    return new Promise((resolve, reject) => {
      if (document.querySelector(`script[src="${src}"]`)) {
        resolve();
        return;
      }
      const s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.onload = resolve;
      s.onerror = () => reject(new Error('Không thể tải thư viện: ' + src));
      document.head.appendChild(s);
    });
  }

  function ensureExcelEngines() {
    if (window.XLSX && window.HyperFormula) return Promise.resolve();
    if (!libsPromise) {
      libsPromise = Promise.all([loadScriptOnce(XLSX_CDN), loadScriptOnce(HF_CDN)]);
    }
    return libsPromise;
  }

  // ========================================================================
  // 2. HEADER THU GỌN THÀNH HỘP LIQUID GLASS MƯỢT MÀ
  // ========================================================================
  function initSmoothGlassHeader() {
    let ticking = false;
    let isFloating = false;

    const updateHeader = () => {
      ticking = false;
      const y = window.scrollY || window.pageYOffset || 0;
      const target =
        document.querySelector('.topbar') ||
        document.querySelector('header') ||
        document.querySelector('.detail-topbar');

      if (!target) return;

      if (!isFloating && y > 52) {
        isFloating = true;
        target.classList.add('avh-header-floating');
      } else if (isFloating && y < 20) {
        isFloating = false;
        target.classList.remove('avh-header-floating');
      }
    };

    window.addEventListener(
      'scroll',
      () => {
        if (!ticking) {
          ticking = true;
          requestAnimationFrame(updateHeader);
        }
      },
      { passive: true }
    );
  }

  // ========================================================================
  // 3. LỌC TRÙNG PHÂN KHU
  // ========================================================================
  function cleanDuplicateSubzones() {
    const containers = document.querySelectorAll(
      '.subzone-bar, .subzones-row, .zone-filter-bar, [class*="subzone"]'
    );

    containers.forEach((box) => {
      const buttons = Array.from(box.querySelectorAll('button, a'));
      if (buttons.length < 3) return;

      const seen = new Set();
      buttons.forEach((btn) => {
        const rawTxt = String(btn.textContent || '').trim();
        if (!rawTxt) return;

        if (/^\[[^\]]+\]/.test(rawTxt)) {
          btn.remove();
          return;
        }

        const key = rawTxt.toLowerCase().normalize('NFC');
        if (seen.has(key)) {
          btn.remove();
        } else {
          seen.add(key);
        }
      });
    });
  }

  // ========================================================================
  // 4. TIỆN ÍCH CHUYỂN ĐỔI NGÀY THÁNG, TIỀN TỆ & BÓC TÁCH MÃ CĂN
  // ========================================================================
  function getCurrentSlug() {
    return window.location.pathname.replace(/^\/+|\/+$/g, '').split('/')[0].toLowerCase();
  }

  function getProjectDisplayName() {
    const h1 = document.querySelector('h1, .detail-title, .project-title');
    const txt = h1 ? String(h1.textContent || '').trim() : '';
    return txt || getCurrentSlug().toUpperCase();
  }

  function dateToExcelSerial(dateObj) {
    if (!(dateObj instanceof Date) || isNaN(dateObj.getTime())) return null;
    return Math.round(
      (Date.UTC(dateObj.getFullYear(), dateObj.getMonth(), dateObj.getDate()) -
        Date.UTC(1899, 11, 30)) /
        86400000
    );
  }

  function isoDateToExcelSerial(isoStr) {
    const m = String(isoStr || '').trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) return null;
    const y = parseInt(m[1], 10);
    const mo = parseInt(m[2], 10) - 1;
    const d = parseInt(m[3], 10);
    return Math.round((Date.UTC(y, mo, d) - Date.UTC(1899, 11, 30)) / 86400000);
  }

  function excelSerialToIsoDate(serial) {
    if (typeof serial !== 'number' || isNaN(serial)) return '';
    const utcDays = Math.floor(serial - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (isNaN(d.getTime())) return '';
    const yyyy = d.getUTCFullYear();
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const dd = String(d.getUTCDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }

  function excelSerialToDateStr(serial) {
    const utcDays = Math.floor(serial - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (isNaN(d.getTime())) return String(serial);
    const dd = String(d.getUTCDate()).padStart(2, '0');
    const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
    const yyyy = d.getUTCFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }

  function parseCurrencyString(raw) {
    if (typeof raw === 'number') return raw;
    const str = String(raw || '').trim().toLowerCase();
    if (!str || str === '—' || str.includes('liên hệ')) return 0;
    const ty = str.match(/([\d.,]+)\s*t[ỷy]/);
    const tr = str.match(/([\d.,]+)\s*(triệu|tr)/);
    if (ty || tr) {
      let total = 0;
      if (ty) total += parseFloat(ty[1].replace(/\./g, '').replace(',', '.')) * 1e9;
      if (tr) total += parseFloat(tr[1].replace(/\./g, '').replace(',', '.')) * 1e6;
      return Math.round(total);
    }
    const digits = str.replace(/[^\d]/g, '');
    return digits ? parseInt(digits, 10) : 0;
  }

  function parseAreaString(raw) {
    const n = parseFloat(String(raw || '').replace(/m2|m²/gi, '').trim().replace(',', '.'));
    return isNaN(n) ? 0 : n;
  }

  function parseAriaUnitCode(code) {
    const raw = String(code || '').trim().toUpperCase();
    if (!raw) return { tower: '', floor: null, axis: '' };

    const parts = raw.split(/[-._/\s]+/).filter(Boolean);
    let tower = '';
    let floor = null;
    let axis = '';

    if (parts.length >= 3) {
      tower = parts[0].replace(/[^A-Z0-9]/g, '');
      const fStr = parts[1].replace(/^[A-Z]+/, '');
      if (fStr === '12A') floor = 12;
      else if (fStr === '12B') floor = 13;
      else if (!isNaN(parseInt(fStr, 10))) floor = parseInt(fStr, 10);
      axis = parts[parts.length - 1].replace(/^0+(?=\d)/, '');
    } else if (parts.length === 2) {
      const m = parts[0].match(/^([A-Z]+)(\d+)$/);
      if (m) {
        tower = m[1];
        floor = parseInt(m[2], 10);
      }
      axis = parts[1].replace(/^0+(?=\d)/, '');
    }

    return { tower, floor, axis };
  }

  function extractAxisDiscountRules(wb) {
    const rules = [];
    wb.SheetNames.forEach((name) => {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) return;
      const range = window.XLSX.utils.decode_range(ws['!ref']);
      const maxR = Math.min(range.e.r, 65);
      const maxC = Math.min(range.e.c, 15);

      for (let r = 0; r <= maxR; r++) {
        for (let c = 0; c < maxC; c++) {
          const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
          const text = cell ? String(cell.v || '').trim() : '';
          if (!/trục\s*căn|\btrục\b/i.test(text)) continue;

          for (let nc = c + 1; nc <= Math.min(maxC, c + 3); nc++) {
            const nextCell = ws[window.XLSX.utils.encode_cell({ r, c: nc })];
            if (nextCell && typeof nextCell.v === 'number') {
              const towerMatch = text.match(/tòa\s*([A-Z0-9]+)/i);
              const floorMatch = text.match(/từ\s*tầng\s*(\d+)\s*đến\s*tầng\s*(\d+)/i);
              const axisPart = text.split(/từ\s*tầng|\-\s*tòa|\btòa\b/i)[0];
              const axes = (axisPart.match(/\b\d{1,3}[A-Z]?\b/gi) || []).map((a) =>
                a.toUpperCase().replace(/^0+(?=\d)/, '')
              );

              rules.push({
                label: text,
                amount: nextCell.v,
                tower: towerMatch ? towerMatch[1].toUpperCase() : '',
                minFloor: floorMatch ? parseInt(floorMatch[1], 10) : null,
                maxFloor: floorMatch ? parseInt(floorMatch[2], 10) : null,
                axes
              });
              break;
            }
          }
        }
      }
    });
    return rules;
  }

  function matchAxisRule(rules, unitCode) {
    const unit = parseAriaUnitCode(unitCode);
    if (!unit.axis || !rules.length) return null;

    let fallback = null;
    for (const rule of rules) {
      if (!rule.axes.includes(unit.axis)) continue;
      if (rule.tower && unit.tower && rule.tower !== unit.tower) continue;

      let floorOk = true;
      if (rule.minFloor !== null && rule.maxFloor !== null) {
        floorOk = unit.floor !== null && unit.floor >= rule.minFloor && unit.floor <= rule.maxFloor;
      }

      if (floorOk && (!rule.tower || rule.tower === unit.tower)) {
        return rule;
      }
      if (!fallback && floorOk) fallback = rule;
    }
    return fallback;
  }

  // ========================================================================
  // 5. TRÍCH XUẤT DANH SÁCH DROPDOWN TỪ DATA VALIDATION & VLOOKUP
  // ========================================================================
  function readRangeOptions(wb, defaultWs, refStr) {
    if (!refStr) return [];
    let targetWs = defaultWs;
    let rangePart = String(refStr).trim().replace(/^=/, '');

    if (rangePart.includes('!')) {
      const bangIdx = rangePart.lastIndexOf('!');
      const rawSheet = rangePart.slice(0, bangIdx).replace(/^'|'$/g, '');
      rangePart = rangePart.slice(bangIdx + 1);
      if (wb.Sheets[rawSheet]) {
        targetWs = wb.Sheets[rawSheet];
      }
    }

    const cleanRange = rangePart.replace(/\$/g, '');
    if (!cleanRange.includes(':')) {
      return cleanRange
        .replace(/^"|"$/g, '')
        .split(',')
        .map((s) => s.trim())
        .filter(Boolean);
    }

    try {
      const decoded = window.XLSX.utils.decode_range(cleanRange);
      const opts = [];
      const seen = new Set();
      for (let r = decoded.s.r; r <= decoded.e.r; r++) {
        const cell = targetWs[window.XLSX.utils.encode_cell({ r, c: decoded.s.c })];
        const val = cell && cell.v !== undefined && cell.v !== null ? String(cell.v).trim() : '';
        if (val && !seen.has(val)) {
          seen.add(val);
          opts.push(val);
        }
      }
      return opts;
    } catch (_) {
      return [];
    }
  }

  function extractDropdownOptionsForCell(wb, ws, a1, r, c) {
    // 1. Kiểm tra Data Validation gốc của Excel (nếu có)
    const dvs = ws['!dataValidation'] || [];
    for (const dv of dvs) {
      if (dv.type && dv.type !== 'list') continue;
      const sqrefs = String(dv.sqref || '').split(/\s+/).filter(Boolean);
      for (const sq of sqrefs) {
        const cleanSq = sq.replace(/\$/g, '');
        try {
          if (cleanSq.includes(':')) {
            const rng = window.XLSX.utils.decode_range(cleanSq);
            if (r >= rng.s.r && r <= rng.e.r && c >= rng.s.c && c <= rng.e.c) {
              const opts = readRangeOptions(wb, ws, dv.formula1);
              if (opts.length) return opts;
            }
          } else if (cleanSq.toUpperCase() === a1.toUpperCase()) {
            const opts = readRangeOptions(wb, ws, dv.formula1);
            if (opts.length) return opts;
          }
        } catch (_) {}
      }
    }

    // 2. Quét công thức VLOOKUP(a1, range, ...) trong cùng sheet để lấy danh sách tra cứu chuẩn
    if (!ws['!ref']) return [];
    const sheetRange = window.XLSX.utils.decode_range(ws['!ref']);
    const escapedA1 = a1.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const vlookupRe = new RegExp(
      `VLOOKUP\\s*\\(\\s*\\$?${escapedA1}\\s*,\\s*([^,]+)\\s*,`,
      'i'
    );

    for (let rr = 0; rr <= sheetRange.e.r; rr++) {
      for (let cc = 0; cc <= sheetRange.e.c; cc++) {
        const cell = ws[window.XLSX.utils.encode_cell({ r: rr, c: cc })];
        if (!cell || !cell.f) continue;
        const m = String(cell.f).match(vlookupRe);
        if (m && m[1]) {
          const opts = readRangeOptions(wb, ws, m[1]);
          if (opts.length) return opts;
        }
      }
    }

    return [];
  }

  // ========================================================================
  // 6. ĐỌC FILE .XLSX & XÂY ĐỒ THỊ CÔNG THỨC HYPERFORMULA
  // ========================================================================
  function normalizeExcelFormula(rawFormula) {
    let f = String(rawFormula || '').trim();
    if (!f) return '';
    // Loại bỏ tiền tố _xlfn. / _xlws. để HyperFormula tính chuẩn các hàm mới
    f = f.replace(/_xl(?:fn|ws)\./gi, '');
    // Bọc VLOOKUP cấp ngoài cùng bằng IFERROR(..., 0) để tránh #N/A làm sập dây chuyền khi ô chọn trống
    if (/^VLOOKUP\s*\(/i.test(f)) {
      f = `IFERROR(${f}, 0)`;
    }
    return '=' + f;
  }

  async function loadProjectWorkbook(slug) {
    if (workbookCache.has(slug)) return workbookCache.get(slug);

    await ensureExcelEngines();
    const candidates = [`/ptg/${slug}.xlsx`, `/ptg/${slug.toUpperCase()}.xlsx`];
    let arrayBuf = null;

    for (const url of candidates) {
      try {
        const res = await fetch(url);
        if (res.ok) {
          arrayBuf = await res.arrayBuffer();
          break;
        }
      } catch (_) {}
    }

    if (!arrayBuf) {
      throw new Error(`Chưa có file /ptg/${slug}.xlsx trên hệ thống`);
    }

    const wb = window.XLSX.read(arrayBuf, {
      type: 'array',
      cellFormula: true,
      cellNF: true,
      cellStyles: true,
      cellDates: true
    });

    // Lọc bỏ sheet ẩn (Hidden = 1 hoặc 2 trong wb.Workbook.Sheets) và sheet dữ liệu phụ
    const hiddenSheets = new Set(
      (wb.Workbook && Array.isArray(wb.Workbook.Sheets) ? wb.Workbook.Sheets : [])
        .filter((s) => s && s.Hidden && Number(s.Hidden) !== 0)
        .map((s) => s.name)
    );

    const visibleSheets = wb.SheetNames.filter(
      (n) => !hiddenSheets.has(n) && !/giỏ|bảng hàng|data|config|tra cứu/i.test(n)
    );

    const hfSheets = {};
    wb.SheetNames.forEach((sName) => {
      const ws = wb.Sheets[sName];
      if (!ws || !ws['!ref']) {
        hfSheets[sName] = [[]];
        return;
      }
      const range = window.XLSX.utils.decode_range(ws['!ref']);
      const maxR = Math.min(Math.max(range.e.r, 100), 350);
      const maxC = Math.min(Math.max(range.e.c, 18), 40);
      const grid = [];

      for (let r = 0; r <= maxR; r++) {
        const rowArr = [];
        for (let c = 0; c <= maxC; c++) {
          const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
          if (!cell) {
            rowArr.push(null);
          } else if (cell.f) {
            rowArr.push(normalizeExcelFormula(cell.f));
          } else if (cell.v instanceof Date) {
            rowArr.push(dateToExcelSerial(cell.v));
          } else if (typeof cell.v === 'string') {
            rowArr.push(cell.v.trim());
          } else {
            rowArr.push(cell.v !== undefined ? cell.v : null);
          }
        }
        grid.push(rowArr);
      }
      hfSheets[sName] = grid;
    });

    const hf = window.HyperFormula.buildFromSheets(hfSheets, {
      licenseKey: 'gpl-v3',
      nullDate: { year: 1899, month: 12, day: 30 }
    });

    const axisRules = extractAxisDiscountRules(wb);
    const pack = { wb, hf, visibleSheets, axisRules };
    workbookCache.set(slug, pack);
    return pack;
  }

  function detectEditableInputs(wb, hf, sheetName) {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) return { inputs: [], axisLabelCell: null, axisAmountCell: null, primaryValueCol: null };

    const sheetId = hf.getSheetId(sheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);
    const merges = ws['!merges'] || [];
    const maxR = Math.min(range.e.r, 65);
    const maxC = Math.min(range.e.c, 12);

    const findMergeMaster = (r, c) => {
      const m = merges.find((mg) => r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c);
      return m ? { r: m.s.r, c: m.s.c, colSpan: m.e.c - m.s.c + 1 } : { r, c, colSpan: 1 };
    };

    // Xác định ranh giới cột bảng tham chiếu bên phải (vd cột J "* Tự điền thông tin")
    let refTableStartCol = maxC + 1;
    for (let r = 0; r <= Math.min(maxR, 25); r++) {
      for (let c = 2; c <= maxC; c++) {
        const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
        const txt = cell ? String(cell.v || '').trim().toLowerCase() : '';
        if (txt.startsWith('*') || txt.includes('tự điền thông tin') || txt.includes('loại trục căn')) {
          if (c < refTableStartCol) refTableStartCol = c;
        }
      }
    }

    // Xác định dòng bắt đầu bảng "CÁC ĐỢT THANH TOÁN" và cột giá trị chính (cột G / F / I / D)
    let scheduleStartRow = maxR + 1;
    const valColVotes = new Map();
    for (let r = 0; r <= maxR; r++) {
      let rowText = '';
      for (let c = 0; c < refTableStartCol; c++) {
        const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
        const v = cell ? String(cell.v || '').trim() : '';
        if (v) rowText += ' ' + v.toLowerCase();
      }
      if (/các\s*đợt\s*thanh\s*toán|tiến\s*độ\s*thanh\s*toán\s*dự\s*kiến/.test(rowText)) {
        scheduleStartRow = r;
        break;
      }
      if (r >= 3) {
        for (let c = 2; c < refTableStartCol; c++) {
          const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
          if (cell && (cell.f || typeof cell.v === 'number')) {
            valColVotes.set(c, (valColVotes.get(c) || 0) + 1);
          }
        }
      }
    }

    let primaryValueCol = null;
    let bestVote = 0;
    valColVotes.forEach((cnt, colIdx) => {
      if (cnt > bestVote || (cnt === bestVote && colIdx > primaryValueCol)) {
        bestVote = cnt;
        primaryValueCol = colIdx;
      }
    });

    const inputs = [];
    const seen = new Set();
    let axisLabelCell = null;
    let axisAmountCell = null;

    const classifyBind = (lowTxt) => {
      if (/mã\s*căn/.test(lowTxt)) return 'macan';
      if (/diện\s*tích/.test(lowTxt)) return 'dientich';
      if (/loại\s*căn|loại\s*hình\s*căn/.test(lowTxt)) return 'loaican';
      if (/giá\s*trị\s*căn\s*hộ.*vat|giá\s*niêm\s*yết/.test(lowTxt)) return 'giaban';
      if (/chiết\s*khấu\s*dành\s*cho\s*căn/.test(lowTxt)) return 'cktruc';
      if (/ngày\s*đặt\s*cọc|đặt\s*cọc/.test(lowTxt)) return 'ngaycoc';
      return '';
    };

    for (let r = 0; r <= maxR; r++) {
      let rowHasStarMarker = false;
      for (let mc = 0; mc <= 1; mc++) {
        const markCell = ws[window.XLSX.utils.encode_cell({ r, c: mc })];
        const markVal = markCell ? String(markCell.v || '').trim() : '';
        if (markVal === '*' || markVal === '(*)') {
          rowHasStarMarker = true;
          break;
        }
      }

      for (let c = 0; c < refTableStartCol; c++) {
        const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
        const rawTxt = cell ? String(cell.v || '').trim() : '';
        if (!rawTxt || rawTxt === '*' || rawTxt === '(*)' || rawTxt.startsWith('*')) continue;

        const low = rawTxt.toLowerCase();
        const bind = classifyBind(low);
        const isLabelStar = rawTxt.includes('*');

        if (!rowHasStarMarker && !isLabelStar && !bind) continue;
        if (c >= 4 && !isLabelStar && bind !== 'ngaycoc') continue;

        const m = findMergeMaster(r, c);
        const startSearchCol = m.c + m.colSpan;
        if (startSearchCol >= refTableStartCol) continue;

        if (bind === 'cktruc') {
          const valMaster = findMergeMaster(r, startSearchCol);
          const a1 = window.XLSX.utils.encode_cell({ r: valMaster.r, c: valMaster.c });
          axisLabelCell = { sheetId, r: valMaster.r, c: valMaster.c, a1 };
          const nextCol = primaryValueCol !== null && primaryValueCol > valMaster.c ? primaryValueCol : valMaster.c + valMaster.colSpan;
          if (nextCol < refTableStartCol) {
            const amtMaster = findMergeMaster(r, nextCol);
            const amtA1 = window.XLSX.utils.encode_cell({ r: amtMaster.r, c: amtMaster.c });
            axisAmountCell = {
              sheetId,
              r: amtMaster.r,
              c: amtMaster.c,
              a1: amtA1,
              hasFormula: Boolean(ws[amtA1] && ws[amtA1].f)
            };
          }
          break;
        }

        // Xây dựng thứ tự cột ứng viên: nếu nằm ở phần trên bảng thanh toán và có primaryValueCol,
        // luôn ưu tiên cột giá trị chính (cột G/F/I/D) để tránh bắt nhầm vào ô trống chưa merge ở giữa!
        const candidateCols = [];
        if (r < scheduleStartRow && primaryValueCol !== null && primaryValueCol >= startSearchCol && primaryValueCol < refTableStartCol) {
          candidateCols.push(primaryValueCol);
        }
        for (let vc = startSearchCol; vc < refTableStartCol; vc++) {
          if (!candidateCols.includes(vc)) candidateCols.push(vc);
        }

        for (const vc of candidateCols) {
          const valMaster = findMergeMaster(r, vc);
          if (valMaster.r !== r) continue;
          const a1 = window.XLSX.utils.encode_cell({ r: valMaster.r, c: valMaster.c });
          if (seen.has(a1)) continue;

          const targetCell = ws[a1];
          const hasFormula = Boolean(targetCell && targetCell.f);
          if (hasFormula) continue;

          const dropdownOpts = extractDropdownOptionsForCell(
            wb,
            ws,
            a1,
            valMaster.r,
            valMaster.c
          );
          const curVal = hf.getCellValue({ sheet: sheetId, row: valMaster.r, col: valMaster.c });
          const numFmt = (targetCell && targetCell.z) || '';
          const fmtLow = String(numFmt).toLowerCase();

          const isDateCell =
            bind === 'ngaycoc' ||
            ((/[dmy]/.test(fmtLow) && !fmtLow.includes('0') && !fmtLow.includes('#')) &&
              typeof curVal === 'number' &&
              curVal >= 35000 &&
              curVal <= 65000);

          if (bind === 'ngaycoc' && !isDateCell && !rowHasStarMarker) continue;

          if (
            rowHasStarMarker &&
            !dropdownOpts.length &&
            !isDateCell &&
            typeof curVal === 'string' &&
            curVal.length > 35
          ) {
            continue;
          }

          seen.add(a1);

          const isPercent = fmtLow.includes('%');
          const isArea =
            bind === 'dientich' || (/diện\s*tích|\(m2\)|\(m²\)/.test(low) && !/đơn\s*giá/.test(low));
          const isNum =
            typeof curVal === 'number' ||
            isArea ||
            /giá|chiết\s*khấu|quà\s*tặng|số\s*tiền|ưu\s*đãi/.test(low);

          let fieldType = 'text';
          let fieldVal = curVal !== null && curVal !== undefined ? String(curVal).trim() : '';

          if (dropdownOpts.length > 0) {
            fieldType = 'dropdown';
            if (!fieldVal && dropdownOpts.length > 0) {
              fieldVal = '';
            }
          } else if (isDateCell) {
            fieldType = 'date';
            fieldVal =
              typeof curVal === 'number'
                ? excelSerialToIsoDate(curVal)
                : String(curVal || '');
          } else if (isPercent) {
            fieldType = 'percent';
            fieldVal = typeof curVal === 'number' ? Number((curVal * 100).toFixed(4)) : 0;
          } else if (isArea) {
            fieldType = 'area';
            fieldVal = typeof curVal === 'number' ? curVal : 0;
          } else if (isNum && bind !== 'macan' && bind !== 'loaican') {
            fieldType = 'currency';
            fieldVal = typeof curVal === 'number' ? curVal : 0;
          }

          inputs.push({
            sheetId,
            r: valMaster.r,
            c: valMaster.c,
            a1,
            bind,
            label: rawTxt.replace(/\*+$/g, '').trim(),
            type: fieldType,
            options: dropdownOpts,
            value: fieldVal
          });
          break;
        }
        break;
      }
    }

    return { inputs, axisLabelCell, axisAmountCell, primaryValueCol };
  }

  // Tự động vá công thức chiết khấu trên HyperFormula nếu file Excel gốc bỏ sót ô ưu đãi (vd G11, G13 trong Aria Bay)
  function patchDiscountFormulasIfNeeded(wb, hf, sheetName, inputs) {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) return;
    const sheetId = hf.getSheetId(sheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);
    const maxR = Math.min(range.e.r, 35);

    let discountHeaderRow = -1;
    let discountTotalCell = null;
    let afterDiscountRow = -1;

    for (let r = 0; r <= maxR; r++) {
      let rowLbl = '';
      for (let c = 0; c <= 4; c++) {
        const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
        if (cell && cell.v !== undefined) rowLbl += ' ' + String(cell.v).toLowerCase();
      }
      if (/chiết\s*khấu,\s*khuyến\s*mại|tổng\s*giá\s*trị\s*chiết\s*khấu/.test(rowLbl) && discountHeaderRow === -1) {
        discountHeaderRow = r;
        for (let c = 3; c <= 10; c++) {
          const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
          if (cell && cell.f) {
            discountTotalCell = { r, c, a1: window.XLSX.utils.encode_cell({ r, c }), f: String(cell.f) };
            break;
          }
        }
      } else if (discountHeaderRow !== -1 && /giá\s*trị\s*căn\s*hộ\s*sau\s*ck/.test(rowLbl)) {
        afterDiscountRow = r;
        break;
      }
    }

    if (discountHeaderRow === -1 || !discountTotalCell || afterDiscountRow === -1) return;

    // Tìm các ô input tiền tệ (hoặc ô link cross-sheet) nằm trong khối Chiết khấu & Khuyến mại
    const extraRefs = [];
    for (let r = discountHeaderRow + 1; r < afterDiscountRow; r++) {
      const c = discountTotalCell.c;
      const a1 = window.XLSX.utils.encode_cell({ r, c });
      const rawCell = ws[a1];
      const isEditableInput = inputs.some((inp) => inp.r === r && inp.c === c && inp.type === 'currency');
      const isCrossSheetRef = rawCell && rawCell.f && String(rawCell.f).includes('!');
      if (!isEditableInput && !isCrossSheetRef) continue;

      const refRe = new RegExp(`\$?${a1}\b`, 'i');
      if (!refRe.test(discountTotalCell.f)) {
        extraRefs.push(a1);
      }
    }

    if (!extraRefs.length) return;

    // 1. Cộng thêm các ô ưu đãi bị sót vào ô tổng Chiết Khấu, Khuyến mại (vd G10 = G14+G18+G12+G16 + G11 + G13)
    const patchedTotal = '=' + discountTotalCell.f.replace(/^=/, '') + '+' + extraRefs.join('+');
    hf.setCellContents({ sheet: sheetId, row: discountTotalCell.r, col: discountTotalCell.c }, [[patchedTotal]]);

    // 2. Trừ thêm các ô ưu đãi bị sót vào các dòng tính chiết khấu % nối tiếp bên dưới (vd G16, G18)
    for (let r = discountHeaderRow + 1; r < afterDiscountRow; r++) {
      const c = discountTotalCell.c;
      const rawCell = ws[window.XLSX.utils.encode_cell({ r, c })];
      if (!rawCell || !rawCell.f) continue;
      let fStr = String(rawCell.f);
      if (!/ROUND\s*\(/i.test(fStr)) continue;

      const missingInRow = extraRefs.filter((refA1) => !new RegExp(`\$?${refA1}\b`, 'i').test(fStr));
      if (!missingInRow.length) continue;

      // Chèn -G11-G13 ngay sau ô giá trị trước VAT (vd G9-G12-G14 -> G9-G11-G13-G12-G14)
      const patchedRowFormula = fStr.replace(
        /(\(\s*\$?[A-Z]+\d+)/i,
        `$1-${missingInRow.join('-')}`
      );
      if (patchedRowFormula !== fStr) {
        hf.setCellContents({ sheet: sheetId, row: r, col: c }, [['=' + patchedRowFormula.replace(/^=/, '')]]);
      }
    }
  }

  function writeSingleInputToHf(hf, inp) {
    let writeVal = 0;
    if (inp.type === 'percent') {
      writeVal = (Number(inp.value) || 0) / 100;
    } else if (inp.type === 'currency' || inp.type === 'area') {
      writeVal = inp.value === '' || inp.value === null || inp.value === undefined ? 0 : Number(inp.value) || 0;
    } else if (inp.type === 'date') {
      const serial = isoDateToExcelSerial(inp.value);
      writeVal = serial !== null ? serial : String(inp.value || '');
    } else {
      writeVal = String(inp.value || '').trim();
    }

    hf.setCellContents({ sheet: inp.sheetId, row: inp.r, col: inp.c }, [[writeVal]]);
  }

  function applyInputsToHyperFormula(prefill = null, editedField = null) {
    const {
      wb,
      hf,
      visibleSheets,
      inputsBySheet,
      axisRules,
      axisCellsBySheet
    } = currentState;
    if (!wb || !hf) return;

    // 1. Áp dụng dữ liệu căn hộ từ bảng hàng (nếu mở từ nút "Tính giá") cho tất cả các tab
    if (prefill) {
      visibleSheets.forEach((sName) => {
        const list = inputsBySheet[sName] || [];
        list.forEach((inp) => {
          if (inp.bind === 'macan' && prefill.unitCode) inp.value = prefill.unitCode;
          if (inp.bind === 'loaican' && prefill.unitType) inp.value = prefill.unitType;
          if (inp.bind === 'dientich' && prefill.area > 0) inp.value = prefill.area;
          if (inp.bind === 'giaban' && prefill.price > 0) inp.value = prefill.price;
        });
      });
    }

    // 2. Đồng bộ giá trị vừa sửa trên tab hiện tại sang các tab phương án thanh toán khác
    if (editedField) {
      const normLabel = editedField.label.toLowerCase().replace(/\s+/g, ' ').trim();
      visibleSheets.forEach((sName) => {
        const list = inputsBySheet[sName] || [];
        list.forEach((inp) => {
          if (inp === editedField) return;
          const sameBind = editedField.bind && inp.bind === editedField.bind;
          const sameLabel =
            normLabel &&
            inp.label.toLowerCase().replace(/\s+/g, ' ').trim() === normLabel &&
            inp.type === editedField.type;
          const sameRowCurrency =
            editedField.type === 'currency' &&
            inp.type === 'currency' &&
            inp.r === editedField.r &&
            inp.r >= 10 &&
            inp.r <= 14;
          if (sameBind || sameLabel || sameRowCurrency) {
            inp.value = editedField.value;
          }
        });
      });
    }

    // 3. Ghi toàn bộ giá trị input vào HyperFormula & cập nhật chiết khấu trục căn
    visibleSheets.forEach((sName) => {
      const list = inputsBySheet[sName] || [];
      let sheetUnitCode = '';

      list.forEach((inp) => {
        if (inp.bind === 'macan') sheetUnitCode = String(inp.value || '').trim();
        writeSingleInputToHf(hf, inp);
      });

      const axisMeta = axisCellsBySheet[sName];
      if (axisRules && axisRules.length > 0 && axisMeta && (axisMeta.labelCell || axisMeta.amountCell)) {
        const matched = matchAxisRule(axisRules, sheetUnitCode);
        if (matched) {
          if (axisMeta.labelCell) {
            hf.setCellContents(
              { sheet: axisMeta.labelCell.sheetId, row: axisMeta.labelCell.r, col: axisMeta.labelCell.c },
              [[matched.label]]
            );
          }
          if (axisMeta.amountCell && !axisMeta.amountCell.hasFormula) {
            hf.setCellContents(
              { sheet: axisMeta.amountCell.sheetId, row: axisMeta.amountCell.r, col: axisMeta.amountCell.c },
              [[matched.amount]]
            );
          }
        } else {
          if (axisMeta.labelCell) {
            hf.setCellContents(
              { sheet: axisMeta.labelCell.sheetId, row: axisMeta.labelCell.r, col: axisMeta.labelCell.c },
              [['Không áp dụng']]
            );
          }
          if (axisMeta.amountCell && !axisMeta.amountCell.hasFormula) {
            hf.setCellContents(
              { sheet: axisMeta.amountCell.sheetId, row: axisMeta.amountCell.r, col: axisMeta.amountCell.c },
              [[0]]
            );
          }
        }
      }
    });
  }

  // ========================================================================
  // 7. ĐỊNH DẠNG SỐ / NGÀY THÁNG, CẮT CỘT THỪA & TÍNH ĐỘ RỘNG CỘT THÔNG MINH
  // ========================================================================
  function formatCellDisplay(val, numFmt, isDateCol = false, isAreaRow = false) {
    if (val === null || val === undefined || val === '') return '';
    if (typeof val !== 'number' || isNaN(val)) {
      const s = String(val);
      return s.startsWith('#') ? '—' : s;
    }

    const fmt = String(numFmt || '').toLowerCase();

    // Diện tích (m2 / m²): luôn định dạng số thập phân 2 chữ số, không dính ký tự ₫
    if (isAreaRow) {
      return val.toLocaleString('vi-VN', {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
      });
    }

    // Nhận diện định dạng ngày của Excel (ví dụ 46185 -> 12/06/2026)
    if (
      (isDateCol || (/[dmy]/.test(fmt) && !fmt.includes('0') && !fmt.includes('#'))) &&
      val >= 35000 &&
      val <= 65000
    ) {
      return excelSerialToDateStr(val);
    }

    if (fmt.includes('%')) {
      return (val * 100).toLocaleString('vi-VN', { maximumFractionDigits: 2 }) + '%';
    }
    if (fmt.includes('0.00') || (Math.abs(val) < 1000 && val % 1 !== 0)) {
      return val.toLocaleString('vi-VN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    return Math.round(val).toLocaleString('vi-VN');
  }

  function classifyRowSemantic(texts, rIdx) {
    const joined = texts.join(' ').trim().toLowerCase();
    if (rIdx === 0 || joined.includes('phiếu tính giá')) return 'ptg-row-banner';
    if (rIdx === 1) return 'ptg-row-subtitle';
    if (
      /^(thông tin căn hộ|thông tin giá trị căn hộ|các đợt thanh toán|tiến độ thanh toán dự kiến)$/i.test(
        joined
      )
    ) {
      return 'ptg-row-section';
    }
    if (joined.includes('đợt') && (joined.includes('tỷ lệ') || joined.includes('ngày tt'))) {
      return 'ptg-row-tablehead';
    }
    if (/^(tổng giá trị hđ|tổng cộng|tổng)(\b|$)/i.test(joined) || joined.includes('tổng giá trị hđ')) {
      return 'ptg-row-total';
    }
    if (joined.includes('giá trị căn hộ sau ck')) {
      return 'ptg-row-subtotal';
    }
    if (joined.includes('chiết khấu') || joined.includes('ưu đãi')) {
      return 'ptg-row-discount';
    }
    return '';
  }

  function buildSheetViewModel(sheetName) {
    const { wb, hf } = currentState;
    const ws = wb.Sheets[sheetName];
    const sheetId = hf.getSheetId(sheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);

    // 1. Xác định cột bắt đầu (loại bỏ cột trống A và cột dấu * B bên trái)
    let minCol = 0;
    const rawMaxC = Math.min(range.e.c, 15);
    const rawMaxR = Math.min(range.e.r, 85);

    while (minCol < rawMaxC) {
      let hasRealContent = false;
      for (let r = 0; r <= rawMaxR; r++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: minCol });
        const s = v !== null && v !== undefined ? String(v).trim() : '';
        if (s !== '' && s !== '*' && s !== '(*)') {
          hasRealContent = true;
          break;
        }
      }
      if (hasRealContent) break;
      minCol++;
    }

    // 2. Xác định cột kết thúc (loại bỏ bảng tham chiếu phụ "* Tự điền" và cột số ngày phụ bên phải)
    let maxCol = rawMaxC;
    for (let r = 0; r <= Math.min(rawMaxR, 25); r++) {
      for (let c = minCol + 1; c <= maxCol; c++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        const txt = String(v || '').trim().toLowerCase();
        if (txt.startsWith('*') || txt.includes('tự điền thông tin') || txt.includes('loại trục căn')) {
          if (c - 1 < maxCol) maxCol = c - 1;
        }
      }
    }

    // Cắt cột số ngày phụ trợ nằm sau cột "Tiến độ thanh toán"
    for (let r = 0; r <= Math.min(rawMaxR, 45); r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const v = String(hf.getCellValue({ sheet: sheetId, row: r, col: c }) || '')
          .trim()
          .toLowerCase();
        if (v === 'tiến độ thanh toán' || v === 'diễn giải tiến độ') {
          const m = (ws['!merges'] || []).find(
            (mg) => r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c
          );
          const endOfScheduleCol = m ? m.e.c : c;
          if (endOfScheduleCol < maxCol) maxCol = endOfScheduleCol;
        }
      }
    }

    while (maxCol > minCol) {
      let hasAny = false;
      for (let r = 0; r <= rawMaxR; r++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: maxCol });
        if (v !== null && v !== undefined && String(v).trim() !== '') {
          hasAny = true;
          break;
        }
      }
      if (hasAny) break;
      maxCol--;
    }

    // 3. Xác định dòng cuối cùng có dữ liệu
    let maxRow = rawMaxR;
    while (maxRow > 1) {
      let hasAny = false;
      for (let c = minCol; c <= maxCol; c++) {
        const v = hf.getCellValue({ sheet: sheetId, row: maxRow, col: c });
        if (v !== null && v !== undefined && String(v).trim() !== '') {
          hasAny = true;
          break;
        }
      }
      if (hasAny) break;
      maxRow--;
    }

    // Nhận diện cột Ngày TT để format chuẩn DD/MM/YYYY
    const dateCols = new Set();
    for (let r = 0; r <= Math.min(maxRow, 45); r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const v = String(hf.getCellValue({ sheet: sheetId, row: r, col: c }) || '')
          .trim()
          .toLowerCase();
        if (v.includes('ngày tt') || v.includes('ngày thanh toán')) {
          dateCols.add(c);
        }
      }
    }

    // 4. Quy đổi tọa độ Merge theo (minCol..maxCol)
    const merges = (ws['!merges'] || [])
      .filter((m) => m.s.r <= maxRow && m.e.c >= minCol && m.s.c <= maxCol)
      .map((m) => {
        const r1 = m.s.r;
        const r2 = Math.min(m.e.r, maxRow);
        const c1 = Math.max(m.s.c, minCol) - minCol;
        const c2 = Math.min(m.e.c, maxCol) - minCol;
        return {
          r1,
          c1,
          r2,
          c2,
          rowSpan: r2 - r1 + 1,
          colSpan: c2 - c1 + 1
        };
      });

    const colCount = maxCol - minCol + 1;
    const rows = [];

    for (let r = 0; r <= maxRow; r++) {
      // Kiểm tra nhãn dòng để nhận diện dòng Diện tích (m2 / m²)
      let rowLabelJoined = '';
      for (let c = minCol; c <= maxCol; c++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        if (typeof v === 'string') rowLabelJoined += ' ' + v;
      }
      const lowRowLabel = rowLabelJoined.toLowerCase();
      const isAreaRow =
        (/diện\s*tích|\(m2\)|\(m²\)/.test(lowRowLabel) && !/đơn\s*giá/.test(lowRowLabel));

      const rowCells = [];
      const rowTexts = [];
      for (let c = minCol; c <= maxCol; c++) {
        const a1 = window.XLSX.utils.encode_cell({ r, c });
        const rawCell = ws[a1];
        const rawVal = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        const isDate = dateCols.has(c);
        const formatted = formatCellDisplay(rawVal, rawCell && rawCell.z, isDate, isAreaRow);
        const cleanVal = formatted.trim().startsWith('*') ? '' : formatted;
        const isBold =
          Boolean(rawCell && rawCell.s && rawCell.s.font && rawCell.s.font.bold) || r <= 2;

        rowTexts.push(cleanVal);
        rowCells.push({
          a1,
          val: cleanVal,
          isNum: typeof rawVal === 'number' || isDate,
          bold: isBold
        });
      }
      rows.push({
        cells: rowCells,
        rowClass: classifyRowSemantic(rowTexts, r)
      });
    }

    // 5. Tính độ rộng tối ưu cho từng cột (dùng chung cho Web và Ảnh PNG)
    const skipSet = new Set();
    merges.forEach((m) => {
      for (let rr = m.r1; rr <= m.r2; rr++) {
        for (let cc = m.c1; cc <= m.c2; cc++) {
          if (rr !== m.r1 || cc !== m.c1) skipSet.add(`${rr}_${cc}`);
        }
      }
    });

    const colWidths = Array(colCount).fill(74);
    for (let c = 0; c < colCount; c++) {
      let maxChars = 0;
      let hasLongDesc = false;
      let hasNumber = false;

      for (let r = 2; r < rows.length; r++) {
        if (skipSet.has(`${r}_${c}`)) continue;
        const m = merges.find((mg) => mg.r1 === r && mg.c1 === c);
        if (m && m.colSpan > 1) continue;

        const cell = rows[r].cells[c];
        const txt = String(cell.val || '').trim();
        if (!txt) continue;

        if (cell.isNum) {
          hasNumber = true;
          if (txt.length > maxChars) maxChars = txt.length;
        } else {
          if (txt.length > 22) hasLongDesc = true;
          if (txt.length > maxChars) maxChars = txt.length;
        }
      }

      if (c === 0) {
        colWidths[c] = 225;
      } else if (hasLongDesc) {
        colWidths[c] = 230;
      } else if (hasNumber) {
        colWidths[c] = Math.max(96, Math.min(132, maxChars * 8 + 22));
      } else if (maxChars > 0) {
        colWidths[c] = Math.max(82, Math.min(130, maxChars * 7.5 + 20));
      } else {
        colWidths[c] = 68;
      }
    }

    return { name: sheetName, rows, merges, colCount, colWidths };
  }

  // ========================================================================
  // 8. GIAO DIỆN MODAL PTG & CẬP NHẬT REALTIME
  // ========================================================================
  function ensureModal() {
    if (document.getElementById('avhPtgOverlay')) return;
    const el = document.createElement('div');
    el.id = 'avhPtgOverlay';
    el.className = 'avh-ps-overlay';
    el.innerHTML = `
      <div class="avh-ps-modal avh-ps-full-modal">
        <div class="avh-ps-head">
          <div class="avh-ps-head-left">
            <span class="avh-ps-badge">PHIẾU TÍNH GIÁ</span>
            <h2 class="avh-ps-title" id="avhPtgTitle">Phiếu tính giá</h2>
            <span class="avh-ps-status-tag" id="avhPtgStatusTag">Tự động nhảy số realtime</span>
          </div>
          <div class="avh-ps-head-actions">
            <button type="button" class="btn-glass" id="avhPtgDownloadImgBtn">
              <i data-lucide="image" style="width:14px;height:14px;"></i>
              <span>Tải ảnh</span>
            </button>
            <button type="button" class="btn-glass" id="avhPtgPrintBtn">
              <i data-lucide="printer" style="width:14px;height:14px;"></i>
              <span>In / PDF</span>
            </button>
            <button type="button" class="btn-glass icon-only" id="avhPtgCloseBtn" aria-label="Đóng">
              <i data-lucide="x" style="width:16px;height:16px;"></i>
            </button>
          </div>
        </div>

        <div class="avh-ps-toolbar-row" id="avhPtgToolbarRow">
          <div class="avh-ps-tabs-bar" id="avhPtgTabsBar"></div>
        </div>

        <div class="avh-ps-sheet-canvas" id="avhPtgSheetPreview"></div>
      </div>
    `;
    document.body.appendChild(el);

    el.addEventListener('click', (e) => {
      if (e.target === el) closeModal();
    });
    document.getElementById('avhPtgCloseBtn').addEventListener('click', closeModal);
    document.getElementById('avhPtgPrintBtn').addEventListener('click', () => window.print());
    document.getElementById('avhPtgDownloadImgBtn').addEventListener('click', downloadSheetAsHighResImage);

    if (window.lucide) window.lucide.createIcons();
  }

  function renderActiveSheet() {
    const { visibleSheets, activeTabIdx, inputsBySheet } = currentState;
    const bar = document.getElementById('avhPtgTabsBar');
    const preview = document.getElementById('avhPtgSheetPreview');

    bar.innerHTML = visibleSheets
      .map(
        (name, idx) => `
      <button type="button" class="avh-ps-tab-btn ${idx === activeTabIdx ? 'active' : ''}" data-tidx="${idx}">
        <span>${name}</span>
      </button>
    `
      )
      .join('');

    bar.querySelectorAll('.avh-ps-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        currentState.activeTabIdx = parseInt(btn.dataset.tidx, 10);
        renderActiveSheet();
      });
    });

    const activeName = visibleSheets[activeTabIdx];
    const vm = buildSheetViewModel(activeName);
    const activeInputs = inputsBySheet[activeName] || [];

    const mergeMasterMap = new Map();
    const skipCells = new Set();
    const rowsInVerticalMerge = new Set();

    vm.merges.forEach((m) => {
      mergeMasterMap.set(`${m.r1}_${m.c1}`, m);
      for (let rr = m.r1; rr <= m.r2; rr++) {
        if (m.rowSpan > 1) rowsInVerticalMerge.add(rr);
        for (let cc = m.c1; cc <= m.c2; cc++) {
          if (rr !== m.r1 || cc !== m.c1) skipCells.add(`${rr}_${cc}`);
        }
      }
    });

    const editableMap = new Map();
    activeInputs.forEach((inp, idx) => editableMap.set(inp.a1, { field: inp, idx }));

    const totalTableW = vm.colWidths.reduce((a, b) => a + b, 0);
    const colGroupHtml = `<colgroup>${vm.colWidths
      .map((w) => `<col style="width:${w}px;">`)
      .join('')}</colgroup>`;

    let html = `<table class="avh-ps-full-table" style="min-width:${totalTableW}px;">${colGroupHtml}<tbody>`;
    vm.rows.forEach((rowObj, rIdx) => {
      const row = rowObj.cells;
      const hasContent =
        rowsInVerticalMerge.has(rIdx) ||
        row.some(
          (cell, cIdx) =>
            !skipCells.has(`${rIdx}_${cIdx}`) &&
            (String(cell.val || '').trim() !== '' || editableMap.has(cell.a1))
        );
      if (!hasContent) return;

      html += `<tr class="${rowObj.rowClass}">`;
      for (let cIdx = 0; cIdx < vm.colCount; cIdx++) {
        if (skipCells.has(`${rIdx}_${cIdx}`)) continue;

        const cell = row[cIdx];
        const m = mergeMasterMap.get(`${rIdx}_${cIdx}`);
        const spanAttrs = `${m && m.rowSpan > 1 ? ` rowspan="${m.rowSpan}"` : ''}${
          m && m.colSpan > 1 ? ` colspan="${m.colSpan}"` : ''
        }`;

        const editEntry = editableMap.get(cell.a1);
        if (editEntry) {
          const f = editEntry.field;
          if (f.type === 'dropdown') {
            const curStr = String(f.value || '').trim();
            const optsHtml = [
              `<option value="">— Chọn ưu đãi —</option>`,
              ...f.options.map((opt) => {
                const escaped = opt.replace(/"/g, '&quot;');
                const selected = opt === curStr ? ' selected' : '';
                return `<option value="${escaped}"${selected}>${opt}</option>`;
              })
            ].join('');
            html += `
              <td${spanAttrs} class="avh-ps-editable-cell">
                <div class="avh-ps-cell-editor-wrap">
                  <select data-edit-idx="${editEntry.idx}" class="avh-ps-cell-select">
                    ${optsHtml}
                  </select>
                </div>
              </td>
            `;
          } else if (f.type === 'date') {
            html += `
              <td${spanAttrs} class="avh-ps-editable-cell">
                <div class="avh-ps-cell-editor-wrap">
                  <input
                    data-edit-idx="${editEntry.idx}"
                    type="date"
                    class="avh-ps-cell-input"
                    value="${String(f.value || '').replace(/"/g, '&quot;')}"
                  />
                </div>
              </td>
            `;
          } else {
            const displayVal =
              f.type === 'currency' && Number(f.value)
                ? Number(f.value).toLocaleString('vi-VN')
                : f.type === 'area' && Number(f.value)
                ? Number(f.value).toLocaleString('vi-VN', {
                    minimumFractionDigits: 2,
                    maximumFractionDigits: 2
                  })
                : f.value ?? '';
            const inputType = f.type === 'percent' || f.type === 'area' ? 'number' : 'text';
            const isNumCls = f.type !== 'text' ? 'is-num' : '';

            html += `
              <td${spanAttrs} class="avh-ps-editable-cell">
                <div class="avh-ps-cell-editor-wrap">
                  <input
                    data-edit-idx="${editEntry.idx}"
                    type="${inputType}"
                    step="any"
                    placeholder="${f.type === 'currency' ? '0' : ''}"
                    class="avh-ps-cell-input ${isNumCls}"
                    value="${String(displayVal).replace(/"/g, '&quot;')}"
                  />
                  ${f.type === 'percent' ? '<span class="avh-ps-cell-pct">%</span>' : ''}
                </div>
              </td>
            `;
          }
        } else {
          const clsList = [];
          if (cell.isNum) clsList.push('is-num-cell');
          else if (rIdx <= 1 || rowObj.rowClass === 'ptg-row-tablehead') clsList.push('align-center');
          else clsList.push('align-left');
          if (cell.bold) clsList.push('is-bold');

          html += `<td${spanAttrs} class="${clsList.join(' ')}">${cell.val}</td>`;
        }
      }
      html += `</tr>`;
    });
    html += `</tbody></table>`;

    preview.innerHTML = html;

    // Lắng nghe thay đổi dropdown (<select>) và ngày tháng (<input type="date">)
    preview.querySelectorAll('select[data-edit-idx], input[type="date"][data-edit-idx]').forEach((el) => {
      el.addEventListener('change', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = activeInputs[idx];
        if (!field) return;

        field.value = e.target.value;
        applyInputsToHyperFormula(null, field);
        renderActiveSheet();
      });
    });

    // Lắng nghe thay đổi ô nhập chữ / số / tiền tệ / %
    preview.querySelectorAll('input[data-edit-idx]:not([type="date"])').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = activeInputs[idx];
        if (!field) return;

        if (field.type === 'currency') {
          const num = parseCurrencyString(e.target.value);
          field.value = num;
          e.target.value = num ? num.toLocaleString('vi-VN') : '';
        } else if (field.type === 'area') {
          field.value = parseFloat(e.target.value) || 0;
        } else if (field.type === 'percent') {
          field.value = parseFloat(e.target.value) || 0;
        } else {
          field.value = e.target.value;
        }

        applyInputsToHyperFormula(null, field);
        renderActiveSheet();

        const nextInp = preview.querySelector(`input[data-edit-idx="${idx}"]`);
        if (nextInp) {
          nextInp.focus();
          try {
            nextInp.setSelectionRange(nextInp.value.length, nextInp.value.length);
          } catch (_) {}
        }
      });
    });
  }

  // ========================================================================
  // 9. XUẤT ẢNH PNG 3X RETINA ĐỒNG NHẤT 100% VỚI GIAO DIỆN WEB (KHÔNG KHOẢNG THỪA)
  // ========================================================================
  function wrapCanvasText(ctx, text, maxWidth) {
    const words = String(text || '').split(/\s+/);
    const lines = [];
    let current = '';
    for (const w of words) {
      const test = current ? current + ' ' + w : w;
      if (ctx.measureText(test).width <= maxWidth) {
        current = test;
      } else {
        if (current) lines.push(current);
        current = w;
      }
    }
    if (current) lines.push(current);
    return lines.length ? lines : [''];
  }

  function getRowPalette(rowClass, isNum) {
    switch (rowClass) {
      case 'ptg-row-banner':
        return { bg: '#e6f4f1', fg: '#064e3b', border: '#99f6e4', fontSize: 13.5, bold: true };
      case 'ptg-row-subtitle':
        return { bg: '#f0fdf4', fg: '#047857', border: '#cbd5e1', fontSize: 12, bold: true };
      case 'ptg-row-section':
        return { bg: '#f1f5f9', fg: '#0f172a', border: '#cbd5e1', fontSize: 11.5, bold: true };
      case 'ptg-row-tablehead':
        return { bg: '#e2e8f0', fg: '#0f172a', border: '#cbd5e1', fontSize: 11.5, bold: true };
      case 'ptg-row-discount':
        return {
          bg: '#fffbeb',
          fg: isNum ? '#b45309' : '#334155',
          border: '#cbd5e1',
          fontSize: 12,
          bold: isNum
        };
      case 'ptg-row-subtotal':
        return { bg: '#f8fafc', fg: '#0f172a', border: '#cbd5e1', fontSize: 12, bold: true };
      case 'ptg-row-total':
        return {
          bg: '#ecfdf5',
          fg: isNum ? '#047857' : '#064e3b',
          border: '#10b981',
          fontSize: 12.5,
          bold: true
        };
      default:
        return {
          bg: '#ffffff',
          fg: isNum ? '#0f172a' : '#334155',
          border: '#cbd5e1',
          fontSize: 12,
          bold: isNum
        };
    }
  }

  function downloadSheetAsHighResImage() {
    const activeName = currentState.visibleSheets[currentState.activeTabIdx];
    if (!activeName) return;
    const vm = buildSheetViewModel(activeName);

    const mergeMasterMap = new Map();
    const skipCells = new Set();
    const rowsInVerticalMerge = new Set();

    vm.merges.forEach((m) => {
      mergeMasterMap.set(`${m.r1}_${m.c1}`, m);
      for (let rr = m.r1; rr <= m.r2; rr++) {
        if (m.rowSpan > 1) rowsInVerticalMerge.add(rr);
        for (let cc = m.c1; cc <= m.c2; cc++) {
          if (rr !== m.r1 || cc !== m.c1) skipCells.add(`${rr}_${cc}`);
        }
      }
    });

    const keptRowIndices = [];
    vm.rows.forEach((rowObj, rIdx) => {
      const hasContent =
        rowsInVerticalMerge.has(rIdx) ||
        rowObj.cells.some(
          (cell, cIdx) =>
            !skipCells.has(`${rIdx}_${cIdx}`) && String(cell.val || '').trim() !== ''
        );
      if (hasContent) keptRowIndices.push(rIdx);
    });
    if (!keptRowIndices.length) return;

    const colCount = vm.colCount;
    const colWidths = vm.colWidths;

    const measureCanvas = document.createElement('canvas');
    const mCtx = measureCanvas.getContext('2d');
    const rowHeights = new Map();

    keptRowIndices.forEach((rIdx) => {
      const rowObj = vm.rows[rIdx];
      let maxH = rIdx === 0 ? 34 : 27;
      for (let cIdx = 0; cIdx < colCount; cIdx++) {
        if (skipCells.has(`${rIdx}_${cIdx}`)) continue;
        const m = mergeMasterMap.get(`${rIdx}_${cIdx}`);
        if (m && m.rowSpan > 1) continue;

        const spanW = colWidths
          .slice(cIdx, cIdx + (m ? m.colSpan : 1))
          .reduce((a, b) => a + b, 0);
        const cell = rowObj.cells[cIdx];
        if (cell.isNum) continue;

        mCtx.font = `${cell.bold ? '700' : '400'} 12px Manrope, Arial, sans-serif`;
        const lines = wrapCanvasText(mCtx, cell.val, Math.max(36, spanW - 14));
        const neededH = Math.max(27, lines.length * 16 + 10);
        if (neededH > maxH) maxH = neededH;
      }
      rowHeights.set(rIdx, maxH);
    });

    const pad = 12;
    const rowY = new Map();
    let curY = pad;
    keptRowIndices.forEach((rIdx) => {
      rowY.set(rIdx, curY);
      curY += rowHeights.get(rIdx);
    });

    const totalW = colWidths.reduce((a, b) => a + b, 0) + pad * 2;
    const totalH = curY + pad;
    const dpr = 3;

    const canvas = document.createElement('canvas');
    canvas.width = totalW * dpr;
    canvas.height = totalH * dpr;
    const ctx = canvas.getContext('2d');
    ctx.scale(dpr, dpr);

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, totalW, totalH);

    const colX = [pad];
    for (let c = 1; c < colCount; c++) colX[c] = colX[c - 1] + colWidths[c - 1];

    keptRowIndices.forEach((rIdx) => {
      const rowObj = vm.rows[rIdx];
      for (let cIdx = 0; cIdx < colCount; cIdx++) {
        if (skipCells.has(`${rIdx}_${cIdx}`)) continue;
        const m = mergeMasterMap.get(`${rIdx}_${cIdx}`);
        const cSpan = m ? m.colSpan : 1;
        const rSpan = m ? m.rowSpan : 1;

        const x = colX[cIdx];
        const y = rowY.get(rIdx);
        const w = colWidths.slice(cIdx, cIdx + cSpan).reduce((a, b) => a + b, 0);

        let h = 0;
        for (let rr = rIdx; rr < rIdx + rSpan; rr++) {
          if (rowHeights.has(rr)) h += rowHeights.get(rr);
        }
        if (!h) h = rowHeights.get(rIdx);

        const cell = rowObj.cells[cIdx];
        const pal = getRowPalette(rowObj.rowClass, cell.isNum);
        const isBold = cell.bold || pal.bold;

        ctx.fillStyle = pal.bg;
        ctx.fillRect(x, y, w, h);

        ctx.strokeStyle = pal.border;
        ctx.lineWidth = 1;
        ctx.strokeRect(x, y, w, h);

        ctx.fillStyle = pal.fg;
        ctx.font = `${isBold ? '700' : '400'} ${pal.fontSize}px Manrope, Arial, sans-serif`;
        ctx.textBaseline = 'middle';

        const txt = String(cell.val || '');
        if (cell.isNum) {
          ctx.textAlign = 'right';
          ctx.fillText(txt, x + w - 8, y + h / 2);
        } else {
          const lines = wrapCanvasText(ctx, txt, Math.max(36, w - 14));
          const startTextY = y + h / 2 - ((lines.length - 1) * 16) / 2;
          lines.forEach((ln, li) => {
            if (rIdx <= 1 || rowObj.rowClass === 'ptg-row-tablehead') {
              ctx.textAlign = 'center';
              ctx.fillText(ln, x + w / 2, startTextY + li * 16);
            } else {
              ctx.textAlign = 'left';
              ctx.fillText(ln, x + 8, startTextY + li * 16);
            }
          });
        }
      }
    });

    const link = document.createElement('a');
    link.download = `PTG_${currentState.slug}_${activeName}.png`.replace(/\s+/g, '_');
    link.href = canvas.toDataURL('image/png');
    link.click();
  }

  // ========================================================================
  // 10. MỞ PTG & GẮN NÚT VÀO BẢNG HÀNG
  // ========================================================================
  window.openProjectPricingSheet = async (prefill = null) => {
    ensureModal();
    const slug = getCurrentSlug();
    const projName = getProjectDisplayName();
    const titleEl = document.getElementById('avhPtgTitle');
    const previewEl = document.getElementById('avhPtgSheetPreview');

    titleEl.textContent = projName;
    document.getElementById('avhPtgOverlay').classList.add('open');
    document.body.style.overflow = 'hidden';

    try {
      const pack = await loadProjectWorkbook(slug);
      const inputsBySheet = {};
      const axisCellsBySheet = {};

      pack.visibleSheets.forEach((sName) => {
        const meta = detectEditableInputs(pack.wb, pack.hf, sName);
        inputsBySheet[sName] = meta.inputs;
        axisCellsBySheet[sName] = {
          labelCell: meta.axisLabelCell,
          amountCell: meta.axisAmountCell
        };
        patchDiscountFormulasIfNeeded(pack.wb, pack.hf, sName, meta.inputs);
      });

      currentState = {
        slug,
        projectName: projName,
        wb: pack.wb,
        hf: pack.hf,
        sheetNames: pack.wb.SheetNames,
        visibleSheets: pack.visibleSheets,
        activeTabIdx: 0,
        inputsBySheet,
        axisRules: pack.axisRules,
        axisCellsBySheet
      };

      applyInputsToHyperFormula(prefill, null);
      renderActiveSheet();
      if (window.lucide) window.lucide.createIcons();
    } catch (err) {
      previewEl.innerHTML = `<div style="padding:36px;text-align:center;color:#ef4444;font-weight:700;font-size:14px;">${err.message}</div>`;
    }
  };

  function closeModal() {
    document.getElementById('avhPtgOverlay')?.classList.remove('open');
    document.body.style.overflow = '';
  }

  let injectScheduled = false;

  function injectUI() {
    injectScheduled = false;
    cleanDuplicateSubzones();

    let hasNewElements = false;
    const topbar = document.querySelector('.detail-topbar');
    if (topbar && !topbar.dataset.avhPtgReady) {
      topbar.dataset.avhPtgReady = '1';
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn-glass avh-ps-trigger-btn';
      btn.innerHTML = `<i data-lucide="calculator" style="width:14px;height:14px;"></i><span>Phiếu tính giá</span>`;
      btn.addEventListener('click', () => window.openProjectPricingSheet(null));
      topbar.appendChild(btn);
      hasNewElements = true;

      const slug = getCurrentSlug();
      if (slug) loadProjectWorkbook(slug).catch(() => {});
    }

    document.querySelectorAll('#inventoryPanelInner .inv-table tbody tr').forEach((tr) => {
      if (tr.dataset.avhPtgRowReady) return;
      const cells = tr.querySelectorAll('td');
      if (cells.length < 9) return;
      tr.dataset.avhPtgRowReady = '1';

      const actionCell = cells[8];
      const copyBtn = actionCell.querySelector('.unit-copy-btn');
      const wrap = document.createElement('div');
      wrap.className = 'avh-ps-row-actions';

      const calcBtn = document.createElement('button');
      calcBtn.type = 'button';
      calcBtn.className = 'unit-calc-btn';
      calcBtn.innerHTML = `<i data-lucide="calculator" style="width:11px;height:11px;"></i><span>Tính giá</span>`;
      calcBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        window.openProjectPricingSheet({
          unitCode: cells[0]?.textContent.trim() || '',
          zone: cells[1]?.textContent.trim() || '',
          floor: cells[2]?.textContent.trim() || '',
          unitType: cells[3]?.textContent.trim() || '',
          area: parseAreaString(cells[4]?.textContent || ''),
          direction: cells[5]?.textContent.trim() || '',
          price: parseCurrencyString(cells[6]?.textContent || '')
        });
      });

      wrap.appendChild(calcBtn);
      if (copyBtn) wrap.appendChild(copyBtn);
      actionCell.innerHTML = '';
      actionCell.appendChild(wrap);
      hasNewElements = true;
    });

    if (hasNewElements && window.lucide) {
      window.lucide.createIcons();
    }
  }

  function scheduleInject() {
    if (injectScheduled) return;
    injectScheduled = true;
    requestAnimationFrame(injectUI);
  }

  const obs = new MutationObserver(() => scheduleInject());
  const boot = () => {
    initSmoothGlassHeader();
    obs.observe(document.getElementById('app') || document.body, { childList: true, subtree: true });
    scheduleInject();
  };

  if (document.readyState === 'loading') {
    window.addEventListener('DOMContentLoaded', boot);
  } else {
    boot();
  }
})();
