/* ==========================================================================
   AN VIỆT HOMES - SMOOTH HEADER, COMPACT HIERARCHICAL PTG & 3X PNG EXPORT
   ========================================================================== */
(() => {
  'use strict';

  const XLSX_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js';
  const HF_CDN = 'https://cdn.jsdelivr.net/npm/hyperformula@2.7.1/dist/hyperformula.full.min.js';

  const workbookCache = new Map();
  let libsPromise = null;
  let cachedAvhLogoPromise = null;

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

  function normalizeDisplayText(raw) {
    return String(raw ?? '')
      .replace(/\u00A0/g, ' ')
      .replace(/\r\n/g, '\n')
      .replace(/[ \t]+/g, ' ')
      .replace(/ *\n */g, '\n')
      .trim();
  }

  function escapeHtmlText(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function escapeHtmlAttr(str) {
    return escapeHtmlText(str).replace(/"/g, '&quot;');
  }

  // ========================================================================
  // 1. NẠP THƯ VIỆN EXCEL + HYPERFORMULA
  // ========================================================================
  function loadScriptOnce(src) {
    return new Promise((resolve, reject) => {
      const existing = document.querySelector(`script[src="${src}"]`);
      if (existing) {
        if (existing.dataset.loaded === '1') {
          resolve();
          return;
        }
        existing.addEventListener('load', resolve, { once: true });
        existing.addEventListener('error', () => reject(new Error('Không thể tải thư viện: ' + src)), {
          once: true
        });
        return;
      }
      const s = document.createElement('script');
      s.src = src;
      s.async = true;
      s.onload = () => {
        s.dataset.loaded = '1';
        resolve();
      };
      s.onerror = () => reject(new Error('Không thể tải thư viện: ' + src));
      document.head.appendChild(s);
    });
  }

  function ensureExcelEngines() {
    if (window.XLSX && window.HyperFormula) return Promise.resolve();
    if (!libsPromise) {
      libsPromise = Promise.all([loadScriptOnce(XLSX_CDN), loadScriptOnce(HF_CDN)]).catch((err) => {
        libsPromise = null;
        throw err;
      });
    }
    return libsPromise;
  }

  // ========================================================================
  // 2. HEADER THU GỌN THÀNH HỘP LIQUID GLASS MƯỢT MÀ
  // ========================================================================
  function initSmoothGlassHeader() {
    let ticking = false;
    let isFloating = false;

    const getHeaderTarget = () =>
      document.querySelector('.topbar') ||
      document.querySelector('header') ||
      document.querySelector('.detail-topbar');

    const updateHeader = () => {
      ticking = false;
      const y = window.scrollY || window.pageYOffset || 0;
      const target = getHeaderTarget();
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

    window.addEventListener('resize', updateHeader, { passive: true });
    updateHeader();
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
    try {
      const params = new URLSearchParams(window.location.search || '');
      const paramSlug = params.get('slug') || params.get('project') || params.get('id');
      if (paramSlug) {
        return paramSlug.trim().replace(/\.html?$/i, '').toLowerCase();
      }
    } catch (_) {}

    const segments = window.location.pathname
      .replace(/^\/+|\/+$/g, '')
      .split('/')
      .map((s) => s.replace(/\.html?$/i, '').trim())
      .filter(Boolean);

    if (!segments.length) return '';
    const routePrefixes = new Set(['du-an', 'project', 'projects', 'p', 'chi-tiet', 'detail']);
    const picked =
      segments.length >= 2 && routePrefixes.has(segments[0].toLowerCase())
        ? segments[1]
        : segments[0];
    return picked.toLowerCase();
  }

  function getProjectDisplayName() {
    const h1 = document.querySelector('h1, .detail-title, .project-title');
    const txt = h1 ? String(h1.textContent || '').trim() : '';
    return txt || getCurrentSlug().toUpperCase();
  }

  function getTodayIsoDate() {
    const now = new Date();
    const yyyy = now.getFullYear();
    const mm = String(now.getMonth() + 1).padStart(2, '0');
    const dd = String(now.getDate()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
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
    if (!str || str === '—' || str === '-' || str.includes('liên hệ')) return 0;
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
    if (typeof raw === 'number') return isNaN(raw) ? 0 : raw;
    let s = String(raw || '').replace(/m2|m²/gi, '').trim();
    if (!s || s === '—' || s === '-') return 0;
    const m = s.match(/[\d.,]+/);
    if (!m) return 0;
    s = m[0];
    if (s.includes('.') && s.includes(',')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else if (s.includes(',')) {
      s = s.replace(',', '.');
    }
    const n = parseFloat(s);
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
    f = f.replace(/^[=+]+/, '').trim();
    f = f.replace(/_xl(?:fn|ws)\./gi, '');
    if (/^VLOOKUP\s*\(/i.test(f)) {
      f = `IFERROR(${f}, 0)`;
    }
    return '=' + f;
  }

  async function loadProjectWorkbook(slug) {
    if (!slug) {
      throw new Error('Không xác định được mã dự án trên đường dẫn trang');
    }
    if (workbookCache.has(slug)) return workbookCache.get(slug);

    await ensureExcelEngines();
    const candidates = [`/ptg/${slug}.xlsx`, `/ptg/${slug.toUpperCase()}.xlsx`];
    let arrayBuf = null;

    for (const url of candidates) {
      try {
        const res = await fetch(url, { cache: 'no-cache' });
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

    const hiddenSheets = new Set(
      (wb.Workbook && Array.isArray(wb.Workbook.Sheets) ? wb.Workbook.Sheets : [])
        .filter((s) => s && s.Hidden && Number(s.Hidden) !== 0)
        .map((s) => s.name)
    );

    const visibleSheets = wb.SheetNames.filter(
      (n) => !hiddenSheets.has(n) && !/giỏ|bảng hàng|data|config|tra cứu/i.test(n)
    );

    if (!visibleSheets.length && wb.SheetNames.length > 0) {
      visibleSheets.push(wb.SheetNames[0]);
    }

    const hfSheets = {};
    wb.SheetNames.forEach((sName) => {
      const ws = wb.Sheets[sName];
      if (!ws || !ws['!ref']) {
        hfSheets[sName] = [[]];
        return;
      }
      const range = window.XLSX.utils.decode_range(ws['!ref']);
      const maxR = Math.min(Math.max(range.e.r, 100), 2000);
      const maxC = Math.min(Math.max(range.e.c, 18), 60);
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
            rowArr.push(normalizeDisplayText(cell.v));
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
    if (!ws || !ws['!ref']) return { inputs: [], axisLabelCell: null, axisAmountCell: null };

    const sheetId = hf.getSheetId(sheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);
    const merges = ws['!merges'] || [];
    const maxR = Math.min(range.e.r, 65);
    const maxC = Math.min(range.e.c, 12);
    const todayIso = getTodayIsoDate();

    const findMergeMaster = (r, c) => {
      const m = merges.find((mg) => r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c);
      return m ? { r: m.s.r, c: m.s.c, colSpan: m.e.c - m.s.c + 1 } : { r, c, colSpan: 1 };
    };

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

    const inputs = [];
    const seen = new Set();
    let axisLabelCell = null;
    let axisAmountCell = null;

    const classifyBind = (lowTxt) => {
      if (/mã\s*căn/.test(lowTxt)) return 'macan';
      if (/phân\s*khu|tòa|block/.test(lowTxt) && !/tổng/.test(lowTxt)) return 'zone';
      if (/^tầng\b|số\s*tầng/.test(lowTxt)) return 'floor';
      if (/hướng|view/.test(lowTxt)) return 'direction';
      if (/diện\s*tích.*tim\s*tường|dt\s*tim\s*tường/.test(lowTxt)) return 'dientich_timtuong';
      if (/diện\s*tích|dt\s*thông\s*thủy/.test(lowTxt)) return 'dientich';
      if (/loại\s*căn/.test(lowTxt)) return 'loaican';
      if (
        !/đơn\s*giá/.test(lowTxt) &&
        /giá\s*(?:trị\s*)?(?:căn\s*hộ|bán|niêm\s*yết|gốc|hợp\s*đồng)/.test(lowTxt)
      ) {
        return 'giaban';
      }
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
          const nextCol = valMaster.c + valMaster.colSpan;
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

        for (let vc = startSearchCol; vc < refTableStartCol; vc++) {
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
            bind === 'dientich' ||
            bind === 'dientich_timtuong' ||
            (/diện\s*tích|\(m2\)|\(m²\)/.test(low) && !/đơn\s*giá/.test(low));
          const isTextBind =
            bind === 'macan' ||
            bind === 'loaican' ||
            bind === 'zone' ||
            bind === 'floor' ||
            bind === 'direction';
          const isNum =
            !isTextBind &&
            (typeof curVal === 'number' ||
              isArea ||
              /giá|chiết\s*khấu|quà\s*tặng|số\s*tiền|ưu\s*đãi/.test(low));

          let fieldType = 'text';
          let fieldVal = curVal !== null && curVal !== undefined ? String(curVal).trim() : '';

          if (dropdownOpts.length > 0) {
            fieldType = 'dropdown';
            if (!fieldVal) {
              fieldVal = '';
            }
          } else if (isDateCell) {
            fieldType = 'date';
            fieldVal =
              bind === 'ngaycoc'
                ? todayIso
                : typeof curVal === 'number'
                ? excelSerialToIsoDate(curVal)
                : String(curVal || '');
          } else if (isPercent) {
            fieldType = 'percent';
            fieldVal = typeof curVal === 'number' ? Number((curVal * 100).toFixed(4)) : 0;
          } else if (isArea) {
            fieldType = 'area';
            fieldVal = typeof curVal === 'number' ? curVal : 0;
          } else if (isNum) {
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
            value: fieldVal,
            isAutoToday: fieldType === 'date' && bind === 'ngaycoc'
          });
          break;
        }
        break;
      }
    }

    // Tự động nhận diện ô Ngày TT đầu tiên (Tiền thiện chí / tiền cọc / tiền đặt chỗ / ...)
    // để gán ngày hiện tại và cho phép điều chỉnh thủ công
    let paymentHeaderRow = -1;
    let paymentDateCol = -1;
    const scanMaxR = Math.min(range.e.r, 85);

    for (let r = 0; r <= scanMaxR && paymentHeaderRow === -1; r++) {
      for (let c = 0; c < refTableStartCol; c++) {
        const v = normalizeDisplayText(hf.getCellValue({ sheet: sheetId, row: r, col: c })).toLowerCase();
        if (v.includes('ngày tt') || v.includes('ngày thanh toán')) {
          const m = findMergeMaster(r, c);
          paymentHeaderRow = m.r;
          paymentDateCol = m.c;
          break;
        }
      }
    }

    if (paymentHeaderRow >= 0 && paymentDateCol >= 0) {
      for (let r = paymentHeaderRow + 1; r <= Math.min(scanMaxR, paymentHeaderRow + 25); r++) {
        let rowLabel = '';
        for (let lc = 0; lc < paymentDateCol; lc++) {
          const lv = normalizeDisplayText(hf.getCellValue({ sheet: sheetId, row: r, col: lc }));
          if (lv) rowLabel += ' ' + lv;
        }
        const lowRowLabel = rowLabel.trim().toLowerCase();
        if (/^tổng(\s+cộng)?(\b|$)/i.test(lowRowLabel)) break;

        const valMaster = findMergeMaster(r, paymentDateCol);
        const a1 = window.XLSX.utils.encode_cell({ r: valMaster.r, c: valMaster.c });
        const targetCell = ws[a1];
        const curVal = hf.getCellValue({ sheet: sheetId, row: valMaster.r, col: valMaster.c });
        const fmtLow = String((targetCell && targetCell.z) || '').toLowerCase();

        const isDepositOrFirstRow =
          /tiền\s*thiện\s*chí|tiền\s*cọc|tiền\s*đặt\s*chỗ|đặt\s*cọc|thiện\s*chí|giữ\s*chỗ|đợt\s*1/i.test(
            lowRowLabel
          );
        const hasDateLikeValue =
          (typeof curVal === 'number' && curVal >= 35000 && curVal <= 65000) ||
          (/[dmy]/.test(fmtLow) && !fmtLow.includes('0') && !fmtLow.includes('#'));

        if (!isDepositOrFirstRow && !hasDateLikeValue) continue;

        if (!targetCell || !targetCell.f) {
          if (!seen.has(a1)) {
            seen.add(a1);
            inputs.push({
              sheetId,
              r: valMaster.r,
              c: valMaster.c,
              a1,
              bind: 'ngaytt_first',
              label: rowLabel.trim() || 'Ngày TT đầu tiên',
              type: 'date',
              options: [],
              value: todayIso,
              isAutoToday: true
            });
          } else {
            const existing = inputs.find((it) => it.a1 === a1);
            if (existing) {
              existing.bind = 'ngaytt_first';
              existing.type = 'date';
              existing.value = todayIso;
              existing.isAutoToday = true;
            }
          }
        } else {
          // Trường hợp ô Ngày TT đầu tiên tham chiếu trực tiếp 1 ô gốc (vd: =C8)
          const refMatch = String(targetCell.f)
            .trim()
            .match(/^=?\s*\$?([A-Z]{1,3})\$?(\d+)\s*$/i);
          if (refMatch) {
            const refCoord = window.XLSX.utils.decode_cell(
              `${refMatch[1].toUpperCase()}${refMatch[2]}`
            );
            const refMaster = findMergeMaster(refCoord.r, refCoord.c);
            const refA1 = window.XLSX.utils.encode_cell({ r: refMaster.r, c: refMaster.c });
            const refRaw = ws[refA1];

            if (!refRaw || !refRaw.f) {
              let upstreamField = inputs.find((it) => it.a1 === refA1);
              if (!upstreamField) {
                seen.add(refA1);
                upstreamField = {
                  sheetId,
                  r: refMaster.r,
                  c: refMaster.c,
                  a1: refA1,
                  bind: 'ngaycoc',
                  label: 'Ngày đặt cọc',
                  type: 'date',
                  options: [],
                  value: todayIso,
                  isAutoToday: true
                };
                inputs.push(upstreamField);
              } else {
                upstreamField.type = 'date';
                upstreamField.value = todayIso;
                upstreamField.isAutoToday = true;
              }

              inputs.push({
                sheetId,
                r: refMaster.r,
                c: refMaster.c,
                a1,
                linkedA1: refA1,
                bind: 'ngaytt_first',
                label: rowLabel.trim() || 'Ngày TT đầu tiên',
                type: 'date',
                options: [],
                value: todayIso,
                isAutoToday: true
              });
            }
          }
        }
        break;
      }
    }

    return { inputs, axisLabelCell, axisAmountCell };
  }

  function writeSingleInputToHf(hf, inp) {
    let writeVal = 0;
    if (inp.type === 'percent') {
      writeVal = (Number(inp.value) || 0) / 100;
    } else if (inp.type === 'currency' || inp.type === 'area') {
      writeVal =
        inp.value === '' || inp.value === null || inp.value === undefined
          ? 0
          : Number(inp.value) || 0;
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

    if (prefill) {
      const netArea = Number(prefill.areaNet || prefill.area || 0);
      const grossArea = Number(prefill.areaGross || 0);
      visibleSheets.forEach((sName) => {
        const list = inputsBySheet[sName] || [];
        list.forEach((inp) => {
          if (inp.bind === 'macan' && prefill.unitCode) inp.value = prefill.unitCode;
          if (inp.bind === 'zone' && prefill.zone) inp.value = prefill.zone;
          if (inp.bind === 'floor' && prefill.floor) inp.value = prefill.floor;
          if (inp.bind === 'direction' && prefill.direction) inp.value = prefill.direction;
          if (inp.bind === 'loaican' && prefill.unitType) inp.value = prefill.unitType;
          if (inp.bind === 'dientich' && netArea > 0) inp.value = netArea;
          if (inp.bind === 'dientich_timtuong' && grossArea > 0) inp.value = grossArea;
          if (inp.bind === 'giaban' && prefill.price > 0) inp.value = prefill.price;
        });
      });
    }

    if (editedField) {
      const normLabel = editedField.label.toLowerCase().replace(/\s+/g, ' ').trim();
      const isDateChainField =
        editedField.bind === 'ngaytt_first' || editedField.bind === 'ngaycoc';

      visibleSheets.forEach((sName) => {
        const list = inputsBySheet[sName] || [];
        list.forEach((inp) => {
          if (inp === editedField) return;
          const sameDateChain =
            isDateChainField && (inp.bind === 'ngaytt_first' || inp.bind === 'ngaycoc');
          const sameBind = editedField.bind && inp.bind === editedField.bind;
          const sameLabel =
            normLabel &&
            inp.label.toLowerCase().replace(/\s+/g, ' ').trim() === normLabel &&
            inp.type === editedField.type;
          if (sameDateChain || sameBind || sameLabel) {
            inp.value = editedField.value;
            if (isDateChainField && typeof editedField.isAutoToday === 'boolean') {
              inp.isAutoToday = editedField.isAutoToday;
            }
          }
        });
      });
    }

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
  // 7. ĐỊNH DẠNG SỐ / NGÀY THÁNG, NHẬN DIỆN MÀU EXCEL & ĐỒNG BỘ CỘT CÁC TAB
  // ========================================================================
  function formatCellDisplay(val, numFmt, isDateCol = false, isAreaRow = false) {
    if (val === null || val === undefined || val === '') return '';
    if (typeof val !== 'number' || isNaN(val)) {
      const s = normalizeDisplayText(val);
      return s.startsWith('#') ? '—' : s;
    }

    const fmt = String(numFmt || '').toLowerCase();

    if (isAreaRow) {
      return val.toLocaleString('vi-VN', {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
      });
    }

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

  function extractCellFillHex(rawCell) {
    if (!rawCell || !rawCell.s) return '';
    const st = rawCell.s;
    const pat = String(st.patternType || '').toLowerCase();
    if (pat === 'none' || pat === 'gray125') return '';

    const fg = st.fgColor;
    if (!fg) return '';

    if (fg.theme !== undefined && Number(fg.theme) === 0 && !fg.rgb) return '';
    if (fg.indexed !== undefined && Number(fg.indexed) === 64 && !fg.rgb) return '';

    if (fg.rgb) {
      const hex = String(fg.rgb).replace(/^#/, '').slice(-6).toUpperCase();
      if (/^[0-9A-F]{6}$/.test(hex)) {
        const r = parseInt(hex.slice(0, 2), 16);
        const g = parseInt(hex.slice(2, 4), 16);
        const b = parseInt(hex.slice(4, 6), 16);
        if (r >= 248 && g >= 248 && b >= 248) return '';
        return hex;
      }
    }
    return '';
  }

  function isSingleCellHighlightOnly(hex) {
    if (!hex) return false;
    return hex === 'FFFF00' || hex === 'D8D8D8' || hex === 'D9D9D9' || hex === 'BFBFBF';
  }

  function isGrayMutedCellFill(hex) {
    return hex === 'D8D8D8' || hex === 'D9D9D9' || hex === 'BFBFBF';
  }

  function detectRowExcelFill(ws, r, minCol, maxCol, merges) {
    const colorCounts = new Map();
    let labelColHex = '';

    for (let c = minCol; c <= maxCol; c++) {
      const mg = merges.find((m) => r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c);
      const srcR = mg ? mg.s.r : r;
      const srcC = mg ? mg.s.c : c;
      const a1 = window.XLSX.utils.encode_cell({ r: srcR, c: srcC });
      const hex = extractCellFillHex(ws[a1]);

      if (c === minCol) {
        labelColHex = hex;
      }
      if (hex) {
        colorCounts.set(hex, (colorCounts.get(hex) || 0) + 1);
      }
    }

    if (labelColHex && !isSingleCellHighlightOnly(labelColHex)) {
      return labelColHex;
    }

    let bestHex = '';
    let bestCount = 0;
    for (const [hex, cnt] of colorCounts.entries()) {
      if (isSingleCellHighlightOnly(hex)) continue;
      if (cnt >= 2 && cnt > bestCount) {
        bestHex = hex;
        bestCount = cnt;
      }
    }
    return bestHex;
  }

  function classifyRowByExcelStyle(texts, rIdx, rowFillHex) {
    const joined = texts.join(' ').trim().toLowerCase();

    if (rIdx === 0 || joined.includes('phiếu tính giá')) {
      return 'ptg-row-banner';
    }
    if (rIdx === 1 && !rowFillHex) {
      return 'ptg-row-subtitle';
    }

    if (!rowFillHex) {
      return '';
    }

    const r = parseInt(rowFillHex.slice(0, 2), 16);
    const g = parseInt(rowFillHex.slice(2, 4), 16);
    const b = parseInt(rowFillHex.slice(4, 6), 16);
    const luminance = 0.299 * r + 0.587 * g + 0.114 * b;

    if (luminance < 145) {
      return 'ptg-row-section';
    }

    const isPaymentTableHeader =
      (joined.includes('đợt') || joined.includes('các đợt thanh toán')) &&
      (joined.includes('tỷ lệ') || joined.includes('ngày tt') || joined.includes('ngày thanh toán'));
    if (luminance < 195 || isPaymentTableHeader) {
      return 'ptg-row-tablehead';
    }

    if (rIdx >= 20 && /^tổng(\s+cộng)?(\b|$)/i.test(joined)) {
      return 'ptg-row-total';
    }

    return 'ptg-row-highlight';
  }

  function computeSmartColumnPercentages(rows, merges, colCount) {
    if (colCount <= 1) return [100];
    if (colCount === 2) return [38, 62];
    if (colCount === 3) return [44, 24, 32];
    if (colCount === 4) return [34, 18, 22, 26];

    const coveredMap = new Set();
    merges.forEach((m) => {
      if (m.colSpan > 1) {
        for (let rr = m.r1; rr <= m.r2; rr++) {
          for (let cc = m.c1; cc <= m.c2; cc++) {
            coveredMap.add(`${rr}_${cc}`);
          }
        }
      }
    });

    const colStats = Array.from({ length: colCount }, () => ({
      maxNumChars: 0,
      hasCurrencyNum: false,
      hasDateNum: false,
      maxTextLen: 0,
      maxHeaderWord: 0
    }));

    rows.forEach((rowObj, rIdx) => {
      const isHeader = rIdx <= 1 || rowObj.rowClass === 'ptg-row-tablehead';
      rowObj.cells.forEach((cell, cIdx) => {
        if (coveredMap.has(`${rIdx}_${cIdx}`)) return;
        const txt = String(cell.val || '').trim();
        if (!txt) return;

        const st = colStats[cIdx];
        if (cell.isNum) {
          if (txt.length > st.maxNumChars) st.maxNumChars = txt.length;
          if (/^\d{2}\/\d{2}\/\d{4}$/.test(txt)) {
            st.hasDateNum = true;
          } else if (txt.length >= 7 && !txt.includes('%')) {
            st.hasCurrencyNum = true;
          }
        } else {
          if (!isHeader && txt.length > st.maxTextLen) {
            st.maxTextLen = txt.length;
          }
          if (isHeader) {
            txt.split(/\s+/).forEach((w) => {
              if (w.length > st.maxHeaderWord) st.maxHeaderWord = w.length;
            });
          }
        }
      });
    });

    const baseWidth = colCount >= 8 ? 1060 : 980;
    const minPx = colStats.map((st, cIdx) => {
      if (st.hasCurrencyNum) {
        // Đảm bảo đủ chỗ cho cả số 13–15 ký tự (tới hàng trăm tỷ) + padding
        return Math.max(114, Math.ceil(st.maxNumChars * 8.1 + 20));
      }
      if (st.hasDateNum) {
        return 92;
      }
      if (cIdx === 0) {
        return Math.min(165, Math.max(106, Math.ceil(st.maxTextLen * 7.2 + 20)));
      }
      if (cIdx === colCount - 1 && st.maxTextLen > 24) {
        return 210;
      }
      return Math.max(74, Math.ceil(st.maxHeaderWord * 7.4 + 18));
    });

    const totalMinPx = minPx.reduce((a, b) => a + b, 0);
    let finalPx;

    if (totalMinPx >= baseWidth) {
      finalPx = minPx.map((w) => (w / totalMinPx) * baseWidth);
    } else {
      const extra = baseWidth - totalMinPx;
      const weights = colStats.map((st, cIdx) => {
        if (st.hasCurrencyNum) return 0.35;
        if (st.hasDateNum) return 0.1;
        if (cIdx === colCount - 1 && st.maxTextLen > 24) return 2.4;
        if (cIdx === 0) return 1.1;
        return 0.25;
      });
      const totalWeight = weights.reduce((a, b) => a + b, 0) || 1;
      finalPx = minPx.map((w, idx) => w + (extra * weights[idx]) / totalWeight);
    }

    const sumFinal = finalPx.reduce((a, b) => a + b, 0);
    const colPcts = finalPx.map((w) => Number(((w / sumFinal) * 100).toFixed(2)));
    const pctDiff = Number((100 - colPcts.reduce((a, b) => a + b, 0)).toFixed(2));
    colPcts[colCount - 1] = Number((colPcts[colCount - 1] + pctDiff).toFixed(2));
    return colPcts;
  }

  function buildSheetViewModel(sheetName) {
    const { wb, hf } = currentState;
    const ws = wb.Sheets[sheetName];
    const sheetId = hf.getSheetId(sheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);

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

    for (let r = 0; r <= Math.min(rawMaxR, 45); r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const v = normalizeDisplayText(hf.getCellValue({ sheet: sheetId, row: r, col: c })).toLowerCase();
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

    const dateCols = new Set();
    for (let r = 0; r <= Math.min(maxRow, 45); r++) {
      for (let c = minCol; c <= maxCol; c++) {
        const v = normalizeDisplayText(hf.getCellValue({ sheet: sheetId, row: r, col: c })).toLowerCase();
        if (v.includes('ngày tt') || v.includes('ngày thanh toán')) {
          dateCols.add(c);
        }
      }
    }

    const rawMerges = ws['!merges'] || [];
    const merges = rawMerges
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
      let rowLabelJoined = '';
      for (let c = minCol; c <= maxCol; c++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        if (typeof v === 'string') rowLabelJoined += ' ' + normalizeDisplayText(v);
      }
      const lowRowLabel = rowLabelJoined.toLowerCase();
      const isAreaRow =
        /diện\s*tích|\(m2\)|\(m²\)/.test(lowRowLabel) && !/đơn\s*giá/.test(lowRowLabel);

      const rowFillHex = detectRowExcelFill(ws, r, minCol, maxCol, rawMerges);
      const rowCells = [];
      const rowTexts = [];

      for (let c = minCol; c <= maxCol; c++) {
        const a1 = window.XLSX.utils.encode_cell({ r, c });
        const rawCell = ws[a1];
        const rawVal = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        const isNumericVal = typeof rawVal === 'number' && !isNaN(rawVal);
        const isDate = isNumericVal && dateCols.has(c);
        const formatted = formatCellDisplay(rawVal, rawCell && rawCell.z, isDate, isAreaRow);
        const cleanVal = formatted.trim().startsWith('*') ? '' : formatted;
        const isBold =
          Boolean(rawCell && rawCell.s && rawCell.s.font && rawCell.s.font.bold) || r <= 2;

        const mg = rawMerges.find((m) => r >= m.s.r && r <= m.e.r && c >= m.s.c && c <= m.e.c);
        const styleA1 = mg
          ? window.XLSX.utils.encode_cell({ r: mg.s.r, c: mg.s.c })
          : a1;
        const cellFillHex = extractCellFillHex(ws[styleA1]);
        const isMuted = isGrayMutedCellFill(cellFillHex);

        rowTexts.push(cleanVal);
        rowCells.push({
          a1,
          val: cleanVal,
          isNum: isNumericVal,
          bold: isBold,
          isMuted
        });
      }

      rows.push({
        cells: rowCells,
        rowClass: classifyRowByExcelStyle(rowTexts, r, rowFillHex)
      });
    }

    const colPcts = computeSmartColumnPercentages(rows, merges, colCount);
    const baseTableW = colCount >= 8 ? 1060 : 980;
    const colWidths = colPcts.map((pct) => Math.round((pct / 100) * baseTableW));
    const sumW = colWidths.reduce((a, b) => a + b, 0);
    if (colWidths.length > 0) {
      colWidths[colWidths.length - 1] += baseTableW - sumW;
    }

    return { name: sheetName, rows, merges, colCount, colWidths, colPcts };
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
      <div class="avh-ps-modal avh-ps-full-modal" role="dialog" aria-modal="true" aria-labelledby="avhPtgTitle">
        <div class="avh-ps-head">
          <div class="avh-ps-head-left">
            <span class="avh-ps-badge">PHIẾU TÍNH GIÁ</span>
            <h2 class="avh-ps-title" id="avhPtgTitle">Phiếu tính giá</h2>
            <span class="avh-ps-status-tag" id="avhPtgStatusTag">Tự động nhảy số realtime</span>
          </div>
          <div class="avh-ps-head-actions">
            <button type="button" class="btn-glass avh-ps-btn-primary" id="avhPtgDownloadImgBtn">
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

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && el.classList.contains('open')) {
        closeModal();
      }
    });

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
        <span>${escapeHtmlText(name)}</span>
      </button>
    `
      )
      .join('');

    bar.querySelectorAll('.avh-ps-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        currentState.activeTabIdx = parseInt(btn.dataset.tidx, 10);
        if (preview) preview.scrollLeft = 0;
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

    const colGroupHtml = `<colgroup>${vm.colPcts
      .map((pct) => `<col style="width:${pct}%;">`)
      .join('')}</colgroup>`;

    let html = `<table class="avh-ps-full-table">${colGroupHtml}<tbody>`;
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
            const cleanLbl = String(f.label || '').replace(/[:*]+$/g, '').trim().toLowerCase();
            const placeholderOpt = cleanLbl ? `— Chọn ${cleanLbl} —` : '— Chọn phương án —';
            const allOpts =
              curStr && !f.options.includes(curStr) ? [curStr, ...f.options] : f.options;

            const optsHtml = [
              `<option value="">${escapeHtmlText(placeholderOpt)}</option>`,
              ...allOpts.map((opt) => {
                const escaped = escapeHtmlAttr(opt);
                const selected = opt === curStr ? ' selected' : '';
                return `<option value="${escaped}"${selected}>${escapeHtmlText(opt)}</option>`;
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
            const isAutoToday = Boolean(f.isAutoToday);
            const isFirstPaymentDate = f.bind === 'ngaytt_first' || f.bind === 'ngaycoc';
            const modeBtnHtml = isFirstPaymentDate
              ? `<button
                  type="button"
                  data-date-auto-idx="${editEntry.idx}"
                  class="avh-ps-date-mode-btn ${isAutoToday ? 'is-auto' : ''}"
                  title="${
                    isAutoToday
                      ? 'Đang tự động lấy ngày hiện tại (chọn lịch để chỉnh thủ công)'
                      : 'Bấm để tự động lấy lại ngày hiện tại'
                  }"
                >${isAutoToday ? 'Hôm nay' : '↺ Hôm nay'}</button>`
              : '';

            html += `
              <td${spanAttrs} class="avh-ps-editable-cell">
                <div class="avh-ps-cell-editor-wrap ${isFirstPaymentDate ? 'avh-ps-date-editor-wrap' : ''}">
                  <input
                    data-edit-idx="${editEntry.idx}"
                    type="date"
                    class="avh-ps-cell-input"
                    value="${escapeHtmlAttr(f.value || '')}"
                  />
                  ${modeBtnHtml}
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
                : f.type === 'percent' && Number(f.value)
                ? Number(f.value).toLocaleString('vi-VN', {
                    maximumFractionDigits: 4
                  })
                : f.value ?? '';
            const isDecimalField = f.type === 'percent' || f.type === 'area';
            const inputModeAttr =
              f.type === 'currency'
                ? ' inputmode="numeric"'
                : isDecimalField
                ? ' inputmode="decimal"'
                : '';
            const isNumCls = f.type !== 'text' ? 'is-num' : '';

            html += `
              <td${spanAttrs} class="avh-ps-editable-cell">
                <div class="avh-ps-cell-editor-wrap">
                  <input
                    data-edit-idx="${editEntry.idx}"
                    type="text"${inputModeAttr}
                    placeholder="${f.type === 'currency' ? '0' : f.type === 'area' ? '0,00' : ''}"
                    class="avh-ps-cell-input ${isNumCls}"
                    value="${escapeHtmlAttr(displayVal)}"
                  />
                  ${f.type === 'percent' ? '<span class="avh-ps-cell-pct">%</span>' : ''}
                </div>
              </td>
            `;
          }
        } else {
          const clsList = [];
          if (cell.isNum) {
            clsList.push('is-num-cell');
            const numLen = String(cell.val || '').trim().length;
            if (numLen >= 15) clsList.push('is-xlong-num');
            else if (numLen >= 13) clsList.push('is-long-num');
          } else if (rIdx <= 1 || rowObj.rowClass === 'ptg-row-tablehead') {
            clsList.push('align-center');
          } else {
            clsList.push('align-left');
          }
          if (cell.bold) clsList.push('is-bold');
          if (cell.isMuted) clsList.push('is-muted-cell');

          html += `<td${spanAttrs} class="${clsList.join(' ')}">${escapeHtmlText(cell.val)}</td>`;
        }
      }
      html += `</tr>`;
    });
    html += `</tbody></table>`;

    preview.innerHTML = html;

    preview.querySelectorAll('select[data-edit-idx], input[type="date"][data-edit-idx]').forEach((el) => {
      el.addEventListener('change', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = activeInputs[idx];
        if (!field) return;

        field.value = e.target.value;
        if (field.type === 'date') {
          field.isAutoToday = e.target.value === getTodayIsoDate();
        }
        applyInputsToHyperFormula(null, field);
        renderActiveSheet();
      });
    });

    preview.querySelectorAll('button[data-date-auto-idx]').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const idx = parseInt(btn.dataset.dateAutoIdx, 10);
        const field = activeInputs[idx];
        if (!field) return;

        if (!field.isAutoToday) {
          field.value = getTodayIsoDate();
          field.isAutoToday = true;
          applyInputsToHyperFormula(null, field);
          renderActiveSheet();
        } else {
          const dateInp = preview.querySelector(`input[type="date"][data-edit-idx="${idx}"]`);
          if (dateInp) {
            dateInp.focus();
            try {
              if (typeof dateInp.showPicker === 'function') dateInp.showPicker();
            } catch (_) {}
          }
        }
      });
    });

    preview.querySelectorAll('input[data-edit-idx]:not([type="date"])').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = activeInputs[idx];
        if (!field) return;

        const rawTyped = String(e.target.value || '');
        const prevSel = typeof e.target.selectionStart === 'number' ? e.target.selectionStart : rawTyped.length;
        const digitsBeforeCursor = rawTyped.slice(0, prevSel).replace(/[^\d]/g, '').length;

        if (field.type === 'currency') {
          const num = parseCurrencyString(rawTyped);
          field.value = num;
        } else if (field.type === 'area') {
          field.value = parseAreaString(rawTyped);
        } else if (field.type === 'percent') {
          field.value = parseAreaString(rawTyped);
        } else {
          field.value = rawTyped;
        }

        applyInputsToHyperFormula(null, field);
        renderActiveSheet();

        const nextInp = preview.querySelector(`input[data-edit-idx="${idx}"]`);
        if (nextInp) {
          if (field.type === 'area' || field.type === 'percent') {
            nextInp.value = rawTyped;
          }
          nextInp.focus();
          try {
            if (field.type === 'currency') {
              let pos = 0;
              let digitsSeen = 0;
              while (pos < nextInp.value.length && digitsSeen < digitsBeforeCursor) {
                if (/\d/.test(nextInp.value[pos])) digitsSeen++;
                pos++;
              }
              nextInp.setSelectionRange(pos, pos);
            } else {
              const targetPos = Math.min(prevSel, nextInp.value.length);
              nextInp.setSelectionRange(targetPos, targetPos);
            }
          } catch (_) {}
        }
      });
    });
  }

  // ========================================================================
  // 9. XUẤT ẢNH PNG 3X RETINA ĐỒNG NHẤT 100% VỚI GIAO DIỆN WEB + LOGO & WATERMARK
  // ========================================================================
  function loadAvhLogoForCanvas() {
    if (cachedAvhLogoPromise) return cachedAvhLogoPromise;

    cachedAvhLogoPromise = (async () => {
      const domLogo = document.querySelector('img[src*="logo.svg"], img[src*="logo"]');
      const candidates = [
        domLogo ? domLogo.currentSrc || domLogo.getAttribute('src') : '',
        '/logo.svg',
        'logo.svg',
        '../logo.svg',
        '/assets/logo.svg',
        '/images/logo.svg'
      ].filter(Boolean);

      let svgText = '';
      let matchedUrl = '';
      for (const url of candidates) {
        try {
          const res = await fetch(url);
          if (res.ok) {
            const txt = await res.text();
            if (txt && txt.includes('<svg')) {
              svgText = txt;
              matchedUrl = url;
              break;
            }
          }
        } catch (_) {}
      }

      if (svgText) {
        try {
          const doc = new DOMParser().parseFromString(svgText, 'image/svg+xml');
          const svgEl = doc.querySelector('svg');
          if (svgEl) {
            let vbW = 240;
            let vbH = 64;
            const vbAttr = svgEl.getAttribute('viewBox');
            if (vbAttr) {
              const parts = vbAttr
                .trim()
                .split(/[\s,]+/)
                .map(Number);
              if (parts.length === 4 && parts[2] > 0 && parts[3] > 0) {
                vbW = parts[2];
                vbH = parts[3];
              }
            } else {
              const rawW = parseFloat(svgEl.getAttribute('width') || '0');
              const rawH = parseFloat(svgEl.getAttribute('height') || '0');
              if (rawW > 0 && rawH > 0) {
                vbW = rawW;
                vbH = rawH;
              }
            }

            const aspectRatio = vbW / vbH;
            const renderW = 720;
            const renderH = Math.max(1, Math.round(renderW / aspectRatio));
            svgEl.setAttribute('width', String(renderW));
            svgEl.setAttribute('height', String(renderH));

            const serialized = new XMLSerializer().serializeToString(svgEl);
            const dataUrl = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(serialized);

            const img = await new Promise((resolve, reject) => {
              const image = new Image();
              image.onload = () => resolve(image);
              image.onerror = reject;
              image.src = dataUrl;
            });

            return { img, aspectRatio };
          }
        } catch (_) {}
      }

      for (const url of candidates) {
        if (url === matchedUrl) continue;
        try {
          const img = await new Promise((resolve, reject) => {
            const image = new Image();
            image.crossOrigin = 'anonymous';
            image.onload = () => {
              if ((image.naturalWidth || image.width) > 0) resolve(image);
              else reject(new Error('Invalid image dimensions'));
            };
            image.onerror = reject;
            image.src = url;
          });
          const w = img.naturalWidth || img.width || 240;
          const h = img.naturalHeight || img.height || 64;
          return { img, aspectRatio: w / h };
        } catch (_) {}
      }

      return null;
    })();

    return cachedAvhLogoPromise.then((res) => {
      if (!res) cachedAvhLogoPromise = null;
      return res;
    });
  }

  function wrapCanvasText(ctx, text, maxWidth) {
    const rawStr = normalizeDisplayText(text);
    if (!rawStr) return [''];

    const breakLongWord = (word) => {
      const parts = [];
      let buf = '';
      for (const ch of word) {
        const test = buf + ch;
        if (ctx.measureText(test).width <= maxWidth || !buf) {
          buf = test;
        } else {
          parts.push(buf);
          buf = ch;
        }
      }
      if (buf) parts.push(buf);
      return parts.length ? parts : [word];
    };

    const lines = [];
    const paragraphs = rawStr.split(/\r?\n/);

    for (const para of paragraphs) {
      const words = para.trim().split(/\s+/).filter(Boolean);
      if (!words.length) {
        lines.push('');
        continue;
      }
      let current = '';
      for (const w of words) {
        if (ctx.measureText(w).width > maxWidth) {
          if (current) {
            lines.push(current);
            current = '';
          }
          const subWords = breakLongWord(w);
          for (let i = 0; i < subWords.length - 1; i++) {
            lines.push(subWords[i]);
          }
          current = subWords[subWords.length - 1];
        } else {
          const test = current ? current + ' ' + w : w;
          if (ctx.measureText(test).width <= maxWidth) {
            current = test;
          } else {
            if (current) lines.push(current);
            current = w;
          }
        }
      }
      if (current) lines.push(current);
    }

    return lines.length ? lines : [''];
  }

  function getRowPalette(rowClass, isNum, isMuted = false) {
    let palette;
    switch (rowClass) {
      case 'ptg-row-banner':
        palette = { bg: '#e6f4f1', fg: '#064e3b', border: '#99f6e4', fontSize: 13.5, bold: true };
        break;
      case 'ptg-row-subtitle':
        palette = { bg: '#f4fbf9', fg: '#0f766e', border: '#cbd5e1', fontSize: 12, bold: true };
        break;
      case 'ptg-row-section':
        palette = { bg: '#0d746e', fg: '#ffffff', border: '#0b635e', fontSize: 12, bold: true };
        break;
      case 'ptg-row-tablehead':
        palette = { bg: '#dff2ef', fg: '#064e3b', border: '#b7e4dc', fontSize: 12, bold: true };
        break;
      case 'ptg-row-highlight':
        palette = {
          bg: '#ecf8f6',
          fg: isNum ? '#0f766e' : '#0f172a',
          border: '#cbd5e1',
          fontSize: 12,
          bold: true
        };
        break;
      case 'ptg-row-total':
        palette = {
          bg: '#d7f3ec',
          fg: isNum ? '#0f766e' : '#064e3b',
          border: '#0d9488',
          fontSize: isNum ? 13 : 12.5,
          bold: true
        };
        break;
      default:
        palette = {
          bg: '#ffffff',
          fg: isNum ? '#0f172a' : '#334155',
          border: '#cbd5e1',
          fontSize: 12,
          bold: isNum
        };
        break;
    }

    if (isMuted && rowClass !== 'ptg-row-section' && rowClass !== 'ptg-row-banner') {
      return { ...palette, bg: '#f1f5f9' };
    }
    return palette;
  }

  async function downloadSheetAsHighResImage() {
    const activeName = currentState.visibleSheets[currentState.activeTabIdx];
    if (!activeName) return;

    const dlBtn = document.getElementById('avhPtgDownloadImgBtn');
    const dlLabel = dlBtn ? dlBtn.querySelector('span') : null;
    if (dlBtn) dlBtn.disabled = true;
    if (dlLabel) dlLabel.textContent = 'Đang xuất...';

    try {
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

      const logoPack = await loadAvhLogoForCanvas();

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

          const pal = getRowPalette(rowObj.rowClass, false, cell.isMuted);
          const isBold = cell.bold || pal.bold;
          mCtx.font = `${isBold ? '700' : '400'} ${pal.fontSize}px Manrope, Arial, sans-serif`;
          const measureTxt =
            rowObj.rowClass === 'ptg-row-section' ? String(cell.val || '').toUpperCase() : cell.val;
          const lines = wrapCanvasText(mCtx, measureTxt, Math.max(36, spanW - 18));
          const neededH = Math.max(27, lines.length * 16.5 + 12);
          if (neededH > maxH) maxH = neededH;
        }
        rowHeights.set(rIdx, maxH);
      });

      const pad = 14;
      const tableW = colWidths.reduce((a, b) => a + b, 0);
      const totalW = tableW + pad * 2;

      let headerLogoW = 0;
      let headerLogoH = 0;
      let tableStartY = pad;

      if (logoPack) {
        headerLogoH = 42;
        headerLogoW = Math.min(headerLogoH * logoPack.aspectRatio, tableW * 0.44);
        headerLogoH = headerLogoW / logoPack.aspectRatio;
        tableStartY = pad + 2 + headerLogoH + 12;
      }

      const rowY = new Map();
      let curY = tableStartY;
      keptRowIndices.forEach((rIdx) => {
        rowY.set(rIdx, curY);
        curY += rowHeights.get(rIdx);
      });

      const tableEndY = curY;
      const totalH = tableEndY + pad;
      const dpr = 3;

      const canvas = document.createElement('canvas');
      canvas.width = totalW * dpr;
      canvas.height = totalH * dpr;
      const ctx = canvas.getContext('2d');
      ctx.scale(dpr, dpr);

      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, totalW, totalH);

      if (logoPack && headerLogoW > 0 && headerLogoH > 0) {
        const headerLogoX = (totalW - headerLogoW) / 2;
        const headerLogoY = pad + 2;
        ctx.drawImage(logoPack.img, headerLogoX, headerLogoY, headerLogoW, headerLogoH);
      }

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
          const pal = getRowPalette(rowObj.rowClass, cell.isNum, cell.isMuted);
          const isBold = cell.bold || pal.bold;

          ctx.fillStyle = pal.bg;
          ctx.fillRect(x, y, w, h);

          ctx.strokeStyle = pal.border;
          ctx.lineWidth = 1;
          ctx.strokeRect(x, y, w, h);

          ctx.save();
          ctx.beginPath();
          ctx.rect(x + 1, y + 1, Math.max(0, w - 2), Math.max(0, h - 2));
          ctx.clip();

          ctx.fillStyle = pal.fg;
          ctx.font = `${isBold ? '700' : '400'} ${pal.fontSize}px Manrope, Arial, sans-serif`;
          ctx.textBaseline = 'middle';

          const rawTxt = normalizeDisplayText(cell.val);
          const txt = rowObj.rowClass === 'ptg-row-section' ? rawTxt.toUpperCase() : rawTxt;
          if (cell.isNum) {
            ctx.textAlign = 'right';
            ctx.fillText(txt, x + w - 8, y + h / 2, Math.max(24, w - 14));
          } else {
            const lines = wrapCanvasText(ctx, txt, Math.max(36, w - 18));
            const lineStep = 16.5;
            const startTextY = y + h / 2 - ((lines.length - 1) * lineStep) / 2;
            lines.forEach((ln, li) => {
              if (rIdx <= 1 || rowObj.rowClass === 'ptg-row-tablehead') {
                ctx.textAlign = 'center';
                ctx.fillText(ln, x + w / 2, startTextY + li * lineStep);
              } else {
                ctx.textAlign = 'left';
                ctx.fillText(ln, x + 9, startTextY + li * lineStep);
              }
            });
          }

          ctx.restore();
        }
      });

      if (logoPack) {
        const wmCount = 3;
        const slotW = tableW / wmCount;
        let wmW = Math.min(slotW * 0.64, 175);
        let wmH = wmW / logoPack.aspectRatio;
        if (wmH > 54) {
          wmH = 54;
          wmW = wmH * logoPack.aspectRatio;
        }

        const tableSpanH = tableEndY - tableStartY;
        const wmRowsY =
          tableSpanH > 520
            ? [tableStartY + tableSpanH * 0.32 - wmH / 2, tableStartY + tableSpanH * 0.68 - wmH / 2]
            : [tableStartY + tableSpanH * 0.5 - wmH / 2];

        ctx.save();
        ctx.globalAlpha = 0.065;
        for (const wmY of wmRowsY) {
          for (let i = 0; i < wmCount; i++) {
            const wmX = pad + i * slotW + (slotW - wmW) / 2;
            ctx.drawImage(logoPack.img, wmX, wmY, wmW, wmH);
          }
        }
        ctx.restore();
      }

      const activeInputs = currentState.inputsBySheet[activeName] || [];
      const unitInput = activeInputs.find((inp) => inp.bind === 'macan');
      const unitPart = unitInput && String(unitInput.value || '').trim() ? `_${unitInput.value.trim()}` : '';
      const rawFileName = `PTG_${currentState.slug}${unitPart}_${activeName}.png`;
      const safeFileName = rawFileName
        .replace(/[\\/:*?"<>|]+/g, '-')
        .replace(/\s+/g, '_');

      const link = document.createElement('a');
      link.download = safeFileName;
      link.href = canvas.toDataURL('image/png');
      link.click();

      if (dlLabel) {
        dlLabel.textContent = 'Đã tải ảnh';
        setTimeout(() => {
          if (dlLabel) dlLabel.textContent = 'Tải ảnh';
        }, 1600);
      }
    } finally {
      if (dlBtn) dlBtn.disabled = false;
      if (dlLabel && dlLabel.textContent === 'Đang xuất...') {
        dlLabel.textContent = 'Tải ảnh';
      }
    }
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
    previewEl.innerHTML = `<div style="padding:40px;text-align:center;color:#0f766e;font-weight:700;font-size:13.5px;">Đang tải dữ liệu Phiếu tính giá...</div>`;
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
      previewEl.innerHTML = `<div style="padding:36px;text-align:center;color:#ef4444;font-weight:700;font-size:14px;">${escapeHtmlText(
        err.message
      )}</div>`;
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

    const invTable = document.querySelector('#inventoryPanelInner .inv-table');
    const thTexts = invTable
      ? Array.from(invTable.querySelectorAll('thead th')).map((th) =>
          String(th.textContent || '').trim().toLowerCase()
        )
      : [];

    const findColByHeader = (patterns, fallbackIdx) => {
      const idx = thTexts.findIndex((h) => patterns.some((p) => p.test(h)));
      return idx >= 0 ? idx : fallbackIdx;
    };

    document.querySelectorAll('#inventoryPanelInner .inv-table tbody tr').forEach((tr) => {
      if (tr.dataset.avhPtgRowReady) return;
      const cells = tr.querySelectorAll('td');
      if (cells.length < 9) return;
      tr.dataset.avhPtgRowReady = '1';

      const isTenCols = cells.length >= 10;
      const idxCode = findColByHeader([/mã\s*căn/], 0);
      const idxZone = findColByHeader([/phân\s*khu/, /tòa/], 1);
      const idxFloor = findColByHeader([/tầng/], 2);
      const idxType = findColByHeader([/loại\s*căn/], 3);
      const idxAreaNet = findColByHeader([/thông\s*thủy/, /diện\s*tích/], 4);
      const idxAreaGross = findColByHeader([/tim\s*tường/], isTenCols ? 5 : -1);
      const idxDir = findColByHeader([/hướng/, /view/], isTenCols ? 6 : 5);
      const idxPrice = findColByHeader([/giá/], isTenCols ? 7 : 6);
      const actionCell = cells[cells.length - 1];

      const copyBtn = actionCell.querySelector('.unit-copy-btn');
      const wrap = document.createElement('div');
      wrap.className = 'avh-ps-row-actions';

      const calcBtn = document.createElement('button');
      calcBtn.type = 'button';
      calcBtn.className = 'unit-calc-btn';
      calcBtn.innerHTML = `<i data-lucide="calculator" style="width:11px;height:11px;"></i><span>Tính giá</span>`;
      calcBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        const areaNetVal = parseAreaString(cells[idxAreaNet]?.textContent || '');
        const areaGrossVal = idxAreaGross >= 0 ? parseAreaString(cells[idxAreaGross]?.textContent || '') : 0;
        window.openProjectPricingSheet({
          unitCode: cells[idxCode]?.textContent.trim() || '',
          zone: cells[idxZone]?.textContent.trim() || '',
          floor: cells[idxFloor]?.textContent.trim() || '',
          unitType: cells[idxType]?.textContent.trim() || '',
          area: areaNetVal || areaGrossVal,
          areaNet: areaNetVal,
          areaGross: areaGrossVal,
          direction: cells[idxDir]?.textContent.trim() || '',
          price: parseCurrencyString(cells[idxPrice]?.textContent || '')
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