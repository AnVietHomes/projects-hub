/* ==========================================================================
   AN VIỆT HOMES - SMOOTH HEADER, SUBZONE DEDUPE & INSTANT EXCEL PTG ENGINE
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
    activeTabIdx: 0,
    inputs: [],
    axisTable: []
  };

  // ========================================================================
  // 1. NẠP THƯ VIỆN EXCEL + CÔNG THỨC REALTIME (PRELOAD NGẦM < 0.1S)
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
      libsPromise = Promise.all([
        loadScriptOnce(XLSX_CDN),
        loadScriptOnce(HF_CDN)
      ]);
    }
    return libsPromise;
  }

  // ========================================================================
  // 2. HIỆU ỨNG HEADER THU GỌN THÀNH HỘP LIQUID GLASS MƯỢT MÀ (KHÔNG GIẬT)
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

      // Dùng hysteresis (52px xuống / 20px lên) để triệt tiêu hoàn toàn hiện tượng giật
      if (!isFloating && y > 52) {
        isFloating = true;
        target.classList.add('avh-header-floating');
      } else if (isFloating && y < 20) {
        isFloating = false;
        target.classList.remove('avh-header-floating');
      }
    };

    window.addEventListener('scroll', () => {
      if (!ticking) {
        ticking = true;
        requestAnimationFrame(updateHeader);
      }
    }, { passive: true });
  }

  // ========================================================================
  // 3. LỌC TRÙNG NÚT PHÂN KHU (KHẮC PHỤC LỖI LẶP "[Valley Town]..." Ở TXV)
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

        // Loại bỏ các thẻ dạng "[Phân khu] Tên view 360" bị lẫn từ cột 360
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
  // 4. TIỆN ÍCH XỬ LÝ MÃ CĂN ARIA & BẢNG CHIẾT KHẤU TRỤC / TÒA / TẦNG
  // ========================================================================
  function getCurrentSlug() {
    return window.location.pathname.replace(/^\/+|\/+$/g, '').split('/')[0].toLowerCase();
  }

  function getProjectDisplayName() {
    const h1 = document.querySelector('h1, .detail-title, .project-title');
    const txt = h1 ? String(h1.textContent || '').trim() : '';
    return txt || getCurrentSlug().toUpperCase();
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

  // Bóc tách cấu trúc [Mã tòa-Tầng-Trục căn], vd: "M-11-42" -> { tower: 'M', floor: 11, axis: '42' }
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

          // Tìm ô giá trị chiết khấu ở cột kế tiếp bên phải (bỏ qua ô gộp trống)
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
  // 5. ĐỌC FILE .XLSX & XÂY ĐỒ THỊ CÔNG THỨC HYPERFORMULA
  // ========================================================================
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
      cellStyles: true
    });

    const visibleSheets = wb.SheetNames.filter(
      (n) => !/giỏ|bảng hàng|data|config|tra cứu/i.test(n)
    );

    const hfSheets = {};
    wb.SheetNames.forEach((sName) => {
      const ws = wb.Sheets[sName];
      if (!ws || !ws['!ref']) {
        hfSheets[sName] = [[]];
        return;
      }
      const range = window.XLSX.utils.decode_range(ws['!ref']);
      const maxR = Math.min(range.e.r, 85);
      const maxC = Math.min(range.e.c, 16);
      const grid = [];

      for (let r = 0; r <= maxR; r++) {
        const rowArr = [];
        for (let c = 0; c <= maxC; c++) {
          const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
          if (!cell) {
            rowArr.push(null);
          } else if (cell.f) {
            rowArr.push('=' + cell.f);
          } else {
            rowArr.push(cell.v !== undefined ? cell.v : null);
          }
        }
        grid.push(rowArr);
      }
      hfSheets[sName] = grid;
    });

    const hf = window.HyperFormula.buildFromSheets(hfSheets, {
      licenseKey: 'gpl-v3'
    });

    const axisRules = extractAxisDiscountRules(wb);
    const pack = { wb, hf, visibleSheets, axisRules };
    workbookCache.set(slug, pack);
    return pack;
  }

  function detectEditableInputs(wb, hf, firstSheetName) {
    const ws = wb.Sheets[firstSheetName];
    if (!ws || !ws['!ref']) return { inputs: [], axisLabelCell: null, axisAmountCell: null };

    const sheetId = hf.getSheetId(firstSheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);
    const merges = ws['!merges'] || [];
    const maxR = Math.min(range.e.r, 45);
    const maxC = Math.min(range.e.c, 8);

    const findMergeMaster = (r, c) => {
      const m = merges.find((mg) => r >= mg.s.r && r <= mg.e.r && c >= mg.s.c && c <= mg.e.c);
      return m ? { r: m.s.r, c: m.s.c, colSpan: m.e.c - m.s.c + 1 } : { r, c, colSpan: 1 };
    };

    const inputs = [];
    const seen = new Set();
    let axisLabelCell = null;
    let axisAmountCell = null;

    for (let r = 0; r <= maxR; r++) {
      for (let c = 0; c < maxC; c++) {
        const cell = ws[window.XLSX.utils.encode_cell({ r, c })];
        const rawTxt = cell ? String(cell.v || '').trim() : '';
        if (!rawTxt || rawTxt.startsWith('*')) continue;

        const low = rawTxt.toLowerCase();
        const isStarField = rawTxt.includes('*');
        let bind = '';
        if (/mã\s*căn/.test(low)) bind = 'macan';
        else if (/diện\s*tích/.test(low)) bind = 'dientich';
        else if (/loại\s*căn/.test(low)) bind = 'loaican';
        else if (/giá\s*trị\s*căn\s*hộ.*vat|giá\s*niêm\s*yết/.test(low)) bind = 'giaban';
        else if (/chiết\s*khấu\s*dành\s*cho\s*căn/.test(low)) bind = 'cktruc';

        if (!isStarField && !bind) continue;

        const m = findMergeMaster(r, c);
        const valCol = m.c + m.colSpan;
        if (valCol > maxC) continue;

        const valMaster = findMergeMaster(r, valCol);
        const a1 = window.XLSX.utils.encode_cell({ r: valMaster.r, c: valMaster.c });
        const targetCell = ws[a1];
        const hasFormula = Boolean(targetCell && targetCell.f);

        if (bind === 'cktruc') {
          // Dòng chiết khấu trục căn: tìm ô nhãn quy tắc & ô số tiền chiết khấu
          axisLabelCell = { sheetId, r: valMaster.r, c: valMaster.c, a1 };
          const nextCol = valMaster.c + valMaster.colSpan;
          const amtMaster = findMergeMaster(r, nextCol);
          const amtA1 = window.XLSX.utils.encode_cell({ r: amtMaster.r, c: amtMaster.c });
          axisAmountCell = {
            sheetId,
            r: amtMaster.r,
            c: amtMaster.c,
            a1: amtA1,
            hasFormula: Boolean(ws[amtA1] && ws[amtA1].f)
          };
          continue;
        }

        if (!hasFormula && !seen.has(a1)) {
          seen.add(a1);
          const curVal = hf.getCellValue({ sheet: sheetId, row: valMaster.r, col: valMaster.c });
          const numFmt = (targetCell && targetCell.z) || '';
          const isPercent = String(numFmt).includes('%');
          const isNum = typeof curVal === 'number';

          inputs.push({
            sheetId,
            r: valMaster.r,
            c: valMaster.c,
            a1,
            bind,
            label: rawTxt.replace(/\*+$/, '').trim(),
            type: isPercent ? 'percent' : isNum ? 'currency' : 'text',
            value: isPercent && isNum ? Number((curVal * 100).toFixed(4)) : curVal ?? ''
          });
        }
      }
    }

    return { inputs, axisLabelCell, axisAmountCell };
  }

  function applyInputsToHyperFormula(prefill = null) {
    const { wb, hf, visibleSheets, inputs, axisRules, axisLabelCell, axisAmountCell } = currentState;
    if (!wb || !hf) return;

    if (prefill) {
      inputs.forEach((inp) => {
        if (inp.bind === 'macan' && prefill.unitCode) inp.value = prefill.unitCode;
        if (inp.bind === 'loaican' && prefill.unitType) inp.value = prefill.unitType;
        if (inp.bind === 'dientich' && prefill.area > 0) inp.value = prefill.area;
        if (inp.bind === 'giaban' && prefill.price > 0) inp.value = prefill.price;
      });
    }

    let currentUnitCode = '';
    inputs.forEach((inp) => {
      if (inp.bind === 'macan') currentUnitCode = String(inp.value || '').trim();
      const writeVal =
        inp.type === 'percent'
          ? (Number(inp.value) || 0) / 100
          : inp.type === 'currency'
          ? Number(inp.value) || 0
          : String(inp.value || '');

      hf.setCellContents({ sheet: inp.sheetId, row: inp.r, col: inp.c }, [[writeVal]]);
    });

    // Tự động bóc tách [Mã tòa-Tầng-Trục] và đối chiếu bảng chiết khấu cho Aria
    if (axisRules && axisRules.length > 0 && (axisLabelCell || axisAmountCell)) {
      const matched = matchAxisRule(axisRules, currentUnitCode);
      if (matched) {
        if (axisLabelCell) {
          hf.setCellContents(
            { sheet: axisLabelCell.sheetId, row: axisLabelCell.r, col: axisLabelCell.c },
            [[matched.label]]
          );
        }
        if (axisAmountCell && !axisAmountCell.hasFormula) {
          hf.setCellContents(
            { sheet: axisAmountCell.sheetId, row: axisAmountCell.r, col: axisAmountCell.c },
            [[matched.amount]]
          );
        }
      } else {
        // Căn không thuộc trục ưu đãi -> đặt về 0 thay vì dính mức 150tr mặc định của template
        if (axisLabelCell) {
          hf.setCellContents(
            { sheet: axisLabelCell.sheetId, row: axisLabelCell.r, col: axisLabelCell.c },
            [['Không áp dụng']]
          );
        }
        if (axisAmountCell && !axisAmountCell.hasFormula) {
          hf.setCellContents(
            { sheet: axisAmountCell.sheetId, row: axisAmountCell.r, col: axisAmountCell.c },
            [[0]]
          );
        }
      }
    }

    // Đồng bộ các ô nhập chính sang các tab Phương án thanh toán khác nếu tab đó không dùng công thức liên kết
    visibleSheets.slice(1).forEach((sName) => {
      const subMeta = detectEditableInputs(wb, hf, sName);
      subMeta.inputs.forEach((subInp) => {
        const mainMatch = inputs.find((m) => m.bind && m.bind === subInp.bind);
        if (mainMatch) {
          const val =
            mainMatch.type === 'percent'
              ? (Number(mainMatch.value) || 0) / 100
              : mainMatch.type === 'currency'
              ? Number(mainMatch.value) || 0
              : String(mainMatch.value || '');
          hf.setCellContents({ sheet: subInp.sheetId, row: subInp.r, col: subInp.c }, [[val]]);
        }
      });
    });
  }

  function formatCellDisplay(val, numFmt) {
    if (val === null || val === undefined || val === '') return '';
    if (typeof val !== 'number' || isNaN(val)) {
      const s = String(val);
      return s.startsWith('#') ? '0' : s;
    }
    const fmt = String(numFmt || '');
    if (fmt.includes('%')) {
      return (val * 100).toLocaleString('vi-VN', { maximumFractionDigits: 2 }) + '%';
    }
    if (fmt.includes('0.00') || (Math.abs(val) < 1000 && val % 1 !== 0)) {
      return val.toLocaleString('vi-VN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    return Math.round(val).toLocaleString('vi-VN');
  }

  function buildSheetViewModel(sheetName) {
    const { wb, hf } = currentState;
    const ws = wb.Sheets[sheetName];
    const sheetId = hf.getSheetId(sheetName);
    const range = window.XLSX.utils.decode_range(ws['!ref']);

    // Cắt ranh giới khung PTG chính (loại bỏ bảng tham chiếu phụ "* Tự điền thông tin" bên phải)
    let maxCol = Math.min(range.e.c, 12);
    for (let r = 0; r <= Math.min(range.e.r, 25); r++) {
      for (let c = 2; c <= maxCol; c++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        const txt = String(v || '').trim().toLowerCase();
        if (txt.startsWith('*') || txt.includes('tự điền thông tin') || txt.includes('loại trục căn')) {
          if (c - 1 < maxCol) maxCol = c - 1;
        }
      }
    }
    while (maxCol > 1) {
      let hasAny = false;
      for (let r = 0; r <= Math.min(range.e.r, 70); r++) {
        const v = hf.getCellValue({ sheet: sheetId, row: r, col: maxCol });
        if (v !== null && v !== undefined && String(v).trim() !== '') {
          hasAny = true;
          break;
        }
      }
      if (hasAny) break;
      maxCol--;
    }

    let maxRow = Math.min(range.e.r, 75);
    while (maxRow > 1) {
      let hasAny = false;
      for (let c = 0; c <= maxCol; c++) {
        const v = hf.getCellValue({ sheet: sheetId, row: maxRow, col: c });
        if (v !== null && v !== undefined && String(v).trim() !== '') {
          hasAny = true;
          break;
        }
      }
      if (hasAny) break;
      maxRow--;
    }

    const merges = (ws['!merges'] || [])
      .filter((m) => m.s.r <= maxRow && m.s.c <= maxCol)
      .map((m) => ({
        r1: m.s.r,
        c1: m.s.c,
        r2: Math.min(m.e.r, maxRow),
        c2: Math.min(m.e.c, maxCol),
        rowSpan: Math.min(m.e.r, maxRow) - m.s.r + 1,
        colSpan: Math.min(m.e.c, maxCol) - m.s.c + 1
      }));

    const rows = [];
    for (let r = 0; r <= maxRow; r++) {
      const rowCells = [];
      for (let c = 0; c <= maxCol; c++) {
        const a1 = window.XLSX.utils.encode_cell({ r, c });
        const rawCell = ws[a1];
        const rawVal = hf.getCellValue({ sheet: sheetId, row: r, col: c });
        const formatted = formatCellDisplay(rawVal, rawCell && rawCell.z);
        const isBold = Boolean(rawCell && rawCell.s && rawCell.s.font && rawCell.s.font.bold) || r <= 2;

        rowCells.push({
          a1,
          val: formatted.trim().startsWith('*') ? '' : formatted,
          isNum: typeof rawVal === 'number',
          bold: isBold
        });
      }
      rows.push(rowCells);
    }

    return { name: sheetName, rows, merges, colCount: maxCol + 1 };
  }

  // ========================================================================
  // 6. GIAO DIỆN MODAL PTG & CẬP NHẬT REALTIME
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
    const { visibleSheets, activeTabIdx, inputs } = currentState;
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
    if (activeTabIdx === 0) {
      inputs.forEach((inp, idx) => editableMap.set(inp.a1, { field: inp, idx }));
    }

    let html = `<table class="avh-ps-full-table"><tbody>`;
    vm.rows.forEach((row, rIdx) => {
      const hasContent =
        rowsInVerticalMerge.has(rIdx) ||
        row.some(
          (cell, cIdx) =>
            !skipCells.has(`${rIdx}_${cIdx}`) &&
            (String(cell.val || '').trim() !== '' || editableMap.has(cell.a1))
        );
      if (!hasContent) return;

      html += `<tr>`;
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
          const displayVal =
            f.type === 'currency' && Number(f.value)
              ? Number(f.value).toLocaleString('vi-VN')
              : f.value ?? '';
          html += `
            <td${spanAttrs} class="avh-ps-editable-cell">
              <div class="avh-ps-cell-editor-wrap">
                <input
                  data-edit-idx="${editEntry.idx}"
                  type="${f.type === 'percent' ? 'number' : 'text'}"
                  step="any"
                  class="avh-ps-cell-input ${f.type !== 'text' ? 'is-num' : ''}"
                  value="${String(displayVal).replace(/"/g, '&quot;')}"
                />
                ${f.type === 'percent' ? '<span class="avh-ps-cell-pct">%</span>' : ''}
              </div>
            </td>
          `;
        } else {
          const alignClass = cell.isNum ? 'align-right' : rIdx <= 1 ? 'align-center' : 'align-left';
          const boldClass = cell.bold ? 'is-bold' : '';
          html += `<td${spanAttrs} class="${alignClass} ${boldClass}">${cell.val}</td>`;
        }
      }
      html += `</tr>`;
    });
    html += `</tbody></table>`;

    preview.innerHTML = html;

    // Gõ trực tiếp -> tính lại toàn bộ các tab trong < 10ms
    preview.querySelectorAll('input[data-edit-idx]').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = currentState.inputs[idx];
        if (!field) return;

        if (field.type === 'currency') {
          const num = parseCurrencyString(e.target.value);
          field.value = num;
          e.target.value = num ? num.toLocaleString('vi-VN') : '';
        } else if (field.type === 'percent') {
          field.value = parseFloat(e.target.value) || 0;
        } else {
          field.value = e.target.value;
        }

        applyInputsToHyperFormula(null);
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
  // 7. XUẤT ẢNH PNG RETINA 3X GIỮ NGUYÊN GỘP DÒNG / GỘP CỘT, KHÔNG VIỀN THỪA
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
    vm.rows.forEach((row, rIdx) => {
      const hasContent =
        rowsInVerticalMerge.has(rIdx) ||
        row.some(
          (cell, cIdx) =>
            !skipCells.has(`${rIdx}_${cIdx}`) && String(cell.val || '').trim() !== ''
        );
      if (hasContent) keptRowIndices.push(rIdx);
    });
    if (!keptRowIndices.length) return;

    const colCount = vm.colCount;
    const colWidths = Array(colCount).fill(120);
    colWidths[0] = 270;
    if (colCount >= 2) colWidths[1] = 150;
    if (colCount >= 3) colWidths[2] = 150;
    if (colCount >= 4) colWidths[3] = 220;

    const measureCanvas = document.createElement('canvas');
    const mCtx = measureCanvas.getContext('2d');
    const rowHeights = new Map();

    keptRowIndices.forEach((rIdx) => {
      let maxH = 30;
      for (let cIdx = 0; cIdx < colCount; cIdx++) {
        if (skipCells.has(`${rIdx}_${cIdx}`)) continue;
        const m = mergeMasterMap.get(`${rIdx}_${cIdx}`);
        if (m && m.rowSpan > 1) continue;
        const spanW = colWidths
          .slice(cIdx, cIdx + (m ? m.colSpan : 1))
          .reduce((a, b) => a + b, 0);
        const cell = vm.rows[rIdx][cIdx];
        mCtx.font = `${cell.bold ? '700' : '400'} 12px Manrope, Arial, sans-serif`;
        const lines = wrapCanvasText(mCtx, cell.val, Math.max(40, spanW - 18));
        const neededH = Math.max(30, lines.length * 17 + 12);
        if (neededH > maxH) maxH = neededH;
      }
      rowHeights.set(rIdx, maxH);
    });

    const rowY = new Map();
    const pad = 16;
    const titleH = 36;
    let curY = pad + titleH;
    keptRowIndices.forEach((rIdx) => {
      rowY.set(rIdx, curY);
      curY += rowHeights.get(rIdx);
    });

    const totalW = colWidths.reduce((a, b) => a + b, 0) + pad * 2;
    const totalH = curY + pad;
    const dpr = 3; // Xuất ảnh sắc nét 3x Retina

    const canvas = document.createElement('canvas');
    canvas.width = totalW * dpr;
    canvas.height = totalH * dpr;
    const ctx = canvas.getContext('2d');
    ctx.scale(dpr, dpr);

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, totalW, totalH);

    ctx.fillStyle = '#0f172a';
    ctx.font = '800 14px Manrope, Arial, sans-serif';
    ctx.textBaseline = 'middle';
    ctx.fillText(`${currentState.projectName} — ${activeName}`, pad, pad + 14);

    const colX = [pad];
    for (let c = 1; c < colCount; c++) colX[c] = colX[c - 1] + colWidths[c - 1];

    keptRowIndices.forEach((rIdx) => {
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

        const cell = vm.rows[rIdx][cIdx];
        ctx.fillStyle = cell.bold && rIdx <= 3 ? '#f1f5f9' : '#ffffff';
        ctx.fillRect(x, y, w, h);

        ctx.strokeStyle = '#cbd5e1';
        ctx.lineWidth = 1;
        ctx.strokeRect(x, y, w, h);

        ctx.fillStyle = '#0f172a';
        ctx.font = `${cell.bold ? '700' : '400'} 12px Manrope, Arial, sans-serif`;
        const lines = wrapCanvasText(ctx, cell.val, Math.max(40, w - 18));
        const startTextY = y + h / 2 - ((lines.length - 1) * 16) / 2;

        lines.forEach((ln, li) => {
          if (cell.isNum) {
            ctx.textAlign = 'right';
            ctx.fillText(ln, x + w - 9, startTextY + li * 16);
          } else if (rIdx <= 1) {
            ctx.textAlign = 'center';
            ctx.fillText(ln, x + w / 2, startTextY + li * 16);
          } else {
            ctx.textAlign = 'left';
            ctx.fillText(ln, x + 9, startTextY + li * 16);
          }
        });
      }
    });

    const link = document.createElement('a');
    link.download = `PTG_${currentState.slug}_${activeName}.png`.replace(/\s+/g, '_');
    link.href = canvas.toDataURL('image/png');
    link.click();
  }

  // ========================================================================
  // 8. MỞ PTG TỨC THÌ (< 0.1S) & GẮN NÚT VÀO BẢNG HÀNG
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
      const firstSheetName = pack.visibleSheets[0];
      const meta = detectEditableInputs(pack.wb, pack.hf, firstSheetName);

      currentState = {
        slug,
        projectName: projName,
        wb: pack.wb,
        hf: pack.hf,
        sheetNames: pack.wb.SheetNames,
        visibleSheets: pack.visibleSheets,
        activeTabIdx: 0,
        inputs: meta.inputs,
        axisRules: pack.axisRules,
        axisLabelCell: meta.axisLabelCell,
        axisAmountCell: meta.axisAmountCell
      };

      applyInputsToHyperFormula(prefill);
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

      // Preload ngầm file Excel của dự án ngay khi vào trang để bấm PTG mở ra trong 0.05s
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
