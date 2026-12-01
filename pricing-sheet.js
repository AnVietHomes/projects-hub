/* ==========================================================================
   AN VIỆT HOMES - INLINE FULL-SHEET PRICING SHEET CLIENT
   ========================================================================== */
(() => {
  'use strict';

  async function resolveBackendUrl() {
    if (window.APPS_SCRIPT_URL && window.APPS_SCRIPT_URL.startsWith('http')) {
      return window.APPS_SCRIPT_URL;
    }
    const perfEntries = performance.getEntriesByType('resource') || [];
    for (let i = perfEntries.length - 1; i >= 0; i--) {
      const name = perfEntries[i].name || '';
      if (name.includes('script.google.com/macros/s/') && name.includes('/exec')) {
        const cleanUrl = name.split('?')[0];
        window.APPS_SCRIPT_URL = cleanUrl;
        return cleanUrl;
      }
    }
    try {
      const appScriptEl = Array.from(document.scripts).find((s) => (s.src || '').includes('app.min'));
      if (appScriptEl && appScriptEl.src) {
        const jsText = await (await fetch(appScriptEl.src)).text();
        const match = jsText.match(/https:\/\/script\.google\.com\/macros\/s\/[a-zA-Z0-9_-]+\/exec/);
        if (match) {
          window.APPS_SCRIPT_URL = match[0];
          return match[0];
        }
      }
    } catch (e) {}
    return '';
  }

  let currentState = {
    slug: '',
    backendUrl: '',
    config: null,
    activeTabIdx: 0,
    tabsData: [],
    axisMode: 'auto',
    detectedAxis: '',
    axisPct: 0
  };

  function getCurrentSlug() {
    return window.location.pathname.replace(/^\/+|\/+$/g, '').split('/')[0].toLowerCase();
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

  function extractAxis(unitCode, axisMap) {
    const raw = String(unitCode || '').trim().toUpperCase();
    if (!raw) return '';
    if (axisMap && Object.prototype.hasOwnProperty.call(axisMap, raw)) return raw;
    const tail = raw.split(/[-./\s]+/).pop() || raw;
    const m1 = tail.match(/^\d{1,2}(\d{2}[A-Z]?)$/);
    if (m1) return m1[1];
    const m2 = tail.match(/^(\d{2}[A-Z]?)$/);
    if (m2) return m2[1];
    return '';
  }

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
            <h2 class="avh-ps-title" id="avhPtgTitle">Đang nạp phiếu tính giá...</h2>
            <span class="avh-ps-hint-pill" id="avhPtgEditableHint" style="display:none;">
              Nhập trực tiếp vào các ô viền xanh trên phiếu
            </span>
          </div>
          <div class="avh-ps-head-actions">
            <button type="button" class="avh-ps-btn-primary" id="avhPtgRunCalcBtn" style="display:none;height:36px;padding:0 14px;">
              <i data-lucide="calculator" style="width:14px;height:14px;"></i>
              <span>Tính giá & Cập nhật phiếu</span>
            </button>
            <button type="button" class="btn-glass" id="avhPtgPrintBtn" style="display:none;">
              <i data-lucide="printer" style="width:14px;height:14px;"></i>
              <span>In / Xuất PDF</span>
            </button>
            <a id="avhPtgOpenSheetLink" href="#" target="_blank" rel="noopener" class="btn-glass" style="display:none;text-decoration:none;">
              <i data-lucide="external-link" style="width:14px;height:14px;"></i>
              <span>Mở file gốc</span>
            </a>
            <button type="button" class="btn-glass icon-only" id="avhPtgCloseBtn" aria-label="Đóng">
              <i data-lucide="x" style="width:16px;height:16px;"></i>
            </button>
          </div>
        </div>

        <div class="avh-ps-toolbar-row" id="avhPtgToolbarRow" style="display:none;">
          <div class="avh-ps-tabs-bar" id="avhPtgTabsBar"></div>

          <div class="avh-ps-axis-inline" id="avhPtgAxisBox" style="display:none;">
            <span style="font-size:12px;font-weight:800;color:var(--accent-blue);">CK trục căn:</span>
            <input type="text" id="avhAxisCodeInput" class="avh-ps-inline-mini" placeholder="Trục" style="width:64px;" />
            <div class="avh-ps-input-wrap" style="width:78px;">
              <input type="number" step="0.1" id="avhAxisPctInput" class="avh-ps-inline-mini is-num" readonly />
              <span class="avh-ps-unit-suffix">%</span>
            </div>
            <div class="avh-ps-mode-toggle">
              <button type="button" class="avh-ps-mode-btn active" id="avhAxisAuto">Tự nhảy</button>
              <button type="button" class="avh-ps-mode-btn" id="avhAxisManual">Sửa tay</button>
            </div>
          </div>
        </div>

        <div class="avh-ps-sheet-canvas" id="avhPtgSheetPreview"></div>
      </div>
    `;
    document.body.appendChild(el);

    el.addEventListener('click', (e) => { if (e.target === el) closeModal(); });
    document.getElementById('avhPtgCloseBtn').addEventListener('click', closeModal);
    document.getElementById('avhPtgPrintBtn').addEventListener('click', () => window.print());
    document.getElementById('avhPtgRunCalcBtn').addEventListener('click', runBackendCalculation);

    document.getElementById('avhAxisAuto').addEventListener('click', () => {
      currentState.axisMode = 'auto';
      updateAxisUI();
    });
    document.getElementById('avhAxisManual').addEventListener('click', () => {
      currentState.axisMode = 'manual';
      updateAxisUI();
      document.getElementById('avhAxisPctInput').focus();
    });
    document.getElementById('avhAxisCodeInput').addEventListener('input', (e) => {
      currentState.detectedAxis = e.target.value.trim().toUpperCase();
      updateAxisUI();
    });
    document.getElementById('avhAxisPctInput').addEventListener('input', (e) => {
      if (currentState.axisMode === 'manual') {
        currentState.axisPct = parseFloat(e.target.value) || 0;
      }
    });

    if (window.lucide) window.lucide.createIcons();
  }

  function updateAxisUI() {
    const cfg = currentState.config;
    const box = document.getElementById('avhPtgAxisBox');
    if (!cfg || !cfg.hasAxisTable) {
      box.style.display = 'none';
      return;
    }
    box.style.display = 'flex';
    const isAuto = currentState.axisMode === 'auto';
    document.getElementById('avhAxisAuto').classList.toggle('active', isAuto);
    document.getElementById('avhAxisManual').classList.toggle('active', !isAuto);

    const pctEl = document.getElementById('avhAxisPctInput');
    pctEl.readOnly = isAuto;
    if (isAuto) {
      currentState.axisPct = cfg.axisMap?.[currentState.detectedAxis] ?? 0;
    }
    pctEl.value = currentState.axisPct;

    const codeEl = document.getElementById('avhAxisCodeInput');
    if (document.activeElement !== codeEl) {
      codeEl.value = currentState.detectedAxis;
    }
  }

  function renderFullInteractiveSheet() {
    const tabs = currentState.tabsData || [];
    const toolbar = document.getElementById('avhPtgToolbarRow');
    const bar = document.getElementById('avhPtgTabsBar');
    const preview = document.getElementById('avhPtgSheetPreview');

    if (!tabs.length) {
      toolbar.style.display = 'none';
      return;
    }

    toolbar.style.display = 'flex';
    updateAxisUI();

    bar.innerHTML = tabs.map((t, idx) => `
      <button type="button" class="avh-ps-tab-btn ${idx === currentState.activeTabIdx ? 'active' : ''}" data-tidx="${idx}">
        <span>${t.name}</span>
      </button>
    `).join('');

    bar.querySelectorAll('.avh-ps-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        currentState.activeTabIdx = parseInt(btn.dataset.tidx, 10);
        renderFullInteractiveSheet();
      });
    });

    const activeTab = tabs[currentState.activeTabIdx];
    const rows = activeTab.rows || [];
    const merges = activeTab.merges || [];

    // Xây bản đồ vùng gộp ô (Merge) để gộp đúng cột/hàng như file Google Sheets gốc
    const mergeMasterMap = new Map();
    const skipCells = new Set();
    merges.forEach((m) => {
      mergeMasterMap.set(`${m.r1}_${m.c1}`, { rowSpan: m.rowSpan, colSpan: m.colSpan });
      for (let rr = m.r1; rr < m.r1 + m.rowSpan; rr++) {
        for (let cc = m.c1; cc < m.c1 + m.colSpan; cc++) {
          if (rr !== m.r1 || cc !== m.c1) skipCells.add(`${rr}_${cc}`);
        }
      }
    });

    // Tìm các cột thực sự có nội dung (loại bỏ cột trống hoàn toàn ở rìa phải)
    let maxUsedCol = 0;
    rows.forEach((row, rIdx) => {
      row.forEach((cell, cIdx) => {
        const hasEditable = currentState.activeTabIdx === 0 && (currentState.config?.inputs || []).some(inp => inp.cell === cell.a1);
        if (String(cell.val || '').trim() !== '' || hasEditable) {
          const m = mergeMasterMap.get(`${rIdx}_${cIdx}`);
          const endCol = cIdx + (m ? m.colSpan - 1 : 0);
          if (endCol > maxUsedCol) maxUsedCol = endCol;
        }
      });
    });

    const editableMap = new Map();
    if (currentState.activeTabIdx === 0) {
      (currentState.config?.inputs || []).forEach((inp, idx) => {
        editableMap.set(inp.cell, { field: inp, idx });
      });
    }

    let html = `<table class="avh-ps-full-table"><tbody>`;
    rows.forEach((row, rIdx) => {
      // Kiểm tra hàng có nội dung hoặc nằm trong vùng merge dọc hay không
      const rowHasContent = row.slice(0, maxUsedCol + 1).some((cell, cIdx) =>
        !skipCells.has(`${rIdx}_${cIdx}`) && (String(cell.val || '').trim() !== '' || editableMap.has(cell.a1))
      );
      if (!rowHasContent) return;

      html += `<tr>`;
      for (let cIdx = 0; cIdx <= maxUsedCol; cIdx++) {
        if (skipCells.has(`${rIdx}_${cIdx}`)) continue;

        const cell = row[cIdx];
        const m = mergeMasterMap.get(`${rIdx}_${cIdx}`);
        const spanAttrs = `${m && m.rowSpan > 1 ? ` rowspan="${m.rowSpan}"` : ''}${m && m.colSpan > 1 ? ` colspan="${m.colSpan}"` : ''}`;
        const alignClass = cell.align === 'right' ? 'align-right' : (cell.align === 'center' ? 'align-center' : 'align-left');
        const boldClass = cell.bold ? 'is-bold' : '';
        const bgStyle = (cell.bg && cell.bg.toLowerCase() !== '#ffffff') ? `background-color:${cell.bg}22;` : '';

        const editEntry = editableMap.get(cell.a1);
        if (editEntry) {
          const f = editEntry.field;
          const displayVal = f.type === 'currency' && Number(f.value)
            ? Number(f.value).toLocaleString('vi-VN')
            : (f.value ?? '');
          html += `
            <td${spanAttrs} class="avh-ps-editable-cell ${alignClass}" style="${bgStyle}">
              <div class="avh-ps-cell-editor-wrap">
                <input
                  data-edit-idx="${editEntry.idx}"
                  type="${f.type === 'percent' ? 'number' : 'text'}"
                  step="any"
                  class="avh-ps-cell-input ${f.type !== 'text' ? 'is-num' : ''}"
                  placeholder="Nhập ${f.label}..."
                  value="${String(displayVal).replace(/"/g, '&quot;')}"
                />
                ${f.type === 'percent' ? '<span class="avh-ps-cell-pct">%</span>' : ''}
              </div>
            </td>
          `;
        } else {
          const txt = String(cell.val || '').trim();
          const autoNum = /^[\d.,]+(\s*(đ|vnđ|%))?$/i.test(txt) ? 'align-right' : alignClass;
          html += `<td${spanAttrs} class="${autoNum} ${boldClass}" style="${bgStyle}">${txt}</td>`;
        }
      }
      html += `</tr>`;
    });
    html += `</tbody></table>`;

    preview.innerHTML = html;

    // Gắn sự kiện nhập liệu trực tiếp ngay trên các ô của Phiếu tính giá
    preview.querySelectorAll('input[data-edit-idx]').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = currentState.config.inputs[idx];
        if (!field) return;

        if (field.type === 'currency') {
          const num = parseCurrencyString(e.target.value);
          field.value = num;
          e.target.value = num ? num.toLocaleString('vi-VN') : '';
        } else if (field.type === 'percent') {
          field.value = parseFloat(e.target.value) || 0;
        } else {
          field.value = e.target.value;
          if (field.bind === 'macan' && currentState.config.hasAxisTable) {
            currentState.detectedAxis = extractAxis(field.value, currentState.config.axisMap);
            updateAxisUI();
          }
        }
      });

      inp.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          runBackendCalculation();
        }
      });
    });
  }

  async function runBackendCalculation() {
    if (!currentState.backendUrl) return;
    const btn = document.getElementById('avhPtgRunCalcBtn');
    const origHtml = btn.innerHTML;
    btn.disabled = true;
    btn.innerHTML = `<span>Đang tính công thức...</span>`;

    try {
      const cellsPayload = {};
      (currentState.config?.inputs || []).forEach((item) => {
        cellsPayload[item.cell] = { type: item.type, value: item.value };
      });

      const res = await fetch(currentState.backendUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify({
          action: 'calculatePtg',
          slug: currentState.slug,
          cells: cellsPayload,
          axisOverrideCell: currentState.config?.axisOverrideCell || '',
          axisManualPct: currentState.config?.hasAxisTable ? currentState.axisPct : null
        })
      });
      const data = await res.json();
      if (data.ok) {
        currentState.tabsData = data.tabs;
        renderFullInteractiveSheet();
      } else {
        alert(data.error || 'Lỗi tính giá.');
      }
    } catch (err) {
      alert('Lỗi kết nối Apps Script: ' + err.message);
    } finally {
      btn.disabled = false;
      btn.innerHTML = origHtml;
      if (window.lucide) window.lucide.createIcons();
    }
  }

  window.openProjectPricingSheet = async (prefill = null) => {
    ensureModal();
    const slug = getCurrentSlug();
    currentState.slug = slug;
    currentState.activeTabIdx = 0;
    currentState.tabsData = [];

    const titleEl = document.getElementById('avhPtgTitle');
    const openLinkEl = document.getElementById('avhPtgOpenSheetLink');
    const calcBtnEl = document.getElementById('avhPtgRunCalcBtn');
    const printBtnEl = document.getElementById('avhPtgPrintBtn');
    const hintEl = document.getElementById('avhPtgEditableHint');
    const toolbarEl = document.getElementById('avhPtgToolbarRow');
    const previewEl = document.getElementById('avhPtgSheetPreview');

    titleEl.textContent = 'Đang nạp phiếu tính giá...';
    openLinkEl.style.display = 'none';
    calcBtnEl.style.display = 'none';
    printBtnEl.style.display = 'none';
    hintEl.style.display = 'none';
    toolbarEl.style.display = 'none';
    previewEl.innerHTML = `<div style="padding:36px;text-align:center;color:var(--text-secondary);font-size:13.5px;">Đang tải biểu mẫu Phiếu tính giá từ Google Sheets...</div>`;

    document.getElementById('avhPtgOverlay').classList.add('open');
    document.body.style.overflow = 'hidden';

    try {
      const backendUrl = await resolveBackendUrl();
      if (!backendUrl) throw new Error('Không tìm thấy URL Backend.');
      currentState.backendUrl = backendUrl;

      const res = await fetch(`${backendUrl}?action=getPtgConfig&slug=${encodeURIComponent(slug)}&_t=${Date.now()}`);
      const cfg = await res.json();

      if (!cfg.ok) {
        titleEl.textContent = 'Phiếu tính giá';
        previewEl.innerHTML = `<div style="padding:36px;text-align:center;color:#ef4444;font-weight:700;font-size:14px;">${cfg.error || 'Dự án chưa hỗ trợ Phiếu tính giá online'}</div>`;
        return;
      }

      currentState.config = cfg;
      currentState.tabsData = cfg.tabs || [];
      titleEl.textContent = cfg.projectName || slug.toUpperCase();

      calcBtnEl.style.display = 'inline-flex';
      printBtnEl.style.display = 'inline-flex';
      hintEl.style.display = 'inline-flex';
      if (cfg.ptgUrl) {
        openLinkEl.href = cfg.ptgUrl;
        openLinkEl.style.display = 'inline-flex';
      }

      if (prefill) {
        cfg.inputs.forEach((f) => {
          if (f.bind === 'macan' && prefill.unitCode) f.value = prefill.unitCode;
          if (f.bind === 'phankhu' && prefill.zone) f.value = prefill.zone;
          if (f.bind === 'tang' && prefill.floor) f.value = prefill.floor;
          if (f.bind === 'loaican' && prefill.unitType) f.value = prefill.unitType;
          if (f.bind === 'dientich' && prefill.area > 0) f.value = prefill.area;
          if (f.bind === 'huong' && prefill.direction) f.value = prefill.direction;
          if (f.bind === 'giaban' && prefill.price > 0) f.value = prefill.price;
        });
      }

      const unitField = cfg.inputs.find((f) => f.bind === 'macan');
      if (cfg.hasAxisTable && unitField) {
        currentState.detectedAxis = extractAxis(unitField.value, cfg.axisMap);
      }

      renderFullInteractiveSheet();
      if (window.lucide) window.lucide.createIcons();

      if (prefill) {
        runBackendCalculation();
      }
    } catch (err) {
      titleEl.textContent = 'Phiếu tính giá';
      previewEl.innerHTML = `<div style="padding:36px;text-align:center;color:#ef4444;font-weight:700;font-size:14px;">Dự án chưa hỗ trợ Phiếu tính giá online</div>`;
    }
  };

  function closeModal() {
    document.getElementById('avhPtgOverlay')?.classList.remove('open');
    document.body.style.overflow = '';
  }

  let injectScheduled = false;

  function injectButtons() {
    injectScheduled = false;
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
    requestAnimationFrame(injectButtons);
  }

  const obs = new MutationObserver(() => scheduleInject());
  window.addEventListener('DOMContentLoaded', () => {
    obs.observe(document.getElementById('app') || document.body, { childList: true, subtree: true });
    scheduleInject();
  });
})();
