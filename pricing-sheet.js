/* ==========================================================================
   AN VIỆT HOMES - FAST INLINE PRICING SHEET CLIENT (AUTO-CALC + PNG EXPORT)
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
    calcTimer: null,
    isCalculating: false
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
            <span class="avh-ps-status-tag" id="avhPtgStatusTag" style="display:none;">Tự động tính khi đổi số</span>
          </div>
          <div class="avh-ps-head-actions">
            <button type="button" class="avh-ps-btn-primary" id="avhPtgRunCalcBtn" style="display:none;height:36px;padding:0 13px;">
              <i data-lucide="calculator" style="width:14px;height:14px;"></i>
              <span>Tính ngay</span>
            </button>
            <button type="button" class="btn-glass" id="avhPtgDownloadImgBtn" style="display:none;">
              <i data-lucide="image" style="width:14px;height:14px;"></i>
              <span>Tải ảnh</span>
            </button>
            <button type="button" class="btn-glass" id="avhPtgPrintBtn" style="display:none;">
              <i data-lucide="printer" style="width:14px;height:14px;"></i>
              <span>In / PDF</span>
            </button>
            <a id="avhPtgOpenSheetLink" href="#" target="_blank" rel="noopener" class="btn-glass" style="display:none;text-decoration:none;">
              <i data-lucide="external-link" style="width:14px;height:14px;"></i>
              <span>File gốc</span>
            </a>
            <button type="button" class="btn-glass icon-only" id="avhPtgCloseBtn" aria-label="Đóng">
              <i data-lucide="x" style="width:16px;height:16px;"></i>
            </button>
          </div>
        </div>

        <div class="avh-ps-toolbar-row" id="avhPtgToolbarRow" style="display:none;">
          <div class="avh-ps-tabs-bar" id="avhPtgTabsBar"></div>
        </div>

        <div class="avh-ps-sheet-canvas" id="avhPtgSheetPreview"></div>
      </div>
    `;
    document.body.appendChild(el);

    el.addEventListener('click', (e) => { if (e.target === el) closeModal(); });
    document.getElementById('avhPtgCloseBtn').addEventListener('click', closeModal);
    document.getElementById('avhPtgPrintBtn').addEventListener('click', () => window.print());
    document.getElementById('avhPtgDownloadImgBtn').addEventListener('click', downloadSheetAsImage);
    document.getElementById('avhPtgRunCalcBtn').addEventListener('click', () => {
      clearTimeout(currentState.calcTimer);
      runBackendCalculation();
    });

    if (window.lucide) window.lucide.createIcons();
  }

  function scheduleAutoCalc(delayMs = 450) {
    clearTimeout(currentState.calcTimer);
    const statusTag = document.getElementById('avhPtgStatusTag');
    if (statusTag) statusTag.textContent = 'Đang cập nhật số liệu...';
    currentState.calcTimer = setTimeout(() => {
      runBackendCalculation();
    }, delayMs);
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

    const mergeMasterMap = new Map();
    const skipCells = new Set();
    const rowsInVerticalMerge = new Set();

    merges.forEach((m) => {
      mergeMasterMap.set(`${m.r1}_${m.c1}`, { rowSpan: m.rowSpan, colSpan: m.colSpan });
      for (let rr = m.r1; rr < m.r1 + m.rowSpan; rr++) {
        if (m.rowSpan > 1) rowsInVerticalMerge.add(rr);
        for (let cc = m.c1; cc < m.c1 + m.colSpan; cc++) {
          if (rr !== m.r1 || cc !== m.c1) skipCells.add(`${rr}_${cc}`);
        }
      }
    });

    const editableMap = new Map();
    if (currentState.activeTabIdx === 0) {
      (currentState.config?.inputs || []).forEach((inp, idx) => {
        editableMap.set(inp.cell, { field: inp, idx });
      });
    }

    const colCount = rows[0]?.length || 0;
    let html = `<table class="avh-ps-full-table"><tbody>`;

    rows.forEach((row, rIdx) => {
      const rowHasContent = rowsInVerticalMerge.has(rIdx) || row.some((cell, cIdx) =>
        !skipCells.has(`${rIdx}_${cIdx}`) && (String(cell.val || '').trim() !== '' || editableMap.has(cell.a1))
      );
      if (!rowHasContent) return;

      html += `<tr>`;
      for (let cIdx = 0; cIdx < colCount; cIdx++) {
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

    // Nhập đổi số liệu -> tự động tính lại sau 450ms (hoặc Enter lập tức)
    preview.querySelectorAll('input[data-edit-idx]').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = parseInt(e.target.dataset.editIdx, 10);
        const field = currentState.config.inputs[idx];
        if (!field) return;

        if (field.type === 'currency') {
          const num = parseCurrencyString(e.target.value);
          field.value = num;
          const pos = e.target.selectionStart;
          e.target.value = num ? num.toLocaleString('vi-VN') : '';
          try { e.target.setSelectionRange(e.target.value.length, e.target.value.length); } catch (_) {}
        } else if (field.type === 'percent') {
          field.value = parseFloat(e.target.value) || 0;
        } else {
          field.value = e.target.value;
        }

        scheduleAutoCalc(450);
      });

      inp.addEventListener('keydown', (e) => {
        if (e.key === 'Enter') {
          e.preventDefault();
          clearTimeout(currentState.calcTimer);
          runBackendCalculation();
        }
      });
    });
  }

  async function runBackendCalculation() {
    if (!currentState.backendUrl || currentState.isCalculating) return;
    currentState.isCalculating = true;

    const btn = document.getElementById('avhPtgRunCalcBtn');
    const statusTag = document.getElementById('avhPtgStatusTag');
    const origHtml = btn ? btn.innerHTML : '';
    if (btn) btn.innerHTML = `<span>Đang tính...</span>`;
    if (statusTag) statusTag.textContent = 'Đang tính công thức...';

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
          hasAxisTable: Boolean(currentState.config?.hasAxisTable),
          cells: cellsPayload
        })
      });
      const data = await res.json();
      if (data.ok) {
        // Giữ tiêu điểm ô đang nhập nếu người dùng đang gõ
        const activeEl = document.activeElement;
        const activeIdx = activeEl?.dataset?.editIdx;

        currentState.tabsData = data.tabs;
        renderFullInteractiveSheet();

        if (activeIdx !== undefined) {
          const nextInp = document.querySelector(`#avhPtgSheetPreview input[data-edit-idx="${activeIdx}"]`);
          if (nextInp) {
            nextInp.focus();
            try { nextInp.setSelectionRange(nextInp.value.length, nextInp.value.length); } catch (_) {}
          }
        }
        if (statusTag) statusTag.textContent = 'Đã cập nhật công thức';
      } else if (statusTag) {
        statusTag.textContent = data.error || 'Lỗi tính giá';
      }
    } catch (err) {
      if (statusTag) statusTag.textContent = 'Lỗi kết nối';
    } finally {
      currentState.isCalculating = false;
      if (btn) {
        btn.innerHTML = origHtml;
        if (window.lucide) window.lucide.createIcons();
      }
    }
  }

  // Xuất bảng Phiếu tính giá hiện tại thành file ảnh PNG
  function downloadSheetAsImage() {
    const activeTab = currentState.tabsData?.[currentState.activeTabIdx];
    if (!activeTab || !activeTab.rows?.length) return;

    const editableMap = new Map();
    if (currentState.activeTabIdx === 0) {
      (currentState.config?.inputs || []).forEach((inp) => {
        const valStr = inp.type === 'currency' && Number(inp.value)
          ? Number(inp.value).toLocaleString('vi-VN')
          : (inp.type === 'percent' ? `${inp.value}%` : String(inp.value ?? ''));
        editableMap.set(inp.cell, valStr);
      });
    }

    const rows = activeTab.rows;
    const merges = activeTab.merges || [];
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

    const visibleRows = rows.filter((row, rIdx) =>
      row.some((cell, cIdx) => !skipCells.has(`${rIdx}_${cIdx}`) && (String(cell.val || '').trim() !== '' || editableMap.has(cell.a1)))
    );
    if (!visibleRows.length) return;

    const colCount = visibleRows[0].length;
    const colWidths = Array(colCount).fill(180);
    if (colCount >= 2) {
      colWidths[0] = 320;
      for (let c = 1; c < colCount; c++) colWidths[c] = 190;
    }

    const rowHeight = 34;
    const pad = 28;
    const headerH = 56;
    const canvas = document.createElement('canvas');
    const totalW = colWidths.reduce((a, b) => a + b, 0) + pad * 2;
    const totalH = headerH + visibleRows.length * rowHeight + pad * 2;

    canvas.width = totalW * 2;
    canvas.height = totalH * 2;
    const ctx = canvas.getContext('2d');
    ctx.scale(2, 2);

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, totalW, totalH);

    ctx.fillStyle = '#0f172a';
    ctx.font = '700 16px Manrope, Arial, sans-serif';
    ctx.fillText(`${currentState.config?.projectName || 'PHIẾU TÍNH GIÁ'} — ${activeTab.name}`, pad, pad + 20);

    let y = pad + headerH;
    visibleRows.forEach((row) => {
      let x = pad;
      for (let c = 0; c < colCount; c++) {
        const w = colWidths[c];
        const cell = row[c] || {};
        const txt = editableMap.has(cell.a1) ? editableMap.get(cell.a1) : String(cell.val || '').trim();

        ctx.fillStyle = editableMap.has(cell.a1) ? '#ecfdf5' : (cell.bold ? '#f8fafc' : '#ffffff');
        ctx.fillRect(x, y, w, rowHeight);
        ctx.strokeStyle = '#cbd5e1';
        ctx.lineWidth = 1;
        ctx.strokeRect(x, y, w, rowHeight);

        const isNum = /^[\d.,]+(\s*(đ|vnđ|%))?$/i.test(txt) || editableMap.has(cell.a1);
        ctx.fillStyle = '#0f172a';
        ctx.font = `${cell.bold || editableMap.has(cell.a1) ? '700' : '400'} 12.5px Manrope, Arial, sans-serif`;
        ctx.textAlign = isNum ? 'right' : 'left';
        ctx.textBaseline = 'middle';
        const textX = isNum ? x + w - 10 : x + 10;
        ctx.fillText(txt.slice(0, 48), textX, y + rowHeight / 2);

        x += w;
      }
      y += rowHeight;
    });

    const link = document.createElement('a');
    link.download = `Phieu_Tinh_Gia_${currentState.slug || 'du_an'}_${activeTab.name}.png`.replace(/\s+/g, '_');
    link.href = canvas.toDataURL('image/png');
    link.click();
  }

  window.openProjectPricingSheet = async (prefill = null) => {
    ensureModal();
    clearTimeout(currentState.calcTimer);
    const slug = getCurrentSlug();
    currentState.slug = slug;
    currentState.activeTabIdx = 0;
    currentState.tabsData = [];

    const titleEl = document.getElementById('avhPtgTitle');
    const openLinkEl = document.getElementById('avhPtgOpenSheetLink');
    const calcBtnEl = document.getElementById('avhPtgRunCalcBtn');
    const imgBtnEl = document.getElementById('avhPtgDownloadImgBtn');
    const printBtnEl = document.getElementById('avhPtgPrintBtn');
    const statusTagEl = document.getElementById('avhPtgStatusTag');
    const toolbarEl = document.getElementById('avhPtgToolbarRow');
    const previewEl = document.getElementById('avhPtgSheetPreview');

    titleEl.textContent = 'Đang mở phiếu tính giá...';
    openLinkEl.style.display = 'none';
    calcBtnEl.style.display = 'none';
    imgBtnEl.style.display = 'none';
    printBtnEl.style.display = 'none';
    statusTagEl.style.display = 'none';
    toolbarEl.style.display = 'none';
    previewEl.innerHTML = `<div style="padding:32px;text-align:center;color:var(--text-secondary);font-size:13px;">Đang tải biểu mẫu...</div>`;

    document.getElementById('avhPtgOverlay').classList.add('open');
    document.body.style.overflow = 'hidden';

    try {
      const backendUrl = await resolveBackendUrl();
      if (!backendUrl) throw new Error('Không tìm thấy URL Backend.');
      currentState.backendUrl = backendUrl;

      const res = await fetch(`${backendUrl}?action=getPtgConfig&slug=${encodeURIComponent(slug)}`);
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
      imgBtnEl.style.display = 'inline-flex';
      printBtnEl.style.display = 'inline-flex';
      statusTagEl.style.display = 'inline-flex';
      statusTagEl.textContent = 'Tự động tính khi đổi số';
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
    clearTimeout(currentState.calcTimer);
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
  const startObserver = () => {
    obs.observe(document.getElementById('app') || document.body, { childList: true, subtree: true });
    scheduleInject();
  };
  if (document.readyState === 'loading') {
    window.addEventListener('DOMContentLoaded', startObserver);
  } else {
    startObserver();
  }
})();
