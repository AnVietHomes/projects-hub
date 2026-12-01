/* ==========================================================================
   AN VIỆT HOMES - ZERO-HARDCODE PTG CLIENT (DRIVEN BY BACKEND COLS O & P)
   ========================================================================== */
(() => {
  'use strict';

  // Dán URL Google Apps Script Web App hiện tại của bạn vào đây:
  const BACKEND_SCRIPT_URL = window.APPS_SCRIPT_URL || 'DÁN_URL_WEB_APP_APPS_SCRIPT_CỦA_BẠN_VÀO_ĐÂY';

  let currentState = {
    slug: '',
    config: null,
    activeTabIdx: 0,
    calculatedTabs: null,
    axisMode: 'auto', // 'auto' | 'manual'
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
      <div class="avh-ps-modal">
        <div class="avh-ps-head">
          <div class="avh-ps-head-left">
            <span class="avh-ps-badge">PHIẾU TÍNH GIÁ</span>
            <h2 class="avh-ps-title" id="avhPtgTitle">Đang tải...</h2>
          </div>
          <div class="avh-ps-head-actions">
            <a id="avhPtgOpenSheetLink" href="#" target="_blank" rel="noopener" class="btn-glass" style="text-decoration:none;">
              <i data-lucide="external-link" style="width:14px;height:14px;"></i>
              <span>Mở file gốc</span>
            </a>
            <button type="button" class="btn-glass icon-only" id="avhPtgCloseBtn">
              <i data-lucide="x" style="width:16px;height:16px;"></i>
            </button>
          </div>
        </div>

        <div class="avh-ps-body">
          <!-- Cột trái: Các ô nhập từ Cột P + dấu * -->
          <div class="avh-ps-card avh-ps-left-col">
            <div class="avh-ps-sec-head">
              <div class="avh-ps-sec-title">
                <i data-lucide="edit-3" style="width:15px;height:15px;color:var(--accent-teal);"></i>
                <span>Ô nhập thủ công (Tab 1)</span>
              </div>
              <span style="font-size:11px;color:var(--text-secondary);">Các tab sau tự nhảy</span>
            </div>

            <div class="avh-ps-cell-list" id="avhPtgInputsBox"></div>

            <!-- Bảng chiết khấu trục căn (tự bật khi Cột P có từ khóa "truc") -->
            <div class="avh-ps-axis-box" id="avhPtgAxisBox" style="display:none;">
              <div class="avh-ps-axis-header">
                <span style="font-size:12px;font-weight:800;color:var(--accent-blue);">Chiết khấu theo trục căn</span>
                <div class="avh-ps-mode-toggle">
                  <button type="button" class="avh-ps-mode-btn active" id="avhAxisAuto">Tự nhảy</button>
                  <button type="button" class="avh-ps-mode-btn" id="avhAxisManual">Sửa tay</button>
                </div>
              </div>
              <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
                <input type="text" id="avhAxisCodeInput" class="avh-ps-input" placeholder="Trục (VD: 08, 12A)" />
                <div class="avh-ps-input-wrap">
                  <input type="number" step="0.1" id="avhAxisPctInput" class="avh-ps-input is-num" readonly />
                  <span class="avh-ps-unit-suffix">%</span>
                </div>
              </div>
              <div class="avh-ps-axis-grid" id="avhAxisChips"></div>
            </div>

            <button type="button" class="avh-ps-btn-primary" id="avhPtgRunCalcBtn" style="width:100%;height:40px;">
              <i data-lucide="calculator" style="width:15px;height:15px;"></i>
              <span>Tính giá & Đồng bộ tất cả các Tab</span>
            </button>
          </div>

          <!-- Cột phải: Hiển thị các Tab đã tự nhảy số từ Google Sheets -->
          <div class="avh-ps-card">
            <div class="avh-ps-tabs-bar" id="avhPtgTabsBar"></div>
            <div id="avhPtgSheetPreview" style="overflow:auto;max-height:66vh;border-radius:12px;border:1px solid var(--glass-border-subtle);"></div>
            <div class="avh-ps-export-bar">
              <button type="button" class="btn-glass" id="avhPtgPrintBtn">
                <i data-lucide="printer" style="width:14px;height:14px;"></i>
                <span>In / Xuất PDF</span>
              </button>
            </div>
          </div>
        </div>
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
    document.getElementById('avhAxisPctInput').addEventListener('input', (e) => {
      if (currentState.axisMode === 'manual') {
        currentState.axisPct = parseFloat(e.target.value) || 0;
      }
    });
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
    document.getElementById('avhAxisCodeInput').value = currentState.detectedAxis;

    const chipsEl = document.getElementById('avhAxisChips');
    chipsEl.innerHTML = Object.entries(cfg.axisMap || {}).map(([ax, pct]) => `
      <div class="avh-ps-axis-chip ${currentState.detectedAxis === ax ? 'active' : ''}" data-ax="${ax}">
        Trục ${ax}: <strong>${pct}%</strong>
      </div>
    `).join('');

    chipsEl.querySelectorAll('.avh-ps-axis-chip').forEach((chip) => {
      chip.addEventListener('click', () => {
        currentState.axisMode = 'auto';
        currentState.detectedAxis = chip.dataset.ax;
        updateAxisUI();
      });
    });
  }

  function renderInputs() {
    const box = document.getElementById('avhPtgInputsBox');
    const inputs = currentState.config?.inputs || [];

    box.innerHTML = inputs.map((item, idx) => {
      const isNum = item.type === 'currency' || item.type === 'percent';
      const displayVal = item.type === 'currency' && Number(item.value)
        ? Number(item.value).toLocaleString('vi-VN')
        : (item.value ?? '');

      return `
        <div class="avh-ps-cell-item">
          <div class="avh-ps-cell-label-row">
            <label class="avh-ps-cell-label">${item.label}</label>
            <span class="avh-ps-cell-coord">Tab 1 • ${item.cell}</span>
          </div>
          <div class="avh-ps-input-wrap">
            <input
              data-idx="${idx}"
              type="${item.type === 'percent' ? 'number' : 'text'}"
              step="any"
              class="avh-ps-input ${isNum ? 'is-num' : ''}"
              value="${String(displayVal).replace(/"/g, '&quot;')}"
            />
            ${item.type === 'percent' ? '<span class="avh-ps-unit-suffix">%</span>' : ''}
          </div>
        </div>
      `;
    }).join('');

    box.querySelectorAll('input[data-idx]').forEach((inp) => {
      inp.addEventListener('input', (e) => {
        const idx = parseInt(e.target.dataset.idx, 10);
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
    });

    updateAxisUI();
  }

  function renderTabsAndPreview() {
    const tabs = currentState.calculatedTabs || currentState.config?.tabs || [];
    const bar = document.getElementById('avhPtgTabsBar');
    bar.innerHTML = tabs.map((t, idx) => `
      <button type="button" class="avh-ps-tab-btn ${idx === currentState.activeTabIdx ? 'active' : ''}" data-tidx="${idx}">
        <span>${t.name}</span>
      </button>
    `).join('');

    bar.querySelectorAll('.avh-ps-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        currentState.activeTabIdx = parseInt(btn.dataset.tidx, 10);
        renderTabsAndPreview();
      });
    });

    const preview = document.getElementById('avhPtgSheetPreview');
    const activeTab = currentState.calculatedTabs?.[currentState.activeTabIdx];
    if (!activeTab || !activeTab.rows?.length) {
      preview.innerHTML = `<div style="padding:24px;text-align:center;color:var(--text-secondary);font-size:13px;">
        Kiểm tra thông tin ở cột bên trái rồi bấm <strong>"Tính giá & Đồng bộ tất cả các Tab"</strong>.
      </div>`;
      return;
    }

    // Render bảng kết quả thực tế từ Google Sheets (bỏ qua các dòng trống hoàn toàn)
    const nonEmptyRows = activeTab.rows.filter((r) => r.some((cell) => String(cell || '').trim() !== ''));
    preview.innerHTML = `
      <table class="avh-ps-sched-table">
        <tbody>
          ${nonEmptyRows.map((row) => `
            <tr>
              ${row.map((cell) => {
                const txt = String(cell || '').trim();
                const isNum = /^[\d.,]+(\s*(đ|vnđ|%))?$/i.test(txt);
                return `<td class="${isNum ? 'num' : ''}">${txt}</td>`;
              }).join('')}
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;
  }

  async function runBackendCalculation() {
    const btn = document.getElementById('avhPtgRunCalcBtn');
    const origHtml = btn.innerHTML;
    btn.disabled = true;
    btn.innerHTML = `<span>Đang tính công thức từ Google Sheets...</span>`;

    try {
      const cellsPayload = {};
      (currentState.config?.inputs || []).forEach((item) => {
        cellsPayload[item.cell] = { type: item.type, value: item.value };
      });

      const res = await fetch(BACKEND_SCRIPT_URL, {
        method: 'POST',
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
        currentState.calculatedTabs = data.tabs;
        renderTabsAndPreview();
      } else {
        alert(data.error || 'Lỗi tính giá.');
      }
    } catch (err) {
      alert('Không kết nối được backend Apps Script.');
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
    currentState.calculatedTabs = null;

    document.getElementById('avhPtgTitle').textContent = 'Đang nạp cấu hình PTG...';
    document.getElementById('avhPtgOverlay').classList.add('open');
    document.body.style.overflow = 'hidden';

    const res = await fetch(`${BACKEND_SCRIPT_URL}?action=getPtgConfig&slug=${encodeURIComponent(slug)}`);
    const cfg = await res.json();
    if (!cfg.ok) {
      document.getElementById('avhPtgTitle').textContent = cfg.error || 'Chưa cấu hình PTG';
      return;
    }

    currentState.config = cfg;
    document.getElementById('avhPtgTitle').textContent = cfg.projectName;
    document.getElementById('avhPtgOpenSheetLink').href = cfg.ptgUrl;

    // Tự động điền dữ liệu nếu bấm nút "Tính giá" từ dòng Bảng hàng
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

    renderInputs();
    renderTabsAndPreview();
    if (window.lucide) window.lucide.createIcons();

    // Nếu bấm từ Bảng hàng có sẵn đủ thông tin căn -> tự động chạy tính luôn
    if (prefill) {
      runBackendCalculation();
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

    // Chỉ render icon khi thực sự vừa gắn thêm nút mới (tránh lặp vô hạn)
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
