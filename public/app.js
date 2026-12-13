// CFR Travel Expense Assistant - Optimized for Mobile, In-Place Editing, Sheet Deletion, Drag & Drop Reordering & 3-Dot Menu

(function () {
  'use strict';

  const STORAGE_KEY = 'cfr_voucher_state_v3';

  const defaultLocations = [
    'Machavaram',
    'Machavaram (home)',
    'Kasukarru',
    'Ponnur',
    'Ponnur bus station',
    'Guntur Bus Station',
    'Tobacco Board HeadQuarters ( APF Ongole-20)',
    'Machavaram Railway Station',
    'Vijayawada Railway Station',
    'Vijayawada BUS Station',
    'JangareddyGudem Bus Station',
    'JangareddyGudem Tobacco Board ( APF JangareddyGudem -32)',
    'Appikatla Bus Station',
    'Mulukuduru X road'
  ];

  let state = {
    employeeName: 'Sai Krishna Meesala',
    reportingManager: 'Kedar Narvekar',
    customerName: 'NOVAMESH, COFORGE',
    monthOfExpenses: '2026-10-10',
    bikeRate: 4.0,
    carRate: 10.0,
    activeDayIndex: 0,
    days: [
      {
        date: '2026-10-09',
        sheetName: '09-10-2026',
        advances: 0,
        legs: []
      }
    ]
  };

  let activeMode = 'bike';
  let editingLogIndex = -1;
  let activeOpenMenuIndex = -1; // Index of the currently open 3-dot menu

  // Drag and drop state
  let draggedLogIndex = null;
  let touchStartY = 0;
  let touchActiveCard = null;

  // DOM Elements
  const empNameInput = document.getElementById('emp-name');
  const mgrNameInput = document.getElementById('mgr-name');
  const custNameInput = document.getElementById('customer-name');
  const monthInput = document.getElementById('month-expenses');
  const bikeRateInput = document.getElementById('bike-rate');
  const carRateInput = document.getElementById('car-rate');
  const profileCard = document.getElementById('profile-card');
  const profileHeaderClick = document.getElementById('profile-header-click');
  const profileDisplayName = document.getElementById('profile-display-name');
  const profileDisplaySub = document.getElementById('profile-display-sub');

  const daysTabsContainer = document.getElementById('days-tabs-container');
  const btnAddDay = document.getElementById('btn-add-day');
  const activeDayDateInput = document.getElementById('active-day-date');
  const activeDaySheetNameInput = document.getElementById('active-day-sheetname');
  const btnDeleteDay = document.getElementById('btn-delete-day');

  const entryCard = document.getElementById('entry-card');
  const entryCardTitle = document.getElementById('entry-card-title');
  const logCounterBadge = document.getElementById('log-counter-badge');
  const logDateInput = document.getElementById('log-date');
  const logCustomerInput = document.getElementById('log-customer');
  const customersDataList = document.getElementById('customers-list');
  const logFromInput = document.getElementById('log-from');
  const logToInput = document.getElementById('log-to');
  const btnSwapLocations = document.getElementById('btn-swap-locations');
  const locationsDataList = document.getElementById('locations-list');

  const modePills = document.querySelectorAll('.mode-pill');
  const kmGroup = document.getElementById('km-group');
  const logKmInput = document.getElementById('log-km');
  const calcBadge = document.getElementById('calc-badge');
  const calcPreview = document.getElementById('calc-preview');
  const logAmountInput = document.getElementById('log-amount');
  const logPurposeInput = document.getElementById('log-purpose');
  const purposeChips = document.querySelectorAll('.chip');
  const btnSubmitLog = document.getElementById('btn-submit-log');
  const btnCancelEdit = document.getElementById('btn-cancel-edit');

  const btnQuickFood = document.getElementById('btn-quick-food');
  const btnReverseTrip = document.getElementById('btn-reverse-trip');
  const logsTimeline = document.getElementById('logs-timeline');
  const dayLogsCount = document.getElementById('day-logs-count');
  const daySubtotalVal = document.getElementById('day-subtotal-val');
  const dayAdvancesInput = document.getElementById('day-advances');
  const dayReimbursementVal = document.getElementById('day-reimbursement-val');
  const grandTotalVal = document.getElementById('grand-total-val');

  const btnExportExcel = document.getElementById('btn-export-excel');
  const btnModalExport = document.getElementById('btn-modal-export');
  const btnLoadSample = document.getElementById('btn-load-sample');
  const btnPreviewToggle = document.getElementById('btn-preview-toggle');
  const btnCloseModal = document.getElementById('btn-close-modal');
  const previewModal = document.getElementById('preview-modal');
  const previewSheetSelect = document.getElementById('preview-sheet-select');
  const excelPreviewTableContainer = document.getElementById('excel-preview-table-container');
  const toast = document.getElementById('toast');

  // Persistence
  function loadSavedState() {
    try {
      const saved = localStorage.getItem(STORAGE_KEY) || localStorage.getItem('cfr_voucher_state_v2') || localStorage.getItem('cfr_voucher_state_v1');
      if (saved) {
        const parsed = JSON.parse(saved);
        state = { ...state, ...parsed };
      }
    } catch (e) {
      console.warn('Could not load state:', e);
    }
  }

  function saveState() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      console.warn('Could not save state:', e);
    }
  }

  function showToast(message, duration = 2200) {
    toast.textContent = message;
    toast.classList.remove('hidden');
    setTimeout(() => {
      toast.classList.add('hidden');
    }, duration);
  }

  function init() {
    loadSavedState();
    syncProfileUI();
    updateLocationsDataList();
    renderDayTabs();
    syncActiveDayUI();
    updateModeUI('bike');
    attachEventListeners();
  }

  function syncProfileUI() {
    empNameInput.value = state.employeeName || '';
    mgrNameInput.value = state.reportingManager || '';
    custNameInput.value = state.customerName || '';
    monthInput.value = state.monthOfExpenses || '';
    bikeRateInput.value = state.bikeRate || 4.0;
    carRateInput.value = state.carRate || 10.0;

    profileDisplayName.textContent = state.employeeName || 'Tap to set Employee Profile';
    profileDisplaySub.textContent = `${state.customerName || 'NOVAMESH'} • ₹${state.bikeRate || 4}/km Bike`;
  }

  function updateLocationsDataList() {
    const locSet = new Set(defaultLocations);
    const custSet = new Set(['NOVAMESH, COFORGE']);
    if (state.customerName) custSet.add(state.customerName.trim());

    state.days.forEach(d => {
      (d.legs || []).forEach(l => {
        if (l.from) locSet.add(l.from.trim());
        if (l.to) locSet.add(l.to.trim());
        if (l.customer) custSet.add(l.customer.trim());
      });
    });

    locationsDataList.innerHTML = '';
    locSet.forEach(loc => {
      const opt = document.createElement('option');
      opt.value = loc;
      locationsDataList.appendChild(opt);
    });

    customersDataList.innerHTML = '';
    custSet.forEach(cust => {
      const opt = document.createElement('option');
      opt.value = cust;
      customersDataList.appendChild(opt);
    });
  }

  function getActiveDay() {
    if (state.activeDayIndex < 0 || state.activeDayIndex >= state.days.length) {
      state.activeDayIndex = 0;
    }
    return state.days[state.activeDayIndex];
  }

  function renderDayTabs() {
    daysTabsContainer.innerHTML = '';
    state.days.forEach((day, idx) => {
      const logs = day.legs || [];
      const dayTotal = logs.reduce((sum, l) => sum + (Number(l.amount) || 0), 0);
      const tab = document.createElement('div');
      tab.className = `day-tab ${idx === state.activeDayIndex ? 'active' : ''}`;

      const delBtnHtml = state.days.length > 1 
        ? `<button type="button" class="tab-del-btn" title="Delete sheet ${day.sheetName || day.date}" data-index="${idx}">✕</button>`
        : '';

      tab.innerHTML = `
        <div class="day-tab-info">
          <span class="day-tab-title">${day.sheetName || day.date}</span>
          <span class="day-tab-sub">₹${dayTotal.toLocaleString('en-IN')} (${logs.length})</span>
        </div>
        ${delBtnHtml}
      `;

      tab.addEventListener('click', () => {
        if (editingLogIndex !== -1) {
          cancelEdit();
        }
        closeAllMenus();
        state.activeDayIndex = idx;
        renderDayTabs();
        syncActiveDayUI();
      });

      if (state.days.length > 1) {
        const delBtn = tab.querySelector('.tab-del-btn');
        if (delBtn) {
          delBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            deleteSheet(idx);
          });
        }
      }

      daysTabsContainer.appendChild(tab);
    });

    updateGrandTotal();
  }

  function syncActiveDayUI() {
    const day = getActiveDay();
    if (!day) return;

    activeDayDateInput.value = day.date || '';
    activeDaySheetNameInput.value = day.sheetName || '';
    dayAdvancesInput.value = day.advances || 0;

    if (editingLogIndex === -1) {
      logDateInput.value = day.date || '';
      const lastLog = (day.legs && day.legs.length > 0) ? day.legs[day.legs.length - 1] : null;
      logCustomerInput.value = (lastLog && lastLog.customer) || state.customerName || '';
    }

    renderLogsTimeline();
    updateDayCalculations();
  }

  function updateDayCalculations() {
    const day = getActiveDay();
    if (!day) return;

    const logs = day.legs || [];
    const subtotal = logs.reduce((sum, l) => sum + (Number(l.amount) || 0), 0);
    const advances = Number(dayAdvancesInput.value) || 0;
    day.advances = advances;
    const net = Math.max(0, subtotal - advances);

    daySubtotalVal.textContent = `₹${subtotal.toLocaleString('en-IN')}`;
    dayReimbursementVal.textContent = `₹${net.toLocaleString('en-IN')}`;
    dayLogsCount.textContent = `${logs.length} ${logs.length === 1 ? 'log' : 'logs'}`;

    if (editingLogIndex === -1) {
      logCounterBadge.textContent = `Log #${logs.length + 1}`;
      logCounterBadge.className = 'badge badge-info';
    }

    saveState();
    updateGrandTotal();
  }

  function updateGrandTotal() {
    let grand = 0;
    state.days.forEach(d => {
      const logs = d.legs || [];
      const sub = logs.reduce((s, l) => s + (Number(l.amount) || 0), 0);
      const adv = Number(d.advances) || 0;
      grand += Math.max(0, sub - adv);
    });
    grandTotalVal.textContent = `₹${grand.toLocaleString('en-IN')}`;
  }

  function deleteSheet(index) {
    if (state.days.length <= 1) {
      const day = state.days[0];
      if (confirm(`This is your only sheet (${day.sheetName || day.date}). Do you want to reset and clear all logs on it?`)) {
        day.legs = [];
        day.advances = 0;
        if (editingLogIndex !== -1) cancelEdit();
        renderDayTabs();
        syncActiveDayUI();
        showToast('✓ Sheet reset to empty');
      }
      return;
    }

    const target = state.days[index];
    const sheetName = target.sheetName || target.date || `Sheet ${index + 1}`;
    const logCount = (target.legs || []).length;

    const confirmMsg = logCount > 0
      ? `Delete sheet "${sheetName}" and its ${logCount} travel ${logCount === 1 ? 'log' : 'logs'}?`
      : `Delete empty sheet "${sheetName}"?`;

    if (confirm(confirmMsg)) {
      if (editingLogIndex !== -1) cancelEdit();

      state.days.splice(index, 1);
      if (state.activeDayIndex >= state.days.length) {
        state.activeDayIndex = state.days.length - 1;
      }

      renderDayTabs();
      syncActiveDayUI();
      showToast(`✓ Sheet "${sheetName}" deleted`);
    }
  }

  function updateModeUI(mode) {
    activeMode = mode;
    modePills.forEach(pill => {
      if (pill.dataset.mode === mode) {
        pill.classList.add('active');
      } else {
        pill.classList.remove('active');
      }
    });

    if (mode === 'bike' || mode === 'car') {
      kmGroup.style.display = 'flex';
      calcBadge.style.display = 'inline-block';
      recalcKmCost();
    } else {
      kmGroup.style.display = 'none';
      calcBadge.style.display = 'none';
    }

    if (mode === 'food') {
      logFromInput.value = 'FOOD -BreakFast,LUNCH,DINNER';
      logToInput.value = 'FOOD Allowances';
      logPurposeInput.value = 'FOOD Allowance';
      logAmountInput.value = '600';
    }
  }

  function recalcKmCost() {
    const km = parseFloat(logKmInput.value);
    if (!isNaN(km) && km > 0) {
      const rate = activeMode === 'bike' ? (parseFloat(state.bikeRate) || 4.0) : (parseFloat(state.carRate) || 10.0);
      const total = Math.round(km * rate);
      logAmountInput.value = total;
      calcPreview.textContent = `${km} km × ₹${rate} = ₹${total}`;
      calcBadge.style.display = 'inline-block';
    } else {
      calcBadge.style.display = 'none';
    }
  }

  const modeIcons = {
    bike: '🏍️',
    auto: '🛺',
    bus: '🚌',
    train: '🚆',
    hamali: '📦',
    food: '🍽️',
    taxi: '🚕',
    car: '🚗',
    lodging: '🏨',
    flight: '✈️',
    other: '🏷️'
  };

  // Close any open 3-dot dropdown menu
  function closeAllMenus() {
    activeOpenMenuIndex = -1;
    document.querySelectorAll('.menu-dropdown').forEach(m => m.remove());
    document.querySelectorAll('.btn-menu.active').forEach(b => b.classList.remove('active'));
  }

  // Render Logs Timeline with Drag & Drop handle + 3-Dot menu
  function renderLogsTimeline() {
    const day = getActiveDay();
    logsTimeline.innerHTML = '';
    closeAllMenus();

    if (!day || !day.legs || day.legs.length === 0) {
      logsTimeline.innerHTML = `
        <div style="text-align: center; padding: 18px 10px; color: var(--text-light); font-size: 0.8rem;">
          No logs added for this day yet.<br>Fill the form above to add your first travel log!
        </div>
      `;
      return;
    }

    day.legs.forEach((log, idx) => {
      const card = document.createElement('div');
      card.className = `leg-card ${idx === editingLogIndex ? 'active-editing' : ''}`;
      card.setAttribute('draggable', 'true');
      card.dataset.index = idx;

      const icon = modeIcons[log.mode] || '🏷️';
      const kmText = log.km ? `<span class="leg-mode-tag">(${log.km} KM)</span>` : '';
      const logDateDisplay = log.date || day.date || '';
      const logCustDisplay = log.customer || state.customerName || '';
      const metaPrefix = [logDateDisplay, logCustDisplay].filter(Boolean).join(' • ');

      card.innerHTML = `
        <div class="drag-handle" title="Drag to reorder" data-index="${idx}">⠿</div>
        <span class="leg-index">${idx + 1}</span>
        <div class="leg-route">
          <div class="leg-route-main">
            <span>${icon}</span>
            <span>${log.from || '---'}</span>
            <span class="route-arrow">➔</span>
            <span>${log.to || '---'}</span>
          </div>
          <div class="leg-purpose">${log.purpose || 'Travel expense'}${metaPrefix ? ` · <span style="color:var(--primary);font-weight:600;">${metaPrefix}</span>` : ''}</div>
        </div>
        <div class="leg-cost-col">
          <span class="leg-amount">₹${Number(log.amount || 0).toLocaleString('en-IN')}</span>
          <span class="leg-mode-tag">${log.mode.toUpperCase()} ${kmText}</span>
        </div>
        <div class="menu-wrap">
          <button type="button" class="btn-menu" title="More options" data-index="${idx}">⋮</button>
        </div>
      `;

      // 3-Dot Menu click handler
      const btnMenu = card.querySelector('.btn-menu');
      btnMenu.addEventListener('click', (e) => {
        e.stopPropagation();
        toggleMenu(idx, btnMenu, card.querySelector('.menu-wrap'));
      });

      // Desktop HTML5 Drag & Drop handlers
      setupDesktopDrag(card, idx);

      // Mobile Touch Drag handlers on the drag handle
      const dragHandle = card.querySelector('.drag-handle');
      setupTouchDrag(dragHandle, card, idx);

      logsTimeline.appendChild(card);
    });
  }

  // Three-dot Menu toggle
  function toggleMenu(index, button, container) {
    if (activeOpenMenuIndex === index) {
      closeAllMenus();
      return;
    }

    closeAllMenus();
    activeOpenMenuIndex = index;
    button.classList.add('active');

    const dropdown = document.createElement('div');
    dropdown.className = 'menu-dropdown';
    dropdown.innerHTML = `
      <button type="button" class="menu-item edit-action">
        <span>✏️</span> Edit Log
      </button>
      <button type="button" class="menu-item danger delete-action">
        <span>🗑️</span> Delete Log
      </button>
    `;

    dropdown.querySelector('.edit-action').addEventListener('click', (e) => {
      e.stopPropagation();
      closeAllMenus();
      startEditingLog(index);
    });

    dropdown.querySelector('.delete-action').addEventListener('click', (e) => {
      e.stopPropagation();
      closeAllMenus();
      deleteLog(index);
    });

    container.appendChild(dropdown);
  }

  // --- Drag and Drop Reordering Implementation ---

  function reorderLogs(fromIndex, toIndex) {
    if (fromIndex === toIndex || fromIndex === null || toIndex === null) return;
    const day = getActiveDay();
    if (!day || !day.legs) return;

    const [movedLog] = day.legs.splice(fromIndex, 1);
    day.legs.splice(toIndex, 0, movedLog);

    // If editing a log, adjust the editingLogIndex to track the moved log
    if (editingLogIndex === fromIndex) {
      editingLogIndex = toIndex;
    } else if (editingLogIndex > fromIndex && editingLogIndex <= toIndex) {
      editingLogIndex--;
    } else if (editingLogIndex < fromIndex && editingLogIndex >= toIndex) {
      editingLogIndex++;
    }

    renderLogsTimeline();
    updateDayCalculations();
    showToast(`✓ Log moved to #${toIndex + 1}`);
  }

  // Desktop Drag & Drop
  function setupDesktopDrag(card, index) {
    card.addEventListener('dragstart', (e) => {
      draggedLogIndex = index;
      card.classList.add('is-dragging');
      e.dataTransfer.effectAllowed = 'move';
      e.dataTransfer.setData('text/plain', index);
      closeAllMenus();
    });

    card.addEventListener('dragover', (e) => {
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      if (draggedLogIndex === null || draggedLogIndex === index) return;

      const rect = card.getBoundingClientRect();
      const mid = rect.top + rect.height / 2;
      if (e.clientY < mid) {
        card.classList.add('drag-over-top');
        card.classList.remove('drag-over-bottom');
      } else {
        card.classList.add('drag-over-bottom');
        card.classList.remove('drag-over-top');
      }
    });

    card.addEventListener('dragleave', () => {
      card.classList.remove('drag-over-top', 'drag-over-bottom');
    });

    card.addEventListener('drop', (e) => {
      e.preventDefault();
      card.classList.remove('drag-over-top', 'drag-over-bottom');
      if (draggedLogIndex === null || draggedLogIndex === index) return;

      const rect = card.getBoundingClientRect();
      const mid = rect.top + rect.height / 2;
      let targetIndex = index;
      if (e.clientY >= mid && draggedLogIndex < index) {
        targetIndex = index;
      } else if (e.clientY < mid && draggedLogIndex > index) {
        targetIndex = index;
      }

      reorderLogs(draggedLogIndex, targetIndex);
      draggedLogIndex = null;
    });

    card.addEventListener('dragend', () => {
      card.classList.remove('is-dragging', 'drag-over-top', 'drag-over-bottom');
      document.querySelectorAll('.leg-card').forEach(c => c.classList.remove('drag-over-top', 'drag-over-bottom', 'is-dragging'));
      draggedLogIndex = null;
    });
  }

  // Mobile Touch Drag on Handle
  function setupTouchDrag(handle, card, index) {
    let currentTargetIndex = null;

    handle.addEventListener('touchstart', (e) => {
      if (e.touches.length !== 1) return;
      touchStartY = e.touches[0].clientY;
      draggedLogIndex = index;
      touchActiveCard = card;
      card.classList.add('is-dragging');
      closeAllMenus();
    }, { passive: true });

    handle.addEventListener('touchmove', (e) => {
      if (draggedLogIndex === null || !touchActiveCard) return;
      const touchY = e.touches[0].clientY;

      // Find the card under current touch position
      const elem = document.elementFromPoint(e.touches[0].clientX, touchY);
      const targetCard = elem ? elem.closest('.leg-card') : null;

      document.querySelectorAll('.leg-card').forEach(c => c.classList.remove('drag-over-top', 'drag-over-bottom'));

      if (targetCard && targetCard !== touchActiveCard) {
        const targetIdx = parseInt(targetCard.dataset.index, 10);
        if (!isNaN(targetIdx)) {
          currentTargetIndex = targetIdx;
          const rect = targetCard.getBoundingClientRect();
          if (touchY < rect.top + rect.height / 2) {
            targetCard.classList.add('drag-over-top');
          } else {
            targetCard.classList.add('drag-over-bottom');
          }
        }
      }
    }, { passive: true });

    handle.addEventListener('touchend', () => {
      if (draggedLogIndex !== null && currentTargetIndex !== null && draggedLogIndex !== currentTargetIndex) {
        reorderLogs(draggedLogIndex, currentTargetIndex);
      }
      document.querySelectorAll('.leg-card').forEach(c => c.classList.remove('drag-over-top', 'drag-over-bottom', 'is-dragging'));
      draggedLogIndex = null;
      currentTargetIndex = null;
      touchActiveCard = null;
    });

    handle.addEventListener('touchcancel', () => {
      document.querySelectorAll('.leg-card').forEach(c => c.classList.remove('drag-over-top', 'drag-over-bottom', 'is-dragging'));
      draggedLogIndex = null;
      currentTargetIndex = null;
      touchActiveCard = null;
    });
  }

  // --- In-Place Edit Flow ---
  function startEditingLog(index) {
    const day = getActiveDay();
    if (!day || !day.legs[index]) return;

    editingLogIndex = index;
    const log = day.legs[index];

    logDateInput.value = log.date || day.date || '';
    logCustomerInput.value = log.customer || state.customerName || '';
    logFromInput.value = log.from || '';
    logToInput.value = log.to || '';
    logPurposeInput.value = log.purpose || '';
    logAmountInput.value = log.amount !== undefined ? log.amount : '';
    logKmInput.value = log.km || '';

    updateModeUI(log.mode || 'bike');
    if (log.km) {
      recalcKmCost();
    }

    entryCard.classList.add('is-editing');
    entryCardTitle.textContent = `Edit Travel Log #${index + 1}`;
    logCounterBadge.textContent = `Editing #${index + 1}`;
    logCounterBadge.className = 'badge badge-warning';

    btnSubmitLog.innerHTML = `<span>💾</span> Save Changes to Log #${index + 1}`;
    btnSubmitLog.className = 'btn btn-success btn-lg';
    btnCancelEdit.classList.remove('hidden');

    renderLogsTimeline();
    entryCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
    showToast(`Editing Log #${index + 1}`);
  }

  function cancelEdit() {
    const day = getActiveDay();
    editingLogIndex = -1;
    entryCard.classList.remove('is-editing');
    entryCardTitle.textContent = 'Add Travel Log';
    btnSubmitLog.innerHTML = '<span>+</span> Add Travel Log';
    btnSubmitLog.className = 'btn btn-primary btn-block btn-lg';
    btnCancelEdit.classList.add('hidden');

    logDateInput.value = (day && day.date) || '';
    logCustomerInput.value = state.customerName || '';
    logFromInput.value = '';
    logToInput.value = '';
    logKmInput.value = '';
    logAmountInput.value = '';
    logPurposeInput.value = '';

    renderLogsTimeline();
    updateDayCalculations();
  }

  function submitLog() {
    const day = getActiveDay();
    if (!day) return;

    const dateVal = logDateInput.value || day.date || '';
    const customerVal = logCustomerInput.value.trim() || state.customerName || '';
    const fromVal = logFromInput.value.trim();
    const toVal = logToInput.value.trim();
    const purposeVal = logPurposeInput.value.trim();
    const amountVal = parseFloat(logAmountInput.value);
    const kmVal = logKmInput.value ? parseFloat(logKmInput.value) : null;

    if (!fromVal && !toVal && isNaN(amountVal)) {
      showToast('⚠️ Please enter travel route or amount');
      return;
    }

    const logData = {
      date: dateVal,
      customer: customerVal,
      from: fromVal,
      to: toVal,
      purpose: purposeVal || `${activeMode.toUpperCase()} Travel`,
      mode: activeMode,
      km: kmVal,
      amount: !isNaN(amountVal) ? amountVal : 0
    };

    if (editingLogIndex >= 0) {
      day.legs[editingLogIndex] = logData;
      showToast(`✓ Log #${editingLogIndex + 1} updated`);
      cancelEdit();
    } else {
      day.legs.push(logData);
      showToast(`✓ Log #${day.legs.length} added`);

      // Keep same date & customer for rapid consecutive entries, chain From <- To
      logDateInput.value = dateVal;
      logCustomerInput.value = customerVal;
      logFromInput.value = toVal;
      logToInput.value = '';
      logKmInput.value = '';
      logAmountInput.value = '';
      logPurposeInput.value = '';
    }

    updateLocationsDataList();
    renderDayTabs();
    renderLogsTimeline();
    updateDayCalculations();
  }

  function deleteLog(index) {
    const day = getActiveDay();
    if (!day) return;

    const targetLog = day.legs[index];
    const desc = targetLog ? `${targetLog.from || 'Origin'} ➔ ${targetLog.to || 'Destination'}` : `Log #${index + 1}`;
    
    if (!confirm(`Delete log #${index + 1} (${desc})?`)) {
      return;
    }

    if (editingLogIndex === index) {
      cancelEdit();
    } else if (editingLogIndex > index) {
      editingLogIndex--;
    }

    day.legs.splice(index, 1);
    renderDayTabs();
    renderLogsTimeline();
    updateDayCalculations();
    showToast('Log removed');
  }

  function addQuickFood() {
    const day = getActiveDay();
    if (!day) return;

    const hasFood = (day.legs || []).some(l => l.mode === 'food');
    if (hasFood) {
      if (!confirm('A food allowance is already added for this day. Add another?')) {
        return;
      }
    }

    day.legs.push({
      date: logDateInput.value || day.date || '',
      customer: logCustomerInput.value.trim() || state.customerName || '',
      from: 'FOOD -BreakFast,LUNCH,DINNER',
      to: 'FOOD Allowances',
      purpose: 'FOOD Allowance',
      mode: 'food',
      km: null,
      amount: 600
    });

    renderDayTabs();
    renderLogsTimeline();
    updateDayCalculations();
    showToast('✓ Added ₹600 Food Allowance');
  }

  function reverseLastTrip() {
    const day = getActiveDay();
    if (!day || !day.legs || day.legs.length === 0) {
      showToast('No previous log to reverse');
      return;
    }

    const last = day.legs[day.legs.length - 1];
    logDateInput.value = last.date || day.date || '';
    logCustomerInput.value = last.customer || state.customerName || '';
    logFromInput.value = last.to;
    logToInput.value = last.from;
    logPurposeInput.value = `Return to ${last.from}`;
    updateModeUI(last.mode);
    if (last.km) {
      logKmInput.value = last.km;
      recalcKmCost();
    } else {
      logAmountInput.value = last.amount;
    }

    showToast('Reversed previous route! Tap Add Travel Log when ready.');
  }

  // --- Excel Preview Modal ---
  function openExcelPreview() {
    closeAllMenus();
    previewSheetSelect.innerHTML = '';
    state.days.forEach((day, idx) => {
      const logs = day.legs || [];
      const opt = document.createElement('option');
      opt.value = idx;
      opt.textContent = `Sheet: ${day.sheetName || day.date} (₹${logs.reduce((s, l) => s + (Number(l.amount) || 0), 0)})`;
      previewSheetSelect.appendChild(opt);
    });

    previewSheetSelect.value = state.activeDayIndex;
    renderExcelPreviewSheet(state.activeDayIndex);
    previewModal.classList.remove('hidden');
  }

  function renderExcelPreviewSheet(dayIdx) {
    const day = state.days[dayIdx];
    if (!day) return;

    let totalSub = 0;
    const logs = day.legs || [];
    const rowsHtml = logs.map((log, i) => {
      const amt = Number(log.amount) || 0;
      totalSub += amt;

      const isBike = log.mode === 'bike';
      const isCar = log.mode === 'car';
      const isBus = log.mode === 'bus';
      const isAuto = log.mode === 'auto';
      const isTrain = log.mode === 'train';
      const isFoodHamali = ['food', 'hamali', 'other', 'others'].includes(log.mode);
      const isLodging = log.mode === 'lodging';
      const isFlight = log.mode === 'flight';
      const isTaxi = log.mode === 'taxi';

      return `
        <tr>
          <td>${i + 1}</td>
          <td>${log.date || day.date}</td>
          <td class="text-left">${log.customer || state.customerName || 'NOVAMESH, COFORGE'}</td>
          <td class="text-left">${log.from || ''}</td>
          <td class="text-left">${log.to || ''}</td>
          <td>${isBike ? 'Bike' : (isCar ? 'Car' : '')}</td>
          <td>${log.km || ''}</td>
          <td class="text-left">${log.purpose || ''}</td>
          <td>${isLodging ? amt : ''}</td>
          <td>${isFlight ? amt : ''}</td>
          <td>${isBus ? amt : ''}</td>
          <td>${isAuto ? amt : ''}</td>
          <td>${isTaxi ? amt : ''}</td>
          <td>${isBike ? amt : ''}</td>
          <td>${isCar ? amt : ''}</td>
          <td>${isTrain ? amt : ''}</td>
          <td colspan="3">${isFoodHamali ? amt : ''}</td>
          <td class="font-mono text-right row-total">${amt}</td>
        </tr>
      `;
    }).join('');

    const advances = Number(day.advances) || 0;
    const net = Math.max(0, totalSub - advances);

    const html = `
      <table class="excel-table">
        <tr>
          <td colspan="5" class="text-left" style="font-size: 1.1rem; font-weight: bold; border: none;">Expense Report</td>
          <td colspan="15" style="border: none;"></td>
        </tr>
        <tr>
          <td colspan="2" class="text-left"><strong>Employee Name:</strong></td>
          <td colspan="3" class="text-left">${state.employeeName}</td>
          <td colspan="15" style="border: none;"></td>
        </tr>
        <tr>
          <td colspan="2" class="text-left"><strong>Reporting Manager:</strong></td>
          <td colspan="3" class="text-left">${state.reportingManager}</td>
          <td colspan="15" style="border: none;"></td>
        </tr>
        <tr>
          <td colspan="2" class="text-left"><strong>Month of Expenses:</strong></td>
          <td colspan="3" class="text-left">${state.monthOfExpenses}</td>
          <td colspan="15" style="border: none;"></td>
        </tr>
        <tr style="height: 10px; border: none;"><td colspan="20" style="border: none;"></td></tr>
        
        <tr class="th-header">
          <th rowspan="2">Sr. No</th>
          <th rowspan="2">DATE</th>
          <th rowspan="2">Customer Name</th>
          <th rowspan="2">From</th>
          <th rowspan="2">To</th>
          <th colspan="2">Total KM For Car/Bike</th>
          <th rowspan="2">Purpose of Travel / Issue Description</th>
          <th rowspan="2">Lodging</th>
          <th colspan="7">Transportation</th>
          <th rowspan="2" colspan="3">Food Allowances / HAMALI</th>
          <th rowspan="2">TOTAL</th>
        </tr>
        <tr class="th-header">
          <th>Car/Bike</th>
          <th>KM</th>
          <th>Flight</th>
          <th>Bus</th>
          <th>Auto</th>
          <th>Taxi</th>
          <th>Bike</th>
          <th>Car</th>
          <th>Train</th>
        </tr>

        ${rowsHtml || '<tr><td colspan="20" style="padding: 16px; color: #888;">No logs in this sheet yet</td></tr>'}

        <tr style="height: 12px; border: none;"><td colspan="20" style="border: none;"></td></tr>
        
        <tr>
          <td colspan="16" style="border: none;"></td>
          <td colspan="3" class="text-left"><strong>SUBTOTAL</strong></td>
          <td class="font-mono text-right row-total"><strong>${totalSub}</strong></td>
        </tr>
        <tr>
          <td colspan="16" style="border: none;"></td>
          <td colspan="3" class="text-left"><strong>ADVANCES</strong></td>
          <td class="font-mono text-right row-total">${advances}</td>
        </tr>
        <tr>
          <td colspan="16" style="border: none;"></td>
          <td colspan="3" class="text-left"><strong>TOTAL REIMBURSEMENT</strong></td>
          <td class="font-mono text-right row-total" style="background: #c6efce; color: #006100; font-size: 0.95rem;"><strong>${net}</strong></td>
        </tr>
        <tr>
          <td colspan="16" style="border: none;"></td>
          <td colspan="4" class="text-left" style="font-size: 0.72rem; font-style: italic;">* Don't forget to attach receipts *</td>
        </tr>
        
        <tr style="height: 20px; border: none;"><td colspan="20" style="border: none;"></td></tr>
        
        <tr>
          <td colspan="6" class="text-left"><strong>Re Checked By:</strong></td>
          <td colspan="4">Date:</td>
          <td colspan="6" class="text-left"><strong>Authorized By:</strong></td>
          <td colspan="4">Date:</td>
        </tr>
        <tr>
          <td colspan="10" class="sign-box" style="height: 50px;">Finance</td>
          <td colspan="10" class="sign-box" style="height: 50px;">For Office Use Only</td>
        </tr>
        <tr>
          <td colspan="10" style="border: none;"></td>
          <td colspan="6" class="text-left"><strong>Final Approval By:</strong></td>
          <td colspan="4">Date:</td>
        </tr>
      </table>
    `;

    excelPreviewTableContainer.innerHTML = html;
  }

  // --- Excel Export ---
  async function exportExcel() {
    showToast('⏳ Generating company voucher Excel...');

    try {
      const response = await fetch('/api/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(state)
      });

      const ct = response.headers.get('content-type') || '';
      if (response.ok && ct.includes('spreadsheetml')) {
        const blob = await response.blob();
        downloadBlob(blob);
        showToast('🎉 Excel downloaded via backend engine!');
        return;
      }
    } catch (e) {
      console.log('Backend export unavailable, using in-browser ExcelJS engine...');
    }

    try {
      if (typeof ExcelJS === 'undefined') {
        throw new Error('ExcelJS library not loaded');
      }
      await generateExcelWithExcelJS();
      showToast('🎉 Excel downloaded successfully!');
    } catch (err) {
      console.error('Export error:', err);
      showToast('❌ Failed to download Excel: ' + err.message);
    }
  }

  async function generateExcelWithExcelJS() {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'CFR Travel Voucher';

    const emp = state.employeeName || 'Sai Krishna Meesala';
    const mgr = state.reportingManager || 'Kedar Narvekar';
    const cust = state.customerName || 'NOVAMESH, COFORGE';
    const monthStr = state.monthOfExpenses || '2026-10-10';

    const parseDateObj = (str) => {
      if (!str) return new Date();
      const parts = String(str).split('-').map(Number);
      if (parts.length === 3) {
        if (parts[0] > 1000) return new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
        return new Date(Date.UTC(parts[2], parts[1] - 1, parts[0]));
      }
      return new Date();
    };

    const monthDt = parseDateObj(monthStr);

    // Try fetching Meganet logo for ExcelJS fallback
    let logoId = null;
    try {
      const logoRes = await fetch('/meganet_logo.png');
      if (logoRes.ok) {
        const logoBuf = await logoRes.arrayBuffer();
        logoId = wb.addImage({ buffer: logoBuf, extension: 'png' });
      }
    } catch (e) {
      console.warn('Logo fetch skipped:', e);
    }

    const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFE598' } };
    const peachFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7CAAC' } };
    const firstTotalFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF4B083' } };

    const thinSide = { style: 'thin', color: { argb: 'FF000000' } };
    const medSide = { style: 'medium', color: { argb: 'FF000000' } };
    const cellBorder = { top: thinSide, left: thinSide, bottom: thinSide, right: thinSide };
    const headerBorder = { top: medSide, left: thinSide, bottom: medSide, right: thinSide };
    const boxBorder = { top: medSide, left: medSide, bottom: medSide, right: medSide };

    const centerAlign = { vertical: 'middle', horizontal: 'center' };
    const centerWrap = { vertical: 'middle', horizontal: 'center', wrapText: true };
    const leftAlign = { vertical: 'middle', horizontal: 'left' };

    state.days.forEach((day, dayIdx) => {
      const sheetTitle = (day.sheetName || day.date || `Day ${dayIdx + 1}`).replace(/[\/\\:?*\[\]]/g, '-').slice(0, 31);
      const ws = wb.addWorksheet(sheetTitle);
      const dayDt = parseDateObj(day.date);

      ws.columns = [
        { key: 'A', width: 3.4 },
        { key: 'B', width: 6.1 },
        { key: 'C', width: 12.1 },
        { key: 'D', width: 21.6 },
        { key: 'E', width: 43.9 },
        { key: 'F', width: 58.9 },
        { key: 'G', width: 12.7 },
        { key: 'H', width: 8.4 },
        { key: 'I', width: 64.1 },
        { key: 'J', width: 9.1 },
        { key: 'K', width: 10 },
        { key: 'L', width: 10 },
        { key: 'M', width: 10 },
        { key: 'N', width: 10 },
        { key: 'O', width: 10 },
        { key: 'P', width: 10 },
        { key: 'Q', width: 18.9 },
        { key: 'R', width: 7.0 },
        { key: 'S', width: 7.0 },
        { key: 'T', width: 7.0 },
        { key: 'U', width: 8.9 }
      ];

      ws.getRow(1).height = 14;
      ws.getRow(2).height = 26;
      ws.getRow(3).height = 21;
      ws.getRow(4).height = 21;
      ws.getRow(5).height = 21;
      ws.getRow(6).height = 14;
      ws.getRow(7).height = 21.75;
      ws.getRow(8).height = 21.75;

      if (logoId !== null) {
        ws.addImage(logoId, {
          tl: { col: 10.6, row: 0.1 },
          ext: { width: 163, height: 103 }
        });
      }

      ws.getCell('C2').value = 'Expense Report';
      ws.getCell('C2').font = { name: 'Trebuchet MS', bold: true, size: 20 };
      ws.getCell('C2').alignment = centerAlign;
      ws.mergeCells('C2:G2');

      ws.getCell('C3').value = 'Employee Name';
      ws.getCell('C3').font = { name: 'Trebuchet MS', bold: true, size: 16 };
      ws.getCell('C3').alignment = centerAlign;
      ws.mergeCells('C3:D3');
      ws.getCell('E3').value = emp;
      ws.getCell('E3').font = { name: 'Trebuchet MS', bold: true, size: 14 };
      ws.getCell('E3').alignment = centerAlign;
      ws.mergeCells('E3:G3');

      ws.getCell('C4').value = 'Reporting Manager';
      ws.getCell('C4').font = { name: 'Trebuchet MS', bold: true, size: 16 };
      ws.getCell('C4').alignment = centerAlign;
      ws.mergeCells('C4:D4');
      ws.getCell('E4').value = mgr;
      ws.getCell('E4').font = { name: 'Trebuchet MS', bold: true, size: 14 };
      ws.getCell('E4').alignment = centerAlign;
      ws.mergeCells('E4:G4');

      ws.getCell('C5').value = 'Month of Expenses';
      ws.getCell('C5').font = { name: 'Trebuchet MS', bold: true, size: 16 };
      ws.getCell('C5').alignment = centerAlign;
      ws.mergeCells('C5:D5');
      ws.getCell('E5').value = monthDt;
      ws.getCell('E5').numFmt = 'mmm-yy';
      ws.getCell('E5').font = { name: 'Trebuchet MS', bold: true, size: 14 };
      ws.getCell('E5').alignment = centerAlign;
      ws.mergeCells('E5:G5');

      const h7 = {
        B: 'Sr. No', C: 'DATE\nDD-MM-YYYY', D: 'Customer Name', E: 'From', F: 'To',
        G: 'Total KM For Car/Bike ', I: 'Purpose of Travel / \nIssue Description',
        J: 'Lodging', K: 'Transportation', R: 'Food Allownaces/others', U: 'TOTAL'
      };
      for (let colCode = 66; colCode <= 85; colCode++) {
        const colLtr = String.fromCharCode(colCode);
        const c7 = ws.getCell(`${colLtr}7`);
        const c8 = ws.getCell(`${colLtr}8`);
        c7.fill = colLtr === 'U' ? peachFill : yellowFill;
        c8.fill = colLtr === 'U' ? peachFill : yellowFill;
        c7.font = { name: 'Trebuchet MS', bold: true, size: 10 };
        c8.font = { name: 'Trebuchet MS', bold: true, size: 10 };
        c7.alignment = centerWrap;
        c8.alignment = centerWrap;
        c7.border = headerBorder;
        c8.border = headerBorder;
      }
      Object.keys(h7).forEach(col => {
        ws.getCell(`${col}7`).value = h7[col];
      });

      const h8 = {
        G: 'Car/Bike', H: 'KM', K: 'Flight', L: 'Bus', M: 'Auto', N: 'Taxi', O: 'Bike', P: 'Car', Q: 'Train'
      };
      Object.keys(h8).forEach(col => {
        ws.getCell(`${col}8`).value = h8[col];
      });

      ['B7:B8', 'C7:C8', 'D7:D8', 'E7:E8', 'F7:F8', 'G7:H7', 'I7:I8', 'J7:J8', 'K7:Q7', 'R7:T8', 'U7:U8'].forEach(m => {
        try { ws.mergeCells(m); } catch (e) {}
      });

      const logs = day.legs || [];
      const totalDataRows = Math.max(11, logs.length);
      let daySubtotal = 0;

      for (let idx = 0; idx < totalDataRows; idx++) {
        const r = 9 + idx;
        ws.getRow(r).height = 25.5;
        ws.mergeCells(`R${r}:T${r}`);

        for (let colCode = 66; colCode <= 85; colCode++) {
          const colLtr = String.fromCharCode(colCode);
          const cell = ws.getCell(`${colLtr}${r}`);
          cell.font = { name: 'Trebuchet MS', size: 10 };
          cell.border = cellBorder;
          cell.alignment = centerAlign;
          if (colLtr === 'U') {
            cell.fill = idx === 0 ? firstTotalFill : peachFill;
            cell.numFmt = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \\-??_);_(@_)';
          } else if (['K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R'].includes(colLtr)) {
            cell.numFmt = '#,##0.00';
          }
        }

        if (idx < logs.length) {
          const log = logs[idx];
          const amt = Number(log.amount) || 0;
          const rowDt = log.date ? parseDateObj(log.date) : dayDt;
          const rowCust = log.customer || cust;
          daySubtotal += amt;

          ws.getCell(`B${r}`).value = idx + 1;
          ws.getCell(`C${r}`).value = rowDt;
          ws.getCell(`C${r}`).numFmt = '[$-409]d/mmm/yy';
          ws.getCell(`D${r}`).value = rowCust;
          ws.getCell(`E${r}`).value = log.from || '';
          ws.getCell(`F${r}`).value = log.to || '';
          ws.getCell(`I${r}`).value = log.purpose || '';

          const mode = (log.mode || '').toLowerCase();
          if (mode === 'bike') {
            ws.getCell(`G${r}`).value = 'Bike';
            if (log.km) ws.getCell(`H${r}`).value = Number(log.km);
            ws.getCell(`O${r}`).value = amt;
          } else if (mode === 'car') {
            ws.getCell(`G${r}`).value = 'Car';
            if (log.km) ws.getCell(`H${r}`).value = Number(log.km);
            ws.getCell(`P${r}`).value = amt;
          } else if (mode === 'bus') {
            ws.getCell(`L${r}`).value = amt;
          } else if (mode === 'auto') {
            ws.getCell(`M${r}`).value = amt;
          } else if (mode === 'train') {
            ws.getCell(`Q${r}`).value = amt;
          } else if (mode === 'flight') {
            ws.getCell(`K${r}`).value = amt;
          } else if (mode === 'taxi') {
            ws.getCell(`N${r}`).value = amt;
          } else if (mode === 'lodging') {
            ws.getCell(`J${r}`).value = amt;
          } else {
            ws.getCell(`R${r}`).value = amt;
          }

          ws.getCell(`U${r}`).value = amt;
        }
      }

      // Spacer row
      const spacerRow = 9 + totalDataRows;
      ws.getRow(spacerRow).height = 25.5;
      for (let colCode = 66; colCode <= 85; colCode++) {
        const colLtr = String.fromCharCode(colCode);
        const cell = ws.getCell(`${colLtr}${spacerRow}`);
        cell.border = cellBorder;
        if (colLtr === 'U') cell.fill = peachFill;
      }

      let currRow = spacerRow + 1;

      const styleSummaryRow = (rowIdx, label, val, isBoldVal = false) => {
        ws.getRow(rowIdx).height = 13.5;
        ws.getCell(`Q${rowIdx}`).value = label;
        ws.getCell(`Q${rowIdx}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
        ws.getCell(`Q${rowIdx}`).alignment = centerAlign;
        ws.mergeCells(`Q${rowIdx}:T${rowIdx}`);
        for (let c = 17; c <= 20; c++) ws.getRow(rowIdx).getCell(c).border = cellBorder;
        const uCell = ws.getCell(`U${rowIdx}`);
        uCell.value = val;
        uCell.font = { name: 'Trebuchet MS', bold: isBoldVal, size: 10 };
        uCell.fill = peachFill;
        uCell.alignment = centerAlign;
        uCell.border = cellBorder;
        uCell.numFmt = '0.00';
      };

      const adv = Number(day.advances) || 0;
      const netClaim = Math.max(0, daySubtotal - adv);

      styleSummaryRow(currRow++, 'SUBTOTAL', daySubtotal, false);
      styleSummaryRow(currRow++, 'ADVANCES', adv, false);
      styleSummaryRow(currRow++, 'TOTAL REIMBURSEMENT', netClaim, true);

      ws.getRow(currRow).height = 13.5;
      ws.getCell(`Q${currRow}`).value = "* Don't forget to attach receipts *";
      ws.getCell(`Q${currRow}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
      ws.getCell(`Q${currRow}`).alignment = centerAlign;
      ws.mergeCells(`Q${currRow}:U${currRow}`);
      currRow += 3;

      ws.getRow(currRow).height = 13.5;
      ws.getCell(`C${currRow}`).value = 'Re Checked By';
      ws.getCell(`C${currRow}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
      ws.mergeCells(`C${currRow}:J${currRow}`);
      ws.getCell(`K${currRow}`).value = 'Date';
      ws.getCell(`K${currRow}`).font = { name: 'Trebuchet MS', size: 10 };
      ws.getCell(`Q${currRow}`).value = 'Authorized By';
      ws.getCell(`Q${currRow}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
      ws.mergeCells(`Q${currRow}:T${currRow}`);
      ws.getCell(`U${currRow}`).value = 'Date';
      ws.getCell(`U${currRow}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
      currRow += 3;

      ws.getRow(currRow).height = 13.5;
      ws.getCell(`C${currRow}`).value = 'Finance';
      ws.getCell(`C${currRow}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
      for (let c = 3; c <= 12; c++) ws.getRow(currRow).getCell(c).fill = yellowFill;
      ws.mergeCells(`C${currRow + 1}:L${currRow + 4}`);
      ws.getCell(`Q${currRow}`).value = 'For Office Use Only ';
      ws.getCell(`Q${currRow}`).font = { name: 'Trebuchet MS', italic: true, size: 10 };
      for (let c = 17; c <= 21; c++) ws.getRow(currRow).getCell(c).fill = yellowFill;
      ws.mergeCells(`Q${currRow + 1}:U${currRow + 4}`);
      currRow += 6;

      ws.getRow(currRow).height = 13.5;
      ws.getCell(`Q${currRow}`).value = 'Final Approval By';
      ws.getCell(`Q${currRow}`).font = { name: 'Trebuchet MS', bold: true, size: 10 };
      ws.mergeCells(`Q${currRow}:T${currRow}`);
      ws.getCell(`U${currRow}`).value = 'Date';
      ws.getCell(`U${currRow}`).font = { name: 'Trebuchet MS', size: 10 };
      currRow += 3;

      ws.getRow(currRow).height = 13.5;
      ws.getCell(`Q${currRow}`).value = 'For Office Use Only ';
      ws.getCell(`Q${currRow}`).font = { name: 'Trebuchet MS', italic: true, size: 10 };
      for (let c = 17; c <= 20; c++) ws.getRow(currRow).getCell(c).fill = yellowFill;
    });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    downloadBlob(blob);
  }

  function downloadBlob(blob) {
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const emp = (state.employeeName || 'Employee').replace(/\s+/g, '_');
    const month = (state.monthOfExpenses || 'Expenses').replace(/-/g, '_');
    a.download = `Travel_Voucher_${emp}_${month}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    window.URL.revokeObjectURL(url);
  }

  // --- Sample Data Loader ---
  async function loadSampleData() {
    if (!confirm('Load reference sample data from October 9 & 10? This will replace current draft.')) {
      return;
    }

    try {
      showToast('Loading sample data...');
      const res = await fetch('/api/sample');
      let sample;
      if (res.ok) {
        sample = await res.json();
      } else {
        sample = {
          employeeName: 'Sai Krishna Meesala',
          reportingManager: 'Kedar Narvekar',
          customerName: 'NOVAMESH, COFORGE',
          monthOfExpenses: '2026-10-10',
          bikeRate: 4.0,
          carRate: 10.0,
          days: [
            {
              date: '2026-10-09',
              sheetName: '09-10-2026',
              advances: 0,
              legs: [
                { from: 'Machavaram', to: 'Kasukarru', purpose: 'to Collect material From HUB', mode: 'bike', km: 10, amount: 40 },
                { from: 'kasukarru', to: 'Machavaram (home)', purpose: 'after maeterial collect to home and check contents', mode: 'bike', km: 10, amount: 40 },
                { from: 'Machavaram (home)', to: 'Ponnur', purpose: 'going to guntur with material Box Chassis', mode: 'bike', km: 8, amount: 32 },
                { from: 'Ponnur bus station', to: 'Guntur Bus Station', purpose: 'going to guntur from ponnur with material Box Chassis', mode: 'bus', km: null, amount: 30 },
                { from: 'Guntur Bus Station', to: 'Tobacco Board HeadQuarters ( APF Ongole-20)', purpose: 'going to guntur Tobacco Board head Office with material Box Chassis', mode: 'auto', km: null, amount: 100 },
                { from: 'Tobacco Board HeadQuarters ( APF Ongole-20)', to: 'Guntur Bus Station', purpose: 'Chassis replacement complete going to Guntur Bus station', mode: 'auto', km: null, amount: 130 },
                { from: 'Guntur Bus Station', to: 'Ponnur bus station', purpose: 'Going to hometown bus', mode: 'bus', km: null, amount: 30 },
                { from: 'Ponnur bus station', to: 'Machavaram', purpose: 'Going to home by auto', mode: 'auto', km: null, amount: 80 },
                { from: 'FOOD -BreakFast,LUNCH,DINNER', to: 'FOOD Allowances', purpose: 'FOOD Allowance', mode: 'food', km: null, amount: 600 }
              ]
            },
            {
              date: '2026-10-10',
              sheetName: '10-10-2026',
              advances: 0,
              legs: [
                { from: 'Machavaram Railway Station', to: 'Vijayawada Railway Station', purpose: 'Went to Collect material From HUB', mode: 'train', km: null, amount: 20 },
                { from: 'Vijayawada Railway Station Hamali pickup Package', to: 'Shimpment package to Vijayawada Railway Station SouthGate Exit', purpose: 'after maeterial collect to home and check contents', mode: 'hamali', km: null, amount: 150 },
                { from: 'Vijayawada Railway Station', to: 'Vijayawada BUS Station', purpose: 'going to Vijayawada with material Box Chassis', mode: 'auto', km: null, amount: 250 },
                { from: 'Vijayawada BUS Station Entrance gate Hamali', to: 'Vijayawada BUS Station PLATFORM 15 (JangareddyGudem Bus arrival Point)', purpose: 'Going to Vijayawada bus station with material Box Chassis', mode: 'hamali', km: null, amount: 100 },
                { from: 'Vijayawada BUS Station', to: 'JangareddyGudem Bus Station', purpose: 'Going to jangareddyGudem bus station with material Box Chassis', mode: 'bus', km: null, amount: 200 },
                { from: 'JangareddyGudem Bus Station', to: 'JangareddyGudem Tobacco Board ( APF JangareddyGudem -32)', purpose: 'way to Tobacco board in auto', mode: 'auto', km: null, amount: 150 },
                { from: 'JangareddyGudem Tobacco Board', to: 'JangareddyGudem Bus Station', purpose: 'Return To Bus station after work Finish', mode: 'auto', km: null, amount: 150 },
                { from: 'JangareddyGudem Bus Station', to: 'Vijayawada BUS Station', purpose: 'back Vijayawada BUS Station', mode: 'bus', km: null, amount: 200 },
                { from: 'Vijayawada BUS Station', to: 'Appikatla Bus Station', purpose: 'back Appikatla Bus Station', mode: 'bus', km: null, amount: 135 },
                { from: 'Appikatla Bus Station', to: 'Mulukuduru X road', purpose: 'Mulukuduru X roads (Cash Payment)', mode: 'auto', km: null, amount: 200 },
                { from: 'Mulukuduru X road', to: 'Machavaram (Home)', purpose: 'reached Home (Cash Payment)', mode: 'auto', km: null, amount: 150 },
                { from: 'FOOD -BreakFast,LUNCH,DINNER', to: 'FOOD Allowances', purpose: 'Food Allowances', mode: 'food', km: null, amount: 600 }
              ]
            }
          ]
        };
      }

      state = { ...state, ...sample, activeDayIndex: 0 };
      saveState();
      syncProfileUI();
      updateLocationsDataList();
      renderDayTabs();
      syncActiveDayUI();
      showToast('✓ Sample data loaded (2 days, 21 logs)');
    } catch (e) {
      console.error(e);
      showToast('Could not load sample data');
    }
  }

  function attachEventListeners() {
    [empNameInput, mgrNameInput, custNameInput, monthInput, bikeRateInput, carRateInput].forEach(inp => {
      inp.addEventListener('input', () => {
        state.employeeName = empNameInput.value;
        state.reportingManager = mgrNameInput.value;
        state.customerName = custNameInput.value;
        state.monthOfExpenses = monthInput.value;
        state.bikeRate = parseFloat(bikeRateInput.value) || 4.0;
        state.carRate = parseFloat(carRateInput.value) || 10.0;
        profileDisplayName.textContent = state.employeeName || 'Tap to set Employee Profile';
        profileDisplaySub.textContent = `${state.customerName || 'NOVAMESH'} • ₹${state.bikeRate || 4}/km Bike`;
        saveState();
        if (activeMode === 'bike' || activeMode === 'car') {
          recalcKmCost();
        }
      });
    });

    profileHeaderClick.addEventListener('click', () => {
      profileCard.classList.toggle('collapsed');
    });

    modePills.forEach(pill => {
      pill.addEventListener('click', () => {
        updateModeUI(pill.dataset.mode);
      });
    });

    logKmInput.addEventListener('input', recalcKmCost);

    btnSwapLocations.addEventListener('click', () => {
      const tmp = logFromInput.value;
      logFromInput.value = logToInput.value;
      logToInput.value = tmp;
    });

    purposeChips.forEach(chip => {
      chip.addEventListener('click', () => {
        logPurposeInput.value = chip.textContent;
      });
    });

    btnSubmitLog.addEventListener('click', submitLog);
    btnCancelEdit.addEventListener('click', cancelEdit);

    btnQuickFood.addEventListener('click', addQuickFood);
    btnReverseTrip.addEventListener('click', reverseLastTrip);

    activeDayDateInput.addEventListener('change', () => {
      const day = getActiveDay();
      if (!day) return;
      day.date = activeDayDateInput.value;
      if (editingLogIndex === -1) {
        logDateInput.value = day.date;
      }
      // Only auto-update sheetName if it's empty or follows default DD-MM-YYYY format
      if (day.date.includes('-') && (!day.sheetName || /^\d{2}-\d{2}-\d{4}$/.test(day.sheetName))) {
        const parts = day.date.split('-');
        day.sheetName = `${parts[2]}-${parts[1]}-${parts[0]}`;
        activeDaySheetNameInput.value = day.sheetName;
      }
      renderDayTabs();
      saveState();
    });

    activeDaySheetNameInput.addEventListener('input', () => {
      const day = getActiveDay();
      if (!day) return;
      day.sheetName = activeDaySheetNameInput.value;
      renderDayTabs();
      saveState();
    });

    dayAdvancesInput.addEventListener('input', updateDayCalculations);

    btnAddDay.addEventListener('click', () => {
      const today = new Date();
      const dateStr = today.toISOString().split('T')[0];
      const parts = dateStr.split('-');
      const sheetStr = `${parts[2]}-${parts[1]}-${parts[0]}`;

      state.days.push({
        date: dateStr,
        sheetName: sheetStr,
        advances: 0,
        legs: []
      });
      state.activeDayIndex = state.days.length - 1;
      renderDayTabs();
      syncActiveDayUI();
      showToast('✓ New sheet added');
    });

    btnDeleteDay.addEventListener('click', () => {
      deleteSheet(state.activeDayIndex);
    });

    btnLoadSample.addEventListener('click', loadSampleData);
    btnExportExcel.addEventListener('click', exportExcel);
    btnModalExport.addEventListener('click', exportExcel);

    btnPreviewToggle.addEventListener('click', openExcelPreview);
    btnCloseModal.addEventListener('click', () => {
      previewModal.classList.add('hidden');
    });

    previewModal.addEventListener('click', (e) => {
      if (e.target === previewModal) {
        previewModal.classList.add('hidden');
      }
    });

    previewSheetSelect.addEventListener('change', () => {
      renderExcelPreviewSheet(parseInt(previewSheetSelect.value, 10));
    });

    // Close any open 3-dot menu when tapping anywhere else on the document
    document.addEventListener('click', (e) => {
      if (!e.target.closest('.menu-wrap')) {
        closeAllMenus();
      }
    });
  }

  document.addEventListener('DOMContentLoaded', init);
})();
