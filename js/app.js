/**
 * HomeStock — Main Application Controller
 * Unified shared household inventory, live shopping mode, quick add, & 2-way Google Drive sync.
 */

import {
  OPEN_STATUS_OPTIONS,
  getCategoryIcon
} from './defaultCatalog.js';
import {
  store,
  computeStockStatus,
  needsShopping,
  suggestedBuyQty,
  isExpiringSoon,
  roundQty
} from './store.js';
import {
  syncEngine,
  formatSyncTimestamp,
  isValidAppsScriptUrl
} from './sync.js';
import {
  exportToExcelFile,
  parseImportedSpreadsheet
} from './excel.js';
import { barcodeScanner } from './scanner.js';

const uiState = {
  activeView: 'inventory', // 'inventory' | 'shop' | 'activity' | 'settings'
  searchQuery: '',
  statusFilter: 'ALL',     // 'ALL' | 'NEED_BUY' | 'OUT' | 'LOW' | 'OK' | 'EXPIRING'
  categoryFilter: 'ALL',
  locationFilter: 'ALL',
  sortBy: 'URGENCY',       // 'URGENCY' | 'NAME' | 'LOCATION' | 'RECENT'
  shopGroupBy: 'STORE',    // 'STORE' | 'CATEGORY'
  scannerTargetInput: null
};

let toastTimer = null;
let syncTicker = null;

function initApp() {
  applySavedThemeUI();
  handleDeepLinkHash();
  bindGlobalControls();

  store.subscribe(() => {
    renderHeaderSyncStatus();
    renderKpiStrip();
    renderActiveView();
  });

  syncEngine.init();
  renderHeaderSyncStatus();
  renderKpiStrip();
  renderActiveView();

  if (syncEngine.pairedFromLink) {
    showToast('Connected to shared Google Drive inventory!');
  }

  // Refresh relative "Synced Xs ago" label every 15s
  syncTicker = window.setInterval(renderHeaderSyncStatus, 15000);

  // Register offline-capable PWA service worker
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./service-worker.js').catch(() => {});
  }
}

function handleDeepLinkHash() {
  const h = window.location.hash.replace('#', '').toLowerCase();
  if (h === 'shop') {
    uiState.activeView = 'shop';
  } else if (h === 'activity') {
    uiState.activeView = 'activity';
  } else if (h === 'settings' || h === 'settings-dark') {
    uiState.activeView = 'settings';
    if (h === 'settings-dark') {
      document.documentElement.setAttribute('data-theme', 'dark');
      applySavedThemeUI();
    }
  } else if (h === 'low') {
    uiState.activeView = 'inventory';
    uiState.statusFilter = 'NEED_BUY';
  } else if (h === 'add') {
    window.setTimeout(() => openItemModal(), 100);
  }
  document.querySelectorAll('[data-view]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-view') === uiState.activeView);
  });
}

function applySavedThemeUI() {
  const current = document.documentElement.getAttribute('data-theme') || 'light';
  const iconEl = document.getElementById('themeToggleIcon');
  const metaTheme = document.getElementById('metaThemeColor');
  if (iconEl) iconEl.textContent = current === 'dark' ? '☀️' : '🌙';
  if (metaTheme) metaTheme.setAttribute('content', current === 'dark' ? '#090e1a' : '#0d9488');
}

function toggleTheme() {
  const cur = document.documentElement.getAttribute('data-theme') || 'light';
  const next = cur === 'dark' ? 'light' : 'dark';
  document.documentElement.setAttribute('data-theme', next);
  localStorage.setItem('homestock_theme', next);
  applySavedThemeUI();
}

function switchView(viewName) {
  uiState.activeView = viewName;
  syncEngine.setShoppingMode(viewName === 'shop');

  document.querySelectorAll('[data-view]').forEach((btn) => {
    btn.classList.toggle('active', btn.getAttribute('data-view') === viewName);
  });

  renderKpiStrip();
  renderActiveView();
}

function bindGlobalControls() {
  document.getElementById('themeToggleBtn')?.addEventListener('click', toggleTheme);

  document.getElementById('headerSyncBtn')?.addEventListener('click', async () => {
    if (!store.state.sync.scriptUrl) {
      switchView('settings');
      return;
    }
    showToast('Syncing with Google Drive...');
    const res = await syncEngine.syncNow({ forceFullPull: true });
    if (res.ok) {
      showToast('Synced with Google Drive spreadsheet');
    } else {
      showToast('Sync could not reach Drive — changes saved locally');
    }
  });

  const searchInput = document.getElementById('globalSearchInput');
  const clearBtn = document.getElementById('clearSearchBtn');
  searchInput?.addEventListener('input', (e) => {
    uiState.searchQuery = e.target.value || '';
    clearBtn?.classList.toggle('hidden', !uiState.searchQuery);
    if (uiState.activeView !== 'inventory' && uiState.searchQuery.trim()) {
      switchView('inventory');
    } else {
      renderActiveView();
    }
  });

  clearBtn?.addEventListener('click', () => {
    uiState.searchQuery = '';
    if (searchInput) searchInput.value = '';
    clearBtn.classList.add('hidden');
    renderActiveView();
  });

  document.querySelectorAll('[data-view]').forEach((btn) => {
    btn.addEventListener('click', () => switchView(btn.getAttribute('data-view')));
  });

  document.getElementById('mobileAddItemBtn')?.addEventListener('click', () => openItemModal());
  document.getElementById('desktopAddItemBtn')?.addEventListener('click', () => openItemModal());

  // Undo toast
  document.getElementById('toastUndoBtn')?.addEventListener('click', () => {
    const reverted = store.undoLast();
    if (reverted) {
      showToast(`Undid ${reverted}`, false);
    }
  });

  // Add/Edit Item Modal listeners
  document.getElementById('closeItemModalBtn')?.addEventListener('click', closeItemModal);
  document.getElementById('cancelItemModalBtn')?.addEventListener('click', closeItemModal);
  document.getElementById('itemModalOverlay')?.addEventListener('click', (e) => {
    if (e.target.id === 'itemModalOverlay') closeItemModal();
  });

  document.getElementById('formItemCategory')?.addEventListener('change', (e) => {
    const iconField = document.getElementById('formItemIcon');
    const idField = document.getElementById('formItemId');
    if (!idField.value && iconField) {
      iconField.value = getCategoryIcon(e.target.value);
    }
  });

  // Inline "+ New" Category / Location / Unit / Store buttons inside Item Form
  document.querySelectorAll('[data-add-meta]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const key = btn.getAttribute('data-add-meta');
      const labels = {
        categories: 'New Category (e.g. Pet Supplies, Baby Care, Garden)',
        locations: 'New Room / Storage Location (e.g. Garage Freezer, Upstairs Linen)',
        units: 'New Unit (e.g. capsules, pouches, sachets, kg)',
        stores: 'New Store (e.g. IGA, Petbarn, Kmart, Big W)'
      };
      const val = window.prompt(`Enter ${labels[key] || 'new option'}:`);
      if (val && val.trim()) {
        store.addMetaOption(key, val.trim());
        populateItemFormSelects();
        const targetSelectMap = {
          categories: 'formItemCategory',
          locations: 'formItemLocation',
          units: 'formItemUnit',
          stores: 'formItemStore'
        };
        const sel = document.getElementById(targetSelectMap[key]);
        if (sel) sel.value = val.trim();
      }
    });
  });

  document.getElementById('itemForm')?.addEventListener('submit', handleItemFormSubmit);

  document.getElementById('deleteItemBtn')?.addEventListener('click', () => {
    const id = document.getElementById('formItemId').value;
    if (!id) return;
    const item = store.state.items.find((i) => i.id === id);
    if (item && window.confirm(`Remove "${item.name}" from household inventory?`)) {
      store.deleteItem(id);
      closeItemModal();
      showToast(`Deleted "${item.name}"`, true);
    }
  });

  // Barcode Scanner controls
  document.getElementById('openScannerBtn')?.addEventListener('click', () => openScannerModal(false));
  document.getElementById('scanIntoFormBtn')?.addEventListener('click', () => openScannerModal(true));
  document.getElementById('closeScannerModalBtn')?.addEventListener('click', closeScannerModal);
  document.getElementById('scannerModalOverlay')?.addEventListener('click', (e) => {
    if (e.target.id === 'scannerModalOverlay') closeScannerModal();
  });
  document.getElementById('lookupBarcodeBtn')?.addEventListener('click', () => {
    const code = document.getElementById('manualBarcodeInput')?.value.trim();
    if (code) handleBarcodeDetected(code);
  });
}

/* ==========================================================================
   Header Sync Status & KPI Strip
   ========================================================================== */

function renderHeaderSyncStatus() {
  const { sync, outbox } = store.state;
  const dot = document.getElementById('headerSyncDot');
  const txt = document.getElementById('headerSyncText');
  const sub = document.getElementById('headerSheetSubtitle');

  if (!dot || !txt) return;
  dot.className = 'sync-dot';

  if (!sync.scriptUrl) {
    txt.textContent = 'Connect Drive';
    if (sub) sub.textContent = 'Local Mode • Tap Connect Drive';
    return;
  }

  if (sync.status === 'syncing') {
    dot.classList.add('syncing');
    txt.textContent = 'Syncing...';
  } else if (!navigator.onLine || sync.status === 'offline') {
    dot.classList.add('offline');
    txt.textContent = outbox.length ? `Offline (${outbox.length})` : 'Offline';
  } else if (sync.status === 'error') {
    dot.classList.add('error');
    txt.textContent = outbox.length ? `Queued (${outbox.length})` : 'Retry Sync';
  } else if (outbox.length > 0) {
    dot.classList.add('pending');
    txt.textContent = `Saving (${outbox.length})...`;
  } else {
    dot.classList.add('synced');
    txt.textContent = sync.lastSyncedAt ? `Synced ${formatSyncTimestamp(sync.lastSyncedAt)}` : 'Drive Ready';
  }

  if (sub) {
    sub.textContent = sync.sheetName
      ? `☁️ ${sync.sheetName}`
      : '☁️ Google Drive Connected';
  }
}

function renderKpiStrip() {
  const items = store.state.items;
  let outCount = 0;
  let lowCount = 0;
  let okCount = 0;
  let shopCount = 0;

  for (const it of items) {
    const st = computeStockStatus(it);
    if (st === 'OUT') outCount++;
    else if (st === 'LOW') lowCount++;
    else okCount++;
    if (needsShopping(it)) shopCount++;
  }

  const mobBadge = document.getElementById('mobileShopBadge');
  const deskBadge = document.getElementById('desktopShopBadge');
  if (mobBadge) {
    mobBadge.textContent = String(shopCount);
    mobBadge.classList.toggle('hidden', shopCount === 0);
  }
  if (deskBadge) {
    deskBadge.textContent = String(shopCount);
  }

  const strip = document.getElementById('kpiStrip');
  if (!strip) return;

  strip.innerHTML = `
    <div class="kpi-card kpi-out ${uiState.activeView === 'inventory' && uiState.statusFilter === 'OUT' ? 'active-kpi' : ''}" data-kpi="OUT">
      <div class="kpi-num">${outCount}</div>
      <div class="kpi-label">Out of Stock</div>
    </div>
    <div class="kpi-card kpi-low ${uiState.activeView === 'inventory' && uiState.statusFilter === 'LOW' ? 'active-kpi' : ''}" data-kpi="LOW">
      <div class="kpi-num">${lowCount}</div>
      <div class="kpi-label">Running Low</div>
    </div>
    <div class="kpi-card kpi-shop ${uiState.activeView === 'shop' ? 'active-kpi' : ''}" data-kpi="SHOP">
      <div class="kpi-num">${shopCount}</div>
      <div class="kpi-label">To Buy</div>
    </div>
    <div class="kpi-card kpi-ok ${uiState.activeView === 'inventory' && uiState.statusFilter === 'OK' ? 'active-kpi' : ''}" data-kpi="OK">
      <div class="kpi-num">${okCount}</div>
      <div class="kpi-label">Well Stocked</div>
    </div>
  `;

  strip.querySelectorAll('[data-kpi]').forEach((card) => {
    card.addEventListener('click', () => {
      const kpi = card.getAttribute('data-kpi');
      if (kpi === 'SHOP') {
        switchView('shop');
        return;
      }
      uiState.activeView = 'inventory';
      uiState.statusFilter = uiState.statusFilter === kpi ? 'ALL' : kpi;
      switchView('inventory');
    });
  });
}

/* ==========================================================================
   View Router
   ========================================================================== */

function renderActiveView() {
  const container = document.getElementById('viewContainer');
  if (!container) return;

  if (uiState.activeView === 'inventory') {
    renderInventoryView(container);
  } else if (uiState.activeView === 'shop') {
    renderShopView(container);
  } else if (uiState.activeView === 'activity') {
    renderActivityView(container);
  } else if (uiState.activeView === 'settings') {
    renderSettingsView(container);
  }
}

/* ==========================================================================
   1. Inventory View
   ========================================================================== */

function renderInventoryView(container) {
  const { items, meta } = store.state;
  const q = uiState.searchQuery.trim().toLowerCase();

  // Filter items
  const filtered = items.filter((it) => {
    if (q) {
      const hay = `${it.name} ${it.category} ${it.location} ${it.store} ${it.notes} ${it.barcode}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    const st = computeStockStatus(it);
    if (uiState.statusFilter === 'NEED_BUY' && st === 'OK' && !it.pinnedToShop) return false;
    if (uiState.statusFilter === 'OUT' && st !== 'OUT') return false;
    if (uiState.statusFilter === 'LOW' && st !== 'LOW') return false;
    if (uiState.statusFilter === 'OK' && st !== 'OK') return false;
    if (uiState.statusFilter === 'EXPIRING') {
      const exp = isExpiringSoon(it.expiryDate, 45);
      if (!exp || exp.state === 'ok') return false;
    }
    if (uiState.categoryFilter !== 'ALL' && it.category !== uiState.categoryFilter) return false;
    if (uiState.locationFilter !== 'ALL' && it.location !== uiState.locationFilter) return false;
    return true;
  });

  // Sort items
  const statusRank = { OUT: 0, LOW: 1, OK: 2 };
  filtered.sort((a, b) => {
    if (uiState.sortBy === 'NAME') return a.name.localeCompare(b.name);
    if (uiState.sortBy === 'LOCATION') return a.location.localeCompare(b.location) || a.name.localeCompare(b.name);
    if (uiState.sortBy === 'RECENT') return String(b.updatedAt).localeCompare(String(a.updatedAt));
    // Default: URGENCY
    const diff = statusRank[computeStockStatus(a)] - statusRank[computeStockStatus(b)];
    if (diff !== 0) return diff;
    return a.name.localeCompare(b.name);
  });

  const exactMatchExists = q && items.some((i) => i.name.toLowerCase() === q);

  const statusChips = [
    { id: 'ALL', label: `All (${items.length})` },
    { id: 'NEED_BUY', label: '⚠️ Need Restock' },
    { id: 'OUT', label: '🔴 Out' },
    { id: 'LOW', label: '🟠 Running Low' },
    { id: 'OK', label: '🟢 Stocked' },
    { id: 'EXPIRING', label: '⏰ Replace Soon' }
  ];

  container.innerHTML = `
    <div class="filters-panel">
      <div class="chips-scroll">
        ${statusChips
          .map(
            (c) =>
              `<button type="button" class="filter-chip ${uiState.statusFilter === c.id ? 'active' : ''}" data-status-chip="${c.id}">${escapeHtml(c.label)}</button>`
          )
          .join('')}
      </div>

      <div class="chips-scroll">
        <button type="button" class="filter-chip ${uiState.categoryFilter === 'ALL' ? 'active' : ''}" data-cat-chip="ALL">All Categories</button>
        ${meta.categories
          .map(
            (cat) =>
              `<button type="button" class="filter-chip ${uiState.categoryFilter === cat ? 'active' : ''}" data-cat-chip="${escapeHtml(cat)}">${getCategoryIcon(cat)} ${escapeHtml(cat)}</button>`
          )
          .join('')}
      </div>

      <div class="subfilter-bar">
        <select id="locationFilterSelect" class="compact-select" aria-label="Filter by Storage Location">
          <option value="ALL">📍 All Rooms / Storage Spots</option>
          ${meta.locations
            .map(
              (loc) =>
                `<option value="${escapeHtml(loc)}" ${uiState.locationFilter === loc ? 'selected' : ''}>📍 ${escapeHtml(loc)}</option>`
            )
            .join('')}
        </select>

        <select id="sortFilterSelect" class="compact-select" aria-label="Sort inventory">
          <option value="URGENCY" ${uiState.sortBy === 'URGENCY' ? 'selected' : ''}>Sort: Low & Out First</option>
          <option value="NAME" ${uiState.sortBy === 'NAME' ? 'selected' : ''}>Sort: Name (A–Z)</option>
          <option value="LOCATION" ${uiState.sortBy === 'LOCATION' ? 'selected' : ''}>Sort: By Room</option>
          <option value="RECENT" ${uiState.sortBy === 'RECENT' ? 'selected' : ''}>Sort: Recently Updated</option>
        </select>
      </div>
    </div>

    ${
      q && !exactMatchExists
        ? `<div class="panel-card" style="margin-bottom:10px; display:flex; align-items:center; justify-content:space-between; gap:10px; padding:11px 14px;">
             <div style="font-size:0.84rem;">
               <strong>Missing "${escapeHtml(uiState.searchQuery.trim())}"?</strong>
               <div style="color:var(--text-muted); font-size:0.75rem;">Add it once and sync it straight to your Google Drive sheet.</div>
             </div>
             <button type="button" class="btn-primary btn-sm" id="quickAddFromSearchBtn">＋ Add Item</button>
           </div>`
        : ''
    }

    ${
      filtered.length === 0
        ? `<div class="empty-state-card">
             <div style="font-size:2rem;">📦</div>
             <h3>No matching supplies found</h3>
             <p>${q ? `Nothing matched "${escapeHtml(uiState.searchQuery)}". Add it to your household inventory in one tap!` : 'No supplies match the active filter.'}</p>
             <div class="btn-row" style="justify-content:center;">
               ${
                 uiState.statusFilter !== 'ALL' || uiState.categoryFilter !== 'ALL' || uiState.locationFilter !== 'ALL'
                   ? `<button type="button" class="btn-secondary" id="resetFiltersBtn">Reset Filters</button>`
                   : ''
               }
               <button type="button" class="btn-primary" id="emptyAddBtn">＋ Add "${escapeHtml(uiState.searchQuery.trim() || 'New Supply')}"</button>
             </div>
           </div>`
        : `<div class="items-grid">
             ${filtered.map(renderSupplyCardHtml).join('')}
           </div>`
    }
  `;

  // Wire filter events
  container.querySelectorAll('[data-status-chip]').forEach((btn) => {
    btn.addEventListener('click', () => {
      uiState.statusFilter = btn.getAttribute('data-status-chip');
      renderKpiStrip();
      renderInventoryView(container);
    });
  });

  container.querySelectorAll('[data-cat-chip]').forEach((btn) => {
    btn.addEventListener('click', () => {
      uiState.categoryFilter = btn.getAttribute('data-cat-chip');
      renderInventoryView(container);
    });
  });

  container.querySelector('#locationFilterSelect')?.addEventListener('change', (e) => {
    uiState.locationFilter = e.target.value;
    renderInventoryView(container);
  });

  container.querySelector('#sortFilterSelect')?.addEventListener('change', (e) => {
    uiState.sortBy = e.target.value;
    renderInventoryView(container);
  });

  container.querySelector('#resetFiltersBtn')?.addEventListener('click', () => {
    uiState.statusFilter = 'ALL';
    uiState.categoryFilter = 'ALL';
    uiState.locationFilter = 'ALL';
    renderKpiStrip();
    renderInventoryView(container);
  });

  container.querySelector('#quickAddFromSearchBtn')?.addEventListener('click', () => {
    openItemModal(null, { name: capitalizeWords(uiState.searchQuery.trim()) });
  });

  container.querySelector('#emptyAddBtn')?.addEventListener('click', () => {
    openItemModal(null, { name: capitalizeWords(uiState.searchQuery.trim()) });
  });

  // Wire supply card action buttons
  container.querySelectorAll('[data-step-id]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-step-id');
      const delta = Number(btn.getAttribute('data-delta'));
      const updated = store.adjustQty(id, delta);
      if (updated) {
        showToast(`${updated.name}: ${updated.qty} ${updated.unit}`, true);
      }
    });
  });

  container.querySelectorAll('[data-exact-id]').forEach((el) => {
    el.addEventListener('click', () => {
      const id = el.getAttribute('data-exact-id');
      const item = store.state.items.find((i) => i.id === id);
      if (!item) return;
      const val = window.prompt(`Set exact quantity for "${item.name}" (${item.unit}):`, String(item.qty));
      if (val !== null && val.trim() !== '' && !Number.isNaN(Number(val))) {
        const updated = store.setExactQty(id, Number(val));
        if (updated) showToast(`${updated.name} set to ${updated.qty} ${updated.unit}`, true);
      }
    });
  });

  container.querySelectorAll('[data-cycle-open]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-cycle-open');
      const item = store.state.items.find((i) => i.id === id);
      if (!item) return;
      const order = ['sealed', 'full', 'half', 'low'];
      const nextIdx = (order.indexOf(item.openStatus) + 1) % order.length;
      const updated = store.setOpenStatus(id, order[nextIdx]);
      if (updated) {
        const opt = OPEN_STATUS_OPTIONS.find((o) => o.value === updated.openStatus);
        showToast(`${updated.name}: ${opt?.label || updated.openStatus}`);
      }
    });
  });

  container.querySelectorAll('[data-pin-id]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-pin-id');
      const updated = store.toggleShopPin(id);
      if (updated) {
        showToast(
          updated.pinnedToShop
            ? `Pinned "${updated.name}" to Shopping List`
            : `Unpinned "${updated.name}" from Shopping List`
        );
      }
    });
  });

  container.querySelectorAll('[data-edit-id]').forEach((btn) => {
    btn.addEventListener('click', () => {
      openItemModal(btn.getAttribute('data-edit-id'));
    });
  });
}

function renderSupplyCardHtml(item) {
  const status = computeStockStatus(item);
  const statusLabel = status === 'OUT' ? 'Out of Stock' : status === 'LOW' ? 'Running Low' : 'Stocked';
  const openMeta = OPEN_STATUS_OPTIONS.find((o) => o.value === item.openStatus) || OPEN_STATUS_OPTIONS[0];
  const exp = isExpiringSoon(item.expiryDate, 30);

  return `
    <article class="supply-card status-${status}">
      <div class="card-top-row">
        <div class="card-title-group">
          <div class="item-emoji" aria-hidden="true">${escapeHtml(item.icon || '📦')}</div>
          <div class="item-heading-wrap">
            <div class="item-name-row">
              <h3 class="item-name">${escapeHtml(item.name)}</h3>
              <span class="status-badge ${status}">${statusLabel}</span>
            </div>
            <div class="item-meta-pills">
              <span class="meta-tag">📍 ${escapeHtml(item.location)}</span>
              ${item.store && item.store !== 'Any Store' ? `<span class="meta-tag">• 🏪 ${escapeHtml(item.store)}</span>` : ''}
              ${item.targetPrice ? `<span class="meta-tag">• 💰 ≤$${Number(item.targetPrice).toFixed(2)}</span>` : ''}
              <span class="meta-tag">• Min ${item.minQty} / Par ${item.targetQty}</span>
            </div>
          </div>
        </div>

        <div class="card-quick-icons">
          <button
            type="button"
            class="mini-action-btn ${item.pinnedToShop ? 'pinned' : ''}"
            data-pin-id="${escapeHtml(item.id)}"
            title="${item.pinnedToShop ? 'Pinned to Shopping List' : 'Pin to Next Shop (e.g. 1/2-price sale)'}"
          >🛒</button>
          <button
            type="button"
            class="mini-action-btn"
            data-edit-id="${escapeHtml(item.id)}"
            title="Edit item details"
          >✎</button>
        </div>
      </div>

      ${item.notes ? `<p class="item-note">${escapeHtml(item.notes)}</p>` : ''}

      ${
        exp && exp.state !== 'ok'
          ? `<div class="expiry-alert ${exp.state === 'expired' ? 'expired' : ''}">
               ⏰ ${exp.state === 'expired' ? `Expired / Overdue (${item.expiryDate})` : `Replace / Expires in ${exp.days} days (${item.expiryDate})`}
             </div>`
          : ''
      }

      <div class="card-controls-row">
        <div class="open-status-group">
          <button
            type="button"
            class="open-cycle-btn ${openMeta.badgeClass}"
            data-cycle-open="${escapeHtml(item.id)}"
            title="Tap to toggle whether current pack/bottle is sealed, half-used, or nearly empty"
          >
            🫙 ${escapeHtml(openMeta.shortLabel)}
          </button>
          <button
            type="button"
            class="half-step-btn"
            data-step-id="${escapeHtml(item.id)}"
            data-delta="-0.5"
            title="Used half a bottle/pack"
          >−0.5</button>
        </div>

        <div class="stepper-box">
          <button type="button" class="step-btn" data-step-id="${escapeHtml(item.id)}" data-delta="-1" aria-label="Decrease quantity">−</button>
          <div class="qty-readout" data-exact-id="${escapeHtml(item.id)}" title="Tap to type exact quantity">
            <span class="qty-val">${item.qty}</span>
            <span class="qty-unit">${escapeHtml(item.unit)}</span>
          </div>
          <button type="button" class="step-btn" data-step-id="${escapeHtml(item.id)}" data-delta="1" aria-label="Increase quantity">＋</button>
        </div>
      </div>
    </article>
  `;
}

/* ==========================================================================
   2. Shared Shopping List View (Aisle Mode)
   ========================================================================== */

function renderShopView(container) {
  const shopItems = store.state.items.filter((it) => needsShopping(it));
  const inCartItems = shopItems.filter((it) => it.inCart);

  let estTotal = 0;
  for (const it of shopItems) {
    const p = Number(it.targetPrice) || 0;
    if (p > 0) estTotal += p * suggestedBuyQty(it);
  }

  // Group items by Store or Category
  const groupsMap = new Map();
  for (const it of shopItems) {
    const key = uiState.shopGroupBy === 'STORE' ? (it.store || 'Any Store') : (it.category || 'Other');
    if (!groupsMap.has(key)) groupsMap.set(key, []);
    groupsMap.get(key).push(it);
  }

  // Sort items within each group: unchecked first, then OUT before LOW before PINNED
  const rank = { OUT: 0, LOW: 1, OK: 2 };
  for (const list of groupsMap.values()) {
    list.sort((a, b) => {
      if (a.inCart !== b.inCart) return a.inCart ? 1 : -1;
      return rank[computeStockStatus(a)] - rank[computeStockStatus(b)] || a.name.localeCompare(b.name);
    });
  }

  const sortedGroups = Array.from(groupsMap.entries()).sort((a, b) => a[0].localeCompare(b[0]));

  container.innerHTML = `
    <div class="shop-toolbar">
      <div class="shop-summary-row">
        <div class="shop-title-block">
          <h2>🛒 Shared Shopping List (${shopItems.length})</h2>
          <p>
            Auto-includes Out &amp; Running Low items + pinned specials
            ${estTotal > 0 ? ` • Est. target spend ~$${estTotal.toFixed(2)}` : ''}
          </p>
        </div>

        <div class="segmented-toggle" role="group" aria-label="Group shopping list">
          <button type="button" class="seg-btn ${uiState.shopGroupBy === 'STORE' ? 'active' : ''}" data-shop-group="STORE">By Store</button>
          <button type="button" class="seg-btn ${uiState.shopGroupBy === 'CATEGORY' ? 'active' : ''}" data-shop-group="CATEGORY">By Aisle</button>
        </div>
      </div>

      <form id="shopQuickAddForm" class="shop-quick-add-row">
        <input type="text" id="shopQuickAddInput" placeholder="Need something else? Type item name to add & sync..." autocomplete="off">
        <button type="submit" class="btn-primary btn-sm">＋ Add</button>
      </form>
    </div>

    ${
      shopItems.length === 0
        ? `<div class="empty-state-card">
             <div style="font-size:2.2rem;">🎉</div>
             <h3>Everything at home is well stocked!</h3>
             <p>Items automatically appear here whenever they hit your Low-Stock threshold, or tap 🛒 on any item to pin a 1/2-price special.</p>
           </div>`
        : sortedGroups
            .map(
              ([groupName, list]) => `
                <div class="shop-group-section">
                  <div class="shop-group-header">
                    <span>${uiState.shopGroupBy === 'STORE' ? '🏪' : getCategoryIcon(groupName)} ${escapeHtml(groupName)}</span>
                    <span>${list.filter((i) => i.inCart).length}/${list.length} in trolley</span>
                  </div>
                  ${list.map(renderShopCardHtml).join('')}
                </div>
              `
            )
            .join('')
    }

    ${
      inCartItems.length > 0
        ? `<div class="shop-checkout-bar">
             <div>
               <strong style="display:block; font-size:0.92rem;">${inCartItems.length} item${inCartItems.length > 1 ? 's' : ''} in trolley</strong>
               <span style="font-size:0.75rem; opacity:0.9;">Tap Finish to automatically add bought quantities to home inventory</span>
             </div>
             <button type="button" id="finishShopRestockBtn">✅ Restock Home</button>
           </div>`
        : ''
    }
  `;

  container.querySelectorAll('[data-shop-group]').forEach((btn) => {
    btn.addEventListener('click', () => {
      uiState.shopGroupBy = btn.getAttribute('data-shop-group');
      renderShopView(container);
    });
  });

  container.querySelector('#shopQuickAddForm')?.addEventListener('submit', (e) => {
    e.preventDefault();
    const input = container.querySelector('#shopQuickAddInput');
    const name = (input?.value || '').trim();
    if (!name) return;

    const existing = store.state.items.find((i) => i.name.toLowerCase() === name.toLowerCase());
    if (existing) {
      store.toggleShopPin(existing.id, true);
      showToast(`Pinned "${existing.name}" to Shopping List (already have ${existing.qty} ${existing.unit})`);
    } else {
      const created = store.upsertItem({
        name: capitalizeWords(name),
        qty: 0,
        minQty: 1,
        targetQty: 2,
        pinnedToShop: true
      });
      showToast(`Added "${created.name}" to Inventory & Shopping List`, true);
    }
    if (input) input.value = '';
  });

  container.querySelectorAll('[data-cart-toggle]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-cart-toggle');
      store.toggleInCart(id);
    });
  });

  container.querySelectorAll('[data-buy-delta]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const id = btn.getAttribute('data-buy-id');
      const delta = Number(btn.getAttribute('data-buy-delta'));
      const item = store.state.items.find((i) => i.id === id);
      if (!item) return;
      const curBuy = suggestedBuyQty(item);
      store.setBuyQtyOverride(id, Math.max(1, roundQty(curBuy + delta)));
    });
  });

  container.querySelector('#finishShopRestockBtn')?.addEventListener('click', () => {
    const count = store.completeShopRestock();
    if (count > 0) {
      showToast(`Restocked ${count} item${count > 1 ? 's' : ''} into home inventory!`);
    }
  });
}

function renderShopCardHtml(item) {
  const status = computeStockStatus(item);
  const buyQty = suggestedBuyQty(item);
  const openMeta = OPEN_STATUS_OPTIONS.find((o) => o.value === item.openStatus);

  return `
    <div class="shop-card ${item.inCart ? 'in-cart' : ''}">
      <button
        type="button"
        class="cart-check-btn"
        data-cart-toggle="${escapeHtml(item.id)}"
        aria-label="Mark ${escapeHtml(item.name)} in trolley"
      >${item.inCart ? '✓' : ''}</button>

      <div class="shop-item-info">
        <div class="shop-item-title">
          <span>${escapeHtml(item.icon || '📦')}</span>
          <span class="name-txt">${escapeHtml(item.name)}</span>
          <span class="status-badge ${status}">${status === 'OUT' ? 'OUT' : status === 'LOW' ? 'LOW' : 'PINNED'}</span>
        </div>
        <div class="shop-item-sub">
          At home: <strong>${item.qty} ${escapeHtml(item.unit)}</strong>
          ${item.qty > 0 && openMeta && item.openStatus !== 'sealed' ? `(${escapeHtml(openMeta.shortLabel)})` : ''}
          • 📍 ${escapeHtml(item.location)}
          ${item.targetPrice ? ` • Target ≤$${Number(item.targetPrice).toFixed(2)}` : ''}
        </div>
        ${item.notes ? `<div class="shop-item-sub" style="color:var(--text-secondary);">${escapeHtml(item.notes)}</div>` : ''}
      </div>

      <div class="shop-buy-controls">
        <div class="buy-qty-stepper" title="Adjust quantity to buy">
          <button type="button" data-buy-id="${escapeHtml(item.id)}" data-buy-delta="-1">−</button>
          <span>+${buyQty}</span>
          <button type="button" data-buy-id="${escapeHtml(item.id)}" data-buy-delta="1">＋</button>
        </div>
      </div>
    </div>
  `;
}

/* ==========================================================================
   3. Activity Log View
   ========================================================================== */

function renderActivityView(container) {
  const logs = store.state.activity || [];
  const canUndo = store.state.undoStack.length > 0;

  container.innerHTML = `
    <div class="panel-card" style="margin-bottom:12px; display:flex; align-items:center; justify-content:space-between; gap:10px;">
      <div>
        <h2>🕒 Household Activity History</h2>
        <p class="panel-desc" style="margin:0;">Every stock deduction, restock, and spreadsheet sync across your phones.</p>
      </div>
      ${canUndo ? `<button type="button" class="btn-secondary btn-sm" id="activityUndoBtn">↩ Undo Last</button>` : ''}
    </div>

    ${
      logs.length === 0
        ? `<div class="empty-state-card"><h3>No activity yet</h3><p>Stock updates and restocks will appear here.</p></div>`
        : `<div class="activity-list">
             ${logs
               .slice(0, 80)
               .map((log) => {
                 const numDelta = Number(log.delta);
                 const hasDelta = log.delta !== '' && !Number.isNaN(numDelta) && numDelta !== 0;
                 const deltaClass = hasDelta ? (numDelta > 0 ? 'pos' : 'neg') : '';
                 const deltaText = hasDelta ? `${numDelta > 0 ? '+' : ''}${numDelta} → ${log.newQty}` : (log.newQty !== '' ? `Qty: ${log.newQty}` : '');
                 return `
                   <div class="activity-row">
                     <div class="act-main">
                       <strong>${escapeHtml(log.action)}: ${escapeHtml(log.itemName)}</strong>
                       <span>${formatReadableDate(log.ts)}${log.location ? ` • 📍 ${escapeHtml(log.location)}` : ''}${log.note ? ` • ${escapeHtml(log.note)}` : ''}</span>
                     </div>
                     ${deltaText ? `<span class="act-delta ${deltaClass}">${escapeHtml(deltaText)}</span>` : ''}
                   </div>
                 `;
               })
               .join('')}
           </div>`
    }
  `;

  container.querySelector('#activityUndoBtn')?.addEventListener('click', () => {
    const reverted = store.undoLast();
    if (reverted) showToast(`Undid ${reverted}`, false);
  });
}

/* ==========================================================================
   4. Settings & Google Drive (simarpal1994@gmail.com) Sync Setup View
   ========================================================================== */

function renderSettingsView(container) {
  const { sync, meta, outbox } = store.state;
  const pairingLink = syncEngine.buildPairingLink();
  const qrImgUrl = pairingLink
    ? `https://api.qrserver.com/v1/create-qr-code/?size=200x200&margin=6&data=${encodeURIComponent(pairingLink)}`
    : '';

  container.innerHTML = `
    <div class="settings-stack">
      <div class="panel-card">
        <h2>☁️ Google Drive Excel / Sheet Live Sync</h2>
        <p class="panel-desc">Keeps both phones and your Google Drive spreadsheet synchronized automatically in real time &amp; periodically.</p>

        <div class="account-callout">
          <strong>Google Account Reminder:</strong> Deploy your Google Sheet &amp; Apps Script while signed into your personal account <strong>simarpal1994@gmail.com</strong> so the workbook lives on your personal Google Drive.
        </div>

        <div class="url-input-stack">
          <label for="syncUrlInput" style="font-size:0.78rem; font-weight:700;">Google Apps Script Web App URL (ends in <code>/exec</code>)</label>
          <input
            type="url"
            id="syncUrlInput"
            placeholder="https://script.google.com/macros/s/.../exec"
            value="${escapeHtml(sync.scriptUrl || '')}"
          >

          <div class="form-grid-2" style="margin-top:4px;">
            <div class="form-field">
              <label for="pollIntervalSelect">Auto-Sync Frequency</label>
              <select id="pollIntervalSelect">
                <option value="15" ${Number(sync.pollSeconds) === 15 ? 'selected' : ''}>Every 15 seconds (Fastest)</option>
                <option value="30" ${Number(sync.pollSeconds) === 30 ? 'selected' : ''}>Every 30 seconds (Recommended)</option>
                <option value="60" ${Number(sync.pollSeconds) === 60 ? 'selected' : ''}>Every 1 minute</option>
                <option value="180" ${Number(sync.pollSeconds) === 180 ? 'selected' : ''}>Every 3 minutes</option>
              </select>
            </div>
            <div class="form-field">
              <label for="mirrorXlsxSelect">Drive .xlsx File Mirror</label>
              <select id="mirrorXlsxSelect">
                <option value="true" ${sync.autoMirrorXlsx !== false ? 'selected' : ''}>Keep .xlsx file updated in Drive</option>
                <option value="false" ${sync.autoMirrorXlsx === false ? 'selected' : ''}>Google Sheet only</option>
              </select>
            </div>
          </div>

          <div class="btn-row" style="margin-top:6px;">
            <button type="button" class="btn-primary" id="saveAndTestSyncBtn">Test &amp; Save Connection</button>
            ${
              sync.scriptUrl
                ? `<button type="button" class="btn-secondary" id="manualPullPushBtn">🔄 Sync Now${outbox.length ? ` (${outbox.length} queued)` : ''}</button>
                   <button type="button" class="btn-danger-outline" id="disconnectSyncBtn">Disconnect</button>`
                : ''
            }
          </div>

          <div id="syncFeedbackMsg" style="font-size:0.8rem; color:var(--text-secondary); margin-top:4px;">
            ${
              sync.scriptUrl
                ? `Status: <strong>${escapeHtml(sync.status.toUpperCase())}</strong> • Last synced: <strong>${formatSyncTimestamp(sync.lastSyncedAt)}</strong>${sync.sheetName ? ` • Sheet: <strong>${escapeHtml(sync.sheetName)}</strong>` : ''}${sync.lastError ? ` • <span style="color:var(--status-out-text)">${escapeHtml(sync.lastError)}</span>` : ''}`
                : 'Not linked yet — follow the 2-minute steps below to link your Google Drive spreadsheet.'
            }
          </div>
        </div>

        ${
          pairingLink
            ? `<div class="pairing-box">
                 <strong style="font-size:0.9rem;">📱 Connect Second Phone in 2 Seconds</strong>
                 <span style="font-size:0.77rem; color:var(--text-muted); max-width:380px;">
                   Scan this QR code with your partner's phone camera (or tap Share Pairing Link) — it opens HomeStock pre-linked to the exact same Google Drive sheet!
                 </span>
                 <div class="qr-frame">
                   <img src="${escapeHtml(qrImgUrl)}" alt="QR Code to pair second phone" loading="lazy">
                 </div>
                 <div class="btn-row" style="justify-content:center;">
                   <button type="button" class="btn-primary btn-sm" id="sharePairingLinkBtn">📤 Share / Copy Pairing Link</button>
                 </div>
               </div>`
            : ''
        }
      </div>

      <div class="panel-card">
        <h2>📊 Excel (.xlsx) Export &amp; Import</h2>
        <p class="panel-desc">Download a full 4-tab <code>Home_Inventory_Master.xlsx</code> workbook anytime, or import items from an existing Excel/CSV spreadsheet.</p>
        <div class="btn-row">
          <button type="button" class="btn-primary" id="exportExcelBtn">⬇️ Download .xlsx Workbook</button>
          <label class="btn-secondary" style="cursor:pointer;">
            ⬆️ Import .xlsx / .csv
            <input type="file" id="importExcelInput" accept=".xlsx,.xls,.csv" class="hidden">
          </label>
        </div>
      </div>

      <div class="panel-card">
        <h2>🗂️ Custom Categories, Rooms &amp; Stores</h2>
        <p class="panel-desc">Add new rooms, categories, stores, or units anytime — they sync automatically to your Google Drive spreadsheet.</p>

        ${renderMetaManagerBlock('Categories', 'categories', meta.categories)}
        ${renderMetaManagerBlock('Storage Rooms / Locations', 'locations', meta.locations)}
        ${renderMetaManagerBlock('Preferred Stores', 'stores', meta.stores)}
        ${renderMetaManagerBlock('Measurement Units', 'units', meta.units)}
      </div>

      <div class="panel-card">
        <h2>🚀 Quick 2-Minute Google Drive Setup Guide</h2>
        <ol class="steps-ordered">
          <li>Sign into Google Drive as <strong>simarpal1994@gmail.com</strong> and upload <code>Home_Inventory_Master.xlsx</code> (or open <a href="https://sheets.new" target="_blank" rel="noopener">sheets.new</a>).</li>
          <li>If uploaded as <code>.xlsx</code>, open it and click <strong>File → Save as Google Sheets</strong>.</li>
          <li>Click <strong>Extensions → Apps Script</strong>, replace the editor code with <code>google_script/Code.gs</code> from this repository, and click <strong>Save</strong>.</li>
          <li>Click <strong>Deploy → New deployment</strong> → select type <strong>Web app</strong>:
            <br>• Execute as: <strong>Me (simarpal1994@gmail.com)</strong>
            <br>• Who has access: <strong>Anyone</strong>
          </li>
          <li>Copy the generated <code>https://script.google.com/macros/s/.../exec</code> URL, paste it above, and tap <strong>Test &amp; Save Connection</strong>!</li>
        </ol>
      </div>
    </div>
  `;

  // Wire Sync buttons
  container.querySelector('#saveAndTestSyncBtn')?.addEventListener('click', async () => {
    const rawUrl = container.querySelector('#syncUrlInput')?.value.trim() || '';
    const pollSec = Number(container.querySelector('#pollIntervalSelect')?.value || 30);
    const mirrorXlsx = container.querySelector('#mirrorXlsxSelect')?.value === 'true';
    const feedback = container.querySelector('#syncFeedbackMsg');

    if (!isValidAppsScriptUrl(rawUrl)) {
      if (feedback) {
        feedback.innerHTML = `<span style="color:var(--status-out-text); font-weight:700;">Please paste a valid Google Apps Script Web App URL ending in /exec</span>`;
      }
      return;
    }

    if (feedback) feedback.textContent = 'Testing connection to Google Drive...';
    const test = await syncEngine.testConnection(rawUrl);

    store.updateSyncConfig({
      scriptUrl: rawUrl,
      pollSeconds: pollSec,
      autoMirrorXlsx: mirrorXlsx,
      sheetName: test.sheetName || store.state.sync.sheetName
    });
    syncEngine.restartPolling();

    if (test.ok) {
      showToast(test.message);
      await syncEngine.syncNow({ forceFullPull: true });
    } else {
      if (feedback) {
        feedback.innerHTML = `<span style="color:var(--status-out-text); font-weight:600;">Saved URL, but test failed: ${escapeHtml(test.message)}</span>`;
      }
    }
  });

  container.querySelector('#manualPullPushBtn')?.addEventListener('click', async () => {
    showToast('Syncing with Google Drive...');
    const res = await syncEngine.syncNow({ forceFullPull: true });
    showToast(res.ok ? 'Google Drive spreadsheet is in sync!' : 'Could not reach Google Drive right now');
  });

  container.querySelector('#disconnectSyncBtn')?.addEventListener('click', () => {
    if (window.confirm('Disconnect Google Drive sync URL on this device? Local inventory stays intact.')) {
      store.updateSyncConfig({ scriptUrl: '', sheetName: '', status: 'unconfigured' });
      syncEngine.stopPolling();
      showToast('Disconnected Drive sync URL');
    }
  });

  container.querySelector('#sharePairingLinkBtn')?.addEventListener('click', async () => {
    const link = syncEngine.buildPairingLink();
    if (!link) return;
    if (navigator.share) {
      try {
        await navigator.share({
          title: 'HomeStock — Shared Household Inventory',
          text: 'Tap to open HomeStock connected to our Google Drive inventory:',
          url: link
        });
        return;
      } catch (e) {
        // User cancelled or fallback to clipboard
      }
    }
    try {
      await navigator.clipboard.writeText(link);
      showToast('Pairing link copied! Send it to your partner.');
    } catch (e) {
      window.prompt('Copy this link to open on the second phone:', link);
    }
  });

  // Excel Export & Import
  container.querySelector('#exportExcelBtn')?.addEventListener('click', async () => {
    showToast('Generating Excel workbook...');
    const res = await exportToExcelFile(store.state);
    if (res.ok) showToast(`Downloaded Home_Inventory_Master.${res.format}`);
  });

  container.querySelector('#importExcelInput')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const items = await parseImportedSpreadsheet(file);
      if (!items.length) {
        showToast('No valid inventory rows found in spreadsheet');
        return;
      }
      const count = store.importBulkItems(items, 'merge');
      showToast(`Merged ${count} items from ${file.name}!`);
    } catch (err) {
      showToast(`Import error: ${err.message}`);
    } finally {
      e.target.value = '';
    }
  });

  // Meta list add/remove
  container.querySelectorAll('[data-add-meta-list]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const key = btn.getAttribute('data-add-meta-list');
      const input = container.querySelector(`#metaAddInput_${key}`);
      const val = input?.value.trim();
      if (val) {
        const ok = store.addMetaOption(key, val);
        if (ok) showToast(`Added "${val}"`);
        if (input) input.value = '';
      }
    });
  });

  container.querySelectorAll('[data-remove-meta]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const key = btn.getAttribute('data-meta-key');
      const val = btn.getAttribute('data-remove-meta');
      if (store.state.meta[key].length <= 1) {
        showToast('Keep at least one option in each list');
        return;
      }
      store.removeMetaOption(key, val);
    });
  });
}

function renderMetaManagerBlock(title, key, values) {
  return `
    <div style="margin-top:12px; padding-top:12px; border-top:1px solid var(--border-subtle);">
      <div style="display:flex; align-items:center; justify-content:space-between; gap:8px;">
        <strong style="font-size:0.84rem;">${escapeHtml(title)}</strong>
        <div style="display:flex; gap:6px;">
          <input
            type="text"
            id="metaAddInput_${key}"
            placeholder="Add new..."
            style="height:32px; padding:0 9px; border-radius:8px; border:1px solid var(--border-strong); background:var(--bg-surface-alt); color:var(--text-primary); font-size:0.8rem; width:145px;"
          >
          <button type="button" class="btn-secondary btn-sm" data-add-meta-list="${key}">＋</button>
        </div>
      </div>
      <div class="meta-tags-editor">
        ${values
          .map(
            (v) => `
              <span class="editable-tag">
                ${escapeHtml(v)}
                <button type="button" data-meta-key="${key}" data-remove-meta="${escapeHtml(v)}" title="Remove option">✕</button>
              </span>
            `
          )
          .join('')}
      </div>
    </div>
  `;
}

/* ==========================================================================
   Add / Edit Item Modal
   ========================================================================== */

function populateItemFormSelects() {
  const { meta } = store.state;
  fillSelect('formItemCategory', meta.categories);
  fillSelect('formItemLocation', meta.locations);
  fillSelect('formItemUnit', meta.units);
  fillSelect('formItemStore', meta.stores);
}

function fillSelect(selectId, options) {
  const sel = document.getElementById(selectId);
  if (!sel) return;
  const current = sel.value;
  sel.innerHTML = options.map((opt) => `<option value="${escapeHtml(opt)}">${escapeHtml(opt)}</option>`).join('');
  if (current && options.includes(current)) {
    sel.value = current;
  }
}

function openItemModal(itemId = null, prefill = {}) {
  populateItemFormSelects();
  const item = itemId ? store.state.items.find((i) => i.id === itemId) : null;

  document.getElementById('itemModalTitle').textContent = item ? 'Edit Household Supply' : 'Add Household Supply';
  document.getElementById('formItemId').value = item ? item.id : '';
  document.getElementById('formItemName').value = item ? item.name : (prefill.name || '');

  const defaultCat = item?.category || (uiState.categoryFilter !== 'ALL' ? uiState.categoryFilter : store.state.meta.categories[0]);
  const defaultLoc = item?.location || (uiState.locationFilter !== 'ALL' ? uiState.locationFilter : store.state.meta.locations[0]);

  ensureSelectHasOption('formItemCategory', defaultCat);
  ensureSelectHasOption('formItemLocation', defaultLoc);
  ensureSelectHasOption('formItemUnit', item?.unit || 'packs');
  ensureSelectHasOption('formItemStore', item?.store || 'Any Store');

  document.getElementById('formItemIcon').value = item?.icon || getCategoryIcon(defaultCat);
  document.getElementById('formItemQty').value = item ? item.qty : (prefill.qty ?? 1);
  document.getElementById('formItemOpenStatus').value = item?.openStatus || 'sealed';
  document.getElementById('formItemMinQty').value = item ? item.minQty : 1;
  document.getElementById('formItemTargetQty').value = item ? item.targetQty : 3;
  document.getElementById('formItemPrice').value = item?.targetPrice || '';
  document.getElementById('formItemNotes').value = item?.notes || '';
  document.getElementById('formItemBarcode').value = item?.barcode || (prefill.barcode || '');
  document.getElementById('formItemExpiry').value = item?.expiryDate || '';
  document.getElementById('formItemPinned').checked = Boolean(item?.pinnedToShop);

  document.getElementById('deleteItemBtn')?.classList.toggle('hidden', !item);
  document.getElementById('itemModalOverlay')?.classList.remove('hidden');

  if (!item) {
    window.setTimeout(() => document.getElementById('formItemName')?.focus(), 60);
  }
}

function ensureSelectHasOption(selectId, value) {
  const sel = document.getElementById(selectId);
  if (!sel || !value) return;
  if (!Array.from(sel.options).some((o) => o.value === value)) {
    const opt = document.createElement('option');
    opt.value = value;
    opt.textContent = value;
    sel.appendChild(opt);
  }
  sel.value = value;
}

function closeItemModal() {
  document.getElementById('itemModalOverlay')?.classList.add('hidden');
}

function handleItemFormSubmit(e) {
  e.preventDefault();
  const id = document.getElementById('formItemId').value.trim();
  const name = document.getElementById('formItemName').value.trim();
  if (!name) return;

  const saved = store.upsertItem({
    id: id || undefined,
    name,
    icon: document.getElementById('formItemIcon').value.trim() || '📦',
    category: document.getElementById('formItemCategory').value,
    location: document.getElementById('formItemLocation').value,
    qty: Number(document.getElementById('formItemQty').value) || 0,
    unit: document.getElementById('formItemUnit').value,
    openStatus: document.getElementById('formItemOpenStatus').value,
    minQty: Number(document.getElementById('formItemMinQty').value) || 0,
    targetQty: Number(document.getElementById('formItemTargetQty').value) || 1,
    store: document.getElementById('formItemStore').value,
    targetPrice: document.getElementById('formItemPrice').value,
    notes: document.getElementById('formItemNotes').value.trim(),
    barcode: document.getElementById('formItemBarcode').value.trim(),
    expiryDate: document.getElementById('formItemExpiry').value,
    pinnedToShop: document.getElementById('formItemPinned').checked
  });

  closeItemModal();
  showToast(`${id ? 'Updated' : 'Added'} "${saved.name}"`, Boolean(id));
}

/* ==========================================================================
   Camera Barcode Lookup & Quick Action Modal
   ========================================================================== */

function openScannerModal(intoFormField = false) {
  uiState.scannerTargetInput = intoFormField ? 'formItemBarcode' : null;
  const overlay = document.getElementById('scannerModalOverlay');
  const video = document.getElementById('scannerVideo');
  const statusEl = document.getElementById('scannerStatusText');
  const resultBox = document.getElementById('barcodeResultCard');
  const manualInput = document.getElementById('manualBarcodeInput');

  if (resultBox) resultBox.classList.add('hidden');
  if (manualInput) manualInput.value = '';
  overlay?.classList.remove('hidden');

  barcodeScanner.start(
    video,
    (detectedCode) => handleBarcodeDetected(detectedCode),
    (msg) => {
      if (statusEl) statusEl.textContent = msg;
    }
  );
}

function closeScannerModal() {
  barcodeScanner.stop();
  document.getElementById('scannerModalOverlay')?.classList.add('hidden');
}

function handleBarcodeDetected(code) {
  if (uiState.scannerTargetInput) {
    const field = document.getElementById(uiState.scannerTargetInput);
    if (field) field.value = code;
    closeScannerModal();
    showToast(`Attached barcode ${code}`);
    return;
  }

  const resultBox = document.getElementById('barcodeResultCard');
  if (!resultBox) return;

  const match = store.state.items.find((i) => i.barcode && i.barcode === code);
  resultBox.classList.remove('hidden');

  if (match) {
    const st = computeStockStatus(match);
    resultBox.innerHTML = `
      <div style="display:flex; flex-direction:column; gap:8px;">
        <div>
          <strong>${escapeHtml(match.icon)} ${escapeHtml(match.name)}</strong>
          <span class="status-badge ${st}" style="margin-left:6px;">Have: ${match.qty} ${escapeHtml(match.unit)}</span>
          <div style="font-size:0.76rem; color:var(--text-muted); margin-top:2px;">📍 ${escapeHtml(match.location)} • Min ${match.minQty} / Par ${match.targetQty}</div>
        </div>
        <div class="btn-row">
          <button type="button" class="btn-secondary btn-sm" id="scanUseOneBtn">−1 Used Pack</button>
          <button type="button" class="btn-primary btn-sm" id="scanAddOneBtn">+1 Restocked</button>
          <button type="button" class="btn-secondary btn-sm" id="scanEditMatchBtn">Edit</button>
        </div>
      </div>
    `;
    resultBox.querySelector('#scanUseOneBtn')?.addEventListener('click', () => {
      store.adjustQty(match.id, -1, { note: 'Barcode scan' });
      closeScannerModal();
      showToast(`${match.name}: −1 (${match.qty - 1 >= 0 ? match.qty - 1 : 0} left)`, true);
    });
    resultBox.querySelector('#scanAddOneBtn')?.addEventListener('click', () => {
      store.adjustQty(match.id, 1, { note: 'Barcode scan restock' });
      closeScannerModal();
      showToast(`${match.name}: +1 restocked`, true);
    });
    resultBox.querySelector('#scanEditMatchBtn')?.addEventListener('click', () => {
      closeScannerModal();
      openItemModal(match.id);
    });
  } else {
    resultBox.innerHTML = `
      <div style="display:flex; flex-direction:column; gap:8px;">
        <div style="font-size:0.84rem;">
          Barcode <code>${escapeHtml(code)}</code> is not linked to an item yet.
        </div>
        <div class="btn-row">
          <button type="button" class="btn-primary btn-sm" id="scanCreateNewBtn">＋ Create New Supply with Barcode</button>
        </div>
      </div>
    `;
    resultBox.querySelector('#scanCreateNewBtn')?.addEventListener('click', () => {
      closeScannerModal();
      openItemModal(null, { barcode: code });
    });
  }
}

/* ==========================================================================
   Toast & Formatting Utilities
   ========================================================================== */

function showToast(message, allowUndo = false) {
  const banner = document.getElementById('toastBanner');
  const textEl = document.getElementById('toastText');
  const undoBtn = document.getElementById('toastUndoBtn');
  if (!banner || !textEl) return;

  textEl.textContent = message;
  undoBtn?.classList.toggle('hidden', !allowUndo || store.state.undoStack.length === 0);
  banner.classList.remove('hidden');

  if (toastTimer) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => {
    banner.classList.add('hidden');
  }, 3800);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function capitalizeWords(str) {
  return String(str || '').replace(/\b\w/g, (c) => c.toUpperCase());
}

function formatReadableDate(iso) {
  if (!iso) return '';
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return String(iso);
  return d.toLocaleString(undefined, {
    month: 'short',
    day: 'numeric',
    hour: '2-digit',
    minute: '2-digit'
  });
}

document.addEventListener('DOMContentLoaded', initApp);
