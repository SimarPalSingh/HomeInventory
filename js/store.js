/**
 * Reactive Household Inventory Store & Offline Operation Queue
 * Single unified shared state across all phones — no profile switching required.
 */

import {
  DEFAULT_CATEGORIES,
  DEFAULT_LOCATIONS,
  DEFAULT_STORES,
  DEFAULT_UNITS,
  STARTER_ITEMS,
  getCategoryIcon
} from './defaultCatalog.js';

const STORAGE_KEY = 'homestock_state_v1';

export function computeStockStatus(item) {
  const qty = Number(item.qty) || 0;
  const minQty = Number(item.minQty ?? 1);
  if (qty <= 0) return 'OUT';
  if (qty <= minQty) return 'LOW';
  return 'OK';
}

export function needsShopping(item) {
  const status = computeStockStatus(item);
  return status === 'OUT' || status === 'LOW' || Boolean(item.pinnedToShop) || Boolean(item.inCart);
}

export function suggestedBuyQty(item) {
  if (item.buyQtyOverride !== null && item.buyQtyOverride !== undefined && Number(item.buyQtyOverride) > 0) {
    return roundQty(Number(item.buyQtyOverride));
  }
  const qty = Number(item.qty) || 0;
  const minQty = Number(item.minQty ?? 1);
  const targetQty = Math.max(Number(item.targetQty) || 0, minQty + 1);
  return Math.max(1, roundQty(Math.ceil((targetQty - qty) * 2) / 2));
}

export function roundQty(num) {
  const n = Number(num);
  if (!Number.isFinite(n) || n < 0) return 0;
  return Math.round(n * 100) / 100;
}

export function roundDelta(num) {
  const n = Number(num);
  if (!Number.isFinite(n)) return 0;
  return Math.round(n * 100) / 100;
}

export function isExpiringSoon(expiryDateStr, withinDays = 30) {
  if (!expiryDateStr) return null;
  const target = new Date(`${expiryDateStr}T00:00:00`);
  if (Number.isNaN(target.getTime())) return null;
  const now = new Date();
  now.setHours(0, 0, 0, 0);
  const diffDays = Math.round((target.getTime() - now.getTime()) / (1000 * 60 * 60 * 24));
  if (diffDays < 0) return { state: 'expired', days: diffDays };
  if (diffDays <= withinDays) return { state: 'soon', days: diffDays };
  return { state: 'ok', days: diffDays };
}

function makeId(prefix = 'itm') {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
}

function createInitialState() {
  return {
    items: structuredClone(STARTER_ITEMS),
    meta: {
      categories: [...DEFAULT_CATEGORIES],
      locations: [...DEFAULT_LOCATIONS],
      stores: [...DEFAULT_STORES],
      units: [...DEFAULT_UNITS]
    },
    activity: [
      {
        id: 'act_welcome',
        ts: new Date().toISOString(),
        action: 'Initialized Catalog',
        itemName: 'Starter Household Inventory',
        prevQty: 0,
        delta: STARTER_ITEMS.length,
        newQty: STARTER_ITEMS.length,
        location: 'All Rooms',
        note: 'Ready to adjust stock & connect Google Drive spreadsheet'
      }
    ],
    outbox: [],
    undoStack: [],
    sync: {
      scriptUrl: '',
      sheetName: '',
      pollSeconds: 30,
      autoMirrorXlsx: true,
      revision: 0,
      lastSyncedAt: null,
      hasCompletedInitialSeed: false,
      status: 'unconfigured', // 'unconfigured' | 'idle' | 'syncing' | 'offline' | 'error'
      lastError: ''
    }
  };
}

class HouseholdStore {
  constructor() {
    this.listeners = new Set();
    this.onOutboxEnqueued = null;
    this.state = this.load();
  }

  load() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return createInitialState();
      const parsed = JSON.parse(raw);
      const base = createInitialState();
      return {
        ...base,
        ...parsed,
        meta: {
          categories: mergeUniqueList(DEFAULT_CATEGORIES, parsed.meta?.categories),
          locations: mergeUniqueList(DEFAULT_LOCATIONS, parsed.meta?.locations),
          stores: mergeUniqueList(DEFAULT_STORES, parsed.meta?.stores),
          units: mergeUniqueList(DEFAULT_UNITS, parsed.meta?.units)
        },
        items: Array.isArray(parsed.items) ? parsed.items.map(normalizeItem) : base.items,
        activity: Array.isArray(parsed.activity) ? parsed.activity.slice(0, 150) : base.activity,
        outbox: Array.isArray(parsed.outbox) ? parsed.outbox : [],
        undoStack: [],
        sync: {
          ...base.sync,
          ...(parsed.sync || {}),
          status: parsed.sync?.scriptUrl ? 'idle' : 'unconfigured'
        }
      };
    } catch (err) {
      console.warn('Could not load saved state, initializing defaults:', err);
      return createInitialState();
    }
  }

  save() {
    try {
      const toPersist = {
        items: this.state.items,
        meta: this.state.meta,
        activity: this.state.activity.slice(0, 150),
        outbox: this.state.outbox,
        sync: {
          scriptUrl: this.state.sync.scriptUrl,
          sheetName: this.state.sync.sheetName,
          pollSeconds: this.state.sync.pollSeconds,
          autoMirrorXlsx: this.state.sync.autoMirrorXlsx,
          revision: this.state.sync.revision,
          lastSyncedAt: this.state.sync.lastSyncedAt,
          hasCompletedInitialSeed: this.state.sync.hasCompletedInitialSeed
        }
      };
      localStorage.setItem(STORAGE_KEY, JSON.stringify(toPersist));
    } catch (err) {
      console.error('Failed to persist state to localStorage:', err);
    }
  }

  subscribe(fn) {
    this.listeners.add(fn);
    return () => this.listeners.delete(fn);
  }

  notify() {
    this.save();
    for (const fn of this.listeners) {
      try {
        fn(this.state);
      } catch (e) {
        console.error('Store listener error:', e);
      }
    }
  }

  enqueueOp(op) {
    const entry = {
      opId: makeId('op'),
      ts: new Date().toISOString(),
      ...op
    };
    this.state.outbox.push(entry);
    this.notify();
    if (typeof this.onOutboxEnqueued === 'function') {
      this.onOutboxEnqueued(entry);
    }
    return entry;
  }

  recordActivity({ action, itemName, prevQty = '', delta = '', newQty = '', location = '', note = '' }) {
    const log = {
      id: makeId('act'),
      ts: new Date().toISOString(),
      action,
      itemName,
      prevQty,
      delta,
      newQty,
      location,
      note
    };
    this.state.activity = [log, ...this.state.activity].slice(0, 150);
    return log;
  }

  pushUndo(snapshotItem, description) {
    this.state.undoStack = [
      {
        id: makeId('undo'),
        ts: Date.now(),
        description,
        itemSnapshot: structuredClone(snapshotItem)
      },
      ...this.state.undoStack
    ].slice(0, 15);
  }

  undoLast() {
    const latest = this.state.undoStack.shift();
    if (!latest || !latest.itemSnapshot) return null;
    const snap = latest.itemSnapshot;
    const idx = this.state.items.findIndex((i) => i.id === snap.id);
    const restored = {
      ...snap,
      updatedAt: new Date().toISOString()
    };
    if (idx >= 0) {
      const prev = this.state.items[idx];
      this.state.items[idx] = restored;
      this.recordActivity({
        action: 'Undo',
        itemName: restored.name,
        prevQty: prev.qty,
        delta: roundDelta(restored.qty - prev.qty),
        newQty: restored.qty,
        location: restored.location,
        note: `Reverted: ${latest.description}`
      });
    } else {
      this.state.items.unshift(restored);
      this.recordActivity({
        action: 'Restored Item',
        itemName: restored.name,
        prevQty: 0,
        delta: restored.qty,
        newQty: restored.qty,
        location: restored.location,
        note: 'Restored deleted item'
      });
    }
    this.enqueueOp({
      type: 'UPSERT_ITEM',
      item: restored
    });
    return latest.description;
  }

  adjustQty(itemId, delta, options = {}) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;

    const prevItem = this.state.items[idx];
    this.pushUndo(prevItem, `${prevItem.name} (${delta > 0 ? '+' : ''}${delta})`);

    const prevQty = Number(prevItem.qty) || 0;
    const nextQty = roundQty(Math.max(0, prevQty + Number(delta)));
    const actualDelta = roundDelta(nextQty - prevQty);

    let nextOpenStatus = options.openStatus || prevItem.openStatus;
    if (nextQty <= 0) {
      nextOpenStatus = 'sealed';
    }

    const updated = {
      ...prevItem,
      qty: nextQty,
      openStatus: nextOpenStatus,
      inCart: nextQty > Number(prevItem.minQty) && actualDelta > 0 ? false : prevItem.inCart,
      pinnedToShop: nextQty >= Number(prevItem.targetQty) && actualDelta > 0 ? false : prevItem.pinnedToShop,
      updatedAt: new Date().toISOString()
    };

    this.state.items[idx] = updated;
    this.recordActivity({
      action: actualDelta >= 0 ? 'Restocked / Added' : 'Used / Consumed',
      itemName: updated.name,
      prevQty,
      delta: actualDelta,
      newQty: nextQty,
      location: updated.location,
      note: options.note || ''
    });

    this.enqueueOp({
      type: 'ADJUST_QTY',
      itemId: updated.id,
      delta: actualDelta,
      openStatus: updated.openStatus,
      inCart: updated.inCart,
      pinnedToShop: updated.pinnedToShop,
      note: options.note || ''
    });

    return updated;
  }

  setExactQty(itemId, exactQty, options = {}) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;

    const prevItem = this.state.items[idx];
    this.pushUndo(prevItem, `${prevItem.name} → ${exactQty}`);

    const prevQty = Number(prevItem.qty) || 0;
    const nextQty = roundQty(Math.max(0, Number(exactQty) || 0));
    const delta = roundDelta(nextQty - prevQty);

    const updated = {
      ...prevItem,
      qty: nextQty,
      openStatus: nextQty <= 0 ? 'sealed' : (options.openStatus || prevItem.openStatus),
      updatedAt: new Date().toISOString()
    };

    this.state.items[idx] = updated;
    this.recordActivity({
      action: 'Set Quantity',
      itemName: updated.name,
      prevQty,
      delta,
      newQty: nextQty,
      location: updated.location,
      note: options.note || ''
    });

    this.enqueueOp({
      type: 'SET_QTY',
      itemId: updated.id,
      qty: nextQty,
      openStatus: updated.openStatus,
      note: options.note || ''
    });

    return updated;
  }

  setOpenStatus(itemId, openStatus) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;
    const prev = this.state.items[idx];
    const updated = {
      ...prev,
      openStatus,
      updatedAt: new Date().toISOString()
    };
    this.state.items[idx] = updated;
    this.enqueueOp({
      type: 'SET_OPEN_STATUS',
      itemId,
      openStatus
    });
    return updated;
  }

  upsertItem(itemInput) {
    const now = new Date().toISOString();
    const cleanCategory = (itemInput.category || 'Kitchen & Dishwashing').trim();
    const cleanLocation = (itemInput.location || 'Kitchen Pantry').trim();
    const cleanStore = (itemInput.store || 'Any Store').trim();
    const cleanUnit = (itemInput.unit || 'packs').trim();

    let metaChanged = false;
    if (cleanCategory && !this.state.meta.categories.includes(cleanCategory)) {
      this.state.meta.categories.push(cleanCategory);
      metaChanged = true;
    }
    if (cleanLocation && !this.state.meta.locations.includes(cleanLocation)) {
      this.state.meta.locations.push(cleanLocation);
      metaChanged = true;
    }
    if (cleanStore && !this.state.meta.stores.includes(cleanStore)) {
      this.state.meta.stores.push(cleanStore);
      metaChanged = true;
    }
    if (cleanUnit && !this.state.meta.units.includes(cleanUnit)) {
      this.state.meta.units.push(cleanUnit);
      metaChanged = true;
    }

    const existingIdx = itemInput.id ? this.state.items.findIndex((i) => i.id === itemInput.id) : -1;
    const isNew = existingIdx < 0;

    const normalized = normalizeItem({
      ...(existingIdx >= 0 ? this.state.items[existingIdx] : {}),
      ...itemInput,
      id: existingIdx >= 0 ? this.state.items[existingIdx].id : (itemInput.id || makeId('itm')),
      category: cleanCategory,
      location: cleanLocation,
      store: cleanStore,
      unit: cleanUnit,
      icon: itemInput.icon || (existingIdx >= 0 ? this.state.items[existingIdx].icon : getCategoryIcon(cleanCategory)),
      updatedAt: now
    });

    if (existingIdx >= 0) {
      const prev = this.state.items[existingIdx];
      this.pushUndo(prev, `Edit ${prev.name}`);
      this.state.items[existingIdx] = normalized;
      this.recordActivity({
        action: 'Updated Item',
        itemName: normalized.name,
        prevQty: prev.qty,
        delta: roundDelta(normalized.qty - prev.qty),
        newQty: normalized.qty,
        location: normalized.location,
        note: normalized.notes || ''
      });
    } else {
      this.state.items.unshift(normalized);
      this.recordActivity({
        action: 'Added New Item',
        itemName: normalized.name,
        prevQty: 0,
        delta: normalized.qty,
        newQty: normalized.qty,
        location: normalized.location,
        note: `${normalized.category} • Min ${normalized.minQty} / Target ${normalized.targetQty}`
      });
    }

    if (metaChanged) {
      this.enqueueOp({
        type: 'UPSERT_META',
        meta: structuredClone(this.state.meta)
      });
    }

    this.enqueueOp({
      type: 'UPSERT_ITEM',
      item: normalized,
      isNew
    });

    return normalized;
  }

  deleteItem(itemId) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;
    const removed = this.state.items[idx];
    this.pushUndo(removed, `Delete ${removed.name}`);
    this.state.items.splice(idx, 1);

    this.recordActivity({
      action: 'Deleted Item',
      itemName: removed.name,
      prevQty: removed.qty,
      delta: -removed.qty,
      newQty: 0,
      location: removed.location,
      note: 'Removed from inventory'
    });

    this.enqueueOp({
      type: 'DELETE_ITEM',
      itemId: removed.id,
      itemName: removed.name
    });

    return removed;
  }

  toggleShopPin(itemId, forceValue = null) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;
    const prev = this.state.items[idx];
    const nextPinned = forceValue !== null ? Boolean(forceValue) : !prev.pinnedToShop;
    const updated = {
      ...prev,
      pinnedToShop: nextPinned,
      inCart: nextPinned ? prev.inCart : (computeStockStatus(prev) === 'OK' ? false : prev.inCart),
      updatedAt: new Date().toISOString()
    };
    this.state.items[idx] = updated;
    this.enqueueOp({
      type: 'TOGGLE_SHOP_PIN',
      itemId,
      pinnedToShop: updated.pinnedToShop,
      inCart: updated.inCart
    });
    return updated;
  }

  toggleInCart(itemId, buyQtyOverride = undefined) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;
    const prev = this.state.items[idx];
    const nextInCart = buyQtyOverride !== undefined && prev.inCart ? true : !prev.inCart;
    const nextBuyQty = buyQtyOverride !== undefined ? roundQty(buyQtyOverride) : prev.buyQtyOverride;

    const updated = {
      ...prev,
      inCart: nextInCart,
      buyQtyOverride: nextBuyQty,
      updatedAt: new Date().toISOString()
    };
    this.state.items[idx] = updated;
    this.enqueueOp({
      type: 'TOGGLE_IN_CART',
      itemId,
      inCart: updated.inCart,
      buyQtyOverride: updated.buyQtyOverride
    });
    return updated;
  }

  setBuyQtyOverride(itemId, buyQty) {
    const idx = this.state.items.findIndex((i) => i.id === itemId);
    if (idx < 0) return null;
    const prev = this.state.items[idx];
    const cleanQty = Math.max(0.5, roundQty(buyQty));
    const updated = {
      ...prev,
      buyQtyOverride: cleanQty,
      updatedAt: new Date().toISOString()
    };
    this.state.items[idx] = updated;
    this.enqueueOp({
      type: 'TOGGLE_IN_CART',
      itemId,
      inCart: updated.inCart,
      buyQtyOverride: cleanQty
    });
    return updated;
  }

  completeShopRestock(restockEntries = null) {
    // restockEntries: optional [{ itemId, addQty }]; defaults to all items with inCart === true
    const entries =
      restockEntries ||
      this.state.items
        .filter((i) => i.inCart)
        .map((i) => ({
          itemId: i.id,
          addQty: suggestedBuyQty(i)
        }));

    if (!entries.length) return 0;
    const now = new Date().toISOString();
    const applied = [];

    for (const entry of entries) {
      const idx = this.state.items.findIndex((i) => i.id === entry.itemId);
      if (idx < 0) continue;
      const addQty = roundQty(Number(entry.addQty) || 0);
      if (addQty <= 0) continue;

      const prev = this.state.items[idx];
      const prevQty = Number(prev.qty) || 0;
      const nextQty = roundQty(prevQty + addQty);
      const updated = {
        ...prev,
        qty: nextQty,
        inCart: false,
        pinnedToShop: false,
        buyQtyOverride: null,
        openStatus: prevQty <= 0 ? 'sealed' : prev.openStatus,
        updatedAt: now
      };
      this.state.items[idx] = updated;
      applied.push({ itemId: updated.id, addQty });

      this.recordActivity({
        action: 'Shop Restock',
        itemName: updated.name,
        prevQty,
        delta: addQty,
        newQty: nextQty,
        location: updated.location,
        note: `Bought +${addQty} ${updated.unit}${updated.store && updated.store !== 'Any Store' ? ' (' + updated.store + ')' : ''}`
      });
    }

    if (applied.length > 0) {
      this.enqueueOp({
        type: 'COMPLETE_SHOP',
        restocks: applied
      });
    }
    return applied.length;
  }

  addMetaOption(listKey, value) {
    const clean = String(value || '').trim();
    if (!clean || !Array.isArray(this.state.meta[listKey])) return false;
    if (this.state.meta[listKey].some((v) => v.toLowerCase() === clean.toLowerCase())) {
      return false;
    }
    this.state.meta[listKey].push(clean);
    this.enqueueOp({
      type: 'UPSERT_META',
      meta: structuredClone(this.state.meta)
    });
    return true;
  }

  removeMetaOption(listKey, value) {
    if (!Array.isArray(this.state.meta[listKey])) return false;
    this.state.meta[listKey] = this.state.meta[listKey].filter((v) => v !== value);
    this.enqueueOp({
      type: 'UPSERT_META',
      meta: structuredClone(this.state.meta)
    });
    return true;
  }

  importBulkItems(incomingItems, mode = 'merge') {
    const normalizedList = incomingItems.map(normalizeItem).filter((i) => i.name);
    if (!normalizedList.length) return 0;

    if (mode === 'replace') {
      this.state.items = normalizedList;
    } else {
      const byIdOrName = new Map();
      this.state.items.forEach((it) => {
        byIdOrName.set(it.id, it);
        byIdOrName.set(`name:${it.name.toLowerCase().trim()}`, it);
      });

      for (const item of normalizedList) {
        const match = byIdOrName.get(item.id) || byIdOrName.get(`name:${item.name.toLowerCase().trim()}`);
        if (match) {
          const idx = this.state.items.findIndex((x) => x.id === match.id);
          if (idx >= 0) {
            this.state.items[idx] = {
              ...match,
              ...item,
              id: match.id,
              updatedAt: new Date().toISOString()
            };
          }
        } else {
          this.state.items.push(item);
        }
        if (item.category && !this.state.meta.categories.includes(item.category)) {
          this.state.meta.categories.push(item.category);
        }
        if (item.location && !this.state.meta.locations.includes(item.location)) {
          this.state.meta.locations.push(item.location);
        }
        if (item.store && !this.state.meta.stores.includes(item.store)) {
          this.state.meta.stores.push(item.store);
        }
        if (item.unit && !this.state.meta.units.includes(item.unit)) {
          this.state.meta.units.push(item.unit);
        }
      }
    }

    this.recordActivity({
      action: 'Imported Excel',
      itemName: `${normalizedList.length} items`,
      prevQty: '',
      delta: normalizedList.length,
      newQty: this.state.items.length,
      location: 'Spreadsheet Import',
      note: mode === 'replace' ? 'Replaced local list' : 'Merged into household inventory'
    });

    this.enqueueOp({
      type: 'FULL_SEED',
      items: structuredClone(this.state.items),
      meta: structuredClone(this.state.meta)
    });

    return normalizedList.length;
  }

  updateSyncConfig(partial) {
    this.state.sync = {
      ...this.state.sync,
      ...partial
    };
    if (!this.state.sync.scriptUrl) {
      this.state.sync.status = 'unconfigured';
    } else if (this.state.sync.status === 'unconfigured') {
      this.state.sync.status = 'idle';
    }
    this.notify();
  }

  setSyncRuntimeStatus(status, extra = {}) {
    this.state.sync = {
      ...this.state.sync,
      status,
      ...extra
    };
    this.notify();
  }

  /**
   * Reconciles authoritative snapshot returned by Google Apps Script while preserving
   * any new local operations queued AFTER a push started.
   */
  applyServerSnapshot(snapshot, completedOpIds = []) {
    if (completedOpIds.length > 0) {
      const doneSet = new Set(completedOpIds);
      this.state.outbox = this.state.outbox.filter((op) => !doneSet.has(op.opId));
    }

    if (Array.isArray(snapshot.items)) {
      let nextItems = snapshot.items.map(normalizeItem);

      // Replay any still-pending local outbox ops optimistically on top so in-flight taps never flicker
      for (const pendingOp of this.state.outbox) {
        nextItems = applyLocalOpPreview(nextItems, pendingOp);
      }

      this.state.items = nextItems;
    }

    if (snapshot.meta) {
      this.state.meta = {
        categories: mergeUniqueList(this.state.meta.categories, snapshot.meta.categories),
        locations: mergeUniqueList(this.state.meta.locations, snapshot.meta.locations),
        stores: mergeUniqueList(this.state.meta.stores, snapshot.meta.stores),
        units: mergeUniqueList(this.state.meta.units, snapshot.meta.units)
      };
    }

    if (Array.isArray(snapshot.activity) && snapshot.activity.length > 0) {
      const byId = new Map();
      [...snapshot.activity, ...this.state.activity].forEach((a) => {
        if (a && a.id && !byId.has(a.id)) {
          byId.set(a.id, a);
        }
      });
      this.state.activity = Array.from(byId.values())
        .sort((a, b) => String(b.ts || '').localeCompare(String(a.ts || '')))
        .slice(0, 150);
    }

    this.state.sync = {
      ...this.state.sync,
      sheetName: snapshot.sheetName || this.state.sync.sheetName,
      revision: Number(snapshot.revision ?? this.state.sync.revision),
      lastSyncedAt: new Date().toISOString(),
      hasCompletedInitialSeed: true,
      status: 'idle',
      lastError: ''
    };

    this.notify();
  }
}

function applyLocalOpPreview(items, op) {
  const list = [...items];
  if (op.type === 'ADJUST_QTY') {
    const idx = list.findIndex((i) => i.id === op.itemId);
    if (idx >= 0) {
      list[idx] = {
        ...list[idx],
        qty: roundQty(Math.max(0, (Number(list[idx].qty) || 0) + (Number(op.delta) || 0))),
        openStatus: op.openStatus || list[idx].openStatus
      };
    }
  } else if (op.type === 'SET_QTY') {
    const idx = list.findIndex((i) => i.id === op.itemId);
    if (idx >= 0) {
      list[idx] = { ...list[idx], qty: roundQty(op.qty), openStatus: op.openStatus || list[idx].openStatus };
    }
  } else if (op.type === 'UPSERT_ITEM' && op.item) {
    const idx = list.findIndex((i) => i.id === op.item.id);
    if (idx >= 0) list[idx] = normalizeItem(op.item);
    else list.unshift(normalizeItem(op.item));
  } else if (op.type === 'DELETE_ITEM') {
    return list.filter((i) => i.id !== op.itemId);
  } else if (op.type === 'TOGGLE_IN_CART') {
    const idx = list.findIndex((i) => i.id === op.itemId);
    if (idx >= 0) {
      list[idx] = { ...list[idx], inCart: op.inCart, buyQtyOverride: op.buyQtyOverride ?? list[idx].buyQtyOverride };
    }
  } else if (op.type === 'TOGGLE_SHOP_PIN') {
    const idx = list.findIndex((i) => i.id === op.itemId);
    if (idx >= 0) {
      list[idx] = { ...list[idx], pinnedToShop: op.pinnedToShop, inCart: op.inCart ?? list[idx].inCart };
    }
  } else if (op.type === 'SET_OPEN_STATUS') {
    const idx = list.findIndex((i) => i.id === op.itemId);
    if (idx >= 0) {
      list[idx] = { ...list[idx], openStatus: op.openStatus };
    }
  } else if (op.type === 'COMPLETE_SHOP' && Array.isArray(op.restocks)) {
    for (const r of op.restocks) {
      const idx = list.findIndex((i) => i.id === r.itemId);
      if (idx >= 0) {
        list[idx] = {
          ...list[idx],
          qty: roundQty((Number(list[idx].qty) || 0) + (Number(r.addQty) || 0)),
          inCart: false,
          pinnedToShop: false,
          buyQtyOverride: null
        };
      }
    }
  }
  return list;
}

export function normalizeItem(raw) {
  const category = String(raw.category || raw['Category'] || 'Kitchen & Dishwashing').trim();
  const qty = roundQty(Number(raw.qty ?? raw['Current Qty'] ?? 0));
  const minQty = roundQty(Number(raw.minQty ?? raw['Min Threshold'] ?? 1));
  const targetRaw = Number(raw.targetQty ?? raw['Target Par']);
  const targetQty = Number.isFinite(targetRaw) && targetRaw >= minQty ? roundQty(targetRaw) : Math.max(1, minQty + 1);
  const openRaw = String(raw.openStatus || raw['Open Status'] || 'sealed').toLowerCase();
  const openStatus = ['sealed', 'full', 'half', 'low'].includes(openRaw)
    ? openRaw
    : openRaw.includes('nearly') || openRaw.includes('low')
      ? 'low'
      : openRaw.includes('half')
        ? 'half'
        : openRaw.includes('full') || openRaw.includes('open')
          ? 'full'
          : 'sealed';

  return {
    id: String(raw.id || raw['Item ID'] || makeId('itm')).trim(),
    name: String(raw.name || raw['Item Name'] || '').trim(),
    icon: String(raw.icon || raw['Icon'] || getCategoryIcon(category)).trim() || '📦',
    category,
    location: String(raw.location || raw['Location'] || 'Kitchen Pantry').trim(),
    qty,
    unit: String(raw.unit || raw['Unit'] || 'packs').trim(),
    openStatus: qty <= 0 ? 'sealed' : openStatus,
    minQty,
    targetQty,
    pinnedToShop: parseBool(raw.pinnedToShop ?? raw['Pin To Shop']),
    inCart: parseBool(raw.inCart ?? raw['In Cart']),
    buyQtyOverride:
      raw.buyQtyOverride !== null && raw.buyQtyOverride !== undefined && raw.buyQtyOverride !== ''
        ? roundQty(Number(raw.buyQtyOverride))
        : null,
    store: String(raw.store || raw['Preferred Store'] || 'Any Store').trim(),
    targetPrice:
      raw.targetPrice !== '' && raw.targetPrice !== null && raw.targetPrice !== undefined && Number(raw.targetPrice) > 0
        ? Math.round(Number(raw.targetPrice) * 100) / 100
        : raw['Target Price ($)'] && Number(raw['Target Price ($)']) > 0
          ? Math.round(Number(raw['Target Price ($)']) * 100) / 100
          : '',
    notes: String(raw.notes ?? raw['Brand / Notes'] ?? '').trim(),
    barcode: String(raw.barcode ?? raw['Barcode'] ?? '').trim(),
    expiryDate: normalizeDateStr(raw.expiryDate ?? raw['Expiry Date'] ?? ''),
    updatedAt: String(raw.updatedAt || raw['Updated At'] || new Date().toISOString())
  };
}

function parseBool(v) {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  const s = String(v || '').trim().toLowerCase();
  return s === 'true' || s === 'yes' || s === '1' || s === 'y' || s === 'checked';
}

function normalizeDateStr(v) {
  if (!v) return '';
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const d = new Date(s);
  if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
  return '';
}

function mergeUniqueList(base = [], extra = []) {
  const seen = new Set();
  const out = [];
  for (const val of [...(base || []), ...(extra || [])]) {
    const clean = String(val || '').trim();
    if (!clean) continue;
    const key = clean.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      out.push(clean);
    }
  }
  return out;
}

export const store = new HouseholdStore();
