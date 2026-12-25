/**
 * Bi-Directional Google Drive Spreadsheet Sync Engine
 * - 800ms debounced atomic operation push with LockService server serialization
 * - Periodic background polling (30s default; 15s during active Shopping Mode)
 * - Immediate sync on phone unlock / tab focus (visibilitychange) & network reconnect
 * - Automatic 1-tap pairing URL (?sync=...) so the second phone connects in 2 seconds
 */

import { store } from './store.js';

const PUSH_DEBOUNCE_MS = 800;

class DriveSyncCoordinator {
  constructor() {
    this.pushTimer = null;
    this.pollTimer = null;
    this.inFlight = false;
    this.shoppingModeActive = false;
  }

  init() {
    // Check if opened via 2nd-phone instant pairing link (?sync=...)
    this.consumePairingQueryParam();

    // Trigger debounced push whenever local operations enter the outbox
    store.onOutboxEnqueued = () => {
      this.schedulePush();
    };

    // Lifecycle listeners for phone unlock, tab switch, and network recovery
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        this.syncNow({ silent: true });
        this.restartPolling();
      } else {
        this.stopPolling();
      }
    });

    window.addEventListener('focus', () => {
      this.syncNow({ silent: true });
    });

    window.addEventListener('online', () => {
      this.syncNow({ silent: false });
    });

    window.addEventListener('offline', () => {
      if (store.state.sync.scriptUrl) {
        store.setSyncRuntimeStatus('offline');
      }
    });

    // Initial sync & start regular polling
    if (store.state.sync.scriptUrl) {
      this.syncNow({ silent: true });
    }
    this.restartPolling();
  }

  consumePairingQueryParam() {
    try {
      const url = new URL(window.location.href);
      // Prefer #pair= hash fragment (never sent over HTTP or Referer headers!), fallback to ?sync=
      let syncParam = url.searchParams.get('sync') || '';
      let pinParam = url.searchParams.get('pin') || '';

      if (window.location.hash.startsWith('#pair=')) {
        const hashParams = new URLSearchParams(window.location.hash.slice(6));
        syncParam = hashParams.get('sync') || syncParam;
        pinParam = hashParams.get('pin') || pinParam;
      }

      if (syncParam && isValidAppsScriptUrl(syncParam)) {
        store.updateSyncConfig({
          scriptUrl: syncParam.trim(),
          syncPin: pinParam.trim(),
          revision: 0,
          hasCompletedInitialSeed: false,
          status: 'idle'
        });
        // Strip pairing parameters immediately so clean URL stays in address bar
        url.searchParams.delete('sync');
        url.searchParams.delete('pin');
        if (url.hash.startsWith('#pair=')) url.hash = '';
        window.history.replaceState({}, document.title, url.pathname + url.search + url.hash);
        this.pairedFromLink = true;
      }
    } catch (err) {
      console.warn('Could not parse pairing parameter:', err);
    }
  }

  setShoppingMode(isActive) {
    const next = Boolean(isActive);
    if (this.shoppingModeActive !== next) {
      this.shoppingModeActive = next;
      this.restartPolling();
    }
  }

  getEffectivePollMs() {
    const configuredSec = Math.max(10, Number(store.state.sync.pollSeconds) || 30);
    if (this.shoppingModeActive) {
      return Math.min(15, configuredSec) * 1000;
    }
    return configuredSec * 1000;
  }

  restartPolling() {
    this.stopPolling();
    if (!store.state.sync.scriptUrl || document.visibilityState === 'hidden') return;
    this.pollTimer = window.setInterval(() => {
      this.syncNow({ silent: true });
    }, this.getEffectivePollMs());
  }

  stopPolling() {
    if (this.pollTimer) {
      window.clearInterval(this.pollTimer);
      this.pollTimer = null;
    }
  }

  schedulePush() {
    if (!store.state.sync.scriptUrl) return;
    if (!navigator.onLine) {
      store.setSyncRuntimeStatus('offline');
      return;
    }
    if (this.pushTimer) {
      window.clearTimeout(this.pushTimer);
    }
    this.pushTimer = window.setTimeout(() => {
      this.pushTimer = null;
      this.syncNow({ silent: true });
    }, PUSH_DEBOUNCE_MS);
  }

  async testConnection(candidateUrl, candidatePin = '') {
    const cleanUrl = String(candidateUrl || '').trim();
    if (!isValidAppsScriptUrl(cleanUrl)) {
      return {
        ok: false,
        message: 'Enter a valid Google Apps Script Web App URL starting with https://script.google.com/macros/s/.../exec'
      };
    }

    try {
      const sep = cleanUrl.includes('?') ? '&' : '?';
      const pinQuery = candidatePin ? `&pin=${encodeURIComponent(candidatePin.trim())}` : '';
      const res = await fetch(`${cleanUrl}${sep}action=ping${pinQuery}&_t=${Date.now()}`, {
        method: 'GET',
        redirect: 'follow',
        headers: { Accept: 'application/json' }
      });

      if (!res.ok) {
        return {
          ok: false,
          message: `Google Apps Script returned HTTP ${res.status}. Check that "Who has access" is set to "Anyone".`
        };
      }

      const data = await res.json();
      if (data && data.status === 'success') {
        return {
          ok: true,
          sheetName: data.sheetName || 'Home_Inventory_Master',
          itemCount: Number(data.itemCount || 0),
          revision: Number(data.revision || 0),
          message: data.message || `Connected to "${data.sheetName}"!`
        };
      }
      return {
        ok: false,
        message: data?.message || 'Script responded with an unexpected payload.'
      };
    } catch (err) {
      return {
        ok: false,
        message:
          'Could not reach Web App URL. Make sure you deployed Code.gs as a Web App under simarpal1994@gmail.com with "Who has access: Anyone".'
      };
    }
  }

  async syncNow({ silent = false, forceFullPull = false } = {}) {
    const scriptUrl = store.state.sync.scriptUrl;
    if (!scriptUrl) {
      return { ok: false, reason: 'unconfigured' };
    }
    if (!navigator.onLine) {
      store.setSyncRuntimeStatus('offline');
      return { ok: false, reason: 'offline' };
    }
    if (this.inFlight) {
      this.pendingFollowUp = true;
      return { ok: true, reason: 'coalesced' };
    }

    this.inFlight = true;
    store.setSyncRuntimeStatus('syncing');

    try {
      const pendingOps = [...store.state.outbox];

      if (pendingOps.length > 0) {
        const pushResult = await this.pushOperations(scriptUrl, pendingOps);
        if (pushResult.ok) {
          return { ok: true, syncedOps: pendingOps.length };
        }
      }

      // Otherwise pull latest changes from Google Drive spreadsheet
      const pullResult = await this.pullFromDrive(scriptUrl, forceFullPull);
      return pullResult;
    } catch (err) {
      console.error('Drive sync error:', err);
      store.setSyncRuntimeStatus('error', {
        lastError: err.message || 'Sync connection failed'
      });
      return { ok: false, error: err.message };
    } finally {
      this.inFlight = false;
      if (this.pendingFollowUp || store.state.outbox.length > 0) {
        this.pendingFollowUp = false;
        if (store.state.outbox.length > 0) {
          this.schedulePush();
        }
      }
    }
  }

  async pushOperations(scriptUrl, opsToSend) {
    const payload = {
      action: 'applyOps',
      ops: opsToSend,
      pin: store.state.sync.syncPin || '',
      clientRevision: store.state.sync.revision
    };

    const opIds = opsToSend.map((o) => o.opId);

    try {
      // Use text/plain to skip CORS OPTIONS preflight while reading full JSON response on 302 redirect
      const res = await fetch(scriptUrl, {
        method: 'POST',
        mode: 'cors',
        redirect: 'follow',
        headers: {
          'Content-Type': 'text/plain;charset=utf-8'
        },
        body: JSON.stringify(payload)
      });

      if (res.ok) {
        const data = await res.json();
        if (data && data.status === 'success' && data.snapshot) {
          store.applyServerSnapshot(data.snapshot, opIds);
          return { ok: true };
        }
      }
    } catch (corsReadErr) {
      // Fallback for strict mobile WebViews that block reading cross-origin 302 POST responses:
      // send opaque POST, then immediately pull authoritative state via GET
      await fetch(scriptUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: {
          'Content-Type': 'text/plain;charset=utf-8'
        },
        body: JSON.stringify(payload)
      });

      const verify = await this.pullFromDrive(scriptUrl, true, opIds);
      if (verify.ok) {
        return { ok: true };
      }
    }

    throw new Error('Could not confirm write to Google Drive spreadsheet');
  }

  async pullFromDrive(scriptUrl, forceFull = false, completedOpIds = []) {
    const sep = scriptUrl.includes('?') ? '&' : '?';
    const sinceRev = forceFull ? 0 : Number(store.state.sync.revision || 0);
    const pin = store.state.sync.syncPin ? `&pin=${encodeURIComponent(store.state.sync.syncPin)}` : '';
    const pullUrl = `${scriptUrl}${sep}action=pull&sinceRevision=${sinceRev}${pin}&_t=${Date.now()}`;

    const res = await fetch(pullUrl, {
      method: 'GET',
      redirect: 'follow',
      headers: { Accept: 'application/json' }
    });

    if (!res.ok) {
      throw new Error(`HTTP ${res.status} when reading Google Sheet`);
    }

    const data = await res.json();
    if (!data || data.status !== 'success') {
      throw new Error(data?.message || 'Google Sheet returned an error');
    }

    // If the Google Sheet is completely blank on initial connection, seed it with our local inventory!
    if (
      data.snapshot &&
      Array.isArray(data.snapshot.items) &&
      data.snapshot.items.length === 0 &&
      !store.state.sync.hasCompletedInitialSeed &&
      store.state.items.length > 0
    ) {
      store.enqueueOp({
        type: 'FULL_SEED',
        items: structuredClone(store.state.items),
        meta: structuredClone(store.state.meta)
      });
      return { ok: true, seeded: true };
    }

    if (data.unchanged && completedOpIds.length === 0) {
      store.setSyncRuntimeStatus('idle', {
        lastSyncedAt: new Date().toISOString(),
        sheetName: data.sheetName || store.state.sync.sheetName,
        lastError: ''
      });
      return { ok: true, unchanged: true };
    }

    if (data.snapshot) {
      store.applyServerSnapshot(data.snapshot, completedOpIds);
    }

    return { ok: true };
  }

  buildPairingLink() {
    const scriptUrl = store.state.sync.scriptUrl;
    if (!scriptUrl) return '';
    const base = new URL(window.location.href);
    base.search = '';
    const hashParams = new URLSearchParams();
    hashParams.set('sync', scriptUrl);
    if (store.state.sync.syncPin) {
      hashParams.set('pin', store.state.sync.syncPin);
    }
    // Use #pair= fragment so credentials are NEVER sent in HTTP requests or logged by any web server
    base.hash = `pair=${hashParams.toString()}`;
    return base.toString();
  }
}

export function isValidAppsScriptUrl(url) {
  if (!url || typeof url !== 'string') return false;
  const trimmed = url.trim();
  return trimmed.startsWith('https://script.google.com/') && trimmed.includes('/exec');
}

export function formatSyncTimestamp(isoStr) {
  if (!isoStr) return 'Never';
  const diffSec = Math.max(0, Math.round((Date.now() - new Date(isoStr).getTime()) / 1000));
  if (diffSec < 10) return 'just now';
  if (diffSec < 60) return `${diffSec}s ago`;
  const diffMin = Math.floor(diffSec / 60);
  if (diffMin < 60) return `${diffMin}m ago`;
  const diffHr = Math.floor(diffMin / 60);
  return `${diffHr}h ago`;
}

export const syncEngine = new DriveSyncCoordinator();
