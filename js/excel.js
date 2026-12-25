/**
 * Client-Side Excel (.xlsx) & CSV Exporter / Importer
 * - Uses SheetJS (loaded lazily on demand & cached) to export a real multi-tab
 *   Home_Inventory_Master.xlsx workbook right from any phone or laptop browser,
 *   and parse uploaded .xlsx / .csv files into the shared household inventory.
 */

import {
  computeStockStatus,
  needsShopping,
  suggestedBuyQty,
  normalizeItem
} from './store.js';

const SHEETJS_CDN = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/xlsx.mjs';

let xlsxModulePromise = null;

async function loadSheetJS() {
  if (!xlsxModulePromise) {
    xlsxModulePromise = import(SHEETJS_CDN).catch((err) => {
      xlsxModulePromise = null;
      throw err;
    });
  }
  return xlsxModulePromise;
}

const OPEN_LABELS = {
  sealed: 'All Sealed',
  full: '1 Open (Full)',
  half: '1 Open (~Half)',
  low: '1 Open (Nearly Empty)'
};

export function buildWorkbookTables(state) {
  const inventoryRows = state.items.map((item) => {
    const status = computeStockStatus(item);
    return {
      'Item ID': item.id,
      'Item Name': item.name,
      'Icon': item.icon || '📦',
      'Category': item.category,
      'Location': item.location,
      'Current Qty': Number(item.qty) || 0,
      'Unit': item.unit,
      'Open Status': OPEN_LABELS[item.openStatus] || 'All Sealed',
      'Min Threshold': Number(item.minQty ?? 1),
      'Target Par': Number(item.targetQty ?? 2),
      'Stock Status': status === 'OUT' ? 'OUT OF STOCK' : status === 'LOW' ? 'RUNNING LOW' : 'STOCKED',
      'Pin To Shop': item.pinnedToShop ? 'TRUE' : 'FALSE',
      'In Cart': item.inCart ? 'TRUE' : 'FALSE',
      'Preferred Store': item.store || 'Any Store',
      'Target Price ($)': item.targetPrice !== '' && item.targetPrice !== null ? Number(item.targetPrice) : '',
      'Brand / Notes': item.notes || '',
      'Barcode': item.barcode || '',
      'Expiry Date': item.expiryDate || '',
      'Updated At': item.updatedAt || new Date().toISOString()
    };
  });

  const shoppingRows = state.items
    .filter((it) => needsShopping(it))
    .map((item) => {
      const status = computeStockStatus(item);
      const buyQty = suggestedBuyQty(item);
      const unitPrice = Number(item.targetPrice) || 0;
      return {
        'Priority': status === 'OUT' ? '1 - URGENT (OUT)' : status === 'LOW' ? '2 - LOW STOCK' : '3 - PINNED / SALE',
        'Item Name': item.name,
        'Category': item.category,
        'Location': item.location,
        'Current Qty': Number(item.qty) || 0,
        'Target Par': Number(item.targetQty ?? 2),
        'Suggested Buy Qty': buyQty,
        'Unit': item.unit,
        'Preferred Store': item.store || 'Any Store',
        'Target Price ($)': unitPrice > 0 ? unitPrice : '',
        'Est. Subtotal ($)': unitPrice > 0 ? Math.round(unitPrice * buyQty * 100) / 100 : '',
        'In Cart': item.inCart ? 'YES' : 'NO',
        'Brand / Notes': item.notes || ''
      };
    });

  const activityRows = (state.activity || []).map((act) => ({
    'Log ID': act.id,
    'Timestamp': act.ts,
    'Action': act.action,
    'Item Name': act.itemName,
    'Previous Qty': act.prevQty ?? '',
    'Change': act.delta ?? '',
    'New Qty': act.newQty ?? '',
    'Location': act.location || '',
    'Notes': act.note || ''
  }));

  const maxMetaLen = Math.max(
    state.meta.categories.length,
    state.meta.locations.length,
    state.meta.stores.length,
    state.meta.units.length,
    1
  );
  const metaRows = [];
  for (let i = 0; i < maxMetaLen; i++) {
    metaRows.push({
      'Categories': state.meta.categories[i] || '',
      'Locations': state.meta.locations[i] || '',
      'Stores': state.meta.stores[i] || '',
      'Units': state.meta.units[i] || '',
      'Sync Revision': i === 0 ? state.sync.revision || 1 : ''
    });
  }

  return { inventoryRows, shoppingRows, activityRows, metaRows };
}

export async function exportToExcelFile(state) {
  const { inventoryRows, shoppingRows, activityRows, metaRows } = buildWorkbookTables(state);

  try {
    const XLSX = await loadSheetJS();
    const wb = XLSX.utils.book_new();

    const wsInv = XLSX.utils.json_to_sheet(inventoryRows);
    wsInv['!cols'] = [
      { wch: 20 }, { wch: 28 }, { wch: 6 }, { wch: 24 }, { wch: 20 },
      { wch: 12 }, { wch: 10 }, { wch: 20 }, { wch: 14 }, { wch: 12 },
      { wch: 15 }, { wch: 12 }, { wch: 10 }, { wch: 18 }, { wch: 15 },
      { wch: 36 }, { wch: 16 }, { wch: 14 }, { wch: 24 }
    ];
    XLSX.utils.book_append_sheet(wb, wsInv, 'Inventory');

    const wsShop = XLSX.utils.json_to_sheet(
      shoppingRows.length > 0
        ? shoppingRows
        : [{ Priority: 'All stocked!', 'Item Name': 'No items currently running low', Category: '', Location: '', 'Current Qty': '', 'Target Par': '', 'Suggested Buy Qty': '', Unit: '', 'Preferred Store': '', 'Target Price ($)': '', 'Est. Subtotal ($)': '', 'In Cart': '', 'Brand / Notes': '' }]
    );
    wsShop['!cols'] = [
      { wch: 18 }, { wch: 28 }, { wch: 22 }, { wch: 18 }, { wch: 12 },
      { wch: 12 }, { wch: 16 }, { wch: 10 }, { wch: 18 }, { wch: 15 },
      { wch: 16 }, { wch: 10 }, { wch: 34 }
    ];
    XLSX.utils.book_append_sheet(wb, wsShop, 'Shopping_List');

    const wsAct = XLSX.utils.json_to_sheet(activityRows);
    wsAct['!cols'] = [
      { wch: 18 }, { wch: 24 }, { wch: 18 }, { wch: 26 },
      { wch: 12 }, { wch: 10 }, { wch: 10 }, { wch: 18 }, { wch: 36 }
    ];
    XLSX.utils.book_append_sheet(wb, wsAct, 'Activity_Log');

    const wsMeta = XLSX.utils.json_to_sheet(metaRows);
    wsMeta['!cols'] = [{ wch: 26 }, { wch: 22 }, { wch: 20 }, { wch: 14 }, { wch: 15 }];
    XLSX.utils.book_append_sheet(wb, wsMeta, 'Settings_Meta');

    const dateStamp = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `Home_Inventory_Master_${dateStamp}.xlsx`);
    return { ok: true, format: 'xlsx' };
  } catch (err) {
    // Offline fallback: export Inventory CSV if SheetJS CDN isn't cached yet
    const headers = Object.keys(inventoryRows[0] || {});
    const csvLines = [
      headers.join(','),
      ...inventoryRows.map((row) =>
        headers.map((h) => `"${String(row[h] ?? '').replace(/"/g, '""')}"`).join(',')
      )
    ];
    const blob = new Blob([csvLines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `Home_Inventory_Master_${new Date().toISOString().slice(0, 10)}.csv`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    return { ok: true, format: 'csv' };
  }
}

export async function parseImportedSpreadsheet(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (ext === 'csv') {
    const text = await file.text();
    const rows = parseCsvText(text);
    return rows.map(normalizeItem).filter((r) => r.name);
  }

  const XLSX = await loadSheetJS();
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const sheetName = wb.SheetNames.includes('Inventory') ? 'Inventory' : wb.SheetNames[0];
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { defval: '' });
  return rows.map(normalizeItem).filter((r) => r.name);
}

function parseCsvText(text) {
  const lines = text.split(/\r?\n/).filter((l) => l.trim());
  if (lines.length < 2) return [];
  const parseLine = (line) => {
    const out = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === ',' && !inQuotes) {
        out.push(cur);
        cur = '';
      } else {
        cur += ch;
      }
    }
    out.push(cur);
    return out;
  };
  const headers = parseLine(lines[0]).map((h) => h.trim());
  return lines.slice(1).map((l) => {
    const vals = parseLine(l);
    const obj = {};
    headers.forEach((h, idx) => {
      obj[h] = vals[idx] ?? '';
    });
    return obj;
  });
}
