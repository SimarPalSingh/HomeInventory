# 🏠 HomeStock — Shared Household Inventory & Shopping Sync PWA

A mobile-first Progressive Web App (PWA) hosted for **$0 on GitHub Pages** and backed by a **live 2-way Google Drive spreadsheet (`simarpal1994@gmail.com`)** so both phones stay continuously in sync — preventing duplicate buys when stocked and catching essentials before they run out.

---

## ✨ Key Features

- **📱 Unified Multi-Phone Household State:** Both phones open straight into the exact same live household inventory and shopping list — zero logins or profile-switching needed.
- **🔄 Real-Time & Periodic 2-Way Google Drive Sync:**
  - **Concurrency-Safe:** Uses `LockService` + idempotent atomic operations (`ADJUST_QTY`, `UPSERT_ITEM`, `TOGGLE_IN_CART`, `COMPLETE_SHOP`) so simultaneous taps on two phones never overwrite each other.
  - **Spreadsheet Edits Sync Back Automatically:** Type new rows or edit quantities directly in the Google Drive spreadsheet on your laptop and both phones pick up the changes automatically.
  - **Regular Background Sync:** Polls every **30 seconds** while open (**15 seconds** in **Shopping Mode** for live aisle checkoffs), plus syncs immediately on phone unlock/focus and network reconnect.
  - **Automatic `.xlsx` Mirror in Drive:** Keeps an updated `Home_Inventory_Master.xlsx` file in the same Google Drive folder alongside the live Google Sheet, plus 1-tap `.xlsx` download/import in-app.
- **🫙 Open Container vs Sealed Backup Clarity:** Track whether your remaining bottle/pack is `All Sealed`, `1 Open (Full)`, `1 Open (~Half)`, or `1 Open (Nearly Out)` alongside `−0.5`, `−1`, and `+1` one-thumb steppers.
- **🛒 Shared Supermarket Shopping Mode:**
  - Auto-populates every `Out of Stock` and `Running Low` item + manually pinned 1/2-price specials.
  - Group by **Store** (`Woolworths`, `Coles`, `Costco`, `Aldi`, `Chemist Warehouse`, `Bunnings`, `Amazon AU`, + custom stores) or **Category / Aisle**.
  - Check items **In Trolley** (synced live across both phones) and tap **Restock Home** to automatically increment home inventory quantities.
- **➕ Unlimited Extensibility:** Add any new item, room/storage location, category, store, or unit anytime — even directly from an empty search query or barcode scan.
- **📶 Offline-First PWA:** Works inside supermarket mobile dead zones; queues taps locally and flushes them automatically once reception returns.

---

## ☁️ Step 1: Link Your Google Drive Spreadsheet (`simarpal1994@gmail.com`)

1. Sign into Google Drive using **`simarpal1994@gmail.com`**.
2. Upload **[`Home_Inventory_Master.xlsx`](./Home_Inventory_Master.xlsx)** to your Google Drive.
3. Double-click it → click **Open with Google Sheets** → click **File → Save as Google Sheets**.
4. In the Google Sheet top menu, click **Extensions → Apps Script**.
5. Replace the default editor contents with all code from **[`google_script/Code.gs`](./google_script/Code.gs)** and click **Save (💾)**.
6. Click **Deploy** (top right) → **New deployment**:
   - Click the gear icon next to *Select type* → choose **Web app**
   - **Description:** `HomeStock Sync API`
   - **Execute as:** `Me (simarpal1994@gmail.com)`
   - **Who has access:** `Anyone`
7. Click **Deploy**, authorize access when prompted, and **copy the generated Web App URL** (ends in `/exec`).

---

## 🌐 Step 2: Host Free on GitHub Pages

1. Create a new repository on GitHub under `SimarPalSingh` named **`HomeInventory`**.
2. Push this local repository (already initialized with `simarpal1994@gmail.com`):
   ```bash
   cd "/Users/simarsingh/Documents/Personal/Home Inventory"
   git push -u origin main
   ```
3. On GitHub, go to **Settings → Pages**:
   - Under **Build and deployment**, set **Source** to `Deploy from a branch`.
   - Select branch **`main`** and folder **`/ (root)`**, then click **Save**.
4. Within ~60 seconds your app will be live at:
   👉 **`https://simarpalsingh.github.io/HomeInventory/`**

---

## 📱 Step 3: Install on Both Phones & Pair in 2 Seconds

1. **On Phone 1:**
   - Open `https://simarpalsingh.github.io/HomeInventory/` in Safari (iPhone) or Chrome (Android).
   - Tap the **Drive Sync** tab → paste your Apps Script `/exec` URL → tap **Test & Save Connection**.
   - Tap **Share → Add to Home Screen** to install HomeStock as a full-screen app.
2. **On Phone 2 (Partner's Phone):**
   - Simply scan the **QR Code** displayed in Phone 1's **Drive Sync** tab (or tap **Share Pairing Link** to AirDrop / WhatsApp / iMessage it).
   - Phone 2 opens pre-connected to the exact same Google Drive spreadsheet! Tap **Share → Add to Home Screen** and you're both live.

---

## 💻 Local Development

```bash
cd "/Users/simarsingh/Documents/Personal/Home Inventory"

# Rebuild starter Excel workbook after editing js/defaultCatalog.js
node scripts/build_starter_xlsx.js

# Run local static server
python3 -m http.server 8090
```
