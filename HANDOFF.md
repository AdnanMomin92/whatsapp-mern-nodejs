# Commodity Price Tracker — Handoff

## What This Is
A single-page web app for collecting and visualizing commodity wholesale & retail price trends over time. Firebase Firestore for storage, Chart.js for charts, SheetJS for Excel export. No backend, no auth, no build step.

## Status
**Code is 100% complete.** Push these 3 files to this repo and enable GitHub Pages.

## Your Task
1. Push `index.html`, `firebase-config.js`, `.gitignore` (contents below) to the `main` branch
2. Enable GitHub Pages: Settings → Pages → Source: `main` branch, `/ (root)` → Save
3. Live URL will be: `https://adnanmomin92.github.io/commodity-price-tracker/`

---

## File 1: `firebase-config.js`

```js
const FIREBASE_CONFIG = {
  apiKey:            "YOUR_API_KEY",
  authDomain:        "YOUR_PROJECT_ID.firebaseapp.com",
  projectId:         "YOUR_PROJECT_ID",
  storageBucket:     "YOUR_PROJECT_ID.appspot.com",
  messagingSenderId: "YOUR_SENDER_ID",
  appId:             "YOUR_APP_ID"
};
```

---

## File 2: `index.html`

```html
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Commodity Price Tracker</title>
  <script src="./firebase-config.js"></script>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.4/dist/chart.umd.min.js"></script>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <style>
    *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; background: #f0f2f5; color: #1a1a2e; min-height: 100vh; display: flex; flex-direction: column; }
    header { background: linear-gradient(135deg, #1a73e8 0%, #0d47a1 100%); color: #fff; padding: 1.1rem 2rem; box-shadow: 0 2px 8px rgba(0,0,0,0.18); }
    header h1 { font-size: 1.4rem; font-weight: 700; }
    header p { font-size: 0.82rem; opacity: 0.85; margin-top: 0.2rem; }
    main { flex: 1; display: grid; grid-template-columns: 340px 1fr; gap: 1.5rem; padding: 1.5rem 2rem; max-width: 1400px; width: 100%; margin: 0 auto; }
    .card { background: #fff; border-radius: 10px; box-shadow: 0 1px 4px rgba(0,0,0,0.1); padding: 1.4rem 1.6rem; }
    .card h2 { font-size: 1rem; font-weight: 700; color: #1a73e8; margin-bottom: 1.1rem; padding-bottom: 0.6rem; border-bottom: 2px solid #e8f0fe; }
    #entry-form { display: flex; flex-direction: column; gap: 0.85rem; }
    #entry-form label { display: flex; flex-direction: column; gap: 0.3rem; font-size: 0.82rem; font-weight: 600; color: #555; }
    #entry-form label span.optional { font-weight: 400; color: #999; }
    #entry-form input { padding: 0.5rem 0.7rem; border: 1.5px solid #d0d7e2; border-radius: 6px; font-size: 0.95rem; color: #1a1a2e; transition: border-color 0.15s; background: #fff; }
    #entry-form input:focus { outline: none; border-color: #1a73e8; box-shadow: 0 0 0 3px rgba(26,115,232,0.12); }
    #entry-form input[type="number"] { -moz-appearance: textfield; }
    #entry-form input[type="number"]::-webkit-inner-spin-button { display: none; }
    #submit-btn { margin-top: 0.3rem; padding: 0.65rem 1.2rem; background: #1a73e8; color: #fff; border: none; border-radius: 6px; font-size: 0.95rem; font-weight: 600; cursor: pointer; transition: background 0.15s, transform 0.1s; }
    #submit-btn:hover:not(:disabled) { background: #1558b0; }
    #submit-btn:disabled { background: #a0b8e8; cursor: not-allowed; }
    #form-status { font-size: 0.83rem; min-height: 1.2rem; margin-top: -0.3rem; }
    #chart-section { display: flex; flex-direction: column; gap: 1rem; }
    #filters { display: flex; gap: 1rem; flex-wrap: wrap; }
    #filters label { display: flex; flex-direction: column; gap: 0.3rem; font-size: 0.82rem; font-weight: 600; color: #555; flex: 1; min-width: 160px; }
    #filters select { padding: 0.45rem 0.7rem; border: 1.5px solid #d0d7e2; border-radius: 6px; font-size: 0.92rem; color: #1a1a2e; background: #fff; cursor: pointer; }
    #filters select:focus { outline: none; border-color: #1a73e8; }
    #chart-card { flex: 1; }
    #chart-wrapper { position: relative; height: 380px; }
    #empty-state { display: none; text-align: center; padding: 3rem 1rem; color: #aaa; font-size: 0.95rem; }
    #empty-state svg { width: 48px; height: 48px; margin-bottom: 0.8rem; opacity: 0.35; }
    footer { padding: 1rem 2rem 1.5rem; display: flex; justify-content: center; }
    #export-btn { padding: 0.7rem 2rem; background: #fff; color: #1a73e8; border: 2px solid #1a73e8; border-radius: 6px; font-size: 0.95rem; font-weight: 600; cursor: pointer; }
    #export-btn:hover { background: #e8f0fe; }
    #loading-overlay { position: fixed; inset: 0; background: rgba(255,255,255,0.75); display: flex; align-items: center; justify-content: center; z-index: 100; font-size: 1rem; color: #1a73e8; font-weight: 600; gap: 0.6rem; }
    .spinner { width: 20px; height: 20px; border: 3px solid #d0e4fd; border-top-color: #1a73e8; border-radius: 50%; animation: spin 0.7s linear infinite; }
    @keyframes spin { to { transform: rotate(360deg); } }
    #loading-overlay.hidden { display: none; }
    @media (max-width: 820px) { main { grid-template-columns: 1fr; padding: 1rem; } #chart-wrapper { height: 300px; } }
  </style>
</head>
<body>
  <div id="loading-overlay"><div class="spinner"></div>Loading data&hellip;</div>
  <header>
    <h1>Commodity Price Tracker</h1>
    <p>Track wholesale &amp; retail price trends over time</p>
  </header>
  <main>
    <div class="card">
      <h2>Add Price Entry</h2>
      <form id="entry-form" novalidate>
        <label>Item Name
          <input id="itemName" list="itemName-list" placeholder="e.g. Wheat, Sugar, Rice" required autocomplete="off">
          <datalist id="itemName-list"></datalist>
        </label>
        <label>Wholesale Price
          <input id="wholesalePrice" type="number" min="0" step="0.01" placeholder="0.00" required>
        </label>
        <label>Retail Price
          <input id="retailPrice" type="number" min="0" step="0.01" placeholder="0.00" required>
        </label>
        <label>Location / City
          <input id="location" list="location-list" placeholder="e.g. Karachi, Lahore" required autocomplete="off">
          <datalist id="location-list"></datalist>
        </label>
        <label>Vendor Name <span class="optional">(optional)</span>
          <input id="vendorName" placeholder="e.g. Al-Noor Traders" autocomplete="off">
        </label>
        <button type="submit" id="submit-btn">Save Entry</button>
        <div id="form-status"></div>
      </form>
    </div>
    <div id="chart-section">
      <div class="card">
        <h2>Price Trends</h2>
        <div id="filters">
          <label>Filter by Item
            <select id="filter-item"><option value="">— All Items —</option></select>
          </label>
          <label>Filter by Location
            <select id="filter-location"><option value="">— All Locations —</option></select>
          </label>
        </div>
      </div>
      <div class="card" id="chart-card">
        <div id="empty-state">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5">
            <path stroke-linecap="round" stroke-linejoin="round" d="M3 13.5l5-5 4 4 5-6 4 3"/>
          </svg>
          <div>No data yet. Add an entry to see the chart.</div>
        </div>
        <div id="chart-wrapper"><canvas id="priceChart"></canvas></div>
      </div>
    </div>
  </main>
  <footer>
    <button id="export-btn">&#11015; Export All Data to Excel (.xlsx)</button>
  </footer>
  <script type="module">
    import { initializeApp } from "https://www.gstatic.com/firebasejs/10.14.1/firebase-app.js";
    import { getFirestore, collection, addDoc, getDocs, serverTimestamp, query, orderBy }
      from "https://www.gstatic.com/firebasejs/10.14.1/firebase-firestore.js";

    const app = initializeApp(window.FIREBASE_CONFIG);
    const db  = getFirestore(app);
    let allDocs = [], chartInst = null;

    const overlay      = document.getElementById("loading-overlay");
    const formStatus   = document.getElementById("form-status");
    const submitBtn    = document.getElementById("submit-btn");
    const filterItem   = document.getElementById("filter-item");
    const filterLoc    = document.getElementById("filter-location");
    const emptyState   = document.getElementById("empty-state");
    const chartWrapper = document.getElementById("chart-wrapper");

    document.addEventListener("DOMContentLoaded", async () => {
      await loadAllData();
      renderChart();
      bindFormSubmit();
      filterItem.addEventListener("change", renderChart);
      filterLoc.addEventListener("change", renderChart);
      document.getElementById("export-btn").addEventListener("click", exportExcel);
      overlay.classList.add("hidden");
    });

    async function loadAllData() {
      const q = query(collection(db, "prices"), orderBy("timestamp", "asc"));
      const snap = await getDocs(q);
      allDocs = snap.docs.map(d => ({ id: d.id, ...d.data() }));
      const items = [...new Set(allDocs.map(d => d.itemName).filter(Boolean))].sort();
      const locs  = [...new Set(allDocs.map(d => d.location).filter(Boolean))].sort();
      document.getElementById("itemName-list").innerHTML = items.map(v => `<option value="${esc(v)}">`).join("");
      document.getElementById("location-list").innerHTML = locs.map(v => `<option value="${esc(v)}">`).join("");
      const pi = filterItem.value, pl = filterLoc.value;
      filterItem.innerHTML = `<option value="">— All Items —</option>` + items.map(v => `<option value="${esc(v)}">${esc(v)}</option>`).join("");
      filterLoc.innerHTML  = `<option value="">— All Locations —</option>` + locs.map(v => `<option value="${esc(v)}">${esc(v)}</option>`).join("");
      filterItem.value = pi; filterLoc.value = pl;
    }

    function renderChart() {
      let filtered = allDocs;
      if (filterItem.value) filtered = filtered.filter(d => d.itemName === filterItem.value);
      if (filterLoc.value)  filtered = filtered.filter(d => d.location  === filterLoc.value);
      const dayMap = {};
      for (const doc of filtered) {
        const ts  = doc.timestamp?.toDate ? doc.timestamp.toDate() : new Date(doc.timestamp);
        const day = ts.toISOString().slice(0, 10);
        dayMap[day] = { wholesale: doc.wholesalePrice, retail: doc.retailPrice };
      }
      const days = Object.keys(dayMap).sort();
      const hasData = days.length > 0;
      emptyState.style.display   = hasData ? "none"  : "block";
      chartWrapper.style.display = hasData ? "block" : "none";
      if (chartInst) { chartInst.destroy(); chartInst = null; }
      if (!hasData) return;
      chartInst = new Chart(document.getElementById("priceChart").getContext("2d"), {
        type: "line",
        data: {
          labels: days,
          datasets: [
            { label: "Wholesale Price", data: days.map(d => dayMap[d].wholesale), borderColor: "#1a73e8", backgroundColor: "rgba(26,115,232,0.08)", tension: 0.3, fill: true, pointRadius: 5, pointHoverRadius: 7 },
            { label: "Retail Price",    data: days.map(d => dayMap[d].retail),    borderColor: "#e8710a", backgroundColor: "rgba(232,113,10,0.08)",  tension: 0.3, fill: true, pointRadius: 5, pointHoverRadius: 7 }
          ]
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          interaction: { mode: "index", intersect: false },
          plugins: { legend: { position: "top" }, tooltip: { callbacks: { label: c => ` ${c.dataset.label}: ${Number(c.parsed.y).toLocaleString()}` } } },
          scales: {
            x: { title: { display: true, text: "Date" }, ticks: { maxRotation: 45, autoSkipPadding: 10 } },
            y: { title: { display: true, text: "Price" }, beginAtZero: false, ticks: { callback: v => Number(v).toLocaleString() } }
          }
        }
      });
    }

    function bindFormSubmit() {
      document.getElementById("entry-form").addEventListener("submit", async (e) => {
        e.preventDefault();
        const itemName       = document.getElementById("itemName").value.trim();
        const wholesalePrice = parseFloat(document.getElementById("wholesalePrice").value);
        const retailPrice    = parseFloat(document.getElementById("retailPrice").value);
        const location       = document.getElementById("location").value.trim();
        const vendorName     = document.getElementById("vendorName").value.trim();
        if (!itemName || isNaN(wholesalePrice) || isNaN(retailPrice) || !location) {
          return setStatus("Please fill in all required fields.", "red");
        }
        submitBtn.disabled = true;
        setStatus("Saving…", "#888");
        try {
          await addDoc(collection(db, "prices"), { itemName, wholesalePrice, retailPrice, location, vendorName, timestamp: serverTimestamp() });
          setStatus("Saved successfully!", "green");
          e.target.reset();
          await loadAllData();
          renderChart();
        } catch (err) {
          setStatus("Error: " + err.message, "red");
        } finally {
          submitBtn.disabled = false;
        }
      });
    }

    function exportExcel() {
      if (!allDocs.length) { alert("No data to export yet."); return; }
      const rows = allDocs.map(d => ({
        "Item Name": d.itemName, "Wholesale Price": d.wholesalePrice,
        "Retail Price": d.retailPrice, "Location": d.location,
        "Vendor Name": d.vendorName || "",
        "Timestamp": d.timestamp?.toDate ? d.timestamp.toDate().toLocaleString() : ""
      }));
      const ws = XLSX.utils.json_to_sheet(rows);
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, "Prices");
      XLSX.writeFile(wb, `commodity-prices-${new Date().toISOString().slice(0,10)}.xlsx`);
    }

    function setStatus(msg, color) { formStatus.textContent = msg; formStatus.style.color = color; }
    function esc(s) { return s.replace(/&/g,"&amp;").replace(/"/g,"&quot;").replace(/</g,"&lt;"); }
  </script>
</body>
</html>
```

---

## File 3: `.gitignore`

```
# If you put real Firebase credentials in firebase-config.js,
# uncomment the line below to keep them out of version control:
# firebase-config.js
```

---

## Firestore Setup (user does this)
1. Go to console.firebase.google.com
2. Create project → Add Web app → copy config
3. Enable Firestore in test mode
4. Set rules: `allow read, write: if true;`
5. Replace placeholder values in `firebase-config.js`

## Data Model
Collection: `prices` | Fields: `itemName`, `wholesalePrice`, `retailPrice`, `location`, `vendorName`, `timestamp` (serverTimestamp)

## Key Behaviour
- Chart shows **last entry per day** per item+location
- Filters: Item + Location → updates chart live
- Export: all data → `.xlsx`
