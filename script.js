/* =====================================================
   PG NA Technical Support Team — ScoreCard Dashboard
   (Offline + Persistent Upload + Chart/Table View + Scrollable Table)
   ===================================================== */

/* ===== Dependencies ===== */
// <script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>

/* ===== Type Detection ===== */
function detectType(header) {
    const h = header.toLowerCase();
    if (h.includes("asa")) return "time";
    if (
      h.includes("%") ||
      h.includes("level") ||
      h.includes("rate") ||
      h.includes("compliance") ||
      h.includes("digitization") ||
      h.includes("crr")
    )
      return "percent";
    if (
      h.includes("score") ||
      h.includes("p95") ||
      h.includes("open case age") ||
      h.includes("resolved case time")
    )
      return "number";
    return "number";
  }
  
  /* ===== Excel Time Conversion ===== */
  function convertExcelTime(value) {
    if (value == null) return null;
    if (typeof value === "number") return Math.round(value * 86400);
    if (value instanceof Date)
      return (
        value.getHours() * 3600 +
        value.getMinutes() * 60 +
        value.getSeconds()
      );
    if (typeof value === "string" && value.includes(":")) {
      const parts = value.split(":").map(Number);
      if (parts.length === 3) return parts[0] * 3600 + parts[1] * 60 + parts[2];
      if (parts.length === 2) return parts[0] * 60 + parts[1];
    }
    return null;
  }
  
  /* ===== Parse Excel Data ===== */
  function parseExcelData(workbook) {
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true });
    const headers = raw[0];
    const dataRows = raw.slice(1);
  
    for (let r = 0; r < dataRows.length; r++) {
      for (let c = 0; c < headers.length; c++) {
        let val = dataRows[r][c];
        const header = headers[c];
        const type = detectType(header);
        if (val == null || val === "" || val === " ") continue;
  
        if (type === "time" && header.toLowerCase().includes("asa")) {
          dataRows[r][c] = convertExcelTime(val);
          continue;
        }
  
        if (type === "percent") {
          let num = parseFloat(val);
          if (!isNaN(num)) {
            if (num <= 1) num *= 100;
            dataRows[r][c] = num;
          }
          continue;
        }
  
        if (type === "number") {
          const num = parseFloat(val);
          if (!isNaN(num)) dataRows[r][c] = num;
        }
      }
    }
    return [headers, ...dataRows];
  }
  
  /* ===== Helper: Time Formatter ===== */
  function formatMMSS(seconds) {
    if (isNaN(seconds) || seconds === null || seconds === 0) return "0:00:00";
    const h = Math.floor(seconds / 3600);
    const m = Math.floor((seconds % 3600) / 60);
    const s = Math.floor(seconds % 60);
    return `${h}:${m.toString().padStart(2, "0")}:${s.toString().padStart(2, "0")}`;
  }
  
  /* ===== Categories ===== */
  const categories = {
    "Voice of Customer": ["CSAT Score", "CRR %"],
    "Voice Calls": ["Abandoned %", "Service Level %", "ASA"],
    "Utilization": ["Level 1", "Level 2"],
    "Audit Compliance": ["Compliance%"],
    "Case Resolution": [
      "Resolved Case Time",
      "Resolved < 1 day",
      "Resolved < 5 days",
      "Resolved P95",
      "Open Case Age",
    ],
    Digitization: ["Digitization %"],
  };
  
  const typeMap = {
    "CSAT Score": "number",
    "CRR %": "percent",
    "Abandoned %": "percent",
    "Service Level %": "percent",
    ASA: "time",
    "Level 1": "percent",
    "Level 2": "percent",
    "Compliance%": "percent",
    "Resolved Case Time": "number",
    "Resolved < 1 day": "percent",
    "Resolved < 5 days": "percent",
    "Resolved P95": "number",
    "Open Case Age": "number",
    "Digitization %": "percent",
  };
  
  /* ===== Globals ===== */
  let fullData = [];
  let currentView = "Weekly";
  let currentChartType = "line";
  
  /* ===== Week Mapping ===== */
  const monthMap = [
    { name: "Jan", range: [1, 5] },
    { name: "Feb", range: [6, 9] },
    { name: "Mar", range: [10, 13] },
    { name: "Apr", range: [14, 18] },
    { name: "May", range: [19, 22] },
    { name: "Jun", range: [23, 26] },
    { name: "Jul", range: [27, 31] },
    { name: "Aug", range: [32, 35] },
    { name: "Sep", range: [36, 40] },
    { name: "Oct", range: [41, 44] },
    { name: "Nov", range: [45, 48] },
    { name: "Dec", range: [49, 53] },
  ];
  const quarterMap = [
    { name: "Q1", range: [1, 13] },
    { name: "Q2", range: [14, 26] },
    { name: "Q3", range: [27, 39] },
    { name: "Q4", range: [40, 52] },
  ];
  
  /* ===== Core Helpers ===== */
  function detectTypeFromMap(metric) {
    return typeMap[metric] || "number";
  }
  function matchColumn(cat, metric, type) {
    let best = -1,
      bestScore = 0;
    fullData[0].forEach((header, idx) => {
      const norm = header.toLowerCase().trim();
      let score = 0;
      if (norm.includes(cat.toLowerCase())) score += 2;
      if (norm.includes(metric.toLowerCase().replace("%", ""))) score += 3;
      if (norm.includes(type.toLowerCase())) score += 1;
      if (score > bestScore) {
        bestScore = score;
        best = idx;
      }
    });
    return best;
  }
  
  /* ===== Compute Series ===== */
  function computeSeries(entIdx, nonIdx, metric) {
    const rows = fullData.slice(1);
    const type = detectTypeFromMap(metric);
    const weeklyData = rows
      .map((r) => {
        const week = parseInt(r[0]);
        let e = parseFloat(r[entIdx]);
        let n = parseFloat(r[nonIdx]);
        if (isNaN(week)) return null;
        if (type === "percent") {
          if (e != null && e <= 1) e *= 100;
          if (n != null && n <= 1) n *= 100;
        }
        return { week, entitled: e, nonEntitled: n };
      })
      .filter(Boolean);
  
    if (currentView === "Weekly")
      return weeklyData.map((d) => ({
        label: "W" + d.week,
        entitled: d.entitled,
        nonEntitled: d.nonEntitled,
      }));
  
    const map = currentView === "Monthly" ? monthMap : quarterMap;
    return map
      .map((m) => {
        const group = weeklyData.filter(
          (w) => w.week >= m.range[0] && w.week <= m.range[1]
        );
        if (!group.length) return null;
        const avgE =
          group.reduce((a, b) => a + (b.entitled || 0), 0) / group.length;
        const avgN =
          group.reduce((a, b) => a + (b.nonEntitled || 0), 0) / group.length;
        return { label: m.name, entitled: avgE, nonEntitled: avgN };
      })
      .filter(Boolean);
  }
  
  /* ===== Chart Renderer ===== */
  function drawChart(metric, series, container, type) {
    const div = document.createElement("div");
    div.className = "chart-card";
    div.innerHTML = `<h3>${metric}</h3><canvas></canvas>`;
    container.appendChild(div);
    const ctx = div.querySelector("canvas");
  
    new Chart(ctx, {
      type: currentChartType,
      data: {
        labels: series.map((s) => s.label),
        datasets: [
          {
            label: "Entitled",
            data: series.map((s) => s.entitled),
            borderColor: "#0052cc",
            backgroundColor: "#0052cc50",
            borderWidth: 2,
            fill: false,
            tension: 0,
            pointRadius: 2.5,
            pointHoverRadius: 4.5,
          },
          {
            label: "Non-Entitled",
            data: series.map((s) => s.nonEntitled),
            borderColor: "#e67e22",
            backgroundColor: "#e67e2250",
            borderWidth: 2,
            fill: false,
            tension: 0,
            pointRadius: 2.5,
            pointHoverRadius: 4.5,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        interaction: { mode: "index", intersect: false },
        plugins: {
          legend: { position: "bottom" },
          tooltip: {
            backgroundColor: "rgba(0, 82, 204, 0.9)",
            titleFont: { size: 13, weight: "bold" },
            bodyFont: { size: 12 },
            padding: 10,
            cornerRadius: 6,
            usePointStyle: true,
            callbacks: {
              label: (context) => {
                const val = context.parsed.y;
                if (val == null) return "";
                if (type === "percent") return `${context.dataset.label}: ${val.toFixed(1)}%`;
                if (type === "time") return `${context.dataset.label}: ${formatMMSS(val)}`;
                return `${context.dataset.label}: ${val.toFixed(2)}`;
              },
            },
          },
        },
        scales: {
          y: {
            beginAtZero: true,
            title: {
              display: true,
              text: type === "percent" ? "(%)" : type === "time" ? "(hh:mm:ss)" : "(value)",
              color: "#555",
              font: { size: 12, weight: "bold" },
            },
            ticks: {
              callback: (val) =>
                type === "percent"
                  ? val + "%"
                  : type === "time"
                  ? formatMMSS(val)
                  : val.toFixed(1),
            },
          },
        },
      },
    });
  }
  
/* ===== Show Category (Month-like Multi-Week Filter + Full Page Table) ===== */
async function showCategory(cat) {
    const container = document.getElementById("contentArea");
    container.innerHTML = "";
  
    const controls = document.createElement("div");
    controls.className = "view-controls";
    controls.innerHTML = `
      <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; width:100%;">
        <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap;">
          <label style="font-weight:600; color:#0052cc;">View:</label>
          <select id="viewSelect" class="view-select">
            <option value="Weekly" ${currentView === "Weekly" ? "selected" : ""}>Weekly</option>
            <option value="Monthly" ${currentView === "Monthly" ? "selected" : ""}>Monthly</option>
            <option value="Quarterly" ${currentView === "Quarterly" ? "selected" : ""}>Quarterly</option>
          </select>
          <label for="fileInput" class="upload-btn small">📤 Upload New Data</label>
          <input type="file" id="fileInput" accept=".xlsx" style="display:none;">
          <button id="clearSaved" class="clear-btn">🗑 Clear Saved File</button>
        </div>
        <div style="display:flex; align-items:center; gap:10px;">
          <button id="toggleView" class="chart-toggle">📋 Show Data Table</button>
          <button id="chartToggle" class="chart-toggle">
            Change to ${currentChartType === "line" ? "Bar" : "Line"} Graph
          </button>
        </div>
      </div>
      <div id="uploadSuccess" class="upload-success" style="display:none;">✅ Data updated successfully!</div>
    `;
    container.appendChild(controls);
  
    // === Event Listeners ===
    document.getElementById("viewSelect").onchange = (e) => {
      currentView = e.target.value;
      showCategory(cat);
    };
    document.getElementById("chartToggle").onclick = () => {
      currentChartType = currentChartType === "line" ? "bar" : "line";
      showCategory(cat);
    };
    document.getElementById("fileInput").onchange = async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      if (file.name !== "ScoreCard Weekly Data.xlsx") {
        alert("❌ File name must be exactly 'ScoreCard Weekly Data.xlsx'");
        return;
      }
      await handleFileUpload(file, cat);
    };
    document.getElementById("clearSaved").onclick = () => {
      localStorage.removeItem("lastExcelFile");
      alert("🗑 Saved file has been cleared. Please upload again.");
      location.reload();
    };
  
    const grid = document.createElement("div");
    grid.className = "chart-grid";
    container.appendChild(grid);
  
    // === Render Charts Initially ===
    for (const metric of categories[cat]) {
      const entIdx = matchColumn(cat, metric, "Entitled");
      const nonIdx = matchColumn(cat, metric, "Non-Entitled");
      if (entIdx === -1 || nonIdx === -1) continue;
      const type = detectTypeFromMap(metric);
      const series = computeSeries(entIdx, nonIdx, metric);
      drawChart(metric, series, grid, type);
    }
  
    // === Table Toggle ===
    let showingTable = false;
    document.getElementById("toggleView").addEventListener("click", () => {
      showingTable = !showingTable;
      const toggleBtn = document.getElementById("toggleView");
      grid.innerHTML = "";
  
      if (showingTable) {
        toggleBtn.textContent = "📈 Show Charts";
  
        // === Month-like Week Filter ===
        const filterWrapper = document.createElement("div");
        filterWrapper.className = "filter-wrapper";
        filterWrapper.innerHTML = `
          <div class="table-filter fixed-filter">
            <label style="font-weight:600; color:#0052cc;">Filter by Week Range:</label>
            <select id="weekFilter" class="view-select"></select>
            <button id="resetFilter" class="chart-toggle" style="padding:6px 12px;">Reset</button>
          </div>
        `;
        container.insertBefore(filterWrapper, grid);
  
        // === Create Table ===
        const tableContainer = document.createElement("div");
        tableContainer.className = "table-container";
  
        const table = document.createElement("table");
        table.className = "data-table";
  
        const headers = fullData[0];
        const rows = fullData.slice(1);
  
        // Fill week filter with month-like ranges
        const weekFilter = filterWrapper.querySelector("#weekFilter");
        const monthMap = [
          { name: "All Weeks", range: null },
          { name: "January (W1–5)", range: [1, 5] },
          { name: "February (W6–9)", range: [6, 9] },
          { name: "March (W10–13)", range: [10, 13] },
          { name: "April (W14–18)", range: [14, 18] },
          { name: "May (W19–22)", range: [19, 22] },
          { name: "June (W23–26)", range: [23, 26] },
          { name: "July (W27–31)", range: [27, 31] },
          { name: "August (W32–35)", range: [32, 35] },
          { name: "September (W36–40)", range: [36, 40] },
          { name: "October (W41–44)", range: [41, 44] },
          { name: "November (W45–48)", range: [45, 48] },
          { name: "December (W49–53)", range: [49, 53] },
        ];
  
        monthMap.forEach((m) => {
          const opt = document.createElement("option");
          opt.value = m.range ? `${m.range[0]}-${m.range[1]}` : "all";
          opt.textContent = m.name;
          weekFilter.appendChild(opt);
        });
  
        // Table header
        const thead = document.createElement("thead");
        const headRow = document.createElement("tr");
        headers.forEach((h) => {
          const th = document.createElement("th");
          th.textContent = h;
          th.style.whiteSpace = "normal";
          th.style.wordWrap = "break-word";
          th.style.maxWidth = "180px";
          headRow.appendChild(th);
        });
        thead.appendChild(headRow);
        table.appendChild(thead);
  
        // Table body
        const tbody = document.createElement("tbody");
        const renderRows = (filteredRows) => {
          tbody.innerHTML = "";
          filteredRows.forEach((row) => {
            const tr = document.createElement("tr");
            row.forEach((cell) => {
              const td = document.createElement("td");
              td.textContent =
                typeof cell === "number"
                  ? cell % 1 === 0
                    ? cell
                    : cell.toFixed(2)
                  : cell ?? "";
              tr.appendChild(td);
            });
            tbody.appendChild(tr);
          });
        };
        renderRows(rows);
  
        // === Apply Filter Logic ===
        weekFilter.addEventListener("change", () => {
          const value = weekFilter.value;
          if (value === "all") {
            renderRows(rows);
          } else {
            const [start, end] = value.split("-").map(Number);
            const filtered = rows.filter(
              (r) => r[0] >= start && r[0] <= end
            );
            renderRows(filtered);
          }
        });
  
        // Reset
        document.getElementById("resetFilter").addEventListener("click", () => {
          weekFilter.value = "all";
          renderRows(rows);
        });
  
        table.appendChild(tbody);
        tableContainer.appendChild(table);
        grid.appendChild(tableContainer);
      } else {
        document.querySelector(".filter-wrapper")?.remove();
        toggleBtn.textContent = "📋 Show Data Table";
        for (const metric of categories[cat]) {
          const entIdx = matchColumn(cat, metric, "Entitled");
          const nonIdx = matchColumn(cat, metric, "Non-Entitled");
          if (entIdx === -1 || nonIdx === -1) continue;
          const type = detectTypeFromMap(metric);
          const series = computeSeries(entIdx, nonIdx, metric);
          drawChart(metric, series, grid, type);
        }
      }
    });
  }
  
  
  
  /* ===== Handle Upload ===== */
  async function handleFileUpload(file, activeCat) {
    const arrayBuffer = await file.arrayBuffer();
    const workbook = XLSX.read(arrayBuffer, { type: "array" });
    fullData = parseExcelData(workbook);
  
    const base64String = btoa(
      new Uint8Array(arrayBuffer).reduce(
        (data, byte) => data + String.fromCharCode(byte),
        ""
      )
    );
    localStorage.setItem("lastExcelFile", base64String);
  
    showCategory(activeCat || "Voice of Customer");
    const success = document.getElementById("uploadSuccess");
    success.style.display = "block";
    setTimeout(() => (success.style.display = "none"), 3000);
  }
  
  /* ===== Load Stored Excel ===== */
  async function loadStoredFile() {
    const saved = localStorage.getItem("lastExcelFile");
    if (!saved) return null;
    const byteCharacters = atob(saved);
    const byteArray = new Uint8Array(byteCharacters.length);
    for (let i = 0; i < byteCharacters.length; i++)
      byteArray[i] = byteCharacters.charCodeAt(i);
    return XLSX.read(byteArray, { type: "array" });
  }
  
  /* ===== Init ===== */
  async function init() {
    const container = document.getElementById("contentArea");
    const storedWorkbook = await loadStoredFile();
  
    if (storedWorkbook) {
      fullData = parseExcelData(storedWorkbook);
      showCategory("Voice of Customer");
    } else {
      container.innerHTML = `
        <div class="view-controls" style="justify-content:center;">
          <label for="fileInput" class="upload-btn small">📤 Upload ScoreCard Weekly Data.xlsx</label>
          <input type="file" id="fileInput" accept=".xlsx" style="display:none;">
          <p style="color:#555; font-size:0.9rem; margin-top:10px;">Please upload <b>ScoreCard Weekly Data.xlsx</b> to view charts.</p>
        </div>
      `;
    }
  
    document.getElementById("fileInput")?.addEventListener("change", async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      if (file.name !== "ScoreCard Weekly Data.xlsx") {
        alert("❌ File name must be exactly 'ScoreCard Weekly Data.xlsx'");
        e.target.value = "";
        return;
      }
      await handleFileUpload(file, "Voice of Customer");
    });
  
    document.querySelectorAll("nav.tabs button").forEach((btn) => {
      btn.addEventListener("click", () => {
        if (fullData.length === 0) {
          alert("⚠️ Please upload the file first!");
          document
            .querySelectorAll("nav.tabs button")
            .forEach((b) => b.classList.remove("active"));
          document
            .querySelector('nav.tabs button[data-cat="Voice of Customer"]')
            .classList.add("active");
          return;
        }
        document
          .querySelectorAll("nav.tabs button")
          .forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        showCategory(btn.dataset.cat);
      });
    });
  }
  
  /* ===== Start ===== */
  init();
  