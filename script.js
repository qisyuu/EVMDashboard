/* ==================================
   PG NA ScoreCard Multi-Tab Script
   ================================== */

// --- STATE MANAGEMENT ---
let currentView = "Overview";
// State for the Overview tab's controls
let overviewTimeView = 'Weekly';
let overviewChartType = 'line';

// --- DATA FETCHING ---
async function fetchData(endpoint) {
  try {
    const res = await fetch(`/data/${endpoint}`);
    if (!res.ok) {
      console.error(`Failed to fetch data from ${endpoint}:`, res.statusText);
      return [];
    }
    return await res.json();
  } catch (error) {
    console.error(`Error fetching ${endpoint} data:`, error);
    return [];
  }
}

// --- UI RENDERING ---

/**
 * Main router function to display content based on the active tab
 */
function renderContent() {
  const contentArea = document.getElementById("contentArea");
  contentArea.innerHTML = ""; // Clear previous content

  document.querySelectorAll('.nav-btn').forEach(btn => {
    btn.classList.toggle('active', btn.id === `btn${currentView}`);
  });

  switch (currentView) {
    case "Overview":
      renderOverview();
      break;
    case "Csat":
      renderDataTable("csat", "CSAT Data");
      break;
    case "Crr":
      renderDataTable("crr", "CRR Data");
      break;
  }
}

/**
 * Renders the main dashboard with charts and new controls
 * */
async function renderOverview() {
  const contentArea = document.getElementById("contentArea");

  // --- Create controls ---
  const controlsContainer = document.createElement('div');
  controlsContainer.className = 'overview-controls';
  controlsContainer.innerHTML = `
    <div class="control-group">
      <label for="timeViewSelect">View:</label>
      <select id="timeViewSelect">
        <option value="Weekly">Weekly</option>
        <option value="Monthly">Monthly</option>
        <option value="Quarterly">Quarterly</option>
      </select>
    </div>
    <button id="chartTypeToggle" class="control-button">View as Bar Chart</button>
  `;

  // --- Create category tabs ---
  const categoryNav = document.createElement('nav');
  categoryNav.className = 'category-tabs';
  categoryNav.innerHTML = `
    <button class="category-tab active" data-cat="Voice of Customer">Voice of Customer</button>
    <button class="category-tab" data-cat="Voice Calls">Voice Calls</button>
    <button class="category-tab" data-cat="Utilization">Utilization</button>
    <button class="category-tab" data-cat="Audit Compliance">Audit Compliance</button>
    <button class="category-tab" data-cat="Resolution">Resolution</button>
    <button class="category-tab" data-cat="Digitization">Digitization</button>
  `;

  // ✅ Now tabs first, controls second
  contentArea.appendChild(categoryNav);
  contentArea.appendChild(controlsContainer);

  const chartsContainer = document.createElement('div');
  chartsContainer.id = 'chartsContainer';
  contentArea.appendChild(chartsContainer);


/**
 * Renders a data table for CSAT or CRR
 */
async function renderDataTable(endpoint, title) {
  const contentArea = document.getElementById("contentArea");
  const tableData = await fetchData(endpoint);

  const container = document.createElement('div');
  container.className = 'table-container';
  
  if (!tableData || tableData.length === 0) {
    container.innerHTML = `<h2>${title}</h2><p>No data available for this view.</p>`;
    return contentArea.appendChild(container);
  }
  
  const headers = Object.keys(tableData[0]);
  container.innerHTML = `
    <h2>${title}</h2>
    <table>
      <thead><tr>${headers.map(h => `<th>${h}</th>`).join('')}</tr></thead>
      <tbody>${tableData.map(row => `<tr>${headers.map(h => `<td>${row[h]}</td>`).join('')}</tr>`).join('')}</tbody>
    </table>
  `;
  contentArea.appendChild(container);
}


// --- CHART HELPERS (for Overview tab) ---

/**
 * Processes raw data into Weekly, Monthly, or Quarterly aggregates.
 */
function computeSeries(data, entKey, nonEntKey, timeView) {
  if (timeView === 'Weekly') {
    const labels = data.map(row => `Week ${row.Week}`);
    const entitledData = data.map(row => row[entKey]);
    const nonEntitledData = data.map(row => row[nonEntKey]);
    return { labels, entitledData, nonEntitledData };
  }

  const groupedData = {};
  for (const row of data) {
    const week = parseInt(row.Week, 10);
    if (isNaN(week)) continue;

    let key;
    if (timeView === 'Monthly') {
      const month = Math.ceil(week / 4.33);
      key = `Month ${month}`;
    } else { // Quarterly
      const quarter = Math.ceil(week / 13);
      key = `Q${quarter}`;
    }

    if (!groupedData[key]) {
      groupedData[key] = { entitled: [], nonEntitled: [] };
    }
    if (row[entKey] != null) groupedData[key].entitled.push(parseFloat(row[entKey]));
    if (row[nonEntKey] != null) groupedData[key].nonEntitled.push(parseFloat(row[nonEntKey]));
  }

  const labels = Object.keys(groupedData);
  const entitledData = [];
  const nonEntitledData = [];

  for (const key of labels) {
    const avg = arr => arr.length ? arr.reduce((a, b) => a + b, 0) / arr.length : 0;
    entitledData.push(avg(groupedData[key].entitled));
    nonEntitledData.push(avg(groupedData[key].nonEntitled));
  }
  
  return { labels, entitledData, nonEntitledData };
}
}
/**
 * Draws a chart with a specific type (line or bar).
 */
function drawChart(metric, series, grid, type, chartType) {
  const card = document.createElement("div");
  card.className = "chart-card";
  const canvas = document.createElement("canvas");
  card.innerHTML = `<h3>${metric}</h3>`;
  card.appendChild(canvas);
  grid.appendChild(card);

  const isPercent = type === 'percent';
  const isTime = type === 'time';
  const formatTime = (s) => `${Math.floor(s/3600)}:${String(Math.floor((s%3600)/60)).padStart(2,'0')}:${String(Math.round(s%60)).padStart(2,'0')}`;

  new Chart(canvas, {
    type: chartType, // Use the passed chartType
    data: {
      labels: series.labels,
      datasets: [
        { label: "Entitled", data: series.entitledData, borderColor: "#0052cc", backgroundColor: "rgba(0, 82, 204, 0.7)", tension: 0, borderWidth: 2 },
        { label: "Non-Entitled", data: series.nonEntitledData, borderColor: "#f54242", backgroundColor: "rgba(245, 66, 66, 0.7)", tension: 0, borderWidth: 2 }
      ]
    },
    options: {
      responsive: true, maintainAspectRatio: false,
      scales: { y: { beginAtZero: true, ticks: { callback: v => isPercent?`${(v*100).toFixed(0)}%`:isTime?formatTime(v):v } } },
      plugins: { tooltip: { callbacks: { label: c => { let l=c.dataset.label||''; l+=': '; const v=c.parsed.y; l+=isPercent?`${(v*100).toFixed(1)}%`:isTime?formatTime(v):v.toFixed(2); return l; } } } }
    }
  });
}


// --- SIDEBAR INTERACTIVITY ---
function setupSidebar() {
    const sidebar = document.getElementById('sidebar');
    const resizer = document.getElementById('resizer');
    const toggleBtn = document.getElementById('sidebarToggle');
  
    toggleBtn.addEventListener('click', () => {
      document.body.classList.toggle('sidebar-collapsed');
    });
  
    let isResizing = false;
    resizer.addEventListener('mousedown', () => {
      isResizing = true;
      document.body.style.cursor = 'col-resize';
      document.body.style.userSelect = 'none';

      document.addEventListener('mousemove', handleMouseMove);
      document.addEventListener('mouseup', () => {
        isResizing = false;
        document.body.style.cursor = 'default';
        document.body.style.userSelect = 'auto';
        document.removeEventListener('mousemove', handleMouseMove);
        localStorage.setItem('sidebarWidth', sidebar.style.width);
      });
    });
  
    function handleMouseMove(e) {
      if (!isResizing) return;
      const newWidth = e.clientX;
      if (newWidth > 200 && newWidth < 500) {
        sidebar.style.width = `${newWidth}px`;
      }
    }
  
    const savedWidth = localStorage.getItem('sidebarWidth');
    if (savedWidth) {
      sidebar.style.width = savedWidth;
    }
}


// --- INITIALIZATION ---
// (Your existing full script.js content unchanged)
// (existing full script unchanged)

function init() {
  document.getElementById("btnOverview").addEventListener("click", () => { currentView = "Overview"; renderContent(); });
  document.getElementById("btnCsat").addEventListener("click", () => { currentView = "Csat"; renderContent(); });
  document.getElementById("btnCrr").addEventListener("click", () => { currentView = "Crr"; renderContent(); });

  setupSidebar();
  renderContent();

  // ✅ Dropdown toggle
  const dropdownBtn = document.querySelector(".dropdown-btn");
  const dropdownContainer = document.querySelector(".dropdown-container");
  dropdownBtn.addEventListener("click", () => {
    dropdownContainer.classList.toggle("show");
  });
}

init();



