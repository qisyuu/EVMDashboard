// ======================================================
// ScoreCard Multi-Tab Dashboard Server - Local File Edition
// ======================================================
import express from 'express';
import xlsx from 'xlsx';
import path from 'path';
import fs from 'fs';
import chokidar from 'chokidar';
import { WebSocketServer } from 'ws';
import { fileURLToPath } from 'url';

// --- Configuration ---
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const app = express();
const PORT = 5000;
const WS_PORT = 5050;

// --- 👇 IMPORTANT: File paths updated to your Downloads folder 👇 ---
const overviewFilePath = 'C:\\Users\\User\\Downloads\\Weekly ScoreCard.xlsx';
const csatFilePath = 'C:\\Users\\User\\Downloads\\CSAT_Data.xlsx'; // Assumes this file is also in Downloads
const crrFilePath = 'C:\\Users\\User\\Downloads\\CRR_Data.xlsx';   // Assumes this file is also in Downloads

let cachedOverviewData = null;
let cachedCsatData = null;
let cachedCrrData = null;

// --- Data Parsers ---

// 1. Parser for the "Overview" data file (Now with dynamic header finding)
function parseOverviewSheet(workbook) {
    const worksheet = workbook.Sheets[workbook.SheetNames[0]];
    
    // ✅ NEW: Convert entire sheet to an array of arrays to find headers dynamically
    const dataAsArrays = xlsx.utils.sheet_to_json(worksheet, { header: 1, defval: null });

    let metricRowIndex = -1;
    // Find the row containing "Week" to identify the main header row
    for (let i = 0; i < dataAsArrays.length; i++) {
        if (dataAsArrays[i] && dataAsArrays[i].some(cell => typeof cell === 'string' && cell.toLowerCase().trim() === 'week')) {
            metricRowIndex = i;
            break;
        }
    }

    if (metricRowIndex === -1 || metricRowIndex === 0) {
        throw new Error("Could not find a valid header structure with a 'Week' column.");
    }
    
    // Dynamically identify the header and data rows based on where "Week" was found
    const categoryRow = dataAsArrays[metricRowIndex - 1];
    const headerRow2 = dataAsArrays[metricRowIndex];
    const dataRowsAsArrays = dataAsArrays.slice(metricRowIndex + 1);

    const combinedHeaders = [];
    let currentCategory = "";
    for (let i = 0; i < headerRow2.length; i++) {
        if (categoryRow[i]) currentCategory = String(categoryRow[i]).trim();
        const metricCell = headerRow2[i] ? String(headerRow2[i]).trim() : "";

        if (i === 0 && metricCell.toLowerCase() === 'week') {
            combinedHeaders.push('Week');
            continue;
        }
        let metricName = metricCell;
        let entitlement = "";
        if (metricCell.toLowerCase().endsWith(" non-entitled")) {
            entitlement = "Non-Entitled";
            metricName = metricCell.slice(0, -13).trim();
        } else if (metricCell.toLowerCase().endsWith(" entitled")) {
            entitlement = "Entitled";
            metricName = metricCell.slice(0, -9).trim();
        }
        const finalHeader = [currentCategory, metricName, entitlement].filter(Boolean).join("_");
        combinedHeaders.push(finalHeader);
    }

    const jsonData = dataRowsAsArrays.map(rowArray => {
        const rowObject = {};
        combinedHeaders.forEach((header, index) => {
            if (rowArray[index] !== null && rowArray[index] !== undefined) {
                let value = rowArray[index];
                 // The xlsx library provides formatted text in 'w' and raw value in 'v'.
                 // We need to handle this manually when not using sheet_to_json on the whole sheet.
                 // This part is simplified as we now process arrays, but for ASA we need to be careful.
                 // The time parsing logic assumes the value is either a string or a number.
                if (header.toLowerCase().includes('asa') && typeof value === 'string' && value.includes(':')) {
                    const parts = value.split(':').map(Number);
                    value = parts.length === 3 ? parts[0]*3600 + parts[1]*60 + parts[2] : parts[0]*60 + parts[1];
                }
                rowObject[header] = value;
            }
        });
        return rowObject;
    }).filter(obj => obj.Week); // Filter out rows that don't have a Week value

    return jsonData;
}


// 2. Generic parser for simple data sheets (CSAT, CRR)
function parseSimpleSheet(workbook, sheetName) {
    const worksheet = workbook.Sheets[sheetName];
    if (!worksheet) throw new Error(`Sheet "${sheetName}" not found.`);
    return xlsx.utils.sheet_to_json(worksheet, { defval: "" });
}

// --- Local File Reading Logic ---
function readAndCacheFiles() {
    console.log("🔄 Reading local Excel files...");
    if (fs.existsSync(overviewFilePath)) {
        try {
            const overviewWb = xlsx.readFile(overviewFilePath);
            cachedOverviewData = parseOverviewSheet(overviewWb);
            console.log(`✅ Read Overview data: ${cachedOverviewData.length} rows.`);
        } catch(e) {
            console.error("❌ Error parsing Overview sheet:", e.message);
            cachedOverviewData = [];
        }
    } else { console.warn(`⚠️ Overview file not found at: ${overviewFilePath}`); }

    if (fs.existsSync(csatFilePath)) {
        try {
            const csatWb = xlsx.readFile(csatFilePath);
            cachedCsatData = parseSimpleSheet(csatWb, 'CSAT_Data');
            console.log(`✅ Read CSAT data: ${cachedCsatData.length} rows.`);
        } catch(e) { console.error("❌ Error parsing CSAT sheet:", e.message); }
    } else { console.warn(`⚠️ CSAT file not found at: ${csatFilePath}`); }
    
    if (fs.existsSync(crrFilePath)) {
        try {
            const crrWb = xlsx.readFile(crrFilePath);
            cachedCrrData = parseSimpleSheet(crrWb, 'CRR_Data');
            console.log(`✅ Read CRR data: ${cachedCrrData.length} rows.`);
        } catch(e) { console.error("❌ Error parsing CRR sheet:", e.message); }
    } else { console.warn(`⚠️ CRR file not found at: ${crrFilePath}`); }
}

// --- Express API Endpoints ---
app.use(express.static(__dirname));

app.get("/data/overview", (req, res) => res.json(cachedOverviewData || []));
app.get("/data/csat", (req, res) => res.json(cachedCsatData || []));
app.get("/data/crr", (req, res) => res.json(cachedCrrData || []));

// --- Live Update Logic ---
const wss = new WebSocketServer({ port: WS_PORT });
wss.on("connection", () => console.log("⚡ Client connected for live updates"));
const broadcastReload = () => wss.clients.forEach(c => c.readyState === 1 && c.send(JSON.stringify({ type: "reload" })));

// Watch local files for changes
const watcher = chokidar.watch([overviewFilePath, csatFilePath, crrFilePath], { ignoreInitial: true });
watcher.on('all', (event, path) => {
    console.log(`📁 File changed: ${path}. Reloading data...`);
    readAndCacheFiles();
    broadcastReload();
});

// --- Start Server ---
app.listen(PORT, () => {
  readAndCacheFiles(); // Initial read on startup
  console.log(`✅ Dashboard server running at http://localhost:${PORT}`);
  console.log("👀 Watching local Excel files for changes...");
});

