/* ==============================================================
   script.js – Logika utama Deposit Import System
   ============================================================== */

// --- Konfigurasi diambil dari config.js (jika ada) ---
const CLIENT_ID =
  typeof APP_CONFIG !== "undefined" && APP_CONFIG.CLIENT_ID
    ? APP_CONFIG.CLIENT_ID
    : "YOUR_GOOGLE_CLIENT_ID.apps.googleusercontent.com";

const API_KEY =
  typeof APP_CONFIG !== "undefined" && APP_CONFIG.API_KEY
    ? APP_CONFIG.API_KEY
    : "YOUR_GOOGLE_API_KEY";

const SCOPES =
  "https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.readonly";

// --- State ---
let gapiLoaded = false;
let tokenClient = null;
let isAuthenticated = false;
let currentSpreadsheetId = null;
let currentSheetName = null;
let currentSheetId = null;
let masterData = [];
let csvData = [];
let csvHeaders = [];
let lastTicketInMaster = null;
let gapTickets = [];
let ticketsToAppend = [];
let allMasterTicketIds = new Set();

// --- DOM refs ---
const $ = (id) => document.getElementById(id);
const authBtn = $("authBtn");
const authStatus = $("authStatus");
const authText = $("authText");
const authDot = $("authDot");
const docSelect = $("docSelect");
const sheetSelect = $("sheetSelect");
const docIdInput = $("docIdInput");
const loadByIdBtn = $("loadByIdBtn");
const refreshDocsBtn = $("refreshDocsBtn");
const csvFileInput = $("csvFileInput");
const fileNameDisplay = $("fileNameDisplay");
const analyzeBtn = $("analyzeBtn");
const appendBtn = $("appendBtn");
const clearBtn = $("clearBtn");
const lastTicketDisplay = $("lastTicketDisplay");
const gapDisplay = $("gapDisplay");
const totalCsv = $("totalCsv");
const totalMaster = $("totalMaster");
const toAppendCount = $("toAppendCount");
const statusLog = $("statusLog");

// --- Log helper ---
function log(message, type = "info") {
  const time = new Date().toLocaleTimeString("id-ID");
  const entry = document.createElement("div");
  entry.className = "log-entry";
  const cls =
    type === "ok"
      ? "log-ok"
      : type === "warn"
      ? "log-warn"
      : type === "error"
      ? "log-error"
      : "log-info";
  entry.innerHTML = `<span class="log-time">[${time}]</span> <span class="${cls}">${message}</span>`;
  statusLog.prepend(entry);
  while (statusLog.children.length > 80) {
    statusLog.removeChild(statusLog.lastChild);
  }
}

// --- Google API Init ---
function initGoogleApi() {
  return new Promise((resolve, reject) => {
    if (typeof gapi === "undefined") {
      reject(new Error("gapi tidak ditemukan. Periksa koneksi internet."));
      return;
    }
    gapi.load("client", async () => {
      try {
        await gapi.client.init({
          apiKey: API_KEY,
          discoveryDocs: [
            "https://sheets.googleapis.com/$discovery/rest?version=v4",
            "https://www.googleapis.com/discovery/v1/apis/drive/v3/rest",
          ],
        });
        gapiLoaded = true;
        log("✅ Google API client siap.", "ok");
        resolve();
      } catch (err) {
        reject(err);
      }
    });
  });
}

// --- OAuth2 Token Client ---
async function initTokenClient() {
  return new Promise((resolve, reject) => {
    try {
      tokenClient = google.accounts.oauth2.initTokenClient({
        client_id: CLIENT_ID,
        scope: SCOPES,
        callback: (resp) => {
          if (resp.error) {
            reject(new Error(resp.error));
            return;
          }
          isAuthenticated = true;
          updateAuthUI(true);
          log("✅ Berhasil login ke Google.", "ok");
          gapi.client.setToken(resp);
          resolve();
        },
      });
    } catch (err) {
      reject(err);
    }
  });
}

function login() {
  if (!tokenClient) {
    log("⚠️ Token client belum siap. Coba refresh halaman.", "warn");
    return;
  }
  tokenClient.requestAccessToken({ prompt: "consent" });
}

function logout() {
  if (gapi.client.getToken()) {
    google.accounts.oauth2.revoke(
      gapi.client.getToken().access_token,
      () => {}
    );
    gapi.client.setToken(null);
  }
  isAuthenticated = false;
  updateAuthUI(false);
  log("🔓 Logout berhasil.", "info");
  docSelect.innerHTML = '<option value="">— Silakan login —</option>';
  sheetSelect.innerHTML = '<option value="">— Pilih sheet —</option>';
  currentSpreadsheetId = null;
  currentSheetName = null;
  masterData = [];
  csvData = [];
  updateDashboard();
  analyzeBtn.disabled = true;
  appendBtn.disabled = true;
}

function updateAuthUI(authenticated) {
  if (authenticated) {
    authDot.className = "dot green";
    authText.textContent = "Terautentikasi ✓";
    authBtn.textContent = "Logout";
    authBtn.onclick = logout;
    loadSpreadsheetList();
  } else {
    authDot.className = "dot red";
    authText.textContent = "Belum login";
    authBtn.textContent = "Login dengan Google";
    authBtn.onclick = login;
  }
}

// --- Load daftar spreadsheet dari Drive ---
async function loadSpreadsheetList() {
  if (!isAuthenticated) {
    log("⚠️ Login dulu untuk melihat dokumen.", "warn");
    return;
  }
  try {
    log("📡 Memuat daftar spreadsheet …", "info");
    const res = await gapi.client.drive.files.list({
      q: "mimeType='application/vnd.google-apps.spreadsheet' and trashed=false",
      fields: "files(id,name,webViewLink)",
      pageSize: 100,
      orderBy: "name",
    });
    const files = res.result.files || [];
    if (files.length === 0) {
      docSelect.innerHTML =
        '<option value="">— Tidak ada spreadsheet —</option>';
      log("ℹ️ Tidak ditemukan spreadsheet di Drive.", "info");
      return;
    }
    let opts = '<option value="">— Pilih dokumen —</option>';
    files.forEach((f) => {
      opts += `<option value="${f.id}">${f.name} (${f.id})</option>`;
    });
    docSelect.innerHTML = opts;
    log(`✅ ${files.length} spreadsheet ditemukan.`, "ok");
  } catch (err) {
    log(`❌ Gagal memuat daftar: ${err.message}`, "error");
  }
}

// --- Load sheets dari spreadsheet ---
async function loadSheets(spreadsheetId) {
  if (!spreadsheetId || !isAuthenticated) return;
  try {
    log(`📄 Memuat sheet dari spreadsheet ${spreadsheetId} …`, "info");
    const res = await gapi.client.sheets.spreadsheets.get({
      spreadsheetId: spreadsheetId,
      fields: "sheets.properties",
    });
    const sheets = res.result.sheets || [];
    if (sheets.length === 0) {
      sheetSelect.innerHTML = '<option value="">— Tidak ada sheet —</option>';
      log("ℹ️ Spreadsheet tidak memiliki sheet.", "info");
      return;
    }
    let opts = '<option value="">— Pilih sheet —</option>';
    sheets.forEach((s) => {
      const p = s.properties;
      opts += `<option value="${p.title}|${p.sheetId}">${p.title} (gid: ${p.sheetId})</option>`;
    });
    sheetSelect.innerHTML = opts;
    log(`✅ ${sheets.length} sheet ditemukan.`, "ok");
    if (sheets.length > 0) {
      const first = sheets[0].properties;
      sheetSelect.value = `${first.title}|${first.sheetId}`;
      onSheetSelected();
    }
  } catch (err) {
    log(`❌ Gagal memuat sheet: ${err.message}`, "error");
    sheetSelect.innerHTML = '<option value="">— Error —</option>';
  }
}

// --- Baca master sheet ---
async function readMasterSheet(spreadsheetId, sheetName) {
  if (!spreadsheetId || !sheetName || !isAuthenticated) {
    return [];
  }
  try {
    log(`📖 Membaca data dari sheet "${sheetName}" …`, "info");
    const res = await gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: spreadsheetId,
      range: `${sheetName}!A:Z`,
    });
    const rows = res.result.values || [];
    log(`✅ ${rows.length} baris dibaca dari master.`, "ok");
    return rows;
  } catch (err) {
    log(`❌ Gagal baca master: ${err.message}`, "error");
    return [];
  }
}

// --- Append ke master (nilai saja) ---
async function appendToMaster(spreadsheetId, sheetName, rowsToAppend) {
  if (
    !spreadsheetId ||
    !sheetName ||
    rowsToAppend.length === 0 ||
    !isAuthenticated
  ) {
    return false;
  }

  try {
    const lastRowRes = await gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: spreadsheetId,
      range: `${sheetName}!A:A`,
    });
    const colA = lastRowRes.result.values || [];
    let lastRowIdx = colA.length;
    let startRow = lastRowIdx + 1;

    let emptyFound = false;
    let checkRange = `${sheetName}!F${startRow}:G${startRow + 10}`;
    let checkRes = await gapi.client.sheets.spreadsheets.values.get({
      spreadsheetId: spreadsheetId,
      range: checkRange,
    });
    let checkData = checkRes.result.values || [];
    let emptyRowOffset = 0;
    for (let i = 0; i < checkData.length; i++) {
      const row = checkData[i] || [];
      const f = (row[0] || "").trim();
      const g = (row[1] || "").trim();
      if (f === "" && g === "") {
        emptyRowOffset = i;
        emptyFound = true;
        break;
      }
    }

    if (!emptyFound) {
      let deeperRange = `${sheetName}!F${startRow + 10}:G${startRow + 30}`;
      let deeperRes = await gapi.client.sheets.spreadsheets.values.get({
        spreadsheetId: spreadsheetId,
        range: deeperRange,
      });
      let deeperData = deeperRes.result.values || [];
      for (let i = 0; i < deeperData.length; i++) {
        const row = deeperData[i] || [];
        const f = (row[0] || "").trim();
        const g = (row[1] || "").trim();
        if (f === "" && g === "") {
          emptyRowOffset = 10 + i;
          emptyFound = true;
          break;
        }
      }
      if (!emptyFound) {
        startRow = lastRowIdx + 1 + checkData.length + 10;
      } else {
        startRow = startRow + emptyRowOffset;
      }
    } else {
      startRow = startRow + emptyRowOffset;
    }

    const values = rowsToAppend.map((r) => [
      r.username || "",
      r.ticketid || "",
      r.amount || "",
    ]);

    const range = `${sheetName}!F${startRow}:H${startRow + values.length - 1}`;
    const body = { values: values };

    await gapi.client.sheets.spreadsheets.values.update({
      spreadsheetId: spreadsheetId,
      range: range,
      valueInputOption: "USER_ENTERED",
      resource: body,
    });

    log(
      `✅ ${values.length} baris di-append ke sheet "${sheetName}" (mulai baris ${startRow}).`,
      "ok"
    );
    return true;
  } catch (err) {
    log(`❌ Gagal append: ${err.message}`, "error");
    return false;
  }
}

// --- Event: pilih dokumen ---
docSelect.addEventListener("change", function () {
  const val = this.value;
  if (!val) {
    currentSpreadsheetId = null;
    sheetSelect.innerHTML = '<option value="">— Pilih sheet —</option>';
    masterData = [];
    updateDashboard();
    return;
  }
  currentSpreadsheetId = val;
  loadSheets(val);
});

// --- Event: pilih sheet ---
sheetSelect.addEventListener("change", onSheetSelected);

async function onSheetSelected() {
  const val = sheetSelect.value;
  if (!val) {
    currentSheetName = null;
    currentSheetId = null;
    masterData = [];
    updateDashboard();
    return;
  }
  const parts = val.split("|");
  currentSheetName = parts[0];
  currentSheetId = parts[1] || null;
  if (currentSpreadsheetId && currentSheetName) {
    masterData = await readMasterSheet(currentSpreadsheetId, currentSheetName);
    analyzeMasterData();
    updateDashboard();
    if (csvData.length > 0) {
      analyzeBtn.disabled = false;
    }
    log(
      `📊 Sheet "${currentSheetName}" dipilih. ${masterData.length} baris.`,
      "info"
    );
  }
}

// --- Event: Load by ID ---
loadByIdBtn.addEventListener("click", async function () {
  const id = docIdInput.value.trim();
  if (!id) {
    log("⚠️ Masukkan Spreadsheet ID terlebih dahulu.", "warn");
    return;
  }
  if (!isAuthenticated) {
    log("⚠️ Login dulu untuk mengakses spreadsheet.", "warn");
    return;
  }
  currentSpreadsheetId = id;
  const opt = document.createElement("option");
  opt.value = id;
  opt.textContent = `📄 ${id} (manual)`;
  docSelect.prepend(opt);
  docSelect.value = id;
  await loadSheets(id);
});

// --- Event: Refresh dokumen ---
refreshDocsBtn.addEventListener("click", function () {
  if (isAuthenticated) {
    loadSpreadsheetList();
  } else {
    log("⚠️ Login dulu untuk refresh.", "warn");
  }
});

// --- Analisis master data ---
function analyzeMasterData() {
  allMasterTicketIds = new Set();
  let lastTicket = null;
  let lastRowIdx = -1;

  for (let i = masterData.length - 1; i >= 0; i--) {
    const row = masterData[i] || [];
    const ticketId = (row[6] || "").trim();
    if (ticketId !== "") {
      if (!allMasterTicketIds.has(ticketId)) {
        allMasterTicketIds.add(ticketId);
      }
      if (lastTicket === null) {
        lastTicket = ticketId;
        lastRowIdx = i;
      }
    }
  }

  if (lastTicket === null) {
    lastTicketInMaster = null;
    log("ℹ️ Master sheet belum memiliki ticket ID sama sekali.", "info");
    return;
  }

  lastTicketInMaster = lastTicket;

  for (let i = 0; i < masterData.length; i++) {
    const row = masterData[i] || [];
    const tid = (row[6] || "").trim();
    if (tid !== "") {
      allMasterTicketIds.add(tid);
    }
  }

  log(
    `📌 Ticket terakhir di master: ${lastTicketInMaster} (baris ${
      lastRowIdx + 1
    })`,
    "info"
  );
  log(`📊 Total ${allMasterTicketIds.size} ticket unik di master.`, "info");
}

// --- Parse CSV ---
function parseCSVFile(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const text = e.target.result;
        const lines = text.split(/\r?\n/).filter((line) => line.trim() !== "");
        if (lines.length < 2) {
          reject(new Error("CSV kosong atau hanya header."));
          return;
        }
        const headerLine = lines[0];
        const headers = parseCSVLine(headerLine);
        const findCol = (name) => {
          const lower = name.toLowerCase();
          for (let i = 0; i < headers.length; i++) {
            const h = headers[i].toLowerCase().trim();
            if (h.includes(lower) || lower.includes(h)) {
              return i;
            }
          }
          return -1;
        };
        const idxProcessed = findCol("processed time");
        const idxUsername = findCol("username");
        const idxTicket = findCol("ticket");
        const idxAmount = findCol("amount");

        if (idxTicket === -1) {
          reject(new Error('Kolom "Ticket ID" tidak ditemukan di CSV.'));
          return;
        }
        if (idxUsername === -1) {
          reject(new Error('Kolom "Username" tidak ditemukan di CSV.'));
          return;
        }
        if (idxAmount === -1) {
          reject(new Error('Kolom "Amount" tidak ditemukan di CSV.'));
          return;
        }

        const dataRows = [];
        for (let i = 1; i < lines.length; i++) {
          const cols = parseCSVLine(lines[i]);
          const ticket = (cols[idxTicket] || "").trim();
          if (ticket === "") continue;
          const username = (cols[idxUsername] || "").trim();
          const amount =
            parseFloat((cols[idxAmount] || "").replace(/[^0-9.\-]/g, "")) || 0;
          const processed =
            idxProcessed >= 0 ? (cols[idxProcessed] || "").trim() : "";
          dataRows.push({
            username,
            ticketid: ticket,
            amount: amount,
            processedTime: processed,
            _raw: cols,
          });
        }

        if (idxProcessed >= 0) {
          dataRows.sort((a, b) => {
            const ta = a.processedTime || "";
            const tb = b.processedTime || "";
            return ta.localeCompare(tb);
          });
          log(
            `📊 CSV di-sort berdasarkan Processed Time (${dataRows.length} baris).`,
            "info"
          );
        } else {
          log(
            `ℹ️ Kolom Processed Time tidak ditemukan, gunakan urutan asli.`,
            "warn"
          );
        }

        csvHeaders = headers;
        csvData = dataRows;
        resolve(dataRows);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = () => reject(new Error("Gagal membaca file."));
    reader.readAsText(file);
  });
}

function parseCSVLine(line) {
  const result = [];
  let current = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
    } else if (ch === "," && !inQuotes) {
      result.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  result.push(current);
  return result;
}

// --- Analisis CSV vs Master ---
function analyzeCSVvsMaster() {
  if (csvData.length === 0) {
    log("⚠️ Tidak ada data CSV untuk dianalisis.", "warn");
    return;
  }
  if (!currentSpreadsheetId || !currentSheetName) {
    log("⚠️ Pilih spreadsheet dan sheet master terlebih dahulu.", "warn");
    return;
  }

  const missing = [];
  const toAppend = [];

  for (const row of csvData) {
    if (!allMasterTicketIds.has(row.ticketid)) {
      missing.push(row.ticketid);
      toAppend.push({
        username: row.username,
        ticketid: row.ticketid,
        amount: row.amount,
      });
    }
  }

  let lastCsvTicket = null;
  if (csvData.length > 0) {
    lastCsvTicket = csvData[csvData.length - 1].ticketid;
  }

  let gapList = [];
  let lastTicketFound = false;
  for (const tid of missing) {
    if (tid === lastCsvTicket) {
      lastTicketFound = true;
      continue;
    }
    gapList.push(tid);
  }

  if (!lastTicketFound) {
    gapList = [...missing];
  }

  gapTickets = gapList;
  ticketsToAppend = toAppend;

  updateDashboard();

  log(
    `📊 CSV: ${csvData.length} baris, Master: ${allMasterTicketIds.size} ticket.`,
    "info"
  );
  log(
    `📌 ${toAppend.length} ticket akan di-append. ${gapList.length} ticket gap.`,
    "info"
  );
  if (gapList.length > 0) {
    log(`⚠️ Gap ticket: ${gapList.join(", ")}`, "warn");
  } else {
    log("✅ Tidak ada gap ticket.", "ok");
  }
  if (lastCsvTicket) {
    log(`🏷️ Ticket terakhir di CSV: ${lastCsvTicket}`, "info");
  }

  appendBtn.disabled = toAppend.length === 0;
  if (toAppend.length === 0) {
    log("ℹ️ Tidak ada ticket baru untuk di-append.", "info");
  } else {
    log(`⬆️ ${toAppend.length} ticket siap di-append.`, "ok");
  }
}

// --- Update Dashboard UI ---
function updateDashboard() {
  if (lastTicketInMaster) {
    lastTicketDisplay.textContent = lastTicketInMaster;
  } else {
    lastTicketDisplay.textContent = "— (belum ada)";
  }

  if (gapTickets.length === 0) {
    gapDisplay.innerHTML = '<span class="no-gap">✓ Tidak ada gap</span>';
  } else {
    let html = "";
    gapTickets.forEach((tid) => {
      html += `<span class="gap-item">${tid}</span> `;
    });
    gapDisplay.innerHTML = html;
  }

  totalCsv.textContent = csvData.length;
  totalMaster.textContent = allMasterTicketIds.size;
  toAppendCount.textContent = ticketsToAppend.length;
}

// --- Event: Upload CSV ---
csvFileInput.addEventListener("change", async function () {
  const file = this.files[0];
  if (!file) {
    fileNameDisplay.textContent = "Belum ada file";
    csvData = [];
    analyzeBtn.disabled = true;
    appendBtn.disabled = true;
    updateDashboard();
    return;
  }
  fileNameDisplay.textContent = file.name;
  log(
    `📂 File dipilih: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`,
    "info"
  );

  try {
    csvData = await parseCSVFile(file);
    log(`✅ CSV berhasil diparse: ${csvData.length} baris data.`, "ok");
    if (currentSpreadsheetId && currentSheetName && isAuthenticated) {
      analyzeBtn.disabled = false;
      await performAnalyze();
    } else {
      analyzeBtn.disabled = false;
      log("ℹ️ Pilih sheet master dan klik ANALYZE CSV.", "info");
    }
  } catch (err) {
    log(`❌ Gagal parse CSV: ${err.message}`, "error");
    csvData = [];
    analyzeBtn.disabled = true;
    appendBtn.disabled = true;
    updateDashboard();
  }
});

// --- Event: ANALYZE button ---
analyzeBtn.addEventListener("click", performAnalyze);

async function performAnalyze() {
  if (!isAuthenticated) {
    log("⚠️ Login dulu untuk menganalisis.", "warn");
    return;
  }
  if (!currentSpreadsheetId || !currentSheetName) {
    log("⚠️ Pilih spreadsheet dan sheet master terlebih dahulu.", "warn");
    return;
  }
  if (csvData.length === 0) {
    log("⚠️ Upload file CSV terlebih dahulu.", "warn");
    return;
  }

  analyzeBtn.disabled = true;
  analyzeBtn.innerHTML = '<span class="spinner"></span> Menganalisis …';

  try {
    masterData = await readMasterSheet(currentSpreadsheetId, currentSheetName);
    analyzeMasterData();
    analyzeCSVvsMaster();
    log("✅ Analisis selesai.", "ok");
  } catch (err) {
    log(`❌ Error saat analisis: ${err.message}`, "error");
  } finally {
    analyzeBtn.disabled = false;
    analyzeBtn.innerHTML = "🔍 ANALYZE CSV";
  }
}

// --- Event: APPEND button ---
appendBtn.addEventListener("click", performAppend);

async function performAppend() {
  if (!isAuthenticated) {
    log("⚠️ Login dulu untuk append.", "warn");
    return;
  }
  if (!currentSpreadsheetId || !currentSheetName) {
    log("⚠️ Pilih spreadsheet dan sheet master.", "warn");
    return;
  }
  if (ticketsToAppend.length === 0) {
    log("ℹ️ Tidak ada ticket baru untuk di-append.", "info");
    return;
  }

  appendBtn.disabled = true;
  appendBtn.innerHTML = '<span class="spinner"></span> Meng-append …';

  try {
    const success = await appendToMaster(
      currentSpreadsheetId,
      currentSheetName,
      ticketsToAppend
    );
    if (success) {
      log(
        `✅ ${ticketsToAppend.length} ticket berhasil di-append ke master.`,
        "ok"
      );
      masterData = await readMasterSheet(
        currentSpreadsheetId,
        currentSheetName
      );
      analyzeMasterData();
      analyzeCSVvsMaster();
      updateDashboard();
      ticketsToAppend = [];
      appendBtn.disabled = true;
      log("🔄 Data master diperbarui.", "ok");
    } else {
      log("❌ Gagal append. Coba periksa koneksi dan izin.", "error");
    }
  } catch (err) {
    log(`❌ Error saat append: ${err.message}`, "error");
  } finally {
    appendBtn.disabled = ticketsToAppend.length === 0;
    appendBtn.innerHTML = "⬇️ APPEND ke Master";
  }
}

// --- Event: Clear ---
clearBtn.addEventListener("click", function () {
  csvFileInput.value = "";
  fileNameDisplay.textContent = "Belum ada file";
  csvData = [];
  gapTickets = [];
  ticketsToAppend = [];
  analyzeBtn.disabled = true;
  appendBtn.disabled = true;
  updateDashboard();
  log("🧹 Semua data CSV dan hasil analisis dibersihkan.", "info");
});

// --- INIT ---
async function initApp() {
  try {
    await initGoogleApi();
    log("✅ Google API client loaded.", "ok");

    try {
      await initTokenClient();
      const token = gapi.client.getToken();
      if (token) {
        isAuthenticated = true;
        updateAuthUI(true);
        log("✅ Session aktif.", "ok");
        await loadSpreadsheetList();
      } else {
        updateAuthUI(false);
        log("🔑 Silakan login untuk memulai.", "info");
      }
    } catch (err) {
      log(
        `⚠️ Init token client gagal: ${err.message}. Periksa CLIENT_ID.`,
        "error"
      );
      updateAuthUI(false);
    }

    authBtn.onclick = login;
    sheetSelect.addEventListener("change", onSheetSelected);

    if (isAuthenticated) {
      await loadSpreadsheetList();
    }

    log("🚀 Aplikasi siap digunakan.", "ok");
  } catch (err) {
    log(`❌ Init gagal: ${err.message}`, "error");
    console.error(err);
  }
}

document.addEventListener("DOMContentLoaded", initApp);
