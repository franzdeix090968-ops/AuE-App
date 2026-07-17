let workbook = null;
let activeWorksheet = null;
let activeSheetName = null;
let openedFileName = "AuE_Versuch.xlsx";
let pendingEntries = 0;
let openedFileHandle = null;

const HANDLE_DB_NAME = "aue-app-db";
const HANDLE_STORE_NAME = "settings";
const HANDLE_KEY = "excel-file-handle";
const EXPECTED_FILE_NAME = "AuE_Versuch.xlsx";

function setStatus(message, type = "") {
  const status = document.getElementById("status");
  status.textContent = message;
  status.className = type;
}

function updatePendingCount() {
  document.getElementById("pendingCount").textContent =
    "Ungespeicherte Einträge: " + pendingEntries;
}

function ensureSheetJS() {
  if (typeof XLSX === "undefined") {
    throw new Error("SheetJS wurde nicht geladen. Lege xlsx.full.min.js im Ordner lib ab.");
  }
}

function openHandleDatabase() {
  return new Promise((resolve, reject) => {
    if (!("indexedDB" in window)) {
      reject(new Error("Der Browser kann die Dateiauswahl nicht dauerhaft speichern."));
      return;
    }

    const request = indexedDB.open(HANDLE_DB_NAME, 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(HANDLE_STORE_NAME)) {
        db.createObjectStore(HANDLE_STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error("Dateispeicher konnte nicht geöffnet werden."));
  });
}

async function saveFileHandle(handle) {
  try {
    const db = await openHandleDatabase();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(HANDLE_STORE_NAME, "readwrite");
      tx.objectStore(HANDLE_STORE_NAME).put(handle, HANDLE_KEY);
      tx.oncomplete = resolve;
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch (error) {
    console.warn("Dateihandle konnte nicht gespeichert werden:", error);
  }
}

async function getSavedFileHandle() {
  try {
    const db = await openHandleDatabase();
    const handle = await new Promise((resolve, reject) => {
      const tx = db.transaction(HANDLE_STORE_NAME, "readonly");
      const request = tx.objectStore(HANDLE_STORE_NAME).get(HANDLE_KEY);
      request.onsuccess = () => resolve(request.result || null);
      request.onerror = () => reject(request.error);
    });
    db.close();
    return handle;
  } catch (error) {
    console.warn("Gespeicherter Dateihandle konnte nicht gelesen werden:", error);
    return null;
  }
}

function loadWorkbookFromFile(file, fileHandle = null) {
  ensureSheetJS();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        workbook = XLSX.read(new Uint8Array(event.target.result), {
          type: "array",
          cellDates: true
        });
        if (!workbook.SheetNames.length) {
          throw new Error("Die Arbeitsmappe enthält kein Tabellenblatt.");
        }
        activeSheetName = workbook.SheetNames[0];
        activeWorksheet = workbook.Sheets[activeSheetName];
        openedFileName = file.name || EXPECTED_FILE_NAME;
        openedFileHandle = fileHandle;
        pendingEntries = 0;
        updatePendingCount();
        resolve({
          fileName: openedFileName,
          sheetName: activeSheetName,
          directWrite: Boolean(openedFileHandle)
        });
      } catch (error) {
        reject(error);
      }
    };
    reader.onerror = () => reject(new Error("Die Datei konnte nicht gelesen werden."));
    reader.readAsArrayBuffer(file);
  });
}

async function loadWorkbookFromHandle(handle) {
  const file = await handle.getFile();
  const result = await loadWorkbookFromFile(file, handle);
  await saveFileHandle(handle);
  return result;
}

async function tryOpenSavedExcelAutomatically() {
  if (!("showOpenFilePicker" in window)) return null;

  const handle = await getSavedFileHandle();
  if (!handle) return null;

  const permission = await handle.queryPermission({ mode: "readwrite" });
  if (permission !== "granted") {
    return { needsPermission: true, fileName: handle.name || EXPECTED_FILE_NAME };
  }

  return loadWorkbookFromHandle(handle);
}

async function openExcelWithSystemPicker() {
  ensureSheetJS();
  if (!("showOpenFilePicker" in window)) {
    throw new Error("DIRECT_ACCESS_UNAVAILABLE");
  }

  const [handle] = await window.showOpenFilePicker({
    multiple: false,
    types: [{
      description: "Excel-Arbeitsmappe",
      accept: {
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"]
      }
    }]
  });

  return loadWorkbookFromHandle(handle);
}

function addEntryToWorkbook(entry) {
  ensureSheetJS();
  if (!workbook || !activeWorksheet) {
    throw new Error("Bitte zuerst eine Excel-Datei öffnen.");
  }

  const rows = XLSX.utils.sheet_to_json(activeWorksheet, {
    header: 1,
    defval: ""
  });

  if (rows.length === 0) {
    rows.push(["Datum", "Betrag", "Geschäft", "Text", "Kst", "USt.", "Betrag USt."]);
  }

  rows.push([
    entry.datum,
    entry.betrag,
    entry.geschaeft,
    entry.text,
    entry.kst,
    entry.ust
  ,
    entry.betragUst]);

  activeWorksheet = XLSX.utils.aoa_to_sheet(rows);
  workbook.Sheets[activeSheetName] = activeWorksheet;
  pendingEntries++;
  updatePendingCount();
}

async function saveWorkbook() {
  ensureSheetJS();
  if (!workbook) {
    throw new Error("Es ist keine Excel-Datei geöffnet.");
  }
  if (pendingEntries === 0) {
    throw new Error("Es gibt keine neuen Einträge zum Speichern.");
  }

  if (openedFileHandle) {
    const permission = await openedFileHandle.requestPermission({ mode: "readwrite" });
    if (permission !== "granted") {
      throw new Error("Schreibzugriff auf die Excel-Datei wurde nicht erlaubt.");
    }

    const output = XLSX.write(workbook, {
      bookType: "xlsx",
      type: "array",
      compression: true
    });

    const writable = await openedFileHandle.createWritable();
    await writable.write(output);
    await writable.close();

    pendingEntries = 0;
    updatePendingCount();
    return { fileName: openedFileName, overwritten: true };
  }

  XLSX.writeFile(workbook, openedFileName, { compression: true });
  pendingEntries = 0;
  updatePendingCount();
  return { fileName: openedFileName, overwritten: false };
}
