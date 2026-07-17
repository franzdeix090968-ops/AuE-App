document.addEventListener("DOMContentLoaded", async () => {
  const form = document.getElementById("entryForm");
  const openButton = document.getElementById("openExcel");
  const saveButton = document.getElementById("saveExcel");
  const dateInput = document.getElementById("datum");
  const amountInput = document.getElementById("betrag");
  
  const ustInput = document.getElementById("ust");
  const ustAmountInput = document.getElementById("betragUst");
const businessInput = document.getElementById("geschaeft");
  const businessList = document.getElementById("geschaeftListe");
  const bookingTypeToggle = document.getElementById("bookingTypeToggle");
  const typeCaption = document.getElementById("typeCaption");
  let bookingType = "expense";

  function updateUstAmount() {
    if (!amountInput || !ustInput || !ustAmountInput) return;

    const gross = Number(String(amountInput.value || "").replace(",", "."));
    const rate = Number.parseFloat(String(ustInput.value || "0").replace(",", "."));

    if (!Number.isFinite(gross) || !Number.isFinite(rate) || gross === 0 || rate <= 0) {
      ustAmountInput.value = "0.00";
      return;
    }

    const vatAbsolute = Math.abs(gross) * rate / (100 + rate);
    const signedVat = bookingType === "expense" ? -vatAbsolute : vatAbsolute;
    ustAmountInput.value = signedVat.toFixed(2);
  }

  function setBookingType(type) {
    bookingType = type === "income" ? "income" : "expense";
    const isIncome = bookingType === "income";
    bookingTypeToggle.checked = isIncome;
    bookingTypeToggle.setAttribute("aria-checked", String(isIncome));
    typeCaption.textContent = isIncome ? "Einnahme" : "Ausgabe";
    typeCaption.classList.toggle("income", isIncome);
    updateUstAmount();
  }

  bookingTypeToggle.addEventListener("change", () => {
    setBookingType(bookingTypeToggle.checked ? "income" : "expense");
  });
  amountInput.addEventListener("input", updateUstAmount);
  amountInput.addEventListener("change", updateUstAmount);
  ustInput.addEventListener("input", updateUstAmount);
  ustInput.addEventListener("change", updateUstAmount);
  updateUstAmount();

  const BUSINESS_STORAGE_KEY = "aueGeschaefte";

  function todayDDMM() {
    const now = new Date();
    return String(now.getDate()).padStart(2, "0") + "." + String(now.getMonth() + 1).padStart(2, "0");
  }

  function normalizeDate(value) {
    const digits = String(value || "").replace(/\D/g, "").slice(0, 4);
    return digits.length > 2 ? digits.slice(0, 2) + "." + digits.slice(2) : digits;
  }

  function validDate(value) {
    const match = /^(\d{2})\.(\d{2})$/.exec(value);
    if (!match) return false;
    const day = Number(match[1]);
    const month = Number(match[2]);
    return month >= 1 && month <= 12 && day >= 1 && day <= new Date(2024, month, 0).getDate();
  }

  function getBusinesses() {
    try {
      const values = JSON.parse(localStorage.getItem(BUSINESS_STORAGE_KEY) || "[]");
      return Array.isArray(values) ? values : [];
    } catch (_) {
      return [];
    }
  }

  function renderBusinesses() {
    businessList.innerHTML = "";
    getBusinesses().forEach((name) => {
      const option = document.createElement("option");
      option.value = name;
      businessList.appendChild(option);
    });
  }

  function rememberBusiness(name) {
    const cleaned = String(name || "").trim();
    if (!cleaned) return;
    const values = getBusinesses();
    if (!values.some((item) => item.toLocaleLowerCase("de") === cleaned.toLocaleLowerCase("de"))) {
      values.push(cleaned);
      values.sort((a, b) => a.localeCompare(b, "de"));
      localStorage.setItem(BUSINESS_STORAGE_KEY, JSON.stringify(values));
      renderBusinesses();
    }
  }

  dateInput.value = todayDDMM();
  dateInput.addEventListener("input", () => { dateInput.value = normalizeDate(dateInput.value); });
  dateInput.addEventListener("blur", () => {
    if (!validDate(dateInput.value)) dateInput.value = todayDDMM();
  });
  businessInput.addEventListener("change", () => rememberBusiness(businessInput.value));
  renderBusinesses();
  updatePendingCount();

  const fileInput = document.createElement("input");
  fileInput.type = "file";
  fileInput.accept = ".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  fileInput.hidden = true;
  document.body.appendChild(fileInput);

  async function openWithPicker() {
    setStatus("AuE_Versuch.xlsx wird geöffnet …");

    if ("showOpenFilePicker" in window) {
      try {
        const result = await openExcelWithSystemPicker();
        const nameHint = result.fileName === "AuE_Versuch.xlsx"
          ? ""
          : ` Hinweis: Ausgewählt wurde ${result.fileName}.`;
        setStatus(
          `Geöffnet: ${result.fileName} · Änderungen werden direkt in diese Datei gespeichert.${nameHint}`,
          "success"
        );
      } catch (error) {
        if (error.name === "AbortError") {
          setStatus("Dateiauswahl abgebrochen.");
        } else {
          setStatus(`Fehler: ${error.message}`, "error");
        }
      }
      return;
    }

    fileInput.value = "";
    fileInput.click();
  }

  openButton.addEventListener("click", openWithPicker);

  fileInput.addEventListener("change", async () => {
    const file = fileInput.files && fileInput.files[0];
    if (!file) return;
    try {
      const result = await loadWorkbookFromFile(file, null);
      setStatus(
        `Geöffnet: ${result.fileName}. Dieser Browser erlaubt kein direktes Überschreiben; beim Speichern wird ein Download erzeugt.`,
        "warning"
      );
    } catch (error) {
      setStatus(`Fehler: ${error.message}`, "error");
    }
  });

  form.addEventListener("submit", (event) => {
    event.preventDefault();

    const rawAmount = amountInput.value.trim();
    const parsedAmount = rawAmount === "" ? "" : Number(rawAmount);
    const amount = parsedAmount === ""
      ? ""
      : bookingType === "expense"
        ? -Math.abs(parsedAmount)
        : Math.abs(parsedAmount);
    if (rawAmount !== "" && !Number.isFinite(parsedAmount)) {
      setStatus("Bitte einen gültigen Betrag eingeben oder das Feld leer lassen.", "error");
      return;
    }

    if (!validDate(dateInput.value)) {
      setStatus("Bitte das Datum im Format tt.MM eingeben.", "error");
      dateInput.focus();
      return;
    }

    try {
      rememberBusiness(businessInput.value);
      addEntryToWorkbook({
        datum: dateInput.value,
        betrag: amount,
        geschaeft: businessInput.value.trim(),
        text: document.getElementById("text").value.trim(),
        kst: document.getElementById("kst").value,
        ust: document.getElementById("ust").value,
      betragUst: document.getElementById("betragUst")?.value || ""
      });
      setStatus("Eintrag hinzugefügt. Du kannst weitere Einträge erfassen.", "success");
      amountInput.value = "";
      setBookingType("expense");
      businessInput.value = "";
      document.getElementById("text").value = "";
      amountInput.focus();
    } catch (error) {
      setStatus(`Fehler: ${error.message}`, "error");
    }
  });

  saveButton.addEventListener("click", async () => {
    try {
      const result = await saveWorkbook();
      setStatus(
        result.overwritten
          ? `Gespeichert: ${result.fileName} wurde direkt aktualisiert. Die App wird geschlossen …`
          : `Download erstellt: ${result.fileName}. Die App wird geschlossen …`,
        result.overwritten ? "success" : "warning"
      );

      setTimeout(() => {
        window.close();

        setTimeout(() => {
          if (!window.closed && window.history.length > 1) {
            window.history.back();
          } else if (!window.closed) {
            setStatus(
              "Gespeichert. Der Browser verhindert das automatische Schließen – du kannst die App jetzt schließen.",
              "success"
            );
          }
        }, 350);
      }, 900);
    } catch (error) {
      setStatus(`Fehler: ${error.message}`, "error");
    }
  });

  document.getElementById("navNeu").addEventListener("click", () => {
    window.scrollTo({ top: 0, behavior: "smooth" });
    amountInput.focus();
  });
  document.getElementById("navListe").addEventListener("click", () => setStatus("Die Listenansicht folgt später."));
  document.getElementById("navStatistik").addEventListener("click", () => setStatus("Die Statistik folgt später."));

  try {
    const automaticResult = await tryOpenSavedExcelAutomatically();
    if (automaticResult && automaticResult.needsPermission) {
      setStatus(
        `${automaticResult.fileName} ist gespeichert, benötigt aber erneut eine Browser-Berechtigung. Tippe einmal auf „Excel öffnen“.`,
        "warning"
      );
    } else if (automaticResult) {
      setStatus(
        `Automatisch geöffnet: ${automaticResult.fileName} · Änderungen werden direkt gespeichert.`,
        "success"
      );
    } else {
      setStatus(
        "Beim ersten Start bitte einmal AuE_Versuch.xlsx über „Excel öffnen“ auswählen. Danach versucht die App, sie automatisch zu öffnen."
      );
    }
  } catch (error) {
    setStatus(`Automatisches Öffnen nicht möglich: ${error.message}`, "warning");
  }
});
