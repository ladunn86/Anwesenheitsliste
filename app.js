
"use strict";

/*
 * Anwesenheitsmeldungen je Teilnehmer
 * Liest die ausgewählte Excel-Datei und erzeugt Word-Dokumente
 * auf Grundlage der Originalvorlage.
 */

const state = {
  workbook: null,
  months: [],
  selectedMonths: [],
  participants: [],
  currentIndex: 0
};

const $ = id => document.getElementById(id);
const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";

function status(id, message, type = "info") {
  const element = $(id);
  if (!element) return;
  element.textContent = message;
  element.className = "status " + type;
}

function show(id) {
  $(id)?.classList.remove("hidden");
}

function cell(sheet, row, column) {
  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: column - 1
  });
  const result = sheet?.[address];
  return result ? result.v : "";
}

function text(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim();
}

function dateValue(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  if (typeof value === "number" && value > 0) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y >= 1901) {
      return new Date(parsed.y, parsed.m - 1, parsed.d);
    }
  }

  if (typeof value === "string" && value.trim()) {
    const match = value.trim().match(
      /^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/
    );

    if (match) {
      return new Date(
        Number(match[3]),
        Number(match[2]) - 1,
        Number(match[1])
      );
    }

    const parsed = new Date(value);
    if (!isNaN(parsed.getTime())) {
      return new Date(
        parsed.getFullYear(),
        parsed.getMonth(),
        parsed.getDate()
      );
    }
  }

  return null;
}

function formatDate(value) {
  const date = dateValue(value);
  return date ? date.toLocaleDateString("de-DE") : text(value);
}

function getMonthSheets(workbook) {
  return workbook.SheetNames
    .map(name => {
      const match = name.match(/\bM(\d+)\b/i);
      return match
        ? { name, number: Number(match[1]) }
        : null;
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
}

/*
 * Liest die Datumswerte aus den tatsächlichen Excel-Tagesüberschriften.
 * Spalte I beginnt mit dem ersten Tag des Monats.
 * Zeile 12 enthält die Tagesüberschriften, Zeile 13 deren Wiederholung.
 */
function getMonthDates(sheet) {
  const result = [];

  for (let column = 9; column <= 69; column++) {
    let raw = cell(sheet, 12, column);

    if (raw === "" || raw === null || raw === undefined) {
      raw = cell(sheet, 13, column);
    }

    const date = dateValue(raw);

    if (!date) continue;

    result.push({
      column,
      date
    });
  }

  return result;
}

function renderMonthSelection() {
  const overview = $("overview");
  if (!overview) return;

  overview.innerHTML = `
    <div style="margin-top:16px">
      <h3>Maßnahmemonate auswählen</h3>
      <p class="hint">Wähle die Monate aus, für die Dokumente erstellt werden sollen.</p>

      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px">
        <button type="button" id="selectAllMonths">Alle auswählen</button>
        <button type="button" id="clearMonths">Auswahl löschen</button>
      </div>

      <div id="monthList"
        style="display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:8px">
      </div>

      <p id="monthCount" class="hint"></p>

      <button type="button" class="btn primary" id="continueBtn">
        Weiter zur Teilnehmerliste
      </button>
    </div>
  `;

  const list = $("monthList");

  state.months.forEach(month => {
    const label = document.createElement("label");
    label.style.cssText =
      "border:1px solid #d9dee7;border-radius:8px;padding:10px;display:flex;gap:8px;align-items:center";

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.value = month.name;
    checkbox.checked = state.selectedMonths.includes(month.name);

    checkbox.addEventListener("change", () => {
      if (checkbox.checked) {
        if (!state.selectedMonths.includes(month.name)) {
          state.selectedMonths.push(month.name);
        }
      } else {
        state.selectedMonths =
          state.selectedMonths.filter(item => item !== month.name);
      }

      updateMonthCount();
    });

    label.append(
      checkbox,
      document.createTextNode(month.name)
    );

    list.appendChild(label);
  });

  $("selectAllMonths").onclick = () => {
    state.selectedMonths = state.months.map(month => month.name);
    renderMonthSelection();
  };

  $("clearMonths").onclick = () => {
    state.selectedMonths = [];
    renderMonthSelection();
  };

  $("continueBtn").onclick = loadSelectedMonths;

  updateMonthCount();
}

function updateMonthCount() {
  const element = $("monthCount");
  if (element) {
    element.textContent =
      `${state.selectedMonths.length} von ${state.months.length} Monaten ausgewählt`;
  }
}

function readParticipants(sheetName) {
  const sheet = state.workbook.Sheets[sheetName];
  if (!sheet) return [];

  const dates = getMonthDates(sheet);

  if (!dates.length) {
    throw new Error(
      `Im Tabellenblatt "${sheetName}" wurden keine gültigen Tagesdaten gefunden. Bitte prüfe, ob die Excel-Datei in Excel geöffnet und gespeichert wurde.`
    );
  }

  const participants = [];

  for (let row = 14; row <= 113; row++) {
    const name = text(cell(sheet, row, 2));
    const firstName = text(cell(sheet, row, 3));
    const customer = text(cell(sheet, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    dates.forEach(item => {
      const weekday = item.date.getDay();

      if (weekday === 0 || weekday === 6) return;

      const code = text(cell(sheet, row, item.column)).toUpperCase();

      attendance.push({
        date: item.date,
        code: ["A", "E", "UE", "K", "S", "F", "U"].includes(code)
          ? code
          : ""
      });
    });

    participants.push({
      name,
      firstName,
      advisor: text(cell(sheet, row, 4)),
      gender: text(cell(sheet, row, 5)),
      customer,
      start: dateValue(cell(sheet, row, 7)),
      end: dateValue(cell(sheet, row, 8)),
      attendance,
      month: sheetName,
      changes: {}
    });
  }

  return participants;
}

function loadSelectedMonths() {
  if (!state.selectedMonths.length) {
    alert("Bitte mindestens einen Monat auswählen.");
    return;
  }

  state.participants = [];

  try {
    state.selectedMonths.forEach(monthName => {
      const people = readParticipants(monthName);
      state.participants.push(...people);
    });
  } catch (error) {
    alert(error.message);
    return;
  }

  if (!state.participants.length) {
    alert("In den ausgewählten Monaten wurden keine Teilnehmer gefunden.");
    return;
  }

  state.currentIndex = 0;

  show("step2");
  show("step3");
  show("step4");

  renderParticipantSelect();
  renderParticipant();

  status(
    "excelStatus",
    `${state.participants.length} Teilnehmer aus ${state.selectedMonths.length} Monaten geladen.`,
    "ok"
  );
}

function renderParticipantSelect() {
  const select = $("participantSelect");
  if (!select) return;

  select.innerHTML = "";

  state.participants.forEach((person, index) => {
    const option = document.createElement("option");
    option.value = index;
    option.textContent =
      `${person.month} – ${person.firstName} ${person.name} (${person.customer || "ohne Kundennr."})`;

    select.appendChild(option);
  });

  select.value = state.currentIndex;
}

function renderParticipant() {
  const person = state.participants[state.currentIndex];
  if (!person) return;

  $("participantSelect").value = state.currentIndex;

  renderAttendance(person);
  renderSummary(person);
  renderPreview(person);

  $("prevBtn").disabled = state.currentIndex === 0;
  $("nextBtn").disabled =
    state.currentIndex === state.participants.length - 1;
}

function getAttendanceCode(person, index) {
  return person.changes[index] !== undefined
    ? person.changes[index]
    : person.attendance[index].code;
}

function renderAttendance(person) {
  const container = $("attGrid");
  if (!container) return;

  if (!person.attendance.length) {
    container.innerHTML = "<p>Keine Tagesdaten gefunden.</p>";
    return;
  }

  const table = document.createElement("table");
  table.className = "att";

  const header = document.createElement("tr");
  header.innerHTML =
    "<th>Datum</th><th>Wochentag</th><th>Eintrag</th>";
  table.appendChild(header);

  person.attendance.forEach((day, index) => {
    const row = document.createElement("tr");

    const dateCell = document.createElement("td");
    dateCell.textContent = formatDate(day.date);

    const weekdayCell = document.createElement("td");
    weekdayCell.textContent =
      day.date.toLocaleDateString("de-DE", { weekday: "long" });

    const valueCell = document.createElement("td");
    const select = document.createElement("select");

    ["", "A", "E", "UE", "K", "S", "F", "U"].forEach(code => {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = code || "–";
      select.appendChild(option);
    });

    select.value = getAttendanceCode(person, index);

    select.addEventListener("change", () => {
      person.changes[index] = select.value;
      renderSummary(person);
      renderPreview(person);
    });

    valueCell.appendChild(select);
    row.append(dateCell, weekdayCell, valueCell);
    table.appendChild(row);
  });

  container.replaceChildren(table);
}

function getCounts(person) {
  const values = person.attendance.map((day, index) =>
    getAttendanceCode(person, index)
  );

  const count = code => values.filter(value => value === code).length;

  const attendance = count("A");
  const E = count("E");
  const UE = count("UE");
  const K = count("K");
  const S = count("S");
  const absences = E + UE + K + S;
  const total = attendance + absences;

  return {
    days: values.length,
    attendance,
    E,
    UE,
    K,
    S,
    absences,
    rate: total
      ? (absences / total * 100).toFixed(1)
      : "0.0"
  };
}

function renderSummary(person) {
  const counts = getCounts(person);

  $("sumBox").innerHTML = `
    <div class="sum">
      <div>Maßnahmetage<b>${counts.days}</b></div>
      <div>Anwesenheit<b>${counts.attendance}</b></div>
      <div>E<b>${counts.E}</b></div>
      <div>UE<b>${counts.UE}</b></div>
      <div>K<b>${counts.K}</b></div>
      <div>S<b>${counts.S}</b></div>
      <div>Fehltage gesamt<b>${counts.absences}</b></div>
      <div>Fehlquote<b>${counts.rate.replace(".", ",")}%</b></div>
    </div>
  `;
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, character => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;"
  })[character]);
}

async function renderPreview(person) {
  const box = $("previewBox");
  if (!box || !person) return;

  box.innerHTML = "<p>Word-Vorschau wird erstellt …</p>";

  try {
    const blob = await makeDocument(person);

    if (window.docxPreview?.renderAsync) {
      box.innerHTML = "";

      await window.docxPreview.renderAsync(
        blob,
        box,
        null,
        {
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          breakPages: true
        }
      );
    } else {
      box.innerHTML =
        "<p>Die Word-Vorschau ist nicht verfügbar. Der Export bleibt möglich.</p>";
    }
  } catch (error) {
    console.error(error);
    box.innerHTML =
      `<p class="error">Vorschau nicht möglich: ${escapeHtml(error.message)}</p>`;
  }
}

async function loadTemplateBytes() {
  if (window.require) {
    const fs = window.require("fs");
    const path = window.require("path");

    const candidates = [
      path.join(__dirname, "Anwesenheitsmeldung.docx"),
      path.join(process.resourcesPath || "", "app.asar", "Anwesenheitsmeldung.docx"),
      path.join(process.resourcesPath || "", "app", "Anwesenheitsmeldung.docx")
    ];

    for (const candidate of candidates) {
      try {
        if (candidate && fs.existsSync(candidate)) {
          return fs.readFileSync(candidate);
        }
      } catch (_) {
        // Nächsten möglichen Speicherort prüfen.
      }
    }
  }

  const response = await fetch("./Anwesenheitsmeldung.docx");

  if (!response.ok) {
    throw new Error("Die Datei Anwesenheitsmeldung.docx wurde nicht gefunden.");
  }

  return await response.arrayBuffer();
}

function wordRows(table) {
  return Array.from(table.children).filter(
    element => element.localName === "tr"
  );
}

function wordCells(row) {
  return Array.from(row.children).filter(
    element => element.localName === "tc"
  );
}

function wordParagraphs(cellElement) {
  return Array.from(cellElement.children).filter(
    element => element.localName === "p"
  );
}

/*
 * Ändert vorhandene Word-Absätze und lässt deren Formatierung bestehen.
 */
function setWordCell(cellElement, values) {
  const lines = Array.isArray(values) ? values : [values];
  let paragraphs = wordParagraphs(cellElement);

  if (!paragraphs.length) {
    const paragraph = cellElement.ownerDocument.createElementNS(
      WORD_NS,
      "w:p"
    );
    cellElement.appendChild(paragraph);
    paragraphs = [paragraph];
  }

  while (paragraphs.length < lines.length) {
    const paragraph = cellElement.ownerDocument.createElementNS(
      WORD_NS,
      "w:p"
    );

    const last = paragraphs[paragraphs.length - 1];
    cellElement.insertBefore(paragraph, last.nextSibling);
    paragraphs.push(paragraph);
  }

  paragraphs.forEach((paragraph, index) => {
    const value = index < lines.length
      ? String(lines[index] ?? "")
      : "";

    const textNodes = Array.from(
      paragraph.getElementsByTagNameNS(WORD_NS, "t")
    );

    if (textNodes.length) {
      textNodes[0].textContent = value;

      if (value.startsWith(" ") || value.endsWith(" ")) {
        textNodes[0].setAttributeNS(
          XML_NS,
          "xml:space",
          "preserve"
        );
      }

      textNodes.slice(1).forEach(node => {
        node.textContent = "";
      });
    } else {
      const run = cellElement.ownerDocument.createElementNS(
        WORD_NS,
        "w:r"
      );

      const textNode = cellElement.ownerDocument.createElementNS(
        WORD_NS,
        "w:t"
      );

      textNode.textContent = value;

      if (value.startsWith(" ") || value.endsWith(" ")) {
        textNode.setAttributeNS(
          XML_NS,
          "xml:space",
          "preserve"
        );
      }

      run.appendChild(textNode);
      paragraph.appendChild(run);
    }
  });
}

function weekNumber(date) {
  const value = new Date(Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate()
  ));

  value.setUTCDate(
    value.getUTCDate() + 4 - (value.getUTCDay() || 7)
  );

  const yearStart = new Date(
    Date.UTC(value.getUTCFullYear(), 0, 1)
  );

  return Math.ceil(
    (((value - yearStart) / 86400000) + 1) / 7
  );
}

function groupAttendanceByWeek(person) {
  const weeks = new Map();

  person.attendance.forEach((day, index) => {
    const date = day.date;
    const monday = new Date(
      date.getFullYear(),
      date.getMonth(),
      date.getDate()
    );

    monday.setDate(
      monday.getDate() - ((monday.getDay() + 6) % 7)
    );

    const key = [
      monday.getFullYear(),
      monday.getMonth(),
      monday.getDate()
    ].join("-");

    if (!weeks.has(key)) {
      weeks.set(key, {
        monday,
        days: new Map()
      });
    }

    weeks.get(key).days.set(date.getDay(), {
      date,
      code: getAttendanceCode(person, index)
    });
  });

  return Array.from(weeks.values())
    .sort((a, b) => a.monday - b.monday);
}

function fillInfoTable(table, person) {
  const rows = wordRows(table);
  const sheet = state.workbook.Sheets[person.month];

  const measureNumber = text(cell(sheet, 1, 6));
  const measureName =
    text(cell(sheet, 2, 6)) ||
    text(cell(sheet, 2, 2));

  const provider = text(cell(sheet, 3, 6));

  const monthDates = getMonthDates(sheet);
  const periodStart = monthDates.length
    ? formatDate(monthDates[0].date)
    : "";

  const periodEnd = monthDates.length
    ? formatDate(monthDates[monthDates.length - 1].date)
    : "";

  const values = [
    [measureNumber, `${person.firstName} ${person.name}`.trim()],
    [measureName, person.customer],
    [`${periodStart} – ${periodEnd}`, [
      person.start ? formatDate(person.start) : "",
      person.end ? formatDate(person.end) : ""
    ].filter(Boolean).join(" – ")],
    [provider, person.advisor]
  ];

  rows.forEach((row, index) => {
    const cells = wordCells(row);
    const value = values[index];

    if (!value || cells.length < 4) return;

    setWordCell(cells[1], [value[0]]);
    setWordCell(cells[3], [value[1]]);
  });
}

function fillAttendanceTable(table, person) {
  const rows = wordRows(table);
  const weeks = groupAttendanceByWeek(person);

  const availableRows = rows.slice(1);

  if (weeks.length > availableRows.length) {
    throw new Error(
      `Die Word-Vorlage hat ${availableRows.length} Wochenzeilen, benötigt werden aber ${weeks.length}.`
    );
  }

  const duration = text($("umfangInput")?.value) || "8UE/6h";

  availableRows.forEach((row, rowIndex) => {
    const cells = wordCells(row);
    const week = weeks[rowIndex];

    if (cells.length < 6) return;

    if (!week) {
      cells.forEach(cellElement => setWordCell(cellElement, [""]));
      return;
    }

    setWordCell(cells[0], [String(weekNumber(week.monday))]);

    for (let weekday = 1; weekday <= 5; weekday++) {
      const cellElement = cells[weekday];
      const day = week.days.get(weekday);

      if (!day) {
        setWordCell(cellElement, ["", ""]);
        continue;
      }

      const dateLabel = day.date.toLocaleDateString("de-DE", {
        day: "2-digit",
        month: "2-digit"
      });

      setWordCell(cellElement, [
        `${dateLabel}   ${duration}`,
        day.code || "–"
      ]);
    }
  });
}

function fillSummaryTable(table, person) {
  const rows = wordRows(table);

  if (rows.length < 2) {
    throw new Error("Die Fehlzeiten-Zusammenfassung fehlt in der Word-Vorlage.");
  }

  const cells = wordCells(rows[1]);
  const counts = getCounts(person);

  const values = [
    counts.days,
    counts.attendance,
    counts.E,
    counts.UE,
    counts.K,
    counts.S,
    counts.absences,
    `${counts.rate.replace(".", ",")} %`
  ];

  cells.forEach((cellElement, index) => {
    setWordCell(cellElement, [String(values[index] ?? "")]);
  });
}

function fillSignatureTable(table, person) {
  const rows = wordRows(table);
  if (!rows.length) return;

  const cells = wordCells(rows[0]);
  const place = text($("ortInput")?.value);
  const date = text($("datumInput")?.value);
  const placeDate = [place, date].filter(Boolean).join(", ");

  if (cells[0]) {
    setWordCell(cells[0], [
      "Maßnahmeträger",
      placeDate,
      "Ort, Datum",
      "",
      "Unterschrift und Firmenstempel des Trägers"
    ]);
  }

  if (cells[1]) {
    setWordCell(cells[1], [
      "Teilnehmer/in",
      placeDate,
      "Ort, Datum",
      "",
      `Unterschrift ${person.firstName} ${person.name}`.trim()
    ]);
  }
}

function replaceInvoiceNumber(xmlDoc) {
  const invoice = text($("rechnungInput")?.value) || "______________";

  const paragraphs = Array.from(
    xmlDoc.getElementsByTagNameNS(WORD_NS, "p")
  );

  const paragraph = paragraphs.find(item => {
    const content = Array.from(
      item.getElementsByTagNameNS(WORD_NS, "t")
    ).map(node => node.textContent).join("");

    return content.includes("Anlage zur Rechnung Nr.");
  });

  if (!paragraph) return;

  const nodes = Array.from(
    paragraph.getElementsByTagNameNS(WORD_NS, "t")
  );

  if (!nodes.length) return;

  const original = nodes.map(node => node.textContent).join("");
  const updated = original.replace(/_{5,}|\.{5,}/, invoice);

  nodes[0].textContent = updated;
  nodes.slice(1).forEach(node => {
    node.textContent = "";
  });
}

async function makeDocument(person) {
  if (!window.JSZip) {
    throw new Error("Die ZIP-Bibliothek wurde nicht geladen.");
  }

  const templateBytes = await loadTemplateBytes();
  const zip = await JSZip.loadAsync(templateBytes);
  const xmlFile = zip.file("word/document.xml");

  if (!xmlFile) {
    throw new Error("Die Word-Vorlage ist ungültig: document.xml fehlt.");
  }

  const xmlText = await xmlFile.async("string");
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlText, "application/xml");

  if (xmlDoc.getElementsByTagName("parsererror").length) {
    throw new Error("Die Word-Vorlage konnte nicht gelesen werden.");
  }

  const tables = Array.from(
    xmlDoc.getElementsByTagNameNS(WORD_NS, "tbl")
  );

  if (tables.length !== 5) {
    throw new Error(
      `Die Word-Vorlage enthält ${tables.length} Tabellen statt der erwarteten fünf.`
    );
  }

  // Originalstruktur:
  // Tabelle 1: Kopfbereich
  // Tabelle 2: vier Zeilen mit Maßnahme- und Teilnehmerdaten
  // Tabelle 3: Kalenderwochen mit fünf Wochentagen
  // Tabelle 4: Fehlzeiten-Zusammenfassung mit acht Feldern
  // Tabelle 5: zwei Unterschriftenfelder

  fillInfoTable(tables[1], person);
  fillAttendanceTable(tables[2], person);
  fillSummaryTable(tables[3], person);
  fillSignatureTable(tables[4], person);
  replaceInvoiceNumber(xmlDoc);

  zip.file(
    "word/document.xml",
    new XMLSerializer().serializeToString(xmlDoc)
  );

  return await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

function fileName(person) {
  const clean = value => String(value || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, "_")
    .replace(/^_+|_+$/g, "");

  return `${clean(person.month)}_${clean(person.firstName)}_${clean(person.name)}_Anwesenheitsmeldung.docx`;
}

async function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");

  link.href = url;
  link.download = filename;

  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

async function downloadOne(person) {
  if (!person) {
    throw new Error("Es ist kein Teilnehmer ausgewählt.");
  }

  const blob = await makeDocument(person);
  await triggerDownload(blob, fileName(person));
}

async function exportAll() {
  if (!window.JSZip) {
    alert("Die ZIP-Bibliothek wurde nicht geladen.");
    return;
  }

  const button = $("exportAllBtn");
  if (!button) return;

  button.disabled = true;
  const originalText = button.textContent;
  button.textContent = "ZIP wird erstellt …";

  try {
    const zip = new JSZip();

    for (const person of state.participants) {
      const blob = await makeDocument(person);
      zip.file(fileName(person), blob);
    }

    const result = await zip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: { level: 6 }
    });

    await triggerDownload(result, "Anwesenheitsmeldungen.zip");

    if ($("exportResult")) {
      $("exportResult").textContent =
        `${state.participants.length} Word-Dokumente wurden erstellt.`;
    }
  } catch (error) {
    console.error(error);
    alert("Exportfehler: " + error.message);
  } finally {
    button.disabled = false;
    button.textContent = originalText;
  }
}

async function handleExcelUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  try {
    status("excelStatus", "Excel-Datei wird eingelesen …", "info");

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      cellFormula: true,
      cellNF: true
    });

    state.months = getMonthSheets(state.workbook);
    state.selectedMonths = [];
    state.participants = [];

    if (!state.months.length) {
      throw new Error("Es wurden keine Monatsblätter M1 bis M37 gefunden.");
    }

    renderMonthSelection();

    status(
      "excelStatus",
      `${state.months.length} Monatsblätter erfolgreich erkannt.`,
      "ok"
    );
  } catch (error) {
    console.error(error);
    status("excelStatus", error.message, "bad");
  }
}

function init() {
  $("excelInput")?.addEventListener("change", handleExcelUpload);

  $("prevBtn")?.addEventListener("click", () => {
    if (state.currentIndex > 0) {
      state.currentIndex--;
      renderParticipant();
    }
  });

  $("nextBtn")?.addEventListener("click", () => {
    if (state.currentIndex < state.participants.length - 1) {
      state.currentIndex++;
      renderParticipant();
    }
  });

  $("participantSelect")?.addEventListener("change", event => {
    state.currentIndex = Number(event.target.value);
    renderParticipant();
  });

  $("singleBtn")?.addEventListener("click", async () => {
    try {
      await downloadOne(state.participants[state.currentIndex]);
    } catch (error) {
      console.error(error);
      alert("Word-Export fehlgeschlagen: " + error.message);
    }
  });

  $("exportAllBtn")?.addEventListener("click", exportAll);
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}
