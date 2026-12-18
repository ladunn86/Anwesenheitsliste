"use strict";

/* =========================================================
   ANWESENHEITSMELDUNGEN JE TEILNEHMER
   ========================================================= */

const state = {
  workbook: null,
  months: [],
  selectedMonths: [],
  participants: [],
  currentIndex: 0
};

const $ = id => document.getElementById(id);

function text(value) {
  return value === null || value === undefined
    ? ""
    : String(value).trim();
}

function setStatus(message, type = "info") {
  const el = $("excelStatus");
  if (!el) return;
  el.textContent = message;
  el.className = "status " + type;
}

function excelCell(sheet, row, col) {
  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: col - 1
  });

  return sheet?.[address]?.v ?? "";
}

function excelDate(value) {
  if (value instanceof Date && !isNaN(value)) {
    return value;
  }

  if (typeof value === "number" && value > 0) {
    const parsed = XLSX.SSF.parse_date_code(value);

    if (parsed && parsed.y >= 1901) {
      return new Date(parsed.y, parsed.m - 1, parsed.d);
    }
  }

  if (typeof value === "string" && value.trim()) {
    const match = value.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);

    if (match) {
      return new Date(
        Number(match[3]),
        Number(match[2]) - 1,
        Number(match[1])
      );
    }
  }

  return null;
}

function germanDate(value) {
  const date = excelDate(value);
  return date ? date.toLocaleDateString("de-DE") : "";
}

function monthSheets() {
  return state.workbook.SheetNames
    .map(name => {
      const match = name.match(/\bM(\d+)\b/i);
      return match
        ? { name, number: Number(match[1]) }
        : null;
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
}

function getMeasureStart() {
  const sheet = state.workbook.Sheets["1. Maßnahmemonat M1"];
  if (!sheet) return null;

  return excelDate(excelCell(sheet, 7, 6));
}

/* =========================================================
   MONATSAUSWAHL
   ========================================================= */

function renderMonths() {
  const overview = $("overview");
  if (!overview) return;

  overview.innerHTML = `
    <h3>Maßnahmemonate auswählen</h3>
    <p class="hint">Wähle die Monate aus, die bearbeitet werden sollen.</p>

    <button id="allMonths">Alle auswählen</button>
    <button id="noMonths">Auswahl löschen</button>

    <div id="monthList"
      style="display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:10px;margin:15px 0">
    </div>

    <p id="monthCount" class="hint"></p>

    <button class="primary" id="loadMonths">
      Teilnehmer laden
    </button>
  `;

  const list = $("monthList");

  state.months.forEach(month => {
    const label = document.createElement("label");
    label.style.cssText =
      "display:flex;align-items:center;gap:8px;padding:10px;border:1px solid #dce2e9;border-radius:8px";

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
        state.selectedMonths = state.selectedMonths.filter(
          item => item !== month.name
        );
      }

      updateMonthCount();
    });

    label.append(
      checkbox,
      document.createTextNode(month.name)
    );

    list.appendChild(label);
  });

  $("allMonths").onclick = () => {
    state.selectedMonths = state.months.map(m => m.name);
    renderMonths();
  };

  $("noMonths").onclick = () => {
    state.selectedMonths = [];
    renderMonths();
  };

  $("loadMonths").onclick = loadParticipants;

  updateMonthCount();
}

function updateMonthCount() {
  const el = $("monthCount");

  if (el) {
    el.textContent =
      `${state.selectedMonths.length} von ${state.months.length} Monaten ausgewählt`;
  }
}

/* =========================================================
   EXCEL-TEILNEHMER EINLESEN
   ========================================================= */

function readParticipants(sheetName) {
  const sheet = state.workbook.Sheets[sheetName];

  if (!sheet) return [];

  const match = sheetName.match(/M(\d+)/i);
  const monthNumber = match ? Number(match[1]) : 1;

  const start = getMeasureStart();

  if (!start) {
    throw new Error(
      "Das Startdatum der Maßnahme fehlt. Bitte prüfe Zelle F7 im Blatt M1."
    );
  }

  const monthStart = new Date(
    start.getFullYear(),
    start.getMonth() + monthNumber - 1,
    1
  );

  const daysInMonth = new Date(
    monthStart.getFullYear(),
    monthStart.getMonth() + 1,
    0
  ).getDate();

  const people = [];

  for (let row = 14; row <= 113; row++) {
    const name = text(excelCell(sheet, row, 2));
    const firstName = text(excelCell(sheet, row, 3));
    const customer = text(excelCell(sheet, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    for (let day = 1; day <= daysInMonth; day++) {
      const date = new Date(
        monthStart.getFullYear(),
        monthStart.getMonth(),
        day
      );

      if (date.getDay() === 0 || date.getDay() === 6) continue;

      const column = 8 + day;
      const code = text(excelCell(sheet, row, column)).toUpperCase();

      attendance.push({
        date,
        code: ["A", "E", "UE", "K", "S", "F", "U"].includes(code)
          ? code
          : ""
      });
    }

    people.push({
      name,
      firstName,
      customer,
      advisor: text(excelCell(sheet, row, 4)),
      gender: text(excelCell(sheet, row, 5)),
      start: excelDate(excelCell(sheet, row, 7)),
      end: excelDate(excelCell(sheet, row, 8)),
      attendance,
      changes: {},
      month: sheetName,
      monthNumber
    });
  }

  return people;
}

function loadParticipants() {
  if (!state.selectedMonths.length) {
    alert("Bitte mindestens einen Monat auswählen.");
    return;
  }

  try {
    state.participants = [];

    state.selectedMonths.forEach(month => {
      state.participants.push(...readParticipants(month));
    });

    if (!state.participants.length) {
      alert("Keine Teilnehmer gefunden.");
      return;
    }

    state.currentIndex = 0;

    $("step2").classList.remove("hidden");
    $("step3").classList.remove("hidden");
    $("step4").classList.remove("hidden");

    renderParticipantList();
    renderParticipant();

    setStatus(
      `${state.participants.length} Teilnehmer geladen.`,
      "ok"
    );

  } catch (error) {
    console.error(error);
    alert(error.message);
  }
}

/* =========================================================
   TEILNEHMER UND ANWESENHEIT
   ========================================================= */

function renderParticipantList() {
  const select = $("participantSelect");
  select.innerHTML = "";

  state.participants.forEach((person, index) => {
    const option = document.createElement("option");

    option.value = index;
    option.textContent =
      `${person.month} – ${person.firstName} ${person.name} – ${person.customer}`;

    select.appendChild(option);
  });

  select.value = state.currentIndex;
}

function getCounts(person) {
  const codes = person.attendance.map((day, index) =>
    person.changes[index] !== undefined
      ? person.changes[index]
      : day.code
  );

  const count = code => codes.filter(value => value === code).length;

  const A = count("A");
  const E = count("E");
  const UE = count("UE");
  const K = count("K");
  const S = count("S");

  const absences = E + UE + K + S;
  const total = A + absences;

  return {
    days: codes.length,
    A,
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

function renderAttendance(person) {
  const container = $("attGrid");
  container.innerHTML = "";

  const table = document.createElement("table");

  table.innerHTML = `
    <thead>
      <tr>
        <th>Datum</th>
        <th>Wochentag</th>
        <th>Anwesenheit</th>
      </tr>
    </thead>
  `;

  const tbody = document.createElement("tbody");

  person.attendance.forEach((day, index) => {
    const row = document.createElement("tr");

    const dateCell = document.createElement("td");
    dateCell.textContent = germanDate(day.date);

    const weekdayCell = document.createElement("td");
    weekdayCell.textContent =
      day.date.toLocaleDateString("de-DE", {
        weekday: "long"
      });

    const codeCell = document.createElement("td");
    const select = document.createElement("select");

    ["", "A", "E", "UE", "K", "S", "F", "U"].forEach(code => {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = code || "–";
      select.appendChild(option);
    });

    select.value =
      person.changes[index] !== undefined
        ? person.changes[index]
        : day.code;

    select.addEventListener("change", () => {
      person.changes[index] = select.value;
      renderSummary(person);
      renderPreview(person);
    });

    codeCell.appendChild(select);
    row.append(dateCell, weekdayCell, codeCell);
    tbody.appendChild(row);
  });

  table.appendChild(tbody);
  container.appendChild(table);
}

function renderSummary(person) {
  const counts = getCounts(person);

  $("sumBox").innerHTML = `
    <div class="sum">
      <div>Maßnahmetage<b>${counts.days}</b></div>
      <div>Anwesenheit<b>${counts.A}</b></div>
      <div>E<b>${counts.E}</b></div>
      <div>UE<b>${counts.UE}</b></div>
      <div>K<b>${counts.K}</b></div>
      <div>S<b>${counts.S}</b></div>
      <div>Fehltage<b>${counts.absences}</b></div>
      <div>Fehlquote<b>${counts.rate}%</b></div>
    </div>
  `;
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

/* =========================================================
   ORIGINAL-WORD-VORLAGE LADEN
   ========================================================= */

async function loadTemplate() {
  const response = await fetch("Anwesenheitsmeldung.docx");

  if (!response.ok) {
    throw new Error(
      "Die Datei Anwesenheitsmeldung.docx wurde nicht gefunden. Bitte lade sie neben index.html und app.js in GitHub hoch."
    );
  }

  return await response.arrayBuffer();
}

/* =========================================================
   WORD-DOKUMENT MIT ORIGINALVORLAGE ERSTELLEN
   ========================================================= */

function wordRows(table, ns) {
  return Array.from(table.getElementsByTagNameNS(ns, "tr"));
}

function wordCells(row, ns) {
  return Array.from(row.getElementsByTagNameNS(ns, "tc"));
}

function setCellText(cell, value, ns) {
  const paragraphs = Array.from(
    cell.getElementsByTagNameNS(ns, "p")
  );

  let paragraph = paragraphs[0];

  if (!paragraph) {
    paragraph = document.createElementNS(ns, "w:p");
    cell.appendChild(paragraph);
  }

  let run = paragraph.getElementsByTagNameNS(ns, "r")[0];

  if (!run) {
    run = document.createElementNS(ns, "w:r");
    paragraph.appendChild(run);
  }

  let textNode = run.getElementsByTagNameNS(ns, "t")[0];

  if (!textNode) {
    textNode = document.createElementNS(ns, "w:t");
    run.appendChild(textNode);
  }

  textNode.textContent = String(value ?? "");

  textNode.setAttributeNS(
    "http://www.w3.org/XML/1998/namespace",
    "xml:space",
    "preserve"
  );

  paragraphs.slice(1).forEach(p => {
    Array.from(p.getElementsByTagNameNS(ns, "t"))
      .forEach(t => t.textContent = "");
  });
}

async function makeDocument(person) {
  if (!window.JSZip) {
    throw new Error("JSZip wurde nicht geladen.");
  }

  const template = await loadTemplate();
  const zip = await JSZip.loadAsync(template);

  const file = zip.file("word/document.xml");

  if (!file) {
    throw new Error("Die Word-Vorlage ist ungültig.");
  }

  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const xml = await file.async("string");

  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, "application/xml");

  if (doc.querySelector("parsererror")) {
    throw new Error("Die Word-Vorlage konnte nicht gelesen werden.");
  }

  const tables = Array.from(
    doc.getElementsByTagNameNS(ns, "tbl")
  );

  if (tables.length < 5) {
    throw new Error(
      "Die erwartete Tabellenstruktur der Originalvorlage wurde nicht gefunden."
    );
  }

  const sheet = state.workbook.Sheets[person.month];

  const measureStart = getMeasureStart();

  const measureNumber = text(excelCell(sheet, 1, 6));
  const measureName = text(excelCell(sheet, 2, 6));
  const provider = text(excelCell(sheet, 3, 6));

  const counts = getCounts(person);

  /* Teilnehmerdaten in vorhandene Tabelle einsetzen. */

  const infoRows = wordRows(tables[1], ns);

  const infoValues = [
    [measureNumber, `${person.firstName} ${person.name}`],
    [measureName, person.customer],
    [
      measureStart ? germanDate(measureStart) : "",
      person.start ? germanDate(person.start) : ""
    ],
    [provider, person.advisor]
  ];

  infoRows.forEach((row, index) => {
    const cells = wordCells(row, ns);

    if (cells.length >= 4 && infoValues[index]) {
      setCellText(cells[1], infoValues[index][0], ns);
      setCellText(cells[3], infoValues[index][1], ns);
    }
  });

  /* Rechnungsnummer einsetzen. */

  const paragraphs = Array.from(
    doc.getElementsByTagNameNS(ns, "p")
  );

  const invoiceParagraph = paragraphs.find(p =>
    Array.from(p.getElementsByTagNameNS(ns, "t"))
      .map(t => t.textContent)
      .join("")
      .includes("Anlage zur Rechnung Nr.")
  );

  if (invoiceParagraph) {
    const nodes = Array.from(
      invoiceParagraph.getElementsByTagNameNS(ns, "t")
    );

    const oldText = nodes.map(t => t.textContent).join("");

    const invoice = text($("rechnungInput")?.value);

    if (invoice) {
      nodes[0].textContent = oldText.replace(
        /_{3,}/,
        invoice
      );

      nodes.slice(1).forEach(t => t.textContent = "");
    }
  }

  /* Kalenderwochen erzeugen. */

  const attendanceTable = tables[2];
  const attendanceRows = wordRows(attendanceTable, ns);
  const prototype = attendanceRows[1];

  if (!prototype) {
    throw new Error("Musterzeile in der Anwesenheitstabelle fehlt.");
  }

  attendanceRows.slice(1).forEach(row => row.remove());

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

    const key = monday.toISOString().slice(0, 10);

    if (!weeks.has(key)) {
      weeks.set(key, {
        monday,
        days: []
      });
    }

    weeks.get(key).days.push({
      date,
      code:
        person.changes[index] !== undefined
          ? person.changes[index]
          : day.code
    });
  });

  const weekNumber = date => {
    const d = new Date(
      Date.UTC(
        date.getFullYear(),
        date.getMonth(),
        date.getDate()
      )
    );

    d.setUTCDate(
      d.getUTCDate() + 4 - (d.getUTCDay() || 7)
    );

    const start = new Date(
      Date.UTC(d.getUTCFullYear(), 0, 1)
    );

    return Math.ceil(
      (((d - start) / 86400000) + 1) / 7
    );
  };

  const duration =
    text($("umfangInput")?.value) || "8UE/6h";

  Array.from(weeks.values())
    .sort((a, b) => a.monday - b.monday)
    .forEach(week => {
      const row = prototype.cloneNode(true);
      const cells = wordCells(row, ns);

      setCellText(
        cells[0],
        String(weekNumber(week.monday)),
        ns
      );

      for (let dayIndex = 0; dayIndex < 5; dayIndex++) {
        const date = new Date(
          week.monday.getFullYear(),
          week.monday.getMonth(),
          week.monday.getDate() + dayIndex
        );

        const item = week.days.find(x =>
          x.date.getFullYear() === date.getFullYear() &&
          x.date.getMonth() === date.getMonth() &&
          x.date.getDate() === date.getDate()
        );

        const dateLabel = date.toLocaleDateString(
          "de-DE",
          { day: "2-digit", month: "2-digit" }
        );

        const value = item
          ? `${dateLabel} ${duration} ${item.code || "–"}`
          : `${dateLabel} –`;

        setCellText(cells[dayIndex + 1], value, ns);
      }

      attendanceTable.appendChild(row);
    });

  /* Zusammenfassung einsetzen. */

  const summaryRows = wordRows(tables[3], ns);

  if (summaryRows[1]) {
    const cells = wordCells(summaryRows[1], ns);

    const values = [
      counts.days,
      counts.A,
      counts.E,
      counts.UE,
      counts.K,
      counts.S,
      counts.absences,
      counts.rate + " %"
    ];

    cells.forEach((cell, index) => {
      setCellText(cell, values[index] ?? "", ns);
    });
  }

  /* Ort und Datum einsetzen. */

  const placeDate = [
    text($("ortInput")?.value),
    text($("datumInput")?.value)
  ].filter(Boolean).join(", ");

  const footerRows = wordRows(tables[4], ns);

  if (footerRows[0]) {
    const cells = wordCells(footerRows[0], ns);

    if (cells[0]) {
      setCellText(cells[0], placeDate, ns);
    }

    if (cells[1]) {
      setCellText(
        cells[1],
        `${person.firstName} ${person.name}`,
        ns
      );
    }
  }

  zip.file(
    "word/document.xml",
    new XMLSerializer().serializeToString(doc)
  );

  return await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

/* =========================================================
   WORD-VORSCHAU
   ========================================================= */

async function renderPreview(person) {
  const box = $("previewBox");

  if (!box) return;

  box.innerHTML = "<p>Originalvorlage wird geladen …</p>";

  try {
    const blob = await makeDocument(person);

    const previewLibrary =
      window.docxPreview ||
      window.docxpreview ||
      window.docxPreviewDefault;

    if (!previewLibrary?.renderAsync) {
      box.innerHTML =
        '<p class="error">Die Word-Vorschau konnte nicht geladen werden. Bitte Internetverbindung prüfen.</p>';
      return;
    }

    box.innerHTML = "";

    await previewLibrary.renderAsync(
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

  } catch (error) {
    console.error(error);

    box.innerHTML =
      `<p class="error">Vorschaufehler: ${error.message}</p>`;
  }
}

/* =========================================================
   WORD-EXPORT
   ========================================================= */

function safeName(value) {
  return String(value || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, "_");
}

function documentName(person) {
  return `${safeName(person.month)}_${safeName(person.firstName)}_${safeName(person.name)}_Anwesenheitsmeldung.docx`;
}

async function downloadOne(person) {
  const blob = await makeDocument(person);
  const url = URL.createObjectURL(blob);

  const link = document.createElement("a");
  link.href = url;
  link.download = documentName(person);
  link.click();

  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

async function exportAll() {
  if (!window.JSZip) {
    alert("JSZip wurde nicht geladen.");
    return;
  }

  const button = $("exportAllBtn");

  button.disabled = true;
  button.textContent = "ZIP wird erstellt …";

  try {
    const zip = new JSZip();

    for (const person of state.participants) {
      const blob = await makeDocument(person);

      zip.file(
        documentName(person),
        blob
      );
    }

    const result = await zip.generateAsync({
      type: "blob"
    });

    const url = URL.createObjectURL(result);
    const link = document.createElement("a");

    link.href = url;
    link.download = "Anwesenheitsmeldungen.zip";
    link.click();

    setTimeout(() => URL.revokeObjectURL(url), 3000);

    $("exportResult").textContent =
      `${state.participants.length} Dokumente wurden erstellt.`;

  } catch (error) {
    console.error(error);
    alert("Exportfehler: " + error.message);

  } finally {
    button.disabled = false;
    button.textContent = "Alle als ZIP exportieren";
  }
}

/* =========================================================
   DATEI LADEN UND STARTEN
   ========================================================= */

async function handleExcelUpload(event) {
  const file = event.target.files?.[0];

  if (!file) return;

  try {
    setStatus("Excel-Datei wird eingelesen …", "info");

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true
    });

    state.months = monthSheets();
    state.selectedMonths = [];

    if (!state.months.length) {
      throw new Error("Keine Monatsblätter M1 bis M37 gefunden.");
    }

    renderMonths();

    setStatus(
      `${state.months.length} Monatsblätter gefunden.`,
      "ok"
    );

  } catch (error) {
    console.error(error);
    setStatus(error.message, "bad");
  }
}

function init() {
  $("excelInput")?.addEventListener(
    "change",
    handleExcelUpload
  );

  $("participantSelect")?.addEventListener(
    "change",
    event => {
      state.currentIndex = Number(event.target.value);
      renderParticipant();
    }
  );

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

  $("singleBtn")?.addEventListener("click", async () => {
    const person = state.participants[state.currentIndex];

    if (!person) return;

    try {
      await downloadOne(person);
    } catch (error) {
      alert("Word-Export fehlgeschlagen: " + error.message);
    }
  });

  $("exportAllBtn")?.addEventListener(
    "click",
    exportAll
  );
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}
