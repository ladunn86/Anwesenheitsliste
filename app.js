
"use strict";

/*
 * ANWESENHEITSMELDUNGEN JE TEILNEHMER
 *
 * - Excel-Datei auswählen
 * - Maßnahmemonate auswählen
 * - Teilnehmerdaten und Anwesenheit einlesen
 * - Anwesenheit einzeln korrigieren
 * - Original-Word-Vorlage befüllen
 * - Einzelne Word-Dateien oder ZIP exportieren
 */

const state = {
  workbook: null,
  months: [],
  selectedMonths: [],
  participants: [],
  currentIndex: 0,
  previewVersion: 0
};

const $ = id => document.getElementById(id);

const ATTENDANCE_CODES = ["A", "E", "UE", "K", "S", "F", "U"];

function status(id, message, type = "info") {
  const element = $(id);
  if (!element) return;

  element.textContent = message;
  element.className = "status " + type;
}

function show(id) {
  $(id)?.classList.remove("hidden");
}

function hide(id) {
  $(id)?.classList.add("hidden");
}

function cell(sheet, row, column) {
  if (!sheet || !window.XLSX) return "";

  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: column - 1
  });

  const value = sheet[address];

  return value && value.v !== undefined ? value.v : "";
}

function text(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim();
}

function dateValue(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return new Date(
      value.getFullYear(),
      value.getMonth(),
      value.getDate()
    );
  }

  if (typeof value === "number" && value > 0) {
    const parsed = XLSX.SSF.parse_date_code(value);

    if (parsed && parsed.y >= 1900) {
      return new Date(
        parsed.y,
        parsed.m - 1,
        parsed.d
      );
    }
  }

  if (typeof value === "string" && value.trim()) {
    const input = value.trim();

    const germanDate = input.match(
      /^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/
    );

    if (germanDate) {
      return new Date(
        Number(germanDate[3]),
        Number(germanDate[2]) - 1,
        Number(germanDate[1])
      );
    }

    const parsed = new Date(input);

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

  if (!date) return text(value);

  return date.toLocaleDateString("de-DE");
}

function formatDateShort(date) {
  return date.toLocaleDateString("de-DE", {
    day: "2-digit",
    month: "2-digit"
  });
}

function getMonthSheets(workbook) {
  return workbook.SheetNames
    .map(name => {
      /*
       * Das erste Blatt heißt:
       * "1. Maßnahmemonat M1"
       *
       * Die folgenden Blätter heißen:
       * "M2", "M3", ... "M37"
       */
      const match = name.match(/(?:^|\s)M(\d+)$/i);

      if (!match) return null;

      return {
        name,
        number: Number(match[1])
      };
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
}

function getMeasureStartDate() {
  const firstSheet =
    state.workbook?.Sheets?.["1. Maßnahmemonat M1"];

  if (!firstSheet) return null;

  /*
   * In der BA-Excel-Vorlage:
   * F7 = Beginn der Maßnahme
   * G7 = Ende der Maßnahme
   * F8 = daraus berechneter Monat
   *
   * F7 ist das Eingabefeld.
   * Die Formel in F8 wird hier nicht benötigt.
   */
  return dateValue(cell(firstSheet, 7, 6));
}

function getMeasureEndDate() {
  const firstSheet =
    state.workbook?.Sheets?.["1. Maßnahmemonat M1"];

  if (!firstSheet) return null;

  return dateValue(cell(firstSheet, 7, 7));
}

function getMonthStartDate(monthNumber) {
  const measureStart = getMeasureStartDate();

  if (!measureStart) return null;

  return new Date(
    measureStart.getFullYear(),
    measureStart.getMonth() + monthNumber - 1,
    1
  );
}

function renderMonthSelection() {
  const overview = $("overview");

  if (!overview) return;

  overview.innerHTML = `
    <div style="margin-top:16px">
      <h3>Maßnahmemonate auswählen</h3>

      <p class="hint">
        Wähle die Monate aus, für die Anwesenheitsmeldungen
        erstellt werden sollen.
      </p>

      <div style="
        display:flex;
        gap:8px;
        flex-wrap:wrap;
        margin-bottom:12px
      ">
        <button type="button" id="selectAllMonths">
          Alle auswählen
        </button>

        <button type="button" id="clearMonths">
          Auswahl löschen
        </button>
      </div>

      <div id="monthList" style="
        display:grid;
        grid-template-columns:repeat(auto-fill,minmax(150px,1fr));
        gap:8px
      "></div>

      <p id="monthCount" class="hint"></p>

      <button
        type="button"
        class="btn primary"
        id="continueBtn"
      >
        Weiter zur Teilnehmerliste
      </button>
    </div>
  `;

  const list = $("monthList");

  state.months.forEach(month => {
    const label = document.createElement("label");

    label.style.cssText = `
      border:1px solid #d9dee7;
      border-radius:8px;
      padding:10px;
      display:flex;
      gap:8px;
      align-items:center;
    `;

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
          state.selectedMonths.filter(
            name => name !== month.name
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

  $("selectAllMonths").onclick = () => {
    state.selectedMonths =
      state.months.map(month => month.name);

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

  if (!element) return;

  element.textContent =
    `${state.selectedMonths.length} von ` +
    `${state.months.length} Monaten ausgewählt`;
}

function readParticipants(sheetName) {
  const sheet = state.workbook.Sheets[sheetName];

  if (!sheet) return [];

  const monthInfo = state.months.find(
    month => month.name === sheetName
  );

  if (!monthInfo) return [];

  const monthNumber = monthInfo.number;
  const monthStart = getMonthStartDate(monthNumber);

  if (!monthStart) {
    throw new Error(
      "Das Maßnahmebeginn-Datum fehlt.\n\n" +
      "Bitte trage im Excel-Blatt " +
      "„1. Maßnahmemonat M1“ in Zelle F7 " +
      "den Beginn der Maßnahme ein und speichere die Excel-Datei."
    );
  }

  const year = monthStart.getFullYear();
  const month = monthStart.getMonth();

  const daysInMonth = new Date(
    year,
    month + 1,
    0
  ).getDate();

  const participants = [];

  /*
   * Teilnehmerbereich der BA-Vorlage:
   * Zeilen 14 bis 113
   *
   * B = Name
   * C = Vorname
   * D = Org.Z./Berater
   * E = Geschlecht
   * F = Kundennummer
   * G = Beginn
   * H = Ende
   * I bis AM = Tagesfelder
   */

  for (let row = 14; row <= 113; row++) {
    const name = text(cell(sheet, row, 2));
    const firstName = text(cell(sheet, row, 3));
    const customer = text(cell(sheet, row, 6));

    if (!name && !firstName && !customer) {
      continue;
    }

    const attendance = [];

    for (let day = 1; day <= daysInMonth; day++) {
      const date = new Date(year, month, day);

      /*
       * Die Word-Vorlage enthält Montag bis Freitag.
       * Samstage und Sonntage werden deshalb ausgelassen.
       */
      if (date.getDay() === 0 || date.getDay() === 6) {
        continue;
      }

      /*
       * I = Spalte 9 = Tag 1
       * AM = Spalte 39 = Tag 31
       */
      const column = 8 + day;

      const code = text(
        cell(sheet, row, column)
      ).toUpperCase();

      attendance.push({
        date,
        code: ATTENDANCE_CODES.includes(code)
          ? code
          : ""
      });
    }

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
      monthNumber,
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

  const measureStart = getMeasureStartDate();

  if (!measureStart) {
    alert(
      "Das Maßnahmebeginn-Datum fehlt.\n\n" +
      "Bitte trage in der Excel-Datei im Blatt " +
      "„1. Maßnahmemonat M1“ in Zelle F7 " +
      "den Beginn der Maßnahme ein und speichere die Datei."
    );

    return;
  }

  state.participants = [];

  try {
    state.selectedMonths.forEach(monthName => {
      const people = readParticipants(monthName);

      people.forEach(person => {
        state.participants.push(person);
      });
    });
  } catch (error) {
    alert(error.message);
    return;
  }

  if (!state.participants.length) {
    alert(
      "In den ausgewählten Monaten wurden keine Teilnehmer gefunden."
    );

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
    `${state.participants.length} Teilnehmerdatensätze aus ` +
    `${state.selectedMonths.length} ausgewählten Monaten geladen.`,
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
      `${person.month} – ` +
      `${person.firstName} ${person.name} ` +
      `(${person.customer || "ohne Kundennr."})`;

    select.appendChild(option);
  });

  select.value = String(state.currentIndex);
}

function renderParticipant() {
  const person = state.participants[state.currentIndex];

  if (!person) return;

  $("participantSelect").value =
    String(state.currentIndex);

  renderAttendance(person);
  renderSummary(person);
  renderPreview(person);

  $("prevBtn").disabled =
    state.currentIndex === 0;

  $("nextBtn").disabled =
    state.currentIndex === state.participants.length - 1;
}

function getAttendanceCode(person, index) {
  if (
    Object.prototype.hasOwnProperty.call(
      person.changes,
      index
    )
  ) {
    return person.changes[index];
  }

  return person.attendance[index].code;
}

function renderAttendance(person) {
  const container = $("attGrid");

  if (!container) return;

  if (!person.attendance.length) {
    container.innerHTML =
      "<p>Keine Tagesdaten gefunden.</p>";

    return;
  }

  const table = document.createElement("table");

  table.className = "att";

  const head = document.createElement("tr");

  head.innerHTML = `
    <th>Datum</th>
    <th>Wochentag</th>
    <th>Eintrag</th>
  `;

  table.appendChild(head);

  person.attendance.forEach((day, index) => {
    const row = document.createElement("tr");

    const dateCell = document.createElement("td");
    dateCell.textContent = formatDate(day.date);

    const weekdayCell = document.createElement("td");

    weekdayCell.textContent =
      day.date.toLocaleDateString(
        "de-DE",
        { weekday: "long" }
      );

    const valueCell = document.createElement("td");

    const select = document.createElement("select");

    const emptyOption = document.createElement("option");

    emptyOption.value = "";
    emptyOption.textContent = "–";

    select.appendChild(emptyOption);

    ATTENDANCE_CODES.forEach(code => {
      const option = document.createElement("option");

      option.value = code;
      option.textContent = code;

      select.appendChild(option);
    });

    select.value = getAttendanceCode(person, index);

    select.addEventListener("change", () => {
      person.changes[index] = select.value;

      renderSummary(person);
      renderPreview(person);
    });

    valueCell.appendChild(select);

    row.append(
      dateCell,
      weekdayCell,
      valueCell
    );

    table.appendChild(row);
  });

  container.replaceChildren(table);
}

function getCounts(person) {
  const values = person.attendance.map(
    (day, index) => getAttendanceCode(person, index)
  );

  const count = code =>
    values.filter(value => value === code).length;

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
      <div>
        Maßnahmetage
        <b>${counts.days}</b>
      </div>

      <div>
        Anwesenheit
        <b>${counts.attendance}</b>
      </div>

      <div>
        E
        <b>${counts.E}</b>
      </div>

      <div>
        UE
        <b>${counts.UE}</b>
      </div>

      <div>
        K
        <b>${counts.K}</b>
      </div>

      <div>
        S
        <b>${counts.S}</b>
      </div>

      <div>
        Fehltage gesamt
        <b>${counts.absences}</b>
      </div>

      <div>
        Fehlquote
        <b>${counts.rate}%</b>
      </div>
    </div>
  `;
}

function escapeHtml(value) {
  return String(value ?? "").replace(
    /[&<>"']/g,
    character => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    })[character]
  );
}

async function renderPreview(person) {
  const box = $("previewBox");

  if (!box || !person) return;

  const currentVersion = ++state.previewVersion;

  box.innerHTML =
    "<p>Original-Word-Vorlage wird vorbereitet …</p>";

  try {
    const blob = await makeDocument(person);

    if (currentVersion !== state.previewVersion) {
      return;
    }

    if (
      window.docxPreview &&
      typeof window.docxPreview.renderAsync === "function"
    ) {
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
        "<p>Die Word-Vorschau ist nicht verfügbar. " +
        "Der Word-Export kann trotzdem erstellt werden.</p>";
    }
  } catch (error) {
    console.error(error);

    if (currentVersion === state.previewVersion) {
      box.innerHTML =
        `<p>Vorschau nicht möglich: ${
          escapeHtml(error.message)
        }</p>`;
    }
  }
}

async function loadTemplateBytes() {
  /*
   * Electron:
   * Die Word-Vorlage liegt im Anwendungsverzeichnis.
   *
   * Browser:
   * Die Word-Vorlage liegt neben index.html.
   */

  if (window.require) {
    const fs = window.require("fs");
    const path = window.require("path");

    const candidates = [
      path.join(__dirname, "Anwesenheitsmeldung.docx")
    ];

    if (process.resourcesPath) {
      candidates.push(
        path.join(
          process.resourcesPath,
          "app.asar",
          "Anwesenheitsmeldung.docx"
        )
      );

      candidates.push(
        path.join(
          process.resourcesPath,
          "app",
          "Anwesenheitsmeldung.docx"
        )
      );
    }

    for (const candidate of candidates) {
      try {
        if (fs.existsSync(candidate)) {
          return fs.readFileSync(candidate);
        }
      } catch (error) {
        console.warn(
          "Vorlagenpfad konnte nicht gelesen werden:",
          candidate,
          error
        );
      }
    }

    throw new Error(
      "Die Datei Anwesenheitsmeldung.docx wurde im " +
      "Anwendungsverzeichnis nicht gefunden."
    );
  }

  const response = await fetch("Anwesenheitsmeldung.docx");

  if (!response.ok) {
    throw new Error(
      "Anwesenheitsmeldung.docx wurde nicht gefunden."
    );
  }

  return await response.arrayBuffer();
}

function wordRows(table) {
  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  return Array.from(
    table.getElementsByTagNameNS(ns, "tr")
  );
}

function wordCells(row) {
  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  return Array.from(
    row.getElementsByTagNameNS(ns, "tc")
  );
}

function setWordCell(cellElement, lines) {
  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const xmlNs =
    "http://www.w3.org/XML/1998/namespace";

  const paragraphs = Array.from(
    cellElement.getElementsByTagNameNS(ns, "p")
  );

  lines.forEach((value, index) => {
    let paragraph = paragraphs[index];

    if (!paragraph) {
      paragraph = document.createElementNS(ns, "w:p");
      cellElement.appendChild(paragraph);
    }

    const textNodes = Array.from(
      paragraph.getElementsByTagNameNS(ns, "t")
    );

    if (textNodes.length) {
      textNodes[0].textContent = String(value ?? "");

      textNodes[0].setAttributeNS(
        xmlNs,
        "xml:space",
        "preserve"
      );

      textNodes.slice(1).forEach(node => {
        node.textContent = "";
      });
    } else {
      const run = document.createElementNS(ns, "w:r");
      const textNode = document.createElementNS(ns, "w:t");

      textNode.setAttributeNS(
        xmlNs,
        "xml:space",
        "preserve"
      );

      textNode.textContent = String(value ?? "");

      run.appendChild(textNode);
      paragraph.appendChild(run);
    }
  });

  paragraphs.slice(lines.length).forEach(paragraph => {
    Array.from(
      paragraph.getElementsByTagNameNS(ns, "t")
    ).forEach(node => {
      node.textContent = "";
    });
  });
}

function replaceParagraphText(paragraph, search, replacement) {
  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const nodes = Array.from(
    paragraph.getElementsByTagNameNS(ns, "t")
  );

  if (!nodes.length) return;

  const original = nodes.map(node => node.textContent).join("");

  if (!original.includes(search)) return;

  nodes[0].textContent =
    original.replace(search, replacement);

  nodes[0].setAttributeNS(
    "http://www.w3.org/XML/1998/namespace",
    "xml:space",
    "preserve"
  );

  nodes.slice(1).forEach(node => {
    node.textContent = "";
  });
}

function getISOWeek(date) {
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

  const yearStart = new Date(
    Date.UTC(d.getUTCFullYear(), 0, 1)
  );

  return Math.ceil(
    (
      (d - yearStart) / 86400000 + 1
    ) / 7
  );
}

function getWeeks(person) {
  const weekMap = new Map();

  person.attendance.forEach((day, index) => {
    const date = day.date;

    const monday = new Date(
      date.getFullYear(),
      date.getMonth(),
      date.getDate()
    );

    monday.setDate(
      monday.getDate() -
      ((monday.getDay() + 6) % 7)
    );

    const key = [
      monday.getFullYear(),
      monday.getMonth(),
      monday.getDate()
    ].join("-");

    if (!weekMap.has(key)) {
      weekMap.set(key, {
        monday,
        days: []
      });
    }

    weekMap.get(key).days.push({
      date,
      code: getAttendanceCode(person, index)
    });
  });

  return Array.from(weekMap.values()).sort(
    (a, b) => a.monday - b.monday
  );
}

async function makeDocument(person) {
  if (!window.JSZip) {
    throw new Error(
      "Die ZIP-Bibliothek JSZip wurde nicht geladen."
    );
  }

  const templateBytes = await loadTemplateBytes();

  const zip = await JSZip.loadAsync(templateBytes);

  const xmlFile = zip.file("word/document.xml");

  if (!xmlFile) {
    throw new Error(
      "Die Word-Vorlage enthält keine document.xml-Datei."
    );
  }

  const xmlText = await xmlFile.async("string");

  const parser = new DOMParser();

  const xmlDoc = parser.parseFromString(
    xmlText,
    "application/xml"
  );

  if (
    xmlDoc.getElementsByTagName("parsererror").length
  ) {
    throw new Error(
      "Die Word-Vorlage konnte nicht gelesen werden."
    );
  }

  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const tables = Array.from(
    xmlDoc.getElementsByTagNameNS(ns, "tbl")
  );

  /*
   * Originalvorlage:
   *
   * Tabelle 0 = Kopfzeile
   * Tabelle 1 = Teilnehmer- und Maßnahmedaten
   * Tabelle 2 = Anwesenheit nach Kalenderwochen
   * Tabelle 3 = Zusammenfassung
   * Tabelle 4 = Unterschriften
   */

  if (tables.length < 5) {
    throw new Error(
      "Die Word-Vorlage enthält nicht die erwarteten fünf Tabellen."
    );
  }

  const sheet = state.workbook.Sheets[person.month];

  if (!sheet) {
    throw new Error(
      `Das Excel-Blatt ${person.month} wurde nicht gefunden.`
    );
  }

  const measureNumber = text(
    cell(sheet, 1, 6)
  );

  const measureName =
    text(cell(sheet, 2, 6)) ||
    text(cell(sheet, 2, 2));

  const provider = text(
    cell(sheet, 3, 6)
  );

  const measureStart = getMeasureStartDate();
  const measureEnd = getMeasureEndDate();

  const counts = getCounts(person);

  /*
   * Tabelle 1:
   * Maßnahmen- und Teilnehmerdaten.
   */

  const infoRows = wordRows(tables[1]);

  const measurePeriod = [
    measureStart ? formatDate(measureStart) : "",
    measureEnd ? formatDate(measureEnd) : ""
  ].filter(Boolean).join(" – ");

  const participationPeriod = [
    person.start ? formatDate(person.start) : "",
    person.end ? formatDate(person.end) : ""
  ].filter(Boolean).join(" – ");

  const info = [
    [
      measureNumber,
      `${person.firstName} ${person.name}`.trim()
    ],
    [
      measureName,
      person.customer
    ],
    [
      measurePeriod,
      participationPeriod
    ],
    [
      provider,
      person.advisor
    ]
  ];

  infoRows.forEach((row, index) => {
    const cells = wordCells(row);

    if (cells.length < 4 || !info[index]) {
      return;
    }

    setWordCell(cells[1], [info[index][0]]);
    setWordCell(cells[3], [info[index][1]]);
  });

  /*
   * Rechnungsnummer im vorhandenen Word-Absatz ersetzen.
   * Die vorhandene Absatzformatierung bleibt erhalten.
   */

  const paragraphs = Array.from(
    xmlDoc.getElementsByTagNameNS(ns, "p")
  );

  const invoiceParagraph = paragraphs.find(paragraph => {
    const content = Array.from(
      paragraph.getElementsByTagNameNS(ns, "t")
    ).map(node => node.textContent).join("");

    return content.includes("Anlage zur Rechnung Nr.");
  });

  if (invoiceParagraph) {
    const invoice =
      text($("rechnungInput")?.value) ||
      "______________";

    replaceParagraphText(
      invoiceParagraph,
      "______________",
      invoice
    );
  }

  /*
   * Tabelle 2:
   * Anwesenheit nach Kalenderwochen.
   */

  const attendanceTable = tables[2];

  const attendanceRows = wordRows(attendanceTable);

  const weeks = getWeeks(person);

  const weekRows = attendanceRows.slice(1);

  if (weeks.length > weekRows.length) {
    throw new Error(
      "Die Word-Vorlage hat zu wenige Kalenderwochen-Zeilen."
    );
  }

  const duration =
    text($("umfangInput")?.value) || "8UE/6h";

  weekRows.forEach((row, rowIndex) => {
    const cells = wordCells(row);
    const week = weeks[rowIndex];

    if (cells.length < 6) return;

    if (!week) {
      cells.forEach(cellElement => {
        setWordCell(cellElement, [""]);
      });

      return;
    }

    setWordCell(
      cells[0],
      [String(getISOWeek(week.monday))]
    );

    for (let dayIndex = 0; dayIndex < 5; dayIndex++) {
      const date = new Date(
        week.monday.getFullYear(),
        week.monday.getMonth(),
        week.monday.getDate() + dayIndex
      );

      const item = week.days.find(entry =>
        entry.date.getFullYear() === date.getFullYear() &&
        entry.date.getMonth() === date.getMonth() &&
        entry.date.getDate() === date.getDate()
      );

      const dateLabel = formatDateShort(date);

      if (item) {
        setWordCell(
          cells[dayIndex + 1],
          [
            `${dateLabel}   ${duration}`,
            item.code || "–"
          ]
        );
      } else {
        setWordCell(
          cells[dayIndex + 1],
          [
            `${dateLabel}   –`,
            "–"
          ]
        );
      }
    }
  });

  /*
   * Tabelle 3:
   * Zusammenfassung.
   */

  const summaryRows = wordRows(tables[3]);

  if (summaryRows.length >= 2) {
    const summaryCells = wordCells(summaryRows[1]);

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

    summaryCells.forEach((cellElement, index) => {
      setWordCell(
        cellElement,
        [String(values[index] ?? "")]
      );
    });
  }

  /*
   * Tabelle 4:
   * Unterschriften und Ort/Datum.
   */

  const footerRows = wordRows(tables[4]);

  if (footerRows.length) {
    const footerCells = wordCells(footerRows[0]);

    const place = text($("ortInput")?.value);
    const date = text($("datumInput")?.value);

    const placeDate = [place, date]
      .filter(Boolean)
      .join(", ");

    if (footerCells[0]) {
      setWordCell(
        footerCells[0],
        [
          "Maßnahmeträger",
          placeDate,
          "Ort, Datum",
          "",
          "Unterschrift und Firmenstempel des Trägers"
        ]
      );
    }

    if (footerCells[1]) {
      setWordCell(
        footerCells[1],
        [
          "Teilnehmer/in",
          placeDate,
          "Ort, Datum",
          "",
          `Unterschrift ${person.firstName} ${person.name}`
        ]
      );
    }
  }

  /*
   * Geänderte Word-Datei wieder in das Original-ZIP schreiben.
   * Alle übrigen Bestandteile der Vorlage bleiben erhalten.
   */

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
  const clean = value =>
    String(value || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .replace(/\s+/g, "_")
      .replace(/^_+|_+$/g, "");

  return (
    `${clean(person.month)}_` +
    `${clean(person.firstName)}_` +
    `${clean(person.name)}_` +
    `Anwesenheitsmeldung.docx`
  );
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);

  const link = document.createElement("a");

  link.href = url;
  link.download = filename;

  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(() => {
    URL.revokeObjectURL(url);
  }, 3000);
}

async function downloadOne(person) {
  if (!person) {
    throw new Error("Es wurde kein Teilnehmer ausgewählt.");
  }

  const blob = await makeDocument(person);

  downloadBlob(
    blob,
    fileName(person)
  );
}

async function exportAll() {
  if (!window.JSZip) {
    alert("Die ZIP-Bibliothek wurde nicht geladen.");
    return;
  }

  if (!state.participants.length) {
    alert("Es sind keine Teilnehmer zum Export vorhanden.");
    return;
  }

  const button = $("exportAllBtn");

  button.disabled = true;
  button.textContent = "ZIP wird erstellt …";

  const resultElement = $("exportResult");

  if (resultElement) {
    resultElement.textContent =
      "Die Word-Dokumente werden erstellt …";
  }

  try {
    const zip = new JSZip();

    for (
      let index = 0;
      index < state.participants.length;
      index++
    ) {
      const person = state.participants[index];

      if (resultElement) {
        resultElement.textContent =
          `Dokument ${index + 1} von ` +
          `${state.participants.length} wird erstellt …`;
      }

      const blob = await makeDocument(person);

      zip.file(
        fileName(person),
        blob
      );
    }

    const result = await zip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: {
        level: 6
      }
    });

    downloadBlob(
      result,
      "Anwesenheitsmeldungen.zip"
    );

    if (resultElement) {
      resultElement.textContent =
        `${state.participants.length} Word-Dokumente ` +
        `wurden in der ZIP-Datei erstellt.`;
    }
  } catch (error) {
    console.error(error);

    if (resultElement) {
      resultElement.textContent =
        "Exportfehler: " + error.message;
    }

    alert(
      "Der Export ist fehlgeschlagen:\n\n" +
      error.message
    );
  } finally {
    button.disabled = false;
    button.textContent = "📦 Alle als ZIP exportieren";
  }
}

async function handleExcelUpload(event) {
  const file = event.target.files?.[0];

  if (!file) return;

  try {
    status(
      "excelStatus",
      "Excel-Datei wird eingelesen …",
      "info"
    );

    hide("step2");
    hide("step3");
    hide("step4");

    $("overview").innerHTML = "";

    state.workbook = null;
    state.months = [];
    state.selectedMonths = [];
    state.participants = [];
    state.currentIndex = 0;

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      cellFormula: true
    });

    state.months = getMonthSheets(state.workbook);

    if (!state.months.length) {
      throw new Error(
        "Es wurden keine Monatsblätter gefunden. " +
        "Erwartet werden „1. Maßnahmemonat M1“, „M2“ usw."
      );
    }

    const firstSheet =
      state.workbook.Sheets["1. Maßnahmemonat M1"];

    if (!firstSheet) {
      throw new Error(
        "Das erste Monatsblatt „1. Maßnahmemonat M1“ fehlt."
      );
    }

    renderMonthSelection();

    const measureStart = getMeasureStartDate();

    if (measureStart) {
      status(
        "excelStatus",
        `${state.months.length} Monatsblätter erkannt. ` +
        `Maßnahmebeginn: ${formatDate(measureStart)}.`,
        "ok"
      );
    } else {
      status(
        "excelStatus",
        `${state.months.length} Monatsblätter erkannt. ` +
        "Bitte prüfe vor dem Fortfahren das Maßnahmebeginn-Datum in F7.",
        "warn"
      );
    }
  } catch (error) {
    console.error(error);

    status(
      "excelStatus",
      error.message,
      "bad"
    );
  }
}

function init() {
  if (!window.XLSX) {
    status(
      "excelStatus",
      "Die Excel-Bibliothek XLSX wurde nicht geladen.",
      "bad"
    );

    return;
  }

  if (!window.JSZip) {
    status(
      "excelStatus",
      "Die ZIP-Bibliothek JSZip wurde nicht geladen.",
      "bad"
    );

    return;
  }

  $("excelInput")?.addEventListener(
    "change",
    handleExcelUpload
  );

  $("prevBtn")?.addEventListener("click", () => {
    if (state.currentIndex > 0) {
      state.currentIndex--;
      renderParticipant();
    }
  });

  $("nextBtn")?.addEventListener("click", () => {
    if (
      state.currentIndex <
      state.participants.length - 1
    ) {
      state.currentIndex++;
      renderParticipant();
    }
  });

  $("participantSelect")?.addEventListener(
    "change",
    event => {
      state.currentIndex = Number(event.target.value);
      renderParticipant();
    }
  );

  $("singleBtn")?.addEventListener(
    "click",
    async () => {
      try {
        const person =
          state.participants[state.currentIndex];

        await downloadOne(person);

        $("singleResult").textContent =
          "Das Word-Dokument wurde erstellt.";
      } catch (error) {
        console.error(error);

        $("singleResult").textContent =
          "Fehler: " + error.message;

        alert(
          "Word-Export fehlgeschlagen:\n\n" +
          error.message
        );
      }
    }
  );

  $("exportAllBtn")?.addEventListener(
    "click",
    exportAll
  );
}

if (document.readyState === "loading") {
  document.addEventListener(
    "DOMContentLoaded",
    init
  );
} else {
  init();
}
