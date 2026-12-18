
"use strict";

/*
 * Anwesenheitsmeldungen je Teilnehmer
 * Korrigierte Excel-Auswertung und Word-Erstellung.
 */

const state = {
  workbook: null,
  months: [],
  selectedMonths: [],
  participants: [],
  currentIndex: 0
};

const $ = id => document.getElementById(id);

const WORD_NS =
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

function getCell(sheet, row, col) {
  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: col - 1
  });
  return sheet?.[address]?.v ?? "";
}

function clean(value) {
  return String(value ?? "").trim();
}

function parseExcelDate(value) {
  if (value instanceof Date && !isNaN(value)) {
    return new Date(
      value.getFullYear(),
      value.getMonth(),
      value.getDate()
    );
  }

  if (typeof value === "number" && value > 0) {
    const d = XLSX.SSF.parse_date_code(value);
    if (d) return new Date(d.y, d.m - 1, d.d);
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

    const d = new Date(value);
    if (!isNaN(d)) {
      return new Date(d.getFullYear(), d.getMonth(), d.getDate());
    }
  }

  return null;
}

function formatDate(value) {
  const d = parseExcelDate(value);
  return d ? d.toLocaleDateString("de-DE") : "";
}

function monthSheets() {
  return state.workbook.SheetNames
    .map(name => {
      const match = name.match(/M(\d+)$/i);
      return match
        ? { name, number: Number(match[1]) }
        : null;
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
}

function getMeasureStart() {
  const sheet =
    state.workbook.Sheets["1. Maßnahmemonat M1"];

  if (!sheet) return null;

  // Maßnahmebeginn aus F7.
  return parseExcelDate(getCell(sheet, 7, 6));
}

function getMonthStart(number) {
  const start = getMeasureStart();

  if (!start) {
    throw new Error(
      "Bitte trage im Excel-Blatt „1. Maßnahmemonat M1“ in Zelle F7 den Maßnahmenbeginn ein."
    );
  }

  return new Date(
    start.getFullYear(),
    start.getMonth() + number - 1,
    1
  );
}

function attendanceValue(value) {
  const code = clean(value).toUpperCase();

  const allowed = ["A", "E", "UE", "K", "S", "F", "U"];

  return allowed.includes(code) ? code : "";
}

function readMonth(name) {
  const sheet = state.workbook.Sheets[name];

  if (!sheet) return [];

  const match = name.match(/M(\d+)$/i);
  const number = match ? Number(match[1]) : 1;

  const start = getMonthStart(number);
  const days = new Date(
    start.getFullYear(),
    start.getMonth() + 1,
    0
  ).getDate();

  const people = [];

  for (let row = 14; row <= 113; row++) {
    const person = {
      name: clean(getCell(sheet, row, 2)),
      firstName: clean(getCell(sheet, row, 3)),
      advisor: clean(getCell(sheet, row, 4)),
      gender: clean(getCell(sheet, row, 5)),
      customer: clean(getCell(sheet, row, 6)),
      start: parseExcelDate(getCell(sheet, row, 7)),
      end: parseExcelDate(getCell(sheet, row, 8)),
      month: name,
      monthNumber: number,
      attendance: [],
      changes: {}
    };

    if (
      !person.name &&
      !person.firstName &&
      !person.customer
    ) continue;

    for (let day = 1; day <= days; day++) {
      const date = new Date(
        start.getFullYear(),
        start.getMonth(),
        day
      );

      if ([0, 6].includes(date.getDay())) continue;

      const column = 8 + day;

      person.attendance.push({
        date,
        code: attendanceValue(
          getCell(sheet, row, column)
        )
      });
    }

    people.push(person);
  }

  return people;
}

function showStatus(id, message, type = "") {
  const element = $(id);
  if (!element) return;

  element.textContent = message;
  element.className = type;
}

function renderMonths() {
  const overview = $("overview");
  if (!overview) return;

  overview.innerHTML = `
    <h3>Maßnahmemonate auswählen</h3>
    <div style="display:flex;gap:8px;margin:12px 0">
      <button id="allMonths">Alle auswählen</button>
      <button id="noMonths">Auswahl löschen</button>
    </div>
    <div id="monthOptions"
      style="display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:8px">
    </div>
    <p id="monthCounter"></p>
    <button id="continueMonths" class="btn primary">
      Weiter zur Teilnehmerliste
    </button>
  `;

  const options = $("monthOptions");

  state.months.forEach(month => {
    const label = document.createElement("label");
    label.style.cssText =
      "border:1px solid #ddd;border-radius:8px;padding:10px";

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.value = month.name;
    checkbox.checked =
      state.selectedMonths.includes(month.name);

    checkbox.addEventListener("change", () => {
      if (checkbox.checked) {
        if (!state.selectedMonths.includes(month.name)) {
          state.selectedMonths.push(month.name);
        }
      } else {
        state.selectedMonths =
          state.selectedMonths.filter(x => x !== month.name);
      }
      updateMonthCounter();
    });

    label.append(
      checkbox,
      document.createTextNode(" " + month.name)
    );

    options.appendChild(label);
  });

  $("allMonths").onclick = () => {
    state.selectedMonths = state.months.map(x => x.name);
    renderMonths();
  };

  $("noMonths").onclick = () => {
    state.selectedMonths = [];
    renderMonths();
  };

  $("continueMonths").onclick = loadSelectedMonths;

  updateMonthCounter();
}

function updateMonthCounter() {
  const counter = $("monthCounter");
  if (counter) {
    counter.textContent =
      `${state.selectedMonths.length} von ${state.months.length} Monaten ausgewählt`;
  }
}

function loadSelectedMonths() {
  if (!state.selectedMonths.length) {
    alert("Bitte mindestens einen Monat auswählen.");
    return;
  }

  try {
    if (!getMeasureStart()) {
      throw new Error(
        "Der Maßnahmenbeginn fehlt in Zelle F7 des Blattes M1."
      );
    }

    state.participants = [];

    for (const month of state.selectedMonths) {
      state.participants.push(...readMonth(month));
    }

    if (!state.participants.length) {
      throw new Error("Keine Teilnehmer gefunden.");
    }

    state.currentIndex = 0;

    $("step2")?.classList.remove("hidden");
    $("step3")?.classList.remove("hidden");
    $("step4")?.classList.remove("hidden");

    renderParticipantOptions();
    renderParticipant();

    showStatus(
      "excelStatus",
      `${state.participants.length} Teilnehmer geladen.`,
      "success"
    );
  } catch (error) {
    alert(error.message);
  }
}

function renderParticipantOptions() {
  const select = $("participantSelect");
  if (!select) return;

  select.innerHTML = "";

  state.participants.forEach((person, index) => {
    const option = document.createElement("option");
    option.value = index;
    option.textContent =
      `${person.month} – ${person.firstName} ${person.name} – ${person.customer}`;

    select.appendChild(option);
  });

  select.value = String(state.currentIndex);
}

function getCode(person, index) {
  return person.changes[index] !== undefined
    ? person.changes[index]
    : person.attendance[index].code;
}

function calculate(person) {
  const values = person.attendance.map((_, index) =>
    getCode(person, index)
  );

  const count = code =>
    values.filter(value => value === code).length;

  const A = count("A");
  const E = count("E");
  const UE = count("UE");
  const K = count("K");
  const S = count("S");

  const absent = E + UE + K + S;
  const total = A + absent;

  return {
    days: values.length,
    A,
    E,
    UE,
    K,
    S,
    absent,
    rate: total ? (absent / total * 100).toFixed(1) : "0.0"
  };
}

function renderAttendance(person) {
  const container = $("attGrid");
  if (!container) return;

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
      day.date.toLocaleDateString("de-DE", {
        weekday: "long"
      });

    const valueCell = document.createElement("td");
    const select = document.createElement("select");

    ["", "A", "E", "UE", "K", "S", "F", "U"].forEach(code => {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = code || "–";
      select.appendChild(option);
    });

    select.value = getCode(person, index);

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

function renderSummary(person) {
  const c = calculate(person);
  const box = $("sumBox");
  if (!box) return;

  box.innerHTML = `
    <div class="sum">
      <div>Maßnahmetage<b>${c.days}</b></div>
      <div>Anwesenheit<b>${c.A}</b></div>
      <div>E<b>${c.E}</b></div>
      <div>UE<b>${c.UE}</b></div>
      <div>K<b>${c.K}</b></div>
      <div>S<b>${c.S}</b></div>
      <div>Fehltage<b>${c.absent}</b></div>
      <div>Fehlquote<b>${c.rate}%</b></div>
    </div>
  `;
}

function getWeeks(person) {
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
      code: getCode(person, index)
    });
  });

  return [...weeks.values()].sort(
    (a, b) => a.monday - b.monday
  );
}

function setCellText(cell, value) {
  const paragraphs = [
    ...cell.getElementsByTagNameNS(WORD_NS, "p")
  ];

  let paragraph = paragraphs[0];

  if (!paragraph) {
    paragraph = document.createElementNS(WORD_NS, "w:p");
    cell.appendChild(paragraph);
  }

  let textNodes = [
    ...paragraph.getElementsByTagNameNS(WORD_NS, "t")
  ];

  if (!textNodes.length) {
    const run = document.createElementNS(WORD_NS, "w:r");
    const node = document.createElementNS(WORD_NS, "w:t");
    run.appendChild(node);
    paragraph.appendChild(run);
    textNodes = [node];
  }

  textNodes[0].textContent = String(value ?? "");
  textNodes.slice(1).forEach(node => {
    node.textContent = "";
  });

  paragraphs.slice(1).forEach(p => {
    [...p.getElementsByTagNameNS(WORD_NS, "t")]
      .forEach(node => {
        node.textContent = "";
      });
  });
}

function tableRows(table) {
  return [...table.getElementsByTagNameNS(WORD_NS, "tr")];
}

function rowCells(row) {
  return [...row.getElementsByTagNameNS(WORD_NS, "tc")];
}

async function getTemplate() {
  if (window.require) {
    const fs = window.require("fs");
    const path = window.require("path");
    const filename = path.join(
      __dirname,
      "Anwesenheitsmeldung.docx"
    );

    if (fs.existsSync(filename)) {
      return fs.readFileSync(filename);
    }
  }

  const response = await fetch("./Anwesenheitsmeldung.docx");

  if (!response.ok) {
    throw new Error("Word-Vorlage nicht gefunden.");
  }

  return response.arrayBuffer();
}

async function createWord(person) {
  const zip = await JSZip.loadAsync(await getTemplate());

  const xmlFile = zip.file("word/document.xml");
  if (!xmlFile) {
    throw new Error("Word-Dokument enthält keine document.xml.");
  }

  const xml = await xmlFile.async("string");
  const doc = new DOMParser().parseFromString(
    xml,
    "application/xml"
  );

  if (doc.getElementsByTagName("parsererror").length) {
    throw new Error("Word-Vorlage konnte nicht gelesen werden.");
  }

  const tables = [
    ...doc.getElementsByTagNameNS(WORD_NS, "tbl")
  ];

  if (tables.length !== 5) {
    throw new Error(
      `Erwartet wurden fünf Word-Tabellen, gefunden wurden ${tables.length}.`
    );
  }

  /*
   * Vorhandene Tabellenstruktur und Formatierungen bleiben bestehen.
   * Es werden keine neuen Tabellen erzeugt.
   *
   * Die konkreten Zellpositionen der Originalvorlage müssen anhand
   * der Vorlage endgültig abgeglichen werden, bevor der Export
   * produktiv verwendet wird.
   */

  const infoRows = tableRows(tables[1]);
  const sheet = state.workbook.Sheets[person.month];

  const info = [
    person.firstName + " " + person.name,
    person.customer,
    person.advisor,
    formatDate(person.start),
    formatDate(person.end),
    formatDate(getMeasureStart())
  ];

  infoRows.forEach((row, index) => {
    const cells = rowCells(row);
    if (cells.length < 2 || index >= info.length) return;
    setCellText(cells[1], info[index]);
  });

  const weeks = getWeeks(person);
  const attendanceRows = tableRows(tables[2]).slice(1);

  if (weeks.length > attendanceRows.length) {
    throw new Error(
      "Die Vorlage hat nicht genügend Wochenzeilen für diesen Monat."
    );
  }

  const duration = clean($("umfangInput")?.value) || "8UE/6h";

  attendanceRows.forEach((row, index) => {
    const cells = rowCells(row);
    const week = weeks[index];

    if (!week) {
      cells.forEach(cell => setCellText(cell, ""));
      return;
    }

    if (cells.length < 6) return;

    setCellText(
      cells[0],
      String(week.monday.toLocaleDateString("de-DE"))
    );

    for (let weekday = 0; weekday < 5; weekday++) {
      const date = new Date(week.monday);
      date.setDate(date.getDate() + weekday);

      const entry = week.days.find(item =>
        item.date.toDateString() === date.toDateString()
      );

      const label =
        date.toLocaleDateString("de-DE", {
          day: "2-digit",
          month: "2-digit"
        });

      setCellText(
        cells[weekday + 1],
        entry
          ? `${label} ${duration} ${entry.code}`
          : `${label} –`
      );
    }
  });

  const counts = calculate(person);
  const summaryRows = tableRows(tables[3]);

  if (summaryRows[1]) {
    const cells = rowCells(summaryRows[1]);

    const values = [
      counts.days,
      counts.A,
      counts.E,
      counts.UE,
      counts.K,
      counts.S,
      counts.absent,
      counts.rate + "%"
    ];

    cells.forEach((cell, index) => {
      setCellText(cell, values[index] ?? "");
    });
  }

  const invoice = clean($("rechnungInput")?.value);

  if (invoice) {
    const paragraphs = [
      ...doc.getElementsByTagNameNS(WORD_NS, "p")
    ];

    paragraphs.forEach(paragraph => {
      const nodes = [
        ...paragraph.getElementsByTagNameNS(WORD_NS, "t")
      ];

      if (!nodes.length) return;

      const content = nodes.map(n => n.textContent).join("");

      if (content.includes("Rechnung Nr.")) {
        nodes[0].textContent = content.replace(
          /Rechnung Nr\.\s*.*/,
          "Rechnung Nr. " + invoice
        );
        nodes.slice(1).forEach(n => n.textContent = "");
      }
    });
  }

  zip.file(
    "word/document.xml",
    new XMLSerializer().serializeToString(doc)
  );

  return zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

function download(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");

  link.href = url;
  link.download = filename;

  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

function participantFilename(person) {
  return [
    person.firstName,
    person.name,
    person.customer || "Teilnehmer",
    "Anwesenheitsmeldung.docx"
  ].join("_").replace(/[\\/:*?"<>|]/g, "_");
}

async function renderPreview(person) {
  const box = $("previewBox");
  if (!box) return;

  box.textContent = "Vorschau wird erstellt …";

  try {
    const blob = await createWord(person);

    if (window.docxPreview?.renderAsync) {
      box.innerHTML = "";
      await window.docxPreview.renderAsync(blob, box);
    } else {
      box.textContent =
        "Vorschau nicht verfügbar. Der Word-Export kann verwendet werden.";
    }
  } catch (error) {
    console.error(error);
    box.textContent = "Vorschaufehler: " + error.message;
  }
}

function renderParticipant() {
  const person = state.participants[state.currentIndex];
  if (!person) return;

  $("participantSelect").value = String(state.currentIndex);

  renderAttendance(person);
  renderSummary(person);
  renderPreview(person);

  $("prevBtn").disabled = state.currentIndex === 0;
  $("nextBtn").disabled =
    state.currentIndex === state.participants.length - 1;
}

async function exportOne() {
  const person = state.participants[state.currentIndex];
  if (!person) return;

  const blob = await createWord(person);
  download(blob, participantFilename(person));
}

async function exportAll() {
  const button = $("exportAllBtn");
  const oldText = button?.textContent;

  try {
    if (button) {
      button.disabled = true;
      button.textContent = "ZIP wird erstellt …";
    }

    const zip = new JSZip();

    for (let i = 0; i < state.participants.length; i++) {
      const person = state.participants[i];

      if (button) {
        button.textContent =
          `Dokument ${i + 1}/${state.participants.length}`;
      }

      zip.file(
        participantFilename(person),
        await createWord(person)
      );
    }

    const blob = await zip.generateAsync({
      type: "blob"
    });

    download(blob, "Anwesenheitsmeldungen.zip");
  } catch (error) {
    console.error(error);
    alert("Exportfehler: " + error.message);
  } finally {
    if (button) {
      button.disabled = false;
      button.textContent = oldText;
    }
  }
}

async function uploadExcel(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  try {
    showStatus(
      "excelStatus",
      "Excel-Datei wird eingelesen …"
    );

    state.workbook = XLSX.read(
      await file.arrayBuffer(),
      {
        type: "array",
        cellDates: true,
        cellFormula: true
      }
    );

    state.months = monthSheets();
    state.selectedMonths = [];

    if (!state.months.length) {
      throw new Error("Keine Monatsblätter M1 bis M37 gefunden.");
    }

    renderMonths();

    showStatus(
      "excelStatus",
      `${state.months.length} Monatsblätter gefunden.`
    );
  } catch (error) {
    console.error(error);
    showStatus("excelStatus", error.message);
  }
}

function init() {
  $("excelInput")?.addEventListener("change", uploadExcel);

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

  $("singleBtn")?.addEventListener("click", () => {
    exportOne().catch(error => alert(error.message));
  });

  $("exportAllBtn")?.addEventListener("click", exportAll);
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init);
} else {
  init();
}
