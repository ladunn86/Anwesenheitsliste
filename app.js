
"use strict";

/*
 * ANWESENHEITSMELDUNGEN JE TEILNEHMER
 * Excel-Datei einlesen, Monate auswählen, Teilnehmer prüfen,
 * Word-Dokumente anhand der Originalvorlage erstellen und als ZIP exportieren.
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
  if (!sheet) return "";
  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: column - 1
  });
  const value = sheet[address];
  return value ? value.v : "";
}

function text(value) {
  return String(value ?? "").trim();
}

function parseDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return new Date(
      value.getFullYear(),
      value.getMonth(),
      value.getDate()
    );
  }

  if (typeof value === "number" && value > 0) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y >= 1900) {
      return new Date(parsed.y, parsed.m - 1, parsed.d);
    }
  }

  if (typeof value === "string" && value.trim()) {
    const input = value.trim();

    const german = input.match(
      /^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/
    );

    if (german) {
      return new Date(
        Number(german[3]),
        Number(german[2]) - 1,
        Number(german[1])
      );
    }

    const parsed = new Date(input);
    if (!Number.isNaN(parsed.getTime())) {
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
  const date = parseDate(value);
  return date ? date.toLocaleDateString("de-DE") : text(value);
}

function getMonthSheets(workbook) {
  return workbook.SheetNames
    .map(name => {
      const match = name.match(/(?:^|\s)M(\d+)$/i);
      return match
        ? { name, number: Number(match[1]) }
        : null;
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
}

function getMeasureStartDate() {
  const firstSheet =
    state.workbook?.Sheets["1. Maßnahmemonat M1"];

  if (!firstSheet) return null;

  // In der BA-Vorlage steht der Maßnahmenbeginn in F7.
  return parseDate(cell(firstSheet, 7, 6));
}

function getMonthStart(monthNumber) {
  const start = getMeasureStartDate();

  if (!start) {
    throw new Error(
      "Im Excel-Blatt „1. Maßnahmemonat M1“ fehlt der Maßnahmenbeginn in Zelle F7. Bitte trage dort ein gültiges Datum ein und speichere die Excel-Datei."
    );
  }

  return new Date(
    start.getFullYear(),
    start.getMonth() + monthNumber - 1,
    1
  );
}

function getAttendanceCode(value) {
  const raw = text(value).toUpperCase();

  if (!raw) return "";

  // Erlaubte Einträge aus der Anwesenheitsliste.
  const match = raw.match(/^(A|E|UE|K|S|F|U)$/);
  if (match) return match[1];

  return "";
}

function readParticipants(sheetName) {
  const sheet = state.workbook.Sheets[sheetName];
  if (!sheet) return [];

  const match = sheetName.match(/M(\d+)$/i);
  const monthNumber = match ? Number(match[1]) : 1;
  const monthStart = getMonthStart(monthNumber);

  const daysInMonth = new Date(
    monthStart.getFullYear(),
    monthStart.getMonth() + 1,
    0
  ).getDate();

  const participants = [];

  // Teilnehmerzeilen der Originalvorlage: 14 bis 113.
  for (let row = 14; row <= 113; row++) {
    const name = text(cell(sheet, row, 2));
    const firstName = text(cell(sheet, row, 3));
    const customer = text(cell(sheet, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    // Spalte I ist Tag 1, AM ist Tag 31.
    for (let day = 1; day <= daysInMonth; day++) {
      const date = new Date(
        monthStart.getFullYear(),
        monthStart.getMonth(),
        day
      );

      // Die Word-Tabelle enthält nur Montag bis Freitag.
      if (date.getDay() === 0 || date.getDay() === 6) {
        continue;
      }

      const column = 8 + day;
      const code = getAttendanceCode(
        cell(sheet, row, column)
      );

      attendance.push({
        date,
        code
      });
    }

    participants.push({
      name,
      firstName,
      advisor: text(cell(sheet, row, 4)),
      gender: text(cell(sheet, row, 5)),
      customer,
      start: parseDate(cell(sheet, row, 7)),
      end: parseDate(cell(sheet, row, 8)),
      attendance,
      month: sheetName,
      monthNumber,
      changes: {}
    });
  }

  return participants;
}

function renderMonthSelection() {
  const overview = $("overview");
  if (!overview) return;

  overview.innerHTML = `
    <div style="margin-top:16px">
      <h3>Maßnahmemonate auswählen</h3>
      <p class="hint">
        Wähle die Monate aus, für die Anwesenheitsmeldungen erstellt werden sollen.
      </p>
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

function loadSelectedMonths() {
  if (!state.selectedMonths.length) {
    alert("Bitte mindestens einen Monat auswählen.");
    return;
  }

  try {
    // Der Maßnahmenbeginn wird vor dem Einlesen geprüft.
    if (!getMeasureStartDate()) {
      throw new Error(
        "Bitte trage im Blatt „1. Maßnahmemonat M1“ in F7 den Maßnahmenbeginn ein."
      );
    }

    state.participants = [];

    state.selectedMonths.forEach(monthName => {
      const people = readParticipants(monthName);
      state.participants.push(...people);
    });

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
      `${state.participants.length} Teilnehmer aus ${state.selectedMonths.length} Monaten geladen.`,
      "ok"
    );
  } catch (error) {
    console.error(error);
    alert(error.message);
  }
}

function renderParticipantSelect() {
  const select = $("participantSelect");
  if (!select) return;

  select.innerHTML = "";

  state.participants.forEach((participant, index) => {
    const option = document.createElement("option");
    option.value = index;
    option.textContent =
      `${participant.month} – ${participant.firstName} ${participant.name} (${participant.customer || "ohne Kundennr."})`;

    select.appendChild(option);
  });

  select.value = String(state.currentIndex);
}

function renderParticipant() {
  const participant = state.participants[state.currentIndex];
  if (!participant) return;

  $("participantSelect").value = String(state.currentIndex);

  renderAttendance(participant);
  renderSummary(participant);
  renderPreview(participant);

  $("prevBtn").disabled = state.currentIndex === 0;
  $("nextBtn").disabled =
    state.currentIndex === state.participants.length - 1;
}

function renderAttendance(participant) {
  const container = $("attGrid");
  if (!container) return;

  if (!participant.attendance.length) {
    container.textContent = "Keine Tagesdaten gefunden.";
    return;
  }

  const table = document.createElement("table");
  table.className = "att";

  const header = document.createElement("tr");
  header.innerHTML =
    "<th>Datum</th><th>Wochentag</th><th>Eintrag</th>";
  table.appendChild(header);

  participant.attendance.forEach((day, index) => {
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

    select.value =
      participant.changes[index] !== undefined
        ? participant.changes[index]
        : day.code;

    select.addEventListener("change", () => {
      participant.changes[index] = select.value;
      renderSummary(participant);
      renderPreview(participant);
    });

    valueCell.appendChild(select);
    row.append(dateCell, weekdayCell, valueCell);
    table.appendChild(row);
  });

  container.replaceChildren(table);
}

function getEffectiveCode(participant, index) {
  return participant.changes[index] !== undefined
    ? participant.changes[index]
    : participant.attendance[index].code;
}

function getCounts(participant) {
  const values = participant.attendance.map((day, index) =>
    getEffectiveCode(participant, index)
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

function renderSummary(participant) {
  const counts = getCounts(participant);
  const box = $("sumBox");
  if (!box) return;

  box.innerHTML = `
    <div class="sum">
      <div>Maßnahmetage<b>${counts.days}</b></div>
      <div>Anwesenheit<b>${counts.attendance}</b></div>
      <div>E<b>${counts.E}</b></div>
      <div>UE<b>${counts.UE}</b></div>
      <div>K<b>${counts.K}</b></div>
      <div>S<b>${counts.S}</b></div>
      <div>Fehltage gesamt<b>${counts.absences}</b></div>
      <div>Fehlquote<b>${counts.rate}%</b></div>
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

async function renderPreview(participant) {
  const box = $("previewBox");
  if (!box || !participant) return;

  box.innerHTML = "<p>Original-Word-Vorlage wird vorbereitet …</p>";

  try {
    const blob = await makeDocument(participant);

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
        "<p>Die Word-Vorschau ist nicht verfügbar. Der Word-Export bleibt verfügbar.</p>";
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
    throw new Error(
      "Die Datei Anwesenheitsmeldung.docx wurde nicht gefunden."
    );
  }

  return await response.arrayBuffer();
}

function wordRows(table) {
  return Array.from(
    table.getElementsByTagNameNS(WORD_NS, "tr")
  );
}

function wordCells(row) {
  return Array.from(
    row.getElementsByTagNameNS(WORD_NS, "tc")
  );
}

function setWordCell(cellElement, lines) {
  const paragraphs = Array.from(
    cellElement.getElementsByTagNameNS(WORD_NS, "p")
  );

  const values = Array.isArray(lines) ? lines : [lines];

  values.forEach((value, index) => {
    let paragraph = paragraphs[index];

    if (!paragraph) {
      paragraph = document.createElementNS(WORD_NS, "w:p");
      cellElement.appendChild(paragraph);
    }

    const textNodes = Array.from(
      paragraph.getElementsByTagNameNS(WORD_NS, "t")
    );

    if (textNodes.length) {
      textNodes[0].textContent = String(value ?? "");
      textNodes.slice(1).forEach(node => {
        node.textContent = "";
      });
    } else {
      const run = document.createElementNS(WORD_NS, "w:r");
      const textNode = document.createElementNS(WORD_NS, "w:t");

      textNode.setAttributeNS(
        "http://www.w3.org/XML/1998/namespace",
        "xml:space",
        "preserve"
      );

      textNode.textContent = String(value ?? "");
      run.appendChild(textNode);
      paragraph.appendChild(run);
    }
  });

  paragraphs.slice(values.length).forEach(paragraph => {
    Array.from(
      paragraph.getElementsByTagNameNS(WORD_NS, "t")
    ).forEach(node => {
      node.textContent = "";
    });
  });
}

function replaceParagraphText(paragraph, search, replacement) {
  const nodes = Array.from(
    paragraph.getElementsByTagNameNS(WORD_NS, "t")
  );

  if (!nodes.length) return;

  const original = nodes.map(node => node.textContent).join("");
  const updated = original.replace(search, replacement);

  nodes[0].textContent = updated;
  nodes.slice(1).forEach(node => {
    node.textContent = "";
  });
}

function getISOWeek(date) {
  const d = new Date(Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate()
  ));

  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));

  const yearStart = new Date(
    Date.UTC(d.getUTCFullYear(), 0, 1)
  );

  return Math.ceil(
    (((d - yearStart) / 86400000) + 1) / 7
  );
}

function getWeeks(participant) {
  const weeks = new Map();

  participant.attendance.forEach((day, index) => {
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
        days: []
      });
    }

    weeks.get(key).days.push({
      date,
      code: getEffectiveCode(participant, index)
    });
  });

  return Array.from(weeks.values())
    .sort((a, b) => a.monday - b.monday);
}

async function makeDocument(participant) {
  if (!window.JSZip) {
    throw new Error("Die ZIP-Bibliothek wurde nicht geladen.");
  }

  const templateBytes = await loadTemplateBytes();
  const zip = await JSZip.loadAsync(templateBytes);
  const xmlFile = zip.file("word/document.xml");

  if (!xmlFile) {
    throw new Error(
      "Die Word-Vorlage enthält keine document.xml."
    );
  }

  const xmlText = await xmlFile.async("string");
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(
    xmlText,
    "application/xml"
  );

  if (xmlDoc.getElementsByTagName("parsererror").length) {
    throw new Error("Die Word-Vorlage konnte nicht gelesen werden.");
  }

  const tables = Array.from(
    xmlDoc.getElementsByTagNameNS(WORD_NS, "tbl")
  );

  if (tables.length < 5) {
    throw new Error(
      "Die Word-Vorlage enthält nicht die erwarteten fünf Tabellen."
    );
  }

  const sheet = state.workbook.Sheets[participant.month];
  const firstSheet =
    state.workbook.Sheets["1. Maßnahmemonat M1"];

  const measureNumber = text(cell(sheet, 1, 6));
  const measureName =
    text(cell(sheet, 2, 6)) ||
    text(cell(firstSheet, 2, 6));

  const provider = text(cell(firstSheet, 3, 6));
  const measureStart = getMeasureStartDate();
  const measureEnd = parseDate(cell(firstSheet, 7, 7));
  const counts = getCounts(participant);

  // Tabelle mit Maßnahme- und Teilnehmerdaten.
  const infoRows = wordRows(tables[1]);

  const info = [
    [measureNumber, `${participant.firstName} ${participant.name}`],
    [measureName, participant.customer],
    [
      measureStart ? formatDate(measureStart) : "",
      participant.start ? formatDate(participant.start) : ""
    ],
    [provider, participant.advisor]
  ];

  infoRows.forEach((row, index) => {
    const cells = wordCells(row);
    if (cells.length < 4 || !info[index]) return;

    setWordCell(cells[1], [info[index][0]]);
    setWordCell(cells[3], [info[index][1]]);
  });

  // Rechnungsnummer im vorhandenen Vorlagentext ersetzen.
  const invoice = text($("rechnungInput")?.value);
  const paragraphs = Array.from(
    xmlDoc.getElementsByTagNameNS(WORD_NS, "p")
  );

  const invoiceParagraph = paragraphs.find(paragraph => {
    const content = Array.from(
      paragraph.getElementsByTagNameNS(WORD_NS, "t")
    ).map(node => node.textContent).join("");

    return content.includes("Anlage zur Rechnung Nr.");
  });

  if (invoiceParagraph && invoice) {
    const nodes = Array.from(
      invoiceParagraph.getElementsByTagNameNS(WORD_NS, "t")
    );

    if (nodes.length) {
      const original = nodes.map(node => node.textContent).join("");
      const updated = original.replace(/_{3,}/, invoice);
      nodes[0].textContent = updated;
      nodes.slice(1).forEach(node => {
        node.textContent = "";
      });
    }
  }

  // Anwesenheitstabelle: vorhandene Word-Tabelle beibehalten.
  const attendanceRows = wordRows(tables[2]);
  const weeks = getWeeks(participant);
  const availableRows = attendanceRows.slice(1);

  if (weeks.length > availableRows.length) {
    throw new Error(
      "Die Word-Vorlage bietet nicht genügend Wochenzeilen für diesen Monat."
    );
  }

  const duration =
    text($("umfangInput")?.value) || "8UE/6h";

  availableRows.forEach((row, rowIndex) => {
    const cells = wordCells(row);
    const week = weeks[rowIndex];

    if (cells.length < 6) return;

    if (!week) {
      cells.forEach(cellElement => {
        setWordCell(cellElement, [""]);
      });
      return;
    }

    setWordCell(cells[0], [
      String(getISOWeek(week.monday))
    ]);

    for (let weekday = 0; weekday < 5; weekday++) {
      const date = new Date(
        week.monday.getFullYear(),
        week.monday.getMonth(),
        week.monday.getDate() + weekday
      );

      const item = week.days.find(day =>
        day.date.getFullYear() === date.getFullYear() &&
        day.date.getMonth() === date.getMonth() &&
        day.date.getDate() === date.getDate()
      );

      const dateLabel = date.toLocaleDateString(
        "de-DE",
        {
          day: "2-digit",
          month: "2-digit"
        }
      );

      if (item) {
        setWordCell(cells[weekday + 1], [
          `${dateLabel}   ${duration}${item.code ? item.code : ""}`
        ]);
      } else {
        setWordCell(cells[weekday + 1], [
          `${dateLabel}   –`
        ]);
      }
    }
  });

  // Zusammenfassung in der vierten Originaltabelle.
  const summaryRows = wordRows(tables[3]);

  if (summaryRows[1]) {
    const cells = wordCells(summaryRows[1]);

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
      setWordCell(cellElement, [
        String(values[index] ?? "")
      ]);
    });
  }

  // Unterschriftenbereich der Originalvorlage.
  const footerRows = wordRows(tables[4]);
  const footerCells = footerRows[0]
    ? wordCells(footerRows[0])
    : [];

  const place = text($("ortInput")?.value);
  const signatureDate = text($("datumInput")?.value);
  const placeDate = [place, signatureDate]
    .filter(Boolean)
    .join(", ");

  if (footerCells[0]) {
    setWordCell(footerCells[0], [
      "Maßnahmeträger",
      placeDate,
      "Ort, Datum",
      "",
      "Unterschrift und Firmenstempel des Trägers"
    ]);
  }

  if (footerCells[1]) {
    setWordCell(footerCells[1], [
      "Teilnehmer/in",
      placeDate,
      "Ort, Datum",
      "",
      `Unterschrift ${participant.firstName} ${participant.name}`
    ]);
  }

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

function fileName(participant) {
  const clean = value =>
    String(value || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .replace(/\s+/g, "_");

  return [
    clean(participant.month),
    clean(participant.firstName),
    clean(participant.name),
    "Anwesenheitsmeldung.docx"
  ].join("_");
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");

  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();

  setTimeout(() => URL.revokeObjectURL(url), 3000);
}

async function downloadOne(participant) {
  if (!participant) {
    throw new Error("Es ist kein Teilnehmer ausgewählt.");
  }

  const blob = await makeDocument(participant);
  downloadBlob(blob, fileName(participant));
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
    const resultZip = new JSZip();

    for (let index = 0; index < state.participants.length; index++) {
      const participant = state.participants[index];

      button.textContent =
        `Dokument ${index + 1} von ${state.participants.length} …`;

      const blob = await makeDocument(participant);
      resultZip.file(fileName(participant), blob);
    }

    const blob = await resultZip.generateAsync({
      type: "blob"
    });

    downloadBlob(blob, "Anwesenheitsmeldungen.zip");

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
    status(
      "excelStatus",
      "Excel-Datei wird eingelesen …",
      "info"
    );

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      cellFormula: true
    });

    state.months = getMonthSheets(state.workbook);
    state.selectedMonths = [];
    state.participants = [];

    if (!state.months.length) {
      throw new Error(
        "Es wurden keine Monatsblätter M1 bis M37 gefunden."
      );
    }

    renderMonthSelection();

    status(
      "excelStatus",
      `${state.months.length} Monatsblätter erkannt.`,
      "ok"
    );
  } catch (error) {
    console.error(error);
    status("excelStatus", error.message, "bad");
  }
}

function init() {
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
      await downloadOne(
        state.participants[state.currentIndex]
      );
    } catch (error) {
      console.error(error);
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
