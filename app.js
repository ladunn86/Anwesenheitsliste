
"use strict";

/*
 * ANWESENHEITSMELDUNGEN JE TEILNEHMER
 * Vollständig lokale Verarbeitung.
 * Excel-Dateien können bei jedem Start ausgetauscht werden.
 */

const state = {
  workbook: null,
  months: [],
  selectedMonths: [],
  participants: [],
  currentIndex: 0,
  templateBytes: null
};

const $ = id => document.getElementById(id);

const CODES = ["", "A", "E", "UE", "K", "S", "F", "U"];

function status(id, message, type = "info") {
  const el = $(id);
  if (!el) return;
  el.textContent = message;
  el.className = "status " + type;
}

function show(id) {
  $(id)?.classList.remove("hidden");
}

function hide(id) {
  $(id)?.classList.add("hidden");
}

function cell(ws, row, col) {
  if (!ws || !window.XLSX) return "";
  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: col - 1
  });
  const value = ws[address];
  return value ? value.v : "";
}

function cellDate(ws, row, col) {
  if (!ws || !window.XLSX) return null;
  const address = XLSX.utils.encode_cell({
    r: row - 1,
    c: col - 1
  });
  const value = ws[address];

  if (!value) return null;

  if (value.v instanceof Date && !isNaN(value.v)) {
    return new Date(
      value.v.getFullYear(),
      value.v.getMonth(),
      value.v.getDate()
    );
  }

  if (typeof value.v === "number" && value.v > 0) {
    const parsed = XLSX.SSF.parse_date_code(value.v);
    if (parsed && parsed.y >= 1901) {
      return new Date(parsed.y, parsed.m - 1, parsed.d);
    }
  }

  if (typeof value.v === "string") {
    return dateValue(value.v);
  }

  return null;
}

function text(value) {
  if (value === null || value === undefined) return "";
  return String(value).trim();
}

function dateValue(value) {
  if (value instanceof Date && !isNaN(value)) {
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }

  if (typeof value === "number" && value > 0 && window.XLSX) {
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
  }

  return null;
}

function formatDate(value) {
  const date = dateValue(value);
  return date ? date.toLocaleDateString("de-DE") : text(value);
}

function dateKey(date) {
  return [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, "0"),
    String(date.getDate()).padStart(2, "0")
  ].join("-");
}

function getMonthSheets(workbook) {
  return workbook.SheetNames
    .map(name => {
      const match = name.match(/\bM(\d+)\b/i);
      if (!match) return null;
      return {
        name,
        number: Number(match[1])
      };
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
}

function getMonthDate(sheet, monthNumber) {
  // Zuerst die tatsächlichen Datumswerte in den Excel-Kopfzeilen suchen.
  for (let col = 9; col <= 39; col++) {
    const date = cellDate(sheet, 12, col) || cellDate(sheet, 13, col);
    if (date) {
      return new Date(date.getFullYear(), date.getMonth(), 1);
    }
  }

  // F8 enthält in der Vorlage das Monatsdatum bzw. eine Formel darauf.
  const headerDate = cellDate(sheet, 8, 6);
  if (headerDate) {
    return new Date(
      headerDate.getFullYear(),
      headerDate.getMonth(),
      1
    );
  }

  // Fallback: Datum aus M1 und der Monatsnummer ableiten.
  const firstSheet = state.workbook.Sheets["1. Maßnahmemonat M1"];
  const firstDate =
    cellDate(firstSheet, 8, 6) ||
    cellDate(firstSheet, 7, 6);

  if (firstDate) {
    return new Date(
      firstDate.getFullYear(),
      firstDate.getMonth() + monthNumber - 1,
      1
    );
  }

  return null;
}

function getParticipantKey(person) {
  const customer = text(person.customer);
  if (customer) return "KUNDENNR:" + customer.toLowerCase();

  return (
    "NAME:" +
    text(person.firstName).toLowerCase() +
    "|" +
    text(person.name).toLowerCase()
  );
}

function readParticipants(sheetName) {
  const ws = state.workbook.Sheets[sheetName];
  if (!ws) return [];

  const match = sheetName.match(/M(\d+)/i);
  const monthNumber = match ? Number(match[1]) : 1;
  const monthStart = getMonthDate(ws, monthNumber);

  if (!monthStart) {
    throw new Error(
      `Das Datum für ${sheetName} konnte nicht aus den Excel-Kopfzeilen gelesen werden. Bitte prüfe, ob die Monatsdaten in der Excel-Datei eingetragen sind.`
    );
  }

  const daysInMonth = new Date(
    monthStart.getFullYear(),
    monthStart.getMonth() + 1,
    0
  ).getDate();

  const participants = [];

  for (let row = 14; row <= Math.max(ws["!ref"] ? XLSX.utils.decode_range(ws["!ref"]).e.r + 1 : 114, 114); row++) {
    const name = text(cell(ws, row, 2));
    const firstName = text(cell(ws, row, 3));
    const advisor = text(cell(ws, row, 4));
    const gender = text(cell(ws, row, 5));
    const customer = text(cell(ws, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    for (let day = 1; day <= daysInMonth; day++) {
      const date = new Date(
        monthStart.getFullYear(),
        monthStart.getMonth(),
        day
      );

      if (date.getDay() === 0 || date.getDay() === 6) continue;

      const col = 8 + day;
      let headerDate =
        cellDate(ws, 12, col) ||
        cellDate(ws, 13, col);

      const actualDate = headerDate || date;

      if (
        actualDate.getMonth() !== monthStart.getMonth() ||
        actualDate.getFullYear() !== monthStart.getFullYear()
      ) {
        continue;
      }

      const code = text(cell(ws, row, col)).toUpperCase();

      attendance.push({
        date: actualDate,
        code: CODES.includes(code) ? code : "",
        month: sheetName
      });
    }

    participants.push({
      name,
      firstName,
      advisor,
      gender,
      customer,
      start: cellDate(ws, row, 7) || dateValue(cell(ws, row, 7)),
      end: cellDate(ws, row, 8) || dateValue(cell(ws, row, 8)),
      attendance,
      changes: {},
      months: [sheetName],
      monthNumber
    });
  }

  return participants;
}

function mergeParticipants() {
  const merged = new Map();

  state.selectedMonths.forEach(monthName => {
    const people = readParticipants(monthName);

    people.forEach(person => {
      const key = getParticipantKey(person);

      if (!merged.has(key)) {
        merged.set(key, {
          ...person,
          attendance: [],
          changes: {},
          months: []
        });
      }

      const target = merged.get(key);

      if (!target.name && person.name) target.name = person.name;
      if (!target.firstName && person.firstName) target.firstName = person.firstName;
      if (!target.customer && person.customer) target.customer = person.customer;
      if (!target.advisor && person.advisor) target.advisor = person.advisor;
      if (!target.gender && person.gender) target.gender = person.gender;
      if (!target.start && person.start) target.start = person.start;
      if (!target.end && person.end) target.end = person.end;

      if (!target.months.includes(monthName)) {
        target.months.push(monthName);
      }

      person.attendance.forEach(day => {
        const keyDate = dateKey(day.date);
        const existing = target.attendance.find(
          item => dateKey(item.date) === keyDate
        );

        if (!existing) {
          target.attendance.push({ ...day });
        } else if (!existing.code && day.code) {
          existing.code = day.code;
        }
      });
    });
  });

  return Array.from(merged.values()).map(person => {
    person.attendance.sort((a, b) => a.date - b.date);
    person.months.sort((a, b) => {
      const ma = Number((a.match(/M(\d+)/i) || [0, 0])[1]);
      const mb = Number((b.match(/M(\d+)/i) || [0, 0])[1]);
      return ma - mb;
    });
    person.month = person.months.join(", ");
    return person;
  });
}

function renderMonthSelection() {
  const overview = $("overview");
  if (!overview) return;

  overview.innerHTML = `
    <div style="margin-top:16px">
      <h3>Maßnahmemonate auswählen</h3>
      <p class="hint">Du kannst einen oder mehrere Monate auswählen.</p>
      <div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:12px">
        <button type="button" id="selectAllMonths">Alle auswählen</button>
        <button type="button" id="clearMonths">Auswahl löschen</button>
      </div>
      <div id="monthList" style="display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:8px"></div>
      <p id="monthCount" class="hint"></p>
      <button type="button" class="btn primary" id="continueBtn">Weiter zur Teilnehmerliste</button>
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
        state.selectedMonths = state.selectedMonths.filter(
          item => item !== month.name
        );
      }
      updateMonthCount();
    });

    label.append(checkbox, document.createTextNode(month.name));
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
  const el = $("monthCount");
  if (el) {
    el.textContent =
      `${state.selectedMonths.length} von ${state.months.length} Monaten ausgewählt`;
  }
}

function loadSelectedMonths() {
  if (!state.selectedMonths.length) {
    alert("Bitte mindestens einen Monat auswählen.");
    return;
  }

  try {
    state.participants = mergeParticipants();
  } catch (error) {
    console.error(error);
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
    `${state.participants.length} unterschiedliche Teilnehmer aus ${state.selectedMonths.length} ausgewählten Monaten geladen.`,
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
      `${person.firstName} ${person.name} (${person.customer || "ohne Kundennr."})`;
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

function getDayCode(person, index) {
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

  const head = document.createElement("tr");
  head.innerHTML = "<th>Datum</th><th>Wochentag</th><th>Eintrag</th>";
  table.appendChild(head);

  person.attendance.forEach((day, index) => {
    const tr = document.createElement("tr");

    const dateCell = document.createElement("td");
    dateCell.textContent = formatDate(day.date);

    const weekdayCell = document.createElement("td");
    weekdayCell.textContent =
      day.date.toLocaleDateString("de-DE", { weekday: "long" });

    const valueCell = document.createElement("td");
    const select = document.createElement("select");

    CODES.forEach(code => {
      const option = document.createElement("option");
      option.value = code;
      option.textContent = code || "–";
      select.appendChild(option);
    });

    select.value = getDayCode(person, index);

    select.addEventListener("change", () => {
      person.changes[index] = select.value;
      renderSummary(person);
      renderPreview(person);
    });

    valueCell.appendChild(select);
    tr.append(dateCell, weekdayCell, valueCell);
    table.appendChild(tr);
  });

  container.replaceChildren(table);
}

function getCounts(person) {
  const values = person.attendance.map((day, index) =>
    getDayCode(person, index)
  );

  const count = code => values.filter(value => value === code).length;

  const attendance = count("A");
  const E = count("E");
  const UE = count("UE");
  const K = count("K");
  const S = count("S");
  const F = count("F");
  const U = count("U");

  const absences = E + UE + K + S + F + U;
  const total = attendance + absences;

  return {
    days: values.length,
    attendance,
    E,
    UE,
    K,
    S,
    F,
    U,
    absences,
    rate: total ? (absences / total * 100).toFixed(1) : "0.0"
  };
}

function renderSummary(person) {
  const c = getCounts(person);

  $("sumBox").innerHTML = `
    <div class="sum">
      <div>Maßnahmetage<b>${c.days}</b></div>
      <div>Anwesenheit<b>${c.attendance}</b></div>
      <div>E<b>${c.E}</b></div>
      <div>UE<b>${c.UE}</b></div>
      <div>K<b>${c.K}</b></div>
      <div>S<b>${c.S}</b></div>
      <div>F<b>${c.F}</b></div>
      <div>U<b>${c.U}</b></div>
      <div>Fehltage gesamt<b>${c.absences}</b></div>
      <div>Fehlquote<b>${c.rate}%</b></div>
    </div>
  `;
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, ch => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;"
  })[ch]);
}

async function renderPreview(person) {
  const box = $("previewBox");
  if (!box || !person) return;

  box.innerHTML = "<p>Original-Word-Vorlage wird vorbereitet …</p>";

  try {
    const blob = await makeDocument(person);

    if (window.docxPreview?.renderAsync) {
      box.innerHTML = "";
      await window.docxPreview.renderAsync(blob, box, null, {
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true
      });
    } else {
      box.innerHTML =
        "<p>Die Word-Vorschau ist nicht verfügbar. Der Export ist weiterhin möglich.</p>";
    }
  } catch (error) {
    console.error(error);
    box.innerHTML =
      `<p>Vorschau nicht möglich: ${escapeHtml(error.message)}</p>`;
  }
}

async function loadTemplateBytes() {
  if (state.templateBytes) return state.templateBytes;

  if (window.require) {
    const fs = window.require("fs");
    const path = window.require("path");

    const candidates = [];

    if (typeof __dirname !== "undefined") {
      candidates.push(
        path.join(__dirname, "Anwesenheitsmeldung.docx")
      );
    }

    if (process.resourcesPath) {
      candidates.push(
        path.join(process.resourcesPath, "Anwesenheitsmeldung.docx")
      );
      candidates.push(
        path.join(process.resourcesPath, "app", "Anwesenheitsmeldung.docx")
      );
    }

    for (const candidate of candidates) {
      try {
        if (fs.existsSync(candidate)) {
          state.templateBytes = fs.readFileSync(candidate);
          return state.templateBytes;
        }
      } catch (error) {
        console.warn(error);
      }
    }
  }

  const response = await fetch("./Anwesenheitsmeldung.docx");

  if (!response.ok) {
    throw new Error(
      "Die Word-Vorlage Anwesenheitsmeldung.docx wurde nicht gefunden."
    );
  }

  state.templateBytes = await response.arrayBuffer();
  return state.templateBytes;
}

function wordRows(table) {
  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  return Array.from(table.getElementsByTagNameNS(ns, "tr"));
}

function wordCells(row) {
  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  return Array.from(row.getElementsByTagNameNS(ns, "tc"));
}

function setWordCell(cellElement, lines) {
  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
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
      textNodes.slice(1).forEach(node => {
        node.textContent = "";
      });
    } else {
      const run = document.createElementNS(ns, "w:r");
      const textNode = document.createElementNS(ns, "w:t");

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

  paragraphs.slice(lines.length).forEach(paragraph => {
    Array.from(paragraph.getElementsByTagNameNS(ns, "t"))
      .forEach(node => {
        node.textContent = "";
      });
  });
}

function weekNumber(date) {
  const d = new Date(Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate()
  ));

  d.setUTCDate(d.getUTCDate() + 4 - (d.getUTCDay() || 7));

  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));

  return Math.ceil(
    (((d - yearStart) / 86400000) + 1) / 7
  );
}

async function makeDocument(person) {
  if (!window.JSZip) {
    throw new Error("Die lokale ZIP-Bibliothek wurde nicht geladen.");
  }

  const templateBytes = await loadTemplateBytes();
  const zip = await JSZip.loadAsync(templateBytes);

  const xmlFile = zip.file("word/document.xml");

  if (!xmlFile) {
    throw new Error("Die Word-Vorlage enthält keine document.xml.");
  }

  const parser = new DOMParser();
  const xmlText = await xmlFile.async("string");
  const xmlDoc = parser.parseFromString(xmlText, "application/xml");

  if (xmlDoc.getElementsByTagName("parsererror").length) {
    throw new Error("Die Word-Vorlage konnte nicht gelesen werden.");
  }

  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const tables = Array.from(xmlDoc.getElementsByTagNameNS(ns, "tbl"));

  if (tables.length < 5) {
    throw new Error(
      "Die Word-Vorlage enthält nicht die erwarteten fünf Tabellen."
    );
  }

  const firstSheet =
    state.workbook.Sheets["1. Maßnahmemonat M1"] ||
    state.workbook.Sheets[state.months[0]?.name];

  const measureNumber = text(cell(firstSheet, 1, 6));
  const measureName =
    text(cell(firstSheet, 2, 6)) ||
    text(cell(firstSheet, 2, 2));
  const provider = text(cell(firstSheet, 3, 6));
  const measureStart =
    cellDate(firstSheet, 7, 6) ||
    cellDate(firstSheet, 8, 6);

  const counts = getCounts(person);

  // Teilnehmer- und Maßnahmedaten in Tabelle 2 eintragen.
  const infoRows = wordRows(tables[1]);

  const info = [
    [measureNumber, `${person.firstName} ${person.name}`],
    [measureName, person.customer],
    [measureStart ? formatDate(measureStart) : "", person.start ? formatDate(person.start) : ""],
    [provider, person.advisor]
  ];

  infoRows.forEach((row, index) => {
    const cells = wordCells(row);

    if (cells.length >= 4 && info[index]) {
      setWordCell(cells[1], [info[index][0]]);
      setWordCell(cells[3], [info[index][1]]);
    }
  });

  // Rechnungsnummer ersetzen.
  const paragraphs = Array.from(
    xmlDoc.getElementsByTagNameNS(ns, "p")
  );

  const invoiceParagraph = paragraphs.find(paragraph =>
    Array.from(paragraph.getElementsByTagNameNS(ns, "t"))
      .map(node => node.textContent)
      .join("")
      .includes("Anlage zur Rechnung Nr.")
  );

  if (invoiceParagraph) {
    const nodes = Array.from(
      invoiceParagraph.getElementsByTagNameNS(ns, "t")
    );

    const invoice = text($("rechnungInput")?.value) || "______________";
    const fullText = nodes.map(node => node.textContent).join("");
    const replaced = fullText.replace(/_{5,}/, invoice);

    if (nodes.length) {
      nodes[0].textContent = replaced;
      nodes.slice(1).forEach(node => {
        node.textContent = "";
      });
    }
  }

  // Wochen nach Montag gruppieren.
  const weekMap = new Map();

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

    const key = dateKey(monday);

    if (!weekMap.has(key)) {
      weekMap.set(key, {
        monday,
        days: []
      });
    }

    weekMap.get(key).days.push({
      date,
      code: getDayCode(person, index)
    });
  });

  const weeks = Array.from(weekMap.values())
    .sort((a, b) => a.monday - b.monday);

  const attendanceRows = wordRows(tables[2]);
  const weekRows = attendanceRows.slice(1);

  if (weeks.length > weekRows.length) {
    throw new Error(
      "Die Word-Vorlage hat nicht genügend Wochenzeilen für den ausgewählten Zeitraum."
    );
  }

  const duration =
    text($("umfangInput")?.value) || "8UE/6h";

  weekRows.forEach((row, rowIndex) => {
    const cells = wordCells(row);
    const week = weeks[rowIndex];

    if (!week) {
      cells.forEach(cellElement => {
        setWordCell(cellElement, [""]);
      });
      return;
    }

    if (cells.length) {
      setWordCell(cells[0], [String(weekNumber(week.monday))]);
    }

    for (let dayIndex = 0; dayIndex < 5; dayIndex++) {
      const date = new Date(
        week.monday.getFullYear(),
        week.monday.getMonth(),
        week.monday.getDate() + dayIndex
      );

      const item = week.days.find(entry =>
        dateKey(entry.date) === dateKey(date)
      );

      const dateLabel = date.toLocaleDateString("de-DE", {
        day: "2-digit",
        month: "2-digit"
      });

      const targetCell = cells[dayIndex + 1];
      if (!targetCell) continue;

      if (item) {
        setWordCell(targetCell, [
          `${dateLabel}   ${duration}`,
          item.code || "–"
        ]);
      } else {
        setWordCell(targetCell, [
          `${dateLabel}   –`,
          "–"
        ]);
      }
    }
  });

  // Zusammenfassung in Tabelle 4.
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
      setWordCell(cellElement, [String(values[index] ?? "")]);
    });
  }

  // Unterschriftenbereich.
  const footerRows = wordRows(tables[4]);
  const footerCells = footerRows.length
    ? wordCells(footerRows[0])
    : [];

  const placeDate = [
    text($("ortInput")?.value),
    text($("datumInput")?.value)
  ].filter(Boolean).join(", ");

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
      `Unterschrift ${person.firstName} ${person.name}`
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

function fileName(person) {
  const clean = value => String(value || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, "_");

  return `${clean(person.firstName)}_${clean(person.name)}_Anwesenheitsmeldung.docx`;
}

async function downloadOne(person) {
  const blob = await makeDocument(person);
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");

  anchor.href = url;
  anchor.download = fileName(person);
  anchor.click();

  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

async function exportAll() {
  if (!window.JSZip) {
    alert("Die lokale ZIP-Bibliothek wurde nicht geladen.");
    return;
  }

  const button = $("exportAllBtn");
  button.disabled = true;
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

    const url = URL.createObjectURL(result);
    const anchor = document.createElement("a");

    anchor.href = url;
    anchor.download = "Anwesenheitsmeldungen.zip";
    anchor.click();

    setTimeout(() => URL.revokeObjectURL(url), 3000);

    $("exportResult").textContent =
      `${state.participants.length} Word-Dokumente wurden erstellt.`;
  } catch (error) {
    console.error(error);
    alert("Exportfehler: " + error.message);
  } finally {
    button.disabled = false;
    button.textContent = "📦 Alle als ZIP exportieren";
  }
}

async function handleExcelUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  try {
    status("excelStatus", "Excel-Datei wird eingelesen …", "info");

    if (!window.XLSX || typeof XLSX.read !== "function") {
      throw new Error(
        "Die lokale Excel-Bibliothek ist nicht richtig geladen. Bitte libs/xlsx.full.min.js prüfen."
      );
    }

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      cellFormula: true
    });

    state.months = getMonthSheets(state.workbook);
    state.selectedMonths = [];
    state.participants = [];
    state.templateBytes = null;

    if (!state.months.length) {
      throw new Error(
        "Es wurden keine Monatsblätter M1 bis M37 gefunden."
      );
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
      const person = state.participants[state.currentIndex];
      if (person) await downloadOne(person);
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
