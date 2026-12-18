
"use strict";

/*
 * ANWESENHEITSMELDUNGEN JE TEILNEHMER
 * Excel einlesen, Monate auswählen, Teilnehmer prüfen,
 * Word-Dateien einzeln oder gesammelt als ZIP exportieren.
 */

const state = {
  workbook: null,
  months: [],
  selectedMonths: [],
  participants: [],
  currentIndex: 0
};

const $ = id => document.getElementById(id);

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
  const value = ws?.[XLSX.utils.encode_cell({ r: row - 1, c: col - 1 })];
  return value ? value.v : "";
}

function text(value) {
  return String(value ?? "").trim();
}

function dateValue(value) {
  if (value instanceof Date && !isNaN(value)) return value;

  if (typeof value === "number" && value > 0) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y >= 1901) {
      return new Date(parsed.y, parsed.m - 1, parsed.d);
    }
  }

  if (typeof value === "string" && value.trim()) {
    const match = value.trim().match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
    if (match) {
      return new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1]));
    }

    const parsed = new Date(value);
    if (!isNaN(parsed)) return parsed;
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
      return match ? { name, number: Number(match[1]) } : null;
    })
    .filter(Boolean)
    .sort((a, b) => a.number - b.number);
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
        state.selectedMonths = state.selectedMonths.filter(x => x !== month.name);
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

function readParticipants(sheetName) {
  const worksheet = state.workbook.Sheets[sheetName];
  if (!worksheet) return [];

  const participants = [];

  for (let row = 14; row <= 113; row++) {
    const name = text(cell(worksheet, row, 2));
    const firstName = text(cell(worksheet, row, 3));
    const customer = text(cell(worksheet, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    for (let col = 9; col <= 39; col++) {
      const rawDate = cell(worksheet, 12, col);
      const date = dateValue(rawDate);
      const code = text(cell(worksheet, row, col)).toUpperCase();

      if (!date) continue;

      attendance.push({
        date,
        code: ["A", "E", "UE", "K", "S", "F", "U"].includes(code) ? code : ""
      });
    }

    participants.push({
      name,
      firstName,
      advisor: text(cell(worksheet, row, 4)),
      gender: text(cell(worksheet, row, 5)),
      customer,
      start: cell(worksheet, row, 7),
      end: cell(worksheet, row, 8),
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

  state.selectedMonths.forEach(monthName => {
    state.participants.push(...readParticipants(monthName));
  });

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

  state.participants.forEach((participant, index) => {
    const option = document.createElement("option");
    option.value = index;
    option.textContent =
      `${participant.month} – ${participant.firstName} ${participant.name} (${participant.customer || "ohne Kundennr."})`;
    select.appendChild(option);
  });

  select.value = state.currentIndex;
}

function renderParticipant() {
  const participant = state.participants[state.currentIndex];
  if (!participant) return;

  $("participantSelect").value = state.currentIndex;

  renderAttendance(participant);
  renderSummary(participant);
  renderPreview(participant);

  $("prevBtn").disabled = state.currentIndex === 0;
  $("nextBtn").disabled = state.currentIndex === state.participants.length - 1;
}

function getAttendanceCode(participant, index) {
  return participant.changes[index] !== undefined
    ? participant.changes[index]
    : participant.attendance[index].code;
}

function renderAttendance(participant) {
  const container = $("attGrid");
  if (!container) return;

  if (!participant.attendance.length) {
    container.innerHTML = "<p>Keine Tagesdaten gefunden.</p>";
    return;
  }

  const table = document.createElement("table");
  table.className = "att";

  const header = document.createElement("tr");
  header.innerHTML = "<th>Datum</th><th>Wochentag</th><th>Eintrag</th>";
  table.appendChild(header);

  participant.attendance.forEach((day, index) => {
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

    select.value = getAttendanceCode(participant, index);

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

function getCounts(participant) {
  const values = participant.attendance.map((day, index) =>
    getAttendanceCode(participant, index)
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
    rate: total ? (absences / total * 100).toFixed(1) : "0.0"
  };
}

function renderSummary(participant) {
  const counts = getCounts(participant);

  $("sumBox").innerHTML = `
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

function renderPreview(participant) {
  const counts = getCounts(participant);
  const worksheet = state.workbook.Sheets[participant.month];

  const rows = participant.attendance.map((day, index) => {
    const code = getAttendanceCode(participant, index);

    return `
      <tr>
        <td>${formatDate(day.date)}</td>
        <td>${day.date.toLocaleDateString("de-DE", { weekday: "long" })}</td>
        <td>${escapeHtml(code || "–")}</td>
      </tr>
    `;
  }).join("");

  $("previewBox").innerHTML = `
    <div style="background:white;max-width:760px;margin:auto;padding:28px;color:#222">
      <h2 style="text-align:center">Anwesenheitsmeldung</h2>
      <p><b>Maßnahmeträger:</b> ${escapeHtml(cell(worksheet, 3, 6))}</p>
      <p><b>Teilnehmer/in:</b> ${escapeHtml(participant.firstName)} ${escapeHtml(participant.name)}</p>
      <p><b>Kundennummer:</b> ${escapeHtml(participant.customer)}</p>
      <p><b>Maßnahmemonat:</b> ${escapeHtml(participant.month)}</p>
      <table style="width:100%;border-collapse:collapse;font-size:12px">
        <thead>
          <tr><th>Datum</th><th>Wochentag</th><th>Eintrag</th></tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
      <h3>Zusammenfassung</h3>
      <p>Maßnahmetage: ${counts.days} | Anwesenheit: ${counts.attendance}</p>
      <p>E: ${counts.E} | UE: ${counts.UE} | K: ${counts.K} | S: ${counts.S}</p>
      <p>Fehltage gesamt: ${counts.absences} | Fehlquote: ${counts.rate}%</p>
      <p style="margin-top:60px">
        Ort, Datum: ${escapeHtml($("ortInput")?.value)} ${escapeHtml($("datumInput")?.value)}
      </p>
      <div style="display:flex;justify-content:space-between;margin-top:45px">
        <span>________________________<br>Träger / Stempel</span>
        <span>________________________<br>Teilnehmer/in</span>
      </div>
    </div>
  `;
}

async function loadWordTemplate() {
  if (!window.JSZip) {
    throw new Error("Die ZIP-Bibliothek wurde nicht geladen.");
  }

  if (!window.require) {
    throw new Error("Die lokale Word-Vorlage kann nicht geladen werden.");
  }

  const fs = window.require("fs");
  const path = window.require("path");
  const baseDir = path.dirname(decodeURIComponent(window.location.pathname));
  const templatePath = path.join(baseDir, "Anwesenheitsmeldung.docx");

  if (!fs.existsSync(templatePath)) {
    throw new Error("Die Datei Anwesenheitsmeldung.docx wurde nicht gefunden.");
  }

  return fs.readFileSync(templatePath);
}

async function makeDocument(participant) {
  const templateBuffer = await loadWordTemplate();
  const zip = await window.JSZip.loadAsync(templateBuffer);

  const documentFile = zip.file("word/document.xml");
  if (!documentFile) {
    throw new Error("Die Word-Vorlage enthält keine document.xml.");
  }

  const xml = await documentFile.async("string");
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, "application/xml");

  if (doc.querySelector("parsererror")) {
    throw new Error("Die Word-Vorlage konnte nicht gelesen werden.");
  }

  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const tag = name => "w:" + name;

  const textNodes = element =>
    Array.from(element.getElementsByTagNameNS(W, "t"));

  const getText = element =>
    textNodes(element).map(node => node.textContent).join("");

  function setParagraphText(paragraph, value) {
    const nodes = textNodes(paragraph);
    const replacement = String(value ?? "");

    if (!nodes.length) {
      const run = doc.createElementNS(W, tag("r"));
      const textNode = doc.createElementNS(W, tag("t"));
      textNode.setAttributeNS(
        "http://www.w3.org/XML/1998/namespace",
        "xml:space",
        "preserve"
      );
      textNode.textContent = replacement;
      run.appendChild(textNode);
      paragraph.appendChild(run);
      return;
    }

    nodes[0].textContent = replacement;
    nodes[0].setAttributeNS(
      "http://www.w3.org/XML/1998/namespace",
      "xml:space",
      "preserve"
    );

    nodes.slice(1).forEach(node => {
      node.textContent = "";
    });
  }

  function cellParagraphs(cellElement) {
    return Array.from(cellElement.getElementsByTagNameNS(W, "p"));
  }

  function setCellLines(cellElement, lines) {
    const paragraphs = cellParagraphs(cellElement);

    lines.forEach((line, index) => {
      if (paragraphs[index]) {
        setParagraphText(paragraphs[index], line);
      }
    });

    for (let index = lines.length; index < paragraphs.length; index++) {
      setParagraphText(paragraphs[index], "");
    }
  }

  const tables = Array.from(doc.getElementsByTagNameNS(W, "tbl"));

  if (tables.length < 5) {
    throw new Error("Die Word-Vorlage hat nicht die erwartete Tabellenstruktur.");
  }

  const worksheet = state.workbook.Sheets[participant.month];
  const measureProvider = text(cell(worksheet, 3, 6));
  const measureNumber = text(cell(worksheet, 3, 2));
  const measureName = text(cell(worksheet, 3, 3));
  const counts = getCounts(participant);

  const infoRows = Array.from(tables[1].getElementsByTagNameNS(W, "tr"));

  const infoValues = [
    [measureNumber, `${participant.firstName} ${participant.name}`],
    [measureName, participant.customer],
    [
      `${formatDate(participant.start)} – ${formatDate(participant.end)}`,
      `${formatDate(participant.start)} – ${formatDate(participant.end)}`
    ],
    [measureProvider, participant.advisor]
  ];

  infoRows.forEach((row, rowIndex) => {
    const cells = Array.from(row.getElementsByTagNameNS(W, "tc"));
    const values = infoValues[rowIndex];

    if (cells.length >= 4 && values) {
      setCellLines(cells[1], [values[0]]);
      setCellLines(cells[3], [values[1]]);
    }
  });

  const paragraphs = Array.from(doc.getElementsByTagNameNS(W, "p"));
  const subtitle = paragraphs.find(paragraph =>
    getText(paragraph).includes("Anlage zur Rechnung Nr.")
  );

  if (subtitle) {
    const oldText = getText(subtitle);
    const invoice = text($("rechnungInput")?.value) || "________________";
    setParagraphText(subtitle, oldText.replace(/_{5,}/, invoice));
  }

  const attendanceTable = tables[2];
  const existingRows = Array.from(
    attendanceTable.getElementsByTagNameNS(W, "tr")
  );

  const prototypeRow = existingRows[1];

  if (!prototypeRow) {
    throw new Error("Die Anwesenheitstabelle enthält keine Datenzeile.");
  }

  existingRows.slice(1).forEach(row => row.remove());

  const values = participant.attendance.map((day, index) => ({
    date: dateValue(day.date),
    code: getAttendanceCode(participant, index)
  }))
    .filter(item => item.date)
    .sort((a, b) => a.date - b.date);

  const weeks = new Map();
  const dayMap = new Map();

  values.forEach(item => {
    const date = new Date(item.date);
    date.setHours(0, 0, 0, 0);

    const monday = new Date(date);
    monday.setDate(monday.getDate() - ((monday.getDay() + 6) % 7));

    const key = [
      monday.getFullYear(),
      String(monday.getMonth() + 1).padStart(2, "0"),
      String(monday.getDate()).padStart(2, "0")
    ].join("-");

    if (!weeks.has(key)) {
      weeks.set(key, { monday });
    }

    const dateKey = [
      date.getFullYear(),
      String(date.getMonth() + 1).padStart(2, "0"),
      String(date.getDate()).padStart(2, "0")
    ].join("-");

    dayMap.set(dateKey, item);
  });

  function isoWeekNumber(date) {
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

  const duration = text($("umfangInput")?.value) || "8UE/6h";

  Array.from(weeks.values()).forEach(week => {
    const row = prototypeRow.cloneNode(true);
    const cells = Array.from(row.getElementsByTagNameNS(W, "tc"));

    if (cells.length < 6) {
      throw new Error("Die Anwesenheitstabelle hat nicht genügend Spalten.");
    }

    setCellLines(cells[0], [String(isoWeekNumber(week.monday))]);

    for (let dayIndex = 0; dayIndex < 5; dayIndex++) {
      const date = new Date(week.monday);
      date.setDate(date.getDate() + dayIndex);

      const dateKey = [
        date.getFullYear(),
        String(date.getMonth() + 1).padStart(2, "0"),
        String(date.getDate()).padStart(2, "0")
      ].join("-");

      const item = dayMap.get(dateKey);
      const dateLabel = date.toLocaleDateString("de-DE", {
        day: "2-digit",
        month: "2-digit"
      });

      setCellLines(cells[dayIndex + 1], [
        item ? `${dateLabel}   ${duration}` : dateLabel,
        item ? (item.code || "–") : "–"
      ]);
    }

    attendanceTable.appendChild(row);
  });

  const summaryRows = Array.from(
    tables[3].getElementsByTagNameNS(W, "tr")
  );

  if (summaryRows[1]) {
    const summaryCells = Array.from(
      summaryRows[1].getElementsByTagNameNS(W, "tc")
    );

    const summaryValues = [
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
      setCellLines(cellElement, [
        String(summaryValues[index] ?? "")
      ]);
    });
  }

  const footerTable = tables[4];
  const footerRows = Array.from(
    footerTable.getElementsByTagNameNS(W, "tr")
  );

  const placeDate = [
    text($("ortInput")?.value),
    text($("datumInput")?.value)
  ].filter(Boolean).join(", ");

  footerRows.forEach((row, index) => {
    const cells = Array.from(row.getElementsByTagNameNS(W, "tc"));

    if (cells[1] && placeDate) {
      setCellLines(cells[1], [placeDate]);
    }

    if (index === 1 && cells[4]) {
      setCellLines(cells[4], [
        `Unterschrift ${participant.firstName} ${participant.name}`
      ]);
    }
  });

  zip.file(
    "word/document.xml",
    new XMLSerializer().serializeToString(doc)
  );

  return zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });
}

function fileName(participant) {
  const clean = value => String(value || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, "_");

  return `${clean(participant.month)}_${clean(participant.firstName)}_${clean(participant.name)}_Anwesenheitsmeldung.docx`;
}

function triggerDownload(blob, filename) {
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
  triggerDownload(blob, fileName(participant));
}

async function exportAll() {
  if (!window.JSZip) {
    alert("Die ZIP-Bibliothek wurde nicht geladen.");
    return;
  }

  if (!state.participants.length) {
    alert("Es sind keine Teilnehmer geladen.");
    return;
  }

  const button = $("exportAllBtn");
  const originalText = button.textContent;

  button.disabled = true;
  button.textContent = "ZIP wird erstellt …";

  try {
    const outputZip = new window.JSZip();

    for (let index = 0; index < state.participants.length; index++) {
      const participant = state.participants[index];

      button.textContent =
        `Dokument ${index + 1} von ${state.participants.length} …`;

      const blob = await makeDocument(participant);
      outputZip.file(fileName(participant), blob);
    }

    const result = await outputZip.generateAsync({
      type: "blob",
      compression: "DEFLATE",
      compressionOptions: { level: 6 }
    });

    triggerDownload(result, "Anwesenheitsmeldungen.zip");

    $("exportResult").textContent =
      `${state.participants.length} Word-Dokumente wurden erstellt.`;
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
      cellFormula: true
    });

    state.months = getMonthSheets(state.workbook);
    state.selectedMonths = [];
    state.participants = [];

    if (!state.months.length) {
      throw new Error("Es wurden keine Monatsblätter M1 bis M37 gefunden.");
    }

    hide("step2");
    hide("step3");
    hide("step4");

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
      $("singleResult").textContent = "Word-Dokument wurde erstellt.";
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
