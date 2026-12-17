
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
  currentIndex: 0,
  currentMonth: null,
  monthData: null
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
  if (value instanceof Date) return value;
  if (typeof value === "number") {
    const d = XLSX.SSF.parse_date_code(value);
    if (d) return new Date(d.y, d.m - 1, d.d);
  }
  if (typeof value === "string" && value.trim()) {
    const d = new Date(value);
    if (!isNaN(d)) return d;
  }
  return null;
}

function formatDate(value) {
  const d = dateValue(value);
  return d ? d.toLocaleDateString("de-DE") : text(value);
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
    state.selectedMonths = state.months.map(m => m.name);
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
  const ws = state.workbook.Sheets[sheetName];
  if (!ws) return [];

  const participants = [];

  // Teilnehmerdaten stehen in der BA-Vorlage ab Zeile 14.
  for (let row = 14; row <= 113; row++) {
    const name = text(cell(ws, row, 2));
    const firstName = text(cell(ws, row, 3));
    const customer = text(cell(ws, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    // Tagesfelder der BA-Vorlage: I bis AM.
    for (let col = 9; col <= 39; col++) {
      const rawDate = cell(ws, 12, col);
      const date = dateValue(rawDate);
      const code = text(cell(ws, row, col)).toUpperCase();

      if (!date) continue;

      attendance.push({
        date,
        code: ["A", "E", "UE", "K", "S", "F", "U"].includes(code)
          ? code
          : ""
      });
    }

    participants.push({
      name,
      firstName,
      advisor: text(cell(ws, row, 4)),
      gender: text(cell(ws, row, 5)),
      customer,
      start: cell(ws, row, 7),
      end: cell(ws, row, 8),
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
    const people = readParticipants(monthName);
    people.forEach(person => {
      person.month = monthName;
      state.participants.push(person);
    });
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

  state.participants.forEach((p, index) => {
    const option = document.createElement("option");
    option.value = index;
    option.textContent =
      `${p.month} – ${p.firstName} ${p.name} (${p.customer || "ohne Kundennr."})`;
    select.appendChild(option);
  });

  select.value = state.currentIndex;
}

function renderParticipant() {
  const p = state.participants[state.currentIndex];
  if (!p) return;

  state.currentMonth = p.month;
  $("participantSelect").value = state.currentIndex;

  renderAttendance(p);
  renderSummary(p);
  renderPreview(p);

  $("prevBtn").disabled = state.currentIndex === 0;
  $("nextBtn").disabled = state.currentIndex === state.participants.length - 1;
}

function renderAttendance(p) {
  const container = $("attGrid");
  if (!container) return;

  const days = p.attendance;

  if (!days.length) {
    container.innerHTML = "<p>Keine Tagesdaten gefunden.</p>";
    return;
  }

  const table = document.createElement("table");
  table.className = "att";

  const head = document.createElement("tr");
  head.innerHTML = "<th>Datum</th><th>Wochentag</th><th>Eintrag</th>";
  table.appendChild(head);

  days.forEach((day, index) => {
    const tr = document.createElement("tr");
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

    select.value = p.changes[index] ?? day.code;
    select.addEventListener("change", () => {
      p.changes[index] = select.value;
      renderSummary(p);
      renderPreview(p);
    });

    valueCell.appendChild(select);
    tr.append(dateCell, weekdayCell, valueCell);
    table.appendChild(tr);
  });

  container.replaceChildren(table);
}

function getCounts(p) {
  const values = p.attendance.map((day, index) =>
    p.changes[index] !== undefined ? p.changes[index] : day.code
  );

  const count = code => values.filter(x => x === code).length;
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

function renderSummary(p) {
  const c = getCounts(p);
  $("sumBox").innerHTML = `
    <div class="sum">
      <div>Maßnahmetage<b>${c.days}</b></div>
      <div>Anwesenheit<b>${c.attendance}</b></div>
      <div>E<b>${c.E}</b></div>
      <div>UE<b>${c.UE}</b></div>
      <div>K<b>${c.K}</b></div>
      <div>S<b>${c.S}</b></div>
      <div>Fehltage gesamt<b>${c.absences}</b></div>
      <div>Fehlquote<b>${c.rate}%</b></div>
    </div>
  `;
}

function renderPreview(p) {
  const c = getCounts(p);
  const days = p.attendance.map((day, index) => ({
    date: day.date,
    code: p.changes[index] !== undefined ? p.changes[index] : day.code
  }));

  const rows = days.map(d => `
    <tr>
      <td>${formatDate(d.date)}</td>
      <td>${d.date.toLocaleDateString("de-DE", { weekday: "long" })}</td>
      <td>${d.code || "–"}</td>
    </tr>
  `).join("");

  $("previewBox").innerHTML = `
    <div style="background:white;max-width:760px;margin:auto;padding:28px;color:#222">
      <h2 style="text-align:center">Anwesenheitsmeldung</h2>
      <p><b>Maßnahmeträger:</b> ${escapeHtml(cell(state.workbook.Sheets[p.month], 3, 6))}</p>
      <p><b>Teilnehmer/in:</b> ${escapeHtml(p.firstName)} ${escapeHtml(p.name)}</p>
      <p><b>Kundennummer:</b> ${escapeHtml(p.customer)}</p>
      <p><b>Maßnahmemonat:</b> ${escapeHtml(p.month)}</p>
      <table style="width:100%;border-collapse:collapse;font-size:12px">
        <thead><tr><th>Datum</th><th>Wochentag</th><th>Eintrag</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
      <h3>Zusammenfassung</h3>
      <p>Maßnahmetage: ${c.days} | Anwesenheit: ${c.attendance}</p>
      <p>E: ${c.E} | UE: ${c.UE} | K: ${c.K} | S: ${c.S}</p>
      <p>Fehltage gesamt: ${c.absences} | Fehlquote: ${c.rate}%</p>
      <p style="margin-top:60px">Ort, Datum: ${escapeHtml($("ortInput").value)} ${escapeHtml($("datumInput").value)}</p>
      <div style="display:flex;justify-content:space-between;margin-top:45px">
        <span>________________________<br>Träger / Stempel</span>
        <span>________________________<br>Teilnehmer/in</span>
      </div>
    </div>
  `;
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, ch => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;",
    '"': "&quot;", "'": "&#39;"
  })[ch]);
}

async function makeDocument(p) {
  if (!window.docx?.Document || !window.docx?.Packer) {
    throw new Error("Die Word-Bibliothek wurde nicht geladen.");
  }

  const {
    Document, Packer, Paragraph, TextRun, Table, TableRow,
    TableCell, WidthType, AlignmentType, BorderStyle
  } = window.docx;

  const c = getCounts(p);
  const border = {
    style: BorderStyle.SINGLE,
    size: 1,
    color: "999999"
  };

  const cellBorders = {
    top: border, bottom: border, left: border, right: border
  };

  const makeCell = value => new TableCell({
    borders: cellBorders,
    children: [new Paragraph({
      children: [new TextRun({ text: String(value ?? ""), size: 18 })]
    })]
  });

  const rows = [
    new TableRow({
      children: ["Datum", "Wochentag", "Eintrag"].map(makeCell)
    })
  ];

  p.attendance.forEach((day, index) => {
    const code = p.changes[index] !== undefined
      ? p.changes[index]
      : day.code;

    rows.push(new TableRow({
      children: [
        makeCell(formatDate(day.date)),
        makeCell(day.date.toLocaleDateString("de-DE", { weekday: "long" })),
        makeCell(code || "–")
      ]
    }));
  });

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 650, bottom: 650, left: 850, right: 850 }
        }
      },
      children: [
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 180 },
          children: [new TextRun({
            text: "Anwesenheitsmeldung",
            bold: true,
            size: 30,
            color: "1F3864"
          })]
        }),
        new Paragraph({ children: [new TextRun({ text: "Maßnahmeträger: ", bold: true }), new TextRun(text(cell(state.workbook.Sheets[p.month], 3, 6)))] }),
        new Paragraph({ children: [new TextRun({ text: "Teilnehmer/in: ", bold: true }), new TextRun(`${p.firstName} ${p.name}`)] }),
        new Paragraph({ children: [new TextRun({ text: "Kundennummer: ", bold: true }), new TextRun(p.customer)] }),
        new Paragraph({ children: [new TextRun({ text: "Maßnahmemonat: ", bold: true }), new TextRun(p.month)] }),
        new Paragraph({ children: [new TextRun({ text: "Teilnahmezeitraum: ", bold: true }), new TextRun(`${formatDate(p.start)} – ${formatDate(p.end)}`)] }),
        new Paragraph({ text: "" }),
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows
        }),
        new Paragraph({ text: "Zusammenfassung", heading: "heading2", spacing: { before: 180, after: 80 } }),
        new Paragraph({ text: `Maßnahmetage: ${c.days}    Anwesenheit: ${c.attendance}` }),
        new Paragraph({ text: `E: ${c.E}    UE: ${c.UE}    K: ${c.K}    S: ${c.S}` }),
        new Paragraph({ text: `Fehltage gesamt: ${c.absences}    Fehlquote: ${c.rate} %` }),
        new Paragraph({ text: "" }),
        new Paragraph({ text: `Ort, Datum: ${$("ortInput").value || "________________"}    ${$("datumInput").value || ""}` }),
        new Paragraph({ text: "" }),
        new Paragraph({ text: "" }),
        new Paragraph({
          children: [new TextRun("____________________________                 ____________________________")]
        }),
        new Paragraph({
          children: [new TextRun("Träger / Stempel                                      Teilnehmer/in")]
        })
      ]
    }]
  });

  return Packer.toBlob(doc);
}

function fileName(p) {
  const clean = value => String(value || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, "_");

  return `${clean(p.month)}_${clean(p.firstName)}_${clean(p.name)}_Anwesenheitsmeldung.docx`;
}

async function downloadOne(p) {
  const blob = await makeDocument(p);
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fileName(p);
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}

async function exportAll() {
  if (!window.JSZip) {
    alert("Die ZIP-Bibliothek wurde nicht geladen.");
    return;
  }

  const button = $("exportAllBtn");
  button.disabled = true;
  button.textContent = "ZIP wird erstellt …";

  try {
    const zip = new JSZip();

    for (const p of state.participants) {
      const blob = await makeDocument(p);
      zip.file(fileName(p), blob);
    }

    const result = await zip.generateAsync({ type: "blob" });
    const url = URL.createObjectURL(result);
    const a = document.createElement("a");
    a.href = url;
    a.download = "Anwesenheitsmeldungen.zip";
    a.click();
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

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      cellFormula: true
    });

    state.months = getMonthSheets(state.workbook);
    state.selectedMonths = [];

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
