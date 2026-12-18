
"use strict";

// Bibliotheken in Electron direkt als CommonJS-Modul laden.
// Dadurch funktioniert der Zugriff auch dann, wenn nodeIntegration verhindert,
// dass SheetJS/JSZip ihre API als window.XLSX bzw. window.JSZip bereitstellen.
function loadLocalLibrary(fileName, globalName, test) {
  let library = window[globalName];
  if (library && test(library)) return library;

  if (typeof window.require === "function") {
    const path = window.require("path");
    const fullPath = path.join(__dirname, "libs", fileName);
    const loaded = window.require(fullPath);
    library = loaded && loaded.default ? loaded.default : loaded;

    if (library && test(library)) {
      window[globalName] = library;
      return library;
    }
  }

  throw new Error(`Die lokale Bibliothek ${fileName} konnte nicht korrekt geladen werden.`);
}

const SheetJS = loadLocalLibrary(
  "xlsx.full.min.js",
  "XLSX",
  library =>
    typeof library.read === "function" &&
    library.utils &&
    typeof library.utils.encode_cell === "function"
);

const ZipLib = loadLocalLibrary(
  "jszip.min.js",
  "JSZip",
  library =>
    typeof library === "function" &&
    typeof library.loadAsync === "function"
);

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
  const value = ws?.[SheetJS.utils.encode_cell({
    r: row - 1,
    c: col - 1
  })];

  return value ? value.v : "";
}

function text(value) {
  if (
    value === null ||
    value === undefined ||
    value === 0 ||
    value === "0"
  ) {
    return "";
  }

  return String(value).trim();
}

function dateValue(value) {
  if (value instanceof Date && !isNaN(value)) {
    return value;
  }

  if (typeof value === "number" && value > 0) {
    const parsed = SheetJS.SSF.parse_date_code(value);

    if (parsed && parsed.y >= 1901) {
      return new Date(
        parsed.y,
        parsed.m - 1,
        parsed.d
      );
    }
  }

  if (typeof value === "string" && value.trim()) {
    const m = value.trim().match(
      /^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/
    );

    if (m) {
      return new Date(
        Number(m[3]),
        Number(m[2]) - 1,
        Number(m[1])
      );
    }

    const parsed = new Date(value);

    if (!isNaN(parsed)) {
      return parsed;
    }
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

      return match
        ? {
            name,
            number: Number(match[1])
          }
        : null;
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

      <div
        id="monthList"
        style="display:grid;grid-template-columns:repeat(auto-fill,minmax(150px,1fr));gap:8px"
      ></div>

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
          state.selectedMonths.filter(x => x !== month.name);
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

function getMeasurePeriod() {
  const firstSheet =
    state.workbook?.Sheets?.["1. Maßnahmemonat M1"];

  if (!firstSheet) {
    return {
      start: null,
      end: null
    };
  }

  return {
    start: dateValue(cell(firstSheet, 7, 6)),
    end: dateValue(cell(firstSheet, 7, 7))
  };
}

// Die Tagesdaten stehen in der Excel-Vorlage bereits in Zeile 12/13.
// Sie werden direkt aus dem ausgewählten Monatsblatt gelesen.
function getSheetDates(ws) {
  const dates = [];

  // I:AM = 31 Kalendertage.
  // AN enthält in der Vorlage einen Textmarker ("FZ").
  for (let col = 9; col <= 39; col++) {
    const date =
      dateValue(cell(ws, 12, col)) ||
      dateValue(cell(ws, 13, col));

    if (!date) continue;

    dates.push({
      col,
      date
    });
  }

  return dates;
}

function readParticipants(sheetName) {
  const ws = state.workbook.Sheets[sheetName];

  if (!ws) return [];

  const monthMatch = sheetName.match(/M(\d+)/i);

  const monthNumber = monthMatch
    ? Number(monthMatch[1])
    : 1;

  const sheetDates = getSheetDates(ws);

  if (!sheetDates.length) {
    throw new Error(
      `Im Blatt „${sheetName}“ wurden keine gültigen Tagesdaten in Zeile 12/13 gefunden. Bitte prüfe, ob die Excel-Formeln berechnet und die Datei gespeichert wurden.`
    );
  }

  const participants = [];

  for (let row = 14; row <= 113; row++) {
    const name = text(cell(ws, row, 2));
    const firstName = text(cell(ws, row, 3));
    const customer = text(cell(ws, row, 6));

    if (!name && !firstName && !customer) continue;

    const attendance = [];

    sheetDates.forEach(({ col, date }) => {
      // Die Word-Vorlage enthält Montag bis Freitag.
      // Wochenenden bleiben außen vor.
      if (
        date.getDay() === 0 ||
        date.getDay() === 6
      ) {
        return;
      }

      const code = text(
        cell(ws, row, col)
      ).toUpperCase();

      attendance.push({
        date,
        code: [
          "A",
          "E",
          "UE",
          "K",
          "S",
          "F",
          "U"
        ].includes(code)
          ? code
          : ""
      });
    });

    participants.push({
      name,
      firstName,
      advisor: text(cell(ws, row, 4)),
      gender: text(cell(ws, row, 5)),
      customer,
      start: dateValue(cell(ws, row, 7)),
      end: dateValue(cell(ws, row, 8)),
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

  state.participants = [];

  try {
    state.selectedMonths.forEach(monthName => {
      const people = readParticipants(monthName);

      people.forEach(person => {
        person.month = monthName;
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

  $("prevBtn").disabled =
    state.currentIndex === 0;

  $("nextBtn").disabled =
    state.currentIndex === state.participants.length - 1;
}

function renderAttendance(p) {
  const container = $("attGrid");

  if (!container) return;

  const days = p.attendance;

  if (!days.length) {
    container.innerHTML =
      "<p>Keine Tagesdaten gefunden.</p>";
    return;
  }

  const table = document.createElement("table");
  table.className = "att";

  const head = document.createElement("tr");

  head.innerHTML =
    "<th>Datum</th><th>Wochentag</th><th>Eintrag</th>";

  table.appendChild(head);

  days.forEach((day, index) => {
    const tr = document.createElement("tr");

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

    [
      "",
      "A",
      "E",
      "UE",
      "K",
      "S",
      "F",
      "U"
    ].forEach(code => {
      const option = document.createElement("option");

      option.value = code;
      option.textContent = code || "–";

      select.appendChild(option);
    });

    select.value =
      p.changes[index] !== undefined
        ? p.changes[index]
        : day.code;

    select.addEventListener("change", () => {
      p.changes[index] = select.value;

      renderSummary(p);
      renderPreview(p);
    });

    valueCell.appendChild(select);

    tr.append(
      dateCell,
      weekdayCell,
      valueCell
    );

    table.appendChild(tr);
  });

  container.replaceChildren(table);
}

function getCounts(p) {
  const values = p.attendance.map((day, index) =>
    p.changes[index] !== undefined
      ? p.changes[index]
      : day.code
  );

  const count = code =>
    values.filter(x => x === code).length;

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

async function renderPreview(p) {
  const box = $("previewBox");

  if (!box || !p) return;

  box.innerHTML =
    "<p>Original-Word-Vorlage wird vorbereitet …</p>";

  try {
    const blob = await makeDocument(p);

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
        "<p>Die Word-Vorschau ist nicht verfügbar. Der Export verwendet weiterhin die Originalvorlage.</p>";
    }
  } catch (error) {
    console.error(error);

    box.innerHTML =
      `<p class="error">Vorschau nicht möglich: ${escapeHtml(error.message)}</p>`;
  }
}

function escapeHtml(value) {
  return String(value ?? "").replace(
    /[&<>"']/g,
    ch => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#39;"
    })[ch]
  );
}

async function loadTemplateBytes() {
  // Electron: Vorlage liegt im gepackten App-Verzeichnis.
  // Browser: Vorlage liegt neben index.html.
  if (window.require) {
    const fs = window.require("fs");
    const path = window.require("path");

    const candidates = [];

    if (typeof __dirname !== "undefined") {
      candidates.push(
        path.join(
          __dirname,
          "Anwesenheitsmeldung.docx"
        )
      );
    }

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
      } catch (_) {
        // Nächsten möglichen Pfad versuchen.
      }
    }
  }

  const response = await fetch(
    "Anwesenheitsmeldung.docx"
  );

  if (!response.ok) {
    throw new Error(
      "Anwesenheitsmeldung.docx wurde nicht gefunden."
    );
  }

  return await response.arrayBuffer();
}

function setWordCell(cellElement, lines) {
  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const paragraphs = Array.from(
    cellElement.getElementsByTagNameNS(ns, "p")
  );

  lines.forEach((value, index) => {
    let paragraph = paragraphs[index];

    if (!paragraph) {
      paragraph = document.createElementNS(
        ns,
        "w:p"
      );

      cellElement.appendChild(paragraph);
    }

    const textNodes = Array.from(
      paragraph.getElementsByTagNameNS(ns, "t")
    );

    if (textNodes.length) {
      textNodes[0].textContent =
        String(value ?? "");

      textNodes
        .slice(1)
        .forEach(node => {
          node.textContent = "";
        });
    } else {
      const run = document.createElementNS(
        ns,
        "w:r"
      );

      const textNode = document.createElementNS(
        ns,
        "w:t"
      );

      textNode.setAttributeNS(
        "http://www.w3.org/XML/1998/namespace",
        "xml:space",
        "preserve"
      );

      textNode.textContent =
        String(value ?? "");

      run.appendChild(textNode);
      paragraph.appendChild(run);
    }
  });

  paragraphs
    .slice(lines.length)
    .forEach(paragraph => {
      Array.from(
        paragraph.getElementsByTagNameNS(ns, "t")
      ).forEach(node => {
        node.textContent = "";
      });
    });
}

function wordRows(table) {
  return Array.from(
    table.getElementsByTagNameNS(
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "tr"
    )
  );
}

function wordCells(row) {
  return Array.from(
    row.getElementsByTagNameNS(
      "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
      "tc"
    )
  );
}

async function makeDocument(p) {
  if (!ZipLib) {
    throw new Error(
      "Die ZIP-Bibliothek wurde nicht geladen."
    );
  }

  const templateBytes = await loadTemplateBytes();

  const zip = await ZipLib.loadAsync(templateBytes);

  const xmlFile = zip.file(
    "word/document.xml"
  );

  if (!xmlFile) {
    throw new Error(
      "Die Word-Vorlage ist ungültig (document.xml fehlt)."
    );
  }

  const parser = new DOMParser();

  const xmlText = await xmlFile.async("string");

  const xmlDoc = parser.parseFromString(
    xmlText,
    "application/xml"
  );

  if (
    xmlDoc.getElementsByTagName("parsererror").length
  ) {
    throw new Error(
      "Word-Vorlage konnte nicht gelesen werden."
    );
  }

  const ns =
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  const tables = Array.from(
    xmlDoc.getElementsByTagNameNS(ns, "tbl")
  );

  if (tables.length < 5) {
    throw new Error(
      "Die Vorlage enthält nicht die erwarteten fünf Tabellen."
    );
  }

  const sheet =
    state.workbook.Sheets[p.month];

  const measureNumber =
    text(cell(sheet, 1, 6));

  const measureName =
    text(cell(sheet, 2, 6)) ||
    text(cell(sheet, 2, 2));

  const provider =
    text(cell(sheet, 3, 6));

  const measurePeriod =
    getMeasurePeriod();

  const measureAdvisor = text(
    cell(
      state.workbook.Sheets["1. Maßnahmemonat M1"],
      6,
      6
    )
  );

  const counts = getCounts(p);

  // Tabelle 2 der Vorlage: Maßnahmen- und Teilnehmerdaten.
  const infoRows = wordRows(tables[1]);

  const info = [
    [
      measureNumber,
      `${p.firstName} ${p.name}`
    ],
    [
      measureName,
      p.customer
    ],
    [
      [
        measurePeriod.start,
        measurePeriod.end
      ]
        .filter(Boolean)
        .map(formatDate)
        .join(" – "),

      [
        p.start,
        p.end
      ]
        .filter(Boolean)
        .map(formatDate)
        .join(" – ")
    ],
    [
      provider,
      measureAdvisor
    ]
  ];

  infoRows.forEach((row, i) => {
    const cells = wordCells(row);

    if (cells.length >= 4) {
      setWordCell(
        cells[1],
        [info[i][0]]
      );

      setWordCell(
        cells[3],
        [info[i][1]]
      );
    }
  });

  // Rechnungsnummer im Originaltext ersetzen,
  // ohne die Formatierung zu entfernen.
  const paragraphs = Array.from(
    xmlDoc.getElementsByTagNameNS(ns, "p")
  );

  const invoiceParagraph = paragraphs.find(
    paragraph =>
      Array.from(
        paragraph.getElementsByTagNameNS(ns, "t")
      )
        .map(node => node.textContent)
        .join("")
        .includes("Anlage zur Rechnung Nr.")
  );

  if (invoiceParagraph) {
    const nodes = Array.from(
      invoiceParagraph.getElementsByTagNameNS(ns, "t")
    );

    const invoice =
      text($("rechnungInput")?.value) ||
      "______________";

    const allText = nodes
      .map(node => node.textContent)
      .join("");

    const replaced = allText.replace(
      /_{5,}/,
      invoice
    );

    if (nodes.length) {
      nodes[0].textContent = replaced;

      nodes
        .slice(1)
        .forEach(node => {
          node.textContent = "";
        });
    }
  }

  // Anwesenheitstabelle:
  // Vorhandene Vorlagenzeilen behalten,
  // nur Inhalte austauschen.
  const attendanceTable = tables[2];

  const attendanceRows =
    wordRows(attendanceTable);

  const weekMap = new Map();

  p.attendance.forEach((day, index) => {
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

    const key =
      monday.getFullYear() +
      "-" +
      monday.getMonth() +
      "-" +
      monday.getDate();

    if (!weekMap.has(key)) {
      weekMap.set(key, {
        monday,
        days: []
      });
    }

    weekMap.get(key).days.push({
      date,
      code:
        p.changes[index] !== undefined
          ? p.changes[index]
          : day.code
    });
  });

  const weeks = Array.from(
    weekMap.values()
  ).sort(
    (a, b) => a.monday - b.monday
  );

  const weekNo = date => {
    const d = new Date(
      Date.UTC(
        date.getFullYear(),
        date.getMonth(),
        date.getDate()
      )
    );

    d.setUTCDate(
      d.getUTCDate() +
      4 -
      (d.getUTCDay() || 7)
    );

    const yearStart = new Date(
      Date.UTC(
        d.getUTCFullYear(),
        0,
        1
      )
    );

    return Math.ceil(
      (
        (
          (d - yearStart) / 86400000
        ) + 1
      ) / 7
    );
  };

  const weekRows =
    attendanceRows.slice(1);

  if (weeks.length > weekRows.length) {
    throw new Error(
      "Die Vorlage hat zu wenige Kalenderwochen-Zeilen für diesen Monat."
    );
  }

  const duration =
    text($("umfangInput")?.value) ||
    "8UE/6h";

  weekRows.forEach((row, rowIndex) => {
    const cells = wordCells(row);
    const week = weeks[rowIndex];

    if (!week) {
      cells.forEach(c => {
        setWordCell(c, [""]);
      });

      return;
    }

    setWordCell(
      cells[0],
      [String(weekNo(week.monday))]
    );

    for (let d = 0; d < 5; d++) {
      const date = new Date(
        week.monday.getFullYear(),
        week.monday.getMonth(),
        week.monday.getDate() + d
      );

      const item = week.days.find(x =>
        x.date.getFullYear() === date.getFullYear() &&
        x.date.getMonth() === date.getMonth() &&
        x.date.getDate() === date.getDate()
      );

      const dateLabel =
        date.toLocaleDateString(
          "de-DE",
          {
            day: "2-digit",
            month: "2-digit"
          }
        );

      if (item) {
        setWordCell(
          cells[d + 1],
          [
            `${dateLabel}   ${duration}`,
            item.code || "–"
          ]
        );
      } else {
        setWordCell(
          cells[d + 1],
          [
            `${dateLabel}   –`,
            "–"
          ]
        );
      }
    }
  });

  // Zusammenfassung in die vorhandene Originaltabelle schreiben.
  const summaryRows =
    wordRows(tables[3]);

  if (summaryRows[1]) {
    const cells =
      wordCells(summaryRows[1]);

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

    cells.forEach((c, i) => {
      setWordCell(
        c,
        [String(values[i] ?? "")]
      );
    });
  }

  // Fußbereich: Ort/Datum und Teilnehmername
  // in vorhandenen Textfeldern aktualisieren.
  const footerCells =
    wordCells(wordRows(tables[4])[0]);

  const placeDate = [
    text($("ortInput")?.value),
    text($("datumInput")?.value)
  ]
    .filter(Boolean)
    .join(", ");

  if (footerCells[0]) {
    const ps = Array.from(
      footerCells[0].getElementsByTagNameNS(ns, "p")
    );

    ps.forEach(paragraph => {
      const current = Array.from(
        paragraph.getElementsByTagNameNS(ns, "t")
      )
        .map(n => n.textContent)
        .join("");

      if (current.includes("Ort, Datum")) {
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
    });
  }

  if (footerCells[1]) {
    setWordCell(
      footerCells[1],
      [
        "Teilnehmer/in",
        placeDate,
        "Ort, Datum",
        "",
        `Unterschrift ${p.firstName} ${p.name}`
      ]
    );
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

function fileName(p) {
  const clean = value =>
    String(value || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .replace(/\s+/g, "_");

  return (
    `${clean(p.month)}_` +
    `${clean(p.firstName)}_` +
    `${clean(p.name)}_` +
    `Anwesenheitsmeldung.docx`
  );
}

async function downloadOne(p) {
  const blob = await makeDocument(p);

  const url = URL.createObjectURL(blob);

  const a = document.createElement("a");

  a.href = url;
  a.download = fileName(p);

  a.click();

  setTimeout(
    () => URL.revokeObjectURL(url),
    2000
  );
}

async function exportAll() {
  if (!ZipLib) {
    alert(
      "Die ZIP-Bibliothek wurde nicht geladen."
    );

    return;
  }

  const button = $("exportAllBtn");

  button.disabled = true;
  button.textContent = "ZIP wird erstellt …";

  try {
    const zip = new ZipLib();

    for (const p of state.participants) {
      const blob = await makeDocument(p);

      zip.file(
        fileName(p),
        blob
      );
    }

    const result = await zip.generateAsync({
      type: "blob"
    });

    const url = URL.createObjectURL(result);

    const a = document.createElement("a");

    a.href = url;
    a.download = "Anwesenheitsmeldungen.zip";

    a.click();

    setTimeout(
      () => URL.revokeObjectURL(url),
      3000
    );

    $("exportResult").textContent =
      `${state.participants.length} Word-Dokumente wurden erstellt.`;

  } catch (error) {
    console.error(error);

    alert(
      "Exportfehler: " + error.message
    );

  } finally {
    button.disabled = false;
    button.textContent =
      "📦 Alle als ZIP exportieren";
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

    state.workbook = SheetJS.read(
      buffer,
      {
        type: "array",
        cellDates: true,
        cellFormula: true
      }
    );

    state.months =
      getMonthSheets(state.workbook);

    state.selectedMonths = [];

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

    status(
      "excelStatus",
      error.message,
      "bad"
    );
  }
}

function init() {
  $("excelInput")?.addEventListener(
    "change",
    handleExcelUpload
  );

  $("prevBtn")?.addEventListener(
    "click",
    () => {
      if (state.currentIndex > 0) {
        state.currentIndex--;
        renderParticipant();
      }
    }
  );

  $("nextBtn")?.addEventListener(
    "click",
    () => {
      if (
        state.currentIndex <
        state.participants.length - 1
      ) {
        state.currentIndex++;
        renderParticipant();
      }
    }
  );

  $("participantSelect")?.addEventListener(
    "change",
    event => {
      state.currentIndex =
        Number(event.target.value);

      renderParticipant();
    }
  );

  $("singleBtn")?.addEventListener(
    "click",
    async () => {
      try {
        await downloadOne(
          state.participants[state.currentIndex]
        );
      } catch (error) {
        alert(
          "Word-Export fehlgeschlagen: " +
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
