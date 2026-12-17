
"use strict";

const state = {
  workbook: null,
  months: [],
  selectedMonths: new Set()
};

const excelInput = document.getElementById("excelInput");
const excelStatus = document.getElementById("excelStatus");
const overview = document.getElementById("overview");

function showStatus(message, type = "info") {
  excelStatus.textContent = message;
  excelStatus.className = `status ${type}`;
}

function getMonthSheets(workbook) {
  return workbook.SheetNames
    .map(name => ({
      name,
      match: name.match(/\bM(\d+)\b/i)
    }))
    .filter(sheet => sheet.match)
    .map(sheet => ({
      name: sheet.name,
      number: Number(sheet.match[1])
    }))
    .sort((a, b) => a.number - b.number);
}

excelInput.addEventListener("change", async event => {
  const file = event.target.files[0];
  if (!file) return;

  try {
    if (!window.XLSX) {
      throw new Error("Die Excel-Bibliothek wurde nicht geladen.");
    }

    showStatus("Excel-Datei wird eingelesen …");

    const buffer = await file.arrayBuffer();

    state.workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true
    });

    state.months = getMonthSheets(state.workbook);
    state.selectedMonths.clear();

    if (state.months.length === 0) {
      throw new Error("Keine Monatsblätter M1, M2 usw. gefunden.");
    }

    renderMonthSelection();

    showStatus(
      `${file.name} erfolgreich geladen. ${state.months.length} Monatsblätter gefunden.`,
      "ok"
    );

  } catch (error) {
    console.error(error);
    showStatus(error.message, "bad");
  }
});

function renderMonthSelection() {
  overview.innerHTML = "";

  const heading = document.createElement("h3");
  heading.textContent = "Welche Monate sollen verarbeitet werden?";
  overview.appendChild(heading);

  const controls = document.createElement("div");

  const selectAll = document.createElement("button");
  selectAll.textContent = "Alle auswählen";
  selectAll.type = "button";
  selectAll.addEventListener("click", () => {
    state.months.forEach(month =>
      state.selectedMonths.add(month.name)
    );
    updateCheckboxes();
  });

  const clearAll = document.createElement("button");
  clearAll.textContent = "Auswahl löschen";
  clearAll.type = "button";
  clearAll.style.marginLeft = "8px";
  clearAll.addEventListener("click", () => {
    state.selectedMonths.clear();
    updateCheckboxes();
  });

  controls.append(selectAll, clearAll);
  overview.appendChild(controls);

  const list = document.createElement("div");
  list.style.display = "grid";
  list.style.gridTemplateColumns = "repeat(auto-fit, minmax(110px, 1fr))";
  list.style.gap = "8px";
  list.style.marginTop = "15px";

  state.months.forEach(month => {
    const label = document.createElement("label");
    label.style.padding = "9px";
    label.style.border = "1px solid #e2e5ea";
    label.style.borderRadius = "8px";
    label.style.cursor = "pointer";

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.value = month.name;
    checkbox.checked = state.selectedMonths.has(month.name);

    checkbox.addEventListener("change", () => {
      if (checkbox.checked) {
        state.selectedMonths.add(month.name);
      } else {
        state.selectedMonths.delete(month.name);
      }
      updateSelectionInfo();
    });

    label.append(checkbox, ` Monat M${month.number}`);
    list.appendChild(label);
  });

  overview.appendChild(list);

  const info = document.createElement("p");
  info.id = "monthSelectionInfo";
  info.className = "hint";
  overview.appendChild(info);

  updateSelectionInfo();
}

function updateCheckboxes() {
  overview.querySelectorAll('input[type="checkbox"]').forEach(box => {
    box.checked = state.selectedMonths.has(box.value);
  });

  updateSelectionInfo();
}

function updateSelectionInfo() {
  const info = document.getElementById("monthSelectionInfo");
  if (!info) return;

  info.textContent =
    `${state.selectedMonths.size} von ${state.months.length} Monaten ausgewählt.`;
}
