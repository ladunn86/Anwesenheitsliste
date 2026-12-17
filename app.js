
"use strict";

// Anwesenheitsmeldungen je Teilnehmer
// Grundstruktur – weitere Funktionen folgen.

const state = {
  workbook: null,
  participants: [],
  currentIndex: 0
};

const elements = {
  excelInput: document.getElementById("excelInput"),
  excelStatus: document.getElementById("excelStatus"),
  overview: document.getElementById("overview"),
  ortInput: document.getElementById("ortInput"),
  datumInput: document.getElementById("datumInput"),
  umfangInput: document.getElementById("umfangInput"),
  participantSelect: document.getElementById("participantSelect"),
  prevBtn: document.getElementById("prevBtn"),
  nextBtn: document.getElementById("nextBtn"),
  invoiceInput: document.getElementById("invoiceInput"),
  attGrid: document.getElementById("attGrid"),
  sumBox: document.getElementById("sumBox"),
  tnStatus: document.getElementById("tnStatus"),
  previewBox: document.getElementById("previewBox"),
  singleBtn: document.getElementById("singleBtn"),
  exportAllBtn: document.getElementById("exportAllBtn")
};

function setStatus(element, message) {
  if (element) element.textContent = message;
}

function initializeApp() {
  if (!elements.excelInput) {
    console.error("Excel-Uploadfeld wurde nicht gefunden.");
    return;
  }

  elements.excelInput.addEventListener("change", handleExcelUpload);

  if (elements.prevBtn) {
    elements.prevBtn.addEventListener("click", showPreviousParticipant);
  }

  if (elements.nextBtn) {
    elements.nextBtn.addEventListener("click", showNextParticipant);
  }

  if (elements.participantSelect) {
    elements.participantSelect.addEventListener("change", event => {
      state.currentIndex = Number(event.target.value);
      renderCurrentParticipant();
    });
  }

  setStatus(elements.excelStatus, "Bitte zuerst die Excel-Datei auswählen.");
}

async function handleExcelUpload(event) {
  const file = event.target.files?.[0];
  if (!file) return;

  if (!window.XLSX) {
    setStatus(elements.excelStatus, "Fehler: Die Excel-Bibliothek wurde nicht geladen.");
    return;
  }

  try {
    setStatus(elements.excelStatus, "Excel-Datei wird eingelesen …");

    const buffer = await file.arrayBuffer();
    state.workbook = XLSX.read(buffer, { type: "array" });

    const sheetNames = state.workbook.SheetNames || [];

    if (sheetNames.length === 0) {
      throw new Error("Die Excel-Datei enthält keine Tabellenblätter.");
    }

    state.participants = [];
    state.currentIndex = 0;

    setStatus(
      elements.excelStatus,
      `Datei geladen: ${file.name} (${sheetNames.length} Tabellenblätter).`
    );

    renderOverview();
  } catch (error) {
    console.error(error);
    setStatus(elements.excelStatus, `Fehler beim Einlesen: ${error.message}`);
  }
}

function renderOverview() {
  if (!elements.overview) return;

  elements.overview.textContent =
    `Excel-Datei erfolgreich geladen. Tabellenblätter: ${state.workbook.SheetNames.join(", ")}`;
}

function showPreviousParticipant() {
  if (state.currentIndex > 0) {
    state.currentIndex--;
    renderCurrentParticipant();
  }
}

function showNextParticipant() {
  if (state.currentIndex < state.participants.length - 1) {
    state.currentIndex++;
    renderCurrentParticipant();
  }
}

function renderCurrentParticipant() {
  if (!state.participants.length) {
    setStatus(elements.tnStatus, "Noch keine Teilnehmerdaten vorhanden.");
    return;
  }

  const participant = state.participants[state.currentIndex];

  if (elements.participantSelect) {
    elements.participantSelect.value = String(state.currentIndex);
  }

  setStatus(
    elements.tnStatus,
    `Teilnehmer ${state.currentIndex + 1} von ${state.participants.length}`
  );

  console.log("Aktueller Teilnehmer:", participant);
}

// Programmstart
document.addEventListener("DOMContentLoaded", initializeApp);
