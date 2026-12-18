
"use strict";

const {
  app,
  BrowserWindow,
  Menu,
  dialog
} = require("electron");

const path = require("path");

let mainWindow = null;

const APP_TITLE = "Anwesenheitsmeldungen je Teilnehmer";

function createWindow() {
  mainWindow = new BrowserWindow({
    title: APP_TITLE,

    width: 1500,
    height: 950,

    minWidth: 1050,
    minHeight: 700,

    show: false,

    backgroundColor: "#f6f7f9",

    autoHideMenuBar: true,

    webPreferences: {
      nodeIntegration: true,
      contextIsolation: false,
      sandbox: false,
      webSecurity: true
    }
  });

  mainWindow.loadFile(
    path.join(__dirname, "index.html")
  );

  mainWindow.once("ready-to-show", () => {
    mainWindow.show();
    mainWindow.focus();
  });

  mainWindow.on("page-title-updated", event => {
    event.preventDefault();
    mainWindow.setTitle(APP_TITLE);
  });

  mainWindow.on("closed", () => {
    mainWindow = null;
  });
}

function createApplicationMenu() {
  const template = [
    {
      label: "Datei",
      submenu: [
        {
          label: "Neu starten",
          accelerator: "CmdOrCtrl+R",
          click() {
            if (mainWindow) {
              mainWindow.reload();
            }
          }
        },
        {
          type: "separator"
        },
        {
          label: "Beenden",
          accelerator: "Alt+F4",
          click() {
            app.quit();
          }
        }
      ]
    },
    {
      label: "Ansicht",
      submenu: [
        {
          label: "Vergrößern",
          accelerator: "CmdOrCtrl+=",
          click() {
            if (mainWindow) {
              const zoom = mainWindow.webContents.getZoomFactor();
              mainWindow.webContents.setZoomFactor(
                Math.min(zoom + 0.1, 2)
              );
            }
          }
        },
        {
          label: "Verkleinern",
          accelerator: "CmdOrCtrl+-",
          click() {
            if (mainWindow) {
              const zoom = mainWindow.webContents.getZoomFactor();
              mainWindow.webContents.setZoomFactor(
                Math.max(zoom - 0.1, 0.5)
              );
            }
          }
        },
        {
          label: "Zurücksetzen",
          accelerator: "CmdOrCtrl+0",
          click() {
            if (mainWindow) {
              mainWindow.webContents.setZoomFactor(1);
            }
          }
        }
      ]
    }
  ];

  Menu.setApplicationMenu(
    Menu.buildFromTemplate(template)
  );
}

app.whenReady().then(() => {
  app.setName(APP_TITLE);

  createApplicationMenu();
  createWindow();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") {
    app.quit();
  }
});

app.on("before-quit", () => {
  mainWindow = null;
});

process.on("uncaughtException", error => {
  console.error("Nicht abgefangener Fehler:", error);

  if (mainWindow && !mainWindow.isDestroyed()) {
    dialog.showErrorBox(
      APP_TITLE,
      "Ein unerwarteter Fehler ist aufgetreten:\n\n" +
      error.message
    );
  }
});
