  const { app, BrowserWindow, ipcMain, dialog } = require("electron");
const path = require("path");
const fs = require("fs");
const {
  initDatabase,
  getReports,
  createReport,
  updateReport,
  deleteReport,
  exportToExcel,
  exportSummaryOnly,
  importFromExcel,
  getAuditLogs,
  getAuditLogStats,
  exportAuditLogs,
} = require("./db");

function ensureBackupDirectory() {
  const backupDir = path.join(app.getPath("documents"), "PhilHealth-MEMSEC-Backups");
  if (!fs.existsSync(backupDir)) {
    fs.mkdirSync(backupDir, { recursive: true });
  }
  return backupDir;
}

function createWindow() {
  const win = new BrowserWindow({
    width: 1200,
    height: 780,
    minWidth: 1000,
    minHeight: 700,
    autoHideMenuBar: true,
    webPreferences: {
      preload: path.join(__dirname, "preload.js"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false,
    },
  });

  win.loadFile(path.join(__dirname, "renderer", "index.html"));
}

app.whenReady().then(() => {
  initDatabase(app.getPath("userData"));
  createWindow();

  app.on("activate", () => {
    if (BrowserWindow.getAllWindows().length === 0) {
      createWindow();
    }
  });
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});

ipcMain.handle("reports:list", (_event, filters) => getReports(filters));
ipcMain.handle("reports:create", (_event, payload) => createReport(payload));
ipcMain.handle("reports:update", (_event, payload) => updateReport(payload));
ipcMain.handle("reports:delete", (_event, id) => deleteReport(id));

ipcMain.handle("reports:backup", async () => {
  const backupDir = ensureBackupDirectory();
  const targetPath = path.join(
    backupDir,
    `memsec-backup-${new Date().toISOString().replace(/[:.]/g, "-")}.db`
  );
  const sourcePath = path.join(app.getPath("userData"), "memsec.db");
  fs.copyFileSync(sourcePath, targetPath);
  return targetPath;
});

ipcMain.handle("dialog:openBackupFolder", async () => {
  const backupDir = ensureBackupDirectory();
  await dialog.showOpenDialog({
    defaultPath: backupDir,
    properties: ["openDirectory", "createDirectory"],
  });
  return backupDir;
});

ipcMain.handle("reports:export", async (_event, filters) => {
  try {
    const result = await dialog.showSaveDialog({
      defaultPath: path.join(
        require("os").homedir(),
        `PhilHealth-MEMSEC-Export-${new Date().toISOString().split("T")[0]}.xlsx`
      ),
      filters: [
        { name: "Excel Files", extensions: ["xlsx"] },
        { name: "All Files", extensions: ["*"] },
      ],
    });

    if (result.canceled) {
      return { success: false };
    } 

    const exportResult = await exportToExcel(result.filePath, filters || {});
    return { success: true, ...exportResult, filePath: result.filePath };
  } catch (error) {
    console.error("Export error:", error);
    return { success: false, error: error.message };
  }
});

ipcMain.handle("reports:exportSummary", async (_event, filters) => {
  try {
    console.log("Main process received filters:", filters);
    const result = await dialog.showSaveDialog({
      defaultPath: path.join(
        require("os").homedir(),
        `PhilHealth-MEMSEC-Summary-${new Date().toISOString().split("T")[0]}.xlsx`
      ),
      filters: [
        { name: "Excel Files", extensions: ["xlsx"] },
        { name: "All Files", extensions: ["*"] },
      ],
    });

    if (result.canceled) {
      return { success: false };
    }

    const exportResult = await exportSummaryOnly(result.filePath, filters || {});
    return { success: true, ...exportResult, filePath: result.filePath };
  } catch (error) {
    console.error("Export summary error:", error);
    return { success: false, error: error.message };
  }
});

ipcMain.handle("reports:import", async () => {
  try {
    const result = await dialog.showOpenDialog({
      filters: [
        { name: "Excel Files", extensions: ["xlsx"] },
        { name: "All Files", extensions: ["*"] },
      ],
      properties: ["openFile"],
    });

    if (result.canceled) {
      return { success: false };
    }

    const importResult = await importFromExcel(result.filePaths[0]);
    return { success: true, ...importResult };
  } catch (error) {
    console.error("Import error:", error);
    return { success: false, error: error.message };
  }
});

// Audit Log Handlers
ipcMain.handle("audit:list", (_event, filters) => getAuditLogs(filters));
ipcMain.handle("audit:stats", (_event) => getAuditLogStats());

ipcMain.handle("audit:export", async () => {
  try {
    const result = await dialog.showSaveDialog({
      defaultPath: path.join(
        require("os").homedir(),
        `PhilHealth-MEMSEC-AuditLogs-${new Date().toISOString().split("T")[0]}.xlsx`
      ),
      filters: [
        { name: "Excel Files", extensions: ["xlsx"] },
        { name: "All Files", extensions: ["*"] },
      ],
    });

    if (result.canceled) {
      return { success: false };
    }

    const exportResult = await exportAuditLogs(result.filePath);
    return { success: true, ...exportResult, filePath: result.filePath };
  } catch (error) {
    console.error("Audit export error:", error);
    return { success: false, error: error.message };
  }
});
