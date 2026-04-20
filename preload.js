const { contextBridge, ipcRenderer } = require("electron");

console.log("Preload script loading...");

contextBridge.exposeInMainWorld("memsecApi", {
  listReports: (filters) => ipcRenderer.invoke("reports:list", filters),
  createReport: (payload) => ipcRenderer.invoke("reports:create", payload),
  updateReport: (payload) => ipcRenderer.invoke("reports:update", payload),
  deleteReport: (id) => ipcRenderer.invoke("reports:delete", id),
  backupDatabase: () => ipcRenderer.invoke("reports:backup"),
  openBackupFolder: () => ipcRenderer.invoke("dialog:openBackupFolder"),
  exportToExcel: (filters) => ipcRenderer.invoke("reports:export", filters),
  exportSummary: (filters) => ipcRenderer.invoke("reports:exportSummary", filters),
  importFromExcel: () => ipcRenderer.invoke("reports:import"),
  
  // Audit Log Functions
  listAuditLogs: (filters) => ipcRenderer.invoke("audit:list", filters),
  getAuditStats: () => ipcRenderer.invoke("audit:stats"),
  exportAuditLogs: () => ipcRenderer.invoke("audit:export"),
});

console.log("memsecApi exposed to renderer process");
