const path = require("path");
const Database = require("better-sqlite3");
const ExcelJS = require("exceljs");

let db;

function normalizeText(value) {
  return String(value || "").trim();
}

function validatePayload(payload) {
  const name = normalizeText(payload.name);
  const activityName = normalizeText(payload.activityName);
  const editedIn = normalizeText(payload.editedIn);
  const idNo = normalizeText(payload.idNo);
  const month = normalizeText(payload.month);
  const totalNumber = Number(payload.totalNumber);

  if (!name || !activityName || !idNo || !month) {
    throw new Error("Name, Activity Name, ID #, and Month are required.");
  }
  if (!Number.isFinite(totalNumber) || totalNumber < 0) {
    throw new Error("Total Number must be a non-negative number.");
  }

  return { name, activityName, editedIn, totalNumber, idNo, month };
}

function initDatabase(userDataPath) {
  const dbPath = path.join(userDataPath, "memsec.db");
  db = new Database(dbPath);

  db.pragma("journal_mode = WAL");
  db.pragma("foreign_keys = ON");

  db.exec(`
    CREATE TABLE IF NOT EXISTS reports (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT NOT NULL,
      activity_name TEXT NOT NULL,
      edited_in TEXT,
      total_number REAL NOT NULL DEFAULT 0,
      id_no TEXT NOT NULL,
      month TEXT NOT NULL,
      created_at TEXT NOT NULL DEFAULT (datetime('now')),
      updated_at TEXT NOT NULL DEFAULT (datetime('now'))
    );

    CREATE TABLE IF NOT EXISTS audit_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      operation TEXT NOT NULL,
      report_id INTEGER,
      old_data TEXT,
      new_data TEXT,
      timestamp TEXT NOT NULL DEFAULT (datetime('now')),
      status TEXT NOT NULL DEFAULT 'success'
    );

    CREATE INDEX IF NOT EXISTS idx_reports_month ON reports(month);
    CREATE INDEX IF NOT EXISTS idx_reports_activity_name ON reports(activity_name);
    CREATE INDEX IF NOT EXISTS idx_reports_id_no ON reports(id_no);
    CREATE INDEX IF NOT EXISTS idx_audit_timestamp ON audit_logs(timestamp);
    CREATE INDEX IF NOT EXISTS idx_audit_report_id ON audit_logs(report_id);
    CREATE INDEX IF NOT EXISTS idx_audit_operation ON audit_logs(operation);
  `);
}

function auditLog(operation, reportId, oldData, newData, status = 'success') {
  try {
    const stmt = db.prepare(`
      INSERT INTO audit_logs (operation, report_id, old_data, new_data, status)
      VALUES (@operation, @reportId, @oldData, @newData, @status)
    `);
    stmt.run({
      operation,
      reportId: reportId || null,
      oldData: oldData ? JSON.stringify(oldData) : null,
      newData: newData ? JSON.stringify(newData) : null,
      status
    });
  } catch (error) {
    console.error('Audit log error:', error);
  }
}

function getReports(filters = {}) {
  const where = [];
  const args = {};

  if (filters.search) {
    where.push(
      "(name LIKE @search OR activity_name LIKE @search OR id_no LIKE @search OR month LIKE @search)"
    );
    args.search = `%${filters.search.trim()}%`;
  }
  if (filters.month && filters.month !== "All") {
    where.push("month = @month");
    args.month = filters.month;
  }

  const sql = `
    SELECT id, name, activity_name AS activityName, edited_in AS editedIn, total_number AS totalNumber, id_no AS idNo, month, created_at AS createdAt, updated_at AS updatedAt
    FROM reports
    ${where.length ? `WHERE ${where.join(" AND ")}` : ""}
    ORDER BY datetime(updated_at) DESC, id DESC
  `;
  return db.prepare(sql).all(args);
}

function createReport(payload) {
  const data = validatePayload(payload);
  try {
    const stmt = db.prepare(`
      INSERT INTO reports (name, activity_name, edited_in, total_number, id_no, month, created_at, updated_at)
      VALUES (@name, @activityName, @editedIn, @totalNumber, @idNo, @month, datetime('now'), datetime('now'))
    `);
    const result = stmt.run(data);
    auditLog('CREATE', result.lastInsertRowid, null, data, 'success');
    return { id: result.lastInsertRowid };
  } catch (error) {
    auditLog('CREATE', null, null, data, 'error: ' + error.message);
    throw error;
  }
}

function updateReport(payload) {
  const id = Number(payload.id);
  if (!Number.isInteger(id) || id <= 0) {
    throw new Error("Invalid report id.");
  }
  const data = validatePayload(payload);
  
  try {
    // Get old data before update
    const oldReport = db.prepare('SELECT * FROM reports WHERE id = ?').get(id);
    if (!oldReport) {
      throw new Error("Record not found.");
    }
    
    const stmt = db.prepare(`
      UPDATE reports
      SET name = @name,
          activity_name = @activityName,
          edited_in = @editedIn,
          total_number = @totalNumber,
          id_no = @idNo,
          month = @month,
          updated_at = datetime('now')
      WHERE id = @id
    `);
    const result = stmt.run({ ...data, id });
    
    if (!result.changes) {
      throw new Error("Record not found.");
    }
    
    // Log the update with old and new data
    const oldData = {
      name: oldReport.name,
      activityName: oldReport.activity_name,
      editedIn: oldReport.edited_in,
      totalNumber: oldReport.total_number,
      idNo: oldReport.id_no,
      month: oldReport.month
    };
    auditLog('UPDATE', id, oldData, data, 'success');
    
    return { updated: true };
  } catch (error) {
    auditLog('UPDATE', id, null, data, 'error: ' + error.message);
    throw error;
  }
}

function deleteReport(id) {
  const parsedId = Number(id);
  if (!Number.isInteger(parsedId) || parsedId <= 0) {
    throw new Error("Invalid report id.");
  }
  
  try {
    // Get data before deletion
    const reportToDelete = db.prepare('SELECT * FROM reports WHERE id = ?').get(parsedId);
    if (!reportToDelete) {
      throw new Error("Record not found.");
    }
    
    const stmt = db.prepare("DELETE FROM reports WHERE id = ?");
    const result = stmt.run(parsedId);
    
    if (!result.changes) {
      throw new Error("Record not found.");
    }
    
    // Log the deletion
    const deletedData = {
      id: reportToDelete.id,
      name: reportToDelete.name,
      activityName: reportToDelete.activity_name,
      editedIn: reportToDelete.edited_in,
      totalNumber: reportToDelete.total_number,
      idNo: reportToDelete.id_no,
      month: reportToDelete.month
    };
    auditLog('DELETE', parsedId, deletedData, null, 'success');
    
    return { deleted: true };
  } catch (error) {
    auditLog('DELETE', parsedId, null, null, 'error: ' + error.message);
    throw error;
  }
}

async function exportToExcel(filePath, filters = {}) {
  const workbook = new ExcelJS.Workbook();
  
  // Get reports with optional filters
  let reports = getReports();
  
  // Apply filters if provided
  if (filters.year || filters.month) {
    reports = reports.filter(report => {
      // Check year filter
      if (filters.year) {
        if (!report.editedIn) return false;
        const [year] = report.editedIn.split('-');
        if (year !== filters.year) return false;
      }
      
      // Check month filter
      if (filters.month) {
        if (report.month !== filters.month) return false;
      }
      
      return true;  // All applicable filters passed
    });
  }
  
  // Create Summary Sheet
  const summarySheet = workbook.addWorksheet("Summary", { index: 0 });
  
  // Summary Title
  summarySheet.mergeCells('A1:B1');
  const titleCell = summarySheet.getCell('A1');
  titleCell.value = 'MEMSEC Reports Summary';
  titleCell.font = { bold: true, size: 14, color: { argb: "FFFFFFFF" } };
  titleCell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF1F4E78" },
  };
  titleCell.alignment = { horizontal: 'center', vertical: 'center' };
  summarySheet.getRow(1).height = 25;
  
  // Overall Statistics
  summarySheet.getCell('A3').value = 'Overall Statistics';
  summarySheet.getCell('A3').font = { bold: true, size: 12 };
  
  summarySheet.getCell('A4').value = 'Total Records:';
  summarySheet.getCell('B4').value = reports.length;
  summarySheet.getCell('A4').font = { bold: true };
  
  const totalNumber = reports.reduce((sum, r) => sum + (r.totalNumber || 0), 0);
  summarySheet.getCell('A5').value = 'Total Number:';
  summarySheet.getCell('B5').value = totalNumber;
  summarySheet.getCell('A5').font = { bold: true };
  
  // Activity Name Summary
  summarySheet.getCell('A7').value = 'Summary by Activity';
  summarySheet.getCell('A7').font = { bold: true, size: 12 };
  
  const activitySummary = {};
  reports.forEach((report) => {
    const activity = report.activityName || 'Unknown';
    activitySummary[activity] = (activitySummary[activity] || 0) + 1;
  });
  
  let activityRow = 8;
  summarySheet.getCell(`A${activityRow}`).value = 'Activity Name';
  summarySheet.getCell(`B${activityRow}`).value = 'Count';
  summarySheet.getCell(`A${activityRow}`).font = { bold: true };
  summarySheet.getCell(`B${activityRow}`).font = { bold: true };
  
  Object.entries(activitySummary)
    .sort((a, b) => b[1] - a[1])
    .forEach(([activity, count]) => {
      activityRow++;
      summarySheet.getCell(`A${activityRow}`).value = activity;
      summarySheet.getCell(`B${activityRow}`).value = count;
    });
  
  // Month Summary
  const monthTableStart = activityRow + 3;
  summarySheet.getCell(`A${monthTableStart}`).value = 'Summary by Month';
  summarySheet.getCell(`A${monthTableStart}`).font = { bold: true, size: 12 };
  
  const monthSummary = {};
  reports.forEach((report) => {
    const month = report.month || 'Unknown';
    monthSummary[month] = (monthSummary[month] || 0) + 1;
  });
  
  let monthRow = monthTableStart + 1;
  summarySheet.getCell(`A${monthRow}`).value = 'Month';
  summarySheet.getCell(`B${monthRow}`).value = 'Count';
  summarySheet.getCell(`A${monthRow}`).font = { bold: true };
  summarySheet.getCell(`B${monthRow}`).font = { bold: true };
  
  const monthOrder = [
    "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"
  ];
  
  monthOrder.forEach((month) => {
    if (monthSummary[month]) {
      monthRow++;
      summarySheet.getCell(`A${monthRow}`).value = month;
      summarySheet.getCell(`B${monthRow}`).value = monthSummary[month];
    }
  });
  
  // Set column widths for summary
  summarySheet.columns = [
    { width: 30 },
    { width: 15 },
  ];
  
  // Create Detailed Reports Sheet
  const worksheet = workbook.addWorksheet("Reports");

  // Add headers
  worksheet.columns = [
    { header: "ID", key: "id", width: 10 },
    { header: "Name", key: "name", width: 20 },
    { header: "Activity Name", key: "activityName", width: 30 },
    { header: "Edited In", key: "editedIn", width: 15 },
    { header: "Total Number", key: "totalNumber", width: 15 },
    { header: "ID #", key: "idNo", width: 15 },
    { header: "Month", key: "month", width: 12 },
    { header: "Created At", key: "createdAt", width: 20 },
    { header: "Updated At", key: "updatedAt", width: 20 },
  ];

  // Style header row
  worksheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  worksheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF1F4E78" },
  };

  // Add report rows
  reports.forEach((report) => {
    worksheet.addRow(report);
  });

  // Write file
  await workbook.xlsx.writeFile(filePath);
  return { success: true, count: reports.length };
}

async function exportSummaryOnly(filePath, filters = {}) {
  const workbook = new ExcelJS.Workbook();
  
  // Get reports with optional filters
  let reports = getReports();
  console.log("Backend received filters:", filters);
  console.log("Total reports before filtering:", reports.length);
  
  // Debug: Show what data we have
  reports.forEach((r, i) => {
    console.log(`Report ${i}: name="${r.name}", month="${r.month}", editedIn="${r.editedIn}"`);
  });
  
  // Apply filters if provided
  if (filters.year || filters.month) {
    console.log("Applying filters...");
    reports = reports.filter(report => {
      let yearMatch = true;
      let monthMatch = true;
      
      // Check year filter
      if (filters.year) {
        if (!report.editedIn) {
          yearMatch = false;
        } else {
          const [year] = report.editedIn.split('-');
          yearMatch = (year === filters.year);
          console.log(`  Year check: "${year}" vs "${filters.year}" = ${yearMatch}`);
        }
      }
      
      // Check month filter
      if (filters.month) {
        monthMatch = (report.month === filters.month);
        console.log(`  Month check: "${report.month}" vs "${filters.month}" = ${monthMatch}`);
      }
      
      const result = yearMatch && monthMatch;
      console.log(`  Overall match: ${result}`);
      return result;
    });
    console.log("Reports after filtering:", reports.length);
  }
  
  // Create Summary Sheet
  const summarySheet = workbook.addWorksheet("Summary");
  
  // Define all possible activities
  const allActivitiesList = [
    "Claims Amendment",
    "Clean-up",
    "Client Served",
    "EMRRA Amendment",
    "EMRRA Registration",
    "Invalid and null barangay",
    "Invalid and null sex",
    "Invalid and null status",
    "Member declared as dependent",
    "Member with no birthday",
    "Multiple pin",
    "Regular Amendment",
    "Regular Registration",
    "Special Character",
    "Tagging"
  ];
  
  // Build the person-activity matrix
  const personActivityMap = {};
  const allPeople = new Set();
  
  reports.forEach((report) => {
    const person = report.name || 'Unknown';
    const activity = report.activityName || 'Unknown';
    
    if (!personActivityMap[person]) {
      personActivityMap[person] = {};
    }
    
    personActivityMap[person][activity] = (personActivityMap[person][activity] || 0) + 1;
    allPeople.add(person);
  });
  
  // Use the predefined activities list and sort people alphabetically
  const activities = allActivitiesList;
  const people = Array.from(allPeople).sort();
  
  // Create header row
  let headerRow = 1;
  summarySheet.getCell(`A${headerRow}`).value = 'NAME';
  summarySheet.getCell(`A${headerRow}`).font = { bold: true };
  summarySheet.getCell(`A${headerRow}`).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF1F4E78" },
  };
  summarySheet.getCell(`A${headerRow}`).font = { bold: true, color: { argb: "FFFFFFFF" } };
  
  // Add activity headers and Total header
  activities.forEach((activity, index) => {
    const colLetter = String.fromCharCode(65 + index + 1); // B, C, D, ...
    summarySheet.getCell(`${colLetter}${headerRow}`).value = activity;
    summarySheet.getCell(`${colLetter}${headerRow}`).font = { bold: true, color: { argb: "FFFFFFFF" } };
    summarySheet.getCell(`${colLetter}${headerRow}`).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FF1F4E78" },
    };
  });

  // Add Total header
  const headerTotalCol = String.fromCharCode(65 + activities.length + 1);
  summarySheet.getCell(`${headerTotalCol}${headerRow}`).value = "Total";
  summarySheet.getCell(`${headerTotalCol}${headerRow}`).font = { bold: true, color: { argb: "FFFFFFFF" } };
  summarySheet.getCell(`${headerTotalCol}${headerRow}`).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF1F4E78" },
  };
  
  // Add data rows for each person
  let dataRow = 2;
  people.forEach((person) => {
    // Add person name
    summarySheet.getCell(`A${dataRow}`).value = person;
    summarySheet.getCell(`A${dataRow}`).font = { bold: true };
    
    let personTotal = 0;
    
    // Add counts for each activity
    activities.forEach((activity, index) => {
      const colLetter = String.fromCharCode(65 + index + 1);
      const count = personActivityMap[person][activity] || 0;
      // Show blank if count is 0, otherwise show the count
      summarySheet.getCell(`${colLetter}${dataRow}`).value = count > 0 ? count : '';
      summarySheet.getCell(`${colLetter}${dataRow}`).alignment = { horizontal: 'center' };
      personTotal += count;
    });
    
    // Add person total
    const totalColLetter = String.fromCharCode(65 + activities.length + 1);
    summarySheet.getCell(`${totalColLetter}${dataRow}`).value = personTotal > 0 ? personTotal : '';
    summarySheet.getCell(`${totalColLetter}${dataRow}`).alignment = { horizontal: 'center' };
    summarySheet.getCell(`${totalColLetter}${dataRow}`).font = { bold: true };
    summarySheet.getCell(`${totalColLetter}${dataRow}`).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFFFFCC" },
    };
    
    dataRow++;
  });
  
  // Add Total Result row
  summarySheet.getCell(`A${dataRow}`).value = 'Total Result';
  summarySheet.getCell(`A${dataRow}`).font = { bold: true };
  summarySheet.getCell(`A${dataRow}`).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFFD966" },
  };
  
  // Calculate totals for each activity
  let grandTotal = 0;
  activities.forEach((activity, index) => {
    const colLetter = String.fromCharCode(65 + index + 1);
    const total = people.reduce((sum, person) => {
      return sum + (personActivityMap[person][activity] || 0);
    }, 0);
    grandTotal += total;
    
    // Show blank if total is 0, otherwise show the total
    summarySheet.getCell(`${colLetter}${dataRow}`).value = total > 0 ? total : '';
    summarySheet.getCell(`${colLetter}${dataRow}`).font = { bold: true };
    summarySheet.getCell(`${colLetter}${dataRow}`).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFFD966" },
    };
    summarySheet.getCell(`${colLetter}${dataRow}`).alignment = { horizontal: 'center' };
  });

  // Add grand total in Total column
  const totalColLetter = String.fromCharCode(65 + activities.length + 1);
  summarySheet.getCell(`${totalColLetter}${dataRow}`).value = grandTotal > 0 ? grandTotal : '';
  summarySheet.getCell(`${totalColLetter}${dataRow}`).font = { bold: true };
  summarySheet.getCell(`${totalColLetter}${dataRow}`).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFFFD966" },
  };
  summarySheet.getCell(`${totalColLetter}${dataRow}`).alignment = { horizontal: 'center' };
  
  // Set column widths
  summarySheet.getColumn('A').width = 25;
  activities.forEach((_, index) => {
    const colLetter = String.fromCharCode(65 + index + 1);
    summarySheet.getColumn(colLetter).width = 18;
  });
  const summaryTotalCol = String.fromCharCode(65 + activities.length + 1);
  summarySheet.getColumn(summaryTotalCol).width = 12;

  // Write file
  await workbook.xlsx.writeFile(filePath);
  return { success: true, count: reports.length };
}

async function importFromExcel(filePath) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(filePath);
  
  // Try to get the "Reports" worksheet, or use the first sheet
  let worksheet = workbook.getWorksheet("Reports");
  if (!worksheet && workbook.worksheets.length > 0) {
    worksheet = workbook.worksheets[0];
  }
  
  if (!worksheet) {
    throw new Error("No worksheet found in the Excel file.");
  }

  let importedCount = 0;
  let errorCount = 0;
  const errors = [];

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return; // Skip header row

    try {
      const data = {
        name: row.getCell(2).value,           // Column B
        activityName: row.getCell(3).value,  // Column C
        editedIn: row.getCell(4).value || "",// Column D
        totalNumber: row.getCell(5).value || 0, // Column E
        idNo: row.getCell(6).value,          // Column F
        month: row.getCell(7).value,         // Column G
      };

      createReport(data);
      importedCount++;
    } catch (error) {
      errorCount++;
      errors.push(`Row ${rowNumber}: ${error.message}`);
    }
  });

  return { importedCount, errorCount, errors };
}

function getAuditLogs(filters = {}) {
  const where = [];
  const args = {};

  if (filters.operation) {
    where.push("operation = @operation");
    args.operation = filters.operation;
  }
  if (filters.reportId) {
    where.push("report_id = @reportId");
    args.reportId = filters.reportId;
  }
  if (filters.startDate) {
    where.push("timestamp >= @startDate");
    args.startDate = filters.startDate;
  }
  if (filters.endDate) {
    where.push("timestamp <= @endDate");
    args.endDate = filters.endDate;
  }

  const sql = `
    SELECT id, operation, report_id as reportId, old_data as oldData, new_data as newData, timestamp, status
    FROM audit_logs
    ${where.length ? `WHERE ${where.join(" AND ")}` : ""}
    ORDER BY timestamp DESC
    LIMIT @limit OFFSET @offset
  `;
  
  const limit = filters.limit || 1000;
  const offset = (filters.page || 0) * limit;
  args.limit = limit;
  args.offset = offset;

  return db.prepare(sql).all(args);
}

function getAuditLogStats() {
  const stats = db.prepare(`
    SELECT 
      COUNT(*) as totalLogs,
      COUNT(DISTINCT report_id) as affectedReports,
      operation,
      status,
      DATE(timestamp) as date,
      COUNT(*) as count
    FROM audit_logs
    GROUP BY operation, status, DATE(timestamp)
  `).all();
  
  return stats;
}

async function exportAuditLogs(filePath) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet("Audit Logs");

  // Get all audit logs
  const auditLogs = db.prepare(`
    SELECT id, operation, report_id, old_data, new_data, timestamp, status
    FROM audit_logs
    ORDER BY timestamp DESC
  `).all();

  // Add headers
  worksheet.columns = [
    { header: "Log ID", key: "id", width: 10 },
    { header: "Operation", key: "operation", width: 12 },
    { header: "Report ID", key: "reportId", width: 12 },
    { header: "Timestamp", key: "timestamp", width: 20 },
    { header: "Status", key: "status", width: 12 },
    { header: "Old Data", key: "oldData", width: 40 },
    { header: "New Data", key: "newData", width: 40 },
  ];

  // Style header row
  worksheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  worksheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF1F4E78" },
  };

  // Add rows
  auditLogs.forEach((log) => {
    worksheet.addRow({
      id: log.id,
      operation: log.operation,
      reportId: log.report_id,
      timestamp: log.timestamp,
      status: log.status,
      oldData: log.old_data,
      newData: log.new_data,
    });
  });

  // Write file
  await workbook.xlsx.writeFile(filePath);
  return { success: true, count: auditLogs.length };
}

module.exports = {
  initDatabase,
  getReports,
  createReport,
  updateReport,
  deleteReport,
  exportToExcel,
  exportSummaryOnly,
  importFromExcel,
  auditLog,
  getAuditLogs,
  getAuditLogStats,
  exportAuditLogs,
};
