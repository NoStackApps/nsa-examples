/**
 * DB DDL V2 - Schema provisioning (DDL) for Google Sheets databases
 *
 * Provides CREATE TABLE / SHOW TABLES / DESCRIBE / DROP TABLE / SYNC SCHEMA
 * operations for Google Sheets, treating sheets as tables and row 1 as headers.
 *
 * Usage via clasp run:
 *   clasp run ddlCreateSpreadsheet --params '[{"name":"my-db"}]'
 *   clasp run ddlProvisionTables --params '[{"spreadsheetId":"...","tables":{...}}]'
 *   clasp run ddlShowTables --params '[{"spreadsheetId":"..."}]'
 *   clasp run ddlDescribeTable --params '[{"spreadsheetId":"...","table":"users"}]'
 *   clasp run ddlDropTable --params '[{"spreadsheetId":"...","table":"users"}]'
 *   clasp run ddlSyncSchema --params '[{"spreadsheetId":"...","tables":{...}}]'
 */

// Declare dependencies
declare class GASLoggerV2 {
  info(source: string, message: string, context: any): void;
  warn(source: string, message: string, context: any): void;
  debug(source: string, message: string, context: any): void;
}

// ── Constants ─────────────────────────────

const DDL_SYS_TABLES_SHEET = '__sys__tables__';
const DDL_SYS_TABLES_HEADERS = ['id', 'table_name', 'spreadsheet_id', 'counter', 'last_update', 'last_update_hash', '__audit', '__archived'];

// ── Types ─────────────────────────────────

interface DDLCreateSpreadsheetResult {
  spreadsheetId: string;
  url: string;
  name: string;
}

interface DDLTableResult {
  name: string;
  spreadsheetId: string;
  status: 'created' | 'exists' | 'skipped';
  columns?: number;
  reason?: string;
}

interface DDLProvisionResult {
  tables: DDLTableResult[];
}

interface DDLShowTablesEntry {
  name: string;
  rows: number;
  columns: number;
}

interface DDLDescribeResult {
  table: string;
  columns: string[];
  rowCount: number;
}

interface DDLSyncResult {
  created: { name: string; spreadsheetId: string; columns: number }[];
  existing: { name: string; spreadsheetId: string }[];
  drift: { name: string; spreadsheetId: string; missing: string[]; extra: string[] }[];
}

// ── Core DDL Class ────────────────────────

class DBDDLV2 {
  private logger: GASLoggerV2 | null;

  constructor(logger?: GASLoggerV2 | null) {
    this.logger = logger || null;
  }

  /**
   * Create a new Google Spreadsheet and initialize it with __sys__tables__
   */
  createSpreadsheet(name: string): DDLCreateSpreadsheetResult {
    if (!name) throw new Error('Missing "name" parameter');

    const ss = SpreadsheetApp.create(name);
    const spreadsheetId = ss.getId();
    const url = ss.getUrl();

    // Initialize sys tables, then remove default Sheet1
    this.ensureSysTablesSheet(ss);
    const defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet) {
      ss.deleteSheet(defaultSheet);
    }

    this.logger?.info('DBDDLV2.createSpreadsheet', `Created spreadsheet "${name}"`, { spreadsheetId });

    return { spreadsheetId, url, name };
  }

  /**
   * Provision tables from a DBConfigV2-shaped tables object.
   * Creates sheets with headers + __sys__tables__ entries for each table.
   */
  /**
   * Provision a single table as its own spreadsheet inside the given folder.
   * Spreadsheet name: project_name__table_name__env_name
   * Sheet name inside = tableName
   */
  provisionTable(
    systemSs: GoogleAppsScript.Spreadsheet.Spreadsheet,
    folder: GoogleAppsScript.Drive.Folder,
    projectName: string,
    envName: string,
    tableName: string,
    schema: Record<string, any>
  ): DDLTableResult {
    const headers = Object.keys(schema);

    // Spreadsheet name: project_name__table_name__env_name
    const spreadsheetName = `${projectName}__${tableName}__${envName}`;
    const ss = SpreadsheetApp.create(spreadsheetName);
    const spreadsheetId = ss.getId();

    // Move into the Drive folder
    const file = DriveApp.getFileById(spreadsheetId);
    folder.addFile(file);
    DriveApp.getRootFolder().removeFile(file);

    // Rename default Sheet1 to tableName
    const sheet = ss.getSheets()[0];
    sheet.setName(tableName);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');

    // Trim extra columns (default 26 → schema column count)
    const maxCols = sheet.getMaxColumns();
    if (maxCols > headers.length) {
      sheet.deleteColumns(headers.length + 1, maxCols - headers.length);
    }

    // Trim extra rows (default 1000 → just the header row)
    const maxRows = sheet.getMaxRows();
    if (maxRows > 1) {
      sheet.deleteRows(2, maxRows - 1);
    }

    // Register in __sys__tables__ on the system spreadsheet
    this.registerInSysTables(systemSs, tableName, spreadsheetId);

    this.logger?.info('DBDDLV2.provisionTable', `Created spreadsheet "${tableName}" with ${headers.length} columns`, { spreadsheetId });
    return { name: tableName, spreadsheetId, status: 'created', columns: headers.length };
  }

  /**
   * Provision tables from a DBConfigV2-shaped tables object (legacy — all in one spreadsheet).
   */
  provisionTables(spreadsheetId: string, tables: Record<string, any>): DDLProvisionResult {
    if (!spreadsheetId) throw new Error('Missing "spreadsheetId" parameter');
    if (!tables || typeof tables !== 'object') throw new Error('Missing or invalid "tables" parameter');

    const ss = SpreadsheetApp.openById(spreadsheetId);
    this.ensureSysTablesSheet(ss);

    const results: DDLTableResult[] = [];

    for (const [tableName, tableConfig] of Object.entries(tables)) {
      const schema = tableConfig.schema;

      if (!schema) {
        this.logger?.warn('DBDDLV2.provisionTables', `Table "${tableName}" has no schema, skipping`, {});
        results.push({ name: tableName, spreadsheetId, status: 'skipped', reason: 'no schema' });
        continue;
      }

      let sheet = ss.getSheetByName(tableName);
      if (sheet) {
        this.logger?.info('DBDDLV2.provisionTables', `Sheet "${tableName}" already exists, skipping`, {});
        results.push({ name: tableName, spreadsheetId, status: 'exists' });
        continue;
      }

      sheet = ss.insertSheet(tableName);
      const headers = Object.keys(schema);
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  
      const maxCols = sheet.getMaxColumns();
      if (maxCols > headers.length) {
        sheet.deleteColumns(headers.length + 1, maxCols - headers.length);
      }

      const maxRows = sheet.getMaxRows();
      if (maxRows > 1) {
        sheet.deleteRows(2, maxRows - 1);
      }

      this.registerInSysTables(ss, tableName, spreadsheetId);

      this.logger?.info('DBDDLV2.provisionTables', `Created sheet "${tableName}" with ${headers.length} columns`, {});
      results.push({ name: tableName, spreadsheetId, status: 'created', columns: headers.length });
    }

    return { tables: results };
  }

  /**
   * List all sheets in a spreadsheet with row/column counts
   */
  showTables(spreadsheetId: string): { tables: DDLShowTablesEntry[] } {
    if (!spreadsheetId) throw new Error('Missing "spreadsheetId" parameter');

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheets = ss.getSheets();

    const tables = sheets.map(sheet => {
      const name = sheet.getName();
      const rows = Math.max(0, sheet.getLastRow() - 1);
      const columns = sheet.getLastColumn();
      return { name, rows, columns };
    });

    return { tables };
  }

  /**
   * Describe a specific table — returns headers and row count
   */
  describeTable(spreadsheetId: string, table: string): DDLDescribeResult {
    if (!spreadsheetId) throw new Error('Missing "spreadsheetId" parameter');
    if (!table) throw new Error('Missing "table" parameter');

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName(table);

    if (!sheet) {
      throw new Error(`Sheet "${table}" not found`);
    }

    const lastCol = sheet.getLastColumn();
    if (lastCol === 0) {
      return { table, columns: [], rowCount: 0 };
    }

    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    const rowCount = Math.max(0, sheet.getLastRow() - 1);

    return { table, columns: headers, rowCount };
  }

  /**
   * Drop a table (delete the sheet) and unregister from __sys__tables__
   */
  dropTable(spreadsheetId: string, table: string): { dropped: string } {
    if (!spreadsheetId) throw new Error('Missing "spreadsheetId" parameter');
    if (!table) throw new Error('Missing "table" parameter');

    if (table === DDL_SYS_TABLES_SHEET) {
      throw new Error('Cannot drop system metadata sheet');
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName(table);

    if (!sheet) {
      throw new Error(`Sheet "${table}" not found`);
    }

    this.unregisterFromSysTables(ss, table);
    ss.deleteSheet(sheet);

    this.logger?.info('DBDDLV2.dropTable', `Dropped sheet "${table}"`, { spreadsheetId });

    return { dropped: table };
  }

  /**
   * Sync schema — provisions missing tables, reports drift on existing ones
   */
  syncSchema(spreadsheetId: string, tables: Record<string, any>): DDLSyncResult {
    if (!spreadsheetId) throw new Error('Missing "spreadsheetId" parameter');
    if (!tables || typeof tables !== 'object') throw new Error('Missing or invalid "tables" parameter');

    const ss = SpreadsheetApp.openById(spreadsheetId);
    this.ensureSysTablesSheet(ss);

    const created: DDLSyncResult['created'] = [];
    const existing: DDLSyncResult['existing'] = [];
    const drift: DDLSyncResult['drift'] = [];

    for (const [tableName, tableConfig] of Object.entries(tables)) {
      const schema = tableConfig.schema;
      if (!schema) continue;

      const expectedHeaders = Object.keys(schema);
      const sheet = ss.getSheetByName(tableName);

      if (!sheet) {
        // Create missing sheet — trim to exact schema size
        const newSheet = ss.insertSheet(tableName);
        newSheet.getRange(1, 1, 1, expectedHeaders.length).setValues([expectedHeaders]);
        newSheet.getRange(1, 1, 1, expectedHeaders.length).setFontWeight('bold');
        const syncMaxCols = newSheet.getMaxColumns();
        if (syncMaxCols > expectedHeaders.length) {
          newSheet.deleteColumns(expectedHeaders.length + 1, syncMaxCols - expectedHeaders.length);
        }
        const syncMaxRows = newSheet.getMaxRows();
        if (syncMaxRows > 1) {
          newSheet.deleteRows(2, syncMaxRows - 1);
        }
        this.registerInSysTables(ss, tableName, spreadsheetId);

        created.push({ name: tableName, spreadsheetId, columns: expectedHeaders.length });
        continue;
      }

      // Sheet exists — check for drift
      const lastCol = sheet.getLastColumn();
      const actualHeaders = lastCol > 0
        ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String)
        : [];

      const missing = expectedHeaders.filter(h => !actualHeaders.includes(h));
      const extra = actualHeaders.filter(h => !expectedHeaders.includes(h));

      if (missing.length > 0 || extra.length > 0) {
        drift.push({ name: tableName, spreadsheetId, missing, extra });
      } else {
        existing.push({ name: tableName, spreadsheetId });
      }
    }

    return { created, existing, drift };
  }

  // ── Internal helpers ──────────────────────

  private ensureSysTablesSheet(ss: GoogleAppsScript.Spreadsheet.Spreadsheet): GoogleAppsScript.Spreadsheet.Sheet {
    let sheet = ss.getSheetByName(DDL_SYS_TABLES_SHEET);
    if (sheet) return sheet;

    sheet = ss.insertSheet(DDL_SYS_TABLES_SHEET);
    sheet.getRange(1, 1, 1, DDL_SYS_TABLES_HEADERS.length).setValues([DDL_SYS_TABLES_HEADERS]);
    sheet.getRange(1, 1, 1, DDL_SYS_TABLES_HEADERS.length).setFontWeight('bold');

    // Trim to exact size
    const sysCols = sheet.getMaxColumns();
    if (sysCols > DDL_SYS_TABLES_HEADERS.length) {
      sheet.deleteColumns(DDL_SYS_TABLES_HEADERS.length + 1, sysCols - DDL_SYS_TABLES_HEADERS.length);
    }
    const sysRows = sheet.getMaxRows();
    if (sysRows > 1) {
      sheet.deleteRows(2, sysRows - 1);
    }

    this.logger?.info('DBDDLV2.ensureSysTablesSheet', 'Created __sys__tables__ metadata sheet', {});

    return sheet;
  }

  private registerInSysTables(
    ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
    tableName: string,
    spreadsheetId: string
  ): void {
    const sysSheet = ss.getSheetByName(DDL_SYS_TABLES_SHEET);
    if (!sysSheet) return;

    const id = Utilities.getUuid();
    // Columns: id, table_name, spreadsheet_id, counter, last_update, last_update_hash, __audit, __archived
    const row = [id, tableName, spreadsheetId, 0, '', '', '', false];
    sysSheet.appendRow(row);

    this.logger?.info('DBDDLV2.registerInSysTables', `Registered "${tableName}" in __sys__tables__`, {});
  }

  private unregisterFromSysTables(
    ss: GoogleAppsScript.Spreadsheet.Spreadsheet,
    tableName: string
  ): void {
    const sysSheet = ss.getSheetByName(DDL_SYS_TABLES_SHEET);
    if (!sysSheet) return;

    const data = sysSheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][1] === tableName) { // column B = table_name
        sysSheet.deleteRow(i + 1);
        this.logger?.info('DBDDLV2.unregisterFromSysTables', `Removed "${tableName}" from __sys__tables__`, {});
        return;
      }
    }
  }
}
