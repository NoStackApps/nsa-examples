/**
 * System functions and table triggers for sheets-deployer.
 *
 * System (always included):
 *   - refreshTableCache: Mandatory — keeps __sys__tables__ cache warm
 *
 * Table triggers (defined per table in tables.json → "triggers"):
 *   - rebuildSearchIndex: Rebuild full-text search index in system spreadsheet
 *
 * Table trigger config example in tables.json:
 *   "contents": {
 *     "triggers": [
 *       { "function": "rebuildSearchIndex", "type": "time", "interval": "hours", "every": 6 }
 *     ]
 *   }
 */

// ── System (mandatory) ──────────────────────

/**
 * Refresh the __sys__tables__ cache.
 * Always deployed — keeps table metadata cache warm so reads are fast.
 * Set up automatically during create; runs on a 1-hour interval.
 */
function refreshTableCache(): void {
  const logger = typeof GASLoggerV2 !== 'undefined'
    ? new GASLoggerV2(DEPLOYER_CONFIG.name, null, LOGGING_VERBOSITY_LEVEL, '')
    : { info: () => {}, warn: () => {}, error: () => {}, debug: () => {}, getTraceId: () => '' };

  const tables = typeof DB_SCHEMA !== 'undefined' ? DB_SCHEMA : {};
  const db = new DBV2({
    name: DEPLOYER_CONFIG.name,
    systemSpreadsheetId: DEPLOYER_CONFIG.systemSpreadsheetId,
    tables,
    loggingVerbosity: DEPLOYER_CONFIG.loggingVerbosity
  } as DBConfigV2, logger);

  try {
    db.refreshCache();
    logger.info('refreshTableCache', 'Cache refreshed successfully');
  } catch (err: any) {
    logger.error(err);
  }
}

// ── Table triggers (optional) ───────────────

/**
 * Rebuild the full-text search index.
 *
 * Creates/updates a __search_index__ sheet in the system spreadsheet
 * with flattened text from all searchable fields across all tables.
 * Enables fast keyword search without scanning every row.
 */
function rebuildSearchIndex(): void {
  const logger = typeof GASLoggerV2 !== 'undefined'
    ? new GASLoggerV2(DEPLOYER_CONFIG.name, null, LOGGING_VERBOSITY_LEVEL, '')
    : { info: () => {}, warn: () => {}, error: () => {}, debug: () => {}, getTraceId: () => '' };

  const tables = typeof DB_SCHEMA !== 'undefined' ? DB_SCHEMA : {};
  const db = new DBV2({
    name: DEPLOYER_CONFIG.name,
    systemSpreadsheetId: DEPLOYER_CONFIG.systemSpreadsheetId,
    tables,
    loggingVerbosity: DEPLOYER_CONFIG.loggingVerbosity
  } as DBConfigV2, logger);

  const indexRows: any[][] = [['entity_type', 'entity_id', 'text']];
  let totalIndexed = 0;

  for (const [tableName, tableDef] of Object.entries(tables) as any) {
    try {
      const table = db.table(tableName);
      if (!table) continue;

      const schema = tableDef.schema || {};
      const textFields = Object.keys(schema).filter(f =>
        schema[f].type === 'string' && !f.startsWith('__')
      );

      if (textFields.length === 0) continue;

      const result = table.list({ filters: { __archived: false } });
      const rows = result?.data || [];

      for (const row of rows) {
        const textParts = textFields.map(f => row[f] || '').filter(Boolean);
        if (textParts.length > 0) {
          indexRows.push([tableName, row.id, textParts.join(' ')]);
          totalIndexed++;
        }
      }
    } catch (err: any) {
      logger.warn('rebuildSearchIndex', `Error indexing ${tableName}`, { error: String(err) });
    }
  }

  try {
    const ss = SpreadsheetApp.openById(DEPLOYER_CONFIG.systemSpreadsheetId);
    let sheet = ss.getSheetByName('__search_index__');
    if (!sheet) {
      sheet = ss.insertSheet('__search_index__');
    }
    sheet.clearContents();
    if (indexRows.length > 0) {
      sheet.getRange(1, 1, indexRows.length, 3).setValues(indexRows);
    }
  } catch (err: any) {
    logger.warn('rebuildSearchIndex', 'Failed to write search index', { error: String(err) });
  }

  logger.info('rebuildSearchIndex', `Indexed ${totalIndexed} record(s) from ${Object.keys(tables).length} table(s)`);
}
