/**
 * Custom method handler: getStats
 *
 * Convention: export a function named handle_<actionName> that receives:
 *   - body: parsed request body
 *   - db: DBV2 instance
 *   - logger: logger instance
 *   - user: (optional, if RBAC enabled) { email, role, id }
 *
 * Must return a GoogleAppsScript.Content.TextOutput (use jsonResponse()).
 *
 * Declared in customMethods.json, handler files live in overrides/.
 * Request: POST { "action": "getStats", "apiKey": "..." }
 */
function handle_getStats(body: any, db: any, logger: any, user?: any): GoogleAppsScript.Content.TextOutput {
  // Example: count rows in all tables
  const schema = typeof DB_SCHEMA !== 'undefined' ? DB_SCHEMA : {};
  const stats: Record<string, number> = {};

  for (const tableName of Object.keys(schema)) {
    const table = db.table(tableName);
    if (table) {
      const result = table.list({});
      stats[tableName] = result?.data?.length || 0;
    }
  }

  return jsonResponse({ stats });
}
