import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { DatabaseSync } from 'node:sqlite';
import { computeWorkbookDiff } from '../shared/excelUtils.js';

const USER_COLORS = [
  '#0F766E',
  '#2563EB',
  '#7C3AED',
  '#D97706',
  '#DB2777',
  '#059669',
  '#DC2626',
  '#4F46E5',
];

export function hashPassword(password) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(String(password), salt, 64).toString('hex');
  return `${salt}:${hash}`;
}

export function verifyPassword(password, storedHash) {
  if (!storedHash || !storedHash.includes(':')) return false;
  const [salt, keyHex] = storedHash.split(':');
  const derived = crypto.scryptSync(String(password), salt, 64);
  const storedBuf = Buffer.from(keyHex, 'hex');
  if (derived.length !== storedBuf.length) return false;
  return crypto.timingSafeEqual(derived, storedBuf);
}

export function hashToken(token) {
  return crypto.createHash('sha256').update(String(token)).digest('hex');
}

export function pickUserColor(index = 0) {
  return USER_COLORS[Math.abs(index) % USER_COLORS.length];
}

export function createDatabase(dbPath = path.join(process.cwd(), 'data', 'sheetvault.db'), options = {}) {
  const isMemory = dbPath === ':memory:';
  if (!isMemory) {
    fs.mkdirSync(path.dirname(dbPath), { recursive: true });
  }

  const db = new DatabaseSync(dbPath);
  db.exec('PRAGMA foreign_keys = ON;');
  if (!isMemory) {
    db.exec('PRAGMA journal_mode = WAL;');
  }

  db.exec(`
    CREATE TABLE IF NOT EXISTS users (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      user_id TEXT NOT NULL UNIQUE COLLATE NOCASE,
      display_name TEXT NOT NULL,
      role TEXT NOT NULL DEFAULT 'editor' CHECK(role IN ('admin', 'editor', 'viewer')),
      password_hash TEXT NOT NULL,
      color TEXT NOT NULL DEFAULT '#2563EB',
      is_active INTEGER NOT NULL DEFAULT 1,
      created_at TEXT NOT NULL,
      last_login_at TEXT
    );

    CREATE TABLE IF NOT EXISTS sessions (
      token_hash TEXT PRIMARY KEY,
      user_id TEXT NOT NULL,
      created_at TEXT NOT NULL,
      expires_at TEXT NOT NULL,
      FOREIGN KEY (user_id) REFERENCES users(user_id) ON DELETE CASCADE
    );

    CREATE TABLE IF NOT EXISTS workbooks (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      description TEXT NOT NULL DEFAULT '',
      original_filename TEXT,
      created_by TEXT NOT NULL,
      created_at TEXT NOT NULL,
      updated_by TEXT NOT NULL,
      updated_by_name TEXT NOT NULL,
      updated_at TEXT NOT NULL,
      current_version_num INTEGER NOT NULL DEFAULT 1,
      is_archived INTEGER NOT NULL DEFAULT 0
    );

    CREATE TABLE IF NOT EXISTS workbook_versions (
      id TEXT PRIMARY KEY,
      workbook_id TEXT NOT NULL,
      version_num INTEGER NOT NULL,
      parent_version_num INTEGER,
      restored_from_version_num INTEGER,
      commit_message TEXT NOT NULL DEFAULT '',
      created_by TEXT NOT NULL,
      created_by_name TEXT NOT NULL,
      created_at TEXT NOT NULL,
      snapshot_json TEXT NOT NULL,
      stats_json TEXT NOT NULL,
      FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE,
      UNIQUE (workbook_id, version_num)
    );

    CREATE TABLE IF NOT EXISTS cell_edits (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      workbook_id TEXT NOT NULL,
      version_id TEXT NOT NULL,
      version_num INTEGER NOT NULL,
      sheet_name TEXT NOT NULL,
      cell_ref TEXT NOT NULL,
      row_idx INTEGER NOT NULL,
      col_idx INTEGER NOT NULL,
      change_type TEXT NOT NULL CHECK(change_type IN ('added', 'modified', 'deleted')),
      old_value TEXT,
      new_value TEXT,
      edited_by TEXT NOT NULL,
      edited_by_name TEXT NOT NULL,
      edited_at TEXT NOT NULL,
      FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE,
      FOREIGN KEY (version_id) REFERENCES workbook_versions(id) ON DELETE CASCADE
    );

    CREATE TABLE IF NOT EXISTS workbook_permissions (
      workbook_id TEXT NOT NULL,
      user_id TEXT NOT NULL,
      permission TEXT NOT NULL DEFAULT 'read' CHECK(permission IN ('read', 'edit')),
      granted_by TEXT NOT NULL,
      granted_at TEXT NOT NULL,
      PRIMARY KEY (workbook_id, user_id),
      FOREIGN KEY (workbook_id) REFERENCES workbooks(id) ON DELETE CASCADE,
      FOREIGN KEY (user_id) REFERENCES users(user_id) ON DELETE CASCADE
    );

    CREATE INDEX IF NOT EXISTS idx_versions_workbook ON workbook_versions(workbook_id, version_num);
    CREATE INDEX IF NOT EXISTS idx_edits_workbook_version ON cell_edits(workbook_id, version_num);
    CREATE INDEX IF NOT EXISTS idx_edits_cell ON cell_edits(workbook_id, sheet_name, cell_ref);
    CREATE INDEX IF NOT EXISTS idx_perms_user ON workbook_permissions(user_id, workbook_id);
  `);

  if (options.seed !== false) {
    seedInitialData(db, options);
  }

  return db;
}

function seedInitialData(db, options = {}) {
  const userCount = db.prepare('SELECT COUNT(*) AS count FROM users').get().count;
  const now = new Date().toISOString();

  if (userCount === 0) {
    const insertUser = db.prepare(`
      INSERT INTO users (user_id, display_name, role, password_hash, color, is_active, created_at)
      VALUES (?, ?, ?, ?, ?, 1, ?)
    `);

    insertUser.run('admin', 'System Admin', 'admin', hashPassword('admin123'), '#0F766E', now);
    insertUser.run('user1', 'Priya Sharma', 'editor', hashPassword('pass123'), '#2563EB', now);
    insertUser.run('user2', 'Rahul Verma', 'editor', hashPassword('pass123'), '#7C3AED', now);
    insertUser.run('viewer', 'Audit Viewer', 'viewer', hashPassword('pass123'), '#D97706', now);
  }

  if (options.seedSampleWorkbook === false) return;

  const wbCount = db.prepare('SELECT COUNT(*) AS count FROM workbooks').get().count;
  if (wbCount === 0) {
    const t1 = new Date(Date.now() - 1000 * 60 * 120).toISOString(); // 2 hours ago
    const t2 = new Date(Date.now() - 1000 * 60 * 25).toISOString();  // 25 mins ago

    const wbId = crypto.randomUUID();
    const v1Id = crypto.randomUUID();
    const v2Id = crypto.randomUUID();

    const makeCell = (v, editedBy, editedByName, editedAt, versionNum) => ({
      v,
      editedBy,
      editedByName,
      editedAt,
      versionNum,
    });

    const v1Snapshot = {
      sheets: [
        {
          id: 'sheet-sales',
          name: 'Q4 Sales',
          colWidths: { 0: 170, 1: 130, 2: 110, 3: 110, 4: 130, 5: 190 },
          cells: {
            A1: makeCell('Product Name', 'admin', 'System Admin', t1, 1),
            B1: makeCell('Region', 'admin', 'System Admin', t1, 1),
            C1: makeCell('Units Sold', 'admin', 'System Admin', t1, 1),
            D1: makeCell('Unit Price', 'admin', 'System Admin', t1, 1),
            E1: makeCell('Total Revenue', 'admin', 'System Admin', t1, 1),
            F1: makeCell('Owner Notes', 'admin', 'System Admin', t1, 1),

            A2: makeCell('Enterprise Suite', 'admin', 'System Admin', t1, 1),
            B2: makeCell('North', 'admin', 'System Admin', t1, 1),
            C2: makeCell(24, 'admin', 'System Admin', t1, 1),
            D2: makeCell(450, 'admin', 'System Admin', t1, 1),
            E2: makeCell('=C2*D2', 'admin', 'System Admin', t1, 1),
            F2: makeCell('Annual renewal contract', 'admin', 'System Admin', t1, 1),

            A3: makeCell('Cloud Backup Pro', 'admin', 'System Admin', t1, 1),
            B3: makeCell('West', 'admin', 'System Admin', t1, 1),
            C3: makeCell(40, 'admin', 'System Admin', t1, 1),
            D3: makeCell(120, 'admin', 'System Admin', t1, 1),
            E3: makeCell('=C3*D3', 'admin', 'System Admin', t1, 1),
            F3: makeCell('Standard tier', 'admin', 'System Admin', t1, 1),

            A4: makeCell('Analytics Add-on', 'admin', 'System Admin', t1, 1),
            B4: makeCell('South', 'admin', 'System Admin', t1, 1),
            C4: makeCell(15, 'admin', 'System Admin', t1, 1),
            D4: makeCell(200, 'admin', 'System Admin', t1, 1),
            E4: makeCell('=C4*D4', 'admin', 'System Admin', t1, 1),
            F4: makeCell('Pending approval', 'admin', 'System Admin', t1, 1),

            A5: makeCell('Grand Total', 'admin', 'System Admin', t1, 1),
            C5: makeCell('=SUM(C2:C4)', 'admin', 'System Admin', t1, 1),
            E5: makeCell('=SUM(E2:E4)', 'admin', 'System Admin', t1, 1),
          },
        },
        {
          id: 'sheet-targets',
          name: 'Targets',
          colWidths: { 0: 150, 1: 140, 2: 140 },
          cells: {
            A1: makeCell('Region', 'admin', 'System Admin', t1, 1),
            B1: makeCell('Q4 Target', 'admin', 'System Admin', t1, 1),
            C1: makeCell('Manager', 'admin', 'System Admin', t1, 1),
            A2: makeCell('North', 'admin', 'System Admin', t1, 1),
            B2: makeCell(12000, 'admin', 'System Admin', t1, 1),
            C2: makeCell('Priya Sharma', 'admin', 'System Admin', t1, 1),
            A3: makeCell('West', 'admin', 'System Admin', t1, 1),
            B3: makeCell(6500, 'admin', 'System Admin', t1, 1),
            C3: makeCell('Rahul Verma', 'admin', 'System Admin', t1, 1),
          },
        },
      ],
    };

    const v2Snapshot = structuredClone(v1Snapshot);
    const editTime1 = new Date(Date.now() - 1000 * 60 * 26).toISOString();
    const editTime2 = new Date(Date.now() - 1000 * 60 * 25).toISOString();

    // user1 modified C2, F4, and added row 5 -> moved Grand Total to row 6 & added row 5 product
    v2Snapshot.sheets[0].cells.C2 = makeCell(32, 'user1', 'Priya Sharma', editTime1, 2);
    v2Snapshot.sheets[0].cells.F4 = makeCell('Approved by Finance', 'user1', 'Priya Sharma', editTime1, 2);
    v2Snapshot.sheets[0].cells.A5 = makeCell('Security Shield', 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.B5 = makeCell('East', 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.C5 = makeCell(18, 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.D5 = makeCell(300, 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.E5 = makeCell('=C5*D5', 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.F5 = makeCell('New Q4 launch', 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.A6 = makeCell('Grand Total', 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.C6 = makeCell('=SUM(C2:C5)', 'user1', 'Priya Sharma', editTime2, 2);
    v2Snapshot.sheets[0].cells.E6 = makeCell('=SUM(E2:E5)', 'user1', 'Priya Sharma', editTime2, 2);

    const diffV2 = computeWorkbookDiff(v1Snapshot, v2Snapshot, {
      editedBy: 'user1',
      editedByName: 'Priya Sharma',
      editedAt: t2,
    });

    db.prepare(`
      INSERT INTO workbooks (id, name, description, original_filename, created_by, created_at, updated_by, updated_by_name, updated_at, current_version_num)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 2)
    `).run(
      wbId,
      'Q4_Sales_Tracker.xlsx',
      'Sample multi-sheet sales workbook demonstrating version highlights & edit timestamps',
      'Q4_Sales_Tracker.xlsx',
      'admin',
      t1,
      'user1',
      'Priya Sharma',
      t2
    );

    const v1Stats = { added: 0, modified: 0, deleted: 0, totalChanged: 0, initialUpload: true };
    db.prepare(`
      INSERT INTO workbook_versions (id, workbook_id, version_num, parent_version_num, commit_message, created_by, created_by_name, created_at, snapshot_json, stats_json)
      VALUES (?, ?, 1, NULL, ?, 'admin', 'System Admin', ?, ?, ?)
    `).run(v1Id, wbId, 'Initial workbook created', t1, JSON.stringify(v1Snapshot), JSON.stringify(v1Stats));

    db.prepare(`
      INSERT INTO workbook_versions (id, workbook_id, version_num, parent_version_num, commit_message, created_by, created_by_name, created_at, snapshot_json, stats_json)
      VALUES (?, ?, 2, 1, ?, 'user1', 'Priya Sharma', ?, ?, ?)
    `).run(
      v2Id,
      wbId,
      'Updated Enterprise units, approved Analytics add-on, and added Security Shield row',
      t2,
      JSON.stringify(v2Snapshot),
      JSON.stringify(diffV2.stats)
    );

    const insertEdit = db.prepare(`
      INSERT INTO cell_edits (workbook_id, version_id, version_num, sheet_name, cell_ref, row_idx, col_idx, change_type, old_value, new_value, edited_by, edited_by_name, edited_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);

    for (const c of diffV2.changes) {
      insertEdit.run(
        wbId,
        v2Id,
        2,
        c.sheetName,
        c.cellRef,
        c.rowIdx,
        c.colIdx,
        c.changeType,
        c.oldValue === null ? null : String(c.oldValue),
        c.newValue === null ? null : String(c.newValue),
        c.editedBy,
        c.editedByName,
        c.editedAt
      );
    }

    const insertPerm = db.prepare(`
      INSERT INTO workbook_permissions (workbook_id, user_id, permission, granted_by, granted_at)
      VALUES (?, ?, ?, 'admin', ?)
    `);
    insertPerm.run(wbId, 'user1', 'edit', t1);
    insertPerm.run(wbId, 'viewer', 'read', t1);
  }
}
