import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import express from 'express';
import {
  hashPassword,
  verifyPassword,
  pickUserColor,
} from './db.js';
import {
  SESSION_COOKIE_NAME,
  createSession,
  deleteSession,
  attachAuthMiddleware,
  requireAuth,
  requireEditor,
  requireAdmin,
} from './auth.js';
import { parseUploadedSpreadsheet, exportSnapshotToXlsx } from './excelIO.js';
import {
  computeWorkbookDiff,
  formatCellRef,
  normalizeRawInput,
} from '../shared/excelUtils.js';

function buildTemplateSnapshot(templateKey, user, timestamp) {
  const mk = (v) => ({
    v,
    editedBy: user.userId,
    editedByName: user.displayName,
    editedAt: timestamp,
    versionNum: 1,
  });

  if (templateKey === 'inventory') {
    return {
      sheets: [
        {
          id: 'sheet-inventory',
          name: 'Inventory',
          colWidths: { 0: 110, 1: 190, 2: 130, 3: 100, 4: 110, 5: 130, 6: 130 },
          cells: {
            A1: mk('SKU'),
            B1: mk('Item Name'),
            C1: mk('Category'),
            D1: mk('In Stock'),
            E1: mk('Unit Cost'),
            F1: mk('Stock Value'),
            G1: mk('Reorder Status'),
            A2: mk('SKU-101'),
            B2: mk('Wireless Barcode Scanner'),
            C2: mk('Hardware'),
            D2: mk(42),
            E2: mk(68),
            F2: mk('=D2*E2'),
            G2: mk('=IF(D2<15,"Reorder","OK")'),
            A3: mk('SKU-102'),
            B3: mk('Thermal Label Roll (500)'),
            C3: mk('Supplies'),
            D3: mk(10),
            E3: mk(14.5),
            F3: mk('=D3*E3'),
            G3: mk('=IF(D3<15,"Reorder","OK")'),
            A4: mk('SKU-103'),
            B4: mk('Packing Tape Case'),
            C4: mk('Packaging'),
            D4: mk(28),
            E4: mk(22),
            F4: mk('=D4*E4'),
            G4: mk('=IF(D4<15,"Reorder","OK")'),
            A5: mk('Total'),
            D5: mk('=SUM(D2:D4)'),
            F5: mk('=SUM(F2:F4)'),
          },
        },
      ],
    };
  }

  if (templateKey === 'budget') {
    return {
      sheets: [
        {
          id: 'sheet-budget',
          name: 'Monthly Budget',
          colWidths: { 0: 180, 1: 140, 2: 130, 3: 130, 4: 130 },
          cells: {
            A1: mk('Expense Category'),
            B1: mk('Department'),
            C1: mk('Planned'),
            D1: mk('Actual'),
            E1: mk('Variance'),
            A2: mk('Cloud Infrastructure'),
            B2: mk('Engineering'),
            C2: mk(4200),
            D2: mk(3950),
            E2: mk('=C2-D2'),
            A3: mk('Software Licenses'),
            B3: mk('Operations'),
            C3: mk(1800),
            D3: mk(1920),
            E3: mk('=C3-D3'),
            A4: mk('Marketing Campaigns'),
            B4: mk('Growth'),
            C4: mk(3500),
            D4: mk(3100),
            E4: mk('=C4-D4'),
            A5: mk('Total'),
            C5: mk('=SUM(C2:C4)'),
            D5: mk('=SUM(D2:D4)'),
            E5: mk('=SUM(E2:E4)'),
          },
        },
      ],
    };
  }

  if (templateKey === 'attendance') {
    return {
      sheets: [
        {
          id: 'sheet-attendance',
          name: 'Team Attendance',
          colWidths: { 0: 120, 1: 170, 2: 130, 3: 110, 4: 110, 5: 150 },
          cells: {
            A1: mk('Emp ID'),
            B1: mk('Employee Name'),
            C1: mk('Department'),
            D1: mk('Days Present'),
            E1: mk('Leave Days'),
            F1: mk('Remarks'),
            A2: mk('EMP-01'),
            B2: mk('Priya Sharma'),
            C2: mk('Finance'),
            D2: mk(21),
            E2: mk(1),
            F2: mk('On track'),
            A3: mk('EMP-02'),
            B3: mk('Rahul Verma'),
            C3: mk('Operations'),
            D3: mk(20),
            E3: mk(2),
            F3: mk('Approved leave'),
          },
        },
      ],
    };
  }

  // Blank sheet with clean starter headers optional or truly empty
  return {
    sheets: [
      {
        id: 'sheet-1',
        name: 'Sheet1',
        colWidths: {},
        cells: {},
      },
    ],
  };
}

function normalizeAndStampSnapshot(prevSnapshot, incomingSnapshot, user, versionNum, serverNow, cellTimestamps = {}) {
  const prevSheets = prevSnapshot?.sheets || [];
  const nextSheets = [];
  const matchedPrevIds = new Set();

  const validSheets = Array.isArray(incomingSnapshot?.sheets) && incomingSnapshot.sheets.length > 0
    ? incomingSnapshot.sheets
    : [{ id: 'sheet-1', name: 'Sheet1', colWidths: {}, cells: {} }];

  for (let i = 0; i < validSheets.length; i++) {
    const rawSheet = validSheets[i];
    const sheetId = String(rawSheet.id || `sheet-${i + 1}`);
    const sheetName = String(rawSheet.name || `Sheet${i + 1}`).trim() || `Sheet${i + 1}`;

    let prevSheet = prevSheets.find((s) => s.id && s.id === sheetId);
    if (!prevSheet) {
      prevSheet = prevSheets.find((s) => !matchedPrevIds.has(s.id || s.name) && s.name === sheetName);
    }
    if (prevSheet) matchedPrevIds.add(prevSheet.id || prevSheet.name);

    const prevCells = prevSheet?.cells || {};
    const stampedCells = {};
    const sheetTimestampMap = cellTimestamps?.[sheetName] || cellTimestamps?.[sheetId] || {};

    for (const [rawRef, cellObj] of Object.entries(rawSheet.cells || {})) {
      const ref = String(rawRef).toUpperCase();
      const rawVal = cellObj && typeof cellObj === 'object' && 'v' in cellObj ? cellObj.v : cellObj;
      const v = normalizeRawInput(rawVal);
      if (v === '') continue;

      const prevCell = prevCells[ref];
      const unchanged = prevCell && String(prevCell.v ?? '') === String(v);

      if (unchanged) {
        stampedCells[ref] = {
          v: prevCell.v,
          editedBy: prevCell.editedBy,
          editedByName: prevCell.editedByName,
          editedAt: prevCell.editedAt,
          versionNum: prevCell.versionNum,
        };
      } else {
        const clientTs = sheetTimestampMap[ref];
        const parsedTs = clientTs && !Number.isNaN(Date.parse(clientTs)) ? new Date(clientTs).toISOString() : serverNow;
        stampedCells[ref] = {
          v,
          editedBy: user.userId,
          editedByName: user.displayName,
          editedAt: parsedTs,
          versionNum,
        };
      }
    }

    nextSheets.push({
      id: sheetId,
      name: sheetName,
      colWidths: rawSheet.colWidths && typeof rawSheet.colWidths === 'object' ? rawSheet.colWidths : {},
      cells: stampedCells,
    });
  }

  return { sheets: nextSheets };
}

function snapshotsHaveStructureDiff(a, b) {
  const sa = a?.sheets || [];
  const sb = b?.sheets || [];
  if (sa.length !== sb.length) return true;
  for (let i = 0; i < sa.length; i++) {
    if (sa[i].name !== sb[i].name || sa[i].id !== sb[i].id) return true;
  }
  return false;
}

function getWorkbookAccess(db, workbookId, user) {
  const wb = db.prepare('SELECT * FROM workbooks WHERE id = ? AND is_archived = 0').get(workbookId);
  if (!wb) return { wb: null, access: 'none' };
  if (wb.created_by.toLowerCase() === user.userId.toLowerCase()) {
    return { wb, access: 'owner' };
  }
  const perm = db
    .prepare('SELECT permission FROM workbook_permissions WHERE workbook_id = ? AND user_id = ? COLLATE NOCASE')
    .get(workbookId, user.userId);
  if (!perm) return { wb, access: 'none' };
  if (perm.permission === 'edit' && user.role !== 'viewer') {
    return { wb, access: 'edit' };
  }
  return { wb, access: 'read' };
}

export function createApp(db, options = {}) {
  const app = express();
  app.use(attachAuthMiddleware(db));

  // Binary upload route before JSON parser so raw stream stays intact
  app.post(
    '/api/workbooks/upload',
    requireEditor,
    express.raw({ type: 'application/octet-stream', limit: '50mb' }),
    async (req, res) => {
      try {
        const rawFilename = req.headers['x-file-name']
          ? decodeURIComponent(String(req.headers['x-file-name']))
          : 'uploaded.xlsx';
        const customName = req.headers['x-workbook-name']
          ? decodeURIComponent(String(req.headers['x-workbook-name']))
          : rawFilename;
        const description = req.headers['x-workbook-desc']
          ? decodeURIComponent(String(req.headers['x-workbook-desc']))
          : '';

        const buffer = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
        if (!buffer.length) {
          return res.status(400).json({ error: 'Uploaded file is empty.' });
        }

        const now = new Date().toISOString();
        const snapshot = await parseUploadedSpreadsheet(buffer, rawFilename, {
          userId: req.user.userId,
          displayName: req.user.displayName,
          editedAt: now,
        });

        const wbId = crypto.randomUUID();
        const v1Id = crypto.randomUUID();
        const stats = { added: 0, modified: 0, deleted: 0, totalChanged: 0, initialUpload: true };

        db.exec('BEGIN');
        try {
          db.prepare(`
            INSERT INTO workbooks (id, name, description, original_filename, created_by, created_at, updated_by, updated_by_name, updated_at, current_version_num)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
          `).run(
            wbId,
            customName.trim() || rawFilename,
            description.trim(),
            rawFilename,
            req.user.userId,
            now,
            req.user.userId,
            req.user.displayName,
            now
          );

          db.prepare(`
            INSERT INTO workbook_versions (id, workbook_id, version_num, parent_version_num, commit_message, created_by, created_by_name, created_at, snapshot_json, stats_json)
            VALUES (?, ?, 1, NULL, ?, ?, ?, ?, ?, ?)
          `).run(
            v1Id,
            wbId,
            `Uploaded ${rawFilename}`,
            req.user.userId,
            req.user.displayName,
            now,
            JSON.stringify(snapshot),
            JSON.stringify(stats)
          );

          db.exec('COMMIT');
        } catch (err) {
          db.exec('ROLLBACK');
          throw err;
        }

        const workbook = db.prepare('SELECT * FROM workbooks WHERE id = ?').get(wbId);
        return res.status(201).json({ workbook, versionNum: 1 });
      } catch (err) {
        return res.status(400).json({ error: `Failed to parse Excel file: ${err.message}` });
      }
    }
  );

  app.use(express.json({ limit: '50mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, time: new Date().toISOString() });
  });

  // ── AUTH ROUTES ────────────────────────────────────────────────────────────
  app.get('/api/auth/me', (req, res) => {
    res.json({ user: req.user || null });
  });

  app.post('/api/auth/login', (req, res) => {
    const userId = String(req.body?.userId || '').trim();
    const password = String(req.body?.password || '');

    if (!userId || !password) {
      return res.status(400).json({ error: 'User ID and password are required.' });
    }

    const userRow = db
      .prepare('SELECT user_id, display_name, role, password_hash, color, is_active FROM users WHERE user_id = ?')
      .get(userId);

    if (!userRow || !verifyPassword(password, userRow.password_hash)) {
      return res.status(401).json({ error: 'Invalid User ID or password.' });
    }

    if (!userRow.is_active) {
      return res.status(403).json({ error: 'This user account is deactivated. Contact an administrator.' });
    }

    const now = new Date().toISOString();
    db.prepare('UPDATE users SET last_login_at = ? WHERE user_id = ?').run(now, userRow.user_id);

    const { rawToken, expiresAt } = createSession(db, userRow.user_id);
    res.cookie(SESSION_COOKIE_NAME, rawToken, {
      httpOnly: true,
      sameSite: 'lax',
      path: '/',
      expires: new Date(expiresAt),
    });

    return res.json({
      user: {
        userId: userRow.user_id,
        displayName: userRow.display_name,
        role: userRow.role,
        color: userRow.color,
      },
    });
  });

  app.post('/api/auth/logout', (req, res) => {
    if (req.sessionToken) {
      deleteSession(db, req.sessionToken);
    }
    res.clearCookie(SESSION_COOKIE_NAME, { path: '/' });
    res.json({ ok: true });
  });

  app.post('/api/auth/change-password', requireAuth, (req, res) => {
    const currentPassword = String(req.body?.currentPassword || '');
    const newPassword = String(req.body?.newPassword || '');

    if (!currentPassword || newPassword.length < 4) {
      return res.status(400).json({ error: 'Current password and new password (min 4 chars) are required.' });
    }

    const userRow = db.prepare('SELECT password_hash FROM users WHERE user_id = ?').get(req.user.userId);
    if (!userRow || !verifyPassword(currentPassword, userRow.password_hash)) {
      return res.status(401).json({ error: 'Current password is incorrect.' });
    }

    db.prepare('UPDATE users SET password_hash = ? WHERE user_id = ?').run(
      hashPassword(newPassword),
      req.user.userId
    );
    res.json({ ok: true });
  });

  // ── USER DIRECTORY / MANAGEMENT ────────────────────────────────────────────
  app.get('/api/users', requireAuth, (req, res) => {
    const users = db
      .prepare(
        'SELECT user_id, display_name, role, color, is_active, created_at, last_login_at FROM users ORDER BY created_at ASC'
      )
      .all()
      .map((u) => ({
        userId: u.user_id,
        displayName: u.display_name,
        role: u.role,
        color: u.color,
        isActive: Boolean(u.is_active),
        createdAt: u.created_at,
        lastLoginAt: u.last_login_at,
      }));
    res.json({ users });
  });

  app.post('/api/users', requireAdmin, (req, res) => {
    const userId = String(req.body?.userId || '').trim();
    const displayName = String(req.body?.displayName || '').trim() || userId;
    const password = String(req.body?.password || '');
    const role = ['admin', 'editor', 'viewer'].includes(req.body?.role) ? req.body.role : 'editor';

    if (!/^[A-Za-z0-9_.-]{2,32}$/.test(userId)) {
      return res.status(400).json({
        error: 'User ID must be 2-32 characters (letters, numbers, _, ., or -).',
      });
    }
    if (password.length < 4) {
      return res.status(400).json({ error: 'Password must be at least 4 characters.' });
    }

    const existing = db.prepare('SELECT 1 FROM users WHERE user_id = ?').get(userId);
    if (existing) {
      return res.status(409).json({ error: `User ID "${userId}" already exists.` });
    }

    const count = db.prepare('SELECT COUNT(*) AS count FROM users').get().count;
    const color = req.body?.color || pickUserColor(count);
    const now = new Date().toISOString();

    db.prepare(`
      INSERT INTO users (user_id, display_name, role, password_hash, color, is_active, created_at)
      VALUES (?, ?, ?, ?, ?, 1, ?)
    `).run(userId, displayName, role, hashPassword(password), color, now);

    return res.status(201).json({
      user: {
        userId,
        displayName,
        role,
        color,
        isActive: true,
        createdAt: now,
      },
    });
  });

  app.patch('/api/users/:userId', requireAdmin, (req, res) => {
    const targetId = String(req.params.userId);
    const target = db.prepare('SELECT * FROM users WHERE user_id = ?').get(targetId);
    if (!target) {
      return res.status(404).json({ error: 'User not found.' });
    }

    const displayName = req.body?.displayName !== undefined
      ? String(req.body.displayName).trim() || target.display_name
      : target.display_name;
    const role = ['admin', 'editor', 'viewer'].includes(req.body?.role) ? req.body.role : target.role;
    const isActive = req.body?.isActive !== undefined ? (req.body.isActive ? 1 : 0) : target.is_active;

    if (target.user_id.toLowerCase() === req.user.userId.toLowerCase() && !isActive) {
      return res.status(400).json({ error: 'You cannot deactivate your own active admin account.' });
    }

    if (req.body?.password) {
      if (String(req.body.password).length < 4) {
        return res.status(400).json({ error: 'New password must be at least 4 characters.' });
      }
      db.prepare('UPDATE users SET display_name = ?, role = ?, is_active = ?, password_hash = ? WHERE user_id = ?').run(
        displayName,
        role,
        isActive,
        hashPassword(String(req.body.password)),
        target.user_id
      );
    } else {
      db.prepare('UPDATE users SET display_name = ?, role = ?, is_active = ? WHERE user_id = ?').run(
        displayName,
        role,
        isActive,
        target.user_id
      );
    }

    res.json({ ok: true });
  });

  // ── WORKBOOK LIBRARY ROUTES ────────────────────────────────────────────────
  app.get('/api/workbooks', requireAuth, (req, res) => {
    const rows = db
      .prepare(`
        SELECT w.*,
          p.permission AS shared_permission,
          (SELECT COUNT(*) FROM workbook_versions v WHERE v.workbook_id = w.id) AS version_count,
          (SELECT COUNT(*) FROM cell_edits e WHERE e.workbook_id = w.id) AS edit_count
        FROM workbooks w
        LEFT JOIN workbook_permissions p
          ON p.workbook_id = w.id AND p.user_id = ? COLLATE NOCASE
        WHERE w.is_archived = 0
          AND (w.created_by = ? COLLATE NOCASE OR p.user_id IS NOT NULL)
        ORDER BY w.updated_at DESC
      `)
      .all(req.user.userId, req.user.userId);

    res.json({
      workbooks: rows.map((w) => {
        const isOwner = w.created_by.toLowerCase() === req.user.userId.toLowerCase();
        const myAccess = isOwner
          ? 'owner'
          : w.shared_permission === 'edit' && req.user.role !== 'viewer'
          ? 'edit'
          : 'read';
        return {
          id: w.id,
          name: w.name,
          description: w.description,
          originalFilename: w.original_filename,
          createdBy: w.created_by,
          createdAt: w.created_at,
          updatedBy: w.updated_by,
          updatedByName: w.updated_by_name,
          updatedAt: w.updated_at,
          currentVersionNum: w.current_version_num,
          versionCount: w.version_count,
          editCount: w.edit_count,
          myAccess,
        };
      }),
    });
  });

  app.post('/api/workbooks', requireEditor, (req, res) => {
    const name = String(req.body?.name || '').trim() || 'Untitled_Workbook.xlsx';
    const description = String(req.body?.description || '').trim();
    const template = String(req.body?.template || 'blank');
    const now = new Date().toISOString();

    const wbId = crypto.randomUUID();
    const v1Id = crypto.randomUUID();
    const snapshot = req.body?.snapshot
      ? normalizeAndStampSnapshot(null, req.body.snapshot, req.user, 1, now)
      : buildTemplateSnapshot(template, req.user, now);
    const stats = { added: 0, modified: 0, deleted: 0, totalChanged: 0, initialUpload: true };

    db.exec('BEGIN');
    try {
      db.prepare(`
        INSERT INTO workbooks (id, name, description, original_filename, created_by, created_at, updated_by, updated_by_name, updated_at, current_version_num)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 1)
      `).run(wbId, name, description, name, req.user.userId, now, req.user.userId, req.user.displayName, now);

      db.prepare(`
        INSERT INTO workbook_versions (id, workbook_id, version_num, parent_version_num, commit_message, created_by, created_by_name, created_at, snapshot_json, stats_json)
        VALUES (?, ?, 1, NULL, ?, ?, ?, ?, ?, ?)
      `).run(
        v1Id,
        wbId,
        template === 'blank' ? 'Initial blank workbook created' : `Created from ${template} template`,
        req.user.userId,
        req.user.displayName,
        now,
        JSON.stringify(snapshot),
        JSON.stringify(stats)
      );
      db.exec('COMMIT');
    } catch (err) {
      db.exec('ROLLBACK');
      throw err;
    }

    const wb = db.prepare('SELECT * FROM workbooks WHERE id = ?').get(wbId);
    res.status(201).json({ workbook: wb, versionNum: 1 });
  });

  app.patch('/api/workbooks/:id', requireEditor, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner' && access !== 'edit') {
      return res.status(403).json({ error: 'You do not have edit access to this sheet.' });
    }

    const name = req.body?.name !== undefined ? String(req.body.name).trim() || wb.name : wb.name;
    const description =
      req.body?.description !== undefined ? String(req.body.description).trim() : wb.description;

    db.prepare('UPDATE workbooks SET name = ?, description = ? WHERE id = ?').run(name, description, wb.id);
    res.json({ ok: true, name, description });
  });

  app.delete('/api/workbooks/:id', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner') {
      return res.status(403).json({ error: 'Only the sheet creator can delete this sheet.' });
    }

    db.prepare('DELETE FROM workbooks WHERE id = ?').run(wb.id);
    res.json({ ok: true });
  });

  // ── SHEET ACCESS PERMISSIONS (CREATOR ONLY) ────────────────────────────────
  app.get('/api/workbooks/:id/permissions', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner') {
      return res.status(403).json({ error: 'Only the sheet creator can manage access.' });
    }

    const permissions = db
      .prepare(`
        SELECT p.user_id, p.permission, p.granted_at, u.display_name, u.role, u.color
        FROM workbook_permissions p
        JOIN users u ON u.user_id = p.user_id
        WHERE p.workbook_id = ?
        ORDER BY p.granted_at DESC
      `)
      .all(wb.id)
      .map((r) => ({
        userId: r.user_id,
        displayName: r.display_name,
        role: r.role,
        color: r.color,
        permission: r.permission,
        grantedAt: r.granted_at,
      }));

    const availableUsers = db
      .prepare('SELECT user_id, display_name, role, color FROM users WHERE is_active = 1 AND user_id != ? COLLATE NOCASE ORDER BY user_id ASC')
      .all(wb.created_by)
      .map((u) => ({
        userId: u.user_id,
        displayName: u.display_name,
        role: u.role,
        color: u.color,
      }));

    res.json({ owner: wb.created_by, permissions, availableUsers });
  });

  app.post('/api/workbooks/:id/permissions', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner') {
      return res.status(403).json({ error: 'Only the sheet creator can manage access.' });
    }

    const now = new Date().toISOString();
    const createReadOnlyUser = Boolean(req.body?.createReadOnlyUser);
    const targetUserId = String(req.body?.userId || '').trim();

    if (createReadOnlyUser) {
      const password = String(req.body?.password || '');
      const displayName = String(req.body?.displayName || '').trim() || targetUserId;
      if (!/^[A-Za-z0-9_.-]{2,32}$/.test(targetUserId)) {
        return res.status(400).json({ error: 'User ID must be 2-32 characters (letters, numbers, _, ., -).' });
      }
      if (password.length < 4) {
        return res.status(400).json({ error: 'Password must be at least 4 characters.' });
      }
      const existing = db.prepare('SELECT 1 FROM users WHERE user_id = ?').get(targetUserId);
      if (existing) {
        return res.status(409).json({ error: `User ID "${targetUserId}" already exists.` });
      }

      const count = db.prepare('SELECT COUNT(*) AS count FROM users').get().count;
      const color = pickUserColor(count);

      db.exec('BEGIN');
      try {
        db.prepare(`
          INSERT INTO users (user_id, display_name, role, password_hash, color, is_active, created_at)
          VALUES (?, ?, 'viewer', ?, ?, 1, ?)
        `).run(targetUserId, displayName, hashPassword(password), color, now);

        db.prepare(`
          INSERT INTO workbook_permissions (workbook_id, user_id, permission, granted_by, granted_at)
          VALUES (?, ?, 'read', ?, ?)
        `).run(wb.id, targetUserId, req.user.userId, now);

        db.exec('COMMIT');
      } catch (err) {
        db.exec('ROLLBACK');
        throw err;
      }

      return res.status(201).json({ ok: true, userId: targetUserId, permission: 'read' });
    }

    const permission = req.body?.permission === 'edit' ? 'edit' : 'read';
    const targetUser = db.prepare('SELECT user_id, is_active FROM users WHERE user_id = ?').get(targetUserId);
    if (!targetUser || !targetUser.is_active) {
      return res.status(404).json({ error: 'Active user not found.' });
    }
    if (targetUser.user_id.toLowerCase() === wb.created_by.toLowerCase()) {
      return res.status(400).json({ error: 'The sheet creator already has full access.' });
    }

    db.prepare(`
      INSERT INTO workbook_permissions (workbook_id, user_id, permission, granted_by, granted_at)
      VALUES (?, ?, ?, ?, ?)
      ON CONFLICT(workbook_id, user_id) DO UPDATE SET
        permission = excluded.permission,
        granted_by = excluded.granted_by,
        granted_at = excluded.granted_at
    `).run(wb.id, targetUser.user_id, permission, req.user.userId, now);

    res.json({ ok: true, userId: targetUser.user_id, permission });
  });

  app.delete('/api/workbooks/:id/permissions/:userId', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner') {
      return res.status(403).json({ error: 'Only the sheet creator can manage access.' });
    }

    db.prepare('DELETE FROM workbook_permissions WHERE workbook_id = ? AND user_id = ? COLLATE NOCASE')
      .run(wb.id, req.params.userId);
    res.json({ ok: true });
  });

  // ── VERSIONING, DIFF & CELL AUDIT ROUTES ───────────────────────────────────
  function buildVersionPayload(workbookId, versionNum, compareToParam) {
    const verRow = db
      .prepare('SELECT * FROM workbook_versions WHERE workbook_id = ? AND version_num = ?')
      .get(workbookId, versionNum);
    if (!verRow) return null;

    const snapshot = JSON.parse(verRow.snapshot_json);
    const stats = JSON.parse(verRow.stats_json);

    let compareVersionNum = null;
    if (compareToParam !== undefined && compareToParam !== null && compareToParam !== '') {
      const parsed = Number.parseInt(String(compareToParam), 10);
      if (Number.isFinite(parsed) && parsed >= 1 && parsed !== versionNum) {
        compareVersionNum = parsed;
      }
    } else if (verRow.version_num > 1) {
      compareVersionNum = verRow.parent_version_num || verRow.version_num - 1;
    }

    let diff = { bySheet: {}, changes: [], stats: { added: 0, modified: 0, deleted: 0, totalChanged: 0 } };
    if (compareVersionNum !== null) {
      const baseRow = db
        .prepare('SELECT snapshot_json, created_by, created_by_name, created_at FROM workbook_versions WHERE workbook_id = ? AND version_num = ?')
        .get(workbookId, compareVersionNum);
      if (baseRow) {
        const baseSnapshot = JSON.parse(baseRow.snapshot_json);
        diff = computeWorkbookDiff(baseSnapshot, snapshot, {
          editedBy: verRow.created_by,
          editedByName: verRow.created_by_name,
          editedAt: verRow.created_at,
        });
      }
    }

    return {
      version: {
        id: verRow.id,
        workbookId: verRow.workbook_id,
        versionNum: verRow.version_num,
        parentVersionNum: verRow.parent_version_num,
        restoredFromVersionNum: verRow.restored_from_version_num,
        commitMessage: verRow.commit_message,
        createdBy: verRow.created_by,
        createdByName: verRow.created_by_name,
        createdAt: verRow.created_at,
        stats,
      },
      compareVersionNum,
      snapshot,
      diff,
    };
  }

  app.get('/api/workbooks/:id', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access === 'none') {
      return res.status(403).json({ error: 'You do not have permission to view this sheet.' });
    }

    const versions = db
      .prepare(`
        SELECT id, workbook_id, version_num, parent_version_num, restored_from_version_num,
               commit_message, created_by, created_by_name, created_at, stats_json
        FROM workbook_versions
        WHERE workbook_id = ?
        ORDER BY version_num DESC
      `)
      .all(wb.id)
      .map((v) => ({
        id: v.id,
        workbookId: v.workbook_id,
        versionNum: v.version_num,
        parentVersionNum: v.parent_version_num,
        restoredFromVersionNum: v.restored_from_version_num,
        commitMessage: v.commit_message,
        createdBy: v.created_by,
        createdByName: v.created_by_name,
        createdAt: v.created_at,
        stats: JSON.parse(v.stats_json),
      }));

    const requestedVersion = req.query.version
      ? Number.parseInt(String(req.query.version), 10)
      : wb.current_version_num;

    const payload = buildVersionPayload(wb.id, requestedVersion, req.query.compareTo);
    if (!payload) {
      return res.status(404).json({ error: `Version v${requestedVersion} not found.` });
    }

    res.json({
      workbook: {
        id: wb.id,
        name: wb.name,
        description: wb.description,
        originalFilename: wb.original_filename,
        createdBy: wb.created_by,
        createdAt: wb.created_at,
        updatedBy: wb.updated_by,
        updatedByName: wb.updated_by_name,
        updatedAt: wb.updated_at,
        currentVersionNum: wb.current_version_num,
        myAccess: access,
      },
      versions,
      ...payload,
    });
  });

  app.get('/api/workbooks/:id/versions/:versionNum', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access === 'none') {
      return res.status(403).json({ error: 'You do not have permission to view this sheet.' });
    }

    const versionNum = Number.parseInt(req.params.versionNum, 10);
    const payload = buildVersionPayload(wb.id, versionNum, req.query.compareTo);
    if (!payload) return res.status(404).json({ error: `Version v${versionNum} not found.` });

    res.json(payload);
  });

  app.post('/api/workbooks/:id/versions', requireEditor, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner' && access !== 'edit') {
      return res.status(403).json({ error: 'Read-only access: you cannot edit this sheet.' });
    }

    const baseVersionNum = Number.parseInt(String(req.body?.baseVersionNum || wb.current_version_num), 10);
    if (baseVersionNum !== wb.current_version_num) {
      return res.status(409).json({
        error: `Version conflict: ${wb.updated_by_name} (${wb.updated_by}) already saved v${wb.current_version_num}. Reload the latest version to avoid overwriting their edits.`,
        latestVersionNum: wb.current_version_num,
        updatedBy: wb.updated_by,
        updatedByName: wb.updated_by_name,
        updatedAt: wb.updated_at,
      });
    }

    const prevRow = db
      .prepare('SELECT snapshot_json FROM workbook_versions WHERE workbook_id = ? AND version_num = ?')
      .get(wb.id, baseVersionNum);
    if (!prevRow) return res.status(404).json({ error: 'Base version not found.' });

    const prevSnapshot = JSON.parse(prevRow.snapshot_json);
    const nextVersionNum = wb.current_version_num + 1;
    const now = new Date().toISOString();

    const stampedSnapshot = normalizeAndStampSnapshot(
      prevSnapshot,
      req.body?.snapshot,
      req.user,
      nextVersionNum,
      now,
      req.body?.cellTimestamps || {}
    );

    const diff = computeWorkbookDiff(prevSnapshot, stampedSnapshot, {
      editedBy: req.user.userId,
      editedByName: req.user.displayName,
      editedAt: now,
    });

    const structureChanged = snapshotsHaveStructureDiff(prevSnapshot, stampedSnapshot);
    if (diff.changes.length === 0 && !structureChanged) {
      return res.status(400).json({ error: 'No changes detected to save as a new version.' });
    }

    const newVersionId = crypto.randomUUID();
    const commitMessage =
      String(req.body?.commitMessage || '').trim() ||
      (diff.changes.length > 0
        ? `Edited ${diff.changes.length} cell${diff.changes.length === 1 ? '' : 's'}`
        : 'Updated sheet structure');

    db.exec('BEGIN');
    try {
      db.prepare(`
        INSERT INTO workbook_versions (id, workbook_id, version_num, parent_version_num, commit_message, created_by, created_by_name, created_at, snapshot_json, stats_json)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        newVersionId,
        wb.id,
        nextVersionNum,
        baseVersionNum,
        commitMessage,
        req.user.userId,
        req.user.displayName,
        now,
        JSON.stringify(stampedSnapshot),
        JSON.stringify(diff.stats)
      );

      const insertEdit = db.prepare(`
        INSERT INTO cell_edits (workbook_id, version_id, version_num, sheet_name, cell_ref, row_idx, col_idx, change_type, old_value, new_value, edited_by, edited_by_name, edited_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `);

      for (const c of diff.changes) {
        insertEdit.run(
          wb.id,
          newVersionId,
          nextVersionNum,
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

      db.prepare(`
        UPDATE workbooks
        SET updated_by = ?, updated_by_name = ?, updated_at = ?, current_version_num = ?
        WHERE id = ?
      `).run(req.user.userId, req.user.displayName, now, nextVersionNum, wb.id);

      db.exec('COMMIT');
    } catch (err) {
      db.exec('ROLLBACK');
      throw err;
    }

    const payload = buildVersionPayload(wb.id, nextVersionNum, baseVersionNum);
    return res.status(201).json(payload);
  });

  app.post('/api/workbooks/:id/versions/:versionNum/restore', requireEditor, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access !== 'owner' && access !== 'edit') {
      return res.status(403).json({ error: 'Read-only access: you cannot restore versions.' });
    }

    const targetVersionNum = Number.parseInt(req.params.versionNum, 10);
    const targetRow = db
      .prepare('SELECT snapshot_json FROM workbook_versions WHERE workbook_id = ? AND version_num = ?')
      .get(wb.id, targetVersionNum);
    if (!targetRow) return res.status(404).json({ error: `Version v${targetVersionNum} not found.` });

    const currentRow = db
      .prepare('SELECT snapshot_json FROM workbook_versions WHERE workbook_id = ? AND version_num = ?')
      .get(wb.id, wb.current_version_num);

    const now = new Date().toISOString();
    const nextVersionNum = wb.current_version_num + 1;
    const restoredRaw = JSON.parse(targetRow.snapshot_json);
    const prevSnapshot = JSON.parse(currentRow.snapshot_json);

    const stampedSnapshot = normalizeAndStampSnapshot(prevSnapshot, restoredRaw, req.user, nextVersionNum, now);
    const diff = computeWorkbookDiff(prevSnapshot, stampedSnapshot, {
      editedBy: req.user.userId,
      editedByName: req.user.displayName,
      editedAt: now,
    });

    const newVersionId = crypto.randomUUID();
    const commitMessage =
      String(req.body?.commitMessage || '').trim() || `Restored workbook to version v${targetVersionNum}`;

    db.exec('BEGIN');
    try {
      db.prepare(`
        INSERT INTO workbook_versions (id, workbook_id, version_num, parent_version_num, restored_from_version_num, commit_message, created_by, created_by_name, created_at, snapshot_json, stats_json)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `).run(
        newVersionId,
        wb.id,
        nextVersionNum,
        wb.current_version_num,
        targetVersionNum,
        commitMessage,
        req.user.userId,
        req.user.displayName,
        now,
        JSON.stringify(stampedSnapshot),
        JSON.stringify(diff.stats)
      );

      const insertEdit = db.prepare(`
        INSERT INTO cell_edits (workbook_id, version_id, version_num, sheet_name, cell_ref, row_idx, col_idx, change_type, old_value, new_value, edited_by, edited_by_name, edited_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      `);

      for (const c of diff.changes) {
        insertEdit.run(
          wb.id,
          newVersionId,
          nextVersionNum,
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

      db.prepare(`
        UPDATE workbooks
        SET updated_by = ?, updated_by_name = ?, updated_at = ?, current_version_num = ?
        WHERE id = ?
      `).run(req.user.userId, req.user.displayName, now, nextVersionNum, wb.id);

      db.exec('COMMIT');
    } catch (err) {
      db.exec('ROLLBACK');
      throw err;
    }

    const payload = buildVersionPayload(wb.id, nextVersionNum, wb.current_version_num);
    return res.status(201).json(payload);
  });

  app.get('/api/workbooks/:id/edits', requireAuth, (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access === 'none') {
      return res.status(403).json({ error: 'You do not have permission to view this sheet.' });
    }

    const clauses = ['workbook_id = ?'];
    const params = [wb.id];

    if (req.query.versionNum) {
      clauses.push('version_num = ?');
      params.push(Number.parseInt(String(req.query.versionNum), 10));
    }
    if (req.query.userId) {
      clauses.push('edited_by = ?');
      params.push(String(req.query.userId));
    }
    if (req.query.sheetName) {
      clauses.push('sheet_name = ?');
      params.push(String(req.query.sheetName));
    }
    if (req.query.cellRef) {
      clauses.push('cell_ref = ?');
      params.push(String(req.query.cellRef).toUpperCase());
    }
    if (req.query.changeType) {
      clauses.push('change_type = ?');
      params.push(String(req.query.changeType));
    }

    const rows = db
      .prepare(
        `SELECT * FROM cell_edits WHERE ${clauses.join(' AND ')} ORDER BY version_num DESC, edited_at DESC, id DESC LIMIT 1000`
      )
      .all(...params)
      .map((e) => ({
        id: e.id,
        workbookId: e.workbook_id,
        versionId: e.version_id,
        versionNum: e.version_num,
        sheetName: e.sheet_name,
        cellRef: e.cell_ref,
        rowIdx: e.row_idx,
        colIdx: e.col_idx,
        changeType: e.change_type,
        oldValue: e.old_value,
        newValue: e.new_value,
        editedBy: e.edited_by,
        editedByName: e.edited_by_name,
        editedAt: e.edited_at,
      }));

    res.json({ edits: rows });
  });

  app.get('/api/workbooks/:id/versions/:versionNum/export', requireAuth, async (req, res) => {
    const { wb, access } = getWorkbookAccess(db, req.params.id, req.user);
    if (!wb) return res.status(404).json({ error: 'Workbook not found.' });
    if (access === 'none') {
      return res.status(403).json({ error: 'You do not have permission to export this sheet.' });
    }

    const versionNum = Number.parseInt(req.params.versionNum, 10);
    const includeHighlights = req.query.highlights === '1' || req.query.highlights === 'true';
    const payload = buildVersionPayload(wb.id, versionNum, req.query.compareTo);
    if (!payload) return res.status(404).json({ error: `Version v${versionNum} not found.` });

    const buffer = await exportSnapshotToXlsx(payload.snapshot, {
      includeHighlights,
      diffBySheet: payload.diff.bySheet,
    });

    const baseName = wb.name.replace(/\.(xlsx|xls|csv)$/i, '');
    const suffix = includeHighlights ? `_v${versionNum}_highlighted` : `_v${versionNum}`;
    const filename = `${baseName}${suffix}.xlsx`;

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent(filename)}"`);
    res.send(Buffer.from(buffer));
  });

  // Serve built React app in production
  const distDir = options.distDir || path.join(process.cwd(), 'dist');
  if (fs.existsSync(distDir)) {
    app.use(express.static(distDir));
    app.get('*', (req, res, next) => {
      if (req.path.startsWith('/api/')) return next();
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  return app;
}
