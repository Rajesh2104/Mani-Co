import crypto from 'node:crypto';
import { hashToken } from './db.js';

export const SESSION_COOKIE_NAME = 'sv_session';
const SESSION_TTL_MS = 1000 * 60 * 60 * 24 * 7; // 7 days

export function parseCookies(cookieHeader) {
  const cookies = {};
  if (!cookieHeader) return cookies;
  const parts = String(cookieHeader).split(';');
  for (const part of parts) {
    const idx = part.indexOf('=');
    if (idx <= 0) continue;
    const key = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    try {
      cookies[key] = decodeURIComponent(val);
    } catch {
      cookies[key] = val;
    }
  }
  return cookies;
}

export function createSession(db, userId) {
  const rawToken = crypto.randomBytes(32).toString('hex');
  const tokenHash = hashToken(rawToken);
  const now = new Date();
  const expiresAt = new Date(now.getTime() + SESSION_TTL_MS).toISOString();

  db.prepare(`
    INSERT INTO sessions (token_hash, user_id, created_at, expires_at)
    VALUES (?, ?, ?, ?)
  `).run(tokenHash, userId, now.toISOString(), expiresAt);

  return { rawToken, expiresAt };
}

export function getUserBySessionToken(db, rawToken) {
  if (!rawToken) return null;
  const tokenHash = hashToken(rawToken);
  const row = db.prepare(`
    SELECT u.user_id, u.display_name, u.role, u.color, u.is_active, s.expires_at
    FROM sessions s
    JOIN users u ON u.user_id = s.user_id
    WHERE s.token_hash = ?
  `).get(tokenHash);

  if (!row) return null;
  if (!row.is_active || new Date(row.expires_at).getTime() <= Date.now()) {
    db.prepare('DELETE FROM sessions WHERE token_hash = ?').run(tokenHash);
    return null;
  }

  return {
    userId: row.user_id,
    displayName: row.display_name,
    role: row.role,
    color: row.color,
  };
}

export function deleteSession(db, rawToken) {
  if (!rawToken) return;
  db.prepare('DELETE FROM sessions WHERE token_hash = ?').run(hashToken(rawToken));
}

export function attachAuthMiddleware(db) {
  return (req, _res, next) => {
    const cookies = parseCookies(req.headers.cookie);
    const headerToken = req.headers['x-session-token'];
    const token = cookies[SESSION_COOKIE_NAME] || headerToken || null;
    req.sessionToken = token;
    req.user = getUserBySessionToken(db, token);
    next();
  };
}

export function requireAuth(req, res, next) {
  if (!req.user) {
    return res.status(401).json({ error: 'Authentication required. Please log in with your User ID and password.' });
  }
  next();
}

export function requireEditor(req, res, next) {
  if (!req.user) {
    return res.status(401).json({ error: 'Authentication required.' });
  }
  if (req.user.role === 'viewer') {
    return res.status(403).json({ error: 'Viewer accounts have read-only access and cannot modify sheets.' });
  }
  next();
}

export function requireAdmin(req, res, next) {
  if (!req.user) {
    return res.status(401).json({ error: 'Authentication required.' });
  }
  if (req.user.role !== 'admin') {
    return res.status(403).json({ error: 'Admin privileges required for this action.' });
  }
  next();
}
