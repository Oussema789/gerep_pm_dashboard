import crypto from 'node:crypto';
import type { Request, Response, NextFunction } from 'express';
import { db, hashPassword, verifyPassword } from './db.ts';
import type { AuthUser } from '../types/project.ts';

const IN_MEMORY_SESSION_SECRET = crypto.randomBytes(32).toString('hex');

function getSessionSecret(): string {
  if (process.env.SESSION_SECRET?.trim()) {
    return process.env.SESSION_SECRET.trim();
  }
  if (process.env.VERCEL || process.env.VERCEL_ENV) {
    const seed =
      process.env.VERCEL_DEPLOYMENT_ID ||
      process.env.VERCEL_PROJECT_PRODUCTION_URL ||
      process.env.VERCEL_URL ||
      'gerep-vercel-deployment';
    return crypto.createHmac('sha256', 'gerep-session-key-v1').update(seed).digest('hex');
  }
  return IN_MEMORY_SESSION_SECRET;
}

interface TokenPayload {
  uid: number;
  username: string;
  exp: number;
}

export interface AuthenticatedRequest extends Request {
  authUser?: AuthUser;
}

export function signAuthToken(user: AuthUser): string {
  const payload: TokenPayload = {
    uid: user.id,
    username: user.username,
    exp: Date.now() + 12 * 60 * 60 * 1000,
  };
  const encoded = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', getSessionSecret()).update(encoded).digest('base64url');
  return `${encoded}.${sig}`;
}

export function verifyAuthToken(token: string): TokenPayload | null {
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const [encoded, sig] = parts;
  const expectedSig = crypto.createHmac('sha256', getSessionSecret()).update(encoded).digest('base64url');
  const sigBuf = Buffer.from(sig);
  const expBuf = Buffer.from(expectedSig);
  if (sigBuf.length !== expBuf.length || !crypto.timingSafeEqual(sigBuf, expBuf)) {
    return null;
  }
  try {
    const payload = JSON.parse(Buffer.from(encoded, 'base64url').toString('utf8')) as TokenPayload;
    if (!payload.uid || !payload.exp || payload.exp < Date.now()) {
      return null;
    }
    return payload;
  } catch {
    return null;
  }
}

export function authenticateCredentials(username: string, password: string): AuthUser | null {
  const row = db
    .prepare('SELECT id, username, password_hash, full_name, role, email FROM users WHERE username = ?')
    .get(username.trim()) as
    | { id: number; username: string; password_hash: string; full_name: string; role: string; email: string }
    | undefined;

  if (!row) return null;
  if (!verifyPassword(password, row.password_hash)) return null;

  return {
    id: row.id,
    username: row.username,
    fullName: row.full_name,
    role: row.role,
    email: row.email,
  };
}

export function getUserById(id: number): AuthUser | null {
  const row = db
    .prepare('SELECT id, username, full_name, role, email FROM users WHERE id = ?')
    .get(id) as
    | { id: number; username: string; full_name: string; role: string; email: string }
    | undefined;
  if (!row) return null;
  return {
    id: row.id,
    username: row.username,
    fullName: row.full_name,
    role: row.role,
    email: row.email,
  };
}

export function updateUserPassword(userId: number, currentPassword: string, newPassword: string): { ok: boolean; error?: string } {
  if (newPassword.length < 6) {
    return { ok: false, error: 'Le nouveau mot de passe doit contenir au moins 6 caractères.' };
  }
  const row = db.prepare('SELECT password_hash FROM users WHERE id = ?').get(userId) as { password_hash: string } | undefined;
  if (!row) return { ok: false, error: 'Utilisateur introuvable.' };
  if (!verifyPassword(currentPassword, row.password_hash)) {
    return { ok: false, error: 'Mot de passe actuel incorrect.' };
  }
  db.prepare('UPDATE users SET password_hash = ? WHERE id = ?').run(hashPassword(newPassword), userId);
  return { ok: true };
}

export function requireAuth(req: AuthenticatedRequest, res: Response, next: NextFunction): void {
  const authHeader = req.headers.authorization;
  if (!authHeader || !authHeader.startsWith('Bearer ')) {
    res.status(401).json({ error: 'Authentification requise.' });
    return;
  }
  const token = authHeader.slice(7).trim();
  const payload = verifyAuthToken(token);
  if (!payload) {
    res.status(401).json({ error: 'Session expirée ou invalide.' });
    return;
  }
  const user = getUserById(payload.uid);
  if (!user) {
    res.status(401).json({ error: 'Utilisateur introuvable.' });
    return;
  }
  req.authUser = user;
  next();
}
