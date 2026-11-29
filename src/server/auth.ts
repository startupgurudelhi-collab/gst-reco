import crypto from 'crypto';
import type { NextFunction, Request, Response } from 'express';
import type { SafeUser, UserRecord } from '../shared/types.ts';
import { readDb, updateDb } from './storage.ts';

const EPHEMERAL_FALLBACK_SECRET = crypto.randomBytes(32);

function getSessionSecret(): Buffer {
  const envSecret = process.env.SESSION_SECRET;
  if (envSecret && envSecret.length >= 16) {
    return crypto.createHash('sha256').update(envSecret).digest();
  }
  return EPHEMERAL_FALLBACK_SECRET;
}

export function hashPassword(password: string): string {
  const salt = crypto.randomBytes(16).toString('hex');
  const derived = crypto.scryptSync(password, salt, 64).toString('hex');
  return `${salt}:${derived}`;
}

export function verifyPassword(password: string, storedHash: string): boolean {
  const parts = storedHash.split(':');
  if (parts.length !== 2) return false;
  const [salt, expectedHex] = parts;
  if (!salt || !expectedHex) return false;
  const derived = crypto.scryptSync(password, salt, 64);
  const expected = Buffer.from(expectedHex, 'hex');
  if (derived.length !== expected.length) return false;
  return crypto.timingSafeEqual(derived, expected);
}

export function toSafeUser(user: UserRecord): SafeUser {
  const { passwordHash: _ignored, ...safe } = user;
  return safe;
}

interface TokenPayload {
  uid: string;
  jti: string;
  exp: number;
}

const revokedTokenIds = new Set<string>();
const SESSION_TTL_MS = 1000 * 60 * 60 * 12; // 12 hours

export function createSessionToken(userId: string): { token: string; expiresAt: string } {
  const exp = Date.now() + SESSION_TTL_MS;
  const jti = crypto.randomUUID();
  const payload: TokenPayload = { uid: userId, jti, exp };
  const payloadB64 = Buffer.from(JSON.stringify(payload), 'utf8').toString('base64url');
  const sig = crypto
    .createHmac('sha256', getSessionSecret())
    .update(payloadB64)
    .digest('base64url');
  return {
    token: `${payloadB64}.${sig}`,
    expiresAt: new Date(exp).toISOString(),
  };
}

export function revokeSessionToken(token: string): void {
  const payload = verifySessionTokenFormat(token);
  if (payload) {
    revokedTokenIds.add(payload.jti);
  }
}

function verifySessionTokenFormat(token: string): TokenPayload | null {
  const parts = token.split('.');
  if (parts.length !== 2) return null;
  const [payloadB64, sig] = parts;
  if (!payloadB64 || !sig) return null;
  const expectedSig = crypto
    .createHmac('sha256', getSessionSecret())
    .update(payloadB64)
    .digest('base64url');
  const sigBuf = Buffer.from(sig);
  const expectedBuf = Buffer.from(expectedSig);
  if (sigBuf.length !== expectedBuf.length) return null;
  if (!crypto.timingSafeEqual(sigBuf, expectedBuf)) return null;

  try {
    const parsed = JSON.parse(Buffer.from(payloadB64, 'base64url').toString('utf8')) as TokenPayload;
    if (!parsed.uid || !parsed.jti || !parsed.exp) return null;
    if (Date.now() > parsed.exp) return null;
    if (revokedTokenIds.has(parsed.jti)) return null;
    return parsed;
  } catch {
    return null;
  }
}

export async function syncEnvSuperAdminIfConfigured(): Promise<void> {
  const envPass = process.env.SUPER_ADMIN_PASSWORD?.trim();
  if (!envPass) return;
  const envEmail = (process.env.SUPER_ADMIN_EMAIL?.trim() || 'admin@legomark.in').toLowerCase();
  const envName = process.env.SUPER_ADMIN_NAME?.trim() || 'Super Admin';

  await updateDb((state) => {
    const existingAdmin = state.users.find((u) => u.role === 'admin');
    const now = new Date().toISOString();
    if (!existingAdmin) {
      state.users.push({
        id: crypto.randomUUID(),
        name: envName,
        email: envEmail,
        role: 'admin',
        passwordHash: hashPassword(envPass),
        assignedClientIds: [],
        active: true,
        createdAt: now,
        updatedAt: now,
      });
    } else if (!verifyPassword(envPass, existingAdmin.passwordHash) || existingAdmin.email !== envEmail) {
      existingAdmin.email = envEmail;
      existingAdmin.passwordHash = hashPassword(envPass);
      existingAdmin.active = true;
      existingAdmin.updatedAt = now;
    }
  });
}

export async function isInitialAdminSetupRequired(): Promise<boolean> {
  const envPass = process.env.SUPER_ADMIN_PASSWORD?.trim();
  if (envPass) return false;
  const db = await readDb();
  return !db.users.some((u) => u.role === 'admin');
}

export interface AuthRequest extends Request {
  user?: UserRecord;
  token?: string;
}

export async function requireAuth(
  req: AuthRequest,
  res: Response,
  next: NextFunction
): Promise<void> {
  const header = req.headers.authorization;
  if (!header || !header.startsWith('Bearer ')) {
    res.status(401).json({ error: 'Authentication required.' });
    return;
  }
  const token = header.slice('Bearer '.length).trim();
  const payload = verifySessionTokenFormat(token);
  if (!payload) {
    res.status(401).json({ error: 'Session is invalid or expired. Please sign in again.' });
    return;
  }

  const db = await readDb();
  const user = db.users.find((u) => u.id === payload.uid && u.active);
  if (!user) {
    res.status(401).json({ error: 'Account is inactive or not found.' });
    return;
  }
  req.user = user;
  req.token = token;
  next();
}

export function requireAdmin(
  req: AuthRequest,
  res: Response,
  next: NextFunction
): void {
  if (!req.user || req.user.role !== 'admin') {
    res.status(403).json({ error: 'Forbidden: Super Admin access required.' });
    return;
  }
  next();
}

export function canUserAccessClient(user: UserRecord, clientId: string): boolean {
  if (user.role === 'admin') return true;
  return user.assignedClientIds.includes(clientId);
}
