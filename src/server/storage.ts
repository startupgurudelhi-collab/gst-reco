import 'dotenv/config';
import fs from 'fs/promises';
import fsSync from 'fs';
import path from 'path';
import type {
  AppSettings,
  BusyExportRecord,
  ClientRecord,
  CreditDebitNoteRecord,
  DocumentBatch,
  ExtractedInvoice,
  Gstr1ExportRecord,
  Gstr1TemplateRecord,
  ReconciliationRun,
  UserRecord,
} from '../shared/types.ts';
import {
  applyStateDiffToPg,
  createPgPool,
  loadStateFromPg,
  migrateLegacyJsonStoreToPgIfEmpty,
  runPgMigrations,
  runPgTransaction,
  sanitizeDatabaseErrorMessage,
  type PgPoolLike,
} from './pgStore.ts';

export interface DatabaseState {
  users: UserRecord[];
  clients: ClientRecord[];
  batches: DocumentBatch[];
  invoices: ExtractedInvoice[];
  creditDebitNotes: CreditDebitNoteRecord[];
  exports: BusyExportRecord[];
  gstr1Templates: Gstr1TemplateRecord[];
  gstr1Exports: Gstr1ExportRecord[];
  reconciliations: ReconciliationRun[];
  settings: AppSettings;
}

const DEFAULT_STATE: DatabaseState = {
  users: [],
  clients: [],
  batches: [],
  invoices: [],
  creditDebitNotes: [],
  exports: [],
  gstr1Templates: [],
  gstr1Exports: [],
  reconciliations: [],
  settings: {
    companyName: 'LEGOMARK INDIA',
    defaultRoundOffTolerance: '1.00',
    backupRetentionDays: 365,
  },
};

export const DATA_DIR = path.resolve(process.env.DATA_DIR || './data');
export const STORAGE_DIR = path.resolve(process.env.STORAGE_DIR || './storage');
export const UPLOADS_DIR = path.resolve(STORAGE_DIR, 'uploads');
export const EXPORTS_DIR = path.resolve(STORAGE_DIR, 'exports');
export const TEMPLATES_DIR = path.resolve(STORAGE_DIR, 'templates');
export const DB_FILE_PATH = path.resolve(DATA_DIR, 'store.json');

export function ensureDirectoriesSync(): void {
  for (const dir of [DATA_DIR, STORAGE_DIR, UPLOADS_DIR, EXPORTS_DIR, TEMPLATES_DIR]) {
    if (!fsSync.existsSync(dir)) {
      fsSync.mkdirSync(dir, { recursive: true });
    }
  }
}

export function resolveSafeStoragePath(baseDir: string, relativeOrSubPath: string): string {
  const baseResolved = path.resolve(baseDir);
  const resolved = path.resolve(baseResolved, relativeOrSubPath);
  if (resolved !== baseResolved && !resolved.startsWith(baseResolved + path.sep)) {
    throw new Error('Access denied: invalid storage path');
  }
  return resolved;
}

export type ActiveDatabaseBackend = 'postgresql' | 'local-json';

export interface StorageDiagnostics {
  activeBackend: ActiveDatabaseBackend;
  databaseConfigured: boolean;
  databaseConnected: boolean;
  databaseTarget: string;
  dataDir: string;
  storageDir: string;
  uploadsDir: string;
  exportsDir: string;
  storageWritable: boolean;
  appliedMigrations: string[];
}

let writeMutex: Promise<void> = Promise.resolve();
let cachedState: DatabaseState | null = null;
let cachedFileMtimeMs: number | null = null;

let activeBackend: ActiveDatabaseBackend = 'local-json';
let pgPool: PgPoolLike | null = null;
let injectedTestPool: PgPoolLike | null = null;
let appliedMigrations: string[] = [];
let initPromise: Promise<StorageDiagnostics> | null = null;
let closePromise: Promise<void> | null = null;
let initialized = false;

function getConfiguredDatabaseUrl(): string {
  return (process.env.DATABASE_URL || '').trim();
}

function checkDirWritableSync(dir: string): boolean {
  try {
    ensureDirectoriesSync();
    fsSync.accessSync(dir, fsSync.constants.W_OK | fsSync.constants.R_OK);
    return true;
  } catch {
    return false;
  }
}

export async function initializeStorage(): Promise<StorageDiagnostics> {
  if (initialized) {
    return getStorageDiagnostics();
  }
  if (initPromise) {
    return initPromise;
  }

  initPromise = (async () => {
    ensureDirectoriesSync();
    const databaseUrl = getConfiguredDatabaseUrl();

    if (injectedTestPool || databaseUrl) {
      const pool = injectedTestPool || createPgPool(databaseUrl);
      try {
        await pool.query('SELECT 1');
        const newlyApplied = await runPgMigrations(pool);
        appliedMigrations = newlyApplied;
        const migrationRes = await migrateLegacyJsonStoreToPgIfEmpty(pool, DB_FILE_PATH);
        if (migrationRes.migrated) {
          console.log(
            `[Storage] Migrated legacy store.json into PostgreSQL (backup: ${migrationRes.backupPath}):`,
            migrationRes.counts
          );
        }
        pgPool = pool;
        activeBackend = 'postgresql';
        initialized = true;
        console.log(
          `[Storage] Connected to PostgreSQL (applied migrations: ${newlyApplied.length > 0 ? newlyApplied.join(', ') : 'up-to-date'}). File storage: ${STORAGE_DIR}`
        );
        return getStorageDiagnostics();
      } catch (err) {
        if (!injectedTestPool) {
          await pool.end().catch(() => {});
        }
        initPromise = null;
        throw new Error(
          `Failed to initialize PostgreSQL connection from DATABASE_URL. Refusing to fall back to ephemeral local JSON storage to prevent silent data loss. Underlying error: ${sanitizeDatabaseErrorMessage(err)}`
        );
      }
    }

    if (process.env.NODE_ENV === 'production') {
      initPromise = null;
      throw new Error(
        'DATABASE_URL is required when NODE_ENV=production. Refusing to fall back to ephemeral local JSON storage in production. Configure a persistent PostgreSQL DATABASE_URL environment variable.'
      );
    }

    activeBackend = 'local-json';
    pgPool = null;
    initialized = true;
    return getStorageDiagnostics();
  })();

  return initPromise;
}

export function getStorageDiagnostics(): StorageDiagnostics {
  const databaseConfigured = Boolean(getConfiguredDatabaseUrl() || injectedTestPool);
  const databaseConnected = activeBackend === 'postgresql' && pgPool !== null;
  const databaseTarget = databaseConnected
    ? 'PostgreSQL (Connected via DATABASE_URL)'
    : databaseConfigured
      ? 'PostgreSQL Configured (Not Yet Connected)'
      : 'Local JSON Store (Configure DATABASE_URL for PostgreSQL)';

  return {
    activeBackend,
    databaseConfigured,
    databaseConnected,
    databaseTarget,
    dataDir: DATA_DIR,
    storageDir: STORAGE_DIR,
    uploadsDir: UPLOADS_DIR,
    exportsDir: EXPORTS_DIR,
    storageWritable: checkDirWritableSync(STORAGE_DIR),
    appliedMigrations: [...appliedMigrations],
  };
}

export async function checkStorageHealth(probeTimeoutMs = 3000): Promise<StorageDiagnostics> {
  const base = getStorageDiagnostics();
  if (base.activeBackend !== 'postgresql' || !pgPool) {
    return base;
  }

  const pool = pgPool;
  let timer: ReturnType<typeof setTimeout> | null = null;
  try {
    await Promise.race([
      pool.query('SELECT 1'),
      new Promise<never>((_resolve, reject) => {
        timer = setTimeout(() => reject(new Error('PostgreSQL health probe timed out')), probeTimeoutMs);
        if (typeof timer.unref === 'function') timer.unref();
      }),
    ]);
    return {
      ...base,
      databaseConnected: true,
      databaseTarget: 'PostgreSQL (Connected via DATABASE_URL)',
    };
  } catch (err) {
    console.error(
      `[Storage Health] PostgreSQL connectivity check failed: ${sanitizeDatabaseErrorMessage(err)}`
    );
    return {
      ...base,
      databaseConnected: false,
      databaseTarget: 'PostgreSQL Configured (Connection Unavailable)',
    };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

export async function closeStorage(): Promise<void> {
  if (closePromise) {
    return closePromise;
  }

  closePromise = (async () => {
    const poolToClose = pgPool;
    const isInjected = Boolean(injectedTestPool && poolToClose === injectedTestPool);
    pgPool = null;
    activeBackend = 'local-json';
    initialized = false;
    initPromise = null;
    cachedState = null;
    cachedFileMtimeMs = null;
    appliedMigrations = [];

    if (poolToClose && !isInjected) {
      try {
        await poolToClose.end();
      } catch (err) {
        console.error(
          `[Storage] Error closing PostgreSQL connection pool: ${sanitizeDatabaseErrorMessage(err)}`
        );
      }
    }
  })();

  try {
    await closePromise;
  } finally {
    closePromise = null;
  }
}

/**
 * Test helper: resets in-memory cache/state to simulate a fresh process/container restart
 * without touching disk files or PostgreSQL tables.
 */
export async function resetStorageRuntimeStateForTesting(): Promise<void> {
  if (pgPool && !injectedTestPool) {
    await pgPool.end().catch(() => {});
  }
  pgPool = null;
  activeBackend = 'local-json';
  initialized = false;
  initPromise = null;
  cachedState = null;
  cachedFileMtimeMs = null;
  appliedMigrations = [];
}

export function setPgPoolForTesting(pool: PgPoolLike | null): void {
  injectedTestPool = pool;
}

async function loadStateFromDisk(): Promise<DatabaseState> {
  ensureDirectoriesSync();
  try {
    const stat = await fs.stat(DB_FILE_PATH);
    const raw = await fs.readFile(DB_FILE_PATH, 'utf8');
    const parsed = JSON.parse(raw) as Partial<DatabaseState>;
    cachedFileMtimeMs = stat.mtimeMs;
    return {
      users: Array.isArray(parsed.users) ? parsed.users : [],
      clients: Array.isArray(parsed.clients) ? parsed.clients : [],
      batches: Array.isArray(parsed.batches) ? parsed.batches : [],
      invoices: Array.isArray(parsed.invoices) ? parsed.invoices : [],
      creditDebitNotes: Array.isArray(parsed.creditDebitNotes) ? parsed.creditDebitNotes : [],
      exports: Array.isArray(parsed.exports) ? parsed.exports : [],
      gstr1Templates: Array.isArray(parsed.gstr1Templates) ? parsed.gstr1Templates : [],
      gstr1Exports: Array.isArray(parsed.gstr1Exports) ? parsed.gstr1Exports : [],
      reconciliations: Array.isArray(parsed.reconciliations) ? parsed.reconciliations : [],
      settings: {
        ...DEFAULT_STATE.settings,
        ...(parsed.settings || {}),
      },
    };
  } catch (err: unknown) {
    const code = (err as NodeJS.ErrnoException)?.code;
    if (code === 'ENOENT') {
      cachedFileMtimeMs = null;
      return structuredClone(DEFAULT_STATE);
    }
    throw err;
  }
}

async function isDiskCacheStale(): Promise<boolean> {
  if (!cachedState) return true;
  try {
    const stat = await fs.stat(DB_FILE_PATH);
    return cachedFileMtimeMs === null || stat.mtimeMs !== cachedFileMtimeMs;
  } catch (err: unknown) {
    if ((err as NodeJS.ErrnoException)?.code === 'ENOENT') {
      return cachedFileMtimeMs !== null;
    }
    return true;
  }
}

async function persistStateAtomic(state: DatabaseState): Promise<void> {
  ensureDirectoriesSync();
  const tmpPath = `${DB_FILE_PATH}.${process.pid}.${Date.now()}.tmp`;
  await fs.writeFile(tmpPath, JSON.stringify(state, null, 2), 'utf8');
  await fs.rename(tmpPath, DB_FILE_PATH);
  const stat = await fs.stat(DB_FILE_PATH);
  cachedFileMtimeMs = stat.mtimeMs;
}

export async function readDb(): Promise<DatabaseState> {
  if (!initialized) {
    await initializeStorage();
  }
  if (activeBackend === 'postgresql' && pgPool) {
    return loadStateFromPg(pgPool);
  }
  await writeMutex;
  if (await isDiskCacheStale()) {
    cachedState = await loadStateFromDisk();
  }
  return cachedState!;
}

export async function updateDb<T>(mutator: (state: DatabaseState) => Promise<T> | T): Promise<T> {
  if (!initialized) {
    await initializeStorage();
  }
  if (activeBackend === 'postgresql' && pgPool) {
    const pool = pgPool;
    return runPgTransaction(pool, async (client) => {
      const beforeState = await loadStateFromPg(client);
      const workingCopy = structuredClone(beforeState);
      const result = await mutator(workingCopy);
      await applyStateDiffToPg(client, beforeState, workingCopy);
      return result;
    });
  }

  let result!: T;
  const run = async () => {
    if (await isDiskCacheStale()) {
      cachedState = await loadStateFromDisk();
    }
    const workingCopy = structuredClone(cachedState!);
    result = await mutator(workingCopy);
    await persistStateAtomic(workingCopy);
    cachedState = workingCopy;
  };
  const nextOp = writeMutex.then(run, run);
  writeMutex = nextOp.then(
    () => undefined,
    () => undefined
  );
  await nextOp;
  return result;
}

export async function createJsonBackup(): Promise<{ filename: string; content: string }> {
  const state = await readDb();
  const safeSnapshot = {
    exportedAt: new Date().toISOString(),
    version: 1,
    backend: activeBackend,
    data: {
      ...state,
      // Exclude password hashes from downloadable admin JSON export to protect credentials.
      users: state.users.map(({ passwordHash: _ph, ...u }) => u),
    },
  };
  const datePart = new Date().toISOString().slice(0, 10);
  return {
    filename: `legomark_gst_backup_${datePart}.json`,
    content: JSON.stringify(safeSnapshot, null, 2),
  };
}
