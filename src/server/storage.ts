import fs from 'fs/promises';
import fsSync from 'fs';
import path from 'path';
import type {
  AppSettings,
  BusyExportRecord,
  ClientRecord,
  DocumentBatch,
  ExtractedInvoice,
  ReconciliationRun,
  UserRecord,
} from '../shared/types.ts';

export interface DatabaseState {
  users: UserRecord[];
  clients: ClientRecord[];
  batches: DocumentBatch[];
  invoices: ExtractedInvoice[];
  exports: BusyExportRecord[];
  reconciliations: ReconciliationRun[];
  settings: AppSettings;
}

const DEFAULT_STATE: DatabaseState = {
  users: [],
  clients: [],
  batches: [],
  invoices: [],
  exports: [],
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
export const DB_FILE_PATH = path.resolve(DATA_DIR, 'store.json');

export function ensureDirectoriesSync(): void {
  for (const dir of [DATA_DIR, STORAGE_DIR, UPLOADS_DIR, EXPORTS_DIR]) {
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

let writeMutex: Promise<void> = Promise.resolve();
let cachedState: DatabaseState | null = null;

async function loadStateFromDisk(): Promise<DatabaseState> {
  ensureDirectoriesSync();
  try {
    const raw = await fs.readFile(DB_FILE_PATH, 'utf8');
    const parsed = JSON.parse(raw) as Partial<DatabaseState>;
    return {
      users: Array.isArray(parsed.users) ? parsed.users : [],
      clients: Array.isArray(parsed.clients) ? parsed.clients : [],
      batches: Array.isArray(parsed.batches) ? parsed.batches : [],
      invoices: Array.isArray(parsed.invoices) ? parsed.invoices : [],
      exports: Array.isArray(parsed.exports) ? parsed.exports : [],
      reconciliations: Array.isArray(parsed.reconciliations) ? parsed.reconciliations : [],
      settings: {
        ...DEFAULT_STATE.settings,
        ...(parsed.settings || {}),
      },
    };
  } catch (err: unknown) {
    const code = (err as NodeJS.ErrnoException)?.code;
    if (code === 'ENOENT') {
      return structuredClone(DEFAULT_STATE);
    }
    throw err;
  }
}

async function persistStateAtomic(state: DatabaseState): Promise<void> {
  ensureDirectoriesSync();
  const tmpPath = `${DB_FILE_PATH}.${process.pid}.${Date.now()}.tmp`;
  await fs.writeFile(tmpPath, JSON.stringify(state, null, 2), 'utf8');
  await fs.rename(tmpPath, DB_FILE_PATH);
}

export async function readDb(): Promise<DatabaseState> {
  await writeMutex;
  if (!cachedState) {
    cachedState = await loadStateFromDisk();
  }
  return cachedState;
}

export async function updateDb<T>(mutator: (state: DatabaseState) => Promise<T> | T): Promise<T> {
  let result!: T;
  const run = async () => {
    if (!cachedState) {
      cachedState = await loadStateFromDisk();
    }
    const workingCopy = structuredClone(cachedState);
    result = await mutator(workingCopy);
    await persistStateAtomic(workingCopy);
    cachedState = workingCopy;
  };
  writeMutex = writeMutex.then(run, run);
  await writeMutex;
  return result;
}

export async function createJsonBackup(): Promise<{ filename: string; content: string }> {
  const state = await readDb();
  const safeSnapshot = {
    exportedAt: new Date().toISOString(),
    version: 1,
    data: {
      ...state,
      // Exclude password hashes from downloadable admin JSON export? Keep full backup for DB restore or sanitize?
      // Keeping sanitized users metadata + full accounting records protects credentials.
      users: state.users.map(({ passwordHash: _ph, ...u }) => u),
    },
  };
  const datePart = new Date().toISOString().slice(0, 10);
  return {
    filename: `legomark_gst_backup_${datePart}.json`,
    content: JSON.stringify(safeSnapshot, null, 2),
  };
}
