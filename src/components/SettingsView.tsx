import { useEffect, useState, type FormEvent } from 'react';
import { CheckCircle2, Database, Download, Save } from 'lucide-react';
import { apiFetch, apiFetchBlob, triggerBlobDownload } from '../lib/api.ts';
import type { AppSettings, SafeUser } from '../shared/types.ts';

interface SettingsViewProps {
  token: string;
  user: SafeUser;
}

interface SettingsResponse {
  settings: AppSettings;
  deployment: {
    activeBackend?: 'postgresql' | 'local-json';
    databaseConfigured: boolean;
    databaseConnected?: boolean;
    databaseTarget: string;
    storageDir?: string;
    storageWritable?: boolean;
    geminiConfigured: boolean;
  };
}

export function SettingsView({ token, user }: SettingsViewProps) {
  const [settings, setSettings] = useState<AppSettings>({
    companyName: 'LEGOMARK INDIA',
    defaultRoundOffTolerance: '1.00',
    backupRetentionDays: 365,
  });
  const [deployment, setDeployment] = useState<SettingsResponse['deployment'] | null>(null);
  const [loading, setLoading] = useState(true);
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');

  useEffect(() => {
    apiFetch<SettingsResponse>('/api/settings', token)
      .then((res) => {
        setSettings(res.settings);
        setDeployment(res.deployment);
      })
      .catch((err) => setError(err instanceof Error ? err.message : 'Failed to load settings.'))
      .finally(() => setLoading(false));
  }, [token]);

  async function handleSave(e: FormEvent) {
    e.preventDefault();
    setError('');
    setNotice('');
    setSaving(true);
    try {
      const res = await apiFetch<{ settings: AppSettings }>('/api/settings', token, {
        method: 'PATCH',
        body: JSON.stringify(settings),
      });
      setSettings(res.settings);
      setNotice('Workspace settings updated.');
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save settings.');
    } finally {
      setSaving(false);
    }
  }

  async function handleDownloadBackup() {
    try {
      const blob = await apiFetchBlob('/api/settings/backup', token);
      const dateStr = new Date().toISOString().slice(0, 10);
      triggerBlobDownload(blob, `legomark_gst_backup_${dateStr}.json`);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to download backup.');
    }
  }

  if (loading) {
    return <div className="p-8 text-sm text-slate-500">Loading settings...</div>;
  }

  return (
    <div className="space-y-6 max-w-3xl">
      <div>
        <h1 className="font-display text-2xl font-bold text-[#0F2544]">Settings</h1>
        <p className="text-sm text-slate-600 mt-0.5">
          Accounting validation defaults, Coolify PostgreSQL configuration, and data backups.
        </p>
      </div>

      {error && (
        <div className="rounded border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          {error}
        </div>
      )}
      {notice && (
        <div className="rounded border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm text-emerald-800 flex items-center gap-2">
          <CheckCircle2 className="h-4 w-4" />
          <span>{notice}</span>
        </div>
      )}

      <form onSubmit={handleSave} className="rounded border border-slate-200 bg-white p-5 space-y-4">
        <h2 className="font-display text-base font-semibold text-[#0F2544]">
          Accounting &amp; Organization Preferences
        </h2>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Organization Name
            </label>
            <input
              type="text"
              disabled={user.role !== 'admin'}
              value={settings.companyName}
              onChange={(e) => setSettings({ ...settings, companyName: e.target.value })}
              className="w-full rounded border border-slate-300 px-3 py-2 text-sm disabled:bg-slate-50"
            />
          </div>
          <div>
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Invoice Round-Off Tolerance (₹)
            </label>
            <input
              type="text"
              disabled={user.role !== 'admin'}
              value={settings.defaultRoundOffTolerance}
              onChange={(e) =>
                setSettings({ ...settings, defaultRoundOffTolerance: e.target.value })
              }
              className="w-full rounded border border-slate-300 px-3 py-2 text-sm font-mono disabled:bg-slate-50"
            />
          </div>
        </div>

        {user.role === 'admin' && (
          <div className="pt-2 flex justify-end">
            <button
              type="submit"
              disabled={saving}
              className="inline-flex items-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white text-sm font-medium px-4 py-2 cursor-pointer"
            >
              <Save className="h-4 w-4" />
              {saving ? 'Saving...' : 'Save Settings'}
            </button>
          </div>
        )}
      </form>

      {/* Infrastructure & Coolify PostgreSQL Deployment */}
      <div className="rounded border border-slate-200 bg-white p-5 space-y-3">
        <div className="flex items-center gap-2">
          <Database className="h-4 w-4 text-[#0F2544]" />
          <h2 className="font-display text-base font-semibold text-[#0F2544]">
            Coolify PostgreSQL &amp; Persistent Storage
          </h2>
        </div>
        <div className="text-xs text-slate-600 space-y-1.5">
          <div>
            Storage Mode: <strong className="text-slate-900">{deployment?.databaseTarget}</strong>
          </div>
          {deployment?.storageDir && (
            <div>
              File Storage Path:{' '}
              <code className="font-mono bg-slate-100 px-1.5 py-0.5 rounded">
                {deployment.storageDir}
              </code>{' '}
              ({deployment.storageWritable ? 'writable' : 'check volume permissions'})
            </div>
          )}
          <div>
            PostgreSQL Migrations (auto-applied safely on startup):{' '}
            <code className="font-mono bg-slate-100 px-1.5 py-0.5 rounded">
              migrations/001_initial_schema.sql
            </code>
            ,{' '}
            <code className="font-mono bg-slate-100 px-1.5 py-0.5 rounded">
              migrations/002_persistence_hardening.sql
            </code>
          </div>
          <div>
            Persistent Volumes for Coolify: mount <code className="font-mono">/app/storage</code>{' '}
            (and optionally <code className="font-mono">/app/data</code>) and configure{' '}
            <code className="font-mono">DATABASE_URL</code> in Coolify environment variables.
          </div>
        </div>

        {user.role === 'admin' && (
          <div className="pt-3 border-t border-slate-100 flex items-center justify-between">
            <span className="text-xs text-slate-600">
              Export all clients, extracted invoices, and reconciliation records as JSON.
            </span>
            <button
              type="button"
              onClick={handleDownloadBackup}
              className="inline-flex items-center gap-1.5 rounded border border-[#0F2544] px-3 py-1.5 text-xs font-medium text-[#0F2544] hover:bg-[#0F2544] hover:text-white cursor-pointer whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Download Backup
            </button>
          </div>
        )}
      </div>
    </div>
  );
}
