import { useState, type FormEvent } from 'react';
import { Building2, Edit3, FolderOpen, Plus, Search, Trash2, X } from 'lucide-react';
import { apiFetch } from '../lib/api.ts';
import type { ClientRecord, SafeUser } from '../shared/types.ts';

interface ClientsViewProps {
  token: string;
  user: SafeUser;
  clients: ClientRecord[];
  activeClientId: string | null;
  onClientsChanged: () => Promise<void>;
  onOpenWorkspace: (clientId: string, target: 'processing' | 'reconciliation') => void;
}

const FY_OPTIONS = ['2024-25', '2025-26', '2026-27', '2027-28'];
const PERIOD_OPTIONS = [
  '04/2026', '05/2026', '06/2026', '07/2026', '08/2026', '09/2026',
  '10/2026', '11/2026', '12/2026', '01/2027', '02/2027', '03/2027',
];

export function ClientsView({
  token,
  user,
  clients,
  activeClientId,
  onClientsChanged,
  onOpenWorkspace,
}: ClientsViewProps) {
  const [search, setSearch] = useState('');
  const [showModal, setShowModal] = useState(false);
  const [editingClient, setEditingClient] = useState<ClientRecord | null>(null);

  const [name, setName] = useState('');
  const [gstin, setGstin] = useState('');
  const [fy, setFy] = useState('2026-27');
  const [period, setPeriod] = useState('10/2026');
  const [notes, setNotes] = useState('');
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState('');

  function openCreateModal() {
    setEditingClient(null);
    setName('');
    setGstin('');
    setFy('2026-27');
    setPeriod('10/2026');
    setNotes('');
    setError('');
    setShowModal(true);
  }

  function openEditModal(c: ClientRecord) {
    setEditingClient(c);
    setName(c.name);
    setGstin(c.gstin);
    setFy(c.defaultFinancialYear);
    setPeriod(c.defaultReturnPeriod);
    setNotes(c.notes || '');
    setError('');
    setShowModal(true);
  }

  async function handleSave(e: FormEvent) {
    e.preventDefault();
    setError('');
    setSaving(true);
    try {
      if (editingClient) {
        await apiFetch(`/api/clients/${editingClient.id}`, token, {
          method: 'PATCH',
          body: JSON.stringify({
            name,
            gstin: gstin.toUpperCase(),
            defaultFinancialYear: fy,
            defaultReturnPeriod: period,
            notes,
          }),
        });
      } else {
        await apiFetch('/api/clients', token, {
          method: 'POST',
          body: JSON.stringify({
            name,
            gstin: gstin.toUpperCase(),
            defaultFinancialYear: fy,
            defaultReturnPeriod: period,
            notes,
          }),
        });
      }
      await onClientsChanged();
      setShowModal(false);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save client.');
    } finally {
      setSaving(false);
    }
  }

  async function handleDelete(client: ClientRecord) {
    if (!window.confirm(`Delete client "${client.name}" and all its isolated invoices/exports?`)) {
      return;
    }
    try {
      await apiFetch(`/api/clients/${client.id}`, token, { method: 'DELETE' });
      await onClientsChanged();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to delete client.');
    }
  }

  const filtered = clients.filter(
    (c) =>
      c.name.toLowerCase().includes(search.toLowerCase()) ||
      c.gstin.toLowerCase().includes(search.toLowerCase())
  );

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold text-[#0F2544]">Clients</h1>
          <p className="text-sm text-slate-600 mt-0.5">
            Each client maintains isolated PDFs, extracted invoices, BUSY exports, and IMS
            reconciliations.
          </p>
        </div>
        <button
          onClick={openCreateModal}
          className="inline-flex items-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white text-sm font-medium px-4 py-2 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <Plus className="h-4 w-4" />
          Add Client
        </button>
      </div>

      {/* Search Bar */}
      <div className="flex items-center gap-3">
        <div className="relative flex-1 max-w-md">
          <Search className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Filter by client name or GSTIN..."
            className="w-full rounded border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 focus:border-[#0F2544] focus:outline-none"
          />
        </div>
      </div>

      {/* Clients Table */}
      <div className="rounded border border-slate-200 bg-white overflow-x-auto">
        {filtered.length === 0 ? (
          <div className="p-12 text-center">
            <Building2 className="h-8 w-8 text-slate-300 mx-auto mb-3" />
            <div className="text-sm font-medium text-slate-900">
              {clients.length === 0 ? 'No clients created or assigned yet' : 'No matching clients'}
            </div>
            <p className="text-xs text-slate-500 mt-1">
              {clients.length === 0
                ? 'Create a client (e.g. ASR SHIPPING SERVICES — 07DRCPS8617F2ZH) to start processing invoices.'
                : 'Try adjusting your search query.'}
            </p>
            {clients.length === 0 && (
              <button
                onClick={openCreateModal}
                className="mt-4 inline-flex items-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white text-xs font-medium px-3.5 py-2 cursor-pointer"
              >
                <Plus className="h-3.5 w-3.5" /> Add First Client
              </button>
            )}
          </div>
        ) : (
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                <th className="py-3 px-4">Client Name</th>
                <th className="py-3 px-4">GSTIN</th>
                <th className="py-3 px-4">State</th>
                <th className="py-3 px-4">Default FY</th>
                <th className="py-3 px-4">Return Period</th>
                <th className="py-3 px-4 text-right">Workspace Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-sm">
              {filtered.map((c) => {
                const isActive = c.id === activeClientId;
                return (
                  <tr key={c.id} className={isActive ? 'bg-orange-50/40' : 'hover:bg-slate-50'}>
                    <td className="py-3 px-4 font-medium text-slate-900">
                      {c.name}
                      {isActive && (
                        <span className="ml-2 text-xs font-medium text-[#EA580C]">Active</span>
                      )}
                    </td>
                    <td className="py-3 px-4 font-mono text-xs text-slate-700 tabular-nums">
                      {c.gstin}
                    </td>
                    <td className="py-3 px-4 font-mono text-xs text-slate-600 tabular-nums">
                      {c.stateCode}
                    </td>
                    <td className="py-3 px-4 font-mono text-xs text-slate-700 tabular-nums">
                      {c.defaultFinancialYear}
                    </td>
                    <td className="py-3 px-4 font-mono text-xs text-slate-700 tabular-nums">
                      {c.defaultReturnPeriod}
                    </td>
                    <td className="py-3 px-4 text-right">
                      <div className="inline-flex items-center gap-2">
                        <button
                          onClick={() => onOpenWorkspace(c.id, 'processing')}
                          className="inline-flex items-center gap-1.5 rounded bg-[#0F2544] hover:bg-[#16325C] text-white text-xs font-medium px-2.5 py-1.5 whitespace-nowrap cursor-pointer"
                        >
                          <FolderOpen className="h-3.5 w-3.5" />
                          Invoices
                        </button>
                        <button
                          onClick={() => onOpenWorkspace(c.id, 'reconciliation')}
                          className="inline-flex items-center gap-1.5 rounded border border-slate-300 hover:border-[#0F2544] text-slate-700 hover:text-[#0F2544] text-xs font-medium px-2.5 py-1.5 whitespace-nowrap cursor-pointer"
                        >
                          IMS Recon
                        </button>
                        <button
                          onClick={() => openEditModal(c)}
                          title="Edit Client"
                          className="p-1.5 rounded text-slate-500 hover:text-[#0F2544] hover:bg-slate-100 cursor-pointer"
                        >
                          <Edit3 className="h-4 w-4" />
                        </button>
                        {user.role === 'admin' && (
                          <button
                            onClick={() => handleDelete(c)}
                            title="Delete Client"
                            className="p-1.5 rounded text-slate-400 hover:text-red-700 hover:bg-red-50 cursor-pointer"
                          >
                            <Trash2 className="h-4 w-4" />
                          </button>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>

      {/* Create / Edit Modal */}
      {showModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="w-full max-w-lg rounded border border-slate-200 bg-white shadow-lg">
            <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4">
              <h3 className="font-display text-base font-semibold text-[#0F2544]">
                {editingClient ? 'Edit Client' : 'Create New Client'}
              </h3>
              <button
                onClick={() => setShowModal(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
              >
                <X className="h-5 w-5" />
              </button>
            </div>
            <form onSubmit={handleSave} className="p-5 space-y-4">
              {error && (
                <div className="rounded border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-800">
                  {error}
                </div>
              )}
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Client Legal / Trade Name
                </label>
                <input
                  type="text"
                  required
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  placeholder="e.g. ASR SHIPPING SERVICES"
                  className="w-full rounded border border-slate-300 px-3 py-2 text-sm focus:border-[#0F2544] focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  15-Character GSTIN
                </label>
                <input
                  type="text"
                  required
                  maxLength={15}
                  value={gstin}
                  onChange={(e) => setGstin(e.target.value.toUpperCase())}
                  placeholder="e.g. 07DRCPS8617F2ZH"
                  className="w-full rounded border border-slate-300 px-3 py-2 text-sm font-mono uppercase focus:border-[#0F2544] focus:outline-none"
                />
              </div>

              <div className="grid grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Financial Year
                  </label>
                  <select
                    value={fy}
                    onChange={(e) => setFy(e.target.value)}
                    className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm focus:border-[#0F2544] focus:outline-none"
                  >
                    {FY_OPTIONS.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Return Period (MM/YYYY)
                  </label>
                  <select
                    value={period}
                    onChange={(e) => setPeriod(e.target.value)}
                    className="w-full rounded border border-slate-300 bg-white px-3 py-2 text-sm font-mono focus:border-[#0F2544] focus:outline-none"
                  >
                    {PERIOD_OPTIONS.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Notes (Optional)
                </label>
                <textarea
                  rows={2}
                  value={notes}
                  onChange={(e) => setNotes(e.target.value)}
                  className="w-full rounded border border-slate-300 px-3 py-2 text-sm focus:border-[#0F2544] focus:outline-none"
                />
              </div>

              <div className="flex items-center justify-end gap-3 pt-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setShowModal(false)}
                  className="rounded border border-slate-300 px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={saving}
                  className="rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-60 px-4 py-2 text-sm font-medium text-white cursor-pointer"
                >
                  {saving ? 'Saving...' : editingClient ? 'Save Changes' : 'Create Client'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
