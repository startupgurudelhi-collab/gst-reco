import { useCallback, useEffect, useState, type FormEvent } from 'react';
import { Edit3, Plus, Shield, UserCheck, UserX, X } from 'lucide-react';
import { apiFetch } from '../lib/api.ts';
import type { ClientRecord, SafeUser } from '../shared/types.ts';

interface StaffManagementViewProps {
  token: string;
  clients: ClientRecord[];
}

export function StaffManagementView({ token, clients }: StaffManagementViewProps) {
  const [users, setUsers] = useState<SafeUser[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');

  const [showModal, setShowModal] = useState(false);
  const [editingUser, setEditingUser] = useState<SafeUser | null>(null);
  const [name, setName] = useState('');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [assignedClientIds, setAssignedClientIds] = useState<string[]>([]);
  const [saving, setSaving] = useState(false);

  const loadStaff = useCallback(async () => {
    setLoading(true);
    setError('');
    try {
      const res = await apiFetch<{ users: SafeUser[] }>('/api/staff', token);
      setUsers(res.users);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to load staff users.');
    } finally {
      setLoading(false);
    }
  }, [token]);

  useEffect(() => {
    loadStaff();
  }, [loadStaff]);

  function openCreate() {
    setEditingUser(null);
    setName('');
    setEmail('');
    setPassword('');
    setAssignedClientIds([]);
    setShowModal(true);
  }

  function openEdit(u: SafeUser) {
    setEditingUser(u);
    setName(u.name);
    setEmail(u.email);
    setPassword('');
    setAssignedClientIds([...u.assignedClientIds]);
    setShowModal(true);
  }

  function toggleClientAssign(clientId: string) {
    setAssignedClientIds((prev) =>
      prev.includes(clientId) ? prev.filter((id) => id !== clientId) : [...prev, clientId]
    );
  }

  async function handleSave(e: FormEvent) {
    e.preventDefault();
    setError('');
    setSaving(true);
    try {
      if (editingUser) {
        await apiFetch(`/api/staff/${editingUser.id}`, token, {
          method: 'PATCH',
          body: JSON.stringify({
            name,
            password: password || undefined,
            assignedClientIds,
          }),
        });
      } else {
        await apiFetch('/api/staff', token, {
          method: 'POST',
          body: JSON.stringify({
            name,
            email,
            password,
            assignedClientIds,
          }),
        });
      }
      setShowModal(false);
      await loadStaff();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to save staff account.');
    } finally {
      setSaving(false);
    }
  }

  async function handleToggleActive(u: SafeUser) {
    try {
      await apiFetch(`/api/staff/${u.id}`, token, {
        method: 'PATCH',
        body: JSON.stringify({ active: !u.active }),
      });
      await loadStaff();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to update staff status.');
    }
  }

  const clientNameMap = new Map(clients.map((c) => [c.id, c.name]));

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
        <div>
          <h1 className="font-display text-2xl font-bold text-[#0F2544]">Staff Management</h1>
          <p className="text-sm text-slate-600 mt-0.5">
            Admin-controlled staff credentials and per-client access assignments.
          </p>
        </div>
        <button
          onClick={openCreate}
          className="inline-flex items-center gap-2 rounded bg-[#EA580C] hover:bg-[#C2410C] text-white text-sm font-medium px-4 py-2 cursor-pointer whitespace-nowrap"
        >
          <Plus className="h-4 w-4" />
          Add Staff Account
        </button>
      </div>

      {error && (
        <div className="rounded border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800">
          {error}
        </div>
      )}

      <div className="rounded border border-slate-200 bg-white overflow-x-auto">
        {loading ? (
          <div className="p-8 text-center text-sm text-slate-500">Loading accounts...</div>
        ) : (
          <table className="w-full text-left border-collapse text-sm">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-600">
                <th className="py-3 px-4">Name</th>
                <th className="py-3 px-4">Email</th>
                <th className="py-3 px-4">Role</th>
                <th className="py-3 px-4">Assigned Clients</th>
                <th className="py-3 px-4">Status</th>
                <th className="py-3 px-4 text-right">Actions</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {users.map((u) => (
                <tr key={u.id} className="hover:bg-slate-50">
                  <td className="py-3 px-4 font-medium text-slate-900">{u.name}</td>
                  <td className="py-3 px-4 font-mono text-xs text-slate-700">{u.email}</td>
                  <td className="py-3 px-4 text-xs">
                    {u.role === 'admin' ? (
                      <span className="inline-flex items-center gap-1 font-semibold text-[#0F2544]">
                        <Shield className="h-3.5 w-3.5 text-[#EA580C]" /> Super Admin
                      </span>
                    ) : (
                      <span className="text-slate-700">Staff</span>
                    )}
                  </td>
                  <td className="py-3 px-4 text-xs text-slate-600">
                    {u.role === 'admin'
                      ? 'All Clients (Full Access)'
                      : u.assignedClientIds.length === 0
                        ? 'None assigned'
                        : u.assignedClientIds
                            .map((id) => clientNameMap.get(id) || id)
                            .join(', ')}
                  </td>
                  <td className="py-3 px-4 text-xs">
                    <span
                      className={
                        u.active ? 'text-emerald-700 font-medium' : 'text-red-700 font-medium'
                      }
                    >
                      {u.active ? 'Active' : 'Disabled'}
                    </span>
                  </td>
                  <td className="py-3 px-4 text-right whitespace-nowrap space-x-2">
                    {u.role !== 'admin' && (
                      <>
                        <button
                          onClick={() => openEdit(u)}
                          className="inline-flex items-center gap-1 text-xs font-medium text-[#0F2544] hover:text-[#EA580C] cursor-pointer"
                        >
                          <Edit3 className="h-3.5 w-3.5" /> Edit
                        </button>
                        <button
                          onClick={() => handleToggleActive(u)}
                          className="inline-flex items-center gap-1 text-xs font-medium text-slate-600 hover:text-[#0F2544] cursor-pointer"
                        >
                          {u.active ? (
                            <>
                              <UserX className="h-3.5 w-3.5" /> Disable
                            </>
                          ) : (
                            <>
                              <UserCheck className="h-3.5 w-3.5" /> Enable
                            </>
                          )}
                        </button>
                      </>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>

      {showModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="w-full max-w-lg rounded border border-slate-200 bg-white shadow-lg">
            <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4">
              <h3 className="font-display text-base font-semibold text-[#0F2544]">
                {editingUser ? `Edit Staff: ${editingUser.name}` : 'Create Staff Account'}
              </h3>
              <button
                onClick={() => setShowModal(false)}
                className="text-slate-400 hover:text-slate-700 cursor-pointer"
              >
                <X className="h-5 w-5" />
              </button>
            </div>

            <form onSubmit={handleSave} className="p-5 space-y-4">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">Full Name</label>
                <input
                  type="text"
                  required
                  value={name}
                  onChange={(e) => setName(e.target.value)}
                  className="w-full rounded border border-slate-300 px-3 py-2 text-sm"
                />
              </div>

              {!editingUser && (
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Login Email
                  </label>
                  <input
                    type="email"
                    required
                    value={email}
                    onChange={(e) => setEmail(e.target.value)}
                    className="w-full rounded border border-slate-300 px-3 py-2 text-sm"
                  />
                </div>
              )}

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  {editingUser ? 'Reset Password (leave blank to keep current)' : 'Password'}
                </label>
                <input
                  type="password"
                  required={!editingUser}
                  minLength={editingUser && !password ? undefined : 8}
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder="Minimum 8 characters"
                  className="w-full rounded border border-slate-300 px-3 py-2 text-sm"
                />
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1.5">
                  Assigned Clients ({assignedClientIds.length} selected)
                </label>
                {clients.length === 0 ? (
                  <div className="text-xs text-slate-500 rounded border border-slate-200 p-3">
                    No clients created yet. Create clients first to assign them.
                  </div>
                ) : (
                  <div className="max-h-44 overflow-y-auto rounded border border-slate-200 divide-y divide-slate-100">
                    {clients.map((c) => (
                      <label
                        key={c.id}
                        className="flex items-center gap-2.5 px-3 py-2 text-xs hover:bg-slate-50 cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={assignedClientIds.includes(c.id)}
                          onChange={() => toggleClientAssign(c.id)}
                          className="rounded border-slate-300"
                        />
                        <span className="font-medium text-slate-800">{c.name}</span>
                        <span className="font-mono text-slate-500 ml-auto">{c.gstin}</span>
                      </label>
                    ))}
                  </div>
                )}
              </div>

              <div className="flex items-center justify-end gap-3 pt-2 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => setShowModal(false)}
                  className="rounded border border-slate-300 px-4 py-2 text-xs font-medium text-slate-700 cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={saving}
                  className="rounded bg-[#EA580C] hover:bg-[#C2410C] text-white px-4 py-2 text-xs font-medium cursor-pointer"
                >
                  {saving ? 'Saving...' : editingUser ? 'Save Staff' : 'Create Staff'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
