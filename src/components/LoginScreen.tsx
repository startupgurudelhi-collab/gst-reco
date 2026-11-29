import { useState, type FormEvent } from 'react';
import { Lock, Mail, ShieldCheck, User } from 'lucide-react';
import { apiFetch } from '../lib/api.ts';
import type { SafeUser } from '../shared/types.ts';

interface LoginScreenProps {
  needsAdminSetup: boolean;
  onAuthenticated: (token: string, user: SafeUser) => void;
}

export function LoginScreen({ needsAdminSetup, onAuthenticated }: LoginScreenProps) {
  const [name, setName] = useState('Super Admin');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');

  async function handleSubmit(e: FormEvent) {
    e.preventDefault();
    setError('');

    if (needsAdminSetup) {
      if (password.length < 8) {
        setError('Password must be at least 8 characters.');
        return;
      }
      if (password !== confirmPassword) {
        setError('Passwords do not match.');
        return;
      }
      setLoading(true);
      try {
        const res = await apiFetch<{ token: string; user: SafeUser }>('/api/auth/setup-admin', null, {
          method: 'POST',
          body: JSON.stringify({ name, email, password }),
        });
        onAuthenticated(res.token, res.user);
      } catch (err) {
        setError(err instanceof Error ? err.message : 'Failed to initialize Super Admin.');
      } finally {
        setLoading(false);
      }
      return;
    }

    setLoading(true);
    try {
      const res = await apiFetch<{ token: string; user: SafeUser }>('/api/auth/login', null, {
        method: 'POST',
        body: JSON.stringify({ email, password }),
      });
      onAuthenticated(res.token, res.user);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Sign-in failed.');
    } finally {
      setLoading(false);
    }
  }

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col lg:flex-row">
      {/* Left Brand Panel */}
      <div className="lg:w-[44%] bg-[#0F2544] text-white p-8 lg:p-14 flex flex-col justify-between">
        <div>
          <div className="flex items-center gap-3">
            <div className="h-9 w-9 rounded bg-[#EA580C] flex items-center justify-center font-display font-bold text-white text-lg">
              L
            </div>
            <div>
              <div className="font-display text-lg font-bold tracking-tight">LEGOMARK INDIA</div>
              <div className="text-xs text-slate-300">GST Smart Reconciliation</div>
            </div>
          </div>

          <div className="mt-14 max-w-md">
            <h1 className="font-display text-3xl lg:text-4xl font-bold leading-tight text-white">
              GST Invoice Extraction &amp; IMS Reconciliation
            </h1>
            <p className="mt-4 text-sm leading-relaxed text-slate-300">
              Convert scanned Sales and Purchase invoice PDFs into verified, BUSY-compatible Excel registers, and reconcile Purchase Registers against GST Portal IMS statements with deterministic accounting precision.
            </p>
          </div>
        </div>

        <div className="mt-12 border-t border-white/15 pt-6 grid grid-cols-2 gap-6 text-xs text-slate-300">
          <div>
            <div className="font-semibold text-white">Module A &amp; B</div>
            <p className="mt-1">Multi-page PDF extraction, decimal GST math validation, and 20/18-column BUSY Excel export.</p>
          </div>
          <div>
            <div className="font-semibold text-white">Module C</div>
            <p className="mt-1">Line-by-line Purchase Register vs GST Portal IMS matching and discrepancy reports.</p>
          </div>
        </div>
      </div>

      {/* Right Auth Form Panel */}
      <div className="flex-1 flex items-center justify-center p-6 lg:p-12 bg-white">
        <div className="w-full max-w-md">
          <div className="mb-8">
            <h2 className="font-display text-2xl font-bold text-[#0F2544]">
              {needsAdminSetup ? 'Initial Super Admin Setup' : 'Sign in to your workspace'}
            </h2>
            <p className="mt-1.5 text-sm text-slate-600">
              {needsAdminSetup
                ? 'Claim the primary Super Admin account to manage clients, staff credentials, and GST processing.'
                : 'Enter your LEGOMARK GST SMART credentials to access assigned client workspaces.'}
            </p>
          </div>

          {error && (
            <div className="mb-5 rounded border border-red-200 bg-red-50 px-3.5 py-2.5 text-sm text-red-800">
              {error}
            </div>
          )}

          <form onSubmit={handleSubmit} className="space-y-4">
            {needsAdminSetup && (
              <div>
                <label className="block text-sm font-medium text-slate-700 mb-1.5">
                  Administrator Name
                </label>
                <div className="relative">
                  <User className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    required
                    value={name}
                    onChange={(e) => setName(e.target.value)}
                    placeholder="Super Admin"
                    className="w-full rounded border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 focus:border-[#0F2544] focus:outline-none focus:ring-1 focus:ring-[#0F2544]"
                  />
                </div>
              </div>
            )}

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1.5">
                Email Address
              </label>
              <div className="relative">
                <Mail className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="email"
                  required
                  value={email}
                  onChange={(e) => setEmail(e.target.value)}
                  placeholder="admin@legomark.in"
                  className="w-full rounded border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 focus:border-[#0F2544] focus:outline-none focus:ring-1 focus:ring-[#0F2544]"
                />
              </div>
            </div>

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1.5">
                Password
              </label>
              <div className="relative">
                <Lock className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="password"
                  required
                  minLength={needsAdminSetup ? 8 : 1}
                  value={password}
                  onChange={(e) => setPassword(e.target.value)}
                  placeholder={needsAdminSetup ? 'Minimum 8 characters' : 'Enter password'}
                  className="w-full rounded border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 focus:border-[#0F2544] focus:outline-none focus:ring-1 focus:ring-[#0F2544]"
                />
              </div>
            </div>

            {needsAdminSetup && (
              <div>
                <label className="block text-sm font-medium text-slate-700 mb-1.5">
                  Confirm Password
                </label>
                <div className="relative">
                  <ShieldCheck className="h-4 w-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="password"
                    required
                    minLength={8}
                    value={confirmPassword}
                    onChange={(e) => setConfirmPassword(e.target.value)}
                    placeholder="Re-enter password"
                    className="w-full rounded border border-slate-300 bg-white pl-9 pr-3 py-2 text-sm text-slate-900 focus:border-[#0F2544] focus:outline-none focus:ring-1 focus:ring-[#0F2544]"
                  />
                </div>
              </div>
            )}

            <button
              type="submit"
              disabled={loading}
              className="w-full mt-2 rounded bg-[#EA580C] hover:bg-[#C2410C] disabled:opacity-60 text-white font-medium text-sm py-2.5 px-4 transition-colors cursor-pointer"
            >
              {loading
                ? needsAdminSetup
                  ? 'Creating Super Admin...'
                  : 'Signing in...'
                : needsAdminSetup
                  ? 'Create Super Admin & Enter Workspace'
                  : 'Sign In'}
            </button>
          </form>
        </div>
      </div>
    </div>
  );
}
