import { useCallback, useEffect, useState } from 'react';
import {
  Building2,
  FileSpreadsheet,
  FileText,
  GitCompare,
  LayoutDashboard,
  LogOut,
  Menu,
  Settings,
  Users,
  X,
} from 'lucide-react';
import { ClientsView } from './components/ClientsView.tsx';
import { DashboardView } from './components/DashboardView.tsx';
import { Gstr1TemplateManagerView } from './components/Gstr1TemplateManagerView.tsx';
import { ImsReconciliationView } from './components/ImsReconciliationView.tsx';
import { InvoiceProcessingView } from './components/InvoiceProcessingView.tsx';
import { LoginScreen } from './components/LoginScreen.tsx';
import { SettingsView } from './components/SettingsView.tsx';
import { StaffManagementView } from './components/StaffManagementView.tsx';
import { apiFetch } from './lib/api.ts';
import type { ClientRecord, SafeUser } from './shared/types.ts';

type NavKey =
  | 'dashboard'
  | 'clients'
  | 'processing'
  | 'reconciliation'
  | 'gstr1_templates'
  | 'staff'
  | 'settings';

export default function App() {
  const [checkingBootstrap, setCheckingBootstrap] = useState(true);
  const [needsAdminSetup, setNeedsAdminSetup] = useState(false);

  // Token and session kept strictly in React memory (never localStorage)
  const [token, setToken] = useState<string | null>(null);
  const [user, setUser] = useState<SafeUser | null>(null);

  const [nav, setNav] = useState<NavKey>('dashboard');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [clients, setClients] = useState<ClientRecord[]>([]);
  const [activeClientId, setActiveClientId] = useState<string | null>(null);

  useEffect(() => {
    apiFetch<{ needsAdminSetup: boolean }>('/api/auth/bootstrap-status', null)
      .then((res) => setNeedsAdminSetup(res.needsAdminSetup))
      .catch(() => setNeedsAdminSetup(false))
      .finally(() => setCheckingBootstrap(false));
  }, []);

  const refreshClients = useCallback(async () => {
    if (!token) return;
    try {
      const res = await apiFetch<{ clients: ClientRecord[] }>('/api/clients', token);
      setClients(res.clients);
      setActiveClientId((prev) => {
        if (prev && res.clients.some((c) => c.id === prev)) return prev;
        return res.clients[0]?.id ?? null;
      });
    } catch {
      // handled at view level if needed
    }
  }, [token]);

  useEffect(() => {
    if (token && user) {
      refreshClients();
    }
  }, [token, user, refreshClients]);

  async function handleLogout() {
    if (token) {
      try {
        await apiFetch('/api/auth/logout', token, { method: 'POST' });
      } catch {
        // ignore network error on logout
      }
    }
    setToken(null);
    setUser(null);
    setClients([]);
    setActiveClientId(null);
    setNav('dashboard');
  }

  if (checkingBootstrap) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center text-sm text-slate-600">
        Initializing LEGOMARK GST SMART...
      </div>
    );
  }

  if (!token || !user) {
    return (
      <LoginScreen
        needsAdminSetup={needsAdminSetup}
        onAuthenticated={(newToken, loggedInUser) => {
          setNeedsAdminSetup(false);
          setToken(newToken);
          setUser(loggedInUser);
        }}
      />
    );
  }

  const navItems: Array<{ key: NavKey; label: string; icon: typeof LayoutDashboard; adminOnly?: boolean }> = [
    { key: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
    { key: 'clients', label: 'Clients', icon: Building2 },
    { key: 'processing', label: 'Invoice Processing', icon: FileText },
    { key: 'reconciliation', label: 'IMS Reconciliation', icon: GitCompare },
    { key: 'gstr1_templates', label: 'GSTR-1 Templates', icon: FileSpreadsheet, adminOnly: true },
    { key: 'staff', label: 'Staff Management', icon: Users, adminOnly: true },
    { key: 'settings', label: 'Settings', icon: Settings },
  ];

  const visibleNavItems = navItems.filter((item) => !item.adminOnly || user.role === 'admin');
  const activeClient = clients.find((c) => c.id === activeClientId) || null;

  function selectClientAndGo(clientId: string, target: 'processing' | 'reconciliation') {
    setActiveClientId(clientId);
    setNav(target);
    setMobileMenuOpen(false);
  }

  const sidebarContent = (
    <div className="flex h-full flex-col bg-[#0F2544] text-white">
      <div className="flex items-center justify-between px-5 py-4 border-b border-white/10">
        <div className="flex items-center gap-2.5">
          <div className="h-8 w-8 rounded bg-[#EA580C] flex items-center justify-center font-display font-bold text-white">
            L
          </div>
          <div className="leading-tight">
            <div className="font-display text-sm font-bold tracking-tight">LEGOMARK</div>
            <div className="text-[11px] text-slate-300">GST SMART</div>
          </div>
        </div>
        <button
          type="button"
          onClick={() => setMobileMenuOpen(false)}
          className="lg:hidden text-slate-300 hover:text-white cursor-pointer"
        >
          <X className="h-5 w-5" />
        </button>
      </div>

      <nav className="flex-1 px-3 py-4 space-y-1">
        {visibleNavItems.map((item) => {
          const Icon = item.icon;
          const active = nav === item.key;
          return (
            <button
              key={item.key}
              type="button"
              onClick={() => {
                setNav(item.key);
                setMobileMenuOpen(false);
              }}
              className={`w-full flex items-center gap-3 rounded px-3 py-2.5 text-sm font-medium transition-colors cursor-pointer whitespace-nowrap ${
                active
                  ? 'bg-[#EA580C] text-white'
                  : 'text-slate-200 hover:bg-white/10 hover:text-white'
              }`}
            >
              <Icon className="h-4 w-4 shrink-0" />
              <span>{item.label}</span>
            </button>
          );
        })}
      </nav>

      <div className="border-t border-white/10 p-4 space-y-3">
        <div className="text-xs">
          <div className="font-semibold text-white truncate">{user.name}</div>
          <div className="text-slate-300 truncate">{user.email}</div>
          <div className="text-[11px] text-orange-300 mt-0.5">
            {user.role === 'admin' ? 'Super Admin' : 'Staff Account'}
          </div>
        </div>
        <button
          type="button"
          onClick={handleLogout}
          className="w-full inline-flex items-center justify-center gap-2 rounded border border-white/20 px-3 py-2 text-xs font-medium text-slate-200 hover:bg-white/10 hover:text-white cursor-pointer"
        >
          <LogOut className="h-3.5 w-3.5" />
          Sign Out
        </button>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-slate-50 flex">
      {/* Desktop Sidebar */}
      <aside className="hidden lg:block w-64 shrink-0 sticky top-0 h-screen">
        {sidebarContent}
      </aside>

      {/* Mobile Sidebar Drawer */}
      {mobileMenuOpen && (
        <div className="fixed inset-0 z-50 lg:hidden flex">
          <div className="w-64 h-full">{sidebarContent}</div>
          <div
            className="flex-1 bg-slate-900/50"
            onClick={() => setMobileMenuOpen(false)}
          />
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 min-w-0 flex flex-col">
        <header className="sticky top-0 z-30 bg-white border-b border-slate-200 px-4 sm:px-6 py-3 flex items-center justify-between gap-4">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="lg:hidden p-1.5 rounded text-slate-600 hover:bg-slate-100 cursor-pointer"
            >
              <Menu className="h-5 w-5" />
            </button>
            <div className="text-sm font-medium text-slate-700 truncate">
              {activeClient ? (
                <>
                  <span className="text-slate-400 mr-2">Client Workspace:</span>
                  <span className="font-semibold text-[#0F2544]">{activeClient.name}</span>
                  <span className="hidden sm:inline ml-2 font-mono text-xs text-slate-500">
                    {activeClient.gstin}
                  </span>
                </>
              ) : (
                <span className="text-slate-500">LEGOMARK INDIA — GST Smart Reconciliation</span>
              )}
            </div>
          </div>

          <div className="flex items-center gap-3 shrink-0">
            {clients.length > 0 && (
              <select
                value={activeClientId || ''}
                onChange={(e) => setActiveClientId(e.target.value)}
                aria-label="Switch Active Client"
                className="hidden md:block rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium text-[#0F2544] max-w-[240px]"
              >
                {clients.map((c) => (
                  <option key={c.id} value={c.id}>
                    {c.name}
                  </option>
                ))}
              </select>
            )}
          </div>
        </header>

        <main className="flex-1 p-4 sm:p-6 lg:p-8 max-w-[1400px] w-full mx-auto">
          {nav === 'dashboard' && (
            <DashboardView
              token={token}
              clients={clients}
              activeClient={activeClient}
              onSelectClientAndNavigate={selectClientAndGo}
              onNavigate={(target) => setNav(target)}
            />
          )}

          {nav === 'clients' && (
            <ClientsView
              token={token}
              user={user}
              clients={clients}
              activeClientId={activeClientId}
              onClientsChanged={refreshClients}
              onOpenWorkspace={selectClientAndGo}
            />
          )}

          {nav === 'processing' && (
            <InvoiceProcessingView
              token={token}
              userRole={user.role}
              clients={clients}
              activeClientId={activeClientId}
              onSelectClient={(id) => setActiveClientId(id)}
              onNavigateClients={() => setNav('clients')}
            />
          )}

          {nav === 'reconciliation' && (
            <ImsReconciliationView
              token={token}
              clients={clients}
              activeClientId={activeClientId}
              onSelectClient={(id) => setActiveClientId(id)}
              onNavigateClients={() => setNav('clients')}
            />
          )}

          {nav === 'gstr1_templates' && user.role === 'admin' && (
            <Gstr1TemplateManagerView token={token} />
          )}

          {nav === 'staff' && user.role === 'admin' && (
            <StaffManagementView token={token} clients={clients} />
          )}

          {nav === 'settings' && <SettingsView token={token} user={user} />}
        </main>
      </div>
    </div>
  );
}
