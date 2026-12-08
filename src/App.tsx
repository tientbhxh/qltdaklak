import { useState } from 'react';
import { MasterDataPage } from '@core/master-data/MasterDataPage';
import { UsersAuditPage } from '@core/master-data/UsersAuditPage';
import { ModuleRegistry } from '@core/registry/module-registry';
import { AppShell, type NavTab } from '@core/ui/AppShell';
import { ConfirmProvider } from '@core/ui/ConfirmDialog';
import { LoginPage } from '@core/ui/LoginPage';
import { HSSV_MODULE_MANIFEST } from '@modules/hssv-tach-so-thu/manifest';
import { DashboardPage } from '@modules/hssv-tach-so-thu/pages/DashboardPage';
import { HssvParamsPage } from '@modules/hssv-tach-so-thu/pages/HssvParamsPage';
import { ImportBackupPage } from '@modules/hssv-tach-so-thu/pages/ImportBackupPage';
import { ReportsPage } from '@modules/hssv-tach-so-thu/pages/ReportsPage';
import { UnitDetailPage } from '@modules/hssv-tach-so-thu/pages/UnitDetailPage';
import { UnitListPage } from '@modules/hssv-tach-so-thu/pages/UnitListPage';
import { AppStoreProvider, useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

ModuleRegistry.register(HSSV_MODULE_MANIFEST);

function MainRouter() {
  const { ready, currentUser } = useAppStore();
  const [activeTab, setActiveTab] = useState<NavTab>('dashboard');
  const [selectedUnit, setSelectedUnit] = useState<string | null>(null);

  if (!ready) {
    return (
      <div className="flex min-h-screen items-center justify-center bg-slate-50 text-sm font-semibold text-slate-600">
        Đang tải dữ liệu hệ thống...
      </div>
    );
  }

  if (!currentUser) {
    return <LoginPage />;
  }

  const openUnit = (maDonVi: string) => {
    setSelectedUnit(maDonVi);
    setActiveTab('units');
  };

  const handleSelectTab = (tab: NavTab) => {
    if (tab !== 'units') setSelectedUnit(null);
    setActiveTab(tab);
  };

  return (
    <AppShell activeTab={activeTab} onSelectTab={handleSelectTab}>
      {activeTab === 'dashboard' && <DashboardPage onOpenUnit={openUnit} />}
      {activeTab === 'units' &&
        (selectedUnit ? (
          <UnitDetailPage maDonVi={selectedUnit} onBack={() => setSelectedUnit(null)} />
        ) : (
          <UnitListPage onOpenUnit={openUnit} />
        ))}
      {activeTab === 'reports' && <ReportsPage />}
      {activeTab === 'import' && <ImportBackupPage />}
      {activeTab === 'hssv_params' && <HssvParamsPage />}
      {activeTab === 'master_data' && <MasterDataPage />}
      {activeTab === 'users_audit' && <UsersAuditPage />}
    </AppShell>
  );
}

export function App() {
  return (
    <AppStoreProvider>
      <ConfirmProvider>
        <MainRouter />
      </ConfirmProvider>
    </AppStoreProvider>
  );
}

export default App;
