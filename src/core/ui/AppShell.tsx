import { useState } from 'react';
import {
  AlertTriangle,
  Building2,
  ChevronDown,
  ChevronRight,
  Cloud,
  CloudOff,
  FileSpreadsheet,
  FolderCog,
  KeyRound,
  Layers,
  LayoutDashboard,
  Lock,
  LogOut,
  Menu,
  PanelLeftClose,
  PanelLeftOpen,
  RefreshCw,
  Settings,
  Shield,
  SlidersHorizontal,
  UploadCloud,
  X,
} from 'lucide-react';
import { isSupabaseConfigured } from '@core/db/supabase-client';
import { useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

export type NavTab =
  | 'dashboard'
  | 'units'
  | 'reports'
  | 'import'
  | 'hssv_params'
  | 'master_data'
  | 'users_audit';

interface AppShellProps {
  activeTab: NavTab;
  onSelectTab: (tab: NavTab) => void;
  children: React.ReactNode;
}

const ROLE_LABEL: Record<string, { text: string; cls: string }> = {
  admin: { text: 'Admin (Toàn quyền)', cls: 'bg-sky-100 text-sky-800 border-sky-200' },
  leader: { text: 'Lãnh đạo (Chỉ xem)', cls: 'bg-amber-100 text-amber-800 border-amber-200' },
  specialist: { text: 'Chuyên quản', cls: 'bg-teal-100 text-teal-800 border-teal-200' },
};

export function AppShell({ activeTab, onSelectTab, children }: AppShellProps) {
  const {
    state,
    currentUser,
    activeKy,
    cloudStatus,
    cloudError,
    sessionExpired,
    pendingSyncCount,
    lastSyncedAt,
    syncConflict,
    syncFromCloud,
    reauthenticateAndSync,
    resolveSyncConflict,
    setActiveKyId,
    switchTestUser,
    logout,
    changePassword,
  } = useAppStore();

  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [sidebarHidden, setSidebarHidden] = useState(false);
  const [openModule1, setOpenModule1] = useState(false);
  const [openCatalog, setOpenCatalog] = useState(false);
  const [showPwdModal, setShowPwdModal] = useState(false);
  const [oldPwd, setOldPwd] = useState('');
  const [newPwd, setNewPwd] = useState('');
  const [pwdBusy, setPwdBusy] = useState(false);
  const [pwdMsg, setPwdMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [reauthPwd, setReauthPwd] = useState('');
  const [reauthBusy, setReauthBusy] = useState(false);
  const [reauthError, setReauthError] = useState<string | null>(null);
  const [forceOpenReauth, setForceOpenReauth] = useState(false);
  const [conflictBusy, setConflictBusy] = useState(false);

  if (!currentUser) return null;

  const lastSyncedTimeLabel = lastSyncedAt
    ? new Date(lastSyncedAt).toLocaleTimeString('vi-VN', {
        hour: '2-digit',
        minute: '2-digit',
      })
    : null;

  const module1Children: Array<{
    id: NavTab;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
  }> = [
    { id: 'dashboard', label: 'Tổng quan rà soát', icon: LayoutDashboard },
    { id: 'units', label: 'Rà soát theo đơn vị', icon: Building2 },
    { id: 'reports', label: 'Báo cáo tổng hợp', icon: FileSpreadsheet },
    { id: 'import', label: 'Import & Sao lưu', icon: UploadCloud },
    { id: 'hssv_params', label: 'Tham số', icon: SlidersHorizontal },
  ];

  const catalogChildren: Array<{
    id: NavTab;
    label: string;
    icon: React.ComponentType<{ className?: string }>;
  }> = [
    { id: 'master_data', label: 'Đơn vị & Định dạng', icon: Settings },
    { id: 'users_audit', label: 'Tài khoản & Nhật ký', icon: Shield },
  ];

  const roleBadge = ROLE_LABEL[currentUser.role] ?? ROLE_LABEL.specialist!;

  const handleChangePwd = async (e: React.FormEvent) => {
    e.preventDefault();
    setPwdBusy(true);
    try {
      const res = await changePassword(oldPwd, newPwd);
      if (res.ok) {
        setPwdMsg({ ok: true, text: 'Đổi mật khẩu thành công!' });
        setOldPwd('');
        setNewPwd('');
      } else {
        setPwdMsg({ ok: false, text: res.error ?? 'Lỗi đổi mật khẩu' });
      }
    } finally {
      setPwdBusy(false);
    }
  };

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900">
      {/* Sidebar Desktop (thu gọn thành thanh icon hoặc mở rộng) + Mobile Drawer */}
      <aside
        className={`fixed inset-y-0 left-0 z-40 flex flex-col border-r border-slate-200 bg-white transition-all duration-200 lg:static lg:translate-x-0 ${
          mobileMenuOpen ? 'translate-x-0 w-72' : '-translate-x-full w-72'
        } ${sidebarHidden ? 'lg:w-16' : 'lg:w-72'}`}
      >
        <div className="border-b border-slate-200 px-3 py-3">
          {sidebarHidden && (
            <div className="hidden flex-col items-center gap-2 lg:flex">
              <img
                src="./Logo_BHXH.png"
                alt="Logo BHXH"
                className="h-8 w-8 object-contain"
              />
              <button
                type="button"
                onClick={() => setSidebarHidden(false)}
                title="Mở rộng thanh công cụ"
                className="rounded-lg p-1.5 text-slate-500 hover:bg-slate-100 hover:text-sky-700"
              >
                <PanelLeftOpen className="h-4 w-4" />
              </button>
            </div>
          )}

          <div
            className={`flex items-center justify-between gap-2 ${
              sidebarHidden ? 'lg:hidden' : ''
            }`}
          >
            <div className="flex min-w-0 flex-1 items-center gap-2">
              <img
                src="./Logo_BHXH.png"
                alt="Logo BHXH"
                className="h-9 w-9 shrink-0 object-contain"
              />
              <div className="min-w-0 flex-1 text-center">
                <div
                  className="text-[10px] font-bold uppercase leading-snug tracking-tight text-sky-700"
                  title={state.settings.departmentName}
                >
                  {state.settings.departmentName}
                </div>
              </div>
            </div>

            <button
              type="button"
              onClick={() => setSidebarHidden(true)}
              title="Thu gọn thành thanh biểu tượng"
              className="hidden shrink-0 rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 lg:inline-flex"
            >
              <PanelLeftClose className="h-4 w-4" />
            </button>

            <button
              type="button"
              onClick={() => setMobileMenuOpen(false)}
              className="shrink-0 rounded p-1 text-slate-500 hover:bg-slate-100 lg:hidden"
            >
              <X className="h-5 w-5" />
            </button>
          </div>
        </div>

        {/* Thanh icon khi thu gọn trên Desktop */}
        {sidebarHidden && (
          <nav className="hidden flex-1 flex-col items-center gap-1.5 overflow-y-auto px-2 py-3 lg:flex">
            {catalogChildren.map((item) => {
              const Icon = item.icon;
              const active = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  title={`Danh mục: ${item.label}`}
                  onClick={() => onSelectTab(item.id)}
                  className={`flex h-10 w-10 items-center justify-center rounded-lg transition ${
                    active
                      ? 'bg-sky-700 text-white shadow-sm'
                      : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                  }`}
                >
                  <Icon className="h-5 w-5" />
                </button>
              );
            })}

            <div className="my-1.5 h-px w-8 bg-slate-200" />

            {module1Children.map((item) => {
              const Icon = item.icon;
              const active = activeTab === item.id;
              return (
                <button
                  key={item.id}
                  type="button"
                  title={`Tách số thu HSSV: ${item.label}`}
                  onClick={() => onSelectTab(item.id)}
                  className={`flex h-10 w-10 items-center justify-center rounded-lg transition ${
                    active
                      ? 'bg-sky-700 text-white shadow-sm'
                      : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
                  }`}
                >
                  <Icon className="h-5 w-5" />
                </button>
              );
            })}
          </nav>
        )}

        {/* Nhóm Menu chính: Danh mục (trên cùng) & TÁCH SỐ THU HSSV */}
        <nav
          className={`flex-1 space-y-3 overflow-y-auto p-3 ${
            sidebarHidden ? 'lg:hidden' : ''
          }`}
        >
          {/* Nhóm 1: Danh mục dùng chung nhiều module */}
          <div>
            <button
              type="button"
              onClick={() => setOpenCatalog((v) => !v)}
              className="flex w-full items-center justify-between rounded-lg bg-slate-100 px-2.5 py-2 text-left text-xs font-bold uppercase tracking-wide text-slate-700 hover:bg-slate-200"
            >
              <span className="flex items-center gap-1.5">
                <FolderCog className="h-3.5 w-3.5" />
                Danh mục
              </span>
              {openCatalog ? (
                <ChevronDown className="h-3.5 w-3.5" />
              ) : (
                <ChevronRight className="h-3.5 w-3.5" />
              )}
            </button>
            {openCatalog && (
              <div className="mt-1 space-y-0.5 pl-2">
                {catalogChildren.map((item) => {
                  const Icon = item.icon;
                  const active = activeTab === item.id;
                  return (
                    <button
                      key={item.id}
                      type="button"
                      onClick={() => {
                        onSelectTab(item.id);
                        setMobileMenuOpen(false);
                      }}
                      className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left text-sm font-medium transition ${
                        active
                          ? 'bg-sky-700 text-white shadow-sm'
                          : 'text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <Icon className="h-4 w-4 shrink-0" />
                      <span>{item.label}</span>
                    </button>
                  );
                })}
              </div>
            )}
          </div>

          {/* Nhóm 2: TÁCH SỐ THU HSSV */}
          <div>
            <button
              type="button"
              onClick={() => setOpenModule1((v) => !v)}
              className="flex w-full items-center justify-between rounded-lg bg-sky-50 px-2.5 py-2 text-left text-xs font-bold uppercase tracking-wide text-sky-800 hover:bg-sky-100"
            >
              <span className="flex items-center gap-1.5">
                <Layers className="h-3.5 w-3.5" />
                TÁCH SỐ THU HSSV
              </span>
              {openModule1 ? (
                <ChevronDown className="h-3.5 w-3.5" />
              ) : (
                <ChevronRight className="h-3.5 w-3.5" />
              )}
            </button>
            {openModule1 && (
              <div className="mt-1.5 space-y-1.5 pl-2">
                <div className="rounded-lg border border-sky-100 bg-sky-50/50 p-2">
                  <label className="mb-1 block text-[10px] font-bold uppercase tracking-wide text-sky-800">
                    Kỳ báo cáo
                  </label>
                  <select
                    value={activeKy.id}
                    onChange={(e) => setActiveKyId(e.target.value)}
                    className="w-full rounded-md border border-slate-300 bg-white px-2 py-1 text-xs font-semibold text-slate-800 focus:border-sky-600 focus:outline-none"
                  >
                    {state.kyBaoCaos.map((k) => (
                      <option key={k.id} value={k.id}>
                        Kỳ báo cáo năm {k.namHienTai}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="space-y-0.5">
                  {module1Children.map((item) => {
                    const Icon = item.icon;
                    const active = activeTab === item.id;
                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => {
                          onSelectTab(item.id);
                          setMobileMenuOpen(false);
                        }}
                        className={`flex w-full items-center gap-2.5 rounded-lg px-3 py-2 text-left text-sm font-medium transition ${
                          active
                            ? 'bg-sky-700 text-white shadow-sm'
                            : 'text-slate-700 hover:bg-slate-100'
                        }`}
                      >
                        <Icon className="h-4 w-4 shrink-0" />
                        <span>{item.label}</span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        </nav>

        {/* Chế độ chạy thử Local (chỉ hiển thị khi không kết nối Supabase Cloud) */}
        {!isSupabaseConfigured && (
          <div
            className={`border-t border-slate-200 bg-slate-50 p-3 text-xs ${
              sidebarHidden ? 'lg:hidden' : ''
            }`}
          >
            <div className="mb-1.5 font-bold text-slate-600">
              Chế độ Test Local — Đổi nhanh user:
            </div>
            <select
              value={currentUser.id}
              onChange={(e) => switchTestUser(e.target.value)}
              className="w-full rounded-md border border-slate-300 bg-white px-2 py-1.5 text-xs font-medium text-slate-800"
            >
              {state.accounts
                .filter((a) => a.profile.isActive)
                .map((a) => (
                  <option key={a.profile.id} value={a.profile.id}>
                    {a.profile.username} ({a.profile.role})
                  </option>
                ))}
            </select>
          </div>
        )}
      </aside>

      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-30 bg-slate-900/40 lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
        />
      )}

      {/* Main Content */}
      <div className="flex min-w-0 flex-1 flex-col">
        <header className="sticky top-0 z-20 flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 bg-white/95 px-4 py-2.5 backdrop-blur sm:px-6">
          <div className="flex items-center gap-2.5">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              className="rounded-lg border border-slate-200 p-1.5 text-slate-700 hover:bg-slate-100 lg:hidden"
            >
              <Menu className="h-5 w-5" />
            </button>
            <img
              src="./Logo_BHXH.png"
              alt="Logo BHXH"
              className="h-8 w-8 object-contain lg:hidden"
            />
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {cloudStatus === 'local' ? (
              <span
                title="Đang chạy chế độ lưu trữ cục bộ (IndexedDB)"
                className="inline-flex items-center gap-1.5 rounded-full border border-slate-200 bg-slate-50 px-2.5 py-1 text-[11px] font-semibold text-slate-600"
              >
                <CloudOff className="h-3.5 w-3.5 text-slate-400" />
                Cục bộ
              </span>
            ) : (
              <button
                type="button"
                onClick={() => void syncFromCloud()}
                disabled={cloudStatus === 'syncing'}
                title={
                  cloudStatus === 'error'
                    ? `Lỗi đồng bộ Supabase: ${cloudError ?? 'Không xác định'}. Bấm để thử lại.`
                    : pendingSyncCount > 0
                      ? `Còn ${pendingSyncCount} thay đổi cục bộ chưa đẩy lên Cloud. Bấm để đẩy & đồng bộ ngay.`
                      : 'Dữ liệu đã đồng bộ với Supabase Cloud. Bấm để làm mới.'
                }
                className={`inline-flex items-center gap-1.5 rounded-full border px-2.5 py-1 text-[11px] font-semibold transition ${
                  cloudStatus === 'syncing'
                    ? 'border-sky-200 bg-sky-50 text-sky-700'
                    : cloudStatus === 'error'
                      ? 'border-rose-200 bg-rose-50 text-rose-700 hover:bg-rose-100'
                      : pendingSyncCount > 0
                        ? 'border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                        : 'border-emerald-200 bg-emerald-50 text-emerald-700 hover:bg-emerald-100'
                }`}
              >
                {cloudStatus === 'syncing' ? (
                  <RefreshCw className="h-3.5 w-3.5 animate-spin" />
                ) : cloudStatus === 'error' ? (
                  <CloudOff className="h-3.5 w-3.5" />
                ) : pendingSyncCount > 0 ? (
                  <UploadCloud className="h-3.5 w-3.5" />
                ) : (
                  <Cloud className="h-3.5 w-3.5" />
                )}
                {cloudStatus === 'syncing'
                  ? pendingSyncCount > 0
                    ? 'Đang lưu lên Cloud...'
                    : 'Cloud: Đang đồng bộ...'
                  : cloudStatus === 'error'
                    ? sessionExpired
                      ? 'Cloud: Hết phiên Auth'
                      : syncConflict && syncConflict.length > 0
                        ? `Xung đột (${syncConflict.length})`
                        : pendingSyncCount > 0
                          ? `Chưa lưu Cloud (${pendingSyncCount})`
                          : 'Cloud: Lỗi đồng bộ'
                    : pendingSyncCount > 0
                      ? `Còn ${pendingSyncCount} mục chưa đẩy Cloud`
                      : lastSyncedTimeLabel
                        ? `Đã lưu Cloud (${lastSyncedTimeLabel})`
                        : 'Cloud: Đã đồng bộ'}
              </button>
            )}
            <span className={`rounded-full border px-3 py-1 text-xs font-semibold ${roleBadge.cls}`}>
              {currentUser.username} — {roleBadge.text}
            </span>
            <button
              type="button"
              onClick={() => {
                setPwdMsg(null);
                setShowPwdModal(true);
              }}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100"
            >
              <KeyRound className="h-3.5 w-3.5" />
              Đổi MK
            </button>
            <button
              type="button"
              onClick={() => void logout()}
              className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-rose-50 px-2.5 py-1.5 text-xs font-semibold text-rose-700 hover:bg-rose-100"
            >
              <LogOut className="h-3.5 w-3.5" />
              Thoát
            </button>
          </div>
        </header>

        {cloudStatus === 'error' && (
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-rose-200 bg-rose-50 px-5 py-2 text-xs text-rose-900">
            <div className="flex items-center gap-2">
              <AlertTriangle className="h-4 w-4 shrink-0 text-rose-600" />
              <span>
                <strong>Lỗi đồng bộ Cloud:</strong>{' '}
                {cloudError || 'Không thể kết nối hoặc ghi dữ liệu lên Supabase.'}
              </span>
            </div>
            <div className="flex items-center gap-2">
              {sessionExpired ? (
                <button
                  type="button"
                  onClick={() => {
                    setReauthError(null);
                    setForceOpenReauth(true);
                  }}
                  className="rounded-md bg-rose-700 px-3 py-1 font-semibold text-white hover:bg-rose-800"
                >
                  Đăng nhập lại ngay
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => void syncFromCloud()}
                  className="rounded-md border border-rose-300 bg-white px-2.5 py-1 font-semibold text-rose-800 hover:bg-rose-100"
                >
                  {pendingSyncCount > 0 ? 'Đẩy lên Cloud ngay' : 'Thử đồng bộ lại'}
                </button>
              )}
            </div>
          </div>
        )}

        <main className="flex-1 p-4 sm:p-5">{children}</main>
      </div>

      {/* Modal Phát hiện xung đột đồng bộ giữa 2 máy */}
      {syncConflict && syncConflict.length > 0 && !sessionExpired && !forceOpenReauth && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4">
          <div className="w-full max-w-lg rounded-2xl border border-amber-200 bg-white p-5 shadow-2xl">
            <div className="mb-3 flex items-start gap-2.5">
              <div className="rounded-xl bg-amber-100 p-2 text-amber-700">
                <AlertTriangle className="h-5 w-5" />
              </div>
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  Phát hiện dữ liệu đã thay đổi trên máy khác
                </h3>
                <p className="mt-0.5 text-xs text-slate-600">
                  Dữ liệu các đơn vị dưới đây vừa được cập nhật trên Cloud trong lúc máy này có chỉnh sửa cục bộ chưa đẩy lên. Vui lòng chọn bản dữ liệu muốn giữ lại:
                </p>
              </div>
            </div>

            <div className="mb-4 max-h-48 space-y-2 overflow-y-auto rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs">
              {syncConflict.map((c) => (
                <div
                  key={c.key}
                  className="flex flex-wrap items-center justify-between gap-2 rounded border border-slate-200 bg-white px-3 py-2"
                >
                  <div>
                    <div className="font-bold text-slate-900">
                      {c.maDonVi} — {c.tenDonVi}
                    </div>
                    <div className="text-[11px] text-slate-500">
                      Cập nhật trên Cloud lúc:{' '}
                      {new Date(c.cloudUpdatedAt).toLocaleString('vi-VN')}
                      {c.cloudUpdatedBy ? ` (bởi ${c.cloudUpdatedBy})` : ''}
                    </div>
                  </div>
                </div>
              ))}
            </div>

            <div className="flex flex-wrap items-center justify-end gap-2">
              <button
                type="button"
                disabled={conflictBusy}
                onClick={async () => {
                  setConflictBusy(true);
                  await resolveSyncConflict('use_cloud');
                  setConflictBusy(false);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg border border-sky-300 bg-sky-50 px-3.5 py-2 text-xs font-semibold text-sky-800 hover:bg-sky-100 disabled:opacity-60"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${conflictBusy ? 'animate-spin' : ''}`} />
                Tải bản mới nhất từ Cloud
              </button>
              <button
                type="button"
                disabled={conflictBusy}
                onClick={async () => {
                  setConflictBusy(true);
                  await resolveSyncConflict('force_local');
                  setConflictBusy(false);
                }}
                className="inline-flex items-center gap-1.5 rounded-lg bg-amber-600 px-3.5 py-2 text-xs font-semibold text-white hover:bg-amber-700 disabled:opacity-60"
              >
                <UploadCloud className="h-3.5 w-3.5" />
                Ghi đè bằng bản máy này
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Modal Bắt buộc đăng nhập lại tại chỗ khi hết phiên Auth (không mất dữ liệu đã nhập) */}
      {(sessionExpired || forceOpenReauth) && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4">
          <div className="w-full max-w-md rounded-2xl border border-rose-200 bg-white p-5 shadow-2xl">
            <div className="mb-3 flex items-start gap-2.5">
              <div className="rounded-xl bg-rose-100 p-2 text-rose-700">
                <Lock className="h-5 w-5" />
              </div>
              <div>
                <h3 className="text-sm font-bold text-slate-900">
                  Phiên đăng nhập đã hết hạn
                </h3>
                <p className="mt-0.5 text-xs text-slate-600">
                  Dữ liệu bạn vừa nhập vẫn đang được giữ an toàn trên máy. Vui lòng nhập lại mật khẩu cho tài khoản{' '}
                  <strong className="text-slate-900">{currentUser.username}</strong> để hệ thống cấp lại phiên làm việc và đồng bộ tiếp lên Cloud.
                </p>
              </div>
            </div>

            {cloudError && (
              <div className="mb-3 rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-[11px] text-rose-800">
                <strong>Chi tiết:</strong> {cloudError}
              </div>
            )}

            <form
              onSubmit={async (e) => {
                e.preventDefault();
                setReauthBusy(true);
                setReauthError(null);
                const res = await reauthenticateAndSync(reauthPwd);
                setReauthBusy(false);
                if (!res.ok) {
                  setReauthError(res.error ?? 'Đăng nhập lại thất bại.');
                  return;
                }
                setReauthPwd('');
                setForceOpenReauth(false);
              }}
              className="space-y-3"
            >
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">
                  Mật khẩu tài khoản {currentUser.username}
                </label>
                <input
                  type="password"
                  autoFocus
                  value={reauthPwd}
                  onChange={(e) => setReauthPwd(e.target.value)}
                  placeholder="Nhập lại mật khẩu..."
                  className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:border-sky-600 focus:outline-none"
                  required
                />
              </div>

              {reauthError && (
                <div className="rounded-lg bg-rose-50 px-3 py-2 text-xs font-medium text-rose-700">
                  {reauthError}
                </div>
              )}

              <div className="flex items-center justify-between gap-2 pt-2">
                <button
                  type="button"
                  disabled={reauthBusy}
                  onClick={() => {
                    setForceOpenReauth(false);
                    void logout();
                  }}
                  className="inline-flex items-center gap-1 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100"
                >
                  <LogOut className="h-3.5 w-3.5" /> Thoát hẳn
                </button>
                <button
                  type="submit"
                  disabled={reauthBusy}
                  className="inline-flex items-center gap-1.5 rounded-lg bg-sky-700 px-4 py-1.5 text-xs font-semibold text-white hover:bg-sky-800 disabled:opacity-60"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${reauthBusy ? 'animate-spin' : ''}`} />
                  {reauthBusy ? 'Đang xác thực & đồng bộ...' : 'Đăng nhập lại & Đồng bộ ngay'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* Modal Đổi Mật Khẩu */}
      {showPwdModal && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <div className="w-full max-w-sm rounded-xl bg-white p-5 shadow-xl">
            <div className="mb-3 flex items-center justify-between">
              <h3 className="font-bold text-slate-900">Đổi mật khẩu ({currentUser.username})</h3>
              <button
                type="button"
                onClick={() => setShowPwdModal(false)}
                className="rounded p-1 text-slate-400 hover:bg-slate-100"
              >
                <X className="h-4 w-4" />
              </button>
            </div>
            <form onSubmit={handleChangePwd} className="space-y-3">
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">
                  Mật khẩu hiện tại
                </label>
                <input
                  type="password"
                  value={oldPwd}
                  onChange={(e) => setOldPwd(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                  required
                />
              </div>
              <div>
                <label className="mb-1 block text-xs font-semibold text-slate-700">
                  Mật khẩu mới
                </label>
                <input
                  type="password"
                  value={newPwd}
                  onChange={(e) => setNewPwd(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                  required
                />
              </div>
              {pwdMsg && (
                <div
                  className={`rounded-lg px-3 py-2 text-xs font-medium ${
                    pwdMsg.ok ? 'bg-emerald-50 text-emerald-700' : 'bg-rose-50 text-rose-700'
                  }`}
                >
                  {pwdMsg.text}
                </div>
              )}
              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={() => setShowPwdModal(false)}
                  className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-semibold text-slate-700"
                >
                  Đóng
                </button>
                <button
                  type="submit"
                  disabled={pwdBusy}
                  className="rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white disabled:opacity-60"
                >
                  {pwdBusy ? 'Đang lưu...' : 'Lưu mật khẩu'}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
