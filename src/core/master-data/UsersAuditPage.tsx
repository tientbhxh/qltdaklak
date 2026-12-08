import { useState } from 'react';
import { KeyRound, Trash2, UserPlus } from 'lucide-react';
import type { UserRole } from '@core/types';
import { useConfirm } from '@core/ui/ConfirmDialog';
import { useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

const ROLE_LABELS: Record<UserRole, string> = {
  admin: 'Admin',
  specialist: 'Chuyên quản',
  leader: 'Lãnh đạo (Chỉ xem)',
};

export function UsersAuditPage() {
  const {
    state,
    currentUser,
    createAccount,
    toggleAccountActive,
    resetAccountPassword,
    deleteAccount,
    updateAccountRole,
  } = useAppStore();
  const { askConfirm } = useConfirm();

  const isAdmin = currentUser?.role === 'admin';
  const [username, setUsername] = useState('');
  const [fullName, setFullName] = useState('');
  const [role, setRole] = useState<UserRole>('specialist');
  const [password, setPassword] = useState('123456');
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState<string | null>(null);

  const handleCreate = async (e: React.FormEvent) => {
    e.preventDefault();
    setBusy(true);
    try {
      const res = await createAccount({ username, fullName, role, password });
      if (res.ok) {
        setMsg(`Đã cấp tài khoản "${username}" với mật khẩu ban đầu.`);
        setUsername('');
        setFullName('');
      } else {
        setMsg(res.error ?? 'Lỗi tạo tài khoản');
      }
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-lg font-bold text-slate-900">Quản trị Tài khoản &amp; Nhật ký Hệ thống</h2>
        <p className="text-xs text-slate-500">
          Admin cấp sẵn tài khoản dạng username + mật khẩu (người dùng tự đổi sau). Mọi thay đổi và chốt duyệt đều ghi nhật ký.
        </p>
      </div>

      {isAdmin && (
        <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
          <h3 className="mb-3 flex items-center gap-1.5 text-sm font-bold text-sky-800">
            <UserPlus className="h-4 w-4" /> Cấp tài khoản mới
          </h3>
          <form onSubmit={handleCreate} className="grid gap-3 sm:grid-cols-5">
            <input
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              placeholder="Username (vd: minhphuoc)"
              className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
              required
            />
            <input
              value={fullName}
              onChange={(e) => setFullName(e.target.value)}
              placeholder="Họ và tên"
              className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
            />
            <select
              value={role}
              onChange={(e) => setRole(e.target.value as UserRole)}
              className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
            >
              <option value="specialist">Chuyên quản</option>
              <option value="leader">Lãnh đạo (Chỉ xem)</option>
              <option value="admin">Admin</option>
            </select>
            <input
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              placeholder="Mật khẩu ban đầu"
              className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
              required
            />
            <button
              type="submit"
              disabled={busy}
              className="rounded-lg bg-sky-700 px-4 py-1.5 text-sm font-semibold text-white hover:bg-sky-800 disabled:opacity-60"
            >
              {busy ? 'Đang tạo...' : 'Cấp tài khoản'}
            </button>
          </form>
          {msg && <p className="mt-2 text-xs font-semibold text-teal-700">{msg}</p>}
        </section>
      )}

      {/* Danh sách tài khoản */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold text-slate-800">
          Danh sách tài khoản ({state.accounts.length})
        </h3>
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Username</th>
                <th className="p-2">Họ tên</th>
                <th className="p-2">Vai trò</th>
                <th className="p-2">Trạng thái</th>
                {isAdmin && <th className="p-2 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {state.accounts.map(({ profile }) => (
                <tr key={profile.id} className="border-b border-slate-100">
                  <td className="p-2 font-mono font-bold text-slate-900">{profile.username}</td>
                  <td className="p-2">{profile.fullName}</td>
                  <td className="p-2">
                    {isAdmin &&
                    profile.id !== currentUser?.id &&
                    profile.username.toLowerCase() !== 'admin' ? (
                      <select
                        value={profile.role}
                        onChange={(e) => {
                          const nextRole = e.target.value as UserRole;
                          void updateAccountRole(profile.id, nextRole).then((res) => {
                            setMsg(
                              res.ok
                                ? `Đã đổi vai trò tài khoản "${profile.username}" thành ${ROLE_LABELS[nextRole]}.`
                                : res.error ?? 'Lỗi đổi vai trò'
                            );
                          });
                        }}
                        className="rounded border border-slate-300 bg-white px-2 py-0.5 text-xs font-medium text-slate-800"
                      >
                        <option value="specialist">Chuyên quản</option>
                        <option value="leader">Lãnh đạo (Chỉ xem)</option>
                        <option value="admin">Admin</option>
                      </select>
                    ) : (
                      <span className="font-medium text-slate-700">
                        {ROLE_LABELS[profile.role]}
                      </span>
                    )}
                  </td>
                  <td className="p-2">
                    <span
                      className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                        profile.isActive
                          ? 'bg-emerald-100 text-emerald-700'
                          : 'bg-slate-200 text-slate-600'
                      }`}
                    >
                      {profile.isActive ? 'Hoạt động' : 'Đã khóa'}
                    </span>
                  </td>
                  {isAdmin && (
                    <td className="space-x-2 p-2 text-right">
                      <button
                        type="button"
                        onClick={() => {
                          void resetAccountPassword(profile.id, '123456').then((res) => {
                            setMsg(
                              res.ok
                                ? `Đã đặt lại mật khẩu "${profile.username}" thành 123456.`
                                : res.error ?? 'Lỗi đặt lại mật khẩu'
                            );
                          });
                        }}
                        className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 hover:bg-slate-100"
                      >
                        <KeyRound className="h-3 w-3" /> Reset MK (123456)
                      </button>
                      {profile.id !== currentUser?.id && (
                        <button
                          type="button"
                          onClick={() => {
                            void toggleAccountActive(profile.id).then((res) => {
                              setMsg(
                                res.ok
                                  ? `Đã cập nhật trạng thái tài khoản "${profile.username}".`
                                  : res.error ?? 'Lỗi đổi trạng thái'
                              );
                            });
                          }}
                          className="rounded border border-amber-300 bg-amber-50 px-2 py-0.5 text-amber-800 hover:bg-amber-100"
                        >
                          {profile.isActive ? 'Khóa' : 'Mở khóa'}
                        </button>
                      )}
                      {profile.role !== 'admin' &&
                        profile.username.toLowerCase() !== 'admin' &&
                        profile.id !== currentUser?.id && (
                          <button
                            type="button"
                            onClick={() =>
                              askConfirm(
                                {
                                  title: 'Xóa tài khoản',
                                  message: `Bạn có chắc chắn muốn xóa tài khoản "${profile.username}"? Các đơn vị đang phân công cho tài khoản này (nếu có) sẽ chuyển về trạng thái chưa phân công.`,
                                  confirmText: 'Xóa tài khoản',
                                },
                                () => {
                                  void deleteAccount(profile.id).then((res) => {
                                    setMsg(
                                      res.ok
                                        ? `Đã xóa tài khoản "${profile.username}".`
                                        : res.error ?? 'Lỗi xóa tài khoản'
                                    );
                                  });
                                }
                              )
                            }
                            className="inline-flex items-center gap-1 rounded border border-rose-300 bg-rose-50 px-2 py-0.5 text-rose-700 hover:bg-rose-100"
                          >
                            <Trash2 className="h-3 w-3" /> Xóa
                          </button>
                        )}
                    </td>
                  )}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>

      {/* Nhật ký Audit Logs */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold text-slate-800">
          Nhật ký thao tác gần nhất ({state.auditLogs.length})
        </h3>
        <div className="max-h-80 overflow-y-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Thời gian</th>
                <th className="p-2">Người thực hiện</th>
                <th className="p-2">Hành động</th>
                <th className="p-2">Đối tượng</th>
                <th className="p-2">Chi tiết / Lý do</th>
              </tr>
            </thead>
            <tbody>
              {state.auditLogs.length === 0 ? (
                <tr>
                  <td colSpan={5} className="p-4 text-center text-slate-400">
                    Chưa có nhật ký thay đổi nào.
                  </td>
                </tr>
              ) : (
                state.auditLogs.slice(0, 100).map((log) => (
                  <tr key={log.id} className="border-b border-slate-100">
                    <td className="p-2 text-slate-500">
                      {new Date(log.createdAt).toLocaleString('vi-VN')}
                    </td>
                    <td className="p-2 font-mono font-semibold">{log.username ?? '-'}</td>
                    <td className="p-2 uppercase font-semibold text-sky-700">{log.action}</td>
                    <td className="p-2 font-mono">
                      {log.entityTable} ({log.entityId})
                    </td>
                    <td className="p-2">{log.reason ?? '-'}</td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}
