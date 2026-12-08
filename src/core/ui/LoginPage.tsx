import { useState } from 'react';
import { Lock, User } from 'lucide-react';
import { isSupabaseConfigured } from '@core/db/supabase-client';
import { useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

export function LoginPage() {
  const { login, state } = useAppStore();
  const [username, setUsername] = useState(() => (isSupabaseConfigured ? '' : 'admin'));
  const [password, setPassword] = useState(() => (isSupabaseConfigured ? '' : 'admin123'));
  const [error, setError] = useState<string | null>(null);

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const res = login(username, password);
    if (!res.ok) {
      setError(res.error ?? 'Đăng nhập thất bại.');
    } else {
      setError(null);
    }
  };

  return (
    <div className="relative flex min-h-screen items-center justify-center overflow-hidden bg-gradient-to-br from-sky-50 via-white to-teal-50 p-4">
      {/* Background watermark Logo BHXH làm mờ + ánh sáng dịu */}
      <div
        aria-hidden="true"
        className="pointer-events-none fixed inset-0 flex items-center justify-center overflow-hidden select-none"
      >
        <div className="absolute -left-24 -top-24 h-96 w-96 rounded-full bg-sky-200/35 blur-3xl" />
        <div className="absolute -bottom-24 -right-24 h-96 w-96 rounded-full bg-teal-200/35 blur-3xl" />
        <img
          src="./Logo_BHXH.png"
          alt=""
          className="h-[460px] w-[460px] object-contain opacity-[0.08] blur-[2px] sm:h-[560px] sm:w-[560px]"
        />
      </div>

      <div className="relative z-10 w-full max-w-md rounded-2xl border border-slate-200/80 bg-white/90 p-7 shadow-xl backdrop-blur-md">
        <div className="mb-6 text-center">
          <img
            src="./Logo_BHXH.png"
            alt="Logo Bảo hiểm xã hội Việt Nam"
            className="mx-auto mb-3 h-16 w-16 object-contain"
          />
          <p className="text-xs font-bold uppercase tracking-wider text-sky-700">
            {state.settings.departmentName}
          </p>
          <h1 className="mt-1 text-xl font-bold text-slate-900">
            Hệ thống rà soát dữ liệu thu &amp; Tổng hợp báo cáo
          </h1>
          <p className="mt-1 text-xs text-slate-500">
            Tài khoản được Admin cấp sẵn (không hỗ trợ tự đăng ký)
          </p>
        </div>

        <form onSubmit={handleSubmit} className="space-y-4">
          <div>
            <label className="mb-1 block text-xs font-semibold text-slate-700">
              Tên đăng nhập (Username)
            </label>
            <div className="relative">
              <User className="absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                className="w-full rounded-lg border border-slate-300 py-2 pl-9 pr-3 text-sm focus:border-sky-600 focus:outline-none"
                placeholder="Nhập tên đăng nhập"
                required
              />
            </div>
          </div>

          <div>
            <label className="mb-1 block text-xs font-semibold text-slate-700">
              Mật khẩu
            </label>
            <div className="relative">
              <Lock className="absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
              <input
                type="password"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                className="w-full rounded-lg border border-slate-300 py-2 pl-9 pr-3 text-sm focus:border-sky-600 focus:outline-none"
                placeholder="Nhập mật khẩu"
                required
              />
            </div>
          </div>

          {error && (
            <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-xs font-medium text-rose-700">
              {error}
            </div>
          )}

          <button
            type="submit"
            className="w-full rounded-lg bg-sky-700 py-2.5 text-sm font-semibold text-white shadow-sm transition hover:bg-sky-800"
          >
            Đăng nhập
          </button>
        </form>

        {!isSupabaseConfigured && (
          <div className="mt-6 rounded-xl border border-slate-200 bg-slate-50 p-3 text-xs text-slate-600">
            <div className="mb-1.5 font-bold text-slate-700">Tài khoản chạy thử Local:</div>
            <div className="grid grid-cols-2 gap-1.5">
              <button
                type="button"
                onClick={() => {
                  setUsername('admin');
                  setPassword('admin123');
                }}
                className="rounded border border-slate-200 bg-white px-2 py-1 text-left hover:border-sky-400"
              >
                <strong>admin</strong> / admin123
              </button>
              <button
                type="button"
                onClick={() => {
                  setUsername('lanhdao');
                  setPassword('123456');
                }}
                className="rounded border border-slate-200 bg-white px-2 py-1 text-left hover:border-sky-400"
              >
                <strong>lanhdao</strong> / 123456
              </button>
              <button
                type="button"
                onClick={() => {
                  setUsername('kimtoan');
                  setPassword('123456');
                }}
                className="rounded border border-slate-200 bg-white px-2 py-1 text-left hover:border-sky-400"
              >
                <strong>kimtoan</strong> / 123456
              </button>
              <button
                type="button"
                onClick={() => {
                  setUsername('loanntt');
                  setPassword('123456');
                }}
                className="rounded border border-slate-200 bg-white px-2 py-1 text-left hover:border-sky-400"
              >
                <strong>loanntt</strong> / 123456
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
