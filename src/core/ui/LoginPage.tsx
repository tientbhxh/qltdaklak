import { useState } from 'react';
import { Lock, User } from 'lucide-react';
import { isSupabaseConfigured } from '@core/db/supabase-client';
import { useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

export function LoginPage() {
  const { login, state } = useAppStore();
  const [username, setUsername] = useState(() => (isSupabaseConfigured ? '' : 'admin'));
  const [password, setPassword] = useState(() => (isSupabaseConfigured ? '' : 'admin123'));
  const [error, setError] = useState<string | null>(null);
  const [submitting, setSubmitting] = useState(false);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setSubmitting(true);
    setError(null);
    try {
      const res = await login(username, password);
      if (!res.ok) {
        setError(res.error ?? 'Đăng nhập thất bại.');
      }
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div className="flex min-h-screen items-center justify-center bg-gradient-to-br from-slate-100 via-sky-50 to-teal-50 p-4">
      <div className="w-full max-w-md rounded-2xl border border-slate-200 bg-white p-7 shadow-xl">
        <div className="mb-6 text-center">
          <img
            src="./Logo_BHXH.png"
            alt="Logo Bảo hiểm xã hội Việt Nam"
            className="mx-auto mb-3 h-16 w-16 object-contain"
          />
          <p className="text-xs font-bold uppercase tracking-wider text-sky-700">
            {state.settings.organizationName}
          </p>
          <p className="text-xs font-bold uppercase tracking-wider text-sky-700">
            {state.settings.departmentName}
          </p>
          <h1 className="mt-2 text-xl font-bold leading-snug text-slate-900">
            Hệ thống rà soát dữ liệu thu &amp;
            <br />
            Tổng hợp báo cáo
          </h1>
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
            disabled={submitting}
            className="w-full rounded-lg bg-sky-700 py-2.5 text-sm font-semibold text-white shadow-sm transition hover:bg-sky-800 disabled:cursor-not-allowed disabled:opacity-60"
          >
            {submitting ? 'Đang đăng nhập...' : 'Đăng nhập'}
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
