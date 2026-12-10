import React, { createContext, useCallback, useContext, useState } from 'react';
import { AlertTriangle } from 'lucide-react';

export interface ConfirmOptions {
  title?: string;
  message: string;
  confirmText?: string;
  cancelText?: string;
  tone?: 'danger' | 'primary';
}

interface PendingConfirm extends ConfirmOptions {
  onConfirm: () => void;
}

interface ConfirmContextValue {
  askConfirm: (options: ConfirmOptions, onConfirm: () => void) => void;
}

const ConfirmContext = createContext<ConfirmContextValue | null>(null);

export function ConfirmProvider({ children }: { children: React.ReactNode }) {
  const [pending, setPending] = useState<PendingConfirm | null>(null);

  const askConfirm = useCallback((options: ConfirmOptions, onConfirm: () => void) => {
    setPending({ ...options, onConfirm });
  }, []);

  const handleClose = () => setPending(null);

  const handleConfirm = () => {
    const fn = pending?.onConfirm;
    setPending(null);
    fn?.();
  };

  return (
    <ConfirmContext.Provider value={{ askConfirm }}>
      {children}
      {pending && (() => {
        const isPrimary = pending.tone === 'primary';
        return (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]"
          onClick={handleClose}
        >
          <div
            className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-5 shadow-xl"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start gap-3">
              <div
                className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-full ${
                  isPrimary
                    ? 'bg-sky-100 text-sky-700'
                    : 'bg-rose-100 text-rose-700'
                }`}
              >
                <AlertTriangle className="h-5 w-5" />
              </div>
              <div className="min-w-0 flex-1">
                <h3 className="text-sm font-bold text-slate-900">
                  {pending.title ?? 'Xác nhận xóa dữ liệu'}
                </h3>
                <p className="mt-1.5 whitespace-pre-line text-xs leading-relaxed text-slate-600">
                  {pending.message}
                </p>
              </div>
            </div>

            <div className="mt-5 flex justify-end gap-2">
              <button
                type="button"
                onClick={handleClose}
                className="rounded-lg border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                {pending.cancelText ?? 'Hủy'}
              </button>
              <button
                type="button"
                onClick={handleConfirm}
                className={`rounded-lg px-3.5 py-1.5 text-xs font-semibold text-white ${
                  isPrimary
                    ? 'bg-sky-700 hover:bg-sky-800'
                    : 'bg-rose-600 hover:bg-rose-700'
                }`}
              >
                {pending.confirmText ?? 'Xác nhận xóa'}
              </button>
            </div>
          </div>
        </div>
        );
      })()}
    </ConfirmContext.Provider>
  );
}

export function useConfirm(): ConfirmContextValue {
  const ctx = useContext(ConfirmContext);
  if (!ctx) {
    throw new Error('useConfirm phải được sử dụng bên trong ConfirmProvider.');
  }
  return ctx;
}
