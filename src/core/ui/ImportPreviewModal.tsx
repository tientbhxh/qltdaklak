import { useMemo, useState } from 'react';
import { AlertCircle, AlertTriangle, CheckCircle2, X } from 'lucide-react';

export interface ImportPreviewColumn {
  key: string;
  label: string;
  align?: 'left' | 'right';
}

export interface ImportPreviewRow {
  rowNum: number;
  cells: Record<string, string>;
  status: 'valid' | 'warning' | 'error';
  messages: string[];
  badge?: string;
  /** Dòng chỉ có trên hệ thống (không nằm trong file Excel), dùng để đối chiếu trước khi ghi */
  isSystemOnly?: boolean;
}

interface ImportPreviewModalProps {
  title: string;
  subtitle?: string;
  columns: ImportPreviewColumn[];
  rows: ImportPreviewRow[];
  fileError?: string | null;
  extraControls?: React.ReactNode;
  onConfirm: () => void;
  onCancel: () => void;
}

export function ImportPreviewModal({
  title,
  subtitle,
  columns,
  rows,
  fileError,
  extraControls,
  onConfirm,
  onCancel,
}: ImportPreviewModalProps) {
  const [filterMode, setFilterMode] = useState<'all' | 'issues' | 'system_only'>('all');

  const stats = useMemo(() => {
    let valid = 0;
    let warning = 0;
    let error = 0;
    let systemOnly = 0;
    for (const r of rows) {
      if (r.isSystemOnly) {
        systemOnly++;
      } else if (r.status === 'valid') {
        valid++;
      } else if (r.status === 'warning') {
        warning++;
      } else {
        error++;
      }
    }
    return {
      total: valid + warning + error,
      valid,
      warning,
      error,
      systemOnly,
      importable: valid + warning,
    };
  }, [rows]);

  const displayedRows = useMemo(() => {
    if (filterMode === 'all') return rows;
    if (filterMode === 'system_only') return rows.filter((r) => Boolean(r.isSystemOnly));
    return rows.filter((r) => r.status !== 'valid' || Boolean(r.isSystemOnly));
  }, [rows, filterMode]);

  const canImport = !fileError && stats.importable > 0;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
      <div className="flex max-h-[90vh] w-full max-w-5xl flex-col rounded-2xl bg-white shadow-2xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-3.5">
          <div>
            <h3 className="text-sm font-bold text-slate-900">{title}</h3>
            {subtitle && <p className="mt-0.5 text-[11px] text-slate-500">{subtitle}</p>}
          </div>
          <button
            type="button"
            onClick={onCancel}
            className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="flex-1 space-y-3 overflow-y-auto p-5 text-xs">
          {fileError ? (
            <div className="flex items-start gap-2 rounded-xl border border-rose-300 bg-rose-50 px-4 py-3 text-rose-800">
              <AlertCircle className="mt-0.5 h-4 w-4 shrink-0" />
              <div>
                <div className="font-bold">File không đúng cấu trúc mẫu</div>
                <div className="mt-0.5">{fileError}</div>
              </div>
            </div>
          ) : (
            <>
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap gap-2">
                  <span className="rounded-lg bg-slate-100 px-2.5 py-1 font-semibold text-slate-700">
                    Tổng dòng: {stats.total}
                  </span>
                  <span className="inline-flex items-center gap-1 rounded-lg bg-emerald-50 px-2.5 py-1 font-semibold text-emerald-700">
                    <CheckCircle2 className="h-3.5 w-3.5" /> Hợp lệ: {stats.valid}
                  </span>
                  {stats.warning > 0 && (
                    <span className="inline-flex items-center gap-1 rounded-lg bg-amber-50 px-2.5 py-1 font-semibold text-amber-800">
                      <AlertTriangle className="h-3.5 w-3.5" /> Cảnh báo: {stats.warning}
                    </span>
                  )}
                  {stats.error > 0 && (
                    <span className="inline-flex items-center gap-1 rounded-lg bg-rose-50 px-2.5 py-1 font-semibold text-rose-700">
                      <AlertCircle className="h-3.5 w-3.5" /> Lỗi (bỏ qua): {stats.error}
                    </span>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => setFilterMode('all')}
                    className={`rounded-lg px-2.5 py-1 font-semibold ${
                      filterMode === 'all'
                        ? 'bg-sky-700 text-white'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    Tất cả ({rows.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFilterMode('issues')}
                    className={`rounded-lg px-2.5 py-1 font-semibold ${
                      filterMode === 'issues'
                        ? 'bg-sky-700 text-white'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    Lỗi &amp; Cảnh báo ({stats.warning + stats.error + stats.systemOnly})
                  </button>
                  {stats.systemOnly > 0 && (
                    <button
                      type="button"
                      onClick={() => setFilterMode('system_only')}
                      className={`rounded-lg px-2.5 py-1 font-semibold ${
                        filterMode === 'system_only'
                          ? 'bg-indigo-700 text-white'
                          : 'bg-indigo-50 text-indigo-800 hover:bg-indigo-100'
                      }`}
                    >
                      Chỉ có trên hệ thống ({stats.systemOnly})
                    </button>
                  )}
                </div>
              </div>

              {extraControls}

              <div className="overflow-x-auto rounded-xl border border-slate-200">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="p-2 text-center">Dòng</th>
                      {columns.map((c) => (
                        <th
                          key={c.key}
                          className={`p-2 ${c.align === 'right' ? 'text-right' : 'text-left'}`}
                        >
                          {c.label}
                        </th>
                      ))}
                      <th className="p-2">Kiểm tra</th>
                    </tr>
                  </thead>
                  <tbody>
                    {displayedRows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={columns.length + 2}
                          className="p-6 text-center text-slate-400"
                        >
                          Không có dòng nào phù hợp.
                        </td>
                      </tr>
                    ) : (
                      displayedRows.map((r) => (
                        <tr
                          key={r.isSystemOnly ? `sys_${r.rowNum}` : `row_${r.rowNum}`}
                          className={`border-b border-slate-100 ${
                            r.isSystemOnly
                              ? 'bg-indigo-50/50'
                              : r.status === 'error'
                                ? 'bg-rose-50/70'
                                : r.status === 'warning'
                                  ? 'bg-amber-50/60'
                                  : 'hover:bg-slate-50/60'
                          }`}
                        >
                          <td className="p-2 text-center font-mono text-slate-500">
                            {r.isSystemOnly ? 'HT' : r.rowNum}
                          </td>
                          {columns.map((c) => (
                            <td
                              key={c.key}
                              className={`p-2 ${c.align === 'right' ? 'tabular-nums text-right' : ''}`}
                            >
                              {r.cells[c.key] || <span className="text-slate-300">—</span>}
                            </td>
                          ))}
                          <td className="p-2">
                            <div className="flex flex-wrap items-center gap-1">
                              {r.badge && (
                                <span
                                  className={`rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                                    r.isSystemOnly || r.badge === 'Chỉ có trên hệ thống'
                                      ? 'bg-indigo-100 text-indigo-800'
                                      : r.badge === 'Đổi số tiền'
                                        ? 'bg-amber-100 text-amber-800'
                                        : r.badge === 'Trùng khớp'
                                          ? 'bg-emerald-100 text-emerald-800'
                                          : 'bg-sky-100 text-sky-800'
                                  }`}
                                >
                                  {r.badge}
                                </span>
                              )}
                              {r.status === 'valid' && r.messages.length === 0 && (
                                <span className="text-[11px] font-semibold text-emerald-700">
                                  Hợp lệ
                                </span>
                              )}
                              {r.messages.map((m, i) => (
                                <span
                                  key={i}
                                  className={`text-[11px] font-semibold ${
                                    r.status === 'error'
                                      ? 'text-rose-700'
                                      : r.status === 'warning'
                                        ? 'text-amber-800'
                                        : 'text-emerald-700'
                                  }`}
                                >
                                  {m}
                                </span>
                              ))}
                            </div>
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </div>

        <div className="flex items-center justify-between border-t border-slate-200 px-5 py-3">
          <span className="text-[11px] text-slate-500">
            {stats.error > 0
              ? `Các dòng lỗi (${stats.error}) sẽ tự động được bỏ qua nếu bạn xác nhận import.`
              : 'Kiểm tra xong. Sẵn sàng ghi dữ liệu.'}
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onCancel}
              className="rounded-lg border border-slate-300 bg-white px-4 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100"
            >
              Hủy
            </button>
            <button
              type="button"
              disabled={!canImport}
              onClick={onConfirm}
              className="rounded-lg bg-sky-700 px-4 py-1.5 text-xs font-semibold text-white hover:bg-sky-800 disabled:cursor-not-allowed disabled:opacity-50"
            >
              Xác nhận Import ({stats.importable} dòng)
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
