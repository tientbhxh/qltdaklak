import { useMemo, useState } from 'react';
import { AlertCircle, CheckCircle2, ClipboardPaste, X } from 'lucide-react';
import { formatCurrency } from '@core/math/decimal';
import { parseExcelPaste } from '../io/smart-paste';
import { useAppStore } from '../store/app-store';
import type { PhatSinhInput, UncInput } from '../types';

interface SmartPasteModalProps {
  onClose: () => void;
  onConfirm: (uncs: UncInput[], phatSinhs: PhatSinhInput[]) => void;
}

export function SmartPasteModal({ onClose, onConfirm }: SmartPasteModalProps) {
  const { state, activeKy, activeMucDongs } = useAppStore();
  const sep = state.settings.thousandSeparator;
  const [rawText, setRawText] = useState('');

  const parsedRows = useMemo(
    () => parseExcelPaste(rawText, activeMucDongs, activeKy.namHienTai),
    [rawText, activeMucDongs, activeKy.namHienTai]
  );

  const validRows = parsedRows.filter((r) => r.errors.length === 0);
  const errorRows = parsedRows.filter((r) => r.errors.length > 0);

  const handleApply = () => {
    const uncs: UncInput[] = [];
    const phatSinhs: PhatSinhInput[] = [];
    const stamp = Date.now().toString(36);

    validRows.forEach((r, idx) => {
      if (r.unc) {
        uncs.push({
          ...r.unc,
          id: `unc_paste_${stamp}_${idx}`,
        });
      }
      if (r.phatSinh) {
        phatSinhs.push({
          ...r.phatSinh,
          id: `ps_paste_${stamp}_${idx}`,
        });
      }
    });

    onConfirm(uncs, phatSinhs);
    onClose();
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
      <div className="flex max-h-[90vh] w-full max-w-4xl flex-col rounded-2xl bg-white shadow-2xl">
        <div className="flex items-center justify-between border-b border-slate-200 px-5 py-4">
          <div className="flex items-center gap-2">
            <ClipboardPaste className="h-5 w-5 text-sky-700" />
            <div>
              <h3 className="text-base font-bold text-slate-900">
                Smart Paste từ Excel / Google Sheets (Không lỗi định dạng)
              </h3>
              <p className="text-xs text-slate-500">
                Dán 13 cột (A..M: Số tiền UNC → Đến năm) hoặc 10 cột phát sinh (D..M). Hệ thống tự loại bỏ format rác &amp; kiểm lỗi trước khi nạp.
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100"
          >
            <X className="h-5 w-5" />
          </button>
        </div>

        <div className="flex-1 space-y-4 overflow-y-auto p-5">
          <textarea
            value={rawText}
            onChange={(e) => setRawText(e.target.value)}
            rows={5}
            placeholder={
              'Copy vùng dữ liệu từ Excel rồi bấm Ctrl+V vào đây...\nVí dụ (tab-separated):\n156.670.605\t10/01/2025\tThu\t1\t2025\t28\tTăng cấp thẻ\t68445\t7\t1\t2025\t6\t2025'
            }
            className="w-full rounded-xl border border-slate-300 bg-slate-50 p-3 font-mono text-xs focus:border-sky-600 focus:bg-white focus:outline-none"
          />

          {parsedRows.length > 0 && (
            <div>
              <div className="mb-2 flex flex-wrap items-center gap-3 text-xs font-semibold">
                <span className="inline-flex items-center gap-1 text-emerald-700">
                  <CheckCircle2 className="h-4 w-4" /> Hợp lệ: {validRows.length} dòng
                </span>
                {errorRows.length > 0 && (
                  <span className="inline-flex items-center gap-1 text-rose-700">
                    <AlertCircle className="h-4 w-4" /> Có lỗi: {errorRows.length} dòng
                  </span>
                )}
              </div>

              <div className="max-h-64 overflow-auto rounded-lg border border-slate-200">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="p-2">#</th>
                      <th className="p-2">UNC</th>
                      <th className="p-2">Đợt PS</th>
                      <th className="p-2">Loại PS</th>
                      <th className="p-2 text-right">SL</th>
                      <th className="p-2">Hạn thẻ</th>
                      <th className="p-2">Kiểm tra</th>
                    </tr>
                  </thead>
                  <tbody>
                    {parsedRows.map((r) => {
                      const ok = r.errors.length === 0;
                      return (
                        <tr
                          key={r.rowIndex}
                          className={`border-b border-slate-100 ${
                            ok ? 'bg-emerald-50/30' : 'bg-rose-50'
                          }`}
                        >
                          <td className="p-2 font-mono">{r.rowIndex}</td>
                          <td className="tabular-nums p-2">
                            {r.unc
                              ? `${formatCurrency(r.unc.soTienUnc, sep)} (${r.unc.loaiUnc})`
                              : '-'}
                          </td>
                          <td className="p-2 font-mono">
                            {r.phatSinh
                              ? `${r.phatSinh.namPs}.${r.phatSinh.thangPs}.${r.phatSinh.dotPs}`
                              : '-'}
                          </td>
                          <td className="p-2">{r.phatSinh?.loaiPs ?? '-'}</td>
                          <td className="tabular-nums p-2 text-right">
                            {r.phatSinh?.soLuong ?? '-'}
                          </td>
                          <td className="p-2">
                            {r.phatSinh
                              ? `${r.phatSinh.tuThang}/${r.phatSinh.tuNam} → ${r.phatSinh.denThang}/${r.phatSinh.denNam}`
                              : '-'}
                          </td>
                          <td className="p-2">
                            {ok ? (
                              <span className="font-semibold text-emerald-700">Hợp lệ</span>
                            ) : (
                              <span className="font-semibold text-rose-700">
                                {r.errors.join('; ')}
                              </span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-200 px-5 py-3">
          <button
            type="button"
            onClick={onClose}
            className="rounded-lg border border-slate-300 px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
          >
            Hủy
          </button>
          <button
            type="button"
            disabled={validRows.length === 0}
            onClick={handleApply}
            className="rounded-lg bg-sky-700 px-4 py-2 text-xs font-semibold text-white hover:bg-sky-800 disabled:opacity-50"
          >
            Nạp {validRows.length} dòng hợp lệ vào cụm
          </button>
        </div>
      </div>
    </div>
  );
}
