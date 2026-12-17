import { useMemo, useState } from 'react';
import { ArrowRight, CheckCircle2, Search, X } from 'lucide-react';
import { formatCurrency, sumExact } from '@core/math/decimal';
import { formatDateVi } from '@core/utils/date';
import type { ThousandSeparator } from '@core/types';
import type { CumCalcResult, CumDoiChieuInput, UncInput } from '../types';

export interface UncPickerSelectionItem {
  fromCumId: string;
  fromDotStt: number;
  fromDotLabel: string;
  unc: UncInput;
}

interface UncPickerRow extends UncPickerSelectionItem {
  key: string;
  isUnassignedPool: boolean;
  sourceDotMatched: boolean;
}

interface UncPickerModalProps {
  targetDot: CumDoiChieuInput;
  targetDotCalc?: CumCalcResult;
  cums: ReadonlyArray<CumDoiChieuInput>;
  cumCalcs: ReadonlyArray<CumCalcResult>;
  separator: ThousandSeparator;
  onClose: () => void;
  onRequestMove: (items: UncPickerSelectionItem[]) => void;
}

function getDotDisplayLabel(c: CumDoiChieuInput): string {
  const custom = (c.tenCum ?? '').trim();
  if (custom && custom !== `Đợt #${c.stt}`) {
    return `Đợt #${c.stt} (${custom})`;
  }
  return `Đợt #${c.stt}`;
}

export function UncPickerModal({
  targetDot,
  targetDotCalc,
  cums,
  cumCalcs,
  separator,
  onClose,
  onRequestMove,
}: UncPickerModalProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [selectedKeys, setSelectedKeys] = useState<Set<string>>(() => new Set());

  const allOtherRows = useMemo<UncPickerRow[]>(() => {
    const collected: Array<UncPickerRow & { priority: number }> = [];
    cums.forEach((c, idx) => {
      if (c.id === targetDot.id) return;
      const fromDotLabel = getDotDisplayLabel(c);
      const isUnassignedPool =
        (c.tenCum ?? '').trim().toLowerCase() === 'unc chưa gắn phát sinh' ||
        c.phatSinhs.length === 0;
      const sourceDotMatched =
        c.phatSinhs.length > 0 && (cumCalcs[idx]?.chenhLechUnc ?? 0) === 0;
      const priority = isUnassignedPool ? 0 : sourceDotMatched ? 2 : 1;

      c.uncs.forEach((u) => {
        collected.push({
          key: `${c.id}__${u.id}`,
          fromCumId: c.id,
          fromDotStt: c.stt,
          fromDotLabel,
          unc: u,
          isUnassignedPool,
          sourceDotMatched,
          priority,
        });
      });
    });

    collected.sort((a, b) => a.priority - b.priority || a.fromDotStt - b.fromDotStt);
    return collected.map(({ priority: _p, ...row }) => row);
  }, [cums, cumCalcs, targetDot.id]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return allOtherRows;
    return allOtherRows.filter((row) => {
      const formattedAmount = formatCurrency(row.unc.soTienUnc, separator).toLowerCase();
      const rawAmount = String(row.unc.soTienUnc).toLowerCase();
      return (
        (row.unc.soUnc ?? '').toLowerCase().includes(q) ||
        formattedAmount.includes(q) ||
        rawAmount.includes(q) ||
        row.unc.ngayUnc.toLowerCase().includes(q) ||
        formatDateVi(row.unc.ngayUnc).toLowerCase().includes(q) ||
        row.unc.loaiUnc.toLowerCase().includes(q) ||
        row.fromDotLabel.toLowerCase().includes(q)
      );
    });
  }, [allOtherRows, searchQuery, separator]);

  const selectedRows = useMemo(
    () => allOtherRows.filter((r) => selectedKeys.has(r.key)),
    [allOtherRows, selectedKeys]
  );

  const selectedTotal = useMemo(
    () => sumExact(selectedRows.map((r) => r.unc.soTienUnc)),
    [selectedRows]
  );

  const allFilteredSelected =
    filteredRows.length > 0 && filteredRows.every((r) => selectedKeys.has(r.key));

  const toggleRow = (key: string) => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const toggleAllFiltered = () => {
    setSelectedKeys((prev) => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        filteredRows.forEach((r) => next.delete(r.key));
      } else {
        filteredRows.forEach((r) => next.add(r.key));
      }
      return next;
    });
  };

  const targetPsTotal = targetDotCalc
    ? targetDotCalc.effectiveP + targetDotCalc.effectiveQ
    : 0;
  const neededShortfall =
    targetDotCalc && targetDotCalc.chenhLechUnc < 0
      ? Math.abs(targetDotCalc.chenhLechUnc)
      : null;

  return (
    <div
      className="fixed inset-0 z-40 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]"
      onClick={onClose}
    >
      <div
        className="flex max-h-[88vh] w-full max-w-5xl flex-col overflow-hidden rounded-xl border border-slate-200 bg-white shadow-2xl"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-start justify-between gap-3 border-b border-slate-200 bg-sky-50/70 px-5 py-3.5">
          <div>
            <h3 className="flex flex-wrap items-center gap-1.5 text-sm font-bold text-slate-900">
              <span>Chọn chứng từ UNC từ các đợt khác</span>
              <ArrowRight className="h-4 w-4 text-sky-700" />
              <span className="rounded bg-sky-700 px-2 py-0.5 text-xs text-white">
                {getDotDisplayLabel(targetDot)}
              </span>
            </h3>
            {targetDotCalc && (
              <p className="tabular-nums mt-1 text-xs text-slate-600">
                Tiền UNC hiện có:{' '}
                <strong className="text-slate-900">
                  {formatCurrency(targetDotCalc.tongTienUnc, separator)}
                </strong>{' '}
                • Phát sinh:{' '}
                <strong className="text-slate-900">
                  {formatCurrency(targetPsTotal, separator)}
                </strong>{' '}
                • Chênh lệch hiện tại:{' '}
                <strong
                  className={
                    targetDotCalc.chenhLechUnc === 0 ? 'text-emerald-700' : 'text-rose-700'
                  }
                >
                  {formatCurrency(targetDotCalc.chenhLechUnc, separator)}
                </strong>
              </p>
            )}
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Đóng hộp thoại chọn UNC"
            className="rounded-lg border border-slate-200 bg-white p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-800"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Search */}
        <div className="border-b border-slate-200 bg-white px-5 py-2.5">
          <div className="relative">
            <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Tìm nhanh theo Số UNC, Số tiền, Ngày UNC, Loại UNC hoặc Đợt đang chứa..."
              className="w-full rounded-lg border border-slate-300 bg-slate-50/50 py-1.5 pl-8 pr-8 text-xs focus:border-sky-500 focus:bg-white focus:outline-none"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => setSearchQuery('')}
                className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
        </div>

        {/* Table */}
        <div className="max-h-[55vh] flex-1 overflow-auto">
          {allOtherRows.length === 0 ? (
            <div className="px-6 py-10 text-center text-xs text-slate-500">
              Không có chứng từ UNC nào ở các đợt khác để chọn.
            </div>
          ) : filteredRows.length === 0 ? (
            <div className="px-6 py-10 text-center text-xs text-slate-500">
              Không tìm thấy chứng từ UNC phù hợp với từ khóa "{searchQuery}".
            </div>
          ) : (
            <table className="w-full border-collapse text-left text-xs">
              <thead className="sticky top-0 z-10 border-b border-slate-200 bg-slate-100 text-[11px] font-bold uppercase text-slate-600">
                <tr>
                  <th className="w-9 px-3 py-2 text-center">
                    <input
                      type="checkbox"
                      checked={allFilteredSelected}
                      onChange={toggleAllFiltered}
                      aria-label="Chọn tất cả UNC đang hiển thị"
                    />
                  </th>
                  <th className="px-3 py-2">Số UNC</th>
                  <th className="px-3 py-2 text-right">Số tiền UNC</th>
                  <th className="px-3 py-2">Ngày UNC</th>
                  <th className="px-3 py-2">Loại UNC</th>
                  <th className="px-3 py-2">Đang ở đợt</th>
                  <th className="px-3 py-2 text-right">Thao tác</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredRows.map((row) => {
                  const checked = selectedKeys.has(row.key);
                  const matchesShortfall =
                    neededShortfall !== null && row.unc.soTienUnc === neededShortfall;
                  return (
                    <tr
                      key={row.key}
                      onClick={() => toggleRow(row.key)}
                      className={`cursor-pointer transition ${
                        checked ? 'bg-sky-50/70' : 'hover:bg-slate-50'
                      }`}
                    >
                      <td
                        className="px-3 py-2 text-center"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() => toggleRow(row.key)}
                        />
                      </td>
                      <td className="px-3 py-2">
                        {row.unc.soUnc ? (
                          <span className="font-mono font-bold text-slate-900">
                            {row.unc.soUnc}
                          </span>
                        ) : (
                          <span className="italic text-slate-400">Chưa có số UNC</span>
                        )}
                      </td>
                      <td className="tabular-nums px-3 py-2 text-right font-bold text-slate-900">
                        <div className="inline-flex items-center justify-end gap-1.5">
                          {matchesShortfall && (
                            <span className="inline-flex items-center gap-0.5 rounded bg-emerald-100 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-800">
                              <CheckCircle2 className="h-3 w-3" /> Khớp số lệch
                            </span>
                          )}
                          <span>{formatCurrency(row.unc.soTienUnc, separator)}</span>
                        </div>
                      </td>
                      <td className="px-3 py-2 font-mono text-slate-700">
                        {formatDateVi(row.unc.ngayUnc)}
                      </td>
                      <td className="px-3 py-2">
                        <span className="rounded bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-700">
                          {row.unc.loaiUnc}
                        </span>
                      </td>
                      <td className="px-3 py-2">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span
                            className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                              row.isUnassignedPool
                                ? 'bg-amber-100 text-amber-900'
                                : 'bg-sky-100 text-sky-900'
                            }`}
                          >
                            {row.fromDotLabel}
                          </span>
                          {row.sourceDotMatched && (
                            <span className="rounded bg-emerald-50 px-1.5 py-0.5 text-[10px] font-semibold text-emerald-700">
                              Đợt đã khớp
                            </span>
                          )}
                        </div>
                      </td>
                      <td
                        className="px-3 py-2 text-right"
                        onClick={(e) => e.stopPropagation()}
                      >
                        <button
                          type="button"
                          onClick={() => onRequestMove([row])}
                          className="rounded-md border border-sky-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                        >
                          Chọn
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-200 bg-slate-50 px-5 py-3 text-xs">
          <div className="tabular-nums text-slate-600">
            {selectedRows.length > 0 ? (
              <span>
                Đã chọn <strong className="text-sky-800">{selectedRows.length}</strong> UNC • Tổng
                tiền:{' '}
                <strong className="text-slate-900">
                  {formatCurrency(selectedTotal, separator)}
                </strong>
              </span>
            ) : (
              <span>
                Đang hiển thị <strong>{filteredRows.length}</strong> / {allOtherRows.length} chứng
                từ UNC từ các đợt khác
              </span>
            )}
          </div>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100"
            >
              Đóng
            </button>
            {selectedRows.length > 0 && (
              <button
                type="button"
                onClick={() => onRequestMove(selectedRows)}
                className="inline-flex items-center gap-1.5 rounded-lg bg-sky-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
              >
                <span>
                  Thêm {selectedRows.length} UNC đã chọn vào Đợt #{targetDot.stt}
                </span>
              </button>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}
