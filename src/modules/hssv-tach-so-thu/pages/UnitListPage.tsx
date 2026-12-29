import { useEffect, useMemo, useRef, useState } from 'react';
import { Lock, Search, Unlock, X } from 'lucide-react';
import { formatCurrency } from '@core/math/decimal';
import { useConfirm } from '@core/ui/ConfirmDialog';
import { summarizeD11ExplainedDiff } from '../engine/d11-reconcile';
import { useAppStore } from '../store/app-store';

interface UnitListPageProps {
  onOpenUnit: (maDonVi: string) => void;
}

const STATUS_BADGE: Record<string, { label: string; cls: string }> = {
  draft: { label: 'Đang rà soát', cls: 'bg-slate-100 text-slate-700' },
  submitted: { label: 'Chờ duyệt', cls: 'bg-amber-100 text-amber-800' },
  locked: { label: 'Đã chốt khóa', cls: 'bg-emerald-100 text-emerald-800' },
};

export function UnitListPage({ onOpenUnit }: UnitListPageProps) {
  const {
    state,
    currentUser,
    activeKy,
    unitSummaries,
    canEditUnit,
    bulkTransitionUnitStatus,
  } = useAppStore();
  const { askConfirm } = useConfirm();
  const sep = state.settings.thousandSeparator;
  const canBulkManage = currentUser?.role === 'admin' && activeKy.trangThai !== 'locked';

  const [selectedCodes, setSelectedCodes] = useState<Set<string>>(() => new Set());
  const [bulkNotice, setBulkNotice] = useState<string | null>(null);
  const headerCheckboxRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    setSelectedCodes(new Set());
    setBulkNotice(null);
  }, [activeKy.id]);

  const d11Reasons = useMemo(
    () => state.reasonConfigs.filter((r) => r.category === 'chenh_lech_d11' && r.isActive),
    [state.reasonConfigs]
  );
  const d11DiffByUnit = useMemo(() => {
    const map = new Map<string, ReturnType<typeof summarizeD11ExplainedDiff>>();
    for (const u of unitSummaries) {
      map.set(u.maDonVi, summarizeD11ExplainedDiff(u.d11Reconcile.items, d11Reasons));
    }
    return map;
  }, [unitSummaries, d11Reasons]);

  const [query, setQuery] = useState('');
  const [filterCq, setFilterCq] = useState(
    currentUser?.role === 'specialist' ? currentUser.username : 'ALL'
  );
  const [filterStatus, setFilterStatus] = useState('ALL');
  const [onlyDiff, setOnlyDiff] = useState(false);

  const cqOptions = useMemo(() => {
    const s = new Set<string>();
    for (const u of unitSummaries) {
      if (u.chuyenQuanUsername) s.add(u.chuyenQuanUsername);
    }
    return Array.from(s).sort();
  }, [unitSummaries]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return unitSummaries.filter((u) => {
      if (
        q &&
        !u.maDonVi.toLowerCase().includes(q) &&
        !(u.maDonViMoi ?? '').toLowerCase().includes(q) &&
        !u.tenDonVi.toLowerCase().includes(q)
      ) {
        return false;
      }
      if (filterCq !== 'ALL' && (u.chuyenQuanUsername ?? '') !== filterCq) {
        return false;
      }
      if (filterStatus !== 'ALL' && u.trangThai !== filterStatus) {
        return false;
      }
      if (onlyDiff) {
        const c12 = u.c12ByMonth[12];
        const hasC12Diff = Boolean(c12 && c12.chenhLech !== null && c12.chenhLech !== 0);
        if (
          u.tongChenhLechUnc === 0 &&
          !hasC12Diff &&
          u.d11Reconcile.missingExplanationsCount === 0
        ) {
          return false;
        }
      }
      return true;
    });
  }, [unitSummaries, query, filterCq, filterStatus, onlyDiff]);

  const filteredCodes = useMemo(() => filtered.map((u) => u.maDonVi), [filtered]);
  const selectedInFilteredCount = useMemo(
    () => filteredCodes.filter((c) => selectedCodes.has(c)).length,
    [filteredCodes, selectedCodes]
  );
  const allFilteredSelected =
    filteredCodes.length > 0 && selectedInFilteredCount === filteredCodes.length;
  const someFilteredSelected = selectedInFilteredCount > 0 && !allFilteredSelected;

  useEffect(() => {
    if (headerCheckboxRef.current) {
      headerCheckboxRef.current.indeterminate = someFilteredSelected;
    }
  }, [someFilteredSelected]);

  const { lockableCodes, unlockableCodes } = useMemo(() => {
    const lockable: string[] = [];
    const unlockable: string[] = [];
    for (const u of unitSummaries) {
      if (!selectedCodes.has(u.maDonVi)) continue;
      if (u.trangThai === 'locked') {
        unlockable.push(u.maDonVi);
      } else {
        lockable.push(u.maDonVi);
      }
    }
    return { lockableCodes: lockable, unlockableCodes: unlockable };
  }, [unitSummaries, selectedCodes]);

  const toggleSelectOne = (maDonVi: string) => {
    setSelectedCodes((prev) => {
      const next = new Set(prev);
      if (next.has(maDonVi)) next.delete(maDonVi);
      else next.add(maDonVi);
      return next;
    });
  };

  const toggleSelectAllFiltered = () => {
    setSelectedCodes((prev) => {
      const next = new Set(prev);
      if (allFilteredSelected) {
        for (const c of filteredCodes) next.delete(c);
      } else {
        for (const c of filteredCodes) next.add(c);
      }
      return next;
    });
  };

  const handleBulkLock = () => {
    if (lockableCodes.length === 0) return;
    askConfirm(
      {
        title: 'Chốt khóa hàng loạt',
        message: `Xác nhận chốt khóa ${lockableCodes.length} đơn vị đã chọn? Sau khi chốt khóa, chuyên quản sẽ không thể chỉnh sửa dữ liệu các đơn vị này cho đến khi Admin mở khóa.`,
        confirmText: `Chốt khóa (${lockableCodes.length})`,
        tone: 'primary',
      },
      () => {
        const count = bulkTransitionUnitStatus(lockableCodes, 'locked');
        setSelectedCodes(new Set());
        if (count > 0) setBulkNotice(`Đã chốt khóa ${count} đơn vị.`);
      }
    );
  };

  const handleBulkUnlock = () => {
    if (unlockableCodes.length === 0) return;
    askConfirm(
      {
        title: 'Mở khóa hàng loạt',
        message: `Xác nhận mở khóa ${unlockableCodes.length} đơn vị đã chọn về trạng thái Đang rà soát? Chuyên quản phụ trách sẽ có thể chỉnh sửa lại số liệu các đơn vị này.`,
        confirmText: `Mở khóa (${unlockableCodes.length})`,
        tone: 'danger',
      },
      () => {
        const count = bulkTransitionUnitStatus(unlockableCodes, 'draft');
        setSelectedCodes(new Set());
        if (count > 0) {
          setBulkNotice(`Đã mở khóa ${count} đơn vị về trạng thái Đang rà soát.`);
        }
      }
    );
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-lg font-bold text-slate-900">
            Danh sách Đơn vị ({filtered.length}/{unitSummaries.length})
          </h2>
          <p className="text-xs text-slate-500">
            Chuyên quản chỉ sửa được đơn vị mình phụ trách khi ở trạng thái Đang rà soát; được xem tất cả đơn vị khác.
          </p>
        </div>
      </div>

      {/* Bộ lọc */}
      <div className="flex flex-wrap items-center gap-3 rounded-xl border border-slate-200 bg-white p-3 shadow-sm">
        <div className="relative min-w-[220px] flex-1">
          <Search className="absolute left-3 top-2.5 h-4 w-4 text-slate-400" />
          <input
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Tìm theo mã cũ, mã mới hoặc tên trường..."
            className="w-full rounded-lg border border-slate-300 py-1.5 pl-9 pr-3 text-sm focus:border-sky-600 focus:outline-none"
          />
        </div>

        <select
          value={filterCq}
          onChange={(e) => setFilterCq(e.target.value)}
          className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
        >
          <option value="ALL">Tất cả chuyên quản</option>
          {cqOptions.map((c) => (
            <option key={c} value={c}>
              CQ: {c}
            </option>
          ))}
        </select>

        <select
          value={filterStatus}
          onChange={(e) => setFilterStatus(e.target.value)}
          className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
        >
          <option value="ALL">Tất cả trạng thái</option>
          <option value="draft">Đang rà soát</option>
          <option value="submitted">Chờ duyệt</option>
          <option value="locked">Đã chốt khóa</option>
        </select>

        <label className="inline-flex cursor-pointer items-center gap-1.5 text-xs font-semibold text-slate-700">
          <input
            type="checkbox"
            checked={onlyDiff}
            onChange={(e) => setOnlyDiff(e.target.checked)}
            className="h-4 w-4 rounded text-sky-700"
          />
          Chỉ hiện đơn vị có lệch
        </label>
      </div>

      {/* Thông báo kết quả thao tác hàng loạt */}
      {bulkNotice && (
        <div className="flex items-center justify-between gap-2 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-2 text-xs font-medium text-emerald-800">
          <span>{bulkNotice}</span>
          <button
            type="button"
            onClick={() => setBulkNotice(null)}
            className="rounded p-1 text-emerald-700 hover:bg-emerald-100"
            title="Đóng thông báo"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* Thanh thao tác hàng loạt cho Admin */}
      {canBulkManage && selectedCodes.size > 0 && (
        <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-sky-200 bg-sky-50 px-4 py-2.5 shadow-sm">
          <div className="text-xs font-semibold text-sky-900">
            Đã chọn <span className="font-bold text-sky-700">{selectedCodes.size}</span> đơn vị
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={lockableCodes.length === 0}
              onClick={handleBulkLock}
              className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-emerald-800 disabled:cursor-not-allowed disabled:opacity-45"
            >
              <Lock className="h-3.5 w-3.5" />
              Chốt khóa ({lockableCodes.length})
            </button>
            <button
              type="button"
              disabled={unlockableCodes.length === 0}
              onClick={handleBulkUnlock}
              className="inline-flex items-center gap-1.5 rounded-lg bg-amber-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-700 disabled:cursor-not-allowed disabled:opacity-45"
            >
              <Unlock className="h-3.5 w-3.5" />
              Mở khóa ({unlockableCodes.length})
            </button>
            <button
              type="button"
              onClick={() => setSelectedCodes(new Set())}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <X className="h-3.5 w-3.5" />
              Bỏ chọn
            </button>
          </div>
        </div>
      )}

      {/* Bảng đơn vị */}
      <div className="max-h-[calc(100vh-235px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
        <table className="sticky-report-table w-full text-left text-xs">
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
              {canBulkManage && (
                <th className="w-10 p-3 text-center">
                  <input
                    ref={headerCheckboxRef}
                    type="checkbox"
                    checked={allFilteredSelected}
                    onChange={toggleSelectAllFiltered}
                    title="Chọn / bỏ chọn tất cả đơn vị đang hiển thị"
                    className="h-4 w-4 cursor-pointer rounded text-sky-700"
                  />
                </th>
              )}
              <th className="p-3">Mã ĐV cũ</th>
              <th className="p-3">Mã ĐV mới</th>
              <th className="p-3">Tên đơn vị</th>
              <th className="p-3">Chuyên quản</th>
              <th className="p-3 text-right">Số thẻ</th>
              <th className="p-3 text-right">Số thực thu</th>
              <th className="p-3 text-right">Số thoái thu</th>
              <th className="p-3 text-right">Sau trừ hoàn trả</th>
              <th className="p-3 text-right">Phải trích CSSKBĐ</th>
              <th className="p-3 text-right">Phải chi thù lao</th>
              <th className="p-3 text-right">Chênh lệch D11a-TS</th>
              <th className="p-3 text-right">Lệch C12 (T12)</th>
              <th className="p-3 text-right">Lệch UNC</th>
              <th className="min-w-[130px] whitespace-nowrap p-3 text-center">Trạng thái</th>
              <th className="min-w-[140px] whitespace-nowrap p-3 text-center">Thao tác</th>
            </tr>
          </thead>
          <tbody>
            {filtered.map((u) => {
              const st = STATUS_BADGE[u.trangThai] ?? STATUS_BADGE.draft!;
              const c12 = u.c12ByMonth[12];
              const editable = canEditUnit(u.maDonVi);
              const d11Total = u.d11Reconcile.tongThuLaoTinhToan - u.d11Reconcile.tongThuLaoD11;
              const d11Diff = d11DiffByUnit.get(u.maDonVi);

              const isSelected = selectedCodes.has(u.maDonVi);

              return (
                <tr
                  key={u.maDonVi}
                  className={`border-b border-slate-100 transition hover:bg-sky-50/30 ${
                    canBulkManage && isSelected ? 'bg-sky-50/50' : ''
                  }`}
                >
                  {canBulkManage && (
                    <td className="w-10 p-3 text-center">
                      <input
                        type="checkbox"
                        checked={isSelected}
                        onChange={() => toggleSelectOne(u.maDonVi)}
                        aria-label={`Chọn đơn vị ${u.maDonVi}`}
                        className="h-4 w-4 cursor-pointer rounded text-sky-700"
                      />
                    </td>
                  )}
                  <td className="p-3 font-mono font-bold text-sky-800">{u.maDonVi}</td>
                  <td className="p-3 font-mono text-slate-700">{u.maDonViMoi || '—'}</td>
                  <td className="p-3 font-medium text-slate-900">{u.tenDonVi}</td>
                  <td className="p-3 font-mono text-slate-600">{u.chuyenQuanUsername ?? '-'}</td>
                  <td className="tabular-nums p-3 text-right">{formatCurrency(u.tongSoThe, sep)}</td>
                  <td className="tabular-nums p-3 text-right">
                    {formatCurrency(u.tongThucThu, sep)}
                  </td>
                  <td className="tabular-nums p-3 text-right">
                    {formatCurrency(u.tongHoanTra, sep)}
                  </td>
                  <td className="tabular-nums p-3 text-right font-semibold">
                    {formatCurrency(u.sauTruHoanTra, sep)}
                  </td>
                  <td className="tabular-nums p-3 text-right">
                    {formatCurrency(u.csskbdTongPhaiTrich, sep)}
                  </td>
                  <td className="tabular-nums p-3 text-right">
                    {formatCurrency(u.thuLaoPhaiChi, sep)}
                  </td>
                  <td
                    className={`tabular-nums p-3 text-right font-semibold ${
                      d11Total === 0
                        ? 'text-emerald-700'
                        : (d11Diff?.unexplainedAmount ?? 0) === 0
                          ? 'text-sky-700'
                          : 'text-rose-700'
                    }`}
                  >
                    <div>{formatCurrency(d11Total, sep)}</div>
                    {d11Diff &&
                      (d11Diff.explainedAmount !== 0 || d11Diff.unexplainedAmount !== 0) && (
                        <div className="mt-0.5 text-[10px] font-medium leading-tight">
                          <span className="text-sky-700">
                            Đã TM: {formatCurrency(d11Diff.explainedAmount, sep)}
                          </span>
                          {d11Diff.unexplainedAmount !== 0 && (
                            <span className="ml-1 text-rose-700">
                              • Chưa TM: {formatCurrency(d11Diff.unexplainedAmount, sep)}
                            </span>
                          )}
                        </div>
                      )}
                  </td>
                  <td
                    className={`tabular-nums p-3 text-right font-semibold ${
                      c12?.chenhLech === 0
                        ? 'text-emerald-700'
                        : c12?.chenhLech === null || c12?.chenhLech === undefined
                          ? 'text-slate-400'
                          : 'text-rose-700'
                    }`}
                  >
                    {c12?.chenhLech === null || c12?.chenhLech === undefined
                      ? 'Chưa import'
                      : formatCurrency(c12.chenhLech, sep)}
                  </td>
                  <td
                    className={`tabular-nums p-3 text-right font-semibold ${
                      u.tongChenhLechUnc === 0 ? 'text-emerald-700' : 'text-rose-700'
                    }`}
                  >
                    {formatCurrency(u.tongChenhLechUnc, sep)}
                  </td>
                  <td className="min-w-[130px] whitespace-nowrap p-3 text-center">
                    <span
                      className={`inline-block whitespace-nowrap rounded-full px-3 py-1 text-[11px] font-semibold ${st.cls}`}
                    >
                      {st.label}
                    </span>
                  </td>
                  <td className="min-w-[140px] whitespace-nowrap p-3 text-center">
                    <button
                      type="button"
                      onClick={() => onOpenUnit(u.maDonVi)}
                      className="whitespace-nowrap rounded-lg bg-sky-700 px-4 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
                    >
                      {editable ? 'Rà soát / Sửa' : 'Xem chi tiết'}
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}
