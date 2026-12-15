import { AlertTriangle, CheckCircle2, FileWarning, Layers } from 'lucide-react';
import { formatCurrency, sumExact } from '@core/math/decimal';
import { useAppStore } from '../store/app-store';

interface DashboardPageProps {
  onOpenUnit: (maDonVi: string) => void;
}

export function DashboardPage({ onOpenUnit }: DashboardPageProps) {
  const { state, activeKy, unitSummaries } = useAppStore();
  const sep = state.settings.thousandSeparator;

  const totalThe = sumExact(unitSummaries.map((u) => u.tongSoThe));
  const totalThucThu = sumExact(unitSummaries.map((u) => u.tongThucThu));
  const totalSauHoanTra = sumExact(unitSummaries.map((u) => u.sauTruHoanTra));
  const totalCsskbd = sumExact(unitSummaries.map((u) => u.csskbdTongPhaiTrich));
  const totalThuLao = sumExact(unitSummaries.map((u) => u.thuLaoPhaiChi));

  const uncDiffUnits = unitSummaries.filter((u) => u.tongChenhLechUnc !== 0);
  const d11IssueUnits = unitSummaries.filter(
    (u) => u.d11Reconcile.missingExplanationsCount > 0 || u.d11Reconcile.countMismatchOverThreshold > 0
  );
  const c12DiffUnits = unitSummaries.filter((u) => {
    const res = u.c12ByMonth[12];
    return res && !res.datYeuCau && (res.chenhLech !== null || res.chenhLechThe !== null);
  });

  const submittedCount = unitSummaries.filter((u) => u.trangThai === 'submitted').length;
  const lockedCount = unitSummaries.filter((u) => u.trangThai === 'locked').length;

  const cqMap = new Map<
    string,
    { total: number; submittedOrLocked: number; uncDiff: number; c12Diff: number }
  >();
  for (const u of unitSummaries) {
    const key = u.chuyenQuanUsername || '(Chưa phân công)';
    const cur = cqMap.get(key) ?? { total: 0, submittedOrLocked: 0, uncDiff: 0, c12Diff: 0 };
    cur.total++;
    if (u.trangThai !== 'draft') cur.submittedOrLocked++;
    if (u.tongChenhLechUnc !== 0) cur.uncDiff++;
    const c12 = u.c12ByMonth[12];
    if (c12 && c12.datYeuCau === false) cur.c12Diff++;
    cqMap.set(key, cur);
  }

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-lg font-bold text-slate-900">
          Tổng quan Rà soát &amp; Tổng hợp — Kỳ báo cáo năm {activeKy.namHienTai}
        </h2>
        <p className="text-xs text-slate-500">
          Theo dõi toàn bộ {unitSummaries.length} đơn vị • Đã gửi duyệt: {submittedCount} • Đã chốt khóa: {lockedCount}
        </p>
      </div>

      {/* KPI Cards — Tách riêng Thù lao phải chi & CSSKBĐ phải trích */}
      <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
        <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="text-xs font-semibold uppercase text-slate-500">Tổng số thẻ / Thực thu</div>
          <div className="tabular-nums mt-1 text-xl font-bold text-slate-900">
            {formatCurrency(totalThucThu, sep)}
          </div>
          <div className="tabular-nums mt-0.5 text-xs text-slate-600">
            Tổng thẻ: {formatCurrency(totalThe, sep)} • Sau thoái thu: {formatCurrency(totalSauHoanTra, sep)}
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="text-xs font-semibold uppercase text-slate-500">Số phải trích CSSKBĐ (5%)</div>
          <div className="tabular-nums mt-1 text-xl font-bold text-slate-900">
            {formatCurrency(totalCsskbd, sep)}
          </div>
          <div className="mt-0.5 text-xs text-slate-500">
            Theo tỷ lệ trích của các đơn vị trong kỳ báo cáo
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="text-xs font-semibold uppercase text-slate-500">Số phải chi thù lao</div>
          <div className="tabular-nums mt-1 text-xl font-bold text-slate-900">
            {formatCurrency(totalThuLao, sep)}
          </div>
          <div className="mt-0.5 text-xs text-slate-500">
            Đã đối chiếu với dữ liệu D11a-TS
          </div>
        </div>

        <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
          <div className="flex items-center justify-between text-xs font-semibold uppercase text-slate-500">
            <span>Cảnh báo Lệch toàn kỳ</span>
            <Layers className="h-4 w-4 text-slate-400" />
          </div>
          <div className="mt-2 flex flex-wrap gap-1.5 text-xs font-bold">
            <span
              className={`rounded-md px-2 py-1 ${
                uncDiffUnits.length === 0
                  ? 'bg-emerald-100 text-emerald-800'
                  : 'bg-rose-100 text-rose-800'
              }`}
            >
              Lệch tiền thu: {uncDiffUnits.length} ĐV
            </span>
            <span
              className={`rounded-md px-2 py-1 ${
                d11IssueUnits.length === 0
                  ? 'bg-emerald-100 text-emerald-800'
                  : 'bg-amber-100 text-amber-800'
              }`}
            >
              Lệch D11: {d11IssueUnits.length} ĐV
            </span>
            <span
              className={`rounded-md px-2 py-1 ${
                c12DiffUnits.length === 0
                  ? 'bg-emerald-100 text-emerald-800'
                  : 'bg-rose-100 text-rose-800'
              }`}
            >
              Lệch C12: {c12DiffUnits.length} ĐV
            </span>
          </div>
        </div>
      </div>

      {/* Danh sách đơn vị cần ưu tiên xử lý */}
      <div className="grid gap-6 lg:grid-cols-2">
        <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
          <h3 className="mb-3 flex items-center gap-1.5 text-sm font-bold text-slate-800">
            <AlertTriangle className="h-4 w-4 text-amber-600" />
            Đơn vị còn chênh lệch UNC / C12-TS / D11a-TS
          </h3>
          {uncDiffUnits.length === 0 && c12DiffUnits.length === 0 && d11IssueUnits.length === 0 ? (
            <div className="flex items-center gap-2 rounded-lg bg-emerald-50 p-3 text-xs font-semibold text-emerald-700">
              <CheckCircle2 className="h-4 w-4" /> Tuyệt vời! Không có đơn vị nào bị lệch.
            </div>
          ) : (
            <div className="max-h-72 space-y-2 overflow-y-auto">
              {Array.from(new Set([...uncDiffUnits, ...c12DiffUnits, ...d11IssueUnits]))
                .slice(0, 30)
                .map((u) => {
                  const c12 = u.c12ByMonth[12];
                  return (
                    <button
                      key={u.maDonVi}
                      type="button"
                      onClick={() => onOpenUnit(u.maDonVi)}
                      className="flex w-full items-center justify-between rounded-lg border border-slate-200 p-2.5 text-left text-xs transition hover:border-sky-400 hover:bg-sky-50/40"
                    >
                      <div>
                        <span className="font-mono font-bold text-sky-800">{u.maDonVi}</span> —{' '}
                        <span className="font-medium text-slate-900">{u.tenDonVi}</span>
                        <div className="mt-0.5 text-[11px] text-slate-500">
                          Chuyên quản: {u.chuyenQuanUsername ?? 'Chưa phân công'}
                        </div>
                      </div>
                      <div className="tabular-nums text-right text-[11px]">
                        {u.tongChenhLechUnc !== 0 && (
                          <div className="font-semibold text-rose-700">
                            Lệch UNC: {formatCurrency(u.tongChenhLechUnc, sep)}
                          </div>
                        )}
                        {c12 && c12.datYeuCau === false && (
                          <div className="font-semibold text-rose-700">
                            Lệch C12: {formatCurrency(c12.chenhLech ?? 0, sep)}
                            {c12.chenhLechThe !== null && c12.chenhLechThe !== 0
                              ? ` (${c12.chenhLechThe} thẻ)`
                              : ''}
                          </div>
                        )}
                        {u.d11Reconcile.missingExplanationsCount > 0 && (
                          <div className="font-semibold text-sky-700">
                            Thiếu giải trình D11: {u.d11Reconcile.missingExplanationsCount}
                          </div>
                        )}
                      </div>
                    </button>
                  );
                })}
            </div>
          )}
        </section>

        {/* Tiến độ theo Chuyên quản */}
        <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
          <h3 className="mb-3 flex items-center gap-1.5 text-sm font-bold text-slate-800">
            <FileWarning className="h-4 w-4 text-sky-700" />
            Tiến độ rà soát theo Chuyên quản ({cqMap.size})
          </h3>
          <div className="max-h-72 overflow-y-auto">
            <table className="sticky-report-table w-full text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="p-2">Chuyên quản</th>
                  <th className="p-2 text-right">Số đơn vị</th>
                  <th className="p-2 text-right">Đã duyệt/khóa</th>
                  <th className="p-2 text-right">Lệch UNC</th>
                  <th className="p-2 text-right">Lệch C12</th>
                </tr>
              </thead>
              <tbody>
                {Array.from(cqMap.entries())
                  .sort((a, b) => b[1].total - a[1].total)
                  .map(([cq, stat]) => (
                    <tr key={cq} className="border-b border-slate-100">
                      <td className="p-2 font-mono font-semibold text-slate-800">{cq}</td>
                      <td className="tabular-nums p-2 text-right">{stat.total}</td>
                      <td className="tabular-nums p-2 text-right">
                        {stat.submittedOrLocked}/{stat.total}
                      </td>
                      <td className="tabular-nums p-2 text-right font-semibold text-rose-700">
                        {stat.uncDiff}
                      </td>
                      <td className="tabular-nums p-2 text-right font-semibold text-amber-700">
                        {stat.c12Diff}
                      </td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
        </section>
      </div>
    </div>
  );
}
