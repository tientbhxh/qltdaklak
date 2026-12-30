import { useMemo, useState } from 'react';
import { Download, FileDown } from 'lucide-react';
import { formatCurrency } from '@core/math/decimal';
import { buildFiveReports } from '../engine/reports';
import { exportReportExcel } from '../io/report-exporters';
import { exportReportPdf } from '../io/report-pdf-exporter';
import { useAppStore } from '../store/app-store';
import type { D11MatchStatus } from '../types';

const D11_STATUS_VI: Record<D11MatchStatus, { label: string; cls: string }> = {
  matched_exact: { label: 'Khớp 100%', cls: 'bg-emerald-100 text-emerald-800' },
  matched_within_tolerance: {
    label: 'Tự khớp D11 (lệch ≤ 10đ/thẻ)',
    cls: 'bg-sky-100 text-sky-800',
  },
  mismatch_over_threshold: { label: 'Lệch vượt ngưỡng', cls: 'bg-rose-100 text-rose-800' },
  only_on_ps: { label: 'Chỉ có trên bảng phát sinh', cls: 'bg-amber-100 text-amber-800' },
  only_on_d11: { label: 'Chỉ có trên D11a-TS', cls: 'bg-purple-100 text-purple-800' },
};

export function ReportsPage() {
  const { state, activeKy, unitSummaries } = useAppStore();
  const sep = state.settings.thousandSeparator;

  const [tab, setTab] = useState<'bangtach' | 'csskbd' | 'thulao' | 'd11' | 'c12' | 'tinhtrang'>(
    'bangtach'
  );
  const [filterCq, setFilterCq] = useState('ALL');
  const [c12Month, setC12Month] = useState(12);
  const [pdfBusy, setPdfBusy] = useState(false);

  const donViMap = useMemo(
    () => new Map(state.donVis.map((d) => [d.maDonVi, d])),
    [state.donVis]
  );

  const cqList = useMemo(() => {
    const s = new Set<string>();
    unitSummaries.forEach((u) => {
      if (u.chuyenQuanUsername) s.add(u.chuyenQuanUsername);
    });
    return Array.from(s).sort();
  }, [unitSummaries]);

  const enrichedSummaries = useMemo(() => {
    const base =
      filterCq === 'ALL'
        ? unitSummaries
        : unitSummaries.filter((u) => u.chuyenQuanUsername === filterCq);
    return base.map((u) => ({
      ...u,
      maDonViMoi: donViMap.get(u.maDonVi)?.maDonViMoi ?? u.maDonViMoi,
      tenDonVi: donViMap.get(u.maDonVi)?.tenDonVi ?? u.tenDonVi,
    }));
  }, [unitSummaries, filterCq, donViMap]);

  const d11Reasons = useMemo(
    () => state.reasonConfigs.filter((r) => r.category === 'chenh_lech_d11' && r.isActive),
    [state.reasonConfigs]
  );

  const fullNameByUsername = useMemo(
    () => new Map(state.accounts.map((a) => [a.profile.username, a.profile.fullName])),
    [state.accounts]
  );

  const bundle = useMemo(
    () =>
      buildFiveReports(enrichedSummaries, c12Month, {
        d11Reasons,
        fullNameByUsername,
      }),
    [enrichedSummaries, c12Month, d11Reasons, fullNameByUsername]
  );

  const y1 = activeKy.namHienTai;
  const y2 = activeKy.namSau;

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div>
          <h2 className="text-lg font-bold text-slate-900">
            Báo cáo Tổng hợp &amp; Xuất Excel / PDF — Kỳ báo cáo năm {activeKy.namHienTai}
          </h2>
          <p className="text-xs text-slate-500">
            Hiển thị, xuất Excel và xuất PDF đúng theo 3 biểu mẫu chuẩn cùng báo cáo đối chiếu D11a-TS, C12-TS và tình trạng rà soát.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <select
            value={filterCq}
            onChange={(e) => setFilterCq(e.target.value)}
            className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold"
          >
            <option value="ALL">Tất cả chuyên quản ({unitSummaries.length})</option>
            {cqList.map((c) => (
              <option key={c} value={c}>
                Chuyên quản: {c}
              </option>
            ))}
          </select>

          <button
            type="button"
            onClick={() => void exportReportExcel(tab, bundle, activeKy, state.settings)}
            className="inline-flex items-center gap-1.5 rounded-lg border border-sky-700 bg-white px-3 py-1.5 text-xs font-semibold text-sky-800 hover:bg-sky-50"
          >
            <Download className="h-3.5 w-3.5" /> Xuất tab hiện tại (.xlsx)
          </button>

          <button
            type="button"
            onClick={() => void exportReportExcel('all', bundle, activeKy, state.settings)}
            className="inline-flex items-center gap-1.5 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
          >
            <Download className="h-3.5 w-3.5" /> Xuất gộp cả 6 báo cáo (.xlsx)
          </button>

          <button
            type="button"
            disabled={pdfBusy}
            onClick={async () => {
              setPdfBusy(true);
              try {
                await exportReportPdf(tab, bundle, activeKy, state.settings);
              } finally {
                setPdfBusy(false);
              }
            }}
            title="Tải trực tiếp file PDF cho tab báo cáo hiện tại"
            className="inline-flex items-center gap-1.5 rounded-lg border border-rose-700 bg-white px-3 py-1.5 text-xs font-semibold text-rose-800 hover:bg-rose-50 disabled:opacity-60"
          >
            <FileDown className="h-3.5 w-3.5" />{' '}
            {pdfBusy ? 'Đang tạo PDF...' : 'Xuất tab hiện tại (.pdf)'}
          </button>

          <button
            type="button"
            disabled={pdfBusy}
            onClick={async () => {
              setPdfBusy(true);
              try {
                await exportReportPdf('all', bundle, activeKy, state.settings);
              } finally {
                setPdfBusy(false);
              }
            }}
            title="Tải trực tiếp file PDF gộp cả 6 báo cáo"
            className="inline-flex items-center gap-1.5 rounded-lg bg-rose-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-rose-800 disabled:opacity-60"
          >
            <FileDown className="h-3.5 w-3.5" />{' '}
            {pdfBusy ? 'Đang tạo PDF...' : 'Xuất gộp cả 6 báo cáo (.pdf)'}
          </button>
        </div>
      </div>

      {/* 5 Tabs */}
      <div className="flex flex-wrap gap-1.5 border-b border-slate-200">
        {[
          { id: 'bangtach', label: '1. Bảng tách số thu' },
          { id: 'csskbd', label: '2. Tổng hợp CSSKBĐ (5%)' },
          { id: 'thulao', label: '3. Tổng hợp Thù lao' },
          { id: 'd11', label: '4. Chênh lệch D11a-TS', count: bundle.d11Reconcile.length },
          { id: 'c12', label: '5. Đối chiếu C12-TS' },
          { id: 'tinhtrang', label: '6. Tình trạng rà soát theo CQ' },
        ].map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => setTab(t.id as typeof tab)}
            className={`inline-flex items-center gap-1.5 rounded-t-lg px-3.5 py-2 text-xs font-bold ${
              tab === t.id
                ? 'border border-b-white border-slate-200 bg-white text-sky-800'
                : 'text-slate-600 hover:bg-slate-100'
            }`}
          >
            <span>{t.label}</span>
            {'count' in t && typeof t.count === 'number' && (
              <span className="rounded-full bg-amber-100 px-1.5 py-0.5 text-[10px] font-bold text-amber-800">
                {t.count}
              </span>
            )}
          </button>
        ))}
      </div>

      {/* BẢNG 1: Đúng chuẩn 1. Mau Bang tach.xlsx (17 cột A..Q) */}
      {tab === 'bangtach' && (
        <div className="max-h-[calc(100vh-225px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="sticky-report-table grid-bordered w-full text-xs">
            <thead>
              <tr className="bg-sky-50 text-center font-bold text-slate-800">
                <th rowSpan={2} className="border border-slate-300 p-2">STT</th>
                <th rowSpan={2} className="border border-slate-300 p-2">Mã đơn vị</th>
                <th rowSpan={2} className="min-w-[200px] border border-slate-300 p-2">Tên đơn vị</th>
                <th rowSpan={2} className="border border-slate-300 p-2">Tổng số thẻ</th>
                <th colSpan={2} className="border border-slate-300 p-2">Trong đó</th>
                <th rowSpan={2} className="border border-slate-300 p-2">Số tiền thực thu năm {y1}</th>
                <th colSpan={2} className="border border-slate-300 p-2">Trong đó</th>
                <th rowSpan={2} className="border border-slate-300 p-2">Thoái thu trong năm</th>
                <th colSpan={2} className="border border-slate-300 p-2">Trong đó</th>
                <th rowSpan={2} className="border border-slate-300 p-2">Số tiền sau khi trừ thoái thu</th>
                <th colSpan={2} className="border border-slate-300 p-2">Trong đó</th>
                <th colSpan={2} className="border border-slate-300 p-2">NSNN hỗ trợ</th>
              </tr>
              <tr className="bg-sky-50 text-center font-bold text-slate-700">
                <th className="border border-slate-300 p-1.5">Năm {y1}</th>
                <th className="border border-slate-300 p-1.5">Năm {y2}</th>
                <th className="border border-slate-300 p-1.5">Thu cho HSD năm {y1}</th>
                <th className="border border-slate-300 p-1.5">Thu cho HSD năm {y2}</th>
                <th className="border border-slate-300 p-1.5">HSD năm {y1}</th>
                <th className="border border-slate-300 p-1.5">HSD năm {y2}</th>
                <th className="border border-slate-300 p-1.5">Thu cho HSD năm {y1}</th>
                <th className="border border-slate-300 p-1.5">Thu cho HSD năm {y2}</th>
                <th className="border border-slate-300 p-1.5">HSD năm {y1}</th>
                <th className="border border-slate-300 p-1.5">HSD năm {y2}</th>
              </tr>
              <tr className="bg-slate-100 text-center text-[11px] font-semibold text-slate-600">
                {['A','B','C','1=2+3','2','3','4=5+6','5','6','7=8+9','8','9','10=4-7=11+12','11','12','13','14'].map((c, i) => (
                  <th key={i} className="border border-slate-300 px-2 py-1">{c}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {bundle.bangTach.rows.map((r) => (
                <tr key={r.maDonVi} className="hover:bg-slate-50">
                  <td className="border border-slate-200 p-2 text-center">{r.stt}</td>
                  <td className="border border-slate-200 p-2 text-center font-mono font-bold text-sky-800">
                    {r.maDonViMoi || '—'}
                  </td>
                  <td className="border border-slate-200 p-2">{r.tenDonVi}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold">{formatCurrency(r.tongSoThe, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.theY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.theY2, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold">{formatCurrency(r.tongThucThu, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.thucThuY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.thucThuY2, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.tongHoanTra, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.hoanTraY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.hoanTraY2, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right font-bold text-slate-900">{formatCurrency(r.sauTruHoanTra, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.hssvDongY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.hssvDongY2, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.nsHoTroY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.nsHoTroY2, sep)}</td>
                </tr>
              ))}
              <tr className="bg-sky-50 font-bold text-sky-900">
                <td colSpan={3} className="border border-slate-300 p-2 text-center">Tổng cộng</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.tongSoThe, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.theY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.theY2, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.tongThucThu, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.thucThuY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.thucThuY2, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.tongHoanTra, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.hoanTraY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.hoanTraY2, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.sauTruHoanTra, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.hssvDongY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.hssvDongY2, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.nsHoTroY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.bangTach.totals.nsHoTroY2, sep)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      )}

      {/* BẢNG 2: Đúng chuẩn 2. Mau CSSKBD.xlsx (21 cột A..U) */}
      {tab === 'csskbd' && (
        <div className="max-h-[calc(100vh-225px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="sticky-report-table grid-bordered w-full text-xs">
            <thead>
              <tr className="bg-teal-50 text-center font-bold text-slate-800">
                <th rowSpan={3} className="border border-slate-300 p-2">STT</th>
                <th rowSpan={3} className="border border-slate-300 p-2">Mã đơn vị</th>
                <th rowSpan={3} className="min-w-[190px] border border-slate-300 p-2">Tên đơn vị</th>
                <th colSpan={2} className="border border-slate-300 p-2">
                  Số thu {y1 - 1} cho HSD năm {y1} (Từ SL năm trước)
                </th>
                <th colSpan={2} className="border border-slate-300 p-2">
                  Số thu {y1} cho HSD năm {y1}
                </th>
                <th colSpan={2} className="border border-slate-300 p-2">
                  Số thu {y1} cho HSD năm {y2} (Năm {y2} trích CSSKBĐ)
                </th>
                <th rowSpan={3} className="border border-slate-300 p-2">
                  Số phải trích CSSKBĐ cho HSSV tại trường
                </th>
                <th colSpan={3} className="border border-slate-300 p-2">
                  Điều chỉnh số phải trích (theo số tháng đủ điều kiện)
                </th>
                <th colSpan={4} className="border border-slate-300 p-2">
                  Số phải trích CSSKBĐ cho HSSV tham gia đối tượng khác
                </th>
                <th rowSpan={3} className="border border-slate-300 p-2">
                  Tổng số phải trích CSSKBĐ năm {y1}
                </th>
                <th rowSpan={3} className="border border-slate-300 p-2">Số đã trích</th>
                <th rowSpan={3} className="border border-slate-300 p-2">Số còn phải trích</th>
                <th rowSpan={3} className="min-w-[140px] border border-slate-300 p-2">Ghi chú</th>
              </tr>
              <tr className="bg-teal-50 text-center font-bold text-slate-700">
                <th rowSpan={2} className="border border-slate-300 p-1.5">Đối tượng đóng</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">NSNN hỗ trợ</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">Đối tượng đóng</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">NSNN hỗ trợ</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">Đối tượng đóng</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">NSNN hỗ trợ</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">Số tháng đủ điều kiện</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">Số thu làm căn cứ trích</th>
                <th rowSpan={2} className="border border-slate-300 p-1.5">Số phải trích sau điều chỉnh</th>
                <th colSpan={2} className="border border-slate-300 p-1.5">Trẻ em</th>
                <th colSpan={2} className="border border-slate-300 p-1.5">Đối tượng khác</th>
              </tr>
              <tr className="bg-teal-50 text-center font-bold text-slate-700">
                <th className="border border-slate-300 p-1.5">Nội tỉnh</th>
                <th className="border border-slate-300 p-1.5">Ngoại tỉnh</th>
                <th className="border border-slate-300 p-1.5">Nội tỉnh</th>
                <th className="border border-slate-300 p-1.5">Ngoại tỉnh</th>
              </tr>
              <tr className="bg-slate-100 text-center text-[11px] font-semibold text-slate-600">
                {['A','B','C','1','2','3','4','5','6','7=(1+2+3+4)*5%','7a','7b','7c','8','9','10','11','12=7c+8+9+10+11','13','14=12-13','15'].map((c, i) => (
                  <th key={i} className="border border-slate-300 px-1.5 py-1">{c}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {bundle.csskbd.rows.map((r) => (
                <tr key={r.maDonVi} className="hover:bg-slate-50">
                  <td className="border border-slate-200 p-2 text-center">{r.stt}</td>
                  <td className="border border-slate-200 p-2 text-center font-mono font-bold text-sky-800">
                    {r.maDonViMoi || '—'}
                  </td>
                  <td className="border border-slate-200 p-2">{r.tenDonVi}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot1DtNamTruoc, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot2NsNamTruoc, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot3DtNamNayY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot4NsNamNayY1, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot5DtNamNayY2, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot6NsNamNayY2, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot7PhaiTrichChuan, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-center font-semibold">{r.cot7aSoThang}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot7bCanCuTrich, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold">{formatCurrency(r.cot7cSauDieuChinh, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot8TreEmNoiTinh, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot9TreEmNgoaiTinh, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot10KhacNoiTinh, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot11KhacNgoaiTinh, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right font-bold text-slate-900">{formatCurrency(r.cot12TongPhaiTrich, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right">{formatCurrency(r.cot13DaTrich, sep)}</td>
                  <td className="tabular-nums border border-slate-200 p-2 text-right font-bold">{formatCurrency(r.cot14ConPhaiTrich, sep)}</td>
                  <td className="border border-slate-200 p-2">{r.cot15GhiChu}</td>
                </tr>
              ))}
              <tr className="bg-teal-50 font-bold text-teal-900">
                <td colSpan={3} className="border border-slate-300 p-2 text-center">Tổng cộng</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot1DtNamTruoc, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot2NsNamTruoc, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot3DtNamNayY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot4NsNamNayY1, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot5DtNamNayY2, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot6NsNamNayY2, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot7PhaiTrichChuan, sep)}</td>
                <td className="border border-slate-300 p-2" />
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot7bCanCuTrich, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot7cSauDieuChinh, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot8TreEmNoiTinh, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot9TreEmNgoaiTinh, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot10KhacNoiTinh, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot11KhacNgoaiTinh, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot12TongPhaiTrich, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot13DaTrich, sep)}</td>
                <td className="tabular-nums border border-slate-300 p-2 text-right">{formatCurrency(bundle.csskbd.totals.cot14ConPhaiTrich, sep)}</td>
                <td className="border border-slate-300 p-2" />
              </tr>
            </tbody>
          </table>
        </div>
      )}

      {/* BẢNG 3: Tổng hợp chi thù lao (2 phần: Chi thù lao & Thu hồi thù lao theo tỷ lệ) */}
      {tab === 'thulao' && (() => {
        const { chiRates, thuHoiRates, rows: tlRows, totals: tlTotals } = bundle.thuLao;
        const hasSubRates = chiRates.length > 0 || thuHoiRates.length > 0;
        const topRowSpan = hasSubRates ? 3 : 2;
        const subRowSpan = hasSubRates ? 2 : 1;
        const chiColSpan = 3 + chiRates.length * 3;
        const thuHoiColSpan = 2 + thuHoiRates.length * 2;
        const numericColCount = chiColSpan + thuHoiColSpan + 3;
        const colCodes = [
          'A',
          'B',
          'C',
          ...Array.from({ length: numericColCount }, (_, i) => String(i + 1)),
          String(numericColCount + 1),
        ];

        return (
          <div className="max-h-[calc(100vh-225px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
            <table className="sticky-report-table grid-bordered w-full text-xs">
              <thead>
                <tr className="bg-indigo-50 text-center font-bold text-slate-800">
                  <th rowSpan={topRowSpan} className="border border-slate-300 p-2">STT</th>
                  <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Mã đơn vị</th>
                  <th rowSpan={topRowSpan} className="min-w-[190px] border border-slate-300 p-2">Tên đơn vị</th>
                  <th colSpan={chiColSpan} className="border border-slate-300 bg-indigo-100/80 p-2 text-indigo-950">
                    Phần chi thù lao
                  </th>
                  <th colSpan={thuHoiColSpan} className="border border-slate-300 bg-rose-100/80 p-2 text-rose-950">
                    Phần thu hồi thù lao
                  </th>
                  <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Thù lao phải chi năm {y1}</th>
                  <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Thù lao đã chi</th>
                  <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Thù lao còn phải chi</th>
                  <th rowSpan={topRowSpan} className="min-w-[140px] border border-slate-300 p-2">Ghi chú</th>
                </tr>
                <tr className="bg-indigo-50 text-center font-bold text-slate-700">
                  <th rowSpan={subRowSpan} className="border border-slate-300 p-1.5">Tổng số thẻ</th>
                  <th rowSpan={subRowSpan} className="border border-slate-300 p-1.5">Tổng số tiền thu</th>
                  <th rowSpan={subRowSpan} className="border border-slate-300 p-1.5">Tổng chi thù lao</th>
                  {chiRates.map((rate) => (
                    <th key={`chi-h-${rate.key}`} colSpan={3} className="border border-slate-300 bg-indigo-50 p-1.5">
                      Tỷ lệ {rate.label}
                    </th>
                  ))}
                  <th rowSpan={subRowSpan} className="border border-slate-300 bg-rose-50 p-1.5 text-rose-900">
                    Tổng tiền hoàn trả
                  </th>
                  <th rowSpan={subRowSpan} className="border border-slate-300 bg-rose-50 p-1.5 text-rose-900">
                    Tổng thù lao thu hồi
                  </th>
                  {thuHoiRates.map((rate) => (
                    <th key={`th-h-${rate.key}`} colSpan={2} className="border border-slate-300 bg-rose-50 p-1.5 text-rose-900">
                      Tỷ lệ {rate.label}
                    </th>
                  ))}
                </tr>
                {hasSubRates && (
                  <tr className="bg-slate-50 text-center font-semibold text-slate-700">
                    {chiRates.flatMap((rate) => [
                      <th key={`chi-the-${rate.key}`} className="border border-slate-300 p-1.5">Số thẻ</th>,
                      <th key={`chi-thu-${rate.key}`} className="border border-slate-300 p-1.5">Số thu</th>,
                      <th key={`chi-tl-${rate.key}`} className="border border-slate-300 p-1.5">Số chi thù lao</th>,
                    ])}
                    {thuHoiRates.flatMap((rate) => [
                      <th key={`th-ht-${rate.key}`} className="border border-slate-300 bg-rose-50/50 p-1.5 text-rose-900">
                        Tiền hoàn trả
                      </th>,
                      <th key={`th-tl-${rate.key}`} className="border border-slate-300 bg-rose-50/50 p-1.5 text-rose-900">
                        Thù lao thu hồi
                      </th>,
                    ])}
                  </tr>
                )}
                <tr className="bg-slate-100 text-center text-[11px] font-semibold text-slate-600">
                  {colCodes.map((c, i) => (
                    <th key={i} className="border border-slate-300 px-1.5 py-1">{c}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {tlRows.map((r) => (
                  <tr key={r.maDonVi} className="hover:bg-slate-50">
                    <td className="border border-slate-200 p-2 text-center">{r.stt}</td>
                    <td className="border border-slate-200 p-2 text-center font-mono font-bold text-sky-800">
                      {r.maDonViMoi || '—'}
                    </td>
                    <td className="border border-slate-200 p-2">{r.tenDonVi}</td>
                    <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold">
                      {formatCurrency(r.tongSoThe, sep)}
                    </td>
                    <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold">
                      {formatCurrency(r.tongTienThu, sep)}
                    </td>
                    <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold text-indigo-900">
                      {formatCurrency(r.tongChiThuLao, sep)}
                    </td>
                    {chiRates.flatMap((rate) => {
                      const c = r.chiByRate[rate.key];
                      return [
                        <td key={`c-the-${rate.key}`} className="tabular-nums border border-slate-200 p-2 text-right">
                          {formatCurrency(c?.soThe ?? 0, sep)}
                        </td>,
                        <td key={`c-thu-${rate.key}`} className="tabular-nums border border-slate-200 p-2 text-right">
                          {formatCurrency(c?.soTienThu ?? 0, sep)}
                        </td>,
                        <td key={`c-tl-${rate.key}`} className="tabular-nums border border-slate-200 p-2 text-right font-medium">
                          {formatCurrency(c?.soChiThuLao ?? 0, sep)}
                        </td>,
                      ];
                    })}
                    <td className="tabular-nums border border-slate-200 bg-rose-50/20 p-2 text-right font-semibold text-rose-800">
                      {formatCurrency(r.tongTienHoanTra, sep)}
                    </td>
                    <td className="tabular-nums border border-slate-200 bg-rose-50/20 p-2 text-right font-semibold text-rose-800">
                      {formatCurrency(r.tongThuHoiThuLao, sep)}
                    </td>
                    {thuHoiRates.flatMap((rate) => {
                      const c = r.thuHoiByRate[rate.key];
                      return [
                        <td key={`th-ht-${rate.key}`} className="tabular-nums border border-slate-200 bg-rose-50/20 p-2 text-right">
                          {formatCurrency(c?.soTienHoanTra ?? 0, sep)}
                        </td>,
                        <td key={`th-tl-${rate.key}`} className="tabular-nums border border-slate-200 bg-rose-50/20 p-2 text-right font-medium text-rose-800">
                          {formatCurrency(c?.soThuHoiThuLao ?? 0, sep)}
                        </td>,
                      ];
                    })}
                    <td className="tabular-nums border border-slate-200 p-2 text-right font-bold text-slate-900">
                      {formatCurrency(r.phaiChi, sep)}
                    </td>
                    <td className="tabular-nums border border-slate-200 p-2 text-right">
                      {formatCurrency(r.daChi, sep)}
                    </td>
                    <td className="tabular-nums border border-slate-200 p-2 text-right font-bold">
                      {formatCurrency(r.conPhaiChi, sep)}
                    </td>
                    <td className="border border-slate-200 p-2">{r.ghiChu}</td>
                  </tr>
                ))}
                <tr className="bg-indigo-50 font-bold text-indigo-900">
                  <td colSpan={3} className="border border-slate-300 p-2 text-center">Tổng cộng</td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(tlTotals.tongSoThe, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(tlTotals.tongTienThu, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(tlTotals.tongChiThuLao, sep)}
                  </td>
                  {chiRates.flatMap((rate) => {
                    const c = tlTotals.chiByRate[rate.key];
                    return [
                      <td key={`tot-c-the-${rate.key}`} className="tabular-nums border border-slate-300 p-2 text-right">
                        {formatCurrency(c?.soThe ?? 0, sep)}
                      </td>,
                      <td key={`tot-c-thu-${rate.key}`} className="tabular-nums border border-slate-300 p-2 text-right">
                        {formatCurrency(c?.soTienThu ?? 0, sep)}
                      </td>,
                      <td key={`tot-c-tl-${rate.key}`} className="tabular-nums border border-slate-300 p-2 text-right">
                        {formatCurrency(c?.soChiThuLao ?? 0, sep)}
                      </td>,
                    ];
                  })}
                  <td className="tabular-nums border border-slate-300 bg-rose-50/60 p-2 text-right text-rose-900">
                    {formatCurrency(tlTotals.tongTienHoanTra, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 bg-rose-50/60 p-2 text-right text-rose-900">
                    {formatCurrency(tlTotals.tongThuHoiThuLao, sep)}
                  </td>
                  {thuHoiRates.flatMap((rate) => {
                    const c = tlTotals.thuHoiByRate[rate.key];
                    return [
                      <td key={`tot-th-ht-${rate.key}`} className="tabular-nums border border-slate-300 bg-rose-50/60 p-2 text-right text-rose-900">
                        {formatCurrency(c?.soTienHoanTra ?? 0, sep)}
                      </td>,
                      <td key={`tot-th-tl-${rate.key}`} className="tabular-nums border border-slate-300 bg-rose-50/60 p-2 text-right text-rose-900">
                        {formatCurrency(c?.soThuHoiThuLao ?? 0, sep)}
                      </td>,
                    ];
                  })}
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(tlTotals.phaiChi, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(tlTotals.daChi, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(tlTotals.conPhaiChi, sep)}
                  </td>
                  <td className="border border-slate-300 p-2" />
                </tr>
              </tbody>
            </table>
          </div>
        );
      })()}

      {/* BẢNG 4: D11a-TS Việt hóa 100%, không viết tắt TL */}
      {tab === 'd11' && (
        <div className="max-h-[calc(100vh-225px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="sticky-report-table w-full text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                <th className="p-2.5">Mã đơn vị</th>
                <th className="p-2.5">Tên đơn vị</th>
                <th className="p-2.5">Đợt phát sinh</th>
                <th className="p-2.5">Trạng thái</th>
                <th className="p-2.5 text-right">Thù lao tính toán</th>
                <th className="p-2.5 text-right">Thù lao D11a-TS</th>
                <th className="p-2.5 text-right">Thù lao chốt</th>
                <th className="p-2.5 text-right">Chênh lệch</th>
                <th className="p-2.5">Nguyên nhân / Thuyết minh</th>
              </tr>
            </thead>
            <tbody>
              {bundle.d11Reconcile.slice(0, 300).map((r, idx) => {
                const st = D11_STATUS_VI[r.status];
                return (
                  <tr key={`${r.maDonVi}_${r.dotKey}_${idx}`} className="border-b border-slate-100">
                    <td className="p-2.5 font-mono font-bold text-sky-800">
                      {r.maDonViMoi || '—'}
                    </td>
                    <td className="p-2.5">{r.tenDonVi}</td>
                    <td className="p-2.5 font-mono">{r.dotGocD11 ?? r.dotKey}</td>
                    <td className="p-2.5">
                      <span className={`rounded px-2 py-0.5 text-[11px] font-semibold ${st.cls}`}>
                        {st.label}
                      </span>
                    </td>
                    <td className="tabular-nums p-2.5 text-right">{formatCurrency(r.thuLaoTinhToan, sep)}</td>
                    <td className="tabular-nums p-2.5 text-right">{formatCurrency(r.thuLaoD11, sep)}</td>
                    <td className="tabular-nums p-2.5 text-right font-bold text-teal-700">
                      {formatCurrency(r.thuLaoChot, sep)}
                    </td>
                    <td className="tabular-nums p-2.5 text-right font-semibold">{formatCurrency(r.chenhLech, sep)}</td>
                    <td className="p-2.5">{[r.nguyenNhan, r.thuyetMinh].filter(Boolean).join(' — ')}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}

      {/* BẢNG 5: Đối chiếu C12-TS có cả đối chiếu Số thẻ */}
      {tab === 'c12' && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center gap-3 text-xs">
            <span className="font-bold">Xem đối chiếu C12-TS tháng:</span>
            <select
              value={c12Month}
              onChange={(e) => setC12Month(Number(e.target.value))}
              className="rounded-lg border border-slate-300 bg-white px-3 py-1 font-semibold"
            >
              {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                <option key={m} value={m}>
                  Tháng {m}/{y1}
                </option>
              ))}
            </select>
            <span className="text-slate-500">
              (Các đơn vị chưa import số liệu C12-TS tháng {c12Month} sẽ hiển thị trạng thái “Chưa import C12-TS”)
            </span>
          </div>
          <div className="max-h-[calc(100vh-265px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
            <table className="sticky-report-table w-full text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                  <th className="p-2.5">STT</th>
                  <th className="p-2.5">Mã đơn vị</th>
                  <th className="p-2.5">Tên đơn vị</th>
                  <th className="p-2.5 text-right">Thẻ còn HSD</th>
                  <th className="p-2.5 text-right">Số thẻ C12-TS</th>
                  <th className="p-2.5 text-right">Chênh lệch thẻ</th>
                  <th className="p-2.5 text-right">Tiền còn lại</th>
                  <th className="p-2.5 text-right">Số dư tiền C12-TS</th>
                  <th className="p-2.5 text-right">Chênh lệch tiền</th>
                  <th className="p-2.5">Kết quả</th>
                </tr>
              </thead>
              <tbody>
                {bundle.c12Reconcile.map((r) => (
                  <tr key={r.maDonVi} className="border-b border-slate-100">
                    <td className="p-2.5">{r.stt}</td>
                    <td className="p-2.5 font-mono font-bold text-sky-800">
                      {r.maDonViMoi || '—'}
                    </td>
                    <td className="p-2.5">{r.tenDonVi}</td>
                    <td className="tabular-nums p-2.5 text-right">{formatCurrency(r.soTheConHsd, sep)}</td>
                    <td className="tabular-nums p-2.5 text-right">
                      {r.c12SoThe !== null ? formatCurrency(r.c12SoThe, sep) : '-'}
                    </td>
                    <td className="tabular-nums p-2.5 text-right font-semibold">
                      {r.chenhLechThe !== null ? formatCurrency(r.chenhLechThe, sep) : '-'}
                    </td>
                    <td className="tabular-nums p-2.5 text-right">{formatCurrency(r.tongTienConLai, sep)}</td>
                    <td className="tabular-nums p-2.5 text-right">
                      {r.c12SoDuCuoiKy !== null ? formatCurrency(r.c12SoDuCuoiKy, sep) : '-'}
                    </td>
                    <td className="tabular-nums p-2.5 text-right font-bold">
                      {r.chenhLech !== null ? formatCurrency(r.chenhLech, sep) : '-'}
                    </td>
                    <td className="p-2.5 font-semibold">
                      {r.datYeuCau === null ? (
                        <span className="text-slate-400">Chưa import C12-TS</span>
                      ) : r.datYeuCau ? (
                        <span className="text-emerald-700">Đạt yêu cầu</span>
                      ) : (
                        <span className="text-rose-700">Còn chênh lệch</span>
                      )}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* BẢNG 6: Thống kê tình trạng rà soát của các đơn vị theo Chuyên quản */}
      {tab === 'tinhtrang' && (
        <div className="space-y-3">
          <p className="text-xs text-slate-600">
            Thống kê trạng thái rà soát theo từng chuyên quản. Riêng các đơn vị{' '}
            <strong>Đang rà soát</strong> được phân tách số lượng đơn vị còn lệch UNC, lệch C12-TS (Tháng {c12Month}/{y1}) hoặc chưa thuyết minh D11a-TS. Một đơn vị có thể xuất hiện ở nhiều cột lỗi chi tiết; cột{' '}
            <strong>ĐV còn lệch / chưa TM</strong> đếm số đơn vị duy nhất còn tồn tại ít nhất 1 vấn đề.
          </p>
          <div className="max-h-[calc(100vh-265px)] min-h-[360px] overflow-auto rounded-xl border border-slate-200 bg-white shadow-sm">
            <table className="sticky-report-table grid-bordered w-full text-xs">
              <thead>
                <tr className="bg-amber-50 text-center font-bold text-slate-800">
                  <th rowSpan={2} className="border border-slate-300 p-2">STT</th>
                  <th rowSpan={2} className="min-w-[180px] border border-slate-300 p-2">
                    Chuyên quản
                  </th>
                  <th rowSpan={2} className="border border-slate-300 p-2">Tổng số ĐV</th>
                  <th colSpan={5} className="border border-slate-300 p-2">
                    Đang rà soát
                  </th>
                  <th rowSpan={2} className="border border-slate-300 p-2">Chờ duyệt</th>
                  <th rowSpan={2} className="border border-slate-300 p-2">Đã chốt khóa</th>
                  <th rowSpan={2} className="border border-slate-300 p-2">Tỷ lệ duyệt/khóa</th>
                </tr>
                <tr className="bg-amber-50 text-center font-bold text-slate-700">
                  <th className="border border-slate-300 p-1.5">Tổng đang rà soát</th>
                  <th className="border border-slate-300 p-1.5 text-rose-800">
                    ĐV còn lệch / chưa TM
                  </th>
                  <th className="border border-slate-300 p-1.5">Lệch UNC</th>
                  <th className="border border-slate-300 p-1.5">
                    Lệch C12 (T{c12Month})
                  </th>
                  <th className="border border-slate-300 p-1.5">Chưa TM D11a-TS</th>
                </tr>
              </thead>
              <tbody>
                {bundle.reviewStatusBySpecialist.rows.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="border border-slate-200 p-6 text-center text-slate-500">
                      Chưa có dữ liệu đơn vị trong kỳ báo cáo.
                    </td>
                  </tr>
                ) : (
                  bundle.reviewStatusBySpecialist.rows.map((r) => (
                    <tr key={r.chuyenQuan} className="hover:bg-slate-50">
                      <td className="border border-slate-200 p-2 text-center">{r.stt}</td>
                      <td className="border border-slate-200 p-2">
                        <span className="font-mono font-bold text-sky-800">{r.chuyenQuan}</span>
                        {r.hoTen && (
                          <span className="ml-1.5 text-slate-600">— {r.hoTen}</span>
                        )}
                      </td>
                      <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold">
                        {formatCurrency(r.tongDonVi, sep)}
                      </td>
                      <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold text-slate-800">
                        {formatCurrency(r.dangRaSoat, sep)}
                      </td>
                      <td
                        className={`tabular-nums border border-slate-200 p-2 text-right font-bold ${
                          r.dangRaSoatConVanDe > 0 ? 'text-rose-700' : 'text-emerald-700'
                        }`}
                      >
                        {formatCurrency(r.dangRaSoatConVanDe, sep)}
                      </td>
                      <td
                        className={`tabular-nums border border-slate-200 p-2 text-right ${
                          r.dangRaSoatLechUnc > 0 ? 'font-semibold text-rose-700' : 'text-slate-500'
                        }`}
                      >
                        {formatCurrency(r.dangRaSoatLechUnc, sep)}
                      </td>
                      <td
                        className={`tabular-nums border border-slate-200 p-2 text-right ${
                          r.dangRaSoatLechC12 > 0 ? 'font-semibold text-rose-700' : 'text-slate-500'
                        }`}
                      >
                        {formatCurrency(r.dangRaSoatLechC12, sep)}
                      </td>
                      <td
                        className={`tabular-nums border border-slate-200 p-2 text-right ${
                          r.dangRaSoatChuaTmD11 > 0
                            ? 'font-semibold text-amber-700'
                            : 'text-slate-500'
                        }`}
                      >
                        {formatCurrency(r.dangRaSoatChuaTmD11, sep)}
                      </td>
                      <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold text-amber-700">
                        {formatCurrency(r.choDuyet, sep)}
                      </td>
                      <td className="tabular-nums border border-slate-200 p-2 text-right font-semibold text-emerald-700">
                        {formatCurrency(r.daChotKhoa, sep)}
                      </td>
                      <td className="tabular-nums border border-slate-200 p-2 text-right font-bold text-slate-900">
                        {r.tyLeHoanThanh}%
                      </td>
                    </tr>
                  ))
                )}
                <tr className="bg-amber-50 font-bold text-amber-950">
                  <td colSpan={2} className="border border-slate-300 p-2 text-center">
                    Tổng cộng
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.tongDonVi, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.dangRaSoat, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right text-rose-700">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.dangRaSoatConVanDe, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right text-rose-700">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.dangRaSoatLechUnc, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right text-rose-700">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.dangRaSoatLechC12, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right text-amber-800">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.dangRaSoatChuaTmD11, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right text-amber-800">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.choDuyet, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right text-emerald-800">
                    {formatCurrency(bundle.reviewStatusBySpecialist.totals.daChotKhoa, sep)}
                  </td>
                  <td className="tabular-nums border border-slate-300 p-2 text-right">
                    {bundle.reviewStatusBySpecialist.totals.tyLeHoanThanh}%
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
