import { useEffect, useMemo, useState } from 'react';
import {
  ArchiveRestore,
  Check,
  Download,
  Lock,
  Pencil,
  RefreshCw,
  RotateCcw,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { isSupabaseConfigured } from '@core/db/supabase-client';
import { formatCurrency, parseSmartNumber } from '@core/math/decimal';
import type { ThousandSeparator } from '@core/types';
import { useConfirm } from '@core/ui/ConfirmDialog';
import {
  ImportPreviewModal,
  type ImportPreviewColumn,
} from '@core/ui/ImportPreviewModal';
import { normalizeDotPhatSinh } from '../engine/d11-reconcile';
import {
  downloadStandardTemplate,
  importStandardC12Validated,
  importStandardD11Validated,
  importStandardDaChiThuLaoValidated,
  importStandardDaTrichCsskbdValidated,
  importStandardSlNamTruocValidated,
  type StandardImportValidationResult,
} from '../io/standard-importers';
import { useAppStore } from '../store/app-store';
import type { C12ImportInput, D11RecordInput, PhatSinhInput } from '../types';

type ImportTabKey =
  | 'sl_nam_truoc'
  | 'd11'
  | 'c12'
  | 'da_trich_csskbd'
  | 'da_chi_thu_lao';

type PageTabKey = ImportTabKey | 'dieu_chinh_nam_truoc';

type ImportPreviewState =
  | {
      kind: 'sl_nam_truoc';
      result: StandardImportValidationResult<Map<string, PhatSinhInput[]>>;
    }
  | {
      kind: 'd11';
      result: StandardImportValidationResult<Map<string, D11RecordInput[]>>;
    }
  | {
      kind: 'c12';
      result: StandardImportValidationResult<Map<string, C12ImportInput[]>>;
    }
  | {
      kind: 'da_trich_csskbd';
      result: StandardImportValidationResult<Map<string, number>>;
    }
  | {
      kind: 'da_chi_thu_lao';
      result: StandardImportValidationResult<Map<string, number>>;
    };

const PREVIEW_META: Record<
  ImportTabKey,
  { title: string; subtitle: string; columns: ImportPreviewColumn[] }
> = {
  sl_nam_truoc: {
    title: 'Kiểm tra & Xem trước Import — 2. SL năm trước',
    subtitle: 'Đối chiếu 12 cột (Mã ĐV cũ | Mã ĐV mới | Năm PS | Tháng PS | Đợt PS | Loại PS | Mức đóng | SL | Từ-Đến)',
    columns: [
      { key: 'maDonVi', label: 'Mã ĐV cũ' },
      { key: 'maDonViMoi', label: 'Mã ĐV mới' },
      { key: 'tenDonVi', label: 'Tên đơn vị' },
      { key: 'dotPs', label: 'Đợt PS' },
      { key: 'loaiPs', label: 'Loại PS' },
      { key: 'mucDong', label: 'Mức đóng', align: 'right' },
      { key: 'soLuong', label: 'Số lượng', align: 'right' },
      { key: 'hsd', label: 'Hiệu lực' },
    ],
  },
  d11: {
    title: 'Kiểm tra & Xem trước Import — 3. Đối chiếu D11a-TS',
    subtitle: 'Đối chiếu 4 cột (Mã ĐV cũ | Mã ĐV mới | Mã đợt PS | Thù lao) và rà soát với dữ liệu hiện có',
    columns: [
      { key: 'maDonVi', label: 'Mã ĐV cũ' },
      { key: 'maDonViMoi', label: 'Mã ĐV mới' },
      { key: 'tenDonVi', label: 'Tên đơn vị' },
      { key: 'dotGoc', label: 'Mã đợt PS' },
      { key: 'thuLaoD11', label: 'Thù lao', align: 'right' },
      { key: 'soSanh', label: 'So sánh hiện có' },
    ],
  },
  c12: {
    title: 'Kiểm tra & Xem trước Import — 4. Số dư C12-TS',
    subtitle:
      'Quy ước C12: Tiền cuối kỳ âm = thừa tiền, dương = thiếu tiền (hệ thống tự đổi dấu trước khi đối chiếu)',
    columns: [
      { key: 'maDonVi', label: 'Mã ĐV cũ' },
      { key: 'maDonViMoi', label: 'Mã ĐV mới' },
      { key: 'tenDonVi', label: 'Tên đơn vị' },
      { key: 'thangNam', label: 'Tháng/Năm' },
      { key: 'soTheC12', label: 'Số thẻ', align: 'right' },
      { key: 'tienCuoiKyGoc', label: 'Tiền cuối kỳ (C12)', align: 'right' },
      { key: 'soDuDoiChieu', label: 'Tiền đối chiếu (đổi dấu)', align: 'right' },
    ],
  },
  da_trich_csskbd: {
    title: 'Kiểm tra & Xem trước Import — 5. Đã trích CSSKBĐ',
    subtitle: 'Đối chiếu 3 cột: Mã đơn vị cũ | Mã đơn vị mới | Đã trích CSSKBĐ',
    columns: [
      { key: 'maDonVi', label: 'Mã ĐV cũ' },
      { key: 'maDonViMoi', label: 'Mã ĐV mới' },
      { key: 'tenDonVi', label: 'Tên đơn vị' },
      { key: 'soTien', label: 'Đã trích CSSKBĐ', align: 'right' },
    ],
  },
  da_chi_thu_lao: {
    title: 'Kiểm tra & Xem trước Import — 6. Đã chi thù lao',
    subtitle: 'Đối chiếu 3 cột: Mã đơn vị cũ | Mã đơn vị mới | Đã chi thù lao',
    columns: [
      { key: 'maDonVi', label: 'Mã ĐV cũ' },
      { key: 'maDonViMoi', label: 'Mã ĐV mới' },
      { key: 'tenDonVi', label: 'Tên đơn vị' },
      { key: 'soTien', label: 'Đã chi thù lao', align: 'right' },
    ],
  },
};

function MoneyCellInput({
  value,
  separator,
  disabled,
  onChangeValue,
  className = '',
}: {
  value: number;
  separator: ThousandSeparator;
  disabled?: boolean;
  onChangeValue: (next: number) => void;
  className?: string;
}) {
  const [focused, setFocused] = useState(false);
  const [text, setText] = useState(() => formatCurrency(value, separator));

  useEffect(() => {
    if (!focused) {
      setText(formatCurrency(value, separator));
    }
  }, [value, separator, focused]);

  return (
    <input
      type="text"
      inputMode="numeric"
      disabled={disabled}
      value={focused ? text : formatCurrency(value, separator)}
      onFocus={() => {
        setFocused(true);
        setText(String(value));
      }}
      onChange={(e) => {
        const nextText = e.target.value;
        setText(nextText);
        if (nextText.trim() === '') {
          onChangeValue(0);
          return;
        }
        const parsed = parseSmartNumber(nextText);
        if (!Number.isNaN(parsed)) {
          onChangeValue(Math.round(parsed));
        }
      }}
      onBlur={() => {
        setFocused(false);
        const parsed = parseSmartNumber(text);
        if (!Number.isNaN(parsed)) {
          onChangeValue(Math.round(parsed));
        } else {
          setText(formatCurrency(value, separator));
        }
      }}
      className={className}
    />
  );
}

export function ImportBackupPage() {
  const {
    state,
    currentUser,
    activeKy,
    setActiveKyId,
    activeMucDongs,
    activeDonViKys,
    applyStandardSlNamTruoc,
    syncSlNamTruocFromSourceKy,
    applyStandardD11,
    applyStandardC12,
    applyStandardDaTrichCsskbd,
    applyStandardDaChiThuLao,
    updateUnitManualFields,
    updateUnitSlNamTruoc,
    updateUnitSlNamTruocAdjustment,
    updateUnitD11Records,
    updateUnitC12Imports,
    clearImportTabData,
    restoreFullBackup,
    resetDemoData,
  } = useAppStore();

  const { askConfirm } = useConfirm();
  const isAdmin = currentUser?.role === 'admin';
  const isKyLocked = activeKy.trangThai === 'locked';
  const canAdminEditKy = isAdmin && !isKyLocked;
  const sep = state.settings.thousandSeparator;
  const y1 = activeKy.namHienTai;
  const canImportSlNamTruoc = activeKy.slNamTruocMode === 'import';

  const [activeTab, setActiveTab] = useState<PageTabKey>('sl_nam_truoc');
  const [busy, setBusy] = useState(false);
  const [statusMsg, setStatusMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [search, setSearch] = useState('');
  const [selectedThangKt, setSelectedThangKt] = useState(12);
  const [importPreview, setImportPreview] = useState<ImportPreviewState | null>(null);
  const [d11SaveMode, setD11SaveMode] = useState<'merge' | 'replace_units'>('merge');
  const [onlyAdjustedUnits, setOnlyAdjustedUnits] = useState(false);

  // State sửa dòng riêng cho từng tab (mặc định chỉ đọc, bấm Sửa mới mở chỉnh sửa)
  const [editingSl, setEditingSl] = useState<{
    maDonVi: string;
    idx: number;
    row: PhatSinhInput;
  } | null>(null);
  const [editingD11, setEditingD11] = useState<{
    maDonVi: string;
    idx: number;
    row: D11RecordInput;
  } | null>(null);
  const [editingC12, setEditingC12] = useState<{
    maDonVi: string;
    soTheC12: number;
    soDuCuoiKy: number;
  } | null>(null);
  const [editingCsskbd, setEditingCsskbd] = useState<{
    maDonVi: string;
    csskbdDaChi: number;
  } | null>(null);
  const [editingThuLao, setEditingThuLao] = useState<{
    maDonVi: string;
    thuLaoDaChi: number;
  } | null>(null);
  const [editingSlAdj, setEditingSlAdj] = useState<{
    maDonVi: string;
    dtY1: number;
    nsY1: number;
    lyDo: string;
  } | null>(null);

  const resetAllEditing = () => {
    setEditingSl(null);
    setEditingD11(null);
    setEditingC12(null);
    setEditingCsskbd(null);
    setEditingThuLao(null);
    setEditingSlAdj(null);
  };

  useEffect(() => {
    resetAllEditing();
  }, [activeTab, activeKy.id, selectedThangKt]);

  const activePsTypes = useMemo(
    () => state.phatSinhTypes.filter((t) => t.isActive),
    [state.phatSinhTypes]
  );

  const q = search.trim().toLowerCase();

  const handleStandardFile = async (
    kind: ImportTabKey,
    e: React.ChangeEvent<HTMLInputElement>
  ) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (isKyLocked) {
      setStatusMsg({
        ok: false,
        text: `Kỳ báo cáo năm ${y1} đã khóa số liệu. Hãy mở khóa kỳ trong menu Tham số trước khi import.`,
      });
      e.target.value = '';
      return;
    }
    if (kind === 'sl_nam_truoc' && !canImportSlNamTruoc) {
      setStatusMsg({
        ok: false,
        text: `Năm ${y1} đang cấu hình tự động lấy số liệu năm trước, không được phép import SL năm trước.`,
      });
      e.target.value = '';
      return;
    }
    setBusy(true);
    try {
      const buf = await file.arrayBuffer();
      if (kind === 'sl_nam_truoc') {
        const result = await importStandardSlNamTruocValidated(
          buf,
          state.donVis,
          activeMucDongs,
          sep
        );
        setImportPreview({ kind, result });
      } else if (kind === 'd11') {
        const result = await importStandardD11Validated(
          buf,
          state.donVis,
          sep,
          activeDonViKys
        );
        setD11SaveMode('merge');
        setImportPreview({ kind, result });
      } else if (kind === 'c12') {
        const result = await importStandardC12Validated(buf, state.donVis, y1, sep);
        setImportPreview({ kind, result });
      } else if (kind === 'da_trich_csskbd') {
        const result = await importStandardDaTrichCsskbdValidated(buf, state.donVis, sep);
        setImportPreview({ kind, result });
      } else {
        const result = await importStandardDaChiThuLaoValidated(buf, state.donVis, sep);
        setImportPreview({ kind, result });
      }
    } catch (err) {
      setStatusMsg({ ok: false, text: `Lỗi đọc file import: ${(err as Error).message}` });
    } finally {
      setBusy(false);
      e.target.value = '';
    }
  };

  const handleConfirmImportPreview = () => {
    if (!importPreview) return;
    if (importPreview.kind === 'sl_nam_truoc') {
      const cnt = applyStandardSlNamTruoc(importPreview.result.data);
      setStatusMsg({
        ok: true,
        text: `Đã import ${cnt} dòng SL năm trước vào năm ${y1}.`,
      });
    } else if (importPreview.kind === 'd11') {
      const cnt = applyStandardD11(importPreview.result.data, d11SaveMode);
      const modeText =
        d11SaveMode === 'replace_units' ? 'thay thế theo đơn vị' : 'gộp & cập nhật';
      setStatusMsg({
        ok: true,
        text: `Đã import ${cnt} dòng đối chiếu D11a-TS (${modeText}) vào năm ${y1}.`,
      });
    } else if (importPreview.kind === 'c12') {
      const cnt = applyStandardC12(importPreview.result.data);
      const months = importPreview.result.detectedMonths ?? [];
      if (months.length === 1 && months[0]) {
        setSelectedThangKt(months[0]);
      }
      const monthDesc =
        months.length === 1 ? `Tháng ${months[0]}/${y1}` : `${months.length} tháng của năm ${y1}`;
      setStatusMsg({
        ok: true,
        text: `Đã cập nhật ${cnt} bản ghi số dư C12-TS (${monthDesc}, đã tự đổi dấu Tiền cuối kỳ để đối chiếu).`,
      });
    } else if (importPreview.kind === 'da_trich_csskbd') {
      const cnt = applyStandardDaTrichCsskbd(importPreview.result.data);
      setStatusMsg({
        ok: true,
        text: `Đã cập nhật số đã trích CSSKBĐ cho ${cnt} đơn vị trong năm ${y1}.`,
      });
    } else {
      const cnt = applyStandardDaChiThuLao(importPreview.result.data);
      setStatusMsg({
        ok: true,
        text: `Đã cập nhật số đã chi Thù lao cho ${cnt} đơn vị trong năm ${y1}.`,
      });
    }
    resetAllEditing();
    setImportPreview(null);
  };

  const handleDownloadJsonBackup = () => {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `QLTDAKLAK_Backup_${y1}_${new Date().toISOString().slice(0, 10)}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };

  const handleRestoreJson = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const text = await file.text();
    const res = restoreFullBackup(text);
    setStatusMsg({
      ok: res.ok,
      text: res.ok ? 'Đã khôi phục toàn bộ dữ liệu từ file Backup!' : res.error ?? 'Lỗi khôi phục',
    });
    e.target.value = '';
  };

  const donViMap = useMemo(
    () => new Map(state.donVis.map((d) => [d.maDonVi, d])),
    [state.donVis]
  );

  const filteredUnitsKy = useMemo(() => {
    return activeDonViKys.filter(
      (u) =>
        !q ||
        u.maDonVi.toLowerCase().includes(q) ||
        (donViMap.get(u.maDonVi)?.maDonViMoi ?? '').toLowerCase().includes(q) ||
        u.tenDonVi.toLowerCase().includes(q)
    );
  }, [activeDonViKys, donViMap, q]);

  const flatSlRows = useMemo(() => {
    const rows: Array<{
      maDonVi: string;
      tenDonVi: string;
      unitRows: PhatSinhInput[];
      row: PhatSinhInput;
      idx: number;
    }> = [];
    for (const u of filteredUnitsKy) {
      u.slNamTruoc.forEach((row, idx) => {
        rows.push({ maDonVi: u.maDonVi, tenDonVi: u.tenDonVi, unitRows: u.slNamTruoc, row, idx });
      });
    }
    return rows;
  }, [filteredUnitsKy]);

  const flatD11Rows = useMemo(() => {
    const rows: Array<{
      maDonVi: string;
      tenDonVi: string;
      unitRows: D11RecordInput[];
      row: D11RecordInput;
      idx: number;
    }> = [];
    for (const u of filteredUnitsKy) {
      u.d11Records.forEach((row, idx) => {
        rows.push({ maDonVi: u.maDonVi, tenDonVi: u.tenDonVi, unitRows: u.d11Records, row, idx });
      });
    }
    return rows;
  }, [filteredUnitsKy]);

  const tabsMeta: Array<{
    key: PageTabKey;
    label: string;
    desc: string;
  }> = [
    {
      key: 'sl_nam_truoc',
      label: '1. SL năm trước',
      desc: `Số liệu phát sinh năm trước chuyển sang còn hạn sử dụng trong năm ${y1}.`,
    },
    {
      key: 'd11',
      label: '2. Đối chiếu D11a-TS',
      desc: `Dữ liệu thù lao theo từng đợt phát sinh từ mẫu D11a-TS năm ${y1}.`,
    },
    {
      key: 'c12',
      label: '3. Số dư C12-TS',
      desc: `Số thẻ và số dư cuối kỳ C12-TS theo tháng kiểm tra của từng đơn vị trong năm ${y1}.`,
    },
    {
      key: 'da_trich_csskbd',
      label: '4. Đã trích CSSKBĐ',
      desc: `Số tiền kinh phí CSSKBĐ đã trích/chi của từng đơn vị trong năm ${y1}.`,
    },
    {
      key: 'da_chi_thu_lao',
      label: '5. Đã chi Thù lao',
      desc: `Số tiền thù lao đã chi trả cho từng đơn vị trong năm ${y1}.`,
    },
    {
      key: 'dieu_chinh_nam_truoc',
      label: '6. Điều chỉnh SL năm trước',
      desc: `Điều chỉnh (+/-) Số thu HSSV và NSNN năm ${y1 - 1} thu cho HSD năm ${y1} (chỉ Admin nhập; căn cứ trích CSSKBĐ tính theo tỷ lệ số tháng đủ ĐK / 12).`,
    },
  ];

  const currentTabMeta = tabsMeta.find((t) => t.key === activeTab) ?? tabsMeta[0]!;
  const isDirectEntryTab = activeTab === 'dieu_chinh_nam_truoc';
  const isCurrentTabImportBlocked = activeTab === 'sl_nam_truoc' && !canImportSlNamTruoc;
  const sourceKy = activeKy.sourceKyId
    ? state.kyBaoCaos.find((k) => k.id === activeKy.sourceKyId)
    : undefined;

  return (
    <div className="space-y-5">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <h2 className="text-lg font-bold text-slate-900">
            Trung tâm Import Dữ liệu &amp; Sao lưu Hệ thống
          </h2>
          <p className="text-xs text-slate-500">
            {isAdmin
              ? `Đang làm việc tại năm ${y1}. Admin thực hiện import Excel hàng loạt và có thể bấm Sửa từng dòng đã có sẵn.`
              : 'Chế độ Chỉ xem (chỉ Admin mới được import dữ liệu hàng loạt và chỉnh sửa).'}
          </p>
        </div>
      </div>

      {statusMsg && (
        <div
          className={`rounded-xl border px-4 py-2.5 text-xs font-semibold ${
            statusMsg.ok
              ? 'border-sky-200 bg-sky-50 text-sky-900'
              : 'border-rose-200 bg-rose-50 text-rose-800'
          }`}
        >
          {statusMsg.text}
        </div>
      )}

      {/* Thanh 5 Tab chức năng */}
      <div className="flex flex-wrap gap-1.5 rounded-xl border border-sky-200 bg-sky-50 px-2 py-1.5">
        {tabsMeta.map((t) => (
          <button
            key={t.key}
            type="button"
            onClick={() => setActiveTab(t.key)}
            className={`rounded-lg px-3.5 py-2 text-xs font-bold transition ${
              activeTab === t.key
                ? 'bg-sky-700 text-white shadow-sm'
                : 'text-sky-900 hover:bg-sky-100'
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {isKyLocked && (
        <div className="flex items-center gap-2 rounded-xl border border-rose-300 bg-rose-50 px-4 py-2.5 text-xs font-semibold text-rose-800">
          <Lock className="h-4 w-4 shrink-0" />
          <span>
            Kỳ báo cáo năm {y1} đã bị khóa số liệu — không thể Import, Tải lại, Sửa dòng hoặc Xóa toàn bộ. Hãy vào menu <strong>Tham số</strong> để Mở khóa kỳ trước.
          </span>
        </div>
      )}

      {/* Khu vực nội dung từng Tab */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        {/* Header thao tác chung của Tab */}
        <div className="mb-4 flex flex-wrap items-center justify-between gap-3 border-b border-slate-100 pb-3">
          <div>
            <h3 className="text-sm font-bold text-slate-900">{currentTabMeta.label}</h3>
            <p className="mt-0.5 text-xs text-slate-500">{currentTabMeta.desc}</p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <div className="flex items-center gap-1.5 rounded-lg border border-sky-200 bg-sky-50/70 px-2.5 py-1 text-xs">
              <span className="font-semibold text-sky-900">Kỳ báo cáo:</span>
              <select
                value={activeKy.id}
                onChange={(e) => setActiveKyId(e.target.value)}
                className="rounded border border-sky-300 bg-white px-2 py-0.5 font-bold text-sky-900 focus:border-sky-600 focus:outline-none"
              >
                {state.kyBaoCaos.map((k) => (
                  <option key={k.id} value={k.id}>
                    Kỳ báo cáo năm {k.namHienTai}
                  </option>
                ))}
              </select>
            </div>

            <div className="relative">
              <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Tìm mã ĐV cũ, mã mới, tên đơn vị..."
                className="w-52 rounded-lg border border-slate-300 py-1.5 pl-8 pr-3 text-xs focus:border-sky-600 focus:outline-none"
              />
            </div>

            {!isDirectEntryTab && !isCurrentTabImportBlocked && (
              <button
                type="button"
                onClick={() => void downloadStandardTemplate(activeTab as ImportTabKey)}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                <Download className="h-3.5 w-3.5" /> Tải file mẫu
              </button>
            )}

            {canAdminEditKy &&
              !isDirectEntryTab &&
              (isCurrentTabImportBlocked ? (
                <button
                  type="button"
                  onClick={() =>
                    askConfirm(
                      {
                        title: 'Tải dữ liệu từ kỳ báo cáo năm trước',
                        message: `Hệ thống sẽ tải lại toàn bộ số liệu còn hạn sử dụng từ ${
                          sourceKy ? `Kỳ báo cáo năm ${sourceKy.namHienTai}` : 'kỳ báo cáo năm trước'
                        } sang bảng SL năm trước của năm ${y1} (thay thế dữ liệu SL năm trước hiện có của năm ${y1}). Bạn có chắc chắn muốn tiếp tục?`,
                        confirmText: 'Tải dữ liệu',
                      },
                      () => {
                        const res = syncSlNamTruocFromSourceKy(activeKy.id);
                        setStatusMsg(
                          res.ok
                            ? {
                                ok: true,
                                text: `Đã tải ${res.rowCount ?? 0} dòng SL năm trước (${res.unitCount ?? 0} đơn vị) từ ${
                                  sourceKy ? `Kỳ báo cáo năm ${sourceKy.namHienTai}` : 'kỳ báo cáo năm trước'
                                } vào năm ${y1}.`,
                              }
                            : { ok: false, text: res.error ?? 'Không thể tải dữ liệu năm trước.' }
                        );
                        resetAllEditing();
                      }
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-teal-800"
                >
                  <RefreshCw className="h-3.5 w-3.5" /> Tải dữ liệu từ báo cáo năm trước
                </button>
              ) : (
                <label className="inline-flex cursor-pointer items-center gap-1 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800">
                  <Upload className="h-3.5 w-3.5" /> {busy ? 'Đang xử lý...' : 'Import Excel'}
                  <input
                    type="file"
                    accept=".xlsx,.xls"
                    disabled={busy}
                    onChange={(e) => void handleStandardFile(activeTab as ImportTabKey, e)}
                    className="hidden"
                  />
                </label>
              ))}

            {canAdminEditKy && (
              <button
                type="button"
                onClick={() => {
                  const tabScopeLabel =
                    activeTab === 'c12'
                      ? `Số dư C12-TS (Tháng ${selectedThangKt}/${y1})`
                      : currentTabMeta.label;
                  askConfirm(
                    {
                      title: 'Xóa toàn bộ dữ liệu',
                      message: `Bạn có chắc chắn muốn xóa toàn bộ dữ liệu của mục "${tabScopeLabel}" trong Kỳ báo cáo năm ${y1} để import/tải lại từ đầu?`,
                      confirmText: 'Xóa toàn bộ',
                    },
                    () => {
                      clearImportTabData(
                        activeTab,
                        activeTab === 'c12' ? { thangKt: selectedThangKt } : undefined
                      );
                      resetAllEditing();
                      setStatusMsg({
                        ok: true,
                        text: `Đã xóa toàn bộ dữ liệu "${tabScopeLabel}" trong Kỳ báo cáo năm ${y1}.`,
                      });
                    }
                  );
                }}
                className="inline-flex items-center gap-1 rounded-lg border border-rose-300 bg-rose-50 px-3 py-1.5 text-xs font-semibold text-rose-700 hover:bg-rose-100"
              >
                <Trash2 className="h-3.5 w-3.5" /> Xóa toàn bộ
              </button>
            )}
          </div>
        </div>

        {/* TAB 1: SL NĂM TRƯỚC */}
        {activeTab === 'sl_nam_truoc' && (
          <div className="space-y-3">
            {!canImportSlNamTruoc && (
              <div className="rounded-lg border border-amber-300 bg-amber-50 px-4 py-2.5 text-xs font-medium text-amber-900">
                Năm <strong>{y1}</strong> đang được cấu hình nguồn dữ liệu năm trước là{' '}
                <strong>
                  “Lấy từ{' '}
                  {sourceKy ? `Kỳ báo cáo năm ${sourceKy.namHienTai}` : 'kỳ báo cáo năm trước'}”
                </strong>{' '}
                trong menu Tham số. Bấm nút{' '}
                <strong>“Tải dữ liệu từ báo cáo năm trước”</strong> ở góc trên bên phải để chủ động tải hoặc cập nhật lại số liệu mỗi khi báo cáo năm trước có thay đổi.
              </div>
            )}

            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                    <th className="p-2">Mã ĐV cũ</th>
                    <th className="p-2">Mã ĐV mới</th>
                    <th className="p-2">Tên đơn vị</th>
                    <th className="p-2">Năm / Tháng / Đợt PS</th>
                    <th className="p-2">Loại PS</th>
                    <th className="p-2">Mức đóng</th>
                    <th className="p-2 text-right">Số lượng</th>
                    <th className="p-2">Từ tháng / năm</th>
                    <th className="p-2">Đến tháng / năm</th>
                    {canAdminEditKy && canImportSlNamTruoc && (
                      <th className="p-2 text-right">Thao tác</th>
                    )}
                  </tr>
                </thead>
                <tbody>
                  {flatSlRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={canAdminEditKy && canImportSlNamTruoc ? 10 : 9}
                        className="p-6 text-center text-slate-400"
                      >
                        Chưa có dòng dữ liệu SL năm trước nào trong năm {y1}.
                      </td>
                    </tr>
                  ) : (
                    flatSlRows.map(({ maDonVi, tenDonVi, unitRows, row, idx }) => {
                      const canEditSl = canAdminEditKy && canImportSlNamTruoc;
                      const isEditing =
                        editingSl?.maDonVi === maDonVi && editingSl.idx === idx;
                      const draft = isEditing ? editingSl.row : row;
                      const mdObj = activeMucDongs.find((m) => m.id === row.mucDongId);
                      return (
                        <tr key={row.id} className="border-b border-slate-100 hover:bg-slate-50/60">
                          <td className="p-2 font-mono font-bold text-sky-800">{maDonVi}</td>
                          <td className="p-2 font-mono text-teal-700">
                            {donViMap.get(maDonVi)?.maDonViMoi || '—'}
                          </td>
                          <td className="max-w-[180px] truncate p-2 text-slate-700" title={tenDonVi}>
                            {tenDonVi}
                          </td>
                          <td className="p-2">
                            {isEditing ? (
                              <div className="flex gap-1">
                                <input
                                  type="number"
                                  value={draft.namPs}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, namPs: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-14 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                                <input
                                  type="number"
                                  value={draft.thangPs}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, thangPs: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-10 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                                <input
                                  type="number"
                                  value={draft.dotPs}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, dotPs: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-10 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                              </div>
                            ) : (
                              <span className="font-mono">
                                {row.namPs}.{row.thangPs}.{row.dotPs}
                              </span>
                            )}
                          </td>
                          <td className="p-2">
                            {isEditing ? (
                              <select
                                value={draft.loaiPs}
                                onChange={(e) =>
                                  setEditingSl((cur) =>
                                    cur ? { ...cur, row: { ...cur.row, loaiPs: e.target.value } } : null
                                  )
                                }
                                className="rounded border border-sky-400 px-1.5 py-0.5"
                              >
                                {activePsTypes.map((opt) => (
                                  <option key={opt.id} value={opt.tenLoai}>
                                    {opt.tenLoai}
                                  </option>
                                ))}
                                {!activePsTypes.some((t) => t.tenLoai === draft.loaiPs) && (
                                  <option value={draft.loaiPs}>{draft.loaiPs}</option>
                                )}
                              </select>
                            ) : (
                              row.loaiPs
                            )}
                          </td>
                          <td className="p-2">
                            {isEditing ? (
                              <select
                                value={draft.mucDongId}
                                onChange={(e) =>
                                  setEditingSl((cur) =>
                                    cur ? { ...cur, row: { ...cur.row, mucDongId: e.target.value } } : null
                                  )
                                }
                                className="rounded border border-sky-400 px-1.5 py-0.5"
                              >
                                {activeMucDongs.map((m) => (
                                  <option key={m.id} value={m.id}>
                                    {formatCurrency(m.donGiaDt, sep)} ({Math.round(m.tyLeDt * 100)}%)
                                  </option>
                                ))}
                              </select>
                            ) : (
                              <span>
                                {mdObj
                                  ? `${formatCurrency(mdObj.donGiaDt, sep)} (${Math.round(mdObj.tyLeDt * 100)}%)`
                                  : row.mucDongId}
                              </span>
                            )}
                          </td>
                          <td className="tabular-nums p-2 text-right font-semibold">
                            {isEditing ? (
                              <input
                                type="number"
                                value={draft.soLuong}
                                onChange={(e) =>
                                  setEditingSl((cur) =>
                                    cur ? { ...cur, row: { ...cur.row, soLuong: Number(e.target.value) } } : null
                                  )
                                }
                                className="tabular-nums w-16 rounded border border-sky-400 px-1.5 py-0.5 text-right font-semibold"
                              />
                            ) : (
                              formatCurrency(row.soLuong, sep)
                            )}
                          </td>
                          <td className="p-2">
                            {isEditing ? (
                              <div className="flex gap-1">
                                <input
                                  type="number"
                                  value={draft.tuThang}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, tuThang: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-10 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                                <input
                                  type="number"
                                  value={draft.tuNam}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, tuNam: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-14 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                              </div>
                            ) : (
                              `${row.tuThang}/${row.tuNam}`
                            )}
                          </td>
                          <td className="p-2">
                            {isEditing ? (
                              <div className="flex gap-1">
                                <input
                                  type="number"
                                  value={draft.denThang}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, denThang: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-10 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                                <input
                                  type="number"
                                  value={draft.denNam}
                                  onChange={(e) =>
                                    setEditingSl((cur) =>
                                      cur ? { ...cur, row: { ...cur.row, denNam: Number(e.target.value) } } : null
                                    )
                                  }
                                  className="w-14 rounded border border-sky-400 px-1 py-0.5 text-center"
                                />
                              </div>
                            ) : (
                              `${row.denThang}/${row.denNam}`
                            )}
                          </td>
                          {canEditSl && (
                            <td className="p-2 text-right">
                              {isEditing ? (
                                <div className="inline-flex items-center gap-1">
                                  <button
                                    type="button"
                                    onClick={() => {
                                      const next = unitRows.map((x, i) =>
                                        i === idx ? editingSl.row : x
                                      );
                                      updateUnitSlNamTruoc(maDonVi, next);
                                      setEditingSl(null);
                                      setStatusMsg({
                                        ok: true,
                                        text: `Đã cập nhật dòng SL năm trước của đơn vị ${maDonVi}.`,
                                      });
                                    }}
                                    className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                  >
                                    <Check className="h-3 w-3" /> Lưu
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => setEditingSl(null)}
                                    className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                  >
                                    <X className="h-3 w-3" /> Hủy
                                  </button>
                                </div>
                              ) : (
                                <button
                                  type="button"
                                  onClick={() =>
                                    setEditingSl({ maDonVi, idx, row: { ...row } })
                                  }
                                  className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                >
                                  <Pencil className="h-3 w-3" /> Sửa
                                </button>
                              )}
                            </td>
                          )}
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* TAB 2: ĐỐI CHIẾU D11a-TS */}
        {activeTab === 'd11' && (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="p-2">Mã ĐV cũ</th>
                  <th className="p-2">Mã ĐV mới</th>
                  <th className="p-2">Tên đơn vị</th>
                  <th className="p-2">Đợt phát sinh (YYYY.MM.NNNNNN)</th>
                  <th className="p-2 text-right">Thù lao D11a-TS</th>
                  {canAdminEditKy && <th className="p-2 text-right">Thao tác</th>}
                </tr>
              </thead>
              <tbody>
                {flatD11Rows.length === 0 ? (
                  <tr>
                    <td colSpan={canAdminEditKy ? 6 : 5} className="p-6 text-center text-slate-400">
                      Chưa có dòng dữ liệu D11a-TS nào trong năm {y1}.
                    </td>
                  </tr>
                ) : (
                  flatD11Rows.map(({ maDonVi, tenDonVi, unitRows, row, idx }) => {
                    const isEditing =
                      editingD11?.maDonVi === maDonVi && editingD11.idx === idx;
                    const draft = isEditing ? editingD11.row : row;
                    return (
                      <tr key={row.id} className="border-b border-slate-100 hover:bg-slate-50/60">
                        <td className="p-2 font-mono font-bold text-sky-800">{maDonVi}</td>
                        <td className="p-2 font-mono text-teal-700">
                          {donViMap.get(maDonVi)?.maDonViMoi || '—'}
                        </td>
                        <td className="max-w-[180px] truncate p-2 text-slate-700" title={tenDonVi}>
                          {tenDonVi}
                        </td>
                        <td className="p-2 font-mono">
                          {isEditing ? (
                            <input
                              type="text"
                              value={draft.dotGoc}
                              onChange={(e) => {
                                const dotGoc = e.target.value;
                                try {
                                  const parsed = normalizeDotPhatSinh(dotGoc);
                                  setEditingD11((cur) =>
                                    cur
                                      ? {
                                          ...cur,
                                          row: {
                                            ...cur.row,
                                            dotGoc,
                                            namPs: parsed.namPs,
                                            thangPs: parsed.thangPs,
                                            dotPs: parsed.dotPs,
                                          },
                                        }
                                      : null
                                  );
                                } catch {
                                  setEditingD11((cur) =>
                                    cur ? { ...cur, row: { ...cur.row, dotGoc } } : null
                                  );
                                }
                              }}
                              className="w-36 rounded border border-sky-400 px-2 py-0.5 font-mono"
                            />
                          ) : (
                            row.dotGoc
                          )}
                        </td>
                        <td className="tabular-nums p-2 text-right font-semibold">
                          {isEditing ? (
                            <MoneyCellInput
                              value={draft.thuLaoD11}
                              separator={sep}
                              onChangeValue={(val) =>
                                setEditingD11((cur) =>
                                  cur ? { ...cur, row: { ...cur.row, thuLaoD11: val } } : null
                                )
                              }
                              className="tabular-nums w-32 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                            />
                          ) : (
                            formatCurrency(row.thuLaoD11, sep)
                          )}
                        </td>
                        {canAdminEditKy && (
                          <td className="p-2 text-right">
                            {isEditing ? (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={() => {
                                    const next = unitRows.map((x, i) =>
                                      i === idx ? editingD11.row : x
                                    );
                                    updateUnitD11Records(maDonVi, next);
                                    setEditingD11(null);
                                    setStatusMsg({
                                      ok: true,
                                      text: `Đã cập nhật dòng D11a-TS của đơn vị ${maDonVi}.`,
                                    });
                                  }}
                                  className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                >
                                  <Check className="h-3 w-3" /> Lưu
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingD11(null)}
                                  className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                >
                                  <X className="h-3 w-3" /> Hủy
                                </button>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() =>
                                  setEditingD11({ maDonVi, idx, row: { ...row } })
                                }
                                className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                              >
                                <Pencil className="h-3 w-3" /> Sửa
                              </button>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        )}

        {/* TAB 3: SỐ DƯ C12-TS */}
        {activeTab === 'c12' && (
          <div className="space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-2">
                <label className="font-bold text-slate-700">Tháng kiểm tra (xem, sửa &amp; import):</label>
                <select
                  value={selectedThangKt}
                  onChange={(e) => setSelectedThangKt(Number(e.target.value))}
                  className="rounded-lg border border-slate-300 bg-white px-2.5 py-1 font-semibold"
                >
                  {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                    <option key={m} value={m}>
                      Tháng {m}/{y1}
                    </option>
                  ))}
                </select>
              </div>
              <span className="text-[11px] text-slate-500">
                Quy ước import C12: Tiền cuối kỳ âm = thừa tiền, dương = thiếu tiền (tự đổi dấu trước khi đối chiếu).
              </span>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                    <th className="p-2">STT</th>
                    <th className="p-2">Mã ĐV cũ</th>
                    <th className="p-2">Mã ĐV mới</th>
                    <th className="p-2">Tên đơn vị</th>
                    <th className="p-2 text-center">Tháng KT</th>
                    <th className="p-2 text-right">Số thẻ C12-TS</th>
                    <th className="p-2 text-right">Số dư cuối kỳ C12-TS</th>
                    {canAdminEditKy && <th className="p-2 text-right">Thao tác</th>}
                  </tr>
                </thead>
                <tbody>
                  {filteredUnitsKy.map((u, idx) => {
                    const rec = u.c12Imports.find((c) => c.thangKt === selectedThangKt);
                    const isEditing = editingC12?.maDonVi === u.maDonVi;
                    const saveC12 = () => {
                      if (!editingC12) return;
                      const nextRow = {
                        thangKt: selectedThangKt,
                        soTheC12: editingC12.soTheC12,
                        soDuCuoiKy: editingC12.soDuCuoiKy,
                      };
                      const exists = u.c12Imports.some((c) => c.thangKt === selectedThangKt);
                      const nextRows = exists
                        ? u.c12Imports.map((c) => (c.thangKt === selectedThangKt ? nextRow : c))
                        : [...u.c12Imports, nextRow];
                      updateUnitC12Imports(u.maDonVi, nextRows);
                      setEditingC12(null);
                      setStatusMsg({
                        ok: true,
                        text: `Đã lưu số dư C12-TS tháng ${selectedThangKt}/${y1} cho đơn vị ${u.maDonVi}.`,
                      });
                    };

                    return (
                      <tr key={u.maDonVi} className="border-b border-slate-100 hover:bg-slate-50/60">
                        <td className="p-2 text-slate-500">{idx + 1}</td>
                        <td className="p-2 font-mono font-bold text-sky-800">{u.maDonVi}</td>
                        <td className="p-2 font-mono text-teal-700">
                          {donViMap.get(u.maDonVi)?.maDonViMoi || '—'}
                        </td>
                        <td className="p-2 font-medium text-slate-900">{u.tenDonVi}</td>
                        <td className="p-2 text-center font-mono">
                          T{selectedThangKt}/{y1}
                        </td>
                        <td className="tabular-nums p-2 text-right font-semibold">
                          {isEditing ? (
                            <MoneyCellInput
                              value={editingC12.soTheC12}
                              separator={sep}
                              onChangeValue={(val) =>
                                setEditingC12((cur) => (cur ? { ...cur, soTheC12: val } : null))
                              }
                              className="tabular-nums w-28 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                            />
                          ) : rec?.soTheC12 !== null && rec?.soTheC12 !== undefined ? (
                            formatCurrency(rec.soTheC12, sep)
                          ) : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>
                        <td className="tabular-nums p-2 text-right font-semibold">
                          {isEditing ? (
                            <MoneyCellInput
                              value={editingC12.soDuCuoiKy}
                              separator={sep}
                              onChangeValue={(val) =>
                                setEditingC12((cur) => (cur ? { ...cur, soDuCuoiKy: val } : null))
                              }
                              className="tabular-nums w-40 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                            />
                          ) : rec ? (
                            formatCurrency(rec.soDuCuoiKy, sep)
                          ) : (
                            <span className="text-slate-400">Chưa import</span>
                          )}
                        </td>
                        {canAdminEditKy && (
                          <td className="p-2 text-right">
                            {isEditing ? (
                              <div className="inline-flex items-center gap-1">
                                <button
                                  type="button"
                                  onClick={saveC12}
                                  className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                >
                                  <Check className="h-3 w-3" /> Lưu
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingC12(null)}
                                  className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                >
                                  <X className="h-3 w-3" /> Hủy
                                </button>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() =>
                                  setEditingC12({
                                    maDonVi: u.maDonVi,
                                    soTheC12: rec?.soTheC12 ?? 0,
                                    soDuCuoiKy: rec?.soDuCuoiKy ?? 0,
                                  })
                                }
                                className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                              >
                                <Pencil className="h-3 w-3" /> Sửa
                              </button>
                            )}
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* TAB 4: ĐÃ TRÍCH CSSKBĐ */}
        {activeTab === 'da_trich_csskbd' && (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="p-2">STT</th>
                  <th className="p-2">Mã ĐV cũ</th>
                  <th className="p-2">Mã ĐV mới</th>
                  <th className="p-2">Tên đơn vị</th>
                  <th className="p-2 text-right">CSSKBĐ đã trích</th>
                  {canAdminEditKy && <th className="p-2 text-right">Thao tác</th>}
                </tr>
              </thead>
              <tbody>
                {filteredUnitsKy.map((u, idx) => {
                  const isEditing = editingCsskbd?.maDonVi === u.maDonVi;
                  return (
                    <tr key={u.maDonVi} className="border-b border-slate-100 hover:bg-slate-50/60">
                      <td className="p-2 text-slate-500">{idx + 1}</td>
                      <td className="p-2 font-mono font-bold text-sky-800">{u.maDonVi}</td>
                      <td className="p-2 font-mono text-teal-700">
                        {donViMap.get(u.maDonVi)?.maDonViMoi || '—'}
                      </td>
                      <td className="p-2 font-medium text-slate-900">{u.tenDonVi}</td>
                      <td className="tabular-nums p-2 text-right font-semibold text-slate-900">
                        {isEditing ? (
                          <MoneyCellInput
                            value={editingCsskbd.csskbdDaChi}
                            separator={sep}
                            onChangeValue={(val) =>
                              setEditingCsskbd((cur) => (cur ? { ...cur, csskbdDaChi: val } : null))
                            }
                            className="tabular-nums w-40 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                          />
                        ) : (
                          formatCurrency(u.csskbdDaChi, sep)
                        )}
                      </td>
                      {canAdminEditKy && (
                        <td className="p-2 text-right">
                          {isEditing ? (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  updateUnitManualFields(u.maDonVi, {
                                    csskbdDaChi: editingCsskbd.csskbdDaChi,
                                  });
                                  setEditingCsskbd(null);
                                  setStatusMsg({
                                    ok: true,
                                    text: `Đã cập nhật CSSKBĐ đã trích cho đơn vị ${u.maDonVi}.`,
                                  });
                                }}
                                className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                              >
                                <Check className="h-3 w-3" /> Lưu
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingCsskbd(null)}
                                className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                              >
                                <X className="h-3 w-3" /> Hủy
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() =>
                                setEditingCsskbd({
                                  maDonVi: u.maDonVi,
                                  csskbdDaChi: u.csskbdDaChi,
                                })
                              }
                              className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                            >
                              <Pencil className="h-3 w-3" /> Sửa
                            </button>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        {/* TAB 5: ĐÃ CHI THÙ LAO */}
        {activeTab === 'da_chi_thu_lao' && (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="p-2">STT</th>
                  <th className="p-2">Mã ĐV cũ</th>
                  <th className="p-2">Mã ĐV mới</th>
                  <th className="p-2">Tên đơn vị</th>
                  <th className="p-2 text-right">Thù lao đã chi</th>
                  {canAdminEditKy && <th className="p-2 text-right">Thao tác</th>}
                </tr>
              </thead>
              <tbody>
                {filteredUnitsKy.map((u, idx) => {
                  const isEditing = editingThuLao?.maDonVi === u.maDonVi;
                  return (
                    <tr key={u.maDonVi} className="border-b border-slate-100 hover:bg-slate-50/60">
                      <td className="p-2 text-slate-500">{idx + 1}</td>
                      <td className="p-2 font-mono font-bold text-sky-800">{u.maDonVi}</td>
                      <td className="p-2 font-mono text-teal-700">
                        {donViMap.get(u.maDonVi)?.maDonViMoi || '—'}
                      </td>
                      <td className="p-2 font-medium text-slate-900">{u.tenDonVi}</td>
                      <td className="tabular-nums p-2 text-right font-semibold text-slate-900">
                        {isEditing ? (
                          <MoneyCellInput
                            value={editingThuLao.thuLaoDaChi}
                            separator={sep}
                            onChangeValue={(val) =>
                              setEditingThuLao((cur) => (cur ? { ...cur, thuLaoDaChi: val } : null))
                            }
                            className="tabular-nums w-40 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                          />
                        ) : (
                          formatCurrency(u.thuLaoDaChi, sep)
                        )}
                      </td>
                      {canAdminEditKy && (
                        <td className="p-2 text-right">
                          {isEditing ? (
                            <div className="inline-flex items-center gap-1">
                              <button
                                type="button"
                                onClick={() => {
                                  updateUnitManualFields(u.maDonVi, {
                                    thuLaoDaChi: editingThuLao.thuLaoDaChi,
                                  });
                                  setEditingThuLao(null);
                                  setStatusMsg({
                                    ok: true,
                                    text: `Đã cập nhật Thù lao đã chi cho đơn vị ${u.maDonVi}.`,
                                  });
                                }}
                                className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                              >
                                <Check className="h-3 w-3" /> Lưu
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingThuLao(null)}
                                className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                              >
                                <X className="h-3 w-3" /> Hủy
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() =>
                                setEditingThuLao({
                                  maDonVi: u.maDonVi,
                                  thuLaoDaChi: u.thuLaoDaChi,
                                })
                              }
                              className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                            >
                              <Pencil className="h-3 w-3" /> Sửa
                            </button>
                          )}
                        </td>
                      )}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
        {/* TAB 6: ĐIỀU CHỈNH SỐ LIỆU NĂM TRƯỚC (CHỈ ADMIN NHẬP) */}
        {activeTab === 'dieu_chinh_nam_truoc' && (() => {
          const adjUnits = onlyAdjustedUnits
            ? filteredUnitsKy.filter(
                (u) =>
                  (u.slNamTruocDieuChinhDtY1 ?? 0) !== 0 ||
                  (u.slNamTruocDieuChinhNsY1 ?? 0) !== 0
              )
            : filteredUnitsKy;
          const totalAdjUnits = activeDonViKys.filter(
            (u) =>
              (u.slNamTruocDieuChinhDtY1 ?? 0) !== 0 ||
              (u.slNamTruocDieuChinhNsY1 ?? 0) !== 0
          ).length;
          const totalAdjDt = activeDonViKys.reduce(
            (sum, u) => sum + (u.slNamTruocDieuChinhDtY1 ?? 0),
            0
          );
          const totalAdjNs = activeDonViKys.reduce(
            (sum, u) => sum + (u.slNamTruocDieuChinhNsY1 ?? 0),
            0
          );
          return (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-sky-200 bg-sky-50/70 px-3.5 py-2.5 text-xs text-sky-950">
                <div className="flex flex-wrap items-center gap-3">
                  <span>
                    Đơn vị có điều chỉnh: <strong>{totalAdjUnits}</strong>
                  </span>
                  <span>
                    Tổng ĐC Số thu năm {y1 - 1}:{' '}
                    <strong className="tabular-nums">{formatCurrency(totalAdjDt, sep)}</strong>
                  </span>
                  <span>
                    Tổng ĐC NSNN năm {y1 - 1}:{' '}
                    <strong className="tabular-nums">{formatCurrency(totalAdjNs, sep)}</strong>
                  </span>
                  <span className="text-[11px] text-sky-800">
                    (Khi tính CSSKBĐ, khoản điều chỉnh được nhân tỷ lệ số tháng đủ ĐK / 12 và không làm thay đổi số thẻ C12-TS)
                  </span>
                </div>
                <label className="inline-flex cursor-pointer items-center gap-1.5 font-semibold text-slate-700">
                  <input
                    type="checkbox"
                    checked={onlyAdjustedUnits}
                    onChange={(e) => setOnlyAdjustedUnits(e.target.checked)}
                  />
                  <span>Chỉ hiện đơn vị có điều chỉnh</span>
                </label>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="p-2">STT</th>
                      <th className="p-2">Mã ĐV cũ</th>
                      <th className="p-2">Mã ĐV mới</th>
                      <th className="p-2">Tên đơn vị</th>
                      <th className="p-2 text-right">ĐC Số thu {y1 - 1} (+/-)</th>
                      <th className="p-2 text-right">ĐC NSNN {y1 - 1} (+/-)</th>
                      <th className="p-2 text-right">Tổng ĐC</th>
                      <th className="p-2">Lý do điều chỉnh</th>
                      {canAdminEditKy && <th className="p-2 text-right">Thao tác</th>}
                    </tr>
                  </thead>
                  <tbody>
                    {adjUnits.length === 0 ? (
                      <tr>
                        <td
                          colSpan={canAdminEditKy ? 9 : 8}
                          className="p-6 text-center text-slate-400"
                        >
                          Không có đơn vị phù hợp.
                        </td>
                      </tr>
                    ) : (
                      adjUnits.map((u, idx) => {
                        const isEditing = editingSlAdj?.maDonVi === u.maDonVi;
                        const dtVal = u.slNamTruocDieuChinhDtY1 ?? 0;
                        const nsVal = u.slNamTruocDieuChinhNsY1 ?? 0;
                        const totalVal = isEditing
                          ? editingSlAdj.dtY1 + editingSlAdj.nsY1
                          : dtVal + nsVal;
                        return (
                          <tr
                            key={u.maDonVi}
                            className={`border-b border-slate-100 hover:bg-slate-50/60 ${
                              dtVal !== 0 || nsVal !== 0 ? 'bg-amber-50/30' : ''
                            }`}
                          >
                            <td className="p-2 text-slate-500">{idx + 1}</td>
                            <td className="p-2 font-mono font-bold text-sky-800">{u.maDonVi}</td>
                            <td className="p-2 font-mono text-teal-700">
                              {donViMap.get(u.maDonVi)?.maDonViMoi || '—'}
                            </td>
                            <td className="p-2 font-medium text-slate-900">{u.tenDonVi}</td>
                            <td className="tabular-nums p-2 text-right font-semibold text-slate-900">
                              {isEditing ? (
                                <MoneyCellInput
                                  value={editingSlAdj.dtY1}
                                  separator={sep}
                                  onChangeValue={(val) =>
                                    setEditingSlAdj((cur) => (cur ? { ...cur, dtY1: val } : null))
                                  }
                                  className="tabular-nums w-32 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                                />
                              ) : (
                                formatCurrency(dtVal, sep)
                              )}
                            </td>
                            <td className="tabular-nums p-2 text-right font-semibold text-slate-900">
                              {isEditing ? (
                                <MoneyCellInput
                                  value={editingSlAdj.nsY1}
                                  separator={sep}
                                  onChangeValue={(val) =>
                                    setEditingSlAdj((cur) => (cur ? { ...cur, nsY1: val } : null))
                                  }
                                  className="tabular-nums w-32 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                                />
                              ) : (
                                formatCurrency(nsVal, sep)
                              )}
                            </td>
                            <td className="tabular-nums p-2 text-right font-bold text-sky-900">
                              {formatCurrency(totalVal, sep)}
                            </td>
                            <td className="p-2 text-slate-700">
                              {isEditing ? (
                                <input
                                  type="text"
                                  value={editingSlAdj.lyDo}
                                  placeholder="Bắt buộc nhập lý do nếu ĐC ≠ 0"
                                  onChange={(e) =>
                                    setEditingSlAdj((cur) =>
                                      cur ? { ...cur, lyDo: e.target.value } : null
                                    )
                                  }
                                  className="w-56 rounded border border-sky-400 px-2 py-0.5 text-xs"
                                />
                              ) : (
                                u.slNamTruocDieuChinhLyDo || '—'
                              )}
                            </td>
                            {canAdminEditKy && (
                              <td className="p-2 text-right">
                                {isEditing ? (
                                  <div className="inline-flex items-center gap-1">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        if (
                                          (editingSlAdj.dtY1 !== 0 || editingSlAdj.nsY1 !== 0) &&
                                          !editingSlAdj.lyDo.trim()
                                        ) {
                                          setStatusMsg({
                                            ok: false,
                                            text: `Vui lòng nhập lý do điều chỉnh số liệu năm trước cho đơn vị ${u.maDonVi}.`,
                                          });
                                          return;
                                        }
                                        updateUnitSlNamTruocAdjustment(u.maDonVi, {
                                          dtY1: editingSlAdj.dtY1,
                                          nsY1: editingSlAdj.nsY1,
                                          lyDo: editingSlAdj.lyDo,
                                        });
                                        setEditingSlAdj(null);
                                        setStatusMsg({
                                          ok: true,
                                          text: `Đã lưu điều chỉnh số liệu năm ${y1 - 1} cho đơn vị ${u.maDonVi}.`,
                                        });
                                      }}
                                      className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                    >
                                      <Check className="h-3 w-3" /> Lưu
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => setEditingSlAdj(null)}
                                      className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                    >
                                      <X className="h-3 w-3" /> Hủy
                                    </button>
                                  </div>
                                ) : (
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setEditingSlAdj({
                                        maDonVi: u.maDonVi,
                                        dtY1: dtVal,
                                        nsY1: nsVal,
                                        lyDo: u.slNamTruocDieuChinhLyDo ?? '',
                                      })
                                    }
                                    className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                  >
                                    <Pencil className="h-3 w-3" /> Sửa
                                  </button>
                                )}
                              </td>
                            )}
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          );
        })()}
      </section>

      {/* Sao lưu & Khôi phục Toàn bộ Dữ liệu (JSON) */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold text-slate-900">
          Sao lưu &amp; Khôi phục Toàn bộ Dữ liệu (JSON)
        </h3>
        <div className="flex flex-wrap gap-3">
          <button
            type="button"
            onClick={handleDownloadJsonBackup}
            className="inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-4 py-2 text-xs font-semibold text-white hover:bg-teal-800"
          >
            <Download className="h-4 w-4" /> Tải bản sao lưu toàn bộ hệ thống (.json)
          </button>

          {isAdmin && (
            <>
              <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50">
                <ArchiveRestore className="h-4 w-4" /> Khôi phục từ file JSON
                <input
                  type="file"
                  accept=".json"
                  onChange={handleRestoreJson}
                  className="hidden"
                />
              </label>

              {!isSupabaseConfigured && (
                <button
                  type="button"
                  onClick={() =>
                    askConfirm(
                      {
                        title: 'Khôi phục dữ liệu mẫu ban đầu',
                        message:
                          'Toàn bộ dữ liệu đã nhập và cấu hình hiện tại sẽ bị xóa để quay về dữ liệu mẫu demo ban đầu. Bạn có chắc chắn muốn tiếp tục?',
                        confirmText: 'Xác nhận Reset',
                      },
                      () => {
                        resetDemoData();
                        setStatusMsg({
                          ok: true,
                          text: 'Đã khôi phục về dữ liệu mẫu demo ban đầu.',
                        });
                      }
                    )
                  }
                  className="inline-flex items-center gap-1.5 rounded-lg border border-rose-300 bg-rose-50 px-4 py-2 text-xs font-semibold text-rose-700 hover:bg-rose-100"
                >
                  <RotateCcw className="h-4 w-4" /> Reset dữ liệu mẫu ban đầu
                </button>
              )}
            </>
          )}
        </div>
        {/* TAB 6: ĐIỀU CHỈNH SỐ LIỆU NĂM TRƯỚC (CHỈ ADMIN NHẬP) */}
        {activeTab === 'dieu_chinh_nam_truoc' && (() => {
          const adjUnits = onlyAdjustedUnits
            ? filteredUnitsKy.filter(
                (u) =>
                  (u.slNamTruocDieuChinhDtY1 ?? 0) !== 0 ||
                  (u.slNamTruocDieuChinhNsY1 ?? 0) !== 0
              )
            : filteredUnitsKy;
          const totalAdjUnits = activeDonViKys.filter(
            (u) =>
              (u.slNamTruocDieuChinhDtY1 ?? 0) !== 0 ||
              (u.slNamTruocDieuChinhNsY1 ?? 0) !== 0
          ).length;
          const totalAdjDt = activeDonViKys.reduce(
            (sum, u) => sum + (u.slNamTruocDieuChinhDtY1 ?? 0),
            0
          );
          const totalAdjNs = activeDonViKys.reduce(
            (sum, u) => sum + (u.slNamTruocDieuChinhNsY1 ?? 0),
            0
          );
          return (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2 rounded-lg border border-sky-200 bg-sky-50/70 px-3.5 py-2.5 text-xs text-sky-950">
                <div className="flex flex-wrap items-center gap-3">
                  <span>
                    Đơn vị có điều chỉnh: <strong>{totalAdjUnits}</strong>
                  </span>
                  <span>
                    Tổng ĐC Số thu năm {y1 - 1}:{' '}
                    <strong className="tabular-nums">{formatCurrency(totalAdjDt, sep)}</strong>
                  </span>
                  <span>
                    Tổng ĐC NSNN năm {y1 - 1}:{' '}
                    <strong className="tabular-nums">{formatCurrency(totalAdjNs, sep)}</strong>
                  </span>
                  <span className="text-[11px] text-sky-800">
                    (Khi tính CSSKBĐ, khoản điều chỉnh được nhân tỷ lệ số tháng đủ ĐK / 12 và không làm thay đổi số thẻ C12-TS)
                  </span>
                </div>
                <label className="inline-flex cursor-pointer items-center gap-1.5 font-semibold text-slate-700">
                  <input
                    type="checkbox"
                    checked={onlyAdjustedUnits}
                    onChange={(e) => setOnlyAdjustedUnits(e.target.checked)}
                  />
                  <span>Chỉ hiện đơn vị có điều chỉnh</span>
                </label>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="p-2">STT</th>
                      <th className="p-2">Mã ĐV cũ</th>
                      <th className="p-2">Mã ĐV mới</th>
                      <th className="p-2">Tên đơn vị</th>
                      <th className="p-2 text-right">ĐC Số thu {y1 - 1} (+/-)</th>
                      <th className="p-2 text-right">ĐC NSNN {y1 - 1} (+/-)</th>
                      <th className="p-2 text-right">Tổng ĐC</th>
                      <th className="p-2">Lý do điều chỉnh</th>
                      {canAdminEditKy && <th className="p-2 text-right">Thao tác</th>}
                    </tr>
                  </thead>
                  <tbody>
                    {adjUnits.length === 0 ? (
                      <tr>
                        <td
                          colSpan={canAdminEditKy ? 9 : 8}
                          className="p-6 text-center text-slate-400"
                        >
                          Không có đơn vị phù hợp.
                        </td>
                      </tr>
                    ) : (
                      adjUnits.map((u, idx) => {
                        const isEditing = editingSlAdj?.maDonVi === u.maDonVi;
                        const dtVal = u.slNamTruocDieuChinhDtY1 ?? 0;
                        const nsVal = u.slNamTruocDieuChinhNsY1 ?? 0;
                        const totalVal = isEditing
                          ? editingSlAdj.dtY1 + editingSlAdj.nsY1
                          : dtVal + nsVal;
                        return (
                          <tr
                            key={u.maDonVi}
                            className={`border-b border-slate-100 hover:bg-slate-50/60 ${
                              dtVal !== 0 || nsVal !== 0 ? 'bg-amber-50/30' : ''
                            }`}
                          >
                            <td className="p-2 text-slate-500">{idx + 1}</td>
                            <td className="p-2 font-mono font-bold text-sky-800">{u.maDonVi}</td>
                            <td className="p-2 font-mono text-teal-700">
                              {donViMap.get(u.maDonVi)?.maDonViMoi || '—'}
                            </td>
                            <td className="p-2 font-medium text-slate-900">{u.tenDonVi}</td>
                            <td className="tabular-nums p-2 text-right font-semibold text-slate-900">
                              {isEditing ? (
                                <MoneyCellInput
                                  value={editingSlAdj.dtY1}
                                  separator={sep}
                                  onChangeValue={(val) =>
                                    setEditingSlAdj((cur) => (cur ? { ...cur, dtY1: val } : null))
                                  }
                                  className="tabular-nums w-32 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                                />
                              ) : (
                                formatCurrency(dtVal, sep)
                              )}
                            </td>
                            <td className="tabular-nums p-2 text-right font-semibold text-slate-900">
                              {isEditing ? (
                                <MoneyCellInput
                                  value={editingSlAdj.nsY1}
                                  separator={sep}
                                  onChangeValue={(val) =>
                                    setEditingSlAdj((cur) => (cur ? { ...cur, nsY1: val } : null))
                                  }
                                  className="tabular-nums w-32 rounded border border-sky-400 px-2 py-0.5 text-right font-semibold"
                                />
                              ) : (
                                formatCurrency(nsVal, sep)
                              )}
                            </td>
                            <td className="tabular-nums p-2 text-right font-bold text-sky-900">
                              {formatCurrency(totalVal, sep)}
                            </td>
                            <td className="p-2 text-slate-700">
                              {isEditing ? (
                                <input
                                  type="text"
                                  value={editingSlAdj.lyDo}
                                  placeholder="Bắt buộc nhập lý do nếu ĐC ≠ 0"
                                  onChange={(e) =>
                                    setEditingSlAdj((cur) =>
                                      cur ? { ...cur, lyDo: e.target.value } : null
                                    )
                                  }
                                  className="w-56 rounded border border-sky-400 px-2 py-0.5 text-xs"
                                />
                              ) : (
                                u.slNamTruocDieuChinhLyDo || '—'
                              )}
                            </td>
                            {canAdminEditKy && (
                              <td className="p-2 text-right">
                                {isEditing ? (
                                  <div className="inline-flex items-center gap-1">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        if (
                                          (editingSlAdj.dtY1 !== 0 || editingSlAdj.nsY1 !== 0) &&
                                          !editingSlAdj.lyDo.trim()
                                        ) {
                                          setStatusMsg({
                                            ok: false,
                                            text: `Vui lòng nhập lý do điều chỉnh số liệu năm trước cho đơn vị ${u.maDonVi}.`,
                                          });
                                          return;
                                        }
                                        updateUnitSlNamTruocAdjustment(u.maDonVi, {
                                          dtY1: editingSlAdj.dtY1,
                                          nsY1: editingSlAdj.nsY1,
                                          lyDo: editingSlAdj.lyDo,
                                        });
                                        setEditingSlAdj(null);
                                        setStatusMsg({
                                          ok: true,
                                          text: `Đã lưu điều chỉnh số liệu năm ${y1 - 1} cho đơn vị ${u.maDonVi}.`,
                                        });
                                      }}
                                      className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                    >
                                      <Check className="h-3 w-3" /> Lưu
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => setEditingSlAdj(null)}
                                      className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                    >
                                      <X className="h-3 w-3" /> Hủy
                                    </button>
                                  </div>
                                ) : (
                                  <button
                                    type="button"
                                    onClick={() =>
                                      setEditingSlAdj({
                                        maDonVi: u.maDonVi,
                                        dtY1: dtVal,
                                        nsY1: nsVal,
                                        lyDo: u.slNamTruocDieuChinhLyDo ?? '',
                                      })
                                    }
                                    className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                  >
                                    <Pencil className="h-3 w-3" /> Sửa
                                  </button>
                                )}
                              </td>
                            )}
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </div>
          );
        })()}
      </section>

      {importPreview && (
        <ImportPreviewModal
          title={PREVIEW_META[importPreview.kind].title}
          subtitle={PREVIEW_META[importPreview.kind].subtitle}
          columns={PREVIEW_META[importPreview.kind].columns}
          rows={importPreview.result.previewRows}
          fileError={importPreview.result.fileError}
          extraControls={
            importPreview.kind === 'd11' && importPreview.result.d11DiffSummary ? (
              <div className="space-y-2.5 rounded-xl border border-slate-200 bg-slate-50/80 p-3 text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-bold text-slate-700">Rà soát D11a-TS hiện có:</span>
                  <span className="rounded-md bg-sky-100 px-2 py-0.5 font-semibold text-sky-800">
                    Thêm mới: {importPreview.result.d11DiffSummary.newCount}
                  </span>
                  <span className="rounded-md bg-emerald-100 px-2 py-0.5 font-semibold text-emerald-800">
                    Trùng khớp: {importPreview.result.d11DiffSummary.unchangedCount}
                  </span>
                  <span className="rounded-md bg-amber-100 px-2 py-0.5 font-semibold text-amber-800">
                    Đổi số tiền: {importPreview.result.d11DiffSummary.changedCount}
                  </span>
                  <span className="rounded-md bg-indigo-100 px-2 py-0.5 font-semibold text-indigo-800">
                    Chỉ có trên hệ thống: {importPreview.result.d11DiffSummary.onlyExistingCount}
                  </span>
                </div>

                {importPreview.result.d11DiffSummary.lockedSkippedUnits.length > 0 && (
                  <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-[11px] text-rose-800">
                    <strong>Đơn vị đã khóa (tự động bỏ qua không ghi đè):</strong>{' '}
                    {importPreview.result.d11DiffSummary.lockedSkippedUnits
                      .map((u) => `${u.maDonVi} - ${u.tenDonVi} (${u.rowCount} dòng)`)
                      .join('; ')}
                  </div>
                )}

                <div className="grid gap-2 sm:grid-cols-2">
                  <label
                    className={`flex cursor-pointer items-start gap-2 rounded-lg border p-2.5 ${
                      d11SaveMode === 'merge'
                        ? 'border-sky-500 bg-white ring-1 ring-sky-500'
                        : 'border-slate-200 bg-white/70 hover:bg-white'
                    }`}
                  >
                    <input
                      type="radio"
                      name="d11-save-mode"
                      checked={d11SaveMode === 'merge'}
                      onChange={() => setD11SaveMode('merge')}
                      className="mt-0.5"
                    />
                    <div>
                      <div className="font-bold text-slate-900">
                        Gộp &amp; cập nhật theo Mã đợt PS (Khuyên dùng)
                      </div>
                      <div className="mt-0.5 text-[11px] text-slate-600">
                        Thêm đợt mới, cập nhật số tiền nếu đổi; giữ nguyên diễn giải chuyên quản và các đợt chỉ có trên hệ thống.
                      </div>
                    </div>
                  </label>

                  <label
                    className={`flex cursor-pointer items-start gap-2 rounded-lg border p-2.5 ${
                      d11SaveMode === 'replace_units'
                        ? 'border-amber-500 bg-white ring-1 ring-amber-500'
                        : 'border-slate-200 bg-white/70 hover:bg-white'
                    }`}
                  >
                    <input
                      type="radio"
                      name="d11-save-mode"
                      checked={d11SaveMode === 'replace_units'}
                      onChange={() => setD11SaveMode('replace_units')}
                      className="mt-0.5"
                    />
                    <div>
                      <div className="font-bold text-slate-900">
                        Thay thế toàn bộ D11 của các đơn vị có trong file
                      </div>
                      <div className="mt-0.5 text-[11px] text-slate-600">
                        Ghi lại D11 của từng đơn vị trong file theo đúng file mới (vẫn giữ diễn giải các đợt khớp mã). Đơn vị ngoài file không đổi.
                      </div>
                    </div>
                  </label>
                </div>
              </div>
            ) : undefined
          }
          onConfirm={handleConfirmImportPreview}
          onCancel={() => setImportPreview(null)}
        />
      )}
    </div>
  );
}
