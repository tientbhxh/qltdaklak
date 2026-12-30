import { useEffect, useMemo, useState } from 'react';
import {
  ArrowDown,
  ArrowLeft,
  ArrowUp,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronRight,
  Download,
  Lock,
  Pencil,
  Plus,
  Search,
  Send,
  ShieldAlert,
  Split,
  Trash2,
  Unlock,
  X,
} from 'lucide-react';
import { Decimal, formatCurrency, parseSmartNumber, roundDownToZero, sumExact } from '@core/math/decimal';
import { formatDateVi, parseDateViToIso } from '@core/utils/date';
import type {
  MucDongConfig,
  PhatSinhTypeConfig,
  ReasonItemConfig,
  ThousandSeparator,
} from '@core/types';
import { useConfirm } from '@core/ui/ConfirmDialog';
import { MucDongOptions } from '../components/MucDongOptions';
import { UncPickerModal, type UncPickerSelectionItem } from '../components/UncPickerModal';
import { UnitImportTab } from '../components/UnitImportTab';
import { reconcileC12AtMonth } from '../engine/c12-reconcile';
import { exportD11TongHopExcel } from '../io/d11-summary-exporter';
import { calculateAdjustment, resolveAdjustmentDefaultFlags } from '../engine/cum-calc';
import { summarizeD11ExplainedDiff } from '../engine/d11-reconcile';
import { buildThuLaoReport } from '../engine/reports';
import { partitionMucDongsByKy } from '../engine/muc-dong';
import {
  formatThuLaoPercent,
  formatThuLaoRuleOptionLabel,
  formatThuLaoRuleShortBadge,
  isGiamHoanTraDeducted,
  isPhatSinhGiamHoanTra,
} from '../engine/row-calc';
import { useAppStore } from '../store/app-store';
import type {
  AdjustmentCalcResult,
  AdjustmentInput,
  CumDoiChieuInput,
  LoaiPhatSinh,
  LoaiUnc,
  LyDoKhongChiThuLao,
  NguyenNhanOnlyD11,
  PhatSinhInput,
  UncInput,
} from '../types';

interface UnitDetailPageProps {
  maDonVi: string;
  onBack: () => void;
}

interface EditingPsDraft {
  cumId: string;
  psId: string;
  namPs: string;
  thangPs: string;
  dotPs: string;
  loaiPs: LoaiPhatSinh;
  mucDongId: string;
  soLuong: string;
  tuThang: string;
  tuNam: string;
  denThang: string;
  denNam: string;
  khongChiThuLao: boolean;
  lyDoKhongChi?: LyDoKhongChiThuLao;
  chiTietKhongChi: string;
  thuLaoGocRuleId: string;
}

interface EditingUncDraft {
  cumId: string;
  uncId: string;
  soUnc: string;
  soTienUnc: string;
  ngayUnc: string;
  loaiUnc: LoaiUnc;
}

function MoneyInput({
  value,
  separator,
  disabled,
  onCommit,
  className = '',
}: {
  value: number;
  separator: ThousandSeparator;
  disabled?: boolean;
  onCommit: (next: number) => void;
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
      onChange={(e) => setText(e.target.value)}
      onBlur={() => {
        setFocused(false);
        const parsed = parseSmartNumber(text);
        if (!Number.isNaN(parsed)) {
          onCommit(Math.round(parsed));
        } else {
          setText(formatCurrency(value, separator));
        }
      }}
      className={className}
    />
  );
}

function AdjustmentPanel({
  title,
  kyId,
  y1,
  y2,
  separator,
  mucDongs,
  psTypes,
  reasons,
  initial,
  tyLeCsskbd,
  hasExisting,
  onPreviewCalc,
  onResolveDefaults,
  onApply,
  onClear,
  onCancel,
}: {
  title: string;
  kyId: string;
  y1: number;
  y2: number;
  separator: ThousandSeparator;
  mucDongs: MucDongConfig[];
  psTypes: PhatSinhTypeConfig[];
  reasons: ReasonItemConfig[];
  initial: AdjustmentInput;
  tyLeCsskbd: number;
  hasExisting: boolean;
  onPreviewCalc: (draft: AdjustmentInput) => AdjustmentCalcResult;
  onResolveDefaults: (loaiPs: string) => { tinhThuLao: boolean; trichCsskbd: boolean };
  onApply: (draft: AdjustmentInput) => void;
  onClear?: () => void;
  onCancel: () => void;
}) {
  const { askConfirm } = useConfirm();
  const [draft, setDraft] = useState<AdjustmentInput>(initial);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const selectedReason = reasons.find(
    (r) => r.id === draft.reasonId || r.label === draft.reasonLabel
  );
  const needsDetail = Boolean(selectedReason?.requireDetail);
  const preview = onPreviewCalc(draft);
  const csskbdPreview = roundDownToZero(
    new Decimal(preview.canCuCsskbdY1).times(tyLeCsskbd),
    0
  );

  const handleSave = () => {
    if (psTypes.length > 0 && !draft.loaiPs) {
      setErrorMsg('Vui lòng chọn loại phát sinh cho dòng điều chỉnh.');
      return;
    }
    if (!draft.reasonLabel.trim()) {
      setErrorMsg('Vui lòng chọn lý do điều chỉnh.');
      return;
    }
    if (needsDetail && !draft.reasonDetail?.trim()) {
      setErrorMsg(`Lý do "${draft.reasonLabel}" bắt buộc phải nhập chi tiết.`);
      return;
    }
    setErrorMsg(null);
    onApply(draft);
  };

  return (
    <div className="space-y-2.5 border-b border-amber-200 bg-amber-50/70 px-4 py-3 text-xs">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <span className="font-bold text-amber-900">{title}</span>
        <span className="text-[11px] text-amber-800">
          Nhập số điều chỉnh (+/-) — hệ thống tự động tính NSNN, Thù lao và CSSKBĐ tương ứng
        </span>
      </div>

      <div className="grid gap-2 sm:grid-cols-2 lg:grid-cols-6">
        <label className="block">
          <span className="mb-0.5 block text-[11px] font-semibold text-slate-700">Mức đóng</span>
          <select
            value={draft.mucDongId}
            onChange={(e) => setDraft((d) => ({ ...d, mucDongId: e.target.value }))}
            className="w-full rounded border border-amber-300 bg-white px-2 py-1"
          >
            <MucDongOptions
              mucDongs={mucDongs}
              kyId={kyId}
              y1={y1}
              separator={separator}
            />
          </select>
        </label>

        <label className="block">
          <span className="mb-0.5 block text-[11px] font-semibold text-slate-700">Số thẻ {y1}</span>
          <input
            type="number"
            value={draft.soTheY1}
            onChange={(e) => setDraft((d) => ({ ...d, soTheY1: Number(e.target.value) }))}
            className="tabular-nums w-full rounded border border-amber-300 bg-white px-2 py-1 text-right font-semibold"
          />
        </label>

        <label className="block">
          <span className="mb-0.5 block text-[11px] font-semibold text-slate-700">Số thẻ {y2}</span>
          <input
            type="number"
            value={draft.soTheY2}
            onChange={(e) => setDraft((d) => ({ ...d, soTheY2: Number(e.target.value) }))}
            className="tabular-nums w-full rounded border border-amber-300 bg-white px-2 py-1 text-right font-semibold"
          />
        </label>

        <label className="block">
          <span className="mb-0.5 block text-[11px] font-semibold text-slate-700">
            Tiền ĐT năm {y1}
          </span>
          <MoneyInput
            value={draft.tienDtY1}
            separator={separator}
            onCommit={(nextVal) => setDraft((d) => ({ ...d, tienDtY1: nextVal }))}
            className="tabular-nums w-full rounded border border-amber-300 bg-white px-2 py-1 text-right font-semibold"
          />
        </label>

        <label className="block">
          <span className="mb-0.5 block text-[11px] font-semibold text-slate-700">
            Tiền ĐT năm {y2}
          </span>
          <MoneyInput
            value={draft.tienDtY2}
            separator={separator}
            onCommit={(nextVal) => setDraft((d) => ({ ...d, tienDtY2: nextVal }))}
            className="tabular-nums w-full rounded border border-amber-300 bg-white px-2 py-1 text-right font-semibold"
          />
        </label>

        <label className="block">
          <span className="mb-0.5 block text-[11px] font-semibold text-slate-700">
            Số tháng tính thù lao
          </span>
          <input
            type="number"
            min={1}
            max={24}
            value={draft.soThangThuLao}
            onChange={(e) =>
              setDraft((d) => ({ ...d, soThangThuLao: Number(e.target.value) || 12 }))
            }
            className="tabular-nums w-full rounded border border-amber-300 bg-white px-2 py-1 text-right font-semibold"
          />
        </label>
      </div>

      <div className="flex flex-wrap items-center gap-3">
        <label className="inline-flex items-center gap-1.5 font-semibold text-slate-800">
          <span>Loại phát sinh</span>
          <select
            value={draft.loaiPs ?? ''}
            onChange={(e) => {
              const val = e.target.value || undefined;
              setDraft((d) => ({
                ...d,
                loaiPs: val,
                ...(val ? onResolveDefaults(val) : {}),
              }));
              setErrorMsg(null);
            }}
            className={`rounded border bg-white px-2 py-1 ${
              psTypes.length > 0 && !draft.loaiPs ? 'border-rose-400' : 'border-amber-300'
            }`}
          >
            <option value="">-- Chọn loại phát sinh --</option>
            {psTypes.map((t) => (
              <option key={t.id} value={t.tenLoai}>
                {t.tenLoai}
              </option>
            ))}
          </select>
        </label>

        <label className="inline-flex cursor-pointer items-center gap-1.5 font-semibold text-slate-800">
          <input
            type="checkbox"
            checked={draft.tinhThuLao}
            onChange={(e) => setDraft((d) => ({ ...d, tinhThuLao: e.target.checked }))}
          />
          <span>Có chi thù lao</span>
        </label>

        <label className="inline-flex cursor-pointer items-center gap-1.5 font-semibold text-slate-800">
          <input
            type="checkbox"
            checked={draft.trichCsskbd}
            onChange={(e) => setDraft((d) => ({ ...d, trichCsskbd: e.target.checked }))}
          />
          <span>Có trích CSSKBĐ</span>
        </label>
        <span className="text-[11px] text-slate-600">
          {preview.isGiamHoanTra ? 'Số tiền đưa vào cột Hoàn trả' : 'Số tiền đưa vào cột Thực thu'} • 2 ô tick là gợi ý theo loại phát sinh, chuyên quản có thể tự tick/bỏ tick để ép cách tính
        </span>

        <div className="flex flex-1 flex-wrap items-center gap-2">
          <select
            value={selectedReason?.id ?? ''}
            onChange={(e) => {
              const found = reasons.find((r) => r.id === e.target.value);
              setDraft((d) => ({
                ...d,
                reasonId: found?.id,
                reasonLabel: found?.label ?? '',
              }));
              setErrorMsg(null);
            }}
            className="min-w-[200px] rounded border border-amber-300 bg-white px-2 py-1"
          >
            <option value="">-- Chọn lý do điều chỉnh --</option>
            {reasons.map((r) => (
              <option key={r.id} value={r.id}>
                {r.label}
                {r.requireDetail ? ' *' : ''}
              </option>
            ))}
          </select>

          <input
            value={draft.reasonDetail ?? ''}
            onChange={(e) => {
              setDraft((d) => ({ ...d, reasonDetail: e.target.value }));
              setErrorMsg(null);
            }}
            placeholder={
              needsDetail ? 'Nhập chi tiết lý do (bắt buộc)...' : 'Ghi chú thêm (không bắt buộc)...'
            }
            className={`min-w-[220px] flex-1 rounded border bg-white px-2 py-1 ${
              needsDetail && !draft.reasonDetail?.trim()
                ? 'border-rose-400'
                : 'border-amber-300'
            }`}
          />
        </div>
      </div>

      {/* Bảng xem trước đầy đủ các cột tự động tính toán của phần điều chỉnh */}
      <div className="overflow-x-auto rounded-lg border border-amber-200 bg-white">
        <table className="w-full border-collapse text-right text-[11px]">
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
              <th className="p-1.5 text-left">Dự tính điều chỉnh</th>
              <th className="p-1.5">Thẻ {y1} / {y2}</th>
              <th className="p-1.5">Tiền ĐT {y1}</th>
              <th className="p-1.5">Tiền ĐT {y2}</th>
              <th className="p-1.5">NSNN {y1}</th>
              <th className="p-1.5">NSNN {y2}</th>
              <th className="p-1.5">Số thu chi TL</th>
              <th className="p-1.5">Thù lao</th>
              <th className="p-1.5">CSSKBĐ</th>
            </tr>
          </thead>
          <tbody>
            <tr className="tabular-nums font-semibold">
              <td className="p-1.5 text-left text-amber-800">Tự động tính toán</td>
              <td className="p-1.5">
                {formatCurrency(draft.soTheY1, separator)} /{' '}
                {formatCurrency(draft.soTheY2, separator)}
              </td>
              <td className="p-1.5">{formatCurrency(draft.tienDtY1, separator)}</td>
              <td className="p-1.5">{formatCurrency(draft.tienDtY2, separator)}</td>
              <td className="p-1.5 text-slate-700">
                {formatCurrency(preview.tienNsY1, separator)}
              </td>
              <td className="p-1.5 text-slate-700">
                {formatCurrency(preview.tienNsY2, separator)}
              </td>
              <td className="p-1.5">{formatCurrency(preview.soThuChiThuLao, separator)}</td>
              <td className="p-1.5 text-slate-900">
                {formatCurrency(preview.thuLaoTinhToan, separator)}
              </td>
              <td className="p-1.5 text-slate-900">{formatCurrency(csskbdPreview, separator)}</td>
            </tr>
          </tbody>
        </table>
      </div>

      {errorMsg && <div className="font-semibold text-rose-700">{errorMsg}</div>}

      <div className="flex flex-wrap items-center gap-2">
        <button
          type="button"
          onClick={handleSave}
          className="rounded bg-amber-700 px-3 py-1 font-semibold text-white hover:bg-amber-800"
        >
          Áp dụng
        </button>
        {hasExisting && onClear && (
          <button
            type="button"
            onClick={() =>
              askConfirm(
                {
                  title: 'Xóa điều chỉnh',
                  message: 'Bạn có chắc chắn muốn xóa số liệu điều chỉnh đang áp dụng?',
                },
                onClear
              )
            }
            className="rounded border border-rose-300 bg-white px-3 py-1 font-semibold text-rose-700 hover:bg-rose-50"
          >
            Xóa điều chỉnh
          </button>
        )}
        <button
          type="button"
          onClick={onCancel}
          className="rounded border border-slate-300 bg-white px-3 py-1 font-semibold text-slate-700 hover:bg-slate-50"
        >
          Hủy
        </button>
      </div>
    </div>
  );
}

export function UnitDetailPage({ maDonVi, onBack }: UnitDetailPageProps) {
  const {
    state,
    currentUser,
    activeKy,
    activeMucDongs,
    activeDonViKys,
    summaryMap,
    engineContext,
    canEditUnit,
    upsertCum,
    deleteCum,
    moveCum,
    moveUncToCum,
    moveUncsToCum,
    movePhatSinhToCum,
    appendImportedUncs,
    appendImportedPhatSinhRows,
    replaceGiamHoanTraRecoveryRows,
    updateCsskbdMonths,
    updateUnitManualFields,
    updateD11Annotation,
    toggleD11ChiTheoD11,
    transitionUnitStatus,
    refreshUnitFromCloud,
  } = useAppStore();

  const { askConfirm } = useConfirm();
  const sep = state.settings.thousandSeparator;
  const unit = activeDonViKys.find((u) => u.maDonVi === maDonVi);
  const summary = summaryMap.get(maDonVi);
  const editable = canEditUnit(maDonVi);
  const isAdmin = currentUser?.role === 'admin';

  const activeUncTypes = useMemo(
    () => state.uncTypes.filter((t) => t.isActive),
    [state.uncTypes]
  );
  const activePsTypes = useMemo(
    () => state.phatSinhTypes.filter((t) => t.isActive),
    [state.phatSinhTypes]
  );
  const thuLaoRuleMap = useMemo(
    () => new Map(state.thuLaoRules.map((r) => [r.id, r])),
    [state.thuLaoRules]
  );
  const defaultAdjustmentLoaiPs =
    activePsTypes.find((t) => t.tenLoai === 'DC (có chi thù lao)')?.tenLoai ??
    activePsTypes[0]?.tenLoai;
  const reasonsByCat = useMemo(
    () => ({
      override_dot: state.reasonConfigs.filter(
        (r) => r.category === 'override_dot' && r.isActive
      ),
      override_tong: state.reasonConfigs.filter(
        (r) => r.category === 'override_tong' && r.isActive
      ),
      khong_chi_thu_lao: state.reasonConfigs.filter(
        (r) => r.category === 'khong_chi_thu_lao' && r.isActive
      ),
      chenh_lech_d11: state.reasonConfigs.filter(
        (r) => r.category === 'chenh_lech_d11' && r.isActive
      ),
      chenh_lech_dot: state.reasonConfigs.filter(
        (r) => r.category === 'chenh_lech_dot' && r.isActive
      ),
    }),
    [state.reasonConfigs]
  );

  const [tab, setTab] = useState<'import' | 'dot' | 'csskbd' | 'd11' | 'c12'>('import');
  const [selectedThangKt, setSelectedThangKt] = useState(12);
  const [showSlNamTruocBatch, setShowSlNamTruocBatch] = useState(false);
  const [collapsedDotIds, setCollapsedDotIds] = useState<Record<string, boolean>>({});
  const toggleDotCollapse = (dotId: string) =>
    setCollapsedDotIds((prev) => ({ ...prev, [dotId]: !prev[dotId] }));
  const [d11Search, setD11Search] = useState('');
  const [d11GroupFilter, setD11GroupFilter] = useState<
    'all' | 'both' | 'only_on_ps' | 'only_on_d11'
  >('all');

  // Điều chỉnh số tổng (Cấp 2) & Điều chỉnh số liệu đợt (Cấp 1)
  const [showTongOverride, setShowTongOverride] = useState(false);
  const [editingDotId, setEditingDotId] = useState<string | null>(null);
  const [editingPs, setEditingPs] = useState<EditingPsDraft | null>(null);
  const [psEditError, setPsEditError] = useState<string | null>(null);
  const [editingUnc, setEditingUnc] = useState<EditingUncDraft | null>(null);
  const [uncEditError, setUncEditError] = useState<string | null>(null);
  const [uncPickerDotId, setUncPickerDotId] = useState<string | null>(null);
  const [splitPsState, setSplitPsState] = useState<{
    cumId: string;
    ps: PhatSinhInput;
    remainRuleId: string;
    splitCount: string;
    splitRuleId: string;
    error: string | null;
  } | null>(null);

  useEffect(() => {
    setEditingPs(null);
    setPsEditError(null);
    setEditingUnc(null);
    setUncEditError(null);
    setUncPickerDotId(null);
    setSplitPsState(null);
    setCollapsedDotIds({});
    void refreshUnitFromCloud(maDonVi, activeKy.id);
  }, [maDonVi, activeKy.id, refreshUnitFromCloud]);

  const c12Live = useMemo(() => {
    if (!unit || !summary) return null;
    const imp = unit.c12Imports.find((c) => c.thangKt === selectedThangKt);
    return reconcileC12AtMonth(
      activeKy.namHienTai,
      selectedThangKt,
      summary.cums,
      summary.slNamTruocRows,
      imp?.soDuCuoiKy ?? null,
      imp?.soTheC12 ?? null
    );
  }, [unit, summary, activeKy.namHienTai, selectedThangKt]);

  const orderedMucDongs = useMemo(
    () => partitionMucDongsByKy(activeMucDongs, activeKy.id).ordered,
    [activeMucDongs, activeKy.id]
  );

  // Các dòng SL_NAMTRUOC có cột đến năm (hết HSD) >= Y1 để hiển thị ở đợt trên cùng Tab 1
  const slNamTruocInY1 = useMemo(() => {
    if (!summary) return [];
    return summary.slNamTruocRows.filter((r) => r.input.denNam >= activeKy.namHienTai);
  }, [summary, activeKy.namHienTai]);

  if (!unit || !summary) {
    return (
      <div className="rounded-xl border border-slate-200 bg-white p-6">
        <p className="text-sm text-slate-600">Không tìm thấy đơn vị {maDonVi}.</p>
        <button type="button" onClick={onBack} className="mt-3 text-sm font-semibold text-sky-700">
          ← Quay lại danh sách
        </button>
      </div>
    );
  }

  const totalUncCount = unit.cums.reduce((acc, c) => acc + c.uncs.length, 0);

  const handleCreateNewDot = () => {
    const newDot: CumDoiChieuInput = {
      id: `dot_${maDonVi}_${Date.now().toString(36)}`,
      stt: unit.cums.length + 1,
      tenCum: `Đợt #${unit.cums.length + 1}`,
      uncs: [
        {
          id: `unc_${Date.now().toString(36)}`,
          soUnc: '',
          soTienUnc: 0,
          ngayUnc: `${activeKy.namHienTai}-01-15`,
          loaiUnc: 'Thu',
        },
      ],
      phatSinhs: [
        {
          id: `ps_${Date.now().toString(36)}`,
          nguon: 'NAM_NAY',
          thangPs: 1,
          namPs: activeKy.namHienTai,
          dotPs: 1,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: orderedMucDongs[0]?.id ?? '',
          soLuong: 1,
          tuThang: 1,
          tuNam: activeKy.namHienTai,
          denThang: 12,
          denNam: activeKy.namHienTai,
        },
      ],
    };
    upsertCum(maDonVi, newDot);
  };

  const startEditPs = (cumId: string, ps: PhatSinhInput) => {
    setPsEditError(null);
    setEditingPs({
      cumId,
      psId: ps.id,
      namPs: String(ps.namPs),
      thangPs: String(ps.thangPs),
      dotPs: String(ps.dotPs),
      loaiPs: ps.loaiPs,
      mucDongId: ps.mucDongId,
      soLuong: String(ps.soLuong),
      tuThang: String(ps.tuThang),
      tuNam: String(ps.tuNam),
      denThang: String(ps.denThang),
      denNam: String(ps.denNam),
      khongChiThuLao: Boolean(ps.khongChiThuLao),
      lyDoKhongChi: ps.lyDoKhongChi,
      chiTietKhongChi: ps.chiTietKhongChi ?? '',
      thuLaoGocRuleId: ps.thuLaoGocRuleId ?? '',
    });
  };

  const saveEditPs = (dot: CumDoiChieuInput, pIdx: number) => {
    if (!editingPs) return;
    const parseStrictInt = (raw: string): number | null => {
      const trimmed = raw.trim();
      if (!trimmed || !/^-?\d+$/.test(trimmed)) return null;
      const n = Number(trimmed);
      return Number.isSafeInteger(n) ? n : null;
    };

    const namPs = parseStrictInt(editingPs.namPs);
    const thangPs = parseStrictInt(editingPs.thangPs);
    const dotPs = parseStrictInt(editingPs.dotPs);
    const soLuong = parseStrictInt(editingPs.soLuong);
    const tuThang = parseStrictInt(editingPs.tuThang);
    const tuNam = parseStrictInt(editingPs.tuNam);
    const denThang = parseStrictInt(editingPs.denThang);
    const denNam = parseStrictInt(editingPs.denNam);

    if (namPs === null || namPs < 2000 || namPs > 2100) {
      setPsEditError('Năm phát sinh phải là số nguyên từ 2000 đến 2100.');
      return;
    }
    if (thangPs === null || thangPs < 1 || thangPs > 12) {
      setPsEditError('Tháng phát sinh phải là số nguyên từ 1 đến 12.');
      return;
    }
    if (dotPs === null || dotPs < 1) {
      setPsEditError('Đợt phát sinh phải là số nguyên >= 1.');
      return;
    }
    if (soLuong === null || soLuong === 0) {
      setPsEditError('Số lượng phải là số nguyên khác 0.');
      return;
    }
    if (
      tuThang === null ||
      tuThang < 1 ||
      tuThang > 12 ||
      tuNam === null ||
      tuNam < 2000 ||
      tuNam > 2100
    ) {
      setPsEditError('Từ tháng / Từ năm không hợp lệ (Tháng 1–12, Năm 2000–2100).');
      return;
    }
    if (
      denThang === null ||
      denThang < 1 ||
      denThang > 12 ||
      denNam === null ||
      denNam < 2000 ||
      denNam > 2100
    ) {
      setPsEditError('Đến tháng / Đến năm không hợp lệ (Tháng 1–12, Năm 2000–2100).');
      return;
    }
    if (denNam * 12 + denThang < tuNam * 12 + tuThang) {
      setPsEditError('Đến tháng/năm phải lớn hơn hoặc bằng Từ tháng/năm.');
      return;
    }
    const reasonMeta = editingPs.khongChiThuLao
      ? reasonsByCat.khong_chi_thu_lao.find((r) => r.label === editingPs.lyDoKhongChi)
      : undefined;
    if (
      editingPs.khongChiThuLao &&
      reasonMeta?.requireDetail &&
      !editingPs.chiTietKhongChi.trim()
    ) {
      setPsEditError(`Lý do "${editingPs.lyDoKhongChi}" bắt buộc nhập chi tiết.`);
      return;
    }

    const rowYm = `${namPs}-${String(thangPs).padStart(2, '0')}`;
    const isGiamRecovery =
      isPhatSinhGiamHoanTra(editingPs.loaiPs, state.phatSinhTypes) &&
      isGiamHoanTraDeducted(state.thuLaoRules, rowYm) &&
      !editingPs.khongChiThuLao;

    const next = dot.phatSinhs.map((x, i) =>
      i === pIdx
        ? {
            ...x,
            namPs,
            thangPs,
            dotPs,
            loaiPs: editingPs.loaiPs,
            mucDongId: editingPs.mucDongId,
            soLuong,
            tuThang,
            tuNam,
            denThang,
            denNam,
            khongChiThuLao: editingPs.khongChiThuLao,
            lyDoKhongChi: editingPs.khongChiThuLao
              ? editingPs.lyDoKhongChi ?? reasonsByCat.khong_chi_thu_lao[0]?.label ?? 'Tặng thẻ'
              : undefined,
            chiTietKhongChi: editingPs.khongChiThuLao
              ? editingPs.chiTietKhongChi.trim() || undefined
              : undefined,
            thuLaoGocRuleId:
              isGiamRecovery && editingPs.thuLaoGocRuleId
                ? editingPs.thuLaoGocRuleId
                : undefined,
          }
        : x
    );
    upsertCum(maDonVi, { ...dot, phatSinhs: next });
    setEditingPs(null);
    setPsEditError(null);
  };

  const startEditUnc = (cumId: string, u: UncInput) => {
    setUncEditError(null);
    const formattedNgay = formatDateVi(u.ngayUnc);
    setEditingUnc({
      cumId,
      uncId: u.id,
      soUnc: u.soUnc ?? '',
      soTienUnc: formatCurrency(u.soTienUnc, sep),
      ngayUnc: formattedNgay === '—' ? '' : formattedNgay,
      loaiUnc: u.loaiUnc,
    });
  };

  const saveEditUnc = (dot: CumDoiChieuInput, uIdx: number) => {
    if (!editingUnc) return;
    const parsedAmount = parseSmartNumber(editingUnc.soTienUnc);
    if (!Number.isFinite(parsedAmount)) {
      setUncEditError('Số tiền UNC không hợp lệ.');
      return;
    }
    const ngay = parseDateViToIso(editingUnc.ngayUnc);
    if (!ngay) {
      setUncEditError('Ngày UNC không hợp lệ (nhập theo định dạng dd/mm/yyyy, VD: 25/12/2026).');
      return;
    }
    const next = dot.uncs.map((x, i) =>
      i === uIdx
        ? {
            ...x,
            soUnc: editingUnc.soUnc.trim(),
            soTienUnc: Math.round(parsedAmount),
            ngayUnc: ngay,
            loaiUnc: editingUnc.loaiUnc,
          }
        : x
    );
    upsertCum(maDonVi, { ...dot, uncs: next });
    setEditingUnc(null);
    setUncEditError(null);
  };

  const y1 = activeKy.namHienTai;
  const y2 = activeKy.namSau;
  const sourceKy = activeKy.sourceKyId
    ? state.kyBaoCaos.find((k) => k.id === activeKy.sourceKyId)
    : undefined;
  const liveDonVi = state.donVis.find((d) => d.maDonVi === unit.maDonVi);
  const liveMaDonViMoi = liveDonVi?.maDonViMoi ?? summary.maDonViMoi;
  const liveTenDonVi = liveDonVi?.tenDonVi ?? summary.tenDonVi;
  const specialistFullName =
    state.accounts.find((a) => a.profile.username === summary.chuyenQuanUsername)?.profile
      .fullName ?? '';

  const tongTienUncDonVi = sumExact(summary.cums.map((c) => c.tongTienUnc));
  const tongPsY1 = summary.hssvDongY1;
  const tongPsY2 = summary.hssvDongY2;
  const chenhLechTongUncPs = new Decimal(tongTienUncDonVi)
    .minus(summary.sauTruHoanTra)
    .toNumber();

  const d11TotalDiff =
    summary.d11Reconcile.tongThuLaoTinhToan - summary.d11Reconcile.tongThuLaoD11;

  const {
    unexplainedD11Count,
    d11ExplainedDiffAmount,
    d11UnexplainedDiffAmount,
    d11AutoAdjustedDiffAmount,
  } = useMemo(() => {
    const s = summarizeD11ExplainedDiff(summary.d11Reconcile.items, reasonsByCat.chenh_lech_d11);
    return {
      unexplainedD11Count: s.unexplainedCount,
      d11ExplainedDiffAmount: s.explainedAmount,
      d11UnexplainedDiffAmount: s.unexplainedAmount,
      d11AutoAdjustedDiffAmount: s.autoAdjustedAmount,
    };
  }, [summary.d11Reconcile.items, reasonsByCat.chenh_lech_d11]);

  const uncDiffByReason = useMemo(() => {
    const groups = new Map<string, { label: string; amountDec: Decimal; count: number; isMissingReason: boolean }>();
    const addEntry = (label: string, amount: number, isMissingReason = false) => {
      if (amount === 0) return;
      const existing = groups.get(label);
      if (existing) {
        existing.amountDec = existing.amountDec.plus(amount);
        existing.count += 1;
      } else {
        groups.set(label, {
          label,
          amountDec: new Decimal(amount),
          count: 1,
          isMissingReason,
        });
      }
    };

    summary.cums.forEach((cumCalc, idx) => {
      if (cumCalc.chenhLechUnc === 0) return;
      const rawDot = unit.cums[idx];
      const reasonLabel = rawDot?.chenhLechReason?.trim() || 'Chưa chọn lý do';
      addEntry(reasonLabel, cumCalc.chenhLechUnc, !rawDot?.chenhLechReason?.trim());
    });

    const sumCumChenhLech = sumExact(summary.cums.map((c) => c.chenhLechUnc));
    const tongOverrideDelta = new Decimal(chenhLechTongUncPs).minus(sumCumChenhLech).toNumber();
    if (tongOverrideDelta !== 0) {
      const overrideLabel =
        unit.overrideTongDetail?.reasonLabel?.trim() ||
        unit.overrideTongReason?.trim() ||
        'Điều chỉnh số tổng';
      addEntry(overrideLabel, tongOverrideDelta, false);
    }

    return Array.from(groups.values())
      .map((g) => ({
        label: g.label,
        amount: g.amountDec.toNumber(),
        count: g.count,
        isMissingReason: g.isMissingReason,
      }))
      .sort((a, b) => Number(a.isMissingReason) - Number(b.isMissingReason));
  }, [
    summary.cums,
    unit.cums,
    chenhLechTongUncPs,
    unit.overrideTongDetail,
    unit.overrideTongReason,
  ]);

  const submitBlockers: string[] = [];
  if (selectedThangKt !== 12) {
    submitBlockers.push(`Tháng kiểm tra phải là Tháng 12/${y1}`);
  }
  if (chenhLechTongUncPs !== 0) {
    submitBlockers.push(
      `Còn chênh lệch Tổng UNC − Tổng phát sinh (${formatCurrency(chenhLechTongUncPs, sep)})`
    );
  }
  if (!c12Live || c12Live.c12SoDuCuoiKy === null) {
    submitBlockers.push(`Chưa import dữ liệu C12-TS Tháng ${selectedThangKt}/${y1}`);
  } else if (!c12Live.datYeuCau) {
    submitBlockers.push(`Còn chênh lệch đối chiếu C12-TS Tháng ${selectedThangKt}/${y1}`);
  }
  if (unexplainedD11Count > 0) {
    submitBlockers.push(`Còn ${unexplainedD11Count} đợt chênh lệch D11a-TS chưa thuyết minh lý do`);
  }
  const canSubmitForApproval = submitBlockers.length === 0;

  return (
    <div className="space-y-3">
      {/* Header gọn gàng */}
      <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-200 bg-white px-4 py-2.5 shadow-sm">
        <div className="flex flex-wrap items-center gap-3">
          <button
            type="button"
            onClick={onBack}
            className="inline-flex items-center gap-1 rounded-lg border border-slate-200 px-2.5 py-1 text-xs font-semibold text-sky-700 hover:bg-sky-50"
          >
            <ArrowLeft className="h-3.5 w-3.5" /> Danh sách
          </button>
          <div>
            <h2 className="text-base font-bold text-slate-900">
              <span className="font-mono text-sky-800">{unit.maDonVi}</span>
              {unit.maDonViMoi && (
                <span className="ml-1.5 font-mono text-sm font-semibold text-teal-700">
                  / Mới: {unit.maDonViMoi}
                </span>
              )}{' '}
              — {unit.tenDonVi}
            </h2>
            <p className="text-[11px] text-slate-500">
              Chuyên quản: <strong>{unit.chuyenQuanUsername ?? 'Chưa phân công'}</strong> • Kỳ báo cáo
              năm {activeKy.namHienTai} • Quyền:{' '}
              <strong>{editable ? 'Được sửa' : 'Chỉ xem'}</strong>
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <label className="inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-slate-50 px-2.5 py-1 text-xs">
            <span className="font-semibold text-slate-600">Tháng kiểm tra:</span>
            <select
              value={selectedThangKt}
              onChange={(e) => setSelectedThangKt(Number(e.target.value))}
              className="bg-transparent font-bold text-sky-800 focus:outline-none"
            >
              {Array.from({ length: 12 }, (_, i) => i + 1).map((m) => (
                <option key={m} value={m}>
                  Tháng {m}/{y1}
                </option>
              ))}
            </select>
          </label>

          {activeKy.trangThai === 'locked' && (
            <span className="inline-flex items-center gap-1 rounded-full bg-rose-100 px-2.5 py-0.5 text-xs font-bold text-rose-800">
              <Lock className="h-3 w-3" /> Kỳ báo cáo đã khóa
            </span>
          )}

          <span
            className={`rounded-full px-2.5 py-0.5 text-xs font-bold ${
              unit.trangThai === 'locked'
                ? 'bg-emerald-100 text-emerald-800'
                : unit.trangThai === 'submitted'
                  ? 'bg-amber-100 text-amber-800'
                  : 'bg-slate-100 text-slate-700'
            }`}
          >
            {unit.trangThai === 'locked'
              ? 'Đã chốt khóa'
              : unit.trangThai === 'submitted'
                ? 'Chờ duyệt'
                : 'Đang rà soát'}
          </span>

          {activeKy.trangThai !== 'locked' && unit.trangThai === 'draft' && editable && (
            <button
              type="button"
              disabled={!canSubmitForApproval}
              title={
                canSubmitForApproval
                  ? 'Gửi Admin phê duyệt khóa số liệu đơn vị'
                  : `Chưa thể gửi duyệt: ${submitBlockers.join('; ')}`
              }
              onClick={() => {
                if (!canSubmitForApproval) return;
                transitionUnitStatus(maDonVi, 'submitted', 'Chuyên quản gửi duyệt');
              }}
              className="inline-flex items-center gap-1 rounded-lg bg-amber-600 px-2.5 py-1 text-xs font-semibold text-white hover:bg-amber-700 disabled:cursor-not-allowed disabled:opacity-50"
            >
              <Send className="h-3 w-3" /> Gửi duyệt
            </button>
          )}

          {activeKy.trangThai !== 'locked' && isAdmin && unit.trangThai !== 'locked' && (
            <button
              type="button"
              onClick={() => transitionUnitStatus(maDonVi, 'locked', 'Admin chốt khóa đơn vị')}
              className="inline-flex items-center gap-1 rounded-lg bg-emerald-700 px-2.5 py-1 text-xs font-semibold text-white hover:bg-emerald-800"
            >
              <Lock className="h-3 w-3" /> Chốt khóa
            </button>
          )}

          {activeKy.trangThai !== 'locked' && isAdmin && unit.trangThai !== 'draft' && (
            <button
              type="button"
              onClick={() => transitionUnitStatus(maDonVi, 'draft', 'Admin mở khóa để chỉnh sửa')}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <Unlock className="h-3 w-3" /> Mở khóa
            </button>
          )}
        </div>
      </div>

      {activeKy.trangThai !== 'locked' &&
        unit.trangThai === 'draft' &&
        editable &&
        submitBlockers.length > 0 && (
          <div className="rounded-xl border border-amber-200 bg-amber-50/80 px-4 py-2 text-xs text-amber-900">
            <span className="font-bold">Điều kiện cần hoàn tất trước khi gửi duyệt khóa số liệu: </span>
            <span>{submitBlockers.join(' • ')}</span>
          </div>
        )}

      {/* Khu vực số liệu tổng hợp của đơn vị (2 dòng — tiêu đề gộp ô chuẩn Excel) */}
      <div className="space-y-2">
        {/* Dòng 1: Mục 1 -> 5 */}
        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="w-full border-collapse text-right text-[11px]">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                <th colSpan={2} className="border-r border-slate-200 px-2 py-1 text-center font-bold">
                  1. Số thẻ
                </th>
                <th
                  colSpan={3}
                  className="border-r border-slate-200 bg-sky-50/60 px-2 py-1 text-center font-bold text-sky-900"
                >
                  2. Số tiền thực thu (chưa trừ thoái thu)
                </th>
                <th
                  colSpan={3}
                  className="border-r border-slate-200 bg-rose-50/50 px-2 py-1 text-center font-bold text-rose-900"
                >
                  3. Số tiền thoái thu
                </th>
                <th
                  colSpan={3}
                  className="border-r border-slate-200 bg-emerald-50/50 px-2 py-1 text-center font-bold text-emerald-900"
                >
                  4. Số thu sau trừ thoái thu
                </th>
                <th
                  colSpan={3}
                  className="bg-teal-50/50 px-2 py-1 text-center font-bold text-teal-900"
                >
                  5. Số tiền NSNN hỗ trợ
                </th>
              </tr>
              <tr className="border-b border-slate-200 bg-slate-50/60 text-[10px] text-slate-600">
                <th className="border-r border-slate-200 px-2 py-1">Năm {y1}</th>
                <th className="border-r border-slate-200 px-2 py-1">Năm {y2}</th>
                <th className="border-r border-slate-200 px-2 py-1">Tổng</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y1}</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y2}</th>
                <th className="border-r border-slate-200 px-2 py-1">Tổng</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y1}</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y2}</th>
                <th className="border-r border-slate-200 px-2 py-1">Tổng</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y1}</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y2}</th>
                <th className="border-r border-slate-200 px-2 py-1">Tổng</th>
                <th className="border-r border-slate-200 px-2 py-1">HSD {y1}</th>
                <th className="px-2 py-1">HSD {y2}</th>
              </tr>
            </thead>
            <tbody>
              <tr className="tabular-nums text-xs font-bold">
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.soTheY1, sep)}
                </td>
                <td className="border-r border-slate-200 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.soTheY2, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.tongThucThu, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 font-semibold text-slate-700">
                  {formatCurrency(summary.thucThuY1, sep)}
                </td>
                <td className="border-r border-slate-200 px-2 py-1.5 font-semibold text-slate-700">
                  {formatCurrency(summary.thucThuY2, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-rose-700">
                  {formatCurrency(summary.tongHoanTra, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 font-semibold text-rose-700">
                  {formatCurrency(summary.hoanTraY1, sep)}
                </td>
                <td className="border-r border-slate-200 px-2 py-1.5 font-semibold text-rose-700">
                  {formatCurrency(summary.hoanTraY2, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.sauTruHoanTra, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 font-semibold text-slate-700">
                  {formatCurrency(summary.hssvDongY1, sep)}
                </td>
                <td className="border-r border-slate-200 px-2 py-1.5 font-semibold text-slate-700">
                  {formatCurrency(summary.hssvDongY2, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.nsHoTroY1 + summary.nsHoTroY2, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 font-semibold text-slate-700">
                  {formatCurrency(summary.nsHoTroY1, sep)}
                </td>
                <td className="px-2 py-1.5 font-semibold text-slate-700">
                  {formatCurrency(summary.nsHoTroY2, sep)}
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        {/* Dòng 2: Mục 6 -> 9 */}
        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white shadow-sm">
          <table className="w-full border-collapse text-right text-[11px]">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                <th
                  colSpan={4}
                  className="border-r border-slate-200 bg-teal-50/50 px-2 py-1 text-center font-bold text-teal-900"
                >
                  6. Số liệu chi CSSKBĐ
                </th>
                <th
                  colSpan={2}
                  className="border-r border-slate-200 bg-indigo-50/50 px-2 py-1 text-center font-bold text-indigo-900"
                >
                  7. Số liệu chi thù lao
                </th>
                <th rowSpan={2} className="border-r border-slate-200 px-2.5 py-1 text-center align-middle font-bold">
                  8. Chênh lệch D11a-TS
                </th>
                <th rowSpan={2} className="px-2.5 py-1 text-center align-middle font-bold">
                  9. Chênh lệch C12-TS (T{selectedThangKt})
                </th>
              </tr>
              <tr className="border-b border-slate-200 bg-slate-50/60 text-[10px] text-slate-600">
                <th className="border-r border-slate-200 px-2 py-1 text-center">Tháng đủ ĐK</th>
                <th className="border-r border-slate-200 px-2 py-1">
                  Thu + NSNN ĐC ({y1 - 1}→{y1})
                </th>
                <th className="border-r border-slate-200 px-2 py-1">
                  Thu + NSNN ĐC ({y1}→{y1})
                </th>
                <th className="border-r border-slate-200 px-2 py-1">Phải trích CSSKBĐ</th>
                <th className="border-r border-slate-200 px-2 py-1">Số thu chi thù lao</th>
                <th className="border-r border-slate-200 px-2 py-1">Phải chi thù lao</th>
              </tr>
            </thead>
            <tbody>
              <tr className="tabular-nums text-xs font-bold">
                <td className="border-r border-slate-100 px-2 py-1.5 text-center text-slate-800">
                  {summary.soThangDuDkCsskbd}/12
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-700">
                  {formatCurrency(summary.canCuCsskbdNamTruoc, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-700">
                  {formatCurrency(summary.canCuCsskbdNamNay, sep)}
                </td>
                <td className="border-r border-slate-200 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.csskbdTongPhaiTrich, sep)}
                </td>
                <td className="border-r border-slate-100 px-2 py-1.5 text-slate-700">
                  {formatCurrency(summary.soThuChiThuLao, sep)}
                </td>
                <td className="border-r border-slate-200 px-2 py-1.5 text-slate-900">
                  {formatCurrency(summary.thuLaoPhaiChi, sep)}
                </td>
                <td
                  className={`border-r border-slate-200 px-2.5 py-1.5 text-center ${
                    d11TotalDiff === 0
                      ? 'text-emerald-700'
                      : d11UnexplainedDiffAmount === 0
                        ? 'text-sky-700'
                        : 'text-rose-700'
                  }`}
                >
                  <div>{formatCurrency(d11TotalDiff, sep)}</div>
                  {(d11ExplainedDiffAmount !== 0 || d11UnexplainedDiffAmount !== 0) && (
                    <div className="mt-0.5 text-[10px] font-medium leading-tight">
                      <span className="text-sky-700">
                        Đã TM: {formatCurrency(d11ExplainedDiffAmount, sep)}
                      </span>
                      {d11UnexplainedDiffAmount !== 0 && (
                        <span className="ml-1 text-rose-700">
                          • Chưa TM: {formatCurrency(d11UnexplainedDiffAmount, sep)}
                        </span>
                      )}
                    </div>
                  )}
                </td>
                <td
                  className={`px-2.5 py-1.5 text-center ${
                    c12Live?.datYeuCau
                      ? 'text-emerald-700'
                      : !c12Live || c12Live.chenhLech === null
                        ? 'text-slate-400'
                        : 'text-rose-700'
                  }`}
                >
                  {!c12Live || c12Live.chenhLech === null
                    ? `Chưa import C12 (T${selectedThangKt})`
                    : formatCurrency(c12Live.chenhLech, sep)}
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        {/* Dòng 3: Tổng hợp đối chiếu Tổng UNC - Tổng phát sinh toàn đơn vị */}
        <div
          className={`space-y-1.5 rounded-xl border px-4 py-2 text-xs shadow-sm ${
            chenhLechTongUncPs === 0 && uncDiffByReason.length === 0
              ? 'border-emerald-200 bg-emerald-50/40'
              : 'border-rose-200 bg-rose-50/50'
          }`}
        >
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2">
              <span className="font-bold text-slate-800">Tổng hợp đối chiếu toàn đơn vị:</span>
              {summary.hasTongOverride && (
                <span className="rounded bg-amber-100 px-2 py-0.5 text-[11px] font-semibold text-amber-800">
                  Đã cộng điều chỉnh số tổng
                </span>
              )}
            </div>
            <div className="flex flex-wrap items-center gap-3">
              <span className="tabular-nums text-slate-700">
                Tổng tiền UNC:{' '}
                <strong className="text-slate-900">{formatCurrency(tongTienUncDonVi, sep)}</strong> |{' '}
                Tổng phát sinh {y1}:{' '}
                <strong className="text-slate-900">{formatCurrency(tongPsY1, sep)}</strong> |{' '}
                Tổng phát sinh {y2}:{' '}
                <strong className="text-slate-900">{formatCurrency(tongPsY2, sep)}</strong>
              </span>
              <span
                className={`tabular-nums rounded-full px-2.5 py-0.5 font-bold ${
                  chenhLechTongUncPs === 0
                    ? 'bg-emerald-100 text-emerald-800'
                    : 'bg-rose-100 text-rose-800'
                }`}
              >
                Chênh lệch: {formatCurrency(chenhLechTongUncPs, sep)}
              </span>
            </div>
          </div>

          {uncDiffByReason.length > 0 && (
            <div className="flex flex-wrap items-center gap-1.5 border-t border-rose-200/70 pt-1.5 text-[11px]">
              <span className="font-semibold text-slate-700">Phân theo lý do chênh lệch:</span>
              {uncDiffByReason.map((grp) => (
                <span
                  key={grp.label}
                  className={`tabular-nums inline-flex items-center gap-1 rounded-md border px-2 py-0.5 font-semibold ${
                    grp.isMissingReason
                      ? 'border-rose-300 bg-rose-100/80 text-rose-900'
                      : 'border-amber-300 bg-white text-slate-800'
                  }`}
                >
                  <span>
                    {grp.label} ({grp.count} đợt):
                  </span>
                  <span className={grp.isMissingReason ? 'text-rose-900' : 'text-sky-900'}>
                    {grp.amount > 0 ? `+${formatCurrency(grp.amount, sep)}` : formatCurrency(grp.amount, sep)}
                  </span>
                </span>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* Tabs */}
      <div className="flex flex-wrap gap-1.5 rounded-xl border border-sky-200 bg-sky-50 px-2 py-1.5">
        {[
          { id: 'import', label: 'Import dữ liệu' },
          { id: 'dot', label: `Đợt phát sinh - thu tiền (${unit.cums.length})` },
          { id: 'csskbd', label: `CSSKBĐ (${summary.soThangDuDkCsskbd}/12 tháng)` },
          { id: 'd11', label: `Đối chiếu 2 chiều D11a-TS (${summary.d11Reconcile.items.length})` },
          { id: 'c12', label: 'Đối chiếu C12-TS' },
        ].map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => setTab(t.id as typeof tab)}
            className={`rounded-lg px-4 py-2 text-xs font-bold transition ${
              tab === t.id
                ? 'bg-sky-700 text-white shadow-sm'
                : 'text-sky-900 hover:bg-sky-100'
            }`}
          >
            {t.label}
          </button>
        ))}
      </div>

      {/* TAB 0: IMPORT DỮ LIỆU CẤP ĐƠN VỊ (Tách Chứng từ UNC & Dữ liệu Phát sinh) */}
      {tab === 'import' && (
        <UnitImportTab
          kyId={activeKy.id}
          y1={y1}
          y2={y2}
          selectedThangKt={selectedThangKt}
          unit={unit}
          liveMaDonViMoi={liveMaDonViMoi}
          liveTenDonVi={liveTenDonVi}
          editable={editable}
          separator={sep}
          activeMucDongs={activeMucDongs}
          thuLaoRules={state.thuLaoRules}
          onAppendUncs={(uncs) => appendImportedUncs(maDonVi, uncs)}
          onAppendPhatSinhs={(rows, options) => appendImportedPhatSinhRows(maDonVi, rows, options)}
          onReplaceGiamHoanTraRecoveryRows={(upgrades) =>
            replaceGiamHoanTraRecoveryRows(maDonVi, upgrades)
          }
        />
      )}

      {/* TAB 1: ĐỢT PHÁT SINH - THU TIỀN */}
      {tab === 'dot' && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap gap-2">
              {editable && (
                <>
                  <button
                    type="button"
                    onClick={handleCreateNewDot}
                    className="inline-flex items-center gap-1 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
                  >
                    <Plus className="h-4 w-4" /> Thêm đợt mới
                  </button>
                  <button
                    type="button"
                    onClick={() => setShowTongOverride((v) => !v)}
                    className="inline-flex items-center gap-1 rounded-lg border border-amber-300 bg-amber-50 px-3 py-1.5 text-xs font-semibold text-amber-800 hover:bg-amber-100"
                  >
                    <ShieldAlert className="h-4 w-4" /> Điều chỉnh số tổng
                  </button>
                </>
              )}
              {unit.cums.length > 0 && (
                <div className="inline-flex items-center gap-1.5">
                  <button
                    type="button"
                    onClick={() => {
                      const next: Record<string, boolean> = {};
                      for (const c of unit.cums) next[c.id] = true;
                      setCollapsedDotIds(next);
                    }}
                    className="rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                  >
                    Thu gọn tất cả đợt
                  </button>
                  <button
                    type="button"
                    onClick={() => setCollapsedDotIds({})}
                    className="rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
                  >
                    Mở rộng tất cả
                  </button>
                </div>
              )}
            </div>
            {summary.hasTongOverride && (
              <span className="rounded-lg bg-amber-100 px-2.5 py-1 text-xs font-semibold text-amber-800">
                Đang điều chỉnh số tổng:{' '}
                {unit.overrideTongDetail
                  ? `${unit.overrideTongDetail.reasonLabel}${unit.overrideTongDetail.reasonDetail ? ` (${unit.overrideTongDetail.reasonDetail})` : ''}`
                  : unit.overrideTongReason || 'Không có lý do'}
              </span>
            )}
          </div>

          {showTongOverride && editable && (
            <div className="overflow-hidden rounded-xl border border-amber-300 shadow-sm">
              <AdjustmentPanel
                title="Điều chỉnh bổ sung cho Số tổng toàn đơn vị"
                kyId={activeKy.id}
                y1={y1}
                y2={y2}
                separator={sep}
                mucDongs={activeMucDongs}
                reasons={reasonsByCat.override_tong}
                psTypes={activePsTypes}
                tyLeCsskbd={unit.tyLeCsskbd}
                hasExisting={summary.hasTongOverride}
                initial={
                  unit.overrideTongDetail ?? {
                    loaiPs: defaultAdjustmentLoaiPs,
                    mucDongId: orderedMucDongs[0]?.id ?? '',
                    soTheY1: 0,
                    soTheY2: 0,
                    tienDtY1: 0,
                    tienDtY2: 0,
                    soThangThuLao: 12,
                    tinhThuLao: true,
                    trichCsskbd: true,
                    reasonId: reasonsByCat.override_tong[0]?.id,
                    reasonLabel: reasonsByCat.override_tong[0]?.label ?? '',
                    reasonDetail: '',
                  }
                }
                onPreviewCalc={(draft) =>
                  calculateAdjustment(
                    draft,
                    activeKy,
                    unit.csskbdThang,
                    engineContext,
                    `${y1}-01-01`
                  )
                }
                onResolveDefaults={(loaiPs) =>
                  resolveAdjustmentDefaultFlags(loaiPs, engineContext, `${y1}-01-01`)
                }
                onApply={(draft) => {
                  updateUnitManualFields(maDonVi, {
                    overrideTongDetail: draft,
                    overrideTongP: null,
                    overrideTongQ: null,
                    overrideTongReason: `${draft.reasonLabel}${draft.reasonDetail ? `: ${draft.reasonDetail}` : ''}`,
                  });
                  setShowTongOverride(false);
                }}
                onClear={() => {
                  updateUnitManualFields(maDonVi, {
                    overrideTongDetail: undefined,
                    overrideTongP: null,
                    overrideTongQ: null,
                    overrideTongReason: undefined,
                  });
                  setShowTongOverride(false);
                }}
                onCancel={() => setShowTongOverride(false)}
              />
            </div>
          )}

          {/* ĐIỂM 9: Đợt trên cùng tổng hợp các phát sinh có HSD trong năm Y1 từ Số liệu năm trước */}
          <div className="overflow-hidden rounded-xl border border-teal-200 bg-white shadow-sm">
            <div className="flex flex-wrap items-center justify-between gap-2 bg-teal-50 px-4 py-2">
              <button
                type="button"
                onClick={() => setShowSlNamTruocBatch((v) => !v)}
                className="flex items-center gap-1.5 text-left text-xs font-bold text-teal-900"
              >
                {showSlNamTruocBatch ? (
                  <ChevronDown className="h-4 w-4" />
                ) : (
                  <ChevronRight className="h-4 w-4" />
                )}
                <span>
                  Đợt chuyển tiếp từ Số liệu năm trước (hết HSD từ năm {y1} trở đi) —{' '}
                  {slNamTruocInY1.length} dòng
                </span>
                {activeKy.slNamTruocMode === 'carry_forward' && sourceKy && (
                  <span className="rounded bg-teal-100 px-2 py-0.5 text-[11px] font-medium text-teal-800">
                    Tự động lấy từ Kỳ báo cáo năm {sourceKy.namHienTai} — Đợt đối chiếu &amp; SL năm trước
                  </span>
                )}
              </button>
              <div className="tabular-nums flex flex-wrap gap-3 text-xs text-teal-900">
                <span>
                  Tổng thẻ:{' '}
                  <strong>
                    {formatCurrency(
                      sumExact(slNamTruocInY1.map((r) => r.input.soLuong)),
                      sep
                    )}
                  </strong>
                </span>
                <span>
                  Tiền đối tượng đóng năm {y1}:{' '}
                  <strong>{formatCurrency(summary.slNamTruocDtY1, sep)}</strong>
                </span>
                <span>
                  Ngân sách nhà nước năm {y1}:{' '}
                  <strong>{formatCurrency(summary.slNamTruocNsY1, sep)}</strong>
                </span>
                <button
                  type="button"
                  onClick={() => setShowSlNamTruocBatch((v) => !v)}
                  className="rounded border border-teal-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-teal-800 hover:bg-teal-100"
                >
                  {showSlNamTruocBatch ? 'Thu gọn' : 'Mở rộng'}
                </button>
              </div>
            </div>

            {showSlNamTruocBatch && (
              <div className="overflow-x-auto">
                {slNamTruocInY1.length === 0 ? (
                  <div className="px-4 py-3 text-xs text-slate-500">
                    Đơn vị không có phát sinh năm trước chuyển sang có hạn sử dụng từ năm {y1} trở đi.
                  </div>
                ) : (
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-teal-100 bg-slate-50 text-slate-600">
                        <th className="p-2">Năm / Tháng / Đợt phát sinh</th>
                        <th className="p-2">Loại phát sinh</th>
                        <th className="p-2">Mức đóng</th>
                        <th className="p-2 text-right">Số lượng thẻ</th>
                        <th className="p-2">Từ tháng / năm → Đến tháng / năm</th>
                        <th className="p-2 text-right">Số tháng năm {y1}</th>
                        <th className="p-2 text-right">Tiền đối tượng đóng năm {y1}</th>
                        <th className="p-2 text-right">Ngân sách nhà nước năm {y1}</th>
                      </tr>
                    </thead>
                    <tbody>
                      {slNamTruocInY1.map((r) => {
                        const nsY1 =
                          r.thangY1 *
                          (r.mucDong.donGiaNsTw + r.mucDong.donGiaNsDp) *
                          r.input.soLuong;
                        return (
                          <tr key={r.id} className="border-b border-slate-100">
                            <td className="p-2 font-mono">
                              {r.input.namPs}.{r.input.thangPs}.{r.input.dotPs}
                            </td>
                            <td className="p-2">{r.input.loaiPs}</td>
                            <td className="tabular-nums p-2">
                              {formatCurrency(r.mucDong.donGiaDt, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right font-semibold">
                              {formatCurrency(r.input.soLuong, sep)}
                            </td>
                            <td className="p-2">
                              {r.input.tuThang}/{r.input.tuNam} → {r.input.denThang}/{r.input.denNam}
                            </td>
                            <td className="tabular-nums p-2 text-right">{r.thangY1}</td>
                            <td className="tabular-nums p-2 text-right font-semibold">
                              {formatCurrency(r.tienDtY1Only, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right">
                              {formatCurrency(nsY1, sep)}
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                )}
              </div>
            )}
          </div>

          {/* Danh sách các Đợt phát sinh - thu tiền trong kỳ */}
          {unit.cums.length === 0 ? (
            <div className="rounded-xl border border-dashed border-slate-300 bg-white p-8 text-center text-sm text-slate-500">
              Đơn vị chưa có đợt phát sinh nào trong năm {y1}. Hãy bấm{' '}
              <strong>“Thêm đợt mới”</strong>.
            </div>
          ) : (
            unit.cums.map((dot, cIdx) => {
              const dotCalc = summary.cums[cIdx];
              const diffUnc = dotCalc?.chenhLechUnc ?? 0;
              const isMatched = diffUnc === 0;
              const isEditingOverride = editingDotId === dot.id;
              const isCollapsed = Boolean(collapsedDotIds[dot.id]);
              const theTheoHsdMap = new Map<number, number>();
              for (const r of dotCalc?.rows ?? []) {
                if (r.tongSoThang <= 0) continue;
                theTheoHsdMap.set(
                  r.tongSoThang,
                  (theTheoHsdMap.get(r.tongSoThang) ?? 0) + r.input.soLuong
                );
              }
              const hsdStatsEntries = Array.from(theTheoHsdMap.entries())
                .filter(([, soThe]) => soThe !== 0)
                .sort((a, b) => b[0] - a[0]);
              const hsdStatsText =
                hsdStatsEntries.length > 0
                  ? hsdStatsEntries
                      .map(([soThang, soThe]) => `${formatCurrency(soThe, sep)} thẻ ${soThang} tháng`)
                      .join(', ')
                  : '0 thẻ';

              return (
                <div
                  key={dot.id}
                  className={`overflow-hidden rounded-xl border-2 bg-white shadow-sm ${
                    isMatched ? 'border-emerald-500' : 'border-rose-500'
                  }`}
                >
                  {/* Header đợt */}
                  <div
                    className={`flex flex-wrap items-center justify-between gap-2 px-4 py-2 ${
                      !isCollapsed ? 'border-b ' : ''
                    }${
                      isMatched
                        ? 'border-emerald-200 bg-emerald-50/40'
                        : 'border-rose-200 bg-rose-50/50'
                    }`}
                  >
                    <div className="flex flex-wrap items-center gap-2 text-xs">
                      <button
                        type="button"
                        onClick={() => toggleDotCollapse(dot.id)}
                        title={isCollapsed ? `Mở rộng Đợt #${dot.stt}` : `Thu gọn Đợt #${dot.stt}`}
                        className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 font-bold text-white hover:bg-sky-800"
                      >
                        {isCollapsed ? (
                          <ChevronRight className="h-3.5 w-3.5" />
                        ) : (
                          <ChevronDown className="h-3.5 w-3.5" />
                        )}
                        <span>Đợt #{dot.stt}</span>
                      </button>
                      <span className="font-semibold text-slate-800">{hsdStatsText}</span>
                      {dot.isOverride && (
                        <span className="rounded bg-amber-100 px-2 py-0.5 font-semibold text-amber-800">
                          Đã điều chỉnh số liệu đợt: {dot.overrideReason}
                        </span>
                      )}
                      {isCollapsed && !isMatched && dot.chenhLechReason && (
                        <span className="rounded bg-rose-100 px-2 py-0.5 text-[11px] font-semibold text-rose-800">
                          Lý do: {dot.chenhLechReason}
                        </span>
                      )}
                    </div>

                    <div className="flex flex-wrap items-center gap-3 text-xs">
                      <span className="tabular-nums text-slate-600">
                        Tiền UNC:{' '}
                        <strong>{formatCurrency(dotCalc?.tongTienUnc ?? 0, sep)}</strong> |{' '}
                        Phát sinh {y1}:{' '}
                        <strong>{formatCurrency(dotCalc?.effectiveP ?? 0, sep)}</strong> |{' '}
                        Phát sinh {y2}:{' '}
                        <strong>{formatCurrency(dotCalc?.effectiveQ ?? 0, sep)}</strong>
                      </span>
                      <span
                        className={`tabular-nums rounded-full px-2.5 py-0.5 font-bold ${
                          isMatched
                            ? 'bg-emerald-100 text-emerald-800'
                            : 'bg-rose-100 text-rose-800'
                        }`}
                      >
                        Chênh lệch: {formatCurrency(diffUnc, sep)}
                      </span>
                      <button
                        type="button"
                        onClick={() => toggleDotCollapse(dot.id)}
                        className="rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                      >
                        {isCollapsed ? 'Mở rộng' : 'Thu gọn'}
                      </button>
                      {editable && (
                        <div className="flex items-center gap-1">
                          <button
                            type="button"
                            disabled={cIdx === 0}
                            onClick={() => moveCum(maDonVi, dot.id, 'up')}
                            title="Đưa đợt lên trên"
                            className="rounded border border-slate-200 bg-white p-1 text-slate-600 hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-40"
                          >
                            <ArrowUp className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            disabled={cIdx === unit.cums.length - 1}
                            onClick={() => moveCum(maDonVi, dot.id, 'down')}
                            title="Đưa đợt xuống dưới"
                            className="rounded border border-slate-200 bg-white p-1 text-slate-600 hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-40"
                          >
                            <ArrowDown className="h-3.5 w-3.5" />
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              setEditingDotId(isEditingOverride ? null : dot.id)
                            }
                            className="rounded border border-amber-300 bg-white px-2.5 py-0.5 text-[11px] font-semibold text-amber-800 hover:bg-amber-50"
                          >
                            Điều chỉnh số liệu đợt
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              askConfirm(
                                {
                                  title: 'Xóa đợt phát sinh',
                                  message: `Bạn có chắc chắn muốn xóa Đợt #${dot.stt} cùng toàn bộ chứng từ UNC và dòng phát sinh bên trong?`,
                                },
                                () => deleteCum(maDonVi, dot.id)
                              )
                            }
                            className="rounded p-1 text-rose-600 hover:bg-rose-50"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      )}
                    </div>

                    {/* Khu vực nhập lý do chênh lệch gọn gàng ngay dưới số liệu chênh lệch */}
                    {!isCollapsed && (!isMatched || dot.chenhLechReason) && (
                      <div className="mt-1.5 flex w-full flex-wrap items-center justify-end gap-1.5 border-t border-slate-200/70 pt-1.5 text-[11px]">
                        <span className="font-semibold text-rose-700">Lý do chênh lệch:</span>
                        <select
                          disabled={!editable}
                          value={
                            dot.chenhLechReasonId ??
                            reasonsByCat.chenh_lech_dot.find(
                              (r) => r.label === dot.chenhLechReason
                            )?.id ??
                            ''
                          }
                          onChange={(e) => {
                            const found = reasonsByCat.chenh_lech_dot.find(
                              (r) => r.id === e.target.value
                            );
                            upsertCum(maDonVi, {
                              ...dot,
                              chenhLechReasonId: found?.id,
                              chenhLechReason: found?.label,
                            });
                          }}
                          className="rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px]"
                        >
                          <option value="">-- Chọn lý do chênh lệch --</option>
                          {reasonsByCat.chenh_lech_dot.map((r) => (
                            <option key={r.id} value={r.id}>
                              {r.label}
                              {r.requireDetail ? ' *' : ''}
                            </option>
                          ))}
                        </select>
                        {reasonsByCat.chenh_lech_dot.find(
                          (r) =>
                            r.id === dot.chenhLechReasonId ||
                            r.label === dot.chenhLechReason
                        )?.requireDetail && (
                          <input
                            disabled={!editable}
                            value={dot.chenhLechDetail ?? ''}
                            onChange={(e) =>
                              upsertCum(maDonVi, {
                                ...dot,
                                chenhLechDetail: e.target.value,
                              })
                            }
                            placeholder="Nhập chi tiết lý do (bắt buộc)..."
                            className={`w-56 rounded border bg-white px-2 py-0.5 text-[11px] ${
                              !dot.chenhLechDetail?.trim()
                                ? 'border-rose-400'
                                : 'border-slate-300'
                            }`}
                          />
                        )}
                      </div>
                    )}
                  </div>

                  {/* Khung Điều chỉnh số liệu đợt (đầy đủ nút Áp dụng, Xóa điều chỉnh, Hủy) */}
                  {!isCollapsed && (
                    <>
                  {isEditingOverride && editable && (
                    <AdjustmentPanel
                      title={`Điều chỉnh bổ sung cho Đợt #${dot.stt}`}
                      kyId={activeKy.id}
                      y1={y1}
                      y2={y2}
                      separator={sep}
                      mucDongs={activeMucDongs}
                      reasons={reasonsByCat.override_dot}
                      psTypes={activePsTypes}
                      tyLeCsskbd={unit.tyLeCsskbd}
                      hasExisting={Boolean(dot.isOverride)}
                      initial={
                        dot.overrideDetail ?? {
                          loaiPs: defaultAdjustmentLoaiPs,
                          mucDongId:
                            dot.phatSinhs[0]?.mucDongId ?? orderedMucDongs[0]?.id ?? '',
                          soTheY1: 0,
                          soTheY2: 0,
                          tienDtY1: 0,
                          tienDtY2: 0,
                          soThangThuLao: 12,
                          tinhThuLao: true,
                          trichCsskbd: true,
                          reasonId: reasonsByCat.override_dot[0]?.id,
                          reasonLabel: reasonsByCat.override_dot[0]?.label ?? '',
                          reasonDetail: '',
                        }
                      }
                      onPreviewCalc={(draft) =>
                        calculateAdjustment(
                          draft,
                          activeKy,
                          unit.csskbdThang,
                          engineContext,
                          dot.uncs[0]?.ngayUnc ?? `${y1}-01-01`
                        )
                      }
                      onResolveDefaults={(loaiPs) =>
                        resolveAdjustmentDefaultFlags(
                          loaiPs,
                          engineContext,
                          dot.uncs[0]?.ngayUnc ?? `${y1}-01-01`
                        )
                      }
                      onApply={(draft) => {
                        upsertCum(maDonVi, {
                          ...dot,
                          isOverride: true,
                          overrideDetail: draft,
                          overrideP: null,
                          overrideQ: null,
                          overrideReason: `${draft.reasonLabel}${draft.reasonDetail ? `: ${draft.reasonDetail}` : ''}`,
                        });
                        setEditingDotId(null);
                      }}
                      onClear={() => {
                        upsertCum(maDonVi, {
                          ...dot,
                          isOverride: false,
                          overrideDetail: undefined,
                          overrideP: null,
                          overrideQ: null,
                          overrideReason: undefined,
                        });
                        setEditingDotId(null);
                      }}
                      onCancel={() => setEditingDotId(null)}
                    />
                  )}

                  {/* Danh sách UNC trong đợt (Số tiền UNC có dấu ngăn cách 3 số hàng nghìn) */}
                  <div className="border-b border-slate-100 bg-slate-50/40 px-4 py-2">
                    <div className="mb-1.5 flex items-center justify-between text-[11px] font-bold uppercase text-slate-500">
                      <span>Chứng từ UNC ({dot.uncs.length})</span>
                      {editable && (
                        <div className="flex flex-wrap items-center gap-3">
                          <button
                            type="button"
                            disabled={totalUncCount - dot.uncs.length <= 0}
                            title={
                              totalUncCount - dot.uncs.length > 0
                                ? 'Chọn chứng từ UNC đang ở các đợt khác để chuyển vào đợt này'
                                : 'Không có chứng từ UNC nào ở các đợt khác'
                            }
                            onClick={() => setUncPickerDotId(dot.id)}
                            className="text-teal-700 hover:underline disabled:cursor-not-allowed disabled:text-slate-400 disabled:no-underline"
                          >
                            + Chọn UNC từ đợt khác
                            {totalUncCount - dot.uncs.length > 0
                              ? ` (${totalUncCount - dot.uncs.length})`
                              : ''}
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              const newUnc: UncInput = {
                                id: `unc_${Date.now().toString(36)}`,
                                soUnc: '',
                                soTienUnc: 0,
                                ngayUnc: `${y1}-01-15`,
                                loaiUnc: 'Thu',
                              };
                              upsertCum(maDonVi, {
                                ...dot,
                                uncs: [...dot.uncs, newUnc],
                              });
                              startEditUnc(dot.id, newUnc);
                            }}
                            className="text-sky-700 hover:underline"
                          >
                            + Thêm UNC mới
                          </button>
                        </div>
                      )}
                    </div>
                    <div className="flex flex-wrap gap-2">
                      {dot.uncs.map((u, uIdx) => {
                        const isEditingUnc =
                          editable && editingUnc?.cumId === dot.id && editingUnc.uncId === u.id;
                        return (
                          <div
                            key={u.id}
                            className={`flex flex-wrap items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs ${
                              isEditingUnc
                                ? 'border-sky-300 bg-sky-50/40'
                                : 'border-slate-200 bg-white'
                            }`}
                          >
                            {isEditingUnc ? (
                              <>
                                <input
                                  type="text"
                                  value={editingUnc.soUnc}
                                  onChange={(e) =>
                                    setEditingUnc((cur) =>
                                      cur ? { ...cur, soUnc: e.target.value } : null
                                    )
                                  }
                                  placeholder="Số UNC"
                                  title="Số UNC (định dạng văn bản, giữ nguyên số 0 ở đầu)"
                                  className="w-28 rounded border border-sky-400 bg-white px-2 py-0.5 font-mono text-xs"
                                />
                                <input
                                  type="text"
                                  value={editingUnc.soTienUnc}
                                  onChange={(e) =>
                                    setEditingUnc((cur) =>
                                      cur ? { ...cur, soTienUnc: e.target.value } : null
                                    )
                                  }
                                  placeholder="Số tiền UNC"
                                  className="tabular-nums w-32 rounded border border-sky-400 bg-white px-2 py-0.5 text-right font-semibold"
                                />
                                <input
                                  type="text"
                                  value={editingUnc.ngayUnc}
                                  onChange={(e) =>
                                    setEditingUnc((cur) =>
                                      cur ? { ...cur, ngayUnc: e.target.value } : null
                                    )
                                  }
                                  placeholder="dd/mm/yyyy"
                                  title="Ngày UNC theo định dạng dd/mm/yyyy (VD: 25/12/2026)"
                                  className="w-28 rounded border border-sky-400 bg-white px-2 py-0.5 font-mono text-xs"
                                />
                                <select
                                  value={editingUnc.loaiUnc}
                                  onChange={(e) =>
                                    setEditingUnc((cur) =>
                                      cur
                                        ? { ...cur, loaiUnc: e.target.value as LoaiUnc }
                                        : null
                                    )
                                  }
                                  className="rounded border border-sky-400 bg-white px-1.5 py-0.5"
                                >
                                  {activeUncTypes.map((opt) => (
                                    <option key={opt.id} value={opt.tenLoai}>
                                      {opt.tenLoai}
                                    </option>
                                  ))}
                                  {!activeUncTypes.some((t) => t.tenLoai === editingUnc.loaiUnc) && (
                                    <option value={editingUnc.loaiUnc}>{editingUnc.loaiUnc}</option>
                                  )}
                                </select>
                                <button
                                  type="button"
                                  onClick={() => saveEditUnc(dot, uIdx)}
                                  className="inline-flex items-center gap-0.5 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                >
                                  <Check className="h-3 w-3" /> Lưu
                                </button>
                                <button
                                  type="button"
                                  onClick={() => {
                                    setEditingUnc(null);
                                    setUncEditError(null);
                                  }}
                                  className="inline-flex items-center gap-0.5 rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                >
                                  <X className="h-3 w-3" /> Hủy
                                </button>
                              </>
                            ) : (
                              <>
                                {u.soUnc ? (
                                  <span className="font-mono font-semibold text-slate-800">
                                    {u.soUnc}
                                  </span>
                                ) : (
                                  <span className="italic text-slate-400">Chưa có số UNC</span>
                                )}
                                <span className="text-slate-300">•</span>
                                <span className="tabular-nums font-bold text-slate-900">
                                  {formatCurrency(u.soTienUnc, sep)}
                                </span>
                                <span className="text-slate-300">•</span>
                                <span className="font-mono text-slate-600">{formatDateVi(u.ngayUnc)}</span>
                                <span className="rounded bg-slate-100 px-1.5 py-0.5 text-[11px] font-medium text-slate-700">
                                  {u.loaiUnc}
                                </span>
                                {editable && (
                                  <>
                                    <button
                                      type="button"
                                      onClick={() => startEditUnc(dot.id, u)}
                                      className="inline-flex items-center gap-0.5 rounded border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                    >
                                      <Pencil className="h-3 w-3" /> Sửa
                                    </button>
                                    {unit.cums.length > 1 && (
                                      <select
                                        value=""
                                        title="Chuyển chứng từ UNC sang đợt khác"
                                        onChange={(e) => {
                                          if (e.target.value) {
                                            moveUncToCum(maDonVi, dot.id, u.id, e.target.value);
                                          }
                                        }}
                                        className="rounded border border-sky-200 bg-sky-50/70 px-1.5 py-0.5 text-[11px] font-medium text-sky-800 hover:bg-sky-100"
                                      >
                                        <option value="">Chuyển đợt...</option>
                                        {unit.cums
                                          .filter((c) => c.id !== dot.id)
                                          .map((c) => (
                                            <option key={c.id} value={c.id}>
                                              → Đợt #{c.stt}
                                            </option>
                                          ))}
                                      </select>
                                    )}
                                    <button
                                      type="button"
                                      onClick={() =>
                                        askConfirm(
                                          {
                                            title: 'Xóa chứng từ UNC',
                                            message: `Bạn có chắc chắn muốn xóa chứng từ UNC (${u.soUnc ? `số ${u.soUnc}, ` : ''}${formatCurrency(u.soTienUnc, sep)}, ngày ${formatDateVi(u.ngayUnc)})?`,
                                          },
                                          () =>
                                            upsertCum(maDonVi, {
                                              ...dot,
                                              uncs: dot.uncs.filter((_, i) => i !== uIdx),
                                            })
                                        )
                                      }
                                      className="text-rose-500 hover:text-rose-700"
                                    >
                                      <Trash2 className="h-3.5 w-3.5" />
                                    </button>
                                  </>
                                )}
                              </>
                            )}
                          </div>
                        );
                      })}
                    </div>
                    {editingUnc?.cumId === dot.id && uncEditError && (
                      <div className="mt-2 rounded border border-rose-200 bg-rose-50 px-3 py-1.5 text-xs font-semibold text-rose-700">
                        {uncEditError}
                      </div>
                    )}
                  </div>

                  {/* Bảng các đợt phát sinh — Tiêu đề đầy đủ không viết tắt */}
                  <div className="overflow-x-auto">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead>
                        <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                          <th rowSpan={2} className="border-r border-slate-200 p-2 align-middle">
                            Năm / Tháng / Đợt
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 align-middle">
                            Loại phát sinh
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 align-middle">
                            Mức đóng
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 text-right align-middle">
                            Số lượng
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 align-middle">
                            Từ tháng / Từ năm
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 align-middle">
                            Đến tháng / Đến năm
                          </th>
                          <th
                            colSpan={2}
                            className="border-b border-r border-slate-200 bg-sky-50/60 px-2 py-1 text-center font-bold text-sky-900"
                          >
                            Tiền đối tượng đóng
                          </th>
                          <th
                            colSpan={2}
                            className="border-b border-r border-slate-200 bg-teal-50/60 px-2 py-1 text-center font-bold text-teal-900"
                          >
                            Ngân sách nhà nước hỗ trợ
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 text-right align-middle">
                            Thù lao
                          </th>
                          <th rowSpan={2} className="border-r border-slate-200 p-2 text-right align-middle">
                            CSSKBĐ
                          </th>
                          <th rowSpan={2} className="p-2 align-middle">
                            Không chi thù lao
                          </th>
                          {editable && (
                            <th rowSpan={2} className="border-l border-slate-200 p-2 text-right align-middle">
                              Thao tác
                            </th>
                          )}
                        </tr>
                        <tr className="border-b border-slate-200 bg-slate-50 text-[11px] text-slate-600">
                          <th className="border-r border-slate-200 bg-sky-50/40 px-2 py-1 text-right">
                            HSD năm {y1}
                          </th>
                          <th className="border-r border-slate-200 bg-sky-50/40 px-2 py-1 text-right">
                            HSD năm {y2}
                          </th>
                          <th className="border-r border-slate-200 bg-teal-50/40 px-2 py-1 text-right">
                            HSD năm {y1}
                          </th>
                          <th className="border-r border-slate-200 bg-teal-50/40 px-2 py-1 text-right">
                            HSD năm {y2}
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {dot.phatSinhs.map((ps, pIdx) => {
                          const calc = dotCalc?.rows[pIdx];
                          const csskbdRow = roundDownToZero(
                            new Decimal(calc?.canCuCsskbdY1 ?? 0).times(unit.tyLeCsskbd),
                            0
                          );
                          const isEditing =
                            editable && editingPs?.cumId === dot.id && editingPs.psId === ps.id;
                          const mdObj = activeMucDongs.find((m) => m.id === ps.mucDongId);
                          const reasonSelected = isEditing
                            ? editingPs.lyDoKhongChi ??
                              reasonsByCat.khong_chi_thu_lao[0]?.label ??
                              ''
                            : ps.lyDoKhongChi;

                          return (
                            <tr
                              key={ps.id}
                              className={`border-b border-slate-100 ${
                                isEditing ? 'bg-sky-50/40' : 'hover:bg-slate-50/60'
                              }`}
                            >
                              <td className="p-1.5">
                                {isEditing ? (
                                  <div className="flex gap-1">
                                    <input
                                      type="text"
                                      value={editingPs.namPs}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, namPs: e.target.value } : null
                                        )
                                      }
                                      title="Năm phát sinh"
                                      className="w-14 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                    <input
                                      type="text"
                                      value={editingPs.thangPs}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, thangPs: e.target.value } : null
                                        )
                                      }
                                      title="Tháng phát sinh"
                                      className="w-10 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                    <input
                                      type="text"
                                      value={editingPs.dotPs}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, dotPs: e.target.value } : null
                                        )
                                      }
                                      title="Đợt phát sinh"
                                      className="w-10 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                  </div>
                                ) : (
                                  <span className="font-mono font-medium text-slate-800">
                                    {ps.namPs}.{String(ps.thangPs).padStart(2, '0')}.{ps.dotPs}
                                  </span>
                                )}
                              </td>
                              <td className="p-1.5">
                                {isEditing ? (
                                  <select
                                    value={editingPs.loaiPs}
                                    onChange={(e) =>
                                      setEditingPs((cur) =>
                                        cur
                                          ? { ...cur, loaiPs: e.target.value as LoaiPhatSinh }
                                          : null
                                      )
                                    }
                                    className="rounded border border-sky-400 bg-white px-1.5 py-0.5"
                                  >
                                    {activePsTypes.map((opt) => (
                                      <option key={opt.id} value={opt.tenLoai}>
                                        {opt.tenLoai}
                                      </option>
                                    ))}
                                    {!activePsTypes.some((t) => t.tenLoai === editingPs.loaiPs) && (
                                      <option value={editingPs.loaiPs}>{editingPs.loaiPs}</option>
                                    )}
                                  </select>
                                ) : (
                                  <span className="text-slate-800">{ps.loaiPs}</span>
                                )}
                              </td>
                              <td className="p-1.5">
                                {isEditing ? (
                                  <select
                                    value={editingPs.mucDongId}
                                    onChange={(e) =>
                                      setEditingPs((cur) =>
                                        cur ? { ...cur, mucDongId: e.target.value } : null
                                      )
                                    }
                                    className="rounded border border-sky-400 bg-white px-1.5 py-0.5"
                                  >
                                    <MucDongOptions
                                      mucDongs={activeMucDongs}
                                      kyId={activeKy.id}
                                      y1={y1}
                                      separator={sep}
                                    />
                                  </select>
                                ) : (
                                  <span className="text-slate-700">
                                    {mdObj
                                      ? `${formatCurrency(mdObj.donGiaDt, sep)} (${Math.round(mdObj.tyLeDt * 100)}%)`
                                      : '—'}
                                  </span>
                                )}
                              </td>
                              <td className="p-1.5 text-right">
                                {isEditing ? (
                                  <input
                                    type="text"
                                    value={editingPs.soLuong}
                                    onChange={(e) =>
                                      setEditingPs((cur) =>
                                        cur ? { ...cur, soLuong: e.target.value } : null
                                      )
                                    }
                                    className="tabular-nums w-16 rounded border border-sky-400 bg-white px-1.5 py-0.5 text-right font-semibold"
                                  />
                                ) : (
                                  <span className="tabular-nums font-semibold text-slate-900">
                                    {formatCurrency(ps.soLuong, sep)}
                                  </span>
                                )}
                              </td>
                              <td className="p-1.5">
                                {isEditing ? (
                                  <div className="flex gap-1">
                                    <input
                                      type="text"
                                      value={editingPs.tuThang}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, tuThang: e.target.value } : null
                                        )
                                      }
                                      className="w-10 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                    <input
                                      type="text"
                                      value={editingPs.tuNam}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, tuNam: e.target.value } : null
                                        )
                                      }
                                      className="w-14 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                  </div>
                                ) : (
                                  <span className="font-mono text-slate-700">
                                    {ps.tuThang}/{ps.tuNam}
                                  </span>
                                )}
                              </td>
                              <td className="p-1.5">
                                {isEditing ? (
                                  <div className="flex gap-1">
                                    <input
                                      type="text"
                                      value={editingPs.denThang}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, denThang: e.target.value } : null
                                        )
                                      }
                                      className="w-10 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                    <input
                                      type="text"
                                      value={editingPs.denNam}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur ? { ...cur, denNam: e.target.value } : null
                                        )
                                      }
                                      className="w-14 rounded border border-sky-400 bg-white px-1 py-0.5 text-center"
                                    />
                                  </div>
                                ) : (
                                  <span className="font-mono text-slate-700">
                                    {ps.denThang}/{ps.denNam}
                                  </span>
                                )}
                              </td>
                              <td className="tabular-nums bg-slate-50/70 p-1.5 text-right font-medium">
                                {formatCurrency(calc?.tienDtGopY1 ?? 0, sep)}
                              </td>
                              <td className="tabular-nums bg-slate-50/70 p-1.5 text-right font-medium">
                                {formatCurrency(calc?.tienDtGopY2 ?? 0, sep)}
                              </td>
                              <td className="tabular-nums bg-slate-50/70 p-1.5 text-right text-slate-600">
                                {formatCurrency(calc?.tienNsTongGopY1 ?? 0, sep)}
                              </td>
                              <td className="tabular-nums bg-slate-50/70 p-1.5 text-right text-slate-600">
                                {formatCurrency(calc?.tienNsTongGopY2 ?? 0, sep)}
                              </td>
                              <td className="tabular-nums bg-slate-50/70 p-1.5 text-right font-semibold text-slate-900">
                                {isEditing ? (
                                  (() => {
                                    const editYm = `${editingPs.namPs.trim()}-${editingPs.thangPs.trim().padStart(2, '0')}`;
                                    const showRecoverySelect =
                                      isPhatSinhGiamHoanTra(
                                        editingPs.loaiPs,
                                        state.phatSinhTypes
                                      ) &&
                                      /^\d{4}-(0[1-9]|1[0-2])$/.test(editYm) &&
                                      isGiamHoanTraDeducted(state.thuLaoRules, editYm) &&
                                      !editingPs.khongChiThuLao;
                                    return showRecoverySelect ? (
                                      <select
                                        value={editingPs.thuLaoGocRuleId}
                                        onChange={(e) =>
                                          setEditingPs((cur) =>
                                            cur ? { ...cur, thuLaoGocRuleId: e.target.value } : null
                                          )
                                        }
                                        title="Chọn mức thù lao thu hồi theo đợt tăng gốc"
                                        className="max-w-[170px] rounded border border-sky-400 bg-white px-1 py-0.5 text-[11px] font-medium text-slate-800"
                                      >
                                        <option value="">Mặc định theo tháng giảm</option>
                                        {state.thuLaoRules.map((rule) => (
                                          <option key={rule.id} value={rule.id}>
                                            {formatThuLaoRuleOptionLabel(rule)}
                                          </option>
                                        ))}
                                      </select>
                                    ) : (
                                      <span>{formatCurrency(calc?.thuLaoTinhToan ?? 0, sep)}</span>
                                    );
                                  })()
                                ) : (
                                  <>
                                    <div>{formatCurrency(calc?.thuLaoTinhToan ?? 0, sep)}</div>
                                    {calc &&
                                      !ps.khongChiThuLao &&
                                      calc.khauTruGiamHoanTra &&
                                      isPhatSinhGiamHoanTra(ps.loaiPs, state.phatSinhTypes) &&
                                      (ps.thuLaoGocRuleId && thuLaoRuleMap.get(ps.thuLaoGocRuleId) ? (
                                        <div className="mt-0.5 text-[10px] font-medium text-sky-700">
                                          {formatThuLaoRuleShortBadge(
                                            thuLaoRuleMap.get(ps.thuLaoGocRuleId)!
                                          )}
                                        </div>
                                      ) : calc.isMissingThuLaoGoc ? (
                                        <div className="mt-0.5">
                                          <span
                                            className="inline-block rounded bg-amber-100 px-1 py-0.5 text-[10px] font-medium text-amber-800"
                                            title="Dòng Giảm hoàn trả thuộc giai đoạn thu hồi nhưng chưa xác định mức thù lao gốc (đang tạm tính theo mức tháng giảm). Bấm Sửa, Tách hoặc Cập nhật ở Tab Import."
                                          >
                                            Tạm tính {formatThuLaoPercent(calc.tyLeThuLao)} — chưa rõ gốc
                                          </span>
                                        </div>
                                      ) : null)}
                                  </>
                                )}
                              </td>
                              <td className="tabular-nums bg-slate-50/70 p-1.5 text-right font-semibold text-slate-900">
                                {formatCurrency(csskbdRow, sep)}
                              </td>
                              <td className="p-1.5">
                                {isEditing ? (
                                  <div className="flex items-center gap-1">
                                    <input
                                      type="checkbox"
                                      checked={editingPs.khongChiThuLao}
                                      onChange={(e) =>
                                        setEditingPs((cur) =>
                                          cur
                                            ? {
                                                ...cur,
                                                khongChiThuLao: e.target.checked,
                                                lyDoKhongChi: e.target.checked
                                                  ? cur.lyDoKhongChi ??
                                                    reasonsByCat.khong_chi_thu_lao[0]?.label ??
                                                    'Tặng thẻ'
                                                  : undefined,
                                              }
                                            : null
                                        )
                                      }
                                    />
                                    {editingPs.khongChiThuLao && (
                                      <div className="flex flex-wrap items-center gap-1">
                                        <select
                                          value={reasonSelected ?? ''}
                                          onChange={(e) =>
                                            setEditingPs((cur) =>
                                              cur
                                                ? {
                                                    ...cur,
                                                    lyDoKhongChi: e.target.value as LyDoKhongChiThuLao,
                                                  }
                                                : null
                                            )
                                          }
                                          className="rounded border border-sky-400 bg-white px-1 py-0.5 text-[11px]"
                                        >
                                          {reasonsByCat.khong_chi_thu_lao.map((r) => (
                                            <option key={r.id} value={r.label}>
                                              {r.label}
                                              {r.requireDetail ? ' *' : ''}
                                            </option>
                                          ))}
                                        </select>
                                        {reasonsByCat.khong_chi_thu_lao.find(
                                          (r) => r.label === reasonSelected
                                        )?.requireDetail && (
                                          <input
                                            value={editingPs.chiTietKhongChi}
                                            onChange={(e) =>
                                              setEditingPs((cur) =>
                                                cur ? { ...cur, chiTietKhongChi: e.target.value } : null
                                              )
                                            }
                                            placeholder="Chi tiết bắt buộc..."
                                            className={`w-28 rounded border bg-white px-1 py-0.5 text-[11px] ${
                                              !editingPs.chiTietKhongChi.trim()
                                                ? 'border-rose-400'
                                                : 'border-sky-400'
                                            }`}
                                          />
                                        )}
                                      </div>
                                    )}
                                  </div>
                                ) : ps.khongChiThuLao ? (
                                  <span className="inline-block rounded bg-amber-50 px-1.5 py-0.5 text-[11px] font-medium text-amber-800">
                                    {ps.lyDoKhongChi ?? 'Không chi'}
                                    {ps.chiTietKhongChi ? ` (${ps.chiTietKhongChi})` : ''}
                                  </span>
                                ) : (
                                  <span className="text-slate-400">—</span>
                                )}
                              </td>
                              {editable && (
                                <td className="p-1.5 text-right">
                                  {isEditing ? (
                                    <div className="inline-flex items-center justify-end gap-1">
                                      <button
                                        type="button"
                                        onClick={() => saveEditPs(dot, pIdx)}
                                        className="inline-flex items-center gap-0.5 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                      >
                                        <Check className="h-3 w-3" /> Lưu
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setEditingPs(null);
                                          setPsEditError(null);
                                        }}
                                        className="inline-flex items-center gap-0.5 rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                                      >
                                        <X className="h-3 w-3" /> Hủy
                                      </button>
                                    </div>
                                  ) : (
                                    <div className="flex items-center justify-end gap-1.5">
                                      <button
                                        type="button"
                                        onClick={() => startEditPs(dot.id, ps)}
                                        className="inline-flex items-center gap-0.5 rounded border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                      >
                                        <Pencil className="h-3 w-3" /> Sửa
                                      </button>
                                      {isPhatSinhGiamHoanTra(ps.loaiPs, state.phatSinhTypes) &&
                                        Boolean(calc?.khauTruGiamHoanTra) &&
                                        Math.abs(ps.soLuong) >= 2 && (
                                          <button
                                            type="button"
                                            onClick={() =>
                                              setSplitPsState({
                                                cumId: dot.id,
                                                ps,
                                                remainRuleId: ps.thuLaoGocRuleId ?? '',
                                                splitCount: '1',
                                                splitRuleId:
                                                  ps.thuLaoGocRuleId ??
                                                  state.thuLaoRules[0]?.id ??
                                                  '',
                                                error: null,
                                              })
                                            }
                                            title="Tách dòng Giảm hoàn trả thành 2 mức thù lao khác nhau"
                                            className="inline-flex items-center gap-0.5 rounded border border-amber-300 bg-amber-50 px-2 py-0.5 text-[11px] font-semibold text-amber-800 hover:bg-amber-100"
                                          >
                                            <Split className="h-3 w-3" /> Tách
                                          </button>
                                        )}
                                      {unit.cums.length > 1 && (
                                        <select
                                          value=""
                                          title="Chuyển dòng phát sinh sang đợt khác"
                                          onChange={(e) => {
                                            if (e.target.value) {
                                              movePhatSinhToCum(maDonVi, dot.id, ps.id, e.target.value);
                                            }
                                          }}
                                          className="rounded border border-sky-200 bg-sky-50/70 px-1.5 py-0.5 text-[11px] font-medium text-sky-800 hover:bg-sky-100"
                                        >
                                          <option value="">Chuyển...</option>
                                          {unit.cums
                                            .filter((c) => c.id !== dot.id)
                                            .map((c) => (
                                              <option key={c.id} value={c.id}>
                                                → Đợt #{c.stt}
                                              </option>
                                            ))}
                                        </select>
                                      )}
                                      <button
                                        type="button"
                                        onClick={() =>
                                          askConfirm(
                                            {
                                              title: 'Xóa dòng phát sinh',
                                              message: `Bạn có chắc chắn muốn xóa dòng phát sinh ${ps.namPs}.${ps.thangPs}.${ps.dotPs} (${ps.loaiPs}, ${formatCurrency(ps.soLuong, sep)} thẻ)?`,
                                            },
                                            () =>
                                              upsertCum(maDonVi, {
                                                ...dot,
                                                phatSinhs: dot.phatSinhs.filter((_, i) => i !== pIdx),
                                              })
                                          )
                                        }
                                        className="text-rose-500 hover:text-rose-700"
                                      >
                                        <Trash2 className="h-3.5 w-3.5" />
                                      </button>
                                    </div>
                                  )}
                                </td>
                              )}
                            </tr>
                          );
                        })}
                        {dotCalc?.overrideCalc && (
                          <tr className="border-b border-amber-200 bg-amber-50/70 text-xs font-semibold text-amber-900">
                            <td className="p-2 font-mono">ĐIỀU CHỈNH</td>
                            <td className="p-2">Điều chỉnh số liệu đợt</td>
                            <td className="p-2">
                              {formatCurrency(
                                activeMucDongs.find(
                                  (m) => m.id === dotCalc.overrideCalc?.input.mucDongId
                                )?.donGiaDt ?? 0,
                                sep
                              )}
                            </td>
                            <td className="tabular-nums p-2 text-right">
                              {formatCurrency(dotCalc.overrideCalc.input.soTheY1, sep)} /{' '}
                              {formatCurrency(dotCalc.overrideCalc.input.soTheY2, sep)}
                            </td>
                            <td className="p-2" colSpan={2}>
                              {dotCalc.overrideCalc.input.soThangThuLao} tháng ({dotCalc.overrideCalc.input.reasonLabel}
                              {dotCalc.overrideCalc.input.reasonDetail
                                ? `: ${dotCalc.overrideCalc.input.reasonDetail}`
                                : ''}
                              )
                            </td>
                            <td className="tabular-nums p-2 text-right">
                              {formatCurrency(dotCalc.overrideCalc.input.tienDtY1, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right">
                              {formatCurrency(dotCalc.overrideCalc.input.tienDtY2, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right">
                              {formatCurrency(dotCalc.overrideCalc.tienNsY1, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right">
                              {formatCurrency(dotCalc.overrideCalc.tienNsY2, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right text-slate-900">
                              {formatCurrency(dotCalc.overrideCalc.thuLaoTinhToan, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right text-slate-900">
                              {formatCurrency(
                                roundDownToZero(
                                  new Decimal(dotCalc.overrideCalc.canCuCsskbdY1).times(
                                    unit.tyLeCsskbd
                                  ),
                                  0
                                ),
                                sep
                              )}
                            </td>
                            <td className="p-2 text-[11px]" colSpan={editable ? 2 : 1}>
                              {dotCalc.overrideCalc.input.loaiPs ? `${dotCalc.overrideCalc.input.loaiPs} • ` : ''}
                              {dotCalc.overrideCalc.tinhThuLaoApplied ? 'Có TL' : 'Không TL'} •{' '}
                              {dotCalc.overrideCalc.trichCsskbdApplied ? 'Có CSSKBĐ' : 'Không CSSKBĐ'}
                            </td>
                          </tr>
                        )}
                      </tbody>
                    </table>
                  </div>

                  {editingPs?.cumId === dot.id && psEditError && (
                    <div className="border-t border-rose-200 bg-rose-50 px-4 py-2 text-xs font-semibold text-rose-700">
                      {psEditError}
                    </div>
                  )}

                  {editable && (
                    <div className="border-t border-slate-100 px-4 py-2">
                      <button
                        type="button"
                        onClick={() => {
                          const newPs: PhatSinhInput = {
                            id: `ps_${Date.now().toString(36)}`,
                            cumId: dot.id,
                            nguon: 'NAM_NAY',
                            thangPs: 1,
                            namPs: y1,
                            dotPs: 1,
                            loaiPs: 'Tăng cấp thẻ',
                            mucDongId: orderedMucDongs[0]?.id ?? '',
                            soLuong: 1,
                            tuThang: 1,
                            tuNam: y1,
                            denThang: 12,
                            denNam: y1,
                          };
                          upsertCum(maDonVi, {
                            ...dot,
                            phatSinhs: [...dot.phatSinhs, newPs],
                          });
                          startEditPs(dot.id, newPs);
                        }}
                        className="text-xs font-semibold text-sky-700 hover:underline"
                      >
                        + Thêm dòng phát sinh vào Đợt #{dot.stt}
                      </button>
                    </div>
                  )}
                    </>
                  )}
                </div>
              );
            })
          )}
        </div>
      )}

      {/* TAB 2: CSSKBĐ 5% (12 checkbox + Bảng tính trước số liệu theo Mẫu tổng hợp CSSKBĐ) */}
      {tab === 'csskbd' && (
        <div className="space-y-4">
          <section className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
            <div className="mb-2.5 flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-sm font-bold text-slate-900">
                Các tháng đủ điều kiện trích CSSKBĐ năm {y1} ({summary.soThangDuDkCsskbd}/12 tháng)
              </h3>
              {editable && (
                <div className="flex gap-2 text-xs">
                  <button
                    type="button"
                    onClick={() => updateCsskbdMonths(maDonVi, Array<boolean>(12).fill(true))}
                    className="rounded border border-slate-300 px-2 py-0.5 font-semibold hover:bg-slate-50"
                  >
                    Chọn cả 12 tháng
                  </button>
                  <button
                    type="button"
                    onClick={() => updateCsskbdMonths(maDonVi, Array<boolean>(12).fill(false))}
                    className="rounded border border-slate-300 px-2 py-0.5 font-semibold hover:bg-slate-50"
                  >
                    Bỏ chọn hết
                  </button>
                </div>
              )}
            </div>

            {/* 1 hàng tick gọn nhẹ cho 12 tháng */}
            <div className="grid grid-cols-6 gap-1.5 sm:grid-cols-12">
              {unit.csskbdThang.map((checked, idx) => (
                <label
                  key={idx}
                  className={`flex cursor-pointer items-center justify-center gap-1 rounded-md border py-1.5 text-xs font-semibold ${
                    checked
                      ? 'border-sky-600 bg-sky-50 text-sky-900'
                      : 'border-slate-200 bg-slate-50 text-slate-600'
                  }`}
                >
                  <input
                    type="checkbox"
                    disabled={!editable}
                    checked={checked}
                    onChange={() => {
                      const next = [...unit.csskbdThang];
                      next[idx] = !next[idx];
                      updateCsskbdMonths(maDonVi, next);
                    }}
                    className="h-3.5 w-3.5 rounded text-sky-700"
                  />
                  <span>T{idx + 1}</span>
                </label>
              ))}
            </div>
          </section>

          {/* Bảng tính trước số liệu như Mẫu tổng hợp báo cáo CSSKBĐ */}
          <section className="overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
            <div className="border-b border-slate-200 bg-slate-50 px-4 py-2 text-xs font-bold uppercase tracking-wide text-slate-800">
              Số liệu theo Mẫu tổng hợp báo cáo CSSKBĐ (Năm {y1})
            </div>
            {((unit.slNamTruocDieuChinhDtY1 ?? 0) !== 0 ||
              (unit.slNamTruocDieuChinhNsY1 ?? 0) !== 0) && (
              <div className="border-b border-amber-200 bg-amber-50/70 px-4 py-2 text-xs text-amber-900">
                <strong>Điều chỉnh số liệu năm {y1 - 1} (Admin nhập):</strong> Số thu ĐT{' '}
                <strong className="tabular-nums">
                  {formatCurrency(unit.slNamTruocDieuChinhDtY1 ?? 0, sep)}
                </strong>
                , NSNN{' '}
                <strong className="tabular-nums">
                  {formatCurrency(unit.slNamTruocDieuChinhNsY1 ?? 0, sep)}
                </strong>
                {unit.slNamTruocDieuChinhLyDo ? ` — Lý do: ${unit.slNamTruocDieuChinhLyDo}` : ''}{' '}
                (đã cộng vào cột 1, 2 và nhân tỷ lệ số tháng đủ ĐK / 12 vào cột 7b).
              </div>
            )}
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 text-center font-bold text-slate-800">
                    <th rowSpan={3} className="border border-slate-300 p-2">Mã đơn vị</th>
                    <th rowSpan={3} className="min-w-[180px] border border-slate-300 p-2">Tên đơn vị</th>
                    <th colSpan={2} className="border border-slate-300 p-2">
                      Số thu {y1 - 1} cho HSD năm {y1} (SL năm trước)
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
                      CSSKBĐ tham gia đối tượng khác
                    </th>
                    <th rowSpan={3} className="border border-slate-300 p-2">
                      Tổng số phải trích năm {y1}
                    </th>
                    <th rowSpan={3} className="border border-slate-300 p-2">Số đã trích</th>
                    <th rowSpan={3} className="border border-slate-300 p-2">Số còn phải trích</th>
                  </tr>
                  <tr className="bg-slate-50 text-center font-bold text-slate-700">
                    <th rowSpan={2} className="border border-slate-300 p-1.5">Đối tượng đóng</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">NSNN hỗ trợ</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">Đối tượng đóng</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">NSNN hỗ trợ</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">Đối tượng đóng</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">NSNN hỗ trợ</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">Số tháng đủ ĐK</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">Số thu làm căn cứ</th>
                    <th rowSpan={2} className="border border-slate-300 p-1.5">Phải trích sau ĐC</th>
                    <th colSpan={2} className="border border-slate-300 p-1.5">Trẻ em</th>
                    <th colSpan={2} className="border border-slate-300 p-1.5">Đối tượng khác</th>
                  </tr>
                  <tr className="bg-slate-50 text-center font-bold text-slate-700">
                    <th className="border border-slate-300 p-1.5">Nội tỉnh</th>
                    <th className="border border-slate-300 p-1.5">Ngoại tỉnh</th>
                    <th className="border border-slate-300 p-1.5">Nội tỉnh</th>
                    <th className="border border-slate-300 p-1.5">Ngoại tỉnh</th>
                  </tr>
                  <tr className="bg-slate-100 text-center text-[11px] font-semibold text-slate-600">
                    {['B','C','1','2','3','4','5','6','7=(1+2+3+4)*5%','7a','7b','7c','8','9','10','11','12=7c+8+9+10+11','13','14=12-13'].map((c, i) => (
                      <th key={i} className="border border-slate-300 px-1.5 py-1">{c}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  <tr className="tabular-nums font-medium text-slate-800">
                    <td className="border border-slate-200 p-2 text-center font-mono font-bold text-sky-800">
                      {liveMaDonViMoi || '—'}
                    </td>
                    <td className="border border-slate-200 p-2 text-left font-medium text-slate-900">
                      {liveTenDonVi}
                    </td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.slNamTruocDtY1, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.slNamTruocNsY1, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.hssvDongY1, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.nsHoTroY1, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.hssvDongY2, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.nsHoTroY2, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right font-semibold">{formatCurrency(summary.csskbdChuan12Thang, sep)}</td>
                    <td className="border border-slate-200 p-2 text-center font-semibold">{summary.soThangDuDkCsskbd}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.canCuCsskbdNamTruoc + summary.canCuCsskbdNamNay, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right font-semibold text-slate-900">{formatCurrency(summary.csskbdHssvPhaiTrich, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.csskbdTreEmNoiTinh, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.csskbdTreEmNgoaiTinh, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.csskbdKhacNoiTinh, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.csskbdKhacNgoaiTinh, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right font-bold text-slate-900">{formatCurrency(summary.csskbdTongPhaiTrich, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right">{formatCurrency(summary.csskbdDaTrich, sep)}</td>
                    <td className="border border-slate-200 p-2 text-right font-bold text-slate-900">{formatCurrency(summary.csskbdConPhaiTrich, sep)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </section>
        </div>
      )}

      {/* TAB 3: ĐỐI CHIẾU 2 CHIỀU D11a-TS & TÍNH TRƯỚC BÁO CÁO THÙ LAO */}
      {tab === 'd11' && (() => {
        const q = d11Search.trim().toLowerCase();
        const matchesQuery = (item: typeof summary.d11Reconcile.items[number]) => {
          if (!q) return true;
          return (
            item.dotKey.toLowerCase().includes(q) ||
            (item.dotGocD11?.toLowerCase().includes(q) ?? false) ||
            (item.nguyenNhan?.toLowerCase().includes(q) ?? false) ||
            (item.thuyetMinh?.toLowerCase().includes(q) ?? false)
          );
        };

        const bothAll = summary.d11Reconcile.items.filter(
          (i) =>
            i.status === 'matched_exact' ||
            i.status === 'matched_within_tolerance' ||
            i.status === 'mismatch_over_threshold'
        );
        const onlyPsAll = summary.d11Reconcile.items.filter((i) => i.status === 'only_on_ps');
        const onlyD11All = summary.d11Reconcile.items.filter((i) => i.status === 'only_on_d11');

        const statusOrder: Record<string, number> = {
          mismatch_over_threshold: 1,
          only_on_ps: 2,
          only_on_d11: 3,
          matched_within_tolerance: 4,
          matched_exact: 5,
        };

        const filteredItems = summary.d11Reconcile.items.filter((item) => {
          if (!matchesQuery(item)) return false;
          if (d11GroupFilter === 'both') {
            return (
              item.status === 'matched_exact' ||
              item.status === 'matched_within_tolerance' ||
              item.status === 'mismatch_over_threshold'
            );
          }
          if (d11GroupFilter === 'only_on_ps') return item.status === 'only_on_ps';
          if (d11GroupFilter === 'only_on_d11') return item.status === 'only_on_d11';
          return true;
        });

        const sortedItems = [...filteredItems].sort((a, b) => {
          const orderDiff = (statusOrder[a.status] ?? 99) - (statusOrder[b.status] ?? 99);
          if (orderDiff !== 0) return orderDiff;
          return a.dotKey.localeCompare(b.dotKey);
        });

        const colSpanD11 = 9;
        const unitThuLaoReport = buildThuLaoReport([summary]);
        const { chiRates, thuHoiRates } = unitThuLaoReport;
        const tlRow = unitThuLaoReport.rows[0]!;
        const hasSubRates = chiRates.length > 0 || thuHoiRates.length > 0;
        const topRowSpan = hasSubRates ? 3 : 2;
        const subRowSpan = hasSubRates ? 2 : 1;
        const chiColSpan = 3 + chiRates.length * 3;
        const thuHoiColSpan = 2 + thuHoiRates.length * 2;
        const numericColCount = chiColSpan + thuHoiColSpan + 3;
        const colCodes = [
          'B',
          'C',
          ...Array.from({ length: numericColCount }, (_, i) => String(i + 1)),
        ];

        return (
          <div className="space-y-4">
            {/* Bảng tính trước số liệu như Mẫu tổng hợp báo cáo Thù lao */}
            <section className="overflow-hidden rounded-xl border border-slate-200 bg-white shadow-sm">
              <div className="border-b border-slate-200 bg-slate-50 px-4 py-2 text-xs font-bold uppercase tracking-wide text-slate-800">
                Số liệu theo Mẫu tổng hợp báo cáo Thù lao (Năm {y1})
              </div>
              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50 text-center font-bold text-slate-800">
                      <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Mã đơn vị</th>
                      <th rowSpan={topRowSpan} className="min-w-[180px] border border-slate-300 p-2">Tên đơn vị</th>
                      <th colSpan={chiColSpan} className="border border-slate-300 bg-indigo-50 p-2 text-indigo-950">
                        Phần chi thù lao
                      </th>
                      <th colSpan={thuHoiColSpan} className="border border-slate-300 bg-rose-50 p-2 text-rose-950">
                        Phần thu hồi thù lao
                      </th>
                      <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Thù lao phải chi năm {y1}</th>
                      <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Thù lao đã chi</th>
                      <th rowSpan={topRowSpan} className="border border-slate-300 p-2">Thù lao còn phải chi</th>
                    </tr>
                    <tr className="bg-slate-50 text-center font-bold text-slate-700">
                      <th rowSpan={subRowSpan} className="border border-slate-300 p-1.5">Tổng số thẻ</th>
                      <th rowSpan={subRowSpan} className="border border-slate-300 p-1.5">Tổng số tiền thu</th>
                      <th rowSpan={subRowSpan} className="border border-slate-300 p-1.5">Tổng chi thù lao</th>
                      {chiRates.map((rate) => (
                        <th key={`u-chi-h-${rate.key}`} colSpan={3} className="border border-slate-300 bg-indigo-50/50 p-1.5">
                          Tỷ lệ {rate.label}
                        </th>
                      ))}
                      <th rowSpan={subRowSpan} className="border border-slate-300 bg-rose-50/50 p-1.5 text-rose-900">
                        Tổng tiền hoàn trả
                      </th>
                      <th rowSpan={subRowSpan} className="border border-slate-300 bg-rose-50/50 p-1.5 text-rose-900">
                        Tổng thù lao thu hồi
                      </th>
                      {thuHoiRates.map((rate) => (
                        <th key={`u-th-h-${rate.key}`} colSpan={2} className="border border-slate-300 bg-rose-50/50 p-1.5 text-rose-900">
                          Tỷ lệ {rate.label}
                        </th>
                      ))}
                    </tr>
                    {hasSubRates && (
                      <tr className="bg-slate-50 text-center font-semibold text-slate-700">
                        {chiRates.flatMap((rate) => [
                          <th key={`u-chi-the-${rate.key}`} className="border border-slate-300 p-1.5">Số thẻ</th>,
                          <th key={`u-chi-thu-${rate.key}`} className="border border-slate-300 p-1.5">Số thu</th>,
                          <th key={`u-chi-tl-${rate.key}`} className="border border-slate-300 p-1.5">Số chi thù lao</th>,
                        ])}
                        {thuHoiRates.flatMap((rate) => [
                          <th key={`u-th-ht-${rate.key}`} className="border border-slate-300 bg-rose-50/30 p-1.5 text-rose-900">
                            Tiền hoàn trả
                          </th>,
                          <th key={`u-th-tl-${rate.key}`} className="border border-slate-300 bg-rose-50/30 p-1.5 text-rose-900">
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
                    <tr className="tabular-nums font-medium text-slate-800">
                      <td className="border border-slate-200 p-2 text-center font-mono font-bold text-sky-800">
                        {liveMaDonViMoi || '—'}
                      </td>
                      <td className="border border-slate-200 p-2 text-left font-medium text-slate-900">
                        {liveTenDonVi}
                      </td>
                      <td className="border border-slate-200 p-2 text-right font-semibold">{formatCurrency(tlRow.tongSoThe, sep)}</td>
                      <td className="border border-slate-200 p-2 text-right font-semibold">{formatCurrency(tlRow.tongTienThu, sep)}</td>
                      <td className="border border-slate-200 p-2 text-right font-semibold text-indigo-900">
                        {formatCurrency(tlRow.tongChiThuLao, sep)}
                      </td>
                      {chiRates.flatMap((rate) => {
                        const c = tlRow.chiByRate[rate.key];
                        return [
                          <td key={`u-c-the-${rate.key}`} className="border border-slate-200 p-2 text-right">
                            {formatCurrency(c?.soThe ?? 0, sep)}
                          </td>,
                          <td key={`u-c-thu-${rate.key}`} className="border border-slate-200 p-2 text-right">
                            {formatCurrency(c?.soTienThu ?? 0, sep)}
                          </td>,
                          <td key={`u-c-tl-${rate.key}`} className="border border-slate-200 p-2 text-right font-medium">
                            {formatCurrency(c?.soChiThuLao ?? 0, sep)}
                          </td>,
                        ];
                      })}
                      <td className="border border-slate-200 bg-rose-50/20 p-2 text-right font-semibold text-rose-800">
                        {formatCurrency(tlRow.tongTienHoanTra, sep)}
                      </td>
                      <td className="border border-slate-200 bg-rose-50/20 p-2 text-right font-semibold text-rose-800">
                        {formatCurrency(tlRow.tongThuHoiThuLao, sep)}
                      </td>
                      {thuHoiRates.flatMap((rate) => {
                        const c = tlRow.thuHoiByRate[rate.key];
                        return [
                          <td key={`u-th-ht-${rate.key}`} className="border border-slate-200 bg-rose-50/20 p-2 text-right">
                            {formatCurrency(c?.soTienHoanTra ?? 0, sep)}
                          </td>,
                          <td key={`u-th-tl-${rate.key}`} className="border border-slate-200 bg-rose-50/20 p-2 text-right font-medium text-rose-800">
                            {formatCurrency(c?.soThuHoiThuLao ?? 0, sep)}
                          </td>,
                        ];
                      })}
                      <td className="border border-slate-200 p-2 text-right font-bold text-slate-900">{formatCurrency(tlRow.phaiChi, sep)}</td>
                      <td className="border border-slate-200 p-2 text-right">{formatCurrency(tlRow.daChi, sep)}</td>
                      <td className="border border-slate-200 p-2 text-right font-bold text-slate-900">{formatCurrency(tlRow.conPhaiChi, sep)}</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </section>

            {/* Chi tiết đối chiếu toàn bộ đợt phát sinh D11a-TS */}
            <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
              <div className="mb-3 space-y-1.5 text-xs">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <strong>Tổng thù lao tính toán:</strong>{' '}
                    <span className="tabular-nums font-semibold text-slate-900">
                      {formatCurrency(summary.d11Reconcile.tongThuLaoTinhToan, sep)}
                    </span>{' '}
                    | <strong>Tổng D11a-TS:</strong>{' '}
                    <span className="tabular-nums font-semibold text-slate-900">
                      {formatCurrency(summary.d11Reconcile.tongThuLaoD11, sep)}
                    </span>{' '}
                    | <strong>Tổng thù lao chốt:</strong>{' '}
                    <span className="tabular-nums font-bold text-slate-900">
                      {formatCurrency(summary.d11Reconcile.tongThuLaoChot, sep)}
                    </span>
                  </div>
                  <div className="flex flex-wrap items-center gap-2 text-slate-600">
                    <span>
                      Trong ngưỡng làm tròn: <strong>{summary.d11Reconcile.countAutoAdjusted}</strong> • Vượt ngưỡng:{' '}
                      <strong className={summary.d11Reconcile.countMismatchOverThreshold > 0 ? 'text-rose-700' : 'text-slate-800'}>
                        {summary.d11Reconcile.countMismatchOverThreshold}
                      </strong>
                    </span>
                    <button
                      type="button"
                      disabled={unexplainedD11Count > 0}
                      title={
                        unexplainedD11Count > 0
                          ? `Cần thuyết minh toàn bộ ${unexplainedD11Count} đợt chênh lệch D11a-TS trước khi tạo Mẫu D11 tổng hợp`
                          : 'Xuất Mẫu D11-TS tổng hợp (.xlsx) từ các dòng phát sinh trên Bảng đối chiếu'
                      }
                      onClick={() =>
                        void exportD11TongHopExcel({
                          unit,
                          summary,
                          mucDongMap: engineContext.mucDongMap,
                          separator: sep,
                          liveMaDonViMoi,
                          liveTenDonVi,
                          specialistFullName,
                          settings: state.settings,
                        })
                      }
                      className="inline-flex items-center gap-1.5 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800 disabled:cursor-not-allowed disabled:bg-slate-300 disabled:text-slate-600"
                    >
                      <Download className="h-3.5 w-3.5" />
                      Xuất Mẫu D11 tổng hợp (.xlsx)
                    </button>
                  </div>
                </div>

                {d11TotalDiff !== 0 && (
                  <div className="flex flex-wrap items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 px-3 py-1.5 text-[11px]">
                    <span className="font-semibold text-slate-700">
                      Chênh lệch (Tính − D11):{' '}
                      <strong className="tabular-nums text-slate-900">
                        {formatCurrency(d11TotalDiff, sep)}
                      </strong>
                    </span>
                    <span className="rounded bg-sky-100 px-2 py-0.5 font-semibold text-sky-900">
                      Đã thuyết minh lý do:{' '}
                      <strong className="tabular-nums">
                        {formatCurrency(d11ExplainedDiffAmount, sep)}
                      </strong>
                    </span>
                    <span
                      className={`rounded px-2 py-0.5 font-semibold ${
                        d11UnexplainedDiffAmount === 0
                          ? 'bg-emerald-100 text-emerald-800'
                          : 'bg-rose-100 text-rose-800'
                      }`}
                    >
                      Chưa thuyết minh:{' '}
                      <strong className="tabular-nums">
                        {formatCurrency(d11UnexplainedDiffAmount, sep)}
                      </strong>
                    </span>
                    {d11AutoAdjustedDiffAmount !== 0 && (
                      <span className="rounded bg-slate-200/80 px-2 py-0.5 font-semibold text-slate-700">
                        Lệch trong ngưỡng làm tròn:{' '}
                        <strong className="tabular-nums">
                          {formatCurrency(d11AutoAdjustedDiffAmount, sep)}
                        </strong>
                      </span>
                    )}
                  </div>
                )}
              </div>

              {/* Thanh lọc 3 nhóm & tìm kiếm */}
              <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap gap-1.5 text-xs">
                  {[
                    { id: 'all' as const, label: `Tất cả (${summary.d11Reconcile.items.length})` },
                    { id: 'both' as const, label: `Có trên cả 2 (${bothAll.length})` },
                    { id: 'only_on_ps' as const, label: `Chỉ có trên bảng phát sinh (${onlyPsAll.length})` },
                    { id: 'only_on_d11' as const, label: `Chỉ có trên D11a-TS (${onlyD11All.length})` },
                  ].map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setD11GroupFilter(f.id)}
                      className={`rounded-lg px-2.5 py-1 font-semibold transition ${
                        d11GroupFilter === f.id
                          ? 'bg-sky-700 text-white'
                          : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>
                <div className="relative">
                  <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
                  <input
                    value={d11Search}
                    onChange={(e) => setD11Search(e.target.value)}
                    placeholder="Tìm đợt, nguyên nhân, thuyết minh..."
                    className="w-64 rounded-lg border border-slate-300 py-1 pl-8 pr-3 text-xs focus:border-sky-600 focus:outline-none"
                  />
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                      <th className="p-2">Đợt phát sinh</th>
                      <th className="p-2 text-right">Số thẻ</th>
                      <th className="p-2 text-right">Thù lao tính toán</th>
                      <th className="p-2 text-right">Thù lao D11a-TS</th>
                      <th className="p-2 text-right">Thù lao chốt</th>
                      <th className="p-2 text-right">Chênh lệch</th>
                      <th className="p-2">Trạng thái</th>
                      <th className="p-2">Nguồn chi thù lao</th>
                      <th className="p-2">Nguyên nhân / Thuyết minh</th>
                    </tr>
                  </thead>
                  <tbody>
                    {sortedItems.length === 0 ? (
                      <tr>
                        <td colSpan={colSpanD11} className="p-4 text-center text-slate-400">
                          Không có dòng phát sinh phù hợp.
                        </td>
                      </tr>
                    ) : (
                      sortedItems.map((item) => {
                        const isBoth =
                          item.status === 'matched_exact' ||
                          item.status === 'matched_within_tolerance' ||
                          item.status === 'mismatch_over_threshold';
                        const handleSelectChiTheoD11 = (useD11: boolean) => {
                          if (!editable) return;
                          if (useD11 && item.status === 'mismatch_over_threshold') {
                            askConfirm(
                              {
                                title: 'Cảnh báo lệch vượt ngưỡng làm tròn',
                                message: `Đợt ${item.dotGocD11 ?? item.dotKey} đang lệch ${formatCurrency(Math.abs(item.chenhLech), sep)} (vượt ngưỡng làm tròn ${formatCurrency(item.nguongDungSai, sep)}). Bạn có chắc chắn muốn chọn chi thù lao theo D11a-TS không?`,
                                confirmText: 'Vẫn chọn chi theo D11a-TS',
                              },
                              () => toggleD11ChiTheoD11(maDonVi, item.dotKey, true)
                            );
                            return;
                          }
                          toggleD11ChiTheoD11(maDonVi, item.dotKey, useD11);
                        };

                        return (
                          <tr key={item.dotKey} className="border-b border-slate-100 hover:bg-slate-50/60">
                            <td className="p-2 font-mono font-semibold">{item.dotGocD11 ?? item.dotKey}</td>
                            <td className="tabular-nums p-2 text-right">{formatCurrency(item.soTheDot, sep)}</td>
                            <td className="tabular-nums p-2 text-right text-slate-700">
                              {formatCurrency(item.thuLaoTinhToan, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right text-slate-700">
                              {formatCurrency(item.thuLaoD11, sep)}
                            </td>
                            <td className="tabular-nums p-2 text-right font-bold text-slate-900">
                              {formatCurrency(item.thuLaoChot, sep)}
                            </td>
                            <td
                              className={`tabular-nums p-2 text-right font-semibold ${
                                item.chenhLech === 0 ? 'text-emerald-700' : 'text-rose-700'
                              }`}
                            >
                              {formatCurrency(item.chenhLech, sep)}
                            </td>
                            <td className="p-2">
                              {item.status === 'matched_exact' && (
                                <span className="rounded bg-emerald-100 px-2 py-0.5 font-semibold text-emerald-800">
                                  Khớp 100%
                                </span>
                              )}
                              {item.status === 'matched_within_tolerance' && (
                                <span className="rounded bg-sky-100 px-2 py-0.5 font-semibold text-sky-800">
                                  Trong ngưỡng làm tròn
                                </span>
                              )}
                              {item.status === 'mismatch_over_threshold' && (
                                <span className="rounded bg-rose-100 px-2 py-0.5 font-semibold text-rose-800">
                                  Lệch vượt ngưỡng
                                </span>
                              )}
                              {item.status === 'only_on_ps' && (
                                <span className="rounded bg-amber-100 px-2 py-0.5 font-semibold text-amber-800">
                                  Chỉ có trên bảng phát sinh
                                </span>
                              )}
                              {item.status === 'only_on_d11' && (
                                <span className="rounded bg-purple-100 px-2 py-0.5 font-semibold text-purple-800">
                                  Chỉ có trên D11a-TS
                                </span>
                              )}
                            </td>
                            <td className="p-2">
                              {isBoth ? (
                                <div className="space-y-1">
                                  <div className="flex flex-wrap items-center gap-2 text-[11px]">
                                    <label className="inline-flex cursor-pointer items-center gap-1 font-medium text-slate-800">
                                      <input
                                        type="checkbox"
                                        disabled={!editable}
                                        checked={!item.chiTheoD11}
                                        onChange={() => handleSelectChiTheoD11(false)}
                                      />
                                      <span>Theo PS</span>
                                    </label>
                                    <label className="inline-flex cursor-pointer items-center gap-1 font-medium text-slate-800">
                                      <input
                                        type="checkbox"
                                        disabled={!editable}
                                        checked={item.chiTheoD11}
                                        onChange={() => handleSelectChiTheoD11(true)}
                                      />
                                      <span>Theo D11a-TS</span>
                                    </label>
                                  </div>
                                  {item.chiTheoD11 &&
                                    item.status === 'mismatch_over_threshold' && (
                                      <div className="rounded bg-rose-100 px-1.5 py-0.5 text-[10px] font-semibold text-rose-800">
                                        Cảnh báo: Đang chi theo D11a-TS dù vượt ngưỡng làm tròn
                                      </div>
                                    )}
                                </div>
                              ) : (
                                <span className="text-[11px] text-slate-500">
                                  {item.status === 'only_on_ps' ? 'Theo PS' : 'Không chi'}
                                </span>
                              )}
                            </td>
                            <td className="p-2">
                              {(item.status === 'only_on_d11' ||
                                item.status === 'only_on_ps' ||
                                item.status === 'mismatch_over_threshold') && (
                                <div className="flex flex-wrap gap-1">
                                  <select
                                    disabled={!editable}
                                    value={item.nguyenNhan ?? ''}
                                    onChange={(e) =>
                                      updateD11Annotation(
                                        maDonVi,
                                        item.namPs,
                                        item.thangPs,
                                        item.dotPs,
                                        item.status === 'only_on_d11' ? 'only_d11' : 'ps_side',
                                        e.target.value as NguyenNhanOnlyD11,
                                        item.thuyetMinh
                                      )
                                    }
                                    className="rounded border border-slate-300 px-1.5 py-0.5"
                                  >
                                    <option value="">-- Chọn nguyên nhân --</option>
                                    {reasonsByCat.chenh_lech_d11.map((r) => (
                                      <option key={r.id} value={r.label}>
                                        {r.label}
                                        {r.requireDetail ? ' *' : ''}
                                      </option>
                                    ))}
                                  </select>
                                  <input
                                    disabled={!editable}
                                    value={item.thuyetMinh ?? ''}
                                    onChange={(e) =>
                                      updateD11Annotation(
                                        maDonVi,
                                        item.namPs,
                                        item.thangPs,
                                        item.dotPs,
                                        item.status === 'only_on_d11' ? 'only_d11' : 'ps_side',
                                        item.nguyenNhan ??
                                          reasonsByCat.chenh_lech_d11[0]?.label ??
                                          'Khác',
                                        e.target.value
                                      )
                                    }
                                    placeholder={
                                      reasonsByCat.chenh_lech_d11.find(
                                        (r) => r.label === item.nguyenNhan
                                      )?.requireDetail
                                        ? 'Chi tiết (bắt buộc)...'
                                        : 'Chi tiết...'
                                    }
                                    className={`rounded border px-1.5 py-0.5 ${
                                      reasonsByCat.chenh_lech_d11.find(
                                        (r) => r.label === item.nguyenNhan
                                      )?.requireDetail && !item.thuyetMinh?.trim()
                                        ? 'border-rose-400'
                                        : 'border-slate-300'
                                    }`}
                                  />
                                </div>
                              )}
                            </td>
                          </tr>
                        );
                      })
                    )}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        );
      })()}

      {/* TAB 4: ĐỐI CHIẾU C12-TS (Cả Số thẻ & Số tiền) */}
      {tab === 'c12' && c12Live && (
        <div className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="text-sm text-slate-700">
              <span className="font-bold">Tháng kiểm tra đang chọn:</span>{' '}
              <span className="rounded-md bg-sky-50 px-2.5 py-1 font-bold text-sky-800">
                Tháng {selectedThangKt}/{y1}
              </span>
            </div>

            <div className="flex flex-wrap items-center gap-4 text-xs">
              <div>
                Thẻ còn HSD:{' '}
                <strong className="tabular-nums">{formatCurrency(c12Live.soTheConHsd, sep)}</strong>
                {c12Live.c12SoThe !== null && (
                  <>
                    {' '}/ C12:{' '}
                    <strong className="tabular-nums">{formatCurrency(c12Live.c12SoThe, sep)}</strong>{' '}
                    (Lệch:{' '}
                    <strong
                      className={`tabular-nums ${
                        c12Live.chenhLechThe === 0 ? 'text-emerald-700' : 'text-rose-700'
                      }`}
                    >
                      {formatCurrency(c12Live.chenhLechThe ?? 0, sep)}
                    </strong>
                    )
                  </>
                )}
              </div>
              <div>
                Tiền còn lại:{' '}
                <strong className="tabular-nums text-slate-900">
                  {formatCurrency(c12Live.tongTienConLai, sep)}
                </strong>
              </div>
              <div>
                Số dư C12-TS:{' '}
                <strong className="tabular-nums text-slate-900">
                  {c12Live.c12SoDuCuoiKy !== null
                    ? formatCurrency(c12Live.c12SoDuCuoiKy, sep)
                    : 'Chưa import C12-TS'}
                </strong>
              </div>
              <div>
                Chênh lệch tiền:{' '}
                <strong
                  className={`tabular-nums ${
                    c12Live.chenhLech === 0
                      ? 'text-emerald-700'
                      : c12Live.chenhLech === null
                        ? 'text-slate-400'
                        : 'text-rose-700'
                  }`}
                >
                  {c12Live.chenhLech !== null
                    ? formatCurrency(c12Live.chenhLech, sep)
                    : '-'}
                </strong>
              </div>
              {c12Live.datYeuCau && (
                <span className="inline-flex items-center gap-1 rounded-full bg-emerald-100 px-2.5 py-0.5 font-bold text-emerald-800">
                  <CheckCircle2 className="h-3.5 w-3.5" /> Đạt yêu cầu
                </span>
              )}
            </div>
          </div>

          <div className="max-h-80 overflow-y-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-700">
                  <th className="p-2">Nguồn dữ liệu</th>
                  <th className="p-2">Năm / Tháng / Đợt phát sinh</th>
                  <th className="p-2">Điều kiện khớp</th>
                  <th className="p-2 text-right">Số lượng</th>
                  <th className="p-2 text-right">Thẻ còn hạn</th>
                  <th className="p-2 text-right">Tháng còn lại</th>
                  <th className="p-2 text-right">Tiền còn lại</th>
                </tr>
              </thead>
              <tbody>
                {c12Live.details.map((d) => (
                  <tr key={d.id} className="border-b border-slate-100">
                    <td className="p-2 font-semibold">
                      {d.nguon === 'NAM_TRUOC' ? 'Năm trước' : 'Năm nay'}
                    </td>
                    <td className="p-2 font-mono">
                      {d.namPs}.{d.thangPs}.{d.dotPs}
                    </td>
                    <td className="p-2 text-slate-600">
                      {d.matchedBy === 'ps_month'
                        ? '(1) Tháng phát sinh ≤ Tháng kiểm tra'
                        : '(2) UNC nộp ≤ Tháng kiểm tra'}
                    </td>
                    <td className="tabular-nums p-2 text-right">{d.soLuong}</td>
                    <td className="tabular-nums p-2 text-right">{d.soTheConHsd}</td>
                    <td className="tabular-nums p-2 text-right">{d.thangConLaiSauKt}</td>
                    <td className="tabular-nums p-2 text-right font-semibold">
                      {formatCurrency(d.tienConLai, sep)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {editable &&
        uncPickerDotId &&
        (() => {
          const targetIdx = unit.cums.findIndex((c) => c.id === uncPickerDotId);
          if (targetIdx === -1) return null;
          const targetDot = unit.cums[targetIdx];
          if (!targetDot) return null;
          const targetDotCalc = summary.cums[targetIdx];
          const targetDotName =
            targetDot.tenCum &&
            targetDot.tenCum.trim() &&
            targetDot.tenCum.trim() !== `Đợt #${targetDot.stt}`
              ? `Đợt #${targetDot.stt} (${targetDot.tenCum.trim()})`
              : `Đợt #${targetDot.stt}`;

          return (
            <UncPickerModal
              targetDot={targetDot}
              targetDotCalc={targetDotCalc}
              cums={unit.cums}
              cumCalcs={summary.cums}
              separator={sep}
              onClose={() => setUncPickerDotId(null)}
              onRequestMove={(items: UncPickerSelectionItem[]) => {
                if (items.length === 0) return;
                const formatOne = (x: UncPickerSelectionItem) =>
                  `Số UNC: ${x.unc.soUnc || '(Chưa có số UNC)'} | Số tiền: ${formatCurrency(
                    x.unc.soTienUnc,
                    sep
                  )} | Ngày: ${formatDateVi(x.unc.ngayUnc)} | Loại: ${x.unc.loaiUnc}`;

                let message: string;
                const firstItem = items[0];
                if (items.length === 1 && firstItem) {
                  message =
                    `Bạn có chắc chắn muốn chuyển chứng từ UNC sau vào ${targetDotName}?\n\n` +
                    `• ${formatOne(firstItem)}\n` +
                    `• Đang ở: ${firstItem.fromDotLabel} → Chuyển sang: ${targetDotName}\n\n` +
                    `(Chứng từ sẽ được gỡ khỏi ${firstItem.fromDotLabel} và thêm vào ${targetDotName}.)`;
                } else {
                  const totalAmt = sumExact(items.map((x) => x.unc.soTienUnc));
                  const previewLines = items
                    .slice(0, 5)
                    .map((x, i) => `${i + 1}. ${formatOne(x)} [Từ ${x.fromDotLabel}]`);
                  if (items.length > 5) {
                    previewLines.push(`... và ${items.length - 5} chứng từ UNC khác.`);
                  }
                  message =
                    `Bạn có chắc chắn muốn chuyển ${items.length} chứng từ UNC (tổng tiền: ${formatCurrency(
                      totalAmt,
                      sep
                    )}) vào ${targetDotName}?\n\n` +
                    `${previewLines.join('\n')}\n\n` +
                    `(Các chứng từ sẽ được gỡ khỏi đợt cũ và thêm vào ${targetDotName}.)`;
                }

                askConfirm(
                  {
                    title: `Xác nhận thêm UNC vào ${targetDotName}`,
                    message,
                    confirmText: `Xác nhận chuyển (${items.length})`,
                    tone: 'primary',
                  },
                  () => {
                    moveUncsToCum(
                      maDonVi,
                      items.map((x) => ({ fromCumId: x.fromCumId, uncId: x.unc.id })),
                      targetDot.id
                    );
                    setUncPickerDotId(null);
                  }
                );
              }}
            />
          );
        })()}

      {splitPsState &&
        (() => {
          const targetDot = unit.cums.find((c) => c.id === splitPsState.cumId);
          if (!targetDot) return null;
          const absTotal = Math.abs(splitPsState.ps.soLuong);
          const sign = splitPsState.ps.soLuong < 0 ? -1 : 1;
          const parsedSplit = Number(splitPsState.splitCount.trim());
          const validSplit =
            Number.isInteger(parsedSplit) && parsedSplit >= 1 && parsedSplit < absTotal;
          const remainAbs = validSplit ? absTotal - parsedSplit : 0;

          const confirmSplit = () => {
            if (!validSplit) {
              setSplitPsState((cur) =>
                cur
                  ? {
                      ...cur,
                      error: `Số thẻ tách ra phải là số nguyên từ 1 đến ${absTotal - 1}.`,
                    }
                  : null
              );
              return;
            }
            const nextPhSinhs: PhatSinhInput[] = [];
            for (const item of targetDot.phatSinhs) {
              if (item.id !== splitPsState.ps.id) {
                nextPhSinhs.push(item);
                continue;
              }
              nextPhSinhs.push({
                ...item,
                soLuong: remainAbs * sign,
                thuLaoGocRuleId: splitPsState.remainRuleId || undefined,
              });
              nextPhSinhs.push({
                ...item,
                id: `ps_split_${Date.now().toString(36)}`,
                soLuong: parsedSplit * sign,
                thuLaoGocRuleId: splitPsState.splitRuleId || undefined,
              });
            }
            upsertCum(maDonVi, { ...targetDot, phatSinhs: nextPhSinhs });
            setSplitPsState(null);
          };

          return (
            <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
              <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white p-5 shadow-xl">
                <div className="flex items-center justify-between border-b border-slate-100 pb-3">
                  <h4 className="text-sm font-bold text-slate-900">
                    Tách dòng Giảm hoàn trả theo mức thù lao thu hồi
                  </h4>
                  <button
                    type="button"
                    onClick={() => setSplitPsState(null)}
                    className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                <div className="mt-3 space-y-3 text-xs text-slate-700">
                  <div className="rounded-lg bg-slate-50 p-2.5">
                    <div>
                      Đợt PS:{' '}
                      <strong className="font-mono text-sky-900">
                        {splitPsState.ps.namPs}.{String(splitPsState.ps.thangPs).padStart(2, '0')}.
                        {splitPsState.ps.dotPs}
                      </strong>{' '}
                      ({splitPsState.ps.tuThang}/{splitPsState.ps.tuNam} →{' '}
                      {splitPsState.ps.denThang}/{splitPsState.ps.denNam})
                    </div>
                    <div className="mt-0.5">
                      Tổng số thẻ hiện có: <strong>{formatCurrency(splitPsState.ps.soLuong, sep)}</strong>
                    </div>
                  </div>

                  {splitPsState.error && (
                    <div className="rounded-lg border border-rose-200 bg-rose-50 px-3 py-2 text-rose-700">
                      {splitPsState.error}
                    </div>
                  )}

                  <div className="space-y-2 rounded-lg border border-slate-200 p-3">
                    <div className="font-semibold text-slate-900">
                      Dòng giữ lại ({validSplit ? formatCurrency(remainAbs * sign, sep) : '—'} thẻ)
                    </div>
                    <label className="block">
                      <span className="mb-1 block text-[11px] text-slate-600">
                        Mức thù lao thu hồi
                      </span>
                      <select
                        value={splitPsState.remainRuleId}
                        onChange={(e) =>
                          setSplitPsState((cur) =>
                            cur ? { ...cur, remainRuleId: e.target.value, error: null } : null
                          )
                        }
                        className="w-full rounded border border-slate-300 bg-white px-2 py-1.5"
                      >
                        <option value="">Mặc định theo tháng giảm</option>
                        {state.thuLaoRules.map((rule) => (
                          <option key={rule.id} value={rule.id}>
                            {formatThuLaoRuleOptionLabel(rule)}
                          </option>
                        ))}
                      </select>
                    </label>
                  </div>

                  <div className="space-y-2 rounded-lg border border-amber-200 bg-amber-50/40 p-3">
                    <div className="font-semibold text-amber-950">Dòng mới tách ra</div>
                    <div className="grid grid-cols-3 gap-2">
                      <label className="block">
                        <span className="mb-1 block text-[11px] text-slate-600">
                          Số thẻ tách (1–{absTotal - 1})
                        </span>
                        <input
                          type="number"
                          min={1}
                          max={absTotal - 1}
                          value={splitPsState.splitCount}
                          onChange={(e) =>
                            setSplitPsState((cur) =>
                              cur ? { ...cur, splitCount: e.target.value, error: null } : null
                            )
                          }
                          className="tabular-nums w-full rounded border border-amber-300 bg-white px-2 py-1.5 text-right font-semibold"
                        />
                      </label>
                      <label className="col-span-2 block">
                        <span className="mb-1 block text-[11px] text-slate-600">
                          Mức thù lao thu hồi
                        </span>
                        <select
                          value={splitPsState.splitRuleId}
                          onChange={(e) =>
                            setSplitPsState((cur) =>
                              cur ? { ...cur, splitRuleId: e.target.value, error: null } : null
                            )
                          }
                          className="w-full rounded border border-amber-300 bg-white px-2 py-1.5"
                        >
                          <option value="">Mặc định theo tháng giảm</option>
                          {state.thuLaoRules.map((rule) => (
                            <option key={rule.id} value={rule.id}>
                              {formatThuLaoRuleOptionLabel(rule)}
                            </option>
                          ))}
                        </select>
                      </label>
                    </div>
                    {validSplit && (
                      <div className="text-[11px] text-amber-900">
                        Số lượng ghi vào dòng mới:{' '}
                        <strong>{formatCurrency(parsedSplit * sign, sep)} thẻ</strong>
                      </div>
                    )}
                  </div>
                </div>

                <div className="mt-4 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setSplitPsState(null)}
                    className="rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-100"
                  >
                    Hủy
                  </button>
                  <button
                    type="button"
                    onClick={confirmSplit}
                    className="rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
                  >
                    Xác nhận tách dòng
                  </button>
                </div>
              </div>
            </div>
          );
        })()}
    </div>
  );
}
