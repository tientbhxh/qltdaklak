import { useMemo, useState } from 'react';
import { Check, Lock, Pencil, Plus, Trash2, Unlock, X } from 'lucide-react';
import { formatCurrency, parseSmartNumber } from '@core/math/decimal';
import { useConfirm } from '@core/ui/ConfirmDialog';
import type {
  KyBaoCao,
  PhatSinhTypeConfig,
  ReasonCategory,
  ReasonItemConfig,
  ThousandSeparator,
  ThuLaoRuleConfig,
  UncTypeConfig,
} from '@core/types';
import { computeMucDongUnitPrices } from '@modules/hssv-tach-so-thu/engine/muc-dong';
import { validateThuLaoGroupEffectiveRange } from '@modules/hssv-tach-so-thu/engine/row-calc';
import { useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

const REASON_CATEGORY_TABS: Array<{ id: ReasonCategory; label: string }> = [
  { id: 'override_dot', label: 'Điều chỉnh theo đợt' },
  { id: 'override_tong', label: 'Điều chỉnh số tổng' },
  { id: 'khong_chi_thu_lao', label: 'Không chi thù lao' },
  { id: 'chenh_lech_d11', label: 'Chênh lệch D11a-TS' },
  { id: 'chenh_lech_dot', label: 'Chênh lệch đợt thu' },
];

function ymToVnDisplay(ym: string | null | undefined): string {
  if (!ym) return 'Hiện tại';
  const m = /^(\d{4})-(\d{1,2})/.exec(ym.trim());
  if (m) return `${m[2]!.padStart(2, '0')}/${m[1]}`;
  return ym;
}

function vnDisplayToYm(raw: string): string | null {
  const s = raw.trim();
  if (!s) return null;
  const vn = /^(\d{1,2})\/(\d{4})$/.exec(s);
  if (vn) {
    const mm = Number(vn[1]);
    const yyyy = Number(vn[2]);
    if (mm >= 1 && mm <= 12 && yyyy >= 1900 && yyyy <= 2200) {
      return `${yyyy}-${String(mm).padStart(2, '0')}`;
    }
  }
  const iso = /^(\d{4})-(\d{1,2})/.exec(s);
  if (iso) {
    return `${iso[1]}-${iso[2]!.padStart(2, '0')}`;
  }
  return null;
}

function formatRatePercentText(tyLe: number, thousandSep: ThousandSeparator): string {
  const decSep = thousandSep === '.' ? ',' : '.';
  const pct = (tyLe * 100).toFixed(2);
  return pct.replace('.', decSep);
}

function parseRatePercentInput(raw: string): number {
  const cleaned = raw.trim().replace('%', '').replace(',', '.');
  const num = Number(cleaned);
  return Number.isFinite(num) ? num / 100 : 0;
}

interface ThuLaoGroupDraft {
  groupId: string;
  tenQuyDinh: string;
  hieuLucTuVn: string;
  hieuLucDenVn: string;
  khauTruGiamHoanTra: boolean;
  rows: Array<{
    id: string;
    tuThang: number;
    denThang: string;
    tyLeText: string;
    nguongLechD11MoiThe: number;
  }>;
}

export function HssvParamsPage() {
  const {
    state,
    currentUser,
    activeKy,
    activeMucDongs,
    createNextPeriod,
    updatePeriod,
    togglePeriodLock,
    deletePeriod,
    upsertMucDong,
    deleteMucDong,
    upsertThuLaoGroup,
    deleteThuLaoGroup,
    upsertUncType,
    deleteUncType,
    upsertPhatSinhType,
    deletePhatSinhType,
    upsertReasonConfig,
    deleteReasonConfig,
  } = useAppStore();

  const { askConfirm } = useConfirm();
  const isAdmin = currentUser?.role === 'admin';
  const sep = state.settings.thousandSeparator;

  // 1. Quản lý Kỳ báo cáo & Nguồn số liệu năm trước
  const [showAddKyForm, setShowAddKyForm] = useState(false);
  const [newYear, setNewYear] = useState(() => {
    const maxY = state.kyBaoCaos.reduce((m, k) => Math.max(m, k.namHienTai), activeKy.namHienTai);
    return maxY + 1;
  });
  const [newSlMode, setNewSlMode] = useState<'carry_forward' | 'import'>('carry_forward');
  const [carryFromKyId, setCarryFromKyId] = useState(activeKy.id);
  const [periodMsg, setPeriodMsg] = useState<{ ok: boolean; text: string } | null>(null);

  const [editingKy, setEditingKy] = useState<{
    id: string;
    namHienTai: number;
    slNamTruocMode: 'carry_forward' | 'import';
    sourceKyId: string;
  } | null>(null);

  const unitDataCountMap = useMemo(() => {
    const map = new Map<string, number>();
    for (const u of state.donViKys) {
      const hasData =
        u.cums.length > 0 ||
        u.d11Records.length > 0 ||
        u.c12Imports.length > 0 ||
        u.csskbdDaChi !== 0 ||
        u.thuLaoDaChi !== 0 ||
        u.thuLaoDieuChinh !== 0 ||
        u.csskbdTreEmNoiTinh !== 0 ||
        u.csskbdTreEmNgoaiTinh !== 0 ||
        u.csskbdKhacNoiTinh !== 0 ||
        u.csskbdKhacNgoaiTinh !== 0 ||
        Boolean(u.overrideTongDetail) ||
        u.overrideTongP != null ||
        u.overrideTongQ != null;
      if (hasData) {
        map.set(u.ky.id, (map.get(u.ky.id) ?? 0) + 1);
      }
    }
    return map;
  }, [state.donViKys]);

  // 2. Danh mục Mức đóng (Dùng chung — chỉ ĐT và NSNN, kèm 2 cách tính D03a-TS / B02a-TS)
  const [showMdForm, setShowMdForm] = useState(false);
  const [editingMdId, setEditingMdId] = useState<string | null>(null);
  const [maMuc, setMaMuc] = useState('HSSV_NEW');
  const [tenMuc, setTenMuc] = useState('Mức đóng mới');
  const [lcs, setLcs] = useState(2340000);
  const [lcsFocused, setLcsFocused] = useState(false);
  const [lcsText, setLcsText] = useState('2340000');
  const [tyLeBhytPct, setTyLeBhytPct] = useState(4.5);
  const [tyLeBhytText, setTyLeBhytText] = useState(() => (sep === '.' ? '4,5' : '4.5'));
  const [tyLeDtPct, setTyLeDtPct] = useState(65);
  const [nsnnRoundingMode, setNsnnRoundingMode] = useState<'D03a-TS' | 'B02a-TS'>('D03a-TS');
  const [appliedKyIds, setAppliedKyIds] = useState<string[]>([activeKy.id]);

  const sortedKys = useMemo(
    () => [...state.kyBaoCaos].sort((a, b) => a.namHienTai - b.namHienTai),
    [state.kyBaoCaos]
  );

  const toggleAppliedKy = (kyId: string) => {
    setAppliedKyIds((prev) =>
      prev.includes(kyId) ? prev.filter((id) => id !== kyId) : [...prev, kyId]
    );
  };

  const decSep = sep === '.' ? ',' : '.';
  const formatDecimalNumber = (val: number) => String(val).replace('.', decSep);
  const parseDecimalInput = (raw: string): number => {
    const cleaned = raw.trim().replace(',', '.');
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : NaN;
  };

  const openNewMucDong = () => {
    setEditingMdId(null);
    setMaMuc('HSSV_NEW');
    setTenMuc('Mức đóng mới');
    setLcs(2340000);
    setLcsText('2340000');
    setTyLeBhytPct(4.5);
    setTyLeBhytText(formatDecimalNumber(4.5));
    setTyLeDtPct(65);
    setNsnnRoundingMode('D03a-TS');
    setAppliedKyIds([activeKy.id]);
    setShowMdForm(true);
  };

  const tyLeNsPct = Math.max(0, Number((100 - tyLeDtPct).toFixed(2)));
  const previewMd = computeMucDongUnitPrices({
    id: 'preview',
    kyId: 'global',
    maMuc,
    tenMuc,
    luongCoSo: lcs,
    tyLeBhyt: tyLeBhytPct / 100,
    tyLeDt: tyLeDtPct / 100,
    tyLeNs: tyLeNsPct / 100,
    nsnnRoundingMode,
  });

  // 3. Danh mục Tỷ lệ thù lao theo Nhóm Quy định
  const thuLaoGroups = useMemo(() => {
    const map = new Map<string, ThuLaoRuleConfig[]>();
    for (const r of state.thuLaoRules) {
      const gid = r.groupId ?? r.tenQuyDinh;
      const arr = map.get(gid) ?? [];
      arr.push(r);
      map.set(gid, arr);
    }
    return Array.from(map.entries()).map(([groupId, rules]) => ({
      groupId,
      header: rules[0]!,
      rules: [...rules].sort((a, b) => a.tuThang - b.tuThang),
    }));
  }, [state.thuLaoRules]);

  const [tlDraft, setTlDraft] = useState<ThuLaoGroupDraft | null>(null);
  const [tlError, setTlError] = useState<string | null>(null);

  const openNewThuLaoGroup = () => {
    setTlError(null);
    setTlDraft({
      groupId: `grp_${Date.now().toString(36)}`,
      tenQuyDinh: 'Quyết định mới',
      hieuLucTuVn: '',
      hieuLucDenVn: '',
      khauTruGiamHoanTra: true,
      rows: [
        {
          id: `tl_${Date.now().toString(36)}_1`,
          tuThang: 1,
          denThang: '',
          tyLeText: sep === '.' ? '2,60' : '2.60',
          nguongLechD11MoiThe: 10,
        },
      ],
    });
  };

  const openEditThuLaoGroup = (groupId: string, rules: ThuLaoRuleConfig[]) => {
    const h = rules[0]!;
    setTlError(null);
    setTlDraft({
      groupId,
      tenQuyDinh: h.tenQuyDinh,
      hieuLucTuVn: ymToVnDisplay(h.hieuLucTu),
      hieuLucDenVn: h.hieuLucDen ? ymToVnDisplay(h.hieuLucDen) : '',
      khauTruGiamHoanTra: h.khauTruGiamHoanTra,
      rows: rules.map((r) => ({
        id: r.id,
        tuThang: r.tuThang,
        denThang: r.denThang !== null ? String(r.denThang) : '',
        tyLeText: formatRatePercentText(r.tyLe, sep),
        nguongLechD11MoiThe: r.nguongLechD11MoiThe,
      })),
    });
  };

  const handleSaveThuLaoGroup = () => {
    if (!tlDraft) return;
    if (!tlDraft.tenQuyDinh.trim()) {
      setTlError('Vui lòng nhập tên quy định.');
      return;
    }
    if (!tlDraft.hieuLucTuVn.trim()) {
      setTlError('Vui lòng nhập Hiệu lực từ tháng (không được bỏ trống, vd: 10/2026).');
      return;
    }
    const fromYm = vnDisplayToYm(tlDraft.hieuLucTuVn);
    if (!fromYm) {
      setTlError('Hiệu lực từ phải đúng định dạng tháng/năm (vd: 10/2022).');
      return;
    }
    const toYm = tlDraft.hieuLucDenVn.trim()
      ? vnDisplayToYm(tlDraft.hieuLucDenVn)
      : null;
    if (tlDraft.hieuLucDenVn.trim() && !toYm) {
      setTlError('Hiệu lực đến phải để trống (Hiện tại) hoặc đúng dạng tháng/năm (vd: 09/2026).');
      return;
    }
    const rangeCheck = validateThuLaoGroupEffectiveRange({
      groupId: tlDraft.groupId,
      hieuLucTu: fromYm,
      hieuLucDen: toYm,
      existingRules: state.thuLaoRules,
    });
    if (!rangeCheck.ok) {
      setTlError(rangeCheck.error ?? 'Khoảng thời gian hiệu lực không hợp lệ.');
      return;
    }
    if (tlDraft.rows.length === 0) {
      setTlError('Quy định phải có ít nhất 1 dòng phương thức đóng.');
      return;
    }

    const built: ThuLaoRuleConfig[] = tlDraft.rows.map((row, idx) => ({
      id: row.id || `${tlDraft.groupId}_${idx + 1}`,
      groupId: tlDraft.groupId,
      tenQuyDinh: tlDraft.tenQuyDinh.trim(),
      hieuLucTu: fromYm,
      hieuLucDen: toYm,
      tuThang: Math.max(1, Math.trunc(row.tuThang)),
      denThang: row.denThang.trim() ? Math.trunc(Number(row.denThang)) : null,
      tyLe: parseRatePercentInput(row.tyLeText),
      khauTruGiamHoanTra: tlDraft.khauTruGiamHoanTra,
      nguongLechD11MoiThe: Math.max(0, Math.round(row.nguongLechD11MoiThe)),
    }));

    upsertThuLaoGroup(tlDraft.groupId, built);
    setTlDraft(null);
    setTlError(null);
  };

  // 4, 5, 6: Loại UNC, Loại PS, Lý do 5 nhóm
  const [newUncName, setNewUncName] = useState('');
  const [newUncThoaiThu, setNewUncThoaiThu] = useState(false);

  const [newPsName, setNewPsName] = useState('');
  const [newPsThuLao, setNewPsThuLao] = useState(true);
  const [newPsCsskbd, setNewPsCsskbd] = useState(true);
  const [newPsHoanTra, setNewPsHoanTra] = useState(false);

  const [reasonTab, setReasonTab] = useState<ReasonCategory>('override_dot');
  const [newReasonLabel, setNewReasonLabel] = useState('');
  const [newReasonRequireDetail, setNewReasonRequireDetail] = useState(false);

  const [editingUnc, setEditingUnc] = useState<UncTypeConfig | null>(null);
  const [editingPs, setEditingPs] = useState<PhatSinhTypeConfig | null>(null);
  const [editingReason, setEditingReason] = useState<ReasonItemConfig | null>(null);

  const formatNsUnitPrice = (val: number) =>
    formatCurrency(val, sep, Number.isInteger(val) ? 0 : 2);

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-lg font-bold text-slate-900">
          Tham số Tách số thu HSSV
        </h2>
        <p className="text-xs text-slate-500">
          {isAdmin
            ? 'Quản lý danh sách Kỳ báo cáo và các danh mục dùng chung cho tất cả các kỳ báo cáo (Mức đóng, Tỷ lệ thù lao, Loại UNC, Loại phát sinh, Lý do).'
            : 'Bạn đang ở chế độ Chỉ xem (chỉ Admin mới được chỉnh sửa tham số).'}
        </p>
      </div>

      {/* 1. Danh sách Kỳ báo cáo & Nguồn số liệu năm trước */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <h3 className="text-sm font-bold uppercase tracking-wide text-sky-800">
            1. Danh sách Kỳ báo cáo &amp; Nguồn số liệu năm trước
          </h3>
          {isAdmin && !showAddKyForm && (
            <button
              type="button"
              onClick={() => {
                setPeriodMsg(null);
                setShowAddKyForm(true);
              }}
              className="inline-flex items-center gap-1 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
            >
              <Plus className="h-3.5 w-3.5" /> Thêm kỳ báo cáo mới
            </button>
          )}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Kỳ báo cáo</th>
                <th className="p-2">Năm báo cáo (Y1)</th>
                <th className="p-2">Nguồn dữ liệu năm trước</th>
                <th className="p-2 text-right">Đơn vị đã nhập liệu</th>
                <th className="p-2 text-center">Trạng thái kỳ</th>
                {isAdmin && <th className="p-2 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {state.kyBaoCaos.map((k: KyBaoCao) => {
                const isEditing = editingKy?.id === k.id;
                const isLocked = k.trangThai === 'locked';
                const dataCount = unitDataCountMap.get(k.id) ?? 0;
                const srcKy = state.kyBaoCaos.find((x) => x.id === k.sourceKyId);

                return (
                  <tr key={k.id} className="border-b border-slate-100">
                    <td className="p-2 font-bold text-sky-900">
                      Kỳ báo cáo năm {isEditing ? editingKy.namHienTai : k.namHienTai}
                      {k.id === activeKy.id && (
                        <span className="ml-2 rounded-full bg-sky-100 px-2 py-0.5 text-[10px] font-semibold text-sky-800">
                          Đang mở
                        </span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <input
                          type="number"
                          value={editingKy.namHienTai}
                          onChange={(e) =>
                            setEditingKy((cur) =>
                              cur ? { ...cur, namHienTai: Number(e.target.value) } : null
                            )
                          }
                          className="w-24 rounded border border-sky-400 px-2 py-1 text-xs font-semibold"
                        />
                      ) : (
                        <span className="font-mono font-semibold">{k.namHienTai}</span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <div className="flex flex-wrap items-center gap-2">
                          <select
                            value={editingKy.slNamTruocMode}
                            onChange={(e) =>
                              setEditingKy((cur) =>
                                cur
                                  ? {
                                      ...cur,
                                      slNamTruocMode: e.target.value as 'carry_forward' | 'import',
                                    }
                                  : null
                              )
                            }
                            className="rounded border border-sky-400 bg-white px-2 py-1 text-xs"
                          >
                            <option value="carry_forward">Tự động lấy từ kỳ báo cáo năm trước</option>
                            <option value="import">Import dữ liệu DS năm trước</option>
                          </select>

                          {editingKy.slNamTruocMode === 'carry_forward' ? (
                            <select
                              value={editingKy.sourceKyId}
                              onChange={(e) =>
                                setEditingKy((cur) =>
                                  cur ? { ...cur, sourceKyId: e.target.value } : null
                                )
                              }
                              className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                            >
                              <option value="">-- Chọn kỳ báo cáo nguồn --</option>
                              {state.kyBaoCaos
                                .filter((other) => other.id !== k.id)
                                .map((other) => (
                                  <option key={other.id} value={other.id}>
                                    Kỳ báo cáo năm {other.namHienTai}
                                  </option>
                                ))}
                            </select>
                          ) : (
                            <span className="text-[11px] font-medium text-sky-800">
                              Import file tại menu Import &amp; Sao lưu → tab SL năm trước
                            </span>
                          )}
                        </div>
                      ) : (
                        <span className="text-slate-700">
                          {k.slNamTruocMode === 'carry_forward'
                            ? `Tự động lấy từ ${srcKy ? `Kỳ báo cáo năm ${srcKy.namHienTai}` : 'kỳ báo cáo trước'}`
                            : 'Import danh sách năm trước'}
                        </span>
                      )}
                    </td>
                    <td className="tabular-nums p-2 text-right font-semibold">
                      {dataCount > 0 ? (
                        <span className="rounded bg-amber-50 px-2 py-0.5 text-amber-800">
                          {dataCount} đơn vị
                        </span>
                      ) : (
                        <span className="text-slate-400">0 (trống)</span>
                      )}
                    </td>
                    <td className="p-2 text-center">
                      {isLocked ? (
                        <span className="inline-flex items-center gap-1 rounded-full bg-rose-100 px-2.5 py-0.5 text-[11px] font-bold text-rose-800">
                          <Lock className="h-3 w-3" /> Đã khóa
                        </span>
                      ) : (
                        <span className="rounded-full bg-emerald-100 px-2.5 py-0.5 text-[11px] font-bold text-emerald-800">
                          Đang mở
                        </span>
                      )}
                    </td>
                    {isAdmin && (
                      <td className="p-2 text-right">
                        <div className="inline-flex items-center gap-1">
                          {isEditing ? (
                            <>
                              <button
                                type="button"
                                onClick={() => {
                                  const res = updatePeriod(k.id, {
                                    namHienTai: editingKy.namHienTai,
                                    slNamTruocMode: editingKy.slNamTruocMode,
                                    sourceKyId: editingKy.sourceKyId || null,
                                  });
                                  setPeriodMsg(
                                    res.ok
                                      ? {
                                          ok: true,
                                          text: `Đã cập nhật Kỳ báo cáo năm ${editingKy.namHienTai}.`,
                                        }
                                      : { ok: false, text: res.error ?? 'Lỗi cập nhật' }
                                  );
                                  if (res.ok) setEditingKy(null);
                                }}
                                className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                              >
                                <Check className="h-3 w-3" /> Lưu
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingKy(null)}
                                className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                              >
                                <X className="h-3 w-3" /> Hủy
                              </button>
                            </>
                          ) : (
                            <>
                              <button
                                type="button"
                                onClick={() =>
                                  askConfirm(
                                    {
                                      title: isLocked ? 'Mở khóa kỳ báo cáo' : 'Khóa số liệu kỳ báo cáo',
                                      message: isLocked
                                        ? `Mở khóa Kỳ báo cáo năm ${k.namHienTai} để cho phép chỉnh sửa, import và xóa dữ liệu?`
                                        : `Khóa toàn bộ số liệu Kỳ báo cáo năm ${k.namHienTai}? Sau khi khóa sẽ không thể chỉnh sửa, import hay xóa dữ liệu trong kỳ cho đến khi Admin mở khóa lại.`,
                                      confirmText: isLocked ? 'Mở khóa kỳ' : 'Khóa kỳ',
                                    },
                                    () => {
                                      const res = togglePeriodLock(k.id, !isLocked);
                                      if (!res.ok) {
                                        setPeriodMsg({ ok: false, text: res.error ?? 'Lỗi thao tác' });
                                        return;
                                      }
                                      setEditingKy(null);
                                      setPeriodMsg({
                                        ok: true,
                                        text: isLocked
                                          ? `Đã mở khóa Kỳ báo cáo năm ${k.namHienTai}.`
                                          : `Đã khóa số liệu Kỳ báo cáo năm ${k.namHienTai}.`,
                                      });
                                    }
                                  )
                                }
                                className={`inline-flex items-center gap-1 rounded px-2 py-0.5 text-[11px] font-semibold ${
                                  isLocked
                                    ? 'border border-emerald-300 bg-emerald-50 text-emerald-800 hover:bg-emerald-100'
                                    : 'border border-amber-300 bg-amber-50 text-amber-800 hover:bg-amber-100'
                                }`}
                              >
                                {isLocked ? (
                                  <>
                                    <Unlock className="h-3 w-3" /> Mở khóa
                                  </>
                                ) : (
                                  <>
                                    <Lock className="h-3 w-3" /> Khóa kỳ
                                  </>
                                )}
                              </button>
                              {!isLocked && (
                                <>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setPeriodMsg(null);
                                      setEditingKy({
                                        id: k.id,
                                        namHienTai: k.namHienTai,
                                        slNamTruocMode: k.slNamTruocMode ?? 'import',
                                        sourceKyId: k.sourceKyId ?? '',
                                      });
                                    }}
                                    className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                  >
                                    <Pencil className="h-3 w-3" /> Sửa
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      askConfirm(
                                        {
                                          title: 'Xóa kỳ báo cáo',
                                          message: `Bạn có chắc chắn muốn xóa Kỳ báo cáo năm ${k.namHienTai}? Hành động này không thể hoàn tác.`,
                                        },
                                        () => {
                                          const res = deletePeriod(k.id);
                                          setPeriodMsg(
                                            res.ok
                                              ? {
                                                  ok: true,
                                                  text: `Đã xóa Kỳ báo cáo năm ${k.namHienTai}.`,
                                                }
                                              : { ok: false, text: res.error ?? 'Không thể xóa' }
                                          );
                                        }
                                      );
                                    }}
                                    title="Xóa kỳ báo cáo (chỉ xóa được khi toàn bộ mã đơn vị chưa có số liệu)"
                                    className="rounded p-1 text-rose-600 hover:bg-rose-50"
                                  >
                                    <Trash2 className="h-3.5 w-3.5" />
                                  </button>
                                </>
                              )}
                            </>
                          )}
                        </div>
                      </td>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {isAdmin && showAddKyForm && (
          <div className="mt-4 rounded-lg border border-sky-200 bg-sky-50/50 p-3 text-xs">
            <div className="mb-2 flex items-center justify-between">
              <span className="font-bold text-sky-900">
                Thêm mới Kỳ báo cáo năm {newYear}
              </span>
              <button
                type="button"
                onClick={() => setShowAddKyForm(false)}
                className="rounded border border-slate-300 bg-white px-2.5 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
              >
                Hủy
              </button>
            </div>
            <div className="flex flex-wrap items-end gap-3">
              <div>
                <label className="mb-1 block font-semibold text-slate-700">Năm báo cáo (Y1)</label>
                <input
                  type="number"
                  value={newYear}
                  onChange={(e) => setNewYear(Number(e.target.value))}
                  className="w-28 rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-semibold"
                />
              </div>

              <div>
                <label className="mb-1 block font-semibold text-slate-700">
                  Nguồn dữ liệu năm trước
                </label>
                <select
                  value={newSlMode}
                  onChange={(e) =>
                    setNewSlMode(e.target.value as 'carry_forward' | 'import')
                  }
                  className="rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-medium"
                >
                  <option value="carry_forward">
                    Tự động lấy số liệu còn hạn từ kỳ báo cáo năm trước
                  </option>
                  <option value="import">Import dữ liệu DS năm trước (.xlsx)</option>
                </select>
              </div>

              {newSlMode === 'carry_forward' ? (
                <div>
                  <label className="mb-1 block font-semibold text-slate-700">
                    Lấy từ kỳ báo cáo
                  </label>
                  <select
                    value={carryFromKyId}
                    onChange={(e) => setCarryFromKyId(e.target.value)}
                    className="rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
                  >
                    {state.kyBaoCaos.map((k) => (
                      <option key={k.id} value={k.id}>
                        Kỳ báo cáo năm {k.namHienTai}
                      </option>
                    ))}
                  </select>
                </div>
              ) : (
                <div className="rounded border border-sky-200 bg-white px-3 py-1.5 text-[11px] font-medium text-sky-800">
                  Sau khi tạo, Admin thực hiện import dữ liệu tại menu{' '}
                  <strong>Import &amp; Sao lưu → tab SL năm trước</strong>.
                </div>
              )}

              <button
                type="button"
                onClick={() => {
                  const res = createNextPeriod(
                    newYear,
                    newSlMode,
                    newSlMode === 'carry_forward' ? carryFromKyId : undefined
                  );
                  if (!res.ok) {
                    setPeriodMsg({ ok: false, text: res.error ?? 'Lỗi tạo kỳ báo cáo' });
                    return;
                  }
                  setPeriodMsg({
                    ok: true,
                    text:
                      newSlMode === 'carry_forward'
                        ? `Đã tạo Kỳ báo cáo năm ${newYear}. Vui lòng vào menu Import & Sao lưu → tab SL năm trước để bấm tải dữ liệu từ kỳ báo cáo năm trước.`
                        : `Đã tạo Kỳ báo cáo năm ${newYear}. Vui lòng vào menu Import & Sao lưu → tab SL năm trước để import file Excel.`,
                  });
                  setShowAddKyForm(false);
                }}
                className="inline-flex items-center gap-1 rounded bg-teal-700 px-3.5 py-1.5 font-semibold text-white hover:bg-teal-800"
              >
                <Plus className="h-3.5 w-3.5" /> Thêm kỳ báo cáo năm {newYear}
              </button>
            </div>
          </div>
        )}

        {periodMsg && (
          <div
            className={`mt-2 rounded-lg px-3 py-2 text-xs font-semibold ${
              periodMsg.ok ? 'bg-teal-50 text-teal-800' : 'bg-rose-50 text-rose-700'
            }`}
          >
            {periodMsg.text}
          </div>
        )}
      </section>

      {/* 2. Danh mục Mức đóng (Dùng chung cho tất cả các kỳ báo cáo) */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <div className="mb-3 flex flex-wrap items-start justify-between gap-2">
          <div>
            <h3 className="mb-1 text-sm font-bold uppercase tracking-wide text-sky-800">
              2. Danh mục Mức đóng (Dùng chung cho tất cả các kỳ báo cáo)
            </h3>
            <p className="text-xs text-slate-500">
              Làm tròn đơn giá Đối tượng đóng. Đơn giá NSNN hỗ trợ tùy chọn làm tròn theo <strong>D03a-TS</strong> (= ĐG Tổng − ĐG ĐT, tròn số ngay từng dòng) hoặc <strong>B02a-TS</strong> (= ĐG ĐT ÷ tỷ lệ ĐT × tỷ lệ NSNN, chỉ làm tròn số tổng đơn vị).
            </p>
          </div>
          {isAdmin && !showMdForm && (
            <button
              type="button"
              onClick={openNewMucDong}
              className="inline-flex shrink-0 items-center gap-1 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
            >
              <Plus className="h-3.5 w-3.5" /> Thêm mức đóng mới
            </button>
          )}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Mã mức</th>
                <th className="p-2">Tên mức đóng</th>
                <th className="p-2 text-right">Lương CS</th>
                <th className="p-2 text-right">ĐT (%)</th>
                <th className="p-2 text-right">NSNN (%)</th>
                <th className="p-2">Cách tính NSNN</th>
                <th className="p-2 text-right">ĐG ĐT (làm tròn)</th>
                <th className="p-2 text-right">ĐG NSNN</th>
                <th className="p-2 text-right">ĐG Tổng</th>
                <th className="p-2">Áp dụng kỳ báo cáo</th>
                {isAdmin && <th className="p-2 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {activeMucDongs.map((m) => {
                const nsPct =
                  m.tyLeNs !== undefined
                    ? Math.round(m.tyLeNs * 100)
                    : Math.round((m.tyLeNsTw + m.tyLeNsDp) * 100);
                const mode = m.nsnnRoundingMode ?? 'D03a-TS';
                return (
                  <tr key={m.id} className="border-b border-slate-100">
                    <td className="p-2 font-mono font-semibold">{m.maMuc}</td>
                    <td className="p-2">{m.tenMuc}</td>
                    <td className="tabular-nums p-2 text-right">{formatCurrency(m.luongCoSo, sep)}</td>
                    <td className="p-2 text-right">{Math.round(m.tyLeDt * 100)}%</td>
                    <td className="p-2 text-right">{nsPct}%</td>
                    <td className="p-2">
                      <span
                        className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                          mode === 'B02a-TS'
                            ? 'bg-indigo-50 text-indigo-700'
                            : 'bg-sky-50 text-sky-800'
                        }`}
                      >
                        {mode}
                      </span>
                    </td>
                    <td className="tabular-nums p-2 text-right font-bold text-sky-800">
                      {formatCurrency(m.donGiaDt, sep)}
                    </td>
                    <td className="tabular-nums p-2 text-right font-semibold text-slate-700">
                      {formatNsUnitPrice(m.donGiaNsTong)}
                    </td>
                    <td className="tabular-nums p-2 text-right font-bold text-teal-700">
                      {formatNsUnitPrice(m.donGiaTong)}
                    </td>
                    <td className="p-2">
                      {m.appliedKyIds && m.appliedKyIds.length > 0 ? (
                        <div className="flex flex-wrap gap-1">
                          {sortedKys
                            .filter((k) => m.appliedKyIds?.includes(k.id))
                            .map((k) => (
                              <span
                                key={k.id}
                                className={`rounded px-1.5 py-0.5 text-[10px] font-bold ${
                                  k.id === activeKy.id
                                    ? 'bg-emerald-100 text-emerald-800'
                                    : 'bg-slate-100 text-slate-700'
                                }`}
                              >
                                Năm {k.namHienTai}
                              </span>
                            ))}
                        </div>
                      ) : (
                        <span className="text-[11px] italic text-slate-400">Chưa gắn kỳ</span>
                      )}
                    </td>
                    {isAdmin && (
                      <td className="p-2 text-right">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => {
                              setEditingMdId(m.id);
                              setMaMuc(m.maMuc);
                              setTenMuc(m.tenMuc);
                              setLcs(m.luongCoSo);
                              setLcsText(String(m.luongCoSo));
                              const bhytPct = Number((m.tyLeBhyt * 100).toFixed(2));
                              setTyLeBhytPct(bhytPct);
                              setTyLeBhytText(formatDecimalNumber(bhytPct));
                              setTyLeDtPct(Number((m.tyLeDt * 100).toFixed(2)));
                              setNsnnRoundingMode(m.nsnnRoundingMode ?? 'D03a-TS');
                              setAppliedKyIds(m.appliedKyIds ?? []);
                              setShowMdForm(true);
                            }}
                            title="Sửa mức đóng"
                            className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                          >
                            <Pencil className="h-3 w-3" /> Sửa
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              askConfirm(
                                {
                                  title: 'Xóa mức đóng',
                                  message: `Bạn có chắc chắn muốn xóa mức đóng "${m.maMuc} — ${m.tenMuc}"?`,
                                },
                                () => deleteMucDong(m.id)
                              )
                            }
                            title="Xóa mức đóng"
                            className="rounded p-1 text-rose-600 hover:bg-rose-50"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      </td>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>

        {isAdmin && showMdForm && (
          <div className="mt-4 rounded-lg border border-sky-200 bg-sky-50/50 p-3 text-xs">
            <div className="mb-2 flex flex-wrap items-center justify-between gap-2 font-bold text-slate-700">
              <span>{editingMdId ? 'Đang sửa mức đóng' : 'Thêm mới mức đóng'}</span>
              <span className="font-normal">
                Xem trước: ĐG ĐT{' '}
                <strong className="text-sky-800">{formatCurrency(previewMd.donGiaDt, sep)}</strong> • ĐG NSNN{' '}
                <strong>{formatNsUnitPrice(previewMd.donGiaNsTong)}</strong> • Tổng{' '}
                <strong className="text-teal-700">{formatNsUnitPrice(previewMd.donGiaTong)}</strong>
              </span>
            </div>
            <div className="grid gap-2.5 sm:grid-cols-2 lg:grid-cols-7">
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                  Mã mức đóng
                </label>
                <input
                  value={maMuc}
                  onChange={(e) => setMaMuc(e.target.value)}
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                />
              </div>
              <div className="lg:col-span-2">
                <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                  Tên mức đóng
                </label>
                <input
                  value={tenMuc}
                  onChange={(e) => setTenMuc(e.target.value)}
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                  Lương cơ sở (đ)
                </label>
                <input
                  type="text"
                  inputMode="numeric"
                  value={lcsFocused ? lcsText : formatCurrency(lcs, sep)}
                  onFocus={() => {
                    setLcsFocused(true);
                    setLcsText(String(lcs));
                  }}
                  onChange={(e) => {
                    setLcsText(e.target.value);
                    const parsed = parseSmartNumber(e.target.value);
                    if (!Number.isNaN(parsed)) setLcs(Math.round(parsed));
                  }}
                  onBlur={() => {
                    setLcsFocused(false);
                    const parsed = parseSmartNumber(lcsText);
                    if (!Number.isNaN(parsed)) {
                      setLcs(Math.round(parsed));
                    } else {
                      setLcsText(String(lcs));
                    }
                  }}
                  className="tabular-nums w-full rounded border border-slate-300 bg-white px-2 py-1 text-right text-xs font-semibold"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                  Tỷ lệ BHYT (%)
                </label>
                <input
                  type="text"
                  value={tyLeBhytText}
                  onChange={(e) => {
                    setTyLeBhytText(e.target.value);
                    const parsed = parseDecimalInput(e.target.value);
                    if (!Number.isNaN(parsed)) setTyLeBhytPct(parsed);
                  }}
                  onBlur={() => {
                    setTyLeBhytText(formatDecimalNumber(tyLeBhytPct));
                  }}
                  className="tabular-nums w-full rounded border border-slate-300 bg-white px-2 py-1 text-right text-xs font-semibold"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                  ĐT (%) / NSNN ({tyLeNsPct}%)
                </label>
                <input
                  type="number"
                  step="1"
                  value={tyLeDtPct}
                  onChange={(e) => setTyLeDtPct(Number(e.target.value))}
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1 text-right text-xs"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-600">
                  Cách làm tròn NSNN
                </label>
                <select
                  value={nsnnRoundingMode}
                  onChange={(e) =>
                    setNsnnRoundingMode(e.target.value as 'D03a-TS' | 'B02a-TS')
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                >
                  <option value="D03a-TS">D03a-TS (Tổng − ĐT)</option>
                  <option value="B02a-TS">B02a-TS (Chia ngược ĐT)</option>
                </select>
              </div>
            </div>
            <div className="mt-2.5 flex flex-wrap items-center gap-2 rounded border border-sky-100 bg-white px-2.5 py-2">
              <span className="text-[11px] font-semibold text-slate-600">
                Áp dụng cho kỳ báo cáo (có thể chọn nhiều kỳ):
              </span>
              {sortedKys.map((k) => {
                const checked = appliedKyIds.includes(k.id);
                return (
                  <label
                    key={k.id}
                    className={`inline-flex cursor-pointer items-center gap-1.5 rounded-md border px-2 py-1 text-[11px] font-semibold transition ${
                      checked
                        ? 'border-sky-600 bg-sky-50 text-sky-900'
                        : 'border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100'
                    }`}
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleAppliedKy(k.id)}
                      className="rounded border-slate-300 text-sky-700"
                    />
                    <span>Năm {k.namHienTai}</span>
                  </label>
                );
              })}
            </div>
            <div className="mt-2.5 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  setEditingMdId(null);
                  setShowMdForm(false);
                }}
                className="rounded border border-slate-300 bg-white px-3 py-1 font-semibold text-slate-700 hover:bg-slate-100"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={() => {
                  upsertMucDong({
                    id: editingMdId ?? `md-global-${maMuc}`,
                    kyId: 'global',
                    maMuc,
                    tenMuc,
                    luongCoSo: lcs,
                    tyLeBhyt: tyLeBhytPct / 100,
                    tyLeDt: tyLeDtPct / 100,
                    tyLeNs: tyLeNsPct / 100,
                    nsnnRoundingMode,
                    appliedKyIds,
                  });
                  setEditingMdId(null);
                  setShowMdForm(false);
                }}
                className="inline-flex items-center gap-1 rounded bg-sky-700 px-3 py-1 font-semibold text-white hover:bg-sky-800"
              >
                <Check className="h-3.5 w-3.5" /> Lưu mức đóng
              </button>
            </div>
          </div>
        )}
      </section>

      {/* 3. Danh mục Tỷ lệ thù lao theo Nhóm Quy định (Dùng chung cho tất cả các kỳ báo cáo) */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 className="text-sm font-bold uppercase tracking-wide text-sky-800">
              3. Danh mục Tỷ lệ Thù lao theo Nhóm Quy định (Dùng chung cho tất cả các kỳ báo cáo)
            </h3>
            <p className="text-xs text-slate-500">
              Hiệu lực tính theo tháng/năm phát sinh; tỷ lệ dùng dấu thập phân ({sep === '.' ? 'dấu phẩy' : 'dấu chấm'}) ngược với dấu ngăn cách hàng nghìn.
            </p>
          </div>
          {isAdmin && !tlDraft && (
            <button
              type="button"
              onClick={openNewThuLaoGroup}
              className="inline-flex items-center gap-1 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
            >
              <Plus className="h-3.5 w-3.5" /> Thêm quy định thù lao
            </button>
          )}
        </div>

        {/* Form Thêm / Sửa Nhóm quy định (cho phép thêm nhiều dòng Phương thức đóng) */}
        {isAdmin && tlDraft && (
          <div className="mb-4 rounded-xl border border-sky-300 bg-sky-50/50 p-4 text-xs">
            <div className="mb-2.5 font-bold text-sky-900">
              Thiết lập Nhóm Quy định Tỷ lệ Thù lao
            </div>
            <div className="grid gap-2.5 sm:grid-cols-2 lg:grid-cols-4">
              <div className="lg:col-span-2">
                <label className="mb-1 block text-[11px] font-semibold text-slate-700">
                  Tên quy định (Quyết định)
                </label>
                <input
                  value={tlDraft.tenQuyDinh}
                  onChange={(e) =>
                    setTlDraft((d) => (d ? { ...d, tenQuyDinh: e.target.value } : null))
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-700">
                  Hiệu lực từ (MM/YYYY) <span className="text-rose-600">*</span>
                </label>
                <input
                  required
                  value={tlDraft.hieuLucTuVn}
                  placeholder="vd: 10/2026"
                  onChange={(e) =>
                    setTlDraft((d) => (d ? { ...d, hieuLucTuVn: e.target.value } : null))
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-slate-700">
                  Hiệu lực đến (MM/YYYY hoặc trống)
                </label>
                <input
                  value={tlDraft.hieuLucDenVn}
                  placeholder="Hiện tại"
                  onChange={(e) =>
                    setTlDraft((d) => (d ? { ...d, hieuLucDenVn: e.target.value } : null))
                  }
                  className="w-full rounded border border-slate-300 bg-white px-2.5 py-1.5"
                />
              </div>
            </div>

            <div className="mt-2.5">
              <label className="inline-flex cursor-pointer items-center gap-2 font-semibold text-slate-800">
                <input
                  type="checkbox"
                  checked={tlDraft.khauTruGiamHoanTra}
                  onChange={(e) =>
                    setTlDraft((d) =>
                      d ? { ...d, khauTruGiamHoanTra: e.target.checked } : null
                    )
                  }
                />
                <span>Thu hồi thù lao đối với phát sinh giảm hoàn trả</span>
              </label>
            </div>

            {(() => {
              const isAddingNew = !thuLaoGroups.some((g) => g.groupId === tlDraft.groupId);
              const openPrev = thuLaoGroups.filter(
                (g) => g.groupId !== tlDraft.groupId && !g.header.hieuLucDen
              );
              if (!isAddingNew || openPrev.length === 0) return null;
              return (
                <div className="mt-2.5 rounded-lg border border-amber-300 bg-amber-50 px-3 py-2 text-[11px] text-amber-900">
                  <strong>Lưu ý:</strong>{' '}
                  {openPrev.map((g) => `"${g.header.tenQuyDinh}" (từ ${ymToVnDisplay(g.header.hieuLucTu)})`).join(', ')}{' '}
                  đang để <strong>Hiệu lực đến = Hiện tại</strong>. Nếu quy định mới bắt đầu từ mốc sau đó, bạn cần bấm <strong>Sửa</strong> để điền <strong>Hiệu lực đến</strong> cho quy định cũ trước khi lưu quy định mới.
                </div>
              );
            })()}

            <div className="mt-3 rounded-lg border border-slate-200 bg-white p-3">
              <div className="mb-2 flex items-center justify-between">
                <span className="font-bold text-slate-700">
                  Chi tiết Phương thức đóng &amp; Tỷ lệ thù lao
                </span>
                <button
                  type="button"
                  onClick={() =>
                    setTlDraft((d) =>
                      d
                        ? {
                            ...d,
                            rows: [
                              ...d.rows,
                              {
                                id: `tl_${Date.now().toString(36)}_${d.rows.length + 1}`,
                                tuThang: 1,
                                denThang: '',
                                tyLeText: sep === '.' ? '2,50' : '2.50',
                                nguongLechD11MoiThe: 10,
                              },
                            ],
                          }
                        : null
                    )
                  }
                  className="inline-flex items-center gap-1 font-semibold text-sky-700 hover:underline"
                >
                  <Plus className="h-3.5 w-3.5" /> Thêm dòng phương thức đóng
                </button>
              </div>
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                    <th className="p-1.5">Phương thức đóng — Từ (tháng)</th>
                    <th className="p-1.5">Đến (tháng, trống = trở lên)</th>
                    <th className="p-1.5">Tỷ lệ (%)</th>
                    <th className="p-1.5">Ngưỡng làm tròn D11/thẻ (đ)</th>
                    <th className="p-1.5 text-right">Xóa</th>
                  </tr>
                </thead>
                <tbody>
                  {tlDraft.rows.map((row, idx) => (
                    <tr key={row.id} className="border-b border-slate-100">
                      <td className="p-1.5">
                        <input
                          type="number"
                          min={1}
                          value={row.tuThang}
                          onChange={(e) =>
                            setTlDraft((d) =>
                              d
                                ? {
                                    ...d,
                                    rows: d.rows.map((r, i) =>
                                      i === idx ? { ...r, tuThang: Number(e.target.value) } : r
                                    ),
                                  }
                                : null
                            )
                          }
                          className="w-24 rounded border border-slate-300 px-2 py-1 text-center"
                        />
                      </td>
                      <td className="p-1.5">
                        <input
                          type="number"
                          placeholder="Trở lên"
                          value={row.denThang}
                          onChange={(e) =>
                            setTlDraft((d) =>
                              d
                                ? {
                                    ...d,
                                    rows: d.rows.map((r, i) =>
                                      i === idx ? { ...r, denThang: e.target.value } : r
                                    ),
                                  }
                                : null
                            )
                          }
                          className="w-28 rounded border border-slate-300 px-2 py-1 text-center"
                        />
                      </td>
                      <td className="p-1.5">
                        <div className="inline-flex items-center gap-1">
                          <input
                            value={row.tyLeText}
                            onChange={(e) =>
                              setTlDraft((d) =>
                                d
                                  ? {
                                      ...d,
                                      rows: d.rows.map((r, i) =>
                                        i === idx ? { ...r, tyLeText: e.target.value } : r
                                      ),
                                    }
                                  : null
                              )
                            }
                            className="w-24 rounded border border-slate-300 px-2 py-1 text-right font-semibold"
                          />
                          <span>%</span>
                        </div>
                      </td>
                      <td className="p-1.5">
                        <div className="inline-flex items-center gap-1">
                          <input
                            type="number"
                            min={0}
                            value={row.nguongLechD11MoiThe}
                            onChange={(e) =>
                              setTlDraft((d) =>
                                d
                                  ? {
                                      ...d,
                                      rows: d.rows.map((r, i) =>
                                        i === idx
                                          ? { ...r, nguongLechD11MoiThe: Number(e.target.value) }
                                          : r
                                      ),
                                    }
                                  : null
                              )
                            }
                            className="w-20 rounded border border-slate-300 px-2 py-1 text-right font-semibold"
                          />
                          <span>đ</span>
                        </div>
                      </td>
                      <td className="p-1.5 text-right">
                        <button
                          type="button"
                          onClick={() =>
                            askConfirm(
                              {
                                title: 'Xóa dòng phương thức đóng',
                                message: `Bạn có chắc chắn muốn xóa dòng phương thức đóng này khỏi quy định "${tlDraft.tenQuyDinh}"?`,
                              },
                              () =>
                                setTlDraft((d) =>
                                  d
                                    ? { ...d, rows: d.rows.filter((_, i) => i !== idx) }
                                    : null
                                )
                            )
                          }
                          className="rounded p-1 text-rose-600 hover:bg-rose-50"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {tlError && <p className="mt-2 font-semibold text-rose-700">{tlError}</p>}

            <div className="mt-3 flex justify-end gap-2">
              <button
                type="button"
                onClick={() => {
                  setTlDraft(null);
                  setTlError(null);
                }}
                className="rounded border border-slate-300 bg-white px-3 py-1 font-semibold text-slate-700 hover:bg-slate-100"
              >
                Hủy
              </button>
              <button
                type="button"
                onClick={handleSaveThuLaoGroup}
                className="inline-flex items-center gap-1 rounded bg-sky-700 px-3 py-1 font-semibold text-white hover:bg-sky-800"
              >
                <Check className="h-3.5 w-3.5" /> Lưu quy định
              </button>
            </div>
          </div>
        )}

        <div className="space-y-3">
          {thuLaoGroups.map(({ groupId, header, rules }) => (
            <div key={groupId} className="overflow-hidden rounded-lg border border-slate-200">
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3.5 py-2 text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-bold text-slate-900">{header.tenQuyDinh}</span>
                  <span className="rounded bg-sky-100 px-2 py-0.5 font-semibold text-sky-800">
                    Hiệu lực: {ymToVnDisplay(header.hieuLucTu)} → {ymToVnDisplay(header.hieuLucDen)}
                  </span>
                  <span
                    className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                      header.khauTruGiamHoanTra
                        ? 'bg-rose-100 text-rose-700'
                        : 'bg-slate-200 text-slate-700'
                    }`}
                  >
                    {header.khauTruGiamHoanTra
                      ? 'Có thu hồi thù lao đối với phát sinh giảm hoàn trả'
                      : 'Không thu hồi thù lao đối với phát sinh giảm hoàn trả'}
                  </span>
                </div>
                {isAdmin && (
                  <div className="inline-flex items-center gap-1">
                    <button
                      type="button"
                      onClick={() => openEditThuLaoGroup(groupId, rules)}
                      className="inline-flex items-center gap-1 rounded border border-slate-200 bg-white px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                    >
                      <Pencil className="h-3 w-3" /> Sửa
                    </button>
                    <button
                      type="button"
                      onClick={() =>
                        askConfirm(
                          {
                            title: 'Xóa nhóm quy định thù lao',
                            message: `Bạn có chắc chắn muốn xóa quy định "${header.tenQuyDinh}" và toàn bộ các mức phương thức đóng kèm theo?`,
                          },
                          () => deleteThuLaoGroup(groupId)
                        )
                      }
                      className="rounded p-1 text-rose-600 hover:bg-rose-50"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                )}
              </div>
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-100 bg-white text-[11px] text-slate-500">
                    <th className="px-3.5 py-1.5">Phương thức đóng</th>
                    <th className="px-3.5 py-1.5 text-right">Ngưỡng làm tròn D11/thẻ</th>
                    <th className="px-3.5 py-1.5 text-right">Tỷ lệ thù lao</th>
                  </tr>
                </thead>
                <tbody>
                  {rules.map((r) => (
                    <tr key={r.id} className="border-b border-slate-100 last:border-b-0">
                      <td className="px-3.5 py-1.5 font-medium text-slate-800">
                        {r.denThang === null
                          ? `Từ ${r.tuThang} tháng trở lên`
                          : `Từ ${r.tuThang} đến ${r.denThang} tháng`}
                      </td>
                      <td className="tabular-nums px-3.5 py-1.5 text-right text-slate-700">
                        {formatCurrency(r.nguongLechD11MoiThe, sep)}
                      </td>
                      <td className="tabular-nums px-3.5 py-1.5 text-right font-bold text-slate-900">
                        {formatRatePercentText(r.tyLe, sep)}%
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ))}
        </div>
      </section>

      {/* 4. Danh mục Loại UNC (Dùng chung cho tất cả các kỳ báo cáo) */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold uppercase tracking-wide text-sky-800">
          4. Danh mục Loại chứng từ UNC (Dùng chung cho tất cả các kỳ báo cáo)
        </h3>
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Tên loại UNC</th>
                <th className="p-2">Là loại Thoái thu</th>
                <th className="p-2">Trạng thái sử dụng</th>
                {isAdmin && <th className="p-2 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {state.uncTypes.map((u) => {
                const isEditing = editingUnc?.id === u.id;
                return (
                  <tr key={u.id} className="border-b border-slate-100">
                    <td className="p-2">
                      {isEditing ? (
                        <input
                          value={editingUnc.tenLoai}
                          onChange={(e) =>
                            setEditingUnc((cur) =>
                              cur ? { ...cur, tenLoai: e.target.value } : null
                            )
                          }
                          className="w-full max-w-xs rounded border border-sky-400 bg-white px-2 py-1 text-xs font-medium"
                        />
                      ) : (
                        <span className="font-medium text-slate-900">{u.tenLoai}</span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <label className="inline-flex items-center gap-1.5">
                          <input
                            type="checkbox"
                            checked={editingUnc.isThoaiThu}
                            onChange={(e) =>
                              setEditingUnc((cur) =>
                                cur ? { ...cur, isThoaiThu: e.target.checked } : null
                              )
                            }
                          />
                          <span>Là Thoái thu</span>
                        </label>
                      ) : (
                        <span
                          className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                            u.isThoaiThu
                              ? 'bg-rose-100 text-rose-700'
                              : 'bg-slate-100 text-slate-600'
                          }`}
                        >
                          {u.isThoaiThu ? 'Có (Thoái thu)' : 'Không'}
                        </span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <label className="inline-flex items-center gap-1.5">
                          <input
                            type="checkbox"
                            checked={editingUnc.isActive}
                            onChange={(e) =>
                              setEditingUnc((cur) =>
                                cur ? { ...cur, isActive: e.target.checked } : null
                              )
                            }
                          />
                          <span>{editingUnc.isActive ? 'Đang dùng' : 'Đã ẩn'}</span>
                        </label>
                      ) : (
                        <span
                          className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                            u.isActive
                              ? 'bg-emerald-50 text-emerald-700'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {u.isActive ? 'Đang dùng' : 'Đã ẩn'}
                        </span>
                      )}
                    </td>
                    {isAdmin && (
                      <td className="p-2 text-right">
                        <div className="inline-flex items-center gap-1">
                          {isEditing ? (
                            <>
                              <button
                                type="button"
                                onClick={() => {
                                  if (editingUnc && editingUnc.tenLoai.trim()) {
                                    upsertUncType({
                                      ...editingUnc,
                                      tenLoai: editingUnc.tenLoai.trim(),
                                    });
                                  }
                                  setEditingUnc(null);
                                }}
                                className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                              >
                                <Check className="h-3 w-3" /> Lưu
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingUnc(null)}
                                className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                              >
                                <X className="h-3 w-3" /> Hủy
                              </button>
                            </>
                          ) : (
                            <>
                              <button
                                type="button"
                                onClick={() => setEditingUnc({ ...u })}
                                className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                              >
                                <Pencil className="h-3 w-3" /> Sửa
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  askConfirm(
                                    {
                                      title: 'Xóa loại chứng từ UNC',
                                      message: `Bạn có chắc chắn muốn xóa loại UNC "${u.tenLoai}"?`,
                                    },
                                    () => deleteUncType(u.id)
                                  )
                                }
                                className="rounded p-1 text-rose-600 hover:bg-rose-50"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        {isAdmin && (
          <div className="mt-3 flex flex-wrap items-center gap-2 rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs">
            <input
              value={newUncName}
              onChange={(e) => setNewUncName(e.target.value)}
              placeholder="Tên loại UNC mới..."
              className="w-56 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs"
            />
            <label className="inline-flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={newUncThoaiThu}
                onChange={(e) => setNewUncThoaiThu(e.target.checked)}
              />
              <span>Là loại Thoái thu</span>
            </label>
            <button
              type="button"
              onClick={() => {
                if (!newUncName.trim()) return;
                upsertUncType({
                  id: `unc_${Date.now().toString(36)}`,
                  tenLoai: newUncName.trim(),
                  isThoaiThu: newUncThoaiThu,
                  isActive: true,
                });
                setNewUncName('');
                setNewUncThoaiThu(false);
              }}
              className="inline-flex items-center gap-1 rounded bg-sky-700 px-3 py-1 font-semibold text-white hover:bg-sky-800"
            >
              <Plus className="h-3.5 w-3.5" /> Thêm loại UNC
            </button>
          </div>
        )}
      </section>

      {/* 5. Danh mục Loại phát sinh & Quy tắc Tính Thù lao / Trích CSSKBĐ (Dùng chung) */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold uppercase tracking-wide text-sky-800">
          5. Danh mục Loại phát sinh &amp; Quy tắc Tính Thù lao / Trích CSSKBĐ (Dùng chung cho tất cả các kỳ báo cáo)
        </h3>
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Tên loại phát sinh</th>
                <th className="p-2">Có tính thù lao</th>
                <th className="p-2">Có trích CSSKBĐ</th>
                <th className="p-2">Là Giảm hoàn trả</th>
                <th className="p-2">Trạng thái sử dụng</th>
                {isAdmin && <th className="p-2 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {state.phatSinhTypes.map((ps) => {
                const isEditing = editingPs?.id === ps.id;
                return (
                  <tr key={ps.id} className="border-b border-slate-100">
                    <td className="p-2">
                      {isEditing ? (
                        <input
                          value={editingPs.tenLoai}
                          onChange={(e) =>
                            setEditingPs((cur) =>
                              cur ? { ...cur, tenLoai: e.target.value } : null
                            )
                          }
                          className="w-full max-w-xs rounded border border-sky-400 bg-white px-2 py-1 text-xs font-medium"
                        />
                      ) : (
                        <span className="font-medium text-slate-900">{ps.tenLoai}</span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <label className="inline-flex items-center gap-1.5">
                          <input
                            type="checkbox"
                            checked={editingPs.tinhThuLao}
                            onChange={(e) =>
                              setEditingPs((cur) =>
                                cur ? { ...cur, tinhThuLao: e.target.checked } : null
                              )
                            }
                          />
                          <span>Tính thù lao</span>
                        </label>
                      ) : (
                        <span
                          className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                            ps.tinhThuLao
                              ? 'bg-indigo-50 text-indigo-700'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {ps.tinhThuLao ? 'Có tính thù lao' : 'Không'}
                        </span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <label className="inline-flex items-center gap-1.5">
                          <input
                            type="checkbox"
                            checked={editingPs.trichCsskbd}
                            onChange={(e) =>
                              setEditingPs((cur) =>
                                cur ? { ...cur, trichCsskbd: e.target.checked } : null
                              )
                            }
                          />
                          <span>Trích CSSKBĐ</span>
                        </label>
                      ) : (
                        <span
                          className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                            ps.trichCsskbd
                              ? 'bg-teal-50 text-teal-700'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {ps.trichCsskbd ? 'Có trích CSSKBĐ' : 'Không'}
                        </span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <label className="inline-flex items-center gap-1.5">
                          <input
                            type="checkbox"
                            checked={Boolean(editingPs.isGiamHoanTra)}
                            onChange={(e) =>
                              setEditingPs((cur) =>
                                cur ? { ...cur, isGiamHoanTra: e.target.checked } : null
                              )
                            }
                          />
                          <span>Giảm hoàn trả</span>
                        </label>
                      ) : (
                        <span
                          className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                            ps.isGiamHoanTra
                              ? 'bg-rose-100 text-rose-700'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {ps.isGiamHoanTra ? 'Có (Thoái thu)' : 'Không'}
                        </span>
                      )}
                    </td>
                    <td className="p-2">
                      {isEditing ? (
                        <label className="inline-flex items-center gap-1.5">
                          <input
                            type="checkbox"
                            checked={editingPs.isActive}
                            onChange={(e) =>
                              setEditingPs((cur) =>
                                cur ? { ...cur, isActive: e.target.checked } : null
                              )
                            }
                          />
                          <span>{editingPs.isActive ? 'Đang dùng' : 'Đã ẩn'}</span>
                        </label>
                      ) : (
                        <span
                          className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                            ps.isActive
                              ? 'bg-emerald-50 text-emerald-700'
                              : 'bg-slate-100 text-slate-500'
                          }`}
                        >
                          {ps.isActive ? 'Đang dùng' : 'Đã ẩn'}
                        </span>
                      )}
                    </td>
                    {isAdmin && (
                      <td className="p-2 text-right">
                        <div className="inline-flex items-center gap-1">
                          {isEditing ? (
                            <>
                              <button
                                type="button"
                                onClick={() => {
                                  if (editingPs && editingPs.tenLoai.trim()) {
                                    upsertPhatSinhType({
                                      ...editingPs,
                                      tenLoai: editingPs.tenLoai.trim(),
                                    });
                                  }
                                  setEditingPs(null);
                                }}
                                className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                              >
                                <Check className="h-3 w-3" /> Lưu
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingPs(null)}
                                className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                              >
                                <X className="h-3 w-3" /> Hủy
                              </button>
                            </>
                          ) : (
                            <>
                              <button
                                type="button"
                                onClick={() => setEditingPs({ ...ps })}
                                className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                              >
                                <Pencil className="h-3 w-3" /> Sửa
                              </button>
                              <button
                                type="button"
                                onClick={() =>
                                  askConfirm(
                                    {
                                      title: 'Xóa loại phát sinh',
                                      message: `Bạn có chắc chắn muốn xóa loại phát sinh "${ps.tenLoai}"?`,
                                    },
                                    () => deletePhatSinhType(ps.id)
                                  )
                                }
                                className="rounded p-1 text-rose-600 hover:bg-rose-50"
                              >
                                <Trash2 className="h-3.5 w-3.5" />
                              </button>
                            </>
                          )}
                        </div>
                      </td>
                    )}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        {isAdmin && (
          <div className="mt-3 flex flex-wrap items-center gap-3 rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs">
            <input
              value={newPsName}
              onChange={(e) => setNewPsName(e.target.value)}
              placeholder="Tên loại phát sinh mới..."
              className="w-56 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs"
            />
            <label className="inline-flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={newPsThuLao}
                onChange={(e) => setNewPsThuLao(e.target.checked)}
              />
              <span>Tính thù lao</span>
            </label>
            <label className="inline-flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={newPsCsskbd}
                onChange={(e) => setNewPsCsskbd(e.target.checked)}
              />
              <span>Trích CSSKBĐ</span>
            </label>
            <label className="inline-flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={newPsHoanTra}
                onChange={(e) => setNewPsHoanTra(e.target.checked)}
              />
              <span>Giảm hoàn trả</span>
            </label>
            <button
              type="button"
              onClick={() => {
                if (!newPsName.trim()) return;
                upsertPhatSinhType({
                  id: `ps_${Date.now().toString(36)}`,
                  tenLoai: newPsName.trim(),
                  tinhThuLao: newPsThuLao,
                  trichCsskbd: newPsCsskbd,
                  isGiamHoanTra: newPsHoanTra,
                  isActive: true,
                });
                setNewPsName('');
              }}
              className="inline-flex items-center gap-1 rounded bg-sky-700 px-3 py-1 font-semibold text-white hover:bg-sky-800"
            >
              <Plus className="h-3.5 w-3.5" /> Thêm loại phát sinh
            </button>
          </div>
        )}
      </section>

      {/* 6. Danh mục Lý do (5 nhóm — Dùng chung cho tất cả các kỳ báo cáo) */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold uppercase tracking-wide text-sky-800">
          6. Danh mục Lý do Điều chỉnh &amp; Giải trình — 5 nhóm (Dùng chung cho tất cả các kỳ báo cáo)
        </h3>
        <div className="mb-3 flex flex-wrap gap-1.5 border-b border-slate-200 pb-2">
          {REASON_CATEGORY_TABS.map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => setReasonTab(t.id)}
              className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition ${
                reasonTab === t.id
                  ? 'bg-sky-700 text-white shadow-sm'
                  : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
              }`}
            >
              {t.label} ({state.reasonConfigs.filter((r) => r.category === t.id).length})
            </button>
          ))}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2">Nội dung lý do</th>
                <th className="p-2">Bắt buộc nhập chi tiết</th>
                <th className="p-2">Trạng thái sử dụng</th>
                {isAdmin && <th className="p-2 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {state.reasonConfigs
                .filter((r) => r.category === reasonTab)
                .map((r) => {
                  const isEditing = editingReason?.id === r.id;
                  return (
                    <tr key={r.id} className="border-b border-slate-100">
                      <td className="p-2">
                        {isEditing ? (
                          <input
                            value={editingReason.label}
                            onChange={(e) =>
                              setEditingReason((cur) =>
                                cur ? { ...cur, label: e.target.value } : null
                              )
                            }
                            className="w-full max-w-md rounded border border-sky-400 bg-white px-2 py-1 text-xs font-medium"
                          />
                        ) : (
                          <span className="font-medium text-slate-900">{r.label}</span>
                        )}
                      </td>
                      <td className="p-2">
                        {isEditing ? (
                          <label className="inline-flex items-center gap-1.5">
                            <input
                              type="checkbox"
                              checked={editingReason.requireDetail}
                              onChange={(e) =>
                                setEditingReason((cur) =>
                                  cur ? { ...cur, requireDetail: e.target.checked } : null
                                )
                              }
                            />
                            <span>Bắt buộc ghi chi tiết</span>
                          </label>
                        ) : (
                          <span
                            className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                              r.requireDetail
                                ? 'bg-rose-100 text-rose-700'
                                : 'bg-slate-100 text-slate-600'
                            }`}
                          >
                            {r.requireDetail ? 'Bắt buộc ghi chi tiết' : 'Không bắt buộc'}
                          </span>
                        )}
                      </td>
                      <td className="p-2">
                        {isEditing ? (
                          <label className="inline-flex items-center gap-1.5">
                            <input
                              type="checkbox"
                              checked={editingReason.isActive}
                              onChange={(e) =>
                                setEditingReason((cur) =>
                                  cur ? { ...cur, isActive: e.target.checked } : null
                                )
                              }
                            />
                            <span>{editingReason.isActive ? 'Đang dùng' : 'Đã ẩn'}</span>
                          </label>
                        ) : (
                          <span
                            className={`rounded px-2 py-0.5 text-[11px] font-semibold ${
                              r.isActive
                                ? 'bg-emerald-50 text-emerald-700'
                                : 'bg-slate-100 text-slate-500'
                            }`}
                          >
                            {r.isActive ? 'Đang dùng' : 'Đã ẩn'}
                          </span>
                        )}
                      </td>
                      {isAdmin && (
                        <td className="p-2 text-right">
                          <div className="inline-flex items-center gap-1">
                            {isEditing ? (
                              <>
                                <button
                                  type="button"
                                  onClick={() => {
                                    if (editingReason && editingReason.label.trim()) {
                                      upsertReasonConfig({
                                        ...editingReason,
                                        label: editingReason.label.trim(),
                                      });
                                    }
                                    setEditingReason(null);
                                  }}
                                  className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                >
                                  <Check className="h-3 w-3" /> Lưu
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setEditingReason(null)}
                                  className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2 py-0.5 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                                >
                                  <X className="h-3 w-3" /> Hủy
                                </button>
                              </>
                            ) : (
                              <>
                                <button
                                  type="button"
                                  onClick={() => setEditingReason({ ...r })}
                                  className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                                >
                                  <Pencil className="h-3 w-3" /> Sửa
                                </button>
                                <button
                                  type="button"
                                  onClick={() =>
                                    askConfirm(
                                      {
                                        title: 'Xóa lý do',
                                        message: `Bạn có chắc chắn muốn xóa lý do "${r.label}"?`,
                                      },
                                      () => deleteReasonConfig(r.id)
                                    )
                                  }
                                  className="rounded p-1 text-rose-600 hover:bg-rose-50"
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>
                              </>
                            )}
                          </div>
                        </td>
                      )}
                    </tr>
                  );
                })}
            </tbody>
          </table>
        </div>

        {isAdmin && (
          <div className="mt-3 flex flex-wrap items-center gap-3 rounded-lg border border-slate-200 bg-slate-50 p-3 text-xs">
            <input
              value={newReasonLabel}
              onChange={(e) => setNewReasonLabel(e.target.value)}
              placeholder="Nội dung lý do mới..."
              className="w-72 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs"
            />
            <label className="inline-flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={newReasonRequireDetail}
                onChange={(e) => setNewReasonRequireDetail(e.target.checked)}
              />
              <span>Bắt buộc người dùng ghi chi tiết</span>
            </label>
            <button
              type="button"
              onClick={() => {
                if (!newReasonLabel.trim()) return;
                upsertReasonConfig({
                  id: `rs_${Date.now().toString(36)}`,
                  category: reasonTab,
                  label: newReasonLabel.trim(),
                  requireDetail: newReasonRequireDetail,
                  isActive: true,
                });
                setNewReasonLabel('');
                setNewReasonRequireDetail(false);
              }}
              className="inline-flex items-center gap-1 rounded bg-sky-700 px-3 py-1 font-semibold text-white hover:bg-sky-800"
            >
              <Plus className="h-3.5 w-3.5" /> Thêm lý do
            </button>
          </div>
        )}
      </section>
    </div>
  );
}
