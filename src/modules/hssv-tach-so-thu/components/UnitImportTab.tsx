import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  CheckCircle2,
  Database,
  Download,
  FileSpreadsheet,
  Lock,
  Plus,
  RefreshCw,
  Trash2,
  Upload,
} from 'lucide-react';
import { formatCurrency } from '@core/math/decimal';
import { formatDateVi } from '@core/utils/date';
import type { MucDongConfig, ThousandSeparator, ThuLaoRuleConfig } from '@core/types';
import { useConfirm } from '@core/ui/ConfirmDialog';
import { MucDongOptions } from './MucDongOptions';
import {
  formatThuLaoRuleOptionLabel,
  formatThuLaoRuleShortBadge,
} from '../engine/row-calc';
import { downloadUnitImportTemplate } from '../io/standard-importers';
import {
  clearUnitImportCacheSource,
  createEmptyUnitImportCache,
  loadUnitImportCache,
  saveUnitImportCache,
  type UnitImportCacheData,
} from '../io/unit-import-storage';
import {
  analyzeUnitD03aImport,
  BO_SUNG_CUM_NAME,
  exportUnitImportWarningsExcel,
  exportUnitSourceErrorsExcel,
  formatYmDisplay,
  parseAndReconcileUnitUncFile,
  parseUnitD03aFiles,
  parseUnitDstgThang12File,
  parseUnitPsTangGiamFile,
  type AnalyzedImportGroup,
  type D03aRecoveryUpgradeItem,
  type D03aWarningItem,
  type ImportedPhatSinhGroupMode,
  type ReconciledUncRow,
  type UnitUncImportResult,
} from '../io/unit-importers';
import type { DonViKyInput, PhatSinhInput, UncInput } from '../types';

interface UnitImportTabProps {
  kyId: string;
  y1: number;
  y2: number;
  selectedThangKt: number;
  unit: DonViKyInput;
  liveMaDonViMoi?: string;
  liveTenDonVi: string;
  editable: boolean;
  separator: ThousandSeparator;
  activeMucDongs: ReadonlyArray<MucDongConfig>;
  thuLaoRules: ReadonlyArray<ThuLaoRuleConfig>;
  onAppendUncs: (uncs: Array<Omit<UncInput, 'id'>>) => number;
  onAppendPhatSinhs: (
    rows: Array<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>,
    options?: { groupMode?: ImportedPhatSinhGroupMode }
  ) => number;
  onReplaceGiamHoanTraRecoveryRows: (
    upgrades: ReadonlyArray<{
      cumId: string;
      oldPsIds: ReadonlyArray<string>;
      newRows: ReadonlyArray<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>>;
    }>
  ) => number;
}

export function UnitImportTab({
  kyId,
  y1,
  y2,
  selectedThangKt,
  unit,
  liveMaDonViMoi,
  liveTenDonVi,
  editable,
  separator,
  activeMucDongs,
  thuLaoRules,
  onAppendUncs,
  onAppendPhatSinhs,
  onReplaceGiamHoanTraRecoveryRows,
}: UnitImportTabProps) {
  const { askConfirm } = useConfirm();
  const [subTab, setSubTab] = useState<'unc' | 'phat_sinh'>('unc');
  const [statusMsg, setStatusMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [busy, setBusy] = useState(false);

  // Phân hệ 1: Chứng từ UNC
  const [uncFileName, setUncFileName] = useState<string | null>(null);
  const [uncResult, setUncResult] = useState<UnitUncImportResult | null>(null);

  // Phân hệ 2: Dữ liệu Phát sinh (IndexedDB cục bộ)
  const [cache, setCache] = useState<UnitImportCacheData>(createEmptyUnitImportCache);
  const [cacheReady, setCacheReady] = useState(false);
  const [sourceErrors, setSourceErrors] = useState<string[]>([]);
  const [overrideRates, setOverrideRates] = useState<Record<string, string>>({});
  const [overrideThuLaoRules, setOverrideThuLaoRules] = useState<Record<string, string>>({});
  const [selectedBoSungKeys, setSelectedBoSungKeys] = useState<Record<string, boolean>>({});
  const [overrideBoSungRates, setOverrideBoSungRates] = useState<Record<string, string>>({});
  const d03aResultRef = useRef<HTMLElement | null>(null);

  const isThreeSourcesReady = (c: UnitImportCacheData) =>
    c.psTangGiam.length > 0 && c.dstgThang12.length > 0 && c.d03aRows.length > 0;
  const hasAllThreeSources = isThreeSourcesReady(cache);
  const ALL_THREE_READY_SUFFIX =
    ' Đã đủ 3 mẫu 8–9–10 và hoàn tất rà soát D03a-TS — vui lòng kéo xuống phía dưới để xem kết quả rà soát.';

  useEffect(() => {
    let cancelled = false;
    setCacheReady(false);
    setUncResult(null);
    setUncFileName(null);
    setSourceErrors([]);
    setOverrideRates({});
    setOverrideThuLaoRules({});
    setSelectedBoSungKeys({});
    setOverrideBoSungRates({});
    void loadUnitImportCache(kyId, unit.maDonVi).then((loaded) => {
      if (!cancelled) {
        setCache(loaded);
        setCacheReady(true);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [kyId, unit.maDonVi]);

  const targetCodes = useMemo(
    () => ({ maDonVi: unit.maDonVi, maDonViMoi: liveMaDonViMoi ?? unit.maDonViMoi }),
    [unit.maDonVi, liveMaDonViMoi, unit.maDonViMoi]
  );

  const existingAllUncs = useMemo(
    () => unit.cums.flatMap((c) => c.uncs),
    [unit.cums]
  );

  // Tái đối chiếu UNC ngay khi existingAllUncs thay đổi (VD: vừa bấm thêm 1 dòng)
  const liveUncRows = useMemo<ReconciledUncRow[]>(() => {
    if (!uncResult) return [];
    const existingSigs = new Set(
      existingAllUncs.map(
        (u) => `${(u.soUnc ?? '').trim()}__${u.ngayUnc.trim()}__${Math.round(u.soTienUnc)}__${u.loaiUnc.trim()}`
      )
    );
    return uncResult.rows.map((r) => {
      if (r.status === 'error') return r;
      const sig = `${r.soUnc.trim()}__${r.ngayUnc.trim()}__${Math.round(r.soTienUnc)}__${r.loaiUnc.trim()}`;
      if (existingSigs.has(sig)) {
        return {
          ...r,
          status: 'duplicate',
          messages: ['Đã có trên Bảng đối chiếu'],
        };
      }
      return r;
    });
  }, [uncResult, existingAllUncs]);

  const uncCounts = useMemo(() => {
    let newCount = 0;
    let duplicateCount = 0;
    let errorCount = 0;
    for (const r of liveUncRows) {
      if (r.status === 'new') newCount++;
      else if (r.status === 'duplicate') duplicateCount++;
      else errorCount++;
    }
    return { total: liveUncRows.length, newCount, duplicateCount, errorCount };
  }, [liveUncRows]);

  const thuLaoRuleMap = useMemo(
    () => new Map(thuLaoRules.map((r) => [r.id, r])),
    [thuLaoRules]
  );

  // Phân tích D03a-TS + chuẩn hóa mức lương giảm từ PS tăng giảm + đối chiếu DSTG T12
  const d03aAnalysis = useMemo(() => {
    if (cache.d03aRows.length === 0 && cache.dstgThang12.length === 0) return null;
    return analyzeUnitD03aImport({
      d03aRows: cache.d03aRows,
      psTangGiamRows: cache.psTangGiam,
      dstgThang12Rows: cache.dstgThang12,
      unit,
      mucDongs: activeMucDongs,
      thuLaoRules,
      checkMonth: selectedThangKt,
    });
  }, [cache.d03aRows, cache.psTangGiam, cache.dstgThang12, unit, activeMucDongs, thuLaoRules, selectedThangKt]);

  const effectiveGroups = useMemo(() => {
    if (!d03aAnalysis) return [];
    return d03aAnalysis.groups.map((g) => {
      const overridden = overrideRates[g.groupKey];
      const effectiveMucDongId = overridden !== undefined ? overridden : g.mucDongId;
      const overriddenRule = overrideThuLaoRules[g.groupKey];
      const effectiveThuLaoRuleId =
        overriddenRule !== undefined ? overriddenRule || undefined : g.thuLaoGocRuleId;

      if (!effectiveMucDongId && g.status !== 'blocked_duplicate') {
        return {
          ...g,
          mucDongId: '',
          thuLaoGocRuleId: effectiveThuLaoRuleId,
          status: 'needs_rate' as const,
          message:
            g.donGiaDtCalc !== null
              ? `Đơn giá ${g.donGiaDtCalc} chưa khớp danh mục Mức đóng — vui lòng chọn Mức đóng`
              : 'Chưa xác định được Tỷ lệ NSNN / Mức đóng — vui lòng chọn Mức đóng trước khi thêm',
        };
      }
      if (g.status === 'needs_rate' && effectiveMucDongId) {
        return {
          ...g,
          mucDongId: effectiveMucDongId,
          thuLaoGocRuleId: effectiveThuLaoRuleId,
          status: 'ready' as const,
          message: 'Đã chọn mức đóng thủ công — sẵn sàng thêm',
        };
      }
      return {
        ...g,
        mucDongId: effectiveMucDongId,
        thuLaoGocRuleId: effectiveThuLaoRuleId,
      };
    });
  }, [d03aAnalysis, overrideRates, overrideThuLaoRules]);

  const readyGroups = useMemo(
    () =>
      effectiveGroups.filter(
        (g) => (g.status === 'ready' || g.status === 'warning_diff_amount') && Boolean(g.mucDongId)
      ),
    [effectiveGroups]
  );

  // Handlers
  const handleSelectUncFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setStatusMsg(null);
    try {
      const buf = await file.arrayBuffer();
      const res = await parseAndReconcileUnitUncFile(buf, targetCodes, existingAllUncs);
      setUncFileName(file.name);
      setUncResult(res);
      if (res.fileError) {
        setStatusMsg({ ok: false, text: res.fileError });
      }
    } catch (err) {
      setStatusMsg({ ok: false, text: `Lỗi đọc file UNC: ${(err as Error).message}` });
    } finally {
      setBusy(false);
      e.target.value = '';
    }
  };

  const handleAddUncRows = (rowsToAdd: ReconciledUncRow[]) => {
    const payload: Array<Omit<UncInput, 'id'>> = rowsToAdd
      .filter((r) => r.status === 'new')
      .map((r) => ({
        soUnc: r.soUnc,
        soTienUnc: r.soTienUnc,
        ngayUnc: r.ngayUnc,
        loaiUnc: r.loaiUnc,
      }));
    if (payload.length === 0) return;
    const count = onAppendUncs(payload);
    setStatusMsg({
      ok: true,
      text: `Đã thêm ${count} chứng từ UNC vào đợt "UNC chưa gắn phát sinh".`,
    });
  };

  const handleSelectPsTangGiam = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setStatusMsg(null);
    setSourceErrors([]);
    try {
      const buf = await file.arrayBuffer();
      const res = await parseUnitPsTangGiamFile(buf, targetCodes);
      if (res.fileError) {
        setStatusMsg({ ok: false, text: res.fileError });
        return;
      }
      if (res.rowErrors.length > 0) {
        setSourceErrors(res.rowErrors);
      }
      if (res.rows.length === 0) {
        setStatusMsg({
          ok: false,
          text: 'Không có dòng dữ liệu hợp lệ nào thuộc đơn vị đang rà soát trong file PS tăng giảm.',
        });
        return;
      }
      const nextCache: UnitImportCacheData = {
        ...cache,
        psTangGiamFile: file.name,
        psTangGiam: res.rows,
      };
      setCache(nextCache);
      await saveUnitImportCache(kyId, unit.maDonVi, nextCache);
      setStatusMsg({
        ok: true,
        text:
          `Đã nạp & lưu tạm ${res.rows.length} dòng Phát sinh tăng/giảm từ "${file.name}".` +
          (isThreeSourcesReady(nextCache) ? ALL_THREE_READY_SUFFIX : ''),
      });
    } catch (err) {
      setStatusMsg({ ok: false, text: `Lỗi đọc file PS tăng giảm: ${(err as Error).message}` });
    } finally {
      setBusy(false);
      e.target.value = '';
    }
  };

  const handleSelectDstgThang12 = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setBusy(true);
    setStatusMsg(null);
    setSourceErrors([]);
    try {
      const buf = await file.arrayBuffer();
      const res = await parseUnitDstgThang12File(buf, targetCodes);
      if (res.fileError) {
        setStatusMsg({ ok: false, text: res.fileError });
        return;
      }
      if (res.rowErrors.length > 0) {
        setSourceErrors(res.rowErrors);
      }
      if (res.rows.length === 0) {
        setStatusMsg({
          ok: false,
          text: 'Không có dòng hợp lệ nào thuộc đơn vị đang rà soát trong file DSTG tháng 12 năm trước.',
        });
        return;
      }
      const nextCache: UnitImportCacheData = {
        ...cache,
        dstgThang12File: file.name,
        dstgThang12: res.rows,
      };
      setCache(nextCache);
      await saveUnitImportCache(kyId, unit.maDonVi, nextCache);
      setStatusMsg({
        ok: true,
        text:
          `Đã nạp & lưu tạm ${res.rows.length} dòng DSTG tháng 12 năm trước từ "${file.name}".` +
          (isThreeSourcesReady(nextCache) ? ALL_THREE_READY_SUFFIX : ''),
      });
    } catch (err) {
      setStatusMsg({ ok: false, text: `Lỗi đọc file DSTG tháng 12: ${(err as Error).message}` });
    } finally {
      setBusy(false);
      e.target.value = '';
    }
  };

  const handleSelectD03aFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const fileList = Array.from(e.target.files ?? []);
    if (fileList.length === 0) return;
    setBusy(true);
    setStatusMsg(null);
    setSourceErrors([]);
    try {
      const buffers = await Promise.all(
        fileList.map(async (f) => ({ name: f.name, buffer: await f.arrayBuffer() }))
      );
      const res = await parseUnitD03aFiles(buffers, targetCodes);
      if (res.fileError) {
        setStatusMsg({ ok: false, text: res.fileError });
        return;
      }
      if (res.rowErrors.length > 0) {
        setSourceErrors(res.rowErrors);
      }
      if (res.rows.length === 0) {
        setStatusMsg({
          ok: false,
          text: 'Không có dòng dữ liệu D03a-TS hợp lệ nào thuộc đơn vị đang rà soát.',
        });
        return;
      }
      const mergedFileNames = Array.from(
        new Set([...cache.d03aFiles, ...fileList.map((f) => f.name)])
      );
      const nextCache: UnitImportCacheData = {
        ...cache,
        d03aFiles: mergedFileNames,
        d03aRows: [...cache.d03aRows, ...res.rows],
      };
      setCache(nextCache);
      await saveUnitImportCache(kyId, unit.maDonVi, nextCache);
      setStatusMsg({
        ok: true,
        text:
          `Đã gộp ${res.rows.length} dòng từ ${fileList.length} file D03a-TS (tổng đệm: ${nextCache.d03aRows.length} dòng).` +
          (isThreeSourcesReady(nextCache) ? ALL_THREE_READY_SUFFIX : ''),
      });
    } catch (err) {
      setStatusMsg({ ok: false, text: `Lỗi đọc file D03a-TS: ${(err as Error).message}` });
    } finally {
      setBusy(false);
      e.target.value = '';
    }
  };

  const handleClearSource = (source: 'ps_tang_giam' | 'dstg_thang12' | 'd03a' | 'all') => {
    const labelMap: Record<typeof source, string> = {
      ps_tang_giam: 'dữ liệu Phát sinh tăng/giảm (8. PS tăng giảm)',
      dstg_thang12: 'dữ liệu DSTG tháng 12 năm trước',
      d03a: 'toàn bộ dữ liệu D03a-TS đã nạp',
      all: 'toàn bộ dữ liệu 3 nguồn tạm trên trình duyệt',
    };
    askConfirm(
      {
        title: 'Xóa dữ liệu đệm import',
        message: `Bạn có chắc chắn muốn xóa ${labelMap[source]} của đơn vị ${unit.maDonVi}?`,
        confirmText: 'Xóa',
      },
      () => {
        void clearUnitImportCacheSource(kyId, unit.maDonVi, source).then((next) => {
          setCache(next);
          setOverrideRates({});
          setOverrideThuLaoRules({});
          setSelectedBoSungKeys({});
          setOverrideBoSungRates({});
          setStatusMsg({ ok: true, text: `Đã xóa ${labelMap[source]}.` });
        });
      }
    );
  };

  const handleAddGroups = (items: AnalyzedImportGroup[]) => {
    const validItems = items.filter(
      (g) => (g.status === 'ready' || g.status === 'warning_diff_amount') && Boolean(g.mucDongId)
    );
    if (validItems.length === 0) return;
    const payload: Array<Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>> = validItems.map((g) => ({
      namPs: g.namPs,
      thangPs: g.thangPs,
      dotPs: g.dotPs,
      loaiPs: g.loaiPs,
      mucDongId: g.mucDongId,
      soLuong: g.soLuong,
      tuThang: g.tuThang,
      tuNam: g.tuNam,
      denThang: g.denThang,
      denNam: g.denNam,
      ...(g.thuLaoGocRuleId ? { thuLaoGocRuleId: g.thuLaoGocRuleId } : {}),
    }));
    const count = onAppendPhatSinhs(payload);
    setStatusMsg({
      ok: true,
      text: `Đã đưa ${count} dòng phát sinh vào tab "Đợt phát sinh - thu tiền" (Tăng cấp thẻ tách theo mã đợt PS; Giảm hoàn trả gom chung vào 1 đợt).`,
    });
  };

  const handleAddBoSungRows = (items: ReadonlyArray<D03aWarningItem>) => {
    if (items.length === 0) return;
    const missingRate = items.some((w) => {
      const key = w.itemKey ?? '';
      const effMucDongId =
        (key && overrideBoSungRates[key] !== undefined
          ? overrideBoSungRates[key]
          : w.mucDongId) ?? '';
      return !effMucDongId;
    });
    if (missingRate) {
      setStatusMsg({
        ok: false,
        text: 'Vui lòng chọn Mức đóng cho tất cả các dòng phát sinh bổ sung đang chọn trước khi thêm.',
      });
      return;
    }

    const grouped = new Map<
      string,
      Omit<PhatSinhInput, 'id' | 'cumId' | 'nguon'>
    >();
    const consumedKeys: string[] = [];

    for (const w of items) {
      if (
        w.namPs === undefined ||
        w.thangPs === undefined ||
        w.dotPs === undefined ||
        !w.loaiPs ||
        w.tuThang === undefined ||
        w.tuNam === undefined ||
        w.denThang === undefined ||
        w.denNam === undefined
      ) {
        continue;
      }
      const key = w.itemKey ?? '';
      const mucDongId =
        (key && overrideBoSungRates[key] !== undefined
          ? overrideBoSungRates[key]
          : w.mucDongId) ?? '';
      if (!mucDongId) continue;

      if (key) consumedKeys.push(key);
      const sign = w.sign ?? (w.loaiPs === 'Giảm hoàn trả' ? -1 : 1);
      const gk = `${w.namPs}.${w.thangPs}.${w.dotPs}__${w.loaiPs}__${mucDongId}__${w.tuNam}-${w.tuThang}__${w.denNam}-${w.denThang}__${w.thuLaoGocRuleId ?? ''}`;
      const existing = grouped.get(gk);
      if (existing) {
        existing.soLuong += sign;
      } else {
        grouped.set(gk, {
          namPs: w.namPs,
          thangPs: w.thangPs,
          dotPs: w.dotPs,
          loaiPs: w.loaiPs,
          mucDongId,
          soLuong: sign,
          tuThang: w.tuThang,
          tuNam: w.tuNam,
          denThang: w.denThang,
          denNam: w.denNam,
          ...(w.thuLaoGocRuleId ? { thuLaoGocRuleId: w.thuLaoGocRuleId } : {}),
          ghiChu: 'Phát sinh bổ sung (DEN_THANG < Tháng PS)',
        });
      }
    }

    const payload = Array.from(grouped.values()).filter((p) => p.soLuong !== 0);
    if (payload.length === 0) return;
    const count = onAppendPhatSinhs(payload, { groupMode: 'bo_sung' });
    setSelectedBoSungKeys((prev) => {
      const next = { ...prev };
      for (const k of consumedKeys) delete next[k];
      return next;
    });
    setStatusMsg({
      ok: true,
      text: `Đã đưa ${count} dòng (${consumedKeys.length} cá nhân) phát sinh bổ sung vào "${BO_SUNG_CUM_NAME}".`,
    });
  };

  const handleUpgradeRecoveryBatches = (upgrades: ReadonlyArray<D03aRecoveryUpgradeItem>) => {
    if (upgrades.length === 0) return;
    askConfirm(
      {
        title: 'Cập nhật mức thù lao thu hồi cho các đợt giảm đã nhập',
        message: `Hệ thống sẽ cập nhật/tách lại ${upgrades.length} đợt Giảm hoàn trả (chỉ thay thế các dòng Giảm hoàn trả chưa gắn mức thù lao gốc) và giữ nguyên toàn bộ chứng từ UNC, các dòng phát sinh khác cũng như giải trình D11 hiện có. Bạn có chắc chắn muốn thực hiện?`,
        confirmText: 'Cập nhật & tách lại',
        tone: 'primary',
      },
      () => {
        const count = onReplaceGiamHoanTraRecoveryRows(
          upgrades.map((up) => ({
            cumId: up.cumId,
            oldPsIds: up.oldRows.map((r) => r.id),
            newRows: up.replacementGroups.map((g) => {
              const effRuleId =
                overrideThuLaoRules[g.groupKey] !== undefined
                  ? overrideThuLaoRules[g.groupKey] || undefined
                  : g.thuLaoGocRuleId;
              return {
                namPs: g.namPs,
                thangPs: g.thangPs,
                dotPs: g.dotPs,
                loaiPs: g.loaiPs,
                mucDongId: g.mucDongId,
                soLuong: g.soLuong,
                tuThang: g.tuThang,
                tuNam: g.tuNam,
                denThang: g.denThang,
                denNam: g.denNam,
                ...(effRuleId ? { thuLaoGocRuleId: effRuleId } : {}),
              };
            }),
          }))
        );
        setStatusMsg({
          ok: true,
          text: `Đã cập nhật và tách lại ${count} đợt Giảm hoàn trả theo mức thù lao gốc (giữ nguyên toàn bộ UNC và các dòng khác).`,
        });
      }
    );
  };

  const warningSections: Array<{
    key: string;
    title: string;
    desc: string;
    rows: D03aWarningItem[];
    fileName: string;
    selectable?: boolean;
  }> = d03aAnalysis
    ? [
        {
          key: 'boSungTang',
          title: '1. Phát sinh bổ sung tăng (DEN_THANG < Tháng PS)',
          desc: 'Không phát sinh đến tháng hiện tại — không thêm vào Bảng đối chiếu.',
          rows: d03aAnalysis.warnings.boSungTang,
          fileName: `${unit.maDonVi}_Canh_bao_PS_bo_sung_tang.xlsx`,
        },
        {
          key: 'boSungGiam',
          title: '2. Phát sinh bổ sung giảm (DEN_THANG < Tháng PS)',
          desc: 'Mặc định không tự động thêm — chuyên quản có thể chọn 1 hoặc nhiều dòng để đưa vào 1 đợt Phát sinh bổ sung riêng (Đến tháng lấy theo DEN_THANG trên D03a).',
          rows: d03aAnalysis.warnings.boSungGiam,
          fileName: `${unit.maDonVi}_Canh_bao_PS_bo_sung_giam.xlsx`,
          selectable: true,
        },
        {
          key: 'giamChuaKipThoi',
          title: '3. Giảm thẻ hết hạn chưa kịp thời (Từ tháng > Tháng hết HSD + 1)',
          desc: 'Đề nghị kiểm tra đối chiếu lại thời điểm giảm thẻ — không thêm tự động.',
          rows: d03aAnalysis.warnings.giamChuaKipThoi,
          fileName: `${unit.maDonVi}_Canh_bao_Giam_chua_kip_thoi.xlsx`,
        },
        {
          key: 'giamKhongLichSu',
          title: '4. Phát sinh giảm không tìm thấy lịch sử tăng',
          desc: 'Không tìm thấy trong DSTG tháng 12 năm trước và D03a-TS tăng — không thêm tự động.',
          rows: d03aAnalysis.warnings.giamKhongLichSuTang,
          fileName: `${unit.maDonVi}_Canh_bao_Giam_khong_lich_su_tang.xlsx`,
        },
        {
          key: 'boQuaLuongKhong',
          title: '5. Bỏ qua do Mức lương = 0 / chưa ghép được lương cũ',
          desc: 'Dòng tăng có MUC_LUONG = 0 hoặc dòng giảm chưa khớp được Mức lương cũ trong file 8. PS tăng giảm — không đưa vào Bảng đối chiếu.',
          rows: d03aAnalysis.warnings.boQuaLuongKhong,
          fileName: `${unit.maDonVi}_Canh_bao_Bo_qua_luong_0.xlsx`,
        },
        {
          key: 'chuaGiamTheHetHan',
          title: `6. Chưa giảm thẻ hết hạn (HSD < Tháng ${selectedThangKt}/${y1})`,
          desc: `Các mã số có trong DSTG tháng 12 năm trước hoặc có phát sinh tăng (TYPE = T) đã hết hạn sử dụng trước Tháng ${selectedThangKt}/${y1} nhưng chưa có dòng PS giảm (TYPE = G) — không đưa vào Bảng đối chiếu.`,
          rows: d03aAnalysis.warnings.chuaGiamTheHetHan,
          fileName: `${unit.maDonVi}_Canh_bao_Chua_giam_the_het_han_T${selectedThangKt}.xlsx`,
        },
      ]
    : [];

  const sourceErrorSummary = useMemo(() => {
    const counts = new Map<string, number>();
    for (const err of sourceErrors) {
      const colonIdx = err.indexOf(': ');
      const reason = (colonIdx >= 0 ? err.slice(colonIdx + 2) : err)
        .replace(/\s*\(".*?"\)\.?\s*$/, '')
        .trim();
      counts.set(reason, (counts.get(reason) ?? 0) + 1);
    }
    return Array.from(counts.entries()).sort((a, b) => b[1] - a[1]);
  }, [sourceErrors]);

  return (
    <div className="space-y-4">
      {/* Thanh tiêu đề & chuyển phân hệ UNC / Phát sinh */}
      <section className="rounded-xl border border-slate-200 bg-white p-4 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div>
            <h3 className="text-sm font-bold text-slate-900">
              Trung tâm Import &amp; Rà soát Dữ liệu Đơn vị — {unit.maDonVi}
              {liveMaDonViMoi ? ` / ${liveMaDonViMoi}` : ''} ({liveTenDonVi})
            </h3>
            <p className="mt-0.5 text-xs text-slate-500">
              Tách riêng 2 phân hệ: Import Chứng từ UNC và Rà soát dữ liệu Phát sinh (D03a-TS). 3 file Excel gốc lưu tạm trên trình duyệt (IndexedDB); dữ liệu sau khi bấm &quot;Thêm vào Bảng đối chiếu&quot; sẽ tự động đồng bộ lên Cloud cho các máy khác cùng xem.
            </p>
          </div>
          {!editable && (
            <span className="inline-flex items-center gap-1 rounded-full bg-slate-100 px-3 py-1 text-xs font-semibold text-slate-600">
              <Lock className="h-3.5 w-3.5" /> Chế độ chỉ xem
            </span>
          )}
        </div>

        <div className="mt-3 flex flex-wrap gap-2 border-t border-slate-100 pt-3">
          <button
            type="button"
            onClick={() => {
              setSubTab('unc');
              setStatusMsg(null);
            }}
            className={`inline-flex items-center gap-1.5 rounded-lg px-4 py-2 text-xs font-bold transition ${
              subTab === 'unc'
                ? 'bg-sky-700 text-white shadow-sm'
                : 'border border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
            }`}
          >
            <FileSpreadsheet className="h-4 w-4" /> 1. Import Chứng từ UNC
          </button>
          <button
            type="button"
            onClick={() => {
              setSubTab('phat_sinh');
              setStatusMsg(null);
            }}
            className={`inline-flex items-center gap-1.5 rounded-lg px-4 py-2 text-xs font-bold transition ${
              subTab === 'phat_sinh'
                ? 'bg-teal-700 text-white shadow-sm'
                : 'border border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
            }`}
          >
            <Database className="h-4 w-4" /> 2. Import Dữ liệu Phát sinh (D03a-TS)
          </button>
        </div>
      </section>

      {statusMsg && (
        <div
          className={`rounded-xl border px-4 py-2.5 text-xs font-semibold ${
            statusMsg.ok
              ? 'border-emerald-200 bg-emerald-50 text-emerald-800'
              : 'border-rose-200 bg-rose-50 text-rose-800'
          }`}
        >
          {statusMsg.text}
        </div>
      )}

      {/* ================================================================= */}
      {/* PHÂN HỆ 1: IMPORT CHỨNG TỪ UNC                                    */}
      {/* ================================================================= */}
      {subTab === 'unc' && (
        <section className="space-y-4 rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3">
            <div className="text-xs">
              <div className="font-bold text-slate-900">Import Chứng từ UNC (mẫu 7. UNC.xlsx)</div>
              <div className="mt-0.5 text-slate-500">
                Kiểm tra 6 cột: <code className="font-mono">Số UNC (text)</code> •{' '}
                <code className="font-mono">Ngày UNC (dd/mm/yyyy)</code> •{' '}
                <code className="font-mono">Mã đơn vị cũ / Mã đơn vị mới</code> (ít nhất 1 mã) •{' '}
                <code className="font-mono">Số tiền</code> (Thu &gt; 0; Thoái thu, Trả thừa &lt; 0) •{' '}
                <code className="font-mono">Loại UNC</code>.
              </div>
            </div>
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <button
                type="button"
                onClick={() => void downloadUnitImportTemplate('unc')}
                className="inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-semibold text-slate-700 hover:bg-slate-50"
              >
                <Download className="h-3.5 w-3.5" /> Tải file mẫu
              </button>
              {editable && (
                <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg bg-sky-700 px-3 py-1.5 font-semibold text-white hover:bg-sky-800">
                  <Upload className="h-3.5 w-3.5" /> {busy ? 'Đang đọc...' : 'Chọn file UNC'}
                  <input
                    type="file"
                    accept=".xlsx,.xls"
                    disabled={busy}
                    onChange={(e) => void handleSelectUncFile(e)}
                    className="hidden"
                  />
                </label>
              )}
            </div>
          </div>

          {uncResult && !uncResult.fileError && (
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-semibold text-slate-700">File: {uncFileName}</span>
                  <span className="rounded bg-slate-100 px-2 py-0.5 font-semibold text-slate-700">
                    Tổng: {uncCounts.total}
                  </span>
                  <span className="rounded bg-emerald-50 px-2 py-0.5 font-semibold text-emerald-700">
                    Mới (sẵn sàng thêm): {uncCounts.newCount}
                  </span>
                  <span className="rounded bg-amber-50 px-2 py-0.5 font-semibold text-amber-800">
                    Đã tồn tại: {uncCounts.duplicateCount}
                  </span>
                  {uncCounts.errorCount > 0 && (
                    <span className="rounded bg-rose-50 px-2 py-0.5 font-semibold text-rose-700">
                      Lỗi: {uncCounts.errorCount}
                    </span>
                  )}
                </div>

                {editable && uncCounts.newCount > 0 && (
                  <button
                    type="button"
                    onClick={() => handleAddUncRows(liveUncRows)}
                    className="inline-flex items-center gap-1.5 rounded-lg bg-emerald-700 px-3 py-1.5 font-semibold text-white hover:bg-emerald-800"
                  >
                    <Plus className="h-3.5 w-3.5" /> Thêm tất cả UNC mới ({uncCounts.newCount}) vào "UNC chưa gắn phát sinh"
                  </button>
                )}
              </div>

              <div className="max-h-96 overflow-auto rounded-lg border border-slate-200">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="p-2">Dòng</th>
                      <th className="p-2">Số UNC</th>
                      <th className="p-2">Ngày UNC</th>
                      <th className="p-2">Mã đơn vị</th>
                      <th className="p-2 text-right">Số tiền</th>
                      <th className="p-2">Loại UNC</th>
                      <th className="p-2">Kiểm tra / Đối chiếu</th>
                      {editable && <th className="p-2 text-right">Thao tác</th>}
                    </tr>
                  </thead>
                  <tbody>
                    {liveUncRows.map((row) => (
                      <tr key={row.rowNum} className="border-b border-slate-100 hover:bg-slate-50/70">
                        <td className="p-2 font-mono text-slate-500">{row.rowNum}</td>
                        <td className="p-2 font-mono font-semibold text-slate-900">{row.soUnc || '—'}</td>
                        <td className="p-2 font-mono">{formatDateVi(row.ngayUnc)}</td>
                        <td className="p-2 font-mono">{row.maDonViFile || '—'}</td>
                        <td className="tabular-nums p-2 text-right font-semibold">
                          {formatCurrency(row.soTienUnc, separator)}
                        </td>
                        <td className="p-2">{row.loaiUnc || '—'}</td>
                        <td className="p-2">
                          {row.status === 'new' ? (
                            <span className="inline-flex items-center gap-1 rounded bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-700">
                              <CheckCircle2 className="h-3 w-3" /> Hợp lệ (chưa có trên bảng)
                            </span>
                          ) : row.status === 'duplicate' ? (
                            <span className="rounded bg-amber-50 px-2 py-0.5 text-[11px] font-semibold text-amber-800">
                              {row.messages.join('; ')}
                            </span>
                          ) : (
                            <span className="rounded bg-rose-50 px-2 py-0.5 text-[11px] font-semibold text-rose-700">
                              {row.messages.join('; ')}
                            </span>
                          )}
                        </td>
                        {editable && (
                          <td className="p-2 text-right">
                            {row.status === 'new' ? (
                              <button
                                type="button"
                                onClick={() => handleAddUncRows([row])}
                                className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                              >
                                <Plus className="h-3 w-3" /> Thêm
                              </button>
                            ) : (
                              <span className="text-[11px] text-slate-400">—</span>
                            )}
                          </td>
                        )}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </section>
      )}

      {/* ================================================================= */}
      {/* PHÂN HỆ 2: IMPORT DỮ LIỆU PHÁT SINH (D03a-TS + PS TG + DSTG T12)  */}
      {/* ================================================================= */}
      {subTab === 'phat_sinh' && (
        <div className="space-y-4">
          <section className="space-y-3 rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 pb-3">
              <div className="text-xs">
                <div className="font-bold text-slate-900">
                  Bước 1: Nạp &amp; lưu đệm 3 nguồn dữ liệu từ TST (IndexedDB cục bộ)
                </div>
                <div className="mt-0.5 text-slate-500">
                  {cacheReady
                    ? cache.updatedAt
                      ? `Cập nhật bộ nhớ đệm gần nhất: ${new Date(cache.updatedAt).toLocaleString('vi-VN')}`
                      : 'Chưa có dữ liệu đệm cho đơn vị này.'
                    : 'Đang tải bộ nhớ đệm cục bộ...'}
                </div>
                <div className="mt-1 inline-flex flex-wrap items-center gap-1.5 rounded-md border border-sky-200 bg-sky-50 px-2.5 py-1 text-[11px] text-sky-900">
                  <span>
                    Tháng kiểm tra đang áp dụng để rà soát thẻ hết hạn:{' '}
                    <strong>
                      Tháng {selectedThangKt}/{y1}
                    </strong>
                  </span>
                  <span className="text-sky-700">
                    (Lấy theo Tháng kiểm tra đã chọn tại Bảng đối chiếu — muốn thay đổi, vui lòng đổi ở tab Đối chiếu C12-TS)
                  </span>
                </div>
              </div>
              {editable &&
                (cache.psTangGiam.length > 0 ||
                  cache.dstgThang12.length > 0 ||
                  cache.d03aRows.length > 0) && (
                  <button
                    type="button"
                    onClick={() => handleClearSource('all')}
                    className="inline-flex items-center gap-1 rounded-lg border border-rose-200 bg-rose-50 px-3 py-1.5 text-xs font-semibold text-rose-700 hover:bg-rose-100"
                  >
                    <Trash2 className="h-3.5 w-3.5" /> Xóa toàn bộ đệm
                  </button>
                )}
            </div>

            <div className="grid gap-3 lg:grid-cols-3">
              {/* Nguồn 8: PS tăng giảm */}
              <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 text-xs">
                <div>
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-bold text-slate-900">A. Phát sinh tăng/giảm (mẫu 8)</span>
                    <span className="rounded bg-white px-2 py-0.5 font-mono text-[11px] font-bold text-sky-800">
                      {cache.psTangGiam.length} dòng
                    </span>
                  </div>
                  <p className="mt-1 text-[11px] text-slate-600">
                    <strong>Cách xuất TST:</strong> Báo cáo \ Báo cáo thu \ Phát sinh tăng giảm lao động → Loại PS: Toàn bộ; Loại BC: Tháng PS, Chi tiết; Export Excel từ T1/{y1} → T1/{y2}.
                  </p>
                  {cache.psTangGiamFile && (
                    <div className="mt-1.5 truncate font-mono text-[11px] text-emerald-700">
                      Đã nạp: {cache.psTangGiamFile}
                    </div>
                  )}
                </div>
                <div className="mt-3 flex flex-wrap gap-1.5">
                  <button
                    type="button"
                    onClick={() => void downloadUnitImportTemplate('phat_sinh_tg')}
                    className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-slate-700 hover:bg-slate-100"
                  >
                    <Download className="h-3 w-3" /> Mẫu
                  </button>
                  {editable && (
                    <label className="inline-flex cursor-pointer items-center gap-1 rounded bg-sky-700 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-sky-800">
                      <Upload className="h-3 w-3" /> Chọn file
                      <input
                        type="file"
                        accept=".xlsx,.xls"
                        disabled={busy}
                        onChange={(e) => void handleSelectPsTangGiam(e)}
                        className="hidden"
                      />
                    </label>
                  )}
                  {editable && cache.psTangGiam.length > 0 && (
                    <button
                      type="button"
                      onClick={() => handleClearSource('ps_tang_giam')}
                      className="rounded border border-rose-200 bg-white px-2 py-1 text-[11px] font-semibold text-rose-600 hover:bg-rose-50"
                    >
                      Xóa
                    </button>
                  )}
                </div>
              </div>

              {/* Nguồn 9: DSTG T12 năm trước */}
              <div className="flex flex-col justify-between rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 text-xs">
                <div>
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-bold text-slate-900">B. DSTG T12 năm {y1 - 1} (mẫu 9)</span>
                    <span className="rounded bg-white px-2 py-0.5 font-mono text-[11px] font-bold text-sky-800">
                      {cache.dstgThang12.length} dòng
                    </span>
                  </div>
                  <p className="mt-1 text-[11px] text-slate-600">
                    <strong>Cách xuất TST:</strong> Thu \ Quản lý thu bắt buộc \ Báo cáo \ Danh sách tham gia → Chọn chỉ phát sinh đến tháng 12/{y1 - 1}; Export Excel chọn đơn vị.
                  </p>
                  {cache.dstgThang12File && (
                    <div className="mt-1.5 truncate font-mono text-[11px] text-emerald-700">
                      Đã nạp: {cache.dstgThang12File}
                    </div>
                  )}
                </div>
                <div className="mt-3 flex flex-wrap gap-1.5">
                  {editable && (
                    <label className="inline-flex cursor-pointer items-center gap-1 rounded bg-sky-700 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-sky-800">
                      <Upload className="h-3 w-3" /> Chọn file
                      <input
                        type="file"
                        accept=".xlsx,.xls"
                        disabled={busy}
                        onChange={(e) => void handleSelectDstgThang12(e)}
                        className="hidden"
                      />
                    </label>
                  )}
                  {editable && cache.dstgThang12.length > 0 && (
                    <button
                      type="button"
                      onClick={() => handleClearSource('dstg_thang12')}
                      className="rounded border border-rose-200 bg-white px-2 py-1 text-[11px] font-semibold text-rose-600 hover:bg-rose-50"
                    >
                      Xóa
                    </button>
                  )}
                </div>
              </div>

              {/* Nguồn 10: D03a-TS (chọn nhiều file cùng lúc) */}
              <div className="flex flex-col justify-between rounded-xl border border-teal-200 bg-teal-50/40 p-3.5 text-xs">
                <div>
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-bold text-slate-900">C. Dữ liệu D03a-TS (mẫu 10)</span>
                    <span className="rounded bg-white px-2 py-0.5 font-mono text-[11px] font-bold text-teal-800">
                      {cache.d03aRows.length} dòng
                    </span>
                  </div>
                  <p className="mt-1 text-[11px] text-slate-600">
                    <strong>Cách xuất TST:</strong> Báo cáo \ Báo cáo thu \ Phát sinh tăng giảm BHYT (D03a-TS) → Chọn đơn vị, Alt+F9 lấy hết chỉ tiêu, xuất theo tháng T1/{y1} → T1/{y2}. Cho phép chọn nhiều file cùng lúc.
                  </p>
                  {cache.d03aFiles.length > 0 && (
                    <div className="mt-1.5 truncate font-mono text-[11px] text-teal-800">
                      Đã gộp {cache.d03aFiles.length} file: {cache.d03aFiles.join(', ')}
                    </div>
                  )}
                </div>
                <div className="mt-3 flex flex-wrap gap-1.5">
                  {editable && (
                    <label className="inline-flex cursor-pointer items-center gap-1 rounded bg-teal-700 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-teal-800">
                      <Upload className="h-3 w-3" /> Chọn nhiều file D03a
                      <input
                        type="file"
                        accept=".xlsx,.xls"
                        multiple
                        disabled={busy}
                        onChange={(e) => void handleSelectD03aFiles(e)}
                        className="hidden"
                      />
                    </label>
                  )}
                  {editable && cache.d03aRows.length > 0 && (
                    <button
                      type="button"
                      onClick={() => handleClearSource('d03a')}
                      className="rounded border border-rose-200 bg-white px-2 py-1 text-[11px] font-semibold text-rose-600 hover:bg-rose-50"
                    >
                      Xóa
                    </button>
                  )}
                </div>
              </div>
            </div>

            {sourceErrors.length > 0 && (
              <div className="space-y-2 rounded-lg border border-rose-200 bg-rose-50 p-3 text-xs text-rose-800">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="font-bold">
                    Dòng lỗi bị bỏ qua ngay khi đọc file ({sourceErrors.length} dòng):
                  </div>
                  <button
                    type="button"
                    onClick={() =>
                      void exportUnitSourceErrorsExcel(
                        `${unit.maDonVi}_Danh_sach_dong_loi_nap_file.xlsx`,
                        sourceErrors
                      )
                    }
                    className="inline-flex items-center gap-1 rounded border border-rose-300 bg-white px-2.5 py-1 text-[11px] font-semibold text-rose-700 hover:bg-rose-100"
                  >
                    <Download className="h-3 w-3" /> Xuất Excel toàn bộ lỗi ({sourceErrors.length})
                  </button>
                </div>
                {sourceErrorSummary.length > 0 && (
                  <div className="flex flex-wrap gap-1.5">
                    {sourceErrorSummary.map(([reason, cnt]) => (
                      <span
                        key={reason}
                        className="rounded border border-rose-200 bg-white px-2 py-0.5 text-[11px] font-medium text-rose-900"
                      >
                        {reason}: <strong>{cnt}</strong>
                      </span>
                    ))}
                  </div>
                )}
                <ul className="list-disc pl-5 text-[11px]">
                  {sourceErrors.slice(0, 30).map((err, i) => (
                    <li key={i}>{err}</li>
                  ))}
                </ul>
                {sourceErrors.length > 30 && (
                  <div className="text-[11px] font-semibold text-rose-700">
                    ... và còn {sourceErrors.length - 30} dòng lỗi khác — bấm Xuất Excel ở trên để xem đầy đủ.
                  </div>
                )}
              </div>
            )}

            {hasAllThreeSources && d03aAnalysis && (
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-emerald-300 bg-emerald-50 px-4 py-3 text-xs text-emerald-900">
                <div className="flex items-start gap-2.5">
                  <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
                  <div>
                    <div className="font-bold">
                      Đã import đủ 3 mẫu 8 – 9 – 10 và hoàn tất rà soát dữ liệu D03a-TS.
                    </div>
                    <div className="mt-0.5 text-emerald-800">
                      Phát hiện <strong>{effectiveGroups.length}</strong> nhóm phát sinh (trong đó{' '}
                      <strong>{readyGroups.length}</strong> nhóm sẵn sàng thêm vào Bảng đối chiếu). Kết quả rà soát &amp; đối chiếu hiển thị ở phần <strong>Bước 2</strong> phía dưới.
                    </div>
                  </div>
                </div>
                <button
                  type="button"
                  onClick={() =>
                    d03aResultRef.current?.scrollIntoView({ behavior: 'smooth', block: 'start' })
                  }
                  className="inline-flex shrink-0 items-center gap-1.5 rounded-lg bg-emerald-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-emerald-800"
                >
                  <span>Xem kết quả rà soát ở phía dưới</span>
                  <ArrowDown className="h-3.5 w-3.5" />
                </button>
              </div>
            )}
          </section>

          {d03aAnalysis && (
            <>
              {/* Đề xuất cập nhật mức thù lao thu hồi gốc cho các đợt đã nhập liệu trước đó */}
              {d03aAnalysis.recoveryUpgrades.length > 0 && (
                <section className="space-y-3 rounded-xl border border-amber-300 bg-amber-50/70 p-4 shadow-sm">
                  <div className="flex flex-wrap items-center justify-between gap-3">
                    <div className="flex items-start gap-2.5">
                      <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600" />
                      <div className="text-xs">
                        <h4 className="font-bold text-amber-950">
                          Phát hiện {d03aAnalysis.recoveryUpgrades.length} đợt Giảm hoàn trả đã nhập trước đây cần cập nhật mức thù lao thu hồi gốc
                        </h4>
                        <p className="mt-0.5 text-amber-900">
                          Các đợt này đã được đưa lên Bảng đối chiếu theo tỷ lệ chung của tháng giảm. Hệ thống có thể tự động tách lại theo đúng tỷ lệ từng thẻ đã chi ở đợt tăng gốc mà vẫn giữ nguyên UNC và giải trình hiện có.
                        </p>
                      </div>
                    </div>
                    {editable && (
                      <button
                        type="button"
                        onClick={() => handleUpgradeRecoveryBatches(d03aAnalysis.recoveryUpgrades)}
                        className="inline-flex shrink-0 items-center gap-1.5 rounded-lg bg-amber-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-amber-800"
                      >
                        <RefreshCw className="h-3.5 w-3.5" /> Cập nhật &amp; tách lại{' '}
                        {d03aAnalysis.recoveryUpgrades.length} đợt giảm
                      </button>
                    )}
                  </div>
                  <div className="space-y-1.5 text-[11px]">
                    {d03aAnalysis.recoveryUpgrades.map((up) => (
                      <div
                        key={`${up.cumId}_${up.batchKey}`}
                        className="rounded-lg border border-amber-200 bg-white px-3 py-2 text-slate-700"
                      >
                        <span className="font-mono font-bold text-sky-900">
                          Đợt #{up.cumStt} ({up.namPs}.{String(up.thangPs).padStart(2, '0')}.{up.dotPs})
                        </span>
                        {up.cumName ? <span className="ml-1 text-slate-500">• {up.cumName}</span> : null}
                        <span className="mx-2 text-slate-400">|</span>
                        <span>
                          Trước: <strong>{up.oldRows.length}</strong> dòng ({up.oldRows.reduce((s, r) => s + r.soLuong, 0)} thẻ, chưa gắn mức gốc)
                        </span>
                        <span className="mx-2 text-amber-700">→</span>
                        <span>
                          Sau: <strong>{up.replacementGroups.length}</strong> dòng (
                          {up.replacementGroups
                            .map((rg) => {
                              const rule = rg.thuLaoGocRuleId
                                ? thuLaoRuleMap.get(rg.thuLaoGocRuleId)
                                : undefined;
                              const badge = rule
                                ? formatThuLaoRuleShortBadge(rule)
                                : 'Chưa khớp QĐ gốc';
                              return `${rg.soLuong} thẻ [${badge}]`;
                            })
                            .join(' + ')}
                          )
                        </span>
                      </div>
                    ))}
                  </div>
                </section>
              )}

              {/* Bước 2: Bảng gom nhóm đề xuất đưa vào Bảng đối chiếu */}
              <section
                ref={d03aResultRef}
                className="space-y-3 rounded-xl border border-slate-200 bg-white p-5 shadow-sm"
              >
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h4 className="text-sm font-bold text-slate-900">
                      Bước 2: Kết quả rà soát &amp; gom nhóm đưa vào Bảng đối chiếu ({effectiveGroups.length} nhóm)
                    </h4>
                    <p className="mt-0.5 text-xs text-slate-500">
                      Tổng dòng D03a: <strong>{d03aAnalysis.stats.totalD03a}</strong> • Bỏ qua lương = 0:{' '}
                      <strong>{d03aAnalysis.stats.skippedZeroSalary}</strong> • Giảm hết hạn kịp thời (bỏ qua):{' '}
                      <strong>{d03aAnalysis.stats.giamKipThoi}</strong> • Cá nhân hợp lệ:{' '}
                      <strong>{d03aAnalysis.stats.candidateIndividuals}</strong>
                    </p>
                  </div>
                  {editable && readyGroups.length > 0 && (
                    <button
                      type="button"
                      onClick={() => handleAddGroups(readyGroups)}
                      className="inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-teal-800"
                    >
                      <Plus className="h-3.5 w-3.5" /> Thêm tất cả hợp lệ ({readyGroups.length} nhóm)
                    </button>
                  )}
                </div>

                <div className="max-h-96 overflow-auto rounded-lg border border-slate-200">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                        <th className="p-2">Mã đợt PS</th>
                        <th className="p-2">Loại PS</th>
                        <th className="p-2 text-right">Lương CS / NSNN</th>
                        <th className="p-2">Mức đóng áp dụng</th>
                        <th className="p-2 text-right">Số lượng</th>
                        <th className="p-2">Từ → Đến (Hết HSD)</th>
                        <th className="p-2 text-right">Số tiền ĐT</th>
                        <th className="p-2">Đối chiếu / Cảnh báo</th>
                        {editable && <th className="p-2 text-right">Thao tác</th>}
                      </tr>
                    </thead>
                    <tbody>
                      {effectiveGroups.length === 0 ? (
                        <tr>
                          <td colSpan={editable ? 9 : 8} className="p-6 text-center text-slate-400">
                            Không có nhóm phát sinh hợp lệ nào để đưa vào Bảng đối chiếu.
                          </td>
                        </tr>
                      ) : (
                        effectiveGroups.map((g) => {
                          const canAdd =
                            editable &&
                            (g.status === 'ready' || g.status === 'warning_diff_amount') &&
                            Boolean(g.mucDongId);
                          return (
                            <tr key={g.groupKey} className="border-b border-slate-100 hover:bg-slate-50/70">
                              <td className="p-2 font-mono font-semibold text-sky-800">
                                {g.namPs}.{String(g.thangPs).padStart(2, '0')}.{g.dotPs}
                              </td>
                              <td className="p-2 font-medium">
                                <div>{g.loaiPs}</div>
                                {g.loaiPs === 'Giảm hoàn trả' && g.thuLaoGocRuleId && (
                                  <div className="mt-0.5">
                                    <span className="inline-block rounded bg-sky-50 px-1.5 py-0.5 text-[10px] font-semibold text-sky-800">
                                      Thu hồi:{' '}
                                      {thuLaoRuleMap.get(g.thuLaoGocRuleId)
                                        ? formatThuLaoRuleShortBadge(
                                            thuLaoRuleMap.get(g.thuLaoGocRuleId)!
                                          )
                                        : g.thuLaoGocRuleId}
                                    </span>
                                  </div>
                                )}
                                {g.loaiPs === 'Giảm hoàn trả' && g.thuLaoGocUnmatched && (
                                  <div className="mt-1">
                                    <select
                                      value={g.thuLaoGocRuleId ?? ''}
                                      disabled={!editable}
                                      onChange={(e) =>
                                        setOverrideThuLaoRules((prev) => ({
                                          ...prev,
                                          [g.groupKey]: e.target.value,
                                        }))
                                      }
                                      className="max-w-[200px] rounded border border-amber-400 bg-amber-50 px-1 py-0.5 text-[10px] font-medium text-amber-900"
                                    >
                                      <option value="">-- Chọn mức thu hồi gốc --</option>
                                      {thuLaoRules.map((rule) => (
                                        <option key={rule.id} value={rule.id}>
                                          {formatThuLaoRuleOptionLabel(rule)}
                                        </option>
                                      ))}
                                    </select>
                                  </div>
                                )}
                              </td>
                              <td className="tabular-nums p-2 text-right text-slate-600">
                                {formatCurrency(g.mucLuong, separator)}{' '}
                                <span className="text-[11px] text-slate-400">
                                  ({g.tyLeNsnn !== null ? `${g.tyLeNsnn}% NS` : '?% NS'})
                                </span>
                              </td>
                              <td className="p-2">
                                {editable && g.status !== 'blocked_duplicate' ? (
                                  <select
                                    value={g.mucDongId}
                                    onChange={(e) =>
                                      setOverrideRates((prev) => ({
                                        ...prev,
                                        [g.groupKey]: e.target.value,
                                      }))
                                    }
                                    className={`rounded border px-1.5 py-0.5 text-xs ${
                                      !g.mucDongId
                                        ? 'border-rose-400 bg-rose-50 font-semibold text-rose-800'
                                        : 'border-slate-300 bg-white'
                                    }`}
                                  >
                                    <option value="">-- Chọn mức đóng --</option>
                                    <MucDongOptions
                                      mucDongs={activeMucDongs}
                                      kyId={kyId}
                                      y1={y1}
                                      separator={separator}
                                    />
                                  </select>
                                ) : (
                                  <span className="font-mono">
                                    {g.donGiaDtCalc !== null
                                      ? formatCurrency(g.donGiaDtCalc, separator)
                                      : '—'}
                                  </span>
                                )}
                              </td>
                              <td className="tabular-nums p-2 text-right font-bold">
                                {formatCurrency(g.soLuong, separator)}
                              </td>
                              <td className="p-2 font-mono">
                                {formatYmDisplay(g.tuNam, g.tuThang)} →{' '}
                                {formatYmDisplay(g.denNam, g.denThang)}
                              </td>
                              <td className="tabular-nums p-2 text-right font-semibold">
                                {formatCurrency(g.expectedAmount, separator)}
                              </td>
                              <td className="p-2">
                                {g.status === 'ready' && (
                                  <span className="inline-flex items-center gap-1 rounded bg-emerald-50 px-2 py-0.5 text-[11px] font-semibold text-emerald-700">
                                    <CheckCircle2 className="h-3 w-3" /> {g.message ?? 'Sẵn sàng thêm'}
                                  </span>
                                )}
                                {g.status === 'warning_diff_amount' && (
                                  <span className="inline-flex items-center gap-1 rounded bg-amber-50 px-2 py-0.5 text-[11px] font-semibold text-amber-800">
                                    <AlertTriangle className="h-3 w-3" /> {g.message}
                                  </span>
                                )}
                                {g.status === 'needs_rate' && (
                                  <span className="rounded bg-rose-50 px-2 py-0.5 text-[11px] font-semibold text-rose-700">
                                    {g.message}
                                  </span>
                                )}
                                {g.status === 'blocked_duplicate' && (
                                  <span className="rounded bg-slate-100 px-2 py-0.5 text-[11px] font-semibold text-slate-600">
                                    {g.message}
                                  </span>
                                )}
                              </td>
                              {editable && (
                                <td className="p-2 text-right">
                                  {canAdd ? (
                                    <button
                                      type="button"
                                      onClick={() => handleAddGroups([g])}
                                      className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                                    >
                                      <Plus className="h-3 w-3" /> Thêm
                                    </button>
                                  ) : (
                                    <span className="text-[11px] text-slate-400">—</span>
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
              </section>

              {/* Bước 3: 4 danh sách cảnh báo (cho phép xuất Excel) */}
              {warningSections.some((sec) => sec.rows.length > 0) && (
                <section className="space-y-3 rounded-xl border border-amber-200 bg-white p-5 shadow-sm">
                  <div className="flex items-center gap-2 text-sm font-bold text-amber-900">
                    <AlertTriangle className="h-4 w-4 text-amber-600" />
                    Danh sách cảnh báo khi rà soát D03a-TS (không thêm vào Bảng đối chiếu)
                  </div>

                  {warningSections
                    .filter((sec) => sec.rows.length > 0)
                    .map((sec) => {
                      const isSelectable = Boolean(sec.selectable && editable);
                      const selectableKeys = sec.selectable
                        ? sec.rows.map((w) => w.itemKey).filter((k): k is string => Boolean(k))
                        : [];
                      const selectedInSec = sec.selectable
                        ? sec.rows.filter((w) => w.itemKey && selectedBoSungKeys[w.itemKey])
                        : [];
                      const allSelected =
                        selectableKeys.length > 0 &&
                        selectableKeys.every((k) => Boolean(selectedBoSungKeys[k]));

                      return (
                        <div
                          key={sec.key}
                          className="overflow-hidden rounded-lg border border-amber-200 bg-amber-50/30"
                        >
                          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-amber-200 bg-amber-50 px-3.5 py-2 text-xs">
                            <div>
                              <span className="font-bold text-amber-950">
                                {sec.title} ({sec.rows.length} dòng)
                              </span>
                              <span className="ml-2 text-amber-800">{sec.desc}</span>
                            </div>
                            <div className="flex flex-wrap items-center gap-2">
                              {isSelectable && (
                                <button
                                  type="button"
                                  disabled={selectedInSec.length === 0}
                                  onClick={() => handleAddBoSungRows(selectedInSec)}
                                  className="inline-flex items-center gap-1 rounded bg-sky-700 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-sky-800 disabled:cursor-not-allowed disabled:bg-slate-300"
                                >
                                  <Plus className="h-3 w-3" /> Thêm vào Bảng đối chiếu (
                                  {selectedInSec.length})
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={() =>
                                  void exportUnitImportWarningsExcel(sec.key, sec.fileName, sec.rows)
                                }
                                className="inline-flex items-center gap-1 rounded border border-amber-400 bg-white px-2.5 py-1 text-[11px] font-semibold text-amber-900 hover:bg-amber-100"
                              >
                                <Download className="h-3 w-3" /> Xuất Excel
                              </button>
                            </div>
                          </div>
                          <div className="max-h-56 overflow-auto">
                            <table className="w-full border-collapse text-left text-[11px]">
                              <thead>
                                <tr className="border-b border-amber-200 bg-white/80 text-slate-600">
                                  {isSelectable && (
                                    <th className="w-8 p-2 text-center">
                                      <input
                                        type="checkbox"
                                        checked={allSelected}
                                        title="Chọn / Bỏ chọn tất cả"
                                        onChange={(e) => {
                                          const checked = e.target.checked;
                                          setSelectedBoSungKeys((prev) => {
                                            const next = { ...prev };
                                            for (const k of selectableKeys) {
                                              if (checked) next[k] = true;
                                              else delete next[k];
                                            }
                                            return next;
                                          });
                                        }}
                                      />
                                    </th>
                                  )}
                                  <th className="p-2">Mã BHXH</th>
                                  <th className="p-2">Họ tên</th>
                                  <th className="p-2">Mã đợt (MA_QT)</th>
                                  <th className="p-2">PA</th>
                                  <th className="p-2 text-right">Mức lương</th>
                                  {sec.selectable && <th className="p-2">Mức đóng áp dụng</th>}
                                  <th className="p-2">Từ tháng</th>
                                  <th className="p-2">Đến tháng (D03a)</th>
                                  <th className="p-2">HSD trước</th>
                                  <th className="p-2">Chi tiết</th>
                                </tr>
                              </thead>
                              <tbody>
                                {sec.rows.map((w, idx) => {
                                  const rowKey = w.itemKey ?? `${w.soBhxh}_${w.maQt}_${w.rowNum}_${idx}`;
                                  const isChecked = Boolean(w.itemKey && selectedBoSungKeys[w.itemKey]);
                                  const effMucDongId =
                                    (w.itemKey && overrideBoSungRates[w.itemKey] !== undefined
                                      ? overrideBoSungRates[w.itemKey]
                                      : w.mucDongId) ?? '';
                                  return (
                                    <tr
                                      key={rowKey}
                                      className={`border-b border-amber-100 ${
                                        isChecked ? 'bg-sky-50/70' : 'bg-white'
                                      }`}
                                    >
                                      {isSelectable && (
                                        <td className="p-2 text-center">
                                          <input
                                            type="checkbox"
                                            disabled={!w.itemKey}
                                            checked={isChecked}
                                            onChange={(e) => {
                                              if (!w.itemKey) return;
                                              const checked = e.target.checked;
                                              setSelectedBoSungKeys((prev) => {
                                                const next = { ...prev };
                                                if (checked) next[w.itemKey!] = true;
                                                else delete next[w.itemKey!];
                                                return next;
                                              });
                                            }}
                                          />
                                        </td>
                                      )}
                                      <td className="p-2 font-mono font-semibold">{w.soBhxh}</td>
                                      <td className="p-2">{w.hoTen}</td>
                                      <td className="p-2 font-mono">{w.maQt}</td>
                                      <td className="p-2 font-mono">{w.phuongAn}</td>
                                      <td className="tabular-nums p-2 text-right">
                                        {formatCurrency(w.mucLuong, separator)}
                                      </td>
                                      {sec.selectable && (
                                        <td className="p-2">
                                          {editable ? (
                                            <select
                                              value={effMucDongId}
                                              onChange={(e) => {
                                                if (!w.itemKey) return;
                                                const val = e.target.value;
                                                setOverrideBoSungRates((prev) => ({
                                                  ...prev,
                                                  [w.itemKey!]: val,
                                                }));
                                              }}
                                              className={`max-w-[190px] rounded border px-1.5 py-0.5 text-[11px] ${
                                                !effMucDongId && isChecked
                                                  ? 'border-rose-400 bg-rose-50 font-semibold text-rose-800'
                                                  : 'border-slate-300 bg-white'
                                              }`}
                                            >
                                              <option value="">-- Chọn mức đóng --</option>
                                              <MucDongOptions
                                                mucDongs={activeMucDongs}
                                                kyId={kyId}
                                                y1={y1}
                                                separator={separator}
                                              />
                                            </select>
                                          ) : (
                                            <span>{effMucDongId || '—'}</span>
                                          )}
                                        </td>
                                      )}
                                      <td className="p-2 font-mono">{w.tuThangDisplay}</td>
                                      <td className="p-2 font-mono">{w.denThangD03aDisplay}</td>
                                      <td className="p-2 font-mono">{w.hsdEndPrevDisplay ?? '—'}</td>
                                      <td className="p-2 text-amber-900">{w.lyDo}</td>
                                    </tr>
                                  );
                                })}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      );
                    })}
                </section>
              )}
            </>
          )}
        </div>
      )}
    </div>
  );
}
