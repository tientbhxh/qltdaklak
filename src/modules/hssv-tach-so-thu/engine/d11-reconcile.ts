import type {
  D11BatchReconcileItem,
  D11GiaiTrinhPsInput,
  D11RecordInput,
  D11ReconcileSummary,
  PhatSinhCalcResult,
} from '../types';

/**
 * Chuẩn hóa chuỗi đợt phát sinh từ TST:
 * - Dạng có dấu chấm: "2025.01.000028"
 * - Dạng 12 chữ số xuất từ TST (cột Z mẫu D11a-TS): "202610000001"
 * sang bộ (namPs, thangPs, dotPs) và dotKey chuẩn ("2026.10.1").
 */
export function normalizeDotPhatSinh(rawDot: string): {
  namPs: number;
  thangPs: number;
  dotPs: number;
  dotKey: string;
} {
  const cleaned = rawDot.trim();
  let namPs: number;
  let thangPs: number;
  let dotPs: number;

  if (cleaned.includes('.')) {
    const parts = cleaned.split('.');
    if (parts.length !== 3 || parts.some((p) => !/^\d+$/.test(p))) {
      throw new Error(`Định dạng đợt phát sinh không hợp lệ: "${rawDot}"`);
    }
    namPs = Number(parts[0]);
    thangPs = Number(parts[1]);
    dotPs = Number(parts[2]);
  } else if (/^\d{7,14}$/.test(cleaned)) {
    namPs = Number(cleaned.slice(0, 4));
    thangPs = Number(cleaned.slice(4, 6));
    dotPs = Number(cleaned.slice(6));
  } else {
    throw new Error(`Định dạng đợt phát sinh không hợp lệ: "${rawDot}"`);
  }

  if (
    !Number.isInteger(namPs) ||
    !Number.isInteger(thangPs) ||
    !Number.isInteger(dotPs) ||
    namPs < 2000 ||
    namPs > 2100 ||
    thangPs < 1 ||
    thangPs > 12 ||
    dotPs < 1
  ) {
    throw new Error(`Định dạng số đợt phát sinh không hợp lệ: "${rawDot}"`);
  }

  return {
    namPs,
    thangPs,
    dotPs,
    dotKey: `${namPs}.${thangPs}.${dotPs}`,
  };
}

export function formatDotPhatSinh(namPs: number, thangPs: number, dotPs: number): string {
  return `${namPs}.${String(thangPs).padStart(2, '0')}.${String(dotPs).padStart(6, '0')}`;
}

export function buildDotKey(namPs: number, thangPs: number, dotPs: number): string {
  return `${namPs}.${thangPs}.${dotPs}`;
}

/**
 * Đối chiếu 2 chiều giữa bảng Phát sinh năm nay và mẫu D11a-TS:
 * 1. Gom nhóm theo đợt phát sinh (namPs.thangPs.dotPs).
 * 2. Với các đợt khớp 2 bên:
 *    - Nếu |chênh lệch| <= nguongMoiThe (mặc định 10đ) * |tổng số thẻ đợt|:
 *      tự động lấy thuLaoChot = thuLaoD11 kèm cờ cảnh báo nhẹ (autoAdjustedToD11 = true).
 *    - Nếu vượt ngưỡng: trạng thái mismatch_over_threshold, bắt buộc chuyên quản thuyết minh.
 * 3. Các đợt chỉ có trên PS: gợi ý mặc định "PS không lên D11a-TS".
 * 4. Các đợt chỉ có trên D11: cho phép chọn 1 trong 4 nguyên nhân loại trừ.
 */
export function reconcileD11TwoWay(
  psRows: ReadonlyArray<PhatSinhCalcResult>,
  d11Records: ReadonlyArray<D11RecordInput>,
  giaiTrinhPsList: ReadonlyArray<D11GiaiTrinhPsInput> = [],
  nguongMoiThe = 10,
  chiTheoD11Keys: ReadonlyArray<string> = []
): D11ReconcileSummary {
  const chiTheoD11Set = new Set(chiTheoD11Keys);
  const psMap = new Map<
    string,
    { namPs: number; thangPs: number; dotPs: number; soThe: number; thuLao: number }
  >();

  for (const r of psRows) {
    if (r.input.nguon !== 'NAM_NAY') continue;
    const key = buildDotKey(r.input.namPs, r.input.thangPs, r.input.dotPs);
    const existing = psMap.get(key) ?? {
      namPs: r.input.namPs,
      thangPs: r.input.thangPs,
      dotPs: r.input.dotPs,
      soThe: 0,
      thuLao: 0,
    };
    existing.soThe += r.input.soLuong;
    existing.thuLao += r.thuLaoTinhToan;
    psMap.set(key, existing);
  }

  const d11Map = new Map<
    string,
    {
      namPs: number;
      thangPs: number;
      dotPs: number;
      dotGoc: string;
      thuLaoD11: number;
      nguyenNhanOnlyD11?: string;
      thuyetMinh?: string;
    }
  >();

  for (const d of d11Records) {
    const key = buildDotKey(d.namPs, d.thangPs, d.dotPs);
    const existing = d11Map.get(key);
    if (existing) {
      existing.thuLaoD11 += d.thuLaoD11;
    } else {
      d11Map.set(key, {
        namPs: d.namPs,
        thangPs: d.thangPs,
        dotPs: d.dotPs,
        dotGoc: d.dotGoc,
        thuLaoD11: d.thuLaoD11,
        nguyenNhanOnlyD11: d.nguyenNhanOnlyD11,
        thuyetMinh: d.thuyetMinh,
      });
    }
  }

  const gtPsMap = new Map<string, D11GiaiTrinhPsInput>();
  for (const gt of giaiTrinhPsList) {
    gtPsMap.set(buildDotKey(gt.namPs, gt.thangPs, gt.dotPs), gt);
  }

  const allKeys = new Set<string>([...psMap.keys(), ...d11Map.keys()]);
  const sortedKeys = Array.from(allKeys).sort((a, b) => {
    const [ay, am, ad] = a.split('.').map(Number);
    const [by, bm, bd] = b.split('.').map(Number);
    return (ay ?? 0) - (by ?? 0) || (am ?? 0) - (bm ?? 0) || (ad ?? 0) - (bd ?? 0);
  });

  const items: D11BatchReconcileItem[] = [];
  let tongThuLaoTinhToan = 0;
  let tongThuLaoD11 = 0;
  let tongThuLaoChot = 0;
  let countAutoAdjusted = 0;
  let countMismatchOverThreshold = 0;
  let countOnlyOnPs = 0;
  let countOnlyOnD11 = 0;
  let missingExplanationsCount = 0;

  for (const key of sortedKeys) {
    const ps = psMap.get(key);
    const d11 = d11Map.get(key);
    const gtPs = gtPsMap.get(key);

    if (ps && d11) {
      const diff = ps.thuLao - d11.thuLaoD11;
      const absDiff = Math.abs(diff);
      const tolerance = nguongMoiThe * Math.abs(ps.soThe);

      let status: D11BatchReconcileItem['status'];
      const chiTheoD11 = chiTheoD11Set.has(key);
      const thuLaoChot = chiTheoD11 ? d11.thuLaoD11 : ps.thuLao;
      let autoAdjusted = false;
      let requiresExplanation = false;

      if (absDiff === 0) {
        status = 'matched_exact';
      } else if (absDiff <= tolerance) {
        status = 'matched_within_tolerance';
        autoAdjusted = chiTheoD11;
        countAutoAdjusted++;
      } else {
        status = 'mismatch_over_threshold';
        requiresExplanation = true;
        countMismatchOverThreshold++;
      }

      const thuyetMinh = d11.thuyetMinh ?? gtPs?.thuyetMinh;
      if (requiresExplanation && !thuyetMinh?.trim()) {
        missingExplanationsCount++;
      }

      tongThuLaoTinhToan += ps.thuLao;
      tongThuLaoD11 += d11.thuLaoD11;
      tongThuLaoChot += thuLaoChot;

      items.push({
        dotKey: key,
        namPs: ps.namPs,
        thangPs: ps.thangPs,
        dotPs: ps.dotPs,
        dotGocD11: d11.dotGoc,
        soTheDot: ps.soThe,
        thuLaoTinhToan: ps.thuLao,
        thuLaoD11: d11.thuLaoD11,
        thuLaoChot,
        chenhLech: diff,
        nguongDungSai: tolerance,
        status,
        chiTheoD11,
        autoAdjustedToD11: autoAdjusted,
        nguyenNhan: gtPs?.nguyenNhan,
        thuyetMinh,
        requiresExplanation,
      });
    } else if (ps && !d11) {
      countOnlyOnPs++;
      const nguyenNhan = gtPs?.nguyenNhan;
      const thuyetMinh = gtPs?.thuyetMinh;
      const requiresExplanation = ps.thuLao !== 0;
      const hasReason =
        Boolean(nguyenNhan?.trim()) &&
        (nguyenNhan !== 'Khác' || Boolean(thuyetMinh?.trim()));
      if (requiresExplanation && !hasReason) {
        missingExplanationsCount++;
      }

      tongThuLaoTinhToan += ps.thuLao;
      tongThuLaoChot += ps.thuLao;

      items.push({
        dotKey: key,
        namPs: ps.namPs,
        thangPs: ps.thangPs,
        dotPs: ps.dotPs,
        soTheDot: ps.soThe,
        thuLaoTinhToan: ps.thuLao,
        thuLaoD11: 0,
        thuLaoChot: ps.thuLao,
        chenhLech: ps.thuLao,
        nguongDungSai: nguongMoiThe * Math.abs(ps.soThe),
        status: 'only_on_ps',
        chiTheoD11: false,
        autoAdjustedToD11: false,
        nguyenNhan,
        thuyetMinh,
        requiresExplanation,
      });
    } else if (d11 && !ps) {
      countOnlyOnD11++;
      const nguyenNhan = d11.nguyenNhanOnlyD11;
      const thuyetMinh = d11.thuyetMinh;
      const requiresExplanation = true;
      const hasReason =
        Boolean(nguyenNhan) && (nguyenNhan !== 'Khác' || Boolean(thuyetMinh?.trim()));
      if (!hasReason) {
        missingExplanationsCount++;
      }

      tongThuLaoD11 += d11.thuLaoD11;

      items.push({
        dotKey: key,
        namPs: d11.namPs,
        thangPs: d11.thangPs,
        dotPs: d11.dotPs,
        dotGocD11: d11.dotGoc,
        soTheDot: 0,
        thuLaoTinhToan: 0,
        thuLaoD11: d11.thuLaoD11,
        thuLaoChot: 0,
        chenhLech: -d11.thuLaoD11,
        nguongDungSai: 0,
        status: 'only_on_d11',
        chiTheoD11: false,
        autoAdjustedToD11: false,
        nguyenNhan,
        thuyetMinh,
        requiresExplanation,
      });
    }
  }

  return {
    items,
    tongThuLaoTinhToan,
    tongThuLaoD11,
    tongThuLaoChot,
    countAutoAdjusted,
    countMismatchOverThreshold,
    countOnlyOnPs,
    countOnlyOnD11,
    missingExplanationsCount,
  };
}

/**
 * Hợp nhất dữ liệu D11a-TS mới import vào bản ghi D11 hiện có của 1 đơn vị.
 * Luôn giữ nguyên diễn giải chuyên quản (nguyenNhanOnlyD11, thuyetMinh) theo khóa đợt PS.
 */
export function mergeD11RecordsForUnit(
  existingRecords: ReadonlyArray<D11RecordInput>,
  incomingRows: ReadonlyArray<D11RecordInput>,
  mode: 'merge' | 'replace_units' = 'merge'
): D11RecordInput[] {
  const existingByKey = new Map<string, D11RecordInput>();
  for (const rec of existingRecords) {
    existingByKey.set(buildDotKey(rec.namPs, rec.thangPs, rec.dotPs), rec);
  }

  const mergedIncoming: D11RecordInput[] = incomingRows.map((row) => {
    const prevRec = existingByKey.get(buildDotKey(row.namPs, row.thangPs, row.dotPs));
    if (!prevRec) return row;
    return {
      ...row,
      nguyenNhanOnlyD11: row.nguyenNhanOnlyD11 ?? prevRec.nguyenNhanOnlyD11,
      thuyetMinh: row.thuyetMinh ?? prevRec.thuyetMinh,
    };
  });

  if (mode === 'replace_units') {
    return mergedIncoming;
  }

  const incomingKeys = new Set(
    mergedIncoming.map((r) => buildDotKey(r.namPs, r.thangPs, r.dotPs))
  );
  const keptExisting = existingRecords.filter(
    (rec) => !incomingKeys.has(buildDotKey(rec.namPs, rec.thangPs, rec.dotPs))
  );
  return [...keptExisting, ...mergedIncoming];
}

export interface D11ExplainedDiffSummary {
  /** Số đợt lệch cần thuyết minh nhưng chưa thuyết minh đủ */
  unexplainedCount: number;
  /** Tổng chênh lệch đã thuyết minh đủ (chọn nguyên nhân + chi tiết nếu bắt buộc) */
  explainedAmount: number;
  /** Tổng chênh lệch chưa thuyết minh */
  unexplainedAmount: number;
  /** Tổng chênh lệch trong ngưỡng tự khớp D11a-TS (không cần thuyết minh) */
  autoAdjustedAmount: number;
}

/**
 * Phân loại chênh lệch D11a-TS thành: đã thuyết minh / chưa thuyết minh / tự khớp trong ngưỡng.
 * `reasons`: danh mục lý do chênh lệch D11 đang hoạt động (label + requireDetail).
 */
export function summarizeD11ExplainedDiff(
  items: ReadonlyArray<D11BatchReconcileItem>,
  reasons: ReadonlyArray<{ label: string; requireDetail: boolean }>
): D11ExplainedDiffSummary {
  let unexplainedCount = 0;
  let explained = 0;
  let unexplained = 0;
  let autoAdjusted = 0;

  for (const item of items) {
    if (item.chenhLech === 0) continue;
    if (item.status === 'matched_within_tolerance') {
      autoAdjusted += item.chenhLech;
      continue;
    }
    const needsExplain =
      item.status === 'only_on_d11' ||
      item.status === 'only_on_ps' ||
      item.status === 'mismatch_over_threshold';
    if (!needsExplain) continue;

    const label = item.nguyenNhan?.trim();
    const meta = label ? reasons.find((r) => r.label === label) : undefined;
    const isExplained =
      Boolean(label) && Boolean(meta) && (!meta?.requireDetail || Boolean(item.thuyetMinh?.trim()));
    if (isExplained) {
      explained += item.chenhLech;
    } else {
      unexplainedCount++;
      unexplained += item.chenhLech;
    }
  }

  return {
    unexplainedCount,
    explainedAmount: explained,
    unexplainedAmount: unexplained,
    autoAdjustedAmount: autoAdjusted,
  };
}
