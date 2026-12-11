import { Decimal, roundHalfAwayFromZero, sumExact } from '@core/math/decimal';
import { toMonthIndex } from '@core/math/month-index';
import type { KyBaoCao } from '@core/types';
import type {
  AdjustmentCalcResult,
  AdjustmentInput,
  CumCalcResult,
  CumDoiChieuInput,
  EngineContext,
  PhatSinhCalcResult,
} from '../types';
import {
  calculatePhatSinhRow,
  isGiamHoanTraDeducted,
  isPhatSinhGiamHoanTra,
  resolveThuLaoRule,
} from './row-calc';

/**
 * Tính toán đầy đủ các chỉ tiêu cho 1 dòng điều chỉnh (theo Đợt hoặc theo Số tổng):
 * - Tự động suy ra NSNN TW / ĐP năm Y1 và Y2 dựa trên Mức đóng đã chọn.
 * - Tính Thù lao & Số thu tính thù lao nếu `tinhThuLao === true`.
 * - Tính Căn cứ trích CSSKBĐ năm Y1 nếu `trichCsskbd === true`.
 */
/**
 * Gợi ý mặc định 2 cờ "Có chi thù lao" / "Có trích CSSKBĐ" theo loại phát sinh đã chọn
 * (Giảm hoàn trả chỉ tính thù lao khi tháng hiệu lực có quy định thu hồi). Chuyên quản vẫn tự tick/bỏ tick để ép cách tính.
 */
export function resolveAdjustmentDefaultFlags(
  loaiPs: string,
  ctx: EngineContext,
  effectiveDate: string
): { tinhThuLao: boolean; trichCsskbd: boolean } {
  const psType = ctx.phatSinhTypes?.find((t) => t.tenLoai === loaiPs);
  if (!psType) return { tinhThuLao: true, trichCsskbd: true };
  return {
    tinhThuLao:
      psType.tinhThuLao &&
      (!psType.isGiamHoanTra || isGiamHoanTraDeducted(ctx.thuLaoRules, effectiveDate.slice(0, 7))),
    trichCsskbd: psType.trichCsskbd,
  };
}

export function calculateAdjustment(
  adj: AdjustmentInput,
  _ky: KyBaoCao,
  csskbdThang: ReadonlyArray<boolean>,
  ctx: EngineContext,
  effectiveDate: string
): AdjustmentCalcResult {
  // Loại phát sinh quyết định việc đưa số tiền vào cột Hoàn trả; 2 ô tick quyết định ép tính thù lao / CSSKBĐ
  const isGiamHoanTra = adj.loaiPs
    ? isPhatSinhGiamHoanTra(adj.loaiPs, ctx.phatSinhTypes)
    : false;
  const tinhThuLaoApplied = adj.tinhThuLao;
  const trichCsskbdApplied = adj.trichCsskbd;

  const firstMd = ctx.mucDongMap.values().next().value;
  const mucDong = ctx.mucDongMap.get(adj.mucDongId) ?? firstMd;

  const tyLeDt = mucDong?.tyLeDt ?? 0.65;
  const tyLeTw = mucDong?.tyLeNsTw ?? 0.3;
  const tyLeDp = mucDong?.tyLeNsDp ?? 0.05;
  const tyLeNs = mucDong?.tyLeNs ?? (tyLeTw + tyLeDp);
  const isB02a = mucDong?.nsnnRoundingMode === 'B02a-TS';

  const calcNs = (tienDt: number, tyLe: number) => {
    if (tyLeDt <= 0) return 0;
    const raw = new Decimal(tienDt).div(tyLeDt).times(tyLe);
    return isB02a ? raw.toNumber() : roundHalfAwayFromZero(raw, 0);
  };

  const tienNsY1 = calcNs(adj.tienDtY1, tyLeNs);
  const tienNsTwY1 = calcNs(adj.tienDtY1, tyLeTw);
  const tienNsDpY1 = new Decimal(tienNsY1).minus(tienNsTwY1).toNumber();

  const tienNsY2 = calcNs(adj.tienDtY2, tyLeNs);
  const tienNsTwY2 = calcNs(adj.tienDtY2, tyLeTw);
  const tienNsDpY2 = new Decimal(tienNsY2).minus(tienNsTwY2).toNumber();

  let tyLeThuLao = 0;
  let soThuChiThuLao = 0;
  let thuLaoTinhToan = 0;
  if (tinhThuLaoApplied) {
    const months = adj.soThangThuLao > 0 ? adj.soThangThuLao : 12;
    const rule = resolveThuLaoRule(ctx.thuLaoRules, effectiveDate, months);
    tyLeThuLao = rule?.tyLe ?? 0;
    soThuChiThuLao = adj.tienDtY1 + adj.tienDtY2;
    thuLaoTinhToan = roundHalfAwayFromZero(new Decimal(soThuChiThuLao).times(tyLeThuLao), 0);
  }

  let canCuCsskbdY1 = 0;
  if (trichCsskbdApplied) {
    const eligibleCount = csskbdThang.filter(Boolean).length;
    canCuCsskbdY1 = roundHalfAwayFromZero(
      new Decimal(adj.tienDtY1 + tienNsY1).times(eligibleCount).div(12),
      0
    );
  }

  return {
    input: adj,
    tienNsTwY1,
    tienNsDpY1,
    tienNsY1,
    tienNsTwY2,
    tienNsDpY2,
    tienNsY2,
    tyLeThuLao,
    soThuChiThuLao,
    thuLaoTinhToan,
    canCuCsskbdY1,
    tinhThuLaoApplied,
    trichCsskbdApplied,
    isGiamHoanTra,
  };
}

function parseDateToMonthIdx(dateStr: string): number | null {
  const m = /^(\d{4})-(\d{2})-\d{2}/.exec(dateStr.trim());
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  if (month < 1 || month > 12) return null;
  return toMonthIndex(year, month);
}

/**
 * Tính toán toàn bộ 1 Cụm đối chiếu (gồm >= 0 UNC và >= 0 Đợt phát sinh).
 * - Tính ngày hiệu lực quy định thù lao dựa trên ngày UNC sớm nhất của cụm.
 * - Tính `minUncMonthIdx` để phục vụ điều kiện (2) của đối chiếu C12-TS.
 * - Hỗ trợ Override cấp cụm (Cấp 1): khi bật isOverride, dùng overrideP / overrideQ
 *   và điều chỉnh tỷ lệ NSNN / CSSKBĐ tương ứng theo mức chênh lệch.
 */
export function calculateCumDoiChieu(
  cum: CumDoiChieuInput,
  ky: KyBaoCao,
  csskbdThang: ReadonlyArray<boolean>,
  ctx: EngineContext
): CumCalcResult {
  const sortedDates = cum.uncs
    .map((u) => u.ngayUnc)
    .filter((d) => /^\d{4}-\d{2}-\d{2}/.test(d))
    .sort();

  const earliestUncDate = sortedDates[0] ?? ctx.defaultEffectiveDate ?? `${ky.namHienTai}-01-01`;

  let minUncMonthIdx: number | null = null;
  for (const u of cum.uncs) {
    const idx = parseDateToMonthIdx(u.ngayUnc);
    if (idx !== null && (minUncMonthIdx === null || idx < minUncMonthIdx)) {
      minUncMonthIdx = idx;
    }
  }

  const tongTienUnc = sumExact(cum.uncs.map((u) => u.soTienUnc));

  const rows: PhatSinhCalcResult[] = cum.phatSinhs.map((ps) => {
    const mucDong = ctx.mucDongMap.get(ps.mucDongId);
    if (!mucDong) {
      throw new Error(`Không tìm thấy mức đóng "${ps.mucDongId}" cho dòng phát sinh "${ps.id}".`);
    }
    return calculatePhatSinhRow(ps, {
      ky,
      mucDong,
      csskbdThang,
      thuLaoRules: ctx.thuLaoRules,
      phatSinhTypes: ctx.phatSinhTypes,
      effectiveDate: earliestUncDate,
    });
  });

  const rawP = sumExact(rows.map((r) => r.tienDtGopY1));
  const rawQ = sumExact(rows.map((r) => r.tienDtGopY2));
  const rawNsY1 = sumExact(rows.map((r) => r.tienNsTongGopY1));
  const rawNsY2 = sumExact(rows.map((r) => r.tienNsTongGopY2));
  const rawCsskbd = sumExact(rows.map((r) => r.canCuCsskbdY1));

  const isOverride = Boolean(cum.isOverride);
  const overrideCalc =
    isOverride && cum.overrideDetail
      ? calculateAdjustment(cum.overrideDetail, ky, csskbdThang, ctx, earliestUncDate)
      : undefined;

  let effectiveP: number;
  let effectiveQ: number;
  let effectiveNsY1 = rawNsY1;
  let effectiveNsY2 = rawNsY2;
  let effectiveCanCuCsskbdY1 = rawCsskbd;
  let effectiveThuLaoDelta = 0;
  let effectiveSoThuThuLaoDelta = 0;
  let effectiveTheY1Delta = 0;
  let effectiveTheY2Delta = 0;

  if (overrideCalc) {
    effectiveP = new Decimal(rawP).plus(overrideCalc.input.tienDtY1).toNumber();
    effectiveQ = new Decimal(rawQ).plus(overrideCalc.input.tienDtY2).toNumber();
    effectiveNsY1 = new Decimal(rawNsY1).plus(overrideCalc.tienNsY1).toNumber();
    effectiveNsY2 = new Decimal(rawNsY2).plus(overrideCalc.tienNsY2).toNumber();
    effectiveCanCuCsskbdY1 = new Decimal(rawCsskbd).plus(overrideCalc.canCuCsskbdY1).toNumber();
    effectiveThuLaoDelta = overrideCalc.thuLaoTinhToan;
    effectiveSoThuThuLaoDelta = overrideCalc.soThuChiThuLao;
    effectiveTheY1Delta = overrideCalc.input.soTheY1;
    effectiveTheY2Delta = overrideCalc.input.soTheY2;
  } else {
    effectiveP =
      isOverride && cum.overrideP !== null && cum.overrideP !== undefined ? cum.overrideP : rawP;
    effectiveQ =
      isOverride && cum.overrideQ !== null && cum.overrideQ !== undefined ? cum.overrideQ : rawQ;

    // Nếu Override legacy thay đổi tổng tiền ĐT năm Y1/Y2 thì phân bổ tỷ lệ cho NSNN & CSSKBĐ
    if (isOverride && effectiveP !== rawP) {
      if (rawP !== 0) {
        effectiveNsY1 = roundHalfAwayFromZero(new Decimal(rawNsY1).times(effectiveP).div(rawP), 0);
      } else if (rows.length > 0 && rows[0]!.mucDong.tyLeDt > 0) {
        const md = rows[0]!.mucDong;
        effectiveNsY1 = roundHalfAwayFromZero(
          new Decimal(effectiveP).div(md.tyLeDt).times(md.tyLeNsTw + md.tyLeNsDp),
          0
        );
      }
    }

    if (isOverride && effectiveQ !== rawQ) {
      if (rawQ !== 0) {
        effectiveNsY2 = roundHalfAwayFromZero(new Decimal(rawNsY2).times(effectiveQ).div(rawQ), 0);
      } else if (rows.length > 0 && rows[0]!.mucDong.tyLeDt > 0) {
        const md = rows[0]!.mucDong;
        effectiveNsY2 = roundHalfAwayFromZero(
          new Decimal(effectiveQ).div(md.tyLeDt).times(md.tyLeNsTw + md.tyLeNsDp),
          0
        );
      }
    }

    if (isOverride && effectiveP !== rawP && rawP !== 0) {
      effectiveCanCuCsskbdY1 = roundHalfAwayFromZero(
        new Decimal(rawCsskbd).times(effectiveP).div(rawP),
        0
      );
    }
  }

  const chenhLechUnc = new Decimal(tongTienUnc).minus(effectiveP).minus(effectiveQ).toNumber();

  // Kiểm tra quy tắc đối ứng Loại UNC <-> Loại PS
  const warnings: string[] = [];
  const thoaiThuUncNames = new Set(
    ctx.uncTypes?.filter((t) => t.isThoaiThu).map((t) => t.tenLoai) ?? ['Thoái thu']
  );
  if (thoaiThuUncNames.size === 0) thoaiThuUncNames.add('Thoái thu');
  const hasThoaiThuUnc = cum.uncs.some((u) => thoaiThuUncNames.has(u.loaiUnc));
  const giamHoanTraNames = new Set(
    ctx.phatSinhTypes?.filter((t) => t.isGiamHoanTra).map((t) => t.tenLoai) ?? ['Giảm hoàn trả']
  );
  if (giamHoanTraNames.size === 0) giamHoanTraNames.add('Giảm hoàn trả');
  const hasGiamHoanTra = cum.phatSinhs.some((p) => giamHoanTraNames.has(p.loaiPs));
  if (hasThoaiThuUnc && !hasGiamHoanTra) {
    warnings.push('Cụm có UNC Thoái thu nhưng chưa có dòng phát sinh Giảm hoàn trả.');
  }
  if (!hasThoaiThuUnc && hasGiamHoanTra && cum.uncs.length > 0) {
    warnings.push('Cụm có phát sinh Giảm hoàn trả nhưng loại UNC chưa phải Thoái thu.');
  }
  const hasThuHoiUnc = cum.uncs.some((u) => u.loaiUnc === 'Thu hồi');
  const hasDcThuHoi = cum.phatSinhs.some((p) => p.loaiPs === 'DC do thu hồi');
  if (hasThuHoiUnc !== hasDcThuHoi && (hasThuHoiUnc || hasDcThuHoi)) {
    warnings.push('UNC Thu hồi và phát sinh DC do thu hồi nên đối ứng cùng cụm.');
  }
  if (isOverride && !cum.overrideReason?.trim()) {
    warnings.push('Đã bật Điều chỉnh thủ công nhưng chưa nhập lý do.');
  }
  for (const r of rows) {
    warnings.push(...r.warnings);
  }

  return {
    id: cum.id,
    stt: cum.stt,
    tenCum: cum.tenCum,
    uncs: cum.uncs,
    tongTienUnc,
    minUncMonthIdx,
    rows,
    rawP,
    rawQ,
    isOverride,
    effectiveP,
    effectiveQ,
    effectiveNsY1,
    effectiveNsY2,
    effectiveCanCuCsskbdY1,
    overrideReason: cum.overrideDetail?.reasonLabel ?? cum.overrideReason,
    overrideCalc,
    effectiveThuLaoDelta,
    effectiveSoThuThuLaoDelta,
    effectiveTheY1Delta,
    effectiveTheY2Delta,
    chenhLechUnc,
    warnings,
  };
}
