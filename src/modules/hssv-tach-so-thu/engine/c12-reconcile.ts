import { Decimal } from '@core/math/decimal';
import { isActiveInMonth, remainingMonthsAfter, toMonthIndex } from '@core/math/month-index';
import type { C12ReconcileResult, C12ReconcileRowDetail, CumCalcResult, PhatSinhCalcResult } from '../types';

/**
 * Đối chiếu C12-TS tại `thangKt` (1..12 của năm Y1) theo đúng 2 điều kiện đã chốt ở mục 4.1:
 *   Nguồn gồm cả SL_NAMTRUOC + Phát sinh năm nay thỏa mãn:
 *     (1) Thời điểm phát sinh <= T_KT: idx(namPs, thangPs) <= T_KT; HOẶC
 *     (2) Thuộc cụm đối chiếu có UNC nộp tiền tại tháng <= T_KT (dù đợt PS lập sau Tháng KT).
 *
 * Đối chiếu cả Số thẻ còn HSD và Số tiền còn lại sau Tháng KT.
 */
export function reconcileC12AtMonth(
  namHienTai: number,
  thangKt: number,
  cums: ReadonlyArray<CumCalcResult>,
  slNamTruocRows: ReadonlyArray<PhatSinhCalcResult>,
  c12SoDuCuoiKy: number | null,
  c12SoThe: number | null = null
): C12ReconcileResult {
  const checkMonthIdx = toMonthIndex(namHienTai, thangKt);
  const details: C12ReconcileRowDetail[] = [];

  const processRow = (
    row: PhatSinhCalcResult,
    minUncMonthIdx: number | null
  ): void => {
    const psMonthIdx = toMonthIndex(row.input.namPs, row.input.thangPs);
    const byPsMonth = psMonthIdx <= checkMonthIdx;
    const byUncMonth = minUncMonthIdx !== null && minUncMonthIdx <= checkMonthIdx;

    if (!byPsMonth && !byUncMonth) {
      return;
    }

    const activeAtCheck = isActiveInMonth(row.startIdx, row.endIdx, checkMonthIdx);
    const soTheConHsd = activeAtCheck ? row.input.soLuong : 0;
    const thangConLaiSauKt = remainingMonthsAfter(row.startIdx, row.endIdx, checkMonthIdx);
    const tienConLai = new Decimal(thangConLaiSauKt)
      .times(row.mucDong.donGiaDt)
      .times(row.input.soLuong)
      .toNumber();

    details.push({
      id: row.id,
      nguon: row.input.nguon,
      namPs: row.input.namPs,
      thangPs: row.input.thangPs,
      dotPs: row.input.dotPs,
      matchedBy: byPsMonth ? 'ps_month' : 'unc_month',
      soLuong: row.input.soLuong,
      startIdx: row.startIdx,
      endIdx: row.endIdx,
      soTheConHsd,
      thangConLaiSauKt,
      tienConLai,
    });
  };

  for (const row of slNamTruocRows) {
    processRow(row, null);
  }

  for (const cum of cums) {
    for (const row of cum.rows) {
      processRow(row, cum.minUncMonthIdx);
    }
  }

  let soTheConHsd = 0;
  let tongTienConLaiDec = new Decimal(0);
  for (const d of details) {
    soTheConHsd += d.soTheConHsd;
    tongTienConLaiDec = tongTienConLaiDec.plus(d.tienConLai);
  }

  const tongTienConLai = tongTienConLaiDec.toNumber();
  const chenhLech =
    c12SoDuCuoiKy !== null ? new Decimal(tongTienConLai).minus(c12SoDuCuoiKy).toNumber() : null;
  const chenhLechThe = c12SoThe !== null ? soTheConHsd - c12SoThe : null;
  const datYeuCau =
    chenhLech !== null
      ? chenhLech === 0 && (chenhLechThe === null || chenhLechThe === 0)
      : null;

  return {
    thangKt,
    checkMonthIdx,
    soTheConHsd,
    c12SoThe,
    chenhLechThe,
    tongTienConLai,
    c12SoDuCuoiKy,
    chenhLech,
    datYeuCau,
    details,
  };
}
