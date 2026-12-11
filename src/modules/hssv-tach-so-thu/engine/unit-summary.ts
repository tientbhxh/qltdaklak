import { Decimal, roundDownToZero, roundHalfAwayFromZero, sumExact } from '@core/math/decimal';
import type { KyBaoCao } from '@core/types';
import type {
  C12ReconcileResult,
  DonViKyInput,
  EngineContext,
  PhatSinhCalcResult,
  PhatSinhInput,
  ThuLaoBracketStats,
  UnitSummaryResult,
} from '../types';
import { calculateAdjustment, calculateCumDoiChieu } from './cum-calc';
import { reconcileC12AtMonth } from './c12-reconcile';
import { reconcileD11TwoWay } from './d11-reconcile';
import { calculatePhatSinhRow } from './row-calc';

/**
 * Tổng hợp toàn bộ số liệu của 1 Đơn vị trong kỳ báo cáo:
 * - Cụm đối chiếu UNC <-> Đợt phát sinh (kèm Override Cấp 1)
 * - Override Cấp 2 (số tổng toàn đơn vị)
 * - Tách NSNN 35%/55% và 30% TW / 50% TW / 5% ĐP
 * - Thù lao 3 khung thời hạn + tự động khớp D11a-TS <= 10đ/thẻ + đối chiếu 2 chiều
 * - CSSKBĐ 5% trên tổng (Năm trước + Năm nay) làm tròn ROUNDDOWN + 4 cột bổ sung
 * - Đối chiếu C12-TS theo các tháng đã import (hoặc mặc định tháng 12)
 */
export function calculateUnitSummary(
  unit: DonViKyInput,
  ctx: EngineContext,
  checkMonths: ReadonlyArray<number> = [12]
): UnitSummaryResult {
  const cums = unit.cums.map((c) => calculateCumDoiChieu(c, unit.ky, unit.csskbdThang, ctx));
  const allNamNayRows = cums.flatMap((c) => c.rows);

  const slNamTruocRows: PhatSinhCalcResult[] = unit.slNamTruoc.map((ps) => {
    const mucDong = ctx.mucDongMap.get(ps.mucDongId);
    if (!mucDong) {
      throw new Error(`Không tìm thấy mức đóng "${ps.mucDongId}" trên SL_NAMTRUOC (${ps.id}).`);
    }
    return calculatePhatSinhRow(ps, {
      ky: unit.ky,
      mucDong,
      csskbdThang: unit.csskbdThang,
      thuLaoRules: ctx.thuLaoRules,
      phatSinhTypes: ctx.phatSinhTypes,
      effectiveDate: `${unit.ky.namHienTai}-01-01`,
    });
  });

  // Override Cấp 2 (Điều chỉnh chung cho số tổng toàn đơn vị)
  const tongOverrideCalc = unit.overrideTongDetail
    ? calculateAdjustment(
        unit.overrideTongDetail,
        unit.ky,
        unit.csskbdThang,
        ctx,
        ctx.defaultEffectiveDate ?? `${unit.ky.namHienTai}-01-01`
      )
    : undefined;

  const cumTheY1Delta = sumExact(cums.map((c) => c.effectiveTheY1Delta));
  const cumTheY2Delta = sumExact(cums.map((c) => c.effectiveTheY2Delta));

  // Số thẻ
  const soTheY1 =
    sumExact(allNamNayRows.map((r) => r.soTheY1)) +
    cumTheY1Delta +
    (tongOverrideCalc?.input.soTheY1 ?? 0);
  const soTheY2 =
    sumExact(allNamNayRows.map((r) => r.soTheY2)) +
    cumTheY2Delta +
    (tongOverrideCalc?.input.soTheY2 ?? 0);
  const tongSoThe = soTheY1 + soTheY2;

  // Hoàn trả (các dòng loại "Giảm hoàn trả" và các dòng điều chỉnh chọn loại Giảm hoàn trả,
  // hiển thị số dương trên cột Hoàn trả)
  const giamHoanTraNames = new Set(
    ctx.phatSinhTypes?.filter((t) => t.isGiamHoanTra).map((t) => t.tenLoai) ?? ['Giảm hoàn trả']
  );
  if (giamHoanTraNames.size === 0) giamHoanTraNames.add('Giảm hoàn trả');
  const adjGiamHoanTra = [
    ...cums.map((c) => c.overrideCalc).filter((x): x is NonNullable<typeof x> => Boolean(x)),
    ...(tongOverrideCalc ? [tongOverrideCalc] : []),
  ].filter((a) => a.isGiamHoanTra);
  const hoanTraY1 =
    -sumExact(
      allNamNayRows.filter((r) => giamHoanTraNames.has(r.input.loaiPs)).map((r) => r.tienDtGopY1)
    ) - sumExact(adjGiamHoanTra.map((a) => a.input.tienDtY1));
  const hoanTraY2 =
    -sumExact(
      allNamNayRows.filter((r) => giamHoanTraNames.has(r.input.loaiPs)).map((r) => r.tienDtGopY2)
    ) - sumExact(adjGiamHoanTra.map((a) => a.input.tienDtY2));
  const tongHoanTra = hoanTraY1 + hoanTraY2;

  // Số tiền ĐT sau trừ hoàn trả (đã tính Override Cấp 1 tại từng cụm)
  const sumCumP = sumExact(cums.map((c) => c.effectiveP));
  const sumCumQ = sumExact(cums.map((c) => c.effectiveQ));

  const hasTongP = unit.overrideTongP !== null && unit.overrideTongP !== undefined;
  const hasTongQ = unit.overrideTongQ !== null && unit.overrideTongQ !== undefined;
  const hasTongOverride = Boolean(tongOverrideCalc) || hasTongP || hasTongQ;

  const hssvDongY1 = tongOverrideCalc
    ? new Decimal(sumCumP).plus(tongOverrideCalc.input.tienDtY1).toNumber()
    : hasTongP
      ? (unit.overrideTongP as number)
      : sumCumP;
  const hssvDongY2 = tongOverrideCalc
    ? new Decimal(sumCumQ).plus(tongOverrideCalc.input.tienDtY2).toNumber()
    : hasTongQ
      ? (unit.overrideTongQ as number)
      : sumCumQ;
  const sauTruHoanTra = hssvDongY1 + hssvDongY2;

  // Thực thu trước khi trừ hoàn trả (O4 = U4 + R4; P4 = V4 + S4)
  const thucThuY1 = hssvDongY1 + hoanTraY1;
  const thucThuY2 = hssvDongY2 + hoanTraY2;
  const tongThucThu = thucThuY1 + thucThuY2;

  // NSNN hỗ trợ (D03a-TS giữ số nguyên, B02a-TS chỉ làm tròn ở số tổng đơn vị)
  const rawNsY1 = sumExact(cums.map((c) => c.effectiveNsY1));
  const rawNsY2 = sumExact(cums.map((c) => c.effectiveNsY2));
  const nsHoTroY1 = roundHalfAwayFromZero(
    tongOverrideCalc
      ? new Decimal(rawNsY1).plus(tongOverrideCalc.tienNsY1).toNumber()
      : hasTongP && sumCumP !== 0
        ? new Decimal(rawNsY1).times(hssvDongY1).div(sumCumP).toNumber()
        : rawNsY1,
    0
  );
  const nsHoTroY2 = roundHalfAwayFromZero(
    tongOverrideCalc
      ? new Decimal(rawNsY2).plus(tongOverrideCalc.tienNsY2).toNumber()
      : hasTongQ && sumCumQ !== 0
        ? new Decimal(rawNsY2).times(hssvDongY2).div(sumCumQ).toNumber()
        : rawNsY2,
    0
  );

  // Tách 35% / 55% cho Y1 và tách 30% TW / 50% TW / 5% ĐP
  const nsY1Tw30 = sumExact(
    allNamNayRows.filter((r) => r.mucDong.tyLeNsTw === 0.3).map((r) => r.tienNsTwGopY1)
  );
  const nsY1Tw50 = sumExact(
    allNamNayRows.filter((r) => r.mucDong.tyLeNsTw === 0.5).map((r) => r.tienNsTwGopY1)
  );
  const nsY1Dp5 = sumExact(allNamNayRows.map((r) => r.tienNsDpGopY1));
  const nsY1Nhom35 = sumExact(
    allNamNayRows
      .filter((r) => r.mucDong.tyLeNsTw + r.mucDong.tyLeNsDp === 0.35)
      .map((r) => r.tienNsTongGopY1)
  );
  const nsY1Nhom55 = sumExact(
    allNamNayRows
      .filter((r) => r.mucDong.tyLeNsTw + r.mucDong.tyLeNsDp === 0.55)
      .map((r) => r.tienNsTongGopY1)
  );

  const nsY2Tw30 = sumExact(
    allNamNayRows.filter((r) => r.mucDong.tyLeNsTw === 0.3).map((r) => r.tienNsTwGopY2)
  );
  const nsY2Tw50 = sumExact(
    allNamNayRows.filter((r) => r.mucDong.tyLeNsTw === 0.5).map((r) => r.tienNsTwGopY2)
  );
  const nsY2Dp5 = sumExact(allNamNayRows.map((r) => r.tienNsDpGopY2));

  // Đối chiếu 2 chiều D11a-TS
  const maxThresholdPerCard = ctx.thuLaoRules.reduce(
    (max, r) => Math.max(max, r.nguongLechD11MoiThe),
    10
  );
  const d11Reconcile = reconcileD11TwoWay(
    allNamNayRows,
    unit.d11Records,
    unit.d11GiaiTrinhPs ?? [],
    maxThresholdPerCard,
    unit.d11ChiTheoD11Keys ?? []
  );

  // Thống kê thù lao theo 3 khung thời hạn (1-5t, 6-11t, >=12t) + không chi thù lao
  const soThuKhongChiThuLao = sumExact(
    allNamNayRows
      .filter((r) => r.input.khongChiThuLao)
      .map((r) => r.tienDtGopY1 + r.tienDtGopY2)
  );

  const adjCalcs = [
    ...cums.map((c) => c.overrideCalc).filter((x): x is NonNullable<typeof x> => Boolean(x)),
    ...(tongOverrideCalc ? [tongOverrideCalc] : []),
  ];

  const buildBracket = (minM: number, maxM: number | null): ThuLaoBracketStats => {
    const matched = allNamNayRows.filter(
      (r) =>
        r.soThangTinhThuLao >= minM && (maxM === null || r.soThangTinhThuLao <= maxM)
    );
    const matchedAdj = adjCalcs.filter((a) => {
      if (!a.tinhThuLaoApplied) return false;
      const m = a.input.soThangThuLao > 0 ? a.input.soThangThuLao : 12;
      return m >= minM && (maxM === null || m <= maxM);
    });
    const adjSoThe = sumExact(
      matchedAdj.map((a) =>
        Math.abs(a.input.soTheY1) >= Math.abs(a.input.soTheY2)
          ? a.input.soTheY1
          : a.input.soTheY2
      )
    );
    return {
      soThe: sumExact(matched.map((r) => r.input.soLuong)) + adjSoThe,
      tienThucThu:
        sumExact(matched.map((r) => r.tienDtGopY1 + r.tienDtGopY2)) +
        sumExact(matchedAdj.map((a) => a.soThuChiThuLao)),
      thuLaoTinhToan:
        sumExact(matched.map((r) => r.thuLaoTinhToan)) +
        sumExact(matchedAdj.map((a) => a.thuLaoTinhToan)),
    };
  };

  const thuLaoKhungDuoi6 = buildBracket(1, 5);
  const thuLaoKhung6Den11 = buildBracket(6, 11);
  const thuLaoKhungTu12 = buildBracket(12, null);

  const cumThuLaoDelta = sumExact(cums.map((c) => c.effectiveThuLaoDelta));
  const cumSoThuThuLaoDelta = sumExact(cums.map((c) => c.effectiveSoThuThuLaoDelta));
  const soThuChiThuLao =
    sumExact(
      allNamNayRows
        .filter((r) => r.soThangTinhThuLao > 0)
        .map((r) => r.tienDtGopY1 + r.tienDtGopY2)
    ) +
    cumSoThuThuLaoDelta +
    (tongOverrideCalc?.soThuChiThuLao ?? 0);

  // Tổng thù lao chốt theo các đợt (đã áp dụng quy tắc tự khớp <= 10đ/thẻ với D11 + điều chỉnh theo đợt/tổng)
  const thuLaoTongTheoPs = d11Reconcile.tongThuLaoChot;
  const thuLaoPhaiChi =
    thuLaoTongTheoPs +
    unit.thuLaoDieuChinh +
    cumThuLaoDelta +
    (tongOverrideCalc?.thuLaoTinhToan ?? 0);
  const thuLaoConPhaiChi = thuLaoPhaiChi - unit.thuLaoDaChi;

  // CSSKBĐ 5% (Năm trước + Năm nay theo Mẫu 2. Mau CSSKBD.xlsx, làm tròn ROUNDDOWN số tổng)
  const slNamTruocAdjDtY1 = Math.round(unit.slNamTruocDieuChinhDtY1 ?? 0);
  const slNamTruocAdjNsY1 = Math.round(unit.slNamTruocDieuChinhNsY1 ?? 0);
  const slNamTruocDtY1 = sumExact(slNamTruocRows.map((r) => r.tienDtY1Only)) + slNamTruocAdjDtY1;
  const slNamTruocNsY1 =
    roundHalfAwayFromZero(
      sumExact(
        slNamTruocRows.map((r) =>
          new Decimal(r.thangY1)
            .times(r.mucDong.donGiaNsTong)
            .times(r.input.soLuong)
            .toNumber()
        )
      ),
      0
    ) + slNamTruocAdjNsY1;
  const csskbdChuan12Thang = roundDownToZero(
    new Decimal(slNamTruocDtY1)
      .plus(slNamTruocNsY1)
      .plus(hssvDongY1)
      .plus(nsHoTroY1)
      .times(unit.tyLeCsskbd),
    0
  );

  const soThangDuDkCsskbd = unit.csskbdThang.filter(Boolean).length;
  const adjCanCuCsskbdNamTruoc =
    slNamTruocAdjDtY1 !== 0 || slNamTruocAdjNsY1 !== 0
      ? roundHalfAwayFromZero(
          new Decimal(slNamTruocAdjDtY1 + slNamTruocAdjNsY1).times(soThangDuDkCsskbd).div(12),
          0
        )
      : 0;
  const canCuCsskbdNamTruoc =
    sumExact(slNamTruocRows.map((r) => r.canCuCsskbdY1)) + adjCanCuCsskbdNamTruoc;
  const rawCsskbdNamNay = sumExact(cums.map((c) => c.effectiveCanCuCsskbdY1));
  const canCuCsskbdNamNay = tongOverrideCalc
    ? new Decimal(rawCsskbdNamNay).plus(tongOverrideCalc.canCuCsskbdY1).toNumber()
    : hasTongP && sumCumP !== 0
      ? roundHalfAwayFromZero(new Decimal(rawCsskbdNamNay).times(hssvDongY1).div(sumCumP), 0)
      : rawCsskbdNamNay;

  const csskbdHssvPhaiTrich = roundDownToZero(
    new Decimal(canCuCsskbdNamTruoc).plus(canCuCsskbdNamNay).times(unit.tyLeCsskbd),
    0
  );
  const csskbdBoSungTong =
    unit.csskbdTreEmNoiTinh +
    unit.csskbdTreEmNgoaiTinh +
    unit.csskbdKhacNoiTinh +
    unit.csskbdKhacNgoaiTinh;
  const csskbdTongPhaiTrich = csskbdHssvPhaiTrich + csskbdBoSungTong;
  const csskbdConPhaiTrich = csskbdTongPhaiTrich - unit.csskbdDaChi;

  const tongChenhLechUnc = sumExact(cums.map((c) => c.chenhLechUnc));

  // Đối chiếu C12-TS cho các tháng được yêu cầu + mọi tháng đã import số dư C12
  const monthSet = new Set<number>(checkMonths);
  const c12ImportMap = new Map<number, { soDuCuoiKy: number; soTheC12: number | null }>();
  for (const imp of unit.c12Imports) {
    monthSet.add(imp.thangKt);
    c12ImportMap.set(imp.thangKt, {
      soDuCuoiKy: imp.soDuCuoiKy,
      soTheC12: imp.soTheC12 ?? null,
    });
  }
  const c12ByMonth: Record<number, C12ReconcileResult> = {};
  for (const m of monthSet) {
    const rec = c12ImportMap.get(m);
    c12ByMonth[m] = reconcileC12AtMonth(
      unit.ky.namHienTai,
      m,
      cums,
      slNamTruocRows,
      rec?.soDuCuoiKy ?? null,
      rec?.soTheC12 ?? null
    );
  }

  return {
    ky: unit.ky,
    maDonVi: unit.maDonVi,
    maDonViMoi: unit.maDonViMoi,
    tenDonVi: unit.tenDonVi,
    chuyenQuanUsername: unit.chuyenQuanUsername,
    trangThai: unit.trangThai,
    cums,
    slNamTruocRows,
    soTheY1,
    soTheY2,
    tongSoThe,
    thucThuY1,
    thucThuY2,
    tongThucThu,
    hoanTraY1,
    hoanTraY2,
    tongHoanTra,
    hssvDongY1,
    hssvDongY2,
    sauTruHoanTra,
    hasTongOverride,
    nsHoTroY1,
    nsHoTroY2,
    nsY1Nhom35,
    nsY1Nhom55,
    nsY1Tw30,
    nsY1Tw50,
    nsY1Dp5,
    nsY2Tw30,
    nsY2Tw50,
    nsY2Dp5,
    soThuChiThuLao,
    soThuKhongChiThuLao,
    thuLaoKhungDuoi6,
    thuLaoKhung6Den11,
    thuLaoKhungTu12,
    thuLaoTongTheoPs,
    thuLaoDieuChinh: unit.thuLaoDieuChinh,
    thuLaoPhaiChi,
    thuLaoDaChi: unit.thuLaoDaChi,
    thuLaoConPhaiChi,
    tongOverrideCalc,
    slNamTruocDtY1,
    slNamTruocNsY1,
    csskbdChuan12Thang,
    soThangDuDkCsskbd,
    canCuCsskbdNamTruoc,
    canCuCsskbdNamNay,
    csskbdHssvPhaiTrich,
    csskbdTreEmNoiTinh: unit.csskbdTreEmNoiTinh,
    csskbdTreEmNgoaiTinh: unit.csskbdTreEmNgoaiTinh,
    csskbdKhacNoiTinh: unit.csskbdKhacNoiTinh,
    csskbdKhacNgoaiTinh: unit.csskbdKhacNgoaiTinh,
    csskbdBoSungTong,
    csskbdTongPhaiTrich,
    csskbdDaTrich: unit.csskbdDaChi,
    csskbdConPhaiTrich,
    csskbdGhiChu: unit.csskbdGhiChu,
    tongChenhLechUnc,
    d11Reconcile,
    c12ByMonth,
  };
}

/**
 * Kết chuyển tự động sang kỳ năm sau (Y1_new = Y2_old):
 * Lấy toàn bộ dòng phát sinh (cả NAM_NAY và SL_NAMTRUOC) có HSD kéo dài sang năm >= Y1_new,
 * giữ nguyên cấu trúc bảng phát sinh và mức đóng để phục vụ tính C12-TS & CSSKBĐ năm mới.
 */
export function carryForwardToNextPeriod(
  unit: DonViKyInput,
  nextNamHienTai: number
): PhatSinhInput[] {
  const allRows: PhatSinhInput[] = [
    ...unit.slNamTruoc,
    ...unit.cums.flatMap((c) => c.phatSinhs),
  ];

  return allRows
    .filter((row) => row.denNam >= nextNamHienTai && row.soLuong !== 0)
    .map((row) => ({
      ...row,
      id: `cf_${unit.maDonVi}_${nextNamHienTai}_${row.id}`,
      cumId: undefined,
      nguon: 'NAM_TRUOC' as const,
    }));
}

/**
 * Giải quyết đệ quy danh sách `SL năm trước` hiệu lực cho 1 đơn vị ở kỳ `kyId`:
 * - Nếu kỳ đã khóa (`locked`), không bật chế độ `carry_forward`, hoặc chưa chọn `sourceKyId`: trả về `unit.slNamTruoc` đã lưu.
 * - Nếu bật `carry_forward`: đệ quy lấy `SL năm trước` hiệu lực của kỳ nguồn, kết hợp với các đợt đối chiếu (`cums`) của kỳ nguồn
 *   và lọc toàn bộ dòng tăng/giảm (`soLuong !== 0`) có `denNam >= ky.namHienTai`.
 */
export function resolveEffectiveSlNamTruoc(
  kyId: string,
  maDonVi: string,
  kyBaoCaos: ReadonlyArray<KyBaoCao>,
  donViKys: ReadonlyArray<DonViKyInput>,
  visited: Set<string> = new Set()
): PhatSinhInput[] {
  const ky = kyBaoCaos.find((k) => k.id === kyId);
  const unit = donViKys.find((d) => d.ky.id === kyId && d.maDonVi === maDonVi);
  if (!ky || !unit) {
    return [];
  }

  if (
    ky.trangThai === 'locked' ||
    ky.slNamTruocMode !== 'carry_forward' ||
    !ky.sourceKyId
  ) {
    return unit.slNamTruoc;
  }

  if (visited.has(ky.id)) {
    return unit.slNamTruoc;
  }

  const nextVisited = new Set(visited);
  nextVisited.add(ky.id);

  const srcUnit = donViKys.find(
    (d) => d.ky.id === ky.sourceKyId && d.maDonVi === maDonVi
  );
  if (!srcUnit) {
    return [];
  }

  const srcEffectiveSlNamTruoc = resolveEffectiveSlNamTruoc(
    ky.sourceKyId,
    maDonVi,
    kyBaoCaos,
    donViKys,
    nextVisited
  );

  return carryForwardToNextPeriod(
    { ...srcUnit, slNamTruoc: srcEffectiveSlNamTruoc },
    ky.namHienTai
  );
}
