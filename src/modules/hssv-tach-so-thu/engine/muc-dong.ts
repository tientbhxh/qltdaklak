import { Decimal, roundHalfAwayFromZero } from '@core/math/decimal';
import type { MucDongConfig } from '@core/types';

export interface CreateMucDongParams {
  id: string;
  kyId: string;
  maMuc: string;
  tenMuc: string;
  luongCoSo: number;
  tyLeBhyt: number; // VD: 0.045
  tyLeDt: number; // VD: 0.65 | 0.45
  tyLeNs?: number; // VD: 0.35 | 0.55 (= 1 - tyLeDt)
  nsnnRoundingMode?: 'D03a-TS' | 'B02a-TS';
  tyLeNsTw?: number; // VD: 0.30 | 0.50 (tương thích ngược)
  tyLeNsDp?: number; // VD: 0.05 (tương thích ngược)
  appliedKyIds?: string[];
  isActive?: boolean;
}

/**
 * Tính đơn giá tại Danh mục Mức đóng:
 * - Luôn làm tròn đơn giá đối tượng đóng (`donGiaDt = ROUND(Lương CS * Tỷ lệ BHYT * Tỷ lệ ĐT, 0)`).
 * - Cách 1 (`D03a-TS`, mặc định): `donGiaTong = ROUND(Lương CS * Tỷ lệ BHYT, 0)`, `donGiaNsTong = donGiaTong - donGiaDt`.
 * - Cách 2 (`B02a-TS`): `donGiaNsTong = donGiaDt / Tỷ lệ ĐT * Tỷ lệ NSNN` (giữ nguyên số thực không làm tròn ở từng dòng, chỉ làm tròn số tổng đơn vị).
 */
export function computeMucDongUnitPrices(params: CreateMucDongParams): MucDongConfig {
  const basePremium = new Decimal(params.luongCoSo).times(params.tyLeBhyt);
  const donGiaDt = roundHalfAwayFromZero(basePremium.times(params.tyLeDt), 0);
  const nsnnRoundingMode = params.nsnnRoundingMode ?? 'D03a-TS';
  const tyLeNs =
    params.tyLeNs ??
    new Decimal(params.tyLeNsTw ?? 0).plus(params.tyLeNsDp ?? 0).toNumber();
  const hasTwDpSplit = params.tyLeNsTw !== undefined || params.tyLeNsDp !== undefined;

  let donGiaNsTong: number;
  let donGiaTong: number;
  let donGiaNsTw: number;
  let donGiaNsDp: number;

  if (nsnnRoundingMode === 'B02a-TS') {
    donGiaNsTong =
      params.tyLeDt > 0
        ? new Decimal(donGiaDt).div(params.tyLeDt).times(tyLeNs).toNumber()
        : 0;
    donGiaTong = new Decimal(donGiaDt).plus(donGiaNsTong).toNumber();
    if (hasTwDpSplit && tyLeNs > 0) {
      donGiaNsTw = new Decimal(donGiaNsTong)
        .times(params.tyLeNsTw ?? 0)
        .div(tyLeNs)
        .toNumber();
      donGiaNsDp = new Decimal(donGiaNsTong).minus(donGiaNsTw).toNumber();
    } else {
      donGiaNsTw = donGiaNsTong;
      donGiaNsDp = 0;
    }
  } else {
    donGiaTong = roundHalfAwayFromZero(basePremium, 0);
    donGiaNsTong = donGiaTong - donGiaDt;
    if (hasTwDpSplit) {
      donGiaNsTw = roundHalfAwayFromZero(basePremium.times(params.tyLeNsTw ?? 0), 0);
      donGiaNsDp = roundHalfAwayFromZero(basePremium.times(params.tyLeNsDp ?? 0), 0);
      // Nếu tổng TW + ĐP làm tròn khác với (Tổng - ĐT) thì ưu tiên giữ nguyên bất biến D03a-TS nếu chỉ dùng tỷ lệ NSNN tổng
      if (donGiaNsTw + donGiaNsDp !== donGiaNsTong && params.tyLeNs !== undefined) {
        donGiaNsTw = donGiaNsTong;
        donGiaNsDp = 0;
      }
    } else {
      donGiaNsTw = donGiaNsTong;
      donGiaNsDp = 0;
    }
  }

  const normalizedKyIds = params.appliedKyIds?.length
    ? Array.from(new Set(params.appliedKyIds.filter(Boolean)))
    : undefined;

  return {
    id: params.id,
    kyId: params.kyId,
    maMuc: params.maMuc,
    tenMuc: params.tenMuc,
    luongCoSo: params.luongCoSo,
    tyLeBhyt: params.tyLeBhyt,
    tyLeDt: params.tyLeDt,
    tyLeNs,
    nsnnRoundingMode,
    tyLeNsTw: params.tyLeNsTw ?? tyLeNs,
    tyLeNsDp: params.tyLeNsDp ?? 0,
    donGiaDt,
    donGiaNsTw,
    donGiaNsDp,
    donGiaNsTong,
    donGiaTong,
    ...(normalizedKyIds ? { appliedKyIds: normalizedKyIds } : {}),
    isActive: params.isActive ?? true,
  };
}

/**
 * Tách danh mục Mức đóng thành 2 nhóm theo Kỳ báo cáo `kyId` (Hướng 1):
 * - `preferred`: các mức đã được gắn với kỳ `kyId` (đưa lên đầu danh sách)
 * - `others`: các mức đóng còn lại
 */
export function partitionMucDongsByKy(
  mucDongs: ReadonlyArray<MucDongConfig>,
  kyId?: string
): {
  preferred: MucDongConfig[];
  others: MucDongConfig[];
  ordered: MucDongConfig[];
} {
  if (!kyId) {
    return { preferred: [], others: [...mucDongs], ordered: [...mucDongs] };
  }
  const preferred: MucDongConfig[] = [];
  const others: MucDongConfig[] = [];
  for (const m of mucDongs) {
    if (m.appliedKyIds?.includes(kyId)) {
      preferred.push(m);
    } else {
      others.push(m);
    }
  }
  return {
    preferred,
    others,
    ordered: [...preferred, ...others],
  };
}
