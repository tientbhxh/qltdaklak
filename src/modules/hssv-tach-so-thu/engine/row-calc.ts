import { Decimal, roundHalfAwayFromZero } from '@core/math/decimal';
import {
  countEligibleMonthsInYear,
  intervalLength,
  monthsAfterYear,
  monthsBeforeYear,
  monthsInYear,
  toMonthIndex,
} from '@core/math/month-index';
import type { KyBaoCao, MucDongConfig, PhatSinhTypeConfig, ThuLaoRuleConfig } from '@core/types';
import type { PhatSinhCalcResult, PhatSinhInput } from '../types';

export interface RowCalcOptions {
  ky: KyBaoCao;
  mucDong: MucDongConfig;
  csskbdThang: ReadonlyArray<boolean>;
  thuLaoRules: ReadonlyArray<ThuLaoRuleConfig>;
  phatSinhTypes?: ReadonlyArray<PhatSinhTypeConfig>;
  effectiveDate: string; // YYYY-MM-DD (ưu tiên ngày UNC sớm nhất của cụm, nếu không có thì mặc định ngày đầu kỳ)
}

const YEAR_MONTH_RE = /^\d{4}-(0[1-9]|1[0-2])$/;

function toYearMonth(dateOrYm: string): string {
  const s = dateOrYm.trim();
  const ymMatch = /^(\d{4})-(\d{1,2})/.exec(s);
  if (ymMatch) {
    return `${ymMatch[1]}-${ymMatch[2]!.padStart(2, '0')}`;
  }
  const vnMatch = /^(\d{1,2})\/(\d{4})$/.exec(s);
  if (vnMatch) {
    return `${vnMatch[2]}-${vnMatch[1]!.padStart(2, '0')}`;
  }
  return s;
}

function formatYmVn(ym: string): string {
  const m = /^(\d{4})-(\d{2})$/.exec(ym);
  return m ? `${m[2]}/${m[1]}` : ym;
}

/**
 * Kiểm tra khoảng thời gian hiệu lực [hieuLucTu, hieuLucDen] của nhóm quy định thù lao:
 * 1) Bắt buộc phải có `hieuLucTu` hợp lệ (không bỏ trống).
 * 2) Nếu có `hieuLucDen`, phải >= `hieuLucTu`.
 * 3) Không được chồng lấn lên bất kỳ nhóm quy định nào khác (kể cả quy định cũ đang để Hiện tại / null),
 *    bắt buộc Admin sửa `Hiệu lực đến` của quy định trước đó trước khi thêm/lưu quy định mới.
 */
export function validateThuLaoGroupEffectiveRange(params: {
  groupId: string;
  hieuLucTu: string;
  hieuLucDen: string | null;
  existingRules: ReadonlyArray<ThuLaoRuleConfig>;
}): { ok: boolean; error?: string } {
  const fromYm = toYearMonth(params.hieuLucTu);
  if (!fromYm || !YEAR_MONTH_RE.test(fromYm)) {
    return {
      ok: false,
      error: 'Hiệu lực từ tháng không được bỏ trống và phải đúng định dạng tháng/năm (vd: 10/2026).',
    };
  }

  let toYm: string | null = null;
  if (params.hieuLucDen && params.hieuLucDen.trim()) {
    toYm = toYearMonth(params.hieuLucDen);
    if (!YEAR_MONTH_RE.test(toYm)) {
      return {
        ok: false,
        error: 'Hiệu lực đến phải để trống (Hiện tại) hoặc đúng dạng tháng/năm (vd: 09/2026).',
      };
    }
    if (toYm < fromYm) {
      return {
        ok: false,
        error: 'Hiệu lực đến không được nhỏ hơn Hiệu lực từ.',
      };
    }
  }

  const otherGroups = new Map<
    string,
    { tenQuyDinh: string; fromYm: string; toYm: string | null }
  >();
  for (const r of params.existingRules) {
    const gid = r.groupId ?? r.tenQuyDinh;
    if (gid === params.groupId || otherGroups.has(gid)) continue;
    const otherFrom = toYearMonth(r.hieuLucTu);
    if (!YEAR_MONTH_RE.test(otherFrom)) continue;
    const otherToRaw = r.hieuLucDen ? toYearMonth(r.hieuLucDen) : null;
    const otherTo = otherToRaw && YEAR_MONTH_RE.test(otherToRaw) ? otherToRaw : null;
    otherGroups.set(gid, {
      tenQuyDinh: r.tenQuyDinh,
      fromYm: otherFrom,
      toYm: otherTo,
    });
  }

  for (const other of otherGroups.values()) {
    const overlaps =
      (toYm === null || toYm >= other.fromYm) &&
      (other.toYm === null || other.toYm >= fromYm);
    if (overlaps) {
      if (other.toYm === null) {
        return {
          ok: false,
          error: `Khoảng hiệu lực bị chồng lấn với "${other.tenQuyDinh}" (đang áp dụng từ ${formatYmVn(
            other.fromYm
          )} đến Hiện tại). Bắt buộc phải sửa lại "Hiệu lực đến" của quy định trước đó trước khi thêm/lưu quy định mới.`,
        };
      }
      return {
        ok: false,
        error: `Khoảng hiệu lực bị chồng lấn với "${other.tenQuyDinh}" (${formatYmVn(
          other.fromYm
        )} – ${formatYmVn(other.toYm)}). Vui lòng điều chỉnh khoảng thời gian hiệu lực không trùng lặp.`,
      };
    }
  }

  return { ok: true };
}

/**
 * Tìm quy tắc thù lao áp dụng cho tháng/năm `effectiveDate` và `soThang`.
 */
export function resolveThuLaoRule(
  rules: ReadonlyArray<ThuLaoRuleConfig>,
  effectiveDate: string,
  soThang: number
): ThuLaoRuleConfig | undefined {
  const ym = toYearMonth(effectiveDate);
  return rules.find((r) => {
    const fromYm = toYearMonth(r.hieuLucTu);
    const toYm = r.hieuLucDen ? toYearMonth(r.hieuLucDen) : null;
    const dateOk = ym >= fromYm && (toYm === null || ym <= toYm);
    if (!dateOk) return false;
    const minOk = soThang >= r.tuThang;
    const maxOk = r.denThang === null || soThang <= r.denThang;
    return minOk && maxOk;
  });
}

export function formatThuLaoPercent(tyLe: number): string {
  return `${String(Number((tyLe * 100).toFixed(4))).replace('.', ',')}%`;
}

export function formatThuLaoRuleOptionLabel(rule: ThuLaoRuleConfig): string {
  const pct = formatThuLaoPercent(rule.tyLe);
  const rangeText =
    rule.denThang === null
      ? rule.tuThang <= 1
        ? 'mọi kỳ hạn'
        : `từ ${rule.tuThang} tháng trở lên`
      : `${rule.tuThang}–${rule.denThang} tháng`;
  return `${rule.tenQuyDinh} • ${rangeText} (${pct})`;
}

export function formatThuLaoRuleShortBadge(rule: ThuLaoRuleConfig): string {
  const pct = formatThuLaoPercent(rule.tyLe);
  const shortName = rule.tenQuyDinh
    .replace(/\/.*$/, '')
    .replace(/quyết\s+định\s+/i, 'QĐ ')
    .trim();
  return `${pct} • ${shortName || rule.tenQuyDinh}`;
}

export function isPhatSinhGiamHoanTra(
  loaiPs: string,
  phatSinhTypes?: ReadonlyArray<PhatSinhTypeConfig>
): boolean {
  const psTypeConfig = phatSinhTypes?.find((t) => t.tenLoai === loaiPs);
  if (psTypeConfig) return Boolean(psTypeConfig.isGiamHoanTra);
  return loaiPs === 'Giảm hoàn trả';
}

/**
 * Kiểm tra tại tháng/năm `effectiveDate`, loại `Giảm hoàn trả` có phải thu hồi thù lao không.
 */
export function isGiamHoanTraDeducted(
  rules: ReadonlyArray<ThuLaoRuleConfig>,
  effectiveDate: string
): boolean {
  const ym = toYearMonth(effectiveDate);
  return rules.some((r) => {
    const fromYm = toYearMonth(r.hieuLucTu);
    const toYm = r.hieuLucDen ? toYearMonth(r.hieuLucDen) : null;
    return ym >= fromYm && (toYm === null || ym <= toYm) && r.khauTruGiamHoanTra;
  });
}

/**
 * Tính toán toàn bộ các cột dẫn xuất cho 1 dòng phát sinh (NAM_NAY hoặc NAM_TRUOC)
 * theo đúng thuật toán Chỉ số tháng [S, E] và các quy tắc đã chốt ở Phần 1-4.
 */
export function calculatePhatSinhRow(
  input: PhatSinhInput,
  options: RowCalcOptions
): PhatSinhCalcResult {
  const { ky, mucDong, csskbdThang, thuLaoRules, phatSinhTypes, effectiveDate } = options;
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;

  const startIdx = toMonthIndex(input.tuNam, input.tuThang);
  const endIdx = toMonthIndex(input.denNam, input.denThang);
  if (endIdx < startIdx) {
    throw new Error(
      `Khoảng HSD không hợp lệ trên dòng ${input.id}: ${input.tuThang}/${input.tuNam} -> ${input.denThang}/${input.denNam}`
    );
  }

  const tongSoThang = intervalLength(startIdx, endIdx);
  const thangTruocY1 = monthsBeforeYear(startIdx, endIdx, y1);
  const thangY1 = monthsInYear(startIdx, endIdx, y1);
  const thangY2 = monthsInYear(startIdx, endIdx, y2);
  const thangSauY2 = monthsAfterYear(startIdx, endIdx, y2);

  // Bất biến: tổng tháng tách theo năm phải bằng chính xác tổng số tháng của đoạn [S, E]
  if (thangTruocY1 + thangY1 + thangY2 + thangSauY2 !== tongSoThang) {
    throw new Error(`Bất biến tách tháng bị vi phạm tại dòng ${input.id}`);
  }

  // Gộp hiển thị 2 cột báo cáo (<= Y1 vào Y1, >= Y2 vào Y2)
  const thangGopY1 = thangTruocY1 + thangY1;
  const thangGopY2 = thangY2 + thangSauY2;
  const hasOutOfRangeYears = thangTruocY1 > 0 || thangSauY2 > 0;

  // Số thẻ có HSD trong Y1 (tuNam <= Y1) hoặc Y2 (denNam >= Y2)
  const soTheY1 = input.tuNam <= y1 ? input.soLuong : 0;
  const soTheY2 = input.denNam >= y2 ? input.soLuong : 0;

  // Tiền HSSV đóng (đã làm tròn đơn giá tại danh mục trước nên nhân số nguyên tuyệt đối chính xác)
  const calcDt = (months: number) =>
    new Decimal(months).times(mucDong.donGiaDt).times(input.soLuong).toNumber();

  const tienDtTruocY1 = calcDt(thangTruocY1);
  const tienDtY1Only = calcDt(thangY1);
  const tienDtY2Only = calcDt(thangY2);
  const tienDtSauY2 = calcDt(thangSauY2);
  const tienDtGopY1 = tienDtTruocY1 + tienDtY1Only; // Cột P
  const tienDtGopY2 = tienDtY2Only + tienDtSauY2; // Cột Q

  // Tiền NSNN hỗ trợ (theo donGiaNsTong: D03a-TS luôn nguyên, B02a-TS giữ số thực chưa làm tròn ở dòng)
  const tienNsTwGopY1 = new Decimal(thangGopY1)
    .times(mucDong.donGiaNsTw)
    .times(input.soLuong)
    .toNumber();
  const tienNsDpGopY1 = new Decimal(thangGopY1)
    .times(mucDong.donGiaNsDp)
    .times(input.soLuong)
    .toNumber();
  const tienNsTongGopY1 = new Decimal(thangGopY1)
    .times(mucDong.donGiaNsTong)
    .times(input.soLuong)
    .toNumber(); // Cột R

  const tienNsTwGopY2 = new Decimal(thangGopY2)
    .times(mucDong.donGiaNsTw)
    .times(input.soLuong)
    .toNumber();
  const tienNsDpGopY2 = new Decimal(thangGopY2)
    .times(mucDong.donGiaNsDp)
    .times(input.soLuong)
    .toNumber();
  const tienNsTongGopY2 = new Decimal(thangGopY2)
    .times(mucDong.donGiaNsTong)
    .times(input.soLuong)
    .toNumber(); // Cột S

  // Logic Thù lao: căn cứ trực tiếp vào Tháng/Năm của dòng phát sinh (fallback effectiveDate)
  const rowEffectiveYm =
    input.namPs > 0 && input.thangPs >= 1 && input.thangPs <= 12
      ? `${input.namPs}-${String(input.thangPs).padStart(2, '0')}`
      : effectiveDate;
  const psTypeConfig = phatSinhTypes?.find((t) => t.tenLoai === input.loaiPs);
  const isGiamHoanTraRow = isPhatSinhGiamHoanTra(input.loaiPs, phatSinhTypes);
  const khauTruGiamHoanTra = isGiamHoanTraDeducted(thuLaoRules, rowEffectiveYm);
  const eligibleTypeForThuLao = psTypeConfig
    ? psTypeConfig.tinhThuLao && (!psTypeConfig.isGiamHoanTra || khauTruGiamHoanTra)
    : input.loaiPs === 'Tăng cấp thẻ' ||
      input.loaiPs === 'DC (có chi thù lao)' ||
      (input.loaiPs === 'Giảm hoàn trả' && khauTruGiamHoanTra);

  const shouldCalcThuLao =
    input.nguon === 'NAM_NAY' &&
    !input.khongChiThuLao &&
    eligibleTypeForThuLao &&
    input.soLuong !== 0;

  let soThangTinhThuLao = 0;
  let tyLeThuLao = 0;
  let thuLao1The = 0;
  let thuLaoTinhToan = 0;
  let thuLaoRuleIdApplied: string | undefined;

  if (shouldCalcThuLao) {
    soThangTinhThuLao = tongSoThang;
    const rule =
      isGiamHoanTraRow && khauTruGiamHoanTra && input.thuLaoGocRuleId
        ? thuLaoRules.find((r) => r.id === input.thuLaoGocRuleId) ??
          resolveThuLaoRule(thuLaoRules, rowEffectiveYm, soThangTinhThuLao)
        : resolveThuLaoRule(thuLaoRules, rowEffectiveYm, soThangTinhThuLao);
    if (rule) {
      thuLaoRuleIdApplied = rule.id;
      tyLeThuLao = rule.tyLe;
      // Quy tắc 2.3: Làm tròn ROUND trên tiền thù lao của 1 thẻ trước, sau đó nhân số thẻ
      const rawOneCard = new Decimal(mucDong.donGiaDt)
        .times(soThangTinhThuLao)
        .times(tyLeThuLao);
      thuLao1The = roundHalfAwayFromZero(rawOneCard, 0);
      thuLaoTinhToan = new Decimal(thuLao1The).times(input.soLuong).toNumber();
    }
  }
  const isMissingThuLaoGoc =
    shouldCalcThuLao && isGiamHoanTraRow && khauTruGiamHoanTra && !input.thuLaoGocRuleId;

  // Logic CSSKBĐ năm Y1 (Mục 3.1):
  // Chỉ tính số thu tương ứng với HSD các tháng rơi trong đúng năm Y1 (không tính < Y1)
  // Và theo cờ trichCsskbd của loại phát sinh (nếu có cấu hình)
  const eligibleForCsskbd = psTypeConfig ? psTypeConfig.trichCsskbd : true;
  const soThangDuDkCsskbd = eligibleForCsskbd
    ? countEligibleMonthsInYear(startIdx, endIdx, y1, csskbdThang)
    : 0;
  const canCuCsskbdGoc = eligibleForCsskbd
    ? new Decimal(thangY1).times(mucDong.donGiaTong).times(input.soLuong).toNumber()
    : 0;
  const canCuCsskbdY1 = eligibleForCsskbd
    ? new Decimal(soThangDuDkCsskbd).times(mucDong.donGiaTong).times(input.soLuong).toNumber()
    : 0;

  // Cảnh báo mềm các trường hợp ngoại lệ nghiệp vụ
  const warnings: string[] = [];
  if (input.loaiPs === 'Tăng cấp thẻ' && input.soLuong < 0) {
    warnings.push('Ngoại lệ: Tăng cấp thẻ có số lượng âm (xử lý sai sót nghiệp vụ).');
  }
  if (input.loaiPs === 'Giảm hoàn trả' && input.soLuong > 0) {
    warnings.push('Cảnh báo: Giảm hoàn trả thông thường phải có số lượng âm.');
  }
  if (input.loaiPs === 'Giảm (trả thừa)' && input.soLuong > 0) {
    warnings.push('Cảnh báo: Giảm (trả thừa) thông thường phải có số lượng âm.');
  }
  if (hasOutOfRangeYears) {
    warnings.push(
      `HSD vắt ngoài khung ${y1}-${y2} (<${y1}: ${thangTruocY1}t, >${y2}: ${thangSauY2}t).`
    );
  }

  return {
    id: input.id,
    input,
    mucDong,
    startIdx,
    endIdx,
    tongSoThang,
    thangTruocY1,
    thangY1,
    thangY2,
    thangSauY2,
    thangGopY1,
    thangGopY2,
    hasOutOfRangeYears,
    soTheY1,
    soTheY2,
    tienDtTruocY1,
    tienDtY1Only,
    tienDtY2Only,
    tienDtSauY2,
    tienDtGopY1,
    tienDtGopY2,
    tienNsTwGopY1,
    tienNsDpGopY1,
    tienNsTongGopY1,
    tienNsTwGopY2,
    tienNsDpGopY2,
    tienNsTongGopY2,
    soThangTinhThuLao,
    tyLeThuLao,
    thuLao1The,
    thuLaoTinhToan,
    khauTruGiamHoanTra,
    thuLaoRuleIdApplied,
    isMissingThuLaoGoc,
    soThangDuDkCsskbd,
    canCuCsskbdY1,
    canCuCsskbdGoc,
    warnings,
  };
}
