import type {
  KyBaoCao,
  MucDongConfig,
  PhatSinhTypeConfig,
  ThuLaoRuleConfig,
  UncTypeConfig,
  WorkflowStatus,
} from '@core/types';

export type LoaiUnc = string;

export type LoaiPhatSinh = string;

export type NguonPhatSinh = 'NAM_NAY' | 'NAM_TRUOC';

export type LyDoKhongChiThuLao = string;

export type NguyenNhanOnlyD11 = string;

export interface AdjustmentInput {
  /** Loại phát sinh của dòng điều chỉnh (quyết định tính thù lao, CSSKBĐ, hoàn trả như dòng phát sinh thường) */
  loaiPs?: LoaiPhatSinh;
  mucDongId: string;
  soTheY1: number;
  soTheY2: number;
  tienDtY1: number;
  tienDtY2: number;
  soThangThuLao: number;
  tinhThuLao: boolean;
  trichCsskbd: boolean;
  reasonId?: string;
  reasonLabel: string;
  reasonDetail?: string;
}

export interface AdjustmentCalcResult {
  input: AdjustmentInput;
  tienNsTwY1: number;
  tienNsDpY1: number;
  tienNsY1: number;
  tienNsTwY2: number;
  tienNsDpY2: number;
  tienNsY2: number;
  tyLeThuLao: number;
  soThuChiThuLao: number;
  thuLaoTinhToan: number;
  canCuCsskbdY1: number;
  /** Có tính thù lao thực tế sau khi áp dụng loại phát sinh (hoặc cờ cũ nếu chưa chọn loại) */
  tinhThuLaoApplied: boolean;
  /** Có trích CSSKBĐ thực tế */
  trichCsskbdApplied: boolean;
  /** Loại phát sinh được cấu hình là Giảm hoàn trả -> số tiền đưa vào cột Hoàn trả */
  isGiamHoanTra: boolean;
}

export interface UncInput {
  id: string;
  soUnc?: string;
  soTienUnc: number;
  ngayUnc: string; // YYYY-MM-DD
  loaiUnc: LoaiUnc;
  ghiChu?: string;
}

export interface PhatSinhInput {
  id: string;
  cumId?: string;
  nguon: NguonPhatSinh;
  thangPs: number; // 1..12
  namPs: number;
  dotPs: number;
  loaiPs: LoaiPhatSinh;
  mucDongId: string;
  soLuong: number;
  tuThang: number;
  tuNam: number;
  denThang: number;
  denNam: number;
  khongChiThuLao?: boolean;
  lyDoKhongChi?: LyDoKhongChiThuLao;
  chiTietKhongChi?: string;
  /** ID quy định thù lao gốc (tham chiếu ThuLaoRuleConfig) để tính thu hồi cho Giảm hoàn trả */
  thuLaoGocRuleId?: string;
  lyDoChenhLech?: string;
  ghiChu?: string;
}

export interface CumDoiChieuInput {
  id: string;
  stt: number;
  tenCum?: string;
  uncs: UncInput[];
  phatSinhs: PhatSinhInput[];
  isOverride?: boolean;
  overrideP?: number | null; // Điều chỉnh tiền ĐT HSD <= Y1
  overrideQ?: number | null; // Điều chỉnh tiền ĐT HSD >= Y2
  overrideReason?: string;
  overrideDetail?: AdjustmentInput;
  chenhLechReasonId?: string;
  chenhLechReason?: string;
  chenhLechDetail?: string;
  ghiChu?: string;
}

export interface D11RecordInput {
  id: string;
  maDonVi: string;
  dotGoc: string; // VD: "2025.01.000028"
  namPs: number;
  thangPs: number;
  dotPs: number;
  thuLaoD11: number;
  nguyenNhanOnlyD11?: NguyenNhanOnlyD11;
  thuyetMinh?: string;
}

export interface D11GiaiTrinhPsInput {
  namPs: number;
  thangPs: number;
  dotPs: number;
  nguyenNhan: string;
  thuyetMinh?: string;
}

export interface C12ImportInput {
  thangKt: number; // 1..12
  soTheC12?: number | null;
  soDuCuoiKy: number;
}

export interface DonViKyInput {
  ky: KyBaoCao;
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuanUsername?: string;
  csskbdThang: boolean[]; // 12 tháng [T1..T12]
  tyLeCsskbd: number; // Mặc định 0.05
  csskbdTreEmNoiTinh: number;
  csskbdTreEmNgoaiTinh: number;
  csskbdKhacNoiTinh: number;
  csskbdKhacNgoaiTinh: number;
  csskbdGhiChu?: string;
  csskbdDaChi: number;
  thuLaoDaChi: number;
  thuLaoDieuChinh: number;
  thuLaoDieuChinhLyDo?: string;
  overrideTongP?: number | null;
  overrideTongQ?: number | null;
  overrideTongReason?: string;
  overrideTongDetail?: AdjustmentInput;
  trangThai: WorkflowStatus;
  cums: CumDoiChieuInput[];
  slNamTruoc: PhatSinhInput[]; // Cùng cấu trúc bảng phát sinh
  /** Điều chỉnh (+/-) Số thu HSSV năm Y0 thu cho HSD năm Y1 (chỉ Admin nhập khi chốt năm trước bị lệch) */
  slNamTruocDieuChinhDtY1?: number;
  /** Điều chỉnh (+/-) NSNN hỗ trợ năm Y0 thu cho HSD năm Y1 */
  slNamTruocDieuChinhNsY1?: number;
  /** Lý do điều chỉnh số liệu năm trước (Y0 -> Y1) */
  slNamTruocDieuChinhLyDo?: string;
  d11Records: D11RecordInput[];
  d11GiaiTrinhPs?: D11GiaiTrinhPsInput[];
  d11ChiTheoD11Keys?: string[];
  c12Imports: C12ImportInput[];
}

export interface PhatSinhCalcResult {
  id: string;
  input: PhatSinhInput;
  mucDong: MucDongConfig;
  startIdx: number;
  endIdx: number;
  tongSoThang: number;

  // Tách số tháng theo từng năm dương lịch
  thangTruocY1: number; // < Y1
  thangY1: number; // == Y1
  thangY2: number; // == Y2
  thangSauY2: number; // > Y2

  // Gộp hiển thị 2 cột báo cáo (<= Y1 vào Y1, >= Y2 vào Y2)
  thangGopY1: number;
  thangGopY2: number;
  hasOutOfRangeYears: boolean; // true nếu có tháng < Y1 hoặc > Y2

  // Số thẻ
  soTheY1: number; // nếu tuNam <= Y1
  soTheY2: number; // nếu denNam >= Y2

  // Tiền HSSV đóng (tách chính xác từng năm & gộp 2 cột)
  tienDtTruocY1: number;
  tienDtY1Only: number;
  tienDtY2Only: number;
  tienDtSauY2: number;
  tienDtGopY1: number; // Cột P
  tienDtGopY2: number; // Cột Q

  // Tiền NSNN hỗ trợ (tách TW & ĐP)
  tienNsTwGopY1: number;
  tienNsDpGopY1: number;
  tienNsTongGopY1: number; // Cột R
  tienNsTwGopY2: number;
  tienNsDpGopY2: number;
  tienNsTongGopY2: number; // Cột S

  // Thù lao
  soThangTinhThuLao: number;
  tyLeThuLao: number;
  thuLao1The: number; // Đã ROUND(..., 0) trên 1 thẻ
  thuLaoTinhToan: number; // = thuLao1The * soLuong
  khauTruGiamHoanTra: boolean;
  /** ID quy định thù lao thực tế đã áp dụng để tính thuLaoTinhToan */
  thuLaoRuleIdApplied?: string;
  /** True nếu là dòng Giảm hoàn trả ở giai đoạn có thu hồi nhưng chưa gắn mức thù lao gốc */
  isMissingThuLaoGoc?: boolean;

  // CSSKBĐ năm Y1 (chỉ tính các tháng rơi trong đúng năm Y1)
  soThangDuDkCsskbd: number;
  canCuCsskbdY1: number;
  canCuCsskbdGoc: number;

  // Cảnh báo nghiệp vụ mềm
  warnings: string[];
}

export interface CumCalcResult {
  id: string;
  stt: number;
  tenCum?: string;
  uncs: UncInput[];
  tongTienUnc: number;
  minUncMonthIdx: number | null; // Tháng nhỏ nhất trong các UNC của cụm (dùng cho ĐK 2 của C12-TS)
  rows: PhatSinhCalcResult[];
  // Tổng trước override
  rawP: number;
  rawQ: number;
  // Tổng sau override cấp cụm
  isOverride: boolean;
  effectiveP: number;
  effectiveQ: number;
  effectiveNsY1: number;
  effectiveNsY2: number;
  effectiveCanCuCsskbdY1: number;
  overrideReason?: string;
  overrideCalc?: AdjustmentCalcResult;
  effectiveThuLaoDelta: number;
  effectiveSoThuThuLaoDelta: number;
  effectiveTheY1Delta: number;
  effectiveTheY2Delta: number;
  chenhLechUnc: number; // tongTienUnc - effectiveP - effectiveQ
  warnings: string[];
}

export type D11MatchStatus =
  | 'matched_exact'
  | 'matched_within_tolerance' // |lệch| <= 10đ * |số thẻ| -> tự động lấy số D11
  | 'mismatch_over_threshold'
  | 'only_on_ps'
  | 'only_on_d11';

export interface D11BatchReconcileItem {
  dotKey: string; // `${namPs}.${thangPs}.${dotPs}`
  namPs: number;
  thangPs: number;
  dotPs: number;
  dotGocD11?: string;
  soTheDot: number;
  thuLaoTinhToan: number;
  thuLaoD11: number;
  thuLaoChot: number; // Nếu within_tolerance thì tự động = thuLaoD11
  chenhLech: number; // thuLaoTinhToan - thuLaoD11
  nguongDungSai: number; // 10 * |soTheDot|
  status: D11MatchStatus;
  chiTheoD11: boolean; // false = chi theo phát sinh (mặc định), true = chi theo D11a-TS
  autoAdjustedToD11: boolean;
  nguyenNhan?: string;
  thuyetMinh?: string;
  requiresExplanation: boolean;
}

export interface D11ReconcileSummary {
  items: D11BatchReconcileItem[];
  tongThuLaoTinhToan: number;
  tongThuLaoD11: number;
  tongThuLaoChot: number;
  countAutoAdjusted: number;
  countMismatchOverThreshold: number;
  countOnlyOnPs: number;
  countOnlyOnD11: number;
  missingExplanationsCount: number;
}

export interface C12ReconcileRowDetail {
  id: string;
  nguon: NguonPhatSinh;
  namPs: number;
  thangPs: number;
  dotPs: number;
  matchedBy: 'ps_month' | 'unc_month';
  soLuong: number;
  startIdx: number;
  endIdx: number;
  soTheConHsd: number;
  thangConLaiSauKt: number;
  tienConLai: number;
}

export interface C12ReconcileResult {
  thangKt: number;
  checkMonthIdx: number;
  soTheConHsd: number;
  c12SoThe: number | null;
  chenhLechThe: number | null;
  tongTienConLai: number;
  c12SoDuCuoiKy: number | null;
  chenhLech: number | null;
  datYeuCau: boolean | null; // true nếu chenhLech === 0 và (c12SoThe === null hoặc chenhLechThe === 0)
  details: C12ReconcileRowDetail[];
}

export interface ThuLaoBracketStats {
  soThe: number;
  tienThucThu: number;
  thuLaoTinhToan: number;
}

export interface UnitSummaryResult {
  ky: KyBaoCao;
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  chuyenQuanUsername?: string;
  trangThai: WorkflowStatus;
  cums: CumCalcResult[];
  slNamTruocRows: PhatSinhCalcResult[];

  // Số liệu tổng hợp Tách số thu (khớp BANGTACH)
  soTheY1: number;
  soTheY2: number;
  tongSoThe: number;

  thucThuY1: number; // Đã bao gồm cộng hoàn trả (O4)
  thucThuY2: number; // (P4)
  tongThucThu: number; // (N4)

  hoanTraY1: number; // Số dương biểu diễn số tiền hoàn trả (R4)
  hoanTraY2: number; // (S4)
  tongHoanTra: number; // (Q4)

  // Sau trừ hoàn trả (bằng P + Q hiệu dụng, đã tính Override cấp cụm & cấp tổng)
  hssvDongY1: number; // (U4)
  hssvDongY2: number; // (V4)
  sauTruHoanTra: number; // (T4)
  hasTongOverride: boolean;

  nsHoTroY1: number; // (W4)
  nsHoTroY2: number; // (X4)
  nsY1Nhom35: number;
  nsY1Nhom55: number;
  nsY1Tw30: number;
  nsY1Tw50: number;
  nsY1Dp5: number;
  nsY2Tw30: number;
  nsY2Tw50: number;
  nsY2Dp5: number;

  // Thù lao
  soThuChiThuLao: number;
  soThuKhongChiThuLao: number;
  thuLaoKhungDuoi6: ThuLaoBracketStats;
  thuLaoKhung6Den11: ThuLaoBracketStats;
  thuLaoKhungTu12: ThuLaoBracketStats;
  thuLaoTongTheoPs: number; // Đã tính tự khớp <= 10đ/thẻ với D11
  thuLaoDieuChinh: number;
  thuLaoPhaiChi: number;
  thuLaoDaChi: number;
  thuLaoConPhaiChi: number;
  tongOverrideCalc?: AdjustmentCalcResult;

  // CSSKBĐ 5% (theo Mẫu 2. Mau CSSKBD.xlsx)
  slNamTruocDtY1: number; // Cột 1
  slNamTruocNsY1: number; // Cột 2
  csskbdChuan12Thang: number; // Cột 7 = ROUNDDOWN((1+2+3+4)*5%, 0)
  soThangDuDkCsskbd: number; // Cột 7a
  canCuCsskbdNamTruoc: number;
  canCuCsskbdNamNay: number;
  csskbdHssvPhaiTrich: number; // Cột 7c
  csskbdTreEmNoiTinh: number; // Cột 8
  csskbdTreEmNgoaiTinh: number; // Cột 9
  csskbdKhacNoiTinh: number; // Cột 10
  csskbdKhacNgoaiTinh: number; // Cột 11
  csskbdBoSungTong: number; // Tổng 4 cột bổ sung (8+9+10+11)
  csskbdTongPhaiTrich: number; // Cột 12
  csskbdDaTrich: number; // Cột 13
  csskbdConPhaiTrich: number; // Cột 14
  csskbdGhiChu?: string; // Cột 15

  // Đối chiếu UNC, D11, C12
  tongChenhLechUnc: number;
  d11Reconcile: D11ReconcileSummary;
  c12ByMonth: Record<number, C12ReconcileResult>;
}

export interface EngineContext {
  mucDongMap: ReadonlyMap<string, MucDongConfig>;
  thuLaoRules: ReadonlyArray<ThuLaoRuleConfig>;
  uncTypes?: ReadonlyArray<UncTypeConfig>;
  phatSinhTypes?: ReadonlyArray<PhatSinhTypeConfig>;
  defaultEffectiveDate?: string; // Dùng nếu dòng không có ngày UNC (VD ngày đầu kỳ Y1-01-01)
}
