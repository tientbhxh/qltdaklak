import type {
  CsskbdConfig,
  DonVi,
  KyBaoCao,
  MucDongConfig,
  PhanCong,
  PhatSinhTypeConfig,
  ReasonItemConfig,
  SystemSettings,
  ThuLaoRuleConfig,
  UncTypeConfig,
  UserProfile,
} from '@core/types';
import { computeMucDongUnitPrices } from '../engine/muc-dong';
import type { DonViKyInput } from '../types';

export interface LocalAccountRecord {
  profile: UserProfile;
  password: string;
}

export interface PersistedAppState {
  version: number;
  settings: SystemSettings;
  accounts: LocalAccountRecord[];
  kyBaoCaos: KyBaoCao[];
  activeKyId: string;
  donVis: DonVi[];
  phanCongs: PhanCong[];
  mucDongs: MucDongConfig[];
  thuLaoRules: ThuLaoRuleConfig[];
  csskbdConfigs: CsskbdConfig[];
  uncTypes: UncTypeConfig[];
  phatSinhTypes: PhatSinhTypeConfig[];
  reasonConfigs: ReasonItemConfig[];
  donViKys: DonViKyInput[];
  auditLogs: Array<{
    id: string;
    userId: string | null;
    username: string | null;
    moduleCode: string;
    entityTable: string;
    entityId: string;
    action: 'create' | 'update' | 'delete' | 'submit' | 'lock' | 'unlock' | 'import' | 'override';
    reason?: string;
    createdAt: string;
  }>;
}

export function createInitialSeedState(): PersistedAppState {
  const ky2025: KyBaoCao = {
    id: 'ky-2025-2026',
    maKy: '2025-2026',
    namHienTai: 2025,
    namSau: 2026,
    trangThai: 'open',
    slNamTruocMode: 'import',
    sourceKyId: null,
  };

  const accounts: LocalAccountRecord[] = [
    {
      profile: {
        id: 'usr_admin',
        username: 'admin',
        fullName: 'Quản trị viên (Tổng hợp)',
        role: 'admin',
        mustChangePassword: false,
        isActive: true,
      },
      password: 'admin123',
    },
    {
      profile: {
        id: 'usr_lanhdao',
        username: 'lanhdao',
        fullName: 'Lãnh đạo Phòng QLT',
        role: 'leader',
        mustChangePassword: false,
        isActive: true,
      },
      password: '123456',
    },
    {
      profile: {
        id: 'usr_kimtoan',
        username: 'kimtoan',
        fullName: 'Chuyên quản Kim Toàn',
        role: 'specialist',
        mustChangePassword: false,
        isActive: true,
      },
      password: '123456',
    },
    {
      profile: {
        id: 'usr_loanntt',
        username: 'loanntt',
        fullName: 'Chuyên quản Loan NTT',
        role: 'specialist',
        mustChangePassword: false,
        isActive: true,
      },
      password: '123456',
    },
  ];

  const md65 = computeMucDongUnitPrices({
    id: 'md-2025-65',
    kyId: ky2025.id,
    maMuc: 'HSSV_2340_65',
    tenMuc: 'LCS 2.340.000 (ĐT 65% / TW 30% / ĐP 5%)',
    luongCoSo: 2340000,
    tyLeBhyt: 0.045,
    tyLeDt: 0.65,
    tyLeNsTw: 0.3,
    tyLeNsDp: 0.05,
  });

  const md45 = computeMucDongUnitPrices({
    id: 'md-2025-45',
    kyId: ky2025.id,
    maMuc: 'HSSV_2340_45',
    tenMuc: 'LCS 2.340.000 (ĐT 45% / TW 50% / ĐP 5%)',
    luongCoSo: 2340000,
    tyLeBhyt: 0.045,
    tyLeDt: 0.45,
    tyLeNsTw: 0.5,
    tyLeNsDp: 0.05,
  });

  const md1800 = computeMucDongUnitPrices({
    id: 'md-2025-1800',
    kyId: ky2025.id,
    maMuc: 'HSSV_1800_65',
    tenMuc: 'LCS 1.800.000 (ĐT 65% / TW 30% / ĐP 5%)',
    luongCoSo: 1800000,
    tyLeBhyt: 0.045,
    tyLeDt: 0.65,
    tyLeNsTw: 0.3,
    tyLeNsDp: 0.05,
  });

  const thuLaoRules: ThuLaoRuleConfig[] = [
    {
      id: 'tl-2222-1',
      groupId: 'grp-qd2222',
      tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
      hieuLucTu: '2022-10',
      hieuLucDen: '2026-09',
      tuThang: 1,
      denThang: 5,
      tyLe: 0.021,
      khauTruGiamHoanTra: false,
      nguongLechD11MoiThe: 10,
    },
    {
      id: 'tl-2222-2',
      groupId: 'grp-qd2222',
      tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
      hieuLucTu: '2022-10',
      hieuLucDen: '2026-09',
      tuThang: 6,
      denThang: 11,
      tyLe: 0.0252,
      khauTruGiamHoanTra: false,
      nguongLechD11MoiThe: 10,
    },
    {
      id: 'tl-2222-3',
      groupId: 'grp-qd2222',
      tenQuyDinh: 'Quyết định 2222/QĐ-BHXH',
      hieuLucTu: '2022-10',
      hieuLucDen: '2026-09',
      tuThang: 12,
      denThang: null,
      tyLe: 0.028,
      khauTruGiamHoanTra: false,
      nguongLechD11MoiThe: 10,
    },
    {
      id: 'tl-726-1',
      groupId: 'grp-qd726',
      tenQuyDinh: 'Quyết định 726/QĐ-BHXH',
      hieuLucTu: '2026-10',
      hieuLucDen: null,
      tuThang: 1,
      denThang: null,
      tyLe: 0.026,
      khauTruGiamHoanTra: true,
      nguongLechD11MoiThe: 10,
    },
  ];

  const csskbdConfigs: CsskbdConfig[] = [
    {
      id: 'cssk-2025',
      tenQuyDinh: 'Tỷ lệ trích CSSKBĐ chuẩn 5%',
      hieuLucTu: '2025-01-01',
      hieuLucDen: null,
      tyLeTrich: 0.05,
    },
  ];

  const uncTypes: UncTypeConfig[] = [
    { id: 'unc-thu', tenLoai: 'Thu', isThoaiThu: false, isActive: true },
    { id: 'unc-tra-thua', tenLoai: 'Trả thừa', isThoaiThu: false, isActive: true },
    { id: 'unc-thoai-thu', tenLoai: 'Thoái thu', isThoaiThu: true, isActive: true },
    { id: 'unc-thu-hoi', tenLoai: 'Thu hồi', isThoaiThu: false, isActive: true },
  ];

  const phatSinhTypes: PhatSinhTypeConfig[] = [
    { id: 'ps-tang-cap-the', tenLoai: 'Tăng cấp thẻ', tinhThuLao: true, trichCsskbd: true, isActive: true },
    {
      id: 'ps-giam-hoan-tra',
      tenLoai: 'Giảm hoàn trả',
      tinhThuLao: true,
      trichCsskbd: true,
      isGiamHoanTra: true,
      isActive: true,
    },
    { id: 'ps-dc-thu-lao', tenLoai: 'DC (có chi thù lao)', tinhThuLao: true, trichCsskbd: true, isActive: true },
    { id: 'ps-dc-lam-tron', tenLoai: 'DC làm tròn', tinhThuLao: false, trichCsskbd: true, isActive: true },
    { id: 'ps-giam-tra-thua', tenLoai: 'Giảm (trả thừa)', tinhThuLao: false, trichCsskbd: true, isActive: true },
    { id: 'ps-dc-thu-hoi', tenLoai: 'DC do thu hồi', tinhThuLao: false, trichCsskbd: true, isActive: true },
  ];

  const reasonConfigs: ReasonItemConfig[] = [
    // Điều chỉnh theo đợt
    { id: 'rs-dot-1', category: 'override_dot', label: 'Chênh lệch làm tròn theo lô', requireDetail: false, isActive: true },
    { id: 'rs-dot-2', category: 'override_dot', label: 'Điều chỉnh bổ sung thẻ/số tiền thực thu', requireDetail: false, isActive: true },
    { id: 'rs-dot-other', category: 'override_dot', label: 'Khác', requireDetail: true, isActive: true },
    // Điều chỉnh số tổng
    { id: 'rs-tong-1', category: 'override_tong', label: 'Điều chỉnh số liệu quyết toán cuối kỳ', requireDetail: false, isActive: true },
    { id: 'rs-tong-2', category: 'override_tong', label: 'Bù trừ số liệu liên kỳ / chuyển tiếp', requireDetail: false, isActive: true },
    { id: 'rs-tong-other', category: 'override_tong', label: 'Khác', requireDetail: true, isActive: true },
    // Không chi thù lao
    { id: 'rs-kctl-1', category: 'khong_chi_thu_lao', label: 'Tặng thẻ', requireDetail: false, isActive: true },
    { id: 'rs-kctl-2', category: 'khong_chi_thu_lao', label: 'NSNN hỗ trợ mua thẻ', requireDetail: false, isActive: true },
    { id: 'rs-kctl-other', category: 'khong_chi_thu_lao', label: 'Khác', requireDetail: true, isActive: true },
    // Chênh lệch D11a-TS
    { id: 'rs-d11-1', category: 'chenh_lech_d11', label: 'Thu năm trước', requireDetail: false, isActive: true },
    { id: 'rs-d11-2', category: 'chenh_lech_d11', label: 'Thu năm sau', requireDetail: false, isActive: true },
    { id: 'rs-d11-3', category: 'chenh_lech_d11', label: 'PS sai/Tăng lại', requireDetail: false, isActive: true },
    { id: 'rs-d11-other', category: 'chenh_lech_d11', label: 'Khác', requireDetail: true, isActive: true },
    // Chênh lệch đợt thu (UNC <-> Phát sinh)
    { id: 'rs-cldot-1', category: 'chenh_lech_dot', label: 'Đơn vị nộp thừa chuyển kỳ sau', requireDetail: false, isActive: true },
    { id: 'rs-cldot-2', category: 'chenh_lech_dot', label: 'Chứng từ UNC chờ hạch toán bổ sung', requireDetail: false, isActive: true },
    { id: 'rs-cldot-other', category: 'chenh_lech_dot', label: 'Khác', requireDetail: true, isActive: true },
  ];

  const donVis: DonVi[] = [
    {
      maDonVi: 'AL0001Z',
      tenDonVi: 'Trường Đại học Tây Nguyên (Mẫu thử)',
      trangThai: 'active',
    },
    {
      maDonVi: 'BD0001A',
      tenDonVi: 'Trường TH Ngô Quyền (Mẫu thử)',
      trangThai: 'active',
    },
  ];

  const phanCongs: PhanCong[] = [
    { id: 'pc-1', kyId: ky2025.id, maDonVi: 'AL0001Z', chuyenQuanId: 'usr_kimtoan' },
    { id: 'pc-2', kyId: ky2025.id, maDonVi: 'BD0001A', chuyenQuanId: 'usr_loanntt' },
  ];

  const donViKys: DonViKyInput[] = [
    {
      ky: ky2025,
      maDonVi: 'AL0001Z',
      tenDonVi: 'Trường Đại học Tây Nguyên (Mẫu thử)',
      chuyenQuanUsername: 'kimtoan',
      csskbdThang: Array<boolean>(12).fill(true),
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 0,
      thuLaoDaChi: 0,
      thuLaoDieuChinh: 0,
      trangThai: 'draft',
      cums: [
        {
          id: 'cum-demo-1',
          stt: 1,
          tenCum: 'Đợt thu T01/2025',
          uncs: [{ id: 'unc-demo-1', soTienUnc: 156670605, ngayUnc: '2025-01-10', loaiUnc: 'Thu' }],
          phatSinhs: [
            {
              id: 'ps-demo-1',
              cumId: 'cum-demo-1',
              nguon: 'NAM_NAY',
              thangPs: 1,
              namPs: 2025,
              dotPs: 28,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 7,
              tuThang: 1,
              tuNam: 2025,
              denThang: 6,
              denNam: 2025,
            },
            {
              id: 'ps-demo-2',
              cumId: 'cum-demo-1',
              nguon: 'NAM_NAY',
              thangPs: 1,
              namPs: 2025,
              dotPs: 28,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 71,
              tuThang: 1,
              tuNam: 2025,
              denThang: 9,
              denNam: 2025,
            },
            {
              id: 'ps-demo-3',
              cumId: 'cum-demo-1',
              nguon: 'NAM_NAY',
              thangPs: 1,
              namPs: 2025,
              dotPs: 28,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md65.id,
              soLuong: 134,
              tuThang: 1,
              tuNam: 2025,
              denThang: 12,
              denNam: 2025,
            },
          ],
        },
      ],
      slNamTruoc: [
        {
          id: 'nt-demo-1',
          nguon: 'NAM_TRUOC',
          thangPs: 12,
          namPs: 2024,
          dotPs: 12,
          loaiPs: 'Tăng cấp thẻ',
          mucDongId: md65.id,
          soLuong: 3759,
          tuThang: 1,
          tuNam: 2025,
          denThang: 12,
          denNam: 2025,
        },
      ],
      d11Records: [
        {
          id: 'd11-demo-1',
          maDonVi: 'AL0001Z',
          dotGoc: '2025.01.000028',
          namPs: 2025,
          thangPs: 1,
          dotPs: 28,
          thuLaoD11: 4256308,
        },
      ],
      c12Imports: [{ thangKt: 12, soDuCuoiKy: 0 }],
    },
    {
      ky: ky2025,
      maDonVi: 'BD0001A',
      tenDonVi: 'Trường TH Ngô Quyền (Mẫu thử)',
      chuyenQuanUsername: 'loanntt',
      csskbdThang: [
        false, false, false, false, false, false,
        true, true, true, true, true, true,
      ],
      tyLeCsskbd: 0.05,
      csskbdTreEmNoiTinh: 0,
      csskbdTreEmNgoaiTinh: 0,
      csskbdKhacNoiTinh: 0,
      csskbdKhacNgoaiTinh: 0,
      csskbdDaChi: 0,
      thuLaoDaChi: 0,
      thuLaoDieuChinh: 0,
      trangThai: 'draft',
      cums: [
        {
          id: 'cum-bd-1',
          stt: 1,
          tenCum: 'Đợt thu T10/2025 (130 thẻ 15 tháng)',
          uncs: [{ id: 'unc-bd-1', soTienUnc: 92400750, ngayUnc: '2025-10-01', loaiUnc: 'Thu' }],
          phatSinhs: [
            {
              id: 'ps-bd-1',
              cumId: 'cum-bd-1',
              nguon: 'NAM_NAY',
              thangPs: 10,
              namPs: 2025,
              dotPs: 1,
              loaiPs: 'Tăng cấp thẻ',
              mucDongId: md45.id,
              soLuong: 130,
              tuThang: 10,
              tuNam: 2025,
              denThang: 12,
              denNam: 2026,
            },
          ],
        },
      ],
      slNamTruoc: [],
      d11Records: [],
      c12Imports: [{ thangKt: 12, soDuCuoiKy: 73920600 }],
    },
  ];

  return {
    version: 1,
    settings: {
      thousandSeparator: '.',
      organizationName: 'BẢO HIỂM XÃ HỘI TỈNH ĐẮK LẮK',
      departmentName: 'PHÒNG QUẢN LÝ THU VÀ PHÁT TRIỂN NGƯỜI THAM GIA',
      enableLegacyImport: true,
    },
    accounts,
    kyBaoCaos: [ky2025],
    activeKyId: ky2025.id,
    donVis,
    phanCongs,
    mucDongs: [md65, md45, md1800],
    thuLaoRules,
    csskbdConfigs,
    uncTypes,
    phatSinhTypes,
    reasonConfigs,
    donViKys,
    auditLogs: [],
  };
}
