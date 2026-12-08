export type UserRole = 'admin' | 'leader' | 'specialist';

export type ThousandSeparator = '.' | ',';

export type WorkflowStatus = 'draft' | 'submitted' | 'locked';

export interface SystemSettings {
  thousandSeparator: ThousandSeparator;
  organizationName: string;
  departmentName: string;
  enableLegacyImport: boolean;
}

export interface UserProfile {
  id: string;
  username: string;
  fullName: string;
  role: UserRole;
  mustChangePassword?: boolean;
  isActive: boolean;
}

export interface KyBaoCao {
  id: string;
  maKy: string; // VD: "2025-2026"
  namHienTai: number; // Y1
  namSau: number; // Y2 = Y1 + 1
  trangThai: 'open' | 'locked' | 'archived';
  slNamTruocMode?: 'carry_forward' | 'import';
  sourceKyId?: string | null;
}

export interface DonVi {
  maDonVi: string;
  maDonViMoi?: string;
  tenDonVi: string;
  nhomDonVi?: string;
  trangThai: 'active' | 'merged' | 'dissolved';
  maDonViSapNhap?: string;
  ghiChu?: string;
}

export interface PhanCong {
  id: string;
  kyId: string;
  maDonVi: string;
  chuyenQuanId: string;
}

export interface MucDongConfig {
  id: string;
  kyId: string;
  maMuc: string;
  tenMuc: string;
  luongCoSo: number;
  tyLeBhyt: number; // VD: 0.045
  tyLeDt: number; // VD: 0.65 | 0.45
  tyLeNs?: number; // VD: 0.35 | 0.55 (= 1 - tyLeDt)
  nsnnRoundingMode?: 'D03a-TS' | 'B02a-TS';
  tyLeNsTw: number; // VD: 0.30 | 0.50 (giữ tương thích ngược)
  tyLeNsDp: number; // VD: 0.05 (giữ tương thích ngược)
  // Đơn giá đã làm tròn ngay tại danh mục trước khi nhân số thẻ x số tháng
  donGiaDt: number;
  donGiaNsTw: number;
  donGiaNsDp: number;
  donGiaNsTong: number;
  donGiaTong: number;
  appliedKyIds?: string[];
  isActive: boolean;
}

export interface ThuLaoRuleConfig {
  id: string;
  groupId?: string; // Nhóm theo Quyết định (VD: grp-qd2222)
  tenQuyDinh: string;
  hieuLucTu: string; // YYYY-MM (hoặc YYYY-MM-DD tương thích ngược)
  hieuLucDen: string | null; // YYYY-MM | null
  tuThang: number;
  denThang: number | null; // null = không giới hạn trên
  tyLe: number; // VD: 0.021, 0.0252, 0.028
  khauTruGiamHoanTra: boolean;
  nguongLechD11MoiThe: number; // Mặc định 10đ/thẻ
}

export interface CsskbdConfig {
  id: string;
  tenQuyDinh: string;
  hieuLucTu: string;
  hieuLucDen: string | null;
  tyLeTrich: number; // Mặc định 0.05
}

export interface UncTypeConfig {
  id: string;
  tenLoai: string;
  isThoaiThu: boolean;
  isActive: boolean;
}

export interface PhatSinhTypeConfig {
  id: string;
  tenLoai: string;
  tinhThuLao: boolean;
  trichCsskbd: boolean;
  isGiamHoanTra?: boolean;
  isActive: boolean;
}

export type ReasonCategory =
  | 'override_dot'
  | 'override_tong'
  | 'khong_chi_thu_lao'
  | 'chenh_lech_d11'
  | 'chenh_lech_dot';

export interface ReasonItemConfig {
  id: string;
  category: ReasonCategory;
  label: string;
  requireDetail: boolean;
  isActive: boolean;
}

export interface AuditLogEntry {
  id: string;
  userId: string | null;
  username: string | null;
  moduleCode: string;
  entityTable: string;
  entityId: string;
  action: 'create' | 'update' | 'delete' | 'submit' | 'lock' | 'unlock' | 'import' | 'override';
  reason?: string;
  oldData?: unknown;
  newData?: unknown;
  createdAt: string;
}
