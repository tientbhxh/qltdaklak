-- ============================================================================
-- 001_core.sql — Nền tảng Lõi dùng chung mọi Module (QLTDAKLAK Platform)
-- ============================================================================

CREATE EXTENSION IF NOT EXISTS pgcrypto;

-- 1. Cấu hình hệ thống dùng chung (Admin có thể chỉnh dấu ngăn cách hàng nghìn '.' hoặc ',')
CREATE TABLE IF NOT EXISTS public.core_system_settings (
  id INTEGER PRIMARY KEY DEFAULT 1 CHECK (id = 1),
  thousand_separator CHAR(1) NOT NULL DEFAULT '.' CHECK (thousand_separator IN ('.', ',')),
  organization_name TEXT NOT NULL DEFAULT 'BẢO HIỂM XÃ HỘI TỈNH ĐẮK LẮK',
  department_name TEXT NOT NULL DEFAULT 'PHÒNG QUẢN LÝ THU VÀ PHÁT TRIỂN NGƯỜI THAM GIA',
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_by UUID NULL
);

INSERT INTO public.core_system_settings (id, thousand_separator)
VALUES (1, '.')
ON CONFLICT (id) DO NOTHING;

-- 2. Hồ sơ người dùng (liên kết Supabase Auth, đăng nhập bằng username do Admin cấp)
CREATE TABLE IF NOT EXISTS public.core_profiles (
  id UUID PRIMARY KEY REFERENCES auth.users(id) ON DELETE CASCADE,
  username TEXT NOT NULL UNIQUE,
  full_name TEXT NOT NULL,
  role TEXT NOT NULL CHECK (role IN ('admin', 'leader', 'specialist')),
  must_change_password BOOLEAN NOT NULL DEFAULT TRUE,
  is_active BOOLEAN NOT NULL DEFAULT TRUE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_core_profiles_role ON public.core_profiles(role);

-- 3. Danh mục Kỳ báo cáo (Y1: năm hiện tại, Y2: năm sau)
CREATE TABLE IF NOT EXISTS public.core_ky_bao_cao (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ma_ky TEXT NOT NULL UNIQUE, -- VD: '2025-2026'
  nam_hien_tai INTEGER NOT NULL CHECK (nam_hien_tai BETWEEN 2000 AND 2100),
  nam_sau INTEGER NOT NULL CHECK (nam_sau = nam_hien_tai + 1),
  trang_thai TEXT NOT NULL DEFAULT 'open' CHECK (trang_thai IN ('open', 'locked', 'archived')),
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- 4. Danh mục Đơn vị dùng chung
CREATE TABLE IF NOT EXISTS public.core_don_vi (
  ma_don_vi TEXT PRIMARY KEY,
  ten_don_vi TEXT NOT NULL,
  nhom_don_vi TEXT NULL,
  trang_thai TEXT NOT NULL DEFAULT 'active' CHECK (trang_thai IN ('active', 'merged', 'dissolved')),
  ma_don_vi_sap_nhap TEXT NULL REFERENCES public.core_don_vi(ma_don_vi),
  ghi_chu TEXT NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- 5. Phân công Chuyên quản phụ trách Đơn vị theo Kỳ
CREATE TABLE IF NOT EXISTS public.core_phan_cong (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_don_vi TEXT NOT NULL REFERENCES public.core_don_vi(ma_don_vi) ON DELETE CASCADE,
  chuyen_quan_id UUID NOT NULL REFERENCES public.core_profiles(id) ON DELETE RESTRICT,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  UNIQUE (ky_id, ma_don_vi)
);

CREATE INDEX IF NOT EXISTS idx_core_phan_cong_cq ON public.core_phan_cong(ky_id, chuyen_quan_id);

-- 6. Danh mục Mức đóng theo Kỳ (Làm tròn đơn giá tại danh mục trước khi nhân số thẻ x số tháng)
CREATE TABLE IF NOT EXISTS public.core_muc_dong (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_muc TEXT NOT NULL,
  ten_muc TEXT NOT NULL,
  luong_co_so BIGINT NOT NULL CHECK (luong_co_so > 0),
  ty_le_bhyt NUMERIC(8, 6) NOT NULL CHECK (ty_le_bhyt > 0),
  ty_le_dt NUMERIC(8, 6) NOT NULL CHECK (ty_le_dt > 0 AND ty_le_dt <= 1),
  ty_le_ns_tw NUMERIC(8, 6) NOT NULL DEFAULT 0 CHECK (ty_le_ns_tw >= 0),
  ty_le_ns_dp NUMERIC(8, 6) NOT NULL DEFAULT 0 CHECK (ty_le_ns_dp >= 0),
  don_gia_dt BIGINT NOT NULL,
  don_gia_ns_tw BIGINT NOT NULL,
  don_gia_ns_dp BIGINT NOT NULL,
  don_gia_ns_tong BIGINT NOT NULL,
  don_gia_tong BIGINT NOT NULL,
  is_active BOOLEAN NOT NULL DEFAULT TRUE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  UNIQUE (ky_id, ma_muc)
);

-- 7. Cấu hình Tỷ lệ Thù lao theo thời kỳ / ngày hiệu lực
CREATE TABLE IF NOT EXISTS public.core_cau_hinh_thulao (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ten_quy_dinh TEXT NOT NULL,
  hieu_luc_tu DATE NOT NULL,
  hieu_luc_den DATE NULL, -- NULL = đang áp dụng
  tu_thang INTEGER NOT NULL CHECK (tu_thang >= 1),
  den_thang INTEGER NULL CHECK (den_thang IS NULL OR den_thang >= tu_thang),
  ty_le NUMERIC(8, 6) NOT NULL CHECK (ty_le >= 0),
  khau_tru_giam_hoan_tra BOOLEAN NOT NULL DEFAULT FALSE,
  nguong_lech_d11_moi_the BIGINT NOT NULL DEFAULT 10,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- 8. Cấu hình Tỷ lệ trích CSSKBĐ theo thời kỳ
CREATE TABLE IF NOT EXISTS public.core_cau_hinh_csskbd (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ten_quy_dinh TEXT NOT NULL,
  hieu_luc_tu DATE NOT NULL,
  hieu_luc_den DATE NULL,
  ty_le_trich NUMERIC(8, 6) NOT NULL DEFAULT 0.05,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

-- 9. Nhật ký thay đổi & chốt duyệt (Audit Logs)
CREATE TABLE IF NOT EXISTS public.core_audit_logs (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  user_id UUID NULL REFERENCES public.core_profiles(id),
  username TEXT NULL,
  module_code TEXT NOT NULL,
  entity_table TEXT NOT NULL,
  entity_id TEXT NOT NULL,
  action TEXT NOT NULL CHECK (action IN ('create', 'update', 'delete', 'submit', 'lock', 'unlock', 'import', 'override')),
  reason TEXT NULL,
  old_data JSONB NULL,
  new_data JSONB NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_core_audit_logs_entity ON public.core_audit_logs(module_code, entity_table, entity_id);
CREATE INDEX IF NOT EXISTS idx_core_audit_logs_time ON public.core_audit_logs(created_at DESC);
