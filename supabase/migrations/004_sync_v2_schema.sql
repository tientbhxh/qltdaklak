-- ============================================================================
-- 004_sync_v2_schema.sql — Đồng bộ schema v2.3 & Cloud Sync (Multi-specialist)
-- ============================================================================

-- 1. Cập nhật các cột bổ sung của phiên bản v2.3 trên các bảng quan hệ
ALTER TABLE public.core_don_vi
  ADD COLUMN IF NOT EXISTS ma_don_vi_moi TEXT NULL;

CREATE INDEX IF NOT EXISTS idx_core_don_vi_ma_moi
  ON public.core_don_vi(ma_don_vi_moi)
  WHERE ma_don_vi_moi IS NOT NULL;

ALTER TABLE public.core_ky_bao_cao
  ADD COLUMN IF NOT EXISTS sl_nam_truoc_mode TEXT NOT NULL DEFAULT 'import'
    CHECK (sl_nam_truoc_mode IN ('carry_forward', 'import')),
  ADD COLUMN IF NOT EXISTS source_ky_id UUID NULL REFERENCES public.core_ky_bao_cao(id);

ALTER TABLE public.core_muc_dong
  ADD COLUMN IF NOT EXISTS nsnn_rounding_mode TEXT NOT NULL DEFAULT 'D03a-TS'
    CHECK (nsnn_rounding_mode IN ('D03a-TS', 'B02a-TS'));

ALTER TABLE public.core_cau_hinh_thulao
  ADD COLUMN IF NOT EXISTS group_id TEXT NULL;

ALTER TABLE public.hssv_don_vi_ky
  ADD COLUMN IF NOT EXISTS override_tong_detail JSONB NULL,
  ADD COLUMN IF NOT EXISTS d11_chi_theo_d11_keys JSONB NOT NULL DEFAULT '[]'::jsonb;

ALTER TABLE public.hssv_cum_doi_chieu
  ADD COLUMN IF NOT EXISTS override_detail JSONB NULL,
  ADD COLUMN IF NOT EXISTS chenh_lech_reason TEXT NULL,
  ADD COLUMN IF NOT EXISTS chenh_lech_detail TEXT NULL;

ALTER TABLE public.hssv_unc
  ADD COLUMN IF NOT EXISTS so_unc TEXT NULL;

ALTER TABLE public.hssv_c12_import
  ADD COLUMN IF NOT EXISTS so_the_c12 INTEGER NULL;

ALTER TABLE public.hssv_d11
  ADD COLUMN IF NOT EXISTS chi_theo_d11 BOOLEAN NOT NULL DEFAULT FALSE;

-- 2. Ba bảng danh mục động dùng chung (Loại UNC, Loại phát sinh, Danh mục lý do)
CREATE TABLE IF NOT EXISTS public.core_unc_types (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ten_loai TEXT NOT NULL UNIQUE,
  dau_he_so INTEGER NOT NULL CHECK (dau_he_so IN (-1, 1)),
  is_active BOOLEAN NOT NULL DEFAULT TRUE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS public.core_phat_sinh_types (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ten_loai TEXT NOT NULL UNIQUE,
  is_giam_hoan_tra BOOLEAN NOT NULL DEFAULT FALSE,
  tinh_thu_lao BOOLEAN NOT NULL DEFAULT FALSE,
  is_active BOOLEAN NOT NULL DEFAULT TRUE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE TABLE IF NOT EXISTS public.core_reason_configs (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  category TEXT NOT NULL CHECK (
    category IN ('override_dot', 'override_tong', 'khong_chi_thu_lao', 'chenh_lech_d11', 'chenh_lech_dot')
  ),
  label TEXT NOT NULL,
  require_detail BOOLEAN NOT NULL DEFAULT FALSE,
  is_active BOOLEAN NOT NULL DEFAULT TRUE,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  UNIQUE (category, label)
);

ALTER TABLE public.core_unc_types ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_phat_sinh_types ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_reason_configs ENABLE ROW LEVEL SECURITY;

DROP POLICY IF EXISTS "read_unc_types" ON public.core_unc_types;
CREATE POLICY "read_unc_types" ON public.core_unc_types FOR SELECT TO authenticated USING (TRUE);
DROP POLICY IF EXISTS "admin_manage_unc_types" ON public.core_unc_types;
CREATE POLICY "admin_manage_unc_types" ON public.core_unc_types FOR ALL TO authenticated
  USING (public.is_admin()) WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS "read_ps_types" ON public.core_phat_sinh_types;
CREATE POLICY "read_ps_types" ON public.core_phat_sinh_types FOR SELECT TO authenticated USING (TRUE);
DROP POLICY IF EXISTS "admin_manage_ps_types" ON public.core_phat_sinh_types;
CREATE POLICY "admin_manage_ps_types" ON public.core_phat_sinh_types FOR ALL TO authenticated
  USING (public.is_admin()) WITH CHECK (public.is_admin());

DROP POLICY IF EXISTS "read_reason_configs" ON public.core_reason_configs;
CREATE POLICY "read_reason_configs" ON public.core_reason_configs FOR SELECT TO authenticated USING (TRUE);
DROP POLICY IF EXISTS "admin_manage_reason_configs" ON public.core_reason_configs;
CREATE POLICY "admin_manage_reason_configs" ON public.core_reason_configs FOR ALL TO authenticated
  USING (public.is_admin()) WITH CHECK (public.is_admin());

-- 3. Hai bảng Cloud Sync tối ưu cho nhiều chuyên quản nhập liệu song song theo từng đơn vị
--    (Tách config chung & tài liệu từng cặp (ky_id, ma_don_vi) để không bao giờ ghi đè chéo)
CREATE TABLE IF NOT EXISTS public.app_cloud_config (
  id TEXT PRIMARY KEY DEFAULT 'main',
  payload JSONB NOT NULL,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_by TEXT NULL
);

CREATE TABLE IF NOT EXISTS public.app_cloud_unit_docs (
  ky_id TEXT NOT NULL,
  ma_don_vi TEXT NOT NULL,
  payload JSONB NOT NULL,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_by TEXT NULL,
  PRIMARY KEY (ky_id, ma_don_vi)
);

CREATE INDEX IF NOT EXISTS idx_app_cloud_unit_docs_ky
  ON public.app_cloud_unit_docs(ky_id);

ALTER TABLE public.app_cloud_config ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.app_cloud_unit_docs ENABLE ROW LEVEL SECURITY;

GRANT SELECT, INSERT, UPDATE, DELETE ON public.app_cloud_config TO anon, authenticated;
GRANT SELECT, INSERT, UPDATE, DELETE ON public.app_cloud_unit_docs TO anon, authenticated;

DROP POLICY IF EXISTS "cloud_config_access" ON public.app_cloud_config;
CREATE POLICY "cloud_config_access" ON public.app_cloud_config
  FOR ALL TO anon, authenticated
  USING (id = 'main')
  WITH CHECK (id = 'main');

DROP POLICY IF EXISTS "cloud_unit_docs_access" ON public.app_cloud_unit_docs;
CREATE POLICY "cloud_unit_docs_access" ON public.app_cloud_unit_docs
  FOR ALL TO anon, authenticated
  USING (length(ky_id) > 0 AND length(ma_don_vi) > 0)
  WITH CHECK (length(ky_id) > 0 AND length(ma_don_vi) > 0);

-- 4. Cho phép cron giữ thức Supabase Free ping nhẹ core_system_settings (chỉ đọc dòng id = 1)
GRANT SELECT ON public.core_system_settings TO anon, authenticated;
DROP POLICY IF EXISTS "anon_ping_settings" ON public.core_system_settings;
CREATE POLICY "anon_ping_settings" ON public.core_system_settings
  FOR SELECT TO anon
  USING (id = 1);
