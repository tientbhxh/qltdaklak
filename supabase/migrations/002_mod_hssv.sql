-- ============================================================================
-- 002_mod_hssv.sql — Module 1: Tách số thu, CSSKBĐ & Thù lao HSSV
-- ============================================================================

-- 1. Hồ sơ đơn vị theo kỳ báo cáo (Lưu thiết lập CSSKBĐ, 4 cột bổ sung, Đã chi, Override cấp tổng, Trạng thái 3 bước)
CREATE TABLE IF NOT EXISTS public.hssv_don_vi_ky (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_don_vi TEXT NOT NULL REFERENCES public.core_don_vi(ma_don_vi) ON DELETE CASCADE,

  -- 12 tháng đủ điều kiện trích CSSKBĐ trong năm Y1 (index 0 = T1 .. 11 = T12)
  csskbd_thang BOOLEAN[] NOT NULL DEFAULT ARRAY[
    FALSE, FALSE, FALSE, FALSE, FALSE, FALSE,
    FALSE, FALSE, FALSE, FALSE, FALSE, FALSE
  ] CHECK (array_length(csskbd_thang, 1) = 12),
  ty_le_csskbd NUMERIC(8, 6) NOT NULL DEFAULT 0.05,

  -- 4 cột bổ sung chuyên quản nhập tay (Ngoài số thu HSSV đóng tại trường)
  csskbd_tre_em_noi_tinh BIGINT NOT NULL DEFAULT 0,
  csskbd_tre_em_ngoai_tinh BIGINT NOT NULL DEFAULT 0,
  csskbd_khac_noi_tinh BIGINT NOT NULL DEFAULT 0,
  csskbd_khac_ngoai_tinh BIGINT NOT NULL DEFAULT 0,
  csskbd_ghi_chu TEXT NULL,

  -- Số đã trích / đã chi do Admin import hàng loạt cho toàn bộ đơn vị
  csskbd_da_chi BIGINT NOT NULL DEFAULT 0,
  thulao_da_chi BIGINT NOT NULL DEFAULT 0,
  thulao_dieu_chinh BIGINT NOT NULL DEFAULT 0,
  thulao_dieu_chinh_ly_do TEXT NULL,

  -- Điều chỉnh thủ công cấp tổng toàn đơn vị (Cấp 2)
  override_tong_p BIGINT NULL,
  override_tong_q BIGINT NULL,
  override_tong_reason TEXT NULL,

  -- Quy trình chốt duyệt 3 trạng thái
  trang_thai TEXT NOT NULL DEFAULT 'draft' CHECK (trang_thai IN ('draft', 'submitted', 'locked')),
  submitted_at TIMESTAMPTZ NULL,
  submitted_by UUID NULL REFERENCES public.core_profiles(id),
  locked_at TIMESTAMPTZ NULL,
  locked_by UUID NULL REFERENCES public.core_profiles(id),

  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  UNIQUE (ky_id, ma_don_vi)
);

CREATE INDEX IF NOT EXISTS idx_hssv_don_vi_ky_status ON public.hssv_don_vi_ky(ky_id, trang_thai);

-- 2. Cụm đối chiếu UNC <-> Đợt phát sinh (Hỗ trợ nhóm nhiều UNC với nhiều Đợt PS & Override cấp cụm)
CREATE TABLE IF NOT EXISTS public.hssv_cum_doi_chieu (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  don_vi_ky_id UUID NOT NULL REFERENCES public.hssv_don_vi_ky(id) ON DELETE CASCADE,
  stt INTEGER NOT NULL DEFAULT 1,
  ten_cum TEXT NULL,
  is_override BOOLEAN NOT NULL DEFAULT FALSE,
  override_p BIGINT NULL,
  override_q BIGINT NULL,
  override_reason TEXT NULL,
  ghi_chu TEXT NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_hssv_cum_dvk ON public.hssv_cum_doi_chieu(don_vi_ky_id, stt);

-- 3. Chứng từ UNC thuộc cụm đối chiếu
CREATE TABLE IF NOT EXISTS public.hssv_unc (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  cum_id UUID NOT NULL REFERENCES public.hssv_cum_doi_chieu(id) ON DELETE CASCADE,
  so_tien_unc BIGINT NOT NULL,
  ngay_unc DATE NOT NULL,
  loai_unc TEXT NOT NULL CHECK (loai_unc IN ('Thu', 'Trả thừa', 'Thoái thu', 'Thu hồi')),
  ghi_chu TEXT NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
);

CREATE INDEX IF NOT EXISTS idx_hssv_unc_cum ON public.hssv_unc(cum_id);

-- 4. Bảng Phát sinh chi tiết (Dùng chung cấu trúc cho cả NAM_NAY và SL_NAMTRUOC)
CREATE TABLE IF NOT EXISTS public.hssv_phat_sinh (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  cum_id UUID NULL REFERENCES public.hssv_cum_doi_chieu(id) ON DELETE CASCADE,
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_don_vi TEXT NOT NULL REFERENCES public.core_don_vi(ma_don_vi) ON DELETE CASCADE,
  nguon TEXT NOT NULL DEFAULT 'NAM_NAY' CHECK (nguon IN ('NAM_NAY', 'NAM_TRUOC')),

  thang_ps INTEGER NOT NULL CHECK (thang_ps BETWEEN 1 AND 12),
  nam_ps INTEGER NOT NULL CHECK (nam_ps BETWEEN 2000 AND 2100),
  dot_ps INTEGER NOT NULL CHECK (dot_ps >= 1),
  loai_ps TEXT NOT NULL CHECK (
    loai_ps IN (
      'Tăng cấp thẻ',
      'Giảm hoàn trả',
      'DC (có chi thù lao)',
      'DC làm tròn',
      'Giảm (trả thừa)',
      'DC do thu hồi'
    )
  ),

  muc_dong_id UUID NOT NULL REFERENCES public.core_muc_dong(id),
  so_luong INTEGER NOT NULL,
  tu_thang INTEGER NOT NULL CHECK (tu_thang BETWEEN 1 AND 12),
  tu_nam INTEGER NOT NULL CHECK (tu_nam BETWEEN 2000 AND 2100),
  den_thang INTEGER NOT NULL CHECK (den_thang BETWEEN 1 AND 12),
  den_nam INTEGER NOT NULL CHECK (den_nam BETWEEN 2000 AND 2100),

  khong_chi_thulao BOOLEAN NOT NULL DEFAULT FALSE,
  ly_do_khong_chi TEXT NULL CHECK (
    ly_do_khong_chi IS NULL OR ly_do_khong_chi IN ('Tặng thẻ', 'NSNN hỗ trợ mua thẻ', 'Khác')
  ),
  chi_tiet_khong_chi TEXT NULL,
  ly_do_chenh_lech TEXT NULL,
  ghi_chu TEXT NULL,

  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  CONSTRAINT chk_hssv_ps_month_order CHECK ((den_nam * 12 + den_thang) >= (tu_nam * 12 + tu_thang))
);

CREATE INDEX IF NOT EXISTS idx_hssv_ps_ky_dv ON public.hssv_phat_sinh(ky_id, ma_don_vi, nguon);
CREATE INDEX IF NOT EXISTS idx_hssv_ps_cum ON public.hssv_phat_sinh(cum_id);

-- 5. Dữ liệu D11a-TS & Giải trình chênh lệch 2 chiều
CREATE TABLE IF NOT EXISTS public.hssv_d11 (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_don_vi TEXT NOT NULL REFERENCES public.core_don_vi(ma_don_vi) ON DELETE CASCADE,
  dot_goc TEXT NOT NULL, -- VD: '2025.01.000028'
  nam_ps INTEGER NOT NULL,
  thang_ps INTEGER NOT NULL CHECK (thang_ps BETWEEN 1 AND 12),
  dot_ps INTEGER NOT NULL,
  thulao_d11 BIGINT NOT NULL,

  -- Giải trình của chuyên quản khi lệch hoặc không khớp 2 chiều
  nguyen_nhan_only_d11 TEXT NULL CHECK (
    nguyen_nhan_only_d11 IS NULL OR
    nguyen_nhan_only_d11 IN ('Thu năm trước', 'Thu năm sau', 'PS sai/Tăng lại', 'Khác')
  ),
  thuyet_minh TEXT NULL,
  created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  UNIQUE (ky_id, ma_don_vi, nam_ps, thang_ps, dot_ps)
);

-- Lưu giải trình các đợt chỉ có trên PS (không có trên D11) hoặc các đợt khớp 2 bên nhưng lệch vượt ngưỡng
CREATE TABLE IF NOT EXISTS public.hssv_d11_giai_trinh_ps (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_don_vi TEXT NOT NULL REFERENCES public.core_don_vi(ma_don_vi) ON DELETE CASCADE,
  nam_ps INTEGER NOT NULL,
  thang_ps INTEGER NOT NULL,
  dot_ps INTEGER NOT NULL,
  nguyen_nhan TEXT NOT NULL DEFAULT 'PS không lên D11a-TS',
  thuyet_minh TEXT NULL,
  updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  UNIQUE (ky_id, ma_don_vi, nam_ps, thang_ps, dot_ps)
);

-- 6. Số dư cuối kỳ C12-TS do Admin import hàng loạt theo từng Tháng KT
CREATE TABLE IF NOT EXISTS public.hssv_c12_import (
  id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
  ky_id UUID NOT NULL REFERENCES public.core_ky_bao_cao(id) ON DELETE CASCADE,
  ma_don_vi TEXT NOT NULL REFERENCES public.core_don_vi(ma_don_vi) ON DELETE CASCADE,
  thang_kt INTEGER NOT NULL CHECK (thang_kt BETWEEN 1 AND 12),
  so_du_cuoi_ky BIGINT NOT NULL,
  imported_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
  imported_by UUID NULL REFERENCES public.core_profiles(id),
  UNIQUE (ky_id, ma_don_vi, thang_kt)
);
