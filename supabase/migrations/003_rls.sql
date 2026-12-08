-- ============================================================================
-- 003_rls.sql — Row Level Security cho 3 vai trò: Admin, Lãnh đạo, Chuyên quản (PA 5.2B)
-- ============================================================================

-- Helper functions kiểm tra vai trò và quyền sửa đơn vị
CREATE OR REPLACE FUNCTION public.current_user_role()
RETURNS TEXT
LANGUAGE SQL
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT role FROM public.core_profiles WHERE id = auth.uid() AND is_active = TRUE;
$$;

CREATE OR REPLACE FUNCTION public.is_admin()
RETURNS BOOLEAN
LANGUAGE SQL
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT COALESCE(public.current_user_role() = 'admin', FALSE);
$$;

CREATE OR REPLACE FUNCTION public.can_specialist_edit_unit(p_ky_id UUID, p_ma_don_vi TEXT)
RETURNS BOOLEAN
LANGUAGE SQL
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT EXISTS (
    SELECT 1
    FROM public.core_phan_cong pc
    JOIN public.core_profiles pr ON pr.id = pc.chuyen_quan_id
    LEFT JOIN public.hssv_don_vi_ky dvk
      ON dvk.ky_id = pc.ky_id AND dvk.ma_don_vi = pc.ma_don_vi
    WHERE pc.ky_id = p_ky_id
      AND pc.ma_don_vi = p_ma_don_vi
      AND pc.chuyen_quan_id = auth.uid()
      AND pr.role = 'specialist'
      AND pr.is_active = TRUE
      AND COALESCE(dvk.trang_thai, 'draft') = 'draft'
  );
$$;

-- Bật RLS trên toàn bộ bảng
ALTER TABLE public.core_system_settings ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_profiles ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_ky_bao_cao ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_don_vi ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_phan_cong ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_muc_dong ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_cau_hinh_thulao ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_cau_hinh_csskbd ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.core_audit_logs ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_don_vi_ky ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_cum_doi_chieu ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_unc ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_phat_sinh ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_d11 ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_d11_giai_trinh_ps ENABLE ROW LEVEL SECURITY;
ALTER TABLE public.hssv_c12_import ENABLE ROW LEVEL SECURITY;

-- Quyền đọc chung cho người dùng đang hoạt động (Admin, Lãnh đạo, Chuyên quản - PA 5.2B)
CREATE POLICY "read_all_authenticated_settings" ON public.core_system_settings FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_settings" ON public.core_system_settings FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_profiles" ON public.core_profiles FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_profiles" ON public.core_profiles FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_ky" ON public.core_ky_bao_cao FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_ky" ON public.core_ky_bao_cao FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_don_vi" ON public.core_don_vi FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_don_vi" ON public.core_don_vi FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_phan_cong" ON public.core_phan_cong FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_phan_cong" ON public.core_phan_cong FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_muc_dong" ON public.core_muc_dong FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_muc_dong" ON public.core_muc_dong FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_thulao_cfg" ON public.core_cau_hinh_thulao FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_thulao_cfg" ON public.core_cau_hinh_thulao FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_csskbd_cfg" ON public.core_cau_hinh_csskbd FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_manage_csskbd_cfg" ON public.core_cau_hinh_csskbd FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());

CREATE POLICY "read_audit_logs" ON public.core_audit_logs FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "insert_audit_logs" ON public.core_audit_logs FOR INSERT TO authenticated WITH CHECK (auth.uid() IS NOT NULL);

-- Module 1: hssv_don_vi_ky
CREATE POLICY "read_hssv_dvk" ON public.hssv_don_vi_ky FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_dvk" ON public.hssv_don_vi_ky FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
CREATE POLICY "specialist_update_own_dvk" ON public.hssv_don_vi_ky
  FOR UPDATE TO authenticated
  USING (public.can_specialist_edit_unit(ky_id, ma_don_vi))
  WITH CHECK (
    EXISTS (
      SELECT 1 FROM public.core_phan_cong pc
      WHERE pc.ky_id = hssv_don_vi_ky.ky_id
        AND pc.ma_don_vi = hssv_don_vi_ky.ma_don_vi
        AND pc.chuyen_quan_id = auth.uid()
    )
    AND trang_thai IN ('draft', 'submitted')
  );

-- Module 1: hssv_cum_doi_chieu
CREATE POLICY "read_hssv_cum" ON public.hssv_cum_doi_chieu FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_cum" ON public.hssv_cum_doi_chieu FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
CREATE POLICY "specialist_manage_own_cum" ON public.hssv_cum_doi_chieu
  FOR ALL TO authenticated
  USING (
    EXISTS (
      SELECT 1 FROM public.hssv_don_vi_ky dvk
      WHERE dvk.id = hssv_cum_doi_chieu.don_vi_ky_id
        AND public.can_specialist_edit_unit(dvk.ky_id, dvk.ma_don_vi)
    )
  )
  WITH CHECK (
    EXISTS (
      SELECT 1 FROM public.hssv_don_vi_ky dvk
      WHERE dvk.id = hssv_cum_doi_chieu.don_vi_ky_id
        AND public.can_specialist_edit_unit(dvk.ky_id, dvk.ma_don_vi)
    )
  );

-- Module 1: hssv_unc
CREATE POLICY "read_hssv_unc" ON public.hssv_unc FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_unc" ON public.hssv_unc FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
CREATE POLICY "specialist_manage_own_unc" ON public.hssv_unc
  FOR ALL TO authenticated
  USING (
    EXISTS (
      SELECT 1 FROM public.hssv_cum_doi_chieu c
      JOIN public.hssv_don_vi_ky dvk ON dvk.id = c.don_vi_ky_id
      WHERE c.id = hssv_unc.cum_id
        AND public.can_specialist_edit_unit(dvk.ky_id, dvk.ma_don_vi)
    )
  )
  WITH CHECK (
    EXISTS (
      SELECT 1 FROM public.hssv_cum_doi_chieu c
      JOIN public.hssv_don_vi_ky dvk ON dvk.id = c.don_vi_ky_id
      WHERE c.id = hssv_unc.cum_id
        AND public.can_specialist_edit_unit(dvk.ky_id, dvk.ma_don_vi)
    )
  );

-- Module 1: hssv_phat_sinh
CREATE POLICY "read_hssv_ps" ON public.hssv_phat_sinh FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_ps" ON public.hssv_phat_sinh FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
CREATE POLICY "specialist_manage_own_ps" ON public.hssv_phat_sinh
  FOR ALL TO authenticated
  USING (nguon = 'NAM_NAY' AND public.can_specialist_edit_unit(ky_id, ma_don_vi))
  WITH CHECK (nguon = 'NAM_NAY' AND public.can_specialist_edit_unit(ky_id, ma_don_vi));

-- Module 1: hssv_d11 (Admin import số D11; chuyên quản được cập nhật nguyên nhân & thuyết minh trên đơn vị mình)
CREATE POLICY "read_hssv_d11" ON public.hssv_d11 FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_d11" ON public.hssv_d11 FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
CREATE POLICY "specialist_annotate_own_d11" ON public.hssv_d11
  FOR UPDATE TO authenticated
  USING (public.can_specialist_edit_unit(ky_id, ma_don_vi))
  WITH CHECK (public.can_specialist_edit_unit(ky_id, ma_don_vi));

CREATE POLICY "read_hssv_d11_gt" ON public.hssv_d11_giai_trinh_ps FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_d11_gt" ON public.hssv_d11_giai_trinh_ps FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
CREATE POLICY "specialist_manage_own_d11_gt" ON public.hssv_d11_giai_trinh_ps
  FOR ALL TO authenticated
  USING (public.can_specialist_edit_unit(ky_id, ma_don_vi))
  WITH CHECK (public.can_specialist_edit_unit(ky_id, ma_don_vi));

-- Module 1: hssv_c12_import (Chỉ Admin import & cập nhật)
CREATE POLICY "read_hssv_c12" ON public.hssv_c12_import FOR SELECT TO authenticated USING (TRUE);
CREATE POLICY "admin_all_hssv_c12" ON public.hssv_c12_import FOR ALL TO authenticated USING (public.is_admin()) WITH CHECK (public.is_admin());
