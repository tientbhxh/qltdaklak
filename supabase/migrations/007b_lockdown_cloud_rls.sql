-- ============================================================================
-- 007b_lockdown_cloud_rls.sql — Thu hồi quyền anon & Khóa chặt RLS 3 vai trò
-- ============================================================================

REVOKE ALL ON public.app_cloud_config FROM anon;
REVOKE ALL ON public.app_cloud_unit_docs FROM anon;

GRANT SELECT, INSERT, UPDATE, DELETE ON public.app_cloud_config TO authenticated;
GRANT SELECT, INSERT, UPDATE, DELETE ON public.app_cloud_unit_docs TO authenticated;
GRANT SELECT ON public.core_profiles TO authenticated;

DROP POLICY IF EXISTS "cloud_config_access" ON public.app_cloud_config;
DROP POLICY IF EXISTS "cloud_unit_docs_access" ON public.app_cloud_unit_docs;

CREATE POLICY "auth_read_cloud_config" ON public.app_cloud_config
  FOR SELECT TO authenticated
  USING (id = 'main' AND public.current_user_role() IS NOT NULL);

CREATE POLICY "admin_manage_cloud_config" ON public.app_cloud_config
  FOR ALL TO authenticated
  USING (id = 'main' AND public.is_admin())
  WITH CHECK (id = 'main' AND public.is_admin());

CREATE POLICY "auth_read_cloud_unit_docs" ON public.app_cloud_unit_docs
  FOR SELECT TO authenticated
  USING (public.current_user_role() IS NOT NULL);

CREATE POLICY "admin_manage_cloud_unit_docs" ON public.app_cloud_unit_docs
  FOR ALL TO authenticated
  USING (public.is_admin())
  WITH CHECK (public.is_admin());

CREATE POLICY "specialist_insert_own_unit_doc" ON public.app_cloud_unit_docs
  FOR INSERT TO authenticated
  WITH CHECK (
    public.can_specialist_write_unit_doc(ky_id, ma_don_vi)
    AND COALESCE(payload->>'trangThai', 'draft') IN ('draft', 'submitted')
  );

CREATE POLICY "specialist_update_own_unit_doc" ON public.app_cloud_unit_docs
  FOR UPDATE TO authenticated
  USING (public.can_specialist_write_unit_doc(ky_id, ma_don_vi))
  WITH CHECK (
    public.can_specialist_write_unit_doc(ky_id, ma_don_vi)
    AND COALESCE(payload->>'trangThai', 'draft') IN ('draft', 'submitted')
  );
