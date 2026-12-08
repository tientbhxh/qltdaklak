-- ============================================================================
-- 007a_auth_rls_helpers.sql — Helper phân quyền Chuyên quản & Đổi mật khẩu an toàn
-- ============================================================================

CREATE OR REPLACE FUNCTION public.can_specialist_write_unit_doc(p_ky_id TEXT, p_ma_don_vi TEXT)
RETURNS BOOLEAN
LANGUAGE SQL
STABLE
SECURITY DEFINER
SET search_path = public
AS $$
  SELECT
    public.current_user_role() = 'specialist'
    AND EXISTS (
      SELECT 1
      FROM public.app_cloud_config cfg,
           jsonb_array_elements(COALESCE(cfg.payload->'phanCongs', '[]'::jsonb)) AS pc
      WHERE cfg.id = 'main'
        AND pc->>'maDonVi' = p_ma_don_vi
        AND pc->>'chuyenQuanId' = auth.uid()::text
    )
    AND NOT EXISTS (
      SELECT 1
      FROM public.app_cloud_config cfg,
           jsonb_array_elements(COALESCE(cfg.payload->'kyBaoCaos', '[]'::jsonb)) AS ky
      WHERE cfg.id = 'main'
        AND ky->>'id' = p_ky_id
        AND ky->>'trangThai' = 'locked'
    )
    AND NOT EXISTS (
      SELECT 1
      FROM public.app_cloud_unit_docs doc
      WHERE doc.ky_id = p_ky_id
        AND doc.ma_don_vi = p_ma_don_vi
        AND COALESCE(doc.payload->>'trangThai', 'draft') <> 'draft'
    );
$$;

REVOKE EXECUTE ON FUNCTION public.can_specialist_write_unit_doc(TEXT, TEXT) FROM PUBLIC, anon;
GRANT EXECUTE ON FUNCTION public.can_specialist_write_unit_doc(TEXT, TEXT) TO authenticated;

CREATE OR REPLACE FUNCTION public.mark_own_password_changed()
RETURNS VOID
LANGUAGE SQL
SECURITY DEFINER
SET search_path = public
AS $$
  UPDATE public.core_profiles
  SET must_change_password = FALSE,
      updated_at = NOW()
  WHERE id = auth.uid();
$$;

REVOKE EXECUTE ON FUNCTION public.mark_own_password_changed() FROM PUBLIC, anon;
GRANT EXECUTE ON FUNCTION public.mark_own_password_changed() TO authenticated;
