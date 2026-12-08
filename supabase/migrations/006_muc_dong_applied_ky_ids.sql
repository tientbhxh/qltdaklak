-- Thêm cột danh sách kỳ báo cáo áp dụng cho Danh mục Mức đóng
ALTER TABLE public.core_muc_dong
  ADD COLUMN IF NOT EXISTS applied_ky_ids JSONB NOT NULL DEFAULT '[]'::jsonb;
