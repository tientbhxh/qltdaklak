import type { AppModuleManifest } from '@core/registry/module-registry';

/**
 * Khuôn mẫu chuẩn để tạo nhanh Module 2, 3..N trong kế hoạch dài hạn.
 */
export const TEMPLATE_MODULE_MANIFEST: AppModuleManifest = {
  code: 'template-module',
  name: 'Module Mẫu (Chưa kích hoạt)',
  shortName: 'Module Mẫu',
  version: '0.1.0',
  description: 'Mẫu chuẩn để mở rộng các module rà soát dữ liệu triệu dòng trong tương lai.',
  basePath: '/template',
  allowedRoles: ['admin'],
  capabilities: [],
};
