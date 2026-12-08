import type { AppModuleManifest } from '@core/registry/module-registry';

export const HSSV_MODULE_MANIFEST: AppModuleManifest = {
  code: 'hssv-tach-so-thu',
  name: 'Tách số thu, CSSKBĐ & Thù lao HSSV',
  shortName: 'Tách số thu HSSV',
  version: '2.0.0',
  description:
    'Rà soát UNC ↔ Đợt phát sinh, tách số thu & NSNN theo năm HSD, trích chuyển CSSKBĐ 5%, tính thù lao bậc thang, đối chiếu 2 chiều D11a-TS và đối chiếu C12-TS.',
  basePath: '/hssv',
  allowedRoles: ['admin', 'leader', 'specialist'],
  capabilities: [
    'reconcile_unc_ps',
    'split_hsd_multi_year',
    'calc_csskbd',
    'reconcile_d11_two_way',
    'reconcile_c12_monthly',
    'export_5_reports',
    'carry_forward_next_year',
  ],
};
