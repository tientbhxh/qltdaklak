import type {
  AuditLogEntry,
  CsskbdConfig,
  DonVi,
  KyBaoCao,
  MucDongConfig,
  PhanCong,
  SystemSettings,
  ThuLaoRuleConfig,
  UserProfile,
} from '../types';

export interface CoreStoreSnapshot {
  settings: SystemSettings;
  profiles: UserProfile[];
  kyBaoCao: KyBaoCao[];
  donVi: DonVi[];
  phanCong: PhanCong[];
  mucDong: MucDongConfig[];
  thuLaoRules: ThuLaoRuleConfig[];
  csskbdConfigs: CsskbdConfig[];
  auditLogs: AuditLogEntry[];
}

export interface DataAdapter {
  readonly mode: 'local' | 'supabase';
  getSettings(): Promise<SystemSettings>;
  updateSettings(patch: Partial<SystemSettings>, actor: UserProfile): Promise<SystemSettings>;
  listProfiles(): Promise<UserProfile[]>;
  listKyBaoCao(): Promise<KyBaoCao[]>;
  listDonVi(): Promise<DonVi[]>;
  listPhanCong(kyId: string): Promise<PhanCong[]>;
  listMucDong(kyId: string): Promise<MucDongConfig[]>;
  listThuLaoRules(): Promise<ThuLaoRuleConfig[]>;
  listCsskbdConfigs(): Promise<CsskbdConfig[]>;
  appendAuditLog(entry: Omit<AuditLogEntry, 'id' | 'createdAt'>): Promise<void>;
  listAuditLogs(moduleCode?: string): Promise<AuditLogEntry[]>;
}

export class LocalAdapter implements DataAdapter {
  readonly mode = 'local' as const;
  private state: CoreStoreSnapshot;

  constructor(initial?: Partial<CoreStoreSnapshot>) {
    this.state = {
      settings: initial?.settings ?? {
        thousandSeparator: '.',
        organizationName: 'BẢO HIỂM XÃ HỘI TỈNH ĐẮK LẮK',
        departmentName: 'PHÒNG QUẢN LÝ THU VÀ PHÁT TRIỂN NGƯỜI THAM GIA',
        enableLegacyImport: true,
      },
      profiles: initial?.profiles ?? [],
      kyBaoCao: initial?.kyBaoCao ?? [],
      donVi: initial?.donVi ?? [],
      phanCong: initial?.phanCong ?? [],
      mucDong: initial?.mucDong ?? [],
      thuLaoRules: initial?.thuLaoRules ?? [],
      csskbdConfigs: initial?.csskbdConfigs ?? [],
      auditLogs: initial?.auditLogs ?? [],
    };
  }

  async getSettings(): Promise<SystemSettings> {
    return { ...this.state.settings };
  }

  async updateSettings(patch: Partial<SystemSettings>, actor: UserProfile): Promise<SystemSettings> {
    if (actor.role !== 'admin') {
      throw new Error('Chỉ Admin mới được phép thay đổi cấu hình hệ thống.');
    }
    const oldData = { ...this.state.settings };
    this.state.settings = { ...this.state.settings, ...patch };
    await this.appendAuditLog({
      userId: actor.id,
      username: actor.username,
      moduleCode: 'core',
      entityTable: 'core_system_settings',
      entityId: '1',
      action: 'update',
      oldData,
      newData: this.state.settings,
    });
    return { ...this.state.settings };
  }

  async listProfiles(): Promise<UserProfile[]> {
    return [...this.state.profiles];
  }

  async listKyBaoCao(): Promise<KyBaoCao[]> {
    return [...this.state.kyBaoCao];
  }

  async listDonVi(): Promise<DonVi[]> {
    return [...this.state.donVi];
  }

  async listPhanCong(kyId: string): Promise<PhanCong[]> {
    return this.state.phanCong.filter((p) => p.kyId === kyId);
  }

  async listMucDong(kyId: string): Promise<MucDongConfig[]> {
    return this.state.mucDong.filter((m) => m.kyId === kyId);
  }

  async listThuLaoRules(): Promise<ThuLaoRuleConfig[]> {
    return [...this.state.thuLaoRules];
  }

  async listCsskbdConfigs(): Promise<CsskbdConfig[]> {
    return [...this.state.csskbdConfigs];
  }

  async appendAuditLog(entry: Omit<AuditLogEntry, 'id' | 'createdAt'>): Promise<void> {
    this.state.auditLogs.unshift({
      ...entry,
      id: `log_${this.state.auditLogs.length + 1}`,
      createdAt: new Date().toISOString(),
    });
  }

  async listAuditLogs(moduleCode?: string): Promise<AuditLogEntry[]> {
    return moduleCode
      ? this.state.auditLogs.filter((l) => l.moduleCode === moduleCode)
      : [...this.state.auditLogs];
  }
}

/**
 * Khung SupabaseAdapter (sẽ đấu nối chi tiết ở Bước 3 sau khi chạy thử Local ở Bước 1-2).
 */
export class SupabaseAdapter implements DataAdapter {
  readonly mode = 'supabase' as const;

  constructor(private readonly supabaseUrl: string, supabaseAnonKey: string) {
    if (!supabaseUrl || !supabaseAnonKey) {
      throw new Error('Thiếu cấu hình VITE_SUPABASE_URL hoặc VITE_SUPABASE_ANON_KEY.');
    }
  }

  private notReady(): never {
    throw new Error(
      `SupabaseAdapter (${this.supabaseUrl}) sẽ được kích hoạt tại Bước 3; hiện tại sử dụng LocalAdapter.`
    );
  }

  getSettings(): Promise<SystemSettings> { return this.notReady(); }
  updateSettings(): Promise<SystemSettings> { return this.notReady(); }
  listProfiles(): Promise<UserProfile[]> { return this.notReady(); }
  listKyBaoCao(): Promise<KyBaoCao[]> { return this.notReady(); }
  listDonVi(): Promise<DonVi[]> { return this.notReady(); }
  listPhanCong(): Promise<PhanCong[]> { return this.notReady(); }
  listMucDong(): Promise<MucDongConfig[]> { return this.notReady(); }
  listThuLaoRules(): Promise<ThuLaoRuleConfig[]> { return this.notReady(); }
  listCsskbdConfigs(): Promise<CsskbdConfig[]> { return this.notReady(); }
  appendAuditLog(): Promise<void> { return this.notReady(); }
  listAuditLogs(): Promise<AuditLogEntry[]> { return this.notReady(); }
}
