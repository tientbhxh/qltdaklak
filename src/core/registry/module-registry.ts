import type { UserRole } from '../types';

export interface AppModuleManifest {
  code: string;
  name: string;
  shortName: string;
  version: string;
  description: string;
  basePath: string;
  allowedRoles: ReadonlyArray<UserRole>;
  capabilities: ReadonlyArray<string>;
}

class ModuleRegistryImpl {
  private readonly modules = new Map<string, AppModuleManifest>();

  register(manifest: AppModuleManifest): void {
    this.modules.set(manifest.code, manifest);
  }

  get(code: string): AppModuleManifest | undefined {
    return this.modules.get(code);
  }

  listAll(): AppModuleManifest[] {
    return Array.from(this.modules.values());
  }

  listForRole(role: UserRole): AppModuleManifest[] {
    return this.listAll().filter((m) => m.allowedRoles.includes(role));
  }
}

export const ModuleRegistry = new ModuleRegistryImpl();
