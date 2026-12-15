import { describe, expect, it } from 'vitest';
import {
  countPendingSyncItems,
  detectUnitSyncConflicts,
  getNextRetryDelayMs,
  makeUnitSyncKey,
  mergePendingUnitsIntoCloudState,
  normalizePendingSyncQueue,
  type CloudUnitMeta,
  type PendingSyncQueue,
} from '../sync-helpers';

describe('cloud sync helpers', () => {
  it('detectUnitSyncConflicts: flags only units whose Cloud updatedAt is newer than known baseline', () => {
    const known = new Map<string, string | null>([
      ['ky-2026::DV01', '2026-12-15T01:00:00.000Z'], // same on Cloud -> ok
      ['ky-2026::DV02', '2026-12-15T01:00:00.000Z'], // older than Cloud -> conflict
      ['ky-2026::DV03', null], // created fresh offline while Cloud already has it -> conflict
      ['ky-2026::DV04', null], // brand new unit not on Cloud yet -> ok
    ]);

    const cloudMetas: CloudUnitMeta[] = [
      {
        kyId: 'ky-2026',
        maDonVi: 'DV01',
        updatedAt: '2026-12-15T01:00:00.000Z',
        updatedBy: 'phuocnm',
      },
      {
        kyId: 'ky-2026',
        maDonVi: 'DV02',
        updatedAt: '2026-12-15T02:30:00.000Z',
        updatedBy: 'may_b',
      },
      {
        kyId: 'ky-2026',
        maDonVi: 'DV03',
        updatedAt: '2026-12-15T02:00:00.000Z',
        updatedBy: 'admin',
      },
    ];

    const names: Record<string, string> = {
      DV01: 'Trường A',
      DV02: 'Trường B',
      DV03: 'Trường C',
      DV04: 'Trường D',
    };

    const conflicts = detectUnitSyncConflicts(
      ['ky-2026::DV01', 'ky-2026::DV02', 'ky-2026::DV03', 'ky-2026::DV04'],
      (k) => known.get(k) ?? null,
      cloudMetas,
      (_kyId, maDonVi) => names[maDonVi] ?? maDonVi
    );

    expect(conflicts).toHaveLength(2);
    expect(conflicts.map((c) => c.maDonVi)).toEqual(['DV02', 'DV03']);
    expect(conflicts[0]?.tenDonVi).toBe('Trường B');
    expect(conflicts[0]?.cloudUpdatedBy).toBe('may_b');
    expect(conflicts[1]?.knownUpdatedAt).toBeNull();
  });

  it('mergePendingUnitsIntoCloudState: preserves dirty units, updates clean units, honors pending deletions', () => {
    type MockUnit = { ky: { id: string }; maDonVi: string; tenDonVi: string };
    const cloudUnits: MockUnit[] = [
      { ky: { id: 'ky-2026' }, maDonVi: 'DV01', tenDonVi: 'Cloud DV01 mới' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV02', tenDonVi: 'Cloud DV02 cũ' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV03', tenDonVi: 'Cloud DV03 chuẩn bị xóa' },
    ];
    const localUnits: MockUnit[] = [
      { ky: { id: 'ky-2026' }, maDonVi: 'DV01', tenDonVi: 'Local DV01 cũ' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV02', tenDonVi: 'Local DV02 đang sửa' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV04', tenDonVi: 'Local DV04 tạo mới offline' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV05', tenDonVi: 'Local DV05 đã bị xóa trên Cloud' },
    ];

    const queue: PendingSyncQueue = {
      configDirty: false,
      dirtyUnits: {
        [makeUnitSyncKey('ky-2026', 'DV02')]: {
          dirtySince: '2026-12-15T01:05:00.000Z',
          baseUpdatedAt: '2026-12-15T01:00:00.000Z',
        },
        [makeUnitSyncKey('ky-2026', 'DV04')]: {
          dirtySince: '2026-12-15T01:06:00.000Z',
          baseUpdatedAt: null,
        },
      },
      deletedUnits: [makeUnitSyncKey('ky-2026', 'DV03')],
    };

    const merged = mergePendingUnitsIntoCloudState(cloudUnits, localUnits, queue);
    expect(merged).toEqual([
      { ky: { id: 'ky-2026' }, maDonVi: 'DV01', tenDonVi: 'Cloud DV01 mới' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV02', tenDonVi: 'Local DV02 đang sửa' },
      { ky: { id: 'ky-2026' }, maDonVi: 'DV04', tenDonVi: 'Local DV04 tạo mới offline' },
    ]);
  });

  it('getNextRetryDelayMs & normalizePendingSyncQueue: stepped backoff and safe normalization', () => {
    expect(getNextRetryDelayMs(0)).toBe(5_000);
    expect(getNextRetryDelayMs(1)).toBe(15_000);
    expect(getNextRetryDelayMs(2)).toBe(30_000);
    expect(getNextRetryDelayMs(8)).toBe(30_000);

    const normalized = normalizePendingSyncQueue({
      configDirty: true,
      dirtyUnits: {
        'ky-2026::DV01': { dirtySince: '2026-12-15T00:00:00Z', baseUpdatedAt: null },
        corrupt: 'not-an-object',
      },
      deletedUnits: ['ky-2026::DV09', 'ky-2026::DV09', 123],
    });

    expect(normalized.configDirty).toBe(true);
    expect(Object.keys(normalized.dirtyUnits)).toEqual(['ky-2026::DV01']);
    expect(normalized.deletedUnits).toEqual(['ky-2026::DV09']);
    expect(countPendingSyncItems(normalized)).toBe(3);
  });
});
