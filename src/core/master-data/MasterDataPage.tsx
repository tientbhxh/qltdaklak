import { useMemo, useState } from 'react';
import { Check, Download, Pencil, Search, Trash2, Upload, X } from 'lucide-react';
import { useConfirm } from '@core/ui/ConfirmDialog';
import { ImportPreviewModal, type ImportPreviewRow } from '@core/ui/ImportPreviewModal';
import {
  downloadStandardTemplate,
  importStandardUnitsValidated,
  type StandardUnitImportRow,
} from '@modules/hssv-tach-so-thu/io/standard-importers';
import { useAppStore } from '@modules/hssv-tach-so-thu/store/app-store';

export function MasterDataPage() {
  const {
    state,
    currentUser,
    updateSettings,
    upsertDonViAndAssignment,
    deleteDonVi,
    applyStandardUnits,
  } = useAppStore();

  const { askConfirm } = useConfirm();

  const isAdmin = currentUser?.role === 'admin';
  const sep = state.settings.thousandSeparator;

  // Form thêm mới đơn vị dùng chung
  const [dvCodeOld, setDvCodeOld] = useState('');
  const [dvCodeNew, setDvCodeNew] = useState('');
  const [dvName, setDvName] = useState('');
  const [dvCqId, setDvCqId] = useState('');
  const [search, setSearch] = useState('');
  const [busy, setBusy] = useState(false);
  const [importMsg, setImportMsg] = useState<{ ok: boolean; text: string } | null>(null);

  // Chỉnh sửa trực tiếp từng dòng đơn vị
  const [editingCode, setEditingCode] = useState<string | null>(null);
  const [editDraft, setEditDraft] = useState<{
    maDonVi: string;
    maDonViMoi: string;
    tenDonVi: string;
    trangThai: 'active' | 'merged' | 'dissolved';
    chuyenQuanId: string;
  } | null>(null);

  // Modal xem trước & kiểm lỗi Import Danh mục đơn vị
  const [previewData, setPreviewData] = useState<{
    fileError?: string;
    validRows: StandardUnitImportRow[];
    previewRows: ImportPreviewRow[];
  } | null>(null);

  const specialists = state.accounts.filter((a) => a.profile.role === 'specialist');

  const assignmentMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const p of state.phanCongs) {
      if (!map.has(p.maDonVi) && p.chuyenQuanId) {
        map.set(p.maDonVi, p.chuyenQuanId);
      }
    }
    return map;
  }, [state.phanCongs]);

  const filteredDonVis = useMemo(() => {
    const q = search.trim().toLowerCase();
    return state.donVis.filter((dv) => {
      if (!q) return true;
      const cqId = assignmentMap.get(dv.maDonVi) ?? '';
      const cqUser = specialists.find((s) => s.profile.id === cqId);
      return (
        dv.maDonVi.toLowerCase().includes(q) ||
        (dv.maDonViMoi?.toLowerCase().includes(q) ?? false) ||
        dv.tenDonVi.toLowerCase().includes(q) ||
        (cqUser?.profile.username.toLowerCase().includes(q) ?? false) ||
        (cqUser?.profile.fullName.toLowerCase().includes(q) ?? false)
      );
    });
  }, [state.donVis, search, assignmentMap, specialists]);

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-lg font-bold text-slate-900">
          Danh mục Dùng chung — Định dạng &amp; Chuyên quản đơn vị
        </h2>
        <p className="text-xs text-slate-500">
          {isAdmin
            ? 'Danh mục dùng chung cho tất cả các module (không phân biệt kỳ báo cáo). Cấu hình riêng của Tách số thu HSSV nằm tại menu Tham số.'
            : 'Bạn đang ở chế độ Chỉ xem (chỉ Admin mới được chỉnh sửa danh mục dùng chung).'}
        </p>
      </div>

      {/* 1. Định dạng số tiền */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <h3 className="mb-3 text-sm font-bold uppercase tracking-wide text-sky-800">
          1. Định dạng Số tiền
        </h3>
        <div>
          <label className="mb-1.5 block text-xs font-semibold text-slate-700">
            Dấu ngăn cách 3 số hàng nghìn (áp dụng cho toàn hệ thống &amp; xuất Excel)
          </label>
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              disabled={!isAdmin}
              onClick={() => updateSettings({ thousandSeparator: '.' })}
              className={`rounded-lg border px-4 py-2 text-sm font-semibold ${
                sep === '.'
                  ? 'border-sky-700 bg-sky-700 text-white'
                  : 'border-slate-300 bg-white text-slate-700'
              } disabled:opacity-60`}
            >
              Dấu chấm (1.250.000) — Mặc định
            </button>
            <button
              type="button"
              disabled={!isAdmin}
              onClick={() => updateSettings({ thousandSeparator: ',' })}
              className={`rounded-lg border px-4 py-2 text-sm font-semibold ${
                sep === ','
                  ? 'border-sky-700 bg-sky-700 text-white'
                  : 'border-slate-300 bg-white text-slate-700'
              } disabled:opacity-60`}
            >
              Dấu phẩy (1,250,000)
            </button>
          </div>
        </div>
      </section>

      {/* 2. Danh sách Đơn vị & Phân công Chuyên quản dùng chung */}
      <section className="rounded-xl border border-slate-200 bg-white p-5 shadow-sm">
        <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 className="text-sm font-bold uppercase tracking-wide text-sky-800">
              2. Danh sách Đơn vị &amp; Chuyên quản phụ trách (Dùng chung nhiều module)
            </h3>
            <p className="text-xs text-slate-500">
              Dùng song song Mã đơn vị cũ và Mã đơn vị mới. Mọi chỉnh sửa tại đây sẽ tự động đồng bộ sang toàn bộ kỳ báo cáo và báo cáo tổng hợp.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative">
              <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
              <input
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Tìm mã cũ, mã mới, tên ĐV, CQ..."
                className="w-60 rounded-lg border border-slate-300 py-1.5 pl-8 pr-3 text-xs focus:border-sky-600 focus:outline-none"
              />
            </div>
            <button
              type="button"
              onClick={() => void downloadStandardTemplate('don_vi_phan_cong')}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
            >
              <Download className="h-3.5 w-3.5" /> Tải file mẫu
            </button>
            {isAdmin && (
              <label className="inline-flex cursor-pointer items-center gap-1 rounded-lg bg-sky-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-sky-800">
                <Upload className="h-3.5 w-3.5" /> {busy ? 'Đang kiểm tra...' : 'Import Excel'}
                <input
                  type="file"
                  accept=".xlsx,.xls"
                  disabled={busy}
                  onChange={async (e) => {
                    const file = e.target.files?.[0];
                    if (!file) return;
                    setBusy(true);
                    try {
                      const buf = await file.arrayBuffer();
                      const existingCodes = new Set(state.donVis.map((d) => d.maDonVi.toUpperCase()));
                      const existingUsers = new Set(
                        state.accounts.map((a) => a.profile.username.toLowerCase())
                      );
                      const existingNewCodeToOld = new Map<string, string>();
                      for (const d of state.donVis) {
                        const oldCode = d.maDonVi.trim().toUpperCase();
                        const newCode = (d.maDonViMoi ?? '').trim().toUpperCase();
                        if (newCode && oldCode) {
                          existingNewCodeToOld.set(newCode, oldCode);
                        }
                      }
                      const res = await importStandardUnitsValidated(
                        buf,
                        existingCodes,
                        existingUsers,
                        existingNewCodeToOld
                      );
                      setPreviewData(res);
                    } catch (err) {
                      setImportMsg({
                        ok: false,
                        text: `Lỗi đọc file Excel: ${(err as Error).message}`,
                      });
                    } finally {
                      setBusy(false);
                      e.target.value = '';
                    }
                  }}
                  className="hidden"
                />
              </label>
            )}
          </div>
        </div>

        {importMsg && (
          <div
            className={`mb-3 rounded-lg border px-3 py-2 text-xs font-semibold ${
              importMsg.ok
                ? 'border-sky-200 bg-sky-50 text-sky-900'
                : 'border-rose-200 bg-rose-50 text-rose-800'
            }`}
          >
            {importMsg.text}
          </div>
        )}

        {isAdmin && (
          <div className="mb-4 flex flex-wrap gap-2 rounded-lg border border-slate-200 bg-slate-50 p-3">
            <input
              value={dvCodeOld}
              onChange={(e) => setDvCodeOld(e.target.value.toUpperCase())}
              placeholder="Mã ĐV cũ (vd: AL0001Z)"
              className="w-36 rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs"
            />
            <input
              value={dvCodeNew}
              onChange={(e) => setDvCodeNew(e.target.value.toUpperCase())}
              placeholder="Mã ĐV mới (nếu có)"
              className="w-36 rounded-lg border border-slate-300 bg-white px-3 py-1.5 font-mono text-xs"
            />
            <input
              value={dvName}
              onChange={(e) => setDvName(e.target.value)}
              placeholder="Tên trường / đơn vị"
              className="min-w-[220px] flex-1 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs"
            />
            <select
              value={dvCqId}
              onChange={(e) => setDvCqId(e.target.value)}
              className="rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs"
            >
              <option value="">-- Chưa phân công --</option>
              {specialists.map((s) => (
                <option key={s.profile.id} value={s.profile.id}>
                  {s.profile.username} ({s.profile.fullName})
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => {
                const codeOld = dvCodeOld.trim();
                if (!codeOld) return;
                const res = upsertDonViAndAssignment(
                  {
                    maDonVi: codeOld,
                    maDonViMoi: dvCodeNew.trim() || undefined,
                    tenDonVi: dvName.trim() || codeOld,
                    trangThai: 'active',
                  },
                  dvCqId || null
                );
                if (!res.ok) {
                  setImportMsg({ ok: false, text: res.error ?? 'Lỗi thêm đơn vị' });
                  return;
                }
                setDvCodeOld('');
                setDvCodeNew('');
                setDvName('');
                setImportMsg({ ok: true, text: `Đã thêm/cập nhật đơn vị ${codeOld}.` });
              }}
              className="rounded-lg bg-sky-700 px-4 py-1.5 text-xs font-semibold text-white hover:bg-sky-800"
            >
              Thêm / Cập nhật đơn vị
            </button>
          </div>
        )}

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="p-2.5">STT</th>
                <th className="p-2.5">Mã đơn vị cũ</th>
                <th className="p-2.5">Mã đơn vị mới</th>
                <th className="p-2.5">Tên đơn vị / Trường</th>
                <th className="p-2.5">Trạng thái</th>
                <th className="p-2.5">Chuyên quản phụ trách</th>
                {isAdmin && <th className="p-2.5 text-right">Thao tác</th>}
              </tr>
            </thead>
            <tbody>
              {filteredDonVis.map((dv, idx) => {
                const currentCqId = assignmentMap.get(dv.maDonVi) ?? '';
                const currentCq = specialists.find((s) => s.profile.id === currentCqId);
                const isEditing = editingCode === dv.maDonVi && editDraft !== null;
                return (
                  <tr key={dv.maDonVi} className="border-b border-slate-100 hover:bg-slate-50">
                    <td className="p-2.5 text-slate-500">{idx + 1}</td>
                    <td className="p-2.5 font-mono font-bold text-sky-800">
                      {isEditing ? (
                        <input
                          value={editDraft.maDonVi}
                          onChange={(e) =>
                            setEditDraft((d) =>
                              d ? { ...d, maDonVi: e.target.value.toUpperCase() } : null
                            )
                          }
                          className="w-28 rounded border border-sky-400 px-2 py-0.5 font-mono"
                        />
                      ) : (
                        dv.maDonVi
                      )}
                    </td>
                    <td className="p-2.5 font-mono font-semibold text-teal-800">
                      {isEditing ? (
                        <input
                          value={editDraft.maDonViMoi}
                          onChange={(e) =>
                            setEditDraft((d) =>
                              d ? { ...d, maDonViMoi: e.target.value.toUpperCase() } : null
                            )
                          }
                          placeholder="Mã mới..."
                          className="w-28 rounded border border-sky-400 px-2 py-0.5 font-mono"
                        />
                      ) : dv.maDonViMoi ? (
                        dv.maDonViMoi
                      ) : (
                        <span className="text-slate-300">—</span>
                      )}
                    </td>
                    <td className="p-2.5 font-medium text-slate-900">
                      {isEditing ? (
                        <input
                          value={editDraft.tenDonVi}
                          onChange={(e) =>
                            setEditDraft((d) => (d ? { ...d, tenDonVi: e.target.value } : null))
                          }
                          className="w-full min-w-[200px] rounded border border-sky-400 px-2 py-0.5"
                        />
                      ) : (
                        dv.tenDonVi
                      )}
                    </td>
                    <td className="p-2.5">
                      {isEditing ? (
                        <select
                          value={editDraft.trangThai}
                          onChange={(e) =>
                            setEditDraft((d) =>
                              d
                                ? {
                                    ...d,
                                    trangThai: e.target.value as 'active' | 'merged' | 'dissolved',
                                  }
                                : null
                            )
                          }
                          className="rounded border border-sky-400 bg-white px-2 py-0.5 text-xs"
                        >
                          <option value="active">Đang hoạt động</option>
                          <option value="merged">Đã sáp nhập</option>
                          <option value="dissolved">Giải thể</option>
                        </select>
                      ) : (
                        <span
                          className={`rounded-full px-2 py-0.5 text-[11px] font-semibold ${
                            dv.trangThai === 'active'
                              ? 'bg-emerald-50 text-emerald-700'
                              : 'bg-slate-100 text-slate-600'
                          }`}
                        >
                          {dv.trangThai === 'active'
                            ? 'Đang hoạt động'
                            : dv.trangThai === 'merged'
                              ? 'Đã sáp nhập'
                              : 'Giải thể'}
                        </span>
                      )}
                    </td>
                    <td className="p-2.5">
                      {isEditing ? (
                        <select
                          value={editDraft.chuyenQuanId}
                          onChange={(e) =>
                            setEditDraft((d) =>
                              d ? { ...d, chuyenQuanId: e.target.value } : null
                            )
                          }
                          className="rounded-md border border-sky-400 bg-white px-2 py-0.5 text-xs font-medium text-slate-800"
                        >
                          <option value="">-- Chưa phân công --</option>
                          {specialists.map((s) => (
                            <option key={s.profile.id} value={s.profile.id}>
                              {s.profile.username} ({s.profile.fullName})
                            </option>
                          ))}
                        </select>
                      ) : (
                        <span className="font-medium text-slate-700">
                          {currentCq
                            ? `${currentCq.profile.username} (${currentCq.profile.fullName})`
                            : 'Chưa phân công'}
                        </span>
                      )}
                    </td>
                    {isAdmin && (
                      <td className="p-2.5 text-right">
                        {isEditing ? (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => {
                                const codeOld = editDraft.maDonVi.trim();
                                if (!codeOld) {
                                  setImportMsg({
                                    ok: false,
                                    text: 'Mã đơn vị cũ không được để trống.',
                                  });
                                  return;
                                }
                                const res = upsertDonViAndAssignment(
                                  {
                                    ...dv,
                                    maDonVi: codeOld,
                                    maDonViMoi: editDraft.maDonViMoi.trim() || undefined,
                                    tenDonVi: editDraft.tenDonVi.trim() || codeOld,
                                    trangThai: editDraft.trangThai,
                                  },
                                  editDraft.chuyenQuanId || null,
                                  dv.maDonVi
                                );
                                if (!res.ok) {
                                  setImportMsg({ ok: false, text: res.error ?? 'Lỗi cập nhật' });
                                  return;
                                }
                                setEditingCode(null);
                                setEditDraft(null);
                                setImportMsg({
                                  ok: true,
                                  text: `Đã cập nhật và đồng bộ thông tin đơn vị ${codeOld} sang toàn bộ kỳ báo cáo.`,
                                });
                              }}
                              className="inline-flex items-center gap-1 rounded bg-sky-700 px-2 py-0.5 text-[11px] font-semibold text-white hover:bg-sky-800"
                            >
                              <Check className="h-3 w-3" /> Lưu
                            </button>
                            <button
                              type="button"
                              onClick={() => {
                                setEditingCode(null);
                                setEditDraft(null);
                              }}
                              className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-0.5 text-[11px] font-semibold text-slate-600 hover:bg-slate-100"
                            >
                              <X className="h-3 w-3" /> Hủy
                            </button>
                          </div>
                        ) : (
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => {
                                setEditingCode(dv.maDonVi);
                                setEditDraft({
                                  maDonVi: dv.maDonVi,
                                  maDonViMoi: dv.maDonViMoi ?? '',
                                  tenDonVi: dv.tenDonVi,
                                  trangThai: dv.trangThai,
                                  chuyenQuanId: currentCqId,
                                });
                              }}
                              className="inline-flex items-center gap-1 rounded border border-slate-200 px-2 py-0.5 text-[11px] font-semibold text-sky-700 hover:bg-sky-50"
                            >
                              <Pencil className="h-3 w-3" /> Sửa
                            </button>
                            <button
                              type="button"
                              onClick={() =>
                                askConfirm(
                                  {
                                    title: 'Xóa đơn vị khỏi danh mục',
                                    message: `Bạn có chắc chắn muốn xóa đơn vị ${dv.maDonVi}${
                                      dv.maDonViMoi ? ` / ${dv.maDonViMoi}` : ''
                                    } (${dv.tenDonVi})? Toàn bộ phân công chuyên quản và dữ liệu đối chiếu của đơn vị này trong các kỳ báo cáo đang mở sẽ bị xóa.`,
                                    confirmText: 'Xóa đơn vị',
                                  },
                                  () => {
                                    const res = deleteDonVi(dv.maDonVi);
                                    setImportMsg(
                                      res.ok
                                        ? {
                                            ok: true,
                                            text: `Đã xóa đơn vị ${dv.maDonVi} (${dv.tenDonVi}) khỏi danh mục dùng chung.`,
                                          }
                                        : {
                                            ok: false,
                                            text: res.error ?? 'Không thể xóa đơn vị.',
                                          }
                                    );
                                  }
                                )
                              }
                              className="inline-flex items-center gap-1 rounded border border-rose-200 px-2 py-0.5 text-[11px] font-semibold text-rose-700 hover:bg-rose-50"
                            >
                              <Trash2 className="h-3 w-3" /> Xóa
                            </button>
                          </div>
                        )}
                      </td>
                    )}
                  </tr>
                );
              })}
              {filteredDonVis.length === 0 && (
                <tr>
                  <td colSpan={isAdmin ? 7 : 6} className="p-6 text-center text-slate-400">
                    Không tìm thấy đơn vị phù hợp.
                  </td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </section>

      {previewData && (
        <ImportPreviewModal
          title="Kiểm tra & Xem trước Import — 1. Danh mục đơn vị"
          subtitle="Đối chiếu 4 cột: Mã đơn vị cũ (có thể trống nếu có mã mới) | Mã đơn vị mới | Tên đơn vị | User chuyên quản"
          columns={[
            { key: 'maDonVi', label: 'Mã đơn vị cũ' },
            { key: 'maDonViMoi', label: 'Mã đơn vị mới' },
            { key: 'tenDonVi', label: 'Tên đơn vị' },
            { key: 'chuyenQuanUsername', label: 'User chuyên quản' },
          ]}
          rows={previewData.previewRows}
          fileError={previewData.fileError}
          onConfirm={() => {
            const cnt = applyStandardUnits(previewData.validRows);
            setImportMsg({
              ok: true,
              text: `Đã import thành công ${cnt} đơn vị (gồm Mã ĐV cũ, Mã ĐV mới & phân công chuyên quản) và đồng bộ toàn hệ thống.`,
            });
            setPreviewData(null);
          }}
          onCancel={() => setPreviewData(null)}
        />
      )}
    </div>
  );
}
