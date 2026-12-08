import { formatCurrency } from '@core/math/decimal';
import type { MucDongConfig, ThousandSeparator } from '@core/types';
import { partitionMucDongsByKy } from '../engine/muc-dong';

/**
 * Hiển thị danh sách Mức đóng ưu tiên theo Kỳ báo cáo (Hướng 1):
 * - Nhóm trên: Mức đóng đã gắn cho Kỳ báo cáo năm `y1`
 * - Nhóm dưới: Mức đóng khác
 */
export function MucDongOptions({
  mucDongs,
  kyId,
  y1,
  separator,
}: {
  mucDongs: ReadonlyArray<MucDongConfig>;
  kyId: string;
  y1: number;
  separator: ThousandSeparator;
}) {
  const { preferred, others } = partitionMucDongsByKy(mucDongs, kyId);
  const renderOption = (m: MucDongConfig) => (
    <option key={m.id} value={m.id} title={`${m.maMuc} — ${m.tenMuc}`}>
      {formatCurrency(m.donGiaDt, separator)} ({Math.round(m.tyLeDt * 100)}%)
    </option>
  );

  if (preferred.length === 0) {
    return <>{mucDongs.map(renderOption)}</>;
  }

  return (
    <>
      <optgroup label={`Áp dụng cho Kỳ báo cáo năm ${y1}`}>
        {preferred.map(renderOption)}
      </optgroup>
      {others.length > 0 && (
        <optgroup label="Mức đóng khác">{others.map(renderOption)}</optgroup>
      )}
    </>
  );
}
