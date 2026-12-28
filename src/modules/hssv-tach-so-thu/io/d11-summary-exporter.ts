import ExcelJS from 'exceljs';
import { formatCurrency } from '@core/math/decimal';
import type { MucDongConfig, SystemSettings, ThousandSeparator } from '@core/types';
import type {
  D11BatchReconcileItem,
  DonViKyInput,
  UnitSummaryResult,
} from '../types';
import { downloadWorkbookBuffer } from './standard-importers';

export interface D11TongHopRow {
  stt: number;
  dotKey: string;
  maDotPs: string;
  mucDongLcs: number;
  isThuHoi: boolean;
  soThang: number;
  soTienNtg: number;
  tyLePercent: number;
  thuLao: number;
  ghiChu: string;
}

export interface D11TongHopData {
  rows: D11TongHopRow[];
  totals: {
    colE: number;
    colG: number;
    colI: number;
    colK: number;
    colL: number;
  };
  totalGhiChu: string;
  meta: {
    maDonViDisplay: string;
    tenDonVi: string;
    y1: number;
    maKy: string;
    specialistFullName: string;
  };
}

export interface BuildD11TongHopParams {
  unit: DonViKyInput;
  summary: UnitSummaryResult;
  mucDongMap: ReadonlyMap<string, MucDongConfig>;
  separator: ThousandSeparator;
  liveMaDonViMoi?: string;
  liveTenDonVi?: string;
  specialistFullName?: string;
}

export function formatMaDotPsD11(namPs: number, thangPs: number, dotPs: number): string {
  return `${namPs}${String(thangPs).padStart(2, '0')}${String(dotPs).padStart(6, '0')}`;
}

function formatSigned(val: number, sep: ThousandSeparator): string {
  const absStr = formatCurrency(Math.abs(val), sep);
  return val >= 0 ? `+${absStr}` : `-${absStr}`;
}

export function buildD11TongHopData(params: BuildD11TongHopParams): D11TongHopData {
  const {
    unit,
    summary,
    mucDongMap,
    separator,
    liveMaDonViMoi,
    liveTenDonVi,
    specialistFullName = '',
  } = params;

  const maDonViDisplay = liveMaDonViMoi?.trim() || summary.maDonViMoi?.trim() || unit.maDonVi;
  const tenDonVi = liveTenDonVi?.trim() || summary.tenDonVi || unit.tenDonVi;
  const y1 = unit.ky.namHienTai;

  // Thu thập cảnh báo điều chỉnh số liệu cấp Đợt (#X)
  const cumOverrideNoteByStt = new Map<number, string>();
  for (const cum of summary.cums) {
    const dtDelta = cum.effectiveP - cum.rawP + (cum.effectiveQ - cum.rawQ);
    const tlDelta = cum.effectiveThuLaoDelta;
    if (cum.isOverride && (dtDelta !== 0 || tlDelta !== 0)) {
      const parts: string[] = [];
      if (dtDelta !== 0) parts.push(`Tiền ĐT: ${formatSigned(dtDelta, separator)}`);
      if (tlDelta !== 0) parts.push(`Thù lao: ${formatSigned(tlDelta, separator)}`);
      cumOverrideNoteByStt.set(
        cum.stt,
        `Đợt #${cum.stt} có điều chỉnh số liệu (${parts.join(', ')}) — kiểm tra điều chỉnh cột E / thù lao cho khớp Bảng đối chiếu`
      );
    }
  }

  interface GroupedBucket {
    dotKey: string;
    maDotPs: string;
    namPs: number;
    thangPs: number;
    dotPs: number;
    mucDongLcs: number;
    isThuHoi: boolean;
    soThang: number;
    soTienNtg: number;
    tyLePercent: number;
    thuLao: number;
    cumStts: Set<number>;
  }

  const grouped = new Map<string, GroupedBucket>();

  for (const cum of summary.cums) {
    for (const ps of cum.rows) {
      if (ps.thuLaoTinhToan === 0) continue;

      const namPs = ps.input.namPs;
      const thangPs = ps.input.thangPs;
      const dotPs = ps.input.dotPs;
      const dotKey = `${namPs}.${thangPs}.${dotPs}`;
      const maDotPs = formatMaDotPsD11(namPs, thangPs, dotPs);
      const mucDongLcs =
        mucDongMap.get(ps.input.mucDongId)?.luongCoSo ?? ps.mucDong.luongCoSo ?? 0;
      const isThuHoi = ps.thuLaoTinhToan < 0;
      const soThang = ps.soThangTinhThuLao || ps.tongSoThang;
      const tyLePercent = Number((ps.tyLeThuLao * 100).toFixed(4));
      const soTienNtg = Math.abs(ps.tienDtGopY1 + ps.tienDtGopY2);
      const thuLao = Math.abs(ps.thuLaoTinhToan);

      const groupKey = `${maDotPs}__${isThuHoi ? 'G' : 'T'}__${mucDongLcs}__${soThang}__${tyLePercent}`;
      const existing = grouped.get(groupKey);
      if (existing) {
        existing.soTienNtg += soTienNtg;
        existing.thuLao += thuLao;
        existing.cumStts.add(cum.stt);
      } else {
        grouped.set(groupKey, {
          dotKey,
          maDotPs,
          namPs,
          thangPs,
          dotPs,
          mucDongLcs,
          isThuHoi,
          soThang,
          soTienNtg,
          tyLePercent,
          thuLao,
          cumStts: new Set([cum.stt]),
        });
      }
    }
  }

  const sortedBuckets = Array.from(grouped.values()).sort(
    (a, b) =>
      a.maDotPs.localeCompare(b.maDotPs) ||
      Number(a.isThuHoi) - Number(b.isThuHoi) ||
      a.mucDongLcs - b.mucDongLcs ||
      a.soThang - b.soThang ||
      a.tyLePercent - b.tyLePercent
  );

  // Áp dụng số thù lao đã chốt (thuLaoChot) từ đối chiếu D11 cho từng dotKey
  const d11Map = new Map<string, D11BatchReconcileItem>();
  for (const item of summary.d11Reconcile.items) {
    d11Map.set(item.dotKey, item);
  }

  const bucketsByDotKey = new Map<string, GroupedBucket[]>();
  for (const b of sortedBuckets) {
    const arr = bucketsByDotKey.get(b.dotKey) ?? [];
    arr.push(b);
    bucketsByDotKey.set(b.dotKey, arr);
  }

  for (const [dotKey, dotBuckets] of bucketsByDotKey.entries()) {
    const d11Item = d11Map.get(dotKey);
    if (!d11Item) continue;
    const rawNet = dotBuckets.reduce(
      (acc, b) => acc + (b.isThuHoi ? -b.thuLao : b.thuLao),
      0
    );
    const delta = d11Item.thuLaoChot - rawNet;
    if (delta !== 0 && dotBuckets.length > 0) {
      let target = dotBuckets[0]!;
      for (const b of dotBuckets) {
        if (b.thuLao > target.thuLao) target = b;
      }
      if (!target.isThuHoi) {
        target.thuLao = Math.max(0, target.thuLao + delta);
      } else {
        target.thuLao = Math.max(0, target.thuLao - delta);
      }
    }
  }

  const rows: D11TongHopRow[] = sortedBuckets.map((b, idx) => {
    const notes: string[] = [];
    for (const stt of Array.from(b.cumStts).sort((x, y) => x - y)) {
      const cumNote = cumOverrideNoteByStt.get(stt);
      if (cumNote) notes.push(cumNote);
    }
    return {
      stt: idx + 1,
      dotKey: b.dotKey,
      maDotPs: b.maDotPs,
      mucDongLcs: b.mucDongLcs,
      isThuHoi: b.isThuHoi,
      soThang: b.soThang,
      soTienNtg: b.soTienNtg,
      tyLePercent: b.tyLePercent,
      thuLao: b.thuLao,
      ghiChu: notes.join('; '),
    };
  });

  const colE = rows.reduce((s, r) => s + (r.isThuHoi ? 0 : r.soTienNtg), 0);
  const colG = rows.reduce((s, r) => s + (r.isThuHoi ? 0 : r.thuLao), 0);
  const colI = rows.reduce((s, r) => s + (r.isThuHoi ? r.soTienNtg : 0), 0);
  const colK = rows.reduce((s, r) => s + (r.isThuHoi ? r.thuLao : 0), 0);
  const colL = colG - colK;

  // Cảnh báo ở dòng Tổng cộng
  const totalNotes: string[] = [];
  if (summary.hasTongOverride && summary.tongOverrideCalc) {
    const dtDelta =
      summary.tongOverrideCalc.input.tienDtY1 + summary.tongOverrideCalc.input.tienDtY2;
    const tlDelta = summary.tongOverrideCalc.thuLaoTinhToan;
    if (dtDelta !== 0 || tlDelta !== 0) {
      const parts: string[] = [];
      if (dtDelta !== 0) parts.push(`Tiền ĐT: ${formatSigned(dtDelta, separator)}`);
      if (tlDelta !== 0) parts.push(`Thù lao: ${formatSigned(tlDelta, separator)}`);
      totalNotes.push(
        `Có Điều chỉnh số tổng (${parts.join(', ')}) — kiểm tra điều chỉnh cho khớp Bảng đối chiếu`
      );
    }
  }

  const onlyD11Use = summary.d11Reconcile.items.filter(
    (i) => i.status === 'only_on_d11' && i.chiTheoD11
  );
  if (onlyD11Use.length > 0) {
    const listStr = onlyD11Use
      .map(
        (i) =>
          `${formatMaDotPsD11(i.namPs, i.thangPs, i.dotPs)} (${formatSigned(
            i.thuLaoChot,
            separator
          )})`
      )
      .join(', ');
    totalNotes.push(`Có đợt chỉ trên D11 đang tick Chi theo D11: ${listStr}`);
  }

  if (colE !== summary.tongThucThu) {
    totalNotes.push(
      `Tổng cột E (${formatCurrency(colE, separator)}) lệch Tổng thực thu trên Bảng đối chiếu (${formatCurrency(
        summary.tongThucThu,
        separator
      )}, lệch ${formatSigned(colE - summary.tongThucThu, separator)}) — đề nghị điều chỉnh cột E cho khớp`
    );
  }

  return {
    rows,
    totals: { colE, colG, colI, colK, colL },
    totalGhiChu: totalNotes.join('; '),
    meta: {
      maDonViDisplay,
      tenDonVi,
      y1,
      maKy: unit.ky.maKy,
      specialistFullName: specialistFullName.trim(),
    },
  };
}

function applyThinBorder(cell: ExcelJS.Cell): void {
  cell.border = {
    top: { style: 'thin' },
    left: { style: 'thin' },
    bottom: { style: 'thin' },
    right: { style: 'thin' },
  };
}

export async function exportD11TongHopExcel(
  params: BuildD11TongHopParams & { settings: SystemSettings }
): Promise<void> {
  const data = buildD11TongHopData(params);
  const { settings } = params;
  const { y1, maDonViDisplay, tenDonVi, maKy, specialistFullName } = data.meta;

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('d11-TS-chi-tiet', {
    pageSetup: {
      orientation: 'landscape',
      paperSize: 9, // A4
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
    },
  });

  // Thiết lập độ rộng cột theo mẫu 12. Mau D11 tong hop.xlsx (tăng nhẹ cột số/ghi chú cho dễ đọc)
  const widths = [6, 17, 13, 12, 16, 11, 16, 12, 16, 11, 16, 17, 36];
  widths.forEach((w, idx) => {
    ws.getColumn(idx + 1).width = w;
  });

  // Dòng 1-3: Tiêu đề cơ quan & Mẫu biểu
  ws.getCell('A1').value = settings.organizationName;
  ws.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
  ws.getCell('A1').alignment = { vertical: 'middle', horizontal: 'left' };
  ws.mergeCells('A1:D1');

  ws.getCell('I1').value = 'Mẫu D11-TS';
  ws.getCell('I1').font = { name: 'Times New Roman', size: 11, bold: true };
  ws.getCell('I1').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('I1:M1');

  ws.getCell('A2').value = settings.departmentName;
  ws.getCell('A2').font = { name: 'Times New Roman', size: 11, bold: true };
  ws.getCell('A2').alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
  ws.mergeCells('A2:D2');

  ws.getCell('I2').value =
    '(Ban hành kèm theo Quyết định số: 366/QĐ-BHXH ngày 29/4/2026 của BHXH Việt Nam)';
  ws.getCell('I2').font = { name: 'Times New Roman', size: 10, italic: true };
  ws.getCell('I2').alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  ws.mergeCells('I2:M3');

  // Dòng 4-6: Tiêu đề bảng, khoảng thời gian, thông tin đơn vị
  ws.getCell('A4').value = 'BẢNG TỔNG HỢP SỐ PHẢI CHI THÙ LAO CHO NHÀ TRƯỜNG';
  ws.getCell('A4').font = { name: 'Times New Roman', size: 13, bold: true };
  ws.getCell('A4').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('A4:M4');

  ws.getCell('A5').value = `Từ ngày 01/01/${y1} đến ngày …./12/${y1}`;
  ws.getCell('A5').font = { name: 'Times New Roman', size: 11, italic: true };
  ws.getCell('A5').alignment = { vertical: 'middle', horizontal: 'center' };
  ws.mergeCells('A5:M5');

  ws.getCell('A6').value = `Mã đơn vị: ${maDonViDisplay}; Tên đơn vị: ${tenDonVi}`;
  ws.getCell('A6').font = { name: 'Times New Roman', size: 11, bold: true };
  ws.getCell('A6').alignment = { vertical: 'middle', horizontal: 'left' };
  ws.mergeCells('A6:M6');

  // Dòng 7-9: Header 3 tầng chuẩn Mẫu D11-TS
  ws.getCell('A7').value = 'STT';
  ws.getCell('B7').value = 'Mã đợt phát sinh';
  ws.getCell('C7').value = 'Mức đóng';
  ws.getCell('D7').value = 'Phải chi thù lao';
  ws.getCell('H7').value = 'Thu hồi thù lao';
  ws.getCell('L7').value = 'Tổng thù lao phải chi';
  ws.getCell('M7').value = 'Ghi chú';

  ws.getCell('D8').value = 'Phương thức đóng';
  ws.getCell('E8').value = 'Số tiền NTG đóng';
  ws.getCell('F8').value = 'Tỷ lệ % thù lao';
  ws.getCell('G8').value = 'Số tiền phải chi thù lao';

  ws.getCell('H8').value = 'Số tháng hoàn trả';
  ws.getCell('I8').value = 'Số tiền phải hoàn trả NTG';
  ws.getCell('J8').value = 'Tỷ lệ % thù lao';
  ws.getCell('K8').value = 'Số tiền phải thu hồi thù lao';

  [
    'A7:A9',
    'B7:B9',
    'C7:C9',
    'D7:G7',
    'H7:K7',
    'L7:L9',
    'M7:M9',
    'D8:D9',
    'E8:E9',
    'F8:F9',
    'G8:G9',
    'H8:H9',
    'I8:I9',
    'J8:J9',
    'K8:K9',
  ].forEach((range) => ws.mergeCells(range));

  for (let r = 7; r <= 9; r++) {
    const row = ws.getRow(r);
    row.font = { name: 'Times New Roman', size: 10, bold: true };
    row.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    for (let c = 1; c <= 13; c++) {
      const cell = row.getCell(c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F1FA' } };
      applyThinBorder(cell);
    }
  }

  // Dòng 10: Mã cột A, 1..12
  const codeRow = ws.getRow(10);
  codeRow.values = ['A', '1', '2', '3', '4', '5', '6=4*5', '7', '8', '9', '10=8*9', '11=6-10', '12'];
  codeRow.font = { name: 'Times New Roman', size: 10, bold: true, italic: true };
  codeRow.alignment = { vertical: 'middle', horizontal: 'center' };
  for (let c = 1; c <= 13; c++) {
    const cell = codeRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    applyThinBorder(cell);
  }

  // Dữ liệu từ dòng 11
  const startDataRow = 11;
  const numFmt = '#,##0';
  data.rows.forEach((r, idx) => {
    const rowIdx = startDataRow + idx;
    const row = ws.getRow(rowIdx);
    const gVal = r.isThuHoi ? 0 : r.thuLao;
    const kVal = r.isThuHoi ? r.thuLao : 0;

    row.getCell(1).value = r.stt;
    row.getCell(2).value = r.maDotPs;
    row.getCell(3).value = r.mucDongLcs;

    if (!r.isThuHoi) {
      row.getCell(4).value = r.soThang;
      row.getCell(5).value = r.soTienNtg;
      row.getCell(6).value = r.tyLePercent;
      row.getCell(7).value = gVal;
    } else {
      row.getCell(8).value = r.soThang;
      row.getCell(9).value = r.soTienNtg;
      row.getCell(10).value = r.tyLePercent;
      row.getCell(11).value = kVal;
    }

    row.getCell(12).value = { formula: `G${rowIdx}-K${rowIdx}`, result: gVal - kVal };
    row.getCell(13).value = r.ghiChu;

    row.font = { name: 'Times New Roman', size: 10 };
    for (let c = 1; c <= 13; c++) {
      const cell = row.getCell(c);
      applyThinBorder(cell);
      if (c === 1 || c === 2 || c === 4 || c === 6 || c === 8 || c === 10) {
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
      } else if (c === 13) {
        cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
        if (r.ghiChu) {
          cell.font = { name: 'Times New Roman', size: 10, color: { argb: 'FF92400E' } };
        }
      } else {
        cell.alignment = { vertical: 'middle', horizontal: 'right' };
        cell.numFmt = numFmt;
      }
    }
  });

  // Dòng Tổng cộng
  const totIdx = startDataRow + data.rows.length;
  const endDataRow = startDataRow + data.rows.length - 1;
  const totRow = ws.getRow(totIdx);
  totRow.getCell(1).value = 'Tổng cộng:';
  ws.mergeCells(totIdx, 1, totIdx, 4);

  const sumFormula = (colLetter: string, fallback: number) =>
    data.rows.length > 0
      ? { formula: `SUM(${colLetter}${startDataRow}:${colLetter}${endDataRow})`, result: fallback }
      : 0;

  totRow.getCell(5).value = sumFormula('E', data.totals.colE);
  totRow.getCell(7).value = sumFormula('G', data.totals.colG);
  totRow.getCell(9).value = sumFormula('I', data.totals.colI);
  totRow.getCell(11).value = sumFormula('K', data.totals.colK);
  totRow.getCell(12).value = sumFormula('L', data.totals.colL);
  totRow.getCell(13).value = data.totalGhiChu;

  totRow.font = { name: 'Times New Roman', size: 10, bold: true };
  for (let c = 1; c <= 13; c++) {
    const cell = totRow.getCell(c);
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
    applyThinBorder(cell);
    if (c <= 4) {
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    } else if (c === 13) {
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
      if (data.totalGhiChu) {
        cell.font = { name: 'Times New Roman', size: 10, bold: true, color: { argb: 'FFB45309' } };
      }
    } else {
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
      if ([5, 7, 9, 11, 12].includes(c)) cell.numFmt = numFmt;
    }
  }

  // Khối chữ ký (cách 1 dòng sau Tổng cộng, theo đúng bố cục mẫu)
  const dateRowIdx = totIdx + 2;
  ws.getCell(dateRowIdx, 9).value = `Đắk Lắk, ngày      tháng     năm ${y1}`;
  ws.getCell(dateRowIdx, 9).font = { name: 'Times New Roman', size: 10, italic: true };
  ws.getCell(dateRowIdx, 9).alignment = { horizontal: 'center' };
  ws.mergeCells(dateRowIdx, 9, dateRowIdx, 13);

  const sigTitleRow = dateRowIdx + 1;
  ws.getCell(sigTitleRow, 1).value = 'Chuyên quản thu';
  ws.getCell(sigTitleRow, 1).font = { name: 'Times New Roman', size: 10, bold: true };
  ws.getCell(sigTitleRow, 1).alignment = { horizontal: 'center' };
  ws.mergeCells(sigTitleRow, 1, sigTitleRow, 3);

  ws.getCell(sigTitleRow, 9).value = 'PHÓ TRƯỞNG PHÒNG QUẢN LÝ THU VÀ';
  ws.getCell(sigTitleRow, 9).font = { name: 'Times New Roman', size: 10, bold: true };
  ws.getCell(sigTitleRow, 9).alignment = { horizontal: 'center' };
  ws.mergeCells(sigTitleRow, 9, sigTitleRow, 13);

  const sigSubRow = sigTitleRow + 1;
  ws.getCell(sigSubRow, 9).value = 'PHÁT TRIỂN NGƯỜI THAM GIA';
  ws.getCell(sigSubRow, 9).font = { name: 'Times New Roman', size: 10, bold: true };
  ws.getCell(sigSubRow, 9).alignment = { horizontal: 'center' };
  ws.mergeCells(sigSubRow, 9, sigSubRow, 13);

  const sigNameRow = sigTitleRow + 7;
  ws.getCell(sigNameRow, 1).value = specialistFullName;
  ws.getCell(sigNameRow, 1).font = { name: 'Times New Roman', size: 10, bold: true };
  ws.getCell(sigNameRow, 1).alignment = { horizontal: 'center' };
  ws.mergeCells(sigNameRow, 1, sigNameRow, 3);

  // Tên lãnh đạo bên phải để trống theo yêu cầu
  ws.mergeCells(sigNameRow, 9, sigNameRow, 13);

  await downloadWorkbookBuffer(wb, `Mau_D11_tong_hop_${maDonViDisplay}_${maKy}.xlsx`);
}
