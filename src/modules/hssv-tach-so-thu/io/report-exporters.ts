import ExcelJS from 'exceljs';
import type { KyBaoCao, SystemSettings } from '@core/types';
import type { FiveReportsBundle } from '../engine/reports';
import type { D11MatchStatus } from '../types';
import { downloadWorkbookBuffer } from './standard-importers';

const D11_STATUS_TEXT: Record<D11MatchStatus, string> = {
  matched_exact: 'Khớp 100%',
  matched_within_tolerance: 'Tự khớp D11 (lệch <= 10đ/thẻ)',
  mismatch_over_threshold: 'Lệch vượt ngưỡng',
  only_on_ps: 'Chỉ có trên bảng phát sinh',
  only_on_d11: 'Chỉ có trên D11a-TS',
};

function styleHeaderCells(ws: ExcelJS.Worksheet, rowIdx: number, colCount: number): void {
  const row = ws.getRow(rowIdx);
  row.font = { name: 'Times New Roman', size: 11, bold: true };
  row.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE8F1FA' },
    };
    cell.border = {
      top: { style: 'thin' },
      left: { style: 'thin' },
      bottom: { style: 'thin' },
      right: { style: 'thin' },
    };
  }
}

function styleDataRow(
  row: ExcelJS.Row,
  colCount: number,
  numericCols: number[],
  numFmt: string,
  bold = false
): void {
  row.font = { name: 'Times New Roman', size: 11, bold };
  for (let c = 1; c <= colCount; c++) {
    const cell = row.getCell(c);
    cell.border = {
      top: { style: 'thin' },
      left: { style: 'thin' },
      bottom: { style: 'thin' },
      right: { style: 'thin' },
    };
    if (numericCols.includes(c)) {
      cell.numFmt = numFmt;
      cell.alignment = { vertical: 'middle', horizontal: 'right' };
    } else if (c === 1 || c === 2) {
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    } else {
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    }
  }
}

function addAgencyHeader(
  ws: ExcelJS.Worksheet,
  settings: SystemSettings,
  title: string,
  totalCols: number
): void {
  const rightStart = Math.max(4, totalCols - 4);
  ws.mergeCells(1, 1, 1, 5);
  ws.getCell(1, 1).value = settings.organizationName;
  ws.getCell(1, 1).font = { name: 'Times New Roman', size: 11, bold: true };

  ws.mergeCells(1, rightStart, 1, totalCols);
  ws.getCell(1, rightStart).value = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM';
  ws.getCell(1, rightStart).font = { name: 'Times New Roman', size: 11, bold: true };
  ws.getCell(1, rightStart).alignment = { horizontal: 'center' };

  ws.mergeCells(2, 1, 2, 5);
  ws.getCell(2, 1).value = settings.departmentName;
  ws.getCell(2, 1).font = { name: 'Times New Roman', size: 11, bold: true };

  ws.mergeCells(2, rightStart, 2, totalCols);
  ws.getCell(2, rightStart).value = 'Độc lập - Tự do - Hạnh phúc';
  ws.getCell(2, rightStart).font = { name: 'Times New Roman', size: 11, bold: true, underline: true };
  ws.getCell(2, rightStart).alignment = { horizontal: 'center' };

  ws.mergeCells(4, 1, 4, totalCols);
  ws.getCell(4, 1).value = title;
  ws.getCell(4, 1).font = { name: 'Times New Roman', size: 13, bold: true };
  ws.getCell(4, 1).alignment = { horizontal: 'center' };
}

/**
 * Mẫu 1: 1. Mau Bang tach.xlsx (17 cột A..Q, đầy đủ ô merge)
 */
function addBangTachSheet(
  wb: ExcelJS.Workbook,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  numFmt: string
): void {
  const ws = wb.addWorksheet('BANGTACH');
  const totalCols = 17;
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;
  addAgencyHeader(
    ws,
    settings,
    `BẢNG TÁCH SỐ THU ĐỐI TƯỢNG HỌC SINH, SINH VIÊN KỲ BÁO CÁO NĂM ${y1}`,
    totalCols
  );

  // Header 2 dòng + merge đúng mẫu 1. Mau Bang tach.xlsx
  ws.getCell('A6').value = 'STT';
  ws.getCell('B6').value = 'Mã đơn vị';
  ws.getCell('C6').value = 'Tên đơn vị';
  ws.getCell('D6').value = 'Tổng số thẻ';
  ws.getCell('E6').value = 'Trong đó';
  ws.getCell('G6').value = `Số tiền thực thu năm ${y1}`;
  ws.getCell('H6').value = 'Trong đó';
  ws.getCell('J6').value = 'Thoái thu trong năm';
  ws.getCell('K6').value = 'Trong đó';
  ws.getCell('M6').value = 'Số tiền sau khi trừ thoái thu';
  ws.getCell('N6').value = 'Trong đó';
  ws.getCell('P6').value = 'NSNN hỗ trợ';

  ws.getCell('E7').value = `Năm ${y1}`;
  ws.getCell('F7').value = `Năm ${y2}`;
  ws.getCell('H7').value = `Thu cho HSD năm ${y1}`;
  ws.getCell('I7').value = `Thu cho HSD năm ${y2}`;
  ws.getCell('K7').value = `HSD năm ${y1}`;
  ws.getCell('L7').value = `HSD năm ${y2}`;
  ws.getCell('N7').value = `Thu cho HSD năm ${y1}`;
  ws.getCell('O7').value = `Thu cho HSD năm ${y2}`;
  ws.getCell('P7').value = `HSD năm ${y1}`;
  ws.getCell('Q7').value = `HSD năm ${y2}`;

  [
    'A6:A7',
    'B6:B7',
    'C6:C7',
    'D6:D7',
    'E6:F6',
    'G6:G7',
    'H6:I6',
    'J6:J7',
    'K6:L6',
    'M6:M7',
    'N6:O6',
    'P6:Q6',
  ].forEach((range) => ws.mergeCells(range));

  ws.getRow(8).values = [
    'A',
    'B',
    'C',
    '1=2+3',
    '2',
    '3',
    '4=5+6',
    '5',
    '6',
    '7=8+9',
    '8',
    '9',
    '10=4-7=11+12',
    '11',
    '12',
    '13',
    '14',
  ];

  styleHeaderCells(ws, 6, totalCols);
  styleHeaderCells(ws, 7, totalCols);
  styleHeaderCells(ws, 8, totalCols);

  const numCols = Array.from({ length: 14 }, (_, i) => i + 4);
  bundle.bangTach.rows.forEach((r, idx) => {
    const row = ws.getRow(9 + idx);
    row.values = [
      r.stt,
      r.maDonViMoi ?? '',
      r.tenDonVi,
      r.tongSoThe,
      r.theY1,
      r.theY2,
      r.tongThucThu,
      r.thucThuY1,
      r.thucThuY2,
      r.tongHoanTra,
      r.hoanTraY1,
      r.hoanTraY2,
      r.sauTruHoanTra,
      r.hssvDongY1,
      r.hssvDongY2,
      r.nsHoTroY1,
      r.nsHoTroY2,
    ];
    styleDataRow(row, totalCols, numCols, numFmt);
  });

  const t = bundle.bangTach.totals;
  const totIdx = 9 + bundle.bangTach.rows.length;
  const totRow = ws.getRow(totIdx);
  totRow.values = [
    'Tổng cộng',
    '',
    '',
    t.tongSoThe,
    t.theY1,
    t.theY2,
    t.tongThucThu,
    t.thucThuY1,
    t.thucThuY2,
    t.tongHoanTra,
    t.hoanTraY1,
    t.hoanTraY2,
    t.sauTruHoanTra,
    t.hssvDongY1,
    t.hssvDongY2,
    t.nsHoTroY1,
    t.nsHoTroY2,
  ];
  ws.mergeCells(totIdx, 1, totIdx, 3);
  styleDataRow(totRow, totalCols, numCols, numFmt, true);
  ws.columns.forEach((col, i) => {
    col.width = i === 2 ? 36 : i === 0 ? 7 : 17;
  });
}

/**
 * Mẫu 2: 2. Mau CSSKBD.xlsx (21 cột A..U, đầy đủ ô merge 3 tầng)
 */
function addCsskbdSheet(
  wb: ExcelJS.Workbook,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  numFmt: string
): void {
  const ws = wb.addWorksheet('CSSKBD');
  const totalCols = 21;
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;
  addAgencyHeader(
    ws,
    settings,
    `BẢNG TỔNG HỢP TRÍCH CHUYỂN KINH PHÍ CSSKBĐ NĂM ${y1}`,
    totalCols
  );
  ws.mergeCells(5, 1, 5, totalCols);
  ws.getCell(5, 1).value = '(Cơ sở giáo dục)';
  ws.getCell(5, 1).font = { name: 'Times New Roman', size: 11, italic: true };
  ws.getCell(5, 1).alignment = { horizontal: 'center' };

  ws.getCell('A7').value = 'STT';
  ws.getCell('B7').value = 'Mã đơn vị';
  ws.getCell('C7').value = 'Tên đơn vị';
  ws.getCell('D7').value = `Số thu ${y1 - 1} cho HSD năm ${y1} (Số đã quyết toán năm ${y1 - 1})`;
  ws.getCell('F7').value = `Số thu ${y1} cho HSD năm ${y1}`;
  ws.getCell('H7').value = `Số thu ${y1} cho HSD năm ${y2} (Năm ${y2} trích CSSKBĐ)`;
  ws.getCell('J7').value = 'Số phải trích CSSKBĐ cho HSSV tham gia BHYT tại trường';
  ws.getCell('K7').value = 'Điều chỉnh số phải trích (theo số tháng đủ điều kiện)';
  ws.getCell('N7').value = 'Số phải trích CSSKBĐ cho HSSV tham gia đối tượng khác';
  ws.getCell('R7').value = `Tổng số phải trích CSSKBĐ trong năm ${y1}`;
  ws.getCell('S7').value = 'Số đã trích';
  ws.getCell('T7').value = 'Số còn phải trích';
  ws.getCell('U7').value = 'Ghi chú (Lý do không trích; lý do chênh lệch số liệu)';

  ws.getCell('D8').value = 'Đối tượng đóng';
  ws.getCell('E8').value = 'NSNN hỗ trợ';
  ws.getCell('F8').value = 'Đối tượng đóng';
  ws.getCell('G8').value = 'NSNN hỗ trợ';
  ws.getCell('H8').value = 'Đối tượng đóng';
  ws.getCell('I8').value = 'NSNN hỗ trợ';
  ws.getCell('K8').value = 'Số tháng đủ điều kiện';
  ws.getCell('L8').value = 'Số thu làm căn cứ trích';
  ws.getCell('M8').value = 'Số phải trích CSSKBĐ sau khi điều chỉnh';
  ws.getCell('N8').value = 'Trẻ em';
  ws.getCell('P8').value = 'Đối tượng khác';

  ws.getCell('N9').value = 'Nội tỉnh';
  ws.getCell('O9').value = 'Ngoại tỉnh';
  ws.getCell('P9').value = 'Nội tỉnh';
  ws.getCell('Q9').value = 'Ngoại tỉnh';

  [
    'A7:A9', 'B7:B9', 'C7:C9', 'D7:E7', 'F7:G7', 'H7:I7',
    'J7:J9', 'K7:M7', 'N7:Q7', 'R7:R9', 'S7:S9', 'T7:T9', 'U7:U9',
    'D8:D9', 'E8:E9', 'F8:F9', 'G8:G9', 'H8:H9', 'I8:I9',
    'K8:K9', 'L8:L9', 'M8:M9', 'N8:O8', 'P8:Q8',
  ].forEach((r) => ws.mergeCells(r));

  ws.getRow(10).values = [
    'A', 'B', 'C', '1', '2', '3', '4', '5', '6', '7=(1+2+3+4)*5%',
    '7a', '7b', '7c', '8', '9', '10', '11', '12=7c+8+9+10+11', '13', '14=12-13', '15',
  ];

  styleHeaderCells(ws, 7, totalCols);
  styleHeaderCells(ws, 8, totalCols);
  styleHeaderCells(ws, 9, totalCols);
  styleHeaderCells(ws, 10, totalCols);

  const numCols = Array.from({ length: 17 }, (_, i) => i + 4);
  bundle.csskbd.rows.forEach((r, idx) => {
    const row = ws.getRow(11 + idx);
    row.values = [
      r.stt,
      r.maDonViMoi ?? '',
      r.tenDonVi,
      r.cot1DtNamTruoc,
      r.cot2NsNamTruoc,
      r.cot3DtNamNayY1,
      r.cot4NsNamNayY1,
      r.cot5DtNamNayY2,
      r.cot6NsNamNayY2,
      r.cot7PhaiTrichChuan,
      r.cot7aSoThang,
      r.cot7bCanCuTrich,
      r.cot7cSauDieuChinh,
      r.cot8TreEmNoiTinh,
      r.cot9TreEmNgoaiTinh,
      r.cot10KhacNoiTinh,
      r.cot11KhacNgoaiTinh,
      r.cot12TongPhaiTrich,
      r.cot13DaTrich,
      r.cot14ConPhaiTrich,
      r.cot15GhiChu,
    ];
    styleDataRow(row, totalCols, numCols, numFmt);
  });

  const t = bundle.csskbd.totals;
  const totIdx = 11 + bundle.csskbd.rows.length;
  const totRow = ws.getRow(totIdx);
  totRow.values = [
    'Tổng cộng',
    '',
    '',
    t.cot1DtNamTruoc,
    t.cot2NsNamTruoc,
    t.cot3DtNamNayY1,
    t.cot4NsNamNayY1,
    t.cot5DtNamNayY2,
    t.cot6NsNamNayY2,
    t.cot7PhaiTrichChuan,
    '',
    t.cot7bCanCuTrich,
    t.cot7cSauDieuChinh,
    t.cot8TreEmNoiTinh,
    t.cot9TreEmNgoaiTinh,
    t.cot10KhacNoiTinh,
    t.cot11KhacNgoaiTinh,
    t.cot12TongPhaiTrich,
    t.cot13DaTrich,
    t.cot14ConPhaiTrich,
    '',
  ];
  ws.mergeCells(totIdx, 1, totIdx, 3);
  styleDataRow(totRow, totalCols, numCols, numFmt, true);
  ws.columns.forEach((col, i) => {
    col.width = i === 2 ? 36 : i === 0 ? 7 : 17;
  });
}

/**
 * Mẫu 3: Bảng tổng hợp chi thù lao (cấu trúc động 2 phần: Chi thù lao & Thu hồi thù lao)
 */
function addThuLaoSheet(
  wb: ExcelJS.Workbook,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  numFmt: string
): void {
  const ws = wb.addWorksheet('THULAO');
  const { chiRates, thuHoiRates, rows: tlRows, totals: t } = bundle.thuLao;
  const hasSubRates = chiRates.length > 0 || thuHoiRates.length > 0;
  const chiStartCol = 4;
  const chiCols = 3 + chiRates.length * 3;
  const thuHoiStartCol = chiStartCol + chiCols;
  const thuHoiCols = 2 + thuHoiRates.length * 2;
  const summaryStartCol = thuHoiStartCol + thuHoiCols;
  const totalCols = summaryStartCol + 3; // + Phải chi, Đã chi, Còn phải chi, Ghi chú

  const y1 = ky.namHienTai;
  addAgencyHeader(
    ws,
    settings,
    `BẢNG TỔNG HỢP CHI THÙ LAO ĐỐI TƯỢNG HỌC SINH, SINH VIÊN NĂM ${y1}`,
    totalCols
  );

  const topRow = 6;
  const midRow = 7;
  const subRow = 8;
  const lastHeaderRow = hasSubRates ? subRow : midRow;
  const codeRowIdx = lastHeaderRow + 1;
  const dataStartIdx = codeRowIdx + 1;

  // Tầng 1
  ws.getCell(topRow, 1).value = 'STT';
  ws.getCell(topRow, 2).value = 'Mã đơn vị';
  ws.getCell(topRow, 3).value = 'Tên đơn vị';
  ws.getCell(topRow, chiStartCol).value = 'Phần chi thù lao';
  ws.getCell(topRow, thuHoiStartCol).value = 'Phần thu hồi thù lao';
  ws.getCell(topRow, summaryStartCol).value = `Thù lao phải chi năm ${y1}`;
  ws.getCell(topRow, summaryStartCol + 1).value = 'Thù lao đã chi';
  ws.getCell(topRow, summaryStartCol + 2).value = 'Thù lao còn phải chi';
  ws.getCell(topRow, summaryStartCol + 3).value = 'Ghi chú';

  ws.mergeCells(topRow, 1, lastHeaderRow, 1);
  ws.mergeCells(topRow, 2, lastHeaderRow, 2);
  ws.mergeCells(topRow, 3, lastHeaderRow, 3);
  ws.mergeCells(topRow, chiStartCol, topRow, chiStartCol + chiCols - 1);
  ws.mergeCells(topRow, thuHoiStartCol, topRow, thuHoiStartCol + thuHoiCols - 1);
  ws.mergeCells(topRow, summaryStartCol, lastHeaderRow, summaryStartCol);
  ws.mergeCells(topRow, summaryStartCol + 1, lastHeaderRow, summaryStartCol + 1);
  ws.mergeCells(topRow, summaryStartCol + 2, lastHeaderRow, summaryStartCol + 2);
  ws.mergeCells(topRow, summaryStartCol + 3, lastHeaderRow, summaryStartCol + 3);

  // Tầng 2 + Tầng 3: Phần chi thù lao
  ws.getCell(midRow, chiStartCol).value = 'Tổng số thẻ';
  ws.getCell(midRow, chiStartCol + 1).value = 'Tổng số tiền thu';
  ws.getCell(midRow, chiStartCol + 2).value = 'Tổng chi thù lao';
  if (hasSubRates) {
    ws.mergeCells(midRow, chiStartCol, subRow, chiStartCol);
    ws.mergeCells(midRow, chiStartCol + 1, subRow, chiStartCol + 1);
    ws.mergeCells(midRow, chiStartCol + 2, subRow, chiStartCol + 2);
  }
  let colCursor = chiStartCol + 3;
  for (const rate of chiRates) {
    ws.getCell(midRow, colCursor).value = `Tỷ lệ ${rate.label}`;
    ws.mergeCells(midRow, colCursor, midRow, colCursor + 2);
    ws.getCell(subRow, colCursor).value = 'Số thẻ';
    ws.getCell(subRow, colCursor + 1).value = 'Số thu';
    ws.getCell(subRow, colCursor + 2).value = 'Số chi thù lao';
    colCursor += 3;
  }

  // Tầng 2 + Tầng 3: Phần thu hồi thù lao
  ws.getCell(midRow, thuHoiStartCol).value = 'Tổng tiền hoàn trả';
  ws.getCell(midRow, thuHoiStartCol + 1).value = 'Tổng thù lao thu hồi';
  if (hasSubRates) {
    ws.mergeCells(midRow, thuHoiStartCol, subRow, thuHoiStartCol);
    ws.mergeCells(midRow, thuHoiStartCol + 1, subRow, thuHoiStartCol + 1);
  }
  colCursor = thuHoiStartCol + 2;
  for (const rate of thuHoiRates) {
    ws.getCell(midRow, colCursor).value = `Tỷ lệ ${rate.label}`;
    ws.mergeCells(midRow, colCursor, midRow, colCursor + 1);
    ws.getCell(subRow, colCursor).value = 'Tiền hoàn trả';
    ws.getCell(subRow, colCursor + 1).value = 'Thù lao thu hồi';
    colCursor += 2;
  }

  const numericColCount = chiCols + thuHoiCols + 3;
  ws.getRow(codeRowIdx).values = [
    'A',
    'B',
    'C',
    ...Array.from({ length: numericColCount }, (_, i) => String(i + 1)),
    String(numericColCount + 1),
  ];

  for (let rIdx = topRow; rIdx <= codeRowIdx; rIdx++) {
    styleHeaderCells(ws, rIdx, totalCols);
  }

  const numCols = Array.from({ length: numericColCount }, (_, i) => i + 4);
  tlRows.forEach((r, idx) => {
    const row = ws.getRow(dataStartIdx + idx);
    const chiCells = chiRates.flatMap((rate) => {
      const c = r.chiByRate[rate.key];
      return [c?.soThe ?? 0, c?.soTienThu ?? 0, c?.soChiThuLao ?? 0];
    });
    const thuHoiCells = thuHoiRates.flatMap((rate) => {
      const c = r.thuHoiByRate[rate.key];
      return [c?.soTienHoanTra ?? 0, c?.soThuHoiThuLao ?? 0];
    });
    row.values = [
      r.stt,
      r.maDonViMoi ?? '',
      r.tenDonVi,
      r.tongSoThe,
      r.tongTienThu,
      r.tongChiThuLao,
      ...chiCells,
      r.tongTienHoanTra,
      r.tongThuHoiThuLao,
      ...thuHoiCells,
      r.phaiChi,
      r.daChi,
      r.conPhaiChi,
      r.ghiChu,
    ];
    styleDataRow(row, totalCols, numCols, numFmt);
  });

  const totIdx = dataStartIdx + tlRows.length;
  const totRow = ws.getRow(totIdx);
  const totChiCells = chiRates.flatMap((rate) => {
    const c = t.chiByRate[rate.key];
    return [c?.soThe ?? 0, c?.soTienThu ?? 0, c?.soChiThuLao ?? 0];
  });
  const totThuHoiCells = thuHoiRates.flatMap((rate) => {
    const c = t.thuHoiByRate[rate.key];
    return [c?.soTienHoanTra ?? 0, c?.soThuHoiThuLao ?? 0];
  });
  totRow.values = [
    'Tổng cộng',
    '',
    '',
    t.tongSoThe,
    t.tongTienThu,
    t.tongChiThuLao,
    ...totChiCells,
    t.tongTienHoanTra,
    t.tongThuHoiThuLao,
    ...totThuHoiCells,
    t.phaiChi,
    t.daChi,
    t.conPhaiChi,
    '',
  ];
  ws.mergeCells(totIdx, 1, totIdx, 3);
  styleDataRow(totRow, totalCols, numCols, numFmt, true);
  ws.columns.forEach((col, i) => {
    col.width = i === 2 ? 36 : i === 0 ? 7 : i === totalCols - 1 ? 26 : 16;
  });
}

function addD11Sheet(
  wb: ExcelJS.Workbook,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  numFmt: string
): void {
  const ws = wb.addWorksheet('CHENH_LECH_D11');
  const totalCols = 11;
  addAgencyHeader(
    ws,
    settings,
    `BÁO CÁO CHI TIẾT ĐỐI CHIẾU 2 CHIỀU D11a-TS NĂM ${ky.namHienTai}`,
    totalCols
  );
  ws.getRow(6).values = [
    'STT',
    'Mã đơn vị',
    'Tên đơn vị',
    'Chuyên quản',
    'Đợt phát sinh',
    'Trạng thái',
    'Thù lao tính toán',
    'Thù lao D11a-TS',
    'Thù lao chốt',
    'Chênh lệch',
    'Nguyên nhân / Thuyết minh',
  ];
  styleHeaderCells(ws, 6, totalCols);

  bundle.d11Reconcile.forEach((r, idx) => {
    const row = ws.getRow(7 + idx);
    row.values = [
      idx + 1,
      r.maDonViMoi ?? '',
      r.tenDonVi,
      r.chuyenQuan ?? '',
      r.dotGocD11 ?? r.dotKey,
      D11_STATUS_TEXT[r.status],
      r.thuLaoTinhToan,
      r.thuLaoD11,
      r.thuLaoChot,
      r.chenhLech,
      [r.nguyenNhan, r.thuyetMinh].filter(Boolean).join(' — '),
    ];
    styleDataRow(row, totalCols, [7, 8, 9, 10], numFmt);
  });
  ws.columns.forEach((col, i) => {
    col.width = i === 2 || i === 10 ? 34 : i === 0 ? 7 : 17;
  });
}

function addC12Sheet(
  wb: ExcelJS.Workbook,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  numFmt: string
): void {
  const ws = wb.addWorksheet('DOI_CHIEU_C12');
  const totalCols = 12;
  const thangKt = bundle.c12Reconcile[0]?.thangKt ?? 12;
  addAgencyHeader(
    ws,
    settings,
    `BÁO CÁO TỔNG HỢP ĐỐI CHIẾU C12-TS THÁNG ${thangKt}/${ky.namHienTai}`,
    totalCols
  );
  ws.getRow(6).values = [
    'STT',
    'Mã đơn vị',
    'Tên đơn vị',
    'Chuyên quản',
    'Tháng KT',
    'Thẻ còn HSD',
    'Số thẻ C12-TS',
    'Chênh lệch thẻ',
    'Tiền còn lại sau KT',
    'Số dư tiền C12-TS',
    'Chênh lệch tiền',
    'Kết quả',
  ];
  styleHeaderCells(ws, 6, totalCols);

  bundle.c12Reconcile.forEach((r, idx) => {
    const row = ws.getRow(7 + idx);
    row.values = [
      r.stt,
      r.maDonViMoi ?? '',
      r.tenDonVi,
      r.chuyenQuan ?? '',
      r.thangKt,
      r.soTheConHsd,
      r.c12SoThe ?? '',
      r.chenhLechThe ?? '',
      r.tongTienConLai,
      r.c12SoDuCuoiKy ?? '',
      r.chenhLech ?? '',
      r.datYeuCau === null
        ? 'Chưa import C12-TS'
        : r.datYeuCau
          ? 'Đạt yêu cầu'
          : 'Còn chênh lệch',
    ];
    styleDataRow(row, totalCols, [5, 6, 7, 8, 9, 10, 11], numFmt);
  });
  ws.columns.forEach((col, i) => {
    col.width = i === 2 ? 36 : i === 0 ? 7 : 17;
  });
}

function addReviewStatusSheet(
  wb: ExcelJS.Workbook,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  numFmt: string
): void {
  const ws = wb.addWorksheet('TINH_TRANG_RA_SOAT');
  const totalCols = 11;
  const thangKt = bundle.c12Reconcile[0]?.thangKt ?? 12;
  addAgencyHeader(
    ws,
    settings,
    `THỐNG KÊ TÌNH TRẠNG RÀ SOÁT ĐƠN VỊ THEO CHUYÊN QUẢN NĂM ${ky.namHienTai}`,
    totalCols
  );

  ws.getCell('A6').value = 'STT';
  ws.getCell('B6').value = 'Chuyên quản';
  ws.getCell('C6').value = 'Tổng số đơn vị';
  ws.getCell('D6').value = 'Đang rà soát';
  ws.getCell('I6').value = 'Chờ duyệt';
  ws.getCell('J6').value = 'Đã chốt khóa';
  ws.getCell('K6').value = 'Tỷ lệ duyệt/khóa (%)';

  ws.getCell('D7').value = 'Tổng đang rà soát';
  ws.getCell('E7').value = 'ĐV còn lệch / chưa TM';
  ws.getCell('F7').value = 'Lệch UNC';
  ws.getCell('G7').value = `Lệch C12 (T${thangKt})`;
  ws.getCell('H7').value = 'Chưa TM D11a-TS';

  ['A6:A7', 'B6:B7', 'C6:C7', 'D6:H6', 'I6:I7', 'J6:J7', 'K6:K7'].forEach((r) =>
    ws.mergeCells(r)
  );
  styleHeaderCells(ws, 6, totalCols);
  styleHeaderCells(ws, 7, totalCols);

  const numCols = [3, 4, 5, 6, 7, 8, 9, 10];
  bundle.reviewStatusBySpecialist.rows.forEach((r, idx) => {
    const row = ws.getRow(8 + idx);
    const cqLabel = r.hoTen ? `${r.chuyenQuan} (${r.hoTen})` : r.chuyenQuan;
    row.values = [
      r.stt,
      cqLabel,
      r.tongDonVi,
      r.dangRaSoat,
      r.dangRaSoatConVanDe,
      r.dangRaSoatLechUnc,
      r.dangRaSoatLechC12,
      r.dangRaSoatChuaTmD11,
      r.choDuyet,
      r.daChotKhoa,
      `${r.tyLeHoanThanh}%`,
    ];
    styleDataRow(row, totalCols, numCols, numFmt);
    row.getCell(2).alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    row.getCell(11).alignment = { vertical: 'middle', horizontal: 'right' };
  });

  const t = bundle.reviewStatusBySpecialist.totals;
  const totIdx = 8 + bundle.reviewStatusBySpecialist.rows.length;
  const totRow = ws.getRow(totIdx);
  totRow.values = [
    'Tổng cộng',
    '',
    t.tongDonVi,
    t.dangRaSoat,
    t.dangRaSoatConVanDe,
    t.dangRaSoatLechUnc,
    t.dangRaSoatLechC12,
    t.dangRaSoatChuaTmD11,
    t.choDuyet,
    t.daChotKhoa,
    `${t.tyLeHoanThanh}%`,
  ];
  ws.mergeCells(totIdx, 1, totIdx, 2);
  styleDataRow(totRow, totalCols, numCols, numFmt, true);
  totRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };
  totRow.getCell(11).alignment = { vertical: 'middle', horizontal: 'right' };

  ws.columns.forEach((col, i) => {
    col.width = i === 0 ? 7 : i === 1 ? 28 : 16;
  });
}

export async function exportReportExcel(
  target: 'all' | 'bangtach' | 'csskbd' | 'thulao' | 'd11' | 'c12' | 'tinhtrang',
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): Promise<void> {
  const wb = new ExcelJS.Workbook();
  const numFmt = '#,##0';

  if (target === 'all' || target === 'bangtach') addBangTachSheet(wb, bundle, ky, settings, numFmt);
  if (target === 'all' || target === 'csskbd') addCsskbdSheet(wb, bundle, ky, settings, numFmt);
  if (target === 'all' || target === 'thulao') addThuLaoSheet(wb, bundle, ky, settings, numFmt);
  if (target === 'all' || target === 'd11') addD11Sheet(wb, bundle, ky, settings, numFmt);
  if (target === 'all' || target === 'c12') addC12Sheet(wb, bundle, ky, settings, numFmt);
  if (target === 'all' || target === 'tinhtrang') addReviewStatusSheet(wb, bundle, ky, settings, numFmt);

  const fileName =
    target === 'all'
      ? `Tong_hop_6_bao_cao_HSSV_${ky.maKy}.xlsx`
      : `Bao_cao_${target}_HSSV_${ky.maKy}.xlsx`;
  await downloadWorkbookBuffer(wb, fileName);
}
