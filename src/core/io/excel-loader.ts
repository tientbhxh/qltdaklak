import ExcelJS from 'exceljs';

function hasZipSignature(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 4) return false;
  const view = new Uint8Array(buffer, 0, 4);
  return view[0] === 0x50 && view[1] === 0x4b && view[2] === 0x03 && view[3] === 0x04;
}

function looksLikeHtmlTable(buffer: ArrayBuffer): boolean {
  const sampleLen = Math.min(buffer.byteLength, 1024);
  if (sampleLen === 0) return false;
  const head = new TextDecoder('utf-8', { fatal: false })
    .decode(new Uint8Array(buffer, 0, sampleLen))
    .toLowerCase();
  return (
    head.includes('<table') ||
    head.includes('<html') ||
    head.includes('<tr') ||
    head.includes('<!doctype html')
  );
}

/**
 * Đọc workbook từ ArrayBuffer, hỗ trợ đồng thời:
 * - `.xlsx` (ZIP OOXML) trực tiếp qua ExcelJS
 * - `.xls` cũ (Excel 97–2003 BIFF8, bảng HTML/XML xuất từ phần mềm TST) qua SheetJS rồi nạp sang ExcelJS.Workbook
 */
export async function loadExcelWorkbook(buffer: ArrayBuffer): Promise<ExcelJS.Workbook> {
  if (hasZipSignature(buffer)) {
    try {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(buffer);
      return wb;
    } catch {
      // Fallback sang SheetJS nếu file ZIP/XLSX gặp cấu trúc không chuẩn
    }
  }

  const XLSX = await import('xlsx');
  const isHtml = looksLikeHtmlTable(buffer);
  const sWb = XLSX.read(new Uint8Array(buffer), {
    type: 'array',
    cellDates: true,
    raw: isHtml,
  });
  if (!sWb.SheetNames.length) {
    throw new Error('File Excel không chứa trang tính dữ liệu hợp lệ.');
  }
  const converted = XLSX.write(sWb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(converted);
  return wb;
}
