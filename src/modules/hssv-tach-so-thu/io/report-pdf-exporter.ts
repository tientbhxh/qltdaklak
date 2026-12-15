import type {
  Content,
  ContentTable,
  TableCell,
  TableLayout,
  TDocumentDefinitions,
} from 'pdfmake/interfaces';
import { formatCurrency } from '@core/math/decimal';
import type { KyBaoCao, SystemSettings } from '@core/types';
import type { FiveReportsBundle } from '../engine/reports';
import type { D11MatchStatus } from '../types';

export type ReportExportTarget =
  | 'all'
  | 'bangtach'
  | 'csskbd'
  | 'thulao'
  | 'd11'
  | 'c12'
  | 'tinhtrang';

const D11_STATUS_TEXT: Record<D11MatchStatus, string> = {
  matched_exact: 'Khớp 100%',
  matched_within_tolerance: 'Tự khớp D11 (lệch <= 10đ/thẻ)',
  mismatch_over_threshold: 'Lệch vượt ngưỡng',
  only_on_ps: 'Chỉ có trên bảng phát sinh',
  only_on_d11: 'Chỉ có trên D11a-TS',
};

const TABLE_LAYOUT: TableLayout = {
  hLineWidth: () => 0.5,
  vLineWidth: () => 0.5,
  hLineColor: () => '#475569',
  vLineColor: () => '#475569',
  paddingLeft: () => 3,
  paddingRight: () => 3,
  paddingTop: () => 2.5,
  paddingBottom: () => 2.5,
};

function fmt(val: number, settings: SystemSettings): string {
  return formatCurrency(val, settings.thousandSeparator);
}

function th(
  text: string,
  extra?: Partial<Record<string, unknown>>
): TableCell {
  return {
    text,
    style: 'tableHeader',
    alignment: 'center',
    fillColor: '#e8f1fa',
    ...extra,
  } as TableCell;
}

function codeTh(text: string): TableCell {
  return {
    text,
    style: 'tableCode',
    alignment: 'center',
    fillColor: '#f1f5f9',
  };
}

function td(
  text: string | number,
  alignment: 'left' | 'center' | 'right' = 'left',
  bold = false,
  fillColor?: string
): TableCell {
  return {
    text: String(text),
    alignment,
    bold,
    ...(fillColor ? { fillColor } : {}),
  };
}

function buildSectionHeader(
  settings: SystemSettings,
  title: string,
  pageBreakBefore: boolean
): Content[] {
  const now = new Date();
  const dateStr = `Ngày ${String(now.getDate()).padStart(2, '0')} tháng ${String(now.getMonth() + 1).padStart(2, '0')} năm ${now.getFullYear()}`;

  return [
    {
      layout: 'noBorders',
      ...(pageBreakBefore ? { pageBreak: 'before' as const } : {}),
      table: {
        widths: ['*', '*'],
        body: [
          [
            {
              stack: [
                { text: settings.organizationName, bold: true, fontSize: 9 },
                { text: settings.departmentName, bold: true, fontSize: 9 },
              ],
              alignment: 'left',
            },
            {
              stack: [
                { text: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', bold: true, fontSize: 9 },
                {
                  text: 'Độc lập - Tự do - Hạnh phúc',
                  bold: true,
                  decoration: 'underline',
                  fontSize: 9,
                },
              ],
              alignment: 'center',
            },
          ],
        ],
      },
      margin: [0, 0, 0, 6],
    },
    {
      text: title,
      fontSize: 11,
      bold: true,
      alignment: 'center',
      margin: [0, 2, 0, 2],
    },
    {
      text: dateStr,
      fontSize: 8.5,
      italics: true,
      alignment: 'center',
      margin: [0, 0, 0, 6],
    },
  ];
}

function buildSignatureFooter(): Content {
  return {
    unbreakable: true,
    layout: 'noBorders',
    margin: [0, 12, 0, 0],
    table: {
      widths: ['*', '*'],
      body: [
        [
          {
            stack: [
              { text: 'NGƯỜI LẬP BIỂU', bold: true, fontSize: 9 },
              { text: '(Ký, ghi rõ họ tên)', italics: true, fontSize: 8, margin: [0, 2, 0, 0] },
            ],
            alignment: 'center',
          },
          {
            stack: [
              { text: 'TRƯỞNG PHÒNG / LÃNH ĐẠO DUYỆT', bold: true, fontSize: 9 },
              { text: '(Ký, ghi rõ họ tên)', italics: true, fontSize: 8, margin: [0, 2, 0, 0] },
            ],
            alignment: 'center',
          },
        ],
      ],
    },
  };
}

function buildBangTachSection(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  pageBreakBefore: boolean
): Content[] {
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;
  const t = bundle.bangTach.totals;

  const headerRows: TableCell[][] = [
    [
      th('STT', { rowSpan: 2 }),
      th('Mã ĐV', { rowSpan: 2 }),
      th('Tên đơn vị', { rowSpan: 2 }),
      th('Tổng số thẻ', { rowSpan: 2 }),
      th('Trong đó', { colSpan: 2 }),
      {},
      th(`Thực thu năm ${y1}`, { rowSpan: 2 }),
      th('Trong đó', { colSpan: 2 }),
      {},
      th('Thoái thu trong năm', { rowSpan: 2 }),
      th('Trong đó', { colSpan: 2 }),
      {},
      th('Sau khi trừ thoái thu', { rowSpan: 2 }),
      th('Trong đó', { colSpan: 2 }),
      {},
      th('NSNN hỗ trợ', { colSpan: 2 }),
      {},
    ],
    [
      {},
      {},
      {},
      {},
      th(`Năm ${y1}`),
      th(`Năm ${y2}`),
      {},
      th(`HSD ${y1}`),
      th(`HSD ${y2}`),
      {},
      th(`HSD ${y1}`),
      th(`HSD ${y2}`),
      {},
      th(`HSD ${y1}`),
      th(`HSD ${y2}`),
      th(`HSD ${y1}`),
      th(`HSD ${y2}`),
    ],
    ['A', 'B', 'C', '1=2+3', '2', '3', '4=5+6', '5', '6', '7=8+9', '8', '9', '10=4-7', '11', '12', '13', '14'].map(
      codeTh
    ),
  ];

  const dataRows: TableCell[][] = bundle.bangTach.rows.map((r) => [
    td(r.stt, 'center'),
    td(r.maDonViMoi ?? '', 'center'),
    td(r.tenDonVi, 'left'),
    td(fmt(r.tongSoThe, settings), 'right', true),
    td(fmt(r.theY1, settings), 'right'),
    td(fmt(r.theY2, settings), 'right'),
    td(fmt(r.tongThucThu, settings), 'right', true),
    td(fmt(r.thucThuY1, settings), 'right'),
    td(fmt(r.thucThuY2, settings), 'right'),
    td(fmt(r.tongHoanTra, settings), 'right'),
    td(fmt(r.hoanTraY1, settings), 'right'),
    td(fmt(r.hoanTraY2, settings), 'right'),
    td(fmt(r.sauTruHoanTra, settings), 'right', true),
    td(fmt(r.hssvDongY1, settings), 'right'),
    td(fmt(r.hssvDongY2, settings), 'right'),
    td(fmt(r.nsHoTroY1, settings), 'right'),
    td(fmt(r.nsHoTroY2, settings), 'right'),
  ]);

  const totalRow: TableCell[] = [
    { text: 'Tổng cộng', colSpan: 3, alignment: 'center', bold: true, fillColor: '#f1f5f9' },
    {},
    {},
    td(fmt(t.tongSoThe, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.theY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.theY2, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tongThucThu, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.thucThuY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.thucThuY2, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tongHoanTra, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.hoanTraY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.hoanTraY2, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.sauTruHoanTra, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.hssvDongY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.hssvDongY2, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.nsHoTroY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.nsHoTroY2, settings), 'right', true, '#f1f5f9'),
  ];

  const tableBlock: ContentTable = {
    layout: TABLE_LAYOUT,
    fontSize: 6.5,
    table: {
      headerRows: 3,
      dontBreakRows: true,
      widths: [18, 42, '*', 34, 28, 28, 46, 44, 44, 44, 42, 42, 46, 44, 44, 44, 44],
      body: [...headerRows, ...dataRows, totalRow],
    },
  };

  return [
    ...buildSectionHeader(
      settings,
      `BẢNG TÁCH SỐ THU ĐỐI TƯỢNG HỌC SINH, SINH VIÊN KỲ BÁO CÁO NĂM ${y1}`,
      pageBreakBefore
    ),
    tableBlock,
    buildSignatureFooter(),
  ];
}

function buildCsskbdSection(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  pageBreakBefore: boolean
): Content[] {
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;
  const t = bundle.csskbd.totals;

  const headerRows: TableCell[][] = [
    [
      th('STT', { rowSpan: 3 }),
      th('Mã ĐV', { rowSpan: 3 }),
      th('Tên đơn vị', { rowSpan: 3 }),
      th(`Thu ${y1 - 1} cho HSD ${y1}`, { colSpan: 2 }),
      {},
      th(`Thu ${y1} cho HSD ${y1}`, { colSpan: 2 }),
      {},
      th(`Thu ${y1} cho HSD ${y2}`, { colSpan: 2 }),
      {},
      th('Phải trích tại trường', { rowSpan: 3 }),
      th('ĐC theo tháng đủ ĐK', { colSpan: 3 }),
      {},
      {},
      th('Trích HSSV ĐT khác', { colSpan: 4 }),
      {},
      {},
      {},
      th(`Tổng phải trích ${y1}`, { rowSpan: 3 }),
      th('Đã trích', { rowSpan: 3 }),
      th('Còn phải trích', { rowSpan: 3 }),
      th('Ghi chú', { rowSpan: 3 }),
    ],
    [
      {},
      {},
      {},
      th('ĐT đóng', { rowSpan: 2 }),
      th('NSNN', { rowSpan: 2 }),
      th('ĐT đóng', { rowSpan: 2 }),
      th('NSNN', { rowSpan: 2 }),
      th('ĐT đóng', { rowSpan: 2 }),
      th('NSNN', { rowSpan: 2 }),
      {},
      th('Tháng ĐK', { rowSpan: 2 }),
      th('Căn cứ trích', { rowSpan: 2 }),
      th('Sau ĐC', { rowSpan: 2 }),
      th('Trẻ em', { colSpan: 2 }),
      {},
      th('ĐT khác', { colSpan: 2 }),
      {},
      {},
      {},
      {},
      {},
    ],
    [
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      {},
      th('Nội tỉnh'),
      th('Ngoại tỉnh'),
      th('Nội tỉnh'),
      th('Ngoại tỉnh'),
      {},
      {},
      {},
      {},
    ],
    ['A', 'B', 'C', '1', '2', '3', '4', '5', '6', '7', '7a', '7b', '7c', '8', '9', '10', '11', '12', '13', '14', '15'].map(
      codeTh
    ),
  ];

  const dataRows: TableCell[][] = bundle.csskbd.rows.map((r) => [
    td(r.stt, 'center'),
    td(r.maDonViMoi ?? '', 'center'),
    td(r.tenDonVi, 'left'),
    td(fmt(r.cot1DtNamTruoc, settings), 'right'),
    td(fmt(r.cot2NsNamTruoc, settings), 'right'),
    td(fmt(r.cot3DtNamNayY1, settings), 'right'),
    td(fmt(r.cot4NsNamNayY1, settings), 'right'),
    td(fmt(r.cot5DtNamNayY2, settings), 'right'),
    td(fmt(r.cot6NsNamNayY2, settings), 'right'),
    td(fmt(r.cot7PhaiTrichChuan, settings), 'right'),
    td(r.cot7aSoThang, 'center', true),
    td(fmt(r.cot7bCanCuTrich, settings), 'right'),
    td(fmt(r.cot7cSauDieuChinh, settings), 'right', true),
    td(fmt(r.cot8TreEmNoiTinh, settings), 'right'),
    td(fmt(r.cot9TreEmNgoaiTinh, settings), 'right'),
    td(fmt(r.cot10KhacNoiTinh, settings), 'right'),
    td(fmt(r.cot11KhacNgoaiTinh, settings), 'right'),
    td(fmt(r.cot12TongPhaiTrich, settings), 'right', true),
    td(fmt(r.cot13DaTrich, settings), 'right'),
    td(fmt(r.cot14ConPhaiTrich, settings), 'right', true),
    td(r.cot15GhiChu, 'left'),
  ]);

  const totalRow: TableCell[] = [
    { text: 'Tổng cộng', colSpan: 3, alignment: 'center', bold: true, fillColor: '#f1f5f9' },
    {},
    {},
    td(fmt(t.cot1DtNamTruoc, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot2NsNamTruoc, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot3DtNamNayY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot4NsNamNayY1, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot5DtNamNayY2, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot6NsNamNayY2, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot7PhaiTrichChuan, settings), 'right', true, '#f1f5f9'),
    td('', 'center', true, '#f1f5f9'),
    td(fmt(t.cot7bCanCuTrich, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot7cSauDieuChinh, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot8TreEmNoiTinh, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot9TreEmNgoaiTinh, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot10KhacNoiTinh, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot11KhacNgoaiTinh, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot12TongPhaiTrich, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot13DaTrich, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.cot14ConPhaiTrich, settings), 'right', true, '#f1f5f9'),
    td('', 'left', true, '#f1f5f9'),
  ];

  const tableBlock: ContentTable = {
    layout: TABLE_LAYOUT,
    fontSize: 5.5,
    table: {
      headerRows: 4,
      dontBreakRows: true,
      widths: [15, 34, '*', 34, 34, 34, 34, 34, 34, 36, 20, 36, 36, 30, 30, 30, 30, 38, 34, 36, 42],
      body: [...headerRows, ...dataRows, totalRow],
    },
  };

  return [
    ...buildSectionHeader(
      settings,
      `BẢNG TỔNG HỢP KINH PHÍ CHĂM SÓC SỨC KHỎE BAN ĐẦU (5%) NĂM ${y1}`,
      pageBreakBefore
    ),
    tableBlock,
    buildSignatureFooter(),
  ];
}

function buildThuLaoSection(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  pageBreakBefore: boolean
): Content[] {
  const y1 = ky.namHienTai;
  const t = bundle.thuLao.totals;

  const headerRows: TableCell[][] = [
    [
      th('STT', { rowSpan: 2 }),
      th('Mã ĐV', { rowSpan: 2 }),
      th('Tên đơn vị', { rowSpan: 2 }),
      th('Tổng số thẻ', { rowSpan: 2 }),
      th(`Thực thu năm ${y1}`, { rowSpan: 2 }),
      th('HSD dưới 06 tháng', { colSpan: 2 }),
      {},
      th('HSD 06 đến < 12 tháng', { colSpan: 2 }),
      {},
      th('HSD từ 12 tháng trở lên', { colSpan: 2 }),
      {},
      th('ĐC thù lao (≥ 12T)', { rowSpan: 2 }),
      th(`Thù lao phải chi ${y1}`, { rowSpan: 2 }),
      th('Đã chi', { rowSpan: 2 }),
      th('Còn phải chi', { rowSpan: 2 }),
      th('Ghi chú', { rowSpan: 2 }),
    ],
    [
      {},
      {},
      {},
      {},
      {},
      th('Số thẻ'),
      th('Thực thu'),
      th('Số thẻ'),
      th('Thực thu'),
      th('Số thẻ'),
      th('Thực thu'),
      {},
      {},
      {},
      {},
      {},
    ],
    ['A', 'B', 'C', '1=3+5+7', '2=4+6+8', '3', '4', '5', '6', '7', '8', '9', '10', '11', '12=10-11', '13'].map(
      codeTh
    ),
  ];

  const dataRows: TableCell[][] = bundle.thuLao.rows.map((r) => [
    td(r.stt, 'center'),
    td(r.maDonViMoi ?? '', 'center'),
    td(r.tenDonVi, 'left'),
    td(fmt(r.tongSoThe, settings), 'right', true),
    td(fmt(r.tongThucThu, settings), 'right', true),
    td(fmt(r.duoi6The, settings), 'right'),
    td(fmt(r.duoi6Tien, settings), 'right'),
    td(fmt(r.tu6Den11The, settings), 'right'),
    td(fmt(r.tu6Den11Tien, settings), 'right'),
    td(fmt(r.tu12The, settings), 'right'),
    td(fmt(r.tu12Tien, settings), 'right'),
    td(fmt(r.dieuChinh12Thang, settings), 'right'),
    td(fmt(r.phaiChi, settings), 'right', true),
    td(fmt(r.daChi, settings), 'right'),
    td(fmt(r.conPhaiChi, settings), 'right', true),
    td(r.ghiChu, 'left'),
  ]);

  const totalRow: TableCell[] = [
    { text: 'Tổng cộng', colSpan: 3, alignment: 'center', bold: true, fillColor: '#f1f5f9' },
    {},
    {},
    td(fmt(t.tongSoThe, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tongThucThu, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.duoi6The, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.duoi6Tien, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tu6Den11The, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tu6Den11Tien, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tu12The, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.tu12Tien, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.dieuChinh12Thang, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.phaiChi, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.daChi, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.conPhaiChi, settings), 'right', true, '#f1f5f9'),
    td('', 'left', true, '#f1f5f9'),
  ];

  const tableBlock: ContentTable = {
    layout: TABLE_LAYOUT,
    fontSize: 6.5,
    table: {
      headerRows: 3,
      dontBreakRows: true,
      widths: [18, 42, '*', 36, 48, 32, 46, 32, 46, 32, 46, 42, 48, 46, 48, 48],
      body: [...headerRows, ...dataRows, totalRow],
    },
  };

  return [
    ...buildSectionHeader(
      settings,
      `BẢNG TỔNG HỢP CHI THÙ LAO ĐỐI TƯỢNG HỌC SINH, SINH VIÊN NĂM ${y1}`,
      pageBreakBefore
    ),
    tableBlock,
    buildSignatureFooter(),
  ];
}

function buildD11Section(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  pageBreakBefore: boolean
): Content[] {
  const headerRow: TableCell[] = [
    th('STT'),
    th('Mã ĐV'),
    th('Tên đơn vị'),
    th('Chuyên quản'),
    th('Đợt phát sinh'),
    th('Trạng thái'),
    th('Thù lao tính toán'),
    th('Thù lao D11a-TS'),
    th('Thù lao chốt'),
    th('Chênh lệch'),
    th('Nguyên nhân / Thuyết minh'),
  ];

  const dataRows: TableCell[][] =
    bundle.d11Reconcile.length === 0
      ? [
          [
            { text: 'Không có đợt chênh lệch D11a-TS.', colSpan: 11, alignment: 'center' },
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
          ],
        ]
      : bundle.d11Reconcile.map((r, idx) => [
          td(idx + 1, 'center'),
          td(r.maDonViMoi ?? '', 'center'),
          td(r.tenDonVi, 'left'),
          td(r.chuyenQuan ?? '', 'center'),
          td(r.dotGocD11 ?? r.dotKey, 'center'),
          td(D11_STATUS_TEXT[r.status], 'left'),
          td(fmt(r.thuLaoTinhToan, settings), 'right'),
          td(fmt(r.thuLaoD11, settings), 'right'),
          td(fmt(r.thuLaoChot, settings), 'right', true),
          td(fmt(r.chenhLech, settings), 'right', true),
          td([r.nguyenNhan, r.thuyetMinh].filter(Boolean).join(' — '), 'left'),
        ]);

  const tableBlock: ContentTable = {
    layout: TABLE_LAYOUT,
    fontSize: 7.5,
    table: {
      headerRows: 1,
      dontBreakRows: true,
      widths: [22, 48, 120, 56, 58, 78, 56, 56, 56, 56, '*'],
      body: [headerRow, ...dataRows],
    },
  };

  return [
    ...buildSectionHeader(
      settings,
      `BÁO CÁO CHI TIẾT ĐỐI CHIẾU 2 CHIỀU D11a-TS NĂM ${ky.namHienTai}`,
      pageBreakBefore
    ),
    tableBlock,
    buildSignatureFooter(),
  ];
}

function buildC12Section(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  pageBreakBefore: boolean
): Content[] {
  const thangKt = bundle.c12Reconcile[0]?.thangKt ?? 12;
  const headerRow: TableCell[] = [
    th('STT'),
    th('Mã ĐV'),
    th('Tên đơn vị'),
    th('Chuyên quản'),
    th('Tháng KT'),
    th('Thẻ còn HSD'),
    th('Số thẻ C12-TS'),
    th('Chênh lệch thẻ'),
    th('Tiền còn lại sau KT'),
    th('Số dư tiền C12-TS'),
    th('Chênh lệch tiền'),
    th('Kết quả'),
  ];

  const dataRows: TableCell[][] =
    bundle.c12Reconcile.length === 0
      ? [
          [
            { text: 'Chưa có dữ liệu đơn vị.', colSpan: 12, alignment: 'center' },
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
            {},
          ],
        ]
      : bundle.c12Reconcile.map((r) => [
          td(r.stt, 'center'),
          td(r.maDonViMoi ?? '', 'center'),
          td(r.tenDonVi, 'left'),
          td(r.chuyenQuan ?? '', 'center'),
          td(r.thangKt, 'center'),
          td(fmt(r.soTheConHsd, settings), 'right'),
          td(r.c12SoThe !== null ? fmt(r.c12SoThe, settings) : '-', 'right'),
          td(r.chenhLechThe !== null ? fmt(r.chenhLechThe, settings) : '-', 'right', true),
          td(fmt(r.tongTienConLai, settings), 'right'),
          td(r.c12SoDuCuoiKy !== null ? fmt(r.c12SoDuCuoiKy, settings) : '-', 'right'),
          td(r.chenhLech !== null ? fmt(r.chenhLech, settings) : '-', 'right', true),
          td(
            r.datYeuCau === null
              ? 'Chưa import C12-TS'
              : r.datYeuCau
                ? 'Đạt yêu cầu'
                : 'Còn chênh lệch',
            'center'
          ),
        ]);

  const tableBlock: ContentTable = {
    layout: TABLE_LAYOUT,
    fontSize: 7.5,
    table: {
      headerRows: 1,
      dontBreakRows: true,
      widths: [22, 48, '*', 56, 32, 48, 48, 48, 62, 62, 62, 72],
      body: [headerRow, ...dataRows],
    },
  };

  return [
    ...buildSectionHeader(
      settings,
      `BÁO CÁO TỔNG HỢP ĐỐI CHIẾU C12-TS THÁNG ${thangKt}/${ky.namHienTai}`,
      pageBreakBefore
    ),
    tableBlock,
    buildSignatureFooter(),
  ];
}

function buildReviewStatusSection(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings,
  pageBreakBefore: boolean
): Content[] {
  const thangKt = bundle.c12Reconcile[0]?.thangKt ?? 12;
  const t = bundle.reviewStatusBySpecialist.totals;

  const headerRows: TableCell[][] = [
    [
      th('STT', { rowSpan: 2 }),
      th('Chuyên quản', { rowSpan: 2 }),
      th('Tổng số ĐV', { rowSpan: 2 }),
      th('Đang rà soát', { colSpan: 5 }),
      {},
      {},
      {},
      {},
      th('Chờ duyệt', { rowSpan: 2 }),
      th('Đã chốt khóa', { rowSpan: 2 }),
      th('Tỷ lệ duyệt/khóa', { rowSpan: 2 }),
    ],
    [
      {},
      {},
      {},
      th('Tổng đang rà soát'),
      th('ĐV còn lệch / chưa TM'),
      th('Lệch UNC'),
      th(`Lệch C12 (T${thangKt})`),
      th('Chưa TM D11a-TS'),
      {},
      {},
      {},
    ],
  ];

  const dataRows: TableCell[][] = bundle.reviewStatusBySpecialist.rows.map((r) => {
    const cqLabel = r.hoTen ? `${r.chuyenQuan} (${r.hoTen})` : r.chuyenQuan;
    return [
      td(r.stt, 'center'),
      td(cqLabel, 'left'),
      td(fmt(r.tongDonVi, settings), 'right', true),
      td(fmt(r.dangRaSoat, settings), 'right', true),
      td(fmt(r.dangRaSoatConVanDe, settings), 'right', true),
      td(fmt(r.dangRaSoatLechUnc, settings), 'right'),
      td(fmt(r.dangRaSoatLechC12, settings), 'right'),
      td(fmt(r.dangRaSoatChuaTmD11, settings), 'right'),
      td(fmt(r.choDuyet, settings), 'right'),
      td(fmt(r.daChotKhoa, settings), 'right'),
      td(`${r.tyLeHoanThanh}%`, 'right', true),
    ];
  });

  const totalRow: TableCell[] = [
    { text: 'Tổng cộng', colSpan: 2, alignment: 'center', bold: true, fillColor: '#f1f5f9' },
    {},
    td(fmt(t.tongDonVi, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.dangRaSoat, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.dangRaSoatConVanDe, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.dangRaSoatLechUnc, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.dangRaSoatLechC12, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.dangRaSoatChuaTmD11, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.choDuyet, settings), 'right', true, '#f1f5f9'),
    td(fmt(t.daChotKhoa, settings), 'right', true, '#f1f5f9'),
    td(`${t.tyLeHoanThanh}%`, 'right', true, '#f1f5f9'),
  ];

  const tableBlock: ContentTable = {
    layout: TABLE_LAYOUT,
    fontSize: 8,
    table: {
      headerRows: 2,
      dontBreakRows: true,
      widths: [26, '*', 56, 62, 68, 54, 58, 66, 56, 62, 64],
      body: [...headerRows, ...dataRows, totalRow],
    },
  };

  return [
    ...buildSectionHeader(
      settings,
      `THỐNG KÊ TÌNH TRẠNG RÀ SOÁT ĐƠN VỊ THEO CHUYÊN QUẢN NĂM ${ky.namHienTai}`,
      pageBreakBefore
    ),
    tableBlock,
    buildSignatureFooter(),
  ];
}

export function buildReportPdfDocDefinition(
  target: ReportExportTarget,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): TDocumentDefinitions {
  const content: Content[] = [];
  const pushSection = (builder: (pageBreak: boolean) => Content[]) => {
    content.push(...builder(content.length > 0));
  };

  if (target === 'all' || target === 'bangtach') {
    pushSection((pb) => buildBangTachSection(bundle, ky, settings, pb));
  }
  if (target === 'all' || target === 'csskbd') {
    pushSection((pb) => buildCsskbdSection(bundle, ky, settings, pb));
  }
  if (target === 'all' || target === 'thulao') {
    pushSection((pb) => buildThuLaoSection(bundle, ky, settings, pb));
  }
  if (target === 'all' || target === 'd11') {
    pushSection((pb) => buildD11Section(bundle, ky, settings, pb));
  }
  if (target === 'all' || target === 'c12') {
    pushSection((pb) => buildC12Section(bundle, ky, settings, pb));
  }
  if (target === 'all' || target === 'tinhtrang') {
    pushSection((pb) => buildReviewStatusSection(bundle, ky, settings, pb));
  }

  return {
    pageSize: 'A4',
    pageOrientation: 'landscape',
    pageMargins: [16, 20, 16, 24],
    defaultStyle: {
      font: 'Roboto',
      fontSize: 8,
      color: '#0f172a',
    },
    styles: {
      tableHeader: {
        bold: true,
        color: '#0f172a',
      },
      tableCode: {
        bold: true,
        color: '#475569',
      },
    },
    footer: (currentPage: number, pageCount: number) => ({
      text: `Trang ${currentPage} / ${pageCount}`,
      alignment: 'right',
      fontSize: 8,
      color: '#64748b',
      margin: [0, 6, 16, 0],
    }),
    content,
  };
}

function resolveVfs(mod: unknown): Record<string, string> | undefined {
  if (!mod || typeof mod !== 'object') return undefined;
  const m = mod as Record<string, unknown>;
  const candidates: unknown[] = [
    (m.pdfMake as Record<string, unknown> | undefined)?.vfs,
    ((m.default as Record<string, unknown> | undefined)?.pdfMake as Record<string, unknown> | undefined)?.vfs,
    m.default,
    m,
  ];
  for (const c of candidates) {
    if (c && typeof c === 'object' && 'Roboto-Regular.ttf' in (c as Record<string, unknown>)) {
      return c as Record<string, string>;
    }
  }
  return undefined;
}

export async function createPdfMakeInstance() {
  const [pdfMakeMod, vfsFontsMod] = await Promise.all([
    import('pdfmake/build/pdfmake'),
    import('pdfmake/build/vfs_fonts'),
  ]);
  const pdfMake = ((pdfMakeMod as { default?: unknown }).default ?? pdfMakeMod) as {
    vfs?: Record<string, string>;
    addVirtualFileSystem?: (vfs: Record<string, string>) => void;
    createPdf: (docDefinition: TDocumentDefinitions) => {
      download: (fileName: string) => void;
      getBuffer: (cb: (buffer: Uint8Array) => void) => void;
    };
  };
  const vfs = resolveVfs(vfsFontsMod);
  if (vfs) {
    if (typeof pdfMake.addVirtualFileSystem === 'function') {
      pdfMake.addVirtualFileSystem(vfs);
    } else {
      pdfMake.vfs = vfs;
    }
  }
  return pdfMake;
}

export async function exportReportPdf(
  target: ReportExportTarget,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): Promise<void> {
  const pdfMake = await createPdfMakeInstance();
  const docDef = buildReportPdfDocDefinition(target, bundle, ky, settings);
  const fileName =
    target === 'all'
      ? `Tong_hop_6_bao_cao_HSSV_${ky.maKy}.pdf`
      : `Bao_cao_${target}_HSSV_${ky.maKy}.pdf`;
  pdfMake.createPdf(docDef).download(fileName);
}
