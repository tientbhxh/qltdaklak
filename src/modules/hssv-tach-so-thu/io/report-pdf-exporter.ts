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

function escapeHtml(raw: string | number | null | undefined): string {
  return String(raw ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function fmt(val: number, settings: SystemSettings): string {
  return formatCurrency(val, settings.thousandSeparator);
}

function buildSectionHeader(settings: SystemSettings, title: string): string {
  const now = new Date();
  const dateStr = `Ngày ${String(now.getDate()).padStart(2, '0')} tháng ${String(now.getMonth() + 1).padStart(2, '0')} năm ${now.getFullYear()}`;
  return `
    <div class="agency-header">
      <div class="agency-left">
        <div class="org-name">${escapeHtml(settings.organizationName)}</div>
        <div class="dept-name">${escapeHtml(settings.departmentName)}</div>
      </div>
      <div class="agency-right">
        <div class="nation">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div>
        <div class="motto">Độc lập - Tự do - Hạnh phúc</div>
      </div>
    </div>
    <h1 class="report-title">${escapeHtml(title)}</h1>
    <div class="report-date">${dateStr}</div>
  `;
}

function buildSignatureFooter(): string {
  return `
    <div class="signature-block">
      <div class="sig-col">
        <div class="sig-title">NGƯỜI LẬP BIỂU</div>
        <div class="sig-note">(Ký, ghi rõ họ tên)</div>
      </div>
      <div class="sig-col">
        <div class="sig-title">TRƯỞNG PHÒNG / LÃNH ĐẠO DUYỆT</div>
        <div class="sig-note">(Ký, ghi rõ họ tên)</div>
      </div>
    </div>
  `;
}

function buildBangTachHtml(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;
  const t = bundle.bangTach.totals;

  const rowsHtml = bundle.bangTach.rows
    .map(
      (r) => `
      <tr>
        <td class="c">${r.stt}</td>
        <td class="c mono">${escapeHtml(r.maDonViMoi ?? '')}</td>
        <td class="l">${escapeHtml(r.tenDonVi)}</td>
        <td class="r b">${fmt(r.tongSoThe, settings)}</td>
        <td class="r">${fmt(r.theY1, settings)}</td>
        <td class="r">${fmt(r.theY2, settings)}</td>
        <td class="r b">${fmt(r.tongThucThu, settings)}</td>
        <td class="r">${fmt(r.thucThuY1, settings)}</td>
        <td class="r">${fmt(r.thucThuY2, settings)}</td>
        <td class="r">${fmt(r.tongHoanTra, settings)}</td>
        <td class="r">${fmt(r.hoanTraY1, settings)}</td>
        <td class="r">${fmt(r.hoanTraY2, settings)}</td>
        <td class="r b">${fmt(r.sauTruHoanTra, settings)}</td>
        <td class="r">${fmt(r.hssvDongY1, settings)}</td>
        <td class="r">${fmt(r.hssvDongY2, settings)}</td>
        <td class="r">${fmt(r.nsHoTroY1, settings)}</td>
        <td class="r">${fmt(r.nsHoTroY2, settings)}</td>
      </tr>`
    )
    .join('');

  return `
    ${buildSectionHeader(settings, `BẢNG TÁCH SỐ THU ĐỐI TƯỢNG HỌC SINH, SINH VIÊN KỲ BÁO CÁO NĂM ${y1}`)}
    <table>
      <thead>
        <tr>
          <th rowspan="2">STT</th>
          <th rowspan="2">Mã ĐV</th>
          <th rowspan="2" style="min-width:130px;">Tên đơn vị</th>
          <th rowspan="2">Tổng số thẻ</th>
          <th colspan="2">Trong đó</th>
          <th rowspan="2">Số tiền thực thu năm ${y1}</th>
          <th colspan="2">Trong đó</th>
          <th rowspan="2">Thoái thu trong năm</th>
          <th colspan="2">Trong đó</th>
          <th rowspan="2">Số tiền sau khi trừ thoái thu</th>
          <th colspan="2">Trong đó</th>
          <th colspan="2">NSNN hỗ trợ</th>
        </tr>
        <tr>
          <th>Năm ${y1}</th>
          <th>Năm ${y2}</th>
          <th>Thu cho HSD ${y1}</th>
          <th>Thu cho HSD ${y2}</th>
          <th>HSD ${y1}</th>
          <th>HSD ${y2}</th>
          <th>Thu cho HSD ${y1}</th>
          <th>Thu cho HSD ${y2}</th>
          <th>HSD ${y1}</th>
          <th>HSD ${y2}</th>
        </tr>
        <tr class="col-code">
          ${['A', 'B', 'C', '1=2+3', '2', '3', '4=5+6', '5', '6', '7=8+9', '8', '9', '10=4-7=11+12', '11', '12', '13', '14']
            .map((c) => `<th>${c}</th>`)
            .join('')}
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
        <tr class="total-row">
          <td colspan="3" class="c">Tổng cộng</td>
          <td class="r">${fmt(t.tongSoThe, settings)}</td>
          <td class="r">${fmt(t.theY1, settings)}</td>
          <td class="r">${fmt(t.theY2, settings)}</td>
          <td class="r">${fmt(t.tongThucThu, settings)}</td>
          <td class="r">${fmt(t.thucThuY1, settings)}</td>
          <td class="r">${fmt(t.thucThuY2, settings)}</td>
          <td class="r">${fmt(t.tongHoanTra, settings)}</td>
          <td class="r">${fmt(t.hoanTraY1, settings)}</td>
          <td class="r">${fmt(t.hoanTraY2, settings)}</td>
          <td class="r">${fmt(t.sauTruHoanTra, settings)}</td>
          <td class="r">${fmt(t.hssvDongY1, settings)}</td>
          <td class="r">${fmt(t.hssvDongY2, settings)}</td>
          <td class="r">${fmt(t.nsHoTroY1, settings)}</td>
          <td class="r">${fmt(t.nsHoTroY2, settings)}</td>
        </tr>
      </tbody>
    </table>
    ${buildSignatureFooter()}
  `;
}

function buildCsskbdHtml(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const y1 = ky.namHienTai;
  const y2 = ky.namSau;
  const t = bundle.csskbd.totals;

  const rowsHtml = bundle.csskbd.rows
    .map(
      (r) => `
      <tr>
        <td class="c">${r.stt}</td>
        <td class="c mono">${escapeHtml(r.maDonViMoi ?? '')}</td>
        <td class="l">${escapeHtml(r.tenDonVi)}</td>
        <td class="r">${fmt(r.cot1DtNamTruoc, settings)}</td>
        <td class="r">${fmt(r.cot2NsNamTruoc, settings)}</td>
        <td class="r">${fmt(r.cot3DtNamNayY1, settings)}</td>
        <td class="r">${fmt(r.cot4NsNamNayY1, settings)}</td>
        <td class="r">${fmt(r.cot5DtNamNayY2, settings)}</td>
        <td class="r">${fmt(r.cot6NsNamNayY2, settings)}</td>
        <td class="r">${fmt(r.cot7PhaiTrichChuan, settings)}</td>
        <td class="c b">${r.cot7aSoThang}</td>
        <td class="r">${fmt(r.cot7bCanCuTrich, settings)}</td>
        <td class="r b">${fmt(r.cot7cSauDieuChinh, settings)}</td>
        <td class="r">${fmt(r.cot8TreEmNoiTinh, settings)}</td>
        <td class="r">${fmt(r.cot9TreEmNgoaiTinh, settings)}</td>
        <td class="r">${fmt(r.cot10KhacNoiTinh, settings)}</td>
        <td class="r">${fmt(r.cot11KhacNgoaiTinh, settings)}</td>
        <td class="r b">${fmt(r.cot12TongPhaiTrich, settings)}</td>
        <td class="r">${fmt(r.cot13DaTrich, settings)}</td>
        <td class="r b">${fmt(r.cot14ConPhaiTrich, settings)}</td>
        <td class="l">${escapeHtml(r.cot15GhiChu)}</td>
      </tr>`
    )
    .join('');

  return `
    ${buildSectionHeader(settings, `BẢNG TỔNG HỢP KINH PHÍ CHĂM SÓC SỨC KHỎE BAN ĐẦU (5%) NĂM ${y1}`)}
    <table class="dense-table">
      <thead>
        <tr>
          <th rowspan="3">STT</th>
          <th rowspan="3">Mã ĐV</th>
          <th rowspan="3" style="min-width:110px;">Tên đơn vị</th>
          <th colspan="2">Số thu ${y1 - 1} cho HSD ${y1}</th>
          <th colspan="2">Số thu ${y1} cho HSD ${y1}</th>
          <th colspan="2">Số thu ${y1} cho HSD ${y2}</th>
          <th rowspan="3">Số phải trích CSSKBĐ tại trường</th>
          <th colspan="3">Điều chỉnh theo số tháng đủ ĐK</th>
          <th colspan="4">Số phải trích cho HSSV đối tượng khác</th>
          <th rowspan="3">Tổng phải trích năm ${y1}</th>
          <th rowspan="3">Số đã trích</th>
          <th rowspan="3">Số còn phải trích</th>
          <th rowspan="3">Ghi chú</th>
        </tr>
        <tr>
          <th rowspan="2">ĐT đóng</th>
          <th rowspan="2">NSNN</th>
          <th rowspan="2">ĐT đóng</th>
          <th rowspan="2">NSNN</th>
          <th rowspan="2">ĐT đóng</th>
          <th rowspan="2">NSNN</th>
          <th rowspan="2">Tháng ĐK</th>
          <th rowspan="2">Căn cứ trích</th>
          <th rowspan="2">Sau ĐC</th>
          <th colspan="2">Trẻ em</th>
          <th colspan="2">ĐT khác</th>
        </tr>
        <tr>
          <th>Nội tỉnh</th>
          <th>Ngoại tỉnh</th>
          <th>Nội tỉnh</th>
          <th>Ngoại tỉnh</th>
        </tr>
        <tr class="col-code">
          ${['A', 'B', 'C', '1', '2', '3', '4', '5', '6', '7=(1+2+3+4)*5%', '7a', '7b', '7c', '8', '9', '10', '11', '12=7c+8+9+10+11', '13', '14=12-13', '15']
            .map((c) => `<th>${c}</th>`)
            .join('')}
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
        <tr class="total-row">
          <td colspan="3" class="c">Tổng cộng</td>
          <td class="r">${fmt(t.cot1DtNamTruoc, settings)}</td>
          <td class="r">${fmt(t.cot2NsNamTruoc, settings)}</td>
          <td class="r">${fmt(t.cot3DtNamNayY1, settings)}</td>
          <td class="r">${fmt(t.cot4NsNamNayY1, settings)}</td>
          <td class="r">${fmt(t.cot5DtNamNayY2, settings)}</td>
          <td class="r">${fmt(t.cot6NsNamNayY2, settings)}</td>
          <td class="r">${fmt(t.cot7PhaiTrichChuan, settings)}</td>
          <td class="c"></td>
          <td class="r">${fmt(t.cot7bCanCuTrich, settings)}</td>
          <td class="r">${fmt(t.cot7cSauDieuChinh, settings)}</td>
          <td class="r">${fmt(t.cot8TreEmNoiTinh, settings)}</td>
          <td class="r">${fmt(t.cot9TreEmNgoaiTinh, settings)}</td>
          <td class="r">${fmt(t.cot10KhacNoiTinh, settings)}</td>
          <td class="r">${fmt(t.cot11KhacNgoaiTinh, settings)}</td>
          <td class="r">${fmt(t.cot12TongPhaiTrich, settings)}</td>
          <td class="r">${fmt(t.cot13DaTrich, settings)}</td>
          <td class="r">${fmt(t.cot14ConPhaiTrich, settings)}</td>
          <td></td>
        </tr>
      </tbody>
    </table>
    ${buildSignatureFooter()}
  `;
}

function buildThuLaoHtml(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const y1 = ky.namHienTai;
  const t = bundle.thuLao.totals;

  const rowsHtml = bundle.thuLao.rows
    .map(
      (r) => `
      <tr>
        <td class="c">${r.stt}</td>
        <td class="c mono">${escapeHtml(r.maDonViMoi ?? '')}</td>
        <td class="l">${escapeHtml(r.tenDonVi)}</td>
        <td class="r b">${fmt(r.tongSoThe, settings)}</td>
        <td class="r b">${fmt(r.tongThucThu, settings)}</td>
        <td class="r">${fmt(r.duoi6The, settings)}</td>
        <td class="r">${fmt(r.duoi6Tien, settings)}</td>
        <td class="r">${fmt(r.tu6Den11The, settings)}</td>
        <td class="r">${fmt(r.tu6Den11Tien, settings)}</td>
        <td class="r">${fmt(r.tu12The, settings)}</td>
        <td class="r">${fmt(r.tu12Tien, settings)}</td>
        <td class="r">${fmt(r.dieuChinh12Thang, settings)}</td>
        <td class="r b">${fmt(r.phaiChi, settings)}</td>
        <td class="r">${fmt(r.daChi, settings)}</td>
        <td class="r b">${fmt(r.conPhaiChi, settings)}</td>
        <td class="l">${escapeHtml(r.ghiChu)}</td>
      </tr>`
    )
    .join('');

  return `
    ${buildSectionHeader(settings, `BẢNG TỔNG HỢP CHI THÙ LAO ĐỐI TƯỢNG HỌC SINH, SINH VIÊN NĂM ${y1}`)}
    <table>
      <thead>
        <tr>
          <th rowspan="2">STT</th>
          <th rowspan="2">Mã ĐV</th>
          <th rowspan="2" style="min-width:130px;">Tên đơn vị</th>
          <th rowspan="2">Tổng số thẻ</th>
          <th rowspan="2">Số tiền thực thu năm ${y1}</th>
          <th colspan="2">HSD dưới 06 tháng</th>
          <th colspan="2">HSD từ 06 đến dưới 12 tháng</th>
          <th colspan="2">HSD từ 12 tháng trở lên</th>
          <th rowspan="2">Điều chỉnh thù lao (≥ 12 tháng)</th>
          <th rowspan="2">Thù lao phải chi năm ${y1}</th>
          <th rowspan="2">Thù lao đã chi</th>
          <th rowspan="2">Thù lao còn phải chi</th>
          <th rowspan="2">Ghi chú</th>
        </tr>
        <tr>
          <th>Số thẻ</th>
          <th>Thực thu</th>
          <th>Số thẻ</th>
          <th>Thực thu</th>
          <th>Số thẻ</th>
          <th>Thực thu</th>
        </tr>
        <tr class="col-code">
          ${['A', 'B', 'C', '1=3+5+7', '2=4+6+8', '3', '4', '5', '6', '7', '8', '9', '10=(4*2,1%)+(6*2,52%)+(8*2,8%)+9', '11', '12=10-11', '13']
            .map((c) => `<th>${c}</th>`)
            .join('')}
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
        <tr class="total-row">
          <td colspan="3" class="c">Tổng cộng</td>
          <td class="r">${fmt(t.tongSoThe, settings)}</td>
          <td class="r">${fmt(t.tongThucThu, settings)}</td>
          <td class="r">${fmt(t.duoi6The, settings)}</td>
          <td class="r">${fmt(t.duoi6Tien, settings)}</td>
          <td class="r">${fmt(t.tu6Den11The, settings)}</td>
          <td class="r">${fmt(t.tu6Den11Tien, settings)}</td>
          <td class="r">${fmt(t.tu12The, settings)}</td>
          <td class="r">${fmt(t.tu12Tien, settings)}</td>
          <td class="r">${fmt(t.dieuChinh12Thang, settings)}</td>
          <td class="r">${fmt(t.phaiChi, settings)}</td>
          <td class="r">${fmt(t.daChi, settings)}</td>
          <td class="r">${fmt(t.conPhaiChi, settings)}</td>
          <td></td>
        </tr>
      </tbody>
    </table>
    ${buildSignatureFooter()}
  `;
}

function buildD11Html(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const rowsHtml =
    bundle.d11Reconcile.length === 0
      ? `<tr><td colspan="11" class="c">Không có đợt chênh lệch D11a-TS.</td></tr>`
      : bundle.d11Reconcile
          .map(
            (r, idx) => `
      <tr>
        <td class="c">${idx + 1}</td>
        <td class="c mono">${escapeHtml(r.maDonViMoi ?? '')}</td>
        <td class="l">${escapeHtml(r.tenDonVi)}</td>
        <td class="c">${escapeHtml(r.chuyenQuan ?? '')}</td>
        <td class="c mono">${escapeHtml(r.dotGocD11 ?? r.dotKey)}</td>
        <td class="l">${escapeHtml(D11_STATUS_TEXT[r.status])}</td>
        <td class="r">${fmt(r.thuLaoTinhToan, settings)}</td>
        <td class="r">${fmt(r.thuLaoD11, settings)}</td>
        <td class="r b">${fmt(r.thuLaoChot, settings)}</td>
        <td class="r b">${fmt(r.chenhLech, settings)}</td>
        <td class="l">${escapeHtml([r.nguyenNhan, r.thuyetMinh].filter(Boolean).join(' — '))}</td>
      </tr>`
          )
          .join('');

  return `
    ${buildSectionHeader(settings, `BÁO CÁO CHI TIẾT ĐỐI CHIẾU 2 CHIỀU D11a-TS NĂM ${ky.namHienTai}`)}
    <table>
      <thead>
        <tr>
          <th>STT</th>
          <th>Mã ĐV</th>
          <th>Tên đơn vị</th>
          <th>Chuyên quản</th>
          <th>Đợt phát sinh</th>
          <th>Trạng thái</th>
          <th>Thù lao tính toán</th>
          <th>Thù lao D11a-TS</th>
          <th>Thù lao chốt</th>
          <th>Chênh lệch</th>
          <th>Nguyên nhân / Thuyết minh</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
      </tbody>
    </table>
    ${buildSignatureFooter()}
  `;
}

function buildC12Html(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const thangKt = bundle.c12Reconcile[0]?.thangKt ?? 12;
  const rowsHtml = bundle.c12Reconcile
    .map(
      (r) => `
      <tr>
        <td class="c">${r.stt}</td>
        <td class="c mono">${escapeHtml(r.maDonViMoi ?? '')}</td>
        <td class="l">${escapeHtml(r.tenDonVi)}</td>
        <td class="c">${escapeHtml(r.chuyenQuan ?? '')}</td>
        <td class="c">${r.thangKt}</td>
        <td class="r">${fmt(r.soTheConHsd, settings)}</td>
        <td class="r">${r.c12SoThe !== null ? fmt(r.c12SoThe, settings) : '-'}</td>
        <td class="r b">${r.chenhLechThe !== null ? fmt(r.chenhLechThe, settings) : '-'}</td>
        <td class="r">${fmt(r.tongTienConLai, settings)}</td>
        <td class="r">${r.c12SoDuCuoiKy !== null ? fmt(r.c12SoDuCuoiKy, settings) : '-'}</td>
        <td class="r b">${r.chenhLech !== null ? fmt(r.chenhLech, settings) : '-'}</td>
        <td class="c">${
          r.datYeuCau === null
            ? 'Chưa import C12-TS'
            : r.datYeuCau
              ? 'Đạt yêu cầu'
              : 'Còn chênh lệch'
        }</td>
      </tr>`
    )
    .join('');

  return `
    ${buildSectionHeader(settings, `BÁO CÁO TỔNG HỢP ĐỐI CHIẾU C12-TS THÁNG ${thangKt}/${ky.namHienTai}`)}
    <table>
      <thead>
        <tr>
          <th>STT</th>
          <th>Mã ĐV</th>
          <th>Tên đơn vị</th>
          <th>Chuyên quản</th>
          <th>Tháng KT</th>
          <th>Thẻ còn HSD</th>
          <th>Số thẻ C12-TS</th>
          <th>Chênh lệch thẻ</th>
          <th>Tiền còn lại sau KT</th>
          <th>Số dư tiền C12-TS</th>
          <th>Chênh lệch tiền</th>
          <th>Kết quả</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
      </tbody>
    </table>
    ${buildSignatureFooter()}
  `;
}

function buildReviewStatusHtml(
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const thangKt = bundle.c12Reconcile[0]?.thangKt ?? 12;
  const t = bundle.reviewStatusBySpecialist.totals;

  const rowsHtml = bundle.reviewStatusBySpecialist.rows
    .map((r) => {
      const cqLabel = r.hoTen ? `${r.chuyenQuan} (${r.hoTen})` : r.chuyenQuan;
      return `
      <tr>
        <td class="c">${r.stt}</td>
        <td class="l">${escapeHtml(cqLabel)}</td>
        <td class="r b">${fmt(r.tongDonVi, settings)}</td>
        <td class="r b">${fmt(r.dangRaSoat, settings)}</td>
        <td class="r b">${fmt(r.dangRaSoatConVanDe, settings)}</td>
        <td class="r">${fmt(r.dangRaSoatLechUnc, settings)}</td>
        <td class="r">${fmt(r.dangRaSoatLechC12, settings)}</td>
        <td class="r">${fmt(r.dangRaSoatChuaTmD11, settings)}</td>
        <td class="r">${fmt(r.choDuyet, settings)}</td>
        <td class="r">${fmt(r.daChotKhoa, settings)}</td>
        <td class="r b">${r.tyLeHoanThanh}%</td>
      </tr>`;
    })
    .join('');

  return `
    ${buildSectionHeader(settings, `THỐNG KÊ TÌNH TRẠNG RÀ SOÁT ĐƠN VỊ THEO CHUYÊN QUẢN NĂM ${ky.namHienTai}`)}
    <table>
      <thead>
        <tr>
          <th rowspan="2">STT</th>
          <th rowspan="2">Chuyên quản</th>
          <th rowspan="2">Tổng số ĐV</th>
          <th colspan="5">Đang rà soát</th>
          <th rowspan="2">Chờ duyệt</th>
          <th rowspan="2">Đã chốt khóa</th>
          <th rowspan="2">Tỷ lệ duyệt/khóa</th>
        </tr>
        <tr>
          <th>Tổng đang rà soát</th>
          <th>ĐV còn lệch / chưa TM</th>
          <th>Lệch UNC</th>
          <th>Lệch C12 (T${thangKt})</th>
          <th>Chưa TM D11a-TS</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
        <tr class="total-row">
          <td colspan="2" class="c">Tổng cộng</td>
          <td class="r">${fmt(t.tongDonVi, settings)}</td>
          <td class="r">${fmt(t.dangRaSoat, settings)}</td>
          <td class="r">${fmt(t.dangRaSoatConVanDe, settings)}</td>
          <td class="r">${fmt(t.dangRaSoatLechUnc, settings)}</td>
          <td class="r">${fmt(t.dangRaSoatLechC12, settings)}</td>
          <td class="r">${fmt(t.dangRaSoatChuaTmD11, settings)}</td>
          <td class="r">${fmt(t.choDuyet, settings)}</td>
          <td class="r">${fmt(t.daChotKhoa, settings)}</td>
          <td class="r">${t.tyLeHoanThanh}%</td>
        </tr>
      </tbody>
    </table>
    ${buildSignatureFooter()}
  `;
}

export function buildReportPrintHtml(
  target: ReportExportTarget,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): string {
  const sections: string[] = [];
  if (target === 'all' || target === 'bangtach') sections.push(buildBangTachHtml(bundle, ky, settings));
  if (target === 'all' || target === 'csskbd') sections.push(buildCsskbdHtml(bundle, ky, settings));
  if (target === 'all' || target === 'thulao') sections.push(buildThuLaoHtml(bundle, ky, settings));
  if (target === 'all' || target === 'd11') sections.push(buildD11Html(bundle, ky, settings));
  if (target === 'all' || target === 'c12') sections.push(buildC12Html(bundle, ky, settings));
  if (target === 'all' || target === 'tinhtrang') sections.push(buildReviewStatusHtml(bundle, ky, settings));

  const docTitle =
    target === 'all'
      ? `Tong_hop_6_bao_cao_HSSV_${ky.maKy}`
      : `Bao_cao_${target}_HSSV_${ky.maKy}`;

  const bodyHtml = sections
    .map((sec, idx) => `<section class="report-section${idx > 0 ? ' page-break' : ''}">${sec}</section>`)
    .join('\n');

  return `<!doctype html>
<html lang="vi">
<head>
  <meta charset="utf-8" />
  <title>${escapeHtml(docTitle)}</title>
  <style>
    @page {
      size: A4 landscape;
      margin: 8mm 10mm;
    }
    * {
      box-sizing: border-box;
    }
    body {
      font-family: "Times New Roman", Times, serif;
      font-size: 9pt;
      color: #0f172a;
      margin: 0;
      padding: 0;
      background: #ffffff;
    }
    .report-section.page-break {
      page-break-before: always;
      break-before: page;
    }
    .agency-header {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      margin-bottom: 8px;
      font-size: 9.5pt;
    }
    .agency-left {
      text-align: left;
    }
    .agency-right {
      text-align: center;
    }
    .org-name, .dept-name, .nation, .motto {
      font-weight: bold;
    }
    .motto {
      text-decoration: underline;
    }
    .report-title {
      text-align: center;
      font-size: 11.5pt;
      font-weight: bold;
      margin: 8px 0 2px;
      text-transform: uppercase;
    }
    .report-date {
      text-align: center;
      font-style: italic;
      font-size: 9pt;
      margin-bottom: 8px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 8pt;
      table-layout: auto;
    }
    table.dense-table {
      font-size: 6.8pt;
    }
    thead {
      display: table-header-group;
    }
    tr {
      break-inside: avoid;
      page-break-inside: avoid;
    }
    th, td {
      border: 0.5pt solid #475569;
      padding: 2.5px 3.5px;
      vertical-align: middle;
    }
    th {
      background-color: #e8f1fa !important;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
      text-align: center;
      font-weight: bold;
    }
    tr.col-code th {
      background-color: #f1f5f9 !important;
      font-size: 7pt;
    }
    tr.total-row td {
      background-color: #f1f5f9 !important;
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
      font-weight: bold;
    }
    .c { text-align: center; }
    .l { text-align: left; }
    .r { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
    .b { font-weight: bold; }
    .mono { font-family: "Courier New", monospace; }
    .signature-block {
      display: flex;
      justify-content: space-around;
      margin-top: 14px;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    .sig-col {
      text-align: center;
      width: 40%;
    }
    .sig-title {
      font-weight: bold;
      font-size: 9pt;
    }
    .sig-note {
      font-style: italic;
      font-size: 8.5pt;
      margin-top: 2px;
    }
  </style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}

export function exportReportPdf(
  target: ReportExportTarget,
  bundle: FiveReportsBundle,
  ky: KyBaoCao,
  settings: SystemSettings
): void {
  const html = buildReportPrintHtml(target, bundle, ky, settings);
  const fileNameHint =
    target === 'all'
      ? `Tong_hop_6_bao_cao_HSSV_${ky.maKy}`
      : `Bao_cao_${target}_HSSV_${ky.maKy}`;

  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  iframe.style.visibility = 'hidden';

  const prevTitle = document.title;
  const cleanup = () => {
    document.title = prevTitle;
    if (iframe.parentNode) {
      iframe.parentNode.removeChild(iframe);
    }
  };

  iframe.onload = () => {
    const win = iframe.contentWindow;
    if (!win) {
      cleanup();
      return;
    }
    document.title = fileNameHint;
    const onAfterPrint = () => {
      win.removeEventListener('afterprint', onAfterPrint);
      cleanup();
    };
    win.addEventListener('afterprint', onAfterPrint);
    // Fallback cleanup in case afterprint does not fire on some browsers
    window.setTimeout(cleanup, 60_000);
    win.focus();
    win.print();
  };

  document.body.appendChild(iframe);
  const doc = iframe.contentDocument;
  if (!doc) {
    cleanup();
    return;
  }
  doc.open();
  doc.write(html);
  doc.close();
}
