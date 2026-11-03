import ExcelJS from 'exceljs';

const moneyFormat = '"Rp" #,##0;[Red]("Rp" #,##0);-';
const dateFormat = 'dd mmm yyyy';
const green = '174B36';
const lightGreen = 'EAF4EC';
const borderColor = 'DDE8DF';

function styleTitle(row, size = 15) {
  row.font = { name: 'Aptos', bold: true, size, color: { argb: `FF${green}` } };
  row.alignment = { vertical: 'middle' };
}
function styleHeader(row) {
  row.height = 28;
  row.eachCell((cell) => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${green}` } };
    cell.font = { name: 'Aptos', bold: true, color: { argb: 'FFFFFFFF' }, size: 10 };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = { bottom: { style: 'thin', color: { argb: 'FFFFFFFF' } } };
  });
}
function addBottomBorders(sheet, startRow, endRow, maxCol) {
  for (let r = startRow; r <= endRow; r += 1) {
    for (let c = 1; c <= maxCol; c += 1) {
      const cell = sheet.getRow(r).getCell(c);
      cell.border = { bottom: { style: 'hair', color: { argb: `FF${borderColor}` } } };
      if (r % 2 === 0) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FBF8' } };
    }
  }
}
function setPage(sheet) {
  sheet.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.25, right: 0.25, top: 0.5, bottom: 0.5, header: 0.2, footer: 0.2 } };
  sheet.headerFooter = { oddFooter: '&LPT. Santani Agro Lestari&C&"Aptos"&8Halaman &P dari &N&RInternal' };
}

export async function exportCommissionWorkbook(data) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Santani Commission Converter';
  wb.subject = 'Laporan komisi dari satu export Accurate';
  wb.created = new Date();

  const detail = wb.addWorksheet('Sheet1 - Detail', { views: [{ state: 'frozen', ySplit: 5 }] });
  detail.mergeCells('A1:L1'); detail.getCell('A1').value = 'PT. SANTANI AGRO LESTARI'; styleTitle(detail.getRow(1), 16);
  detail.mergeCells('A2:L2'); detail.getCell('A2').value = `LAPORAN KOMISI ${data.salesName} · ${data.period.label}`; styleTitle(detail.getRow(2), 12);
  detail.mergeCells('A3:L3'); detail.getCell('A3').value = 'Dasar harga: Total Harga per barang dari export Accurate. Komisi hanya untuk invoice lunas sesuai ketentuan.';
  detail.getCell('A3').font = { italic: true, color: { argb: 'FF617367' }, size: 9 };
  detail.addRow([]);
  detail.addRow(['No.', 'No. Faktur', 'Tgl Faktur', 'Jatuh Tempo', 'Nama Pelanggan', 'Nama Barang', 'Total Harga', 'Tarif Komisi', 'Nilai Komisi', 'Pembayaran', 'Tgl Pelunasan', 'Hari ke Pelunasan']);
  styleHeader(detail.getRow(5));
  const detailRows = [];
  for (const invoice of data.eligibleInvoices) {
    for (const product of invoice.products) {
      detailRows.push([
        detailRows.length + 1, invoice.invoiceNo, invoice.invoiceDate, invoice.dueDate, invoice.customerName,
        product.name, product.totalPrice, product.rate, product.commission, invoice.payment, invoice.paymentDate,
        invoice.eligibility.daysToPay,
      ]);
    }
  }
  detailRows.forEach((row) => detail.addRow(row));
  detail.columns = [7, 16, 15, 15, 34, 48, 20, 14, 19, 20, 16, 16].map((width) => ({ width }));
  for (let r = 6; r <= detail.rowCount; r += 1) {
    [7, 9, 10].forEach((c) => { detail.getRow(r).getCell(c).numFmt = moneyFormat; });
    [3, 4, 11].forEach((c) => { detail.getRow(r).getCell(c).numFmt = dateFormat; });
    detail.getRow(r).getCell(8).numFmt = '0.00%';
    detail.getRow(r).height = 20;
  }
  addBottomBorders(detail, 6, detail.rowCount, 12);
  detail.autoFilter = { from: 'A5', to: 'L5' };
  detail.printTitleRows = '1:5';
  detail.pageSetup.printArea = `A1:L${Math.max(5, detail.rowCount)}`;
  setPage(detail);

  const summary = wb.addWorksheet('Sheet2 - Rekap');
  summary.mergeCells('A1:D1'); summary.getCell('A1').value = 'REKAPITULASI KOMISI SALES'; styleTitle(summary.getRow(1), 16);
  summary.addRows([
    ['Nama Sales', data.salesName],
    ['Periode', data.period.label],
    ['Sumber Data', data.sourceFileName],
    [],
    ['Ringkasan', 'Jumlah', 'Keterangan'],
    ['Total invoice', data.totalInvoices, 'Seluruh invoice dalam export Accurate'],
    ['Invoice eligible', data.eligibleInvoices.length, 'Lunas ≤70 hari dan Azalea yang lunas'],
    ['Invoice terlambat', data.invoices.filter((x) => x.eligibility.status === 'late').length, 'Lunas lebih dari 70 hari, bukan Azalea'],
    ['Invoice belum lunas', data.invoices.filter((x) => x.eligibility.status === 'unpaid').length, 'Belum dibayar 100%'],
    ['Invoice perlu review', data.reviewInvoices.length, 'Tanggal atau data wajib tidak terbaca'],
    ['Baris barang eligible', data.eligibleProductLines, 'Barang pada invoice eligible'],
    ['Total harga barang eligible', data.totalEligibleGoods, 'Dasar perhitungan komisi'],
    ['Komisi tarif 0,05%', data.eligibleInvoices.flatMap((x) => x.products).filter((x) => x.rate === 0.0005).reduce((s, x) => s + x.commission, 0), 'SULPHOS 27, UREON, ZA Cina, KCL, TSP'],
    ['Komisi tarif 0,20%', data.eligibleInvoices.flatMap((x) => x.products).filter((x) => x.rate === 0.002).reduce((s, x) => s + x.commission, 0), 'Produk lainnya'],
    ['TOTAL KOMISI', data.totalCommission, 'Hasil komisi sebelum pengecekan akhir'],
  ]);
  summary.getColumn(1).width = 34; summary.getColumn(2).width = 24; summary.getColumn(3).width = 66; summary.getColumn(4).width = 5;
  styleHeader(summary.getRow(6));
  for (let r = 7; r <= summary.rowCount; r += 1) {
    if (r === 16) summary.getRow(r).font = { bold: true, color: { argb: `FF${green}` } };
    summary.getRow(r).height = 22;
  }
  [13, 14, 15, 16].forEach((r) => { summary.getCell(`B${r}`).numFmt = moneyFormat; });
  summary.getCell('A16').font = { bold: true, size: 12, color: { argb: `FF${green}` } };
  summary.getCell('B16').font = { bold: true, size: 12, color: { argb: `FF${green}` } };
  summary.getRow(16).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEAF4EC' } };
  setPage(summary);

  const validation = wb.addWorksheet('Sheet3 - Validasi', { views: [{ state: 'frozen', ySplit: 4 }] });
  validation.mergeCells('A1:F1'); validation.getCell('A1').value = 'VALIDASI DATA & STATUS INVOICE'; styleTitle(validation.getRow(1), 16);
  validation.mergeCells('A2:F2'); validation.getCell('A2').value = 'Periksa semua baris berstatus Perlu Review sebelum laporan dijadikan final.';
  validation.getCell('A2').font = { italic: true, color: { argb: 'FF8B5A21' }, size: 10 };
  validation.addRow([]);
  validation.addRow(['No. Faktur', 'Nama Pelanggan', 'Nilai Faktur', 'Pembayaran', 'Status', 'Catatan']);
  styleHeader(validation.getRow(4));
  for (const invoice of data.invoices) {
    const statusText = invoice.eligibility.eligible ? (invoice.eligibility.status === 'azalea' ? 'Eligible - Azalea' : 'Eligible') : invoice.eligibility.status === 'review' ? 'Perlu Review' : invoice.eligibility.status === 'late' ? 'Lewat 70 Hari' : 'Belum Lunas';
    const notes = [invoice.eligibility.reason];
    if (invoice.needsPriceReview) notes.push('Rincian barang/harga tidak lengkap');
    if (invoice.products.length && Math.abs(invoice.itemTotal - invoice.invoiceValue) > 1) notes.push(`Total harga barang berbeda dari nilai faktur: ${invoice.itemTotal - invoice.invoiceValue}`);
    validation.addRow([invoice.invoiceNo, invoice.customerName, invoice.invoiceValue, invoice.payment, statusText, notes.join('; ')]);
  }
  validation.columns = [{ width: 17 }, { width: 34 }, { width: 20 }, { width: 20 }, { width: 22 }, { width: 64 }];
  for (let r = 5; r <= validation.rowCount; r += 1) {
    [3, 4].forEach((c) => { validation.getRow(r).getCell(c).numFmt = moneyFormat; });
    validation.getRow(r).height = 20;
  }
  addBottomBorders(validation, 5, validation.rowCount, 6);
  validation.autoFilter = { from: 'A4', to: 'F4' };
  validation.pageSetup.printArea = `A1:F${validation.rowCount}`;
  setPage(validation);

  return wb.xlsx.writeBuffer();
}
