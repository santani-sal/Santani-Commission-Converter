import ExcelJS from 'exceljs';

const moneyFormat = '"Rp" #,##0;[Red]("Rp" #,##0);-';
const dateFormat = 'dd mmm yyyy';
const green = '174B36';
const lightGreen = 'EAF4EC';
const borderColor = 'DDE8DF';
const gridBorder = {
  top: { style: 'thin', color: { argb: 'FF2F4538' } },
  left: { style: 'thin', color: { argb: 'FF2F4538' } },
  bottom: { style: 'thin', color: { argb: 'FF2F4538' } },
  right: { style: 'thin', color: { argb: 'FF2F4538' } },
};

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
function toExcelDate(d) {
  if (!(d instanceof Date) || Number.isNaN(d.getTime())) return null;
  return new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
}

function setPage(sheet, salesName = '') {
  sheet.pageSetup = { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: 0.25, right: 0.25, top: 0.5, bottom: 0.55, header: 0.2, footer: 0.25 } };
  const footerText = `&LPT. Santani Agro Lestari${salesName ? ` - ${salesName}` : ''}&C&"Aptos"&8Halaman &P dari &N&R&D`;
  sheet.headerFooter = { oddFooter: footerText, evenFooter: footerText, firstFooter: footerText };
}

function groupInvoicesByCustomer(invoices) {
  const groups = [];
  const map = new Map();
  for (const invoice of invoices) {
    const key = `${invoice.customerId || ''}::${invoice.customerName || ''}`;
    if (!map.has(key)) {
      const group = { customerId: invoice.customerId || '-', customerName: invoice.customerName || '-', invoices: [] };
      map.set(key, group);
      groups.push(group);
    }
    map.get(key).invoices.push(invoice);
  }
  return groups;
}

export async function exportCommissionWorkbook(data) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Santani Commission Converter';
  wb.subject = 'Laporan komisi dari satu export Accurate';
  wb.created = new Date();

  const detail = wb.addWorksheet('Sheet1 - Detail', { views: [{ state: 'frozen', ySplit: 3 }] });
  detail.mergeCells('A1:J1'); detail.getCell('A1').value = 'PT. SANTANI AGRO LESTARI'; styleTitle(detail.getRow(1), 16);
  detail.mergeCells('A2:J2'); detail.getCell('A2').value = `LAPORAN KOMISI ${String(data.salesName || '').toUpperCase()} · ${String(data.period.label || '').toUpperCase()}`; styleTitle(detail.getRow(2), 12);
  detail.mergeCells('A3:K3'); detail.getCell('A3').value = 'Template Laporan Komisi (perkalian & total otomatis per faktur dan per pelanggan).';
  detail.getCell('A3').font = { italic: true, color: { argb: 'FF617367' }, size: 9 };
  detail.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
  detail.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
  detail.getCell('A3').alignment = { horizontal: 'center', vertical: 'middle' };
  detail.addRow([]);

  const customerGroups = groupInvoicesByCustomer(data.invoices);
  const customerTotalRefs = [];
  let grandTotalCommission = 0;

  for (const group of customerGroups) {
    const rId = detail.addRow(['No. Pelanggan', ':', group.customerId]);
    rId.getCell(1).font = { bold: true };
    const rName = detail.addRow(['Nama Pelanggan', ':', group.customerName]);
    rName.getCell(1).font = { bold: true };

    const headerRow = detail.addRow(['No. Faktur', 'Tgl Faktur', 'Jatuh Tempo', 'Nilai Faktur', 'Pembayaran', 'Tgl Pelunasan', 'Keterangan Barang', 'Total Harga', 'X', 'Komisi Nota (%)', 'Nilai Komisi (Rp)']);
    styleHeader(headerRow);

    const invoiceRows = [];
    const commissionRefs = [];
    let groupInvoiceSum = 0;
    let groupPaymentSum = 0;
    let groupCommissionSum = 0;

    for (const invoice of group.invoices) {
      const statusLabel = invoice.eligibility.eligible
        ? (invoice.eligibility.isCbd ? '[CBD]' : '')
        : `[${invoice.eligibility.reason}]`;
      const isUnpaid = Number(invoice.payment || 0) <= 0 || (!invoice.paymentDate && invoice.eligibility?.status === 'unpaid');
      const paymentDateCell = invoice.paymentDate
        ? toExcelDate(invoice.paymentDate)
        : (isUnpaid ? '-' : null);
      const invRow = detail.addRow([
        invoice.invoiceNo,
        toExcelDate(invoice.invoiceDate),
        toExcelDate(invoice.dueDate),
        invoice.invoiceValue,
        invoice.payment,
        paymentDateCell,
        statusLabel,
      ]);
      invRow.font = { bold: true };
      [4, 5].forEach((c) => { invRow.getCell(c).numFmt = moneyFormat; });
      [2, 3].forEach((c) => { invRow.getCell(c).numFmt = dateFormat; });
      if (invoice.paymentDate) {
        invRow.getCell(6).numFmt = dateFormat;
      } else if (isUnpaid) {
        invRow.getCell(6).font = { bold: true, italic: true, color: { argb: 'FF6B7C73' } };
        invRow.getCell(6).alignment = { horizontal: 'center', vertical: 'middle' };
      }
      invRow.height = 20;
      invoiceRows.push(invRow.number);
      groupInvoiceSum += Number(invoice.invoiceValue || 0);
      groupPaymentSum += Number(invoice.payment || 0);

      let grossTotal = 0;
      let grossCommission = 0;
      let netCommission = 0;
      const firstItemRow = detail.rowCount + 1;

      for (let pIdx = 0; pIdx < invoice.products.length; pIdx += 1) {
        const product = invoice.products[pIdx];
        const grossPrice = Number(product.grossPrice ?? product.totalPrice ?? 0);
        const rate = invoice.eligibility.eligible ? product.rate : 0;
        const itemGrossCommission = Math.round(grossPrice * rate);
        grossTotal += grossPrice;
        grossCommission += itemGrossCommission;
        netCommission += Number(product.commission || 0);

        const itemRow = detail.addRow([
          group.customerName, '', '', '', '', '',
          product.name,
          grossPrice,
          'X',
          rate,
          { formula: `ROUND(H${detail.rowCount + 1}*J${detail.rowCount + 1},0)`, result: itemGrossCommission },
        ]);
        itemRow.getCell(7).alignment = { vertical: 'middle', wrapText: true };
        itemRow.getCell(8).numFmt = moneyFormat;
        itemRow.getCell(9).alignment = { horizontal: 'center', vertical: 'middle' };
        itemRow.getCell(10).numFmt = '0.00%';
        itemRow.getCell(11).numFmt = moneyFormat;
        itemRow.height = 20;

        const isSpecial = product.rate === 0.0005 || product.rate === 0.001;
        const rowBg = !invoice.eligibility.eligible
          ? 'FFF2F4F3'
          : isSpecial
            ? 'FFFFF7CC'
            : (pIdx % 2 === 1 ? 'FFF4FAF6' : 'FFFFFFFF');
        for (let c = 7; c <= 11; c += 1) {
          const cell = itemRow.getCell(c);
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBg } };
          cell.border = gridBorder;
          if (!invoice.eligibility.eligible) {
            cell.font = { color: { argb: isSpecial ? 'FF9E7B42' : 'FF7A857E' } };
          } else if (isSpecial) {
            cell.font = { bold: true, color: { argb: 'FF8B4500' } };
          }
        }
        commissionRefs.push(`K${itemRow.number}`);
      }

      const lastItemRow = detail.rowCount;
      const netInvoice = Number(invoice.invoiceValue || 0);
      const discountAmount = grossTotal > netInvoice && netInvoice > 0 ? grossTotal - netInvoice : 0;

      if (discountAmount > 0 && invoice.products.length > 0) {
        const grossRow = detail.addRow(['', '', '', '', '', '', 'TOTAL', { formula: `SUM(H${firstItemRow}:H${lastItemRow})`, result: grossTotal }]);
        grossRow.getCell(7).font = { bold: true };
        grossRow.getCell(8).numFmt = moneyFormat;
        grossRow.getCell(8).font = { bold: true };
        for (let c = 7; c <= 11; c += 1) grossRow.getCell(c).border = gridBorder;

        const effRate = invoice.eligibility.eligible ? 0.002 : 0;
        const discComm = Math.round(-discountAmount * effRate);
        const discRow = detail.addRow([
          '', '', '', '', '', '',
          'DISC',
          -discountAmount,
          'X',
          effRate,
          { formula: `ROUND(H${detail.rowCount + 1}*J${detail.rowCount + 1},0)`, result: discComm },
        ]);
        discRow.getCell(7).font = { bold: true, color: { argb: 'FF8B5A21' } };
        discRow.getCell(8).numFmt = moneyFormat;
        discRow.getCell(9).alignment = { horizontal: 'center' };
        discRow.getCell(10).numFmt = '0.00%';
        discRow.getCell(11).numFmt = moneyFormat;
        for (let c = 7; c <= 11; c += 1) discRow.getCell(c).border = gridBorder;
        commissionRefs.push(`K${discRow.number}`);
        groupCommissionSum += invoice.eligibility.eligible ? grossCommission + discComm : 0;
      } else {
        groupCommissionSum += invoice.eligibility.eligible ? grossCommission : 0;
      }
    }

    const invSumFormula = invoiceRows.length ? invoiceRows.map((r) => `D${r}`).join('+') : '0';
    const paySumFormula = invoiceRows.length ? invoiceRows.map((r) => `E${r}`).join('+') : '0';
    const commSumFormula = commissionRefs.length ? commissionRefs.map((ref) => ref).join('+') : '0';

    const totalRow = detail.addRow([
      '', '', '',
      { formula: invSumFormula, result: groupInvoiceSum },
      { formula: paySumFormula, result: groupPaymentSum },
      '', '', '', '', 'TOTAL',
      { formula: commSumFormula, result: groupCommissionSum },
    ]);
    totalRow.font = { bold: true, color: { argb: `FF${green}` } };
    totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${lightGreen}` } };
    [4, 5, 11].forEach((c) => { totalRow.getCell(c).numFmt = moneyFormat; });
    totalRow.height = 22;
    customerTotalRefs.push(`K${totalRow.number}`);
    grandTotalCommission += groupCommissionSum;
    detail.addRow([]);
  }

  const grandFormula = customerTotalRefs.length ? customerTotalRefs.join('+') : '0';
  const grandRow = detail.addRow(['', '', '', '', '', '', '', '', '', 'GRAND TOTAL', { formula: grandFormula, result: grandTotalCommission }]);
  grandRow.font = { bold: true, size: 12, color: { argb: `FF${green}` } };
  grandRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${lightGreen}` } };
  grandRow.getCell(11).numFmt = moneyFormat;
  grandRow.height = 25;

  detail.getCell('K1').value = { formula: `K${grandRow.number}`, result: grandTotalCommission };
  detail.getCell('K1').numFmt = moneyFormat;
  detail.getCell('K1').font = { name: 'Aptos', bold: true, size: 14, color: { argb: `FF${green}` } };

  detail.addRow([]);
  const sigHeader = detail.addRow(['', 'DIKETAHUI OLEH,', '', '', 'DISETUJUI OLEH,']);
  sigHeader.font = { bold: true };
  detail.addRow([]);
  detail.addRow([]);
  const sigNames = detail.addRow(['', 'DANDY', '', '', 'BP. EDY']);
  sigNames.font = { bold: true };

  detail.columns = [28, 14, 14, 17, 17, 15, 54, 18, 5, 15, 20].map((width) => ({ width }));
  detail.pageSetup.printArea = `A1:K${detail.rowCount}`;
  setPage(detail, data.salesName);

  const summary = wb.addWorksheet('Sheet2 - Rekap');
  summary.mergeCells('A1:C1'); summary.getCell('A1').value = 'REKAPITULASI KOMISI SALES'; styleTitle(summary.getRow(1), 16);
  summary.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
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
  validation.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
  validation.mergeCells('A2:F2'); validation.getCell('A2').value = 'Periksa semua baris berstatus Perlu Review sebelum laporan dijadikan final.';
  validation.getCell('A2').font = { italic: true, color: { argb: 'FF8B5A21' }, size: 10 };
  validation.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
  validation.addRow([]);
  validation.addRow(['No. Faktur', 'Nama Pelanggan', 'Nilai Faktur', 'Pembayaran', 'Status', 'Catatan']);
  styleHeader(validation.getRow(4));
  for (const invoice of data.invoices) {
    const statusText = invoice.eligibility.eligible
      ? (invoice.eligibility.status === 'azalea'
        ? (invoice.eligibility.isCbd ? 'Eligible - Azalea (CBD)' : 'Eligible - Azalea')
        : (invoice.eligibility.isCbd ? 'Eligible (CBD)' : 'Eligible'))
      : invoice.eligibility.status === 'review' ? 'Perlu Review' : invoice.eligibility.status === 'late' ? 'Lewat 70 Hari' : 'Belum Lunas';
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

  if (data.includeArFaSheets === false) {
    return wb.xlsx.writeBuffer();
  }

  const split = wb.addWorksheet('Sheet4 - Pembagian AR-FA');
  const salesUpper = String(data.salesName || 'AR').toUpperCase();
  const yearLabel = data.period?.year || new Date().getFullYear();
  const monthShorts = ['JAN', 'FEB', 'MAR', 'APR', 'MEI', 'JUN', 'JUL', 'AGU', 'SEP', 'OKT', 'NOV', 'DES'];
  const monthFulls = ['JANUARI', 'FEBRUARI', 'MARET', 'APRIL', 'MEI', 'JUNI', 'JULI', 'AGUSTUS', 'SEPTEMBER', 'OKTOBER', 'NOVEMBER', 'DESEMBER'];

  const maxFa = 5;
  const arFa = data.arFaConfig || {};
  const faNames = Array.isArray(arFa.faNames) && arFa.faNames.length >= maxFa
    ? arFa.faNames
    : ['FA 1', 'FA 2', 'FA 3', 'FA 4', 'FA 5'];
  const faCounts = Array.isArray(arFa.monthlyFaCounts) && arFa.monthlyFaCounts.length === 12
    ? arFa.monthlyFaCounts
    : Array(12).fill(1);
  const defaultEvenPercents = (count) => {
    const c = Math.max(1, Math.min(maxFa, Number(count || 1)));
    const each = Math.round((40 / c) * 100) / 100;
    return Array.from({ length: maxFa }, (_, idx) => {
      if (idx >= c) return 0;
      if (idx === c - 1) return Math.round((40 - each * (c - 1)) * 100) / 100;
      return each;
    });
  };
  const faPercents = Array.isArray(arFa.monthlyFaPercents) && arFa.monthlyFaPercents.length === 12
    ? arFa.monthlyFaPercents.map((row, m) => (
      Array.isArray(row) && row.length >= maxFa ? row.slice(0, maxFa).map((v) => Number(v || 0)) : defaultEvenPercents(faCounts[m])
    ))
    : Array.from({ length: 12 }, (_, m) => defaultEvenPercents(faCounts[m]));

  const monthlyTotals = Array.isArray(arFa.monthlyTotals) && arFa.monthlyTotals.length === 12
    ? arFa.monthlyTotals.map((v) => Number(v || 0))
    : Array(12).fill(0);
  if (!arFa.monthlyTotals) {
    for (const inv of data.eligibleInvoices) {
      if (inv.invoiceDate instanceof Date && !Number.isNaN(inv.invoiceDate.getTime())) {
        monthlyTotals[inv.invoiceDate.getMonth()] += Number(inv.commission || 0);
      }
    }
    const fallbackSum = monthlyTotals.reduce((a, b) => a + b, 0);
    if (fallbackSum === 0 && data.totalCommission > 0) {
      const fallbackIdx = monthFulls.findIndex((m) => String(data.period?.month || '').toUpperCase() === m);
      monthlyTotals[fallbackIdx >= 0 ? fallbackIdx : 0] = data.totalCommission;
    }
  }

  let activeMonths = [];
  for (let m = 0; m < 12; m += 1) {
    if (monthlyTotals[m] > 0) activeMonths.push(m);
  }
  if (activeMonths.length === 0) {
    const fallbackIdx = monthFulls.findIndex((m) => String(data.period?.month || '').toUpperCase() === m);
    activeMonths = [fallbackIdx >= 0 ? fallbackIdx : 0];
  }
  const activeFaMax = Math.max(
    1,
    ...activeMonths.map((m) => Math.max(1, Math.min(maxFa, Number(faCounts[m] || 1)))),
  );
  const firstActiveM = activeMonths[0];
  const lastActiveM = activeMonths[activeMonths.length - 1];
  const periodTitle = activeMonths.length === 1
    ? `${monthShorts[firstActiveM]} ${yearLabel}`
    : `${monthShorts[firstActiveM]} S/D ${monthShorts[lastActiveM]} ${yearLabel}`;

  split.mergeCells('A1:H1');
  split.getCell('A1').value = `PEMBAGIAN KOMISI AR REGION ${salesUpper} (${periodTitle})`;
  styleTitle(split.getRow(1), 15);
  split.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
  split.mergeCells('A2:H2');
  split.getCell('A2').value = 'Rincian per bulan aktif. Ubah "Jumlah FA" (1-5) atau "Porsi" (%) di masing-masing bulan.';
  split.getCell('A2').font = { italic: true, color: { argb: 'FF617367' }, size: 9 };
  split.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
  split.addRow([]);

  const arRefs = [];
  const faRefs = Array.from({ length: activeFaMax }, () => []);

  for (const m of activeMonths) {
    const mTotal = monthlyTotals[m];
    const mFaCount = Math.max(1, Math.min(maxFa, Number(faCounts[m] || 1)));
    const mPcts = faPercents[m];
    const titleRow = split.addRow([`TOTAL KOMISI AR REGION ${salesUpper} PER ${monthFulls[m]} ${yearLabel}`]);
    split.mergeCells(`A${titleRow.number}:H${titleRow.number}`);
    titleRow.font = { bold: true, size: 11, color: { argb: `FF${green}` } };
    titleRow.alignment = { horizontal: 'center', vertical: 'middle' };

    const hdr = split.addRow(['No.', 'Nama', 'Jabatan', 'Total Komisi Bulan', 'X', 'Porsi', 'Jumlah FA', 'Nilai Komisi (Rp)']);
    styleHeader(hdr);

    const arRowNum = split.rowCount + 1;
    const lastFaRowNum = arRowNum + activeFaMax;

    const rAr = split.addRow([1, `${salesUpper} (AR)`, 'AR', mTotal, 'X', 0.6, mFaCount, { formula: `ROUND(D${arRowNum}*F${arRowNum},0)`, result: Math.round(mTotal * 0.6) }]);
    arRefs.push(`'Sheet4 - Pembagian AR-FA'!H${arRowNum}`);

    const faRows = [];
    for (let i = 0; i < activeFaMax; i += 1) {
      const rNum = arRowNum + 1 + i;
      const pct = i < mFaCount ? Number(mPcts[i] || 0) : 0;
      const porsi = pct / 100;
      const val = Math.round(mTotal * porsi);
      const rFa = split.addRow([
        i + 2,
        `${faNames[i] || `FA ${i + 1}`} (FA)`,
        'FA',
        { formula: `D${arRowNum}`, result: mTotal },
        'X',
        porsi,
        '',
        { formula: `ROUND(D${rNum}*F${rNum},0)`, result: val },
      ]);
      faRows.push(rFa);
      faRefs[i].push(`'Sheet4 - Pembagian AR-FA'!H${rNum}`);
    }

    const porsiSum = 0.6 + mPcts.slice(0, mFaCount).reduce((s, p) => s + Number(p || 0) / 100, 0);
    const commSum = Math.round(mTotal * 0.6) + mPcts.slice(0, mFaCount).reduce((s, p) => s + Math.round(mTotal * (Number(p || 0) / 100)), 0);
    const rTot = split.addRow(['', 'TOTAL', '', '', '', { formula: `SUM(F${arRowNum}:F${lastFaRowNum})`, result: porsiSum }, '', { formula: `SUM(H${arRowNum}:H${lastFaRowNum})`, result: commSum }]);

    [rAr, ...faRows].forEach((r) => {
      r.height = 19;
      r.getCell(4).numFmt = moneyFormat;
      r.getCell(5).alignment = { horizontal: 'center' };
      r.getCell(6).numFmt = '0.00%';
      r.getCell(8).numFmt = moneyFormat;
    });
    rAr.getCell(7).numFmt = '0';
    rAr.getCell(7).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${lightGreen}` } };
    rAr.getCell(7).font = { bold: true, color: { argb: `FF${green}` } };
    rTot.font = { bold: true, color: { argb: `FF${green}` } };
    rTot.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${lightGreen}` } };
    rTot.getCell(6).numFmt = '0.00%';
    rTot.getCell(8).numFmt = moneyFormat;
    addBottomBorders(split, arRowNum, lastFaRowNum, 8);

    const mSigTop = split.addRow(['', 'Dibuat oleh,', '', '', '', 'Disetujui oleh,']);
    mSigTop.font = { size: 9, color: { argb: 'FF526458' } };
    split.addRow([]);
    split.addRow([]);
    const mSigBot = split.addRow(['', 'DANDY', '', '', '', 'BP. EDY']);
    mSigBot.font = { bold: true, underline: true, size: 10, color: { argb: `FF${green}` } };
    split.addRow([]);
  }

  split.columns = [8, 26, 12, 20, 6, 12, 12, 20].map((width) => ({ width }));
  split.pageSetup.printArea = `A1:H${split.rowCount}`;
  setPage(split, data.salesName);

  const summarySheet = wb.addWorksheet('Sheet5 - Summary AR-FA');
  const totalColIdx = activeMonths.length + 2;
  const lastCol = String.fromCharCode(64 + totalColIdx);
  const lastMonthCol = String.fromCharCode(64 + activeMonths.length + 1);

  summarySheet.mergeCells(`A1:${lastCol}1`);
  summarySheet.getCell('A1').value = `RINCIAN TOTAL KOMISI AR REGION ${salesUpper} PER ${periodTitle}`;
  const title = summarySheet.getCell('A1');
  title.font = { name: 'Arial', size: 14, bold: true };
  title.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  summarySheet.getRow(1).height = 44;
  summarySheet.getRow(2).height = 8;

  const activeMonthLabels = activeMonths.map((m) => monthShorts[m]);
  const dashHeader = summarySheet.addRow(['SALES, AGRO & FA', ...activeMonthLabels, 'TOTAL KOMISI']);
  dashHeader.height = 28;

  const firstDashRow = summarySheet.rowCount + 1;
  const dashRows = [
    summarySheet.addRow([`${salesUpper} (AR)`]),
    ...Array.from({ length: activeFaMax }, (_, i) => summarySheet.addRow([`${faNames[i] || `FA ${i + 1}`} (FA)`])),
  ];
  const lastDashRow = firstDashRow + activeFaMax;
  const dashTotalRow = summarySheet.addRow(['TOTAL']);

  const dashTotalsByRole = Array(1 + activeFaMax).fill(0);
  for (let idx = 0; idx < activeMonths.length; idx += 1) {
    const m = activeMonths[idx];
    const colIdx = idx + 2;
    const colLetter = String.fromCharCode(64 + colIdx);
    const mTotal = monthlyTotals[m];
    const mFaCount = Math.max(1, Math.min(maxFa, Number(faCounts[m] || 1)));
    const mPcts = faPercents[m];
    const arVal = Math.round(mTotal * 0.6);
    dashTotalsByRole[0] += arVal;
    dashRows[0].getCell(colIdx).value = { formula: arRefs[idx], result: arVal };
    let monthCommSum = arVal;
    for (let i = 0; i < activeFaMax; i += 1) {
      const pct = i < mFaCount ? Number(mPcts[i] || 0) : 0;
      const faVal = Math.round(mTotal * (pct / 100));
      dashTotalsByRole[i + 1] += faVal;
      monthCommSum += faVal;
      dashRows[i + 1].getCell(colIdx).value = { formula: faRefs[i][idx], result: faVal };
    }
    dashTotalRow.getCell(colIdx).value = { formula: `SUM(${colLetter}${firstDashRow}:${colLetter}${lastDashRow})`, result: monthCommSum };
    dashRows.forEach((r) => { r.getCell(colIdx).numFmt = moneyFormat; });
    dashTotalRow.getCell(colIdx).numFmt = moneyFormat;
  }

  const grandDashTotal = dashTotalsByRole.reduce((a, b) => a + b, 0);
  dashRows.forEach((r, idx) => {
    r.height = 20;
    r.getCell(totalColIdx).value = { formula: `SUM(B${r.number}:${lastMonthCol}${r.number})`, result: dashTotalsByRole[idx] };
    r.getCell(totalColIdx).numFmt = moneyFormat;
    r.getCell(totalColIdx).font = { bold: true };
  });
  dashTotalRow.height = 22;
  dashTotalRow.font = { bold: true, color: { argb: `FF${green}` } };
  dashTotalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${lightGreen}` } };
  dashTotalRow.getCell(totalColIdx).value = { formula: `SUM(${lastCol}${firstDashRow}:${lastCol}${lastDashRow})`, result: grandDashTotal };
  dashTotalRow.getCell(totalColIdx).numFmt = moneyFormat;
  const thin = { style: 'thin', color: { argb: 'FF000000' } };
  const heavy = { ...thin, style: 'medium' };
  for (const row of [dashHeader, ...dashRows, dashTotalRow]) {
    const header = row === dashHeader;
    const total = row === dashTotalRow;
    for (let col = 1; col <= totalColIdx; col++) {
      const cell = row.getCell(col);
      cell.font = { name: 'Arial', size: 10, bold: header || total || col === totalColIdx };
      const shade = header || (total && col === totalColIdx) ? 'FF999999'
        : total ? 'FFBBBBBB' : col === totalColIdx ? 'FFDDDDDD' : 'FFFFFFFF';
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: shade } };
      cell.border = { left: col === 1 ? heavy : thin, right: col === totalColIdx ? heavy : thin,
        top: header || total ? heavy : thin, bottom: total ? heavy : thin };
      cell.alignment = { horizontal: header ? 'center' : col === 1 ? 'left' : 'right', vertical: 'middle', shrinkToFit: true };
      if (!header && col > 1) cell.numFmt = moneyFormat.replace('[Red]', '');
    }
  }

  summarySheet.addRow([]);
  const sumSigTopVals = Array(totalColIdx).fill('');
  sumSigTopVals[0] = 'Dibuat oleh,';
  sumSigTopVals[totalColIdx - 1] = 'Disetujui oleh,';
  const sumSigTop = summarySheet.addRow(sumSigTopVals);
  sumSigTop.font = { size: 9, color: { argb: 'FF526458' } };
  summarySheet.addRow([]);
  summarySheet.addRow([]);
  const sumSigBotVals = Array(totalColIdx).fill('');
  sumSigBotVals[0] = 'DANDY';
  sumSigBotVals[totalColIdx - 1] = 'BP. EDY';
  const sumSigBot = summarySheet.addRow(sumSigBotVals);
  sumSigBot.font = { bold: true, underline: true, size: 10, color: { argb: `FF${green}` } };

  sumSigTop.font = { name: 'Arial', size: 9 };
  sumSigBot.font = { name: 'Arial', size: 10, bold: true, underline: true };
  summarySheet.columns = [
    { width: 36 },
    ...activeMonths.map(() => ({ width: activeMonths.length === 1 ? 31 : 18 })),
    { width: 28 },
  ];
  setPage(summarySheet, data.salesName);
  summarySheet.headerFooter = {};
  Object.assign(summarySheet.pageSetup, { printArea: `A1:${lastCol}${summarySheet.rowCount}`,
    fitToHeight: 1, horizontalCentered: true, verticalCentered: false, margins: { ...summarySheet.pageSetup.margins, top: 0.58 }, blackAndWhite: false, showGridLines: false });

  return wb.xlsx.writeBuffer();
                                                                     }
