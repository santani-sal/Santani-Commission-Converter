import * as XLSX from 'xlsx';
import { calculateCommission, evaluateInvoice, getCommissionRate } from './commissionRules.js';

const cleanText = (value) => String(value ?? '').replace(/\u00a0/g, ' ').trim();
const isBlank = (value) => value === null || value === undefined || (typeof value === 'string' && value.trim() === '');
const compact = (row = []) => row.filter((value) => !isBlank(value));
const invoicePattern = /^\d{2}\.\d{2}\.\d{3}$/;

const MONTHS = {
  jan: 0, januari: 0, feb: 1, februari: 1, mar: 2, maret: 2, apr: 3, april: 3,
  mei: 4, may: 4, jun: 5, juni: 5, jul: 6, juli: 6, agu: 7, agustus: 7, aug: 7,
  sep: 8, september: 8, okt: 9, oktober: 9, oct: 9, nov: 10, nop: 10, november: 10, nopember: 10, des: 11, desember: 11, dec: 11,
};
const MONTH_NAMES = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];

function parseDate(value) {
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime()) || value.getFullYear() < 2010) return null;
    return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  }
  if (typeof value === 'number') return null;
  const source = cleanText(value);
  if (!source || /^-+$/.test(source) || /^\d+(?:[.,]\d+)?$/.test(source)) return null;

  let match = source.match(/^(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})$/);
  if (match && MONTHS[match[2].toLowerCase()] !== undefined) {
    return new Date(Number(match[3]), MONTHS[match[2].toLowerCase()], Number(match[1]));
  }
  match = source.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/);
  if (match) return new Date(Number(match[3]), Number(match[2]) - 1, Number(match[1]));
  match = source.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));

  if (!(/[A-Za-z]{3}/.test(source) && /\b20\d{2}\b/.test(source))) return null;
  const parsed = new Date(source);
  if (Number.isNaN(parsed.getTime()) || parsed.getFullYear() < 2010) return null;
  return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
}

function parseMoney(value) {
  if (value instanceof Date || value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return null;
    return Math.round(value);
  }
  const source = cleanText(value).replace(/^Rp\.?\s*/i, '').replace(/\s/g, '');
  if (!/^-?[\d.,]+$/.test(source)) return null;
  const digits = source.replace(/[.,]/g, '');
  if (!digits || digits === '-') return null;
  const result = Number(digits);
  return Number.isFinite(result) ? result : null;
}

function dateCandidates(values) {
  return values.map((value) => parseDate(value)).filter(Boolean);
}

function moneyCandidates(values) {
  return values.map((value) => parseMoney(value)).filter((value) => value !== null);
}

function detectDelimiter(csvText) {
  const line = csvText.split(/\r?\n/, 1)[0] || '';
  const counts = { ';': (line.match(/;/g) || []).length, ',': (line.match(/,/g) || []).length, '\t': (line.match(/\t/g) || []).length };
  return Object.entries(counts).sort((a, b) => b[1] - a[1])[0][0];
}

async function loadRows(file) {
  let workbook;
  if (/\.csv$/i.test(file.name)) {
    const csvText = await file.text();
    workbook = XLSX.read(csvText, { type: 'string', FS: detectDelimiter(csvText), raw: true, cellDates: true });
  } else {
    workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', raw: true, cellDates: true });
  }
  if (!workbook.SheetNames?.length) throw new Error('Sheet tidak ditemukan pada file.');

  // Prefer the first sheet that looks like an Accurate transaction report.
  for (const sheetName of workbook.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheetName], { header: 1, defval: null, raw: true, blankrows: true });
    if (rows.some((row) => invoicePattern.test(cleanText(row?.[0])))) return rows;
  }
  throw new Error('Nomor invoice tidak ditemukan. Gunakan export Accurate dengan kolom No. Faktur dan rincian barang.');
}

function extractValueAfterLabel(row) {
  const colonIndex = row.findIndex((value) => cleanText(value) === ':');
  const start = colonIndex >= 0 ? colonIndex + 1 : 1;
  return cleanText(row.slice(start).find((value) => !isBlank(value)) || '');
}

function detectSalesName(rows) {
  for (const row of rows.slice(0, 80)) {
    const label = cleanText(row?.[0]).toLowerCase();
    if (/^(nama\s+sales|salesman|sales person|salesperson|nama marketing)$/.test(label)) {
      const value = extractValueAfterLabel(row);
      if (value) return value;
    }
  }
  return '';
}

function detectPeriod(rows, fileName) {
  const firstText = rows.slice(0, 12).flat().map(cleanText).filter(Boolean).join(' ');
  const monthPattern = 'JANUARI|JAN|FEBRUARI|FEB|MARET|MAR|APRIL|APR|MEI|MAY|JUNI|JUN|JULI|JUL|AGUSTUS|AGU|AUG|SEP(?:TEMBER)?|OKT(?:OBER)?|OCT|NOV(?:EMBER)?|DES(?:EMBER)?|DEC';
  const match = firstText.match(new RegExp(`(${monthPattern})\\s+(20\\d{2})`, 'i'));
  if (match) {
    const index = MONTHS[match[1].toLowerCase()];
    return { month: MONTH_NAMES[index], year: Number(match[2]), label: `${MONTH_NAMES[index]} ${match[2]}` };
  }
  return { month: 'Periode tidak terdeteksi', year: null, label: cleanText(fileName).replace(/\.[^.]+$/, '') };
}

function parseInvoiceRow(row, customerName, customerId) {
  const values = compact(row).slice(1);
  const dates = dateCandidates(values);
  const amounts = moneyCandidates(values);
  return {
    invoiceNo: cleanText(row[0]),
    invoiceDate: dates[0] || null,
    dueDate: dates[1] || null,
    invoiceValue: amounts[0] ?? 0,
    payment: amounts[1] ?? 0,
    paymentDate: (amounts[1] ?? 0) > 0 ? (dates[2] || null) : null,
    customerName,
    customerId,
    products: [],
  };
}

function parseAccurateRows(rows) {
  const invoices = [];
  let customerId = '';
  let customerName = '';
  let currentInvoice = null;
  const duplicateInvoiceNumbers = [];
  const seenInvoices = new Set();

  for (const row of rows) {
    const first = cleanText(row?.[0]);
    const normalizedFirst = first.toLowerCase();

    if (normalizedFirst === 'no. pelanggan') {
      customerId = extractValueAfterLabel(row);
      currentInvoice = null;
      continue;
    }
    if (normalizedFirst === 'nama pelanggan') {
      customerName = extractValueAfterLabel(row);
      currentInvoice = null;
      continue;
    }

    if (invoicePattern.test(first)) {
      const normalizedInvoice = first.replace(/\s/g, '').toUpperCase();
      if (seenInvoices.has(normalizedInvoice)) duplicateInvoiceNumbers.push(first);
      seenInvoices.add(normalizedInvoice);
      currentInvoice = parseInvoiceRow(row, customerName, customerId);
      invoices.push(currentInvoice);
      continue;
    }

    if (currentInvoice) {
      const values = compact(row);
      if (!/^\d+$/.test(cleanText(values[0])) || values.length < 2) continue;
      const productName = cleanText(values[1]);
      if (!productName || /^(?:keterangan barang|nama barang)$/i.test(productName)) continue;
      const possibleMoney = values.slice(2).map(parseMoney).filter((value) => value !== null);
      const totalPrice = possibleMoney.length ? possibleMoney[0] : null;
      const textAfterName = values.slice(2)
        .filter((v) => parseMoney(v) === null)
        .map(cleanText)
        .filter((t) => Boolean(t) && !/^x$/i.test(t));
      const salesPerson = textAfterName.length >= 2 ? textAfterName[0] : '';
      const category = textAfterName.length ? textAfterName[textAfterName.length - 1] : '';
      currentInvoice.products.push({
        name: productName,
        category,
        salesPerson,
        totalPrice,
        hasPrice: totalPrice !== null,
      });
    }
  }

  return { invoices, duplicateInvoiceNumbers };
}

export async function parseAccurateOnlyFile(file) {
  const rows = await loadRows(file);
  const { invoices, duplicateInvoiceNumbers } = parseAccurateRows(rows);
  if (!invoices.length) throw new Error('Tidak ada invoice yang terbaca dari file Accurate.');

  const period = detectPeriod(rows, file.name);
  const parsedSalesName = detectSalesName(rows);
  const warnings = [];
  if (duplicateInvoiceNumbers.length) warnings.push(`${duplicateInvoiceNumbers.length} nomor invoice muncul lebih dari sekali. Periksa apakah export berisi duplikasi.`);

  const duplicateSet = new Set(duplicateInvoiceNumbers);
  const processedInvoices = invoices.map((invoice) => {
    const paymentEligibility = evaluateInvoice(invoice);
    const missingPrice = invoice.products.some((product) => !product.hasPrice);
    const noProducts = invoice.products.length === 0;
    const needsPriceReview = missingPrice || noProducts;
    const duplicate = duplicateSet.has(invoice.invoiceNo);
    const eligibility = duplicate
      ? { status: 'review', eligible: false, reason: 'Nomor invoice muncul lebih dari sekali', daysToPay: null }
      : (paymentEligibility.eligible && needsPriceReview)
        ? { ...paymentEligibility, status: 'review', eligible: false, reason: 'Rincian barang atau harga per barang belum lengkap' }
        : paymentEligibility;
    const itemTotal = invoice.products.reduce((sum, product) => sum + (product.totalPrice || 0), 0);
    const netInvoice = Number(invoice.invoiceValue || 0);
    const discountAmount = itemTotal > netInvoice && netInvoice > 0 ? itemTotal - netInvoice : 0;
    const normalGrossTotal = invoice.products
      .filter((p) => p.hasPrice && getCommissionRate(p.name) === 0.002)
      .reduce((sum, p) => sum + (p.totalPrice || 0), 0);
    const normalRatio = discountAmount > 0 && normalGrossTotal > discountAmount
      ? (normalGrossTotal - discountAmount) / normalGrossTotal
      : 1;
    const isCbd = Boolean(eligibility.isCbd);
    const normalRate = getCommissionRate('__NORMAL__', { isCbd });
    const products = invoice.products.map((product) => {
      const grossPrice = product.totalPrice;
      const baseRate = product.hasPrice ? getCommissionRate(product.name) : 0;
      const adjustedPrice = product.hasPrice
        ? (baseRate === 0.002 ? Math.round(grossPrice * normalRatio) : grossPrice)
        : null;
      const result = product.hasPrice ? calculateCommission(adjustedPrice, product.name, { isCbd }) : { rate: 0, amount: 0 };
      return {
        ...product,
        grossPrice,
        totalPrice: adjustedPrice,
        rate: result.rate,
        commission: eligibility.eligible ? result.amount : 0,
      };
    });
    const extraDiscComm = eligibility.eligible && discountAmount > 0 && normalGrossTotal <= discountAmount
      ? Math.round(-discountAmount * normalRate)
      : 0;
    return {
      ...invoice,
      eligibility,
      products,
      itemTotal,
      commission: Math.max(0, products.reduce((sum, product) => sum + product.commission, 0) + extraDiscComm),
      needsPriceReview,
    };
  });

  const eligibleInvoices = processedInvoices.filter((invoice) => invoice.eligibility.eligible);
  const excludedInvoices = processedInvoices.filter((invoice) => !invoice.eligibility.eligible);
  const reviewInvoices = processedInvoices.filter((invoice) => invoice.eligibility.status === 'review' || invoice.needsPriceReview);
  const missingPaymentDateCount = processedInvoices.filter((invoice) => invoice.payment >= invoice.invoiceValue && invoice.invoiceValue > 0 && !invoice.paymentDate && !/AZALEA/i.test(invoice.customerName)).length;
  const missingPriceInvoices = processedInvoices.filter((invoice) => invoice.needsPriceReview).map((invoice) => invoice.invoiceNo);
  const grossNetMismatches = processedInvoices
    .filter((invoice) => invoice.products.length && Math.abs(invoice.itemTotal - invoice.invoiceValue) > 1)
    .map((invoice) => ({ invoiceNo: invoice.invoiceNo, invoiceValue: invoice.invoiceValue, itemTotal: invoice.itemTotal, difference: invoice.itemTotal - invoice.invoiceValue }));
  const lineCount = processedInvoices.reduce((sum, invoice) => sum + invoice.products.length, 0);
  const eligibleLines = eligibleInvoices.flatMap((invoice) => invoice.products);
  const criticalIssues = [
    ...reviewInvoices.map((invoice) => invoice.invoiceNo),
    ...missingPriceInvoices,
    ...duplicateInvoiceNumbers,
  ];

  const detectedSalesNames = [...new Set(
    processedInvoices.flatMap((inv) => inv.products.map((p) => cleanText(p.salesPerson))).filter(Boolean)
  )];
  if (detectedSalesNames.length > 1) warnings.push(`Terdeteksi ${detectedSalesNames.length} nama sales (${detectedSalesNames.join(', ')}). Gunakan filter sales di menu Multi-File & Preset bila perlu memisahkan.`);
  if (missingPaymentDateCount) warnings.push(`${missingPaymentDateCount} invoice tampak lunas tetapi tanggal pelunasan kosong. Invoice non-Azalea tersebut ditahan untuk pemeriksaan batas 70 hari.`);
  if (reviewInvoices.length) warnings.push(`${reviewInvoices.length} invoice berstatus Perlu Review. Buka tab Status per Invoice dan Sheet3 untuk melihat alasan pada setiap nomor faktur.`);
  if (missingPriceInvoices.length) warnings.push(`${missingPriceInvoices.length} invoice eligible belum memiliki harga lengkap per barang.`);
  if (grossNetMismatches.length) warnings.push(`${grossNetMismatches.length} invoice memiliki jumlah Total Harga barang berbeda dari Nilai Faktur (diskon/potongan). Komisi per barang telah disesuaikan secara proporsional dengan nilai yang dibayarkan.`);

  return {
    sourceFileName: file.name,
    salesName: parsedSalesName || (detectedSalesNames.length === 1 ? detectedSalesNames[0] : ''),
    detectedSalesNames,
    period,
    invoices: processedInvoices,
    eligibleInvoices,
    excludedInvoices,
    reviewInvoices,
    duplicateInvoiceNumbers,
    grossNetMismatches,
    missingPriceInvoices,
    missingPaymentDateCount,
    totalInvoices: processedInvoices.length,
    totalProductLines: lineCount,
    eligibleProductLines: eligibleLines.length,
    specialProductLines: eligibleLines.filter((product) => product.rate === 0.0005 || product.rate === 0.001).length,
    normalProductLines: eligibleLines.filter((product) => product.rate === 0.002 || product.rate === 0.0025).length,
    totalCommission: eligibleInvoices.reduce((sum, invoice) => sum + invoice.commission, 0),
    totalEligibleGoods: eligibleLines.reduce((sum, product) => sum + (product.totalPrice || 0), 0),
    totalGoodsAll: processedInvoices.reduce((sum, invoice) => sum + invoice.itemTotal, 0),
    criticalIssueCount: new Set(criticalIssues).size,
    warnings,
  };
}

export function mergeParsedReports(reports = [], salesFilter = '') {
  const validReports = (reports || []).filter(Boolean);
  if (!validReports.length) return null;

  const filterNorm = cleanText(salesFilter).toLowerCase();
  const allDetectedSales = [...new Set(
    validReports.flatMap((r) => [
      ...(r.detectedSalesNames || []),
      ...(r.invoices || []).flatMap((inv) => (inv.products || []).map((p) => cleanText(p.salesPerson))),
    ]).filter(Boolean)
  )];

  const mergedInvoices = [];
  for (const rep of validReports) {
    for (const inv of rep.invoices || []) {
      if (!filterNorm) {
        mergedInvoices.push(inv);
        continue;
      }
      const matchedProducts = (inv.products || []).filter(
        (p) => cleanText(p.salesPerson).toLowerCase() === filterNorm
      );
      if (!matchedProducts.length) continue;
      if (matchedProducts.length === inv.products.length) {
        mergedInvoices.push(inv);
      } else {
        const subItemTotal = matchedProducts.reduce((s, p) => s + Number(p.grossPrice ?? p.totalPrice ?? 0), 0);
        const subComm = inv.eligibility?.eligible
          ? matchedProducts.reduce((s, p) => s + Number(p.commission || 0), 0)
          : 0;
        mergedInvoices.push({
          ...inv,
          products: matchedProducts,
          itemTotal: subItemTotal,
          commission: subComm,
        });
      }
    }
  }

  const eligibleInvoices = mergedInvoices.filter((inv) => inv.eligibility?.eligible);
  const excludedInvoices = mergedInvoices.filter((inv) => !inv.eligibility?.eligible);
  const reviewInvoices = mergedInvoices.filter((inv) => inv.eligibility?.status === 'review' || inv.needsPriceReview);
  const missingPaymentDateCount = mergedInvoices.filter(
    (inv) => inv.payment >= inv.invoiceValue && inv.invoiceValue > 0 && !inv.paymentDate && !/AZALEA/i.test(inv.customerName)
  ).length;
  const missingPriceInvoices = mergedInvoices.filter((inv) => inv.needsPriceReview).map((inv) => inv.invoiceNo);
  const grossNetMismatches = mergedInvoices
    .filter((inv) => inv.products.length && Math.abs(inv.itemTotal - inv.invoiceValue) > 1)
    .map((inv) => ({
      invoiceNo: inv.invoiceNo,
      invoiceValue: inv.invoiceValue,
      itemTotal: inv.itemTotal,
      difference: inv.itemTotal - inv.invoiceValue,
    }));
  const duplicateInvoiceNumbers = validReports.flatMap((r) => r.duplicateInvoiceNumbers || []);
  const lineCount = mergedInvoices.reduce((sum, inv) => sum + inv.products.length, 0);
  const eligibleLines = eligibleInvoices.flatMap((inv) => inv.products);
  const criticalIssues = [
    ...reviewInvoices.map((inv) => inv.invoiceNo),
    ...missingPriceInvoices,
    ...duplicateInvoiceNumbers,
  ];

  const warnings = [];
  if (validReports.length > 1) {
    warnings.push(`Gabungan dari ${validReports.length} file Accurate (${mergedInvoices.length} invoice).`);
  }
  if (allDetectedSales.length > 1 && !filterNorm) {
    warnings.push(`Terdeteksi ${allDetectedSales.length} nama sales (${allDetectedSales.join(', ')}). Gunakan filter sales di menu Multi-File & Preset bila perlu memisahkan.`);
  }
  if (duplicateInvoiceNumbers.length) {
    warnings.push(`${duplicateInvoiceNumbers.length} nomor invoice muncul lebih dari sekali. Periksa apakah export berisi duplikasi.`);
  }
  if (missingPaymentDateCount) {
    warnings.push(`${missingPaymentDateCount} invoice tampak lunas tetapi tanggal pelunasan kosong. Invoice non-Azalea tersebut ditahan untuk pemeriksaan batas 70 hari.`);
  }
  if (reviewInvoices.length) {
    warnings.push(`${reviewInvoices.length} invoice berstatus Perlu Review. Buka tab Status per Invoice dan Sheet3 untuk melihat alasan pada setiap nomor faktur.`);
  }
  if (missingPriceInvoices.length) {
    warnings.push(`${missingPriceInvoices.length} invoice eligible belum memiliki harga lengkap per barang.`);
  }
  if (grossNetMismatches.length) {
    warnings.push(`${grossNetMismatches.length} invoice memiliki jumlah Total Harga barang berbeda dari Nilai Faktur (diskon/potongan). Komisi per barang telah disesuaikan secara proporsional dengan nilai yang dibayarkan.`);
  }

  const period = validReports.length === 1
    ? validReports[0].period
    : {
        month: 'Multi-Periode',
        year: validReports.find((r) => r.period?.year)?.period?.year || new Date().getFullYear(),
        label: [...new Set(validReports.map((r) => r.period?.label).filter(Boolean))].join(' + ') || `${validReports.length} File`,
      };

  const singleReportSales = [...new Set(validReports.map((r) => cleanText(r.salesName)).filter(Boolean))];
  const resolvedSalesName = filterNorm
    ? cleanText(salesFilter)
    : (singleReportSales.length === 1 ? singleReportSales[0] : (allDetectedSales.length === 1 ? allDetectedSales[0] : ''));

  return {
    sourceFileName: validReports.map((r) => r.sourceFileName).join(' + '),
    salesName: resolvedSalesName,
    detectedSalesNames: allDetectedSales,
    period,
    invoices: mergedInvoices,
    eligibleInvoices,
    excludedInvoices,
    reviewInvoices,
    duplicateInvoiceNumbers,
    grossNetMismatches,
    missingPriceInvoices,
    missingPaymentDateCount,
    totalInvoices: mergedInvoices.length,
    totalProductLines: lineCount,
    eligibleProductLines: eligibleLines.length,
    specialProductLines: eligibleLines.filter((product) => product.rate === 0.0005 || product.rate === 0.001).length,
    normalProductLines: eligibleLines.filter((product) => product.rate === 0.002 || product.rate === 0.0025).length,
    totalCommission: eligibleInvoices.reduce((sum, inv) => sum + inv.commission, 0),
    totalEligibleGoods: eligibleLines.reduce((sum, product) => sum + (product.totalPrice || 0), 0),
    totalGoodsAll: mergedInvoices.reduce((sum, inv) => sum + inv.itemTotal, 0),
    criticalIssueCount: new Set(criticalIssues).size,
    warnings,
  };
      }
