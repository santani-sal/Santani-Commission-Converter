const SPECIAL_PRODUCT_PATTERNS = [
  /SULPHOS\s*27/i,
  /AMMONIUM\s+CHLORIDA\s*\(\s*UREON\s*\)/i,
  /\bZA\s*(?:CHINA|CINA)\b/i,
  /\bZA\s*\(\s*CINA\s*\)/i,
  /\bKCL\b/i,
  /\bTSP\b/i,
];

export function getCommissionRate(productName = '') {
  return SPECIAL_PRODUCT_PATTERNS.some((pattern) => pattern.test(String(productName))) ? 0.0005 : 0.002;
}

export function calculateCommission(totalPrice, productName) {
  const rate = getCommissionRate(productName);
  return { rate, amount: Math.round(Number(totalPrice || 0) * rate) };
}

export function getPaidDiscountRatio(invoiceValue, payment, itemTotal) {
  const grossTotal = Number(itemTotal || 0);
  const netInvoice = Number(invoiceValue || 0);
  const paidAmount = Number(payment || 0);
  if (grossTotal <= 0 || netInvoice <= 0 || paidAmount <= 0) return 1;
  const paidBasis = Math.min(paidAmount, netInvoice);
  return paidBasis < grossTotal ? paidBasis / grossTotal : 1;
}

export function evaluateInvoice(invoice) {
  const invoiceValue = Number(invoice.invoiceValue || 0);
  const payment = Number(invoice.payment || 0);
  const customer = String(invoice.customerName || '');
  const isAzalea = /AZALEA/i.test(customer);

  if (!invoiceValue || invoiceValue < 0) {
    return { status: 'review', eligible: false, reason: 'Nilai faktur tidak terbaca', daysToPay: null };
  }
  if (payment < invoiceValue) {
    return { status: 'unpaid', eligible: false, reason: 'Pembayaran belum lunas 100%', daysToPay: null };
  }
  if (isAzalea) {
    if (!invoice.invoiceDate) return { status: 'review', eligible: false, reason: 'Tanggal invoice Azalea tidak tersedia', daysToPay: null };
    const daysToPay = invoice.paymentDate ? calendarDays(invoice.invoiceDate, invoice.paymentDate) : null;
    if (daysToPay !== null && daysToPay < 0) return { status: 'review', eligible: false, reason: 'Tanggal pelunasan lebih awal dari invoice', daysToPay };
    return { status: 'azalea', eligible: true, reason: 'Pengecualian pelanggan Azalea', daysToPay };
  }
  if (!invoice.invoiceDate || !invoice.paymentDate) {
    return { status: 'review', eligible: false, reason: 'Tanggal invoice atau pelunasan tidak tersedia', daysToPay: null };
  }
  const daysToPay = calendarDays(invoice.invoiceDate, invoice.paymentDate);
  if (daysToPay < 0) {
    return { status: 'review', eligible: false, reason: 'Tanggal pelunasan lebih awal dari invoice', daysToPay };
  }
  if (daysToPay <= 70) {
    return { status: 'eligible', eligible: true, reason: 'Lunas maksimal 70 hari', daysToPay };
  }
  return { status: 'late', eligible: false, reason: `Lunas setelah ${daysToPay} hari`, daysToPay };
}

function calendarDays(start, end) {
  const a = Date.UTC(start.getFullYear(), start.getMonth(), start.getDate());
  const b = Date.UTC(end.getFullYear(), end.getMonth(), end.getDate());
  return Math.floor((b - a) / 86400000);
}
