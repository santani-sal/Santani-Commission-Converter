const SPECIAL_PRODUCT_PATTERNS = [
  /SULPHOS\s*27/i,
  /AMMONIUM\s+CHLORIDA\s*\(\s*UREON\s*\)/i,
  /\bZA\s*(?:CHINA|CINA)\b/i,
  /\bZA\s*\(\s*CINA\s*\)/i,
  /\bKCL\b/i,
  /\bTSP\b/i,
];

export const CBD_BONUS_RATE = 0.0005;

export function getCommissionRate(productName = '', { isCbd = false } = {}) {
  const base = SPECIAL_PRODUCT_PATTERNS.some((pattern) => pattern.test(String(productName))) ? 0.0005 : 0.002;
  return Number((base + (isCbd ? CBD_BONUS_RATE : 0)).toFixed(4));
}

export function calculateCommission(totalPrice, productName, options = {}) {
  const rate = getCommissionRate(productName, options);
  return { rate, amount: Math.round(Number(totalPrice || 0) * rate) };
}

export function getPaidDiscountRatio(invoiceValue, itemTotal) {
  const grossTotal = Number(itemTotal || 0);
  const netInvoice = Number(invoiceValue || 0);
  if (grossTotal <= 0 || netInvoice <= 0) return 1;
  return netInvoice < grossTotal ? netInvoice / grossTotal : 1;
}

export function evaluateInvoice(invoice) {
  const invoiceValue = Number(invoice.invoiceValue || 0);
  const payment = Number(invoice.payment || 0);
  const customer = String(invoice.customerName || '');
  const isAzalea = /AZALEA/i.test(customer);

  if (!invoiceValue || invoiceValue < 0) {
    return { status: 'review', eligible: false, isCbd: false, reason: 'Nilai faktur tidak terbaca', daysToPay: null };
  }
  if (payment < invoiceValue) {
    return { status: 'unpaid', eligible: false, isCbd: false, reason: 'Pembayaran belum lunas 100%', daysToPay: null };
  }
  if (isAzalea) {
    if (!invoice.invoiceDate) return { status: 'review', eligible: false, isCbd: false, reason: 'Tanggal invoice Azalea tidak tersedia', daysToPay: null };
    const daysToPay = invoice.paymentDate ? calendarDays(invoice.invoiceDate, invoice.paymentDate) : null;
    const isCbd = daysToPay !== null && daysToPay <= 0;
    return {
      status: 'azalea',
      eligible: true,
      isCbd,
      reason: isCbd ? 'Pengecualian pelanggan Azalea (CBD)' : 'Pengecualian pelanggan Azalea',
      daysToPay,
    };
  }
  if (!invoice.invoiceDate || !invoice.paymentDate) {
    return { status: 'review', eligible: false, isCbd: false, reason: 'Tanggal invoice atau pelunasan tidak tersedia', daysToPay: null };
  }
  const daysToPay = calendarDays(invoice.invoiceDate, invoice.paymentDate);
  if (daysToPay <= 0) {
    return {
      status: 'eligible',
      eligible: true,
      isCbd: true,
      reason: daysToPay < 0 ? 'CBD (pembayaran lebih awal)' : 'CBD (lunas di hari faktur)',
      daysToPay,
    };
  }
  if (daysToPay <= 70) {
    return { status: 'eligible', eligible: true, isCbd: false, reason: 'Lunas maksimal 70 hari', daysToPay };
  }
  return { status: 'late', eligible: false, isCbd: false, reason: `Lunas setelah ${daysToPay} hari`, daysToPay };
}

function calendarDays(start, end) {
  const a = Date.UTC(start.getFullYear(), start.getMonth(), start.getDate());
  const b = Date.UTC(end.getFullYear(), end.getMonth(), end.getDate());
  return Math.floor((b - a) / 86400000);
}
