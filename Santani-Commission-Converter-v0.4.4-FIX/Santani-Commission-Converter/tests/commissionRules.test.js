import test from 'node:test';
import assert from 'node:assert/strict';
import { calculateCommission, evaluateInvoice, getCommissionRate, getPaidDiscountRatio } from '../src/engines/commissionRules.js';

const date = (year, month, day) => new Date(year, month - 1, day);
const paidInvoice = (overrides = {}) => ({
  invoiceValue: 1000000,
  payment: 1000000,
  invoiceDate: date(2026, 1, 1),
  paymentDate: date(2026, 1, 31),
  customerName: 'TOKO CONTOH',
  ...overrides,
});

test('pembayaran lunas tepat 70 hari tetap eligible', () => {
  assert.equal(evaluateInvoice(paidInvoice({ paymentDate: date(2026, 3, 12) })).status, 'eligible');
});

test('pembayaran lunas 71 hari bukan Azalea tidak eligible', () => {
  assert.equal(evaluateInvoice(paidInvoice({ paymentDate: date(2026, 3, 13) })).status, 'late');
});

test('Azalea tetap eligible setelah 70 hari jika lunas', () => {
  const result = evaluateInvoice(paidInvoice({ customerName: 'AZALEA AGRO PURNAMA', paymentDate: date(2026, 4, 15) }));
  assert.equal(result.status, 'azalea');
  assert.equal(result.eligible, true);
});

test('Azalea yang belum lunas tetap tidak eligible', () => {
  assert.equal(evaluateInvoice(paidInvoice({ customerName: 'AZALEA AGRO', payment: 999999 })).status, 'unpaid');
});

test('invoice lunas non-Azalea tanpa tanggal pelunasan perlu review', () => {
  assert.equal(evaluateInvoice(paidInvoice({ paymentDate: null })).status, 'review');
});

test('pembayaran sebelum atau di hari faktur mendapat bonus CBD +0,05%', () => {
  const early = evaluateInvoice(paidInvoice({ paymentDate: date(2025, 12, 31) }));
  assert.equal(early.status, 'eligible');
  assert.equal(early.eligible, true);
  assert.equal(early.isCbd, true);

  const sameDay = evaluateInvoice(paidInvoice({ paymentDate: date(2026, 1, 1) }));
  assert.equal(sameDay.status, 'eligible');
  assert.equal(sameDay.eligible, true);
  assert.equal(sameDay.isCbd, true);
});

test('produk khusus memakai tarif 0,05%', () => {
  for (const name of ['SULPHOS 27', 'AMMONIUM CHLORIDA (UREON)', 'ZA China', 'ZA (Cina)', 'KCL 50 KG', 'TSP']) {
    assert.equal(getCommissionRate(name), 0.0005, name);
  }
});

test('produk umum memakai tarif 0,20% dan tidak false-positive pada KCLAMP', () => {
  assert.equal(getCommissionRate('NPK 16-16-16'), 0.002);
  assert.equal(getCommissionRate('KCLAMP'), 0.002);
});

test('komisi dihitung per barang dan dibulatkan ke rupiah', () => {
  assert.deepEqual(calculateCommission(1000000, 'KCL'), { rate: 0.0005, amount: 500 });
  assert.deepEqual(calculateCommission(1000000, 'NPK'), { rate: 0.002, amount: 2000 });
  assert.deepEqual(calculateCommission(1000000, 'KCL', { isCbd: true }), { rate: 0.001, amount: 1000 });
  assert.deepEqual(calculateCommission(1000000, 'NPK', { isCbd: true }), { rate: 0.0025, amount: 2500 });
});

test('komisi per barang disesuaikan proporsional saat faktur mendapat diskon', () => {
  const ratio = getPaidDiscountRatio(1138500, 1150000);
  assert.equal(ratio, 0.99);
  assert.deepEqual(calculateCommission(Math.round(500000 * ratio), 'MANZUR'), { rate: 0.002, amount: 990 });
  assert.deepEqual(calculateCommission(Math.round(650000 * ratio), 'Kieserite China'), { rate: 0.002, amount: 1287 });
});

test('rasio diskon tetap 1 saat tidak ada diskon atau data total nol', () => {
  assert.equal(getPaidDiscountRatio(1000000, 1000000), 1);
  assert.equal(getPaidDiscountRatio(1200000, 1000000), 1);
  assert.equal(getPaidDiscountRatio(1000000, 0), 1);
});
