import test from 'node:test';
import assert from 'node:assert/strict';
import { calculateCommission, evaluateInvoice, getCommissionRate } from '../src/engines/commissionRules.js';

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

test('tanggal pelunasan sebelum tanggal invoice perlu review', () => {
  assert.equal(evaluateInvoice(paidInvoice({ paymentDate: date(2025, 12, 31) })).status, 'review');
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
});
