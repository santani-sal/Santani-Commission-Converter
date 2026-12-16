import { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle, ArrowDownToLine, ArrowRight, BookOpen, Calculator, Check, CheckCircle2,
  ChevronLeft, ChevronRight, Clock3, FileCheck2, FileSpreadsheet, FileUp, FolderOpen,
  History, House, Layers, LockKeyhole, Menu, RotateCcw, Search, ShieldCheck, Sparkles, UploadCloud, Users, Wallet,
  X, Zap,
} from 'lucide-react';
import AnimeMascot from './components/AnimeMascot.jsx';
import { mergeParsedReports, parseAccurateOnlyFile } from './engines/accurateOnlyParser.js';
import { exportCommissionWorkbook } from './engines/excelExporter.js';

const rupiah = (value) => new Intl.NumberFormat('id-ID', { style: 'currency', currency: 'IDR', maximumFractionDigits: 0 }).format(Number(value || 0));
const number = (value) => new Intl.NumberFormat('id-ID').format(Number(value || 0));
const parseNumericInput = (raw) => {
  const digits = String(raw || '').replace(/[^\d]/g, '');
  return digits ? Number(digits) : 0;
};
const formatNumericInput = (val) => (Number(val) > 0 ? number(val) : '');
const MONTH_SHORTS = ['JAN', 'FEB', 'MAR', 'APR', 'MEI', 'JUN', 'JUL', 'AGU', 'SEP', 'OKT', 'NOV', 'DES'];
const MONTH_FULLS = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const MAX_FA = 5;
const PRESET_STORAGE_KEY = 'santani_arfa_preset_v1';
function loadSavedPreset() {
  try {
    const raw = window.localStorage.getItem(PRESET_STORAGE_KEY);
    if (!raw) return null;
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : null;
  } catch {
    return null;
  }
}
const evenFaPercents = (count) => {
  const c = Math.max(1, Math.min(MAX_FA, Number(count || 1)));
  const each = Math.round((40 / c) * 100) / 100;
  return Array.from({ length: MAX_FA }, (_, idx) => {
    if (idx >= c) return 0;
    if (idx === c - 1) return Math.round((40 - each * (c - 1)) * 100) / 100;
    return each;
  });
};
const dateText = (value) => value ? new Intl.DateTimeFormat('id-ID', { day: '2-digit', month: 'short', year: 'numeric' }).format(value) : '—';
const statusMeta = {
  eligible: { label: 'Lunas ≤ 70 hari', tone: 'good' },
  azalea: { label: 'Azalea · pengecualian', tone: 'special' },
  late: { label: 'Lunas > 70 hari', tone: 'late' },
  unpaid: { label: 'Belum lunas', tone: 'muted' },
  review: { label: 'Perlu review', tone: 'review' },
};

function StatusPill({ status }) {
  const meta = statusMeta[status] || statusMeta.review;
  return <span className={`status-pill ${meta.tone}`}><i />{meta.label}</span>;
}

function getDefaultName(fileName = '') {
  const stripped = fileName.replace(/\.[^.]+$/, '').replace(/[_-]+/g, ' ');
  const months = /\b(JANUARI|JAN|FEBRUARI|FEB|MARET|MAR|APRIL|APR|MEI|MAY|JUNI|JUN|JULI|JUL|AGUSTUS|AGU|SEP(?:TEMBER)?|OKT(?:OBER)?|NOV(?:EMBER)?|DES(?:EMBER)?)\b.*$/i;
  const candidate = stripped.replace(months, '').replace(/\b20\d{2}\b/g, '').replace(/\b(LAPORAN|PENJUALAN|KOMISI|ACCURATE|EXPORT|CONTOH)\b/ig, '').replace(/[()0-9]+/g, ' ').replace(/[ _-]+/g, ' ').trim();
  return candidate.length >= 3 ? candidate : '';
}

function JapanScenery() {
  return (
    <div className="japan-scenery" aria-hidden="true">
      <div className="scenery-cloud cloud-one" />
      <div className="scenery-cloud cloud-two" />
      <svg className="fuji-art" viewBox="0 0 300 110" fill="none">
        <path d="M20 104 108 21l18 18 20-27 18 29 18-16 100 79H20Z" fill="#D6EAF4" />
        <path d="m108 21 18 18 20-27 18 29 18-16-18 8-18-12-20 19-18-9Z" fill="#fff" />
        <path d="M20 104h280" stroke="#B4D7E5" strokeWidth="3" />
        <path d="M56 104c30-16 56-18 87-9 37-12 74-7 109 9" stroke="#A8CDB7" strokeWidth="4" />
      </svg>
      <svg className="torii-art" viewBox="0 0 90 100" fill="none">
        <path d="M10 15h70M5 23h80M19 23l7 67m38-67-7 67M24 54h42M28 65h34" stroke="#C4473B" strokeWidth="7" strokeLinecap="round" />
        <path d="M16 14c16-7 42-7 58 0" stroke="#9B332C" strokeWidth="5" strokeLinecap="round" />
      </svg>
      <span className="petal petal-one">✿</span><span className="petal petal-two">✿</span><span className="petal petal-three">✧</span><span className="petal petal-four">✿</span>
    </div>
  );
}

export default function App() {
  const [summaryMonth, setSummaryMonth] = useState('all');
  const fileInput = useRef(null);
  const [file, setFile] = useState(null);
  const [salesName, setSalesName] = useState('');
  const [parsedData, setParsedData] = useState(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState('');
  const [dragActive, setDragActive] = useState(false);
  const [activeTab, setActiveTab] = useState('detail');
  const [search, setSearch] = useState('');
  const [page, setPage] = useState(1);
  const [acknowledgeReview, setAcknowledgeReview] = useState(false);
  const [singleSalesConfirmed, setSingleSalesConfirmed] = useState(false);
  const [mobileMenu, setMobileMenu] = useState(false);
  const [success, setSuccess] = useState('');
  const multiFileInput = useRef(null);
  const [multiFiles, setMultiFiles] = useState([]);
  const [rawReports, setRawReports] = useState([]);
  const [selectedSalesFilter, setSelectedSalesFilter] = useState('');
  const [savedPreset] = useState(() => loadSavedPreset());
  const [monthlyTotals, setMonthlyTotals] = useState(() => Array(12).fill(0));
  const [monthlyFaCounts, setMonthlyFaCounts] = useState(() => (
    Array.isArray(savedPreset?.monthlyFaCounts) && savedPreset.monthlyFaCounts.length === 12
      ? savedPreset.monthlyFaCounts
      : Array(12).fill(1)
  ));
  const [monthlyFaPercents, setMonthlyFaPercents] = useState(() => (
    Array.isArray(savedPreset?.monthlyFaPercents) && savedPreset.monthlyFaPercents.length === 12
      ? savedPreset.monthlyFaPercents
      : Array.from({ length: 12 }, () => evenFaPercents(1))
  ));
  const [faNames, setFaNames] = useState(() => (
    Array.isArray(savedPreset?.faNames) && savedPreset.faNames.length === MAX_FA
      ? savedPreset.faNames
      : ['FA 1', 'FA 2', 'FA 3', 'FA 4', 'FA 5']
  ));

  useEffect(() => {
    try {
      window.localStorage.setItem(
        PRESET_STORAGE_KEY,
        JSON.stringify({ faNames, monthlyFaCounts, monthlyFaPercents }),
      );
    } catch {
      // ignore storage quota errors
    }
  }, [faNames, monthlyFaCounts, monthlyFaPercents]);

  const data = useMemo(() => parsedData ? { ...parsedData, salesName: salesName.trim() || parsedData.salesName || 'Nama sales belum diisi' } : null, [parsedData, salesName]);
  const detailRows = useMemo(() => data?.eligibleInvoices.flatMap((invoice) => invoice.products.map((product) => ({
    invoiceNo: invoice.invoiceNo, invoiceDate: invoice.invoiceDate, customerName: invoice.customerName,
    productName: product.name, totalPrice: product.totalPrice, rate: product.rate, commission: product.commission,
    daysToPay: invoice.eligibility.daysToPay, status: invoice.eligibility.status,
  }))) || [], [data]);
  const invoiceRows = data?.invoices || [];
  const isNameReady = Boolean(salesName.trim() || parsedData?.salesName);
  const canDownload = Boolean(data && isNameReady && data.criticalIssueCount === 0);
  const pageSize = 8;
  const visibleRows = useMemo(() => {
    const base = activeTab === 'detail' ? detailRows : invoiceRows;
    const query = search.trim().toLowerCase();
    const filtered = query ? base.filter((row) => [row.invoiceNo, row.customerName, row.productName, row.name].some((value) => String(value || '').toLowerCase().includes(query))) : base;
    return { filtered, pageRows: filtered.slice((page - 1) * pageSize, page * pageSize) };
  }, [activeTab, detailRows, invoiceRows, search, page]);
  const totalPages = Math.max(1, Math.ceil(visibleRows.filtered.length / pageSize));

  function selectFile(nextFile) {
    if (!nextFile) return;
    setFile(null); setParsedData(null); setError(''); setSuccess(''); setAcknowledgeReview(false); setSingleSalesConfirmed(false); setPage(1); setSalesName('');
    if (!/\.(csv|xlsx|xls)$/i.test(nextFile.name)) {
      setError('Format file belum didukung. Pilih CSV, XLSX, atau XLS dari Accurate.');
      if (fileInput.current) fileInput.current.value = '';
      return;
    }
    if (nextFile.size > 50 * 1024 * 1024) {
      setError('Ukuran file maksimal 50 MB. Export Accurate ini terlalu besar untuk diproses pada browser.');
      if (fileInput.current) fileInput.current.value = '';
      return;
    }
    setFile(nextFile);
    setSalesName(getDefaultName(nextFile.name));
  }

  function applyParsedResult(result, fileCount = 1, overrideSalesName = '') {
    setParsedData(result);
    if (overrideSalesName) {
      setSalesName(overrideSalesName);
    } else if (!salesName.trim() && result.salesName) {
      setSalesName(result.salesName);
    }
    const nextMonthly = Array(12).fill(0);
    for (const inv of result.eligibleInvoices) {
      if (inv.invoiceDate instanceof Date && !Number.isNaN(inv.invoiceDate.getTime())) {
        nextMonthly[inv.invoiceDate.getMonth()] += Number(inv.commission || 0);
      }
    }
    if (nextMonthly.reduce((a, b) => a + b, 0) === 0 && result.totalCommission > 0) {
      const idx = MONTH_FULLS.findIndex((m) => m.toUpperCase() === String(result.period?.month || '').toUpperCase());
      nextMonthly[idx >= 0 ? idx : 0] = result.totalCommission;
    }
    setMonthlyTotals(nextMonthly);
    setActiveTab('detail'); setPage(1); setSearch('');
    const prefix = fileCount > 1 ? `Gabungan ${fileCount} file: ` : '';
    setSuccess(`${prefix}Berhasil membaca ${number(result.totalInvoices)} invoice dan ${number(result.totalProductLines)} baris barang. Periksa catatan validasi sebelum download.`);
  }

  async function processFile() {
    if (!file) { setError('Pilih file export Accurate terlebih dahulu.'); return; }
    if (!singleSalesConfirmed) { setError('Konfirmasi bahwa file Accurate sudah difilter khusus untuk satu sales.'); return; }
    setBusy(true); setError(''); setSuccess(''); setParsedData(null); setAcknowledgeReview(false);
    try {
      const result = await parseAccurateOnlyFile(file);
      setRawReports([result]);
      setSelectedSalesFilter('');
      applyParsedResult(result, 1);
    } catch (exception) {
      setError(exception.message || 'File tidak dapat dibaca. Periksa format export Accurate.');
    } finally { setBusy(false); }
  }

  async function processMultiFiles() {
    if (!multiFiles.length) { setError('Pilih minimal satu file Accurate di menu Multi-File.'); return; }
    setBusy(true); setError(''); setSuccess(''); setParsedData(null); setAcknowledgeReview(false);
    try {
      const reports = [];
      for (const f of multiFiles) {
        reports.push(await parseAccurateOnlyFile(f));
      }
      setRawReports(reports);
      setSelectedSalesFilter('');
      const merged = mergeParsedReports(reports, '');
      applyParsedResult(merged, reports.length);
    } catch (exception) {
      setError(exception.message || 'Sebagian file tidak dapat dibaca. Periksa format export Accurate.');
    } finally { setBusy(false); }
  }

  function applySalesFilter(nextSales) {
    setSelectedSalesFilter(nextSales);
    if (!rawReports.length) return;
    const merged = mergeParsedReports(rawReports, nextSales);
    if (merged) {
      applyParsedResult(merged, rawReports.length, nextSales);
    }
  }

  function resetFaPreset() {
    setFaNames(['FA 1', 'FA 2', 'FA 3', 'FA 4', 'FA 5']);
    setMonthlyFaCounts(Array(12).fill(1));
    setMonthlyFaPercents(Array.from({ length: 12 }, () => evenFaPercents(1)));
    try {
      window.localStorage.removeItem(PRESET_STORAGE_KEY);
    } catch {
      // ignore
    }
    setSuccess('Preset FA dikembalikan ke default (1 FA · 40%).');
  }

  async function downloadWorkbook() {
    if (!data || (data.criticalIssueCount > 0 && !acknowledgeReview)) return;
    setBusy(true); setError('');
    try {
      const triggerDownload = (buffer, report) => {
        const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
        const anchor = document.createElement('a');
        anchor.href = url;
        const safeName = (report.salesName || data.salesName).replace(/[^a-z0-9_-]+/gi, '_').replace(/^_+|_+$/g, '');
        const periodSlug = (report.period?.label || data.period.label).replace(/\s+/g, '_');
        anchor.download = `KOMISI_${safeName}_${periodSlug}.xlsx`;
        document.body.appendChild(anchor); anchor.click(); anchor.remove();
        window.setTimeout(() => URL.revokeObjectURL(url), 1500);
      };

      if (rawReports.length > 1) {
        for (let i = 0; i < rawReports.length; i += 1) {
          const singleReport = selectedSalesFilter ? mergeParsedReports([rawReports[i]], selectedSalesFilter) : rawReports[i];
          const isLast = i === rawReports.length - 1;
          const buffer = await exportCommissionWorkbook({
            ...singleReport,
            salesName: salesName.trim() || singleReport.salesName || data.salesName,
            includeArFaSheets: isLast,
            arFaConfig: { monthlyTotals, monthlyFaCounts, monthlyFaPercents, faNames },
          });
          triggerDownload(buffer, singleReport);
          if (!isLast) await new Promise((r) => window.setTimeout(r, 350));
        }
        setSuccess(`Berhasil membuat ${rawReports.length} file Excel per bulan (rincian & summary AR-FA ada di file bulan terakhir).`);
      } else {
        const workbookData = { ...data, includeArFaSheets: true, arFaConfig: { monthlyTotals, monthlyFaCounts, monthlyFaPercents, faNames } };
        const buffer = await exportCommissionWorkbook(workbookData);
        triggerDownload(buffer, data);
        setSuccess('Laporan Excel berhasil dibuat. Periksa Sheet3 untuk catatan validasi.');
      }
    } catch (exception) {
      setError(exception.message || 'Gagal membuat Excel.');
    } finally { setBusy(false); }
  }

  function resetAll() {
    setFile(null); setMultiFiles([]); setRawReports([]); setSelectedSalesFilter(''); setParsedData(null); setSalesName(''); setError(''); setSuccess(''); setSearch(''); setAcknowledgeReview(false); setSingleSalesConfirmed(false); setPage(1);
    setMonthlyTotals(Array(12).fill(0));
    if (fileInput.current) fileInput.current.value = '';
    if (multiFileInput.current) multiFileInput.current.value = '';
  }

  function handleDrop(event) {
    event.preventDefault(); setDragActive(false);
    const dropped = event.dataTransfer.files?.[0];
    if (dropped) selectFile(dropped);
  }

  const counts = data ? {
    eligible: data.invoices.filter((x) => x.eligibility.status === 'eligible').length,
    azalea: data.invoices.filter((x) => x.eligibility.status === 'azalea').length,
    late: data.invoices.filter((x) => x.eligibility.status === 'late').length,
    unpaid: data.invoices.filter((x) => x.eligibility.status === 'unpaid').length,
    review: data.reviewInvoices.length,
  } : { eligible: 0, azalea: 0, late: 0, unpaid: 0, review: 0 };
  const rateSummary = data ? (() => {
    const eligibleProducts = data.eligibleInvoices.flatMap((x) => x.products);
    const makeRateRow = (rate, targetRate, tone, cbdOnly = false) => {
      const matched = eligibleProducts.filter((x) => x.rate === targetRate);
      return {
        rate,
        lines: matched.length,
        goods: matched.reduce((s, x) => s + x.totalPrice, 0),
        commission: matched.reduce((s, x) => s + x.commission, 0),
        tone,
        cbdOnly,
      };
    };
    return [
      makeRateRow('0,25% (CBD)', 0.0025, 'normal', true),
      makeRateRow('0,20%', 0.002, 'normal', false),
      makeRateRow('0,10% (CBD)', 0.001, 'special', true),
      makeRateRow('0,05%', 0.0005, 'special', false),
    ].filter((row) => !row.cbdOnly || row.lines > 0);
  })() : [];
  const statusTotal = data?.totalInvoices || 0;
  const donutParts = [counts.eligible, counts.azalea, counts.late, counts.unpaid, counts.review];
  const donutColors = ['#24a35d', '#9c78db', '#f2ad33', '#b8c5c2', '#ed6a67'];
  let donutCursor = 0;
  const donutGradient = data ? `conic-gradient(${donutParts.map((value, index) => { const start = donutCursor; donutCursor += statusTotal ? value / statusTotal * 100 : 0; return `${donutColors[index]} ${start}% ${donutCursor}%`; }).join(', ')})` : 'conic-gradient(#e8efea 0 100%)';

  const nonZeroMonthIdxs = monthlyTotals
    .map((t, m) => (Number(t) > 0 ? m : -1))
    .filter((m) => m >= 0);
  const activeMonthIdxs = nonZeroMonthIdxs.length > 0
    ? nonZeroMonthIdxs
    : [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11];
  const maxActiveFa = Math.max(
    1,
    ...activeMonthIdxs.map((m) => Math.max(1, Math.min(MAX_FA, Number(monthlyFaCounts[m] || 1)))),
  );
  const yearLabel = data?.period?.year || new Date().getFullYear();
  const periodSummaryLabel = nonZeroMonthIdxs.length === 1
    ? `${MONTH_SHORTS[activeMonthIdxs[0]]} ${yearLabel}`
    : nonZeroMonthIdxs.length > 1
      ? `${MONTH_SHORTS[activeMonthIdxs[0]]} s/d ${MONTH_SHORTS[activeMonthIdxs[activeMonthIdxs.length - 1]]} ${yearLabel}`
      : `Jan s/d Des ${yearLabel}`;

  const summaryRows = [
    {
      label: `${(salesName.trim() || parsedData?.salesName || 'AR').toUpperCase()} (AR)`,
      vals: activeMonthIdxs.map((m) => Math.round((monthlyTotals[m] || 0) * 0.6)),
    },
    ...Array.from({ length: maxActiveFa }, (_, faIdx) => ({
      label: `${(faNames[faIdx] || `FA ${faIdx + 1}`).toUpperCase()} (FA)`,
      vals: activeMonthIdxs.map((m) => {
        const t = monthlyTotals[m] || 0;
        const c = Math.max(1, Math.min(MAX_FA, Number(monthlyFaCounts[m] || 1)));
        const pct = (monthlyFaPercents[m]?.[faIdx] ?? evenFaPercents(c)[faIdx]) || 0;
        return faIdx < c ? Math.round((t * pct) / 100) : 0;
      }),
    })),
  ];
  const detectedSalesOptions = [...new Set([
    ...(parsedData?.detectedSalesNames || []),
    ...rawReports.flatMap((r) => r.detectedSalesNames || []),
  ].filter(Boolean))];
  const selectedMonth = activeMonthIdxs.includes(Number(summaryMonth)) ? summaryMonth : 'all';
  const months = selectedMonth === 'all' ? activeMonthIdxs : [Number(selectedMonth)];
  const period = selectedMonth === 'all' ? periodSummaryLabel : MONTH_SHORTS[selectedMonth] + ' ' + yearLabel;
  const displaySummaryRows = selectedMonth === 'all' ? summaryRows : summaryRows
    .slice(0, 1 + Number(monthlyFaCounts[selectedMonth] || 1))
    .map(row => ({ ...row, vals: [row.vals[activeMonthIdxs.indexOf(Number(selectedMonth))]] }));
  const summaryMonthTotals = months.map((_, idx) => displaySummaryRows.reduce((s, r) => s + r.vals[idx], 0));
  const summaryGrandTotal = summaryMonthTotals.reduce((a, b) => a + b, 0);

  function printSummary() {
    const report = document.querySelector('.arfa-summary-wrap').cloneNode(true);
    report.id = 'commission-print';
    report.querySelector('.subsection-heading').remove();
    report.querySelector('.summary-controls').remove();
    document.body.appendChild(report);
    try { window.print(); } finally { report.remove(); }
  }

  return (
    <div className="app-shell">
      <aside className={`sidebar ${mobileMenu ? 'sidebar-open' : ''}`}>
        <div className="sidebar-brand">
          <div className="brand-mark"><img src={`${import.meta.env.BASE_URL}logo-santani.png`} alt="Logo Santani" /></div>
          <div className="brand-copy"><strong>Santani</strong><span>Agro Lestari</span></div>
          <button className="mobile-close" onClick={() => setMobileMenu(false)} aria-label="Tutup menu"><X size={20}/></button>
        </div>
        <div className="side-caption">MENU UTAMA</div>
        <nav className="side-nav">
          <a className="active" href="#beranda" onClick={() => setMobileMenu(false)}><span><House size={19}/></span>Beranda</a>
          <a href="#upload" onClick={() => setMobileMenu(false)}><span><Calculator size={19}/></span>Hitung Komisi</a>
          <a href="#hasil" onClick={() => setMobileMenu(false)}><span><History size={19}/></span>Hasil Perhitungan</a>
          <a href="#pembagian" onClick={() => setMobileMenu(false)}><span><Users size={19}/></span>Pembagian AR-FA</a>
          <a href="#multi-tools" onClick={() => setMobileMenu(false)}><span><Layers size={19}/></span>Multi-File &amp; Preset</a>
          <a href="#aturan" onClick={() => setMobileMenu(false)}><span><BookOpen size={19}/></span>Aturan Komisi</a>
        </nav>
        <div className="sidebar-bottom">
          <div className="sidebar-speech"><span className="speech-kicker">Ayo hitung komisi!</span><b>Satu file dari Accurate, langsung beres.</b><span>Semangat! ✨</span></div>
          <div className="sidebar-mascot-wrap"><AnimeMascot small/><span className="mascot-note">Ganbatte!</span></div>
          <div className="privacy-note"><LockKeyhole size={15}/><span>File diproses di perangkat ini, tidak dikirim ke server.</span></div>
          <span className="version">SANTANI TOOLS · v0.4.3</span>
        </div>
      </aside>

      {mobileMenu && <button className="mobile-scrim" onClick={() => setMobileMenu(false)} aria-label="Tutup menu" />}

      <main className="main-content" id="beranda">
        <header className="topbar">
          <button className="mobile-menu" onClick={() => setMobileMenu(true)} aria-label="Buka menu"><Menu size={21}/></button>
          <div className="mobile-brand"><img src={`${import.meta.env.BASE_URL}logo-santani.png`} alt="Logo Santani" /><b>Santani Commission</b></div>
          <div className="topbar-brand">
            <img src={`${import.meta.env.BASE_URL}logo-santani.png`} alt="Logo Santani" />
            <div><strong>Santani Commission Converter</strong><span>Hitung Komisi Sales Otomatis dari Export Accurate</span></div>
          </div>
          <div className="topbar-right"><span className="secure-badge"><ShieldCheck size={15}/> Data aman · lokal</span><div className="user-avatar">AR</div><div className="user-label"><b>AR Santani</b><span>Finance & Administration</span></div><ChevronRight className="profile-chevron" size={16}/></div>
          <JapanScenery />
        </header>

        <section className="welcome-rules-row">
          <div className="welcome-card">
            <div className="welcome-character"><AnimeMascot/><span className="character-spark character-spark-one">✦</span><span className="character-spark character-spark-two">✧</span></div>
            <div className="welcome-copy">
              <span className="eyebrow"><Sparkles size={14}/> SANTANI FINANCE WORKSPACE</span>
              <h1>Halo, Tim Santani! <span className="wave">👋</span></h1>
              <p>Siap hitung komisi sales hari ini? Cukup upload <b>satu file export Accurate</b>. Axiom akan membaca invoice, memeriksa pelunasan, dan menghitung komisi per barang secara otomatis.</p>
              <div className="welcome-chips"><span><Check size={14}/> Satu file saja</span><span><Check size={14}/> Hitung otomatis</span><span><Check size={14}/> CSV / XLSX</span></div>
            </div>
            <div className="hero-speech"><span>Yuk, hitung komisi sales lebih cepat! 🌸</span></div>
          </div>
          <aside className="rules-card" id="aturan">
            <div className="rules-card-title"><span className="bulb-icon">💡</span><div><span className="eyebrow">ATURAN OTOMATIS</span><h2>Aturan perhitungan komisi</h2></div></div>
            <div className="rules-checklist">
              <div><CheckCircle2/><b>Tarif 0,05%</b><span>SULPHOS 27, AMMONIUM CHLORIDA (UREON), ZA Cina, KCL, TSP.</span></div>
              <div><CheckCircle2/><b>Tarif 0,20%</b><span>Produk lainnya.</span></div>
              <div><CheckCircle2/><b>Lunas maksimal 70 hari</b><span>Dihitung dari tanggal invoice hingga tanggal pelunasan.</span></div>
              <div><CheckCircle2/><b>Pengecualian Azalea</b><span>Tetap dihitung meskipun lunas lebih dari 70 hari.</span></div>
            </div>
            <div className="rules-card-cat"><span className="cat-face">🐱</span><span>Meow! Pastikan data invoice lengkap, ya.</span></div>
          </aside>
        </section>

        <section className="stepper" aria-label="Tahapan proses">
          <div className={`step-card ${file ? 'step-done' : 'step-active'}`}><span className="step-number">{file ? <Check size={18}/> : '1'}</span><span className="step-icon blue"><UploadCloud size={34}/></span><div><b>Upload file Accurate</b><small>CSV atau XLSX</small></div></div>
          <ChevronRight className="step-arrow" size={27}/>
          <div className={`step-card ${parsedData ? 'step-done' : ''}`}><span className="step-number purple">{parsedData ? <Check size={18}/> : '2'}</span><span className="step-icon purple"><Zap size={32}/></span><div><b>Proses & hitung komisi</b><small>Baca data dan validasi</small></div></div>
          <ChevronRight className="step-arrow" size={27}/>
          <div className={`step-card ${canDownload ? 'step-done' : ''}`}><span className="step-number">{canDownload ? <Check size={18}/> : '3'}</span><span className="step-icon green"><FileSpreadsheet size={34}/></span><div><b>Download laporan</b><small>Excel · 5 sheet</small></div></div>
        </section>

        <div className="workspace-grid">
          <section className="upload-card" id="upload">
            <div className="section-heading"><div><span className="eyebrow">LANGKAH 1</span><h2>Upload file Accurate</h2><p>Ambil satu export penjualan yang sudah difilter untuk satu sales.</p></div><span className="heading-sticker"><FileUp size={22}/></span></div>
            <div className={`dropzone ${dragActive ? 'drag-active' : ''} ${file ? 'has-file' : ''}`} onDragOver={(e) => { e.preventDefault(); setDragActive(true); }} onDragLeave={() => setDragActive(false)} onDrop={handleDrop}>
              <div className="upload-cloud"><UploadCloud size={47}/></div>
              <b>{file ? file.name : 'Drag & drop file Accurate di sini'}</b>
              <span>{file ? `${(file.size / 1024 / 1024).toFixed(2)} MB · Siap diproses` : 'atau klik tombol di bawah untuk memilih file'}</span>
              <button className="button button-green upload-pick" type="button" onClick={() => fileInput.current?.click()}><FolderOpen size={18}/>{file ? 'Ganti File' : 'Pilih File Accurate'}</button>
              <input ref={fileInput} type="file" accept=".csv,.xlsx,.xls" onChange={(e) => selectFile(e.target.files?.[0] || null)} />
              <small>Format .CSV, .XLSX, atau .XLS · Maksimal 50 MB</small>
            </div>
            {file && <div className="selected-file"><span className="selected-file-icon"><FileSpreadsheet size={24}/></span><div><b>{file.name}</b><small>{(file.size / 1024 / 1024).toFixed(2)} MB · File siap diproses</small></div><CheckCircle2 className="selected-check" size={21}/><button onClick={resetAll} aria-label="Hapus file"><X size={17}/></button></div>}
            <div className="sales-field"><label htmlFor="sales-name">Nama sales</label><input id="sales-name" value={salesName} onChange={(e) => setSalesName(e.target.value)} placeholder="Contoh: IRWANTO" maxLength={60}/><small>Otomatis dibaca dari nama file jika tersedia. Silakan koreksi jika perlu.</small></div>
            <label className="sales-confirm"><input type="checkbox" checked={singleSalesConfirmed} onChange={(e) => setSingleSalesConfirmed(e.target.checked)}/><span><b>File ini hanya berisi transaksi satu sales.</b><small>Export Accurate contoh belum memiliki kolom nama sales. Pastikan sudah difilter untuk satu sales, bukan gabungan.</small></span></label>
            <div className="privacy-line"><LockKeyhole size={14}/><span>Privat · file hanya diproses di browser</span></div>
            <button className="button button-primary process-button" onClick={processFile} disabled={!file || busy || !singleSalesConfirmed}>
              {busy ? <><span className="button-spinner"/> Sedang memproses...</> : <>🚀 Proses perhitungan komisi <ArrowRight size={18}/></>}
            </button>
            {error && <div className="alert alert-error"><AlertCircle size={18}/><span>{error}</span></div>}
            {success && <div className="alert alert-success"><CheckCircle2 size={18}/><span>{success}</span></div>}
          </section>

          <section className="analysis-card" id="hasil">
            <div className="analysis-heading"><div><span className="eyebrow">LANGKAH 2 · HASIL ANALISIS</span><h2>Hasil perhitungan</h2><p>{data ? `${data.salesName} · ${data.period.label}` : 'Ringkasan akan muncul setelah file Accurate diproses.'}</p></div><span className={`analysis-status ${data ? 'ready' : ''}`}>{data ? <><CheckCircle2 size={15}/> Proses selesai</> : <><Clock3 size={15}/> Menunggu file</>}</span></div>
            <div className="kpi-grid">
              <div className="kpi-card blue"><span className="kpi-icon"><FileSpreadsheet size={21}/></span><div><b>{data ? number(data.totalInvoices) : '—'}</b><small>Total invoice</small></div></div>
              <div className="kpi-card green"><span className="kpi-icon"><CheckCircle2 size={22}/></span><div><b>{data ? number(data.eligibleInvoices.length) : '—'}</b><small>Invoice eligible</small></div></div>
              <div className="kpi-card amber"><span className="kpi-icon"><FileCheck2 size={21}/></span><div><b>{data ? number(data.eligibleProductLines) : '—'}</b><small>Baris barang eligible</small></div></div>
              <div className="kpi-card violet"><span className="kpi-icon"><Wallet size={22}/></span><div><b className="money-kpi">{data ? rupiah(data.totalCommission) : '—'}</b><small>Total komisi sementara</small></div></div>
            </div>

            <div className="analysis-lower">
              <div className="rate-summary">
                <div className="subsection-heading"><h3><span className="mini-leaf">✿</span> Rincian komisi per tarif</h3><small>Dasar perhitungan: Total Harga tiap barang</small></div>
                <div className="rate-table-wrap"><table className="rate-table"><thead><tr><th>Tarif</th><th>Jumlah baris</th><th>Nilai barang</th><th>Total komisi</th></tr></thead><tbody>
                  {(data ? rateSummary : [{ rate: '0,20%', lines: null, goods: null, commission: null, tone: 'normal' }, { rate: '0,05%', lines: null, goods: null, commission: null, tone: 'special' }]).map((row) => <tr key={row.rate}><td><span className={`rate-dot ${row.tone}`}>{row.rate}</span></td><td>{row.lines === null ? '—' : number(row.lines)}</td><td>{row.goods === null ? '—' : rupiah(row.goods)}</td><td className="money-cell">{row.commission === null ? '—' : rupiah(row.commission)}</td></tr>)}
                  <tr className="rate-total"><td>Total</td><td>{data ? number(data.eligibleProductLines) : '—'}</td><td>{data ? rupiah(data.totalEligibleGoods) : '—'}</td><td>{data ? rupiah(data.totalCommission) : '—'}</td></tr>
                </tbody></table></div>
                {!data && <div className="empty-hint"><Sparkles size={16}/> Upload export Accurate untuk melihat rincian komisi.</div>}
              </div>
              <div className="invoice-status-card">
                <div className="subsection-heading"><h3><span className="mini-leaf">✿</span> Status invoice</h3><small>{data ? `${number(statusTotal)} invoice` : 'Menunggu data'}</small></div>
                <div className="donut-area"><div className="donut-chart" style={{ background: donutGradient }}><div><b>{data ? number(statusTotal) : '—'}</b><small>Invoice</small></div></div><div className="donut-legend">
                  {[["Eligible ≤70 hari", counts.eligible, 'green'], ['Azalea >70 hari', counts.azalea, 'purple'], ['Terlambat >70 hari', counts.late, 'amber'], ['Belum lunas', counts.unpaid, 'gray'], ['Perlu review', counts.review, 'red']].map(([label, count, tone]) => <div key={label}><i className={`legend-dot ${tone}`}/><span>{label}</span><b>{data ? number(count) : '—'}</b></div>)}
                </div></div>
              </div>
            </div>
            {data && data.warnings.length > 0 && <div className="validation-card"><div className="validation-title"><AlertCircle size={19}/><div><b>Catatan validasi sebelum laporan final</b><small>Periksa data ini, jangan mengira-ngira nilai yang belum pasti.</small></div></div><ul>{data.warnings.map((warning, i) => <li key={i}>{warning}</li>)}</ul></div>}
            {!data && <div className="analysis-placeholder"><div className="placeholder-illustration"><FileSpreadsheet size={28}/><Sparkles size={15}/></div><div><b>Belum ada hasil perhitungan</b><span>Setelah file Accurate diproses, angka ringkasan, status invoice, dan rincian tarif akan muncul di sini.</span></div></div>}
          </section>
        </div>

        {data && <section className="detail-panel">
          <div className="detail-toolbar"><div><span className="eyebrow">LANGKAH 2 · RINCIAN DATA</span><h2>Detail perhitungan komisi</h2><p>Telusuri per barang atau lihat status pembayaran per invoice.</p></div><label className="search-box"><Search size={17}/><input value={search} onChange={(e) => { setSearch(e.target.value); setPage(1); }} placeholder="Cari invoice, pelanggan, barang..."/></label></div>
          <div className="tabs"><button className={activeTab === 'detail' ? 'selected' : ''} onClick={() => { setActiveTab('detail'); setPage(1); }}><ListTabIcon/>Komisi per barang <span>{number(detailRows.length)}</span></button><button className={activeTab === 'invoice' ? 'selected' : ''} onClick={() => { setActiveTab('invoice'); setPage(1); }}><FileSpreadsheet size={16}/>Status per invoice <span>{number(invoiceRows.length)}</span></button></div>
          <div className="table-scroll">
            {activeTab === 'detail' ? <table className="detail-table"><thead><tr><th>No. Faktur</th><th>Tgl Invoice</th><th>Pelanggan</th><th>Nama Barang</th><th>Total Harga</th><th>Tarif</th><th>Komisi</th><th>Hari</th></tr></thead><tbody>
              {visibleRows.pageRows.map((row, index) => <tr key={`${row.invoiceNo}-${index}`}><td className="mono">{row.invoiceNo}</td><td>{dateText(row.invoiceDate)}</td><td>{row.customerName}</td><td className="product-cell">{row.productName}</td><td className="numeric">{rupiah(row.totalPrice)}</td><td><span className={`rate-dot ${row.rate === 0.0005 || row.rate === 0.001 ? 'special' : 'normal'}`}>{(row.rate * 100).toFixed(2).replace('.', ',')}%</span></td><td className="numeric strong-number">{rupiah(row.commission)}</td><td>{row.daysToPay === null || row.daysToPay === undefined ? 'Azalea' : (row.daysToPay <= 0 ? `${row.daysToPay} (CBD)` : row.daysToPay)}</td></tr>)}
            </tbody></table> : <table className="detail-table"><thead><tr><th>No. Faktur</th><th>Tgl Invoice</th><th>Pelanggan</th><th>Nilai Faktur</th><th>Pembayaran</th><th>Tgl Pelunasan</th><th>Hari</th><th>Status</th></tr></thead><tbody>
              {visibleRows.pageRows.map((row) => <tr key={row.invoiceNo}><td className="mono">{row.invoiceNo}</td><td>{dateText(row.invoiceDate)}</td><td>{row.customerName}</td><td className="numeric">{rupiah(row.invoiceValue)}</td><td className="numeric">{rupiah(row.payment)}</td><td>{row.paymentDate ? dateText(row.paymentDate) : '-'}</td><td>{row.eligibility.daysToPay ?? '—'}</td><td><StatusPill status={row.eligibility.status}/></td></tr>)}
            </tbody></table>}
            {visibleRows.pageRows.length === 0 && <div className="empty-state">Tidak ada data yang cocok dengan pencarian.</div>}
          </div>
          <div className="table-footer"><span>Menampilkan {visibleRows.filtered.length ? (page - 1) * pageSize + 1 : 0}–{Math.min(page * pageSize, visibleRows.filtered.length)} dari {number(visibleRows.filtered.length)} data</span><div><button disabled={page <= 1} onClick={() => setPage((p) => p - 1)}><ChevronLeft size={15}/> Sebelumnya</button><span>Halaman {page} / {totalPages}</span><button disabled={page >= totalPages} onClick={() => setPage((p) => p + 1)}>Berikutnya <ChevronRight size={15}/></button></div></div>
        </section>}

        <section className="detail-panel arfa-panel" id="pembagian">
          <div className="detail-toolbar">
            <div>
              <span className="eyebrow">DASHBOARD OTOMATIS · PEMBAGIAN AR & FA</span>
              <h2>Pembagian Komisi Per Bulan (60% AR / 40% FA)</h2>
              <p>Nominal otomatis terisi dari hasil perhitungan, mendukung hingga 5 FA dengan persentase yang bisa diatur manual (total FA 40%).</p>
            </div>
            <div className="fa-names-bar">
              {faNames.map((name, idx) => (
                <label key={idx} className="fa-name-chip">
                  <span>FA {idx + 1}</span>
                  <input
                    value={name}
                    onChange={(e) => setFaNames((prev) => prev.map((v, i) => (i === idx ? e.target.value : v)))}
                    placeholder={`FA ${idx + 1}`}
                    maxLength={40}
                  />
                </label>
              ))}
            </div>
          </div>

          <div className="table-scroll">
            <table className="detail-table arfa-input-table">
              <thead>
                <tr>
                  <th>Bulan</th>
                  <th>Total Komisi (Rp)</th>
                  <th>Jumlah FA</th>
                  <th>Total FA</th>
                  <th>{salesName.trim() || parsedData?.salesName || 'AR'} (60%)</th>
                  {faNames.map((name, idx) => (
                    <th key={idx} className="numeric">{name || `FA ${idx + 1}`}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {MONTH_FULLS.map((mName, m) => {
                  const total = monthlyTotals[m] || 0;
                  const faCount = Math.max(1, Math.min(MAX_FA, Number(monthlyFaCounts[m] || 1)));
                  const pcts = monthlyFaPercents[m] || evenFaPercents(faCount);
                  const faPctSum = pcts.slice(0, faCount).reduce((a, b) => a + Number(b || 0), 0);
                  const isPctOk = Math.abs(faPctSum - 40) < 0.05;
                  const arShare = Math.round(total * 0.6);
                  return (
                    <tr key={mName}>
                      <td className="mono">{mName}</td>
                      <td>
                        <input
                          className="numeric-input"
                          type="text"
                          inputMode="numeric"
                          value={formatNumericInput(total)}
                          placeholder="0"
                          onChange={(e) => {
                            const nextVal = parseNumericInput(e.target.value);
                            setMonthlyTotals((prev) => prev.map((v, i) => (i === m ? nextVal : v)));
                          }}
                        />
                      </td>
                      <td>
                        <select
                          className="fa-count-select"
                          value={faCount}
                          onChange={(e) => {
                            const count = Number(e.target.value);
                            setMonthlyFaCounts((prev) => prev.map((v, i) => (i === m ? count : v)));
                            setMonthlyFaPercents((prev) => prev.map((row, i) => (i === m ? evenFaPercents(count) : row)));
                          }}
                        >
                          <option value={1}>1 FA</option>
                          <option value={2}>2 FA</option>
                          <option value={3}>3 FA</option>
                          <option value={4}>4 FA</option>
                          <option value={5}>5 FA</option>
                        </select>
                      </td>
                      <td>
                        <span className={`fa-pct-badge ${isPctOk ? 'ok' : 'warn'}`}>
                          {Number(faPctSum.toFixed(2)).toString().replace('.', ',')}%
                        </span>
                      </td>
                      <td className="numeric strong-number">{rupiah(arShare)}</td>
                      {[0, 1, 2, 3, 4].map((faIdx) => {
                        if (faIdx >= faCount) {
                          return <td key={faIdx} className="numeric"><span className="muted-dash">—</span></td>;
                        }
                        const pct = Number(pcts[faIdx] || 0);
                        const faVal = Math.round((total * pct) / 100);
                        return (
                          <td key={faIdx} className="numeric">
                            <div className="fa-cell-box">
                              <label className="fa-pct-wrap">
                                <input
                                  className="percent-input"
                                  type="number"
                                  min="0"
                                  max="40"
                                  step="0.5"
                                  value={pct}
                                  onChange={(e) => {
                                    const raw = Number(e.target.value);
                                    const clamped = Number.isNaN(raw) ? 0 : Math.max(0, Math.min(40, raw));
                                    setMonthlyFaPercents((prev) => prev.map((row, i) => (i === m ? row.map((v, j) => (j === faIdx ? clamped : v)) : row)));
                                  }}
                                />
                                <span>%</span>
                              </label>
                              <small>{rupiah(faVal)}</small>
                            </div>
                          </td>
                        );
                      })}
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="arfa-summary-wrap">
            <div className="summary-controls">
              <label>Periode rekap <select value={selectedMonth} onChange={event => setSummaryMonth(event.target.value)}>
                <option value="all">Semua bulan</option>
                {activeMonthIdxs.map(m => <option key={m} value={m}>{MONTH_SHORTS[m]} {yearLabel}</option>)}
              </select></label>
              <button type="button" onClick={printSummary}>Cetak rincian komisi</button>
            </div>
            <h2 className="paper-title">RINCIAN TOTAL KOMISI AR REGION {summaryRows[0].label.replace(/ \(AR\)$/, '')} PER {period.toUpperCase()}</h2>
            <div className="subsection-heading">
              <h3><span className="mini-leaf">✿</span> Summary Rincian Total Komisi AR & FA ({period})</h3>
              <small>Total Periode: {rupiah(summaryGrandTotal)}</small>
            </div>
            <div className="table-scroll">
              <table className="detail-table arfa-summary-table">
                <thead>
                  <tr>
                    <th>SALES, AGRO & FA</th>
                    {months.map((m) => <th key={m} className="numeric">{MONTH_SHORTS[m]}</th>)}
                    <th className="numeric">TOTAL KOMISI</th>
                  </tr>
                </thead>
                <tbody>
                  {displaySummaryRows.map((row) => (
                    <tr key={row.label}>
                      <td className="mono">{row.label}</td>
                      {row.vals.map((v, i) => <td key={i} className="numeric">{v ? rupiah(v) : '—'}</td>)}
                      <td className="numeric strong-number">{rupiah(row.vals.reduce((a, b) => a + b, 0))}</td>
                    </tr>
                  ))}
                  <tr className="rate-total">
                    <td>TOTAL</td>
                    {summaryMonthTotals.map((t, i) => <td key={i} className="numeric">{t ? rupiah(t) : '—'}</td>)}
                    <td className="numeric">{rupiah(summaryGrandTotal)}</td>
                  </tr>
                </tbody>
              </table>
            </div>
            <div className="summary-signatures">
              <div>
                <span>Dibuat oleh,</span>
                <b>DANDY</b>
              </div>
              <div>
                <span>Disetujui oleh,</span>
                <b>BP. EDY</b>
              </div>
            </div>
          </div>
        </section>

        <section className="detail-panel multi-tools-panel" id="multi-tools">
          <div className="detail-toolbar">
            <div>
              <span className="eyebrow">ALAT TAMBAHAN · MULTI-FILE &amp; PRESET</span>
              <h2>Multi-File Gabungan, Filter Sales &amp; Preset FA</h2>
              <p>Gabungkan beberapa file Accurate sekaligus, pisahkan bila ada lebih dari satu sales, dan simpan susunan FA otomatis di browser.</p>
            </div>
          </div>

          <div className="multi-tools-grid">
            <div className="tool-card">
              <div className="tool-card-head">
                <b>1. Gabung Banyak File Accurate (Multi-Bulan / Multi-File)</b>
                <small>Pilih 2 atau lebih file CSV/XLSX/XLS untuk digabungkan ke dalam satu perhitungan &amp; Excel 5 sheet.</small>
              </div>
              <div className="multi-actions">
                <button
                  className="button button-green"
                  type="button"
                  onClick={() => multiFileInput.current?.click()}
                  disabled={busy}
                >
                  <FolderOpen size={16} /> Pilih Beberapa File
                </button>
                <input
                  ref={multiFileInput}
                  type="file"
                  accept=".csv,.xlsx,.xls"
                  multiple
                  style={{ display: 'none' }}
                  onChange={(e) => {
                    const picked = Array.from(e.target.files || []).filter((f) => /\.(csv|xlsx|xls)$/i.test(f.name) && f.size <= 50 * 1024 * 1024);
                    if (picked.length) setMultiFiles((prev) => [...prev, ...picked]);
                    e.target.value = '';
                  }}
                />
                <button
                  className="button button-primary"
                  type="button"
                  onClick={processMultiFiles}
                  disabled={multiFiles.length === 0 || busy}
                >
                  <Layers size={16} /> Gabung &amp; Hitung ({multiFiles.length})
                </button>
              </div>
              {multiFiles.length > 0 && (
                <ul className="multi-file-list">
                  {multiFiles.map((f, idx) => (
                    <li key={`${f.name}-${idx}`}>
                      <span>{f.name} ({(f.size / 1024).toFixed(0)} KB)</span>
                      <button
                        type="button"
                        aria-label={`Hapus ${f.name}`}
                        onClick={() => setMultiFiles((prev) => prev.filter((_, i) => i !== idx))}
                      >
                        <X size={14} />
                      </button>
                    </li>
                  ))}
                </ul>
              )}
            </div>

            <div className="tool-card">
              <div className="tool-card-head">
                <b>2. Deteksi Multi-Sales &amp; Preset FA Otomatis</b>
                <small>Filter otomatis bila file berisi lebih dari satu nama sales, dan simpan nama serta porsi FA di browser.</small>
              </div>
              <div className="sales-filter-box">
                <label htmlFor="sales-filter-select">Filter Nama Sales Terdeteksi</label>
                <select
                  id="sales-filter-select"
                  className="fa-count-select"
                  value={selectedSalesFilter}
                  disabled={detectedSalesOptions.length === 0 || busy}
                  onChange={(e) => applySalesFilter(e.target.value)}
                >
                  <option value="">Semua Sales ({detectedSalesOptions.length || 0} terdeteksi)</option>
                  {detectedSalesOptions.map((name) => (
                    <option key={name} value={name}>{name}</option>
                  ))}
                </select>
                {detectedSalesOptions.length > 1 && !selectedSalesFilter && (
                  <span className="warn-text">Terdeteksi {detectedSalesOptions.length} sales ({detectedSalesOptions.join(', ')}). Pilih salah satu jika ingin memisahkan komisi.</span>
                )}
              </div>
              <div className="preset-bar">
                <span className="fa-pct-badge ok">Preset FA tersimpan otomatis</span>
                <button className="button-reset-preset" type="button" onClick={resetFaPreset}>
                  <RotateCcw size={13} /> Reset Default FA
                </button>
              </div>
            </div>
          </div>
        </section>

        <section className="download-strip" id="panduan">
          <div className="download-strip-icon"><ArrowDownToLine size={24}/></div><div className="download-strip-copy"><b>{data ? 'Laporan siap disiapkan?' : 'Satu upload, komisi langsung jadi!'}</b><span>{data ? 'Excel berisi detail komisi, rekapitulasi, validasi invoice, pembagian AR-FA, dan summary.' : 'Upload export Accurate, periksa hasilnya, lalu unduh Excel 5 sheet.'}</span></div>
          <div className="download-strip-actions">
            {data && data.criticalIssueCount > 0 && <label className="ack-check"><input type="checkbox" checked={acknowledgeReview} onChange={(e) => setAcknowledgeReview(e.target.checked)}/><span>Saya memahami invoice yang perlu review akan ditandai dan tidak dihitung.</span></label>}
            <button className="button button-primary download-button" onClick={downloadWorkbook} disabled={!data || !isNameReady || (data.criticalIssueCount > 0 && !acknowledgeReview) || busy}><FileSpreadsheet size={18}/> Download laporan Excel <ArrowRight size={17}/></button>
          </div>
        </section>

        <footer className="footer"><span>© 2026 Santani Agro Lestari · Commission Converter</span><span><LockKeyhole size={13}/> Data transaksi tidak diunggah ke server</span></footer>
      </main>
    </div>
  );
}

function ListTabIcon() { return <span className="tab-icon-bars">☷</span>; }
