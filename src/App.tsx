import { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  ArrowDownToLine,
  ArrowUpRight,
  BarChart3,
  Bell,
  ChevronDown,
  CircleDollarSign,
  Download,
  FileText,
  Fingerprint,
  Globe2,
  LayoutDashboard,
  LockKeyhole,
  Menu,
  Pencil,
  Plus,
  Search,
  Settings,
  ShieldCheck,
  Upload,
  WalletCards,
  X,
} from 'lucide-react';

type Asset = { name: string; category: string; country: string; startYear: number; investedValue: number; value: number; gain: number; currency: string; tone: string };

const dummyAssets: Asset[] = [
  { name: 'Vanguard Total World ETF', category: 'Equities', country: 'United States', startYear: 2024, investedValue: 129200, value: 148200, gain: 14.8, currency: 'USD', tone: '#6b73db' },
  { name: 'HDFC Flexi Cap Fund', category: 'Mutual funds', country: 'India', startYear: 2023, investedValue: 81800, value: 89400, gain: 9.2, currency: 'INR', tone: '#e4a35d' },
  { name: 'Bukit Timah Residence', category: 'Real estate', country: 'Singapore', startYear: 2020, investedValue: 298000, value: 312000, gain: 4.6, currency: 'SGD', tone: '#e07a72' },
  { name: 'Physical gold holdings', category: 'Gold', country: 'India', startYear: 2022, investedValue: 41500, value: 46200, gain: 11.4, currency: 'USD', tone: '#70a5a0' },
];

const navItems = [
  { label: 'Overview', icon: LayoutDashboard },
  { label: 'Portfolio', icon: WalletCards },
  { label: 'Reports', icon: BarChart3 },
  { label: 'Documents', icon: FileText },
];

// USD is the dashboard base currency. Replace with live FX rates when a provider is connected.
const currencyToUsd: Record<string, number> = { USD: 1, INR: 0.012, SGD: 0.74, EUR: 1.09, GBP: 1.27 };
const allocationColors: Record<string, string> = {
  Equities: '#6b73db',
  'Mutual funds': '#e4a35d',
  'Real estate': '#e07a72',
  Gold: '#70a5a0',
  Cash: '#9a7bd1',
};

function formatUsd(value: number) {
  return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD', maximumFractionDigits: 0 }).format(value);
}

function formatCompactUsd(value: number) {
  return new Intl.NumberFormat('en-US', { style: 'currency', currency: 'USD', notation: 'compact', maximumFractionDigits: 1 }).format(value);
}

function formatValue(value: number, currency: string) {
  return new Intl.NumberFormat(currency === 'INR' ? 'en-IN' : 'en-US', { style: 'currency', currency, maximumFractionDigits: 0 }).format(value);
}

function toUsd(value: number, currency: string) {
  return value * (currencyToUsd[currency] ?? 1);
}

function numericValue(value: unknown) {
  const parsed = Number(String(value ?? '').replace(/[^0-9.-]/g, ''));
  return Number.isFinite(parsed) ? parsed : 0;
}

function absoluteReturn(asset: Asset) {
  return asset.investedValue > 0 ? ((asset.value - asset.investedValue) / asset.investedValue) * 100 : 0;
}

function xirrReturn(asset: Asset) {
  const startDate = new Date(asset.startYear, 0, 1);
  const years = Math.max((Date.now() - startDate.getTime()) / (365.25 * 24 * 60 * 60 * 1000), 1 / 365.25);
  return asset.investedValue > 0 ? (Math.pow(asset.value / asset.investedValue, 1 / years) - 1) * 100 : 0;
}

const TROY_OUNCE_IN_GRAMS = 31.1034768;
const GOLD_RATE_FALLBACK_USD_PER_TROY_OUNCE = 2650;

async function fetchGoldRateUsdPerTroyOunce() {
  try {
    const response = await fetch('https://api.gold-api.com/price/XAU');
    if (!response.ok) throw new Error('Gold price request failed');
    const data = await response.json() as { price?: number };
    if (!data.price || !Number.isFinite(data.price)) throw new Error('Invalid gold price');
    return data.price;
  } catch {
    return GOLD_RATE_FALLBACK_USD_PER_TROY_OUNCE;
  }
}

function readFileAsArrayBuffer(file: File) {
  return new Promise<ArrayBuffer>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(new Error('Safari could not read this file.'));
    reader.readAsArrayBuffer(file);
  });
}

function loadSavedAssets() {
  if (typeof window === 'undefined') return dummyAssets;
  try {
    const saved = window.localStorage.getItem('northstar-assets');
    const parsed = saved ? JSON.parse(saved) as Partial<Asset>[] : dummyAssets;
    return parsed.map((asset) => {
      const value = asset.value ?? 0;
      const savedGain = asset.gain ?? 0;
      const legacyInvestedValue = asset.investedValue ?? 0;
      const investedValue = legacyInvestedValue > 0 && legacyInvestedValue !== value
        ? legacyInvestedValue
        : savedGain !== 0 ? value / (1 + savedGain / 100) : value;
      return { ...asset, startYear: asset.startYear ?? new Date().getFullYear(), investedValue };
    }) as Asset[];
  } catch {
    return dummyAssets;
  }
}

function App() {
  const [activeNav, setActiveNav] = useState('Overview');
  const [assets, setAssets] = useState<Asset[]>(loadSavedAssets);
  const [showAdd, setShowAdd] = useState(false);
  const [editingAssetIndex, setEditingAssetIndex] = useState<number | null>(null);
  const [showUpload, setShowUpload] = useState(false);
  const [mobileNav, setMobileNav] = useState(false);
  const [uploadedFile, setUploadedFile] = useState<string | null>(null);
  const [importedDocuments, setImportedDocuments] = useState<string[]>([]);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const portfolioJsonInputRef = useRef<HTMLInputElement>(null);
  const [uploadProgress, setUploadProgress] = useState(0);
  const [uploadMessage, setUploadMessage] = useState('');
  const [pendingAssets, setPendingAssets] = useState<Asset[]>([]);
  const total = assets.reduce((sum, asset) => sum + toUsd(asset.value, asset.currency), 0);
  const cashTotal = assets.filter((asset) => asset.category === 'Cash').reduce((sum, asset) => sum + toUsd(asset.value, asset.currency), 0);
  const [range, setRange] = useState('1Y');
  const progress = useMemo(() => assets.map((asset) => Math.round((toUsd(asset.value, asset.currency) / Math.max(total, 1)) * 100)), [assets, total]);
  const allocationGroups = useMemo(() => {
    const groups = new Map<string, { category: string; value: number; tone: string }>();
    assets.forEach((asset) => {
      const existing = groups.get(asset.category);
      groups.set(asset.category, existing
        ? { ...existing, value: existing.value + toUsd(asset.value, asset.currency) }
        : { category: asset.category, value: toUsd(asset.value, asset.currency), tone: allocationColors[asset.category] ?? asset.tone });
    });
    return [...groups.values()].map((group) => ({ ...group, percent: total > 0 ? (group.value / total) * 100 : 0 }));
  }, [assets, total]);
  const allocationGradient = allocationGroups.reduce((gradient, group, index) => {
    const start = allocationGroups.slice(0, index).reduce((sum, item) => sum + item.percent, 0);
    return `${gradient}${index ? ', ' : ''}${group.tone} ${start}% ${start + group.percent}%`;
  }, '');
  const investedTotal = assets.reduce((sum, asset) => sum + toUsd(asset.investedValue, asset.currency), 0);
  const portfolioBasis = { ...(assets[0] ?? dummyAssets[0]), investedValue: investedTotal, value: total, currency: 'USD' };
  const chartMax = Math.max(investedTotal, total, 1) * 1.15;
  const chartY = (value: number) => 240 - (value / chartMax) * 216;
  const chartStartY = chartY(investedTotal);
  const chartEndY = chartY(total);
  const chartMidY = chartY((investedTotal + total) / 2);
  const chartAreaPath = `M0,${chartStartY} C180,${chartStartY} 250,${chartMidY} 370,${chartMidY} S610,${chartEndY} 740,${chartEndY} V265 H0Z`;
  const chartLinePath = `M0,${chartStartY} C180,${chartStartY} 250,${chartMidY} 370,${chartMidY} S610,${chartEndY} 740,${chartEndY}`;
  const firstInvestmentYear = Math.min(...assets.map((asset) => asset.startYear));
  const chartGain = total - investedTotal;
  const editingAsset = editingAssetIndex === null ? null : assets[editingAssetIndex];

  useEffect(() => {
    window.localStorage.setItem('northstar-assets', JSON.stringify(assets));
  }, [assets]);

  async function handleFileSelected(file: File | undefined) {
    if (!file) return;
    setUploadProgress(10);
    setUploadMessage('Reading workbook…');
    try {
      const workbook = XLSX.read(await readFileAsArrayBuffer(file), { type: 'array' });
      setUploadProgress(45);
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: null, raw: false });
      const headerRow = rows.findIndex((row) => row.some((cell) => String(cell ?? '').toLowerCase().includes('scheme name')));
      if (headerRow < 0) throw new Error('Could not find a Scheme Name column.');
      const headers = rows[headerRow].map((cell) => String(cell ?? '').replace(/\s+/g, ' ').trim().toLowerCase());
      const column = (name: string) => headers.findIndex((header) => header.includes(name));
      const schemeIndex = column('scheme name');
      const valueIndex = column('current value');
      const investedIndex = column('inv. amount');
      const startDateIndex = column('start date');
      const gainIndex = column('unrealised');
      const xirrIndex = column('xirr');
      const imported = rows.slice(headerRow + 1).map((row, index) => {
        const name = String(row[schemeIndex] ?? '').replace(/\s*\(sip inactive\)/i, '').trim();
        const value = numericValue(row[valueIndex]);
        const investedValue = numericValue(row[investedIndex]) || value;
        const startYear = numericValue(String(row[startDateIndex] ?? '').slice(-4)) || new Date().getFullYear();
        const gain = numericValue(row[gainIndex]);
        const xirr = numericValue(row[xirrIndex]);
        return name && value > 0 ? { name, category: 'Mutual funds', country: 'India', startYear, investedValue, value, gain: value ? (gain / (value - gain)) * 100 : xirr, currency: 'INR', tone: ['#6b73db', '#e4a35d', '#e07a72', '#70a5a0'][index % 4] } : null;
      }).filter((asset): asset is Asset => asset !== null);
      if (imported.length === 0) throw new Error('No holdings with a current value were found.');
      setPendingAssets(imported);
      setUploadProgress(100);
      setUploadMessage(`${imported.length} holdings ready to import.`);
    } catch (error) {
      setPendingAssets([]);
      setUploadProgress(0);
      setUploadMessage(error instanceof Error ? error.message : 'The workbook could not be read.');
    }
  }

  function downloadPortfolioJson() {
    const payload = { version: 1, exportedAt: new Date().toISOString(), assets };
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = `northstar-portfolio-${new Date().toISOString().slice(0, 10)}.json`;
    link.click();
    URL.revokeObjectURL(url);
  }

  function downloadPortfolioPdf() {
    window.print();
  }

  function importPortfolioJson(file: File | undefined) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result ?? '')) as { version?: number; assets?: Partial<Asset>[] };
        if (!Array.isArray(parsed.assets) || parsed.assets.length === 0) throw new Error('The JSON file does not contain any investments.');
        const imported = parsed.assets.map((asset) => {
          if (!asset.name || !asset.category || !asset.currency || !Number.isFinite(asset.value) || !Number.isFinite(asset.investedValue)) {
            throw new Error('The JSON file contains an invalid investment entry.');
          }
          return { ...asset, startYear: asset.startYear ?? new Date().getFullYear(), gain: asset.gain ?? 0, country: asset.country ?? 'Not specified', tone: asset.tone ?? '#6b73db' } as Asset;
        });
        setAssets(imported);
      } catch (error) {
        window.alert(error instanceof Error ? error.message : 'Could not import the portfolio JSON file.');
      }
    };
    reader.readAsText(file);
  }

  return (
    <div className="app-shell">
      <aside className={`sidebar ${mobileNav ? 'sidebar-open' : ''}`}>
        <div className="brand"><div className="brand-mark"><CircleDollarSign size={21} /></div><span>northstar</span></div>
        <div className="workspace-label">PERSONAL WEALTH <ChevronDown size={14} /></div>
        <nav>
          {navItems.map(({ label, icon: Icon }) => <button key={label} className={activeNav === label ? 'nav-item active' : 'nav-item'} onClick={() => { setActiveNav(label); setMobileNav(false); }}><Icon size={18} /><span>{label}</span>{label === 'Documents' && <span className="nav-count">3</span>}</button>)}
        </nav>
        <div className="sidebar-spacer" />
        <div className="security-card"><div className="security-icon"><ShieldCheck size={18} /></div><div><strong>Private by default</strong><span>Your data stays on this Mac.</span></div></div>
        <button className={activeNav === 'Settings' ? 'nav-item active' : 'nav-item'} onClick={() => { setActiveNav('Settings'); setMobileNav(false); }}><Settings size={18} /><span>Settings</span></button>
        <div className="profile"><div className="avatar">UK</div><div><strong>Uthirapathy K.</strong><span>Personal account</span></div><ChevronDown size={15} /></div>
      </aside>
      {mobileNav && <button className="mobile-overlay" onClick={() => setMobileNav(false)} aria-label="Close menu" />}
      <main className="main-content">
        <header className="topbar"><button className="menu-button" onClick={() => setMobileNav(true)} aria-label="Open menu"><Menu size={21} /></button><div className="breadcrumb"><span>Wealth overview</span><span className="dot">·</span><span>Wednesday, 16 December 2026</span></div><div className="top-actions"><button className="icon-button"><Search size={18} /></button><button className="icon-button notification"><Bell size={18} /><i /></button><div className="top-avatar">UK</div></div></header>
      {activeNav !== 'Overview' && <section className="section-view"><p className="eyebrow">PERSONAL WEALTH</p><h1>{activeNav}</h1><p className="subheading">{activeNav === 'Portfolio' ? 'Review your holdings and allocation.' : activeNav === 'Reports' ? 'Your performance summaries will appear here.' : activeNav === 'Documents' ? 'Statements imported on this device.' : 'Manage your local workspace preferences.'}</p>{activeNav === 'Documents' && <div className="document-list">{importedDocuments.length > 0 ? importedDocuments.map((document) => <div className="document-row" key={document}><FileText size={18} /><span>{document}</span><small>Imported locally</small></div>) : <div className="empty-state"><FileText size={22} /><strong>No documents yet</strong><span>Import a statement to see it here.</span></div>}<button className="primary-button" onClick={() => setShowUpload(true)}><Upload size={17} /> Upload statement</button></div>}{activeNav === 'Portfolio' && <><div className="portfolio-summary"><div><span>Invested value</span><strong>{formatUsd(investedTotal)}</strong></div><div><span>Current market value</span><strong>{formatUsd(total)}</strong></div><div><span>Absolute return</span><strong className={total >= investedTotal ? 'positive' : 'negative'}>{absoluteReturn(portfolioBasis).toFixed(2)}%</strong></div><div><span>Portfolio XIRR</span><strong>{xirrReturn(portfolioBasis).toFixed(2)}%</strong></div></div><div className="panel section-panel"><div className="panel-heading"><div><h2>Holdings</h2><span className="panel-caption">Invested value, market value, absolute return and XIRR</span></div><div className="panel-actions"><button className="secondary-button" onClick={downloadPortfolioPdf}><Download size={16} /> Download PDF</button><button className="secondary-button" onClick={downloadPortfolioJson}><Download size={16} /> Download JSON</button><button className="secondary-button" onClick={() => portfolioJsonInputRef.current?.click()}><Upload size={16} /> Replace from JSON</button><input ref={portfolioJsonInputRef} type="file" accept="application/json,.json" hidden onChange={(event) => { importPortfolioJson(event.target.files?.[0]); event.currentTarget.value = ''; }} /><button className="primary-button" onClick={() => setShowAdd(true)}><Plus size={17} /> Add investment</button></div></div><div className="table-wrap"><table><thead><tr><th>Holding</th><th>Start year</th><th className="align-right">Invested</th><th className="align-right">Market value</th><th className="align-right">Absolute return</th><th className="align-right">XIRR</th><th /></tr></thead><tbody>{assets.map((asset, index) => <tr key={`${asset.name}-${index}`}><td><div className="holding-name"><span className="holding-dot" style={{ background: asset.tone }} />{asset.name}</div></td><td>{asset.startYear}</td><td className="align-right">{formatValue(asset.investedValue, asset.currency)}</td><td className="align-right value">{formatValue(asset.value, asset.currency)}</td><td className="align-right positive">{absoluteReturn(asset).toFixed(2)}%</td><td className="align-right">{xirrReturn(asset).toFixed(2)}%</td><td className="align-right"><button className="edit-button" onClick={() => setEditingAssetIndex(index)}><Pencil size={13} /> Edit</button></td></tr>)}</tbody></table></div></div></>}{activeNav === 'Reports' && <div className="panel section-panel report-card"><BarChart3 size={24} /><h2>Performance report</h2><p>Net worth is up 8.4% versus last year.</p><button className="primary-button" onClick={() => setActiveNav('Overview')}>Back to overview</button></div>}{activeNav === 'Settings' && <div className="panel section-panel report-card"><ShieldCheck size={24} /><h2>Private by default</h2><p>Your statements and investment entries remain stored locally on this device.</p></div>}</section>}
        {activeNav === 'Overview' && <>
        <section className="page-heading"><div><p className="eyebrow">GOOD MORNING, UTHIRAPATHY</p><h1>Your wealth, in one view.</h1><p className="subheading">A calm, private view of everything you own.</p></div><button className="primary-button" onClick={() => setShowAdd(true)}><Plus size={17} /> Add investment</button></section>
        <section className="metric-grid">
          <div className="metric-card hero-metric"><div className="metric-head"><span>Total net worth</span><span className="secure-label"><LockKeyhole size={13} /> Local only</span></div><strong>{formatUsd(total)}</strong><div className="metric-foot"><span className="positive"><ArrowUpRight size={14} /> 8.4% <em>vs. last year</em></span><span className="currency-chip">USD <ChevronDown size={12} /></span></div></div>
          <div className="metric-card"><span>Invested assets</span><strong>{formatUsd(investedTotal)}</strong><div className="metric-foot"><span className="positive"><ArrowUpRight size={14} /> 7.1%</span><span className="muted">of total wealth</span></div></div>
          <div className="metric-card"><span>Cash & equivalents</span><strong>{formatUsd(cashTotal)}</strong><div className="metric-foot"><span className="neutral">{total > 0 ? Math.round((cashTotal / total) * 100) : 0}%</span><span className="muted">of total wealth</span></div></div>
        </section>
        <section className="dashboard-grid">
          <div className="panel performance-panel"><div className="panel-heading"><div><h2>Net worth</h2><span className="panel-caption">Invested baseline versus current market value</span></div><div className="range-tabs">{['1M', '3M', '6M', '1Y', 'All'].map((item) => <button key={item} className={range === item ? 'selected' : ''} onClick={() => setRange(item)}>{item}</button>)}</div></div><div className="chart-wrap"><div className="chart-labels"><span>{formatCompactUsd(chartMax)}</span><span>{formatCompactUsd(chartMax * .75)}</span><span>{formatCompactUsd(chartMax * .5)}</span><span>{formatCompactUsd(chartMax * .25)}</span><span>$0</span></div><svg className="chart" viewBox="0 0 740 265" preserveAspectRatio="none" role="img" aria-label={`Net worth from ${formatUsd(investedTotal)} invested to ${formatUsd(total)} current market value`}><defs><linearGradient id="area" x1="0" x2="0" y1="0" y2="1"><stop offset="0" stopColor="#767ce2" stopOpacity=".22" /><stop offset="1" stopColor="#767ce2" stopOpacity="0" /></linearGradient></defs><g className="grid-lines"><line x1="0" y1="24" x2="740" y2="24" /><line x1="0" y1="78" x2="740" y2="78" /><line x1="0" y1="132" x2="740" y2="132" /><line x1="0" y1="186" x2="740" y2="186" /><line x1="0" y1="240" x2="740" y2="240" /></g><path d={chartAreaPath} fill="url(#area)" /><path className="chart-line" d={chartLinePath} /><circle cx="740" cy={chartEndY} r="5" className="chart-dot" /></svg><div className="chart-dates"><span>{firstInvestmentYear}</span><span>{new Date().getFullYear()}</span></div></div><div className="chart-summary"><div><span>Invested baseline</span><strong>{formatUsd(investedTotal)}</strong></div><div><span>Current market value</span><strong>{formatUsd(total)}</strong></div><div><span>Investment growth</span><strong className={chartGain >= 0 ? 'positive' : 'negative'}>{chartGain >= 0 ? '+' : ''}{formatUsd(chartGain)}</strong></div></div></div>
          <div className="panel allocation-panel"><div className="panel-heading"><div><h2>Allocation</h2><span className="panel-caption">Grouped by asset class</span></div><button className="text-button">Details <ArrowUpRight size={14} /></button></div><div className="donut-area"><div className="donut" style={{ background: allocationGradient ? `conic-gradient(${allocationGradient})` : '#e6e8f1' }}><div className="donut-hole"><strong>{Math.round(allocationGroups.reduce((sum, group) => sum + group.percent, 0))}%</strong><span>portfolio</span></div></div></div><div className="legend">{allocationGroups.map((group) => <div className="legend-row" key={group.category}><span className="legend-name"><i style={{ background: group.tone }} />{group.category}</span><strong>{group.percent.toFixed(0)}%</strong></div>)}</div></div>
        </section>
        <section className="panel holdings-panel"><div className="panel-heading"><div><h2>Holdings</h2><span className="panel-caption">Your largest positions by current value</span></div><button className="text-button" onClick={() => setActiveNav('Portfolio')}>View portfolio <ArrowUpRight size={14} /></button></div><div className="table-wrap"><table><thead><tr><th>Holding</th><th>Category</th><th>Country</th><th className="align-right">Value</th><th className="align-right">Return</th><th /></tr></thead><tbody>{assets.map((asset, index) => <tr key={`${asset.name}-${index}`}><td><div className="holding-name"><span className="holding-dot" style={{ background: asset.tone }} />{asset.name}</div></td><td><span className="category-pill">{asset.category}</span></td><td><span className="country"><Globe2 size={14} />{asset.country}</span></td><td className="align-right value">{formatValue(asset.value, asset.currency)}</td><td className="align-right positive">+{absoluteReturn(asset).toFixed(1)}%</td><td><button className="edit-button" onClick={() => setEditingAssetIndex(index)} aria-label={`Edit ${asset.name}`}><Pencil size={13} /></button></td></tr>)}</tbody></table></div></section>
        <section className="bottom-grid"><div className="panel sync-panel"><div className="panel-heading"><div><h2>Stay up to date</h2><span className="panel-caption">Connect or import your latest statements</span></div><div className="sync-status"><i /> Updated today</div></div><div className="sync-actions"><button onClick={() => setShowUpload(true)}><Upload size={17} /><span><strong>Upload statement</strong><small>PDF, XLSX or CSV</small></span><ArrowUpRight size={15} /></button><button onClick={() => setActiveNav('Settings')}><Fingerprint size={17} /><span><strong>Secure connections</strong><small>Manage linked providers</small></span><ArrowUpRight size={15} /></button></div></div><div className="panel insight-panel"><div className="insight-icon"><BarChart3 size={20} /></div><div><span className="eyebrow">PORTFOLIO INSIGHT</span><h3>Your diversification is improving</h3><p>International equities now represent 23% of your portfolio, up 4% this year.</p></div><ArrowUpRight size={16} /></div></section>
        </>}
      </main>
      {showAdd && <Modal title="Add an investment" onClose={() => setShowAdd(false)}><form onSubmit={async (event) => { event.preventDefault(); const form = new FormData(event.currentTarget); const name = String(form.get('name') ?? '').trim(); const category = String(form.get('category') ?? 'Equities'); const investedValue = numericValue(form.get('investedValue')); const currency = String(form.get('currency') ?? 'USD'); let value = numericValue(form.get('value')); if (category === 'Gold') { const quantity = numericValue(form.get('quantity')); const unit = String(form.get('unit') ?? 'grams'); const grams = unit === 'ounces' ? quantity * TROY_OUNCE_IN_GRAMS : quantity; const goldRate = await fetchGoldRateUsdPerTroyOunce(); value = (grams / TROY_OUNCE_IN_GRAMS) * goldRate; } if (!name || investedValue <= 0 || value <= 0) return; setAssets((currentAssets) => [...currentAssets, { name, category, country: String(form.get('country') ?? 'Not specified'), startYear: numericValue(form.get('startYear')) || new Date().getFullYear(), investedValue, value, gain: 0, currency: category === 'Gold' ? 'USD' : currency, tone: '#6b73db' }]); setShowAdd(false); }}><label>Investment name<input name="name" required placeholder="e.g. Fidelity brokerage account" /></label><div className="form-row"><label>Investment start year<input name="startYear" required type="number" min="1900" max={new Date().getFullYear()} defaultValue={new Date().getFullYear()} /></label><label>Asset class<select name="category" defaultValue="Equities" onChange={(event) => { const valueInput = event.currentTarget.form?.elements.namedItem('value'); if (event.target.value === 'Gold' && valueInput instanceof HTMLInputElement) valueInput.disabled = true; else if (valueInput instanceof HTMLInputElement) valueInput.disabled = false; }}><option>Equities</option><option>Mutual funds</option><option>Real estate</option><option>Gold</option><option>Cash</option></select></label></div><div className="form-row"><label>Invested value<input name="investedValue" required type="number" min="0" placeholder="0" /></label><label>Current market value<input name="value" required type="number" min="0" placeholder="Calculated for gold" /></label></div><div className="form-row"><label>Gold quantity<input name="quantity" type="number" min="0" step="any" placeholder="Only for gold" /></label><label>Unit<select name="unit"><option value="grams">Grams</option><option value="ounces">Troy ounces</option></select></label></div><div className="form-row"><label>Currency<select name="currency" defaultValue="USD"><option>USD</option><option>INR</option><option>SGD</option><option>EUR</option><option>GBP</option></select></label><label>Country<input name="country" placeholder="Country of investment" /></label></div><button className="primary-button full-width" type="submit"><Plus size={17} /> Save investment locally</button></form></Modal>}
      {editingAsset && editingAssetIndex !== null && <Modal title="Edit investment" onClose={() => setEditingAssetIndex(null)}><form onSubmit={(event) => { event.preventDefault(); const form = new FormData(event.currentTarget); const name = String(form.get('name') ?? '').trim(); const investedValue = numericValue(form.get('investedValue')); const value = numericValue(form.get('value')); if (!name || investedValue <= 0 || value <= 0) return; setAssets((currentAssets) => currentAssets.map((asset, index) => index === editingAssetIndex ? { ...asset, name, category: String(form.get('category') ?? asset.category), country: String(form.get('country') ?? asset.country), startYear: numericValue(form.get('startYear')) || asset.startYear, investedValue, value, gain: numericValue(form.get('gain')), currency: String(form.get('currency') ?? asset.currency) } : asset)); setEditingAssetIndex(null); }}><label>Investment name<input name="name" required defaultValue={editingAsset.name} /></label><div className="form-row"><label>Investment start year<input name="startYear" required type="number" min="1900" max={new Date().getFullYear()} defaultValue={editingAsset.startYear} /></label><label>Asset class<select name="category" defaultValue={editingAsset.category}><option>Equities</option><option>Mutual funds</option><option>Real estate</option><option>Gold</option><option>Cash</option></select></label></div><div className="form-row"><label>Invested value<input name="investedValue" required type="number" min="0" defaultValue={editingAsset.investedValue} /></label><label>Current market value<input name="value" required type="number" min="0" defaultValue={editingAsset.value} /></label></div><div className="form-row"><label>Currency<select name="currency" defaultValue={editingAsset.currency}><option>USD</option><option>INR</option><option>SGD</option><option>EUR</option><option>GBP</option></select></label><label>Country<input name="country" defaultValue={editingAsset.country} /></label></div><label>Return (%)<input name="gain" type="number" step="0.1" defaultValue={editingAsset.gain} /></label><button className="primary-button full-width" type="submit"><Pencil size={16} /> Save changes</button></form></Modal>}
      {showUpload && <Modal title="Import a statement" onClose={() => setShowUpload(false)}><div className="upload-zone"><input className="upload-input" ref={fileInputRef} id="statement-file" type="file" accept=".csv,.xls,.xlsx" onClick={(event) => { event.currentTarget.value = ''; }} onChange={(event) => { const file = event.target.files?.[0]; setUploadedFile(file?.name ?? null); void handleFileSelected(file); }} /><label className="upload-trigger" htmlFor="statement-file"><ArrowDownToLine size={25} /><strong>{uploadedFile ?? 'Choose a statement file'}</strong><span>CSV, XLS or XLSX up to 25 MB</span></label></div>{uploadProgress > 0 && <div className="upload-progress" aria-live="polite"><div><span>{uploadMessage}</span><strong>{uploadProgress}%</strong></div><progress value={uploadProgress} max="100" /></div>}{uploadMessage && uploadProgress === 0 && <p className="upload-error">{uploadMessage}</p>}<div className="privacy-note"><LockKeyhole size={15} /><span>Files are processed locally. Nothing is uploaded to a third-party service.</span></div><button className="primary-button full-width" onClick={() => { if (pendingAssets.length > 0 && uploadedFile) { setAssets(pendingAssets); setImportedDocuments([uploadedFile]); setUploadedFile(null); setShowUpload(false); setActiveNav('Overview'); setUploadProgress(0); setUploadMessage(''); setPendingAssets([]); } }} disabled={pendingAssets.length === 0}>Save imported investments</button></Modal>}
    </div>
  );
}

function Modal({ title, onClose, children }: { title: string; onClose: () => void; children: React.ReactNode }) {
  return <div className="modal-backdrop" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose(); }}><div className="modal" role="dialog" aria-modal="true"><div className="modal-header"><h2>{title}</h2><button className="icon-button" onClick={onClose} aria-label="Close"><X size={18} /></button></div>{children}</div></div>;
}

export default App;
