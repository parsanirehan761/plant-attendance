import { useEffect, useMemo, useRef, useState, type ChangeEvent, type CSSProperties, type FormEvent, type KeyboardEvent } from 'react';
import * as XLSX from 'xlsx';
import {
  Archive, ArrowDownToLine, ArrowUpFromLine, ArrowLeft, CalendarDays, Check, ChevronDown,
  ChevronRight, Download, FileSpreadsheet, MapPin, Pencil, Plus, Search, Settings, Sparkles,
  Trash2, Upload, X, Zap
} from 'lucide-react';

type Location = { locationId: string; locationName: string; notes?: string };
type Customer = { customerId: string; customerName: string; locationId: string; address?: string; mobile?: string };
type DailyEntry = { customerId: string; year: number; month: number; day: number; liters: number };
type DatabaseState = { locations: Location[]; customers: Customer[]; dailyEntries: DailyEntry[] };

type Modal = 'customer' | 'location' | 'deleteLocation' | 'import' | 'settings' | null;
const MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
const monthShort = ['JAN','FEB','MAR','APR','MAY','JUN','JUL','AUG','SEP','OCT','NOV','DEC'];
const ROW_HEIGHT = 52;
const DB_NAME = 'water-hisab-offline';
const DB_VERSION = 2;

const sampleLocations: Location[] = [
  { locationId: 'loc-1', locationName: 'Ambaji Highway' },
  { locationId: 'loc-2', locationName: 'Main Market' },
  { locationId: 'loc-3', locationName: 'Station Road' },
];
const sampleCustomers: Customer[] = [
  { customerId: 'demo-1', customerName: 'Rehan Danta', locationId: 'loc-1' },
  { customerId: 'demo-2', customerName: 'Rajesh Patel', locationId: 'loc-2' },
  { customerId: 'demo-3', customerName: 'Imran Khan', locationId: 'loc-3' },
  { customerId: 'demo-4', customerName: 'Mehul Trading Co.', locationId: 'loc-1' },
  { customerId: 'demo-5', customerName: 'Shree Ganesh Hotel', locationId: 'loc-2' },
  { customerId: 'demo-6', customerName: 'Asha Provision Store', locationId: 'loc-3' },
];
const sampleEntries: DailyEntry[] = [
  { customerId: 'demo-1', year: 2026, month: 7, day: 1, liters: 10 },
  { customerId: 'demo-1', year: 2026, month: 7, day: 2, liters: 5 },
  { customerId: 'demo-1', year: 2026, month: 7, day: 3, liters: 10 },
  { customerId: 'demo-1', year: 2026, month: 7, day: 5, liters: 20 },
  { customerId: 'demo-1', year: 2026, month: 7, day: 11, liters: 10 },
  { customerId: 'demo-2', year: 2026, month: 7, day: 1, liters: 5 },
  { customerId: 'demo-2', year: 2026, month: 7, day: 2, liters: 10 },
  { customerId: 'demo-2', year: 2026, month: 7, day: 3, liters: 5 },
  { customerId: 'demo-3', year: 2026, month: 7, day: 1, liters: 20 },
  { customerId: 'demo-3', year: 2026, month: 3, day: 2, liters: 15 },
];

function openDatabase(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains('locations')) db.createObjectStore('locations', { keyPath: 'locationId' });
      if (!db.objectStoreNames.contains('customers')) db.createObjectStore('customers', { keyPath: 'customerId' });
      if (!db.objectStoreNames.contains('dailyEntries')) {
        const store = db.createObjectStore('dailyEntries', { keyPath: ['customerId', 'year', 'month', 'day'] });
        store.createIndex('period', ['year', 'month']);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function loadData(): Promise<DatabaseState> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(['locations', 'customers', 'dailyEntries'], 'readonly');
    const locationsRequest = tx.objectStore('locations').getAll();
    const customersRequest = tx.objectStore('customers').getAll();
    const entriesRequest = tx.objectStore('dailyEntries').getAll();
    tx.oncomplete = () => {
      const locations = locationsRequest.result as Location[];
      const customers = customersRequest.result as Customer[];
      const dailyEntries = entriesRequest.result as DailyEntry[];
      const hasData = locations.length || customers.length || dailyEntries.length;
      resolve(hasData ? { locations, customers, dailyEntries } : { locations: sampleLocations, customers: sampleCustomers, dailyEntries: sampleEntries });
    };
    tx.onerror = () => reject(tx.error);
  });
}

async function saveState(data: DatabaseState): Promise<void> {
  const db = await openDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(['locations', 'customers', 'dailyEntries'], 'readwrite');
    const locationStore = tx.objectStore('locations');
    const customerStore = tx.objectStore('customers');
    const entryStore = tx.objectStore('dailyEntries');
    locationStore.clear(); customerStore.clear(); entryStore.clear();
    data.locations.forEach((location) => locationStore.put(location));
    data.customers.forEach((customer) => customerStore.put(customer));
    data.dailyEntries.forEach((entry) => entryStore.put(entry));
    tx.oncomplete = () => resolve(); tx.onerror = () => reject(tx.error);
  });
}

function daysInMonth(year: number, month: number) { return new Date(year, month + 1, 0).getDate(); }
function formatLiters(value: number) { return value.toLocaleString('en-IN'); }
function uid() { return crypto.randomUUID ? crypto.randomUUID() : `${Date.now()}-${Math.random()}`; }

function App() {
  const now = useMemo(() => new Date(), []);
  const [data, setData] = useState<DatabaseState>({ locations: sampleLocations, customers: sampleCustomers, dailyEntries: sampleEntries });
  const [loaded, setLoaded] = useState(false);
  const [view, setView] = useState<'dashboard' | 'sheet' | 'summary'>('dashboard');
  const [activeLocationId, setActiveLocationId] = useState<string | null>(null);
  const [month, setMonth] = useState(now.getMonth());
  const [year, setYear] = useState(now.getFullYear());
  const [search, setSearch] = useState('');
  const [activeDay, setActiveDay] = useState<number | null>(null);
  const [modal, setModal] = useState<Modal>(null);
  const [editingCustomer, setEditingCustomer] = useState<Customer | null>(null);
  const [editingLocation, setEditingLocation] = useState<Location | null>(null);
  const [pendingDeleteLocation, setPendingDeleteLocation] = useState<Location | null>(null);
  const [importFile, setImportFile] = useState<File | null>(null);
  const [importMessage, setImportMessage] = useState('');
  const [toast, setToast] = useState('');
  const [scrollTop, setScrollTop] = useState(0);
  const [cursor, setCursor] = useState<{ row: number; col: number }>({ row: 0, col: 1 });
  const fileInputRef = useRef<HTMLInputElement>(null);
  const restoreInputRef = useRef<HTMLInputElement>(null);
  const cellRefs = useRef<Map<string, HTMLInputElement>>(new Map());

  useEffect(() => { loadData().then((stored) => { setData(stored); setLoaded(true); }).catch(() => setLoaded(true)); }, []);
  useEffect(() => { if (loaded) saveState(data).catch(() => setToast('Could not save locally')); }, [data, loaded]);
  useEffect(() => { if (!toast) return; const timer = window.setTimeout(() => setToast(''), 2400); return () => window.clearTimeout(timer); }, [toast]);
  useEffect(() => { cellRefs.current.clear(); }, [activeLocationId, month, year, view]);

  const dayCount = daysInMonth(year, month);
  const locationName = useMemo(() => activeLocationId ? data.locations.find((location) => location.locationId === activeLocationId)?.locationName ?? '' : '', [activeLocationId, data.locations]);
  const locationCustomers = useMemo(() => activeLocationId ? data.customers.filter((customer) => customer.locationId === activeLocationId) : [], [activeLocationId, data.customers]);
  const visibleCustomers = useMemo(() => {
    const query = search.trim().toLowerCase();
    return query ? locationCustomers.filter((customer) => `${customer.customerName} ${customer.address ?? ''} ${customer.mobile ?? ''}`.toLowerCase().includes(query)) : locationCustomers;
  }, [locationCustomers, search]);
  const periodEntries = useMemo(() => data.dailyEntries.filter((entry) => entry.year === year && entry.month === month && visibleCustomers.some((customer) => customer.customerId === entry.customerId)), [data.dailyEntries, year, month, visibleCustomers]);
  const entryMap = useMemo(() => new Map(periodEntries.map((entry) => [`${entry.customerId}-${entry.day}`, entry.liters])), [periodEntries]);
  const dayTotals = useMemo(() => Array.from({ length: dayCount }, (_, index) => periodEntries.filter((entry) => entry.day === index + 1).reduce((sum, entry) => sum + entry.liters, 0)), [dayCount, periodEntries]);
  const monthlyGrandTotal = dayTotals.reduce((sum, total) => sum + total, 0);
  const todayTotal = data.dailyEntries.filter((entry) => entry.year === now.getFullYear() && entry.month === now.getMonth() && entry.day === now.getDate()).reduce((sum, entry) => sum + entry.liters, 0);
  const grandMonthlyTotal = data.dailyEntries.filter((entry) => entry.year === year && entry.month === month).reduce((sum, entry) => sum + entry.liters, 0);
  const rowStart = Math.max(0, Math.floor(scrollTop / ROW_HEIGHT) - 5);
  const rowEnd = Math.min(visibleCustomers.length, rowStart + 26);
  const yearTotals = useMemo(() => locationCustomers.map((customer) => {
    const months = MONTHS.map((_, monthIndex) => data.dailyEntries.filter((entry) => entry.customerId === customer.customerId && entry.year === year && entry.month === monthIndex).reduce((sum, entry) => sum + entry.liters, 0));
    return { customer, months, total: months.reduce((sum, value) => sum + value, 0) };
  }), [locationCustomers, data.dailyEntries, year]);
  const locationStats = useMemo(() => data.locations.map((location) => {
    const customers = data.customers.filter((customer) => customer.locationId === location.locationId);
    const customerIds = new Set(customers.map((customer) => customer.customerId));
    const entries = data.dailyEntries.filter((entry) => customerIds.has(entry.customerId));
    const today = entries.filter((entry) => entry.year === now.getFullYear() && entry.month === now.getMonth() && entry.day === now.getDate()).reduce((sum, entry) => sum + entry.liters, 0);
    const monthly = entries.filter((entry) => entry.year === year && entry.month === month).reduce((sum, entry) => sum + entry.liters, 0);
    return { location, customerCount: customers.length, today, monthly };
  }), [data.locations, data.customers, data.dailyEntries, now, year, month]);

  function updateEntry(customerId: string, day: number, value: string) {
    const numeric = value === '' ? 0 : Math.max(0, Number(value) || 0);
    setData((current) => {
      const without = current.dailyEntries.filter((entry) => !(entry.customerId === customerId && entry.year === year && entry.month === month && entry.day === day));
      return { ...current, dailyEntries: numeric > 0 ? [...without, { customerId, year, month, day, liters: numeric }] : without };
    });
  }

  function focusCell(row: number, col: number) {
    if (row < 0 || row >= visibleCustomers.length) return;
    if (col < 1) col = 1;
    if (col > dayCount) col = dayCount;
    setCursor({ row, col });
    setActiveDay(col);
    const customerId = visibleCustomers[row]?.customerId;
    if (customerId) {
      const ref = cellRefs.current.get(`${customerId}-${col}`);
      if (ref) { ref.focus(); ref.select(); }
    }
    const scrollArea = document.querySelector('.sheet-scroll');
    if (scrollArea) {
      const targetTop = row * ROW_HEIGHT;
      if (targetTop < scrollArea.scrollTop) scrollArea.scrollTop = targetTop;
      else if (targetTop + ROW_HEIGHT > scrollArea.scrollTop + scrollArea.clientHeight) scrollArea.scrollTop = targetTop + ROW_HEIGHT - scrollArea.clientHeight;
      const cellWidth = 48;
      const cellLeft = 285 + (col - 1) * cellWidth;
      if (cellLeft < scrollArea.scrollLeft) scrollArea.scrollLeft = cellLeft;
      else if (cellLeft + cellWidth > scrollArea.scrollLeft + scrollArea.clientWidth) scrollArea.scrollLeft = cellLeft + cellWidth - scrollArea.clientWidth;
    }
  }

  function handleCellKey(event: KeyboardEvent<HTMLInputElement>, row: number, col: number) {
    if (event.key === 'ArrowDown') { event.preventDefault(); focusCell(row + 1, col); }
    else if (event.key === 'ArrowUp') { event.preventDefault(); focusCell(row - 1, col); }
    else if (event.key === 'ArrowRight') { event.preventDefault(); focusCell(row, col + 1); }
    else if (event.key === 'ArrowLeft') { event.preventDefault(); focusCell(row, col - 1); }
    else if (event.key === 'Enter') { event.preventDefault(); focusCell(row + 1, col); }
    else if (event.key === 'Tab') { event.preventDefault(); focusCell(row, col + (event.shiftKey ? -1 : 1)); }
  }

  function jumpToToday() { setMonth(now.getMonth()); setYear(now.getFullYear()); setActiveDay(now.getDate()); setToast(`Showing ${MONTHS[now.getMonth()]} ${now.getDate()}`); }
  function openLocation(locationId: string) { setActiveLocationId(locationId); setView('sheet'); setMonth(now.getMonth()); setYear(now.getFullYear()); setSearch(''); setActiveDay(now.getDate()); setCursor({ row: 0, col: now.getDate() }); }
  function backToDashboard() { setView('dashboard'); setActiveLocationId(null); setActiveDay(null); setSearch(''); }
  function openAddLocation() { setEditingLocation(null); setModal('location'); }
  function openEditLocation(location: Location) { setEditingLocation(location); setModal('location'); }
  function saveLocation(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const form = new FormData(event.currentTarget);
    const location: Location = { locationId: editingLocation?.locationId ?? uid(), locationName: String(form.get('locationName') ?? '').trim(), notes: String(form.get('notes') ?? '').trim() };
    if (!location.locationName) return;
    setData((current) => ({ ...current, locations: editingLocation ? current.locations.map((item) => item.locationId === location.locationId ? location : item) : [...current.locations, location] }));
    setModal(null); setToast(editingLocation ? 'Location updated' : 'Location added');
  }
  function confirmDeleteLocation(location: Location) { setPendingDeleteLocation(location); setModal('deleteLocation'); }
  function deleteLocation() {
    if (!pendingDeleteLocation) return;
    const locationId = pendingDeleteLocation.locationId;
    setData((current) => {
      const customerIds = new Set(current.customers.filter((customer) => customer.locationId === locationId).map((customer) => customer.customerId));
      return { ...current, locations: current.locations.filter((location) => location.locationId !== locationId), customers: current.customers.filter((customer) => customer.locationId !== locationId), dailyEntries: current.dailyEntries.filter((entry) => !customerIds.has(entry.customerId)) };
    });
    setModal(null); setPendingDeleteLocation(null); setToast('Location and its customers removed');
  }
  function openAddCustomer() { if (!activeLocationId) return; setEditingCustomer(null); setModal('customer'); }
  function openEditCustomer(customer: Customer) { setEditingCustomer(customer); setModal('customer'); }
  function saveCustomer(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const form = new FormData(event.currentTarget);
    const customer: Customer = { customerId: editingCustomer?.customerId ?? uid(), customerName: String(form.get('customerName') ?? '').trim(), locationId: String(form.get('locationId') ?? activeLocationId ?? ''), address: String(form.get('address') ?? '').trim(), mobile: String(form.get('mobile') ?? '').trim() };
    if (!customer.customerName || !customer.locationId) return;
    setData((current) => ({ ...current, customers: editingCustomer ? current.customers.map((item) => item.customerId === customer.customerId ? customer : item) : [...current.customers, customer] }));
    setModal(null); setToast(editingCustomer ? 'Customer details updated' : 'Customer added');
  }

  function handleImportPick(event: ChangeEvent<HTMLInputElement>) { const file = event.target.files?.[0]; if (file) { setImportFile(file); setImportMessage(''); setModal('import'); } event.target.value = ''; }
  async function importWorkbook() {
    if (!importFile) return;
    try {
      const workbook = XLSX.read(await importFile.arrayBuffer(), { type: 'array' });
      const importedLocations: Location[] = [];
      const importedCustomers: Customer[] = [];
      const importedEntries: DailyEntry[] = [];
      const locationMap = new Map<string, string>();
      const customerMap = new Map<string, string>();
      workbook.SheetNames.forEach((sheetName, monthIndex) => {
        if (monthIndex > 11) return;
        const rows = XLSX.utils.sheet_to_json<(string | number)[]>(workbook.Sheets[sheetName], { header: 1, defval: '' });
        const header = rows[0] ?? [];
        const nameIndex = header.findIndex((cell) => String(cell).toLowerCase().includes('customer') || String(cell).toLowerCase().includes('name'));
        const marketIndex = header.findIndex((cell) => ['market', 'location', 'area'].some((word) => String(cell).toLowerCase().includes(word)));
        const dayIndexes = new Map<number, number>();
        header.forEach((cell, index) => { const day = Number(cell); if (day >= 1 && day <= 31) dayIndexes.set(day, index); });
        rows.slice(1).forEach((row) => {
          const name = String(row[nameIndex >= 0 ? nameIndex : 0] ?? '').trim();
          if (!name) return;
          const marketName = String(row[marketIndex >= 0 ? marketIndex : 1] ?? '').trim();
          const locationKey = marketName.toLowerCase() || 'imported';
          let locationId = locationMap.get(locationKey);
          if (!locationId) { locationId = uid(); locationMap.set(locationKey, locationId); if (marketName) importedLocations.push({ locationId, locationName: marketName }); }
          const customerKey = `${locationKey}-${name.toLowerCase()}`;
          let customerId = customerMap.get(customerKey);
          if (!customerId) { customerId = uid(); customerMap.set(customerKey, customerId); importedCustomers.push({ customerId, customerName: name, locationId }); }
          dayIndexes.forEach((column, day) => { const liters = Number(row[column]); if (Number.isFinite(liters) && liters > 0) importedEntries.push({ customerId, year, month: monthIndex, day, liters }); });
        });
      });
      if (!importedCustomers.length) { setImportMessage('No customer rows were found. Check that the first row contains Customer Name and day columns.'); return; }
      if (!importedLocations.length && importedCustomers.length) { const defaultLocation = { locationId: uid(), locationName: 'Imported' }; importedLocations.push(defaultLocation); importedCustomers.forEach((customer) => { customer.locationId = defaultLocation.locationId; }); }
      setData((current) => {
        const existingLocationNames = new Map(current.locations.map((location) => [location.locationName.toLowerCase(), location]));
        const existingCustomerNames = new Map(current.customers.map((customer) => [`${customer.locationId}-${customer.customerName.toLowerCase()}`, customer]));
        const mergedLocations = [...current.locations];
        const locationRemap = new Map<string, string>();
        importedLocations.forEach((location) => { const existing = existingLocationNames.get(location.locationName.toLowerCase()); if (existing) locationRemap.set(location.locationId, existing.locationId); else mergedLocations.push(location); });
        const mergedCustomers = [...current.customers];
        const customerRemap = new Map<string, string>();
        importedCustomers.forEach((customer) => { const resolvedLocationId = locationRemap.get(customer.locationId) ?? customer.locationId; const existing = existingCustomerNames.get(`${resolvedLocationId}-${customer.customerName.toLowerCase()}`); if (existing) customerRemap.set(customer.customerId, existing.customerId); else mergedCustomers.push({ ...customer, locationId: resolvedLocationId }); });
        const remappedEntries = importedEntries.map((entry) => ({ ...entry, customerId: customerRemap.get(entry.customerId) ?? entry.customerId }));
        const importedKeys = new Set(remappedEntries.map((entry) => `${entry.customerId}-${entry.year}-${entry.month}-${entry.day}`));
        const kept = current.dailyEntries.filter((entry) => !importedKeys.has(`${entry.customerId}-${entry.year}-${entry.month}-${entry.day}`));
        return { locations: mergedLocations, customers: mergedCustomers, dailyEntries: [...kept, ...remappedEntries] };
      });
      setModal(null); setImportFile(null); setToast(`${importedCustomers.length.toLocaleString('en-IN')} customers imported`);
    } catch { setImportMessage('This workbook could not be read. Please choose an Excel .xlsx file.'); }
  }

  function exportWorkbook() {
    const sheets = MONTHS.map((name, monthIndex) => {
      const days = daysInMonth(year, monthIndex);
      const rows = [['Customer Name', 'Location', ...Array.from({ length: days }, (_, day) => day + 1), 'Monthly Total']];
      data.locations.forEach((location) => {
        data.customers.filter((customer) => customer.locationId === location.locationId).forEach((customer) => {
          const values = Array.from({ length: days }, (_, day) => data.dailyEntries.find((entry) => entry.customerId === customer.customerId && entry.year === year && entry.month === monthIndex && entry.day === day + 1)?.liters ?? '');
          rows.push([customer.customerName, location.locationName, ...values, values.reduce<number>((sum, value) => sum + Number(value || 0), 0)]);
        });
      });
      const ws = XLSX.utils.aoa_to_sheet(rows); return { name, ws };
    });
    const workbook = XLSX.utils.book_new(); sheets.forEach(({ name, ws }) => XLSX.utils.book_append_sheet(workbook, ws, name)); XLSX.writeFile(workbook, `Water_Hisab_${year}.xlsx`); setToast('Excel file exported');
  }

  function downloadBackup() { const blob = new Blob([JSON.stringify({ version: 2, exportedAt: new Date().toISOString(), ...data }, null, 2)], { type: 'application/json' }); const url = URL.createObjectURL(blob); const link = document.createElement('a'); link.href = url; link.download = `water-hisab-backup-${new Date().toISOString().slice(0, 10)}.json`; link.click(); URL.revokeObjectURL(url); setToast('Backup downloaded'); }
  function restoreBackup(event: ChangeEvent<HTMLInputElement>) { const file = event.target.files?.[0]; if (!file) return; file.text().then((text) => { try { const restored = JSON.parse(text) as DatabaseState; if (!Array.isArray(restored.locations) || !Array.isArray(restored.customers) || !Array.isArray(restored.dailyEntries)) throw new Error(); setData(restored); setView('dashboard'); setActiveLocationId(null); setToast('Backup restored'); } catch { setToast('Backup file is not valid'); } }); event.target.value = ''; }

  return <div className="app-shell">
    <header className="topbar">
      <div className="brand"><div className="brand-mark"><Archive size={18} /></div><div><div className="brand-name">WATER HISAB</div><div className="brand-subtitle">Daily delivery ledger</div></div></div>
      <div className="top-actions">{view !== 'dashboard' && <button className="ghost-button" onClick={backToDashboard}><ArrowLeft size={15} /> Locations</button>}<button className="ghost-button" onClick={jumpToToday}><Zap size={15} /> Today</button><button className="icon-button" aria-label="Settings" onClick={() => setModal('settings')}><Settings size={18} /></button></div>
    </header>

    <main className="content">
      {view === 'dashboard' ? <>
        <section className="hero-row"><div><div className="eyebrow"><span className="live-dot" /> DELIVERY LOCATIONS</div><h1>Locations</h1><p>Open a location to enter daily litres for its customers.</p></div><div className="hero-actions"><button className="outline-button" onClick={() => fileInputRef.current?.click()}><Upload size={16} /> Import Excel</button><button className="primary-button" onClick={exportWorkbook}><Download size={16} /> Export Excel</button><button className="add-button" onClick={openAddLocation}><Plus size={16} /> Location</button><input ref={fileInputRef} hidden type="file" accept=".xlsx,.xls" onChange={handleImportPick} /></div></section>
        <section className="stat-grid"><div className="stat-card"><div className="stat-label">LOCATIONS</div><div className="stat-value">{data.locations.length}</div><div className="stat-note"><MapPin size={14} /> Delivery areas</div></div><div className="stat-card"><div className="stat-label">TOTAL CUSTOMERS</div><div className="stat-value">{data.customers.length.toLocaleString('en-IN')}</div><div className="stat-note"><Sparkles size={14} /> Across all locations</div></div><div className="stat-card"><div className="stat-label">TODAY'S TOTAL</div><div className="stat-value accent-number">{formatLiters(todayTotal)} <small>LTR</small></div><div className="stat-note"><span className="tiny-status" /> Updates as you type</div></div><div className="stat-card"><div className="stat-label">MONTHLY TOTAL</div><div className="stat-value">{formatLiters(grandMonthlyTotal)} <small>LTR</small></div><div className="stat-note"><Check size={14} /> {MONTHS[month]} {year}</div></div></section>
        <section className="location-grid">{locationStats.map(({ location, customerCount, today, monthly }) => <div className="location-card" key={location.locationId} onClick={() => openLocation(location.locationId)}><div className="location-card-head"><div className="location-icon"><MapPin size={18} /></div><div className="location-card-title"><strong>{location.locationName}</strong><span>{customerCount} {customerCount === 1 ? 'customer' : 'customers'}</span></div><div className="location-card-menu"><button className="card-icon" aria-label="Edit location" onClick={(event) => { event.stopPropagation(); openEditLocation(location); }}><Pencil size={14} /></button><button className="card-icon danger" aria-label="Delete location" onClick={(event) => { event.stopPropagation(); confirmDeleteLocation(location); }}><Trash2 size={14} /></button></div></div><div className="location-card-stats"><div><span>TODAY</span><strong className="accent-number">{formatLiters(today)} <small>LTR</small></strong></div><div><span>{MONTHS[month].toUpperCase()}</span><strong>{formatLiters(monthly)} <small>LTR</small></strong></div></div><div className="location-card-cta">Open monthly sheet <ChevronRight size={14} /></div></div>)}
        {!data.locations.length && <div className="empty-state">No locations yet. Tap “Location” above to add your first delivery area.</div>}
        </section>
      </> : <>
        <section className="hero-row"><div><div className="eyebrow"><button className="breadcrumb" onClick={backToDashboard}>Locations</button><ChevronRight size={12} /> {locationName}</div><h1>{MONTHS[month]} <span>{year}</span></h1><p>Enter litres by customer, one day at a time.</p></div><div className="hero-actions"><button className="outline-button" onClick={() => fileInputRef.current?.click()}><Upload size={16} /> Import Excel</button><button className="primary-button" onClick={exportWorkbook}><Download size={16} /> Export Excel</button><input ref={fileInputRef} hidden type="file" accept=".xlsx,.xls" onChange={handleImportPick} /></div></section>
        <section className="stat-grid"><div className="stat-card"><div className="stat-label">CURRENT MONTH</div><div className="stat-value">{MONTHS[month]} <span>{year}</span></div><div className="stat-note"><CalendarDays size={14} /> {dayCount} days in this sheet</div></div><div className="stat-card"><div className="stat-label">CUSTOMERS HERE</div><div className="stat-value">{locationCustomers.length.toLocaleString('en-IN')}</div><div className="stat-note"><MapPin size={14} /> {locationName}</div></div><div className="stat-card"><div className="stat-label">TODAY'S TOTAL</div><div className="stat-value accent-number">{formatLiters(todayTotal)} <small>LTR</small></div><div className="stat-note"><span className="tiny-status" /> Updates as you type</div></div><div className="stat-card"><div className="stat-label">MONTHLY TOTAL</div><div className="stat-value">{formatLiters(monthlyGrandTotal)} <small>LTR</small></div><div className="stat-note"><Check size={14} /> Auto-calculated</div></div></section>
        <section className="workspace-card">
          <div className="workspace-toolbar"><div className="toolbar-left"><div className="select-wrap"><select value={month} onChange={(event) => { setMonth(Number(event.target.value)); setActiveDay(null); }}>{MONTHS.map((name, index) => <option value={index} key={name}>{name}</option>)}</select><ChevronDown size={15} /></div><div className="select-wrap year-select"><select value={year} onChange={(event) => setYear(Number(event.target.value))}>{Array.from({ length: 8 }, (_, index) => now.getFullYear() - 2 + index).map((value) => <option value={value} key={value}>{value}</option>)}</select><ChevronDown size={15} /></div><div className="sheet-tabs"><button className={view === 'sheet' ? 'active' : ''} onClick={() => setView('sheet')}><FileSpreadsheet size={14} /> Monthly sheet</button><button className={view === 'summary' ? 'active' : ''} onClick={() => setView('summary')}>Year summary</button></div></div><div className="toolbar-right"><div className="search-box"><Search size={16} /><input value={search} onChange={(event) => setSearch(event.target.value)} placeholder="Search customer" /></div><button className="add-button" onClick={openAddCustomer}><Plus size={16} /> Customer</button></div></div>
          {view === 'sheet' ? <div className="sheet-area"><div className="sheet-scroll" onScroll={(event) => setScrollTop(event.currentTarget.scrollTop)}><div className="sheet-grid" style={{ '--day-count': dayCount } as CSSProperties}><div className="sheet-header"><div className="customer-head sticky-left">CUSTOMER</div>{Array.from({ length: dayCount }, (_, index) => <div className={`day-head ${activeDay === index + 1 ? 'today-head' : ''}`} key={index}> <span>{index + 1}</span>{activeDay === index + 1 && <i />}</div>)}<div className="total-head sticky-right">TOTAL</div></div><div className="virtual-rows" style={{ height: visibleCustomers.length * ROW_HEIGHT }}><div style={{ transform: `translateY(${rowStart * ROW_HEIGHT}px)` }}>{visibleCustomers.slice(rowStart, rowEnd).map((customer, rowIndex) => { const total = Array.from({ length: dayCount }, (_, index) => entryMap.get(`${customer.customerId}-${index + 1}`) ?? 0).reduce((sum, value) => sum + value, 0); return <div className="sheet-row" key={customer.customerId}><button className="customer-cell sticky-left" onClick={() => openEditCustomer(customer)} title="Edit customer"><span>{customer.customerName}</span>{customer.address && <small>{customer.address}</small>}<Pencil size={12} /></button>{Array.from({ length: dayCount }, (_, index) => { const day = index + 1; const absoluteRow = rowStart + rowIndex; const isCursor = cursor.row === absoluteRow && cursor.col === day; return <div className={`number-cell ${activeDay === day ? 'active-column' : ''} ${isCursor ? 'cursor-cell' : ''}`} key={day}><input ref={(el) => { if (el) cellRefs.current.set(`${customer.customerId}-${day}`, el); else cellRefs.current.delete(`${customer.customerId}-${day}`); }} aria-label={`${customer.customerName}, day ${day}`} inputMode="numeric" type="number" min="0" value={entryMap.get(`${customer.customerId}-${day}`) ?? ''} onFocus={() => { setActiveDay(day); setCursor({ row: absoluteRow, col: day }); }} onChange={(event) => updateEntry(customer.customerId, day, event.target.value)} onKeyDown={(event) => handleCellKey(event, absoluteRow, day)} /></div>; })}<div className="total-cell sticky-right">{formatLiters(total)}</div></div>})}</div></div><div className="sheet-footer"><div className="customer-head sticky-left">DAILY TOTAL</div>{dayTotals.map((total, index) => <div className={`day-total ${activeDay === index + 1 ? 'today-head' : ''}`} key={index}>{formatLiters(total)}</div>)}<div className="grand-total sticky-right"><span>GRAND TOTAL</span>{formatLiters(monthlyGrandTotal)} <small>LTR</small></div></div></div>{search && !visibleCustomers.length && <div className="empty-state">No customers found for “{search}”.</div>}</div></div> : <div className="summary-area"><div className="summary-heading"><div><div className="eyebrow">YEAR AT A GLANCE</div><h2>{year} delivery summary — {locationName}</h2></div><div className="year-total-badge">{formatLiters(yearTotals.reduce((sum, item) => sum + item.total, 0))} <span>LTR TOTAL</span></div></div><div className="summary-table-wrap"><table className="summary-table"><thead><tr><th className="summary-name">CUSTOMER</th>{monthShort.map((name) => <th key={name}>{name}</th>)}<th>YEAR TOTAL</th></tr></thead><tbody>{yearTotals.map(({ customer, months, total }) => <tr key={customer.customerId}><td className="summary-name"><strong>{customer.customerName}</strong><small>{customer.address}</small></td>{months.map((value, index) => <td key={index}>{value ? formatLiters(value) : '—'}</td>)}<td className="summary-grand">{formatLiters(total)}</td></tr>)}</tbody></table></div></div>}
        </section>
      </>}
      <div className="privacy-note"><Archive size={15} /><span><strong>Private by design.</strong> Everything is stored locally on this device. No account, cloud, or internet connection is used.</span><button onClick={() => setModal('settings')}>Data settings <ChevronRight size={14} /></button></div>
    </main>

    {modal === 'location' && <div className="modal-backdrop" onMouseDown={() => setModal(null)}><div className="modal" onMouseDown={(event) => event.stopPropagation()}><div className="modal-heading"><div><div className="eyebrow">DELIVERY LOCATION</div><h2>{editingLocation ? 'Edit location' : 'Add location'}</h2></div><button className="close-button" onClick={() => setModal(null)}><X size={18} /></button></div><form onSubmit={saveLocation}><label>Location name<input name="locationName" defaultValue={editingLocation?.locationName} placeholder="e.g. Ambaji Highway" autoFocus required /></label><label>Notes (optional)<input name="notes" defaultValue={editingLocation?.notes} placeholder="Optional notes about this area" /></label><div className="modal-actions"><button type="button" className="outline-button" onClick={() => setModal(null)}>Cancel</button><button className="primary-button" type="submit"><Check size={16} /> Save location</button></div></form></div></div>}
    {modal === 'deleteLocation' && pendingDeleteLocation && <div className="modal-backdrop" onMouseDown={() => setModal(null)}><div className="modal compact-modal" onMouseDown={(event) => event.stopPropagation()}><div className="modal-heading"><div><div className="eyebrow">REMOVE LOCATION</div><h2>Delete “{pendingDeleteLocation.locationName}”?</h2></div><button className="close-button" onClick={() => setModal(null)}><X size={18} /></button></div><p className="warning-copy">All customers in this location and their daily water entries will be permanently removed. This cannot be undone.</p><div className="modal-actions"><button className="outline-button" onClick={() => setModal(null)}>Cancel</button><button className="danger-button" onClick={deleteLocation}><Trash2 size={16} /> Delete</button></div></div></div>}
    {modal === 'customer' && <div className="modal-backdrop" onMouseDown={() => setModal(null)}><div className="modal" onMouseDown={(event) => event.stopPropagation()}><div className="modal-heading"><div><div className="eyebrow">CUSTOMER RECORD</div><h2>{editingCustomer ? 'Edit customer' : 'Add customer'}</h2></div><button className="close-button" onClick={() => setModal(null)}><X size={18} /></button></div><form onSubmit={saveCustomer}><label>Customer name<input name="customerName" defaultValue={editingCustomer?.customerName} placeholder="e.g. Rehan Danta" autoFocus required /></label><label>Location<select name="locationId" defaultValue={editingCustomer?.locationId ?? activeLocationId ?? ''} required>{data.locations.map((location) => <option value={location.locationId} key={location.locationId}>{location.locationName}</option>)}</select></label><label>Address<input name="address" defaultValue={editingCustomer?.address} placeholder="Optional address" /></label><label>Mobile<input name="mobile" defaultValue={editingCustomer?.mobile} inputMode="tel" placeholder="Optional mobile" /></label><div className="modal-actions"><button type="button" className="outline-button" onClick={() => setModal(null)}>Cancel</button><button className="primary-button" type="submit"><Check size={16} /> Save customer</button></div></form></div></div>}
    {modal === 'import' && <div className="modal-backdrop" onMouseDown={() => setModal(null)}><div className="modal compact-modal" onMouseDown={(event) => event.stopPropagation()}><div className="modal-heading"><div><div className="eyebrow">WORKBOOK IMPORT</div><h2>Import Excel data?</h2></div><button className="close-button" onClick={() => setModal(null)}><X size={18} /></button></div><div className="import-file"><FileSpreadsheet size={22} /><div><strong>{importFile?.name}</strong><span>Existing matching daily entries will be updated. Market names become locations.</span></div></div>{importMessage && <div className="form-error">{importMessage}</div>}<div className="modal-actions"><button className="outline-button" onClick={() => setModal(null)}>Cancel</button><button className="primary-button" onClick={importWorkbook}><Upload size={16} /> Import workbook</button></div></div></div>}
    {modal === 'settings' && <div className="modal-backdrop" onMouseDown={() => setModal(null)}><div className="modal compact-modal" onMouseDown={(event) => event.stopPropagation()}><div className="modal-heading"><div><div className="eyebrow">DEVICE STORAGE</div><h2>Data settings</h2></div><button className="close-button" onClick={() => setModal(null)}><X size={18} /></button></div><div className="settings-callout"><Check size={18} /><div><strong>All data is stored locally.</strong><span>Nothing is uploaded to the internet.</span></div></div><p className="warning-copy">Clearing browser or site data can remove your entries. Keep a backup regularly.</p><div className="settings-actions"><button className="outline-button full-button" onClick={downloadBackup}><ArrowDownToLine size={16} /> Backup data as JSON</button><button className="outline-button full-button" onClick={() => restoreInputRef.current?.click()}><ArrowUpFromLine size={16} /> Restore JSON backup</button><input ref={restoreInputRef} hidden type="file" accept="application/json,.json" onChange={restoreBackup} /></div></div></div>}
    {toast && <div className="toast"><Check size={16} /> {toast}</div>}
  </div>;
}

export default App;
