import { useMemo, useState } from "react";
import { VegaVisual } from "@microsoft/fabric-visuals";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import type { DataTable } from "@microsoft/fabric-visuals-core";
import {
  Activity, Bell, Boxes, CalendarDays, Check, ChevronDown, Ellipsis,
  FileChartColumnIncreasing, LayoutDashboard, ListFilter, Menu,
  Package, Pill, Search, Settings, ShoppingBag, ShoppingCart, SlidersHorizontal,
  Tags, TrendingUp, Users, WalletCards, Moon, Sun,
} from "lucide-react";
import { useThemeContext } from "@/hooks/theme.context";
import datasetSource from "@/data/pharmacy-scenarios.json?raw";

type ScenarioKey = "steady" | "surge" | "delay";
type PharmacyView = "Dashboard" | "Products" | "Categories" | "Orders" | "Sales" | "Customers" | "Payments" | "Reports" | "Settings";
type PharmacyProduct = { sku: string; name: string; category: string; supplier: string; stock: number; reorderLevel: number; expiryDate: string; unitPrice: number };
type Sale = { id: string; date: string; time: string; productSku: string; productName: string; category: string; quantity: number; unitPrice: number; totalPrice: number; payment: string; weekday: number };
type MonthSnapshot = { month: string; sales: number; availableCategories: number; lowStock: number; expired: number; stockUnits: number };
type ScenarioData = { label: string; description: string; asOf: string; categories: string[]; products: Array<Omit<PharmacyProduct, "stock"> & { openingStock: number }>; inventory: PharmacyProduct[]; sales: Sale[]; monthlyInventory: MonthSnapshot[]; suppliers: Array<{ id: string; name: string }>; users: Array<{ id: string; role: string }> };
type PharmacyDataset = { datasetType: string; currency: string; asOf: string; scenarios: Record<ScenarioKey, ScenarioData> };

const dataset = JSON.parse(datasetSource) as PharmacyDataset;
const weekdays = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
const currency = new Intl.NumberFormat("en-US", { style: "currency", currency: dataset.currency, maximumFractionDigits: 0 });
const currencyExact = new Intl.NumberFormat("en-US", { style: "currency", currency: dataset.currency, minimumFractionDigits: 2, maximumFractionDigits: 2 });

const salesByWeekdaySpec: VisualizationSpec = {
  $schema: "https://vega.github.io/schema/vega-lite/v6.json",
  mark: { type: "bar", cornerRadiusTopLeft: 15, cornerRadiusTopRight: 15, opacity: 0.96 },
  encoding: {
    x: { field: "Weekday", type: "ordinal", sort: ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"], axis: { title: null, labelColor: "var(--color-muted-foreground)", tickSize: 0, domain: false } },
    y: { field: "Sales", type: "quantitative", axis: { title: null, format: "~s", gridColor: "var(--color-border)", domain: false, tickColor: "transparent" }, scale: { zero: true } },
    color: { field: "Weekday", type: "nominal", scale: { domain: ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"], range: ["var(--color-chart-peach)", "var(--color-chart-lilac)", "var(--color-chart-lime)", "var(--color-chart-aqua)", "var(--color-chart-rose)", "var(--color-chart-mint)", "var(--color-chart-blue)"] }, legend: null },
    tooltip: [
      { field: "Weekday", type: "ordinal", title: "Day" },
      { field: "Sales", type: "quantitative", title: "Net sales", format: "$,.2f" },
      { field: "Transactions", type: "quantitative", title: "Transactions", format: "," },
    ],
  },
  config: { view: { stroke: null }, axis: { labelFont: "DM Sans", titleFont: "DM Sans", labelFontSize: 11, gridDash: [3, 4] } },
};

const navigation: Array<{ title: string; group?: string; icon: typeof LayoutDashboard }> = [
  { title: "Dashboard", group: "Main menu", icon: LayoutDashboard },
  { title: "Products", group: "Main menu", icon: Pill },
  { title: "Categories", group: "Main menu", icon: Tags },
  { title: "Orders", group: "Leads", icon: ShoppingCart },
  { title: "Sales", group: "Leads", icon: TrendingUp },
  { title: "Customers", group: "Leads", icon: Users },
  { title: "Payments", group: "Comms", icon: WalletCards },
  { title: "Reports", group: "Comms", icon: FileChartColumnIncreasing },
  { title: "Settings", group: "Comms", icon: Settings },
];

export default function PharmacyDashboard() {
  const { isDark, toggleTheme, theme } = useThemeContext();
  const [view, setView] = useState<PharmacyView>("Dashboard");
  const [scenarioKey, setScenarioKey] = useState<ScenarioKey>("steady");
  const [month, setMonth] = useState("current");
  const [search, setSearch] = useState("");
  const [globalSearch, setGlobalSearch] = useState("");
  const [categoryFilter, setCategoryFilter] = useState("all");
  const [sort, setSort] = useState("recent");
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const scenario = dataset.scenarios[scenarioKey];
  const months = useMemo(() => scenario.monthlyInventory.map(snapshot => snapshot.month), [scenario]);
  const selectedMonth = month === "current" ? months.at(-1) : month === "previous" ? months.at(-2) : undefined;
  const currentSales = useMemo(() => scenario.sales.filter(sale => !selectedMonth || sale.date.startsWith(selectedMonth)), [scenario, selectedMonth]);
  const selectedSales = currentSales.filter(sale => !categoryFilter || categoryFilter === "all" || sale.category === categoryFilter);
  const searchTerm = (search || globalSearch).trim().toLowerCase();
  const shownSales = selectedSales
    .filter(sale => !searchTerm || `${sale.id} ${sale.productName} ${sale.category} ${sale.payment}`.toLowerCase().includes(searchTerm))
    .sort((left, right) => sort === "value" ? right.totalPrice - left.totalPrice : sort === "product" ? left.productName.localeCompare(right.productName) : right.date.localeCompare(left.date) || right.time.localeCompare(left.time))
    .slice(0, 7);
  const weekdayRows = useMemo(() => weekdays.slice(1).concat("Sun").map(day => {
    const weekdayIndex = weekdays.indexOf(day);
    const rows = currentSales.filter(sale => sale.weekday === weekdayIndex);
    return [day, rows.reduce((total, sale) => total + sale.totalPrice, 0), rows.length] as const;
  }), [currentSales]);
  const donutRows = useMemo(() => {
    const totals = new Map<string, number>();
    for (const sale of currentSales) totals.set(sale.category, (totals.get(sale.category) ?? 0) + sale.totalPrice);
    return [...totals.entries()].sort((left, right) => right[1] - left[1]).slice(0, 4);
  }, [currentSales]);
  const donutTotal = donutRows.reduce((total, row) => total + row[1], 0);
  const salesTable: DataTable = {
    columns: [
      { name: "Weekday", displayName: "Weekday" },
      { name: "Sales", displayName: "Net sales", format: "$#,##0.00" },
      { name: "Transactions", displayName: "Transactions", format: "#,##0" },
    ],
    rows: weekdayRows.map(row => [row[0], row[1], row[2]]),
  };

  const searchFor = globalSearch.trim().toLowerCase();
  const searchedProducts = scenario.inventory.filter(product => !searchFor || `${product.name} ${product.category} ${product.supplier} ${product.sku}`.toLowerCase().includes(searchFor));
  const selectedSnapshot = scenario.monthlyInventory.find(snapshot => snapshot.month === selectedMonth) ?? scenario.monthlyInventory.at(-1)!;
  const priorSnapshot = scenario.monthlyInventory.find(snapshot => snapshot.month === months.at(-2)) ?? selectedSnapshot;
  const expiredProducts = scenario.inventory.filter(product => product.stock > 0 && product.expiryDate <= scenario.asOf);
  const salesDates = [...new Set(currentSales.map(sale => sale.date))].sort();
  const focusDate = salesDates.at(-1) ?? scenario.asOf;
  const priorDate = salesDates.at(-2);
  const dailySales = currentSales.filter(sale => sale.date === focusDate);
  const priorDayTotal = currentSales.filter(sale => sale.date === priorDate).reduce((total, sale) => total + sale.totalPrice, 0);
  const dailyTotal = dailySales.reduce((total, sale) => total + sale.totalPrice, 0);
  const dailyTrend = salesDates.slice(-7).map(date => currentSales.filter(sale => sale.date === date).reduce((total, sale) => total + sale.totalPrice, 0));
  const sparkline = (field: keyof MonthSnapshot) => scenario.monthlyInventory.map(snapshot => Number(snapshot[field]));
  const noSales = currentSales.length === 0;

  return (
    <div className="pharmacy-app">
      <aside className={`pharmacy-sidebar ${mobileMenuOpen ? "is-open" : ""}`}>
        <div className="pharmacy-brand"><span className="brand-symbol"><Activity aria-hidden="true" /></span><span>Pharmacy</span></div>
        <nav className="pharmacy-nav" aria-label="Pharmacy navigation">
          {navigation.map((item, index) => {
            const Icon = item.icon;
            const isNewGroup = item.group !== navigation[index - 1]?.group;
            return <div key={item.title}>
              {isNewGroup && <p className="nav-group-title">{item.group}</p>}
              <button type="button" className={`pharmacy-nav-item ${view === item.title ? "active" : ""}`} onClick={() => { setView(item.title as PharmacyView); setMobileMenuOpen(false); }}>
                <Icon aria-hidden="true" /><span>{item.title}</span>{view === item.title && <span className="nav-selected-dot" />}
              </button>
            </div>;
          })}
        </nav>
        <div className="sidebar-foot"><span className="scenario-dot" /> Scenario data preview<br /><span>Generated pharmacy dataset</span></div>
      </aside>

      {mobileMenuOpen && <button type="button" aria-label="Close navigation" className="mobile-scrim" onClick={() => setMobileMenuOpen(false)} />}

      <main className="pharmacy-main">
        <header className="pharmacy-topbar">
          <button type="button" className="mobile-menu-button" aria-label="Open navigation" onClick={() => setMobileMenuOpen(true)}><Menu /></button>
          <label className="top-search"><Search aria-hidden="true" /><input value={globalSearch} onChange={event => setGlobalSearch(event.target.value)} placeholder="Search products, categories..." aria-label="Search products and categories" /><kbd>⌘ K</kbd></label>
          <div className="top-actions">
            <button type="button" aria-label={`Switch to ${isDark ? "light" : "dark"} theme`} title={`Switch to ${isDark ? "light" : "dark"} theme`} className="icon-button" onClick={toggleTheme}>{isDark ? <Sun /> : <Moon />}</button>
            <button type="button" aria-label="Notifications" className="icon-button notification-button"><Bell /><span /></button>
            <div className="user-menu"><span className="user-avatar">PM</span><span className="user-copy"><strong>Pharmacy Manager</strong><small>Store administrator</small></span><ChevronDown aria-hidden="true" /></div>
          </div>
        </header>

        <div className="pharmacy-content">
          <div className="welcome-row">
            <div><p className="breadcrumb">PHARMACY <span>/</span> {view.toUpperCase()}</p><h1>{view === "Dashboard" ? "Welcome back, Pharmacy Team!" : view}</h1><p className="welcome-subtitle">{view === "Dashboard" ? "Your store at a glance. A clearer view of sales, stock and daily operations." : `Explore your ${view.toLowerCase()} workspace.`}</p></div>
            <div className="welcome-actions"><span className="preview-badge"><span className="scenario-dot" /> Scenario preview</span><select value={scenarioKey} onChange={event => setScenarioKey(event.target.value as ScenarioKey)} aria-label="Select analysis scenario" className="scenario-select"><option value="steady">Steady demand</option><option value="surge">Demand surge</option><option value="delay">Supplier delay</option></select></div>
          </div>

          {view === "Dashboard" ? <>
            <section className="sales-heading"><div><div className="section-title-wrap"><span className="section-mark"><ShoppingBag aria-hidden="true" /></span><div><h2>Pharmacy Sales Results</h2><p>Performance summary <span className="subtle-divider">·</span> {monthLabel(selectedMonth)}</p></div></div></div>
              <label className="period-select"><CalendarDays aria-hidden="true" /><select value={month} onChange={event => setMonth(event.target.value)} aria-label="Select reporting period"><option value="current">This Month</option><option value="previous">Last Month</option><option value="all">All Periods</option>{months.slice(0, -2).map(monthValue => <option key={monthValue} value={monthValue}>{monthLabel(monthValue)}</option>)}</select><ChevronDown aria-hidden="true" /></label>
            </section>

            <section className="kpi-grid" aria-label="Pharmacy key performance indicators">
              <MetricCard label="Today's sales" value={currencyExact.format(dailyTotal)} note={`${dailySales.length} transactions on ${shortDate(focusDate)}`} trend={dailyTrend} palette="mint" icon={<WalletCards aria-hidden="true" />} delta={changePercent(dailyTotal, priorDayTotal, "vs. prior day")} />
              <MetricCard label="Available categories" value={`${selectedSnapshot.availableCategories}`} note={`of ${scenario.categories.length} product categories`} trend={sparkline("availableCategories")} palette="aqua" icon={<Tags aria-hidden="true" />} delta={`${selectedSnapshot.availableCategories - priorSnapshot.availableCategories >= 0 ? "+" : ""}${selectedSnapshot.availableCategories - priorSnapshot.availableCategories} this month`} />
              <MetricCard label="Expired medicines" value={`${expiredProducts.length}`} note={`${selectedSnapshot.expired} expired in selected period`} trend={sparkline("expired")} palette="rose" icon={<Package aria-hidden="true" />} delta={selectedSnapshot.expired === priorSnapshot.expired ? "No change this month" : `${selectedSnapshot.expired - priorSnapshot.expired > 0 ? "+" : ""}${selectedSnapshot.expired - priorSnapshot.expired} this month`} />
              <MetricCard label="System users" value={`${scenario.users.length}`} note="Store team accounts" trend={scenario.monthlyInventory.map(() => scenario.users.length)} palette="lilac" icon={<Users aria-hidden="true" />} delta="All active" />
            </section>

            <section className="visual-grid" aria-label="Pharmacy sales analytics">
              <article className="surface-card donut-card">
                <div className="card-heading"><div><h2>Graph Report</h2><p>Sales contribution by category</p></div><button type="button" className="more-button" aria-label="More graph report options"><Ellipsis /></button></div>
                {noSales ? <EmptyChart /> : <>
                  <div className="donut-visual" role="img" aria-label={`Sales distribution by category, total ${currency.format(donutTotal)}`}>
                    <div className="donut-ring" style={{ background: createDonutGradient(donutRows, donutTotal) }}><div className="donut-hole"><span>Total sales</span><strong>{currency.format(donutTotal)}</strong></div></div>
                    {donutRows.map(([category, value], index) => <span key={category} className={`donut-callout callout-${index}`}>{Math.round(value / Math.max(1, donutTotal) * 100)}%</span>)}
                  </div>
                  <div className="chart-legend">
                    {donutRows.map(([category, value], index) => <button type="button" className={`legend-item ${categoryFilter === category ? "selected" : ""}`} key={category} onClick={() => setCategoryFilter(categoryFilter === category ? "all" : category)} aria-pressed={categoryFilter === category} title={`${category}: ${currencyExact.format(value)}`}><i className={`legend-dot palette-${index}`} />{category}</button>)}
                  </div>
                </>}
              </article>

              <article className="surface-card sales-chart-card">
                <div className="card-heading"><div><h2>Total Sales Overview</h2><p>Sales by day of week <span className="subtle-divider">·</span> {monthLabel(selectedMonth)}</p></div><button type="button" className="more-button" aria-label="More sales chart options"><Ellipsis /></button></div>
                <div className="sales-chart-wrap">{noSales ? <EmptyChart /> : <VegaVisual spec={salesByWeekdaySpec} data={salesTable} theme={theme} />}</div>
              </article>
            </section>

            <section className="surface-card recent-sales-card">
              <div className="recent-heading"><div className="card-heading-title"><h2>Recent Sales List</h2><p>{selectedSales.length.toLocaleString()} transactions in {monthLabel(selectedMonth)}</p></div><div className="table-tools">
                <label className="table-search"><Search aria-hidden="true" /><input value={search} onChange={event => setSearch(event.target.value)} placeholder="Search..." aria-label="Search recent sales" /></label>
                <label className="compact-select"><ListFilter aria-hidden="true" /><select aria-label="Filter sales category" value={categoryFilter} onChange={event => setCategoryFilter(event.target.value)}><option value="all">All categories</option>{scenario.categories.map(category => <option key={category} value={category}>{category}</option>)}</select><ChevronDown aria-hidden="true" /></label>
                <label className="compact-select sort-select"><SlidersHorizontal aria-hidden="true" /><select aria-label="Sort recent sales" value={sort} onChange={event => setSort(event.target.value)}><option value="recent">Recent first</option><option value="value">Highest value</option><option value="product">Medicine A–Z</option></select><ChevronDown aria-hidden="true" /></label>
              </div></div>
              <div className="sales-table-wrap"><table className="sales-table"><thead><tr><th>Sale ID</th><th>Medicine</th><th>Category</th><th className="number-cell">Qty</th><th>Payment</th><th className="number-cell">Total price</th><th>Date</th><th aria-label="Actions" /></tr></thead><tbody>
                {shownSales.map((sale, index) => <tr key={sale.id}><td><span className="sale-id">{sale.id}</span></td><td><div className="medicine-cell"><span className={`medicine-icon medicine-tone-${index % 4}`}><Pill aria-hidden="true" /></span><span><strong>{sale.productName}</strong><small>{sale.productSku}</small></span></div></td><td><span className="category-tag">{sale.category}</span></td><td className="number-cell">{sale.quantity}</td><td><span className={`payment-dot payment-${sale.payment.toLowerCase()}`} />{sale.payment}</td><td className="number-cell price-cell">{currencyExact.format(sale.totalPrice)}</td><td>{formatDateTime(sale.date, sale.time)}</td><td><button type="button" className="row-action" aria-label={`View ${sale.id}`} title={`${sale.id} · ${sale.productName}`}><Ellipsis /></button></td></tr>)}
                {shownSales.length === 0 && <tr><td colSpan={8} className="table-empty">No sales match your search and filters.</td></tr>}
              </tbody></table></div>
              <div className="table-footer"><span>Showing {shownSales.length} of {selectedSales.length.toLocaleString()} sales</span><button type="button" className="view-all-button" onClick={() => setView("Sales")}>View all sales <span aria-hidden="true">→</span></button></div>
            </section>
            <p className="data-notice"><span className="scenario-dot" /> Generated scenario dataset <span>·</span> Not connected to a live pharmacy inventory system</p>
          </> : <PharmacyWorkspace view={view} scenario={scenario} products={searchedProducts} onNavigate={setView} />}
        </div>
      </main>
    </div>
  );
}

function MetricCard({ label, value, note, trend, palette, icon, delta }: { label: string; value: string; note: string; trend: number[]; palette: string; icon: React.ReactNode; delta: string }) {
  return <article className={`metric-card metric-${palette}`}>
    <div className="metric-card-top"><span className="metric-icon">{icon}</span><button type="button" className="metric-menu" aria-label={`${label} options`}><Ellipsis /></button></div>
    <div className="metric-label">{label}</div>
    <div className="metric-content"><div><strong className="metric-value">{value}</strong><p className="metric-note">{note}</p><span className="metric-delta"><Check aria-hidden="true" />{delta}</span></div><SparkBars values={trend} /></div>
  </article>;
}

function SparkBars({ values }: { values: number[] }) {
  const max = Math.max(1, ...values);
  return <svg className="spark-bars" viewBox="0 0 72 58" role="img" aria-label="Recent period trend">
    {values.map((value, index) => {
      const height = Math.max(7, value / max * 48);
      const x = 3 + index * (66 / Math.max(1, values.length));
      const width = 5.5;
      return <rect key={`${index}-${value}`} x={x} y={54 - height} width={width} height={height} rx="2.75" className={index === values.length - 1 ? "spark-current" : "spark-prior"} />;
    })}
    <path d="M2 55.5H70" className="spark-baseline" />
  </svg>;
}

function EmptyChart() {
  return <div className="empty-chart"><Boxes aria-hidden="true" /><span>No sales in this period</span></div>;
}

function PharmacyWorkspace({ view, scenario, products, onNavigate }: { view: PharmacyView; scenario: ScenarioData; products: PharmacyProduct[]; onNavigate: (view: PharmacyView) => void }) {
  const [query, setQuery] = useState("");
  const search = query.trim().toLowerCase();
  const filteredProducts = products.filter(product => !search || `${product.name} ${product.category} ${product.supplier} ${product.sku}`.toLowerCase().includes(search));
  const categoryRows = scenario.categories.map(category => {
    const items = scenario.inventory.filter(product => product.category === category);
    return { category, products: items.length, stock: items.reduce((sum, product) => sum + product.stock, 0), low: items.filter(product => product.stock <= product.reorderLevel).length };
  });
  const customerRows = new Map<string, { count: number; total: number }>();
  scenario.sales.forEach((sale, index) => {
    const customer = `Customer ${String((index % 96) + 1).padStart(3, "0")}`;
    const row = customerRows.get(customer) ?? { count: 0, total: 0 };
    row.count += 1;
    row.total += sale.totalPrice;
    customerRows.set(customer, row);
  });

  if (view === "Categories") return <section className="workspace-card"><div className="card-heading"><div><h2>Product categories</h2><p>Inventory coverage across {categoryRows.length} categories</p></div></div><div className="category-grid">{categoryRows.map(row => <article key={row.category} className="category-summary"><span className="category-summary-icon"><Tags /></span><strong>{row.category}</strong><span>{row.products} medicines · {row.stock.toLocaleString()} units</span><small>{row.low ? `${row.low} at reorder level` : "Stock levels healthy"}</small></article>)}</div></section>;

  if (view === "Customers") return <section className="workspace-card"><div className="card-heading"><div><h2>Customer activity</h2><p>Generated customer IDs with purchases in the selected scenario</p></div></div><SimpleTable headers={["Customer", "Transactions", "Total spend"]} rows={[...customerRows.entries()].slice(0, 14).map(([name, row]) => [name, String(row.count), currency.format(row.total)])} /></section>;

  if (view === "Payments") {
    const payments = ["Card", "Cash", "UPI"].map(method => {
      const rows = scenario.sales.filter(sale => sale.payment === method);
      return [method, rows.length.toLocaleString(), currency.format(rows.reduce((sum, sale) => sum + sale.totalPrice, 0))];
    });
    return <section className="workspace-card"><div className="card-heading"><div><h2>Payments overview</h2><p>Transaction totals by payment method</p></div></div><SimpleTable headers={["Payment method", "Transactions", "Gross amount"]} rows={payments} /></section>;
  }

  if (view === "Settings") return <section className="workspace-card settings-card"><div className="card-heading"><div><h2>Scenario settings</h2><p>Explore generated operating conditions for this pharmacy dashboard</p></div></div><div className="settings-scenario"><div><strong>{scenario.label}</strong><p>{scenario.description}</p></div><button type="button" className="primary-button" onClick={() => onNavigate("Dashboard")}>Return to dashboard</button></div><div className="scenario-choices"><button onClick={() => onNavigate("Dashboard")} type="button"><Check /> Inventory preview uses scenario data generated for the selected condition.</button></div></section>;

  const inventoryView = view === "Products";
  const salesRows = scenario.sales.slice().sort((left, right) => right.date.localeCompare(left.date) || right.time.localeCompare(left.time)).filter(sale => !search || `${sale.id} ${sale.productName} ${sale.category}`.toLowerCase().includes(search)).slice(0, 40);
  const tableRows = inventoryView
    ? filteredProducts.map(product => [product.sku, product.name, product.category, product.supplier, product.stock.toLocaleString(), product.reorderLevel.toLocaleString(), product.expiryDate, currencyExact.format(product.unitPrice)])
    : salesRows.map(sale => [sale.id, sale.productName, sale.category, sale.quantity.toLocaleString(), sale.payment, currencyExact.format(sale.totalPrice), sale.date]);
  const headers = inventoryView ? ["SKU", "Medicine", "Category", "Supplier", "In stock", "Reorder at", "Expiry date", "Unit price"] : ["Sale ID", "Medicine", "Category", "Qty", "Payment", "Total", "Date"];
  const currentView: PharmacyView = view === "Orders" ? "Orders" : view === "Sales" ? "Sales" : view === "Reports" ? "Reports" : "Products";
  const title = currentView === "Orders" ? "Recent orders and transactions" : currentView === "Reports" ? "Pharmacy reports" : inventoryView ? "Medicine inventory" : "Sales register";
  const subtitle = inventoryView ? `${scenario.inventory.length} medicines · ${scenario.suppliers.length} suppliers · scenario: ${scenario.label}` : `Generated transaction history · scenario: ${scenario.label}`;
  return <section className="workspace-card"><div className="card-heading"><div><h2>{title}</h2><p>{subtitle}</p></div><label className="table-search workspace-search"><Search aria-hidden="true" /><input value={query} onChange={event => setQuery(event.target.value)} placeholder={`Search ${inventoryView ? "inventory" : "transactions"}...`} aria-label={`Search ${inventoryView ? "inventory" : "transactions"}`} /></label></div><SimpleTable headers={headers} rows={tableRows} /></section>;
}

function SimpleTable({ headers, rows }: { headers: string[]; rows: string[][] }) {
  return <div className="sales-table-wrap"><table className="sales-table"><thead><tr>{headers.map(header => <th key={header}>{header}</th>)}</tr></thead><tbody>{rows.map((row, index) => <tr key={`${row[0]}-${index}`}>{row.map((value, cellIndex) => <td key={`${cellIndex}-${value}`}>{value}</td>)}</tr>)}{rows.length === 0 && <tr><td colSpan={headers.length} className="table-empty">No records match the current search.</td></tr>}</tbody></table></div>;
}

function createDonutGradient(rows: Array<[string, number]>, total: number) {
  const colors = ["var(--color-chart-mint)", "var(--color-chart-lilac)", "var(--color-chart-rose)", "var(--color-chart-lime)"];
  let cursor = 0;
  const segments = rows.map((row, index) => {
    const value = row[1];
    const start = cursor;
    cursor += total ? value / total * 100 : 0;
    return `${colors[index % colors.length]} ${start}% ${cursor}%`;
  });
  return `conic-gradient(${segments.join(", ")})`;
}

function formatDateTime(date: string, time: string) {
  return `${new Intl.DateTimeFormat("en-US", { month: "short", day: "2-digit" }).format(new Date(`${date}T12:00:00`))}, ${time}`;
}

function shortDate(date: string) {
  return new Intl.DateTimeFormat("en-US", { month: "short", day: "numeric" }).format(new Date(`${date}T12:00:00`));
}

function monthLabel(month: string | undefined) {
  if (!month) return "All periods";
  const date = new Date(`${month}-01T12:00:00`);
  return new Intl.DateTimeFormat("en-US", { month: "short", year: "numeric" }).format(date);
}

function changePercent(current: number, previous: number, comparison = "vs. prior month") {
  if (!previous || current === previous) return `No change ${comparison.replace("vs. ", "").replace("prior ", "")}`;
  const change = (current - previous) / previous * 100;
  return `${change > 0 ? "+" : ""}${change.toFixed(1)}% ${comparison}`;
}
