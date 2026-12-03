import { useState } from "react";
import type { ReactNode } from "react";
import { InteractionManager } from "@microsoft/fabric-interaction-manager";
import type { InteractionConfiguration, ManagedInteractionSource } from "@microsoft/fabric-interaction-manager";
import { InteractionManagerProvider, useInteractionManager, useManagedInteractionSource } from "@microsoft/fabric-interaction-manager/react";
import { KpiCard, VegaVisual } from "@microsoft/fabric-visuals";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import { DropdownSlicer, DateSlicer } from "@microsoft/fabric-slicers";
import { Activity, ArrowDownRight, ArrowUpRight, CalendarDays, Moon, RotateCcw, Sun, Users, LayoutDashboard, CalendarCheck2, BriefcaseBusiness, ClipboardList, MapPin, SunMoon } from "lucide-react";
import type { DataTable } from "@microsoft/fabric-visuals-core";
import { DataGrid } from "@microsoft/fabric-datagrid";
import { useQueryFactoryTarget } from "@/hooks/use-query-factory-target";
import { useSemanticModelQuery } from "@/hooks/use-semantic-model-query";
import { useThemeContext } from "@/hooks/theme.context";
import type { QueryFactoryTargetState } from "@/hooks/use-query-factory-target";
import { isThrottlingError } from "@/lib/semantic-model-errors";
import { toDataTable } from "@/lib/to-data-table";
import { attendanceSummary, departmentAttendance, monthlyAttendance, statusBreakdown, monthFilter, departmentFilter, statusFilter, locationFilter, shiftFilter, weekdayAttendance, staffingCoverage, exceptionReview } from "@/queries/attendance";
import { AttendanceActionTracker } from "@/components/attendance-action-tracker";

const interactionConfiguration: InteractionConfiguration = {
    semanticModelId: "cf562952-de21-4c9f-b279-e31e523989e5",
    fields: {
        Month: { table: "Calendar", column: "Month", dataType: "date" },
        Department: { table: "Organization", column: "Department", dataType: "string" },
        Status: { table: "Attendance", column: "Status", dataType: "string" },
        Location: { table: "Organization", column: "Location", dataType: "string" },
        Shift: { table: "Organization", column: "Shift", dataType: "string" },
        Weekday: { table: "Calendar", column: "Weekday", dataType: "string" },
    },
    components: {
        "attendance-monthly": {
            kind: "visual",
            selectableFields: ["Month"],
            sourceEffect: "filter",
            canFilter: true,
            canHighlight: false,
        },
        "attendance-departments": {
            kind: "visual",
            selectableFields: ["Department"],
            sourceEffect: "filter",
            canFilter: true,
            canHighlight: false,
        },
        "attendance-status": {
            kind: "visual",
            selectableFields: ["Status"],
            sourceEffect: "filter",
            canFilter: true,
            canHighlight: false,
        },
        "attendance-summary": {
            kind: "custom",
            selectableFields: [],
            sourceEffect: "filter",
            canFilter: true,
            canHighlight: false,
        },
        "attendance-month-filter": { kind: "slicer", selectableFields: ["Month"] },
        "attendance-department-filter": { kind: "slicer", selectableFields: ["Department"] },
        "attendance-status-filter": { kind: "slicer", selectableFields: ["Status"] },
        "attendance-location-filter": { kind: "slicer", selectableFields: ["Location"] },
        "attendance-shift-filter": { kind: "slicer", selectableFields: ["Shift"] },
        "attendance-weekday": { kind: "visual", selectableFields: ["Weekday", "Department"], sourceEffect: "filter", canFilter: true, canHighlight: false },
        "attendance-staffing-grid": { kind: "grid", selectableFields: ["Department", "Location", "Shift"] },
        "attendance-exception-grid": { kind: "grid", selectableFields: ["Department"] },
    },
    rules: [
        { sourceId: "attendance-status-filter", targetId: "attendance-staffing-grid", targetEffect: "none" },
        { sourceId: "attendance-status", targetId: "attendance-staffing-grid", targetEffect: "none" },
    ],
};

function AttendanceDashboardPage() {
    const { isDark, toggleTheme } = useThemeContext();
    const { theme } = useThemeContext();
    const manager = useInteractionManager();
    const [activeView, setActiveView] = useState<"overview" | "attendance" | "staffing" | "review">("overview");
    const [filterGeneration, setFilterGeneration] = useState(0);
    const monthlySource = useManagedInteractionSource("attendance-monthly");
    const departmentSource = useManagedInteractionSource("attendance-departments");
    const statusSource = useManagedInteractionSource("attendance-status");
    const monthFilterSource = useManagedInteractionSource("attendance-month-filter");
    const departmentFilterSource = useManagedInteractionSource("attendance-department-filter");
    const statusFilterSource = useManagedInteractionSource("attendance-status-filter");
    const locationFilterSource = useManagedInteractionSource("attendance-location-filter");
    const shiftFilterSource = useManagedInteractionSource("attendance-shift-filter");
    const weekdaySource = useManagedInteractionSource("attendance-weekday");
    const staffingSource = useManagedInteractionSource("attendance-staffing-grid");
    const exceptionSource = useManagedInteractionSource("attendance-exception-grid");
    const monthOptionsResult = useSemanticModelQuery(monthFilter);
    const departmentOptionsResult = useSemanticModelQuery(departmentFilter);
    const statusOptionsResult = useSemanticModelQuery(statusFilter);
    const locationOptionsResult = useSemanticModelQuery(locationFilter);
    const shiftOptionsResult = useSemanticModelQuery(shiftFilter);
    const summary = useQueryFactoryTarget("attendance-summary", attendanceSummary, {});
    const monthly = useQueryFactoryTarget("attendance-monthly", monthlyAttendance, {});
    const departments = useQueryFactoryTarget("attendance-departments", departmentAttendance, {});
    const statuses = useQueryFactoryTarget("attendance-status", statusBreakdown, {});
    const weekday = useQueryFactoryTarget("attendance-weekday", weekdayAttendance, {});
    const staffing = useQueryFactoryTarget("attendance-staffing-grid", staffingCoverage, {});
    const exceptionResults = useQueryFactoryTarget("attendance-exception-grid", exceptionReview, {});

    const summaryData = targetData(summary);
    const monthlyData = targetData(monthly);
    const departmentData = targetData(departments);
    const statusData = targetData(statuses);
    const weekdayData = targetData(weekday);
    const staffingData = targetData(staffing);
    const exceptionData = targetData(exceptionResults);
    const monthOptions = monthOptionsResult.data?.status === "success"
        ? toDataTable(monthOptionsResult.data.table, monthFilter.columnMetadata)
        : undefined;
    const departmentOptions = departmentOptionsResult.data?.status === "success"
        ? toDataTable(departmentOptionsResult.data.table, departmentFilter.columnMetadata)
        : undefined;
    const statusOptions = statusOptionsResult.data?.status === "success"
        ? toDataTable(statusOptionsResult.data.table, statusFilter.columnMetadata)
        : undefined;
    const locationOptions = locationOptionsResult.data?.status === "success"
        ? toDataTable(locationOptionsResult.data.table, locationFilter.columnMetadata)
        : undefined;
    const shiftOptions = shiftOptionsResult.data?.status === "success"
        ? toDataTable(shiftOptionsResult.data.table, shiftFilter.columnMetadata)
        : undefined;
    const monthValues = monthOptions?.rows.map(row => row[0]).filter((value): value is string => typeof value === "string") ?? [];
    const departmentValues = departmentOptions?.rows.map(row => row[0]).filter((value): value is string => typeof value === "string") ?? [];
    const periodLabel = formatPeriod(monthValues);
    const movement = getAttendanceMovement(monthlyData);

    return (
        <div className="dashboard-shell min-h-full bg-background text-foreground">
            <aside className="dashboard-sidebar bg-sidebar text-sidebar-foreground">
                <div className="flex items-center gap-3">
                    <span className="flex icon-size-500 items-center justify-center rounded-xl bg-brand text-on-brand"><Activity aria-hidden="true" className="icon-size-300" /></span>
                    <div><p className="text-300 font-semibold text-on-brand">Workforce</p><p className="text-300 font-semibold text-on-brand">Intelligence</p></div>
                </div>
                <p className="dashboard-sidebar-label text-100 font-semibold uppercase tracking-[0.16em] text-muted-foreground">Analytics workspace</p>
                <nav aria-label="Dashboard views" className="dashboard-nav space-y-1">
                    <ViewButton active={activeView === "overview"} onClick={() => setActiveView("overview")} icon={<LayoutDashboard aria-hidden="true" className="icon-size-200" />}>Executive overview</ViewButton>
                    <ViewButton active={activeView === "attendance"} onClick={() => setActiveView("attendance")} icon={<CalendarCheck2 aria-hidden="true" className="icon-size-200" />}>Attendance & leave</ViewButton>
                    <ViewButton active={activeView === "staffing"} onClick={() => setActiveView("staffing")} icon={<BriefcaseBusiness aria-hidden="true" className="icon-size-200" />}>Staffing & overtime</ViewButton>
                    <ViewButton active={activeView === "review"} onClick={() => setActiveView("review")} icon={<ClipboardList aria-hidden="true" className="icon-size-200" />}>HR exception review</ViewButton>
                </nav>
                <div className="dashboard-sidebar-footer mt-auto border-t border-sidebar-border pt-4 text-100 leading-5 text-sidebar-foreground/70">LIVE SEMANTIC MODEL<br />Shared action queue<br />Authenticated workspace</div>
            </aside>
            <main className="dashboard-main min-h-full px-4 py-5 sm:px-7 sm:py-8">
            <div className="mx-auto max-w-7xl space-y-6">
                <header className="flex items-center justify-between gap-4">
                    <div className="flex items-center gap-3">
                        <span className="flex icon-size-600 items-center justify-center rounded-2xl bg-brand text-on-brand shadow-container-4"><Activity aria-hidden="true" className="icon-size-300" /></span>
                        <div>
                            <p className="text-300 font-semibold tracking-tight text-emphasis-foreground">People analytics</p>
                            <p className="text-200 text-muted-foreground">Workforce intelligence</p>
                        </div>
                    </div>
                    <div className="flex flex-wrap items-center justify-end gap-2">
                        <button type="button" onClick={() => { manager.clearAll(); setFilterGeneration(value => value + 1); }} className="inline-flex min-h-10 items-center gap-2 rounded-xl border border-border bg-card px-3 text-300 font-medium text-foreground shadow-container-2 transition-colors hover:bg-hover focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"><RotateCcw aria-hidden="true" className="icon-size-200" /> Reset filters</button>
                        <button type="button" onClick={toggleTheme} aria-label={`Switch to ${isDark ? "light" : "dark"} theme`} className="inline-flex min-h-10 items-center gap-2 rounded-xl border border-border bg-card px-3 text-300 font-medium text-foreground shadow-container-2 transition-colors hover:bg-hover focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring">
                            {isDark ? <Sun aria-hidden="true" className="icon-size-200" /> : <Moon aria-hidden="true" className="icon-size-200" />}
                            {isDark ? "Light theme" : "Dark theme"}
                        </button>
                    </div>
                </header>

                <section className="attendance-hero relative overflow-hidden rounded-3xl p-6 text-on-brand shadow-container-8 sm:p-9" aria-labelledby="page-title">
                    <div className="relative z-10 max-w-3xl space-y-4">
                        <div className="inline-flex items-center gap-2 rounded-full border border-on-brand/20 bg-on-brand/10 px-3 py-1 text-200 font-semibold tracking-wide"><span className="icon-size-100 rounded-full bg-success" aria-hidden="true" /> LIVE WORKFORCE REPORT</div>
                        <h1 id="page-title" className="font-page-title text-page-title text-on-brand sm:text-hero-800">Attendance, with a clearer lens.</h1>
                        <p className="max-w-2xl text-300 leading-6 text-on-brand/80">Monitor presence, punctuality, and absence cost across your organization. Choose a filter or select any chart mark to explore the details.</p>
                        <div className="inline-flex items-center gap-2 rounded-xl bg-on-brand/10 px-3 py-2 text-200 font-medium text-on-brand/90"><CalendarDays aria-hidden="true" className="icon-size-200" /> Available period <span className="font-semibold text-on-brand">{periodLabel}</span></div>
                    </div>
                </section>

                <section aria-label="Report filters" className="grid grid-cols-1 gap-3 rounded-2xl border border-border bg-card p-4 shadow-container-2 md:grid-cols-3 xl:grid-cols-5">
                    <FilterField label="Reporting month" icon={<CalendarDays aria-hidden="true" className="icon-size-200" />}>
                        {monthOptions ? <DateSlicer key={`month-filter-${filterGeneration}`} data={monthOptions} column="Month" title="Select dates" dataType="date" displayOptions={{ numberOfMonths: 1, showPresets: true }} onInteraction={monthFilterSource.onInteraction} /> : <FilterLoading error={monthOptionsResult.error} loading={monthOptionsResult.isLoading} />}
                    </FilterField>
                    <FilterField label="Department" icon={<Users aria-hidden="true" className="icon-size-200" />}>
                        {departmentOptions ? <DropdownSlicer key={`department-filter-${filterGeneration}`} data={departmentOptions} column="Department" title="All departments" displayOptions={{ showSearch: true }} onInteraction={departmentFilterSource.onInteraction} /> : <FilterLoading error={departmentOptionsResult.error} loading={departmentOptionsResult.isLoading} />}
                    </FilterField>
                    <FilterField label="Attendance status" icon={<Activity aria-hidden="true" className="icon-size-200" />}>
                        {statusOptions ? <DropdownSlicer key={`status-filter-${filterGeneration}`} data={statusOptions} column="Status" title="All statuses" displayOptions={{ showSearch: true }} onInteraction={statusFilterSource.onInteraction} /> : <FilterLoading error={statusOptionsResult.error} loading={statusOptionsResult.isLoading} />}
                    </FilterField>
                    <FilterField label="Location" icon={<MapPin aria-hidden="true" className="icon-size-200" />}>
                        {locationOptions ? <DropdownSlicer key={`location-filter-${filterGeneration}`} data={locationOptions} column="Location" title="All locations" displayOptions={{ showSearch: false }} onInteraction={locationFilterSource.onInteraction} /> : <FilterLoading error={locationOptionsResult.error} loading={locationOptionsResult.isLoading} />}
                    </FilterField>
                    <FilterField label="Shift" icon={<SunMoon aria-hidden="true" className="icon-size-200" />}>
                        {shiftOptions ? <DropdownSlicer key={`shift-filter-${filterGeneration}`} data={shiftOptions} column="Shift" title="All shifts" displayOptions={{ showSearch: false }} onInteraction={shiftFilterSource.onInteraction} /> : <FilterLoading error={shiftOptionsResult.error} loading={shiftOptionsResult.isLoading} />}
                    </FilterField>
                    {monthFilterSource.error && <p role="alert" className="text-200 text-destructive">Month filter: {monthFilterSource.error.message}</p>}
                    {departmentFilterSource.error && <p role="alert" className="text-200 text-destructive">Department filter: {departmentFilterSource.error.message}</p>}
                    {statusFilterSource.error && <p role="alert" className="text-200 text-destructive">Status filter: {statusFilterSource.error.message}</p>}
                    {locationFilterSource.error && <p role="alert" className="text-200 text-destructive">Location filter: {locationFilterSource.error.message}</p>}
                    {shiftFilterSource.error && <p role="alert" className="text-200 text-destructive">Shift filter: {shiftFilterSource.error.message}</p>}
                </section>

                <section aria-label="Attendance summary" hidden={activeView !== "overview"} className="space-y-4">
                    <div className="flex flex-wrap items-end justify-between gap-2"><div><p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">Executive snapshot</p><h2 className="mt-1 text-500 font-semibold text-emphasis-foreground">Your workforce at a glance</h2></div><p className="text-200 text-muted-foreground">Metrics update with every filter</p></div>
                    {summaryData && summaryData.rows.length > 0
                        ? <>{targetError(summary) && <QueryNotice error={targetError(summary)} stale={summary.status === "refresh-error"} />}<div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-5">
                                    <MetricCard table={summaryData} field="AttendanceRate" title="Attendance rate" palette="bg-kpi-mint" />
                                    <MetricCard table={summaryData} field="TotalEmployees" title="Employees" palette="bg-kpi-sky" />
                                    <MetricCard table={summaryData} field="UnplannedAbsenceDays" title="Unplanned absence days" palette="bg-kpi-peach" />
                                    <MetricCard table={summaryData} field="LateMinutes" title="Late minutes" palette="bg-kpi-rose" />
                                    <MetricCard table={summaryData} field="EstimatedAbsenceCostINR" title="Absence cost (INR)" palette="bg-kpi-lavender" />
                        </div></>
                        : summary.status === "loading" ? <MetricSkeleton />
                            : summaryData ? <div className="space-y-3">{targetError(summary) && <QueryNotice error={targetError(summary)} stale={summary.status === "refresh-error"} />}<EmptyPanel title="No summary data matches these selections." /></div>
                                : <QueryNotice error={targetError(summary)} stale={false} />}
                </section>

                <section aria-label="Attendance analysis" hidden={activeView !== "overview"} className="space-y-4">
                    <div><p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">Explore the signals</p><h2 className="mt-1 text-500 font-semibold text-emphasis-foreground">Where patterns emerge</h2></div>
                    <div className="grid grid-cols-1 gap-4 xl:grid-cols-12">
                        <ChartPanel className="xl:col-span-8" title="Monthly attendance rate" subtitle="Model-defined rate by month · Select a point to filter" data={monthlyData} loading={monthly.status === "loading"} error={targetError(monthly)} stale={monthly.status === "refresh-error"} source={monthlySource} spec={monthlyAttendance().vegaLiteSpec} />
                        <ChartPanel className="xl:col-span-4" title="Late minutes by department" subtitle="Select a department to filter the report" data={departmentData} loading={departments.status === "loading"} error={targetError(departments)} stale={departments.status === "refresh-error"} source={departmentSource} spec={departmentAttendance().vegaLiteSpec} />
                        <ChartPanel className="xl:col-span-7" title="Attendance days by status" subtitle="Missing punches are available in the tooltip" data={statusData} loading={statuses.status === "loading"} error={targetError(statuses)} stale={statuses.status === "refresh-error"} source={statusSource} spec={statusBreakdown().vegaLiteSpec} />
                        <InsightPanel movement={movement} className="xl:col-span-5" />
                    </div>
                </section>
                <section aria-label="Attendance and leave analytics" hidden={activeView !== "attendance"} className="space-y-4">
                    <div><p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">Attendance & leave</p><h2 className="mt-1 text-500 font-semibold text-emphasis-foreground">Availability patterns</h2><p className="mt-1 text-300 text-muted-foreground">Explore attendance rates by month, status, weekday, and department.</p></div>
                    <div className="grid grid-cols-1 gap-4 xl:grid-cols-12">
                        <ChartPanel className="xl:col-span-7" title="Attendance trend" subtitle="Model-defined rate by month" data={monthlyData} loading={monthly.status === "loading"} error={targetError(monthly)} stale={monthly.status === "refresh-error"} source={monthlySource} spec={monthlyAttendance().vegaLiteSpec} />
                        <ChartPanel className="xl:col-span-5" title="Attendance composition" subtitle="Employee days by reported status" data={statusData} loading={statuses.status === "loading"} error={targetError(statuses)} stale={statuses.status === "refresh-error"} source={statusSource} spec={statusBreakdown().vegaLiteSpec} />
                        <ChartPanel className="xl:col-span-12" title="Weekday attendance heatmap" subtitle="Compare attendance rate across departments and weekdays · Select a cell to filter" data={weekdayData} loading={weekday.status === "loading"} error={targetError(weekday)} stale={weekday.status === "refresh-error"} source={weekdaySource} spec={weekdayAttendance().vegaLiteSpec} />
                    </div>
                </section>

                <section aria-label="Staffing and overtime analytics" hidden={activeView !== "staffing"} className="space-y-4">
                    <div><p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">Staffing & overtime</p><h2 className="mt-1 text-500 font-semibold text-emphasis-foreground">Coverage by operating group</h2><p className="mt-1 text-300 text-muted-foreground">Compare live attendance against the model’s staffing requirements. Select rows to filter other views.</p></div>
                    <div className="dashboard-grid rounded-2xl border border-border bg-card p-4 shadow-container-2">
                        {staffingData ? <DataGrid data={staffingData} theme={theme} selectableFields={staffingSource.selectableFields} selections={staffingSource.selections} onInteraction={staffingSource.onInteraction} /> : staffing.status === "loading" ? <GridLoading label="Loading staffing coverage" /> : <QueryNotice error={targetError(staffing)} stale={false} />}
                        {targetError(staffing) && staffingData && <QueryNotice error={targetError(staffing)} stale={staffing.status === "refresh-error"} />}
                    </div>
                    {staffingSource.error && <p role="alert" className="text-200 text-destructive">{staffingSource.error.message}</p>}
                </section>

                <section aria-label="HR exception review" hidden={activeView !== "review"} className="space-y-4">
                    <div><p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">HR exception review</p><h2 className="mt-1 text-500 font-semibold text-emphasis-foreground">Review operational signals</h2><p className="mt-1 text-300 text-muted-foreground">Department-level exceptions for human review. These indicators are not employee risk or disciplinary scores.</p></div>
                    <div className="dashboard-grid rounded-2xl border border-border bg-card p-4 shadow-container-2">
                        {exceptionData ? <DataGrid data={exceptionData} theme={theme} selectableFields={exceptionSource.selectableFields} selections={exceptionSource.selections} onInteraction={exceptionSource.onInteraction} /> : exceptionResults.status === "loading" ? <GridLoading label="Loading exception review" /> : <QueryNotice error={targetError(exceptionResults)} stale={false} />}
                        {targetError(exceptionResults) && exceptionData && <QueryNotice error={targetError(exceptionResults)} stale={exceptionResults.status === "refresh-error"} />}
                    </div>
                    {exceptionSource.error && <p role="alert" className="text-200 text-destructive">{exceptionSource.error.message}</p>}
                    <AttendanceActionTracker departments={departmentValues} months={monthValues} />
                </section>
            </div>
            </main>
        </div>
    );
}

export default function AttendanceDashboard() {
    const [manager] = useState(() => new InteractionManager(interactionConfiguration));

    return (
        <InteractionManagerProvider manager={manager}>
            <AttendanceDashboardPage />
        </InteractionManagerProvider>
    );
}

interface MetricCardProps {
    table: DataTable;
    field: string;
    title: string;
    palette: string;
}

const metricSparkSpec: VisualizationSpec = {
    $schema: "https://vega.github.io/schema/vega-lite/v6.json",
    mark: { type: "bar", cornerRadiusTopLeft: 3, cornerRadiusTopRight: 3 },
    encoding: {
        x: { field: "Month", type: "temporal", axis: null },
        y: { field: "Value", type: "quantitative", axis: null, scale: { zero: true } },
        tooltip: [
            { field: "Month", type: "temporal", title: "Month", format: "%B %Y" },
            { field: "Value", type: "quantitative", title: "Value" },
        ],
    },
};

function MetricCard({ table, field, title, palette }: MetricCardProps) {
    const { theme } = useThemeContext();
    const index = table.columns.findIndex(column => column.name === field);
    const monthIndex = table.columns.findIndex(column => column.name === "Month");
    if (index < 0 || monthIndex < 0) {
        throw new Error(`The monthly attendance summary is missing the required columns for "${field}".`);
    }

    const currentIndex = table.rows.length - 1;
    const rawValue = table.rows[currentIndex]?.[index];
    if (rawValue !== null && typeof rawValue !== "number") {
        throw new Error(`The attendance summary value "${field}" is not numeric.`);
    }
    const currentMonth = table.rows[currentIndex]?.[monthIndex];
    const previousValue = table.rows.length > 1 ? table.rows[currentIndex - 1][index] : undefined;
    const previousMonth = table.rows.length > 1 ? table.rows[currentIndex - 1][monthIndex] : undefined;
    const monthSubtext = typeof currentMonth === "string" ? `Latest month · ${formatMonthLabel(currentMonth)}` : "Latest visible month";
    const canCompare = typeof rawValue === "number" && typeof previousValue === "number" && typeof previousMonth === "string";
    const changeValue = canCompare ? rawValue - previousValue : undefined;
    const changeColor = resolveMetricChangeColor(field, changeValue);
    const trendData: DataTable = {
        columns: [
            { name: "Month", displayName: "Month" },
            { name: "Value", displayName: title, format: table.columns[index].format },
        ],
        rows: table.rows
            .map(row => [row[monthIndex], row[index]])
            .filter((row): row is [string, number] => typeof row[0] === "string" && typeof row[1] === "number"),
    };

    return (
        <KpiCard
            header={{ title, subtitle: monthSubtext }}
            theme={theme}
            containerRootClassName="h-52 transition-transform duration-200 hover:-translate-y-0.5 hover:shadow-container-4"
            containerClassName={`rounded-2xl border border-border/70 shadow-container-2 ${palette}`}
            callout={{
                metric: { value: rawValue, format: table.columns[index].format },
                ...(canCompare && changeValue !== undefined
                    ? { change: { value: changeValue, format: table.columns[index].format, color: changeColor, subtext: `vs. ${formatMonthLabel(previousMonth)}`, icon: changeValue > 0 ? "↑" : changeValue < 0 ? "↓" : "→" } }
                    : {}),
            }}
            chart={trendData.rows.length > 0 ? { data: trendData, spec: metricSparkSpec, theme } : undefined}
        />
    );
}

function resolveMetricChangeColor(field: string, change: number | undefined): string {
    if (change === undefined || change === 0 || field === "TotalEmployees") return "var(--color-brand-foreground)";
    const favorable = field === "AttendanceRate" ? change > 0 : change < 0;
    return favorable ? "var(--color-success)" : "var(--color-destructive)";
}

function formatMonthLabel(value: string): string {
    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? value : new Intl.DateTimeFormat("en", { month: "short", year: "numeric" }).format(date);
}

function FilterField({ label, icon, children }: { label: string; icon: ReactNode; children: ReactNode }) {
    return (
        <div className="min-w-0 space-y-2">
            <div className="flex items-center gap-2 text-200 font-semibold text-emphasis-foreground">
                <span className="text-brand-foreground">{icon}</span>{label}
            </div>
            {children}
        </div>
    );
}

function FilterLoading({ error, loading }: { error: Error | undefined; loading: boolean }) {
    if (error) return <p role="alert" className="rounded-xl border border-destructive/40 bg-destructive/10 p-3 text-200 text-destructive">Filter options could not load: {error.message}</p>;
    return <div className="h-12 animate-pulse rounded-xl border border-border bg-muted" role="status" aria-label={loading ? "Loading filter options" : "No filter options available"} />;
}

interface AttendanceMovement {
    change: number;
    firstMonth: string;
    lastMonth: string;
}

function getAttendanceMovement(data: DataTable | undefined): AttendanceMovement | undefined {
    if (!data || data.rows.length < 2) return undefined;
    const monthIndex = data.columns.findIndex(column => column.name === "Month");
    const rateIndex = data.columns.findIndex(column => column.name === "AttendanceRate");
    if (monthIndex < 0 || rateIndex < 0) return undefined;
    const points = data.rows
        .map(row => ({ month: row[monthIndex], rate: row[rateIndex] }))
        .filter((point): point is { month: string; rate: number } => typeof point.month === "string" && typeof point.rate === "number")
        .sort((a, b) => a.month.localeCompare(b.month));
    if (points.length < 2) return undefined;
    return {
        change: (points[points.length - 1].rate - points[0].rate) * 100,
        firstMonth: points[0].month,
        lastMonth: points[points.length - 1].month,
    };
}

function formatPeriod(months: readonly string[]): string {
    if (months.length === 0) return "Loading reporting period";
    const sortedMonths = [...months].sort();
    const format = (value: string) => new Intl.DateTimeFormat("en", { month: "short", year: "numeric" }).format(new Date(value));
    return sortedMonths.length === 1 ? format(sortedMonths[0]) : `${format(sortedMonths[0])} – ${format(sortedMonths[sortedMonths.length - 1])}`;
}

function InsightPanel({ movement, className }: { movement: AttendanceMovement | undefined; className: string }) {
    const improved = movement !== undefined && movement.change > 0;
    const declined = movement !== undefined && movement.change < 0;
    const monthLabel = (value: string) => new Intl.DateTimeFormat("en", { month: "long", year: "numeric" }).format(new Date(value));
    return (
        <aside className={`flex min-h-80 flex-col justify-between rounded-2xl border border-border bg-card p-6 shadow-container-2 ${className}`}>
            <div>
                <p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">Trend briefing</p>
                <h3 className="mt-2 text-500 font-semibold text-emphasis-foreground">Attendance movement</h3>
                <p className="mt-2 text-300 leading-6 text-muted-foreground">Change in the model-defined attendance rate between the first and last visible month.</p>
            </div>
            {movement
                ? <div className="mt-6">
                    <div className={`flex items-center gap-2 text-hero-800 font-semibold tracking-tight ${improved ? "text-success" : declined ? "text-destructive" : "text-emphasis-foreground"}`}>
                        {improved ? <ArrowUpRight aria-hidden="true" className="icon-size-400" /> : declined ? <ArrowDownRight aria-hidden="true" className="icon-size-400" /> : <Activity aria-hidden="true" className="icon-size-400" />}
                        {movement.change > 0 ? "+" : ""}{movement.change.toFixed(1)}<span className="text-400 font-medium">pp</span>
                    </div>
                    <p className="mt-2 text-300 text-muted-foreground">{monthLabel(movement.firstMonth)} to {monthLabel(movement.lastMonth)}</p>
                </div>
                : <p className="mt-6 rounded-xl bg-muted p-4 text-300 text-muted-foreground">Select at least two months to see the attendance movement.</p>}
            <div className="mt-6 border-t border-border pt-4 text-200 text-muted-foreground">Values recalculate from the connected semantic model as filters change.</div>
        </aside>
    );
}

interface ChartPanelProps {
    className: string;
    title: string;
    subtitle: string;
    data: DataTable | undefined;
    loading: boolean;
    error: Error | undefined;
    stale: boolean;
    source: ManagedInteractionSource;
    spec: VisualizationSpec;
}

function ChartPanel({
    className,
    title,
    subtitle,
    data,
    loading,
    error,
    stale,
    source,
    spec,
}: ChartPanelProps) {
    const { theme } = useThemeContext();

    return (
        <div className={`relative ${className}`}>
            {data && data.rows.length > 0
                ? (
                    <>
                        <VegaVisual
                            spec={spec}
                            data={data}
                            theme={theme}
                            header={{ title, subtitle }}
                            containerRootClassName="h-80"
                            containerClassName="rounded-2xl border border-border bg-card"
                            selections={source.selections}
                            selectableFields={source.selectableFields}
                            onInteraction={source.onInteraction}
                        />
                        {error && (
                            <div className="absolute inset-x-4 top-16 z-10">
                                <QueryNotice error={error} stale={stale} />
                            </div>
                        )}
                    </>
                )
                : loading
                    ? (
                        <div className="h-80 animate-pulse rounded-2xl border border-border bg-card p-5" role="status" aria-label={`Loading ${title}`}>
                            <div className="h-4 w-2/5 rounded bg-muted" />
                            <div className="mt-8 h-48 rounded-lg bg-muted" />
                        </div>
                    )
                    : data
                        ? (
                            <div className="flex h-80 flex-col justify-center rounded-2xl border border-border bg-card p-5">
                                <h3 className="text-400 font-semibold text-emphasis-foreground">{title}</h3>
                                {error && <QueryNotice error={error} stale={stale} />}
                                <EmptyPanel title="No data matches these selections." />
                            </div>
                        )
                        : (
                        <div className="flex h-80 flex-col justify-center rounded-2xl border border-border bg-card p-5">
                            <h3 className="text-400 font-semibold text-emphasis-foreground">{title}</h3>
                            <QueryNotice error={error} stale={false} />
                        </div>
                    )}
            {source.error && (
                <p className="mt-2 text-200 text-destructive" role="alert">
                    Selection could not be applied: {source.error.message}
                </p>
            )}
        </div>
    );
}

function QueryNotice({ error, stale }: { error: Error | undefined; stale: boolean }) {
    const throttled = isThrottlingError(error);
    return (
        <div className="rounded-lg border border-destructive/40 bg-destructive/10 p-3 text-200 text-foreground" role="alert">
            <p className="font-semibold">
                {stale ? "Showing stale results." : "This data could not be loaded."}
                {throttled ? " The semantic model throttled the update." : ""}
            </p>
            {error && <p className="mt-1 break-words text-muted-foreground">{error.message}</p>}
        </div>
    );
}

function MetricSkeleton() {
    return (
        <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 xl:grid-cols-5" role="status" aria-label="Loading attendance summary">
            {Array.from({ length: 5 }, (_, index) => (
                <div key={index} className="h-36 animate-pulse rounded-2xl border border-border bg-card p-5">
                    <div className="h-4 w-2/3 rounded bg-muted" />
                    <div className="mt-8 h-8 w-1/2 rounded bg-muted" />
                </div>
            ))}
        </div>
    );
}

function ViewButton({ active, onClick, icon, children }: { active: boolean; onClick: () => void; icon: ReactNode; children: ReactNode }) {
    return (
        <button type="button" aria-current={active ? "page" : undefined} onClick={onClick} className={`dashboard-nav-item flex min-h-11 w-full items-center gap-3 rounded-xl px-3 text-left text-300 font-medium transition-colors focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring ${active ? "dashboard-nav-active text-sidebar-accent" : "text-sidebar-foreground/80 hover:bg-sidebar-active hover:text-sidebar-foreground"}`}>
            {icon}{children}
        </button>
    );
}

function GridLoading({ label }: { label: string }) {
    return <div className="dashboard-grid flex items-center justify-center rounded-xl bg-card text-300 text-muted-foreground" role="status"><span className="mr-2 icon-size-200 animate-spin rounded-full border-2 border-border border-t-brand" />{label}</div>;
}

function EmptyPanel({ title }: { title: string }) {
    return (
        <p className="mt-3 text-300 text-muted-foreground" role="status">
            {title}
        </p>
    );
}

function targetData(result: QueryFactoryTargetState<DataTable>): DataTable | undefined {
    switch (result.status) {
        case "ready":
        case "refreshing":
        case "refresh-error":
            return result.data;
        case "loading":
        case "error":
            return undefined;
    }
}

function targetError(result: QueryFactoryTargetState<DataTable>): Error | undefined {
    switch (result.status) {
        case "error":
        case "refresh-error":
            return result.error;
        case "loading":
        case "refreshing":
        case "ready":
            return undefined;
    }
}
