import { useState } from "react";
import { InteractionManager } from "@microsoft/fabric-interaction-manager";
import type { InteractionConfiguration, ManagedInteractionSource } from "@microsoft/fabric-interaction-manager";
import { InteractionManagerProvider, useInteractionManager, useManagedInteractionSource } from "@microsoft/fabric-interaction-manager/react";
import { KpiCard, VegaVisual } from "@microsoft/fabric-visuals";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import { Moon, RotateCcw, Sun } from "lucide-react";
import type { DataTable } from "@microsoft/fabric-visuals-core";
import { useQueryFactoryTarget } from "@/hooks/use-query-factory-target";
import { useThemeContext } from "@/hooks/theme.context";
import type { QueryFactoryTargetState } from "@/hooks/use-query-factory-target";
import { isThrottlingError } from "@/lib/semantic-model-errors";
import { attendanceSummary, departmentAttendance, monthlyAttendance, statusBreakdown } from "@/queries/attendance";

const interactionConfiguration: InteractionConfiguration = {
    semanticModelId: "cf562952-de21-4c9f-b279-e31e523989e5",
    fields: {
        Month: { table: "Calendar", column: "Month", dataType: "date" },
        Department: { table: "Organization", column: "Department", dataType: "string" },
        Status: { table: "Attendance", column: "Status", dataType: "string" },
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
    },
};

function AttendanceDashboardPage() {
    const { isDark, toggleTheme } = useThemeContext();
    const manager = useInteractionManager();
    const monthlySource = useManagedInteractionSource("attendance-monthly");
    const departmentSource = useManagedInteractionSource("attendance-departments");
    const statusSource = useManagedInteractionSource("attendance-status");
    const summary = useQueryFactoryTarget("attendance-summary", attendanceSummary, {});
    const monthly = useQueryFactoryTarget("attendance-monthly", monthlyAttendance, {});
    const departments = useQueryFactoryTarget("attendance-departments", departmentAttendance, {});
    const statuses = useQueryFactoryTarget("attendance-status", statusBreakdown, {});

    const summaryData = targetData(summary);
    const monthlyData = targetData(monthly);
    const departmentData = targetData(departments);
    const statusData = targetData(statuses);

    return (
        <main className="min-h-full bg-background px-5 py-6 text-foreground sm:px-8">
            <div className="mx-auto max-w-7xl space-y-6">
                <header className="flex flex-col gap-5 border-b border-border pb-6 sm:flex-row sm:items-end sm:justify-between">
                    <div className="space-y-2">
                        <p className="text-200 font-semibold uppercase tracking-[0.16em] text-brand-foreground">
                            Workforce operations
                        </p>
                        <h1 className="font-page-title text-page-title text-emphasis-foreground">
                            Attendance overview
                        </h1>
                        <p className="font-page-subtitle text-page-subtitle text-muted-foreground">
                            May–October 2026 · Attendance, punctuality, and status
                        </p>
                    </div>
                    <div className="flex flex-wrap items-center gap-2">
                        <button
                            type="button"
                            onClick={() => manager.clearAll()}
                            className="inline-flex min-h-10 items-center gap-2 rounded-lg border border-border bg-card px-3 text-300 font-medium text-foreground transition-colors hover:bg-hover focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                        >
                            <RotateCcw aria-hidden="true" className="icon-size-200" />
                            Clear selections
                        </button>
                        <button
                            type="button"
                            onClick={toggleTheme}
                            aria-label={`Switch to ${isDark ? "light" : "dark"} theme`}
                            className="inline-flex min-h-10 items-center gap-2 rounded-lg border border-border bg-card px-3 text-300 font-medium text-foreground transition-colors hover:bg-hover focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"
                        >
                            {isDark
                                ? <Sun aria-hidden="true" className="icon-size-200" />
                                : <Moon aria-hidden="true" className="icon-size-200" />}
                            {isDark ? "Light theme" : "Dark theme"}
                        </button>
                    </div>
                </header>

                <section aria-label="Attendance summary" className="space-y-3">
                    <div className="flex flex-wrap items-baseline justify-between gap-2">
                        <h2 className="text-400 font-semibold text-emphasis-foreground">At a glance</h2>
                        <p className="text-200 text-muted-foreground">
                            Select a chart mark to filter the other visuals
                        </p>
                    </div>
                    {summaryData && summaryData.rows.length > 0
                        ? (
                            <>
                                {targetError(summary) && (
                                    <QueryNotice error={targetError(summary)} stale={summary.status === "refresh-error"} />
                                )}
                                <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 xl:grid-cols-5">
                                    <MetricCard table={summaryData} field="AttendanceRate" title="Attendance rate" />
                                    <MetricCard table={summaryData} field="TotalEmployees" title="Employees" />
                                    <MetricCard table={summaryData} field="UnplannedAbsenceDays" title="Unplanned absence days" />
                                    <MetricCard table={summaryData} field="LateMinutes" title="Late minutes" />
                                    <MetricCard table={summaryData} field="EstimatedAbsenceCostINR" title="Absence cost (INR)" />
                                </div>
                            </>
                        )
                        : summary.status === "loading"
                            ? <MetricSkeleton />
                            : summaryData
                            ? (
                                <div className="space-y-3">
                                    {targetError(summary) && <QueryNotice error={targetError(summary)} stale={summary.status === "refresh-error"} />}
                                    <EmptyPanel title="No summary data matches these selections." />
                                </div>
                            )
                            : <QueryNotice error={targetError(summary)} stale={false} />}
                </section>

                <section aria-label="Attendance analysis" className="grid grid-cols-1 gap-4 xl:grid-cols-12">
                    <ChartPanel
                        className="xl:col-span-7"
                        title="Monthly attendance rate"
                        subtitle="Model-defined rate by month"
                        data={monthlyData}
                        loading={monthly.status === "loading"}
                        error={targetError(monthly)}
                        stale={monthly.status === "refresh-error"}
                        source={monthlySource}
                        spec={monthlyAttendance().vegaLiteSpec}
                    />
                    <ChartPanel
                        className="xl:col-span-5"
                        title="Late minutes by department"
                        subtitle="Select a department to filter the report"
                        data={departmentData}
                        loading={departments.status === "loading"}
                        error={targetError(departments)}
                        stale={departments.status === "refresh-error"}
                        source={departmentSource}
                        spec={departmentAttendance().vegaLiteSpec}
                    />
                    <ChartPanel
                        className="xl:col-span-7"
                        title="Attendance days by status"
                        subtitle="Missing punches are available in the tooltip"
                        data={statusData}
                        loading={statuses.status === "loading"}
                        error={targetError(statuses)}
                        stale={statuses.status === "refresh-error"}
                        source={statusSource}
                        spec={statusBreakdown().vegaLiteSpec}
                    />
                    <aside className="flex min-h-64 flex-col justify-between rounded-2xl border border-border bg-card p-5 xl:col-span-5">
                        <div className="space-y-3">
                            <p className="text-200 font-semibold uppercase tracking-[0.12em] text-brand-foreground">
                                Explore the report
                            </p>
                            <h2 className="text-500 font-semibold text-emphasis-foreground">
                                Follow the pattern
                            </h2>
                            <p className="text-300 leading-6 text-muted-foreground">
                                Choose a month, department, or attendance status to recalculate every panel from the semantic model.
                                Selections combine; use Clear selections to return to the full period.
                            </p>
                        </div>
                        <p className="mt-6 border-t border-border pt-4 text-200 text-muted-foreground">
                            Attendance rate uses the model’s published measure. Other totals are grouped at their displayed reporting grain.
                        </p>
                    </aside>
                </section>
            </div>
        </main>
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
}

function MetricCard({ table, field, title }: MetricCardProps) {
    const { theme } = useThemeContext();
    const index = table.columns.findIndex(column => column.name === field);
    if (index < 0) {
        throw new Error(`The attendance summary result is missing the "${field}" column.`);
    }

    const rawValue = table.rows[0]?.[index];
    if (rawValue !== null && typeof rawValue !== "number") {
        throw new Error(`The attendance summary value "${field}" is not numeric.`);
    }

    return (
        <KpiCard
            header={{ title }}
            theme={theme}
            containerRootClassName="h-36"
            callout={{
                metric: {
                    value: rawValue,
                    format: table.columns[index].format,
                },
            }}
        />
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
