import { useCallback, useEffect, useState } from "react";
import type { FormEvent } from "react";
import { ArrowRight, Check, ClipboardCheck, LoaderCircle, Plus, RefreshCw } from "lucide-react";
import type { AttendanceAction } from "../../rayfin/data/AttendanceAction";
import { createAttendanceAction, getAttendanceActionPage, updateAttendanceActionStatus } from "@/services/attendance-actions.service";

type ActionStatus = AttendanceAction["status"];
type ActionCategory = AttendanceAction["category"];
type ActionRecord = Awaited<ReturnType<typeof getAttendanceActionPage>>["items"][number];

interface AttendanceActionTrackerProps {
    departments: readonly string[];
    months: readonly string[];
}

const categoryLabels: Record<ActionCategory, string> = {
    absence: "Absence trend",
    punctuality: "Punctuality",
    dataQuality: "Data quality",
    other: "Other follow-up",
};

const statusLabels: Record<ActionStatus, string> = {
    open: "Open",
    inProgress: "In progress",
    completed: "Completed",
};

export function AttendanceActionTracker({ departments, months }: AttendanceActionTrackerProps) {
    const [items, setItems] = useState<ActionRecord[]>([]);
    const [cursor, setCursor] = useState<string | undefined>();
    const [hasNextPage, setHasNextPage] = useState(false);
    const [isLoading, setIsLoading] = useState(true);
    const [isSaving, setIsSaving] = useState(false);
    const [error, setError] = useState<string>();
    const [saved, setSaved] = useState(false);
    const [title, setTitle] = useState("");
    const [department, setDepartment] = useState("");
    const [category, setCategory] = useState<ActionCategory>("absence");
    const [period, setPeriod] = useState("");
    const [ownerTeam, setOwnerTeam] = useState("");
    const [dueDate, setDueDate] = useState("");
    const [notes, setNotes] = useState("");

    const refresh = useCallback(async () => {
        setIsLoading(true);
        setError(undefined);
        try {
            const page = await getAttendanceActionPage();
            setItems(page.items);
            setCursor(page.endCursor);
            setHasNextPage(page.hasNextPage);
        } catch (cause) {
            setError(cause instanceof Error ? cause.message : "The action list could not be loaded.");
        } finally {
            setIsLoading(false);
        }
    }, []);

    useEffect(() => { void refresh(); }, [refresh]); // eslint-disable-line react-hooks/set-state-in-effect

    async function handleCreate(event: FormEvent<HTMLFormElement>) {
        event.preventDefault();
        setIsSaving(true);
        setError(undefined);
        setSaved(false);
        try {
            await createAttendanceAction({
                title: title.trim(),
                department,
                category,
                period: new Date(`${period}T00:00:00`),
                ownerTeam: ownerTeam.trim(),
                notes: notes.trim() || undefined,
                dueDate: dueDate ? new Date(`${dueDate}T00:00:00`) : undefined,
                status: "open",
                createdAt: new Date(),
                updatedAt: new Date(),
            });
            setTitle("");
            setOwnerTeam("");
            setDueDate("");
            setNotes("");
            setSaved(true);
            await refresh();
        } catch (cause) {
            setError(cause instanceof Error ? cause.message : "The follow-up could not be saved.");
        } finally {
            setIsSaving(false);
        }
    }

    async function changeStatus(item: ActionRecord, status: ActionStatus) {
        setError(undefined);
        try {
            await updateAttendanceActionStatus(item.id, status);
            setItems(current => current.map(row => row.id === item.id ? { ...row, status, updatedAt: new Date() } : row));
        } catch (cause) {
            setError(cause instanceof Error ? cause.message : "The action status could not be updated.");
        }
    }

    async function loadMore() {
        if (!cursor) return;
        setIsLoading(true);
        setError(undefined);
        try {
            const page = await getAttendanceActionPage(cursor);
            setItems(current => [...current, ...page.items]);
            setCursor(page.endCursor);
            setHasNextPage(page.hasNextPage);
        } catch (cause) {
            setError(cause instanceof Error ? cause.message : "More actions could not be loaded.");
        } finally {
            setIsLoading(false);
        }
    }

    const activeCount = items.filter(item => item.status !== "completed").length;

    return (
        <section aria-labelledby="action-tracker-title" className="space-y-4">
            <div className="flex flex-wrap items-end justify-between gap-2">
                <div>
                    <p className="text-200 font-semibold uppercase tracking-[0.14em] text-brand-foreground">Close the loop</p>
                    <h2 id="action-tracker-title" className="mt-1 text-500 font-semibold text-emphasis-foreground">Attendance follow-ups</h2>
                </div>
                <div className="inline-flex items-center gap-2 rounded-full border border-border bg-card px-3 py-2 text-200 font-medium text-muted-foreground">
                    <ClipboardCheck aria-hidden="true" className="icon-size-200 text-brand-foreground" /> {activeCount} active {activeCount === 1 ? "action" : "actions"}
                </div>
            </div>

            <div className="grid grid-cols-1 gap-4 xl:grid-cols-5">
                <form onSubmit={handleCreate} className="space-y-4 rounded-2xl border border-border bg-card p-5 shadow-container-2 xl:col-span-2">
                    <div className="flex items-center gap-2">
                        <span className="flex icon-size-400 items-center justify-center rounded-xl bg-accent text-brand-foreground"><Plus aria-hidden="true" className="icon-size-200" /></span>
                        <div><h3 className="text-400 font-semibold text-emphasis-foreground">Create a follow-up</h3><p className="text-200 text-muted-foreground">Keep the action linked to a real reporting slice.</p></div>
                    </div>
                    <label className="block space-y-1 text-200 font-medium text-emphasis-foreground">Action title
                        <input required maxLength={120} value={title} onChange={event => setTitle(event.target.value)} placeholder="e.g. Review recurring late arrivals" className="mt-1 min-h-11 w-full rounded-xl border border-border bg-background px-3 text-300 text-foreground placeholder:text-muted-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring" />
                    </label>
                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                        <label className="space-y-1 text-200 font-medium text-emphasis-foreground">Department
                            <select required value={department} onChange={event => setDepartment(event.target.value)} className="mt-1 min-h-11 w-full rounded-xl border border-border bg-background px-3 text-300 text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring">
                                <option value="">Choose department</option>{departments.map(value => <option key={value} value={value}>{value}</option>)}
                            </select>
                        </label>
                        <label className="space-y-1 text-200 font-medium text-emphasis-foreground">Reporting month
                            <select required value={period} onChange={event => setPeriod(event.target.value)} className="mt-1 min-h-11 w-full rounded-xl border border-border bg-background px-3 text-300 text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring">
                                <option value="">Choose month</option>{months.map(value => <option key={value} value={value.slice(0, 10)}>{formatMonth(value)}</option>)}
                            </select>
                        </label>
                    </div>
                    <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
                        <label className="space-y-1 text-200 font-medium text-emphasis-foreground">Follow-up type
                            <select value={category} onChange={event => setCategory(event.target.value as ActionCategory)} className="mt-1 min-h-11 w-full rounded-xl border border-border bg-background px-3 text-300 text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring">
                                {Object.entries(categoryLabels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
                            </select>
                        </label>
                        <label className="space-y-1 text-200 font-medium text-emphasis-foreground">Owner team
                            <input required maxLength={100} value={ownerTeam} onChange={event => setOwnerTeam(event.target.value)} placeholder="e.g. HR Operations" className="mt-1 min-h-11 w-full rounded-xl border border-border bg-background px-3 text-300 text-foreground placeholder:text-muted-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring" />
                        </label>
                    </div>
                    <label className="block space-y-1 text-200 font-medium text-emphasis-foreground">Due date <span className="font-normal text-muted-foreground">(optional)</span>
                        <input type="date" value={dueDate} onChange={event => setDueDate(event.target.value)} className="mt-1 min-h-11 w-full rounded-xl border border-border bg-background px-3 text-300 text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring" />
                    </label>
                    <label className="block space-y-1 text-200 font-medium text-emphasis-foreground">Notes <span className="font-normal text-muted-foreground">(avoid employee names or sensitive details)</span>
                        <textarea maxLength={800} rows={3} value={notes} onChange={event => setNotes(event.target.value)} placeholder="Add context or the next step" className="mt-1 w-full resize-y rounded-xl border border-border bg-background px-3 py-2 text-300 text-foreground placeholder:text-muted-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring" />
                    </label>
                    {error && <p role="alert" className="rounded-xl border border-destructive/40 bg-destructive/10 p-3 text-200 text-destructive">{error}</p>}
                    {saved && <p role="status" className="inline-flex items-center gap-2 text-200 font-medium text-success"><Check aria-hidden="true" className="icon-size-200" /> Action saved to the follow-up database.</p>}
                    <button type="submit" disabled={isSaving || departments.length === 0 || months.length === 0} className="inline-flex min-h-11 w-full items-center justify-center gap-2 rounded-xl bg-brand px-4 text-300 font-semibold text-on-brand shadow-container-2 transition-opacity hover:opacity-90 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring disabled:cursor-not-allowed disabled:opacity-60">
                        {isSaving ? <LoaderCircle aria-hidden="true" className="icon-size-200 animate-spin" /> : <Plus aria-hidden="true" className="icon-size-200" />}
                        {isSaving ? "Saving action…" : "Save follow-up"}
                    </button>
                </form>

                <div className="space-y-3 rounded-2xl border border-border bg-card p-5 shadow-container-2 xl:col-span-3">
                    <div className="flex items-center justify-between gap-3">
                        <div><h3 className="text-400 font-semibold text-emphasis-foreground">Action queue</h3><p className="text-200 text-muted-foreground">Shared with authenticated users of this Fabric app.</p></div>
                        <button type="button" onClick={() => void refresh()} aria-label="Refresh action queue" className="inline-flex icon-size-400 items-center justify-center rounded-xl border border-border text-muted-foreground transition-colors hover:bg-hover hover:text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring"><RefreshCw aria-hidden="true" className="icon-size-200" /></button>
                    </div>
                    {isLoading && items.length === 0
                        ? <div className="flex min-h-64 items-center justify-center text-300 text-muted-foreground" role="status"><LoaderCircle aria-hidden="true" className="mr-2 icon-size-200 animate-spin" /> Loading saved actions…</div>
                        : items.length === 0
                            ? <div className="flex min-h-64 flex-col items-center justify-center rounded-xl border border-dashed border-border bg-background p-6 text-center"><ClipboardCheck aria-hidden="true" className="icon-size-600 text-muted-foreground" /><p className="mt-3 text-300 font-medium text-emphasis-foreground">No follow-ups yet</p><p className="mt-1 max-w-sm text-200 text-muted-foreground">Create an action from a real department and reporting month to start the shared queue.</p></div>
                            : <div className="space-y-3">{items.map(item => <ActionCard key={item.id} item={item} onStatusChange={changeStatus} />)}</div>}
                    {error && items.length > 0 && <p role="alert" className="rounded-xl border border-destructive/40 bg-destructive/10 p-3 text-200 text-destructive">{error}</p>}
                    {hasNextPage && <button type="button" onClick={() => void loadMore()} disabled={isLoading} className="inline-flex min-h-10 w-full items-center justify-center gap-2 rounded-xl border border-border text-300 font-medium text-foreground transition-colors hover:bg-hover disabled:opacity-60">{isLoading ? "Loading…" : <>Load more <ArrowRight aria-hidden="true" className="icon-size-200" /></>}</button>}
                </div>
            </div>
        </section>
    );
}

function ActionCard({ item, onStatusChange }: { item: ActionRecord; onStatusChange: (item: ActionRecord, status: ActionStatus) => Promise<void> }) {
    const period = formatMonth(String(item.period));
    return (
        <article className="rounded-xl border border-border bg-background p-4 transition-colors hover:border-brand/40">
            <div className="flex flex-wrap items-start justify-between gap-3">
                <div className="min-w-0 flex-1">
                    <div className="flex flex-wrap items-center gap-2">
                        <span className="rounded-full bg-accent px-2.5 py-1 text-100 font-semibold text-brand-foreground">{categoryLabels[item.category]}</span>
                        <span className="text-100 text-muted-foreground">{item.department} · {period}</span>
                    </div>
                    <h4 className="mt-2 text-300 font-semibold text-emphasis-foreground">{item.title}</h4>
                    {item.notes && <p className="mt-1 whitespace-pre-wrap text-200 leading-5 text-muted-foreground">{item.notes}</p>}
                    <p className="mt-2 text-100 text-muted-foreground">Owner team: {item.ownerTeam}{item.dueDate ? ` · Due ${formatDate(String(item.dueDate))}` : ""}</p>
                </div>
                <label className="sr-only" htmlFor={`status-${item.id}`}>Update status for {item.title}</label>
                <select id={`status-${item.id}`} value={item.status} onChange={event => void onStatusChange(item, event.target.value as ActionStatus)} className="min-h-9 rounded-lg border border-border bg-card px-2 text-200 font-medium text-foreground focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-ring">
                    {Object.entries(statusLabels).map(([value, label]) => <option key={value} value={value}>{label}</option>)}
                </select>
            </div>
        </article>
    );
}

function formatMonth(value: string): string {
    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? value : new Intl.DateTimeFormat("en", { month: "long", year: "numeric" }).format(date);
}

function formatDate(value: string): string {
    const date = new Date(value);
    return Number.isNaN(date.getTime()) ? value : new Intl.DateTimeFormat("en", { dateStyle: "medium" }).format(date);
}
