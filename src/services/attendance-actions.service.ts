import { getRayfinClient } from "@/lib/rayfin-client";
import type { AttendanceAction } from "../../rayfin/data/AttendanceAction";

const fields = ["id", "title", "department", "category", "period", "ownerTeam", "notes", "status", "dueDate", "createdAt", "updatedAt"] as const;

export type AttendanceActionInput = Pick<AttendanceAction, "title" | "department" | "category" | "period" | "ownerTeam" | "status" | "createdAt" | "updatedAt"> & Pick<AttendanceAction, "notes" | "dueDate">;

export async function getAttendanceActionPage(after?: string) {
    const query = getRayfinClient().data.AttendanceAction
        .select(fields)
        .orderBy({ updatedAt: "desc" })
        .first(25);
    return after ? query.after(after).executePaginated() : query.executePaginated();
}

export function createAttendanceAction(input: AttendanceActionInput) {
    return getRayfinClient().data.AttendanceAction.create(input);
}

export function updateAttendanceActionStatus(id: string, status: AttendanceAction["status"]) {
    return getRayfinClient().data.AttendanceAction.update({ id }, { status, updatedAt: new Date() });
}
