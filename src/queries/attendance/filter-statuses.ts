import type { ColumnMetadataMap } from "@/lib/to-data-table";
import query from "./filter-statuses.dax?raw";

export const statusFilter = {
    connection: "attendance-analytics",
    query,
    columnMetadata: {
        "Attendance[Status]": { name: "Status", displayName: "Status" },
    } satisfies ColumnMetadataMap,
};
