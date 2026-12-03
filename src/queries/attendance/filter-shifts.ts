import type { ColumnMetadataMap } from "@/lib/to-data-table";
import query from "./filter-shifts.dax?raw";

export const shiftFilter = {
    connection: "attendance-analytics",
    query,
    columnMetadata: {
        "Organization[Shift]": { name: "Shift", displayName: "Shift" },
    } satisfies ColumnMetadataMap,
};
