import type { ColumnMetadataMap } from "@/lib/to-data-table";
import query from "./filter-months.dax?raw";

export const monthFilter = {
    connection: "attendance-analytics",
    query,
    columnMetadata: {
        "Calendar[Month]": { name: "Month", displayName: "Month", format: "yyyy-mm-dd" },
    } satisfies ColumnMetadataMap,
};
