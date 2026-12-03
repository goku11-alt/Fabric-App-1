import type { ColumnMetadataMap } from "@/lib/to-data-table";
import query from "./filter-departments.dax?raw";

export const departmentFilter = {
    connection: "attendance-analytics",
    query,
    columnMetadata: {
        "Organization[Department]": { name: "Department", displayName: "Department" },
    } satisfies ColumnMetadataMap,
};
