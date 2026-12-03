import type { ColumnMetadataMap } from "@/lib/to-data-table";
import query from "./filter-locations.dax?raw";

export const locationFilter = {
    connection: "attendance-analytics",
    query,
    columnMetadata: {
        "Organization[Location]": { name: "Location", displayName: "Location" },
    } satisfies ColumnMetadataMap,
};
