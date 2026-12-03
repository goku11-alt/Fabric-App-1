import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./exception-review.dax?raw";

const connection = "attendance-analytics";
export const columnMetadata: ColumnMetadataMap = {
    "Organization[Department]": { name: "Department", displayName: "Department" },
    "[Late Arrivals]": { name: "LateArrivals", displayName: "Late arrivals", format: "#,0" },
    "[Late Minutes]": { name: "LateMinutes", displayName: "Late minutes", format: "#,0" },
    "[Missing Punches]": { name: "MissingPunches", displayName: "Missing punches", format: "#,0" },
    "[Unplanned Absence Days]": { name: "UnplannedAbsenceDays", displayName: "Unplanned absence days", format: "#,0" },
};

export function exceptionReview({ interactionFilters = [] }: ManagedQueryFactoryParams = {}) {
    return { connection, query: insertInteractionFilters(baseQuery, interactionFilters, "/*__FILTER_ARGUMENTS__*/", "beforeMeasures"), columnMetadata };
}
