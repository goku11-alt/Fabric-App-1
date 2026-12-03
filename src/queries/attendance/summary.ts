import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./summary.dax?raw";

const connection = "attendance-analytics";

export const columnMetadata: ColumnMetadataMap = {
    "Calendar[Month]": { name: "Month", displayName: "Month" },
    "[Attendance Rate]": { name: "AttendanceRate", displayName: "Attendance rate", format: "0.0%" },
    "[Total Employees]": { name: "TotalEmployees", displayName: "Employees", format: "#,0" },
    "[Unplanned Absence Days]": { name: "UnplannedAbsenceDays", displayName: "Unplanned absence days", format: "#,0" },
    "[Late Minutes]": { name: "LateMinutes", displayName: "Late minutes", format: "#,0" },
    "[Estimated Absence Cost INR]": { name: "EstimatedAbsenceCostINR", displayName: "Estimated absence cost (INR)", format: "#,0" },
};

export function attendanceSummary(
    { interactionFilters = [] }: ManagedQueryFactoryParams = {},
) {
    return {
        connection,
        query: insertInteractionFilters(baseQuery, interactionFilters, "/*__FILTER_ARGUMENTS__*/", "beforeMeasures"),
        columnMetadata,
    };
}
