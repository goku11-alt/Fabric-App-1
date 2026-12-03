import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./staffing-coverage.dax?raw";

const connection = "attendance-analytics";
export const columnMetadata: ColumnMetadataMap = {
    "Organization[Department]": { name: "Department", displayName: "Department" },
    "Organization[Location]": { name: "Location", displayName: "Location" },
    "Organization[Shift]": { name: "Shift", displayName: "Shift" },
    "[Required Employee Days]": { name: "RequiredEmployeeDays", displayName: "Required employee days", format: "#,0" },
    "[Present Employee Days]": { name: "PresentEmployeeDays", displayName: "Present employee days", format: "#,0" },
    "[Coverage Rate]": { name: "CoverageRate", displayName: "Coverage rate", format: "0.0%" },
    "[Overtime Hours]": { name: "OvertimeHours", displayName: "Overtime hours", format: "#,0.0" },
    "[Estimated Overtime Cost INR]": { name: "EstimatedOvertimeCostINR", displayName: "Estimated overtime cost (INR)", format: "#,0" },
};

export function staffingCoverage({ interactionFilters = [] }: ManagedQueryFactoryParams = {}) {
    return { connection, query: insertInteractionFilters(baseQuery, interactionFilters, "/*__FILTER_ARGUMENTS__*/", "beforeMeasures"), columnMetadata };
}
