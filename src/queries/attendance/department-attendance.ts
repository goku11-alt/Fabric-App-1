import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./department-attendance.dax?raw";

const connection = "attendance-analytics";

const vegaLiteSpec: VisualizationSpec = {
    $schema: "https://vega.github.io/schema/vega-lite/v6.json",
    encoding: {
        x: {
            field: "LateMinutes",
            type: "quantitative",
            axis: { title: "Late minutes" },
        },
        y: {
            field: "Department",
            type: "nominal",
            sort: { field: "LateMinutes", order: "descending" },
            axis: { title: null },
        },
        tooltip: [
            { field: "Department", type: "nominal", title: "Department" },
            { field: "LateMinutes", type: "quantitative", title: "Late minutes" },
            { field: "AttendanceRate", type: "quantitative", title: "Attendance rate", format: ".1%" },
            { field: "UnplannedAbsenceDays", type: "quantitative", title: "Unplanned absence days" },
        ],
    },
    layer: [
        { mark: { type: "bar", cornerRadiusEnd: 3, color: "var(--color-data-3)" } },
        {
            mark: { type: "text", style: "labelHorizontal" },
            encoding: { text: { field: "LateMinutes", type: "quantitative" } },
        },
    ],
};

export const columnMetadata: ColumnMetadataMap = {
    "Organization[Department]": { name: "Department", displayName: "Department" },
    "[Attendance Rate]": { name: "AttendanceRate", displayName: "Attendance rate", format: "0.0%" },
    "[Present Employee Days]": { name: "PresentEmployeeDays", displayName: "Present employee days", format: "#,0" },
    "[Late Minutes]": { name: "LateMinutes", displayName: "Late minutes", format: "#,0" },
    "[Unplanned Absence Days]": { name: "UnplannedAbsenceDays", displayName: "Unplanned absence days", format: "#,0" },
};

export function departmentAttendance(
    { interactionFilters = [] }: ManagedQueryFactoryParams = {},
): {
    connection: string;
    query: string;
    columnMetadata: ColumnMetadataMap;
    vegaLiteSpec: VisualizationSpec;
} {
    return {
        connection,
        query: insertInteractionFilters(baseQuery, interactionFilters, "/*__FILTER_ARGUMENTS__*/", "beforeMeasures"),
        columnMetadata,
        vegaLiteSpec,
    };
}
