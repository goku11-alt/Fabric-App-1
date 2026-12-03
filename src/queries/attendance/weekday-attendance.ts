import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./weekday-attendance.dax?raw";

const connection = "attendance-analytics";
const vegaLiteSpec: VisualizationSpec = {
    $schema: "https://vega.github.io/schema/vega-lite/v6.json",
    encoding: {
        x: { field: "Weekday", type: "ordinal", sort: ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"], axis: { title: null, labelAngle: 0 } },
        y: { field: "Department", type: "nominal", axis: { title: null } },
        color: { condition: { test: "datum.AttendanceRate < datum.AttendanceTarget", value: "var(--color-heatmap-below)" }, value: "var(--color-heatmap-target)" },
        tooltip: [
            { field: "Department", type: "nominal", title: "Department" },
            { field: "Weekday", type: "ordinal", title: "Weekday" },
            { field: "AttendanceRate", type: "quantitative", title: "Attendance rate", format: ".1%" },
            { field: "AttendanceTarget", type: "quantitative", title: "Model attendance target", format: ".1%" },
            { field: "PresentEmployeeDays", type: "quantitative", title: "Present employee days" },
        ],
    },
    layer: [
        { mark: { type: "rect", cornerRadius: 4 } },
        {
            mark: { type: "text", fontSize: 11, fontWeight: 600, color: "var(--color-emphasis-foreground)" },
            encoding: { text: { field: "AttendanceRate", type: "quantitative", format: ".1%" } },
        },
    ],
};

export const columnMetadata: ColumnMetadataMap = {
    "Calendar[Weekday]": { name: "Weekday", displayName: "Weekday" },
    "Organization[Department]": { name: "Department", displayName: "Department" },
    "[Attendance Rate]": { name: "AttendanceRate", displayName: "Attendance rate", format: "0.0%" },
    "[Attendance Target]": { name: "AttendanceTarget", displayName: "Model attendance target", format: "0.0%" },
    "[Present Employee Days]": { name: "PresentEmployeeDays", displayName: "Present employee days", format: "#,0" },
};

export function weekdayAttendance({ interactionFilters = [] }: ManagedQueryFactoryParams = {}) {
    return { connection, query: insertInteractionFilters(baseQuery, interactionFilters, "/*__FILTER_ARGUMENTS__*/", "beforeMeasures"), columnMetadata, vegaLiteSpec };
}
