import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./monthly-attendance.dax?raw";

const connection = "attendance-analytics";

const vegaLiteSpec: VisualizationSpec = {
    $schema: "https://vega.github.io/schema/vega-lite/v6.json",
    encoding: {
        x: {
            field: "Month",
            type: "temporal",
            axis: { title: null, format: "%b" },
        },
        y: {
            field: "AttendanceRate",
            type: "quantitative",
            scale: { domain: [0, 1] },
            axis: { title: null, format: ".0%" },
        },
        tooltip: [
            { field: "Month", type: "temporal", title: "Month", format: "%B %Y" },
            { field: "AttendanceRate", type: "quantitative", title: "Attendance rate", format: ".1%" },
        ],
    },
    layer: [
        { mark: { type: "line", color: "var(--color-data-1)", strokeWidth: 3 } },
        { mark: { type: "point", color: "var(--color-data-2)", filled: true, size: 70 } },
    ],
};

export const columnMetadata: ColumnMetadataMap = {
    "Calendar[Month]": { name: "Month", displayName: "Month" },
    "[Attendance Rate]": { name: "AttendanceRate", displayName: "Attendance rate", format: "0.0%" },
};

export function monthlyAttendance(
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
