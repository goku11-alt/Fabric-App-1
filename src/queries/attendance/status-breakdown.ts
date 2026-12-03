import type { ManagedQueryFactoryParams } from "@microsoft/fabric-interaction-manager";
import type { VisualizationSpec } from "@microsoft/fabric-visuals";
import type { ColumnMetadataMap } from "@/lib/to-data-table";
import { insertInteractionFilters } from "@/lib/query-factory";
import baseQuery from "./status-breakdown.dax?raw";

const connection = "attendance-analytics";

const vegaLiteSpec: VisualizationSpec = {
    $schema: "https://vega.github.io/schema/vega-lite/v6.json",
    encoding: {
        color: {
            field: "Status",
            type: "nominal",
            scale: { range: ["var(--color-data-1)", "var(--color-data-2)", "var(--color-data-3)", "var(--color-data-4)", "var(--color-data-5)", "var(--color-data-6)", "var(--color-data-7)", "var(--color-data-8)", "var(--color-data-9)", "var(--color-data-10)"] },
            legend: null,
        },
        x: {
            field: "EmployeeDays",
            type: "quantitative",
            axis: { title: "Employee days" },
        },
        y: {
            field: "Status",
            type: "nominal",
            sort: { field: "EmployeeDays", order: "descending" },
            axis: { title: null },
        },
        tooltip: [
            { field: "Status", type: "nominal", title: "Attendance status" },
            { field: "EmployeeDays", type: "quantitative", title: "Employee days" },
            { field: "MissingPunches", type: "quantitative", title: "Missing punches" },
        ],
    },
    layer: [
        { mark: { type: "bar", cornerRadiusEnd: 3 } },
        {
            mark: { type: "text", style: "labelHorizontal" },
            encoding: { text: { field: "EmployeeDays", type: "quantitative" } },
        },
    ],
};

export const columnMetadata: ColumnMetadataMap = {
    "Attendance[Status]": { name: "Status", displayName: "Attendance status" },
    "[Employee Days]": { name: "EmployeeDays", displayName: "Employee days", format: "#,0" },
    "[Missing Punches]": { name: "MissingPunches", displayName: "Missing punches", format: "#,0" },
};

export function statusBreakdown(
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
