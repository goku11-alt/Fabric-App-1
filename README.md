# Pharmacy Sales & Inventory Dashboard

A responsive pharmacy operations dashboard built as a Microsoft Fabric app with React, TypeScript, Vite, and Vega-Lite visuals.

The interface follows a soft mint and teal visual system with compact KPI spark bars, sales mix, weekday sales, and recent transaction views. It includes product, category, order, sales, customer, payment, report, and scenario-settings screens.

## Scenario preview data

The dashboard currently uses generated scenario data, not a live pharmacy system. The generated dataset contains 2,995 synthetic sales rows across three operating conditions:

- **Steady demand** — normal demand and replenishment.
- **Demand surge** — higher transaction volume and increased stock pressure.
- **Supplier delay** — lower replenishment and more medicines at reorder levels.

The data is for demonstrating the dashboard and its filters. It is not real sales, inventory, supplier, or customer data.

Regenerate the dataset with:

```sh
node scripts/generate-pharmacy-scenarios.mjs
```

The generator writes `src/data/pharmacy-scenarios.json`.

## Local development

Install the project dependencies and start Vite:

```sh
pnpm install
pnpm dev
```

Build and lint:

```sh
pnpm build
pnpm lint
```

## Fabric deployment

The project is configured for Rayfin and Microsoft Fabric. Sign in to the appropriate Fabric tenant, review `rayfin/rayfin.yml` for the target workspace and app settings, then deploy with the Rayfin CLI:

```sh
npx rayfin up --workspace-uri "https://app.fabric.microsoft.com/groups/<workspace-id>/list"
```

Keep local environment files and secrets out of source control. The generated pharmacy preview data does not write to a live pharmacy database.
