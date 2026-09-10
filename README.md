# Rayfin Green Energy Sustainability Report App

Fabric App (preview) implementation for the Computacenter Rayfin + Microsoft Fabric sustainability demo.

## Purpose

The app demonstrates how a Rayfin-backed Fabric App can present a customer-ready Sustainability & Green Energy Emissions Report, using Microsoft Fabric as the governed data foundation and Rayfin/Fabric Apps for authenticated app hosting, generated APIs, commentary write-back, and static report UX.

## Demo workflow

1. Open the Fabric App item: `Rayfin Green Energy Sustainability Report App`.
2. Review the KPI scorecard for Northwind Manufacturing Group FY2025.
3. Open the Rayfin document preview.
4. Edit AI-generated commentary in the write-back panel.
5. Publish the updated commentary to PDF.
6. Position current-state PDF output separately from future-state portal/embedded reporting.

## Fabric binding

The deployed app belongs to workspace `CC Rayfin Sustainability Demo` and is configured in `rayfin/rayfin.yml`.

The app uses Rayfin data models in `rayfin/data/report.ts` for:

- `CustomerProfile`
- `ReportMetric`
- `ReportCommentary`

The app frontend currently ships with the seeded Northwind demo dataset so it can run as a reliable customer demo even if live backend data seeding is still being configured.

## Version control and safe build workflow

This folder is intended to be committed as source only. Do not commit generated dependencies, local credentials, deployment metadata, or build output.

Ignored by design:

- `node_modules/`
- `dist/`
- `.env*`
- `rayfin/.env*`
- `rayfin/.deployments.json`
- `rayfin/.lockfile.json`
- `rayfin/.temp/`

Recommended workflow for GitHub Copilot / Rayfin development:

1. Clone or copy this repository to a non-synced development path, for example `C:\Dev\cc-rayfin-sustainability-demo\rayfin-fabric-app`.
2. Run `npm install`.
3. Run `npm run build`.
4. Sign in with `npx rayfin login`.
5. Deploy with `npx rayfin up --workspace-id 5bd3739d-fb59-433e-9a1a-b2ff99327412`.

Keep secrets in Azure, Rayfin/Fabric configuration, or secure environment settings. Do not store credentials in this repository.
