# Change Log

This document records source-controlled changes for the Computacenter Rayfin/Fabric sustainability demo app.

## 2026-09-21 - Distinct PDF packages and AI Module cleanup

### What changed

- Changed PDF generation so each export format uses a distinct curated section package rather than exporting the same full page.
- Export now renders one selected panel per PDF page to avoid cutting images or panels across page boundaries.
- Country Report now restores the cover page, then combines Executive Narrative + Key Indicators on one page, and Regional Map + Performance Insights on one page using live section captures so charts and maps render correctly.
- Removed the unused All / Charts tab strip from the AI Module panel.

## 2026-09-21 - Export PDF format selector

### What changed

- Replaced the Commentary Write-back panel with an Export PDF action in the top header and hero actions.
- Added an export modal with Board pack, Regulatory annex, Country report, and Current view package options.
- Kept demo PDF generation as a browser download using the currently filtered page content.

## 2026-09-21 - Editable executive narrative

### What changed

- Changed the top header link from Report to Executive narrative and linked it directly to the Executive Narrative panel.
- Added Amend narrative and Save narrative controls below the Executive Narrative cards.
- Made both narrative cards editable in Amend mode, including the main commentary and board decision text.
- Preserved read-mode highlights for key percentages, tCO2e values, and ahead/behind status after narrative edits are saved.

## 2026-09-21 - Data lineage and assurance panel

### What changed

- Added a Data Lineage & Assurance panel below the AI Module.
- Visualised the Fabric/Rayfin flow from ESG source systems, OneLake ingest, Lakehouse transformation, semantic model/Data Agent, and Rayfin + Copilot experience.
- Added assurance callouts for Scope 1/2 readiness, Scope 3 estimation, and commentary/source-control change history.

## 2026-09-21 - Sticky filters and heading alignment

### What changed

- Made the filter strip stick directly below the pinned top header while scrolling so country, scope, period, and reset controls remain available.
- Made the pinned filter surface opaque and layered above page content so KPI cards do not show through while scrolling.
- Aligned Executive Narrative and KPI Movement headings to the standard panel pattern: blue eyebrow, primary heading, and descriptive third line.

## 2026-09-21 - KPI scenario explorer

### What changed

- Added Scope 3 by Category and Scenario Explorer cards below the KPI movement table.
- Added interactive scenario sliders for renewable electricity, fleet electrification, supplier engagement, and device lifecycle extension.
- Made Projected tCO2e, vs current year, and vs 2021 baseline target metrics recalculate live as scenario sliders move.

## 2026-09-21 - KPI movement over time

### What changed

- Removed the Rayfin document preview block.
- Added a KPI Movement over Time section below Performance Insights with expandable indicator rows, year-by-year charts, target status, data quality, commentary, and YoY tables.
- Added Expand all and Collapse all controls for the KPI movement rows.
- Added IT Assets Reused / Recycled to the consolidated `SustainabilityTrend_FY2021_FY2025.csv` dataset and OneLake file.

## 2026-09-21 - Narrative panel and filter reset

### What changed

- Moved the Executive Narrative title and description inside the narrative panel to match the rest of the page structure.
- Added a right-aligned Reset button to the filter strip that restores all countries, all scopes, and the 2021-2025 period.

## 2026-09-21 - Filter-driven executive narrative

### What changed

- Moved Executive Narrative directly below Key Indicators.
- Reworked the narrative into a reference-style two-card layout with headline commentary, inline status badges, and numbered board decisions.
- Made the narrative recalculate emissions, reduction, annual glide-path status, country movement, intensity, and outlook from selected country, scope, and period filters.

## 2026-09-21 - Multi-country visual filtering

### What changed

- Changed Country filtering from single-select to multi-select so users can view one, two, or all countries together.
- Aggregated KPI cards, trend charts, scope mix, map markers, regional summary, and country scorecard based on the selected countries.
- Passed the selected country context through to Rayfin Agent prompts and AI Module chart generation.

## 2026-09-21 - Multi-scope key indicator filtering

### What changed

- Changed Scope filtering from single-select to multi-select so users can view Scope 1, 2, 3, or any combination.
- Made Key Indicators swap cards based on the selected scope count: all scopes show Scope 1-3 cards; one scope adds Water and Waste; two scopes add Water and omit Waste.
- Added Water Withdrawal and Waste Diverted from Landfill metrics to the consolidated `SustainabilityTrend_FY2021_FY2025.csv` Lakehouse source file.

## 2026-09-21 - Expanded Scope 1-3 key indicators

### What changed

- Expanded Key Indicators to eight ESG cards: Total Emissions, Scope 1 direct, Scope 2 electricity, Scope 3 value chain, carbon intensity, renewable electricity, energy consumption, and fleet electrification.
- Added mini trend lines, protocol labels, period deltas, source footnotes, and favourable/adverse state styling for the expanded indicator cards.
- Consolidated the supporting metrics into `SustainabilityTrend_FY2021_FY2025.csv` so Scope 1-3 and KPI values share one Lakehouse source file.

## 2026-09-11 - Interactive filters and section ordering

### What changed

- Kept the hero section colour stable across light and dark themes.
- Increased the main app canvas width for a broader dashboard layout.
- Replaced the static period label with draggable FY2021-FY2025 range controls.
- Made Performance Insights respond to selected country, scope, and period filters.
- Moved Key Indicators above the Regional Emissions Map and added Executive Narrative below Rayfin document preview.

## 2026-09-11 - Reference-style UI and theme control

### What changed

- Added a topbar `Theme` control for light/dark mode switching.
- Restored the Computacenter logo in the topbar alongside the Rayfin ESG Insights · Microsoft Fabric text lockup.
- Added a reference-style sticky filter strip for country, scope, period, and basis.
- Added richer animated analytics cards: emissions trend, FY2025 scope mix donut, renewable/score trend, Scope 3 category bars, focus areas, and country scorecard table.
- Added extended FY2021–FY2025 and Scope 3 category demo CSV/SQL assets for Lakehouse materialisation.

## 2026-09-11 - Route structured Data Agent output to AI Module

### What changed

- Updated Rayfin Agent so Data Agent responses that need tables or charts create AI Module artifacts instead of rendering long raw markdown in the chat drawer.
- Added AI Module tables and insight panels alongside generated charts.
- Added SecureBank-style confirmation copy when a dynamic artifact is created.
- Added a specific FY2024 vs FY2025 emissions-change artifact with scope table, reduction chart, and executive insights.

## 2026-09-11 - Direct Fabric MCP chat attempt

### What changed

- Added direct browser MCP support using the Fabric Data Agent MCP URL from `mcp.json`.
- Added MSAL browser authentication for `https://api.fabric.microsoft.com/.default` so the Fabric App can attach a Fabric bearer token to MCP calls.
- Made direct MCP the primary Rayfin Agent chat path using the JSON-RPC `initialize`, `tools/list`, and `tools/call` flow, with the Azure MCP proxy kept as fallback.
- Confirmed the Fabric Data Agent MCP endpoint allows CORS from the Fabric app origin.

## 2026-09-11 - Fabric Data Agent MCP proxy

### What changed

- Added `data-agent-proxy`, a small Node.js backend that follows the Azure-Samples `agentic-app-with-fabric` pattern: Fabric app chat calls a backend, and the backend invokes the Fabric Data Agent MCP server.
- Connected the Rayfin Agent chat to `https://cc-fabric-agent-proxy-65cec569.azurewebsites.net/api/data-agent/ask`.
- Deployed the proxy to Azure App Service with managed identity and granted it Viewer access to the Fabric workspace.
- Aligned the Data Agent published definition with its draft configuration so the MCP endpoint returns real `SustainabilityReportDataAgent` answers.
- Kept the Fabric/Rayfin app as the user-facing experience; the proxy is only secure MCP invocation plumbing.

### Validation

- Confirmed the proxy health endpoint returns the configured Fabric MCP URL.
- Confirmed the proxy calls `DataAgent_SustainabilityReportDataAgent` and returns grounded sustainability answers.

## 2026-09-11 - AI Module generated charts

### What changed

- Added an `AI Module` tab/section to mirror the SecureBank generative dashboard pattern.
- Updated Rayfin Agent so chart, graph, breakdown, or visualisation requests create dynamic chart widgets in the AI Module.
- Added generated-widget cards with live status, refresh, open, and delete actions.
- Added chat callouts that tell users when a dynamic widget has been created and link them to the AI Module.
- Persisted generated AI Module widgets in browser local storage for the demo session.

## 2026-09-10 - Rayfin Agent chat panel

### What changed

- Verified that the Fabric workspace contains the published `SustainabilityReportDataAgent` item.
- Rebuilt the drawer as a chat-style Rayfin Agent panel with status, context chips, source chips, suggestions, message bubbles, and a send button.
- Added a configurable `VITE_FABRIC_DATA_AGENT_ENDPOINT` hook so the in-app chat can call a browser-safe Fabric Data Agent bridge when that endpoint is available.
- Kept the seeded ESG semantic-model response logic as the fallback so the customer demo remains usable if the Fabric Data Agent invocation endpoint is unavailable.

### Integration note

- Fabric returned the Data Agent item metadata through the public REST API, but the tested public `/query`, `/chat`, `/execute`, and `/ai/execute` routes were not available for this Data Agent item.
- The Fabric portal could not be traced from this browser session because the available browser accounts could not complete portal sign-in for this tenant.

## 2026-09-10 - SaaS visual refresh and original app redeploy

### What changed

- Updated the Rayfin/Fabric app styling to a more React SaaS-style dashboard experience inspired by the provided HTML reference.
- Added subtle Computacenter-aligned blue gradient treatments to the top navigation bar and hero section.
- Standardised cards, panels, map markers, report preview, commentary panels, inputs, tabs, and buttons to 5px rounded corners.
- Added playful hover effects to cards, panels, region filters, map markers, buttons, tabs, and the report preview surface.
- Added chart bar load animation with a subtle left-to-right ease-in reveal.
- Added constant slow pulse animation to the floating CC Agent trigger orb.
- Preserved the light Computacenter-branded palette and existing demo flow, data model, commentary write-back UX, PDF export, and Azure Maps integration.

### Deployment

- Built and deployed from the non-synced working folder: `C:\Dev\cc-rayfin-sustainability-demo\rayfin-fabric-app`.
- Updated the original Rayfin/Fabric App deployment rather than switching users to a newly created app.
- Active demo URL: `https://brave-coral-177aed1d36-centralus.webapp.fabricapps.net`.

### Version-control notes

- Only source files should be committed.
- Do not commit `node_modules/`, `dist/`, `.env*`, `rayfin/.env*`, `rayfin/.deployments.json`, `rayfin/.lockfile.json`, or `rayfin/.temp/`.
- Rayfin deployment metadata should remain local to the non-synced build folder.
