# Change Log

This document records source-controlled changes for the Computacenter Rayfin/Fabric sustainability demo app.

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
