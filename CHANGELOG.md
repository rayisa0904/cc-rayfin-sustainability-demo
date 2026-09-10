# Change Log

This document records source-controlled changes for the Computacenter Rayfin/Fabric sustainability demo app.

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
