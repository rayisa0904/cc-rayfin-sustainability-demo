# AGENTS.md

This repository contains the source for the Computacenter Rayfin/Fabric sustainability demo app.

Use the Rayfin public documentation and this project's installed package versions when making Rayfin changes. Keep the repository source-only: do not commit generated dependencies, build output, local environment files, or Rayfin deployment metadata.

Recommended development flow:

1. Work from a non-synced build folder such as `C:\Dev\cc-rayfin-sustainability-demo\rayfin-fabric-app`.
2. Run `npm install` and `npm run build` there.
3. Use `npx rayfin login` and `npx rayfin up` from the non-synced folder for deployment.
4. Copy source changes back to this repository, not generated files.
