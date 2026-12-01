# Agent Guidelines (`viewBar`)

## Workspace Skills

This repository includes SharePoint Framework (SPFx) guidance in `skills/spfx/` (registered via `.agents/skills.json`):

- **Always consult `skills/spfx/SKILL.md`** and only the relevant reference file(s) under `skills/spfx/references/` (`setup.md`, `create.md`, `upgrade.md`, `react-design.md`, `pnpjs.md`, `copilot.md`) before scaffolding, upgrading, styling, or writing data-access code.

## Baseline Conventions

- **SPFx & Runtime Target**: Default to **SPFx 1.24.2** (scaffolded baseline for `sc-im-viewbar`), **Node.js 26 LTS** (preserving compatible Node `22.14+` / `24.x` pins when present), **Heft** toolchain (`npm run build` / `npm start`), and **React / React DOM 18.3.1** for React components.
- **UI & Styling**: Use **Fluent UI v9** (`@fluentui/react-components` and `@fluentui/react-icons`) with host theme adaptation and `makeStyles` tokens wherever compatible.
- **Data Access**: Prefer **PnPjs** for standard SharePoint / Microsoft Graph operations (`skills/spfx/references/pnpjs.md`), and use brokered `spHttpClient` / `msGraphClientFactory` clients for Copilot UX components (`skills/spfx/references/copilot.md`).
- **Scaffolding Safety**: Always run `yo @microsoft/sharepoint` non-interactively with explicit flags. Because this repository root already contains `.agents/`, `skills/`, `AGENTS.md`, `.gitignore`, and `README.md`, preserve these files if scaffolding at the repository root (e.g., scaffold in a clean temporary directory and merge/move generated files without overwriting `AGENTS.md`, `.agents/`, or `skills/`).
- **Dependency Installs**: Run `npm install --no-fund --no-audit` synchronously with a timeout of at least 3 minutes, and verify exact `1.24.2` SPFx package resolution in `package.json` and `package-lock.json`.
