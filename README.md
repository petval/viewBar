# sc-im-viewbar

SharePoint Framework (**SPFx 1.24.2**, **Heft**, **React 18.3.1**, **Fluent UI v9**, **PnPjs v4**) Application Customizer that adds a fast, host-themed view bar with lazy-loaded item counts (`0`–`99` and `100+`) to SharePoint Online lists and document libraries.

## Phase 1 Capabilities

- **Instant View Rendering**: Detects eligible list/library views synchronously from `Constants` and renders public view pills immediately below the Command Bar row and above the List Title / native View Switcher row.
- **Hidden Views for Privileged Users**: Excludes personal and internal SharePoint plumbing views while exposing non-system `Hidden` views (marked with a dashed border and `EyeOffRegular` icon) to Site Collection Admins and configured `privilegedGroups`.
- **Subfolder Preservation**: Preserves the active Document Library subfolder (`?id=...`) when clicking non-recursive views (`Scope` other than `Recursive` / `RecursiveAll`).
- **Two-Row Wrapped Layout + Vertical Scroll**: Wraps pills naturally across up to 2 rows and scrolls vertically when a list has more views.
- **Lazy ID-Only Item Counts**: Fetches up to 100 items per view (`<ViewFields><FieldRef Name="ID"/></ViewFields>`, `<RowLimit Paged="TRUE">100</RowLimit>`) with `<OrderBy>` / `<GroupBy>` stripped from `<Query>`, throttled to 4 parallel requests with `AbortController` cancellation on navigation.
- **Localization**: Ships `en-US` ([en-us.js](./src/extensions/viewBar/loc/en-us.js)) and `de-CH` ([de-ch.js](./src/extensions/viewBar/loc/de-ch.js)).

## Configuration (`Constants.ts` & Customizer Properties)

Edit static targeting rules directly in [`src/extensions/viewBar/constants/Constants.ts`](./src/extensions/viewBar/constants/Constants.ts) for zero-latency evaluation without extra REST calls:

- `ALLOWED_LIST_URL_PREFIXES`: defaults to `['sc']` (case-insensitive internal list/library URL segment prefix).
- `INCLUDED_LIST_NAMES` / `EXCLUDED_LIST_NAMES`: explicit per-list overrides (`EXCLUDED_LIST_NAMES` takes precedence).
- `PRIVILEGED_SP_GROUPS`: SharePoint group titles or login names permitted to see `Hidden` views alongside Site Collection Admins.

Optional runtime properties (`IViewBarApplicationCustomizerProperties`) can also be passed via custom action properties or [`config/serve.json`](./config/serve.json) (`"allowAllLists": true` is enabled in `serve.json` for local testing).

## Build, Test & Debug

- **Prerequisites**: Node.js 26 LTS (`>=22.14.0 <23.0.0 || >=24.0.0 <25.0.0 || >=26.0.0 <27.0.0`)
- **Local debugging**: Update `pageUrl` in [`config/serve.json`](./config/serve.json) to a real SharePoint list/library URL, trust the dev cert if needed (`npm exec -- heft trust-dev-cert`), and run:
  ```powershell
  npm start
  ```
- **Production build, Jest tests & `.sppkg` packaging**:
  ```powershell
  npm run build
  ```
  Outputs `sharepoint/solution/sc-im-viewbar.sppkg`.

## Agent Customizations

- [`.agents/skills.json`](./.agents/skills.json) registers workspace skills located in [`skills/`](./skills/).
- [`skills/spfx/SKILL.md`](./skills/spfx/SKILL.md) provides SPFx scaffolding, Heft build, Fluent UI v9, PnPjs, and Copilot UX component workflows.
- [`AGENTS.md`](./AGENTS.md) defines repository-level agent rules and conventions.
