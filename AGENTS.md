# AGENTS.md

**English** | [简体中文](docs/AGENTS.zh-CN.md)

## Project

**SheetLens** — a local-first Excel viewer (Tauri 2 + React 19 + Tailwind).

- Opening a workbook shows what Excel actually renders (cells, merges, borders, fills, fonts, print areas, and shapes and pictures floating above the cells).
- Rendering is done by a purpose-built grid renderer rather than an off-the-shelf spreadsheet library; the layout is read straight from the workbook XML.
- Supports `xlsx`, `xlsm`, `xls`, `xlsb`, `ods`; the older formats have no zip structure, so they fall back to plain default styles.

## Commands

```bash
pnpm install
pnpm dev                 # Vite dev server, hot reload
pnpm build               # tsc + vite build
pnpm tauri dev           # Tauri dev (hot reload)
pnpm tauri:dev           # Tauri dev under the dev identifier — runs beside an open SheetLens
pnpm tauri build --no-bundle  # portable exe, written to src-tauri/target/release
```

## Formatting and checks

```bash
pnpm fmt         # prettier + cargo fmt, both written back
pnpm lint        # eslint
pnpm lint:fix    # eslint --fix
pnpm fmt:check   # all three: prettier, cargo fmt, eslint (what CI runs)
```

- Frontend formatting: prettier, rules in `.prettierrc.json` (100 columns, double quotes, semicolons, trailing commas).
- Rust formatting: rustfmt, rules in `src-tauri/rustfmt.toml` (`max_width = 120`).
- Checks: eslint, rules in `eslint.config.js`. Enabled: `rules-of-hooks`, `exhaustive-deps`, `no-misused-promises`, `no-floating-promises`, `no-unsafe-*`; disabled: the React Compiler group (`refs`, `set-state-in-effect`, `immutability`, etc.) — this canvas grid is built on refs and imperative drawing, and that group describes a coding style this app does not follow.
- `release.yml` runs these before compiling, and does not package if they fail.

## Tests

```bash
cd src-tauri && cargo test
```

## Stack

- Tauri 2 (Rust, backend)
- React 19 + Tailwind (frontend)
- pnpm 11.7.0, Node >= 22
- TypeScript strict mode

## Layout

- `src/App.tsx` — the window shell, arranging tabs, toolbar, ribbon and panels; the frontend entry point is `src/main.tsx`
- `src/components/` — UI parts, in five groups by assembler: `grid/` (the grid itself and its overlays, assembled by CanvasGrid), `app/` (window shell), `sidebar/` (left sidebar), `dialogs/` (dialogs), `shared/` (cross-cutting small parts); `ui/` holds the shadcn primitives
- `src/hooks/` — state and interaction, in two groups by assembler: `grid/` (the interaction hooks CanvasGrid was split into, plus `gridShared`) and `app/` (window level: workbooks, panels, undo, shortcuts); neither group depends on the other
- `src/lib/` — React-free logic, in five layers by dependency direction: `data/` (backend bridge and file access) → `core/` (geometry and coordinates) → `model/` (worksheet and session model) → `render/` (drawing) → `ui/` (small UI utilities); only upper layers may import lower ones
- `src/locales/` — the three interface locales (en / zh-CN / ja)
- `src-tauri/src/` — the Rust backend: `excel/` reads values, `layout/`, `cond/` and `drawing/` read the XML directly, `numfmt/` and `formula/` handle rendering and formulas, and `lib.rs` + `commands.rs`/`state.rs`/`windows.rs` register commands and windows

For a directory-by-directory, file-by-file map see [`docs/architecture.md`](docs/architecture.md); building, testing and Excel-fidelity checks are in [`DEVELOPMENT.md`](DEVELOPMENT.md); releasing is in [`RELEASING.md`](RELEASING.md).

## Conventions

- Keep to the existing project conventions.
- File names follow their directory: PascalCase everywhere under `components/` (shadcn files under `components/ui/` stay kebab-case); `useXxx.ts` under `hooks/` (shared types in `gridShared.ts`); camelCase under `lib/`.
- Keep changes few and focused.
- Add no new dependency unless necessary.
- Interface strings are added to all three locales at once, with the same keys (`src/locales/en.json`, `zh-CN.json`, `ja.json`); the interface has a language switch that follows the system by default and remembers the choice.
- The context menu order is fixed and all menus share it (modeled on Windows Explorer); a new item slots in by category, and categories the menu does not have are skipped:
  1. Open / Open in new window / Reload / Open with — the item's own actions
  2. Expand / Collapse — fold or unfold a tree list; folders get the whole block, files get "Collapse this folder", which folds the folder they sit in
  3. Copy — the submenu is fixed to "file name → absolute path → relative path"; folders have no file name
  4. Open file location / Open in Explorer — tells you where it is
  5. Pin / Rename — organizational
  6. Delete / Close — destructive actions, always last, preceded by a separator

## Standards comparison

The checklist lives in `dev-harness/ooxml-inventory.md`, along two axes: fields (the standard's definition, what the files use, what the code does not read) and drawing (how Excel draws it). It records the local corpus against the standard documents and contains real document information, so by convention it is not checked in (`dev-harness/` is gitignored) and a fresh clone does not have it.

- Before a new field lands, write down which existing features share the same piece of XML or the same area of the picture, and build a fixture for the combination (e.g. `<row hidden>` × `autoFilter`).
- Excel itself is the reference: COM readings, `CopyPicture`, and PDFs exported with `ExportAsFixedFormat`. `dump_web_fixture` only covers the parsing layer; a frontend drawing change has to be measured on a real document's page.
- Every bug a user reports must be written back into the checklist: which entry should have covered it, why it did not, and what the checklist now says. Changing the code without the checklist is not done.
