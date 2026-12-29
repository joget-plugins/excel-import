# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A single Joget DX 8 form-element plugin ("Excel Import"): drop an `.xlsx`/`.xls`/`.csv` into a
form, validate/preview it client-side, and on submit persist **each row as its own record** in a
target form/table. `README.md` is the authoritative functional reference (features, config tabs,
validation rules, storage model) — read it before changing behavior.

## Build

```bash
mvn clean install        # → target/excel-import-1.6.0.jar (OSGi bundle)
```

- Java 8 (`source`/`target` 1.8). `wflow-core` 8.0-SNAPSHOT is `provided` and pulled from the
  Joget Archiva repos — the build needs network access to them.
- **Tests are skipped** (`skipTests=true` in the POM). The tests are `ReferenceMatchTest`
  (reference matching) and `ToolRowsTest` (rows given to the post-processing tool); neither needs a
  Joget runtime; other verification is manual: build the JAR, upload via Joget **Settings → Manage Plugins**, exercise it in the Form
  Builder.

## Architecture

Three Java classes in `org.joget.plugin.melkart` plus front-end assets under
`src/main/resources/resources/`. The split exists because in Joget a form `Element` and a
`FormBinder` are **sibling types** — one class cannot be both.

- **`ExcelImport`** (element, ~1000 lines) — holds **all** configuration, renders the widget,
  builds the client config JSON (`buildClientConfig`), exposes parsed rows via `formatData()`
  (filtered to the valid rows in skip-invalid mode via `computeInvalidRowIndexes`), and mirrors
  the browser validation server-side in `selfValidate()`. Also contains the shared
  coercion logic (`coerce`/`coerceNumber`/`coerceDate`/`coerceBoolean`) that must stay
  behaviorally identical to the JS in `excel-import-lib.js`.
- **`ExcelImportBinder`** (real `FormBinder`) — `store()`/`load()` persist and reload the child
  rows. Holds **no config of its own**; reads everything from the host element.
- **`Activator`** — registers **only** `ExcelImport`. The binder is intentionally *not*
  registered so it never appears as a selectable binder in the form builder; the element hands
  it out via `getStoreBinder()`/`getLoadBinder()`.

Front-end (loaded by `templates/ExcelImport.ftl`, which lazy-loads libs once per page):
`resources/js/excel-import-lib.js` (parse/validate/preview/commit), `xlsx.full.min.js` (bundled
SheetJS — parsing is 100% client-side), plus the `excel-import*.css`/`excel-import-columns.js`
column-grid assets. Parsed rows round-trip to the server as a JSON array in a hidden `<input>`.

## Non-obvious invariants (get these wrong and it breaks silently)

- **Two-sided validation must match.** The same checks (required headers, required cells,
  per-column value rules — allowed values / min-max range / regex pattern, composite unique key)
  run in `excel-import-lib.js` and again in `ExcelImport.selfValidate()`. Coercion runs *before*
  validation on both sides, and the per-column value rules only fire on non-empty cells. The
  per-cell logic (`validateValue` in JS ↔ `ExcelImport.validateCell`) and its number/date parsing
  must stay behaviorally identical — note the regex uses partial-match semantics (`RegExp.test`
  ↔ `Matcher.find()`). Change one side → change the other, or the browser and server disagree.
- **Skip-invalid mode is also two-sided.** When `skipInvalidRows` is on, per-row failures stop
  blocking: the browser reports the rejected rows (and offers an `.xlsx` report), while the server
  drops them in `formatData()`. The skip set is computed identically on both sides — the per-row
  reason loops in `excel-import-lib.js` `process()` ↔ `ExcelImport.computeInvalidRowIndexes()` —
  so keep them in lock-step too. In-file duplicates keep the **first** occurrence (skip later
  ones); existing-duplicate detection is **server-only** (needs a table query) so it never appears
  in the browser report. `selfValidate()` in skip mode still hard-blocks structural errors (bad
  JSON, missing header column) and a `required` import that yields zero valid rows.
- **Ignored rows are browser-only.** `process()` drops rows matching `ignoreIfEmpty`/`ignoreRule`
  before validation and commit, so the server never sees them and its row indexes match the preview
  numbering. It runs only for a freshly dropped file (`file` set), never on restored rows: filtering
  stored records on edit would delete them on the next save.
- **Validation script is server-only.** `getScriptResult()` runs the BeanShell `validationScript`
  once per submission (cached on the `FormData` + value), feeds `selfValidate()`,
  `computeInvalidRowIndexes()` and, on a reload, `buildClientConfig()` → `scriptErrors`, which
  `process()` in the JS merges into the preview. DX 8's `executeScript` returns `null` on an
  exception, so `null` is treated as a failure (fail closed).
- **Reference columns are server-only.** `resolveReferences()` runs inside `getScriptResult()`
  (same per-submission cache), adds unknown/ambiguous row errors to the `ScriptResult`, and fills
  `ScriptResult.resolved`; `formatData()` and `findExistingDuplicates()` swap the cell for the
  resolved id via `resolvedCell()`. The JS treats `reference` as plain text.
  `resolved` is keyed by **row index**, not cell text: with `refExtraMatch` the same label can
  resolve to different ids. Extra columns that are references are resolved first (recursively).
  `directory` columns go through the same path (`isReference()` is true for both);
  `lookupReferences()` dispatches them to `lookupDirectory()` (`DirectoryManager`).
- **Auto-increment ID columns** (`autoId`) are exempt from the header check on both sides
  (`optionalHeaders` in the client config) and have required/unique forced off in `getColumns()`.
  `formatData()` calls `nextId()` per stored row; a counter failure clears the whole row set.
- **Secondary table split (1:1)** is server-only and opt-in: active only when `secondaryFormDefId` +
  `secondaryForeignKey` are set (`getSecondaryFieldIds()` is empty otherwise, so all old paths are
  unchanged). `formatData()` still emits every field; `ExcelImportBinder.store()` moves the
  `secondary` columns into a child row with `FK = main row id`. Main-row deletes cascade via
  `deleteSecondaryRows()`; `loadExistingAsJson()` merges them back. A unique key on a secondary
  column disables the DB duplicate check / unique-key replace (HQL can only query one table).
- **Binder instance caching.** Joget keys the `formatData()` row set by the exact binder
  instance returned from `getStoreBinder()`, then looks it up again to call `store()`. The
  element must return a **cached** binder instance, not a fresh one each call.
- **Post-processing tool** (`postProcessor`) runs from `ExcelImportBinder.store()` after both tables
  are stored, so before the host record is saved. `executePostProcessor()` mirrors Joget's
  `FormUtil.executePostFormSubmissionProccessor` and adds `rows` / `secondaryRows`.
  They are `ToolRow` copies on purpose: Joget's `HashVariableSupportedMapImpl` evaluates hash
  variables in any `FormRowSet` property, looping over `stringPropertyNames()` and writing back into
  the row. `ToolRow` hides cells containing `#` from that loop, so uploaded text is never evaluated.
- **Host-record suppression** relies on Joget running store binders depth-first with the root
  form's own binder **last**. `ExcelImportBinder` clears the root binder's row set before it
  runs so the default `WorkflowFormBinder` writes nothing. See `suppressHostRecordStore()`.
- **Parent value resolution order** (`resolveParentValue`): hidden-field carrier captured at
  render time → configured value with hash variables → current submission primary key. The
  carrier exists because request-param hash vars (e.g. `#requestParam.referent_id#`) are gone by
  submit time.
- **Duplicate render guard**: the form builder re-renders and *appends* markup on every
  property apply; the bootstrap script removes prior renders of the same element ID.

## Config & i18n

- Form-builder properties live in `src/main/resources/properties/ExcelImport.json`; every label
  and message resolves through `AppPluginUtil.getMessage(...)` against
  `src/main/resources/messages/ExcelImport.properties` (English defaults, mirrored in `ExcelImport_en.properties` so an English UI never falls back to the JVM default locale). French ships as the
  locale-suffixed bundle `ExcelImport_fr.properties`; add another language the same way.
- Every user-facing message (`msgRequired`, `msgDuplicate`, …) is overridable per element
  instance and falls back to the bundle. When adding a message, wire all three: JSON property,
  bundle key, and the `customMsg(...)` lookup.

## Commit convention

When committing, set **only the user's git author** — do **not** add a `Co-Authored-By: Claude`
trailer.
