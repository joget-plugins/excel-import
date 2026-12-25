# Excel Import — Joget Form Element Plugin

A self-contained **Excel import** form element for [Joget](https://www.joget.org/) (DX 8).
Drop an `.xlsx` / `.xls` / `.csv` file into a form, preview and validate it in the browser, and on
submit persist **every row as its own record** in a configurable target form or table — each
row optionally linked to the host submission by a foreign-key column.

Parsing happens entirely client-side with a bundled copy of [SheetJS](https://sheetjs.com/)
(`xlsx.full.min.js`), so no file is uploaded to the server for parsing. The validated rows
are round-tripped through a hidden field as a JSON array and re-validated server-side before
anything is written.

---

## Table of contents

- [Features](#features)
- [How it works](#how-it-works)
- [Architecture](#architecture)
- [Requirements](#requirements)
- [Build](#build)
- [Install](#install)
- [Usage](#usage)
- [Configuration reference](#configuration-reference)
  - [1. Configuration](#1-configuration)
  - [2. Data storage](#2-data-storage)
  - [3. Display options](#3-display-options)
  - [4. Error messages](#4-error-messages)
- [Storage model](#storage-model)
- [Validation](#validation)
  - [Validation script](#validation-script)
- [Internationalisation](#internationalisation)
- [Project structure](#project-structure)
- [Developer notes](#developer-notes)

---

## Features

- **Client-side parsing** — `.xlsx` / `.xls` / `.csv` read in the browser with bundled SheetJS
  (the delimiter is auto-detected for CSV); nothing is uploaded just to be parsed.
- **Drag-and-drop widget** — drop zone, file bar, inline error panel and a live preview table,
  all rendered by the plugin (no external CSS/JS dependencies).
- **Header → field mapping** — map each Excel column header to a target field ID via a grid.
- **Per-column controls** — mark a column *required*, part of a *unique key*, or *hidden from
  the preview*; leave the field ID blank to show a column in the preview without storing it.
- **Per-column validation rules** — beyond required/unique, optionally enforce a *regex pattern*,
  a *min / max* range (for number or date columns), and an *allowed-values* list (enum). Checked
  in the same two-sided (browser + server) path, on non-empty cells, after coercion.
- **Type coercion & cleansing** — per column, normalize the value to *number* (`"1,234.50"` →
  `1234.5`), *date* (Excel serial or common date string → a chosen format, `yyyy-MM-dd` by
  default), or *boolean* (`oui`/`no`/`1`/`0`… → `true`/`false`), and supply a *default value* for
  empty cells. Applied consistently in the preview and server-side before validation and storage.
- **Two-sided validation** — required headers, required cells, and composite duplicate keys are
  checked in the browser (with a detailed per-row breakdown) **and** re-checked server-side,
  which blocks the submission.
- **Existing-duplicate check** — optionally reject rows whose unique key already exists in the
  target table.
- **Skip-invalid mode** — instead of all-or-nothing, optionally import only the valid rows and skip
  the invalid ones (empty required cells, failed value rules, in-file duplicates and existing
  duplicates). Only structural errors (an unreadable file or a missing mapped column) still block.
  The rejected rows are shown as a non-blocking warning and, when enabled, can be exported as a
  downloadable `.xlsx` report (original columns plus a *Reason* column).
- **Ignore incomplete rows** — silently leave out rows where any (or all) of the flagged columns are
  empty; they are shown greyed out in the preview, or hidden.
- **Flexible storage target** — store into the current form, a different form, or a raw table.
- **Parent linking** — write a foreign-key value (supports hash variables) into each row so the
  imported rows belong to the host submission.
- **Replace strategies** — on re-submit, replace previous rows *by parent column* or *by unique
  key(s)* (upsert).
- **Large-file friendly** — a spinner covers reading/parsing/validation, and the preview table is
  rendered incrementally (chunked across animation frames) behind a progress bar, so importing
  thousands of rows never freezes the browser. The validation summary and errors appear as soon as
  the checks finish, while the table streams in.
- **Edit-friendly** — on edit, the preview is rebuilt from the stored child records; an unchanged
  re-submit is a no-op.
- **Optional host-record suppression** — use a form purely as an import trigger without storing
  its own parent record.
- **Fully localisable** — all labels and messages come from a resource bundle, and every
  user-facing message is overridable per element instance.

---

## How it works

```
┌──────────────────────────── Browser ────────────────────────────┐
│  1. User drops an .xlsx / .xls / .csv into the drop zone         │
│  2. SheetJS parses it → array of row objects (keyed by header)   │
│  3. excel-import-lib.js validates: headers, required cells,      │
│     duplicate keys → renders the preview + summary               │
│  4. Valid rows are written to a hidden <input> as a JSON array   │
└──────────────────────────────┬───────────────────────────────────┘
                               │ form submit (JSON round-trips)
┌──────────────────────────────▼───────────────────────────────────┐
│                             Server                                │
│  5. ExcelImport.selfValidate() re-runs the same checks and       │
│     blocks the submit on any error                                │
│  6. ExcelImport.formatData() turns the JSON into a FormRowSet     │
│     (one FormRow per Excel row, keyed by target field ID)         │
│  7. ExcelImportBinder.store() writes each row to the target       │
│     form/table, stamping the parent FK and applying the           │
│     replace strategy                                              │
└───────────────────────────────────────────────────────────────────┘
```

On **edit**, `ExcelImportBinder.load()` reads the child rows back and the element rebuilds the
hidden-field JSON so the preview is restored and an unchanged re-submit re-stores identical data.

---

## Architecture

The plugin is deliberately split into two classes because in Joget a form `Element` and a
`FormBinder` are **sibling types** — a single class cannot be both.

| Class | Role |
|-------|------|
| `ExcelImport` | The form **element**. Renders the widget, builds the client config, exposes the parsed rows via `formatData()`, mirrors the front-end validation in `selfValidate()`, and holds **all** configuration. |
| `ExcelImportBinder` | The **store/load binder** (a real `FormBinder`). Supplied by the element through `getStoreBinder()` / `getLoadBinder()`. Persists and reloads the child rows. Carries no configuration of its own — it reads everything from the host element. |
| `Activator` | OSGi bundle activator. Registers **only** `ExcelImport`; the binder is instantiated directly by the element, so it never appears as a selectable binder in the form builder. |

Front-end assets:

| File | Role |
|------|------|
| `templates/ExcelImport.ftl` | Server-side FreeMarker template: widget markup, hidden fields, and the bootstrap script that lazy-loads the libraries once per page. |
| `resources/js/excel-import-lib.js` | The import logic: parsing, validation, preview, and committing rows to the hidden field. |
| `resources/js/xlsx.full.min.js` | Bundled SheetJS parser. |
| `resources/css/excel-import.css` | Widget styling. |

---

## Requirements

- **Joget DX 8** (`wflow-core` `8.0-SNAPSHOT`, provided at runtime).
- **Java 8** (source/target `1.8`).
- **Maven 3** with access to the Joget Archiva repositories (for `wflow-core`).

---

## Build

```bash
mvn clean install
```

The output is an OSGi bundle JAR under `target/`:

```
target/excel-import-1.6.0.jar
```

> Tests are skipped by the build configuration (`skipTests=true`).

---

## Install

1. In Joget, open **Settings → Manage Plugins**.
2. Upload `target/excel-import-1.6.0.jar`.
3. The **Excel Import** element now appears in the Form Builder palette under the
   **Custom** category (spreadsheet icon).

To uninstall, remove the bundle from **Manage Plugins**.

---

## Usage

1. In the **Form Builder**, drag **Excel Import** onto your form.
2. Open its properties and set an **ID** (letters, digits, underscore only).
3. Under **Columns / Mapping**, add one row per Excel column:
   - **Excel header** — the exact header text in the spreadsheet.
   - **Field ID (target)** — the field to store it into (leave blank to preview only).
   - **Type** — optional coercion: *Text* (default), *Number*, *Date*, or *Boolean*.
   - **Required / Unique key / Hide from preview / Secondary table** — per-column flags.
   - **Default value / Date format** — optional cleansing applied before validation and storage.
     The **Date format** field only appears when **Type = Date**.
4. Configure the **Data storage** tab (target, parent link, replace strategy).
5. Save. At runtime, users drop a file, see a validated preview, and on submit each row is
   stored as a record in the target.

---

## Configuration reference

Properties are grouped into five tabs.

### 1. Configuration

| Property | Description |
|----------|-------------|
| **ID** | Element ID. Must match `^[a-zA-Z0-9_]+$`. |
| **Label** | Optional label shown above the widget. |
| **Columns / Mapping** | Grid mapping each Excel header to a target field. Columns: *Excel header*, *Field ID (target)*, *Type*, *Required*, *Unique key*, *Default value*, *Date format*, *Pattern (regex)*, *Minimum*, *Maximum*, *Allowed values*, *Hide from preview*, *Ignore row if empty*. Blank field ID = preview-only (not stored). |
| **Case-sensitive headers** | When unchecked (default), Excel headers are matched case-insensitively. |
| **CSV delimiter** | `.csv` only. Column separator character (e.g. `;` or `,`). Enter `\t` or `tab` for a tab. Blank = auto-detect. Ignored for `.xlsx`/`.xls`. |
| **CSV quote character** | `.csv` only. Character wrapping values that contain the delimiter or a line break (e.g. `'`). Blank = the default double-quote (`"`). Ignored for `.xlsx`/`.xls`. |

#### Column type coercion & cleansing

Each mapped column can normalize its cell values before validation and storage. Coercion runs
identically in the browser preview and server-side, and is **best-effort**: a value that cannot be
parsed for the requested type is left untouched (so the offending input stays visible).

| Option | Effect |
|--------|--------|
| **Type = Number** | Strips currency/spaces and resolves separators. When both `,` and `.` appear, the last is the decimal (`"1,234.50"` → `1234.5`). A lone `,` is grouped thousands for `1,000` / `1,234,567`, otherwise a decimal (`"12,5"` → `12.5`). |
| **Type = Date** | Parses an Excel serial number (1900 date system), an ISO `yyyy-MM-dd`, or a day-first `dd/MM/yyyy` date, and reformats it to **Date format** (tokens `yyyy MM dd HH mm ss`; `yyyy-MM-dd` by default). |
| **Type = Boolean** | Maps `true/1/yes/y/oui/o/vrai/x/on` → `true` and `false/0/no/n/non/faux/off` → `false` (case-insensitive). |
| **Default value** | Substituted when the cell is empty, then coerced like any other value. |

#### Reference (lookup) columns

**Type = Reference** resolves the cell against another form's table and stores the matched
record's value (foreign key). Server-side only: errors show after submit, on the reloaded preview.

| Option | Effect |
|--------|--------|
| **Reference table** | Form table name (`app_fd_` prefix optional). |
| **Match field ID** | Field compared with the cell. A plain label, or a multilingual JSON label — an array `[{"locale":"fr","value":"Ventes"},…]` or a flat object `{en: 'Sales', fr: 'Ventes'}` where **every** language is compared. |
| **Additional match fields** | Optional, for labels that are not unique: `fieldId=Excel header` pairs separated by `;`, e.g. `category=Category; code_ccam=CCAM code`. |
| **Stored field ID** | Field whose value is stored (`id` by default). The cell may also contain this value directly, so an edited/reloaded import still resolves. |
| **Filter** | Optional raw SQL `WHERE` clause (`c_` column names), e.g. `c_active = 'true'`. |

Matching ignores case, surrounding spaces and accents. No match → *unknown reference*; matches on
more than one record → *ambiguous reference*. Both reject the row (or skip it in skip-invalid
mode). Each reference column does one streamed scan of its table per submission.

**Additional match fields** rules:

- A record matches only when the match field **and** every additional field match.
- Each Excel header must be a configured column (its field ID also works, e.g. when the header
  contains `;`). Leave that column's field ID empty to use it for matching only. An unknown header
  or malformed pair blocks the import and is logged.
- If the additional column is itself a *Reference* or *Directory* column, both its text and its
  resolved ID are compared, so the table may store either. It is resolved first, in any column order;
  when it fails, only its own error is reported.
- An empty additional cell is ignored for that row; if several records remain, the row is ambiguous.
- A cell holding the **stored field** value directly is accepted without checking the additional fields.

#### Directory (user / group / department) columns

**Type = Directory** resolves the cell against Joget's directory (through `DirectoryManager`, so
LDAP/custom directory plugins work too) and stores the entry's ID. Same server-side behavior and
error messages as *Reference* columns (case/space/accent-insensitive, unknown and ambiguous values
reject the row).

| Entry type | Matched against | Stored |
|------------|-----------------|--------|
| **User** (default) | username, email, `First Last`, `Last First` | username |
| **Group** | ID, name | group ID |
| **Department** | ID, name (two departments with the same name in different organizations → ambiguous) | department ID |

#### Auto-increment ID columns

**Type = Auto-increment ID** fills the field like Joget's *ID Generator Field*: an app
environment variable is incremented (with Joget's own row lock) and formatted. The column does not
have to exist in the file; a non-empty cell (e.g. an already-stored ID on edit) is kept as-is.
IDs are generated at store time, only for the rows actually stored, so invalid or skipped rows
consume no number. *Required* and *Unique key* are ignored for this type.

| Option | Effect |
|--------|--------|
| **Counter environment variable** | App environment variable holding the counter (`counter` by default); share it with an ID Generator Field to keep one sequence. |
| **ID format** | `?` run = zero-padded number (`ID-??????` → `ID-000042`, the default). No `?` → number appended. |

#### Per-column validation rules

Each mapped column can also enforce optional constraints. They run in the same two-sided path
(browser preview **and** `selfValidate` server-side), **after** coercion, and only on
**non-empty** cells (emptiness is governed by *Required*). A cell that fails is highlighted in the
preview and reported with the offending column and row numbers. Checks apply in the order below.

| Option | Effect |
|--------|--------|
| **Allowed values** | Comma-separated list (enum). The cell must equal one of the entries, compared case-insensitively unless *Case-sensitive headers* is on. |
| **Minimum / Maximum** | Inclusive range. Only meaningful for **Number** and **Date** columns (shown when *Type* is one of those); numbers compare numerically, dates chronologically. A value that cannot be parsed for the type is not flagged — use a pattern for strict format enforcement. |
| **Pattern (regex)** | The cell must match the regular expression. Matching is *partial* (like JS `RegExp.test`); anchor with `^…$` for a full-string match. An invalid configured regex is ignored. |

### 2. Validation

| Property | Description |
|----------|-------------|
| **Required import** | Blocks submission if no valid file has been imported. |
| **Skip invalid rows** | Import only the valid rows and skip the invalid ones instead of blocking the whole submission on any per-row error. Structural errors (unreadable file, missing mapped column) still block. With **Required import** on, the submission is blocked only if *no* valid row remains. |
| **Offer a rejected-rows report** | Only used with **Skip invalid rows** (*on by default*). Shows a button to download an `.xlsx` report of the skipped rows with a *Reason* per row. Existing-duplicate rows are skipped server-side and are not listed in the browser report. |
| **Ignore rows when** | *Any* (default) or *All* of the columns flagged **Ignore row if empty** are empty. Ignored rows are removed in the browser when the file is dropped, before validation: they raise no error, do not count towards minimum/maximum rows and are never submitted. Default values are applied first, so a column with one is never empty. Auto-increment ID columns are not considered. |
| **Hide ignored rows in preview** | On: ignored rows are not shown. Off (default): shown greyed out with an *ignored* tag and no row number. After a page reload they no longer appear. |
| **Minimum rows** | Optional. Blocks the import when the file has fewer data rows than this (in skip-invalid mode too). |
| **Maximum rows** | Optional. Blocks the import when the file has more data rows than this (in skip-invalid mode too). |
| **Check existing duplicates** | Reject rows whose unique key already exists in the target table (excluding the current submission's own rows). |
| **Validation script (BeanShell)** | Optional custom rules (cross-column, cross-row, lookups) run on submit. See [Validation script](#validation-script). |

### 3. Data storage

| Property | Description |
|----------|-------------|
| **Do not store host form record** | Prevents the host form's own store binder from persisting its (parent) record; only the Excel rows are stored. Useful when the form is only an import trigger. |
| **Custom storage target** | By default rows are stored in the current form/table. Enable to choose another target. |
| **Target type** | *Form* or *Table name* (shown when custom target is on). |
| **Target form** | Form (table) to store each row into. |
| **Table name** | Raw target table. An `app_fd_` prefix is stripped automatically. |
| **Parent column (foreign key)** | Optional. Column in the target that receives the parent value. Leave blank for standalone rows (no link). |
| **Parent column value** | Optional. Value written to the parent column; hash variables are supported. Falls back to the current submission's primary key when blank. |
| **Replace existing rows** | On submit, delete existing rows before saving the new ones (per the chosen strategy). *On by default.* |
| **Replace strategy** | *By parent column* (delete rows linked to the parent value) or *By unique key(s)* (upsert: delete rows whose unique-key combination matches the imported rows). |
| **Secondary table form** | Optional. Columns flagged *Secondary table* in the mapping grid are stored in this form's table instead of the main target: one secondary record per imported row (1:1). |
| **Secondary foreign key column** | Column of the secondary table that receives the id of the main record created for the same row. The split applies only when both secondary properties are set. Replacing main rows also deletes their secondary rows; on edit the preview merges both tables back. Unique-key columns must stay in the main table: if one is secondary, the existing-duplicate check and replace-by-unique-keys are skipped (logged). |
| **Post-processing tool** | Optional. Any Joget tool (BeanShell, Multi Tools, …), run once after the rows are saved. See [Post-processing](#post-processing). |
| **Run post-processing on** | *Record creation*, *Record update* or *Both* (default), judged on the host form record. |

### 4. Display options

| Property | Description |
|----------|-------------|
| **Max size (MB)** | Maximum accepted file size. Default `5`. |
| **Hide preview** | Hides the preview table. Default off (preview shown full-width under the drop zone). |
| **Preview height (px)** | Max height of the scrollable preview. Default `400`. |
| **Drop zone text** | Custom prompt text for the drop zone. |
| **Full width** | Renders the drop zone across the full form width (`flex 0 0 100%`). Default off (behaves like a normal Joget field). |

### 5. Error messages

Every user-facing message can be overridden per element. Each falls back to its localised
default from the resource bundle when left blank:

`msgRequired`, `msgInvalidData`, `msgMissingHeaders`, `msgRequiredCell`, `msgDuplicate`,
`msgExistingDuplicate`, `msgPattern`, `msgRange`, `msgNotAllowed`, `msgEmptyFile`, `msgReadError`,
`msgFileTooLarge`, `msgRowsValid`, `msgParsing` (spinner label while reading/parsing),
`msgRendering` (progress label while the preview streams in; `{0}` rendered rows, `{1}` total),
`msgWillImport` (skip-invalid summary; `{0}` valid, `{1}` total, `{2}` skipped), `msgReportButton`
(rejected-rows download button label), `msgReportReason` (the report's *Reason* column header),
`msgScriptRows` (validation-script row errors; `{0}` message, `{1}` rows), `msgChipRequired`,
`msgChipInvalid`, `msgChipDuplicate` (preview tags; the tag sits on the failing cell, hover it for
the exact reason; row-level errors tag the first column), `msgChipIgnored` (ignored-row tag),
`msgRowsIgnored` (ignored rows summary; `{0}` ignored).

Messages support positional placeholders (`{0}`, `{1}`) — e.g. the missing-columns list, the
offending column/rows, or the valid/total row counts.

---

## Storage model

- Each Excel row becomes **one `FormRow`**, keyed by the mapped **target field IDs**.
- When a **parent column** and **value** resolve, that value is stamped onto every row so the
  imported rows belong to the host submission.
- The **parent value** resolves in this order:
  1. A value captured at render time and carried through the submission via a hidden field —
     essential for request-param hash variables (e.g. `#requestParam.referent_id#`), because the
     submit POST no longer carries the original load-URL query parameters.
  2. The configured **parent column value** with hash variables resolved.
  3. The current submission's primary key.
- Rows are written via `appService.storeFormData(...)`, which handles ID generation and the
  created/modified metadata.

### Post-processing

The **Post-processing tool** works like the form's own post processor and receives the same
properties (`workflowAssignment`, `recordId` of the host record, `appDef`, `pluginManager`,
`request`), plus:

- `rows` — `FormRowSet` of the rows saved in the main target, with their generated ids;
- `secondaryRows` — `FormRowSet` saved in the secondary table (empty when the split is not used).

```java
import org.joget.apps.form.model.*;
import org.joget.commons.util.LogUtil;

for (FormRow row : rows) {
    LogUtil.info("excel-import", row.getId() + " " + row.getProperty("code"));
}
```

It runs once per import, never on a draft, on a failed save or when no row is imported. It runs
**before the host form record is saved**, inside the submission: use `rows` rather than re-reading
the database over a separate JDBC connection. `rows` holds copies, so changing them does not update
the database. Text such as `#envVariable.x#` in an imported cell reaches the tool as is, never
evaluated (`stringPropertyNames()` leaves out cells containing `#`; use `keySet()`). A tool error is
logged and does not undo the import. Editing and re-submitting the form stores the rows
again, so the tool runs again unless restricted to *Record creation*.

---

## Validation

The same three checks run **in the browser** (with a detailed, per-row breakdown and highlighted
cells) and **on the server** (`ExcelImport.selfValidate`, which blocks the submit):

1. **Header structure** — every mapped Excel header must be present in the file.
2. **Required cells** — flagged columns must have a non-empty value in every row.
3. **Per-column value rules** — for each column that declares them, non-empty cells must satisfy
   the *allowed values*, *min/max range*, and *regex pattern* constraints (in that order).
4. **Composite duplicate key** — the combination of *unique key* columns must be unique within
   the file.

> [Type coercion & cleansing](#column-type-coercion--cleansing) runs **before** these checks, so
> validation sees the cleansed values: a **default value** can satisfy a *required* cell, and the
> duplicate checks compare the coerced (e.g. normalized number/date) values that get stored.

An optional fifth check runs server-side when **Check existing duplicates** is enabled:

5. **Existing duplicates** — reject rows whose unique key already exists in the target table
   (excluding rows belonging to the current parent, which are being replaced).

> The server reports a **single generic** "invalid data" error for any failed check; the
> detailed breakdown (which columns, which rows) is surfaced client-side. The rows always
> round-trip through the hidden field — even when invalid — so the file and preview survive a
> validation reload.

### Skip-invalid mode

When **Skip invalid rows** is enabled, checks 2–5 (required cells, per-column value rules, in-file
duplicates and existing duplicates) no longer block the submission. Instead, the rows that fail any
of them are dropped and only the valid rows are stored. Structural checks (**check 1**, plus an
unreadable/empty file) still block — a missing mapped column affects every row and cannot be skipped
per-row. In-file duplicates keep the **first** occurrence and skip the later ones. When **Required
import** is on, the submit is blocked only if *no* valid row remains.

Both sides stay consistent: the browser computes and reports the rejected rows (and can export them
as an `.xlsx` report), while `ExcelImport.formatData()` re-computes the same skip set server-side
(`computeInvalidRowIndexes`) and stores only the surviving rows. Existing-duplicate detection needs
a table query, so it runs **server-side only** — those rows are skipped but do not appear in the
browser report.

### Validation script

The **Validation script** property (Validation tab) holds an optional BeanShell script for rules
the per-column options cannot express — e.g. *"if the IP is IPv4, the mask must be ≤ 32"*, *"end
date after start date"*, *"each group must total 100"*, *"code must exist in a reference table"*.

It runs **server-side on submit**, after the structural checks pass, with these variables:

| Variable | Content |
|----------|---------|
| `rows` | `FormRowSet` of **all** file rows, in file order, coerced. Each `FormRow` is keyed by the column's **field ID** (or its **Excel header** when the column has no field ID). Row number = position + 1, same as the preview `#`. |
| `element` | This Excel Import element. |
| `formData` | The current `FormData`. |

Return value:

| Return | Effect |
|--------|--------|
| `true` / empty list / empty String | Valid. |
| `false`, `null`, no `return`, or a script exception | Blocking generic error (`msgInvalidData`), logged. Fails closed. |
| `String` | Blocking error shown verbatim (file-level). |
| `List<Map>` of `{row, column, message}` | Per-row errors. `row` = 1-based file row; `column` = Excel header or field ID (optional — omit to flag the whole row); `message` = text (`#i18n.key#` supported). An entry without a valid `row` is a file-level error. |

Behaviour:

- **Normal mode** — any error blocks the submit. On the reload, the preview highlights the flagged
  cells/rows and the error box lists each message with its rows, like the built-in checks.
- **Skip-invalid mode** — flagged rows are skipped (and appear in the rejected-rows report); a
  file-level error (String / `false` / entry without `row`) still blocks.
- The script does not run in the browser: its errors appear only after a submit. In skip-invalid
  mode a successful submit drops the flagged rows silently.
- Validate the `rows` variable, not the target table — the rows are not stored yet.

Example:

```java
import java.util.*;
import org.joget.apps.form.model.FormRow;

List errors = new ArrayList();
int n = 0;
for (FormRow row : rows) {
    n++;
    String start = row.getProperty("startDate");
    String end = row.getProperty("endDate");
    if (start != null && end != null && end.compareTo(start) < 0) {
        Map e = new HashMap();
        e.put("row", n);
        e.put("column", "endDate");
        e.put("message", "End date must be after start date");
        errors.add(e);
    }
}
return errors;
```

#### Prompt for an AI to write the script

Paste this to an AI assistant, then describe your rules and columns:

```text
Write a Joget DX 9 BeanShell script for the "Validation script" of the Excel Import plugin.
Available variables: `rows` (org.joget.apps.form.model.FormRowSet, all file rows in file order;
read cells with row.getProperty("<fieldId>")), `element`, `formData`.
Rules:
- Validate only the `rows` variable; do not query the target table for the imported rows
  (they are not stored yet). Querying other reference tables is fine.
- Row number = 1-based position in `rows`.
- Always end with an explicit return. Return `true` when everything is valid (null or no
  return is treated as a failure).
- Return a String only for a single blocking error that is not tied to a row.
- Otherwise return a java.util.List of java.util.Map, one per problem, with keys:
  "row" (Integer, 1-based), "column" (the field ID to highlight, or omit for the whole row),
  "message" (short user-facing text, same text for the same kind of problem so rows group together).
- Use plain Java syntax compatible with BeanShell (no generics in declarations, no lambdas,
  declare helper methods before use), import every class used, end with `return ...;`.
My columns (field IDs): <list>
My rules: <describe>
```

---

## Internationalisation

All labels and messages live in `src/main/resources/messages/ExcelImport.properties` and are
resolved through `AppPluginUtil.getMessage(...)`. The bundle ships with **English** defaults;
**French** is provided as the locale-suffixed bundle `ExcelImport_fr.properties`. To add another
language, provide a further locale-suffixed bundle (e.g. `ExcelImport_es.properties`) following
Joget's message-bundle conventions.

---

## Project structure

```
excel-import/
├── pom.xml
└── src/main/
    ├── java/org/joget/plugin/melkart/
    │   ├── Activator.java            # OSGi bundle activator (registers ExcelImport)
    │   ├── ExcelImport.java          # Form element: render, config, formatData, selfValidate
    │   └── ExcelImportBinder.java    # Store/load binder: persist & reload child rows
    └── resources/
        ├── messages/ExcelImport.properties   # i18n bundle (labels + messages)
        ├── properties/ExcelImport.json       # Form-builder property configuration
        ├── templates/ExcelImport.ftl         # Widget markup + bootstrap script
        └── resources/
            ├── css/excel-import.css
            └── js/
                ├── excel-import-lib.js        # Parse / validate / preview / commit
                └── xlsx.full.min.js           # Bundled SheetJS
```

---

## Developer notes

- **Why two classes?** `Element` and `FormBinder` are sibling types in Joget; a class can only
  be one. The element supplies a cached `ExcelImportBinder` through `getStoreBinder()` /
  `getLoadBinder()`. Caching matters: Joget keys the `formatData()` row set by the exact binder
  instance returned and later looks it up again to call `store()`.
- **Host-record suppression** relies on Joget executing store binders depth-first, with the root
  form's own binder running **last**. This (child) binder clears the root binder's row set before
  it runs, so the default `WorkflowFormBinder` short-circuits on the empty set and writes nothing.
- **Duplicate render guard** — the form builder re-renders and *appends* the element markup each
  time properties are applied. The bootstrap script removes earlier renders of the same element
  (matched by its stable ID) so drop zones don't stack.
- **Preview placement** — the preview table is rendered as a sibling of the widget (outside the
  field cell) so it can span the full form width regardless of the field's column width.
- The binder is intentionally **not** registered in the `Activator`, so it never shows up as a
  selectable binder in the form builder.
- **Test contract** — the field cell carries the client config as HTML-escaped JSON in
  `data-ei-config` (same object as the inline `var config`), read by the Joget DevTools live test
  agent. Besides headers, rules and messages it holds `references`: per header,
  `{type: "reference", table, matchField, storedField}` (table without `app_fd_`) or
  `{type: "directory", entryType}`. The reference **Filter** is raw SQL and is never sent to the
  page. Renaming these keys breaks that consumer.
  `messages` also carries the server-side texts (`refNotFound`, `refAmbiguous`,
  `existingDuplicate`) and `checkExistingDuplicates` says whether existing records are checked.
  When the element has reference / directory columns, `sampleUrl` is a nonce-protected service
  (`PluginWebSupport`, `action=refValues`, nonce bound to app, version, form and element, 12 h)
  answering `{header: [up to 5 values]}`: labels the import accepts, read with the same table,
  match field and **Filter** as the import (stored values instead of labels when **Additional
  match fields** is set); directory columns give the current user's username,
  their groups, or department ids. Test tools use it to build a valid file.

---

## License

Distributed as a Joget plugin. See your organisation's licensing terms.
