/**
 * Excel Import Library (Joget ExcelImport plugin)
 *
 * Wires up the import widget whose markup is rendered server-side in ExcelImport.ftl
 * (drop zone, file bar, error/summary/preview containers) and styled by excel-import.css.
 * It parses the selected .xlsx/.xls/.csv client-side with the bundled SheetJS (XLSX),
 * validates (required headers, required cells across columns, composite duplicate
 * key across columns), previews the data, and writes the validated rows -- as a
 * JSON array keyed by Excel header -- into the element's hidden input.
 *
 * The same validation is enforced server-side by ExcelImport.selfValidate, which
 * blocks the submission on any error.
 *
 * Guarded so it is harmless if the script is included more than once on a page.
 */
(function () {
    if (window.initExcelImport) {
        return;
    }

    // Excel and CSV files are permitted (SheetJS auto-detects and parses CSV too).
    var ACCEPTED_EXT = [".xlsx", ".xls", ".csv"];

    function ExcelImport(config) {
        this.config = config || {};
        this.headers = this.config.headers || [];
        // Columns shown in the preview table. A column can be present in `headers` (read from
        // the file, validated and/or stored) yet omitted here to keep it out of the preview.
        this.previewHeaders = this.config.previewHeaders || this.headers;
        this.requiredColumns = this.config.requiredColumns || [];
        this.uniqueColumns = this.config.uniqueColumns || [];
        // Per-header cleansing rules: { type, defaultValue, dateFormat }.
        this.coercion = this.config.coercion || {};
        // Per-header value rules: { type, pattern, min, max, allowed:[...] }.
        this.validation = this.config.validation || {};
        this.caseSensitive = !!this.config.caseSensitive;
        // Skip-invalid mode: import the valid rows and report the rejected ones instead of blocking
        // the whole submission. errorReport gates the optional downloadable report (default on).
        this.skipInvalid = !!this.config.skipInvalid;
        this.errorReport = this.config.errorReport !== false;
        this.skippedRows = [];
        this.messages = this.config.messages || {};
        this.container = document.getElementById(this.config.containerId);
        this.hiddenInput = document.querySelector('input.excel-import-input[name="' + this.config.fieldName + '"]');
        this.fileNameInput = this.config.fileNameField
            ? document.querySelector('input.excel-import-filename[name="' + this.config.fileNameField + '"]')
            : null;
        this.fileInput = null;
    }

    ExcelImport.prototype.msg = function (key, a0, a1, a2) {
        var t = this.messages[key] || key;
        return t.replace("{0}", a0 == null ? "" : a0)
                .replace("{1}", a1 == null ? "" : a1)
                .replace("{2}", a2 == null ? "" : a2);
    };

    /**
     * Run a heavy, thread-blocking task (parse + validate + first render) on a later frame so any
     * spinner/progress UI shown beforehand actually paints first -- a long synchronous parse would
     * otherwise block before the browser gets a chance to render it. Double rAF guarantees a paint
     * happened in between; setTimeout is the fallback where rAF is unavailable.
     */
    ExcelImport.prototype.deferHeavy = function (fn) {
        if (window.requestAnimationFrame) {
            requestAnimationFrame(function () { requestAnimationFrame(fn); });
        } else {
            setTimeout(fn, 20);
        }
    };

    /** Show an indeterminate spinner with a status label (read/parse/validate phase). */
    ExcelImport.prototype.showSpinner = function (text) {
        if (!this.progressBox) { return; }
        if (this.progressTrack) { this.progressTrack.style.display = "none"; }
        if (this.progressText) { this.progressText.textContent = text || ""; }
        this.progressBox.style.display = "flex";
    };

    /** Show/advance a determinate progress bar (chunked preview-render phase). */
    ExcelImport.prototype.showProgressBar = function (text, current, total) {
        if (!this.progressBox) { return; }
        if (this.progressText) { this.progressText.textContent = text || ""; }
        if (this.progressTrack) {
            this.progressTrack.style.display = "block";
            var pct = total ? Math.round((current / total) * 100) : 0;
            if (this.progressFill) { this.progressFill.style.width = pct + "%"; }
        }
        this.progressBox.style.display = "flex";
    };

    ExcelImport.prototype.hideProgress = function () {
        if (!this.progressBox) { return; }
        this.progressBox.style.display = "none";
        if (this.progressFill) { this.progressFill.style.width = "0%"; }
    };

    ExcelImport.prototype.init = function () {
        var self = this;
        if (!this.container) {
            return;
        }
        this.cacheElements();
        if (!this.dropzone && !this.config.readonly) {
            return;
        }
        this.bindEvents();
        // Restore from an existing value: an edit (data rebuilt from stored records) or a
        // validation reload (the submitted rows round-tripped in the hidden field).
        var existing = this.hiddenInput ? this.hiddenInput.value : "";
        if (existing && existing.trim()) {
            try {
                var rows = JSON.parse(existing);
                if (rows && rows.length) {
                    // Restore the file bar (name + remove) when the file name was carried through,
                    // since the browser cannot repopulate the file input itself.
                    var savedName = this.fileNameInput ? this.fileNameInput.value : "";
                    if (savedName && this.dropzone) {
                        this.showFileBar(savedName);
                    }
                    // Same deferred, chunked path as a fresh import so a large stored data set
                    // (edit / validation reload) does not jank the page while it renders.
                    this.showSpinner(this.msg("parsing"));
                    this.deferHeavy(function () { self.process(rows, null); });
                }
            } catch (e) { /* ignore malformed existing value */ }
        }
    };

    /** Switch the widget to the "file selected" state: hide the drop zone, show the file bar. */
    ExcelImport.prototype.showFileBar = function (name) {
        this.dropzone.classList.add("ei-hidden");
        this.filebar.classList.add("active");
        this.filebar.querySelector(".ei-fname").textContent = name;
    };

    /** Cache references to the widget elements rendered server-side in the FTL template. */
    ExcelImport.prototype.cacheElements = function () {
        this.dropzone = this.container.querySelector(".excel-import-dropzone");
        this.fileInput = this.container.querySelector('input[type="file"]');
        this.filebar = this.container.querySelector(".excel-import-filebar");
        this.errorBox = this.container.querySelector(".excel-import-error");
        this.summaryBox = this.container.querySelector(".excel-import-summary");
        this.reportBox = this.container.querySelector(".excel-import-report");
        this.reportBtn = this.reportBox ? this.reportBox.querySelector(".ei-report-btn") : null;
        this.progressBox = this.container.querySelector(".excel-import-progress");
        this.progressText = this.progressBox ? this.progressBox.querySelector(".ei-progress-text") : null;
        this.progressTrack = this.progressBox ? this.progressBox.querySelector(".ei-progress-track") : null;
        this.progressFill = this.progressBox ? this.progressBox.querySelector(".ei-progress-fill") : null;
        // The preview is rendered as a sibling of the widget (outside this.container) so it can
        // span the full form width, and is omitted entirely when "hide preview" is enabled.
        this.previewBox = document.getElementById(this.config.containerId + "-preview");
    };

    ExcelImport.prototype.bindEvents = function () {
        var self = this;

        if (this.reportBtn) {
            this.reportBtn.textContent = this.msg("reportButton");
            this.reportBtn.addEventListener("click", function () { self.generateReport(); });
        }
        if (!this.dropzone) {
            return;
        }
        this.dropzone.addEventListener("click", function () {
            self.fileInput.click();
        });
        this.fileInput.addEventListener("change", function () {
            if (self.fileInput.files && self.fileInput.files.length) {
                self.onFile(self.fileInput.files[0]);
            }
        });
        ["dragenter", "dragover"].forEach(function (ev) {
            self.dropzone.addEventListener(ev, function (e) {
                e.preventDefault();
                e.stopPropagation();
                self.dropzone.classList.add("dragover");
            });
        });
        ["dragleave", "drop"].forEach(function (ev) {
            self.dropzone.addEventListener(ev, function (e) {
                e.preventDefault();
                e.stopPropagation();
                self.dropzone.classList.remove("dragover");
            });
        });
        this.dropzone.addEventListener("drop", function (e) {
            if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
                self.onFile(e.dataTransfer.files[0]);
            }
        });
        this.container.querySelector(".excel-import-remove").addEventListener("click", function () {
            self.clear();
        });
    };

    ExcelImport.prototype.clear = function () {
        if (this.hiddenInput) {
            this.hiddenInput.value = "";
        }
        if (this.fileNameInput) {
            this.fileNameInput.value = "";
        }
        if (this.fileInput) {
            this.fileInput.value = "";
        }
        this.filebar.classList.remove("active");
        this.filebar.querySelector(".ei-fname").textContent = "";
        this.dropzone.classList.remove("ei-hidden");
        // Cancel any preview render still streaming in from a previous file.
        if (this._renderToken) { this._renderToken.cancelled = true; }
        if (this.previewBox) {
            this.previewBox.style.display = "none";
            this.previewBox.innerHTML = "";
        }
        this.summaryBox.style.display = "none";
        this.skippedRows = [];
        this.showReportButton(false);
        this.hideProgress();
        this.hideError();
    };

    ExcelImport.prototype.onFile = function (file) {
        var self = this;
        this.hideError();

        // Extension check (only Excel files are permitted).
        var name = file.name.toLowerCase();
        var okExt = ACCEPTED_EXT.some(function (ext) { return name.slice(-ext.length) === ext; });
        if (!okExt) {
            this.showError([this.msg("readError")]);
            return;
        }
        // Size check.
        var maxMB = parseFloat(this.config.maxFileSizeMB) || 0;
        if (maxMB > 0 && file.size > maxMB * 1024 * 1024) {
            this.showError([this.msg("fileTooLarge", maxMB)]);
            return;
        }

        this.showFileBar(file.name);
        // Persist the name so it round-trips and the file bar can be restored on a validation reload.
        if (this.fileNameInput) {
            this.fileNameInput.value = file.name;
        }

        // Indeterminate spinner up front: reading, parsing and validation are all synchronous
        // (SheetJS blocks the thread), so this is the only feedback until the preview streams in.
        this.showSpinner(this.msg("parsing"));

        var reader = new FileReader();
        reader.onload = function (e) {
            // Defer the heavy synchronous work so the spinner painted above is actually visible
            // before the thread blocks on parsing/validation.
            self.deferHeavy(function () {
                try {
                    var rows = self.parseFile(name, e.target.result);
                    if (!rows || !rows.length) {
                        self.hideProgress();
                        self.showError([self.msg("emptyFile")]);
                        self.clearData();
                        return;
                    }
                    self.process(rows, file);
                } catch (err) {
                    self.hideProgress();
                    self.showError([self.msg("readError") + " " + (err && err.message ? err.message : "")]);
                    self.clearData();
                }
            });
        };
        reader.onerror = function () {
            self.hideProgress();
            self.showError([self.msg("readError")]);
            self.clearData();
        };
        reader.readAsArrayBuffer(file);
    };

    /**
     * Parse the selected file into an array of row objects keyed by header.
     *
     * Excel workbooks -- and standard (double-quoted) CSV -- are parsed by SheetJS. A custom CSV
     * delimiter is passed through as SheetJS's field separator (FS). SheetJS has no option for a
     * custom quote character, so a CSV configured with a non-default quote is tokenised by our own
     * delimiter/quote-aware parser first, then handed back to SheetJS (via aoa_to_sheet) so the
     * rest of the pipeline -- header disambiguation, sheet_to_json -- is identical either way.
     */
    ExcelImport.prototype.parseFile = function (lowerName, buffer) {
        var isCsv = lowerName.slice(-4) === ".csv";
        var delim = isCsv ? resolveDelimiter(this.config.csvDelimiter) : "";
        var quote = isCsv ? resolveQuote(this.config.csvQuote) : "";

        var sheet;
        if (isCsv && quote && quote !== '"') {
            var text = decodeText(buffer);
            var aoa = parseDelimited(text, delim || guessDelimiter(text), quote);
            sheet = XLSX.utils.aoa_to_sheet(aoa);
        } else {
            var opts = { type: "array", cellDates: true, raw: false };
            if (delim) { opts.FS = delim; }
            var wb = XLSX.read(buffer, opts);
            sheet = wb.Sheets[wb.SheetNames[0]];
        }
        return XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false });
    };

    /** Read a cell from a parsed row by header, honouring case sensitivity. */
    ExcelImport.prototype.cell = function (row, header) {
        if (row == null) { return ""; }
        if (Object.prototype.hasOwnProperty.call(row, header)) {
            return row[header] == null ? "" : String(row[header]);
        }
        if (!this.caseSensitive) {
            var keys = Object.keys(row);
            for (var i = 0; i < keys.length; i++) {
                if (keys[i].toLowerCase() === String(header).toLowerCase()) {
                    return row[keys[i]] == null ? "" : String(row[keys[i]]);
                }
            }
        }
        return "";
    };

    ExcelImport.prototype.hasHeader = function (row, header) {
        if (row == null) { return false; }
        if (Object.prototype.hasOwnProperty.call(row, header)) { return true; }
        if (!this.caseSensitive) {
            return Object.keys(row).some(function (k) { return k.toLowerCase() === String(header).toLowerCase(); });
        }
        return false;
    };

    /** Resolve the actual key present in the row for a configured header, or null when absent. */
    ExcelImport.prototype.actualKey = function (row, header) {
        if (row == null) { return null; }
        if (Object.prototype.hasOwnProperty.call(row, header)) { return header; }
        if (!this.caseSensitive) {
            var keys = Object.keys(row);
            for (var i = 0; i < keys.length; i++) {
                if (keys[i].toLowerCase() === String(header).toLowerCase()) { return keys[i]; }
            }
        }
        return null;
    };

    /**
     * Apply the configured cleansing rules to every mapped cell, in place. Absent headers are left
     * untouched (so the missing-header check still fires); a default only fills a present-but-empty
     * cell.
     */
    ExcelImport.prototype.coerceRows = function (rows) {
        var self = this;
        rows.forEach(function (row) {
            self.headers.forEach(function (h) {
                var rule = self.coercion[h];
                if (!rule) { return; }
                var key = self.actualKey(row, h);
                if (key == null) { return; }
                row[key] = coerceValue(row[key], rule);
            });
        });
    };

    /** Validate, preview, and (when valid) commit the rows to the hidden field. */
    ExcelImport.prototype.process = function (rows, file) {
        var self = this;
        var errors = [];
        this.skippedRows = [];
        this.showReportButton(false);

        // 0. Type coercion & cleansing (default value, then type coercion), applied in place so the
        // preview, validation and committed JSON all agree. Mirrors ExcelImport.coerce server-side.
        this.coerceRows(rows);

        // 1. Header structure.
        var optional = this.config.optionalHeaders || [];
        var missing = this.headers.filter(function (h) { return optional.indexOf(h) < 0 && !self.hasHeader(rows[0], h); });
        if (missing.length) {
            errors.push(this.msg("missingHeaders", missing.join(", ")));
            this.showError(errors);
            // Commit so the server also detects the missing headers (see commit() / process()).
            this.commit(rows);
            this.summary(0, rows.length);
            this.renderPreview(rows, {}, {}, {}, function () { self.hideProgress(); });
            return;
        }

        var display = null, ignored = 0;
        if (file && (this.config.ignoreIfEmpty || []).length) {
            var kept = [];
            display = [];
            rows.forEach(function (row) {
                if (self.isIgnored(row)) {
                    ignored++;
                    if (!self.config.hideIgnored) { display.push({ row: row, index: -1 }); }
                } else {
                    display.push({ row: row, index: kept.length });
                    kept.push(row);
                }
            });
            rows = kept;
        }

        var badCells = {};   // rowIndex -> { header: { label, title } }; header "" = whole row
        var rowBad = {};     // rowIndex -> true (has any required-cell error)
        var rowDup = {};     // rowIndex -> true (duplicate)
        var rowReasons = {}; // rowIndex -> [reason strings] for the rejected-rows report (skip mode)
        // Record why a row is rejected (skip-invalid mode). Only rows that actually fail a per-row
        // check land here; for duplicates only the later occurrence is recorded (the first is kept).
        function addReason(i, text) {
            (rowReasons[i] = rowReasons[i] || []).push(text);
        }
        function flag(i, header, label, reason) {
            badCells[i] = badCells[i] || {};
            var f = badCells[i][header];
            if (f) { f.title += "\n" + reason; }
            else { badCells[i][header] = { label: label, title: reason }; }
            rowBad[i] = true;
        }

        // 2. Required cells across the flagged columns.
        this.requiredColumns.forEach(function (header) {
            var badRows = [];
            rows.forEach(function (row, i) {
                var v = self.cell(row, header);
                if (!v || !v.trim()) {
                    badRows.push(i + 1);
                    flag(i, header, self.msg("chipRequired"), self.msg("requiredCell", header, i + 1));
                    addReason(i, self.msg("requiredCell", header, i + 1));
                }
            });
            if (badRows.length) {
                errors.push(self.msg("requiredCell", header, badRows.join(", ")));
            }
        });

        // 2b. Per-column value rules: allowed values, min/max range, and regex pattern. Only
        // non-empty cells are checked (emptiness is governed by the required-cell check above),
        // mirroring ExcelImport.validateCell server-side.
        this.headers.forEach(function (header) {
            var rule = self.validation[header];
            if (!rule) { return; }
            var allowedBad = [], rangeBad = [], patternBad = [];
            rows.forEach(function (row, i) {
                var v = self.cell(row, header);
                if (!v || !v.trim()) { return; }
                var err = validateValue(v, rule, self.caseSensitive);
                if (!err) { return; }
                var reason = self.msg(err === "allowed" ? "notAllowed" : err, header, i + 1);
                flag(i, header, self.msg("chipInvalid"), reason);
                addReason(i, reason);
                if (err === "allowed") { allowedBad.push(i + 1); }
                else if (err === "range") { rangeBad.push(i + 1); }
                else if (err === "pattern") { patternBad.push(i + 1); }
            });
            if (allowedBad.length) { errors.push(self.msg("notAllowed", header, allowedBad.join(", "))); }
            if (rangeBad.length) { errors.push(self.msg("range", header, rangeBad.join(", "))); }
            if (patternBad.length) { errors.push(self.msg("pattern", header, patternBad.join(", "))); }
        });

        // 3. Composite duplicate key across the flagged columns (within file).
        if (this.uniqueColumns.length) {
            var seen = {};
            var dupRows = [];
            rows.forEach(function (row, i) {
                var key = self.uniqueColumns.map(function (h) {
                    var v = self.cell(row, h).trim();
                    return self.caseSensitive ? v : v.toLowerCase();
                }).join("");
                if (Object.prototype.hasOwnProperty.call(seen, key)) {
                    dupRows.push(i + 1);
                    rowDup[i] = true;
                    rowDup[seen[key]] = true; // also flag the first occurrence
                    // Only the later occurrence is skipped; the first is kept and imported.
                    addReason(i, self.msg("duplicate", self.uniqueColumns.join(" + "), i + 1));
                } else {
                    seen[key] = i;
                }
            });
            if (dupRows.length) {
                errors.push(this.msg("duplicate", this.uniqueColumns.join(" + "), dupRows.join(", ")));
            }
        }

        var scriptErrors = file ? null : this.config.scriptErrors;
        this.config.scriptErrors = null;
        var blocking = false;
        var minRows = this.config.minRows || 0, maxRows = this.config.maxRows || 0;
        if (minRows > 0 && rows.length < minRows) {
            errors.push(this.msg("minRows", minRows, rows.length));
            blocking = true;
        } else if (maxRows > 0 && rows.length > maxRows) {
            errors.push(this.msg("maxRows", maxRows, rows.length));
            blocking = true;
        }
        if (scriptErrors) {
            (scriptErrors.file || []).forEach(function (m) { errors.push(m); blocking = true; });
            var byMessage = {}, order = [];
            (scriptErrors.rows || []).forEach(function (e) {
                var i = e.row;
                if (i == null || i < 0 || i >= rows.length) { return; }
                flag(i, e.column || "", self.msg("chipInvalid"), e.message);
                addReason(i, e.message);
                if (!byMessage[e.message]) { byMessage[e.message] = []; order.push(e.message); }
                if (byMessage[e.message].indexOf(i + 1) < 0) { byMessage[e.message].push(i + 1); }
            });
            order.forEach(function (m) { errors.push(self.msg("scriptRows", m, byMessage[m].join(", "))); });
        }

        // Always commit the parsed rows -- even when invalid -- so the data round-trips with the
        // submission. This keeps the file/preview from being lost on a validation reload and lets
        // the server-side selfValidate (which mirrors these checks) report the specific errors
        // (missing headers, required cells, duplicates) instead of a generic "required".
        this.commit(rows);

        // The rows rejected by a per-row check (all rows carrying a reason). A row flagged only as
        // the *first* occurrence of a duplicate carries no reason, so it is correctly kept.
        var skipped = [];
        for (var s = 0; s < rows.length; s++) {
            if (rowReasons[s]) {
                skipped.push({ num: s + 1, row: rows[s], reason: rowReasons[s].join("; ") });
            }
        }

        if (this.skipInvalid) {
            // Skip-invalid mode: invalid rows are dropped server-side rather than blocking the
            // submit, so any per-row errors are shown as a non-blocking warning, and the summary
            // reports how many rows will actually be imported.
            this.skippedRows = skipped;
            var validCount = rows.length - skipped.length;
            if (skipped.length || blocking) {
                this.showError(errors, !blocking);
            } else {
                this.hideError();
            }
            if (skipped.length) {
                this.summaryWillImport(validCount, rows.length, skipped.length);
                this.showReportButton(true);
            } else {
                this.summary(rows.length, rows.length);
            }
        } else if (errors.length) {
            this.showError(errors);
            // Count the rows that actually failed a per-row check (empty required cell or
            // duplicate) so the summary reflects how many rows are still valid, e.g. "17 / 19".
            var invalid = 0;
            for (var i = 0; i < rows.length; i++) {
                if (rowBad[i] || rowDup[i]) { invalid++; }
            }
            this.summary(rows.length - invalid, rows.length);
        } else {
            this.hideError();
            this.summary(rows.length, rows.length);
        }

        if (ignored) { this.summaryIgnored(ignored, rows.length); }

        // Render the preview last and asynchronously (chunked for large files) so the summary and
        // any errors are visible immediately while thousands of rows stream into the table.
        this.renderPreview(rows, badCells, rowDup, rowBad, function () { self.hideProgress(); }, display);
    };

    ExcelImport.prototype.isIgnored = function (row) {
        var self = this;
        var isEmpty = function (h) { return !self.cell(row, h).trim(); };
        var cols = this.config.ignoreIfEmpty;
        return this.config.ignoreRule === "all" ? cols.every(isEmpty) : cols.some(isEmpty);
    };

    ExcelImport.prototype.summaryIgnored = function (ignored, total) {
        var text = this.msg("rowsIgnored", ignored);
        if (total) {
            this.summaryBox.textContent += " - " + text;
        } else {
            this.summaryBox.className = "excel-import-summary warn";
            this.summaryBox.textContent = text;
            this.summaryBox.style.display = "block";
        }
    };

    /**
     * Write the parsed rows (keyed by Excel header) to the hidden field.
     *
     * Only headers actually present in the row are written: fabricating absent headers with an
     * empty default would hide a missing column from the server-side missing-header check.
     */
    ExcelImport.prototype.commit = function (rows) {
        if (!this.hiddenInput) { return; }
        var self = this;
        var payload = rows.map(function (row) {
            var obj = {};
            self.headers.forEach(function (h) {
                if (self.hasHeader(row, h)) {
                    obj[h] = self.cell(row, h);
                }
            });
            return obj;
        });
        this.hiddenInput.value = JSON.stringify(payload);
    };

    ExcelImport.prototype.clearData = function () {
        if (this.hiddenInput) {
            this.hiddenInput.value = "";
        }
    };

    ExcelImport.prototype.summary = function (valid, total) {
        if (!total) {
            this.summaryBox.style.display = "none";
            return;
        }
        this.summaryBox.style.display = "block";
        if (valid === total) {
            this.summaryBox.className = "excel-import-summary ok";
            this.summaryBox.textContent = this.msg("rowsValid", valid, total);
        } else {
            this.summaryBox.className = "excel-import-summary";
            this.summaryBox.textContent = this.msg("rowsValid", valid, total);
        }
    };

    /**
     * Renders the preview table. Small tables render in a single pass; larger ones are built
     * incrementally -- CHUNK rows per animation frame -- so parsing thousands of rows does not
     * freeze the UI and a determinate progress bar can advance. `done` runs once the last chunk
     * is in the DOM (or immediately when the preview is hidden via config).
     */
    ExcelImport.prototype.renderPreview = function (rows, badCells, rowDup, rowBad, done, display) {
        if (!this.previewBox) { if (done) { done(); } return; } // preview hidden via config
        badCells = badCells || {};
        rowDup = rowDup || {};
        rowBad = rowBad || {};
        var self = this;
        var maxH = parseInt(this.config.previewHeight, 10) || 400;
        var headers = this.previewHeaders;

        // Supersede any preview render still streaming in from a previous file/parse.
        if (this._renderToken) { this._renderToken.cancelled = true; }
        var token = this._renderToken = { cancelled: false };

        display = display || rows.map(function (row, i) { return { row: row, index: i }; });
        if (!display.length) {
            this.previewBox.style.display = "none";
            this.previewBox.innerHTML = "";
            if (done) { done(); }
            return;
        }

        var thead = "<tr><th class='excel-import-rownum'>#</th>" +
            headers.map(function (h) { return "<th>" + escapeHtml(h) + "</th>"; }).join("") + "</tr>";

        // Markup for a single data row.
        function rowHtml(pos) {
            var row = display[pos].row, i = display[pos].index;
            var isIgnored = i < 0;
            var cls = isIgnored ? "ei-row-ignored" : rowBad[i] ? "ei-row-bad" : (rowDup[i] ? "ei-row-dup" : "");
            var flags = badCells[i] || {};
            var rowChips = rowDup[i] ? chipHtml("dup", { label: self.msg("chipDuplicate"), title: "" }) : "";
            if (isIgnored) { rowChips = chipHtml("ignored", { label: self.msg("chipIgnored"), title: "" }); }
            Object.keys(flags).forEach(function (h) {
                if (headers.indexOf(h) < 0) { rowChips += chipHtml("bad", flags[h]); }
            });
            var tds = headers.map(function (h, idx) {
                var f = flags[h];
                var attrs = f ? " class='ei-cell-bad' title='" + escapeHtml(f.title) + "'" : "";
                var chip = (f ? chipHtml("bad", f) : "") + (idx === 0 ? rowChips : "");
                return "<td" + attrs + ">" + escapeHtml(self.cell(row, h)) + chip + "</td>";
            }).join("");
            return "<tr class='" + cls + "'><td class='excel-import-rownum'>" + (isIgnored ? "&ndash;" : i + 1) + "</td>" + tds + "</tr>";
        }

        this.previewBox.style.display = "block";
        var n = display.length;
        var CHUNK = 200;

        // Small tables: one synchronous pass (no chunk/progress overhead or flicker).
        if (n <= CHUNK) {
            var all = "";
            for (var i = 0; i < n; i++) { all += rowHtml(i); }
            this.previewBox.innerHTML =
                "<div class='ei-scroll' style='max-height:" + maxH + "px'>" +
                "<table><thead>" + thead + "</thead><tbody>" + all + "</tbody></table></div>";
            if (done) { done(); }
            return;
        }

        // Large tables: build the shell, then append rows chunk-by-chunk across frames.
        this.previewBox.innerHTML =
            "<div class='ei-scroll' style='max-height:" + maxH + "px'>" +
            "<table><thead>" + thead + "</thead><tbody></tbody></table></div>";
        var tbody = this.previewBox.querySelector("tbody");
        var idx = 0;

        function step() {
            if (token.cancelled) { return; }
            var end = Math.min(idx + CHUNK, n);
            var html = "";
            for (; idx < end; idx++) { html += rowHtml(idx); }
            tbody.insertAdjacentHTML("beforeend", html);
            if (idx < n) {
                self.showProgressBar(self.msg("rendering", idx, n), idx, n);
                if (window.requestAnimationFrame) { requestAnimationFrame(step); }
                else { setTimeout(step, 0); }
            } else if (done) {
                done();
            }
        }

        this.showProgressBar(this.msg("rendering", 0, n), 0, n);
        if (window.requestAnimationFrame) { requestAnimationFrame(step); }
        else { setTimeout(step, 0); }
    };

    ExcelImport.prototype.showError = function (errors, warn) {
        if (!this.errorBox) { return; }
        var html = "";
        if (errors.length === 1) {
            html = escapeHtml(errors[0]);
        } else {
            html = "<ul>" +
                errors.map(function (e) { return "<li>" + escapeHtml(e) + "</li>"; }).join("") + "</ul>";
        }
        this.errorBox.innerHTML = html;
        // In skip-invalid mode the listed issues are non-blocking (those rows are dropped, the rest
        // imported), so render them as a warning rather than a blocking error.
        this.errorBox.className = warn ? "excel-import-error warn" : "excel-import-error";
        this.errorBox.style.display = "block";
    };

    /** Summary for skip-invalid mode: "{valid} / {total} rows will be imported ({skipped} skipped)". */
    ExcelImport.prototype.summaryWillImport = function (valid, total, skipped) {
        this.summaryBox.style.display = "block";
        this.summaryBox.className = "excel-import-summary warn";
        this.summaryBox.textContent = this.msg("willImport", valid, total, skipped);
    };

    /** Show/hide the rejected-rows report button (only in skip-invalid mode with the report enabled). */
    ExcelImport.prototype.showReportButton = function (show) {
        if (!this.reportBox) { return; }
        this.reportBox.style.display = (show && this.skipInvalid && this.errorReport) ? "block" : "none";
    };

    /**
     * Build and download an .xlsx report of the rejected rows: the original columns plus a trailing
     * "Reason" column, one row per skipped row. Uses the already-loaded SheetJS (XLSX) so no extra
     * dependency is needed.
     */
    ExcelImport.prototype.generateReport = function () {
        if (!this.skippedRows || !this.skippedRows.length || typeof XLSX === "undefined") { return; }
        var self = this;
        var aoa = [["#"].concat(this.headers, [this.msg("reportReason")])];
        this.skippedRows.forEach(function (item) {
            var line = [item.num];
            self.headers.forEach(function (h) { line.push(self.cell(item.row, h)); });
            line.push(item.reason);
            aoa.push(line);
        });
        var ws = XLSX.utils.aoa_to_sheet(aoa);
        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Rejected");
        XLSX.writeFile(wb, "rejected-rows.xlsx");
    };

    ExcelImport.prototype.hideError = function () {
        if (!this.errorBox) { return; }
        this.errorBox.style.display = "none";
        this.errorBox.innerHTML = "";
    };

    //
    // ---- Type coercion & cleansing (mirrors ExcelImport.coerce on the server) ----
    //

    var TRUE_TOKENS = ["true", "1", "yes", "y", "oui", "o", "vrai", "x", "on"];
    var FALSE_TOKENS = ["false", "0", "no", "n", "non", "faux", "off"];

    /** Apply a single column's rule (default value, then type coercion) to a raw cell value. */
    function coerceValue(raw, rule) {
        var v = raw == null ? "" : String(raw);
        if (!v && rule.defaultValue) { v = String(rule.defaultValue); }
        if (!v) { return v; }
        switch ((rule.type || "").toLowerCase()) {
            case "number": return coerceNumber(v);
            case "date": return coerceDate(v, rule.dateFormat);
            case "boolean": return coerceBoolean(v);
            default: return v;
        }
    }

    /** "1,234.50" -> "1234.5"; best-effort, returns the original when unparseable. */
    function coerceNumber(v) {
        var s = String(v).trim().replace(/[^0-9,.\-]/g, "");
        if (!s || s === "-") { return v; }
        var hasComma = s.indexOf(",") >= 0, hasDot = s.indexOf(".") >= 0;
        if (hasComma && hasDot) {
            if (s.lastIndexOf(",") > s.lastIndexOf(".")) {
                s = s.replace(/\./g, "").replace(",", ".");
            } else {
                s = s.replace(/,/g, "");
            }
        } else if (hasComma) {
            // Lone comma: grouped thousands (1,000 / 1,234,567) vs. decimal separator (12,5).
            if (/^-?\d{1,3}(,\d{3})+$/.test(s)) { s = s.replace(/,/g, ""); }
            else { s = s.replace(",", "."); }
        }
        var n = Number(s);
        if (isNaN(n)) { return v; }
        return String(n);
    }

    function coerceBoolean(v) {
        var s = String(v).trim().toLowerCase();
        if (TRUE_TOKENS.indexOf(s) >= 0) { return "true"; }
        if (FALSE_TOKENS.indexOf(s) >= 0) { return "false"; }
        return v;
    }

    var ISO_DATE = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/;
    var DMY_DATE = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})(?:[ T](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/;

    /** Excel serial / ISO / day-first date -> parts, or null when unrecognised. */
    function parseDateParts(value) {
        var s = String(value == null ? "" : value).trim();
        if (!s) { return null; }
        if (/^\d+(\.\d+)?$/.test(s)) {
            var serial = parseFloat(s);
            if (serial > 0 && serial < 2958466) {
                var d = new Date(Math.round((serial - 25569) * 86400000));
                return { y: d.getUTCFullYear(), mo: d.getUTCMonth() + 1, d: d.getUTCDate(),
                         h: d.getUTCHours(), mi: d.getUTCMinutes(), s: d.getUTCSeconds() };
            }
        }
        var m = s.match(ISO_DATE);
        if (m) {
            return { y: +m[1], mo: +m[2], d: +m[3], h: +(m[4] || 0), mi: +(m[5] || 0), s: +(m[6] || 0) };
        }
        m = s.match(DMY_DATE);
        if (m) {
            var yy = +m[3]; if (yy < 100) { yy += 2000; }
            return { y: yy, mo: +m[2], d: +m[1], h: +(m[4] || 0), mi: +(m[5] || 0), s: +(m[6] || 0) };
        }
        return null;
    }

    function coerceDate(v, fmt) {
        var p = parseDateParts(v);
        if (!p) { return v; }
        var f = (fmt && String(fmt).trim()) ? String(fmt).trim() : "yyyy-MM-dd";
        return f.replace(/yyyy/g, pad(p.y, 4))
                .replace(/MM/g, pad(p.mo, 2))
                .replace(/dd/g, pad(p.d, 2))
                .replace(/HH/g, pad(p.h, 2))
                .replace(/mm/g, pad(p.mi, 2))
                .replace(/ss/g, pad(p.s, 2));
    }

    function pad(n, width) {
        var s = String(n);
        while (s.length < width) { s = "0" + s; }
        return s;
    }

    //
    // ---- Per-column value validation (mirrors ExcelImport.validateCell on the server) ----
    //
    // Runs after coercion on the already-cleansed value. Best-effort like coercion: a value that
    // cannot be parsed for a min/max comparison is not flagged (use a regex pattern to enforce a
    // strict format). Checked in order: allowed values, min/max range, regex pattern.

    /** @return the failing rule ("allowed"/"range"/"pattern"), or null when the value passes. */
    function validateValue(v, rule, caseSensitive) {
        var s = String(v).trim();
        if (rule.allowed && rule.allowed.length) {
            var ok = rule.allowed.some(function (a) {
                return caseSensitive ? (String(a) === s) : (String(a).toLowerCase() === s.toLowerCase());
            });
            if (!ok) { return "allowed"; }
        }
        if ((rule.min != null && rule.min !== "") || (rule.max != null && rule.max !== "")) {
            if (outOfRange(s, rule)) { return "range"; }
        }
        if (rule.pattern) {
            try {
                if (!new RegExp(rule.pattern).test(s)) { return "pattern"; }
            } catch (e) { /* invalid configured regex: skip */ }
        }
        return null;
    }

    /** Range check for number/date typed columns; returns false (passes) for any other type. */
    function outOfRange(s, rule) {
        var type = (rule.type || "").toLowerCase();
        var val, min, max;
        if (type === "date") {
            val = dateToMillis(s);
            if (val == null) { return false; }
            min = (rule.min != null && rule.min !== "") ? dateToMillis(rule.min) : null;
            max = (rule.max != null && rule.max !== "") ? dateToMillis(rule.max) : null;
        } else if (type === "number") {
            val = toNumber(s);
            if (val == null) { return false; }
            min = (rule.min != null && rule.min !== "") ? toNumber(rule.min) : null;
            max = (rule.max != null && rule.max !== "") ? toNumber(rule.max) : null;
        } else {
            return false;
        }
        if (min != null && val < min) { return true; }
        if (max != null && val > max) { return true; }
        return false;
    }

    /** Parse a (possibly grouped/European) number string to a Number, or null when unparseable. */
    function toNumber(v) {
        var n = Number(coerceNumber(String(v)));
        return isNaN(n) ? null : n;
    }

    /** Parse an Excel serial / ISO / day-first date to a comparable UTC millisecond value, or null. */
    function dateToMillis(v) {
        var p = parseDateParts(v);
        if (!p) { return null; }
        return Date.UTC(p.y, p.mo - 1, p.d, p.h, p.mi, p.s);
    }

    function chipHtml(kind, f) {
        var title = f.title ? " title='" + escapeHtml(f.title) + "'" : "";
        return " <span class='excel-import-chip " + kind + "'" + title + ">" + escapeHtml(f.label) + "</span>";
    }

    function escapeHtml(s) {
        if (s == null) { return ""; }
        return String(s)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;")
            .replace(/'/g, "&#39;");
    }

    //
    // ---- CSV parsing helpers (custom delimiter / quote character) ----
    //

    /** Resolve the configured CSV delimiter to a single character; "" means auto-detect. */
    function resolveDelimiter(cfg) {
        var d = cfg == null ? "" : String(cfg);
        if (d === "\\t" || d.toLowerCase() === "tab") { return "\t"; }
        return d.length ? d.charAt(0) : "";
    }

    /** Resolve the configured CSV quote character to a single character; "" means the default ("). */
    function resolveQuote(cfg) {
        var q = cfg == null ? "" : String(cfg);
        return q.length ? q.charAt(0) : "";
    }

    /** Best-effort delimiter guess from the first line: the most frequent of , ; tab |. */
    function guessDelimiter(text) {
        var nl = text.search(/[\r\n]/);
        var line = nl >= 0 ? text.slice(0, nl) : text;
        var best = ",", bestCount = -1;
        [",", ";", "\t", "|"].forEach(function (d) {
            var count = line.split(d).length - 1;
            if (count > bestCount) { bestCount = count; best = d; }
        });
        return best;
    }

    /** Decode a file ArrayBuffer to text (UTF-8, BOM stripped), with a latin1 fallback. */
    function decodeText(buffer) {
        var text;
        try {
            text = new TextDecoder("utf-8").decode(new Uint8Array(buffer));
        } catch (e) {
            var bytes = new Uint8Array(buffer);
            text = "";
            for (var i = 0; i < bytes.length; i++) { text += String.fromCharCode(bytes[i]); }
        }
        if (text.charCodeAt(0) === 0xFEFF) { text = text.slice(1); }
        return text;
    }

    /** Append a row to the accumulator unless every one of its cells is blank. */
    function pushRow(rows, row) {
        for (var i = 0; i < row.length; i++) {
            if (String(row[i]).trim() !== "") { rows.push(row); return; }
        }
    }

    /**
     * Tokenise delimited text into an array of row arrays, honouring the given delimiter and quote
     * character (RFC 4180 style: a quote opens a field only at its start, and a doubled quote inside
     * a quoted field is a literal quote). Fully blank rows are dropped.
     */
    function parseDelimited(text, delim, quote) {
        var rows = [], row = [], field = "", inQuotes = false, i = 0, n = text.length;
        while (i < n) {
            var c = text.charAt(i);
            if (inQuotes) {
                if (c === quote) {
                    if (text.charAt(i + 1) === quote) { field += quote; i += 2; continue; }
                    inQuotes = false; i++; continue;
                }
                field += c; i++; continue;
            }
            if (c === quote && field === "") { inQuotes = true; i++; continue; }
            if (c === delim) { row.push(field); field = ""; i++; continue; }
            if (c === "\r") {
                row.push(field); field = ""; pushRow(rows, row); row = [];
                i += (text.charAt(i + 1) === "\n") ? 2 : 1; continue;
            }
            if (c === "\n") { row.push(field); field = ""; pushRow(rows, row); row = []; i++; continue; }
            field += c; i++;
        }
        if (field !== "" || row.length) { row.push(field); pushRow(rows, row); }
        return rows;
    }

    window.initExcelImport = function (config) {
        var instance = new ExcelImport(config);
        instance.init();
        return instance;
    };
})();
