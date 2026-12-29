package org.joget.plugin.melkart;

import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collection;
import java.util.Collections;
import java.util.HashMap;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Map;
import java.util.Properties;
import java.util.Set;
import java.util.TreeMap;

import org.joget.apps.app.model.AppDefinition;
import org.joget.apps.app.service.AppPluginUtil;
import org.joget.apps.app.service.AppService;
import org.joget.apps.app.service.AppUtil;
import org.joget.apps.form.dao.FormDataDao;
import org.joget.apps.form.model.Element;
import org.joget.apps.form.model.Form;
import org.joget.apps.form.model.FormBinder;
import org.joget.apps.form.model.FormBuilderPalette;
import org.joget.apps.form.model.FormBuilderPaletteElement;
import org.joget.apps.form.model.FormContainer;
import org.joget.apps.form.model.FormData;
import org.joget.apps.form.model.FormLoadBinder;
import org.joget.apps.form.model.FormRow;
import org.joget.apps.form.model.FormRowSet;
import org.joget.apps.form.model.FormStoreBinder;
import org.joget.apps.form.service.FormUtil;
import org.joget.commons.util.LogUtil;
import org.json.JSONArray;
import org.json.JSONObject;

/**
 * Excel Import form element.
 *
 * <p>Renders a self-contained Excel import widget (own drop zone + client side preview,
 * parsed with a bundled copy of SheetJS/xlsx). The validated rows are written, keyed by
 * Excel header, into a hidden field as a JSON array.</p>
 *
 * <p>Persistence is delegated to a companion {@link ExcelImportBinder} (a real
 * {@link FormBinder}) which this element supplies through {@link #getStoreBinder()} /
 * {@link #getLoadBinder()}: on submit every Excel row is stored as one record in a configurable
 * target form/table (multi-row), each linked to the current submission via a configurable parent
 * foreign-key column. The binder is a separate class because Joget's {@code Element} and
 * {@code FormBinder} are distinct (sibling) types and a single class cannot be both. The
 * front-end validation (required headers, required cells across columns, composite duplicate
 * key across columns) is mirrored server-side in {@link #selfValidate(FormData)} and blocks
 * the submission on any error.</p>
 */
public class ExcelImport extends Element implements FormBuilderPaletteElement, FormContainer, org.joget.plugin.base.PluginWebSupport {

    private static final String RESOURCE_VERSION = Long.toString(System.currentTimeMillis());

    public static final String MESSAGES_PATH = "messages/ExcelImport";

    @Override
    public String getClassName() {
        return getClass().getName();
    }

    @Override
    public String getName() {
        return "Excel Import";
    }

    @Override
    public String getLabel() {
        return AppPluginUtil.getMessage("ExcelImport.pluginLabel", getClassName(), MESSAGES_PATH);
    }

    @Override
    public String getDescription() {
        return AppPluginUtil.getMessage("ExcelImport.pluginDesc", getClassName(), MESSAGES_PATH);
    }

    @Override
    public String getVersion() {
        try {
            Properties props = new Properties();
            try (InputStream is = getClass().getResourceAsStream(
                    "/META-INF/maven/org.joget.plugin.melkart/excel-import/pom.properties")) {
                if (is != null) {
                    props.load(is);
                    return props.getProperty("version");
                }
            }
        } catch (IOException e) {
            LogUtil.warn(getClassName(), "Error getting version from pom.properties file : " + e.getMessage());
        }
        return "1.0-SNAPSHOT";
    }

    @Override
    public String getPropertyOptions() {
        return AppUtil.readPluginResource(getClassName(), "/properties/ExcelImport.json", null, true, MESSAGES_PATH);
    }

    //
    // ---- Form builder palette ----
    //

    @Override
    public String getFormBuilderTemplate() {
        return "<div style='border: 2px dashed #667eea;padding: 20px;text-align: center;border-radius: 10px;color:#667eea;'>"
                + "<i class=\"fas fa-file-excel\"></i> Excel Import</div>";
    }

    @Override
    public String getFormBuilderCategory() {
        return FormBuilderPalette.CATEGORY_CUSTOM;
    }

    @Override
    public String getFormBuilderIcon() {
        return "<i class=\"fas fa-file-excel\"></i>";
    }

    @Override
    public int getFormBuilderPosition() {
        return 100;
    }

    //
    // ---- Supply the companion binder (a real FormBinder) ----
    //
    // The element cannot be its own binder: Element and FormBinder are sibling types, so the
    // runtime cast "(FormBinder) element.getStoreBinder()" would throw ClassCastException.
    // Instead we hand back a cached ExcelImportBinder instance. It is cached (via the inherited
    // store/load binder fields) because Joget keys the formatData() row set by the exact binder
    // instance returned here and later looks it up again to invoke store().

    @Override
    public FormStoreBinder getStoreBinder() {
        FormStoreBinder binder = super.getStoreBinder();
        if (binder == null) {
            ExcelImportBinder excelBinder = new ExcelImportBinder();
            excelBinder.setElement(this);
            setStoreBinder(excelBinder);
            binder = excelBinder;
        }
        return binder;
    }

    @Override
    public FormLoadBinder getLoadBinder() {
        FormLoadBinder binder = super.getLoadBinder();
        if (binder == null) {
            ExcelImportBinder excelBinder = new ExcelImportBinder();
            excelBinder.setElement(this);
            setLoadBinder(excelBinder);
            binder = excelBinder;
        }
        return binder;
    }

    //
    // ---- Rendering ----
    //

    @Override
    public String renderTemplate(FormData formData, Map dataModel) {
        String template = "ExcelImport.ftl";

        String parentValue = resolveParentValue(formData);

        // Current value: prefer a submitted (or failed-validation reload) value, otherwise
        // rebuild it from the existing child records so an edit/no-change re-submit is a no-op.
        String value = FormUtil.getElementPropertyValue(this, formData);
        if ((value == null || value.trim().isEmpty())) {
            String primaryKey = formData != null ? formData.getPrimaryKeyValue() : null;
            if (primaryKey != null && !primaryKey.isEmpty()) {
                value = loadExistingAsJson(primaryKey, formData);
            }
        }
        if (value == null) {
            value = "";
        }

        dataModel.put("value", value);
        dataModel.put("parentCarrierName", getParentCarrierName());
        dataModel.put("resolvedParentValue", parentValue != null ? parentValue : "");
        dataModel.put("fileNameCarrierName", getFileNameCarrierName());
        dataModel.put("fileName", resolveFileName(formData));
        dataModel.put("jsConfig", buildClientConfig(formData));
        dataModel.put("resourceVersion", RESOURCE_VERSION);
        dataModel.put("dropzoneText", defaultStr(getPropertyString("dropzoneText"),
                AppPluginUtil.getMessage("ExcelImport.dropzoneTextDefault", getClassName(), MESSAGES_PATH)));
        dataModel.put("removeText", msg("ExcelImport.remove"));

        return FormUtil.generateElementHtml(this, formData, template, dataModel);
    }

    /**
     * Builds the JSON config consumed by excel-import-lib.js.
     */
    protected String buildClientConfig(FormData formData) {
        JSONObject cfg = new JSONObject();
        try {
            List<Map<String, String>> columns = getColumns();

            JSONArray headers = new JSONArray();
            JSONArray previewHeaders = new JSONArray();
            JSONObject mapping = new JSONObject();
            JSONArray requiredColumns = new JSONArray();
            JSONArray uniqueColumns = new JSONArray();
            JSONArray optionalHeaders = new JSONArray();
            JSONArray ignoreIfEmpty = new JSONArray();
            JSONObject coercion = new JSONObject();
            JSONObject validation = new JSONObject();
            JSONObject references = new JSONObject();
            for (Map<String, String> col : columns) {
                String header = col.get("excelHeader");
                headers.put(header);
                if (!"true".equalsIgnoreCase(col.get("hideInPreview"))) {
                    previewHeaders.put(header);
                }
                mapping.put(header, col.get("fieldId"));
                if ("true".equalsIgnoreCase(col.get("required"))) {
                    requiredColumns.put(header);
                }
                if ("true".equalsIgnoreCase(col.get("uniqueKey"))) {
                    uniqueColumns.put(header);
                }
                if ("true".equalsIgnoreCase(col.get("ignoreIfEmpty"))) {
                    ignoreIfEmpty.put(header);
                }
                if (isAutoId(col)) {
                    optionalHeaders.put(header);
                }
                JSONObject rule = coercionRule(col);
                if (rule != null) {
                    coercion.put(header, rule);
                }
                JSONObject vrule = validationRule(col);
                if (vrule != null) {
                    validation.put(header, vrule);
                }
                if (isDirectory(col)) {
                    JSONObject ref = new JSONObject();
                    ref.put("type", "directory");
                    ref.put("entryType", defaultStr(col.get("dirType"), "user"));
                    references.put(header, ref);
                } else if (isReference(col)) {
                    JSONObject ref = new JSONObject();
                    ref.put("type", "reference");
                    ref.put("table", stripTablePrefix(col.get("refTable")));
                    ref.put("matchField", col.get("refMatchColumn"));
                    ref.put("storedField", defaultStr(col.get("refReturnColumn"), "id").trim());
                    references.put(header, ref);
                }
            }

            cfg.put("elementId", getPropertyString("id"));
            cfg.put("headers", headers);
            cfg.put("previewHeaders", previewHeaders);
            cfg.put("mapping", mapping);
            cfg.put("requiredColumns", requiredColumns);
            cfg.put("uniqueColumns", uniqueColumns);
            cfg.put("optionalHeaders", optionalHeaders);
            cfg.put("ignoreIfEmpty", ignoreIfEmpty);
            cfg.put("ignoreRule", defaultStr(getPropertyString("ignoreRowsRule"), "any"));
            cfg.put("hideIgnored", "true".equalsIgnoreCase(getPropertyString("hideIgnoredRows")));
            cfg.put("coercion", coercion);
            cfg.put("validation", validation);
            cfg.put("references", references);
            cfg.put("caseSensitive", "true".equalsIgnoreCase(getPropertyString("caseSensitiveHeaders")));
            // CSV parsing overrides (ignored for .xlsx/.xls). Empty delimiter = auto-detect;
            // empty quote = the default double-quote.
            cfg.put("csvDelimiter", getPropertyStringOrDefault("csvDelimiter", ""));
            cfg.put("csvQuote", getPropertyStringOrDefault("csvQuote", ""));
            cfg.put("required", "true".equalsIgnoreCase(getPropertyString("required")));
            cfg.put("maxFileSizeMB", parseDouble(getPropertyString("maxFileSizeMB"), 5));
            cfg.put("minRows", getRowLimit("minRows"));
            cfg.put("maxRows", getRowLimit("maxRows"));
            cfg.put("previewHeight", defaultStr(getPropertyString("previewHeight"), "400"));
            cfg.put("showPreview", !"true".equalsIgnoreCase(getPropertyString("hidePreview")));
            // Skip-invalid mode: import valid rows and report the rejected ones instead of blocking.
            cfg.put("skipInvalid", isSkipInvalid());
            cfg.put("errorReport", "true".equalsIgnoreCase(getPropertyStringOrDefault("errorReportDownload", "true")));

            // Localised messages shared with the client (overridable per element).
            JSONObject messages = new JSONObject();
            messages.put("missingHeaders", customMsg("msgMissingHeaders", "ExcelImport.err.missingHeaders"));
            messages.put("requiredCell", customMsg("msgRequiredCell", "ExcelImport.err.requiredCell"));
            messages.put("duplicate", customMsg("msgDuplicate", "ExcelImport.err.duplicate"));
            messages.put("pattern", customMsg("msgPattern", "ExcelImport.err.pattern"));
            messages.put("range", customMsg("msgRange", "ExcelImport.err.range"));
            messages.put("notAllowed", customMsg("msgNotAllowed", "ExcelImport.err.notAllowed"));
            messages.put("minRows", customMsg("msgMinRows", "ExcelImport.err.minRows"));
            messages.put("maxRows", customMsg("msgMaxRows", "ExcelImport.err.maxRows"));
            messages.put("emptyFile", customMsg("msgEmptyFile", "ExcelImport.err.emptyFile"));
            messages.put("readError", customMsg("msgReadError", "ExcelImport.err.readError"));
            messages.put("fileTooLarge", customMsg("msgFileTooLarge", "ExcelImport.err.fileTooLarge"));
            messages.put("rowsValid", customMsg("msgRowsValid", "ExcelImport.info.rowsValid"));
            messages.put("parsing", customMsg("msgParsing", "ExcelImport.info.parsing"));
            messages.put("rendering", customMsg("msgRendering", "ExcelImport.info.rendering"));
            messages.put("willImport", customMsg("msgWillImport", "ExcelImport.info.willImport"));
            messages.put("reportButton", customMsg("msgReportButton", "ExcelImport.report.button"));
            messages.put("reportReason", customMsg("msgReportReason", "ExcelImport.report.reason"));
            messages.put("scriptRows", customMsg("msgScriptRows", "ExcelImport.err.scriptRows"));
            messages.put("chipRequired", customMsg("msgChipRequired", "ExcelImport.chip.required"));
            messages.put("chipInvalid", customMsg("msgChipInvalid", "ExcelImport.chip.invalid"));
            messages.put("chipDuplicate", customMsg("msgChipDuplicate", "ExcelImport.chip.duplicate"));
            messages.put("chipIgnored", customMsg("msgChipIgnored", "ExcelImport.chip.ignored"));
            messages.put("rowsIgnored", customMsg("msgRowsIgnored", "ExcelImport.info.rowsIgnored"));
            messages.put("refNotFound", customMsg("msgRefNotFound", "ExcelImport.err.refNotFound"));
            messages.put("refAmbiguous", customMsg("msgRefAmbiguous", "ExcelImport.err.refAmbiguous"));
            messages.put("existingDuplicate", customMsg("msgExistingDuplicate", "ExcelImport.err.existingDuplicate"));
            cfg.put("messages", messages);
            cfg.put("checkExistingDuplicates", "true".equalsIgnoreCase(getPropertyString("checkExistingDuplicates")));
            if (references.length() > 0) {
                String sample = sampleServiceUrl();
                if (sample != null) {
                    cfg.put("sampleUrl", sample);
                }
            }

            if (formData != null && formData.getRequestParameter(FormUtil.getElementParameterName(this)) != null) {
                ScriptResult sr = getScriptResult(formData);
                if (sr != null && !sr.isEmpty()) {
                    cfg.put("scriptErrors", sr.toJson());
                }
            }
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error building client config");
        }
        return cfg.toString();
    }

    //
    // ---- Valid reference values for test tools (PluginWebSupport) ----
    //

    private static final int SAMPLE_SIZE = 5;

    protected Form ownForm() {
        Element e = getParent();
        while (e != null && !(e instanceof Form)) {
            e = e.getParent();
        }
        return (Form) e;
    }

    protected static String[] nonceAttributes(AppDefinition appDef, String formId, String elementId) {
        return new String[]{"ExcelImportSample", appDef.getAppId(), appDef.getVersion().toString(), formId, elementId};
    }

    protected String sampleServiceUrl() {
        AppDefinition appDef = AppUtil.getCurrentAppDefinition();
        Form form = ownForm();
        String formId = form != null ? form.getPropertyString("id") : "";
        String elementId = getPropertyString("id");
        if (appDef == null || formId.isEmpty() || elementId.isEmpty()) {
            return null;
        }
        String nonce = org.joget.commons.util.SecurityUtil.generateNonce(nonceAttributes(appDef, formId, elementId), 12);
        try {
            return AppUtil.getRequestContextPath() + "/web/json/app/" + appDef.getAppId() + "/" + appDef.getVersion() + "/plugin/" + getClassName()
                    + "/service?action=refValues&formId=" + java.net.URLEncoder.encode(formId, "UTF-8")
                    + "&elementId=" + java.net.URLEncoder.encode(elementId, "UTF-8")
                    + "&_nonce=" + java.net.URLEncoder.encode(nonce, "UTF-8");
        } catch (java.io.UnsupportedEncodingException e) {
            return null;
        }
    }

    @Override
    public void webService(javax.servlet.http.HttpServletRequest request, javax.servlet.http.HttpServletResponse response)
            throws javax.servlet.ServletException, IOException {
        AppDefinition appDef = AppUtil.getCurrentAppDefinition();
        String formId = defaultStr(request.getParameter("formId"), "");
        String elementId = defaultStr(request.getParameter("elementId"), "");
        if (appDef == null || !"refValues".equals(request.getParameter("action"))
                || !org.joget.commons.util.SecurityUtil.verifyNonce(request.getParameter("_nonce"), nonceAttributes(appDef, formId, elementId))) {
            response.sendError(javax.servlet.http.HttpServletResponse.SC_FORBIDDEN);
            return;
        }
        org.joget.apps.app.dao.FormDefinitionDao dao = (org.joget.apps.app.dao.FormDefinitionDao)
                AppUtil.getApplicationContext().getBean("formDefinitionDao");
        org.joget.apps.app.model.FormDefinition def = dao.loadById(formId, appDef);
        org.joget.apps.form.service.FormService fs = (org.joget.apps.form.service.FormService)
                AppUtil.getApplicationContext().getBean("formService");
        Element root = def != null ? fs.createElementFromJson(def.getJson()) : null;
        Element el = root != null ? FormUtil.findElement(elementId, root, new FormData()) : null;
        if (!(el instanceof ExcelImport)) {
            response.sendError(javax.servlet.http.HttpServletResponse.SC_NOT_FOUND);
            return;
        }
        response.setContentType("application/json; charset=UTF-8");
        response.getWriter().write(((ExcelImport) el).sampleReferences().toString());
    }

    /** A few values each reference / directory column accepts: the same table, field and filter as the import. */
    protected JSONObject sampleReferences() {
        JSONObject out = new JSONObject();
        for (Map<String, String> col : getColumns()) {
            if (!isReference(col)) {
                continue;
            }
            List<String> values = isDirectory(col) ? sampleDirectory(col) : sampleTable(col);
            out.put(col.get("excelHeader"), new JSONArray(values));
        }
        return out;
    }

    protected List<String> sampleTable(Map<String, String> col) {
        List<String> out = new ArrayList<String>();
        String table = stripTablePrefix(col.get("refTable"));
        String match = col.get("refMatchColumn");
        String ret = defaultStr(col.get("refReturnColumn"), "id").trim();
        String filter = col.get("refFilter").trim();
        if (table == null || !SQL_IDENT.matcher(table).matches() || !SQL_IDENT.matcher(ret).matches()
                || (!match.isEmpty() && !SQL_IDENT.matcher(match).matches())) {
            return out;
        }
        String shown = match.isEmpty() || !col.get("refExtraMatch").trim().isEmpty() ? ret : match;
        String sql = "SELECT " + dbColumn(ret) + ", " + dbColumn(shown) + " FROM app_fd_" + table
                + (filter.isEmpty() ? "" : " WHERE " + filter);
        javax.sql.DataSource ds = (javax.sql.DataSource) AppUtil.getApplicationContext().getBean("setupDataSource");
        try (java.sql.Connection con = ds.getConnection(); java.sql.PreparedStatement ps = con.prepareStatement(sql)) {
            ps.setMaxRows(SAMPLE_SIZE * 4);
            try (java.sql.ResultSet rs = ps.executeQuery()) {
                while (rs.next() && out.size() < SAMPLE_SIZE) {
                    List<String> c = refCandidates(rs.getString(1), rs.getString(2));
                    String label = c.size() > 1 ? c.get(1) : c.get(0);
                    if (label != null && !label.trim().isEmpty() && !out.contains(label.trim())) {
                        out.add(label.trim());
                    }
                }
            }
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Reference sample failed: " + sql);
        }
        return out;
    }

    protected List<String> sampleDirectory(Map<String, String> col) {
        List<String> out = new ArrayList<String>();
        try {
            String username = ((org.joget.workflow.model.service.WorkflowUserManager) AppUtil.getApplicationContext()
                    .getBean("workflowUserManager")).getCurrentUsername();
            org.joget.directory.model.service.DirectoryManager dm = (org.joget.directory.model.service.DirectoryManager)
                    AppUtil.getApplicationContext().getBean("directoryManager");
            String kind = defaultStr(col.get("dirType"), "user");
            if ("group".equalsIgnoreCase(kind)) {
                Collection<org.joget.directory.model.Group> groups = dm.getGroupByUsername(username);
                if (groups != null) {
                    for (org.joget.directory.model.Group g : groups) {
                        if (out.size() < SAMPLE_SIZE) {
                            out.add(g.getId());
                        }
                    }
                }
            } else if ("department".equalsIgnoreCase(kind)) {
                for (org.joget.directory.model.Department d : dm.getDepartmentList()) {
                    if (out.size() < SAMPLE_SIZE) {
                        out.add(d.getId());
                    }
                }
            } else if (username != null && !"roleAnonymous".equals(username)) {
                out.add(username);
            }
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Directory sample failed for column " + col.get("excelHeader"));
        }
        return out;
    }

    //
    // ---- Element data (rows handed to the store binder) ----
    //

    @Override
    public FormRowSet formatData(FormData formData) {
        FormRowSet rowSet = new FormRowSet();
        rowSet.setMultiRow(true);

        String value = FormUtil.getElementPropertyValue(this, formData);
        if (value == null || value.trim().isEmpty()) {
            return rowSet;
        }

        List<Map<String, String>> columns = getColumns();
        boolean caseSensitive = "true".equalsIgnoreCase(getPropertyString("caseSensitiveHeaders"));

        try {
            JSONArray arr = new JSONArray(value);
            // In skip-invalid mode, only the valid rows are stored; the invalid ones are dropped
            // here (they are reported to the user in the browser, optionally as a downloadable
            // report). Computed identically to the server-side validation checks.
            Set<Integer> skip = isSkipInvalid()
                    ? computeInvalidRowIndexes(arr, columns, caseSensitive, formData)
                    : new HashSet<Integer>();
            ScriptResult sr = getScriptResult(formData);
            AppDefinition appDef = AppUtil.getCurrentAppDefinition();
            for (int i = 0; i < arr.length(); i++) {
                if (skip.contains(i)) {
                    continue;
                }
                JSONObject obj = arr.getJSONObject(i);
                FormRow row = new FormRow();
                for (Map<String, String> col : columns) {
                    String header = col.get("excelHeader");
                    String fieldId = col.get("fieldId");
                    if (fieldId == null || fieldId.isEmpty()) {
                        continue;
                    }
                    String cell = resolvedCell(coerce(getCell(obj, header, caseSensitive), col), col, sr, i);
                    if (isAutoId(col) && cell.trim().isEmpty()) {
                        cell = nextId(col, appDef);
                    }
                    row.setProperty(fieldId, cell);
                }
                rowSet.add(row);
            }
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error parsing imported Excel JSON");
            rowSet.clear();
        }
        return rowSet;
    }

    //
    // ---- Child-record helpers (shared by the binder, validation and rendering) ----
    //

    /**
     * Rebuilds the hidden-field JSON (keyed by Excel header) from the stored child records,
     * so the preview is restored on edit and an unchanged re-submit re-stores the same data.
     */
    protected String loadExistingAsJson(String primaryKey, FormData formData) {
        try {
            FormRowSet existing = findChildRows(primaryKey, formData);
            if (existing == null || existing.isEmpty()) {
                return "";
            }
            List<Map<String, String>> columns = getColumns();
            Set<String> secondaryFields = getSecondaryFieldIds();
            Map<String, FormRow> secondaryRows = secondaryFields.isEmpty()
                    ? new HashMap<String, FormRow>() : findSecondaryRows(existing);
            JSONArray arr = new JSONArray();
            for (FormRow row : existing) {
                FormRow secondary = secondaryRows.get(row.getId());
                JSONObject obj = new JSONObject();
                for (Map<String, String> col : columns) {
                    String header = col.get("excelHeader");
                    String fieldId = col.get("fieldId");
                    String cell = secondaryFields.contains(fieldId)
                            ? (secondary != null ? secondary.getProperty(fieldId) : null)
                            : row.getProperty(fieldId);
                    obj.put(header, cell != null ? cell : "");
                }
                arr.put(obj);
            }
            return arr.toString();
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error rebuilding existing Excel rows");
            return "";
        }
    }

    /**
     * Finds the rows belonging to the current submission, scoped by the configured parent
     * column/value. Returns {@code null} when no parent link is configured (the preview cannot
     * be scoped to a single submission without one).
     */
    protected FormRowSet findChildRows(String primaryKey, FormData formData) {
        StorageTarget target = resolveStorageTarget();
        if (target == null) {
            return null;
        }
        String parentColumn = getParentColumn();
        if (parentColumn == null) {
            return null;
        }
        String parentValue = resolveParentValue(formData);
        if (parentValue == null || parentValue.isEmpty()) {
            parentValue = primaryKey;
        }
        if (parentValue == null || parentValue.isEmpty()) {
            return null;
        }
        FormDataDao formDataDao = (FormDataDao) AppUtil.getApplicationContext().getBean("formDataDao");
        return formDataDao.find(target.formDefId, target.tableName,
                " WHERE e.customProperties." + parentColumn + " = ?",
                new Object[]{parentValue}, null, null, null, null);
    }

    protected String getSecondaryForeignKey() {
        String fk = getPropertyString("secondaryForeignKey");
        return (fk == null || !SQL_IDENT.matcher(fk.trim()).matches()) ? null : fk.trim();
    }

    protected StorageTarget resolveSecondaryTarget() {
        String formDefId = getPropertyString("secondaryFormDefId");
        if (formDefId == null || formDefId.trim().isEmpty() || getSecondaryForeignKey() == null) {
            return null;
        }
        AppService appService = (AppService) AppUtil.getApplicationContext().getBean("appService");
        return new StorageTarget(formDefId.trim(), appService.getFormTableName(AppUtil.getCurrentAppDefinition(), formDefId.trim()));
    }

    protected Set<String> getSecondaryFieldIds() {
        Set<String> fields = new LinkedHashSet<String>();
        if (resolveSecondaryTarget() == null) {
            return fields;
        }
        for (Map<String, String> col : getColumns()) {
            String fieldId = col.get("fieldId");
            if ("true".equalsIgnoreCase(col.get("secondary")) && fieldId != null && !fieldId.isEmpty()
                    && !"id".equalsIgnoreCase(fieldId)) {
                fields.add(fieldId);
            }
        }
        return fields;
    }

    protected Map<String, FormRow> findSecondaryRows(FormRowSet mainRows) {
        Map<String, FormRow> result = new HashMap<String, FormRow>();
        StorageTarget target = resolveSecondaryTarget();
        if (target == null || mainRows == null || mainRows.isEmpty()) {
            return result;
        }
        String fk = getSecondaryForeignKey();
        List<String> ids = new ArrayList<String>();
        for (FormRow row : mainRows) {
            if (row.getId() != null && !row.getId().isEmpty()) {
                ids.add(row.getId());
            }
        }
        FormDataDao formDataDao = (FormDataDao) AppUtil.getApplicationContext().getBean("formDataDao");
        for (int start = 0; start < ids.size(); start += 500) {
            List<String> chunk = ids.subList(start, Math.min(start + 500, ids.size()));
            StringBuilder in = new StringBuilder();
            for (int i = 0; i < chunk.size(); i++) {
                in.append(i == 0 ? "?" : ",?");
            }
            FormRowSet found = formDataDao.find(target.formDefId, target.tableName,
                    " WHERE e.customProperties." + fk + " IN (" + in + ")", chunk.toArray(), null, null, null, null);
            if (found != null) {
                for (FormRow row : found) {
                    result.put(row.getProperty(fk), row);
                }
            }
        }
        return result;
    }

    protected void deleteSecondaryRows(FormRowSet mainRows) {
        Map<String, FormRow> rows = findSecondaryRows(mainRows);
        if (rows.isEmpty()) {
            return;
        }
        StorageTarget target = resolveSecondaryTarget();
        FormRowSet toDelete = new FormRowSet();
        toDelete.addAll(rows.values());
        FormDataDao formDataDao = (FormDataDao) AppUtil.getApplicationContext().getBean("formDataDao");
        formDataDao.delete(target.formDefId, target.tableName, toDelete);
    }

    //
    // ---- Server-side validation (mirrors the front-end, blocks submit) ----
    //

    @Override
    public Boolean selfValidate(FormData formData) {
        String fieldId = FormUtil.getElementParameterName(this);
        String value = FormUtil.getElementPropertyValue(this, formData);
        boolean required = "true".equalsIgnoreCase(getPropertyString("required"));

        boolean empty = (value == null || value.trim().isEmpty());
        if (empty) {
            if (required) {
                formData.addFormError(fieldId, customMsg("msgRequired", "ExcelImport.err.required"));
                return false;
            }
            return true;
        }

        // The browser (excel-import-lib.js) already shows the detailed, per-row breakdown for every
        // client-detectable failure (bad JSON, missing headers, empty required cells, failed value
        // rules, in-file duplicates). Re-emitting those same messages server-side is redundant and
        // hurts the UX, so for those the back-end reports a single generic "invalid data" line.
        // Server-only failures the browser cannot detect -- existing duplicates against the target
        // table -- are still reported with their own detailed, parameterized message.
        String invalidMsg = customMsg("msgInvalidData", "ExcelImport.err.invalidData");

        List<Map<String, String>> columns = getColumns();
        boolean caseSensitive = "true".equalsIgnoreCase(getPropertyString("caseSensitiveHeaders"));

        JSONArray arr;
        try {
            arr = new JSONArray(value);
        } catch (Exception e) {
            formData.addFormError(fieldId, invalidMsg);
            return false;
        }

        if (arr.length() == 0) {
            if (required) {
                formData.addFormError(fieldId, customMsg("msgRequired", "ExcelImport.err.required"));
                return false;
            }
            return true;
        }

        // 1. Header structure.
        JSONObject first = arr.optJSONObject(0);
        List<String> missingHeaders = new ArrayList<String>();
        for (Map<String, String> col : columns) {
            if (!isAutoId(col) && !hasKey(first, col.get("excelHeader"), caseSensitive)) {
                missingHeaders.add(col.get("excelHeader"));
            }
        }
        if (!missingHeaders.isEmpty()) {
            // Client-detectable structural error: the browser already names the missing headers.
            formData.addFormError(fieldId, invalidMsg);
            return false;
        }

        int minRows = getRowLimit("minRows");
        int maxRows = getRowLimit("maxRows");
        if (minRows > 0 && arr.length() < minRows) {
            formData.addFormError(fieldId, fmt(customMsg("msgMinRows", "ExcelImport.err.minRows"), minRows, arr.length()));
            return false;
        }
        if (maxRows > 0 && arr.length() > maxRows) {
            formData.addFormError(fieldId, fmt(customMsg("msgMaxRows", "ExcelImport.err.maxRows"), maxRows, arr.length()));
            return false;
        }

        // Skip-invalid mode: the structural checks above (valid JSON, present headers) still block,
        // but per-row failures below no longer block the submission -- those rows are simply dropped
        // in formatData(). The only remaining block is a "required" import that ends up with no valid
        // row at all.
        ScriptResult scriptResult = getScriptResult(formData);

        if (isSkipInvalid()) {
            if (scriptResult != null && !scriptResult.fileErrors.isEmpty()) {
                formData.addFormError(fieldId, join(scriptResult.fileErrors, "\n"));
                return false;
            }
            if (required) {
                Set<Integer> skip = computeInvalidRowIndexes(arr, columns, caseSensitive, formData);
                if (arr.length() - skip.size() <= 0) {
                    formData.addFormError(fieldId, customMsg("msgRequired", "ExcelImport.err.required"));
                    return false;
                }
            }
            return true;
        }

        // Beyond the structural checks above, run the per-row checks as a server-side safety net (a
        // crafted submission could bypass the browser). Client-detectable failures (required cells,
        // value rules, in-file duplicates) collapse into a single generic "invalid data" line --
        // the browser already showed their detailed breakdown. Server-only failures (existing
        // duplicates against the target table) keep their own detailed message. Several categories
        // may fail at once; Joget keeps only one error string per field, so messages are joined.
        boolean clientDetectableError = false;
        List<String> serverErrors = new ArrayList<String>();

        // 2. Required cells across the flagged columns (client-detectable).
        for (Map<String, String> col : columns) {
            if (clientDetectableError) {
                break;
            }
            if (!"true".equalsIgnoreCase(col.get("required"))) {
                continue;
            }
            String header = col.get("excelHeader");
            for (int i = 0; i < arr.length(); i++) {
                String cell = coerce(getCell(arr.optJSONObject(i), header, caseSensitive), col);
                if (cell == null || cell.trim().isEmpty()) {
                    clientDetectableError = true;
                    break;
                }
            }
        }

        // 2b. Per-column value rules: allowed values, min/max range, regex pattern (client-detectable).
        // Only non-empty cells are checked (emptiness is governed by the required check above).
        for (Map<String, String> col : columns) {
            if (clientDetectableError) {
                break;
            }
            if (!hasCellRules(col)) {
                continue;
            }
            String header = col.get("excelHeader");
            for (int i = 0; i < arr.length(); i++) {
                String cell = coerce(getCell(arr.optJSONObject(i), header, caseSensitive), col);
                if (cell == null || cell.trim().isEmpty()) {
                    continue;
                }
                if (validateCell(cell, col, caseSensitive) != null) {
                    clientDetectableError = true;
                    break;
                }
            }
        }

        // 3. Composite unique-key checks across the flagged columns.
        List<Map<String, String>> uniqueCols = new ArrayList<Map<String, String>>();
        for (Map<String, String> col : columns) {
            if ("true".equalsIgnoreCase(col.get("uniqueKey"))) {
                uniqueCols.add(col);
            }
        }
        if (!uniqueCols.isEmpty()) {
            // 3a. In-file duplicates (client-detectable).
            if (!clientDetectableError) {
                Set<String> seen = new HashSet<String>();
                for (int i = 0; i < arr.length(); i++) {
                    String key = compositeKey(arr.optJSONObject(i), uniqueCols, caseSensitive);
                    if (!seen.add(key)) {
                        clientDetectableError = true;
                        break;
                    }
                }
            }

            // 3b. Duplicate against existing records in the target table (optional, server-only): the
            // browser cannot query the table, so this failure keeps its detailed, parameterized message.
            if ("true".equalsIgnoreCase(getPropertyString("checkExistingDuplicates"))) {
                List<String> existingDupRows = findExistingDuplicates(arr, columns, caseSensitive, formData);
                if (existingDupRows == null) {
                    // Query failed: keep blocking with the generic message.
                    clientDetectableError = true;
                } else if (!existingDupRows.isEmpty()) {
                    List<String> keyHeaders = new ArrayList<String>();
                    for (Map<String, String> col : uniqueCols) {
                        keyHeaders.add(col.get("excelHeader"));
                    }
                    serverErrors.add(fmt(customMsg("msgExistingDuplicate", "ExcelImport.err.existingDuplicate"),
                            join(keyHeaders, " + "), join(existingDupRows, ", ")));
                }
            }
        }

        if (scriptResult != null) {
            if (!scriptResult.rowErrors.isEmpty()) {
                clientDetectableError = true;
            }
            serverErrors.addAll(scriptResult.fileErrors);
        }

        List<String> errors = new ArrayList<String>();
        if (clientDetectableError) {
            errors.add(invalidMsg);
        }
        errors.addAll(serverErrors);

        if (!errors.isEmpty()) {
            formData.addFormError(fieldId, join(errors, "\n"));
            return false;
        }

        return true;
    }

    /**
     * When a parent link resolves ({@code parentColumn}/{@code parentValue} non-null), the parent key
     * is ANDed into the match condition so a row only counts as an existing duplicate when it collides
     * on both the unique-key combination <em>and</em> the same parent. The same unique keys stored under
     * a different parent are not duplicates (they will be added). When no parent value resolves, the
     * match is on the unique keys alone.
     *
     * @return list of 1-based row numbers that already exist in the target table, or null on error.
     */
    protected List<String> findExistingDuplicates(JSONArray arr,
            List<Map<String, String>> columns, boolean caseSensitive, FormData formData) {
        StorageTarget target = resolveStorageTarget();
        if (target == null) {
            return new ArrayList<String>();
        }
        try {
            FormDataDao formDataDao = (FormDataDao) AppUtil.getApplicationContext().getBean("formDataDao");
            String parentColumn = getParentColumn();
            String parentValue = resolveParentValue(formData);
            boolean scopeToParent = parentColumn != null && parentValue != null && !parentValue.isEmpty();

            // Map unique Excel headers -> target field ids. A unique column that is not stored
            // (no field id, e.g. a preview-only column) cannot be queried against the table, so
            // skip it here; the in-file duplicate check above still covers it.
            Map<String, String> headerToField = new LinkedHashMap<String, String>();
            Map<String, Map<String, String>> headerToCol = new LinkedHashMap<String, Map<String, String>>();
            List<String> storedUniqueHeaders = new ArrayList<String>();
            Set<String> secondaryFields = getSecondaryFieldIds();
            for (Map<String, String> col : columns) {
                if ("true".equalsIgnoreCase(col.get("uniqueKey"))) {
                    String fieldId = col.get("fieldId");
                    if (secondaryFields.contains(fieldId)) {
                        LogUtil.warn(getClassName(), "Unique key column " + fieldId + " is stored in the secondary table; existing-duplicate check skipped.");
                        return new ArrayList<String>();
                    }
                    if (fieldId != null && !fieldId.isEmpty()) {
                        headerToField.put(col.get("excelHeader"), fieldId);
                        headerToCol.put(col.get("excelHeader"), col);
                        storedUniqueHeaders.add(col.get("excelHeader"));
                    }
                }
            }
            // No stored unique column to query against: nothing can be an existing duplicate.
            if (storedUniqueHeaders.isEmpty()) {
                return new ArrayList<String>();
            }

            ScriptResult sr = getScriptResult(formData);
            List<String> dupRows = new ArrayList<String>();
            for (int i = 0; i < arr.length(); i++) {
                JSONObject obj = arr.optJSONObject(i);
                StringBuilder condition = new StringBuilder(" WHERE ");
                List<Object> params = new ArrayList<Object>();
                boolean firstCond = true;
                for (String header : storedUniqueHeaders) {
                    if (!firstCond) {
                        condition.append(" AND ");
                    }
                    condition.append("e.customProperties.").append(headerToField.get(header)).append(" = ?");
                    Map<String, String> keyCol = headerToCol.get(header);
                    params.add(resolvedCell(coerce(getCell(obj, header, caseSensitive), keyCol), keyCol, sr, i));
                    firstCond = false;
                }
                // A row is only an existing duplicate when it collides under the same parent; the
                // same unique keys under a different parent are allowed (they will be added).
                if (scopeToParent) {
                    condition.append(" AND e.customProperties.").append(parentColumn).append(" = ?");
                    params.add(parentValue);
                }
                Long count = formDataDao.count(target.formDefId, target.tableName, condition.toString(), params.toArray());
                if (count != null && count > 0) {
                    dupRows.add(String.valueOf(i + 1));
                }
            }
            return dupRows;
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error checking duplicates against existing records");
            return null;
        }
    }

    /**
     * Computes the 0-based indexes of rows that fail a per-row check and must therefore be skipped
     * in skip-invalid mode: an empty required cell, a failed per-column value rule, an in-file
     * duplicate (the first occurrence is kept, later ones are skipped), and -- when the option is
     * enabled -- a row whose unique key already exists in the target table.
     *
     * <p>Mirrors the browser-side reporting in {@code excel-import-lib.js}; existing-duplicate
     * detection is additionally applied here because the browser cannot query the table (so those
     * rows are dropped server-side and do not appear in the browser report).</p>
     */
    protected Set<Integer> computeInvalidRowIndexes(JSONArray arr,
            List<Map<String, String>> columns, boolean caseSensitive, FormData formData) {
        Set<Integer> invalid = new HashSet<Integer>();

        // Empty required cells.
        for (Map<String, String> col : columns) {
            if (!"true".equalsIgnoreCase(col.get("required"))) {
                continue;
            }
            String header = col.get("excelHeader");
            for (int i = 0; i < arr.length(); i++) {
                String cell = coerce(getCell(arr.optJSONObject(i), header, caseSensitive), col);
                if (cell == null || cell.trim().isEmpty()) {
                    invalid.add(i);
                }
            }
        }

        // Per-column value rules (only on non-empty cells).
        for (Map<String, String> col : columns) {
            if (!hasCellRules(col)) {
                continue;
            }
            String header = col.get("excelHeader");
            for (int i = 0; i < arr.length(); i++) {
                String cell = coerce(getCell(arr.optJSONObject(i), header, caseSensitive), col);
                if (cell == null || cell.trim().isEmpty()) {
                    continue;
                }
                if (validateCell(cell, col, caseSensitive) != null) {
                    invalid.add(i);
                }
            }
        }

        // In-file duplicate key: keep the first occurrence, skip the later ones.
        List<Map<String, String>> uniqueCols = new ArrayList<Map<String, String>>();
        for (Map<String, String> col : columns) {
            if ("true".equalsIgnoreCase(col.get("uniqueKey"))) {
                uniqueCols.add(col);
            }
        }
        if (!uniqueCols.isEmpty()) {
            Set<String> seen = new HashSet<String>();
            for (int i = 0; i < arr.length(); i++) {
                String key = compositeKey(arr.optJSONObject(i), uniqueCols, caseSensitive);
                if (!seen.add(key)) {
                    invalid.add(i);
                }
            }

            // Rows whose unique key already exists in the target table (optional check). A null
            // result means the lookup errored; be lenient and skip nothing extra rather than block.
            if ("true".equalsIgnoreCase(getPropertyString("checkExistingDuplicates"))) {
                List<String> existingDupRows = findExistingDuplicates(arr, columns, caseSensitive, formData);
                if (existingDupRows != null) {
                    for (String r : existingDupRows) {
                        try {
                            invalid.add(Integer.parseInt(r) - 1);
                        } catch (NumberFormatException ignore) {
                            /* not a row number: skip */
                        }
                    }
                }
            }
        }

        ScriptResult scriptResult = getScriptResult(formData);
        if (scriptResult != null) {
            invalid.addAll(scriptResult.rowErrors.keySet());
        }

        return invalid;
    }

    private FormData scriptFormData;
    private String scriptValue;
    private ScriptResult scriptResult;

    protected ScriptResult getScriptResult(FormData formData) {
        String script = getPropertyString("validationScript");
        boolean hasScript = script != null && !script.trim().isEmpty();
        List<Map<String, String>> columns = getColumns();
        if ((!hasScript && !hasReferenceColumns(columns)) || formData == null) {
            return null;
        }
        String value = FormUtil.getElementPropertyValue(this, formData);
        if (value == null || value.trim().isEmpty()) {
            return null;
        }
        if (formData == scriptFormData && value.equals(scriptValue)) {
            return scriptResult;
        }

        boolean caseSensitive = "true".equalsIgnoreCase(getPropertyString("caseSensitiveHeaders"));
        ScriptResult result = null;
        try {
            JSONArray arr = new JSONArray(value);
            JSONObject first = arr.optJSONObject(0);
            boolean structureOk = first != null;
            for (Map<String, String> col : columns) {
                structureOk = structureOk && (isAutoId(col) || hasKey(first, col.get("excelHeader"), caseSensitive));
            }
            if (structureOk) {
                result = new ScriptResult();
                resolveReferences(arr, columns, caseSensitive, result);
            }
            if (structureOk && hasScript) {
                FormRowSet rows = new FormRowSet();
                rows.setMultiRow(true);
                for (int i = 0; i < arr.length(); i++) {
                    JSONObject obj = arr.getJSONObject(i);
                    FormRow row = new FormRow();
                    for (Map<String, String> col : columns) {
                        String header = col.get("excelHeader");
                        String key = col.get("fieldId").isEmpty() ? header : col.get("fieldId");
                        row.setProperty(key, coerce(getCell(obj, header, caseSensitive), col));
                    }
                    rows.add(row);
                }
                Map<String, Object> props = new HashMap<String, Object>();
                props.put("element", this);
                props.put("rows", rows);
                props.put("formData", formData);
                Object out = AppPluginUtil.executeScript(script, props);
                if (out == null) {
                    LogUtil.warn(getClassName(), "Validation script failed or returned nothing; blocking the import");
                    out = Boolean.FALSE;
                }
                collectScriptResult(out, result, rows.size(), columns, caseSensitive);
            }
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error preparing rows for the validation script");
        }

        scriptFormData = formData;
        scriptValue = value;
        scriptResult = result;
        return result;
    }

    protected static boolean isAutoId(Map<String, String> col) {
        return "autoId".equalsIgnoreCase(col.get("type"));
    }

    // ponytail: one locked counter transaction per generated row (Joget's own mechanism); reserve a block in one transaction if large imports get slow
    protected String nextId(Map<String, String> col, AppDefinition appDef) {
        String env = defaultStr(col.get("idEnvVariable"), "counter");
        String format = defaultStr(col.get("idFormat"), "ID-??????");
        org.joget.apps.app.dao.EnvironmentVariableDao dao = (org.joget.apps.app.dao.EnvironmentVariableDao)
                AppUtil.getApplicationContext().getBean("environmentVariableDao");
        Integer count = dao.getIncreasedCounter(env, "Used for plugin: " + getName(), appDef);
        if (count == null || count <= 0) {
            throw new IllegalStateException("ID counter " + env + " could not be incremented");
        }
        return formatId(format, count);
    }

    protected static String formatId(String format, long count) {
        java.util.regex.Matcher m = java.util.regex.Pattern.compile("\\?+").matcher(format);
        if (!m.find()) {
            return format + count;
        }
        String number = new java.text.DecimalFormat(m.group().replace('?', '0')).format(count);
        return format.substring(0, m.start()) + number + format.substring(m.end());
    }

    protected static boolean isReference(Map<String, String> col) {
        return "reference".equalsIgnoreCase(col.get("type")) || isDirectory(col);
    }

    protected static boolean isDirectory(Map<String, String> col) {
        return "directory".equalsIgnoreCase(col.get("type"));
    }

    protected static boolean hasReferenceColumns(List<Map<String, String>> columns) {
        for (Map<String, String> col : columns) {
            if (isReference(col)) {
                return true;
            }
        }
        return false;
    }

    protected void resolveReferences(JSONArray arr, List<Map<String, String>> columns,
            boolean caseSensitive, ScriptResult result) {
        Set<String> visited = new HashSet<String>();
        for (Map<String, String> col : columns) {
            resolveReference(col, arr, columns, caseSensitive, result, visited);
        }
    }

    protected void resolveReference(Map<String, String> col, JSONArray arr, List<Map<String, String>> columns,
            boolean caseSensitive, ScriptResult result, Set<String> visited) {
        String header = col.get("excelHeader");
        if (!isReference(col) || !visited.add(header)) {
            return;
        }
        Map<String, Map<String, String>> extras = extraMatchColumns(col, columns, caseSensitive);
        if (extras == null) {
            LogUtil.warn(getClassName(), "Invalid additional match fields for column " + header + ": " + col.get("refExtraMatch"));
            result.fileErrors.add(customMsg("msgInvalidData", "ExcelImport.err.invalidData"));
            return;
        }
        StringBuilder label = new StringBuilder(header);
        for (Map<String, String> extra : extras.values()) {
            resolveReference(extra, arr, columns, caseSensitive, result, visited);
            label.append(" + ").append(extra.get("excelHeader"));
        }

        Set<String> targets = new HashSet<String>();
        Map<List<Object>, List<Integer>> groups = new LinkedHashMap<List<Object>, List<Integer>>();
        for (int i = 0; i < arr.length(); i++) {
            JSONObject obj = arr.optJSONObject(i);
            String cell = coerce(getCell(obj, header, caseSensitive), col);
            if (cell.trim().isEmpty()) {
                continue;
            }
            List<Set<String>> wanted = new ArrayList<Set<String>>();
            boolean unresolvedExtra = false;
            for (Map<String, String> extra : extras.values()) {
                String raw = coerce(getCell(obj, extra.get("excelHeader"), caseSensitive), extra);
                Set<String> accepted = new HashSet<String>();
                if (!raw.trim().isEmpty()) {
                    Map<Integer, String> ids = result.resolved.get(extra.get("excelHeader"));
                    unresolvedExtra = unresolvedExtra || (ids != null && !ids.containsKey(i));
                    accepted.add(normalizeRef(raw));
                    accepted.add(normalizeRef(resolvedCell(raw, extra, result, i)));
                }
                wanted.add(accepted);
            }
            if (unresolvedExtra) {
                continue;
            }
            String target = normalizeRef(cell);
            targets.add(target);
            groups.computeIfAbsent(Arrays.<Object>asList(target, wanted), k -> new ArrayList<Integer>()).add(i);
        }

        Map<Integer, String> resolved = new HashMap<Integer, String>();
        if (!targets.isEmpty()) {
            Map<String, List<RefHit>> hits = lookupReferences(col, new ArrayList<String>(extras.keySet()), targets);
            if (hits == null) {
                result.fileErrors.add(customMsg("msgInvalidData", "ExcelImport.err.invalidData"));
                return;
            }
            String notFound = fmt(customMsg("msgRefNotFound", "ExcelImport.err.refNotFound"), label.toString());
            String ambiguous = fmt(customMsg("msgRefAmbiguous", "ExcelImport.err.refAmbiguous"), label.toString());
            for (Map.Entry<List<Object>, List<Integer>> e : groups.entrySet()) {
                @SuppressWarnings("unchecked")
                List<Set<String>> wanted = (List<Set<String>>) e.getKey().get(1);
                Set<String> ids = new HashSet<String>();
                for (RefHit hit : hits.getOrDefault(e.getKey().get(0), Collections.<RefHit>emptyList())) {
                    if (hit.matches(wanted)) {
                        ids.add(hit.id);
                    }
                }
                for (Integer row : e.getValue()) {
                    if (ids.size() == 1) {
                        resolved.put(row, ids.iterator().next());
                    } else {
                        result.rowErrors.computeIfAbsent(row, k -> new ArrayList<String[]>())
                                .add(new String[]{header, ids.isEmpty() ? notFound : ambiguous});
                    }
                }
            }
        }
        result.resolved.put(header, resolved);
    }

    protected static Map<String, Map<String, String>> extraMatchColumns(Map<String, String> col,
            List<Map<String, String>> columns, boolean caseSensitive) {
        Map<String, Map<String, String>> extras = new LinkedHashMap<String, Map<String, String>>();
        if (isDirectory(col)) {
            return extras;
        }
        for (String pair : defaultStr(col.get("refExtraMatch"), "").split(";")) {
            if (pair.trim().isEmpty()) {
                continue;
            }
            int eq = pair.indexOf('=');
            String field = eq < 0 ? "" : pair.substring(0, eq).trim();
            String header = eq < 0 ? "" : resolveHeader(pair.substring(eq + 1).trim(), columns, caseSensitive);
            if (!SQL_IDENT.matcher(field).matches() || header.isEmpty() || extras.containsKey(field)) {
                return null;
            }
            for (Map<String, String> candidate : columns) {
                if (header.equals(candidate.get("excelHeader"))) {
                    extras.put(field, candidate);
                    break;
                }
            }
        }
        return extras;
    }

    protected static class RefHit {
        final String id;
        final List<Set<String>> extras;

        RefHit(String id, List<Set<String>> extras) {
            this.id = id;
            this.extras = extras;
        }

        boolean matches(List<Set<String>> wanted) {
            if (extras == null) {
                return true;
            }
            for (int i = 0; i < wanted.size(); i++) {
                if (!wanted.get(i).isEmpty() && Collections.disjoint(wanted.get(i), extras.get(i))) {
                    return false;
                }
            }
            return true;
        }
    }

    private static final java.util.regex.Pattern SQL_IDENT = java.util.regex.Pattern.compile("^[A-Za-z0-9_]+$");

    // ponytail: full scan of the reference table per column; for very large tables add an indexed normalized column and switch to an IN (...) lookup
    protected Map<String, List<RefHit>> lookupReferences(Map<String, String> col, List<String> extraFields, Set<String> targets) {
        if (isDirectory(col)) {
            return lookupDirectory(col, targets);
        }
        String table = stripTablePrefix(col.get("refTable"));
        String match = col.get("refMatchColumn");
        String ret = defaultStr(col.get("refReturnColumn"), "id").trim();
        String filter = col.get("refFilter").trim();
        if (table == null || !SQL_IDENT.matcher(table).matches() || !SQL_IDENT.matcher(match).matches()
                || !SQL_IDENT.matcher(ret).matches()) {
            LogUtil.warn(getClassName(), "Invalid reference configuration for column " + col.get("excelHeader"));
            return null;
        }
        StringBuilder extraSelect = new StringBuilder();
        for (String field : extraFields) {
            extraSelect.append(", ").append(dbColumn(field));
        }
        String sql = "SELECT " + dbColumn(ret) + ", " + dbColumn(match) + extraSelect + " FROM app_fd_" + table
                + (filter.isEmpty() ? "" : " WHERE " + filter);
        Map<String, List<RefHit>> hits = new HashMap<String, List<RefHit>>();
        javax.sql.DataSource ds = (javax.sql.DataSource) AppUtil.getApplicationContext().getBean("setupDataSource");
        try (java.sql.Connection con = ds.getConnection();
                java.sql.PreparedStatement ps = con.prepareStatement(sql,
                        java.sql.ResultSet.TYPE_FORWARD_ONLY, java.sql.ResultSet.CONCUR_READ_ONLY)) {
            ps.setFetchSize(1000);
            try (java.sql.ResultSet rs = ps.executeQuery()) {
                while (rs.next()) {
                    String[] extraValues = new String[extraFields.size()];
                    for (int i = 0; i < extraValues.length; i++) {
                        extraValues[i] = rs.getString(i + 3);
                    }
                    addRecord(hits, targets, rs.getString(1), rs.getString(2), extraValues);
                }
            }
            return hits;
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Reference lookup failed: " + sql);
            return null;
        }
    }

    // ponytail: loads the whole user/group/department list once per column; filter the directory query if a directory grows past ~100k entries
    protected Map<String, List<RefHit>> lookupDirectory(Map<String, String> col, Set<String> targets) {
        Map<String, List<RefHit>> hits = new HashMap<String, List<RefHit>>();
        try {
            org.joget.directory.model.service.DirectoryManager dm = (org.joget.directory.model.service.DirectoryManager)
                    AppUtil.getApplicationContext().getBean("directoryManager");
            String kind = defaultStr(col.get("dirType"), "user");
            if ("group".equalsIgnoreCase(kind)) {
                for (org.joget.directory.model.Group g : dm.getGroupList()) {
                    addHits(hits, targets, new RefHit(g.getId(), null), g.getId(), g.getName());
                }
            } else if ("department".equalsIgnoreCase(kind)) {
                for (org.joget.directory.model.Department d : dm.getDepartmentList()) {
                    addHits(hits, targets, new RefHit(d.getId(), null), d.getId(), d.getName());
                }
            } else {
                for (org.joget.directory.model.User u : dm.getUserList()) {
                    String first = u.getFirstName() == null ? "" : u.getFirstName().trim();
                    String last = u.getLastName() == null ? "" : u.getLastName().trim();
                    addHits(hits, targets, new RefHit(u.getUsername(), null), u.getUsername(), u.getEmail(),
                            (first + " " + last).trim(), (last + " " + first).trim());
                }
            }
            return hits;
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Directory lookup failed for column " + col.get("excelHeader"));
            return null;
        }
    }

    protected static void addRecord(Map<String, List<RefHit>> hits, Set<String> targets, String id, String label, String... extraValues) {
        List<Set<String>> extras = new ArrayList<Set<String>>();
        for (String value : extraValues) {
            Set<String> normalized = new HashSet<String>();
            for (String candidate : refCandidates("", value)) {
                normalized.add(normalizeRef(candidate));
            }
            extras.add(normalized);
        }
        addHits(hits, targets, new RefHit(id, null), id);
        List<String> labels = refCandidates(id, label);
        addHits(hits, targets, new RefHit(id, extras), labels.subList(1, labels.size()).toArray(new String[0]));
    }

    protected static void addHits(Map<String, List<RefHit>> hits, Set<String> targets, RefHit hit, String... candidates) {
        if (hit.id == null || hit.id.isEmpty()) {
            return;
        }
        for (String candidate : candidates) {
            if (candidate == null || candidate.isEmpty()) {
                continue;
            }
            String n = normalizeRef(candidate);
            if (targets.contains(n)) {
                hits.computeIfAbsent(n, k -> new ArrayList<RefHit>()).add(hit);
            }
        }
    }

    protected static String dbColumn(String field) {
        return "id".equalsIgnoreCase(field) ? "id" : "c_" + field;
    }

    protected static List<String> refCandidates(String id, String label) {
        List<String> out = new ArrayList<String>();
        out.add(id);
        if (label == null) {
            return out;
        }
        String s = label.trim();
        try {
            if (s.startsWith("[")) {
                JSONArray json = new JSONArray(s);
                for (int i = 0; i < json.length(); i++) {
                    JSONObject entry = json.optJSONObject(i);
                    out.add(entry != null ? entry.optString("value", "") : json.optString(i, ""));
                }
                return out;
            }
            if (s.startsWith("{")) {
                JSONObject json = new JSONObject(s);
                for (String key : json.keySet()) {
                    out.add(json.optString(key, ""));
                }
                return out;
            }
        } catch (Exception ignore) {
            /* not JSON: match as plain text */
        }
        out.add(s);
        return out;
    }

    protected static String normalizeRef(String v) {
        String s = java.text.Normalizer.normalize(v.trim(), java.text.Normalizer.Form.NFD);
        return s.replaceAll("\\p{M}", "").toLowerCase(java.util.Locale.ROOT);
    }

    protected static String resolvedCell(String cell, Map<String, String> col, ScriptResult sr, int row) {
        if (sr == null || !isReference(col) || cell.trim().isEmpty()) {
            return cell;
        }
        Map<Integer, String> map = sr.resolved.get(col.get("excelHeader"));
        String id = map == null ? null : map.get(row);
        return id == null ? cell : id;
    }

    @SuppressWarnings("rawtypes")
    protected void collectScriptResult(Object out, ScriptResult result, int rowCount,
            List<Map<String, String>> columns, boolean caseSensitive) {
        if (Boolean.TRUE.equals(out)) {
            return;
        }
        String invalidMsg = customMsg("msgInvalidData", "ExcelImport.err.invalidData");
        if (Boolean.FALSE.equals(out)) {
            result.fileErrors.add(invalidMsg);
            return;
        }
        Collection items;
        if (out instanceof Collection) {
            items = (Collection) out;
        } else if (out instanceof Object[]) {
            items = Arrays.asList((Object[]) out);
        } else {
            items = Collections.singletonList(out);
        }
        for (Object item : items) {
            if (item == null) {
                continue;
            }
            if (!(item instanceof Map)) {
                String text = scriptText(item);
                if (!text.isEmpty()) {
                    result.fileErrors.add(text);
                }
                continue;
            }
            Map m = (Map) item;
            String message = scriptText(m.get("message"));
            if (message.isEmpty()) {
                message = invalidMsg;
            }
            int row = (int) parseDouble(m.get("row") == null ? null : m.get("row").toString(), 0);
            if (row < 1 || row > rowCount) {
                result.fileErrors.add(message);
                continue;
            }
            String header = resolveHeader(m.get("column") == null ? "" : m.get("column").toString().trim(),
                    columns, caseSensitive);
            List<String[]> list = result.rowErrors.get(row - 1);
            if (list == null) {
                list = new ArrayList<String[]>();
                result.rowErrors.put(row - 1, list);
            }
            list.add(new String[]{header, message});
        }
    }

    protected String scriptText(Object o) {
        String s = o == null ? "" : o.toString().trim();
        return s.isEmpty() ? s : AppUtil.processHashVariable(s, null, null, null);
    }

    protected static String resolveHeader(String column, List<Map<String, String>> columns, boolean caseSensitive) {
        if (column.isEmpty()) {
            return "";
        }
        for (Map<String, String> col : columns) {
            String header = col.get("excelHeader");
            if (caseSensitive ? header.equals(column) : header.equalsIgnoreCase(column)) {
                return header;
            }
        }
        for (Map<String, String> col : columns) {
            if (column.equalsIgnoreCase(col.get("fieldId"))) {
                return col.get("excelHeader");
            }
        }
        return "";
    }

    protected static class ScriptResult {
        final List<String> fileErrors = new ArrayList<String>();
        final Map<Integer, List<String[]>> rowErrors = new TreeMap<Integer, List<String[]>>();
        final Map<String, Map<Integer, String>> resolved = new HashMap<String, Map<Integer, String>>();

        boolean isEmpty() {
            return fileErrors.isEmpty() && rowErrors.isEmpty();
        }

        JSONObject toJson() {
            JSONObject json = new JSONObject();
            json.put("file", new JSONArray(fileErrors));
            JSONArray rows = new JSONArray();
            for (Map.Entry<Integer, List<String[]>> e : rowErrors.entrySet()) {
                for (String[] err : e.getValue()) {
                    JSONObject o = new JSONObject();
                    o.put("row", e.getKey());
                    o.put("column", err[0]);
                    o.put("message", err[1]);
                    rows.put(o);
                }
            }
            json.put("rows", rows);
            return json;
        }
    }

    @Override
    public FormData formatDataForValidation(FormData formData) {
        return formData;
    }

    //
    // ---- Helpers ----
    //

    @SuppressWarnings("unchecked")
    protected List<Map<String, String>> getColumns() {
        List<Map<String, String>> result = new ArrayList<Map<String, String>>();
        Object prop = getProperty("columns");
        if (prop instanceof Object[]) {
            for (Object o : (Object[]) prop) {
                if (o instanceof Map) {
                    Map<String, Object> raw = (Map<String, Object>) o;
                    String header = raw.get("excelHeader") != null ? raw.get("excelHeader").toString().trim() : "";
                    if (header.isEmpty()) {
                        continue;
                    }
                    Map<String, String> col = new LinkedHashMap<String, String>();
                    col.put("excelHeader", header);
                    col.put("fieldId", raw.get("fieldId") != null ? raw.get("fieldId").toString().trim() : "");
                    col.put("required", raw.get("required") != null ? raw.get("required").toString() : "");
                    col.put("uniqueKey", raw.get("uniqueKey") != null ? raw.get("uniqueKey").toString() : "");
                    col.put("hideInPreview", raw.get("hideInPreview") != null ? raw.get("hideInPreview").toString() : "");
                    col.put("ignoreIfEmpty", raw.get("ignoreIfEmpty") != null ? raw.get("ignoreIfEmpty").toString() : "");
                    col.put("secondary", raw.get("secondary") != null ? raw.get("secondary").toString() : "");
                    col.put("type", raw.get("type") != null ? raw.get("type").toString().trim() : "");
                    col.put("defaultValue", raw.get("defaultValue") != null ? raw.get("defaultValue").toString() : "");
                    col.put("dateFormat", raw.get("dateFormat") != null ? raw.get("dateFormat").toString().trim() : "");
                    col.put("pattern", raw.get("pattern") != null ? raw.get("pattern").toString() : "");
                    col.put("minValue", raw.get("minValue") != null ? raw.get("minValue").toString().trim() : "");
                    col.put("maxValue", raw.get("maxValue") != null ? raw.get("maxValue").toString().trim() : "");
                    col.put("allowedValues", raw.get("allowedValues") != null ? raw.get("allowedValues").toString() : "");
                    col.put("refTable", raw.get("refTable") != null ? raw.get("refTable").toString().trim() : "");
                    col.put("refMatchColumn", raw.get("refMatchColumn") != null ? raw.get("refMatchColumn").toString().trim() : "");
                    col.put("refExtraMatch", raw.get("refExtraMatch") != null ? raw.get("refExtraMatch").toString().trim() : "");
                    col.put("refReturnColumn", raw.get("refReturnColumn") != null ? raw.get("refReturnColumn").toString().trim() : "");
                    col.put("refFilter", raw.get("refFilter") != null ? raw.get("refFilter").toString() : "");
                    col.put("dirType", raw.get("dirType") != null ? raw.get("dirType").toString().trim() : "");
                    col.put("idEnvVariable", raw.get("idEnvVariable") != null ? raw.get("idEnvVariable").toString().trim() : "");
                    col.put("idFormat", raw.get("idFormat") != null ? raw.get("idFormat").toString().trim() : "");
                    if (isAutoId(col)) {
                        col.put("required", "");
                        col.put("uniqueKey", "");
                        col.put("ignoreIfEmpty", "");
                    }
                    result.add(col);
                }
            }
        }
        return result;
    }

    /**
     * @return {@code true} when the host form's own store binder must be prevented from persisting
     *         its (parent) record, so only the imported Excel rows are stored.
     */
    protected boolean isParentStoreDisabled() {
        return "true".equalsIgnoreCase(getPropertyString("disableParentStore"));
    }

    /**
     * @return {@code true} when invalid rows are dropped and only the valid ones imported (a
     *         partial import), instead of blocking the whole submission on any per-row error.
     */
    protected boolean isSkipInvalid() {
        return "true".equalsIgnoreCase(getPropertyString("skipInvalidRows"));
    }

    /** @return the configured parent (foreign-key) column, or {@code null} when no link is configured. */
    protected String getParentColumn() {
        String col = getPropertyString("parentColumnName");
        return (col == null || col.trim().isEmpty()) ? null : col.trim();
    }

    /**
     * Resolves the value written into (and queried against) the parent column.
     *
     * <p>Resolution order:</p>
     * <ol>
     *   <li>A value captured at render time and carried through the submission as a hidden field.
     *       This is essential for request-param hash variables (e.g. {@code #requestParam.referent_id#}):
     *       on submit the request is the POST to the form action URL, which no longer carries the
     *       original load-URL query parameters, so re-resolving the hash variable here would yield
     *       an empty string.</li>
     *   <li>The configured {@code parentColumnValue} with hash variables resolved (this is what
     *       runs at render time, while the original request parameters are still present).</li>
     *   <li>The current submission's primary key.</li>
     * </ol>
     */
    protected String resolveParentValue(FormData formData) {
        if (formData != null) {
            String carried = formData.getRequestParameter(getParentCarrierName());
            if (carried != null && !carried.trim().isEmpty()) {
                return carried.trim();
            }
        }
        String v = getPropertyString("parentColumnValue");
        if (v != null && !v.trim().isEmpty()) {
            String processed = AppUtil.processHashVariable(v.trim(), null, null, null);
            return (processed != null && !processed.isEmpty()) ? processed : v.trim();
        }
        return formData != null ? formData.getPrimaryKeyValue() : null;
    }

    /**
     * Name of the hidden field that carries the render-time resolved parent value through the
     * submission, so {@link #store} does not depend on the (now gone) original request parameters.
     */
    protected String getParentCarrierName() {
        return FormUtil.getElementParameterName(this) + "_resolvedParent";
    }

    /**
     * Name of the hidden field that carries the selected file name through the submission. A file
     * input cannot be repopulated by the browser on a validation reload, but the parsed rows live
     * in the (round-tripped) hidden value; carrying the name too lets the widget show the file bar
     * ("name + remove") instead of the empty drop zone after the reload.
     */
    protected String getFileNameCarrierName() {
        return FormUtil.getElementParameterName(this) + "_fileName";
    }

    /** @return the submitted file name carried through the request, or {@code ""} on a fresh load. */
    protected String resolveFileName(FormData formData) {
        if (formData != null) {
            String name = formData.getRequestParameter(getFileNameCarrierName());
            if (name != null && !name.trim().isEmpty()) {
                return name.trim();
            }
        }
        return "";
    }

    /** @return the replace strategy: "parentId" (default) or "uniqueKeys". */
    protected String getReplaceStrategy() {
        String s = getPropertyString("replaceStrategy");
        return (s == null || s.trim().isEmpty()) ? "parentId" : s.trim();
    }

    /**
     * Resolves where the imported rows are stored. By default this is the current form/table
     * (the form hosting this element). When "custom storage target" is enabled, it is either
     * the selected form or a raw table name (with the {@code app_fd_} prefix stripped).
     *
     * @return the resolved target, or {@code null} when it cannot be determined.
     */
    protected StorageTarget resolveStorageTarget() {
        AppDefinition appDef = AppUtil.getCurrentAppDefinition();
        AppService appService = (AppService) AppUtil.getApplicationContext().getBean("appService");

        if ("true".equalsIgnoreCase(getPropertyString("customStorageTarget"))) {
            String cibleType = getPropertyString("cibleType");
            if ("table".equalsIgnoreCase(cibleType)) {
                String table = stripTablePrefix(getPropertyString("tableName"));
                if (table == null || table.isEmpty()) {
                    return null;
                }
                // No form definition for a raw table: reuse the table name as the DAO entity key.
                return new StorageTarget(table, table);
            }
            // Default custom branch: a selected form.
            String formDefId = getPropertyString("formDefId");
            if (formDefId == null || formDefId.isEmpty()) {
                return null;
            }
            return new StorageTarget(formDefId, appService.getFormTableName(appDef, formDefId));
        }

        // Default: the current form/table hosting this element.
        String formDefId = getCurrentFormDefId();
        if (formDefId == null || formDefId.isEmpty()) {
            return null;
        }
        return new StorageTarget(formDefId, appService.getFormTableName(appDef, formDefId));
    }

    /** @return the form definition id of the form hosting this element, or {@code null}. */
    protected String getCurrentFormDefId() {
        Form rootForm = FormUtil.findRootForm(this);
        if (rootForm != null) {
            String id = rootForm.getPropertyString("id");
            if (id != null && !id.isEmpty()) {
                return id;
            }
        }
        return null;
    }

    /** Strips the Joget {@code app_fd_} table prefix so the name is usable with the DAO classes. */
    protected static String stripTablePrefix(String table) {
        if (table == null) {
            return null;
        }
        table = table.trim();
        if (table.toLowerCase().startsWith("app_fd_")) {
            table = table.substring("app_fd_".length());
        }
        return table;
    }

    /** Resolved storage target: the DAO entity key (form def id or table name) and the actual table. */
    protected static class StorageTarget {
        final String formDefId;
        final String tableName;

        StorageTarget(String formDefId, String tableName) {
            this.formDefId = formDefId;
            this.tableName = tableName;
        }
    }

    protected String getPropertyStringOrDefault(String name, String def) {
        String v = getPropertyString(name);
        return (v == null || v.isEmpty()) ? def : v;
    }

    /** Reads a cell from a JSON row by Excel header, honouring case sensitivity. */
    protected static String getCell(JSONObject obj, String header, boolean caseSensitive) {
        if (obj == null || header == null) {
            return "";
        }
        if (obj.has(header)) {
            return obj.optString(header, "");
        }
        if (!caseSensitive) {
            for (String key : obj.keySet()) {
                if (key.equalsIgnoreCase(header)) {
                    return obj.optString(key, "");
                }
            }
        }
        return "";
    }

    protected static boolean hasKey(JSONObject obj, String header, boolean caseSensitive) {
        if (obj == null || header == null) {
            return false;
        }
        if (obj.has(header)) {
            return true;
        }
        if (!caseSensitive) {
            for (String key : obj.keySet()) {
                if (key.equalsIgnoreCase(header)) {
                    return true;
                }
            }
        }
        return false;
    }

    protected static String compositeKey(JSONObject obj, List<Map<String, String>> cols, boolean caseSensitive) {
        StringBuilder sb = new StringBuilder();
        for (Map<String, String> col : cols) {
            String v = coerce(getCell(obj, col.get("excelHeader"), caseSensitive), col);
            if (!caseSensitive && v != null) {
                v = v.toLowerCase();
            }
            sb.append(v == null ? "" : v.trim()).append("");
        }
        return sb.toString();
    }

    //
    // ---- Column type coercion & cleansing ----
    //
    // Applied identically on the client (excel-import-lib.js) so the preview, the committed JSON
    // and what is stored/validated all agree. Coercion is best-effort: a value that cannot be
    // parsed for the requested type is left untouched rather than blanked, so a downstream
    // validation (or the user) can still see the offending input.

    /**
     * Builds the per-column coercion rule handed to the client, or {@code null} when the column
     * requests no cleansing (so the client config stays small for the common no-op case).
     */
    protected JSONObject coercionRule(Map<String, String> col) {
        String type = col.get("type");
        String def = col.get("defaultValue");
        String dateFormat = col.get("dateFormat");

        boolean hasType = type != null && !type.isEmpty() && !"text".equalsIgnoreCase(type);
        boolean hasDefault = def != null && !def.isEmpty();
        if (!hasType && !hasDefault) {
            return null;
        }
        JSONObject rule = new JSONObject();
        rule.put("type", type == null ? "" : type);
        rule.put("defaultValue", def == null ? "" : def);
        rule.put("dateFormat", dateFormat == null ? "" : dateFormat);
        return rule;
    }

    /** Applies the column's cleansing rules (default value, then type coercion) to a single cell value. */
    protected static String coerce(String raw, Map<String, String> col) {
        if (col == null) {
            return raw == null ? "" : raw;
        }
        String type = col.get("type");
        String def = col.get("defaultValue");
        String dateFormat = col.get("dateFormat");

        String v = raw == null ? "" : raw;
        if (v.isEmpty() && def != null && !def.isEmpty()) {
            v = def;
        }
        if (v.isEmpty()) {
            return v;
        }
        if ("number".equalsIgnoreCase(type)) {
            return coerceNumber(v);
        }
        if ("date".equalsIgnoreCase(type)) {
            return coerceDate(v, dateFormat);
        }
        if ("boolean".equalsIgnoreCase(type)) {
            return coerceBoolean(v);
        }
        return v;
    }

    /**
     * Normalises a numeric string: strips currency/spaces, resolves thousands vs decimal
     * separators, and emits a canonical plain number ({@code "1,234.50"} -> {@code "1234.5"}).
     * When both {@code ,} and {@code .} occur, the last one is taken as the decimal separator.
     * A lone {@code ,} is read as grouped thousands when it forms {@code 1,000} / {@code 1,234,567},
     * otherwise as a decimal separator (European style, e.g. {@code 12,5}).
     */
    protected static String coerceNumber(String v) {
        String s = v.trim().replaceAll("[^0-9,.\\-]", "");
        if (s.isEmpty() || "-".equals(s)) {
            return v;
        }
        boolean hasComma = s.indexOf(',') >= 0;
        boolean hasDot = s.indexOf('.') >= 0;
        if (hasComma && hasDot) {
            if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
                s = s.replace(".", "").replace(',', '.');
            } else {
                s = s.replace(",", "");
            }
        } else if (hasComma) {
            // Lone comma: grouped thousands (1,000 / 1,234,567) vs. decimal separator (12,5).
            if (s.matches("-?\\d{1,3}(,\\d{3})+")) {
                s = s.replace(",", "");
            } else {
                s = s.replace(',', '.');
            }
        }
        try {
            java.math.BigDecimal bd = new java.math.BigDecimal(s);
            if (bd.compareTo(java.math.BigDecimal.ZERO) == 0) {
                return "0";
            }
            return bd.stripTrailingZeros().toPlainString();
        } catch (NumberFormatException e) {
            return v;
        }
    }

    /** Maps common truthy/falsy tokens to {@code "true"}/{@code "false"}; leaves anything else as-is. */
    protected static String coerceBoolean(String v) {
        String s = v.trim().toLowerCase();
        if (TRUE_TOKENS.contains(s)) {
            return "true";
        }
        if (FALSE_TOKENS.contains(s)) {
            return "false";
        }
        return v;
    }

    private static final Set<String> TRUE_TOKENS = new HashSet<String>(java.util.Arrays.asList(
            "true", "1", "yes", "y", "oui", "o", "vrai", "x", "on"));
    private static final Set<String> FALSE_TOKENS = new HashSet<String>(java.util.Arrays.asList(
            "false", "0", "no", "n", "non", "faux", "off"));

    // yyyy-MM-dd [THH:mm[:ss]]
    private static final java.util.regex.Pattern ISO_DATE = java.util.regex.Pattern.compile(
            "^(\\d{4})-(\\d{1,2})-(\\d{1,2})(?:[ T](\\d{1,2}):(\\d{1,2})(?::(\\d{1,2}))?)?");
    // day-first dd/MM/yyyy (also - or . separators), matching the plugin's French locale
    private static final java.util.regex.Pattern DMY_DATE = java.util.regex.Pattern.compile(
            "^(\\d{1,2})[/\\-.](\\d{1,2})[/\\-.](\\d{2,4})(?:[ T](\\d{1,2}):(\\d{1,2})(?::(\\d{1,2}))?)?");

    /**
     * Parses an Excel serial number or a supported date string into
     * {@code [year, month, day, hour, minute, second]}, or {@code null} when unrecognised.
     * Supported: Excel serials (1900 date system), ISO {@code yyyy-MM-dd}, and day-first
     * {@code dd/MM/yyyy}.
     */
    protected static int[] parseDateParts(String value) {
        if (value == null) {
            return null;
        }
        String s = value.trim();
        if (s.isEmpty()) {
            return null;
        }
        if (s.matches("\\d+(\\.\\d+)?")) {
            double serial = Double.parseDouble(s);
            // Plausible Excel serial range: 1900-01-01 .. 9999-12-31.
            if (serial > 0 && serial < 2958466) {
                long ms = Math.round((serial - 25569) * 86400000.0);
                java.util.Calendar c = java.util.Calendar.getInstance(java.util.TimeZone.getTimeZone("UTC"));
                c.setTimeInMillis(ms);
                return new int[]{c.get(java.util.Calendar.YEAR), c.get(java.util.Calendar.MONTH) + 1,
                        c.get(java.util.Calendar.DAY_OF_MONTH), c.get(java.util.Calendar.HOUR_OF_DAY),
                        c.get(java.util.Calendar.MINUTE), c.get(java.util.Calendar.SECOND)};
            }
        }
        java.util.regex.Matcher m = ISO_DATE.matcher(s);
        if (m.find()) {
            return new int[]{parseInt(m.group(1)), parseInt(m.group(2)), parseInt(m.group(3)),
                    parseInt(m.group(4)), parseInt(m.group(5)), parseInt(m.group(6))};
        }
        m = DMY_DATE.matcher(s);
        if (m.find()) {
            int year = parseInt(m.group(3));
            if (year < 100) {
                year += 2000;
            }
            return new int[]{year, parseInt(m.group(2)), parseInt(m.group(1)),
                    parseInt(m.group(4)), parseInt(m.group(5)), parseInt(m.group(6))};
        }
        return null;
    }

    /** Formats a parsed date to the given pattern (default {@code yyyy-MM-dd}); tokens yyyy MM dd HH mm ss. */
    protected static String coerceDate(String v, String fmt) {
        int[] p = parseDateParts(v);
        if (p == null) {
            return v;
        }
        String f = (fmt == null || fmt.trim().isEmpty()) ? "yyyy-MM-dd" : fmt.trim();
        return f.replace("yyyy", pad(p[0], 4))
                .replace("MM", pad(p[1], 2))
                .replace("dd", pad(p[2], 2))
                .replace("HH", pad(p[3], 2))
                .replace("mm", pad(p[4], 2))
                .replace("ss", pad(p[5], 2));
    }

    private static int parseInt(String s) {
        return (s == null || s.isEmpty()) ? 0 : Integer.parseInt(s);
    }

    private static String pad(int n, int width) {
        String s = Integer.toString(n);
        while (s.length() < width) {
            s = "0" + s;
        }
        return s;
    }

    //
    // ---- Per-column value validation ----
    //
    // Applied identically on the client (excel-import-lib.js), after coercion, on the already
    // cleansed value. Only non-empty cells are checked; emptiness is governed by the required-cell
    // check. Best-effort like coercion: a value that cannot be parsed for a min/max comparison is
    // not flagged (a regex pattern is the tool for enforcing a strict format).

    /**
     * Builds the per-column validation rule handed to the client, or {@code null} when the column
     * declares no value rules (so the client config stays small for the common no-op case).
     */
    protected JSONObject validationRule(Map<String, String> col) {
        if (!hasCellRules(col)) {
            return null;
        }
        String pattern = col.get("pattern");
        String min = col.get("minValue");
        String max = col.get("maxValue");
        JSONObject r = new JSONObject();
        r.put("type", col.get("type") == null ? "" : col.get("type"));
        r.put("pattern", pattern == null ? "" : pattern);
        r.put("min", min == null ? "" : min);
        r.put("max", max == null ? "" : max);
        JSONArray allowed = new JSONArray();
        for (String s : parseAllowed(col.get("allowedValues"))) {
            allowed.put(s);
        }
        r.put("allowed", allowed);
        return r;
    }

    /** @return {@code true} when the column declares a regex, a min/max bound, or allowed values. */
    protected static boolean hasCellRules(Map<String, String> col) {
        if (col == null) {
            return false;
        }
        String pattern = col.get("pattern");
        String min = col.get("minValue");
        String max = col.get("maxValue");
        return (pattern != null && !pattern.isEmpty())
                || (min != null && !min.isEmpty())
                || (max != null && !max.isEmpty())
                || !parseAllowed(col.get("allowedValues")).isEmpty();
    }

    /** Splits the comma-separated allowed-values list into trimmed, non-empty entries. */
    protected static List<String> parseAllowed(String raw) {
        List<String> out = new ArrayList<String>();
        if (raw == null) {
            return out;
        }
        for (String part : raw.split(",")) {
            String t = part.trim();
            if (!t.isEmpty()) {
                out.add(t);
            }
        }
        return out;
    }

    /**
     * Validates a single (coerced, non-empty) cell against the column's value rules, in order:
     * allowed values, min/max range, regex pattern.
     *
     * @return the failing rule ({@code "allowed"}/{@code "range"}/{@code "pattern"}), or
     *         {@code null} when the value passes.
     */
    protected static String validateCell(String value, Map<String, String> col, boolean caseSensitive) {
        String s = value == null ? "" : value.trim();

        List<String> allowed = parseAllowed(col.get("allowedValues"));
        if (!allowed.isEmpty()) {
            boolean ok = false;
            for (String a : allowed) {
                if (caseSensitive ? a.equals(s) : a.equalsIgnoreCase(s)) {
                    ok = true;
                    break;
                }
            }
            if (!ok) {
                return "allowed";
            }
        }

        String min = col.get("minValue");
        String max = col.get("maxValue");
        if ((min != null && !min.isEmpty()) || (max != null && !max.isEmpty())) {
            if (cellOutOfRange(s, col.get("type"), min, max)) {
                return "range";
            }
        }

        String pattern = col.get("pattern");
        if (pattern != null && !pattern.isEmpty()) {
            try {
                // find() (not matches()) to mirror JavaScript RegExp.test — anchor with ^...$ for a
                // full match.
                if (!java.util.regex.Pattern.compile(pattern).matcher(s).find()) {
                    return "pattern";
                }
            } catch (Exception e) {
                /* invalid configured regex: skip */
            }
        }

        return null;
    }

    /** Range check for number/date typed columns; returns {@code false} for any other type. */
    protected static boolean cellOutOfRange(String s, String type, String min, String max) {
        String t = type == null ? "" : type.toLowerCase();
        if ("date".equals(t)) {
            Long val = dateToMillis(s);
            if (val == null) {
                return false;
            }
            Long lo = (min != null && !min.isEmpty()) ? dateToMillis(min) : null;
            Long hi = (max != null && !max.isEmpty()) ? dateToMillis(max) : null;
            return (lo != null && val < lo) || (hi != null && val > hi);
        }
        if ("number".equals(t)) {
            Double val = cellToNumber(s);
            if (val == null) {
                return false;
            }
            Double lo = (min != null && !min.isEmpty()) ? cellToNumber(min) : null;
            Double hi = (max != null && !max.isEmpty()) ? cellToNumber(max) : null;
            return (lo != null && val < lo) || (hi != null && val > hi);
        }
        return false;
    }

    /** Parses a (possibly grouped/European) number string to a Double, or {@code null}. */
    protected static Double cellToNumber(String v) {
        try {
            return Double.valueOf(coerceNumber(v));
        } catch (Exception e) {
            return null;
        }
    }

    /** Parses an Excel serial / ISO / day-first date to a comparable UTC millisecond value, or {@code null}. */
    protected static Long dateToMillis(String v) {
        int[] p = parseDateParts(v);
        if (p == null) {
            return null;
        }
        java.util.Calendar c = java.util.Calendar.getInstance(java.util.TimeZone.getTimeZone("UTC"));
        c.clear();
        c.set(p[0], p[1] - 1, p[2], p[3], p[4], p[5]);
        return c.getTimeInMillis();
    }

    protected String msg(String key) {
        return AppPluginUtil.getMessage(key, getClassName(), MESSAGES_PATH);
    }

    /**
     * Resolves a user-facing message: uses the value configured under {@code propName}
     * (the "Error messages" tab) when set, otherwise falls back to the localised
     * default keyed by {@code defaultKey} from messages.properties.
     */
    protected String customMsg(String propName, String defaultKey) {
        String custom = getPropertyString(propName);
        if (custom != null && !custom.trim().isEmpty()) {
            return custom;
        }
        return msg(defaultKey);
    }

    /**
     * Fills {@code {0}}, {@code {1}}, … placeholders in a message template, mirroring the
     * client-side {@code msg(...)} substitution in excel-import-lib.js. Kept deliberately simple
     * (plain replacement, not {@link java.text.MessageFormat}) so the custom messages configured
     * on the "Error messages" tab render verbatim regardless of apostrophes or braces.
     */
    protected static String fmt(String template, Object... args) {
        String s = template == null ? "" : template;
        for (int i = 0; i < args.length; i++) {
            s = s.replace("{" + i + "}", args[i] == null ? "" : String.valueOf(args[i]));
        }
        return s;
    }

    /** Joins the parts with the given separator. */
    protected static String join(List<String> parts, String sep) {
        StringBuilder sb = new StringBuilder();
        for (int i = 0; i < parts.size(); i++) {
            if (i > 0) {
                sb.append(sep);
            }
            sb.append(parts.get(i));
        }
        return sb.toString();
    }

    protected static String defaultStr(String v, String def) {
        return (v == null || v.trim().isEmpty()) ? def : v;
    }

    protected static double parseDouble(String v, double def) {
        try {
            return (v == null || v.trim().isEmpty()) ? def : Double.parseDouble(v.trim());
        } catch (NumberFormatException e) {
            return def;
        }
    }

    protected int getRowLimit(String propName) {
        String raw = getPropertyString(propName);
        int limit = (int) Math.max(0, parseDouble(raw, 0));
        if (raw != null && !raw.trim().isEmpty()) {
            LogUtil.info(getClassName(), propName + " resolved to [" + raw + "] -> " + limit);
        }
        return limit;
    }
}
