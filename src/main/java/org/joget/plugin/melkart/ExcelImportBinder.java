package org.joget.plugin.melkart;

import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Properties;
import java.util.Set;

import org.joget.apps.app.model.AppDefinition;
import org.joget.apps.app.service.AppPluginUtil;
import org.joget.apps.app.service.AppService;
import org.joget.apps.app.service.AppUtil;
import org.joget.apps.form.dao.FormDataDao;
import org.joget.apps.form.model.Element;
import org.joget.apps.form.model.Form;
import org.joget.apps.form.model.FormBinder;
import org.joget.apps.form.model.FormData;
import org.joget.apps.form.model.FormLoadBinder;
import org.joget.apps.form.model.FormRow;
import org.joget.apps.form.model.FormRowSet;
import org.joget.apps.form.model.FormStoreBinder;
import org.joget.apps.form.service.FormUtil;
import org.joget.commons.util.LogUtil;
import org.joget.commons.util.UuidGenerator;
import org.joget.plugin.base.ApplicationPlugin;
import org.joget.plugin.base.Plugin;
import org.joget.plugin.base.PluginManager;
import org.joget.plugin.property.model.PropertyEditable;
import org.joget.workflow.model.WorkflowAssignment;
import org.joget.workflow.model.service.WorkflowManager;
import org.joget.workflow.util.WorkflowUtil;

/**
 * Store/load binder for the {@link ExcelImport} element.
 *
 * <p>{@code ExcelImport} is a form {@link Element}; it cannot also be a {@link FormBinder} because
 * the two are sibling types in Joget (a class can be one or the other, not both). This binder
 * therefore lives as its own {@code FormBinder} subclass and is supplied by the element through
 * {@link ExcelImport#getStoreBinder()} / {@link ExcelImport#getLoadBinder()}.</p>
 *
 * <p>All configuration (columns, storage target, parent link, replace strategy) lives on the
 * element, so the binder reads it from the {@code element} passed to {@link #store} / {@link #load}.
 * It carries no properties of its own.</p>
 */
public class ExcelImportBinder extends FormBinder implements FormStoreBinder, FormLoadBinder {

    @Override
    public String getClassName() {
        return getClass().getName();
    }

    @Override
    public String getName() {
        return "Excel Import Binder";
    }

    @Override
    public String getLabel() {
        return "Excel Import Binder";
    }

    @Override
    public String getDescription() {
        return "Store/load binder for the Excel Import element.";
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
        // No configuration of its own: everything is read from the host element.
        return "[]";
    }

    //
    // ---- Store binder ----
    //

    @Override
    public FormRowSet store(Element element, FormRowSet rows, FormData formData) {
        if (!(element instanceof ExcelImport)) {
            LogUtil.warn(getClassName(), "ExcelImportBinder is attached to a non-ExcelImport element; skipping store.");
            return rows;
        }
        ExcelImport ep = (ExcelImport) element;

        // When configured, stop the host form's own store binder from persisting its (parent) record,
        // so only the imported Excel rows are stored.
        if (ep.isParentStoreDisabled()) {
            suppressHostRecordStore(ep, element, formData);
        }

        ExcelImport.StorageTarget target = ep.resolveStorageTarget();
        if (target == null) {
            LogUtil.warn(getClassName(), "No storage target could be resolved; skipping Excel import store.");
            return rows;
        }

        FormDataDao formDataDao = (FormDataDao) AppUtil.getApplicationContext().getBean("formDataDao");
        String parentColumn = ep.getParentColumn();              // may be null when no link is configured
        String parentValue = ep.resolveParentValue(formData);    // may be null when no value resolves
        boolean linkParent = parentColumn != null && parentValue != null && !parentValue.isEmpty();

        try {
            // Replace strategy: remove the previous rows before saving the new ones.
            if ("true".equalsIgnoreCase(ep.getPropertyStringOrDefault("deleteExisting", "true"))) {
                if ("uniqueKeys".equalsIgnoreCase(ep.getReplaceStrategy())) {
                    deleteByUniqueKeys(ep, formDataDao, target, rows,
                            linkParent ? parentColumn : null, linkParent ? parentValue : null);
                } else if (linkParent) {
                    FormRowSet existing = formDataDao.find(target.formDefId, target.tableName,
                            " WHERE e.customProperties." + parentColumn + " = ?",
                            new Object[]{parentValue}, null, null, null, null);
                    if (existing != null && !existing.isEmpty()) {
                        ep.deleteSecondaryRows(existing);
                        formDataDao.delete(target.formDefId, target.tableName, existing);
                    }
                } else {
                    LogUtil.info(getClassName(), "Replace-by-parent requested but no parent column/value is configured; skipping delete.");
                }
            }

            if (rows != null && !rows.isEmpty()) {
                Set<String> secondaryFields = ep.getSecondaryFieldIds();
                String secondaryFk = ep.getSecondaryForeignKey();
                FormRowSet secondaryRows = new FormRowSet();
                secondaryRows.setMultiRow(true);
                for (FormRow row : rows) {
                    if (linkParent) {
                        row.setProperty(parentColumn, parentValue);
                    }
                    if (!secondaryFields.isEmpty()) {
                        if (row.getId() == null || row.getId().trim().isEmpty()) {
                            row.setId(UuidGenerator.getInstance().getUuid());
                        }
                        FormRow secondary = new FormRow();
                        secondary.setId(UuidGenerator.getInstance().getUuid());
                        for (String field : secondaryFields) {
                            if (row.containsKey(field)) {
                                secondary.setProperty(field, row.getProperty(field));
                                row.remove(field);
                            }
                        }
                        secondary.setProperty(secondaryFk, row.getId());
                        secondaryRows.add(secondary);
                    }
                }
                AppService appService = (AppService) AppUtil.getApplicationContext().getBean("appService");
                appService.storeFormData(target.formDefId, target.tableName, rows, null);
                if (!secondaryRows.isEmpty()) {
                    ExcelImport.StorageTarget secondaryTarget = ep.resolveSecondaryTarget();
                    appService.storeFormData(secondaryTarget.formDefId, secondaryTarget.tableName, secondaryRows, null);
                }
                executePostProcessor(ep, rows, secondaryRows, formData);
            }
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error storing Excel import rows to " + target.tableName);
        }
        return rows;
    }

    protected void executePostProcessor(ExcelImport ep, FormRowSet rows, FormRowSet secondaryRows, FormData formData) {
        try {
            Object processor = ep.getProperty("postProcessor");
            if (!(processor instanceof Map)) {
                return;
            }
            Map<?, ?> config = (Map<?, ?>) processor;
            Object className = config.get("className");
            if (className == null || className.toString().isEmpty()) {
                return;
            }
            Form rootForm = FormUtil.findRootForm(ep);
            String recordId = rootForm != null ? rootForm.getPrimaryKeyValue(formData) : formData.getPrimaryKeyValue();
            String status = submissionStatus(rootForm, recordId, formData);
            String runOn = ep.getPropertyStringOrDefault("postProcessorRunOn", "both");
            if (!runOn.equals(status) && !("both".equals(runOn) && !"draft".equals(status))) {
                return;
            }
            PluginManager pluginManager = (PluginManager) AppUtil.getApplicationContext().getBean("pluginManager");
            Plugin plugin = pluginManager.getPlugin(className.toString());
            if (!(plugin instanceof ApplicationPlugin)) {
                LogUtil.warn(getClassName(), "Post-processing tool " + className + " is not available; skipped.");
                return;
            }

            AppDefinition appDef = AppUtil.getCurrentAppDefinition();
            WorkflowAssignment assignment = resolveAssignment(recordId, formData);
            Object toolProperties = config.get("properties");
            Map properties = AppPluginUtil.getDefaultProperties(plugin,
                    toolProperties instanceof Map ? (Map) toolProperties : new HashMap(), appDef, assignment);
            if (assignment != null) {
                properties.put("workflowAssignment", assignment);
            }
            properties.put("recordId", recordId);
            properties.put("pluginManager", pluginManager);
            properties.put("appDef", appDef);
            Object request = WorkflowUtil.getHttpServletRequest();
            if (request != null) {
                properties.put("request", request);
            }
            properties.put("rows", toolRows(rows));
            properties.put("secondaryRows", toolRows(secondaryRows));

            if (plugin instanceof PropertyEditable) {
                ((PropertyEditable) plugin).setProperties(properties);
            }
            ((ApplicationPlugin) plugin).execute(properties);
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Error executing the Excel import post-processing tool");
        }
    }

    protected static FormRowSet toolRows(FormRowSet rows) {
        FormRowSet copy = new FormRowSet();
        copy.setMultiRow(true);
        for (FormRow row : rows) {
            FormRow toolRow = new ToolRow();
            toolRow.putAll(row);
            copy.add(toolRow);
        }
        return copy;
    }

    protected static class ToolRow extends FormRow {
        @Override
        public Set<String> stringPropertyNames() {
            Set<String> names = new HashSet<String>();
            for (String name : super.stringPropertyNames()) {
                if (!AppUtil.containsHashVariable(getProperty(name))) {
                    names.add(name);
                }
            }
            return names;
        }
    }

    protected String submissionStatus(Form rootForm, String recordId, FormData formData) {
        if (formData.getRequestParameter("saveAsDraft") != null) {
            return "draft";
        }
        if (recordId != null && !recordId.equals(formData.getRequestParameter(FormUtil.FORM_META_ORIGINAL_ID))) {
            return "create";
        }
        if (rootForm != null && recordId != null && !recordId.isEmpty()
                && formData.getActivityId() != null && !formData.getActivityId().isEmpty()) {
            FormRowSet loaded = formData.getLoadBinderData(rootForm);
            if (loaded == null || loaded.isEmpty() || loaded.get(0).isEmpty()) {
                return "create";
            }
        }
        return "update";
    }

    protected WorkflowAssignment resolveAssignment(String recordId, FormData formData) {
        if (formData.getAssignment() != null) {
            return formData.getAssignment();
        }
        if (formData.getActivityId() != null && !formData.getActivityId().isEmpty()) {
            WorkflowManager workflowManager = (WorkflowManager) AppUtil.getApplicationContext().getBean("workflowManager");
            return workflowManager.getAssignment(formData.getActivityId());
        }
        String processId = formData.getProcessId() != null && !formData.getProcessId().isEmpty()
                ? formData.getProcessId() : recordId;
        if (processId == null || processId.isEmpty()) {
            return null;
        }
        WorkflowAssignment assignment = new WorkflowAssignment();
        assignment.setProcessId(processId);
        return assignment;
    }

    /**
     * Prevents the host form's own store binder from persisting its (parent) record, leaving only
     * the imported Excel rows to be stored.
     *
     * <p>Joget executes store binders depth-first with the root form's own binder running <em>last</em>
     * (children before parent). This binder belongs to a child element, so it runs before the root
     * form binder: clearing the root binder's row set here leaves it with nothing to save when it runs.
     * The default {@code WorkflowFormBinder} short-circuits on an empty row set, so no record is written
     * and any existing record is left untouched.</p>
     */
    protected void suppressHostRecordStore(ExcelImport ep, Element element, FormData formData) {
        try {
            Form rootForm = FormUtil.findRootForm(element);
            if (rootForm == null) {
                return;
            }
            FormStoreBinder hostBinder = rootForm.getStoreBinder();
            if (hostBinder == null || hostBinder == ep.getStoreBinder()) {
                return; // nothing to suppress, or this element is itself the root binder
            }
            formData.setStoreBinderData(hostBinder, new FormRowSet());
            LogUtil.info(getClassName(), "Host form record store suppressed; only Excel rows will be stored.");
        } catch (Exception e) {
            LogUtil.error(getClassName(), e, "Failed to suppress host form record store.");
        }
    }

    /**
     * Deletes existing rows whose unique-key combination matches any of the incoming rows
     * (upsert-by-unique-key replace strategy). No-op when no unique-key columns are configured.
     *
     * <p>When a parent link resolves ({@code parentColumn}/{@code parentValue} non-null), the parent
     * key is ANDed into the match condition so the upsert only replaces rows that share both the
     * unique-key combination <em>and</em> the same parent — scoping the delete to the current parent.
     * When no parent value resolves, the match is on the unique keys alone.</p>
     */
    protected void deleteByUniqueKeys(ExcelImport ep, FormDataDao formDataDao, ExcelImport.StorageTarget target, FormRowSet rows,
            String parentColumn, String parentValue) {
        if (rows == null || rows.isEmpty()) {
            return;
        }
        boolean scopeToParent = parentColumn != null && parentValue != null && !parentValue.isEmpty();
        List<String> uniqueFieldIds = new ArrayList<String>();
        Set<String> secondaryFields = ep.getSecondaryFieldIds();
        for (Map<String, String> col : ep.getColumns()) {
            if ("true".equalsIgnoreCase(col.get("uniqueKey"))) {
                String fieldId = col.get("fieldId");
                if (secondaryFields.contains(fieldId)) {
                    LogUtil.warn(getClassName(), "Unique key column " + fieldId + " is stored in the secondary table; replace-by-unique-keys skipped.");
                    return;
                }
                if (fieldId != null && !fieldId.isEmpty()) {
                    uniqueFieldIds.add(fieldId);
                }
            }
        }
        if (uniqueFieldIds.isEmpty()) {
            LogUtil.warn(getClassName(), "Replace-by-unique-keys requested but no unique-key columns are configured; skipping delete.");
            return;
        }

        FormRowSet toDelete = new FormRowSet();
        for (FormRow row : rows) {
            StringBuilder condition = new StringBuilder(" WHERE ");
            List<Object> params = new ArrayList<Object>();
            boolean first = true;
            for (String fieldId : uniqueFieldIds) {
                if (!first) {
                    condition.append(" AND ");
                }
                condition.append("e.customProperties.").append(fieldId).append(" = ?");
                params.add(row.getProperty(fieldId));
                first = false;
            }
            if (scopeToParent) {
                condition.append(" AND e.customProperties.").append(parentColumn).append(" = ?");
                params.add(parentValue);
            }
            FormRowSet existing = formDataDao.find(target.formDefId, target.tableName,
                    condition.toString(), params.toArray(), null, null, null, null);
            if (existing != null) {
                toDelete.addAll(existing);
            }
        }
        if (!toDelete.isEmpty()) {
            ep.deleteSecondaryRows(toDelete);
            formDataDao.delete(target.formDefId, target.tableName, toDelete);
        }
    }

    //
    // ---- Load binder (rebuild preview on edit) ----
    //

    @Override
    public FormRowSet load(Element element, String primaryKey, FormData formData) {
        FormRowSet rowSet = new FormRowSet();
        rowSet.setMultiRow(true);
        if (!(element instanceof ExcelImport)) {
            return rowSet;
        }
        if (primaryKey == null || primaryKey.isEmpty()) {
            return rowSet;
        }
        ExcelImport ep = (ExcelImport) element;
        FormRowSet existing = ep.findChildRows(primaryKey, formData);
        if (existing != null) {
            rowSet.addAll(existing);
        }
        return rowSet;
    }
}
