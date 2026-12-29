package org.joget.plugin.melkart;

import java.util.HashMap;
import java.util.Map;
import org.joget.apps.app.model.HashVariableSupportedMapImpl;
import org.joget.apps.form.model.FormRow;
import org.joget.apps.form.model.FormRowSet;
import org.junit.Test;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertNotSame;

public class ToolRowsTest {

    @Test
    public void importedHashVariablesReachTheToolUnevaluated() {
        FormRow row = new FormRow();
        row.setId("r1");
        row.setProperty("code", "A1");
        row.setProperty("note", "#envVariable.secret#");
        FormRowSet saved = new FormRowSet();
        saved.add(row);

        Map<String, Object> properties = new HashVariableSupportedMapImpl<String, Object>(new HashMap<String, Object>());
        properties.put("rows", ExcelImportBinder.toolRows(saved));
        Map<String, Object> rewrapped = new HashVariableSupportedMapImpl<String, Object>(properties);

        FormRow toolRow = ((FormRowSet) rewrapped.get("rows")).get(0);
        assertNotSame(row, toolRow);
        assertEquals("r1", toolRow.getId());
        assertEquals("A1", toolRow.getProperty("code"));
        assertEquals("#envVariable.secret#", toolRow.getProperty("note"));

        toolRow.setProperty("code", "changed");
        assertEquals("A1", row.getProperty("code"));
    }
}
