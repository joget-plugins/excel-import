package org.joget.plugin.melkart;

import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import org.json.JSONArray;
import org.json.JSONObject;
import org.junit.Test;

import static org.junit.Assert.assertEquals;
import static org.junit.Assert.assertFalse;
import static org.junit.Assert.assertTrue;

public class ReferenceMatchTest {

    private static class Fixture extends ExcelImport {
        @Override
        protected String customMsg(String property, String key) {
            return property + ":{0}";
        }

        @Override
        protected Map<String, List<RefHit>> lookupReferences(Map<String, String> col, List<String> extraFields, Set<String> targets) {
            Map<String, List<RefHit>> hits = new HashMap<String, List<RefHit>>();
            if ("categories".equals(col.get("refTable"))) {
                addRecord(hits, targets, "cat1", "Chirurgie");
                addRecord(hits, targets, "cat2", "[{\"locale\":\"fr\",\"value\":\"M\u00e9decine\"}]");
                return hits;
            }
            String[][] records = {{"p1", "Consultation", "cat1", "A1"}, {"p2", "Consultation", "cat1", "B2"},
                {"p3", "Consultation", "cat2", "A1"}, {"p4", "Radio", "cat2", null}};
            for (String[] r : records) {
                String[] extra = new String[extraFields.size()];
                for (int i = 0; i < extra.length; i++) {
                    extra[i] = "category".equals(extraFields.get(i)) ? r[2] : r[3];
                }
                addRecord(hits, targets, r[0], r[1], extra);
            }
            return hits;
        }
    }

    private static Map<String, String> col(String header, String type, String table, String extra) {
        Map<String, String> c = new HashMap<String, String>();
        c.put("excelHeader", header);
        c.put("fieldId", "");
        c.put("type", type);
        c.put("refTable", table);
        c.put("refExtraMatch", extra);
        return c;
    }

    private static JSONObject row(String label, String category, String code) {
        return new JSONObject().put("Prestation", label).put("Categorie", category).put("Code", code);
    }

    private static ExcelImport.ScriptResult resolve(String extra, String categoryType, JSONObject... rows) {
        List<Map<String, String>> columns = new ArrayList<Map<String, String>>(Arrays.asList(
                col("Prestation", "reference", "prestations", extra),
                col("Categorie", categoryType, "categories", ""),
                col("Code", "", "", "")));
        ExcelImport.ScriptResult result = new ExcelImport.ScriptResult();
        new Fixture().resolveReferences(new JSONArray(Arrays.asList(rows)), columns, false, result);
        return result;
    }

    private static final String EXTRA = "category=categorie; code_ccam=Code";

    @Test
    public void combinationResolvesPerRow() {
        ExcelImport.ScriptResult r = resolve(EXTRA, "reference",
                row("consultation", "chirurgie", "a1"), row("Consultation", "Chirurgie", "B2"),
                row("Consultation", "medecine", ""), row("p2", "", ""));
        assertTrue(r.isEmpty());
        Map<Integer, String> ids = r.resolved.get("Prestation");
        assertEquals("p1", ids.get(0));
        assertEquals("p2", ids.get(1));
        assertEquals("p3", ids.get(2));
        assertEquals("p2", ids.get(3));
    }

    @Test
    public void plainColumnHoldingTheStoredId() {
        ExcelImport.ScriptResult r = resolve(EXTRA, "", row("Consultation", "cat1", "B2"));
        assertTrue(r.isEmpty());
        assertEquals("p2", r.resolved.get("Prestation").get(0));
    }

    @Test
    public void errors() {
        ExcelImport.ScriptResult r = resolve(EXTRA, "reference",
                row("Consultation", "Chirurgie", ""), row("Radio", "Chirurgie", ""), row("Consultation", "nope", "A1"));
        assertEquals("msgRefAmbiguous:Prestation + Categorie + Code", r.rowErrors.get(0).get(0)[1]);
        assertEquals("msgRefNotFound:Prestation + Categorie + Code", r.rowErrors.get(1).get(0)[1]);
        assertEquals(1, r.rowErrors.get(2).size());
        assertEquals("Categorie", r.rowErrors.get(2).get(0)[0]);
    }

    @Test
    public void withoutExtraFieldsNothingChanges() {
        ExcelImport.ScriptResult r = resolve("", "reference",
                row("Consultation", "Chirurgie", "A1"), row("Radio", "Chirurgie", "A1"));
        assertEquals("msgRefAmbiguous:Prestation", r.rowErrors.get(0).get(0)[1]);
        assertEquals("p4", r.resolved.get("Prestation").get(1));
    }

    @Test
    public void badConfigurationBlocks() {
        assertFalse(resolve("category=Unknown", "reference", row("Radio", "", "")).fileErrors.isEmpty());
        assertFalse(resolve("category", "reference", row("Radio", "", "")).fileErrors.isEmpty());
    }
}
