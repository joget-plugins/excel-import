<#assign base = "${request.contextPath}/plugin/org.joget.plugin.melkart.ExcelImport/">
<link rel="stylesheet" type="text/css" href="${base}css/excel-import.css?v=${resourceVersion!}" />

<div class="form-cell<#if element.properties.fullWidth! == 'true'> excel-import-fullwidth</#if>" data-ei-cell-id="${element.properties.id!}" data-ei-config="${(jsConfig!"{}")?html}" ${elementMetaData!}>
    <#if element.properties.label?? && element.properties.label?has_content>
        <label class="label" field-tooltip="${elementParamName!}">${element.properties.label} <span class="form-cell-validator">${decoration!}</span><#if error??> <span class="form-error-message">${error}</span></#if></label>
    <#elseif error??>
        <label class="label"><span class="form-error-message">${error}</span></label>
    </#if>

    <#assign eiReadonly = element.properties.readonly! == 'true' || element.properties.readonly! == 'readonly'>
    <#assign eiShowErrors = !eiReadonly || element.properties.readonlyShowErrors! == 'true'>
    <div class="excel-import-widget form-fileupload" id="excel-import-${element.properties.id!}-${element.properties.elementUniqueKey!}">
        <#if !eiReadonly>
        <div class="excel-import-dropzone">
            <span class="ei-icon">&#128228;</span>
            <span class="ei-text">${dropzoneText!}</span>
            <span class="ei-hint">.xlsx, .xls, .csv</span>
            <input type="file" accept=".xlsx,.xls,.csv,text/csv" style="display:none" />
        </div>
        <div class="excel-import-filebar form-fileupload">
            <span class="ei-fname"></span>
            <span class="excel-import-remove">&#10005; ${removeText!}</span>
        </div>
        </#if>
        <div class="excel-import-progress" style="display:none">
            <span class="ei-spinner"></span>
            <span class="ei-progress-text"></span>
            <div class="ei-progress-track" style="display:none"><div class="ei-progress-fill"></div></div>
        </div>
        <#if eiShowErrors>
        <div class="excel-import-error" style="display:none"></div>
        </#if>
        <div class="excel-import-summary" style="display:none"></div>
        <#if eiShowErrors>
        <#-- Skip-invalid mode: offers a downloadable .xlsx report of the rejected rows. -->
        <div class="excel-import-report" style="display:none">
            <button type="button" class="ei-report-btn"></button>
        </div>
        </#if>
    </div>
    <#-- Preview lives outside the widget so it always spans the full form width,
         independent of the field column width. Rendered only when not hidden. -->
    <#if element.properties.hidePreview! != 'true'>
        <div class="excel-import-preview excel-import-preview-block"
             id="excel-import-${element.properties.id!}-${element.properties.elementUniqueKey!}-preview"
             style="display:none"></div>
    </#if>

    <input type="hidden"
        class="excel-import-input"
        value="${value!?html}"
        name="${elementParamName!}"
        <#if element.properties.id??>data-element-id="${element.properties.id!}"</#if> />

    <#-- Carries the render-time resolved parent value through the submission, so store() does not
         depend on the original form-load URL request parameters (which the submit POST loses). -->
    <input type="hidden"
        class="excel-import-parent"
        value="${resolvedParentValue!?html}"
        name="${parentCarrierName!}" />

    <#-- Carries the selected file name through the submission so the file bar (name + remove) can
         be restored on a validation reload, when the browser-cleared file input no longer has it. -->
    <input type="hidden"
        class="excel-import-filename"
        value="${fileName!?html}"
        name="${fileNameCarrierName!}" />

    <script type="text/javascript">
        (function () {
            var base = "${base}js/";

            // Load a script once, even when several Excel Import elements are on the page.
            function loadOnce(src, cb) {
                var sel = 'script[data-ei-src="' + src + '"]';
                var existing = document.querySelector(sel);
                if (existing) {
                    if (existing.getAttribute("data-ei-loaded") === "1") { cb(); }
                    else { existing.addEventListener("load", cb); }
                    return;
                }
                var s = document.createElement("script");
                s.src = src;
                s.setAttribute("data-ei-src", src);
                s.onload = function () { s.setAttribute("data-ei-loaded", "1"); cb(); };
                document.head.appendChild(s);
            }

            function ensureLibs(cb) {
                loadOnce(base + "xlsx.full.min.js?v=${resourceVersion!}", function () {
                    loadOnce(base + "excel-import-lib.js?v=${resourceVersion!}", cb);
                });
            }

            var config = ${jsConfig!"{}"};
            config.fieldName = "${elementParamName!}";
            config.fileNameField = "${fileNameCarrierName!}";
            config.containerId = "excel-import-${element.properties.id!}-${element.properties.elementUniqueKey!}";
            config.readonly = ${eiReadonly?c};

            var start = function () {
                // The form builder re-renders and *appends* this element's markup every time the
                // properties are applied (the container id carries a fresh elementUniqueKey each
                // render), which stacks duplicate drop zones. Remove any earlier render of this same
                // element (matched by its stable id) so only the current one remains.
                var current = document.getElementById(config.containerId);
                var cell = current && current.closest ? current.closest(".form-cell") : null;
                if (cell) {
                    var dups = document.querySelectorAll('.form-cell[data-ei-cell-id="' + config.elementId + '"]');
                    for (var i = 0; i < dups.length; i++) {
                        if (dups[i] !== cell && dups[i].parentNode) {
                            dups[i].parentNode.removeChild(dups[i]);
                        }
                    }
                }
                ensureLibs(function () {
                    if (typeof window.initExcelImport === "function") {
                        window.initExcelImport(config);
                    }
                });
            };

            if (window.jQuery) { jQuery(start); }
            else if (document.readyState !== "loading") { start(); }
            else { document.addEventListener("DOMContentLoaded", start); }
        })();
    </script>
</div>
