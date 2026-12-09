# Docx to CAPS conversion workspace

## Plan and scope

1. **Review Word.** Keep the common DOCX picker and use the existing preservation engine, status, audit filters and download actions. Show unsupported and unconverted content before moving on.
2. **Map the same source.** The handoff uses the current structured HTML and matching audit in memory. The current explicit CAPS forms and supported layouts are reused; imported HTML + audit, saved selections, catalog bindings, corrosion allowance and rating remain explicit.
3. **Export and verify.** Keep typed CSV/XLSX, export audit and both Word review paths in the same tab. Do not change export admission, labeling, field provenance or what qualifies for a green mark.
4. **Prove compatibility.** Preserve the CAPS and Word/HTML diff tabs by moving the existing controls, not cloning them. Verify new and legacy paths, source changes, provisional status, and a real local benchmark. Keep private fixture data out of the repository.

The tab changes navigation and presentation, not the capability or correctness claims of the converter. No sample values are silently populated.

### Step 1 audit frame

Keep the actions for converting and downloading above the frame. Inside it, present the four statuses as a keyboard-operable single-choice group, with search beside them or wrapped below on narrow screens. Put the results in the middle and the range plus Previous/Next below. Search and status changes return to the first page. Distinguish no document converted from a search with no matches. This is the Word-to-HTML audit, not the separate CAPS transfer review.

### Matrix rule presets

In Map to CAPS, use **Choose DOCX and load tables**. This runs Word review and loads the same structured source for mapping. An already selected DOCX can be reused without uploading it again. Mapping fields stay hidden until tables are ready. When a preset fills the required fields, **View or edit mapping fields** stays collapsed; it opens when required input is missing. Set a piping class profile first when class-level values are needed. Click one of the seven matrix presets. A uniquely identified section fills the physical table, rows, applicable columns, and exact source marker; where multiple sections match, pick one by table, row span and MESC/DN columns. Review the editable values and click **Convert this section to CAPS**. This creates the mapping used by Step 3; the export file still uses the existing explicit field policy and catalog evidence.

The suggested rule comes from uniquely labeled preserved cells or a `caps-selection-set/v1` file loaded under **Load saved preset mappings**. A saved recipe is accepted only for its exact Word revision. The original five benchmark recipe files are not distributed with the app. Generic presets do not guess unlabeled axes, optional component fields, an unspecified run DN series, a catalog, corrosion allowance, or rating. The default CAPS layout is the editable 30-column layout unless the user chose a layout or uses a matching saved recipe. Blank marker means no literal is treated as an exclusion. Invalid rows inside a matched section are reported by the existing mapper, not silently dropped.

### Which Word review should I download?

- **Review Word:** Word-to-HTML review copy. Yellow = a detected change; magenta = content not converted to HTML. A conversion with no detected changes can correctly have zero yellow marks.
- **Export and verify:** Word transfer review. Yellow = HTML content not fully transferred to CAPS; green = content traced to an actual downloaded CSV/XLSX; magenta (pink) = a visible location for something omitted from HTML. An export made from a reconstructed DOCX requires its exact original source links to mark a separate original Word file.

The source recognizer also handles verified Native Word layouts with split nominal-diameter headings, multi-column run/branch or range tables, and separate bolt or thermowell title/header tables. Range layouts still ask for the run DN series if one is not stated. Selections remain editable and auditable.

### Defaults and export

The CAPS layout starts at **30 columns**. An explicit 28-column selection, approved class-profile import, or exact-source preset can still change it. Class input drafts are remembered in the same browser for this app; they are not applied automatically on reload. Clear them with **Clear remembered class values**.

**Continue to export** opens Step 3 even when there is no current mapping, and explains the required next action. With a current mapping, choose an approved export profile, **Check exportable rows**, then **Download mapped CSV**. If none pass, download the audit to see why.

If you do not have an export profile yet, choose **30-column export preset** or **28-column export preset** in Step 3. Enter the responsible person or team and a policy revision, review or edit the types, units, and explicit blank rules, and confirm your approval. Then check rows and download. Save the profile JSON for reuse; a preset alone is not an approval, and benchmark policies and output remain provisional.

### Source class rating and pre-export checks

CAPS-30 uses a unique numeric ASME rating from a preserved Word piping-class header with a class ID and revision. A different enabled class/revision cannot inherit it, conflicting headers remain unresolved, and explicit overrides stay visible in the audit. No design-pressure or component rating is used as the class rating. Step 3 shows unresolved class and catalogue fields before checking the export policy.

Original Word review distinguishes direct fields and exact point bounds from values derived from a range. Range endpoints and interior points are auditable against their original min/max values; those range-derived fields are not painted green. Download the original source-link audit to inspect the distinction.

Native assembly figures can be audited as component uses when the title, branch note, quantities, and literal MESC cells are present. An assembly use is not a standalone CAPS component row without an approved exact catalog match. The local coverage script distinguishes missing source codes, missing context and explicitly unmatched reference alternatives; it does not promote provisional catalog values.

After selecting a physical table or a matching preset section, review the **Selected Word table preview**. It shows numbered physical columns and Word rows, highlights mapped data rows and the code columns, and pages through longer tables. It reads preserved source text only, without changing the conversion; merged spans and unavailable cells are identified.

### Source-backed class inputs and the next step

A preserved Word header can supply Class number, Revision and ASME Rating
independently of an explicit class profile. Class identity must be unique.
A corrosion allowance is filled only when the header explicitly states its
unit (in the label or value) and the preserved values agree. Missing or
uncertain allowance stays blank. For a known Word class, the operator can
enter one allowance in mm or in; the paired value is derived. CAPS-30 inch
rounding is never assumed. The mapping audit distinguishes Word evidence,
entered values, and conversions, and the original Word copy stays unchanged.

An ordinary v2 catalog must match the current class and revision. On load,
the interface fills only identical CAPS column names; each row still needs
a unique match on the existing complete contextual key. Provisional catalogs,
unmatched keys, duplicates and unknown fields are not inferred. The export
policy still needs explicit review or an approved policy file.

The Next step card sits by the conversion result and focuses a relevant
control. It prioritizes missing class values, missing catalogue, unresolved
fields, export policy, the export check, then downloads. The existing audit,
manual bindings and partial output remain available.

### Find a source or mapping result

Step 2 has **Find in Word or CAPS mapping**. Search a component name, a
complete ten-digit MESC code (including any leading zeros), or a location
like `table 44 row 3`. The scope menu separates Word tables, mapped
candidates, and mapping issues or assembly uses. Open a result to see
the exact preserved Word cell and nearby rows. Find never changes which
section will be converted. Split codes are searchable in the current
mapping once that section has been converted.

If export finds no eligible rows because the component catalogue is
missing, Step 3 points directly to its file picker. The export audit
remains available. An export profile sets rules; it never fills catalogue
values.

A malformed catalogue or one for a different class/revision leaves the current
mapping intact. A valid replacement (or **Remove catalogue**) retains reviewed
table selections but invalidates earlier export checks. Review bindings, choose
**Recheck mapped rows**, then check exportable rows with the current export
profile. Only exact, documented bindings are suggested for a new catalogue;
previous manual bindings aren't assumed to apply. Imported benchmark selections
remain tied to their original provisional catalogue.
