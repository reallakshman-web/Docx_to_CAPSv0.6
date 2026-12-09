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

Seven labeled icons cover the existing source layouts: single-DN column matrix, run/branch pairs, branch/run ranges, bolt variants in a column or heading, thermowell lengths, and assembly uses. They activate the corresponding explicit form fields without changing a selection, CAPS schema, DB, class values, marker or coordinates. A changed mode invalidates stale preview and typed export results. The active layout is shown on both the icon and the manual selector.

### Which Word review should I download?

- **Review Word:** Word-to-HTML review copy. Yellow = a detected change; magenta = content not converted to HTML. A conversion with no detected changes can correctly have zero yellow marks.
- **Export and verify:** Word transfer review. Yellow = HTML content not fully transferred to CAPS; green = content traced to an actual downloaded CSV/XLSX; magenta (pink) = a visible location for something omitted from HTML. An export made from a reconstructed DOCX requires its exact original source links to mark a separate original Word file.
