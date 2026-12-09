"""Local-only 13421 coverage reconciliation. Requires openpyxl and PyMuPDF.

Pass the private original DOCX, paired PDF, reference workbook and exported
audit JSON as arguments. Prints aggregate evidence, never fixture records.
"""
import argparse
import hashlib
import json
import re
import zipfile
from collections import Counter
from pathlib import Path
from xml.etree import ElementTree as ET

import fitz
from openpyxl import load_workbook

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
EXACT_CODE = re.compile(r"^\d{10}$")
REV = re.compile(r"\brev\.?\s*([A-Z0-9]+)\b", re.I)


def text(node):
    return " ".join(t.text or "" for t in node.iter(W + "t"))


def physical_tables(source):
    with zipfile.ZipFile(source) as package:
        document = ET.fromstring(package.read("word/document.xml"))
        revisions = set()
        for part in package.namelist():
            if not re.fullmatch(r"word/header\d*\.xml", part):
                continue
            value = text(ET.fromstring(package.read(part)))
            if re.search(r"\b13421\b", value):
                revisions.update(r.upper() for r in REV.findall(value))
    tables = [
        [[text(c).strip() for c in row.findall(W + "tc")] for row in table.findall(W + "tr")]
        for table in document.iter(W + "tbl")
    ]
    return tables, sorted(revisions)


def scan_source(tables):
    full, split, pairs, assemblies, bolt_context = set(), set(), set(), Counter(), {}
    for i, rows in enumerate(tables):
        if not rows:
            continue
        for row in rows:
            full.update(v for v in row if EXACT_CODE.fullmatch(v))
        if len(rows) > 2 and rows[1][:2] == ["Item Description", "MESC"]:
            for row in rows[2:]:
                if len(row) <= 2 or not row[1].isdigit():
                    continue
                split.update(row[1] + v for v in row[2:] if v.isdigit() and EXACT_CODE.fullmatch(row[1] + v))
        if len(rows) > 2 and rows[0][:4] == ["Run", "x", "Branch", ""]:
            for row in rows[2:]:
                if len(row) >= 5 and row[0].isdigit() and row[2].isdigit():
                    pairs.update((v, int(row[0]), int(row[2])) for v in row[4:] if EXACT_CODE.fullmatch(v))
        if i < 2 or len(tables[i - 2]) != 1 or len(tables[i - 1]) != 1:
            continue
        title = tables[i - 2][0][0] if tables[i - 2][0] else ""
        heading = tables[i - 1][0]
        if heading and heading[0].lower().startswith("branch:") and re.search(
            r"\bDN\s+\d+\s+Fig\.\s*\w+\s+DN\s+\d+\s*[-–]\s*\d+$", title, re.I
        ):
            for row in rows:
                if len(row) == 3 and row[0] and row[1].isdigit() and EXACT_CODE.fullmatch(row[2]):
                    assemblies[(row[2], row[0])] += 1
        if heading[:5] == ["DN", "nr", "inch", "x", "mm"]:
            for row in rows:
                if len(row) == 6 and row[0].isdigit() and EXACT_CODE.fullmatch(row[5]):
                    bolt_context.setdefault(row[5], set()).add((int(row[0]), title))
    return full, split, pairs, assemblies, bolt_context


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    for opt in ("word", "pdf", "workbook", "audit"):
        parser.add_argument("--" + opt, type=Path, required=True)
    cfg = parser.parse_args()
    audit = json.loads(cfg.audit.read_text(encoding="utf-8-sig"))
    if audit["db"]["referenceSha"] != hashlib.sha256(cfg.workbook.read_bytes()).hexdigest():
        raise ValueError("Workbook does not match the export audit reference hash")
    rows = list(load_workbook(cfg.workbook, read_only=True, data_only=True).active.values)
    ledger = {i: dict(zip(rows[0], r)) for i, r in enumerate(rows[1:], 2) if r[rows[0].index("MESC number")] is not None}
    used = set()
    for row in audit["accepted"]:
        hits = {i for f in row["fieldEvidence"] for i in f.get("evidence", {}).get("referenceRows", [])}
        if len(hits) != 1 or not hits <= ledger.keys() or hits & used:
            raise ValueError("Cannot establish one exact reference row for each accepted export row")
        used.update(hits)
    tables, word_revisions = physical_tables(cfg.word)
    full, split, pairs, assemblies, bolt_context = scan_source(tables)
    with fitz.open(cfg.pdf) as pdf:
        pdf_front = pdf[0].get_text()
    missing = Counter()
    class_groups = Counter()
    by_alternative = Counter(
        (str(r["MESC number"]), r["Short name"], r["Size 1 (DN)"], r["Size 2 (DN)"])
        for r in ledger.values() if r["Comp Group"] in {"FI", "RF"}
    )
    for row_id in ledger.keys() - used:
        r = ledger[row_id]
        group = r["Comp Group"]
        code = str(r["MESC number"])
        k = code, r["Short name"], r["Size 1 (DN)"], r["Size 2 (DN)"]
        class_groups[group] += 1
        if group == "VS" and code not in full | split:
            reason = "no_exact_native_valve_code"
        elif ((group == "FI" and code in split) or (group == "RF" and (code, *k[2:]) in pairs)) and by_alternative[k] > 1:
            reason = "one_native_fitting_key_multiple_reference_material_or_application_rows"
        elif (code, r["Comp Description"]) in assemblies and group in {"FL", "LI"}:
            reason = "named_assembly_use_requires_approved_catalog"
        elif group == "OT" and "lap" in (r["Comp Description bolts"] or "").lower():
            if any(candidate_dn == r["Pipe dia (DN)"] and "lap" in title.lower() for candidate_dn, title in bolt_context.get(code, [])):
                reason = "other_uncovered"
            elif (code, r["Comp Description"]) in assemblies:
                reason = "bolt_appears_as_assembly_quantity_but_not_under_required_bolt_heading"
            elif code in bolt_context:
                reason = "bolt_code_seen_but_no_matching_dn_and_lap_heading"
            else:
                reason = "bolt_code_absent_from_native_bolt_tables"
        else:
            reason = "other_uncovered"
        missing[reason] += 1

    print(json.dumps({
        "revisions": {
            "nativeWordHeaders": word_revisions,
            "pairedPdfFrontPage": sorted(set(REV.findall(pdf_front))),
            "referenceWorkbook": sorted({r["Rev."] for r in ledger.values()}),
        },
        "referenceRows": len(ledger),
        "matchedByExportReceipt": len(used),
        "uncoveredRows": len(ledger) - len(used),
        "uncoveredByReferenceGroup": dict(sorted(class_groups.items())),
        "uncoveredByEvidence": dict(sorted(missing.items())),
        "nativeAssemblyUseOccurrences": sum(assemblies.values()),
        "nativeAssemblyUniqueCodeDescriptionPairs": len(assemblies),
    }, indent=2))


if __name__ == "__main__":
    main()
