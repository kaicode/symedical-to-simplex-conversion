#!/usr/bin/env python3
"""
Convert an Israel SNOMED CT edition exported in Symedical text-file format into
the Simplex toolkit concept-import spreadsheet format.

Only concepts whose SNOMED CT code contains a given namespace string
(default "1000316", the Israel namespace) are extracted. For each concept:
  - Preferred term is taken from the Terms.txt file (TermOriginal column).
  - Synonyms are taken from the Alias.txt file, rows where AliasPurpose == "Alternate"
    (Fully Specified Name and Description rows are excluded), deduplicated against
    the preferred term and against each other.
  - Parent is taken from the main relationship text file, rows where
    Relationship == "Has Child" and the child is one of our extracted concepts.
    Where a concept has more than one candidate parent, the FIRST parent found
    (in source file order) is used - no terminology-server subsumption check is
    performed by this script.
  - Concept Identifier (column C) is populated with the original SNOMED CT code
    of the concept (this deliberately overrides the Simplex template's own
    instruction to leave that column blank for auto-generated IDs).

Two workbooks and two translation-term CSVs are produced in --output-dir:
  1. <output-name>.xlsx           - the Simplex import sheet.
  2. <output-name>_Report.xlsx    - a decisions report with tabs:
       Summary, Multi-Parent Resolutions, No Parent Found, Inactive Concepts.
       Concepts with no parent are excluded from the import sheet and listed on
       the No Parent Found tab.
  3. <output-name>_terms_en.csv   - English translation terms (context,target).
  4. <output-name>_terms_he.csv   - Hebrew translation terms (context,target).

Translation terms are extracted from Alias.txt rows where SourceCode contains
the namespace and AliasPurpose is "Alternate". Each CSV has columns context,target
where context is TermSourceCode (concept id) and target is TermOriginal (trimmed).
The Language column is ignored; Hebrew terms are detected by Hebrew Unicode
characters in the term text. All other terms go to the English CSV.

Usage:
    python convert_symedical_to_simplex.py \
        --symedical-dir /path/to/symedical/export \
        --output-dir /path/to/output \
        [--namespace 1000316] \
        [--relationship-file NAME.txt] [--terms-file NAME_Terms.txt] [--alias-file NAME_Alias.txt] \
        [--output-name Israel_Simplex_Import]

If --relationship-file / --terms-file / --alias-file are not given, the script
auto-detects them inside --symedical-dir by filename suffix
("_Terms.txt", "_Alias.txt", and the remaining catalog-named .txt file for
relationships). Manifest-*.txt files are ignored.
"""

import argparse
import csv
import glob
import os
import re
import sys
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("This script requires openpyxl. Install it with: pip install openpyxl")


# ---------------------------------------------------------------------------
# Hardcoded Simplex import template header (column A-E), matching the
# Simplex concept-import spreadsheet as of this writing. Column CA (branch
# timestamp marker) is intentionally NOT reproduced here since it is
# specific to a given Simplex branch/session.
# ---------------------------------------------------------------------------
_HEBREW_RE = re.compile(r"[\u0590-\u05FF]")


def is_hebrew(term):
    return bool(_HEBREW_RE.search(term))


HEADERS = [
    "Parent Concept Identifier\nOnly one can be given per concept.",
    "Parent Concept Term\nThis is just for reference.",
    "Concept Identifier\nDo not change this column.\nConcept identifiers will be generated.",
    "Active\nEnter true for active concepts or false to inactivate a concept.",
    ("Terms in English, US dialect. This term is required.\n"
     "The first term will be the preferred term.\n"
     "Each additional synonym should use a new row. There is no need to repeat the values in columns A to D."),
]


def find_input_files(symedical_dir, relationship_file, terms_file, alias_file):
    """Auto-detect the three Symedical export files if not explicitly given."""
    def resolve(explicit, pattern, label):
        if explicit:
            path = explicit if os.path.isabs(explicit) else os.path.join(symedical_dir, explicit)
            if not os.path.isfile(path):
                sys.exit(f"{label} file not found: {path}")
            return path
        matches = glob.glob(os.path.join(symedical_dir, pattern))
        if len(matches) == 1:
            return matches[0]
        if len(matches) == 0:
            sys.exit(f"Could not auto-detect {label} file (pattern {pattern!r} matched nothing in {symedical_dir}). "
                      f"Pass it explicitly.")
        sys.exit(f"Multiple candidates for {label} file: {matches}. Pass it explicitly.")

    terms_path = resolve(terms_file, "*_Terms.txt", "Terms")
    alias_path = resolve(alias_file, "*_Alias.txt", "Alias")

    if relationship_file:
        rel_path = resolve(relationship_file, None, "Relationship")
    else:
        all_txt = glob.glob(os.path.join(symedical_dir, "*.txt"))
        candidates = [
            f for f in all_txt
            if not f.endswith("_Terms.txt")
            and not f.endswith("_Alias.txt")
            and not os.path.basename(f).startswith("Manifest-")
            and os.path.basename(f).lower() not in ("requirements.txt", "readme.txt")
        ]
        if len(candidates) == 1:
            rel_path = candidates[0]
        elif len(candidates) == 0:
            sys.exit(f"Could not auto-detect the relationship file in {symedical_dir}. Pass it with --relationship-file.")
        else:
            sys.exit(f"Multiple candidates for the relationship file: {candidates}. Pass one explicitly with --relationship-file.")

    return rel_path, terms_path, alias_path


def load_terms(terms_path, namespace):
    """Return (all_terms: code -> term text, israel_terms: code -> (term, active_bool))."""
    all_terms = {}
    israel_terms = {}
    with open(terms_path, encoding="utf-8", errors="replace") as f:
        header = f.readline().rstrip("\n").split("|")
        try:
            active_idx = header.index("Active")
        except ValueError:
            sys.exit(f"Terms file is missing an 'Active' column: {terms_path}")
        for line in f:
            parts = line.rstrip("\n").split("|")
            if len(parts) <= active_idx:
                continue
            code = parts[0]
            term = parts[2].strip()
            active_flag = parts[active_idx]
            all_terms[code] = term
            if namespace in code:
                israel_terms[code] = (term, active_flag == "1")
    return all_terms, israel_terms


def load_translation_terms(alias_path, namespace):
    """Yield (concept_id, term) for Alternate Alias rows with namespace in SourceCode."""
    with open(alias_path, encoding="utf-8", errors="replace") as f:
        header = f.readline().rstrip("\n").split("|")
        try:
            purpose_idx = header.index("AliasPurpose")
            tsc_idx = header.index("TermSourceCode")
            sc_idx = header.index("SourceCode")
            term_idx = header.index("TermOriginal")
        except ValueError as exc:
            sys.exit(f"Alias file is missing a required column ({exc}): {alias_path}")
        for line in f:
            parts = line.rstrip("\n").split("|")
            if len(parts) <= max(purpose_idx, tsc_idx, sc_idx, term_idx):
                continue
            if parts[purpose_idx] != "Alternate":
                continue
            source_code = parts[sc_idx]
            if namespace in source_code:
                yield parts[tsc_idx], parts[term_idx].strip()


def load_synonyms(alias_path, israel_codes):
    """Return code -> ordered list of raw 'Alternate' synonym texts (not yet deduped)."""
    raw_alt = defaultdict(list)
    with open(alias_path, encoding="utf-8", errors="replace") as f:
        f.readline()  # header
        for line in f:
            parts = line.rstrip("\n").split("|")
            if len(parts) < 4:
                continue
            code, purpose, text = parts[0], parts[1], parts[3].strip()
            if code in israel_codes and purpose == "Alternate":
                raw_alt[code].append(text)
    return raw_alt


def dedupe_synonyms(preferred, raw_synonyms):
    seen = {preferred}
    ordered = []
    for s in raw_synonyms:
        if s not in seen:
            ordered.append(s)
            seen.add(s)
    return ordered


def load_parents(relationship_path, israel_codes):
    """Return child_code -> ordered list of candidate parent codes (source file order, deduped)."""
    parent_of = defaultdict(list)
    with open(relationship_path, encoding="utf-8", errors="replace") as f:
        f.readline()  # header
        for line in f:
            parts = line.rstrip("\n").split("|")
            if len(parts) < 3:
                continue
            parent, rel, child = parts[0], parts[1], parts[2]
            if rel != "Has Child":
                continue
            if child in israel_codes:
                parent_of[child].append(parent)
    # dedupe while preserving order
    return {child: list(dict.fromkeys(parents)) for child, parents in parent_of.items()}


def build_concepts(namespace, relationship_path, terms_path, alias_path):
    all_terms, israel_terms = load_terms(terms_path, namespace)
    raw_alt = load_synonyms(alias_path, israel_terms.keys())
    parent_of = load_parents(relationship_path, israel_terms.keys())

    concepts = []
    no_parent = []
    multi_parent_log = []
    for code, (pref, active) in israel_terms.items():
        candidates = parent_of.get(code, [])
        chosen = candidates[0] if candidates else None
        if not chosen:
            no_parent.append({
                "code": code,
                "active": active,
                "preferred": pref,
            })
            continue

        if len(candidates) > 1:
            multi_parent_log.append({
                "concept_code": code,
                "concept_term": pref,
                "candidate_parents": [{"code": c, "term": all_terms.get(c, "")} for c in candidates],
                "chosen_parent_code": chosen,
                "chosen_parent_term": all_terms.get(chosen, ""),
            })
        synonyms = dedupe_synonyms(pref, raw_alt.get(code, []))
        concepts.append({
            "code": code,
            "active": active,
            "preferred": pref,
            "synonyms": synonyms,
            "parent_id": chosen,
            "parent_term": all_terms.get(chosen, ""),
        })

    inactive = [c for c in concepts if not c["active"]]

    return concepts, multi_parent_log, no_parent, inactive


# ---------------------------------------------------------------------------
# Output writers
# ---------------------------------------------------------------------------

def write_terms_csvs(terms, output_dir, output_name):
    """Write English and Hebrew translation-term CSVs; return (en_count, he_count)."""
    en_path = os.path.join(output_dir, f"{output_name}_terms_en.csv")
    he_path = os.path.join(output_dir, f"{output_name}_terms_he.csv")
    en_count = 0
    he_count = 0
    with open(en_path, "w", encoding="utf-8", newline="") as en_f, \
         open(he_path, "w", encoding="utf-8", newline="") as he_f:
        en_writer = csv.writer(en_f)
        he_writer = csv.writer(he_f)
        en_writer.writerow(["context", "target"])
        he_writer.writerow(["context", "target"])
        for context, target in terms:
            if is_hebrew(target):
                he_writer.writerow([context, target])
                he_count += 1
            else:
                en_writer.writerow([context, target])
                en_count += 1
    return en_count, he_count, en_path, he_path


def write_import_sheet(concepts, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet0"
    for i, h in enumerate(HEADERS, start=1):
        ws.cell(row=1, column=i, value=h)

    row_idx = 2
    for c in concepts:
        ws.cell(row=row_idx, column=1, value=c["parent_id"])
        ws.cell(row=row_idx, column=2, value=c["parent_term"])
        ws.cell(row=row_idx, column=3, value=c["code"])
        ws.cell(row=row_idx, column=4, value="true" if c["active"] else "false")
        ws.cell(row=row_idx, column=5, value=c["preferred"])
        row_idx += 1
        for syn in c["synonyms"]:
            ws.cell(row=row_idx, column=5, value=syn)
            row_idx += 1

    wb.save(output_path)


def _style_header(ws, headers, col_widths):
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(name="Arial", bold=True)
    for i, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


def _style_body(ws):
    body_font = Font(name="Arial")
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.font = body_font
            cell.alignment = Alignment(wrap_text=True, vertical="top")


def write_report(concepts, multi_parent_log, no_parent, inactive, namespace, output_path,
                 translation_term_counts=None):
    wb = openpyxl.Workbook()

    # --- Summary ---
    ws = wb.active
    ws.title = "Summary"
    rows = [
        ["Conversion report: Israel Symedical -> Simplex import format", ""],
        ["Namespace filter applied", f'Concept code contains "{namespace}"'],
        ["Total concepts matching namespace filter", len(concepts) + len(no_parent)],
        ["Concepts included in import", len(concepts)],
        ["Active concepts", sum(1 for c in concepts if c["active"])],
        ["Inactive/retired concepts (included, Active=false)", len(inactive)],
        ["Concepts with a single parent", len(concepts) - len(multi_parent_log)],
        ["Concepts with multiple candidate parents", len(multi_parent_log)],
        ["  - resolution method", "First parent in source file order (no terminology-server check)"],
        ["Concepts with no parent found (skipped, excluded from import)", len(no_parent)],
        ["Preferred term source", "Terms.txt (TermOriginal), trimmed of whitespace"],
        ["Synonym source", "Alias.txt rows where AliasPurpose = 'Alternate' only"],
        ["Synonym rules", "Fully Specified Name and Description rows excluded; duplicates of the preferred term or of each other dropped"],
        ["Concept Identifier column", "Populated with the original Israel SNOMED CT code (overrides template's default blank/auto-generated instruction)"],
    ]
    if translation_term_counts is not None:
        en_count, he_count = translation_term_counts
        rows.extend([
            ["Translation terms extracted (English CSV)", en_count],
            ["Translation terms extracted (Hebrew CSV)", he_count],
            ["Translation term context column", "TermSourceCode (concept id)"],
            ["Translation term filter", f'SourceCode contains "{namespace}", AliasPurpose = "Alternate"'],
            ["Translation term language split", "Hebrew Unicode characters in term text; all others -> English CSV"],
        ])
    for r in rows:
        ws.append(r)
    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 55
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in row:
            cell.font = Font(name="Arial")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws["A1"].font = Font(name="Arial", bold=True, size=13)
    ws.freeze_panes = "A2"

    # --- Multi-Parent Resolutions ---
    ws2 = wb.create_sheet("Multi-Parent Resolutions")
    _style_header(ws2, ["Concept Code", "Concept Term", "Candidate Parent Codes",
                         "Candidate Parent Terms", "Chosen Parent Code", "Chosen Parent Term",
                         "Resolution Method"],
                  [16, 40, 28, 45, 18, 35, 40])
    for m in sorted(multi_parent_log, key=lambda x: x["concept_code"]):
        cand_codes = "; ".join(c["code"] for c in m["candidate_parents"])
        cand_terms = "; ".join(c["term"] for c in m["candidate_parents"])
        ws2.append([m["concept_code"], m["concept_term"], cand_codes, cand_terms,
                    m["chosen_parent_code"], m["chosen_parent_term"],
                    "First parent in source file order"])
    _style_body(ws2)

    # --- No Parent Found ---
    ws3 = wb.create_sheet("No Parent Found")
    _style_header(ws3, ["Concept Code", "Concept Term", "Active", "Note"], [16, 45, 10, 55])
    for n in sorted(no_parent, key=lambda x: x["code"]):
        ws3.append([n["code"], n["preferred"], "true" if n["active"] else "false",
                    "No 'Has Child' relationship pointing to this concept in source data; "
                    "excluded from import sheet"])
    _style_body(ws3)

    # --- Inactive Concepts ---
    ws4 = wb.create_sheet("Inactive Concepts")
    _style_header(ws4, ["Concept Code", "Concept Term", "Note"], [16, 45, 55])
    for n in inactive:
        ws4.append([n["code"], n["preferred"],
                    "Source Active flag = 0 / IsRetired = True; included with Active=false"])
    _style_body(ws4)

    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--symedical-dir", required=True, help="Directory containing the Symedical export text files")
    parser.add_argument("--output-dir", required=True, help="Directory to write the output workbooks to")
    parser.add_argument("--namespace", default="1000316", help='Namespace substring to filter concept codes on (default: "1000316")')
    parser.add_argument("--relationship-file", default=None, help="Filename (relative to --symedical-dir, or absolute) of the main relationship export. Auto-detected if omitted.")
    parser.add_argument("--terms-file", default=None, help="Filename of the *_Terms.txt export. Auto-detected if omitted.")
    parser.add_argument("--alias-file", default=None, help="Filename of the *_Alias.txt export. Auto-detected if omitted.")
    parser.add_argument("--output-name", default="Israel_Simplex_Import", help="Base name (no extension) for the output workbooks")
    args = parser.parse_args()

    os.makedirs(args.output_dir, exist_ok=True)

    rel_path, terms_path, alias_path = find_input_files(
        args.symedical_dir, args.relationship_file, args.terms_file, args.alias_file
    )
    print(f"Relationship file: {rel_path}")
    print(f"Terms file:        {terms_path}")
    print(f"Alias file:        {alias_path}")

    concepts, multi_parent_log, no_parent, inactive = build_concepts(
        args.namespace, rel_path, terms_path, alias_path
    )
    print(f"Matched {len(concepts) + len(no_parent)} concepts in namespace; "
          f"included {len(concepts)} ({sum(1 for c in concepts if c['active'])} active, "
          f"{len(inactive)} inactive), skipped {len(no_parent)} with no parent")

    import_path = os.path.join(args.output_dir, f"{args.output_name}.xlsx")
    report_path = os.path.join(args.output_dir, f"{args.output_name}_Report.xlsx")

    translation_terms = list(load_translation_terms(alias_path, args.namespace))
    en_count, he_count, en_path, he_path = write_terms_csvs(
        translation_terms, args.output_dir, args.output_name
    )

    write_import_sheet(concepts, import_path)
    write_report(
        concepts, multi_parent_log, no_parent, inactive, args.namespace, report_path,
        translation_term_counts=(en_count, he_count),
    )

    print(f"Wrote: {import_path}")
    print(f"Wrote: {report_path}")
    print(f"Wrote: {en_path} ({en_count} English translation terms)")
    print(f"Wrote: {he_path} ({he_count} Hebrew translation terms)")


if __name__ == "__main__":
    main()
