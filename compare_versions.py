# compare_versions.py
"""
Entry point: Compare two Excel workbook versions and print a diff report.

Usage:
    python compare_versions.py <old_workbook.xlsx> <new_workbook.xlsx>

Output:
    - Prints a summary (added / removed / modified / unchanged counts)
    - Prints per-sheet differences with old and new formulas
    - Optionally saves the full diff as JSON when --save is passed

Example:
    python compare_versions.py v1.xlsx v2.xlsx
    python compare_versions.py v1.xlsx v2.xlsx --save diff_report.json
"""

import os
import sys
import json
import datetime
from dotenv import load_dotenv

load_dotenv(dotenv_path=os.path.join(os.path.dirname(__file__), 'config', '.env'))

from src.reader import load_excel_workbook
from src.formula_extractor import extract_formulas
from src.mapping import get_business_column_mapping
from src.formula_normalizer import normalize_all_formulas
from src.formula_comparator import compare_workbooks, generate_summary
from src.semantic_comparator import batch_compare, generate_semantic_summary
# from src.math_equivalence import find_equivalent_pairs
# from src.comparison_validator import validate_results, generate_validation_report


def _print_summary(summary: dict):
    """Print the comparison summary in a readable way."""
    print("\n" + "=" * 55)
    print("  FORMULA COMPARISON SUMMARY")
    print("=" * 55)

    if summary["sheets_added"]:
        print(f"  New sheets added  : {', '.join(summary['sheets_added'])}")
    if summary["sheets_removed"]:
        print(f"  Sheets removed    : {', '.join(summary['sheets_removed'])}")
    if summary["sheets_with_changes"]:
        print(f"  Sheets changed    : {', '.join(summary['sheets_with_changes'])}")

    print(f"\n  Formulas added    : {summary['total_added']}")
    print(f"  Formulas removed  : {summary['total_removed']}")
    print(f"  Formulas modified : {summary['total_modified']}")
    print(f"    ↳ Semantic changes (logic changed) : {summary['semantic_changes']}")
    print(f"    ↳ Reference shifts (address only)  : {summary['reference_shifts']}")
    print(f"  Formulas unchanged: {summary['total_unchanged']}")
    print(f"  Total changes     : {summary['total_changes']}")
    print("=" * 55)


def _print_sheet_diff(sheet_name: str, diff: dict):
    """Print detailed changes for one sheet."""
    print(f"\n── Sheet: {sheet_name} " + "─" * 30)

    # Added
    if diff["added"]:
        print(f"\n  [ADDED] {len(diff['added'])} formula(s)")
        for cell, formula in sorted(diff["added"].items()):
            print(f"    {cell:>6}  +  {formula}")

    # Removed
    if diff["removed"]:
        print(f"\n  [REMOVED] {len(diff['removed'])} formula(s)")
        for cell, formula in sorted(diff["removed"].items()):
            print(f"    {cell:>6}  -  {formula}")

    # Modified
    if diff["modified"]:
        print(f"\n  [MODIFIED] {len(diff['modified'])} formula(s)")
        for cell, info in sorted(diff["modified"].items()):
            label = "SEMANTIC" if info["change_type"] == "semantic_change" else "REF-SHIFT"
            print(f"    {cell:>6}  [{label}]")
            print(f"           OLD: {info['old_formula']}")
            print(f"           NEW: {info['new_formula']}")
            if info["old_normalized"] and info["old_normalized"] != info["old_formula"]:
                print(f"           OLD (normalized): {info['old_normalized']}")
                print(f"           NEW (normalized): {info['new_normalized']}")


def main():
    # ── Argument parsing ──────────────────────────────────────────────────────
    args = sys.argv[1:]
    save_path = None

    if "--save" in args:
        idx = args.index("--save")
        save_path = args[idx + 1] if idx + 1 < len(args) else "diff_report.json"
        args = [a for a in args if a not in ("--save", save_path)]

    if len(args) != 2:
        print("Usage: python compare_versions.py <old.xlsx> <new.xlsx> [--save output.json]")
        sys.exit(1)

    old_path, new_path = args[0], args[1]

    # ── Load workbooks ────────────────────────────────────────────────────────
    print(f"Loading OLD: {os.path.basename(old_path)}")
    wb_old = load_excel_workbook(old_path)

    print(f"Loading NEW: {os.path.basename(new_path)}")
    wb_new = load_excel_workbook(new_path)

    # ── Extract formulas ──────────────────────────────────────────────────────
    print("Extracting formulas...")
    formulas_old = extract_formulas(wb_old)
    formulas_new = extract_formulas(wb_new)

    # ── Build business-name mappings ──────────────────────────────────────────
    print("Building column mappings...")
    mapping_old = get_business_column_mapping(wb_old)
    mapping_new = get_business_column_mapping(wb_new)

    # ── Normalize formulas (replace cell refs with business names) ────────────
    print("Normalizing formulas...")
    norm_old = normalize_all_formulas(formulas_old, mapping_old)
    norm_new = normalize_all_formulas(formulas_new, mapping_new)

    # ── Run raw comparison ────────────────────────────────────────────────────
    print("Comparing (raw)...")
    diff    = compare_workbooks(formulas_old, formulas_new, norm_old, norm_new)
    summary = generate_summary(diff)

    # ── Run semantic / business-meaning comparison ────────────────────────────
    print("Comparing (business meaning)...")
    semantic_results = batch_compare(formulas_old, formulas_new, mapping_old, mapping_new)
    semantic_summary = generate_semantic_summary(semantic_results)

    # ── Print raw diff ────────────────────────────────────────────────────────
    _print_summary(summary)
    for sheet_name, sheet_diff in diff["sheet_diffs"].items():
        _print_sheet_diff(sheet_name, sheet_diff)

    # ── Print semantic summary ────────────────────────────────────────────────
    print("\n" + "=" * 55)
    print("  BUSINESS-MEANING COMPARISON")
    print("=" * 55)
    print(f"  Same meaning (ref shift only) : {semantic_summary['same_meaning_count']}")
    print(f"  Different meaning             : {semantic_summary['different_meaning_count']}")
    if semantic_summary["change_type_breakdown"]:
        print("\n  Change-type breakdown:")
        for ct, count in semantic_summary["change_type_breakdown"].items():
            print(f"    {ct:<30} {count}")
    if semantic_summary["cells_with_changes"]:
        print("\n  Cells with meaning changes:")
        for entry in semantic_results.items():
            sheet, sheet_res = entry
            for cell, info in sorted(sheet_res.items()):
                if info["result"] == "different_meaning":
                    print(f"    {sheet}!{cell:<8}  [{info['change_type']}]")
                    print(f"      {info['description']}")
                    print(f"      OLD: {info['old_normalized']}")
                    print(f"      NEW: {info['new_normalized']}")
    print("=" * 55)

#    # ── Math equivalence: cells that look different but compute the same value ──
#    # equiv_pairs = find_equivalent_pairs(
#    #     semantic_results, formulas_old, formulas_new, mapping_old, mapping_new
#    # )
#    # if equiv_pairs:
#    #     print("\n" + "=" * 55)
#    #     print("  MATHEMATICALLY EQUIVALENT REWRITES")
#    #     print("=" * 55)
#    #     print(f"  {len(equiv_pairs)} cell(s) are flagged 'different_meaning' but")
#    #     print("  are mathematically equivalent (e.g. A+B rewritten as B+A):")
#    #     for p in equiv_pairs:
#    #         print(f"\n    {p['sheet']}!{p['cell']}")
#    #         print(f"      OLD: {p['old_formula']}")
#    #         print(f"      NEW: {p['new_formula']}")
#    #         print(f"      Why: {p['reason']}")
#    #     print("=" * 55)

#    # ── Validation: consistency checks across all comparison results ──────────
#    # print("\nValidating comparison results...")
#    # validation = validate_results(
#    #     semantic_results, formulas_old, formulas_new, mapping_old, mapping_new
#    # )
#    # print(generate_validation_report(validation))

    # ── Optionally save full report as JSON ───────────────────────────────────
    if save_path:
        report = {
            "generated_at":        datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "old_file":            os.path.basename(old_path),
            "new_file":            os.path.basename(new_path),
            "summary":             summary,
            "diff":                diff,
            "semantic_summary":    semantic_summary,
            "semantic_diff":       semantic_results,
           
        }
        with open(save_path, "w", encoding="utf-8") as f:
            json.dump(report, f, indent=2)
        print(f"\nFull report saved to: {save_path}")


if __name__ == "__main__":
    main()
