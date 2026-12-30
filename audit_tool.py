"""Open the original email behind a line in the report.

    python audit_tool.py I3

I3 is the reference shown in the report, such as [I3], [S2] or [W1].
"""
import glob
import os
import sys

from docx import Document

import main


def latest_report():
    reports = glob.glob(os.path.join(main.OUTPUT_DIR, "Summary_*.docx"))
    if not reports:
        raise LookupError(f"No reports found in {main.OUTPUT_DIR}. Run main.py first.")
    return max(reports)  # The date in the name sorts in order


def find_entry_id(report, ref):
    """Look up a reference in the report's audit table."""
    ref = ref.strip().strip("[]").upper()
    for row in Document(report).tables[-1].rows[1:]:
        if row.cells[0].text == ref:
            return row.cells[2].text
    raise LookupError(f"{ref} is not in {os.path.basename(report)}.")


def run(args):
    ref = args[0] if args else input("Reference from the report, such as I3: ")
    try:
        report = latest_report()
        entry_id = find_entry_id(report, ref)
        outlook = main.open_outlook()
    except (LookupError, RuntimeError) as e:
        print(e)
        return 1
    try:
        outlook.GetItemFromID(entry_id).Display()
    except Exception:
        print("Outlook could not find that email. It may have been moved or deleted since the report.")
        return 1
    print(f"Opened {ref} from {os.path.basename(report)} in Outlook.")
    return 0


if __name__ == "__main__":
    sys.exit(run(sys.argv[1:]))
