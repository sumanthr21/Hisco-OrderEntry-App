#!/usr/bin/env python3
"""
update_master.py - command-line / GitHub Actions entry point.

  python update_master.py --master master/report.xlsx --inbox eod_inbox
  python update_master.py --master master/report.xlsx --inbox eod_inbox --dry-run

Reads every .xlsx in --inbox (Jomari.xlsx, Stephanie.xlsx, Ailyn.xlsx ...), appends the rows that
are not already in the master, then moves the processed files to <inbox>/processed/<date>/.
Re-running on the same files is safe: rows already in the master are skipped.
"""
import argparse
import glob
import os
import shutil
import sys
from datetime import datetime

import eod_core as core


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--master", required=True, help="master report .xlsx")
    ap.add_argument("--inbox", default="eod_inbox", help="folder with the agents' EOD files")
    ap.add_argument("--output", help="write here instead of overwriting --master")
    ap.add_argument("--dry-run", action="store_true", help="show what would change, write nothing")
    ap.add_argument("--no-archive", action="store_true", help="leave EOD files in the inbox")
    ap.add_argument("--strict", action="store_true", help="exit 1 if there are warnings (nothing is written)")
    a = ap.parse_args()

    files = sorted(f for f in glob.glob(os.path.join(a.inbox, "*.xlsx")) if not os.path.basename(f).startswith("~$"))
    if not files:
        print(f"No EOD files in {a.inbox} - nothing to do.")
        return 0

    plan = core.build_plan(a.master, files)
    report = core.format_report(plan)
    print(report)
    if a.strict and plan.warnings:
        print("\n--strict: warnings present, master NOT changed.")
        return 1
    if a.dry_run:
        return 0

    info = {}
    if plan.total_new:
        info = core.apply_plan(a.master, a.output or a.master, plan)
    report = core.format_report(plan, info, applied=True)
    print("\n" + report)

    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a") as fh:
            fh.write("```\n" + report + "\n```\n")

    if not a.no_archive:
        day = max(plan.dates).isoformat() if plan.dates else datetime.now().strftime("%Y-%m-%d")
        dest = os.path.join(a.inbox, "processed", day)
        os.makedirs(dest, exist_ok=True)
        for f in files:
            target = os.path.join(dest, os.path.basename(f))
            if os.path.exists(target):
                target = target.replace(".xlsx", f"_{datetime.now():%H%M%S}.xlsx")
            shutil.move(f, target)
        print(f"Archived {len(files)} file(s) to {dest}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
