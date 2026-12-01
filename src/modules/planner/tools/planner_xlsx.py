"""Convert Planner Premium's English Excel export to a Jira Toolkit JSON file.

Requires openpyxl. Usage: python3 planner_xlsx.py plan.xlsx > plan.json
"""
import argparse
from datetime import date
import json
import sys

from openpyxl import load_workbook


def split_items(value):
    return [part.strip() for part in str(value or "").split(";") if part.strip()]


def convert(workbook, plan_url=None):
    rows = iter(workbook.active.values)
    plan_name = None
    for row in rows:
        if row[0] == "Project name":
            plan_name = row[1]
        if {"Task number", "Outline number", "Name", "% complete"}.issubset(row):
            headers = row
            break
    else:
        raise ValueError("No English Planner Premium task table found on the first sheet.")

    tasks = []
    uncertain = 0
    for row in rows:
        if not any(value is not None and value != "" for value in row):
            continue
        fields = {key: value.isoformat() if isinstance(value, date) else value
                  for key, value in zip(headers, row) if key and value is not None and value != ""}
        if not fields.get("Name"):
            raise ValueError(f"Task {fields.get('Task number')} has no name.")
        items = split_items(fields.pop("Checklist Items", ""))
        count = str(fields.get("Completed", ""))
        checked = None
        if items and count:
            try:
                done, total = map(int, count.split("/"))
            except ValueError:
                raise ValueError(f"Unexpected checklist count on task {fields.get('Task number')}: {count}")
            if total != len(items) or not 0 <= done <= total:
                raise ValueError(f"Checklist count mismatch on task {fields.get('Task number')}: {count}")
            if done in (0, total):
                checked = done == total
        if checked is None:
            uncertain += len(items)
        percent = fields.pop("% complete", 0)
        task = {
            "title": fields.pop("Name"), "outlineNumber": str(fields.pop("Outline number")),
            "bucket": fields.pop("Bucket", None), "labels": split_items(fields.pop("Labels", "")),
            "priority": fields.pop("Priority", None), "description": fields.pop("Notes", None),
            "assignedTo": split_items(fields.pop("Assigned to", "")),
            "startDateTime": fields.pop("Start", None), "dueDateTime": fields.pop("Finish", None),
            "percentComplete": round(float(percent) * 100, 4),
            "checklist": [{"title": title, "isChecked": checked} for title in items],
            **fields,
        }
        tasks.append(task)
    if not tasks:
        raise ValueError("The task table is empty.")
    warnings = []
    if uncertain:
        warnings.append(f"{uncertain} checklist entries need status review. Excel gives a completed count "
                        "for each card. Individual states on partially completed cards are unavailable.")
    return {"serviceType": "planner", "source": "planner-excel", "plan": {"title": plan_name, "url": plan_url},
            "warnings": warnings, "tasks": tasks}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook")
    parser.add_argument("--plan-url", help="Link to the source plan")
    args = parser.parse_args()
    book = load_workbook(args.workbook, read_only=True, data_only=True)
    try:
        json.dump(convert(book, args.plan_url), sys.stdout, ensure_ascii=False, indent=2, allow_nan=False)
        print()
    finally:
        book.close()
