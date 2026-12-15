"""Check that each client-facing recommendation has a complete audit review."""

import argparse
import json
from pathlib import Path


def has_text(value):
    return isinstance(value, str) and bool(value.strip())


def validate(brief):
    errors = []
    sections = brief.get("sections") if isinstance(brief, dict) else None
    if not isinstance(sections, list) or not sections:
        return ["sections: expected at least one section with approved tasks"]

    for section_number, section in enumerate(sections, 1):
        tasks = section.get("tasks") if isinstance(section, dict) else None
        if not isinstance(tasks, list) or not tasks:
            errors.append(f"Section {section_number}: expected at least one task")
            continue

        for task_number, task in enumerate(tasks, 1):
            location = f"Section {section_number}, task {task_number}"
            if not isinstance(task, dict):
                errors.append(f"{location}: expected an object")
                continue
            for field in ("title", "observation", "action", "acceptance"):
                if not has_text(task.get(field)):
                    errors.append(f"{location}: missing {field}")

            review = task.get("review")
            if not isinstance(review, dict):
                errors.append(f"{location}: missing review")
                continue
            evidence = review.get("evidence")
            if not isinstance(evidence, list) or not evidence or not all(map(has_text, evidence)):
                errors.append(f"{location}: review.evidence must list sources")
            for field in ("existing_paths", "component_scope", "alternatives", "benefit"):
                if not has_text(review.get(field)):
                    errors.append(f"{location}: missing review.{field}")
            for role in ("seo", "ux", "development"):
                result = review.get(role)
                if not isinstance(result, dict) or result.get("decision") != "approved":
                    errors.append(f"{location}: review.{role} must be approved")
                elif not has_text(result.get("reason")):
                    errors.append(f"{location}: missing review.{role}.reason")
    return errors


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("brief", type=Path)
    args = parser.parse_args()
    try:
        errors = validate(json.loads(args.brief.read_text(encoding="utf-8")))
    except (OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")
    if errors:
        parser.exit(1, "\n".join(errors) + "\n")
    print("Recommendation reviews complete.")


if __name__ == "__main__":
    main()
