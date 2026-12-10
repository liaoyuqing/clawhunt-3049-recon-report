"""One-line acceptance checks on the archived sample reports (run from repo root)."""
import glob
import json

import jsonschema

SCHEMA = json.load(open("recon/reconcile_report.schema.json", encoding="utf-8"))


def validate(path):
    report = json.load(open(path, encoding="utf-8"))
    jsonschema.Draft202012Validator(SCHEMA).validate(report)
    return report


def main():
    reports = sorted(glob.glob("samples/dry_run_*.json")) + sorted(glob.glob("samples/committed_*.json"))
    loaded = [validate(p) for p in reports]
    print("AC1 OK", SCHEMA["$id"], len(SCHEMA["required"]), "reports", [r["batch"]["phase"] for r in loaded])
    broken = json.loads(json.dumps(loaded[-1]))
    broken["counts"]["parsed_rows"] = "11"
    try:
        jsonschema.Draft202012Validator(SCHEMA).validate(broken)
    except jsonschema.ValidationError as exc:
        print("AC1 red on corrupt report:", exc.message)
        return 0
    raise SystemExit("AC1 BROKEN: corrupt report accepted")


if __name__ == "__main__":
    raise SystemExit(main())