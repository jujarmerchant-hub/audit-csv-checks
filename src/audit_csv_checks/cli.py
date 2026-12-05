import argparse
import csv
import json
import sys
from .checks import journal, trial_balance, reconcile


def main(argv=None):
    parser = argparse.ArgumentParser(description="Local financial CSV validation")
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("journal", "trial-balance", "reconcile"):
        p = sub.add_parser(name)
        p.add_argument("file")
        if name == "reconcile":
            p.add_argument("right")
    args = parser.parse_args(argv)
    try:
        result = journal(args.file) if args.command == "journal" else trial_balance(args.file) if args.command == "trial-balance" else reconcile(args.file, args.right)
    except (OSError, ValueError, csv.Error) as exc:
        print(json.dumps({"error": str(exc)}), file=sys.stderr)
        return 2
    print(json.dumps(result, indent=2, ensure_ascii=True))
    return 0 if result["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
