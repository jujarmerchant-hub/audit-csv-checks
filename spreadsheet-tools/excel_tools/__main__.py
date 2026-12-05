import argparse
import sys
from .core import merge, split, compare, clean, inventory

def main(argv=None):
    parser = argparse.ArgumentParser(description="Five local Excel utilities")
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("merge", "split", "compare", "clean", "inventory"):
        cmd = sub.add_parser(name)
        if name in ("merge", "inventory"):
            cmd.add_argument("inputs", nargs="+")
        else:
            cmd.add_argument("source")
        if name == "compare":
            cmd.add_argument("right")
        if name in ("split", "compare"):
            cmd.add_argument("--column", required=True)
        if name != "inventory":
            cmd.add_argument("--sheet", help="Exact worksheet name (default first sheet)")
        if name == "clean":
            cmd.add_argument("--deduplicate", action="store_true")
        cmd.add_argument("-o", "--output", required=True)
    args = parser.parse_args(argv)
    try:
        if args.command == "merge":
            result = merge(args.inputs, args.output, args.sheet)
        elif args.command == "split":
            result = split(args.source, args.output, args.column, args.sheet)
        elif args.command == "compare":
            result = compare(args.source, args.right, args.output, args.column, args.sheet)
        elif args.command == "clean":
            result = clean(args.source, args.output, args.sheet, args.deduplicate)
        else:
            result = inventory(args.inputs, args.output)
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    print(f"Saved: {result}")
    return 0

if __name__ == "__main__":
    raise SystemExit(main())
