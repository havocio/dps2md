"""CLI: dps2md <file.dps>  (or: python -m dps2md <file.dps>)"""
import sys

from dps2md.core import DpsParseError, parse, to_markdown


def main() -> int:
    if len(sys.argv) < 2:
        print("usage: dps2md <file.dps|file.ppt>", file=sys.stderr)
        return 2
    try:
        doc = parse(sys.argv[1])
    except DpsParseError as e:
        print(f"parse error: {e}", file=sys.stderr)
        return 1
    print(to_markdown(doc.slides), end="")
    return 0


if __name__ == "__main__":
    sys.exit(main())
