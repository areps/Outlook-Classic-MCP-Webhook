"""Console entry point with a friendly optional-dependency error."""

from __future__ import annotations

import sys


def main() -> int:
    try:
        from outlook_mcp.openbot.cli import main as cli_main
    except ImportError as exc:
        print(
            "The OpenBot webhook companion needs its optional dependencies. "
            "Install with: uv sync --extra openbot",
            file=sys.stderr,
        )
        print(f"Import error: {exc}", file=sys.stderr)
        return 2
    return cli_main()


if __name__ == "__main__":
    raise SystemExit(main())
