#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "pywin32>=306",
# ]
# ///

# --- How to run ---
# 1. From the repository root with uv:
#      uv run scripts/smoke_test.py
# 2. Or with an existing Python 3.11+ environment that has pywin32:
#      py -3.12 scripts/smoke_test.py
# ------------------

from __future__ import annotations

import sys
from pathlib import Path


def project_root() -> Path:
    return Path(__file__).resolve().parents[1]


def main() -> int:
    root = project_root()
    src_root = root / "src"
    src_root_text = str(src_root)
    if src_root_text not in sys.path:
        sys.path.insert(0, src_root_text)

    from ppt_design_mcp.powerpoint.com_smoke import (
        assert_smoke_result_has_content,
        run_smoke_test,
    )

    result = run_smoke_test(root)
    assert_smoke_result_has_content(result)
    print(
        "Opened PowerPoint template "
        f"{result.template_path}; slides={result.slide_count}; "
        f"shapes={result.shape_count}; saved={result.output_path}",
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
