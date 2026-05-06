from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def main() -> None:
    project_root = Path(__file__).resolve().parents[3]
    sys.path.insert(0, str(project_root))

    from paper_format_reviser.profiles import load_profile
    from paper_format_reviser.validator import ThesisFormatValidator

    parser = argparse.ArgumentParser()
    parser.add_argument("docx", type=Path)
    parser.add_argument("--profile", default="niu-undergrad-thesis")
    args = parser.parse_args()

    result = ThesisFormatValidator(load_profile(args.profile)).analyze_path(args.docx)
    print(json.dumps(result.to_dict(), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
