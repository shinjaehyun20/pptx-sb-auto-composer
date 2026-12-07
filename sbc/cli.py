"""Command line interface for the screen specification compiler."""

import argparse
import json
import sys
from pathlib import Path

from .compiler import build
from .validation import validate_spec


def main(argv=None):
    parser = argparse.ArgumentParser(prog="sbc", description="구조화 스펙을 검증하고 화면설계서 PPTX로 컴파일합니다.")
    commands = parser.add_subparsers(dest="command", required=True)

    build_cmd = commands.add_parser("build", help="스펙과 마스터 PPTX로 화면설계서를 생성합니다.")
    build_cmd.add_argument("spec", type=Path, help="UTF-8 JSON 스펙")
    build_cmd.add_argument("--template", type=Path, required=True, help="마스터 레이아웃을 담은 PPTX")
    build_cmd.add_argument("-o", "--output", type=Path, required=True, help="출력 PPTX 경로")
    build_cmd.add_argument("--with-flow", action="store_true", help="화면별 이동 화살표와 내부 링크를 표시합니다.")

    val_cmd = commands.add_parser("validate", help="마스터 PPTX 없이 JSON 스펙의 스키마·좌표·충돌 여부를 사전 검증합니다.")
    val_cmd.add_argument("spec", type=Path, help="검증할 UTF-8 JSON 스펙")
    val_cmd.add_argument("--json", action="store_true", dest="as_json", help="진단 결과를 JSON으로 출력합니다.")

    args = parser.parse_args(argv)
    try:
        if args.command == "validate":
            raw = json.loads(args.spec.read_text(encoding="utf-8"))
            issues = validate_spec(raw)
            errors = [i for i in issues if i.level == "error"]
            if args.as_json:
                payload = {
                    "valid": len(errors) == 0,
                    "error_count": len(errors),
                    "warning_count": len(issues) - len(errors),
                    "diagnostics": [
                        {"level": i.level, "code": i.code, "path": i.path, "message": i.message}
                        for i in issues
                    ],
                }
                print(json.dumps(payload, ensure_ascii=False, indent=2))
            else:
                for issue in issues:
                    print(issue, file=sys.stderr if issue.level == "error" else sys.stdout)
                if not errors:
                    screens = len(raw.get("screens", [])) if isinstance(raw, dict) else 0
                    print(f"검증 통과 · {args.spec.name} (화면 {screens}장, 경고 {len(issues)}건)")
            return 1 if errors else 0

        issues = build(args.spec, args.template, args.output, with_flow=args.with_flow)
    except (OSError, ValueError, json.JSONDecodeError) as exc:
        print(f"sbc: {exc}", file=sys.stderr)
        return 1
    for issue in issues:
        print(issue, file=sys.stderr)
    print(args.output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
