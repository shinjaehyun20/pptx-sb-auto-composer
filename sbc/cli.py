"""Command line interface for the screen specification compiler."""

import argparse
import sys
from pathlib import Path

from .compiler import build


def main(argv=None):
    parser = argparse.ArgumentParser(prog="sbc", description="구조화 스펙을 화면설계서 PPTX로 컴파일합니다.")
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser("build", help="스펙과 마스터 PPTX로 화면설계서를 생성합니다.")
    command.add_argument("spec", type=Path, help="UTF-8 JSON 스펙")
    command.add_argument("--template", type=Path, required=True, help="마스터 레이아웃을 담은 PPTX")
    command.add_argument("-o", "--output", type=Path, required=True, help="출력 PPTX 경로")
    command.add_argument("--with-flow", action="store_true", help="화면별 이동 화살표와 내부 링크를 표시합니다.")
    args = parser.parse_args(argv)
    try:
        issues = build(args.spec, args.template, args.output, with_flow=args.with_flow)
    except (OSError, ValueError) as exc:
        print(f"sbc: {exc}", file=sys.stderr)
        return 1
    for issue in issues:
        print(issue, file=sys.stderr)
    print(args.output)
    return 0
