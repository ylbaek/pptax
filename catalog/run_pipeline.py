"""
PPT 자동 생성 파이프라인 오케스트레이터
사용법:
  python run_pipeline.py <template.pptx> <input.txt> <output.pptx>
  python run_pipeline.py <template.pptx> <input.txt> <output.pptx> --revise "수정 요청"
"""
import sys
import json
import argparse
import subprocess
from pathlib import Path

CATALOG_DIR = Path(__file__).parent


def run_step(label: str, cmd: list) -> subprocess.CompletedProcess:
    print(f"  {label}...", end="", flush=True)
    result = subprocess.run(cmd, cwd=CATALOG_DIR, capture_output=True, text=True, encoding='utf-8', errors='replace')
    if result.returncode != 0:
        print(" 실패!")
        print(result.stdout)
        print(result.stderr, file=sys.stderr)
        sys.exit(1)
    print(" 완료")
    return result


def main():
    parser = argparse.ArgumentParser(description="PPT 자동 생성 파이프라인")
    parser.add_argument("template",    help="템플릿 .pptx 경로")
    parser.add_argument("input_txt",   help="내용 .txt 경로")
    parser.add_argument("output_pptx", help="출력 .pptx 경로")
    parser.add_argument("--revise",      default=None, metavar="MSG",
                        help="자연어 수정 요청 (기존 deck.json 기반으로 수정)")
    parser.add_argument("--force-remap", action="store_true",
                        help="매핑 파일 강제 재생성")
    args = parser.parse_args()

    template_path = Path(args.template).resolve()
    input_path    = Path(args.input_txt).resolve()
    output_path   = Path(args.output_pptx).resolve()

    stem         = template_path.stem.replace(' ', '_')
    mapping_path = CATALOG_DIR / f"{stem}_review.json"
    tokens_path  = CATALOG_DIR / f"{stem}_tokens.json"
    deck_path    = CATALOG_DIR / f"deck_{stem}.json"

    print(f"\n[Pipeline] 시작")
    print(f"  템플릿 : {template_path.name}")
    print(f"  입력   : {input_path.name}")
    print(f"  출력   : {output_path.name}")
    print()

    # [1/4] 템플릿 레이아웃 분석 (매핑)
    if mapping_path.exists() and not args.force_remap:
        print(f"  [1/4] 템플릿 분석 완료 (매핑 재사용: {mapping_path.name})")
    else:
        run_step(
            "[1/4] 템플릿 레이아웃 분석 중",
            ["powershell", "-File",
             str(CATALOG_DIR / "analyze_template.ps1"),
             "-TemplatePath", str(template_path),
             "-OutputPath",   str(mapping_path)],
        )

    # [2/4] 디자인 토큰 추출
    run_step(
        "[2/4] 디자인 토큰 추출 중",
        ["python", "design_tokens.py", str(template_path), str(tokens_path)],
    )
    tokens = json.loads(tokens_path.read_text(encoding='utf-8'))
    print(f"        accent1={tokens['colors'].get('accent1', 'N/A')}  "
          f"font={tokens['fonts']['minor'] or 'N/A'}")

    # [3/4] 슬라이드 구성
    if args.revise and deck_path.exists():
        run_step(
            f"[3/4] 슬라이드 수정 중 (\"{args.revise}\")",
            ["python", "structure_content.py", "revise",
             str(deck_path), str(deck_path), args.revise],
        )
    else:
        run_step(
            "[3/4] 슬라이드 구성 중",
            ["python", "structure_content.py", "create",
             str(input_path), str(deck_path)],
        )
    deck = json.loads(deck_path.read_text(encoding='utf-8'))
    print(f"        {deck['total_slides']}장 슬라이드 ({deck['deck_title']})")

    # [4/4] PPT 빌드
    run_step(
        "[4/4] PPT 빌드 중",
        ["python", "build_engine.py",
         str(template_path), str(deck_path),
         str(mapping_path),  str(tokens_path),
         str(output_path)],
    )

    print(f"\n[완료] {output_path}")


if __name__ == "__main__":
    main()
