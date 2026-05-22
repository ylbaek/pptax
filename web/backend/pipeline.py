"""catalog/ 스크립트를 subprocess로 호출하는 래퍼"""
import subprocess
import json
from pathlib import Path
import os
from dotenv import load_dotenv

_ENV_PATH = Path(__file__).parent / ".env"
CATALOG_DIR = Path(os.getenv("CATALOG_DIR", str(Path(__file__).parent.parent.parent / "catalog")))


def _run(cmd: list, check_returncode: bool = True) -> subprocess.CompletedProcess:
    # .env를 매 호출마다 다시 읽어 API 키 최신 유지
    load_dotenv(_ENV_PATH, override=True)
    api_key = os.getenv("ANTHROPIC_API_KEY", "")
    catalog_dir = os.getenv("CATALOG_DIR", str(CATALOG_DIR))

    env = {**os.environ, "ANTHROPIC_API_KEY": api_key, "PYTHONIOENCODING": "utf-8"}
    result = subprocess.run(
        cmd,
        cwd=catalog_dir,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        env=env,
    )
    if check_returncode and result.returncode != 0:
        msg = (result.stderr or result.stdout or "알 수 없는 오류").strip()
        raise RuntimeError(msg)
    return result


def run_design_tokens(template_path: Path, tokens_path: Path) -> None:
    _run(["python", "design_tokens.py", str(template_path), str(tokens_path)])


def run_structure(input_txt: Path, deck_path: Path,
                  presentation_type: str = "전달형") -> dict:
    _run(["python", "structure_content.py", "create",
          str(input_txt), str(deck_path), presentation_type])
    return json.loads(deck_path.read_text(encoding="utf-8"))


def run_revise(deck_path: Path, instruction: str) -> dict:
    _run(["python", "structure_content.py", "revise",
          str(deck_path), str(deck_path), instruction])
    return json.loads(deck_path.read_text(encoding="utf-8"))


def run_build(
    template_path: Path,
    deck_path: Path,
    tokens_path: Path,
    output_path: Path,
) -> None:
    _run(["python", "build_engine.py",
          str(template_path), str(deck_path),
          str(tokens_path), str(output_path)])
