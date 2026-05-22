"""FastAPI 앱 — PPT 자동 생성 파이프라인 API"""
import uuid
import json
import re
import shutil
import base64
import os
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from pipeline import (
    run_design_tokens,
    run_structure,
    run_revise,
    run_build,
)

app = FastAPI(title="PPT Auto Generator")

# CORS: 로컬 + 배포 도메인 모두 허용
_ALLOWED_ORIGINS = [
    "http://localhost:3000",
    "http://localhost:3001",
]
_EXTRA = os.environ.get("CORS_ORIGINS", "")
if _EXTRA:
    _ALLOWED_ORIGINS += [o.strip() for o in _EXTRA.split(",") if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=_ALLOWED_ORIGINS,
    allow_origin_regex=r"https://.*\.vercel\.app",
    allow_methods=["*"],
    allow_headers=["*"],
)

BACKEND_DIR  = Path(__file__).parent
TMP_DIR      = BACKEND_DIR / "tmp"
TMP_DIR.mkdir(exist_ok=True)

STATIC_DIR   = BACKEND_DIR / "static"
STATIC_DIR.mkdir(exist_ok=True)

# 템플릿 디렉터리: 환경변수 우선, 없으면 상대 경로 fallback
_tmpl_env = os.environ.get("TEMPLATE_DIR", "")
TEMPLATE_DIR = Path(_tmpl_env) if _tmpl_env else BACKEND_DIR.parent.parent / "template"

app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")


# ── 정적 미리보기 매핑 ──────────────────────────────────────────────────────────
_PREVIEW_SLUG = {
    "(템플릿1_B2C) 패스트캠퍼스_강의 템플릿_수정2.pptx": "fastcampus",
    "(템플릿2_B2B) KT_AX DEGREE 2026_수정2.pptx":        "kt",
    "(템플릿3_B2B) 삼성전자_DX AI Essential Plus_수정2.pptx": "samsung",
}

_DISPLAY_NAME_MAP = {
    "(템플릿1_B2C) 패스트캠퍼스_강의 템플릿_수정2.pptx": "(B2C) 패스트캠퍼스 강의교안",
    "(템플릿2_B2B) KT_AX DEGREE 2026_수정2.pptx":        "(B2B) KT: AX DEGREE 2026",
    "(템플릿3_B2B) 삼성전자_DX AI Essential Plus_수정2.pptx": "(B2B) 삼성전자: DX AI Essential Plus",
}


def _display_name(filename: str) -> str:
    if filename in _DISPLAY_NAME_MAP:
        return _DISPLAY_NAME_MAP[filename]
    m = re.search(r'\)\s+([^_]+)', filename)
    if m:
        return m.group(1).strip()
    return Path(filename).stem


def _static_previews(filename: str, base_url: str) -> dict:
    """정적으로 저장된 미리보기 PNG URL을 반환한다."""
    slug = _PREVIEW_SLUG.get(filename)
    if not slug:
        return {}

    preview_dir = STATIC_DIR / "previews" / slug
    result = {}
    for key in ("cover", "content"):
        img_path = preview_dir / f"{key}.png"
        if img_path.exists():
            result[key] = f"{base_url}/static/previews/{slug}/{key}.png"

    colors_path = preview_dir / "theme_colors.json"
    if colors_path.exists():
        result["theme_colors"] = json.loads(colors_path.read_text(encoding="utf-8"))

    return result


def session_dir(session_id: str) -> Path:
    d = TMP_DIR / session_id
    d.mkdir(exist_ok=True)
    return d


class StructureRequest(BaseModel):
    session_id: str
    text: str
    presentation_type: str = "전달형"


class ReviseRequest(BaseModel):
    session_id: str
    instruction: str


class BuildRequest(BaseModel):
    session_id: str


@app.get("/templates")
def list_templates():
    files = sorted(TEMPLATE_DIR.glob("*.pptx"))
    return [
        {"filename": f.name, "display_name": _display_name(f.name)}
        for f in files
    ]


class SelectTemplateRequest(BaseModel):
    filename: str


@app.post("/select-template")
async def select_template(req: SelectTemplateRequest, request: "Request" = None):
    from fastapi import Request
    src = TEMPLATE_DIR / req.filename
    if not src.exists():
        raise HTTPException(404, "템플릿 파일을 찾을 수 없습니다.")

    session_id = str(uuid.uuid4())
    d = session_dir(session_id)
    template_path = d / "template.pptx"
    shutil.copy2(src, template_path)

    try:
        run_design_tokens(template_path, d / "tokens.json")
    except RuntimeError as e:
        raise HTTPException(500, f"템플릿 분석 실패: {e}")

    tokens = json.loads((d / "tokens.json").read_text(encoding="utf-8-sig"))

    # 정적 미리보기 사용 (COM 불필요)
    base_url = os.environ.get("API_BASE_URL", "http://localhost:8000")
    previews = _static_previews(req.filename, base_url)
    theme_colors = previews.pop("theme_colors", None)
    if not theme_colors:
        raw = tokens.get("colors", {})
        theme_colors = [{"hex": v, "name": k} for k, v in list(raw.items())[:5]]

    return {
        "session_id": session_id,
        "template_name": req.filename,
        "display_name": _display_name(req.filename),
        "theme_colors": theme_colors,
        "preview": previews,
    }


@app.post("/upload-template")
async def upload_template(file: UploadFile = File(...)):
    if not file.filename.endswith(".pptx"):
        raise HTTPException(400, "pptx 파일만 업로드 가능합니다")

    session_id = str(uuid.uuid4())
    d = session_dir(session_id)
    template_path = d / "template.pptx"
    template_path.write_bytes(await file.read())

    try:
        run_design_tokens(template_path, d / "tokens.json")
    except RuntimeError as e:
        raise HTTPException(500, f"템플릿 분석 실패: {e}")

    tokens = json.loads((d / "tokens.json").read_text(encoding="utf-8-sig"))
    raw = tokens.get("colors", {})
    theme_colors = [{"hex": v, "name": k} for k, v in list(raw.items())[:5]]

    return {
        "session_id": session_id,
        "template_name": file.filename,
        "theme_colors": theme_colors,
        "preview": {},
    }


@app.post("/structure")
async def structure(req: StructureRequest):
    d = session_dir(req.session_id)
    if not (d / "template.pptx").exists():
        raise HTTPException(404, "세션을 찾을 수 없습니다. 템플릿을 다시 선택해주세요.")

    input_txt = d / "input.txt"
    input_txt.write_text(req.text, encoding="utf-8")

    try:
        deck = run_structure(input_txt, d / "deck.json", req.presentation_type)
    except RuntimeError as e:
        raise HTTPException(500, f"슬라이드 구성 실패: {e}")

    return deck


@app.post("/revise")
async def revise(req: ReviseRequest):
    d = session_dir(req.session_id)
    deck_path = d / "deck.json"
    if not deck_path.exists():
        raise HTTPException(404, "구성안이 없습니다. 먼저 /structure를 호출하세요.")

    try:
        deck = run_revise(deck_path, req.instruction)
    except RuntimeError as e:
        raise HTTPException(500, f"슬라이드 수정 실패: {e}")

    return deck


@app.post("/build")
async def build(req: BuildRequest):
    d = session_dir(req.session_id)
    for required in ["template.pptx", "deck.json", "tokens.json"]:
        if not (d / required).exists():
            raise HTTPException(404, f"{required} 파일이 없습니다.")

    output_path = d / "output.pptx"
    try:
        run_build(
            d / "template.pptx",
            d / "deck.json",
            d / "tokens.json",
            output_path,
        )
    except RuntimeError as e:
        raise HTTPException(500, f"PPT 빌드 실패: {e}")

    return FileResponse(
        path=str(output_path),
        filename="result.pptx",
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


@app.get("/health")
def health():
    return {"status": "ok"}
