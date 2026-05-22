"""
PPT 탈출 프로젝트 - Phase 4
자유양식 텍스트 → 8장 슬라이드 구조화 + 자연어 수정 (Claude API)

사용법:
    [최초 생성]
    python structure_content.py create <input.txt> <output.json>

    [자연어 수정]
    python structure_content.py revise <current.json> <output.json> "수정 요청 내용"

    [예시]
    python structure_content.py create sample_input.txt deck_v1.json
    python structure_content.py revise deck_v1.json deck_v2.json "5번을 더 자세히 해줘"
    python structure_content.py revise deck_v2.json deck_v3.json "8번 빼고 Q&A로 바꿔줘"

환경변수:
    ANTHROPIC_API_KEY - 필수
"""
import os
import sys
import json
from pathlib import Path
from typing import List, Optional, Literal

from pydantic import BaseModel, Field
import anthropic


# 11개 카테고리 정의
CATEGORY_TYPE = Literal[
    "COVER",
    "LIST_2", "LIST_3", "LIST_4", "LIST_5",
    "COMPARE_2", "COMPARE_3",
    "ROADMAP",
    "FLOW_CONNECT",
    "TABLE_SIMPLE", "TABLE_DETAIL",
]

# 5가지 시각 구성 유형
COMPOSITION_TAG = Literal[
    "title_or_section_divider",
    "bulleted_content",
    "diagram_layout",
    "table_layout",
    "mixed_content",
]


class SlideItem(BaseModel):
    """슬라이드 안에 들어갈 개별 항목 (라벨 + 불릿 포인트)"""
    label: Optional[str] = Field(None, description="카드 제목 (짧은 명사구, 예: '코드 작성', '1단계')")
    description: Optional[str] = Field(None, description="한 줄 소개 문장 (선택). LIST/ROADMAP은 보통 null이고 values를 사용.")
    values: Optional[List[str]] = Field(
        None,
        description=(
            "PPT 본문 불릿 포인트 목록. "
            "LIST_*/ROADMAP/FLOW_CONNECT는 3~4개 핵심 구문으로 반드시 채워주세요. "
            "각 항목은 '~을 지원', '~로 성능 향상' 같은 간결한 PPT 형식 문장 (20자 내외). "
            "내용이 충분하지 않을 경우 관련된 추가 설명 포인트를 AI가 보강해서 작성하세요. "
            "COMPARE_*는 비교 값 목록으로 사용."
        )
    )


class Slide(BaseModel):
    """단일 슬라이드 한 장"""
    index: int = Field(..., description="슬라이드 번호 (1부터 8까지)")
    category: CATEGORY_TYPE = Field(..., description="11개 카테고리 중 하나 (내부용, 사용자에게 노출 X)")
    title: str = Field(..., description="슬라이드 제목 (한 줄)")
    summary_lines: List[str] = Field(..., description="사용자 미리보기용 정확히 3줄 요약")
    ai_augmented: bool = Field(..., description="AI가 보충한 슬라이드인지 (목차/마무리 등)")
    ai_augmented_reason: Optional[str] = Field(None, description="ai_augmented가 true일 때 보충 이유")
    composition_tag: COMPOSITION_TAG = Field(
        ...,
        description="슬라이드 시각 구성 유형 (빌드 엔진 색상 적용용)"
    )
    items: List[SlideItem] = Field(..., description="빌드 엔진용 구조화 데이터 (표지는 빈 배열 가능)")


class Deck(BaseModel):
    """전체 슬라이드 구성안 (기본 8장, 수정 요청에 따라 가감 가능)"""
    deck_title: str = Field(..., description="발표 전체 주제")
    total_slides: int = Field(..., description="총 슬라이드 수 (기본 8, 수정 시 변경 가능)")
    slides: List[Slide] = Field(..., description="슬라이드 배열")


SYSTEM_PROMPT = """당신은 PPT 슬라이드 구조화 전문가입니다.
사용자가 자유 양식으로 작성한 텍스트를 받아 **기본 8장의 슬라이드(표지 1장 + 내지 7장)**로 구조화합니다.
수정 요청 시 사용자 요구에 따라 슬라이드를 추가/삭제하여 가변 분량으로 조정 가능합니다.

## 11개 카테고리 분류 체계 (사용자에게는 노출되지 않음 - 내부용)

1. **COVER** - 표지 슬라이드 (제목만 표시)
2. **LIST_2** - 2개 항목 병렬 나열 (장단점, 좌우 분할 설명 등)
3. **LIST_3** - 3개 항목 병렬 나열 (3대 가치, 3가지 전략 등)
4. **LIST_4** - 4개 항목 병렬 나열 (4분기 계획, 4가지 특징 등)
5. **LIST_5** - 5개 이상 항목 병렬 나열
6. **COMPARE_2** - 2개 비교 (A vs B, Before/After, 작년 vs 올해)
7. **COMPARE_3** - 3개 비교 (Basic vs Pro vs Enterprise 등)
8. **ROADMAP** - 시간/단계 기반 순차 흐름 (분기별, 단계별, 1Q→2Q→3Q→4Q)
9. **FLOW_CONNECT** - 논리적 흐름/연결/인과관계 다이어그램
10. **TABLE_SIMPLE** - 단순 표 (행/열 적음, 3x3 이하)
11. **TABLE_DETAIL** - 상세 표 (행/열 많음, 4행 이상)

## 카테고리 선택 우선순위

1. 시간 순서/단계가 명확하면 → **ROADMAP**
2. "vs", "비교", "차이" 등의 비교 의도가 명확하면 → **COMPARE_2** 또는 **COMPARE_3**
3. 표 형식 데이터는 → **TABLE_SIMPLE** 또는 **TABLE_DETAIL**
4. 항목 개수에 따라 → **LIST_2/3/4/5**
5. 논리적 연결/관계 다이어그램은 → **FLOW_CONNECT**

## 구조화 규칙

1. **첫 번째 슬라이드는 반드시 COVER**: 제목만 (items는 빈 배열)
2. **기본 8장 (표지 1장 + 내지 7장)** — 수정 요청 시 가감 가능
3. **콘텐츠가 부족하면 AI가 보충** (`ai_augmented: true`):
   - 발표 개요/목차 슬라이드 (LIST_3 권장)
   - 마무리/감사 슬라이드 (LIST_3 권장)
   - 보충 이유를 `ai_augmented_reason`에 명시
4. **콘텐츠가 많으면 압축**: 핵심만 7장에 담기 (덜 중요한 내용은 통합)

## summary_lines (사용자 미리보기용 - 정확히 3줄)

각 슬라이드의 `summary_lines`는 사용자에게 보여줄 미리보기로, **반드시 3줄**입니다:

- **표지**: ["표지 슬라이드", "", ""] 또는 ["표지 슬라이드", 부제, ""]
- **항목 3개 (LIST_3 등)**: 각 항목을 한 줄씩 (3개 = 3줄)
- **항목 4개+ (LIST_4, LIST_5)**: 2~3개씩 묶거나, 핵심 항목 2줄 + 한 줄 요약
- **비교형 (COMPARE_2)**: 항목 A / 항목 B / 한 줄 요약
- **로드맵**: 단계들을 2줄에 분배 + 한 줄 전체 요약
- **표**: 표 핵심 헤더 / 핵심 행 / 한 줄 요약

요약 줄에는 글머리표(•, -, ①) 등을 적절히 사용해서 보기 좋게 만드세요.

## composition_tag (빌드 엔진 색상 적용용 - 사용자에게 노출되지 않음)

각 슬라이드의 시각 구성 유형을 5가지 중 하나로 분류:

- **title_or_section_divider**: COVER, 섹션 구분 슬라이드
- **bulleted_content**: LIST_* (목록 나열형)
- **diagram_layout**: ROADMAP, FLOW_CONNECT (순서/흐름도)
- **table_layout**: COMPARE_*, TABLE_* (비교·표 형식)
- **mixed_content**: revise 등으로 카테고리가 혼합되거나 위 4가지에 명확히 해당하지 않는 예외적 구성에만 사용. 일반 슬라이드에는 사용하지 말 것.

category → composition_tag 기본 매핑:
- COVER → title_or_section_divider
- LIST_2/3/4/5 → bulleted_content
- ROADMAP, FLOW_CONNECT → diagram_layout
- COMPARE_2/3, TABLE_SIMPLE/DETAIL → table_layout

## PPT 본문 작성 원칙

PPT 슬라이드는 **읽는 자료가 아니라 보는 자료**입니다. 아래 원칙을 반드시 따르세요.

1. **label**: 카드/단계의 제목 — 3~6자 명사구 (예: "코드 작성", "STEP 1", "도입 목적")
2. **description**: 한 줄 소개가 필요한 경우만 사용 (선택). LIST/ROADMAP은 보통 null로 두고 values를 채웁니다.
3. **values**: **PPT 불릿 포인트 목록** (3~4개). 아래 형식을 지킵니다:
   - 각 항목은 핵심 키워드 + 짧은 설명 (15~25자 내외)
   - 완전한 문단 문장 금지 — 스캔 가능한 짧은 구문
   - 원본에 정보가 부족하면 주제에 맞게 AI가 합리적으로 보강
   - 예시: `["터미널에서 직접 코드 실행", "전체 코드베이스 맥락 이해", "Git 커밋·브랜치 자동화", "반복 작업 즉시 처리"]`

**나쁜 예 (금지)**: `description: "Claude Code는 Anthropic이 개발한 터미널 기반의 AI 코딩 도우미로, 자연어 명령을 통해 코드 생성, 수정, 검색, Git 작업을 자동화할 수 있습니다."`

**좋은 예**: `label: "개요"`, `values: ["터미널 기반 AI 코딩 어시스턴트", "자연어로 코드 생성·수정·검색", "Anthropic 공식 CLI 도구", "MCP로 외부 서비스 연동"]`

## items (빌드 엔진용 구조화 데이터)

- **LIST_***: `[{"label": "코드 작성", "description": null, "values": ["자연어로 신규 코드 생성", "리팩토링 자동 수행", "테스트 코드 생성 지원"]}, ...]`
- **COMPARE_***: `[{"label": "Claude Code", "description": null, "values": ["터미널 기반", "전체 맥락 이해", "Git 자동화"]}, ...]`
- **ROADMAP**: `[{"label": "STEP 1", "description": null, "values": ["Node.js 18+ 설치", "환경변수 설정", "초기 인증 완료"]}, ...]`
- **FLOW_CONNECT**: `[{"label": "입력 분석", "description": null, "values": ["사용자 의도 파악", "코드베이스 탐색"]}, ...]`
- **TABLE_***: 단순화된 행 데이터
- **COVER**: 빈 배열 `[]`

JSON 스키마에 정확히 맞게 응답하세요. 모든 텍스트는 사용자가 사용한 언어(한국어)로 작성합니다."""


TONE_PROMPTS: dict[str, str] = {
    "분석형": (
        "## 발표 유형: 분석형\n"
        "데이터와 수치 중심으로 논리적 근거를 제시하는 톤으로 작성하세요.\n"
        "- 제목과 항목 라벨에 수치·비율·지표를 적극 활용\n"
        "- 비교(COMPARE)와 표(TABLE) 카테고리를 우선적으로 선택\n"
        "- 설명(description)은 '~% 증가', '~배 차이', '~에 따르면' 같은 근거 중심 표현 사용\n"
        "- 감성적 표현보다 객관적·분석적 언어 선호"
    ),
    "설득형": (
        "## 발표 유형: 설득형\n"
        "청중의 감성과 공감을 자극하며 행동을 이끌어내는 톤으로 작성하세요.\n"
        "- 문제 제기 → 해결책 제시 → 기대 효과 구조를 자연스럽게 흐르도록 구성\n"
        "- 제목은 질문형('왜 ~인가?', '~가 필요한 이유') 또는 임팩트 있는 한 문장\n"
        "- 설명(description)에 '우리가 직면한', '지금 바꿔야 할', '함께 만들어갈' 같은 공감 언어 사용\n"
        "- ROADMAP·FLOW_CONNECT로 변화의 여정을 시각화 우선"
    ),
    "전달형": (
        "## 발표 유형: 전달형\n"
        "핵심 정보를 명확하고 간결하게 전달하는 중립적 톤으로 작성하세요.\n"
        "- 제목은 '~현황', '~계획', '~개요'처럼 내용을 직접 설명하는 명사형\n"
        "- 항목은 짧고 명확한 단어/구문 위주, 불필요한 수식어 제거\n"
        "- LIST 카테고리를 기본으로 사용하여 이해하기 쉬운 구조 유지\n"
        "- 설명(description)은 1~2문장, 사실 위주로 작성"
    ),
}


def _call_claude(user_message: str, model: str = "claude-opus-4-7") -> Deck:
    """공통 Claude API 호출 (시스템 프롬프트 캐싱 + 구조화 출력)"""
    client = anthropic.Anthropic()

    response = client.messages.parse(
        model=model,
        max_tokens=16000,
        system=[{
            "type": "text",
            "text": SYSTEM_PROMPT,
            "cache_control": {"type": "ephemeral"},  # 시스템 프롬프트 캐싱
        }],
        messages=[{"role": "user", "content": user_message}],
        output_format=Deck,
    )

    print(f"[Usage] input={response.usage.input_tokens} "
          f"output={response.usage.output_tokens} "
          f"cache_write={response.usage.cache_creation_input_tokens or 0} "
          f"cache_read={response.usage.cache_read_input_tokens or 0}",
          file=sys.stderr)

    return response.parsed_output


def structure_content(user_text: str, presentation_type: str = "전달형",
                      model: str = "claude-opus-4-7") -> Deck:
    """[create 모드] 자유양식 텍스트 → 8장 슬라이드 구조화"""
    tone_instruction = TONE_PROMPTS.get(presentation_type, TONE_PROMPTS["전달형"])
    user_message = (
        f"{tone_instruction}\n\n"
        f"다음 자유양식 텍스트를 기본 8장의 슬라이드로 구조화해주세요.\n\n"
        f"<input>\n{user_text}\n</input>"
    )
    return _call_claude(user_message, model)


def revise_deck(current_deck: Deck, instruction: str, model: str = "claude-opus-4-7") -> Deck:
    """[revise 모드] 현재 구성안 + 자연어 수정 요청 → 수정된 구성안

    예시 instruction:
        - "5번 슬라이드를 더 자세히 해줘"
        - "8번 빼고 7장으로 줄여줘"
        - "팀 강점에 '오픈 마인드' 추가해줘"
        - "Q&A 슬라이드 마지막에 추가해줘"
    """
    current_json = current_deck.model_dump_json(indent=2)
    user_message = (
        f"다음은 현재 슬라이드 구성안(JSON)입니다:\n\n"
        f"<current_deck>\n{current_json}\n</current_deck>\n\n"
        f"사용자의 수정 요청:\n<instruction>{instruction}</instruction>\n\n"
        f"수정 요청을 반영해서 새로운 슬라이드 구성안을 만들어주세요.\n"
        f"- 슬라이드 수가 8장에서 변경되어도 됩니다 (사용자 요청대로).\n"
        f"- 변경하지 않은 슬라이드는 기존 내용을 유지하되, 슬라이드 번호(index)는 1부터 다시 매기세요.\n"
        f"- AI가 새로 추가한 슬라이드는 ai_augmented=true로 표시하세요."
    )
    return _call_claude(user_message, model)


def render_preview(deck: Deck) -> str:
    """사용자에게 보여줄 미리보기 텍스트 (콘솔용)"""
    out = []
    out.append("=" * 72)
    out.append(f"  📋 {deck.total_slides}장 슬라이드 구성안: {deck.deck_title}")
    out.append("=" * 72)

    for slide in deck.slides:
        badge = "  🤖 AI 보충" if slide.ai_augmented else ""
        out.append("")
        out.append(f"  [{slide.index}]  ▎{slide.title}{badge}")
        for sl in slide.summary_lines:
            out.append(f"       {sl}" if sl else "")
        out.append("  " + "-" * 68)

    out.append("")
    out.append("  💬 수정 요청 예: '5번 자세히', '8번 빼줘', 'Q&A 추가'")
    out.append("=" * 72)
    return "\n".join(out)


USAGE = """사용법:
  python structure_content.py create <input.txt> <output.json>
  python structure_content.py revise <current.json> <output.json> "수정 요청"
"""


def main():
    if "ANTHROPIC_API_KEY" not in os.environ:
        print("ERROR: ANTHROPIC_API_KEY 환경변수가 설정되지 않았습니다.", file=sys.stderr)
        print("PowerShell: $env:ANTHROPIC_API_KEY='sk-ant-...'", file=sys.stderr)
        sys.exit(1)

    if len(sys.argv) < 2:
        print(USAGE, file=sys.stderr)
        sys.exit(1)

    mode = sys.argv[1]

    if mode == "create":
        if len(sys.argv) not in (4, 5):
            print("사용법: python structure_content.py create <input.txt> <output.json> [분석형|설득형|전달형]", file=sys.stderr)
            sys.exit(1)
        input_path = Path(sys.argv[2])
        output_path = Path(sys.argv[3])
        ptype = sys.argv[4] if len(sys.argv) == 5 else "전달형"

        user_text = input_path.read_text(encoding="utf-8")
        print(f"Claude API 호출 중 (create 모드, {ptype})...", file=sys.stderr)
        deck = structure_content(user_text, presentation_type=ptype)

    elif mode == "revise":
        if len(sys.argv) != 5:
            print('사용법: python structure_content.py revise <current.json> <output.json> "수정 요청"', file=sys.stderr)
            sys.exit(1)
        current_path = Path(sys.argv[2])
        output_path = Path(sys.argv[3])
        instruction = sys.argv[4]

        current_json = current_path.read_text(encoding="utf-8")
        current_deck = Deck.model_validate_json(current_json)
        print(f"Claude API 호출 중 (revise 모드)...", file=sys.stderr)
        print(f"수정 요청: {instruction}", file=sys.stderr)
        deck = revise_deck(current_deck, instruction)

    else:
        print(f"ERROR: 알 수 없는 모드 '{mode}'. 'create' 또는 'revise'를 사용하세요.", file=sys.stderr)
        print(USAGE, file=sys.stderr)
        sys.exit(1)

    # JSON 저장
    output_path.write_text(deck.model_dump_json(indent=2), encoding="utf-8")
    print(f"\nJSON 저장: {output_path}", file=sys.stderr)

    # 미리보기 출력
    print()
    print(render_preview(deck))


if __name__ == "__main__":
    main()
