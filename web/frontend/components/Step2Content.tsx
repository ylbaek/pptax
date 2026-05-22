"use client"
import { useState } from "react"
import { Button } from "@/components/ui/button"
import { Textarea } from "@/components/ui/textarea"
import { structureContent, reviseContent } from "@/lib/api"
import { Deck } from "@/types"
import SlideCard from "./SlideCard"
import RevisionInput from "./RevisionInput"

interface Props {
  sessionId: string
  onDone: (deck: Deck) => void
}

const PRESENTATION_TYPES = [
  {
    id: "분석형",
    label: "분석형",
    desc: "데이터·수치 기반으로 논리적 근거 제시",
  },
  {
    id: "설득형",
    label: "설득형",
    desc: "문제→해결 흐름으로 행동을 이끌어냄",
  },
  {
    id: "전달형",
    label: "전달형",
    desc: "핵심 정보를 명확하고 간결하게 전달",
  },
]

export default function Step2Content({ sessionId, onDone }: Props) {
  const [text, setText] = useState("")
  const [presentationType, setPresentationType] = useState("전달형")
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState("")
  const [deck, setDeck] = useState<Deck | null>(null)
  const [revising, setRevising] = useState(false)
  const [history, setHistory] = useState<string[]>([])

  const handleStructure = async () => {
    if (!text.trim()) return
    setLoading(true); setError("")
    try {
      const result = await structureContent(sessionId, text, presentationType)
      setDeck(result)
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : "구성 실패")
    } finally {
      setLoading(false)
    }
  }

  const handleRevise = async (instruction: string) => {
    setRevising(true); setError("")
    try {
      const result = await reviseContent(sessionId, instruction)
      setDeck(result)
      setHistory((h) => [...h, instruction])
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : "수정 실패")
    } finally {
      setRevising(false)
    }
  }

  if (deck) {
    return (
      <div className="space-y-4">
        <div className="flex items-center justify-between">
          <h2 className="text-lg font-semibold">2단계: 슬라이드 구성안</h2>
          <span className="text-sm text-gray-500">{deck.total_slides}장 · {deck.deck_title}</span>
        </div>

        <div className="grid gap-3">
          {deck.slides.map((slide) => <SlideCard key={slide.index} slide={slide} />)}
        </div>

        <div className="pt-2">
          <p className="text-sm text-gray-500 mb-2">수정이 필요하면 요청해주세요</p>
          <RevisionInput onRevise={handleRevise} history={history} loading={revising} />
        </div>

        {error && <p className="text-red-500 text-sm">{error}</p>}

        <Button onClick={() => onDone(deck)} className="w-full" size="lg">
          3단계: PPT 생성하기 →
        </Button>
      </div>
    )
  }

  return (
    <div className="space-y-5">
      <h2 className="text-lg font-semibold">2단계: 내용 입력</h2>

      {/* 발표 유형 선택 */}
      <div className="space-y-2">
        <p className="text-sm text-gray-600 font-medium">발표 유형</p>
        <div className="grid grid-cols-3 gap-2">
          {PRESENTATION_TYPES.map((t) => {
            const selected = presentationType === t.id
            return (
              <button
                key={t.id}
                onClick={() => setPresentationType(t.id)}
                className={[
                  "rounded-xl border px-3 py-3 text-left transition-all",
                  selected
                    ? "border-gray-900 bg-gray-900 text-white"
                    : "border-gray-200 bg-white text-gray-700 hover:border-gray-400",
                ].join(" ")}
              >
                <div className="font-semibold text-sm">{t.label}</div>
                <div className={["text-xs mt-0.5 leading-snug", selected ? "text-gray-300" : "text-gray-400"].join(" ")}>
                  {t.desc}
                </div>
              </button>
            )
          })}
        </div>
      </div>

      {/* 텍스트 입력 */}
      <Textarea
        rows={10}
        placeholder={"2026년 사업 계획 발표 자료를 만들어줘.\n\n올해 매출 100억, 목표 150억...\n핵심 가치는 혁신, 신뢰, 성장이야."}
        value={text}
        onChange={(e) => setText(e.target.value)}
        className="resize-none"
      />

      {error && <p className="text-red-500 text-sm">{error}</p>}

      <Button onClick={handleStructure} disabled={!text.trim() || loading} className="w-full">
        {loading ? (
          <span className="text-sm">Claude가 슬라이드 내용을 작성 중입니다...</span>
        ) : "구성하기"}
      </Button>
    </div>
  )
}
