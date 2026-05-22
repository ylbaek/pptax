"use client"
import { useState, useEffect } from "react"
import { Button } from "@/components/ui/button"
import { getTemplates, selectTemplate } from "@/lib/api"
import { TemplateInfo, TemplateOption } from "@/types"

interface Props {
  onDone: (sessionId: string, templateName: string) => void
}

export default function Step1Upload({ onDone }: Props) {
  const [templates, setTemplates] = useState<TemplateOption[]>([])
  const [selected, setSelected] = useState("")
  const [loading, setLoading] = useState(false)
  const [error, setError] = useState("")
  const [info, setInfo] = useState<TemplateInfo | null>(null)

  useEffect(() => {
    getTemplates()
      .then(setTemplates)
      .catch(() => setError("템플릿 목록을 불러올 수 없습니다."))
  }, [])

  const handleSelect = async (filename: string) => {
    if (!filename) return
    setSelected(filename)
    setInfo(null)
    setError("")
    setLoading(true)
    try {
      const result = await selectTemplate(filename)
      setInfo(result)
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : "템플릿 선택 실패")
    } finally {
      setLoading(false)
    }
  }

  return (
    <div className="space-y-6">
      <h2 className="text-lg font-semibold">1단계: 템플릿 선택</h2>

      {/* 드롭다운 */}
      <div className="space-y-2">
        <label className="text-sm text-gray-600 font-medium">템플릿 선택</label>
        <select
          className="w-full border border-gray-300 rounded-lg px-3 py-2.5 text-sm bg-white focus:outline-none focus:ring-2 focus:ring-blue-500 disabled:opacity-50"
          value={selected}
          onChange={(e) => handleSelect(e.target.value)}
          disabled={loading || templates.length === 0}
        >
          <option value="">템플릿을 선택하세요</option>
          {templates.map((t) => (
            <option key={t.filename} value={t.filename}>
              {t.display_name}
            </option>
          ))}
        </select>
      </div>

      {/* 로딩 */}
      {loading && (
        <div className="flex items-center justify-center py-8 text-gray-500 text-sm gap-2">
          <svg className="animate-spin h-4 w-4 text-blue-500" viewBox="0 0 24 24" fill="none">
            <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" />
            <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8v8H4z" />
          </svg>
          템플릿 분석 중...
        </div>
      )}

      {/* 미리보기 */}
      {info && !loading && (
        <div className="space-y-5">
          {/* 슬라이드 미리보기 */}
          {(info.preview?.cover || info.preview?.content) && (
            <div>
              <p className="text-xs text-gray-500 mb-3 font-medium uppercase tracking-wide">템플릿 미리보기</p>
              <div className="flex gap-4 justify-center">
                {info.preview.cover && (
                  <div className="flex flex-col items-center gap-1.5">
                    <span className="text-xs text-gray-500">표지</span>
                    <img
                      src={info.preview.cover}
                      alt="표지 슬라이드"
                      className="rounded border border-gray-200 shadow-sm"
                      style={{ width: 220 }}
                    />
                  </div>
                )}
                {info.preview.content && (
                  <div className="flex flex-col items-center gap-1.5">
                    <span className="text-xs text-gray-500">내지</span>
                    <img
                      src={info.preview.content}
                      alt="내지 슬라이드"
                      className="rounded border border-gray-200 shadow-sm"
                      style={{ width: 220 }}
                    />
                  </div>
                )}
              </div>
              {info.preview.error && (
                <p className="text-xs text-amber-600 mt-2 text-center">미리보기 생성 실패: {info.preview.error}</p>
              )}
            </div>
          )}

          {/* 테마 컬러 */}
          {info.theme_colors?.length > 0 && (
            <div>
              <p className="text-xs text-gray-500 mb-3 font-medium uppercase tracking-wide">테마 컬러</p>
              <div className="flex gap-2">
                {info.theme_colors.map(({ hex, name }) => (
                  <div key={hex} className="flex flex-col items-center gap-1.5 flex-1">
                    <div
                      className="w-full rounded-lg border border-gray-200 shadow-sm"
                      style={{ backgroundColor: hex, aspectRatio: "1 / 1" }}
                    />
                    <div className="text-center w-full">
                      <p className="text-xs font-medium text-gray-700 leading-tight">{name}</p>
                      <p className="text-[10px] text-gray-400 font-mono mt-0.5">{hex}</p>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {error && <p className="text-red-500 text-sm">{error}</p>}

      {info && !loading && (
        <Button onClick={() => onDone(info.session_id, info.template_name)} className="w-full">
          다음 — 내용 입력하기 →
        </Button>
      )}
    </div>
  )
}
