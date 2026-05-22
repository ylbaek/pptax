"use client"
import { useState } from "react"
import { Button } from "@/components/ui/button"
import { buildPptx } from "@/lib/api"

interface Props { sessionId: string }

export default function Step3Preview({ sessionId }: Props) {
  const [building, setBuilding] = useState(false)
  const [done, setDone] = useState(false)
  const [error, setError] = useState("")

  const handleBuild = async () => {
    setBuilding(true); setError("")
    try {
      const blob = await buildPptx(sessionId)
      const url = URL.createObjectURL(blob)
      const a = document.createElement("a")
      a.href = url; a.download = "result.pptx"; a.click()
      URL.revokeObjectURL(url)
      setDone(true)
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : "빌드 실패")
    } finally {
      setBuilding(false)
    }
  }

  return (
    <div className="space-y-6 text-center py-4">
      <h2 className="text-lg font-semibold">3단계: PPT 생성</h2>

      {done ? (
        <div className="space-y-3">
          <div className="text-5xl">✅</div>
          <p className="text-gray-700 font-medium">다운로드가 시작됐습니다!</p>
          <p className="text-sm text-gray-400">파일명: result.pptx</p>
          <Button variant="outline" onClick={handleBuild} className="mt-2">
            다시 다운로드
          </Button>
        </div>
      ) : (
        <div className="space-y-4">
          {building ? (
            <div className="py-6 space-y-3">
              <div className="text-4xl animate-pulse">🛠️</div>
              <p className="text-gray-700 font-medium">PPT 파일을 만들고 있습니다</p>
              <p className="text-sm text-gray-400">템플릿에 내용을 채우는 중입니다. 잠시 기다려주세요...</p>
            </div>
          ) : (
            <p className="text-gray-500 text-sm">
              확정된 구성안으로 PPT 파일을 생성합니다.
            </p>
          )}
          {error && <p className="text-red-500 text-sm">{error}</p>}
          {!building && (
            <Button onClick={handleBuild} className="w-full" size="lg">
              PPTX 생성 및 다운로드
            </Button>
          )}
        </div>
      )}
    </div>
  )
}
