"use client"
import { useState } from "react"
import { Button } from "@/components/ui/button"
import { Textarea } from "@/components/ui/textarea"

interface Props {
  onRevise: (instruction: string) => Promise<void>
  history: string[]
  loading: boolean
}

export default function RevisionInput({ onRevise, history, loading }: Props) {
  const [input, setInput] = useState("")

  const handleSubmit = async () => {
    if (!input.trim()) return
    await onRevise(input.trim())
    setInput("")
  }

  return (
    <div className="space-y-3">
      {history.length > 0 && (
        <div className="space-y-1">
          {history.map((h, i) => (
            <div key={i} className="bg-blue-50 text-blue-800 text-sm rounded-lg px-3 py-2">
              💬 {h}
            </div>
          ))}
        </div>
      )}
      <div className="flex gap-2">
        <Textarea
          rows={2}
          placeholder="5번 슬라이드를 더 자세히 해줘 / Q&A 추가해줘 / 8번 빼줘"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          className="resize-none"
          onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); handleSubmit() } }}
        />
        <Button onClick={handleSubmit} disabled={!input.trim() || loading} className="self-end">
          {loading ? "..." : "수정"}
        </Button>
      </div>
    </div>
  )
}
