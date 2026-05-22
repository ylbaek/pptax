"use client"
import { useState } from "react"
import StepIndicator from "@/components/StepIndicator"
import Step1Upload from "@/components/Step1Upload"
import Step2Content from "@/components/Step2Content"
import Step3Preview from "@/components/Step3Preview"
import { Deck } from "@/types"

export default function Home() {
  const [step, setStep] = useState<1 | 2 | 3>(1)
  const [sessionId, setSessionId] = useState("")
  const [templateName, setTemplateName] = useState("")
  const [deck, setDeck] = useState<Deck | null>(null)

  return (
    <main className="min-h-screen bg-gray-50 flex items-start justify-center pt-16 px-4">
      <div className="w-full max-w-2xl">
        <div className="text-center mb-8">
          <h1 className="text-3xl font-bold text-gray-900">PPT 자동 생성</h1>
          <p className="text-gray-500 mt-2">템플릿을 업로드하고 내용을 입력하면 AI가 채워드립니다</p>
        </div>
        <StepIndicator current={step} />
        <div className="bg-white rounded-2xl shadow-sm border p-8">
          {step === 1 && (
            <Step1Upload
              onDone={(sid, name) => {
                setSessionId(sid); setTemplateName(name); setStep(2)
              }}
            />
          )}
          {step === 2 && (
            <Step2Content
              sessionId={sessionId}
              onDone={(d) => { setDeck(d); setStep(3) }}
            />
          )}
          {step === 3 && (
            <Step3Preview sessionId={sessionId} />
          )}
        </div>
        {templateName && (
          <p className="text-center text-xs text-gray-400 mt-3">템플릿: {templateName}</p>
        )}
      </div>
    </main>
  )
}
