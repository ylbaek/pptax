interface Props { current: 1 | 2 | 3 }

export default function StepIndicator({ current }: Props) {
  const steps = ["템플릿 업로드", "내용 입력", "구성 및 생성"]
  return (
    <div className="flex items-center justify-center gap-2 mb-8">
      {steps.map((label, i) => {
        const n = (i + 1) as 1 | 2 | 3
        const active = n === current
        const done = n < current
        return (
          <div key={n} className="flex items-center gap-2">
            <div className="flex flex-col items-center gap-1">
              <div className={`w-8 h-8 rounded-full flex items-center justify-center text-sm font-semibold
                ${active ? "bg-blue-600 text-white" : done ? "bg-blue-200 text-blue-700" : "bg-gray-200 text-gray-500"}`}>
                {n}
              </div>
              <span className={`text-xs whitespace-nowrap ${active ? "text-blue-600 font-medium" : "text-gray-400"}`}>
                {label}
              </span>
            </div>
            {i < 2 && <div className={`w-12 h-0.5 mb-5 ${done ? "bg-blue-300" : "bg-gray-200"}`} />}
          </div>
        )
      })}
    </div>
  )
}
