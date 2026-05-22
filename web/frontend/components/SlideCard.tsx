import { Slide } from "@/types"
import { Badge } from "@/components/ui/badge"
import { Card, CardContent } from "@/components/ui/card"

export default function SlideCard({ slide }: { slide: Slide }) {
  return (
    <Card className="w-full">
      <CardContent className="pt-4 space-y-2">
        <div className="flex items-center gap-2 flex-wrap">
          <span className="text-sm font-bold text-gray-500">[{slide.index}]</span>
          <span className="font-semibold">{slide.title}</span>
          <Badge variant="outline" className="text-xs">{slide.composition_tag}</Badge>
          {slide.ai_augmented && <Badge className="text-xs bg-purple-100 text-purple-700 hover:bg-purple-100">🤖 AI보충</Badge>}
        </div>
        <ul className="text-sm text-gray-600 space-y-0.5 pl-2">
          {slide.summary_lines.filter(Boolean).map((line, i) => (
            <li key={i}>{line}</li>
          ))}
        </ul>
      </CardContent>
    </Card>
  )
}
