const BASE = process.env.NEXT_PUBLIC_API_URL ?? "http://localhost:8000"

import { TemplateInfo, TemplateOption } from "@/types"

export async function getTemplates(): Promise<TemplateOption[]> {
  const res = await fetch(`${BASE}/templates`)
  if (!res.ok) throw new Error("템플릿 목록 불러오기 실패")
  return res.json()
}

export async function selectTemplate(filename: string): Promise<TemplateInfo> {
  const res = await fetch(`${BASE}/select-template`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ filename }),
  })
  if (!res.ok) throw new Error((await res.json()).detail ?? "템플릿 선택 실패")
  return res.json()
}

export async function uploadTemplate(file: File): Promise<TemplateInfo> {
  const form = new FormData()
  form.append("file", file)
  const res = await fetch(`${BASE}/upload-template`, { method: "POST", body: form })
  if (!res.ok) throw new Error((await res.json()).detail ?? "업로드 실패")
  return res.json()
}

export async function structureContent(
  session_id: string,
  text: string,
  presentation_type: string
) {
  const res = await fetch(`${BASE}/structure`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ session_id, text, presentation_type }),
  })
  if (!res.ok) throw new Error((await res.json()).detail ?? "구성 실패")
  return res.json()
}

export async function reviseContent(session_id: string, instruction: string) {
  const res = await fetch(`${BASE}/revise`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ session_id, instruction }),
  })
  if (!res.ok) throw new Error((await res.json()).detail ?? "수정 실패")
  return res.json()
}

export async function buildPptx(session_id: string): Promise<Blob> {
  const res = await fetch(`${BASE}/build`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ session_id }),
  })
  if (!res.ok) throw new Error((await res.json()).detail ?? "빌드 실패")
  return res.blob()
}
