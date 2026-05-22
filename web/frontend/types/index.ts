export interface TemplateOption {
  filename: string
  display_name: string
}

export interface ThemeColor {
  hex: string
  name: string
}

export interface TemplateInfo {
  session_id: string
  template_name: string
  theme_colors: ThemeColor[]
  preview: {
    cover?: string
    content?: string
    error?: string
  }
}

export interface SlideItem {
  label: string | null
  description: string | null
  values: string[] | null
}

export interface Slide {
  index: number
  category: string
  composition_tag: string
  title: string
  summary_lines: string[]
  ai_augmented: boolean
  ai_augmented_reason: string | null
  items: SlideItem[]
}

export interface Deck {
  deck_title: string
  total_slides: number
  slides: Slide[]
}
