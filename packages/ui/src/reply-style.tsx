import { useCallback, useRef, useState, type CSSProperties } from 'react'
import type React from 'react'
import type { Lang } from '@genoffice/i18n'
import { AI_REPLY_STYLES, type AiReplyStyle } from './ai-panel-prefs'
import { AI_REPLY_STYLE_LABELS } from './ai-reply-style'
import { setAiPanelReplyStyle, useAiPanelPrefs } from './ai-panel-prefs-store'
import { useDismissablePopover } from './popover-dismiss'

/**
 * Reply-style selector for the shared AI composer, using the exact same pill
 * chip and upward popover pattern as AiModelPicker ("Escolher modelo").
 */
export function ReplyStylePicker({ lang }: { readonly lang: Lang }): React.JSX.Element {
  const { replyStyle } = useAiPanelPrefs()
  const labels = AI_REPLY_STYLE_LABELS[lang] ?? AI_REPLY_STYLE_LABELS.en
  const [open, setOpen] = useState(false)
  const [popStyle, setPopStyle] = useState<CSSProperties>({})
  const chipRef = useRef<HTMLButtonElement>(null)
  const popRef = useRef<HTMLDivElement>(null)

  const close = useCallback(() => setOpen(false), [])
  useDismissablePopover(open, close, {
    inside: () => [chipRef.current, popRef.current],
  })

  const toggle = () => {
    if (!open) {
      const rect = chipRef.current?.getBoundingClientRect()
      if (rect) setPopStyle({ left: rect.left, bottom: window.innerHeight - rect.top + 6 })
    }
    setOpen((v) => !v)
  }

  const pick = (style: AiReplyStyle) => {
    setOpen(false)
    void setAiPanelReplyStyle(style)
  }

  const currentLabel = labels[replyStyle] ?? labels.default

  return (
    <div
      className="ai-model-picker ai-reply-style-picker"
      onKeyDown={(e) => {
        if (e.key === 'Escape' && open) {
          e.stopPropagation()
          setOpen(false)
          chipRef.current?.focus()
        }
      }}
    >
      <button
        ref={chipRef}
        type="button"
        className={`ai-model-chip${open ? ' open' : ''}`}
        onClick={toggle}
        aria-haspopup="listbox"
        aria-expanded={open}
        data-tip={`${labels.title}: ${currentLabel}`}
        aria-label={`${labels.title}: ${currentLabel}`}
      >
        <svg
          className="ai-reply-style-icon"
          width="14"
          height="14"
          viewBox="0 0 24 24"
          fill="none"
          stroke="currentColor"
          strokeWidth="2"
          strokeLinecap="round"
          strokeLinejoin="round"
          aria-hidden="true"
        >
          <path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z" />
          <path d="M19 17l.7 1.8L21.5 19.5l-1.8.7L19 22l-.7-1.8-1.8-.7 1.8-.7L19 17z" />
        </svg>
        <span className="ai-model-chip-text">{currentLabel}</span>
        <svg className="ai-model-chip-caret" width="12" height="12" viewBox="0 0 12 12" aria-hidden>
          <path
            d="M3 4.5 6 7.5l3-3"
            fill="none"
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      </button>
      {open && (
        <div
          ref={popRef}
          className="ai-model-pop"
          role="listbox"
          aria-label={labels.title}
          style={popStyle}
        >
          <div className="ai-model-pop-list">
            {AI_REPLY_STYLES.map((style) => {
              const selected = style === replyStyle
              return (
                <button
                  key={style}
                  type="button"
                  role="option"
                  aria-selected={selected}
                  className={`ai-model-item${selected ? ' selected' : ''}`}
                  onClick={() => pick(style)}
                >
                  <span className="ai-model-item-text">{labels[style]}</span>
                  {selected && (
                    <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden>
                      <path
                        d="M2.5 6.5 5 9l4.5-6"
                        fill="none"
                        stroke="currentColor"
                        strokeWidth="1.6"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    </svg>
                  )}
                </button>
              )
            })}
          </div>
        </div>
      )}
    </div>
  )
}
