import { useEffect, useRef, type ReactNode } from 'react'
import { useText } from '../i18n/index.ts'
import { Close } from './icons.tsx'

/** The browser's own dialog: it traps focus and closes with Escape. */
export function Modal({ title, onClose, children, wide = false }: { title: string; onClose(): void; children: ReactNode; wide?: boolean }) {
  const t = useText()
  const ref = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const dialog = ref.current
    if (dialog && !dialog.open) dialog.showModal()
  }, [])
  return (
    <dialog ref={ref} className={wide ? 'modal wide' : 'modal'} aria-label={title} onClose={onClose} onClick={(e) => e.target === ref.current && onClose()}>
      <div className="modal-body">
        <header>
          <h2>{title}</h2>
          <button type="button" className="icon" aria-label={t.common.close} onClick={onClose}>
            <Close />
          </button>
        </header>
        {children}
      </div>
    </dialog>
  )
}
