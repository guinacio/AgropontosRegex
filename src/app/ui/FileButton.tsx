import { useRef, type ReactNode } from 'react'

export function FileButton({ accept, onFile, className, children }: { accept: string; onFile(file: File): void; className?: string; children: ReactNode }) {
  const input = useRef<HTMLInputElement>(null)
  return (
    <>
      <button type="button" className={className} onClick={() => input.current?.click()}>
        {children}
      </button>
      <input
        ref={input}
        type="file"
        accept={accept}
        hidden
        onChange={(e) => {
          const file = e.target.files?.[0]
          e.target.value = ''
          if (file) onFile(file)
        }}
      />
    </>
  )
}
export const DOCUMENTS = '.pdf,.png,.jpg,.jpeg,application/pdf,image/png,image/jpeg'
export const PROJECTS = '.json,.agropontos.json,application/json'
