export type { PerimeterReader, PageImage, ReadOptions } from '../core/model/types.ts'

export const READER_ERRORS = ['no-key', 'auth', 'refused', 'schema', 'cut-off', 'timeout', 'rate-limit', 'too-large', 'network', 'aborted', 'api'] as const
export type ReaderErrorCode = (typeof READER_ERRORS)[number]

/** Every way a reading can fail. The app has a message for each, and manual entry stays open. */
export class ReaderError extends Error {
  readonly code: ReaderErrorCode
  readonly page: number | undefined
  constructor(code: ReaderErrorCode, page?: number) {
    super(page === undefined ? code : `${code} (page ${page})`)
    this.name = 'ReaderError'
    this.code = code
    this.page = page
  }
}
