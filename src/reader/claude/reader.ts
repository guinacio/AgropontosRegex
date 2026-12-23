import Anthropic from '@anthropic-ai/sdk'
import { betaZodOutputFormat } from '@anthropic-ai/sdk/helpers/beta/zod'
import type { PageImage } from '../../core/model/types.ts'
import { ReaderError, type PerimeterReader } from '../index.ts'
import { mergePages, type ReadPage } from './merge.ts'
import { SYSTEM, userText } from './prompt.ts'
import { pageReadingSchema } from './schema.ts'

export const DEFAULT_MODEL = 'claude-opus-5-6'
const PAGES_AT_ONCE = 3
const PAGE_TIMEOUT_MS = 6 * 60_000

export type Usage = { page: number; model: string; inputTokens: number; outputTokens: number }
export type ClaudeReaderConfig = {
  client: Anthropic
  model?: string
  /** Counts only. Page content never goes to a log. */
  onUsage?(usage: Usage): void
}

function translate(error: unknown, page: number, signal: AbortSignal): ReaderError {
  if (error instanceof ReaderError) return error
  if (signal.aborted || error instanceof Anthropic.APIUserAbortError) return new ReaderError('aborted', page)
  if (error instanceof Anthropic.APIConnectionTimeoutError) return new ReaderError('timeout', page)
  if (error instanceof Anthropic.APIConnectionError) return new ReaderError('network', page)
  if (error instanceof Anthropic.AuthenticationError || error instanceof Anthropic.PermissionDeniedError) return new ReaderError('auth', page)
  if (error instanceof Anthropic.RateLimitError) return new ReaderError('rate-limit', page)
  if (error instanceof Anthropic.APIError) return new ReaderError(error.status === 413 ? 'too-large' : 'api', page)
  return new ReaderError('api', page)
}

// Only the schema: with the SDK's parser attached, a cut-off answer would throw before we see why it stopped.
const { type, schema } = betaZodOutputFormat(pageReadingSchema)
const format = { type, schema }

async function readPage(image: PageImage, config: ClaudeReaderConfig, signal: AbortSignal): Promise<ReadPage> {
  const message = await config.client.beta.messages
    .stream(
      {
        model: config.model ?? DEFAULT_MODEL,
        max_tokens: 64_000,
        system: SYSTEM,
        betas: ['server-side-fallback-2026-07-01'],
        // A page the safety classifiers decline by mistake is retried on another model by the API.
        fallbacks: 'default',
        output_config: { effort: 'medium', format },
        messages: [
          {
            role: 'user',
            content: [
              {
                type: 'image',
                source: { type: 'base64', media_type: image.mediaType, data: image.data },
                // Boxes are pixels of the image we sent, so a silent resize would misplace all of them.
                transformations: { oversized_image: 'error' },
              },
              { type: 'text', text: userText(image.width, image.height) },
            ],
          },
        ],
      },
      { signal, timeout: PAGE_TIMEOUT_MS },
    )
    .finalMessage()

  config.onUsage?.({ page: image.page, model: message.model, inputTokens: message.usage.input_tokens, outputTokens: message.usage.output_tokens })

  if (message.stop_reason === 'refusal') throw new ReaderError('refused', image.page)
  if (message.stop_reason === 'max_tokens' || message.stop_reason === 'model_context_window_exceeded') throw new ReaderError('cut-off', image.page)
  if (message.stop_reason !== 'end_turn') throw new ReaderError('schema', image.page)
  const text = message.content.findLast((b) => b.type === 'text')?.text
  let data: unknown
  try {
    data = JSON.parse(text ?? '')
  } catch {
    throw new ReaderError('schema', image.page)
  }
  const parsed = pageReadingSchema.safeParse(data)
  if (!parsed.success) throw new ReaderError('schema', image.page)
  return { page: image.page, width: image.width, height: image.height, reading: parsed.data }
}

/** One request per page, a few at a time. A page whose output breaks the schema gets one more try. */
export function claudeReader(config: ClaudeReaderConfig): PerimeterReader {
  return {
    id: 'claude',
    async read(pages, { signal, onProgress }) {
      const results: ReadPage[] = []
      const queue = [...pages]
      const stop = new AbortController()
      const either = AbortSignal.any([signal, stop.signal])
      const attempt = async (image: PageImage) => {
        try {
          return await readPage(image, config, either)
        } catch (e) {
          const error = translate(e, image.page, signal)
          if (error.code !== 'schema') throw error
          return await readPage(image, config, either).catch((again) => {
            throw translate(again, image.page, signal)
          })
        }
      }
      const worker = async () => {
        for (let image = queue.shift(); image; image = queue.shift()) {
          results.push(await attempt(image))
          onProgress(results.length, pages.length)
        }
      }
      onProgress(0, pages.length)
      try {
        await Promise.all(Array.from({ length: Math.min(PAGES_AT_ONCE, pages.length) }, worker))
      } catch (e) {
        stop.abort()
        throw e
      }
      return mergePages(results)
    },
  }
}
