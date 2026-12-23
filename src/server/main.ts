import { fileURLToPath } from 'node:url'
import { relative } from 'node:path'
import { existsSync } from 'node:fs'
import Anthropic from '@anthropic-ai/sdk'
import { serve } from '@hono/node-server'
import { serveStatic } from '@hono/node-server/serve-static'
import { claudeReader, DEFAULT_MODEL } from '../reader/claude/reader.ts'
import { createApp } from './app.ts'

const { env } = process
const model = env.AGROPONTOS_MODEL || DEFAULT_MODEL
const port = Number(env.PORT) || 5180
const log = (line: string) => console.log(`${new Date().toISOString()} ${line}`)

// The SDK finds the credential itself. The key is never printed or sent to the page.
const hasCredential = Boolean(env.ANTHROPIC_API_KEY || env.ANTHROPIC_AUTH_TOKEN || env.ANTHROPIC_PROFILE)
const reader = hasCredential
  ? claudeReader({ client: new Anthropic(), model, onUsage: (u) => log(`usage page=${u.page} model=${u.model} in=${u.inputTokens} out=${u.outputTokens}`) })
  : null

const app = createApp({ reader, model, log })
const built = fileURLToPath(new URL('../app', import.meta.url))
if (existsSync(built)) app.use('*', serveStatic({ root: relative(process.cwd(), built) || '.' }))

serve({ fetch: app.fetch, port, hostname: '127.0.0.1' }, () => {
  console.log(`AgroPontos: http://127.0.0.1:${port}`)
  console.log(reader ? `Leitura ligada, modelo ${model}.` : 'Sem chave: exemplos e pontos colados funcionam, leitura de arquivos não.')
})
