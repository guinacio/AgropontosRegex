import { cpSync, createReadStream, existsSync } from 'node:fs'
import { join, normalize } from 'node:path'
import { fileURLToPath } from 'node:url'
import react from '@vitejs/plugin-react'
import type { Plugin } from 'vite'
import { defineConfig } from 'vitest/config'

const PDFJS = fileURLToPath(new URL('node_modules/pdfjs-dist/', import.meta.url))
const FOLDERS = ['standard_fonts', 'wasm', 'cmaps', 'iccs'].filter((f) => existsSync(PDFJS + f))
const TILES = 'https://tiles.maps.eox.at'

/** pdf.js loads its fonts and image decoders by folder, so they are served and copied as they are. */
function pdfjsFiles(): Plugin {
  let out = ''
  return {
    name: 'pdfjs-files',
    configResolved(c) {
      out = join(c.root, c.build.outDir)
    },
    configureServer(server) {
      server.middlewares.use('/pdfjs', (req, res, next) => {
        const path = normalize(decodeURIComponent(req.url!.split('?')[0]!)).replace(/^[\\/]+/, '')
        const file = join(PDFJS, path)
        if (!FOLDERS.some((f) => path.startsWith(f)) || !existsSync(file)) return next()
        if (file.endsWith('.wasm')) res.setHeader('content-type', 'application/wasm')
        createReadStream(file).pipe(res)
      })
    },
    writeBundle() {
      if (out.endsWith('server')) return
      for (const f of FOLDERS) cpSync(PDFJS + f, join(out, 'pdfjs', f), { recursive: true })
    },
  }
}

/** The page may only talk to itself and, once the user turns it on, to the satellite tiles. */
function contentPolicy(): Plugin {
  const policy = [
    "default-src 'self'",
    "script-src 'self' 'wasm-unsafe-eval'",
    "style-src 'self' 'unsafe-inline'",
    `img-src 'self' blob: data: ${TILES}`,
    `connect-src 'self' blob: data: ${TILES}`,
    "worker-src 'self' blob:",
    "font-src 'self' data:",
    "object-src 'none'",
    "base-uri 'none'",
    "form-action 'none'",
  ].join('; ')
  return {
    name: 'content-policy',
    apply: 'build',
    transformIndexHtml: () => [{ tag: 'meta', attrs: { 'http-equiv': 'Content-Security-Policy', content: policy }, injectTo: 'head-prepend' }],
  }
}

export default defineConfig(({ mode, isSsrBuild }) => ({
  plugins: isSsrBuild ? [] : [react(), pdfjsFiles(), contentPolicy()],
  // Relative paths, so the demo works from any folder of a static host.
  base: './',
  define: { __DEMO__: JSON.stringify(mode === 'demo') },
  build: { outDir: 'dist/app', emptyOutDir: true, target: 'es2023', chunkSizeWarningLimit: 1200 },
  server: { port: 5173, strictPort: true, host: '127.0.0.1', proxy: { '/api': 'http://127.0.0.1:5180' } },
  preview: { host: '127.0.0.1' },
  test: { include: ['tests/unit/**/*.test.ts'] },
}))
