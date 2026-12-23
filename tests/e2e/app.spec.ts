import { readFileSync } from 'node:fs'
import { expect, test, type Page } from '@playwright/test'

const sample = async (page: Page, name: RegExp) => {
  await page.goto('/')
  await page.getByRole('button', { name }).click()
  await expect(page.locator('.canvas-host canvas')).toBeVisible()
}
const level = (page: Page, check: string) => page.locator(`[data-check="${check}"]`).getAttribute('data-level')
const row = (page: Page, id: string) => page.locator(`tr[data-row="${id}"]`)
const download = async (page: Page, button: RegExp, format?: RegExp) => {
  await page.getByRole('button', { name: button }).click()
  const dialog = page.getByRole('dialog')
  if (format) await dialog.getByRole('radio', { name: format }).check()
  const [file] = await Promise.all([page.waitForEvent('download'), dialog.getByRole('button', { name: /^Exportar/ }).click()])
  return { name: file.suggestedFilename(), text: readFileSync(await file.path(), 'utf8') }
}

let problems: string[] = []
test.beforeEach(({ page }) => {
  problems = []
  page.on('pageerror', (e) => problems.push(String(e)))
  page.on('console', (m) => m.type() === 'error' && problems.push(m.text()))
})
test.afterEach(() => expect(problems).toEqual([]))

test('one wrong digit: see it, fix it, undo, redo, export', async ({ page }) => {
  await sample(page, /Um algarismo trocado/)
  await expect(page.locator('.card')).toContainText('É 3 ou 8?')
  expect(await level(page, 'segments')).toBe('error')
  await expect(page.locator('.corner.error text')).toHaveText('P-06, 50 m fora')
  await expect(row(page, 'v6')).toContainText('7.642.381,07')
  await expect(row(page, 'v5').locator('.wrong')).toHaveCount(2)

  await page.getByRole('button', { name: 'É 3, corrigir' }).click()
  await expect(page.locator('.card')).toHaveCount(0)
  expect(await level(page, 'segments')).toBe('ok')
  expect(await level(page, 'area')).toBe('ok')
  await expect(row(page, 'v6')).toContainText('7.642.331,07')

  await page.keyboard.press('Control+z')
  await expect(page.locator('.card')).toBeVisible()
  await page.keyboard.press('Control+y')
  await expect(page.locator('.card')).toHaveCount(0)

  const kml = await download(page, /Exportar KML/)
  expect(kml.name).toMatch(/^matricula-12-408.*\.kml$/)
  expect(kml.text).toContain('0 erro(s)')
  expect(kml.text).not.toContain('Boa Esperança')
  const csv = await download(page, /Exportar CSV/, /N,E/)
  expect(csv.text.split('\r\n')[6]).toBe('7642331.07,413498.63')
})

test('keeping the reading leaves the error open, and the export says so', async ({ page }) => {
  await sample(page, /Um algarismo trocado/)
  await page.getByRole('button', { name: 'É 8, manter' }).click()
  await expect(page.locator('.card')).toHaveCount(0)
  expect(await level(page, 'segments')).toBe('error')
  await page.getByRole('button', { name: /Exportar KML/ }).click()
  await expect(page.getByRole('dialog').getByRole('alert')).toContainText('Há 1 conferência com erro.')
  await page.keyboard.press('Escape')
  await expect(page.getByRole('dialog')).toHaveCount(0)
})

test('page, drawing and table select the same vertex', async ({ page }) => {
  await sample(page, /UTM em texto corrido/)
  await page.locator('[data-corner="v3"]').click()
  await expect(row(page, 'v3')).toHaveClass(/active/)
  await expect(page.locator('.highlight.active').first()).toHaveAttribute('data-vertex', 'v3')
  await page.locator('.highlight[data-vertex="v10"]').first().click()
  await expect(row(page, 'v10')).toHaveClass(/active/)
  await expect(page.locator('[data-corner="v10"]')).toHaveClass(/active/)
})

test('the table works from the keyboard', async ({ page }) => {
  await sample(page, /UTM em texto corrido/)
  await row(page, 'v1').locator('[data-field="label"]').focus()
  await page.keyboard.press('ArrowDown')
  await page.keyboard.press('ArrowRight')
  await page.keyboard.press('Enter')
  await page.keyboard.type('412.752,87')
  await page.keyboard.press('Enter')
  await expect(row(page, 'v2')).toContainText('412.752,87')
  expect(await level(page, 'segments')).toBe('error')
  await expect(row(page, 'v3').locator('[data-field="a"]')).toBeFocused()
  await page.keyboard.press('Enter')
  await page.keyboard.type('abc')
  await page.keyboard.press('Enter')
  await expect(page.locator('td input')).toHaveAttribute('aria-invalid', 'true')
  await page.keyboard.press('Escape')
  await expect(row(page, 'v3')).toContainText('413.106,31')
})

test('add, delete and move keep what can be kept', async ({ page }) => {
  await sample(page, /UTM em texto corrido/)
  await row(page, 'v4').locator('[data-field="label"]').click()
  await page.getByRole('button', { name: 'Excluir' }).click()
  await expect(page.locator('tbody tr')).toHaveCount(11)
  await page.getByRole('button', { name: 'Adicionar' }).click()
  await expect(page.locator('tbody tr')).toHaveCount(12)
  await page.keyboard.press('Control+z')
  await page.keyboard.press('Control+z')
  await expect(page.locator('tbody tr')).toHaveCount(12)
  expect(await level(page, 'segments')).toBe('ok')
})

test('1978 bearings: no position until the user gives a start', async ({ page }) => {
  await sample(page, /Rumos de 1978/)
  await expect(page.locator('.no-place')).toHaveText('sem posição')
  await expect(page.locator('.side.assumed')).toHaveCount(1)
  await expect(page.getByRole('button', { name: 'Satélite' })).toBeDisabled()
  const local = await download(page, /Exportar KML/)
  expect(local.text).toContain('X_M,Y_M')

  await page.getByRole('button', { name: 'Ajustes' }).click()
  const dialog = page.getByRole('dialog')
  await dialog.getByLabel('Datum').selectOption('SIRGAS2000')
  await dialog.getByLabel('Fuso').selectOption('22S')
  await dialog.getByRole('combobox', { name: /^Alqueire/ }).selectOption('2.42')
  await dialog.getByLabel('E (m)').fill('612.300,00')
  await dialog.getByLabel('N (m)').fill('7.481.200,00')
  await dialog.getByRole('button', { name: 'Aplicar' }).click()
  expect(await level(page, 'reference')).toBe('ok')
  await expect(page.locator('.no-place')).toHaveCount(0)
  await expect(page.getByRole('button', { name: 'Satélite' })).toBeEnabled()
})

test('two pages: selecting a vertex opens its page', async ({ page }) => {
  await sample(page, /Memorial em duas páginas/)
  await expect(page.locator('.document .toolbar')).toContainText('Página 1 de 2')
  await row(page, 'v11').locator('[data-field="label"]').click()
  await expect(page.locator('.document .toolbar')).toContainText('Página 2 de 2')
  await expect(page.locator('.highlight.active').first()).toBeVisible()
})

for (const name of [/Tabela no formato SIGEF/, /Caminhamento em SAD 69/, /UTM em texto corrido/]) {
  test(`clean sample ${name.source} shows no error`, async ({ page }) => {
    await sample(page, name)
    await expect(page.locator('.clean')).toBeVisible()
    await expect(page.locator('[data-level="error"], [data-level="attention"]')).toHaveCount(0)
  })
}

test('a page with no perimeter says so', async ({ page }) => {
  await sample(page, /Outro tipo de documento/)
  await expect(page.locator('.points')).toContainText('Nenhum perímetro encontrado')
  await expect(page.locator('[data-check="shape"]')).toContainText('Sem conferência')
  await expect(page.getByRole('button', { name: /Exportar KML/ })).toBeDisabled()
})

test('no key: open a file, turn it, cover a name, then type the points', async ({ page }) => {
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles('fixtures/two-pages/document.pdf')
  await expect(page.getByText('Leitura desligada')).toBeVisible()
  await expect(page.locator('.thumb')).toHaveCount(2)
  await expect(page.locator('.mask-area canvas')).toBeVisible()
  const area = (await page.getByTestId('mask-area').boundingBox())!
  await page.mouse.move(area.x + 100, area.y + 100)
  await page.mouse.down()
  await page.mouse.move(area.x + 300, area.y + 130, { steps: 4 })
  await page.mouse.up()
  await expect(page.locator('.mask')).toHaveCount(1)
  await page.getByRole('button', { name: 'Girar' }).click()
  await expect(page.locator('.mask')).toHaveCount(1)
  await page.getByRole('button', { name: 'Digitar os pontos' }).click()
  await page.getByRole('dialog').getByRole('textbox').fill('A;412.318,42;7.642.905,16\nB;412.742,87;7.643.021,55\nC;413.106,31;7.642.874,90')
  await page.getByRole('dialog').getByLabel('Fuso').selectOption('23S')
  await page.getByRole('button', { name: 'Usar 3 pontos' }).click()
  await expect(page.locator('tbody tr')).toHaveCount(3)
  await expect(page.locator('.canvas-host canvas')).toBeVisible()
  expect(await level(page, 'reference')).toBe('ok')
})

test('a reading from the server fills the workbench, and covers are black in what is sent', async ({ page }) => {
  const { reading } = JSON.parse(readFileSync('fixtures/utm-misread/reading.json', 'utf8'))
  await page.route('**/api/status', (r) => r.fulfill({ json: { ready: true, model: 'claude-opus-5-6' } }))
  let sent: { page: number; width: number; height: number; data: string }[] = []
  await page.route('**/api/read', (r) => {
    sent = r.request().postDataJSON().pages
    return r.fulfill({ contentType: 'application/x-ndjson', body: `${JSON.stringify({ type: 'progress', done: 1, total: 1 })}\n${JSON.stringify({ type: 'result', reading })}\n` })
  })
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles('fixtures/utm-misread/document.pdf')
  await expect(page.getByText('30 dias')).toBeVisible()
  await expect(page.locator('.mask-area canvas')).toBeVisible()
  const area = (await page.getByTestId('mask-area').boundingBox())!
  await page.mouse.move(area.x + area.width * 0.25, area.y + 100)
  await page.mouse.down()
  await page.mouse.move(area.x + area.width * 0.75, area.y + 200, { steps: 4 })
  await page.mouse.up()
  await page.getByRole('button', { name: 'Enviar 1 página' }).click()
  await expect(page.locator('.card')).toBeVisible()
  await expect(page.locator('.origin')).toHaveAttribute('data-provenance', 'model')
  expect(sent).toHaveLength(1)
  expect(Math.ceil(sent[0]!.width / 28) * Math.ceil(sent[0]!.height / 28)).toBeLessThanOrEqual(4784)
  const pixel = await page.evaluate(async ({ data, x, y }) => {
    const image = await createImageBitmap(await (await fetch(`data:image/jpeg;base64,${data}`)).blob())
    const canvas = Object.assign(document.createElement('canvas'), { width: image.width, height: image.height })
    const ctx = canvas.getContext('2d')!
    ctx.drawImage(image, 0, 0)
    return [...ctx.getImageData(image.width * x, image.height * y, 1, 1).data]
  }, { data: sent[0]!.data, x: 0.5, y: 150 / area.height })
  expect(Math.max(...pixel.slice(0, 3))).toBeLessThan(45)
})

test('a failed reading explains itself and keeps the pages', async ({ page }) => {
  await page.route('**/api/status', (r) => r.fulfill({ json: { ready: true, model: 'claude-opus-5-6' } }))
  await page.route('**/api/read', (r) => r.fulfill({ contentType: 'application/x-ndjson', body: `${JSON.stringify({ type: 'error', code: 'refused', page: 1 })}\n` }))
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles('fixtures/utm-prose/document.pdf')
  await page.getByRole('button', { name: 'Enviar 1 página' }).click()
  await expect(page.getByRole('alert')).toContainText('Página 1: O modelo recusou esta página.')
  await expect(page.locator('.thumb')).toHaveCount(1)
})

test('save a project and open it again', async ({ page }) => {
  await sample(page, /Um algarismo trocado/)
  await page.getByRole('button', { name: 'É 3, corrigir' }).click()
  const [file] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Salvar projeto' }).click()])
  const path = await file.path()
  await page.getByRole('button', { name: /Voltar ao início/ }).click()
  await page.locator('input[type="file"]').nth(1).setInputFiles({ name: 'x.agropontos.json', mimeType: 'application/json', buffer: readFileSync(path) })
  await expect(row(page, 'v6')).toContainText('7.642.331,07')
  await expect(page.getByText('Sem página para mostrar')).toBeVisible()
})

test('a file of the wrong kind is refused in words', async ({ page }) => {
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles({ name: 'a.pdf', mimeType: 'application/pdf', buffer: Buffer.from('hello') })
  await expect(page.getByRole('alert')).toContainText('não é PDF, PNG ou JPG')
})

test('satellite asks first, and nothing goes out before the yes', async ({ page }) => {
  const outside: string[] = []
  const tile = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64')
  await page.route(/tiles\.maps\.eox\.at/, (r) => {
    outside.push(r.request().url())
    return r.fulfill({ contentType: 'image/png', body: tile })
  })
  await sample(page, /UTM em texto corrido/)
  await page.getByRole('button', { name: 'Satélite' }).click()
  await expect(page.getByRole('dialog')).toContainText('tiles.maps.eox.at')
  // Saying no is not a yes for the next click.
  await page.getByRole('button', { name: 'Cancelar' }).click()
  await page.getByRole('button', { name: 'Satélite' }).click()
  await expect(page.getByRole('dialog')).toContainText('tiles.maps.eox.at')
  expect(outside).toEqual([])
  await page.getByRole('button', { name: 'Ligar' }).click()
  await expect(page.getByTestId('satellite')).toHaveAttribute('data-ready', 'true')
  const map = (await page.getByTestId('satellite').boundingBox())!
  expect(map.height).toBeGreaterThan(200)
  await expect(page.locator('.maplibregl-ctrl-attrib')).toContainText('EOX')
  await expect.poll(() => outside.length).toBeGreaterThan(0)
})

test('English', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('button', { name: 'English' }).click()
  await page.getByRole('button', { name: /One wrong digit/ }).click()
  await expect(page.locator('.card')).toContainText('Is it 3 or 8?')
})

test('covers from the keyboard, and a drag the system interrupts', async ({ page }) => {
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles('fixtures/utm-prose/document.pdf')
  await expect(page.locator('.mask-area canvas')).toBeVisible()
  await page.getByRole('button', { name: 'Adicionar tarja' }).press('Enter')
  const cover = page.getByRole('button', { name: /^Tarja 1/ })
  await expect(cover).toBeFocused()
  const before = (await cover.boundingBox())!
  await page.keyboard.press('ArrowDown')
  await page.keyboard.press('Shift+ArrowRight')
  const after = (await cover.boundingBox())!
  expect(after.y).toBeGreaterThan(before.y)
  expect(after.width).toBeGreaterThan(before.width)
  await page.keyboard.press('Delete')
  await expect(page.locator('.mask')).toHaveCount(0)

  const area = (await page.getByTestId('mask-area').boundingBox())!
  await page.mouse.move(area.x + 100, area.y + 100)
  await page.mouse.down()
  await page.mouse.move(area.x + 300, area.y + 150)
  await page.getByTestId('mask-area').dispatchEvent('pointercancel', { pointerId: 1 })
  await expect(page.locator('.mask:not(.draft)')).toHaveCount(1)
  await page.mouse.up()
  await expect(page.locator('.mask')).toHaveCount(1)
})

test('leaving asks when something would be lost', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('button', { name: 'Colar uma lista de pontos' }).click()
  await page.getByRole('dialog').getByRole('textbox').fill('A;412.318,42;7.642.905,16\nB;412.742,87;7.643.021,55\nC;413.106,31;7.642.874,90')
  await page.getByRole('button', { name: 'Usar 3 pontos' }).click()
  const logo = page.getByRole('button', { name: /Voltar ao início/ })
  await logo.click()
  await page.getByRole('button', { name: 'Cancelar' }).click()
  await expect(page.locator('tbody tr')).toHaveCount(3)
  await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Salvar projeto' }).click()])
  await logo.click()
  await expect(page.getByText('Exemplos fictícios')).toBeVisible()
})

test('leaving an edited sample asks too', async ({ page }) => {
  await sample(page, /Um algarismo trocado/)
  await page.getByRole('button', { name: 'É 3, corrigir' }).click()
  await page.getByRole('button', { name: /Voltar ao início/ }).click()
  await expect(page.getByRole('dialog')).toContainText('Sair sem salvar?')
  await page.getByRole('button', { name: 'Sair sem salvar' }).click()
  await expect(page.getByText('Exemplos fictícios')).toBeVisible()
})

test('a turned page is turned again when the project is reopened', async ({ page }) => {
  const shape = async (selector: string) => {
    await expect(page.locator(`${selector} canvas`)).toBeVisible()
    const box = (await page.locator(selector).boundingBox())!
    return box.width > box.height ? 'lying' : 'standing'
  }
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles('fixtures/utm-prose/document.pdf')
  expect(await shape('.mask-area')).toBe('standing')
  await page.getByRole('button', { name: 'Girar' }).click()
  await page.getByRole('button', { name: 'Digitar os pontos' }).click()
  await page.getByRole('dialog').getByRole('textbox').fill('A;412.318,42;7.642.905,16\nB;412.742,87;7.643.021,55\nC;413.106,31;7.642.874,90')
  await page.getByRole('button', { name: 'Usar 3 pontos' }).click()
  const [file] = await Promise.all([page.waitForEvent('download'), page.getByRole('button', { name: 'Salvar projeto' }).click()])
  const buffer = readFileSync(await file.path())
  await page.getByRole('button', { name: /Voltar ao início/ }).click()
  await page.locator('input[type="file"]').nth(1).setInputFiles({ name: 'x.agropontos.json', mimeType: 'application/json', buffer })
  await page.locator('.no-page input[type="file"]').setInputFiles('fixtures/utm-prose/document.pdf')
  expect(await shape('.canvas-host')).toBe('lying')
})

test('the pages stay as they are while they are being read', async ({ page }) => {
  await page.route('**/api/status', (r) => r.fulfill({ json: { ready: true, model: 'claude-opus-5-6' } }))
  let release = () => {}
  const held = new Promise<void>((resolve) => (release = resolve))
  await page.route('**/api/read', async (r) => {
    await held
    await r.fulfill({ contentType: 'application/x-ndjson', body: `${JSON.stringify({ type: 'error', code: 'refused', page: 1 })}\n` })
  })
  await page.goto('/')
  await page.locator('input[type="file"]').first().setInputFiles('fixtures/utm-prose/document.pdf')
  await page.getByRole('button', { name: 'Enviar 1 página' }).click()
  for (const name of ['Girar', 'Adicionar tarja']) await expect(page.getByRole('button', { name })).toBeDisabled()
  release()
  await expect(page.getByRole('button', { name: 'Girar' })).toBeEnabled()
})

test('undoing an added vertex leaves the next one in the right place', async ({ page }) => {
  await sample(page, /UTM em texto corrido/)
  const names = () => page.locator('tbody [data-field="label"]').allTextContents()
  await page.getByRole('button', { name: 'Adicionar' }).click()
  await page.keyboard.press('Control+z')
  await expect(page.locator('tbody button[tabindex="0"]').first()).toBeVisible()
  await page.getByRole('button', { name: 'Adicionar' }).click()
  await expect.poll(names).toHaveLength(13)
  expect((await names()).at(-1)).toMatch(/^N/)
})
