import { expect, test } from '@playwright/test'

test('the public demo opens the fictitious documents and nothing else', async ({ page }) => {
  const requests: string[] = []
  page.on('request', (r) => requests.push(r.url()))
  await page.goto('/')
  await expect(page.locator('input[type="file"]')).toHaveCount(0)
  await expect(page.getByText('Colar uma lista de pontos')).toHaveCount(0)
  await page.getByRole('button', { name: /Um algarismo trocado/ }).click()
  await expect(page.locator('.origin')).toContainText('Documento fictício. A leitura foi escrita à mão')
  await page.getByRole('button', { name: 'É 3, corrigir' }).click()
  await expect(page.locator('[data-check="segments"]')).toHaveAttribute('data-level', 'ok')
  expect(requests.filter((u) => u.includes('/api/') || !/^(http:\/\/127\.0\.0\.1:5181|blob:|data:)/.test(u))).toEqual([])
})
