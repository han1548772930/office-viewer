import { expect, test } from '@playwright/test'
import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { readFileSync } from 'node:fs'
import { basename, resolve } from 'node:path'

type NativeCase = { fileName: string; kind: string; status: string; sourcePath?: string; sourceSha256?: string; roundtripPath?: string; roundtripSha256?: string }
type NativeContract = { fileName: string; kind: string; contains?: string[]; cells?: Record<string, string>; formulas?: Record<string, string> }
const contracts = JSON.parse(readFileSync(new URL('../fixtures/exchange/native-office-expectations.json', import.meta.url), 'utf8')) as NativeContract[]
for (const contract of contracts) {
  test(`reimports the actual native Office save of ${contract.fileName}`, async ({ page }, testInfo) => {
    const reportPath = resolve(process.env.OFFICE_NATIVE_ROUNDTRIP_REPORT || 'test-results/native-office-roundtrip.json')
    const report = JSON.parse(await readFile(reportPath, 'utf8')) as { cases: NativeCase[] }
    expect(report.cases.filter(candidate => candidate.fileName === contract.fileName)).toHaveLength(1)
    const native = report.cases.find(candidate => candidate.fileName === contract.fileName)
    expect(native?.kind).toBe(contract.kind)
    expect(native?.status).toBe('passed')
    expect(native?.sourcePath).toBeTruthy()
    expect(native?.roundtripPath).toBeTruthy()
    const sourceBytes = await readFile(native!.sourcePath!)
    const nativeBytes = await readFile(native!.roundtripPath!)
    expect(createHash('sha256').update(sourceBytes).digest('hex')).toBe(native!.sourceSha256)
    expect(createHash('sha256').update(nativeBytes).digest('hex')).toBe(native!.roundtripSha256)
    const errors: string[] = []
    page.on('pageerror', error => errors.push(error.message))
    await page.goto('/')
    const chooser = page.waitForEvent('filechooser')
    await page.getByRole('button', { name: '打开 Office 文件', exact: true }).click()
    await (await chooser).setFiles(native!.roundtripPath!)
    await expect(page.getByRole('button', { name: '重命名当前文件', exact: true })).toHaveText(basename(native!.roundtripPath!))
    await expect(page.locator('.workspace-task-strip')).toBeHidden()
    if (contract.kind === 'document') {
      const bridge = page.getByRole('textbox', { name: '文档文字输入', exact: true })
      await expect(bridge).toBeVisible()
      await bridge.focus(); await bridge.press('Control+A')
      const text = await bridge.evaluate(element => {
        const clipboard = new DataTransfer()
        element.dispatchEvent(new ClipboardEvent('copy', { bubbles: true, cancelable: true, clipboardData: clipboard }))
        return clipboard.getData('text/plain')
      })
      for (const expected of contract.contains ?? []) expect(text).toContain(expected)
    } else {
      const address = page.getByRole('textbox', { name: '名称框', exact: true })
      const formula = page.getByRole('textbox', { name: '公式编辑', exact: true })
      for (const [cell, value] of Object.entries({ ...contract.cells, ...contract.formulas })) {
        await address.fill(cell); await address.press('Enter')
        await expect(formula).toHaveValue(value)
      }
    }
    expect(errors).toEqual([])
    await testInfo.attach('native-office-reimport.json', { body: Buffer.from(JSON.stringify({ contract, native }, null, 2)), contentType: 'application/json' })
  })
}
