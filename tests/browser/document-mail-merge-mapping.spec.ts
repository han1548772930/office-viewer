import { expect, test } from '@playwright/test'

// Draft: Word mapping XML + embedded CSV -> preview -> template and output DOCX reopens.
test('a mapped field inside a native IF uses the imported alias while ordinary fields use the header', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  const result = await page.evaluate(async () => {
    const runtime = '/src/runtime.ts'
    const { officeAPI } = await import(/* @vite-ignore */ runtime) as typeof import('../../examples/workbench/src/runtime')
    const model = officeAPI.createDocument({}, { makeCurrent: false }).getModel(), paragraph = model.blocks[0]!
    const text = 'Dear placeholder / direct', instruction = 'IF  = "Alice" "Chosen" "No"'
    const code = [
      '<w:r><w:instrText xml:space="preserve"> IF </w:instrText></w:r>',
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
      '<w:r><w:instrText xml:space="preserve"> MERGEFIELD First_Name \\m </w:instrText></w:r>',
      '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
      '<w:r><w:instrText xml:space="preserve"> = "Alice" "Chosen" "No" </w:instrText></w:r>',
    ].join('')
    const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const source = await officeAPI.exportDocBySnapshotAsync({ ...model, id: undefined, name: 'mapped-template.docx', blocks: [{ ...paragraph,
      runs: [{ ...paragraph.runs[0]!, text }], metadata: { documentTextFields: { version: 1, fields: [
        { id: 'mapped-if', field: 'IF', instruction, startOffset: 5, endOffset: 16,
          metadata: { source: { format: 'docx', instruction, instructionXml: code, instructionNamespaces: { w: word } } } },
        { id: 'plain', field: 'MERGEFIELD', instruction: 'MERGEFIELD FirstName', startOffset: 19, endOffset: 25 },
      ] } } }], metadata: { documentMailMergeConnection: { version: 1,
        sourceXml: `<w:mailMerge xmlns:w="${word}" xmlns:r="${relationships}"><w:mainDocumentType w:val="formLetters"/>`
          + '<w:dataType w:val="textFile"/><w:dataSource r:id="rIdRecipients"/><w:odso><w:fieldMapData>'
          + '<w:type w:val="dbColumn"/><w:name w:val="Old header"/><w:mappedName w:val="First Name"/><w:column w:val="1"/>'
          + '</w:fieldMapData></w:odso></w:mailMerge>',
        package: { version: 1, ownerPart: 'word/settings.xml', relationships: [
          { id: 'rIdRecipients', kind: `${relationships}/mailMergeSource`, target: 'recipients.csv', external: false },
        ], parts: [{ partName: 'word/recipients.csv', contentType: 'text/csv', dataBase64: btoa('FirstName,Given name\nPlain,Alice\nOther,Bob\n') }] },
      } } })
    async function reopen(file: File | undefined) {
      if (!file) throw new Error('DOCX was not generated')
      const id = await officeAPI.importDocToUnitIdAsync(file)
      const doc = id && officeAPI.getDocument(id)
      if (!doc) throw new Error('DOCX was not reopened')
      return doc
    }
    const template = await reopen(source)
    const recipients = await template.importMailMergeConnection({ delimiter: ',' })
    template.setMailMergeData(recipients)
    const textOf = (document: typeof model) => document.blocks[0]!.runs.map(run => run.text).join('')
    const preview = textOf(template.previewMailMerge(0).model)
    const unchanged = textOf(template.getModel())
    const reopened = await reopen(await officeAPI.exportDocByUnitIdAsync(template.id))
    const saved = reopened.getMailMergeData()?.fieldMappings
    const connectionPreserved = !!reopened.getMailMergeConnection()?.sourceXml.includes('fieldMapData')
    const [generated] = await reopened.generateMailMerge({ recordIndices: [1] })
    const output = await reopen(await officeAPI.exportDocBySnapshotAsync(generated!.model))
    return { preview, unchanged, saved, connectionPreserved, output: textOf(output.getModel()),
      leakedConnection: !!output.getMailMergeConnection(), leakedData: !!output.getMailMergeData() }
  })
  expect(result).toEqual({ preview: 'Dear Chosen / Plain', unchanged: 'Dear placeholder / direct',
    saved: [{ name: 'First Name', column: 'Given name' }], connectionPreserved: true,
    output: 'Dear No / Other', leakedConnection: false, leakedData: false })
})
