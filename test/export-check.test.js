import test from 'node:test'
import assert from 'node:assert/strict'
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import os from 'node:os'
import path from 'node:path'
import { apply, name, inject } from '../src/index.js'
import { checkFile } from '../src/core/checks.js'
import { buildZip } from './zipbuild.js'

function mockCtx() {
  const commands = new Map()
  const tools = new Map()
  return {
    commands,
    tools,
    log() {},
    commandsApi: {
      register(definition) {
        commands.set(definition.name, definition)
        return () => commands.delete(definition.name)
      },
    },
    toolsApi: {
      register(definition) {
        tools.set(definition.name, definition)
        return () => tools.delete(definition.name)
      },
    },
  }
}

const CONTENT_TYPES = '<?xml version="1.0"?><Types><Default Extension="xml" ContentType="application/xml"/></Types>'

function docx(extra = {}) {
  return buildZip({
    '[Content_Types].xml': CONTENT_TYPES,
    'word/document.xml':
      '<w:document><w:body>' +
      '<w:p><w:r><w:rPr><w:rFonts w:ascii="Fancy Display" w:eastAsia="\u5b8b\u4f53"/></w:rPr><w:t>hello</w:t></w:r></w:p>' +
      '<w:p><w:r><w:instrText>TOC \\o "1-3" \\h \\z \\u</w:instrText></w:r></w:p>' +
      '<w:p><w:ins><w:r><w:t>inserted</w:t></w:r></w:ins></w:p>' +
      '<w:tbl>' + new Array(30).fill('<w:tr><w:tc><w:p/></w:tc></w:tr>').join('') + '</w:tbl>' +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="12000" w:bottom="1440" w:left="12000"/></w:sectPr>' +
      '</w:body></w:document>',
    'word/fontTable.xml': '<w:fonts><w:font w:name="Calibri"/><w:font w:name="\u5b8b\u4f53"/></w:fonts>',
    'word/settings.xml': '<w:settings><w:zoom w:percent="100"/></w:settings>',
    'word/comments.xml': '<w:comments><w:comment w:id="1"><w:p/></w:comment></w:comments>',
    'word/_rels/document.xml.rels':
      '<Relationships><Relationship Id="rId1" Type="image" Target="media/image1.png"/></Relationships>',
    'word/media/image1.png': Buffer.alloc(0),
    ...extra,
  })
}

function xlsx() {
  return buildZip({
    '[Content_Types].xml': CONTENT_TYPES,
    'xl/workbook.xml': '<workbook><calcPr calcId="191029"/></workbook>',
    'xl/worksheets/sheet1.xml':
      '<worksheet><sheetData><row r="2">' +
      '<c r="B2"><f>A1/0</f><v>#DIV/0!</v></c>' +
      '<c r="C2"><f>Old!A1</f><v>#REF!</v></c>' +
      '</row></sheetData></worksheet>',
    'xl/sharedStrings.xml': '<sst uniqueCount="3"><si>a</si><si>b</si></sst>',
    'xl/externalLinks/externalLink1.xml': '<externalLink/>',
  })
}

function pptx() {
  return buildZip({
    '[Content_Types].xml': CONTENT_TYPES,
    'ppt/presentation.xml': '<p:presentation><p:sldSz cx="12192000" cy="6858000"/></p:presentation>',
    'ppt/slides/slide1.xml': '<p:sld><a:rPr><a:latin typeface="Boutique Sans"/></a:rPr></p:sld>',
    'ppt/slides/_rels/slide1.xml.rels':
      '<Relationships><Relationship Id="rId2" Type="video" Target="../media/movie1.mp4"/></Relationships>',
    'ppt/media/movie1.mp4': Buffer.alloc(0),
  })
}

const PDF_BYTES = Buffer.from(
  '%PDF-1.7\n1 0 obj<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>endobj\n' +
    '2 0 obj<</Type/Page/Parent 3 0 R>>endobj\n' +
    'trailer<</Root 4 0 R>>\n%%EOF\n',
  'latin1',
)

test('plugin exposes the DSH contract', () => {
  assert.equal(name, 'dsh-export-check')
  assert.deepEqual([...inject], ['tools', 'commands'])
})

test('a docx with four real defects is reported with evidence and codes', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-xcheck-'))
  try {
    const file = path.join(dir, 'report.docx')
    await writeFile(file, docx())
    const { report } = await checkFile(file, { root: dir })
    const codes = new Set(report.issues.map((issue) => issue.code))
    assert.ok(codes.has('X002'), 'dangling media relationship')
    assert.ok(codes.has('X003'), 'font used but not declared')
    assert.ok(codes.has('X004'), 'stale TOC')
    assert.ok(codes.has('X005'), 'margins wider than the page')
    assert.ok(codes.has('X008'), 'long table without cantSplit')
    assert.ok(codes.has('X009'), 'tracked changes')
    assert.ok(codes.has('X011'), 'zero-byte media')
    for (const issue of report.issues) assert.ok(issue.evidence.length >= 1, `${issue.code} needs evidence`)
    assert.equal(report.meta.label, 'report.docx')
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('xlsx cached errors, external links and a wrong uniqueCount are caught', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-xcheck-x-'))
  try {
    const file = path.join(dir, 'book.xlsx')
    await writeFile(file, xlsx())
    const { report } = await checkFile(file)
    const codes = new Set(report.issues.map((issue) => issue.code))
    assert.ok(codes.has('X202'))
    assert.ok(codes.has('X203'))
    assert.ok(codes.has('X204'))
    assert.ok(codes.has('X205'))
    const div = report.issues.find((issue) => issue.title.includes('B2'))
    assert.ok(div, 'the cell reference must be named')
    assert.ok(div.evidence.some((line) => line.includes('#DIV/0!')))
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('pptx font, dangling video and empty media are reported', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-xcheck-p-'))
  try {
    const file = path.join(dir, 'deck.pptx')
    await writeFile(file, pptx())
    const { report } = await checkFile(file)
    const codes = new Set(report.issues.map((issue) => issue.code))
    assert.ok(codes.has('X102'))
    assert.ok(codes.has('X103'))
    assert.ok(codes.has('X105'))
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('a pdf without embedded fonts is flagged, and a fake pdf is rejected', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-xcheck-pdf-'))
  try {
    const good = path.join(dir, 'ok.pdf')
    await writeFile(good, PDF_BYTES)
    const first = await checkFile(good)
    assert.ok(first.report.issues.some((issue) => issue.code === 'X302' || issue.code === 'X303'))
    assert.equal(first.report.meta.pages, 1)

    const fake = path.join(dir, 'fake.pdf')
    await writeFile(fake, 'not a pdf at all')
    const second = await checkFile(fake)
    assert.equal(second.report.issues[0].code, 'X301')
    assert.equal(second.report.issues[0].severity, 'critical')
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('a corrupt OOXML archive is refused instead of half-parsed', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-xcheck-bad-'))
  try {
    const file = path.join(dir, 'broken.docx')
    await writeFile(file, Buffer.from('PK\u0003\u0004 this is not a real zip'))
    const { report } = await checkFile(file)
    assert.equal(report.issues[0].severity, 'critical')
    assert.match(report.issues[0].title, /not a readable OOXML package/)
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})

test('tools and commands work end to end on a directory', async () => {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'dsh-xcheck-host-'))
  try {
    await mkdir(path.join(dir, 'out'), { recursive: true })
    await writeFile(path.join(dir, 'out', 'deck.pptx'), pptx())
    await writeFile(path.join(dir, 'out', 'notes.txt'), 'ignored')
    const state = mockCtx()
    const ctx = { ...state, commands: state.commandsApi, tools: state.toolsApi, authorizedPaths: [dir] }
    const dispose = apply(ctx, { locale: 'en' })

    const single = await state.tools.get('export_check').execute({ path: path.join(dir, 'out', 'deck.pptx') }, {})
    assert.match(single, /PowerPoint/)
    assert.match(single, /X103/)

    const batch = await state.commands.get('xcheck').handler({ rawInput: path.join(dir, 'out') })
    assert.equal(batch.kind, 'success')
    assert.match(batch.text, /Checked 1 file/)

    await mkdir(path.join(dir, 'empty'), { recursive: true })
    const none = await state.tools.get('export_check_batch').execute({ dir: path.join(dir, 'empty') }, {})
    assert.match(none, /No .docx/)

    const missing = await state.commands.get('xcheck').handler({ rawInput: path.join(dir, 'ghost.docx') })
    assert.equal(missing.kind, 'error')
    assert.match(missing.text, /does not exist/)

    dispose()
    assert.equal(state.tools.size, 0)
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})
