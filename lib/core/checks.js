import path from 'node:path'
import { walk } from '../kit/fsx.js'
import { addIssue, createReport } from '../kit/report.js'
import { zipNames, zipText } from '../kit/zip.js'
import {
  SUPPORTED,
  brokenFormulas,
  danglingRelationships,
  declaredFonts,
  inspectPdf,
  labelFor,
  openDocument,
  pageGeometry,
  twipsToMm,
  usedFonts,
} from './ooxml.js'

const ERROR_VALUES = /^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!)$/
const MIN_CONTENT_MM = 15

function push(report, issue) {
  addIssue(report, issue)
}

/** docx: fields, margins, tables and leftovers that change how the file prints. */
function checkDocx(doc, report) {
  const entries = doc.entries
  const documentXml = zipText(entries, 'word/document.xml')
  if (!documentXml) {
    push(report, {
      id: 'X-DOC-001',
      code: 'X001',
      severity: 'critical',
      title: 'word/document.xml is missing',
      detail: 'The archive opens but has no main document part, so Word shows a repair dialog instead of the document.',
      evidence: [`archive entries: ${entries.size}`, `sample: ${[...entries.keys()].slice(0, 6).join(', ')}`],
    })
    return
  }

  for (const rel of danglingRelationships(entries)) {
    push(report, {
      id: `X-DOC-REL-${rel.target}`,
      code: 'X002',
      severity: 'high',
      title: 'A relationship points at a file that is not in the package',
      detail: 'Word renders a blank frame or a red X where the image or chart should be. The target is recorded in the rels part but the part itself never shipped.',
      evidence: [`${rel.rels} → Target="${rel.target}"`, `resolved to ${rel.resolved}, which is absent from the archive`],
      fix: { kind: 'report-only', detail: 'Re-insert the image or chart in the source document and export again.' },
    })
  }

  const fonts = usedFonts(documentXml, 'docx')
  const declared = declaredFonts(entries, 'docx')
  const undeclared = fonts.filter((font) => declared.names.size && !declared.names.has(font.name))
  if (undeclared.length) {
    push(report, {
      id: 'X-DOC-FONT',
      code: 'X003',
      severity: 'medium',
      title: `${undeclared.length} font(s) used in the body but absent from fontTable.xml`,
      detail: 'The body asks for a font the package never declares. Word substitutes silently; WPS and Google Docs substitute differently, so line breaks move between machines.',
      evidence: undeclared.slice(0, 6).map((font) => `${font.name} — ${font.count} run(s)`),
      fix: { kind: 'report-only', detail: 'Apply the font through a style, or embed it in File → Options → Save.' },
    })
  }

  const settings = zipText(entries, 'word/settings.xml') ?? ''
  const hasToc = /TOC\s+\\o/.test(documentXml)
  const updatesFields = /<w:updateFields\b[^>]*w:val="(true|1)"/.test(settings)
  if (hasToc && !updatesFields) {
    push(report, {
      id: 'X-DOC-TOC',
      code: 'X004',
      severity: 'medium',
      title: 'The table of contents is cached and Word will not refresh it on open',
      detail: 'w:updateFields is off, so the TOC keeps the page numbers from the machine it was exported on. Opening in WPS or printing to PDF shows those stale numbers.',
      evidence: ['document.xml contains a TOC field', 'settings.xml has no <w:updateFields w:val="true"/>'],
      fix: { kind: 'report-only', detail: 'In Word: Ctrl+A then F9, or enable Update fields before printing.' },
    })
  }

  for (const section of pageGeometry(documentXml)) {
    if (!section.width || section.left === null || section.right === null) continue
    const contentWidth = section.width - section.left - section.right
    const contentMm = twipsToMm(contentWidth)
    if (contentWidth <= 0) {
      push(report, {
        id: 'X-DOC-MARGIN-NEG',
        code: 'X005',
        severity: 'critical',
        title: 'Margins are wider than the page',
        detail: 'Left plus right margin exceeds the page width, so the text area is negative. Printers clip the body or refuse the job.',
        evidence: [`page ${twipsToMm(section.width)} mm wide`, `left ${twipsToMm(section.left)} mm + right ${twipsToMm(section.right)} mm`, `content ${contentMm} mm`],
        fix: { kind: 'report-only', detail: 'Reduce the margins to at least fit one character per line.' },
      })
    } else if (contentWidth < 720) {
      push(report, {
        id: 'X-DOC-MARGIN-TIGHT',
        code: 'X006',
        severity: 'high',
        title: 'Text area is narrower than half an inch',
        detail: 'Content width under 12.7 mm forces one or two characters per line; tables and images overflow into the margin on print.',
        evidence: [`content width ${contentMm} mm (${contentWidth} twips)`],
        fix: { kind: 'report-only', detail: 'Set at least 15 mm of usable width.' },
      })
    }
    if (section.top !== null && section.bottom !== null && section.height && section.top + section.bottom >= section.height) {
      push(report, {
        id: 'X-DOC-MARGIN-V',
        code: 'X007',
        severity: 'high',
        title: 'Top and bottom margins leave no room for the body',
        detail: 'The vertical margins consume the whole page height, so only the header and footer print.',
        evidence: [`page height ${twipsToMm(section.height)} mm`, `top ${twipsToMm(section.top)} mm + bottom ${twipsToMm(section.bottom)} mm`],
      })
    }
  }

  const tables = documentXml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) ?? []
  const longNoSplit = tables.filter((table) => {
    const rows = (table.match(/<w:tr\b/g) ?? []).length
    return rows > 25 && !table.includes('w:cantSplit')
  })
  if (longNoSplit.length) {
    push(report, {
      id: 'X-DOC-TABLE-SPLIT',
      code: 'X008',
      severity: 'low',
      title: `${longNoSplit.length} long table(s) may break a row across pages`,
      detail: 'Rows longer than a page without cantSplit get sliced in the middle, which reads as a layout bug in review.',
      evidence: longNoSplit.slice(0, 4).map((table) => `${(table.match(/<w:tr\b/g) ?? []).length} rows, no w:cantSplit`),
      fix: { kind: 'report-only', detail: 'Tick "Allow row to break across pages" off, or repeat the header row.' },
    })
  }

  const tracked = /<w:(ins|del)\b/.test(documentXml)
  if (tracked) {
    push(report, {
      id: 'X-DOC-TRACKED',
      code: 'X009',
      severity: 'medium',
      title: 'Tracked changes are still in the file',
      detail: 'Recipients see insertions and deletions as markup, and some viewers show both versions of the text.',
      evidence: ['document.xml contains w:ins or w:del'],
      fix: { kind: 'report-only', detail: 'Accept or reject all changes before sending.' },
    })
  }

  const comments = zipText(entries, 'word/comments.xml')
  if (comments && /<w:comment\b/.test(comments)) {
    push(report, {
      id: 'X-DOC-COMMENTS',
      code: 'X010',
      severity: 'low',
      title: 'Review comments are still attached',
      detail: 'Comments print in some configurations and always travel with the file.',
      evidence: [`word/comments.xml holds ${(comments.match(/<w:comment\b/g) ?? []).length} comment(s)`],
      fix: { kind: 'report-only', detail: 'Delete comments before an external send.' },
    })
  }

  const empty = zipNames(entries, (name) => /^word\/media\//.test(name)).filter((name) => (entries.get(name)?.length ?? 0) === 0)
  if (empty.length) {
    push(report, {
      id: 'X-DOC-EMPTY-MEDIA',
      code: 'X011',
      severity: 'high',
      title: `${empty.length} embedded media file(s) are zero bytes`,
      detail: 'The part exists but carries no data, so the image or video frame renders blank after export.',
      evidence: empty.slice(0, 5),
    })
  }
}

/** pptx: fonts that will substitute, dangling media, and slide size sanity. */
function checkPptx(doc, report) {
  const entries = doc.entries
  const slideNames = zipNames(entries, (name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
  if (!slideNames.length) {
    push(report, {
      id: 'X-PPT-001',
      code: 'X101',
      severity: 'critical',
      title: 'No slide parts in the package',
      detail: 'PowerPoint reports the file as damaged because there is nothing to present.',
      evidence: [`archive entries: ${entries.size}`],
    })
    return
  }

  for (const rel of danglingRelationships(entries)) {
    push(report, {
      id: `X-PPT-REL-${rel.target}`,
      code: 'X102',
      severity: 'high',
      title: 'A slide references media that is not in the package',
      detail: 'The picture or video shows as a placeholder with a red X on the slide and in any PDF export.',
      evidence: [`${rel.rels} → Target="${rel.target}"`, `resolved ${rel.resolved} is absent`],
    })
  }

  const allXml = slideNames.map((name) => zipText(entries, name) ?? '').join('\n')
  const fonts = usedFonts(allXml, 'pptx')
  const declared = declaredFonts(entries, 'pptx')
  const notEmbedded = fonts.filter((font) => !declared.names.has(font.name))
  if (notEmbedded.length) {
    push(report, {
      id: 'X-PPT-FONT',
      code: 'X103',
      severity: 'medium',
      title: `${notEmbedded.length} font(s) used but not embedded in the deck`,
      detail: 'PowerPoint and WPS substitute their own font when the target machine lacks it, which reflows line breaks and moves text outside the box.',
      evidence: notEmbedded.slice(0, 8).map((font) => `${font.name} — ${font.count} run(s)`),
      fix: { kind: 'report-only', detail: 'File → Options → Save → Embed fonts, or switch to a font the audience has.' },
    })
  }

  const presentation = zipText(entries, 'ppt/presentation.xml') ?? ''
  const size = /<p:sldSz\b[^>]*?cx="(\d+)"[^>]*?cy="(\d+)"/.exec(presentation)
  if (size) {
    const width = Math.round(Number(size[1]) / 36000)
    const height = Math.round(Number(size[2]) / 36000)
    if (Math.abs(width - 254) > 3 || Math.abs(height - 190) > 3) {
      push(report, {
        id: 'X-PPT-SIZE',
        code: 'X104',
        severity: 'low',
        title: `Slide size is ${width}×${height} mm, not 16:9 default`,
        detail: 'A custom slide size letterboxes on projectors and shifts every shape when someone applies a different theme.',
        evidence: [`presentation.xml sldSz ${size[1]}×${size[2]} EMU`],
      })
    }
  }

  const broken = zipNames(entries, (name) => /^ppt\/media\//.test(name)).filter((name) => (entries.get(name)?.length ?? 0) === 0)
  if (broken.length) {
    push(report, {
      id: 'X-PPT-EMPTY-MEDIA',
      code: 'X105',
      severity: 'high',
      title: `${broken.length} media part(s) are zero bytes`,
      detail: 'The link is intact but the payload is gone, which is what a failed "compress media" pass leaves behind.',
      evidence: broken.slice(0, 5),
    })
  }
}

/** xlsx: cached error values, external links and recalculation state. */
function checkXlsx(doc, report) {
  const entries = doc.entries
  const sheetNames = zipNames(entries, (name) => /^xl\/worksheets\/sheet\d+\.xml$/.test(name))
  if (!sheetNames.length) {
    push(report, {
      id: 'X-XLS-001',
      code: 'X201',
      severity: 'critical',
      title: 'No worksheet parts in the package',
      detail: 'Excel opens a repair dialog because the workbook declares sheets it does not ship.',
      evidence: [`archive entries: ${entries.size}`],
    })
    return
  }

  let formulaCount = 0
  for (const name of sheetNames) {
    const xml = zipText(entries, name) ?? ''
    formulaCount += (xml.match(/<f\b/g) ?? []).length
    for (const cell of brokenFormulas(xml)) {
      push(report, {
        id: `X-XLS-ERR-${name}-${cell.ref}`,
        code: 'X202',
        severity: 'high',
        title: `${cell.ref} shows ${cell.error}`,
        detail: 'The cell stores an error as its cached value, so the recipient sees the error even if their Excel could compute it.',
        evidence: [`${name} ${cell.ref} = ${cell.error}`, `formula: =${cell.formula}`],
        fix: { kind: 'report-only', detail: 'Fix the formula or replace it with a value before sending.' },
      })
    }
  }

  const externalLinks = zipNames(entries, (name) => /^xl\/externalLinks\//.test(name))
  if (externalLinks.length) {
    push(report, {
      id: 'X-XLS-EXTERNAL',
      code: 'X203',
      severity: 'medium',
      title: 'The workbook links to another file',
      detail: 'External references break as soon as the workbook leaves this machine: values keep their last cache and Excel asks to update links.',
      evidence: externalLinks.slice(0, 5),
      fix: { kind: 'report-only', detail: 'Data → Edit Links → Break Links, or paste values.' },
    })
  }

  const workbook = zipText(entries, 'xl/workbook.xml') ?? ''
  const recalcOnLoad = /<calcPr\b[^>]*fullCalcOnLoad="(1|true)"/.test(workbook)
  if (formulaCount && !recalcOnLoad) {
    push(report, {
      id: 'X-XLS-CALC',
      code: 'X204',
      severity: 'low',
      title: 'Formulas will show cached numbers until someone edits a cell',
      detail: 'fullCalcOnLoad is off. If the cached value is stale, the number in the PDF differs from what Excel computes after a click.',
      evidence: [`${formulaCount} formula cell(s) across ${sheetNames.length} sheet(s)`, 'workbook.xml has no calcPr fullCalcOnLoad="1"'],
    })
  }

  const shared = zipText(entries, 'xl/sharedStrings.xml') ?? ''
  const declaredCount = /<sst\b[^>]*uniqueCount="(\d+)"/.exec(shared)?.[1]
  const actualCount = (shared.match(/<si>/g) ?? []).length
  if (declaredCount && actualCount && Number(declaredCount) !== actualCount) {
    push(report, {
      id: 'X-XLS-SST',
      code: 'X205',
      severity: 'medium',
      title: 'sharedStrings count does not match its declared uniqueCount',
      detail: 'A stale uniqueCount means the string table was edited after export; cells can resolve to the wrong text.',
      evidence: [`declared uniqueCount=${declaredCount}`, `actual <si> entries=${actualCount}`],
    })
  }
}

/** pdf: embedded fonts, encryption, pages. */
function checkPdf(doc, report) {
  const info = inspectPdf(doc.buffer)
  if (!info.header.startsWith('%PDF-')) {
    push(report, {
      id: 'X-PDF-001',
      code: 'X301',
      severity: 'critical',
      title: 'The file does not start with a %PDF header',
      detail: 'Whatever the extension says, this is not a PDF; readers refuse it and mail filters may quarantine it.',
      evidence: [`first bytes: ${JSON.stringify(info.header.slice(0, 12))}`],
    })
    return
  }
  if (info.fonts > 0 && info.embeddedFonts === 0) {
    push(report, {
      id: 'X-PDF-FONT',
      code: 'X302',
      severity: 'high',
      title: 'No font is embedded in the PDF',
      detail: 'Every reader must substitute a local font, which is how the same PDF looks different on Windows, macOS and a phone.',
      evidence: [`/Font objects: ${info.fonts}`, '/FontFile streams: 0'],
      fix: { kind: 'report-only', detail: 'Export again with "embed fonts" enabled.' },
    })
  } else if (info.embeddedFonts > 0 && info.embeddedFonts < info.fonts) {
    push(report, {
      id: 'X-PDF-FONT-PARTIAL',
      code: 'X303',
      severity: 'medium',
      title: 'Only some fonts are embedded',
      detail: 'The unembedded faces fall back to a local substitute, so only part of the document reflows on another machine.',
      evidence: [`/Font objects: ${info.fonts}`, `/FontFile streams: ${info.embeddedFonts}`],
    })
  }
  if (info.encrypted) {
    push(report, {
      id: 'X-PDF-ENC',
      code: 'X304',
      severity: 'medium',
      title: 'The PDF is encrypted',
      detail: 'Text extraction, search and accessibility tools fail on encrypted PDFs, and some recipients cannot open them at all.',
      evidence: ['/Encrypt dictionary present'],
    })
  }
  if (info.pages === 0) {
    push(report, {
      id: 'X-PDF-PAGES',
      code: 'X305',
      severity: 'high',
      title: 'No /Type /Page objects found',
      detail: 'A PDF with no pages is either truncated or built in a form that most readers show as blank.',
      evidence: [`file size ${doc.bytes} bytes`],
    })
  }
  report.meta.pages = info.pages
}

/** One file end to end. */
export async function checkFile(file, options = {}) {
  const doc = await openDocument(file)
  const report = createReport('dsh-export-check', {
    file: file,
    label: labelFor(file, options.root),
    kind: doc.kind,
    bytes: doc.bytes ?? 0,
  })
  if (doc.kind === 'unreadable') {
    push(report, {
      id: 'X000',
      code: 'X000',
      severity: 'critical',
      title: 'The file could not be read',
      detail: doc.error ?? 'unknown read error',
      evidence: [file],
    })
    return { doc, report }
  }
  if (doc.kind === 'pdf') {
    checkPdf(doc, report)
    return { doc, report }
  }
  if (!doc.valid) {
    push(report, {
      id: 'X-XML-001',
      code: 'X001',
      severity: 'critical',
      title: 'The archive is not a readable OOXML package',
      detail: 'The file is a ZIP in name only: the central directory cannot be parsed, which is what a half-written export leaves behind.',
      evidence: [`${doc.bytes} bytes`, `first bytes ${JSON.stringify(doc.buffer.subarray(0, 4).toString('latin1'))}`],
      fix: { kind: 'report-only', detail: 'Export again; do not repair by renaming the extension.' },
    })
    return { doc, report }
  }
  if (doc.kind === 'docx') checkDocx(doc, report)
  else if (doc.kind === 'pptx') checkPptx(doc, report)
  else if (doc.kind === 'xlsx') checkXlsx(doc, report)
  else {
    push(report, {
      id: 'X-EXT-001',
      code: 'X001',
      severity: 'low',
      title: 'Unsupported container type',
      detail: 'The archive opens but the extension does not name a document type this checker understands.',
      evidence: [path.extname(file)],
    })
  }
  return { doc, report }
}

/** Every supported file under a directory, two levels deep. */
export async function collectFiles(root, options = {}) {
  const entries = await walk(root, { maxDepth: options.maxDepth ?? 2, maxFileBytes: 64 * 1024 * 1024 })
  return entries
    .filter((entry) => !entry.dir && SUPPORTED.includes(path.extname(entry.name).toLowerCase()))
    .map((entry) => entry.path)
    .sort()
}
