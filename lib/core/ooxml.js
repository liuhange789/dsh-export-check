import path from 'node:path'
import { readBinary } from '../kit/profile.js'
import { readZip, zipNames, zipText } from '../kit/zip.js'

export const OOXML_EXTENSIONS = ['.docx', '.pptx', '.xlsx']
export const PDF_EXTENSIONS = ['.pdf']
export const SUPPORTED = [...OOXML_EXTENSIONS, ...PDF_EXTENSIONS]

/** Twips to millimetres (1440 twips = 1 inch = 25.4 mm). */
export function twipsToMm(twips) {
  return Math.round((Number(twips) || 0) * 0.0176389)
}

export function emuToMm(emu) {
  return Math.round((Number(emu) || 0) / 36000)
}

/** Load a document: OOXML archives are unzipped, PDFs stay raw bytes. */
export async function openDocument(file) {
  const ext = path.extname(file).toLowerCase()
  const buffer = await readBinary(file)
  if (!buffer) return { file, ext, kind: 'unreadable', buffer: null, entries: null, error: 'file could not be read' }
  if (ext === '.pdf' || buffer.subarray(0, 5).toString('latin1') === '%PDF-') {
    return { file, ext: '.pdf', kind: 'pdf', buffer, entries: null, bytes: buffer.length }
  }
  const entries = readZip(buffer)
  const kind = ext === '.pptx' ? 'pptx' : ext === '.xlsx' ? 'xlsx' : ext === '.docx' ? 'docx' : 'ooxml'
  return { file, ext, kind, buffer, entries, bytes: buffer.length, valid: entries.size > 0 }
}

/**
 * Relationship targets that point inside the package but do not exist.
 * Catches the classic "picture went blank after a copy" case.
 */
export function danglingRelationships(entries) {
  const dangling = []
  for (const name of zipNames(entries, (entry) => entry.endsWith('.rels'))) {
    const xml = zipText(entries, name) ?? ''
    const baseDir = name.includes('_rels/') ? path.posix.dirname(name.slice(0, name.lastIndexOf('_rels/'))) : ''
    const re = /<Relationship\b[^>]*>/g
    let match = re.exec(xml)
    while (match) {
      const tag = match[0]
      const target = /\bTarget="([^"]+)"/.exec(tag)?.[1]
      const mode = /\bTargetMode="([^"]+)"/.exec(tag)?.[1]
      if (target && mode !== 'External' && !target.startsWith('http') && !target.startsWith('#')) {
        const resolved = target.startsWith('/')
          ? target.slice(1)
          : path.posix.normalize(path.posix.join(baseDir === '.' ? '' : baseDir, target))
        if (!entries.has(resolved)) dangling.push({ rels: name, target, resolved })
      }
      match = re.exec(xml)
    }
  }
  return dangling
}

/** Distinct `<w:rFonts>` / `<a:latin>` font names in a part, with counts. */
export function usedFonts(xml, kind) {
  const counts = new Map()
  const patterns =
    kind === 'pptx'
      ? [/<a:latin\b[^>]*typeface="([^"]+)"/g, /<a:ea\b[^>]*typeface="([^"]+)"/g]
      : [/<w:rFonts\b[^>]*?w:ascii="([^"]+)"/g, /<w:rFonts\b[^>]*?w:eastAsia="([^"]+)"/g, /<w:rFonts\b[^>]*?w:hAnsi="([^"]+)"/g]
  for (const re of patterns) {
    let match = re.exec(xml)
    while (match) {
      const name = match[1]
      if (name) counts.set(name, (counts.get(name) ?? 0) + 1)
      match = re.exec(xml)
    }
  }
  return [...counts.entries()].sort((a, b) => b[1] - a[1]).map(([name, count]) => ({ name, count }))
}

/** Fonts declared inside the package, so we can tell used-but-undeclared apart. */
export function declaredFonts(entries, kind) {
  const names = new Set()
  if (kind === 'pptx') {
    const xml = zipText(entries, 'ppt/presentation.xml') ?? ''
    const re = /<p:embeddedFont\b[\s\S]*?<\/p:embeddedFont>/g
    let match = re.exec(xml)
    while (match) {
      const name = /typeface="([^"]+)"/.exec(match[0])?.[1]
      if (name) names.add(name)
      match = re.exec(xml)
    }
    return { names, embedded: names.size > 0 }
  }
  const xml = zipText(entries, 'word/fontTable.xml') ?? ''
  const re = /<w:font\b[^>]*w:name="([^"]+)"/g
  let match = re.exec(xml)
  while (match) {
    names.add(match[1])
    match = re.exec(xml)
  }
  return { names, embedded: false }
}

/** Page geometry and margins, in twips, from a wordprocessing section. */
export function pageGeometry(xml) {
  const sect = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/g
  const sections = []
  let match = sect.exec(xml)
  while (match) {
    const block = match[0]
    const size = /<w:pgSz\b[^>]*?w:w="(\d+)"[^>]*?w:h="(\d+)"/.exec(block)
    const mar = /<w:pgMar\b[^>]*>/.exec(block)?.[0] ?? ''
    const pick = (name) => {
      const value = new RegExp(`w:${name}="(-?\\d+)"`).exec(mar)
      return value ? Number(value[1]) : null
    }
    sections.push({
      width: size ? Number(size[1]) : null,
      height: size ? Number(size[2]) : null,
      top: pick('top'),
      right: pick('right'),
      bottom: pick('bottom'),
      left: pick('left'),
    })
    match = sect.exec(xml)
  }
  return sections
}

/** Cell references whose cached value is an Excel error, with the formula. */
export function brokenFormulas(sheetXml) {
  const broken = []
  const rowRe = /<row\b[^>]*r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g
  let row = rowRe.exec(sheetXml)
  while (row) {
    const rowNumber = row[1]
    const cellRe = /<c\b([^>]*)>([\s\S]*?)<\/c>/g
    let cell = cellRe.exec(row[2])
    while (cell) {
      const attrs = cell[1]
      const body = cell[2]
      const ref = /\br="([A-Z]+\d+)"/.exec(attrs)?.[1] ?? `row ${rowNumber}`
      const formula = /<f\b[^>]*>([\s\S]*?)<\/f>/.exec(body)?.[1]
      const value = /<v>([\s\S]*?)<\/v>/.exec(body)?.[1]
      if (formula && value && /^#(REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!)$/.test(value.trim())) {
        broken.push({ ref, formula: formula.slice(0, 120), error: value.trim() })
      }
      cell = cellRe.exec(row[2])
    }
    row = rowRe.exec(sheetXml)
  }
  return broken
}

/** PDF: page count and whether fonts are embedded at all. */
export function inspectPdf(buffer) {
  const text = buffer.toString('latin1')
  const pageMatches = text.match(/\/Type\s*\/Page[^s]/g) ?? []
  const fontMatches = text.match(/\/Type\s*\/Font/g) ?? []
  const embedded = text.match(/\/FontFile[23]?/g) ?? []
  return {
    header: text.slice(0, 8),
    pages: pageMatches.length,
    fonts: fontMatches.length,
    embeddedFonts: embedded.length,
    encrypted: /\/Encrypt\b/.test(text),
    linearized: /\/Linearized\b/.test(text),
  }
}

/** Relative label for a report: keeps the file name, drops the user's drives. */
export function labelFor(file, root) {
  if (!root) return path.basename(file)
  const rel = path.relative(root, file)
  return rel.startsWith('..') ? path.basename(file) : rel.replace(/\\/g, '/')
}
