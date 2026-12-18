import path from 'node:path'
import { createI18n } from './kit/i18n.js'
import { assertReadAuthorized } from './kit/authorization.js'
import { statSafe } from './kit/fsx.js'
import { createLogger, registerCommand, registerTool } from './kit/host.js'
import { checkFile, collectFiles } from './core/checks.js'
import { renderBatch, renderEmpty, renderFile } from './core/render.js'
import { en, zh } from './i18n.js'

export const name = 'dsh-export-check'
export const inject = ['tools', 'commands']

const DEFAULT_CONFIG = {
  locale: 'auto',
  maxFiles: 40,
  includeAdvisory: true,
}

export function apply(ctx, config = {}) {
  const settings = { ...DEFAULT_CONFIG, ...config }
  const t = createI18n({ en, zh }, { locale: settings.locale }).t
  const log = createLogger(ctx, name)
  const disposers = []

  const check = async (target, ...sources) => {
    const raw = String(target ?? '').trim()
    if (!raw) throw new Error(t('usage'))
    const resolved = await assertReadAuthorized(path.resolve(raw), sources, {
      deniedMessage: t('unauthorized'),
    })
    const info = await statSafe(resolved)
    if (!info) throw new Error(t('notFound', { path: resolved }))
    if (info.isFile()) {
      const { report } = await checkFile(resolved)
      log.info(`checked ${path.basename(resolved)}: ${report.issues.length} issues`)
      return renderFile(report, t)
    }
    const files = await collectFiles(resolved)
    if (!files.length) return renderEmpty(resolved, t)
    if (files.length > settings.maxFiles) throw new Error(t('tooMany', { count: files.length }))
    const results = []
    for (const file of files) results.push(await checkFile(file, { root: resolved }))
    log.info(`checked ${results.length} files under ${resolved}`)
    return renderBatch(results, t)
  }

  disposers.push(
    registerCommand(ctx, {
      name: 'xcheck',
      description: 'Pre-send check for .docx/.pptx/.xlsx/.pdf: missing fonts, stale fields, dangling media, margins, broken formulas. Reports only.',
      input: '<file|dir>',
      handler: async (raw, invocation) => {
        if (!raw) return t('usage')
        return check(raw, ctx, invocation)
      },
    }),
  )

  disposers.push(
    registerTool(ctx, {
      name: 'export_check',
      description:
        'Check one .docx, .pptx, .xlsx or .pdf before sending it: fonts used but not declared or embedded, cached table of contents that will not refresh, relationships pointing at parts that are gone, margins that leave no text area, long tables that split mid-row, tracked changes and comments left in, Excel cells holding #REF! and external links, PDFs with no embedded font. Deterministic and offline; never edits the file. Use when the user is about to send or print an office document and wants to know what will look wrong on the other machine.',
      parameters: {
        type: 'object',
        additionalProperties: false,
        properties: {
          path: { type: 'string', description: 'File path, absolute or relative to the workspace' },
        },
        required: ['path'],
      },
      async execute(args, exec) {
        return check(args.path, ctx, exec)
      },
    }),
  )

  disposers.push(
    registerTool(ctx, {
      name: 'export_check_batch',
      description:
        'Run the same pre-send document check over a whole folder (two levels deep) and return one table: which files are ready, which are advisory and which will look wrong, with detail only for the files that have findings. Use for a release folder or an attachments directory.',
      parameters: {
        type: 'object',
        additionalProperties: false,
        properties: {
          dir: { type: 'string', description: 'Directory to scan for .docx/.pptx/.xlsx/.pdf' },
          maxFiles: { type: 'number', description: 'Refuse to run above this many files, default 40' },
        },
        required: ['dir'],
      },
      async execute(args, exec) {
        const previous = settings.maxFiles
        if (typeof args.maxFiles === 'number' && args.maxFiles > 0) settings.maxFiles = args.maxFiles
        try {
          return await check(args.dir, ctx, exec)
        } finally {
          settings.maxFiles = previous
        }
      },
    }),
  )

  return () => {
    for (const dispose of disposers) {
      try {
        dispose?.()
      } catch {
        // Disposal is best effort.
      }
    }
  }
}
