import { blockingCount, counts, sortedIssues } from '../kit/report.js'
import { bullets, code, severityBadge, table, truncate } from '../kit/md.js'

const KIND_LABEL = { docx: 'Word', pptx: 'PowerPoint', xlsx: 'Excel', pdf: 'PDF', ooxml: 'OOXML', unreadable: 'unreadable' }

function verdict(report, t) {
  const blocking = blockingCount(report)
  if (blocking > 0) return t('verdictBlocked', { count: blocking })
  const tally = counts(report)
  if (tally.total === 0) return t('verdictClean')
  return t('verdictAdvisory', { count: tally.total })
}

/** One file: verdict first, then the issues with their evidence. */
export function renderFile(report, t) {
  const tally = counts(report)
  const meta = report.meta
  const lines = [`## ${meta.label}`, '']
  lines.push(`${t('type')}: ${KIND_LABEL[meta.kind] ?? meta.kind} · ${t('size', { kb: Math.max(1, Math.round((meta.bytes ?? 0) / 1024)) })}`)
  lines.push(`${t('verdict')}: ${verdict(report, t)}`)
  if (!report.issues.length) {
    lines.push('', t('noIssues'))
    return lines.join('\n')
  }
  lines.push('')
  lines.push(`${t('tally', tally)}`)
  for (const issue of sortedIssues(report)) {
    lines.push('')
    lines.push(`${severityBadge(issue.severity)} ${issue.code} — ${issue.title}`)
    if (issue.detail) lines.push(issue.detail)
    if (issue.evidence.length) lines.push(bullets(issue.evidence.map((item) => code(truncate(item, 150))), '  -'))
    if (issue.fix?.detail) lines.push(`  ${t('fix')}: ${issue.fix.detail}`)
  }
  return lines.join('\n')
}

/** Batch: one row per file so the worst file is obvious at a glance. */
export function renderBatch(results, t) {
  const lines = [t('batchHead', { count: results.length })]
  if (!results.length) {
    lines.push('', t('batchEmpty'))
    return lines.join('\n')
  }
  const worst = (report) => (blockingCount(report) > 0 ? 'high' : counts(report).total > 0 ? 'medium' : 'none')
  lines.push('')
  lines.push(
    table(
      [t('col.file'), t('col.type'), t('col.result'), t('col.issues')],
      results.map(({ report }) => [
        report.meta.label,
        KIND_LABEL[report.meta.kind] ?? report.meta.kind,
        worst(report) === 'none' ? t('ready') : worst(report) === 'high' ? t('blocked') : t('advisory'),
        report.issues.length ? String(report.issues.length) : '—',
      ]),
    ),
  )
  const problemFiles = results.filter(({ report }) => report.issues.length > 0)
  if (problemFiles.length) {
    lines.push('')
    lines.push(t('batchDetails', { count: problemFiles.length }))
    for (const { report } of problemFiles) {
      lines.push('', renderFile(report, t))
    }
  }
  lines.push('', t('batchHint'))
  return lines.join('\n')
}

/** Empty directory, or a path that is not there. */
export function renderEmpty(path, t) {
  return [t('batchEmpty'), '', code(path), '', t('batchEmptyHint')].join('\n')
}
