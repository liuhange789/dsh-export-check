import path from 'node:path'
import { realpath } from 'node:fs/promises'
import { isInside } from './paths.js'

/**
 * Collect the roots the current session is allowed to read, from every
 * context shape the host exposes. The apply-time ctx, the command invocation
 * and the tool exec context are all passed in; unknown fields are ignored.
 */
export function collectAuthorizedRoots(...sources) {
  const roots = new Set()
  const add = (p) => {
    if (typeof p === 'string' && p.trim()) roots.add(path.resolve(p.trim()))
  }
  for (const src of sources) {
    if (!src || typeof src !== 'object') continue
    add(src.agent?.workspace?.path)
    add(src.agent?.cwd)
    add(src.session?.root)
    add(src.session?.workspace?.path)
    add(src.session?.workspace?.dir)
    add(src.workspace?.path)
    for (const key of ['authorizedPaths', 'allowedRoots', 'roots']) {
      const value = src[key]
      if (Array.isArray(value)) value.forEach(add)
    }
  }
  return [...roots]
}

/** Call the host's own permission hook when the runtime exposes one. */
async function hostPermission(src, target) {
  const hook =
    src?.permissions?.check ?? src?.checkPermission ?? src?.session?.authorize ?? src?.authorize
  if (typeof hook !== 'function') return null
  try {
    return Boolean(await hook(target, { mode: 'read' }))
  } catch {
    return false
  }
}

/**
 * Fail-closed read-authorization gate: run before opening any file or
 * directory. A path outside the session's authorized roots is refused even
 * when it exists on disk.
 *
 * @param {string} target path to check
 * @param {object[]} sources ctx / invocation / exec context objects
 * @param {object} [options]
 * @param {string[]} [options.extraRoots] roots the plugin itself is allowed to
 *   touch (e.g. the DSH home for installed-plugin scans)
 * @param {string} [options.deniedMessage]
 */
export async function assertReadAuthorized(target, sources = [], options = {}) {
  let resolved
  try {
    resolved = await realpath(target)
  } catch {
    resolved = path.resolve(target)
  }
  const roots = [...collectAuthorizedRoots(...sources), ...(options.extraRoots ?? [])]

  for (const src of sources) {
    const verdict = await hostPermission(src, resolved)
    if (verdict === false) {
      throw new Error(
        options.deniedMessage ?? 'path is outside the current session authorized directories',
      )
    }
  }

  if (roots.length) {
    const allowed = roots.some((root) => isInside(root, resolved))
    if (!allowed) {
      throw new Error(
        options.deniedMessage ?? 'path is outside the current session authorized directories',
      )
    }
    return resolved
  }

  throw new Error(
    options.deniedMessage ??
      'the session authorized directories are not exposed; refusing to read outside them',
  )
}
