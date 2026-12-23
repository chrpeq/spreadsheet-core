import { readFileSync, readdirSync, statSync } from 'node:fs'
import { dirname, join, relative } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

// The engine must stay embeddable in any host (server, worker, browser, CLI).
// The core entry point therefore imports nothing but its own modules, and no
// module in the package reaches for a UI framework, a server runtime or a
// browser global. Format adapters may import their declared optional peers.
const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const SRC_DIR = join(PACKAGE_ROOT, 'src')
const CORE_DIR = join(SRC_DIR, 'core')

const FORBIDDEN_IMPORTS = [
  'react',
  'react-dom',
  'next',
  'vue',
  'svelte',
  'express',
  'server-only',
  'happy-dom',
  'jsdom',
  '@/',
]

const OPTIONAL_PEERS = ['exceljs', 'jszip']

const FORBIDDEN_GLOBALS = ['window.', 'document.', 'navigator.', 'localStorage', 'sessionStorage', 'fetch(']

type Finding = { file: string; line: number; text: string; rule: string }

function walkTsFiles(dir: string): string[] {
  const out: string[] = []
  for (const entry of readdirSync(dir)) {
    const full = join(dir, entry)
    const st = statSync(full)
    if (st.isDirectory()) {
      out.push(...walkTsFiles(full))
    } else if (entry.endsWith('.ts') || entry.endsWith('.tsx')) {
      out.push(full)
    }
  }
  return out
}

/** Every module specifier on an import/export-from line or in a dynamic import(). */
function importSpecifiers(source: string): Array<{ line: number; text: string; specifier: string }> {
  const out: Array<{ line: number; text: string; specifier: string }> = []
  const re = /(?:\bfrom\s*|\bimport\s*\(\s*|^\s*import\s+)['"]([^'"]+)['"]/gm
  const lineStarts = [0]
  for (let i = 0; i < source.length; i += 1) if (source[i] === '\n') lineStarts.push(i + 1)
  let m: RegExpExecArray | null
  while ((m = re.exec(source)) !== null) {
    let line = 0
    while (line + 1 < lineStarts.length && lineStarts[line + 1] <= m.index) line += 1
    const end = source.indexOf('\n', m.index)
    out.push({
      line: line + 1,
      text: source.slice(lineStarts[line], end === -1 ? undefined : end).trim(),
      specifier: m[1],
    })
  }
  return out
}

describe('the package has no host-application dependencies', () => {
  const files = walkTsFiles(SRC_DIR)
  const coreFiles = walkTsFiles(CORE_DIR)

  it('discovers the source tree', () => {
    expect(coreFiles.length).toBeGreaterThan(0)
    expect(files.length).toBeGreaterThan(coreFiles.length)
  })

  it('contains no forbidden import specifiers', () => {
    const findings: Finding[] = []
    for (const file of files) {
      for (const imp of importSpecifiers(readFileSync(file, 'utf8'))) {
        for (const banned of FORBIDDEN_IMPORTS) {
          if (imp.specifier === banned || imp.specifier.startsWith(banned.endsWith('/') ? banned : `${banned}/`)) {
            findings.push({ file: relative(PACKAGE_ROOT, file), line: imp.line, text: imp.text, rule: banned })
          }
        }
      }
    }
    expect(findings, JSON.stringify(findings, null, 2)).toEqual([])
  })

  it('keeps the core entry free of third-party imports', () => {
    const findings: Finding[] = []
    for (const file of coreFiles) {
      for (const imp of importSpecifiers(readFileSync(file, 'utf8'))) {
        if (!imp.specifier.startsWith('./') && !imp.specifier.startsWith('../')) {
          findings.push({ file: relative(PACKAGE_ROOT, file), line: imp.line, text: imp.text, rule: 'relative-only' })
        }
      }
    }
    expect(findings, JSON.stringify(findings, null, 2)).toEqual([])
  })

  it('lets format adapters import only node built-ins, siblings and declared optional peers', () => {
    const findings: Finding[] = []
    for (const file of files) {
      if (file.startsWith(CORE_DIR)) continue
      for (const imp of importSpecifiers(readFileSync(file, 'utf8'))) {
        const s = imp.specifier
        if (s.startsWith('./') || s.startsWith('../') || s.startsWith('node:')) continue
        if (OPTIONAL_PEERS.includes(s)) continue
        findings.push({
          file: relative(PACKAGE_ROOT, file),
          line: imp.line,
          text: imp.text,
          rule: 'undeclared-dependency',
        })
      }
    }
    expect(findings, JSON.stringify(findings, null, 2)).toEqual([])
  })

  it('contains no browser-globals usage', () => {
    const findings: Finding[] = []
    for (const file of files) {
      const lines = readFileSync(file, 'utf8').split('\n')
      lines.forEach((line, i) => {
        for (const banned of FORBIDDEN_GLOBALS) {
          if (line.includes(banned)) {
            findings.push({ file: relative(PACKAGE_ROOT, file), line: i + 1, text: line.trim(), rule: banned })
          }
        }
      })
    }
    expect(findings, JSON.stringify(findings, null, 2)).toEqual([])
  })

  it('detects a planted violation (control)', () => {
    const planted = "import { useState } from 'react'\nimport x from './ok.js'\nconst m = await import('next/server')\n"
    const specs = importSpecifiers(planted).map((i) => i.specifier)
    expect(specs).toEqual(['react', './ok.js', 'next/server'])
  })
})
