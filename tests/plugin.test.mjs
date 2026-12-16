import assert from 'node:assert/strict'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import test from 'node:test'
import { fileURLToPath } from 'node:url'
import { execFileSync } from 'node:child_process'

import { apply, buildToolDefinitions, name } from '../lib/index.js'

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const ROOT = path.resolve(__dirname, '..')

test('plugin exports name and registers 4 tools on mock DSH context', async () => {
  assert.equal(name, 'dsh-stat-paper-sync')
  const registered = []
  let disposed = 0

  const mockRoot = {
    inject(deps, fn) {
      assert.deepEqual(deps, ['tools'])
      fn({
        tools: {
          register(def) {
            registered.push(def.name)
            return () => { disposed += 1 }
          },
        },
        effect(cb) {
          cb()
        },
      })
      return () => {}
    },
  }

  const cleanup = apply(mockRoot)
  // Wait one microtask for async mountTools
  await new Promise((r) => setTimeout(r, 50))
  assert.deepEqual(registered.sort(), [
    'stat_audit_paper',
    'stat_insert_equation',
    'stat_make_three_line_table',
    'stat_verify_references',
  ])
  cleanup()
  assert.equal(disposed, 4)
})

test('end-to-end tool execution: audit catches errors, table & equation replace placeholders', async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'dsh-stat-paper-sync-'))
  try {
    // Generate sample draft via demo helper (offline mode for fast deterministic CI)
    execFileSync('python', [path.join(ROOT, 'examples', 'run_demo.py'), '--offline'], { cwd: ROOT })

    const tools = await buildToolDefinitions()
    const byName = Object.fromEntries(tools.map((t) => [t.name, t]))

    const draftDocx = path.join(ROOT, 'examples', 'output', 'draft_paper_with_errors.docx')
    const csvPath = path.join(ROOT, 'examples', 'regression_results.csv')
    const outDocx = path.join(tmpDir, 'synced.docx')

    // 1. Audit tool
    const audit = await byName.stat_audit_paper.execute({
      data_paths: [csvPath],
      docx_path: draftDocx,
      tolerance: 0.005,
    })
    assert.equal(audit.status, 'ISSUES_FOUND')
    const cats = new Set(audit.findings.map((f) => f.category))
    assert.ok(cats.has('TABLE_VALUE_MISMATCH'), 'should catch table value mismatch')
    assert.ok(cats.has('SIGN_FLIP'), 'should catch sign flip')
    assert.ok(cats.has('STAR_PVALUE_MISMATCH'), 'should catch p-value vs star mismatch')
    assert.ok(cats.has('PROSE_MISMATCH'), 'should catch prose mismatch')

    // 2. Three-line table tool
    const tbl = await byName.stat_make_three_line_table.execute({
      data_path: csvPath,
      docx_path: draftDocx,
      out_path: outDocx,
      title: '表 1 基准回归结果',
      note: '注：*** p<0.01, ** p<0.05, * p<0.10。',
      placeholder: '{{TABLE_1}}',
    })
    assert.equal(tbl.status, 'OK')
    assert.equal(tbl.placeholder_replaced, true)
    assert.ok(fs.existsSync(outDocx))

    // 3. OMML equation tool
    const eq = await byName.stat_insert_equation.execute({
      latex: 'Y_{it} = \\alpha + \\beta_1 X_{it} + \\frac{1}{n} \\sum_{i=1}^{n} \\varepsilon_{it}',
      docx_path: outDocx,
      out_path: outDocx,
      placeholder: '{{EQ_1}}',
      eq_number: '(1)',
    })
    assert.equal(eq.status, 'OK')
    assert.equal(eq.placeholder_replaced, true)

    // 4. Reference verification tool (offline deterministic test)
    const refs = await byName.stat_verify_references.execute({
      docx_path: draftDocx,
      offline: true,
    })
    assert.equal(refs.summary.total, 4)
    assert.equal(refs.results[0].doi, '10.1111/j.2517-6161.1996.tb02080.x')
    assert.equal(refs.results[1].arxiv_id, '1706.03762')
    assert.match(refs.results[1].version_status, /预印本/)

    // Verify native OMML <m:oMath> exists inside docx XML
    const checkXml = execFileSync(
      'python',
      [
        '-c',
        `import zipfile, sys; z = zipfile.ZipFile(sys.argv[1]); xml = z.read('word/document.xml').decode('utf-8'); assert 'm:oMath' in xml and '{{EQ_1}}' not in xml and '{{TABLE_1}}' not in xml; print('XML_OK')`,
        outDocx,
      ],
      { encoding: 'utf-8' },
    )
    assert.match(checkXml, /XML_OK/)
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
})
