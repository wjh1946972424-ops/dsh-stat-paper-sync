import { execFile } from 'node:child_process'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const __dirname = path.dirname(fileURLToPath(import.meta.url))
const ENGINE_SCRIPT = path.resolve(__dirname, '..', 'python', 'stat_paper_sync.py')

export const name = 'dsh-stat-paper-sync'

/**
 * Resolve Python binary: explicit env > system python/python3 > DSH runtime python.
 */
export function resolvePythonBinary() {
  if (process.env.DSH_STAT_PYTHON && fs.existsSync(process.env.DSH_STAT_PYTHON)) {
    return process.env.DSH_STAT_PYTHON
  }
  const dshRuntimePy = path.join(
    process.env.DSH_HOME || path.join(os.homedir(), '.dsh'),
    'dsh-runtimes',
    'dsh-primary-runtime',
    'dependencies',
    'python',
    process.platform === 'win32' ? 'python.exe' : 'bin/python3',
  )
  if (process.platform === 'win32') return 'python'
  if (fs.existsSync(dshRuntimePy)) return dshRuntimePy
  return 'python3'
}

/**
 * Invoke the bundled Python engine and parse its JSON stdout.
 */
export function runPythonEngine(args, { cwd, signal, timeoutMs = 60000 } = {}) {
  const pythonBin = resolvePythonBinary()
  return new Promise((resolve, reject) => {
    execFile(
      pythonBin,
      [ENGINE_SCRIPT, ...args],
      {
        cwd: cwd || process.cwd(),
        timeout: timeoutMs,
        maxBuffer: 10 * 1024 * 1024,
        signal,
        env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
      },
      (err, stdout, stderr) => {
        if (err) {
          const detail = (stderr || stdout || err.message || '').trim()
          reject(new Error(`stat_paper_sync failed: ${detail}`))
          return
        }
        try {
          resolve(JSON.parse(stdout))
        } catch {
          reject(new Error(`Invalid JSON from stat_paper_sync: ${stdout.slice(0, 300)}`))
        }
      },
    )
  })
}

async function wrapTool(spec) {
  try {
    const mod = await import('@deepseek-ai/dsh-tools')
    if (typeof mod.defineTool === 'function') return mod.defineTool(spec)
  } catch {
    // Fallback for standalone tests outside the DSH host runtime
  }
  return spec
}

export async function buildToolDefinitions() {
  const auditTool = await wrapTool({
    name: 'stat_audit_paper',
    description:
      'Audit numeric consistency between empirical result files (CSV/XLSX/JSON) and a Word (.docx) manuscript. Detects table value drift, sign flips, p-value vs significance star (* / ** / ***) mismatches, and stale numbers in prose.',
    parameters: {
      data_paths: {
        type: 'array',
        items: { type: 'string' },
        required: true,
        description: 'Paths to one or more empirical result files (.csv, .xlsx, .json).',
      },
      docx_path: {
        type: 'string',
        required: true,
        description: 'Path to the Word (.docx) manuscript to audit.',
      },
      tolerance: {
        type: 'number',
        description: 'Numeric rounding tolerance (default 0.005).',
      },
      report_out: {
        type: 'string',
        description: 'Optional output path for the Markdown audit report.',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: true,
      },
      render: (_args, value) => [{ type: 'text', text: value.report_markdown || JSON.stringify(value) }],
    },
    isConcurrencySafe: () => true,
    async execute(args, exec) {
      const cli = ['audit', '--data', ...args.data_paths, '--docx', args.docx_path]
      if (args.tolerance !== undefined) cli.push('--tolerance', String(args.tolerance))
      if (args.report_out) cli.push('--report-out', args.report_out)
      return runPythonEngine(cli, { signal: exec?.signal })
    },
  })

  const tableTool = await wrapTool({
    name: 'stat_make_three_line_table',
    description:
      'Generate a publication-grade academic three-line table (1.5pt top/bottom rules, 0.75pt header rule, no vertical lines) from a CSV/XLSX result file and insert it into a Word (.docx) manuscript (optionally replacing a placeholder such as {{TABLE_1}} in-place).',
    parameters: {
      data_path: {
        type: 'string',
        required: true,
        description: 'Path to the source CSV/XLSX table.',
      },
      out_path: {
        type: 'string',
        required: true,
        description: 'Output Word (.docx) file path.',
      },
      docx_path: {
        type: 'string',
        description: 'Optional existing Word (.docx) manuscript to update.',
      },
      title: {
        type: 'string',
        description: 'Academic table caption/title.',
      },
      note: {
        type: 'string',
        description: 'Table footnote (e.g., significance star legend).',
      },
      decimals: {
        type: 'number',
        description: 'Decimal places for numeric formatting (default 3).',
      },
      placeholder: {
        type: 'string',
        description: 'Placeholder text in docx_path to replace in-place, e.g. {{TABLE_1}}.',
      },
      p_col: {
        type: 'string',
        description: 'Optional p-value column header for automatic significance stars.',
      },
      star_col: {
        type: 'string',
        description: 'Optional coefficient column header to append automatic stars.',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: true,
      },
      render: (_args, value) => [
        {
          type: 'text',
          text: `Generated three-line table (${value.rows}x${value.cols}) -> ${value.out_path} (placeholder replaced: ${value.placeholder_replaced})`,
        },
      ],
    },
    isConcurrencySafe: () => false,
    async execute(args, exec) {
      const cli = ['table', '--data', args.data_path, '--out', args.out_path]
      if (args.docx_path) cli.push('--docx', args.docx_path)
      if (args.title) cli.push('--title', args.title)
      if (args.note) cli.push('--note', args.note)
      if (args.decimals !== undefined) cli.push('--decimals', String(args.decimals))
      if (args.placeholder) cli.push('--placeholder', args.placeholder)
      if (args.p_col) cli.push('--p-col', args.p_col)
      if (args.star_col) cli.push('--star-col', args.star_col)
      return runPythonEngine(cli, { signal: exec?.signal })
    },
  })

  const eqTool = await wrapTool({
    name: 'stat_insert_equation',
    description:
      'Convert a LaTeX math formula into a native editable Microsoft Word OMML equation and insert it into a Word (.docx) document, with optional right-aligned equation numbering and in-place placeholder replacement.',
    parameters: {
      latex: {
        type: 'string',
        required: true,
        description: 'LaTeX math expression (e.g., Y_{it} = \\alpha + \\beta_1 X_{it} + \\varepsilon_{it}).',
      },
      out_path: {
        type: 'string',
        required: true,
        description: 'Output Word (.docx) file path.',
      },
      docx_path: {
        type: 'string',
        description: 'Optional existing Word (.docx) manuscript.',
      },
      placeholder: {
        type: 'string',
        description: 'Placeholder text to replace in-place, e.g. {{EQ_1}}.',
      },
      eq_number: {
        type: 'string',
        description: 'Optional right-aligned equation number, e.g. (1).',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: true,
      },
      render: (_args, value) => [
        {
          type: 'text',
          text: `Inserted native OMML equation ${value.eq_number || ''} -> ${value.out_path}`,
        },
      ],
    },
    isConcurrencySafe: () => false,
    async execute(args, exec) {
      const cli = ['equation', '--latex', args.latex, '--out', args.out_path]
      if (args.docx_path) cli.push('--docx', args.docx_path)
      if (args.placeholder) cli.push('--placeholder', args.placeholder)
      if (args.eq_number) cli.push('--number', args.eq_number)
      return runPythonEngine(cli, { signal: exec?.signal })
    },
  })

  const refsTool = await wrapTool({
    name: 'stat_verify_references',
    description:
      'Verify cited references in a Word (.docx) manuscript or reference list via Crossref and OpenAlex. Detects fabricated/mismatched references, distinguishes formal published versions vs Online First vs arXiv/preprints (and checks if a formal version exists), flags retracted papers, and reports objective venue quality signals (citations, 2-year mean citedness, h-index).',
    parameters: {
      docx_path: {
        type: 'string',
        description: 'Optional Word (.docx) manuscript with a References / 参考文献 section.',
      },
      text_path: {
        type: 'string',
        description: 'Optional plain text file with one reference per line.',
      },
      references: {
        type: 'array',
        items: { type: 'string' },
        description: 'Optional inline list of reference strings to verify.',
      },
      max_refs: {
        type: 'number',
        description: 'Maximum number of references to check (default 30).',
      },
      offline: {
        type: 'boolean',
        description: 'Parse locally without network queries (default false).',
      },
      report_out: {
        type: 'string',
        description: 'Optional output path for the Markdown reference audit report.',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: true,
      },
      render: (_args, value) => [{ type: 'text', text: value.report_markdown || JSON.stringify(value) }],
    },
    isConcurrencySafe: () => true,
    async execute(args, exec) {
      const cli = ['refs']
      if (args.docx_path) cli.push('--docx', args.docx_path)
      if (args.text_path) cli.push('--text', args.text_path)
      if (Array.isArray(args.references)) {
        for (const r of args.references) cli.push('--ref', r)
      }
      if (args.max_refs !== undefined) cli.push('--max-refs', String(args.max_refs))
      if (args.offline) cli.push('--offline')
      if (args.report_out) cli.push('--report-out', args.report_out)
      return runPythonEngine(cli, { signal: exec?.signal, timeoutMs: 120000 })
    },
  })

  return [auditTool, tableTool, eqTool, refsTool]
}

export function apply(root) {
  const disposers = []

  const mountTools = async (ctx) => {
    const tools = await buildToolDefinitions()
    const registerAll = () => {
      const unregs = tools.map((t) => ctx.tools.register(t))
      const stop = () => {
        for (const u of unregs) {
          try { if (typeof u === 'function') u() } catch { /* ignore */ }
        }
      }
      disposers.push(stop)
      return stop
    }

    if (typeof ctx.effect === 'function') {
      ctx.effect(registerAll)
    } else {
      registerAll()
    }

    if (ctx.systemPrompt && typeof ctx.systemPrompt.section === 'function') {
      const stopPrompt = ctx.systemPrompt.section({
        name: 'plugin:dsh-stat-paper-sync',
        text: () =>
          'When the user asks to verify empirical numbers in a Word manuscript against CSV/Excel outputs, build academic three-line tables, insert editable Word equations from LaTeX, or audit cited references (existence, published vs online-first vs preprint version, retracted flag, and venue quality), prefer the `stat_audit_paper`, `stat_make_three_line_table`, `stat_insert_equation`, and `stat_verify_references` tools.',
      })
      if (typeof stopPrompt === 'function') disposers.push(stopPrompt)
    }
  }

  if (typeof root.inject === 'function') {
    const fiber = root.inject(['tools'], mountTools)
    if (typeof fiber === 'function') disposers.push(fiber)
    else if (fiber && typeof fiber.dispose === 'function') disposers.push(() => fiber.dispose())
  } else if (root.tools) {
    mountTools(root)
  }

  return () => {
    for (const d of disposers) {
      try { d() } catch { /* ignore */ }
    }
  }
}
