import type { Doc } from './doc'
import { type Area, type Scalar, CellError, MAX_COLS, MAX_ROWS, parseNumber } from './engine/values'
import { evaluate, finalValue } from './engine/evaluate'
import { criteria } from './engine/functions/helpers'
import { parseDateTime } from './numfmt/dates'
import { cellName, intersect } from './refs'

export interface AdvancedFilterRequest {
  list: Area
  criteria?: Area
  destination?: Area
  unique: boolean
}

export interface AdvancedFilterState extends Omit<AdvancedFilterRequest, 'destination'> {
  excluded: number[]
}

export function advancedMatches(doc: Doc, request: AdvancedFilterRequest) {
  const { list, criteria: rules, destination, unique } = request
  const source = doc.sheet(list.sheet)
  const header = (v: Scalar) => String(v ?? '').toLowerCase()
  const cols = Array.from({ length: list.c1 - list.c0 + 1 }, (_, i) => list.c0 + i)
  const headers = cols.map((c) => header(source.get(list.r0, c)?.v ?? null))
  if (headers.some((h) => !h)) throw new Error('Every column in the list range needs a header.')
  let output = cols
  if (destination) {
    if (destination.r0 !== destination.r1) throw new Error('Select a destination cell or one row of headers.')
    const target = doc.sheet(destination.sheet)
    const labels = Array.from({ length: destination.c1 - destination.c0 + 1 }, (_, i) => header(target.get(destination.r0, destination.c0 + i)?.v ?? null))
    if (labels.length > 1 || labels[0]) {
      output = labels.map((label) => cols[headers.indexOf(label)])
      if (output.some((c) => c === undefined)) throw new Error('Every destination header must match a list header.')
    }
  }

  const clauses: ((row: number) => boolean)[][] = []
  if (rules) {
    if (intersect(list, rules)) throw new Error('The criteria range overlaps the list.')
    const sh = doc.sheet(rules.sheet)
    const fields = Array.from({ length: rules.c1 - rules.c0 + 1 }, (_, i) => cols[headers.indexOf(header(sh.get(rules.r0, rules.c0 + i)?.v ?? null))])
    for (let r = rules.r0 + 1; r <= rules.r1; r++) {
      const tests: ((row: number) => boolean)[] = []
      for (let c = rules.c0; c <= rules.c1; c++) {
        const cell = sh.get(r, c)
        const value = cell?.v ?? null
        const field = fields[c - rules.c0]
        if (field !== undefined) {
          if (value === null || value === '') continue
          const test = advancedCriterion(value, doc.wb.date1904)
          tests.push((row) => test(source.get(row, field)?.v ?? null))
        } else if (cell?.f) {
          const ast = cell.f.ast
          tests.push((row) => {
            const delta = row - list.r0 - 1
            const ctx = doc.engine.contextAt(rules.sheet, r + delta, c)
            return finalValue(evaluate(ast, ctx), ctx, false) === true
          })
        } else if (value !== null && value !== '') throw new Error(`Unknown criteria header above ${cellName(r, c)}.`)
      }
      clauses.push(tests)
    }
  }
  const records: number[] = []
  const excluded: number[] = []
  const seen = new Set<string>()
  for (let r = list.r0 + 1; r <= list.r1; r++) {
    let keep = !clauses.length || clauses.some((tests) => tests.every((test) => test(r)))
    if (keep && unique) {
      const key = JSON.stringify(output.map((c) => {
        const v = source.get(r, c)?.v ?? null
        return v instanceof CellError ? ['error', v.code] : typeof v === 'string' ? v.toLowerCase() : v
      }))
      keep = !seen.has(key)
      seen.add(key)
    }
    if (keep) records.push(r)
    else excluded.push(r)
  }
  return { records, excluded, output }
}

function advancedCriterion(value: Scalar, date1904: boolean): (v: Scalar) => boolean {
  if (typeof value !== 'string') return criteria(value)
  const [, op, rhs] = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(value)!
  if ((op === '=' || op === '<>') && rhs === '') return (v) => (v === null || v === '') === (op === '=')
  const n = parseNumber(rhs, (s) => parseDateTime(s, date1904))
  if (n !== null) return criteria((op ?? '=') + n)
  if (!op && !/[*?~]/.test(rhs) && !/^(TRUE|FALSE|#)/i.test(rhs)) {
    return (v) => typeof v === 'string' && v.toLowerCase().startsWith(rhs.toLowerCase())
  }
  return criteria(value)
}

export function advancedOutput(request: AdvancedFilterRequest, rows: number, columns: number): Area {
  const { list, criteria, destination } = request
  const target = { ...destination!, r1: destination!.r0 + rows, c1: destination!.c0 + columns - 1 }
  if (target.r1 >= MAX_ROWS || target.c1 >= MAX_COLS) throw new Error('The results would extend beyond the worksheet.')
  if (intersect(target, list) || (criteria && intersect(target, criteria))) throw new Error('The results would overwrite the list or criteria range.')
  return target
}
