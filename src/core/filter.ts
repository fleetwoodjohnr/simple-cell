// AutoFilter: criteria per column of a range (a sheet's AutoFilter or a table's), and which rows they hide.
import { CellError, MAX_COLS, parseNumber, type Area, type Scalar } from './engine/values'
import type { Sheet, Workbook } from './model/workbook'
import { formatValue, isCalendarFormat } from './numfmt/format'
import { dateSerial, nowSerial, parseDateTime, serialToDate, timeParts } from './numfmt/dates'
import type { CfResult } from './condfmt'

export const DATE_PERIODS = [
  ['tomorrow', 'Tomorrow'], ['today', 'Today'], ['yesterday', 'Yesterday'],
  ...(['Week', 'Month', 'Quarter', 'Year'] as const).flatMap((unit) =>
    (['next', 'this', 'last'] as const).map((when) => [when + unit, when[0].toUpperCase() + when.slice(1) + ' ' + unit] as const)),
  ['yearToDate', 'Year to Date']
] as const

export type FilterKind = 'text' | 'number' | 'date'
export type DateGroup = { year: number; month?: number; day?: number; hour?: number; minute?: number; second?: number }
export type VisualFilter =
  | { by: 'fill' | 'fontColor'; color: string | null; dxfId?: number }
  | { by: 'icon'; icon: { set: string; i: number } | null }
export type FilterFormats = (area: Area) => Map<number, CfResult>
export const dateParts = ['year', 'month', 'day', 'hour', 'minute', 'second'] as const
export const dateGroupKey = (g: DateGroup) => dateParts.flatMap((part) => g[part] === undefined ? [] : [g[part]]).join('/')
export const isDynamicFilter = (type: string) => DATE_PERIODS.some(([id]) => id === type) || /^(aboveAverage|belowAverage|Q[1-4]|M([1-9]|1[0-2]))$/.test(type)


export type FilterOp = 'equal' | 'notEqual' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual'

export interface FilterColumn {
  /** Column offset from the left of the filter range. */
  col: number
  /** Shown values to keep (the checklist). */
  values?: string[]
  /** Keep blank cells. */
  blanks?: boolean
  /** Up to two conditions; text conditions may use * and ? wildcards (contains = "*x*"). */
  custom?: { and?: boolean; kind?: FilterKind; conds: { op: FilterOp; val: string }[] }
  top10?: { top: boolean; percent: boolean; val: number; filterVal?: number }
  dateGroups?: DateGroup[]
  dynamic?: { type: string; val?: number; maxVal?: number }
  visual?: VisualFilter
  hiddenButton?: boolean
  showButton?: boolean
  /** An unfamiliar filter kept for saving. */
  raw?: string
}

export interface AutoFilter {
  /** Header row and data rows. */
  area: Area
  columns: FilterColumn[]
  /** Elements inside <autoFilter> we keep (sortState, extLst). */
  carry?: string
}

export const shownText = (wb: Workbook, sh: Sheet, r: number, c: number): string => {
  const cell = sh.get(r, c)
  if (!cell || cell.v === null) return ''
  return formatValue(cell.v, numberFormat(wb, sh, r, c), wb.date1904, 255).text
}

const numberFormat = (wb: Workbook, sh: Sheet, r: number, c: number) =>
  wb.styles.get(sh.get(r, c)?.s ?? sh.rowInfo.get(r)?.style ?? sh.cols.get(c)?.style).numFmt

function wildcard(pattern: string): RegExp {
  let re = ''
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]
    if (ch === '~' && i + 1 < pattern.length) re += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    else if (ch === '*') re += '.*'
    else if (ch === '?') re += '.'
    else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  }
  return new RegExp(`^${re}$`, 'is')
}

function condition(wb: Workbook, kind: FilterKind, v: Scalar, text: string, op: FilterOp, val: string): boolean {
  if (kind !== 'text') {
    const n = parseNumber(val, (s) => parseDateTime(s, wb.date1904))
    if (typeof v !== 'number' || n === null) return false
    return compare(v - n, op)
  }
  if (op === 'equal') return wildcard(val).test(text)
  if (op === 'notEqual') return !wildcard(val).test(text)
  return compare(text.localeCompare(val, undefined, { sensitivity: 'base' }), op)
}

function compare(n: number, op: FilterOp) {
  switch (op) {
    case 'equal': return n === 0
    case 'notEqual': return n !== 0
    case 'greaterThan': return n > 0
    case 'greaterThanOrEqual': return n >= 0
    case 'lessThan': return n < 0
    case 'lessThanOrEqual': return n <= 0
  }
}

function dateOf(v: number, date1904: boolean): Required<DateGroup> {
  const { y, m, d } = serialToDate(v, date1904)
  const { h, mi, s } = timeParts(v)
  return { year: y, month: m, day: d, hour: h, minute: mi, second: s }
}

export function dayGroup(v: number, date1904: boolean): DateGroup {
  const { y, m, d } = serialToDate(v, date1904)
  return { year: y, month: m, day: d }
}

function valueKind(wb: Workbook, sh: Sheet, r: number, c: number, v: Scalar): FilterKind {
  if (typeof v !== 'number') return 'text'
  return v >= (wb.date1904 ? 0 : 1) && v < 2_958_466 && isCalendarFormat(numberFormat(wb, sh, r, c)) ? 'date' : 'number'
}

function periodMatch(type: string, date1904: boolean, today: number): (v: number) => boolean {
  const { y, m } = serialToDate(today, date1904)
  const serial = (year: number, month: number, day: number) => dateSerial(year, month, day, date1904)
  const offset = type.startsWith('next') || type === 'tomorrow' ? 1 : type.startsWith('last') || type === 'yesterday' ? -1 : 0
  let start = today + offset
  let end = start + 1
  if (type.endsWith('Week')) {
    const weekday = new Date(Date.UTC(y, m - 1, serialToDate(today, date1904).d)).getUTCDay()
    start = today - weekday + offset * 7
    end = start + 7
  } else if (type.endsWith('Month')) {
    start = serial(y, m + offset, 1)
    end = serial(y, m + offset + 1, 1)
  } else if (type.endsWith('Quarter')) {
    const month = Math.floor((m - 1) / 3) * 3 + 1 + offset * 3
    start = serial(y, month, 1)
    end = serial(y, month + 3, 1)
  } else if (type.endsWith('Year')) {
    start = serial(y + offset, 1, 1)
    end = serial(y + offset + 1, 1, 1)
  } else if (type === 'yearToDate') {
    start = serial(y, 1, 1)
    end = today + 1
  } else if (/^[MQ]/.test(type)) {
    const period = Number(type.slice(1))
    return (v) => {
      const month = serialToDate(v, date1904).m
      return type[0] === 'M' ? month === period : Math.ceil(month / 3) === period
    }
  }
  return (v) => v >= start && v < end
}

export function visualAt(wb: Workbook, sh: Sheet, r: number, c: number, by: VisualFilter['by'], cf?: CfResult): VisualFilter {
  if (by === 'icon') return { by, icon: cf?.icon ?? null }
  const base = wb.styles.get(sh.get(r, c)?.s ?? sh.rowInfo.get(r)?.style ?? sh.cols.get(c)?.style)
  const prop = by === 'fill' ? 'fill' : 'color'
  const color = cf?.style?.[prop] ?? base[prop]
  return { by, color: color?.toLowerCase() ?? null }
}

export function visualKey(f: VisualFilter): string {
  return f.by === 'icon' ? `icon:${f.icon ? f.icon.set + '/' + f.icon.i : ''}` : `${f.by}:${f.color?.toLowerCase() ?? ''}`
}

export function columnKind(wb: Workbook, sh: Sheet, area: Area, c: number, excluded?: Set<number>): FilterKind {
  const counts = { text: 0, number: 0, date: 0 }
  const last = Math.min(area.r1, sh.used().r)
  for (let r = area.r0 + 1; r <= last; r++) {
    if (excluded?.has(r)) continue
    const v = sh.get(r, c)?.v
    if (v !== undefined && v !== null && v !== '' && !(v instanceof CellError)) counts[valueKind(wb, sh, r, c, v)]++
  }
  if (counts.date > counts.text && counts.date >= counts.number) return 'date'
  return counts.number > counts.text ? 'number' : 'text'
}

/** Rows excluded by these criteria. Rank and average use the entire original column. */
export function hiddenRows(wb: Workbook, sh: Sheet, af: AutoFilter, formats?: FilterFormats, now?: Date): Set<number> {
  const hidden = new Set<number>()
  const { area } = af
  const last = Math.min(area.r1, sh.used().r)
  const today = Math.floor(nowSerial(wb.date1904, now))
  for (const fc of af.columns) {
    if (fc.raw || fc.col < 0 || fc.col > area.c1 - area.c0) continue
    const c = area.c0 + fc.col
    const kind = fc.custom ? fc.custom.kind ?? columnKind(wb, sh, area, c) : 'text'
    const dynamic = fc.dynamic?.type
    const average = dynamic === 'aboveAverage' || dynamic === 'belowAverage'
    const period = dynamic && !average ? periodMatch(dynamic, wb.date1904, today) : null
    let limit: number | undefined
    if (fc.top10 || average) {
      const nums: number[] = []
      for (let r = area.r0 + 1; r <= last; r++) {
        const v = sh.get(r, c)?.v
        if (typeof v === 'number') nums.push(v)
      }
      if (fc.top10) {
        const { top, percent, val } = fc.top10
        nums.sort((a, b) => top ? b - a : a - b)
        const k = Math.max(1, Math.floor(percent ? nums.length * val / 100 : val))
        limit = nums[Math.min(k, nums.length) - 1]
      } else if (nums.length) limit = nums.reduce((sum, v) => sum + v, 0) / nums.length
    }
    const cf = fc.visual ? formats?.({ ...area, r0: area.r0 + 1, c0: c, c1: c }) : undefined
    const wanted = new Set(fc.values?.map((x) => x.toLowerCase()))
    const groups = new Set(fc.dateGroups?.map(dateGroupKey))
    for (let r = area.r0 + 1; r <= area.r1; r++) {
      if (hidden.has(r)) continue
      const v = sh.get(r, c)?.v ?? null
      const blank = v === null || v === ''
      let ok = true
      if (fc.values || fc.dateGroups || fc.blanks !== undefined) {
        ok = blank ? !!fc.blanks : wanted.has(shownText(wb, sh, r, c).toLowerCase())
        if (!ok && groups.size && typeof v === 'number' && valueKind(wb, sh, r, c, v) === 'date') {
          const parts = dateOf(v, wb.date1904)
          let key = ''
          ok = dateParts.some((part) => {
            key += (key ? '/' : '') + parts[part]
            return groups.has(key)
          })
        }
      } else if (fc.custom) {
        const test = (cd: { op: FilterOp; val: string }) => (kind !== 'date' || valueKind(wb, sh, r, c, v) === 'date') && condition(wb, kind, v, kind === 'text' ? shownText(wb, sh, r, c) : '', cd.op, cd.val)
        ok = fc.custom.and ? fc.custom.conds.every(test) : fc.custom.conds.some(test)
      } else if (fc.top10 || average) {
        ok = typeof v === 'number' && limit !== undefined && (fc.top10
          ? (fc.top10.top ? v >= limit : v <= limit)
          : (dynamic === 'aboveAverage' ? v > limit : v < limit))
      } else if (period) ok = typeof v === 'number' && valueKind(wb, sh, r, c, v) === 'date' && period(v)
      else if (fc.visual) ok = visualKey(fc.visual) === visualKey(visualAt(wb, sh, r, c, fc.visual.by, cf?.get(r * MAX_COLS + c)))
      if (!ok) hidden.add(r)
    }
  }
  return hidden
}

/** Available checklist entries and effective visual formats, ignoring this column's own filter. */
export function columnValues(wb: Workbook, sh: Sheet, af: AutoFilter, col: number, excluded: Set<number>, formats?: FilterFormats, knownKind?: FilterKind) {
  const { area } = af
  const c = area.c0 + col
  const seen = new Map<string, { t: string; v: Scalar }>()
  const dates = new Map<string, DateGroup>()
  const visuals = new Map<string, VisualFilter>()
  const kind = knownKind ?? columnKind(wb, sh, area, c, excluded)
  const cf = formats?.({ ...area, r0: area.r0 + 1, c0: c, c1: c })
  let blanks = false
  let truncated = false
  let last = Math.min(area.r1, Math.max(area.r0, sh.used().r))
  for (const [r, info] of sh.rowInfo) if (info.style && r <= area.r1) last = Math.max(last, r)
  if (cf) for (const k of cf.keys()) last = Math.max(last, Math.floor(k / MAX_COLS))
  if (last < area.r1) {
    // A blank past the end of the data can still contribute the column's default visual choices.
    let r = last + 1
    while (r <= area.r1 && excluded.has(r)) r++
    if (r <= area.r1) last = r
  }
  for (let r = area.r0 + 1; r <= last; r++) {
    if (excluded.has(r)) continue
    for (const by of ['fill', 'fontColor', 'icon'] as const) {
      const visual = visualAt(wb, sh, r, c, by, cf?.get(r * MAX_COLS + c))
      const key = visualKey(visual)
      if (!visuals.has(key)) visuals.set(key, visual)
    }
    const v = sh.get(r, c)?.v ?? null
    if (v === null || v === '') {
      blanks = true
    } else if (kind === 'date' && typeof v === 'number' && valueKind(wb, sh, r, c, v) === 'date') {
      const d = dayGroup(v, wb.date1904)
      const key = dateGroupKey(d)
      if (!dates.has(key)) {
        if (seen.size + dates.size < 10_000) dates.set(key, d)
        else truncated = true
      }
    } else {
      const t = shownText(wb, sh, r, c)
      const key = t.toLowerCase()
      if (!seen.has(key)) {
        if (seen.size + dates.size < 10_000) seen.set(key, { t, v })
        else truncated = true
      }
    }
  }
  const values = [...seen.values()].sort((a, b) => {
    if (typeof a.v === 'number' && typeof b.v === 'number') return a.v - b.v
    if (typeof a.v === 'number' || typeof b.v === 'number') return typeof a.v === 'number' ? -1 : 1
    return a.t.localeCompare(b.t)
  }).map((x) => x.t)
  const visualTypes = new Set([...visuals.values()].filter((v) => v.by === 'icon' ? v.icon : v.color).map((v) => v.by))
  const choices = [...visuals.values()].filter((v) => visualTypes.has(v.by))
  return { values, blanks, kind, dates: [...dates.values()].sort((a, b) => a.year - b.year || a.month! - b.month! || a.day! - b.day!), visuals: choices, truncated }
}
