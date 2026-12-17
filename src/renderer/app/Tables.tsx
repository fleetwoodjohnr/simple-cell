// Tables and filters in the UI: Create Table, the AutoFilter header buttons and menu, Table Design options.
import { useEffect, useRef, useState, type ReactNode } from 'react'
import { ArrowDownAZ, ArrowUpAZ, ChevronDown, Filter } from 'lucide-react'
import { DATE_PERIODS, dateGroupKey, visualKey, type DateGroup, type FilterColumn, type FilterKind, type FilterOp, type VisualFilter } from '@/core/filter'
import { formatValue } from '@/core/numfmt/format'
import { drawIcon } from '@/grid/icons'
import { TABLE_STYLES, tableCellStyle } from '@/core/tablestyle'
import type { Area } from '@/core/engine/values'
import { areaName, parseArea } from '@/core/refs'
import { colX, rowY, type Layout } from '@/grid/layout'
import type { Book } from '../state/client'
import { set, toast, type Dialog } from '../state/store'
import { getView, setView, useViews } from '../state/view'
import { Btn, Field, Modal, cx, inputCls } from '../ui'
import * as A from './actions'
import { markDirty } from '../state/documents'
import { currentRegion, guessHeader } from './commands'
import { closeDialog, focusGrid } from './focus'

const close = closeDialog
const refocus = focusGrid

// ---------- Create table ----------

export async function openCreateTable(style?: string) {
  const c = A.ctx()
  if (!c) return
  const r = c.view.sel.ranges[c.view.sel.ranges.length - 1]
  const range = r.r0 === r.r1 && r.c0 === r.c1 ? await currentRegion(c) : r
  if (range.r0 === range.r1 && range.c0 === range.c1 && !c.book.cell(c.view.sheet, range.r0, range.c0)?.t) {
    toast('Select the data for the table first (a cell inside it is enough).', 'info')
    return
  }
  set({ dialog: { kind: 'create-table', area: range, headers: guessHeader(c, range), style } })
}

export function CreateTableDialog({ d }: { d: Extract<Dialog, { kind: 'create-table' }> }) {
  const c = A.ctx()
  const [ref, setRef] = useState(areaName(d.area).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2'))
  const [headers, setHeaders] = useState(d.headers)
  const [error, setError] = useState('')
  if (!c) return null
  const ok = async () => {
    const a = parseArea(ref.replace(/\$/g, ''), c.view.sheet)
    if (!a) return setError('Enter a range such as $A$1:$D$20.')
    const r = await c.book.api.createTable(c.view.sheet, a, headers, d.style)
    if (!r.ok) return setError(r.error ?? 'The table could not be created.')
    markDirty(c.tab)
    close()
    refocus()
  }
  return (
    <Modal open onOpenChange={(o) => !o && (close(), refocus())} title="Create table" width={380} footer={<><Btn onClick={() => (close(), refocus())}>Cancel</Btn><Btn variant="primary" onClick={() => void ok()}>OK</Btn></>}>
      <Field label="Where is the data for your table?">
        <input aria-label="Table range" autoFocus className={inputCls} value={ref} onChange={(e) => setRef(e.target.value)} onKeyDown={(e) => e.key === 'Enter' && void ok()} />
      </Field>
      <label className="mt-3 flex items-center gap-2 text-[12.5px]">
        <input type="checkbox" checked={headers} onChange={(e) => setHeaders(e.target.checked)} /> My table has headers
      </label>
      {error && <p role="alert" className="mt-2 text-[12px] text-danger">{error}</p>}
    </Modal>
  )
}

/** A small preview of a table style (header, two stripes), in the workbook's theme colours as the sheet draws it. */
export function StyleSwatch({ name, theme }: { name: string; theme?: string[] | null }) {
  const t = { id: 0, name: 'p', displayName: 'p', sheet: 0, area: { sheet: 0, r0: 0, c0: 0, r1: 3, c1: 2 }, headerRow: true, totalsRow: false, columns: [], style: name, showRowStripes: true }
  return (
    <span aria-hidden className="grid h-[30px] w-[46px] grid-cols-3 grid-rows-4 overflow-hidden rounded-sm border border-border bg-white">
      {Array.from({ length: 12 }, (_, i) => {
        const s = tableCellStyle(t, Math.floor(i / 3), i % 3, theme ?? undefined)
        return <span key={i} style={{ background: s?.fill ?? '#fff', borderBottom: s?.borderBottom ? `1px solid ${s.borderBottom.color}` : undefined }} />
      })}
    </span>
  )
}

/** The Format as Table gallery (Home) and the style picker (Table Design). */
export function StyleGallery({ onPick, current, theme }: { onPick: (style: string) => void; current?: string; theme?: string[] | null }) {
  const groups: [string, string][] = [
    ['Light', 'TableStyleLight'],
    ['Medium', 'TableStyleMedium'],
    ['Dark', 'TableStyleDark']
  ]
  return (
    <div className="max-h-[420px] w-[392px] overflow-y-auto p-2">
      {groups.map(([label, prefix]) => (
        <div key={label} className="mb-2">
          <div className="mb-1 px-1 text-[11px] font-semibold text-text-3">{label}</div>
          <div className="grid grid-cols-7 gap-1">
            {TABLE_STYLES.filter((s) => s.startsWith(prefix) && /\d+$/.test(s.slice(prefix.length))).map((s) => (
              <button key={s} type="button" title={s.replace('TableStyle', '')} aria-label={s.replace('TableStyle', 'Table style ')} onClick={() => onPick(s)} className={cx('rounded p-0.5 hover:bg-hover', current === s && 'ring-2 ring-accent')}>
                <StyleSwatch name={s} theme={theme} />
              </button>
            ))}
          </div>
        </div>
      ))}
    </div>
  )
}

// ---------- filter buttons and menu ----------

interface FilterRange {
  key: string
  area: Area
  active: number[]
}

/** Header buttons of every filter range on the sheet; the open filter menu. */
export function FilterOverlay({ tab, book, L }: { tab: string; book: Book; L: Layout }) {
  const view = useViews((s) => s.views[tab])
  const meta = book.sheetMeta(view.sheet)
  const filters = (meta?.filters ?? []) as FilterRange[]
  const open = view.filterMenu
  return (
    <>
      {filters.flatMap((f) =>
        Array.from({ length: f.area.c1 - f.area.c0 + 1 }, (_, i) => {
          const c = f.area.c0 + i
          const r = f.area.r0
          const w = L.cols.size(c) * L.zoom
          const h = L.rows.size(r) * L.zoom
          const x = colX(L, c)
          const y = rowY(L, r)
          if (!w || !h || x + w < L.headerW || y < L.headerH - 1 || x > L.width || y > L.height) return []
          const s = Math.min(17, h - 2)
          const on = f.active.includes(i)
          return [
            <button
              key={`${f.key}:${c}`}
              type="button"
              aria-expanded={open?.key === f.key && open.col === i}
              data-testid={`filter-button-${areaName({ r0: r, c0: c, r1: r, c1: c })}`}
              aria-label={`Filter ${book.cell(view.sheet, r, c)?.t || `column ${i + 1}`}${on ? ' (filtered)' : ''}`}
              aria-haspopup="dialog"
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => setView(tab, (v) => ({ filterMenu: v.filterMenu?.key === f.key && v.filterMenu.col === i ? undefined : { key: f.key, col: i } }))}
              className={cx('absolute z-[4] flex items-center justify-center rounded-sm border border-border bg-panel text-text-2 shadow-sm hover:bg-hover', on && 'text-accent')}
              style={{ left: x + w - s - 2, top: y + h - s - 1, width: s, height: s }}
            >
              {on ? <Filter className="size-3" /> : <ChevronDown className="size-3.5" />}
            </button>
          ]
        })
      )}
      {open && filters.some((f) => f.key === open.key) && <FilterMenu key={`${view.sheet}:${open.key}:${open.col}`} tab={tab} book={book} L={L} range={filters.find((f) => f.key === open.key)!} col={open.col} />}
    </>
  )
}

const operators: [FilterOp, string][] = [
  ['equal', 'Equals'], ['notEqual', 'Does Not Equal'], ['greaterThan', 'Greater Than'],
  ['greaterThanOrEqual', 'Greater Than or Equal To'], ['lessThan', 'Less Than'], ['lessThanOrEqual', 'Less Than or Equal To']
]
const textOperators = [
  ['begins', 'Begins With'], ['ends', 'Ends With'], ['contains', 'Contains'], ['notContains', 'Does Not Contain']
] as const
const months = Array.from({ length: 12 }, (_, i) => new Intl.DateTimeFormat(undefined, { month: 'long', timeZone: 'UTC' }).format(Date.UTC(2020, i, 1)))
const typeLabel: Record<FilterKind, string> = { text: 'Text', number: 'Number', date: 'Date' }
type Condition = { op: string; val: string }
const emptyCondition = { op: 'equal', val: '' }
type FilterData = NonNullable<Awaited<ReturnType<Book['api']['filterValues']>>>
const low = (s: string) => s.toLowerCase()
const dateLabel = (d: DateGroup) => `${months[d.month! - 1]} ${d.day}, ${d.year}`

function encodeCondition({ op, val }: Condition): { op: FilterOp; val: string } {
  if (op === 'begins') return { op: 'equal', val: val + '*' }
  if (op === 'ends') return { op: 'equal', val: '*' + val }
  if (op === 'contains' || op === 'notContains') return { op: op === 'contains' ? 'equal' : 'notEqual', val: '*' + val + '*' }
  return { op: op as FilterOp, val }
}

function Check({ checked, mixed, onChange, children }: {
  checked: boolean; mixed?: boolean; onChange: (checked: boolean) => void; children: ReactNode
}) {
  return <label className="flex min-h-6 items-center gap-2 px-1">
    <input type="checkbox" checked={checked} ref={(el) => { if (el) el.indeterminate = !!mixed }} onChange={(e) => onChange(e.target.checked)} />
    <span className="min-w-0 truncate">{children}</span>
  </label>
}

function VisualSwatch({ visual }: { visual: VisualFilter }) {
  const ref = useRef<HTMLCanvasElement>(null)
  useEffect(() => {
    const ctx = ref.current?.getContext('2d')
    if (!ctx || visual.by !== 'icon' || !visual.icon) return
    ctx.clearRect(0, 0, 16, 16)
    drawIcon(ctx, visual.icon.set, visual.icon.i, 0, 0, 16)
  }, [visual])
  if (visual.by === 'icon' && visual.icon) {
    return <><canvas ref={ref} width={16} height={16} aria-hidden="true" />{visual.icon.set} · {visual.icon.i + 1}</>
  }
  if (visual.by === 'icon') return <>No Icon</>
  return <>
    {visual.color && <span className="size-3.5 rounded-sm border border-border" style={{ backgroundColor: visual.color }} />}
    {visual.by === 'fill' ? 'Cell Color' : 'Font Color'} · {visual.color ?? (visual.by === 'fill' ? 'No Fill' : 'Automatic')}
  </>
}

function FilterMenu({ tab, book, L, range, col }: { tab: string; book: Book; L: Layout; range: FilterRange; col: number }) {
  const sheet = getView(tab).sheet
  const [data, setData] = useState<FilterData | null>(null)
  const [failed, setFailed] = useState(false)
  const [pending, setPending] = useState(false)
  const [checked, setChecked] = useState<Set<string>>(new Set())
  const [searched, setSearched] = useState<Set<string>>(new Set())
  const [q, setQ] = useState('')
  const [append, setAppend] = useState(false)
  const [edited, setEdited] = useState(false)
  const [clearOnApply, setClearOnApply] = useState(false)
  const [groupSelections, setGroupSelections] = useState<DateGroup[]>([])
  const [limit, setLimit] = useState(250)
  const [mode, setMode] = useState<'list' | 'custom' | 'rank' | 'filterVisual' | 'sortVisual'>('list')
  const [preset, setPreset] = useState('')
  const [conds, setConds] = useState<Condition[]>([emptyCondition, emptyCondition])
  const [second, setSecond] = useState(false)
  const [and, setAnd] = useState(true)
  const [top, setTop] = useState(true)
  const [percent, setPercent] = useState(false)
  const [rank, setRank] = useState('10')
  const ref = useRef<HTMLDivElement>(null)
  const search = useRef<HTMLInputElement>(null)
  const closeMenu = () => {
    setView(tab, { filterMenu: undefined })
    refocus()
  }
  useEffect(() => {
    let live = true
    void book.api.filterValues(sheet, range.key, col).then((d) => {
      if (!live) return
      if (!d) { setFailed(true); return }
      const cur = d.current
      const hasList = !!(d.matching || cur?.values || cur?.dateGroups || cur?.blanks !== undefined)
      const values = new Set((d.matching?.values ?? cur?.values)?.map(low))
      const groups = new Set((d.matching?.dates ?? cur?.dateGroups)?.map(dateGroupKey))
      const selected = d.values.filter((v) => !hasList || values.has(low(v))).map((v) => 'v:' + low(v))
      for (const date of d.dates) {
        const key = dateGroupKey(date)
        if (!hasList || [...groups].some((g) => key === g || key.startsWith(g + '/'))) selected.push('d:' + key)
      }
      if (d.blanks && (!hasList || (d.matching?.blanks ?? cur?.blanks))) selected.push('blank')
      setChecked(new Set(selected))
      setGroupSelections(cur?.dateGroups ?? [])
      setData(d)
    }).catch(() => { if (live) setFailed(true) })
    return () => { live = false }
  }, [book, sheet, range.key, col])
  useEffect(() => {
    if (data) search.current?.focus()
  }, [data])
  useEffect(() => {
    const outside = (e: PointerEvent) => {
      if (ref.current?.contains(e.target as Node) || (e.target as HTMLElement).closest('[data-testid^="filter-button-"]')) return
      setView(tab, { filterMenu: undefined })
    }
    document.addEventListener('pointerdown', outside, true)
    return () => document.removeEventListener('pointerdown', outside, true)
  }, [tab])

  const kind = data?.kind ?? 'text'
  const term = low(q)
  const values = (data?.values ?? []).filter((v) => low(v).includes(term))
  const dates = (data?.dates ?? []).filter((d) => low(dateLabel(d)).includes(term) || dateGroupKey(d).includes(term))
  const blanks = !!data?.blanks && (!q || '(blanks)'.includes(term))
  const allKeys = [...values.map((v) => 'v:' + low(v)), ...dates.map((d) => 'd:' + dateGroupKey(d)), ...(blanks ? ['blank'] : [])]
  const selection = q ? searched : checked
  const toggle = (keys: string[], on: boolean, group?: DateGroup, wholeList = false) => {
    const next = new Set(selection)
    for (const key of keys) if (on) next.add(key); else next.delete(key)
    if (q) { setSearched(next); return }
    setChecked(next)
    setEdited(true)
    setClearOnApply(wholeList && on && !data?.truncated)
    if (!on || group) {
      setGroupSelections((previous) => {
        const retained = previous.filter((g) => !keys.some((key) => {
          const id = 'd:' + dateGroupKey(g)
          return key === id || key.startsWith(id + '/')
        }))
        return on && group ? [...retained, group] : retained
      })
    }
  }
  const updateSearch = (value: string) => {
    setQ(value)
    const key = low(value)
    setSearched(new Set([
      ...(data?.values ?? []).filter((v) => low(v).includes(key)).map((v) => 'v:' + low(v)),
      ...(data?.dates ?? []).filter((d) => low(dateLabel(d)).includes(key) || dateGroupKey(d).includes(key)).map((d) => 'd:' + dateGroupKey(d)),
      ...(data?.blanks && '(blanks)'.includes(key) ? ['blank'] : [])
    ]))
    setLimit(250)
  }
  const apply = async (fc: Omit<FilterColumn, 'col'> | null) => {
    const c = A.ctx()
    if (!data || pending || !c || c.tab !== tab) return
    setPending(true)
    try {
      if (await A.edit(c, (b) => b.api.setFilter(sheet, range.key, col, fc))) closeMenu()
    } finally { setPending(false) }
  }
  const sort = async (order: 1 | -1, visual?: VisualFilter) => {
    const c = A.ctx()
    if (!c || c.tab !== tab || pending) return
    const a = range.area
    setPending(true)
    try {
      if (await A.edit(c, (b) => b.api.sort({ ...a, sheet }, [{ index: a.c0 + col, order, visual }], true))) closeMenu()
    } finally { setPending(false) }
  }
  const selectPreset = (key: string) => {
    setPreset(key)
    if (key === 'rank') {
      const current = data?.current?.top10
      setTop(current?.top ?? true)
      setPercent(current?.percent ?? false)
      setRank(String(current?.val ?? 10))
      setMode('rank')
    } else if (key.startsWith('dynamic:')) {
      const type = key.slice(8)
      setPreset('')
      void apply({ dynamic: { type } })
    } else if (key) {
      const cur = data?.current?.custom
      const existing = key === 'custom' ? cur?.conds.map((cd) => ({
        ...cd, val: kind === 'date' && cd.val.trim() && Number.isFinite(Number(cd.val))
          ? formatValue(Number(cd.val), Number(cd.val) % 1 ? 'm/d/yyyy h:mm:ss' : 'm/d/yyyy', data?.date1904).text
          : cd.val
      })) : undefined
      setConds(existing ? [existing[0] ?? emptyCondition, existing[1] ?? emptyCondition] : [
        { op: key === 'between' ? 'greaterThanOrEqual' : key === 'custom' ? 'equal' : key, val: '' },
        { op: key === 'between' ? 'lessThanOrEqual' : 'equal', val: '' }
      ])
      setSecond(key === 'between' || !!existing?.[1])
      setAnd(key === 'between' || (cur?.and ?? true))
      setMode('custom')
    }
  }
  const canApply = !!data && !pending && (mode === 'list'
    ? (!q && !edited || selection.size > 0 || (append && !!data?.current))
    : mode === 'custom' ? (kind === 'text' || (!!conds[0].val.trim() && (!second || !!conds[1].val.trim())))
    : mode === 'rank' ? (rank.trim() !== '' && Number(rank) >= (percent ? 0 : 1) && Number(rank) <= (percent ? 100 : 500) && (percent || Number.isInteger(Number(rank))))
    : false)
  const ok = () => {
    if (!data || !canApply) return
    if (mode === 'custom') {
      const encoded = conds.slice(0, second ? 2 : 1).map(encodeCondition)
      return void apply({ custom: { conds: encoded, kind, and: second && and || undefined } })
    }
    if (mode === 'rank') return void apply({ top10: { top, percent, val: Number(rank) } })
    if (!q && !edited) return closeMenu()
    if (!q && clearOnApply) return void apply(null)
    const current = data.current
    const keep = new Set(q ? allKeys.filter((key) => searched.has(key)) : checked)
    const preserve = !!current && (!q || append)
    if (q && append) for (const key of checked) keep.add(key)
    const activeValues = current?.values ?? []
    const available = new Set(data.values.map(low))
    const keepValues = data.values.filter((v) => keep.has('v:' + low(v)))
    if (preserve) keepValues.push(...activeValues.filter((v) => !available.has(low(v))))
    const includes = (g: DateGroup, date: DateGroup) => {
      const key = dateGroupKey(g)
      const leaf = dateGroupKey(date)
      return leaf === key || leaf.startsWith(key + '/')
    }
    const selectedDates = data.dates.filter((d) => keep.has('d:' + dateGroupKey(d)))
    const groupPool = !q ? groupSelections : preserve ? current?.dateGroups ?? [] : []
    const chosenDates = groupPool.filter((g) => data.dates.every((date) => !includes(g, date) || keep.has('d:' + dateGroupKey(date))))
    chosenDates.push(...selectedDates.filter((date) => !chosenDates.some((group) => includes(group, date))))
    const keepBlanks = keep.has('blank') || (!!preserve && !data.blanks && !!current?.blanks)
    if (!q && !data.truncated && allKeys.every((key) => keep.has(key)) && (!current || keepValues.length === data.values.length && chosenDates.length === data.dates.length && (!keepBlanks || data.blanks))) return void apply(null)
    void apply({ values: keepValues, dateGroups: chosenDates.length ? chosenDates : undefined, blanks: keepBlanks || undefined })
  }

  const optionList: readonly (readonly [string, string])[] = kind === 'text'
    ? [...operators.slice(0, 2), ...textOperators]
    : kind === 'date'
      ? [['equal', 'Equals'], ['lessThan', 'Before'], ['greaterThan', 'After'], ['between', 'Between']]
      : [...operators, ['between', 'Between'], ['rank', 'Top 10…'], ['dynamic:aboveAverage', 'Above Average'], ['dynamic:belowAverage', 'Below Average']]
  const checkKeys = (keys: string[], label: string, group?: DateGroup, wholeList = false) => {
    const count = keys.filter((k) => selection.has(k)).length
    return <Check checked={keys.length > 0 && count === keys.length} mixed={count > 0 && count < keys.length} onChange={(on) => toggle(keys, on, group, wholeList)}>{label}</Check>
  }
  const dateTree = (ds: DateGroup[]) => {
    const groupBy = (entries: DateGroup[], part: 'year' | 'month') => {
      const groups = new Map<number, DateGroup[]>()
      for (const date of entries) {
        const key = date[part]!
        const group = groups.get(key)
        if (group) group.push(date)
        else groups.set(key, [date])
      }
      return groups
    }
    const years = groupBy(ds, 'year')
    const keys = (entries: DateGroup[]) => entries.map((d) => 'd:' + dateGroupKey(d))
    return [...years].map(([year, entries]) => <details key={year} open={!!q || undefined}>
      <summary className="cursor-pointer">{checkKeys(keys(entries), String(year), { year })}</summary>
      <div className="ml-4">{[...groupBy(entries, 'month')].map(([month, days]) => <details key={month} open={!!q || undefined}>
        <summary className="cursor-pointer">{checkKeys(keys(days), months[month - 1], { year, month })}</summary>
        <div className="ml-4">{days.map((day) => <div key={dateGroupKey(day)}>{checkKeys(keys([day]), dateLabel(day))}</div>)}</div>
      </details>)}</div>
    </details>)
  }
  const anchor = rowY(L, range.area.r0)
  const below = anchor + L.rows.size(range.area.r0) * L.zoom + 2
  const height = Math.min(480, L.height - L.headerH)
  const x = Math.max(L.headerW, Math.min(colX(L, range.area.c0 + col), L.width - 320))
  const y = below + height <= L.height ? below : Math.max(L.headerH, anchor - height)
  const sortLabels = kind === 'number' ? ['Smallest to Largest', 'Largest to Smallest']
    : kind === 'date' ? ['Oldest to Newest', 'Newest to Oldest'] : ['A to Z', 'Z to A']
  const actionClass = 'flex w-full items-center gap-2 rounded px-2 py-1 text-left hover:bg-hover disabled:opacity-40'
  return (
    <div ref={ref} role="dialog" aria-label="Filter" data-testid="filter-menu"
      className="absolute z-[8] w-[310px] overflow-y-auto rounded-lg border border-border bg-panel p-2 text-[12.5px] shadow-xl"
      style={{ left: x, top: y, maxHeight: height }}
      onKeyDown={(e) => {
        if (e.key === 'Escape') { e.stopPropagation(); if (mode === 'list') closeMenu(); else { setMode('list'); setPreset('') } }
        if (e.key === 'Enter' && e.target instanceof HTMLInputElement && e.target.type !== 'checkbox') { e.preventDefault(); ok() }
      }}>
      {mode === 'list' && <>
        <button type="button" className={actionClass} disabled={!data || pending} onClick={() => void sort(1)}><ArrowDownAZ className="size-4" /> Sort {sortLabels[0]}</button>
        <button type="button" className={actionClass} disabled={!data || pending} onClick={() => void sort(-1)}><ArrowUpAZ className="size-4" /> Sort {sortLabels[1]}</button>
        <button type="button" className={actionClass} disabled={!data || pending || !range.active.includes(col)} onClick={() => void apply(null)}><Filter className="size-4" /> Clear filter</button>
        {!!data?.visuals.length && <div className="flex gap-1">
          <button type="button" className={actionClass} onClick={() => setMode('sortVisual')}>Sort by Color</button>
          <button type="button" className={actionClass} onClick={() => setMode('filterVisual')}>Filter by Color</button>
        </div>}
        <select aria-label={`${typeLabel[kind]} Filters`} disabled={!data || pending} className={cx(inputCls, 'my-1.5 h-7')} value={preset} onChange={(e) => selectPreset(e.target.value)}>
          <option value="">{typeLabel[kind]} Filters</option>
          {optionList.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
          {kind === 'date' && <>
            {DATE_PERIODS.map(([id, label]) => <option key={id} value={'dynamic:' + id}>{label}</option>)}
            <optgroup label="All Dates in the Period">
              {[1, 2, 3, 4].map((n) => <option key={n} value={`dynamic:Q${n}`}>Quarter {n}</option>)}
              {months.map((m, i) => <option key={m} value={`dynamic:M${i + 1}`}>{m}</option>)}
            </optgroup>
          </>}
          <option value="custom">Custom Filter…</option>
        </select>
        <input ref={search} aria-label="Search values" disabled={!data || pending} className={cx(inputCls, 'mb-1.5 h-7')} placeholder="Search" value={q} onChange={(e) => updateSearch(e.target.value)} />
        {!data ? <p role="status" className="px-1">{failed ? 'Could not load filter values.' : 'Loading values…'}</p> : <>
          <div className="max-h-[190px] overflow-y-auto rounded border border-border p-1">
            {checkKeys(allKeys, q ? '(Select All Search Results)' : '(Select All)', undefined, true)}
            {q && !!data.current && <Check checked={append} onChange={setAppend}>Add current selection to filter</Check>}
            {blanks && checkKeys(['blank'], '(Blanks)')}
            {dateTree(dates)}
            {values.slice(0, limit).map((v) => <div key={v}>{checkKeys(['v:' + low(v)], v)}</div>)}
            {values.length > limit && <button type="button" className={actionClass} onClick={() => setLimit(limit + 250)}>Show more values</button>}
            {!allKeys.length && <p className="px-1 text-text-3">No matching values</p>}
          </div>
          {data.truncated && <p className="mt-1 text-text-3">Showing the first 10,000 unique values.</p>}
        </>}
      </>}
      {mode === 'custom' && <div className="space-y-2">
        <div className="font-semibold">{typeLabel[kind]} Filter</div>
        {conds.slice(0, second ? 2 : 1).map((cond, i) => <div key={i} className="space-y-1">
          {i === 1 && <select aria-label="Combine conditions" className={inputCls} value={and ? 'and' : 'or'} onChange={(e) => setAnd(e.target.value === 'and')}><option value="and">AND</option><option value="or">OR</option></select>}
          <select aria-label={i ? 'Second condition' : 'Condition'} className={inputCls} value={cond.op} onChange={(e) => setConds(conds.map((cd, j) => j === i ? { ...cd, op: e.target.value } : cd))}>
            {[...operators, ...(kind === 'text' ? textOperators : [])].map(([id, label]) => <option key={id} value={id}>{label}</option>)}
          </select>
          <input autoFocus={!i} aria-label={i ? 'Second condition value' : 'Condition value'} className={inputCls} value={cond.val} onChange={(e) => setConds(conds.map((cd, j) => j === i ? { ...cd, val: e.target.value } : cd))} />
        </div>)}
        <Check checked={second} onChange={setSecond}>Use a second condition</Check>
        {kind === 'text' && <p className="text-text-3">Use * and ? as wildcards. Use ~ to match a literal wildcard.</p>}
      </div>}
      {mode === 'rank' && <div className="space-y-2">
        <div className="font-semibold">Top 10 Filter</div>
        <select aria-label="Rank direction" className={inputCls} value={top ? 'top' : 'bottom'} onChange={(e) => setTop(e.target.value === 'top')}><option value="top">Top</option><option value="bottom">Bottom</option></select>
        <input autoFocus aria-label="Rank amount" type="number" className={inputCls} value={rank} onChange={(e) => setRank(e.target.value)} />
        <select aria-label="Rank units" className={inputCls} value={percent ? 'percent' : 'items'} onChange={(e) => setPercent(e.target.value === 'percent')}><option value="items">Items</option><option value="percent">Percent</option></select>
      </div>}
      {(mode === 'filterVisual' || mode === 'sortVisual') && <div>
        <div className="mb-1 font-semibold">{mode === 'filterVisual' ? 'Filter' : 'Sort'} by Color or Icon</div>
        {data?.visuals.map((visual) => <button key={visualKey(visual)} type="button" className={actionClass} disabled={pending} onClick={() => mode === 'filterVisual' ? void apply({ visual }) : void sort(1, visual)}><VisualSwatch visual={visual} /></button>)}
      </div>}
      <div className="mt-2 flex justify-end gap-1.5">
        {mode !== 'list' && <Btn size="sm" onClick={() => { setMode('list'); setPreset('') }}>Back</Btn>}
        <Btn size="sm" onClick={closeMenu}>Cancel</Btn>
        {mode !== 'filterVisual' && mode !== 'sortVisual' && <Btn size="sm" variant="primary" disabled={!canApply} onClick={ok}>OK</Btn>}
      </div>
    </div>
  )
}

/** Data ▸ Filter (Ctrl+Shift+L): on over the current region, or off. */
export async function toggleFilter() {
  const c = A.ctx()
  if (!c) return
  const meta = c.book.sheetMeta(c.view.sheet)
  const has = meta?.filters.some((f) => f.key === 'sheet')
  const { r, c: col } = c.view.sel.active
  const inTable = c.book.meta.tables.find((t) => t.sheet === c.view.sheet && r >= t.area.r0 && r <= t.area.r1 && col >= t.area.c0 && col <= t.area.c1)
  if (inTable && !has) {
    await A.edit(c, (b) => b.api.setTableOptions(inTable.name, { autoFilter: !inTable.autoFilter }))
    return
  }
  let area: Area | null = null
  if (!has) {
    const sel = c.view.sel.ranges[c.view.sel.ranges.length - 1]
    const reg = sel.r0 === sel.r1 && sel.c0 === sel.c1 ? await currentRegion(c) : sel
    area = { sheet: c.view.sheet, ...reg }
  }
  await A.edit(c, (b) => b.api.toggleAutoFilter(c.view.sheet, area))
}

/** The table at the active cell (for Table Design), or null. */
export function useActiveTable(tab: string, book: Book | undefined) {
  const view = useViews((s) => s.views[tab])
  if (!book || !view) return null
  const { r, c } = view.sel.active
  return book.meta.tables.find((t) => t.sheet === view.sheet && r >= t.area.r0 && r <= t.area.r1 && c >= t.area.c0 && c <= t.area.c1) ?? null
}
