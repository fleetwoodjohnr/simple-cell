// A workbook being edited: the model, the calculation engine, and undoable transactions.
// Every change goes through `transact`, which records how to revert it.

import { dataTableAt, recalcDataTables, removeTablesInTx } from './whatif'
import { Engine } from './engine/engine'
import './engine/functions'
import { FormulaSyntaxError, parseFormula, printFormula, type Node } from './engine/parser'
import { CellError, ERR, MAX_COLS, MAX_ROWS, isError, numberToText, parseNumber, setDateParser, type Area, type Scalar } from './engine/values'
import { Sheet, Workbook, type Cell, type ColInfo, type DefinedName, type RowInfo } from './model/workbook'
import type { Style } from './model/styles'
import { adjustFormula, relocate, shiftArea, transposeRefs, type Shift } from './model/adjust'
import { areaName, cellKey, cellName, colIndex, fromKey, intersect, parseArea, quoteSheet } from './refs'
import { parseInput } from './input'
import { formatValue, isDateFormat } from './numfmt/format'
import { parseDateTime } from './numfmt/dates'
import { CfEvaluator, newRuleId, type CfResult, type CfRule, type CondFormat } from './condfmt'
import { alertFor, isValid, listItems, validationAt, type DataValidation, type DvAlert } from './validation'
import { advancedMatches, advancedOutput, type AdvancedFilterRequest } from './advanced-filter'
import { columnKind, columnValues, hiddenRows, type AutoFilter, type FilterColumn } from './filter'
import { tableCellStyle } from './tablestyle'
import { learn, run as runProgram } from './flashfill'
import { paginate, type PageSetup, type PrintJob } from './print'
import type { SparkView, SparklineGroup } from './sparklines'
import { emptyPivot, newPivotId, pivot, type PivotConfig, type PivotTable } from './pivot'
import type { Value } from './engine/values'
import { chartSig, newChartId, plotNumber, seriesFromRange, type Chart, type ChartData, type ChartType } from './charts'
import { evaluate } from './engine/evaluate'
import type { Link, Note, Table } from './model/workbook'

setDateParser((s) => parseDateTime(s))

interface Change {
  apply(): void
  revert(): void
}

export interface Transaction {
  label: string
  changes: Change[]
  /** Selection to restore on undo/redo (UI state, opaque to the core). */
  selection?: unknown
}

const cloneCell = (c: Cell | undefined): Cell | undefined => (c ? { ...c } : undefined)

export class Tx {
  readonly changes: Change[] = []
  /** Cells whose content changed (the engine is told after the transaction). */
  readonly touched = new Set<number>()
  structural = false
  /** Display changed beyond the edited cells (conditional formats): the client refetches what is on screen. */
  refetch = false
  /** Rows were hidden or shown: SUBTOTAL/AGGREGATE recalculate. */
  rowsShown = false
  namesChanged = new Set<string>()

  constructor(private doc: Doc) {}

  setCell(sheet: number, r: number, c: number, cell: Cell | undefined) {
    const sh = this.doc.wb.sheetById(sheet)
    if (!sh) return
    const before = cloneCell(sh.get(r, c))
    // A cell whose content is replaced is no longer part of a spill.
    const after = cell ? { ...cell } : undefined
    // Data table results are filled in by the engine: their content can't be edited (formatting can), except when
    // rows and columns move (the table moves with them).
    if (!this.structural && sh.dataTables.length && (before?.v !== after?.v || after?.f) && dataTableAt(this.doc, sheet, r, c)) throw new Error('You can’t change part of a data table.')
    if (after && after.spillOf !== undefined && (after.f || after.v !== null)) delete after.spillOf
    const doc = this.doc
    const ch: Change = {
      apply: () => {
        doc.writeCell(sh, r, c, after ? { ...after } : undefined)
      },
      revert: () => {
        doc.writeCell(sh, r, c, before ? { ...before } : undefined)
      }
    }
    ch.apply()
    this.changes.push(ch)
    this.touched.add(cellKey(sheet, r, c))
  }

  /** Change a property of any model object (sheet name, freeze panes, workbook settings…). */
  prop<T extends object, K extends keyof T>(obj: T, key: K, value: T[K]) {
    const before = obj[key]
    if (before === value) return
    const ch: Change = {
      apply: () => {
        obj[key] = value
      },
      revert: () => {
        obj[key] = before
      }
    }
    ch.apply()
    this.changes.push(ch)
  }

  mapSet<K, V>(map: Map<K, V>, key: K, value: V | undefined) {
    const had = map.has(key)
    const before = map.get(key)
    const ch: Change = {
      apply: () => {
        if (value === undefined) map.delete(key)
        else map.set(key, value)
      },
      revert: () => {
        if (had) map.set(key, before as V)
        else map.delete(key)
      }
    }
    ch.apply()
    this.changes.push(ch)
  }

  custom(apply: () => void, revert: () => void) {
    apply()
    this.changes.push({ apply, revert })
  }
}

/** A conditional formatting rule as the UI describes it: formulas as text. */
export type CfSpec = Omit<CfRule, 'id' | 'priority' | 'formulas' | 'carry'> & { formulas?: string[] }

export interface CfListItem {
  id: number
  type: CfRule['type']
  priority: number
  ranges: string
  operator?: string
  text?: string
  rank?: number
  percent?: boolean
  bottom?: boolean
  aboveAverage?: boolean
  timePeriod?: string
  iconSet?: string
  colors?: string[]
  stopIfTrue?: boolean
  dxf?: Style
  formulas?: string[]
}

export type GoToKind = 'blanks' | 'constants' | 'formulas' | 'notes' | 'condFormats' | 'validation' | 'visible' | 'lastCell'

export interface PasteSpecialOptions {
  what: 'all' | 'formulas' | 'values' | 'formats' | 'notes' | 'validation' | 'allExceptBorders' | 'colWidths' | 'formulasNumFmt' | 'valuesNumFmt'
  op?: 'add' | 'subtract' | 'multiply' | 'divide'
  skipBlanks?: boolean
  transpose?: boolean
}

/** A data validation rule as the UI describes it: formulas as text (a list may be "a,b,c"). */
export type DvSpec = Omit<DataValidation, 'ranges' | 'formulas' | 'carry'> & { formulas?: string[] }
export type DvInfo = Omit<DvSpec, never> & { ranges: string; anchor: { r: number; c: number }; items?: string[] }

/** The parts of `a` outside `cut` (up to four rectangles). */
export function subtractArea(a: Area, cut: Area): Area[] {
  if (cut.sheet !== a.sheet || cut.r0 > a.r1 || cut.r1 < a.r0 || cut.c0 > a.c1 || cut.c1 < a.c0) return [a]
  const out: Area[] = []
  if (cut.r0 > a.r0) out.push({ ...a, r1: cut.r0 - 1 })
  if (cut.r1 < a.r1) out.push({ ...a, r0: cut.r1 + 1 })
  const r0 = Math.max(a.r0, cut.r0)
  const r1 = Math.min(a.r1, cut.r1)
  if (cut.c0 > a.c0) out.push({ ...a, r0, r1, c1: cut.c0 - 1 })
  if (cut.c1 < a.c1) out.push({ ...a, r0, r1, c0: cut.c1 + 1 })
  return out
}

export interface ViewCell {
  r: number
  c: number
  /** Displayed text. */
  t: string
  /** Style id. */
  s: number
  /** Value kind: n number, s text, b logical, e error, d date. */
  k: 'n' | 's' | 'b' | 'e' | 'd' | ''
  /** Colour from the number format ([Red]). */
  fc?: string
  /** Formula cell (for the "show formulas" view and error indicators). */
  f?: 1
  /** Part of a spilled array. */
  sp?: 1
  /** Unsupported function: value came from the file. */
  st?: 1
  /** Effective style when conditional formatting changes it (the cell's style with the rule's format on top). */
  x?: Style
  /** Conditional formatting data bar: fraction of the cell width, colour. */
  bar?: { w: number; color: string }
  /** Conditional formatting icon. */
  icon?: { set: string; i: number }
  /** The rule hides the value (data bar or icon only). */
  hide?: 1
  /** A sparkline drawn in the cell. */
  spark?: SparkView
  /** The cell has a note (red corner) or a hyperlink. */
  note?: 1
  link?: 1
}

export class Doc {
  readonly wb: Workbook
  readonly engine: Engine
  undoStack: Transaction[] = []
  redoStack: Transaction[] = []
  /** Bumped on every change, so callers can tell when to refresh. */
  version = 0
  /** Changed cell keys since the last call to `takeChanges`. */
  private changedKeys = new Set<number>()
  structureVersion = 0
  viewVersion = 0

  readonly cf: CfEvaluator

  constructor(wb?: Workbook) {
    this.wb = wb ?? Doc.blank()
    this.engine = new Engine(this.wb)
    this.cf = new CfEvaluator(this.engine, () => this.version)
    if (wb) {
      this.engine.rebuild()
      this.recalc()
    }
  }

  static blank(): Workbook {
    const wb = new Workbook()
    wb.addSheet('Sheet1')
    return wb
  }

  // ---------- low level ----------

  /** Store a cell and keep the engine's dependency graph in step (used by Tx changes). */
  writeCell(sh: Sheet, r: number, c: number, cell: Cell | undefined) {
    const key = cellKey(sh.id, r, c)
    const old = sh.get(r, c)
    if (old?.f) this.engine.unregister(key)
    if (old && this.engine.spills.has(key) && (!cell?.f || cell.f !== old.f)) this.engine.clearSpill(key)
    // Keep spilled-into state if the new cell is still empty.
    if (old?.spillOf !== undefined && cell && !cell.f && cell.v === null && cell.spillOf === undefined) cell.spillOf = old.spillOf
    sh.set(r, c, cell && (cell.v !== null || cell.f || cell.s || cell.spillOf !== undefined || cell.rich) ? cell : undefined)
    if (cell?.f) this.engine.register(sh.id, r, c, cell.f)
    this.engine.touch(sh.id, r, c)
    // An edit inside another formula's spill range blocks (or unblocks) it.
    const spillOf = old?.spillOf ?? cell?.spillOf
    if (spillOf !== undefined) {
      const a = fromKey(spillOf)
      this.engine.touch(a.sheet, a.r, a.c)
    }
    // Anchors showing #SPILL! may now have room.
    for (const k of this.engine.blocked) {
      const a = fromKey(k)
      if (a.sheet === sh.id) this.engine.touch(a.sheet, a.r, a.c)
    }
  }

  transact(label: string, fn: (tx: Tx) => void, selection?: unknown): Transaction | null {
    const tx = new Tx(this)
    try {
      fn(tx)
    } catch (e) {
      // Undo whatever was applied before the failure.
      for (let i = tx.changes.length - 1; i >= 0; i--) tx.changes[i].revert()
      if (tx.structural) this.afterStructure()
      this.recalc()
      throw e
    }
    if (!tx.changes.length) return null
    if (tx.structural) this.afterStructure()
    if (tx.refetch) this.viewVersion++
    if (tx.rowsShown) this.engine.rowsVisibilityChanged()
    for (const n of tx.namesChanged) this.engine.nameChanged(n)
    const t: Transaction = { label, changes: tx.changes, selection }
    this.undoStack.push(t)
    if (this.undoStack.length > 500) this.undoStack.shift() // ponytail: fixed depth; make it a setting if asked
    this.redoStack = []
    this.recalc()
    return t
  }

  undo(): Transaction | null {
    const t = this.undoStack.pop()
    if (!t) return null
    for (let i = t.changes.length - 1; i >= 0; i--) t.changes[i].revert()
    this.afterStructure()
    this.redoStack.push(t)
    this.recalc()
    return t
  }

  redo(): Transaction | null {
    const t = this.redoStack.pop()
    if (!t) return null
    for (const ch of t.changes) ch.apply()
    this.afterStructure()
    this.undoStack.push(t)
    this.recalc()
    return t
  }

  /** After rows/columns moved: rebuild dependency registrations (positions changed). */
  private afterStructure() {
    this.engine.rebuild()
    this.structureVersion++
  }

  recalc(force = false) {
    if (this.wb.calc.mode !== 'manual' || force) this.engine.recalc({ volatile: true })
    this.afterRecalc(force)
  }

  private inTables = false
  /** A data table was added or changed: recalculate the tables even if no cell changed. */
  tablesDirty = false
  /** Collect the changed cells; data tables recalculate when something changed (unless "automatic except tables"). */
  private afterRecalc(force: boolean) {
    const changed = this.engine.takeChanged()
    for (const k of changed) this.changedKeys.add(k)
    if (!this.inTables && (changed.length || force || this.tablesDirty) && (this.wb.calc.mode === 'auto' || force || this.tablesDirty) && this.wb.sheets.some((s) => s.dataTables.length)) {
      this.inTables = true
      this.tablesDirty = false
      try {
        recalcDataTables(this)
      } finally {
        this.inTables = false
      }
      for (const k of this.engine.takeChanged()) this.changedKeys.add(k)
    }
    this.version++
  }

  /** Full recalculation (Ctrl+Alt+F9). */
  recalcAll() {
    this.engine.recalcAll()
    this.afterRecalc(true)
  }

  takeChanges(): number[] {
    const out = [...this.changedKeys]
    this.changedKeys.clear()
    return out
  }

  // ---------- reading ----------

  sheet(id: number): Sheet {
    const s = this.wb.sheetById(id)
    if (!s) throw new Error('No such sheet')
    return s
  }

  value(sheet: number, r: number, c: number): Scalar {
    return this.wb.sheetById(sheet)?.get(r, c)?.v ?? null
  }

  sheetIdByName = (n: string) => this.wb.sheetByName(n)?.id ?? null
  sheetName = (id: number) => this.wb.sheetById(id)?.name ?? null

  parse(text: string, sheet: number, r: number, c: number): Node {
    void sheet
    return parseFormula(text, { row: r, col: c, sheetId: this.sheetIdByName })
  }

  formulaText(sheet: number, r: number, c: number): string | null {
    const f = this.wb.sheetById(sheet)?.get(r, c)?.f
    if (!f) return null
    return '=' + printFormula(f.ast, { row: r, col: c, sheetName: this.sheetName })
  }

  /** What the formula bar shows for a cell. */
  editText(sheet: number, r: number, c: number): string {
    const sh = this.wb.sheetById(sheet)
    const cell = sh?.get(r, c)
    if (!cell || cell.spillOf !== undefined) return cell?.spillOf !== undefined ? (this.formulaText(sheet, fromKey(cell.spillOf).r, fromKey(cell.spillOf).c) ?? '') : ''
    if (cell.f) {
      const t = this.formulaText(sheet, r, c) ?? ''
      return cell.f.array ? `{${t}}` : t
    }
    const v = cell.v
    if (v === null) return ''
    if (typeof v === 'number') {
      const fmt = this.wb.styles.get(cell.s).numFmt
      if (isDateFormat(fmt)) {
        const hasTime = v % 1 !== 0
        const datePart = Math.floor(v) !== 0 || !hasTime
        const code = datePart ? (hasTime ? 'm/d/yyyy h:mm:ss AM/PM' : 'm/d/yyyy') : 'h:mm:ss AM/PM'
        return formatValue(v, code, this.wb.date1904).text
      }
      if (fmt && /%/.test(fmt.split(';')[0])) return numberToText(v * 100) + '%'
      return numberToText(v)
    }
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
    if (v instanceof CellError) return v.code
    const s = this.wb.styles.get(cell.s)
    // Text that would otherwise turn into a number or formula keeps its apostrophe.
    if (s.carry?.quotePrefix || (parseInput(v).value !== v && !/^\s/.test(v))) return "'" + v
    return v
  }

  /** Conditional formatting for a window of a sheet (empty when the sheet has none). */
  condFormatsIn(sheet: number, win: Area): Map<number, CfResult> {
    const sh = this.wb.sheetById(sheet)
    if (!sh?.condFormats.length) return new Map()
    return this.cf.forArea(sh, sh.condFormats, win)
  }

  /** Displayed text and kind for one cell. `chars` is roughly how many characters fit (General format). */
  display(sheet: number, r: number, c: number, chars = 11): ViewCell | null {
    const sh = this.wb.sheetById(sheet)
    const cell = sh?.get(r, c)
    if (!cell) return null
    return this.viewOf(cell, r, c, chars)
  }

  /** View of one cell. `table` is the table style beneath the cell's own formatting; `cf` goes on top. */
  viewOf(cell: Cell, r: number, c: number, chars = 11, cf?: CfResult, table?: Style | null): ViewCell {
    const base = this.wb.styles.get(cell.s)
    const style = cf?.style || table ? { ...table, ...base, ...cf?.style } : base
    const v = cell.v
    const out: ViewCell = { r, c, t: '', s: cell.s ?? 0, k: '' }
    if (cell.f) out.f = 1
    if (cell.spillOf !== undefined) out.sp = 1
    if (cell.f?.unsupported && cell.stale) out.st = 1
    if (table && !cf?.style) out.x = style
    if (cf) {
      if (cf.style || table) out.x = style
      if (cf.bar) out.bar = cf.bar
      if (cf.icon) out.icon = cf.icon
      if (cf.hide) out.hide = 1
    }
    if (v === null) return out
    const fmt = formatValue(v, style.numFmt, this.wb.date1904, chars)
    out.t = fmt.text
    if (fmt.color) out.fc = fmt.color
    out.k = typeof v === 'number' ? (fmt.isDate ? 'd' : 'n') : typeof v === 'string' ? 's' : typeof v === 'boolean' ? 'b' : 'e'
    return out
  }

  // ---------- editing ----------

  /** Enter what the user typed into one cell (Enter in the cell or formula bar). */
  input(sheet: number, r: number, c: number, text: string, opts: { array?: Area } = {}) {
    return this.transact('Typing', (tx) => this.inputTx(tx, sheet, r, c, text, opts))
  }

  inputTx(tx: Tx, sheet: number, r: number, c: number, text: string, opts: { array?: Area } = {}) {
    const sh = this.sheet(sheet)
    const old = sh.get(r, c)
    const p = parseInput(text, this.wb.date1904)
    let s = old?.s
    if (p.formula) {
      let ast: Node
      try {
        ast = this.parse(p.formula, sheet, r, c)
      } catch (e) {
        if (e instanceof FormulaSyntaxError) throw e
        throw new FormulaSyntaxError(String(e), 0)
      }
      if (opts.array) {
        // Legacy array formula (Ctrl+Shift+Enter): one formula over the whole area.
        for (let rr = opts.array.r0; rr <= opts.array.r1; rr++)
          for (let cc = opts.array.c0; cc <= opts.array.c1; cc++) if (rr !== r || cc !== c) tx.setCell(sheet, rr, cc, sh.get(rr, cc)?.s ? { v: null, s: sh.get(rr, cc)!.s } : undefined)
        tx.setCell(sheet, opts.array.r0, opts.array.c0, { v: 0, f: { ast, array: opts.array }, s })
        return
      }
      tx.setCell(sheet, r, c, { v: 0, f: { ast }, s })
      return
    }
    if (p.format && !this.wb.styles.get(s).numFmt) s = this.wb.styles.derive(s, { numFmt: p.format })
    if (p.quoted) s = this.wb.styles.derive(s, { carry: { ...(this.wb.styles.get(s).carry ?? {}), quotePrefix: true } })
    else if (this.wb.styles.get(s).carry?.quotePrefix && typeof p.value !== 'string') s = this.wb.styles.derive(s, { carry: undefined })
    tx.setCell(sheet, r, c, p.value === null && !s ? undefined : { v: p.value ?? null, s })
    // Typing over a table's header cell renames the column.
    const t = this.wb.tableAt(sheet, r, c)
    if (t?.headerRow && r === t.area.r0) {
      const i = c - t.area.c0
      const typed = (this.display(sheet, r, c)?.t ?? '').trim() || `Column${i + 1}`
      let name = typed
      for (let k = 2; t.columns.some((x, j) => j !== i && x.name.toLowerCase() === name.toLowerCase()); k++) name = `${typed}${k}`
      if (name !== t.columns[i].name) {
        tx.prop(t, 'columns', t.columns.map((x, j) => (j === i ? { ...x, name } : x)))
        if (name !== typed) tx.setCell(sheet, r, c, { v: name, s })
        this.engine.tableChanged(t.name)
      }
    }
  }

  /** Clear contents, formats or both from areas (Delete key clears contents). */
  clear(areas: Area[], what: 'contents' | 'formats' | 'all' = 'contents') {
    return this.transact(what === 'contents' ? 'Clear contents' : what === 'formats' ? 'Clear formats' : 'Clear', (tx) => {
      // A whole data table can be cleared (it goes with its cells); part of one can't.
      if (what !== 'formats') for (const a of areas) removeTablesInTx(this, tx, a.sheet, areas.filter((b) => b.sheet === a.sheet))
      for (const a of areas) {
        const sh = this.sheet(a.sheet)
        const cells: [number, number, Cell][] = []
        sh.forEachIn(a, (r, c, cell) => cells.push([r, c, cell]))
        for (const [r, c, cell] of cells) {
          if (cell.spillOf !== undefined && !cell.f && what === 'contents') continue
          if (what === 'contents') tx.setCell(a.sheet, r, c, cell.s ? { v: null, s: cell.s } : undefined)
          else if (what === 'formats') tx.setCell(a.sheet, r, c, { ...cell, s: undefined })
          else tx.setCell(a.sheet, r, c, undefined)
        }
        // Clear All also removes notes and hyperlinks.
        if (what === 'all')
          for (const m of [sh.notes, sh.links] as Map<number, unknown>[])
            for (const k of [...m.keys()]) {
              const r = Math.floor(k / 16384)
              const c = k % 16384
              if (r >= a.r0 && r <= a.r1 && c >= a.c0 && c <= a.c1) tx.mapSet(m, k, undefined)
            }
      }
    })
  }

  /** Insert Cells: shift the cells at and beyond the area down or right (Ctrl+Plus). */
  insertCells(area: Area, dir: 'down' | 'right') {
    const isRow = dir === 'down'
    const s: Shift = { sheet: area.sheet, axis: isRow ? 'row' : 'col', at: isRow ? area.r0 : area.c0, count: isRow ? area.r1 - area.r0 + 1 : area.c1 - area.c0 + 1, span: isRow ? [area.c0, area.c1] : [area.r0, area.r1] }
    return this.transact('Insert cells', (tx) => this.shiftTx(tx, s))
  }

  /** Delete Cells: remove the area and shift the cells beyond it up or left (Ctrl+Minus). */
  deleteCells(area: Area, dir: 'up' | 'left') {
    const isRow = dir === 'up'
    const s: Shift = { sheet: area.sheet, axis: isRow ? 'row' : 'col', at: isRow ? area.r0 : area.c0, count: -(isRow ? area.r1 - area.r0 + 1 : area.c1 - area.c0 + 1), span: isRow ? [area.c0, area.c1] : [area.r0, area.r1] }
    return this.transact('Delete cells', (tx) => this.shiftTx(tx, s))
  }

  /**
   * Go To Special: the cells of a kind within `within` (the used range when it is a single cell), as row runs.
   * Types filter constants and formulas by value: n numbers, t text, l logicals, e errors.
   */
  goToSpecial(sheet: number, within: Area[], kind: GoToKind, types = 'ntle'): Area[] {
    const sh = this.sheet(sheet)
    const u = sh.used()
    if (kind === 'lastCell') return u.r < 0 ? [{ sheet, r0: 0, c0: 0, r1: 0, c1: 0 }] : [{ sheet, r0: u.r, c0: u.c, r1: u.r, c1: u.c }]
    const single = within.length === 1 && within[0].r0 === within[0].r1 && within[0].c0 === within[0].c1
    const areas = single ? [{ sheet, r0: 0, c0: 0, r1: Math.max(0, u.r), c1: Math.max(0, u.c) }] : within.map((a) => ({ ...a, r1: Math.min(a.r1, Math.max(u.r, a.r0)), c1: Math.min(a.c1, Math.max(u.c, a.c0)) }))
    const typeOf = (v: Scalar) => (typeof v === 'number' ? 'n' : typeof v === 'string' ? 't' : typeof v === 'boolean' ? 'l' : v instanceof CellError ? 'e' : '')
    const hiddenRow = (r: number) => !!sh.rowInfo.get(r)?.hidden || sh.rowInfo.get(r)?.height === 0
    const hiddenCol = (c: number) => !!sh.cols.get(c)?.hidden || sh.cols.get(c)?.width === 0
    const test = (r: number, c: number): boolean => {
      const cell = sh.get(r, c)
      switch (kind) {
        case 'blanks':
          return !cell || (cell.v === null && !cell.f) || cell.v === ''
        case 'constants':
          return !!cell && !cell.f && cell.spillOf === undefined && cell.v !== null && types.includes(typeOf(cell.v))
        case 'formulas':
          return !!cell && (!!cell.f || cell.spillOf !== undefined) && types.includes(typeOf(cell.v))
        case 'notes':
          return sh.notes.has(r * 16384 + c)
        case 'condFormats':
          return sh.condFormats.some((b) => b.ranges.some((a) => r >= a.r0 && r <= a.r1 && c >= a.c0 && c <= a.c1))
        case 'validation':
          return !!validationAt(sh, r, c)
        case 'visible':
          return !hiddenRow(r) && !hiddenCol(c)
      }
    }
    const out: Area[] = []
    let cells = 0
    for (const a of areas)
      for (let r = a.r0; r <= a.r1; r++) {
        // Sparse kinds skip rows without content quickly.
        if ((kind === 'constants' || kind === 'formulas') && !sh.rows.get(r)?.size) continue
        let start = -1
        for (let c = a.c0; c <= a.c1 + 1; c++) {
          const ok = c <= a.c1 && test(r, c)
          if (ok && start < 0) start = c
          if (!ok && start >= 0) {
            const prev = out[out.length - 1]
            // Join with the run above when it spans the same columns.
            if (prev && prev.r1 === r - 1 && prev.c0 === start && prev.c1 === c - 1) prev.r1 = r
            else out.push({ sheet, r0: r, c0: start, r1: r, c1: c - 1 })
            cells += c - start
            start = -1
          }
        }
        if (out.length > 5000 || cells > 2_000_000) throw new Error('Too many cells match to select them all.')
      }
    if (!out.length) throw new Error('No cells were found.')
    return out
  }

  /**
   * Flash Fill (Ctrl+E) for the column of (r, c): learns from the column's filled cells, using the neighbouring
   * columns of the same rows as inputs, and fills the empty cells. Returns how many cells it filled.
   */
  flashFill(sheet: number, r: number, c: number): number {
    const sh = this.sheet(sheet)
    const has = (rr: number, cc: number) => {
      const v = sh.get(rr, cc)?.v
      return v !== null && v !== undefined && v !== ''
    }
    const text = (rr: number, cc: number) => this.display(sheet, rr, cc)?.t ?? ''
    // Input columns: the filled columns next to this one (on this row or the one above).
    const filled = (cc: number) => has(r, cc) || (r > 0 && has(r - 1, cc))
    const srcCols: number[] = []
    for (let cc = c - 1; cc >= 0 && filled(cc) && srcCols.length < 8; cc--) srcCols.unshift(cc)
    for (let cc = c + 1; cc < MAX_COLS && filled(cc) && srcCols.length < 16; cc++) srcCols.push(cc)
    if (!srcCols.length) throw new Error('Flash Fill needs data next to this column to learn from.')
    const rowHas = (rr: number) => srcCols.some((cc) => has(rr, cc))
    let r0 = r
    while (r0 > 0 && rowHas(r0 - 1)) r0--
    let r1 = r
    while (r1 < MAX_ROWS - 1 && rowHas(r1 + 1)) r1++
    // The first row is a header when its cell in this column is text and the inputs below are not like it.
    const examples: { inputs: string[]; output: string; r: number }[] = []
    for (let rr = r0; rr <= r1; rr++) if (has(rr, c)) examples.push({ r: rr, inputs: srcCols.map((cc) => text(rr, cc)), output: text(rr, c) })
    if (!examples.length) throw new Error('Type an example of the result in this column first, then press Ctrl+E.')
    let prog = learn(examples)
    let start = r0
    if (!prog && examples.length > 1 && examples[0].r === r0) {
      prog = learn(examples.slice(1))
      start = r0 + 1
    }
    if (!prog) throw new Error('Flash Fill couldn’t find a pattern. Type another example or two and try again.')
    const todo: { r: number; v: string }[] = []
    for (let rr = start; rr <= r1; rr++) {
      if (has(rr, c) || !rowHas(rr)) continue
      const v = runProgram(prog, srcCols.map((cc) => text(rr, cc)))
      if (v !== null && v !== '') todo.push({ r: rr, v })
    }
    if (!todo.length) throw new Error('There are no empty cells in this column to fill.')
    this.transact('Flash Fill', (tx) => {
      for (const t of todo) this.inputTx(tx, sheet, t.r, c, "'" + t.v)
    })
    return todo.length
  }

  // ---------- macros ----------

  /** Replace the workbook's macros (the editor saves them all at once). */
  setMacros(list: { name: string; code: string }[]) {
    return this.transact('Macros', (tx) => tx.prop(this.wb, 'macros', list.map((m) => ({ name: m.name, code: m.code }))))
  }

  // ---------- PivotTables ----------

  /** The source of a PivotTable: header names (made unique) and records. */
  pivotSource(sheet: number, source: string): { header: string[]; records: Scalar[][]; formats: (string | undefined)[] } {
    let v: Value
    try {
      v = evaluate(this.engine.parseAt(source, sheet, 0, 0), this.engine.contextAt(sheet, 0, 0))
    } catch {
      throw new Error(`The PivotTable source “${source}” isn’t a valid reference.`)
    }
    if (!v || typeof v !== 'object' || !('kind' in v) || v.kind !== 'ref' || !v.areas.length) throw new Error(`The PivotTable source “${source}” isn’t a range.`)
    const a = v.areas[0]
    const sh = this.wb.sheetById(a.sheet)!
    this.engine.ensure(a)
    const u = sh.used()
    const r1 = Math.min(a.r1, u.r)
    const header: string[] = []
    for (let c = a.c0; c <= a.c1; c++) {
      let name = (this.display(a.sheet, a.r0, c)?.t ?? '').trim()
      if (!name) throw new Error('Every column of the PivotTable source needs a heading in its first row.')
      for (let k = 2; header.includes(name); k++) name = `${name}${k}`
      header.push(name)
    }
    const records: Scalar[][] = []
    for (let r = a.r0 + 1; r <= r1; r++) {
      const rec: Scalar[] = []
      let any = false
      for (let c = a.c0; c <= a.c1; c++) {
        const x = sh.get(r, c)?.v ?? null
        if (x !== null && x !== '') any = true
        rec.push(x)
      }
      if (any) records.push(rec)
    }
    const formats = header.map((_, i) => this.wb.styles.get(sh.get(a.r0 + 1, a.c0 + i)?.s).numFmt)
    return { header, records, formats }
  }

  /** Write a PivotTable's output (clearing what it wrote last time). Refuses to overwrite other data, as Excel does. */
  private renderPivotTx(tx: Tx, sheet: number, p: PivotTable): PivotTable {
    const sh = this.sheet(sheet)
    const src = this.pivotSource(sheet, p.source)
    const out = pivot(src.header, src.records, p.config, this.wb.date1904)
    const rows = out.cells.length ? out.cells : [[{ v: p.name, kind: 'header' as const }]]
    const width = Math.max(1, ...rows.map((r) => r.length))
    const area = { r0: p.at.r, c0: p.at.c, r1: p.at.r + rows.length - 1, c1: p.at.c + width - 1 }
    const old = p.area
    const own = (r: number, c: number) => !!old && r >= old.r0 && r <= old.r1 && c >= old.c0 && c <= old.c1
    for (let r = area.r0; r <= area.r1; r++)
      for (let c = area.c0; c <= area.c1; c++) {
        const cell = sh.get(r, c)
        if (cell && (cell.v !== null || cell.f) && !own(r, c)) throw new Error(`There’s already data in ${cellName(r, c)}. Move it, or put the PivotTable somewhere else.`)
      }
    if (old) for (let r = old.r0; r <= old.r1; r++) for (let c = old.c0; c <= old.c1; c++) if (sh.get(r, c)) tx.setCell(sheet, r, c, undefined)
    const fieldFmt = (name: string) => src.formats[src.header.indexOf(name)]
    const vals = p.config.values
    const header = this.wb.styles.intern({ bold: true, fill: '#DDEBF7', borderBottom: { style: 'thin', color: '#9BC2E6' } })
    const bold = this.wb.styles.intern({ bold: true })
    const grand = (fmt?: string) => this.wb.styles.intern({ bold: true, borderTop: { style: 'thin', color: '#9BC2E6' }, ...(fmt ? { numFmt: fmt } : {}) })
    rows.forEach((row, i) =>
      row.forEach((pc, j) => {
        if (pc.v === null && pc.kind !== 'value') return
        // Value cells take their field's number format (percentages for Show Values As).
        const colVal = vals.length === 1 ? vals[0] : vals[(j - Math.max(1, p.config.rows.length)) % Math.max(1, vals.length)]
        const fmt = pc.fmt ?? (colVal && colVal.agg !== 'count' && colVal.agg !== 'countNums' ? fieldFmt(colVal.field) : undefined)
        const s = pc.kind === 'header' || pc.kind === 'colLabel' || pc.kind === 'filter' ? header : pc.kind === 'grand' || pc.kind === 'grandLabel' ? grand(pc.kind === 'grand' ? fmt : undefined) : pc.kind === 'subtotal' ? (fmt ? this.wb.styles.intern({ bold: true, numFmt: fmt }) : bold) : fmt ? this.wb.styles.intern({ numFmt: fmt }) : undefined
        if (pc.v === null && !s) return
        tx.setCell(sheet, p.at.r + i, p.at.c + j, { v: pc.v, ...(s ? { s } : {}) })
      })
    )
    // Autofit the columns on update, as Excel does by default (widening only).
    // ponytail: text width estimated from character counts; the grid's autofit measures fonts exactly.
    for (let j = 0; j < width; j++) {
      let want = 0
      for (const row of rows) {
        const pc = row[j]
        if (!pc || pc.v === null || pc.v === '') continue
        const text = typeof pc.v === 'number' ? String(Math.round(pc.v * 100) / 100) : String(pc.v instanceof CellError ? pc.v.code : pc.v)
        want = Math.max(want, Math.ceil(text.length * (pc.kind === 'value' ? 7 : 7.6)) + 14)
      }
      const c = p.at.c + j
      if (want > sh.colWidth(c)) tx.mapSet(sh.cols, c, { ...(sh.cols.get(c) ?? {}), width: Math.min(320, want) })
    }
    return { ...p, area }
  }

  /** Insert ▸ PivotTable: an empty PivotTable for `source` at (r, c) of `sheet`, or on a new sheet. */
  createPivot(sourceSheet: number, source: Area, dest: { sheet: number; r: number; c: number } | null): { sheet: number; id: number } {
    const q = quoteSheet(this.sheetName(source.sheet) ?? '')
    const ref = `${q}!${areaName(source).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`
    this.pivotSource(sourceSheet, ref) // checks the headings
    let n = 1
    while (this.wb.sheets.some((s) => s.pivots.some((p) => p.name === `PivotTable${n}`))) n++
    let target = dest
    let result = { sheet: 0, id: 0 }
    this.transact('Insert PivotTable', (tx) => {
      tx.refetch = true
      if (!target) {
        // A new sheet, before the source sheet (as Excel does).
        const sh = this.wb.createSheet(this.wb.uniqueSheetName('Sheet'))
        const at = Math.max(0, this.wb.sheetIndex(sourceSheet))
        tx.custom(
          () => this.wb.sheets.splice(at, 0, sh),
          () => this.wb.sheets.splice(this.wb.sheetIndex(sh.id), 1)
        )
        tx.structural = true
        target = { sheet: sh.id, r: 2, c: 0 }
      }
      const sh = this.sheet(target.sheet)
      const p: PivotTable = { id: newPivotId(), name: `PivotTable${n}`, source: ref, at: { r: target.r, c: target.c }, config: emptyPivot() }
      const done = this.renderPivotTx(tx, target.sheet, p)
      tx.prop(sh, 'pivots', [...sh.pivots, done])
      result = { sheet: target.sheet, id: p.id }
    })
    return result
  }

  setPivotConfig(sheet: number, id: number, config: PivotConfig) {
    const sh = this.sheet(sheet)
    const p = sh.pivots.find((x) => x.id === id)
    if (!p) throw new Error('That PivotTable is no longer there.')
    return this.transact('PivotTable layout', (tx) => {
      tx.refetch = true
      const done = this.renderPivotTx(tx, sheet, { ...p, config })
      tx.prop(sh, 'pivots', sh.pivots.map((x) => (x.id === id ? done : x)))
    })
  }

  /** Refresh (one PivotTable, or all in the workbook): read the source again. */
  refreshPivots(sheet?: number, id?: number) {
    return this.transact('Refresh', (tx) => {
      tx.refetch = true
      for (const sh of this.wb.sheets) {
        if (sheet !== undefined && sh.id !== sheet) continue
        if (!sh.pivots.length) continue
        tx.prop(sh, 'pivots', sh.pivots.map((p) => (id === undefined || p.id === id ? this.renderPivotTx(tx, sh.id, p) : p)))
      }
    })
  }

  deletePivot(sheet: number, id: number) {
    const sh = this.sheet(sheet)
    const p = sh.pivots.find((x) => x.id === id)
    if (!p) return null
    return this.transact('Delete PivotTable', (tx) => {
      tx.refetch = true
      if (p.area) for (let r = p.area.r0; r <= p.area.r1; r++) for (let c = p.area.c0; c <= p.area.c1; c++) if (sh.get(r, c)) tx.setCell(sheet, r, c, undefined)
      tx.prop(sh, 'pivots', sh.pivots.filter((x) => x.id !== id))
    })
  }

  /** The PivotTable whose output covers (r, c), with its fields and their items (for the field list). */
  pivotAt(sheet: number, r: number, c: number) {
    const p = this.sheet(sheet).pivots.find((x) => x.area && r >= x.area.r0 && r <= x.area.r1 && c >= x.area.c0 && c <= x.area.c1)
    if (!p) return null
    const src = this.pivotSource(sheet, p.source)
    const items = pivot(src.header, src.records, emptyPivot(), this.wb.date1904).items
    const numeric = src.header.map((_, i) => src.records.some((rec) => typeof rec[i] === 'number') && src.records.every((rec) => rec[i] === null || typeof rec[i] === 'number'))
    const dates = src.header.map((_, i) => numeric[i] && !!src.formats[i] && isDateFormat(src.formats[i]!))
    const { carry: _c, ...rest } = p
    void _c
    return { ...rest, fields: src.header, numeric, dates, items }
  }

  // ---------- sparklines ----------

  /**
   * Insert ▸ Sparklines: one sparkline per location cell, each plotting the matching row (or column) of the data
   * range — a column of locations takes the data's rows, a row of locations its columns.
   */
  addSparklines(sheet: number, type: SparklineGroup['type'], data: Area, location: Area) {
    const sh = this.sheet(sheet)
    const n = (location.r1 - location.r0 + 1) * (location.c1 - location.c0 + 1)
    const rows = data.r1 - data.r0 + 1
    const cols = data.c1 - data.c0 + 1
    const byRow = location.c0 === location.c1 ? rows === n || n === 1 : !(cols === n)
    if (location.r0 !== location.r1 && location.c0 !== location.c1) throw new Error('The location must be a single row or column of cells.')
    if (n > 1 && (byRow ? rows : cols) !== n) throw new Error('The data range doesn’t match the location: give one row (or column) of data for each sparkline.')
    const q = quoteSheet(this.sheetName(data.sheet) ?? sh.name)
    const abs = (r0: number, c0: number, r1: number, c1: number) => `${q}!${areaName({ r0, c0, r1, c1 }).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`
    const items: SparklineGroup['items'] = []
    let i = 0
    for (let r = location.r0; r <= location.r1; r++)
      for (let c = location.c0; c <= location.c1; c++, i++) {
        const ref = n === 1 ? abs(data.r0, data.c0, data.r1, data.c1) : byRow ? abs(data.r0 + i, data.c0, data.r0 + i, data.c1) : abs(data.r0, data.c0 + i, data.r1, data.c0 + i)
        items.push({ r, c, ref })
      }
    const at = new Set(items.map((x) => x.r * 16384 + x.c))
    const group: SparklineGroup = { type, color: type === 'line' ? '#376092' : '#4472C4', negColor: '#C00000', items, ...(type === 'stacked' ? { negative: true } : {}) }
    return this.transact('Sparklines', (tx) => {
      tx.refetch = true
      const others = sh.sparklines.map((g) => ({ ...g, items: g.items.filter((x) => !at.has(x.r * 16384 + x.c)) })).filter((g) => g.items.length)
      tx.prop(sh, 'sparklines', [...others, group])
    })
  }

  /** Clear the sparklines in the areas. */
  clearSparklines(sheet: number, areas: Area[]) {
    const sh = this.sheet(sheet)
    const inside = (r: number, c: number) => areas.some((a) => r >= a.r0 && r <= a.r1 && c >= a.c0 && c <= a.c1)
    return this.transact('Clear sparklines', (tx) => {
      tx.refetch = true
      tx.prop(sh, 'sparklines', sh.sparklines.map((g) => ({ ...g, items: g.items.filter((x) => !inside(x.r, x.c)) })).filter((g) => g.items.length))
    })
  }

  /** Sparklines drawn in a window of the sheet, with their values. */
  sparklinesIn(sheet: number, win: Area): Map<number, SparkView> {
    const out = new Map<number, SparkView>()
    const sh = this.sheet(sheet)
    for (const g of sh.sparklines)
      for (const it of g.items) {
        if (it.r < win.r0 || it.r > win.r1 || it.c < win.c0 || it.c > win.c1) continue
        const values = this.refValues(sheet, it.ref).map((v) => plotNumber(v))
        const { items: _i, carry: _c, lineWeight: _l, ...look } = g
        void _i
        void _c
        void _l
        out.set(it.r * 16384 + it.c, { ...look, values })
      }
    return out
  }

  /** The values of a reference (formula text without "="), cell by cell; hidden cells are skipped. */
  private refValues(sheet: number, f: string): Scalar[] {
    try {
      const v = evaluate(this.engine.parseAt(f, sheet, 0, 0), this.engine.contextAt(sheet, 0, 0))
      if (!v || typeof v !== 'object' || !('kind' in v) || v.kind !== 'ref') return []
      const out: Scalar[] = []
      for (const a of v.areas) {
        const sh = this.wb.sheetById(a.sheet)
        if (!sh) continue
        this.engine.ensure(a)
        for (let r = a.r0; r <= a.r1 && out.length < 10_000; r++)
          for (let c = a.c0; c <= a.c1; c++) if (!sh.rowInfo.get(r)?.hidden && !sh.cols.get(c)?.hidden) out.push(sh.get(r, c)?.v ?? null)
      }
      return out
    } catch {
      return []
    }
  }

  // ---------- charts ----------

  /** Insert a chart of a range (Insert ▸ Chart, Alt+F1): Excel's choice of series, placed beside the data. */
  addChartFromRange(sheet: number, area: Area, type: ChartType = 'column'): number {
    const sh = this.sheet(sheet)
    const text = (r: number, c: number) => this.display(sheet, r, c)?.t ?? ''
    const isNum = (r: number, c: number) => typeof sh.get(r, c)?.v === 'number'
    let numbers = false
    sh.forEachIn(area, (_r, _c, cell) => {
      if (typeof cell.v === 'number') numbers = true
    })
    const series = numbers ? seriesFromRange(area, sh.name, text, isNum) : []
    if (!series.length) throw new Error('Select the data to chart first: a range with numbers.')
    // About 480 × 288 px, starting two columns right of the data.
    const c0 = area.c1 + 2
    let c1 = c0
    for (let w = 0; w < 480 && c1 < MAX_COLS - 1; c1++) w += sh.colWidth(c1) || 0
    let r1 = area.r0
    for (let h = 0; h < 288 && r1 < MAX_ROWS - 1; r1++) h += sh.rowHeight(r1) || 0
    const chart: Chart = { id: newChartId(), type, grouping: 'clustered', series, legend: series.length > 1 || type === 'pie' || type === 'doughnut' ? 'right' : 'none', anchor: { r0: area.r0, c0, dx0: 0, dy0: 0, r1, c1, dx1: 0, dy1: 0 } }
    this.transact('Insert chart', (tx) => tx.prop(sh, 'charts', [...sh.charts, chart]))
    return chart.id
  }

  updateChart(sheet: number, id: number, patch: Partial<Omit<Chart, 'id'>>) {
    const sh = this.sheet(sheet)
    if (!sh.charts.some((c) => c.id === id)) throw new Error('That chart is no longer there.')
    // Values and categories must be references (a union of ranges is fine); names may also be text in quotes.
    const isRef = (n: Node): boolean => n.t === 'ref' || (n.t === 'bin' && n.op === ',' && isRef(n.a) && isRef(n.b))
    for (const s of patch.series ?? [])
      for (const [f, what] of [[s.val, 'values'], [s.cat, 'categories'], [s.name, 'name']] as const) {
        if (!f || (what === 'name' && /^".*"$/.test(f.trim()))) continue
        let ok = false
        try {
          ok = isRef(this.engine.parseAt(f, sheet, 0, 0))
        } catch {
          ok = false
        }
        if (!ok) throw new Error(`The series ${what} “${f}” isn’t a reference such as Sheet1!$B$2:$B$10.`)
      }
    return this.transact(patch.anchor && Object.keys(patch).length === 1 ? 'Move chart' : 'Chart', (tx) => tx.prop(sh, 'charts', sh.charts.map((c) => (c.id === id ? { ...c, ...patch } : c))))
  }

  deleteChart(sheet: number, id: number) {
    const sh = this.sheet(sheet)
    return this.transact('Delete chart', (tx) => tx.prop(sh, 'charts', sh.charts.filter((c) => c.id !== id)))
  }

  /** The values a chart plots: categories as shown, series values as numbers (gaps for text and blanks). */
  chartData(sheet: number, id: number): ChartData | null {
    const chart = this.sheet(sheet).charts.find((c) => c.id === id)
    if (!chart) return null
    const cells = (f: string | undefined): { v: Scalar; t: string }[] => {
      if (!f) return []
      try {
        const ast = this.engine.parseAt(f, sheet, 0, 0)
        const v = evaluate(ast, this.engine.contextAt(sheet, 0, 0))
        if (v && typeof v === 'object' && 'kind' in v && v.kind === 'ref') {
          const out: { v: Scalar; t: string }[] = []
          for (const a of v.areas) {
            const sh = this.wb.sheetById(a.sheet)
            if (!sh) continue
            this.engine.ensure(a)
            // ponytail: a chart plots at most 10,000 points per series.
            for (let r = a.r0; r <= a.r1 && out.length < 10_000; r++)
              for (let c = a.c0; c <= a.c1; c++) {
                if (sh.rowInfo.get(r)?.hidden || sh.cols.get(c)?.hidden) continue // hidden cells aren't plotted (Excel's default)
                out.push({ v: sh.get(r, c)?.v ?? null, t: this.display(a.sheet, r, c)?.t ?? '' })
              }
          }
          return out
        }
        const s = v && typeof v === 'object' && 'kind' in v ? null : (v as Scalar)
        return [{ v: s, t: s === null ? '' : String(s instanceof CellError ? s.code : s) }]
      } catch {
        return []
      }
    }
    const first = chart.series[0]
    const catCells = cells(first?.cat)
    const n = Math.max(0, ...chart.series.map((s) => cells(s.val).length))
    const categories = catCells.length ? catCells.map((x) => x.t) : Array.from({ length: n }, (_, i) => String(i + 1))
    return {
      categories,
      series: chart.series.map((s, i) => {
        const name = s.name ? cells(s.name).map((x) => x.t).join(' ') : `Series${i + 1}`
        const values = cells(s.val).map((x) => plotNumber(x.v))
        const out: ChartData['series'][number] = { name, values }
        if (chart.type === 'scatter') out.x = cells(s.cat).map((x) => plotNumber(x.v))
        if (s.color) out.color = s.color
        return out
      })
    }
  }

  // ---------- printing ----------

  /** The sheet's print area (_xlnm.Print_Area) and print titles (_xlnm.Print_Titles), if set. */
  printNames(sheet: number): { area: Area | null; titles: { rows?: [number, number]; cols?: [number, number] } } {
    const sh = this.sheet(sheet)
    const named = (n: string) => this.wb.names.find((x) => x.name.toLowerCase() === n && x.scope === sheet)?.text ?? ''
    const parts = (t: string) => t.split(',').map((p) => p.replace(/^.*!/, '').replace(/\$/g, '').trim()).filter(Boolean)
    const area = parts(named('_xlnm.print_area')).map((p) => parseArea(p, sheet)).find((a) => !!a) ?? null
    const titles: { rows?: [number, number]; cols?: [number, number] } = {}
    for (const p of parts(named('_xlnm.print_titles'))) {
      const rm = /^(\d+):(\d+)$/.exec(p)
      const cm = /^([A-Z]+):([A-Z]+)$/i.exec(p)
      if (rm) titles.rows = [Number(rm[1]) - 1, Number(rm[2]) - 1]
      if (cm) titles.cols = [colIndex(cm[1].toUpperCase()), colIndex(cm[2].toUpperCase())]
    }
    void sh
    return { area, titles }
  }

  /** Pages to print for a sheet: its print area (or `area`, or the used range), with its page setup. */
  printJob(sheet: number, area?: Area): PrintJob | null {
    const sh = this.sheet(sheet)
    const names = this.printNames(sheet)
    const u = sh.used()
    let a = area ?? names.area
    if (!a) {
      // The used range, grown to take in the charts (as Excel prints them).
      const r1 = Math.max(u.r, ...sh.charts.map((c) => c.anchor.r1))
      const c1 = Math.max(u.c, ...sh.charts.map((c) => c.anchor.c1))
      if (r1 < 0) return null
      a = { sheet, r0: 0, c0: 0, r1, c1: Math.max(0, c1) }
    }
    return paginate(sh, sh.pageSetup, a, names.titles)
  }

  setPageSetup(sheet: number, patch: Partial<PageSetup>) {
    const sh = this.sheet(sheet)
    return this.transact('Page setup', (tx) => tx.prop(sh, 'pageSetup', { ...sh.pageSetup, ...patch, margins: { ...sh.pageSetup.margins, ...(patch.margins ?? {}) } }))
  }

  /** Set or clear (null) the print area or print titles (sheet-scoped built-in names). */
  setPrintName(sheet: number, which: 'area' | 'titles', text: string | null) {
    const name = which === 'area' ? '_xlnm.Print_Area' : '_xlnm.Print_Titles'
    const sn = quoteSheet(this.sheet(sheet).name)
    const full = text === null ? null : text.split(',').map((p) => `${sn}!${p.trim().replace(/^.*!/, '')}`).join(',')
    return this.transact(which === 'area' ? 'Print area' : 'Print titles', (tx) => {
      const others = this.wb.names.filter((n) => !(n.name.toLowerCase() === name.toLowerCase() && n.scope === sheet))
      tx.prop(this.wb, 'names', full === null ? others : [...others, { name, scope: sheet, text: full }])
    })
  }

  // ---------- grouping and outline ----------

  /** Group (delta 1) or ungroup (-1) rows or columns from..to; Excel allows 8 levels. */
  group(sheet: number, axis: 'row' | 'col', from: number, to: number, delta: 1 | -1) {
    const sh = this.sheet(sheet)
    const map = (axis === 'row' ? sh.rowInfo : sh.cols) as Map<number, RowInfo | ColInfo>
    if (to - from > 100_000) throw new Error('Group fewer rows or columns at a time.')
    if (delta > 0 && [...range(from, to)].some((i) => (map.get(i)?.outline ?? 0) >= 7)) throw new Error('Excel allows at most eight outline levels.')
    return this.transact(delta > 0 ? 'Group' : 'Ungroup', (tx) => {
      for (let i = from; i <= to; i++) {
        const cur = map.get(i) ?? {}
        const level = Math.max(0, (cur.outline ?? 0) + delta)
        // Ungrouping shows rows the group had hidden.
        const next = { ...cur, outline: level || undefined, ...(delta < 0 && level === 0 && cur.hidden && !(cur as RowInfo).filtered ? { hidden: undefined } : {}) }
        tx.mapSet(map, i, cleanInfo(next))
      }
      if (axis === 'row') tx.rowsShown = true
    })
  }

  /** Hide (collapse) or show (expand) an outline group; the summary row/column after it gets the +/− state. */
  showDetail(sheet: number, axis: 'row' | 'col', from: number, to: number, show: boolean) {
    const sh = this.sheet(sheet)
    const map = (axis === 'row' ? sh.rowInfo : sh.cols) as Map<number, RowInfo | ColInfo>
    return this.transact(show ? 'Show detail' : 'Hide detail', (tx) => {
      const level = Math.min(...[...range(from, to)].map((i) => map.get(i)?.outline ?? 0))
      for (let i = from; i <= to; i++) {
        const cur = map.get(i) ?? {}
        if (show) {
          // Inner groups that are still collapsed stay hidden.
          const innerCollapsed = (cur.outline ?? 0) > level && this.insideCollapsed(map, i, level)
          if (!innerCollapsed) {
            const filtered = axis === 'row' && (cur as RowInfo).filtered
            tx.mapSet(map, i, cleanInfo({ ...cur, hidden: filtered || undefined, hiddenBeforeFilter: undefined }))
          }
        } else tx.mapSet(map, i, { ...cur, hidden: true, ...(axis === 'row' && (cur as RowInfo).filtered ? { hiddenBeforeFilter: true } : {}) })
      }
      const sum = map.get(to + 1) ?? {}
      tx.mapSet(map, to + 1, cleanInfo({ ...sum, collapsed: show ? undefined : true }))
      if (axis === 'row') tx.rowsShown = true
    })
  }

  /** Whether row/column i sits in a collapsed group deeper than `level`. */
  private insideCollapsed(map: Map<number, RowInfo | ColInfo>, i: number, level: number): boolean {
    for (let l = (map.get(i)?.outline ?? 0); l > level; l--) {
      let end = i
      while ((map.get(end + 1)?.outline ?? 0) >= l) end++
      if (map.get(end + 1)?.collapsed) return true
    }
    return false
  }

  /** The outline level buttons (1, 2, 3…): show rows/columns up to that level, hide deeper ones. */
  showOutlineLevel(sheet: number, axis: 'row' | 'col', level: number) {
    const sh = this.sheet(sheet)
    const map = (axis === 'row' ? sh.rowInfo : sh.cols) as Map<number, RowInfo | ColInfo>
    return this.transact('Outline level', (tx) => {
      for (const [i, cur] of [...map]) {
        const l = cur.outline ?? 0
        const filtered = axis === 'row' && (cur as RowInfo).filtered
        if (l >= level && l > 0) tx.mapSet(map, i, { ...cur, hidden: true, collapsed: undefined, ...(filtered ? { hiddenBeforeFilter: true } : {}) })
        else if (l > 0 || cur.collapsed) tx.mapSet(map, i, cleanInfo({ ...cur, hidden: l > 0 ? filtered || undefined : cur.hidden, hiddenBeforeFilter: l > 0 ? undefined : (cur as RowInfo).hiddenBeforeFilter, collapsed: undefined }))
      }
      if (axis === 'row') tx.rowsShown = true
    })
  }

  // ---------- notes and hyperlinks ----------

  /** Add, change or (with null) delete the note on a cell. */
  setNote(sheet: number, r: number, c: number, text: string | null, author = '') {
    const sh = this.sheet(sheet)
    const k = r * 16384 + c
    const cur = sh.notes.get(k)
    return this.transact(text === null ? 'Delete note' : cur ? 'Edit note' : 'New note', (tx) => {
      tx.refetch = true
      tx.mapSet(sh.notes, k, text === null ? undefined : { author: cur?.author ?? author, text })
    })
  }

  /** Link the areas' cells (or remove links with null). `display` replaces the text of an empty or linked cell. */
  setLink(areas: Area[], link: Link | null, display?: string) {
    return this.transact(link ? 'Hyperlink' : 'Remove hyperlink', (tx) => {
      tx.refetch = true
      for (const a of areas) {
        const sh = this.sheet(a.sheet)
        if ((a.r1 - a.r0 + 1) * (a.c1 - a.c0 + 1) > 10_000) throw new Error('Select fewer cells to link (at most 10,000).')
        for (let r = a.r0; r <= a.r1; r++)
          for (let c = a.c0; c <= a.c1; c++) {
            tx.mapSet(sh.links, r * 16384 + c, link ?? undefined)
            const cell = sh.get(r, c)
            if (link) {
              const text = display ?? (cell && cell.v !== null ? undefined : (link.url ?? link.location ?? '').replace(/^mailto:/, ''))
              if (text !== undefined && !cell?.f) this.inputTx(tx, a.sheet, r, c, "'" + text)
              // The Hyperlink cell style: blue, underlined.
              const own = this.wb.styles.get(sh.get(r, c)?.s)
              if (!own.color && !own.underline) {
                const s = this.wb.styles.derive(sh.get(r, c)?.s, { color: '#0563C1', underline: 'single' })
                tx.setCell(a.sheet, r, c, { ...(sh.get(r, c) ?? { v: null }), s })
              }
            } else if (cell?.s) {
              const own = this.wb.styles.get(cell.s)
              if (own.color === '#0563C1' && own.underline === 'single') tx.setCell(a.sheet, r, c, { ...cell, s: this.wb.styles.derive(cell.s, { color: undefined, underline: undefined }) })
            }
          }
      }
    })
  }

  noteAt(sheet: number, r: number, c: number): Note | null {
    return this.sheet(sheet).notes.get(r * 16384 + c) ?? null
  }

  linkAt(sheet: number, r: number, c: number): Link | null {
    return this.sheet(sheet).links.get(r * 16384 + c) ?? null
  }

  /** Apply a style patch to areas. Whole rows/columns also set the row/column default style. */
  format(areas: Area[], patch: Partial<Style> | ((s: Style) => Partial<Style>), label = 'Format cells') {
    return this.transact(label, (tx) => {
      for (const a of areas) {
        const sh = this.sheet(a.sheet)
        const used = sh.used()
        const wholeCols = a.r0 === 0 && a.r1 === MAX_ROWS - 1
        const wholeRows = a.c0 === 0 && a.c1 === MAX_COLS - 1
        const r1 = wholeCols ? Math.max(used.r, -1) : a.r1
        const c1 = wholeRows ? Math.max(used.c, -1) : a.c1
        const p = (base: number | undefined) => this.wb.styles.derive(base, typeof patch === 'function' ? patch(this.wb.styles.get(base)) : patch)
        if (wholeCols) for (let c = a.c0; c <= a.c1; c++) tx.mapSet(sh.cols, c, { ...(sh.cols.get(c) ?? {}), style: p(sh.cols.get(c)?.style) })
        if (wholeRows) for (let r = a.r0; r <= a.r1; r++) tx.mapSet(sh.rowInfo, r, { ...(sh.rowInfo.get(r) ?? {}), style: p(sh.rowInfo.get(r)?.style) })
        if ((r1 - a.r0 + 1) * (c1 - a.c0 + 1) > 2_000_000) throw new Error('That range is too large to format cell by cell')
        for (let r = a.r0; r <= r1; r++)
          for (let c = a.c0; c <= c1; c++) {
            const cell = sh.get(r, c)
            const base = cell?.s ?? sh.rowInfo.get(r)?.style ?? sh.cols.get(c)?.style
            const s = p(base)
            if (cell) {
              if (cell.s !== s) tx.setCell(a.sheet, r, c, { ...cell, s })
            } else if (s !== 0 && !wholeCols && !wholeRows) tx.setCell(a.sheet, r, c, { v: null, s })
          }
      }
    })
  }

  /** Style of a cell including row/column defaults. */
  styleAt(sheet: number, r: number, c: number): Style {
    const sh = this.wb.sheetById(sheet)
    const s = sh?.get(r, c)?.s ?? sh?.rowInfo.get(r)?.style ?? sh?.cols.get(c)?.style
    return this.wb.styles.get(s)
  }

  // ---------- structure ----------

  insertRows(sheet: number, at: number, count: number) {
    return this.transact(count === 1 ? 'Insert row' : 'Insert rows', (tx) => this.shiftTx(tx, { sheet, axis: 'row', at, count }))
  }
  deleteRows(sheet: number, at: number, count: number) {
    return this.transact(count === 1 ? 'Delete row' : 'Delete rows', (tx) => this.shiftTx(tx, { sheet, axis: 'row', at, count: -count }))
  }
  insertCols(sheet: number, at: number, count: number) {
    return this.transact(count === 1 ? 'Insert column' : 'Insert columns', (tx) => this.shiftTx(tx, { sheet, axis: 'col', at, count }))
  }
  deleteCols(sheet: number, at: number, count: number) {
    return this.transact(count === 1 ? 'Delete column' : 'Delete columns', (tx) => this.shiftTx(tx, { sheet, axis: 'col', at, count: -count }))
  }

  /** Insert or delete rows/columns: moves cells, row/column info, merges, and rewrites every affected reference. */
  shiftTx(tx: Tx, s: Shift) {
    const sh = this.sheet(s.sheet)
    const isRow = s.axis === 'row'
    const limit = isRow ? MAX_ROWS : MAX_COLS
    if (s.count > 0) {
      // Refuse to push content off the sheet (Excel: "To prevent possible loss of data…").
      const u = sh.used()
      if ((isRow ? u.r : u.c) + s.count >= limit) throw new Error('Simple Cell can’t insert here: it would push cells off the end of the sheet.')
    }
    tx.structural = true
    const delEnd = s.count < 0 ? s.at - s.count - 1 : -1
    const inBand = (r: number, c: number) => !s.span || ((isRow ? c : r) >= s.span[0] && (isRow ? c : r) <= s.span[1])
    if (s.span) {
      // Excel refuses to split merged cells or tables with a cell shift.
      // Something straddling the band's edge, at or beyond the shift, would be split.
      const crosses = (a: Area) => {
        const [lo, hi] = isRow ? [a.c0, a.c1] : [a.r0, a.r1]
        const partial = lo <= s.span![1] && hi >= s.span![0] && (lo < s.span![0] || hi > s.span![1])
        return partial && (isRow ? a.r1 : a.c1) >= s.at
      }
      if (sh.merges.some(crosses)) throw new Error('Simple Cell can’t shift part of a merged cell. Unmerge it, or select whole merged cells.')
      if (this.wb.tables.some((t) => t.sheet === sh.id && crosses(t.area))) throw new Error('That would shift cells in a table. Insert or delete table rows or columns instead.')
    }
    // 1. Snapshot of every cell on this sheet with a new position, and formula rewrites everywhere.
    const moves: { from: [number, number]; to: [number, number] | null; cell: Cell }[] = []
    for (const [r, row] of sh.rows)
      for (const [c, cell] of row) {
        const idx = isRow ? r : c
        let to: [number, number] | null = [r, c]
        if (!inBand(r, c)) {
          moves.push({ from: [r, c], to, cell })
          continue
        }
        if (s.count > 0 && idx >= s.at) to = isRow ? [r + s.count, c] : [r, c + s.count]
        if (s.count < 0) {
          if (idx >= s.at && idx <= delEnd) to = null
          else if (idx > delEnd) to = isRow ? [r + s.count, c] : [r, c + s.count]
        }
        moves.push({ from: [r, c], to, cell })
      }
    // Formulas on other sheets that refer to this one.
    const others: { sheet: Sheet; r: number; c: number; cell: Cell; ast: Node }[] = []
    for (const o of this.wb.sheets) {
      if (o.id === sh.id) continue
      for (const [r, row] of o.rows)
        for (const [c, cell] of row) {
          if (!cell.f) continue
          const ast = adjustFormula(cell.f.ast, o.id, { row: r, col: c }, { row: r, col: c }, s)
          if (ast !== cell.f.ast) others.push({ sheet: o, r, c, cell, ast })
        }
    }
    const beforeRows = new Map(sh.rows)
    const afterRows = new Map<number, Map<number, Cell>>()
    for (const m of moves) {
      if (!m.to) continue
      let cell = m.cell
      if (cell.spillOf !== undefined && !cell.f) continue // spilled values are recomputed
      if (cell.f) {
        const ast = adjustFormula(cell.f.ast, sh.id, { row: m.from[0], col: m.from[1] }, { row: m.to[0], col: m.to[1] }, s)
        const array = cell.f.array ? (shiftArea(cell.f.array, s) ?? undefined) : undefined
        if (ast !== cell.f.ast || array !== cell.f.array) cell = { ...cell, f: { ...cell.f, ast, array } }
      }
      let row = afterRows.get(m.to[0])
      if (!row) afterRows.set(m.to[0], (row = new Map()))
      row.set(m.to[1], cell)
    }
    const swapRows = (rows: Map<number, Map<number, Cell>>) => {
      sh.rows.clear()
      for (const [r, row] of rows) sh.rows.set(r, row)
      sh.invalidateExtent()
    }
    tx.custom(
      () => swapRows(afterRows),
      () => swapRows(beforeRows)
    )
    for (const o of others) {
      const before = o.cell.f!
      const after = { ...before, ast: o.ast }
      tx.custom(
        () => (o.cell.f = after),
        () => (o.cell.f = before)
      )
    }
    // 2. Row/column info shifts (whole rows/columns only).
    const info = (isRow ? sh.rowInfo : sh.cols) as Map<number, RowInfo | ColInfo>
    if (!s.span) {
    const beforeInfo = new Map(info)
    const afterInfo = new Map<number, RowInfo | ColInfo>()
    for (const [i, v] of info) {
      if (s.count > 0) afterInfo.set(i >= s.at ? i + s.count : i, v)
      else if (i < s.at) afterInfo.set(i, v)
      else if (i > delEnd) afterInfo.set(i + s.count, v)
    }
    // Inserted rows/columns take the formatting of the one before them (Excel's default "Format same as above").
    if (s.count > 0 && s.at > 0 && info.has(s.at - 1)) {
      const prev = info.get(s.at - 1)!
      for (let i = 0; i < s.count; i++) afterInfo.set(s.at + i, { ...prev, hidden: false, ...(isRow ? { filtered: undefined, hiddenBeforeFilter: undefined } : {}) })
    }
    const swapInfo = (m: Map<number, RowInfo | ColInfo>) => {
      info.clear()
      for (const [k, v] of m) info.set(k, v)
    }
    tx.custom(
      () => swapInfo(afterInfo),
      () => swapInfo(beforeInfo)
    )
    }
    // 3. Merges, freeze panes, names, tables.
    const merges = sh.merges.map((m) => shiftArea(m, s)).filter((m): m is Area => !!m && !(m.r0 === m.r1 && m.c0 === m.c1))
    tx.prop(sh, 'merges', merges)
    for (const n of this.wb.names) {
      if (!n.ast) continue
      const ast = adjustFormula(n.ast, n.scope ?? sh.id, { row: 0, col: 0 }, { row: 0, col: 0 }, s)
      if (ast !== n.ast) {
        tx.prop(n, 'ast', ast)
        tx.prop(n, 'text', printFormula(ast, { row: 0, col: 0, sheetName: this.sheetName }))
        tx.namesChanged.add(n.name.toLowerCase())
      }
    }
    for (const t of this.wb.tables) {
      if (t.sheet !== sh.id) continue
      const a = shiftArea(t.area, s)
      if (a) tx.prop(t, 'area', a)
    }
    if (sh.autoFilter) {
      const af = sh.autoFilter
      const area = shiftArea(af.area, s)
      const columns = area && s.axis === 'col' ? af.columns.flatMap((fc) => {
        const col = af.area.c0 + fc.col
        const field = shiftArea({ ...af.area, c0: col, c1: col }, s)
        return field ? [{ ...fc, col: field.c0 - area.c0 }] : []
      }) : af.columns
      tx.prop(sh, 'autoFilter', area ? { ...af, area, columns } : null)
    }
    for (const other of this.wb.sheets) {
      const advanced = other.advancedFilter
      if (!advanced) continue
      const list = shiftArea(advanced.list, s)
      const criteria = advanced.criteria ? shiftArea(advanced.criteria, s) ?? undefined : undefined
      if (list === advanced.list && criteria === advanced.criteria) continue
      const excluded = list && s.axis === 'row' && !s.span && s.sheet === list.sheet
        ? advanced.excluded.flatMap((r) => {
            const row = shiftArea({ ...advanced.list, r0: r, r1: r }, s)
            return row && row.r0 > list.r0 ? [row.r0] : []
          })
        : advanced.excluded
      tx.prop(other, 'advancedFilter', list ? { ...advanced, list, criteria, excluded } : null)
    }
    // Charts: series references follow (on every sheet), and charts on this sheet move with the cells under them.
    for (const o of this.wb.sheets) {
      if (!o.charts.length) continue
      const fix = (f: string | undefined) => {
        if (!f || /^".*"$/.test(f.trim())) return f
        try {
          const ast = this.engine.parseAt(f, o.id, 0, 0)
          const next = adjustFormula(ast, o.id, { row: 0, col: 0 }, { row: 0, col: 0 }, s)
          return next === ast ? f : printFormula(next, { row: 0, col: 0, sheetName: this.sheetName })
        } catch {
          return f
        }
      }
      const charts = o.charts.map((ch) => {
        let anchor = ch.anchor
        if (o.id === sh.id && !s.span) {
          const move = (i: number) => (s.count > 0 ? (i >= s.at ? i + s.count : i) : i > delEnd ? i + s.count : i >= s.at ? s.at : i)
          anchor = isRow ? { ...anchor, r0: move(anchor.r0), r1: Math.max(move(anchor.r0), move(anchor.r1)) } : { ...anchor, c0: move(anchor.c0), c1: Math.max(move(anchor.c0), move(anchor.c1)) }
        }
        const series = ch.series.map((x) => ({ ...x, val: fix(x.val)!, cat: fix(x.cat), name: fix(x.name) }))
        const next: Chart = { ...ch, anchor, series }
        // The XLSX shifter makes the same change to the kept chart part and drawing: they stay "unchanged".
        if (ch.carry && this.carryShifters.xlsx) {
          const carry = { ...ch.carry }
          if (carry.sig === chartSig(ch)) carry.sig = chartSig(next)
          if (carry.anchorSig === JSON.stringify(ch.anchor) && !s.span) carry.anchorSig = JSON.stringify(anchor)
          next.carry = carry
        }
        return next
      })
      if (JSON.stringify(charts) !== JSON.stringify(o.charts)) tx.prop(o, 'charts', charts)
    }
    // PivotTables: the source reference follows; the output moves with its top-left cell.
    for (const o of this.wb.sheets) {
      if (!o.pivots.length) continue
      const next = o.pivots.map((p) => {
        let source = p.source
        try {
          const ast = this.engine.parseAt(source, o.id, 0, 0)
          const adj = adjustFormula(ast, o.id, { row: 0, col: 0 }, { row: 0, col: 0 }, s)
          if (adj !== ast) source = printFormula(adj, { row: 0, col: 0, sheetName: this.sheetName })
        } catch {
          /* keep */
        }
        let { at, area } = p
        if (o.id === sh.id && inBand(at.r, at.c)) {
          const a = shiftArea({ sheet: o.id, r0: at.r, c0: at.c, r1: at.r, c1: at.c }, s)
          if (a) {
            const dr = a.r0 - at.r
            const dc = a.c0 - at.c
            at = { r: a.r0, c: a.c0 }
            if (area) area = { r0: area.r0 + dr, c0: area.c0 + dc, r1: area.r1 + dr, c1: area.c1 + dc }
          }
        }
        return { ...p, source, at, area }
      })
      if (JSON.stringify(next) !== JSON.stringify(o.pivots)) tx.prop(o, 'pivots', next)
    }
    // Sparklines: their cells move like notes, their data references like formulas.
    if (sh.sparklines.length || this.wb.sheets.some((o) => o.sparklines.length)) {
      for (const o of this.wb.sheets) {
        if (!o.sparklines.length) continue
        const groups = o.sparklines
          .map((g) => ({
            ...g,
            items: g.items.flatMap((it) => {
              let { r, c } = it
              if (o.id === sh.id && inBand(r, c)) {
                const a = shiftArea({ sheet: o.id, r0: r, c0: c, r1: r, c1: c }, s)
                if (!a) return []
                r = a.r0
                c = a.c0
              }
              let ref = it.ref
              try {
                const ast = this.engine.parseAt(ref, o.id, 0, 0)
                const next = adjustFormula(ast, o.id, { row: 0, col: 0 }, { row: 0, col: 0 }, s)
                if (next !== ast) ref = printFormula(next, { row: 0, col: 0, sheetName: this.sheetName })
              } catch {
                /* keep */
              }
              return [{ r, c, ref }]
            })
          }))
          .filter((g) => g.items.length)
        if (JSON.stringify(groups) !== JSON.stringify(o.sparklines)) tx.prop(o, 'sparklines', groups)
      }
    }
    // Data tables and scenarios: their cells move; a table whose results or inputs are deleted goes (its values stay).
    const moveCell = (p: { r: number; c: number }) => {
      if (!inBand(p.r, p.c)) return p
      const a = shiftArea({ sheet: sh.id, r0: p.r, c0: p.c, r1: p.r, c1: p.c }, s)
      return a ? { r: a.r0, c: a.c0 } : null
    }
    if (sh.dataTables.length) {
      const next = sh.dataTables.flatMap((t) => {
        const a = shiftArea({ sheet: sh.id, ...t.area }, s)
        const rowInput = t.rowInput && moveCell(t.rowInput)
        const colInput = t.colInput && moveCell(t.colInput)
        if (!a || (t.rowInput && !rowInput) || (t.colInput && !colInput)) return []
        return [{ area: { r0: a.r0, c0: a.c0, r1: a.r1, c1: a.c1 }, rowInput, colInput }]
      })
      if (JSON.stringify(next) !== JSON.stringify(sh.dataTables)) tx.prop(sh, 'dataTables', next)
    }
    if (sh.scenarios) {
      const list = sh.scenarios.list.map((sc) => {
        const kept = sc.cells.map((p, i) => [moveCell(p), sc.values[i]] as const).filter(([p]) => p)
        return { ...sc, cells: kept.map(([p]) => p!), values: kept.map(([, v]) => v) }
      })
      if (JSON.stringify(list) !== JSON.stringify(sh.scenarios.list)) tx.prop(sh, 'scenarios', { ...sh.scenarios, list })
    }
    // Notes and hyperlinks move with their cells; those on deleted cells go.
    for (const m of [sh.notes, sh.links] as Map<number, unknown>[]) {
      if (!m.size) continue
      const next = new Map<number, unknown>()
      for (const [k, v] of m) {
        const r = Math.floor(k / 16384)
        const c = k % 16384
        if (!inBand(r, c)) {
          next.set(k, v)
          continue
        }
        const a = shiftArea({ sheet: sh.id, r0: r, c0: c, r1: r, c1: c }, s)
        if (a) next.set(a.r0 * 16384 + a.c0, v)
      }
      const before = new Map(m)
      tx.custom(
        () => {
          m.clear()
          for (const [k, v] of next) m.set(k, v)
        },
        () => {
          m.clear()
          for (const [k, v] of before) m.set(k, v)
        }
      )
    }
    // Conditional formats: ranges move with the cells; formulas are relative to the first range's top-left cell.
    if (sh.condFormats.length) {
      const next: CondFormat[] = []
      for (const b of sh.condFormats) {
        const ranges = b.ranges.map((a) => shiftArea(a, s)).filter((a): a is Area => !!a)
        if (!ranges.length) continue
        const from = { row: b.ranges[0].r0, col: b.ranges[0].c0 }
        const to = { row: ranges[0].r0, col: ranges[0].c0 }
        const rules = b.rules.map((r) => (r.formulas ? { ...r, formulas: r.formulas.map((f) => adjustFormula(f, sh.id, from, to, s)) } : r))
        next.push({ ...b, ranges, rules })
      }
      tx.prop(sh, 'condFormats', next)
    }
    if (sh.validations.length) {
      const next: DataValidation[] = []
      for (const v of sh.validations) {
        const ranges = v.ranges.map((a) => shiftArea(a, s)).filter((a): a is Area => !!a)
        if (!ranges.length) continue
        const from = { row: v.ranges[0].r0, col: v.ranges[0].c0 }
        const to = { row: ranges[0].r0, col: ranges[0].c0 }
        next.push({ ...v, ranges, formulas: v.formulas?.map((f) => adjustFormula(f, sh.id, from, to, s)) })
      }
      tx.prop(sh, 'validations', next)
    }
    for (const [key, fn] of Object.entries(this.carryShifters)) {
      void key
      fn(tx, s)
    }
  }

  /** Format modules (conditional formats, validations, drawings…) register how their ranges move. */
  carryShifters: Record<string, (tx: Tx, s: Shift) => void> = {}

  // ---------- sheets ----------

  addSheet(name?: string, index?: number): number {
    const n = name ?? this.wb.uniqueSheetName('Sheet')
    if (this.wb.sheetByName(n)) throw new Error(`A sheet named “${n}” already exists.`)
    const s = this.wb.createSheet(n)
    this.transact('Insert sheet', (tx) => {
      const at = index ?? this.wb.sheets.length
      tx.custom(
        () => this.wb.sheets.splice(at, 0, s),
        () => this.wb.sheets.splice(this.wb.sheetIndex(s.id), 1)
      )
      tx.structural = true
    })
    return s.id
  }

  deleteSheet(id: number) {
    if (this.wb.sheets.filter((s) => !s.hidden).length <= 1 && !this.wb.sheetById(id)?.hidden) throw new Error('A workbook must contain at least one visible sheet.')
    return this.transact('Delete sheet', (tx) => {
      const idx = this.wb.sheetIndex(id)
      const s = this.wb.sheets[idx]
      tx.custom(
        () => this.wb.sheets.splice(idx, 1),
        () => this.wb.sheets.splice(idx, 0, s)
      )
      for (const other of this.wb.sheets) {
        const advanced = other.advancedFilter
        if (advanced?.criteria?.sheet === id) tx.prop(other, 'advancedFilter', { ...advanced, criteria: undefined })
      }
      const names = this.wb.names.filter((n) => n.scope === id)
      if (names.length) tx.prop(this.wb, 'names', this.wb.names.filter((n) => n.scope !== id))
      const tables = this.wb.tables.filter((t) => t.sheet === id)
      if (tables.length) tx.prop(this.wb, 'tables', this.wb.tables.filter((t) => t.sheet !== id))
      if (this.wb.activeSheet >= this.wb.sheets.length) tx.prop(this.wb, 'activeSheet', this.wb.sheets.length - 1)
      tx.structural = true
    })
  }

  renameSheet(id: number, name: string) {
    const clean = name.trim()
    if (!clean || clean.length > 31 || /[\\/?*[\]:]/.test(clean) || clean.startsWith("'") || clean.endsWith("'")) throw new Error('Sheet names can’t be blank, longer than 31 characters, or contain \\ / ? * [ ] :')
    if (clean.toLowerCase() === 'history') throw new Error('“History” is a reserved sheet name.')
    const other = this.wb.sheetByName(clean)
    if (other && other.id !== id) throw new Error(`A sheet named “${clean}” already exists.`)
    return this.transact('Rename sheet', (tx) => tx.prop(this.sheet(id), 'name', clean))
  }

  moveSheet(id: number, to: number) {
    return this.transact('Move sheet', (tx) => {
      const from = this.wb.sheetIndex(id)
      if (from === to) return
      tx.custom(
        () => {
          const [s] = this.wb.sheets.splice(from, 1)
          this.wb.sheets.splice(to, 0, s)
        },
        () => {
          const [s] = this.wb.sheets.splice(to, 1)
          this.wb.sheets.splice(from, 0, s)
        }
      )
      tx.structural = true
    })
  }

  // ---------- rows & columns ----------

  setColWidths(sheet: number, cols: number[], width: number | undefined) {
    return this.transact('Column width', (tx) => {
      const sh = this.sheet(sheet)
      for (const c of cols) tx.mapSet(sh.cols, c, cleanInfo({ ...(sh.cols.get(c) ?? {}), width, hidden: width === 0 ? true : sh.cols.get(c)?.hidden && width === undefined ? true : undefined }))
    })
  }

  setRowHeights(sheet: number, rows: number[], height: number | undefined) {
    return this.transact('Row height', (tx) => {
      const sh = this.sheet(sheet)
      for (const r of rows) tx.mapSet(sh.rowInfo, r, cleanInfo({ ...(sh.rowInfo.get(r) ?? {}), height, custom: height !== undefined || undefined, hidden: height === 0 ? true : undefined }))
    })
  }

  /** AutoFit: a size per row or column in one undo step; undefined goes back to the default. Fitted rows aren't custom. */
  fitSizes(sheet: number, axis: 'row' | 'col', sizes: [number, number | undefined][]) {
    return this.transact(axis === 'row' ? 'AutoFit row height' : 'AutoFit column width', (tx) => {
      const sh = this.sheet(sheet)
      for (const [i, px] of sizes) {
        if (axis === 'row') tx.mapSet(sh.rowInfo, i, cleanInfo({ ...(sh.rowInfo.get(i) ?? {}), height: px, custom: undefined }))
        else tx.mapSet(sh.cols, i, cleanInfo({ ...(sh.cols.get(i) ?? {}), width: px }))
      }
    })
  }

  hide(sheet: number, axis: 'row' | 'col', indexes: number[], hidden: boolean) {
    return this.transact(hidden ? 'Hide' : 'Unhide', (tx) => {
      if (axis === 'row') tx.rowsShown = true
      const sh = this.sheet(sheet)
      const map = (axis === 'row' ? sh.rowInfo : sh.cols) as Map<number, RowInfo | ColInfo>
      for (const i of indexes) {
        const cur = map.get(i) ?? {}
        const next: RowInfo = { ...cur, hidden: hidden || undefined }
        if (!hidden && (next.height === 0 || (next as ColInfo).width === 0)) {
          delete next.height
          delete (next as ColInfo).width
        }
        if (axis === 'row' && (cur as RowInfo).filtered) {
          next.hiddenBeforeFilter = hidden || undefined
          next.hidden = true
        }
        tx.mapSet(map, i, cleanInfo(next))
      }
    })
  }

  freeze(sheet: number, rows: number, cols: number) {
    return this.transact(rows || cols ? 'Freeze panes' : 'Unfreeze panes', (tx) => tx.prop(this.sheet(sheet), 'freeze', { rows, cols }))
  }

  merge(area: Area, mode: 'all' | 'across' | 'center' = 'all') {
    return this.transact('Merge cells', (tx) => {
      const sh = this.sheet(area.sheet)
      const parts: Area[] = mode === 'across' ? Array.from({ length: area.r1 - area.r0 + 1 }, (_, i) => ({ ...area, r0: area.r0 + i, r1: area.r0 + i })) : [area]
      let merges = sh.merges.filter((m) => !(m.r0 <= area.r1 && m.r1 >= area.r0 && m.c0 <= area.c1 && m.c1 >= area.c0))
      for (const p of parts) {
        if (p.r0 === p.r1 && p.c0 === p.c1) continue
        // Keep only the top-left value (Excel warns; the UI asks first).
        sh.forEachIn(p, (r, c, cell) => {
          if ((r !== p.r0 || c !== p.c0) && (cell.v !== null || cell.f)) tx.setCell(p.sheet, r, c, cell.s ? { v: null, s: cell.s } : undefined)
        })
        merges = [...merges, p]
      }
      tx.prop(sh, 'merges', merges)
      if (mode === 'center') {
        const s = this.wb.styles.derive(sh.get(area.r0, area.c0)?.s, { hAlign: 'center' })
        const cell = sh.get(area.r0, area.c0)
        tx.setCell(area.sheet, area.r0, area.c0, { ...(cell ?? { v: null }), s })
      }
    })
  }

  unmerge(area: Area) {
    return this.transact('Unmerge cells', (tx) => {
      const sh = this.sheet(area.sheet)
      tx.prop(
        sh,
        'merges',
        sh.merges.filter((m) => !(m.r0 <= area.r1 && m.r1 >= area.r0 && m.c0 <= area.c1 && m.c1 >= area.c0))
      )
    })
  }

  // ---------- names ----------

  // ---------- tables and filters ----------

  /** The filter at a key: 'sheet' for the sheet's AutoFilter, or a table name. */
  filterOf(sheet: number, key: string): { af: AutoFilter; table?: Table } | null {
    const sh = this.sheet(sheet)
    if (key === 'sheet') return sh.autoFilter ? { af: sh.autoFilter } : null
    const t = this.wb.tableByName(key)
    if (!t || t.sheet !== sheet || !t.headerRow || t.autoFilter === false) return null
    return { af: { area: { ...t.area, r1: t.totalsRow ? t.area.r1 - 1 : t.area.r1 }, columns: t.filter ?? [] }, table: t }
  }

  /**
   * Hide the rows any filter on the sheet excludes and show filtered rows that every filter now passes (a row is
   * hidden if any filter hides it). Call after changing the model; `extra` adds ranges whose filter was removed.
   */
  refilterTx(tx: Tx, sheet: number, extra: Area[] = []) {
    const sh = this.sheet(sheet)
    const hide = new Set<number>(sh.advancedFilter?.excluded)
    const rows = new Set<number>()
    const filters = this.filtersOn(sheet).map((f) => this.filterOf(sheet, f.key)!.af)
    for (const a of [...filters.map((f) => f.area), ...extra, ...(sh.advancedFilter ? [sh.advancedFilter.list] : [])]) for (let r = a.r0 + 1; r <= a.r1; r++) rows.add(r)
    for (const af of filters) for (const r of hiddenRows(this.wb, sh, af, (a) => this.condFormatsIn(sheet, a))) hide.add(r)
    tx.rowsShown = true
    for (const r of rows) {
      const cur = sh.rowInfo.get(r)
      if (hide.has(r)) {
        if (!cur?.filtered) tx.mapSet(sh.rowInfo, r, { ...cur, hidden: true, filtered: true, hiddenBeforeFilter: cur?.hidden || undefined })
      } else if (cur?.filtered) tx.mapSet(sh.rowInfo, r, cleanInfo({ ...cur, hidden: cur.hiddenBeforeFilter, filtered: undefined, hiddenBeforeFilter: undefined }))
    }
  }

  /** Set (or clear, with null) one column's criteria and filter. */
  setFilter(sheet: number, key: string, col: number, fc: Omit<FilterColumn, 'col'> | null) {
    const f = this.filterOf(sheet, key)
    if (!f) throw new Error('There is no filter here.')
    if (!Number.isInteger(col) || col < 0 || col > f.af.area.c1 - f.af.area.c0) throw new Error('Invalid filter column.')
    if (fc?.custom) {
      const sh = this.sheet(sheet)
      const kind = fc.custom.kind ?? columnKind(this.wb, sh, f.af.area, f.af.area.c0 + col)
      if (kind !== 'text') {
        const conds = fc.custom.conds.map((condition) => {
          const value = parseNumber(condition.val, kind === 'date' ? (s) => parseDateTime(s, this.wb.date1904) : undefined)
          if (value === null || !Number.isFinite(value)) throw new Error(kind === 'date' ? 'Enter a valid date or time.' : 'Enter a valid number.')
          return { ...condition, val: String(value) }
        })
        fc = { ...fc, custom: { ...fc.custom, kind, conds } }
      }
    }
    const columns = [...f.af.columns.filter((x) => x.col !== col), ...(fc ? [{ ...fc, col }] : [])].sort((a, b) => a.col - b.col)
    return this.transact(fc ? 'Filter' : 'Clear filter', (tx) => {
      if (f.table) tx.prop(f.table, 'filter', columns)
      else tx.prop(this.sheet(sheet), 'autoFilter', { ...f.af, columns })
      this.refilterTx(tx, sheet)
    })
  }

  clearFilters(sheet: number, key: string) {
    const f = this.filterOf(sheet, key)
    if (!f) return null
    return this.transact('Clear filters', (tx) => {
      if (f.table) tx.prop(f.table, 'filter', [])
      else tx.prop(this.sheet(sheet), 'autoFilter', { ...f.af, columns: [] })
      this.refilterTx(tx, sheet)
    })
  }

  clearSheetFilters(sheet: number) {
    const sh = this.sheet(sheet)
    return this.transact('Clear filters', (tx) => {
      const advanced = sh.advancedFilter
      tx.prop(sh, 'advancedFilter', null)
      if (sh.autoFilter?.columns.length) tx.prop(sh, 'autoFilter', { ...sh.autoFilter, columns: [] })
      for (const f of this.filtersOn(sheet)) {
        const table = this.filterOf(sheet, f.key)?.table
        if (table?.filter?.length) tx.prop(table, 'filter', [])
      }
      this.refilterTx(tx, sheet, advanced ? [advanced.list] : [])
    })
  }

  advancedFilter(request: AdvancedFilterRequest, overwrite = false) {
    const { list, criteria, destination, unique } = request
    const { records, excluded, output } = advancedMatches(this, request)
    const source = this.sheet(list.sheet)
    if (!destination) {
      this.transact('Advanced filter', (tx) => {
        const previous = source.advancedFilter?.list ?? source.autoFilter?.area
        tx.prop(source, 'autoFilter', null)
        tx.prop(source, 'advancedFilter', { list, criteria, unique, excluded })
        this.refilterTx(tx, list.sheet, previous ? [previous] : [])
      })
      return null
    }
    const area = advancedOutput(request, records.length, output.length)
    const target = this.sheet(area.sheet)
    if (target.merges.some((m) => intersect(area, { ...m, sheet: area.sheet }))) throw new Error('The results overlap merged cells.')
    let occupied = false
    target.forEachIn(area, (r, c, cell) => {
      const matchingHeader = r === area.r0 && String(cell.v ?? '').toLowerCase() === String(source.get(list.r0, output[c - area.c0])?.v ?? '').toLowerCase()
      if (!matchingHeader && (cell.v !== null || cell.f || cell.spillOf !== undefined)) occupied = true
    })
    if (occupied && !overwrite) return area
    this.transact('Copy advanced filter results', (tx) => {
      const remember = (name: string, range: Area | undefined) => {
        const names = this.wb.names.filter((n) => n.scope !== area.sheet || n.name.toLowerCase() !== name.toLowerCase())
        if (range) {
          const text = `${quoteSheet(this.sheet(range.sheet).name)}!${areaName(range).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')}`
          names.push({ name, scope: area.sheet, text, ast: this.engine.parseAt(text, area.sheet, 0, 0), hidden: true })
        }
        tx.prop(this.wb, 'names', names)
      }
      remember('_xlnm.Extract', { ...destination, c1: area.c1 })
      remember('_xlnm.Criteria', criteria)
      for (const [i, row] of [list.r0, ...records].entries()) {
        for (const [j, col] of output.entries()) {
          const cell = source.get(row, col)
          const fmt = this.styleAt(list.sheet, row, col).numFmt
          const old = target.get(area.r0 + i, area.c0 + j)
          const s = this.wb.styles.derive(old?.s, { numFmt: fmt })
          tx.setCell(area.sheet, area.r0 + i, area.c0 + j, cell || s ? { v: cell?.v ?? null, s } : undefined)
        }
      }
    })
    return null
  }

  reapplySheetFilters(sheet: number) {
    const sh = this.sheet(sheet)
    const advanced = sh.advancedFilter
    return this.transact('Reapply filters', (tx) => {
      if (advanced) tx.prop(sh, 'advancedFilter', { ...advanced, excluded: advancedMatches(this, advanced).excluded })
      this.refilterTx(tx, sheet)
    })
  }

  /** Filter again with the same criteria (after the data changed). */
  reapplyFilter(sheet: number, key: string) {
    const f = this.filterOf(sheet, key)
    if (!f) return null
    return this.transact('Reapply filter', (tx) => this.refilterTx(tx, sheet))
  }

  /** Turn the sheet's AutoFilter on over `area` (header row first), or off when there is one. */
  toggleAutoFilter(sheet: number, area: Area | null) {
    const sh = this.sheet(sheet)
    return this.transact(sh.autoFilter ? 'Remove filter' : 'Filter', (tx) => {
      if (sh.autoFilter) {
        const area = sh.autoFilter.area
        tx.prop(sh, 'autoFilter', null)
        this.refilterTx(tx, sheet, [area])
      } else if (area) {
        const advanced = sh.advancedFilter
        tx.prop(sh, 'advancedFilter', null)
        tx.prop(sh, 'autoFilter', { area: { ...area, sheet }, columns: [] })
        if (advanced) this.refilterTx(tx, sheet, [advanced.list])
      }
    })
  }

  /** Values for a column's filter checklist, and its current criteria. */
  filterValues(sheet: number, key: string, col: number) {
    const f = this.filterOf(sheet, key)
    if (!f) return null
    if (col < 0 || col > f.af.area.c1 - f.af.area.c0) return null
    const sh = this.sheet(sheet)
    const formats = sh.condFormats.length ? (a: Area) => this.condFormatsIn(sheet, a) : undefined
    const excluded = new Set(sh.advancedFilter?.excluded)
    for (const range of this.filtersOn(sheet)) {
      const af = this.filterOf(sheet, range.key)!.af
      const other = range.key === key ? { ...af, columns: af.columns.filter((fc) => fc.col !== col) } : af
      for (const row of hiddenRows(this.wb, sh, other, formats)) excluded.add(row)
    }
    const current = f.af.columns.find((x) => x.col === col) ?? null
    const choices = columnValues(this.wb, sh, f.af, col, excluded, formats)
    let matching: { values: string[]; dates: ReturnType<typeof columnValues>['dates']; blanks: boolean } | undefined
    if (current?.custom || current?.dynamic || current?.top10 || current?.visual) {
      const blocked = hiddenRows(this.wb, sh, { ...f.af, columns: [current] }, formats)
      for (const r of excluded) blocked.add(r)
      const result = columnValues(this.wb, sh, f.af, col, blocked, undefined, choices.kind)
      matching = { values: result.values, dates: result.dates, blanks: result.blanks }
    }
    return { ...choices, current, matching, date1904: this.wb.date1904 }
  }

  /** Filter ranges on a sheet, for drawing their header buttons. */
  filtersOn(sheet: number): { key: string; area: Area; active: number[] }[] {
    const sh = this.sheet(sheet)
    const out: { key: string; area: Area; active: number[] }[] = []
    if (sh.autoFilter) out.push({ key: 'sheet', area: sh.autoFilter.area, active: sh.autoFilter.columns.map((x) => x.col) })
    for (const t of this.wb.tables) {
      if (t.sheet !== sheet) continue
      const f = this.filterOf(sheet, t.name)
      if (f) out.push({ key: t.name, area: f.af.area, active: f.af.columns.map((x) => x.col) })
    }
    return out
  }

  /** Format as Table (Ctrl+T). Without headers, a header row is inserted above the data. */
  createTable(sheet: number, area: Area, hasHeaders: boolean, style = 'TableStyleMedium2') {
    const sh = this.sheet(sheet)
    if (this.wb.tables.some((t) => t.sheet === sheet && t.area.r0 <= area.r1 && t.area.r1 >= area.r0 && t.area.c0 <= area.c1 && t.area.c1 >= area.c0)) throw new Error('A table can’t overlap another table.')
    if (sh.merges.some((m) => m.r0 <= area.r1 && m.r1 >= area.r0 && m.c0 <= area.c1 && m.c1 >= area.c0)) throw new Error('A table can’t contain merged cells. Unmerge them first.')
    let n = 1
    while (this.wb.tableByName(`Table${n}`) || this.wb.findName(`Table${n}`, null)) n++
    return this.transact('Create table', (tx) => {
      tx.refetch = true
      let a = { ...area, sheet }
      if (!hasHeaders) {
        // ponytail: inserts a whole sheet row (Excel shifts only the table's columns down).
        this.shiftTx(tx, { sheet, axis: 'row', at: area.r0, count: 1 })
        a = { ...a, r1: a.r1 + 1 }
      }
      const names: string[] = []
      for (let c = a.c0; c <= a.c1; c++) {
        let name = hasHeaders ? this.display(sheet, a.r0, c)?.t.trim() || '' : ''
        if (!name) name = `Column${c - a.c0 + 1}`
        let k = 2
        const base = name
        while (names.some((x) => x.toLowerCase() === name.toLowerCase())) name = `${base}${k++}`
        names.push(name)
        if (!hasHeaders || this.display(sheet, a.r0, c)?.t !== name) this.inputTx(tx, sheet, a.r0, c, "'" + name)
      }
      const t: Table = { id: Math.max(0, ...this.wb.tables.map((x) => x.id)) + 1, name: `Table${n}`, displayName: `Table${n}`, sheet, area: a, headerRow: true, totalsRow: false, columns: names.map((name) => ({ name })), style, showRowStripes: true, autoFilter: true, filter: [] }
      tx.prop(this.wb, 'tables', [...this.wb.tables, t])
      // A sheet AutoFilter over the same cells gives way to the table's.
      if (sh.autoFilter && intersect(sh.autoFilter.area, a)) {
        const previous = sh.autoFilter.area
        tx.prop(sh, 'autoFilter', null)
        this.refilterTx(tx, sheet, [previous])
      }
      this.engine.tableChanged(t.name)
    })
  }

  /** Table Design options: style, stripes, first/last column, filter buttons, total row, name. */
  setTableOptions(name: string, patch: { style?: string; showRowStripes?: boolean; showColumnStripes?: boolean; showFirstColumn?: boolean; showLastColumn?: boolean; autoFilter?: boolean; totalsRow?: boolean; name?: string }) {
    const t = this.wb.tableByName(name)
    if (!t) throw new Error(`There is no table called “${name}”.`)
    if (patch.name !== undefined) {
      const nn = patch.name.trim()
      if (!/^[A-Za-z_\\][\w.\\]*$/.test(nn) || /^[A-Za-z]{1,3}\d+$/.test(nn)) throw new Error(`“${nn}” isn’t a valid table name.`)
      if (nn.toLowerCase() !== t.name.toLowerCase() && (this.wb.tableByName(nn) || this.wb.findName(nn, null))) throw new Error(`The name “${nn}” is already in use.`)
    }
    return this.transact('Table options', (tx) => {
      tx.refetch = true
      for (const k of ['style', 'showRowStripes', 'showColumnStripes', 'showFirstColumn', 'showLastColumn', 'autoFilter'] as const) if (patch[k] !== undefined) tx.prop(t, k, patch[k] as never)
      if (patch.autoFilter === false && t.filter?.length) {
        tx.prop(t, 'filter', [])
        this.refilterTx(tx, t.sheet, [t.area])
      }
      if (patch.name !== undefined && patch.name.trim() !== t.name) {
        const old = t.name
        tx.prop(t, 'name', patch.name.trim())
        tx.prop(t, 'displayName', patch.name.trim())
        this.engine.tableChanged(old)
        this.engine.tableChanged(t.name)
      }
      if (patch.totalsRow !== undefined && patch.totalsRow !== t.totalsRow) this.totalsRowTx(tx, t, patch.totalsRow)
    })
  }

  /** Add or remove the total row: "Total" in the first column, SUBTOTAL in the last (sum for numbers, count otherwise). */
  private totalsRowTx(tx: Tx, t: Table, on: boolean) {
    const sh = this.sheet(t.sheet)
    const { r1, c0, c1 } = t.area
    if (on) {
      const below = r1 + 1
      let busy = false
      for (let c = c0; c <= c1; c++) if (sh.get(below, c)) busy = true
      if (busy) this.shiftTx(tx, { sheet: t.sheet, axis: 'row', at: below, count: 1 })
      const lastName = t.columns[t.columns.length - 1].name
      let numeric = true
      for (let r = t.area.r0 + 1; r <= r1; r++) {
        const v = sh.get(r, c1)?.v
        if (v !== null && v !== undefined && typeof v !== 'number') numeric = false
      }
      const fn = numeric ? 'sum' : 'count'
      tx.prop(t, 'area', { ...t.area, r1: below })
      tx.prop(t, 'totalsRow', true)
      tx.prop(t, 'columns', t.columns.map((col, i) => (i === 0 && c1 > c0 ? { ...col, totalsLabel: 'Total' } : i === t.columns.length - 1 ? { ...col, totalsFunction: fn } : col)))
      this.engine.tableChanged(t.name)
      if (c1 > c0) this.inputTx(tx, t.sheet, below, c0, 'Total')
      this.inputTx(tx, t.sheet, below, c1, `=SUBTOTAL(${numeric ? 109 : 103},${t.name}[${lastName.replace(/([[\]#'])/g, "'$1")}])`)
    } else {
      for (let c = c0; c <= c1; c++) if (sh.get(r1, c)) tx.setCell(t.sheet, r1, c, undefined)
      tx.prop(t, 'area', { ...t.area, r1: r1 - 1 })
      tx.prop(t, 'totalsRow', false)
      tx.prop(t, 'columns', t.columns.map(({ totalsFunction: _f, totalsLabel: _l, ...col }) => col))
      this.engine.tableChanged(t.name)
    }
  }

  /** Convert to Range: the table goes; its look is kept as cell formatting. Formulas keep their results' references. */
  convertTableToRange(name: string) {
    const t = this.wb.tableByName(name)
    if (!t) throw new Error(`There is no table called “${name}”.`)
    const sh = this.sheet(t.sheet)
    return this.transact('Convert to range', (tx) => {
      tx.refetch = true
      for (let r = t.area.r0; r <= t.area.r1; r++)
        for (let c = t.area.c0; c <= t.area.c1; c++) {
          const ts = tableCellStyle(t, r, c, this.wb.theme ?? undefined)
          if (!ts) continue
          const cell = sh.get(r, c)
          const own = this.wb.styles.get(cell?.s)
          const s = this.wb.styles.intern({ ...ts, ...own })
          tx.setCell(t.sheet, r, c, cell ? { ...cell, s } : { v: null, s })
        }
      // Structured references become ordinary ones.
      for (const o of this.wb.sheets)
        for (const [r, row] of o.rows)
          for (const [c, cell] of row) {
            if (!cell.f || !printFormula(cell.f.ast, { row: r, col: c, sheetName: this.sheetName }).includes('[')) continue
            const text = this.formulaText(o.id, r, c)
            if (!text) continue
            const plain = this.unstructure(text, t, o.id, r, c)
            if (plain !== text) this.inputTx(tx, o.id, r, c, plain)
          }
      tx.prop(this.wb, 'tables', this.wb.tables.filter((x) => x !== t))
      if (t.filter?.length) this.refilterTx(tx, t.sheet, [t.area])
      this.engine.tableChanged(t.name)
    })
  }

  /** Replace structured references to table `t` in formula text with A1 references. */
  private unstructure(text: string, t: Table, sheet: number, r: number, c: number): string {
    const name = t.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    const q = (a: Area) => (a.sheet === sheet ? '' : quoteSheet(this.sheetName(a.sheet) ?? '') + '!') + areaName(a).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2')
    const dataArea = { ...t.area, r0: t.headerRow ? t.area.r0 + 1 : t.area.r0, r1: t.totalsRow ? t.area.r1 - 1 : t.area.r1 }
    const col = (n: string) => t.columns.findIndex((x) => x.name.toLowerCase() === n.replace(/'(.)/g, '$1').toLowerCase())
    return text.replace(new RegExp(`${name}\\[(\\[[^\\]]*\\]|[^\\[\\]]*)\\]`, 'gi'), (m, inner: string) => {
      const spec = inner.replace(/^\[|\]$/g, '')
      if (spec === '' || /^#data$/i.test(spec)) return q(dataArea)
      if (/^#all$/i.test(spec)) return q(t.area)
      if (/^#headers$/i.test(spec)) return q({ ...t.area, r1: t.area.r0 })
      if (/^#totals$/i.test(spec)) return q({ ...t.area, r0: t.area.r1 })
      const i = col(spec.replace(/^@/, ''))
      if (i < 0) return m
      if (spec.startsWith('@')) return cellName(r, t.area.c0 + i)
      return q({ ...dataArea, c0: t.area.c0 + i, c1: t.area.c0 + i })
    })
  }

  /** Tables and filters for the sheet's meta. */
  tablesOn(sheet: number) {
    return this.wb.tables.filter((t) => t.sheet === sheet).map((t) => ({ name: t.name, area: t.area, style: t.style ?? '', showRowStripes: t.showRowStripes !== false, showColumnStripes: !!t.showColumnStripes, showFirstColumn: !!t.showFirstColumn, showLastColumn: !!t.showLastColumn, totalsRow: t.totalsRow, autoFilter: t.autoFilter !== false && t.headerRow }))
  }

  /** The table style's formatting at a cell (null outside tables). */
  tableStyleAt(sheet: number, r: number, c: number) {
    const t = this.wb.tableAt(sheet, r, c)
    return t ? tableCellStyle(t, r, c, this.wb.theme ?? undefined) : null
  }

  // ---------- data validation ----------

  /** Set the rule for the areas (replacing any rule there). `spec.type` 'none' with no messages clears them. */
  setValidation(sheet: number, areas: Area[], spec: DvSpec) {
    const sh = this.sheet(sheet)
    const anchor = areas[0]
    const formulas = spec.formulas?.filter((f) => f.trim() !== '').map((f) => {
      const t = f.trim()
      // A list typed as items ("Yes, No") rather than a reference or formula.
      if (spec.type === 'list' && !t.startsWith('=')) return { t: 'str', v: t } as Node
      return this.parse(t.startsWith('=') ? t : '=' + t, sheet, anchor.r0, anchor.c0)
    })
    return this.transact('Data validation', (tx) => {
      const next: DataValidation[] = []
      for (const v of sh.validations) {
        let ranges = v.ranges
        for (const cut of areas) ranges = ranges.flatMap((a) => subtractArea(a, cut))
        if (ranges.length) next.push(ranges === v.ranges ? v : { ...v, ranges })
      }
      const keep = spec.type !== 'none' || spec.prompt || spec.promptTitle
      if (keep) {
        const dv: DataValidation = { ...spec, ranges: areas.map((a) => ({ ...a, sheet })), formulas }
        if (!formulas?.length) delete dv.formulas
        next.push(dv)
      }
      tx.prop(sh, 'validations', next)
    })
  }

  /** The rule at a cell, with formulas as text (for the dialog), its dropdown items and input message. */
  validationInfo(sheet: number, r: number, c: number): DvInfo | null {
    const sh = this.sheet(sheet)
    const dv = validationAt(sh, r, c)
    if (!dv) return null
    const a = dv.ranges[0]
    const formulas = dv.formulas?.map((f) => (f.t === 'str' && dv.type === 'list' ? f.v : '=' + printFormula(f, { row: r, col: c, sheetName: this.sheetName })))
    const { ranges: _r, formulas: _f, carry: _c, ...rest } = dv
    void _r
    void _f
    void _c
    const info: DvInfo = { ...rest, formulas, ranges: dv.ranges.map((x) => areaName(x)).join(' '), anchor: { r: a.r0, c: a.c0 } }
    if (dv.type === 'list' && !dv.noDropdown) info.items = listItems(this.engine, sh, dv, r, c).map((x) => x.t)
    return info
  }

  /** The alert to show if the cell's value breaks its rule (null when it is fine). */
  checkValidation(sheet: number, r: number, c: number): DvAlert | null {
    const sh = this.sheet(sheet)
    const dv = validationAt(sh, r, c)
    if (!dv || dv.showError === false || isValid(this.engine, sh, dv, r, c)) return null
    return alertFor(dv)
  }

  /** Cells in the areas whose values break their rules (Circle Invalid Data). */
  invalidCells(sheet: number): { r: number; c: number }[] {
    const sh = this.sheet(sheet)
    const out: { r: number; c: number }[] = []
    for (const dv of sh.validations)
      for (const a of dv.ranges)
        sh.forEachIn(a, (r, c) => {
          if (validationAt(sh, r, c) === dv && !isValid(this.engine, sh, dv, r, c)) out.push({ r, c })
        })
    return out
  }

  // ---------- conditional formatting ----------

  /** Add a rule over `ranges` (formulas as text, relative to the first range's top-left cell). New rules come first. */
  addCondFormat(sheet: number, ranges: Area[], spec: CfSpec) {
    const sh = this.sheet(sheet)
    const anchor = ranges[0]
    const formulas = spec.formulas?.map((f) => this.parse(f.startsWith('=') ? f : '=' + f, sheet, anchor.r0, anchor.c0))
    const rule: CfRule = { ...spec, formulas, id: newRuleId(), priority: 1 }
    if (!formulas) delete rule.formulas
    return this.transact('Conditional formatting', (tx) => {
      tx.refetch = true
      const bumped = sh.condFormats.map((b) => ({ ...b, rules: b.rules.map((r) => ({ ...r, priority: r.priority + 1 })) }))
      tx.prop(sh, 'condFormats', [...bumped, { ranges: ranges.map((a) => ({ ...a, sheet })), rules: [rule] }])
    })
  }

  /** Remove conditional formatting from an area of the sheet, or from the whole sheet. */
  clearCondFormats(sheet: number, areas: Area[] | null) {
    const sh = this.sheet(sheet)
    return this.transact('Clear rules', (tx) => {
      tx.refetch = true
      if (!areas) return tx.prop(sh, 'condFormats', [])
      const next: CondFormat[] = []
      for (const b of sh.condFormats) {
        let ranges = b.ranges
        for (const cut of areas) ranges = ranges.flatMap((a) => subtractArea(a, cut))
        if (ranges.length) next.push(ranges === b.ranges ? b : { ...b, ranges })
      }
      tx.prop(sh, 'condFormats', next)
    })
  }

  deleteCondRule(sheet: number, id: number) {
    const sh = this.sheet(sheet)
    return this.transact('Delete rule', (tx) => {
      tx.refetch = true
      tx.prop(
        sh,
        'condFormats',
        sh.condFormats.map((b) => ({ ...b, rules: b.rules.filter((r) => r.id !== id) })).filter((b) => b.rules.length)
      )
    })
  }

  /** Move a rule up (-1, higher priority) or down (+1). */
  moveCondRule(sheet: number, id: number, dir: -1 | 1) {
    const sh = this.sheet(sheet)
    const order = sh.condFormats.flatMap((b) => b.rules).sort((a, b) => a.priority - b.priority)
    const i = order.findIndex((r) => r.id === id)
    const j = i + dir
    if (i < 0 || j < 0 || j >= order.length) return null
    ;[order[i], order[j]] = [order[j], order[i]]
    const prio = new Map(order.map((r, k) => [r.id, k + 1]))
    return this.transact('Move rule', (tx) => {
      tx.refetch = true
      tx.prop(
        sh,
        'condFormats',
        sh.condFormats.map((b) => ({ ...b, rules: b.rules.map((r) => ({ ...r, priority: prio.get(r.id)! })) }))
      )
    })
  }

  /** The sheet's rules in priority order, with formulas as text (for the Manage Rules dialog). */
  listCondFormats(sheet: number): CfListItem[] {
    const sh = this.sheet(sheet)
    return sh.condFormats
      .flatMap((b) =>
        b.rules.map((r) => ({
          id: r.id,
          type: r.type,
          priority: r.priority,
          ranges: b.ranges.map((a) => areaName(a)).join(' '),
          operator: r.operator,
          text: r.text,
          rank: r.rank,
          percent: r.percent,
          bottom: r.bottom,
          aboveAverage: r.aboveAverage,
          timePeriod: r.timePeriod,
          iconSet: r.iconSet?.set,
          colors: r.colorScale?.colors ?? (r.dataBar ? [r.dataBar.color] : undefined),
          stopIfTrue: r.stopIfTrue,
          dxf: r.dxf,
          formulas: r.formulas?.map((f) => '=' + printFormula(f, { row: b.ranges[0].r0, col: b.ranges[0].c0, sheetName: this.sheetName }))
        }))
      )
      .sort((a, b) => a.priority - b.priority)
  }

  defineName(name: string, text: string, scope: number | null = null, comment?: string) {
    const n = name.trim()
    if (!/^[A-Za-z_\\À-￿][\w.\\?À-￿]*$/.test(n) || /^[A-Za-z]{1,3}\d+$/.test(n) || /^(R|C|R\d+C\d+)$/i.test(n) || n.length > 255) throw new Error(`“${n}” isn’t a valid name. Names start with a letter or underscore, contain no spaces, and can’t look like a cell reference.`)
    const src = text.startsWith('=') ? text : '=' + text
    const ast = this.parse(src, scope ?? 0, 0, 0)
    return this.transact('Define name', (tx) => {
      const existing = this.wb.names.find((d) => d.name.toLowerCase() === n.toLowerCase() && d.scope === scope)
      const def: DefinedName = { name: n, scope, text: src.slice(1), ast, comment }
      tx.prop(this.wb, 'names', [...this.wb.names.filter((d) => d !== existing), def])
      tx.namesChanged.add(n.toLowerCase())
    })
  }

  deleteName(name: string, scope: number | null) {
    return this.transact('Delete name', (tx) => {
      tx.prop(
        this.wb,
        'names',
        this.wb.names.filter((d) => !(d.name.toLowerCase() === name.toLowerCase() && d.scope === scope))
      )
      tx.namesChanged.add(name.toLowerCase())
    })
  }

  // ---------- copy / fill ----------

  /** Cells of an area as a block (for copy, fill and paste). Formulas keep their relative AST. */
  block(a: Area): { rows: number; cols: number; cells: (Cell | undefined)[] } {
    const sh = this.sheet(a.sheet)
    const rows = a.r1 - a.r0 + 1
    const cols = a.c1 - a.c0 + 1
    const cells: (Cell | undefined)[] = new Array(rows * cols)
    sh.forEachIn(a, (r, c, cell) => {
      const own = cell.spillOf !== undefined && !cell.f ? { v: cell.v, s: cell.s } : cell
      cells[(r - a.r0) * cols + (c - a.c0)] = { ...own, spillOf: undefined, stale: undefined }
    })
    return { rows, cols, cells }
  }

  /** Write a block into a destination (tiling it over a larger destination, like Excel's paste and fill). */
  pasteTx(tx: Tx, dst: Area, block: { rows: number; cols: number; cells: (Cell | undefined)[] }, what: 'all' | 'values' | 'formats' | 'formulas' = 'all') {
    const rows = Math.max(block.rows, Math.floor((dst.r1 - dst.r0 + 1) / block.rows) * block.rows)
    const cols = Math.max(block.cols, Math.floor((dst.c1 - dst.c0 + 1) / block.cols) * block.cols)
    if (dst.r0 + rows > MAX_ROWS || dst.c0 + cols > MAX_COLS) throw new Error('The paste area extends beyond the edge of the sheet.')
    const sh = this.sheet(dst.sheet)
    for (let i = 0; i < rows; i++)
      for (let j = 0; j < cols; j++) {
        const src = block.cells[(i % block.rows) * block.cols + (j % block.cols)]
        const r = dst.r0 + i
        const c = dst.c0 + j
        const cur = sh.get(r, c)
        if (what === 'formats') {
          if (src?.s !== cur?.s) tx.setCell(dst.sheet, r, c, cur ? { ...cur, s: src?.s } : src?.s ? { v: null, s: src.s } : undefined)
          continue
        }
        let next: Cell | undefined = src ? { ...src } : undefined
        if (next?.f) {
          if (what === 'values') next = { v: next.v, s: next.s }
          else next.f = { ...next.f, ast: relocate(next.f.ast, { row: r, col: c }), array: undefined }
        }
        if (what === 'values' || what === 'formulas') next = next ? { ...next, s: cur?.s } : cur?.s ? { v: null, s: cur.s } : undefined
        tx.setCell(dst.sheet, r, c, next)
      }
  }

  /**
   * Paste Special: which parts of the copied cells to paste, an arithmetic operation with what is there,
   * Skip Blanks and Transpose (Excel's dialog). `dst` is the top-left cell, or a larger area to tile.
   */
  pasteSpecial(src: Area, dst: Area, o: PasteSpecialOptions) {
    const from = this.sheet(src.sheet)
    const to = this.sheet(dst.sheet)
    let block = this.block(src)
    const srcAt = (i: number, j: number) => (o.transpose ? { r: src.r0 + j, c: src.c0 + i } : { r: src.r0 + i, c: src.c0 + j })
    if (o.transpose) {
      const t: (Cell | undefined)[] = new Array(block.rows * block.cols)
      for (let i = 0; i < block.rows; i++) for (let j = 0; j < block.cols; j++) t[j * block.rows + i] = block.cells[i * block.cols + j]
      block = { rows: block.cols, cols: block.rows, cells: t }
    }
    const rows = Math.max(block.rows, Math.floor((dst.r1 - dst.r0 + 1) / block.rows) * block.rows)
    const cols = Math.max(block.cols, Math.floor((dst.c1 - dst.c0 + 1) / block.cols) * block.cols)
    if (dst.r0 + rows > MAX_ROWS || dst.c0 + cols > MAX_COLS) throw new Error('The paste area extends beyond the edge of the sheet.')
    const what = o.what
    return this.transact('Paste special', (tx) => {
      tx.refetch = true
      if (what === 'colWidths') {
        for (let j = 0; j < cols; j++) {
          const sc = o.transpose ? src.c0 : src.c0 + (j % block.cols)
          tx.mapSet(to.cols, dst.c0 + j, cleanInfo({ ...(to.cols.get(dst.c0 + j) ?? {}), width: from.cols.get(sc)?.width }))
        }
        return
      }
      for (let i = 0; i < rows; i++)
        for (let j = 0; j < cols; j++) {
          const bi = i % block.rows
          const bj = j % block.cols
          const s = block.cells[bi * block.cols + bj]
          const r = dst.r0 + i
          const c = dst.c0 + j
          const cur = to.get(r, c)
          const sp = srcAt(bi, bj)
          if (o.skipBlanks && (!s || (s.v === null && !s.f))) continue
          if (what === 'notes') {
            tx.mapSet(to.notes, r * 16384 + c, from.notes.get(sp.r * 16384 + sp.c))
            continue
          }
          if (what === 'validation') continue
          if (what === 'formats') {
            tx.setCell(dst.sheet, r, c, cur ? { ...cur, s: s?.s } : s?.s ? { v: null, s: s.s } : undefined)
            continue
          }
          const srcStyle = this.wb.styles.get(s?.s)
          let style = cur?.s
          if (what === 'all') style = s?.s
          else if (what === 'allExceptBorders') style = this.wb.styles.derive(s?.s, { borderTop: undefined, borderBottom: undefined, borderLeft: undefined, borderRight: undefined, borderDiagUp: undefined, borderDiagDown: undefined })
          else if (what === 'formulasNumFmt' || what === 'valuesNumFmt') style = this.wb.styles.derive(cur?.s, { numFmt: srcStyle.numFmt })
          const asValue = what === 'values' || what === 'valuesNumFmt'
          let next: Cell | undefined = s ? (asValue || !s.f ? { v: s.v } : { v: s.v, f: { ...s.f, ast: relocate(o.transpose ? transposeRefs(s.f.ast) : s.f.ast, { row: r, col: c }), array: undefined } }) : { v: null }
          if (o.op) {
            // Excel: a non-number source pastes as it is; a non-number destination is left alone; a formula
            // destination becomes =(formula)op value; numbers are combined.
            const a = cur?.v ?? null
            const y = typeof next.v === 'number' ? next.v : next.v === null ? 0 : null
            if (y !== null) {
              if (typeof a === 'string' || typeof a === 'boolean' || a instanceof CellError) continue
              const sym = { add: '+', subtract: '-', multiply: '*', divide: '/' }[o.op]
              if (cur?.f) {
                this.inputTx(tx, dst.sheet, r, c, `=(${this.formulaText(dst.sheet, r, c)!.slice(1)})${sym}${numberToText(y)}`)
                continue
              }
              const x = a ?? 0
              next = { v: o.op === 'add' ? x + y : o.op === 'subtract' ? x - y : o.op === 'multiply' ? x * y : y === 0 ? ERR.DIV0 : x / y }
              style = cur?.s
            }
          }
          if (next.v === null && !next.f && !style) tx.setCell(dst.sheet, r, c, undefined)
          else tx.setCell(dst.sheet, r, c, { ...next, ...(style ? { s: style } : {}) })
        }
      if (what === 'validation' || what === 'all') {
        // Validation rules of the source cells cover the destination (all: as Excel does on a normal paste).
        for (const dv of from.validations) {
          if (!dv.ranges.some((a) => a.r0 <= src.r1 && a.r1 >= src.r0 && a.c0 <= src.c1 && a.c1 >= src.c0)) continue
          if (what === 'all' && src.sheet === dst.sheet) continue
          const area: Area = { sheet: dst.sheet, r0: dst.r0, c0: dst.c0, r1: dst.r0 + rows - 1, c1: dst.c0 + cols - 1 }
          const others = to.validations.flatMap((v) => {
            const ranges = v.ranges.flatMap((x) => subtractArea(x, area))
            return ranges.length ? [{ ...v, ranges }] : []
          })
          tx.prop(to, 'validations', [...others, { ...dv, ranges: [area], formulas: dv.formulas?.map((f) => relocate(f, { row: area.r0, col: area.c0 })) }])
        }
      }
    })
  }

  /** Fill down/right/up/left from the edge row/column of the selection (Ctrl+D / Ctrl+R). */
  fill(a: Area, dir: 'down' | 'right' | 'up' | 'left') {
    return this.transact(`Fill ${dir}`, (tx) => {
      const src: Area =
        dir === 'down' ? { ...a, r1: a.r0 } : dir === 'up' ? { ...a, r0: a.r1 } : dir === 'right' ? { ...a, c1: a.c0 } : { ...a, c0: a.c1 }
      const dst: Area =
        dir === 'down' ? { ...a, r0: a.r0 + 1 } : dir === 'up' ? { ...a, r1: a.r1 - 1 } : dir === 'right' ? { ...a, c0: a.c0 + 1 } : { ...a, c1: a.c1 - 1 }
      if (dst.r0 > dst.r1 || dst.c0 > dst.c1) return
      this.pasteTx(tx, dst, this.block(src))
    })
  }

  /** Recalculate (F9; in manual mode this is the only time formulas update). */
  calculateNow() {
    this.engine.recalc({ volatile: true })
    this.afterRecalc(true)
  }
}

function cleanInfo<T extends object>(o: T): T | undefined {
  const out = Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined && v !== false)) as T
  return Object.keys(out).length ? out : undefined
}

export { isError, ERR }

function* range(a: number, b: number) {
  for (let i = a; i <= b; i++) yield i
}
