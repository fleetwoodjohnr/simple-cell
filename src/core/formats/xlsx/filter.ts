// AutoFilter in SpreadsheetML: <autoFilter> in worksheets and tables.
import { dateParts, isDynamicFilter, type AutoFilter, type DateGroup, type FilterColumn, type FilterOp } from '../../filter'
import type { Style } from '../../model/styles'
import { areaName, parseArea } from '../../refs'
import { esc } from '../opc'
import { attr, boolAttr, elements, kid, kids, numAttr, parseXml, serialize, type El } from '../xml'

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'

/** The criteria inside an <autoFilter> element (its range comes from the caller for tables). */
export function readFilterColumns(root: El, dxfs: Style[] = []): { columns: FilterColumn[]; carry?: string } {
  const columns: FilterColumn[] = []
  for (const fc of kids(root, 'filterColumn')) {
    const col = numAttr(fc, 'colId') ?? 0
    const f: FilterColumn = { col }
    const inner = elements(fc)
    const filters = kid(fc, 'filters')
    const custom = kid(fc, 'customFilters')
    const top = kid(fc, 'top10')
    const dynamic = kid(fc, 'dynamicFilter')
    const color = kid(fc, 'colorFilter')
    const icon = kid(fc, 'iconFilter')
    const plain = inner.length === 1
    const type = attr(dynamic, 'type') ?? ''
    const groups = kids(filters, 'dateGroupItem')
    const values = kids(filters, 'filter')
    const calendar = attr(filters, 'calendarType')
    if (fc.hasAttribute('hiddenButton')) f.hiddenButton = boolAttr(fc, 'hiddenButton')
    if (fc.hasAttribute('showButton')) f.showButton = boolAttr(fc, 'showButton')
    if (plain && filters && (!calendar || calendar === 'none' || calendar === 'gregorian') && groups.length + values.length === elements(filters).length) {
      f.values = values.map((x) => attr(x, 'val') ?? '')
      if (groups.length) f.dateGroups = groups.map(readDateGroup)
      if (boolAttr(filters, 'blank')) f.blanks = true
    } else if (plain && custom) {
      f.custom = { conds: kids(custom, 'customFilter').map((x) => ({ op: (attr(x, 'operator') ?? 'equal') as FilterOp, val: attr(x, 'val') ?? '' })) }
      if (boolAttr(custom, 'and')) f.custom.and = true
    } else if (plain && top) {
      f.top10 = { top: !['0', 'false'].includes(attr(top, 'top') ?? ''), percent: boolAttr(top, 'percent'), val: numAttr(top, 'val') ?? 10, filterVal: numAttr(top, 'filterVal') ?? undefined }
    } else if (plain && dynamic && isDynamicFilter(type)) {
      f.dynamic = { type, val: numAttr(dynamic, 'val') ?? undefined, maxVal: numAttr(dynamic, 'maxVal') ?? undefined }
    } else if (plain && color) {
      const by = ['0', 'false'].includes(attr(color, 'cellColor') ?? '') ? 'fontColor' : 'fill'
      const dxfId = numAttr(color, 'dxfId')
      if (dxfId === null || dxfs[dxfId]) f.visual = { by, color: dxfId === null ? null : dxfs[dxfId][by === 'fill' ? 'fill' : 'color'] ?? null, dxfId: dxfId ?? undefined }
    } else if (plain && icon) {
      const set = attr(icon, 'iconSet')
      const i = numAttr(icon, 'iconId')
      if (set && (set === 'NoIcons' || i !== null)) f.visual = { by: 'icon', icon: set === 'NoIcons' ? null : { set, i: i! } }
    }
    if (!f.values && !f.custom && !f.top10 && !f.dynamic && !f.visual) f.raw = serialize(fc).replace(/ xmlns="[^"]*"/, '')
    columns.push(f)
  }
  const rest = elements(root).filter((e) => e.localName !== 'filterColumn')
  return { columns, carry: rest.length ? rest.map((e) => serialize(e).replace(/ xmlns="[^"]*"/, '')).join('') : undefined }
}

export function readAutoFilter(xml: string, sheet: number, dxfs?: Style[]): AutoFilter | null {
  try {
    const root = parseXml(`<w ${NS}>${xml}</w>`).documentElement.firstChild as El
    const area = parseArea(attr(root, 'ref') ?? '', sheet)
    if (!area) return null
    return { area, ...readFilterColumns(root, dxfs) }
  } catch {
    return null
  }
}

function readDateGroup(el: El): DateGroup {
  const group: DateGroup = { year: numAttr(el, 'year') ?? 0 }
  const depth = dateParts.indexOf(attr(el, 'dateTimeGrouping') as typeof dateParts[number])
  for (const part of dateParts.slice(1, depth + 1)) {
    const value = numAttr(el, part)
    if (value !== null) group[part] = value
  }
  return group
}

function dateGroupXml(group: DateGroup): string {
  const parts = dateParts.filter((part) => group[part] !== undefined)
  return `<dateGroupItem ${parts.map((name) => `${name}="${group[name]}"`).join(' ')} dateTimeGrouping="${parts.at(-1)}"/>`
}

type ColorId = (style: Style, existing?: number) => number

export function filterColumnsXml(columns: FilterColumn[], colorId?: ColorId): string {
  return columns
    .map((f) => {
      if (f.raw) return f.raw
      let inner = ''
      if (f.values || f.dateGroups) inner = `<filters${f.blanks ? ' blank="1"' : ''}>${(f.values ?? []).map((v) => `<filter val="${esc(v)}"/>`).join('')}${(f.dateGroups ?? []).map(dateGroupXml).join('')}</filters>`
      else if (f.custom) inner = `<customFilters${f.custom.and ? ' and="1"' : ''}>${f.custom.conds.map((c) => `<customFilter${c.op !== 'equal' ? ` operator="${c.op}"` : ''} val="${esc(c.val)}"/>`).join('')}</customFilters>`
      else if (f.top10) inner = `<top10${f.top10.top ? '' : ' top="0"'}${f.top10.percent ? ' percent="1"' : ''} val="${f.top10.val}"${f.top10.filterVal !== undefined ? ` filterVal="${f.top10.filterVal}"` : ''}/>`
      else if (f.dynamic) inner = `<dynamicFilter type="${esc(f.dynamic.type)}"${f.dynamic.val !== undefined ? ` val="${f.dynamic.val}"` : ''}${f.dynamic.maxVal !== undefined ? ` maxVal="${f.dynamic.maxVal}"` : ''}/>`
      else if (f.visual?.by === 'icon') inner = `<iconFilter iconSet="${esc(f.visual.icon?.set ?? 'NoIcons')}"${f.visual.icon ? ` iconId="${f.visual.icon.i}"` : ''}/>`
      else if (f.visual) {
        const { color, by, dxfId } = f.visual
        const id = color && colorId ? colorId(by === 'fill' ? { fill: color } : { color }, dxfId) : dxfId
        inner = `<colorFilter${by === 'fontColor' ? ' cellColor="0"' : ''}${id !== undefined ? ` dxfId="${id}"` : ''}/>`
      }
      else if (f.blanks !== undefined) inner = `<filters blank="${f.blanks ? 1 : 0}"/>`
      return `<filterColumn colId="${f.col}"${f.hiddenButton !== undefined ? ` hiddenButton="${+f.hiddenButton}"` : ''}${f.showButton !== undefined ? ` showButton="${+f.showButton}"` : ''}>${inner}</filterColumn>`
    })
    .join('')
}

export function autoFilterXml(af: AutoFilter, colorId?: ColorId): string {
  const inner = filterColumnsXml(af.columns, colorId) + (af.carry ?? '')
  return `<autoFilter ref="${areaName(af.area)}"${inner ? `>${inner}</autoFilter>` : '/>'}`
}
