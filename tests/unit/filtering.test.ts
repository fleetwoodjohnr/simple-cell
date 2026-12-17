import { describe, expect, it } from 'vitest'
import { unzipSync, strFromU8 } from 'fflate'
import { Host } from '../../src/core/host'
import { hiddenRows } from '../../src/core/filter'
import { parseArea } from '../../src/core/refs'

function book(data: string[][]) {
  const h = new Host()
  const sh = h.doc.wb.sheets[0]
  const area = (ref: string) => parseArea(ref, sh.id)!
  data.forEach((row, r) => row.forEach((v, c) => { if (v) h.doc.input(sh.id, r, c, v) }))
  const hidden = () => [...sh.rowInfo].filter(([, v]) => v.hidden).map(([r]) => r).sort((a, b) => a - b)
  return { h, sh, area, hidden, id: sh.id }
}

describe('column filters', () => {
  it('narrows the checklist with other criteria and retains rows hidden by hand', () => {
    const { h, area, hidden, id } = book([['Name', 'Region'], ['A', 'East'], ['B', 'West'], ['C', 'East'], ['', 'West']])
    h.toggleAutoFilter(id, area('A1:B5'))
    h.doc.hide(id, 'row', [2], true)
    h.setFilter(id, 'sheet', 1, { values: ['East'] })
    expect(h.filterValues(id, 'sheet', 0)).toMatchObject({ values: ['A', 'C'], blanks: false })
    h.setFilter(id, 'sheet', 0, { values: ['C'] })
    expect(h.filterValues(id, 'sheet', 0)).toMatchObject({ values: ['A', 'C'], current: { values: ['C'] } })
    h.clearSheetFilters(id)
    expect(hidden()).toEqual([2])
  })

  it('uses the original range for ranks and averages, including cutoff ties', () => {
    const { h, area, hidden, id } = book([['Group', 'Score'], ['X', '10'], ['X', '10'], ['X', '7'], ['Y', '20'], ['X', '']])
    h.toggleAutoFilter(id, area('A1:B6'))
    h.setFilter(id, 'sheet', 0, { values: ['X'] })
    h.setFilter(id, 'sheet', 1, { top10: { top: true, val: 50, percent: true } })
    expect(hidden()).toEqual([3, 4, 5])
    h.setFilter(id, 'sheet', 1, { dynamic: { type: 'aboveAverage' } })
    expect(hidden()).toEqual([1, 2, 3, 4, 5])
  })

  it('matches calendar date groups and local periods in the 1904 date system', () => {
    const { h, sh, area, hidden, id } = book([['Date']])
    h.doc.wb.date1904 = true
    ;['12/31/2025', '1/1/2026 9:00', '1/2/2026', '7/1/2026', '1/20/2027'].forEach((v, i) => h.doc.input(id, i + 1, 0, v))
    h.toggleAutoFilter(id, area('A1:A6'))
    expect(h.filterValues(id, 'sheet', 0)?.dates).toContainEqual({ year: 2026, month: 1, day: 1 })
    h.setFilter(id, 'sheet', 0, { dateGroups: [{ year: 2026, month: 1 }] })
    expect(hidden()).toEqual([1, 4, 5])
    h.setFilter(id, 'sheet', 0, { dynamic: { type: 'M1' } })
    expect(hidden()).toEqual([1, 4])
    const when = new Date(2026, 0, 1, 18)
    expect([...hiddenRows(h.doc.wb, sh, { area: area('A1:A6'), columns: [{ col: 0, dynamic: { type: 'yearToDate' } }] }, undefined, when)]).toEqual([1, 3, 4, 5])
  })

  it('round trips native date, visual, and dynamic criteria and applies them after reopening', async () => {
    const { h, area, id } = book([['Date', 'Value', 'Icon', 'Amount'], ['1/2/2025', '1', '1', '20'], ['2/3/2025', '2', '10', '10'], ['1/3/2025', '3', '30', '12']])
    h.toggleAutoFilter(id, area('A1:D4'))
    h.doc.format([area('B2:B3')], { fill: '#FF0000' })
    h.doc.addCondFormat(id, [area('C2:C4')], { type: 'iconSet', iconSet: { set: '3Arrows', cfvo: [{ type: 'num', val: '0' }, { type: 'num', val: '5' }, { type: 'num', val: '20' }] } })
    h.setFilter(id, 'sheet', 0, { dateGroups: [{ year: 2025, month: 1 }] })
    h.setFilter(id, 'sheet', 1, { visual: { by: 'fill', color: '#ff0000' } })
    h.setFilter(id, 'sheet', 2, { visual: { by: 'icon', icon: { set: '3Arrows', i: 0 } } })
    h.setFilter(id, 'sheet', 3, { dynamic: { type: 'aboveAverage' } })
    const { data } = await h.save('xlsx')
    const files = unzipSync(data)
    const xml = strFromU8(files['xl/worksheets/sheet1.xml'])
    expect(xml).toContain('<dateGroupItem year="2025" month="1" dateTimeGrouping="month"/>')
    expect(xml).toContain('<colorFilter dxfId="')
    expect(xml).toContain('<iconFilter iconSet="3Arrows" iconId="0"/>')
    expect(xml).toContain('<dynamicFilter type="aboveAverage"/>')
    const back = await Host.open(data, 'xlsx')
    const restored = back.doc.wb.sheets[0]
    expect(back.reapplySheetFilters(restored.id).ok).toBe(true)
    expect(back.meta().sheets[0].filtered.sort()).toEqual([2, 3])
  })
})

describe('Advanced Filter', () => {
  it('evaluates formula criteria and AND/OR groups, switches modes, and undoes the change', () => {
    const { h, id, area, hidden } = book([
      ['Name', 'Region', 'Score', '', 'Region', 'Score', 'Computed'],
      ['Ann', 'West', '8', '', '= "="' + '&"West"', '>6', '=C2<$C$3'],
      ['Bob', 'East', '10', '', 'East', '>9'],
      ['Ana', 'West', '12'],
      ['Ben', 'East', '4']
    ])
    h.toggleAutoFilter(id, area('A1:C5'))
    h.setFilter(id, 'sheet', 0, { values: ['Ana'] })
    expect(h.advancedFilter({ list: area('A1:C5'), criteria: area('E1:G3'), unique: false }).ok).toBe(true)
    expect(hidden()).toEqual([3, 4])
    expect(h.doc.sheet(id).autoFilter).toBeNull()
    h.doc.undo()
    expect(hidden()).toEqual([1, 2, 4])
    h.doc.redo()
    h.doc.input(id, 1, 5, '>8')
    h.reapplySheetFilters(id)
    expect(hidden()).toEqual([1, 3, 4])
    h.clearSheetFilters(id)
    expect(hidden()).toEqual([])
  })

  it('copies unique projected values to a different sheet and protects occupied output', () => {
    const { h, id, area, hidden } = book([['Region', 'Total'], ['West', '=2+1'], ['West', '3'], ['East', '4']])
    const target = h.doc.wb.addSheet('Extract')
    h.doc.input(target.id, 0, 0, 'Total')
    h.doc.input(target.id, 0, 1, 'Region')
    h.doc.input(target.id, 1, 0, 'Occupied')
    const request = { list: area('A1:B4'), destination: parseArea('A1:B1', target.id)!, unique: true }
    expect(h.advancedFilter(request).conflict).toMatchObject({ r0: 0, r1: 2 })
    expect(target.get(1, 0)?.v).toBe('Occupied')
    expect(h.advancedFilter(request, true).ok).toBe(true)
    expect([target.get(1, 0), target.get(1, 1), target.get(2, 0)].map((cell) => cell?.v)).toEqual([3, 'West', 4])
    expect(target.get(1, 0)?.f).toBeUndefined()
    expect(hidden()).toEqual([])
    h.doc.undo()
    expect(target.get(1, 0)?.v).toBe('Occupied')
    expect(h.doc.value(id, 1, 1)).toBe(3)
  })

  it('saves and restores in-place visibility and criteria', async () => {
    const { h, area } = book([['Name', '', 'Name'], ['Apple', '', 'Ap'], ['Apple'], ['Banana']])
    h.advancedFilter({ list: area('A1:A4'), criteria: area('C1:C2'), unique: true })
    const back = await Host.open((await h.save('xlsx')).data, 'xlsx')
    const s = back.doc.wb.sheets[0].id
    expect(back.meta().sheets[0].filtered).toEqual([2, 3])
    expect(back.advancedFilterSetup(s)).toMatchObject({ criteria: { c0: 2 }, unique: true })
    back.clearSheetFilters(s)
    expect(back.meta().sheets[0].filtered).toEqual([])
  })
})
