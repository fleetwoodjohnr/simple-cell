import { useEffect, useState } from 'react'
import { areaName, parseSheetArea, quoteSheet } from '@/core/refs'
import type { Area } from '@/core/engine/values'
import type { AdvancedFilterRequest } from '@/core/advanced-filter'
import { Btn, Field, Modal, inputCls } from '../ui'
import { markDirty } from '../state/documents'
import { currentRegion } from './commands'
import { closeDialog, focusGrid } from './focus'
import * as A from './actions'

export function AdvancedFilterDialog() {
  const c = A.ctx()
  const [list, setList] = useState('')
  const [criteria, setCriteria] = useState('')
  const [destination, setDestination] = useState('')
  const [copy, setCopy] = useState(false)
  const [unique, setUnique] = useState(false)
  const [ready, setReady] = useState(false)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [conflict, setConflict] = useState<Area | null>(null)
  const sheet = c?.view.sheet ?? 0
  const label = (area: Area) => {
    const name = c?.book.meta.sheets.find((s) => s.id === area.sheet)?.name
    return (area.sheet !== sheet && name ? quoteSheet(name) + '!' : '') + areaName(area)
  }

  useEffect(() => {
    if (!c) return
    let live = true
    const selected = c.view.sel.ranges.at(-1)!
    const { r, c: col } = c.view.sel.active
    const table = c.book.meta.tables.find((t) => t.sheet === sheet && r >= t.area.r0 && r <= t.area.r1 && col >= t.area.c0 && col <= t.area.c1)
    const guess = selected.r0 !== selected.r1 || selected.c0 !== selected.c1 ? selected
      : table ? { ...table.area, r1: table.area.r1 - (table.totalsRow ? 1 : 0) } : currentRegion(c)
    void Promise.all([c.book.api.advancedFilterSetup(sheet), guess]).then(([setup, range]) => {
      if (!live) return
      setList(label(setup.list ?? { ...range, sheet }))
      if (setup.criteria) setCriteria(label(setup.criteria))
      if (setup.destination) setDestination(label(setup.destination))
      setUnique(setup.unique)
      setReady(true)
    }).catch(() => { if (live) setError('Could not load the filter ranges.') })
    return () => { live = false }
  }, [c?.tab, sheet])

  const resolve = (text: string): Area | null => {
    if (!c) return null
    const id = (name: string) => c.book.meta.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id
    const address = parseSheetArea(text, sheet, id)
    if (address) return address
    const key = text.trim().toLowerCase()
    const name = c.book.meta.names.find((n) => n.name.toLowerCase() === key && n.scope === sheet)
      ?? c.book.meta.names.find((n) => n.name.toLowerCase() === key && n.scope === null)
    if (name) return parseSheetArea(name.text, name.scope ?? sheet, id)
    const table = c.book.meta.tables.find((t) => t.name.toLowerCase() === key)
    return table ? { ...table.area, sheet: table.sheet, r1: table.area.r1 - (table.totalsRow ? 1 : 0) } : null
  }

  const done = () => { closeDialog(); focusGrid() }
  const run = async (overwrite = false) => {
    if (!c || !ready || busy) return
    const source = resolve(list)
    const rules = criteria.trim() ? resolve(criteria) : undefined
    const target = copy ? resolve(destination) : undefined
    if (!source) return setError('Enter a valid list range.')
    if (criteria.trim() && !rules) return setError('Enter a valid criteria range.')
    if (copy && !target) return setError('Enter a valid copy destination.')
    const request: AdvancedFilterRequest = { list: source, criteria: rules ?? undefined, destination: target ?? undefined, unique }
    setBusy(true)
    setError('')
    try {
      const result = await c.book.api.advancedFilter(request, overwrite)
      if (!result.ok) setError(result.error)
      else if (result.conflict) setConflict(result.conflict)
      else { markDirty(c.tab); done() }
    } catch {
      setError('Could not apply the advanced filter.')
    } finally { setBusy(false) }
  }
  return (
    <Modal open onOpenChange={(open) => { if (!open && !busy) done() }} title="Advanced Filter" width={420}
      footer={<>
        <Btn disabled={busy} onClick={conflict ? () => setConflict(null) : done}>{conflict ? 'Back' : 'Cancel'}</Btn>
        <Btn variant="primary" disabled={!ready || busy} onClick={() => void run(!!conflict)}>{conflict ? 'Replace cells' : 'OK'}</Btn>
      </>}>
      {conflict ? <p role="alert">The results will replace existing cells in {label(conflict)}.</p> : <div className="space-y-3">
        <fieldset className="flex flex-wrap gap-3">
          <legend className="sr-only">Action</legend>
          <label className="flex items-center gap-2"><input type="radio" name="advanced-action" checked={!copy} onChange={() => setCopy(false)} />Filter the list in place</label>
          <label className="flex items-center gap-2"><input type="radio" name="advanced-action" checked={copy} onChange={() => setCopy(true)} />Copy to another location</label>
        </fieldset>
        <Field label="List range"><input aria-label="List range" className={inputCls} value={list} onChange={(e) => setList(e.target.value)} /></Field>
        <Field label="Criteria range"><input aria-label="Criteria range" className={inputCls} value={criteria} onChange={(e) => setCriteria(e.target.value)} /></Field>
        <Field label="Copy to"><input aria-label="Copy to" className={inputCls} disabled={!copy} value={destination} onChange={(e) => setDestination(e.target.value)} /></Field>
        <label className="flex items-center gap-2"><input type="checkbox" checked={unique} onChange={(e) => setUnique(e.target.checked)} />Unique records only</label>
      </div>}
      {error && <p className="mt-2 text-danger" role="alert">{error}</p>}
    </Modal>
  )
}
