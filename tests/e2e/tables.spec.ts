import { test, expect, type Page } from '@playwright/test'
import { launch, quit, newWorkbook, typeCell, goto, cell, MOD, keyFor, holdWorkerReply } from './helpers'

const hiddenRows = (page: Page) =>
  page.evaluate(() => {
    const sc = (window as any).__sc
    const tab = sc.get().active
    const m = sc.books.get(tab).sheetMeta(sc.getView(tab).sheet)
    return m.rows.filter(([, h]: [number, number]) => h === 0).map(([r]: [number, number]) => r).sort((a: number, b: number) => a - b)
  })

test('filter search waits for its values before it can hide rows', async () => {
  const { app, page } = await launch()
  try {
    await newWorkbook(page)
    for (const [ref, value] of [['F1', 'Name'], ['F2', 'Ann'], ['F3', 'Bob']]) await typeCell(page, ref, value)
    await goto(page, 'F2')
    await page.keyboard.press(keyFor('data.filter'))
    const release = await holdWorkerReply(page, 'filterValues')
    await page.getByTestId('filter-button-F1').click()
    const menu = page.getByTestId('filter-menu')
    await expect(menu.getByLabel('Search values')).toBeDisabled()
    await expect(menu.getByRole('button', { name: 'OK', exact: true })).toBeDisabled()
    expect(await hiddenRows(page)).toEqual([])
    await release()
    await menu.getByLabel('Search values').fill('bo')
    await menu.getByLabel('Search values').press('Enter')
    await expect.poll(() => hiddenRows(page)).toEqual([1])
  } finally {
    await quit(app)
  }
})

test('tables: Ctrl+T, total row, header filter menu, Ctrl+Shift+L', async () => {
  const { app, page } = await launch()
  try {
    await newWorkbook(page)
    const data = [
      ['Region', 'Item', 'Units'],
      ['East', 'Pens', '10'],
      ['West', 'Ink', '5'],
      ['East', 'Paper', '25'],
      ['North', 'Pens', '7']
    ]
    for (const [r, row] of data.entries()) for (const [c, v] of row.entries()) await typeCell(page, `${'ABC'[c]}${r + 1}`, v)
    await goto(page, 'B3')
    await page.keyboard.press(`${MOD}+t`)
    await expect(page.getByLabel('Table range')).toHaveValue('$A$1:$C$5')
    await page.getByRole('button', { name: 'OK', exact: true }).click()
    // Table Design appears while the cursor is in the table.
    await page.getByTestId('ribbon-tab-table').click()
    await page.getByLabel('Total row').click()
    await expect(page.getByLabel('Total row')).toBeChecked()
    await expect.poll(() => cell(page, 'C6')).toBe(47)
    expect(await cell(page, 'A6')).toBe('Total')
    // Filter from the header button: untick West and North.
    await page.getByTestId('filter-button-A1').click()
    const menu = page.getByTestId('filter-menu')
    await expect(menu.getByText('North')).toBeVisible()
    await menu.getByLabel('West').uncheck()
    await menu.getByLabel('North').uncheck()
    await menu.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => hiddenRows(page)).toEqual([2, 4])
    await expect.poll(() => cell(page, 'C6')).toBe(35) // SUBTOTAL skips the filtered rows
    await expect(page.getByTestId('filter-button-A1')).toHaveAccessibleName(/filtered/)
    // A condition on another column.
    await page.getByTestId('filter-button-C1').click()
    await menu.getByLabel('Number Filters', { exact: true }).selectOption('greaterThan')
    await menu.getByLabel('Condition value').fill('20')
    await menu.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => hiddenRows(page)).toEqual([1, 2, 4])
    await page.keyboard.press(`${MOD}+z`)
    await page.keyboard.press(`${MOD}+z`)
    await expect.poll(() => hiddenRows(page)).toEqual([])
    // Ctrl+Shift+L on plain data outside the table: a sheet AutoFilter.
    await typeCell(page, 'F1', 'Name')
    await typeCell(page, 'F2', 'Ann')
    await typeCell(page, 'F3', 'Bob')
    await goto(page, 'F2')
    await page.keyboard.press(keyFor('data.filter'))
    await expect(page.getByTestId('filter-button-F1')).toBeVisible()
    await page.getByTestId('filter-button-F1').click()
    await menu.getByLabel('Search values').fill('bo')
    await menu.getByLabel('Search values').press('Enter')
    await expect.poll(() => hiddenRows(page)).toEqual([1])
    await page.keyboard.press(keyFor('data.filter'))
    await expect(page.getByTestId('filter-button-F1')).toHaveCount(0)
    await expect.poll(() => hiddenRows(page)).toEqual([])
    await page.screenshot({ path: 'test-results/tables.png' })
  } finally {
    await quit(app)
  }
})

test('AutoFit leaves a filter header’s title clear of its button (bold table header)', async () => {
  const { app, page } = await launch()
  const width = (col: number) =>
    page.evaluate((col) => {
      const sc = (window as any).__sc
      const tab = sc.get().active
      return new Map(sc.books.get(tab).sheetMeta(sc.getView(tab).sheet).cols).get(col) as number | undefined
    }, col)
  try {
    await newWorkbook(page)
    for (const [ref, value] of [['A1', 'Quarterly revenue by region'], ['B1', 'Units'], ['A2', 'East'], ['B2', '5'], ['A3', 'West'], ['B3', '7']]) await typeCell(page, ref, value)
    await goto(page, 'A1')
    await page.evaluate(() => (window as any).__sc.runCommand('fmt.autofitCols'))
    await expect.poll(() => width(0)).toBeGreaterThan(0)
    const plain = (await width(0))!
    await page.keyboard.press(`${MOD}+t`)
    await page.getByRole('button', { name: 'OK', exact: true }).click()
    await expect(page.getByTestId('filter-button-A1')).toBeVisible()
    await goto(page, 'A1')
    await page.keyboard.press('Shift+ArrowRight')
    await page.evaluate(() => (window as any).__sc.runCommand('fmt.autofitCols'))
    // Bold text plus the 19 px button: wider than the plain fit by more than the button alone.
    await expect.poll(async () => (await width(0)) ?? 0).toBeGreaterThan(plain + 19)
  } finally {
    await quit(app)
  }
})

test('filter search adds new matches to an existing selection', async () => {
  const { app, page } = await launch()
  try {
    await newWorkbook(page)
    for (const [ref, value] of [['A1', 'Name'], ['A2', 'Ann'], ['A3', 'Bob'], ['A4', 'Cara']]) await typeCell(page, ref, value)
    await goto(page, 'A1')
    await page.keyboard.press(keyFor('data.filter'))
    await page.getByTestId('filter-button-A1').click()
    const menu = page.getByTestId('filter-menu')
    await menu.getByLabel('(Select All)', { exact: true }).uncheck()
    await menu.getByLabel('Ann', { exact: true }).check()
    await menu.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => hiddenRows(page)).toEqual([2, 3])
    await page.getByTestId('filter-button-A1').click()
    await menu.getByLabel('Search values').fill('bo')
    await menu.getByLabel('Add current selection to filter').check()
    await menu.getByLabel('Search values').press('Enter')
    await expect.poll(() => hiddenRows(page)).toEqual([3])
  } finally {
    await quit(app)
  }
})

test('Advanced Filter copies unique matching values and can filter in place', async () => {
  const { app, page } = await launch()
  try {
    await newWorkbook(page)
    for (const [ref, value] of [['A1', 'Item'], ['A2', 'Pens'], ['A3', 'Pens'], ['A4', 'Paper'], ['A5', 'Ink'], ['C1', 'Item'], ['C2', 'P']]) await typeCell(page, ref, value)
    await goto(page, 'A1')
    const open = async () => {
      await page.evaluate(() => (window as any).__sc.runCommand('data.advancedFilter'))
      return page.getByRole('dialog', { name: 'Advanced Filter' })
    }
    let dialog = await open()
    await expect(dialog.getByLabel('List range')).toHaveValue('A1:A5')
    await dialog.getByLabel('Criteria range').fill('C1:C2')
    await dialog.getByLabel('Copy to another location').check()
    await dialog.getByLabel('Copy to', { exact: true }).fill("'Sheet1'!E1")
    await dialog.getByLabel('Unique records only').check()
    await dialog.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => cell(page, 'E3')).toBe('Paper')
    expect(await cell(page, 'E2')).toBe('Pens')
    expect(await hiddenRows(page)).toEqual([])
    dialog = await open()
    await expect(dialog.getByLabel('Criteria range')).toHaveValue('C1:C2')
    await dialog.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => hiddenRows(page)).toEqual([4])
    await page.evaluate(() => (window as any).__sc.runCommand('data.clearFilter'))
    await expect.poll(() => hiddenRows(page)).toEqual([])
  } finally {
    await quit(app)
  }
})

test('date groups, bottom items, and Clear work from the filter menus', async () => {
  const { app, page } = await launch()
  try {
    await newWorkbook(page)
    for (const [ref, value] of [
      ['A1', 'Date'], ['B1', 'Score'], ['A2', '1/2/2025'], ['B2', '30'], ['A3', '1/3/2025'], ['B3', '20'], ['A4', '1/2/2026'], ['B4', '5']
    ]) await typeCell(page, ref, value)
    await goto(page, 'A1')
    await page.keyboard.press(keyFor('data.filter'))
    const menu = page.getByTestId('filter-menu')
    await page.getByTestId('filter-button-A1').click()
    await expect(menu.getByLabel('Date Filters', { exact: true })).toBeVisible()
    await menu.getByLabel('(Select All)', { exact: true }).uncheck()
    await menu.getByLabel('2025', { exact: true }).check()
    await menu.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => hiddenRows(page)).toEqual([3])
    await page.getByTestId('filter-button-B1').click()
    await menu.getByLabel('Number Filters', { exact: true }).selectOption('rank')
    await menu.getByLabel('Rank direction').selectOption('bottom')
    await menu.getByLabel('Rank amount').fill('2')
    await menu.getByRole('button', { name: 'OK', exact: true }).click()
    await expect.poll(() => hiddenRows(page)).toEqual([1, 3])
    await page.evaluate(() => (window as any).__sc.runCommand('data.clearFilter'))
    await expect.poll(() => hiddenRows(page)).toEqual([])
  } finally {
    await quit(app)
  }
})
