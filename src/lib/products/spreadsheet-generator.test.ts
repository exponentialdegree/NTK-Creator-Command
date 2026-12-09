import assert from 'node:assert/strict';
import test from 'node:test';
import ExcelJS from 'exceljs';
import { buildFormulaExcelWorkbook, type SpreadsheetSpec } from './spreadsheet-generator';

const demo: SpreadsheetSpec = {
  title: 'Offline spreadsheet regression',
  brandColor: '#345678',
  currencySymbol: '₦',
  categories: ['Income only', 'Art "A"?*', 'Art "A"z'],
  rows: [
    { date: '2026-01-01', description: 'Paid work', category: 'Income only', type: 'Income', amount: 1000 },
    { date: '2026-01-02', description: 'Returned costs', category: 'Art "A"?*', type: 'Income', amount: 200 },
    { date: '2026-01-03', description: 'Assets', category: 'art "a"?*', type: 'Expense', amount: 75 },
    { date: '2026-01-04', description: 'Supplies', category: 'Art "A"z', type: 'Expense', amount: 25 },
  ],
};

async function readResult(spec: SpreadsheetSpec) {
  const result = await buildFormulaExcelWorkbook(spec);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(Uint8Array.from(result.buffer).buffer);
  return { result, tracker: wb.getWorksheet('Data Tracker')!, dashboard: wb.getWorksheet('Dashboard')! };
}

test('real XLSX and web chart agree on expense-only totals and literal category matching', async () => {
  const { result, dashboard, tracker } = await readResult(demo);
  assert.equal(result.totalIncome, 1200);
  assert.equal(result.totalExpense, 100);
  assert.equal(result.netBalance, 1100);
  assert.deepEqual(result.chartSummary.map((row) => row.total), [0, 75, 25]);
  assert.equal(tracker.getCell('E6').result, 1300);
  assert.equal(dashboard.getCell('B2').result, 1200);
  assert.equal(dashboard.getCell('B3').result, 100);
  assert.equal(dashboard.getCell('B4').result, 1100);
  assert.equal(dashboard.getCell('B5').result, 325);
  assert.equal(dashboard.getCell('B7').result, 0);
  assert.equal(dashboard.getCell('B8').result, 75);
  assert.equal(dashboard.getCell('B9').result, 25);
  assert.equal(dashboard.getCell('C8').result, .75);
  assert.equal(dashboard.getCell('C9').result, .25);
  assert.match(dashboard.getCell('B8').formula, /=A8/);
  assert.match(dashboard.getCell('B8').formula, /="Expense"/);
  assert.ok(!dashboard.getCell('B8').formula.includes(demo.categories[1]));
});

test('empty spreadsheet has zero totals and no circular references', async () => {
  const { result, dashboard, tracker } = await readResult({ ...demo, rows: [] });
  assert.equal(result.netBalance, 0);
  assert.equal(tracker.getCell('E2').formula, '0');
  assert.equal(tracker.getCell('E2').result, 0);
  assert.equal(tracker.getCell('F2').formula, '0');
  assert.equal(dashboard.getCell('B5').formula, '0');
  assert.equal(dashboard.getCell('B5').result, 0);
});

test('income-only data never shows an expense percentage', async () => {
  const { result, dashboard } = await readResult({ ...demo, rows: demo.rows.slice(0, 2) });
  assert.equal(result.totalExpense, 0);
  for (const ref of ['C7', 'C8', 'C9']) {
    assert.equal(dashboard.getCell(ref).result, 0);
    assert.match(dashboard.getCell(ref).formula, /IF\(\$B\$3=0,0,/);
  }
});
