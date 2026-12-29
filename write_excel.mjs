import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const [source, destination] = process.argv.slice(2);
if (!source || !destination) throw new Error('Usage: node write_excel.mjs input.json output.xlsx');
const data = JSON.parse(await fs.readFile(source, 'utf8'));
const workbook = Workbook.create();
const sheet = workbook.worksheets.add(data.sheet);
const rows = [data.headers, ...data.rows];
const last = rows.length;
// 18 columns end at R. The corrected Excel has two more.
const end = String.fromCharCode(64 + data.headers.length);
const grid = sheet.getRange(`A1:${end}${last}`);
// Declare text columns before writes to retain 0003, UP/34/... and Hindi digits.
grid.setNumberFormat('@');
grid.values = rows.map(row => row.map(value => typeof value === 'string' && value.startsWith('=') ? "'" + value : value));
grid.format.font = { name: 'Nirmala UI', size: 10 };
grid.format.verticalAlignment = 'center';
grid.format.rowHeight = 20;
grid.format.horizontalAlignment = 'left';
const widths = {Page: 10, Data: 10, SerialNo: 12, LoksabhaName: 32, AssemblyName: 32,
  Booth: 85, Part: 10, Section: 32, Epic: 24, NirvachakName: 30, RelativeType: 18,
  RelativeName: 30, Age: 8, House: 16, Gender: 15, MobileNo: 18,
  NirvachakNameEng: 32, RelativeNameEng: 32, BoothEng: 85, SectionEng: 32};
data.headers.forEach((name, index) => {
  const range = sheet.getRangeByIndexes(0, index, last, 1);
  range.format.columnWidth = widths[name] ?? 24;
  if (['Age', 'SerialNo'].includes(name)) range.setNumberFormat('0');
});
sheet.getRange(`A1:${end}1`).format.fill = '#F2F2F2';
sheet.getRange(`A1:${end}1`).format.font.bold = true;
sheet.getRange(`A1:${end}1`).format.horizontalAlignment = 'center';
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(3);
sheet.showGridLines = false;
const table = sheet.tables.add(`A1:${end}${last}`, true, 'VoterRecords');
table.style = 'TableStyleLight1';
sheet.getRange(`A1:${end}1`).format.font.color = '#202020';
if (data.cover_sheet) {
  const cover = data.cover_sheet;
  const details = workbook.worksheets.add(cover.sheet);
  const values = [cover.headers, ...cover.rows];
  const range = details.getRangeByIndexes(0, 0, values.length, cover.headers.length);
  range.setNumberFormat('@');
  range.values = values.map(row => row.map(v => typeof v === 'string' && v.startsWith('=') ? "'" + v : v));
  range.format.font = { name: 'Nirmala UI', size: 10 };
  range.format.rowHeight = 22;
  range.format.verticalAlignment = 'top';
  cover.headers.forEach((header, index) => {
    const column = details.getRangeByIndexes(0, index, values.length, 1);
    column.format.columnWidth = ['Cover text', 'Count validation'].includes(header) ? 64 : Math.max(22, header.length + 4);
  });
  const heading = details.getRangeByIndexes(0, 0, 1, cover.headers.length);
  heading.format.fill = '#F2F2F2';
  heading.format.font.bold = true;
  details.freezePanes.freezeRows(1);
}
workbook.recalculate();
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(destination);
// Keep the exact 18-column sheet. Technical evidence stays in the sidecar folder.
if (data.preview_dir) {
  for (const [name, range] of [['identity_preview', `I1:R${Math.min(last, 12)}`],
                               ['metadata_preview', `A1:H${Math.min(last, 5)}`]]) {
    const preview = await workbook.render({ sheetName: data.sheet, range, scale: 1.5, format: 'png' });
    await fs.writeFile(path.join(data.preview_dir, name + '.png'), new Uint8Array(await preview.arrayBuffer()));
  }
}
console.log(`Excel export: ${data.rows.length} rows, ${data.headers.length} exact template columns.`);
