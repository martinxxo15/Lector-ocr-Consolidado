const ExcelJS = require('exceljs');

const HEADER_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
const NOTE_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
const THIN = { style: 'thin', color: { argb: 'FFBFBFBF' } };
const BORDER = { top: THIN, left: THIN, right: THIN, bottom: THIN };

function headerFont() {
  return { name: 'Arial', bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
}
function bodyFont() {
  return { name: 'Arial', size: 10 };
}
function boldFont() {
  return { name: 'Arial', bold: true, size: 10 };
}

function buildSheet(wb, sheetName, rows, includeCategoria) {
  const ws = wb.addWorksheet(sheetName);
  const headers = ['NIT', 'Nombre / Razón Social', 'Número de Documento', 'Fecha de Vencimiento', 'Valor', 'Valor 30 Días', 'Valor 45 Días'];
  if (includeCategoria) headers.unshift('Categoría');
  ws.addRow(headers);

  const ncols = headers.length;
  const headerRow = ws.getRow(1);
  headerRow.eachCell((cell) => {
    cell.font = headerFont();
    cell.fill = HEADER_FILL;
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = BORDER;
  });

  const offset = includeCategoria ? 1 : 0;
  const fechaCol = 4 + offset;
  const valorCol = 5 + offset;
  const col30 = ncols - 1;
  const col45 = ncols;
  const fechaLetter = ws.getColumn(fechaCol).letter;
  const valorLetter = ws.getColumn(valorCol).letter;

  rows.forEach((r) => {
    const vals = [r.nit, r.nombre, r.numero_documento, r.fecha_vencimiento, r.valor];
    if (includeCategoria) vals.unshift(r.categoria);
    ws.addRow(vals);
  });

  const lastRow = rows.length + 1;

  for (let row = 2; row <= lastRow; row++) {
    const dayExpr = `VALUE(MID(${fechaLetter}${row},9,2))`;
    ws.getCell(row, col30).value = { formula: `IF(OR(${dayExpr}>=27,${dayExpr}<=3),${valorLetter}${row},0)` };
    ws.getCell(row, col45).value = { formula: `IF(OR(${dayExpr}>=27,${dayExpr}<=3),0,${valorLetter}${row})` };
  }

  for (let row = 2; row <= lastRow; row++) {
    for (let col = 1; col <= ncols; col++) {
      const cell = ws.getCell(row, col);
      cell.font = bodyFont();
      cell.border = BORDER;
      if (col === valorCol || col === col30 || col === col45) {
        cell.numFmt = '#,##0.00';
        cell.alignment = { horizontal: 'right' };
      } else if (col === fechaCol) {
        cell.alignment = { horizontal: 'center' };
      } else {
        cell.alignment = { horizontal: 'left' };
      }
    }
  }

  const totalRow = lastRow + 1;
  const labelCol = Math.max(valorCol - 1, 1);
  const labelCell = ws.getCell(totalRow, labelCol);
  labelCell.value = 'TOTAL';
  labelCell.font = boldFont();
  labelCell.alignment = { horizontal: 'right' };
  labelCell.border = BORDER;

  [valorCol, col30, col45].forEach((col) => {
    const letter = ws.getColumn(col).letter;
    const cell = ws.getCell(totalRow, col);
    cell.value = { formula: `SUM(${letter}2:${letter}${lastRow})` };
    cell.font = boldFont();
    cell.numFmt = '#,##0.00';
    cell.border = BORDER;
  });

  const widths = includeCategoria
    ? [22, 15, 30, 24, 18, 15, 15, 15]
    : [15, 30, 24, 18, 15, 15, 15];
  widths.forEach((w, i) => {
    ws.getColumn(i + 1).width = w;
  });

  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = `A1:${ws.getColumn(ncols).letter}${lastRow}`;

  const noteRow = totalRow + 2;
  ws.mergeCells(noteRow, 1, noteRow, ncols);
  const noteCell = ws.getCell(noteRow, 1);
  noteCell.value =
    "Regla: si el día de vencimiento está entre 27-31 o 1-3, el valor va en 'Valor 30 Días'; en cualquier otro día del mes, va en 'Valor 45 Días'.";
  noteCell.font = { name: 'Arial', size: 9, italic: true };
  noteCell.fill = NOTE_FILL;

  return ws;
}

async function buildWorkbook(rowsByCategoria) {
  const wb = new ExcelJS.Workbook();

  const allRows = Object.values(rowsByCategoria).flat();
  buildSheet(wb, 'Consolidado', allRows, true);

  for (const [categoria, rows] of Object.entries(rowsByCategoria)) {
    if (rows.length === 0) continue;
    const safeName = categoria.slice(0, 31);
    buildSheet(wb, safeName, rows, false);
  }

  return wb;
}

module.exports = { buildWorkbook };
