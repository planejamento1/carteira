import { normalize, readSharedWorkbook } from './programacao.js';

export function workbookId(value) {
  const text = String(value ?? '').trim().toUpperCase();
  const numeric = /^(\d+)(?:[.,]0+)?$/.exec(text);
  return numeric ? numeric[1].replace(/^0+(?=\d)/, '') : text;
}

function isHeading(value, label) {
  const text = normalize(value);
  if (label === 'ordem') return /^(?:ordem|ordemdemanutencao|numero(?:da|de)?ordem|nordem)$/.test(text);
  return text.includes('confirmacao') || text === 'confirm';
}

export async function readTaskRows(source, name, width = 17, orderColumn = 1, confirmationColumn = 12) {
  const { xlsx, workbook } = await readSharedWorkbook(source, name);

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet['!ref']) continue;

    const range = xlsx.utils.decode_range(sheet['!ref']);
    range.s.c = 0;
    range.e.c = width - 1;
    const grid = xlsx.utils.sheet_to_json(sheet, {
      header: 1, range, raw: false, defval: '', blankrows: true,
    });

    const heading = grid.slice(0, 100).findIndex(row =>
      isHeading(row[orderColumn], 'ordem') && isHeading(row[confirmationColumn], 'confirmacao'),
    );

    if (heading < 0) continue;

    return grid.slice(heading + 1).map((row, index) => ({
      values: Array.from({ length: width }, (_, column) => String(row[column] ?? '').trim()),
      raw: column => sheet[xlsx.utils.encode_cell({
        r: range.s.r + heading + 1 + index,
        c: column,
      })]?.v,
    }));
  }

  throw new Error(`Confira as colunas Ordem e Confirmação de ${name}.xlsx.`);
}
