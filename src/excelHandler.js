const fs = require('fs');
const path = require('path');
const ExcelJS = require('exceljs');
const { buildKeyMap, normalizeText } = require('./headerKeys');
const { getNextNumber, ensureDir } = require('./fileNaming');

const TEMPLATE_PATH = path.join(__dirname, '..', 'template', 'Namuna.xlsx');
const MAX_HEADER_SCAN_ROWS = 5;
const MAX_EMPTY_ROWS_IN_A_ROW = 5;

function colLetter(col) {
  let s = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    col = Math.floor((col - 1) / 26);
  }
  return s;
}

function rowValues(worksheet, rowIdx, maxCol) {
  const row = worksheet.getRow(rowIdx);
  const values = [];
  for (let c = 1; c <= maxCol; c++) {
    values.push(row.getCell(c).value);
  }
  return values;
}

// Qaysi qatorda "№" yoki "F.I.O." kabi sarlavhalar borligini topadi.
function findHeaderRow(worksheet) {
  for (let r = 1; r <= MAX_HEADER_SCAN_ROWS; r++) {
    const row = worksheet.getRow(r);
    let found = false;
    row.eachCell({ includeEmpty: false }, (cell) => {
      if (typeof cell.value === 'string') {
        const norm = normalizeText(cell.value);
        if (norm === '№' || norm === 'no' || norm.includes('f.i.o') || norm.includes('fio')) {
          found = true;
        }
      }
    });
    if (found) return r;
  }
  return 1;
}

function lastUsedColumn(worksheet, headerRowIdx) {
  const row = worksheet.getRow(headerRowIdx);
  return row.actualCellCount ? row.cellCount : worksheet.columnCount;
}

function keysEqual(a, b) {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) {
    if (a[i].col !== b[i].col || a[i].key !== b[i].key) return false;
  }
  return true;
}

function loadHeaderInfo(worksheet) {
  const headerRowIdx = findHeaderRow(worksheet);
  const maxCol = lastUsedColumn(worksheet, headerRowIdx);
  const values = rowValues(worksheet, headerRowIdx, maxCol);
  const keys = buildKeyMap(values);
  return { headerRowIdx, maxCol, values, keys };
}

// Oxirgi ma'lumot qatorini topadi (ketma-ket bo'sh qatorlar ko'p bo'lsa to'xtaydi).
function findLastDataRow(worksheet, headerRowIdx, maxCol) {
  let lastDataRow = headerRowIdx;
  let emptyStreak = 0;
  for (let r = headerRowIdx + 1; r <= worksheet.rowCount; r++) {
    const row = worksheet.getRow(r);
    let hasData = false;
    for (let c = 1; c <= maxCol; c++) {
      const v = row.getCell(c).value;
      if (v !== null && v !== undefined && v !== '') {
        hasData = true;
        break;
      }
    }
    if (hasData) {
      lastDataRow = r;
      emptyStreak = 0;
    } else {
      emptyStreak++;
      if (emptyStreak >= MAX_EMPTY_ROWS_IN_A_ROW) break;
    }
  }
  return lastDataRow;
}

async function loadWorkbook(filePath) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  return wb;
}

/**
 * Kelgan faylni namunaga solishtiradi.
 * - Agar sarlavhalar (ustunlar) aynan namunaga mos kelsa: ichini tekshirmasdan,
 *   faylni o'zgartirmasdan faqat ko'chiradi ("kodlangan" holat).
 * - Mos kelmasa: ustunlarni nomi bo'yicha moslab, namuna shakliga solib yangi
 *   fayl yasaydi ("tuzatildi" holat) va qaysi ustunlar topilmagani haqida
 *   ogohlantirish qaytaradi.
 */
async function processIncomingFile(inputPath, saveDir) {
  ensureDir(saveDir);

  const templateWb = await loadWorkbook(TEMPLATE_PATH);
  const templateWs = templateWb.worksheets[0];
  const templateInfo = loadHeaderInfo(templateWs);

  const incomingWb = await loadWorkbook(inputPath);
  const incomingWs = incomingWb.worksheets[0];
  const incomingInfo = loadHeaderInfo(incomingWs);

  const nextNumber = getNextNumber(saveDir);
  const finalName = `${nextNumber}.xlsx`;
  const finalPath = path.join(saveDir, finalName);

  const exactMatch = keysEqual(templateInfo.keys, incomingInfo.keys);

  if (exactMatch) {
    fs.copyFileSync(inputPath, finalPath);
    return { finalName, status: 'kodlangan', warnings: [] };
  }

  // --- Moslashtirish (mapping) ---
  const incomingColByKey = new Map();
  for (const entry of incomingInfo.keys) {
    if (!incomingColByKey.has(entry.key)) incomingColByKey.set(entry.key, entry.col);
  }

  const warnings = [];
  const missingTemplateKeys = [];
  const mapping = []; // { templateCol, incomingCol|null }
  for (const tEntry of templateInfo.keys) {
    const incomingCol = incomingColByKey.has(tEntry.key) ? incomingColByKey.get(tEntry.key) : null;
    mapping.push({ templateCol: tEntry.col, incomingCol, key: tEntry.key });
    if (incomingCol === null) missingTemplateKeys.push(tEntry.key);
  }

  const usedIncomingCols = new Set(mapping.map((m) => m.incomingCol).filter((c) => c !== null));
  const extraIncomingCols = incomingInfo.keys.filter((e) => !usedIncomingCols.has(e.col));

  if (missingTemplateKeys.length) {
    warnings.push(`Namunadagi ${missingTemplateKeys.length} ustun topilmadi, bo'sh qoldirildi: ${missingTemplateKeys.join(', ')}`);
  }
  if (extraIncomingCols.length) {
    warnings.push(`Faylda namunaga mos kelmaydigan ${extraIncomingCols.length} ortiqcha ustun topildi va e'tiborga olinmadi.`);
  }

  const lastIncomingDataRow = findLastDataRow(incomingWs, incomingInfo.headerRowIdx, incomingInfo.maxCol);
  const dataRowCount = lastIncomingDataRow - incomingInfo.headerRowIdx;

  // Savol ustunlari (raqamli kalitlar) namunada qaysi katakchalardan boshlanib, qaysi bilan tugashini topamiz.
  const questionTemplateCols = templateInfo.keys
    .filter((e) => e.key.startsWith('num:'))
    .map((e) => e.col);
  const firstQCol = Math.min(...questionTemplateCols);
  const lastQCol = Math.max(...questionTemplateCols);
  const togrisiCol = templateInfo.keys.find((e) => e.key === 'text:togrisi');

  const outWb = await loadWorkbook(TEMPLATE_PATH);
  const outWs = outWb.worksheets[0];

  for (let i = 0; i < dataRowCount; i++) {
    const srcRow = incomingInfo.headerRowIdx + 1 + i;
    const dstRow = templateInfo.headerRowIdx + 1 + i;
    const outRow = outWs.getRow(dstRow);

    for (const m of mapping) {
      if (m.key === 'text:no') {
        outRow.getCell(m.templateCol).value = i + 1; // ketma-ket raqamlaymiz
        continue;
      }
      if (m.key === 'text:togrisi') continue; // pastda formula bilan qo'yiladi
      const value = m.incomingCol ? incomingWs.getRow(srcRow).getCell(m.incomingCol).value : null;
      outRow.getCell(m.templateCol).value = value === undefined ? null : value;
    }

    if (togrisiCol) {
      outRow.getCell(togrisiCol.col).value = {
        formula: `SUM(${colLetter(firstQCol)}${dstRow}:${colLetter(lastQCol)}${dstRow})`,
      };
    }
    outRow.commit();
  }

  await outWb.xlsx.writeFile(finalPath);
  return { finalName, status: 'tuzatildi', warnings };
}

module.exports = { processIncomingFile };
