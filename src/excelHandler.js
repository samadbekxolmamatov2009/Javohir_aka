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
 * - Agar sarlavhalar (ustunlar) aynan namunaga mos kelsa ("kodlangan" holat) —
 *   faylning ICHKI MA'LUMOTLARI umuman o'qilmaydi/o'zgartirilmaydi, faqat
 *   bor faylning o'zi ko'chirib, yangi nom beriladi (xavfsiz va tez yo'l).
 * - Mos kelmasa ("tuzatildi" holat) — ustunlarni nomi/pozitsiyasi bo'yicha
 *   moslab, namuna shakliga solib yangi fayl yasaydi, va barcha javoblari 0
 *   bo'lgan (testni ishlamagan) o'quvchilarning qatori chiqarib tashlanadi.
 */
async function processIncomingFile(inputPath, saveDir) {
  ensureDir(saveDir);

  const nextNumber = getNextNumber(saveDir);
  const finalName = `${nextNumber}.xlsx`;
  const finalPath = path.join(saveDir, finalName);

  const templateWb = await loadWorkbook(TEMPLATE_PATH);
  const templateWs = templateWb.worksheets[0];
  const templateInfo = loadHeaderInfo(templateWs);

  let incomingWb;
  let incomingWs;
  let incomingInfo;
  try {
    incomingWb = await loadWorkbook(inputPath);
    incomingWs = incomingWb.worksheets[0];
    incomingInfo = loadHeaderInfo(incomingWs);
  } catch {
    // Fayl ochilmadi — masalan parol bilan himoyalangan yoki eski .xls format.
    // Buni xato sifatida ko'rsatmaymiz: ichiga umuman kirishga harakat
    // qilmasdan, fayl qanday bo'lsa shundayligicha ko'chirib, raqam beramiz.
    // Parolni olib tashlash keyinroq qo'lda qilinadi.
    fs.copyFileSync(inputPath, finalPath);
    return { finalName, status: 'parolli', warnings: [] };
  }

  const exactMatch = keysEqual(templateInfo.keys, incomingInfo.keys);

  if (exactMatch) {
    // Fayl allaqachon namuna formatida — ichiga tegmasdan, o'zgartirmasdan
    // faqat ko'chiramiz (shared formula va h.k. buzilib, xatolik chiqmasligi
    // uchun ham eng xavfsiz yo'l shu).
    fs.copyFileSync(inputPath, finalPath);
    return { finalName, status: 'kodlangan', warnings: [] };
  }

  // --- Moslashtirish (mapping) ---
  const incomingColByKey = new Map();
  for (const entry of incomingInfo.keys) {
    if (!incomingColByKey.has(entry.key)) incomingColByKey.set(entry.key, entry.col);
  }

  // Namunada bitta savol raqami bir necha marta takrorlansa (masalan 36-45
  // ikki martadan), bu "qo'shaloq" ustunlar hisoblanadi. Ba'zi fayllarda esa
  // bu qo'shaloqlar takrorlanmasdan, ketma-ket raqamlab yuboriladi
  // (36,37,38...55 - 36 ikki marta yozish o'rniga). Shuning uchun bunday
  // "qo'shaloq" ustunlarni raqami bo'yicha emas, QOLGAN ustunlar orasidan
  // POZITSIYASI (tartib o'rni) bo'yicha moslaymiz.
  const templateNumberCounts = {};
  for (const e of templateInfo.keys) {
    if (e.key.startsWith('num:')) {
      const n = Number(e.key.split(':')[1]);
      templateNumberCounts[n] = (templateNumberCounts[n] || 0) + 1;
    }
  }

  const warnings = [];
  const mapping = []; // { templateCol, incomingCol|null, key }
  const usedIncomingCols = new Set();
  const tailMappingEntries = [];

  for (const tEntry of templateInfo.keys) {
    const m = { templateCol: tEntry.col, incomingCol: null, key: tEntry.key };
    mapping.push(m);

    // Diqqat: text:no (№) va text:togrisi ustunlari pastda har doim qayta
    // hisoblanadi (ketma-ket raqam / SUM formulasi), shuning uchun topilgan
    // incomingCol qiymati yozishda ishlatilmaydi — lekin "ortiqcha/yo'q ustun"
    // hisobi to'g'ri chiqishi uchun baribir shu yerda moslab, ishlatilgan deb
    // belgilab qo'yamiz.
    const num = tEntry.key.startsWith('num:') ? Number(tEntry.key.split(':')[1]) : null;
    if (num !== null && templateNumberCounts[num] > 1) {
      tailMappingEntries.push(m); // pastda pozitsiya bo'yicha to'ldiramiz
      continue;
    }

    const incomingCol = incomingColByKey.has(tEntry.key) ? incomingColByKey.get(tEntry.key) : null;
    m.incomingCol = incomingCol;
    if (incomingCol !== null) usedIncomingCols.add(incomingCol);
  }

  const remainingNumericIncoming = incomingInfo.keys
    .filter((e) => e.key.startsWith('num:') && !usedIncomingCols.has(e.col))
    .sort((a, b) => a.col - b.col);

  tailMappingEntries.forEach((m, i) => {
    const src = remainingNumericIncoming[i];
    if (src) {
      m.incomingCol = src.col;
      usedIncomingCols.add(src.col);
    }
  });

  const missingTemplateKeys = mapping
    .filter((m) => m.incomingCol === null && m.key !== 'text:no' && m.key !== 'text:togrisi')
    .map((m) => m.key);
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

  const questionMappings = mapping.filter((m) => m.key.startsWith('num:'));

  const outWb = await loadWorkbook(TEMPLATE_PATH);
  const outWs = outWb.worksheets[0];

  // Namuna faylining o'zida sinov uchun yozilgan misol qatorlar (masalan
  // "Namuna 1/2/3") bo'lishi mumkin — shular chiqish fayliga aralashib
  // qolmasligi uchun, yozishdan oldin barcha eski ma'lumot qatorlarini
  // (formatlashni buzmasdan, faqat qiymatlarini) tozalab tashlaymiz.
  for (let r = templateInfo.headerRowIdx + 1; r <= outWs.rowCount; r++) {
    const row = outWs.getRow(r);
    for (let c = 1; c <= templateInfo.maxCol; c++) {
      row.getCell(c).value = null;
    }
  }

  let outIndex = 0; // chiqish faylida nechanchi qatorga yozilayotgani (0-based)
  let skippedCount = 0;

  for (let i = 0; i < dataRowCount; i++) {
    const srcRow = incomingInfo.headerRowIdx + 1 + i;

    // Shu o'quvchining nechta savolga "1" (to'g'ri) javob bergani hisoblanadi.
    let correctCount = 0;
    for (const m of questionMappings) {
      const value = m.incomingCol ? incomingWs.getRow(srcRow).getCell(m.incomingCol).value : null;
      if (Number(value) === 1) correctCount++;
    }
    if (correctCount === 0) {
      skippedCount++;
      continue; // barcha javob 0 — testni ishlamagan, qatorni tashlab ketamiz
    }

    const dstRow = templateInfo.headerRowIdx + 1 + outIndex;
    const outRow = outWs.getRow(dstRow);

    for (const m of mapping) {
      if (m.key === 'text:no') {
        outRow.getCell(m.templateCol).value = outIndex + 1; // ketma-ket raqamlaymiz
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
    outIndex++;
  }

  if (skippedCount > 0) {
    warnings.push(`${skippedCount} ta o'quvchi testni ishlamagani uchun (barcha javoblar 0) ro'yxatdan chiqarib tashlandi.`);
  }

  await outWb.xlsx.writeFile(finalPath);
  return { finalName, status: exactMatch ? 'kodlangan' : 'tuzatildi', warnings };
}

module.exports = { processIncomingFile };
