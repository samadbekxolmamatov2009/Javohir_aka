const path = require('path');
const fs = require('fs');
const ExcelJS = require('exceljs');
const { processIncomingFile } = require('../src/excelHandler');

const TMP_DIR = path.join(__dirname, 'tmp');
const SAVE_DIR = path.join(TMP_DIR, 'saqlangan');

async function makeExactMatchFile(outPath) {
  // Namunaning aynan o'zidagi tuzilish, faqat yangi ism-familiyalar bilan.
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(path.join(__dirname, '..', 'template', 'Namuna.xlsx'));
  const ws = wb.worksheets[0];
  ws.getRow(3).getCell(2).value = 'Aliyev Vali';
  await wb.xlsx.writeFile(outPath);
}

async function makeBrokenFile(outPath) {
  // Qasddan "buzilgan" fayl: ustunlar boshqa tartibda, sarlavhalar boshqacha yozilgan,
  // 36-45 oralig'ida faqat bitta ustun (ikkinchisi yo'q), bitta keraksiz ustun qo'shilgan.
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Natijalar');

  const header = ['F.I.O', 'Guruh', '№', 'Togri javoblar'];
  for (let n = 1; n <= 45; n++) header.push(n); // faqat bir marta, takrorsiz

  ws.addRow(header);
  ws.addRow(['Karimov Jasur', '101-guruh', 1, 0, ...Array.from({ length: 45 }, (_, i) => (i % 3 === 0 ? 1 : 0))]);
  ws.addRow(['Yusupova Dilnoza', '102-guruh', 2, 0, ...Array.from({ length: 45 }, (_, i) => (i % 2 === 0 ? 1 : 0))]);

  await wb.xlsx.writeFile(outPath);
}

async function dumpOutput(name) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(path.join(SAVE_DIR, name));
  const ws = wb.worksheets[0];
  console.log(`  -- ${name} tarkibi (header + 1-qator):`);
  console.log('     header:', ws.getRow(2).values.slice(0, 10), '...');
  console.log('     row3  :', ws.getRow(3).values.slice(0, 10), '...');
}

async function main() {
  fs.rmSync(TMP_DIR, { recursive: true, force: true });
  fs.mkdirSync(SAVE_DIR, { recursive: true });

  const exactPath = path.join(TMP_DIR, 'tog_ri.xlsx');
  const brokenPath = path.join(TMP_DIR, 'buzilgan.xlsx');
  await makeExactMatchFile(exactPath);
  await makeBrokenFile(brokenPath);

  console.log('1) Namunaga aynan mos (kodlangan) fayl yuborilganda:');
  const r1 = await processIncomingFile(exactPath, SAVE_DIR);
  console.log('   natija:', r1);
  await dumpOutput(r1.finalName);

  console.log('\n2) Namunadan farqli (buzilgan) fayl yuborilganda:');
  const r2 = await processIncomingFile(brokenPath, SAVE_DIR);
  console.log('   natija:', r2);
  await dumpOutput(r2.finalName);

  console.log('\n3) Ketma-ket raqamlash tekshiruvi uchun yana bir "to\'g\'ri" fayl:');
  const r3 = await processIncomingFile(exactPath, SAVE_DIR);
  console.log('   natija:', r3);

  console.log('\nSaqlangan papkadagi fayllar:', fs.readdirSync(SAVE_DIR));
}

main().catch((err) => {
  console.error('TEST XATOLIGI:', err);
  process.exit(1);
});
