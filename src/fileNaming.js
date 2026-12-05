const fs = require('fs');
const path = require('path');

// saqlangan papkadagi "1.xlsx", "2.xlsx"... fayllarni ko'rib, keyingi bo'sh raqamni topadi.
function getNextNumber(saveDir) {
  if (!fs.existsSync(saveDir)) return 1;
  const files = fs.readdirSync(saveDir);
  let max = 0;
  for (const name of files) {
    const match = /^(\d+)\.xlsx$/i.exec(name);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > max) max = n;
    }
  }
  return max + 1;
}

function ensureDir(dir) {
  fs.mkdirSync(dir, { recursive: true });
}

module.exports = { getNextNumber, ensureDir };
