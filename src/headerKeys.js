// Sarlavha katakchalarini "kalit"ga aylantiradi, shunda ustunlarni
// tartibi boshqacha bo'lsa ham, nomi bir xil ustunlarni topish mumkin bo'ladi.

const APOSTROPHE_RE = /[‘’ʼ´`]/g;

function normalizeText(value) {
  return String(value)
    .replace(APOSTROPHE_RE, "'")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

// Matnli sarlavhalar uchun bir nechta yozilish variantini bitta kalitga olib keladi.
const TEXT_ALIASES = [
  { key: 'text:no', patterns: ['№', 'no', 'n', 'tartib raqami', 'raqami'] },
  { key: 'text:fio', patterns: ["f.i.o.", 'f.i.o', 'fio', 'f i o', 'ism sharif', 'familiya ism sharif', "to'liq ism"] },
  { key: 'text:togrisi', patterns: ["to'g'risi", 'togrisi', "to'g'ri javoblar", 'togri javoblar', 'ball', 'natija'] },
];

function textKey(normalized) {
  for (const alias of TEXT_ALIASES) {
    if (alias.patterns.includes(normalized)) return alias.key;
  }
  return 'text:' + normalized;
}

/**
 * header qatoridagi qiymatlar ro'yxatini oladi va har bir ustun uchun
 * { col, key, raw } qaytaradi. Raqamli sarlavhalar (savol raqamlari) bir
 * nechta marta takrorlansa (masalan namunadagi 36-45), ular paydo bo'lish
 * tartibi bo'yicha (num:36:1, num:36:2, ...) ajratiladi.
 */
function buildKeyMap(headerValues) {
  const occurrence = {};
  const entries = [];
  headerValues.forEach((raw, idx) => {
    if (raw === null || raw === undefined || raw === '') return;
    const col = idx + 1;
    let key;
    const num = typeof raw === 'number' ? raw : (/^\d+$/.test(String(raw).trim()) ? Number(raw) : null);
    if (num !== null) {
      occurrence[num] = (occurrence[num] || 0) + 1;
      key = `num:${num}:${occurrence[num]}`;
    } else {
      key = textKey(normalizeText(raw));
    }
    entries.push({ col, key, raw });
  });
  return entries;
}

module.exports = { normalizeText, buildKeyMap };
