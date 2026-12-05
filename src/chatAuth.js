// Bot biror guruhga qo'shilganda, shu guruh admin(lar)idan "Siz qo'shdingizmi?"
// deb so'raydi. "Ha" bosilsa bot shu guruhda ishlay boshlaydi, "Yo'q" bosilsa
// bot ishlamaydi va guruhdan chiqib ketadi.

const fs = require('fs');
const path = require('path');

const DATA_DIR = path.join(__dirname, '..', 'data');
const DATA_FILE = path.join(DATA_DIR, 'authorized_chats.json');

function load() {
  try {
    return JSON.parse(fs.readFileSync(DATA_FILE, 'utf8'));
  } catch {
    return {};
  }
}

function save(data) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
  fs.writeFileSync(DATA_FILE, JSON.stringify(data, null, 2));
}

// Holatlar: 'pending' (admindan javob kutilyapti), 'yes', 'no'. Umuman yozilmagan bo'lsa — hali so'ralmagan.
function getStatus(chatId) {
  const data = load();
  return data[String(chatId)];
}

function setStatus(chatId, status) {
  const data = load();
  data[String(chatId)] = status;
  save(data);
}

// ALLOWED_CHAT_ID berilgan bo'lsa, faqat o'sha chat uchun so'rovsiz ishlaydi,
// qolganlariga umuman ruxsat yo'q (hisoblamaymiz ham).
function isAuthorized(chatId, allowedChatId) {
  if (allowedChatId) return String(chatId) === String(allowedChatId);
  return getStatus(chatId) === 'yes';
}

module.exports = { getStatus, setStatus, isAuthorized };
