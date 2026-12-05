require('dotenv').config();
const fs = require('fs');
const path = require('path');
const os = require('os');
const https = require('https');
const { Telegraf } = require('telegraf');
const { processIncomingFile } = require('./src/excelHandler');

const BOT_TOKEN = process.env.BOT_TOKEN;
const SAVE_DIR = path.resolve(process.env.SAVE_DIR || './saqlangan');
const ALLOWED_CHAT_ID = process.env.ALLOWED_CHAT_ID ? String(process.env.ALLOWED_CHAT_ID) : null;

if (!BOT_TOKEN) {
  console.error('Xatolik: .env faylida BOT_TOKEN ko\'rsatilmagan.');
  process.exit(1);
}

const EXCEL_EXT_RE = /\.(xlsx|xls)$/i;
const EXCEL_MIME = new Set([
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'application/vnd.ms-excel',
]);

const bot = new Telegraf(BOT_TOKEN);

function downloadToFile(url, destPath) {
  return new Promise((resolve, reject) => {
    const file = fs.createWriteStream(destPath);
    https.get(url, (res) => {
      if (res.statusCode !== 200) {
        reject(new Error(`Yuklab olishda xatolik: HTTP ${res.statusCode}`));
        return;
      }
      res.pipe(file);
      file.on('finish', () => file.close(resolve));
    }).on('error', (err) => {
      fs.unlink(destPath, () => {});
      reject(err);
    });
  });
}

bot.on('document', async (ctx) => {
  const doc = ctx.message.document;
  const chatId = String(ctx.chat.id);

  if (ALLOWED_CHAT_ID && chatId !== ALLOWED_CHAT_ID) return;

  const fileName = doc.file_name || '';
  const isExcel = EXCEL_EXT_RE.test(fileName) || EXCEL_MIME.has(doc.mime_type);
  if (!isExcel) return;

  const tmpPath = path.join(os.tmpdir(), `tg-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`);

  try {
    const link = await ctx.telegram.getFileLink(doc.file_id);
    await downloadToFile(link.href, tmpPath);

    const result = await processIncomingFile(tmpPath, SAVE_DIR);

    const senderName = [ctx.message.from.first_name, ctx.message.from.last_name].filter(Boolean).join(' ');
    let text;
    if (result.status === 'kodlangan') {
      text = `✅ Fayl qabul qilindi: ${result.finalName}\n(Fayl allaqachon namuna formatida edi, shunchaki raqam berildi)`;
    } else {
      text = `✅ Fayl qabul qilindi: ${result.finalName}\n(Fayl namunaga moslab tuzatildi)`;
      if (result.warnings.length) {
        text += `\n\n⚠️ Eslatmalar:\n- ${result.warnings.join('\n- ')}`;
      }
    }
    if (senderName) text += `\n\nYubordi: ${senderName}`;

    await ctx.reply(text, { reply_to_message_id: ctx.message.message_id });
    console.log(`[OK] ${fileName} -> ${result.finalName} (${result.status})`);
  } catch (err) {
    console.error('Xatolik:', err);
    await ctx.reply(
      `❌ "${fileName}" faylini qabul qilishda xatolik yuz berdi:\n${err.message}`,
      { reply_to_message_id: ctx.message.message_id }
    );
  } finally {
    fs.unlink(tmpPath, () => {});
  }
});

bot.catch((err) => {
  console.error('Bot xatoligi:', err);
});

fs.mkdirSync(SAVE_DIR, { recursive: true });

bot.launch().then(() => {
  console.log('Bot ishga tushdi.');
  console.log('Fayllar saqlanadigan papka:', SAVE_DIR);
});

process.once('SIGINT', () => bot.stop('SIGINT'));
process.once('SIGTERM', () => bot.stop('SIGTERM'));
