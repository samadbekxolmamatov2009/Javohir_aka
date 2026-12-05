require('dotenv').config();
const fs = require('fs');
const path = require('path');
const os = require('os');
const https = require('https');
const { Telegraf, Markup } = require('telegraf');
const { processIncomingFile } = require('./src/excelHandler');
const chatAuth = require('./src/chatAuth');

const BOT_TOKEN = process.env.BOT_TOKEN;
const SAVE_DIR = path.resolve(process.env.SAVE_DIR || './saqlangan');
const ALLOWED_CHAT_ID = process.env.ALLOWED_CHAT_ID ? String(process.env.ALLOWED_CHAT_ID) : null;
const ADMIN_IDS = (process.env.ADMIN_IDS || '')
  .split(',')
  .map((s) => s.trim())
  .filter(Boolean);

if (!BOT_TOKEN) {
  console.error('Xatolik: .env faylida BOT_TOKEN ko\'rsatilmagan.');
  process.exit(1);
}

if (!ALLOWED_CHAT_ID && ADMIN_IDS.length === 0) {
  console.warn(
    'Ogohlantirish: .env faylida ADMIN_IDS ko\'rsatilmagan. Bot guruhga qo\'shilganda ' +
    'hech kimdan tasdiq so\'ray olmaydi va hech qaysi guruhda ishlamaydi.'
  );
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

function isBotAdmin(userId) {
  return ADMIN_IDS.includes(String(userId));
}

// Guruhga qo'shilganda, guruhga EMAS — to'g'ridan-to'g'ri ADMIN_IDS'dagi
// shaxslarning shaxsiy chatiga tasdiq so'rab xabar yuboradi.
async function askAdminsForApproval(telegram, chat) {
  chatAuth.setStatus(chat.id, 'pending');

  if (ADMIN_IDS.length === 0) {
    console.warn(`Guruh "${chat.title}" (${chat.id}) uchun so'rov yuborilmadi: ADMIN_IDS bo'sh.`);
    return;
  }

  const text =
    `🔔 Bot yangi guruhga qo'shildi:\n` +
    `"${chat.title}" (ID: ${chat.id})\n\n` +
    `Shu guruhda ishlashiga ruxsat berasizmi?`;
  const keyboard = Markup.inlineKeyboard([
    Markup.button.callback('✅ Ha', `auth_yes:${chat.id}`),
    Markup.button.callback('❌ Yo\'q', `auth_no:${chat.id}`),
  ]);

  for (const adminId of ADMIN_IDS) {
    try {
      await telegram.sendMessage(adminId, text, keyboard);
    } catch (err) {
      console.error(
        `Admin (${adminId}) ga xabar yuborib bo'lmadi: ${err.message}. ` +
        `Admin botga avval shaxsiy xabar yozib (/start), chatni ochib qo'yishi kerak.`
      );
    }
  }
}

// Bot guruhga (yangidan) qo'shilganda ishga tushadi.
bot.on('my_chat_member', async (ctx) => {
  const update = ctx.update.my_chat_member;
  const chat = update.chat;
  if (chat.type !== 'group' && chat.type !== 'supergroup') return;

  const botId = ctx.botInfo.id;
  if (update.new_chat_member.user.id !== botId) return;

  const wasOut = ['left', 'kicked'].includes(update.old_chat_member.status);
  const isIn = ['member', 'administrator'].includes(update.new_chat_member.status);

  if (wasOut && isIn) {
    if (ALLOWED_CHAT_ID) return; // bitta chatga qattiq bog'langan bo'lsa, so'rovsiz ishlaydi
    await askAdminsForApproval(ctx.telegram, chat);
  }
});

bot.action(/^auth_yes:(-?\d+)$/, async (ctx) => {
  const groupChatId = ctx.match[1];
  if (!isBotAdmin(ctx.from.id)) {
    return ctx.answerCbQuery('Siz botni boshqarish huquqiga ega emassiz.', { show_alert: true });
  }
  chatAuth.setStatus(groupChatId, 'yes');
  await ctx.answerCbQuery('Tasdiqlandi ✅');
  await ctx.editMessageText(`✅ Tasdiqlandi (guruh ID: ${groupChatId}). Bot shu guruhda ishlay boshladi.`);
  try {
    await ctx.telegram.sendMessage(groupChatId, '✅ Bot ishlashga ruxsat oldi. Excel fayllarni qabul qila boshladi.');
  } catch (err) {
    console.error('Guruhga xabar yuborib bo\'lmadi:', err.message);
  }
});

bot.action(/^auth_no:(-?\d+)$/, async (ctx) => {
  const groupChatId = ctx.match[1];
  if (!isBotAdmin(ctx.from.id)) {
    return ctx.answerCbQuery('Siz botni boshqarish huquqiga ega emassiz.', { show_alert: true });
  }
  chatAuth.setStatus(groupChatId, 'no');
  await ctx.answerCbQuery('Bekor qilindi.');
  await ctx.editMessageText(`❌ Bekor qilindi (guruh ID: ${groupChatId}). Bot shu guruhdan chiqib ketadi.`);
  try {
    await ctx.telegram.leaveChat(groupChatId);
  } catch (err) {
    console.error('Guruhdan chiqishda xatolik:', err.message);
  }
});

bot.on('document', async (ctx) => {
  const doc = ctx.message.document;
  const chatId = String(ctx.chat.id);

  if (!chatAuth.isAuthorized(chatId, ALLOWED_CHAT_ID)) {
    // Guruhga hech narsa yozmaymiz — tasdiqlash faqat ADMIN_IDS'ning shaxsiy
    // chatida bo'ladi. Agar hali so'ralmagan bo'lsa (masalan bot o'chiq
    // paytda guruhga qo'shilgan bo'lsa), shu yerda admin(lar)ga so'rov yuboramiz.
    if (!ALLOWED_CHAT_ID && !chatAuth.getStatus(chatId)) {
      await askAdminsForApproval(ctx.telegram, ctx.chat);
    }
    return;
  }

  const fileName = doc.file_name || '';
  const isExcel = EXCEL_EXT_RE.test(fileName) || EXCEL_MIME.has(doc.mime_type);
  if (!isExcel) return;

  const tmpPath = path.join(os.tmpdir(), `tg-${Date.now()}-${Math.random().toString(36).slice(2)}.xlsx`);

  try {
    const link = await ctx.telegram.getFileLink(doc.file_id);
    await downloadToFile(link.href, tmpPath);

    const result = await processIncomingFile(tmpPath, SAVE_DIR);

    const numberOnly = result.finalName.replace(/\.xlsx$/i, '');
    await ctx.reply(numberOnly, { reply_to_message_id: ctx.message.message_id });
    console.log(`[OK] ${fileName} -> ${result.finalName} (${result.status})`);
    if (result.warnings.length) {
      console.log(`  eslatmalar: ${result.warnings.join(' | ')}`);
    }
  } catch (err) {
    console.error('Xatolik:', err);
    const msg = err.message || '';
    let userMsg;
    if (/central directory|not a valid zip|invalid signature/i.test(msg)) {
      userMsg =
        `❌ "${fileName}" ochilmadi — bu fayl PAROL bilan himoyalangan yoki eski .xls ` +
        `formatda bo'lishi mumkin. Excel'da faylni oching, parolni (Himoya) olib tashlang ` +
        `va qayta ".xlsx" sifatida saqlab, shundan keyin qayta yuboring.`;
    } else {
      userMsg = `❌ "${fileName}" faylini qabul qilishda xatolik yuz berdi:\n${msg}`;
    }
    await ctx.reply(userMsg, { reply_to_message_id: ctx.message.message_id });
  } finally {
    fs.unlink(tmpPath, () => {});
  }
});

bot.catch((err) => {
  console.error('Bot xatoligi:', err);
});

fs.mkdirSync(SAVE_DIR, { recursive: true });

// Eslatma: bot.launch() ning promise'i bot TO'XTAGANDA (stop chaqirilganda)
// to'liq bajariladi, darhol emas — shuning uchun "ishga tushdi" xabarini
// ikkinchi argument (onLaunch callback) orqali, botInfo olingan zahoti chiqaramiz.
bot.launch(
  { allowedUpdates: ['message', 'callback_query', 'my_chat_member'] },
  () => {
    console.log('Bot ishga tushdi.');
    console.log('Fayllar saqlanadigan papka:', SAVE_DIR);
  }
).catch((err) => {
  console.error('Botni ishga tushirishda xatolik:', err.message);
  process.exit(1);
});

process.once('SIGINT', () => bot.stop('SIGINT'));
process.once('SIGTERM', () => bot.stop('SIGTERM'));
