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

async function sendConfirmPrompt(ctx, chatId) {
  chatAuth.setStatus(chatId, 'pending');
  await ctx.telegram.sendMessage(
    chatId,
    'Botni shu guruhga SIZ qo\'shdingizmi?\n\nFaqat guruh adminlari javob berishi mumkin. "Yo\'q" bosilsa, bot bu guruhda ishlamaydi va chiqib ketadi.',
    Markup.inlineKeyboard([
      Markup.button.callback('✅ Ha, men qo\'shdim', 'auth_yes'),
      Markup.button.callback('❌ Yo\'q', 'auth_no'),
    ])
  );
}

async function isSenderAdmin(ctx) {
  try {
    const member = await ctx.telegram.getChatMember(ctx.chat.id, ctx.from.id);
    return member.status === 'administrator' || member.status === 'creator';
  } catch {
    return false;
  }
}

// Bot guruhga (yangidan) qo'shilganda, adminlardan tasdiq so'raydi.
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
    await sendConfirmPrompt(ctx, chat.id);
  }
});

bot.action('auth_yes', async (ctx) => {
  if (!(await isSenderAdmin(ctx))) {
    return ctx.answerCbQuery('Faqat guruh adminlari tasdiqlashi mumkin.', { show_alert: true });
  }
  chatAuth.setStatus(ctx.chat.id, 'yes');
  await ctx.answerCbQuery('Tasdiqlandi ✅');
  await ctx.editMessageText('✅ Tasdiqlandi. Bot shu guruhda ishlay boshladi.');
});

bot.action('auth_no', async (ctx) => {
  if (!(await isSenderAdmin(ctx))) {
    return ctx.answerCbQuery('Faqat guruh adminlari tasdiqlashi mumkin.', { show_alert: true });
  }
  chatAuth.setStatus(ctx.chat.id, 'no');
  await ctx.answerCbQuery('Bekor qilindi.');
  await ctx.editMessageText("❌ Bekor qilindi. Bot bu guruhda ishlamaydi, hozir chiqib ketadi.");
  try {
    await ctx.leaveChat();
  } catch (err) {
    console.error("Guruhdan chiqishda xatolik:", err.message);
  }
});

bot.on('document', async (ctx) => {
  const doc = ctx.message.document;
  const chatId = String(ctx.chat.id);

  if (!chatAuth.isAuthorized(chatId, ALLOWED_CHAT_ID)) {
    const status = chatAuth.getStatus(chatId);
    if (!ALLOWED_CHAT_ID && !status) {
      // Bot qo'shilgani sababli my_chat_member kelmagan bo'lsa (masalan bot
      // o'chiq paytda qo'shilgan bo'lsa), shu yerda so'rab qo'yamiz.
      await sendConfirmPrompt(ctx, chatId);
    } else if (status === 'pending') {
      await ctx.reply('⏳ Avval guruh admini yuqoridagi xabarni tasdiqlashi kerak.');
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
