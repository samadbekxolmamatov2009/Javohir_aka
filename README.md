# Javohir aka — Excel javob varaqalari boti

Telegram guruhiga yuborilgan Excel (.xlsx) javob varaqalarini avtomatik qabul qiladi:

- Agar fayl `template/Namuna.xlsx` dagi tuzilishga **aynan mos** bo'lsa (ustunlar bir xil) —
  ustunlar bo'yicha hech qanday eslatma chiqmaydi, shunchaki ketma-ket raqam beradi
  (`1.xlsx`, `2.xlsx`, ...).
- Agar fayl namunadan **farq qilsa** (ustunlar tartibi boshqa, sarlavhalar boshqacha yozilgan,
  ustun yetishmasa yoki ortiqcha ustun bo'lsa) — ustunlarni nomi/pozitsiyasi bo'yicha tanib,
  namuna shakliga moslab qayta yasaydi. Masalan, namunada 36-45 oralig'idagi savollar ikki
  marta yozilgan bo'lsa-yu, kelgan faylda ular ketma-ket (36,37,38...55) raqamlangan bo'lsa ham,
  bot buni tanib, to'g'ri joylarga moslab qo'yadi.
- **Barcha javoblari 0 bo'lgan** (ya'ni birorta ham to'g'ri javobi yo'q — testni umuman
  ishlamagan) o'quvchining qatori chiqarib tashlanadi, qolganlari qayta raqamlanadi.
- Natija guruhda javob xabari sifatida saqlangan **fayl nomi** bilan yoziladi (masalan `7.xlsx`),
  boshqa hech qanday qo'shimcha matn yozilmaydi.

## Guruhga qo'shilganda tasdiqlash

Bot biror guruhga qo'shilganda, guruhga HECH NARSA yozmaydi — buning o'rniga
`.env` dagi **`ADMIN_IDS`** da ko'rsatilgan shaxs(lar)ning **shaxsiy chatiga**
xabar yuboradi: *"Bot yangi guruhga qo'shildi: ... Ishlashiga ruxsat berasizmi?"*
(✅ Ha / ❌ Yo'q tugmalari bilan).

- Faqat `ADMIN_IDS` ro'yxatidagi Telegram ID'lar javob bera oladi — boshqa
  hech kim (guruh admini bo'lsa ham) bu tugmani bosolmaydi.
- **"Ha"** bosilsa — bot shu guruhda ishlay boshlaydi (Excel fayllarni qabul qiladi),
  va guruhga "✅ Bot ishlashga ruxsat oldi" deb xabar yozadi.
- **"Yo'q"** bosilsa — bot bu guruhda ishlamaydi va **guruhdan chiqib ketadi**.
- Admin javob berguncha, guruhga Excel fayl tashlansa ham, bot **hech qanday
  javob yozmaydi** (guruhda sukut saqlaydi).

**Muhim:** `ADMIN_IDS`ga yozilgan har bir odam botga avval **shaxsiy ravishda
kamida bitta marta yozgan** (masalan bir marta "Start" bosgan) bo'lishi kerak —
aks holda Telegram bot ularga birinchi bo'lib yozishiga ruxsat bermaydi, va
so'rov xabari yetib bormaydi (konsolda shu haqda ogohlantirish chiqadi).

O'z Telegram ID'ingizni bilish uchun Telegram'da **@userinfobot** ga yozing.

(`.env` da `ALLOWED_CHAT_ID` to'ldirilgan bo'lsa, bot faqat o'sha bitta guruhda —
so'rovsiz, avtomatik — ishlaydi; `ADMIN_IDS` mexanizmi shu holda ishlamaydi.)

## 1. Botni Telegram'da yaratish

1. Telegram'da **@BotFather**ga yozing, `/newbot` buyrug'ini yuboring, nom va username bering.
2. Sizga **token** beriladi (masalan `123456:ABC-...`) — uni saqlab qo'ying, hech kimga bermang.
3. **Muhim**: bot guruhdagi hamma xabarlarni (jumladan boshqa odamlar yuborgan Excel
   fayllarni) ko'rishi uchun, @BotFather'da: `/mybots` → botingizni tanlang → **Bot Settings**
   → **Group Privacy** → **Turn off**. (Yoki botni guruhda **administrator** qiling — ikkisining
   birortasi kifoya.)
4. Botni kerakli Telegram guruhiga qo'shing.

## 2. Kompyuterga (Windows) o'rnatish

1. [Node.js](https://nodejs.org) ni yuklab o'rnating (LTS versiya).
2. Bu papkani (`javohir_aka`) kompyuteringizga ko'chiring.
3. Shu papkada terminal (yoki `cmd`) oching va yozing:
   ```
   npm install
   ```
4. Repoda tayyor `.env` fayli bor (ichida kalitlar yo'q, faqat nima yozish kerakligi
   yozilgan). Uni oching va kerakli joylarini to'ldiring:
   ```
   BOT_TOKEN=shu_yerga_botfather_bergan_token
   SAVE_DIR=C:\ExcelFayllar
   ALLOWED_CHAT_ID=
   ```
   - `SAVE_DIR` — fayllar saqlanadigan papka manzili. Yo'q bo'lsa, bot o'zi yaratadi.
   - `ALLOWED_CHAT_ID` — ixtiyoriy. Agar bot faqat bitta guruhda ishlashi kerak bo'lsa,
     shu guruhning chat ID'sini yozing (bot guruhga biror narsa yozsa, konsolda chat ID
     ko'rinadi — shuni qo'yib, botni qayta ishga tushirsangiz bo'ladi). Bo'sh qoldirsangiz,
     bot qo'shilgan har qanday joyda ishlaydi.

## 3. Ishga tushirish

- `start.bat` faylini ikki marta bosing — terminal oynasi ochilib, bot ishga tushadi.
- Yoki terminalda: `npm start`
- Bot ishlashi uchun shu oyna/komputer **ochiq va internetga ulangan** turishi kerak.
  Kompyuterni o'chirsangiz, bot to'xtaydi.

## 4. Sinab ko'rish

Kodni o'zgartirgandan keyin tekshirish uchun (ikkita sinov fayl — bittasi namunaga mos,
bittasi "buzilgan" — avtomatik yasaladi va natija tekshiriladi):
```
npm test
```

## Papka tuzilishi

```
index.js               — botning asosiy fayli (Telegram bilan ishlaydi)
src/excelHandler.js    — Excel fayllarni solishtirish va moslashtirish mantiqi
src/headerKeys.js      — sarlavhalarni "kalit"ga aylantirish (nom/raqam bo'yicha moslashtirish)
src/fileNaming.js      — keyingi ketma-ket raqamni topish
template/Namuna.xlsx   — asosiy namuna fayl (shu yerga qarab moslashtiriladi)
test/run-test.js       — avtomatik sinov
```

## Namunani o'zgartirish

Agar kelajakda javob varaqasi shakli o'zgarsa, shunchaki `template/Namuna.xlsx` faylini
yangisiga almashtiring — bot avtomatik ravishda yangi shaklga qarab ishlay boshlaydi
(botni qayta ishga tushirish kerak).
