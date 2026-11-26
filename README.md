# O‘zbek Lotin Alifbosi Konverter Telegram Boti

Lotin yozuvidagi o‘zbek matnlarida ishlatiladigan **O‘, G‘, Sh, Ch** harf birikmalarini yangi ko‘rinishdagi **Ö, Ğ, Ş, Ç** belgilariga (katta va kichik harflarda) avtomatik o‘giruvchi Telegram bot.

## Imkoniyatlari

- **Matn konvertatsiyasi:** Oddiy xabar yuborilganda darhol o‘zgartirilgan matnni qaytaradi (4096 belgidan uzun matnlarni bo‘lib yuboradi).
- **Word (`.docx`) fayllar:** Paragraflar, jadvallar (jumladan ichki jadvallar), sarlavha/kolontitullar (`header`/`footer`) va matn qutilaridagi matnlarni **asl formatlashni (shrift, o‘lcham, qalinlik) saqlagan holda** konvertatsiya qiladi.
- **Bo‘lingan run'larni qo‘llab-quvvatlash:** Word ichida bir nechta `run` orasiga ajralib qolgan `O` + `‘`, `S` + `h`, `C` + `h`, `G` + `’` holatlarini ham to‘g‘ri birlashtirib o‘zgartiradi.
- **Apostrof turlari:** `'`, `’`, `‘`, `` ` ``, `ʻ`, `ʼ`, `´`, `ʹ`, `′` belgilarining barchasini `O` va `G` harflaridan keyin to‘g‘ri taniydi (`ma'no`, `a'lo` kabi so‘zlardagi tutuq belgisiga tegmaydi).
- **Xavfsiz fayl ishlovi:** Vaqtinchalik fayllar avtomatik tozalanadi, noto‘g‘ri fayl turlari yoki shikastlangan fayllarda bot qulab tushmaydi.

## Loyiha tuzilmasi

```text
uzbek_converter_bot/
├── bot.py                # Telegram bot handlerlari (aiogram v3, polling + webhook)
├── converter.py          # Matn va .docx konvertatsiya mantiqi
├── requirements.txt      # Kutubxonalar ro‘yxati
├── render.yaml           # Render.com bepul Web Service konfiguratsiyasi
├── .env.example          # Muhit o‘zgaruvchilari namunasi
├── .gitignore            # .env va vaqtinchalik fayllarni Git'dan yashirish
├── README.md             # Qo‘llanma
└── tests/
    └── test_converter.py # Unit-testlar (pytest)
```

## O‘rnatish va ishga tushirish

1. Loyiha papkasiga o‘ting:
   ```bash
   cd uzbek_converter_bot
   ```

2. Virtual muhit yarating va faollashtiring:
   - **Windows (PowerShell):**
     ```powershell
     python -m venv .venv
     .\.venv\Scripts\Activate.ps1
     ```
   - **Linux / macOS:**
     ```bash
     python3 -m venv .venv
     source .venv/bin/activate
     ```

3. Kerakli kutubxonalarni o‘rnating:
   ```bash
   pip install -r requirements.txt
   ```

4. `.env` faylini yarating va Telegram [@BotFather](https://t.me/BotFather) dan olingan tokenni kiriting:
   ```bash
   copy .env.example .env   # Linux/macOS da: cp .env.example .env
   ```
   `.env` ichida:
   ```env
   BOT_TOKEN=123456789:ABCDEF...
   ```

5. Botni ishga tushiring:
   ```bash
   python bot.py
   ```

## Testlarni ishga tushirish

```bash
python -m pytest -v
```

## Render.com (bepul hosting) ga joylashtirish

Bot lokal kompyuterda **polling** rejimida, Render'da esa (`RENDER_EXTERNAL_URL` muhit o‘zgaruvchisi mavjud bo‘lganda) avtomatik ravishda **webhook** rejimida ishlaydi.

1. `uzbek_converter_bot` papkasini **GitHub** repozitoriyga yuklang (`.gitignore` `.env` va `.venv` ni avtomatik yashiradi).
2. [Render](https://render.com) da **New + → Blueprint** (yoki **Web Service**) ni tanlab GitHub repozitoriyni ulang.
3. Muhit o‘zgaruvchilarida (`Environment`) `BOT_TOKEN` qiymatini kiriting (`WEBHOOK_SECRET` esa `render.yaml` orqali avtomatik yaratiladi).
4. Deploy tugagach, `https://<servis-nomi>.onrender.com/health` manzilida `{"status": "ok"}` javobi ko‘rinadi.
5. **Uxlashni oldini olish (ixtiyoriy, tavsiya etiladi):** Render'ning bepul Web Service tarifi 15 daqiqa trafik bo‘lmasa uxlab qoladi. [UptimeRobot](https://uptimerobot.com) yoki [Cron-job.org](https://cron-job.org) da bepul monitor ochib, `/health` manziliga har 10 daqiqada so‘rov yuborib turing.
