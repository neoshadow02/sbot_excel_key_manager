# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Diller:** [🇩🇪 Deutsch](README.de.md) · [🇺🇸 English](README.en.md) · [🇪🇸 Español](README.es.md) · [🇫🇷 Français](README.fr.md) · [🇧🇷 Português (BR)](README.pt-br.md) · **🇹🇷 Türkçe** · [🇳🇱 Nederlands](README.nl.md) · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Diller](https://img.shields.io/badge/Diller-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

**Streamer.bot** için modüler **OpenXML Excel Motoru** ve **Çekiliş Anahtar Yöneticisi** — harici DLL olmadan `.xlsx` dosyalarını okur/yazar, tüm formülleri korur ve kazanılan oyun anahtarlarını **Twitch Whisper** ile gönderir.

---

## ✨ Özellikler

- **🧩 Modüler OpenXML Motoru:** .NET 4.8 ile doğrudan `.xlsx` düzenleme, tüm sayfaları ve formülleri koruma.
- **🎁 İki Seçim Modu:** Otomatik mod ve sayı seçme modu (`!pick <sayı>`).
- **💬 Twitch Whisper ve Kayıt:** `claim_history.json` üzerinden tek tıkla yeniden gönderim.
- **🎲 Tek Tıkla Anahtarı Yeniden Çek:** Seçili anahtarı serbest bırakır, tam olarak bu anahtarı sabitler (`pinned_reraffle.json`) ve `sbot_giveaway` içinde oyun adını `giveawayPrize` olarak verip çekilişi otomatik başlatır.
- **🔒 Excel Kilit Koruması:** Bekleyen yazma kuyruğu ve otomatik `.xlsx` yedekleri.
- **🖥️ Çok Dilli WPF Arayüzü (6 Sekme):** Windows dilini otomatik algılar (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; yedek `en`).

---

## 🚀 Kurulum

1. [`import.sb`](../import.sb) dosyasını Streamer.bot'a aktarın (**Import** → **Ctrl+V** → **Import**).
2. **`[Excel Key Manager] - Settings GUI - Open GUI`** açın, `.xlsx` dosyanızı seçin → **Test Et ve Yükle** → **Kaydet**.
3. `sbot_giveaway` içinde Winner Hook Action olarak `[Excel Key Manager] - Giveaway - Claim & Whisper Key` ekleyin.

Güvenli güncellemeler için [`update.sb`](../update.sb) kullanın.

---

## 📄 Lisans

**Apache-2.0** lisansı altında yayınlanmıştır — bkz. [`LICENSE`](../LICENSE).
