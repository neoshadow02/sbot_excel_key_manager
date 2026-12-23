# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Talen:** [🇩🇪 Deutsch](README.de.md) · [🇺🇸 English](README.en.md) · [🇪🇸 Español](README.es.md) · [🇫🇷 Français](README.fr.md) · [🇧🇷 Português (BR)](README.pt-br.md) · [🇹🇷 Türkçe](README.tr.md) · **🇳🇱 Nederlands** · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Talen](https://img.shields.io/badge/Talen-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

Modulaire **OpenXML Excel-engine** & **Giveaway Key Manager** voor **Streamer.bot** — leest en schrijft `.xlsx`-bestanden zonder externe DLL's, behoudt alle formules en verstuurt gewonnen gamekeys via **Twitch Whisper**.

---

## ✨ Functies

- **🧩 Modulaire OpenXML-engine:** Direct `.xlsx` bewerken met .NET 4.8 met behoud van tabbladen, opmaak en formules.
- **🎁 Twee selectiemodi:** Automatische modus en nummerkeuze (`!pick <nummer>`).
- **💬 Twitch Whisper & Claim-log:** 1-klik opnieuw versturen vanuit `claim_history.json`.
- **🎲 1-klik key opnieuw verloten:** Geeft de gekozen key vrij, pint exact deze key (`pinned_reraffle.json`) en start direct een giveaway in `sbot_giveaway` met de spelnaam als `giveawayPrize`.
- **🔒 Excel-vergrendelingsbeveiliging:** Wachtrij voor openstaande writes en automatische `.xlsx`-back-ups.
- **🖥️ Meertalige WPF-instellingen-GUI (6 tabbladen):** Detecteert automatisch de Windows-taal (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; fallback `en`).

---

## 🚀 Installatie

1. Importeer [`import.sb`](../import.sb) in Streamer.bot (**Import** → **Ctrl+V** → **Import**).
2. Open **`[Excel Key Manager] - Settings GUI - Open GUI`**, kies je `.xlsx`-bestand → **Testen & Laden** → **Opslaan**.
3. Stel `[Excel Key Manager] - Giveaway - Claim & Whisper Key` in als Winner Hook Action in `sbot_giveaway`.

Gebruik [`update.sb`](../update.sb) voor veilige updates.

---

## 📄 Licentie

Uitgebracht onder de **Apache-2.0**-licentie — zie [`LICENSE`](../LICENSE).
