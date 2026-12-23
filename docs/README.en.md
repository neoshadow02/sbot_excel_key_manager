# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Languages:** [🇩🇪 Deutsch](README.de.md) · **🇺🇸 English** · [🇪🇸 Español](README.es.md) · [🇫🇷 Français](README.fr.md) · [🇧🇷 Português (BR)](README.pt-br.md) · [🇹🇷 Türkçe](README.tr.md) · [🇳🇱 Nederlands](README.nl.md) · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Languages](https://img.shields.io/badge/Languages-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

Modular **OpenXML Excel Engine** & **Giveaway Key Manager** for **Streamer.bot** — reads and writes `.xlsx` files without third-party DLLs, preserves all formulas (`SUBTOTAL`, `COUNTA`), and sends won game keys via **Twitch Whisper**.

---

## ✨ Features

- **🧩 Modular OpenXML Engine:** Direct `.xlsx` editing with .NET 4.8 built-ins, preserving all sheets, formatting, and formulas.
- **🎁 Two Selection Modes:** Auto mode (prize match / random / FIFO) and Number-Pick mode (`!pick <number>`).
- **💬 Twitch Whisper & Claim Log:** Broadcaster or Bot account delivery with local `claim_history.json` and 1-click resend.
- **🎲 1-Click Re-Raffle Key:** Releases the selected key, pins that exact key (`pinned_reraffle.json`), and automatically starts a giveaway in `sbot_giveaway` with the game title as `giveawayPrize`.
- **🔒 Excel Lock Protection:** Double-claim prevention (`claimed_ledger.json`), pending write queue, and rotating `.xlsx` backups.
- **🖥️ Multilingual Dark-Mode WPF Settings GUI (6 Tabs):** Auto-detects Windows UI language (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; fallback `en`) with live language switching.

---

## 🚀 Installation

1. Import [`import.sb`](../import.sb) into Streamer.bot (**Import** → **Ctrl+V** → **Import**).
2. Open **`[Excel Key Manager] - Settings GUI - Open GUI`**, choose your `.xlsx` file → **Test & Load** → **Save**.
3. Set `[Excel Key Manager] - Giveaway - Claim & Whisper Key` as Winner Hook Action in `sbot_giveaway`.

Use [`update.sb`](../update.sb) for safe updates.

---

## 📄 License

Released under the **Apache-2.0** license — see [`LICENSE`](../LICENSE).
