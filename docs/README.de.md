# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Sprachen:** **🇩🇪 Deutsch** · [🇺🇸 English](README.en.md) · [🇪🇸 Español](README.es.md) · [🇫🇷 Français](README.fr.md) · [🇧🇷 Português (BR)](README.pt-br.md) · [🇹🇷 Türkçe](README.tr.md) · [🇳🇱 Nederlands](README.nl.md) · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Sprachen](https://img.shields.io/badge/Sprachen-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

Modulare **OpenXML Excel-Engine** & **Giveaway Key Manager** für **Streamer.bot** — liest und beschreibt `.xlsx`-Dateien **ohne externe Drittanbieter-DLLs**, bewahrt alle Formeln (`SUBTOTAL`, `COUNTA`) zu 100 % und versendet gewonnene Game-Keys direkt per **Twitch Whisper**.

---

## ✨ Features

- **🧩 Modulare OpenXML-Engine:** Direkte `.xlsx`-Bearbeitung über .NET 4.8 Bordmittel, bewahrt alle Tabellenblätter, Formatierungen und Formeln.
- **🎁 Zwei Auswahlmodi:** Auto-Modus (Match auf `Game` / Random / FIFO) und Number-Pick-Modus (`!pick <Zahl>`).
- **💬 Twitch Whisper & Claim-Log:** Versand über Broadcaster oder Bot inkl. 1-Klick-Nachversand und lokalem `claim_history.json`.
- **🎲 1-Klick Key erneut verlosen:** Gibt den Key frei, pinnt exakt diesen Key (`pinned_reraffle.json`) und startet direkt eine Verlosung in `sbot_giveaway` mit dem Spielnamen als Preis (`giveawayPrize`).
- **🔒 Excel-Lock-Schutz:** Doppelvergabe-Schutz über `claimed_ledger.json`, Pending-Write-Queue und rotierende `.xlsx`-Backups.
- **🖥️ Mehrsprachige Dark-Mode WPF Settings-GUI (6 Tabs):** Startet automatisch in deiner Windows-Sprache (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; Fallback `en`) mit Live-Sprachumschaltung.

---

## 🚀 Installation

1. Importiere [`import.sb`](../import.sb) in Streamer.bot (**Import** → **Strg+V** → **Import**).
2. Starte **`[Excel Key Manager] - Settings GUI - Open GUI`**, wähle deine `.xlsx`-Datei → **Testen & Laden** → **Speichern**.
3. Trage in `sbot_giveaway` als Winner Hook Action `[Excel Key Manager] - Giveaway - Claim & Whisper Key` ein.

Für reguläre Updates nutze [`update.sb`](../update.sb).

---

## 📄 Lizenz

Veröffentlicht unter der **Apache-2.0**-Lizenz — siehe [`LICENSE`](../LICENSE).
