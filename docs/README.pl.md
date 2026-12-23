# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Języki:** [🇩🇪 Deutsch](README.de.md) · [🇺🇸 English](README.en.md) · [🇪🇸 Español](README.es.md) · [🇫🇷 Français](README.fr.md) · [🇧🇷 Português (BR)](README.pt-br.md) · [🇹🇷 Türkçe](README.tr.md) · [🇳🇱 Nederlands](README.nl.md) · **🇵🇱 Polski**

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Języki](https://img.shields.io/badge/J%C4%99zyki-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

Modularny **silnik OpenXML Excel** i **menedżer kluczy Giveaway** dla **Streamer.bot** — odczytuje i zapisuje pliki `.xlsx` bez zewnętrznych bibliotek DLL, zachowuje wszystkie formuły i wysyła wygrane klucze przez **Twitch Whisper**.

---

## ✨ Funkcje

- **🧩 Modularny silnik OpenXML:** Bezpośrednia edycja `.xlsx` w .NET 4.8 z zachowaniem arkuszy, formatowania i formuł.
- **🎁 Dwa tryby wyboru:** Tryb automatyczny oraz wybór numeru (`!pick <numer>`).
- **💬 Twitch Whisper i historia:** Ponowne wysłanie szeptu jednym kliknięciem z `claim_history.json`.
- **🎲 Ponowne losowanie klucza (1 kliknięcie):** Zwalnia wybrany klucz, przypina dokładnie ten klucz (`pinned_reraffle.json`) i automatycznie uruchamia giveaway w `sbot_giveaway` z nazwą gry jako `giveawayPrize`.
- **🔒 Ochrona przed blokadą Excela:** Kolejka oczekujących zapisów i automatyczne kopie `.xlsx`.
- **🖥️ Wielojęzyczny interfejs WPF (6 zakładek):** Automatycznie wykrywa język Windows (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; domyślnie `en`).

---

## 🚀 Instalacja

1. Zaimportuj [`import.sb`](../import.sb) w Streamer.bot (**Import** → **Ctrl+V** → **Import**).
2. Otwórz **`[Excel Key Manager] - Settings GUI - Open GUI`**, wybierz plik `.xlsx` → **Testuj i Załaduj** → **Zapisz**.
3. Ustaw `[Excel Key Manager] - Giveaway - Claim & Whisper Key` jako Winner Hook Action w `sbot_giveaway`.

Do bezpiecznych aktualizacji używaj [`update.sb`](../update.sb).

---

## 📄 Licencja

Udostępniono na licencji **Apache-2.0** — zobacz [`LICENSE`](../LICENSE).
