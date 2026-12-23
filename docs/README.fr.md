# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Langues :** [🇩🇪 Deutsch](README.de.md) · [🇺🇸 English](README.en.md) · [🇪🇸 Español](README.es.md) · **🇫🇷 Français** · [🇧🇷 Português (BR)](README.pt-br.md) · [🇹🇷 Türkçe](README.tr.md) · [🇳🇱 Nederlands](README.nl.md) · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Langues](https://img.shields.io/badge/Langues-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

**Moteur OpenXML Excel** & **Gestionnaire de clés Giveaway** pour **Streamer.bot** — lit et modifie des fichiers `.xlsx` sans DLL tierces, préserve toutes les formules et envoie les clés par **Twitch Whisper**.

---

## ✨ Fonctionnalités

- **🧩 Moteur OpenXML modulaire :** Édition directe `.xlsx` via .NET 4.8, conservation des feuilles, formats et formules.
- **🎁 Deux modes de sélection :** Automatique et choix par numéro (`!pick <nombre>`).
- **💬 Twitch Whisper & journal :** Réenvoi en 1 clic via `claim_history.json`.
- **🎲 Retirer au sort une clé en 1 clic :** Libère la clé sélectionnée, épingle exactement cette clé (`pinned_reraffle.json`) et lance automatiquement un giveaway dans `sbot_giveaway` avec le jeu comme `giveawayPrize`.
- **🔒 Protection contre le verrouillage Excel :** File d'écriture en attente et sauvegardes `.xlsx` automatiques.
- **🖥️ Interface WPF multilingue (6 onglets) :** Détecte automatiquement la langue Windows (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl` ; défaut `en`).

---

## 🚀 Installation

1. Importez [`import.sb`](../import.sb) dans Streamer.bot (**Import** → **Ctrl+V** → **Import**).
2. Ouvrez **`[Excel Key Manager] - Settings GUI - Open GUI`**, choisissez votre `.xlsx` → **Tester & Charger** → **Enregistrer**.
3. Configurez `[Excel Key Manager] - Giveaway - Claim & Whisper Key` dans `sbot_giveaway`.

Utilisez [`update.sb`](../update.sb) pour les mises à jour sûres.

---

## 📄 Licence

Publié sous licence **Apache-2.0** — voir [`LICENSE`](../LICENSE).
