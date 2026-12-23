# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Idiomas:** [🇩🇪 Deutsch](README.de.md) · [🇺🇸 English](README.en.md) · **🇪🇸 Español** · [🇫🇷 Français](README.fr.md) · [🇧🇷 Português (BR)](README.pt-br.md) · [🇹🇷 Türkçe](README.tr.md) · [🇳🇱 Nederlands](README.nl.md) · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Idiomas](https://img.shields.io/badge/Idiomas-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

**Motor OpenXML Excel** y **Gestor de Claves para Sorteos** para **Streamer.bot** — lee y escribe archivos `.xlsx` sin DLLs externas, conserva todas las fórmulas y envía claves de juegos por **Twitch Whisper**.

---

## ✨ Características

- **🧩 Motor OpenXML modular:** Edición directa de `.xlsx` en .NET 4.8 preservando hojas, formato y fórmulas.
- **🎁 Dos modos de selección:** Automático y selección por número (`!pick <número>`).
- **💬 Twitch Whisper y registro local:** Reenvío en 1 clic desde `claim_history.json`.
- **🎲 Resortear clave en 1 clic:** Libera la clave seleccionada, fija exactamente esa clave (`pinned_reraffle.json`) e inicia automáticamente un sorteo en `sbot_giveaway` con el juego como `giveawayPrize`.
- **🔒 Protección contra bloqueo de Excel:** Cola de escritura pendiente y copias de seguridad automáticas `.xlsx`.
- **🖥️ Interfaz WPF multilingüe (6 pestañas):** Detecta automáticamente el idioma de Windows (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; respaldo `en`).

---

## 🚀 Instalación

1. Importa [`import.sb`](../import.sb) en Streamer.bot (**Import** → **Ctrl+V** → **Import**).
2. Abre **`[Excel Key Manager] - Settings GUI - Open GUI`**, selecciona tu `.xlsx` → **Probar y Cargar** → **Guardar**.
3. Configura `[Excel Key Manager] - Giveaway - Claim & Whisper Key` en `sbot_giveaway`.

Para actualizaciones seguras usa [`update.sb`](../update.sb).

---

## 📄 Licencia

Publicado bajo licencia **Apache-2.0** — ver [`LICENSE`](../LICENSE).
