# 📊 Excel Key Manager (`sbot_excel_key_manager`)

🌐 **Idiomas:** [🇩🇪 Deutsch](README.de.md) · [🇺🇸 English](README.en.md) · [🇪🇸 Español](README.es.md) · [🇫🇷 Français](README.fr.md) · **🇧🇷 Português (BR)** · [🇹🇷 Türkçe](README.tr.md) · [🇳🇱 Nederlands](README.nl.md) · [🇵🇱 Polski](README.pl.md)

![Streamer.bot](https://img.shields.io/badge/Streamer.bot-v1.0.7%2B-blueviolet)
![C#](https://img.shields.io/badge/C%23-7.3%20%2F%20.NET%204.8-blue)
![Idiomas](https://img.shields.io/badge/Idiomas-8%20%2B%20custom-brightgreen)
![Version](https://img.shields.io/badge/Version-v1.1.0-0284c7)
![License](https://img.shields.io/badge/License-Apache--2.0-lightgrey)

**Motor OpenXML Excel** e **Gerenciador de Chaves para Sorteios** para **Streamer.bot** — lê e grava arquivos `.xlsx` sem DLLs externas, preserva 100% das fórmulas e envia chaves ganhas via **Twitch Whisper**.

---

## ✨ Recursos

- **🧩 Motor OpenXML modular:** Edição direta de `.xlsx` com .NET 4.8 preservando abas, formatação e fórmulas.
- **🎁 Dois modos de seleção:** Automático e escolha por número (`!pick <número>`).
- **💬 Twitch Whisper e histórico:** Reenvio com 1 clique pelo `claim_history.json`.
- **🎲 Resortear chave em 1 clique:** Libera a chave selecionada, fixa exatamente essa chave (`pinned_reraffle.json`) e inicia automaticamente um sorteio no `sbot_giveaway` com o jogo como `giveawayPrize`.
- **🔒 Proteção de arquivo bloqueado:** Fila de gravação pendente e backups rotativos `.xlsx`.
- **🖥️ GUI WPF multilíngue (6 abas):** Detecta automaticamente o idioma do Windows (`de`, `en`, `es`, `fr`, `pt-br`, `tr`, `nl`, `pl`; padrão `en`).

---

## 🚀 Instalação

1. Importe [`import.sb`](../import.sb) no Streamer.bot (**Import** → **Ctrl+V** → **Import**).
2. Abra **`[Excel Key Manager] - Settings GUI - Open GUI`**, escolha seu `.xlsx` → **Testar e Carregar** → **Salvar**.
3. Configure `[Excel Key Manager] - Giveaway - Claim & Whisper Key` no `sbot_giveaway`.

Use [`update.sb`](../update.sb) para atualizações seguras.

---

## 📄 Licença

Lançado sob a licença **Apache-2.0** — veja [`LICENSE`](../LICENSE).
