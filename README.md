# 📦 Microsoft Office LTSC Professional Plus 2024 (Installer) 🇧🇷

<div align="center">

**🌐 Idiomas / Languages:**  
[![Documentação PT-BR](https://img.shields.io/badge/Documenta%C3%A7%C3%A3o-Portugu%C3%AAs%20(Brasil)-green?style=for-the-badge)](README.md)
[![Documentation EN](https://img.shields.io/badge/Documentation-English-0070F3?style=for-the-badge)](README-EN.md)

![Versão](https://img.shields.io/badge/Vers%C3%A3o-v1.0.0-blue?style=for-the-badge)
![Licença](https://img.shields.io/badge/Licen%C3%A7a-MIT-green?style=for-the-badge)
![Plataforma](https://img.shields.io/badge/Plataforma-Windows%2010%20%7C%2011-0078D4?style=for-the-badge)
![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge)
![Idioma do Script](https://img.shields.io/badge/Interface-PT--BR-2ea44f?style=for-the-badge)

</div>

---

Gerenciador interativo, modular e 100% portátil em PowerShell para **baixar, instalar, personalizar, atualizar, diagnosticar e desinstalar** o **Microsoft Office LTSC Professional Plus 2024** usando o **Office Deployment Tool (ODT)** oficial da Microsoft — sem precisar editar arquivos `configuration.xml` manualmente nem mover pastas para `C:\`.

---

## 🚀 Principais Recursos

- **📁 100% Portátil e Modular:** Funciona em qualquer diretório, HD externo ou pendrive, sem caminhos fixos no disco `C:\`. Detecta automaticamente o local do script, o diretório real de instalação do Office pelo Registro e as variáveis de ambiente do Windows.
- **🕒 Cabeçalho com Sessão e Horário em Tempo Real:** Exibe **Sessão iniciada**, **Horário atual**, **Versão (1.0.0)**, status de privilégio de **Administrador**, status do `setup.exe`, produto instalado, versão, aplicativos ativos e pacote `ProofingTools`.
- **✅ Seleção Interativa de Aplicativos:** Escolha exatamente o que instalar ou manter (`Word`, `Excel`, `PowerPoint`, `Outlook`, `Access`, `OneDrive`, `OneNote`, `Publisher`, `Teams`, `Skype for Business`, `Lync`, `Groove`, `Bing`) com atalhos rápidos (`W`, `P`, `T`, `N`).
- **🧭 Assistente em 10 Etapas com Barra de Progresso:**
  - Arquitetura (`64`/`32` bits), idioma (`pt-br`, `MatchOS`, `en-us` ou personalizado), versão/build (`AUTO` ou Histórico de Versões), `FORCEAPPSHUTDOWN`, atualizações automáticas, `ProofingTools`, `RemoveMSI`, `AUTOACTIVATE`, `PIDKEY` e painel avançado completo no estilo **config.office.com** (Suites, Visio, Project, canais, `AllowCdnFallback`, `Display Level`, `PinIconsToTaskbar`, `UpdatePath`, `TargetVersion`, `IgnoreProduct`, licenciamento compartilhado, logs e formato padrão OpenXML/ODF).
- **🌐 Instalação Online e Offline com Monitoramento ao Vivo:**
  - **Download Offline (`/download`):** Cria subpasta organizada, copia `setup.exe` e exibe barra fixa inferior única com porcentagem, tamanho baixado, velocidade (MB/s), ETA e arquivos sendo gravados.
  - **Instalação Online/Offline (`/configure`):** Acompanha o progresso em tempo real com opção de cancelar a qualquer momento pressionando **`C`** ou **`ESC`**.
- **🗑️ Desinstalação Completa ou Seletiva:**
  - Remove tudo (`<Remove All="TRUE" />`), remove apenas apps específicos (lendo os aplicativos realmente instalados no disco e no Registro), usa um `configuration-desinstalar.xml` existente ou remove apenas o pacote `ProofingTools (.proof)`.
- **🔄 Verificador de Atualizações Direto da CDN Oficial:**
  - Compara a versão instalada com a **CDN oficial da Microsoft** (`v64.cab` / `v32.cab` → `VersionDescriptor.xml`, mesma fonte do atualizador do Office) **e** com a tabela oficial do **Microsoft Learn**, exibindo ambas separadamente.
- **🧹 Manutenção, Ativação e Limpeza:**
  - Verificação de status via Registro + `ospp.vbs /dstatus` (+ `vNextDiag.ps1`), limpeza de cache (`OfficeFileCache` e `OfficeTelemetry`), limpeza de logs antigos em `%TEMP%`, remoção completa de sobras pós-desinstalação e atalhos para links oficiais.
- **↩️ Navegação Padronizada:** Tecla **`0`** para voltar em todas as telas e submenus (concordância singular/plural dinâmica sem `(s)`).

---

## 📦 Requisitos

- **Windows 10 ou Windows 11** (PowerShell 5.1 ou superior).
- **Office Deployment Tool (`setup.exe`)** oficial da Microsoft na mesma pasta dos scripts.
  - Link oficial: [Microsoft Download Center — Office Deployment Tool](https://www.microsoft.com/download/details.aspx?id=49117)
- Permissões de **Administrador** (solicitadas automaticamente pelo arquivo `.bat`).

---

## 🛠️ Mini Manual de Uso

1. Baixe o arquivo **`Office-2024-Installer-v1.0.0.zip`** na aba **Releases**.
2. Extraia os dois arquivos (`Office 2024 Installer.bat` e `Office 2024 Installer.ps1`) na mesma pasta onde está o `setup.exe` oficial da Microsoft.
3. Dê dois cliques em **`Office 2024 Installer.bat`** (ele solicita elevação de Administrador automaticamente).
4. Use as opções do **Menu Principal**:

| Opção | Descrição |
| :---: | :--- |
| **`[1]`** | **Instalar ONLINE** — escolhe os apps e baixa/instala direto da Microsoft |
| **`[2]`** | **Baixar OFFLINE** — salva uma pasta pronta para instalar em outros PCs sem baixar de novo |
| **`[3]`** | **Instalar OFFLINE** — detecta automaticamente pastas com `Office\Data` e instala localmente |
| **`[4]`** | **Usar `.xml` pronto** — lista, resume e executa arquivos XML existentes na pasta |
| **`[5]`** | **Gerar `.xml` personalizado** — monta e salva um `configuration.xml` sem iniciar a instalação |
| **`[6]`** | **Desinstalar Office 2024** — remove tudo, apps específicos, por XML ou só o `ProofingTools` |
| **`[7]`** | **Manutenção** — ativação (`ospp.vbs`), atualização via CDN, limpeza de cache/logs/sobras, histórico de versões e links oficiais |
| **`[0]`** | **Sair / Voltar** (padronizado em todas as telas) |

### Atalhos Úteis
- **Durante download, instalação ou desinstalação:** pressione **`C`** ou **`ESC`** para cancelar e voltar ao menu.
- **No Passo 3 (Versão/Build):** escolha **`[1]`** para sempre baixar a mais recente (`AUTO`) ou **`[2]`** para escolher uma compilação do histórico oficial.

---

## 🔗 Links Oficiais da Microsoft

- [Office Customization Tool (`config.office.com`)](https://config.office.com/deploymentsettings)
- [Office Deployment Tool (`setup.exe`)](https://www.microsoft.com/download/details.aspx?id=49117)
- [Histórico de atualizações do Office LTSC 2024 (PT-BR)](https://learn.microsoft.com/pt-br/officeupdates/update-history-office-2024)

> **Nota:** Este utilitário utiliza exclusivamente o mecanismo oficial **Office Deployment Tool (`setup.exe`)** da Microsoft e **não contém nem integra ativadores não oficiais**. Para ativação, utilize uma licença ou servidor KMS válido.

---

## 👨‍💻 Sobre o Autor

Desenvolvido e mantido por **Emerson Teles** (conhecido na comunidade como **Emertels**).

Entusiasta de tecnologia, informática, jogos, manutenção de sistemas e tradução/localização de softwares para Português do Brasil (PT-BR). Desenvolvedor focado em utilitários práticos, ferramentas de produtividade, automação inteligente em PowerShell e soluções completas de localização técnica que aproximam ferramentas modernas do público brasileiro.

### 🛠️ Projetos & Contribuições

- [AI-Chat-Vault](https://github.com/Emertels/AI-Chat-Vault) — Backup portátil e recuperação de conversas locais de 20+ ferramentas e assistentes de IA.
- [Antigravity — Tradução PT-BR](https://github.com/Emertels/Antigravity-Traducao-PTBR) — Localização completa do Antigravity para Português do Brasil.
- [Firefox-Old-Theme](https://github.com/Emertels/Firefox-Old-Theme) — Gerenciador PowerShell bilíngue (PT/EN) para restaurar o tema clássico Proton Anti-Nova no Firefox 157+.
- [PSBBN-Translator](https://github.com/Emertels/PSBBN-Translator) — Suíte corporativa de tradução e localização para o PSBBN Definitive Project (PlayStation 2) em 40 idiomas.
- [Suite-Emuladores](https://github.com/Emertels/Suite-Emuladores) — Suíte inteligente em PowerShell para download e atualização autônoma de 56 emuladores e frontends no Windows.
- [Windows-Update-Manager](https://github.com/Emertels/Windows-Update-Manager) — Gerenciador PowerShell multilíngue de busca, download e manutenção de atualizações do Windows 10/11.

### 🌐 Conecte-se comigo & Comunidades Oficiais

<div align="left">

[![GitHub](https://img.shields.io/badge/GitHub-Emertels-181717?style=for-the-badge&logo=github&logoColor=white)](https://github.com/emertels)
[![Website](https://img.shields.io/badge/Website-Emerson_Teles-0070F3?style=for-the-badge&logo=googlechrome&logoColor=white)](https://emertels.github.io)
[![Discord](https://img.shields.io/badge/Discord-Emertels%20Server-5865F2?style=for-the-badge&logo=discord&logoColor=white)](https://emertels.github.io/discord)
[![X / Twitter](https://img.shields.io/badge/X_Twitter-@emertels-000000?style=for-the-badge&logo=x&logoColor=white)](https://x.com/emertels)
[![YouTube](https://img.shields.io/badge/YouTube-Emerson_Teles-FF0000?style=for-the-badge&logo=youtube&logoColor=white)](https://www.youtube.com/@emersonteles2379)
[![Telegram](https://img.shields.io/badge/Telegram-Aplicativos%20Mods-2CA5E0?style=for-the-badge&logo=telegram&logoColor=white)](https://t.me/apksmodsandroid)
[![Ko-fi](https://img.shields.io/badge/Ko--fi-Apoiar%20Projeto-FF5E5B?style=for-the-badge&logo=kofi&logoColor=white)](https://ko-fi.com/emertels)

</div>

---

<div align="center">

**🌐 Idiomas / Languages:** [Português (Brasil)](README.md) • [English](README-EN.md)

</div>
