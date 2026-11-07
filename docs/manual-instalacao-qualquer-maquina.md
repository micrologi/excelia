# Manual Completo de Instalação do Excelia IA (Qualquer Máquina e Sistema)

Este manual explica como instalar e utilizar o suplemento **Excelia IA — Copiloto de Planilhas** em **qualquer computador** (Windows, macOS ou Web), sem precisar instalar Node.js nem baixar o código-fonte do projeto.

---

## Sumário

1. [Pré-requisito: Instalar e Configurar o Ollama](#1-pré-requisito-instalar-e-configurar-o-ollama)
2. [Baixar o Arquivo de Manifesto do Suplemento](#2-baixar-o-arquivo-de-manifesto-do-suplemento)
3. [Instalação no Excel para Web (Windows, Mac ou Linux)](#3-instalação-no-excel-para-web-windows-mac-ou-linux)
4. [Instalação no Excel Desktop para Windows](#4-instalação-no-excel-desktop-para-windows)
5. [Instalação no Excel Desktop para macOS](#5-instalação-no-excel-desktop-para-macos)
6. [Implantação Corporativa (Microsoft 365 Admin Center)](#6-implantação-corporativa-microsoft-365-admin-center)
7. [Primeiro Uso e Solução de Problemas](#7-primeiro-uso-e-solução-de-problemas)

---

## 1. Pré-requisito: Instalar e Configurar o Ollama

O Excelia utiliza o **Ollama** para processar fórmulas, gráficos e análises com privacidade total. O Ollama pode rodar na própria máquina onde o Excel está aberto (`http://localhost:11434`) ou em um servidor na rede da empresa.

### 1.1. Instalar o Ollama e baixar o modelo recomendado

1. Baixe e instale o Ollama em [https://ollama.com/download](https://ollama.com/download).
2. Abra o **Terminal** (macOS/Linux) ou **PowerShell / Prompt de Comando** (Windows) e baixe o modelo recomendado para planilhas:

```bash
# Opção 1: Mais rápido e leve (ideal para notebooks com 8GB+ de RAM)
ollama run qwen3.5:4b

# Opção 2: Máxima precisão em fórmulas complexas
ollama run qwen2.5:7b
```

### 1.2. Habilitar permissão de conexão (CORS) no Ollama

Para que o Microsoft Excel consiga conversar com o Ollama local, é **obrigatório** configurar a variável `OLLAMA_ORIGINS="*"`.

#### No Windows:
1. Feche o Ollama na bandeja do sistema (perto do relógio, clique com o botão direito no ícone do Ollama e selecione **Quit Ollama**).
2. Abra o **PowerShell** e execute o comando abaixo para salvar a permissão permanentemente no seu usuário:
   ```powershell
   [System.Environment]::SetEnvironmentVariable("OLLAMA_ORIGINS", "*", "User")
   ```
3. Abra o aplicativo **Ollama** novamente pelo Menu Iniciar.

#### No macOS:
1. Abra o **Terminal** e execute:
   ```bash
   launchctl setenv OLLAMA_ORIGINS "*"
   ```
2. Feche o aplicativo **Ollama** na barra de menus superior (**Quit Ollama**) e abra-o novamente.

#### No Linux (systemd):
```bash
sudo systemctl edit ollama.service
```
Adicione as linhas:
```ini
[Service]
Environment="OLLAMA_ORIGINS=*"
```
Salve e reinicie:
```bash
sudo systemctl daemon-reload && sudo systemctl restart ollama
```

---

## 2. Baixar o Arquivo de Manifesto do Suplemento

Em qualquer computador onde desejar instalar o suplemento, você precisa apenas de **um único arquivo XML** (`manifest.xml`).

* **Link direto do Manifesto:** `https://excelia-ten.vercel.app/manifest.xml`
* Abra o link acima no navegador, clique com o botão direito na página, selecione **Salvar como...** e salve com o nome **`manifest.xml`**.

---

## 3. Instalação no Excel para Web (Windows, Mac ou Linux)

Esta é a forma mais rápida e funciona em qualquer navegador moderno:

1. Acesse [https://excel.office.com](https://excel.office.com) e abra uma planilha.
2. No menu superior, clique na aba **Inserir** (*Insert*) > **Suplementos** (*Add-ins*) ou **Meus Suplementos** (*My Add-ins*).
3. Na janela que abrir, clique em **Gerenciar Meus Suplementos** (canto superior direito) > **Carregar Meu Suplemento** (*Upload My Add-in*).
4. Clique em **Procurar...**, selecione o arquivo `manifest.xml` baixado no Passo 2 e clique em **Carregar**.
5. O botão **Abrir Excelia** aparecerá imediatamente na faixa de opções do Excel.

---

## 4. Instalação no Excel Desktop para Windows

No Windows, o Excel Desktop carrega suplementos personalizados por meio de uma **Pasta Compartilhada Confiável** (*Shared Folder Catalog*):

### Passo a passo:
1. Crie uma pasta no seu computador, por exemplo: `C:\ExceliaAddin` e coloque o arquivo `manifest.xml` dentro dela.
2. Clique com o botão direito na pasta `C:\ExceliaAddin` > **Propriedades** > aba **Compartilhamento** > clique em **Compartilhar...**.
3. Selecione o seu próprio usuário, clique em **Compartilhar** e **copie o caminho de rede** exibido (exemplo: `\\NOME-DO-SEU-PC\ExceliaAddin`).
4. Abra o **Microsoft Excel Desktop** e vá em **Arquivo** > **Opções** > **Central de Confiabilidade** > **Configurações da Central de Confiabilidade...**.
5. No menu lateral esquerdo, clique em **Catálogos de Suplementos Confiáveis** (*Trusted Add-in Catalogs*).
6. No campo **URL do catálogo**, cole o caminho de rede (`\\NOME-DO-SEU-PC\ExceliaAddin`) e clique em **Adicionar catálogo**.
7. Marque a caixa **Mostrar no Menu** (*Show in Menu*), clique em **OK** e **reinicie o Excel**.
8. Após reabrir o Excel, vá em **Inserir** > **Meus Suplementos** > aba **Pasta Compartilhada**, selecione **Excelia IA — Copiloto de Planilhas** e clique em **Adicionar**.

---

## 5. Instalação no Excel Desktop para macOS

No macOS, você pode instalar o suplemento com **1 único comando** no Terminal (sem precisar baixar nada manualmente):

### Opção A: Instalação automática em 1 comando (Recomendado)
1. Feche o Microsoft Excel caso esteja aberto.
2. Abra o aplicativo **Terminal** no Mac e cole o comando abaixo:

```bash
mkdir -p ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef && curl -sL https://excelia-ten.vercel.app/manifest.xml -o ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef/manifest.xml && echo "✓ Excelia instalado com sucesso no Excel!"
```

3. Abra o **Microsoft Excel**, vá em **Inserir** > seta ao lado de **Meus Suplementos** > selecione **Excelia IA** (ou clique direto na aba **✦ Excelia IA** no topo do Excel).

### Opção B: Instalação manual pelo Finder
1. No Finder, pressione `Cmd + Shift + G` (Ir para a Pasta).
2. Digite o caminho abaixo e pressione Enter:
   ```text
   ~/Library/Containers/com.microsoft.Excel/Data/Documents/wef
   ```
   *(Se a pasta `wef` não existir dentro de `Documents`, crie uma pasta chamada `wef`)*.
3. Cole o arquivo `manifest.xml` dentro da pasta `wef` e reinicie o Excel.

---

## 6. Implantação Corporativa (Microsoft 365 Admin Center)

Se você é administrador de TI e deseja disponibilizar o **Excelia IA** automaticamente para múltiplos usuários da organização sem precisar configurar máquina por máquina:

1. Acesse o [Centro de Administração do Microsoft 365](https://admin.microsoft.com).
2. No menu lateral, vá em **Configurações** > **Aplicativos Integrados** (*Integrated apps*) > **Suplementos** (*Add-ins*).
3. Clique em **Implantar Suplemento** (*Deploy Add-in*) > **Avançar** > **Carregar aplicativos personalizados** (*Upload custom apps*).
4. Selecione a opção **Tenho uma URL para o arquivo de manifesto** e informe:
   ```text
   https://excelia-ten.vercel.app/manifest.xml
   ```
   *(Ou envie o arquivo `manifest.xml` baixado)*.
5. Escolha os usuários ou grupos da empresa que receberão o suplemento e conclua a implantação. O suplemento aparecerá automaticamente no Excel (Windows, Mac e Web) de todos os usuários selecionados.

---

## 7. Primeiro Uso e Solução de Problemas

### Configurando a conexão dentro do Excelia
1. Com o painel lateral do **Excelia Copilot** aberto no Excel, clique no botão de status/engrenagem **⚙️** no canto superior direito.
2. Confirme se o endereço está como `http://localhost:11434` (ou informe o endereço IP/domínio do servidor Ollama da sua rede).
3. Clique em **Testar Conexão**.
4. Escolha o modelo desejado na lista e clique em **Salvar Configurações**.

### Solução de Problemas Comuns

| Sintoma | Causa Provável | Como Resolver |
| :--- | :--- | :--- |
| **Botão "Testar Conexão" exibe erro de conexão / CORS** | O Ollama está fechado ou sem a variável `OLLAMA_ORIGINS="*"`. | Siga a seção [1.2](#12-habilitar-permissão-de-conexão-cors-no-ollama), reinicie o Ollama e teste em `http://localhost:11434` no navegador. |
| **No Excel Desktop para Mac, o Ollama local responde no navegador mas falha dentro do Excel** | O WebView do macOS bloqueia páginas remotas `HTTPS` chamando `http://localhost` (*Mixed Content / App Transport Security*). | No Mac, utilize um túnel HTTPS local para a porta `11434`, um servidor Ollama com HTTPS na rede, ou rode o suplemento localmente (`npm start` com `npm run sideload:mac`). |
| **O suplemento não aparece em "Meus Suplementos" no Windows** | O Excel não foi reiniciado após adicionar o Catálogo Confiável ou a pasta não foi compartilhada na rede local. | Verifique se o caminho `\\SEU-PC\ExceliaAddin` abre no Windows Explorer, confirme a caixa **Mostrar no Menu** na Central de Confiabilidade e reinicie o Excel. |
| **Lista de modelos vazia ao conectar** | O Ollama está rodando, mas nenhum modelo foi baixado ainda. | Execute `ollama run qwen3.5:4b` ou `ollama run qwen2.5:7b` no terminal. |

