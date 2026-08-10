# Portal Cooperar — Plataforma modular da cooperativa

Plataforma em **Google Apps Script** (Web App) que hospeda **módulos** independentes.
Cada módulo é um sistema completo, com suas próprias abas, e novos módulos podem ser
adicionados conforme a necessidade. Um **seletor de módulos** na barra lateral alterna
entre eles.

- **Módulo Ofícios** — geração de ofícios de abertura de parâmetros, **fluxo de duas
  assinaturas gov.br** (uma após a outra), **notificação por e-mail** e **arquivo
  histórico** em ordem crescente de número.
- **Módulo Atas** — **repositório de atas**: registro dos dados da reunião, lista de
  participantes (com marcação de quem assinou), **upload do PDF final**, numeração
  manual, **notificação na conclusão** e **geração do documento** da ata (rascunho
  editável) a partir dos campos.

Usa **Google Planilhas** como banco, **Google Drive** para os arquivos e
**Gmail/MailApp** para notificações. A interface não depende de CDNs externas (CSS e
ícones embutidos), para funcionar bem em **redes restritas**.

---

## 1. Como funciona

### Módulo Ofícios

| Aba | Função |
|-----|--------|
| **Geração** | Formulário com todos os dados da operação + os 2 signatários. Gera o Google Doc → PDF e inicia o fluxo. |
| **Assinaturas** | Ofícios pendentes, com *stepper* mostrando a etapa (1ª → 2ª → concluído). Baixe o PDF, assine no gov.br e envie de volta. |
| **Arquivo Histórico** | Ofícios finalizados (com 2 assinaturas), em ordem crescente de número, com download do PDF. |

### Módulo Atas

| Aba | Função |
|-----|--------|
| **Registrar Ata** | Tipo de reunião (campo livre), número manual, data/hora, local, pauta, deliberações, participantes (nome/cargo/assinou) e upload do PDF final. Botões: salvar rascunho, **gerar documento** (rascunho editável no Docs) e salvar e concluir (notifica por e-mail). |
| **Repositório** | Atas registradas, com status, contagem de assinaturas, download do PDF e geração/edição do documento. |

> **Atas × ofícios:** a ata **não** usa o fluxo gov.br — as assinaturas são físicas.
> O sistema controla quem assinou e guarda o PDF final. O documento gerado usa o
> **logo de cabeçalho** e a **marca d'água central** configurados. A marca d'água no
> Google Docs é uma aproximação (imagem clara ao centro, repetida por página).

### Configurações (compartilhadas)

Nome/identificação da cooperativa (inclusive CNPJ, NIRE, endereço e telefone para o
cabeçalho da ata), destinatário e prefixo dos ofícios, número inicial da sequência de
ofícios, e-mail de notificação de conclusão de ata, **logo do cabeçalho** e **logo
central/marca d'água**, e signatários padrão de ofício.

### Fluxo de assinatura (gov.br, em sequência)

O sistema **orquestra** as assinaturas usando o portal oficial e gratuito
**Assinador gov.br** (`https://assinador.iti.br/`):

1. Ao gerar o ofício → status **Aguardando 1ª assinatura**. O 1º signatário recebe
   um **e-mail com link** para o protocolo.
2. O 1º signatário: **baixa o PDF** → **assina no gov.br** → **envia o PDF assinado**
   de volta pela aba Assinaturas. O status vira **Aguardando 2ª assinatura** e o
   2º signatário é **notificado automaticamente**.
3. O 2º signatário repete o processo sobre o PDF já assinado. Ao enviar, o ofício é
   marcado como **Finalizado** e arquivado com as duas assinaturas.

A ordem "um após o outro" é garantida pelo próprio fluxo (o 2º só é chamado depois do 1º).

> **Sobre a assinatura via API gov.br:** existe uma API oficial de assinatura do ITI,
> porém ela exige **credenciamento formal junto ao gov.br** (client_id/secret e
> aprovação). Por isso, a versão atual usa o **portal oficial + reenvio do PDF assinado**,
> que já é juridicamente válido e não depende de credenciais de governo. O código está
> organizado para permitir, no futuro, trocar essa etapa por integração via API sem
> mexer no restante do sistema.

---

## 2. Estrutura do projeto

```
src/
├── appsscript.json        # Manifesto (escopos, web app)
├── Config.gs              # Constantes + leitura/escrita de configurações
├── Setup.gs               # setupSistema(): cria planilha e pastas (rodar 1x)
├── Codigo.gs              # doGet (Web App), include(), estado inicial
├── Oficios.gs             # Numeração, criação, consulta, serialização
├── Documento.gs           # Gera o Google Doc do ofício e exporta o PDF  ← MODELO
├── Assinaturas.gs         # Fluxo de 2 assinaturas (upload sequencial)
├── Email.gs               # Notificações com link do protocolo
├── Atas.gs                # Módulo Atas: repositório + geração do documento
├── LogoPadrao.gs          # Logo padrão embutido (cabeçalho)
└── ui/
    ├── Index.html         # Shell (sidebar, seletor de módulos, topbar, footer)
    ├── Estilos.html       # CSS próprio (tema navy "Trust & Equity")
    ├── TabGeracao.html    # Ofícios — Geração
    ├── TabAssinaturas.html# Ofícios — Assinaturas (stepper + upload)
    ├── TabArquivo.html    # Ofícios — Arquivo Histórico (tabela)
    ├── TabAtas.html       # Atas — Registrar + Repositório
    ├── TabConfig.html     # Configurações
    └── Script.html        # Lógica do cliente (google.script.run)

dist/                      # Versão UNIFICADA (gerada de src/) p/ instalação manual
├── Codigo.gs              # Todo o código do servidor em 1 arquivo
└── Index.html             # Toda a interface (CSS+HTML+JS) em 1 arquivo
```

---

## 3. Implantação (deploy)

### Opção A — via `clasp` (recomendada)

Pré-requisitos: Node.js instalado.

```bash
npm install -g @google/clasp
clasp login

# criar um novo projeto Apps Script (standalone)
clasp create --type webapp --title "Portal de Ofícios" --rootDir ./src
# isso cria src/.clasp.json e src/appsscript.json — mova o .clasp.json para a raiz
# ou copie o modelo:
cp .clasp.json.example .clasp.json     # e cole o scriptId gerado

clasp push        # envia todos os arquivos de ./src
clasp open        # abre o editor no navegador
```

### Opção B — manual simplificada (apenas 2 arquivos — recomendada p/ rede restrita)

Para evitar erros de "arquivo faltando" (ex.: `CFG is not defined`), use os arquivos
**já unificados** da pasta [`dist/`](dist/):

1. Acesse <https://script.google.com> → **Novo projeto**.
2. **Código do servidor:** no arquivo de Script que já vem aberto (`Código.gs`),
   **apague tudo** e cole **todo** o conteúdo de **`dist/Codigo.gs`**. Salve.
3. **Interface:** **Arquivo ▸ Novo ▸ HTML**, nomeie exatamente **`ui/Index`**
   (o editor aceita a `/` e mostra como pasta) e cole **todo** o conteúdo de
   **`dist/Index.html`**. Salve.
4. Em **Configurações do projeto (⚙)**, marque *"Mostrar arquivo de manifesto
   appsscript.json"* e cole o conteúdo de `src/appsscript.json` nele.

> Os arquivos de `dist/` são a **junção** dos arquivos de `src/` (gerados
> automaticamente). Não misture os dois: no modo manual use **somente** os de `dist/`.

### Opção C — manual completa (arquivos separados)

Recrie cada arquivo de `src/` no editor (`.gs` → Script; `.html` → HTML, usando o
nome com barra para os de `ui/`, ex.: `ui/Index`, `ui/Estilos`, `ui/Script`) e cole
o manifesto `src/appsscript.json`. Útil se você for editar o código no próprio editor.

### Passos comuns (todas as opções)

4. **Rode `setupSistema()` uma vez**: no editor, selecione a função `setupSistema`
   e clique em **Executar**. Autorize os acessos solicitados. Isso cria a planilha
   e as pastas no seu Drive. (Confira o resultado em *Execuções/Registros*.)
5. **Implante como Web App**: **Implantar ▸ Nova implantação ▸ Tipo: App da Web**.
   - *Executar como*: **Eu** (o dono).
   - *Quem pode acessar*: conforme sua realidade (veja abaixo).
6. Copie a **URL do Web App** — é ela que abre o sistema e que compõe os links dos e-mails.

#### Quem pode acessar (`appsscript.json` → `webapp.access`)

| Valor | Use quando |
|-------|-----------|
| `DOMAIN` (padrão) | Todos usam contas do **mesmo Google Workspace** (recomendado). |
| `ANYONE_ANONYMOUS` | Signatários usam **Gmail comum**/externos e precisam abrir o link do e-mail sem login. O acesso é protegido por *token* no link. |
| `MYSELF` | Apenas o dono usa o app (assina tudo em nome próprio). |

---

## 4. Configuração inicial

Abra o Web App → aba **Configurações** e preencha:

- **Nome da Cooperativa**, **Cidade/UF**, **Destinatário padrão**, **Prefixo do assunto**.
- **Número inicial da sequência** — o próximo ofício será sempre o maior número já
  emitido + 1, nunca abaixo deste valor (ex.: defina 100 para começar no ofício 100).
- **Logo do cabeçalho** — envie o PNG/JPG oficial da marca (sai no **canto direito**
  do cabeçalho do ofício). Enquanto nenhum arquivo for enviado, é usado um logo
  padrão embutido (aproximação da marca Cresol Sicoper, em `src/LogoPadrao.gs`).
- (Opcional) **Signatários padrão** — pré-preenchem o formulário de novos ofícios.

Esses dados também podem ser editados diretamente na aba **Configuracoes** da planilha.

> **Campos opcionais no ofício:** CPF/CNPJ e Valor da Operação podem ficar em
> branco/zerados — nesse caso o documento exibe **"Não definido"**.

---

## 5. Personalizar o modelo do ofício

O layout/texto do documento fica em **`src/Documento.gs`**, função `gerarDocumento_()`.
Lá é montado o Google Doc (cabeçalho com logo à direita, tabela de dados, parecer,
assinaturas lado a lado) e exportado o PDF. Página A4 com margens reduzidas para o
ofício caber em **uma folha**. Ajuste livremente para bater com o padrão oficial.

> Após alterar arquivos de `src/`, rode `python3 tools/build_dist.py` para
> regenerar os bundles de instalação manual em `dist/`.

> Se você tiver o **arquivo-modelo (.docx/.pdf)** do ofício, envie-o: dá para reproduzir
> exatamente o mesmo layout (margens, cabeçalho, brasão, campos e disposição).

---

## 6. Dados e armazenamento

- **Planilha "Portal de Ofícios - Base de Dados"** → aba `Oficios` (um registro por
  ofício, numeração sequencial) e aba `Configuracoes` (chave/valor).
- **Drive** → pasta *Portal de Ofícios* com subpastas `01 - Gerados` e `02 - Assinados`.

---

## 7. Limitações e notas

- A contagem de assinaturas é controlada pelo **fluxo** (envio sequencial), não pela
  leitura do conteúdo do PDF. Confie no processo: cada signatário assina no gov.br e
  reenvia o arquivo.
- Tamanho de upload trafega via `google.script.run` (adequado para ofícios; PDFs muito
  grandes podem ser limitados pelas cotas do Apps Script).
- Cotas diárias de e-mail do Apps Script se aplicam (100/dia em contas gratuitas,
  1.500/dia no Workspace).
