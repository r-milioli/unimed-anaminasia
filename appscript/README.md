# Acolhimento Social — App (Google Apps Script)

App web efêmero para preencher a **Ficha de Acolhimento Social** (Unimed Serrana RJ), gravar tudo em **planilha** e gerar **PDF** próximo ao modelo oficial.

Pensado para 1–3 pessoas e ~100 atendimentos.

## O que você precisa

- Conta Google pessoal (da assistente social)
- 10–15 minutos para publicar

## Instalação (passo a passo)

### 1. Criar a planilha

1. Acesse [https://sheets.google.com](https://sheets.google.com)
2. Nova planilha → renomeie para `Acolhimento Social`
3. Menu **Extensões → Apps Script**

### 2. Colar os arquivos do projeto

No editor Apps Script:

1. Apague o conteúdo padrão de `Código.gs`
2. Crie os arquivos abaixo (ícone **+** ao lado de Arquivos) e copie o conteúdo de cada um desta pasta `appscript/`:

| Arquivo no Apps Script | Tipo | Origem |
|---|---|---|
| `Code.gs` | Script | `Code.gs` |
| `Config.gs` | Script | `Config.gs` |
| `Sheet.gs` | Script | `Sheet.gs` |
| `Pdf.gs` | Script | `Pdf.gs` |
| `Logos.gs` | Script | `Logos.gs` |
| `Menu.gs` | Script | `Menu.gs` |
| `Index` | HTML | `Index.html` |
| `Styles` | HTML | `Styles.html` |
| `JavaScript` | HTML | `JavaScript.html` |
| `AcessoNegado` | HTML | `AcessoNegado.html` |

> Nos arquivos HTML, o Apps Script **não** usa a extensão `.html` no nome — use só `Index`, `Styles`, etc.

### 3. Inicializar

1. No editor, selecione a função `inicializarSistema`
2. Clique em **Executar**
3. Autorize a conta Google (permisões de planilha e Drive)
4. Confirme o alerta de sucesso

Isso cria:

- aba **Atendimentos** (todos os campos)
- aba **Usuarios** (com o seu e-mail já liberado)
- aba **Config**
- pasta no Drive **PDFs Acolhimento Social**

### 4. Liberar quem pode usar

Na aba **Usuarios**, deixe assim:

| email | nome | ativo |
|---|---|---|
| esposa@gmail.com | Nome dela | sim |
| outra@gmail.com | Colega | sim |

### 5. Publicar o App da Web

1. No Apps Script: **Implantar → Nova implantação**
2. Tipo: **App da Web**
3. Descrição: `Acolhimento v1`
4. **Executar como:** Eu
5. **Quem tem acesso:** Qualquer pessoa com Conta Google
6. Implantar → copiar o **URL**

Abra o URL no celular ou PC (logado com e-mail liberado).

> Se alterar código depois: **Implantar → Gerenciar implantações → Editar (lápis) → Nova versão**.

## Uso no dia a dia

1. Abrir o link do app
2. **Novo atendimento** → preencher as 8 seções
3. **Salvar** a qualquer momento (grava na planilha)
4. Na última seção: **Salvar e gerar PDF** (ou gerar depois na lista)
5. No fim do dia: filtro **Só hoje** → abrir/baixar os PDFs

Os PDFs ficam na pasta do Drive e o link também na coluna `pdf_url` da planilha.

## PDF

O PDF é montado automaticamente com:

- logo Unimed Serrana RJ
- mesmas seções e redação da ficha
- checkboxes no formato `( X )` / `(   )`
- selo ANS e rodapé de contato

Não é um clone pixel-a-pixel do Word, mas fica **bem próximo** e adequado para apresentar/arquivar.

## Encerrar o projeto (~depois dos 100)

1. Baixar a planilha: **Arquivo → Fazer download → Excel/CSV**
2. Baixar a pasta de PDFs do Drive
3. Remover a implantação do Apps Script
4. (Opcional) Excluir planilha/pasta se não precisar mais

## Solução rápida de problemas

| Problema | O que fazer |
|---|---|
| “Acesso não autorizado” | Confira e-mail na aba Usuarios e `ativo = sim` |
| Erro ao gerar PDF | Rode de novo `inicializarSistema` (cria a pasta) |
| App antigo após mudança | Crie **nova versão** na implantação |
| E-mail em branco / bloqueio | Abra o link em aba anônima, faça login Google e tente outra vez |

## Arquivos desta pasta

Código pronto para colar no Apps Script. Não precisa de Node/npm para usar.
