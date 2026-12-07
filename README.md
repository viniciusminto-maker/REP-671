# 🕒 Relógios Excel + AFD

Cadastre funcionários **com foto** nos relógios de ponto direto de uma planilha Excel e baixe o **AFD** de cada relógio — tudo por uma janela com botões, sem digitar nada no relógio.

## O que faz

| | |
|---|---|
| 📤 **Enviar funcionários** | Lê **NOME, CPF e FOTO** do Excel e cadastra em todos os relógios (com foto para o reconhecimento facial). O CPF vira o ID da pessoa no relógio. |
| 📥 **Baixar AFD** | Baixa as batidas de cada relógio e salva em `AFD\<nome do relógio>\AFD_<relógio>_<data>.txt`. |
| ⚙️ **Automático** | Instala um serviço (Agendador de Tarefas do Windows) que baixa o AFD e/ou envia os funcionários **novos ou alterados** sozinho — a cada X minutos ou em horários fixos. |

## Relógios compatíveis

| Marca | Protocolo | AFD |
|---|---|---|
| 🟦 **Control iD** | API web `*.fcgi` | AFD oficial do próprio relógio |
| 🟩 **Intelbras / Dahua** | RPC2 | Gerado a partir das batidas (Portaria 671), últimos 60 dias |
| 🟧 **EVO Facial / AiFace** | `/api` JSON | Gerado a partir das batidas (Portaria 671) |

A opção **Automático** descobre a marca sozinha.

## Como usar

1. Abra o **RelogiosExcelAFD.exe** (ou `python RelogiosExcelAFD.py`).
2. Aba **⏰ Relógios** → ➕ **Adicionar relógio** (nome, marca, IP, usuário, senha) → 🔌 **Testar conexão**.
3. Aba **👥 Funcionários** → 📄 **Criar planilha modelo** (ou 📊 **Escolher planilha**) e preencha:

   | NOME | CPF | FOTO |
   |---|---|---|
   | Maria da Silva | 123.456.789-09 | maria.jpg |

   A foto pode estar **colada na célula**, ter o **nome do arquivo** na coluna FOTO (na pasta `fotos` ao lado da planilha) ou ser salva como `fotos\<CPF>.jpg`.
4. Confira a lista (amarelo = atenção, vermelho = não será enviado) e clique **📤 Enviar funcionários para os relógios**. Selecione alguns nomes para enviar só eles.
5. **📥 Baixar AFD dos relógios** → os arquivos vão para a pasta AFD (botão **📂 Abrir pasta do AFD**).
6. (Opcional) Aba **⚙️ Automático** → escolha o que fazer e quando → **✅ Instalar serviço**.

> ✅ O programa **nunca apaga** ninguém do relógio: quem já está cadastrado (mesmo CPF) é **atualizado** — nome e foto — e quem não está é criado.

## Gerar o .exe

Dê dois cliques em **`GERAR_EXE.bat`** (instala as dependências e gera `RelogiosExcelAFD.exe`). Para usar em outro computador basta copiar o `.exe`.

Rodando pelo código: `pip install -r requirements.txt` e `python RelogiosExcelAFD.py`.

## Arquivos criados ao usar (fora do git)

| | |
|---|---|
| `config.json` | Relógios (IPs e **senhas**), planilha e pastas — criado na 1ª execução |
| `AFD\` | AFDs baixados, uma pasta por relógio |
| `logs\` | Histórico mensal, última execução automática e controle de quem já foi enviado |

Linha de comando: `RelogiosExcelAFD.exe --auto` faz uma rodada do automático sem abrir janela.
