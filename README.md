# Sistema de Comunicação e Controle de Qualidade (CRM)

Este projeto é uma ferramenta de automação Desktop desenvolvida em Python para gerenciar o relacionamento com o cliente (CRM) no pós-venda.

O sistema atua como um assistente pessoal, automatizando o envio de e-mails personalizados via **Outlook** e acionando rotinas de disparo de mensagens via **WhatsApp** (através de macros Excel), tudo controlado por uma interface gráfica simples.

---

## 🚀 Funcionalidades Principais

### 1. Envio Inteligente de E-mails (Outlook)
O robô lê a base de dados e identifica automaticamente o momento certo de contactar o cliente:
- **Cálculo Automático:** Analisa a "Data de Instalação" de cada cliente.
- **Régua de Relacionamento:** Verifica se há uma mensagem programada para aquele dia específico (ex: Boas-vindas no dia 1, Pesquisa de satisfação no dia 30).
- **Personalização:** Substitui marcadores como `[Nome]` pelo nome real do cliente no corpo do e-mail.

### 2. Integração com WhatsApp (Excel VBA)
- Executa macros VBA complexas (`enviarWhatsAppPersonalizado`) de forma oculta.
- Utiliza *threading* (processamento paralelo) para que a tela do sistema não trave enquanto o Excel trabalha em segundo plano.

### 3. Interface e Controle
- Painel visual com botões claros para operação.
- Relatório final exibindo: Tempo total de execução, e-mails enviados com sucesso e falhas detalhadas.

---

## 🛠️ Pré-requisitos do Sistema

Para que a automação funcione corretamente, o computador deve possuir:

1.  **Sistema Operacional Windows:** Necessário devido à integração nativa com bibliotecas COM (`win32com`).
2.  **Microsoft Office Instalado:**
    - **Outlook:** Deve estar instalado (versão Desktop) e logado na conta de e-mail.
    - **Excel:** Necessário para manipular a base `.xlsm`.
3.  **Python 3.12+** instalado.

---

## 📊 Estrutura do Arquivo Excel (Input)

O sistema depende de um arquivo Excel habilitado para macros (`.xlsm`).

📥 **[Clique aqui para baixar a Planilha Modelo (Template)](https://github.com/vmontesNT/controle-qualidade/raw/main/BASE_CRM_TEMPLATE.xlsm)**

> **Nota:** O link acima funcionará assim que você subir o arquivo `BASE_CRM_TEMPLATE.xlsm` para o GitHub.

Caso queira criar do zero, o arquivo deve conter **obrigatoriamente** duas abas com as estruturas abaixo:

### Aba 1: `BASE DE DADOS`
O cabeçalho deve começar na **Linha 3** (os dados começam na linha 4).

| Coluna Obrigatória | Descrição | Exemplo |
| :--- | :--- | :--- |
| **Data de instalação** | Data de referência para o cálculo de dias. | `01/01/2024` |
| **Email** | Endereço de e-mail do cliente. | `cliente@email.com` |
| **Nome_WhatsApp** | Nome usado para personalizar a mensagem. | `João Silva` |

### Aba 2: `COMUNICADO`
Define a regra de envio (qual mensagem enviar em qual dia).

| Coluna | Descrição |
| :--- | :--- |
| **Dia** | Dias corridos após a instalação (ex: 7). |
| **Mensagem Sugestão** | Texto do corpo do e-mail. Pode conter `[Nome]`. |

---

## 📦 Instalação e Configuração

Siga os passos abaixo para configurar o projeto em sua máquina:

### 1. Clonar o Repositório
Abra o terminal (Git Bash ou PowerShell) e execute:

```bash
git clone [https://github.com/vmontesNT/controle-qualidade.git](https://github.com/vmontesNT/controle-qualidade.git)
cd controle-qualidade