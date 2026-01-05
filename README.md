# 📊 Sistema de Indicadores de TI v2.0

Sistema web completo para gestão de indicadores de infraestrutura de TI com módulo de GMUD (Gestão de Mudanças).

![Python](https://img.shields.io/badge/Python-3.8+-blue.svg)
![Flask](https://img.shields.io/badge/Flask-2.3+-green.svg)
![License](https://img.shields.io/badge/License-MIT-yellow.svg)

## 🎯 Funcionalidades

### 📈 4 Indicadores de TI
- 🖥️ **Disponibilidade de Servidores** - Uptime dos servidores
- 📶 **Estabilidade da Rede** - Performance da rede
- 🌐 **Índice de Queda** - Registro de quedas de rede
- 📋 **% OS Concluídas** - Ordens de serviço finalizadas

### 📋 Módulo GMUD
- Gestão completa de mudanças de infraestrutura
- Workflow de aprovação (Rascunho → Aprovação → Execução → Conclusão)
- Checklist de preparação padrão
- Planos de execução, rollback e teste
- Histórico de alterações
- Geração de PDF

### 🔔 Integrações
- **Telegram Bot** - Notificações e comandos
- **Email SMTP** - Relatórios semanais automáticos com PDF anexo

### 👥 Autenticação
- Perfis: Admin e Suporte
- Gestão de usuários
- Sessões seguras

## 🚀 Instalação

### Pré-requisitos
- Python 3.8+
- pip

### Passos

```bash
# 1. Clone o repositório
git clone https://github.com/SEU_USUARIO/sistema-ti-web.git
cd sistema-ti-web

# 2. Instale as dependências
pip install -r requirements.txt

# 3. Execute o sistema
python3 app.py

# 4. Acesse no navegador
http://localhost:5000
```

## 🔐 Credenciais Padrão

| Usuário | Senha | Perfil |
|---------|-------|--------|
| admin | admin123 | Administrador |
| suporte | suporte123 | Suporte Técnico |

⚠️ **Importante:** Altere as senhas padrão após o primeiro acesso!

## 📁 Estrutura do Projeto

```
sistema-ti-web/
├── app.py                 # Aplicação principal Flask
├── requirements.txt       # Dependências Python
├── README.md             # Documentação
├── .gitignore            # Arquivos ignorados pelo Git
├── templates/            # Templates HTML (Jinja2)
│   ├── base.html         # Template base
│   ├── index.html        # Dashboard
│   ├── login.html        # Tela de login
│   ├── gmud_*.html       # Telas do módulo GMUD
│   └── ...
└── static/               # Arquivos estáticos
    ├── css/
    └── js/
```

## 📊 Arquivos de Dados (gerados automaticamente)

| Arquivo | Descrição |
|---------|-----------|
| `dados_indicadores.json` | Registros de indicadores |
| `dados_gmud.json` | GMUDs cadastradas |
| `config_telegram.json` | Configuração do bot Telegram |
| `config_email.json` | Configuração SMTP |
| `usuarios.json` | Usuários do sistema |

## 🤖 Comandos do Bot Telegram

| Comando | Descrição |
|---------|-----------|
| `/status` | Ver indicadores atuais |
| `/servidor 30 Descrição` | Registrar indisponibilidade |
| `/rede 15 Descrição` | Registrar instabilidade |
| `/queda Descrição` | Registrar queda de rede |
| `/os 5 45` | Atualizar OS (abertas/concluídas) |
| `/ajuda` | Ver todos os comandos |

## 📧 Configuração de Email

### Gmail
- Servidor: `smtp.gmail.com`
- Porta: `587` (TLS)
- Use [Senha de App](https://myaccount.google.com/apppasswords)

### Outlook/Office 365
- Servidor: `smtp.office365.com`
- Porta: `587`

## 🛠️ Tecnologias

- **Backend:** Python, Flask
- **Frontend:** HTML5, CSS3, JavaScript, Bootstrap 5
- **PDF:** FPDF2
- **Excel:** OpenPyXL
- **Agendamento:** APScheduler
- **Charts:** Chart.js

## 📝 Licença

Este projeto está sob a licença MIT.

## 👨‍💻 Autor

Desenvolvido por **Soelson Cordeiro**

---

⭐ Se este projeto foi útil, deixe uma estrela!
