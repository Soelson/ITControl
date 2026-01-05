# 🖥️ Sistema de Relatórios de TI - Web v2.0

Sistema completo para controle de indisponibilidades e incidentes de TI com interface web moderna.

---

## 🚀 Instalação e Execução

### 1. Instalar dependências

```bash
pip install -r requirements.txt
```

### 2. Executar o sistema

```bash
python app.py
```

### 3. Acessar no navegador

```
http://localhost:5000
```

Para acessar de outras máquinas na rede:
```
http://SEU_IP:5000
```

---

## 📋 Funcionalidades

### 📊 Dashboard
- Cards com estatísticas em tempo real
- Gráfico de pizza: incidentes por tipo
- Gráfico de barras: últimos 7 dias

### 📝 Registrar Incidente
- 6 tipos de incidentes
- 4 níveis de severidade
- Cálculo automático de duração
- Opção de notificar via Telegram

### 📄 Relatórios
- Preview em tempo real
- Exportação para PDF
- Exportação para Excel
- Filtros por período

### 📋 Histórico
- Lista completa de incidentes
- Filtros por tipo e severidade
- Exclusão individual ou em massa

### ⚙️ Configurações
- Integração com Telegram
- Configurações gerais do sistema

---

## 🔧 Estrutura do Projeto

```
sistema_ti_web/
├── app.py                 # Aplicação Flask principal
├── requirements.txt       # Dependências Python
├── README.md             # Esta documentação
├── dados_incidentes.json # Banco de dados (criado automaticamente)
├── config_telegram.json  # Config Telegram (criado automaticamente)
└── templates/            # Templates HTML
    ├── base.html         # Template base
    ├── index.html        # Dashboard
    ├── registrar.html    # Registro de incidentes
    ├── relatorios.html   # Geração de relatórios
    ├── historico.html    # Histórico
    └── configuracoes.html # Configurações
```

---

## 📱 Configurando o Telegram

1. Procure **@BotFather** no Telegram
2. Envie `/newbot` e siga as instruções
3. Copie o **Token** fornecido
4. Inicie conversa com seu bot e envie qualquer mensagem
5. Acesse: `https://api.telegram.org/bot<TOKEN>/getUpdates`
6. Encontre seu **Chat ID** na resposta
7. Configure em **⚙️ Configurações** no sistema

---

## 🌐 Deploy no WSL

1. Clone/copie os arquivos para o WSL
2. Instale as dependências: `pip install -r requirements.txt`
3. Execute: `python app.py`
4. O sistema ficará disponível em `http://localhost:5000`

### Para acesso externo (rede local):

O Flask já está configurado com `host='0.0.0.0'`, permitindo acesso de qualquer IP na rede.

Para descobrir o IP do WSL:
```bash
hostname -I
```

---

## 📊 API Endpoints

| Método | Endpoint | Descrição |
|--------|----------|-----------|
| GET | `/api/dashboard` | Dados do dashboard |
| GET | `/api/incidentes` | Lista incidentes |
| POST | `/api/incidentes` | Cria incidente |
| DELETE | `/api/incidentes/<id>` | Deleta incidente |
| DELETE | `/api/incidentes/limpar` | Limpa todos |
| GET | `/api/relatorio/preview` | Preview do relatório |
| GET | `/api/relatorio/pdf` | Download PDF |
| GET | `/api/relatorio/excel` | Download Excel |
| POST | `/api/configuracoes` | Salva configurações |
| POST | `/api/telegram` | Salva config Telegram |
| POST | `/api/telegram/testar` | Testa Telegram |

---

## 🔄 Migração de Dados

Se você já possui dados da versão desktop (`dados_incidentes.json`), basta copiar o arquivo para a pasta do projeto web. A migração é automática.

---

**Desenvolvido com ❤️ para gestão eficiente de TI**
