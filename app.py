#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Sistema de Relatórios de TI - Versão Web 2.0
4 Indicadores: Servidores, Estabilidade Rede, Quedas, OS Concluídas
Com Autenticação, Bot Telegram e Email
"""

from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for, session
from functools import wraps
from datetime import datetime, timedelta
from collections import defaultdict
import json
import os
import io
import threading
import hashlib
import requests
import time
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders

# Agendador
from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger

# PDF
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER

# Excel
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

app = Flask(__name__, 
            template_folder=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'templates'),
            static_folder=os.path.join(os.path.dirname(os.path.abspath(__file__)), 'static'))
app.secret_key = 'sistema_ti_secret_key_2024'
app.permanent_session_lifetime = timedelta(hours=8)

# Diretório base para arquivos de dados
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Diretório de dados persistentes (mapeado como volume Docker)
DATA_DIR = os.environ.get('DATA_DIR', os.path.join(BASE_DIR, 'data'))
os.makedirs(DATA_DIR, exist_ok=True)

# Arquivos de dados
ARQUIVO_DADOS = os.path.join(DATA_DIR, 'dados_indicadores.json')
ARQUIVO_TELEGRAM = os.path.join(DATA_DIR, 'config_telegram.json')
ARQUIVO_USUARIOS = os.path.join(DATA_DIR, 'usuarios.json')
ARQUIVO_EMAIL = os.path.join(DATA_DIR, 'config_email.json')
ARQUIVO_GMUD = os.path.join(DATA_DIR, 'dados_gmud.json')
ARQUIVO_INCIDENTE = os.path.join(DATA_DIR, 'dados_incidentes.json')

# Migração automática: move arquivos da raiz /app para /app/data ao iniciar
def _migrar_dados_legado():
    import shutil
    _mapa = {
        'dados_indicadores.json': ARQUIVO_DADOS,
        'config_telegram.json':   ARQUIVO_TELEGRAM,
        'usuarios.json':          ARQUIVO_USUARIOS,
        'config_email.json':      ARQUIVO_EMAIL,
        'dados_gmud.json':        ARQUIVO_GMUD,
        'dados_incidentes.json':  ARQUIVO_INCIDENTE,
    }
    for nome, destino in _mapa.items():
        origem = os.path.join(BASE_DIR, nome)
        if os.path.exists(origem) and not os.path.exists(destino):
            shutil.copy2(origem, destino)
            print(f"[migração] {nome} copiado para {DATA_DIR}/")

_migrar_dados_legado()

# Status possíveis da GMUD
STATUS_GMUD = {
    'rascunho': {'nome': 'Rascunho', 'cor': 'secondary', 'icone': '📝'},
    'aguardando': {'nome': 'Aguardando Aprovação', 'cor': 'warning', 'icone': '⏳'},
    'aprovada': {'nome': 'Aprovada', 'cor': 'info', 'icone': '✅'},
    'em_execucao': {'nome': 'Em Execução', 'cor': 'primary', 'icone': '🔄'},
    'concluida': {'nome': 'Concluída', 'cor': 'success', 'icone': '✔️'},
    'cancelada': {'nome': 'Cancelada', 'cor': 'danger', 'icone': '❌'},
    'rollback': {'nome': 'Rollback Executado', 'cor': 'danger', 'icone': '↩️'}
}

# Tipos de mudança
TIPOS_MUDANCA = {
    'emergencial': {'nome': 'Emergencial', 'cor': 'danger'},
    'normal': {'nome': 'Normal', 'cor': 'primary'},
    'padrao': {'nome': 'Padrão', 'cor': 'success'},
    'planejada': {'nome': 'Planejada', 'cor': 'info'}
}

# Níveis de impacto
NIVEIS_IMPACTO = {
    'alto': {'nome': 'Alto', 'cor': 'danger'},
    'medio': {'nome': 'Médio', 'cor': 'warning'},
    'baixo': {'nome': 'Baixo', 'cor': 'success'}
}

# Níveis de risco
NIVEIS_RISCO = {
    'alto': {'nome': 'Alto', 'cor': 'danger'},
    'medio': {'nome': 'Médio', 'cor': 'warning'},
    'baixo': {'nome': 'Baixo', 'cor': 'success'}
}

# Checklist padrão para mudanças críticas
CHECKLIST_PADRAO = [
    {'id': 1, 'item': 'Backup realizado e testado', 'categoria': 'Preparação'},
    {'id': 2, 'item': 'Plano de rollback documentado', 'categoria': 'Preparação'},
    {'id': 3, 'item': 'Janela de manutenção comunicada', 'categoria': 'Comunicação'},
    {'id': 4, 'item': 'Stakeholders notificados', 'categoria': 'Comunicação'},
    {'id': 5, 'item': 'Equipe de suporte de plantão', 'categoria': 'Recursos'},
    {'id': 6, 'item': 'Ambiente de teste validado', 'categoria': 'Validação'},
    {'id': 7, 'item': 'Scripts/procedimentos revisados', 'categoria': 'Validação'},
    {'id': 8, 'item': 'Monitoramento ativo configurado', 'categoria': 'Monitoramento'},
    {'id': 9, 'item': 'Critérios de sucesso definidos', 'categoria': 'Validação'},
    {'id': 10, 'item': 'Documentação atualizada', 'categoria': 'Documentação'}
]

# ==================== CONSTANTES INCIDENTE ====================

STATUS_INCIDENTE = {
    'aberto':           {'nome': 'Aberto',           'cor': 'danger',    'icone': '🔴'},
    'em_investigacao':  {'nome': 'Em Investigação',  'cor': 'warning',   'icone': '🔍'},
    'em_contencao':     {'nome': 'Em Contenção',     'cor': 'info',      'icone': '🛡️'},
    'resolvido':        {'nome': 'Resolvido',         'cor': 'success',   'icone': '✅'},
    'fechado':          {'nome': 'Fechado',           'cor': 'secondary', 'icone': '🔒'},
    'cancelado':        {'nome': 'Cancelado',         'cor': 'dark',      'icone': '❌'},
}

CATEGORIAS_INCIDENTE = {
    'rede':        {'nome': 'Rede',         'cor': 'primary'},
    'servidor':    {'nome': 'Servidor',     'cor': 'danger'},
    'aplicacao':   {'nome': 'Aplicação',    'cor': 'warning'},
    'banco_dados': {'nome': 'Banco de Dados','cor': 'info'},
    'seguranca':   {'nome': 'Segurança',    'cor': 'dark'},
    'storage':     {'nome': 'Storage',      'cor': 'secondary'},
    'energia':     {'nome': 'Energia',      'cor': 'warning'},
    'outro':       {'nome': 'Outro',        'cor': 'light'},
}

SEVERIDADES_INCIDENTE = {
    'critico': {'nome': 'Crítico', 'cor': 'danger'},
    'alto':    {'nome': 'Alto',    'cor': 'warning'},
    'medio':   {'nome': 'Médio',   'cor': 'info'},
    'baixo':   {'nome': 'Baixo',   'cor': 'success'},
}

AMBIENTES_INCIDENTE = {
    'producao':      {'nome': 'Produção',      'cor': 'danger'},
    'homologacao':   {'nome': 'Homologação',   'cor': 'warning'},
    'desenvolvimento':{'nome': 'Desenvolvimento','cor': 'info'},
    'todos':         {'nome': 'Todos',          'cor': 'dark'},
}

CHECKLIST_INCIDENTE = [
    {'id': 1,  'item': 'Incidente documentado e registrado no sistema',      'categoria': 'Registro'},
    {'id': 2,  'item': 'Equipe de resposta acionada',                         'categoria': 'Acionamento'},
    {'id': 3,  'item': 'Usuários e áreas afetadas notificados',               'categoria': 'Comunicação'},
    {'id': 4,  'item': 'Gestores e supervisores informados',                  'categoria': 'Comunicação'},
    {'id': 5,  'item': 'Impacto avaliado e classificado (severidade)',         'categoria': 'Análise'},
    {'id': 6,  'item': 'Causa raiz identificada',                             'categoria': 'Análise'},
    {'id': 7,  'item': 'Ações de contenção aplicadas',                        'categoria': 'Contenção'},
    {'id': 8,  'item': 'Solução definitiva implementada e testada',           'categoria': 'Resolução'},
    {'id': 9,  'item': 'Monitoramento pós-resolução ativado',                 'categoria': 'Monitoramento'},
    {'id': 10, 'item': 'Relatório de incidente elaborado',                    'categoria': 'Documentação'},
    {'id': 11, 'item': 'Lições aprendidas documentadas',                      'categoria': 'Documentação'},
    {'id': 12, 'item': 'Ações preventivas registradas e atribuídas',          'categoria': 'Prevenção'},
]

# Versão atual do schema de usuários do sistema
VERSAO_USUARIOS = "2.0"

# Usuários padrão do sistema
USUARIOS_PADRAO = {
    'admin': {
        'senha': hashlib.sha256('admin123'.encode()).hexdigest(),
        'nome': 'Administrador',
        'perfil': 'admin',
        'versao': VERSAO_USUARIOS,
        'criado_em': '2026-01-05 00:00:00',
        'historico': [{'data': '05/01/2026 00:00', 'usuario': 'sistema', 'acao': 'Usuário padrão criado pelo sistema'}]
    },
    'suporte': {
        'senha': hashlib.sha256('suporte123'.encode()).hexdigest(),
        'nome': 'Suporte Técnico',
        'perfil': 'suporte',
        'versao': VERSAO_USUARIOS,
        'criado_em': '2026-01-05 00:00:00',
        'historico': [{'data': '05/01/2026 00:00', 'usuario': 'sistema', 'acao': 'Usuário padrão criado pelo sistema'}]
    }
}


def carregar_usuarios():
    """Carrega usuários do arquivo ou cria com padrão"""
    if os.path.exists(ARQUIVO_USUARIOS):
        with open(ARQUIVO_USUARIOS, 'r', encoding='utf-8') as f:
            usuarios = json.load(f)
        # Migrar registros sem versão ou sem historico
        atualizado = False
        for dados in usuarios.values():
            if 'versao' not in dados:
                dados['versao'] = VERSAO_USUARIOS
                dados.setdefault('criado_em', datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
                atualizado = True
            if 'historico' not in dados:
                dados['historico'] = []
                atualizado = True
        if atualizado:
            salvar_usuarios(usuarios)
        return usuarios
    else:
        salvar_usuarios(USUARIOS_PADRAO)
        return USUARIOS_PADRAO


def salvar_usuarios(usuarios):
    """Salva usuários no arquivo"""
    for dados in usuarios.values():
        dados.setdefault('versao', VERSAO_USUARIOS)
        dados.setdefault('criado_em', datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
        dados.setdefault('historico', [])
    with open(ARQUIVO_USUARIOS, 'w', encoding='utf-8') as f:
        json.dump(usuarios, f, ensure_ascii=False, indent=2)


def verificar_senha(usuario, senha):
    """Verifica se a senha está correta"""
    usuarios = carregar_usuarios()
    if usuario in usuarios:
        senha_hash = hashlib.sha256(senha.encode()).hexdigest()
        return usuarios[usuario]['senha'] == senha_hash
    return False


def login_required(f):
    """Decorator para exigir login nas rotas"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'usuario' not in session:
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function


def admin_required(f):
    """Decorator para exigir perfil admin"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'usuario' not in session:
            return redirect(url_for('login'))
        if session.get('perfil') != 'admin':
            return render_template('acesso_negado.html'), 403
        return f(*args, **kwargs)
    return decorated_function

# 4 Indicadores do sistema
INDICADORES = {
    'servidor': {
        'nome': 'Disponibilidade de Servidores',
        'icone': '🖥️',
        'cor': '#3498db',
        'tipo': 'disponibilidade',
        'meta': 99.5
    },
    'estabilidade_rede': {
        'nome': 'Estabilidade da Rede',
        'icone': '📶',
        'cor': '#27ae60',
        'tipo': 'disponibilidade',
        'meta': 99.0
    },
    'queda_rede': {
        'nome': 'Índice de Queda (Rede)',
        'icone': '🌐',
        'cor': '#e74c3c',
        'tipo': 'contagem',
        'meta': 0,
        'auto': True,  # Calculado automaticamente dos registros de instabilidade
        'descricao': 'Conta registros de instabilidade de rede'
    },
    'os_concluidas': {
        'nome': '% OS Concluídas',
        'icone': '📋',
        'cor': '#9b59b6',
        'tipo': 'percentual',
        'meta': 95.0
    }
}


# ==================== FUNÇÕES AUXILIARES ====================

def carregar_dados():
    if os.path.exists(ARQUIVO_DADOS):
        try:
            with open(ARQUIVO_DADOS, 'r', encoding='utf-8') as f:
                return json.load(f)
        except:
            pass
    return criar_estrutura_dados()


def criar_estrutura_dados():
    return {
        'registros': [],
        'os_dados': {'abertas': 0, 'concluidas': 0, 'historico': []},
        'configuracoes': {'horas_semana': 168, 'meta_disponibilidade': 99.5}
    }


def salvar_dados(dados):
    with open(ARQUIVO_DADOS, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def carregar_config_telegram():
    if os.path.exists(ARQUIVO_TELEGRAM):
        with open(ARQUIVO_TELEGRAM, 'r') as f:
            return json.load(f)
    return {'bot_token': '', 'chat_id': '', 'ativo': False}


def salvar_config_telegram(config):
    with open(ARQUIVO_TELEGRAM, 'w') as f:
        json.dump(config, f, indent=2)


# ==================== EMAIL ====================

def carregar_config_email():
    """Carrega configurações de email"""
    if os.path.exists(ARQUIVO_EMAIL):
        with open(ARQUIVO_EMAIL, 'r') as f:
            return json.load(f)
    return {
        'smtp_server': '',
        'smtp_port': 587,
        'smtp_user': '',
        'smtp_password': '',
        'smtp_ssl': False,
        'remetente': '',
        'destinatarios': '',
        'ativo': False,
        'envio_semanal': False,
        'dia_semana': 1,  # 0=Segunda, 6=Domingo
        'hora_envio': '08:00'
    }


def salvar_config_email(config):
    """Salva configurações de email"""
    with open(ARQUIVO_EMAIL, 'w') as f:
        json.dump(config, f, indent=2)


def enviar_email(assunto, corpo_html, anexo_pdf=None, nome_anexo=None):
    """Envia email com relatório"""
    config = carregar_config_email()
    
    print(f"[EMAIL] Iniciando envio...")
    print(f"[EMAIL] SMTP Server: {config.get('smtp_server')}")
    print(f"[EMAIL] SMTP Port: {config.get('smtp_port')}")
    print(f"[EMAIL] SMTP User: {config.get('smtp_user')}")
    print(f"[EMAIL] SSL: {config.get('smtp_ssl')}")
    print(f"[EMAIL] Ativo: {config.get('ativo')}")
    
    if not config.get('ativo'):
        print("[EMAIL] ERRO: Email não está ativo")
        return False, "Email não está ativo"
    
    if not config.get('smtp_server') or not config.get('smtp_user'):
        print("[EMAIL] ERRO: SMTP não configurado")
        return False, "SMTP não configurado"
    
    destinatarios = [e.strip() for e in config.get('destinatarios', '').split(',') if e.strip()]
    if not destinatarios:
        print("[EMAIL] ERRO: Nenhum destinatário")
        return False, "Nenhum destinatário configurado"
    
    print(f"[EMAIL] Destinatários: {destinatarios}")
    print(f"[EMAIL] Assunto: {assunto}")
    
    try:
        # Criar mensagem
        msg = MIMEMultipart()
        msg['From'] = config.get('remetente') or config.get('smtp_user')
        msg['To'] = ', '.join(destinatarios)
        msg['Subject'] = assunto
        
        # Corpo do email
        msg.attach(MIMEText(corpo_html, 'html'))
        
        # Anexo PDF
        if anexo_pdf and nome_anexo:
            print(f"[EMAIL] Anexando PDF: {nome_anexo} ({len(anexo_pdf)} bytes)")
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(anexo_pdf)
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename="{nome_anexo}"')
            msg.attach(part)
        
        # Conectar e enviar
        smtp_port = int(config.get('smtp_port', 587))
        
        print(f"[EMAIL] Conectando ao servidor...")
        
        if config.get('smtp_ssl'):
            print(f"[EMAIL] Usando SSL na porta {smtp_port}")
            server = smtplib.SMTP_SSL(config['smtp_server'], smtp_port)
        else:
            print(f"[EMAIL] Usando TLS na porta {smtp_port}")
            server = smtplib.SMTP(config['smtp_server'], smtp_port)
            server.starttls()
        
        print(f"[EMAIL] Fazendo login...")
        server.login(config['smtp_user'], config['smtp_password'])
        
        print(f"[EMAIL] Enviando mensagem...")
        server.send_message(msg)
        
        print(f"[EMAIL] Fechando conexão...")
        server.quit()
        
        print(f"[EMAIL] ✅ Email enviado com sucesso!")
        return True, "Email enviado com sucesso"
        
    except smtplib.SMTPAuthenticationError as e:
        print(f"[EMAIL] ❌ Erro de autenticação: {e}")
        return False, "Erro de autenticação SMTP - verifique usuário e senha"
    except smtplib.SMTPConnectError as e:
        print(f"[EMAIL] ❌ Erro de conexão: {e}")
        return False, "Não foi possível conectar ao servidor SMTP"
    except Exception as e:
        print(f"[EMAIL] ❌ Erro geral: {e}")
        import traceback
        traceback.print_exc()
        return False, f"Erro ao enviar email: {str(e)}"


# ==================== GMUD ====================

# ==================== FUNÇÕES INCIDENTE ====================

def carregar_incidentes():
    if os.path.exists(ARQUIVO_INCIDENTE):
        with open(ARQUIVO_INCIDENTE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {'incidentes': [], 'contador': 0}


def salvar_incidentes(dados):
    with open(ARQUIVO_INCIDENTE, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def gerar_numero_incidente():
    dados = carregar_incidentes()
    dados['contador'] = dados.get('contador', 0) + 1
    salvar_incidentes(dados)
    return f"INC-{datetime.now().strftime('%Y')}-{dados['contador']:04d}"


def obter_incidente_por_id(inc_id):
    dados = carregar_incidentes()
    for inc in dados.get('incidentes', []):
        if inc.get('id') == inc_id:
            return inc
    return None


def criar_incidente(dados_inc):
    dados = carregar_incidentes()
    novo = {
        'id': datetime.now().strftime('%Y%m%d%H%M%S%f')[:17],
        'numero': gerar_numero_incidente(),
        'titulo': dados_inc.get('titulo', ''),
        'categoria': dados_inc.get('categoria', 'outro'),
        'severidade': dados_inc.get('severidade', 'medio'),
        'ambiente': dados_inc.get('ambiente', 'producao'),
        'sistemas_afetados': dados_inc.get('sistemas_afetados', ''),
        'descricao': dados_inc.get('descricao', ''),
        'impacto_negocio': dados_inc.get('impacto_negocio', ''),
        'causa_raiz': dados_inc.get('causa_raiz', ''),
        'acoes_contencao': dados_inc.get('acoes_contencao', ''),
        'solucao_aplicada': dados_inc.get('solucao_aplicada', ''),
        'licoes_aprendidas': dados_inc.get('licoes_aprendidas', ''),
        'acoes_preventivas': dados_inc.get('acoes_preventivas', ''),
        'responsavel': dados_inc.get('responsavel', ''),
        'equipe': dados_inc.get('equipe', ''),
        'aprovador': '',
        'data_deteccao': dados_inc.get('data_deteccao', ''),
        'hora_deteccao': dados_inc.get('hora_deteccao', ''),
        'data_resolucao': dados_inc.get('data_resolucao', ''),
        'hora_resolucao': dados_inc.get('hora_resolucao', ''),
        'status': 'aberto',
        'checklist': [{'id': i['id'], 'item': i['item'], 'categoria': i['categoria'], 'marcado': False} for i in CHECKLIST_INCIDENTE],
        'historico': [{
            'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
            'usuario': dados_inc.get('usuario', 'Sistema'),
            'acao': 'Incidente registrado',
            'status': 'aberto'
        }],
        'observacoes': [],
        'data_criacao': datetime.now().strftime('%d/%m/%Y %H:%M'),
        'data_atualizacao': datetime.now().strftime('%d/%m/%Y %H:%M'),
        'data_fechamento': '',
    }
    dados['incidentes'].append(novo)
    salvar_incidentes(dados)
    return novo


def atualizar_incidente(inc_id, dados_inc, usuario='Sistema'):
    dados = carregar_incidentes()
    campos = ['titulo', 'categoria', 'severidade', 'ambiente', 'sistemas_afetados',
              'descricao', 'impacto_negocio', 'causa_raiz', 'acoes_contencao',
              'solucao_aplicada', 'licoes_aprendidas', 'acoes_preventivas',
              'responsavel', 'equipe', 'data_deteccao', 'hora_deteccao',
              'data_resolucao', 'hora_resolucao']
    for i, inc in enumerate(dados['incidentes']):
        if inc['id'] == inc_id:
            for campo in campos:
                if campo in dados_inc:
                    dados['incidentes'][i][campo] = dados_inc[campo]
            dados['incidentes'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            dados['incidentes'][i]['historico'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'acao': 'Incidente atualizado',
                'status': dados['incidentes'][i]['status']
            })
            salvar_incidentes(dados)
            return dados['incidentes'][i]
    return None


def alterar_status_incidente(inc_id, novo_status, usuario='Sistema', observacao=''):
    dados = carregar_incidentes()
    for i, inc in enumerate(dados['incidentes']):
        if inc['id'] == inc_id:
            status_anterior = inc['status']
            dados['incidentes'][i]['status'] = novo_status
            dados['incidentes'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            if novo_status in ['resolvido', 'fechado', 'cancelado']:
                dados['incidentes'][i]['data_fechamento'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            if novo_status == 'fechado':
                dados['incidentes'][i]['aprovador'] = usuario
            nome_ant = STATUS_INCIDENTE.get(status_anterior, {}).get('nome', status_anterior)
            nome_nov = STATUS_INCIDENTE.get(novo_status, {}).get('nome', novo_status)
            acao = f"Status alterado de '{nome_ant}' para '{nome_nov}'"
            if observacao:
                acao += f" - {observacao}"
            dados['incidentes'][i]['historico'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'acao': acao,
                'status': novo_status
            })
            salvar_incidentes(dados)
            return dados['incidentes'][i]
    return None


def atualizar_checklist_incidente(inc_id, checklist, usuario='Sistema'):
    dados = carregar_incidentes()
    for i, inc in enumerate(dados['incidentes']):
        if inc['id'] == inc_id:
            dados['incidentes'][i]['checklist'] = checklist
            dados['incidentes'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            marcados = sum(1 for x in checklist if x.get('marcado'))
            dados['incidentes'][i]['historico'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'acao': f'Checklist atualizado ({marcados}/{len(checklist)} itens)',
                'status': dados['incidentes'][i]['status']
            })
            salvar_incidentes(dados)
            return dados['incidentes'][i]
    return None


def adicionar_observacao_incidente(inc_id, texto, usuario='Sistema'):
    dados = carregar_incidentes()
    for i, inc in enumerate(dados['incidentes']):
        if inc['id'] == inc_id:
            dados['incidentes'][i]['observacoes'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'texto': texto
            })
            dados['incidentes'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            salvar_incidentes(dados)
            return dados['incidentes'][i]
    return None


def gerar_pdf_incidente(inc_id):
    from fpdf import FPDF

    inc = obter_incidente_por_id(inc_id)
    if not inc:
        return None

    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)

    # Cabeçalho
    pdf.set_font('Helvetica', 'B', 18)
    pdf.set_text_color(26, 84, 144)
    pdf.cell(0, 12, f"INCIDENTE DE TI - {inc['numero']}", ln=True, align='C')
    pdf.ln(2)

    status_info = STATUS_INCIDENTE.get(inc['status'], {})
    pdf.set_font('Helvetica', 'B', 12)
    pdf.set_text_color(80, 80, 80)
    pdf.cell(0, 8, f"Status: {status_info.get('nome', inc['status'])}", ln=True, align='C')
    pdf.ln(4)

    def secao(titulo):
        pdf.set_font('Helvetica', 'B', 13)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, titulo, ln=True)
        pdf.set_draw_color(26, 84, 144)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_text_color(0, 0, 0)

    def campo(label, valor):
        if valor:
            pdf.set_font('Helvetica', 'B', 10)
            pdf.cell(55, 7, f"{label}:", 0)
            pdf.set_font('Helvetica', '', 10)
            pdf.cell(0, 7, str(valor), ln=True)

    def bloco(label, valor):
        if valor:
            pdf.set_font('Helvetica', 'B', 10)
            pdf.cell(0, 7, f"{label}:", ln=True)
            pdf.set_font('Helvetica', '', 10)
            pdf.multi_cell(0, 6, str(valor))
            pdf.ln(2)

    # Informações gerais
    secao('INFORMACOES GERAIS')
    campo('Numero', inc['numero'])
    campo('Titulo', inc['titulo'])
    campo('Categoria', CATEGORIAS_INCIDENTE.get(inc['categoria'], {}).get('nome', inc['categoria']))
    campo('Severidade', SEVERIDADES_INCIDENTE.get(inc['severidade'], {}).get('nome', inc['severidade']))
    campo('Ambiente Afetado', AMBIENTES_INCIDENTE.get(inc['ambiente'], {}).get('nome', inc['ambiente']))
    campo('Responsavel', inc.get('responsavel', ''))
    campo('Equipe', inc.get('equipe', ''))
    campo('Data/Hora Deteccao', f"{inc.get('data_deteccao','')} {inc.get('hora_deteccao','')}".strip())
    campo('Data/Hora Resolucao', f"{inc.get('data_resolucao','')} {inc.get('hora_resolucao','')}".strip())
    pdf.ln(3)

    # Detalhamento
    secao('DETALHAMENTO DO INCIDENTE')
    bloco('Sistemas/Servicos Afetados', inc.get('sistemas_afetados', ''))
    bloco('Descricao do Incidente', inc.get('descricao', ''))
    bloco('Impacto ao Negocio', inc.get('impacto_negocio', ''))

    # Análise
    if any(inc.get(k) for k in ['causa_raiz', 'acoes_contencao', 'solucao_aplicada']):
        pdf.add_page()
        secao('ANALISE E RESOLUCAO')
        bloco('Causa Raiz', inc.get('causa_raiz', ''))
        bloco('Acoes de Contencao', inc.get('acoes_contencao', ''))
        bloco('Solucao Definitiva Aplicada', inc.get('solucao_aplicada', ''))

    # Lições
    if any(inc.get(k) for k in ['licoes_aprendidas', 'acoes_preventivas']):
        secao('LICOES APRENDIDAS E PREVENCAO')
        bloco('Licoes Aprendidas', inc.get('licoes_aprendidas', ''))
        bloco('Acoes Preventivas', inc.get('acoes_preventivas', ''))

    # Checklist
    pdf.add_page()
    secao('CHECKLIST DE ATENDIMENTO')
    pdf.set_font('Helvetica', '', 10)
    for item in inc.get('checklist', []):
        marcado = '[X]' if item.get('marcado') else '[ ]'
        pdf.cell(0, 7, f"{marcado} [{item.get('categoria','')}] {item['item']}", ln=True)

    # Histórico
    if inc.get('historico'):
        pdf.ln(5)
        secao('HISTORICO DO INCIDENTE')
        pdf.set_font('Helvetica', '', 9)
        for h in inc['historico']:
            pdf.cell(0, 6, f"{h['data']} - {h['usuario']}: {h['acao']}", ln=True)

    # Rodapé
    pdf.ln(8)
    pdf.set_font('Helvetica', 'I', 8)
    pdf.set_text_color(128, 128, 128)
    pdf.cell(0, 5, f"Documento gerado em {datetime.now().strftime('%d/%m/%Y as %H:%M')}", ln=True, align='C')
    pdf.cell(0, 5, 'Sistema de Indicadores de TI - Modulo de Incidentes', ln=True, align='C')

    return pdf.output()


# ==================== FIM FUNÇÕES INCIDENTE ====================


def carregar_gmuds():
    """Carrega dados das GMUDs"""
    if os.path.exists(ARQUIVO_GMUD):
        with open(ARQUIVO_GMUD, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {'gmuds': [], 'contador': 0}


def salvar_gmuds(dados):
    """Salva dados das GMUDs"""
    with open(ARQUIVO_GMUD, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)


def gerar_numero_gmud():
    """Gera número sequencial da GMUD"""
    dados = carregar_gmuds()
    dados['contador'] = dados.get('contador', 0) + 1
    salvar_gmuds(dados)
    return f"GMUD-{datetime.now().strftime('%Y')}-{dados['contador']:04d}"


def obter_gmud_por_id(gmud_id):
    """Obtém uma GMUD pelo ID"""
    dados = carregar_gmuds()
    for gmud in dados.get('gmuds', []):
        if gmud.get('id') == gmud_id:
            return gmud
    return None


def criar_gmud(dados_gmud):
    """Cria uma nova GMUD"""
    dados = carregar_gmuds()
    
    nova_gmud = {
        'id': datetime.now().strftime('%Y%m%d%H%M%S'),
        'numero': gerar_numero_gmud(),
        'titulo': dados_gmud.get('titulo', ''),
        'descricao': dados_gmud.get('descricao', ''),
        'justificativa': dados_gmud.get('justificativa', ''),
        'tipo': dados_gmud.get('tipo', 'normal'),
        'impacto': dados_gmud.get('impacto', 'medio'),
        'risco': dados_gmud.get('risco', 'medio'),
        'sistemas_afetados': dados_gmud.get('sistemas_afetados', ''),
        'plano_execucao': dados_gmud.get('plano_execucao', ''),
        'plano_rollback': dados_gmud.get('plano_rollback', ''),
        'plano_teste': dados_gmud.get('plano_teste', ''),
        'responsavel': dados_gmud.get('responsavel', ''),
        'executor': dados_gmud.get('executor', ''),
        'aprovador': '',
        'data_prevista': dados_gmud.get('data_prevista', ''),
        'hora_inicio': dados_gmud.get('hora_inicio', ''),
        'hora_fim': dados_gmud.get('hora_fim', ''),
        'duracao_estimada': dados_gmud.get('duracao_estimada', ''),
        'status': 'rascunho',
        'checklist': [{'id': item['id'], 'item': item['item'], 'categoria': item['categoria'], 'marcado': False} for item in CHECKLIST_PADRAO],
        'historico': [{
            'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
            'usuario': dados_gmud.get('usuario', 'Sistema'),
            'acao': 'GMUD criada',
            'status': 'rascunho'
        }],
        'observacoes': [],
        'data_criacao': datetime.now().strftime('%d/%m/%Y %H:%M'),
        'data_atualizacao': datetime.now().strftime('%d/%m/%Y %H:%M'),
        'data_conclusao': '',
        'resultado': ''
    }
    
    dados['gmuds'].append(nova_gmud)
    salvar_gmuds(dados)
    return nova_gmud


def atualizar_gmud(gmud_id, dados_gmud, usuario='Sistema'):
    """Atualiza uma GMUD existente"""
    dados = carregar_gmuds()
    
    for i, gmud in enumerate(dados['gmuds']):
        if gmud['id'] == gmud_id:
            # Atualizar campos
            campos_atualizaveis = ['titulo', 'descricao', 'justificativa', 'tipo', 'impacto', 
                                   'risco', 'sistemas_afetados', 'plano_execucao', 'plano_rollback',
                                   'plano_teste', 'responsavel', 'executor', 'data_prevista',
                                   'hora_inicio', 'hora_fim', 'duracao_estimada']
            
            for campo in campos_atualizaveis:
                if campo in dados_gmud:
                    dados['gmuds'][i][campo] = dados_gmud[campo]
            
            dados['gmuds'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            
            # Adicionar ao histórico
            dados['gmuds'][i]['historico'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'acao': 'GMUD atualizada',
                'status': dados['gmuds'][i]['status']
            })
            
            salvar_gmuds(dados)
            return dados['gmuds'][i]
    
    return None


def alterar_status_gmud(gmud_id, novo_status, usuario='Sistema', observacao=''):
    """Altera o status de uma GMUD"""
    dados = carregar_gmuds()
    
    for i, gmud in enumerate(dados['gmuds']):
        if gmud['id'] == gmud_id:
            status_anterior = gmud['status']
            dados['gmuds'][i]['status'] = novo_status
            dados['gmuds'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            
            # Se aprovada, registrar aprovador
            if novo_status == 'aprovada':
                dados['gmuds'][i]['aprovador'] = usuario
            
            # Se concluída, registrar data
            if novo_status in ['concluida', 'cancelada', 'rollback']:
                dados['gmuds'][i]['data_conclusao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            
            # Adicionar ao histórico
            acao = f"Status alterado de '{STATUS_GMUD.get(status_anterior, {}).get('nome', status_anterior)}' para '{STATUS_GMUD.get(novo_status, {}).get('nome', novo_status)}'"
            if observacao:
                acao += f" - {observacao}"
            
            dados['gmuds'][i]['historico'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'acao': acao,
                'status': novo_status
            })
            
            salvar_gmuds(dados)
            
            # Enviar notificação
            notificar_mudanca_status_gmud(dados['gmuds'][i], status_anterior, novo_status)
            
            return dados['gmuds'][i]
    
    return None


def atualizar_checklist_gmud(gmud_id, checklist_atualizado, usuario='Sistema'):
    """Atualiza o checklist de uma GMUD"""
    dados = carregar_gmuds()
    
    for i, gmud in enumerate(dados['gmuds']):
        if gmud['id'] == gmud_id:
            dados['gmuds'][i]['checklist'] = checklist_atualizado
            dados['gmuds'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            
            # Contar itens marcados
            marcados = sum(1 for item in checklist_atualizado if item.get('marcado'))
            total = len(checklist_atualizado)
            
            dados['gmuds'][i]['historico'].append({
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'acao': f'Checklist atualizado ({marcados}/{total} itens)',
                'status': dados['gmuds'][i]['status']
            })
            
            salvar_gmuds(dados)
            return dados['gmuds'][i]
    
    return None


def adicionar_observacao_gmud(gmud_id, texto, usuario='Sistema'):
    """Adiciona uma observação à GMUD"""
    dados = carregar_gmuds()
    
    for i, gmud in enumerate(dados['gmuds']):
        if gmud['id'] == gmud_id:
            observacao = {
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': usuario,
                'texto': texto
            }
            dados['gmuds'][i]['observacoes'].append(observacao)
            dados['gmuds'][i]['data_atualizacao'] = datetime.now().strftime('%d/%m/%Y %H:%M')
            
            salvar_gmuds(dados)
            return dados['gmuds'][i]
    
    return None


def notificar_mudanca_status_gmud(gmud, status_anterior, novo_status):
    """Envia notificação de mudança de status via Telegram"""
    config = carregar_config_telegram()
    if not config.get('ativo'):
        return
    
    icone = STATUS_GMUD.get(novo_status, {}).get('icone', '📋')
    status_nome = STATUS_GMUD.get(novo_status, {}).get('nome', novo_status)
    
    msg = f"{icone} <b>GMUD {gmud['numero']}</b>\n\n"
    msg += f"<b>Status:</b> {status_nome}\n"
    msg += f"<b>Título:</b> {gmud['titulo']}\n"
    msg += f"<b>Responsável:</b> {gmud['responsavel']}\n"
    
    if gmud.get('data_prevista'):
        msg += f"<b>Data Prevista:</b> {gmud['data_prevista']}\n"
    
    if novo_status == 'aprovada':
        msg += f"\n✅ Aprovada por: {gmud.get('aprovador', 'N/A')}"
    elif novo_status == 'em_execucao':
        msg += f"\n🔄 Execução iniciada"
    elif novo_status == 'concluida':
        msg += f"\n✔️ Mudança concluída com sucesso"
    elif novo_status == 'rollback':
        msg += f"\n↩️ Rollback executado"
    
    enviar_telegram(msg)


def gerar_pdf_gmud(gmud_id):
    """Gera PDF de uma GMUD"""
    from fpdf import FPDF
    
    gmud = obter_gmud_por_id(gmud_id)
    if not gmud:
        return None
    
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    
    # Cabeçalho
    pdf.set_font('Helvetica', 'B', 18)
    pdf.set_text_color(26, 84, 144)
    pdf.cell(0, 12, f"GMUD - {gmud['numero']}", ln=True, align='C')
    pdf.ln(3)
    
    # Status
    status_info = STATUS_GMUD.get(gmud['status'], {})
    pdf.set_font('Helvetica', 'B', 12)
    pdf.cell(0, 8, f"Status: {status_info.get('nome', gmud['status'])}", ln=True, align='C')
    pdf.ln(5)
    
    # Informações Gerais
    pdf.set_font('Helvetica', 'B', 14)
    pdf.set_text_color(26, 84, 144)
    pdf.cell(0, 10, 'INFORMACOES GERAIS', ln=True)
    pdf.set_draw_color(26, 84, 144)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(3)
    
    pdf.set_font('Helvetica', '', 10)
    pdf.set_text_color(0, 0, 0)
    
    campos = [
        ('Titulo', gmud['titulo']),
        ('Tipo', TIPOS_MUDANCA.get(gmud['tipo'], {}).get('nome', gmud['tipo'])),
        ('Impacto', NIVEIS_IMPACTO.get(gmud['impacto'], {}).get('nome', gmud['impacto'])),
        ('Risco', NIVEIS_RISCO.get(gmud['risco'], {}).get('nome', gmud['risco'])),
        ('Responsavel', gmud['responsavel']),
        ('Executor', gmud.get('executor', '')),
        ('Aprovador', gmud.get('aprovador', '')),
        ('Data Prevista', gmud.get('data_prevista', '')),
        ('Horario', f"{gmud.get('hora_inicio', '')} - {gmud.get('hora_fim', '')}"),
        ('Duracao Estimada', gmud.get('duracao_estimada', '')),
    ]
    
    for label, valor in campos:
        if valor:
            pdf.set_font('Helvetica', 'B', 10)
            pdf.cell(45, 7, f"{label}:", 0)
            pdf.set_font('Helvetica', '', 10)
            pdf.cell(0, 7, str(valor), ln=True)
    
    pdf.ln(5)
    
    # Descrição
    if gmud.get('descricao'):
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, 'DESCRICAO', ln=True)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 6, gmud['descricao'])
        pdf.ln(3)
    
    # Justificativa
    if gmud.get('justificativa'):
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, 'JUSTIFICATIVA', ln=True)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 6, gmud['justificativa'])
        pdf.ln(3)
    
    # Sistemas Afetados
    if gmud.get('sistemas_afetados'):
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, 'SISTEMAS AFETADOS', ln=True)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 6, gmud['sistemas_afetados'])
        pdf.ln(3)
    
    # Plano de Execução
    if gmud.get('plano_execucao'):
        pdf.add_page()
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, 'PLANO DE EXECUCAO', ln=True)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 6, gmud['plano_execucao'])
        pdf.ln(3)
    
    # Plano de Rollback
    if gmud.get('plano_rollback'):
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, 'PLANO DE ROLLBACK', ln=True)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 6, gmud['plano_rollback'])
        pdf.ln(3)
    
    # Plano de Teste
    if gmud.get('plano_teste'):
        pdf.set_font('Helvetica', 'B', 14)
        pdf.set_text_color(26, 84, 144)
        pdf.cell(0, 10, 'PLANO DE TESTE', ln=True)
        pdf.line(10, pdf.get_y(), 200, pdf.get_y())
        pdf.ln(3)
        pdf.set_font('Helvetica', '', 10)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 6, gmud['plano_teste'])
        pdf.ln(3)
    
    # Checklist
    pdf.add_page()
    pdf.set_font('Helvetica', 'B', 14)
    pdf.set_text_color(26, 84, 144)
    pdf.cell(0, 10, 'CHECKLIST', ln=True)
    pdf.line(10, pdf.get_y(), 200, pdf.get_y())
    pdf.ln(3)
    
    pdf.set_font('Helvetica', '', 10)
    pdf.set_text_color(0, 0, 0)
    
    for item in gmud.get('checklist', []):
        marcado = '[X]' if item.get('marcado') else '[ ]'
        pdf.cell(0, 7, f"{marcado} {item['item']}", ln=True)
    
    # Rodapé
    pdf.ln(10)
    pdf.set_font('Helvetica', 'I', 8)
    pdf.set_text_color(128, 128, 128)
    pdf.cell(0, 5, f"Documento gerado em {datetime.now().strftime('%d/%m/%Y as %H:%M')}", ln=True, align='C')
    pdf.cell(0, 5, 'Sistema de Indicadores de TI - Modulo GMUD', ln=True, align='C')
    
    return pdf.output()
    """Envia email com relatório"""
    config = carregar_config_email()
    
    if not config.get('ativo'):
        return False, "Email não está ativo"
    
    if not config.get('smtp_server') or not config.get('smtp_user'):
        return False, "SMTP não configurado"
    
    destinatarios = [e.strip() for e in config.get('destinatarios', '').split(',') if e.strip()]
    if not destinatarios:
        return False, "Nenhum destinatário configurado"
    
    try:
        # Criar mensagem
        msg = MIMEMultipart()
        msg['From'] = config.get('remetente') or config.get('smtp_user')
        msg['To'] = ', '.join(destinatarios)
        msg['Subject'] = assunto
        
        # Corpo do email
        msg.attach(MIMEText(corpo_html, 'html'))
        
        # Anexo PDF
        if anexo_pdf and nome_anexo:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(anexo_pdf)
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename="{nome_anexo}"')
            msg.attach(part)
        
        # Conectar e enviar
        smtp_port = int(config.get('smtp_port', 587))
        
        if config.get('smtp_ssl'):
            server = smtplib.SMTP_SSL(config['smtp_server'], smtp_port)
        else:
            server = smtplib.SMTP(config['smtp_server'], smtp_port)
            server.starttls()
        
        server.login(config['smtp_user'], config['smtp_password'])
        server.send_message(msg)
        server.quit()
        
        return True, "Email enviado com sucesso"
        
    except smtplib.SMTPAuthenticationError:
        return False, "Erro de autenticação SMTP - verifique usuário e senha"
    except smtplib.SMTPConnectError:
        return False, "Não foi possível conectar ao servidor SMTP"
    except Exception as e:
        return False, f"Erro ao enviar email: {str(e)}"


def gerar_relatorio_html():
    """Gera relatório em HTML para email"""
    dados = carregar_dados()
    registros = dados.get('registros', [])
    os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
    config = dados.get('configuracoes', {})
    
    hoje = datetime.now()
    inicio_semana = hoje - timedelta(days=7)
    
    # Filtrar registros da semana
    registros_semana = []
    for reg in registros:
        try:
            data_reg = datetime.strptime(reg['data_key'], "%Y-%m-%d")
            if inicio_semana <= data_reg <= hoje:
                registros_semana.append(reg)
        except:
            pass
    
    horas_totais = config.get('horas_semana', 168)
    minutos_totais = horas_totais * 60
    
    # Calcular indicadores
    regs_srv = [r for r in registros_semana if r.get('indicador') == 'servidor']
    min_srv = sum(r.get('duracao_minutos', 0) for r in regs_srv)
    disp_srv = ((minutos_totais - min_srv) / minutos_totais * 100) if minutos_totais > 0 else 100
    
    regs_rede = [r for r in registros_semana if r.get('indicador') == 'estabilidade_rede']
    min_rede = sum(r.get('duracao_minutos', 0) for r in regs_rede)
    disp_rede = ((minutos_totais - min_rede) / minutos_totais * 100) if minutos_totais > 0 else 100
    
    quedas = len([r for r in registros_semana if r.get('indicador') == 'estabilidade_rede'])
    
    total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
    perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
    
    def get_cor(valor, tipo):
        if tipo == 'disp':
            return "#27ae60" if valor >= 99.0 else "#f39c12" if valor >= 95.0 else "#e74c3c"
        elif tipo == 'quedas':
            return "#27ae60" if valor == 0 else "#f39c12" if valor <= 3 else "#e74c3c"
        else:
            return "#27ae60" if valor >= 95.0 else "#f39c12" if valor >= 90.0 else "#e74c3c"
    
    html = f"""
    <html>
    <head>
        <style>
            body {{ font-family: Arial, sans-serif; margin: 20px; }}
            .header {{ background: #1a5490; color: white; padding: 20px; text-align: center; }}
            .indicador {{ margin: 10px 0; padding: 15px; border-radius: 8px; background: #f5f5f5; }}
            .valor {{ font-size: 24px; font-weight: bold; }}
            .label {{ color: #666; }}
            table {{ width: 100%; border-collapse: collapse; margin-top: 20px; }}
            th {{ background: #1a5490; color: white; padding: 10px; }}
            td {{ padding: 10px; border-bottom: 1px solid #ddd; }}
            .footer {{ margin-top: 30px; color: #999; font-size: 12px; text-align: center; }}
        </style>
    </head>
    <body>
        <div class="header">
            <h1>📊 Relatório Semanal de Indicadores TI</h1>
            <p>Período: {inicio_semana.strftime('%d/%m/%Y')} a {hoje.strftime('%d/%m/%Y')}</p>
        </div>
        
        <h2>Indicadores</h2>
        
        <table>
            <tr>
                <th>Indicador</th>
                <th>Valor</th>
                <th>Meta</th>
                <th>Status</th>
            </tr>
            <tr>
                <td>🖥️ Disponibilidade de Servidores</td>
                <td><strong>{disp_srv:.2f}%</strong></td>
                <td>99.5%</td>
                <td style="color: {get_cor(disp_srv, 'disp')}">{'✅ OK' if disp_srv >= 99.5 else '⚠️ Atenção' if disp_srv >= 95 else '❌ Crítico'}</td>
            </tr>
            <tr>
                <td>📶 Estabilidade da Rede</td>
                <td><strong>{disp_rede:.2f}%</strong></td>
                <td>99.0%</td>
                <td style="color: {get_cor(disp_rede, 'disp')}">{'✅ OK' if disp_rede >= 99.0 else '⚠️ Atenção' if disp_rede >= 95 else '❌ Crítico'}</td>
            </tr>
            <tr>
                <td>🌐 Índice de Queda (Rede)</td>
                <td><strong>{quedas}</strong></td>
                <td>0</td>
                <td style="color: {get_cor(quedas, 'quedas')}">{'✅ OK' if quedas == 0 else '⚠️ Atenção' if quedas <= 3 else '❌ Crítico'}</td>
            </tr>
            <tr>
                <td>📋 % OS Concluídas</td>
                <td><strong>{perc_os:.1f}%</strong></td>
                <td>95.0%</td>
                <td style="color: {get_cor(perc_os, 'os')}">{'✅ OK' if perc_os >= 95 else '⚠️ Atenção' if perc_os >= 90 else '❌ Crítico'}</td>
            </tr>
        </table>
        
        <h2>Resumo</h2>
        <ul>
            <li>Total de registros no período: <strong>{len(registros_semana)}</strong></li>
            <li>OS Abertas: <strong>{os_dados.get('abertas', 0)}</strong></li>
            <li>OS Concluídas: <strong>{os_dados.get('concluidas', 0)}</strong></li>
        </ul>
        
        <div class="footer">
            <p>Sistema de Indicadores de TI v2.0 - Relatório gerado automaticamente em {hoje.strftime('%d/%m/%Y às %H:%M')}</p>
        </div>
    </body>
    </html>
    """
    
    return html


def gerar_pdf_para_email():
    """Gera PDF do relatório para anexar ao email usando FPDF2"""
    from fpdf import FPDF
    
    dados = carregar_dados()
    registros = dados.get('registros', [])
    os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
    config = dados.get('configuracoes', {})
    
    hoje = datetime.now()
    inicio_semana = hoje - timedelta(days=7)
    
    registros_semana = filtrar_periodo(registros, inicio_semana, hoje)
    
    horas_totais = config.get('horas_semana', 168)
    minutos_totais = horas_totais * 60
    
    # Calcular indicadores
    disp_srv = calcular_disponibilidade(registros_semana, 'servidor', minutos_totais)
    disp_rede = calcular_disponibilidade(registros_semana, 'estabilidade_rede', minutos_totais)
    quedas = len([r for r in registros_semana if r.get('indicador') == 'estabilidade_rede'])
    total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
    perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
    
    # Criar PDF
    pdf = FPDF()
    pdf.add_page()
    pdf.set_auto_page_break(auto=True, margin=15)
    
    # Título
    pdf.set_font('Helvetica', 'B', 20)
    pdf.set_text_color(26, 84, 144)
    pdf.cell(0, 15, 'RELATORIO SEMANAL DE INDICADORES TI', ln=True, align='C')
    pdf.ln(5)
    
    # Período
    pdf.set_font('Helvetica', '', 11)
    pdf.set_text_color(0, 0, 0)
    pdf.cell(0, 8, f"Periodo: {inicio_semana.strftime('%d/%m/%Y')} a {hoje.strftime('%d/%m/%Y')}", ln=True, align='C')
    pdf.cell(0, 8, f"Gerado em: {hoje.strftime('%d/%m/%Y as %H:%M')}", ln=True, align='C')
    pdf.ln(10)
    
    # Tabela de indicadores
    pdf.set_font('Helvetica', 'B', 11)
    pdf.set_fill_color(26, 84, 144)
    pdf.set_text_color(255, 255, 255)
    
    col_widths = [70, 35, 30, 45]
    headers = ['Indicador', 'Valor', 'Meta', 'Status']
    
    for i, header in enumerate(headers):
        pdf.cell(col_widths[i], 10, header, border=1, fill=True, align='C')
    pdf.ln()
    
    # Dados
    pdf.set_font('Helvetica', '', 10)
    pdf.set_text_color(0, 0, 0)
    
    indicadores = [
        ('Disponibilidade Servidores', f'{disp_srv:.2f}%', '99.5%', get_status(disp_srv, 'disponibilidade', 99.5)['texto']),
        ('Estabilidade da Rede', f'{disp_rede:.2f}%', '99.0%', get_status(disp_rede, 'disponibilidade', 99.0)['texto']),
        ('Indice de Queda (Rede)', str(quedas), '0', get_status(quedas, 'contagem')['texto']),
        ('% OS Concluidas', f'{perc_os:.1f}%', '95.0%', get_status(perc_os, 'percentual', 95.0)['texto'])
    ]
    
    for row in indicadores:
        for i, cell in enumerate(row):
            pdf.cell(col_widths[i], 10, cell, border=1, align='C')
        pdf.ln()
    
    pdf.ln(10)
    
    # Resumo
    pdf.set_font('Helvetica', 'B', 12)
    pdf.cell(0, 10, 'Resumo', ln=True)
    pdf.set_font('Helvetica', '', 11)
    pdf.cell(0, 8, f"Total de registros no periodo: {len(registros_semana)}", ln=True)
    pdf.cell(0, 8, f"OS Abertas: {os_dados.get('abertas', 0)}", ln=True)
    pdf.cell(0, 8, f"OS Concluidas: {os_dados.get('concluidas', 0)}", ln=True)
    
    # Rodapé
    pdf.ln(20)
    pdf.set_font('Helvetica', 'I', 9)
    pdf.set_text_color(128, 128, 128)
    pdf.cell(0, 10, 'Sistema de Indicadores de TI v2.0 - Relatorio gerado automaticamente', ln=True, align='C')
    
    # Retornar bytes
    return pdf.output()


def envio_email_semanal():
    """Envia relatório semanal por email"""
    config = carregar_config_email()
    
    if not config.get('ativo') or not config.get('envio_semanal'):
        return
    
    try:
        assunto = f"📊 Relatório Semanal TI - {datetime.now().strftime('%d/%m/%Y')}"
        corpo_html = gerar_relatorio_html()
        pdf_bytes = gerar_pdf_para_email()
        nome_pdf = f"Relatorio_TI_{datetime.now().strftime('%Y%m%d')}.pdf"
        
        ok, msg = enviar_email(assunto, corpo_html, pdf_bytes, nome_pdf)
        
        if ok:
            print(f"[EMAIL] Relatório semanal enviado em {datetime.now()}")
        else:
            print(f"[EMAIL] Erro ao enviar: {msg}")
            
    except Exception as e:
        print(f"[EMAIL] Erro: {e}")
    """Envia mensagem via Telegram"""
    config = carregar_config_telegram()
    if not config.get('bot_token'):
        return False, "Bot token não configurado"
    
    target_chat = chat_id or config.get('chat_id')
    if not target_chat:
        return False, "Chat ID não configurado"
    
    try:
        url = f"https://api.telegram.org/bot{config['bot_token']}/sendMessage"
        payload = {
            'chat_id': target_chat,
            'text': mensagem,
            'parse_mode': 'HTML'
        }
        response = requests.post(url, json=payload, timeout=10)
        data = response.json()
        
        if data.get('ok'):
            return True, "Mensagem enviada"
        else:
            erro = data.get('description', 'Erro desconhecido')
            return False, f"Erro: {erro}"
    except Exception as e:
        return False, str(e)


def obter_atualizacoes_telegram(offset=None):
    """Obtém mensagens do Telegram"""
    config = carregar_config_telegram()
    if not config.get('bot_token'):
        return []
    
    try:
        url = f"https://api.telegram.org/bot{config['bot_token']}/getUpdates"
        params = {'timeout': 30, 'allowed_updates': ['message']}
        if offset:
            params['offset'] = offset
        
        response = requests.get(url, params=params, timeout=35)
        data = response.json()
        
        if data.get('ok'):
            return data.get('result', [])
        return []
    except:
        return []


def gerar_resumo_indicadores():
    """Gera resumo dos indicadores para envio"""
    dados = carregar_dados()
    registros = dados.get('registros', [])
    os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
    config = dados.get('configuracoes', {})
    
    hoje = datetime.now()
    inicio_semana = hoje - timedelta(days=7)
    
    registros_semana = []
    for reg in registros:
        try:
            data_reg = datetime.strptime(reg['data_key'], "%Y-%m-%d")
            if inicio_semana <= data_reg <= hoje:
                registros_semana.append(reg)
        except:
            pass
    
    horas_totais = config.get('horas_semana', 168)
    minutos_totais = horas_totais * 60
    
    regs_srv = [r for r in registros_semana if r.get('indicador') == 'servidor']
    min_srv = sum(r.get('duracao_minutos', 0) for r in regs_srv)
    disp_srv = ((minutos_totais - min_srv) / minutos_totais * 100) if minutos_totais > 0 else 100
    
    regs_rede = [r for r in registros_semana if r.get('indicador') == 'estabilidade_rede']
    min_rede = sum(r.get('duracao_minutos', 0) for r in regs_rede)
    disp_rede = ((minutos_totais - min_rede) / minutos_totais * 100) if minutos_totais > 0 else 100
    
    quedas = len([r for r in registros_semana if r.get('indicador') == 'estabilidade_rede'])
    
    total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
    perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
    
    def get_emoji(valor, tipo):
        if tipo == 'disp':
            return "✅" if valor >= 99.0 else "⚠️" if valor >= 95.0 else "❌"
        elif tipo == 'quedas':
            return "✅" if valor == 0 else "⚠️" if valor <= 3 else "❌"
        else:
            return "✅" if valor >= 95.0 else "⚠️" if valor >= 90.0 else "❌"
    
    msg = f"📊 <b>INDICADORES DE TI</b>\n"
    msg += f"📅 {hoje.strftime('%d/%m/%Y %H:%M')}\n\n"
    msg += f"{get_emoji(disp_srv, 'disp')} <b>Servidores:</b> {disp_srv:.2f}%\n"
    msg += f"{get_emoji(disp_rede, 'disp')} <b>Estabilidade Rede:</b> {disp_rede:.2f}%\n"
    msg += f"{get_emoji(quedas, 'quedas')} <b>Quedas de Rede:</b> {quedas}\n"
    msg += f"{get_emoji(perc_os, 'os')} <b>OS Concluídas:</b> {perc_os:.1f}%\n"
    msg += f"\n<i>Período: últimos 7 dias</i>"
    
    return msg


def notificacao_manha():
    """Envia notificação matinal"""
    config = carregar_config_telegram()
    if not config.get('ativo') or not config.get('notif_manha'):
        return
    msg = "🌅 <b>BOM DIA!</b>\n\n" + gerar_resumo_indicadores()
    enviar_telegram(msg)


def notificacao_tarde():
    """Envia notificação do fim do dia"""
    config = carregar_config_telegram()
    if not config.get('ativo') or not config.get('notif_tarde'):
        return
    msg = "🌆 <b>RESUMO DO DIA</b>\n\n" + gerar_resumo_indicadores()
    enviar_telegram(msg)


def processar_comando_telegram(mensagem, chat_id):
    """Processa comandos recebidos via Telegram"""
    texto = mensagem.lower().strip()
    
    if texto in ['/start', '/ajuda', '/help']:
        resp = "🤖 <b>Bot de Indicadores TI</b>\n\n"
        resp += "<b>Comandos:</b>\n\n"
        resp += "/status - Ver indicadores\n"
        resp += "/servidor [min] [desc] - Indisponibilidade servidor\n"
        resp += "/rede [min] [desc] - Instabilidade rede\n"
        resp += "/os [abertas] [concluidas] - Atualizar OS\n"
        resp += "/ajuda - Ver comandos\n"
        resp += "\n<b>Exemplo:</b>\n<code>/servidor 30 Reinício do AD</code>"
        resp += "\n\n<i>💡 Índice de Queda = qtd de registros de instabilidade</i>"
        return resp
    
    elif texto == '/status':
        return gerar_resumo_indicadores()
    
    elif texto.startswith('/servidor'):
        try:
            partes = mensagem.split(' ', 2)
            minutos = int(partes[1]) if len(partes) > 1 else 60
            desc = partes[2] if len(partes) > 2 else "Via Telegram"
            return registrar_via_telegram('servidor', minutos, desc)
        except:
            return "❌ Uso: /servidor [minutos] [descrição]"
    
    elif texto.startswith('/rede'):
        try:
            partes = mensagem.split(' ', 2)
            minutos = int(partes[1]) if len(partes) > 1 else 60
            desc = partes[2] if len(partes) > 2 else "Via Telegram"
            return registrar_via_telegram('estabilidade_rede', minutos, desc)
        except:
            return "❌ Uso: /rede [minutos] [descrição]"
    
    elif texto.startswith('/os'):
        try:
            partes = mensagem.split()
            if len(partes) >= 3:
                abertas = int(partes[1])
                concluidas = int(partes[2])
                
                dados = carregar_dados()
                if 'os_dados' not in dados:
                    dados['os_dados'] = {'abertas': 0, 'concluidas': 0, 'historico': []}
                
                dados['os_dados']['abertas'] = abertas
                dados['os_dados']['concluidas'] = concluidas
                dados['os_dados']['historico'].append({
                    'data': datetime.now().strftime("%d/%m/%Y %H:%M"),
                    'abertas': abertas,
                    'concluidas': concluidas
                })
                salvar_dados(dados)
                
                total = abertas + concluidas
                perc = (concluidas / total * 100) if total > 0 else 100
                return f"✅ <b>OS Atualizado!</b>\n\n📋 Abertas: {abertas}\n✅ Concluídas: {concluidas}\n📊 Percentual: {perc:.1f}%"
            else:
                return "❌ Uso: /os [abertas] [concluidas]"
        except:
            return "❌ Uso: /os [abertas] [concluidas]"
    
    return "❓ Comando não reconhecido. Digite /ajuda"


def registrar_via_telegram(indicador, minutos, descricao):
    """Registra incidente via Telegram"""
    dados = carregar_dados()
    agora = datetime.now()
    
    if minutos > 0:
        inicio = agora - timedelta(minutes=minutos)
        hora_inicio = inicio.strftime("%H:%M")
        hora_fim = agora.strftime("%H:%M")
    else:
        hora_inicio = agora.strftime("%H:%M")
        hora_fim = agora.strftime("%H:%M")
        minutos = 1
    
    ind_info = INDICADORES.get(indicador, {})
    
    registro = {
        'id': agora.strftime("%Y%m%d%H%M%S"),
        'indicador': indicador,
        'indicador_nome': ind_info.get('nome', indicador),
        'data': agora.strftime("%d/%m/%Y"),
        'data_key': agora.strftime("%Y-%m-%d"),
        'hora_inicio': hora_inicio,
        'hora_fim': hora_fim,
        'duracao_minutos': minutos,
        'descricao': descricao,
        'responsavel': 'Telegram',
        'timestamp': agora.strftime("%Y-%m-%d %H:%M:%S")
    }
    
    dados['registros'].append(registro)
    salvar_dados(dados)
    
    icone = ind_info.get('icone', '📌')
    return f"✅ <b>Registrado!</b>\n\n{icone} {ind_info.get('nome', indicador)}\n⏱️ {minutos} min\n📝 {descricao}"


def iniciar_bot_telegram():
    """Inicia bot Telegram em background"""
    def bot_loop():
        ultimo_update_id = None
        while True:
            try:
                config = carregar_config_telegram()
                if not config.get('ativo') or not config.get('bot_token'):
                    time.sleep(30)
                    continue
                
                updates = obter_atualizacoes_telegram(ultimo_update_id)
                
                for update in updates:
                    ultimo_update_id = update['update_id'] + 1
                    
                    if 'message' in update and 'text' in update['message']:
                        chat_id = update['message']['chat']['id']
                        texto = update['message']['text']
                        
                        chat_autorizado = config.get('chat_id', '')
                        if not chat_autorizado or str(chat_id) == str(chat_autorizado):
                            resposta = processar_comando_telegram(texto, chat_id)
                            enviar_telegram(resposta, chat_id)
                
                time.sleep(2)
            except Exception as e:
                print(f"Erro bot Telegram: {e}")
                time.sleep(10)
    
    thread = threading.Thread(target=bot_loop, daemon=True)
    thread.start()


scheduler = None

def iniciar_agendador():
    """Inicia agendador de tarefas"""
    global scheduler
    if scheduler is not None:
        return
    
    scheduler = BackgroundScheduler()
    
    # Telegram
    config_telegram = carregar_config_telegram()
    hora_manha = config_telegram.get('hora_manha', '08:00')
    hora_tarde = config_telegram.get('hora_tarde', '18:00')
    
    h_m, m_m = hora_manha.split(':')
    h_t, m_t = hora_tarde.split(':')
    
    scheduler.add_job(notificacao_manha, CronTrigger(hour=int(h_m), minute=int(m_m)), id='notif_manha', replace_existing=True)
    scheduler.add_job(notificacao_tarde, CronTrigger(hour=int(h_t), minute=int(m_t)), id='notif_tarde', replace_existing=True)
    
    # Email semanal
    config_email = carregar_config_email()
    dia_semana = config_email.get('dia_semana', 1)  # 0=Segunda
    hora_email = config_email.get('hora_envio', '08:00')
    h_e, m_e = hora_email.split(':')
    
    scheduler.add_job(
        envio_email_semanal, 
        CronTrigger(day_of_week=dia_semana, hour=int(h_e), minute=int(m_e)), 
        id='email_semanal', 
        replace_existing=True
    )
    
    scheduler.start()


def atualizar_agendador():
    """Atualiza horários do agendador"""
    global scheduler
    if scheduler is None:
        iniciar_agendador()
        return
    
    # Telegram
    config_telegram = carregar_config_telegram()
    hora_manha = config_telegram.get('hora_manha', '08:00')
    hora_tarde = config_telegram.get('hora_tarde', '18:00')
    
    h_m, m_m = hora_manha.split(':')
    h_t, m_t = hora_tarde.split(':')
    
    try:
        scheduler.reschedule_job('notif_manha', trigger=CronTrigger(hour=int(h_m), minute=int(m_m)))
        scheduler.reschedule_job('notif_tarde', trigger=CronTrigger(hour=int(h_t), minute=int(m_t)))
    except:
        pass


def atualizar_agendador_email():
    """Atualiza agendamento de email"""
    global scheduler
    if scheduler is None:
        iniciar_agendador()
        return
    
    config_email = carregar_config_email()
    dia_semana = config_email.get('dia_semana', 1)
    hora_email = config_email.get('hora_envio', '08:00')
    h_e, m_e = hora_email.split(':')
    
    try:
        scheduler.reschedule_job(
            'email_semanal', 
            trigger=CronTrigger(day_of_week=dia_semana, hour=int(h_e), minute=int(m_e))
        )
    except:
        pass


def filtrar_periodo(registros, data_inicio, data_fim):
    filtrados = []
    for reg in registros:
        try:
            chave = reg.get('data_key')
            if chave:
                data_reg = datetime.strptime(chave, "%Y-%m-%d")
            else:
                # fallback para registros sem data_key (formato legado)
                data_reg = datetime.strptime(reg['data'], "%d/%m/%Y")
            if data_inicio <= data_reg <= data_fim:
                filtrados.append(reg)
        except:
            pass
    return filtrados


def get_status(valor, tipo_indicador, meta=99.5):
    if tipo_indicador == 'disponibilidade':
        if valor >= 99.9:
            return {"texto": "Excelente", "classe": "success", "icone": "✅"}
        elif valor >= meta:
            return {"texto": "Dentro da Meta", "classe": "success", "icone": "✅"}
        elif valor >= meta - 1:
            return {"texto": "Atenção", "classe": "warning", "icone": "⚠️"}
        else:
            return {"texto": "Crítico", "classe": "danger", "icone": "❌"}
    elif tipo_indicador == 'contagem':
        if valor == 0:
            return {"texto": "Excelente", "classe": "success", "icone": "✅"}
        elif valor <= 2:
            return {"texto": "Bom", "classe": "success", "icone": "✅"}
        elif valor <= 5:
            return {"texto": "Atenção", "classe": "warning", "icone": "⚠️"}
        else:
            return {"texto": "Crítico", "classe": "danger", "icone": "❌"}
    elif tipo_indicador == 'percentual':
        if valor >= meta:
            return {"texto": "Dentro da Meta", "classe": "success", "icone": "✅"}
        elif valor >= meta - 5:
            return {"texto": "Atenção", "classe": "warning", "icone": "⚠️"}
        else:
            return {"texto": "Crítico", "classe": "danger", "icone": "❌"}
    return {"texto": "N/A", "classe": "secondary", "icone": ""}


def calcular_disponibilidade(registros, tipo, minutos_totais):
    regs_tipo = [r for r in registros if r.get('indicador') == tipo]
    minutos_indisp = sum(r.get('duracao_minutos', 0) for r in regs_tipo)
    if minutos_totais > 0:
        return ((minutos_totais - minutos_indisp) / minutos_totais) * 100
    return 100


# ==================== ROTAS DE AUTENTICAÇÃO ====================

@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        usuario = request.form.get('usuario', '').strip().lower()
        senha = request.form.get('senha', '')
        
        if verificar_senha(usuario, senha):
            usuarios = carregar_usuarios()
            session.permanent = True
            session['usuario'] = usuario
            session['nome'] = usuarios[usuario]['nome']
            session['perfil'] = usuarios[usuario]['perfil']
            return redirect(url_for('index'))
        else:
            return render_template('login.html', erro='Usuário ou senha inválidos', versao_sistema=VERSAO_USUARIOS)

    return render_template('login.html', versao_sistema=VERSAO_USUARIOS)


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


@app.route('/alterar-senha', methods=['GET', 'POST'])
@login_required
def alterar_senha():
    if request.method == 'POST':
        senha_atual = request.form.get('senha_atual', '')
        nova_senha = request.form.get('nova_senha', '')
        confirma_senha = request.form.get('confirma_senha', '')
        
        usuario = session.get('usuario')
        
        if not verificar_senha(usuario, senha_atual):
            return render_template('alterar_senha.html', erro='Senha atual incorreta')
        
        if nova_senha != confirma_senha:
            return render_template('alterar_senha.html', erro='As senhas não conferem')
        
        if len(nova_senha) < 4:
            return render_template('alterar_senha.html', erro='A senha deve ter pelo menos 4 caracteres')
        
        usuarios = carregar_usuarios()
        usuarios[usuario]['senha'] = hashlib.sha256(nova_senha.encode()).hexdigest()
        usuarios[usuario].setdefault('historico', []).append({
            'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
            'usuario': usuario,
            'acao': 'Senha alterada pelo próprio usuário'
        })
        salvar_usuarios(usuarios)

        return render_template('alterar_senha.html', sucesso='Senha alterada com sucesso!')
    
    return render_template('alterar_senha.html')


# ==================== ROTAS PRINCIPAIS ====================

@app.route('/')
@login_required
def index():
    return render_template('index.html', active='dashboard')

@app.route('/registrar')
@login_required
def registrar():
    return render_template('registrar.html', active='registrar', indicadores=INDICADORES)

@app.route('/os')
@login_required
def ordens_servico():
    return render_template('os.html', active='os')

@app.route('/relatorios')
@login_required
def relatorios():
    return render_template('relatorios.html', active='relatorios')

@app.route('/historico')
@login_required
def historico():
    return render_template('historico.html', active='historico', indicadores=INDICADORES)

@app.route('/configuracoes')
@login_required
def configuracoes():
    dados = carregar_dados()
    config_telegram = carregar_config_telegram()
    return render_template('configuracoes.html', active='configuracoes',
                         config=dados.get('configuracoes', {}), telegram=config_telegram)


@app.route('/usuarios')
@admin_required
def gerenciar_usuarios():
    usuarios = carregar_usuarios()
    return render_template('usuarios.html', active='usuarios', usuarios=usuarios)


# ==================== API DASHBOARD ====================

@app.route('/api/dashboard')
@login_required
def api_dashboard():
    dados = carregar_dados()
    registros = dados.get('registros', [])
    os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
    config = dados.get('configuracoes', {})
    
    hoje = datetime.now()
    inicio_semana = hoje - timedelta(days=7)
    registros_semana = filtrar_periodo(registros, inicio_semana, hoje)
    
    horas_totais = config.get('horas_semana', 168)
    minutos_totais = horas_totais * 60
    
    indicadores_resultado = {}
    
    # 1. Disponibilidade de Servidores
    disp_servidor = calcular_disponibilidade(registros_semana, 'servidor', minutos_totais)
    indicadores_resultado['servidor'] = {
        'valor': round(disp_servidor, 2),
        'texto': f"{disp_servidor:.2f}%",
        'status': get_status(disp_servidor, 'disponibilidade', 99.5),
        'registros': len([r for r in registros_semana if r.get('indicador') == 'servidor'])
    }
    
    # 2. Estabilidade da Rede
    disp_rede = calcular_disponibilidade(registros_semana, 'estabilidade_rede', minutos_totais)
    indicadores_resultado['estabilidade_rede'] = {
        'valor': round(disp_rede, 2),
        'texto': f"{disp_rede:.2f}%",
        'status': get_status(disp_rede, 'disponibilidade', 99.0),
        'registros': len([r for r in registros_semana if r.get('indicador') == 'estabilidade_rede'])
    }
    
    # 3. Índice de Queda (Rede)
    quedas = len([r for r in registros_semana if r.get('indicador') == 'estabilidade_rede'])
    indicadores_resultado['queda_rede'] = {
        'valor': quedas,
        'texto': str(quedas),
        'status': get_status(quedas, 'contagem'),
        'registros': quedas
    }
    
    # 4. % OS Concluídas
    total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
    perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
    indicadores_resultado['os_concluidas'] = {
        'valor': round(perc_os, 2),
        'texto': f"{perc_os:.1f}%",
        'status': get_status(perc_os, 'percentual', 95.0),
        'abertas': os_dados.get('abertas', 0),
        'concluidas': os_dados.get('concluidas', 0)
    }
    
    # Gráfico últimos 7 dias
    grafico_7dias = {'labels': [], 'servidor': [], 'rede': [], 'quedas': []}
    for i in range(6, -1, -1):
        dia = hoje - timedelta(days=i)
        dia_key = dia.strftime("%Y-%m-%d")
        grafico_7dias['labels'].append(dia.strftime("%d/%m"))
        regs_dia = [r for r in registros if r.get('data_key') == dia_key]
        grafico_7dias['servidor'].append(len([r for r in regs_dia if r.get('indicador') == 'servidor']))
        grafico_7dias['rede'].append(len([r for r in regs_dia if r.get('indicador') == 'estabilidade_rede']))
        grafico_7dias['quedas'].append(len([r for r in regs_dia if r.get('indicador') == 'estabilidade_rede']))
    
    return jsonify({
        'indicadores': indicadores_resultado,
        'grafico_7dias': grafico_7dias,
        'periodo': f"{inicio_semana.strftime('%d/%m/%Y')} a {hoje.strftime('%d/%m/%Y')}"
    })


# ==================== API REGISTROS ====================

@app.route('/api/registros', methods=['GET'])
@login_required
def api_listar_registros():
    dados = carregar_dados()
    registros = dados.get('registros', [])
    
    indicador = request.args.get('indicador', '')
    if indicador:
        registros = [r for r in registros if r.get('indicador') == indicador]
    
    registros = sorted(registros, key=lambda x: x.get('timestamp', ''), reverse=True)
    
    for reg in registros:
        ind_info = INDICADORES.get(reg.get('indicador', ''), {})
        reg['icone'] = ind_info.get('icone', '📌')
        reg['cor'] = ind_info.get('cor', '#95a5a6')
        reg['indicador_nome'] = ind_info.get('nome', 'N/A')
        h = reg.get('duracao_minutos', 0) // 60
        m = reg.get('duracao_minutos', 0) % 60
        reg['duracao_formatada'] = f"{h}h {m}min"
    
    return jsonify(registros)


@app.route('/api/registros', methods=['POST'])
def api_criar_registro():
    try:
        dados_req = request.json
        dados = carregar_dados()
        
        indicador = dados_req.get('indicador', 'servidor')
        ind_info = INDICADORES.get(indicador, INDICADORES['servidor'])
        
        data = dados_req.get('data', datetime.now().strftime("%d/%m/%Y"))
        data_obj = datetime.strptime(data, "%d/%m/%Y")
        
        hora_inicio = dados_req.get('hora_inicio', '08:00')
        hora_fim = dados_req.get('hora_fim', '09:00')
        
        h_ini, m_ini = map(int, hora_inicio.split(':'))
        h_fim, m_fim = map(int, hora_fim.split(':'))
        
        inicio = h_ini * 60 + m_ini
        fim = h_fim * 60 + m_fim
        if fim < inicio:
            fim += 24 * 60
        duracao_min = fim - inicio
        
        registro = {
            'id': datetime.now().strftime("%Y%m%d%H%M%S"),
            'indicador': indicador,
            'indicador_nome': ind_info['nome'],
            'data': data,
            'data_key': data_obj.strftime("%Y-%m-%d"),
            'hora_inicio': hora_inicio,
            'hora_fim': hora_fim,
            'duracao_minutos': duracao_min,
            'descricao': dados_req.get('descricao', ''),
            'responsavel': dados_req.get('responsavel', ''),
            'timestamp': datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
        
        dados['registros'].append(registro)
        salvar_dados(dados)
        
        if dados_req.get('notificar'):
            h = duracao_min // 60
            m = duracao_min % 60
            mensagem = f"{ind_info['icone']} <b>REGISTRO - {ind_info['nome']}</b>\n\n"
            mensagem += f"<b>Data:</b> {data}\n<b>Horário:</b> {hora_inicio} às {hora_fim}\n"
            mensagem += f"<b>Duração:</b> {h}h {m}min"
            if registro['descricao']:
                mensagem += f"\n\n<b>Descrição:</b> {registro['descricao'][:200]}"
            threading.Thread(target=enviar_telegram, args=(mensagem,), daemon=True).start()
        
        return jsonify({'success': True, 'registro': registro})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/registros/<id>', methods=['DELETE'])
def api_deletar_registro(id):
    dados = carregar_dados()
    dados['registros'] = [r for r in dados['registros'] if r.get('id') != id]
    salvar_dados(dados)
    return jsonify({'success': True})


@app.route('/api/registros/limpar', methods=['DELETE'])
def api_limpar_registros():
    dados = carregar_dados()
    dados['registros'] = []
    salvar_dados(dados)
    return jsonify({'success': True})


# ==================== API ORDENS DE SERVIÇO ====================

@app.route('/api/os', methods=['GET'])
def api_get_os():
    dados = carregar_dados()
    return jsonify(dados.get('os_dados', {'abertas': 0, 'concluidas': 0, 'historico': []}))


@app.route('/api/os', methods=['POST'])
def api_atualizar_os():
    try:
        dados_req = request.json
        dados = carregar_dados()
        
        if 'os_dados' not in dados:
            dados['os_dados'] = {'abertas': 0, 'concluidas': 0, 'historico': []}
        
        dados['os_dados']['abertas'] = int(dados_req.get('abertas', 0))
        dados['os_dados']['concluidas'] = int(dados_req.get('concluidas', 0))
        
        dados['os_dados']['historico'].append({
            'data': datetime.now().strftime("%d/%m/%Y %H:%M"),
            'abertas': dados['os_dados']['abertas'],
            'concluidas': dados['os_dados']['concluidas']
        })
        dados['os_dados']['historico'] = dados['os_dados']['historico'][-100:]
        
        salvar_dados(dados)
        return jsonify({'success': True})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


# ==================== API RELATÓRIOS ====================

@app.route('/api/relatorio/preview')
def api_relatorio_preview():
    try:
        data_inicio = datetime.strptime(request.args.get('inicio', ''), "%d/%m/%Y")
        data_fim = datetime.strptime(request.args.get('fim', ''), "%d/%m/%Y")
        horas_totais = float(request.args.get('horas', 168))
        minutos_totais = horas_totais * 60
        
        dados = carregar_dados()
        registros = dados.get('registros', [])
        registros_periodo = filtrar_periodo(registros, data_inicio, data_fim)
        os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
        
        resumo = []
        
        # 1. Servidores
        disp_srv = calcular_disponibilidade(registros_periodo, 'servidor', minutos_totais)
        regs_srv = [r for r in registros_periodo if r.get('indicador') == 'servidor']
        min_srv = sum(r.get('duracao_minutos', 0) for r in regs_srv)
        resumo.append({
            'nome': INDICADORES['servidor']['nome'],
            'icone': INDICADORES['servidor']['icone'],
            'valor': f"{disp_srv:.2f}%",
            'meta': '99.5%',
            'registros': len(regs_srv),
            'tempo_indisp': f"{min_srv//60}h {min_srv%60}min",
            'status': get_status(disp_srv, 'disponibilidade', 99.5)
        })
        
        # 2. Estabilidade Rede
        disp_rede = calcular_disponibilidade(registros_periodo, 'estabilidade_rede', minutos_totais)
        regs_rede = [r for r in registros_periodo if r.get('indicador') == 'estabilidade_rede']
        min_rede = sum(r.get('duracao_minutos', 0) for r in regs_rede)
        resumo.append({
            'nome': INDICADORES['estabilidade_rede']['nome'],
            'icone': INDICADORES['estabilidade_rede']['icone'],
            'valor': f"{disp_rede:.2f}%",
            'meta': '99.0%',
            'registros': len(regs_rede),
            'tempo_indisp': f"{min_rede//60}h {min_rede%60}min",
            'status': get_status(disp_rede, 'disponibilidade', 99.0)
        })
        
        # 3. Quedas
        quedas = len([r for r in registros_periodo if r.get('indicador') == 'estabilidade_rede'])
        resumo.append({
            'nome': INDICADORES['queda_rede']['nome'],
            'icone': INDICADORES['queda_rede']['icone'],
            'valor': str(quedas),
            'meta': '0',
            'registros': quedas,
            'tempo_indisp': '-',
            'status': get_status(quedas, 'contagem')
        })
        
        # 4. OS
        total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
        perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
        resumo.append({
            'nome': INDICADORES['os_concluidas']['nome'],
            'icone': INDICADORES['os_concluidas']['icone'],
            'valor': f"{perc_os:.1f}%",
            'meta': '95.0%',
            'registros': f"{os_dados.get('concluidas', 0)}/{total_os}",
            'tempo_indisp': '-',
            'status': get_status(perc_os, 'percentual', 95.0)
        })
        
        return jsonify({
            'success': True,
            'periodo': f"{request.args.get('inicio')} a {request.args.get('fim')}",
            'horas': horas_totais,
            'total_registros': len(registros_periodo),
            'resumo': resumo
        })
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/relatorio/pdf')
def api_gerar_pdf():
    try:
        data_inicio = datetime.strptime(request.args.get('inicio', ''), "%d/%m/%Y")
        data_fim = datetime.strptime(request.args.get('fim', ''), "%d/%m/%Y")
        horas_totais = float(request.args.get('horas', 168))
        minutos_totais = horas_totais * 60
        
        dados = carregar_dados()
        registros = dados.get('registros', [])
        registros_periodo = filtrar_periodo(registros, data_inicio, data_fim)
        os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
        
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=0.5*inch, bottomMargin=0.5*inch)
        story = []
        styles = getSampleStyleSheet()
        
        title_style = ParagraphStyle('Title', parent=styles['Heading1'],
            fontSize=20, textColor=colors.HexColor('#1a5490'), spaceAfter=30, alignment=TA_CENTER)
        heading_style = ParagraphStyle('Heading', parent=styles['Heading2'],
            fontSize=14, textColor=colors.HexColor('#2c3e50'), spaceAfter=12, spaceBefore=20)
        
        story.append(Paragraph("<b>RELATÓRIO DE INDICADORES DE TI</b>", title_style))
        story.append(Spacer(1, 0.3*inch))
        
        info = f"<b>Período:</b> {request.args.get('inicio')} a {request.args.get('fim')}<br/>"
        info += f"<b>Horas monitoradas:</b> {horas_totais}h<br/>"
        info += f"<b>Gerado em:</b> {datetime.now().strftime('%d/%m/%Y às %H:%M')}"
        story.append(Paragraph(info, styles['Normal']))
        story.append(Spacer(1, 0.3*inch))
        
        story.append(Paragraph("Indicadores de TI", heading_style))
        
        disp_srv = calcular_disponibilidade(registros_periodo, 'servidor', minutos_totais)
        disp_rede = calcular_disponibilidade(registros_periodo, 'estabilidade_rede', minutos_totais)
        quedas = len([r for r in registros_periodo if r.get('indicador') == 'estabilidade_rede'])
        total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
        perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
        
        data_tabela = [
            ['Indicador', 'Valor', 'Meta', 'Status'],
            ['Disponibilidade de Servidores', f'{disp_srv:.2f}%', '99.5%', get_status(disp_srv, 'disponibilidade', 99.5)['texto']],
            ['Estabilidade da Rede', f'{disp_rede:.2f}%', '99.0%', get_status(disp_rede, 'disponibilidade', 99.0)['texto']],
            ['Índice de Queda (Rede)', str(quedas), '0', get_status(quedas, 'contagem')['texto']],
            ['% OS Concluídas', f'{perc_os:.1f}%', '95.0%', get_status(perc_os, 'percentual', 95.0)['texto']]
        ]
        
        table = Table(data_tabela, colWidths=[2.5*inch, 1.2*inch, 1*inch, 1.3*inch])
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1a5490')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 11),
            ('FONTSIZE', (0, 1), (-1, -1), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#f5f5f5')])
        ]))
        story.append(table)
        story.append(Spacer(1, 0.4*inch))
        
        if registros_periodo:
            story.append(Paragraph("Detalhamento", heading_style))
            for reg in sorted(registros_periodo, key=lambda x: x['data_key'], reverse=True)[:20]:
                h = reg['duracao_minutos'] // 60
                m = reg['duracao_minutos'] % 60
                txt = f"<b>{reg.get('indicador_nome', 'N/A')}</b> - {reg['data']} ({reg['hora_inicio']} às {reg['hora_fim']}, {h}h{m}min)"
                if reg.get('descricao'):
                    txt += f" - {reg['descricao'][:100]}"
                story.append(Paragraph(txt, styles['Normal']))
                story.append(Spacer(1, 0.05*inch))
        
        story.append(Spacer(1, 0.5*inch))
        footer_style = ParagraphStyle('Footer', parent=styles['Normal'], fontSize=8, textColor=colors.gray, alignment=TA_CENTER)
        story.append(Paragraph("Sistema de Indicadores de TI v2.0", footer_style))
        
        doc.build(story)
        buffer.seek(0)
        
        return send_file(buffer, mimetype='application/pdf', as_attachment=True,
                        download_name=f'Relatorio_TI_{datetime.now().strftime("%Y%m%d_%H%M%S")}.pdf')
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/relatorio/excel')
def api_gerar_excel():
    try:
        data_inicio = datetime.strptime(request.args.get('inicio', ''), "%d/%m/%Y")
        data_fim = datetime.strptime(request.args.get('fim', ''), "%d/%m/%Y")
        horas_totais = float(request.args.get('horas', 168))
        minutos_totais = horas_totais * 60
        
        dados = carregar_dados()
        registros = dados.get('registros', [])
        registros_periodo = filtrar_periodo(registros, data_inicio, data_fim)
        os_dados = dados.get('os_dados', {'abertas': 0, 'concluidas': 0})
        
        disp_srv = calcular_disponibilidade(registros_periodo, 'servidor', minutos_totais)
        disp_rede = calcular_disponibilidade(registros_periodo, 'estabilidade_rede', minutos_totais)
        quedas = len([r for r in registros_periodo if r.get('indicador') == 'estabilidade_rede'])
        total_os = os_dados.get('abertas', 0) + os_dados.get('concluidas', 0)
        perc_os = (os_dados.get('concluidas', 0) / total_os * 100) if total_os > 0 else 100
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Indicadores"
        
        ws['A1'] = "RELATÓRIO DE INDICADORES DE TI"
        ws['A1'].font = Font(bold=True, size=14)
        ws['A3'] = f"Período: {request.args.get('inicio')} a {request.args.get('fim')}"
        ws['A4'] = f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        
        headers = ['Indicador', 'Valor', 'Meta', 'Status']
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=6, column=col, value=h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1A5490", end_color="1A5490", fill_type="solid")
            cell.alignment = Alignment(horizontal='center')
        
        dados_ind = [
            ['Disponibilidade de Servidores', f'{disp_srv:.2f}%', '99.5%', get_status(disp_srv, 'disponibilidade', 99.5)['texto']],
            ['Estabilidade da Rede', f'{disp_rede:.2f}%', '99.0%', get_status(disp_rede, 'disponibilidade', 99.0)['texto']],
            ['Índice de Queda (Rede)', str(quedas), '0', get_status(quedas, 'contagem')['texto']],
            ['% OS Concluídas', f'{perc_os:.1f}%', '95.0%', get_status(perc_os, 'percentual', 95.0)['texto']]
        ]
        for row, d in enumerate(dados_ind, 7):
            for col, v in enumerate(d, 1):
                ws.cell(row=row, column=col, value=v)
        
        ws.column_dimensions['A'].width = 30
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 10
        ws.column_dimensions['D'].width = 15
        
        ws2 = wb.create_sheet("Registros")
        headers2 = ['Data', 'Indicador', 'Início', 'Fim', 'Duração', 'Descrição']
        for col, h in enumerate(headers2, 1):
            cell = ws2.cell(row=1, column=col, value=h)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1A5490", end_color="1A5490", fill_type="solid")
        
        for row, reg in enumerate(sorted(registros_periodo, key=lambda x: x['data_key'], reverse=True), 2):
            h = reg['duracao_minutos'] // 60
            m = reg['duracao_minutos'] % 60
            ws2.cell(row=row, column=1, value=reg['data'])
            ws2.cell(row=row, column=2, value=reg.get('indicador_nome', ''))
            ws2.cell(row=row, column=3, value=reg['hora_inicio'])
            ws2.cell(row=row, column=4, value=reg['hora_fim'])
            ws2.cell(row=row, column=5, value=f"{h}h {m}min")
            ws2.cell(row=row, column=6, value=reg.get('descricao', '')[:100])
        
        for col in ['A', 'B', 'C', 'D', 'E']:
            ws2.column_dimensions[col].width = 15
        ws2.column_dimensions['F'].width = 40
        
        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        
        return send_file(buffer, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                        as_attachment=True, download_name=f'Relatorio_TI_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx')
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


# ==================== CONFIGURAÇÕES ====================

@app.route('/api/configuracoes', methods=['POST'])
def api_salvar_configuracoes():
    try:
        dados_req = request.json
        dados = carregar_dados()
        if 'configuracoes' not in dados:
            dados['configuracoes'] = {}
        dados['configuracoes']['horas_semana'] = int(dados_req.get('horas_semana', 168))
        dados['configuracoes']['meta_disponibilidade'] = float(dados_req.get('meta_disponibilidade', 99.5))
        salvar_dados(dados)
        return jsonify({'success': True})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/telegram', methods=['POST'])
def api_salvar_telegram():
    try:
        dados_req = request.json
        config = {
            'bot_token': dados_req.get('bot_token', ''),
            'chat_id': dados_req.get('chat_id', ''),
            'ativo': dados_req.get('ativo', False),
            'notif_manha': dados_req.get('notif_manha', False),
            'notif_tarde': dados_req.get('notif_tarde', False),
            'hora_manha': dados_req.get('hora_manha', '08:00'),
            'hora_tarde': dados_req.get('hora_tarde', '18:00')
        }
        salvar_config_telegram(config)
        atualizar_agendador()
        return jsonify({'success': True})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/telegram/testar', methods=['POST'])
def api_testar_telegram():
    msg = "🧪 <b>Teste de conexão</b>\n\nSistema de Indicadores de TI\n\n✅ Conexão OK!"
    ok, m = enviar_telegram(msg)
    return jsonify({'success': ok, 'message': m})


@app.route('/api/telegram/status', methods=['POST'])
def api_enviar_status():
    """Envia status atual via Telegram"""
    msg = gerar_resumo_indicadores()
    ok, m = enviar_telegram(msg)
    return jsonify({'success': ok, 'message': m})


# ==================== API EMAIL ====================

@app.route('/api/email', methods=['GET'])
@login_required
def api_get_email():
    """Retorna configurações de email"""
    config = carregar_config_email()
    # Não retornar senha por segurança
    config_segura = {k: v for k, v in config.items() if k != 'smtp_password'}
    config_segura['tem_senha'] = bool(config.get('smtp_password'))
    return jsonify(config_segura)


@app.route('/api/email', methods=['POST'])
@login_required
def api_salvar_email():
    """Salva configurações de email"""
    try:
        dados_req = request.json
        
        # Carregar config atual para manter senha se não for alterada
        config_atual = carregar_config_email()
        
        config = {
            'smtp_server': dados_req.get('smtp_server', ''),
            'smtp_port': int(dados_req.get('smtp_port', 587)),
            'smtp_user': dados_req.get('smtp_user', ''),
            'smtp_ssl': dados_req.get('smtp_ssl', False),
            'remetente': dados_req.get('remetente', ''),
            'destinatarios': dados_req.get('destinatarios', ''),
            'ativo': dados_req.get('ativo', False),
            'envio_semanal': dados_req.get('envio_semanal', False),
            'dia_semana': int(dados_req.get('dia_semana', 1)),
            'hora_envio': dados_req.get('hora_envio', '08:00')
        }
        
        # Só atualiza senha se foi enviada
        nova_senha = dados_req.get('smtp_password', '')
        if nova_senha:
            config['smtp_password'] = nova_senha
        else:
            config['smtp_password'] = config_atual.get('smtp_password', '')
        
        salvar_config_email(config)
        atualizar_agendador_email()
        
        return jsonify({'success': True})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/email/testar', methods=['POST'])
@login_required
def api_testar_email():
    """Envia email de teste"""
    assunto = "🧪 Teste de Email - Sistema de Indicadores TI"
    corpo = """
    <html>
    <body style="font-family: Arial, sans-serif;">
        <div style="background: #1a5490; color: white; padding: 20px; text-align: center;">
            <h2>✅ Teste de Conexão</h2>
        </div>
        <div style="padding: 20px;">
            <p>Este é um email de teste do <strong>Sistema de Indicadores de TI</strong>.</p>
            <p>Se você recebeu este email, a configuração SMTP está funcionando corretamente!</p>
            <hr>
            <p style="color: #999; font-size: 12px;">
                Enviado em: """ + datetime.now().strftime('%d/%m/%Y às %H:%M') + """
            </p>
        </div>
    </body>
    </html>
    """
    
    ok, msg = enviar_email(assunto, corpo)
    return jsonify({'success': ok, 'message': msg})


@app.route('/api/email/enviar-relatorio', methods=['POST'])
@login_required
def api_enviar_relatorio_email():
    """Envia relatório por email manualmente"""
    try:
        assunto = f"📊 Relatório de Indicadores TI - {datetime.now().strftime('%d/%m/%Y')}"
        corpo_html = gerar_relatorio_html()
        pdf_bytes = gerar_pdf_para_email()
        nome_pdf = f"Relatorio_TI_{datetime.now().strftime('%Y%m%d')}.pdf"
        
        ok, msg = enviar_email(assunto, corpo_html, pdf_bytes, nome_pdf)
        return jsonify({'success': ok, 'message': msg})
    except Exception as e:
        import traceback
        erro_detalhado = traceback.format_exc()
        print(f"[ERRO EMAIL] {erro_detalhado}")
        return jsonify({'success': False, 'message': f'Erro ao gerar relatório: {str(e)}'}), 400


# ==================== ROTAS GMUD ====================

@app.route('/gmud')
@login_required
def gmud_lista():
    return render_template('gmud_lista.html', active='gmud', 
                         status_gmud=STATUS_GMUD, tipos=TIPOS_MUDANCA)


@app.route('/gmud/nova')
@login_required
def gmud_nova():
    return render_template('gmud_form.html', active='gmud', gmud=None,
                         tipos=TIPOS_MUDANCA, impactos=NIVEIS_IMPACTO,
                         riscos=NIVEIS_RISCO, checklist=CHECKLIST_PADRAO)


@app.route('/gmud/<gmud_id>')
@login_required
def gmud_detalhe(gmud_id):
    gmud = obter_gmud_por_id(gmud_id)
    if not gmud:
        return redirect(url_for('gmud_lista'))
    return render_template('gmud_detalhe.html', active='gmud', gmud=gmud,
                         status_gmud=STATUS_GMUD, tipos=TIPOS_MUDANCA,
                         impactos=NIVEIS_IMPACTO, riscos=NIVEIS_RISCO)


@app.route('/gmud/<gmud_id>/editar')
@login_required
def gmud_editar(gmud_id):
    gmud = obter_gmud_por_id(gmud_id)
    if not gmud:
        return redirect(url_for('gmud_lista'))
    return render_template('gmud_form.html', active='gmud', gmud=gmud,
                         tipos=TIPOS_MUDANCA, impactos=NIVEIS_IMPACTO,
                         riscos=NIVEIS_RISCO, checklist=CHECKLIST_PADRAO)


# ==================== API GMUD ====================

@app.route('/api/gmud', methods=['GET'])
@login_required
def api_listar_gmuds():
    """Lista todas as GMUDs"""
    dados = carregar_gmuds()
    gmuds = dados.get('gmuds', [])
    
    # Filtros
    status = request.args.get('status')
    tipo = request.args.get('tipo')
    
    if status:
        gmuds = [g for g in gmuds if g['status'] == status]
    if tipo:
        gmuds = [g for g in gmuds if g['tipo'] == tipo]
    
    # Ordenar por data de atualização (mais recente primeiro)
    gmuds = sorted(gmuds, key=lambda x: x.get('data_atualizacao', ''), reverse=True)
    
    return jsonify(gmuds)


@app.route('/api/gmud', methods=['POST'])
@login_required
def api_criar_gmud():
    """Cria uma nova GMUD"""
    try:
        dados_req = request.json
        dados_req['usuario'] = session.get('nome', 'Sistema')
        
        gmud = criar_gmud(dados_req)
        return jsonify({'success': True, 'gmud': gmud})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/gmud/<gmud_id>', methods=['GET'])
@login_required
def api_obter_gmud(gmud_id):
    """Obtém uma GMUD pelo ID"""
    gmud = obter_gmud_por_id(gmud_id)
    if gmud:
        return jsonify(gmud)
    return jsonify({'error': 'GMUD não encontrada'}), 404


@app.route('/api/gmud/<gmud_id>', methods=['PUT'])
@login_required
def api_atualizar_gmud(gmud_id):
    """Atualiza uma GMUD"""
    try:
        dados_req = request.json
        usuario = session.get('nome', 'Sistema')
        
        gmud = atualizar_gmud(gmud_id, dados_req, usuario)
        if gmud:
            return jsonify({'success': True, 'gmud': gmud})
        return jsonify({'success': False, 'error': 'GMUD não encontrada'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/gmud/<gmud_id>/status', methods=['POST'])
@login_required
def api_alterar_status_gmud(gmud_id):
    """Altera o status de uma GMUD"""
    try:
        dados_req = request.json
        novo_status = dados_req.get('status')
        observacao = dados_req.get('observacao', '')
        usuario = session.get('nome', 'Sistema')
        
        gmud = alterar_status_gmud(gmud_id, novo_status, usuario, observacao)
        if gmud:
            return jsonify({'success': True, 'gmud': gmud})
        return jsonify({'success': False, 'error': 'GMUD não encontrada'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/gmud/<gmud_id>/checklist', methods=['POST'])
@login_required
def api_atualizar_checklist(gmud_id):
    """Atualiza o checklist de uma GMUD"""
    try:
        dados_req = request.json
        checklist = dados_req.get('checklist', [])
        usuario = session.get('nome', 'Sistema')
        
        gmud = atualizar_checklist_gmud(gmud_id, checklist, usuario)
        if gmud:
            return jsonify({'success': True, 'gmud': gmud})
        return jsonify({'success': False, 'error': 'GMUD não encontrada'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/gmud/<gmud_id>/observacao', methods=['POST'])
@login_required
def api_adicionar_observacao(gmud_id):
    """Adiciona observação à GMUD"""
    try:
        dados_req = request.json
        texto = dados_req.get('texto', '')
        usuario = session.get('nome', 'Sistema')
        
        gmud = adicionar_observacao_gmud(gmud_id, texto, usuario)
        if gmud:
            return jsonify({'success': True, 'gmud': gmud})
        return jsonify({'success': False, 'error': 'GMUD não encontrada'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/gmud/<gmud_id>/pdf')
@login_required
def api_gerar_pdf_gmud(gmud_id):
    """Gera PDF da GMUD"""
    try:
        gmud = obter_gmud_por_id(gmud_id)
        if not gmud:
            return jsonify({'error': 'GMUD não encontrada'}), 404
        
        pdf_bytes = gerar_pdf_gmud(gmud_id)
        
        return send_file(
            io.BytesIO(pdf_bytes),
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f"{gmud['numero']}.pdf"
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/gmud/estatisticas')
@login_required
def api_estatisticas_gmud():
    """Retorna estatísticas das GMUDs"""
    dados = carregar_gmuds()
    gmuds = dados.get('gmuds', [])
    
    stats = {
        'total': len(gmuds),
        'por_status': {},
        'por_tipo': {},
        'por_mes': {}
    }
    
    for status in STATUS_GMUD:
        stats['por_status'][status] = len([g for g in gmuds if g['status'] == status])
    
    for tipo in TIPOS_MUDANCA:
        stats['por_tipo'][tipo] = len([g for g in gmuds if g['tipo'] == tipo])
    
    return jsonify(stats)


# ==================== ROTAS INCIDENTE ====================

@app.route('/incidente')
@login_required
def incidente_lista():
    return render_template('incidente_lista.html', active='incidente',
                           status_incidente=STATUS_INCIDENTE,
                           categorias=CATEGORIAS_INCIDENTE,
                           severidades=SEVERIDADES_INCIDENTE)


@app.route('/incidente/novo')
@login_required
def incidente_novo():
    return render_template('incidente_form.html', active='incidente', incidente=None,
                           categorias=CATEGORIAS_INCIDENTE,
                           severidades=SEVERIDADES_INCIDENTE,
                           ambientes=AMBIENTES_INCIDENTE,
                           checklist=CHECKLIST_INCIDENTE)


@app.route('/incidente/<inc_id>')
@login_required
def incidente_detalhe(inc_id):
    inc = obter_incidente_por_id(inc_id)
    if not inc:
        return redirect(url_for('incidente_lista'))
    return render_template('incidente_detalhe.html', active='incidente', incidente=inc,
                           status_incidente=STATUS_INCIDENTE,
                           categorias=CATEGORIAS_INCIDENTE,
                           severidades=SEVERIDADES_INCIDENTE,
                           ambientes=AMBIENTES_INCIDENTE)


@app.route('/incidente/<inc_id>/editar')
@login_required
def incidente_editar(inc_id):
    inc = obter_incidente_por_id(inc_id)
    if not inc:
        return redirect(url_for('incidente_lista'))
    return render_template('incidente_form.html', active='incidente', incidente=inc,
                           categorias=CATEGORIAS_INCIDENTE,
                           severidades=SEVERIDADES_INCIDENTE,
                           ambientes=AMBIENTES_INCIDENTE,
                           checklist=CHECKLIST_INCIDENTE)


# ==================== API INCIDENTE ====================

@app.route('/api/incidente', methods=['GET'])
@login_required
def api_listar_incidentes():
    dados = carregar_incidentes()
    incs = dados.get('incidentes', [])
    status = request.args.get('status')
    categoria = request.args.get('categoria')
    severidade = request.args.get('severidade')
    if status:
        incs = [i for i in incs if i['status'] == status]
    if categoria:
        incs = [i for i in incs if i['categoria'] == categoria]
    if severidade:
        incs = [i for i in incs if i['severidade'] == severidade]
    incs = sorted(incs, key=lambda x: x.get('data_atualizacao', ''), reverse=True)
    return jsonify(incs)


@app.route('/api/incidente', methods=['POST'])
@login_required
def api_criar_incidente():
    try:
        dados_req = request.json
        dados_req['usuario'] = session.get('nome', 'Sistema')
        inc = criar_incidente(dados_req)
        return jsonify({'success': True, 'incidente': inc})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/incidente/<inc_id>', methods=['GET'])
@login_required
def api_obter_incidente(inc_id):
    inc = obter_incidente_por_id(inc_id)
    if inc:
        return jsonify(inc)
    return jsonify({'error': 'Incidente não encontrado'}), 404


@app.route('/api/incidente/<inc_id>', methods=['PUT'])
@login_required
def api_atualizar_incidente(inc_id):
    try:
        dados_req = request.json
        usuario = session.get('nome', 'Sistema')
        inc = atualizar_incidente(inc_id, dados_req, usuario)
        if inc:
            return jsonify({'success': True, 'incidente': inc})
        return jsonify({'success': False, 'error': 'Incidente não encontrado'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/incidente/<inc_id>/status', methods=['POST'])
@login_required
def api_alterar_status_incidente(inc_id):
    try:
        dados_req = request.json
        novo_status = dados_req.get('status')
        observacao = dados_req.get('observacao', '')
        usuario = session.get('nome', 'Sistema')
        inc = alterar_status_incidente(inc_id, novo_status, usuario, observacao)
        if inc:
            return jsonify({'success': True, 'incidente': inc})
        return jsonify({'success': False, 'error': 'Incidente não encontrado'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/incidente/<inc_id>/checklist', methods=['POST'])
@login_required
def api_checklist_incidente(inc_id):
    try:
        dados_req = request.json
        checklist = dados_req.get('checklist', [])
        usuario = session.get('nome', 'Sistema')
        inc = atualizar_checklist_incidente(inc_id, checklist, usuario)
        if inc:
            return jsonify({'success': True, 'incidente': inc})
        return jsonify({'success': False, 'error': 'Incidente não encontrado'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/incidente/<inc_id>/observacao', methods=['POST'])
@login_required
def api_observacao_incidente(inc_id):
    try:
        dados_req = request.json
        texto = dados_req.get('texto', '')
        usuario = session.get('nome', 'Sistema')
        inc = adicionar_observacao_incidente(inc_id, texto, usuario)
        if inc:
            return jsonify({'success': True, 'incidente': inc})
        return jsonify({'success': False, 'error': 'Incidente não encontrado'}), 404
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/incidente/<inc_id>/pdf')
@login_required
def api_pdf_incidente(inc_id):
    try:
        inc = obter_incidente_por_id(inc_id)
        if not inc:
            return jsonify({'error': 'Incidente não encontrado'}), 404
        pdf_bytes = gerar_pdf_incidente(inc_id)
        return send_file(
            io.BytesIO(pdf_bytes),
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f"{inc['numero']}.pdf"
        )
    except Exception as e:
        return jsonify({'error': str(e)}), 400


# ==================== API USUÁRIOS (ADMIN) ====================

@app.route('/api/usuarios', methods=['GET'])
@admin_required
def api_listar_usuarios():
    usuarios = carregar_usuarios()
    lista = []
    for user, dados in usuarios.items():
        lista.append({
            'usuario': user,
            'nome': dados['nome'],
            'perfil': dados['perfil'],
            'versao': dados.get('versao', VERSAO_USUARIOS),
            'criado_em': dados.get('criado_em', '-')
        })
    return jsonify(lista)


@app.route('/api/usuarios', methods=['POST'])
@admin_required
def api_criar_usuario():
    try:
        dados_req = request.json
        usuario = dados_req.get('usuario', '').strip().lower()
        nome = dados_req.get('nome', '').strip()
        perfil = dados_req.get('perfil', 'suporte')
        senha = dados_req.get('senha', 'mudar123')
        
        if not usuario or not nome:
            return jsonify({'success': False, 'error': 'Usuário e nome são obrigatórios'}), 400
        
        usuarios = carregar_usuarios()
        
        if usuario in usuarios:
            return jsonify({'success': False, 'error': 'Usuário já existe'}), 400
        
        usuarios[usuario] = {
            'senha': hashlib.sha256(senha.encode()).hexdigest(),
            'nome': nome,
            'perfil': perfil,
            'versao': VERSAO_USUARIOS,
            'criado_em': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            'historico': [{
                'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
                'usuario': session.get('usuario', 'sistema'),
                'acao': f'Usuário criado com perfil {perfil}'
            }]
        }

        salvar_usuarios(usuarios)
        return jsonify({'success': True})
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 400


@app.route('/api/usuarios/<usuario>', methods=['DELETE'])
@admin_required
def api_excluir_usuario(usuario):
    if usuario == 'admin':
        return jsonify({'success': False, 'error': 'Não é possível excluir o admin'}), 400
    
    usuarios = carregar_usuarios()
    if usuario in usuarios:
        del usuarios[usuario]
        salvar_usuarios(usuarios)
        return jsonify({'success': True})
    return jsonify({'success': False, 'error': 'Usuário não encontrado'}), 404


@app.route('/api/usuarios/<usuario>/reset', methods=['POST'])
@admin_required
def api_resetar_senha(usuario):
    usuarios = carregar_usuarios()
    if usuario in usuarios:
        nova_senha = 'mudar123'
        usuarios[usuario]['senha'] = hashlib.sha256(nova_senha.encode()).hexdigest()
        usuarios[usuario].setdefault('historico', []).append({
            'data': datetime.now().strftime('%d/%m/%Y %H:%M'),
            'usuario': session.get('usuario', 'admin'),
            'acao': 'Senha resetada pelo administrador'
        })
        salvar_usuarios(usuarios)
        return jsonify({'success': True, 'nova_senha': nova_senha})
    return jsonify({'success': False, 'error': 'Usuário não encontrado'}), 404


@app.route('/api/usuarios/<usuario>/historico', methods=['GET'])
@admin_required
def api_historico_usuario(usuario):
    usuarios = carregar_usuarios()
    if usuario not in usuarios:
        return jsonify({'success': False, 'error': 'Usuário não encontrado'}), 404
    historico = usuarios[usuario].get('historico', [])
    return jsonify({'success': True, 'historico': list(reversed(historico)), 'nome': usuarios[usuario]['nome']})


if __name__ == '__main__':
    print("\n" + "="*50)
    print("  Sistema de Indicadores de TI - Web v2.0")
    print("="*50)
    print("\n  📊 4 Indicadores:")
    print("     • Disponibilidade de Servidores")
    print("     • Estabilidade da Rede")
    print("     • Índice de Queda (Rede)")
    print("     • % OS Concluídas")
    print("\n  🤖 Bot Telegram: Iniciando...")
    
    # Iniciar bot do Telegram
    iniciar_bot_telegram()
    print("     ✅ Bot Telegram iniciado!")
    
    # Iniciar agendador
    iniciar_agendador()
    print("     ✅ Agendador iniciado!")
    
    print("\n  Acesse: http://localhost:5000")
    print("\n  Pressione Ctrl+C para encerrar\n")
    app.run(host='0.0.0.0', port=5000, debug=False)
