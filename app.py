"""Homem grande serve paginas e API."""
import csv
import datetime
import html
import io
import os
import re
import unicodedata

import secrets
import threading
import time

from flask import Flask, jsonify, request, send_from_directory, Response, session
from werkzeug.security import check_password_hash, generate_password_hash
import psycopg2
import psycopg2.extras

# reportlab eh so pra gerar os pdfs de consumo - import tolerante pra nao derrubar
# o resto do site se alguem rodar sem "pip install -r requirements.txt" atualizado ainda
try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib.utils import simpleSplit
    from reportlab.platypus import SimpleDocTemplate, Table, LongTable, TableStyle, Paragraph, Spacer, PageBreak, Flowable

    REPORTLAB_DISPONIVEL = True
except ImportError:
    REPORTLAB_DISPONIVEL = False

# openpyxl eh so pra gerar as planilhas (.xlsx) - mesmo import tolerante do reportlab acima
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill

    OPENPYXL_DISPONIVEL = True
except ImportError:
    OPENPYXL_DISPONIVEL = False

# pypdf eh so pra comprimir a nota fiscal anexada ao marcar pagamento como Pago - mesmo import
# tolerante do reportlab/openpyxl acima
try:
    from pypdf import PdfReader, PdfWriter

    PYPDF_DISPONIVEL = True
except ImportError:
    PYPDF_DISPONIVEL = False

from db import run_query, get_conn, DB_CONFIG, salvar_config

app = Flask(__name__, static_folder="static")


def _chave_secreta():
    # assina o cookie de sessao. APP_SECRET_KEY (ambiente) tem prioridade; sem ela, gera uma vez e
    # guarda em secret_key (fora do git, igual db_config.json) pra sessao sobreviver a reinicio
    chave = os.environ.get("APP_SECRET_KEY")
    if chave:
        return chave
    caminho = os.path.join(os.path.dirname(os.path.abspath(__file__)), "secret_key")
    try:
        if os.path.exists(caminho):
            with open(caminho) as arquivo:
                return arquivo.read().strip()
        chave = secrets.token_hex(32)
        with open(os.open(caminho, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600), "w") as arquivo:
            arquivo.write(chave)
        return chave
    except OSError as erro:
        # arquivo de outro dono (ex.: criado pelo container como root) - sobe com uma chave so
        # desta execucao em vez de cair; quem estiver logado entra de novo depois de reiniciar
        print(f"AVISO: nao foi possivel usar {caminho} ({erro}); usando chave de sessao temporaria. "
              "Defina APP_SECRET_KEY ou corrija o dono do arquivo.")
        return secrets.token_hex(32)


app.config.update(
    SECRET_KEY=_chave_secreta(),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    # so manda o cookie em https quando o servidor estiver atras de https de verdade
    SESSION_COOKIE_SECURE=os.environ.get("APP_COOKIE_SECURE") == "1",
    PERMANENT_SESSION_LIFETIME=datetime.timedelta(hours=12),
    # maior upload aceito (planilha SESA de 30MB + folga) - acima disso o Flask recusa (413) antes
    # de ler o corpo inteiro pra memoria
    MAX_CONTENT_LENGTH=32 * 1024 * 1024,
)

# nomes das paginas, homem organiza tribo
PAGES = [
    "index.html",
    "dashboard.html",
    "pedidos.html",
    "separacao_pedidos.html",
    "distribuicao_pedidos.html",
    "produtos.html",
    "vencidos.html",
    "estoque.html",
    "estoque_movimentacoes.html",
    "consumo.html",
    "movimentacao_estoque.html",
    "estoque_critico.html",
    "processos_aquisicao.html",
    "processos_aquisicao_favoritos.html",
    "planejamento_aquisicao.html",
    "planejamento_aquisicao_salvos.html",
    "painel_pedidos.html",
    "pagamentos.html",
    "pagamentos_favoritos.html",
    "atas_contratos.html",
    "atas_contratos_vencidos.html",
    "atas_favoritas.html",
    "cadastro.html",
    "configuracao_banco.html",
]

# paginas que aparecem no menu lateral e que um perfil de acesso pode liberar/esconder - mesma
# chave usada em ITENS_MENU (static/js/sidebar.js) pra bater o que o perfil libera com o que o
# menu desenha
PAGINAS_SISTEMA = [
    {"chave": "dashboard", "rotulo": "Dashboard"},
    {"chave": "painel_pedidos", "rotulo": "Painel de Pedidos"},
    {"chave": "pedidos", "rotulo": "Controle de Pedidos"},
    {"chave": "separacao_pedidos", "rotulo": "Separação de Pedidos"},
    {"chave": "distribuicao_pedidos", "rotulo": "Distribuição de Pedidos"},
    {"chave": "produtos", "rotulo": "Produtos"},
    {"chave": "estoque", "rotulo": "Controle de Estoque"},
    {"chave": "vencidos", "rotulo": "Produtos Vencidos"},
    {"chave": "estoque_critico", "rotulo": "Estoque Crítico"},
    {"chave": "processos_aquisicao", "rotulo": "Processos de Aquisição"},
    {"chave": "planejamento_aquisicao", "rotulo": "Planejamento de Aquisição"},
    {"chave": "atas_contratos", "rotulo": "Atas e Contratos"},
    {"chave": "pagamentos", "rotulo": "Processos de Pagamento"},
    {"chave": "cadastro", "rotulo": "Cadastro"},
]
PAGINAS_SISTEMA_CHAVES = [pagina["chave"] for pagina in PAGINAS_SISTEMA]


@app.route("/")
def home():
    # porta da caverna eh o login
    return send_from_directory("pages", "index.html")


@app.route("/pages/<path:nome>")
def pages(nome):
    # abre outras salas da caverna
    if nome in PAGES:
        return send_from_directory("pages", nome)
    return "nao achado", 404


@app.route("/static/<path:caminho>")
def estatico(caminho):
    # traz pedra e osso (css/js)
    return send_from_directory("static", caminho)


# usuario de teste que so funciona quando o banco nao conecta (ver login), pra abrir a tela de
# Configuração do Banco. sem padrao: so existe se USUARIO_TESTE e SENHA_TESTE estiverem no ambiente
USUARIO_TESTE = os.environ.get("USUARIO_TESTE")
SENHA_TESTE = os.environ.get("SENHA_TESTE")


# ---------------------------------------------------------------------------------------------
# autenticacao: o login grava a identidade num cookie de sessao assinado (SECRET_KEY). toda /api/
# exige essa sessao, e o "usuario logado" sempre sai dela - nunca do que o navegador manda
# ---------------------------------------------------------------------------------------------

# rotas de /api/ que funcionam sem sessao (a tela de login usa)
ROTAS_API_PUBLICAS = {"/api/login", "/api/logout", "/api/definir_senha"}

# rotas so de administrador (telas Cadastro e Configuração do Banco) - prefixo
PREFIXOS_API_ADMIN = (
    "/api/perfis",
    "/api/paginas_sistema",
    "/api/usuarios_sistema",
    "/api/calendario_distribuicao",
    "/api/configuracao_banco",
)


def _usuario_sessao():
    # identificacao do usuario logado (cookie de sessao) - substitui o antigo parametro
    # "usuario_logado", que o navegador podia mandar com qualquer valor
    return session.get("identificacao")


MSG_BANCO_INDISPONIVEL = (
    "O banco de dados não aceitou a conexão agora (limite de conexões atingido ou servidor fora do ar). "
    "Tente novamente em instantes."
)


@app.errorhandler(psycopg2.OperationalError)
def _erro_banco_indisponivel(erro):
    # sem isso, falha ao conectar no postgres (ex.: "too many clients already", quando outro
    # sistema esgota as conexoes do servidor) virava a pagina html de erro 500 do flask, e a tela
    # mostrava "JSON.parse: unexpected character" em vez de dizer o que aconteceu
    app.logger.error("Banco indisponível em %s: %s", request.path, str(erro).strip())
    if request.path.startswith("/api/"):
        return jsonify({"ok": False, "erro": MSG_BANCO_INDISPONIVEL, "msg": MSG_BANCO_INDISPONIVEL}), 503
    return MSG_BANCO_INDISPONIVEL, 503


@app.before_request
def _exigir_sessao():
    caminho = request.path
    if not caminho.startswith("/api/") or caminho in ROTAS_API_PUBLICAS:
        return None
    if not _usuario_sessao():
        return jsonify({"ok": False, "erro": "Sessão expirada. Entre novamente.", "msg": "Sessão expirada. Entre novamente."}), 401
    eh_rota_config = caminho.startswith("/api/configuracao_banco")
    # usuario de teste (banco fora do ar) so mexe na configuracao da conexao
    if session.get("modo_configuracao") and not eh_rota_config:
        return jsonify({"ok": False, "erro": "Acesso restrito", "msg": "Acesso restrito"}), 403
    if caminho.startswith(PREFIXOS_API_ADMIN) and not session.get("administrador"):
        return jsonify({"ok": False, "erro": "Acesso restrito a administradores", "msg": "Acesso restrito a administradores"}), 403
    return None


def _iniciar_sessao(identificacao, administrador, modo_configuracao=False):
    session.clear()
    session.permanent = True
    session["identificacao"] = identificacao
    session["administrador"] = bool(administrador)
    if modo_configuracao:
        session["modo_configuracao"] = True


@app.route("/api/logout", methods=["POST"])
def api_logout():
    session.clear()
    return jsonify({"ok": True})


# tentativas de login erradas por identificacao + ip: depois de LIMITE_TENTATIVAS_LOGIN dentro de
# JANELA_TENTATIVAS_LOGIN segundos, bloqueia ate a janela passar. em memoria (por processo)
LIMITE_TENTATIVAS_LOGIN = 5
JANELA_TENTATIVAS_LOGIN = 5 * 60
_tentativas_login = {}
_trava_tentativas_login = threading.Lock()


def _chave_tentativa(usuario):
    return (usuario.lower(), request.remote_addr or "")


def _login_bloqueado(usuario):
    agora = time.monotonic()
    with _trava_tentativas_login:
        tentativas = [t for t in _tentativas_login.get(_chave_tentativa(usuario), []) if agora - t < JANELA_TENTATIVAS_LOGIN]
        _tentativas_login[_chave_tentativa(usuario)] = tentativas
        return len(tentativas) >= LIMITE_TENTATIVAS_LOGIN


def _registrar_falha_login(usuario):
    with _trava_tentativas_login:
        _tentativas_login.setdefault(_chave_tentativa(usuario), []).append(time.monotonic())


def _limpar_falhas_login(usuario):
    with _trava_tentativas_login:
        _tentativas_login.pop(_chave_tentativa(usuario), None)


MSG_LOGIN_INVALIDO = "Usuário ou senha inválidos"


def _erro_conexao_banco():
    # None se conecta, senao a mensagem do erro - timeout curto pra tela de login nao ficar
    # pendurada esperando um host que nao responde
    try:
        conexao = psycopg2.connect(connect_timeout=5, **DB_CONFIG)
        conexao.close()
        return None
    except psycopg2.Error as erro:
        return str(erro).strip()


def _buscar_sistemausuario(identificacao):
    linhas = run_query("""
        SELECT su.sistemausuario, su.senha_hash, su.tela_padrao, sp.sistemaperfil, sp.nome AS perfil_nome, sp.administrador
        FROM sist_logistica.sistemausuario su
        LEFT JOIN sist_logistica.sistemaperfil sp ON sp.sistemaperfil = su.sistemaperfil
        WHERE su.identificacao = %s
    """, [identificacao])
    return linhas[0] if linhas else None


def _paginas_do_perfil(sistemaperfil):
    if not sistemaperfil:
        return []
    linhas = run_query(
        "SELECT pagina FROM sist_logistica.sistemaperfilpagina WHERE sistemaperfil = %s ORDER BY pagina",
        [sistemaperfil],
    )
    return [linha["pagina"] for linha in linhas]


@app.route("/api/login", methods=["POST"])
def login():
    # confere se cacador eh da tribo: identificacao tem que existir em public.usuario (dado do
    # Guardiao) E ter um perfil atribuido em sist_logistica.sistemausuario (cadastro.html) - sem
    # perfil, sem entrada, mesmo que o Guardiao reconheca o usuario
    dados = request.get_json(force=True)
    usuario = (dados.get("usuario") or "").strip()
    senha = dados.get("senha") or ""

    if _login_bloqueado(usuario):
        return jsonify({"ok": False, "msg": "Muitas tentativas. Aguarde alguns minutos e tente de novo."}), 429

    # banco fora do ar (senha errada, host/porta inexistente...) = ninguem do Guardiao consegue
    # logar, e a tela de Configuração do Banco fica presa atras do login - libera so o usuario de
    # teste (USUARIO_TESTE/SENHA_TESTE), e so pra essa tela, ate a conexao voltar
    erro_conexao = _erro_conexao_banco()
    if erro_conexao:
        if USUARIO_TESTE and SENHA_TESTE and secrets.compare_digest(usuario, USUARIO_TESTE) \
                and secrets.compare_digest(senha, SENHA_TESTE):
            _iniciar_sessao(USUARIO_TESTE, True, modo_configuracao=True)
            return jsonify({
                "ok": True,
                "usuario": "Usuário de teste (sem banco)",
                "identificacao": USUARIO_TESTE,
                "administrador": True,
                "modo_configuracao": True,
                "paginas": ["configuracao_banco"],
                "tela_padrao": "configuracao_banco",
            })
        if usuario or senha:
            _registrar_falha_login(usuario)
        return jsonify({
            "ok": False,
            "msg": "Sem conexão com o banco de dados. Entre com o usuário de teste para configurar a conexão.",
        }), 503

    # so confirma que a identificacao existe no Guardiao e pega o nome pra exibir - de proposito
    # nao olha public.usuario.expira/status/bloqueado (controle de senha/vencimento do Guardiao):
    # senha e sessao desse sistema sao 100% proprias (sist_logistica.sistemausuario), sem
    # vencimento e sem depender de nenhuma coluna/tabela de outro sistema
    sql = """
        SELECT
            u.identificacao,
            COALESCE(pes.nome, u.nome) AS nome
        FROM public.usuario u
        LEFT JOIN public.funcionario f ON f.funcionario = u.funcionario
        LEFT JOIN public.pessoafisica pf ON pf.pessoafisica = f.pessoafisica
        LEFT JOIN public.pessoa pes ON pes.pessoa = pf.pessoa
        WHERE u.identificacao = %s
    """
    linhas = run_query(sql, (usuario,))
    # usuario inexistente, sem perfil ou com senha errada dao a mesma resposta - nao revela quais
    # logins existem
    if not linhas:
        _registrar_falha_login(usuario)
        return jsonify({"ok": False, "msg": MSG_LOGIN_INVALIDO}), 401

    linha = linhas[0]
    sistemausuario = _buscar_sistemausuario(linha["identificacao"])
    if not sistemausuario or not sistemausuario["sistemaperfil"]:
        _registrar_falha_login(usuario)
        return jsonify({"ok": False, "msg": MSG_LOGIN_INVALIDO}), 401

    # usuario sem armazem em armazemfunc loga normalmente - so nao traz item nenhum nas paginas
    # que filtram por armazem (SQL_ARMAZENS_DO_USUARIO devolve zero linhas pra ele, e "IN (zero
    # linhas)" nao bate com nada), nao bloqueia o acesso em si
    eh_admin = bool(sistemausuario["administrador"])

    # primeiro acesso: ainda nao tem senha definida em sistemausuario - pede pra criar antes de
    # deixar entrar (POST /api/definir_senha)
    if not sistemausuario["senha_hash"]:
        return jsonify({"ok": False, "precisa_criar_senha": True, "identificacao": linha["identificacao"]})

    if not senha or not check_password_hash(sistemausuario["senha_hash"], senha):
        _registrar_falha_login(usuario)
        return jsonify({"ok": False, "msg": MSG_LOGIN_INVALIDO}), 401

    _limpar_falhas_login(usuario)
    _iniciar_sessao(linha["identificacao"], eh_admin)

    paginas = PAGINAS_SISTEMA_CHAVES if eh_admin else _paginas_do_perfil(sistemausuario["sistemaperfil"])

    # tela padrao (cadastro.html) decide pra onde o login manda o usuario - so vale se ainda
    # estiver dentro do que o perfil atual libera (perfil pode ter mudado desde que foi escolhida)
    tela_padrao = sistemausuario["tela_padrao"]
    if tela_padrao not in paginas:
        tela_padrao = "dashboard" if "dashboard" in paginas else (paginas[0] if paginas else None)

    # "usuario" eh o nome do funcionario pra exibir nas paginas, "identificacao" eh o login
    # (usado pra filtrar por armazem)
    return jsonify({
        "ok": True,
        "usuario": linha["nome"],
        "identificacao": linha["identificacao"],
        "administrador": eh_admin,
        "paginas": paginas,
        "tela_padrao": tela_padrao,
    })


@app.route("/api/definir_senha", methods=["POST"])
def api_definir_senha():
    # usada no primeiro acesso (sistemausuario.senha_hash ainda nulo) - so deixa definir se o
    # usuario ja tem uma linha em sistemausuario (ou seja, se um perfil ja foi atribuido a ele
    # em cadastro.html); nao cria usuario novo aqui
    dados = request.get_json(force=True)
    identificacao = (dados.get("identificacao") or "").strip()
    senha = dados.get("senha") or ""

    if not identificacao or len(senha) < 6:
        return jsonify({"ok": False, "msg": "Senha deve ter pelo menos 6 caracteres"}), 400

    # so grava se ainda NAO tem senha (primeiro acesso ou senha resetada pelo administrador) - a
    # condicao fica no proprio UPDATE pra nao abrir brecha entre conferir e gravar. sem isso,
    # qualquer um trocava a senha de qualquer usuario (inclusive administrador)
    atualizado = run_query("""
        UPDATE sist_logistica.sistemausuario
        SET senha_hash = %s, _update = now()
        WHERE identificacao = %s AND senha_hash IS NULL
        RETURNING sistemausuario
    """, [generate_password_hash(senha), identificacao])
    if not atualizado:
        return jsonify({"ok": False, "msg": "Não é possível definir senha para este usuário. Procure o administrador."}), 403

    return jsonify({"ok": True})


@app.route("/api/paginas_sistema")
def api_paginas_sistema():
    return jsonify(PAGINAS_SISTEMA)


@app.route("/api/perfis")
def api_perfis():
    perfis = run_query("""
        SELECT sistemaperfil, nome, administrador
        FROM sist_logistica.sistemaperfil
        ORDER BY nome
    """)
    for perfil in perfis:
        perfil["paginas"] = [] if perfil["administrador"] else _paginas_do_perfil(perfil["sistemaperfil"])
    return jsonify(perfis)


@app.route("/api/perfis", methods=["POST"])
def api_criar_perfil():
    dados = request.get_json(force=True)
    nome = (dados.get("nome") or "").strip()
    administrador = bool(dados.get("administrador"))
    paginas = dados.get("paginas") or []

    if not nome:
        return jsonify({"ok": False, "msg": "Informe o nome do perfil"}), 400
    if not administrador and not paginas:
        return jsonify({"ok": False, "msg": "Selecione ao menos uma página ou marque como administrador"}), 400

    try:
        linhas = run_query("""
            INSERT INTO sist_logistica.sistemaperfil (nome, administrador)
            VALUES (%s, %s)
            RETURNING sistemaperfil
        """, [nome, administrador])
        sistemaperfil = linhas[0]["sistemaperfil"]

        if not administrador:
            chaves_validas = {pagina["chave"] for pagina in PAGINAS_SISTEMA}
            for pagina in paginas:
                if pagina in chaves_validas:
                    run_query("""
                        INSERT INTO sist_logistica.sistemaperfilpagina (sistemaperfil, pagina)
                        VALUES (%s, %s)
                    """, [sistemaperfil, pagina])

        return jsonify({"ok": True, "sistemaperfil": sistemaperfil})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


@app.route("/api/perfis/<int:sistemaperfil>", methods=["PUT"])
def api_editar_perfil(sistemaperfil):
    dados = request.get_json(force=True)
    nome = (dados.get("nome") or "").strip()
    administrador = bool(dados.get("administrador"))
    paginas = dados.get("paginas") or []

    if not nome:
        return jsonify({"ok": False, "msg": "Informe o nome do perfil"}), 400
    if not administrador and not paginas:
        return jsonify({"ok": False, "msg": "Selecione ao menos uma página ou marque como administrador"}), 400

    try:
        atualizado = run_query("""
            UPDATE sist_logistica.sistemaperfil
            SET nome = %s, administrador = %s, _update = now()
            WHERE sistemaperfil = %s
            RETURNING sistemaperfil
        """, [nome, administrador, sistemaperfil])
        if not atualizado:
            return jsonify({"ok": False, "msg": "Perfil não encontrado"}), 404

        # refaz a lista de paginas do zero - mais simples que calcular diff de add/remove
        run_query("DELETE FROM sist_logistica.sistemaperfilpagina WHERE sistemaperfil = %s", [sistemaperfil])
        if not administrador:
            chaves_validas = {pagina["chave"] for pagina in PAGINAS_SISTEMA}
            for pagina in paginas:
                if pagina in chaves_validas:
                    run_query("""
                        INSERT INTO sist_logistica.sistemaperfilpagina (sistemaperfil, pagina)
                        VALUES (%s, %s)
                    """, [sistemaperfil, pagina])

        return jsonify({"ok": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


@app.route("/api/perfis/<int:sistemaperfil>", methods=["DELETE"])
def api_excluir_perfil(sistemaperfil):
    em_uso = run_query(
        "SELECT count(*) AS total FROM sist_logistica.sistemausuario WHERE sistemaperfil = %s",
        [sistemaperfil],
    )[0]["total"]
    if em_uso:
        return jsonify({"ok": False, "msg": f"Perfil em uso por {em_uso} usuário(s), não pode ser excluído"}), 400

    run_query("DELETE FROM sist_logistica.sistemaperfil WHERE sistemaperfil = %s", [sistemaperfil])
    return jsonify({"ok": True})


@app.route("/api/usuarios_sistema")
def api_usuarios_sistema():
    # lista usuarios do Guardiao (public.usuario) buscando por identificacao ou nome, trazendo
    # junto o perfil ja atribuido (se houver) - so busca com termo pra nao devolver as 2500+ linhas
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT
            u.identificacao,
            COALESCE(pes.nome, u.nome) AS nome,
            su.sistemaperfil,
            su.tela_padrao,
            sp.administrador
        FROM public.usuario u
        LEFT JOIN public.funcionario f ON f.funcionario = u.funcionario
        LEFT JOIN public.pessoafisica pf ON pf.pessoafisica = f.pessoafisica
        LEFT JOIN public.pessoa pes ON pes.pessoa = pf.pessoa
        LEFT JOIN sist_logistica.sistemausuario su ON su.identificacao = u.identificacao
        LEFT JOIN sist_logistica.sistemaperfil sp ON sp.sistemaperfil = su.sistemaperfil
        WHERE u.identificacao ILIKE %s OR COALESCE(pes.nome, u.nome) ILIKE %s
        ORDER BY nome
        LIMIT 20
    """
    termo_like = f"%{termo}%"
    return _consulta_generica(sql, [termo_like, termo_like])


@app.route("/api/usuarios_sistema", methods=["POST"])
def api_atribuir_perfil_usuario():
    # upsert: cria a linha em sistemausuario (sem senha - entra no fluxo de "primeiro acesso")
    # ou troca o perfil/tela padrao de quem ja tinha uma - cadastro.html sempre manda os dois
    # juntos (mesmo que so um tenha mudado), pra um nao pisar no outro
    dados = request.get_json(force=True)
    identificacao = (dados.get("identificacao") or "").strip()
    sistemaperfil = dados.get("sistemaperfil")
    tela_padrao = dados.get("tela_padrao") or None

    if not identificacao or not sistemaperfil:
        return jsonify({"ok": False, "msg": "Informe o usuário e o perfil"}), 400

    try:
        run_query("""
            INSERT INTO sist_logistica.sistemausuario (identificacao, sistemaperfil, tela_padrao)
            VALUES (%s, %s, %s)
            ON CONFLICT (identificacao)
            DO UPDATE SET sistemaperfil = EXCLUDED.sistemaperfil, tela_padrao = EXCLUDED.tela_padrao, _update = now()
        """, [identificacao, sistemaperfil, tela_padrao])
        return jsonify({"ok": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


@app.route("/api/usuarios_sistema/resetar_senha", methods=["POST"])
def api_resetar_senha_usuario():
    # limpa a senha (fica NULL de novo) - proximo login do usuario cai no fluxo de "primeiro
    # acesso" e pede pra ele criar uma senha nova
    dados = request.get_json(force=True)
    identificacao = (dados.get("identificacao") or "").strip()
    if not identificacao:
        return jsonify({"ok": False, "msg": "Informe o usuário"}), 400

    atualizado = run_query("""
        UPDATE sist_logistica.sistemausuario
        SET senha_hash = NULL, _update = now()
        WHERE identificacao = %s
        RETURNING sistemausuario
    """, [identificacao])
    if not atualizado:
        return jsonify({"ok": False, "msg": "Usuário sem perfil cadastrado"}), 404

    return jsonify({"ok": True})


DIAS_SEMANA_CALENDARIO = ["seg", "ter", "qua", "qui", "sex", "sab", "dom"]


@app.route("/api/calendario_distribuicao")
def api_calendario_distribuicao():
    # pro armazem central escolhido, traz TODOS os armazens que constam na tabela armazem - cada
    # um com o calendario que ja esta salvo pra esse central (tudo falso se o armazem ainda nao
    # foi configurado aqui, mesmo que esteja vinculado a outro central - cada armazem so pertence
    # a um central por vez, marcar um dia aqui transfere ele pra este central)
    armazem_central = request.args.get("armazem_central")
    if not armazem_central:
        return jsonify([])

    sql = """
        SELECT
            arm.armazem,
            pes_arm.nome,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.seg, FALSE) ELSE FALSE END AS seg,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.ter, FALSE) ELSE FALSE END AS ter,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.qua, FALSE) ELSE FALSE END AS qua,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.qui, FALSE) ELSE FALSE END AS qui,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.sex, FALSE) ELSE FALSE END AS sex,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.sab, FALSE) ELSE FALSE END AS sab,
            CASE WHEN cd.armazem_central = %s THEN COALESCE(cd.dom, FALSE) ELSE FALSE END AS dom
        FROM public.armazem arm
        JOIN public.pessoa pes_arm ON arm.pessoa = pes_arm.pessoa
        LEFT JOIN sist_logistica.calendariodistribuicao cd ON cd.armazem = arm.armazem
        ORDER BY pes_arm.nome
    """
    return _consulta_generica(sql, [armazem_central] * 7)


@app.route("/api/calendario_distribuicao", methods=["POST"])
def api_salvar_calendario_distribuicao():
    dados = request.get_json(force=True)
    armazem = dados.get("armazem")
    armazem_central = dados.get("armazem_central")
    if not armazem or not armazem_central:
        return jsonify({"ok": False, "msg": "Informe o armazém e o armazém central"}), 400

    valores = [bool(dados.get(dia)) for dia in DIAS_SEMANA_CALENDARIO]

    try:
        run_query(f"""
            INSERT INTO sist_logistica.calendariodistribuicao (armazem, armazem_central, {", ".join(DIAS_SEMANA_CALENDARIO)})
            VALUES (%s, %s, {", ".join(["%s"] * len(DIAS_SEMANA_CALENDARIO))})
            ON CONFLICT (armazem)
            DO UPDATE SET armazem_central = EXCLUDED.armazem_central,
                {", ".join(f"{dia} = EXCLUDED.{dia}" for dia in DIAS_SEMANA_CALENDARIO)}, _update = now()
        """, [armazem, armazem_central, *valores])
        return jsonify({"ok": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


# DDL de cada tabela do schema sist_logistica (tudo CREATE ... IF NOT EXISTS - rodar de novo num
# schema que ja existe nao faz nada, so completa o que faltar numa instalacao nova). Ordem importa:
# sistemaperfil antes de quem tem FK pra ela.
TABELAS_SIST_LOGISTICA = {
    "sistemaperfil": """
        CREATE TABLE IF NOT EXISTS sist_logistica.sistemaperfil (
            sistemaperfil SERIAL PRIMARY KEY,
            nome VARCHAR(80) NOT NULL UNIQUE,
            administrador BOOLEAN NOT NULL DEFAULT FALSE,
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    "sistemaperfilpagina": """
        CREATE TABLE IF NOT EXISTS sist_logistica.sistemaperfilpagina (
            sistemaperfil INTEGER NOT NULL REFERENCES sist_logistica.sistemaperfil(sistemaperfil) ON DELETE CASCADE,
            pagina VARCHAR(80) NOT NULL,
            PRIMARY KEY (sistemaperfil, pagina)
        )
    """,
    # decisao: senha sem vencimento, de proposito. NAO adicionar coluna de validade/expiracao aqui
    # nem vincular a public.usuario.expira (coluna de expiracao do Guardiao, que esse login nunca
    # consultou) ou a qualquer outra tabela - login so olha "tem senha_hash?" + confere o hash
    "sistemausuario": """
        CREATE TABLE IF NOT EXISTS sist_logistica.sistemausuario (
            sistemausuario SERIAL PRIMARY KEY,
            identificacao VARCHAR(60) NOT NULL UNIQUE,
            sistemaperfil INTEGER REFERENCES sist_logistica.sistemaperfil(sistemaperfil),
            senha_hash VARCHAR(255),
            tela_padrao VARCHAR(40),
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    "calendariodistribuicao": """
        CREATE TABLE IF NOT EXISTS sist_logistica.calendariodistribuicao (
            armazem NUMERIC PRIMARY KEY,
            armazem_central NUMERIC,
            seg BOOLEAN NOT NULL DEFAULT FALSE,
            ter BOOLEAN NOT NULL DEFAULT FALSE,
            qua BOOLEAN NOT NULL DEFAULT FALSE,
            qui BOOLEAN NOT NULL DEFAULT FALSE,
            sex BOOLEAN NOT NULL DEFAULT FALSE,
            sab BOOLEAN NOT NULL DEFAULT FALSE,
            dom BOOLEAN NOT NULL DEFAULT FALSE,
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    "armazemmovimentacao": """
        CREATE TABLE IF NOT EXISTS sist_logistica.armazemmovimentacao (
            armazemmovimentacao BIGSERIAL PRIMARY KEY,
            requisicao NUMERIC,
            requisicaoitem NUMERIC,
            saidacabecalho NUMERIC NOT NULL,
            saidaitem NUMERIC,
            tipomovimentacao NUMERIC NOT NULL,
            usuario NUMERIC NOT NULL,
            unidade NUMERIC NOT NULL DEFAULT 62438,
            status CHAR(1) NOT NULL DEFAULT 'C',
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # grupos de aquisicao da planilha CONTROLE GERAL POR ITENS (SESA) - uma aba por grupo
    "grupoaquisicao": """
        CREATE TABLE IF NOT EXISTS sist_logistica.grupoaquisicao (
            grupoaquisicao SERIAL PRIMARY KEY,
            sigla VARCHAR(20) NOT NULL UNIQUE,
            nome VARCHAR(80) NOT NULL,
            _creation TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # historico de uploads da planilha - importacao so inclui/atualiza item, nunca apaga
    "processosesaimportacao": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processosesaimportacao (
            processosesaimportacao SERIAL PRIMARY KEY,
            arquivo VARCHAR(255) NOT NULL,
            usuario VARCHAR(60),
            total_itens INTEGER NOT NULL DEFAULT 0,
            inseridos INTEGER NOT NULL DEFAULT 0,
            atualizados INTEGER NOT NULL DEFAULT 0,
            _creation TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # uma linha por linha da planilha. colunas variam um pouco de aba pra aba - o que a aba nao
    # tem fica NULL. texto livre fica TEXT porque a planilha mistura de tudo nas celulas.
    # item eh identificado entre importacoes por grupo + processo + n. item + codigo SRP (ver
    # SQL_CHAVE_ITEM_SESA); "ocorrencia" separa as poucas linhas que repetem essa chave (item ainda
    # sem codigo/numero) pela ordem em que aparecem. processosesaimportacao = ultima que mexeu no item
    "processosesaitem": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processosesaitem (
            processosesaitem BIGSERIAL PRIMARY KEY,
            processosesaimportacao INTEGER NOT NULL REFERENCES sist_logistica.processosesaimportacao(processosesaimportacao) ON DELETE CASCADE,
            grupoaquisicao INTEGER NOT NULL REFERENCES sist_logistica.grupoaquisicao(grupoaquisicao),
            aba VARCHAR(60) NOT NULL,
            linha INTEGER NOT NULL,
            ano INTEGER,
            processo TEXT,
            tipo_aquisicao TEXT,
            origem TEXT,
            plan TEXT,
            curva TEXT,
            cod_anterior TEXT,
            numero_item TEXT,
            codigo_srp TEXT,
            descricao TEXT,
            apresentacao TEXT,
            grau_prioridade TEXT,
            classificacao TEXT,
            status TEXT,
            etapa TEXT,
            observacoes TEXT,
            data_recebimento_setorial DATE,
            dias_setorial INTEGER,
            data_movimentacao DATE,
            dias_movimentacao INTEGER,
            responsavel TEXT,
            pregao TEXT,
            ata TEXT,
            vigencia TEXT,
            data_abertura DATE,
            data_certame DATE,
            data_homologacao DATE,
            data_atualizacao TIMESTAMP,
            carta_solidariedade TEXT,
            ultima_area TEXT,
            dias_ultima_area INTEGER,
            obs_recursos TEXT,
            ocorrencia INTEGER NOT NULL DEFAULT 1,
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # item da planilha SESA vai pra lista "Processos Hospital" sozinho quando o codigo SRP bate com
    # o cod. seplag de algum produto - aqui fica o ajuste manual (botao Incluir = 'I', Remover = 'R')
    # que passa por cima disso. chave eh processo + codigo SRP (e nao o id do item) pra sobreviver
    # a reimportacao da planilha
    "processohospitalajuste": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processohospitalajuste (
            processo TEXT NOT NULL,
            codigo_srp TEXT NOT NULL DEFAULT '',
            acao CHAR(1) NOT NULL CHECK (acao IN ('I', 'R')),
            usuario VARCHAR(60),
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now(),
            PRIMARY KEY (processo, codigo_srp)
        )
    """,
    # processo cadastrado a mao na lista "Processos Hospital" (fora da planilha SESA - reimportar a
    # planilha nao mexe aqui)
    "processohospitalmanual": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processohospitalmanual (
            processohospitalmanual SERIAL PRIMARY KEY,
            processo TEXT NOT NULL UNIQUE,
            grupoaquisicao INTEGER NOT NULL REFERENCES sist_logistica.grupoaquisicao(grupoaquisicao),
            tipo_aquisicao TEXT,
            status TEXT,
            etapa TEXT,
            data_abertura DATE,
            usuario VARCHAR(60),
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # itens do processo manual - codigo_srp/descricao/apresentacao copiados do produto na hora de
    # incluir (mesmo formato dos itens da planilha, pra cair igual na listagem)
    "processohospitalmanualitem": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processohospitalmanualitem (
            processohospitalmanualitem SERIAL PRIMARY KEY,
            processohospitalmanual INTEGER NOT NULL REFERENCES sist_logistica.processohospitalmanual(processohospitalmanual) ON DELETE CASCADE,
            numero_item TEXT NOT NULL,
            produto NUMERIC NOT NULL,
            codigo_srp TEXT,
            descricao TEXT,
            apresentacao TEXT,
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            UNIQUE (processohospitalmanual, produto)
        )
    """,
    # dados de processo da planilha SESA editados na tela (botao Editar da lista Hospital) - por cima
    # do que veio da planilha, por numero de processo, pra sobreviver a reimportacao. guarda o
    # conjunto inteiro de campos (campo vazio aqui = vazio na tela, nao "usa o da planilha")
    "processohospitaledicao": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processohospitaledicao (
            processo TEXT PRIMARY KEY,
            tipo_aquisicao TEXT,
            status TEXT,
            etapa TEXT,
            pregao TEXT,
            ata TEXT,
            vigencia TEXT,
            data_abertura DATE,
            usuario VARCHAR(60),
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # listas da tela Processos de Pagamento (pagamentos.html) - semeadas por _seed_listas_pagamento
    "tipoaquisicaopagamento": """
        CREATE TABLE IF NOT EXISTS sist_logistica.tipoaquisicaopagamento (
            tipoaquisicaopagamento SERIAL PRIMARY KEY,
            nome VARCHAR(80) NOT NULL UNIQUE,
            _creation TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    "areavinculada": """
        CREATE TABLE IF NOT EXISTS sist_logistica.areavinculada (
            areavinculada SERIAL PRIMARY KEY,
            nome VARCHAR(80) NOT NULL UNIQUE,
            _creation TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # campos preenchidos na tela pra cada ordem de compra do Guardiao (public.pedidodestaque - uma
    # linha por produto destacado). situacao_final: 'P' pago, 'C' cancelado, NULL = em aberto
    # (empenhado se tem numero de empenho, senao a empenhar)
    "processopagamento": """
        CREATE TABLE IF NOT EXISTS sist_logistica.processopagamento (
            pedidodestaque NUMERIC PRIMARY KEY,
            tipoaquisicaopagamento INTEGER REFERENCES sist_logistica.tipoaquisicaopagamento(tipoaquisicaopagamento),
            areavinculada INTEGER REFERENCES sist_logistica.areavinculada(areavinculada),
            numero_processo TEXT,
            prioridade SMALLINT CHECK (prioridade BETWEEN 1 AND 3),
            numero_empenho TEXT,
            data_envio_empenho DATE,
            situacao_final CHAR(1) CHECK (situacao_final IN ('P', 'C')),
            -- utilizacao (botao Utilizacao): paciente do integra_local, data e internacao da data
            isn_paciente NUMERIC,
            num_prontuario TEXT,
            data_utilizacao DATE,
            isn_internacao NUMERIC,
            usuario VARCHAR(60),
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    # planejamento salvo (botao Salvar de planejamento_aquisicao.html) - numero e unico (gerado
    # "NN/ano" quando o usuario deixa em branco). o rascunho em andamento (enquanto o usuario
    # navega entre paginas) fica no localStorage do navegador, nao aqui - isso aqui e so o
    # planejamento que o usuario decidiu guardar de verdade
    "planejamentoaquisicao": """
        CREATE TABLE IF NOT EXISTS sist_logistica.planejamentoaquisicao (
            planejamentoaquisicao SERIAL PRIMARY KEY,
            numero TEXT NOT NULL UNIQUE,
            identificacao VARCHAR(60) NOT NULL,
            _creation TIMESTAMP NOT NULL DEFAULT now(),
            _update TIMESTAMP NOT NULL DEFAULT now()
        )
    """,
    "planejamentoaquisicaoitem": """
        CREATE TABLE IF NOT EXISTS sist_logistica.planejamentoaquisicaoitem (
            planejamentoaquisicaoitem SERIAL PRIMARY KEY,
            planejamentoaquisicao INTEGER NOT NULL
                REFERENCES sist_logistica.planejamentoaquisicao(planejamentoaquisicao) ON DELETE CASCADE,
            produto NUMERIC NOT NULL,
            quantidade NUMERIC NOT NULL,
            valor_unitario NUMERIC NOT NULL
        )
    """,
}

# indices extras (fora das PK/UNIQUE que ja saem junto com o CREATE TABLE acima)
INDICES_SIST_LOGISTICA = [
    "CREATE INDEX IF NOT EXISTS idx_armazemmov_saidacabecalho ON sist_logistica.armazemmovimentacao (saidacabecalho)",
    "CREATE INDEX IF NOT EXISTS idx_armazemmov_saidaitem ON sist_logistica.armazemmovimentacao (saidaitem)",
    "CREATE INDEX IF NOT EXISTS idx_armazemmov_usuario ON sist_logistica.armazemmovimentacao (usuario)",
    "CREATE INDEX IF NOT EXISTS idx_processosesaitem_grupo ON sist_logistica.processosesaitem (grupoaquisicao)",
    "CREATE INDEX IF NOT EXISTS idx_processosesaitem_processo ON sist_logistica.processosesaitem (processo)",
    "CREATE INDEX IF NOT EXISTS idx_processosesaitem_codigo_srp ON sist_logistica.processosesaitem (codigo_srp)",
]

# perfis de acesso de hoje (cadastro.html) - vira a carga inicial de um banco novo, pra nao
# comecar do zero toda vez que o schema sist_logistica eh criado numa instalacao nova
PERFIS_PADRAO = [
    {"nome": "Administrador", "administrador": True, "paginas": []},
    {"nome": "Estoquista", "administrador": False, "paginas": ["dashboard", "estoque", "produtos", "vencidos"]},
    {"nome": "Separador", "administrador": False, "paginas": ["separacao_pedidos"]},
    {"nome": "Distribuidor", "administrador": False, "paginas": ["distribuicao_pedidos"]},
    {"nome": "Administrativo", "administrador": False, "paginas": ["atas_contratos", "estoque", "pedidos", "produtos", "vencidos"]},
    {
        "nome": "Supervisor",
        "administrador": False,
        "paginas": [
            "estoque_critico", "atas_contratos", "dashboard", "distribuicao_pedidos", "estoque",
            "pagamentos", "painel_pedidos", "pedidos", "planejamento_aquisicao", "processos_aquisicao", "produtos",
            "separacao_pedidos", "vencidos",
        ],
    },
]


def _schema_sist_logistica_existe():
    linhas = run_query("SELECT 1 FROM information_schema.schemata WHERE schema_name = 'sist_logistica'")
    return bool(linhas)


@app.route("/api/configuracao_banco")
def api_configuracao_banco():
    conexao = {
        "host": DB_CONFIG["host"],
        "port": DB_CONFIG["port"],
        "dbname": DB_CONFIG["dbname"],
        "user": DB_CONFIG["user"],
    }
    # sem conexao devolve so os dados da conexao + o erro, pra tela conseguir editar e testar
    erro_conexao = _erro_conexao_banco()
    if erro_conexao:
        return jsonify({"conexao": conexao, "erro_conexao": erro_conexao})

    schema_existe = _schema_sist_logistica_existe()
    tabelas = []
    for nome in TABELAS_SIST_LOGISTICA:
        if schema_existe:
            linhas = run_query(
                "SELECT 1 FROM information_schema.tables WHERE table_schema = 'sist_logistica' AND table_name = %s",
                [nome],
            )
            existe = bool(linhas)
        else:
            existe = False
        tabelas.append({"nome": nome, "existe": existe})

    # schema/tabelas prontos mas ninguem vinculado a um perfil ainda = ninguem consegue logar -
    # acontece logo depois de criar o schema num banco novo (sistemaperfil vem semeado, mas
    # sistemausuario comeca vazio - ver /api/configuracao_banco/criar_admin_inicial)
    tem_usuario = False
    if schema_existe and all(tabela["existe"] for tabela in tabelas):
        linhas = run_query("SELECT 1 FROM sist_logistica.sistemausuario LIMIT 1")
        tem_usuario = bool(linhas)

    return jsonify({
        "conexao": conexao,
        "schema_existe": schema_existe,
        "tabelas": tabelas,
        "tem_usuario": tem_usuario,
    })


@app.route("/api/configuracao_banco", methods=["PUT"])
def api_editar_configuracao_banco():
    dados = request.get_json(force=True)
    host = (dados.get("host") or "").strip()
    porta = dados.get("port")
    dbname = (dados.get("dbname") or "").strip()
    usuario = (dados.get("user") or "").strip()
    senha = dados.get("password") or ""

    if not host or not porta or not dbname or not usuario:
        return jsonify({"ok": False, "msg": "Preencha host, porta, banco e usuário"}), 400

    try:
        porta = int(porta)
    except (TypeError, ValueError):
        return jsonify({"ok": False, "msg": "Porta inválida"}), 400

    novo_config = {"host": host, "port": porta, "dbname": dbname, "user": usuario}
    # senha em branco mantem a atual so se o servidor e o usuario continuam os mesmos (ex.: trocar
    # so o nome do banco) - apontar pra outro host com a senha antiga mandaria essa senha pra ele
    mesmo_servidor = (host, porta, usuario) == (DB_CONFIG.get("host"), DB_CONFIG.get("port"), DB_CONFIG.get("user"))
    if not senha and not mesmo_servidor:
        return jsonify({"ok": False, "msg": "Informe a senha ao trocar host, porta ou usuário"}), 400
    novo_config["password"] = senha if senha else DB_CONFIG["password"]

    salvar_config(novo_config)
    return jsonify({"ok": True})


@app.route("/api/configuracao_banco/testar_conexao", methods=["POST"])
def api_testar_conexao_banco():
    # testa a config JA SALVA (DB_CONFIG) - pra testar valores novos, salva primeiro (editar e so
    # escrever num arquivo local, nao tem nada de destrutivo em testar antes de ter certeza)
    try:
        conexao = psycopg2.connect(connect_timeout=5, **DB_CONFIG)
        conexao.close()
        return jsonify({"ok": True, "msg": "Conexão bem-sucedida"})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 200


def _seed_perfis_padrao():
    # so semeia num banco novo (sistemaperfil vazio) - se ja tem perfil cadastrado nao mexe, pra
    # nao tentar duplicar nome (tem UNIQUE em sistemaperfil.nome) num banco que ja esta em uso
    total = run_query("SELECT count(*) AS total FROM sist_logistica.sistemaperfil")[0]["total"]
    if total:
        return

    for perfil in PERFIS_PADRAO:
        linhas = run_query("""
            INSERT INTO sist_logistica.sistemaperfil (nome, administrador)
            VALUES (%s, %s)
            RETURNING sistemaperfil
        """, [perfil["nome"], perfil["administrador"]])
        sistemaperfil = linhas[0]["sistemaperfil"]
        for pagina in perfil["paginas"]:
            run_query("""
                INSERT INTO sist_logistica.sistemaperfilpagina (sistemaperfil, pagina)
                VALUES (%s, %s)
            """, [sistemaperfil, pagina])


# sigla do comeco do nome da aba -> nome do grupo (o resto do nome da aba, tipo "2024-2026", eh ignorado)
GRUPOS_AQUISICAO = {
    "MED": "Medicamento",
    "MMH": "MMH",
    "OPME": "OPME",
    "ODONTO": "Odontologia",
    "NUT": "Nutrição",
    "GASES": "Gases Medicinais",
    "LAB": "Laboratório",
    "EQUIP": "Equipamentos",
    "SERV": "Serviço",
}


def _seed_grupos_aquisicao():
    for sigla, nome in GRUPOS_AQUISICAO.items():
        run_query("""
            INSERT INTO sist_logistica.grupoaquisicao (sigla, nome)
            VALUES (%s, %s)
            ON CONFLICT (sigla) DO UPDATE SET nome = EXCLUDED.nome
        """, [sigla, nome])


def _migrar_chave_aquisicoes():
    # a pagina "aquisicoes" virou "estoque_critico" - passa perfis e tela padrao ja gravados pra
    # chave nova (idempotente, roda no start e ao criar o schema)
    run_query("""
        INSERT INTO sist_logistica.sistemaperfilpagina (sistemaperfil, pagina)
        SELECT sistemaperfil, 'estoque_critico' FROM sist_logistica.sistemaperfilpagina WHERE pagina = 'aquisicoes'
        ON CONFLICT DO NOTHING
    """)
    run_query("DELETE FROM sist_logistica.sistemaperfilpagina WHERE pagina = 'aquisicoes'")
    run_query("UPDATE sist_logistica.sistemausuario SET tela_padrao = 'estoque_critico' WHERE tela_padrao = 'aquisicoes'")


@app.route("/api/configuracao_banco/criar_schema", methods=["POST"])
def api_criar_schema_sist_logistica():
    try:
        run_query("CREATE SCHEMA IF NOT EXISTS sist_logistica")
        for ddl in TABELAS_SIST_LOGISTICA.values():
            run_query(ddl)
        _migrar_processosesaitem()
        for ddl in INDICES_SIST_LOGISTICA:
            run_query(ddl)
        _seed_perfis_padrao()
        _seed_grupos_aquisicao()
        _seed_listas_pagamento()
        _migrar_chave_aquisicoes()
        return jsonify({"ok": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


@app.route("/api/configuracao_banco/criar_admin_inicial", methods=["POST"])
def api_criar_admin_inicial():
    # vincula o primeiro usuario administrador num banco novo - so deixa rodar enquanto
    # sistemausuario estiver vazio, pra nao virar um jeito de qualquer um se promover a admin
    # depois que o sistema ja esta em uso
    em_uso = run_query("SELECT 1 FROM sist_logistica.sistemausuario LIMIT 1")
    if em_uso:
        return jsonify({"ok": False, "msg": "Já existe usuário cadastrado neste banco, use a tela de Cadastro."}), 400

    dados = request.get_json(force=True)
    identificacao = (dados.get("identificacao") or "").strip()
    if not identificacao:
        return jsonify({"ok": False, "msg": "Informe o usuário"}), 400

    existe = run_query("SELECT 1 FROM public.usuario WHERE identificacao = %s", [identificacao])
    if not existe:
        return jsonify({"ok": False, "msg": "Usuário não encontrado em public.usuario"}), 404

    perfil_admin = run_query("SELECT sistemaperfil FROM sist_logistica.sistemaperfil WHERE administrador = TRUE LIMIT 1")
    if not perfil_admin:
        return jsonify({"ok": False, "msg": "Nenhum perfil administrador cadastrado ainda"}), 400

    run_query(
        "INSERT INTO sist_logistica.sistemausuario (identificacao, sistemaperfil) VALUES (%s, %s)",
        [identificacao, perfil_admin[0]["sistemaperfil"]],
    )
    return jsonify({"ok": True})


# assinatura de arquivo PNG (primeiros 8 bytes) - confere que o conteudo enviado eh mesmo um PNG,
# nao so que o nome do arquivo termina em .png
ASSINATURA_PNG = b"\x89PNG\r\n\x1a\n"
TAMANHO_MAXIMO_LOGO = 2 * 1024 * 1024


@app.route("/api/configuracao_banco/logo", methods=["POST"])
def api_alterar_logo():
    # todas as paginas apontam pra /static/logo_insystem.png (nome fixo) - trocar o arquivo nesse
    # caminho atualiza a logo em todo o sistema de uma vez, sem mexer em nenhuma pagina. so aceita
    # PNG (mesmo formato do arquivo atual) pra nao ter descompasso entre extensao e conteudo real
    arquivo = request.files.get("logo")
    if not arquivo or not arquivo.filename:
        return jsonify({"ok": False, "msg": "Selecione um arquivo"}), 400

    conteudo = arquivo.read()
    if len(conteudo) > TAMANHO_MAXIMO_LOGO:
        return jsonify({"ok": False, "msg": "Arquivo muito grande (máximo 2MB)"}), 400
    if not conteudo.startswith(ASSINATURA_PNG):
        return jsonify({"ok": False, "msg": "Envie um arquivo PNG válido"}), 400

    caminho_destino = os.path.join(app.static_folder, "logo_insystem.png")
    with open(caminho_destino, "wb") as destino:
        destino.write(conteudo)

    return jsonify({"ok": True})


def _consulta_generica(sql, params=None):
    # busca dado e nao briga
    try:
        return jsonify(run_query(sql, params))
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


# armazens que o usuario logado pode ver: usuario.funcionario -> funcionario.funcionario -> armazemfunc.funcionario
# (funcionario.usuario NAO serve pra isso - eh so a coluna de auditoria "quem criou o registro")
SQL_ARMAZENS_DO_USUARIO = """
    SELECT af.armazem
    FROM public.usuario u
    JOIN public.funcionario f ON f.funcionario = u.funcionario
    JOIN public.armazemfunc af ON af.funcionario = f.funcionario
    WHERE u.identificacao = %s
"""


def _usuario_eh_administrador(usuario_logado):
    if not usuario_logado:
        return False
    linhas = run_query("""
        SELECT sp.administrador
        FROM sist_logistica.sistemausuario su
        JOIN sist_logistica.sistemaperfil sp ON sp.sistemaperfil = su.sistemaperfil
        WHERE su.identificacao = %s
    """, [usuario_logado])
    return bool(linhas and linhas[0]["administrador"])


# perfis que, mesmo sem ser administrador (nao ganham acesso as paginas/telas de admin), devem
# enxergar todos os armazens sem a restricao de armazemfunc - Compras e Contratos lidam com
# contrato/ata de todos os armazens no dia a dia, diferente dos perfis operacionais (estoquista,
# separador, distribuidor etc.) que so devem ver o(s) armazem(ns) deles
PERFIS_SEM_RESTRICAO_ARMAZEM = {"Compras", "Contratos"}


def _usuario_sem_restricao_armazem(usuario_logado):
    if not usuario_logado:
        return False
    linhas = run_query("""
        SELECT sp.administrador, sp.nome
        FROM sist_logistica.sistemausuario su
        JOIN sist_logistica.sistemaperfil sp ON sp.sistemaperfil = su.sistemaperfil
        WHERE su.identificacao = %s
    """, [usuario_logado])
    if not linhas:
        return False
    linha = linhas[0]
    return bool(linha["administrador"]) or linha["nome"] in PERFIS_SEM_RESTRICAO_ARMAZEM


def _usuario_para_filtro_armazem(usuario_logado):
    # quem tem perfil administrador ou um dos PERFIS_SEM_RESTRICAO_ARMAZEM enxerga tudo, sem
    # restricao de armazem
    if not usuario_logado or _usuario_sem_restricao_armazem(usuario_logado):
        return None
    return usuario_logado


def _fragmento_filtro_armazem(alias_coluna, usuario_logado, armazem_nome):
    # monta "AND coluna IN (...)" pros dois filtros de armazem que convivem nessas telas: o
    # implicito do usuario logado (SQL_ARMAZENS_DO_USUARIO) e a selecao manual no campo Armazém
    # (so aparece pra administrador ou usuario com mais de um armazem - ver /api/usuario_armazens)
    fragmentos = []
    params = []
    if usuario_logado:
        fragmentos.append(f"{alias_coluna} IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)
    if armazem_nome:
        fragmentos.append(f"""{alias_coluna} IN (
            SELECT arm_filtro.armazem FROM public.armazem arm_filtro
            JOIN public.pessoa pes_filtro ON pes_filtro.pessoa = arm_filtro.pessoa
            WHERE pes_filtro.nome = %s
        )""")
        params.append(armazem_nome)
    fragmento = ("AND " + " AND ".join(fragmentos)) if fragmentos else ""
    return fragmento, params


@app.route("/api/usuario_armazens")
def api_usuario_armazens():
    # armazens que o usuario logado tem em armazemfunc - usado pra decidir se mostra o campo de
    # filtro de armazem (administrador ou mais de um armazem) e pra popular as opcoes dele
    usuario_logado = _usuario_sessao()
    if not usuario_logado:
        return jsonify([])

    sql = """
        SELECT DISTINCT pes_arm.nome
        FROM public.usuario u
        JOIN public.funcionario f ON f.funcionario = u.funcionario
        JOIN public.armazemfunc af ON af.funcionario = f.funcionario
        JOIN public.armazem arm ON arm.armazem = af.armazem
        JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        WHERE u.identificacao = %s
        ORDER BY pes_arm.nome
    """
    return _consulta_generica(sql, [usuario_logado])


def _resolver_usuario_id(identificacao):
    # identificacao (login) -> usuario.usuario (id numerico), usado nos inserts de armazemmovimentacao
    if not identificacao:
        return None
    linhas = run_query("SELECT usuario FROM public.usuario WHERE identificacao = %s", [identificacao])
    return linhas[0]["usuario"] if linhas else None


# tipos de movimentacao fixos da tabela armazemmovimentacao (ja existem na tipomovimentacao real)
TIPOMOV_SEPARACAO = 51743657
TIPOMOV_DISTRIBUICAO = 51743658
UNIDADE_PADRAO = 62438

# ponto de ressuprimento: em vez de usar a coluna estoquearmazem.pontoressuprimento (parametro
# antigo), calcula a partir do estoqueminimo (que agora representa 30 dias de consumo -
# estoqueminimo/30 eh o consumo diario implicito) projetado pra 180 dias. "configurado"
# passa a significar estoqueminimo > 0 (so existe ponto calculado onde tem minimo definido)
SQL_PONTO_RESSUPRIMENTO_180D = "ROUND(ea.estoqueminimo / 30 * 180, 2)"

# produto tem ata ou contrato vigente (a propria linha com datafim >= hoje, mesma regra de
# SQL_PEDIDO_VIGENTE - saldo do abastecimento e botao Ata/Contrato). correlacionado por
# p.produto, entao so funciona dentro de uma query que ja tenha "produto p" no escopo - usado pra
# sinalizar produto do Hospital sem ata/contrato em estoque.html/estoque_critico.html
SQL_PRODUTO_TEM_CONTRATO_VALIDO = """
    EXISTS (
        SELECT 1 FROM public.pedidoitem pi_ctr
        JOIN public.pedidocabecalho pc_ctr ON pc_ctr.pedidocabecalho = pi_ctr.pedidocabecalho
        WHERE pi_ctr.produto = p.produto
        AND pc_ctr.datafim >= CURRENT_DATE
    )
"""

# distribuicao nao trava num pedido so por vez feito a separacao - o usuario pode acumular ate 10
# pedidos reivindicados (em andamento) simultaneamente
LIMITE_DISTRIBUICAO_USUARIO = 10

# ao reivindicar (selecionar pra separacao/distribuicao), grava uma linha por item do pedido de uma
# vez so, com _creation = momento da selecao. _creation e _update saem iguais nesse insert (mesmo
# now() da transacao); concluir so atualiza _update, preservando _creation - por isso
# "_creation = _update" quer dizer "ainda em andamento" e "_creation <> _update" quer dizer "ja concluido"
SQL_PEDIDO_RECLAMADO = """
    EXISTS (
        SELECT 1 FROM sist_logistica.armazemmovimentacao am
        WHERE am.saidacabecalho = sc.saidacabecalho
        AND am.tipomovimentacao = {tipomov}
    )
""".format(tipomov=TIPOMOV_SEPARACAO)

# separacao concluida (_creation <> _update) eh o que libera o pedido pra aparecer em "pedidos
# para distribuicao" - nao precisa mais de uma linha marcadora separada pra isso
SQL_SEPARACAO_CONCLUIDA = """
    EXISTS (
        SELECT 1 FROM sist_logistica.armazemmovimentacao am
        WHERE am.saidacabecalho = sc.saidacabecalho
        AND am.tipomovimentacao = {tipomov}
        AND am._creation <> am._update
    )
""".format(tipomov=TIPOMOV_SEPARACAO)

SQL_DISTRIBUICAO_RECLAMADA = """
    EXISTS (
        SELECT 1 FROM sist_logistica.armazemmovimentacao am
        WHERE am.saidacabecalho = sc.saidacabecalho
        AND am.tipomovimentacao = {tipomov}
    )
""".format(tipomov=TIPOMOV_DISTRIBUICAO)

SQL_DISTRIBUICAO_CONCLUIDA = """
    EXISTS (
        SELECT 1 FROM sist_logistica.armazemmovimentacao am
        WHERE am.saidacabecalho = sc.saidacabecalho
        AND am.tipomovimentacao = {tipomov}
        AND am._creation <> am._update
    )
""".format(tipomov=TIPOMOV_DISTRIBUICAO)


@app.route("/api/armazens")
def api_armazens():
    # so tipo C (central/consumo) - usado pelos filtros de produtos/estoque e pelo dropdown de
    # armazem central do calendario de distribuicao
    sql = """
        SELECT arm.armazem, pes_arm.nome
        FROM public.armazem arm
        JOIN public.pessoa pes_arm ON arm.pessoa = pes_arm.pessoa
        WHERE arm.tipoarmazem = 'C'
        ORDER BY pes_arm.nome
    """
    return _consulta_generica(sql)


@app.route("/api/vencidos_armazens")
def api_vencidos_armazens():
    # armazens que tem pelo menos um produto vencido com estoque > 0 - usado pra popular o filtro
    # de armazem em vencidos.html (em vez da lista cheia de armazens, so quem realmente tem
    # produto vencido). restrito aos armazens do usuario logado quando ele nao eh administrador
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    condicoes = ["l.validade < CURRENT_DATE", "e.quantidade > 0"]
    params = []
    if usuario_logado:
        condicoes.append(f"arm.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)
    where = " AND ".join(condicoes)

    sql = f"""
        SELECT DISTINCT arm.armazem, COALESCE(pes.nome, arm.sigla) AS nome
        FROM public.lote l
        JOIN public.estoque e ON e.lote = l.lote
        JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        WHERE {where}
        ORDER BY nome
    """
    return _consulta_generica(sql, params)


@app.route("/api/estoque_armazens")
def api_estoque_armazens():
    # armazens de qualquer tipo que tem pelo menos um produto com estoque > 0 - usado pra popular
    # o filtro de armazem em estoque.html (em vez da lista cheia de armazens, so quem realmente
    # tem estoque). restrito aos armazens do usuario logado quando ele nao eh administrador
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    condicoes = ["e.quantidade > 0"]
    params = []
    if usuario_logado:
        condicoes.append(f"arm.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)
    where = " AND ".join(condicoes)

    sql = f"""
        SELECT DISTINCT arm.armazem, COALESCE(pes.nome, arm.sigla) AS nome
        FROM public.estoque e
        JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        WHERE {where}
        ORDER BY nome
    """
    return _consulta_generica(sql, params)


@app.route("/api/estoque_critico_armazens")
def api_estoque_critico_armazens():
    # armazens tipo C que tem pelo menos um produto com o limite escolhido (tipo_alerta)
    # insuficiente - usado pra popular o filtro de armazem em estoque_critico.html (em vez da lista
    # cheia de armazens tipo C, so quem realmente tem produto na lista). mesmo criterio
    # "insuficiente" (e o mesmo default) de /api/estoque_critico. restrito aos armazens do usuario
    # logado quando ele nao eh administrador
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    limite_alerta_por_tipo = {
        "minimo": "ea.estoqueminimo",
        "seguranca": "ea.estoqueseguranca",
        "ressuprimento": SQL_PONTO_RESSUPRIMENTO_180D,
    }
    limite_alerta = limite_alerta_por_tipo.get(request.args.get("tipo_alerta"), SQL_PONTO_RESSUPRIMENTO_180D)

    condicoes = ["arm.tipoarmazem = 'C'", "ea.estoqueminimo > 0", f"ea.quantidade < {limite_alerta}"]
    params = []
    if usuario_logado:
        condicoes.append(f"arm.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)
    where = " AND ".join(condicoes)

    sql = f"""
        SELECT DISTINCT arm.armazem, COALESCE(pes.nome, arm.sigla) AS nome
        FROM public.estoquearmazem ea
        JOIN public.armazem arm ON arm.armazem = ea.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        WHERE {where}
        ORDER BY nome
    """
    return _consulta_generica(sql, params)


@app.route("/api/unidades")
def api_unidades():
    sql = """
        SELECT pes_rqt.nome
        FROM public.requisitante rqt
        JOIN public.pessoa pes_rqt ON rqt.pessoa = pes_rqt.pessoa
        ORDER BY pes_rqt.nome
    """
    return _consulta_generica(sql)


@app.route("/api/pedidos_novos")
def api_pedidos_novos():
    # requisicoes puras, do mais antigo pro mais novo (contrario da leitura padrao das outras
    # secoes) - se ninguem filtrar data, comeca em 01-10-2026 (janela util de dado real de teste)
    numero = request.args.get("numero")
    data_inicio = request.args.get("data_inicio") or "2026-10-01"
    data_fim = request.args.get("data_fim")
    armazem = request.args.get("armazem")
    setor = request.args.get("setor")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())

    # so entra em "novos pedidos" quem ainda nao foi tocado - se algum item da requisicao ja virou
    # saida (saidaitem), o pedido ja esta em processamento e passa a aparecer em "pedidos a separar"
    # NOT EXISTS aninhado (ri correlacionado por requisicao, depois EXISTS em si por requisicaoitem)
    # deixa o Postgres varrer so os itens das requisicoes filtradas em vez do par ri/si inteiro
    # sc.data/rq.data sao timestamp - comparar direto (sem ::date) deixa a condicao sargable, o
    # postgres consegue usar indice na coluna; ::date embrulha a coluna numa funcao e obriga
    # scan completo. limite superior vira "< dia seguinte" pra manter a mesma semantica de ::date <=
    condicoes = [
        "rq.data >= %s",
        """NOT EXISTS (
            SELECT 1 FROM public.requisicaoitem ri
            WHERE ri.requisicao = rq.requisicao
            AND EXISTS (SELECT 1 FROM public.saidaitem si WHERE si.requisicaoitem = ri.requisicaoitem)
        )""",
    ]
    params = [data_inicio]

    if numero:
        condicoes.append("rq.requisicao = %s")
        params.append(numero)
    if data_fim:
        condicoes.append("rq.data < (%s::date + INTERVAL '1 day')")
        params.append(data_fim)
    if armazem:
        condicoes.append("pes_arm.nome = %s")
        params.append(armazem)
    if setor:
        condicoes.append("pes_rqt.nome = %s")
        params.append(setor)
    if usuario_logado:
        condicoes.append(f"rq.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}"

    sql = f"""
        SELECT
            rq.requisicao AS "N. do Pedido",
            pes_rqt.nome AS "Requisitante",
            (CASE EXTRACT(DOW FROM rq.data)
                WHEN 0 THEN 'Dom'
                WHEN 1 THEN 'Seg'
                WHEN 2 THEN 'Ter'
                WHEN 3 THEN 'Qua'
                WHEN 4 THEN 'Qui'
                WHEN 5 THEN 'Sex'
                WHEN 6 THEN 'Sáb'
            END || ', ' || to_char(rq.data, 'DD/MM/YY HH24:MI')) AS "Dt. da Requisição",
            CASE
                WHEN arm_rqt.armazem IS NULL THEN NULL
                ELSE COALESCE(
                    CASE EXTRACT(DOW FROM rq.data)
                        WHEN 0 THEN arm_rqt.dom
                        WHEN 1 THEN arm_rqt.seg
                        WHEN 2 THEN arm_rqt.ter
                        WHEN 3 THEN arm_rqt.qua
                        WHEN 4 THEN arm_rqt.qui
                        WHEN 5 THEN arm_rqt.sex
                        WHEN 6 THEN arm_rqt.sab
                    END, FALSE)
            END AS confere_calendario
        FROM public.requisicao rq
        JOIN public.requisitante rqt ON rq.requisitante = rqt.requisitante
        JOIN public.pessoa pes_rqt ON rqt.pessoa = pes_rqt.pessoa
        LEFT JOIN public.armazem arm ON rq.armazem = arm.armazem
        LEFT JOIN public.pessoa pes_arm ON arm.pessoa = pes_arm.pessoa
        -- conferencia requisitante x armazem: mesma pessoa.nome liga o requisitante a um
        -- armazem homonimo (ex.: requisitante "BRONCOSCOPIA" e armazem "BRONCOSCOPIA") - dai
        -- da pra checar se o calendario de distribuicao daquele armazem libera o dia do pedido.
        -- nome por si so nao eh unico na tabela pessoa inteira, entao o cruzamento parte so dos
        -- nomes de armazem (esses sim sao unicos, ja conferido) pra nao duplicar linha de pedido
        LEFT JOIN (
            SELECT pes_a.nome, arm_a.armazem, cd_a.seg, cd_a.ter, cd_a.qua, cd_a.qui, cd_a.sex, cd_a.sab, cd_a.dom
            FROM public.armazem arm_a
            JOIN public.pessoa pes_a ON pes_a.pessoa = arm_a.pessoa
            LEFT JOIN sist_logistica.calendariodistribuicao cd_a ON cd_a.armazem = arm_a.armazem
        ) arm_rqt ON arm_rqt.nome = pes_rqt.nome
        {where}
        ORDER BY rq.data ASC
    """
    return _consulta_generica(sql, params)


def _consulta_pedidos(numero=None, data_inicio=None, data_fim=None, armazem=None, setor=None, usuario_logado=None, condicoes_base=None, apenas_contagem=False):
    # pedidos a separar vem da saidacabecalho - numero do pedido = sc.saidacabecalho, requisitante
    # = pes.nome (campo pessoa da saidacabecalho), tipo de movimentacao = tipomovimentacao.descricao
    # status 'E' (estornado/cancelado) nao aparece aqui - esses vao pra lista de finalizados
    # condicoes_base troca o filtro padrao (pedidos ainda nao reivindicados pra separacao) por
    # outro - usado pra reaproveitar essa mesma consulta/SELECT na lista "para distribuicao"
    usuario_logado = _usuario_para_filtro_armazem(usuario_logado)
    condicoes = list(condicoes_base) if condicoes_base is not None else ["sc.status <> 'E'", f"NOT {SQL_PEDIDO_RECLAMADO}"]
    params = []

    if numero:
        condicoes.append("sc.saidacabecalho = %s")
        params.append(numero)
    if data_inicio:
        # sem ::date pra continuar sargable - existe indice em (status, data)
        condicoes.append("sc.data >= %s")
        params.append(data_inicio)
    if data_fim:
        condicoes.append("sc.data < (%s::date + INTERVAL '1 day')")
        params.append(data_fim)
    if armazem:
        condicoes.append("pes_arm.nome = %s")
        params.append(armazem)
    if setor:
        condicoes.append("pes.nome = %s")
        params.append(setor)
    if usuario_logado:
        condicoes.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}" if condicoes else ""

    # apenas_contagem: usado pelos cards do painel de pedidos - mesmo WHERE, so troca o SELECT pra
    # nao trazer/ordenar a lista inteira (o painel so precisa do numero)
    base_from = """
        FROM public.saidacabecalho sc
        LEFT JOIN public.pessoa pes ON pes.pessoa = sc.pessoa
        LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = sc.tipomovimentacao
        LEFT JOIN public.armazem arm ON arm.armazem = sc.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
    """

    if apenas_contagem:
        sql = f"SELECT count(*) AS total {base_from} {where}"
        return run_query(sql, params)[0]["total"]

    sql = f"""
        SELECT
            sc.saidacabecalho AS numero_pedido,
            pes.nome AS requisitante,
            to_char(sc.data, 'DD/MM/YY HH24:MI') AS data_requisicao,
            tm.descricao AS tipo_movimentacao,
            (SELECT count(*) FROM public.saidaitem si WHERE si.saidacabecalho = sc.saidacabecalho) AS quantidade_itens,
            (SELECT COALESCE(SUM(si.quantidade), 0) FROM public.saidaitem si WHERE si.saidacabecalho = sc.saidacabecalho) AS quantidade_total
        {base_from}
        {where}
        ORDER BY sc.data ASC
    """
    return _consulta_generica(sql, params)


@app.route("/api/saida_itens")
def api_saida_itens():
    # itens de uma saida especifica (saidaitem), carregado so quando o usuario clica na linha -
    # produto vem por estoque->lote (saidaitem.requisicaoitem nem sempre existe, mas isso sim)
    saidacabecalho = request.args.get("saidacabecalho")
    if not saidacabecalho:
        return jsonify([])

    sql = """
        SELECT
            p.nome AS nome_produto,
            si.quantidade AS quantidade,
            lt.lotefornecedor AS lote,
            to_char(lt.validade, 'DD/MM/YY') AS validade
        FROM public.saidaitem si
        LEFT JOIN public.estoque e ON e.estoque = si.estoque
        LEFT JOIN public.lote lt ON lt.lote = e.lote
        LEFT JOIN public.produto p ON p.produto = lt.produto
        WHERE si.saidacabecalho = %s
        ORDER BY p.nome
    """
    return _consulta_generica(sql, [saidacabecalho])


def _filtros_consumo(args):
    # monta o WHERE/FROM comuns aos 3 endpoints de consumo (lista paginada, resumo
    # e detalhado sem paginacao pro relatorio de impressao) - produto vem por estoque->lote (mesmo
    # caminho de /api/saida_itens), valor unitario eh o custo medio do produto (mesma base de
    # /api/estoque_lotes). sem filtro de data comeca em 01-10-2026, mesma janela util de dado real
    # de teste usada no resto do sistema
    cod_seplag = args.get("cod_seplag")
    cod_almox = args.get("cod_almox")
    cod_produto = args.get("cod_produto")
    nome_produto = args.get("nome_produto")
    descricao = args.get("descricao")
    data_inicio = args.get("data_inicio") or "2026-10-01"
    data_fim = args.get("data_fim")
    armazem = args.get("armazem")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    # origem do lote: "cd" = fornecedor 13276609 (CENTRO DE DISTRIBUICAO SESA / C.D SESA), "hospital"
    # = qualquer outro fornecedor (ou sem fornecedor) - separa "Itens Movimentados" em duas listas
    origem = args.get("origem")

    condicoes = ["sc.status <> 'E'", "sc.data >= %s"]
    params = [data_inicio]

    if origem == "cd":
        condicoes.append("lt.fornecedor = 13276609")
    elif origem == "hospital":
        condicoes.append("(lt.fornecedor IS NULL OR lt.fornecedor <> 13276609)")

    if cod_seplag:
        condicoes.append("p.codigoreferencia ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if cod_almox:
        condicoes.append("p.codigo ILIKE %s")
        params.append(f"%{cod_almox}%")
    if cod_produto:
        condicoes.append("p.produto::text ILIKE %s")
        params.append(f"%{cod_produto}%")
    if nome_produto:
        condicoes.append("p.nome ILIKE %s")
        params.append(f"%{nome_produto}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")
    if data_fim:
        condicoes.append("sc.data < (%s::date + INTERVAL '1 day')")
        params.append(data_fim)
    if armazem:
        condicoes.append("pes_arm.nome = %s")
        params.append(armazem)
    if usuario_logado:
        condicoes.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}"

    base_from = f"""
        FROM public.saidaitem si
        JOIN public.saidacabecalho sc ON sc.saidacabecalho = si.saidacabecalho
        LEFT JOIN public.estoque e ON e.estoque = si.estoque
        LEFT JOIN public.lote lt ON lt.lote = e.lote
        LEFT JOIN public.produto p ON p.produto = lt.produto
        LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = sc.tipomovimentacao
        LEFT JOIN public.armazem arm ON arm.armazem = sc.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        {where}
    """

    return base_from, params, data_inicio, data_fim


@app.route("/api/consumo")
def api_consumo():
    # lista paginada de itens de saida (saidaitem) dentro do filtro - usado pelo botao
    # "Consumo" em estoque.html
    base_from, params, _data_inicio, _data_fim = _filtros_consumo(request.args)
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1

    tamanho_pagina = 20
    offset = (pagina - 1) * tamanho_pagina

    try:
        sql_dados = f"""
            WITH filtrado AS MATERIALIZED (
                SELECT
                    p.codigoreferencia AS cod_seplag,
                    p.codigo AS cod_almox,
                    p.produto AS cod_produto,
                    p.nome AS nome_produto,
                    p.descricao AS descricao_produto,
                    lt.lotefornecedor AS lote,
                    tm.descricao AS tipo_movimentacao,
                    si.quantidade AS quantidade,
                    et.customedio AS valor_unitario,
                    (si.quantidade * et.customedio) AS valor_total,
                    to_char(sc.data, 'DD/MM/YY HH24:MI') AS data_movimentacao,
                    sc.data AS data_ordenacao
                {base_from}
            )
            SELECT
                (SELECT count(*) FROM filtrado) AS total_geral,
                COALESCE((
                    SELECT json_agg(pagina.* ORDER BY pagina.data_ordenacao DESC)
                    FROM (SELECT * FROM filtrado ORDER BY data_ordenacao DESC LIMIT %s OFFSET %s) pagina
                ), '[]'::json) AS dados_json
        """
        resultado = run_query(sql_dados, params + [tamanho_pagina, offset])[0]
        return jsonify(
            {
                "dados": resultado["dados_json"],
                "total": resultado["total_geral"],
                "pagina": pagina,
                "tamanho_pagina": tamanho_pagina,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


LIMITE_DIAS_RELATORIO_CONSUMO = 30


def _dados_consumo_detalhado(args):
    # mesma consulta de /api/consumo, mas sem paginacao - usado no pdf de "Itens
    # Movimentados" (api_consumo_pdf), que precisa de todas as linhas de uma vez. por
    # isso o periodo filtrado eh limitado (um periodo maior ja travou o servico antes: consulta
    # pesada sem paginacao, varrendo e ordenando tudo que bate o filtro de uma vez so). retorna
    # (linhas, erro) - erro preenchido (e linhas None) quando o periodo passa do limite
    base_from, params, data_inicio, data_fim = _filtros_consumo(args)

    if not data_fim:
        return None, "Informe Data Início e Data Fim para gerar o relatório."
    try:
        dias_periodo = (datetime.date.fromisoformat(data_fim) - datetime.date.fromisoformat(data_inicio)).days
    except ValueError:
        return None, "Data inválida."
    if dias_periodo > LIMITE_DIAS_RELATORIO_CONSUMO:
        return None, f"O relatório só pode ser gerado para períodos de até {LIMITE_DIAS_RELATORIO_CONSUMO} dias."

    sql = f"""
        SELECT
            p.codigoreferencia AS cod_seplag,
            p.codigo AS cod_almox,
            p.produto AS cod_produto,
            p.nome AS nome_produto,
            p.descricao AS descricao_produto,
            lt.lotefornecedor AS lote,
            tm.descricao AS tipo_movimentacao,
            si.quantidade AS quantidade,
            et.customedio AS valor_unitario,
            (si.quantidade * et.customedio) AS valor_total,
            to_char(sc.data, 'DD/MM/YY HH24:MI') AS data_movimentacao
        {base_from}
        ORDER BY p.nome, sc.data DESC
    """
    return run_query(sql, params), None


def _dados_consumo_resumo(args):
    # resumo usado tanto na sessao "Resumo" de consumo.html (campos gerais: itens
    # unicos, quantidade de movimentacoes, quantidade/valor total, media diaria/mensal geral)
    # quanto no pdf de resumo (mesmos campos gerais + a quebra "produtos", por produto). media
    # diaria = quantidade / dias que teve saida; media mensal = quantidade / meses completos no
    # periodo filtrado - so faz sentido se o filtro cobre 1+ mes inteiro, por isso meses_completos
    # vai separado: quem usa decide se mostra o campo com base nele
    base_from, params, data_inicio, data_fim = _filtros_consumo(args)

    sql_produtos = f"""
        SELECT
            p.codigoreferencia AS cod_seplag,
            p.codigo AS cod_almox,
            p.produto AS cod_produto,
            p.nome AS nome_produto,
            p.descricao AS descricao_produto,
            SUM(si.quantidade) AS quantidade_total,
            SUM(si.quantidade * et.customedio) AS valor_total,
            COUNT(DISTINCT date_trunc('day', sc.data)) AS dias_com_saida
        {base_from}
        GROUP BY p.produto, p.nome, p.descricao, p.codigoreferencia, p.codigo
        ORDER BY valor_total DESC NULLS LAST
    """
    produtos = run_query(sql_produtos, params)

    sql_geral = f"""
        SELECT
            COUNT(*) AS quantidade_movimentacoes,
            COUNT(DISTINCT date_trunc('day', sc.data)) AS dias_com_movimentacao
        {base_from}
    """
    geral = run_query(sql_geral, params)[0]

    # meses_completos: so conta mes cujo intervalo inteiro [inicio do mes, fim do mes] cabe dentro
    # de [data_inicio, data_fim] - sem data_fim nao da pra saber se algum mes fecha, fica 0
    meses_completos = 0
    if data_fim:
        sql_meses = """
            SELECT count(*) AS total
            FROM generate_series(date_trunc('month', %s::date), date_trunc('month', %s::date), interval '1 month') AS mes_inicio
            WHERE mes_inicio >= %s::date
            AND (mes_inicio + interval '1 month') <= (%s::date + interval '1 day')
        """
        meses_completos = run_query(sql_meses, [data_inicio, data_fim, data_inicio, data_fim])[0]["total"]

    valor_total_geral = 0
    quantidade_total_geral = 0
    for item in produtos:
        quantidade = float(item["quantidade_total"] or 0)
        dias = item["dias_com_saida"] or 0
        item["media_diaria"] = round(quantidade / dias, 2) if dias else 0
        item["media_mensal"] = round(quantidade / meses_completos, 2) if meses_completos else None
        valor_total_geral += float(item["valor_total"] or 0)
        quantidade_total_geral += quantidade

    dias_com_movimentacao = geral["dias_com_movimentacao"] or 0
    media_diaria_geral = round(quantidade_total_geral / dias_com_movimentacao, 2) if dias_com_movimentacao else 0
    media_mensal_geral = round(quantidade_total_geral / meses_completos, 2) if meses_completos else None

    return {
        "valor_total": valor_total_geral,
        "quantidade_total": quantidade_total_geral,
        "itens_unicos": len(produtos),
        "quantidade_movimentacoes": geral["quantidade_movimentacoes"],
        "media_diaria": media_diaria_geral,
        "media_mensal": media_mensal_geral,
        "meses_completos": meses_completos,
        "produtos": produtos,
    }


@app.route("/api/consumo_resumo")
def api_consumo_resumo():
    return jsonify(_dados_consumo_resumo(request.args))


def _formatar_quantidade_pdf(valor, casas=2):
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return ""
    texto = f"{numero:,.{casas}f}"
    return texto.replace(",", "_").replace(".", ",").replace("_", ".")


def _formatar_moeda_pdf(valor, casas=2):
    texto = _formatar_quantidade_pdf(valor, casas)
    return f"R$ {texto}" if texto else ""


# relatorios de estoque (posicao de estoque, movimentacao sintetica/analitica, consumo - pdf, csv
# e planilha) mostram quantidade e valor com 4 casas decimais (custo medio vem com 4 casas do
# banco); o resto do sistema (pagamentos, contratos, aquisicao, vencidos) continua com 2
CASAS_DECIMAIS_ESTOQUE = 4


def _quantidade_estoque(valor):
    return _formatar_quantidade_pdf(valor, CASAS_DECIMAIS_ESTOQUE)


def _moeda_estoque(valor):
    return _formatar_moeda_pdf(valor, CASAS_DECIMAIS_ESTOQUE)


def _truncar_descricao_pdf(texto, limite=300):
    # descricao de produto pode passar de 1000 caracteres (edital/especificacao completa) - sem
    # limite, o texto embrulhado numa celula estreita vira uma linha mais alta que a pagina
    # inteira, e o reportlab trava (LayoutError) por nao conseguir dividir uma linha entre paginas
    texto = (texto or "").strip()
    if len(texto) <= limite:
        return texto
    return texto[:limite].rstrip() + "…"


def _montar_cabecalho_pdf_consumo(args):
    # mesmas linhas de "Filtros aplicados"/"Período" que apareciam no relatorio html antigo
    rotulos = [
        ("cod_seplag", "Cód. Seplag"),
        ("cod_almox", "Cód. Almox"),
        ("cod_produto", "Cód. Produto"),
        ("nome_produto", "Nome do Produto"),
        ("descricao", "Descrição"),
        ("armazem", "Armazém"),
    ]
    filtros = [f"{rotulo}: {args.get(chave)}" for chave, rotulo in rotulos if args.get(chave)]
    if args.get("origem") == "cd":
        filtros.append("Origem: Itens do CD")
    elif args.get("origem") == "hospital":
        filtros.append("Origem: Itens do Hospital")
    periodo = f"{args.get('data_inicio') or 'sem início'} até {args.get('data_fim') or 'sem fim'}"
    agora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    return [
        f"<b>Gerado em:</b> {agora}",
        f"<b>Período:</b> {periodo}",
        f"<b>Filtros aplicados:</b> {' · '.join(filtros) if filtros else 'Nenhum (todo o consumo)'}",
    ]


# linhas por trecho de tabela do pdf (ver _TrechoTabelaPdf) - mais ou menos uma pagina: trecho
# maior atravessa varias paginas e eh recalculado a cada quebra; menor gera mais tabelas a toa.
# precisa ser par (zebra das linhas continua certa de um trecho pro outro)
LINHAS_POR_TRECHO_PDF = 40


class _TrechoTabelaPdf(Flowable if REPORTLAB_DISPONIVEL else object):
    # pedaco de ate LINHAS_POR_TRECHO_PDF linhas de uma tabela de relatorio. uma tabela so do
    # reportlab com milhares de linhas fica lenta demais pra dividir entre paginas: a cada quebra
    # ele recria o resto da tabela, copiando todos os comandos de estilo (o analitico de
    # movimentacao, com mesclagem/fundo por produto, levava ~7 min num mes). em trechos, cada
    # quebra so mexe no trecho atual. o cabecalho colorido so sai quando o trecho comeca no topo
    # da pagina (ou eh o primeiro do bloco) - trecho que continua no meio da pagina segue direto,
    # sem cabecalho repetido nem quebra de pagina forcada (antes os pedacos de 40 linhas comecavam
    # cada um em pagina nova e sobrava meia pagina em branco). quando o trecho nao cabe, a parte
    # que sobra vira outro trecho, que comeca no topo da pagina seguinte (com cabecalho)
    def __init__(self, cabecalho, linhas, larguras, destaques, linha_par, cabecalho_obrigatorio):
        super().__init__()
        self.cabecalho = cabecalho
        self.linhas = linhas
        self.larguras = larguras
        self.destaques = destaques  # (indice em linhas, tipo, ate_coluna)
        self.linha_par = linha_par  # paridade da primeira linha no bloco, pra zebra continuar certa
        self.cabecalho_obrigatorio = cabecalho_obrigatorio
        self._tabela = None
        self._com_cabecalho = True

    def _montar(self, com_cabecalho):
        deslocamento = 1 if com_cabecalho else 0
        dados = ([self.cabecalho] if com_cabecalho else []) + self.linhas
        zebra = [colors.white, colors.HexColor("#f2f2f2")]
        estilo = [
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#d7dde3")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            # so faz efeito no texto simples (colunas_simples) - Paragraph usa o proprio estilo
            ("FONTSIZE", (0, deslocamento), (-1, -1), 7),
            ("LEADING", (0, deslocamento), (-1, -1), 9),
        ]
        if com_cabecalho:
            estilo.append(("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1c2b3a")))
        if self.linhas:
            estilo.append(("ROWBACKGROUNDS", (0, deslocamento), (-1, -1), zebra if self.linha_par else zebra[::-1]))
        for indice, tipo, ate_coluna in self.destaques:
            linha = indice + deslocamento
            if tipo == "titulo":
                estilo.append(("SPAN", (0, linha), (-1, linha)))
                estilo.append(("BACKGROUND", (0, linha), (-1, linha), colors.HexColor("#dce6f0")))
            else:
                estilo.append(("SPAN", (0, linha), (ate_coluna, linha)))
                estilo.append(("BACKGROUND", (0, linha), (-1, linha), colors.HexColor("#c8cccf")))
        tabela = Table(dados, colWidths=self.larguras, repeatRows=deslocamento)
        tabela.setStyle(TableStyle(estilo))
        return tabela

    def wrap(self, largura, altura):
        moldura = getattr(self, "_frame", None)
        no_topo = bool(getattr(moldura, "_atTop", True))
        com_cabecalho = self.cabecalho_obrigatorio or no_topo
        # o frame chama wrap e logo depois split com o mesmo tamanho - remontar a tabela a cada
        # chamada recalculava a altura de todas as linhas de novo
        if self._tabela is None or com_cabecalho != self._com_cabecalho:
            self._com_cabecalho = com_cabecalho
            self._tabela = self._montar(com_cabecalho)
        return self._tabela.wrap(largura, altura)

    def split(self, largura, altura):
        if self._tabela is None:
            self.wrap(largura, altura)
        partes = self._tabela.split(largura, altura)
        if not partes:
            return []
        primeira = partes[0]
        usadas = len(primeira._cellvalues) - (1 if self._com_cabecalho else 0)
        if usadas <= 0:
            return []
        resto = _TrechoTabelaPdf(
            self.cabecalho,
            self.linhas[usadas:],
            self.larguras,
            [(indice - usadas, tipo, ate) for indice, tipo, ate in self.destaques if indice >= usadas],
            self.linha_par == (usadas % 2 == 0),
            cabecalho_obrigatorio=True,
        )
        return [primeira, resto]

    def drawOn(self, canvas, x, y, _sW=0):
        self._tabela.drawOn(canvas, x, y, _sW)


def _blocos_cd_hospital(itens_cd, bloco_cd, bloco_hospital):
    # relatorios divididos em "Produtos do CD"/"Produtos do Hospital" (pdf, csv e planilha): sem
    # nenhum item do CD no filtro, o bloco do CD nem sai (igual a tela, que esconde a sessao)
    return ([bloco_cd] if itens_cd else []) + [bloco_hospital]


def _montar_pdf_relatorio(titulo, linhas_cabecalho, blocos, cards=None):
    # builder generico pra um pdf de 1+ tabelas (cabecalho de texto + N tabelas em paisagem, cada
    # uma com subtitulo opcional) - usado pelos relatorios de consumo e vencidos.
    # "blocos" eh uma lista de dicts: subtitulo (opcional), cabecalho_tabela, linhas_tabela,
    # largura_colunas, linha_total (opcional), linhas_destaque (opcional: lista de (indice em
    # linhas_tabela, "titulo" | "subtotal", ate_coluna) - "titulo" junta a linha inteira numa
    # celula so, com fundo azul claro; "subtotal" junta as colunas 0..ate_coluna, com fundo
    # cinza), colunas_simples (opcional: indices de coluna desenhados como texto simples, quebrado
    # em linhas uma vez so (simpleSplit), em vez de Paragraph - o reportlab refaz a quebra de linha
    # do Paragraph varias vezes por celula, o que pesa em relatorio de dezenas de milhares de
    # linhas. texto simples nao interpreta marcacao (nada de <b>, nem precisa de html.escape); so
    # vale nas linhas fora de linhas_destaque), padding_horizontal (opcional: espaco interno
    # esquerdo/direito das celulas em pontos, padrao 6 do reportlab - relatorio com muitas colunas
    # usa menos pra caber). "cards": lista
    # opcional de (rotulo, valor) - vira uma
    # faixa de quadros logo abaixo do cabecalho, igual aos cards da tela
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=1.3 * cm,
        rightMargin=1.3 * cm,
        topMargin=1.3 * cm,
        bottomMargin=1.3 * cm,
    )
    estilos = getSampleStyleSheet()
    # splitLongWords=0: sem isso, um numero formatado (ex.: "1.629.076,90") que nao cabe
    # inteiro na coluna é quebrado no meio caractere a caractere (sem espaço pra quebrar
    # "de verdade") - com as colunas numericas largas o suficiente (ver _bloco_pdf_consumo_resumo/
    # _gerar_pdf_consumo_detalhado), isso nunca deveria disparar mesmo, mas deixa explicito
    estilo_celula = ParagraphStyle("celulaRelatorio", parent=estilos["Normal"], fontSize=7, leading=9, splitLongWords=0)
    estilo_cabecalho_tabela = ParagraphStyle(
        "cabecalhoTabelaRelatorio", parent=estilo_celula, fontName="Helvetica-Bold", textColor=colors.white
    )
    estilo_subtitulo = ParagraphStyle("subtituloRelatorio", parent=estilos["Heading2"], fontSize=12, spaceBefore=4, spaceAfter=6)

    elementos = [Paragraph(titulo, estilos["Title"]), Spacer(1, 6)]
    for linha in linhas_cabecalho:
        elementos.append(Paragraph(linha, estilos["Normal"]))
    elementos.append(Spacer(1, 12))

    if cards:
        estilo_card_valor = ParagraphStyle("cardValor", parent=estilos["Normal"], fontName="Helvetica-Bold",
                                           fontSize=15, leading=19, alignment=1, textColor=colors.HexColor("#1c2b3a"))
        estilo_card_rotulo = ParagraphStyle("cardRotulo", parent=estilos["Normal"], fontSize=8, leading=10,
                                            alignment=1, textColor=colors.HexColor("#556677"))
        largura_card = doc.width / len(cards)
        tabela_cards = Table(
            [[Paragraph(str(valor), estilo_card_valor) for _rotulo, valor in cards],
             [Paragraph(rotulo, estilo_card_rotulo) for rotulo, _valor in cards]],
            colWidths=[largura_card] * len(cards),
        )
        estilo_cards = [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("TOPPADDING", (0, 0), (-1, 0), 10),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 10),
        ]
        # um quadro por card (borda em volta das duas linhas da coluna), com respiro entre eles
        for coluna in range(len(cards)):
            estilo_cards.append(("BOX", (coluna, 0), (coluna, 1), 0.8, colors.HexColor("#d7dde3")))
            estilo_cards.append(("BACKGROUND", (coluna, 0), (coluna, 1), colors.HexColor("#f5f7f9")))
        tabela_cards.setStyle(TableStyle(estilo_cards))
        elementos.append(tabela_cards)
        elementos.append(Spacer(1, 16))

    # cada bloco vira uma LongTable so, com o cabecalho repetido (repeatRows) em toda pagina nova -
    # antes os dados eram cortados em pedacos fixos de 40 linhas, cada um comecando em pagina nova
    # (com descricao curta sobrava meia pagina em branco). LongTable divide entre paginas sem
    # recalcular a altura de todas as linhas restantes a cada quebra. bloco com linhas_destaque
    # (estilo por linha, ex.: analitico de movimentacao) vira uma sequencia de _TrechoTabelaPdf -
    # com milhares de comandos de estilo a LongTable fica quadratica. linha mais alta que a pagina
    # continua impossivel de dividir - por isso a descricao vem truncada (_truncar_descricao_pdf).
    # bloco novo com subtitulo (ex.: "Produtos do Hospital" depois de "Produtos do CD") comeca em
    # pagina nova
    primeiro_bloco = True

    for bloco in blocos:
        if bloco.get("subtitulo"):
            if not primeiro_bloco:
                elementos.append(PageBreak())
            elementos.append(Paragraph(bloco["subtitulo"], estilo_subtitulo))
        primeiro_bloco = False

        cabecalho_formatado = [Paragraph(str(c), estilo_cabecalho_tabela) for c in bloco["cabecalho_tabela"]]
        largura_colunas = bloco["largura_colunas"]
        colunas_simples = bloco.get("colunas_simples", set())
        destaques = bloco.get("linhas_destaque", [])
        indices_destaque = {indice for indice, _tipo, _ate in destaques}
        padding = bloco.get("padding_horizontal", 6)
        estilo_padding = [("LEFTPADDING", (0, 0), (-1, -1), padding), ("RIGHTPADDING", (0, 0), (-1, -1), padding)]
        # largura util da celula = coluna - padding esquerdo/direito
        larguras_texto = [largura - 2 * padding for largura in largura_colunas]

        def celula(indice, coluna, valor):
            if coluna in colunas_simples and indice not in indices_destaque:
                return "\n".join(simpleSplit(str(valor), "Helvetica", estilo_celula.fontSize, larguras_texto[coluna]))
            return Paragraph(str(valor), estilo_celula)

        corpo_formatado = [
            [celula(indice, coluna, valor) for coluna, valor in enumerate(linha)]
            for indice, linha in enumerate(bloco["linhas_tabela"])
        ]
        if not destaques:
            tabela = LongTable([cabecalho_formatado] + corpo_formatado, colWidths=largura_colunas, repeatRows=1)
            estilo_tabela = [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1c2b3a")),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#d7dde3")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("FONTSIZE", (0, 1), (-1, -1), estilo_celula.fontSize),
                ("LEADING", (0, 1), (-1, -1), estilo_celula.leading),
            ] + estilo_padding
            if corpo_formatado:
                estilo_tabela.append(("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f2f2f2")]))
            tabela.setStyle(TableStyle(estilo_tabela))
            elementos.append(tabela)
        else:
            for inicio in range(0, len(corpo_formatado), LINHAS_POR_TRECHO_PDF):
                fim = inicio + LINHAS_POR_TRECHO_PDF
                elementos.append(
                    _TrechoTabelaPdf(
                        cabecalho_formatado,
                        corpo_formatado[inicio:fim],
                        largura_colunas,
                        [(indice - inicio, tipo, ate) for indice, tipo, ate in destaques if inicio <= indice < fim],
                        linha_par=True,  # LINHAS_POR_TRECHO_PDF eh par, a zebra continua certa
                        cabecalho_obrigatorio=(inicio == 0),
                    )
                )

        if bloco.get("linha_total"):
            linha_total_formatada = [[Paragraph(f"<b>{valor}</b>", estilo_celula) for valor in bloco["linha_total"]]]
            tabela_total = Table(linha_total_formatada, colWidths=largura_colunas)
            tabela_total.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#c8cccf")),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#d7dde3")),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ] + estilo_padding
                )
            )
            elementos.append(tabela_total)

        elementos.append(Spacer(1, 16))

    doc.build(elementos)
    return buffer.getvalue()


def _bloco_pdf_consumo_resumo(titulo, resumo):
    mostrar_media_mensal = resumo["meses_completos"] > 0

    # colunas numericas (Quantidade/Valor Total/Médias) largas o suficiente pra nao quebrar linha
    # na linha "Total Geral", onde o numero somado de todos os produtos fica bem maior que o de
    # qualquer item individual
    cabecalho_tabela = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto", "Descrição", "Quantidade", "Valor Total", "Dias com Saída", "Média Diária"]
    larguras = [1.8 * cm, 1.8 * cm, 1.8 * cm, 4.8 * cm, 5.8 * cm, 2.3 * cm, 2.7 * cm, 1.9 * cm, 2.1 * cm]
    if mostrar_media_mensal:
        cabecalho_tabela.append("Média Mensal")
        larguras.append(2.1 * cm)

    linhas_tabela = []
    for item in resumo["produtos"]:
        linha = [
            item.get("cod_seplag") or "",
            item.get("cod_almox") or "",
            item.get("cod_produto") or "",
            item.get("nome_produto") or "",
            _truncar_descricao_pdf(item.get("descricao_produto")),
            _quantidade_estoque(item.get("quantidade_total")),
            _moeda_estoque(item.get("valor_total")),
            item.get("dias_com_saida") or 0,
            _quantidade_estoque(item.get("media_diaria")),
        ]
        if mostrar_media_mensal:
            linha.append(_quantidade_estoque(item.get("media_mensal")))
        linhas_tabela.append(linha)

    linha_total = ["Total Geral", "", "", "", "", _quantidade_estoque(resumo["quantidade_total"]), _moeda_estoque(resumo["valor_total"]), "", ""]
    if mostrar_media_mensal:
        linha_total.append("")

    return {
        "subtitulo": titulo,
        "cabecalho_tabela": cabecalho_tabela,
        "linhas_tabela": linhas_tabela,
        "largura_colunas": larguras,
        "linha_total": linha_total,
    }


def _linhas_resumo_pdf_consumo(resumo):
    # mesmas informacoes da linha "Resumo" (badges) da tela de consumo.html, exibidas no pdf
    # entre o cabecalho (filtros aplicados) e as tabelas de "Produtos do CD"/"Produtos do Hospital"
    linha = (
        f"<b>Resumo:</b> Itens Únicos: {resumo['itens_unicos']} · "
        f"Qtde. Total: {_quantidade_estoque(resumo['quantidade_total'])} · "
        f"Valor Total: {_moeda_estoque(resumo['valor_total'])}"
    )
    return [linha]


def _dados_consumo_resumo_por_origem(args):
    # resumo "cd" e "hospital" separados - usado pelo pdf/csv/planilha de resumo, que agora
    # separa os itens por origem (mesmo criterio de origem usado no resto da tela de consumo)
    args_dict = args.to_dict() if hasattr(args, "to_dict") else dict(args)
    resumo_cd = _dados_consumo_resumo({**args_dict, "origem": "cd"})
    resumo_hospital = _dados_consumo_resumo({**args_dict, "origem": "hospital"})
    return resumo_cd, resumo_hospital


def _gerar_pdf_consumo_resumo(args):
    resumo_total = _dados_consumo_resumo(args)
    resumo_cd, resumo_hospital = _dados_consumo_resumo_por_origem(args)

    linhas_cabecalho = _montar_cabecalho_pdf_consumo(args) + _linhas_resumo_pdf_consumo(resumo_total)

    return _montar_pdf_relatorio(
        "Relatório de Resumo de Consumo",
        linhas_cabecalho,
        _blocos_cd_hospital(
            resumo_cd["produtos"],
            _bloco_pdf_consumo_resumo("Produtos do CD", resumo_cd),
            _bloco_pdf_consumo_resumo("Produtos do Hospital", resumo_hospital),
        ),
    )


def _gerar_pdf_consumo_detalhado(linhas, args):
    # Quantidade/Valor Total mais largos pelo mesmo motivo do bloco de resumo: a linha
    # "Total Geral" soma tudo e pode gerar um numero bem maior que qualquer item individual
    cabecalho_tabela = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto", "Descrição", "Lote", "Tipo de Movimentação", "Quantidade", "Valor Unitário", "Valor Total", "Dt. Movimentação"]
    larguras = [1.5 * cm, 1.5 * cm, 1.5 * cm, 3.95 * cm, 4.9 * cm, 1.8 * cm, 2.6 * cm, 2.2 * cm, 2.25 * cm, 2.6 * cm, 2.0 * cm]

    linhas_tabela = []
    total_quantidade = 0.0
    total_valor = 0.0
    for item in linhas:
        total_quantidade += float(item.get("quantidade") or 0)
        total_valor += float(item.get("valor_total") or 0)
        linhas_tabela.append(
            [
                item.get("cod_seplag") or "",
                item.get("cod_almox") or "",
                item.get("cod_produto") or "",
                item.get("nome_produto") or "",
                _truncar_descricao_pdf(item.get("descricao_produto")),
                item.get("lote") or "",
                item.get("tipo_movimentacao") or "",
                _quantidade_estoque(item.get("quantidade")),
                _moeda_estoque(item.get("valor_unitario")),
                _moeda_estoque(item.get("valor_total")),
                item.get("data_movimentacao") or "",
            ]
        )

    linha_total = ["Total Geral", "", "", "", "", "", "", _quantidade_estoque(total_quantidade), "", _moeda_estoque(total_valor), ""]

    titulo = "Relatório de Consumo"
    if args.get("origem") == "cd":
        titulo += " - Itens do CD"
    elif args.get("origem") == "hospital":
        titulo += " - Itens do Hospital"

    return _montar_pdf_relatorio(
        titulo,
        _montar_cabecalho_pdf_consumo(args),
        [
            {
                "cabecalho_tabela": cabecalho_tabela,
                "linhas_tabela": linhas_tabela,
                "largura_colunas": larguras,
                "linha_total": linha_total,
            }
        ],
    )


def _sufixo_origem(args):
    # sufixo pro nome do arquivo exportado, quando a lista foi filtrada por origem (CD/Hospital)
    origem = args.get("origem")
    if origem == "cd":
        return "_cd"
    if origem == "hospital":
        return "_hospital"
    return ""


@app.route("/api/consumo_pdf")
def api_consumo_pdf():
    # gera o pdf direto (sem pagina html intermediaria pra imprimir) - um relatorio muito grande
    # impresso numa impressora fisica real estava travando ela; pdf nao depende de impressora
    if not REPORTLAB_DISPONIVEL:
        return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500

    secao = request.args.get("secao")

    if secao == "detalhado":
        linhas, erro = _dados_consumo_detalhado(request.args)
        if erro:
            return jsonify({"erro": erro}), 400
        pdf_bytes = _gerar_pdf_consumo_detalhado(linhas, request.args)
        nome_arquivo = f"relatorio_consumo{_sufixo_origem(request.args)}.pdf"
    else:
        pdf_bytes = _gerar_pdf_consumo_resumo(request.args)
        nome_arquivo = "relatorio_resumo_consumo.pdf"

    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"},
    )


def _escrever_csv(cabecalho, linhas):
    # ";" como separador e "," como decimal (via _formatar_quantidade_pdf) pra abrir certo direto
    # no Excel em pt-br sem passar pelo assistente de importação. BOM utf-8 pro Excel nao confundir
    # acento com ANSI
    buffer = io.StringIO()
    escritor = csv.writer(buffer, delimiter=";")
    escritor.writerow(cabecalho)
    escritor.writerows(linhas)
    return "﻿" + buffer.getvalue()


_CARACTERES_ILEGAIS_XLSX_RE = re.compile(r"[\000-\010]|[\013-\014]|[\016-\037]")


def _sanitizar_linha_xlsx(linha):
    # remove caracteres de controle que o openpyxl rejeita (IllegalCharacterError) - algumas
    # descricoes de produto vem com esses caracteres embutidos vindos da base
    return [
        _CARACTERES_ILEGAIS_XLSX_RE.sub("", valor) if isinstance(valor, str) else valor
        for valor in linha
    ]


def _escrever_xlsx(cabecalho, linhas):
    # planilha .xlsx com o mesmo cabecalho/linhas do csv (mesmos valores ja formatados em
    # _formatar_quantidade_pdf) - so troca o formato do arquivo, botao "Planilha" ao lado do "CSV"
    wb = Workbook()
    ws = wb.active
    ws.append(_sanitizar_linha_xlsx(cabecalho))
    for linha in linhas:
        ws.append(_sanitizar_linha_xlsx(linha))

    fonte_cabecalho = Font(bold=True, color="FFFFFF")
    preenchimento_cabecalho = PatternFill(start_color="1C2B3A", end_color="1C2B3A", fill_type="solid")
    for celula in ws[1]:
        celula.font = fonte_cabecalho
        celula.fill = preenchimento_cabecalho

    for coluna in ws.columns:
        maior = max((len(str(celula.value)) for celula in coluna if celula.value is not None), default=10)
        ws.column_dimensions[coluna[0].column_letter].width = min(maior + 2, 60)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def _escrever_csv_blocos(blocos):
    # blocos: lista de (titulo, cabecalho, linhas) - usado quando a planilha precisa separar
    # secoes (ex.: Produtos do CD / Produtos do Hospital) dentro do mesmo arquivo
    buffer = io.StringIO()
    escritor = csv.writer(buffer, delimiter=";")
    for indice, (titulo, cabecalho, linhas) in enumerate(blocos):
        if indice > 0:
            escritor.writerow([])
        escritor.writerow([titulo])
        escritor.writerow(cabecalho)
        escritor.writerows(linhas)
    return "﻿" + buffer.getvalue()


def _escrever_xlsx_blocos(blocos):
    # mesma ideia do _escrever_csv_blocos, em .xlsx - cada bloco vira um titulo em negrito +
    # cabecalho colorido + linhas, com uma linha em branco separando um bloco do outro
    wb = Workbook()
    ws = wb.active
    fonte_titulo = Font(bold=True, size=12)
    fonte_cabecalho = Font(bold=True, color="FFFFFF")
    preenchimento_cabecalho = PatternFill(start_color="1C2B3A", end_color="1C2B3A", fill_type="solid")

    for indice, (titulo, cabecalho, linhas) in enumerate(blocos):
        if indice > 0:
            ws.append([])
        ws.append([titulo])
        ws.cell(row=ws.max_row, column=1).font = fonte_titulo

        ws.append(_sanitizar_linha_xlsx(cabecalho))
        for celula in ws[ws.max_row]:
            celula.font = fonte_cabecalho
            celula.fill = preenchimento_cabecalho

        for linha in linhas:
            ws.append(_sanitizar_linha_xlsx(linha))

    for coluna in ws.columns:
        maior = max((len(str(celula.value)) for celula in coluna if celula.value is not None), default=10)
        ws.column_dimensions[coluna[0].column_letter].width = min(maior + 2, 60)

    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def _linhas_consumo_resumo(resumo):
    mostrar_media_mensal = resumo["meses_completos"] > 0

    cabecalho = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto", "Descrição", "Quantidade", "Valor Total", "Dias com Saída", "Média Diária"]
    if mostrar_media_mensal:
        cabecalho.append("Média Mensal")

    linhas = []
    for item in resumo["produtos"]:
        linha = [
            item.get("cod_seplag") or "",
            item.get("cod_almox") or "",
            item.get("cod_produto") or "",
            item.get("nome_produto") or "",
            item.get("descricao_produto") or "",
            _quantidade_estoque(item.get("quantidade_total")),
            _quantidade_estoque(item.get("valor_total")),
            item.get("dias_com_saida") or 0,
            _quantidade_estoque(item.get("media_diaria")),
        ]
        if mostrar_media_mensal:
            linha.append(_quantidade_estoque(item.get("media_mensal")))
        linhas.append(linha)

    return cabecalho, linhas


def _linhas_consumo_detalhado(itens):
    cabecalho = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto", "Descrição", "Lote", "Tipo de Movimentação", "Quantidade", "Valor Unitário", "Valor Total", "Dt. Movimentação"]
    linhas = [
        [
            item.get("cod_seplag") or "",
            item.get("cod_almox") or "",
            item.get("cod_produto") or "",
            item.get("nome_produto") or "",
            item.get("descricao_produto") or "",
            item.get("lote") or "",
            item.get("tipo_movimentacao") or "",
            _quantidade_estoque(item.get("quantidade")),
            _quantidade_estoque(item.get("valor_unitario")),
            _quantidade_estoque(item.get("valor_total")),
            item.get("data_movimentacao") or "",
        ]
        for item in itens
    ]
    return cabecalho, linhas


@app.route("/api/consumo_csv")
def api_consumo_csv():
    # planilha com os mesmos dados do pdf (ver api_consumo_pdf) - mesmo limite de 30
    # dias na secao detalhado, pela mesma razao (consulta pesada sem paginacao). diferente do pdf,
    # a descricao NAO eh truncada aqui (csv nao tem o problema de altura de linha de pagina)
    secao = request.args.get("secao")

    if secao == "detalhado":
        linhas, erro = _dados_consumo_detalhado(request.args)
        if erro:
            return jsonify({"erro": erro}), 400
        conteudo_csv = _escrever_csv(*_linhas_consumo_detalhado(linhas))
        nome_arquivo = f"consumo{_sufixo_origem(request.args)}.csv"
    else:
        resumo_cd, resumo_hospital = _dados_consumo_resumo_por_origem(request.args)
        conteudo_csv = _escrever_csv_blocos(
            _blocos_cd_hospital(
                resumo_cd["produtos"],
                ("Produtos do CD", *_linhas_consumo_resumo(resumo_cd)),
                ("Produtos do Hospital", *_linhas_consumo_resumo(resumo_hospital)),
            )
        )
        nome_arquivo = "resumo_consumo.csv"

    return Response(
        conteudo_csv.encode("utf-8"),
        mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"},
    )


@app.route("/api/consumo_xlsx")
def api_consumo_xlsx():
    # mesmos dados do csv (ver api_consumo_csv), so que em .xlsx - mesmo limite de 30 dias na
    # secao detalhado, pela mesma razao (consulta pesada sem paginacao)
    if not OPENPYXL_DISPONIVEL:
        return jsonify({"erro": "Geração de planilha indisponível: biblioteca openpyxl não instalada no servidor."}), 500

    secao = request.args.get("secao")

    if secao == "detalhado":
        linhas, erro = _dados_consumo_detalhado(request.args)
        if erro:
            return jsonify({"erro": erro}), 400
        xlsx_bytes = _escrever_xlsx(*_linhas_consumo_detalhado(linhas))
        nome_arquivo = f"consumo{_sufixo_origem(request.args)}.xlsx"
    else:
        resumo_cd, resumo_hospital = _dados_consumo_resumo_por_origem(request.args)
        xlsx_bytes = _escrever_xlsx_blocos(
            _blocos_cd_hospital(
                resumo_cd["produtos"],
                ("Produtos do CD", *_linhas_consumo_resumo(resumo_cd)),
                ("Produtos do Hospital", *_linhas_consumo_resumo(resumo_hospital)),
            )
        )
        nome_arquivo = "resumo_consumo.xlsx"

    return Response(
        xlsx_bytes,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"},
    )


@app.route("/api/separacao_ativa")
def api_separacao_ativa():
    # pedido que esse usuario ja reivindicou e ainda nao concluiu (_creation = _update) - usado
    # pra bloquear "Separar Pedido" em outro pedido e mostrar a mensagem "pedido em separacao"
    usuario_id = _resolver_usuario_id(_usuario_sessao())
    if not usuario_id:
        return jsonify(None)

    linhas = run_query(
        """
        SELECT DISTINCT am.saidacabecalho AS numero_pedido
        FROM sist_logistica.armazemmovimentacao am
        WHERE am.usuario = %s AND am.tipomovimentacao = %s AND am._creation = am._update
        LIMIT 1
        """,
        [usuario_id, TIPOMOV_SEPARACAO],
    )
    return jsonify(linhas[0] if linhas else None)


@app.route("/api/separar_pedido", methods=["POST"])
def api_separar_pedido():
    # reivindica um pedido pra separacao - so um por usuario por vez. Grava de uma vez uma linha
    # por item do pedido (requisicao/requisicaoitem/saidacabecalho/saidaitem), todas com
    # _creation = agora (o momento da selecao)
    dados = request.get_json(force=True)
    saidacabecalho = dados.get("saidacabecalho")
    usuario_id = _resolver_usuario_id(_usuario_sessao())

    if not saidacabecalho or not usuario_id:
        return jsonify({"ok": False, "msg": "dados incompletos"}), 400

    ja_reivindicado = run_query(
        """
        SELECT 1 FROM sist_logistica.armazemmovimentacao
        WHERE usuario = %s AND tipomovimentacao = %s AND _creation = _update
        LIMIT 1
        """,
        [usuario_id, TIPOMOV_SEPARACAO],
    )
    if ja_reivindicado:
        return jsonify({"ok": False, "msg": "Pedido em Separação"}), 409

    tem_item = run_query("SELECT 1 FROM public.saidaitem WHERE saidacabecalho = %s LIMIT 1", [saidacabecalho])
    if not tem_item:
        return jsonify({"ok": False, "msg": "pedido sem itens"}), 404

    # uma linha por item, de uma vez so (mesmo now() da transacao pra todo mundo) - por isso
    # requisicao/requisicaoitem/saidacabecalho/saidaitem "de todos os dados daquele pedido" ficam
    # gravados juntos, todos com _creation = o momento exato da selecao
    run_query(
        """
        INSERT INTO sist_logistica.armazemmovimentacao
            (requisicao, requisicaoitem, saidacabecalho, saidaitem, tipomovimentacao, usuario, unidade, status)
        SELECT ri.requisicao, ri.requisicaoitem, si.saidacabecalho, si.saidaitem, %s, %s, %s, 'C'
        FROM public.saidaitem si
        LEFT JOIN public.requisicaoitem ri ON ri.requisicaoitem = si.requisicaoitem
        WHERE si.saidacabecalho = %s
        """,
        [TIPOMOV_SEPARACAO, usuario_id, UNIDADE_PADRAO, saidacabecalho],
    )
    return jsonify({"ok": True})


@app.route("/api/pedidos_em_separacao")
def api_pedidos_em_separacao():
    # pedidos reivindicados e AINDA em andamento (_creation = _update) - visivel pra todo mundo,
    # nao so quem reivindicou. Uma vez concluido (_update muda), sai daqui e vai pra distribuicao
    # a consulta parte de armazemmovimentacao (tabela pequena - so reivindicacoes ativas) e so
    # depois junta com saidacabecalho pela PK - NUNCA um JOIN LATERAL correlacionado por linha de
    # saidacabecalho (tabela com mais de 1 milhao de linhas), que forcava um scan completo dela
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())

    condicoes = ["sc.status <> 'E'"]
    params = []
    if usuario_logado:
        condicoes.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}"

    sql = f"""
        SELECT
            sc.saidacabecalho AS numero_pedido,
            pes.nome AS requisitante,
            to_char(sc.data, 'DD/MM/YY HH24:MI') AS data_requisicao,
            tm.descricao AS tipo_movimentacao,
            COALESCE(pes_resp.nome, u.nome) AS responsavel,
            am.usuario AS responsavel_usuario_id,
            to_char(am.min_creation, 'DD/MM/YY') AS data_separacao,
            to_char(am.min_creation, 'HH24:MI') AS hora_separacao,
            (SELECT count(*) FROM public.saidaitem si WHERE si.saidacabecalho = sc.saidacabecalho) AS quantidade_itens,
            (SELECT COALESCE(SUM(si.quantidade), 0) FROM public.saidaitem si WHERE si.saidacabecalho = sc.saidacabecalho) AS quantidade_total
        FROM (
            SELECT DISTINCT ON (am2.saidacabecalho) am2.saidacabecalho, am2.usuario, am2._creation AS min_creation
            FROM sist_logistica.armazemmovimentacao am2
            WHERE am2.tipomovimentacao = {TIPOMOV_SEPARACAO} AND am2._creation = am2._update
            ORDER BY am2.saidacabecalho, am2._creation DESC
        ) am
        JOIN public.saidacabecalho sc ON sc.saidacabecalho = am.saidacabecalho
        LEFT JOIN public.pessoa pes ON pes.pessoa = sc.pessoa
        LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = sc.tipomovimentacao
        LEFT JOIN public.usuario u ON u.usuario = am.usuario
        LEFT JOIN public.funcionario f_resp ON f_resp.funcionario = u.funcionario
        LEFT JOIN public.pessoafisica pf_resp ON pf_resp.pessoafisica = f_resp.pessoafisica
        LEFT JOIN public.pessoa pes_resp ON pes_resp.pessoa = pf_resp.pessoa
        {where}
        ORDER BY sc.data ASC
    """
    return _consulta_generica(sql, params)


@app.route("/api/separacao_itens")
def api_separacao_itens():
    # itens do pedido reivindicado, com lote e validade (a marcacao de "separado" agora fica so
    # na tela, client-side - o banco so guarda o pedido inteiro reivindicado e depois concluido)
    saidacabecalho = request.args.get("saidacabecalho")
    if not saidacabecalho:
        return jsonify([])

    sql = """
        SELECT
            si.saidaitem AS saidaitem,
            p.nome AS nome_produto,
            si.quantidade AS quantidade,
            lt.lotefornecedor AS lote,
            to_char(lt.validade, 'DD/MM/YY') AS validade
        FROM public.saidaitem si
        LEFT JOIN public.estoque e ON e.estoque = si.estoque
        LEFT JOIN public.lote lt ON lt.lote = e.lote
        LEFT JOIN public.produto p ON p.produto = lt.produto
        WHERE si.saidacabecalho = %s
        ORDER BY p.nome
    """
    return _consulta_generica(sql, [saidacabecalho])


@app.route("/api/separacao_concluir", methods=["POST"])
def api_separacao_concluir():
    # so quem reivindicou (e ainda ta em andamento) pode concluir. Marcar cada item fica so na
    # tela (o pedido inteiro ja foi gravado no reivindicar) - concluir so faz o UPDATE, mantendo
    # _creation (quando foi selecionado) e trocando _update pra agora (quando foi concluido)
    dados = request.get_json(force=True)
    saidacabecalho = dados.get("saidacabecalho")
    usuario_id = _resolver_usuario_id(_usuario_sessao())

    if not saidacabecalho or not usuario_id:
        return jsonify({"ok": False, "msg": "dados incompletos"}), 400

    dono = run_query(
        """
        SELECT 1 FROM sist_logistica.armazemmovimentacao
        WHERE saidacabecalho = %s AND tipomovimentacao = %s AND usuario = %s AND _creation = _update
        LIMIT 1
        """,
        [saidacabecalho, TIPOMOV_SEPARACAO, usuario_id],
    )
    if not dono:
        return jsonify({"ok": False, "msg": "esse pedido não está reivindicado por você"}), 403

    run_query(
        """
        UPDATE sist_logistica.armazemmovimentacao
        SET _update = now()
        WHERE saidacabecalho = %s AND tipomovimentacao = %s AND usuario = %s AND _creation = _update
        """,
        [saidacabecalho, TIPOMOV_SEPARACAO, usuario_id],
    )
    # separacao concluida (_creation <> _update) ja basta pra pedido aparecer em "pedidos para
    # distribuicao" (SQL_SEPARACAO_CONCLUIDA) - nao precisa de linha marcadora extra
    return jsonify({"ok": True})


@app.route("/api/requisicao_itens")
def api_requisicao_itens():
    # itens de uma requisicao especifica, carregado so quando o usuario clica na linha - lote
    # mostrado eh o proximo a vencer (FEFO) com estoque > 0 no armazem do pedido (rq.armazem); sem
    # estoque naquele armazem fica sem lote (NULL). "vencido" sinaliza quando a validade desse
    # lote ja passou, pra alertar antes mesmo da separacao comecar
    requisicao = request.args.get("requisicao")
    if not requisicao:
        return jsonify([])

    sql = """
        SELECT
            p.nome AS nome_produto,
            ri.quantidade AS quantidade,
            proximo_lote.lote,
            proximo_lote.validade,
            proximo_lote.vencido
        FROM public.requisicaoitem ri
        JOIN public.requisicao rq ON rq.requisicao = ri.requisicao
        JOIN public.produto p ON p.produto = ri.produto
        LEFT JOIN LATERAL (
            SELECT
                l.lotefornecedor AS lote,
                to_char(l.validade, 'DD-MM-YY') AS validade,
                (l.validade < CURRENT_DATE) AS vencido
            FROM public.lote l
            JOIN public.estoque e ON e.lote = l.lote
            WHERE l.produto = ri.produto
            AND e.armazem = rq.armazem
            AND e.quantidade > 0
            ORDER BY l.validade ASC
            LIMIT 1
        ) proximo_lote ON TRUE
        WHERE ri.requisicao = %s
        ORDER BY p.nome
    """
    return _consulta_generica(sql, [requisicao])


@app.route("/api/pedidos_separacao")
def api_pedidos_separacao():
    # TODO homem: falta status/separacao/distribuicao - so numero, data, armazem e setor estao ligados por enquanto
    return _consulta_pedidos(
        numero=request.args.get("numero"),
        data_inicio=request.args.get("data_inicio"),
        data_fim=request.args.get("data_fim"),
        armazem=request.args.get("armazem"),
        setor=request.args.get("setor"),
        usuario_logado=_usuario_sessao(),
    )


@app.route("/api/pedidos_distribuicao")
def api_pedidos_distribuicao():
    # "pedidos para distribuicao": separacao ja concluida e ainda nao reivindicado pra distribuicao
    # (mesmo SELECT/FROM de _consulta_pedidos, so troca o filtro padrao de "nao reivindicado pra
    # separacao" por "separacao concluida e nao reivindicado pra distribuicao")
    return _consulta_pedidos(
        numero=request.args.get("numero"),
        data_inicio=request.args.get("data_inicio"),
        data_fim=request.args.get("data_fim"),
        armazem=request.args.get("armazem"),
        setor=request.args.get("setor"),
        usuario_logado=_usuario_sessao(),
        condicoes_base=["sc.status <> 'E'", SQL_SEPARACAO_CONCLUIDA, f"NOT {SQL_DISTRIBUICAO_RECLAMADA}"],
    )


@app.route("/api/pedidos_em_distribuicao")
def api_pedidos_em_distribuicao():
    # pedidos reivindicados pra distribuicao e AINDA em andamento (_creation = _update) - visivel
    # pra todo mundo, igual pedidos_em_separacao. Uma vez concluido, sai daqui e vai pra finalizados
    # mesma logica de performance: parte de armazemmovimentacao (pequena) e so depois junta com
    # saidacabecalho pela PK, nunca um JOIN LATERAL correlacionado por linha de saidacabecalho
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())

    condicoes = ["sc.status <> 'E'"]
    params = []
    if usuario_logado:
        condicoes.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}"

    sql = f"""
        SELECT
            sc.saidacabecalho AS numero_pedido,
            pes.nome AS requisitante,
            to_char(sc.data, 'DD/MM/YY HH24:MI') AS data_requisicao,
            tm.descricao AS tipo_movimentacao,
            COALESCE(pes_resp.nome, u.nome) AS responsavel,
            am.usuario AS responsavel_usuario_id,
            to_char(am.min_creation, 'DD/MM/YY') AS data_distribuicao,
            to_char(am.min_creation, 'HH24:MI') AS hora_distribuicao,
            (SELECT count(*) FROM public.saidaitem si WHERE si.saidacabecalho = sc.saidacabecalho) AS quantidade_itens,
            (SELECT COALESCE(SUM(si.quantidade), 0) FROM public.saidaitem si WHERE si.saidacabecalho = sc.saidacabecalho) AS quantidade_total
        FROM (
            SELECT DISTINCT ON (am2.saidacabecalho) am2.saidacabecalho, am2.usuario, am2._creation AS min_creation
            FROM sist_logistica.armazemmovimentacao am2
            WHERE am2.tipomovimentacao = {TIPOMOV_DISTRIBUICAO} AND am2._creation = am2._update
            ORDER BY am2.saidacabecalho, am2._creation DESC
        ) am
        JOIN public.saidacabecalho sc ON sc.saidacabecalho = am.saidacabecalho
        LEFT JOIN public.pessoa pes ON pes.pessoa = sc.pessoa
        LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = sc.tipomovimentacao
        LEFT JOIN public.usuario u ON u.usuario = am.usuario
        LEFT JOIN public.funcionario f_resp ON f_resp.funcionario = u.funcionario
        LEFT JOIN public.pessoafisica pf_resp ON pf_resp.pessoafisica = f_resp.pessoafisica
        LEFT JOIN public.pessoa pes_resp ON pes_resp.pessoa = pf_resp.pessoa
        {where}
        ORDER BY sc.data ASC
    """
    return _consulta_generica(sql, params)


@app.route("/api/distribuicao_ativos")
def api_distribuicao_ativos():
    # pedidos que esse usuario ja reivindicou pra distribuicao e ainda estao em andamento - usado
    # pra saber quantas vagas restam (limite de 10 simultaneos) e travar os checkboxes na tela
    usuario_id = _resolver_usuario_id(_usuario_sessao())
    if not usuario_id:
        return jsonify([])

    linhas = run_query(
        """
        SELECT DISTINCT am.saidacabecalho AS numero_pedido
        FROM sist_logistica.armazemmovimentacao am
        WHERE am.usuario = %s AND am.tipomovimentacao = %s AND am._creation = am._update
        """,
        [usuario_id, TIPOMOV_DISTRIBUICAO],
    )
    return jsonify(linhas)


@app.route("/api/distribuir_pedidos", methods=["POST"])
def api_distribuir_pedidos():
    # reivindica ate 10 pedidos de uma vez pra distribuicao (diferente da separacao, que trava em
    # 1 por vez). Conta quantos esse usuario ja tem em andamento e nao deixa passar do limite
    dados = request.get_json(force=True)
    saidacabecalhos = dados.get("saidacabecalhos") or []
    usuario_id = _resolver_usuario_id(_usuario_sessao())

    if not saidacabecalhos or not usuario_id:
        return jsonify({"ok": False, "msg": "dados incompletos"}), 400

    try:
        saidacabecalhos = [int(numero) for numero in saidacabecalhos]
    except (TypeError, ValueError):
        return jsonify({"ok": False, "msg": "pedido inválido"}), 400

    ja_ativos = run_query(
        """
        SELECT DISTINCT saidacabecalho FROM sist_logistica.armazemmovimentacao
        WHERE usuario = %s AND tipomovimentacao = %s AND _creation = _update
        """,
        [usuario_id, TIPOMOV_DISTRIBUICAO],
    )
    vagas = LIMITE_DISTRIBUICAO_USUARIO - len(ja_ativos)
    if len(saidacabecalhos) > vagas:
        return jsonify({
            "ok": False,
            "msg": f"Você só pode pegar mais {vagas} pedido(s) pra distribuição agora (limite de {LIMITE_DISTRIBUICAO_USUARIO} simultâneos)."
        }), 409

    ja_reivindicados = run_query(
        """
        SELECT DISTINCT saidacabecalho FROM sist_logistica.armazemmovimentacao
        WHERE tipomovimentacao = %s AND saidacabecalho = ANY(%s)
        """,
        [TIPOMOV_DISTRIBUICAO, saidacabecalhos],
    )
    if ja_reivindicados:
        numeros = ", ".join(str(linha["saidacabecalho"]) for linha in ja_reivindicados)
        return jsonify({"ok": False, "msg": f"Pedido(s) já reivindicado(s) pra distribuição: {numeros}"}), 409

    # mesma logica da separacao: uma linha por item de cada pedido, todas de uma vez (mesmo now())
    run_query(
        """
        INSERT INTO sist_logistica.armazemmovimentacao
            (requisicao, requisicaoitem, saidacabecalho, saidaitem, tipomovimentacao, usuario, unidade, status)
        SELECT ri.requisicao, ri.requisicaoitem, si.saidacabecalho, si.saidaitem, %s, %s, %s, 'C'
        FROM public.saidaitem si
        LEFT JOIN public.requisicaoitem ri ON ri.requisicaoitem = si.requisicaoitem
        WHERE si.saidacabecalho = ANY(%s)
        """,
        [TIPOMOV_DISTRIBUICAO, usuario_id, UNIDADE_PADRAO, saidacabecalhos],
    )
    return jsonify({"ok": True})


@app.route("/api/distribuicao_itens")
def api_distribuicao_itens():
    # itens do pedido reivindicado pra distribuicao, com lote e validade - marcacao de "separado"
    # fica so na tela, igual a separacao
    saidacabecalho = request.args.get("saidacabecalho")
    if not saidacabecalho:
        return jsonify([])

    sql = """
        SELECT
            si.saidaitem AS saidaitem,
            p.nome AS nome_produto,
            si.quantidade AS quantidade,
            lt.lotefornecedor AS lote,
            to_char(lt.validade, 'DD/MM/YY') AS validade
        FROM public.saidaitem si
        LEFT JOIN public.estoque e ON e.estoque = si.estoque
        LEFT JOIN public.lote lt ON lt.lote = e.lote
        LEFT JOIN public.produto p ON p.produto = lt.produto
        WHERE si.saidacabecalho = %s
        ORDER BY p.nome
    """
    return _consulta_generica(sql, [saidacabecalho])


@app.route("/api/distribuicao_concluir", methods=["POST"])
def api_distribuicao_concluir():
    # so quem reivindicou (e ainda ta em andamento) pode concluir esse pedido especifico - cada
    # pedido reivindicado se conclui de forma independente (nao trava os outros 9)
    dados = request.get_json(force=True)
    saidacabecalho = dados.get("saidacabecalho")
    usuario_id = _resolver_usuario_id(_usuario_sessao())

    if not saidacabecalho or not usuario_id:
        return jsonify({"ok": False, "msg": "dados incompletos"}), 400

    dono = run_query(
        """
        SELECT 1 FROM sist_logistica.armazemmovimentacao
        WHERE saidacabecalho = %s AND tipomovimentacao = %s AND usuario = %s AND _creation = _update
        LIMIT 1
        """,
        [saidacabecalho, TIPOMOV_DISTRIBUICAO, usuario_id],
    )
    if not dono:
        return jsonify({"ok": False, "msg": "esse pedido não está reivindicado por você"}), 403

    run_query(
        """
        UPDATE sist_logistica.armazemmovimentacao
        SET _update = now()
        WHERE saidacabecalho = %s AND tipomovimentacao = %s AND usuario = %s AND _creation = _update
        """,
        [saidacabecalho, TIPOMOV_DISTRIBUICAO, usuario_id],
    )
    return jsonify({"ok": True})


@app.route("/api/pedidos_finalizados")
def api_pedidos_finalizados():
    # cancelados (saidacabecalho.status = 'E', estornado) + pedidos que ja concluiram a
    # distribuicao (_creation <> _update na linha de distribuicao)
    numero = request.args.get("numero")
    data_inicio = request.args.get("data_inicio") or "2026-10-01"
    data_fim = request.args.get("data_fim")
    armazem = request.args.get("armazem")
    setor = request.args.get("setor")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())

    # sem ::date pra continuar sargable (indice em (status, data))
    condicoes = [f"(sc.status = 'E' OR {SQL_DISTRIBUICAO_CONCLUIDA})", "sc.data >= %s"]
    params = [data_inicio]

    if numero:
        condicoes.append("sc.saidacabecalho = %s")
        params.append(numero)
    if data_fim:
        condicoes.append("sc.data < (%s::date + INTERVAL '1 day')")
        params.append(data_fim)
    if armazem:
        condicoes.append("pes_arm.nome = %s")
        params.append(armazem)
    if setor:
        condicoes.append("pes.nome = %s")
        params.append(setor)
    if usuario_logado:
        condicoes.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}"

    sql = f"""
        SELECT
            sc.saidacabecalho AS "N. do Pedido",
            pes.nome AS "Requisitante",
            to_char(sc.data, 'DD/MM/YY HH24:MI') AS "Dt. da Requisição",
            tm.descricao AS "Tipo de Movimentação",
            CASE WHEN sc.status = 'E' THEN 'Cancelado' ELSE 'Concluído' END AS "Status"
        FROM public.saidacabecalho sc
        LEFT JOIN public.pessoa pes ON pes.pessoa = sc.pessoa
        LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = sc.tipomovimentacao
        LEFT JOIN public.armazem arm ON arm.armazem = sc.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        {where}
        ORDER BY sc.data ASC
    """
    return _consulta_generica(sql, params)


@app.route("/api/separacao_pedidos")
def api_separacao_pedidos():
    return _consulta_pedidos(
        numero=request.args.get("numero"),
        data_inicio=request.args.get("data_inicio"),
        data_fim=request.args.get("data_fim"),
        setor=request.args.get("unidade"),
        usuario_logado=_usuario_sessao(),
    )


@app.route("/api/produtos_sugestoes")
def api_produtos_sugestoes():
    # nome vai digitando, essa rota devolve so um punhado pra lista de sugestao
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT produto AS cod_produto, nome AS nome_produto
        FROM public.produto
        WHERE nome ILIKE %s
        ORDER BY nome
        LIMIT 10
    """
    return _consulta_generica(sql, [f"%{termo}%"])


@app.route("/api/descricoes_sugestoes")
def api_descricoes_sugestoes():
    # nome vai digitando, essa rota devolve so um punhado pra lista de sugestao
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT DISTINCT descricao AS descricao_produto
        FROM public.produto
        WHERE descricao ILIKE %s
        ORDER BY descricao_produto
        LIMIT 10
    """
    return _consulta_generica(sql, [f"%{termo}%"])


@app.route("/api/subgrupos_sugestoes")
def api_subgrupos_sugestoes():
    # nome vai digitando, essa rota devolve so um punhado pra lista de sugestao
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT DISTINCT descricao AS sub_grupo
        FROM public.subgrupo
        WHERE descricao ILIKE %s
        ORDER BY descricao
        LIMIT 10
    """
    return _consulta_generica(sql, [f"%{termo}%"])


@app.route("/api/classes_sugestoes")
def api_classes_sugestoes():
    # nome vai digitando, essa rota devolve so um punhado pra lista de sugestao - mesmo padrao
    # de /api/subgrupos_sugestoes
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT DISTINCT descricao AS classe
        FROM public.classe
        WHERE descricao ILIKE %s
        ORDER BY descricao
        LIMIT 10
    """
    return _consulta_generica(sql, [f"%{termo}%"])


@app.route("/api/procedimentos_sus_sugestoes")
def api_procedimentos_sus_sugestoes():
    # nome vai digitando, essa rota devolve so um punhado pra lista de sugestao - valor vem direto
    # de produto.referenciasus (sem tabela propria), por isso o trim (vem com espaco de preenchimento)
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT DISTINCT trim(referenciasus) AS procedimento_sus
        FROM public.produto
        WHERE referenciasus ILIKE %s AND trim(referenciasus) <> ''
        ORDER BY procedimento_sus
        LIMIT 10
    """
    return _consulta_generica(sql, [f"%{termo}%"])


@app.route("/api/fornecedores_sugestoes")
def api_fornecedores_sugestoes():
    # nome vai digitando, essa rota devolve so um punhado pra lista de sugestao
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])

    sql = """
        SELECT DISTINCT pes.nome AS fornecedor
        FROM public.fornecedor forn
        JOIN public.pessoa pes ON pes.pessoa = forn.pessoa
        WHERE pes.nome ILIKE %s
        ORDER BY pes.nome
        LIMIT 10
    """
    return _consulta_generica(sql, [f"%{termo}%"])


@app.route("/api/produtos")
def api_produtos():
    # um produto por linha (sem join com lote/estoque, que duplicava por causa dos varios lotes) -
    # lote e quantidade por lote vem por fora, sob demanda, em /api/produtos_lotes
    cod_seplag = request.args.get("cod_seplag")
    cod_almox = request.args.get("cod_almox")
    cod_produto = request.args.get("cod_produto")
    nome_produto = request.args.get("nome_produto")
    descricao = request.args.get("descricao")
    lote = request.args.get("lote")
    procedimento_sus = request.args.get("procedimento_sus")
    # produtos eh excecao: mostra o catalogo pra todo mundo, sem restringir pelo armazem do
    # usuario logado (diferente do resto do sistema) - armazem aqui so entra se o usuario
    # escolher manualmente no filtro
    armazem = request.args.get("armazem")
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1

    condicoes = []
    params = []

    if cod_seplag:
        condicoes.append("p.codigoreferencia ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if cod_almox:
        condicoes.append("p.codigo ILIKE %s")
        params.append(f"%{cod_almox}%")
    if cod_produto:
        condicoes.append("p.produto::text ILIKE %s")
        params.append(f"%{cod_produto}%")
    if nome_produto:
        condicoes.append("p.nome ILIKE %s")
        params.append(f"%{nome_produto}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")
    if lote:
        condicoes.append(
            "EXISTS (SELECT 1 FROM public.lote lt WHERE lt.produto = p.produto AND lt.lotefornecedor ILIKE %s)"
        )
        params.append(f"%{lote}%")
    if procedimento_sus:
        condicoes.append("p.referenciasus ILIKE %s")
        params.append(f"%{procedimento_sus}%")
    if armazem:
        fragmento_armazem, params_armazem = _fragmento_filtro_armazem("e2.armazem", None, armazem)
        condicoes.append(f"""EXISTS (
            SELECT 1 FROM public.lote lt2
            JOIN public.estoque e2 ON e2.lote = lt2.lote
            WHERE lt2.produto = p.produto {fragmento_armazem}
        )""")
        params.extend(params_armazem)

    where = f"WHERE {' AND '.join(condicoes)}" if condicoes else ""

    base_from = f"""
        FROM public.produto p
        LEFT JOIN public.classe c ON p.classe = c.classe
        LEFT JOIN public.subgrupo sg ON c.subgrupo = sg.subgrupo
        LEFT JOIN public.unidadeproduto up ON p.unidadeproduto = up.unidadeproduto
        {where}
    """

    tamanho_pagina = 20
    offset = (pagina - 1) * tamanho_pagina

    try:
        sql_contagens = f"""
            SELECT
                count(*) AS total,
                count(*) FILTER (WHERE COALESCE(TRIM(p.codigoreferencia), '') <> '') AS total_cod_seplag,
                count(*) FILTER (WHERE COALESCE(TRIM(p.codigo), '') <> '') AS total_cod_almox,
                count(*) FILTER (WHERE COALESCE(TRIM(p.referenciasus), '') <> '') AS total_procedimento_sus
            {base_from}
        """
        contagens = run_query(sql_contagens, params)[0]
        total = contagens["total"]

        sql_dados = f"""
            SELECT
                p.codigoreferencia AS cod_seplag,
                p.codigo AS cod_almox,
                p.produto AS cod_produto,
                p.nome AS nome_produto,
                p.descricao AS descricao_produto,
                c.descricao AS classe,
                sg.descricao AS sub_grupo,
                up.sigla AS apresentacao,
                p.referenciasus AS procedimento_sus
            {base_from}
            ORDER BY p.produto
            LIMIT %s OFFSET %s
        """
        dados = run_query(sql_dados, params + [tamanho_pagina, offset])
        return jsonify(
            {
                "dados": dados,
                "total": total,
                "total_cod_seplag": contagens["total_cod_seplag"],
                "total_cod_almox": contagens["total_cod_almox"],
                "total_procedimento_sus": contagens["total_procedimento_sus"],
                "pagina": pagina,
                "tamanho_pagina": tamanho_pagina,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/produtos_lotes")
def api_produtos_lotes():
    # lotes de um produto (com dados do fornecedor), carregado so quando o usuario clica na linha
    # se o filtro de lote da tela principal estiver ativo, so traz o(s) lote(s) que batem.
    # produtos eh excecao: sem restricao pelo armazem do usuario logado (ver api_produtos)
    produto = request.args.get("produto")
    lote = request.args.get("lote")
    if not produto:
        return jsonify([])

    condicoes = ["l.produto = %s"]
    params = [produto]

    if lote:
        condicoes.append("l.lotefornecedor ILIKE %s")
        params.append(f"%{lote}%")

    where = " AND ".join(condicoes)

    sql = f"""
        SELECT
            l.lote AS lote_id,
            pj_forn.cnpj AS cnpj,
            pes_forn.nome AS fornecedor,
            pj_forn.nomefantasia AS nome_fantasia,
            l.lotefornecedor AS lote,
            to_char(l.validade, 'DD-MM-YY') AS validade
        FROM public.lote l
        LEFT JOIN public.fornecedor forn ON l.fornecedor = forn.fornecedor
        LEFT JOIN public.pessoa pes_forn ON forn.pessoa = pes_forn.pessoa
        LEFT JOIN public.pessoajuridica pj_forn ON pj_forn.pessoa = forn.pessoa
        WHERE {where}
        ORDER BY l.validade
    """
    return _consulta_generica(sql, params)


@app.route("/api/produtos_notas")
def api_produtos_notas():
    # lote -> estoque -> entradaitem -> entradacabecalho, que ja tem nota/serie/emissao/observacao
    # da propria entrada. Antes passava por um JOIN extra com notacabecalho (casando
    # fornecedor+notafiscal+serienota) pra pegar esses mesmos campos - so que a grande maioria das
    # entradas nao tem notacabecalho correspondente (so ~11% batia, conferido direto no banco), e a
    # tela ficava mostrando "nenhuma nota fiscal encontrada" mesmo quando entradacabecalho tinha o
    # numero da nota. Lendo direto de entradacabecalho (mesma fonte do relatorio de Movimentacoes,
    # que sempre mostrou certo) resolve isso.
    lote_id = request.args.get("lote")
    if not lote_id:
        return jsonify([])

    sql = """
        SELECT DISTINCT
            ec.notafiscal AS numero_nota,
            ec.serienota AS serie,
            to_char(ec.emissaonota, 'DD-MM-YY') AS data_emissao,
            ec.observacao AS observacao,
            ec.emissaonota AS ordenacao
        FROM public.estoque e
        JOIN public.entradaitem ei ON ei.estoque = e.estoque
        JOIN public.entradacabecalho ec ON ec.entradacabecalho = ei.entradacabecalho
        WHERE e.lote = %s AND COALESCE(TRIM(ec.notafiscal), '') <> ''
        ORDER BY ordenacao DESC
    """
    return _consulta_generica(sql, [lote_id])


@app.route("/api/vencidos")
def api_vencidos():
    # igual ao /api/estoque, mas so lista produto com lote vencido (validade < hoje) e estoque > 0
    cod_seplag = request.args.get("cod_seplag")
    cod_almox = request.args.get("cod_almox")
    cod_produto = request.args.get("cod_produto")
    nome_produto = request.args.get("nome_produto")
    descricao = request.args.get("descricao")
    lote = request.args.get("lote")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = request.args.get("armazem")
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1

    condicoes = []
    params = []

    if cod_seplag:
        condicoes.append("p.codigoreferencia ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if cod_almox:
        condicoes.append("p.codigo ILIKE %s")
        params.append(f"%{cod_almox}%")
    if cod_produto:
        condicoes.append("p.produto::text ILIKE %s")
        params.append(f"%{cod_produto}%")
    if nome_produto:
        condicoes.append("p.nome ILIKE %s")
        params.append(f"%{nome_produto}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")
    if lote:
        condicoes.append(
            "EXISTS (SELECT 1 FROM public.lote lt WHERE lt.produto = p.produto AND lt.lotefornecedor ILIKE %s)"
        )
        params.append(f"%{lote}%")

    where = f"WHERE {' AND '.join(condicoes)}" if condicoes else ""

    # filtro de armazem (usuario logado e/ou selecao manual) vem antes na string SQL (dentro da
    # subquery), entao os parametros dele precisam ir antes dos outros na lista - por isso um
    # params_completo separado
    filtro_armazem_usuario, params_armazem = _fragmento_filtro_armazem("e.armazem", usuario_logado, armazem)
    params_completo = params_armazem + params

    base_from = f"""
        FROM public.produto p
        JOIN (
            SELECT lt.produto, SUM(e.quantidade) AS total
            FROM public.lote lt
            JOIN public.estoque e ON e.lote = lt.lote
            JOIN public.armazem arm_e ON arm_e.armazem = e.armazem
            WHERE lt.validade < CURRENT_DATE
            {filtro_armazem_usuario}
            GROUP BY lt.produto
            HAVING SUM(e.quantidade) > 0
        ) venc ON venc.produto = p.produto
        LEFT JOIN public.classe c ON p.classe = c.classe
        LEFT JOIN public.subgrupo sg ON c.subgrupo = sg.subgrupo
        LEFT JOIN public.unidadeproduto up ON p.unidadeproduto = up.unidadeproduto
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        {where}
    """

    tamanho_pagina = 20
    offset = (pagina - 1) * tamanho_pagina

    try:
        sql_contagens = f"""
            SELECT
                count(*) AS total,
                COALESCE(SUM(venc.total), 0) AS total_quantidade_vencida,
                COALESCE(SUM(venc.total * COALESCE(et.customedio, 0)), 0) AS total_valor_vencido
            {base_from}
        """
        contagens = run_query(sql_contagens, params_completo)[0]

        sql_dados = f"""
            SELECT
                p.codigoreferencia AS cod_seplag,
                p.codigo AS cod_almox,
                p.produto AS cod_produto,
                p.nome AS nome_produto,
                p.descricao AS descricao_produto,
                c.descricao AS classe,
                sg.descricao AS sub_grupo,
                up.sigla AS apresentacao,
                p.referenciasus AS procedimento_sus,
                venc.total AS total_estoque,
                et.customedio AS valor_unitario,
                (venc.total * COALESCE(et.customedio, 0)) AS valor_total
            {base_from}
            ORDER BY p.produto
            LIMIT %s OFFSET %s
        """
        dados = run_query(sql_dados, params_completo + [tamanho_pagina, offset])
        return jsonify(
            {
                "dados": dados,
                "total": contagens["total"],
                "total_quantidade_vencida": contagens["total_quantidade_vencida"],
                "total_valor_vencido": contagens["total_valor_vencido"],
                "pagina": pagina,
                "tamanho_pagina": tamanho_pagina,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


def _filtros_vencidos_relatorio(args):
    # where/filtro de armazem compartilhados pelos relatorios de vencidos (por armazem e
    # detalhado) - mesmos filtros de texto/armazem/usuario da tela vencidos.html
    cod_seplag = args.get("cod_seplag")
    cod_almox = args.get("cod_almox")
    cod_produto = args.get("cod_produto")
    nome_produto = args.get("nome_produto")
    descricao = args.get("descricao")
    lote = args.get("lote")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = args.get("armazem")

    condicoes = ["l.validade < CURRENT_DATE", "e.quantidade > 0"]
    params = []

    if cod_seplag:
        condicoes.append("p.codigoreferencia ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if cod_almox:
        condicoes.append("p.codigo ILIKE %s")
        params.append(f"%{cod_almox}%")
    if cod_produto:
        condicoes.append("p.produto::text ILIKE %s")
        params.append(f"%{cod_produto}%")
    if nome_produto:
        condicoes.append("p.nome ILIKE %s")
        params.append(f"%{nome_produto}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")
    if lote:
        condicoes.append("l.lotefornecedor ILIKE %s")
        params.append(f"%{lote}%")

    filtro_armazem, params_armazem = _fragmento_filtro_armazem("arm.armazem", usuario_logado, armazem)
    where = " AND ".join(condicoes)

    return where, filtro_armazem, params + params_armazem


def _dados_vencidos_por_armazem(args):
    # relatorio: quantidade e valor vencido somados POR ARMAZEM (em vez de por produto, como
    # /api/vencidos) - mesmos filtros de texto/armazem/usuario da tela, so troca o agrupamento
    where, filtro_armazem, params = _filtros_vencidos_relatorio(args)
    sql = f"""
        SELECT
            COALESCE(pes_arm.nome, arm.sigla) AS nome_armazem,
            SUM(e.quantidade) AS quantidade_vencida,
            SUM(e.quantidade * COALESCE(et.customedio, 0)) AS valor_vencido
        FROM public.lote l
        JOIN public.estoque e ON e.lote = l.lote
        JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        JOIN public.produto p ON p.produto = l.produto
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        WHERE {where} {filtro_armazem}
        GROUP BY arm.armazem, COALESCE(pes_arm.nome, arm.sigla)
        ORDER BY nome_armazem
    """
    return run_query(sql, params)


@app.route("/api/vencidos_por_armazem")
def api_vencidos_por_armazem():
    return jsonify(_dados_vencidos_por_armazem(request.args))


def _dados_vencidos_detalhado(args):
    # relatorio: TODOS os itens/lotes vencidos (um por lote+armazem, sem paginar) que atendem aos
    # mesmos filtros de vencidos.html - usado nos relatorios pdf/csv, junto com o resumo por armazem
    where, filtro_armazem, params = _filtros_vencidos_relatorio(args)
    sql = f"""
        SELECT
            p.codigoreferencia AS cod_seplag,
            p.codigo AS cod_almox,
            p.produto AS cod_produto,
            p.nome AS nome_produto,
            l.lotefornecedor AS lote,
            to_char(l.validade, 'DD-MM-YY') AS validade,
            COALESCE(pes_arm.nome, arm.sigla) AS nome_armazem,
            e.quantidade AS quantidade,
            et.customedio AS valor_unitario,
            (e.quantidade * COALESCE(et.customedio, 0)) AS valor_total
        FROM public.lote l
        JOIN public.produto p ON p.produto = l.produto
        JOIN public.estoque e ON e.lote = l.lote
        JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        WHERE {where} {filtro_armazem}
        ORDER BY p.nome, l.validade ASC
    """
    return run_query(sql, params)


def _montar_cabecalho_pdf_vencidos(args):
    rotulos = [
        ("cod_seplag", "Cód. Seplag"),
        ("cod_almox", "Cód. Almox"),
        ("cod_produto", "Cód. Produto"),
        ("nome_produto", "Nome do Produto"),
        ("descricao", "Descrição"),
        ("lote", "Lote"),
        ("armazem", "Armazém"),
    ]
    filtros = [f"{rotulo}: {args.get(chave)}" for chave, rotulo in rotulos if args.get(chave)]
    agora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    return [
        f"<b>Gerado em:</b> {agora}",
        f"<b>Filtros aplicados:</b> {' · '.join(filtros) if filtros else 'Nenhum (todos os produtos vencidos)'}",
    ]


def _gerar_pdf_vencidos(args):
    armazens = _dados_vencidos_por_armazem(args)
    itens = _dados_vencidos_detalhado(args)

    total_qtd_armazem = sum(float(item.get("quantidade_vencida") or 0) for item in armazens)
    total_valor_armazem = sum(float(item.get("valor_vencido") or 0) for item in armazens)
    linhas_armazem = [
        [
            item.get("nome_armazem") or "",
            _formatar_quantidade_pdf(item.get("quantidade_vencida")),
            _formatar_moeda_pdf(item.get("valor_vencido")),
        ]
        for item in armazens
    ]
    linha_total_armazem = ["Total Geral", _formatar_quantidade_pdf(total_qtd_armazem), _formatar_moeda_pdf(total_valor_armazem)]

    total_qtd_itens = sum(float(item.get("quantidade") or 0) for item in itens)
    total_valor_itens = sum(float(item.get("valor_total") or 0) for item in itens)
    linhas_itens = [
        [
            item.get("cod_seplag") or "",
            item.get("cod_almox") or "",
            item.get("cod_produto") or "",
            item.get("nome_produto") or "",
            item.get("lote") or "",
            item.get("validade") or "",
            item.get("nome_armazem") or "",
            _formatar_quantidade_pdf(item.get("quantidade")),
            _formatar_moeda_pdf(item.get("valor_unitario")),
            _formatar_moeda_pdf(item.get("valor_total")),
        ]
        for item in itens
    ]
    linha_total_itens = ["Total Geral", "", "", "", "", "", "", _formatar_quantidade_pdf(total_qtd_itens), "", _formatar_moeda_pdf(total_valor_itens)]

    return _montar_pdf_relatorio(
        "Relatório de Produtos Vencidos por Armazém",
        _montar_cabecalho_pdf_vencidos(args),
        [
            {
                "subtitulo": "Por Armazém",
                "cabecalho_tabela": ["Armazém", "Qtde. Vencida", "Valor Vencido"],
                "linhas_tabela": linhas_armazem,
                "largura_colunas": [8 * cm, 4 * cm, 4 * cm],
                "linha_total": linha_total_armazem,
            },
            {
                "subtitulo": "Itens Detalhados",
                "cabecalho_tabela": [
                    "Cód. Seplag",
                    "Cód. Almox",
                    "Cód. Produto",
                    "Nome do Produto",
                    "Lote",
                    "Validade",
                    "Armazém",
                    "Quantidade",
                    "Valor Unitário",
                    "Valor Total",
                ],
                "linhas_tabela": linhas_itens,
                "largura_colunas": [1.8 * cm, 1.8 * cm, 1.8 * cm, 6.5 * cm, 2.0 * cm, 2.0 * cm, 3.5 * cm, 2.0 * cm, 2.2 * cm, 2.2 * cm],
                "linha_total": linha_total_itens,
            },
        ],
    )


def _linhas_vencidos(args):
    itens = _dados_vencidos_detalhado(args)
    cabecalho = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Nome do Produto", "Lote", "Validade", "Armazém", "Quantidade", "Valor Unitário", "Valor Total"]
    linhas = [
        [
            item.get("cod_seplag") or "",
            item.get("cod_almox") or "",
            item.get("cod_produto") or "",
            item.get("nome_produto") or "",
            item.get("lote") or "",
            item.get("validade") or "",
            item.get("nome_armazem") or "",
            _formatar_quantidade_pdf(item.get("quantidade")),
            _formatar_quantidade_pdf(item.get("valor_unitario")),
            _formatar_quantidade_pdf(item.get("valor_total")),
        ]
        for item in itens
    ]
    return cabecalho, linhas


@app.route("/api/vencidos_pdf")
def api_vencidos_pdf():
    # gera o pdf direto (sem pagina html intermediaria pra imprimir) - mesma ideia do pdf de
    # consumo: junta "Por Armazém" e "Itens Detalhados" num pdf so
    if not REPORTLAB_DISPONIVEL:
        return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500

    pdf_bytes = _gerar_pdf_vencidos(request.args)
    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": "attachment; filename=relatorio_produtos_vencidos.pdf"},
    )


@app.route("/api/vencidos_csv")
def api_vencidos_csv():
    # planilha com os itens detalhados (mesmos dados da segunda tabela do pdf)
    conteudo_csv = _escrever_csv(*_linhas_vencidos(request.args))
    return Response(
        conteudo_csv.encode("utf-8"),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=produtos_vencidos.csv"},
    )


@app.route("/api/vencidos_xlsx")
def api_vencidos_xlsx():
    # mesmos dados do csv (ver api_vencidos_csv), so que em .xlsx
    if not OPENPYXL_DISPONIVEL:
        return jsonify({"erro": "Geração de planilha indisponível: biblioteca openpyxl não instalada no servidor."}), 500

    xlsx_bytes = _escrever_xlsx(*_linhas_vencidos(request.args))
    return Response(
        xlsx_bytes,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=produtos_vencidos.xlsx"},
    )


@app.route("/api/vencidos_lotes")
def api_vencidos_lotes():
    # so lotes vencidos (validade < hoje) e com estoque > 0, do que vence ha mais tempo pro mais
    # recente - uma linha POR ARMAZEM (nao soma tudo junto), pra dar pra ver em qual armazem
    # aquele lote vencido esta
    produto = request.args.get("produto")
    lote = request.args.get("lote")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = request.args.get("armazem")
    if not produto:
        return jsonify([])

    condicoes = ["l.produto = %s", "l.validade < CURRENT_DATE"]
    params = [produto]

    if lote:
        condicoes.append("l.lotefornecedor ILIKE %s")
        params.append(f"%{lote}%")

    where = " AND ".join(condicoes)

    # o filtro de armazem fica dentro da subquery eq, que aparece antes do WHERE de fora no
    # texto do SQL - por isso os parametros dela vao primeiro na lista
    filtro_armazem_usuario, params_armazem = _fragmento_filtro_armazem("e.armazem", usuario_logado, armazem)
    params_completo = params_armazem + params

    sql = f"""
        SELECT
            l.lote AS lote_id,
            pj_forn.cnpj AS cnpj,
            pes_forn.nome AS fornecedor,
            pj_forn.nomefantasia AS nome_fantasia,
            l.lotefornecedor AS lote,
            to_char(l.validade, 'DD-MM-YY') AS validade,
            eq.nome_armazem AS nome_armazem,
            eq.quantidade AS quantidade,
            et.customedio AS valor_unitario,
            (eq.quantidade * COALESCE(et.customedio, 0)) AS valor_total
        FROM public.lote l
        LEFT JOIN public.fornecedor forn ON l.fornecedor = forn.fornecedor
        LEFT JOIN public.pessoa pes_forn ON forn.pessoa = pes_forn.pessoa
        LEFT JOIN public.pessoajuridica pj_forn ON pj_forn.pessoa = forn.pessoa
        LEFT JOIN public.estoquetotal et ON et.produto = l.produto
        JOIN (
            SELECT e.lote, arm_e.armazem, COALESCE(pes_arm_e.nome, arm_e.sigla) AS nome_armazem, SUM(e.quantidade) AS quantidade
            FROM public.estoque e
            JOIN public.armazem arm_e ON arm_e.armazem = e.armazem
            LEFT JOIN public.pessoa pes_arm_e ON pes_arm_e.pessoa = arm_e.pessoa
            WHERE TRUE
            {filtro_armazem_usuario}
            GROUP BY e.lote, arm_e.armazem, COALESCE(pes_arm_e.nome, arm_e.sigla)
            HAVING SUM(e.quantidade) > 0
        ) eq ON eq.lote = l.lote
        WHERE {where}
        ORDER BY l.validade ASC
    """
    return _consulta_generica(sql, params_completo)


def _consulta_sem_jit(sql, params):
    # consultas de reconstrucao de saldo (varrem o diario inteiro, varias CTEs): o JIT do postgres
    # gastava mais tempo compilando a consulta do que executando (movimentacao do hospital num mes:
    # 9,6s com JIT, 3,9s sem). SET LOCAL so vale pra transacao dessa consulta - o resto do sistema
    # continua com a configuracao do servidor
    return run_query("SET LOCAL jit = off; " + sql, params)


# saldo de cada linha de estoque (lote x armazem) no fim de um dia passado. nao existe snapshot, e
# reconstruir PRA FRENTE (soma de entradas - saidas desde sempre) nao fecha: inventario (diario
# tipo 'I', contagem absoluta) nao passa por entradaitem/saidaitem, e houve zeramento em massa
# direto no banco (estoque._update 2025-12-11) sem movimento nenhum - a regressao antiga mostrava
# no armazem produto que ja tinha saido dele (ex.: 781 produtos a mais no ALMOXARIFADO CENTRAL).
# por isso reconstroi PRA TRAS, a partir de um saldo conhecido: o primeiro inventario depois da
# data (se houver) ou o estoque atual (estoque.quantidade), desfazendo os movimentos (diario E/S)
# entre a data e esse ponto. exato pra datas depois do zeramento de 2025-12-11 (99,6% dos
# inventarios batem); antes dele, quem nao teve inventario no meio continua aproximado.
# dois %s, ambos a data da posicao
SQL_SALDO_ESTOQUE_NA_DATA = """
    WITH ancora AS (
        SELECT DISTINCT ON (d.estoque) d.estoque, d.diario, d._creation, d.quantidade
        FROM public.diario d
        WHERE d.tipo = 'I' AND d._creation >= (%s::date + 1)
        ORDER BY d.estoque, d._creation, d.diario
    ),
    movimento_depois AS (
        SELECT d.estoque, SUM(CASE WHEN d.tipo = 'E' THEN d.quantidade ELSE -d.quantidade END) AS delta
        FROM public.diario d
        LEFT JOIN ancora a ON a.estoque = d.estoque
        WHERE d.tipo IN ('E', 'S') AND d._creation >= (%s::date + 1)
          AND (a.estoque IS NULL OR (d._creation, d.diario) < (a._creation, a.diario))
        GROUP BY d.estoque
    )
    SELECT e.estoque, COALESCE(a.quantidade, e.quantidade) - COALESCE(m.delta, 0) AS quantidade
    FROM public.estoque e
    LEFT JOIN ancora a ON a.estoque = e.estoque
    LEFT JOIN movimento_depois m ON m.estoque = e.estoque
"""


def _condicoes_produto_estoque(args):
    # filtros por produto (codigos, nome, descricao, lote, classe, subgrupo) da tela de estoque -
    # compartilhados pela lista/posicao de estoque (_filtros_estoque) e pela movimentacao de
    # estoque (_filtros_movimentacao_estoque). aliases esperados: p (produto), c (classe),
    # sg (subgrupo). retorna (condicoes, params). sem_seplag=1 / sem_almox=1: so produto com o
    # codigo vazio ou nulo - botoes "Sem Cód. Seplag" / "Sem Cód. Almox" de estoque.html (os dois
    # ligados = sem nenhum dos dois)
    cod_seplag = args.get("cod_seplag")
    cod_almox = args.get("cod_almox")
    cod_produto = args.get("cod_produto")
    nome_produto = args.get("nome_produto")
    descricao = args.get("descricao")
    lote = args.get("lote")
    classe = args.get("classe")
    subgrupo = args.get("subgrupo")

    condicoes = []
    params = []

    if cod_seplag:
        condicoes.append("p.codigoreferencia ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if cod_almox:
        condicoes.append("p.codigo ILIKE %s")
        params.append(f"%{cod_almox}%")
    if cod_produto:
        condicoes.append("p.produto::text ILIKE %s")
        params.append(f"%{cod_produto}%")
    if nome_produto:
        condicoes.append("p.nome ILIKE %s")
        params.append(f"%{nome_produto}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")
    if lote:
        condicoes.append(
            "EXISTS (SELECT 1 FROM public.lote lt WHERE lt.produto = p.produto AND lt.lotefornecedor ILIKE %s)"
        )
        params.append(f"%{lote}%")
    if classe:
        condicoes.append("c.descricao ILIKE %s")
        params.append(f"%{classe}%")
    if subgrupo:
        condicoes.append("sg.descricao ILIKE %s")
        params.append(f"%{subgrupo}%")
    if args.get("sem_seplag") == "1":
        condicoes.append("COALESCE(TRIM(p.codigoreferencia), '') = ''")
    if args.get("sem_almox") == "1":
        condicoes.append("COALESCE(TRIM(p.codigo), '') = ''")

    return condicoes, params


# lista do controle de estoque (/api/estoque) tambem mostra produto com estoque zerado que teve
# alguma movimentacao (entrada, saida ou inventario) nesse periodo pra tras
MESES_MOVIMENTACAO_ESTOQUE_ZERADO = 6


def _filtros_estoque(args, data_posicao=None, incluir_zerados_recentes=False):
    # monta o WHERE/FROM comuns a /api/estoque (paginado) e ao relatorio de posicao de estoque
    # (pdf, sem paginacao) - so lista quem tem estoque > 0 (soma de todos os lotes, sem separar
    # por lote). incluir_zerados_recentes: tambem quem esta zerado mas movimentou nos ultimos
    # MESES_MOVIMENTACAO_ESTOQUE_ZERADO meses (so a lista da tela; posicao/valor total nao) -
    # est.ultima_movimentacao vem preenchida nesse caso. origem do lote: "cd" = fornecedor 13276609 (CENTRO DE DISTRIBUICAO SESA / C.D
    # SESA), "hospital" = qualquer outro fornecedor (ou sem fornecedor). data_posicao (dia
    # passado, "AAAA-MM-DD"): quantidade vem de SQL_SALDO_ESTOQUE_NA_DATA em vez do saldo atual -
    # mesmos filtros (inclusive armazem) nos dois casos
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = args.get("armazem")
    origem = args.get("origem")

    condicoes, params = _condicoes_produto_estoque(args)

    where = f"WHERE {' AND '.join(condicoes)}" if condicoes else ""

    # filtro de armazem (usuario logado e/ou selecao manual) vem antes na string SQL (dentro da
    # subquery), entao os parametros dele precisam ir antes dos outros na lista - por isso um
    # params_completo separado. associacao produto x armazem agora passa por estoquearmazem (tabela
    # de registro/parametrizacao, a mesma usada em abastecimento/estoque_critico) em vez do armazem onde
    # o lote fisico (estoque.armazem) por acaso esta - a quantidade exibida/somada continua vindo do
    # lote (precisa disso pra manter a quebra CD/Hospital, que so existe no nivel de lote/fornecedor)
    filtro_armazem_usuario, params_armazem = _fragmento_filtro_armazem("ea.armazem", usuario_logado, armazem)

    if data_posicao:
        join_saldo = f"JOIN ({SQL_SALDO_ESTOQUE_NA_DATA}) saldo ON saldo.estoque = e.estoque"
        coluna_quantidade = "saldo.quantidade"
        params_saldo = [data_posicao, data_posicao]
    else:
        join_saldo = ""
        coluna_quantidade = "e.quantidade"
        params_saldo = []
    if incluir_zerados_recentes:
        # ultimo movimento de cada linha de estoque dentro da janela - quem nao aparece aqui nao
        # movimentou nesse periodo
        join_movimento = f"""
            LEFT JOIN (
                SELECT d.estoque, MAX(d._creation) AS ultima
                FROM public.diario d
                WHERE d._creation >= CURRENT_DATE - INTERVAL '{MESES_MOVIMENTACAO_ESTOQUE_ZERADO} months'
                GROUP BY d.estoque
            ) mov_recente ON mov_recente.estoque = e.estoque"""
        coluna_ultima = "MAX(mov_recente.ultima)"
        condicao_total = f"SUM({coluna_quantidade}) > 0 OR MAX(mov_recente.ultima) IS NOT NULL"
    else:
        join_movimento = ""
        coluna_ultima = "NULL::timestamp"
        condicao_total = f"SUM({coluna_quantidade}) > 0"
    params_completo = params_saldo + params_armazem + params

    filtro_origem = ""
    if origem == "cd":
        filtro_origem = "AND lt.fornecedor = 13276609"
    elif origem == "hospital":
        filtro_origem = "AND (lt.fornecedor IS NULL OR lt.fornecedor <> 13276609)"

    base_from = f"""
        FROM public.produto p
        JOIN (
            SELECT lt.produto, SUM({coluna_quantidade}) AS total, {coluna_ultima} AS ultima_movimentacao
            FROM public.lote lt
            JOIN public.estoque e ON e.lote = lt.lote
            JOIN public.estoquearmazem ea ON ea.produto = lt.produto AND ea.armazem = e.armazem
            {join_saldo}
            {join_movimento}
            WHERE 1=1
            {filtro_armazem_usuario}
            {filtro_origem}
            GROUP BY lt.produto
            HAVING {condicao_total}
        ) est ON est.produto = p.produto
        LEFT JOIN public.classe c ON p.classe = c.classe
        LEFT JOIN public.subgrupo sg ON c.subgrupo = sg.subgrupo
        LEFT JOIN public.unidadeproduto up ON p.unidadeproduto = up.unidadeproduto
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        {where}
    """

    return base_from, params_completo


#  colunas que o cabecalho da tabela de produtos (estoque.html) deixa ordenar, com as setas
# ascendente/descendente - chave eh o que o front manda em "ordenar_por", valor eh o nome da
# coluna dentro da CTE "filtrado" (nomes fixos, nunca interpolados direto do usuario - evita
# SQL injection no ORDER BY)
COLUNAS_ORDENACAO_ESTOQUE = {
    "cod_seplag": "cod_seplag",
    "cod_almox": "cod_almox",
    "cod_produto": "cod_produto",
    "nome_produto": "nome_produto",
    "descricao_produto": "descricao_produto",
    "classe": "classe",
    "sub_grupo": "sub_grupo",
    "apresentacao": "apresentacao",
    "procedimento_sus": "procedimento_sus",
    "total_estoque": "total_estoque",
    "custo_medio": "custo_medio",
    "valor_total": "valor_total",
}


@app.route("/api/estoque")
def api_estoque():
    base_from, params_completo = _filtros_estoque(request.args, incluir_zerados_recentes=True)
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1

    tamanho_pagina = 10
    offset = (pagina - 1) * tamanho_pagina

    coluna_ordenacao = COLUNAS_ORDENACAO_ESTOQUE.get(request.args.get("ordenar_por"), "cod_produto")
    direcao_ordenacao = "DESC" if request.args.get("ordenar_direcao") == "desc" else "ASC"

    try:
        # total e dados numa unica passada: o JOIN pesado (base_from) roda uma vez so, numa CTE
        # materializada, e tanto a contagem quanto a pagina saem dela - antes rodava o mesmo JOIN
        # duas vezes (uma so pra contar, outra pra paginar). total_geral vem de uma subquery
        # separada da pagina, pra continuar certo mesmo quando a pagina pedida vier vazia
        sql_dados = f"""
            WITH filtrado AS MATERIALIZED (
                SELECT
                    p.codigoreferencia AS cod_seplag,
                    p.codigo AS cod_almox,
                    p.produto AS cod_produto,
                    p.nome AS nome_produto,
                    p.descricao AS descricao_produto,
                    c.descricao AS classe,
                    sg.descricao AS sub_grupo,
                    up.sigla AS apresentacao,
                    p.referenciasus AS procedimento_sus,
                    est.total AS total_estoque,
                    et.customedio AS custo_medio,
                    (est.total * et.customedio) AS valor_total,
                    to_char(est.ultima_movimentacao, 'DD/MM/YY') AS ultima_movimentacao,
                    {SQL_PRODUTO_TEM_CONTRATO_VALIDO} AS tem_contrato
                {base_from}
            )
            SELECT
                (SELECT count(*) FROM filtrado) AS total_geral,
                (SELECT count(*) FILTER (WHERE COALESCE(TRIM(cod_seplag), '') <> '') FROM filtrado) AS total_cod_seplag,
                (SELECT count(*) FILTER (WHERE COALESCE(TRIM(cod_almox), '') <> '') FROM filtrado) AS total_cod_almox,
                (SELECT count(*) FILTER (WHERE COALESCE(TRIM(procedimento_sus), '') <> '') FROM filtrado) AS total_procedimento_sus,
                COALESCE((
                    SELECT json_agg(pagina.* ORDER BY pagina.{coluna_ordenacao} {direcao_ordenacao} NULLS LAST)
                    FROM (
                        SELECT f.*,
                            {_sql_saldo_vigente("f.cod_produto", "S")} AS saldo_ata_vigente,
                            {_sql_saldo_vigente("f.cod_produto", "N")} AS saldo_contrato_vigente
                        FROM filtrado f
                        ORDER BY {coluna_ordenacao} {direcao_ordenacao} NULLS LAST
                        LIMIT %s OFFSET %s
                    ) pagina
                ), '[]'::json) AS dados_json
        """
        resultado = _consulta_sem_jit(sql_dados, params_completo + [tamanho_pagina, offset])[0]
        return jsonify(
            {
                "dados": resultado["dados_json"],
                "total": resultado["total_geral"],
                "total_cod_seplag": resultado["total_cod_seplag"],
                "total_cod_almox": resultado["total_cod_almox"],
                "total_procedimento_sus": resultado["total_procedimento_sus"],
                "pagina": pagina,
                "tamanho_pagina": tamanho_pagina,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/estoque_valor_total")
def api_estoque_valor_total():
    # soma de valor_total (quantidade * custo medio) dos produtos que batem com os filtros atuais
    # - usado pelos badges de "Valor Total"/"Valor Total CD"/"Valor Total Hospital" na sessao
    # "Ações" de estoque.html (origem segue o mesmo padrao "cd"/"hospital" do resto da tela)
    base_from, params = _filtros_estoque(request.args)
    sql = f"""
        SELECT COALESCE(SUM(est.total * et.customedio), 0) AS valor_total
        {base_from}
    """
    resultado = run_query(sql, params)[0]
    return jsonify({"valor_total": float(resultado["valor_total"] or 0)})


def _dados_estoque_sem_paginacao(args, origem, data_posicao=None):
    # mesma consulta de /api/estoque, sem paginar - usado no relatorio de posicao de estoque
    # (pdf), que precisa da lista inteira de uma vez, sempre com origem fixa (cd ou hospital).
    # data_posicao: ver _filtros_estoque
    args_com_origem = {**args.to_dict(), "origem": origem}
    base_from, params = _filtros_estoque(args_com_origem, data_posicao)
    sql = f"""
        SELECT
            p.codigoreferencia AS cod_seplag,
            p.codigo AS cod_almox,
            p.produto AS cod_produto,
            p.nome AS nome_produto,
            p.descricao AS descricao_produto,
            est.total AS total_estoque,
            et.customedio AS custo_medio,
            (est.total * et.customedio) AS valor_total
        {base_from}
        ORDER BY p.nome
    """
    return _consulta_sem_jit(sql, params) if data_posicao else run_query(sql, params)


def _montar_cabecalho_pdf_estoque(args, data_posicao=None):
    rotulos = [
        ("cod_seplag", "Cód. Seplag"),
        ("cod_almox", "Cód. Almox"),
        ("cod_produto", "Cód. Produto"),
        ("nome_produto", "Nome do Produto"),
        ("descricao", "Descrição"),
        ("lote", "Lote"),
        ("subgrupo", "Subgrupo"),
        ("armazem", "Armazém"),
    ]
    filtros = [f"{rotulo}: {args.get(chave)}" for chave, rotulo in rotulos if args.get(chave)]
    if args.get("sem_seplag") == "1":
        filtros.append("Sem Cód. Seplag")
    if args.get("sem_almox") == "1":
        filtros.append("Sem Cód. Almox")
    agora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    linhas = [f"<b>Gerado em:</b> {agora}"]
    if data_posicao:
        data_formatada = datetime.date.fromisoformat(data_posicao).strftime("%d/%m/%Y")
        linhas.append(f"<b>Posição em:</b> {data_formatada}")
    linhas.append(f"<b>Filtros aplicados:</b> {' · '.join(filtros) if filtros else 'Nenhum (todo o estoque)'}")
    return linhas


def _bloco_pdf_estoque_posicao(titulo, produtos):
    cabecalho_tabela = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto", "Descrição", "Total em Estoque", "Custo Médio", "Valor Total"]
    # numericas largas o bastante pro "Total Geral" com 4 casas (ex.: "R$ 43.179.527,9234")
    larguras = [1.8 * cm, 1.8 * cm, 1.8 * cm, 5.9 * cm, 7.5 * cm, 2.4 * cm, 2.4 * cm, 2.8 * cm]

    total_estoque = 0.0
    total_valor = 0.0
    linhas_tabela = []
    for item in produtos:
        total_estoque += float(item.get("total_estoque") or 0)
        total_valor += float(item.get("valor_total") or 0)
        linhas_tabela.append(
            [
                item.get("cod_seplag") or "",
                item.get("cod_almox") or "",
                item.get("cod_produto") or "",
                item.get("nome_produto") or "",
                _truncar_descricao_pdf(item.get("descricao_produto")),
                _quantidade_estoque(item.get("total_estoque")),
                _moeda_estoque(item.get("custo_medio")),
                _moeda_estoque(item.get("valor_total")),
            ]
        )

    linha_total = ["Total Geral", "", "", "", "", _quantidade_estoque(total_estoque), "", _moeda_estoque(total_valor)]

    return {
        "subtitulo": titulo,
        "cabecalho_tabela": cabecalho_tabela,
        "linhas_tabela": linhas_tabela,
        "largura_colunas": larguras,
        "linha_total": linha_total,
    }


def _gerar_pdf_estoque_posicao(args, data_posicao, hoje):
    # posicao de estoque: quantidade que tinha em estoque de cada produto numa data (hoje por
    # padrao), somada entre todos os lotes (sem separar por lote), dividida em dois blocos -
    # produto do CD e produto do hospital (mesmo criterio de origem usado no resto da tela de
    # estoque). pra hoje usa o estoque atual; pra data passada reconstroi o saldo a partir dele
    # (ver SQL_SALDO_ESTOQUE_NA_DATA) - mesmos filtros nos dois casos
    data_historica = None if data_posicao == hoje else data_posicao
    produtos_cd = _dados_estoque_sem_paginacao(args, "cd", data_historica)
    produtos_hospital = _dados_estoque_sem_paginacao(args, "hospital", data_historica)

    data_formatada = datetime.date.fromisoformat(data_posicao).strftime("%d/%m/%Y")
    return _montar_pdf_relatorio(
        f"Relatório de Posição de Estoque - {data_formatada}",
        _montar_cabecalho_pdf_estoque(args, data_posicao),
        _blocos_cd_hospital(
            produtos_cd,
            _bloco_pdf_estoque_posicao("Produtos do CD", produtos_cd),
            _bloco_pdf_estoque_posicao("Produtos do Hospital", produtos_hospital),
        ),
    )


@app.route("/api/estoque_posicao_pdf")
def api_estoque_posicao_pdf():
    if not REPORTLAB_DISPONIVEL:
        return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500

    hoje = datetime.date.today().isoformat()
    data_posicao = request.args.get("data_posicao") or hoje
    try:
        if datetime.date.fromisoformat(data_posicao) > datetime.date.today():
            return jsonify({"erro": "A data da posição de estoque não pode ser no futuro."}), 400
    except ValueError:
        return jsonify({"erro": "Data inválida."}), 400

    pdf_bytes = _gerar_pdf_estoque_posicao(request.args, data_posicao, hoje)
    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": "attachment; filename=posicao_estoque.pdf"},
    )


# movimentos (diario E/S) que entram na movimentacao de estoque (sintetica e analitica): estorno
# gera um movimento contrario (saida cancelada -> entrada de estorno apontada por
# saidacabecalho.estorno; entrada cancelada -> saida de estorno apontada por
# entradacabecalho.estorno) - os dois lados do par ficam de fora, senao a mesma quantidade aparece
# como entrada E como saida. JOINS vai logo depois de "FROM public.diario d"; CONDICOES (dois %s:
# data inicial e data final, inclusive) entra no WHERE
SQL_DIARIO_JOINS_ESTORNO = """
    LEFT JOIN public.entradacabecalho ec ON ec.entradacabecalho = d.entradacabecalho
    LEFT JOIN public.saidacabecalho sc ON sc.saidacabecalho = d.saidacabecalho
    LEFT JOIN (
        SELECT DISTINCT estorno FROM public.saidacabecalho WHERE status = 'E' AND estorno IS NOT NULL
    ) entrada_estorno ON entrada_estorno.estorno = d.entradacabecalho
    LEFT JOIN (
        SELECT DISTINCT estorno FROM public.entradacabecalho WHERE status = 'E' AND estorno IS NOT NULL
    ) saida_estorno ON saida_estorno.estorno = d.saidacabecalho
"""
SQL_DIARIO_CONDICOES_PERIODO = """
    d.tipo IN ('E', 'S')
    AND d._creation >= %s::date AND d._creation < (%s::date + 1)
    AND NOT (d.tipo = 'E' AND (ec.status = 'E' OR entrada_estorno.estorno IS NOT NULL))
    AND NOT (d.tipo = 'S' AND (sc.status = 'E' OR saida_estorno.estorno IS NOT NULL))
"""

SQL_MOVIMENTO_ESTOQUE_PERIODO = f"""
    SELECT
        d.estoque,
        SUM(d.quantidade) FILTER (WHERE d.tipo = 'E') AS quantidade_entrada,
        SUM(d.quantidade * d.custounitario) FILTER (WHERE d.tipo = 'E') AS valor_entrada,
        SUM(d.quantidade) FILTER (WHERE d.tipo = 'S') AS quantidade_saida,
        SUM(d.quantidade * d.custounitario) FILTER (WHERE d.tipo = 'S') AS valor_saida
    FROM public.diario d
    {SQL_DIARIO_JOINS_ESTORNO}
    WHERE {SQL_DIARIO_CONDICOES_PERIODO}
    GROUP BY d.estoque
"""


# custo medio de cada produto vigente numa data: o custo unitario de saida (diario S) eh o custo
# medio do produto naquele momento, entao vale o da ultima saida antes da data (entrada e
# inventario nao servem: o custo deles eh o preco do lote, nao o custo medio). so olha o ano
# anterior a data - buscar no historico inteiro deixava a consulta ~8x mais lenta e pegava preco
# de anos atras em produto parado; sem saida nesse ano, quem usa cai no custo medio atual
# (estoquetotal). dois %s, ambos a data limite (exclusiva)
SQL_CUSTO_MEDIO_NA_DATA = """
    SELECT DISTINCT ON (lt_c.produto) lt_c.produto, d.custounitario
    FROM public.diario d
    JOIN public.estoque e_c ON e_c.estoque = d.estoque
    JOIN public.lote lt_c ON lt_c.lote = e_c.lote
    WHERE d.tipo = 'S' AND d._creation < %s::date AND d._creation >= (%s::date - 365)
    ORDER BY lt_c.produto, d._creation DESC, d.diario DESC
"""


def _validar_periodo_movimentacao(args):
    # retorna (data_inicio, data_fim, erro) - periodo obrigatorio, sem data no futuro
    data_inicio = args.get("data_inicio")
    data_fim = args.get("data_fim")
    if not data_inicio or not data_fim:
        return None, None, "Informe Data Início e Data Fim."
    try:
        inicio = datetime.date.fromisoformat(data_inicio)
        fim = datetime.date.fromisoformat(data_fim)
    except ValueError:
        return None, None, "Data inválida."
    if inicio > fim:
        return None, None, "A Data Início não pode ser depois da Data Fim."
    if fim > datetime.date.today():
        return None, None, "A Data Fim não pode ser no futuro."
    return inicio, fim, None


def _filtros_movimentacao_estoque(args, data_inicio, data_fim):
    # movimentacao de estoque por produto num periodo: estoque no inicio do primeiro dia (saldo
    # no fim do dia anterior, ver SQL_SALDO_ESTOQUE_NA_DATA) + entradas e saidas do periodo
    # (SQL_MOVIMENTO_ESTOQUE_PERIODO), separado por origem do lote (cd/hospital, mesmo criterio
    # do resto da tela de estoque). mesmo filtro de armazem da posicao de estoque (estoquearmazem
    # + armazem da linha de estoque). entra quem tinha estoque no inicio ou movimentou no periodo.
    # quantidade/valor seguem o diario com a data em que o movimento foi gravado (_creation) - a
    # mesma base da reconstrucao do saldo inicial. qtde final = posicao real no fim da data final
    # (mesmo numero do relatorio de posicao de estoque nesse dia) - normalmente eh inicial +
    # entradas - saidas, mas inventario no periodo acerta o saldo sem passar por entrada/saida.
    # valor inicial/final = quantidade x custo medio do produto vigente no inicio/fim do periodo
    # (ver SQL_CUSTO_MEDIO_NA_DATA)
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    filtro_armazem, params_armazem = _fragmento_filtro_armazem("ea.armazem", usuario_logado, args.get("armazem"))
    condicoes, params_produto = _condicoes_produto_estoque(args)
    where = f"WHERE {' AND '.join(condicoes)}" if condicoes else ""

    dia_anterior = (data_inicio - datetime.timedelta(days=1)).isoformat()
    inicio = data_inicio.isoformat()
    fim = data_fim.isoformat()
    dia_seguinte = (data_fim + datetime.timedelta(days=1)).isoformat()
    params = (
        [dia_anterior, dia_anterior]  # saldo_inicial
        + [inicio, fim]  # movimento
        + [inicio, inicio]  # custo_inicial (antes do inicio do periodo)
        + [fim, fim]  # saldo_final
        + [dia_seguinte, dia_seguinte]  # custo_final (ate o fim da data final)
        + params_armazem
        + params_produto
    )

    sql = f"""
        WITH saldo_inicial AS ({SQL_SALDO_ESTOQUE_NA_DATA}),
        movimento AS ({SQL_MOVIMENTO_ESTOQUE_PERIODO}),
        custo_inicial AS ({SQL_CUSTO_MEDIO_NA_DATA}),
        saldo_final AS ({SQL_SALDO_ESTOQUE_NA_DATA}),
        custo_final AS ({SQL_CUSTO_MEDIO_NA_DATA}),
        por_produto AS (
            SELECT
                lt.produto,
                CASE WHEN lt.fornecedor = 13276609 THEN 'cd' ELSE 'hospital' END AS origem,
                SUM(COALESCE(si.quantidade, 0)) AS quantidade_inicial,
                SUM(COALESCE(m.quantidade_entrada, 0)) AS quantidade_entrada,
                SUM(COALESCE(m.valor_entrada, 0)) AS valor_entrada,
                SUM(COALESCE(m.quantidade_saida, 0)) AS quantidade_saida,
                SUM(COALESCE(m.valor_saida, 0)) AS valor_saida,
                SUM(COALESCE(sf.quantidade, 0)) AS quantidade_final
            FROM public.lote lt
            JOIN public.estoque e ON e.lote = lt.lote
            JOIN public.estoquearmazem ea ON ea.produto = lt.produto AND ea.armazem = e.armazem
            LEFT JOIN saldo_inicial si ON si.estoque = e.estoque
            LEFT JOIN movimento m ON m.estoque = e.estoque
            LEFT JOIN saldo_final sf ON sf.estoque = e.estoque
            WHERE 1=1
            {filtro_armazem}
            GROUP BY 1, 2
            HAVING SUM(COALESCE(si.quantidade, 0)) <> 0
                OR SUM(COALESCE(m.quantidade_entrada, 0)) <> 0
                OR SUM(COALESCE(m.quantidade_saida, 0)) <> 0
                OR SUM(COALESCE(sf.quantidade, 0)) <> 0
        )
        SELECT
            mv.origem,
            p.codigoreferencia AS cod_seplag,
            p.codigo AS cod_almox,
            p.produto AS cod_produto,
            p.nome AS nome_produto,
            p.descricao AS descricao_produto,
            mv.quantidade_inicial,
            mv.quantidade_inicial * COALESCE(custo_inicial.custounitario, et.customedio, 0) AS valor_inicial,
            mv.quantidade_entrada,
            mv.valor_entrada,
            mv.quantidade_saida,
            mv.valor_saida,
            mv.quantidade_final,
            mv.quantidade_final * COALESCE(custo_final.custounitario, et.customedio, 0) AS valor_final
        FROM por_produto mv
        JOIN public.produto p ON p.produto = mv.produto
        LEFT JOIN public.estoquetotal et ON et.produto = mv.produto
        LEFT JOIN custo_inicial ON custo_inicial.produto = mv.produto
        LEFT JOIN custo_final ON custo_final.produto = mv.produto
        LEFT JOIN public.classe c ON p.classe = c.classe
        LEFT JOIN public.subgrupo sg ON c.subgrupo = sg.subgrupo
        {where}
        ORDER BY p.nome
    """
    return sql, params


CAMPOS_TOTAL_MOVIMENTACAO = [
    "quantidade_inicial", "valor_inicial", "quantidade_entrada", "valor_entrada",
    "quantidade_saida", "valor_saida", "quantidade_final", "valor_final",
]


def _dados_movimentacao_estoque(args):
    # retorna ({"cd": [...], "hospital": [...]}, erro)
    data_inicio, data_fim, erro = _validar_periodo_movimentacao(args)
    if erro:
        return None, erro
    sql, params = _filtros_movimentacao_estoque(args, data_inicio, data_fim)
    por_origem = {"cd": [], "hospital": []}
    for linha in _consulta_sem_jit(sql, params):
        por_origem[linha.pop("origem")].append(linha)
    return por_origem, None


def _totais_movimentacao(itens):
    return {campo: sum(float(item.get(campo) or 0) for item in itens) for campo in CAMPOS_TOTAL_MOVIMENTACAO}


@app.route("/api/movimentacao_estoque")
def api_movimentacao_estoque():
    # lista inteira (um produto por linha, no maximo alguns milhares) - a tela pagina no navegador,
    # assim a consulta pesada (varre o diario) roda uma vez so por filtro
    try:
        por_origem, erro = _dados_movimentacao_estoque(request.args)
    except Exception as erro_consulta:
        return jsonify({"erro": str(erro_consulta)}), 500
    if erro:
        return jsonify({"erro": erro}), 400
    return jsonify(
        {
            origem: {"dados": itens, "totais": _totais_movimentacao(itens)}
            for origem, itens in por_origem.items()
        }
    )


CABECALHO_MOVIMENTACAO = [
    "Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto", "Descrição", "Qtde. Inicial", "Valor Inicial",
    "Qtde. Entrada", "Valor Entrada", "Qtde. Saída", "Valor Saída", "Qtde. Final", "Valor Final",
]


def _celulas_movimentacao(item, descricao, formatar_valor=_quantidade_estoque):
    # pdf mostra valor com "R$" (_moeda_estoque); csv/planilha so o numero
    return [
        item.get("cod_seplag") or "",
        item.get("cod_almox") or "",
        item.get("cod_produto") or "",
        item.get("nome_produto") or "",
        descricao,
        _quantidade_estoque(item.get("quantidade_inicial")),
        formatar_valor(item.get("valor_inicial")),
        _quantidade_estoque(item.get("quantidade_entrada")),
        formatar_valor(item.get("valor_entrada")),
        _quantidade_estoque(item.get("quantidade_saida")),
        formatar_valor(item.get("valor_saida")),
        _quantidade_estoque(item.get("quantidade_final")),
        formatar_valor(item.get("valor_final")),
    ]


def _bloco_pdf_movimentacao(titulo, itens):
    # 13 colunas na pagina: descricao estreita, entao truncada bem mais curta que nos outros
    # relatorios (com 120 caracteres cada linha ficava com ~10 linhas de altura) - a descricao
    # inteira continua no csv/planilha
    linhas = [
        _celulas_movimentacao(item, _truncar_descricao_pdf(item.get("descricao_produto"), 70), _moeda_estoque)
        for item in itens
    ]
    totais = _totais_movimentacao(itens)
    return {
        "subtitulo": titulo,
        "cabecalho_tabela": CABECALHO_MOVIMENTACAO,
        "linhas_tabela": linhas,
        # 13 colunas: espaco interno menor (3pt em vez de 6) e colunas de quantidade/valor largas o
        # bastante pra linha "Total Geral" com 4 casas (ex.: "R$ -20.776.800,0000") nao estourar
        "largura_colunas": [1.15 * cm, 1.15 * cm, 1.4 * cm, 2.4 * cm, 2.4 * cm] + [2.1 * cm, 2.55 * cm] * 4,
        "padding_horizontal": 3,
        "linha_total": [
            "Total Geral", "", "", "", "",
            _quantidade_estoque(totais["quantidade_inicial"]),
            _moeda_estoque(totais["valor_inicial"]),
            _quantidade_estoque(totais["quantidade_entrada"]),
            _moeda_estoque(totais["valor_entrada"]),
            _quantidade_estoque(totais["quantidade_saida"]),
            _moeda_estoque(totais["valor_saida"]),
            _quantidade_estoque(totais["quantidade_final"]),
            _moeda_estoque(totais["valor_final"]),
        ],
    }


def _blocos_planilha_movimentacao(por_origem):
    # csv/planilha: descricao inteira (sem truncar, nao tem limite de altura de linha)
    def bloco(titulo, itens):
        return (titulo, CABECALHO_MOVIMENTACAO, [_celulas_movimentacao(item, item.get("descricao_produto") or "") for item in itens])

    return _blocos_cd_hospital(
        por_origem["cd"],
        bloco("Produtos do CD", por_origem["cd"]),
        bloco("Produtos do Hospital", por_origem["hospital"]),
    )


def _montar_cabecalho_pdf_movimentacao(args):
    rotulos = [
        ("cod_seplag", "Cód. Seplag"),
        ("cod_almox", "Cód. Almox"),
        ("cod_produto", "Cód. Produto"),
        ("nome_produto", "Nome do Produto"),
        ("descricao", "Descrição"),
        ("lote", "Lote"),
        ("classe", "Classe"),
        ("subgrupo", "Subgrupo"),
        ("armazem", "Armazém"),
    ]
    filtros = [f"{rotulo}: {args.get(chave)}" for chave, rotulo in rotulos if args.get(chave)]
    inicio = datetime.date.fromisoformat(args.get("data_inicio")).strftime("%d/%m/%Y")
    fim = datetime.date.fromisoformat(args.get("data_fim")).strftime("%d/%m/%Y")
    agora = datetime.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    return [
        f"<b>Gerado em:</b> {agora}",
        f"<b>Período:</b> {inicio} até {fim} (Qtde./Valor Inicial = posição no início de {inicio}; "
        f"Qtde./Valor Final = posição no fim de {fim}; valores a custo médio da época)",
        f"<b>Filtros aplicados:</b> {' · '.join(filtros) if filtros else 'Nenhum (todo o estoque)'}",
    ]


@app.route("/api/movimentacao_estoque_pdf")
def api_movimentacao_estoque_pdf():
    if not REPORTLAB_DISPONIVEL:
        return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500
    por_origem, erro = _dados_movimentacao_estoque(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    pdf_bytes = _montar_pdf_relatorio(
        "Relatório de Movimentação de Estoque",
        _montar_cabecalho_pdf_movimentacao(request.args),
        _blocos_cd_hospital(
            por_origem["cd"],
            _bloco_pdf_movimentacao("Produtos do CD", por_origem["cd"]),
            _bloco_pdf_movimentacao("Produtos do Hospital", por_origem["hospital"]),
        ),
    )
    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": "attachment; filename=movimentacao_estoque.pdf"},
    )


@app.route("/api/movimentacao_estoque_csv")
def api_movimentacao_estoque_csv():
    por_origem, erro = _dados_movimentacao_estoque(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    return Response(
        _escrever_csv_blocos(_blocos_planilha_movimentacao(por_origem)).encode("utf-8"),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=movimentacao_estoque.csv"},
    )


@app.route("/api/movimentacao_estoque_xlsx")
def api_movimentacao_estoque_xlsx():
    if not OPENPYXL_DISPONIVEL:
        return jsonify({"erro": "Geração de planilha indisponível: biblioteca openpyxl não instalada no servidor."}), 500
    por_origem, erro = _dados_movimentacao_estoque(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    return Response(
        _escrever_xlsx_blocos(_blocos_planilha_movimentacao(por_origem)),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=movimentacao_estoque.xlsx"},
    )


# relatorio analitico da movimentacao de estoque: cada movimento (entrada/saida) de cada item da
# movimentacao sintetica, um embaixo do outro, com o saldo correndo a partir da Qtde. Inicial.
# sem limite de periodo - mas eh linha a linha (~20 mil movimentos num mes do hospital inteiro,
# ~1.000 paginas e ~35s de pdf), entao periodo longo sem filtro gera um pdf enorme e demorado


def _sql_movimentos_analiticos(args, data_inicio, data_fim, produto=None, origem=None):
    # mesmos movimentos que a movimentacao sintetica soma (SQL_DIARIO_CONDICOES_PERIODO), com os
    # mesmos filtros de armazem/produto (_filtros_movimentacao_estoque) - os dois relatorios tem
    # que fechar entre si. armazem eh o da linha de estoque (onde o lote estava). produto/origem:
    # so um item da lista (clique na linha em movimentacao_estoque.html) - codigo exato, nao o
    # ILIKE do filtro "Cód. Produto"
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    filtro_armazem, params_armazem = _fragmento_filtro_armazem("ea.armazem", usuario_logado, args.get("armazem"))
    condicoes, params_produto = _condicoes_produto_estoque(args)
    if produto is not None:
        condicoes.append("lt.produto = %s")
        params_produto.append(produto)
    if origem == "cd":
        condicoes.append("lt.fornecedor = 13276609")
    elif origem == "hospital":
        condicoes.append("(lt.fornecedor IS NULL OR lt.fornecedor <> 13276609)")
    filtro_produto = "".join(f" AND {condicao}" for condicao in condicoes)

    sql = f"""
        SELECT
            CASE WHEN lt.fornecedor = 13276609 THEN 'cd' ELSE 'hospital' END AS origem,
            lt.produto AS cod_produto,
            d.tipo,
            to_char(d._creation, 'DD/MM/YY HH24:MI') AS data_movimentacao,
            tm.descricao AS tipo_movimentacao,
            CASE
                WHEN d.tipo = 'E' THEN NULLIF(CONCAT_WS('/', ec.notafiscal::text, NULLIF(ec.serienota::text, '')), '')
                ELSE sc.nrq::text
            END AS documento,
            pes.nome AS origem_destino,
            COALESCE(pes_arm.nome, arm.sigla) AS armazem,
            lt.lotefornecedor AS lote,
            d.quantidade,
            d.custounitario,
            (d.quantidade * d.custounitario) AS valor
        FROM public.diario d
        {SQL_DIARIO_JOINS_ESTORNO}
        JOIN public.estoque e ON e.estoque = d.estoque
        JOIN public.lote lt ON lt.lote = e.lote
        JOIN public.estoquearmazem ea ON ea.produto = lt.produto AND ea.armazem = e.armazem
        JOIN public.produto p ON p.produto = lt.produto
        LEFT JOIN public.classe c ON p.classe = c.classe
        LEFT JOIN public.subgrupo sg ON c.subgrupo = sg.subgrupo
        LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = d.tipomovimentacao
        LEFT JOIN public.pessoa pes ON pes.pessoa = COALESCE(ec.pessoa, sc.pessoa)
        LEFT JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        WHERE {SQL_DIARIO_CONDICOES_PERIODO}
        {filtro_armazem}
        {filtro_produto}
        ORDER BY d._creation, d.diario
    """
    params = [data_inicio.isoformat(), data_fim.isoformat()] + params_armazem + params_produto
    return sql, params


def _dados_movimentacao_analitica(args):
    # retorna ({"cd": [produto...], "hospital": [...]}, erro) - cada produto eh o item da
    # movimentacao sintetica (codigos, nome, qtde inicial, totais) + "movimentos" (ordem
    # cronologica, cada um com o saldo depois dele). so entra produto que movimentou no periodo
    data_inicio, data_fim, erro = _validar_periodo_movimentacao(args)
    if erro:
        return None, erro

    sql_resumo, params_resumo = _filtros_movimentacao_estoque(args, data_inicio, data_fim)
    sql_movimentos, params_movimentos = _sql_movimentos_analiticos(args, data_inicio, data_fim)

    movimentos_por_produto = {}
    for movimento in _consulta_sem_jit(sql_movimentos, params_movimentos):
        chave = (movimento.pop("origem"), movimento.pop("cod_produto"))
        movimentos_por_produto.setdefault(chave, []).append(movimento)

    por_origem = {"cd": [], "hospital": []}
    for item in _consulta_sem_jit(sql_resumo, params_resumo):
        origem = item.pop("origem")
        movimentos = movimentos_por_produto.get((origem, item["cod_produto"]))
        if not movimentos:
            continue
        saldo = float(item["quantidade_inicial"] or 0)
        for movimento in movimentos:
            quantidade = float(movimento["quantidade"] or 0)
            saldo += quantidade if movimento["tipo"] == "E" else -quantidade
            movimento["saldo"] = saldo
        por_origem[origem].append({**item, "movimentos": movimentos})
    return por_origem, None


# todas as colunas das linhas de movimento como texto simples no pdf (ver colunas_simples em
# _montar_pdf_relatorio) - so as linhas de titulo/subtotal do produto usam Paragraph
COLUNAS_SIMPLES_PDF_ANALITICO = set(range(11))
@app.route("/api/movimentacao_estoque_item")
def api_movimentacao_estoque_item():
    # movimentos de um item da movimentacao de estoque (clique na linha), mesmo periodo/filtros
    # da tela - o saldo corrido a tela calcula a partir da Qtde. Inicial que ela ja tem
    data_inicio, data_fim, erro = _validar_periodo_movimentacao(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    try:
        produto = int(request.args.get("produto", ""))
    except ValueError:
        return jsonify({"erro": "Produto inválido."}), 400
    origem = request.args.get("origem")
    if origem not in ("cd", "hospital"):
        return jsonify({"erro": "Origem inválida."}), 400

    sql, params = _sql_movimentos_analiticos(request.args, data_inicio, data_fim, produto, origem)
    movimentos = _consulta_sem_jit(sql, params)
    for movimento in movimentos:
        movimento.pop("origem")
        movimento.pop("cod_produto")
    return jsonify({"movimentos": movimentos})


CABECALHO_MOVIMENTO_ANALITICO = ["Data", "Tipo de Movimentação", "Documento", "Origem/Destino", "Armazém", "Lote", "Qtde. Entrada", "Qtde. Saída", "Custo Unit.", "Valor", "Saldo"]


def _celulas_movimento_analitico(movimento, formatar_valor=_quantidade_estoque):
    entrada = movimento["tipo"] == "E"
    return [
        movimento.get("data_movimentacao") or "",
        movimento.get("tipo_movimentacao") or "",
        movimento.get("documento") or "",
        movimento.get("origem_destino") or "",
        movimento.get("armazem") or "",
        movimento.get("lote") or "",
        _quantidade_estoque(movimento.get("quantidade")) if entrada else "",
        "" if entrada else _quantidade_estoque(movimento.get("quantidade")),
        formatar_valor(movimento.get("custounitario")),
        formatar_valor(movimento.get("valor")),
        _quantidade_estoque(movimento.get("saldo")),
    ]


def _bloco_pdf_movimentacao_analitica(titulo, produtos):
    # por produto: linha de titulo (codigos, nome, qtde/valor inicial), os movimentos e uma linha
    # de subtotal (entradas, saidas, saldo final); no fim do bloco, o total geral. titulo/subtotal
    # viram Paragraph (marcacao <b>), por isso o texto do banco neles passa por html.escape - as
    # linhas de movimento sao texto simples (COLUNAS_SIMPLES_PDF_ANALITICO), sem escape
    vazias = [""] * (len(CABECALHO_MOVIMENTO_ANALITICO) - 1)
    linhas = []
    destaques = []
    for produto in produtos:
        codigos = " · ".join(
            f"{rotulo} {produto[campo]}" for rotulo, campo in (("Seplag", "cod_seplag"), ("Almox", "cod_almox"))
            if produto.get(campo)
        )
        destaques.append((len(linhas), "titulo", None))
        linhas.append([
            f"<b>{produto['cod_produto']} - {html.escape(produto.get('nome_produto') or '')}</b>"
            f"{' · ' + html.escape(codigos) if codigos else ''} · "
            f"Qtde. Inicial: {_quantidade_estoque(produto['quantidade_inicial'])} · "
            f"Valor Inicial: {_moeda_estoque(produto['valor_inicial'])}"
        ] + vazias)
        for movimento in produto["movimentos"]:
            linhas.append(_celulas_movimento_analitico(movimento, _moeda_estoque))
        # qtde final eh a posicao real no fim do periodo; quando difere do saldo corrido, a
        # diferenca veio de inventario/ajuste (nao passa por entrada nem saida) - fica explicito
        saldo_corrido = produto["movimentos"][-1]["saldo"]
        ajuste = float(produto["quantidade_final"] or 0) - saldo_corrido
        texto_ajuste = f" (ajuste de inventário: {_quantidade_estoque(ajuste)})" if abs(ajuste) > 0.001 else ""
        destaques.append((len(linhas), "subtotal", 5))
        linhas.append([
            f"<b>Total do produto</b> · Valor Entrada: {_moeda_estoque(produto['valor_entrada'])} · "
            f"Valor Saída: {_moeda_estoque(produto['valor_saida'])} · "
            f"Qtde. Final: {_quantidade_estoque(produto['quantidade_final'])}{texto_ajuste} · "
            f"Valor Final: {_moeda_estoque(produto['valor_final'])}",
            "", "", "", "", "",
            _quantidade_estoque(produto["quantidade_entrada"]),
            _quantidade_estoque(produto["quantidade_saida"]),
            "", "",
            _quantidade_estoque(saldo_corrido),
        ])

    totais = _totais_movimentacao(produtos)
    destaques.append((len(linhas), "subtotal", 5))
    linhas.append([
        f"<b>Total Geral</b> · {len(produtos)} itens · Valor Entrada: {_moeda_estoque(totais['valor_entrada'])} · "
        f"Valor Saída: {_moeda_estoque(totais['valor_saida'])} · Valor Final: {_moeda_estoque(totais['valor_final'])}",
        "", "", "", "", "",
        _quantidade_estoque(totais["quantidade_entrada"]),
        _quantidade_estoque(totais["quantidade_saida"]),
        "", "", "",
    ])

    return {
        "subtitulo": titulo,
        "cabecalho_tabela": CABECALHO_MOVIMENTO_ANALITICO,
        "linhas_tabela": linhas,
        # numericas largas o bastante pra 4 casas (custo/valor por movimento e os totais por produto)
        "largura_colunas": [2.0 * cm, 3.3 * cm, 2.0 * cm, 3.3 * cm, 3.0 * cm, 1.8 * cm, 2.3 * cm, 2.3 * cm, 2.2 * cm, 2.5 * cm, 2.0 * cm],
        "linhas_destaque": destaques,
        "colunas_simples": COLUNAS_SIMPLES_PDF_ANALITICO,
    }


def _blocos_planilha_movimentacao_analitica(por_origem):
    # csv/planilha: uma linha por movimento, com os dados do produto repetidos (da pra filtrar/
    # ordenar direto no Excel), sem linhas de titulo/subtotal
    cabecalho = ["Cód. Seplag", "Cód. Almox", "Cód. Produto", "Produto"] + CABECALHO_MOVIMENTO_ANALITICO

    def bloco(titulo, produtos):
        linhas = [
            [produto.get("cod_seplag") or "", produto.get("cod_almox") or "", produto.get("cod_produto") or "",
             produto.get("nome_produto") or ""] + _celulas_movimento_analitico(movimento)
            for produto in produtos
            for movimento in produto["movimentos"]
        ]
        return (titulo, cabecalho, linhas)

    return _blocos_cd_hospital(
        por_origem["cd"],
        bloco("Produtos do CD", por_origem["cd"]),
        bloco("Produtos do Hospital", por_origem["hospital"]),
    )


@app.route("/api/movimentacao_estoque_analitico_pdf")
def api_movimentacao_estoque_analitico_pdf():
    if not REPORTLAB_DISPONIVEL:
        return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500
    por_origem, erro = _dados_movimentacao_analitica(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    pdf_bytes = _montar_pdf_relatorio(
        "Relatório Analítico de Movimentação de Estoque",
        _montar_cabecalho_pdf_movimentacao(request.args),
        _blocos_cd_hospital(
            por_origem["cd"],
            _bloco_pdf_movimentacao_analitica("Produtos do CD", por_origem["cd"]),
            _bloco_pdf_movimentacao_analitica("Produtos do Hospital", por_origem["hospital"]),
        ),
    )
    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": "attachment; filename=movimentacao_estoque_analitico.pdf"},
    )


@app.route("/api/movimentacao_estoque_analitico_csv")
def api_movimentacao_estoque_analitico_csv():
    por_origem, erro = _dados_movimentacao_analitica(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    return Response(
        _escrever_csv_blocos(_blocos_planilha_movimentacao_analitica(por_origem)).encode("utf-8"),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=movimentacao_estoque_analitico.csv"},
    )


@app.route("/api/movimentacao_estoque_analitico_xlsx")
def api_movimentacao_estoque_analitico_xlsx():
    if not OPENPYXL_DISPONIVEL:
        return jsonify({"erro": "Geração de planilha indisponível: biblioteca openpyxl não instalada no servidor."}), 500
    por_origem, erro = _dados_movimentacao_analitica(request.args)
    if erro:
        return jsonify({"erro": erro}), 400
    return Response(
        _escrever_xlsx_blocos(_blocos_planilha_movimentacao_analitica(por_origem)),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=movimentacao_estoque_analitico.xlsx"},
    )


@app.route("/api/estoque_lotes")
def api_estoque_lotes():
    # lotes+quantidade de um produto, carregado so quando o usuario clica na linha
    # ordenado do lote que vence primeiro pro que vence por ultimo
    produto = request.args.get("produto")
    lote = request.args.get("lote")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    if not produto:
        return jsonify([])

    condicoes = ["l.produto = %s"]
    params = [produto]

    if lote:
        condicoes.append("l.lotefornecedor ILIKE %s")
        params.append(f"%{lote}%")

    where = " AND ".join(condicoes)

    # o filtro de armazem fica dentro da subquery eq, que aparece antes do WHERE de fora no
    # texto do SQL - por isso os parametros dela vao primeiro na lista
    filtro_armazem_usuario = f"AND e.armazem IN ({SQL_ARMAZENS_DO_USUARIO})" if usuario_logado else ""
    params_completo = ([usuario_logado] if usuario_logado else []) + params

    sql = f"""
        SELECT
            l.lote AS lote_id,
            pj_forn.cnpj AS cnpj,
            pes_forn.nome AS fornecedor,
            pj_forn.nomefantasia AS nome_fantasia,
            l.lotefornecedor AS lote,
            to_char(l.validade, 'DD-MM-YY') AS validade,
            eq.quantidade AS quantidade,
            et.customedio AS custo_medio,
            (eq.quantidade * et.customedio) AS valor_total
        FROM public.lote l
        LEFT JOIN public.fornecedor forn ON l.fornecedor = forn.fornecedor
        LEFT JOIN public.pessoa pes_forn ON forn.pessoa = pes_forn.pessoa
        LEFT JOIN public.pessoajuridica pj_forn ON pj_forn.pessoa = forn.pessoa
        LEFT JOIN public.estoquetotal et ON et.produto = l.produto
        JOIN (
            SELECT e.lote, SUM(e.quantidade) AS quantidade
            FROM public.estoque e
            WHERE 1=1
            {filtro_armazem_usuario}
            GROUP BY e.lote
            HAVING SUM(e.quantidade) > 0
        ) eq ON eq.lote = l.lote
        WHERE {where}
        ORDER BY l.validade ASC
    """
    return _consulta_generica(sql, params_completo)


@app.route("/api/estoque_unidades")
def api_estoque_unidades():
    # lotes+quantidade de um produto em CADA armazem, sem filtro de tipo nem de armazem do usuario
    # logado - "unidades" mostra o produto em TODOS os armazens, inclusive os que nao sao tipo C -
    # com a data da ultima saida daquele lote naquele armazem especifico (si.estoque correlaciona
    # pelo par lote+armazem)
    produto = request.args.get("produto")
    if not produto:
        return jsonify([])

    sql = """
        SELECT
            COALESCE(pes_arm.nome, arm.sigla) AS nome_armazem,
            l.lotefornecedor AS lote,
            to_char(l.validade, 'DD-MM-YY') AS validade,
            e.quantidade AS quantidade,
            ultima.data_ultima_saida
        FROM public.estoque e
        JOIN public.lote l ON l.lote = e.lote
        JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        LEFT JOIN LATERAL (
            SELECT to_char(MAX(sc.data), 'DD-MM-YY') AS data_ultima_saida
            FROM public.saidaitem si
            JOIN public.saidacabecalho sc ON sc.saidacabecalho = si.saidacabecalho
            WHERE si.estoque = e.estoque
        ) ultima ON TRUE
        WHERE l.produto = %s AND e.quantidade > 0
        ORDER BY nome_armazem, l.validade ASC
    """
    return _consulta_generica(sql, [produto])


@app.route("/api/estoque_contratos")
def api_estoque_contratos():
    # atas/contratos que tem esse produto - uma linha por pedidoitem, incluindo cada aditivo
    # separadamente (nao so o mais recente de cada familia), com o saldo (quantidade ainda nao
    # entregue) de cada linha. situacao=validos traz so as linhas nao vencidas (SQL_PEDIDO_VIGENTE);
    # sem o parametro, traz validas e vencidas
    produto = request.args.get("produto")
    situacao = request.args.get("situacao")
    if not produto:
        return jsonify([])

    condicoes = ["pi.produto = %s"]
    params = [produto]

    if situacao == "validos":
        # so a ata/contrato/aditivo que ainda nao venceu - aditivo antigo de familia prorrogada
        # (datafim ja passou) fica de fora, junto com o saldo que sobrou nele
        condicoes.append(SQL_PEDIDO_VIGENTE)

    where = " AND ".join(condicoes)

    sql = f"""
        SELECT
            COALESCE(pc.numerocontrato, pc.numeroata) AS numero,
            CASE WHEN pc.atapreco = 'S' THEN 'Ata' ELSE 'Contrato' END AS tipo,
            pc.numeroaditivo AS aditivo,
            pj.cnpj AS cnpj,
            pes.nome AS fornecedor,
            pj.nomefantasia AS nome_fantasia,
            pi.quantidade AS quantidade_total,
            pi.valorunitario AS valor_unitario,
            (pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) AS saldo,
            to_char(pc.datainicio, 'DD-MM-YY') AS data_inicio,
            to_char(pc.datafim, 'DD-MM-YY') AS data_fim,
            CASE
                WHEN pc.datafim >= CURRENT_DATE THEN (pc.datafim - CURRENT_DATE)::text
                ELSE 'Vencido'
            END AS prazo
        FROM public.pedidoitem pi
        JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = pi.pedidocabecalho
        JOIN public.fornecedor forn ON forn.fornecedor = pc.fornecedor
        JOIN public.pessoa pes ON pes.pessoa = forn.pessoa
        LEFT JOIN public.pessoajuridica pj ON pj.pessoa = forn.pessoa
        WHERE {where}
        ORDER BY pes.nome, pc.numeroidentificacao, pc.numeroaditivo
    """
    return _consulta_generica(sql, params)


def _filtros_estoque_movimentacoes(args):
    # condicoes/params compartilhados pelo relatorio (/api/estoque_movimentacoes) e pelo calendario
    # (/api/estoque_movimentacoes_periodo) - os dois tem que concordar no mesmo universo de linhas
    produto = args.get("produto")
    lote = args.get("lote")
    data_inicio = args.get("data_inicio")
    data_fim = args.get("data_fim")

    condicoes_entrada = ["lt.produto = %s"]
    params_entrada = [produto]
    condicoes_saida = ["lt.produto = %s"]
    params_saida = [produto]

    if lote:
        condicoes_entrada.append("lt.lotefornecedor ILIKE %s")
        params_entrada.append(f"%{lote}%")
        condicoes_saida.append("lt.lotefornecedor ILIKE %s")
        params_saida.append(f"%{lote}%")
    if data_inicio:
        condicoes_entrada.append("ei._creation >= %s")
        params_entrada.append(data_inicio)
        condicoes_saida.append("si._creation >= %s")
        params_saida.append(data_inicio)
    if data_fim:
        condicoes_entrada.append("ei._creation < (%s::date + INTERVAL '1 day')")
        params_entrada.append(data_fim)
        condicoes_saida.append("si._creation < (%s::date + INTERVAL '1 day')")
        params_saida.append(data_fim)

    return condicoes_entrada, params_entrada, condicoes_saida, params_saida


@app.route("/api/estoque_movimentacoes")
def api_estoque_movimentacoes():
    # relatorio de entradas (entradaitem) e saidas (saidaitem) de um produto - entrada usa o custo
    # unitario dela mesma, saida usa o custo medio do produto (saida nao guarda preco proprio).
    # nota/serie/emissao/fornecedor so existem na entrada (saida nao tem nota fiscal propria)
    produto = request.args.get("produto")
    if not produto:
        return jsonify({"erro": "produto obrigatorio"}), 400

    condicoes_entrada, params_entrada, condicoes_saida, params_saida = _filtros_estoque_movimentacoes(request.args)

    sql = f"""
        SELECT
            nome_pessoa, tipo_movimentacao, lote, armazem, data, quantidade, valor_unitario, subtotal,
            numero_nota, serie_nota, data_emissao, fornecedor
        FROM (
            SELECT
                pes.nome AS nome_pessoa,
                tm.descricao AS tipo_movimentacao,
                lt.lotefornecedor AS lote,
                COALESCE(pes_arm.nome, arm.sigla) AS armazem,
                ei._creation AS data_ordenacao,
                to_char(ei._creation, 'DD-MM-YY HH24:MI') AS data,
                ei.quantidade AS quantidade,
                ei.custounitario AS valor_unitario,
                (ei.quantidade * ei.custounitario) AS subtotal,
                ec.notafiscal AS numero_nota,
                ec.serienota AS serie_nota,
                to_char(ec.emissaonota, 'DD-MM-YY') AS data_emissao,
                pes.nome AS fornecedor
            FROM public.entradaitem ei
            JOIN public.entradacabecalho ec ON ec.entradacabecalho = ei.entradacabecalho
            JOIN public.estoque e ON e.estoque = ei.estoque
            JOIN public.lote lt ON lt.lote = e.lote
            LEFT JOIN public.pessoa pes ON pes.pessoa = ec.pessoa
            LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = ec.tipomovimentacao
            LEFT JOIN public.armazem arm ON arm.armazem = ec.armazem
            LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
            WHERE {' AND '.join(condicoes_entrada)}

            UNION ALL

            SELECT
                pes.nome AS nome_pessoa,
                tm.descricao AS tipo_movimentacao,
                lt.lotefornecedor AS lote,
                COALESCE(pes_arm.nome, arm.sigla) AS armazem,
                si._creation AS data_ordenacao,
                to_char(si._creation, 'DD-MM-YY HH24:MI') AS data,
                (-si.quantidade) AS quantidade,
                et.customedio AS valor_unitario,
                (-si.quantidade * et.customedio) AS subtotal,
                NULL::varchar AS numero_nota,
                NULL::varchar AS serie_nota,
                NULL::text AS data_emissao,
                NULL::text AS fornecedor
            FROM public.saidaitem si
            JOIN public.saidacabecalho sc ON sc.saidacabecalho = si.saidacabecalho
            JOIN public.estoque e ON e.estoque = si.estoque
            JOIN public.lote lt ON lt.lote = e.lote
            LEFT JOIN public.pessoa pes ON pes.pessoa = sc.pessoa
            LEFT JOIN public.tipomovimentacao tm ON tm.tipomovimentacao = sc.tipomovimentacao
            LEFT JOIN public.estoquetotal et ON et.produto = lt.produto
            LEFT JOIN public.armazem arm ON arm.armazem = sc.armazem
            LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
            WHERE {' AND '.join(condicoes_saida)}
        ) mov
        ORDER BY data_ordenacao DESC
        LIMIT 3000
    """
    try:
        movimentacoes = run_query(sql, params_entrada + params_saida)
        estoque_atual = run_query(
            "SELECT quantidade, customedio FROM public.estoquetotal WHERE produto = %s", [produto]
        )
        return jsonify(
            {
                "movimentacoes": movimentacoes,
                "estoque_atual": estoque_atual[0] if estoque_atual else None,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/estoque_movimentacoes_periodo")
def api_estoque_movimentacoes_periodo():
    # primeira e ultima movimentacao (entrada ou saida) do produto, com o mesmo filtro de lote do
    # relatorio - usado pra travar o calendario do formulario em "so o periodo que tem dado"
    produto = request.args.get("produto")
    if not produto:
        return jsonify({"primeira": None, "ultima": None})

    # so produto (+ lote, se informado) - sem data_inicio/data_fim aqui, o objetivo e descobrir o
    # periodo que existe, nao filtrar dentro de um periodo ja escolhido
    condicoes_entrada, params_entrada, condicoes_saida, params_saida = _filtros_estoque_movimentacoes({
        "produto": produto, "lote": request.args.get("lote"),
    })

    sql = f"""
        SELECT MIN(data_mov)::date AS primeira, MAX(data_mov)::date AS ultima FROM (
            SELECT ei._creation AS data_mov
            FROM public.entradaitem ei
            JOIN public.estoque e ON e.estoque = ei.estoque
            JOIN public.lote lt ON lt.lote = e.lote
            WHERE {' AND '.join(condicoes_entrada)}

            UNION ALL

            SELECT si._creation AS data_mov
            FROM public.saidaitem si
            JOIN public.estoque e ON e.estoque = si.estoque
            JOIN public.lote lt ON lt.lote = e.lote
            WHERE {' AND '.join(condicoes_saida)}
        ) datas
    """
    try:
        linha = run_query(sql, params_entrada + params_saida)[0]
        return jsonify({
            "primeira": linha["primeira"].isoformat() if linha["primeira"] else None,
            "ultima": linha["ultima"].isoformat() if linha["ultima"] else None,
        })
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


# pedidocabecalho "pc" nao vencido: a propria linha (ata, contrato ou aditivo) com datafim >= hoje
# (quem vence hoje ainda vale). cada aditivo tem os proprios itens e saldo no Guardiao - olhar so a
# familia (aditivo mais recente valido) contava o saldo que sobrou em aditivos ja vencidos
SQL_PEDIDO_VIGENTE = "pc.datafim >= CURRENT_DATE"


def _sql_atapreco_efetivo(alias):
    # alguns pedidocabecalho antigos vem com atapreco nulo na base do Guardiao, mesmo tendo
    # numeroata ou numerocontrato preenchido (ata e contrato sao mutuamente exclusivos por linha) -
    # sem esse fallback a linha nao batia nem com 'S' nem com 'N' e o saldo dela desaparecia tanto
    # do abastecimento quanto das abas Ata/Contrato (bug visto no cod. seplag 1066822)
    return f"""
        COALESCE(
            {alias}.atapreco,
            CASE
                WHEN {alias}.numeroata IS NOT NULL THEN 'S'
                WHEN {alias}.numerocontrato IS NOT NULL THEN 'N'
            END
        )
    """


def _sql_saldo_vigente(coluna_produto, atapreco):
    # quanto ainda falta entregar (quantidade - quantidadeentregue) nas atas (atapreco 'S') ou nos
    # contratos ('N') vigentes do produto - mesma conta do Saldo em Atas / Saldo em Contratos do
    # abastecimento. NULL = nenhum vigente desse tipo. so na pagina exibida (subconsulta
    # correlacionada = cara na lista inteira)
    return f"""
        (
            SELECT SUM(pi.quantidade - COALESCE(pi.quantidadeentregue, 0))
            FROM public.pedidoitem pi
            JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = pi.pedidocabecalho
            WHERE pi.produto = {coluna_produto}
            AND {_sql_atapreco_efetivo('pc')} = '{atapreco}'
            AND {SQL_PEDIDO_VIGENTE}
        )
    """


@app.route("/api/estoque_abastecimento")
def api_estoque_abastecimento():
    # parametros de abastecimento (minimo, seguranca, ponto de ressuprimento) por armazem - so
    # armazem tipo C (almoxarifado/consumo), mesmo filtro usado no resto da tela de estoque
    # estoqueminimo = estoque ideal pra 30 dias, estoqueseguranca pra 90, ponto de ressuprimento
    # calculado pra 180 (ver SQL_PONTO_RESSUPRIMENTO_180D) - autonomia_dias = quanto tempo o
    # estoque atual aguenta no ritmo implicito do estoqueminimo
    produto = request.args.get("produto")
    if not produto:
        return jsonify([])

    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = request.args.get("armazem")
    filtro_armazem, params_armazem = _fragmento_filtro_armazem("arm.armazem", usuario_logado, armazem)

    sql = f"""
        SELECT
            COALESCE(pes.nome, arm.sigla) AS nome_armazem,
            ea.quantidade AS total_estoque,
            ea.estoqueminimo AS estoque_minimo,
            ea.estoqueseguranca AS estoque_seguranca,
            CASE WHEN ea.estoqueminimo > 0 THEN {SQL_PONTO_RESSUPRIMENTO_180D} ELSE 0 END AS ponto_ressuprimento,
            CASE
                WHEN ea.estoqueminimo > 0 THEN ROUND(ea.quantidade / (ea.estoqueminimo / 30), 1)
                ELSE NULL
            END AS autonomia_dias,
            ROUND(consumo.total_6_meses / 6.0, 2) AS consumo_medio
        FROM public.estoquearmazem ea
        JOIN public.armazem arm ON arm.armazem = ea.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        -- consumo medio = media movel de 6 meses: soma de tudo que saiu desse produto, nesse
        -- armazem, nos ultimos 6 meses, dividido por 6 (sempre /6, nao pelos meses que de fato
        -- tiveram saida - mes sem consumo conta como zero, puxando a media pra baixo de proposito)
        LEFT JOIN LATERAL (
            SELECT COALESCE(SUM(si.quantidade), 0) AS total_6_meses
            FROM public.saidaitem si
            JOIN public.saidacabecalho sc ON sc.saidacabecalho = si.saidacabecalho
            JOIN public.estoque e2 ON e2.estoque = si.estoque
            JOIN public.lote lt2 ON lt2.lote = e2.lote
            WHERE lt2.produto = ea.produto
            AND sc.armazem = arm.armazem
            AND sc.status <> 'E'
            AND sc.data >= CURRENT_DATE - INTERVAL '6 months'
        ) consumo ON TRUE
        WHERE ea.produto = %s AND arm.tipoarmazem = 'C' {filtro_armazem}
        -- so armazem com estoque atual (ea.quantidade > 0) ou que ja teve alguma movimentacao
        -- (linha em estoque, mesmo zerada hoje - so existe se algum dia entrou lote ali) -
        -- estoquearmazem tem linha "zerada parada" pra muito produto/armazem que nunca teve
        -- nenhuma atividade de verdade, so ruido pra quem olha abastecimento
        AND (
            ea.quantidade > 0
            OR EXISTS (
                SELECT 1 FROM public.estoque e
                JOIN public.lote lt ON lt.lote = e.lote
                WHERE lt.produto = ea.produto AND e.armazem = ea.armazem
            )
        )
        ORDER BY nome_armazem
    """
    # saldo de ata e saldo de contrato, separados (atapreco = 'S' eh ata, 'N' eh contrato - mesmo
    # criterio usado em atas_contratos.html) - quanto ainda falta entregar (quantidade -
    # quantidadeentregue) somado de todo pedidoitem desse produto, so contando familias
    # (numeroidentificacao) ainda validas hoje (datafim do aditivo mais recente > hoje) - mesma
    # nocao de "valido" usada em atas_contratos
    sql_saldo_ata_contrato = f"""
        SELECT
            COALESCE(SUM(pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) FILTER (WHERE {_sql_atapreco_efetivo('pc')} = 'S'), 0) AS saldo_ata,
            COALESCE(SUM(pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) FILTER (WHERE {_sql_atapreco_efetivo('pc')} = 'N'), 0) AS saldo_contrato
        FROM public.pedidoitem pi
        JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = pi.pedidocabecalho
        WHERE pi.produto = %s
        AND {SQL_PEDIDO_VIGENTE}
    """
    try:
        linhas = run_query(sql, [produto] + params_armazem)
        saldo_ata_contrato = run_query(sql_saldo_ata_contrato, [produto])[0]
        saldo_ata = saldo_ata_contrato["saldo_ata"]
        saldo_contrato = saldo_ata_contrato["saldo_contrato"]

        # minimo/seguranca/ressuprimento OK consideram so o que ta de fato em estoque agora -
        # saldo de ata/contrato fica so como informacao a parte (o que ainda falta ser entregue
        # nao eh estoque, e contar ele aqui mascarava alerta de reposicao que ja deveria estar
        # disparado)
        for linha in linhas:
            total_estoque = float(linha["total_estoque"])
            linha["saldo_ata"] = saldo_ata
            linha["saldo_contrato"] = saldo_contrato
            linha["minimo_ok"] = total_estoque >= float(linha["estoque_minimo"])
            linha["seguranca_ok"] = total_estoque >= float(linha["estoque_seguranca"])
            linha["ressuprimento_ok"] = total_estoque >= float(linha["ponto_ressuprimento"])

        # produto nunca estocado em nenhum armazem (sem linha em estoquearmazem) mas com saldo de
        # ata/contrato: sem essa linha extra o saldo nunca apareceria pra esse produto, mesmo
        # tendo quantidade pra receber
        if not linhas and (float(saldo_ata) > 0 or float(saldo_contrato) > 0):
            linhas.append({
                "nome_armazem": "Sem armazém configurado",
                "total_estoque": 0,
                "estoque_minimo": 0,
                "estoque_seguranca": 0,
                "ponto_ressuprimento": 0,
                "autonomia_dias": None,
                "consumo_medio": None,
                "saldo_ata": saldo_ata,
                "saldo_contrato": saldo_contrato,
                "minimo_ok": True,
                "seguranca_ok": True,
                "ressuprimento_ok": True,
            })

        return jsonify(linhas)
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/estoque_critico")
def api_estoque_critico():
    # igual a /api/estoque (mesmos filtros, mesma paginacao), mas so lista produto que tem pelo
    # menos um armazem onde o limite escolhido (tipo_alerta) ta configurado (estoqueminimo > 0) e
    # NAO esta sendo atendido (estoque daquele armazem < limite, sem somar saldo em contrato - mesma
    # regra de "insuficiente" usada no sinalizador ⚠ de /api/estoque_abastecimento: o que ainda
    # falta entregar nao conta como estoque)
    cod_seplag = request.args.get("cod_seplag")
    cod_almox = request.args.get("cod_almox")
    cod_produto = request.args.get("cod_produto")
    nome_produto = request.args.get("nome_produto")
    descricao = request.args.get("descricao")
    lote = request.args.get("lote")
    classe = request.args.get("classe")
    subgrupo = request.args.get("subgrupo")
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = request.args.get("armazem")
    origem = request.args.get("origem")
    # qual limite usar pra decidir "insuficiente": estoque minimo (30d), estoque de seguranca
    # (90d) ou ponto de ressuprimento (180d, default - mesmo criterio de antes dessa opcao existir)
    limite_alerta_por_tipo = {
        "minimo": "ea.estoqueminimo",
        "seguranca": "ea.estoqueseguranca",
        "ressuprimento": SQL_PONTO_RESSUPRIMENTO_180D,
    }
    limite_alerta = limite_alerta_por_tipo.get(request.args.get("tipo_alerta"), SQL_PONTO_RESSUPRIMENTO_180D)
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1

    condicoes = []
    params = []

    if cod_seplag:
        condicoes.append("p.codigoreferencia ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if cod_almox:
        condicoes.append("p.codigo ILIKE %s")
        params.append(f"%{cod_almox}%")
    if cod_produto:
        condicoes.append("p.produto::text ILIKE %s")
        params.append(f"%{cod_produto}%")
    if nome_produto:
        condicoes.append("p.nome ILIKE %s")
        params.append(f"%{nome_produto}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")
    if lote:
        condicoes.append(
            "EXISTS (SELECT 1 FROM public.lote lt WHERE lt.produto = p.produto AND lt.lotefornecedor ILIKE %s)"
        )
        params.append(f"%{lote}%")
    if classe:
        condicoes.append("c.descricao ILIKE %s")
        params.append(f"%{classe}%")
    if subgrupo:
        condicoes.append("sg.descricao ILIKE %s")
        params.append(f"%{subgrupo}%")

    # limite escolhido insuficiente, restrito aos mesmos armazens que o usuario enxerga
    filtro_armazem_ea, params_armazem_ea = _fragmento_filtro_armazem("arm_ea.armazem", usuario_logado, armazem)
    condicoes.append(f"""
        EXISTS (
            SELECT 1
            FROM public.estoquearmazem ea
            JOIN public.armazem arm_ea ON arm_ea.armazem = ea.armazem
            WHERE ea.produto = p.produto
            AND arm_ea.tipoarmazem = 'C'
            {filtro_armazem_ea}
            AND ea.estoqueminimo > 0
            AND ea.quantidade < {limite_alerta}
        )
    """)

    where = f"WHERE {' AND '.join(condicoes)}"

    # filtro de armazem (usuario logado e/ou selecao manual) vem antes na string SQL (dentro da
    # subquery), entao os parametros dele precisam ir antes dos outros na lista - por isso um
    # params_completo separado. o filtro de armazem da condicao de ressuprimento vem DEPOIS dos
    # filtros comuns (ela fica por ultimo em condicoes), entao os parametros dela vao no final
    filtro_armazem_usuario, params_armazem_usuario = _fragmento_filtro_armazem("e.armazem", usuario_logado, armazem)
    params_completo = params_armazem_usuario + params + params_armazem_ea

    # origem do lote (fornecedor 13276609 = CENTRO DE DISTRIBUICAO SESA / C.D SESA): mesmo criterio
    # "cd"/"hospital" usado em consumo.html/estoque.html - separa "Produtos do CD" de "Produtos do
    # Hospital" em vez de so excluir o CD, pra estoque_critico seguir a mesma divisao do resto do sistema
    filtro_origem = ""
    if origem == "cd":
        filtro_origem = "AND lt.fornecedor = 13276609"
    elif origem == "hospital":
        filtro_origem = "AND (lt.fornecedor IS NULL OR lt.fornecedor <> 13276609)"

    base_from = f"""
        FROM public.produto p
        JOIN (
            SELECT lt.produto, SUM(e.quantidade) AS total
            FROM public.lote lt
            JOIN public.estoque e ON e.lote = lt.lote
            JOIN public.armazem arm_e ON arm_e.armazem = e.armazem
            WHERE arm_e.tipoarmazem = 'C'
            {filtro_origem}
            {filtro_armazem_usuario}
            GROUP BY lt.produto
            HAVING SUM(e.quantidade) > 0
        ) est ON est.produto = p.produto
        LEFT JOIN public.classe c ON p.classe = c.classe
        LEFT JOIN public.subgrupo sg ON c.subgrupo = sg.subgrupo
        LEFT JOIN public.unidadeproduto up ON p.unidadeproduto = up.unidadeproduto
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        {where}
    """

    tamanho_pagina = 10
    offset = (pagina - 1) * tamanho_pagina

    try:
        sql_dados = f"""
            WITH filtrado AS MATERIALIZED (
                SELECT
                    p.codigoreferencia AS cod_seplag,
                    p.codigo AS cod_almox,
                    p.produto AS cod_produto,
                    p.nome AS nome_produto,
                    p.descricao AS descricao_produto,
                    c.descricao AS classe,
                    sg.descricao AS sub_grupo,
                    up.sigla AS apresentacao,
                    p.referenciasus AS procedimento_sus,
                    est.total AS total_estoque,
                    et.customedio AS custo_medio,
                    (est.total * et.customedio) AS valor_total,
                    {SQL_PRODUTO_TEM_CONTRATO_VALIDO} AS tem_contrato
                {base_from}
            )
            SELECT
                (SELECT count(*) FROM filtrado) AS total_geral,
                COALESCE((
                    SELECT json_agg(pagina.* ORDER BY pagina.cod_produto)
                    FROM (
                        SELECT f.*,
                            {_sql_saldo_vigente("f.cod_produto", "S")} AS saldo_ata_vigente,
                            {_sql_saldo_vigente("f.cod_produto", "N")} AS saldo_contrato_vigente
                        FROM filtrado f ORDER BY cod_produto LIMIT %s OFFSET %s
                    ) pagina
                ), '[]'::json) AS dados_json
        """
        resultado = run_query(sql_dados, params_completo + [tamanho_pagina, offset])[0]
        return jsonify(
            {
                "dados": resultado["dados_json"],
                "total": resultado["total_geral"],
                "pagina": pagina,
                "tamanho_pagina": tamanho_pagina,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


def _contagem_em_andamento(tipomov, usuario_logado, armazem=None):
    # quantos pedidos estao reivindicados e AINDA em andamento (_creation = _update) pra essa
    # etapa (separacao ou distribuicao) - conta em cima de armazemmovimentacao (tabela pequena),
    # so junta com saidacabecalho pra aplicar o filtro de armazem/status
    condicoes = ["sc.status <> 'E'", f"am.tipomovimentacao = {tipomov}", "am._creation = am._update"]
    params = []
    join_armazem = ""
    if armazem:
        join_armazem = """
            LEFT JOIN public.armazem arm ON arm.armazem = sc.armazem
            LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        """
        condicoes.append("pes_arm.nome = %s")
        params.append(armazem)
    if usuario_logado:
        condicoes.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)
    where = f"WHERE {' AND '.join(condicoes)}"
    sql = f"""
        SELECT count(DISTINCT am.saidacabecalho) AS total
        FROM sist_logistica.armazemmovimentacao am
        JOIN public.saidacabecalho sc ON sc.saidacabecalho = am.saidacabecalho
        {join_armazem}
        {where}
    """
    return run_query(sql, params)[0]["total"]


@app.route("/api/painel_contadores")
def api_painel_contadores():
    # os 5 numeros dos cards do painel de chamada - mesmo filtro de data/armazem que cada tela de
    # origem usa, so trocando a lista inteira por um count(*) (fica leve pro painel dar poll)
    data_inicio = request.args.get("data_inicio") or "2026-10-01"
    usuario_logado_raw = _usuario_sessao()
    usuario_logado = _usuario_para_filtro_armazem(usuario_logado_raw)
    # selecao manual de armazem (dropdown do painel, so aparece pra admin/sem-login) - prevalece
    # sobre o armazem implicito do usuario logado
    armazem = request.args.get("armazem")

    # novos pedidos: requisicao ainda nao tocada por nenhuma saida (mesma condicao de /api/pedidos_novos)
    condicoes_novos = [
        "rq.data >= %s",
        """NOT EXISTS (
            SELECT 1 FROM public.requisicaoitem ri
            WHERE ri.requisicao = rq.requisicao
            AND EXISTS (SELECT 1 FROM public.saidaitem si WHERE si.requisicaoitem = ri.requisicaoitem)
        )""",
    ]
    params_novos = [data_inicio]
    join_novos = ""
    if armazem:
        join_novos = """
            LEFT JOIN public.armazem arm ON arm.armazem = rq.armazem
            LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        """
        condicoes_novos.append("pes_arm.nome = %s")
        params_novos.append(armazem)
    if usuario_logado:
        condicoes_novos.append(f"rq.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params_novos.append(usuario_logado)
    sql_novos = f"""
        SELECT count(*) AS total FROM public.requisicao rq {join_novos} WHERE {' AND '.join(condicoes_novos)}
    """
    novos = run_query(sql_novos, params_novos)[0]["total"]

    a_separar = _consulta_pedidos(data_inicio=data_inicio, armazem=armazem, usuario_logado=usuario_logado_raw, apenas_contagem=True)
    para_distribuicao = _consulta_pedidos(
        data_inicio=data_inicio,
        armazem=armazem,
        usuario_logado=usuario_logado_raw,
        condicoes_base=["sc.status <> 'E'", SQL_SEPARACAO_CONCLUIDA, f"NOT {SQL_DISTRIBUICAO_RECLAMADA}"],
        apenas_contagem=True,
    )
    em_separacao = _contagem_em_andamento(TIPOMOV_SEPARACAO, usuario_logado, armazem)
    em_distribuicao = _contagem_em_andamento(TIPOMOV_DISTRIBUICAO, usuario_logado, armazem)

    return jsonify({
        "novos": novos,
        "a_separar": a_separar,
        "em_separacao": em_separacao,
        "para_distribuicao": para_distribuicao,
        "em_distribuicao": em_distribuicao,
    })


@app.route("/api/painel_chamados")
def api_painel_chamados():
    # "chamados" = mudancas de etapa ja registradas em armazemmovimentacao (inicio/fim de
    # separacao e de distribuicao) - novos pedidos e pedidos a separar ainda nao tem linha nessa
    # tabela, entao so entram no painel de chamada quando alguem reivindica pra separacao
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = request.args.get("armazem")
    try:
        limite = max(int(request.args.get("limite", 5)), 1)
    except ValueError:
        limite = 5

    join_armazem = ""
    condicoes_extra = []
    params = []
    if armazem:
        join_armazem = """
            LEFT JOIN public.armazem arm ON arm.armazem = sc.armazem
            LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        """
        condicoes_extra.append("pes_arm.nome = %s")
        params.append(armazem)
    if usuario_logado:
        condicoes_extra.append(f"sc.armazem IN ({SQL_ARMAZENS_DO_USUARIO})")
        params.append(usuario_logado)
    filtro_armazem = ("AND " + " AND ".join(condicoes_extra)) if condicoes_extra else ""
    params.append(limite)

    sql = f"""
        SELECT sc.saidacabecalho AS numero_pedido, pes.nome AS requisitante, eventos.momento, eventos.etapa
        FROM (
            SELECT DISTINCT saidacabecalho, _creation AS momento, 'Separação Iniciada' AS etapa
            FROM sist_logistica.armazemmovimentacao WHERE tipomovimentacao = {TIPOMOV_SEPARACAO}
            UNION ALL
            SELECT DISTINCT saidacabecalho, _update AS momento, 'Separação Concluída' AS etapa
            FROM sist_logistica.armazemmovimentacao WHERE tipomovimentacao = {TIPOMOV_SEPARACAO} AND _creation <> _update
            UNION ALL
            SELECT DISTINCT saidacabecalho, _creation AS momento, 'Distribuição Iniciada' AS etapa
            FROM sist_logistica.armazemmovimentacao WHERE tipomovimentacao = {TIPOMOV_DISTRIBUICAO}
            UNION ALL
            SELECT DISTINCT saidacabecalho, _update AS momento, 'Distribuição Concluída' AS etapa
            FROM sist_logistica.armazemmovimentacao WHERE tipomovimentacao = {TIPOMOV_DISTRIBUICAO} AND _creation <> _update
        ) eventos
        JOIN public.saidacabecalho sc ON sc.saidacabecalho = eventos.saidacabecalho
        LEFT JOIN public.pessoa pes ON pes.pessoa = sc.pessoa
        {join_armazem}
        WHERE sc.status <> 'E' {filtro_armazem}
        ORDER BY eventos.momento DESC
        LIMIT %s
    """
    linhas = run_query(sql, params)
    for linha in linhas:
        momento = linha.pop("momento")
        linha["data_chamada"] = momento.strftime("%d/%m/%y")
        linha["hora_chamada"] = momento.strftime("%H:%M:%S")
    return jsonify(linhas)


# ---------------------------------------------------------------------------------------------
# processos de pagamento (pagamentos.html) - um processo por destaque (ordem de compra) do Guardiao;
# o que nao vem do banco (tipo, area, processo, prioridade, empenho, situacao) fica em
# sist_logistica.processopagamento
# ---------------------------------------------------------------------------------------------

# destaques anteriores a essa data ficam fora da lista e dos cards (historico do Guardiao desde 2015)
DATA_INICIO_PAGAMENTOS = "2025-01-01"

TIPOS_AQUISICAO_PAGAMENTO = ["Consignado", "Compra"]
AREAS_VINCULADAS = ["Centro Cirúrgico", "Hemodinâmica", "Estomaterapia", "Marcapasso", "Assistência Geral"]

# tipopedido do contrato (codigo de 1 letra do Guardiao)
SQL_TIPO_PEDIDO_CONTRATO = """
    CASE pc.tipopedido
        WHEN 'A' THEN 'ARP'
        WHEN 'C' THEN 'Aquisição'
        WHEN 'I' THEN 'Imobilizados'
        WHEN 'S' THEN 'Serviços'
        ELSE pc.tipopedido
    END
"""

SQL_SITUACAO_PAGAMENTO = """
    CASE
        WHEN pp.situacao_final = 'P' THEN 'pago'
        WHEN pp.situacao_final = 'C' THEN 'cancelado'
        -- cancelado no proprio Guardiao (statusentrega 'N' + statusdestaque 'D' = dispensado),
        -- independente de ter sido marcado manualmente aqui - confirmado com o usuario
        WHEN d.statusentrega = 'N' AND d.statusdestaque = 'D' THEN 'cancelado'
        WHEN COALESCE(TRIM(d.numeroempenho), TRIM(pp.numero_empenho), '') <> '' THEN 'empenhado'
        WHEN COALESCE(TRIM(d.numeroprocesso), TRIM(pp.numero_processo), '') <> '' THEN 'enviado_financeiro'
        ELSE 'a_empenhar'
    END
"""

_tabelas_pagamento_prontas = False


def _seed_listas_pagamento():
    for nome in TIPOS_AQUISICAO_PAGAMENTO:
        run_query("""
            INSERT INTO sist_logistica.tipoaquisicaopagamento (nome) VALUES (%s) ON CONFLICT (nome) DO NOTHING
        """, [nome])
    for nome in AREAS_VINCULADAS:
        run_query("""
            INSERT INTO sist_logistica.areavinculada (nome) VALUES (%s) ON CONFLICT (nome) DO NOTHING
        """, [nome])


def _migrar_chave_processopagamento():
    # a tabela nasceu com um processo por pedido agrupado (versao do contrato + numero do destaque);
    # agora eh um por ordem de compra (pedidodestaque). recria com a chave nova copiando o que ja foi
    # preenchido pra cada pedidodestaque do grupo - tudo numa transacao
    tem_chave_nova = run_query("""
        SELECT 1 FROM information_schema.columns
        WHERE table_schema = 'sist_logistica' AND table_name = 'processopagamento' AND column_name = 'pedidodestaque'
    """)
    if tem_chave_nova:
        return
    ddl_nova = TABELAS_SIST_LOGISTICA["processopagamento"].replace(
        "sist_logistica.processopagamento", "sist_logistica.processopagamento_novo")
    conexao = get_conn()
    try:
        with conexao.cursor() as cursor:
            cursor.execute(ddl_nova)
            cursor.execute("""
                SELECT column_name FROM information_schema.columns
                WHERE table_schema = 'sist_logistica' AND table_name = 'processopagamento'
            """)
            antigas = {linha[0] for linha in cursor.fetchall()}
            copiar = [c for c in ("tipoaquisicaopagamento", "areavinculada", "numero_processo", "prioridade",
                                  "numero_empenho", "data_envio_empenho", "situacao_final", "isn_paciente",
                                  "num_prontuario", "data_utilizacao", "isn_internacao", "usuario",
                                  "_creation", "_update") if c in antigas]
            cursor.execute(f"""
                INSERT INTO sist_logistica.processopagamento_novo (pedidodestaque, {', '.join(copiar)})
                SELECT pd.pedidodestaque, {', '.join('pp.' + c for c in copiar)}
                FROM sist_logistica.processopagamento pp
                JOIN public.pedidoitem pi ON pi.pedidocabecalho = pp.pedidocabecalho
                JOIN public.pedidodestaque pd ON pd.pedidoitem = pi.pedidoitem AND pd.destaque = pp.destaque
                ON CONFLICT (pedidodestaque) DO NOTHING
            """)
            cursor.execute("DROP TABLE sist_logistica.processopagamento")
            cursor.execute("ALTER TABLE sist_logistica.processopagamento_novo RENAME TO processopagamento")
            cursor.execute("ALTER INDEX IF EXISTS sist_logistica.processopagamento_novo_pkey RENAME TO processopagamento_pkey")
        conexao.commit()
    except Exception:
        conexao.rollback()
        raise
    finally:
        conexao.close()


def _garantir_tabelas_pagamento():
    # cria as tabelas na primeira vez que a tela eh usada (banco que ja existia antes dela)
    global _tabelas_pagamento_prontas
    if _tabelas_pagamento_prontas:
        return
    run_query("CREATE SCHEMA IF NOT EXISTS sist_logistica")
    for nome in ("tipoaquisicaopagamento", "areavinculada", "processopagamento"):
        run_query(TABELAS_SIST_LOGISTICA[nome])
    _migrar_chave_processopagamento()
    # tabela criada antes do botao Utilizacao existir
    for coluna, tipo in (("isn_paciente", "NUMERIC"), ("num_prontuario", "TEXT"),
                         ("data_utilizacao", "DATE"), ("isn_internacao", "NUMERIC")):
        run_query(f"ALTER TABLE sist_logistica.processopagamento ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
    # tabela criada antes do lote do item existir
    run_query("ALTER TABLE sist_logistica.processopagamento ADD COLUMN IF NOT EXISTS lote NUMERIC")
    # tabela criada antes da nota fiscal do pagamento existir
    for coluna, tipo in (("nota_fiscal_nome", "TEXT"), ("nota_fiscal_tamanho", "INTEGER"),
                         ("nota_fiscal_enviada_em", "TIMESTAMP")):
        run_query(f"ALTER TABLE sist_logistica.processopagamento ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
    _seed_listas_pagamento()
    _tabelas_pagamento_prontas = True


def _filtros_pagamentos(args):
    # devolve (condicoes sobre a linha final, params) - situacao fica de fora pra os cards poderem
    # contar as tres situacoes com os mesmos filtros
    condicoes = []
    params = []
    if args.get("data_inicio"):
        condicoes.append("d.data_destaque >= %s")
        params.append(args["data_inicio"])
    if args.get("data_fim"):
        condicoes.append("d.data_destaque <= %s")
        params.append(args["data_fim"])
    if args.get("fornecedor"):
        condicoes.append("pes.nome ILIKE %s")
        params.append(f"%{args['fornecedor']}%")
    if args.get("numero_contrato"):
        # numero de qualquer versao do contrato (original ou aditivo)
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM public.pedidocabecalho pc_num
                WHERE pc_num.numeroidentificacao = pc.numeroidentificacao
                AND (pc_num.numerocontrato ILIKE %s OR pc_num.numeroata ILIKE %s)
            )
        """)
        params.extend([f"%{args['numero_contrato']}%"] * 2)
    if args.get("ordem_compra"):
        condicoes.append("d.pedidodestaque::text = %s")
        params.append(args["ordem_compra"].strip())
    if args.get("numero_processo"):
        condicoes.append("COALESCE(NULLIF(TRIM(d.numeroprocesso), ''), pp.numero_processo) ILIKE %s")
        params.append(f"%{args['numero_processo']}%")
    if args.get("numero_empenho"):
        condicoes.append("COALESCE(NULLIF(TRIM(d.numeroempenho), ''), pp.numero_empenho) ILIKE %s")
        params.append(f"%{args['numero_empenho']}%")
    if args.get("prontuario"):
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM integra_local.t_paciente tp
                WHERE tp.isn_paciente = pp.isn_paciente AND tp.num_prontuario = %s
            )
        """)
        params.append(args["prontuario"].strip())
    if args.get("paciente"):
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM integra_local.t_paciente tp
                WHERE tp.isn_paciente = pp.isn_paciente AND tp.dsc_nome ILIKE %s
            )
        """)
        params.append(f"%{args['paciente'].strip()}%")
    for campo in ("tipoaquisicaopagamento", "areavinculada", "prioridade"):
        valor = args.get(campo)
        if valor and valor.isdigit():
            condicoes.append(f"pp.{campo} = %s")
            params.append(int(valor))
    return condicoes, params


# destaques (uma linha por versao do contrato + numero do destaque) desde DATA_INICIO_PAGAMENTOS,
# com o contrato original (base da familia), a data fim efetiva (aditivo mais recente) e o que foi
# preenchido na tela
SQL_BASE_PAGAMENTOS = f"""
    WITH d AS (
        -- uma ordem de compra por linha de pedidodestaque (produto destacado). numeroprocesso e
        -- numeroempenho vem do proprio Guardiao (preenchidos la, quando preenchidos) - tem
        -- prioridade sobre o que foi digitado manualmente em processopagamento (ver COALESCE abaixo)
        SELECT
            pd.pedidodestaque,
            pi.pedidocabecalho,
            pd.datadestaque AS data_destaque,
            COALESCE(pd.valortotal, pd.quantidade * pd.valorunitario) AS valor_total,
            pd.numeroprocesso,
            pd.numeroempenho,
            pd.statusentrega,
            pd.statusdestaque
        FROM public.pedidodestaque pd
        JOIN public.pedidoitem pi ON pi.pedidoitem = pd.pedidoitem
        WHERE pd.datadestaque >= %s
    )
    SELECT
        d.pedidodestaque,
        d.data_destaque,
        d.valor_total,
        {SQL_TIPO_PEDIDO_CONTRATO} AS tipo_contrato,
        COALESCE(base.numerocontrato, base.numeroata) AS contrato_original,
        ult.datafim AS data_fim,
        pes.nome AS fornecedor,
        pp.tipoaquisicaopagamento,
        tap.nome AS tipo_aquisicao,
        pp.areavinculada,
        av.nome AS area_vinculada,
        COALESCE(NULLIF(TRIM(d.numeroprocesso), ''), pp.numero_processo) AS numero_processo,
        (COALESCE(TRIM(d.numeroprocesso), '') <> '') AS numero_processo_guardiao,
        pp.prioridade,
        COALESCE(NULLIF(TRIM(d.numeroempenho), ''), pp.numero_empenho) AS numero_empenho,
        (COALESCE(TRIM(d.numeroempenho), '') <> '') AS numero_empenho_guardiao,
        pp.data_envio_empenho,
        pp.usuario AS atualizado_por,
        pp._update AS atualizado_em,
        pp.isn_paciente,
        pp.num_prontuario,
        pac.dsc_nome AS paciente,
        pp.data_utilizacao,
        pp.isn_internacao,
        pp.nota_fiscal_nome,
        {SQL_SITUACAO_PAGAMENTO} AS situacao
    FROM d
    JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = d.pedidocabecalho
    LEFT JOIN public.pedidocabecalho base
        ON base.numeroidentificacao = pc.numeroidentificacao AND base.numeroaditivo = 0
    LEFT JOIN LATERAL (
        SELECT pc2.datafim FROM public.pedidocabecalho pc2
        WHERE pc2.numeroidentificacao = pc.numeroidentificacao
        ORDER BY pc2.numeroaditivo DESC LIMIT 1
    ) ult ON TRUE
    LEFT JOIN public.fornecedor forn ON forn.fornecedor = pc.fornecedor
    LEFT JOIN public.pessoa pes ON pes.pessoa = forn.pessoa
    LEFT JOIN sist_logistica.processopagamento pp ON pp.pedidodestaque = d.pedidodestaque
    LEFT JOIN sist_logistica.tipoaquisicaopagamento tap ON tap.tipoaquisicaopagamento = pp.tipoaquisicaopagamento
    LEFT JOIN sist_logistica.areavinculada av ON av.areavinculada = pp.areavinculada
    LEFT JOIN integra_local.t_paciente pac ON pac.isn_paciente = pp.isn_paciente
"""

SITUACOES_PAGAMENTO = ("a_empenhar", "enviado_financeiro", "empenhado", "pago", "cancelado")


@app.route("/api/pagamentos")
def api_pagamentos():
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1
    tamanho_pagina = 10
    condicoes, params = _filtros_pagamentos(request.args)
    situacao = request.args.get("situacao")

    usuario_logado = _usuario_sessao()
    filtro = f"WHERE {' AND '.join(condicoes)}" if condicoes else ""
    filtro_lista = filtro
    params_lista = list(params)
    if situacao in SITUACOES_PAGAMENTO:
        filtro_lista = f"{filtro} {'AND' if filtro else 'WHERE'} ({SQL_SITUACAO_PAGAMENTO}) = %s"
        params_lista.append(situacao)
    if request.args.get("favoritos") == "1":
        filtro_lista += f" {'AND' if filtro_lista else 'WHERE'} EXISTS (SELECT 1 FROM sist_logistica.pagamentofavorito pf WHERE pf.pedidodestaque = d.pedidodestaque AND pf.identificacao = %s)"
        params_lista.append(usuario_logado)

    try:
        _garantir_tabelas_pagamento()
        # cards: mesmos filtros da lista, menos o de situacao (senao dois dos tres zeravam). cards=0
        # pula a conta (a tela busca as 4 secoes juntas e so uma delas precisa dos cards)
        cards = None if request.args.get("cards") == "0" else run_query(f"""
            SELECT
                count(*) FILTER (WHERE situacao = 'a_empenhar') AS a_empenhar,
                count(*) FILTER (WHERE situacao = 'enviado_financeiro') AS enviado_financeiro,
                count(*) FILTER (WHERE situacao = 'empenhado') AS empenhado,
                count(*) FILTER (WHERE situacao = 'pago') AS pago
            FROM ({SQL_BASE_PAGAMENTOS} {filtro}) x
        """, [DATA_INICIO_PAGAMENTOS] + params)
        cards = cards[0] if cards else None
        total = run_query(f"SELECT count(*) AS total FROM ({SQL_BASE_PAGAMENTOS} {filtro_lista}) x",
                          [DATA_INICIO_PAGAMENTOS] + params_lista)[0]["total"]
        dados = run_query(f"""
            SELECT
                x.*,
                to_char(x.data_destaque, 'DD/MM/YYYY') AS data_destaque_br,
                to_char(x.data_fim, 'DD/MM/YYYY') AS data_fim_br,
                CASE WHEN x.data_fim >= CURRENT_DATE THEN (x.data_fim - CURRENT_DATE)::text ELSE 'Vencido' END AS prazo,
                to_char(x.data_envio_empenho, 'YYYY-MM-DD') AS data_envio_empenho_iso,
                to_char(x.data_envio_empenho, 'DD/MM/YYYY') AS data_envio_empenho_br,
                to_char(x.atualizado_em, 'DD/MM/YYYY HH24:MI') AS atualizado_em_br,
                to_char(x.data_utilizacao, 'DD/MM/YYYY') AS data_utilizacao_br,
                to_char(x.data_utilizacao, 'YYYY-MM-DD') AS data_utilizacao_iso,
                EXISTS (
                    SELECT 1 FROM sist_logistica.pagamentofavorito pf
                    WHERE pf.pedidodestaque = x.pedidodestaque AND pf.identificacao = %s
                ) AS favorito
            FROM ({SQL_BASE_PAGAMENTOS} {filtro_lista}) x
            ORDER BY x.data_destaque DESC, x.pedidodestaque DESC
            LIMIT %s OFFSET %s
        """, [usuario_logado, DATA_INICIO_PAGAMENTOS] + params_lista + [tamanho_pagina, (pagina - 1) * tamanho_pagina])
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500

    for linha in dados:
        for campo in ("data_destaque", "data_fim", "data_envio_empenho", "atualizado_em", "data_utilizacao"):
            linha.pop(campo, None)
    return jsonify({
        "dados": dados,
        "total": total,
        "pagina": pagina,
        "tamanho_pagina": tamanho_pagina,
        "cards": cards,
        "data_inicio_lista": DATA_INICIO_PAGAMENTOS,
    })


@app.route("/api/pagamentos_favoritos", methods=["POST"])
def api_pagamentos_favoritos_toggle():
    # favorita/desfavorita uma ordem de compra (pedidodestaque) pro usuario da sessao - cada
    # usuario tem sua propria lista
    dados = request.get_json(force=True)
    pedidodestaque = dados.get("pedidodestaque")
    if not pedidodestaque:
        return jsonify({"ok": False, "msg": "Informe a ordem de compra"}), 400

    identificacao = _usuario_sessao()
    try:
        removido = run_query("""
            DELETE FROM sist_logistica.pagamentofavorito
            WHERE identificacao = %s AND pedidodestaque = %s
            RETURNING pagamentofavorito
        """, [identificacao, pedidodestaque])
        if removido:
            return jsonify({"ok": True, "favorito": False})

        run_query("""
            INSERT INTO sist_logistica.pagamentofavorito (identificacao, pedidodestaque)
            VALUES (%s, %s)
        """, [identificacao, pedidodestaque])
        return jsonify({"ok": True, "favorito": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


@app.route("/api/pagamentos/<int:pedidodestaque>/itens")
def api_itens_pagamento(pedidodestaque):
    # clique na ordem de compra: o produto destacado com o item do contrato (pedidoitem) - quanto foi
    # contratado, entregue e o saldo, mais o lote gravado na Utilizacao (se houver)
    return _consulta_generica("""
        SELECT
            pd.pedidodestaque,
            pi.item AS numero_item,
            pd.produto,
            p.codigoreferencia AS cod_seplag,
            p.nome AS nome_produto,
            p.descricao,
            up.sigla AS apresentacao,
            pd.quantidade AS quantidade_destaque,
            pd.valorunitario AS valor_unitario,
            COALESCE(pd.valortotal, pd.quantidade * pd.valorunitario) AS valor_total,
            pi.quantidade AS quantidade_contratada,
            COALESCE(pi.quantidadeentregue, 0) AS quantidade_entregue,
            pi.quantidade - COALESCE(pi.quantidadeentregue, 0) AS saldo_contrato,
            pp.lote AS lote_id,
            lt.lotefornecedor AS lote,
            to_char(lt.validade, 'DD/MM/YYYY') AS lote_validade
        FROM public.pedidodestaque pd
        JOIN public.pedidoitem pi ON pi.pedidoitem = pd.pedidoitem
        JOIN public.produto p ON p.produto = pi.produto
        LEFT JOIN public.unidadeproduto up ON up.unidadeproduto = p.unidadeproduto
        LEFT JOIN sist_logistica.processopagamento pp ON pp.pedidodestaque = pd.pedidodestaque
        LEFT JOIN public.lote lt ON lt.lote = pp.lote
        WHERE pd.pedidodestaque = %s
    """, [pedidodestaque])


# internacoes do paciente que cobrem a data: periodo da internacao vai da primeira entrada em leito
# (t_internacao_leito.dat_internacao) ate a ultima alta (dat_alta); alta nula = ainda internado
SQL_INTERNACOES_NA_DATA = """
    SELECT
        i.isn_internacao,
        to_char(MIN(il.dat_internacao), 'DD/MM/YYYY') AS entrada,
        to_char(MAX(il.dat_alta), 'DD/MM/YYYY') AS alta,
        bool_or(il.dat_alta IS NULL) AS internado
    FROM integra_local.t_internacao i
    JOIN integra_local.t_internacao_leito il ON il.isn_internacao = i.isn_internacao
    JOIN integra_local.t_paciente p ON p.isn_paciente = i.isn_paciente
    WHERE p.isn_paciente = %s
    GROUP BY i.isn_internacao
    HAVING MIN(il.dat_internacao) <= %s AND (bool_or(il.dat_alta IS NULL) OR MAX(il.dat_alta) >= %s)
    ORDER BY MIN(il.dat_internacao), i.isn_internacao
"""


@app.route("/api/pagamentos/pacientes")
def api_pagamentos_pacientes():
    # botao Utilizacao: paciente pelo numero do prontuario (integra_local.t_paciente)
    prontuario = (request.args.get("prontuario") or "").strip()
    if not prontuario:
        return jsonify([])
    return _consulta_generica("""
        SELECT isn_paciente, num_prontuario, dsc_nome AS nome, to_char(dat_nascimento, 'DD/MM/YYYY') AS nascimento
        FROM integra_local.t_paciente
        WHERE num_prontuario = %s
        ORDER BY dsc_nome
    """, [prontuario])


@app.route("/api/pagamentos/internacoes")
def api_pagamentos_internacoes():
    isn_paciente = request.args.get("isn_paciente")
    data = request.args.get("data")
    try:
        datetime.date.fromisoformat(data or "")
        int(isn_paciente)
    except (TypeError, ValueError):
        return jsonify([])
    return _consulta_generica(SQL_INTERNACOES_NA_DATA, [isn_paciente, data, data])


@app.route("/api/pagamentos/<int:pedidodestaque>/utilizacao", methods=["PUT"])
def api_utilizacao_pagamento(pedidodestaque):
    # grava paciente + data de utilizacao + internacao daquela data (ou limpa, com isn_paciente vazio)
    dados = request.get_json(force=True)
    isn_paciente = dados.get("isn_paciente") or None
    data_utilizacao = (dados.get("data_utilizacao") or "").strip() or None
    isn_internacao = dados.get("isn_internacao") or None
    num_prontuario = None
    try:
        _garantir_tabelas_pagamento()
        if not _destaque_existe(pedidodestaque):
            return jsonify({"ok": False, "msg": "Destaque não encontrado"}), 404
        if isn_paciente:
            if not data_utilizacao:
                return jsonify({"ok": False, "msg": "Informe a data da utilização"}), 400
            try:
                datetime.date.fromisoformat(data_utilizacao)
            except ValueError:
                return jsonify({"ok": False, "msg": "Data da utilização inválida"}), 400
            paciente = run_query("SELECT num_prontuario FROM integra_local.t_paciente WHERE isn_paciente = %s",
                                 [isn_paciente])
            if not paciente:
                return jsonify({"ok": False, "msg": "Paciente não encontrado"}), 404
            num_prontuario = paciente[0]["num_prontuario"]
            # a internacao tem que ser do paciente e cobrir a data
            if isn_internacao:
                validas = run_query(SQL_INTERNACOES_NA_DATA, [isn_paciente, data_utilizacao, data_utilizacao])
                if str(isn_internacao) not in {str(linha["isn_internacao"]) for linha in validas}:
                    return jsonify({"ok": False, "msg": "Internação não confere com o paciente e a data"}), 400
        else:
            data_utilizacao = isn_internacao = None
        run_query("""
            INSERT INTO sist_logistica.processopagamento
                (pedidodestaque, isn_paciente, num_prontuario, data_utilizacao, isn_internacao, usuario)
            VALUES (%s, %s, %s, %s, %s, %s)
            ON CONFLICT (pedidodestaque) DO UPDATE SET
                isn_paciente = EXCLUDED.isn_paciente,
                num_prontuario = EXCLUDED.num_prontuario,
                data_utilizacao = EXCLUDED.data_utilizacao,
                isn_internacao = EXCLUDED.isn_internacao,
                usuario = EXCLUDED.usuario,
                _update = now()
        """, [pedidodestaque, isn_paciente, num_prontuario, data_utilizacao, isn_internacao,
              _usuario_sessao()])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


@app.route("/api/pagamentos/<int:pedidodestaque>/lote", methods=["PUT"])
def api_lote_pagamento(pedidodestaque):
    # grava o lote do item do destaque (ou limpa, com lote vazio) - lote precisa ser do mesmo
    # produto do destaque, mesmo que o estoque dele esteja zerado
    dados = request.get_json(force=True)
    lote = dados.get("lote") or None
    try:
        _garantir_tabelas_pagamento()
        if not _destaque_existe(pedidodestaque):
            return jsonify({"ok": False, "msg": "Destaque não encontrado"}), 404
        if lote:
            confere = run_query("""
                SELECT 1 FROM public.lote lt
                JOIN public.pedidodestaque pd ON pd.produto = lt.produto
                WHERE lt.lote = %s AND pd.pedidodestaque = %s
            """, [lote, pedidodestaque])
            if not confere:
                return jsonify({"ok": False, "msg": "Lote não é desse produto"}), 400
        run_query("""
            INSERT INTO sist_logistica.processopagamento (pedidodestaque, lote, usuario)
            VALUES (%s, %s, %s)
            ON CONFLICT (pedidodestaque) DO UPDATE SET
                lote = EXCLUDED.lote,
                usuario = EXCLUDED.usuario,
                _update = now()
        """, [pedidodestaque, lote, _usuario_sessao()])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


NOMES_SITUACAO_PAGAMENTO = {
    "a_empenhar": "A Empenhar",
    "enviado_financeiro": "Enviado ao Financeiro",
    "empenhado": "Empenhado",
    "pago": "Pago",
    "cancelado": "Cancelado",
}

# (rotulo, campo da linha) - csv/planilha levam tudo; o pdf (paisagem) leva o subconjunto de
# COLUNAS_PDF_PAGAMENTO pra caber na pagina
COLUNAS_RELATORIO_PAGAMENTO = [
    ("Data Destaque", "data_destaque_br"),
    ("Nº Ordem de Compra", "pedidodestaque"),
    ("Tipo (Contrato)", "tipo_contrato"),
    ("Nº Contrato Original", "contrato_original"),
    ("Data Fim", "data_fim_br"),
    ("Prazo", "prazo"),
    ("Tipo de Aquisição", "tipo_aquisicao"),
    ("Área Vinculada", "area_vinculada"),
    ("Fornecedor", "fornecedor"),
    ("Nº Prontuário", "num_prontuario"),
    ("Paciente", "paciente"),
    ("Data Utilização", "data_utilizacao_br"),
    ("Nº Internação", "isn_internacao"),
    ("Nº Processo", "numero_processo"),
    ("Prioridade", "prioridade"),
    ("Valor Total", "valor_total"),
    ("Nº Empenho", "numero_empenho"),
    ("Envio do Empenho", "data_envio_empenho_br"),
    ("Situação", "situacao"),
    ("Atualizado em", "atualizado_em_br"),
]

COLUNAS_PDF_PAGAMENTO = [
    ("Data Destaque", "data_destaque_br", 1.5),
    ("Nº Ordem", "pedidodestaque", 1.6),
    ("Contrato Orig.", "contrato_original", 1.5),
    ("Prazo", "prazo", 1.0),
    ("Tipo Aquisição", "tipo_aquisicao", 1.7),
    ("Área Vinculada", "area_vinculada", 2.1),
    ("Fornecedor", "fornecedor", 3.0),
    ("Prontuário", "num_prontuario", 1.6),
    ("Paciente", "paciente", 2.5),
    ("Utilização", "data_utilizacao_br", 1.5),
    ("Nº Processo", "numero_processo", 3.1),
    ("Prior.", "prioridade", 0.9),
    ("Valor Total", "valor_total", 2.1),
    ("Nº Empenho", "numero_empenho", 1.5),
    ("Envio Empenho", "data_envio_empenho_br", 1.5),
]

ROTULOS_FILTRO_PAGAMENTO = [
    ("data_inicio", "Destaque de"), ("data_fim", "Destaque até"), ("fornecedor", "Fornecedor"),
    ("numero_contrato", "Nº Contrato/Ata"), ("ordem_compra", "Nº Ordem de Compra"),
    ("numero_processo", "Nº Processo"), ("numero_empenho", "Nº Empenho"), ("prontuario", "Nº Prontuário"),
    ("paciente", "Paciente"), ("prioridade", "Prioridade"),
]


def _valor_relatorio_pagamento(linha, campo):
    valor = linha.get(campo)
    if campo == "valor_total":
        return _formatar_moeda_pdf(valor)
    if campo == "situacao":
        return NOMES_SITUACAO_PAGAMENTO.get(valor, valor or "")
    return "" if valor is None else str(valor)


@app.route("/api/pagamentos/relatorio")
def api_pagamentos_relatorio():
    # botoes PDF / CSV / Planilha de cada secao: a secao inteira (sem paginacao) com os filtros da tela
    formato = request.args.get("formato")
    situacao = request.args.get("situacao")
    if formato not in ("pdf", "csv", "xlsx") or situacao not in SITUACOES_PAGAMENTO:
        return jsonify({"erro": "Formato ou seção inválida"}), 400
    if formato == "pdf" and not REPORTLAB_DISPONIVEL:
        return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500
    if formato == "xlsx" and not OPENPYXL_DISPONIVEL:
        return jsonify({"erro": "Geração de planilha indisponível: biblioteca openpyxl não instalada no servidor."}), 500

    condicoes, params = _filtros_pagamentos(request.args)
    condicoes.append(f"({SQL_SITUACAO_PAGAMENTO}) = %s")
    params.append(situacao)
    try:
        _garantir_tabelas_pagamento()
        linhas = run_query(f"""
            SELECT
                x.*,
                to_char(x.data_destaque, 'DD/MM/YYYY') AS data_destaque_br,
                to_char(x.data_fim, 'DD/MM/YYYY') AS data_fim_br,
                CASE WHEN x.data_fim >= CURRENT_DATE THEN (x.data_fim - CURRENT_DATE)::text ELSE 'Vencido' END AS prazo,
                to_char(x.data_envio_empenho, 'DD/MM/YYYY') AS data_envio_empenho_br,
                to_char(x.atualizado_em, 'DD/MM/YYYY HH24:MI') AS atualizado_em_br,
                to_char(x.data_utilizacao, 'DD/MM/YYYY') AS data_utilizacao_br
            FROM ({SQL_BASE_PAGAMENTOS} WHERE {' AND '.join(condicoes)}) x
            ORDER BY x.data_destaque DESC, x.pedidodestaque DESC
        """, [DATA_INICIO_PAGAMENTOS] + params)
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500

    nome_secao = NOMES_SITUACAO_PAGAMENTO[situacao]
    nome_arquivo = f"processos_pagamento_{situacao}.{formato}"
    total_valor = sum(float(linha.get("valor_total") or 0) for linha in linhas)

    if formato == "pdf":
        # texto vai pra Paragraph do reportlab (le marcacao) - escapa "&"/"<" de fornecedor/paciente
        linhas_tabela = [
            [html.escape(_valor_relatorio_pagamento(linha, campo)) for _rotulo, campo, _larg in COLUNAS_PDF_PAGAMENTO]
            for linha in linhas
        ]
        filtros = [f"{rotulo}: {html.escape(str(request.args[chave]))}" for chave, rotulo in ROTULOS_FILTRO_PAGAMENTO
                   if request.args.get(chave)]
        cabecalho = [
            f"<b>Gerado em:</b> {datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
            f"<b>Seção:</b> {nome_secao} · destaques a partir de "
            f"{datetime.date.fromisoformat(DATA_INICIO_PAGAMENTOS).strftime('%d/%m/%Y')}",
            f"<b>Filtros aplicados:</b> {' · '.join(filtros) if filtros else 'Nenhum'}",
        ]
        linha_total = ["Total Geral"] + [""] * (len(COLUNAS_PDF_PAGAMENTO) - 1)
        linha_total[[campo for _r, campo, _l in COLUNAS_PDF_PAGAMENTO].index("valor_total")] = _formatar_moeda_pdf(total_valor)
        conteudo = _montar_pdf_relatorio(
            f"Processos de Pagamento — {nome_secao}",
            cabecalho,
            [{
                "cabecalho_tabela": [rotulo for rotulo, _campo, _larg in COLUNAS_PDF_PAGAMENTO],
                "linhas_tabela": linhas_tabela,
                "largura_colunas": [largura * cm for _r, _c, largura in COLUNAS_PDF_PAGAMENTO],
                "linha_total": linha_total,
            }],
            cards=[("Processos", f"{len(linhas):,}".replace(",", ".")), ("Valor Total", _formatar_moeda_pdf(total_valor))],
        )
        return Response(conteudo, mimetype="application/pdf",
                        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"})

    cabecalho = [rotulo for rotulo, _campo in COLUNAS_RELATORIO_PAGAMENTO]
    linhas_arquivo = [[_valor_relatorio_pagamento(linha, campo) for _rotulo, campo in COLUNAS_RELATORIO_PAGAMENTO]
                      for linha in linhas]
    if formato == "xlsx":
        return Response(_escrever_xlsx(cabecalho, linhas_arquivo),
                        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"})
    return Response(_escrever_csv(cabecalho, linhas_arquivo).encode("utf-8"), mimetype="text/csv",
                    headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"})


@app.route("/api/pagamentos/opcoes")
def api_pagamentos_opcoes():
    try:
        _garantir_tabelas_pagamento()
        return jsonify({
            "tipos": run_query("SELECT tipoaquisicaopagamento AS id, nome FROM sist_logistica.tipoaquisicaopagamento ORDER BY nome"),
            "areas": run_query("SELECT areavinculada AS id, nome FROM sist_logistica.areavinculada ORDER BY nome"),
        })
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


def _destaque_existe(pedidodestaque):
    return bool(run_query("SELECT 1 FROM public.pedidodestaque WHERE pedidodestaque = %s", [pedidodestaque]))


@app.route("/api/pagamentos/<int:pedidodestaque>", methods=["PUT"])
def api_editar_pagamento(pedidodestaque):
    # botao Editar - grava os campos que nao vem do Guardiao e a data/hora da alteracao
    dados = request.get_json(force=True)

    def texto(campo):
        return (dados.get(campo) or "").strip() or None

    def inteiro(campo):
        valor = dados.get(campo)
        if valor in (None, ""):
            return None
        try:
            return int(valor)
        except (TypeError, ValueError):
            raise ValueError(f"Valor inválido em {campo}")

    try:
        prioridade = inteiro("prioridade")
        if prioridade is not None and not 1 <= prioridade <= 3:
            raise ValueError("Prioridade deve ser 1, 2 ou 3")
        tipo = inteiro("tipoaquisicaopagamento")
        area = inteiro("areavinculada")
        data_envio = texto("data_envio_empenho")
        if data_envio:
            try:
                datetime.date.fromisoformat(data_envio)
            except ValueError:
                raise ValueError("Data de envio do empenho inválida")
    except ValueError as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 400

    try:
        _garantir_tabelas_pagamento()
        if not _destaque_existe(pedidodestaque):
            return jsonify({"ok": False, "msg": "Destaque não encontrado"}), 404
        run_query("""
            INSERT INTO sist_logistica.processopagamento
                (pedidodestaque, tipoaquisicaopagamento, areavinculada, numero_processo,
                 prioridade, numero_empenho, data_envio_empenho, usuario)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s)
            ON CONFLICT (pedidodestaque) DO UPDATE SET
                tipoaquisicaopagamento = EXCLUDED.tipoaquisicaopagamento,
                areavinculada = EXCLUDED.areavinculada,
                numero_processo = EXCLUDED.numero_processo,
                prioridade = EXCLUDED.prioridade,
                numero_empenho = EXCLUDED.numero_empenho,
                data_envio_empenho = EXCLUDED.data_envio_empenho,
                usuario = EXCLUDED.usuario,
                _update = now()
        """, [pedidodestaque, tipo, area, texto("numero_processo"), prioridade,
              texto("numero_empenho"), data_envio, _usuario_sessao()])
    except psycopg2.errors.ForeignKeyViolation:
        return jsonify({"ok": False, "msg": "Tipo de aquisição ou área vinculada inválida"}), 400
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


@app.route("/api/pagamentos/<int:pedidodestaque>/situacao", methods=["POST"])
def api_situacao_pagamento(pedidodestaque):
    # botoes Cancelar e Reabrir (pra desfazer) - Pago agora tem rota propria (/pagar), que exige
    # anexar a nota fiscal
    acao = (request.get_json(force=True) or {}).get("acao")
    novo = {"cancelado": "C", "reabrir": None}
    if acao not in novo:
        return jsonify({"ok": False, "msg": "Ação inválida"}), 400
    try:
        _garantir_tabelas_pagamento()
        if not _destaque_existe(pedidodestaque):
            return jsonify({"ok": False, "msg": "Destaque não encontrado"}), 404
        run_query("""
            INSERT INTO sist_logistica.processopagamento (pedidodestaque, situacao_final, usuario)
            VALUES (%s, %s, %s)
            ON CONFLICT (pedidodestaque) DO UPDATE SET
                situacao_final = EXCLUDED.situacao_final, usuario = EXCLUDED.usuario, _update = now()
        """, [pedidodestaque, novo[acao], _usuario_sessao()])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


# pasta privada (fora de /static) onde fica a nota fiscal de cada pagamento - servida so por
# /api/pagamentos/<id>/nota_fiscal (atras da sessao), nunca por URL direta/publica
PASTA_NOTAS_PAGAMENTO = os.path.join(os.path.dirname(os.path.abspath(__file__)), "uploads", "notas_pagamento")
ASSINATURA_PDF = b"%PDF"
TAMANHO_MAXIMO_NOTA_FISCAL = 20 * 1024 * 1024


def _comprimir_pdf(conteudo):
    # recompacta os content streams (zlib) e remove objetos duplicados - nao recomprime imagem
    # embutida (isso exigiria reprocessar cada imagem), mas reduz PDF gerado por sistema/scanner
    # comum sem precisar de Ghostscript (binario externo, fora do ambiente pip)
    leitor = PdfReader(io.BytesIO(conteudo))
    escritor = PdfWriter()
    escritor.append(leitor)
    for pagina in escritor.pages:
        pagina.compress_content_streams()
    escritor.compress_identical_objects()
    saida = io.BytesIO()
    escritor.write(saida)
    comprimido = saida.getvalue()
    # se por algum motivo deu maior (pdf ja otimizado, poucas paginas), fica com o original
    return comprimido if len(comprimido) < len(conteudo) else conteudo


@app.route("/api/pagamentos/<int:pedidodestaque>/pagar", methods=["POST"])
def api_pagar_pagamento(pedidodestaque):
    # marca como Pago E anexa a nota fiscal (obrigatoria) - exige numero de empenho, igual antes
    arquivo = request.files.get("nota_fiscal")
    if not arquivo or not arquivo.filename:
        return jsonify({"ok": False, "msg": "Anexe a nota fiscal (PDF)"}), 400
    if not arquivo.filename.lower().endswith(".pdf"):
        return jsonify({"ok": False, "msg": "A nota fiscal precisa ser um arquivo PDF"}), 400

    conteudo = arquivo.read()
    if len(conteudo) > TAMANHO_MAXIMO_NOTA_FISCAL:
        return jsonify({"ok": False, "msg": "Arquivo muito grande (máximo 20MB)"}), 400
    if not conteudo.startswith(ASSINATURA_PDF):
        return jsonify({"ok": False, "msg": "Envie um arquivo PDF válido"}), 400

    try:
        _garantir_tabelas_pagamento()
        if not _destaque_existe(pedidodestaque):
            return jsonify({"ok": False, "msg": "Destaque não encontrado"}), 404
        atual = run_query("""
            SELECT COALESCE(NULLIF(TRIM(pd.numeroempenho), ''), pp.numero_empenho) AS numero_empenho
            FROM public.pedidodestaque pd
            LEFT JOIN sist_logistica.processopagamento pp ON pp.pedidodestaque = pd.pedidodestaque
            WHERE pd.pedidodestaque = %s
        """, [pedidodestaque])
        if not atual or not (atual[0]["numero_empenho"] or "").strip():
            return jsonify({"ok": False, "msg": "Preencha o número do empenho (Editar) antes de marcar como pago"}), 400

        if PYPDF_DISPONIVEL:
            try:
                conteudo = _comprimir_pdf(conteudo)
            except Exception:
                pass  # pdf que o pypdf nao consegue reabrir (criptografado, corrompido) - guarda como veio

        os.makedirs(PASTA_NOTAS_PAGAMENTO, exist_ok=True)
        with open(os.path.join(PASTA_NOTAS_PAGAMENTO, f"{pedidodestaque}.pdf"), "wb") as destino:
            destino.write(conteudo)

        run_query("""
            INSERT INTO sist_logistica.processopagamento
                (pedidodestaque, situacao_final, nota_fiscal_nome, nota_fiscal_tamanho, nota_fiscal_enviada_em, usuario)
            VALUES (%s, 'P', %s, %s, now(), %s)
            ON CONFLICT (pedidodestaque) DO UPDATE SET
                situacao_final = EXCLUDED.situacao_final,
                nota_fiscal_nome = EXCLUDED.nota_fiscal_nome,
                nota_fiscal_tamanho = EXCLUDED.nota_fiscal_tamanho,
                nota_fiscal_enviada_em = EXCLUDED.nota_fiscal_enviada_em,
                usuario = EXCLUDED.usuario,
                _update = now()
        """, [pedidodestaque, arquivo.filename, len(conteudo), _usuario_sessao()])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


@app.route("/api/pagamentos/<int:pedidodestaque>/nota_fiscal")
def api_ver_nota_fiscal_pagamento(pedidodestaque):
    caminho = os.path.join(PASTA_NOTAS_PAGAMENTO, f"{pedidodestaque}.pdf")
    if not os.path.isfile(caminho):
        return jsonify({"erro": "Nota fiscal não encontrada"}), 404
    return send_from_directory(PASTA_NOTAS_PAGAMENTO, f"{pedidodestaque}.pdf", mimetype="application/pdf")


# colunas que o cabecalho da tabela de atas/contratos deixa ordenar (setas ascendente/descendente)
# - chave eh o que o front manda em "ordenar_por", valor eh a coluna/expressao real pro ORDER BY
# (sempre a coluna de data crua, nunca o to_char formatado - texto "DD-MM-YY" nao ordena certo
# como data). nomes fixos, nunca interpolados direto do usuario - evita SQL injection no ORDER BY
COLUNAS_ORDENACAO_ATAS_CONTRATOS = {
    "cnpj": "pj.cnpj",
    "fornecedor": "pes.nome",
    "nome_fantasia": "pj.nomefantasia",
    "num_ata": "ult.numeroata",
    "num_contrato": "ult.numerocontrato",
    "data_inicio": "pc.datainicio",
    "data_fim": "ult.efetivo",
    "prazo": "ult.efetivo",
}


@app.route("/api/atas_contratos")
def api_atas_contratos():
    # TODO homem: status/modalidade ainda nao tem mapeamento definido (statuspedido/modalidadelicitacao
    # sao codigos de 1 letra e nao sei o que cada valor significa) - filtros ficam guardados mas sem uso
    # ata e contrato sao mutuamente exclusivos por linha (atapreco 'S' usa numeroata, 'N' usa
    # numerocontrato) - um campo so de busca cobre os dois
    numero_ata_contrato = request.args.get("numero_ata_contrato")
    cnpj = request.args.get("cnpj")
    fornecedor = request.args.get("fornecedor")
    cod_seplag = request.args.get("cod_seplag")
    produto = request.args.get("produto")
    armazem = request.args.get("armazem")
    # tipopedido: codigo de 1 letra - A = ARP, C = Aquisição, I = Imobilizados, S = Serviços
    # (D, H e P tambem existem na constraint do banco, mas sem significado mapeado/uso no filtro)
    tipo_pedido = request.args.get("tipo_pedido")
    intervalo_inicio_de = request.args.get("intervalo_inicio_de")
    intervalo_inicio_ate = request.args.get("intervalo_inicio_ate")
    intervalo_fim_de = request.args.get("intervalo_fim_de")
    intervalo_fim_ate = request.args.get("intervalo_fim_ate")
    situacao = request.args.get("situacao")  # "validos" ou "vencidos"
    tipo = request.args.get("tipo")  # "ata" (atapreco = 'S') ou "contrato" (atapreco = 'N')
    somente_favoritos = request.args.get("favoritos") == "1"
    usuario_logado = _usuario_sessao()
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1

    # uma linha por familia (numeroidentificacao), ancorada na linha base (numeroaditivo = 0) - mas
    # no Guardiao cada renovacao (aditivo) eh quase um contrato novo: numero proprio, fornecedor,
    # itens e saldo proprios. por isso numero/fornecedor/tipo/data fim saem do aditivo MAIS RECENTE
    # ("ult") e itens/saldo do aditivo mais recente que tem itens ("vig") - ver base_from. a data
    # de inicio continua a da base (quando o contrato comecou). historico em /api/atas_contratos_aditivos
    condicoes = ["pc.numeroaditivo = 0"]
    params = []

    if numero_ata_contrato:
        # acha pelo numero de qualquer versao (original ou aditivo)
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM public.pedidocabecalho pc_num
                WHERE pc_num.numeroidentificacao = pc.numeroidentificacao
                AND (pc_num.numeroata ILIKE %s OR pc_num.numerocontrato ILIKE %s)
            )
        """)
        params.append(f"%{numero_ata_contrato}%")
        params.append(f"%{numero_ata_contrato}%")
    if cnpj:
        # tira mascara (pontos, barra, traco) - o campo no banco eh so digito
        cnpj_digitos = re.sub(r"\D", "", cnpj)
        condicoes.append("pj.cnpj ILIKE %s")
        params.append(f"%{cnpj_digitos}%")
    if fornecedor:
        condicoes.append("pes.nome ILIKE %s")
        params.append(f"%{fornecedor}%")
    if cod_seplag:
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM public.pedidoitem pi
                JOIN public.produto p ON p.produto = pi.produto
                WHERE pi.pedidocabecalho = vig.pedidocabecalho AND p.codigoreferencia ILIKE %s
            )
        """)
        params.append(f"%{cod_seplag}%")
    if produto:
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM public.pedidoitem pi
                JOIN public.produto p ON p.produto = pi.produto
                WHERE pi.pedidocabecalho = vig.pedidocabecalho AND p.nome ILIKE %s
            )
        """)
        params.append(f"%{produto}%")
    if armazem:
        # associa item do contrato -> armazem pelo produto, via estoquearmazem (tabela de
        # parametrizacao/registro produto x armazem, nao o estoque fisico por lote) - restrito a
        # armazem tipo C (mesmo universo do dropdown, ver /api/armazens). SEM exigir quantidade >
        # 0: o produto estar associado aquele armazem ja basta, mesmo que esteja zerado no momento
        condicoes.append("""
            EXISTS (
                SELECT 1
                FROM public.pedidoitem pi
                JOIN public.estoquearmazem ea ON ea.produto = pi.produto
                JOIN public.armazem arm ON arm.armazem = ea.armazem
                LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
                WHERE pi.pedidocabecalho = vig.pedidocabecalho
                AND pes_arm.nome = %s
                AND arm.tipoarmazem = 'C'
            )
        """)
        params.append(armazem)
    if tipo_pedido:
        condicoes.append("COALESCE(ult.tipopedido, pc.tipopedido) = %s")
        params.append(tipo_pedido)
    # dois intervalos independentes: "intervalo inicio" filtra pela data de inicio do contrato
    # (pc.datainicio), "intervalo fim" filtra pela data fim efetiva (ult.efetivo, do aditivo mais
    # recente) - cada um so olha pra sua propria coluna, sem exigir que a OUTRA data tambem caia
    # no mesmo intervalo
    if intervalo_inicio_de and intervalo_inicio_ate:
        condicoes.append("pc.datainicio BETWEEN %s AND %s")
        params.extend([intervalo_inicio_de, intervalo_inicio_ate])
    elif intervalo_inicio_de:
        condicoes.append("pc.datainicio >= %s")
        params.append(intervalo_inicio_de)
    elif intervalo_inicio_ate:
        condicoes.append("pc.datainicio <= %s")
        params.append(intervalo_inicio_ate)

    if intervalo_fim_de and intervalo_fim_ate:
        condicoes.append("ult.efetivo BETWEEN %s AND %s")
        params.extend([intervalo_fim_de, intervalo_fim_ate])
    elif intervalo_fim_de:
        condicoes.append("ult.efetivo >= %s")
        params.append(intervalo_fim_de)
    elif intervalo_fim_ate:
        condicoes.append("ult.efetivo <= %s")
        params.append(intervalo_fim_ate)
    # prazo = data fim efetiva (maior aditivo) - hoje: validos cobre prazo >= 0 (ainda vigente hoje,
    # inclusive quem vence hoje), vencido so quando prazo < 0 (data fim antes de hoje)
    if situacao == "validos":
        condicoes.append("ult.efetivo >= CURRENT_DATE")
    elif situacao == "vencidos":
        condicoes.append("ult.efetivo < CURRENT_DATE")
    # atapreco = 'S' quer dizer que o pedido eh uma ata (de registro de preco) - uma ata pode gerar
    # contrato (atapreco = 'N') usando so parte do saldo dela, por isso os dois viram secoes separadas
    # tipo (atapreco) da versao mais recente que tem o campo preenchido - base antiga as vezes vem
    # com atapreco nulo, e a familia sumia das duas secoes
    if tipo == "ata":
        condicoes.append("tp.atapreco = 'S'")
    elif tipo == "contrato":
        condicoes.append("tp.atapreco = 'N'")
    if somente_favoritos:
        condicoes.append("""
            EXISTS (
                SELECT 1 FROM sist_logistica.atacontratofavorito acf
                WHERE acf.numeroidentificacao = pc.numeroidentificacao AND acf.identificacao = %s
            )
        """)
        params.append(usuario_logado)

    where = f"WHERE {' AND '.join(condicoes)}"

    base_from = f"""
        FROM public.pedidocabecalho pc
        -- versao mais recente (original ou aditivo): numero, fornecedor, data fim
        LEFT JOIN LATERAL (
            SELECT
                pc2.datafim AS efetivo,
                pc2.numeroaditivo,
                pc2.numeroata,
                pc2.numerocontrato,
                pc2.fornecedor,
                pc2.tipopedido
            FROM public.pedidocabecalho pc2
            WHERE pc2.numeroidentificacao = pc.numeroidentificacao
            ORDER BY pc2.numeroaditivo DESC
            LIMIT 1
        ) ult ON TRUE
        -- versao mais recente com itens (aditivo so de prazo nao tem itens): itens e saldo da barra
        LEFT JOIN LATERAL (
            SELECT
                pc3.pedidocabecalho,
                SUM(pi.quantidade * pi.valorunitario) AS valor_total,
                SUM(COALESCE(pi.quantidadeentregue, 0) * pi.valorunitario) AS saldo_utilizado
            FROM public.pedidocabecalho pc3
            JOIN public.pedidoitem pi ON pi.pedidocabecalho = pc3.pedidocabecalho
            WHERE pc3.numeroidentificacao = pc.numeroidentificacao
            GROUP BY pc3.pedidocabecalho, pc3.numeroaditivo
            ORDER BY pc3.numeroaditivo DESC
            LIMIT 1
        ) vig ON TRUE
        -- ata ou contrato: ultimo atapreco preenchido na familia (ou deduzido de numeroata/
        -- numerocontrato quando a base antiga vem com atapreco nulo - ver _sql_atapreco_efetivo)
        LEFT JOIN LATERAL (
            SELECT {_sql_atapreco_efetivo('pc5')} AS atapreco
            FROM public.pedidocabecalho pc5
            WHERE pc5.numeroidentificacao = pc.numeroidentificacao
            AND {_sql_atapreco_efetivo('pc5')} IS NOT NULL
            ORDER BY pc5.numeroaditivo DESC
            LIMIT 1
        ) tp ON TRUE
        JOIN public.fornecedor forn ON forn.fornecedor = COALESCE(ult.fornecedor, pc.fornecedor)
        JOIN public.pessoa pes ON pes.pessoa = forn.pessoa
        LEFT JOIN public.pessoajuridica pj ON pj.pessoa = forn.pessoa
        {where}
    """

    tamanho_pagina = 10
    offset = (pagina - 1) * tamanho_pagina

    # setas do cabecalho (ordenar_por/ordenar_direcao) tem prioridade sobre a ordenacao padrao -
    # validos: prazo do menor pro maior (vence antes primeiro). vencidos: data de vencimento do
    # mais atual (venceu a pouco tempo) pro mais antigo. sem situacao: ordem antiga (datainicio)
    coluna_ordenacao = COLUNAS_ORDENACAO_ATAS_CONTRATOS.get(request.args.get("ordenar_por"))
    if coluna_ordenacao:
        direcao_ordenacao = "DESC" if request.args.get("ordenar_direcao") == "desc" else "ASC"
        ordenacao = f"{coluna_ordenacao} {direcao_ordenacao} NULLS LAST"
    elif situacao == "validos":
        ordenacao = "ult.efetivo ASC NULLS LAST"
    elif situacao == "vencidos":
        ordenacao = "ult.efetivo DESC NULLS LAST"
    else:
        ordenacao = "pc.datainicio DESC NULLS LAST"

    try:
        total = run_query(f"SELECT count(*) AS total {base_from}", params)[0]["total"]

        sql_dados = f"""
            SELECT
                COALESCE(vig.pedidocabecalho, pc.pedidocabecalho) AS pedidocabecalho,
                pc.numeroidentificacao AS numeroidentificacao,
                pj.cnpj AS cnpj,
                pes.nome AS fornecedor,
                pj.nomefantasia AS nome_fantasia,
                ult.numeroata AS num_ata,
                ult.numerocontrato AS num_contrato,
                pc.numeroata AS num_ata_original,
                pc.numerocontrato AS num_contrato_original,
                ult.numeroaditivo AS aditivo_atual,
                to_char(pc.datainicio, 'DD-MM-YY') AS data_inicio,
                to_char(ult.efetivo, 'DD-MM-YY') AS data_fim,
                CASE
                    WHEN ult.efetivo >= CURRENT_DATE THEN (ult.efetivo - CURRENT_DATE)::text
                    ELSE 'Vencido'
                END AS prazo,
                vig.valor_total AS saldo_total,
                COALESCE(vig.saldo_utilizado, 0) AS saldo_utilizado,
                (vig.valor_total - COALESCE(vig.saldo_utilizado, 0)) AS saldo_remanescente,
                CASE
                    WHEN COALESCE(vig.saldo_utilizado, 0) = 0 THEN 100
                    ELSE ROUND((vig.valor_total / vig.saldo_utilizado) * 100, 2)
                END AS percentual_utilizado,
                CASE
                    WHEN vig.valor_total > 0
                    THEN ROUND(((vig.valor_total - COALESCE(vig.saldo_utilizado, 0)) / vig.valor_total) * 100, 2)
                    ELSE 0
                END AS percentual_remanescente,
                EXISTS (
                    SELECT 1 FROM sist_logistica.atacontratofavorito acf
                    WHERE acf.numeroidentificacao = pc.numeroidentificacao AND acf.identificacao = %s
                ) AS favorito
            {base_from}
            ORDER BY {ordenacao}
            LIMIT %s OFFSET %s
        """
        dados = run_query(sql_dados, [usuario_logado] + params + [tamanho_pagina, offset])
        return jsonify(
            {
                "dados": dados,
                "total": total,
                "pagina": pagina,
                "tamanho_pagina": tamanho_pagina,
            }
        )
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/atas_contratos_favoritos", methods=["POST"])
def api_atas_contratos_favoritos_toggle():
    # favorita/desfavorita uma ata/contrato (familia inteira, por numeroidentificacao) pro usuario
    # da sessao - cada usuario tem sua propria lista, por isso sempre filtra por identificacao
    # junto. se ja tava favoritado, remove (desfavorita); senao, insere (favorita)
    dados = request.get_json(force=True)
    numeroidentificacao = dados.get("numeroidentificacao")
    if not numeroidentificacao:
        return jsonify({"ok": False, "msg": "Informe a ata/contrato"}), 400

    identificacao = _usuario_sessao()
    try:
        removido = run_query("""
            DELETE FROM sist_logistica.atacontratofavorito
            WHERE identificacao = %s AND numeroidentificacao = %s
            RETURNING atacontratofavorito
        """, [identificacao, numeroidentificacao])
        if removido:
            return jsonify({"ok": True, "favorito": False})

        run_query("""
            INSERT INTO sist_logistica.atacontratofavorito (identificacao, numeroidentificacao)
            VALUES (%s, %s)
        """, [identificacao, numeroidentificacao])
        return jsonify({"ok": True, "favorito": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


@app.route("/api/atas_contratos_aditivos")
def api_atas_contratos_aditivos():
    # historico completo (base + aditivos) de uma ata/contrato, agrupado por numeroidentificacao
    identificacao = request.args.get("identificacao")
    if not identificacao:
        return jsonify([])

    sql = """
        SELECT
            pc.numeroaditivo AS numero_aditivo,
            pc.numeroata AS num_ata,
            pc.numerocontrato AS num_contrato,
            to_char(pc.datainicio, 'DD-MM-YY') AS data_inicio,
            to_char(pc.datafim, 'DD-MM-YY') AS data_fim
        FROM public.pedidocabecalho pc
        WHERE pc.numeroidentificacao = %s
        ORDER BY pc.numeroaditivo ASC
    """
    return _consulta_generica(sql, [identificacao])


@app.route("/api/atas_contratos_itens")
def api_atas_contratos_itens():
    # itens de uma ata/contrato especifica (join direto por pedidocabecalho, igual a tela de produtos pro nome)
    pedidocabecalho = request.args.get("pedidocabecalho")
    if not pedidocabecalho:
        return jsonify([])

    sql = """
        SELECT
            p.codigoreferencia AS cod_seplag,
            p.nome AS nome_produto,
            p.descricao AS descricao_produto,
            pi.quantidade AS quantidade,
            COALESCE(pi.quantidadeentregue, 0) AS quantidade_utilizada,
            pi.valorunitario AS valor_unitario,
            (pi.quantidade * pi.valorunitario) AS subtotal,
            (pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) AS saldo_quantidade,
            ((pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) * pi.valorunitario) AS saldo_valor,
            CASE
                WHEN pi.quantidade > 0
                THEN ROUND(((pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) / pi.quantidade) * 100, 2)
                ELSE 0
            END AS percentual_remanescente
        FROM public.pedidoitem pi
        JOIN public.produto p ON p.produto = pi.produto
        WHERE pi.pedidocabecalho = %s
        ORDER BY pi.item
    """
    return _consulta_generica(sql, [pedidocabecalho])


@app.route("/api/atas_contratos_pedidos")
def api_atas_contratos_pedidos():
    # "pedidos" feitos contra essa ata/contrato (botao Consumo, ao lado de Aditivos) - agrupados
    # por data de destaque (empenho): numeroempenho quase nunca eh preenchido (so 7 de ~100 mil
    # linhas tem), entao nao da pra agrupar por ele; datadestaque sim agrupa varios produtos
    # destacados no mesmo dia, que eh o que de fato representa "um pedido" nessa base. escopo eh a
    # familia inteira (numeroidentificacao), igual Aditivos - um pedido pode ter sido feito contra
    # qualquer aditivo da ata/contrato, nao so a linha base
    identificacao = request.args.get("identificacao")
    if not identificacao:
        return jsonify([])

    sql = """
        SELECT
            to_char(pd.datadestaque, 'DD-MM-YY') AS data_pedido,
            to_char(pd.datadestaque, 'YYYY-MM-DD') AS data_pedido_iso,
            count(*) AS quantidade_itens,
            SUM(pd.quantidade * pd.valorunitario) AS valor_total
        FROM public.pedidodestaque pd
        JOIN public.pedidoitem pi ON pi.pedidoitem = pd.pedidoitem
        JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = pi.pedidocabecalho
        WHERE pc.numeroidentificacao = %s
        GROUP BY pd.datadestaque
        ORDER BY pd.datadestaque DESC
    """
    return _consulta_generica(sql, [identificacao])


@app.route("/api/atas_contratos_pedido_itens")
def api_atas_contratos_pedido_itens():
    # itens (produtos destacados) de um "pedido" especifico - mesma data de destaque, dentro da
    # mesma familia (numeroidentificacao) - ver /api/atas_contratos_pedidos
    identificacao = request.args.get("identificacao")
    data_pedido = request.args.get("data_pedido")
    if not identificacao or not data_pedido:
        return jsonify([])

    sql = """
        SELECT
            p.codigoreferencia AS cod_seplag,
            p.nome AS nome_produto,
            pd.quantidade AS quantidade,
            pd.valorunitario AS valor_unitario,
            (pd.quantidade * pd.valorunitario) AS subtotal
        FROM public.pedidodestaque pd
        JOIN public.pedidoitem pi ON pi.pedidoitem = pd.pedidoitem
        JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = pi.pedidocabecalho
        JOIN public.produto p ON p.produto = pd.produto
        WHERE pc.numeroidentificacao = %s AND pd.datadestaque = %s
        ORDER BY p.nome
    """
    return _consulta_generica(sql, [identificacao, data_pedido])


# base compartilhada pelas telas de dashboard de atas/contratos - mesmo esqueleto (LATERAL com o
# aditivo mais recente da familia) usado em /api/atas_contratos, so que sem paginacao/filtro de tela
_DASHBOARD_BASE_FROM = """
    FROM public.pedidocabecalho pc
    JOIN public.fornecedor forn ON forn.fornecedor = pc.fornecedor
    JOIN public.pessoa pes ON pes.pessoa = forn.pessoa
    LEFT JOIN LATERAL (
        SELECT
            pc2.datafim AS efetivo,
            (
                SELECT SUM(pc3.totalpedido) FROM public.pedidocabecalho pc3
                WHERE pc3.numeroidentificacao = pc.numeroidentificacao
            ) AS valor_total,
            (
                SELECT SUM(pi.quantidadeentregue * pi.valorunitario)
                FROM public.pedidoitem pi
                JOIN public.pedidocabecalho pc4 ON pc4.pedidocabecalho = pi.pedidocabecalho
                WHERE pc4.numeroidentificacao = pc.numeroidentificacao
            ) AS saldo_utilizado
        FROM public.pedidocabecalho pc2
        WHERE pc2.numeroidentificacao = pc.numeroidentificacao
        ORDER BY pc2.numeroaditivo DESC
        LIMIT 1
    ) ult ON TRUE
    WHERE pc.numeroaditivo = 0
"""

# formula do percentual remanescente identica a de /api/atas_contratos (mesma logica da barra de
# saldo) - sem GREATEST(0, ...), negativo (saldo estourado) passa adiante: {percentual} <= 0 em
# filtro_saldo abaixo acaba pegando tambem quem ja passou do saldo, nao so quem zerou exatamente
_DASHBOARD_PERCENTUAL_REMANESCENTE = """
    CASE
        WHEN ult.valor_total > 0
        THEN ROUND(((ult.valor_total - COALESCE(ult.saldo_utilizado, 0)) / ult.valor_total) * 100, 2)
        ELSE 0
    END
"""


def _dashboard_top5(situacao_cond, atapreco, filtro_saldo, ordenacao, limite=5):
    percentual = _DASHBOARD_PERCENTUAL_REMANESCENTE
    sql = f"""
        SELECT
            pes.nome AS fornecedor,
            pc.numeroata AS num_ata,
            pc.numerocontrato AS num_contrato,
            to_char(pc.datainicio, 'DD-MM-YY') AS data_inicio,
            to_char(ult.efetivo, 'DD-MM-YY') AS data_fim,
            ult.valor_total AS saldo_total,
            COALESCE(ult.saldo_utilizado, 0) AS saldo_utilizado,
            (ult.valor_total - COALESCE(ult.saldo_utilizado, 0)) AS saldo_remanescente,
            {percentual} AS percentual_remanescente
        {_DASHBOARD_BASE_FROM}
        AND {situacao_cond}
        AND pc.atapreco = %s
        {filtro_saldo}
        ORDER BY {ordenacao}
        LIMIT {int(limite)}
    """
    return run_query(sql, [atapreco])


_NOMES_MES_PT = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]
_CHAVES_BUCKET = ["cem_por_cento", "acima_50", "acima_30", "acima_10", "zero_por_cento"]


def _ultimos_6_meses():
    # 6 meses cheios (calendario), terminando no mes atual - usado pra alinhar os rotulos das barras
    hoje = datetime.date.today()
    ano, mes = hoje.year, hoje.month
    meses = []
    for _ in range(6):
        meses.append((ano, mes))
        mes -= 1
        if mes == 0:
            mes, ano = 12, ano - 1
    meses.reverse()
    return [{"chave": f"{ano:04d}-{mes:02d}", "rotulo": f"{_NOMES_MES_PT[mes - 1]}/{str(ano)[2:]}"} for ano, mes in meses]


def _dashboard_vencidos_por_mes():
    # atas/contratos vencidos, mes a mes (dos ultimos 6 meses cheios), cada mes dividido pelo
    # percentual de saldo remanescente - vira as barras empilhadas do lado do grafico de pizza
    percentual = _DASHBOARD_PERCENTUAL_REMANESCENTE
    meses = _ultimos_6_meses()
    inicio = meses[0]["chave"] + "-01"

    sql = f"""
        SELECT
            to_char(date_trunc('month', ult.efetivo), 'YYYY-MM') AS mes,
            pc.atapreco AS atapreco,
            count(*) FILTER (WHERE {percentual} = 100) AS cem_por_cento,
            count(*) FILTER (WHERE {percentual} > 50 AND {percentual} < 100) AS acima_50,
            count(*) FILTER (WHERE {percentual} > 30 AND {percentual} <= 50) AS acima_30,
            count(*) FILTER (WHERE {percentual} > 10 AND {percentual} <= 30) AS acima_10,
            count(*) FILTER (WHERE {percentual} <= 10) AS zero_por_cento
        {_DASHBOARD_BASE_FROM}
        AND ult.efetivo IS NOT NULL AND ult.efetivo <= CURRENT_DATE AND ult.efetivo >= %s
        AND pc.atapreco IN ('S', 'N')
        GROUP BY date_trunc('month', ult.efetivo), pc.atapreco
    """
    linhas = run_query(sql, [inicio])
    por_chave = {(linha["mes"], linha["atapreco"]): linha for linha in linhas}

    def _serie(atapreco):
        return [
            {chave: (por_chave.get((mes["chave"], atapreco)) or {}).get(chave, 0) for chave in _CHAVES_BUCKET}
            for mes in meses
        ]

    return {"rotulos": [mes["rotulo"] for mes in meses], "atas": _serie("S"), "contratos": _serie("N")}


def _dashboard_validos_matriz_dias():
    # matriz pros validos: cada linha e um pedaco de percentual de utilizacao (igual a legenda do grafico
    # de pizza), cada coluna quantos dias faltam pra vencer - ajuda a achar quem ta gastando tudo e
    # vencendo logo (prioridade de renovacao) x quem ainda tem tempo/saldo sobrando
    percentual = _DASHBOARD_PERCENTUAL_REMANESCENTE
    dias = "(ult.efetivo - CURRENT_DATE)"
    sql = f"""
        SELECT
            CASE
                WHEN {percentual} = 100 THEN 'cem_por_cento'
                WHEN {percentual} > 50 THEN 'acima_50'
                WHEN {percentual} > 30 THEN 'acima_30'
                WHEN {percentual} > 10 THEN 'acima_10'
                ELSE 'zero_por_cento'
            END AS bucket_percentual,
            count(*) FILTER (WHERE {dias} <= 30) AS dias_30,
            count(*) FILTER (WHERE {dias} > 30 AND {dias} <= 90) AS dias_90,
            count(*) FILTER (WHERE {dias} > 90 AND {dias} <= 180) AS dias_180,
            count(*) FILTER (WHERE {dias} > 180) AS dias_mais
        {_DASHBOARD_BASE_FROM}
        AND ult.efetivo > CURRENT_DATE
        GROUP BY bucket_percentual
    """
    linhas = run_query(sql)
    por_bucket = {linha["bucket_percentual"]: linha for linha in linhas}
    colunas = ["dias_30", "dias_90", "dias_180", "dias_mais"]
    return {chave: {coluna: (por_bucket.get(chave) or {}).get(coluna, 0) for coluna in colunas} for chave in _CHAVES_BUCKET}


def _dashboard_atas_contratos(situacao):
    percentual = _DASHBOARD_PERCENTUAL_REMANESCENTE
    if situacao == "vencidos":
        # so os que venceram nos ultimos 6 meses - vencido sem data (NULL) nao entra, nao da pra saber quando venceu
        situacao_cond = "(ult.efetivo IS NOT NULL AND ult.efetivo <= CURRENT_DATE AND ult.efetivo >= CURRENT_DATE - INTERVAL '6 months')"
    else:
        situacao_cond = "ult.efetivo > CURRENT_DATE"

    def _buckets(filtro_tipo=""):
        sql_buckets = f"""
            SELECT
                count(*) FILTER (WHERE {percentual} = 100) AS cem_por_cento,
                count(*) FILTER (WHERE {percentual} > 50 AND {percentual} < 100) AS acima_50,
                count(*) FILTER (WHERE {percentual} > 30 AND {percentual} <= 50) AS acima_30,
                count(*) FILTER (WHERE {percentual} > 10 AND {percentual} <= 30) AS acima_10,
                count(*) FILTER (WHERE {percentual} <= 10) AS zero_por_cento
            {_DASHBOARD_BASE_FROM}
            AND {situacao_cond}
            {filtro_tipo}
        """
        return run_query(sql_buckets)[0]

    buckets = _buckets()
    # mes a mes so faz sentido pros vencidos (venceu QUANDO) - usado nas barras do lado do grafico de pizza
    por_mes = _dashboard_vencidos_por_mes() if situacao == "vencidos" else None
    # matriz de dias a vencer so faz sentido pros validos (ainda tem prazo pela frente)
    matriz_dias = _dashboard_validos_matriz_dias() if situacao == "validos" else None

    if situacao == "vencidos":
        # maior saldo remanescente primeiro (nao saldo total) - top 10 em vez de top 5, a tela
        # mostra so 5 de cada vez e rola sozinha pelo resto
        filtro_saldo = ""
        ordenacao = "saldo_remanescente DESC NULLS LAST"
        limite = 10
    else:
        # valido com saldo zerado = ja gastou tudo mas ainda ta na validade - risco de faltar
        # produto. maior prazo pra vencer primeiro (mais tempo rodando sem saldo = mais urgente
        # resolver) - top 10 em vez de top 5, a tela mostra so 5 de cada vez e rola sozinha
        filtro_saldo = f"AND {percentual} <= 0"
        ordenacao = "ult.efetivo DESC NULLS LAST"
        limite = 10

    contratos = _dashboard_top5(situacao_cond, "N", filtro_saldo, ordenacao, limite)
    atas = _dashboard_top5(situacao_cond, "S", filtro_saldo, ordenacao, limite)

    return {
        "buckets": buckets,
        "por_mes": por_mes,
        "matriz_dias": matriz_dias,
        "contratos": contratos,
        "atas": atas,
    }


@app.route("/api/dashboard_estoque_armazem")
def api_dashboard_estoque_armazem():
    # valor em estoque = quantidade (por armazem, tabela estoque) * customedio (custo medio do
    # produto, tabela estoquetotal) - customedio eh mais confiavel que o custo de um lote isolado,
    # que pode estar desatualizado/errado se aquele lote em particular teve preco fora da curva
    sql = """
        SELECT
            arm.armazem AS armazem,
            COALESCE(pes.nome, arm.sigla) AS nome_armazem,
            SUM(e.quantidade * et.customedio) AS valor
        FROM public.estoque e
        JOIN public.lote lt ON lt.lote = e.lote
        JOIN public.estoquetotal et ON et.produto = lt.produto
        JOIN public.armazem arm ON arm.armazem = e.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        WHERE arm.tipoarmazem = 'C' AND e.quantidade > 0
        GROUP BY arm.armazem, COALESCE(pes.nome, arm.sigla)
        HAVING SUM(e.quantidade * et.customedio) > 0
        ORDER BY valor DESC
    """
    try:
        dados = run_query(sql)
        valor_total = sum(float(linha["valor"]) for linha in dados) or 1
        for linha in dados:
            linha["percentual"] = round(float(linha["valor"]) / valor_total * 100, 2)
        return jsonify({"dados": dados, "valor_total": valor_total})
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


ARMAZENS_COBERTURA_PONTO_RESSUPRIMENTO = [74714, 194597, 49083881, 228756, 74712]


@app.route("/api/dashboard_ponto_ressuprimento")
def api_dashboard_ponto_ressuprimento():
    # por armazem (lista fixa definida em ARMAZENS_COBERTURA_PONTO_RESSUPRIMENTO): dos itens
    # que tem estoque (quantidade > 0), quantos tem ponto de ressuprimento configurado (hoje isso
    # significa estoqueminimo > 0, ja que o ponto em si vira calculado a partir dele - ver
    # SQL_PONTO_RESSUPRIMENTO_180D) e quantos nao tem
    sql = """
        SELECT
            COALESCE(pes.nome, arm.sigla) AS nome_armazem,
            count(*) FILTER (WHERE ea.quantidade > 0) AS total_itens,
            count(*) FILTER (WHERE ea.quantidade > 0 AND COALESCE(ea.estoqueminimo, 0) = 0) AS sem_ponto,
            count(*) FILTER (WHERE ea.quantidade > 0 AND COALESCE(ea.estoqueminimo, 0) > 0) AS com_ponto
        FROM public.armazem arm
        LEFT JOIN public.estoquearmazem ea ON ea.armazem = arm.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        WHERE arm.armazem = ANY(%s)
        GROUP BY arm.armazem, COALESCE(pes.nome, arm.sigla)
        ORDER BY nome_armazem
    """
    try:
        dados = run_query(sql, [ARMAZENS_COBERTURA_PONTO_RESSUPRIMENTO])
        for linha in dados:
            total = int(linha["total_itens"] or 0) or 1
            linha["percentual_sem"] = round(int(linha["sem_ponto"] or 0) / total * 100, 1)
            linha["percentual_com"] = round(int(linha["com_ponto"] or 0) / total * 100, 1)
        return jsonify(dados)
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/dashboard_itens_ponto_ressuprimento")
def api_dashboard_itens_ponto_ressuprimento():
    # ultimos 20 itens que atingiram o ponto de ressuprimento (estoque atual <= ponto), do mais
    # recente pro mais antigo - "data" vem de estoquearmazem._update, que muda toda vez que a
    # quantidade/parametro daquele produto+armazem e recalculado (ou seja, a cada movimentacao).
    # a tela mostra so 10 de cada vez e rola sozinha pelo resto. armazem (opcional) restringe a um
    # unico armazem pelo nome - usado no gauge do almoxarifado central
    armazem = request.args.get("armazem")
    condicoes = ["arm.tipoarmazem = 'C'", "ea.estoqueminimo > 0", f"ea.quantidade <= {SQL_PONTO_RESSUPRIMENTO_180D}"]
    params = []
    if armazem:
        condicoes.append("pes_arm.nome = %s")
        params.append(armazem)
    where = " AND ".join(condicoes)

    sql = f"""
        SELECT
            p.nome AS nome_produto,
            COALESCE(pes_arm.nome, arm.sigla) AS nome_armazem,
            ea.quantidade AS quantidade_atual,
            {SQL_PONTO_RESSUPRIMENTO_180D} AS ponto_ressuprimento,
            to_char(ea._update, 'DD/MM/YY') AS data
        FROM public.estoquearmazem ea
        JOIN public.armazem arm ON arm.armazem = ea.armazem
        LEFT JOIN public.pessoa pes_arm ON pes_arm.pessoa = arm.pessoa
        JOIN public.produto p ON p.produto = ea.produto
        WHERE {where}
        ORDER BY ea._update DESC
        LIMIT 20
    """
    return _consulta_generica(sql, params)


@app.route("/api/dashboard_gauge_ponto_ressuprimento")
def api_dashboard_gauge_ponto_ressuprimento():
    # gauge por armazem: dos itens com ponto de ressuprimento configurado, quantos estao com
    # estoque suficiente (acima do ponto) - meta fixa de 80%. um gauge por armazem tipo C (ver
    # /api/armazens pra lista completa), armazem default fica o almoxarifado central
    nome_armazem = request.args.get("armazem") or "ALMOXARIFADO CENTRAL"
    sql = f"""
        SELECT
            count(*) FILTER (WHERE ea.estoqueminimo > 0) AS total_com_ponto,
            count(*) FILTER (WHERE ea.estoqueminimo > 0 AND ea.quantidade > {SQL_PONTO_RESSUPRIMENTO_180D}) AS suficientes
        FROM public.estoquearmazem ea
        JOIN public.armazem arm ON arm.armazem = ea.armazem
        LEFT JOIN public.pessoa pes ON pes.pessoa = arm.pessoa
        WHERE arm.tipoarmazem = 'C' AND pes.nome = %s AND ea.quantidade > 0
    """
    try:
        linha = run_query(sql, [nome_armazem])[0]
        total = int(linha["total_com_ponto"])
        suficientes = int(linha["suficientes"])
        percentual = round(suficientes / total * 100, 1) if total else 0
        return jsonify({
            "nome_armazem": nome_armazem,
            "total_com_ponto": total,
            "suficientes": suficientes,
            "percentual": percentual,
            "meta": 80,
        })
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/dashboard_atas_contratos_vencidos")
def api_dashboard_atas_contratos_vencidos():
    try:
        return jsonify(_dashboard_atas_contratos("vencidos"))
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/dashboard_atas_contratos_validos")
def api_dashboard_atas_contratos_validos():
    try:
        return jsonify(_dashboard_atas_contratos("validos"))
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


# ---------------------------------------------------------------------------------------------
# importacao da planilha "CONTROLE GERAL POR ITENS" (processos_aquisicao.html - Processos SESA)
# ---------------------------------------------------------------------------------------------

# cabecalho da planilha (normalizado: maiusculo, sem acento, espaco simples) -> coluna de
# processosesaitem. abas diferentes chamam a mesma coisa de jeitos diferentes
COLUNAS_PLANILHA_SESA = {
    "ANO": "ano",
    "PROCESSO": "processo",
    "TIPO DE AQUISICAO": "tipo_aquisicao",
    "ORIGEM": "origem",
    "PLAN": "plan",
    "CURVA": "curva",
    "COD. LICITAWEB ANTERIOR": "cod_anterior",
    "COD. ANTERIOR": "cod_anterior",
    "NO ITEM": "numero_item",
    "ITEM": "numero_item",
    "CODIGO SRP": "codigo_srp",
    "DESCRICAO": "descricao",
    "APRES": "apresentacao",
    "GRAU DE PRIORIDADE": "grau_prioridade",
    "CLASSIFICACAO": "classificacao",
    "STATUS": "status",
    "ETAPA": "etapa",
    "STATUS/ SITUACAO ATUAL": "etapa",
    "OBSERVACAO": "observacoes",
    "OBSERVACOES": "observacoes",
    "DATA RECEBIMENTO SETORIAL": "data_recebimento_setorial",
    "DIAS SETORIAL": "dias_setorial",
    "DATA MOVIMENTACAO": "data_movimentacao",
    "DIAS MOVIMENTACAO": "dias_movimentacao",
    "RESPONSAVEL": "responsavel",
    "PREGAO": "pregao",
    "ATA": "ata",
    "VIGENCIA": "vigencia",
    "DATA DA ABERTURA DO PROCESSO": "data_abertura",
    "DATA ABERTURA DO PROCESSO": "data_abertura",
    "DATA DO CERTAME": "data_certame",
    "DATA DA HOMOLOGACAO": "data_homologacao",
    "DATA DE ATUALIZACAO": "data_atualizacao",
    "DATA DA ATUALIZACAO": "data_atualizacao",
    "DATA ATUALIZACAO": "data_atualizacao",
    "CARTA DE SOLIDARIEDADE": "carta_solidariedade",
    "ULTIMA AREA": "ultima_area",
    "QUANT DIAS ULTIMA AREA": "dias_ultima_area",
    "OBS (RECURSOS, IMPULGNACOES...)": "obs_recursos",
}

COLUNAS_SESA_INTEIRO = {"ano", "dias_setorial", "dias_movimentacao", "dias_ultima_area"}
COLUNAS_SESA_DATA = {"data_recebimento_setorial", "data_movimentacao", "data_abertura", "data_certame", "data_homologacao"}
COLUNAS_SESA_DATA_HORA = {"data_atualizacao"}
COLUNAS_SESA_ORDEM = list(dict.fromkeys(COLUNAS_PLANILHA_SESA.values()))

TAMANHO_MAXIMO_PLANILHA_SESA = 30 * 1024 * 1024


def _normalizar_cabecalho_sesa(texto):
    texto = unicodedata.normalize("NFKD", str(texto)).encode("ascii", "ignore").decode()
    texto = texto.upper()
    return re.sub(r"\s+", " ", texto).strip()


def _grupo_da_aba(titulo):
    # "MED. 2024-2026" -> "MED", "GASES 2023-2026" -> "GASES"
    achou = re.match(r"\s*([A-Za-z]+)", titulo)
    sigla = achou.group(1).upper() if achou else ""
    return sigla if sigla in GRUPOS_AQUISICAO else None


def _valor_texto_sesa(valor):
    if valor is None:
        return None
    if isinstance(valor, float) and valor.is_integer():
        valor = int(valor)
    if isinstance(valor, datetime.datetime):
        # excel converteu algo tipo "1-2" em data - guarda como dd/mm/aaaa pra nao sumir
        valor = valor.strftime("%d/%m/%Y")
    texto = str(valor).strip()
    return texto or None


def _valor_inteiro_sesa(valor):
    if isinstance(valor, bool) or valor is None:
        return None
    if isinstance(valor, (int, float)):
        return int(valor)
    texto = str(valor).strip()
    return int(texto) if texto.isdigit() else None


def _valor_data_sesa(valor, com_hora=False):
    if isinstance(valor, datetime.datetime):
        return valor if com_hora else valor.date()
    if isinstance(valor, datetime.date):
        return valor
    if isinstance(valor, str):
        try:
            data = datetime.datetime.strptime(valor.strip(), "%d/%m/%Y")
            return data if com_hora else data.date()
        except ValueError:
            return None
    return None


def _ler_planilha_sesa(conteudo):
    # devolve (linhas, resumo) - linhas ja no formato de processosesaitem (sem as chaves de FK)
    pasta = load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True)
    linhas = []
    abas_importadas = []
    abas_ignoradas = []
    avisos = []

    for aba in pasta.worksheets:
        sigla = _grupo_da_aba(aba.title)
        if not sigla:
            abas_ignoradas.append(aba.title.strip())
            continue

        iterador = aba.iter_rows(values_only=True)
        cabecalho = next(iterador, None) or ()
        # coluna da planilha -> coluna do banco. MED tem "PLAN" duas vezes: a segunda eh a curva
        mapa = {}
        usadas = set()
        for indice, titulo in enumerate(cabecalho):
            if titulo is None:
                continue
            chave = _normalizar_cabecalho_sesa(titulo)
            coluna = COLUNAS_PLANILHA_SESA.get(chave)
            if coluna == "plan" and "plan" in usadas:
                coluna = "curva"
            if not coluna:
                avisos.append(f"{aba.title.strip()}: coluna \"{str(titulo).strip()}\" ignorada")
                continue
            if coluna in usadas:
                continue
            mapa[indice] = coluna
            usadas.add(coluna)

        total_aba = 0
        datas_invalidas = 0
        for numero_linha, valores in enumerate(iterador, start=2):
            if not any(v not in (None, "") and not (isinstance(v, str) and not v.strip()) for v in valores):
                continue
            item = {"sigla": sigla, "aba": aba.title.strip(), "linha": numero_linha}
            for indice, coluna in mapa.items():
                valor = valores[indice] if indice < len(valores) else None
                if coluna in COLUNAS_SESA_INTEIRO:
                    item[coluna] = _valor_inteiro_sesa(valor)
                elif coluna in COLUNAS_SESA_DATA or coluna in COLUNAS_SESA_DATA_HORA:
                    item[coluna] = _valor_data_sesa(valor, com_hora=coluna in COLUNAS_SESA_DATA_HORA)
                    if item[coluna] is None and valor not in (None, "") and str(valor).strip():
                        datas_invalidas += 1
                else:
                    item[coluna] = _valor_texto_sesa(valor)
            linhas.append(item)
            total_aba += 1

        if datas_invalidas:
            avisos.append(f"{aba.title.strip()}: {datas_invalidas} célula(s) de data com texto, importadas vazias")
        abas_importadas.append({"aba": aba.title.strip(), "sigla": sigla, "grupo": GRUPOS_AQUISICAO[sigla], "itens": total_aba})

    pasta.close()
    return linhas, {"abas_importadas": abas_importadas, "abas_ignoradas": abas_ignoradas, "avisos": avisos}


SQL_CHAVE_ITEM_SESA = """
    grupoaquisicao, COALESCE(processo, ''), COALESCE(numero_item, ''), COALESCE(codigo_srp, ''), ocorrencia
"""


def _migrar_processosesaitem():
    # tabelas criadas quando a importacao ainda apagava tudo: ganham as colunas novas e a chave
    # unica. ocorrencia das linhas que ja existem sai da ordem da planilha (linha)
    run_query("ALTER TABLE sist_logistica.processosesaimportacao ADD COLUMN IF NOT EXISTS inseridos INTEGER NOT NULL DEFAULT 0")
    run_query("ALTER TABLE sist_logistica.processosesaimportacao ADD COLUMN IF NOT EXISTS atualizados INTEGER NOT NULL DEFAULT 0")
    run_query("ALTER TABLE sist_logistica.processosesaitem ADD COLUMN IF NOT EXISTS ocorrencia INTEGER NOT NULL DEFAULT 1")
    run_query("ALTER TABLE sist_logistica.processosesaitem ADD COLUMN IF NOT EXISTS _update TIMESTAMP NOT NULL DEFAULT now()")
    if run_query("SELECT to_regclass('sist_logistica.uq_processosesaitem_chave') IS NOT NULL AS existe")[0]["existe"]:
        return
    run_query("""
        UPDATE sist_logistica.processosesaitem p SET ocorrencia = n.ordem
        FROM (
            SELECT processosesaitem, row_number() OVER (
                PARTITION BY grupoaquisicao, COALESCE(processo, ''), COALESCE(numero_item, ''), COALESCE(codigo_srp, '')
                ORDER BY linha
            ) AS ordem
            FROM sist_logistica.processosesaitem
        ) n
        WHERE n.processosesaitem = p.processosesaitem AND p.ocorrencia <> n.ordem
    """)
    run_query(f"CREATE UNIQUE INDEX uq_processosesaitem_chave ON sist_logistica.processosesaitem ({SQL_CHAVE_ITEM_SESA})")


def _garantir_tabelas_processos_sesa():
    # banco que ja existia antes dessa funcionalidade nao tem as tabelas - cria na hora
    run_query("CREATE SCHEMA IF NOT EXISTS sist_logistica")
    for nome in ("grupoaquisicao", "processosesaimportacao", "processosesaitem", "processohospitalajuste",
                 "processohospitalmanual", "processohospitalmanualitem", "processohospitaledicao"):
        run_query(TABELAS_SIST_LOGISTICA[nome])
    _migrar_processosesaitem()
    for ddl in INDICES_SIST_LOGISTICA:
        if "processosesaitem" in ddl:
            run_query(ddl)
    _seed_grupos_aquisicao()


@app.route("/api/processos_sesa/importar", methods=["POST"])
def api_importar_processos_sesa():
    arquivo = request.files.get("arquivo")
    if not arquivo or not arquivo.filename:
        return jsonify({"ok": False, "msg": "Selecione um arquivo"}), 400
    if not arquivo.filename.lower().endswith(".xlsx"):
        return jsonify({"ok": False, "msg": "Envie um arquivo .xlsx"}), 400

    if not OPENPYXL_DISPONIVEL:
        return jsonify({"ok": False, "msg": "Importação indisponível: biblioteca openpyxl não instalada no servidor."}), 500

    conteudo = arquivo.read()
    if len(conteudo) > TAMANHO_MAXIMO_PLANILHA_SESA:
        return jsonify({"ok": False, "msg": "Arquivo muito grande (máximo 30MB)"}), 400

    try:
        linhas, resumo = _ler_planilha_sesa(conteudo)
    except Exception as erro:
        return jsonify({"ok": False, "msg": f"Não foi possível ler a planilha: {erro}"}), 400
    if not linhas:
        return jsonify({"ok": False, "msg": "Nenhuma aba de grupo de aquisição encontrada no arquivo"}), 400

    try:
        _garantir_tabelas_processos_sesa()
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500

    # tudo numa transacao so (se der erro no meio, fica o que ja estava). a planilha chega varias
    # vezes, com ou sem mudanca: item novo entra, item que ja existe so eh regravado se algum campo
    # mudou, e item que sumiu da planilha CONTINUA no banco - importacao nunca apaga nada
    conexao = get_conn()
    try:
        with conexao.cursor() as cursor:
            cursor.execute("SELECT grupoaquisicao, sigla FROM sist_logistica.grupoaquisicao")
            grupo_por_sigla = {sigla: grupo for grupo, sigla in cursor.fetchall()}

            cursor.execute("""
                INSERT INTO sist_logistica.processosesaimportacao (arquivo, usuario, total_itens)
                VALUES (%s, %s, %s)
                RETURNING processosesaimportacao
            """, [arquivo.filename, _usuario_sessao() or None, len(linhas)])
            importacao = cursor.fetchone()[0]

            # ocorrencia: 1a, 2a... linha com a mesma chave dentro do arquivo
            contagem_chave = {}
            for item in linhas:
                chave = (item["sigla"], item.get("processo") or "", item.get("numero_item") or "", item.get("codigo_srp") or "")
                contagem_chave[chave] = contagem_chave.get(chave, 0) + 1
                item["ocorrencia"] = contagem_chave[chave]

            colunas_dado = ["aba", "linha"] + COLUNAS_SESA_ORDEM
            colunas = ["processosesaimportacao", "grupoaquisicao", "ocorrencia"] + colunas_dado
            valores = [
                [importacao, grupo_por_sigla[item["sigla"]], item["ocorrencia"], item["aba"], item["linha"]]
                + [item.get(coluna) for coluna in COLUNAS_SESA_ORDEM]
                for item in linhas
            ]
            # chave (processo, n. item, codigo SRP) nao entra no SET - eh ela que identifica o item
            colunas_atualizaveis = [c for c in colunas_dado if c not in ("processo", "numero_item", "codigo_srp")]
            # aba/linha mudam sozinhas quando a planilha ganha linha no meio - regrava, mas nao conta
            # como "atualizado"
            colunas_comparadas = [c for c in colunas_atualizaveis if c not in ("aba", "linha")]

            def chave_item(grupo, processo, numero_item, codigo_srp, ocorrencia):
                return (grupo, processo or "", numero_item or "", codigo_srp or "", ocorrencia)

            cursor.execute(f"""
                SELECT grupoaquisicao, processo, numero_item, codigo_srp, ocorrencia, aba, linha,
                       {', '.join(colunas_comparadas)}
                FROM sist_logistica.processosesaitem
            """)
            existentes = {
                chave_item(*linha[:5]): (linha[5:7], tuple(linha[7:]))
                for linha in cursor.fetchall()
            }

            inseridos = atualizados = 0
            valores_gravar = []
            for item, valor in zip(linhas, valores):
                atual = existentes.get(chave_item(valor[1], item.get("processo"), item.get("numero_item"),
                                                  item.get("codigo_srp"), item["ocorrencia"]))
                if atual is None:
                    inseridos += 1
                elif atual[1] != tuple(item.get(c) for c in colunas_comparadas):
                    atualizados += 1
                elif atual[0] == (item["aba"], item["linha"]):
                    continue  # nada mudou - nem regrava
                valores_gravar.append(valor)

            if valores_gravar:
                psycopg2.extras.execute_values(
                    cursor,
                    f"""
                    INSERT INTO sist_logistica.processosesaitem ({', '.join(colunas)}) VALUES %s
                    ON CONFLICT ({SQL_CHAVE_ITEM_SESA}) DO UPDATE SET
                        {', '.join(f"{c} = EXCLUDED.{c}" for c in colunas_atualizaveis)},
                        processosesaimportacao = EXCLUDED.processosesaimportacao,
                        _update = now()
                    """,
                    valores_gravar,
                    page_size=1000,
                )

            cursor.execute("""
                UPDATE sist_logistica.processosesaimportacao SET inseridos = %s, atualizados = %s
                WHERE processosesaimportacao = %s
            """, [inseridos, atualizados, importacao])
        conexao.commit()
    except Exception as erro:
        conexao.rollback()
        return jsonify({"ok": False, "msg": str(erro)}), 500
    finally:
        conexao.close()

    return jsonify({
        "ok": True,
        "total_itens": len(linhas),
        "inseridos": inseridos,
        "atualizados": atualizados,
        "sem_alteracao": len(linhas) - inseridos - atualizados,
        **resumo,
    })


@app.route("/api/processos_sesa/ultima_importacao")
def api_ultima_importacao_processos_sesa():
    try:
        linhas = run_query("""
            SELECT i.arquivo, i.usuario, i.total_itens, i.inseridos, i.atualizados, i._creation AS data_importacao
            FROM sist_logistica.processosesaimportacao i
            ORDER BY i.processosesaimportacao DESC
            LIMIT 1
        """)
    except psycopg2.Error:
        # tabela ainda nao existe = nunca importou
        return jsonify(None)
    if not linhas:
        return jsonify(None)
    ultima = linhas[0]
    ultima["grupos"] = run_query("""
        SELECT g.sigla, g.nome, count(*) AS itens
        FROM sist_logistica.processosesaitem p
        JOIN sist_logistica.grupoaquisicao g ON g.grupoaquisicao = p.grupoaquisicao
        GROUP BY g.sigla, g.nome
        ORDER BY g.nome
    """)
    ultima["data_importacao"] = ultima["data_importacao"].strftime("%d/%m/%Y %H:%M")
    return jsonify(ultima)


@app.route("/api/grupos_aquisicao")
def api_grupos_aquisicao():
    try:
        return jsonify(run_query("SELECT sigla, nome FROM sist_logistica.grupoaquisicao ORDER BY nome"))
    except psycopg2.Error:
        return jsonify([{"sigla": sigla, "nome": nome} for sigla, nome in sorted(GRUPOS_AQUISICAO.items(), key=lambda g: g[1])])


# true = item vai pra "Processos Hospital": ajuste manual manda; sem ajuste, vale o codigo SRP bater
# com o cod. seplag de algum produto (sem zero a esquerda dos dois lados)
SQL_ITEM_EH_HOSPITAL = """
    CASE
        WHEN aj.acao = 'I' THEN TRUE
        WHEN aj.acao = 'R' THEN FALSE
        ELSE COALESCE(LTRIM(TRIM(p.codigo_srp), '0') IN (
            SELECT NULLIF(LTRIM(TRIM(pr.codigoreferencia), '0'), '') FROM public.produto pr
        ), FALSE)
    END
"""


# itens da planilha SESA (cada um cai em SESA ou Hospital por SQL_ITEM_EH_HOSPITAL) + itens dos
# processos cadastrados a mao (sempre Hospital), no mesmo formato. item_id so eh unico junto com origem
SQL_ITENS_PROCESSOS = f"""
    SELECT
        p.processosesaitem AS item_id, 'planilha' AS origem, NULL::integer AS processohospitalmanual,
        p.grupoaquisicao, p.processo, p.numero_item, p.codigo_srp, p.descricao, p.apresentacao,
        CASE WHEN ed.processo IS NULL THEN p.tipo_aquisicao ELSE ed.tipo_aquisicao END AS tipo_aquisicao,
        CASE WHEN ed.processo IS NULL THEN p.status ELSE ed.status END AS status,
        CASE WHEN ed.processo IS NULL THEN p.etapa ELSE ed.etapa END AS etapa,
        CASE WHEN ed.processo IS NULL THEN p.pregao ELSE ed.pregao END AS pregao,
        CASE WHEN ed.processo IS NULL THEN p.ata ELSE ed.ata END AS ata,
        CASE WHEN ed.processo IS NULL THEN p.vigencia ELSE ed.vigencia END AS vigencia,
        CASE WHEN ed.processo IS NULL THEN p.data_abertura ELSE ed.data_abertura END AS data_abertura,
        GREATEST(p.data_atualizacao, ed._update) AS data_atualizacao, p.linha,
        ({SQL_ITEM_EH_HOSPITAL}) AS eh_hospital
    FROM sist_logistica.processosesaitem p
    LEFT JOIN sist_logistica.processohospitalajuste aj
        ON aj.processo = p.processo AND aj.codigo_srp = COALESCE(p.codigo_srp, '')
    LEFT JOIN sist_logistica.processohospitaledicao ed ON ed.processo = p.processo
    UNION ALL
    SELECT
        mi.processohospitalmanualitem, 'manual', m.processohospitalmanual,
        m.grupoaquisicao, m.processo, mi.numero_item, mi.codigo_srp, mi.descricao, mi.apresentacao,
        m.tipo_aquisicao, m.status, m.etapa, NULL, NULL, NULL,
        m.data_abertura, m._update, mi.processohospitalmanualitem,
        TRUE
    FROM sist_logistica.processohospitalmanualitem mi
    JOIN sist_logistica.processohospitalmanual m ON m.processohospitalmanual = mi.processohospitalmanual
"""


def _sem_especiais_sql(coluna):
    # tira ".", "/" e "-" pra comparar numero de processo/pregao sem depender da formatacao
    # exata (ex.: "24001.020927/2024-08" bate buscando "240010209272024" ou so parte dele)
    return f"regexp_replace({coluna}, '[./-]', '', 'g')"


def _remover_especiais(texto):
    return re.sub(r"[./-]", "", texto or "")


def _filtros_processos_sesa(args):
    # lista=sesa (padrao) ou hospital - as duas saem da mesma tabela, separadas por SQL_ITEM_EH_HOSPITAL.
    # filtros sao por item: processo aparece se algum item dele bate
    lista = args.get("lista", "sesa")
    grupo = args.get("grupo")
    processo = args.get("processo")
    # cod. seplag do filtro = codigo SRP da planilha (mesmo codigo)
    cod_seplag = args.get("cod_seplag")
    status = args.get("status")
    etapa = args.get("etapa")
    pregao = args.get("pregao")
    descricao = args.get("descricao")

    condicoes = ["p.eh_hospital = %s"]
    params = [lista == "hospital"]
    if grupo:
        condicoes.append("g.sigla = %s")
        params.append(grupo)
    if processo:
        condicoes.append(f"{_sem_especiais_sql('p.processo')} ILIKE %s")
        params.append(f"%{_remover_especiais(processo)}%")
    if cod_seplag:
        condicoes.append("p.codigo_srp ILIKE %s")
        params.append(f"%{cod_seplag}%")
    if status:
        condicoes.append("p.status = %s")
        params.append(status)
    if etapa:
        condicoes.append("p.etapa ILIKE %s")
        params.append(f"%{etapa}%")
    if pregao:
        condicoes.append(f"{_sem_especiais_sql('p.pregao')} ILIKE %s")
        params.append(f"%{_remover_especiais(pregao)}%")
    if descricao:
        condicoes.append("p.descricao ILIKE %s")
        params.append(f"%{descricao}%")

    base_from = f"""
        FROM ({SQL_ITENS_PROCESSOS}) p
        JOIN sist_logistica.grupoaquisicao g ON g.grupoaquisicao = p.grupoaquisicao
        WHERE {' AND '.join(condicoes)}
    """
    return base_from, params


def _consultar_processos_sesa(sql, params):
    # planilha nunca importada = None (lista vazia). importada antes de existir a tabela de
    # ajuste (processohospitalajuste) = cria o que falta e tenta de novo
    try:
        return run_query(sql, params)
    except psycopg2.errors.UndefinedTable:
        if not run_query("SELECT to_regclass('sist_logistica.processosesaitem') IS NOT NULL AS existe")[0]["existe"]:
            return None
        _garantir_tabelas_processos_sesa()
        return run_query(sql, params)


# dado do processo (tipo, status, pregao...) eh repetido em cada item da planilha e as vezes diverge
# entre itens - vale o do item atualizado por ultimo
def _campo_item_mais_recente(campo):
    return f"(array_agg(p.{campo} ORDER BY p.data_atualizacao DESC NULLS LAST, p.linha))[1]"


@app.route("/api/processos_sesa")
def api_processos_sesa():
    # um registro por processo (itens vem por fora em /api/processos_sesa/itens, ao clicar)
    try:
        pagina = max(int(request.args.get("pagina", 1)), 1)
    except ValueError:
        pagina = 1
    base_from, params = _filtros_processos_sesa(request.args)
    usuario_logado = _usuario_sessao()

    # favorito eh por processo (bool_or do EXISTS, unico jeito de referenciar coluna nao agrupada
    # dentro de uma agregacao) - favoritos=1 filtra via HAVING (so da pra aplicar depois de agrupar)
    sql_favorito_exists = """
        EXISTS (
            SELECT 1 FROM sist_logistica.processofavorito pf
            WHERE pf.processo = COALESCE(p.processo, '') AND pf.identificacao = %s
        )
    """
    having_favoritos = ""
    params_having = []
    if request.args.get("favoritos") == "1":
        having_favoritos = f"HAVING bool_or({sql_favorito_exists})"
        params_having = [usuario_logado]

    tamanho_pagina = 10
    offset = (pagina - 1) * tamanho_pagina
    vazio = {"dados": [], "total": 0, "total_itens": 0, "pagina": pagina, "tamanho_pagina": tamanho_pagina}

    try:
        contagem = _consultar_processos_sesa(f"""
            SELECT count(*) AS total, COALESCE(sum(qtd_itens), 0) AS total_itens FROM (
                SELECT count(*) AS qtd_itens
                {base_from}
                GROUP BY COALESCE(p.processo, '')
                {having_favoritos}
            ) agrupado
        """, params + params_having)
        if contagem is None:
            return jsonify(vazio)
        dados = run_query(f"""
            SELECT
                COALESCE(p.processo, '') AS processo,
                string_agg(DISTINCT g.nome, ', ') AS grupo,
                {_campo_item_mais_recente("tipo_aquisicao")} AS tipo_aquisicao,
                {_campo_item_mais_recente("status")} AS status,
                {_campo_item_mais_recente("pregao")} AS pregao,
                {_campo_item_mais_recente("ata")} AS ata,
                {_campo_item_mais_recente("vigencia")} AS vigencia,
                to_char(min(p.data_abertura), 'DD/MM/YYYY') AS data_abertura,
                to_char(max(p.data_atualizacao), 'DD/MM/YYYY') AS data_atualizacao,
                count(*) AS itens,
                max(p.processohospitalmanual) AS processohospitalmanual,
                bool_or({sql_favorito_exists}) AS favorito
            {base_from}
            GROUP BY COALESCE(p.processo, '')
            {having_favoritos}
            ORDER BY max(p.data_atualizacao) DESC NULLS LAST, COALESCE(p.processo, '')
            LIMIT %s OFFSET %s
        """, [usuario_logado] + params + params_having + [tamanho_pagina, offset])
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500

    return jsonify({**vazio, "dados": dados, "total": contagem[0]["total"], "total_itens": contagem[0]["total_itens"]})


@app.route("/api/processos_sesa_favoritos", methods=["POST"])
def api_processos_sesa_favoritos_toggle():
    # favorita/desfavorita um processo pro usuario da sessao - cada usuario tem sua propria lista
    dados = request.get_json(force=True)
    processo = dados.get("processo")
    if processo is None:
        return jsonify({"ok": False, "msg": "Informe o processo"}), 400

    identificacao = _usuario_sessao()
    try:
        removido = run_query("""
            DELETE FROM sist_logistica.processofavorito
            WHERE identificacao = %s AND processo = %s
            RETURNING processofavorito
        """, [identificacao, processo])
        if removido:
            return jsonify({"ok": True, "favorito": False})

        run_query("""
            INSERT INTO sist_logistica.processofavorito (identificacao, processo)
            VALUES (%s, %s)
        """, [identificacao, processo])
        return jsonify({"ok": True, "favorito": True})
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500


def _chave_numero_item(item):
    # ordem natural do n. item: "2" antes de "10", "G1 - 2" antes de "G1 - 10", vazio por ultimo
    texto = item.get("numero_item") or ""
    partes = re.findall(r"\d+|[^\d\s-]+", texto)
    return (not texto, [(0, int(parte), "") if parte.isdigit() else (1, 0, parte.upper()) for parte in partes])


@app.route("/api/processos_sesa/itens")
def api_itens_processo_sesa():
    # itens de um processo na lista pedida (respeitando os mesmos filtros da listagem)
    base_from, params = _filtros_processos_sesa(request.args)
    try:
        itens = _consultar_processos_sesa(f"""
            SELECT p.item_id, p.origem, p.numero_item, p.codigo_srp, p.descricao, p.apresentacao, p.etapa
            {base_from} AND COALESCE(p.processo, '') = %s
            ORDER BY p.linha
        """, params + [request.args.get("processo_exato", "")])
        itens = itens or []
        if request.args.get("lista") == "hospital":
            _incluir_estoque_e_saldos(itens, _usuario_para_filtro_armazem(_usuario_sessao()))
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500
    return jsonify(sorted(itens, key=_chave_numero_item))


def _normalizar_codigo_seplag(codigo):
    return (codigo or "").strip().lstrip("0")


def _incluir_estoque_e_saldos(itens, usuario_logado):
    # pra cada item da lista Hospital: estoque atual (mesma soma de lotes de Controle de Estoque,
    # restrita aos armazens do usuario) e saldo a entregar em atas e em contratos validos (mesma
    # regra do Abastecimento) - somando todos os produtos com cod. seplag = codigo SRP do item
    codigos = sorted({_normalizar_codigo_seplag(item["codigo_srp"]) for item in itens} - {""})
    for item in itens:
        item.update({"total_estoque": 0, "saldo_ata": 0, "saldo_contrato": 0})
    if not codigos:
        return

    produtos = run_query("""
        SELECT produto, LTRIM(TRIM(codigoreferencia), '0') AS codigo
        FROM public.produto
        WHERE NULLIF(LTRIM(TRIM(codigoreferencia), '0'), '') = ANY(%s)
    """, [codigos])
    ids_produtos = [linha["produto"] for linha in produtos]
    if not ids_produtos:
        return

    filtro_armazem, params_armazem = _fragmento_filtro_armazem("ea.armazem", usuario_logado, None)
    estoques = run_query(f"""
        SELECT lt.produto, SUM(e.quantidade) AS total
        FROM public.lote lt
        JOIN public.estoque e ON e.lote = lt.lote
        JOIN public.estoquearmazem ea ON ea.produto = lt.produto AND ea.armazem = e.armazem
        WHERE lt.produto = ANY(%s) {filtro_armazem}
        GROUP BY lt.produto
    """, [ids_produtos] + params_armazem)
    saldos = run_query(f"""
        SELECT
            pi.produto,
            COALESCE(SUM(pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) FILTER (WHERE {_sql_atapreco_efetivo('pc')} = 'S'), 0) AS saldo_ata,
            COALESCE(SUM(pi.quantidade - COALESCE(pi.quantidadeentregue, 0)) FILTER (WHERE {_sql_atapreco_efetivo('pc')} = 'N'), 0) AS saldo_contrato
        FROM public.pedidoitem pi
        JOIN public.pedidocabecalho pc ON pc.pedidocabecalho = pi.pedidocabecalho
        WHERE pi.produto = ANY(%s)
        AND {SQL_PEDIDO_VIGENTE}
        GROUP BY pi.produto
    """, [ids_produtos])

    estoque_por_produto = {linha["produto"]: float(linha["total"] or 0) for linha in estoques}
    saldo_por_produto = {linha["produto"]: linha for linha in saldos}
    por_codigo = {}
    for linha in produtos:
        soma = por_codigo.setdefault(linha["codigo"], {"total_estoque": 0.0, "saldo_ata": 0.0, "saldo_contrato": 0.0})
        soma["total_estoque"] += estoque_por_produto.get(linha["produto"], 0.0)
        saldo = saldo_por_produto.get(linha["produto"])
        if saldo:
            soma["saldo_ata"] += float(saldo["saldo_ata"])
            soma["saldo_contrato"] += float(saldo["saldo_contrato"])

    for item in itens:
        item.update(por_codigo.get(_normalizar_codigo_seplag(item["codigo_srp"]), {}))


@app.route("/api/estoque_processos_aquisicao")
def api_estoque_processos_aquisicao():
    # botao "Processos de Aquisição" do estoque.html: processos (planilha SESA e manuais, das duas
    # listas) que tem item com codigo SRP = cod. seplag do produto. um registro por processo, com o
    # dado do item atualizado por ultimo (mesma regra da listagem de processos_aquisicao.html)
    produto = request.args.get("produto")
    if not produto:
        return jsonify([])
    try:
        linhas = run_query("SELECT codigoreferencia FROM public.produto WHERE produto = %s", [produto])
        codigo = _normalizar_codigo_seplag(linhas[0]["codigoreferencia"]) if linhas else ""
        if not codigo:
            return jsonify([])
        processos = _consultar_processos_sesa(f"""
            SELECT
                p.processo,
                {_campo_item_mais_recente("status")} AS status,
                {_campo_item_mais_recente("etapa")} AS etapa,
                {_campo_item_mais_recente("pregao")} AS pregao,
                {_campo_item_mais_recente("ata")} AS ata,
                {_campo_item_mais_recente("vigencia")} AS vigencia,
                to_char(max(p.data_atualizacao), 'DD/MM/YYYY') AS data_atualizacao
            FROM ({SQL_ITENS_PROCESSOS}) p
            WHERE LTRIM(TRIM(p.codigo_srp), '0') = %s AND p.processo IS NOT NULL
            GROUP BY p.processo
            ORDER BY max(p.data_atualizacao) DESC NULLS LAST, p.processo
        """, [codigo])
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500
    return jsonify(processos or [])


@app.route("/api/processos_sesa/descricoes_sugestoes")
def api_descricoes_sugestoes_processos():
    # sugestao do filtro Descricao enquanto digita - descricoes dos itens de processo (planilha e
    # manuais), nao do catalogo de produto. respeita o grupo selecionado nos botoes
    termo = request.args.get("termo", "").strip()
    if not termo:
        return jsonify([])
    grupo = request.args.get("grupo")
    filtro_grupo = "AND g.sigla = %s" if grupo else ""
    params = [f"%{termo}%"] + ([grupo] if grupo else []) + [f"{termo}%"]
    try:
        # quem comeca com o que foi digitado vem antes de quem so contem
        linhas = _consultar_processos_sesa(f"""
            SELECT d.descricao
            FROM (
                SELECT descricao, grupoaquisicao FROM sist_logistica.processosesaitem
                UNION ALL
                SELECT mi.descricao, m.grupoaquisicao
                FROM sist_logistica.processohospitalmanualitem mi
                JOIN sist_logistica.processohospitalmanual m ON m.processohospitalmanual = mi.processohospitalmanual
            ) d
            JOIN sist_logistica.grupoaquisicao g ON g.grupoaquisicao = d.grupoaquisicao
            WHERE d.descricao ILIKE %s {filtro_grupo}
            GROUP BY d.descricao
            ORDER BY bool_or(d.descricao ILIKE %s) DESC, d.descricao
            LIMIT 10
        """, params)
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500
    return jsonify([linha["descricao"] for linha in linhas or []])


@app.route("/api/processos_sesa/status")
def api_status_processos_sesa():
    try:
        linhas = _consultar_processos_sesa(f"""
            SELECT DISTINCT status FROM ({SQL_ITENS_PROCESSOS}) p
            WHERE status IS NOT NULL ORDER BY status
        """, None) or []
    except psycopg2.Error:
        return jsonify([])
    return jsonify([linha["status"] for linha in linhas])


@app.route("/api/processos_sesa/etapas")
def api_etapas_processos_sesa():
    try:
        linhas = _consultar_processos_sesa(f"""
            SELECT DISTINCT etapa FROM ({SQL_ITENS_PROCESSOS}) p
            WHERE etapa IS NOT NULL ORDER BY etapa
        """, None) or []
    except psycopg2.Error:
        return jsonify([])
    return jsonify([linha["etapa"] for linha in linhas])


@app.route("/api/processos_sesa/mover", methods=["POST"])
def api_mover_processo_sesa():
    # botao Incluir (Processos SESA -> Hospital) e Remover (Hospital -> SESA)
    dados = request.get_json(force=True)
    processosesaitem = dados.get("processosesaitem")
    destino = dados.get("destino")
    if destino not in ("hospital", "sesa") or not processosesaitem:
        return jsonify({"ok": False, "msg": "Requisição inválida"}), 400

    try:
        _garantir_tabelas_processos_sesa()
        item = run_query(
            "SELECT processo, COALESCE(codigo_srp, '') AS codigo_srp FROM sist_logistica.processosesaitem WHERE processosesaitem = %s",
            [processosesaitem],
        )
        if not item:
            return jsonify({"ok": False, "msg": "Item não encontrado (a planilha pode ter sido reimportada)"}), 404
        if not item[0]["processo"]:
            return jsonify({"ok": False, "msg": "Item sem número de processo"}), 400

        run_query("""
            INSERT INTO sist_logistica.processohospitalajuste (processo, codigo_srp, acao, usuario)
            VALUES (%s, %s, %s, %s)
            ON CONFLICT (processo, codigo_srp)
            DO UPDATE SET acao = EXCLUDED.acao, usuario = EXCLUDED.usuario, _update = now()
        """, [item[0]["processo"], item[0]["codigo_srp"], "I" if destino == "hospital" else "R",
              _usuario_sessao() or None])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500

    return jsonify({"ok": True})


# alem de administrador, perfis que podem editar processo da lista Hospital
PERFIS_EDITAM_PROCESSO_HOSPITAL = {"Compras"}


def _usuario_pode_editar_processo(usuario_logado):
    if not usuario_logado:
        return False
    linhas = run_query("""
        SELECT sp.administrador, sp.nome
        FROM sist_logistica.sistemausuario su
        JOIN sist_logistica.sistemaperfil sp ON sp.sistemaperfil = su.sistemaperfil
        WHERE su.identificacao = %s
    """, [usuario_logado])
    return bool(linhas) and (bool(linhas[0]["administrador"]) or linhas[0]["nome"] in PERFIS_EDITAM_PROCESSO_HOSPITAL)


def _resposta_sem_permissao_edicao():
    return jsonify({"ok": False, "msg": "Somente perfis Administrador e Compras podem editar processos"}), 403


@app.route("/api/processos_hospital/permissoes")
def api_permissoes_processo_hospital():
    try:
        return jsonify({"pode_editar": _usuario_pode_editar_processo(_usuario_sessao())})
    except Exception:
        return jsonify({"pode_editar": False})


@app.route("/api/processos_hospital/edicao")
def api_dados_edicao_processo_hospital():
    # valores atuais (ja com edicao anterior, se tiver) do processo da planilha, pra preencher o form
    processo = request.args.get("processo") or ""
    try:
        linhas = _consultar_processos_sesa(f"""
            SELECT
                p.processo,
                {_campo_item_mais_recente("tipo_aquisicao")} AS tipo_aquisicao,
                {_campo_item_mais_recente("status")} AS status,
                {_campo_item_mais_recente("etapa")} AS etapa,
                {_campo_item_mais_recente("pregao")} AS pregao,
                {_campo_item_mais_recente("ata")} AS ata,
                {_campo_item_mais_recente("vigencia")} AS vigencia,
                to_char(min(p.data_abertura), 'YYYY-MM-DD') AS data_abertura
            FROM ({SQL_ITENS_PROCESSOS}) p
            WHERE p.origem = 'planilha' AND p.processo = %s
            GROUP BY p.processo
        """, [processo])
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500
    if not linhas:
        return jsonify({"erro": "Processo não encontrado"}), 404
    return jsonify(linhas[0])


@app.route("/api/processos_hospital/edicao", methods=["PUT"])
def api_editar_processo_hospital():
    dados = request.get_json(force=True)
    if not _usuario_pode_editar_processo(_usuario_sessao()):
        return _resposta_sem_permissao_edicao()

    processo = (dados.get("processo") or "").strip()
    if not processo:
        return jsonify({"ok": False, "msg": "Processo inválido"}), 400
    data_abertura = (dados.get("data_abertura") or "").strip() or None
    if data_abertura:
        try:
            datetime.date.fromisoformat(data_abertura)
        except ValueError:
            return jsonify({"ok": False, "msg": "Data de abertura inválida"}), 400

    def texto(campo):
        return (dados.get(campo) or "").strip() or None

    try:
        _garantir_tabelas_processos_sesa()
        existe = run_query("SELECT 1 FROM sist_logistica.processosesaitem WHERE processo = %s LIMIT 1", [processo])
        if not existe:
            return jsonify({"ok": False, "msg": "Processo não encontrado na planilha"}), 404
        run_query("""
            INSERT INTO sist_logistica.processohospitaledicao
                (processo, tipo_aquisicao, status, etapa, pregao, ata, vigencia, data_abertura, usuario)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            ON CONFLICT (processo) DO UPDATE SET
                tipo_aquisicao = EXCLUDED.tipo_aquisicao, status = EXCLUDED.status, etapa = EXCLUDED.etapa,
                pregao = EXCLUDED.pregao, ata = EXCLUDED.ata, vigencia = EXCLUDED.vigencia,
                data_abertura = EXCLUDED.data_abertura, usuario = EXCLUDED.usuario, _update = now()
        """, [processo, texto("tipo_aquisicao"), texto("status"), texto("etapa"), texto("pregao"),
              texto("ata"), texto("vigencia"), data_abertura, _usuario_sessao()])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


@app.route("/api/processos_hospital/produtos")
def api_produtos_processo_hospital():
    # busca de produto pelo cod. seplag pra incluir em processo manual da lista Hospital
    cod_seplag = (request.args.get("cod_seplag") or "").strip()
    if not cod_seplag:
        return jsonify([])
    return _consulta_generica("""
        SELECT
            p.produto,
            p.codigoreferencia AS cod_seplag,
            p.nome AS nome_produto,
            up.sigla AS apresentacao
        FROM public.produto p
        LEFT JOIN public.unidadeproduto up ON up.unidadeproduto = p.unidadeproduto
        WHERE p.codigoreferencia ILIKE %s
        ORDER BY (TRIM(p.codigoreferencia) = %s) DESC, p.codigoreferencia, p.nome
        LIMIT 20
    """, [f"%{cod_seplag}%", cod_seplag])


def _validar_processo_manual(dados):
    # devolve (campos, ids de produto) ou levanta ValueError com a mensagem pro usuario
    processo = (dados.get("processo") or "").strip()
    grupo = dados.get("grupo")
    produtos = []
    for produto in dados.get("produtos") or []:
        try:
            produto = int(produto)
        except (TypeError, ValueError):
            raise ValueError("Produto inválido")
        if produto not in produtos:
            produtos.append(produto)
    if not processo:
        raise ValueError("Informe o número do processo")
    if grupo not in GRUPOS_AQUISICAO:
        raise ValueError("Selecione o grupo de aquisição")
    if not produtos:
        raise ValueError("Inclua pelo menos um item no processo")

    data_abertura = (dados.get("data_abertura") or "").strip() or None
    if data_abertura:
        try:
            datetime.date.fromisoformat(data_abertura)
        except ValueError:
            raise ValueError("Data de abertura inválida")

    campos = {
        "processo": processo,
        "grupo": grupo,
        "tipo_aquisicao": (dados.get("tipo_aquisicao") or "").strip() or None,
        "status": (dados.get("status") or "").strip() or None,
        "etapa": (dados.get("etapa") or "").strip() or None,
        "data_abertura": data_abertura,
        "usuario": _usuario_sessao() or None,
    }
    return campos, produtos


def _gravar_itens_processo_manual(cursor, processohospitalmanual, produtos):
    # refaz a lista de itens do zero, numerando 1..n na ordem em que vieram da tela - dado do item
    # (cod. seplag, nome, apresentacao) vem do produto nessa hora
    cursor.execute("DELETE FROM sist_logistica.processohospitalmanualitem WHERE processohospitalmanual = %s",
                   [processohospitalmanual])
    cursor.execute("""
        SELECT p.produto, p.codigoreferencia, p.nome, up.sigla
        FROM public.produto p
        LEFT JOIN public.unidadeproduto up ON up.unidadeproduto = p.unidadeproduto
        WHERE p.produto = ANY(%s)
    """, [produtos])
    por_produto = {int(linha[0]): linha for linha in cursor.fetchall()}
    faltando = [produto for produto in produtos if produto not in por_produto]
    if faltando:
        raise ValueError(f"Produto não encontrado: {faltando[0]}")
    psycopg2.extras.execute_values(cursor, """
        INSERT INTO sist_logistica.processohospitalmanualitem
            (processohospitalmanual, numero_item, produto, codigo_srp, descricao, apresentacao)
        VALUES %s
    """, [
        [processohospitalmanual, str(numero), produto,
         (por_produto[produto][1] or "").strip() or None, por_produto[produto][2], por_produto[produto][3]]
        for numero, produto in enumerate(produtos, start=1)
    ])


def _salvar_processo_manual(processohospitalmanual=None):
    # processohospitalmanual None = cria, senao atualiza - cabecalho e itens numa transacao so
    try:
        campos, produtos = _validar_processo_manual(request.get_json(force=True))
        _garantir_tabelas_processos_sesa()
    except ValueError as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 400
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500

    conexao = get_conn()
    try:
        with conexao.cursor() as cursor:
            cursor.execute(
                "SELECT processohospitalmanual FROM sist_logistica.processohospitalmanual WHERE processo = %s",
                [campos["processo"]],
            )
            existente = cursor.fetchone()
            if existente and existente[0] != processohospitalmanual:
                return jsonify({"ok": False, "msg": "Já existe um processo manual com esse número"}), 400

            valores = [campos["processo"], campos["grupo"], campos["tipo_aquisicao"], campos["status"],
                       campos["etapa"], campos["data_abertura"], campos["usuario"]]
            if processohospitalmanual is None:
                cursor.execute("""
                    INSERT INTO sist_logistica.processohospitalmanual
                        (processo, grupoaquisicao, tipo_aquisicao, status, etapa, data_abertura, usuario)
                    SELECT %s, grupoaquisicao, %s, %s, %s, %s, %s
                    FROM sist_logistica.grupoaquisicao WHERE sigla = %s
                    RETURNING processohospitalmanual
                """, [valores[0]] + valores[2:] + [campos["grupo"]])
            else:
                cursor.execute("""
                    UPDATE sist_logistica.processohospitalmanual SET
                        processo = %s,
                        grupoaquisicao = (SELECT grupoaquisicao FROM sist_logistica.grupoaquisicao WHERE sigla = %s),
                        tipo_aquisicao = %s, status = %s, etapa = %s, data_abertura = %s, usuario = %s,
                        _update = now()
                    WHERE processohospitalmanual = %s
                    RETURNING processohospitalmanual
                """, valores + [processohospitalmanual])
            linha = cursor.fetchone()
            if not linha:
                return jsonify({"ok": False, "msg": "Processo não encontrado"}), 404
            _gravar_itens_processo_manual(cursor, linha[0], produtos)
        conexao.commit()
        return jsonify({"ok": True, "processohospitalmanual": linha[0]})
    except ValueError as erro:
        conexao.rollback()
        return jsonify({"ok": False, "msg": str(erro)}), 400
    except Exception as erro:
        conexao.rollback()
        return jsonify({"ok": False, "msg": str(erro)}), 500
    finally:
        conexao.close()


@app.route("/api/processos_hospital_manual", methods=["POST"])
def api_criar_processo_manual():
    return _salvar_processo_manual()


@app.route("/api/processos_hospital_manual/<int:processohospitalmanual>", methods=["PUT"])
def api_editar_processo_manual(processohospitalmanual):
    if not _usuario_pode_editar_processo(_usuario_sessao()):
        return _resposta_sem_permissao_edicao()
    return _salvar_processo_manual(processohospitalmanual)


@app.route("/api/processos_hospital_manual/<int:processohospitalmanual>")
def api_processo_manual(processohospitalmanual):
    try:
        linhas = run_query("""
            SELECT m.processohospitalmanual, m.processo, g.sigla AS grupo, m.tipo_aquisicao, m.status,
                   m.etapa, to_char(m.data_abertura, 'YYYY-MM-DD') AS data_abertura
            FROM sist_logistica.processohospitalmanual m
            JOIN sist_logistica.grupoaquisicao g ON g.grupoaquisicao = m.grupoaquisicao
            WHERE m.processohospitalmanual = %s
        """, [processohospitalmanual])
        if not linhas:
            return jsonify({"erro": "Processo não encontrado"}), 404
        processo = linhas[0]
        processo["itens"] = run_query("""
            SELECT mi.produto, mi.codigo_srp AS cod_seplag, mi.descricao AS nome_produto, mi.apresentacao
            FROM sist_logistica.processohospitalmanualitem mi
            WHERE mi.processohospitalmanual = %s
            ORDER BY mi.numero_item::integer
        """, [processohospitalmanual])
        return jsonify(processo)
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/processos_hospital_manual/<int:processohospitalmanual>", methods=["DELETE"])
def api_excluir_processo_manual(processohospitalmanual):
    if not _usuario_pode_editar_processo(_usuario_sessao()):
        return _resposta_sem_permissao_edicao()
    try:
        run_query("DELETE FROM sist_logistica.processohospitalmanual WHERE processohospitalmanual = %s",
                  [processohospitalmanual])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


@app.route("/api/processos_hospital_manual/item/<int:processohospitalmanualitem>", methods=["DELETE"])
def api_remover_item_processo_manual(processohospitalmanualitem):
    # botao Remover num item de processo manual: apaga o item (nao tem lista SESA pra onde voltar).
    # processo que fica sem item nenhum sai junto
    try:
        linhas = run_query("""
            DELETE FROM sist_logistica.processohospitalmanualitem WHERE processohospitalmanualitem = %s
            RETURNING processohospitalmanual
        """, [processohospitalmanualitem])
        if linhas:
            run_query("""
                DELETE FROM sist_logistica.processohospitalmanual m
                WHERE m.processohospitalmanual = %s
                AND NOT EXISTS (
                    SELECT 1 FROM sist_logistica.processohospitalmanualitem mi
                    WHERE mi.processohospitalmanual = m.processohospitalmanual
                )
            """, [linhas[0]["processohospitalmanual"]])
            run_query("UPDATE sist_logistica.processohospitalmanual SET _update = now() WHERE processohospitalmanual = %s",
                      [linhas[0]["processohospitalmanual"]])
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True})


# ---------------------------------------------------------------------------------------------
# planejamento de aquisicao (planejamento_aquisicao.html) - sugestao de compra pela media mensal
# de consumo dos ultimos 6 meses. a lista nao eh gravada: vive na tela e sai por exportacao
# ---------------------------------------------------------------------------------------------

def _sql_planejamento_aquisicao(args, produtos=None):
    # consumo = toda saida (saidacabecalho nao estornada, status <> 'E') dos armazens do usuario
    # (ou do armazem escolhido), nos ultimos 6 meses ate hoje - data no futuro eh lixo de digitacao
    # na base e fica de fora. produtos=None: so quem teve consumo no periodo (botao Gerar);
    # lista de ids: esses produtos, mesmo sem consumo (botao Inserir itens)
    usuario_logado = _usuario_para_filtro_armazem(_usuario_sessao())
    armazem = args.get("armazem")
    filtro_saida, params_saida = _fragmento_filtro_armazem("sc.armazem", usuario_logado, armazem)
    filtro_estoque, params_estoque = _fragmento_filtro_armazem("e2.armazem", usuario_logado, armazem)

    condicoes = []
    params = []
    if produtos is None:
        filtro_produto_consumo = ""
        filtro_produto_estoque = "AND lt2.produto IN (SELECT produto FROM consumo)"
        origem = "consumo c JOIN public.produto p ON p.produto = c.produto"
        params_produto_consumo = []
        params_produto_estoque = []
        condicoes.append("c.consumo_6m > 0")
    else:
        filtro_produto_consumo = "AND lt.produto = ANY(%s)"
        filtro_produto_estoque = "AND lt2.produto = ANY(%s)"
        origem = "public.produto p LEFT JOIN consumo c ON c.produto = p.produto"
        params_produto_consumo = [produtos]
        params_produto_estoque = [produtos]
        condicoes.append("p.produto = ANY(%s)")
        params.append(produtos)

    classe = args.get("classe")
    subgrupo = args.get("subgrupo")
    if classe:
        condicoes.append("cl.descricao ILIKE %s")
        params.append(f"%{classe}%")
    if subgrupo:
        condicoes.append("sg.descricao ILIKE %s")
        params.append(f"%{subgrupo}%")

    sql = f"""
        WITH consumo AS (
            SELECT lt.produto, SUM(si.quantidade) AS consumo_6m
            FROM public.saidaitem si
            JOIN public.saidacabecalho sc ON sc.saidacabecalho = si.saidacabecalho
            JOIN public.estoque e ON e.estoque = si.estoque
            JOIN public.lote lt ON lt.lote = e.lote
            WHERE sc.status <> 'E'
            AND sc.data >= CURRENT_DATE - INTERVAL '6 months'
            AND sc.data < CURRENT_DATE + 1
            {filtro_saida}
            {filtro_produto_consumo}
            GROUP BY lt.produto
        ),
        estoque_atual AS (
            SELECT lt2.produto, SUM(e2.quantidade) AS total
            FROM public.estoque e2
            JOIN public.lote lt2 ON lt2.lote = e2.lote
            WHERE 1=1 {filtro_estoque} {filtro_produto_estoque}
            GROUP BY lt2.produto
        )
        SELECT
            p.produto AS cod_produto,
            p.codigoreferencia AS cod_seplag,
            p.codigo AS cod_almox,
            p.nome AS nome_produto,
            p.descricao AS descricao_produto,
            cl.descricao AS classe,
            sg.descricao AS sub_grupo,
            up.sigla AS apresentacao,
            COALESCE(c.consumo_6m, 0) AS consumo_6m,
            ROUND(COALESCE(c.consumo_6m, 0) / 6, 2) AS media_mensal,
            COALESCE(ea.total, 0) AS total_estoque,
            COALESCE(et.customedio, 0) AS valor_unitario
        FROM {origem}
        LEFT JOIN estoque_atual ea ON ea.produto = p.produto
        LEFT JOIN public.classe cl ON cl.classe = p.classe
        LEFT JOIN public.subgrupo sg ON sg.subgrupo = cl.subgrupo
        LEFT JOIN public.unidadeproduto up ON up.unidadeproduto = p.unidadeproduto
        LEFT JOIN public.estoquetotal et ON et.produto = p.produto
        WHERE {' AND '.join(condicoes)}
        ORDER BY p.nome
    """
    return sql, params_saida + params_produto_consumo + params_estoque + params_produto_estoque + params


@app.route("/api/planejamento_aquisicao")
def api_planejamento_aquisicao():
    # botao Gerar - sem classe/subgrupo/armazem = todo produto com consumo nos armazens do usuario
    sql, params = _sql_planejamento_aquisicao(request.args)
    return _consulta_generica(sql, params)


@app.route("/api/planejamento_aquisicao/produtos")
def api_planejamento_aquisicao_produtos():
    # botao Inserir itens - busca por cod. seplag, cod. produto ou nome e devolve no mesmo formato
    # da lista gerada (consumo/estoque calculados pro mesmo escopo de armazem)
    termo = (request.args.get("termo") or "").strip()
    if not termo:
        return jsonify([])
    try:
        candidatos = run_query("""
            SELECT produto FROM public.produto
            WHERE codigoreferencia ILIKE %s OR produto::text = %s OR nome ILIKE %s
            ORDER BY (TRIM(codigoreferencia) = %s) DESC, nome
            LIMIT 20
        """, [f"%{termo}%", termo, f"%{termo}%", termo])
        if not candidatos:
            return jsonify([])
        sql, params = _sql_planejamento_aquisicao(request.args, [int(linha["produto"]) for linha in candidatos])
        return jsonify(run_query(sql, params))
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


_tabelas_planejamento_prontas = False


def _garantir_tabelas_planejamento():
    global _tabelas_planejamento_prontas
    if _tabelas_planejamento_prontas:
        return
    run_query("CREATE SCHEMA IF NOT EXISTS sist_logistica")
    for nome in ("planejamentoaquisicao", "planejamentoaquisicaoitem"):
        run_query(TABELAS_SIST_LOGISTICA[nome])
    _tabelas_planejamento_prontas = True


def _gerar_numero_planejamento():
    # "NN/ano" - NN eh o maior prefixo numerico ja usado nesse ano, mais 1 (sem reaproveitar buraco
    # de numero excluido, soma do zero se nunca teve planejamento nesse ano ainda)
    ano = datetime.date.today().year
    linhas = run_query(
        "SELECT numero FROM sist_logistica.planejamentoaquisicao WHERE numero LIKE %s", [f"%/{ano}"]
    )
    maior = 0
    for linha in linhas:
        prefixo = (linha["numero"] or "").split("/")[0]
        if prefixo.isdigit():
            maior = max(maior, int(prefixo))
    return f"{maior + 1:02d}/{ano}"


@app.route("/api/planejamento_aquisicao/salvar", methods=["POST"])
def api_planejamento_aquisicao_salvar():
    # botao Salvar - grava o planejamento com numero (informado ou gerado "NN/ano") e os itens
    # (so produto + quantidade + valor_unitario: consumo/estoque sao recalculados na hora de
    # reaproveitar, nao fica uma foto velha guardada)
    dados = request.get_json(force=True) or {}
    numero = (dados.get("numero") or "").strip()
    itens = dados.get("itens")
    if not isinstance(itens, list) or not itens:
        return jsonify({"ok": False, "msg": "Inclua pelo menos um item antes de salvar"}), 400

    linhas_item = []
    for item in itens:
        try:
            produto = int(item.get("cod_produto"))
            quantidade = float(item.get("quantidade") or 0)
            valor_unitario = float(item.get("valor_unitario") or 0)
        except (TypeError, ValueError):
            return jsonify({"ok": False, "msg": "Item da lista com produto/quantidade/valor inválido"}), 400
        linhas_item.append((produto, quantidade, valor_unitario))

    try:
        _garantir_tabelas_planejamento()
        if numero:
            existe = run_query(
                "SELECT 1 FROM sist_logistica.planejamentoaquisicao WHERE numero = %s", [numero]
            )
            if existe:
                return jsonify({"ok": False, "msg": f"Já existe um planejamento com o número {numero}"}), 400
        else:
            numero = _gerar_numero_planejamento()

        conexao = get_conn()
        try:
            with conexao.cursor() as cursor:
                cursor.execute(
                    "INSERT INTO sist_logistica.planejamentoaquisicao (numero, identificacao) VALUES (%s, %s) "
                    "RETURNING planejamentoaquisicao",
                    [numero, _usuario_sessao()],
                )
                planejamentoaquisicao = cursor.fetchone()[0]
                cursor.executemany(
                    "INSERT INTO sist_logistica.planejamentoaquisicaoitem "
                    "(planejamentoaquisicao, produto, quantidade, valor_unitario) VALUES (%s, %s, %s, %s)",
                    [(planejamentoaquisicao, produto, quantidade, valor_unitario)
                     for produto, quantidade, valor_unitario in linhas_item],
                )
            conexao.commit()
        except Exception:
            conexao.rollback()
            raise
        finally:
            conexao.close()
    except Exception as erro:
        return jsonify({"ok": False, "msg": str(erro)}), 500
    return jsonify({"ok": True, "numero": numero})


@app.route("/api/planejamento_aquisicao/salvos")
def api_planejamento_aquisicao_salvos():
    # tela "Planejamentos Salvos" - um registro por planejamento, com totais calculados em cima
    # dos itens gravados
    try:
        _garantir_tabelas_planejamento()
        return jsonify(run_query("""
            SELECT
                pa.planejamentoaquisicao,
                pa.numero,
                pa.identificacao,
                to_char(pa._creation, 'DD-MM-YY HH24:MI') AS criado_em,
                count(pai.planejamentoaquisicaoitem) AS itens,
                COALESCE(SUM(pai.quantidade * pai.valor_unitario), 0) AS valor_total_mensal
            FROM sist_logistica.planejamentoaquisicao pa
            LEFT JOIN sist_logistica.planejamentoaquisicaoitem pai
                ON pai.planejamentoaquisicao = pa.planejamentoaquisicao
            GROUP BY pa.planejamentoaquisicao, pa.numero, pa.identificacao, pa._creation
            ORDER BY pa._creation DESC
        """))
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


@app.route("/api/planejamento_aquisicao/salvos/<int:planejamentoaquisicao>/reaproveitar")
def api_planejamento_aquisicao_reaproveitar(planejamentoaquisicao):
    # botao Reaproveitar - pega o produto/quantidade/valor salvos, mas recalcula consumo/estoque
    # na hora (dado velho guardado so confundiria quem ta montando um planejamento novo)
    try:
        _garantir_tabelas_planejamento()
        salvos = run_query("""
            SELECT produto, quantidade, valor_unitario FROM sist_logistica.planejamentoaquisicaoitem
            WHERE planejamentoaquisicao = %s
        """, [planejamentoaquisicao])
        if not salvos:
            return jsonify([])
        ajustes = {int(linha["produto"]): linha for linha in salvos}
        sql, params = _sql_planejamento_aquisicao(request.args, list(ajustes.keys()))
        itens = run_query(sql, params)
        for item in itens:
            ajuste = ajustes.get(int(item["cod_produto"]))
            if ajuste:
                item["quantidade"] = float(ajuste["quantidade"])
                item["valor_unitario"] = float(ajuste["valor_unitario"])
        return jsonify(itens)
    except Exception as erro:
        return jsonify({"erro": str(erro)}), 500


def _gerar_pdf_planejamento_aquisicao(itens, filtros, meses=12):
    # mesma lista da tela (com as quantidades ajustadas) + os 4 cards. sem a descricao longa do
    # produto pra caber as colunas de valor numa pagina paisagem (mesmo corte do pdf de vencidos)
    linhas_tabela = []
    total_quantidade = total_mensal = 0.0
    for item in itens:
        quantidade = float(item.get("quantidade") or 0)
        valor_unitario = float(item.get("valor_unitario") or 0)
        total_quantidade += quantidade
        total_mensal += quantidade * valor_unitario
        # texto do produto vai pra Paragraph do reportlab, que le marcacao - "&"/"<" no nome quebraria
        texto = lambda campo: html.escape(str(item.get(campo) or ""))
        linhas_tabela.append([
            texto("cod_seplag"),
            texto("nome_produto"),
            texto("classe"),
            texto("sub_grupo"),
            texto("apresentacao"),
            _formatar_quantidade_pdf(item.get("consumo_6m")),
            _formatar_quantidade_pdf(item.get("media_mensal")),
            _formatar_quantidade_pdf(item.get("total_estoque")),
            _formatar_quantidade_pdf(quantidade),
            _formatar_moeda_pdf(valor_unitario),
            _formatar_moeda_pdf(quantidade * valor_unitario),
            _formatar_quantidade_pdf(quantidade * meses),
            _formatar_moeda_pdf(quantidade * meses * valor_unitario),
        ])

    rotulos_filtro = [("classe", "Classe"), ("subgrupo", "Subgrupo"), ("armazem", "Armazém")]
    descricao_filtros = [f"{rotulo}: {html.escape(str(filtros[chave]))}" for chave, rotulo in rotulos_filtro if filtros.get(chave)]
    linhas_cabecalho = [
        f"<b>Gerado em:</b> {datetime.datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        f"<b>Filtros aplicados:</b> {' · '.join(descricao_filtros) if descricao_filtros else 'Nenhum (todos os itens dos armazéns do usuário)'}",
        f"<b>Qtde. Sugerida:</b> média mensal de consumo dos últimos 6 meses (ajustável na tela) · Projeção = {meses} × mensal",
    ]
    cards = [
        ("Número de Itens", f"{len(itens):,}".replace(",", ".")),
        ("Quantidade Total", _formatar_quantidade_pdf(total_quantidade)),
        ("Valor Total Mensal", _formatar_moeda_pdf(total_mensal)),
        (f"Valor Total ({meses} meses)", _formatar_moeda_pdf(total_mensal * meses)),
    ]
    return _montar_pdf_relatorio(
        "Planejamento de Aquisição",
        linhas_cabecalho,
        [{
            "cabecalho_tabela": [
                "Cód. Seplag", "Nome do Produto", "Classe", "Sub Grupo", "Apres.", "Consumo 6 Meses",
                "Média Mensal", "Estoque Atual", "Qtde. Sugerida", "Valor Unitário", "Valor Mensal",
                f"Qtde. ({meses} meses)", f"Valor ({meses} meses)",
            ],
            "linhas_tabela": linhas_tabela,
            "largura_colunas": [1.6 * cm, 4.2 * cm, 2.2 * cm, 2.1 * cm, 1.3 * cm, 1.8 * cm, 1.8 * cm, 1.8 * cm,
                                1.8 * cm, 1.9 * cm, 2.3 * cm, 1.9 * cm, 2.5 * cm],
            "linha_total": ["Total Geral", "", "", "", "", "", "", "", _formatar_quantidade_pdf(total_quantidade), "",
                            _formatar_moeda_pdf(total_mensal), _formatar_quantidade_pdf(total_quantidade * meses),
                            _formatar_moeda_pdf(total_mensal * meses)],
        }],
        cards=cards,
    )


@app.route("/api/planejamento_aquisicao/exportar", methods=["POST"])
def api_planejamento_aquisicao_exportar():
    # lista vem da tela (com as quantidades que o usuario ajustou e os itens que inseriu) - o
    # servidor so monta o arquivo
    dados = request.get_json(force=True)
    formato = dados.get("formato")
    itens = dados.get("itens") or []
    try:
        meses = int(dados.get("meses") or 12)
    except (TypeError, ValueError):
        meses = 12
    if meses < 1:
        meses = 12
    cabecalho = [
        "Cód. Seplag", "Nome do Produto", "Descrição", "Classe", "Sub Grupo",
        "Apresentação", "Consumo 6 Meses", "Média Mensal", "Estoque Atual", "Qtde. Sugerida",
        "Valor Unitário", "Valor Mensal", f"Qtde. ({meses} meses)", f"Valor ({meses} meses)",
    ]
    linhas = []
    for item in itens:
        try:
            quantidade = float(item.get("quantidade") or 0)
            valor_unitario = float(item.get("valor_unitario") or 0)
        except (TypeError, ValueError):
            return jsonify({"erro": "Quantidade inválida"}), 400
        # qtde. sugerida eh mensal - projetado = quantidade x meses escolhidos na tela
        linhas.append([
            item.get("cod_seplag") or "",
            item.get("nome_produto") or "", item.get("descricao_produto") or "", item.get("classe") or "",
            item.get("sub_grupo") or "", item.get("apresentacao") or "",
            _formatar_quantidade_pdf(item.get("consumo_6m")), _formatar_quantidade_pdf(item.get("media_mensal")),
            _formatar_quantidade_pdf(item.get("total_estoque")), _formatar_quantidade_pdf(quantidade),
            _formatar_moeda_pdf(valor_unitario), _formatar_moeda_pdf(quantidade * valor_unitario),
            _formatar_quantidade_pdf(quantidade * meses), _formatar_moeda_pdf(quantidade * meses * valor_unitario),
        ])

    if formato == "pdf":
        if not REPORTLAB_DISPONIVEL:
            return jsonify({"erro": "Geração de PDF indisponível: biblioteca reportlab não instalada no servidor."}), 500
        return Response(
            _gerar_pdf_planejamento_aquisicao(itens, dados.get("filtros") or {}, meses),
            mimetype="application/pdf",
            headers={"Content-Disposition": "attachment; filename=planejamento_aquisicao.pdf"},
        )
    if formato == "xlsx":
        if not OPENPYXL_DISPONIVEL:
            return jsonify({"erro": "Geração de planilha indisponível: biblioteca openpyxl não instalada no servidor."}), 500
        return Response(
            _escrever_xlsx(cabecalho, linhas),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": "attachment; filename=planejamento_aquisicao.xlsx"},
        )
    return Response(
        _escrever_csv(cabecalho, linhas).encode("utf-8"),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=planejamento_aquisicao.csv"},
    )


def _migracoes_de_inicio():
    # roda ao importar o modulo (python app.py ou gunicorn) - idempotente, e banco fora do ar so
    # avisa no log em vez de derrubar o servidor
    try:
        if not _erro_conexao_banco() and _schema_sist_logistica_existe():
            _migrar_chave_aquisicoes()
    except Exception as erro:
        print(f"migracao aquisicoes -> estoque_critico nao rodou: {erro}")


# testes automatizados importam o app sem banco (APP_SEM_MIGRACAO_INICIO=1)
if os.environ.get("APP_SEM_MIGRACAO_INICIO") != "1":
    _migracoes_de_inicio()


if __name__ == "__main__":
    # servidor de desenvolvimento. debug (recarrega ao salvar + depurador interativo) so com
    # APP_DEBUG=1 - nunca em producao: o depurador do werkzeug executa codigo pelo navegador.
    # producao usa gunicorn (ver Dockerfile)
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("APP_PORT", "5000")),
        debug=os.environ.get("APP_DEBUG") == "1",
        # recarrega ao salvar arquivo, sem ligar o depurador (docker-compose de desenvolvimento)
        use_reloader=os.environ.get("APP_RELOAD") == "1" or os.environ.get("APP_DEBUG") == "1",
    )
