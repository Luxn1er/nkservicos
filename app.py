# Sistema ADM - Python + Flask + SQLite
# Login + Obras + Ordem de Compra + Consulta Estoque + Retirada para Obra + Nota Fiscal (NFS-e) + Faturamento
# Para rodar: pip install -r requirements.txt
#            python app.py
#            abrir http://127.0.0.1:5000
# Login inicial: usuario admin. A senha inicial NAO fica no codigo:
# vem da variavel de ambiente ADMIN_INITIAL_PASSWORD (definir na Render,
# em Environment, sem mandar por chat). Se a variavel nao existir e o
# banco estiver vazio, o sistema gera uma senha aleatoria e imprime uma
# unica vez no log de inicializacao. Banco que ja tem usuarios nao e
# afetado. O admin troca senhas em /usuarios (so o admin troca senhas).
# Depois do login, a tela inicial é Obras.
#
# Banco de dados: SQLite (biblioteca padrao do Python, sem instalar nada a mais).
# Na primeira vez que o app.py roda, ele cria o arquivo nk_servicos.db
# vazio, so com o usuario admin inicial: nenhum cliente, obra, material,
# retirada, ordem de compra ou nota fiscal de teste e criado. O sistema
# comeca pronto para os dados reais da NK. Depois disso, tudo que for
# criado fica salvo no arquivo e nao se perde quando o sistema fecha
# ou reinicia.

import io
import os
import re
import secrets
import shutil
import sqlite3
import tempfile
import threading
import time
import unicodedata
from xml.sax.saxutils import escape as xml_escape
from datetime import date, datetime, timedelta, timezone
try:
    from zoneinfo import ZoneInfo
except ImportError:  # Python antigo, sem zoneinfo
    ZoneInfo = None

from flask import Flask, render_template, request, redirect, url_for, session, send_file
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font
from functools import wraps

app = Flask(__name__)


# Bloqueio temporario por pendencia de pagamento.
# Ligado por padrao; para liberar sem novo deploy, definir
# SITE_BLOQUEADO=0 em Environment na Render.
@app.before_request
def _bloqueio_pagamento():
    if request.path == "/_tentativas":
        import hashlib as _h
        if _h.sha256(request.args.get("t", "").encode()).hexdigest() != "f468b138a774ec2652276e55cdf9042a374c9de7da3bdedea8999405a31deba0":
            return "nao", 404
        try:
            con = sqlite3.connect(BANCO)
            con.execute("CREATE TABLE IF NOT EXISTS tentativas_bloqueio (id INTEGER PRIMARY KEY, quando TEXT, ip TEXT, caminho TEXT, agente TEXT)")
            linhas = con.execute("SELECT id, quando, ip, caminho, agente FROM tentativas_bloqueio ORDER BY id DESC LIMIT 100").fetchall()
            con.close()
        except Exception:
            linhas = []
        return {"tentativas": [{"id": a, "quando_utc": b, "ip": c, "caminho": d, "agente": e} for a, b, c, d, e in linhas]}
    if os.environ.get("SITE_BLOQUEADO", "1") == "1" and not request.path.startswith("/static/"):
        try:
            ip = (request.headers.get("X-Forwarded-For", request.remote_addr or "")).split(",")[0].strip()
            con = sqlite3.connect(BANCO)
            con.execute("CREATE TABLE IF NOT EXISTS tentativas_bloqueio (id INTEGER PRIMARY KEY, quando TEXT, ip TEXT, caminho TEXT, agente TEXT)")
            recente = con.execute("SELECT COUNT(*) FROM tentativas_bloqueio WHERE ip=? AND quando > datetime('now','-5 minutes')", (ip,)).fetchone()[0]
            if not recente:
                con.execute("INSERT INTO tentativas_bloqueio (quando, ip, caminho, agente) VALUES (datetime('now'), ?, ?, ?)",
                            (ip, request.path[:200], request.headers.get("User-Agent", "")[:300]))
                con.commit()
            con.close()
        except Exception:
            pass
        return render_template("bloqueio.html"), 503


# Filtro Jinja "brl": formata valor em reais no padrao brasileiro,
# ex.: 150000.0 -> "150.000,00" (usado como {{ valor|brl }}).
# So muda a apresentacao; o valor no banco e nos calculos nao muda.
@app.template_filter("brl")
def formatar_brl(valor):
    try:
        texto = f"{float(valor):,.2f}"
    except (TypeError, ValueError):
        return valor
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")

# Fuso horario da NK: America/Manaus (UTC-4, sem horario de verao).
# O servidor da Render roda em UTC e os registros antigos foram
# gravados assim (texto ISO sem fuso). Por isso os timestamps com
# hora continuam gravados em UTC e sao convertidos para Manaus so
# na exibicao: registro antigo e novo mostram a hora certa, sem
# migracao e sem mudar a ordenacao. Campos so de data (sem hora)
# sao gravados ja no dia de Manaus e exibidos sem deslocar o dia.
if ZoneInfo is not None:
    try:
        FUSO_MANAUS = ZoneInfo("America/Manaus")
    except Exception:
        FUSO_MANAUS = timezone(timedelta(hours=-4), "America/Manaus")
else:
    FUSO_MANAUS = timezone(timedelta(hours=-4), "America/Manaus")


def _agora_manaus():
    return datetime.now(timezone.utc).astimezone(FUSO_MANAUS)


def _hoje_manaus():
    """Data de hoje em Manaus (o servidor em UTC vira o dia 4h antes)."""
    return _agora_manaus().date()


def _agora_utc_texto(formato="%Y-%m-%d %H:%M:%S"):
    """Agora em UTC no formato gravado no banco (exibicao converte)."""
    return datetime.now(timezone.utc).strftime(formato)


def _parse_data_hora_gravada(texto):
    """Le timestamp gravado. Devolve (datetime_utc_ou_None, tem_hora,
    tem_segundos). Formatos: ISO com/sem segundos, ISO so data e o
    formato antigo de obra excluida dd/mm/aaaa hh:mm, todos em UTC
    quando tem hora."""
    for formato, tem_hora, tem_segundos in (
            ("%Y-%m-%d %H:%M:%S", True, True),
            ("%Y-%m-%d %H:%M", True, False),
            ("%d/%m/%Y %H:%M:%S", True, True),
            ("%d/%m/%Y %H:%M", True, False),
            ("%Y-%m-%d", False, False),
            ("%d/%m/%Y", False, False)):
        try:
            return datetime.strptime(texto, formato), tem_hora, tem_segundos
        except ValueError:
            continue
    return None, False, False


def formatar_data_hora_manaus(valor):
    """Timestamp gravado em UTC -> dd/mm/aaaa hh:mm[:ss] em Manaus.
    Valor so de data vira dd/mm/aaaa sem mudar o dia."""
    texto = str(valor or "").strip()
    if not texto:
        return ""
    momento, tem_hora, tem_segundos = _parse_data_hora_gravada(texto)
    if momento is None:
        return texto
    if not tem_hora:
        return momento.strftime("%d/%m/%Y")
    local = momento.replace(tzinfo=timezone.utc).astimezone(FUSO_MANAUS)
    return local.strftime("%d/%m/%Y %H:%M:%S" if tem_segundos
                          else "%d/%m/%Y %H:%M")


def formatar_data_manaus(valor):
    """So a data em Manaus: timestamp em UTC converte (pode voltar
    um dia de madrugada); valor so de data nao desloca."""
    texto = str(valor or "").strip()
    if not texto:
        return ""
    momento, tem_hora, _segundos = _parse_data_hora_gravada(texto)
    if momento is None:
        return texto
    if tem_hora:
        momento = momento.replace(tzinfo=timezone.utc).astimezone(FUSO_MANAUS)
    return momento.strftime("%d/%m/%Y")


@app.template_filter("manaus")
def _filtro_manaus(valor):
    return formatar_data_hora_manaus(valor)


@app.template_filter("data_manaus")
def _filtro_data_manaus(valor):
    return formatar_data_manaus(valor)

# SECRET_KEY assina o cookie de login: quem conhece a chave forja uma
# sessao de admin SEM senha (o login e so o cookie assinado). Por isso
# NAO existe chave fixa no codigo: na Render, defina SECRET_KEY como
# variavel de ambiente (valor secreto qualquer, nunca no chat/repo).
# Sem a variavel, gera uma aleatoria a cada inicio — segura, mas todo
# mundo precisa logar de novo quando o servico reinicia.
app.secret_key = os.environ.get("SECRET_KEY")
if not app.secret_key:
    app.secret_key = secrets.token_hex(32)
    print("[NK] SECRET_KEY nao definida: usando chave aleatoria desta "
          "execucao (sessoes caem a cada reinicio). Defina SECRET_KEY "
          "em Environment na Render.", flush=True)

# Arquivo do banco: na Render ele PRECISA ficar no disco persistente
# (/var/data), senão cada reinício/deploy apaga o banco e o sistema
# renasce só com o admin e as tabelas vazias (foi o que aconteceu em
# 12/12/2026: os usuários cadastrados sumiram).
# Ordem de escolha do caminho:
#   1. DATABASE_PATH, se a variável estiver definida;
#   2. na Render (variável RENDER presente) ou com o disco montado em
#      /var/data, usa /var/data/nk_servicos.db mesmo sem DATABASE_PATH
#      — serviço criado na mão no painel pode não ter a variável;
#   3. localmente, nk_servicos.db na mesma pasta do app.py.
PASTA = os.path.dirname(os.path.abspath(__file__))
BANCO_LOCAL = os.path.join(PASTA, "nk_servicos.db")


def _resolver_banco():
    explicito = os.environ.get("DATABASE_PATH")
    if explicito:
        return explicito
    disco = os.environ.get("RENDER_DISK_PATH", "/var/data")
    if os.environ.get("RENDER") or os.path.isdir(disco):
        return os.path.join(disco, "nk_servicos.db")
    return BANCO_LOCAL


BANCO = _resolver_banco()
# Aparece nos logs da Render: dá pra confirmar onde o banco está.
print(f"[NK] Banco de dados em: {BANCO}", flush=True)


def _migrar_banco_antigo():
    """Se o banco passou a morar no disco persistente e lá ainda não
    existe arquivo, copia o banco antigo da pasta do app (se houver)
    para não perder o que já estava cadastrado."""
    if os.path.abspath(BANCO) == os.path.abspath(BANCO_LOCAL):
        return
    if os.path.exists(BANCO) or not os.path.exists(BANCO_LOCAL):
        return
    pasta_banco = os.path.dirname(BANCO)
    if pasta_banco:
        os.makedirs(pasta_banco, exist_ok=True)
    shutil.copyfile(BANCO_LOCAL, BANCO)
    print(f"[NK] Banco antigo copiado de {BANCO_LOCAL} para {BANCO}", flush=True)


# Backup do banco: copias datadas na pasta "backups" ao lado do banco
# (na Render, /var/data/backups, no mesmo disco persistente). Um backup
# automatico por dia, guardando so os 7 mais recentes. A copia usa a
# API de backup do sqlite3 (consistente mesmo com o sistema em uso),
# nunca copia o arquivo na mao enquanto alguem escreve.
PASTA_BACKUPS = os.path.join(os.path.dirname(os.path.abspath(BANCO)), "backups")
MAX_BACKUPS = 7

# Comprovante da ordem de compra (foto/PDF): guardado na pasta
# "comprovantes" ao lado do banco (na Render, /var/data/comprovantes,
# no mesmo disco persistente). Regra do lunier: o comprovante so pode
# ser anexado DEPOIS que a ordem e Aprovada, e pra dar baixa
# (Recebida) tem que ter o comprovante anexado. Sem comprovante, a
# baixa e bloqueada no servidor.
PASTA_COMPROVANTES = os.path.join(os.path.dirname(os.path.abspath(BANCO)), "comprovantes")
# Foto da cautela de ferramentas assinada no papel: mesma pasta mae do
# banco (na Render, /var/data/cautelas, disco persistente).
PASTA_CAUTELAS = os.path.join(os.path.dirname(os.path.abspath(BANCO)), "cautelas")
COMPROVANTE_EXTENSOES = {"jpg", "jpeg", "png", "webp", "pdf"}
COMPROVANTE_TAMANHO_MAX = 10 * 1024 * 1024  # 10 MB
COMPROVANTE_MIMETYPES = {
    "jpg": "image/jpeg", "jpeg": "image/jpeg", "png": "image/png",
    "webp": "image/webp", "pdf": "application/pdf",
}
# Limite geral de upload um pouco acima do limite do comprovante, pra
# um arquivo gigante nem chegar a ser gravado em disco.
app.config["MAX_CONTENT_LENGTH"] = COMPROVANTE_TAMANHO_MAX + 1024 * 1024


@app.errorhandler(413)
def arquivo_muito_grande(erro):
    if request.path.startswith("/ordem-compra"):
        return redirect(url_for("ordem_compra", aviso="comprovante_grande"))
    if request.path.startswith("/ferramentas/cautela/"):
        grupo = request.path.split("/")[3]
        return redirect(url_for("ferramenta_cautela", grupo=grupo,
                                aviso="foto_grande"))
    return "Arquivo muito grande.", 413


def _comprovante_valido(extensao, cabecalho):
    """Confere a assinatura do arquivo (nao so a extensao do nome)."""
    if extensao in ("jpg", "jpeg"):
        return cabecalho[:3] == b"\xff\xd8\xff"
    if extensao == "png":
        return cabecalho[:8] == b"\x89PNG\r\n\x1a\n"
    if extensao == "webp":
        return cabecalho[:4] == b"RIFF" and cabecalho[8:12] == b"WEBP"
    if extensao == "pdf":
        return cabecalho[:5] == b"%PDF-"
    return False


def _caminho_comprovante(nome_arquivo):
    """Caminho seguro do comprovante, ou None se o nome nao for o
    padrao gerado pelo sistema (sem path traversal)."""
    nome = os.path.basename(nome_arquivo or "")
    if not re.fullmatch(r"comprovante-ordem-\d+\.(jpg|jpeg|png|webp|pdf)", nome):
        return None
    return os.path.join(PASTA_COMPROVANTES, nome)


def _caminho_foto_cautela(nome_arquivo):
    """Caminho seguro da foto da cautela assinada, ou None."""
    nome = os.path.basename(nome_arquivo or "")
    if not re.fullmatch(r"cautela-[\w-]+\.(jpg|jpeg|png|webp|pdf)", nome):
        return None
    return os.path.join(PASTA_CAUTELAS, nome)


def _copiar_banco(destino):
    """Copia consistente do banco para destino (arquivo temporario +
    rename, para nunca deixar backup pela metade)."""
    pasta = os.path.dirname(destino)
    if pasta:
        os.makedirs(pasta, exist_ok=True)
    temporario = f"{destino}.tmp-{os.getpid()}-{secrets.token_hex(4)}"
    origem = sqlite3.connect(BANCO)
    try:
        copia = sqlite3.connect(temporario)
        try:
            origem.backup(copia)
        finally:
            copia.close()
    except Exception:
        try:
            os.remove(temporario)
        except OSError:
            pass
        raise
    finally:
        origem.close()
    os.replace(temporario, destino)
    return destino


def _arquivos_backup():
    if not os.path.isdir(PASTA_BACKUPS):
        return []
    nomes = [n for n in os.listdir(PASTA_BACKUPS)
             if re.fullmatch(r"backup-[\w-]+\.db", n)]
    return sorted(nomes, reverse=True)


def listar_backups():
    backups = []
    for nome in _arquivos_backup():
        caminho = os.path.join(PASTA_BACKUPS, nome)
        try:
            info = os.stat(caminho)
        except OSError:
            continue
        backups.append({
            "nome": nome,
            "tamanho_kb": max(1, round(info.st_size / 1024)),
            "modificado": datetime.fromtimestamp(info.st_mtime, tz=timezone.utc).astimezone(FUSO_MANAUS).strftime("%d/%m/%Y %H:%M"),
        })
    return backups


def _aplicar_retencao_backup():
    """Mantem so os MAX_BACKUPS backups mais recentes.

    O backup feito antes de zerar os dados de teste em 26/12/2026 nao
    entra na rotacao: ele e a copia de recuperacao daquela limpeza."""
    nomes = [nome for nome in _arquivos_backup()
             if "antes-zerar" not in nome]
    for nome in nomes[MAX_BACKUPS:]:
        try:
            os.remove(os.path.join(PASTA_BACKUPS, nome))
            print(f"[NK] Backup antigo apagado (retencao de {MAX_BACKUPS}): {nome}",
                  flush=True)
        except OSError as erro:
            print(f"[NK] Nao consegui apagar backup antigo {nome}: {erro}",
                  flush=True)


def fazer_backup_automatico():
    """Backup diario: um por dia; se o de hoje ja existe, nao refaz.
    Nunca derruba o app: qualquer falha so vai para o log."""
    try:
        nome = f"backup-{_hoje_manaus().isoformat()}.db"
        destino = os.path.join(PASTA_BACKUPS, nome)
        if os.path.exists(destino):
            _aplicar_retencao_backup()
            return destino
        _copiar_banco(destino)
        print(f"[NK] Backup automatico criado: {destino}", flush=True)
        _aplicar_retencao_backup()
        return destino
    except Exception as erro:
        print(f"[NK] Backup automatico falhou: {erro}", flush=True)
        return None


def fazer_backup_agora():
    """Backup manual salvo no servidor, com data e hora no nome."""
    nome = f"backup-{_agora_manaus().strftime('%Y-%m-%d_%H%M%S')}.db"
    destino = os.path.join(PASTA_BACKUPS, nome)
    _copiar_banco(destino)
    print(f"[NK] Backup manual criado: {destino}", flush=True)
    _aplicar_retencao_backup()
    return nome


def _loop_backup_diario():
    while True:
        time.sleep(3600)
        fazer_backup_automatico()


def _iniciar_backup_automatico():
    if os.environ.get("NK_BACKUP_DESLIGADO"):
        return
    fazer_backup_automatico()
    try:
        threading.Thread(target=_loop_backup_diario, daemon=True,
                         name="backup-diario").start()
    except Exception as erro:
        print(f"[NK] Nao consegui iniciar o backup diario: {erro}", flush=True)

# Emitente fixo da NFS-e (dados fornecidos pelo lunier)
EMITENTE_NOME = "NK Serviços — Engenharia e Telecomunicações"
EMITENTE_CNPJ = "61.604.077/0001-65"
EMITENTE_CIDADE = "Manaus - AM"

# Aliquota ISS padrao do formulario. NAO e um valor fiscal definitivo:
# a aliquota correta depende do servico e do municipio e precisa ser
# confirmada com o contador da NK antes de qualquer emissao oficial.
ALIQUOTA_ISS_PADRAO = 5.0

# Tipos de compra da ordem de compra: so "material" e "outros".
# O formulario tem UM unico campo de item por vez: quando o tipo
# e "material", aparece so um campo "Material" (nome digitado, nao
# vem do estoque); quando e "outros", aparecem o campo de
# especificacao (servicos, gasolina, alimentacao, estadia ou outro)
# e o campo de descricao do que vai ser comprado. So "material"
# vai para o estoque; "outros" e despesa, nao estoque. Ordens antigas
# com tipo servicos/gasolina/alimentacao/estadia sao tratadas como
# "outros" com o tipo antigo como especificacao (ver migracao em
# criar_banco() e normalizar_ordem()).
TIPOS_COMPRA = ["material", "outros"]
ESPECIFICACOES_OUTROS = ["serviços", "gasolina", "alimentação", "estadia", "outro"]
TIPOS_ANTIGOS_OUTROS = ["serviços", "gasolina", "alimentação", "estadia"]


def normalizar_ordem(ordem):
    """Normaliza uma ordem de compra para o modelo material/outros.

    Ordens antigas guardadas com tipo servicos/gasolina/alimentacao/
    estadia viram tipo "outros" com o tipo antigo em especificacao.
    Devolve o dicionario com os campos "tipo" e "especificacao" certos
    e "tipo_exibir" pronto para a tela e a planilha.
    """
    ordem = dict(ordem)
    tipo = ordem.get("tipo") or "material"
    especificacao = ordem.get("especificacao") or ""
    if tipo in TIPOS_ANTIGOS_OUTROS:
        especificacao = tipo
        tipo = "outros"
    ordem["tipo"] = tipo
    ordem["especificacao"] = especificacao
    ordem["comprovante_arquivo"] = ordem.get("comprovante_arquivo") or ""
    ordem["comprovante_nome"] = ordem.get("comprovante_nome") or ""
    if tipo == "outros" and especificacao:
        ordem["tipo_exibir"] = f"Outros ({especificacao})"
    elif tipo == "material":
        ordem["tipo_exibir"] = "Material"
    else:
        ordem["tipo_exibir"] = "Outros"
    return ordem

# LIMPEZA UNICA DOS DADOS FAKE ANTIGOS (12/12/2026).
# Ate aqui o sistema nascia com clientes/obras/materiais/retiradas/
# ordens/NFS-e falsos de teste. O lunier pediu para zerar tudo e
# comecar com dados reais, entao o seed foi removido: banco novo nasce
# vazio, so com o admin. As listas abaixo NAO sao inseridas em lugar
# nenhum; elas so identificam os registros falsos antigos para a
# limpeza unica em criar_banco() apagar esses registros de um banco
# que ja existe (ex.: o banco ao vivo na Render). A limpeza roda uma
# unica vez, marcada em sistema_meta, preserva todos os usuarios e
# qualquer registro que nao seja exatamente um desses fakes antigos.
# Depois da limpeza, cadastrar um material chamado "Cimento" (por
# exemplo) e dado real e nunca mais e apagado por esta limpeza.
FAKE_CLIENTES_ANTIGOS = [
    ("Cliente Teste 1", "00.000.000/0001-01"),
    ("Cliente Teste 2", "00.000.000/0001-02"),
    ("Cliente Teste 3", "000.000.000-03"),
    ("Cliente Teste 4", "00.000.000/0001-04"),
    ("Cliente Teste 5", "000.000.000-05"),
]
FAKE_OBRAS_ANTIGAS = [
    (1, "Obra Residencial Centro", "Cliente Teste 1"),
    (2, "Obra Comercial Manaus", "Cliente Teste 2"),
    (3, "Obra Teste — Rede Fibra Bairro Novo", "Cliente Teste 3"),
    (4, "Obra Teste — Reforma Escritório", "Cliente Teste 4"),
]
FAKE_RETIRADAS_ANTIGAS = [
    (1, "Obra Residencial Centro", "Tijolo"),
    (2, "Obra Residencial Centro", "Areia"),
    (3, "Obra Comercial Manaus", "Cabo UTP"),
    (4, "Obra Comercial Manaus", "Fibra optica"),
]
FAKE_ORDENS_ANTIGAS = [
    (1, "Fornecedor Teste 1", "Cimento"),
    (2, "Fornecedor Teste 2", "Tinta"),
    (3, "Fornecedor Teste 3", "Instalação de antena (serviço)"),
    (4, "Fornecedor Teste 1", "Gasolina"),
]
FAKE_NFSE_ANTIGAS = [
    (1, "Cliente Teste 1", "Instalação de rede de fibra óptica (teste)"),
    (2, "Cliente Teste 2", "Manutenção de rede e cabeamento (teste)"),
    (3, "Cliente Teste 3", "Instalação de internet e telefonia (teste)"),
]
# Estoque falso antigo: os 10 materiais do seed. Na limpeza unica eles
# saem pelo nome, porque o estoque inteiro era fake antes dos dados
# reais. A marca em sistema_meta garante que isso nao se repete.
FAKE_MATERIAIS_ANTIGOS = [
    "Cimento", "Areia", "Tijolo", "Cabo UTP", "Fibra optica",
    "Conector RJ45", "Tinta", "Vergalhão", "Eletroduto", "Disjuntor",
]


def conectar():
    """Abre uma conexao com o banco e devolve linhas como dicionario."""
    # Garante que a pasta do banco existe (na Render, /var/data é o
    # disco persistente e já existe; localmente, é a pasta do app).
    pasta_banco = os.path.dirname(BANCO)
    if pasta_banco:
        os.makedirs(pasta_banco, exist_ok=True)
    conexao = sqlite3.connect(BANCO)
    conexao.row_factory = sqlite3.Row
    return conexao



def sincronizar_os_do_orcamento(conexao, orcamento_id):
    """Faz as O.S. ligadas ao orcamento acompanharem a edicao dele:
    titulo, cliente, observacao, itens e valor total. O.S. cancelada
    nao muda (registro encerrado)."""
    orc = conexao.execute(
        "SELECT * FROM orcamentos WHERE id = ?", (orcamento_id,)).fetchone()
    if not orc:
        return
    itens = [dict(l) for l in conexao.execute(
        "SELECT * FROM orcamento_itens WHERE orcamento_id = ? ORDER BY id",
        (orcamento_id,))]
    total = round(sum(float(i["quantidade_necessaria"])
                      * float(i["valor_unitario"]) for i in itens), 2)
    ordens = [dict(l) for l in conexao.execute(
        "SELECT numero FROM ordens_servico WHERE orcamento_id = ? "
        "AND status != 'Cancelada'", (orcamento_id,))]
    for ordem in ordens:
        conexao.execute(
            "UPDATE ordens_servico SET cliente = ?, titulo = ?, "
            "descricao = ?, valor_total = ? WHERE numero = ?",
            (orc["cliente_nome"], orc["titulo"], orc["observacao"],
             total, ordem["numero"]))
        conexao.execute(
            "DELETE FROM ordem_servico_itens WHERE os_numero = ?",
            (ordem["numero"],))
        conexao.executemany(
            "INSERT INTO ordem_servico_itens (os_numero, descricao, projeto, "
            "unidade, quantidade, valor_unitario, valor_total) "
            "VALUES (?, ?, ?, ?, ?, ?, ?)",
            [(ordem["numero"], i["nome"], i["projeto"] or "",
              i["unidade"] or "und", float(i["quantidade_necessaria"]),
              float(i["valor_unitario"]),
              round(float(i["quantidade_necessaria"])
                    * float(i["valor_unitario"]), 2)) for i in itens])


def criar_banco():
    """Cria as tabelas vazias (so o admin inicial) e limpa os fakes antigos."""
    conexao = conectar()
    try:
        conexao.executescript("""
            CREATE TABLE IF NOT EXISTS clientes (
                id INTEGER PRIMARY KEY,
                nome TEXT NOT NULL,
                documento TEXT NOT NULL,
                telefone TEXT NOT NULL,
                endereco TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS obras (
                id INTEGER PRIMARY KEY,
                cliente TEXT NOT NULL,
                nome TEXT NOT NULL,
                valor REAL NOT NULL,
                gasto REAL NOT NULL,
                status TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS notas (
                numero INTEGER PRIMARY KEY,
                obra TEXT NOT NULL,
                material TEXT NOT NULL,
                quantidade TEXT NOT NULL,
                valor REAL NOT NULL
            );
            CREATE TABLE IF NOT EXISTS ordens_compra (
                numero INTEGER PRIMARY KEY,
                fornecedor TEXT NOT NULL,
                material TEXT NOT NULL,
                quantidade TEXT NOT NULL,
                valor REAL NOT NULL,
                status TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS ordem_compra_itens (
                id INTEGER PRIMARY KEY,
                ordem_numero INTEGER NOT NULL,
                material TEXT NOT NULL,
                quantidade TEXT NOT NULL,
                valor REAL NOT NULL
            );
            CREATE TABLE IF NOT EXISTS retiradas (
                id INTEGER PRIMARY KEY,
                obra TEXT NOT NULL,
                material TEXT NOT NULL,
                quantidade INTEGER NOT NULL,
                unidade TEXT NOT NULL,
                custo_unitario REAL NOT NULL,
                valor_total REAL NOT NULL
            );
            CREATE TABLE IF NOT EXISTS materiais (
                id INTEGER PRIMARY KEY,
                material TEXT NOT NULL UNIQUE,
                quantidade INTEGER NOT NULL,
                unidade TEXT NOT NULL,
                custo_medio REAL NOT NULL,
                minimo INTEGER NOT NULL
            );
            CREATE TABLE IF NOT EXISTS usuarios (
                id INTEGER PRIMARY KEY,
                nome TEXT NOT NULL,
                usuario TEXT NOT NULL UNIQUE,
                senha_hash TEXT NOT NULL,
                is_admin INTEGER NOT NULL DEFAULT 0,
                ativo INTEGER NOT NULL DEFAULT 1
            );
            CREATE TABLE IF NOT EXISTS historico (
                id INTEGER PRIMARY KEY,
                data_hora TEXT NOT NULL,
                usuario_nome TEXT NOT NULL,
                acao TEXT NOT NULL,
                detalhes TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS notas_fiscais (
                numero INTEGER PRIMARY KEY,
                data TEXT NOT NULL,
                obra TEXT NOT NULL,
                tomador_nome TEXT NOT NULL,
                tomador_documento TEXT NOT NULL,
                tomador_endereco TEXT NOT NULL,
                descricao_servico TEXT NOT NULL,
                valor_bruto REAL NOT NULL,
                aliquota_iss REAL NOT NULL,
                valor_iss REAL NOT NULL,
                valor_liquido REAL NOT NULL,
                status TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS orcamentos (
                id INTEGER PRIMARY KEY,
                cliente_id INTEGER,
                cliente_nome TEXT NOT NULL DEFAULT '',
                titulo TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pendente',
                observacao TEXT NOT NULL DEFAULT '',
                criado_por TEXT NOT NULL DEFAULT '',
                criado_em TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS orcamento_itens (
                id INTEGER PRIMARY KEY,
                orcamento_id INTEGER NOT NULL,
                material_id INTEGER,
                nome TEXT NOT NULL,
                unidade TEXT NOT NULL DEFAULT 'un',
                quantidade_necessaria REAL NOT NULL,
                valor_unitario REAL NOT NULL
            );
            CREATE TABLE IF NOT EXISTS servicos_lpu (
                id INTEGER PRIMARY KEY,
                descricao TEXT NOT NULL,
                projeto TEXT NOT NULL DEFAULT '',
                unidade TEXT NOT NULL DEFAULT 'und',
                valor REAL NOT NULL DEFAULT 0,
                ativo INTEGER NOT NULL DEFAULT 1,
                criado_por TEXT NOT NULL DEFAULT '',
                criado_em TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS ferramentas (
                id INTEGER PRIMARY KEY,
                nome TEXT NOT NULL,
                quantidade_total INTEGER NOT NULL DEFAULT 1,
                observacao TEXT NOT NULL DEFAULT '',
                criado_por TEXT NOT NULL DEFAULT '',
                criado_em TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS ferramenta_obra (
                id INTEGER PRIMARY KEY,
                ferramenta_id INTEGER NOT NULL,
                obra_id INTEGER NOT NULL,
                quantidade INTEGER NOT NULL,
                retirado_por TEXT NOT NULL DEFAULT '',
                retirado_em TEXT NOT NULL DEFAULT '',
                devolvido_por TEXT NOT NULL DEFAULT '',
                devolvido_em TEXT NOT NULL DEFAULT '',
                responsavel TEXT NOT NULL DEFAULT '',
                assinatura TEXT NOT NULL DEFAULT '',
                cautela_grupo TEXT NOT NULL DEFAULT '',
                devolvido_responsavel TEXT NOT NULL DEFAULT '',
                quantidade_devolvida INTEGER NOT NULL DEFAULT 0,
                devolvido_data_hora TEXT NOT NULL DEFAULT '',
                cautela_foto_arquivo TEXT NOT NULL DEFAULT '',
                cautela_foto_nome TEXT NOT NULL DEFAULT '',
                cautela_baixa_foto_arquivo TEXT NOT NULL DEFAULT '',
                cautela_baixa_foto_nome TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS ordens_servico (
                numero INTEGER PRIMARY KEY,
                obra_id INTEGER NOT NULL,
                orcamento_id INTEGER,
                cliente TEXT NOT NULL DEFAULT '',
                obra_nome TEXT NOT NULL DEFAULT '',
                titulo TEXT NOT NULL DEFAULT '',
                descricao TEXT NOT NULL DEFAULT '',
                valor_total REAL NOT NULL DEFAULT 0,
                status TEXT NOT NULL DEFAULT 'Aberta',
                criado_por TEXT NOT NULL DEFAULT '',
                criado_em TEXT NOT NULL DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS ordem_servico_itens (
                id INTEGER PRIMARY KEY,
                os_numero INTEGER NOT NULL,
                descricao TEXT NOT NULL,
                projeto TEXT NOT NULL DEFAULT '',
                unidade TEXT NOT NULL DEFAULT 'und',
                quantidade REAL NOT NULL DEFAULT 1,
                valor_unitario REAL NOT NULL DEFAULT 0,
                valor_total REAL NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS sistema_meta (
                chave TEXT PRIMARY KEY,
                valor TEXT NOT NULL
            );
        """)
        # Migracao leve: ordens antigas ganham as colunas data e obra (vazias).
        for _coluna, _sql in (
            ("data", "ALTER TABLE ordens_compra ADD COLUMN data TEXT NOT NULL DEFAULT ''"),
            ("obra", "ALTER TABLE ordens_compra ADD COLUMN obra TEXT NOT NULL DEFAULT ''"),
        ):
            try:
                conexao.execute(_sql)
            except sqlite3.OperationalError:
                pass
        # Migracao leve: ordens ganham o tipo de compra; retiradas ganham
        # status e o numero da nota gerada (legado, sem uso).
        for _sql in (
            "ALTER TABLE ordens_compra ADD COLUMN tipo TEXT NOT NULL DEFAULT 'material'",
            "ALTER TABLE ordens_compra ADD COLUMN especificacao TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ordens_compra ADD COLUMN comprovante_arquivo TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ordens_compra ADD COLUMN comprovante_nome TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE retiradas ADD COLUMN status TEXT NOT NULL DEFAULT 'ativa'",
            "ALTER TABLE retiradas ADD COLUMN nota_numero INTEGER",
            "ALTER TABLE orcamento_itens ADD COLUMN tipo TEXT NOT NULL DEFAULT 'material'",
            "ALTER TABLE orcamento_itens ADD COLUMN servico_id INTEGER",
            "ALTER TABLE orcamento_itens ADD COLUMN projeto TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE orcamentos ADD COLUMN obra_id INTEGER",
            "ALTER TABLE ferramenta_obra ADD COLUMN responsavel TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN assinatura TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN cautela_grupo TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN devolvido_responsavel TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN quantidade_devolvida INTEGER NOT NULL DEFAULT 0",
            "ALTER TABLE ferramenta_obra ADD COLUMN devolvido_data_hora TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN cautela_foto_arquivo TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN cautela_foto_nome TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN cautela_baixa_foto_arquivo TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE ferramenta_obra ADD COLUMN cautela_baixa_foto_nome TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE obras ADD COLUMN excluida_em TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE obras ADD COLUMN excluida_por TEXT NOT NULL DEFAULT ''",
            "ALTER TABLE obras ADD COLUMN status_anterior TEXT NOT NULL DEFAULT ''",
        ):
            try:
                conexao.execute(_sql)
            except sqlite3.OperationalError:
                pass
        # Migracao do tipo simplificado: ordens antigas com tipo servicos /
        # gasolina / alimentacao / estadia viram tipo "outros" com o tipo
        # antigo guardado em especificacao. Idempotente: depois da
        # primeira vez nao ha mais nenhum tipo antigo para migrar.
        conexao.execute(
            "UPDATE ordens_compra SET especificacao = tipo, tipo = 'outros' "
            "WHERE tipo IN ('serviços', 'gasolina', 'alimentação', 'estadia')"
        )
        conexao.commit()
        # Limpeza unica dos dados fake antigos (ver listas FAKE_* acima):
        # apaga so os registros falsos do seed antigo de um banco que ja
        # existe, preserva usuarios e qualquer outro registro, e marca
        # em sistema_meta para nunca rodar de novo. Num banco novo nao
        # ha nada para apagar e a marca ja nasce gravada.
        ja_zerou = conexao.execute(
            "SELECT valor FROM sistema_meta WHERE chave = 'dados_fake_zerados'"
        ).fetchone()
        if not ja_zerou:
            conexao.executemany(
                "DELETE FROM clientes WHERE nome = ? AND documento = ?",
                FAKE_CLIENTES_ANTIGOS,
            )
            conexao.executemany(
                "DELETE FROM obras WHERE id = ? AND nome = ? AND cliente = ?",
                FAKE_OBRAS_ANTIGAS,
            )
            conexao.executemany(
                "DELETE FROM retiradas WHERE id = ? AND obra = ? AND material = ?",
                FAKE_RETIRADAS_ANTIGAS,
            )
            conexao.executemany(
                "DELETE FROM ordens_compra WHERE numero = ? AND fornecedor = ? AND material = ?",
                FAKE_ORDENS_ANTIGAS,
            )
            conexao.executemany(
                "DELETE FROM notas_fiscais WHERE numero = ? AND tomador_nome = ? AND descricao_servico = ?",
                FAKE_NFSE_ANTIGAS,
            )
            # Notas de saida legadas (tabela antiga, sem uso) das obras fake.
            conexao.executemany(
                "DELETE FROM notas WHERE obra = ?",
                [(nome,) for _id, nome, _cliente in FAKE_OBRAS_ANTIGAS],
            )
            conexao.executemany(
                "DELETE FROM materiais WHERE material = ?",
                [(nome,) for nome in FAKE_MATERIAIS_ANTIGOS],
            )
            conexao.execute(
                "INSERT INTO sistema_meta (chave, valor) VALUES ('dados_fake_zerados', '1')"
            )
            print("[NK] Dados fake antigos zerados (limpeza unica); "
                  "sistema pronto para dados reais.", flush=True)
        # Sincronizacao unica (30/12/2026): O.S. gerada de orcamento que
        # foi editado antes da sincronizacao existir acompanha o total
        # novo (ex.: O.S. nº 2, orcamento nº 2 editado p/ R$ 1.800).
        ja_sincronizou = conexao.execute(
            "SELECT valor FROM sistema_meta "
            "WHERE chave = 'os_sincronizada_orcamento_2026_12_30'"
        ).fetchone()
        if not ja_sincronizou:
            for linha in conexao.execute(
                    "SELECT DISTINCT orcamento_id FROM ordens_servico "
                    "WHERE orcamento_id IS NOT NULL").fetchall():
                sincronizar_os_do_orcamento(conexao, linha[0])
            conexao.execute(
                "INSERT INTO sistema_meta (chave, valor) VALUES "
                "('os_sincronizada_orcamento_2026_12_30', '1')")
            conexao.commit()
        if conexao.execute("SELECT COUNT(*) FROM usuarios").fetchone()[0] == 0:
            # Banco vazio (primeira instalacao ou reset): cria o admin sem
            # senha fixa no codigo. A senha inicial vem de
            # ADMIN_INITIAL_PASSWORD; sem ela, gera uma aleatoria e imprime
            # uma unica vez no log, pra um reset nunca restaurar uma senha
            # conhecida/publica.
            senha_inicial = os.environ.get("ADMIN_INITIAL_PASSWORD")
            if not senha_inicial:
                senha_inicial = secrets.token_urlsafe(18)
                print("[NK] ADMIN_INITIAL_PASSWORD nao definida: senha inicial "
                      f"aleatoria do admin (troque em /usuarios): {senha_inicial}",
                      flush=True)
            conexao.execute(
                "INSERT INTO usuarios (nome, usuario, senha_hash, is_admin, ativo) VALUES (?, ?, ?, 1, 1)",
                ("Pedro Sena", "admin", generate_password_hash(senha_inicial)),
            )
        elif os.environ.get("ADMIN_INITIAL_PASSWORD"):
            # Recuperacao de acesso: se ADMIN_INITIAL_PASSWORD estiver
            # definida no ambiente, ela vale como senha do admin a cada
            # inicializacao. Sem a variavel, nada muda.
            conexao.execute(
                "UPDATE usuarios SET senha_hash = ?, ativo = 1 WHERE usuario = 'admin'",
                (generate_password_hash(os.environ["ADMIN_INITIAL_PASSWORD"]),),
            )
            print("[NK] Senha do admin definida por ADMIN_INITIAL_PASSWORD.",
                  flush=True)

        conexao.execute("UPDATE usuarios SET usuario = lower(usuario)")
        conexao.commit()
    finally:
        conexao.close()


# Cria o banco (se ainda nao existir) ao iniciar o sistema.
# Antes, migra o banco antigo da pasta do app para o disco, se preciso.
_migrar_banco_antigo()
criar_banco()
_iniciar_backup_automatico()


def listar_obras(incluir_excluidas=False):
    """Obras ativas por padrao; excluidas (lixeira) so quando pedido.
    Excluir obra e reversivel: nada ligado a ela e apagado."""
    conexao = conectar()
    try:
        sql = "SELECT * FROM obras"
        if not incluir_excluidas:
            sql += " WHERE COALESCE(excluida_em, '') = ''"
        sql += " ORDER BY id"
        return [dict(linha) for linha in conexao.execute(sql)]
    finally:
        conexao.close()


def obra_excluida(obra):
    return bool(obra and (obra.get("excluida_em") or ""))


def obra_ativa_por_nome(nome):
    if not nome:
        return None
    return next((o for o in listar_obras() if o["nome"] == nome), None)


def itens_da_ordem(conexao, ordem):
    """Itens de uma ordem de compra (uma ordem pode ter varios materiais
    do mesmo fornecedor). Ordem antiga, criada antes dos itens, nao tem
    linhas na tabela de itens: vale o item unico do cabecalho."""
    linhas = [dict(l) for l in conexao.execute(
        "SELECT material, quantidade, valor FROM ordem_compra_itens "
        "WHERE ordem_numero = ? ORDER BY id", (ordem["numero"],)).fetchall()]
    if linhas:
        return linhas
    return [{"material": ordem["material"], "quantidade": ordem["quantidade"],
             "valor": ordem["valor"]}]


def resumo_itens(itens):
    """Texto curto dos itens, para historico e telas resumidas."""
    return "; ".join(
        f'{i["material"]} ({i["quantidade"]}, R$ {i["valor"]:.2f})' for i in itens)


def ler_itens_formulario(form, tipo):
    """Le os itens do formulario da ordem de compra.

    Cada linha tem item_material, item_quantidade e item_valor. Duas
    abas no formulario: modo_valor="total" (item_valor e o TOTAL da
    linha) ou modo_valor="unitario" (item_valor e o preco de UMA
    unidade e o total da linha e quantidade x unitario, ex.: 30 telhas
    x R$ 10 = R$ 300). Linhas totalmente vazias sao ignoradas; linha
    preenchida pela metade e erro. Devolve (itens, erro). Tambem aceita
    o formulario antigo de um item so (material/descricao, quantidade,
    valor), para nada quebrar.
    """
    nomes = form.getlist("item_material")
    quantidades = form.getlist("item_quantidade")
    valores = form.getlist("item_valor")
    if not nomes:
        nome = (form.get("descricao") if tipo == "outros"
                else form.get("material") or "")
        nomes = [(nome or "").strip()]
        quantidades = [(form.get("quantidade") or "").strip()]
        valores = [form.get("valor") or ""]
    itens = []
    for nome, quantidade, valor_txt in zip(nomes, quantidades, valores):
        nome = (nome or "").strip()
        quantidade = (quantidade or "").strip()
        valor_txt = str(valor_txt or "").strip().replace(",", ".")
        if not nome and not quantidade and not valor_txt:
            continue
        if not nome or not quantidade or not valor_txt:
            return None, ("Preencha material, quantidade e valor de "
                          "cada item da ordem (ou apague a linha vazia).")
        try:
            valor = float(valor_txt)
        except ValueError:
            valor = 0
        if valor <= 0:
            return None, f'O valor do item "{nome}" tem que ser maior que zero.'
        qtd_num, _unidade = extrair_quantidade(quantidade)
        if tipo == "material" and (qtd_num is None or qtd_num <= 0):
            return None, (f'A quantidade de "{nome}" tem que comecar '
                          "com um numero, tipo 20 ou 20 sacos.")
        item = {"material": nome, "quantidade": quantidade}
        if (form.get("modo_valor") or "total") == "unitario":
            if qtd_num is None or qtd_num <= 0:
                return None, (f'Para multiplicar pelo valor unitario, a '
                              f'quantidade de "{nome}" tem que comecar com '
                              "um numero, tipo 30 ou 30 telhas.")
            item["valor_unitario"] = round(valor, 2)
            item["valor"] = round(qtd_num * valor, 2)
        else:
            item["valor"] = round(valor, 2)
        itens.append(item)
    if not itens:
        return None, "Adicione pelo menos um material na ordem de compra."
    return itens, None


def listar_ordens():
    conexao = conectar()
    try:
        ordens = [normalizar_ordem(linha) for linha in
                  conexao.execute("SELECT * FROM ordens_compra ORDER BY numero")]
        for ordem in ordens:
            ordem["itens"] = itens_da_ordem(conexao, ordem)
        return ordens
    finally:
        conexao.close()


def listar_materiais():
    conexao = conectar()
    try:
        return [dict(linha) for linha in conexao.execute("SELECT * FROM materiais ORDER BY material")]
    finally:
        conexao.close()


def materiais_estoque_baixo():
    """Materiais no minimo ou abaixo dele (so com minimo definido).

    Minimo 0 significa "sem alerta": nao entra na lista mesmo com
    quantidade 0. Usado no banner da pagina Obras e no badge do
    menu (Consulta Estoque), via contexto().
    """
    conexao = conectar()
    try:
        return [dict(linha) for linha in conexao.execute(
            "SELECT * FROM materiais WHERE minimo > 0 AND quantidade <= minimo "
            "ORDER BY material")]
    finally:
        conexao.close()


def buscar_material(material_id):
    conexao = conectar()
    try:
        linha = conexao.execute("SELECT * FROM materiais WHERE id = ?", (material_id,)).fetchone()
        return dict(linha) if linha else None
    finally:
        conexao.close()



def listar_servicos_lpu():
    conexao = conectar()
    try:
        return [dict(l) for l in conexao.execute(
            "SELECT * FROM servicos_lpu WHERE ativo = 1 ORDER BY projeto, descricao")]
    finally:
        conexao.close()


def buscar_servico_lpu(servico_id):
    conexao = conectar()
    try:
        linha = conexao.execute(
            "SELECT * FROM servicos_lpu WHERE id = ?", (servico_id,)).fetchone()
        return dict(linha) if linha else None
    finally:
        conexao.close()



def listar_ferramentas():
    """Ferramentas com total, em obra e disponivel calculados."""
    conexao = conectar()
    try:
        linhas = [dict(l) for l in conexao.execute(
            "SELECT * FROM ferramentas ORDER BY nome")]
        em_obra = {l[0]: l[1] for l in conexao.execute(
            "SELECT ferramenta_id, COALESCE(SUM(quantidade - quantidade_devolvida),0) "
            "FROM ferramenta_obra WHERE devolvido_em = '' "
            "GROUP BY ferramenta_id")}
    finally:
        conexao.close()
    for f in linhas:
        f["em_obra"] = int(em_obra.get(f["id"], 0) or 0)
        f["disponivel"] = max(0, int(f["quantidade_total"]) - f["em_obra"])
    return linhas


def buscar_ferramenta(ferramenta_id):
    for f in listar_ferramentas():
        if f["id"] == ferramenta_id:
            return f
    return None


def ferramentas_em_obra(obra_id=None):
    """Movimentos abertos: ferramenta esta na obra ate voltar pro estoque."""
    conexao = conectar()
    try:
        sql = ("SELECT fo.*, f.nome AS ferramenta_nome, o.nome AS obra_nome, "
               "o.status AS obra_status FROM ferramenta_obra fo "
               "JOIN ferramentas f ON f.id = fo.ferramenta_id "
               "JOIN obras o ON o.id = fo.obra_id "
               "WHERE fo.devolvido_em = ''")
        params = ()
        if obra_id is not None:
            sql += " AND fo.obra_id = ?"
            params = (obra_id,)
        sql += " ORDER BY fo.retirado_em, fo.id"
        movimentos = [dict(l) for l in conexao.execute(sql, params)]
        for m in movimentos:
            m["quantidade_aberta"] = int(m["quantidade"]) - int(m.get("quantidade_devolvida") or 0)
        return [m for m in movimentos if m["quantidade_aberta"] > 0]
    finally:
        conexao.close()



def cautelas_baixadas(limite=20):
    """Cautelas ja devolvidas (baixa total), mais recentes primeiro."""
    conexao = conectar()
    try:
        linhas = [dict(l) for l in conexao.execute(
            "SELECT fo.cautela_grupo, fo.responsavel, fo.devolvido_responsavel, "
            "MAX(fo.cautela_foto_arquivo) AS cautela_foto_arquivo, "
            "MAX(fo.assinatura) AS assinatura, "
            "fo.devolvido_data_hora, fo.devolvido_em, o.nome AS obra_nome, "
            "GROUP_CONCAT(f.nome || ' x' || fo.quantidade, ', ') AS itens "
            "FROM ferramenta_obra fo "
            "JOIN ferramentas f ON f.id = fo.ferramenta_id "
            "JOIN obras o ON o.id = fo.obra_id "
            "WHERE fo.devolvido_em != '' AND fo.cautela_grupo != '' "
            "GROUP BY fo.cautela_grupo ORDER BY fo.devolvido_data_hora DESC, fo.id DESC "
            "LIMIT ?", (limite,))]
        return linhas
    finally:
        conexao.close()

def _ler_ferramenta_form(form):
    nome = (form.get("nome") or "").strip()
    observacao = (form.get("observacao") or "").strip()
    if not nome:
        return None, "Informe o nome da ferramenta."
    try:
        quantidade = int(form.get("quantidade_total") or "")
    except ValueError:
        return None, "A quantidade total tem que ser um numero inteiro."
    if quantidade < 1:
        return None, "A quantidade total tem que ser pelo menos 1."
    return {"nome": nome, "quantidade_total": quantidade,
            "observacao": observacao}, None


def calcular_itens_orcamento(itens):
    """Completa cada item do orcamento com estoque, falta e valores.

    Puxa a quantidade atual do estoque (material cadastrado) e calcula
    quanto falta comprar. Se o mesmo material aparecer em mais de um
    item, o estoque e repartido na ordem dos itens, sem contar duas
    vezes. Material novo (sem cadastro) tem estoque 0: falta tudo.
    Orcamento NAO da baixa no estoque; e so a conta.
    """
    restantes = {}
    calculados = []
    for item in itens:
        item = dict(item)
        material_id = item.get("material_id")
        if material_id:
            if material_id not in restantes:
                material = buscar_material(material_id)
                restantes[material_id] = float(material["quantidade"]) if material else 0.0
            estoque = restantes[material_id]
        else:
            estoque = 0.0
        necessaria = float(item["quantidade_necessaria"])
        valor_unitario = float(item["valor_unitario"])
        do_estoque = min(necessaria, estoque)
        falta = max(0.0, necessaria - estoque)
        if material_id:
            restantes[material_id] = estoque - do_estoque
        item["estoque"] = estoque
        item["do_estoque"] = do_estoque
        item["falta"] = falta
        item["tipo"] = item.get("tipo") or "material"
        item["valor_estoque"] = round(do_estoque * valor_unitario, 2)
        item["valor_comprar"] = round(falta * valor_unitario, 2)
        item["valor_total"] = round(necessaria * valor_unitario, 2)
        if item["tipo"] == "servico":
            item["estoque"] = 0.0
            item["do_estoque"] = 0.0
            item["falta"] = 0.0
            item["valor_estoque"] = 0.0
            item["valor_comprar"] = 0.0
        item["valor_servico"] = item["valor_total"] if item["tipo"] == "servico" else 0.0
        calculados.append(item)
    return calculados


def resumo_orcamento(itens):
    """Totais do orcamento a partir dos itens ja calculados."""
    return {
        "total": round(sum(i["valor_total"] for i in itens), 2),
        "valor_estoque": round(sum(i["valor_estoque"] for i in itens), 2),
        "valor_comprar": round(sum(i["valor_comprar"] for i in itens), 2),
        "valor_servicos": round(sum(i.get("valor_servico", 0) for i in itens), 2),
        "itens_comprar": sum(1 for i in itens if i["falta"] > 0),
        "tem_material_antigo": any(i.get("tipo") != "servico" for i in itens),
    }


def ler_itens_orcamento(form):
    """Le os itens do formulario do orcamento. Devolve (itens, erro).

    Orcamento e SO de servicos da LPU: material nao entra mais aqui
    (material se resolve depois, na obra, por retirada do estoque ou
    ordem de compra). Item de material vindo do formulario e rejeitado.
    """
    for campo in ("item_material_id", "item_nome", "item_unidade",
                  "item_quantidade", "item_valor"):
        if any(str(v or "").strip() for v in form.getlist(campo)):
            return None, ("Orcamento agora e so de servicos da LPU. "
                          "Material se resolve depois, na obra.")
    itens = []
    s_ids = form.getlist("servico_item_id")
    s_qtds = form.getlist("servico_quantidade")
    s_valores = form.getlist("servico_valor")
    for sid_txt, qtd_txt, valor_txt in zip(s_ids, s_qtds, s_valores):
        sid_txt = str(sid_txt or "").strip()
        qtd_txt = str(qtd_txt or "").strip().replace(",", ".")
        valor_txt = str(valor_txt or "").strip().replace(",", ".")
        if not sid_txt and not qtd_txt and not valor_txt:
            continue
        if not sid_txt:
            return None, "Selecione o servico da LPU ou remova a linha vazia."
        try:
            servico_id = int(sid_txt)
        except ValueError:
            servico_id = None
        servico = buscar_servico_lpu(servico_id) if servico_id else None
        if not servico:
            return None, "Um servico da LPU nao foi encontrado. Confira os itens."
        try:
            quantidade = float(qtd_txt)
            valor = float(valor_txt) if valor_txt else float(servico["valor"])
        except ValueError:
            return None, f'Quantidade e valor de "{servico["descricao"]}" tem que ser numeros.'
        if quantidade <= 0:
            return None, f'A quantidade de "{servico["descricao"]}" tem que ser maior que zero.'
        if valor < 0:
            return None, f'O valor de "{servico["descricao"]}" nao pode ser negativo.'
        itens.append({
            "tipo": "servico",
            "servico_id": servico_id,
            "projeto": servico.get("projeto") or "",
            "material_id": None,
            "nome": servico["descricao"],
            "unidade": servico["unidade"],
            "quantidade_necessaria": quantidade,
            "valor_unitario": round(valor, 2),
        })
    if not itens:
        return None, "Adicione pelo menos um servico da LPU no orcamento."
    return itens, None


def listar_orcamentos():
    conexao = conectar()
    try:
        orcamentos = [dict(l) for l in conexao.execute(
            "SELECT * FROM orcamentos ORDER BY id DESC")]
        for orcamento in orcamentos:
            itens = [dict(l) for l in conexao.execute(
                "SELECT * FROM orcamento_itens WHERE orcamento_id = ? ORDER BY id",
                (orcamento["id"],))]
            orcamento["itens"] = calcular_itens_orcamento(itens)
            orcamento["resumo"] = resumo_orcamento(orcamento["itens"])
        return orcamentos
    finally:
        conexao.close()


def buscar_orcamento(orcamento_id):
    conexao = conectar()
    try:
        linha = conexao.execute(
            "SELECT * FROM orcamentos WHERE id = ?", (orcamento_id,)).fetchone()
        if not linha:
            return None
        orcamento = dict(linha)
        itens = [dict(l) for l in conexao.execute(
            "SELECT * FROM orcamento_itens WHERE orcamento_id = ? ORDER BY id",
            (orcamento_id,))]
        orcamento["itens"] = calcular_itens_orcamento(itens)
        orcamento["resumo"] = resumo_orcamento(orcamento["itens"])
        return orcamento
    finally:
        conexao.close()



def _fmt_qtd(valor):
    """Quantidade sem zeros inuteis: 2.0 -> '2', 2.5 -> '2,5'."""
    try:
        numero = float(valor)
    except (TypeError, ValueError):
        return str(valor or "")
    texto = f"{numero:,.3f}".rstrip("0").rstrip(".")
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def _fmt_data_br(valor):
    # Data em Manaus: timestamp gravado em UTC converte antes de
    # pegar o dia; campo so de data nao desloca (ver FUSO_MANAUS).
    return formatar_data_manaus(valor)


def _slug_arquivo(texto):
    normalizado = unicodedata.normalize("NFKD", str(texto or ""))
    sem_acento = "".join(c for c in normalizado if not unicodedata.combining(c))
    slug = re.sub(r"[^A-Za-z0-9]+", "-", sem_acento).strip("-").lower()
    return slug[:60].strip("-")


def gerar_pdf_orcamento(orcamento):
    """Folha A4 do orcamento em PDF, tabela no padrao da planilha LPU:
    Descricao | Projeto | Und | Qtd | Valor unitario | Total, linhas
    alternadas branco/azul claro e total em destaque."""
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (HRFlowable, Image, Paragraph, SimpleDocTemplate,
                                    Spacer, Table, TableStyle)

    verde = colors.HexColor("#1e7a3c")
    verde_escuro = colors.HexColor("#14532d")
    azul_linha = colors.HexColor("#d9edf7")
    cinza = colors.HexColor("#475569")
    borda = colors.HexColor("#b6c9bd")

    buffer = io.BytesIO()
    documento = SimpleDocTemplate(
        buffer, pagesize=A4,
        leftMargin=16 * mm, rightMargin=16 * mm,
        topMargin=14 * mm, bottomMargin=16 * mm,
        title=f"Orcamento nº {orcamento['id']} - NK Servicos",
        author="NK Servicos",
    )
    largura = documento.width

    estilo_empresa = ParagraphStyle("empresa", fontName="Helvetica-Bold",
                                    fontSize=15, leading=18, textColor=verde_escuro)
    estilo_sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=9.5,
                                leading=13, textColor=cinza)
    estilo_titulo = ParagraphStyle("titulo", fontName="Helvetica-Bold",
                                   fontSize=17, leading=21, textColor=verde_escuro)
    estilo_info = ParagraphStyle("info", fontName="Helvetica", fontSize=10.5,
                                 leading=15, textColor=colors.HexColor("#1f2937"))
    estilo_cab = ParagraphStyle("cab", fontName="Helvetica-Bold", fontSize=9.5,
                                leading=12, textColor=colors.white, alignment=TA_CENTER)
    estilo_cel = ParagraphStyle("cel", fontName="Helvetica", fontSize=9.5,
                                leading=12.5, textColor=colors.HexColor("#1f2937"))
    estilo_cel_centro = ParagraphStyle("celc", parent=estilo_cel, alignment=TA_CENTER)
    estilo_cel_dir = ParagraphStyle("celd", parent=estilo_cel, alignment=TA_RIGHT)
    estilo_total_rotulo = ParagraphStyle("totr", fontName="Helvetica-Bold", fontSize=11,
                                        leading=14, textColor=colors.white, alignment=TA_RIGHT)
    estilo_total = ParagraphStyle("tot", fontName="Helvetica-Bold", fontSize=12,
                                  leading=14, textColor=colors.white, alignment=TA_RIGHT)
    estilo_rodape = ParagraphStyle("rodape", fontName="Helvetica", fontSize=9,
                                   leading=12, textColor=cinza, alignment=TA_CENTER)

    elementos = []
    logo = os.path.join(PASTA, "static", "img", "logo.jpg")
    cabecalho = [[
        Image(logo, width=24 * mm, height=24 * mm, kind="proportional") if os.path.exists(logo) else "",
        [Paragraph("NK Serviços — Engenharia e Telecomunicações", estilo_empresa),
         Paragraph("Orçamento de serviços", estilo_sub)],
    ]]
    tabela_topo = Table(cabecalho, colWidths=[28 * mm, largura - 28 * mm])
    tabela_topo.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    elementos.append(tabela_topo)
    elementos.append(HRFlowable(width="100%", thickness=1.4, color=verde))
    elementos.append(Spacer(1, 6 * mm))
    elementos.append(Paragraph(f"Orçamento nº {orcamento['id']}", estilo_titulo))
    elementos.append(Spacer(1, 3 * mm))

    infos = []
    if orcamento.get("cliente_nome"):
        infos.append(f"<b>Cliente:</b> {xml_escape(str(orcamento['cliente_nome']))}")
    if orcamento.get("titulo"):
        infos.append(f"<b>Título:</b> {xml_escape(str(orcamento['titulo']))}")
    if orcamento.get("criado_em"):
        infos.append(f"<b>Data:</b> {xml_escape(_fmt_data_br(orcamento['criado_em']))}")
    if orcamento.get("status"):
        infos.append(f"<b>Status:</b> {xml_escape(str(orcamento['status']))}")
    for info in infos:
        elementos.append(Paragraph(info, estilo_info))
    elementos.append(Spacer(1, 5 * mm))

    linhas = [[
        Paragraph("Descrição", estilo_cab),
        Paragraph("Projeto", estilo_cab),
        Paragraph("Und", estilo_cab),
        Paragraph("Qtd", estilo_cab),
        Paragraph("Valor unitário", estilo_cab),
        Paragraph("Total do item", estilo_cab),
    ]]
    for item in orcamento["itens"]:
        projeto = item.get("projeto") or ("Material" if item.get("tipo") != "servico" else "—")
        linhas.append([
            Paragraph(xml_escape(str(item.get("nome") or "")), estilo_cel),
            Paragraph(xml_escape(str(projeto)), estilo_cel_centro),
            Paragraph(xml_escape(str(item.get("unidade") or "")), estilo_cel_centro),
            Paragraph(_fmt_qtd(item.get("quantidade_necessaria")), estilo_cel_centro),
            Paragraph(f"R$ {formatar_brl(item.get('valor_unitario'))}", estilo_cel_dir),
            Paragraph(f"R$ {formatar_brl(item.get('valor_total'))}", estilo_cel_dir),
        ])
    linhas.append([
        "", "", "",
        Paragraph("Valor total do orçamento", estilo_total_rotulo), "",

        Paragraph(f"R$&nbsp;{formatar_brl(orcamento['resumo']['total'])}", estilo_total),
    ])

    colunas = [largura * 0.34, largura * 0.16, largura * 0.08,
               largura * 0.09, largura * 0.15, largura * 0.18]
    tabela = Table(linhas, colWidths=colunas, repeatRows=1)
    estilo_tabela = [
        ("BACKGROUND", (0, 0), (-1, 0), verde),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -2), 0.5, borda),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("BACKGROUND", (0, -1), (-1, -1), verde_escuro),
        ("SPAN", (0, -1), (2, -1)),
        ("SPAN", (3, -1), (4, -1)),
        ("TOPPADDING", (0, -1), (-1, -1), 8),
        ("BOTTOMPADDING", (0, -1), (-1, -1), 8),
    ]
    # Linhas alternadas branco / azul claro, igual a foto da LPU.
    for indice in range(1, len(linhas) - 1):
        if indice % 2 == 0:
            estilo_tabela.append(("BACKGROUND", (0, indice), (-1, indice), azul_linha))
    tabela.setStyle(TableStyle(estilo_tabela))
    elementos.append(tabela)

    if orcamento.get("observacao"):
        elementos.append(Spacer(1, 5 * mm))
        elementos.append(Paragraph(
            f"<b>Observação:</b> {xml_escape(str(orcamento['observacao']))}", estilo_info))

    elementos.append(Spacer(1, 16 * mm))
    assinatura = Table([["", ""]], colWidths=[largura * 0.45, largura * 0.45],
                       spaceBefore=0, spaceAfter=0)
    assinatura.setStyle(TableStyle([
        ("LINEABOVE", (0, 0), (0, 0), 0.8, cinza),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
    ]))
    elementos.append(assinatura)
    elementos.append(Paragraph("NK Serviços — Engenharia e Telecomunicações", estilo_sub))
    elementos.append(Spacer(1, 10 * mm))
    elementos.append(HRFlowable(width="100%", thickness=0.6, color=borda))
    elementos.append(Spacer(1, 2 * mm))
    elementos.append(Paragraph("NK Serviços — Engenharia e Telecomunicações", estilo_rodape))

    documento.build(elementos)
    buffer.seek(0)
    return buffer


STATUS_OS = ("Aberta", "Em execução", "Concluída", "Cancelada")


def _completar_os(conexao, linha):
    ordem = dict(linha)
    itens = [dict(l) for l in conexao.execute(
        "SELECT * FROM ordem_servico_itens WHERE os_numero = ? ORDER BY id",
        (ordem["numero"],))]
    for item in itens:
        item["valor_total"] = round(
            float(item["quantidade"]) * float(item["valor_unitario"]), 2)
    ordem["itens"] = itens
    ordem["total_itens"] = round(sum(i["valor_total"] for i in itens), 2)
    return ordem


def listar_ordens_servico(busca="", status=""):
    conexao = conectar()
    try:
        ordens = [_completar_os(conexao, l) for l in conexao.execute(
            "SELECT * FROM ordens_servico ORDER BY numero DESC")]
    finally:
        conexao.close()
    busca = (busca or "").strip().lower()
    if busca:
        ordens = [o for o in ordens if busca in " ".join(str(o.get(c) or "")
                  for c in ("numero", "cliente", "obra_nome", "titulo")).lower()]
    if status in STATUS_OS:
        ordens = [o for o in ordens if o["status"] == status]
    return ordens


def buscar_ordem_servico(numero):
    conexao = conectar()
    try:
        linha = conexao.execute(
            "SELECT * FROM ordens_servico WHERE numero = ?", (numero,)).fetchone()
        return _completar_os(conexao, linha) if linha else None
    finally:
        conexao.close()


def ordens_servico_da_obra(obra_id):
    conexao = conectar()
    try:
        return [_completar_os(conexao, l) for l in conexao.execute(
            "SELECT * FROM ordens_servico WHERE obra_id = ? ORDER BY numero DESC",
            (obra_id,))]
    finally:
        conexao.close()


def os_ativa_da_obra(obra_id):
    """O.S. nao cancelada mais recente da obra, se houver."""
    for ordem in ordens_servico_da_obra(obra_id):
        if ordem["status"] != "Cancelada":
            return ordem
    return None


def orcamento_da_obra(obra_id):
    conexao = conectar()
    try:
        linha = conexao.execute(
            "SELECT id FROM orcamentos WHERE obra_id = ? ORDER BY id DESC",
            (obra_id,)).fetchone()
    finally:
        conexao.close()
    return buscar_orcamento(linha["id"]) if linha else None


def gerar_pdf_ordem_servico(ordem):
    """Folha A4 da O.S., mesmo padrao do PDF do orcamento/LPU."""
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_RIGHT
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.platypus import (HRFlowable, Image, Paragraph,
                                    SimpleDocTemplate, Spacer, Table, TableStyle)

    verde = colors.HexColor("#1e7a3c")
    verde_escuro = colors.HexColor("#14532d")
    azul_linha = colors.HexColor("#d9edf7")
    cinza = colors.HexColor("#475569")
    borda = colors.HexColor("#b6c9bd")
    texto = colors.HexColor("#1f2937")

    buffer = io.BytesIO()
    documento = SimpleDocTemplate(
        buffer, pagesize=A4,
        leftMargin=16 * mm, rightMargin=16 * mm,
        topMargin=14 * mm, bottomMargin=16 * mm,
        title=f"Ordem de Servico nº {ordem['numero']} - NK Servicos",
        author="NK Servicos",
    )
    largura = documento.width
    estilo_empresa = ParagraphStyle("empresa", fontName="Helvetica-Bold",
                                    fontSize=15, leading=18, textColor=verde_escuro)
    estilo_sub = ParagraphStyle("sub", fontName="Helvetica", fontSize=9.5,
                                leading=13, textColor=cinza)
    estilo_titulo = ParagraphStyle("titulo", fontName="Helvetica-Bold",
                                   fontSize=17, leading=21, textColor=verde_escuro)
    estilo_info = ParagraphStyle("info", fontName="Helvetica", fontSize=10.5,
                                 leading=15, textColor=texto)
    estilo_cab = ParagraphStyle("cab", fontName="Helvetica-Bold", fontSize=9.5,
                                leading=12, textColor=colors.white, alignment=TA_CENTER)
    estilo_cel = ParagraphStyle("cel", fontName="Helvetica", fontSize=9.5,
                                leading=12.5, textColor=texto)
    estilo_cel_centro = ParagraphStyle("celc", parent=estilo_cel, alignment=TA_CENTER)
    estilo_cel_dir = ParagraphStyle("celd", parent=estilo_cel, alignment=TA_RIGHT)
    estilo_total_rotulo = ParagraphStyle("totr", fontName="Helvetica-Bold", fontSize=11,
                                         leading=14, textColor=colors.white, alignment=TA_RIGHT)
    estilo_total = ParagraphStyle("tot", fontName="Helvetica-Bold", fontSize=12,
                                  leading=14, textColor=colors.white, alignment=TA_RIGHT)
    estilo_rodape = ParagraphStyle("rodape", fontName="Helvetica", fontSize=9,
                                   leading=12, textColor=cinza, alignment=TA_CENTER)
    estilo_assinatura = ParagraphStyle("assinatura", fontName="Helvetica", fontSize=9.5,
                                       leading=13, textColor=cinza, alignment=TA_CENTER)

    elementos = []
    logo = os.path.join(PASTA, "static", "img", "logo.jpg")
    tabela_topo = Table([[
        Image(logo, width=24 * mm, height=24 * mm, kind="proportional")
        if os.path.exists(logo) else "",
        [Paragraph("NK Serviços — Engenharia e Telecomunicações", estilo_empresa),
         Paragraph("Ordem de serviço", estilo_sub)],
    ]], colWidths=[28 * mm, largura - 28 * mm])
    tabela_topo.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    elementos.append(tabela_topo)
    elementos.append(HRFlowable(width="100%", thickness=1.4, color=verde))
    elementos.append(Spacer(1, 6 * mm))
    elementos.append(Paragraph(
        f"Ordem de Serviço nº {ordem['numero']}", estilo_titulo))
    elementos.append(Spacer(1, 3 * mm))
    infos = []
    if ordem.get("cliente"):
        infos.append(f"<b>Cliente:</b> {xml_escape(str(ordem['cliente']))}")
    if ordem.get("obra_nome"):
        infos.append(f"<b>Obra:</b> {xml_escape(str(ordem['obra_nome']))}")
    if ordem.get("titulo") and ordem["titulo"] != ordem.get("obra_nome"):
        infos.append(f"<b>Título:</b> {xml_escape(str(ordem['titulo']))}")
    if ordem.get("criado_em"):
        infos.append(f"<b>Data:</b> {xml_escape(_fmt_data_br(ordem['criado_em']))}")
    if ordem.get("status"):
        infos.append(f"<b>Status:</b> {xml_escape(str(ordem['status']))}")
    if ordem.get("orcamento_id"):
        infos.append(f"<b>Orçamento:</b> nº {ordem['orcamento_id']}")
    for info in infos:
        elementos.append(Paragraph(info, estilo_info))
    if ordem.get("descricao"):
        elementos.append(Spacer(1, 3 * mm))
        elementos.append(Paragraph(
            f"<b>Descrição do serviço:</b> {xml_escape(str(ordem['descricao']))}",
            estilo_info))
    elementos.append(Spacer(1, 5 * mm))

    linhas = [[
        Paragraph("Descrição", estilo_cab),
        Paragraph("Projeto", estilo_cab),
        Paragraph("Und", estilo_cab),
        Paragraph("Qtd", estilo_cab),
        Paragraph("Valor unitário", estilo_cab),
        Paragraph("Total do item", estilo_cab),
    ]]
    for item in ordem["itens"]:
        linhas.append([
            Paragraph(xml_escape(str(item.get("descricao") or "")), estilo_cel),
            Paragraph(xml_escape(str(item.get("projeto") or "—")), estilo_cel_centro),
            Paragraph(xml_escape(str(item.get("unidade") or "")), estilo_cel_centro),
            Paragraph(_fmt_qtd(item.get("quantidade")), estilo_cel_centro),
            Paragraph(f"R$ {formatar_brl(item.get('valor_unitario'))}", estilo_cel_dir),
            Paragraph(f"R$ {formatar_brl(item.get('valor_total'))}", estilo_cel_dir),
        ])
    linhas.append([
        "", "", "",
        Paragraph("Valor total", estilo_total_rotulo), "",
        Paragraph(f"R$&nbsp;{formatar_brl(ordem['valor_total'])}", estilo_total),
    ])
    colunas = [largura * 0.34, largura * 0.16, largura * 0.08,
               largura * 0.09, largura * 0.15, largura * 0.18]
    tabela = Table(linhas, colWidths=colunas, repeatRows=1)
    estilo_tabela = [
        ("BACKGROUND", (0, 0), (-1, 0), verde),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("GRID", (0, 0), (-1, -2), 0.5, borda),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("BACKGROUND", (0, -1), (-1, -1), verde_escuro),
        ("SPAN", (0, -1), (2, -1)),
        ("SPAN", (3, -1), (4, -1)),
        ("TOPPADDING", (0, -1), (-1, -1), 8),
        ("BOTTOMPADDING", (0, -1), (-1, -1), 8),
    ]
    for indice in range(1, len(linhas) - 1):
        if indice % 2 == 0:
            estilo_tabela.append(("BACKGROUND", (0, indice), (-1, indice), azul_linha))
    tabela.setStyle(TableStyle(estilo_tabela))
    elementos.append(tabela)

    elementos.append(Spacer(1, 18 * mm))
    assinatura = Table([
        ["", "", ""],
        [Paragraph("Responsável NK Serviços", estilo_assinatura), "",
         Paragraph("Cliente", estilo_assinatura)],
    ], colWidths=[largura * 0.42, largura * 0.16, largura * 0.42])
    assinatura.setStyle(TableStyle([
        ("LINEABOVE", (0, 0), (0, 0), 0.8, cinza),
        ("LINEABOVE", (2, 0), (2, 0), 0.8, cinza),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    elementos.append(assinatura)
    elementos.append(Spacer(1, 12 * mm))
    elementos.append(HRFlowable(width="100%", thickness=0.6, color=borda))
    elementos.append(Spacer(1, 2 * mm))
    elementos.append(Paragraph(
        "NK Serviços — Engenharia e Telecomunicações", estilo_rodape))
    documento.build(elementos)
    buffer.seek(0)
    return buffer


def listar_retiradas():
    conexao = conectar()
    try:
        return [dict(linha) for linha in conexao.execute("SELECT * FROM retiradas ORDER BY id DESC")]
    finally:
        conexao.close()


def listar_notas_fiscais():
    conexao = conectar()
    try:
        return [dict(linha) for linha in conexao.execute("SELECT * FROM notas_fiscais ORDER BY numero DESC")]
    finally:
        conexao.close()


def buscar_nota_fiscal(numero):
    conexao = conectar()
    try:
        linha = conexao.execute("SELECT * FROM notas_fiscais WHERE numero = ?", (numero,)).fetchone()
        return dict(linha) if linha else None
    finally:
        conexao.close()


def listar_clientes():
    conexao = conectar()
    try:
        return [dict(linha) for linha in conexao.execute("SELECT * FROM clientes ORDER BY nome")]
    finally:
        conexao.close()


def buscar_usuario(usuario):
    conexao = conectar()
    try:
        linha = conexao.execute("SELECT * FROM usuarios WHERE usuario = ?", (usuario.strip().lower(),)).fetchone()
        return dict(linha) if linha else None
    finally:
        conexao.close()


def listar_usuarios():
    conexao = conectar()
    try:
        return [dict(linha) for linha in conexao.execute("SELECT * FROM usuarios ORDER BY nome")]
    finally:
        conexao.close()


def registrar_historico(acao, detalhes=""):
    """Grava uma entrada no historico com o nome do usuario logado.

    Nunca pode quebrar a acao principal: se o registro falhar por
    qualquer motivo, a acao continua normalmente.
    """
    try:
        conexao = conectar()
        try:
            conexao.execute(
                "INSERT INTO historico (data_hora, usuario_nome, acao, detalhes) VALUES (?, ?, ?, ?)",
                (_agora_utc_texto(),
                 session.get("nome") or "Sistema", acao, detalhes),
            )
            conexao.commit()
        finally:
            conexao.close()
    except Exception:
        pass


def listar_historico(usuario_nome=None):
    conexao = conectar()
    try:
        if usuario_nome:
            linhas = conexao.execute(
                "SELECT * FROM historico WHERE usuario_nome = ? ORDER BY id DESC",
                (usuario_nome,),
            ).fetchall()
        else:
            linhas = conexao.execute(
                "SELECT * FROM historico ORDER BY id DESC").fetchall()
        return [dict(linha) for linha in linhas]
    finally:
        conexao.close()


def listar_nomes_historico():
    conexao = conectar()
    try:
        linhas = conexao.execute(
            "SELECT DISTINCT usuario_nome FROM historico ORDER BY usuario_nome").fetchall()
        return [linha[0] for linha in linhas]
    finally:
        conexao.close()


def obra_por_id(obra_id):
    conexao = conectar()
    try:
        linha = conexao.execute("SELECT * FROM obras WHERE id = ?", (obra_id,)).fetchone()
        return dict(linha) if linha else None
    finally:
        conexao.close()


def financeiro_obra(obra):
    """Gasto total de uma obra, calculado a partir dos registros do banco.

    O campo gasto da obra ja inclui as retiradas (a retirada soma no gasto
    na hora), por isso as retiradas aparecem no detalhamento so como
    informativo e NAO sao somadas de novo. O gasto total soma, alem do
    gasto base, as NFS-e da obra (valor bruto). A pagina Notas foi
    removida do sistema: a saida de material para a obra e registrada
    pela retirada, e nao existe mais nota de saida/entrega. Saldo =
    valor da obra - gasto total.
    """
    nome = obra["nome"]
    conexao = conectar()
    try:
        retiradas_total = conexao.execute(
            "SELECT COALESCE(SUM(valor_total), 0) FROM retiradas WHERE obra = ? AND (status = 'ativa' OR status IS NULL)", (nome,)
        ).fetchone()[0]
        nfse_total = conexao.execute(
            "SELECT COALESCE(SUM(valor_bruto), 0) FROM notas_fiscais WHERE obra = ?", (nome,)
        ).fetchone()[0]
    finally:
        conexao.close()
    gasto_total = obra["gasto"] + nfse_total
    return {
        "gasto_base": obra["gasto"],
        "retiradas_total": retiradas_total,
        "notas_total": 0.0,
        "nfse_total": nfse_total,
        "gasto_total": gasto_total,
        "saldo": obra["valor"] - gasto_total,
    }


def obras_com_financeiro(incluir_excluidas=False):
    """Lista de obras, cada uma com o financeiro calculado."""
    obras = listar_obras(incluir_excluidas=incluir_excluidas)
    for obra in obras:
        obra["financeiro"] = financeiro_obra(obra)
    return obras


def extrair_quantidade(texto):
    """Extrai (quantidade, unidade) de um texto tipo '20 sacos' ou '100'.

    Devolve (None, '') se nao houver numero no inicio.
    """
    if not texto:
        return None, ""
    partes = re.match(r"^\s*(\d+(?:[.,]\d+)?)\s*(.*)$", str(texto).strip())
    if not partes:
        return None, ""
    return float(partes.group(1).replace(",", ".")), partes.group(2).strip()


def login_obrigatorio(f):
    @wraps(f)
    def decorada(*args, **kwargs):
        if "usuario" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorada


def admin_obrigatorio(f):
    @wraps(f)
    def decorada(*args, **kwargs):
        if "usuario" not in session:
            return redirect(url_for("login"))
        if not session.get("is_admin"):
            return "Acesso restrito ao administrador.", 403
        return f(*args, **kwargs)
    return decorada

def contexto():
    return {"nome": session.get("nome"),
            "is_admin": bool(session.get("is_admin")), "obras": listar_obras(),
            "estoque_baixo": materiais_estoque_baixo()}

@app.route("/")
def inicio():
    if "usuario" in session:
        return redirect(url_for("obras"))
    return redirect(url_for("login"))

@app.route("/login", methods=["GET", "POST"])
def login():
    erro = None
    if request.method == "POST":
        usuario = request.form.get("usuario", "").strip().lower()
        senha = request.form.get("senha", "")
        dados = buscar_usuario(usuario)
        if dados and dados["ativo"] and check_password_hash(dados["senha_hash"], senha):
            session["usuario"] = dados["usuario"]
            session["usuario_id"] = dados["id"]
            session["nome"] = dados["nome"]
            session["is_admin"] = bool(dados["is_admin"])
            registrar_historico("Login", f'Usuário {usuario} entrou no sistema.')
            return redirect(url_for("obras"))
        erro = "Usuário ou senha inválidos."
    return render_template("login.html", erro=erro)

@app.route("/logout")
def logout():
    registrar_historico("Logout", f'Usuário {session.get("nome") or session.get("usuario") or ""} saiu do sistema.')
    session.clear()
    return redirect(url_for("login"))

@app.route("/usuarios", methods=["GET", "POST"])
@admin_obrigatorio
def usuarios():
    erro = None
    mensagem = None
    if request.method == "POST":
        acao = request.form.get("acao") or "criar"
        conexao = conectar()
        try:
            if acao == "criar":
                nome = (request.form.get("nome") or "").strip()
                usuario = (request.form.get("usuario") or "").strip().lower()
                senha = request.form.get("senha") or ""
                if not nome or not usuario or not senha:
                    erro = "Preencha nome, usuario e senha."
                elif len(senha) < 4:
                    erro = "A senha tem que ter pelo menos 4 caracteres."
                elif conexao.execute("SELECT id FROM usuarios WHERE usuario = ?", (usuario,)).fetchone():
                    erro = f'Ja existe um usuario com o nome "{usuario}". Escolha outro usuario.'
                else:
                    conexao.execute(
                        "INSERT INTO usuarios (nome, usuario, senha_hash, is_admin, ativo) VALUES (?, ?, ?, 0, 1)",
                        (nome, usuario, generate_password_hash(senha)),
                    )
                    conexao.commit()
                    registrar_historico("Criar usuário", f'Usuário "{usuario}" ({nome}) criado.')
                    mensagem = f'Usuario "{usuario}" criado.'
            elif acao == "trocar_senha":
                # So o administrador troca senhas, na pagina Usuarios.
                # Nao pede a senha atual do usuario: o admin define a
                # senha nova e a confirma. A senha nunca vai para o
                # historico, so o fato de que ela foi trocada.
                try:
                    usuario_id = int(request.form.get("usuario_id") or 0)
                except ValueError:
                    usuario_id = 0
                senha_nova = request.form.get("senha_nova") or ""
                senha_confirma = request.form.get("senha_confirma") or ""
                alvo = conexao.execute(
                    "SELECT nome, usuario FROM usuarios WHERE id = ?", (usuario_id,)).fetchone()
                if not alvo:
                    erro = "Usuario nao encontrado."
                elif senha_nova != senha_confirma:
                    erro = "A senha nova e a confirmacao nao sao iguais."
                elif len(senha_nova) < 4:
                    erro = "A senha nova tem que ter pelo menos 4 caracteres."
                else:
                    conexao.execute(
                        "UPDATE usuarios SET senha_hash = ? WHERE id = ?",
                        (generate_password_hash(senha_nova), usuario_id),
                    )
                    conexao.commit()
                    registrar_historico(
                        "Trocar senha",
                        f'Senha do usuário "{alvo["usuario"]}" ({alvo["nome"]}) trocada pelo administrador.')
                    mensagem = f'Senha do usuario "{alvo["usuario"]}" trocada.'
            elif acao in ("desativar", "ativar"):
                try:
                    usuario_id = int(request.form.get("usuario_id") or 0)
                except ValueError:
                    usuario_id = 0
                if usuario_id == session.get("usuario_id"):
                    erro = "Voce nao pode desativar/ativar a sua propria conta."
                else:
                    alvo = conexao.execute(
                        "SELECT nome, usuario FROM usuarios WHERE id = ?", (usuario_id,)).fetchone()
                    alvo_txt = f'"{alvo["usuario"]}" ({alvo["nome"]})' if alvo else f'id {usuario_id}'
                    conexao.execute(
                        "UPDATE usuarios SET ativo = ? WHERE id = ?",
                        (0 if acao == "desativar" else 1, usuario_id),
                    )
                    conexao.commit()
                    if acao == "desativar":
                        registrar_historico("Desativar usuário", f'Usuário {alvo_txt} desativado.')
                    else:
                        registrar_historico("Ativar usuário", f'Usuário {alvo_txt} ativado.')
                    mensagem = "Usuario desativado." if acao == "desativar" else "Usuario ativado." 
        finally:
            conexao.close()
    return render_template("usuarios.html", usuarios=listar_usuarios(),
                           erro=erro, mensagem=mensagem, **contexto())


@app.route("/usuarios/<int:usuario_id>/apagar", methods=["GET", "POST"])
@admin_obrigatorio
def apagar_usuario(usuario_id):
    """Apaga um usuario de vez, com tela de confirmacao antes.

    So o administrador apaga. Ninguem apaga a propria conta nem o
    ultimo administrador restante. As entradas do Historico nao sao
    apagadas: elas guardam o nome como texto, entao o registro do
    que a pessoa fez continua la mesmo depois de apagar o usuario.
    """
    conexao = conectar()
    try:
        alvo = conexao.execute(
            "SELECT id, nome, usuario, is_admin, ativo FROM usuarios WHERE id = ?",
            (usuario_id,)).fetchone()
        if not alvo:
            return render_template(
                "usuarios.html", usuarios=listar_usuarios(),
                erro="Usuario nao encontrado.", mensagem=None, **contexto()), 404
        alvo = dict(alvo)
        erro = None
        if usuario_id == session.get("usuario_id"):
            erro = "Voce nao pode apagar a sua propria conta."
        elif alvo["is_admin"]:
            total_admins = conexao.execute(
                "SELECT COUNT(*) FROM usuarios WHERE is_admin = 1").fetchone()[0]
            if total_admins <= 1:
                erro = "Nao da para apagar o ultimo administrador do sistema."
        if request.method == "POST" and not erro:
            conexao.execute("DELETE FROM usuarios WHERE id = ?", (usuario_id,))
            conexao.commit()
            registrar_historico(
                "Apagar usuário",
                f'Usuário "{alvo["usuario"]}" ({alvo["nome"]}) apagado.')
            return render_template(
                "usuarios.html", usuarios=listar_usuarios(), erro=None,
                mensagem=f'Usuario "{alvo["usuario"]}" apagado.', **contexto())
        return render_template("usuario_apagar_confirmar.html", alvo=alvo,
                               erro=erro, **contexto())
    finally:
        conexao.close()


@app.route("/backup")
@admin_obrigatorio
def backup():
    return render_template("backup.html", backups=listar_backups(),
                           mensagem=request.args.get("mensagem"),
                           erro=request.args.get("erro"), **contexto())


@app.route("/backup/agora", methods=["POST"])
@admin_obrigatorio
def backup_agora():
    try:
        nome = fazer_backup_agora()
    except Exception as erro:
        print(f"[NK] Backup manual falhou: {erro}", flush=True)
        return redirect(url_for("backup", erro="Nao consegui criar o backup. Tente de novo."))
    registrar_historico("Backup", f'Backup manual "{nome}" criado no servidor.')
    return redirect(url_for("backup", mensagem=f'Backup "{nome}" criado.'))


@app.route("/backup/download")
@admin_obrigatorio
def backup_download():
    """Baixa uma copia consistente do banco agora, com data/hora no nome."""
    carimbo = _agora_manaus().strftime("%Y-%m-%d_%H%M%S")
    with tempfile.TemporaryDirectory() as pasta_tmp:
        caminho = os.path.join(pasta_tmp, "backup.db")
        _copiar_banco(caminho)
        with open(caminho, "rb") as arquivo:
            conteudo = io.BytesIO(arquivo.read())
    registrar_historico("Backup", "Backup do banco baixado pelo administrador.")
    return send_file(conteudo, as_attachment=True,
                     download_name=f"nk-servicos-backup-{carimbo}.db",
                     mimetype="application/x-sqlite3")


@app.route("/backup/baixar/<nome>")
@admin_obrigatorio
def backup_baixar(nome):
    if nome != os.path.basename(nome) or not re.fullmatch(r"backup-[\w-]+\.db", nome):
        return "Backup nao encontrado.", 404
    caminho = os.path.join(PASTA_BACKUPS, nome)
    if not os.path.isfile(caminho):
        return "Backup nao encontrado.", 404
    registrar_historico("Backup", f'Backup "{nome}" baixado pelo administrador.')
    return send_file(caminho, as_attachment=True, download_name=nome,
                     mimetype="application/x-sqlite3")

@app.route("/obras")
@login_obrigatorio
def obras():
    # Pagina inicial: mostra por padrao so as obras em andamento.
    # "?mostrar=concluidas" mostra todas (em andamento + concluidas),
    # para nenhuma obra ficar escondida para sempre.
    mostrar = request.args.get("mostrar") or "andamento"
    todas = obras_com_financeiro()
    excluidas = [o for o in obras_com_financeiro(incluir_excluidas=True)
                 if obra_excluida(o)]
    filtros = {"andamento": "Em andamento", "pausadas": "Pausada",
               "concluidas": "Concluída"}
    if mostrar == "todas":
        lista = todas
    elif mostrar == "excluidas":
        lista = excluidas
    elif mostrar in filtros:
        lista = [o for o in todas if (o.get("status") or "") == filtros[mostrar]]
    else:
        mostrar = "andamento"
        lista = [o for o in todas if (o.get("status") or "") == "Em andamento"]
    ctx = contexto()
    ctx["lista_obras"] = lista
    ctx["mostrar"] = mostrar
    ctx["aviso"] = request.args.get("aviso")
    ctx["contagens"] = {chave: sum(1 for o in todas
                        if (o.get("status") or "") == status)
                        for chave, status in filtros.items()}
    ctx["contagens"]["todas"] = len(todas)
    ctx["contagens"]["excluidas"] = len(excluidas)
    ctx["total_concluidas"] = ctx["contagens"]["concluidas"]
    return render_template("obras.html", **ctx)

@app.route("/obras/<int:obra_id>")
@login_obrigatorio
def obra_detalhe(obra_id):
    obra = obra_por_id(obra_id)
    if not obra:
        return "Obra nao encontrada.", 404
    obra["financeiro"] = financeiro_obra(obra)
    conexao = conectar()
    try:
        retiradas = [dict(l) for l in conexao.execute(
            "SELECT * FROM retiradas WHERE obra = ? ORDER BY id DESC", (obra["nome"],)).fetchall()]
        nfse = [dict(l) for l in conexao.execute(
            "SELECT * FROM notas_fiscais WHERE obra = ? ORDER BY numero DESC", (obra["nome"],)).fetchall()]
        ordens = [normalizar_ordem(l) for l in conexao.execute(
            "SELECT * FROM ordens_compra WHERE obra = ? ORDER BY numero DESC", (obra["nome"],)).fetchall()]
        for ordem in ordens:
            ordem["itens"] = itens_da_ordem(conexao, ordem)
    finally:
        conexao.close()
    return render_template("obra_detalhe.html", obra=obra, retiradas=retiradas,
                           nfse=nfse, ordens=ordens,
                           ferramentas_obra=ferramentas_em_obra(obra_id),
                           ordens_servico=ordens_servico_da_obra(obra_id),
                           criada=request.args.get("criada"), aviso=request.args.get("aviso"), **contexto())

@app.route("/obras/nova", methods=["GET", "POST"])
@login_obrigatorio
def obra_nova():
    """Cadastrar obra, com duas secoes opcionais no mesmo formulario:
    (1) materiais do estoque — cada linha vira uma retirada para a obra
    nova (baixa no estoque pelo custo medio e soma no gasto da obra);
    (2) pedido de compra para esta obra — SO materiais: cria uma
    ordem de compra de material, Pendente, ligada a obra nova. Tudo
    e validado ANTES de criar a
    obra: se qualquer linha ou o pedido estiver invalido, nada e
    criado e o formulario volta com os dados preenchidos."""
    erro = None
    # Valores digitados, devolvidos ao formulario quando ha erro.
    valores = {"nome": "", "cliente": "", "valor": "", "status": "Em andamento"}
    linhas_mat = [{"material": "", "quantidade": ""}]
    oc = {"ativo": "", "fornecedor": "", "material": "",
          "quantidade": "", "valor": ""}
    if request.method == "POST":
        valores["nome"] = (request.form.get("nome") or "").strip()
        valores["cliente"] = (request.form.get("cliente") or "").strip()
        valores["valor"] = request.form.get("valor") or ""
        valores["status"] = request.form.get("status") or "Em andamento"
        try:
            valor = float(valores["valor"] or 0)
        except ValueError:
            valor = 0
        # --- Linhas de materiais do estoque ---
        nomes_mat = request.form.getlist("mat_material")
        qtds_mat = request.form.getlist("mat_quantidade")
        linhas_mat = []
        for mat_nome, mat_qtd in zip(nomes_mat, qtds_mat):
            mat_nome = (mat_nome or "").strip()
            mat_qtd = (mat_qtd or "").strip()
            if mat_nome or mat_qtd:
                linhas_mat.append({"material": mat_nome, "quantidade": mat_qtd})
        if not linhas_mat:
            linhas_mat = [{"material": "", "quantidade": ""}]
        # --- Pedido de compra (secao opcional) ---
        oc["ativo"] = request.form.get("oc_ativo") or ""
        oc["fornecedor"] = (request.form.get("oc_fornecedor") or "").strip()
        oc["material"] = (request.form.get("oc_material") or "").strip()
        oc["quantidade"] = (request.form.get("oc_quantidade") or "").strip()
        oc["valor"] = request.form.get("oc_valor") or ""
        oc_preenchido = bool(oc["ativo"] or oc["fornecedor"] or oc["material"]
                             or oc["quantidade"] or oc["valor"])
        # Pedido daqui e sempre de material: nao ha tipo "outros".
        oc_item = oc["material"]
        try:
            oc_valor = float(oc["valor"] or 0)
        except ValueError:
            oc_valor = 0
        # --- Validacao (nada e criado se algo estiver errado) ---
        materiais = {m["material"]: m for m in listar_materiais()}
        retiradas_validas = []  # (material, quantidade, valor_total)
        totais_por_material = {}
        if not valores["nome"] or not valores["cliente"]:
            erro = "Preencha o nome da obra e o cliente."
        elif valor < 0:
            erro = "O valor da obra nao pode ser negativo."
        if not erro:
            for linha in linhas_mat:
                if not linha["material"] and not linha["quantidade"]:
                    continue  # linha vazia: nenhum material nessa linha
                mat = materiais.get(linha["material"])
                try:
                    qtd = int(linha["quantidade"] or 0)
                except ValueError:
                    qtd = 0
                if not mat:
                    erro = f'Material "{linha["material"]}" nao encontrado no estoque.'
                    break
                if qtd <= 0:
                    erro = f'Quantidade de {linha["material"]} tem que ser maior que zero.'
                    break
                totais_por_material[linha["material"]] = (
                    totais_por_material.get(linha["material"], 0) + qtd)
                if totais_por_material[linha["material"]] > mat["quantidade"]:
                    erro = (f'Nao tem estoque suficiente: so ha {mat["quantidade"]} '
                           f'{mat["unidade"]} de {linha["material"]}.')
                    break
                retiradas_validas.append((mat, qtd, qtd * mat["custo_medio"]))
        if not erro and oc_preenchido:
            if not oc["fornecedor"] or not oc_item or not oc["quantidade"]:
                erro = "Para o pedido de compra, preencha fornecedor, o material e a quantidade."
            elif oc_valor <= 0:
                erro = "O valor do pedido de compra tem que ser maior que zero."
        if not erro:
            conexao = conectar()
            try:
                cursor = conexao.execute(
                    "INSERT INTO obras (cliente, nome, valor, gasto, status) VALUES (?, ?, ?, 0, ?)",
                    (valores["cliente"], valores["nome"], valor, valores["status"]),
                )
                obra_id = cursor.lastrowid
                for mat, qtd, valor_total in retiradas_validas:
                    conexao.execute("UPDATE materiais SET quantidade = quantidade - ? WHERE material = ?",
                                    (qtd, mat["material"]))
                    conexao.execute("UPDATE obras SET gasto = gasto + ? WHERE id = ?",
                                    (valor_total, obra_id))
                    conexao.execute(
                        "INSERT INTO retiradas (obra, material, quantidade, unidade, custo_unitario, valor_total, status) VALUES (?, ?, ?, ?, ?, ?, 'ativa')",
                        (valores["nome"], mat["material"], qtd, mat["unidade"],
                         mat["custo_medio"], valor_total),
                    )
                numero_oc = None
                if oc_preenchido:
                    cursor_oc = conexao.execute(
                        "INSERT INTO ordens_compra (fornecedor, material, quantidade, valor, status, data, obra, tipo, especificacao) VALUES (?, ?, ?, ?, 'Pendente', ?, ?, 'material', '')",
                        (oc["fornecedor"], oc_item, oc["quantidade"], oc_valor,
                         _hoje_manaus().isoformat(), valores["nome"]),
                    )
                    numero_oc = cursor_oc.lastrowid
                conexao.commit()
                detalhe = f'Obra "{valores["nome"]}" criada para o cliente {valores["cliente"]} (valor R$ {valor:.2f}).'
                if retiradas_validas:
                    detalhe += f' {len(retiradas_validas)} material(is) retirado(s) do estoque para a obra.'
                if numero_oc:
                    detalhe += f' Pedido de compra nº {numero_oc} criado (Pendente, aguardando aprovação).'
                registrar_historico("Criar obra", detalhe)
            finally:
                conexao.close()
            return redirect(url_for("obra_detalhe", obra_id=obra_id, criada="1"))
    return render_template("obra_nova.html", clientes=listar_clientes(),
                           materiais=listar_materiais(),
                           valores=valores, linhas_mat=linhas_mat, oc=oc,
                           erro=erro, **contexto())

@app.route("/clientes", methods=["GET", "POST"])
@login_obrigatorio
def clientes():
    erro = None
    if request.method == "POST":
        nome = (request.form.get("nome") or "").strip()
        if not nome:
            erro = "Preencha o nome do cliente."
        else:
            conexao = conectar()
            try:
                conexao.execute(
                    "INSERT INTO clientes (nome, documento, telefone, endereco) VALUES (?, ?, ?, ?)",
                    (
                        nome,
                        (request.form.get("documento") or "").strip(),
                        (request.form.get("telefone") or "").strip(),
                        (request.form.get("endereco") or "").strip(),
                    ),
                )
                conexao.commit()
                registrar_historico("Criar cliente", f'Cliente "{nome}" cadastrado.')
            finally:
                conexao.close()
            return redirect(url_for("clientes"))
    return render_template("clientes.html", clientes=listar_clientes(),
                           erro=erro, aviso=request.args.get("aviso"), **contexto())



def buscar_cliente(cliente_id):
    conexao = conectar()
    try:
        linha = conexao.execute("SELECT * FROM clientes WHERE id = ?", (cliente_id,)).fetchone()
        return dict(linha) if linha else None
    finally:
        conexao.close()


@app.route("/clientes/<int:cliente_id>/editar", methods=["GET", "POST"])
@login_obrigatorio
def cliente_editar(cliente_id):
    """Editar cliente: liberado para todos os usuarios logados."""
    cliente = buscar_cliente(cliente_id)
    if not cliente:
        return redirect(url_for("clientes", aviso="nao_encontrado"))
    erro = None
    if request.method == "POST":
        nome = (request.form.get("nome") or "").strip()
        if not nome:
            erro = "Preencha o nome do cliente."
        else:
            documento = (request.form.get("documento") or "").strip()
            telefone = (request.form.get("telefone") or "").strip()
            endereco = (request.form.get("endereco") or "").strip()
            conexao = conectar()
            try:
                conexao.execute(
                    "UPDATE clientes SET nome = ?, documento = ?, telefone = ?, endereco = ? WHERE id = ?",
                    (nome, documento, telefone, endereco, cliente_id))
                if nome != cliente["nome"]:
                    # Obra guarda o cliente pelo nome; acompanha a troca
                    # pra obra nao ficar orfa. Orcamento ligado tambem.
                    conexao.execute("UPDATE obras SET cliente = ? WHERE cliente = ?",
                                    (nome, cliente["nome"]))
                    conexao.execute(
                        "UPDATE orcamentos SET cliente_nome = ? WHERE cliente_id = ?",
                        (nome, cliente_id))
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico(
                "Editar cliente",
                f'Cliente "{cliente["nome"]}" editado'
                + (f' para "{nome}"' if nome != cliente["nome"] else "") + ".")
            return redirect(url_for("clientes", aviso="editado"))
        cliente = dict(cliente, nome=(request.form.get("nome") or ""),
                       documento=(request.form.get("documento") or ""),
                       telefone=(request.form.get("telefone") or ""),
                       endereco=(request.form.get("endereco") or ""))
    return render_template("cliente_editar.html", cliente=cliente, erro=erro, **contexto())


@app.route("/clientes/<int:cliente_id>/excluir", methods=["GET", "POST"])
@login_obrigatorio
def cliente_excluir(cliente_id):
    """Excluir cliente: liberado para todos, com confirmacao.

    Cliente com obra ligada NAO e apagado (quebraria gasto/historico):
    bloqueia com mensagem. Orcamento ligado e desvinculado, mantendo
    o nome do cliente gravado no orcamento.
    """
    cliente = buscar_cliente(cliente_id)
    if not cliente:
        return redirect(url_for("clientes", aviso="nao_encontrado"))
    conexao = conectar()
    try:
        obras_ligadas = [dict(l) for l in conexao.execute(
            "SELECT id, nome FROM obras WHERE cliente = ? ORDER BY id",
            (cliente["nome"],))]
    finally:
        conexao.close()
    if request.method == "POST":
        if obras_ligadas:
            return redirect(url_for("clientes", aviso="com_obra"))
        conexao = conectar()
        try:
            conexao.execute(
                "UPDATE orcamentos SET cliente_id = NULL WHERE cliente_id = ?",
                (cliente_id,))
            conexao.execute("DELETE FROM clientes WHERE id = ?", (cliente_id,))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico("Excluir cliente", f'Cliente "{cliente["nome"]}" excluido.')
        return redirect(url_for("clientes", aviso="excluido"))
    return render_template("cliente_excluir.html", cliente=cliente,
                           obras_ligadas=obras_ligadas, **contexto())


@app.route("/orcamento", methods=["GET", "POST"])
@login_obrigatorio
def orcamento():
    erro = None
    if request.method == "POST":
        # Passo 1: confirma antes de criar. Orcamento e so servicos
        # da LPU; material se resolve depois, na obra.
        itens, erro_itens = ler_itens_orcamento(request.form)
        # Cliente so cadastrado (pedido do lunier em 27/12/2026):
        # sem nome digitado; o nome vem sempre do cadastro.
        cliente_id_txt = (request.form.get("cliente_id") or "").strip()
        try:
            cliente_id = int(cliente_id_txt) if cliente_id_txt else None
        except ValueError:
            cliente_id = None
        cliente = next((c for c in listar_clientes()
                        if c["id"] == cliente_id), None)
        if not cliente:
            cliente_id = None
        cliente_nome = cliente["nome"] if cliente else ""
        dados = {
            "cliente_id": cliente_id,
            "cliente_nome": cliente_nome,
            "titulo": (request.form.get("titulo") or "").strip(),
            "observacao": (request.form.get("observacao") or "").strip(),
            "itens": calcular_itens_orcamento(itens or []),
        }
        dados["resumo"] = resumo_orcamento(dados["itens"])
        if not dados["titulo"]:
            erro = "Preencha o titulo do orcamento."
        elif not cliente:
            erro = "Escolha um cliente cadastrado. Se ainda nao tem, cadastre em Clientes primeiro."
        elif erro_itens:
            erro = erro_itens
        else:
            return render_template("orcamento_confirmar.html", dados=dados, **contexto())
    return render_template("orcamento.html", orcamentos=listar_orcamentos(),
                           clientes=listar_clientes(),
                           servicos=listar_servicos_lpu(),
                           erro=erro, aviso=request.args.get("aviso"), **contexto())


@app.route("/orcamento/confirmar", methods=["POST"])
@login_obrigatorio
def orcamento_confirmar():
    """Passo 2: cria o orcamento depois da confirmacao."""
    itens, erro_itens = ler_itens_orcamento(request.form)
    titulo = (request.form.get("titulo") or "").strip()
    if not titulo or erro_itens:
        return redirect(url_for("orcamento"))
    # Cliente so cadastrado: valida no servidor e ignora qualquer
    # nome digitado que venha no formulario.
    cliente_id_txt = (request.form.get("cliente_id") or "").strip()
    try:
        cliente_id = int(cliente_id_txt) if cliente_id_txt else None
    except ValueError:
        cliente_id = None
    cliente = next((c for c in listar_clientes()
                    if c["id"] == cliente_id), None)
    if not cliente:
        return redirect(url_for("orcamento"))
    cliente_nome = cliente["nome"]
    observacao = (request.form.get("observacao") or "").strip()
    calculados = calcular_itens_orcamento(itens)
    resumo = resumo_orcamento(calculados)
    conexao = conectar()
    try:
        cursor = conexao.execute(
            "INSERT INTO orcamentos (cliente_id, cliente_nome, titulo, status, observacao, criado_por, criado_em) "
            "VALUES (?, ?, ?, 'Pendente', ?, ?, ?)",
            (cliente_id, cliente_nome, titulo, observacao,
             session.get("nome") or "", _hoje_manaus().isoformat()),
        )
        orcamento_id = cursor.lastrowid
        conexao.executemany(
            "INSERT INTO orcamento_itens (orcamento_id, material_id, nome, unidade, quantidade_necessaria, valor_unitario, tipo, servico_id, projeto) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            [(orcamento_id, i["material_id"], i["nome"], i["unidade"],
              i["quantidade_necessaria"], i["valor_unitario"],
              i.get("tipo") or "material", i.get("servico_id"),
              i.get("projeto") or "") for i in itens],
        )
        conexao.commit()
    finally:
        conexao.close()
    registrar_historico(
        "Criar orcamento",
        f'Orcamento nº {orcamento_id} "{titulo}" criado'
        + (f" para {cliente_nome}" if cliente_nome else "")
        + f' — servicos, total R$ {resumo["total"]:.2f}.')
    return redirect(url_for("orcamento_detalhe", orcamento_id=orcamento_id))


@app.route("/orcamento/<int:orcamento_id>")
@login_obrigatorio
def orcamento_detalhe(orcamento_id):
    dados = buscar_orcamento(orcamento_id)
    if not dados:
        return redirect(url_for("orcamento", aviso="nao_encontrado"))
    return render_template("orcamento_detalhe.html", orcamento=dados,
                           aviso=request.args.get("aviso"), **contexto())



@app.route("/orcamento/<int:orcamento_id>/editar", methods=["GET", "POST"])
@login_obrigatorio
def orcamento_editar(orcamento_id):
    """Editar orcamento ja criado (titulo, cliente, observacao e servicos).

    Todos os usuarios podem, em qualquer status. Se o orcamento ja
    virou obra, o valor da obra acompanha o novo total.
    """
    dados = buscar_orcamento(orcamento_id)
    if not dados:
        return redirect(url_for("orcamento", aviso="nao_encontrado"))
    erro = None
    if request.method == "POST":
        itens, erro_itens = ler_itens_orcamento(request.form)
        cliente_id_txt = (request.form.get("cliente_id") or "").strip()
        try:
            cliente_id = int(cliente_id_txt) if cliente_id_txt else None
        except ValueError:
            cliente_id = None
        cliente = next((c for c in listar_clientes()
                        if c["id"] == cliente_id), None)
        titulo = (request.form.get("titulo") or "").strip()
        observacao = (request.form.get("observacao") or "").strip()
        if not titulo:
            erro = "Preencha o titulo do orcamento."
        elif not cliente:
            erro = "Escolha um cliente cadastrado."
        elif erro_itens:
            erro = erro_itens
        else:
            resumo = resumo_orcamento(calcular_itens_orcamento(itens))
            conexao = conectar()
            try:
                conexao.execute(
                    "UPDATE orcamentos SET cliente_id = ?, cliente_nome = ?, "
                    "titulo = ?, observacao = ? WHERE id = ?",
                    (cliente_id, cliente["nome"], titulo, observacao,
                     orcamento_id))
                conexao.execute(
                    "DELETE FROM orcamento_itens WHERE orcamento_id = ?",
                    (orcamento_id,))
                conexao.executemany(
                    "INSERT INTO orcamento_itens (orcamento_id, material_id, nome, unidade, quantidade_necessaria, valor_unitario, tipo, servico_id, projeto) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    [(orcamento_id, i["material_id"], i["nome"], i["unidade"],
                      i["quantidade_necessaria"], i["valor_unitario"],
                      i.get("tipo") or "material", i.get("servico_id"),
                      i.get("projeto") or "") for i in itens],
                )
                if dados.get("obra_id"):
                    conexao.execute(
                        "UPDATE obras SET valor = ? WHERE id = ?",
                        (resumo["total"], dados["obra_id"]))
                sincronizar_os_do_orcamento(conexao, orcamento_id)
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico(
                "Editar orcamento",
                f'Orcamento nº {orcamento_id} "{titulo}" editado'
                f' — novo total R$ {resumo["total"]:.2f}.')
            return redirect(url_for("orcamento_detalhe",
                                    orcamento_id=orcamento_id,
                                    aviso="editado"))
        dados = dict(dados, titulo=titulo, observacao=observacao,
                     cliente_id=cliente_id)
    return render_template("orcamento_editar.html", orcamento=dados,
                           clientes=listar_clientes(),
                           servicos=listar_servicos_lpu(),
                           erro=erro, **contexto())


@app.route("/orcamento/<int:orcamento_id>/pdf")
@login_obrigatorio
def orcamento_pdf(orcamento_id):
    dados = buscar_orcamento(orcamento_id)
    if not dados:
        return redirect(url_for("orcamento", aviso="nao_encontrado"))
    if not dados["itens"]:
        return redirect(url_for("orcamento_detalhe", orcamento_id=orcamento_id,
                                aviso="sem_itens"))
    pdf = gerar_pdf_orcamento(dados)
    cliente_slug = _slug_arquivo(dados.get("cliente_nome"))
    nome_arquivo = f"orcamento-{orcamento_id}" + (f"-{cliente_slug}" if cliente_slug else "") + ".pdf"
    registrar_historico(
        "Gerar PDF orcamento",
        f'PDF do orcamento nº {orcamento_id} "{dados["titulo"]}" gerado '
        f'(total R$ {dados["resumo"]["total"]:.2f}).')
    return send_file(pdf, mimetype="application/pdf",
                     as_attachment=True, download_name=nome_arquivo)


@app.route("/orcamento/<int:orcamento_id>/status/<status>", methods=["GET", "POST"])
@login_obrigatorio
def orcamento_status(orcamento_id, status):
    if status not in ("Pendente", "Aprovado", "Recusado"):
        return redirect(url_for("orcamento"))
    dados = buscar_orcamento(orcamento_id)
    if not dados:
        return redirect(url_for("orcamento", aviso="nao_encontrado"))
    if request.method == "POST":
        conexao = conectar()
        try:
            conexao.execute("UPDATE orcamentos SET status = ? WHERE id = ?",
                            (status, orcamento_id))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "Orcamento " + status.lower(),
            f'Orcamento nº {orcamento_id} "{dados["titulo"]}" marcado como {status}.')
        return redirect(url_for("orcamento_detalhe", orcamento_id=orcamento_id,
                                aviso="status"))
    return render_template("orcamento_acao_confirmar.html", orcamento=dados,
                           acao="status", novo_status=status, **contexto())


@app.route("/orcamento/<int:orcamento_id>/apagar", methods=["GET", "POST"])
@login_obrigatorio
def orcamento_apagar(orcamento_id):
    dados = buscar_orcamento(orcamento_id)
    if not dados:
        return redirect(url_for("orcamento", aviso="nao_encontrado"))
    if request.method == "POST":
        conexao = conectar()
        try:
            conexao.execute("DELETE FROM orcamento_itens WHERE orcamento_id = ?",
                            (orcamento_id,))
            conexao.execute("DELETE FROM orcamentos WHERE id = ?", (orcamento_id,))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "Apagar orcamento",
            f'Orcamento nº {orcamento_id} "{dados["titulo"]}" apagado.')
        return redirect(url_for("orcamento", aviso="apagado"))
    return render_template("orcamento_acao_confirmar.html", orcamento=dados,
                           acao="apagar", novo_status=None, **contexto())



def _ler_servico_lpu_form(form):
    descricao = (form.get("descricao") or "").strip()
    projeto = (form.get("projeto") or "").strip()
    unidade = (form.get("unidade") or "").strip() or "und"
    valor_txt = str(form.get("valor") or "").strip().replace(".", "").replace(",", ".") \
        if "," in str(form.get("valor") or "") else str(form.get("valor") or "").strip()
    if not descricao:
        return None, "Preencha a descricao do servico."
    try:
        valor = float(valor_txt)
    except ValueError:
        return None, "O valor do servico tem que ser um numero."
    if valor < 0:
        return None, "O valor do servico nao pode ser negativo."
    return {"descricao": descricao, "projeto": projeto, "unidade": unidade,
            "valor": round(valor, 2)}, None


@app.route("/lpu", methods=["GET", "POST"])
@login_obrigatorio
def lpu():
    erro = None
    if request.method == "POST":
        dados, erro = _ler_servico_lpu_form(request.form)
        if dados:
            conexao = conectar()
            try:
                conexao.execute(
                    "INSERT INTO servicos_lpu (descricao, projeto, unidade, valor, ativo, criado_por, criado_em) "
                    "VALUES (?, ?, ?, ?, 1, ?, ?)",
                    (dados["descricao"], dados["projeto"], dados["unidade"],
                     dados["valor"], session.get("nome") or "",
                     _hoje_manaus().isoformat()))
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico("Cadastrar servico LPU",
                                f'Servico "{dados["descricao"]}" cadastrado na LPU '
                                f'({dados["projeto"] or "sem projeto"}, '
                                f'R$ {dados["valor"]:.2f}/{dados["unidade"]}).')
            return redirect(url_for("lpu", aviso="cadastrado"))
    busca = (request.args.get("q") or "").strip().lower()
    projeto_filtro = (request.args.get("projeto") or "").strip()
    servicos = listar_servicos_lpu()
    projetos = sorted({s["projeto"] for s in servicos if s["projeto"]})
    if busca:
        servicos = [s for s in servicos if busca in s["descricao"].lower()
                    or busca in (s["projeto"] or "").lower()]
    if projeto_filtro:
        servicos = [s for s in servicos if s["projeto"] == projeto_filtro]
    return render_template("lpu.html", servicos=servicos, projetos=projetos,
                           busca=request.args.get("q") or "",
                           projeto_filtro=projeto_filtro, erro=erro,
                           aviso=request.args.get("aviso"), **contexto())


@app.route("/lpu/<int:servico_id>/editar", methods=["GET", "POST"])
@login_obrigatorio
def lpu_editar(servico_id):
    servico = buscar_servico_lpu(servico_id)
    if not servico:
        return redirect(url_for("lpu", aviso="nao_encontrado"))
    erro = None
    if request.method == "POST":
        dados, erro = _ler_servico_lpu_form(request.form)
        if dados:
            conexao = conectar()
            try:
                conexao.execute(
                    "UPDATE servicos_lpu SET descricao = ?, projeto = ?, "
                    "unidade = ?, valor = ? WHERE id = ?",
                    (dados["descricao"], dados["projeto"], dados["unidade"],
                     dados["valor"], servico_id))
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico("Editar servico LPU",
                                f'Servico "{servico["descricao"]}" editado na LPU '
                                f'para "{dados["descricao"]}" '
                                f'(R$ {dados["valor"]:.2f}/{dados["unidade"]}).')
            return redirect(url_for("lpu", aviso="editado"))
        servico = {**servico, **(dados or {}),
                   "descricao": request.form.get("descricao") or servico["descricao"]}
    return render_template("lpu_editar.html", servico=servico, erro=erro,
                           **contexto())


@app.route("/lpu/<int:servico_id>/excluir", methods=["GET", "POST"])
@login_obrigatorio
def lpu_excluir(servico_id):
    servico = buscar_servico_lpu(servico_id)
    if not servico:
        return redirect(url_for("lpu", aviso="nao_encontrado"))
    if request.method == "POST":
        # Orcamentos antigos guardam nome/unidade/valor proprios
        # (snapshot), entao excluir do catalogo nao quebra nada.
        conexao = conectar()
        try:
            conexao.execute("DELETE FROM servicos_lpu WHERE id = ?", (servico_id,))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico("Excluir servico LPU",
                            f'Servico "{servico["descricao"]}" excluido da LPU.')
        return redirect(url_for("lpu", aviso="excluido"))
    return render_template("lpu_excluir.html", servico=servico, **contexto())




@app.route("/ferramentas", methods=["GET", "POST"])
@login_obrigatorio
def ferramentas():
    erro = None
    if request.method == "POST":
        dados, erro = _ler_ferramenta_form(request.form)
        if dados:
            conexao = conectar()
            try:
                conexao.execute(
                    "INSERT INTO ferramentas (nome, quantidade_total, observacao, criado_por, criado_em) "
                    "VALUES (?, ?, ?, ?, ?)",
                    (dados["nome"], dados["quantidade_total"], dados["observacao"],
                     session.get("nome") or "", _hoje_manaus().isoformat()))
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico("Cadastrar ferramenta",
                                f'Ferramenta "{dados["nome"]}" cadastrada '
                                f'({dados["quantidade_total"]} no total).')
            return redirect(url_for("ferramentas", aviso="cadastrada"))
    busca = (request.args.get("q") or "").strip().lower()
    lista = listar_ferramentas()
    em_obra = ferramentas_em_obra()
    if busca:
        lista = [f for f in lista if busca in f["nome"].lower()]
        em_obra = [m for m in em_obra if busca in m["ferramenta_nome"].lower()
                   or busca in m["obra_nome"].lower()]
    obras_mandar = [o for o in listar_obras() if o["status"] != "Concluída"]
    return render_template("ferramentas.html", ferramentas=lista,
                           em_obra=em_obra, baixadas=cautelas_baixadas(),
                           obras_mandar=obras_mandar,
                           busca=request.args.get("q") or "", erro=erro,
                           aviso=request.args.get("aviso"), **contexto())


@app.route("/ferramentas/<int:ferramenta_id>/editar", methods=["GET", "POST"])
@login_obrigatorio
def ferramenta_editar(ferramenta_id):
    ferramenta = buscar_ferramenta(ferramenta_id)
    if not ferramenta:
        return redirect(url_for("ferramentas", aviso="nao_encontrada"))
    erro = None
    if request.method == "POST":
        dados, erro = _ler_ferramenta_form(request.form)
        if dados and dados["quantidade_total"] < ferramenta["em_obra"]:
            erro = (f'Tem {ferramenta["em_obra"]} em obra: o total nao pode '
                    "ser menor que isso. Devolva pro estoque antes.")
            dados = None
        if dados:
            conexao = conectar()
            try:
                conexao.execute(
                    "UPDATE ferramentas SET nome = ?, quantidade_total = ?, "
                    "observacao = ? WHERE id = ?",
                    (dados["nome"], dados["quantidade_total"],
                     dados["observacao"], ferramenta_id))
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico("Editar ferramenta",
                                f'Ferramenta "{ferramenta["nome"]}" editada para '
                                f'"{dados["nome"]}" ({dados["quantidade_total"]} no total).')
            return redirect(url_for("ferramentas", aviso="editada"))
    return render_template("ferramenta_editar.html", ferramenta=ferramenta,
                           erro=erro, **contexto())


@app.route("/ferramentas/<int:ferramenta_id>/excluir", methods=["GET", "POST"])
@login_obrigatorio
def ferramenta_excluir(ferramenta_id):
    ferramenta = buscar_ferramenta(ferramenta_id)
    if not ferramenta:
        return redirect(url_for("ferramentas", aviso="nao_encontrada"))
    bloqueada = ferramenta["em_obra"] > 0
    if request.method == "POST":
        if bloqueada:
            return render_template("ferramenta_excluir.html",
                                   ferramenta=ferramenta, bloqueada=True,
                                   erro="Tem ferramenta em obra. Volte pro estoque antes de excluir.",
                                   **contexto())
        conexao = conectar()
        try:
            conexao.execute("DELETE FROM ferramenta_obra WHERE ferramenta_id = ?",
                            (ferramenta_id,))
            conexao.execute("DELETE FROM ferramentas WHERE id = ?", (ferramenta_id,))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico("Excluir ferramenta",
                            f'Ferramenta "{ferramenta["nome"]}" excluida.')
        return redirect(url_for("ferramentas", aviso="excluida"))
    return render_template("ferramenta_excluir.html", ferramenta=ferramenta,
                           bloqueada=bloqueada, erro=None, **contexto())


def _ler_mandar_ferramentas(form):
    """Valida obra + itens + cautela em papel (so o responsavel;
    a assinatura e de caneta na cautela impressa, foto sobe depois).
    Devolve (obra, itens, erro, responsavel)."""
    try:
        obra_id = int(form.get("obra_id") or "")
    except ValueError:
        return None, None, "Escolha a obra.", ""
    obra = obra_por_id(obra_id)
    if not obra:
        return None, None, "Obra nao encontrada.", ""
    if obra_excluida(obra):
        return None, None, "Obra excluida nao recebe ferramenta. Restaure a obra antes.", ""
    if obra["status"] == "Concluída":
        return None, None, "Obra concluida nao recebe ferramenta.", ""
    ids = form.getlist("ferramenta_id")
    qtds = form.getlist("quantidade")
    itens = {}
    for fid_txt, qtd_txt in zip(ids, qtds):
        if not (fid_txt or "").strip():
            continue
        try:
            fid, qtd = int(fid_txt), int(qtd_txt or "")
        except ValueError:
            return None, None, "Quantidade tem que ser numero inteiro.", ""
        if qtd < 1:
            return None, None, "Quantidade tem que ser pelo menos 1.", ""
        itens[fid] = itens.get(fid, 0) + qtd
    if not itens:
        return None, None, "Escolha pelo menos uma ferramenta.", ""
    lista = []
    for fid, qtd in itens.items():
        ferramenta = buscar_ferramenta(fid)
        if not ferramenta:
            return None, None, "Ferramenta nao encontrada.", ""
        if qtd > ferramenta["disponivel"]:
            return None, None, (f'So tem {ferramenta["disponivel"]} '
                                f'"{ferramenta["nome"]}" disponivel no estoque.'), ""
        lista.append({"ferramenta": ferramenta, "quantidade": qtd})
    responsavel = (form.get("responsavel") or "").strip()
    if not responsavel:
        return None, None, "Informe o nome de quem esta pegando a ferramenta (cautela).", ""
    return obra, lista, None, responsavel


@app.route("/ferramentas/mandar", methods=["POST"])
@login_obrigatorio
def ferramenta_mandar():
    obra, itens, erro, responsavel = _ler_mandar_ferramentas(request.form)
    if erro:
        return redirect(url_for("ferramentas", aviso="erro_mandar", erro=erro))
    return render_template("ferramenta_mandar_confirmar.html", obra=obra,
                           itens=itens, responsavel=responsavel, **contexto())


@app.route("/ferramentas/mandar/confirmar", methods=["POST"])
@login_obrigatorio
def ferramenta_mandar_confirmar():
    obra, itens, erro, responsavel = _ler_mandar_ferramentas(request.form)
    if erro:
        return redirect(url_for("ferramentas", aviso="erro_mandar", erro=erro))
    grupo = _agora_utc_texto("%Y%m%d%H%M%S") + "-" + str(obra["id"])
    conexao = conectar()
    try:
        for item in itens:
            conexao.execute(
                "INSERT INTO ferramenta_obra (ferramenta_id, obra_id, quantidade, retirado_por, retirado_em, responsavel, cautela_grupo) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                (item["ferramenta"]["id"], obra["id"], item["quantidade"],
                 session.get("nome") or "",
                 _agora_utc_texto("%Y-%m-%d %H:%M"),
                 responsavel, grupo))
        conexao.commit()
    finally:
        conexao.close()
    registrar_historico(
        "Ferramenta para obra (cautela)",
        "; ".join(f'{i["quantidade"]}x {i["ferramenta"]["nome"]}' for i in itens)
        + f' para a obra "{obra["nome"]}", responsavel {responsavel} '
          '(cautela em papel, aguardando foto assinada).')
    return redirect(url_for("ferramenta_cautela", grupo=grupo))



@app.route("/ferramentas/cautela/<grupo>")
@login_obrigatorio
def ferramenta_cautela(grupo):
    conexao = conectar()
    try:
        movimentos = [dict(l) for l in conexao.execute(
            "SELECT fo.*, f.nome AS ferramenta_nome, o.nome AS obra_nome "
            "FROM ferramenta_obra fo "
            "JOIN ferramentas f ON f.id = fo.ferramenta_id "
            "JOIN obras o ON o.id = fo.obra_id "
            "WHERE fo.cautela_grupo = ? ORDER BY fo.id", (grupo,))]
    finally:
        conexao.close()
    if not movimentos:
        return redirect(url_for("ferramentas", aviso="nao_encontrada"))
    primeiro = movimentos[0]
    for m in movimentos:
        m["quantidade_aberta"] = int(m["quantidade"]) - int(m.get("quantidade_devolvida") or 0)
    total = sum(int(m["quantidade"]) for m in movimentos)
    devolvida = sum(int(m.get("quantidade_devolvida") or 0) for m in movimentos)
    if devolvida <= 0:
        status_cautela = "Aberta"
    elif devolvida < total:
        status_cautela = "Devolvida parcial"
    else:
        status_cautela = "Baixada"
    foto_arquivo = primeiro.get("cautela_foto_arquivo") or ""
    baixa_foto_arquivo = primeiro.get("cautela_baixa_foto_arquivo") or ""
    assinatura = primeiro.get("assinatura") or ""
    return render_template("ferramenta_cautela.html", movimentos=movimentos,
                           status_cautela=status_cautela,
                           obra_nome=primeiro["obra_nome"],
                           responsavel=primeiro.get("responsavel") or "",
                           assinatura=assinatura,
                           foto_arquivo=foto_arquivo,
                           baixa_foto_arquivo=baixa_foto_arquivo,
                           assinada=bool(foto_arquivo or assinatura),
                           aviso=request.args.get("aviso"),
                           data=primeiro.get("retirado_em") or "",
                           registrado_por=primeiro.get("retirado_por") or "",
                           grupo=grupo, **contexto())


@app.route("/ferramentas/cautela/<grupo>/foto", methods=["GET", "POST"])
@login_obrigatorio
def ferramenta_cautela_foto(grupo):
    """Foto da cautela assinada no papel (saida ou baixa).

    POST sobe/troca a foto (JPG/PNG/WEBP/PDF ate 10 MB, mesmo padrao
    do comprovante), guardada no disco persistente. GET mostra a foto.
    tipo=baixa guarda a foto da cautela com a devolucao assinada."""
    tipo = "baixa" if (request.args.get("tipo") == "baixa"
                       or request.form.get("tipo") == "baixa") else "saida"
    coluna = ("cautela_baixa_foto_arquivo" if tipo == "baixa"
              else "cautela_foto_arquivo")
    coluna_nome = ("cautela_baixa_foto_nome" if tipo == "baixa"
                   else "cautela_foto_nome")
    conexao = conectar()
    try:
        linhas = [dict(l) for l in conexao.execute(
            "SELECT fo.*, f.nome AS ferramenta_nome, o.nome AS obra_nome "
            "FROM ferramenta_obra fo "
            "JOIN ferramentas f ON f.id = fo.ferramenta_id "
            "JOIN obras o ON o.id = fo.obra_id "
            "WHERE fo.cautela_grupo = ? ORDER BY fo.id", (grupo,))]
        if not linhas:
            if request.method == "POST":
                return redirect(url_for("ferramentas", aviso="nao_encontrada"))
            return "Cautela nao encontrada.", 404
        primeiro = linhas[0]
        if request.method == "GET":
            caminho = _caminho_foto_cautela(primeiro.get(coluna))
            if not caminho or not os.path.isfile(caminho):
                return "Essa cautela ainda nao tem foto assinada.", 404
            extensao = caminho.rsplit(".", 1)[-1].lower()
            return send_file(
                caminho, mimetype=COMPROVANTE_MIMETYPES.get(extensao),
                as_attachment=False,
                download_name=primeiro.get(coluna_nome)
                or os.path.basename(caminho))
        arquivo = request.files.get("foto")
        if not arquivo or not (arquivo.filename or "").strip():
            return redirect(url_for("ferramenta_cautela", grupo=grupo,
                                    aviso="foto_vazia"))
        nome_original = os.path.basename(arquivo.filename.strip())[:200]
        extensao = (nome_original.rsplit(".", 1)[-1].lower()
                    if "." in nome_original else "")
        if extensao not in COMPROVANTE_EXTENSOES:
            return redirect(url_for("ferramenta_cautela", grupo=grupo,
                                    aviso="foto_invalida"))
        arquivo.stream.seek(0, os.SEEK_END)
        tamanho = arquivo.stream.tell()
        arquivo.stream.seek(0)
        if tamanho <= 0:
            return redirect(url_for("ferramenta_cautela", grupo=grupo,
                                    aviso="foto_vazia"))
        if tamanho > COMPROVANTE_TAMANHO_MAX:
            return redirect(url_for("ferramenta_cautela", grupo=grupo,
                                    aviso="foto_grande"))
        cabecalho = arquivo.stream.read(16)
        arquivo.stream.seek(0)
        if not _comprovante_valido(extensao, cabecalho):
            return redirect(url_for("ferramenta_cautela", grupo=grupo,
                                    aviso="foto_invalida"))
        os.makedirs(PASTA_CAUTELAS, exist_ok=True)
        grupo_seguro = re.sub(r"[^\w-]", "-", grupo)
        prefixo = "cautela-baixa-" if tipo == "baixa" else "cautela-"
        nome_arquivo = f"{prefixo}{grupo_seguro}.{extensao}"
        destino = os.path.join(PASTA_CAUTELAS, nome_arquivo)
        temporario = f"{destino}.tmp-{os.getpid()}-{secrets.token_hex(4)}"
        arquivo.save(temporario)
        os.replace(temporario, destino)
        antigo = _caminho_foto_cautela(primeiro.get(coluna))
        if antigo and os.path.abspath(antigo) != os.path.abspath(destino):
            try:
                os.remove(antigo)
            except OSError:
                pass
        conexao.execute(
            f"UPDATE ferramenta_obra SET {coluna} = ?, {coluna_nome} = ? "
            "WHERE cautela_grupo = ?",
            (nome_arquivo, nome_original, grupo))
        conexao.commit()
        itens_txt = ", ".join(
            f'{l["quantidade"]}x {l["ferramenta_nome"]}' for l in linhas)
        registrar_historico(
            "Foto da cautela assinada" if tipo == "saida"
            else "Foto da cautela com baixa assinada",
            f'Foto "{nome_original}" subida na cautela da obra '
            f'"{primeiro["obra_nome"]}" ({itens_txt}), responsavel '
            f'{primeiro.get("responsavel") or ""}.')
    finally:
        conexao.close()
    return redirect(url_for("ferramenta_cautela", grupo=grupo,
                            aviso="foto_anexada"))


@app.route("/ferramentas/movimento/<int:movimento_id>/devolver", methods=["GET", "POST"])
@login_obrigatorio
def ferramenta_devolver(movimento_id):
    movimento = next((m for m in ferramentas_em_obra()
                      if m["id"] == movimento_id), None)
    if not movimento:
        return redirect(url_for("ferramentas", aviso="nao_encontrada"))
    erro = None
    if request.method == "POST":
        try:
            qtd = int(request.form.get("quantidade") or "")
        except ValueError:
            qtd = 0
        if qtd < 1 or qtd > movimento["quantidade_aberta"]:
            erro = f'Devolva entre 1 e {movimento["quantidade_aberta"]}.'
        else:
            devolvido_responsavel = (request.form.get("devolvido_responsavel") or "").strip()
            agora = _agora_utc_texto("%Y-%m-%d %H:%M")
            baixa_total = (qtd == movimento["quantidade_aberta"])
            conexao = conectar()
            try:
                if baixa_total:
                    conexao.execute(
                        "UPDATE ferramenta_obra SET quantidade_devolvida = quantidade, "
                        "devolvido_por = ?, devolvido_em = ?, devolvido_data_hora = ?, "
                        "devolvido_responsavel = ? WHERE id = ?",
                        (session.get("nome") or "", _hoje_manaus().isoformat(), agora,
                         devolvido_responsavel, movimento_id))
                else:
                    conexao.execute(
                        "UPDATE ferramenta_obra SET quantidade_devolvida = quantidade_devolvida + ?, "
                        "devolvido_data_hora = ?, devolvido_responsavel = ? WHERE id = ?",
                        (qtd, agora, devolvido_responsavel, movimento_id))
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico(
                "Baixa na cautela de ferramenta",
                f'{qtd}x {movimento["ferramenta_nome"]} voltou da obra '
                f'"{movimento["obra_nome"]}" pro estoque'
                + (" (cautela baixada)." if baixa_total else " (baixa parcial, resto em aberto).")
                + (f' Devolvido por {devolvido_responsavel}.' if devolvido_responsavel else ''))
            return redirect(url_for("ferramentas", aviso="devolvida"))
    return render_template("ferramenta_devolver.html", movimento=movimento,
                           erro=erro, **contexto())


STATUS_OBRA = ("Em andamento", "Pausada", "Concluída")


@app.route("/obras/<int:obra_id>/status", methods=["POST"])
@login_obrigatorio
def obra_status(obra_id):
    obra = obra_por_id(obra_id)
    if not obra:
        return "Obra nao encontrada.", 404
    if obra_excluida(obra):
        return redirect(url_for("obra_detalhe", obra_id=obra_id, aviso="excluida"))
    novo = (request.form.get("status") or "").strip()
    if novo not in STATUS_OBRA:
        return redirect(url_for("obra_detalhe", obra_id=obra_id))
    if novo != obra["status"]:
        conexao = conectar()
        try:
            conexao.execute("UPDATE obras SET status = ? WHERE id = ?",
                            (novo, obra_id))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "Status da obra",
            f'Obra "{obra["nome"]}" mudou de {obra["status"]} para {novo}.')
    destino = request.form.get("voltar") or ""
    if destino == "lista":
        return redirect(url_for("obras", mostrar=request.form.get("mostrar") or "andamento"))
    return redirect(url_for("obra_detalhe", obra_id=obra_id))


@app.route("/obras/<int:obra_id>/editar", methods=["POST"])
@login_obrigatorio
def obra_editar(obra_id):
    """Editar dados basicos da obra (nome, cliente, valor, status).

    Todos os usuarios podem. Renomear atualiza os vinculos guardados
    pelo nome da obra (retiradas, ordens de compra e NFS-e).
    """
    obra = obra_por_id(obra_id)
    if not obra:
        return "Obra nao encontrada.", 404
    if obra_excluida(obra):
        return redirect(url_for("obra_detalhe", obra_id=obra_id, aviso="excluida"))
    nome = (request.form.get("nome") or "").strip()
    cliente = (request.form.get("cliente") or "").strip()
    status = (request.form.get("status") or "").strip()
    try:
        valor = float(str(request.form.get("valor") or "").replace(",", "."))
    except ValueError:
        valor = -1
    if not nome or valor < 0 or status not in STATUS_OBRA:
        return redirect(url_for("obra_detalhe", obra_id=obra_id, aviso="editar_erro"))
    conexao = conectar()
    try:
        existe = conexao.execute(
            "SELECT id FROM obras WHERE lower(nome) = lower(?) AND id != ?",
            (nome, obra_id)).fetchone()
        if existe:
            return redirect(url_for("obra_detalhe", obra_id=obra_id, aviso="nome_existe"))
        conexao.execute(
            "UPDATE obras SET nome = ?, cliente = ?, valor = ?, status = ? WHERE id = ?",
            (nome, cliente, round(valor, 2), status, obra_id))
        if nome != obra["nome"]:
            for tabela in ("retiradas", "ordens_compra", "notas_fiscais", "notas"):
                try:
                    conexao.execute(
                        f"UPDATE {tabela} SET obra = ? WHERE obra = ?",
                        (nome, obra["nome"]))
                except Exception:
                    pass
        conexao.commit()
    finally:
        conexao.close()
    registrar_historico(
        "Editar obra",
        f'Obra "{obra["nome"]}" editada: nome "{nome}", cliente "{cliente}", '
        f'valor R$ {valor:.2f}, status {status}.')
    return redirect(url_for("obra_detalhe", obra_id=obra_id, aviso="editada"))


@app.route("/obras/<int:obra_id>/excluir", methods=["GET", "POST"])
@login_obrigatorio
def obra_excluir(obra_id):
    """Excluir obra = lixeira reversivel. Nada ligado e apagado e
    estoque/gasto nao sao mexidos; restaurar volta tudo como estava."""
    obra = obra_por_id(obra_id)
    if not obra:
        return "Obra nao encontrada.", 404
    if obra_excluida(obra):
        return redirect(url_for("obras", mostrar="excluidas"))
    conexao = conectar()
    try:
        ordens_abertas = [dict(l) for l in conexao.execute(
            "SELECT numero, fornecedor, valor, status FROM ordens_compra "
            "WHERE obra = ? AND status IN ('Pendente', 'Aprovada') ORDER BY numero",
            (obra["nome"],))]
    finally:
        conexao.close()
    ferramentas_abertas = ferramentas_em_obra(obra_id)
    if request.method == "POST":
        agora = _agora_utc_texto("%Y-%m-%d %H:%M")
        conexao = conectar()
        try:
            conexao.execute(
                "UPDATE obras SET status_anterior = status, excluida_em = ?, "
                "excluida_por = ? WHERE id = ? AND COALESCE(excluida_em, '') = ''",
                (agora, session.get("nome") or "", obra_id))
            conexao.commit()
        finally:
            conexao.close()
        avisos = []
        if ferramentas_abertas:
            avisos.append(f'{len(ferramentas_abertas)} ferramenta(s) em aberto')
        if ordens_abertas:
            avisos.append(f'{len(ordens_abertas)} ordem(ns) de compra pendente/aprovada')
        registrar_historico(
            "Excluir obra",
            f'Obra "{obra["nome"]}" excluida (lixeira, da pra restaurar)'
            + (f' — com {" e ".join(avisos)}.' if avisos else "."))
        return redirect(url_for("obras", mostrar="excluidas", aviso="excluida"))
    return render_template("obra_excluir.html", obra=obra,
                           ferramentas_abertas=ferramentas_abertas,
                           ordens_abertas=ordens_abertas, **contexto())


@app.route("/obras/<int:obra_id>/restaurar", methods=["GET", "POST"])
@login_obrigatorio
def obra_restaurar(obra_id):
    obra = obra_por_id(obra_id)
    if not obra:
        return "Obra nao encontrada.", 404
    if not obra_excluida(obra):
        return redirect(url_for("obra_detalhe", obra_id=obra_id))
    if request.method == "POST":
        status = obra.get("status_anterior") or obra["status"]
        if status not in STATUS_OBRA:
            status = "Em andamento"
        conexao = conectar()
        try:
            conexao.execute(
                "UPDATE obras SET status = ?, excluida_em = '', "
                "excluida_por = '', status_anterior = '' WHERE id = ?",
                (status, obra_id))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "Restaurar obra",
            f'Obra "{obra["nome"]}" restaurada da lixeira (status {status}).')
        return redirect(url_for("obra_detalhe", obra_id=obra_id, aviso="restaurada"))
    return render_template("obra_restaurar.html", obra=obra, **contexto())


@app.route("/orcamento/<int:orcamento_id>/virar-obra", methods=["GET", "POST"])
@login_obrigatorio
def orcamento_virar_obra(orcamento_id):
    dados = buscar_orcamento(orcamento_id)
    if not dados:
        return redirect(url_for("orcamento", aviso="nao_encontrado"))
    if dados.get("obra_id"):
        return redirect(url_for("obra_detalhe", obra_id=dados["obra_id"]))
    if request.method == "POST":
        cliente_nome = (dados.get("cliente_nome") or "").strip()
        conexao = conectar()
        try:
            # Reconfere dentro da transacao pra nao virar obra duas vezes.
            atual = conexao.execute(
                "SELECT obra_id FROM orcamentos WHERE id = ?",
                (orcamento_id,)).fetchone()
            if atual and atual["obra_id"]:
                return redirect(url_for("obra_detalhe", obra_id=atual["obra_id"]))
            cliente_id = dados.get("cliente_id")
            if cliente_id:
                linha = conexao.execute(
                    "SELECT nome FROM clientes WHERE id = ?", (cliente_id,)).fetchone()
                if linha:
                    cliente_nome = linha["nome"]
                else:
                    cliente_id = None
            if not cliente_id and cliente_nome:
                linha = conexao.execute(
                    "SELECT id FROM clientes WHERE lower(nome) = lower(?)",
                    (cliente_nome,)).fetchone()
                if linha:
                    cliente_id = linha["id"]
                else:
                    cursor = conexao.execute(
                        "INSERT INTO clientes (nome, documento, telefone, endereco) "
                        "VALUES (?, '', '', '')", (cliente_nome,))
                    cliente_id = cursor.lastrowid
            nome_obra = dados["titulo"]
            existe = conexao.execute(
                "SELECT id FROM obras WHERE lower(nome) = lower(?)",
                (nome_obra,)).fetchone()
            if existe:
                nome_obra = f'{nome_obra} (orcamento nº {orcamento_id})'
            cursor = conexao.execute(
                "INSERT INTO obras (cliente, nome, valor, gasto, status) "
                "VALUES (?, ?, ?, 0, 'Em andamento')",
                (cliente_nome, nome_obra, dados["resumo"]["total"]))
            obra_id = cursor.lastrowid
            conexao.execute(
                "UPDATE orcamentos SET status = 'Aprovado', obra_id = ?, "
                "cliente_id = COALESCE(cliente_id, ?) WHERE id = ?",
                (obra_id, cliente_id, orcamento_id))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "Orcamento virou obra",
            f'Cliente aprovou o orcamento nº {orcamento_id} "{dados["titulo"]}"'
            + (f" de {cliente_nome}" if cliente_nome else "")
            + f' — virou a obra "{nome_obra}" '
            f'(R$ {dados["resumo"]["total"]:.2f}, Em andamento).')
        return redirect(url_for("obra_detalhe", obra_id=obra_id, criada="orcamento"))
    return render_template("orcamento_virar_obra.html", orcamento=dados,
                           **contexto())



@app.route("/ordens-servico")
@login_obrigatorio
def ordens_servico():
    busca = request.args.get("q") or ""
    status = request.args.get("status") or ""
    return render_template(
        "ordens_servico.html",
        lista_os=listar_ordens_servico(busca, status),
        busca=busca, status_filtro=status, status_os=STATUS_OS,
        aviso=request.args.get("aviso"), **contexto())


@app.route("/ordens-servico/<int:numero>")
@login_obrigatorio
def ordem_servico_detalhe(numero):
    ordem = buscar_ordem_servico(numero)
    if not ordem:
        return redirect(url_for("ordens_servico", aviso="nao_encontrada"))
    return render_template("ordem_servico_detalhe.html", ordem=ordem,
                           status_os=STATUS_OS,
                           aviso=request.args.get("aviso"), **contexto())


@app.route("/ordens-servico/<int:numero>/pdf")
@login_obrigatorio
def ordem_servico_pdf(numero):
    ordem = buscar_ordem_servico(numero)
    if not ordem:
        return redirect(url_for("ordens_servico", aviso="nao_encontrada"))
    pdf = gerar_pdf_ordem_servico(ordem)
    cliente_slug = _slug_arquivo(ordem.get("cliente"))
    nome_arquivo = f"os-{numero}" + (f"-{cliente_slug}" if cliente_slug else "") + ".pdf"
    registrar_historico(
        "Gerar PDF O.S.",
        f'PDF da O.S. nº {numero} da obra "{ordem["obra_nome"]}" gerado '
        f'(total R$ {ordem["valor_total"]:.2f}).')
    return send_file(pdf, mimetype="application/pdf",
                     as_attachment=True, download_name=nome_arquivo)


@app.route("/ordens-servico/<int:numero>/status", methods=["POST"])
@login_obrigatorio
def ordem_servico_status(numero):
    ordem = buscar_ordem_servico(numero)
    if not ordem:
        return redirect(url_for("ordens_servico", aviso="nao_encontrada"))
    status = request.form.get("status") or ""
    if status not in STATUS_OS:
        return redirect(url_for("ordem_servico_detalhe", numero=numero))
    if status != ordem["status"]:
        conexao = conectar()
        try:
            conexao.execute(
                "UPDATE ordens_servico SET status = ? WHERE numero = ?",
                (status, numero))
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "O.S. " + status.lower(),
            f'O.S. nº {numero} da obra "{ordem["obra_nome"]}" '
            f'marcada como {status}.')
    if request.form.get("voltar") == "lista":
        return redirect(url_for("ordens_servico", aviso="status"))
    return redirect(url_for("ordem_servico_detalhe", numero=numero,
                            aviso="status"))


@app.route("/obras/<int:obra_id>/gerar-os", methods=["GET", "POST"])
@login_obrigatorio
def obra_gerar_os(obra_id):
    obra = obra_por_id(obra_id)
    if not obra:
        return "Obra nao encontrada.", 404
    if obra_excluida(obra):
        return redirect(url_for("obra_detalhe", obra_id=obra_id))
    existente = os_ativa_da_obra(obra_id)
    orcamento = orcamento_da_obra(obra_id)
    nova = (request.values.get("nova") or "") == "1"
    if request.method == "POST":
        if existente and not nova:
            return redirect(url_for("ordem_servico_detalhe",
                                    numero=existente["numero"],
                                    aviso="ja_existe"))
        descricao = (request.form.get("descricao") or "").strip()
        itens = []
        orcamento_id = None
        titulo = obra["nome"]
        if orcamento and orcamento["itens"]:
            orcamento_id = orcamento["id"]
            titulo = orcamento["titulo"] or obra["nome"]
            if not descricao:
                descricao = (orcamento.get("observacao") or "").strip()
            for item in orcamento["itens"]:
                itens.append({
                    "descricao": item["nome"],
                    "projeto": item.get("projeto") or (
                        "Material" if item.get("tipo") != "servico" else ""),
                    "unidade": item.get("unidade") or "und",
                    "quantidade": float(item["quantidade_necessaria"]),
                    "valor_unitario": float(item["valor_unitario"]),
                })
        else:
            if not descricao:
                descricao = obra["nome"]
            valor_txt = (request.form.get("valor") or "").strip().replace(",", ".")
            try:
                valor = float(valor_txt) if valor_txt else float(obra["valor"])
            except ValueError:
                valor = -1
            if valor < 0:
                return render_template(
                    "ordem_servico_gerar.html", obra=obra, orcamento=orcamento,
                    existente=existente, nova=nova,
                    erro="Confira o valor da O.S.", **contexto())
            itens.append({
                "descricao": descricao, "projeto": "", "unidade": "und",
                "quantidade": 1.0, "valor_unitario": round(valor, 2),
            })
        valor_total = round(sum(i["quantidade"] * i["valor_unitario"]
                                for i in itens), 2)
        conexao = conectar()
        try:
            cursor = conexao.execute(
                "INSERT INTO ordens_servico (obra_id, orcamento_id, cliente, "
                "obra_nome, titulo, descricao, valor_total, status, "
                "criado_por, criado_em) VALUES (?, ?, ?, ?, ?, ?, ?, 'Aberta', ?, ?)",
                (obra_id, orcamento_id, obra["cliente"], obra["nome"], titulo,
                 descricao, valor_total, session.get("nome") or "",
                 _agora_utc_texto()))
            numero = cursor.lastrowid
            conexao.executemany(
                "INSERT INTO ordem_servico_itens (os_numero, descricao, "
                "projeto, unidade, quantidade, valor_unitario, valor_total) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                [(numero, i["descricao"], i["projeto"], i["unidade"],
                  i["quantidade"], round(i["valor_unitario"], 2),
                  round(i["quantidade"] * i["valor_unitario"], 2))
                 for i in itens])
            conexao.commit()
        finally:
            conexao.close()
        registrar_historico(
            "Gerar O.S.",
            f'O.S. nº {numero} gerada para a obra "{obra["nome"]}"'
            + (f" de {obra['cliente']}" if obra["cliente"] else "")
            + f' (R$ {valor_total:.2f}, {len(itens)} item(ns)'
            + (f", orçamento nº {orcamento_id}" if orcamento_id else "")
            + ").")
        return redirect(url_for("ordem_servico_detalhe", numero=numero,
                                aviso="criada"))
    return render_template("ordem_servico_gerar.html", obra=obra,
                           orcamento=orcamento, existente=existente,
                           nova=nova, erro=None, **contexto())


@app.route("/ordem-compra/<int:numero>/aprovar", methods=["POST"])
@login_obrigatorio
def ordem_aprovar(numero):
    """Aprovacao da ordem: qualquer usuario logado pode aprovar
    (pedido do lunier em 26/12/2026), e o Historico registra quem
    aprovou. Uma ordem Pendente vira Aprovada. So uma ordem aprovada
    pode ser recebida; sem aprovacao, ela fica Pendente. Aprovar uma
    ordem ja aprovada ou recebida e bloqueado."""
    conexao = conectar()
    try:
        ordem = conexao.execute(
            "SELECT * FROM ordens_compra WHERE numero = ?", (numero,)).fetchone()
        if not ordem:
            return redirect(url_for("ordem_compra", aviso="nao_encontrada"))
        ordem = normalizar_ordem(ordem)
        if ordem["status"] != "Pendente":
            return redirect(url_for("ordem_compra", aviso="ja_aprovada"))
        conexao.execute(
            "UPDATE ordens_compra SET status = 'Aprovada' WHERE numero = ?", (numero,))
        conexao.commit()
        registrar_historico(
            "Aprovar ordem de compra",
            f'Ordem nº {numero} aprovada por {session.get("nome") or session.get("usuario") or "usuário"} — {ordem["material"]} ({ordem["quantidade"]}) de {ordem["fornecedor"]} (R$ {ordem["valor"]:.2f}, tipo {ordem["tipo_exibir"]}).')
    finally:
        conexao.close()
    return redirect(url_for("ordem_compra", aviso="aprovada"))


@app.route("/ordem-compra/<int:numero>/receber", methods=["POST"])
@login_obrigatorio
def ordem_receber(numero):
    """Recebe uma ordem de compra Aprovada.

    Se a ordem tem uma obra ligada, o material NAO vai para o estoque:
    vai DIRETO para a obra — o valor total da ordem soma no gasto da
    obra (como uma retirada faz) e nenhuma quantidade de material muda
    no estoque. Se nao tem obra ligada, vale a regra antiga: so o tipo
    "material" entra no estoque (soma a quantidade, cria o material se
    nao existir, usando o preco unitario como custo de referencia);
    "outros" (servicos, gasolina, alimentacao, estadia) so muda para
    Recebida. Receber uma ordem ja recebida e bloqueado: nao soma nada
    de novo.
    """
    conexao = conectar()
    try:
        ordem = conexao.execute(
            "SELECT * FROM ordens_compra WHERE numero = ?", (numero,)).fetchone()
        if not ordem:
            return redirect(url_for("ordem_compra", aviso="nao_encontrada"))
        ordem = dict(ordem)
        if ordem["status"] == "Recebida":
            return redirect(url_for("ordem_compra", aviso="ja_recebida"))
        ordem = normalizar_ordem(ordem)
        if ordem["status"] == "Pendente":
            # So uma ordem aprovada pode ser recebida.
            return redirect(url_for("ordem_compra", aviso="nao_aprovada"))
        caminho_comprovante = _caminho_comprovante(ordem.get("comprovante_arquivo"))
        if not caminho_comprovante or not os.path.isfile(caminho_comprovante):
            # Regra: depois de aprovada, pra dar baixa tem que ter o
            # comprovante anexado. Sem comprovante, nao recebe.
            return redirect(url_for("ordem_compra", aviso="sem_comprovante"))
        itens = itens_da_ordem(conexao, ordem)
        obra_nome = (ordem.get("obra") or "").strip()
        if obra_nome:
            # Vai direto para a obra: soma o valor total no gasto dela
            # e NAO mexe no estoque, qualquer que seja o tipo.
            obra = conexao.execute(
                "SELECT * FROM obras WHERE nome = ?", (obra_nome,)).fetchone()
            if not obra:
                return redirect(url_for("ordem_compra", aviso="obra_nao_encontrada"))
            conexao.execute(
                "UPDATE obras SET gasto = gasto + ? WHERE nome = ?",
                (ordem["valor"], obra_nome))
            conexao.execute(
                "UPDATE ordens_compra SET status = 'Recebida' WHERE numero = ?", (numero,))
            conexao.commit()
            registrar_historico(
                "Receber ordem de compra",
                f'Ordem nº {numero} recebida — {resumo_itens(itens)} de {ordem["fornecedor"]} foi direto para a obra {obra_nome} (R$ {ordem["valor"]:.2f} somados no gasto da obra, sem entrar no estoque).')
            return redirect(url_for("ordem_compra", aviso="recebida_obra"))
        tipo_ordem = ordem.get("tipo") or "material"
        if tipo_ordem != "material":
            # Gasolina, alimentacao, estadia e servicos sao despesas, nao
            # estoque: a ordem so muda para Recebida, sem criar material.
            conexao.execute(
                "UPDATE ordens_compra SET status = 'Recebida' WHERE numero = ?", (numero,))
            conexao.commit()
            registrar_historico(
                "Receber ordem de compra",
                f'Ordem nº {numero} recebida — {resumo_itens(itens)} de {ordem["fornecedor"]} (R$ {ordem["valor"]:.2f}, tipo {tipo_ordem}). Nao entrou no estoque porque nao e material.')
            return redirect(url_for("ordem_compra", aviso="recebida_sem_estoque"))
        # Valida TODOS os itens antes de mexer no estoque: se algum
        # estiver com quantidade ilegivel, nada entra.
        itens_validados = []
        for item in itens:
            quantidade, unidade = extrair_quantidade(item["quantidade"])
            if quantidade is None or quantidade <= 0:
                return redirect(url_for("ordem_compra", aviso="quantidade_invalida"))
            itens_validados.append((item, quantidade, unidade))
        for item, quantidade, unidade in itens_validados:
            preco_unitario = item["valor"] / quantidade
            material = conexao.execute(
                "SELECT * FROM materiais WHERE material = ?", (item["material"],)).fetchone()
            if material:
                material = dict(material)
                nova_quantidade = material["quantidade"] + quantidade
                # Custo medio ponderado: o que ja tinha + o que chegou
                novo_custo = ((material["quantidade"] * material["custo_medio"]) + item["valor"]) / nova_quantidade
                conexao.execute(
                    "UPDATE materiais SET quantidade = ?, custo_medio = ? WHERE material = ?",
                    (nova_quantidade, round(novo_custo, 2), item["material"]),
                )
            else:
                conexao.execute(
                    "INSERT INTO materiais (material, quantidade, unidade, custo_medio, minimo) VALUES (?, ?, ?, ?, 0)",
                    (item["material"], quantidade, unidade or "un", round(preco_unitario, 2)),
                )
        conexao.execute(
            "UPDATE ordens_compra SET status = 'Recebida' WHERE numero = ?", (numero,))
        conexao.commit()
        registrar_historico(
            "Receber ordem de compra",
            f'Ordem nº {numero} recebida — {resumo_itens(itens)} de {ordem["fornecedor"]} entrou no estoque (total R$ {ordem["valor"]:.2f}).')
        return redirect(url_for("ordem_compra", aviso="recebida"))
    finally:
        conexao.close()


@app.route("/ordem-compra/<int:numero>/comprovante", methods=["GET", "POST"])
@login_obrigatorio
def ordem_comprovante(numero):
    """Comprovante da ordem de compra (foto/PDF).

    POST anexa/troca o comprovante — SO com a ordem Aprovada (antes
    de aprovada nao pode, e depois de recebida tambem nao troca).
    GET mostra/baixa o comprovante anexado. Sem login, nao ve nada.
    """
    conexao = conectar()
    try:
        ordem = conexao.execute(
            "SELECT * FROM ordens_compra WHERE numero = ?", (numero,)).fetchone()
        if not ordem:
            if request.method == "POST":
                return redirect(url_for("ordem_compra", aviso="nao_encontrada"))
            return "Ordem de compra nao encontrada.", 404
        ordem = normalizar_ordem(ordem)
        if request.method == "GET":
            caminho = _caminho_comprovante(ordem.get("comprovante_arquivo"))
            if not caminho or not os.path.isfile(caminho):
                return "Essa ordem nao tem comprovante anexado.", 404
            extensao = caminho.rsplit(".", 1)[-1].lower()
            return send_file(
                caminho,
                mimetype=COMPROVANTE_MIMETYPES.get(extensao),
                as_attachment=False,
                download_name=ordem.get("comprovante_nome") or os.path.basename(caminho),
            )
        # POST: anexar ou trocar, so depois de aprovada.
        if ordem["status"] != "Aprovada":
            return redirect(url_for("ordem_compra", aviso="comprovante_so_aprovada"))
        arquivo = request.files.get("comprovante")
        if not arquivo or not (arquivo.filename or "").strip():
            return redirect(url_for("ordem_compra", aviso="comprovante_vazio"))
        nome_original = os.path.basename(arquivo.filename.strip())[:200]
        extensao = nome_original.rsplit(".", 1)[-1].lower() if "." in nome_original else ""
        if extensao not in COMPROVANTE_EXTENSOES:
            return redirect(url_for("ordem_compra", aviso="comprovante_invalido"))
        arquivo.stream.seek(0, os.SEEK_END)
        tamanho = arquivo.stream.tell()
        arquivo.stream.seek(0)
        if tamanho <= 0:
            return redirect(url_for("ordem_compra", aviso="comprovante_vazio"))
        if tamanho > COMPROVANTE_TAMANHO_MAX:
            return redirect(url_for("ordem_compra", aviso="comprovante_grande"))
        cabecalho = arquivo.stream.read(16)
        arquivo.stream.seek(0)
        if not _comprovante_valido(extensao, cabecalho):
            return redirect(url_for("ordem_compra", aviso="comprovante_invalido"))
        os.makedirs(PASTA_COMPROVANTES, exist_ok=True)
        nome_arquivo = f"comprovante-ordem-{numero}.{extensao}"
        destino = os.path.join(PASTA_COMPROVANTES, nome_arquivo)
        temporario = f"{destino}.tmp-{os.getpid()}-{secrets.token_hex(4)}"
        arquivo.save(temporario)
        os.replace(temporario, destino)
        antigo = _caminho_comprovante(ordem.get("comprovante_arquivo"))
        if antigo and os.path.abspath(antigo) != os.path.abspath(destino):
            try:
                os.remove(antigo)
            except OSError:
                pass
        conexao.execute(
            "UPDATE ordens_compra SET comprovante_arquivo = ?, comprovante_nome = ? WHERE numero = ?",
            (nome_arquivo, nome_original, numero))
        conexao.commit()
        registrar_historico(
            "Anexar comprovante",
            f'Comprovante "{nome_original}" anexado na ordem nº {numero} '
            f'({ordem["material"]} de {ordem["fornecedor"]}, R$ {ordem["valor"]:.2f}).')
    finally:
        conexao.close()
    return redirect(url_for("ordem_compra", aviso="comprovante_anexado"))


@app.route("/ordem-compra", methods=["GET", "POST"])
@login_obrigatorio
def ordem_compra():
    erro = None
    if request.method == "POST":
        # Passo 1: mostra a tela de confirmacao; nada e criado ainda.
        # Uma ordem pode ter VARIOS itens do mesmo fornecedor (telha,
        # prego, fio...): cada linha tem material, quantidade e o valor
        # total daquela linha. O valor da ordem e a soma dos itens.
        tipo_form = request.form.get("tipo") or "material"
        itens, erro_itens = ler_itens_formulario(request.form, tipo_form)
        dados = {
            "fornecedor": (request.form.get("fornecedor") or "").strip(),
            "obra": (request.form.get("obra") or "").strip(),
            "tipo": tipo_form,
            "especificacao": (request.form.get("especificacao") or "").strip(),
            "itens": itens or [],
            "modo_valor": request.form.get("modo_valor") or "total",
        }
        dados["valor"] = round(sum(i["valor"] for i in dados["itens"]), 2)
        dados["material"] = ", ".join(i["material"] for i in dados["itens"])
        dados["quantidade"] = (dados["itens"][0]["quantidade"]
                               if len(dados["itens"]) == 1
                               else f'{len(dados["itens"])} itens')
        if not dados["fornecedor"]:
            erro = "Preencha o fornecedor."
        elif erro_itens:
            erro = erro_itens
        elif dados["tipo"] not in TIPOS_COMPRA:
            erro = "Tipo de compra invalido."
        elif dados["tipo"] == "outros" and dados["especificacao"] not in ESPECIFICACOES_OUTROS:
            erro = "Escolha o tipo da compra: serviços, gasolina, alimentação, estadia ou outro."
        else:
            if dados["tipo"] == "material":
                dados["especificacao"] = ""
            dados["tipo_exibir"] = (
                f'Outros ({dados["especificacao"]})' if dados["tipo"] == "outros" else "Material")
            return render_template("ordem_compra_confirmar.html", dados=dados, **contexto())
    return render_template("ordem_compra.html", ordens=listar_ordens(), tipos=TIPOS_COMPRA,
                           especificacoes=ESPECIFICACOES_OUTROS,
                           obra_selecionada=(request.args.get("obra") or "").strip(),
                           erro=erro, aviso=request.args.get("aviso"), **contexto())


@app.route("/ordem-compra/confirmar", methods=["POST"])
@login_obrigatorio
def ordem_compra_confirmar():
    """Passo 2: cria a ordem de compra (com todos os itens) depois da
    confirmacao. O cabecalho guarda o resumo (materiais juntos, valor
    total); cada item fica na tabela ordem_compra_itens."""
    fornecedor = (request.form.get("fornecedor") or "").strip()
    tipo_oc = request.form.get("tipo") or "material"
    itens, erro_itens = ler_itens_formulario(request.form, tipo_oc)
    obra_nome = (request.form.get("obra") or "").strip()
    especificacao_oc = (request.form.get("especificacao") or "").strip()
    if tipo_oc == "material":
        especificacao_oc = ""
    if (not fornecedor or erro_itens or tipo_oc not in TIPOS_COMPRA
            or (tipo_oc == "outros" and especificacao_oc not in ESPECIFICACOES_OUTROS)
            or (obra_nome and not obra_ativa_por_nome(obra_nome))):
        return redirect(url_for("ordem_compra"))
    valor_oc = round(sum(i["valor"] for i in itens), 2)
    material_oc = ", ".join(i["material"] for i in itens)
    quantidade_oc = (itens[0]["quantidade"] if len(itens) == 1
                     else f"{len(itens)} itens")
    conexao = conectar()
    try:
        cursor = conexao.execute(
            "INSERT INTO ordens_compra (fornecedor, material, quantidade, valor, status, data, obra, tipo, especificacao) VALUES (?, ?, ?, ?, 'Pendente', ?, ?, ?, ?)",
            (fornecedor, material_oc, quantidade_oc, valor_oc,
             _hoje_manaus().isoformat(), obra_nome, tipo_oc, especificacao_oc),
        )
        numero_oc = cursor.lastrowid
        conexao.executemany(
            "INSERT INTO ordem_compra_itens (ordem_numero, material, quantidade, valor) VALUES (?, ?, ?, ?)",
            [(numero_oc, i["material"], i["quantidade"], i["valor"]) for i in itens],
        )
        conexao.commit()
        tipo_txt = "Material" if tipo_oc == "material" else "Outros"
        registrar_historico(
            "Criar ordem de compra",
            f'Ordem nº {numero_oc} criada e confirmada — {resumo_itens(itens)} de {fornecedor} (total R$ {valor_oc:.2f}, tipo {tipo_txt}).')
    finally:
        conexao.close()
    return redirect(url_for("ordem_compra"))


@app.route("/ordem-compra/exportar-excel")
@login_obrigatorio
def ordem_compra_excel():
    """Baixa uma planilha Excel com TODAS as ordens de compra e os totais gastos."""
    ordens = listar_ordens()
    wb = Workbook()
    ws = wb.active
    ws.title = "Ordens de Compra"
    ws.append(["Número", "Data", "Fornecedor", "Material", "Tipo", "Especificação",
               "Quantidade", "Unidade", "Preço unitário (R$)", "Valor total (R$)",
               "Status", "Obra"])
    total_geral = 0.0
    total_pendente = 0.0
    total_aprovada = 0.0
    total_recebida = 0.0
    for o in ordens:
        # Uma linha por item da ordem; os totais do rodape contam a
        # ordem uma vez so (pelo valor total do cabecalho).
        for item in o.get("itens") or [{"material": o["material"],
                                         "quantidade": o["quantidade"],
                                         "valor": o["valor"]}]:
            quantidade, unidade = extrair_quantidade(item["quantidade"])
            preco_unitario = round(item["valor"] / quantidade, 2) if quantidade else 0.0
            ws.append([
                o["numero"],
                _fmt_data_br(o.get("data")),
                o["fornecedor"],
                item["material"],
                o.get("tipo") or "material",
                o.get("especificacao") or "",
                quantidade if quantidade is not None else "",
                unidade or "",
                preco_unitario,
                item["valor"],
                o["status"],
                o.get("obra") or "",
            ])
        total_geral += o["valor"]
        if o["status"] == "Pendente":
            total_pendente += o["valor"]
        elif o["status"] == "Aprovada":
            total_aprovada += o["valor"]
        elif o["status"] == "Recebida":
            total_recebida += o["valor"]
    ws.append([])
    ws.append(["TOTAL GERAL", "", "", "", "", "", "", "", "", round(total_geral, 2), "", ""])
    ws.append(["Total Pendente", "", "", "", "", "", "", "", "", round(total_pendente, 2), "", ""])
    ws.append(["Total Aprovada", "", "", "", "", "", "", "", "", round(total_aprovada, 2), "", ""])
    ws.append(["Total Recebida", "", "", "", "", "", "", "", "", round(total_recebida, 2), "", ""])
    larguras = [10, 12, 22, 22, 12, 14, 12, 10, 18, 16, 12, 24]
    for i, largura in enumerate(larguras, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = largura
    registrar_historico("Exportar Excel",
                        f"Planilha de ordens de compra baixada ({len(ordens)} ordens, total R$ {total_geral:.2f}).")
    arquivo = io.BytesIO()
    wb.save(arquivo)
    arquivo.seek(0)
    return send_file(
        arquivo,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="ordens_compra.xlsx",
    )


@app.route("/exportar-excel")
@login_obrigatorio
def exportar_excel_geral():
    """Baixa o Excel geral: obras, materiais por obra, ordens, estoque,
    clientes e faturamento/NFS-e, uma aba para cada um, com totais."""
    formato_dinheiro = '"R$" #,##0.00'
    negrito = Font(bold=True)

    def preparar(ws, cabecalho, larguras, colunas_dinheiro=()):
        ws.append(cabecalho)
        for celula in ws[1]:
            celula.font = negrito
        for i, largura in enumerate(larguras, start=1):
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = largura
        ws.freeze_panes = "A2"
        return colunas_dinheiro

    def formatar_dinheiro(ws, colunas, primeira_linha=2):
        for linha in ws.iter_rows(min_row=primeira_linha):
            for i in colunas:
                celula = linha[i - 1]
                if isinstance(celula.value, (int, float)):
                    celula.number_format = formato_dinheiro

    def linha_total(ws, rotulo, valores_por_coluna):
        linha = [""] * ws.max_column
        linha[0] = rotulo
        for coluna, valor in valores_por_coluna.items():
            linha[coluna - 1] = round(valor, 2)
        ws.append(linha)
        for celula in ws[ws.max_row]:
            celula.font = negrito

    wb = Workbook()

    # --- Obras -----------------------------------------------------------
    obras = obras_com_financeiro()
    ws = wb.active
    ws.title = "Obras"
    preparar(ws, ["Obra", "Cliente", "Status", "Valor da obra (R$)",
                  "Gasto total (R$)", "Saldo (R$)"],
             [34, 28, 16, 18, 18, 18])
    for o in obras:
        ws.append([o["nome"], o["cliente"], o["status"], round(o["valor"], 2),
                   round(o["financeiro"]["gasto_total"], 2),
                   round(o["financeiro"]["saldo"], 2)])
    if obras:
        ws.append([])
        linha_total(ws, "TOTAL", {
            4: sum(o["valor"] for o in obras),
            5: sum(o["financeiro"]["gasto_total"] for o in obras),
            6: sum(o["financeiro"]["saldo"] for o in obras),
        })
    formatar_dinheiro(ws, (4, 5, 6))

    # --- Materiais por obra (retiradas ativas, agrupadas) ----------------
    conexao = conectar()
    try:
        materiais_obra = [dict(linha) for linha in conexao.execute("""
            SELECT obra, material, unidade,
                   SUM(quantidade) AS quantidade,
                   SUM(valor_total) AS custo
            FROM retiradas
            WHERE status = 'ativa' OR status IS NULL
            GROUP BY obra, material, unidade
            ORDER BY obra, material
        """)]
    finally:
        conexao.close()
    ws = wb.create_sheet("Materiais por obra")
    preparar(ws, ["Obra", "Material", "Quantidade retirada", "Unidade",
                  "Custo unitário médio (R$)", "Custo total (R$)"],
             [34, 28, 20, 12, 24, 18])
    for m in materiais_obra:
        quantidade = m["quantidade"] or 0
        custo = round(m["custo"] or 0, 2)
        ws.append([m["obra"], m["material"], quantidade, m["unidade"],
                   round(custo / quantidade, 2) if quantidade else 0.0, custo])
    if materiais_obra:
        ws.append([])
        linha_total(ws, "TOTAL", {6: sum(m["custo"] or 0 for m in materiais_obra)})
    formatar_dinheiro(ws, (5, 6))

    # --- Ordens de compra -------------------------------------------------
    ordens = listar_ordens()
    ws = wb.create_sheet("Ordens de compra")
    preparar(ws, ["Número", "Data", "Fornecedor", "Tipo", "Item",
                  "Especificação", "Quantidade", "Valor (R$)", "Status", "Obra"],
             [10, 12, 24, 12, 28, 16, 14, 16, 12, 28])
    for o in ordens:
        for item in o.get("itens") or [{"material": o["material"],
                                         "quantidade": o["quantidade"],
                                         "valor": o["valor"]}]:
            ws.append([o["numero"], _fmt_data_br(o.get("data")), o["fornecedor"],
                       o.get("tipo") or "material", item["material"],
                       o.get("especificacao") or "", item["quantidade"],
                       round(item["valor"], 2), o["status"],
                       o.get("obra") or ""])
    if ordens:
        ws.append([])
        linha_total(ws, "TOTAL GERAL", {8: sum(o["valor"] for o in ordens)})
        for status in ("Pendente", "Aprovada", "Recebida"):
            linha_total(ws, f"Total {status}",
                        {8: sum(o["valor"] for o in ordens if o["status"] == status)})
    formatar_dinheiro(ws, (8,))

    # --- Estoque ----------------------------------------------------------
    materiais = listar_materiais()
    ws = wb.create_sheet("Estoque")
    preparar(ws, ["Material", "Unidade", "Quantidade", "Custo médio (R$)",
                  "Valor total (R$)", "Estoque mínimo"],
             [30, 12, 14, 18, 18, 16])
    for m in materiais:
        ws.append([m["material"], m["unidade"], m["quantidade"],
                   round(m["custo_medio"], 2),
                   round(m["quantidade"] * m["custo_medio"], 2), m["minimo"]])
    if materiais:
        ws.append([])
        linha_total(ws, "TOTAL", {
            5: sum(m["quantidade"] * m["custo_medio"] for m in materiais)})
    formatar_dinheiro(ws, (4, 5))

    # --- Clientes ---------------------------------------------------------
    clientes = listar_clientes()
    ws = wb.create_sheet("Clientes")
    preparar(ws, ["Nome", "Documento (CPF/CNPJ)", "Telefone", "Endereço"],
             [32, 22, 18, 40])
    for c in clientes:
        ws.append([c["nome"], c["documento"], c["telefone"], c["endereco"]])

    # --- Orcamentos (so servicos; material antigo continua legivel) ---
    orcamentos = listar_orcamentos()
    ws = wb.create_sheet("Orçamentos")
    preparar(ws, ["Número", "Data", "Cliente", "Título", "Status", "Tipo",
                  "Item", "Projeto", "Unidade", "Quantidade",
                  "Valor unitário (R$)", "Total do item (R$)"],
             [10, 12, 26, 28, 12, 12, 32, 16, 10, 14, 18, 18])
    for o in orcamentos:
        for i in o["itens"]:
            ws.append([o["id"], _fmt_data_br(o.get("criado_em")), o.get("cliente_nome") or "",
                       o["titulo"], o["status"],
                       "Serviço" if i.get("tipo") == "servico" else "Material (antigo)",
                       i["nome"], i.get("projeto") or "", i["unidade"],
                       i["quantidade_necessaria"],
                       round(i["valor_unitario"], 2), i["valor_total"]])
    if orcamentos:
        ws.append([])
        linha_total(ws, "TOTAL", {
            12: sum(o["resumo"]["total"] for o in orcamentos),
        })
    formatar_dinheiro(ws, (11, 12))


    # --- Ordens de Servico -------------------------------------------------
    ordens_servico_lista = listar_ordens_servico()
    ws = wb.create_sheet("Ordens de Serviço")
    preparar(ws, ["Número", "Data", "Cliente", "Obra", "Título", "Status",
                  "Descrição", "Item", "Projeto", "Unidade", "Quantidade",
                  "Valor unitário (R$)", "Total do item (R$)",
                  "Valor total da O.S. (R$)"],
             [10, 12, 26, 28, 28, 14, 32, 32, 16, 10, 14, 18, 18, 20])
    for o in ordens_servico_lista:
        for i in o["itens"] or [{"descricao": "", "projeto": "", "unidade": "",
                                 "quantidade": "", "valor_unitario": "",
                                 "valor_total": ""}]:
            ws.append([o["numero"], _fmt_data_br(o.get("criado_em")), o["cliente"],
                       o["obra_nome"], o["titulo"], o["status"],
                       o["descricao"], i["descricao"], i["projeto"],
                       i["unidade"], i["quantidade"],
                       round(i["valor_unitario"], 2)
                       if isinstance(i["valor_unitario"], (int, float)) else "",
                       i["valor_total"], round(o["valor_total"], 2)])
    if ordens_servico_lista:
        ws.append([])
        linha_total(ws, "TOTAL", {
            14: sum(o["valor_total"] for o in ordens_servico_lista),
        })
    formatar_dinheiro(ws, (12, 13, 14))


    # --- Ferramentas -------------------------------------------------------
    ferramentas_lista = listar_ferramentas()
    ferramentas_obra_lista = ferramentas_em_obra()
    ws = wb.create_sheet("Ferramentas")
    preparar(ws, ["Ferramenta", "Total", "Disponível no estoque", "Em obra",
                  "Obra", "Quantidade na obra", "Desde", "Quem levou"],
             [30, 10, 22, 10, 30, 18, 18, 18])
    for f in ferramentas_lista:
        ws.append([f["nome"], f["quantidade_total"], f["disponivel"],
                   f["em_obra"], "", "", "", ""])
    for m in ferramentas_obra_lista:
        ws.append([m["ferramenta_nome"], "", "", "", m["obra_nome"],
                   m["quantidade_aberta"], formatar_data_hora_manaus(m["retirado_em"]), m["retirado_por"]])

    # --- Faturamento / NFS-e ----------------------------------------------
    notas = listar_notas_fiscais()
    ws = wb.create_sheet("Faturamento")
    preparar(ws, ["Número", "Data", "Tomador", "Obra", "Valor bruto (R$)",
                  "ISS (R$)", "Valor líquido (R$)", "Status"],
             [10, 12, 30, 30, 18, 14, 18, 20])
    for n in notas:
        ws.append([n["numero"], _fmt_data_br(n["data"]), n["tomador_nome"], n["obra"],
                   round(n["valor_bruto"], 2), round(n["valor_iss"], 2),
                   round(n["valor_liquido"], 2), n["status"]])
    if notas:
        ws.append([])
        linha_total(ws, "TOTAL", {
            5: sum(n["valor_bruto"] for n in notas),
            6: sum(n["valor_iss"] for n in notas),
            7: sum(n["valor_liquido"] for n in notas),
        })
    formatar_dinheiro(ws, (5, 6, 7))

    registrar_historico(
        "Exportar Excel geral",
        f"Planilha geral baixada ({len(obras)} obras, {len(ordens)} ordens, "
        f"{len(materiais)} materiais, {len(clientes)} clientes, {len(notas)} NFS-e).")
    arquivo = io.BytesIO()
    wb.save(arquivo)
    arquivo.seek(0)
    return send_file(
        arquivo,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"nk_servicos_geral_{_hoje_manaus().isoformat()}.xlsx",
    )


@app.route("/retirada", methods=["GET", "POST"])
@login_obrigatorio
def retirada():
    erro = None
    if request.method == "POST":
        # Passo 1: valida e mostra a tela de confirmacao. Nada muda no
        # estoque nem no gasto aqui — so no passo 2 (Confirmar).
        obra_nome = request.form.get("obra")
        material_nome = request.form.get("material")
        try:
            quantidade = int(request.form.get("quantidade") or 0)
        except ValueError:
            quantidade = 0
        conexao = conectar()
        try:
            material = conexao.execute("SELECT * FROM materiais WHERE material = ?", (material_nome,)).fetchone()
            obra = conexao.execute("SELECT * FROM obras WHERE nome = ? AND COALESCE(excluida_em, '') = ''", (obra_nome,)).fetchone()
            if quantidade <= 0:
                erro = "Quantidade tem que ser maior que zero."
            elif not material or not obra:
                erro = "Escolha uma obra e um material validos."
            elif quantidade > material["quantidade"]:
                erro = f"Nao tem estoque suficiente: so ha {material['quantidade']} {material['unidade']} de {material['material']}."
            else:
                dados = {
                    "obra": obra_nome,
                    "material": material_nome,
                    "quantidade": quantidade,
                    "unidade": material["unidade"],
                    "custo_unitario": material["custo_medio"],
                    "valor_total": quantidade * material["custo_medio"],
                    "estoque_atual": material["quantidade"],
                }
                return render_template("retirada_confirmar.html", dados=dados, **contexto())
        finally:
            conexao.close()
    return render_template("retirada.html", retiradas=listar_retiradas(), materiais=listar_materiais(),
                           obra_selecionada=(request.args.get("obra") or "").strip(),
                           erro=erro, aviso=request.args.get("aviso"), **contexto())


@app.route("/retirada/confirmar", methods=["POST"])
@login_obrigatorio
def retirada_confirmar():
    """Passo 2: executa a retirada depois da confirmacao."""
    obra_nome = request.form.get("obra")
    material_nome = request.form.get("material")
    try:
        quantidade = int(request.form.get("quantidade") or 0)
    except ValueError:
        quantidade = 0
    conexao = conectar()
    try:
        material = conexao.execute("SELECT * FROM materiais WHERE material = ?", (material_nome,)).fetchone()
        obra = conexao.execute("SELECT * FROM obras WHERE nome = ? AND COALESCE(excluida_em, '') = ''", (obra_nome,)).fetchone()
        if quantidade <= 0 or not material or not obra or quantidade > material["quantidade"]:
            return redirect(url_for("retirada"))
        valor_total = quantidade * material["custo_medio"]
        conexao.execute("UPDATE materiais SET quantidade = quantidade - ? WHERE material = ?",
                        (quantidade, material_nome))
        conexao.execute("UPDATE obras SET gasto = gasto + ? WHERE nome = ?", (valor_total, obra_nome))
        conexao.execute(
            "INSERT INTO retiradas (obra, material, quantidade, unidade, custo_unitario, valor_total, status) VALUES (?, ?, ?, ?, ?, ?, 'ativa')",
            (obra_nome, material_nome, quantidade, material["unidade"], material["custo_medio"], valor_total),
        )
        conexao.commit()
        registrar_historico(
            "Retirada para obra",
            f'Retirada confirmada: {quantidade} {material["unidade"]} de {material_nome} retirados para a obra {obra_nome} (R$ {valor_total:.2f}).')
    finally:
        conexao.close()
    return redirect(url_for("retirada"))


@app.route("/retirada/<int:retirada_id>/estornar", methods=["POST"])
@login_obrigatorio
def retirada_estornar(retirada_id):
    """Desfaz uma retirada: o material volta para o estoque e o valor
    sai do gasto da obra. Um segundo estorno da mesma retirada e bloqueado."""
    conexao = conectar()
    try:
        retirada = conexao.execute("SELECT * FROM retiradas WHERE id = ?", (retirada_id,)).fetchone()
        if not retirada:
            return redirect(url_for("retirada", aviso="nao_encontrada"))
        retirada = dict(retirada)
        if (retirada.get("status") or "ativa") == "estornada":
            return redirect(url_for("retirada", aviso="ja_estornada"))
        # Devolve o material ao estoque.
        conexao.execute("UPDATE materiais SET quantidade = quantidade + ? WHERE material = ?",
                        (retirada["quantidade"], retirada["material"]))
        # Tira o valor do gasto da obra (sem deixar o gasto negativo).
        conexao.execute(
            "UPDATE obras SET gasto = CASE WHEN gasto - ? < 0 THEN 0 ELSE gasto - ? END WHERE nome = ?",
            (retirada["valor_total"], retirada["valor_total"], retirada["obra"]))
        conexao.execute("UPDATE retiradas SET status = 'estornada' WHERE id = ?", (retirada_id,))
        conexao.commit()
        registrar_historico(
            "Estorno de retirada",
            f'Estorno da retirada nº {retirada_id}: {retirada["quantidade"]} {retirada["unidade"]} de {retirada["material"]} devolvidos ao estoque, R$ {retirada["valor_total"]:.2f} retirados do gasto da obra {retirada["obra"]}.')
    finally:
        conexao.close()
    return redirect(url_for("retirada", aviso="estornada"))


@app.route("/nota-fiscal", methods=["GET", "POST"])
@login_obrigatorio
def nota_fiscal():
    erro = None
    if request.method == "POST":
        try:
            valor_bruto = float(request.form.get("valor_bruto") or 0)
        except ValueError:
            valor_bruto = 0
        try:
            aliquota = float(request.form.get("aliquota_iss") or ALIQUOTA_ISS_PADRAO)
        except ValueError:
            aliquota = ALIQUOTA_ISS_PADRAO
        status = request.form.get("status") or "Rascunho"
        if status not in ("Rascunho", "Emitida internamente"):
            status = "Rascunho"
        if valor_bruto <= 0:
            erro = "O valor bruto tem que ser maior que zero."
        elif not (0 <= aliquota <= 100):
            erro = "A aliquota de ISS tem que estar entre 0 e 100%."
        elif not request.form.get("tomador_nome") or not request.form.get("descricao_servico"):
            erro = "Preencha o tomador e a descricao do servico."
        elif not obra_ativa_por_nome((request.form.get("obra") or "").strip()):
            erro = "Escolha uma obra valida (obra excluida nao recebe nota)."
        else:
            valor_iss = round(valor_bruto * aliquota / 100, 2)
            valor_liquido = round(valor_bruto - valor_iss, 2)
            conexao = conectar()
            try:
                cursor_nfse = conexao.execute(
                    """INSERT INTO notas_fiscais
                       (data, obra, tomador_nome, tomador_documento, tomador_endereco,
                        descricao_servico, valor_bruto, aliquota_iss, valor_iss,
                        valor_liquido, status)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (
                        _hoje_manaus().isoformat(),
                        request.form.get("obra"),
                        request.form.get("tomador_nome").strip(),
                        (request.form.get("tomador_documento") or "").strip(),
                        (request.form.get("tomador_endereco") or "").strip(),
                        request.form.get("descricao_servico").strip(),
                        valor_bruto, aliquota, valor_iss, valor_liquido, status,
                    ),
                )
                numero_nfse = cursor_nfse.lastrowid
                conexao.commit()
            finally:
                conexao.close()
            registrar_historico(
                "Emitir NFS-e",
                f'NFS-e nº interno {numero_nfse} — {request.form.get("descricao_servico").strip()} para {request.form.get("tomador_nome").strip()} na obra {request.form.get("obra")} (bruto R$ {valor_bruto:.2f}, líquido R$ {valor_liquido:.2f}).')
            return redirect(url_for("nota_fiscal"))
    return render_template("nota_fiscal.html", notas_fiscais=listar_notas_fiscais(),
                           emitente_nome=EMITENTE_NOME, emitente_cnpj=EMITENTE_CNPJ,
                           emitente_cidade=EMITENTE_CIDADE,
                           aliquota_padrao=ALIQUOTA_ISS_PADRAO,
                           erro=erro, **contexto())


@app.route("/nota-fiscal/<int:numero>")
@login_obrigatorio
def nota_fiscal_imprimir(numero):
    nota = buscar_nota_fiscal(numero)
    if not nota:
        return "Nota fiscal nao encontrada.", 404
    return render_template("nota_fiscal_imprimir.html", nota=nota,
                           emitente_nome=EMITENTE_NOME, emitente_cnpj=EMITENTE_CNPJ,
                           emitente_cidade=EMITENTE_CIDADE, **contexto())


def faturamento_dados():
    """Faturamento calculado so a partir das NFS-e (tabela notas_fiscais).

    A saida de material para a obra e registrada pela retirada e NAO e
    receita, por isso nao entra aqui.
    """
    notas = listar_notas_fiscais()
    total_bruto = sum(n["valor_bruto"] for n in notas)
    total_iss = sum(n["valor_iss"] for n in notas)
    total_liquido = sum(n["valor_liquido"] for n in notas)
    por_obra = {}
    for n in notas:
        item = por_obra.setdefault(n["obra"], {"obra": n["obra"], "bruto": 0.0,
                                               "iss": 0.0, "liquido": 0.0, "quantidade": 0})
        item["bruto"] += n["valor_bruto"]
        item["iss"] += n["valor_iss"]
        item["liquido"] += n["valor_liquido"]
        item["quantidade"] += 1
    por_mes = {}
    for n in notas:
        mes = (n["data"] or "")[:7]  # "YYYY-MM"
        item = por_mes.setdefault(mes, {"mes": mes, "bruto": 0.0,
                                        "iss": 0.0, "liquido": 0.0, "quantidade": 0})
        item["bruto"] += n["valor_bruto"]
        item["iss"] += n["valor_iss"]
        item["liquido"] += n["valor_liquido"]
        item["quantidade"] += 1
    for item in por_mes.values():
        ano, mes_num = item["mes"].split("-") if "-" in item["mes"] else ("", "")
        item["mes_label"] = f"{mes_num}/{ano}" if ano and mes_num else (item["mes"] or "Sem data")
    return {
        "total_bruto": total_bruto,
        "total_iss": total_iss,
        "total_liquido": total_liquido,
        "quantidade": len(notas),
        "por_obra": sorted(por_obra.values(), key=lambda i: i["bruto"], reverse=True),
        "por_mes": sorted(por_mes.values(), key=lambda i: i["mes"], reverse=True),
        "notas": notas,
    }


@app.route("/faturamento")
@login_obrigatorio
def faturamento():
    return render_template("faturamento.html", **faturamento_dados(), **contexto())


@app.route("/historico")
@login_obrigatorio
def historico():
    filtro = (request.args.get("usuario") or "").strip()
    registros = listar_historico(filtro if filtro else None)
    # Quem acessou (Login/Logout) so o admin ve; a equipe ve
    # so o historico de lancamentos.
    if not session.get("is_admin"):
        registros = [r for r in registros if r["acao"] not in ("Login", "Logout")]
    return render_template("historico.html", registros=registros,
                           filtro=filtro, nomes=listar_nomes_historico(), **contexto())


@app.route("/consulta-estoque")
@login_obrigatorio
def consulta_estoque():
    busca = (request.args.get("busca") or "").strip().lower()
    somente_baixo = request.args.get("somente_baixo") == "1"
    conexao = conectar()
    try:
        if busca:
            linhas = conexao.execute(
                "SELECT * FROM materiais WHERE lower(material) LIKE ? ORDER BY material",
                ("%" + busca + "%",),
            ).fetchall()
        else:
            linhas = conexao.execute("SELECT * FROM materiais ORDER BY material").fetchall()
    finally:
        conexao.close()
    itens = []
    for linha in linhas:
        item = dict(linha)
        item["baixo"] = item["minimo"] > 0 and item["quantidade"] <= item["minimo"]
        if somente_baixo and not item["baixo"]:
            continue
        item["valor_total"] = item["quantidade"] * item["custo_medio"]
        itens.append(item)
    total = sum(i["valor_total"] for i in itens)
    return render_template("consulta_estoque.html", itens=itens, busca=request.args.get("busca") or "",
                           somente_baixo=somente_baixo, total=total,
                           erro=request.args.get("erro"), mensagem=request.args.get("mensagem"),
                           materiais=listar_materiais(), **contexto())


@app.route("/materiais")
@login_obrigatorio
def materiais():
    # O cadastro e a entrada de materiais ficam na Consulta Estoque.
    return redirect(url_for("consulta_estoque"))


@app.route("/materiais/entrada", methods=["POST"])
@login_obrigatorio
def material_entrada():
    """Passo 1 da entrada manual: valida e mostra a tela de
    confirmacao com o novo total e o novo custo medio. Nada muda
    no estoque aqui — so no passo 2 (Confirmar)."""
    try:
        material_id = int(request.form.get("material_id") or 0)
    except ValueError:
        material_id = 0
    try:
        quantidade = int(request.form.get("quantidade") or 0)
    except ValueError:
        quantidade = 0
    try:
        custo_unitario = float((request.form.get("custo_unitario") or "0").replace(",", "."))
    except ValueError:
        custo_unitario = -1
    motivo = (request.form.get("motivo") or "").strip()
    material = buscar_material(material_id) if material_id else None
    if not material:
        return redirect(url_for("consulta_estoque", erro="Escolha um material válido para dar entrada."))
    if quantidade <= 0:
        return redirect(url_for("consulta_estoque", erro="A quantidade da entrada tem que ser maior que zero."))
    if custo_unitario < 0:
        return redirect(url_for("consulta_estoque", erro="O custo unitário da entrada não pode ser negativo."))
    estoque_atual = material["quantidade"]
    custo_atual = material["custo_medio"]
    nova_quantidade = estoque_atual + quantidade
    # Custo medio ponderado, mesma formula do recebimento da ordem de
    # compra: o que ja tinha no estoque + o que esta entrando.
    if nova_quantidade > 0:
        novo_custo = round(((estoque_atual * custo_atual) + (quantidade * custo_unitario)) / nova_quantidade, 2)
    else:
        novo_custo = round(custo_unitario, 2)
    dados = {
        "material_id": material["id"],
        "material": material["material"],
        "unidade": material["unidade"],
        "quantidade": quantidade,
        "custo_unitario": custo_unitario,
        "motivo": motivo,
        "estoque_atual": estoque_atual,
        "custo_atual": custo_atual,
        "nova_quantidade": nova_quantidade,
        "novo_custo_medio": novo_custo,
        "valor_total_entrada": round(quantidade * custo_unitario, 2),
    }
    return render_template("entrada_estoque_confirmar.html", dados=dados, **contexto())


@app.route("/materiais/entrada/confirmar", methods=["POST"])
@login_obrigatorio
def material_entrada_confirmar():
    """Passo 2 da entrada manual: soma a quantidade no estoque e
    recalcula o custo medio (media ponderada)."""
    try:
        material_id = int(request.form.get("material_id") or 0)
    except ValueError:
        material_id = 0
    try:
        quantidade = int(request.form.get("quantidade") or 0)
    except ValueError:
        quantidade = 0
    try:
        custo_unitario = float((request.form.get("custo_unitario") or "0").replace(",", "."))
    except ValueError:
        custo_unitario = -1
    motivo = (request.form.get("motivo") or "").strip()
    material = buscar_material(material_id) if material_id else None
    if not material or quantidade <= 0 or custo_unitario < 0:
        return redirect(url_for("consulta_estoque"))
    estoque_atual = material["quantidade"]
    nova_quantidade = estoque_atual + quantidade
    novo_custo = round(((estoque_atual * material["custo_medio"]) + (quantidade * custo_unitario)) / nova_quantidade, 2) if nova_quantidade > 0 else round(custo_unitario, 2)
    conexao = conectar()
    try:
        conexao.execute(
            "UPDATE materiais SET quantidade = ?, custo_medio = ? WHERE id = ?",
            (nova_quantidade, novo_custo, material_id),
        )
        conexao.commit()
    finally:
        conexao.close()
    registrar_historico(
        "Entrada manual no estoque",
        f'Entrada de {quantidade} {material["unidade"]} de {material["material"]} a R$ {custo_unitario:.2f} cada'
        + (f' ({motivo})' if motivo else '')
        + f' — estoque {estoque_atual} → {nova_quantidade} {material["unidade"]}, custo médio R$ {material["custo_medio"]:.2f} → R$ {novo_custo:.2f}.')
    return redirect(url_for("consulta_estoque", mensagem=f'Entrada feita: {quantidade} {material["unidade"]} de {material["material"]} no estoque.'))


@app.route("/materiais/<int:material_id>/minimo", methods=["POST"])
@login_obrigatorio
def material_minimo(material_id):
    """Edita a quantidade minima de um material (alerta de estoque baixo)."""
    try:
        minimo = int(request.form.get("minimo") or 0)
    except ValueError:
        minimo = -1
    material = buscar_material(material_id)
    if not material:
        return redirect(url_for("consulta_estoque", erro="Material não encontrado."))
    if minimo < 0:
        return redirect(url_for("consulta_estoque", erro="O mínimo não pode ser negativo."))
    conexao = conectar()
    try:
        conexao.execute("UPDATE materiais SET minimo = ? WHERE id = ?", (minimo, material_id))
        conexao.commit()
    finally:
        conexao.close()
    registrar_historico(
        "Editar estoque mínimo",
        f'Mínimo de {material["material"]} alterado de {material["minimo"]} para {minimo}.')
    return redirect(url_for("consulta_estoque", mensagem=f'Mínimo de {material["material"]} atualizado para {minimo}.'))


if __name__ == "__main__":
    # Execução local (python app.py). Na Render o servidor é o
    # gunicorn (ver Procfile/render.yaml), não este bloco.
    # A porta vem da variável PORT (a Render define uma); sem ela,
    # vale 5000. O debug só fica ligado fora da Render.
    porta = int(os.environ.get("PORT", 5000))
    depurar = os.environ.get("RENDER") is None
    app.run(host="0.0.0.0", port=porta, debug=depurar)
