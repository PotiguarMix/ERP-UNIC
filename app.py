"""
UnicCar - Sistema de Gestão Financeira
======================================
Plataforma multiusuário de gestão financeira para UnicCar Locadora de Veículos.
"""
import os
import io
import json
import shutil
import hashlib
import unicodedata
from datetime import datetime, date, timedelta
from functools import wraps

from flask import (
    Flask, render_template, request, redirect, url_for, flash,
    jsonify, send_file, session, abort, g
)
from flask_sqlalchemy import SQLAlchemy
from flask_login import (
    LoginManager, UserMixin, login_user, logout_user,
    login_required, current_user
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from sqlalchemy import func, or_, and_, text
from openpyxl import load_workbook, Workbook

from reportlab.lib import colors as rl_colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage
)

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
INSTANCE_DIR = os.path.join(BASE_DIR, "instance")
BACKUP_DIR = os.path.join(BASE_DIR, "backups")
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
LOGO_PATH = os.path.join(BASE_DIR, "static", "img", "logo.png")
os.makedirs(INSTANCE_DIR, exist_ok=True)
os.makedirs(BACKUP_DIR, exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)

DB_PATH = os.path.join(INSTANCE_DIR, "uniccar.db")

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "uniccar-dev-secret-change-me")
app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get(
    "DATABASE_URL", f"sqlite:///{DB_PATH}"
)
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 32 * 1024 * 1024

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Faça login para continuar."

MESES_PT = ["", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
            "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]

# ---------------------------------------------------------------------------
# Models
# ---------------------------------------------------------------------------
PERFIS = ["administrador", "financeiro", "operador", "consulta"]

PERMISSOES_PADRAO = {
    "administrador": {"all": True},
    "financeiro": {
        "ver_dashboard": True, "importar": True, "exportar": True,
        "criar": True, "editar": True, "excluir": True,
        "baixar": True, "reabrir": True, "auditoria": True, "backup": True,
        "receita": True,
    },
    "operador": {
        "ver_dashboard": True, "criar": True, "editar": True,
        "baixar": True, "exportar": True, "receita": True,
    },
    "consulta": {"ver_dashboard": True, "exportar": True},
}


class Empresa(db.Model):
    __tablename__ = "empresas"
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(120), unique=True, nullable=False)
    cnpj = db.Column(db.String(20))
    ativa = db.Column(db.Boolean, default=True)
    criada_em = db.Column(db.DateTime, default=datetime.utcnow)


class User(db.Model, UserMixin):
    __tablename__ = "usuarios"
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    nome = db.Column(db.String(120))
    email = db.Column(db.String(120))
    senha_hash = db.Column(db.String(256), nullable=False)
    perfil = db.Column(db.String(30), default="operador")
    ativo = db.Column(db.Boolean, default=True)
    bloqueado = db.Column(db.Boolean, default=False)
    permissoes_json = db.Column(db.Text)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    ultimo_login = db.Column(db.DateTime)

    def set_senha(self, senha):
        self.senha_hash = generate_password_hash(senha)

    def check_senha(self, senha):
        return check_password_hash(self.senha_hash, senha)

    def permissoes(self):
        if self.perfil == "administrador":
            return {"all": True}
        if self.permissoes_json:
            try:
                return json.loads(self.permissoes_json)
            except Exception:
                pass
        return PERMISSOES_PADRAO.get(self.perfil, {})

    def pode(self, acao):
        p = self.permissoes()
        return p.get("all") or p.get(acao, False)


class Titulo(db.Model):
    __tablename__ = "titulos"
    id = db.Column(db.Integer, primary_key=True)
    empresa_id = db.Column(db.Integer, db.ForeignKey("empresas.id"), default=1)
    chave = db.Column(db.String(64), unique=True, index=True)
    tipo = db.Column(db.String(50))
    placa = db.Column(db.String(20), index=True)
    categoria = db.Column(db.String(80), index=True)
    fornecedor = db.Column(db.String(200), index=True)
    documento = db.Column(db.String(50))
    descricao = db.Column(db.Text)
    valor = db.Column(db.Float, default=0.0)
    valor_total = db.Column(db.Float)
    parcela = db.Column(db.String(20))
    parcela_grupo = db.Column(db.String(40), index=True)
    cond_pgto = db.Column(db.String(50))
    forma_pgto = db.Column(db.String(50))
    emissao = db.Column(db.Date)
    vencimento = db.Column(db.Date, index=True)
    pago = db.Column(db.Boolean, default=False, index=True)
    data_pagamento = db.Column(db.Date)
    pago_por_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"))
    observacoes = db.Column(db.Text)
    origem = db.Column(db.String(30), default="manual")
    recorrente_id = db.Column(db.Integer, db.ForeignKey("recorrentes.id"))
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    pago_por = db.relationship("User", foreign_keys=[pago_por_id])

    @property
    def status(self):
        if self.pago:
            return "pago"
        if self.vencimento and self.vencimento < date.today():
            return "vencido"
        return "aberto"


class Recorrente(db.Model):
    __tablename__ = "recorrentes"
    id = db.Column(db.Integer, primary_key=True)
    empresa_id = db.Column(db.Integer, db.ForeignKey("empresas.id"), default=1)
    descricao = db.Column(db.String(200), nullable=False)
    fornecedor = db.Column(db.String(200))
    categoria = db.Column(db.String(80))
    placa = db.Column(db.String(20))
    valor = db.Column(db.Float, default=0.0)
    periodicidade = db.Column(db.String(20))
    proximo_vencimento = db.Column(db.Date)
    ativo = db.Column(db.Boolean, default=True)
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


class Receita(db.Model):
    """Receita mensal por veículo (placa) — usada para apurar lucro/prejuízo."""
    __tablename__ = "receitas"
    id = db.Column(db.Integer, primary_key=True)
    placa = db.Column(db.String(20), index=True, nullable=False)
    ano = db.Column(db.Integer, index=True, nullable=False)
    mes = db.Column(db.Integer, index=True, nullable=False)
    valor = db.Column(db.Float, default=0.0)
    descricao = db.Column(db.String(255))
    criado_por_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"))
    criado_por_nome = db.Column(db.String(120))
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)
    atualizado_em = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    __table_args__ = (
        db.UniqueConstraint("placa", "ano", "mes", name="uq_receita_placa_ano_mes"),
    )


class Historico(db.Model):
    __tablename__ = "historico"
    id = db.Column(db.Integer, primary_key=True)
    usuario_id = db.Column(db.Integer, db.ForeignKey("usuarios.id"))
    usuario_nome = db.Column(db.String(120))
    acao = db.Column(db.String(50))
    entidade = db.Column(db.String(50))
    entidade_id = db.Column(db.Integer)
    detalhe = db.Column(db.Text)
    ip = db.Column(db.String(50))
    quando = db.Column(db.DateTime, default=datetime.utcnow)


class BackupLog(db.Model):
    __tablename__ = "backup_log"
    id = db.Column(db.Integer, primary_key=True)
    arquivo = db.Column(db.String(255))
    tamanho = db.Column(db.Integer)
    usuario_id = db.Column(db.Integer)
    usuario_nome = db.Column(db.String(120))
    tipo = db.Column(db.String(20), default="manual")
    criado_em = db.Column(db.DateTime, default=datetime.utcnow)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
@login_manager.user_loader
def load_user(uid):
    return User.query.get(int(uid))


def norm(s):
    if s is None:
        return ""
    s = str(s).strip().lower()
    s = "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")
    return " ".join(s.split())


def log(acao, entidade=None, entidade_id=None, detalhe=None):
    try:
        h = Historico(
            usuario_id=current_user.id if current_user.is_authenticated else None,
            usuario_nome=current_user.username if current_user.is_authenticated else "sistema",
            acao=acao, entidade=entidade, entidade_id=entidade_id,
            detalhe=detalhe, ip=request.remote_addr if request else None,
        )
        db.session.add(h)
        db.session.commit()
    except Exception:
        db.session.rollback()


def requer(acao):
    def deco(fn):
        @wraps(fn)
        def wrap(*a, **k):
            if not current_user.is_authenticated:
                return redirect(url_for("login"))
            if not current_user.pode(acao):
                flash("Permissão negada.", "error")
                return redirect(url_for("dashboard"))
            return fn(*a, **k)
        return wrap
    return deco


def fix_year(d):
    if not d:
        return None
    if isinstance(d, datetime):
        d = d.date()
    if isinstance(d, date):
        y = d.year
        if 2000 <= y <= 2099:
            return d
        s = str(y)
        if len(s) == 2:
            ny = 2000 + int(s)
        elif len(s) == 3 and s.startswith("2"):
            ny = 2000 + int(s[1:])
        elif len(s) >= 5:
            ny = int(s[-2:]) + 2000
        else:
            ny = 2025
        try:
            return d.replace(year=ny)
        except ValueError:
            return d.replace(year=ny, day=28)
    return None


def parse_data(v):
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return fix_year(v.date())
    if isinstance(v, date):
        return fix_year(v)
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return fix_year(datetime.strptime(s, fmt).date())
        except ValueError:
            continue
    return None


def parse_valor(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("R$", "").replace(" ", "")
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def gerar_chave(fornecedor, valor, vencimento, documento, parcela, placa=None):
    """Chave única do lançamento. Inclui a placa para que rateios de NF
    única entre veículos (mesmo fornecedor/valor/data/doc) sejam tratados
    como lançamentos distintos e não colapsados em um só."""
    base = "|".join([
        norm(fornecedor), f"{parse_valor(valor):.2f}",
        str(vencimento or ""), norm(documento), norm(parcela),
        norm(placa or "")
    ])
    return hashlib.sha1(base.encode("utf-8")).hexdigest()


def gerar_chave_legacy(fornecedor, valor, vencimento, documento, parcela):
    """Formato antigo (sem placa) — usado apenas para migrar registros
    importados antes da correção, sem perder histórico de baixas."""
    base = "|".join([
        norm(fornecedor), f"{parse_valor(valor):.2f}",
        str(vencimento or ""), norm(documento), norm(parcela)
    ])
    return hashlib.sha1(base.encode("utf-8")).hexdigest()


COLUNAS = {
    "fornecedor": ["fornecedor"],
    "documento": ["nf", "documento", "doc", "nota", "nota fiscal"],
    "parcela": ["parcela"],
    "descricao": ["servicos executados", "descricao", "servico", "historico"],
    "valor": ["valor parcela", "valor", "vl parcela"],
    "valor_total": ["vl da compra", "valor total", "valor compra"],
    "vencimento": ["vencimento", "data vencimento", "venc"],
    "placa": ["placa", "veiculo"],
    "emissao": ["data", "emissao", "data emissao"],
    "tipo": ["tipo"],
    "cond_pgto": ["cond pgto", "condicao", "condicao pagamento", "cond pagamento"],
    "categoria": ["categoria"],
}


def detectar_cabecalho(ws):
    for row_idx in range(1, min(25, ws.max_row + 1)):
        cells = [norm(c.value) for c in ws[row_idx]]
        joined = " ".join(cells)
        if "fornecedor" in joined and ("vencimento" in joined or "valor" in joined):
            mapping = {}
            for col_idx, val in enumerate(cells):
                for campo, aliases in COLUNAS.items():
                    if val in aliases and campo not in mapping:
                        mapping[campo] = col_idx
            return row_idx, mapping
    return None, {}


def aplicar_filtros_titulos(q, args):
    """Aplica os mesmos filtros usados na listagem/exportações."""
    if args.get("fornecedor"):
        q = q.filter(Titulo.fornecedor == args["fornecedor"]) \
             if args.get("filtro_exato") == "1" else q.filter(Titulo.fornecedor.ilike(f"%{args['fornecedor']}%"))
    if args.get("placa"):
        q = q.filter(Titulo.placa.ilike(f"%{args['placa']}%"))
    if args.get("categoria"):
        q = q.filter(Titulo.categoria.ilike(f"%{args['categoria']}%"))
    if args.get("forma_pgto"):
        q = q.filter(Titulo.forma_pgto == args["forma_pgto"])
    if args.get("status") == "pago":
        q = q.filter(Titulo.pago == True)
    elif args.get("status") == "aberto":
        q = q.filter(Titulo.pago == False,
                     or_(Titulo.vencimento == None, Titulo.vencimento >= date.today()))
    elif args.get("status") == "vencido":
        q = q.filter(Titulo.pago == False, Titulo.vencimento < date.today())
    if args.get("ano"):
        try:
            q = q.filter(func.strftime("%Y", Titulo.vencimento) == str(int(args["ano"])))
        except ValueError:
            pass
    if args.get("mes"):
        q = q.filter(func.strftime("%m", Titulo.vencimento) == args["mes"].zfill(2))
    if args.get("dia"):
        try:
            q = q.filter(func.strftime("%d", Titulo.vencimento) == f"{int(args['dia']):02d}")
        except ValueError:
            pass
    if args.get("data"):
        d = parse_data(args["data"])
        if d:
            q = q.filter(Titulo.vencimento == d)
    if args.get("de"):
        d = parse_data(args["de"])
        if d:
            q = q.filter(Titulo.vencimento >= d)
    if args.get("ate"):
        d = parse_data(args["ate"])
        if d:
            q = q.filter(Titulo.vencimento <= d)
    if args.get("busca"):
        b = f"%{args['busca']}%"
        q = q.filter(or_(Titulo.descricao.ilike(b), Titulo.documento.ilike(b),
                         Titulo.fornecedor.ilike(b)))
    return q


# ---------------------------------------------------------------------------
# Categorização inteligente por palavras-chave (descrição → categoria)
# ---------------------------------------------------------------------------
CATEGORIA_KEYWORDS = {
    "Combustível": ["gasolin", "alcool", "etanol", "diesel", "combust", "posto", "abastec", "arla"],
    "Mecânica / Motor": ["motor", "oleo", "filtro", "bomba dagua", "correia", "vela", "injec", "junta", "retifica", "embreag", "cambio"],
    "Freios / Suspensão": ["freio", "pastilha", "disco", "amortec", "mola", "suspensa", "bandeja", "pivo", "bucha"],
    "Pneus / Rodas": ["pneu", "roda", "alinham", "balance", "calibr", "camara"],
    "Lavagem / Estética": ["lavagem", "polimento", "estetica", "higien", "cristaliz"],
    "Documentação / Multas": ["ipva", "licenciam", "multa", "dpvat", "detran", "documenta"],
    "Seguro": ["seguro", "apolice", "sinistro"],
    "Funilaria / Pintura": ["funilar", "pintura", "lataria", "martel", "polir"],
    "Elétrica": ["eletric", "bateria", "alternador", "farol", "lampada", "chicote", "partida"],
    "Locação / Aluguel": ["aluguel", "locacao galpao", "loca imovel"],
    "Pessoal / Motorista": ["salario", "folha", "motorista", "comissao", "vale transp", "rescis"],
    "Administrativo": ["telefone", "internet", "contador", "honorar", "escritor", "cartorio"],
    "Lubrificantes": ["lubrax", "lubrif", "graxa"],
    "Acessórios / Peças": ["retrovisor", "parachoque", "para-choque", "vidro", "tapete", "macaco", "estepe"],
}

MEIOS_PAGAMENTO = [
    "Boleto", "PIX", "Cartão de Crédito", "Cartão de Débito",
    "Transferência", "Dinheiro", "Cheque", "Débito Automático", "A definir",
]


def categoria_inteligente(descricao, categoria_atual=None):
    c = (str(categoria_atual).strip() if categoria_atual else "")
    if c and c.lower() not in ("none", "nan", "-", "sem categoria"):
        return c
    s = norm(descricao or "")
    if not s:
        return "Sem categoria"
    for cat_nome, kws in CATEGORIA_KEYWORDS.items():
        for kw in kws:
            if kw in s:
                return cat_nome
    return "Outros"


def _sugestoes():
    return {
        "fornecedores_l": [r[0] for r in db.session.query(Titulo.fornecedor).distinct().order_by(Titulo.fornecedor).all() if r[0]],
        "placas_l": sorted({r[0] for r in db.session.query(Titulo.placa).distinct().all() if r[0]} |
                           {r[0] for r in db.session.query(Receita.placa).distinct().all() if r[0]}),
        "categorias_l": sorted(set(CATEGORIA_KEYWORDS.keys()) |
                               {r[0] for r in db.session.query(Titulo.categoria).distinct().all() if r[0]}),
        "formas_l": MEIOS_PAGAMENTO,
        "tipos_l": [r[0] for r in db.session.query(Titulo.tipo).distinct().all() if r[0]],
        "meios_pgto": MEIOS_PAGAMENTO,
        "periodicidades": ["nenhuma", "mensal", "bimestral", "trimestral", "semestral", "anual"],
    }



# ---------------------------------------------------------------------------
# Auth
# ---------------------------------------------------------------------------
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        u = request.form.get("username", "").strip()
        p = request.form.get("password", "")
        user = User.query.filter_by(username=u).first()
        if not user or not user.check_senha(p):
            flash("Usuário ou senha inválidos.", "error")
            return render_template("login.html")
        if not user.ativo or user.bloqueado:
            flash("Usuário desativado ou bloqueado.", "error")
            return render_template("login.html")
        login_user(user)
        user.ultimo_login = datetime.utcnow()
        db.session.commit()
        log("login", "user", user.id)
        return redirect(url_for("dashboard"))
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    log("logout", "user", current_user.id)
    logout_user()
    return redirect(url_for("login"))


# ---------------------------------------------------------------------------
# Dashboard
# ---------------------------------------------------------------------------
@app.route("/")
@login_required
def dashboard():
    hoje = date.today()
    args = request.args
    q = Titulo.query

    ano = args.get("ano", "").strip()
    mes = args.get("mes", "").strip()
    de = parse_data(args.get("de"))
    ate = parse_data(args.get("ate"))
    fornecedor_f = args.get("fornecedor", "").strip()
    placa_f = args.get("placa", "").strip()
    categoria_f = args.get("categoria", "").strip()

    if ano:
        try:
            q = q.filter(func.strftime("%Y", Titulo.vencimento) == str(int(ano)))
        except ValueError:
            pass
    if mes:
        q = q.filter(func.strftime("%m", Titulo.vencimento) == mes.zfill(2))
    if de:
        q = q.filter(Titulo.vencimento >= de)
    if ate:
        q = q.filter(Titulo.vencimento <= ate)
    if fornecedor_f:
        q = q.filter(Titulo.fornecedor == fornecedor_f)
    if placa_f:
        q = q.filter(Titulo.placa == placa_f)
    if categoria_f:
        q = q.filter(Titulo.categoria == categoria_f)

    base_ids = [r[0] for r in q.with_entities(Titulo.id).all()]

    def soma(extra=None):
        qq = db.session.query(func.coalesce(func.sum(Titulo.valor), 0)).filter(Titulo.id.in_(base_ids))
        if extra is not None:
            qq = qq.filter(extra)
        return qq.scalar() or 0

    em7 = hoje + timedelta(days=7)
    em30 = hoje + timedelta(days=30)
    total_aberto = soma(Titulo.pago == False)
    total_pago = soma(Titulo.pago == True)
    total_vencido = soma(and_(Titulo.pago == False, Titulo.vencimento < hoje))
    total_periodo = soma(None)
    venc_7 = Titulo.query.filter(Titulo.id.in_(base_ids), Titulo.pago == False,
                                 Titulo.vencimento >= hoje, Titulo.vencimento <= em7).count()
    venc_30 = Titulo.query.filter(Titulo.id.in_(base_ids), Titulo.pago == False,
                                  Titulo.vencimento >= hoje, Titulo.vencimento <= em30).count()
    qtd = len(base_ids)

    por_fornecedor = db.session.query(Titulo.fornecedor, func.sum(Titulo.valor)).filter(
        Titulo.id.in_(base_ids)).group_by(Titulo.fornecedor).order_by(func.sum(Titulo.valor).desc()).limit(10).all()

    # Categoria inteligente: agrupa por palavras-chave da descrição quando a
    # categoria do lançamento estiver vazia ou inconsistente.
    cat_rows = db.session.query(Titulo.categoria, Titulo.descricao, Titulo.valor).filter(
        Titulo.id.in_(base_ids)).all()
    cat_agg = {}
    for cat, desc, val in cat_rows:
        chave = categoria_inteligente(desc, cat)
        cat_agg[chave] = cat_agg.get(chave, 0) + (val or 0)
    por_categoria = sorted(cat_agg.items(), key=lambda x: -x[1])[:10]

    por_placa = db.session.query(Titulo.placa, func.sum(Titulo.valor)).filter(
        Titulo.id.in_(base_ids)).group_by(Titulo.placa).order_by(func.sum(Titulo.valor).desc()).limit(10).all()

    # ---- Lucratividade do período (substitui o gráfico de evolução mensal) ----
    rq = Receita.query
    if ano:
        try:
            rq = rq.filter(Receita.ano == int(ano))
        except ValueError:
            pass
    if mes:
        rq = rq.filter(Receita.mes == int(mes))
    if placa_f:
        rq = rq.filter(Receita.placa == placa_f)
    receitas_periodo = rq.all()
    total_receita = sum(r.valor or 0 for r in receitas_periodo)

    # Despesa por placa (mesma base já filtrada)
    despesa_por_placa = {p or "—": v for p, v in por_placa}
    receita_por_placa = {}
    for r in receitas_periodo:
        receita_por_placa[r.placa] = receita_por_placa.get(r.placa, 0) + (r.valor or 0)

    placas_set = sorted(set(list(despesa_por_placa.keys()) + list(receita_por_placa.keys())))
    lucro_labels, lucro_receita, lucro_despesa, lucro_resultado = [], [], [], []
    for p in placas_set:
        if not p or p == "—":
            continue
        r = receita_por_placa.get(p, 0)
        d = despesa_por_placa.get(p, 0)
        lucro_labels.append(p)
        lucro_receita.append(round(r, 2))
        lucro_despesa.append(round(d, 2))
        lucro_resultado.append(round(r - d, 2))

    lucro_total = total_receita - total_periodo

    anos = sorted({int(y[0]) for y in db.session.query(
        func.strftime("%Y", Titulo.vencimento)).filter(Titulo.vencimento != None).distinct().all() if y[0]}, reverse=True)
    anos_r = sorted({r[0] for r in db.session.query(Receita.ano).distinct().all()}, reverse=True)
    anos = sorted(set(anos) | set(anos_r), reverse=True)

    fornecedores = [r[0] for r in db.session.query(Titulo.fornecedor).distinct().order_by(Titulo.fornecedor).all() if r[0]]
    placas = sorted({r[0] for r in db.session.query(Titulo.placa).distinct().all() if r[0]} |
                    {r[0] for r in db.session.query(Receita.placa).distinct().all() if r[0]})
    categorias = [r[0] for r in db.session.query(Titulo.categoria).distinct().order_by(Titulo.categoria).all() if r[0]]

    return render_template("dashboard.html",
        total_aberto=total_aberto, total_pago=total_pago, total_vencido=total_vencido,
        total_periodo=total_periodo, total_receita=total_receita, lucro_total=lucro_total,
        venc_7=venc_7, venc_30=venc_30, qtd=qtd,
        por_fornecedor=por_fornecedor, por_categoria=por_categoria, por_placa=por_placa,
        lucro_labels=lucro_labels, lucro_receita=lucro_receita,
        lucro_despesa=lucro_despesa, lucro_resultado=lucro_resultado,
        args=args, anos=anos, fornecedores=fornecedores, placas=placas, categorias=categorias,
    )


@app.route("/api/sugestoes")
@login_required
def api_sugestoes():
    return jsonify({
        "fornecedores": [r[0] for r in db.session.query(Titulo.fornecedor).distinct().order_by(Titulo.fornecedor).all() if r[0]],
        "placas": sorted({r[0] for r in db.session.query(Titulo.placa).distinct().all() if r[0]} |
                         {r[0] for r in db.session.query(Receita.placa).distinct().all() if r[0]}),
        "categorias": [r[0] for r in db.session.query(Titulo.categoria).distinct().order_by(Titulo.categoria).all() if r[0]],
        "formas_pgto": [r[0] for r in db.session.query(Titulo.forma_pgto).distinct().all() if r[0]],
        "tipos": [r[0] for r in db.session.query(Titulo.tipo).distinct().all() if r[0]],
    })


# ---------------------------------------------------------------------------
# Títulos (lançamentos)
# ---------------------------------------------------------------------------
@app.route("/titulos")
@login_required
def titulos():
    args = request.args
    q = aplicar_filtros_titulos(Titulo.query, args)

    try:
        page = max(1, int(args.get("page", 1)))
    except (TypeError, ValueError):
        page = 1
    per_page = 50
    pagination = q.order_by(Titulo.vencimento.asc().nullslast()).paginate(
        page=page, per_page=per_page, error_out=False
    )
    total = q.with_entities(func.coalesce(func.sum(Titulo.valor), 0)).scalar()

    fornecedores = [r[0] for r in db.session.query(Titulo.fornecedor).distinct().order_by(Titulo.fornecedor).all() if r[0]]
    placas = [r[0] for r in db.session.query(Titulo.placa).distinct().order_by(Titulo.placa).all() if r[0]]
    categorias = [r[0] for r in db.session.query(Titulo.categoria).distinct().order_by(Titulo.categoria).all() if r[0]]

    # query string preservando filtros e SEM o parâmetro 'page' (corrige bug de paginação)
    qs = {k: v for k, v in args.items() if k != "page" and v not in (None, "")}
    from urllib.parse import urlencode
    base_qs = urlencode(qs)

    return render_template("titulos.html", pagination=pagination, total=total, args=args,
                           fornecedores=fornecedores, placas=placas, categorias=categorias,
                           base_qs=base_qs)


PERIODICIDADE_MESES = {"mensal": 1, "bimestral": 2, "trimestral": 3,
                       "semestral": 6, "anual": 12}


def _avancar_meses(d, n):
    if not d:
        return None
    m = d.month + n
    y = d.year + (m - 1) // 12
    m = ((m - 1) % 12) + 1
    try:
        return d.replace(year=y, month=m)
    except ValueError:
        return d.replace(year=y, month=m, day=28)


@app.route("/titulos/novo", methods=["GET", "POST"])
@login_required
@requer("criar")
def titulo_novo():
    if request.method == "POST":
        f = request.form
        n_parcelas = max(1, int(f.get("n_parcelas") or 1))
        valor_total = parse_valor(f.get("valor"))
        venc = parse_data(f.get("vencimento"))
        periodicidade = (f.get("periodicidade") or "mensal").lower()
        passo = PERIODICIDADE_MESES.get(periodicidade, 1)
        # modo: 'parcelado' divide o valor entre N / 'repetido' repete o valor cheio (recorrente)
        modo = f.get("modo_valor", "parcelado")
        recorrente_flag = f.get("recorrente") == "on"
        if recorrente_flag and modo == "parcelado":
            modo = "repetido"

        grupo = hashlib.sha1(f"{datetime.utcnow().timestamp()}".encode()).hexdigest()[:12]
        valor_lanc = (valor_total if modo == "repetido"
                      else (round(valor_total / n_parcelas, 2) if n_parcelas > 1 else valor_total))
        origem = "recorrente" if recorrente_flag else "manual"

        for i in range(n_parcelas):
            v = _avancar_meses(venc, passo * i) if i > 0 else venc
            parcela_label = (
                f"{i+1}/{n_parcelas}" if n_parcelas > 1
                else (f.get("parcela") or "1/1")
            )
            t = Titulo(
                fornecedor=f.get("fornecedor"),
                descricao=f.get("descricao"),
                categoria=f.get("categoria"),
                placa=(f.get("placa") or "").strip().upper(),
                documento=f.get("documento"),
                parcela=parcela_label,
                parcela_grupo=grupo if n_parcelas > 1 else None,
                valor=valor_lanc,
                valor_total=valor_total if modo != "repetido" else valor_lanc,
                emissao=parse_data(f.get("emissao")),
                vencimento=v,
                forma_pgto=f.get("forma_pgto"),
                cond_pgto=periodicidade if recorrente_flag else f.get("cond_pgto"),
                observacoes=f.get("observacoes"),
                origem=origem,
            )
            t.chave = gerar_chave(t.fornecedor, t.valor, t.vencimento, t.documento, t.parcela, t.placa)
            db.session.add(t)
        db.session.commit()
        log("criar", "titulo", None,
            f"{n_parcelas}x · {periodicidade} · {f.get('forma_pgto')} · {f.get('fornecedor')}")
        flash(f"{n_parcelas} lançamento(s) criado(s) com sucesso.", "success")
        return redirect(url_for("titulos"))
    return render_template("titulo_form.html", titulo=None, **_sugestoes())


@app.route("/titulos/<int:tid>/editar", methods=["GET", "POST"])
@login_required
@requer("editar")
def titulo_editar(tid):
    t = Titulo.query.get_or_404(tid)
    if request.method == "POST":
        f = request.form
        t.fornecedor = f.get("fornecedor")
        t.descricao = f.get("descricao")
        t.categoria = f.get("categoria")
        t.placa = (f.get("placa") or "").strip().upper()
        t.documento = f.get("documento")
        t.parcela = f.get("parcela")
        t.valor = parse_valor(f.get("valor"))
        t.emissao = parse_data(f.get("emissao"))
        t.vencimento = parse_data(f.get("vencimento"))
        t.forma_pgto = f.get("forma_pgto")
        t.observacoes = f.get("observacoes")
        t.chave = gerar_chave(t.fornecedor, t.valor, t.vencimento, t.documento, t.parcela, t.placa)
        db.session.commit()
        log("editar", "titulo", t.id, "alterado")
        flash("Lançamento atualizado.", "success")
        return redirect(url_for("titulos"))
    return render_template("titulo_form.html", titulo=t, **_sugestoes())


@app.route("/titulos/<int:tid>/excluir", methods=["POST"])
@login_required
@requer("excluir")
def titulo_excluir(tid):
    t = Titulo.query.get_or_404(tid)
    db.session.delete(t)
    db.session.commit()
    log("excluir", "titulo", tid)
    flash("Lançamento excluído.", "success")
    return redirect(url_for("titulos"))


@app.route("/titulos/<int:tid>/baixa", methods=["POST"])
@login_required
@requer("baixar")
def titulo_baixa(tid):
    t = Titulo.query.get_or_404(tid)
    t.pago = not t.pago
    t.data_pagamento = date.today() if t.pago else None
    t.pago_por_id = current_user.id if t.pago else None
    db.session.commit()
    log("baixa" if t.pago else "reabertura", "titulo", t.id)
    return jsonify({"ok": True, "pago": t.pago})


@app.route("/titulos/baixa-lote", methods=["POST"])
@login_required
@requer("baixar")
def titulos_baixa_lote():
    ids = request.json.get("ids", [])
    pagar = request.json.get("pagar", True)
    Titulo.query.filter(Titulo.id.in_(ids)).update({
        "pago": pagar,
        "data_pagamento": date.today() if pagar else None,
        "pago_por_id": current_user.id if pagar else None,
    }, synchronize_session=False)
    db.session.commit()
    log("baixa_lote" if pagar else "reabertura_lote", "titulo", None, f"{len(ids)} título(s)")
    return jsonify({"ok": True, "count": len(ids)})


@app.route("/titulos/<int:tid>/observacao", methods=["POST"])
@login_required
@requer("editar")
def titulo_observacao(tid):
    t = Titulo.query.get_or_404(tid)
    t.observacoes = request.form.get("observacoes", "")
    db.session.commit()
    log("observacao", "titulo", t.id)
    return jsonify({"ok": True})


# ---------------------------------------------------------------------------
# Importação Excel
# ---------------------------------------------------------------------------
@app.route("/importar", methods=["GET", "POST"])
@login_required
@requer("importar")
def importar():
    if request.method == "POST":
        arq = request.files.get("arquivo")
        if not arq:
            flash("Selecione um arquivo.", "error")
            return redirect(url_for("importar"))
        nome = secure_filename(arq.filename)
        caminho = os.path.join(UPLOAD_DIR, f"{datetime.utcnow().strftime('%Y%m%d%H%M%S')}_{nome}")
        arq.save(caminho)
        inicio = datetime.utcnow()
        try:
            wb = load_workbook(caminho, data_only=True)
            ws = wb.active
            linha_cab, mapping = detectar_cabecalho(ws)
            if not linha_cab:
                flash("Não foi possível identificar o cabeçalho (procure por colunas FORNECEDOR / VENCIMENTO).", "error")
                return redirect(url_for("importar"))
            novos = atualizados = ignorados = 0
            for row in ws.iter_rows(min_row=linha_cab + 1, values_only=True):
                if not row or all(v in (None, "") for v in row):
                    continue
                def g(campo):
                    idx = mapping.get(campo)
                    return row[idx] if idx is not None and idx < len(row) else None
                fornecedor = g("fornecedor")
                if not fornecedor:
                    ignorados += 1
                    continue
                valor = parse_valor(g("valor"))
                vencimento = parse_data(g("vencimento"))
                documento = str(g("documento") or "").strip()
                parcela = str(g("parcela") or "").strip()
                placa_imp = str(g("placa") or "").strip().upper()
                chave = gerar_chave(fornecedor, valor, vencimento, documento, parcela, placa_imp)
                t = Titulo.query.filter_by(chave=chave).first()
                # Fallback: registros importados antes da correção usavam chave SEM placa.
                # Migra a chave preservando o histórico (baixas, observações) do mesmo lançamento.
                if not t:
                    chave_old = gerar_chave_legacy(fornecedor, valor, vencimento, documento, parcela)
                    t_old = Titulo.query.filter_by(chave=chave_old).first()
                    if t_old and (not t_old.placa or t_old.placa.strip().upper() == placa_imp):
                        t = t_old
                        t.chave = chave
                if t:
                    t.descricao = g("descricao") or t.descricao
                    t.placa = (g("placa") or t.placa or "")
                    if isinstance(t.placa, str):
                        t.placa = t.placa.strip().upper()
                    t.categoria = g("categoria") or t.categoria
                    t.tipo = g("tipo") or t.tipo
                    t.cond_pgto = g("cond_pgto") or t.cond_pgto
                    t.emissao = parse_data(g("emissao")) or t.emissao
                    t.valor_total = parse_valor(g("valor_total")) or t.valor_total
                    atualizados += 1
                else:
                    t = Titulo(
                        chave=chave,
                        fornecedor=str(fornecedor).strip(),
                        documento=documento,
                        parcela=parcela,
                        descricao=str(g("descricao") or "").strip(),
                        valor=valor,
                        valor_total=parse_valor(g("valor_total")),
                        vencimento=vencimento,
                        placa=str(g("placa") or "").strip().upper(),
                        categoria=str(g("categoria") or "").strip(),
                        emissao=parse_data(g("emissao")),
                        tipo=str(g("tipo") or "").strip(),
                        cond_pgto=str(g("cond_pgto") or "").strip(),
                        origem="importacao",
                    )
                    db.session.add(t)
                    novos += 1
            db.session.commit()
            dur = (datetime.utcnow() - inicio).total_seconds()
            colunas_ok = ", ".join(mapping.keys())
            log("importacao", "titulo", None,
                f"arquivo={nome} novos={novos} atualizados={atualizados} ignorados={ignorados}")
            flash(
                f"Importação concluída em {dur:.2f}s — cabeçalho na linha {linha_cab}. "
                f"Colunas reconhecidas: {colunas_ok}. "
                f"Novos: {novos} | Atualizados: {atualizados} | Ignorados: {ignorados}",
                "success",
            )
        except Exception as e:
            db.session.rollback()
            flash(f"Erro na importação: {e}", "error")
        return redirect(url_for("titulos"))
    return render_template("importar.html")


# ---------------------------------------------------------------------------
# Exportação Excel (respeita filtros)
# ---------------------------------------------------------------------------
@app.route("/exportar.xlsx")
@login_required
@requer("exportar")
def exportar():
    q = aplicar_filtros_titulos(Titulo.query, request.args)
    wb = Workbook()
    ws = wb.active
    ws.title = "Titulos"
    ws.append(["Fornecedor", "Placa", "Categoria", "NF", "Parcela", "Meio Pgto", "Descrição",
               "Valor", "Emissão", "Vencimento", "Status", "Pago em", "Observações"])
    total = 0.0
    for t in q.order_by(Titulo.vencimento).all():
        ws.append([
            t.fornecedor, t.placa, t.categoria, t.documento, t.parcela, t.forma_pgto, t.descricao,
            t.valor, t.emissao, t.vencimento, t.status,
            t.data_pagamento, t.observacoes,
        ])
        total += t.valor or 0
    ws.append([])
    ws.append(["", "", "", "", "", "", "TOTAL", total])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    log("exportar", "titulo", None, f"xlsx filtros={dict(request.args)}")
    return send_file(buf, as_attachment=True,
                     download_name=f"uniccar-titulos-{date.today()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# Exportação PDF (relatório oficial — respeita filtros)
# ---------------------------------------------------------------------------
def _descrever_filtros(args):
    partes = []
    if args.get("ano"): partes.append(f"Ano: {args['ano']}")
    if args.get("mes"):
        try:
            partes.append(f"Mês: {MESES_PT[int(args['mes'])]}")
        except Exception:
            partes.append(f"Mês: {args['mes']}")
    if args.get("de"): partes.append(f"De: {args['de']}")
    if args.get("ate"): partes.append(f"Até: {args['ate']}")
    if args.get("status"): partes.append(f"Status: {args['status']}")
    if args.get("fornecedor"): partes.append(f"Fornecedor: {args['fornecedor']}")
    if args.get("placa"): partes.append(f"Placa: {args['placa']}")
    if args.get("categoria"): partes.append(f"Categoria: {args['categoria']}")
    if args.get("busca"): partes.append(f"Busca: {args['busca']}")
    return " · ".join(partes) if partes else "Sem filtros (todos os lançamentos)"


@app.route("/exportar.pdf")
@login_required
@requer("exportar")
def exportar_pdf():
    args = request.args
    q = aplicar_filtros_titulos(Titulo.query, args)
    registros = q.order_by(Titulo.vencimento.asc().nullslast()).all()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(A4),
        leftMargin=12 * mm, rightMargin=12 * mm,
        topMargin=12 * mm, bottomMargin=18 * mm,
        title="UnicCar - Relatório Financeiro",
        author="UnicCar"
    )

    GOLD = rl_colors.HexColor("#d4af37")
    BLACK = rl_colors.HexColor("#0f0f10")
    GRAY = rl_colors.HexColor("#6b6b6b")
    LIGHT = rl_colors.HexColor("#f6f6f7")
    RED = rl_colors.HexColor("#b00020")

    styles = getSampleStyleSheet()
    st_title = ParagraphStyle("t", parent=styles["Title"], fontName="Helvetica-Bold",
                              fontSize=18, textColor=BLACK, leading=20, spaceAfter=2)
    st_sub = ParagraphStyle("s", parent=styles["Normal"], fontName="Helvetica",
                            fontSize=9, textColor=GRAY)
    st_meta = ParagraphStyle("m", parent=styles["Normal"], fontName="Helvetica",
                             fontSize=8.5, textColor=BLACK, leading=11)
    st_cell = ParagraphStyle("c", parent=styles["Normal"], fontName="Helvetica",
                             fontSize=8, leading=10)

    story = []

    # Cabeçalho com logo
    header_data = []
    logo_cell = ""
    if os.path.exists(LOGO_PATH):
        try:
            logo_cell = RLImage(LOGO_PATH, width=42 * mm, height=18 * mm, kind="proportional")
        except Exception:
            logo_cell = ""
    info_cell = [
        Paragraph("<b>UNICCAR LOCADORA DE VEÍCULOS</b>", st_title),
        Paragraph("Relatório Financeiro · Contas a Pagar", st_sub),
        Spacer(1, 2),
        Paragraph(f"<b>Filtros:</b> {_descrever_filtros(args)}", st_meta),
        Paragraph(f"<b>Emitido em:</b> {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}", st_meta),
    ]
    header_tbl = Table([[logo_cell, info_cell]], colWidths=[50 * mm, None])
    header_tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 0), (-1, 0), 1.4, GOLD),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
    ]))
    story.append(header_tbl)
    story.append(Spacer(1, 8))

    # Tabela
    cab = ["#", "Vencim.", "Fornecedor", "Placa", "NF", "Descrição",
           "Meio Pgto", "Parc.", "Valor (R$)", "Status"]
    data = [cab]
    total = 0.0
    total_pago = 0.0
    total_aberto = 0.0
    total_vencido = 0.0
    hoje = date.today()
    for i, t in enumerate(registros, start=1):
        valor = t.valor or 0
        total += valor
        if t.pago:
            total_pago += valor
        elif t.vencimento and t.vencimento < hoje:
            total_vencido += valor
        else:
            total_aberto += valor
        data.append([
            str(i),
            t.vencimento.strftime("%d/%m/%Y") if t.vencimento else "-",
            Paragraph((t.fornecedor or "-")[:80], st_cell),
            t.placa or "-",
            t.documento or "-",
            Paragraph((t.descricao or "-")[:140], st_cell),
            Paragraph((t.forma_pgto or "-"), st_cell),
            t.parcela or "-",
            f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
            t.status.upper(),
        ])

    if len(data) == 1:
        data.append(["", "", "Nenhum lançamento encontrado para os filtros aplicados.",
                     "", "", "", "", "", "", ""])

    col_widths = [8 * mm, 20 * mm, 48 * mm, 18 * mm, 17 * mm, 70 * mm,
                  26 * mm, 14 * mm, 22 * mm, 18 * mm]
    tbl = Table(data, colWidths=col_widths, repeatRows=1)
    ts = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), BLACK),
        ("TEXTCOLOR", (0, 0), (-1, 0), GOLD),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8.5),
        ("ALIGN", (0, 0), (-1, 0), "CENTER"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 1), (1, -1), "CENTER"),
        ("ALIGN", (3, 1), (4, -1), "CENTER"),
        ("ALIGN", (7, 1), (7, -1), "CENTER"),
        ("ALIGN", (8, 1), (8, -1), "RIGHT"),
        ("ALIGN", (9, 1), (9, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [rl_colors.white, LIGHT]),
        ("GRID", (0, 0), (-1, -1), 0.25, rl_colors.HexColor("#cccccc")),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 6),
        ("TOPPADDING", (0, 0), (-1, 0), 6),
    ])
    # destacar vencidos
    for idx, t in enumerate(registros, start=1):
        if not t.pago and t.vencimento and t.vencimento < hoje:
            ts.add("TEXTCOLOR", (9, idx), (9, idx), RED)
            ts.add("FONTNAME", (9, idx), (9, idx), "Helvetica-Bold")
    tbl.setStyle(ts)
    story.append(tbl)


    # Totais
    story.append(Spacer(1, 10))
    brl = lambda v: "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    tot_data = [
        ["Total geral", brl(total), "Total pago", brl(total_pago),
         "Em aberto", brl(total_aberto), "Vencido", brl(total_vencido)],
    ]
    tot_tbl = Table(tot_data, colWidths=[22 * mm, 30 * mm, 22 * mm, 30 * mm,
                                          22 * mm, 30 * mm, 20 * mm, 30 * mm])
    tot_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), BLACK),
        ("TEXTCOLOR", (0, 0), (-1, -1), rl_colors.white),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TEXTCOLOR", (1, 0), (1, 0), GOLD),
        ("TEXTCOLOR", (3, 0), (3, 0), rl_colors.HexColor("#5fe39a")),
        ("TEXTCOLOR", (5, 0), (5, 0), rl_colors.HexColor("#ffd86b")),
        ("TEXTCOLOR", (7, 0), (7, 0), rl_colors.HexColor("#ff8a8a")),
        ("BOX", (0, 0), (-1, -1), 1, GOLD),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(tot_tbl)

    # Rodapé com operador + data/hora + paginação
    operador = current_user.nome or current_user.username
    perfil = current_user.perfil
    ip = request.remote_addr or "-"
    emitido = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    def rodape(canvas, doc_):
        canvas.saveState()
        w, h = landscape(A4)
        canvas.setStrokeColor(GOLD)
        canvas.setLineWidth(0.8)
        canvas.line(12 * mm, 14 * mm, w - 12 * mm, 14 * mm)
        canvas.setFont("Helvetica", 7.5)
        canvas.setFillColor(BLACK)
        canvas.drawString(12 * mm, 10 * mm,
            f"Operador: {operador} ({perfil})  ·  IP: {ip}  ·  Solicitado em: {emitido}")
        canvas.drawRightString(w - 12 * mm, 10 * mm,
            f"UnicCar · Gestão Financeira · Página {doc_.page}")
        canvas.setFillColor(GRAY)
        canvas.drawString(12 * mm, 6 * mm,
            "Documento gerado eletronicamente pelo sistema UnicCar — Uso interno.")
        canvas.restoreState()

    doc.build(story, onFirstPage=rodape, onLaterPages=rodape)
    buf.seek(0)
    log("exportar_pdf", "titulo", None, f"registros={len(registros)} filtros={dict(args)}")
    return send_file(
        buf, as_attachment=True,
        download_name=f"uniccar-relatorio-{date.today().strftime('%Y%m%d')}-{datetime.now().strftime('%H%M')}.pdf",
        mimetype="application/pdf"
    )


# ---------------------------------------------------------------------------
# Receitas (faturamento por veículo / mês)
# ---------------------------------------------------------------------------
@app.route("/receitas", methods=["GET", "POST"])
@login_required
@requer("receita")
def receitas():
    if request.method == "POST":
        placa = (request.form.get("placa") or "").strip().upper()
        try:
            ano = int(request.form.get("ano"))
            mes = int(request.form.get("mes"))
        except (TypeError, ValueError):
            flash("Ano e mês são obrigatórios.", "error")
            return redirect(url_for("receitas"))
        valor = parse_valor(request.form.get("valor"))
        desc = request.form.get("descricao") or ""
        if not placa or mes < 1 or mes > 12 or ano < 2000 or ano > 2100:
            flash("Dados inválidos.", "error")
            return redirect(url_for("receitas"))
        r = Receita.query.filter_by(placa=placa, ano=ano, mes=mes).first()
        if r:
            r.valor = valor
            r.descricao = desc
            r.criado_por_id = current_user.id
            r.criado_por_nome = current_user.nome or current_user.username
            log("editar", "receita", r.id, f"{placa} {mes}/{ano} = {valor}")
            flash(f"Receita de {placa} ({mes:02d}/{ano}) atualizada.", "success")
        else:
            r = Receita(placa=placa, ano=ano, mes=mes, valor=valor, descricao=desc,
                        criado_por_id=current_user.id,
                        criado_por_nome=current_user.nome or current_user.username)
            db.session.add(r)
            log("criar", "receita", None, f"{placa} {mes}/{ano} = {valor}")
            flash(f"Receita de {placa} ({mes:02d}/{ano}) cadastrada.", "success")
        db.session.commit()
        return redirect(url_for("receitas",
                                ano=request.form.get("ano"), mes=request.form.get("mes")))

    args = request.args
    q = Receita.query
    if args.get("ano"):
        try: q = q.filter(Receita.ano == int(args["ano"]))
        except ValueError: pass
    if args.get("mes"):
        try: q = q.filter(Receita.mes == int(args["mes"]))
        except ValueError: pass
    if args.get("placa"):
        q = q.filter(Receita.placa == args["placa"])
    lista = q.order_by(Receita.ano.desc(), Receita.mes.desc(), Receita.placa).all()
    total = sum(r.valor or 0 for r in lista)

    placas_all = sorted({r[0] for r in db.session.query(Titulo.placa).distinct().all() if r[0]} |
                        {r[0] for r in db.session.query(Receita.placa).distinct().all() if r[0]})
    anos = sorted({r[0] for r in db.session.query(Receita.ano).distinct().all()} |
                  {date.today().year}, reverse=True)
    return render_template("receitas.html", lista=lista, total=total,
                           placas=placas_all, anos=anos, args=args, meses_pt=MESES_PT)


@app.route("/receitas/<int:rid>/excluir", methods=["POST"])
@login_required
@requer("receita")
def receita_excluir(rid):
    r = Receita.query.get_or_404(rid)
    info = f"{r.placa} {r.mes:02d}/{r.ano}"
    db.session.delete(r)
    db.session.commit()
    log("excluir", "receita", rid, info)
    flash(f"Receita de {info} excluída.", "success")
    return redirect(request.referrer or url_for("receitas"))


# ---------------------------------------------------------------------------
# Lucratividade (Receita vs Despesa por veículo)
# ---------------------------------------------------------------------------
@app.route("/lucratividade")
@login_required
def lucratividade():
    args = request.args
    ano = args.get("ano", "").strip()
    mes = args.get("mes", "").strip()
    placa_f = args.get("placa", "").strip()

    # Receitas
    rq = Receita.query
    if ano:
        try: rq = rq.filter(Receita.ano == int(ano))
        except ValueError: pass
    if mes:
        try: rq = rq.filter(Receita.mes == int(mes))
        except ValueError: pass
    if placa_f:
        rq = rq.filter(Receita.placa == placa_f)
    receitas_l = rq.all()

    # Despesas
    dq = Titulo.query
    if ano:
        try: dq = dq.filter(func.strftime("%Y", Titulo.vencimento) == str(int(ano)))
        except ValueError: pass
    if mes:
        dq = dq.filter(func.strftime("%m", Titulo.vencimento) == mes.zfill(2))
    if placa_f:
        dq = dq.filter(Titulo.placa == placa_f)
    despesas_rows = db.session.query(Titulo.placa, func.sum(Titulo.valor)).filter(
        Titulo.id.in_([t.id for t in dq.all()])
    ).group_by(Titulo.placa).all()
    despesa_por_placa = {(p or "").strip().upper(): v or 0 for p, v in despesas_rows}

    receita_por_placa = {}
    for r in receitas_l:
        receita_por_placa[r.placa] = receita_por_placa.get(r.placa, 0) + (r.valor or 0)

    placas_set = sorted(set(receita_por_placa.keys()) | set(despesa_por_placa.keys()) - {""})
    linhas = []
    tot_r = tot_d = 0
    for p in placas_set:
        if not p: continue
        r = receita_por_placa.get(p, 0)
        d = despesa_por_placa.get(p, 0)
        tot_r += r; tot_d += d
        linhas.append({"placa": p, "receita": r, "despesa": d, "resultado": r - d})
    linhas.sort(key=lambda x: x["resultado"])

    placas_all = sorted({r[0] for r in db.session.query(Titulo.placa).distinct().all() if r[0]} |
                        {r[0] for r in db.session.query(Receita.placa).distinct().all() if r[0]})
    anos = sorted({int(y[0]) for y in db.session.query(
        func.strftime("%Y", Titulo.vencimento)).filter(Titulo.vencimento != None).distinct().all() if y[0]} |
                  {r[0] for r in db.session.query(Receita.ano).distinct().all()} |
                  {date.today().year}, reverse=True)
    return render_template("lucratividade.html", linhas=linhas, total_receita=tot_r,
                           total_despesa=tot_d, total_resultado=tot_r - tot_d,
                           placas=placas_all, anos=anos, args=args, meses_pt=MESES_PT)


@app.route("/lucratividade.pdf")
@login_required
@requer("exportar")
def lucratividade_pdf():
    """Mesmos cálculos da tela de Lucratividade, exportados em PDF."""
    args = request.args
    ano = args.get("ano", "").strip()
    mes = args.get("mes", "").strip()
    placa_f = args.get("placa", "").strip()

    rq = Receita.query
    if ano:
        try: rq = rq.filter(Receita.ano == int(ano))
        except ValueError: pass
    if mes:
        try: rq = rq.filter(Receita.mes == int(mes))
        except ValueError: pass
    if placa_f:
        rq = rq.filter(Receita.placa == placa_f)
    receitas_l = rq.all()

    dq = Titulo.query
    if ano:
        try: dq = dq.filter(func.strftime("%Y", Titulo.vencimento) == str(int(ano)))
        except ValueError: pass
    if mes:
        dq = dq.filter(func.strftime("%m", Titulo.vencimento) == mes.zfill(2))
    if placa_f:
        dq = dq.filter(Titulo.placa == placa_f)
    despesas_rows = db.session.query(Titulo.placa, func.sum(Titulo.valor)).filter(
        Titulo.id.in_([t.id for t in dq.all()])
    ).group_by(Titulo.placa).all()
    despesa_por_placa = {(p or "").strip().upper(): v or 0 for p, v in despesas_rows}

    receita_por_placa = {}
    for r in receitas_l:
        receita_por_placa[r.placa] = receita_por_placa.get(r.placa, 0) + (r.valor or 0)

    placas_set = sorted((set(receita_por_placa.keys()) | set(despesa_por_placa.keys())) - {""})
    linhas = []
    tot_r = tot_d = 0
    for p in placas_set:
        if not p: continue
        r = receita_por_placa.get(p, 0); d = despesa_por_placa.get(p, 0)
        tot_r += r; tot_d += d
        linhas.append((p, r, d, r - d))
    linhas.sort(key=lambda x: x[3])

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4,
        leftMargin=15 * mm, rightMargin=15 * mm,
        topMargin=14 * mm, bottomMargin=18 * mm,
        title="UnicCar - Lucratividade", author="UnicCar")

    GOLD = rl_colors.HexColor("#d4af37"); BLACK = rl_colors.HexColor("#0f0f10")
    GRAY = rl_colors.HexColor("#6b6b6b"); LIGHT = rl_colors.HexColor("#f6f6f7")
    GREEN = rl_colors.HexColor("#0a7a3b"); RED = rl_colors.HexColor("#b00020")

    styles = getSampleStyleSheet()
    st_title = ParagraphStyle("t", parent=styles["Title"], fontName="Helvetica-Bold",
                              fontSize=17, textColor=BLACK, leading=20, spaceAfter=2)
    st_sub = ParagraphStyle("s", parent=styles["Normal"], fontName="Helvetica",
                            fontSize=9, textColor=GRAY)
    st_meta = ParagraphStyle("m", parent=styles["Normal"], fontName="Helvetica",
                             fontSize=9, textColor=BLACK, leading=11)

    story = []
    logo_cell = ""
    if os.path.exists(LOGO_PATH):
        try:
            logo_cell = RLImage(LOGO_PATH, width=38 * mm, height=16 * mm, kind="proportional")
        except Exception:
            logo_cell = ""

    periodo = []
    if ano: periodo.append(f"Ano: {ano}")
    if mes:
        try: periodo.append(f"Mês: {MESES_PT[int(mes)]}")
        except Exception: periodo.append(f"Mês: {mes}")
    if placa_f: periodo.append(f"Placa: {placa_f}")
    periodo_str = " · ".join(periodo) if periodo else "Todos os períodos"

    info_cell = [
        Paragraph("<b>UNICCAR LOCADORA DE VEÍCULOS</b>", st_title),
        Paragraph("Relatório de Lucratividade por Veículo", st_sub),
        Spacer(1, 2),
        Paragraph(f"<b>Filtros:</b> {periodo_str}", st_meta),
        Paragraph(f"<b>Emitido em:</b> {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}", st_meta),
    ]
    header_tbl = Table([[logo_cell, info_cell]], colWidths=[45 * mm, None])
    header_tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 0), (-1, 0), 1.4, GOLD),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
    ]))
    story.append(header_tbl)
    story.append(Spacer(1, 10))

    brl = lambda v: "R$ " + f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    data = [["Placa", "Receita", "Despesa", "Resultado", "Status"]]
    for p, r, d, res in linhas:
        data.append([p, brl(r), brl(d), brl(res),
                     "LUCRO" if res >= 0 else "PREJUÍZO"])
    if len(linhas) == 0:
        data.append(["—", "—", "—", "Nenhum dado para o filtro.", "—"])

    tbl = Table(data, colWidths=[35 * mm, 35 * mm, 35 * mm, 40 * mm, 30 * mm], repeatRows=1)
    ts = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), BLACK),
        ("TEXTCOLOR", (0, 0), (-1, 0), GOLD),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 9),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [rl_colors.white, LIGHT]),
        ("GRID", (0, 0), (-1, -1), 0.25, rl_colors.HexColor("#cccccc")),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 7),
        ("TOPPADDING", (0, 0), (-1, 0), 7),
    ])
    for i, (p, r, d, res) in enumerate(linhas, start=1):
        cor = GREEN if res >= 0 else RED
        ts.add("TEXTCOLOR", (3, i), (3, i), cor)
        ts.add("FONTNAME", (3, i), (3, i), "Helvetica-Bold")
        ts.add("TEXTCOLOR", (4, i), (4, i), cor)
        ts.add("FONTNAME", (4, i), (4, i), "Helvetica-Bold")
    tbl.setStyle(ts)
    story.append(tbl)
    story.append(Spacer(1, 14))

    total_res = tot_r - tot_d
    tot_data = [[
        "RECEITA TOTAL", brl(tot_r),
        "DESPESA TOTAL", brl(tot_d),
        "RESULTADO", brl(total_res),
    ]]
    tot_tbl = Table(tot_data, colWidths=[30 * mm, 28 * mm, 30 * mm, 28 * mm, 25 * mm, 30 * mm])
    tot_tbl.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), BLACK),
        ("TEXTCOLOR", (0, 0), (-1, -1), rl_colors.white),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TEXTCOLOR", (1, 0), (1, 0), rl_colors.HexColor("#5fe39a")),
        ("TEXTCOLOR", (3, 0), (3, 0), rl_colors.HexColor("#ff8a8a")),
        ("TEXTCOLOR", (5, 0), (5, 0), GOLD if total_res >= 0 else rl_colors.HexColor("#ff6464")),
        ("BOX", (0, 0), (-1, -1), 1, GOLD),
        ("TOPPADDING", (0, 0), (-1, -1), 9),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
    ]))
    story.append(tot_tbl)

    operador = current_user.nome or current_user.username
    perfil = current_user.perfil
    ip = request.remote_addr or "-"
    emitido = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    def rodape(canvas, doc_):
        canvas.saveState()
        w, h = A4
        canvas.setStrokeColor(GOLD); canvas.setLineWidth(0.8)
        canvas.line(15 * mm, 14 * mm, w - 15 * mm, 14 * mm)
        canvas.setFont("Helvetica", 7.5); canvas.setFillColor(BLACK)
        canvas.drawString(15 * mm, 10 * mm,
            f"Operador: {operador} ({perfil})  ·  IP: {ip}  ·  Solicitado em: {emitido}")
        canvas.drawRightString(w - 15 * mm, 10 * mm,
            f"UnicCar · Lucratividade · Página {doc_.page}")
        canvas.setFillColor(GRAY)
        canvas.drawString(15 * mm, 6 * mm,
            "Documento gerado eletronicamente pelo sistema UnicCar — Uso interno.")
        canvas.restoreState()

    doc.build(story, onFirstPage=rodape, onLaterPages=rodape)
    buf.seek(0)
    log("exportar_pdf", "lucratividade", None, f"placas={len(linhas)} filtros={dict(args)}")
    return send_file(buf, as_attachment=True,
        download_name=f"uniccar-lucratividade-{date.today().strftime('%Y%m%d')}-{datetime.now().strftime('%H%M')}.pdf",
        mimetype="application/pdf")


# ---------------------------------------------------------------------------
# Recorrentes
# ---------------------------------------------------------------------------
@app.route("/recorrentes", methods=["GET", "POST"])
@login_required
@requer("criar")
def recorrentes():
    if request.method == "POST":
        f = request.form
        r = Recorrente(
            descricao=f.get("descricao"),
            fornecedor=f.get("fornecedor"),
            categoria=f.get("categoria"),
            placa=(f.get("placa") or "").strip().upper(),
            valor=parse_valor(f.get("valor")),
            periodicidade=f.get("periodicidade"),
            proximo_vencimento=parse_data(f.get("proximo_vencimento")),
        )
        db.session.add(r)
        db.session.commit()
        log("criar", "recorrente", r.id)
        flash("Despesa recorrente cadastrada.", "success")
        return redirect(url_for("recorrentes"))
    lista = Recorrente.query.order_by(Recorrente.descricao).all()
    return render_template("recorrentes.html", lista=lista, **_sugestoes())


@app.route("/recorrentes/<int:rid>/gerar", methods=["POST"])
@login_required
@requer("criar")
def recorrente_gerar(rid):
    r = Recorrente.query.get_or_404(rid)
    n = int(request.form.get("n", 1))
    meses = {"mensal": 1, "bimestral": 2, "trimestral": 3, "semestral": 6, "anual": 12}.get(r.periodicidade, 1)
    venc = r.proximo_vencimento or date.today()
    for i in range(n):
        m = venc.month + meses * i
        y = venc.year + (m - 1) // 12
        m = ((m - 1) % 12) + 1
        try:
            v = venc.replace(year=y, month=m)
        except ValueError:
            v = venc.replace(year=y, month=m, day=28)
        t = Titulo(
            fornecedor=r.fornecedor, descricao=r.descricao, categoria=r.categoria,
            placa=r.placa, valor=r.valor, vencimento=v, parcela=f"{i+1}/{n}",
            origem="recorrente", recorrente_id=r.id,
        )
        t.chave = gerar_chave(t.fornecedor, t.valor, t.vencimento, "", t.parcela) + f"-rec{r.id}-{i}"
        db.session.add(t)
    m = venc.month + meses * n
    y = venc.year + (m - 1) // 12
    m = ((m - 1) % 12) + 1
    try:
        r.proximo_vencimento = venc.replace(year=y, month=m)
    except ValueError:
        r.proximo_vencimento = venc.replace(year=y, month=m, day=28)
    db.session.commit()
    log("gerar_recorrente", "recorrente", r.id, f"{n} lançamentos")
    flash(f"{n} lançamento(s) gerado(s).", "success")
    return redirect(url_for("recorrentes"))


# ---------------------------------------------------------------------------
# Administração
# ---------------------------------------------------------------------------
@app.route("/admin/usuarios", methods=["GET", "POST"])
@login_required
@requer("all")
def admin_usuarios():
    if request.method == "POST":
        f = request.form
        if User.query.filter_by(username=f.get("username")).first():
            flash("Usuário já existe.", "error")
        else:
            u = User(
                username=f.get("username").strip(),
                nome=f.get("nome"),
                email=f.get("email"),
                perfil=f.get("perfil", "operador"),
            )
            u.set_senha(f.get("senha"))
            db.session.add(u)
            db.session.commit()
            log("criar", "usuario", u.id)
            flash("Usuário criado.", "success")
        return redirect(url_for("admin_usuarios"))
    users = User.query.order_by(User.username).all()
    return render_template("admin_usuarios.html", users=users, perfis=PERFIS)


@app.route("/admin/usuarios/<int:uid>/<acao>", methods=["POST"])
@login_required
@requer("all")
def admin_usuario_acao(uid, acao):
    u = User.query.get_or_404(uid)
    if acao == "desativar":
        u.ativo = False
    elif acao == "ativar":
        u.ativo = True
    elif acao == "bloquear":
        u.bloqueado = True
    elif acao == "desbloquear":
        u.bloqueado = False
    elif acao == "reset":
        nova = request.form.get("senha") or "uniccar123"
        u.set_senha(nova)
        flash(f"Nova senha de {u.username}: {nova}", "success")
    elif acao == "perfil":
        u.perfil = request.form.get("perfil", u.perfil)
    db.session.commit()
    log(acao, "usuario", u.id)
    return redirect(url_for("admin_usuarios"))


@app.route("/admin/auditoria")
@login_required
@requer("auditoria")
def auditoria():
    page = int(request.args.get("page", 1))
    pag = Historico.query.order_by(Historico.quando.desc()).paginate(page=page, per_page=100, error_out=False)
    return render_template("auditoria.html", pagination=pag)


@app.route("/admin/backup", methods=["GET", "POST"])
@login_required
@requer("backup")
def admin_backup():
    if request.method == "POST":
        nome = f"uniccar-{datetime.utcnow().strftime('%Y%m%d-%H%M%S')}.db"
        dest = os.path.join(BACKUP_DIR, nome)
        shutil.copy(DB_PATH, dest)
        size = os.path.getsize(dest)
        b = BackupLog(arquivo=nome, tamanho=size,
                      usuario_id=current_user.id, usuario_nome=current_user.username)
        db.session.add(b)
        db.session.commit()
        log("backup", "sistema", None, nome)
        flash(f"Backup criado: {nome}", "success")
        return redirect(url_for("admin_backup"))
    backups = BackupLog.query.order_by(BackupLog.criado_em.desc()).all()
    return render_template("admin_backup.html", backups=backups)


@app.route("/admin/backup/<nome>/download")
@login_required
@requer("backup")
def backup_download(nome):
    nome = secure_filename(nome)
    return send_file(os.path.join(BACKUP_DIR, nome), as_attachment=True)


@app.route("/admin/backup/<nome>/restaurar", methods=["POST"])
@login_required
@requer("all")
def backup_restaurar(nome):
    nome = secure_filename(nome)
    src = os.path.join(BACKUP_DIR, nome)
    if not os.path.exists(src):
        flash("Backup não encontrado.", "error")
        return redirect(url_for("admin_backup"))
    seg = os.path.join(BACKUP_DIR, f"pre-restore-{datetime.utcnow().strftime('%Y%m%d-%H%M%S')}.db")
    shutil.copy(DB_PATH, seg)
    shutil.copy(src, DB_PATH)
    flash("Banco restaurado. Faça login novamente.", "success")
    return redirect(url_for("logout"))


# ---------------------------------------------------------------------------
# Bootstrap
# ---------------------------------------------------------------------------
def seed():
    db.create_all()
    if not Empresa.query.first():
        db.session.add(Empresa(nome="UnicCar Locadora de Veículos"))
    if not User.query.filter_by(username="admin").first():
        a = User(username="admin", nome="Administrador", perfil="administrador")
        a.set_senha("admin123")
        db.session.add(a)
    if not User.query.filter_by(username="roberto").first():
        r = User(username="roberto", nome="Roberto (Diretoria)", perfil="financeiro")
        r.set_senha("roberto123")
        db.session.add(r)
    db.session.commit()


with app.app_context():
    seed()


@app.template_filter("brl")
def brl(v):
    try:
        return ("R$ {:,.2f}".format(float(v or 0))
                .replace(",", "X").replace(".", ",").replace("X", "."))
    except Exception:
        return "R$ 0,00"


@app.template_filter("br_date")
def br_date(d):
    if not d:
        return "-"
    if isinstance(d, datetime):
        d = d.date()
    return d.strftime("%d/%m/%Y")


@app.context_processor
def inject_globals():
    return {"now": datetime.utcnow()}


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
