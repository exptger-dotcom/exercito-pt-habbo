import os
from datetime import datetime, date
from functools import wraps
from io import BytesIO

from flask import Flask, render_template, request, redirect, url_for, flash, session, abort, send_file
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash

# PDF / Excel
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.lib.units import cm
from openpyxl import Workbook

# -----------------------------
# Config
# -----------------------------
DB_PATH = os.environ.get("HABBO_DB", "sqlite:///habbo_exercito.db")
SECRET_KEY = os.environ.get("HABBO_SECRET_KEY", "troque-esta-chave-por-uma-forte")

# Ordem das patentes (inferiores -> superiores)
# Nota: usamos "Marechal-do-Exército" (com hífen) conforme você passou.
RANKS = [
    # Praças
    "Soldado",
    "Cabo",
    "Cabo-Adjunto",
    # Sargentos
    "2º Sargento",
    "1º Sargento",
    "Sargento-Ajudante",
    "Sargento-Chefe",
    "Sargento-Mor",
    # Oficiais
    "Alferes",
    "Tenente",
    "Capitão",
    "Major",
    "Tenente-Coronel",
    "Coronel",
    "Major-General",
    "Tenente-General",
    "General",
    "Marechal-do-Exército",
]

MASTER_USERNAME = "admin"

OFFICER_RANKS = {
    "Alferes", "Tenente", "Capitão",
    "Major", "Tenente-Coronel", "Coronel",
    "Major-General", "Tenente-General", "General", "Marechal-do-Exército"
}

# -----------------------------
# Regras/PERMISSÕES
# -----------------------------

# Aba Usuários: apenas General e Tenente-General
USERS_ADMIN_RANKS = {"General", "Tenente-General", "Marechal-do-Exército"}

# Demissão: apenas Coronel ou acima
DISMISS_MIN_RANK = "Coronel"

# Rebaixar: apenas Major ou acima
DEMOTE_MIN_RANK = "Major"

# Registrar novo militar:
# permitido SOMENTE para patentes entre 2º Sargento e Major-General (inclusive)
REGISTER_MIN_RANK = "Alferes"
REGISTER_MAX_RANK = "Major-General"

# Ao REGISTRAR novo militar, a patente inicial máxima permitida
REGISTER_NEW_MAX_RANK = "2º Sargento"
# Para Tenente-General e General, a patente inicial máxima ao registrar
MASTER_REGISTER_MAX_RANK = "Marechal-do-Exército"

REGISTER_PRIVILEGED_CAPS = {
    "Tenente-General": "Coronel",
    "General": "Coronel",
    "Marechal-do-Exército": "General",
}


# Ocultar/impedir promoção para Alferes
PROMOTION_DENY_RANKS = {"Alferes"}

# Permissões de promoção (conforme tabela enviada anteriormente)
PROMOTION_CAPS = {
    "Tenente": "2º Sargento",
    "Capitão": "1º Sargento",
    "Major": "Sargento-Chefe",
    "Tenente-Coronel": "Tenente",
    "Coronel": "Capitão",
    "Major-General": "Major",
    "Tenente-General": "Coronel",
    "General": "Tenente-General",
    "Marechal-do-Exército": "General",
}


def rank_index(rank: str) -> int:
    try:
        return RANKS.index(rank)
    except ValueError:
        return -1


def is_officer_rank(rank: str) -> bool:
    return rank in OFFICER_RANKS



def is_master(user):
    return user.username == MASTER_USERNAME

def can_manage_users(user_rank: str, user=None) -> bool:
    if user and is_master(user):
        return True
    return user_rank in USERS_ADMIN_RANKS


def can_dismiss(user_rank: str) -> bool:
    return rank_index(user_rank) >= rank_index(DISMISS_MIN_RANK)


def can_demote(user_rank: str, user=None) -> bool:
    # Major+ pode rebaixar. ADMINSYSTEM (master) também.
    if user and is_master(user):
        return True
    return rank_index(user_rank) >= rank_index(DEMOTE_MIN_RANK)


def can_register(user_rank: str) -> bool:
    # Pode acessar a tela se estiver no intervalo Alferes..Major-General
    # OU se estiver nas patentes privilegiadas
    if user_rank in REGISTER_PRIVILEGED_CAPS:
        return True
    return rank_index(REGISTER_MIN_RANK) <= rank_index(user_rank) <= rank_index(REGISTER_MAX_RANK)


def promotion_cap_index(user_rank: str) -> int | None:
    cap = PROMOTION_CAPS.get(user_rank)
    if not cap:
        return None
    return rank_index(cap)


def can_act_on(military_rank: str, user_rank: str) -> bool:
    """
    Regra: inferiores NÃO podem fazer ação nenhuma em superiores.
    Se o militar for superior (rank maior), o usuário só pode VER (histórico).
    """
    return rank_index(user_rank) >= rank_index(military_rank)


def can_promote(user_rank: str, user=None) -> bool:
    if user and is_master(user):
        return True
    return user_rank not in PROMOTION_DENY_RANKS and promotion_cap_index(user_rank) is not None


# -----------------------------
# App / DB
# -----------------------------
app = Flask(__name__)
app.config["SQLALCHEMY_DATABASE_URI"] = DB_PATH
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.secret_key = SECRET_KEY

db = SQLAlchemy(app)

# -----------------------------
# Models
# -----------------------------
class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(60), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    rank = db.Column(db.String(60), nullable=False)
    active = db.Column(db.Boolean, default=True)
    must_change_password = db.Column(db.Boolean, default=True)


    def is_officer(self) -> bool:
        return self.active and (is_master(self) or is_officer_rank(self.rank))


class Military(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    habbo_name = db.Column(db.String(80), unique=True, nullable=False)
    real_name = db.Column(db.String(120), nullable=True)
    rank = db.Column(db.String(60), nullable=False)
    status = db.Column(db.String(20), nullable=False, default="Ativo")  # Ativo / Demitido
    enlist_date = db.Column(db.Date, nullable=False, default=date.today)
    dismissed_date = db.Column(db.Date, nullable=True)


class Event(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    military_id = db.Column(db.Integer, db.ForeignKey("military.id"), nullable=False)
    created_by = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    event_type = db.Column(db.String(40), nullable=False)  # registro/promocao/demissao/reconhecimento/aula
    title = db.Column(db.String(120), nullable=False)
    details = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

    military = db.relationship("Military", backref=db.backref("events", lazy=True, order_by="Event.created_at.desc()"))
    author = db.relationship("User")


# -----------------------------
# Auth helpers
# -----------------------------
def current_user():
    uid = session.get("uid")
    if not uid:
        return None
    return db.session.get(User, uid)


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        user = current_user()
        if not user or not user.is_officer():
            flash("Você precisa entrar com uma conta de Oficial.", "danger")
            return redirect(url_for("login"))
        # Se precisar trocar senha, força ir para /alterar_senha
        if getattr(user, "must_change_password", False):
            if request.endpoint not in ("alterar_senha", "logout", "static"):
                return redirect(url_for("alterar_senha"))
        return fn(*args, **kwargs)
    return wrapper


def users_admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        u = current_user()
        if not u or not u.is_officer():
            flash("Você precisa entrar com uma conta de Oficial.", "danger")
            return redirect(url_for("login"))
        if not can_manage_users(u.rank, u):
            flash("Apenas General e Tenente-General podem acessar Usuários.", "danger")
            return redirect(url_for("home"))
        return fn(*args, **kwargs)
    return wrapper


# -----------------------------
# Bootstrap seed + tiny migration
# -----------------------------
def seed_admin():
    """
    Default:
      usuário: admin
      senha:   admin123
      patente: Tenente-General (para já ter acesso a Usuários)
    Troque depois.
    """
    if User.query.count() == 0:
        admin = User(
            username="admin",
            password_hash=generate_password_hash("admin123"),
            rank="ADMINSYSTEM",
            active=True,
            must_change_password=True
        )
        db.session.add(admin)
        db.session.commit()



def migrate_user_password_flag():
    """
    Migração simples: adiciona coluna must_change_password no SQLite antigo, se não existir.
    E garante que usuários existentes tenham o flag definido (True) para forçar troca no próximo login.
    """
    try:
        # Tenta adicionar coluna (SQLite permite ALTER TABLE ADD COLUMN)
        db.session.execute(db.text("ALTER TABLE user ADD COLUMN must_change_password BOOLEAN DEFAULT 1"))
        db.session.commit()
    except Exception:
        db.session.rollback()
    # Garante flag em objetos carregados (para DBs que já têm a coluna ou pós-alter)
    try:
        for u in User.query.all():
            if getattr(u, "must_change_password", None) is None:
                u.must_change_password = True
        db.session.commit()
    except Exception:
        db.session.rollback()

def migrate_rank_names():
    """
    Migração simples: caso exista DB antigo com "Marechal do Exército",
    converte para "Marechal-do-Exército" (novo padrão).
    """
    old = "Marechal do Exército"
    new = "Marechal-do-Exército"
    # Military
    for m in Military.query.filter_by(rank=old).all():
        m.rank = new
    # Users
    for u in User.query.filter_by(rank=old).all():
        u.rank = new
    db.session.commit()


# -----------------------------
# PDF helpers
# -----------------------------
def _pdf_header(c: canvas.Canvas, title: str):
    c.setFont("Helvetica-Bold", 14)
    c.drawString(2 * cm, 28.7 * cm, title)
    c.setFont("Helvetica", 9)
    c.drawString(2 * cm, 28.1 * cm, f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}")


def _pdf_multiline(c: canvas.Canvas, x, y, text, max_width=17*cm, line_height=12):
    words = (text or "").split()
    line = ""
    lines = []
    for w in words:
        test = (line + " " + w).strip()
        if c.stringWidth(test, "Helvetica", 10) <= max_width:
            line = test
        else:
            lines.append(line)
            line = w
    if line:
        lines.append(line)
    for ln in lines:
        c.drawString(x, y, ln)
        y -= line_height
    return y


# -----------------------------
# Routes
# -----------------------------
@app.route("/")
@login_required
def home():
    q = request.args.get("q", "").strip()
    status = request.args.get("status", "Ativo")
    query = Military.query
    if status in ("Ativo", "Demitido"):
        query = query.filter_by(status=status)
    if q:
        like = f"%{q}%"
        query = query.filter((Military.habbo_name.ilike(like)) | (Military.real_name.ilike(like)))
    militares = query.order_by(Military.id.desc()).all()

    u = current_user()
    cap_idx = rank_index("Marechal-do-Exército") if is_master(u) else promotion_cap_index(u.rank)
    rank_map = {r: i for i, r in enumerate(RANKS)}

    return render_template(
        "home.html",
        user=u,
        militares=militares,
        q=q,
        status=status,
        cap_idx=cap_idx,
        ranks=RANKS,
        can_manage_users=can_manage_users(u.rank, u),
        can_register=can_register(u.rank),
        rank_map=rank_map,
    )


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = User.query.filter_by(username=username).first()
        if user and user.active and check_password_hash(user.password_hash, password) and (is_master(user) or is_officer_rank(user.rank)):
            session["uid"] = user.id
            # Força troca de senha no primeiro acesso
            if getattr(user, "must_change_password", False):
                flash("Por segurança, troque sua senha no primeiro acesso.", "warning")
                return redirect(url_for("alterar_senha"))
            flash("Bem-vindo!", "success")
            return redirect(url_for("home"))
        flash("Credenciais inválidas ou usuário não é Oficial.", "danger")
    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    flash("Você saiu do sistema.", "info")
    return redirect(url_for("login"))



@app.route("/alterar_senha", methods=["GET", "POST"])
@login_required
def alterar_senha():
    u = current_user()
    if request.method == "POST":
        atual = request.form.get("current_password", "")
        nova = request.form.get("new_password", "")
        confirm = request.form.get("confirm_password", "")
        # MASTER (admin) também precisa trocar no primeiro acesso, então validamos senha atual normalmente
        if not check_password_hash(u.password_hash, atual):
            flash("Senha atual incorreta.", "danger")
            return redirect(url_for("alterar_senha"))
        if not nova or len(nova) < 6:
            flash("A nova senha deve ter ao menos 6 caracteres.", "danger")
            return redirect(url_for("alterar_senha"))
        if nova != confirm:
            flash("Confirmação não confere.", "danger")
            return redirect(url_for("alterar_senha"))
        u.password_hash = generate_password_hash(nova)
        u.must_change_password = False
        db.session.commit()
        flash("Senha alterada com sucesso!", "success")
        return redirect(url_for("home"))
    return render_template("change_password.html", user=u, can_manage_users=can_manage_users(u.rank, u), can_register=can_register(u.rank))
# --- Military CRUD ---
@app.route("/militares/novo", methods=["GET", "POST"])
@login_required
def novo_militar():
    u = current_user()
    if not can_register(u.rank):
        flash("Você não tem permissão para registrar novos militares.", "danger")
        return redirect(url_for("home"))

    # Limite de patente inicial ao registrar (depende da patente do registrador)
    if is_master(u):
        max_rank_for_new = MASTER_REGISTER_MAX_RANK
    elif u.rank in REGISTER_PRIVILEGED_CAPS:
        max_rank_for_new = REGISTER_PRIVILEGED_CAPS[u.rank]
    else:
        max_rank_for_new = REGISTER_NEW_MAX_RANK

    if request.method == "POST":
        habbo_name = request.form.get("habbo_name", "").strip()
        real_name = request.form.get("real_name", "").strip() or None
        rank = request.form.get("rank", "").strip()
        if not habbo_name or rank not in RANKS:
            flash("Preencha nome no Habbo e uma patente válida.", "danger")
            return redirect(url_for("novo_militar"))

        # Limite de patente inicial ao registrar
        if rank_index(rank) > rank_index(max_rank_for_new):
            flash(f"Ao registrar, a patente inicial máxima permitida é {max_rank_for_new}.", "danger")
            return redirect(url_for("novo_militar"))

        if Military.query.filter_by(habbo_name=habbo_name).first():
            flash("Já existe um militar com esse nick do Habbo.", "danger")
            return redirect(url_for("novo_militar"))

        m = Military(habbo_name=habbo_name, real_name=real_name, rank=rank, status="Ativo")
        db.session.add(m)
        db.session.commit()

        ev = Event(
            military_id=m.id,
            created_by=u.id,
            event_type="registro",
            title=f"Registro como {rank}",
            details=f"Militar registrado no sistema. Nick Habbo: {habbo_name}"
        )
        db.session.add(ev)
        db.session.commit()

        flash("Militar registrado!", "success")
        return redirect(url_for("militar_detalhe", mid=m.id))

    allowed_ranks = [r for r in RANKS if rank_index(r) <= rank_index(max_rank_for_new)]

    return render_template(
        "militar_novo.html",
        user=u,
        ranks=allowed_ranks,
        can_manage_users=can_manage_users(u.rank, u),
        can_register=True,
    )


@app.route("/militares/<int:mid>")
@login_required
def militar_detalhe(mid):
    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    u = current_user()
    cap_idx = rank_index("Marechal-do-Exército") if is_master(u) else promotion_cap_index(u.rank)

    rank_map = {r: i for i, r in enumerate(RANKS)}

    # Inferiores não agem em superiores
    can_act = can_act_on(m.rank, u.rank)

    return render_template(
        "militar_detalhe.html",
        user=u,
        m=m,
        ranks=RANKS,
        cap_idx=cap_idx,
        can_dismiss=can_dismiss(u.rank),
        can_demote=can_demote(u.rank, u),
        can_promote=can_promote(u.rank, u),
        can_act=can_act,
        can_manage_users=can_manage_users(u.rank, u),
        can_register=can_register(u.rank),
        rank_map=rank_map,
    )


@app.route("/militares/<int:mid>/promover", methods=["POST"])
@login_required
def promover(mid):
    u = current_user()
    if not can_promote(u.rank, u):
        flash("Sua patente não tem permissão para promover.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    # Inferiores não podem agir em superiores (MASTER ignora)
    if not is_master(u) and not can_act_on(m.rank, u.rank):
        flash("Inferiores não podem agir em superiores (somente ver histórico).", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if m.status != "Ativo":
        flash("Não é possível promover um militar demitido.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    cap_idx = rank_index("Marechal-do-Exército") if is_master(u) else promotion_cap_index(u.rank)
    if cap_idx is None:
        flash("Sua patente não tem permissão para promover.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    new_rank = request.form.get("new_rank", "").strip()
    reason = request.form.get("reason", "").strip()

    if new_rank not in RANKS:
        flash("Patente inválida.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if rank_index(new_rank) <= rank_index(m.rank):
        flash("A nova patente deve ser superior à patente atual.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if rank_index(new_rank) > cap_idx:
        flash("Você não tem permissão para promover até essa patente.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    old = m.rank
    m.rank = new_rank
    db.session.commit()

    ev = Event(
        military_id=m.id,
        created_by=u.id,
        event_type="promocao",
        title=f"Promoção: {old} → {new_rank}",
        details=reason or None
    )
    db.session.add(ev)
    db.session.commit()

    flash("Promoção registrada!", "success")
    return redirect(url_for("militar_detalhe", mid=mid))


@app.route("/militares/<int:mid>/rebaixar", methods=["POST"])
@login_required
def rebaixar(mid):
    u = current_user()
    if not can_demote(u.rank, u):
        flash("Apenas Major ou superior pode rebaixar.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    if not can_act_on(m.rank, u.rank) and not is_master(u):
        flash("Inferiores não podem agir em superiores (somente ver histórico).", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if m.status != "Ativo":
        flash("Não é possível rebaixar um militar demitido.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    new_rank = request.form.get("new_rank", "").strip()
    reason = request.form.get("reason", "").strip()

    if new_rank not in RANKS:
        flash("Patente inválida.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if rank_index(new_rank) >= rank_index(m.rank):
        flash("A nova patente deve ser inferior à patente atual.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    old = m.rank
    m.rank = new_rank
    db.session.commit()

    ev = Event(
        military_id=m.id,
        created_by=u.id,
        event_type="rebaixamento",
        title=f"Rebaixamento: {old} → {new_rank}",
        details=reason or None
    )
    db.session.add(ev)
    db.session.commit()

    flash("Rebaixamento registrado!", "warning")
    return redirect(url_for("militar_detalhe", mid=mid))

    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    if not can_act_on(m.rank, u.rank):
        flash("Inferiores não podem agir em superiores (somente ver histórico).", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if m.status != "Ativo":
        flash("Não é possível promover um militar demitido.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    cap_idx = rank_index("Marechal-do-Exército") if is_master(u) else promotion_cap_index(u.rank)
    if cap_idx is None:
        flash("Sua patente não tem permissão para promover.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    new_rank = request.form.get("new_rank", "").strip()
    reason = request.form.get("reason", "").strip()

    if new_rank not in RANKS:
        flash("Patente inválida.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if rank_index(new_rank) <= rank_index(m.rank):
        flash("A nova patente deve ser superior à patente atual.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if rank_index(new_rank) > cap_idx:
        flash("Você não tem permissão para promover até essa patente.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    old = m.rank
    m.rank = new_rank
    db.session.commit()

    ev = Event(
        military_id=m.id,
        created_by=u.id,
        event_type="promocao",
        title=f"Promoção: {old} → {new_rank}",
        details=reason or None
    )
    db.session.add(ev)
    db.session.commit()

    flash("Promoção registrada!", "success")
    return redirect(url_for("militar_detalhe", mid=mid))


@app.route("/militares/<int:mid>/demitir", methods=["POST"])
@login_required
def demitir(mid):
    u = current_user()
    if not can_dismiss(u.rank):
        flash("Apenas Coronel ou superior pode demitir.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    if not can_act_on(m.rank, u.rank):
        flash("Inferiores não podem agir em superiores (somente ver histórico).", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    if m.status == "Demitido":
        flash("Este militar já está demitido.", "info")
        return redirect(url_for("militar_detalhe", mid=mid))

    reason = request.form.get("reason", "").strip()
    m.status = "Demitido"
    m.dismissed_date = date.today()
    db.session.commit()

    ev = Event(
        military_id=m.id,
        created_by=u.id,
        event_type="demissao",
        title="Demissão",
        details=reason or None
    )
    db.session.add(ev)
    db.session.commit()

    flash("Demissão registrada!", "warning")
    return redirect(url_for("militar_detalhe", mid=mid))


@app.route("/militares/<int:mid>/reconhecer", methods=["POST"])
@login_required
def reconhecer(mid):
    u = current_user()
    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    if not can_act_on(m.rank, u.rank):
        flash("Inferiores não podem agir em superiores (somente ver histórico).", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    titulo = request.form.get("title", "").strip()
    detalhes = request.form.get("details", "").strip()
    if not titulo:
        flash("Informe um título para o reconhecimento.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    ev = Event(
        military_id=m.id,
        created_by=u.id,
        event_type="reconhecimento",
        title=titulo,
        details=detalhes or None
    )
    db.session.add(ev)
    db.session.commit()

    flash("Reconhecimento registrado!", "success")
    return redirect(url_for("militar_detalhe", mid=mid))


@app.route("/militares/<int:mid>/aula", methods=["POST"])
@login_required
def relatorio_aula(mid):
    u = current_user()
    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    if not can_act_on(m.rank, u.rank):
        flash("Inferiores não podem agir em superiores (somente ver histórico).", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    assunto = request.form.get("assunto", "").strip()
    resultado = request.form.get("resultado", "").strip()
    if not assunto:
        flash("Informe o assunto da aula.", "danger")
        return redirect(url_for("militar_detalhe", mid=mid))

    ev = Event(
        military_id=m.id,
        created_by=u.id,
        event_type="aula",
        title=f"Aula: {assunto}",
        details=resultado or None
    )
    db.session.add(ev)
    db.session.commit()

    flash("Relatório de aula registrado!", "success")
    return redirect(url_for("militar_detalhe", mid=mid))


# --- Public (no login) ---
@app.route("/publico", methods=["GET"])
def publico_busca():
    q = request.args.get("q", "").strip()
    resultado = None
    if q:
        if q.isdigit():
            resultado = db.session.get(Military, int(q))
        if resultado is None:
            resultado = Military.query.filter_by(habbo_name=q).first()
    return render_template("public_search.html", q=q, m=resultado)


@app.route("/publico/<string:habbo_name>")
def publico_ficha(habbo_name):
    m = Military.query.filter_by(habbo_name=habbo_name).first()
    if not m:
        abort(404)
    return render_template("public_ficha.html", m=m)


# --- Users (apenas General / Tenente-General) ---
@app.route("/usuarios")
@users_admin_required
def usuarios():
    users = User.query.order_by(User.id.desc()).all()
    return render_template(
        "users.html",
        user=current_user(),
        users=users,
        officer_ranks=sorted(OFFICER_RANKS, key=rank_index),
        can_manage_users=True,
        can_register=can_register(current_user().rank),
    )


@app.route("/usuarios/novo", methods=["GET", "POST"])
@users_admin_required
def usuarios_novo():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        rank = request.form.get("rank", "").strip()
        if not username or not password or rank not in OFFICER_RANKS:
            flash("Preencha usuário, senha e selecione uma patente de Oficial.", "danger")
            return redirect(url_for("usuarios_novo"))

        if User.query.filter_by(username=username).first():
            flash("Já existe um usuário com esse nome.", "danger")
            return redirect(url_for("usuarios_novo"))

        u = User(username=username, password_hash=generate_password_hash(password), rank=rank, active=True, must_change_password=True)
        db.session.add(u)
        db.session.commit()

        # Ao criar usuário, registrar automaticamente como militar (Nick Habbo = usuário)
        existing_m = Military.query.filter_by(habbo_name=username).first()
        if not existing_m:
            m = Military(habbo_name=username, real_name=None, rank=rank, status="Ativo")
            db.session.add(m)
            db.session.commit()
            ev = Event(
                military_id=m.id,
                created_by=current_user().id,
                event_type="registro",
                title=f"Registro como {rank} (via criação de usuário)",
                details="Registro automático ao criar usuário de Oficial."
            )
            db.session.add(ev)
            db.session.commit()

        flash("Usuário criado!", "success")
        return redirect(url_for("usuarios"))

    return render_template(
        "user_new.html",
        user=current_user(),
        officer_ranks=sorted(OFFICER_RANKS, key=rank_index),
        can_manage_users=True,
        can_register=can_register(current_user().rank),
    )


@app.route("/usuarios/<int:uid>/toggle", methods=["POST"])
@users_admin_required
def usuarios_toggle(uid):
    u = db.session.get(User, uid)
    if not u:
        abort(404)
    if u.id == current_user().id:
        flash("Você não pode desativar sua própria conta.", "danger")
        return redirect(url_for("usuarios"))
    u.active = not u.active
    db.session.commit()
    flash("Status atualizado.", "info")
    return redirect(url_for("usuarios"))


@app.route("/usuarios/<int:uid>/senha", methods=["POST"])
@users_admin_required
def usuarios_senha(uid):
    u = db.session.get(User, uid)
    if not u:
        abort(404)
    newpass = request.form.get("newpass", "")
    if not newpass or len(newpass) < 6:
        flash("A senha deve ter ao menos 6 caracteres.", "danger")
        return redirect(url_for("usuarios"))
    u.password_hash = generate_password_hash(newpass)
    u.must_change_password = True
    db.session.commit()
    flash("Senha atualizada. O usuário será obrigado a trocar no próximo login.", "success")
    return redirect(url_for("usuarios"))


# --- Reports ---
@app.route("/relatorios")
@login_required
def relatorios():
    total_ativos = Military.query.filter_by(status="Ativo").count()
    total_demitidos = Military.query.filter_by(status="Demitido").count()
    ultimos = Event.query.order_by(Event.created_at.desc()).limit(25).all()

    u = current_user()
    rank_map = {r: i for i, r in enumerate(RANKS)}
    return render_template(
        "reports.html",
        user=u,
        total_ativos=total_ativos,
        total_demitidos=total_demitidos,
        ultimos=ultimos,
        can_manage_users=can_manage_users(u.rank, u),
        can_register=can_register(u.rank),
        rank_map=rank_map,
    )


@app.route("/relatorios/export/xlsx")
@login_required
def export_relatorios_xlsx():
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Militares"

    ws1.append(["ID", "Nick Habbo", "Nome", "Patente", "Status", "Data Alistamento", "Data Demissão"])
    for m in Military.query.order_by(Military.id.asc()).all():
        ws1.append([
            m.id, m.habbo_name, m.real_name or "",
            m.rank, m.status,
            m.enlist_date.strftime("%d/%m/%Y") if m.enlist_date else "",
            m.dismissed_date.strftime("%d/%m/%Y") if m.dismissed_date else ""
        ])

    ws2 = wb.create_sheet("Eventos (últimos 200)")
    ws2.append(["Data/Hora", "Tipo", "Militar", "Título", "Detalhes", "Autor (Oficial)"])
    for e in Event.query.order_by(Event.created_at.desc()).limit(200).all():
        ws2.append([
            e.created_at.strftime("%d/%m/%Y %H:%M"),
            e.event_type,
            e.military.habbo_name,
            e.title,
            e.details or "",
            f"{e.author.username} ({e.author.rank})"
        ])

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    fname = f"relatorios_exercito_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(bio, as_attachment=True, download_name=fname, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/relatorios/export/pdf")
@login_required
def export_relatorios_pdf():
    bio = BytesIO()
    c = canvas.Canvas(bio, pagesize=A4)
    _pdf_header(c, "Relatório — Exército PT (Habbo)")

    y = 26.8 * cm
    c.setFont("Helvetica-Bold", 11)
    ativos = Military.query.filter_by(status="Ativo").count()
    demit = Military.query.filter_by(status="Demitido").count()
    c.drawString(2*cm, y, f"Militares Ativos: {ativos}   |   Demitidos: {demit}")
    y -= 0.8*cm

    c.setFont("Helvetica-Bold", 10)
    c.drawString(2*cm, y, "Últimos 25 eventos")
    y -= 0.6*cm
    c.setFont("Helvetica", 9)

    for e in Event.query.order_by(Event.created_at.desc()).limit(25).all():
        line = f"{e.created_at.strftime('%d/%m %H:%M')} • {e.event_type} • {e.military.habbo_name} • {e.title} • {e.author.username}"
        if y < 2.2*cm:
            c.showPage()
            _pdf_header(c, "Relatório — Exército PT (Habbo)")
            y = 26.8 * cm
            c.setFont("Helvetica", 9)
        c.drawString(2*cm, y, line[:140])
        y -= 0.5*cm

    c.showPage()
    _pdf_header(c, "Militares Ativos (até 200)")
    y = 26.8*cm
    c.setFont("Helvetica", 9)
    for m in Military.query.filter_by(status="Ativo").order_by(Military.rank.asc()).limit(200).all():
        line = f"#{m.id} • {m.habbo_name} • {m.rank}"
        if y < 2.2*cm:
            c.showPage()
            _pdf_header(c, "Militares Ativos (continuação)")
            y = 26.8 * cm
            c.setFont("Helvetica", 9)
        c.drawString(2*cm, y, line)
        y -= 0.5*cm

    c.save()
    bio.seek(0)
    fname = f"relatorios_exercito_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return send_file(bio, as_attachment=True, download_name=fname, mimetype="application/pdf")


@app.route("/militares/<int:mid>/export/pdf")
@login_required
def export_ficha_pdf(mid):
    m = db.session.get(Military, mid)
    if not m:
        abort(404)

    bio = BytesIO()
    c = canvas.Canvas(bio, pagesize=A4)
    _pdf_header(c, f"Ficha Militar — {m.habbo_name}")

    y = 26.8*cm
    c.setFont("Helvetica-Bold", 11)
    c.drawString(2*cm, y, f"Nick Habbo: {m.habbo_name}")
    y -= 0.6*cm
    c.setFont("Helvetica", 10)
    c.drawString(2*cm, y, f"Nome: {m.real_name or '—'}")
    y -= 0.5*cm
    c.drawString(2*cm, y, f"Patente atual: {m.rank}")
    y -= 0.5*cm
    c.drawString(2*cm, y, f"Status: {m.status}")
    y -= 0.5*cm
    c.drawString(2*cm, y, f"Alistamento: {m.enlist_date.strftime('%d/%m/%Y') if m.enlist_date else '—'}")
    y -= 0.5*cm
    c.drawString(2*cm, y, f"Demissão: {m.dismissed_date.strftime('%d/%m/%Y') if m.dismissed_date else '—'}")
    y -= 0.9*cm

    c.setFont("Helvetica-Bold", 10)
    c.drawString(2*cm, y, "Histórico (mais recente primeiro)")
    y -= 0.6*cm
    c.setFont("Helvetica", 10)

    for e in m.events:
        if y < 3*cm:
            c.showPage()
            _pdf_header(c, f"Ficha Militar — {m.habbo_name} (continuação)")
            y = 26.8*cm
            c.setFont("Helvetica", 10)
        c.setFont("Helvetica-Bold", 10)
        c.drawString(2*cm, y, f"{e.created_at.strftime('%d/%m/%Y %H:%M')} — {e.title}")
        y -= 0.45*cm
        c.setFont("Helvetica", 9)
        c.drawString(2*cm, y, f"Tipo: {e.event_type} | Oficial: {e.author.username} ({e.author.rank})")
        y -= 0.45*cm
        if e.details:
            y = _pdf_multiline(c, 2*cm, y, e.details, max_width=17*cm, line_height=11)
        y -= 0.3*cm

    c.save()
    bio.seek(0)
    fname = f"ficha_{m.habbo_name}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return send_file(bio, as_attachment=True, download_name=fname, mimetype="application/pdf")


# -----------------------------
# Main
# -----------------------------
def init_db():
    db.create_all()
    migrate_rank_names()
    migrate_user_password_flag()
    seed_admin()


if __name__ == "__main__":
    with app.app_context():
        init_db()
    debug = os.environ.get("FLASK_DEBUG", "0") == "1"
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", "5000")), debug=debug)
