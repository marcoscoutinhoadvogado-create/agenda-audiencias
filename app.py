import os, json
from datetime import datetime, date, timedelta
from flask import Flask, render_template, request, redirect, url_for, jsonify
from flask_sqlalchemy import SQLAlchemy
import djen

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "mc-escritorio-2026")
app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get(
    "DATABASE_URL", "sqlite:///audiencias.db"
).replace("postgres://", "postgresql://")
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)

# ── Model ─────────────────────────────────────────────────────────────────────

class Audiencia(db.Model):
    id        = db.Column(db.Integer, primary_key=True)
    data      = db.Column(db.Date,    nullable=False)
    hora      = db.Column(db.String(5))
    advogado  = db.Column(db.String(80))
    cliente   = db.Column(db.String(200))
    tipo      = db.Column(db.String(40))
    vara      = db.Column(db.String(200))
    status    = db.Column(db.String(30), default="Agendada")
    obs       = db.Column(db.Text)
    processo  = db.Column(db.String(30), index=True)   # CNJ, só dígitos
    origem    = db.Column(db.String(20), default="manual")  # manual | excel | djen

    def to_dict(self):
        return {
            "id":       self.id,
            "data":     self.data.strftime("%d/%m/%Y") if self.data else "",
            "data_iso": self.data.isoformat() if self.data else "",
            "hora":     self.hora or "",
            "advogado": self.advogado or "",
            "cliente":  self.cliente or "",
            "tipo":     self.tipo or "",
            "vara":     self.vara or "",
            "status":   self.status or "",
            "obs":      self.obs or "",
            "processo": self.processo or "",
        }


class Publicacao(db.Model):
    """Comunicação do DJEN já baixada. ``djen_id`` impede duplicidade."""
    id          = db.Column(db.Integer, primary_key=True)
    djen_id     = db.Column(db.String(40), unique=True, nullable=False)
    disponibilizada = db.Column(db.Date, index=True)
    tribunal    = db.Column(db.String(10))
    orgao       = db.Column(db.String(250))
    processo    = db.Column(db.String(30), index=True)
    processo_fmt = db.Column(db.String(30))
    tipo_com    = db.Column(db.String(80))
    classe      = db.Column(db.String(150))
    cliente     = db.Column(db.String(200))
    texto       = db.Column(db.Text)
    link        = db.Column(db.String(300))
    # nova = sem audiência | agendada | atualizada | cancelada | revisar
    situacao    = db.Column(db.String(20), default="nova", index=True)
    nota        = db.Column(db.String(300))
    lida        = db.Column(db.Boolean, default=False)
    audiencia_id = db.Column(db.Integer, db.ForeignKey("audiencia.id"))

def migrar_colunas():
    """create_all não altera tabelas existentes: acrescenta colunas novas."""
    from sqlalchemy import inspect, text
    cols = {c["name"] for c in inspect(db.engine).get_columns("audiencia")}
    with db.engine.begin() as conn:
        if "processo" not in cols:
            conn.execute(text("ALTER TABLE audiencia ADD COLUMN processo VARCHAR(30)"))
        if "origem" not in cols:
            conn.execute(text("ALTER TABLE audiencia ADD COLUMN origem VARCHAR(20) DEFAULT 'manual'"))

# ── Import Excel ──────────────────────────────────────────────────────────────

def import_excel(path):
    import openpyxl, datetime as _dt
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb["Planilha1"]
    except Exception as e:
        print("Erro ao abrir Excel:", e)
        return 0
    count = 0
    for row in ws.iter_rows(min_row=4, values_only=True):
        if len(row) < 7: continue
        data_raw = row[0]
        if not data_raw or isinstance(data_raw, str): continue
        if isinstance(data_raw, _dt.datetime): d = data_raw.date()
        elif isinstance(data_raw, _dt.date):   d = data_raw
        else: continue
        hora_raw = row[1]
        if isinstance(hora_raw, _dt.time):     hora = hora_raw.strftime("%H:%M")
        elif isinstance(hora_raw, _dt.datetime): hora = hora_raw.strftime("%H:%M")
        else: hora = str(hora_raw)[:5] if hora_raw else ""
        a = Audiencia(
            data=d, hora=hora,
            advogado=str(row[2] or ""), cliente=str(row[3] or ""),
            tipo=str(row[4] or ""), vara=str(row[5] or ""),
            status=str(row[6] or "Agendada"), obs=str(row[7] or "") if len(row)>7 else ""
        )
        db.session.add(a)
        count += 1
    db.session.commit()
    wb.close()
    return count

# ── Rotas ─────────────────────────────────────────────────────────────────────

@app.route("/")
def dashboard():
    today = date.today()
    monday = today - timedelta(days=today.weekday())
    next_monday = monday + timedelta(weeks=1)

    todas = Audiencia.query.order_by(Audiencia.data, Audiencia.hora).all()
    hoje_count   = sum(1 for a in todas if a.data == today and a.status == "Agendada")
    semana_count = sum(1 for a in todas if a.data and today <= a.data <= today + timedelta(7) and a.status == "Agendada")
    real_count   = sum(1 for a in todas if a.status == "Realizada")
    canc_count   = sum(1 for a in todas if a.status == "Cancelada")

    proximas = [a for a in todas if a.data and a.data >= today and a.status == "Agendada"][:8]

    # semana atual
    week_this = {(monday + timedelta(i)): [] for i in range(7)}
    week_next = {(next_monday + timedelta(i)): [] for i in range(7)}
    for a in todas:
        if a.data in week_this: week_this[a.data].append(a)
        if a.data in week_next: week_next[a.data].append(a)

    return render_template("dashboard.html",
        today=today, hoje=hoje_count, semana=semana_count,
        realizadas=real_count, canceladas=canc_count,
        proximas=proximas, week_this=week_this, week_next=week_next)

@app.route("/audiencias")
def lista():
    status = request.args.get("status", "")
    adv    = request.args.get("adv", "")
    q      = request.args.get("q", "")
    query  = Audiencia.query
    if status: query = query.filter_by(status=status)
    if adv:    query = query.filter_by(advogado=adv)
    if q:
        like = f"%{q}%"
        query = query.filter(
            db.or_(Audiencia.cliente.ilike(like),
                   Audiencia.vara.ilike(like),
                   Audiencia.advogado.ilike(like),
                   Audiencia.obs.ilike(like))
        )
    items = query.order_by(Audiencia.data, Audiencia.hora).all()
    advs  = [r[0] for r in db.session.query(Audiencia.advogado).distinct().all() if r[0]]
    return render_template("lista.html", items=items, advs=advs,
                           status=status, adv=adv, q=q)

@app.route("/nova", methods=["GET","POST"])
def nova():
    prefill = request.args.get("data", date.today().strftime("%Y-%m-%d"))
    if request.method == "POST":
        d = request.form.get("data")
        a = Audiencia(
            data     = datetime.strptime(d, "%Y-%m-%d").date() if d else date.today(),
            hora     = request.form.get("hora",""),
            advogado = request.form.get("advogado",""),
            cliente  = request.form.get("cliente",""),
            tipo     = request.form.get("tipo",""),
            vara     = request.form.get("vara",""),
            status   = request.form.get("status","Agendada"),
            obs      = request.form.get("obs",""),
        )
        db.session.add(a)
        db.session.commit()
        return redirect(url_for("dashboard"))
    return render_template("nova.html", prefill=prefill)

@app.route("/editar/<int:id>", methods=["GET","POST"])
def editar(id):
    a = Audiencia.query.get_or_404(id)
    if request.method == "POST":
        d = request.form.get("data")
        a.data     = datetime.strptime(d, "%Y-%m-%d").date() if d else a.data
        a.hora     = request.form.get("hora", a.hora)
        a.advogado = request.form.get("advogado", a.advogado)
        a.cliente  = request.form.get("cliente", a.cliente)
        a.tipo     = request.form.get("tipo", a.tipo)
        a.vara     = request.form.get("vara", a.vara)
        a.status   = request.form.get("status", a.status)
        a.obs      = request.form.get("obs", a.obs)
        db.session.commit()
        return redirect(url_for("lista"))
    return render_template("nova.html", edit=a, prefill=a.data.strftime("%Y-%m-%d"))

@app.route("/deletar/<int:id>", methods=["POST"])
def deletar(id):
    a = Audiencia.query.get_or_404(id)
    db.session.delete(a)
    db.session.commit()
    return redirect(url_for("lista"))

@app.route("/api/dia/<iso>")
def api_dia(iso):
    try: d = date.fromisoformat(iso)
    except: return jsonify([])
    items = Audiencia.query.filter_by(data=d).order_by(Audiencia.hora).all()
    return jsonify([a.to_dict() for a in items])

@app.route("/api/mes/<int:ano>/<int:mes>")
def api_mes(ano, mes):
    from sqlalchemy import extract
    items = Audiencia.query.filter(
        extract("year", Audiencia.data)==ano,
        extract("month", Audiencia.data)==mes
    ).all()
    dias = list({a.data.day for a in items})
    return jsonify(dias)

# ── DJEN: tratamento das publicações ──────────────────────────────────────────

def _somente_digitos(v):
    return "".join(ch for ch in (v or "") if ch.isdigit())


def tratar_publicacao(pub, info):
    """Aplica na agenda o que a publicação determina. Preenche situacao/nota."""
    if not info:
        pub.situacao, pub.nota = "nova", ""
        return
    acao, d, hora = info["acao"], info["data"], info["hora"]
    abertas = Audiencia.query.filter_by(processo=pub.processo, status="Agendada").all() \
        if pub.processo else []
    rotulo = " · ".join(x for x in (info["tipo"], info["modalidade"]) if x)

    if acao == "cancelada":
        alvo = [a for a in abertas if d is None or a.data == d]
        if len(alvo) == 1:
            alvo[0].status = "Cancelada"
            alvo[0].obs = (alvo[0].obs or "") + f"\n[DJEN {pub.disponibilizada:%d/%m/%Y}] cancelada."
            pub.situacao, pub.audiencia_id = "cancelada", alvo[0].id
            pub.nota = "Audiência marcada como Cancelada."
        else:
            pub.situacao = "revisar"
            pub.nota = "Cancelamento/adiamento detectado; confirme qual audiência."
        return

    if not d:
        pub.situacao = "revisar"
        pub.nota = "Menciona audiência, mas não foi possível ler a data."
        return

    igual = next((a for a in abertas if a.data == d and (not hora or a.hora == hora)), None)
    if igual:
        pub.situacao, pub.audiencia_id = "agendada", igual.id
        pub.nota = "Audiência já cadastrada."
        return
    if acao == "redesignada" and len(abertas) == 1:
        a = abertas[0]
        antiga = f"{a.data:%d/%m/%Y} {a.hora or ''}".strip()
        a.data, a.hora = d, hora or a.hora
        a.obs = (a.obs or "") + f"\n[DJEN {pub.disponibilizada:%d/%m/%Y}] redesignada (antes: {antiga})."
        pub.situacao, pub.audiencia_id = "atualizada", a.id
        pub.nota = f"Remarcada de {antiga}."
        return

    a = Audiencia(
        data=d, hora=hora, advogado=os.environ.get("DJEN_ADVOGADO", ""),
        cliente=pub.cliente or "", tipo=info["tipo"] or "", vara=pub.orgao or "",
        status="Agendada", processo=pub.processo, origem="djen",
        obs=f"Proc. {pub.processo_fmt or pub.processo or ''}" + (f" · {rotulo}" if rotulo else "") +
            f"\n[DJEN {pub.disponibilizada:%d/%m/%Y}]",
    )
    db.session.add(a)
    db.session.flush()
    pub.audiencia_id = a.id
    if acao == "redesignada":
        pub.situacao, pub.nota = "revisar", "Redesignação sem audiência anterior única; criada nova — confira duplicidade."
    else:
        pub.situacao, pub.nota = "agendada", "Audiência criada na agenda."


def sincronizar_djen(dias=3, fetch=None):
    """Baixa as publicações dos últimos ``dias`` e trata as ainda não vistas."""
    hoje = date.today()
    kw = dict(oab=os.environ.get("DJEN_OAB"), uf_oab=os.environ.get("DJEN_UF", "SP"),
              nome_advogado=os.environ.get("DJEN_NOME"),
              tribunal=os.environ.get("DJEN_TRIBUNAL") or None)
    if fetch:
        kw["fetch"] = fetch
    itens = djen.buscar_comunicacoes(hoje - timedelta(days=dias), hoje, **kw)

    res = {"baixadas": len(itens), "novas": 0, "agendadas": 0, "atualizadas": 0,
           "canceladas": 0, "revisar": 0}
    conhecidos = {r[0] for r in db.session.query(Publicacao.djen_id).all()}
    for it in sorted(itens, key=lambda x: x.get("data_disponibilizacao") or ""):
        did = str(it.get("id") or it.get("hash") or "")
        if not did or did in conhecidos:
            continue
        conhecidos.add(did)
        try:
            disp = date.fromisoformat((it.get("data_disponibilizacao") or "")[:10])
        except ValueError:
            disp = hoje
        texto = djen.limpar_html(it.get("texto"))
        pub = Publicacao(
            djen_id=did, disponibilizada=disp, tribunal=it.get("siglaTribunal"),
            orgao=(it.get("nomeOrgao") or "")[:250],
            processo=_somente_digitos(it.get("numero_processo")),
            processo_fmt=it.get("numeroprocessocommascara") or it.get("numero_processo"),
            tipo_com=(it.get("tipoComunicacao") or "")[:80],
            classe=(it.get("nomeClasse") or "")[:150],
            cliente=djen.cliente_da_comunicacao(it)[:200],
            texto=texto, link=(it.get("link") or "")[:300],
        )
        db.session.add(pub)
        tratar_publicacao(pub, djen.interpretar(texto))
        res["novas"] += 1
        chave = {"agendada": "agendadas", "atualizada": "atualizadas",
                 "cancelada": "canceladas", "revisar": "revisar"}.get(pub.situacao)
        if chave:
            res[chave] += 1
    db.session.commit()
    return res


@app.route("/publicacoes")
def publicacoes():
    sit = request.args.get("sit", "")
    q = Publicacao.query
    if sit == "pendentes":
        q = q.filter(Publicacao.lida.is_(False))
    elif sit:
        q = q.filter_by(situacao=sit)
    itens = q.order_by(Publicacao.disponibilizada.desc(), Publicacao.id.desc()).limit(300).all()
    return render_template("publicacoes.html", itens=itens, sit=sit,
                           configurado=bool(os.environ.get("DJEN_OAB") or os.environ.get("DJEN_NOME")))


@app.route("/publicacoes/<int:id>/lida", methods=["POST"])
def publicacao_lida(id):
    p = Publicacao.query.get_or_404(id)
    p.lida = not p.lida
    db.session.commit()
    return redirect(request.referrer or url_for("publicacoes"))


@app.route("/sync", methods=["POST"])
def sync_manual():
    try:
        r = sincronizar_djen(int(request.form.get("dias", 3)))
    except djen.DjenErro as e:
        return render_template("publicacoes.html", itens=[], sit="", erro=str(e),
                               configurado=False), 502
    return redirect(url_for("publicacoes", ok=f"{r['novas']} nova(s): {r['agendadas']} agendada(s), "
                            f"{r['atualizadas']} remarcada(s), {r['canceladas']} cancelada(s), "
                            f"{r['revisar']} p/ revisar"))


@app.route("/api/sync", methods=["GET", "POST"])
def api_sync():
    """Para agendadores (cron do Railway etc.): /api/sync?token=SYNC_TOKEN&dias=3"""
    token = os.environ.get("SYNC_TOKEN")
    if not token or request.values.get("token") != token:
        return jsonify({"erro": "não autorizado"}), 401
    try:
        return jsonify(sincronizar_djen(int(request.values.get("dias", 3))))
    except djen.DjenErro as e:
        return jsonify({"erro": str(e)}), 502


@app.route("/importar", methods=["POST"])
def importar():
    EXCEL = r"G:\Meu Drive\escritorio MC Novo\aUDIENCIAS 1.0.xlsx"
    n = import_excel(EXCEL)
    return jsonify({"importados": n})

# ── Init ──────────────────────────────────────────────────────────────────────

with app.app_context():
    db.create_all()
    migrar_colunas()
    if Audiencia.query.count() == 0:
        EXCEL = r"G:\Meu Drive\escritorio MC Novo\aUDIENCIAS 1.0.xlsx"
        if os.path.exists(EXCEL):
            n = import_excel(EXCEL)
            print(f"Importados {n} registros do Excel.")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
