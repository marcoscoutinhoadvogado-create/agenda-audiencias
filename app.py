import os, json
from datetime import datetime, date, timedelta
from flask import Flask, render_template, request, redirect, url_for, jsonify
from flask_sqlalchemy import SQLAlchemy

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
        }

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

@app.route("/importar", methods=["POST"])
def importar():
    EXCEL = r"G:\Meu Drive\escritorio MC Novo\aUDIENCIAS 1.0.xlsx"
    n = import_excel(EXCEL)
    return jsonify({"importados": n})

# ── Init ──────────────────────────────────────────────────────────────────────

with app.app_context():
    db.create_all()
    if Audiencia.query.count() == 0:
        EXCEL = r"G:\Meu Drive\escritorio MC Novo\aUDIENCIAS 1.0.xlsx"
        if os.path.exists(EXCEL):
            n = import_excel(EXCEL)
            print(f"Importados {n} registros do Excel.")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
