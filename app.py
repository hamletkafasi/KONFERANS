\
import os
from datetime import datetime as dt, timedelta, date
from collections import defaultdict
from io import BytesIO

from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, login_user, logout_user, login_required, current_user, UserMixin
from werkzeug.security import generate_password_hash, check_password_hash

from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

import pandas as pd
from openpyxl.utils.dataframe import dataframe_to_rows

app = Flask(__name__)
app.config['SECRET_KEY'] = os.getenv('SECRET_KEY','dev-secret')
app.config['SQLALCHEMY_DATABASE_URI'] = os.getenv('DATABASE_URL','sqlite:///data.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"

SLOT_CHOICES = [
    "08:30–09:10","09:30–10:00","10:10–10:50","11:00–11:40",
    "11:50–12:30","13:20–14:00","14:10–14:50","15:55–16:35"
]

class User(db.Model, UserMixin):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password_hash = db.Column(db.String(200), nullable=False)
    full_name = db.Column(db.String(120), nullable=False)
    branch = db.Column(db.String(120), nullable=False)
    role = db.Column(db.String(20), default="user")
    approved = db.Column(db.Boolean, default=False)

    def set_password(self, pw): self.password_hash = generate_password_hash(pw)
    def check_password(self, pw): return check_password_hash(self.password_hash, pw)

class Request(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    requester_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    date = db.Column(db.Date, nullable=False)
    slot = db.Column(db.String(20), nullable=False)
    reason = db.Column(db.Text, nullable=False)
    status = db.Column(db.String(20), default="pending")
    decider_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    reject_reason = db.Column(db.Text)

    requester = db.relationship("User", foreign_keys=[requester_id])
    decider = db.relationship("User", foreign_keys=[decider_id])

class Block(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    staff_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    date = db.Column(db.Date, nullable=False)
    slot = db.Column(db.String(20), nullable=False)
    reason = db.Column(db.Text, nullable=False)
    staff = db.relationship("User")

class Notification(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    message = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=dt.utcnow)
    read = db.Column(db.Boolean, default=False)
    user = db.relationship('User')

@login_manager.user_loader
def load_user(uid): return User.query.get(int(uid))

def require_role(*roles):
    def decorator(fn):
        from functools import wraps
        @wraps(fn)
        def wrapper(*a, **kw):
            if not current_user.is_authenticated: return login_manager.unauthorized()
            if current_user.role not in roles:
                flash("Bu sayfa için yetkiniz yok.")
                return redirect(url_for("index"))
            return fn(*a, **kw)
        return wrapper
    return decorator

@app.template_filter("tr_status")
def tr_status(s):
    return {"pending":"Bekliyor","approved":"Onaylı","rejected":"Reddedildi"}.get(s, s)

@app.context_processor
def inject_counts():
    try:
        cnt = Notification.query.filter_by(user_id=current_user.id, read=False).count() if current_user.is_authenticated else 0
    except Exception:
        cnt = 0
    return dict(unread_count=cnt, dt=dt)

def month_calendar(any_day:date):
    first = any_day.replace(day=1)
    start = first - timedelta(days=(first.weekday() if first.weekday()!=0 else 0))
    matrix = []
    d = start
    for _ in range(6):
        week = [d + timedelta(days=i) for i in range(7)]
        matrix.append(week)
        d = d + timedelta(days=7)
    return matrix

def tr_holidays_for_year(y):
    try:
        import holidays
        tr = holidays.country_holidays("TR", years=[y])
        return {d for d in tr.keys()}
    except Exception:
        return set()

def nearest_upcoming_holiday(today:date):
    try:
        import holidays
        tr = holidays.country_holidays("TR", years=range(today.year, today.year+2))
        future = sorted([d for d in tr.keys() if d >= today])
        if future:
            d = future[0]
            return {"date": d, "name": tr[d]}
    except Exception:
        pass
    return None

@app.route("/")
def index():
    date_str = request.args.get("date")
    day = dt.strptime(date_str, "%Y-%m-%d").date() if date_str else dt.today().date()

    day_status = {}
    blocks = {(b.date, b.slot) for b in Block.query.filter_by(date=day).all()}
    approved = {(r.date, r.slot) for r in Request.query.filter_by(date=day, status="approved").all()}
    pending = {(r.date, r.slot) for r in Request.query.filter_by(date=day, status="pending").all()}
    for s in SLOT_CHOICES:
        key = (day, s)
        if key in blocks: day_status[s] = "blocked"
        elif key in approved: day_status[s] = "approved"
        elif key in pending: day_status[s] = "pending"
        else: day_status[s] = "available"

    mm = month_calendar(day)
    day_summary = {}
    holidays = tr_holidays_for_year(day.year)
    for week in mm:
        for d in week:
            sums = {"approved":0,"pending":0,"blocked":0,"available":0}
            bset = {(b.slot) for b in Block.query.filter_by(date=d).all()}
            aset = {(r.slot) for r in Request.query.filter_by(date=d, status='approved').all()}
            pset = {(r.slot) for r in Request.query.filter_by(date=d, status='pending').all()}
            for s in SLOT_CHOICES:
                if s in bset: sums["blocked"] += 1
                elif s in aset: sums["approved"] += 1
                elif s in pset: sums["pending"] += 1
                else: sums["available"] += 1
            day_summary[d] = sums

    next_h = nearest_upcoming_holiday(dt.today().date())
    first = day.replace(day=1)
    prev_month = (first - timedelta(days=1)).replace(day=1)
    next_month = (first + timedelta(days=32)).replace(day=1)

    return render_template("index.html",
        title="Salon Durumu",
        selected_date=day,
        slots=SLOT_CHOICES,
        day_status=day_status,
        month_matrix=mm,
        day_summary=day_summary,
        holidays=holidays,
        next_holiday=next_h,
        prev_month_date=prev_month,
        next_month_date=next_month
    )

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        u = User.query.filter_by(username=request.form["username"]).first()
        if not u or not u.check_password(request.form["password"]):
            flash("Kullanıcı adı veya şifre hatalı.")
            return redirect(url_for("login"))
        if not u.approved:
            flash("Hesabınız henüz admin tarafından onaylanmadı.")
            return redirect(url_for("login"))
        login_user(u)
        return redirect(url_for("index"))
    return render_template("login.html", title="Giriş")

@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("index"))

@app.route("/register", methods=["GET","POST"])
def register():
    if request.method == "POST":
        full_name = request.form["full_name"].strip()
        username = request.form["username"].strip()
        branch = request.form["branch"].strip()
        pw = request.form["password"]; pw2 = request.form["password2"]
        if pw != pw2:
            flash("Şifreler uyuşmuyor."); return redirect(url_for("register"))
        if User.query.filter_by(username=username).first():
            flash("Bu kullanıcı adı zaten kayıtlı."); return redirect(url_for("register"))
        u = User(username=username, full_name=full_name, branch=branch, role="user", approved=False)
        u.set_password(pw)
        db.session.add(u); db.session.commit()
        flash("Kayıt alındı. Admin onayı sonrası giriş yapabilirsiniz.")
        return redirect(url_for("login"))
    return render_template("register.html", title="Kayıt Ol")

@app.route("/requests/mine")
@login_required
def my_requests():
    rows = Request.query.filter_by(requester_id=current_user.id).order_by(Request.date.desc()).all()
    return render_template("my_requests.html", rows=rows, title="Taleplerim")

@app.route("/requests/create", methods=["POST"])
@login_required
def create_request():
    day = dt.strptime(request.form["date"], "%Y-%m-%d").date()
    reason = request.form.get("reason","").strip()
    slots = request.form.getlist("slots")
    if not slots:
        flash("En az bir saat seçmelisiniz."); return redirect(url_for("index", date=day.strftime("%Y-%m-%d")))
    for s in slots:
        if Block.query.filter_by(date=day, slot=s).first(): continue
        if Request.query.filter_by(date=day, slot=s, status="approved").first(): continue
        r = Request(requester_id=current_user.id, date=day, slot=s, reason=reason, status="pending")
        db.session.add(r)
    db.session.commit()
    flash("Talebiniz oluşturuldu.")
    return redirect(url_for("my_requests"))

@app.route("/staff")
@login_required
@require_role("staff","admin")
def staff_panel():
    pending = Request.query.filter_by(status="pending").order_by(Request.date.asc()).all()
    blocks = Block.query.order_by(Block.date.desc()).all()
    return render_template("staff.html", pending=pending, blocks=blocks, slots=SLOT_CHOICES, title="Yetkili Paneli")

@app.route("/staff/approve/<int:rid>", methods=["POST"])
@login_required
@require_role("staff","admin")
def approve_request(rid):
    r = Request.query.get_or_404(rid)
    r.status = "approved"
    r.decider_id = current_user.id
    db.session.add(Notification(user_id=r.requester_id, message=f"{r.date.strftime('%d.%m.%Y')} {r.slot} talebiniz ONAYLANDI"))
    db.session.commit()
    flash("Talep onaylandı.")
    return redirect(url_for("staff_panel"))

@app.route("/staff/reject/<int:rid>", methods=["POST"])
@login_required
@require_role("staff","admin")
def reject_request(rid):
    r = Request.query.get_or_404(rid)
    reason = request.form.get("reason","").strip()
    if not reason:
        flash("Red gerekçesi zorunludur."); return redirect(url_for("staff_panel"))
    r.status = "rejected"
    r.decider_id = current_user.id
    r.reject_reason = reason
    db.session.add(Notification(user_id=r.requester_id, message=f"{r.date.strftime('%d.%m.%Y')} {r.slot} talebiniz reddedildi: {reason}"))
    db.session.commit()
    flash("Talep reddedildi.")
    return redirect(url_for("staff_panel"))

@app.route("/staff/block", methods=["POST"])
@login_required
@require_role("staff","admin")
def block_slots():
    date_str = request.form.get("date")
    slots = request.form.getlist("slots")
    reason = request.form.get("reason","").strip()
    confirm = request.form.get("confirm")

    if not (date_str and slots and reason):
        flash("Tarih, gerekçe ve en az bir saat seçin."); return redirect(url_for("staff_panel"))
    day = dt.strptime(date_str, "%Y-%m-%d").date()

    impacted = Request.query.filter(Request.date==day, Request.slot.in_(slots), Request.status.in_(["pending","approved"]))\
        .order_by(Request.date.asc()).all()
    if impacted and not confirm:
        return render_template("confirm_block.html", impacted=impacted, date_str=date_str, slots=slots, reason=reason)

    for s in slots:
        if s not in SLOT_CHOICES: continue
        if not Block.query.filter_by(date=day, slot=s).first():
            db.session.add(Block(staff_id=current_user.id, date=day, slot=s, reason=reason))

    for r in impacted:
        r.status = "rejected"; r.reject_reason = f"Blok: {reason}"; r.decider_id = current_user.id
        db.session.add(Notification(user_id=r.requester_id, message=f"{r.date.strftime('%d.%m.%Y')} {r.slot} talebiniz blok nedeniyle reddedildi: {reason}"))
    db.session.commit()
    flash("Bloklar eklendi. Etkilenen talepler reddedildi ve bilgilendirildi.")
    return redirect(url_for("staff_panel"))

@app.route("/staff/unblock/<int:bid>", methods=["POST"])
@login_required
@require_role("staff","admin")
def unblock(bid):
    b = Block.query.get_or_404(bid)
    db.session.delete(b); db.session.commit()
    flash("Blok kaldırıldı.")
    return redirect(url_for("staff_panel"))

@app.route("/admin")
@login_required
@require_role("admin")
def admin_panel():
    new_users = User.query.filter_by(approved=False).all()
    users = User.query.order_by(User.full_name.asc()).all()
    return render_template("admin.html", new_users=new_users, users=users, title="Admin")

@app.route("/admin/users/<int:uid>/approve", methods=["POST"])
@login_required
@require_role("admin")
def approve_user(uid):
    u = User.query.get_or_404(uid)
    u.approved = True; db.session.commit()
    flash("Kullanıcı onaylandı.")
    return redirect(url_for("admin_panel"))

@app.route("/admin/users/<int:uid>/toggle-role", methods=["POST"])
@login_required
@require_role("admin")
def toggle_role(uid):
    u = User.query.get_or_404(uid)
    u.role = "staff" if u.role=="user" else ("admin" if u.role=="staff" else "user")
    db.session.commit(); flash("Rol güncellendi.")
    return redirect(url_for("admin_panel"))

@app.route("/admin/users/<int:uid>/reset", methods=["POST"])
@login_required
@require_role("admin")
def reset_password(uid):
    u = User.query.get_or_404(uid)
    pw = request.form.get("password","").strip()
    if not pw: flash("Şifre boş olamaz."); return redirect(url_for("admin_panel"))
    u.set_password(pw); db.session.commit(); flash("Şifre sıfırlandı.")
    return redirect(url_for("admin_panel"))

@app.route("/admin/users/<int:uid>/delete", methods=["POST"])
@login_required
@require_role("admin")
def delete_user(uid):
    u = User.query.get_or_404(uid)
    db.session.delete(u); db.session.commit(); flash("Kullanıcı silindi.")
    return redirect(url_for("admin_panel"))

@app.route("/notifications")
@login_required
def notifications():
    notes = Notification.query.filter_by(user_id=current_user.id).order_by(Notification.created_at.desc()).all()
    return render_template("notifications.html", notes=notes, title="Bildirimler")

@app.route("/notifications/read-all", methods=["POST"])
@login_required
def notifications_read_all():
    Notification.query.filter_by(user_id=current_user.id, read=False).update({Notification.read: True})
    db.session.commit()
    flash("Bildirimler okundu olarak işaretlendi.")
    return redirect(url_for("notifications"))

@app.route("/export/excel")
@login_required
@require_role("staff","admin")
def export_excel():
    d1 = dt.strptime(request.args.get("from"), "%Y-%m-%d").date()
    d2 = dt.strptime(request.args.get("to"), "%Y-%m-%d").date()
    q = Request.query.filter(Request.date>=d1, Request.date<=d2).order_by(Request.date.asc()).all()
    rows = [{
        "Tarih": r.date.strftime("%d.%m.%Y"),
        "Saat": r.slot,
        "Ad Soyad": r.requester.full_name,
        "Kullanıcı": r.requester.username,
        "Branş": r.requester.branch,
        "Durum": {"pending":"Bekliyor","approved":"Onaylı","rejected":"Reddedildi"}[r.status],
        "Gerekçe": r.reason,
        "Yanıt": r.reject_reason or ""
    } for r in q]

    df = pd.DataFrame(rows)
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active; ws.title = "Talepler"
    ws.freeze_panes = "A2"
    if not df.empty:
        from openpyxl.utils.dataframe import dataframe_to_rows
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)
        for col in ws.columns:
            maxlen = max(len(str(c.value)) if c.value else 0 for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(12, maxlen+2), 40)

    cover = wb.create_sheet("Kapak", 0)
    cover["A1"] = "TED Konferans Salonu Raporu"
    cover["A2"] = f"Aralık: {d1.strftime('%d.%m.%Y')} - {d2.strftime('%d.%m.%Y')}"
    try:
        from openpyxl.drawing.image import Image as XLImage
        logo_p = os.path.join(os.path.dirname(__file__), 'static', 'img', 'logo.png')
        if os.path.exists(logo_p):
            img = XLImage(logo_p); img.width = 200; img.height = 60
            cover.add_image(img, "D1")
    except Exception:
        pass

    bio = BytesIO(); wb.save(bio); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name=f"rapor_{d1}_{d2}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/export/pdf")
@login_required
@require_role("staff","admin")
def export_pdf():
    d1 = dt.strptime(request.args.get("from"), "%Y-%m-%d").date()
    d2 = dt.strptime(request.args.get("to"), "%Y-%m-%d").date()
    q = Request.query.filter(Request.date>=d1, Request.date<=d2).order_by(Request.date.asc()).all()

    bio = BytesIO()
    c = canvas.Canvas(bio, pagesize=A4)
    w,h = A4

    font_main = "Helvetica"
    try:
        font_path = os.path.join(os.path.dirname(__file__), "static", "fonts", "DejaVuSans.ttf")
        if os.path.exists(font_path):
            pdfmetrics.registerFont(TTFont("DejaVuSans", font_path))
            font_main = "DejaVuSans"
    except Exception:
        pass

    y = h - 50
    try:
        logo_p = os.path.join(os.path.dirname(__file__), "static", "img", "logo.png")
        if os.path.exists(logo_p):
            c.drawImage(logo_p, 40, y-10, width=64, height=20, preserveAspectRatio=True, mask='auto')
    except Exception:
        pass
    c.setFont(font_main, 12); c.drawString(120, y, "TED Konferans Salonu Raporu")
    c.setFont(font_main, 10); c.drawString(120, y-16, f"Aralık: {d1.strftime('%d.%m.%Y')} - {d2.strftime('%d.%m.%Y')}")
    y -= 40

    c.setFont(font_main, 9)
    c.drawString(40, y, "Tarih"); c.drawString(110, y, "Saat"); c.drawString(180, y, "Ad Soyad"); c.drawString(340, y, "Durum")
    y -= 14; c.line(40, y, w-40, y); y -= 10

    for r in q:
        if y < 60:
            c.showPage(); y = h - 60; c.setFont(font_main, 9)
        c.drawString(40, y, r.date.strftime("%d.%m.%Y"))
        c.drawString(110, y, r.slot)
        c.drawString(180, y, r.requester.full_name)
        c.drawString(340, y, {"pending":"Bekliyor","approved":"Onaylı","rejected":"Reddedildi"}[r.status])
        y -= 14

    c.showPage(); c.save(); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name=f"rapor_{d1}_{d2}.pdf", mimetype="application/pdf")

def init_db():
    db.create_all()
    if not User.query.filter_by(username="admin").first():
        admin = User(username="admin", full_name="Sistem Yöneticisi", branch="Bilişim", role="admin", approved=True)
        admin.set_password("admin123"); db.session.add(admin)
    if not User.query.filter_by(username="staff").first():
        staff = User(username="staff", full_name="Salon Yetkilisi", branch="İdari", role="staff", approved=True)
        staff.set_password("staff123"); db.session.add(staff)
    db.session.commit()

with app.app_context():
    init_db()

if __name__ == "__main__":
    app.run(debug=True)
