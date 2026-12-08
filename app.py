import os
from datetime import date, datetime
from functools import wraps

from flask import Flask, request, redirect, url_for, session, flash, render_template_string, send_file
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from sqlalchemy import func, text
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "CHANGE-THIS-SECRET-KEY")
db_url = os.environ.get("DATABASE_URL", "sqlite:///harsh_food_express.db")
if db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)
app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["PERMANENT_SESSION_LIFETIME"] = 60 * 60 * 24 * 7
db = SQLAlchemy(app)

MEALS = ["Breakfast", "Lunch", "Dinner", "Supper"]

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    display_name = db.Column(db.String(120), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="client")
    active = db.Column(db.Boolean, nullable=False, default=True)

class DailyOrder(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    client_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    order_date = db.Column(db.Date, nullable=False)
    breakfast_qty = db.Column(db.Integer, nullable=False, default=0)
    lunch_qty = db.Column(db.Integer, nullable=False, default=0)
    dinner_qty = db.Column(db.Integer, nullable=False, default=0)
    supper_qty = db.Column(db.Integer, nullable=False, default=0)
    remarks = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    client = db.relationship("User", backref="orders")
    __table_args__ = (db.UniqueConstraint("client_id", "order_date", name="uq_client_order_date"),)

class QuantityAddition(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    order_id = db.Column(db.Integer, db.ForeignKey("daily_order.id", ondelete="CASCADE"), nullable=False)
    meal = db.Column(db.String(20), nullable=False)
    quantity = db.Column(db.Integer, nullable=False)
    remarks = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    added_by = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    order = db.relationship("DailyOrder", backref=db.backref("additions", cascade="all, delete-orphan"))
    user = db.relationship("User")

def ensure_admin():
    with app.app_context():
        db.create_all()
        username = os.environ.get("ADMIN_USERNAME", "admin")
        password = os.environ.get("ADMIN_PASSWORD")
        if password and not User.query.filter_by(username=username).first():
            db.session.add(User(username=username, password_hash=generate_password_hash(password),
                                display_name="Harsh Food Express Admin", role="admin"))
            db.session.commit()

@app.before_request
def initialize():
    if not getattr(app, "_db_initialized", False):
        ensure_admin()
        app._db_initialized = True

def login_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        user = db.session.get(User, session["user_id"])
        if not user or not user.active:
            session.clear()
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapped

def admin_required(fn):
    @wraps(fn)
    @login_required
    def wrapped(*args, **kwargs):
        user = db.session.get(User, session["user_id"])
        if user.role != "admin":
            flash("Admin access only.", "error")
            return redirect(url_for("home"))
        return fn(*args, **kwargs)
    return wrapped

def current_user():
    return db.session.get(User, session["user_id"])

def safe_qty(field):
    raw = request.form.get(field, "0").strip()
    try:
        qty = int(raw or 0)
        if qty < 0 or qty > 1000000:
            raise ValueError
        return qty
    except ValueError:
        raise ValueError("Enter a whole number from 0 to 1,000,000.")

BASE = """
<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Harsh Food Express</title>
<style>
:root{--navy:#17324d;--orange:#f28c28;--bg:#f4f6f9;--green:#18864b}
*{box-sizing:border-box}body{margin:0;background:var(--bg);font-family:Arial,sans-serif;color:#263238}
header{background:var(--navy);color:white;padding:16px 4%;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
header h1{font-size:21px;margin:0}.wrap{max-width:1100px;margin:24px auto;padding:0 14px}
.card{background:white;border-radius:12px;padding:20px;margin-bottom:18px;box-shadow:0 2px 10px #142b4410}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:14px}
label{font-weight:600;display:block;margin:8px 0 6px}input,select,textarea{width:100%;padding:11px;border:1px solid #ccd3da;border-radius:7px;font-size:16px}
button,.btn{background:var(--orange);color:#fff;border:0;padding:11px 16px;border-radius:7px;cursor:pointer;text-decoration:none;display:inline-block;font-weight:600}
.btn.secondary,button.secondary{background:var(--navy)}.btn.danger,button.danger{background:#b83232}
table{width:100%;border-collapse:collapse;min-width:620px}th,td{padding:11px;border-bottom:1px solid #e7ebef;text-align:left}th{background:#edf2f6}
.table-wrap{overflow-x:auto}.muted{color:#65727d}.flash{padding:11px;border-radius:7px;margin-bottom:10px;background:#e8f5e9}.flash.error{background:#ffebee}
.actions{display:flex;gap:8px;flex-wrap:wrap}.qty{max-width:150px}.stat{font-size:26px;font-weight:700;color:var(--navy)}
h2{margin-top:0;color:var(--navy)}.right{float:right}
@media(max-width:600px){header h1{font-size:18px}.wrap{margin:14px auto}.card{padding:15px}}
</style></head><body>
<header><h1>Harsh Food Express</h1><div>{{ user.display_name if user else '' }} {% if user %} | <a style="color:white" href="{{ url_for('logout') }}">Logout</a>{% endif %}</div></header>
<div class="wrap">
{% with messages=get_flashed_messages(with_categories=true) %}{% for category,message in messages %}<div class="flash {{ 'error' if category=='error' else '' }}">{{ message }}</div>{% endfor %}{% endwith %}
{{ body|safe }}
</div></body></html>
"""

def page(body, **kwargs):
    return render_template_string(BASE, body=render_template_string(body, user=current_user() if session.get("user_id") else None, **kwargs),
                                  user=current_user() if session.get("user_id") else None)

@app.route("/")
@login_required
def home():
    u = current_user()
    if u.role == "admin":
        return redirect(url_for("dashboard"))
    orders = DailyOrder.query.filter_by(client_id=u.id).order_by(DailyOrder.order_date.desc()).limit(30).all()
    body = """
    <div class="card"><h2>Place Food Quantity Order</h2><p class="muted">Enter quantities only. No food-item menu, prices or rates.</p>
    <form method="post" action="{{ url_for('place_order') }}">
      <label>Order date</label><input type="date" name="order_date" value="{{ today }}" required>
      <div class="grid">
      {% for meal,field in fields %}<div><label>{{ meal }} quantity</label><input class="qty" type="number" min="0" max="1000000" name="{{ field }}" value="0" required></div>{% endfor %}
      </div><label>Remarks</label><textarea name="remarks" rows="2" placeholder="Optional remarks"></textarea><br><br>
      <button type="submit">Submit Order</button></form></div>
    <div class="card"><h2>Your Order History</h2><div class="table-wrap"><table><tr><th>Date</th><th>Breakfast</th><th>Lunch</th><th>Dinner</th><th>Supper</th><th>Remarks</th><th>Action</th></tr>
    {% for o in orders %}<tr><td>{{ o.order_date }}</td><td>{{ totals[o.id][0] }}</td><td>{{ totals[o.id][1] }}</td><td>{{ totals[o.id][2] }}</td><td>{{ totals[o.id][3] }}</td><td>{{ o.remarks or '-' }}</td>
    <td><a class="btn" href="{{ url_for('add_quantity', order_id=o.id) }}">Add Qty</a></td></tr>{% else %}<tr><td colspan="7">No orders yet.</td></tr>{% endfor %}</table></div></div>
    """
    totals = {o.id: order_totals(o) for o in orders}
    return page(body, today=date.today().isoformat(), fields=list(zip(MEALS, ["breakfast_qty","lunch_qty","dinner_qty","supper_qty"])), orders=orders, totals=totals)

def order_totals(order):
    values = [order.breakfast_qty, order.lunch_qty, order.dinner_qty, order.supper_qty]
    for a in order.additions:
        idx = MEALS.index(a.meal)
        values[idx] += a.quantity
    return values

@app.post("/place-order")
@login_required
def place_order():
    u = current_user()
    try:
        order_date = date.fromisoformat(request.form["order_date"])
        quantities = [safe_qty(x) for x in ["breakfast_qty","lunch_qty","dinner_qty","supper_qty"]]
    except (ValueError, KeyError) as e:
        flash(str(e) or "Please enter a valid date and quantities.", "error")
        return redirect(url_for("home"))
    existing = DailyOrder.query.filter_by(client_id=u.id, order_date=order_date).first()
    if existing:
        flash("An order already exists for this date. Use Add Qty to submit additional quantities; the original order is preserved.", "error")
        return redirect(url_for("home"))
    if not any(quantities):
        flash("Enter at least one quantity before submitting.", "error")
        return redirect(url_for("home"))
    o = DailyOrder(client_id=u.id, order_date=order_date, breakfast_qty=quantities[0],
                   lunch_qty=quantities[1], dinner_qty=quantities[2], supper_qty=quantities[3],
                   remarks=request.form.get("remarks","").strip())
    db.session.add(o); db.session.commit()
    flash("Order submitted successfully.")
    return redirect(url_for("home"))

@app.route("/add-quantity/<int:order_id>", methods=["GET","POST"])
@login_required
def add_quantity(order_id):
    o = db.session.get(DailyOrder, order_id)
    u = current_user()
    if not o or (u.role != "admin" and o.client_id != u.id):
        return "Order not found", 404
    if request.method == "POST":
        meal = request.form.get("meal")
        if meal not in MEALS:
            flash("Select a valid meal category.", "error")
            return redirect(request.url)
        try:
            qty = safe_qty("quantity")
            if qty < 1: raise ValueError("Additional quantity must be at least 1.")
        except ValueError as e:
            flash(str(e), "error"); return redirect(request.url)
        db.session.add(QuantityAddition(order_id=o.id, meal=meal, quantity=qty,
                                        remarks=request.form.get("remarks","").strip(), added_by=u.id))
        db.session.commit()
        flash("Additional quantity recorded. The original order was not changed.")
        return redirect(url_for("home") if u.role != "admin" else url_for("dashboard"))
    body = """
    <div class="card"><h2>Add Additional Quantity</h2><p>Order date: <b>{{ o.order_date }}</b> | Client: <b>{{ o.client.display_name }}</b></p>
    <form method="post"><label>Meal category</label><select name="meal" required>{% for m in meals %}<option>{{ m }}</option>{% endfor %}</select>
    <label>Additional quantity</label><input type="number" name="quantity" min="1" max="1000000" required>
    <label>Remarks</label><textarea name="remarks" rows="2"></textarea><br><br><button>Submit Additional Quantity</button> <a class="btn secondary" href="{{ url_for('home') }}">Back</a></form></div>
    """
    return page(body, o=o, meals=MEALS)

@app.route("/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username","").strip().lower()
        user = User.query.filter(func.lower(User.username)==username).first()
        if user and user.active and check_password_hash(user.password_hash, request.form.get("password","")):
            session.clear(); session["user_id"] = user.id; session.permanent = True
            return redirect(url_for("home"))
        flash("Invalid username or password, or account is inactive.", "error")
    body = """<div class="card" style="max-width:420px;margin:55px auto"><h2>Login</h2><form method="post">
    <label>Username</label><input name="username" autocomplete="username" required>
    <label>Password</label><input type="password" name="password" autocomplete="current-password" required><br><br>
    <button style="width:100%">Login</button></form></div>"""
    return page(body)

@app.route("/logout")
def logout():
    session.clear(); return redirect(url_for("login"))

@app.route("/dashboard")
@admin_required
def dashboard():
    day = request.args.get("date", date.today().isoformat())
    try: selected = date.fromisoformat(day)
    except ValueError: selected = date.today(); day = selected.isoformat()
    orders = DailyOrder.query.filter_by(order_date=selected).order_by(DailyOrder.client_id).all()
    rows=[]
    totals=[0,0,0,0]
    for o in orders:
        q=order_totals(o)
        rows.append((o,q))
        totals=[totals[i]+q[i] for i in range(4)]
    body = """
    <div class="card"><h2>Consolidated Dashboard</h2><form method="get" class="actions"><div><label>Select date</label><input type="date" name="date" value="{{ day }}"></div><div style="align-self:end"><button>View Summary</button></div>
    <div style="align-self:end"><a class="btn secondary" href="{{ url_for('export_excel', date=day) }}">Download Excel</a></div></form>
    <div class="grid" style="margin-top:18px">{% for name,val in summary %}<div class="card"><div class="muted">{{ name }}</div><div class="stat">{{ val }}</div></div>{% endfor %}</div>
    <p><b>Grand Total: {{ grand }}</b></p></div>
    <div class="card"><div class="actions" style="justify-content:space-between"><h2>All Client Orders</h2><a class="btn secondary" href="{{ url_for('clients') }}">Manage Clients</a></div>
    <div class="table-wrap"><table><tr><th>Client</th><th>Breakfast</th><th>Lunch</th><th>Dinner</th><th>Supper</th><th>Total</th><th>Remarks</th><th>Actions</th></tr>
    {% for o,q in rows %}<tr><td>{{ o.client.display_name }}</td>{% for v in q %}<td>{{ v }}</td>{% endfor %}<td><b>{{ q|sum }}</b></td><td>{{ o.remarks or '-' }}</td><td class="actions"><a class="btn" href="{{ url_for('admin_edit', order_id=o.id) }}">Edit</a><form method="post" action="{{ url_for('admin_delete', order_id=o.id) }}" onsubmit="return confirm('Delete this complete order and its additions?')"><button class="danger">Delete</button></form></td></tr>
    {% else %}<tr><td colspan="8">No orders for this date.</td></tr>{% endfor %}</table></div></div>
    <div class="card"><h2>Client Accounts</h2><a class="btn" href="{{ url_for('clients') }}">Add / Manage Clients</a> <a class="btn secondary" href="{{ url_for('change_password') }}">Change My Password</a></div>
    """
    return page(body, day=day, rows=rows, summary=list(zip(MEALS,totals)), grand=sum(totals))

@app.route("/clients", methods=["GET","POST"])
@admin_required
def clients():
    if request.method == "POST":
        username=request.form.get("username","").strip().lower()
        display=request.form.get("display_name","").strip()
        password=request.form.get("password","")
        if not username or not display or len(password)<8:
            flash("Enter client name, username and a password of at least 8 characters.", "error")
        elif User.query.filter(func.lower(User.username)==username).first():
            flash("That username already exists.", "error")
        else:
            db.session.add(User(username=username, display_name=display, password_hash=generate_password_hash(password), role="client"))
            db.session.commit(); flash("Client account created.")
        return redirect(url_for("clients"))
    body = """
    <div class="card"><h2>Create Client Login</h2><form method="post" class="grid">
    <div><label>Client name</label><input name="display_name" required></div><div><label>Username</label><input name="username" required></div>
    <div><label>Temporary password (min 8 characters)</label><input type="password" name="password" minlength="8" required></div>
    <div style="align-self:end"><button>Create Client</button></div></form></div>
    <div class="card"><h2>Client Accounts</h2><div class="table-wrap"><table><tr><th>Client</th><th>Username</th><th>Status</th><th>Action</th></tr>
    {% for c in clients %}<tr><td>{{ c.display_name }}</td><td>{{ c.username }}</td><td>{{ 'Active' if c.active else 'Inactive' }}</td><td>
    <form method="post" action="{{ url_for('toggle_client', client_id=c.id) }}"><button class="secondary">{{ 'Deactivate' if c.active else 'Activate' }}</button></form></td></tr>{% endfor %}</table></div>
    <br><a class="btn secondary" href="{{ url_for('dashboard') }}">Back to Dashboard</a></div>
    """
    return page(body, clients=User.query.filter_by(role="client").order_by(User.display_name).all())

@app.post("/clients/<int:client_id>/toggle")
@admin_required
def toggle_client(client_id):
    c=db.session.get(User,client_id)
    if c and c.role=="client":
        c.active=not c.active; db.session.commit(); flash("Client account status updated.")
    return redirect(url_for("clients"))

@app.route("/admin/edit/<int:order_id>", methods=["GET","POST"])
@admin_required
def admin_edit(order_id):
    o=db.session.get(DailyOrder,order_id)
    if not o: return "Order not found",404
    if request.method=="POST":
        try:
            o.breakfast_qty=safe_qty("breakfast_qty"); o.lunch_qty=safe_qty("lunch_qty")
            o.dinner_qty=safe_qty("dinner_qty"); o.supper_qty=safe_qty("supper_qty")
        except ValueError as e:
            flash(str(e),"error"); return redirect(request.url)
        o.remarks=request.form.get("remarks","").strip(); db.session.commit()
        flash("Order updated by Admin.")
        return redirect(url_for("dashboard",date=o.order_date.isoformat()))
    body="""<div class="card"><h2>Admin Edit Order</h2><p>{{ o.client.display_name }} | {{ o.order_date }}</p>
    <form method="post"><div class="grid">{% for meal,field in fields %}<div><label>{{ meal }}</label><input type="number" min="0" name="{{ field }}" value="{{ values[loop.index0] }}" required></div>{% endfor %}</div>
    <label>Remarks</label><textarea name="remarks">{{ o.remarks or '' }}</textarea><br><br><button>Save Changes</button></form>
    <hr><h3>Additional quantity history</h3>{% for a in o.additions %}<p>{{ a.meal }}: +{{ a.quantity }} — {{ a.created_at.strftime('%d-%m-%Y %H:%M') }} — {{ a.user.display_name }} {% if a.remarks %}({{ a.remarks }}){% endif %}</p>{% else %}<p>No additional entries.</p>{% endfor %}</div>"""
    return page(body,o=o,fields=list(zip(MEALS,["breakfast_qty","lunch_qty","dinner_qty","supper_qty"])),
                values=[o.breakfast_qty,o.lunch_qty,o.dinner_qty,o.supper_qty])

@app.post("/admin/delete/<int:order_id>")
@admin_required
def admin_delete(order_id):
    o=db.session.get(DailyOrder,order_id)
    if o:
        day=o.order_date
        QuantityAddition.query.filter_by(order_id=o.id).delete()
        db.session.delete(o); db.session.commit()
        flash("Order and its additional quantity history deleted.")
        return redirect(url_for("dashboard",date=day.isoformat()))
    return redirect(url_for("dashboard"))

@app.route("/change-password", methods=["GET","POST"])
@login_required
def change_password():
    if request.method=="POST":
        old=request.form.get("old_password","")
        new=request.form.get("new_password","")
        if not check_password_hash(current_user().password_hash,old):
            flash("Current password is incorrect.","error")
        elif len(new)<8:
            flash("New password must be at least 8 characters.","error")
        else:
            current_user().password_hash=generate_password_hash(new); db.session.commit()
            flash("Password changed successfully.")
            return redirect(url_for("home"))
    body="""<div class="card" style="max-width:500px"><h2>Change Password</h2><form method="post">
    <label>Current password</label><input type="password" name="old_password" required>
    <label>New password (minimum 8 characters)</label><input type="password" name="new_password" minlength="8" required><br><br><button>Change Password</button></form></div>"""
    return page(body)

@app.route("/export.xlsx")
@admin_required
def export_excel():
    day=request.args.get("date",date.today().isoformat())
    try: selected=date.fromisoformat(day)
    except ValueError: selected=date.today()
    orders=DailyOrder.query.filter_by(order_date=selected).order_by(DailyOrder.client_id).all()
    wb=Workbook(); ws=wb.active; ws.title="Daily Summary"
    ws.append(["Harsh Food Express - Consolidated Quantity Summary"])
    ws.append(["Date",selected.isoformat()])
    ws.append(["Client","Breakfast","Lunch","Dinner","Supper","Grand Total","Remarks"])
    totals=[0,0,0,0]
    for o in orders:
        q=order_totals(o); totals=[totals[i]+q[i] for i in range(4)]
        ws.append([o.client.display_name,*q,sum(q),o.remarks or ""])
    ws.append(["TOTAL",*totals,sum(totals),""])
    for cell in ws[3]:
        cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="17324D")
    for cell in ws[ws.max_row]:
        cell.font=Font(bold=True)
    for col in ws.columns:
        letter=col[0].column_letter
        ws.column_dimensions[letter].width=min(max(max(len(str(c.value or "")) for c in col)+2,14),40)
    output=BytesIO(); wb.save(output); output.seek(0)
    return send_file(output,as_attachment=True,download_name=f"Harsh_Food_Express_{selected.isoformat()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.errorhandler(500)
def server_error(e):
    db.session.rollback()
    return "Something went wrong. Please check the server logs.",500

if __name__ == "__main__":
    app.run(host="0.0.0.0",port=int(os.environ.get("PORT",5000)),debug=False)
