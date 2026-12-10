import os
from datetime import date, datetime, timedelta
from functools import wraps
from io import BytesIO

from flask import Flask, request, redirect, url_for, session, flash, render_template_string, send_file
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func, text, inspect
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "CHANGE-THIS-SECRET-KEY")
db_url = os.environ.get("DATABASE_URL", "sqlite:///harsh_food_express.db")
if db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)
app.config.update(
    SQLALCHEMY_DATABASE_URI=db_url,
    SQLALCHEMY_TRACK_MODIFICATIONS=False,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("RENDER", "") == "true",
    PERMANENT_SESSION_LIFETIME=timedelta(days=30),
)
db = SQLAlchemy(app)

MEALS = ["Breakfast", "Lunch", "Dinner", "Supper"]
MEAL_FIELDS = ["breakfast_qty", "lunch_qty", "dinner_qty", "supper_qty"]


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    display_name = db.Column(db.String(120), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="client")
    active = db.Column(db.Boolean, nullable=False, default=True)
    non_veg_days = db.Column(db.String(100), nullable=False, default="")


class SubUnit(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    client_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False, index=True)
    name = db.Column(db.String(120), nullable=False)
    active = db.Column(db.Boolean, nullable=False, default=True)
    client = db.relationship("User", backref=db.backref("sub_units", cascade="all, delete-orphan"))
    __table_args__ = (db.UniqueConstraint("client_id", "name", name="uq_subunit_client_name"),)


class CustomItem(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    client_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False, index=True)
    name = db.Column(db.String(120), nullable=False)
    active = db.Column(db.Boolean, nullable=False, default=True)
    client = db.relationship("User", backref=db.backref("custom_items", cascade="all, delete-orphan"))
    __table_args__ = (db.UniqueConstraint("client_id", "name", name="uq_custom_item_client_name"),)


class DailyOrder(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    client_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    order_date = db.Column(db.Date, nullable=False)
    sub_unit_id = db.Column(db.Integer, db.ForeignKey("sub_unit.id"), nullable=True)
    breakfast_qty = db.Column(db.Integer, nullable=False, default=0)
    lunch_qty = db.Column(db.Integer, nullable=False, default=0)
    dinner_qty = db.Column(db.Integer, nullable=False, default=0)
    supper_qty = db.Column(db.Integer, nullable=False, default=0)
    non_veg_qty = db.Column(db.Integer, nullable=False, default=0)
    remarks = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    client = db.relationship("User", backref="orders")
    sub_unit = db.relationship("SubUnit")
    # Multiple sub-units may submit separate orders for the same date.


class QuantityAddition(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    order_id = db.Column(db.Integer, db.ForeignKey("daily_order.id", ondelete="CASCADE"), nullable=False)
    meal = db.Column(db.String(20), nullable=False)
    quantity = db.Column(db.Integer, nullable=False)
    remarks = db.Column(db.Text)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    added_by = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    order = db.relationship("DailyOrder", backref=db.backref("additions", cascade="all, delete-orphan"))
    user = db.relationship("User")


class CustomOrderQuantity(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    order_id = db.Column(db.Integer, db.ForeignKey("daily_order.id", ondelete="CASCADE"), nullable=False)
    item_id = db.Column(db.Integer, db.ForeignKey("custom_item.id"), nullable=False)
    quantity = db.Column(db.Integer, nullable=False, default=0)
    item = db.relationship("CustomItem")
    __table_args__ = (db.UniqueConstraint("order_id", "item_id", name="uq_order_custom_item"),)


class CustomQuantityAddition(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    order_id = db.Column(db.Integer, db.ForeignKey("daily_order.id", ondelete="CASCADE"), nullable=False)
    item_id = db.Column(db.Integer, db.ForeignKey("custom_item.id"), nullable=False)
    quantity = db.Column(db.Integer, nullable=False)
    remarks = db.Column(db.Text)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    added_by = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    item = db.relationship("CustomItem")
    user = db.relationship("User")


def migrate_existing_database():
    """Additive migration for existing PostgreSQL deployments; existing rows are retained."""
    db.create_all()
    if db_url.startswith("postgresql"):
        inspector = inspect(db.engine)
        columns = {c["name"] for c in inspector.get_columns("daily_order")}
        user_columns = {c["name"] for c in inspector.get_columns("user")}
        if "non_veg_days" not in user_columns:
            db.session.execute(text("ALTER TABLE \"user\" ADD COLUMN non_veg_days VARCHAR(100) NOT NULL DEFAULT \'\'"))
        if "non_veg_qty" not in columns:
            db.session.execute(text("ALTER TABLE daily_order ADD COLUMN non_veg_qty INTEGER NOT NULL DEFAULT 0"))
        if "sub_unit_id" not in columns:
            db.session.execute(text(
                "ALTER TABLE daily_order ADD COLUMN sub_unit_id INTEGER NULL "
                "REFERENCES sub_unit(id)"
            ))
        # The old schema allowed only one order per client/date. Remove that
        # constraint so a company can order separately for multiple sub-units.
        db.session.execute(text(
            "ALTER TABLE daily_order DROP CONSTRAINT IF EXISTS uq_client_order_date"
        ))
        db.session.commit()


def ensure_admin():
    with app.app_context():
        migrate_existing_database()
        username = os.environ.get("ADMIN_USERNAME", "admin").strip().lower()
        password = os.environ.get("ADMIN_PASSWORD")
        if password and not User.query.filter(func.lower(User.username) == username).first():
            db.session.add(User(
                username=username,
                password_hash=generate_password_hash(password),
                display_name="Harsh Food Express Admin",
                role="admin",
            ))
            db.session.commit()


@app.before_request
def initialize():
    if not getattr(app, "_db_initialized", False):
        ensure_admin()
        app._db_initialized = True


def login_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        user = db.session.get(User, session.get("user_id")) if session.get("user_id") else None
        if not user or not user.active:
            session.clear()
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapped


def admin_required(fn):
    @wraps(fn)
    @login_required
    def wrapped(*args, **kwargs):
        if db.session.get(User, session["user_id"]).role != "admin":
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
<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Harsh Food Express</title>
<style>
:root{--navy:#17324d;--orange:#f28c28;--bg:#f4f6f9}
*{box-sizing:border-box}body{margin:0;background:var(--bg);font-family:Arial,sans-serif;color:#263238}
header{background:var(--navy);color:white;padding:16px 4%;display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}
header h1{font-size:21px;margin:0}.wrap{max-width:1200px;margin:24px auto;padding:0 14px}
.card{background:white;border-radius:12px;padding:20px;margin-bottom:18px;box-shadow:0 2px 10px #142b4410}
.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:14px}
label{font-weight:600;display:block;margin:8px 0 6px}input,select,textarea{width:100%;padding:11px;border:1px solid #ccd3da;border-radius:7px;font-size:16px}
button,.btn{background:var(--orange);color:#fff;border:0;padding:11px 16px;border-radius:7px;cursor:pointer;text-decoration:none;display:inline-block;font-weight:600}
.btn.secondary,button.secondary{background:var(--navy)}.btn.danger,button.danger{background:#b83232}
table{width:100%;border-collapse:collapse;min-width:700px}th,td{padding:10px;border-bottom:1px solid #e7ebef;text-align:left}th{background:#edf2f6}
.table-wrap{overflow-x:auto}.muted{color:#65727d}.flash{padding:11px;border-radius:7px;margin-bottom:10px;background:#e8f5e9}.flash.error{background:#ffebee}
.actions{display:flex;gap:8px;flex-wrap:wrap}.qty{max-width:150px}.stat{font-size:26px;font-weight:700;color:var(--navy)}
h2{margin-top:0;color:var(--navy)}.inline{display:inline-block;margin-right:6px}
@media(max-width:600px){header h1{font-size:18px}.wrap{margin:14px auto}.card{padding:15px}}
</style></head><body>
<header><h1>Harsh Food Express</h1><div>{{ user.display_name if user else '' }}
{% if user %} | <a style="color:white" href="{{ url_for('logout') }}">Logout</a>{% endif %}</div></header>
<div class="wrap">{% with messages=get_flashed_messages(with_categories=true) %}
{% for category,message in messages %}<div class="flash {{ 'error' if category=='error' else '' }}">{{ message }}</div>{% endfor %}
{% endwith %}{{ body|safe }}</div></body></html>
"""


def page(body, **kwargs):
    u = current_user() if session.get("user_id") else None
    return render_template_string(
        BASE, body=render_template_string(body, user=u, **kwargs), user=u
    )


def order_custom_totals(order):
    result = {}
    for row in CustomOrderQuantity.query.filter_by(order_id=order.id).all():
        result[row.item_id] = result.get(row.item_id, 0) + row.quantity
    for row in CustomQuantityAddition.query.filter_by(order_id=order.id).all():
        result[row.item_id] = result.get(row.item_id, 0) + row.quantity
    return result


def meal_totals(order):
    values = [order.breakfast_qty, order.lunch_qty, order.dinner_qty, order.supper_qty]
    for a in order.additions:
        if a.meal in MEALS:
            values[MEALS.index(a.meal)] += a.quantity
    return values


@app.route("/")
@login_required
def home():
    u = current_user()
    if u.role == "admin":
        return redirect(url_for("dashboard"))
    sub_units = SubUnit.query.filter_by(client_id=u.id, active=True).order_by(SubUnit.name).all()
    items = CustomItem.query.filter_by(client_id=u.id, active=True).order_by(CustomItem.name).all()
    orders = DailyOrder.query.filter_by(client_id=u.id).order_by(DailyOrder.order_date.desc(), DailyOrder.id.desc()).limit(40).all()
    totals = {o.id: meal_totals(o) for o in orders}
    custom_totals = {o.id: order_custom_totals(o) for o in orders}
    body = """
    <div class="card"><h2>Place Food Quantity Order</h2>
    <p class="muted">Enter quantities only. Select the sub-unit for this order.</p>
    <form method="post" action="{{ url_for('place_order') }}">
    <label>Order date</label><input type="date" name="order_date" value="{{ today }}" required>
    {% if sub_units %}<label>Sub-unit</label><select name="sub_unit_id" required>
      {% for s in sub_units %}<option value="{{ s.id }}">{{ s.name }}</option>{% endfor %}</select>
    {% else %}<p class="muted">No sub-units have been assigned yet. Ask Admin to add your sub-units.</p>{% endif %}
    {% if allowed_days %}<div id="nonVegBox" style="display:none"><h3>Non-Veg Quantity</h3><label>Non-Veg</label><input class="qty" type="number" min="0" max="1000000" name="non_veg_qty" value="0"></div>{% endif %}
    <h3>Meal quantities</h3><div class="grid">
    {% for meal,field in fields %}<div><label>{{ meal }} quantity</label><input class="qty" type="number" min="0" max="1000000" name="{{ field }}" value="0" required></div>{% endfor %}
    </div>
    {% if items %}<h3>Additional custom items</h3><div class="grid">
    {% for item in items %}<div><label>{{ item.name }}</label><input class="qty" type="number" min="0" max="1000000" name="custom_{{ item.id }}" value="0"></div>{% endfor %}
    </div>{% endif %}
    <label>Remarks</label><textarea name="remarks" rows="2"></textarea><br><br>
    {% if sub_units %}
      <button type="submit" style="display:block;width:100%;padding:14px;font-size:16px;margin-top:12px">Submit Order</button>
    {% else %}
      <button type="button" disabled style="display:block;width:100%;padding:14px;font-size:16px;margin-top:12px;background:#999;cursor:not-allowed">Submit Order</button>
      <p class="muted">Ordering is unavailable because no active sub-unit is assigned. Please ask Admin to add or activate a sub-unit under your company.</p>
    {% endif %}
    </form></div>
    <script>
    const allowedNonVegDays={{ allowed_days|tojson }};
    const dateInput=document.querySelector('input[name="order_date"]');
    const nonVegBox=document.getElementById('nonVegBox');
    function updateNonVeg(){if(nonVegBox && dateInput){const d=new Date(dateInput.value+'T12:00:00');nonVegBox.style.display=allowedNonVegDays.includes((d.getDay()+6)%7)?'block':'none';}}
    if(dateInput){dateInput.addEventListener('change',updateNonVeg);updateNonVeg();}
    </script>
    <div class="card"><h2>Your Order History</h2><p><a class="btn secondary" href="{{ url_for('client_report') }}">Download / View Your Report</a></p><div class="table-wrap"><table>
    <tr><th>Date</th><th>Sub-unit</th><th>Breakfast</th><th>Lunch</th><th>Dinner</th><th>Supper</th><th>Non-Veg</th><th>Custom Items</th><th>Remarks</th><th>Action</th></tr>
    {% for o in orders %}<tr><td>{{ o.order_date }}</td><td>{{ o.sub_unit.name if o.sub_unit else '-' }}</td>
    {% for q in totals[o.id] %}<td>{{ q }}</td>{% endfor %}
    <td>{{ o.non_veg_qty }}</td><td>{% for item_id,q in custom_totals[o.id].items() %}{{ item_names.get(item_id,'Item') }}: {{ q }}<br>{% endfor %}</td>
    <td>{{ o.remarks or '-' }}</td><td><a class="btn" href="{{ url_for('add_quantity', order_id=o.id) }}">Add Qty</a></td></tr>
    {% else %}<tr><td colspan="10">No orders yet.</td></tr>{% endfor %}</table></div></div>
    """
    item_names = {i.id: i.name for i in items}
    today = date.today()
    allowed_days = [int(x) for x in (u.non_veg_days or "").split(",") if x.strip().isdigit()]
    return page(body, today=today.isoformat(), non_veg_enabled=today.weekday() in allowed_days, allowed_days=allowed_days,
                fields=list(zip(MEALS, MEAL_FIELDS)), sub_units=sub_units, items=items,
                orders=orders, totals=totals, custom_totals=custom_totals, item_names=item_names)


@app.post("/place-order")
@login_required
def place_order():
    u = current_user()
    if u.role != "client":
        return redirect(url_for("dashboard"))
    try:
        order_date = date.fromisoformat(request.form["order_date"])
        quantities = [safe_qty(x) for x in MEAL_FIELDS]
        non_veg_qty = safe_qty("non_veg_qty")
        sub_id = int(request.form.get("sub_unit_id", "0"))
    except (ValueError, KeyError):
        flash("Please enter a valid date, sub-unit and quantities.", "error")
        return redirect(url_for("home"))
    if non_veg_qty and order_date.weekday() not in [int(x) for x in (u.non_veg_days or "").split(",") if x.strip().isdigit()]:
        flash("Non-Veg ordering is not enabled for your company on this weekday.", "error")
        return redirect(url_for("home"))
    sub = SubUnit.query.filter_by(id=sub_id, client_id=u.id, active=True).first()
    if not sub:
        flash("Please select a valid sub-unit assigned to your company.", "error")
        return redirect(url_for("home"))
    existing = DailyOrder.query.filter_by(client_id=u.id, order_date=order_date, sub_unit_id=sub.id).first()
    if existing:
        flash("An order already exists for this date and sub-unit. Use Add Qty; the original order is preserved.", "error")
        return redirect(url_for("home"))
    items = CustomItem.query.filter_by(client_id=u.id, active=True).all()
    custom_values = {}
    for item in items:
        try:
            custom_values[item.id] = safe_qty(f"custom_{item.id}")
        except ValueError as e:
            flash(str(e), "error")
            return redirect(url_for("home"))
    if not any(quantities) and not non_veg_qty and not any(custom_values.values()):
        flash("Enter at least one quantity before submitting.", "error")
        return redirect(url_for("home"))
    order = DailyOrder(
        client_id=u.id, order_date=order_date, sub_unit_id=sub.id,
        breakfast_qty=quantities[0], lunch_qty=quantities[1],
        dinner_qty=quantities[2], supper_qty=quantities[3], non_veg_qty=non_veg_qty,
        remarks=request.form.get("remarks", "").strip()
    )
    db.session.add(order)
    db.session.flush()
    for item_id, qty in custom_values.items():
        if qty:
            db.session.add(CustomOrderQuantity(order_id=order.id, item_id=item_id, quantity=qty))
    db.session.commit()
    flash("Order submitted successfully.")
    return redirect(url_for("home"))


@app.route("/add-quantity/<int:order_id>", methods=["GET", "POST"])
@login_required
def add_quantity(order_id):
    order = db.session.get(DailyOrder, order_id)
    u = current_user()
    if not order or (u.role != "admin" and order.client_id != u.id):
        return "Order not found", 404
    if request.method == "POST":
        kind = request.form.get("kind", "meal")
        try:
            qty = safe_qty("quantity")
            if qty < 1:
                raise ValueError("Additional quantity must be at least 1.")
        except ValueError as e:
            flash(str(e), "error")
            return redirect(request.url)
        remarks = request.form.get("remarks", "").strip()
        if kind == "meal":
            meal = request.form.get("meal")
            if meal not in MEALS:
                flash("Select a valid meal category.", "error")
                return redirect(request.url)
            db.session.add(QuantityAddition(order_id=order.id, meal=meal, quantity=qty,
                                            remarks=remarks, added_by=u.id))
        else:
            try:
                item_id = int(request.form.get("item_id", "0"))
            except ValueError:
                item_id = 0
            item = CustomItem.query.filter_by(id=item_id, client_id=order.client_id, active=True).first()
            if not item:
                flash("Select a valid custom item.", "error")
                return redirect(request.url)
            db.session.add(CustomQuantityAddition(order_id=order.id, item_id=item.id,
                                                  quantity=qty, remarks=remarks, added_by=u.id))
        db.session.commit()
        flash("Additional quantity recorded. The original order was not changed.")
        return redirect(url_for("home") if u.role != "admin" else url_for("dashboard", date=order.order_date.isoformat()))
    items = CustomItem.query.filter_by(client_id=order.client_id, active=True).order_by(CustomItem.name).all()
    body = """
    <div class="card"><h2>Add Additional Quantity</h2>
    <p>Order date: <b>{{ order.order_date }}</b> | Client: <b>{{ order.client.display_name }}</b>
    | Sub-unit: <b>{{ order.sub_unit.name if order.sub_unit else '-' }}</b></p>
    <form method="post"><label>Type</label><select name="kind" id="kind" onchange="toggleFields()">
    <option value="meal">Meal category</option>{% if items %}<option value="custom">Custom item</option>{% endif %}</select>
    <div id="mealBox"><label>Meal category</label><select name="meal">{% for m in meals %}<option>{{ m }}</option>{% endfor %}</select></div>
    {% if items %}<div id="customBox" style="display:none"><label>Custom item</label><select name="item_id">{% for item in items %}<option value="{{ item.id }}">{{ item.name }}</option>{% endfor %}</select></div>{% endif %}
    <label>Additional quantity</label><input type="number" name="quantity" min="1" max="1000000" required>
    <label>Remarks</label><textarea name="remarks" rows="2"></textarea><br><br><button>Submit Additional Quantity</button>
    <a class="btn secondary" href="{{ url_for('home') }}">Back</a></form></div>
    <script>function toggleFields(){let c=document.getElementById('kind').value==='custom';document.getElementById('mealBox').style.display=c?'none':'block';let x=document.getElementById('customBox');if(x)x.style.display=c?'block':'none';}</script>
    """
    return page(body, order=order, meals=MEALS, items=items)


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        user = User.query.filter(func.lower(User.username) == username).first()
        if user and user.active and check_password_hash(user.password_hash, request.form.get("password", "")):
            remember = request.form.get("remember") == "yes"
            session.clear()
            session["user_id"] = user.id
            session.permanent = remember
            return redirect(url_for("home"))
        flash("Invalid username or password, or account is inactive.", "error")
    body = """
    <div class="card" style="max-width:420px;margin:55px auto"><h2>Login</h2><form method="post">
    <label>Username</label><input name="username" autocomplete="username" required>
    <label>Password</label><input type="password" name="password" autocomplete="current-password" required>
    <label style="font-weight:normal"><input type="checkbox" name="remember" value="yes" style="width:auto"> Remember Me (30 days)</label><br><br>
    <button style="width:100%">Login</button></form></div>"""
    return page(body)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/dashboard")
@admin_required
def dashboard():
    day = request.args.get("date", date.today().isoformat())
    try:
        selected = date.fromisoformat(day)
    except ValueError:
        selected = date.today()
        day = selected.isoformat()
    orders = DailyOrder.query.filter_by(order_date=selected).order_by(DailyOrder.client_id, DailyOrder.sub_unit_id).all()
    rows, totals = [], [0, 0, 0, 0]
    non_veg_total = 0
    custom_totals = {}
    for order in orders:
        q = meal_totals(order)
        rows.append((order, q, order_custom_totals(order)))
        totals = [totals[i] + q[i] for i in range(4)]
        non_veg_total += order.non_veg_qty
        for item_id, qty in order_custom_totals(order).items():
            custom_totals[item_id] = custom_totals.get(item_id, 0) + qty
    custom_names = {i.id: i.name for i in CustomItem.query.all()}
    body = """
    <div class="card"><h2>Consolidated Dashboard</h2><form method="get" class="actions">
    <div><label>Select date</label><input type="date" name="date" value="{{ day }}"></div>
    <div style="align-self:end"><button>View Summary</button></div>
    <div style="align-self:end"><a class="btn secondary" href="{{ url_for('export_excel', date=day) }}">Download Excel</a></div></form>
    <div class="grid" style="margin-top:18px">{% for name,val in summary %}<div class="card"><div class="muted">{{ name }}</div><div class="stat">{{ val }}</div></div>{% endfor %}</div>
    <p><b>Grand Total (meal categories): {{ grand }}</b> | <b>Non-Veg: {{ non_veg_total }}</b></p>
    {% if custom_totals %}<h3>Custom Item Totals</h3>{% for item_id,qty in custom_totals.items() %}<p>{{ custom_names.get(item_id,'Item') }}: <b>{{ qty }}</b></p>{% endfor %}{% endif %}</div>
    <div class="card"><div class="actions" style="justify-content:space-between"><h2>All Client Orders</h2>
    <a class="btn secondary" href="{{ url_for('clients') }}">Manage Clients</a></div>
    <div class="table-wrap"><table><tr><th>Company</th><th>Sub-unit</th><th>Breakfast</th><th>Lunch</th><th>Dinner</th><th>Supper</th><th>Non-Veg</th><th>Custom Items</th><th>Total</th><th>Remarks</th><th>Actions</th></tr>
    {% for o,q,cq in rows %}<tr><td>{{ o.client.display_name }}</td><td>{{ o.sub_unit.name if o.sub_unit else '-' }}</td>
    {% for v in q %}<td>{{ v }}</td>{% endfor %}<td>{{ o.non_veg_qty }}</td><td>{% for item_id,v in cq.items() %}{{ custom_names.get(item_id,'Item') }}: {{ v }}<br>{% endfor %}</td>
    <td><b>{{ q|sum + o.non_veg_qty + cq.values()|sum }}</b></td><td>{{ o.remarks or '-' }}</td><td class="actions">
    <a class="btn" href="{{ url_for('admin_edit', order_id=o.id) }}">Edit</a>
    <form method="post" action="{{ url_for('admin_delete', order_id=o.id) }}" onsubmit="return confirm('Delete this complete order and its additions?')"><button class="danger">Delete</button></form></td></tr>
    {% else %}<tr><td colspan="11">No orders for this date.</td></tr>{% endfor %}</table></div></div>
    <div class="card"><h2>Administration</h2><a class="btn" href="{{ url_for('client_report') }}">Individual Client Reports</a> <a class="btn" href="{{ url_for('clients') }}">Add / Manage Clients</a>
    <a class="btn secondary" href="{{ url_for('change_password') }}">Change Admin Password</a></div>
    """
    return page(body, day=day, rows=rows, summary=list(zip(MEALS, totals)),
                grand=sum(totals), custom_totals=custom_totals, custom_names=custom_names, non_veg_total=non_veg_total)


@app.route("/clients", methods=["GET", "POST"])
@admin_required
def clients():
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        display = request.form.get("display_name", "").strip()
        password = request.form.get("password", "")
        if not username or not display or len(password) < 8:
            flash("Enter company name, username and a password of at least 8 characters.", "error")
        elif User.query.filter(func.lower(User.username) == username).first():
            flash("That username already exists.", "error")
        else:
            db.session.add(User(username=username, display_name=display,
                                password_hash=generate_password_hash(password), role="client"))
            db.session.commit()
            flash("Client account created.")
        return redirect(url_for("clients"))
    body = """
    <div class="card"><h2>Create Client Login</h2><form method="post" class="grid">
    <div><label>Company name</label><input name="display_name" required></div>
    <div><label>Username</label><input name="username" required></div>
    <div><label>Initial password (min 8 characters)</label><input type="password" name="password" minlength="8" required></div>
    <div style="align-self:end"><button>Create Client</button></div></form></div>
    <div class="card"><h2>Client Accounts</h2><div class="table-wrap"><table>
    <tr><th>Company</th><th>Username</th><th>Status</th><th>Management</th></tr>
    {% for c in clients %}<tr><td>{{ c.display_name }}</td><td>{{ c.username }}</td><td>{{ 'Active' if c.active else 'Inactive' }}</td>
    <td class="actions"><a class="btn" href="{{ url_for('edit_client', client_id=c.id) }}">Edit / Reset Password</a>
    <a class="btn secondary" href="{{ url_for('manage_client_setup', client_id=c.id) }}">Sub-units / Custom Items</a>
    <form method="post" action="{{ url_for('toggle_client', client_id=c.id) }}"><button class="secondary">{{ 'Deactivate' if c.active else 'Activate' }}</button></form></td></tr>{% endfor %}
    </table></div><br><a class="btn secondary" href="{{ url_for('dashboard') }}">Back to Dashboard</a></div>
    """
    return page(body, clients=User.query.filter_by(role="client").order_by(User.display_name).all())


@app.route("/clients/<int:client_id>/edit", methods=["GET", "POST"])
@admin_required
def edit_client(client_id):
    client = db.session.get(User, client_id)
    if not client or client.role != "client":
        return "Client not found", 404
    if request.method == "POST":
        username = request.form.get("username", "").strip().lower()
        display = request.form.get("display_name", "").strip()
        new_password = request.form.get("new_password", "")
        duplicate = User.query.filter(func.lower(User.username) == username, User.id != client.id).first()
        if not username or not display:
            flash("Company name and username are required.", "error")
        elif duplicate:
            flash("That username is already used by another account.", "error")
        elif new_password and len(new_password) < 8:
            flash("Password must be at least 8 characters.", "error")
        else:
            client.username = username
            client.display_name = display
            if new_password:
                client.password_hash = generate_password_hash(new_password)
            db.session.commit()
            flash("Client details updated." + (" Password reset successfully." if new_password else ""))
            return redirect(url_for("clients"))
    body = """
    <div class="card"><h2>Edit Client Account</h2><form method="post">
    <label>Company name</label><input name="display_name" value="{{ client.display_name }}" required>
    <label>Username</label><input name="username" value="{{ client.username }}" required>
    <label>New password (leave blank to keep current password)</label><input type="password" name="new_password" minlength="8">
    <br><br><button>Save Client Details</button> <a class="btn secondary" href="{{ url_for('clients') }}">Back</a></form></div>
    """
    return page(body, client=client)


@app.route("/clients/<int:client_id>/setup", methods=["GET", "POST"])
@admin_required
def manage_client_setup(client_id):
    client = db.session.get(User, client_id)
    if not client or client.role != "client":
        return "Client not found", 404
    if request.method == "POST":
        action = request.form.get("action")
        name = request.form.get("name", "").strip()
        if action == "nonveg":
            valid_days = {"0", "1", "2", "3", "4", "5", "6"}
            selected_days = request.form.getlist("non_veg_days")
            if any(d not in valid_days for d in selected_days):
                flash("Invalid weekday selection.", "error")
            else:
                client.non_veg_days = ",".join(sorted(set(selected_days), key=int))
                db.session.commit()
                flash("Non-Veg weekdays updated for this client.")
        elif not name:
            flash("Please enter a name.", "error")
        elif action == "subunit":
            exists = SubUnit.query.filter(func.lower(SubUnit.name) == name.lower(),
                                          SubUnit.client_id == client.id).first()
            if exists:
                flash("This sub-unit already exists.", "error")
            else:
                db.session.add(SubUnit(client_id=client.id, name=name))
                db.session.commit()
                flash("Sub-unit added.")
        elif action == "item":
            exists = CustomItem.query.filter(func.lower(CustomItem.name) == name.lower(),
                                             CustomItem.client_id == client.id).first()
            if exists:
                flash("This custom item already exists.", "error")
            else:
                db.session.add(CustomItem(client_id=client.id, name=name))
                db.session.commit()
                flash("Custom item added for this client.")
        return redirect(url_for("manage_client_setup", client_id=client.id))
    body = """
    <div class="card"><h2>Manage {{ client.display_name }}</h2>
    <h3>Non-Veg Availability (this client only)</h3>
    <form method="post"><input type="hidden" name="action" value="nonveg">
    <p class="muted">Select the weekdays when this client is allowed to order Non-Veg.</p>
    <div class="grid">{% for day_name,day_num in weekdays %}<label style="font-weight:normal"><input type="checkbox" name="non_veg_days" value="{{ day_num }}" style="width:auto" {% if day_num in selected_nonveg_days %}checked{% endif %}> {{ day_name }}</label>{% endfor %}</div>
    <br><button>Save Non-Veg Days</button></form><hr>
    <h3>Add Sub-unit</h3><form method="post" class="actions"><input type="hidden" name="action" value="subunit">
    <div style="flex:1;min-width:200px"><input name="name" placeholder="Sub-unit name" required></div><button>Add Sub-unit</button></form>
    <h3>Existing Sub-units</h3><div class="table-wrap"><table><tr><th>Name</th><th>Status</th><th>Action</th></tr>
    {% for s in subunits %}<tr><td>{{ s.name }}</td><td>{{ 'Active' if s.active else 'Inactive' }}</td><td>
    <div class="actions"><a class="btn secondary" href="{{ url_for('edit_subunit', subunit_id=s.id) }}">Edit</a>
    <form method="post" action="{{ url_for('toggle_subunit', subunit_id=s.id) }}"><button class="secondary">{{ 'Deactivate' if s.active else 'Activate' }}</button></form>
    <form method="post" action="{{ url_for('delete_subunit', subunit_id=s.id) }}" onsubmit="return confirm('Delete this sub-unit permanently? This is allowed only if it has no order history.');"><button class="danger" style="background:#b42318" type="submit">Delete</button></form></div></td></tr>
    {% else %}<tr><td colspan="3">No sub-units added.</td></tr>{% endfor %}</table></div>
    <hr><h3>Add Custom Item for this Client</h3><form method="post" class="actions"><input type="hidden" name="action" value="item">
    <div style="flex:1;min-width:200px"><input name="name" placeholder="Custom item name (e.g. Milk)" required></div><button>Add Custom Item</button></form>
    <h3>Existing Custom Items</h3><div class="table-wrap"><table><tr><th>Item</th><th>Status</th><th>Action</th></tr>
    {% for i in items %}<tr><td>{{ i.name }}</td><td>{{ 'Active' if i.active else 'Inactive' }}</td><td>
    <div class="actions"><a class="btn secondary" href="{{ url_for('edit_custom_item', item_id=i.id) }}">Edit</a>
    <form method="post" action="{{ url_for('toggle_item', item_id=i.id) }}"><button class="secondary">{{ 'Deactivate' if i.active else 'Activate' }}</button></form>
    <form method="post" action="{{ url_for('delete_custom_item', item_id=i.id) }}" onsubmit="return confirm('Delete this custom item permanently? This is allowed only if it has no order history.');"><button class="danger" style="background:#b42318" type="submit">Delete</button></form></div></td></tr>
    {% else %}<tr><td colspan="3">No custom items added.</td></tr>{% endfor %}</table></div>
    <br><a class="btn secondary" href="{{ url_for('clients') }}">Back to Clients</a></div>
    """
    return page(body, client=client,
                subunits=SubUnit.query.filter_by(client_id=client.id).order_by(SubUnit.name).all(),
                items=CustomItem.query.filter_by(client_id=client.id).order_by(CustomItem.name).all(),
                weekdays=[("Monday",0),("Tuesday",1),("Wednesday",2),("Thursday",3),("Friday",4),("Saturday",5),("Sunday",6)],
                selected_nonveg_days=[int(x) for x in (client.non_veg_days or "").split(",") if x.strip().isdigit()])


@app.route("/sub-units/<int:subunit_id>/edit", methods=["GET", "POST"])
@admin_required
def edit_subunit(subunit_id):
    sub = db.session.get(SubUnit, subunit_id)
    if not sub:
        return "Sub-unit not found", 404
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        if not name:
            flash("Please enter a sub-unit name.", "error")
        elif len(name) > 120:
            flash("Sub-unit name must be 120 characters or fewer.", "error")
        else:
            duplicate = SubUnit.query.filter(
                SubUnit.client_id == sub.client_id,
                func.lower(SubUnit.name) == name.lower(),
                SubUnit.id != sub.id
            ).first()
            if duplicate:
                flash("This sub-unit name already exists for this client.", "error")
            else:
                sub.name = name
                db.session.commit()
                flash("Sub-unit name updated successfully.")
                return redirect(url_for("manage_client_setup", client_id=sub.client_id))
    body = """
    <div class="card"><h2>Edit Sub-unit</h2>
    <form method="post"><label>Sub-unit name</label>
    <input name="name" value="{{ sub.name }}" maxlength="120" required>
    <br><br><button type="submit">Save Changes</button>
    <a class="btn secondary" href="{{ url_for('manage_client_setup', client_id=sub.client_id) }}">Cancel</a>
    </form></div>
    """
    return page(body, sub=sub)


@app.post("/sub-units/<int:subunit_id>/toggle")
@admin_required
def toggle_subunit(subunit_id):
    sub = db.session.get(SubUnit, subunit_id)
    if sub:
        sub.active = not sub.active
        db.session.commit()
        flash("Sub-unit status updated.")
        return redirect(url_for("manage_client_setup", client_id=sub.client_id))
    return redirect(url_for("clients"))


@app.post("/sub-units/<int:subunit_id>/delete")
@admin_required
def delete_subunit(subunit_id):
    sub = db.session.get(SubUnit, subunit_id)
    if not sub:
        return redirect(url_for("clients"))
    client_id = sub.client_id
    has_orders = DailyOrder.query.filter_by(sub_unit_id=sub.id).first()
    if has_orders:
        flash("This sub-unit has order history and cannot be deleted. Deactivate it instead.", "error")
    else:
        db.session.delete(sub)
        db.session.commit()
        flash("Sub-unit deleted successfully.")
    return redirect(url_for("manage_client_setup", client_id=client_id))


@app.route("/custom-items/<int:item_id>/edit", methods=["GET", "POST"])
@admin_required
def edit_custom_item(item_id):
    item = db.session.get(CustomItem, item_id)
    if not item:
        return "Custom item not found", 404
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        if not name:
            flash("Please enter a custom item name.", "error")
        elif len(name) > 120:
            flash("Custom item name must be 120 characters or fewer.", "error")
        else:
            duplicate = CustomItem.query.filter(
                CustomItem.client_id == item.client_id,
                func.lower(CustomItem.name) == name.lower(),
                CustomItem.id != item.id
            ).first()
            if duplicate:
                flash("This custom item name already exists for this client.", "error")
            else:
                item.name = name
                db.session.commit()
                flash("Custom item name updated successfully.")
                return redirect(url_for("manage_client_setup", client_id=item.client_id))
    body = """
    <div class="card"><h2>Edit Custom Item</h2>
    <form method="post"><label>Custom item name</label>
    <input name="name" value="{{ item.name }}" maxlength="120" required>
    <br><br><button type="submit">Save Changes</button>
    <a class="btn secondary" href="{{ url_for('manage_client_setup', client_id=item.client_id) }}">Cancel</a>
    </form></div>
    """
    return page(body, item=item)


@app.post("/custom-items/<int:item_id>/delete")
@admin_required
def delete_custom_item(item_id):
    item = db.session.get(CustomItem, item_id)
    if not item:
        return redirect(url_for("clients"))
    client_id = item.client_id
    has_order_quantities = CustomOrderQuantity.query.filter_by(item_id=item.id).first()
    has_additions = CustomQuantityAddition.query.filter_by(item_id=item.id).first()
    if has_order_quantities or has_additions:
        flash("This custom item has order history and cannot be deleted. Deactivate it instead.", "error")
    else:
        db.session.delete(item)
        db.session.commit()
        flash("Custom item deleted successfully.")
    return redirect(url_for("manage_client_setup", client_id=client_id))


@app.post("/custom-items/<int:item_id>/toggle")
@admin_required
def toggle_item(item_id):
    item = db.session.get(CustomItem, item_id)
    if item:
        item.active = not item.active
        db.session.commit()
        flash("Custom item status updated.")
        return redirect(url_for("manage_client_setup", client_id=item.client_id))
    return redirect(url_for("clients"))


@app.post("/clients/<int:client_id>/toggle")
@admin_required
def toggle_client(client_id):
    client = db.session.get(User, client_id)
    if client and client.role == "client":
        client.active = not client.active
        db.session.commit()
        flash("Client account status updated.")
    return redirect(url_for("clients"))


@app.route("/admin/edit/<int:order_id>", methods=["GET", "POST"])
@admin_required
def admin_edit(order_id):
    order = db.session.get(DailyOrder, order_id)
    if not order:
        return "Order not found", 404
    if request.method == "POST":
        try:
            for field in MEAL_FIELDS:
                setattr(order, field, safe_qty(field))
            order.non_veg_qty = safe_qty("non_veg_qty")
        except ValueError as e:
            flash(str(e), "error")
            return redirect(request.url)
        order.remarks = request.form.get("remarks", "").strip()
        for row in CustomOrderQuantity.query.filter_by(order_id=order.id).all():
            try:
                row.quantity = safe_qty(f"custom_{row.item_id}")
            except ValueError as e:
                flash(str(e), "error")
                return redirect(request.url)
        db.session.commit()
        flash("Order updated by Admin.")
        return redirect(url_for("dashboard", date=order.order_date.isoformat()))
    custom_rows = CustomOrderQuantity.query.filter_by(order_id=order.id).all()
    body = """
    <div class="card"><h2>Admin Edit Order</h2><p>{{ order.client.display_name }} |
    {{ order.order_date }} | {{ order.sub_unit.name if order.sub_unit else '-' }}</p>
    <form method="post"><div class="grid"><div><label>Non-Veg</label><input type="number" min="0" name="non_veg_qty" value="{{ order.non_veg_qty }}"></div>{% for meal,field in fields %}<div><label>{{ meal }}</label>
    <input type="number" min="0" name="{{ field }}" value="{{ values[loop.index0] }}" required></div>{% endfor %}</div>
    {% for row in custom_rows %}<label>{{ row.item.name }}</label><input type="number" min="0" name="custom_{{ row.item_id }}" value="{{ row.quantity }}" required>{% endfor %}
    <label>Remarks</label><textarea name="remarks">{{ order.remarks or '' }}</textarea><br><br><button>Save Changes</button></form>
    <hr><h3>Additional quantity history</h3>
    {% for a in order.additions %}<p>{{ a.meal }}: +{{ a.quantity }} — {{ a.created_at.strftime('%d-%m-%Y %H:%M') }} — {{ a.user.display_name }}</p>{% endfor %}
    {% for a in custom_additions %}<p>{{ a.item.name }}: +{{ a.quantity }} — {{ a.created_at.strftime('%d-%m-%Y %H:%M') }} — {{ a.user.display_name }}</p>{% endfor %}
    </div>"""
    return page(body, order=order, fields=list(zip(MEALS, MEAL_FIELDS)),
                values=[getattr(order, f) for f in MEAL_FIELDS], custom_rows=custom_rows,
                custom_additions=CustomQuantityAddition.query.filter_by(order_id=order.id).all())


@app.post("/admin/delete/<int:order_id>")
@admin_required
def admin_delete(order_id):
    order = db.session.get(DailyOrder, order_id)
    if order:
        day = order.order_date
        QuantityAddition.query.filter_by(order_id=order.id).delete()
        CustomOrderQuantity.query.filter_by(order_id=order.id).delete()
        CustomQuantityAddition.query.filter_by(order_id=order.id).delete()
        db.session.delete(order)
        db.session.commit()
        flash("Order and its additional quantity history deleted.")
        return redirect(url_for("dashboard", date=day.isoformat()))
    return redirect(url_for("dashboard"))


@app.route("/change-password", methods=["GET", "POST"])
@login_required
def change_password():
    if current_user().role != "admin":
        flash("Only Admin can change or reset client passwords.", "error")
        return redirect(url_for("home"))
    if request.method == "POST":
        old = request.form.get("old_password", "")
        new = request.form.get("new_password", "")
        if not check_password_hash(current_user().password_hash, old):
            flash("Current password is incorrect.", "error")
        elif len(new) < 8:
            flash("New password must be at least 8 characters.", "error")
        else:
            current_user().password_hash = generate_password_hash(new)
            db.session.commit()
            flash("Admin password changed successfully.")
            return redirect(url_for("dashboard"))
    body = """<div class="card" style="max-width:500px"><h2>Change Admin Password</h2><form method="post">
    <label>Current password</label><input type="password" name="old_password" required>
    <label>New password (minimum 8 characters)</label><input type="password" name="new_password" minlength="8" required>
    <br><br><button>Change Password</button></form></div>"""
    return page(body)


@app.route("/client-report")
@login_required
def client_report():
    u = current_user()
    client_id = request.args.get("client_id", type=int)
    start_raw = request.args.get("start", date.today().replace(day=1).isoformat())
    end_raw = request.args.get("end", date.today().isoformat())
    try:
        start_date, end_date = date.fromisoformat(start_raw), date.fromisoformat(end_raw)
    except ValueError:
        start_date, end_date = date.today().replace(day=1), date.today()
    if end_date < start_date:
        flash("End date must be on or after start date.", "error")
        return redirect(url_for("client_report"))
    if u.role == "admin":
        clients_list = User.query.filter_by(role="client").order_by(User.display_name).all()
        selected_client = db.session.get(User, client_id) if client_id else None
        query = DailyOrder.query.filter(DailyOrder.order_date >= start_date, DailyOrder.order_date <= end_date)
        if selected_client:
            query = query.filter_by(client_id=selected_client.id)
    else:
        selected_client = u
        clients_list = []
        query = DailyOrder.query.filter_by(client_id=u.id).filter(DailyOrder.order_date >= start_date, DailyOrder.order_date <= end_date)
    orders = query.order_by(DailyOrder.order_date, DailyOrder.client_id, DailyOrder.sub_unit_id).all()
    meal_sum = [0,0,0,0]
    nonveg_sum = 0
    item_sums = {}
    for order in orders:
        q = meal_totals(order)
        meal_sum = [meal_sum[i] + q[i] for i in range(4)]
        nonveg_sum += order.non_veg_qty
        for item_id, qty in order_custom_totals(order).items():
            item = db.session.get(CustomItem, item_id)
            name = item.name if item else "Custom item"
            item_sums[name] = item_sums.get(name, 0) + qty
    if request.args.get("download") == "1":
        wb = Workbook(); ws = wb.active; ws.title = "Client Report"
        ws.append(["Harsh Food Express - Individual Client Report"])
        ws.append(["Client", selected_client.display_name if selected_client else "All clients"])
        ws.append(["Period", start_date.isoformat(), "to", end_date.isoformat()])
        item_names = sorted({(db.session.get(CustomItem, iid).name if db.session.get(CustomItem, iid) else "Custom item") for o in orders for iid in order_custom_totals(o)})
        ws.append(["Date", "Company", "Sub-unit", "Breakfast", "Lunch", "Dinner", "Supper", "Non-Veg", *item_names, "Remarks"])
        for o in orders:
            q=meal_totals(o); cq=order_custom_totals(o); values={}
            for iid,qty in cq.items():
                it=db.session.get(CustomItem,iid); values[it.name if it else "Custom item"]=qty
            ws.append([o.order_date.isoformat(),o.client.display_name,o.sub_unit.name if o.sub_unit else "-",*q,o.non_veg_qty,*[values.get(n,0) for n in item_names],o.remarks or ""])
        ws.append(["TOTAL", "", "", *meal_sum, nonveg_sum, *[item_sums.get(n,0) for n in item_names], ""])
        for cell in ws[4]: cell.font=Font(bold=True,color="FFFFFF"); cell.fill=PatternFill("solid",fgColor="17324D")
        output=BytesIO(); wb.save(output); output.seek(0)
        filename=f"client_report_{selected_client.id if selected_client else 'all'}_{start_date}_{end_date}.xlsx"
        return send_file(output,as_attachment=True,download_name=filename,mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    body="""<div class="card"><h2>Individual Client Report</h2><form method="get" class="grid">
    {% if user.role == 'admin' %}<div><label>Client</label><select name="client_id"><option value="">All Clients</option>{% for c in clients_list %}<option value="{{ c.id }}" {% if selected_client and selected_client.id==c.id %}selected{% endif %}>{{ c.display_name }}</option>{% endfor %}</select></div>{% endif %}
    <div><label>From date</label><input type="date" name="start" value="{{ start }}" required></div><div><label>To date</label><input type="date" name="end" value="{{ end }}" required></div><div style="align-self:end"><button>View Report</button></div></form>
    <p><a class="btn secondary" href="{{ url_for('client_report', client_id=selected_client.id if selected_client else '', start=start, end=end, download=1) }}">Download Excel</a></p>
    <h3>{{ selected_client.display_name if selected_client else 'All Clients' }} | {{ start }} to {{ end }}</h3>
    <div class="grid">{% for name,val in summary %}<div class="card"><div class="muted">{{ name }}</div><div class="stat">{{ val }}</div></div>{% endfor %}</div>
    <p><b>Non-Veg Total: {{ nonveg_sum }}</b></p><h3>Custom Item Totals (by configured item name)</h3>
    {% for name,val in item_sums.items() %}<p>{{ name }}: <b>{{ val }}</b></p>{% else %}<p class="muted">No custom item quantities in this period.</p>{% endfor %}
    <div class="table-wrap"><table><tr><th>Date</th><th>Company</th><th>Sub-unit</th><th>Breakfast</th><th>Lunch</th><th>Dinner</th><th>Supper</th><th>Non-Veg</th><th>Custom Items</th></tr>
    {% for o in orders %}<tr><td>{{ o.order_date }}</td><td>{{ o.client.display_name }}</td><td>{{ o.sub_unit.name if o.sub_unit else '-' }}</td>{% for q in meal_totals_map[o.id] %}<td>{{ q }}</td>{% endfor %}<td>{{ o.non_veg_qty }}</td><td>{% for n,v in custom_map[o.id].items() %}{{ n }}: {{ v }}<br>{% endfor %}</td></tr>{% else %}<tr><td colspan="9">No orders found.</td></tr>{% endfor %}</table></div>
    <br><a class="btn secondary" href="{{ url_for('dashboard') if user.role=='admin' else url_for('home') }}">Back</a></div>"""
    meal_map={o.id:meal_totals(o) for o in orders}; custom_map={}
    for o in orders:
        vals={}
        for iid,qty in order_custom_totals(o).items():
            it=db.session.get(CustomItem,iid); vals[it.name if it else "Custom item"]=qty
        custom_map[o.id]=vals
    return page(body,clients_list=clients_list,selected_client=selected_client,start=start_date.isoformat(),end=end_date.isoformat(),orders=orders,summary=list(zip(MEALS,meal_sum)),nonveg_sum=nonveg_sum,item_sums=item_sums,meal_totals_map=meal_map,custom_map=custom_map)


@app.route("/export.xlsx")
@admin_required
def export_excel():
    day = request.args.get("date", date.today().isoformat())
    try:
        selected = date.fromisoformat(day)
    except ValueError:
        selected = date.today()
    orders = DailyOrder.query.filter_by(order_date=selected).order_by(DailyOrder.client_id, DailyOrder.sub_unit_id).all()
    wb = Workbook()
    ws = wb.active
    ws.title = "Daily Summary"
    ws.append(["Harsh Food Express - Consolidated Quantity Summary"])
    ws.append(["Date", selected.isoformat()])
    ws.append(["Company", "Sub-unit", "Breakfast", "Lunch", "Dinner", "Supper", "Non-Veg", "Custom Items", "Grand Total", "Remarks"])
    totals = [0, 0, 0, 0]
    custom_totals = {}
    for order in orders:
        q = meal_totals(order)
        cq = order_custom_totals(order)
        totals = [totals[i] + q[i] for i in range(4)]
        custom_text = []
        custom_sum = 0
        for item_id, qty in cq.items():
            item = db.session.get(CustomItem, item_id)
            item_name = item.name if item else "Custom item"
            custom_text.append(f"{item_name}: {qty}")
            custom_totals[item_name] = custom_totals.get(item_name, 0) + qty
            custom_sum += qty
        ws.append([order.client.display_name, order.sub_unit.name if order.sub_unit else "-",
                   *q, order.non_veg_qty, "; ".join(custom_text), sum(q) + custom_sum + order.non_veg_qty, order.remarks or ""])
    ws.append(["TOTAL", "", *totals, sum(o.non_veg_qty for o in orders), "; ".join(f"{k}: {v}" for k, v in custom_totals.items()),
               sum(totals) + sum(custom_totals.values()) + sum(o.non_veg_qty for o in orders), ""])
    for cell in ws[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17324D")
    for cell in ws[ws.max_row]:
        cell.font = Font(bold=True)
    for col in ws.columns:
        letter = col[0].column_letter
        ws.column_dimensions[letter].width = min(max(max(len(str(c.value or "")) for c in col) + 2, 14), 48)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True,
                     download_name=f"Harsh_Food_Express_{selected.isoformat()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.errorhandler(500)
def server_error(e):
    db.session.rollback()
    return "Something went wrong. Please check the server logs.", 500


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
