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
