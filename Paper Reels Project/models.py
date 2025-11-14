from flask_sqlalchemy import SQLAlchemy
from datetime import datetime

db = SQLAlchemy()

class PaperReel(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    size = db.Column(db.String(80), nullable=False)
    gsm = db.Column(db.Integer, nullable=False)
    bf = db.Column(db.Integer, nullable=False)
    wt = db.Column(db.Float, nullable=False)
    paper_mill = db.Column(db.String(150), nullable=False)
    quantity = db.Column(db.Integer, default=1)
    date_added = db.Column(db.DateTime, default=datetime.utcnow)


class SoldReel(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    size = db.Column(db.String(80), nullable=False)
    gsm = db.Column(db.Integer, nullable=False)
    bf = db.Column(db.Integer, nullable=False)
    wt = db.Column(db.Float, nullable=False)
    paper_mill = db.Column(db.String(150), nullable=False)
    quantity_sold = db.Column(db.Integer, nullable=False)
    sold_to = db.Column(db.String(150), nullable=False)
    sold_date = db.Column(db.DateTime, default=datetime.utcnow)
