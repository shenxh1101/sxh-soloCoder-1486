import os
from flask import Flask
from flask_sqlalchemy import SQLAlchemy

db = SQLAlchemy()


def create_app():
    app = Flask(__name__)
    app.config['SECRET_KEY'] = 'express-sorting-secret-key'
    app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///express.db'
    app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
    app.config['UPLOAD_FOLDER'] = os.path.join(app.root_path, 'uploads')
    app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024

    os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

    db.init_app(app)

    from routes import main_bp
    app.register_blueprint(main_bp)

    with app.app_context():
        db.create_all()
        init_default_data()

    return app


def init_default_data():
    from models import Zone, Courier
    
    if Zone.query.count() == 0:
        zones = [
            Zone(name='A区', code_prefix='1000', color='#FF6B6B'),
            Zone(name='B区', code_prefix='2000', color='#4ECDC4'),
            Zone(name='C区', code_prefix='3000', color='#45B7D1'),
            Zone(name='D区', code_prefix='4000', color='#96CEB4'),
            Zone(name='E区', code_prefix='5000', color='#FFEAA7'),
        ]
        for zone in zones:
            db.session.add(zone)
        db.session.commit()

    if Courier.query.count() == 0:
        couriers = [
            Courier(name='张伟', phone='13800138001'),
            Courier(name='李娜', phone='13800138002'),
            Courier(name='王强', phone='13800138003'),
            Courier(name='刘芳', phone='13800138004'),
            Courier(name='陈明', phone='13800138005'),
        ]
        for courier in couriers:
            db.session.add(courier)
        db.session.commit()
