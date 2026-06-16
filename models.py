from datetime import datetime
from app import db


class Zone(db.Model):
    __tablename__ = 'zones'

    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), nullable=False, unique=True)
    code_prefix = db.Column(db.String(10), nullable=False)
    color = db.Column(db.String(20), default='#4ECDC4')
    polygon_coords = db.Column(db.Text)
    center_lat = db.Column(db.Float)
    center_lng = db.Column(db.Float)
    courier_id = db.Column(db.Integer, db.ForeignKey('couriers.id'))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    verified = db.Column(db.Boolean, default=False)
    verified_at = db.Column(db.DateTime)
    verified_by = db.Column(db.String(50))
    courier = db.relationship('Courier', backref='zones')
    packages = db.relationship('Package', backref='zone', lazy='dynamic')


class Courier(db.Model):
    __tablename__ = 'couriers'

    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), nullable=False)
    phone = db.Column(db.String(20))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    packages = db.relationship('Package', backref='courier', lazy='dynamic')
    delivery_routes = db.relationship('DeliveryRoute', backref='courier', lazy='dynamic')


class Package(db.Model):
    __tablename__ = 'packages'

    id = db.Column(db.Integer, primary_key=True)
    tracking_number = db.Column(db.String(50), nullable=False, unique=True)
    recipient_address = db.Column(db.String(200), nullable=False)
    postal_code = db.Column(db.String(20))
    latitude = db.Column(db.Float)
    longitude = db.Column(db.Float)
    zone_id = db.Column(db.Integer, db.ForeignKey('zones.id'))
    zone_name = db.Column(db.String(50))
    courier_id = db.Column(db.Integer, db.ForeignKey('couriers.id'))
    status = db.Column(db.String(20), default='pending')
    delivery_order = db.Column(db.Integer)
    is_exception = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    exceptions = db.relationship('ExceptionRecord', backref='package', lazy='dynamic')


class ExceptionRecord(db.Model):
    __tablename__ = 'exception_records'

    id = db.Column(db.Integer, primary_key=True)
    package_id = db.Column(db.Integer, db.ForeignKey('packages.id'), nullable=False)
    exception_type = db.Column(db.String(50), nullable=False)
    description = db.Column(db.Text)
    reported_by = db.Column(db.String(50))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class DeliveryRoute(db.Model):
    __tablename__ = 'delivery_routes'

    id = db.Column(db.Integer, primary_key=True)
    courier_id = db.Column(db.Integer, db.ForeignKey('couriers.id'))
    date = db.Column(db.Date, nullable=False)
    zone_id = db.Column(db.Integer, db.ForeignKey('zones.id'))
    total_distance = db.Column(db.Float, default=0)
    estimated_duration = db.Column(db.Float, default=0)
    package_count = db.Column(db.Integer, default=0)
    route_order = db.Column(db.Text)
    status = db.Column(db.String(20), default='pending')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    zone = db.relationship('Zone')


class DailyReport(db.Model):
    __tablename__ = 'daily_reports'

    id = db.Column(db.Integer, primary_key=True)
    date = db.Column(db.Date, nullable=False, unique=True)
    total_packages = db.Column(db.Integer, default=0)
    sorted_packages = db.Column(db.Integer, default=0)
    pending_packages = db.Column(db.Integer, default=0)
    exception_count = db.Column(db.Integer, default=0)
    verified_zones = db.Column(db.Integer, default=0)
    total_zones = db.Column(db.Integer, default=0)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class VerificationLog(db.Model):
    __tablename__ = 'verification_logs'
    id = db.Column(db.Integer, primary_key=True)
    zone_id = db.Column(db.Integer, db.ForeignKey('zones.id'), nullable=False)
    zone_name = db.Column(db.String(50), nullable=False)
    action = db.Column(db.String(20), nullable=False)
    operator = db.Column(db.String(50), default='主管')
    reason = db.Column(db.String(100))
    note = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    zone = db.relationship('Zone')
