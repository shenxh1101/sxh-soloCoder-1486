import os
import csv
import io
import math
import random
from datetime import datetime, date, timedelta
from flask import Blueprint, request, jsonify, render_template, send_file
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from app import db
from models import Zone, Courier, Package, ExceptionRecord, DeliveryRoute, DailyReport, VerificationLog

main_bp = Blueprint('main', __name__)


def log_verification(zone_id, zone_name, action, reason, note=None, operator='主管'):
    log = VerificationLog(
        zone_id=zone_id, zone_name=zone_name, action=action,
        reason=reason, note=note, operator=operator
    )
    db.session.add(log)


@main_bp.route('/')
def index():
    return render_template('index.html')


@main_bp.route('/api/zones', methods=['GET'])
def get_zones():
    zones = Zone.query.all()
    result = []
    for zone in zones:
        result.append({
            'id': zone.id,
            'name': zone.name,
            'code_prefix': zone.code_prefix,
            'color': zone.color,
            'polygon_coords': zone.polygon_coords,
            'center_lat': zone.center_lat,
            'center_lng': zone.center_lng,
            'courier_id': zone.courier_id,
            'courier_name': zone.courier.name if zone.courier else None,
            'verified': zone.verified,
            'verified_at': zone.verified_at.strftime('%Y-%m-%d %H:%M:%S') if zone.verified_at else None,
            'verified_by': zone.verified_by
        })
    return jsonify(result)


@main_bp.route('/api/zones/<int:zone_id>/polygon', methods=['POST'])
def update_zone_polygon(zone_id):
    zone = Zone.query.get_or_404(zone_id)
    data = request.get_json()
    coords = data.get('coordinates', [])
    
    if coords:
        zone.polygon_coords = str(coords)
        lats = [c[0] for c in coords]
        lngs = [c[1] for c in coords]
        zone.center_lat = sum(lats) / len(lats)
        zone.center_lng = sum(lngs) / len(lngs)
    else:
        zone.polygon_coords = None
        zone.center_lat = None
        zone.center_lng = None

    zone.verified = False
    zone.verified_at = None
    log_verification(zone.id, zone.name, 'unverify', 'boundary_change')
    
    db.session.commit()
    
    rematch_all_packages()
    
    return jsonify({'success': True, 'zone': {
        'id': zone.id,
        'name': zone.name,
        'polygon_coords': zone.polygon_coords
    }})


@main_bp.route('/api/zones/<int:zone_id>/courier', methods=['POST'])
def assign_courier_to_zone(zone_id):
    zone = Zone.query.get_or_404(zone_id)
    data = request.get_json()
    courier_id = data.get('courier_id')
    
    if courier_id:
        courier = Courier.query.get(courier_id)
        if not courier:
            return jsonify({'error': '派送员不存在'}), 404
        zone.courier_id = courier_id
        zone.verified = False
        zone.verified_at = None
        log_verification(zone.id, zone.name, 'unverify', 'courier_change')
        
        packages = Package.query.filter_by(zone_id=zone_id, is_exception=False).all()
        for pkg in packages:
            pkg.courier_id = courier_id
    else:
        zone.courier_id = None
        packages = Package.query.filter_by(zone_id=zone_id).all()
        for pkg in packages:
            pkg.courier_id = None
    
    db.session.commit()
    return jsonify({'success': True})


def rematch_all_packages():
    all_packages = Package.query.filter(
        Package.latitude.isnot(None), 
        Package.longitude.isnot(None)
    ).all()
    
    zones_with_polygon = Zone.query.filter(Zone.polygon_coords.isnot(None)).all()
    
    for pkg in all_packages:
        matched_zone = None
        for zone in zones_with_polygon:
            try:
                coords = eval(zone.polygon_coords)
                if point_in_polygon(pkg.latitude, pkg.longitude, coords):
                    matched_zone = zone
                    break
            except:
                continue
        
        if matched_zone:
            if pkg.zone_id != matched_zone.id and matched_zone.verified:
                matched_zone.verified = False
                matched_zone.verified_at = None
                log_verification(matched_zone.id, matched_zone.name, 'unverify', 'boundary_change')
            pkg.zone_id = matched_zone.id
            pkg.zone_name = matched_zone.name
            if matched_zone.courier_id:
                pkg.courier_id = matched_zone.courier_id
            if pkg.status == 'pending':
                pkg.status = 'sorted'
        else:
            if pkg.postal_code:
                zones = Zone.query.all()
                fallback_zone = None
                for z in zones:
                    if pkg.postal_code.startswith(z.code_prefix):
                        fallback_zone = z
                        break
                
                if fallback_zone:
                    if pkg.zone_id != fallback_zone.id and fallback_zone.verified:
                        fallback_zone.verified = False
                        fallback_zone.verified_at = None
                        log_verification(fallback_zone.id, fallback_zone.name, 'unverify', 'boundary_change')
                    pkg.zone_id = fallback_zone.id
                    pkg.zone_name = fallback_zone.name
                    if fallback_zone.courier_id:
                        pkg.courier_id = fallback_zone.courier_id
                    if pkg.status == 'pending':
                        pkg.status = 'sorted'
                else:
                    if pkg.zone_id:
                        old_zone = Zone.query.get(pkg.zone_id)
                        if old_zone and old_zone.verified:
                            old_zone.verified = False
                            old_zone.verified_at = None
                            log_verification(old_zone.id, old_zone.name, 'unverify', 'boundary_change')
                    pkg.zone_id = None
                    pkg.zone_name = None
                    pkg.courier_id = None
                    pkg.status = 'pending'
            else:
                if pkg.zone_id:
                    old_zone = Zone.query.get(pkg.zone_id)
                    if old_zone and old_zone.verified:
                        old_zone.verified = False
                        old_zone.verified_at = None
                        log_verification(old_zone.id, old_zone.name, 'unverify', 'boundary_change')
                pkg.zone_id = None
                pkg.zone_name = None
                pkg.courier_id = None
                pkg.status = 'pending'
    
    db.session.commit()
    update_daily_report()


def match_package_to_zone(pkg):
    if pkg.latitude and pkg.longitude:
        zones_with_polygon = Zone.query.filter(Zone.polygon_coords.isnot(None)).all()
        for zone in zones_with_polygon:
            try:
                coords = eval(zone.polygon_coords)
                if point_in_polygon(pkg.latitude, pkg.longitude, coords):
                    return zone
            except:
                continue
    
    if pkg.postal_code:
        zones = Zone.query.all()
        for zone in zones:
            if pkg.postal_code.startswith(zone.code_prefix):
                return zone
    
    return None


def point_in_polygon(lat, lng, polygon):
    n = len(polygon)
    if n < 3:
        return False
    inside = False
    j = n - 1
    
    for i in range(n):
        xi, yi = polygon[i][0], polygon[i][1]
        xj, yj = polygon[j][0], polygon[j][1]
        
        if ((yi > lng) != (yj > lng)) and (lat < (xj - xi) * (lng - yi) / (yj - yi) + xi):
            inside = not inside
        j = i
    
    return inside


@main_bp.route('/api/couriers', methods=['GET'])
def get_couriers():
    couriers = Courier.query.all()
    result = []
    for courier in couriers:
        result.append({
            'id': courier.id,
            'name': courier.name,
            'phone': courier.phone
        })
    return jsonify(result)


@main_bp.route('/api/packages/import', methods=['POST'])
def import_packages():
    if 'file' not in request.files:
        return jsonify({'error': '没有上传文件'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': '没有选择文件'}), 400
    
    if not file.filename.endswith('.csv'):
        return jsonify({'error': '请上传CSV文件'}), 400
    
    try:
        stream = io.StringIO(file.stream.read().decode('utf-8-sig'))
        reader = csv.DictReader(stream)
        
        imported = 0
        errors = []
        
        for row_num, row in enumerate(reader, start=2):
            try:
                tracking_number = row.get('运单号', row.get('tracking_number', '')).strip()
                recipient_address = row.get('收件人地址', row.get('recipient_address', '')).strip()
                postal_code = row.get('邮政编码', row.get('postal_code', '')).strip()
                
                if not tracking_number or not recipient_address:
                    errors.append(f'第{row_num}行：运单号或地址不能为空')
                    continue
                
                existing = Package.query.filter_by(tracking_number=tracking_number).first()
                if existing:
                    errors.append(f'第{row_num}行：运单号 {tracking_number} 已存在')
                    continue
                
                pkg = Package(
                    tracking_number=tracking_number,
                    recipient_address=recipient_address,
                    postal_code=postal_code
                )
                
                if postal_code:
                    pkg.latitude, pkg.longitude = generate_coords_from_postal(postal_code)
                
                matched_zone = match_package_to_zone(pkg)
                
                if matched_zone:
                    if matched_zone.verified:
                        matched_zone.verified = False
                        matched_zone.verified_at = None
                        log_verification(matched_zone.id, matched_zone.name, 'unverify', 'new_package')
                    pkg.zone_id = matched_zone.id
                    pkg.zone_name = matched_zone.name
                    if matched_zone.courier_id:
                        pkg.courier_id = matched_zone.courier_id
                    pkg.status = 'sorted'
                else:
                    pkg.zone_id = None
                    pkg.zone_name = None
                    pkg.status = 'pending'
                
                db.session.add(pkg)
                imported += 1
                
            except Exception as e:
                errors.append(f'第{row_num}行：{str(e)}')
                continue
        
        db.session.commit()
        update_daily_report()
        
        return jsonify({
            'success': True,
            'imported': imported,
            'errors': errors
        })
        
    except Exception as e:
        db.session.rollback()
        return jsonify({'error': f'导入失败：{str(e)}'}), 500


def generate_coords_from_postal(postal_code):
    base_lat = 39.9
    base_lng = 116.4
    
    try:
        code_num = int(postal_code[:4]) if len(postal_code) >= 4 else 0
    except:
        code_num = 0
    
    lat_offset = (code_num % 100) * 0.005
    lng_offset = (code_num // 100) * 0.005
    
    random.seed(postal_code)
    lat = base_lat + lat_offset + random.uniform(-0.01, 0.01)
    lng = base_lng + lng_offset + random.uniform(-0.01, 0.01)
    
    return lat, lng


@main_bp.route('/api/packages', methods=['GET'])
def get_packages():
    page = request.args.get('page', 1, type=int)
    per_page = request.args.get('per_page', 20, type=int)
    zone_id = request.args.get('zone_id', type=int)
    status = request.args.get('status')
    keyword = request.args.get('keyword', '')
    
    query = Package.query
    
    if zone_id == 0 or zone_id == '0':
        query = query.filter(Package.zone_id.is_(None))
    elif zone_id:
        query = query.filter_by(zone_id=zone_id)
    
    if status:
        query = query.filter_by(status=status)
    
    if keyword:
        query = query.filter(
            (Package.tracking_number.like(f'%{keyword}%')) |
            (Package.recipient_address.like(f'%{keyword}%'))
        )
    
    packages = query.order_by(Package.created_at.desc()).paginate(page=page, per_page=per_page, error_out=False)
    
    result = []
    for pkg in packages.items:
        result.append({
            'id': pkg.id,
            'tracking_number': pkg.tracking_number,
            'recipient_address': pkg.recipient_address,
            'postal_code': pkg.postal_code,
            'zone_id': pkg.zone_id,
            'zone_name': pkg.zone_name,
            'courier_name': pkg.courier.name if pkg.courier else None,
            'status': pkg.status,
            'is_exception': pkg.is_exception,
            'latitude': pkg.latitude,
            'longitude': pkg.longitude,
            'delivery_order': pkg.delivery_order,
            'created_at': pkg.created_at.strftime('%Y-%m-%d %H:%M:%S')
        })
    
    return jsonify({
        'packages': result,
        'total': packages.total,
        'page': page,
        'per_page': per_page
    })


@main_bp.route('/api/packages/sorting-summary', methods=['GET'])
def get_sorting_summary():
    zones = Zone.query.all()
    result = []
    
    for zone in zones:
        count = Package.query.filter_by(zone_id=zone.id).count()
        result.append({
            'zone_id': zone.id,
            'zone_name': zone.name,
            'color': zone.color,
            'count': count,
            'verified': zone.verified,
            'verified_by': zone.verified_by,
            'verified_at': zone.verified_at.strftime('%Y-%m-%d %H:%M:%S') if zone.verified_at else None
        })
    
    pending_count = Package.query.filter(Package.zone_id.is_(None)).count()
    result.append({
        'zone_id': 0,
        'zone_name': '待人工处理',
        'color': '#95a5a6',
        'count': pending_count
    })
    
    return jsonify(result)


@main_bp.route('/api/packages/<int:package_id>', methods=['PUT'])
def update_package(package_id):
    pkg = Package.query.get_or_404(package_id)
    data = request.get_json()
    
    if 'zone_id' in data:
        if data['zone_id']:
            zone = Zone.query.get(data['zone_id'])
            if zone:
                if zone.verified:
                    zone.verified = False
                    zone.verified_at = None
                if pkg.zone_id and pkg.zone_id != zone.id:
                    old_zone = Zone.query.get(pkg.zone_id)
                    if old_zone and old_zone.verified:
                        old_zone.verified = False
                        old_zone.verified_at = None
                pkg.zone_id = zone.id
                pkg.zone_name = zone.name
                pkg.status = 'sorted'
                if zone.courier_id:
                    pkg.courier_id = zone.courier_id
        else:
            if pkg.zone_id:
                old_zone = Zone.query.get(pkg.zone_id)
                if old_zone and old_zone.verified:
                    old_zone.verified = False
                    old_zone.verified_at = None
            pkg.zone_id = None
            pkg.zone_name = None
            pkg.courier_id = None
            pkg.status = 'pending'
    
    db.session.commit()
    return jsonify({'success': True})


@main_bp.route('/api/exceptions', methods=['GET'])
def get_exceptions():
    page = request.args.get('page', 1, type=int)
    per_page = request.args.get('per_page', 20, type=int)
    
    exceptions = ExceptionRecord.query.order_by(ExceptionRecord.created_at.desc()).paginate(
        page=page, per_page=per_page, error_out=False
    )
    
    result = []
    for exc in exceptions.items:
        result.append({
            'id': exc.id,
            'package_id': exc.package_id,
            'tracking_number': exc.package.tracking_number if exc.package else '',
            'exception_type': exc.exception_type,
            'description': exc.description,
            'reported_by': exc.reported_by,
            'created_at': exc.created_at.strftime('%Y-%m-%d %H:%M:%S')
        })
    
    return jsonify({
        'exceptions': result,
        'total': exceptions.total
    })


@main_bp.route('/api/exceptions', methods=['POST'])
def create_exception():
    data = request.get_json()
    tracking_number = data.get('tracking_number', '').strip()
    
    pkg = Package.query.filter_by(tracking_number=tracking_number).first()
    if not pkg:
        return jsonify({'error': '未找到该运单号对应的包裹'}), 404
    
    exception = ExceptionRecord(
        package_id=pkg.id,
        exception_type=data.get('exception_type', ''),
        description=data.get('description', ''),
        reported_by=data.get('reported_by', '')
    )
    
    pkg.is_exception = True
    pkg.status = 'exception'

    if pkg.zone_id:
        zone = Zone.query.get(pkg.zone_id)
        if zone and zone.verified:
            zone.verified = False
            zone.verified_at = None
            log_verification(zone.id, zone.name, 'unverify', 'exception')
    
    db.session.add(exception)
    db.session.commit()
    update_daily_report()
    
    return jsonify({'success': True, 'id': exception.id})


@main_bp.route('/api/delivery/plan', methods=['POST'])
def plan_delivery():
    data = request.get_json()
    zone_id = data.get('zone_id')
    
    if not zone_id:
        return jsonify({'error': '请选择区域'}), 400
    
    zone = Zone.query.get_or_404(zone_id)
    
    if not zone.courier_id:
        return jsonify({'error': '该区域还未分配派送员'}), 400
    
    packages = Package.query.filter_by(
        zone_id=zone_id, 
        is_exception=False
    ).filter(
        Package.latitude.isnot(None),
        Package.longitude.isnot(None)
    ).all()
    
    if len(packages) == 0:
        return jsonify({'error': '该区域没有可派送的包裹'}), 400
    
    route = tsp_optimization(zone, packages)
    
    old_routes = DeliveryRoute.query.filter_by(
        zone_id=zone_id,
        date=date.today()
    ).all()

    old_courier_ids = set()
    for old_route in old_routes:
        if old_route.courier_id != zone.courier_id:
            old_courier_ids.add(old_route.courier_id)

    for old_courier_id in old_courier_ids:
        Package.query.filter(
            Package.zone_id == zone_id,
            Package.courier_id == old_courier_id
        ).update({'delivery_order': None, 'status': 'sorted', 'courier_id': zone.courier_id}, synchronize_session=False)

    DeliveryRoute.query.filter_by(
        zone_id=zone_id,
        date=date.today()
    ).delete()
    
    route_record = DeliveryRoute(
        courier_id=zone.courier_id,
        date=date.today(),
        zone_id=zone_id,
        total_distance=route['total_distance'],
        estimated_duration=route['estimated_duration'],
        package_count=len(packages),
        route_order=str(route['order']),
        status='pending'
    )
    db.session.add(route_record)

    zone.verified = False
    zone.verified_at = None
    log_verification(zone.id, zone.name, 'unverify', 'replan')
    
    Package.query.filter(
        Package.zone_id == zone_id,
        Package.courier_id == zone.courier_id
    ).update({'delivery_order': None, 'status': 'sorted'}, synchronize_session=False)
    
    for i, pkg_id in enumerate(route['order']):
        pkg = Package.query.get(pkg_id)
        if pkg:
            pkg.delivery_order = i + 1
            pkg.status = 'delivering'
    
    db.session.commit()
    update_daily_report()
    
    route_details_with_eta = []
    current_time = datetime.now()
    current_time = current_time.replace(minute=0, second=0, microsecond=0)
    elapsed_minutes = 0
    
    depot_lat = zone.center_lat or 39.9
    depot_lng = zone.center_lng or 116.4
    prev_lat, prev_lng = depot_lat, depot_lng
    
    for i, detail in enumerate(route['order_details']):
        pkg = Package.query.get(detail['package_id'])
        if pkg:
            travel_minutes = detail['distance_from_prev'] / 30 * 60
            service_minutes = 5
            elapsed_minutes += travel_minutes
            eta = current_time + timedelta(minutes=elapsed_minutes)
            elapsed_minutes += service_minutes
            
            route_details_with_eta.append({
                'order': i + 1,
                'package_id': detail['package_id'],
                'tracking_number': pkg.tracking_number,
                'address': pkg.recipient_address,
                'postal_code': pkg.postal_code or '',
                'latitude': pkg.latitude,
                'longitude': pkg.longitude,
                'distance_from_prev': detail['distance_from_prev'],
                'eta': eta.strftime('%H:%M')
            })
            
            prev_lat, prev_lng = pkg.latitude, pkg.longitude
    
    route_coords = [[depot_lat, depot_lng]]
    for d in route_details_with_eta:
        route_coords.append([d['latitude'], d['longitude']])
    route_coords.append([depot_lat, depot_lng])
    
    return jsonify({
        'success': True,
        'route': {
            'courier_id': zone.courier_id,
            'courier_name': zone.courier.name,
            'zone_id': zone.id,
            'zone_name': zone.name,
            'package_count': len(packages),
            'total_distance': round(route['total_distance'], 2),
            'estimated_duration': round(route['estimated_duration'], 1),
            'status': 'pending',
            'depot': {'lat': depot_lat, 'lng': depot_lng},
            'coordinates': route_coords,
            'stops': route_details_with_eta
        }
    })


def tsp_optimization(zone, packages):
    n = len(packages)
    if n == 0:
        return {'total_distance': 0, 'estimated_duration': 0, 'order': [], 'order_details': []}
    
    depot = (zone.center_lat or 39.9, zone.center_lng or 116.4)
    
    points = []
    for pkg in packages:
        points.append((pkg.id, pkg.latitude, pkg.longitude, pkg.recipient_address))
    
    distance_matrix = []
    all_points = [(-1, depot[0], depot[1], '网点')] + points
    
    for i in range(len(all_points)):
        row = []
        for j in range(len(all_points)):
            if i == j:
                row.append(0)
            else:
                dist = haversine_distance(
                    all_points[i][1], all_points[i][2],
                    all_points[j][1], all_points[j][2]
                )
                row.append(dist)
        distance_matrix.append(row)
    
    visited = [False] * len(all_points)
    visited[0] = True
    order = [0]
    total_distance = 0
    current = 0
    
    while len(order) < len(all_points):
        min_dist = float('inf')
        next_point = -1
        
        for j in range(len(all_points)):
            if not visited[j] and distance_matrix[current][j] < min_dist:
                min_dist = distance_matrix[current][j]
                next_point = j
        
        if next_point == -1:
            break
        
        order.append(next_point)
        total_distance += min_dist
        visited[next_point] = True
        current = next_point
    
    order_details = []
    package_order = []
    
    for k in range(1, len(order)):
        idx = order[k]
        prev_idx = order[k - 1]
        pkg_id = all_points[idx][0]
        package_order.append(pkg_id)
        order_details.append({
            'package_id': pkg_id,
            'address': all_points[idx][3],
            'distance_from_prev': round(distance_matrix[prev_idx][idx], 2)
        })
    
    total_distance += distance_matrix[current][0]
    
    estimated_duration = total_distance / 30 * 60 + n * 5
    
    return {
        'total_distance': total_distance,
        'estimated_duration': estimated_duration,
        'order': package_order,
        'order_details': order_details
    }


def haversine_distance(lat1, lng1, lat2, lng2):
    R = 6371
    
    lat1_rad = math.radians(lat1)
    lat2_rad = math.radians(lat2)
    dlat = math.radians(lat2 - lat1)
    dlng = math.radians(lng2 - lng1)
    
    a = math.sin(dlat/2)**2 + math.cos(lat1_rad) * math.cos(lat2_rad) * math.sin(dlng/2)**2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1-a))
    
    return R * c


@main_bp.route('/api/daily-report', methods=['GET'])
def get_daily_report():
    date_str = request.args.get('date')
    if date_str:
        try:
            query_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return jsonify({'error': '日期格式错误，请使用 YYYY-MM-DD'}), 400
    else:
        query_date = date.today()
    
    report = DailyReport.query.filter_by(date=query_date).first()
    
    zones = Zone.query.all()
    zone_stats = []
    
    total_packages = Package.query.count()
    total_distance = 0
    total_duration = 0
    
    couriers = Courier.query.all()
    courier_stats = []
    
    for courier in couriers:
        pkg_count = Package.query.filter_by(courier_id=courier.id, is_exception=False).count()
        routes = DeliveryRoute.query.filter_by(courier_id=courier.id, date=query_date).all()
        dist = sum(r.total_distance for r in routes)
        dur = sum(r.estimated_duration for r in routes)
        route_pkg_count = sum(r.package_count for r in routes)
        
        courier_stats.append({
            'courier_id': courier.id,
            'courier_name': courier.name,
            'package_count': route_pkg_count if routes else pkg_count,
            'total_distance': round(dist, 2),
            'estimated_duration': round(dur, 1),
            'route_count': len(routes)
        })
        
        total_distance += dist
        total_duration += dur
    
    for zone in zones:
        count = Package.query.filter_by(zone_id=zone.id).count()
        zone_stats.append({
            'zone_id': zone.id,
            'zone_name': zone.name,
            'package_count': count,
            'verified': zone.verified
        })
    
    pending_count = Package.query.filter(Package.zone_id.is_(None)).count()
    exception_count = ExceptionRecord.query.filter(
        db.func.date(ExceptionRecord.created_at) == query_date
    ).count()
    
    verified_zones = Zone.query.filter_by(verified=True).count()
    total_zones = Zone.query.count()
    verification_progress = round(verified_zones / total_zones * 100, 1) if total_zones > 0 else 0

    verification_logs_query = VerificationLog.query.filter(
        db.func.date(VerificationLog.created_at) == query_date
    ).order_by(VerificationLog.created_at.desc()).all()
    
    verification_logs = []
    for log in verification_logs_query:
        verification_logs.append({
            'id': log.id,
            'zone_id': log.zone_id,
            'zone_name': log.zone_name,
            'action': log.action,
            'operator': log.operator,
            'reason': log.reason,
            'note': log.note,
            'created_at': log.created_at.strftime('%Y-%m-%d %H:%M:%S')
        })

    if report:
        return jsonify({
            'date': query_date.strftime('%Y-%m-%d'),
            'total_packages': report.total_packages,
            'pending_packages': report.pending_packages,
            'exception_count': report.exception_count,
            'total_distance': round(total_distance, 2),
            'total_duration': round(total_duration, 1),
            'zone_stats': zone_stats,
            'courier_stats': courier_stats,
            'verified_zones': report.verified_zones,
            'total_zones': report.total_zones,
            'verification_progress': verification_progress,
            'verification_logs': verification_logs
        })
    else:
        return jsonify({
            'date': query_date.strftime('%Y-%m-%d'),
            'total_packages': 0,
            'pending_packages': 0,
            'exception_count': 0,
            'total_distance': round(total_distance, 2),
            'total_duration': round(total_duration, 1),
            'zone_stats': zone_stats,
            'courier_stats': courier_stats,
            'verified_zones': 0,
            'total_zones': 0,
            'verification_progress': 0,
            'verification_logs': verification_logs
        })


def update_daily_report():
    today = date.today()
    report = DailyReport.query.filter_by(date=today).first()
    
    if not report:
        report = DailyReport(date=today)
        db.session.add(report)
    
    total = Package.query.count()
    sorted_pkgs = Package.query.filter(Package.zone_id.isnot(None)).count()
    pending = Package.query.filter(Package.zone_id.is_(None)).count()
    exceptions = ExceptionRecord.query.count()
    
    report.total_packages = total
    report.sorted_packages = sorted_pkgs
    report.pending_packages = pending
    report.exception_count = exceptions

    report.verified_zones = Zone.query.filter_by(verified=True).count()
    report.total_zones = Zone.query.count()

    db.session.commit()


@main_bp.route('/api/export/sorting/all', methods=['GET'])
def export_sorting_all():
    wb = Workbook()
    wb.remove(wb.active)
    
    zones = Zone.query.order_by(Zone.name).all()
    
    for zone in zones:
        ws = wb.create_sheet(title=zone.name)
        packages = Package.query.filter_by(zone_id=zone.id).order_by(Package.tracking_number).all()
        
        header_font = Font(bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color=zone.color.replace('#', ''), end_color=zone.color.replace('#', ''), fill_type='solid')
        
        ws.append(['运单号', '收件人地址', '邮政编码', '状态', '派送员', '复核状态', '复核人', '复核时间'])
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center')
        
        for pkg in packages:
            status_text = {'pending': '待分拣', 'sorted': '已分拣', 'delivering': '派送中', 'exception': '异常', 'delivered': '已签收', 'verified': '已复核'}.get(pkg.status, pkg.status)
            verify_text = '已复核' if zone.verified else ''
            verified_by = zone.verified_by if zone.verified and zone.verified_by else ''
            verified_at = zone.verified_at.strftime('%Y-%m-%d %H:%M:%S') if zone.verified and zone.verified_at else ''
            ws.append([
                pkg.tracking_number,
                pkg.recipient_address,
                pkg.postal_code or '',
                status_text,
                pkg.courier.name if pkg.courier else '',
                verify_text,
                verified_by,
                verified_at
            ])
        
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            ws.column_dimensions[column_letter].width = max_length + 2
    
    ws_pending = wb.create_sheet(title='待人工处理')
    pending_packages = Package.query.filter(Package.zone_id.is_(None)).order_by(Package.tracking_number).all()
    
    header_fill = PatternFill(start_color='95A5A6', end_color='95A5A6', fill_type='solid')
    ws_pending.append(['运单号', '收件人地址', '邮政编码', '状态', '原因'])
    for cell in ws_pending[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
    
    for pkg in pending_packages:
        reason = '邮编未匹配到区域'
        ws_pending.append([
            pkg.tracking_number,
            pkg.recipient_address,
            pkg.postal_code or '',
            '待人工处理',
            reason
        ])
    
    for column in ws_pending.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws_pending.column_dimensions[column_letter].width = max_length + 2
    
    today = date.today()
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    filename = f'分拣清单_全部_{today.strftime("%Y%m%d")}.xlsx'
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@main_bp.route('/api/export/sorting/<int:zone_id>', methods=['GET'])
def export_sorting(zone_id):
    if zone_id == 0:
        packages = Package.query.filter(Package.zone_id.is_(None)).all()
        sheet_name = '待人工处理'
    else:
        zone = Zone.query.get_or_404(zone_id)
        packages = Package.query.filter_by(zone_id=zone_id).all()
        sheet_name = zone.name
    
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    
    ws.append(['运单号', '收件人地址', '邮政编码', '状态', '派送员'])
    
    for pkg in packages:
        status_text = {'pending': '待分拣', 'sorted': '已分拣', 'delivering': '派送中', 'exception': '异常', 'delivered': '已签收'}.get(pkg.status, pkg.status)
        ws.append([
            pkg.tracking_number,
            pkg.recipient_address,
            pkg.postal_code or '',
            status_text,
            pkg.courier.name if pkg.courier else ''
        ])
    
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column_letter].width = max_length + 2
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    filename = f'分拣清单_{sheet_name}_{date.today().strftime("%Y%m%d")}.xlsx'
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


today = date.today()


@main_bp.route('/api/export/route/<int:courier_id>', methods=['GET'])
def export_route(courier_id):
    courier = Courier.query.get_or_404(courier_id)
    today = date.today()
    routes = DeliveryRoute.query.filter_by(courier_id=courier_id, date=today).order_by(DeliveryRoute.created_at).all()
    
    wb = Workbook()
    ws = wb.active
    ws.title = '派送路线'
    
    header_font = Font(bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='667EEA', end_color='667EEA', fill_type='solid')
    
    ws.append(['派送员', courier.name])
    ws.append(['日期', today.strftime('%Y-%m-%d')])
    ws.append([])
    
    total_distance_from_db = sum(r.total_distance for r in routes)
    total_duration_from_db = sum(r.estimated_duration for r in routes)
    total_pkg_count = sum(r.package_count for r in routes)
    
    ws.append(['汇总信息', ''])
    ws.append(['路线数', len(routes)])
    ws.append(['总包裹数', total_pkg_count])
    ws.append(['总里程(km)', round(total_distance_from_db, 2)])
    ws.append(['预计总时长(分钟)', round(total_duration_from_db, 1)])
    ws.append([])
    
    headers = ['顺序', '区域', '运单号', '收件人地址', '邮政编码', '距上一站(km)', '预计到达']
    ws.append(headers)
    for cell in ws[ws.max_row]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center')
    
    order_num = 1
    
    for route in routes:
        zone = route.zone
        if route.route_order:
            try:
                pkg_ids = eval(route.route_order)
            except:
                pkg_ids = []
            
            depot_lat = zone.center_lat or 39.9
            depot_lng = zone.center_lng or 116.4
            prev_lat, prev_lng = depot_lat, depot_lng
            
            current_time = datetime.now().replace(minute=0, second=0, microsecond=0)
            elapsed_minutes = 0
            
            for pkg_id in pkg_ids:
                pkg = Package.query.get(pkg_id)
                if pkg:
                    dist = 0
                    if prev_lat is not None and pkg.latitude is not None:
                        dist = haversine_distance(prev_lat, prev_lng, pkg.latitude, pkg.longitude)
                    
                    travel_minutes = dist / 30 * 60
                    elapsed_minutes += travel_minutes
                    eta = current_time + timedelta(minutes=elapsed_minutes)
                    elapsed_minutes += 5
                    
                    ws.append([
                        order_num,
                        zone.name if zone else '',
                        pkg.tracking_number,
                        pkg.recipient_address,
                        pkg.postal_code or '',
                        round(dist, 2),
                        eta.strftime('%H:%M')
                    ])
                    
                    order_num += 1
                    prev_lat, prev_lng = pkg.latitude, pkg.longitude
    
    ws.append([])
    summary_font = Font(bold=True)
    ws.append(['核对：数据库存储总里程(km)', round(total_distance_from_db, 2)])
    ws.append(['核对：数据库存储总时长(分钟)', round(total_duration_from_db, 1)])
    ws[ws.max_row - 1][0].font = summary_font
    ws[ws.max_row][0].font = summary_font
    
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column_letter].width = max_length + 2
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    filename = f'派送路线_{courier.name}_{today.strftime("%Y%m%d")}.xlsx'
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@main_bp.route('/api/delivery/routes/today', methods=['GET'])
def get_today_routes():
    courier_id = request.args.get('courier_id', type=int)
    date_str = request.args.get('date')
    
    if date_str:
        try:
            query_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return jsonify({'error': '日期格式错误，请使用 YYYY-MM-DD'}), 400
    else:
        query_date = date.today()
    
    query = DeliveryRoute.query.filter_by(date=query_date)
    if courier_id:
        query = query.filter_by(courier_id=courier_id)
    
    routes = query.order_by(DeliveryRoute.created_at).all()
    result = []
    
    for route in routes:
        route_data = {
            'id': route.id,
            'courier_id': route.courier_id,
            'courier_name': route.courier.name if route.courier else '',
            'zone_id': route.zone_id,
            'zone_name': route.zone.name if route.zone else '',
            'total_distance': round(route.total_distance, 2),
            'estimated_duration': round(route.estimated_duration, 1),
            'package_count': route.package_count,
            'route_order': route.route_order,
            'status': route.status or 'pending'
        }
        
        zone = route.zone
        if zone and route.route_order:
            try:
                pkg_ids = eval(route.route_order)
            except:
                pkg_ids = []
            
            depot_lat = zone.center_lat or 39.9
            depot_lng = zone.center_lng or 116.4
            coords = [[depot_lat, depot_lng]]
            stops = []
            
            current_time = datetime.now().replace(minute=0, second=0, microsecond=0)
            elapsed_minutes = 0
            prev_lat, prev_lng = depot_lat, depot_lng
            
            for i, pkg_id in enumerate(pkg_ids):
                pkg = Package.query.get(pkg_id)
                if pkg and pkg.latitude and pkg.longitude:
                    coords.append([pkg.latitude, pkg.longitude])
                    dist = haversine_distance(prev_lat, prev_lng, pkg.latitude, pkg.longitude)
                    travel_minutes = dist / 30 * 60
                    elapsed_minutes += travel_minutes
                    eta = current_time + timedelta(minutes=elapsed_minutes)
                    elapsed_minutes += 5
                    
                    stops.append({
                        'order': i + 1,
                        'package_id': pkg.id,
                        'tracking_number': pkg.tracking_number,
                        'address': pkg.recipient_address,
                        'latitude': pkg.latitude,
                        'longitude': pkg.longitude,
                        'distance_from_prev': round(dist, 2),
                        'eta': eta.strftime('%H:%M')
                    })
                    prev_lat, prev_lng = pkg.latitude, pkg.longitude
            
            coords.append([depot_lat, depot_lng])
            route_data['coordinates'] = coords
            route_data['stops'] = stops
            route_data['depot'] = {'lat': depot_lat, 'lng': depot_lng}
        
        result.append(route_data)
    
    return jsonify(result)


@main_bp.route('/api/delivery/dispatch-board', methods=['GET'])
def get_dispatch_board():
    date_str = request.args.get('date')
    zone_id = request.args.get('zone_id', type=int)
    status = request.args.get('status')
    
    if date_str:
        try:
            query_date = datetime.strptime(date_str, '%Y-%m-%d').date()
        except ValueError:
            return jsonify({'error': '日期格式错误，请使用 YYYY-MM-DD'}), 400
    else:
        query_date = date.today()
    
    couriers = Courier.query.all()
    query = DeliveryRoute.query.filter_by(date=query_date)
    
    if zone_id:
        query = query.filter_by(zone_id=zone_id)
    if status:
        query = query.filter_by(status=status)
    
    today_routes = query.all()

    routes_by_courier = {}
    for route in today_routes:
        routes_by_courier.setdefault(route.courier_id, []).append(route)

    result = []
    for courier in couriers:
        courier_routes = routes_by_courier.get(courier.id, [])
        has_route = len(courier_routes) > 0
        route_list = []
        total_packages = 0
        total_distance = 0
        total_duration = 0
        completed_packages = 0
        route_count = len(courier_routes)

        for route in courier_routes:
            zone = route.zone
            stops = []
            if route.route_order:
                try:
                    pkg_ids = eval(route.route_order)
                except:
                    pkg_ids = []

                depot_lat = zone.center_lat or 39.9 if zone else 39.9
                depot_lng = zone.center_lng or 116.4 if zone else 116.4
                current_time = datetime.now().replace(minute=0, second=0, microsecond=0)
                elapsed_minutes = 0
                prev_lat, prev_lng = depot_lat, depot_lng

                for i, pkg_id in enumerate(pkg_ids):
                    pkg = Package.query.get(pkg_id)
                    if pkg:
                        dist = haversine_distance(prev_lat, prev_lng, pkg.latitude, pkg.longitude) if pkg.latitude and pkg.longitude else 0
                        travel_minutes = dist / 30 * 60
                        elapsed_minutes += travel_minutes
                        eta = current_time + timedelta(minutes=elapsed_minutes)
                        elapsed_minutes += 5
                        stops.append({
                            'order': i + 1,
                            'tracking_number': pkg.tracking_number,
                            'address': pkg.recipient_address,
                            'eta': eta.strftime('%H:%M')
                        })
                        prev_lat, prev_lng = pkg.latitude or prev_lat, pkg.longitude or prev_lng

            route_list.append({
                'route_id': route.id,
                'zone_name': zone.name if zone else '',
                'status': route.status or 'pending',
                'package_count': route.package_count,
                'total_distance': round(route.total_distance, 2),
                'stops': stops
            })
            total_packages += route.package_count
            total_distance += route.total_distance
            total_duration += route.estimated_duration
            
            if route.status == 'completed':
                completed_packages += route.package_count

        estimated_work_hours = round(total_duration / 60, 1)
        completion_rate = round(completed_packages / total_packages * 100, 0) if total_packages > 0 else 0
        
        if total_packages <= 5:
            workload_level = 'light'
        elif total_packages <= 10:
            workload_level = 'normal'
        elif total_packages <= 15:
            workload_level = 'heavy'
        else:
            workload_level = 'overload'

        result.append({
            'courier_id': courier.id,
            'courier_name': courier.name,
            'has_route': has_route,
            'routes': route_list,
            'total_packages': total_packages,
            'total_distance': round(total_distance, 2),
            'route_count': route_count,
            'estimated_work_hours': estimated_work_hours,
            'completed_packages': completed_packages,
            'completion_rate': completion_rate,
            'workload_level': workload_level
        })

    return jsonify(result)


@main_bp.route('/api/delivery/routes/<int:route_id>/reorder', methods=['PUT'])
def reorder_route(route_id):
    route = DeliveryRoute.query.get_or_404(route_id)
    data = request.get_json()
    order = data.get('order', [])

    if not order:
        return jsonify({'success': False, 'error': '请提供新的站点顺序'}), 400

    try:
        original_pkg_ids = eval(route.route_order) if route.route_order else []
    except:
        original_pkg_ids = []

    if set(order) != set(original_pkg_ids) or len(order) != len(original_pkg_ids):
        return jsonify({'success': False, 'error': '包裹列表与原路线不一致'}), 400

    zone = route.zone
    depot_lat = zone.center_lat or 39.9 if zone else 39.9
    depot_lng = zone.center_lng or 116.4 if zone else 116.4

    total_distance = 0
    prev_lat, prev_lng = depot_lat, depot_lng
    stops = []
    current_time = datetime.now().replace(minute=0, second=0, microsecond=0)
    elapsed_minutes = 0

    for i, pkg_id in enumerate(order):
        pkg = Package.query.get(pkg_id)
        if not pkg:
            continue
        dist = haversine_distance(prev_lat, prev_lng, pkg.latitude, pkg.longitude) if pkg.latitude and pkg.longitude else 0
        total_distance += dist
        travel_minutes = dist / 30 * 60
        elapsed_minutes += travel_minutes
        eta = current_time + timedelta(minutes=elapsed_minutes)
        elapsed_minutes += 5

        pkg.delivery_order = i + 1
        stops.append({
            'order': i + 1,
            'package_id': pkg.id,
            'tracking_number': pkg.tracking_number,
            'address': pkg.recipient_address,
            'latitude': pkg.latitude,
            'longitude': pkg.longitude,
            'distance_from_prev': round(dist, 2),
            'eta': eta.strftime('%H:%M')
        })
        prev_lat, prev_lng = pkg.latitude or prev_lat, pkg.longitude or prev_lng

    total_distance += haversine_distance(prev_lat, prev_lng, depot_lat, depot_lng)
    estimated_duration = total_distance / 30 * 60 + len(order) * 5

    route.route_order = str(order)
    route.total_distance = round(total_distance, 2)
    route.estimated_duration = round(estimated_duration, 1)
    route.package_count = len(order)

    db.session.commit()

    route_coords = [[depot_lat, depot_lng]]
    for s in stops:
        if s['latitude'] and s['longitude']:
            route_coords.append([s['latitude'], s['longitude']])
    route_coords.append([depot_lat, depot_lng])

    return jsonify({
        'success': True,
        'route': {
            'id': route.id,
            'courier_id': route.courier_id,
            'courier_name': route.courier.name if route.courier else '',
            'zone_id': route.zone_id,
            'zone_name': zone.name if zone else '',
            'status': route.status or 'pending',
            'package_count': len(order),
            'total_distance': round(total_distance, 2),
            'estimated_duration': round(estimated_duration, 1),
            'route_order': str(order),
            'coordinates': route_coords,
            'stops': stops
        }
    })


@main_bp.route('/api/delivery/routes/<int:route_id>/status', methods=['PUT'])
def update_route_status(route_id):
    route = DeliveryRoute.query.get_or_404(route_id)
    data = request.get_json()
    new_status = data.get('status')

    if new_status not in ('pending', 'delivering', 'completed'):
        return jsonify({'error': '无效的路线状态'}), 400

    route.status = new_status

    if new_status == 'completed':
        if route.route_order:
            try:
                pkg_ids = eval(route.route_order)
            except:
                pkg_ids = []
            for pkg_id in pkg_ids:
                pkg = Package.query.get(pkg_id)
                if pkg:
                    pkg.status = 'delivered'

    db.session.commit()

    return jsonify({'success': True, 'status': new_status})


@main_bp.route('/api/zones/<int:zone_id>/verify', methods=['POST'])
def verify_zone(zone_id):
    zone = Zone.query.get_or_404(zone_id)
    zone.verified = True
    zone.verified_at = datetime.now()
    zone.verified_by = '主管'
    log_verification(zone.id, zone.name, 'verify', 'manual')

    Package.query.filter_by(zone_id=zone_id, is_exception=False).update({'status': 'verified'}, synchronize_session=False)

    db.session.commit()
    update_daily_report()

    return jsonify({'success': True, 'verified': True, 'verified_by': zone.verified_by, 'verified_at': zone.verified_at.strftime('%Y-%m-%d %H:%M:%S')})


@main_bp.route('/api/zones/<int:zone_id>/unverify', methods=['POST'])
def unverify_zone(zone_id):
    zone = Zone.query.get_or_404(zone_id)
    zone.verified = False
    zone.verified_at = None
    log_verification(zone.id, zone.name, 'unverify', 'manual')

    Package.query.filter_by(zone_id=zone_id, status='verified').update({'status': 'sorted'}, synchronize_session=False)

    db.session.commit()
    update_daily_report()

    return jsonify({'success': True, 'verified': False})


@main_bp.route('/api/packages/<int:package_id>/resolve', methods=['POST'])
def resolve_package(package_id):
    pkg = Package.query.get_or_404(package_id)
    data = request.get_json()
    zone_id = data.get('zone_id')

    if not zone_id:
        return jsonify({'error': '请选择区域'}), 400

    zone = Zone.query.get(zone_id)
    if not zone:
        return jsonify({'error': '区域不存在'}), 404

    if zone.verified:
        zone.verified = False
        zone.verified_at = None
        log_verification(zone.id, zone.name, 'unverify', 'resolve_pending')

    pkg.zone_id = zone.id
    pkg.zone_name = zone.name
    pkg.courier_id = zone.courier_id
    pkg.status = 'sorted'
    pkg.is_exception = False

    db.session.commit()
    update_daily_report()

    return jsonify({'success': True})


@main_bp.route('/api/packages/all', methods=['GET'])
def get_all_packages():
    packages = Package.query.all()
    result = []
    for pkg in packages:
        result.append({
            'id': pkg.id,
            'tracking_number': pkg.tracking_number,
            'recipient_address': pkg.recipient_address,
            'postal_code': pkg.postal_code,
            'zone_id': pkg.zone_id,
            'zone_name': pkg.zone_name,
            'latitude': pkg.latitude,
            'longitude': pkg.longitude,
            'status': pkg.status,
            'is_exception': pkg.is_exception,
            'courier_name': pkg.courier.name if pkg.courier else None,
            'delivery_order': pkg.delivery_order
        })
    return jsonify(result)


@main_bp.route('/api/verification-logs', methods=['GET'])
def get_verification_logs():
    date_str = request.args.get('date')
    
    query = VerificationLog.query
    
    if date_str:
        try:
            query_date = datetime.strptime(date_str, '%Y-%m-%d').date()
            query = query.filter(db.func.date(VerificationLog.created_at) == query_date)
        except ValueError:
            return jsonify({'error': '日期格式错误，请使用 YYYY-MM-DD'}), 400
    
    logs = query.order_by(VerificationLog.created_at.desc()).all()
    result = []
    
    for log in logs:
        result.append({
            'id': log.id,
            'zone_id': log.zone_id,
            'zone_name': log.zone_name,
            'action': log.action,
            'operator': log.operator,
            'reason': log.reason,
            'note': log.note,
            'created_at': log.created_at.strftime('%Y-%m-%d %H:%M:%S')
        })
    
    return jsonify(result)
