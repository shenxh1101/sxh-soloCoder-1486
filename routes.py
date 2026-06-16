import os
import csv
import io
import math
import random
from datetime import datetime, date
from flask import Blueprint, request, jsonify, render_template, send_file
from openpyxl import Workbook

from app import db
from models import Zone, Courier, Package, ExceptionRecord, DeliveryRoute, DailyReport

main_bp = Blueprint('main', __name__)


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
            'courier_name': zone.courier.name if zone.courier else None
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
    
    db.session.commit()
    
    if coords:
        rematch_packages_by_polygon(zone)
    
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


def rematch_packages_by_polygon(zone):
    coords_str = zone.polygon_coords
    if not coords_str:
        return
    
    try:
        coords = eval(coords_str)
    except:
        return
    
    packages = Package.query.filter(Package.latitude.isnot(None), Package.longitude.isnot(None)).all()
    
    for pkg in packages:
        if point_in_polygon(pkg.latitude, pkg.longitude, coords):
            pkg.zone_id = zone.id
            pkg.zone_name = zone.name
            if zone.courier_id:
                pkg.courier_id = zone.courier_id
    
    db.session.commit()


def point_in_polygon(lat, lng, polygon):
    n = len(polygon)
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
        zones = Zone.query.all()
        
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
                
                matched_zone = None
                for zone in zones:
                    if postal_code and postal_code.startswith(zone.code_prefix):
                        matched_zone = zone
                        break
                
                if matched_zone:
                    pkg.zone_id = matched_zone.id
                    pkg.zone_name = matched_zone.name
                    if matched_zone.courier_id:
                        pkg.courier_id = matched_zone.courier_id
                    pkg.status = 'sorted'
                else:
                    pkg.zone_name = '待人工处理'
                    pkg.status = 'pending'
                
                if postal_code:
                    pkg.latitude, pkg.longitude = generate_coords_from_postal(postal_code)
                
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
    
    if zone_id:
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
            'count': count
        })
    
    pending_count = Package.query.filter(Package.zone_id.is_(None)).count()
    result.append({
        'zone_id': None,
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
                pkg.zone_id = zone.id
                pkg.zone_name = zone.name
                pkg.status = 'sorted'
                if zone.courier_id:
                    pkg.courier_id = zone.courier_id
        else:
            pkg.zone_id = None
            pkg.zone_name = '待人工处理'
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
        is_exception=False, 
        status='sorted'
    ).filter(Package.latitude.isnot(None)).all()
    
    if len(packages) == 0:
        return jsonify({'error': '该区域没有可派送的包裹'}), 400
    
    route = tsp_optimization(zone, packages)
    
    route_record = DeliveryRoute(
        courier_id=zone.courier_id,
        date=date.today(),
        zone_id=zone_id,
        total_distance=route['total_distance'],
        estimated_duration=route['estimated_duration'],
        package_count=len(packages),
        route_order=str(route['order'])
    )
    db.session.add(route_record)
    
    for i, pkg_id in enumerate(route['order']):
        pkg = Package.query.get(pkg_id)
        if pkg:
            pkg.delivery_order = i + 1
            pkg.status = 'delivering'
    
    db.session.commit()
    
    return jsonify({
        'success': True,
        'route': {
            'courier_name': zone.courier.name,
            'zone_name': zone.name,
            'package_count': len(packages),
            'total_distance': round(route['total_distance'], 2),
            'estimated_duration': round(route['estimated_duration'], 1),
            'order': route['order_details']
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
    
    for idx in order[1:]:
        pkg_id = all_points[idx][0]
        package_order.append(pkg_id)
        order_details.append({
            'package_id': pkg_id,
            'address': all_points[idx][3],
            'distance_from_prev': round(distance_matrix[order[order.index(idx)-1]][idx], 2)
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
    report = DailyReport.query.filter_by(date=date.today()).first()
    
    zones = Zone.query.all()
    zone_stats = []
    
    total_packages = Package.query.count()
    total_distance = 0
    total_duration = 0
    
    couriers = Courier.query.all()
    courier_stats = []
    
    for courier in couriers:
        pkg_count = Package.query.filter_by(courier_id=courier.id, is_exception=False).count()
        routes = DeliveryRoute.query.filter_by(courier_id=courier.id, date=date.today()).all()
        dist = sum(r.total_distance for r in routes)
        dur = sum(r.estimated_duration for r in routes)
        
        courier_stats.append({
            'courier_name': courier.name,
            'package_count': pkg_count,
            'total_distance': round(dist, 2),
            'estimated_duration': round(dur, 1)
        })
        
        total_distance += dist
        total_duration += dur
    
    for zone in zones:
        count = Package.query.filter_by(zone_id=zone.id).count()
        zone_stats.append({
            'zone_name': zone.name,
            'package_count': count
        })
    
    pending_count = Package.query.filter(Package.zone_id.is_(None)).count()
    exception_count = ExceptionRecord.query.count()
    
    return jsonify({
        'date': date.today().strftime('%Y-%m-%d'),
        'total_packages': total_packages,
        'pending_packages': pending_count,
        'exception_count': exception_count,
        'total_distance': round(total_distance, 2),
        'total_duration': round(total_duration, 1),
        'zone_stats': zone_stats,
        'courier_stats': courier_stats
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
    
    db.session.commit()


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
        ws.append([
            pkg.tracking_number,
            pkg.recipient_address,
            pkg.postal_code or '',
            pkg.status,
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


@main_bp.route('/api/export/route/<int:courier_id>', methods=['GET'])
def export_route(courier_id):
    courier = Courier.query.get_or_404(courier_id)
    routes = DeliveryRoute.query.filter_by(courier_id=courier_id, date=date.today()).all()
    
    wb = Workbook()
    ws = wb.active
    ws.title = '派送路线'
    
    ws.append(['派送员', courier.name])
    ws.append(['日期', date.today().strftime('%Y-%m-%d')])
    ws.append([])
    ws.append(['顺序', '运单号', '收件人地址', '邮政编码', '距上一站(km)'])
    
    total_dist = 0
    order_num = 1
    
    for route in routes:
        zone = route.zone
        if route.route_order:
            try:
                pkg_ids = eval(route.route_order)
            except:
                pkg_ids = []
            
            prev_pkg = None
            for pkg_id in pkg_ids:
                pkg = Package.query.get(pkg_id)
                if pkg:
                    dist = 0
                    if prev_pkg and prev_pkg.latitude and pkg.latitude:
                        dist = haversine_distance(
                            prev_pkg.latitude, prev_pkg.longitude,
                            pkg.latitude, pkg.longitude
                        )
                    
                    ws.append([
                        order_num,
                        pkg.tracking_number,
                        pkg.recipient_address,
                        pkg.postal_code or '',
                        round(dist, 2)
                    ])
                    
                    total_dist += dist
                    order_num += 1
                    prev_pkg = pkg
    
    ws.append([])
    ws.append(['总里程(km)', round(total_dist, 2)])
    ws.append(['预计时长(分钟)', round(total_dist / 30 * 60 + (order_num - 1) * 5, 1)])
    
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
    
    filename = f'派送路线_{courier.name}_{date.today().strftime("%Y%m%d")}.xlsx'
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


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
