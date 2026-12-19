# app/routes/admin.py
import re
import os
import tempfile
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from flask import current_app, Blueprint, render_template, request, redirect, url_for, session, flash, jsonify, send_file
from app.utils.decorators import manager_required, admin_required
from app.services.transport_generator import generate_transport_docx

admin_bp = Blueprint('admin', __name__)


@admin_bp.route('/admin')
@manager_required
def admin_panel():
    try:
        db = current_app.config.get('db')
        users = db.get_all_users()
        audit_log = db.get_audit_log(50)
        user_rights = session.get('user_rights')
        return render_template('admin.html', users=users, audit_log=audit_log, user_rights=user_rights)
    except Exception as e:
        print(f"Ошибка в admin_panel: {e}")
        flash('Ошибка загрузки панели администратора', 'danger')
        return redirect(url_for('settings.settings_page'))


@admin_bp.route('/admin/add_user', methods=['POST'])
@manager_required
def add_user():
    try:
        login = request.form.get('login', '').strip()
        email = request.form.get('email', '').strip()
        password = request.form.get('password', '')
        fname = request.form.get('fname', '').strip()
        lname = request.form.get('lname', '').strip()
        enterprise = request.form.get('enterprise', 'ООО "Верофарм"')
        plant = request.form.get('plant', 'Вольгинский')
        rights = request.form.get('rights', 'Оператор СиМ')
        status = request.form.get('status', 'active')

        no_password_login = 1 if rights == 'Мастер/оператор ГП' else (1 if request.form.get('no_password_login') else 0)

        if session.get('user_rights') == 'Менеджер ОСЛ' and rights != 'Оператор СиМ':
            flash('Менеджер ОСЛ может создавать только "Оператор СиМ"', 'danger')
            return redirect(url_for('admin.admin_panel'))

        if not login or not email or not password:
            flash('Логин, email и пароль обязательны', 'warning')
            return redirect(url_for('admin.admin_panel'))

        if len(password) < 6:
            flash('Пароль должен содержать минимум 6 символов', 'warning')
            return redirect(url_for('admin.admin_panel'))

        user_data = {
            'login': login, 'email': email, 'password': password,
            'fname': fname, 'lname': lname, 'enterprise': enterprise,
            'plant': plant, 'rights': rights, 'status': status,
            'no_password_login': no_password_login
        }

        db = current_app.config.get('db')
        success, message = db.add_user(user_data)
        flash(message, 'success' if success else 'danger')
        return redirect(url_for('admin.admin_panel'))
    except Exception as e:
        flash('Ошибка при добавлении пользователя', 'danger')
        return redirect(url_for('admin.admin_panel'))


@admin_bp.route('/admin/delete_user/<login>', methods=['POST'])
@admin_required
def delete_user(login):
    if login == session['user']:
        flash('Нельзя удалить самого себя', 'danger')
        return redirect(url_for('admin.admin_panel'))
    db = current_app.config.get('db')
    success, message = db.delete_user(login)
    flash(message, 'success' if success else 'danger')
    return redirect(url_for('admin.admin_panel'))


@admin_bp.route('/admin/block_user/<login>', methods=['POST'])
@manager_required
def block_user(login):
    if login == session['user']:
        flash('Нельзя заблокировать самого себя', 'danger')
        return redirect(url_for('admin.admin_panel'))

    db = current_app.config.get('db')
    target_user = db.find_user(login)

    if session.get('user_rights') == 'Менеджер ОСЛ':
        if not target_user or target_user.get('rights') != 'Оператор СиМ':
            flash('Менеджер ОСЛ может блокировать только "Оператор СиМ"', 'danger')
            return redirect(url_for('admin.admin_panel'))

    success, message = db.block_user(login)
    flash(message, 'success' if success else 'danger')
    return redirect(url_for('admin.admin_panel'))


@admin_bp.route('/admin/unblock_user/<login>', methods=['POST'])
@manager_required
def unblock_user(login):
    db = current_app.config.get('db')
    target_user = db.find_user(login)

    if session.get('user_rights') == 'Менеджер ОСЛ':
        if not target_user or target_user.get('rights') != 'Оператор СиМ':
            flash('Менеджер ОСЛ может разблокировать только "Оператор СиМ"', 'danger')
            return redirect(url_for('admin.admin_panel'))

    success, message = db.unblock_user(login)
    flash(message, 'success' if success else 'danger')
    return redirect(url_for('admin.admin_panel'))


@admin_bp.route('/admin/update_user/<login>', methods=['POST'])
@admin_required
def update_user(login):
    new_data = {
        'email': request.form.get('email', '').strip(),
        'fname': request.form.get('fname', '').strip(),
        'lname': request.form.get('lname', '').strip(),
        'enterprise': request.form.get('enterprise', 'ООО "Верофарм"'),
        'plant': request.form.get('plant', 'Вольгинский'),
        'rights': request.form.get('rights', 'Оператор СиМ'),
        'status': request.form.get('status', 'active'),
        'no_password_login': 1 if request.form.get('no_password_login') else 0
    }

    new_password = request.form.get('password', '')
    if new_password:
        if len(new_password) < 6:
            flash('Пароль должен содержать минимум 6 символов', 'warning')
            return redirect(url_for('admin.admin_panel'))
        new_data['password'] = new_password

    db = current_app.config.get('db')
    success, message = db.update_user(login, new_data)
    flash(message, 'success' if success else 'danger')
    return redirect(url_for('admin.admin_panel'))


@admin_bp.route('/admin/get_user_data/<login>')
@manager_required
def get_user_data(login):
    db = current_app.config.get('db')
    user = db.find_user(login)
    if user:
        return jsonify({
            'success': True,
            'email': user.get('email', ''),
            'fname': user.get('fname', ''),
            'lname': user.get('lname', ''),
            'enterprise': user.get('enterprise', 'ООО "Верофарм"'),
            'plant': user.get('plant', 'Вольгинский'),
            'rights': user.get('rights', 'Оператор СиМ'),
            'status': user.get('status', 'active'),
            'no_password_login': user.get('no_password_login', 0)
        })
    return jsonify({'success': False, 'error': 'Пользователь не найден'})


@admin_bp.route('/admin/login_audit')
@admin_required
def login_audit():
    db = current_app.config.get('db')
    logs = db.get_login_audit(100)
    return render_template('login_audit.html', logs=logs)


@admin_bp.route('/admin/transport/<table_mode>')
@admin_required
def transport_admin(table_mode):
    if table_mode not in ['working', 'training']:
        flash('Неверный тип таблицы', 'danger')
        return redirect(url_for('admin.admin_panel'))

    transport_db = current_app.config.get('transport_db')
    table_name = f"transport_{table_mode}"
    requests = transport_db.get_all_requests(table_name)

    return render_template('transport_admin.html', requests=requests, table_mode=table_mode)


@admin_bp.route('/admin/transport/update/<table_mode>/<int:req_id>', methods=['POST'])
@admin_required
def transport_update(table_mode, req_id):
    if table_mode not in ['working', 'training']:
        flash('Неверный тип таблицы', 'danger')
        return redirect(url_for('admin.admin_panel'))

    transport_db = current_app.config.get('transport_db')
    table_name = f"transport_{table_mode}"

    data = {
        'order_number': request.form.get('order_number'),
        'order_date': request.form.get('order_date'),
        'sender': request.form.get('sender'),
        'loading_place': request.form.get('loading_place'),
        'loading_contact': request.form.get('loading_contact'),
        'supply_date': request.form.get('supply_date'),
        'supply_time': request.form.get('supply_time'),
        'delivery_date': request.form.get('delivery_date'),
        'delivery_time': request.form.get('delivery_time'),
        'receiver': request.form.get('receiver'),
        'delivery_address': request.form.get('delivery_address'),
        'unloading_contact': request.form.get('unloading_contact'),
        'cargo_name': request.form.get('cargo_name'),
        'quantity': request.form.get('quantity', 0, type=int),
        'vehicle_type': request.form.get('vehicle_type'),
        'temperature_mode': request.form.get('temperature_mode'),
        'comments': request.form.get('comments'),
        'driver_name': request.form.get('driver_name'),
        'driver_data': request.form.get('driver_data'),
        'driver_phone': request.form.get('driver_phone'),
        'vehicle_number': request.form.get('vehicle_number'),
        'author': request.form.get('author'),
        'po': request.form.get('po', 0, type=int)
    }

    transport_db.update_request(table_name, req_id, data)
    flash('Заявка обновлена', 'success')
    return redirect(url_for('admin.transport_admin', table_mode=table_mode))


@admin_bp.route('/admin/transport/delete/<table_mode>/<int:req_id>', methods=['POST'])
@admin_required
def transport_delete(table_mode, req_id):
    if table_mode not in ['working', 'training']:
        flash('Неверный тип таблицы', 'danger')
        return redirect(url_for('admin.admin_panel'))

    transport_db = current_app.config.get('transport_db')
    table_name = f"transport_{table_mode}"

    transport_db.delete_request(table_name, req_id)
    flash('Заявка удалена', 'danger')
    return redirect(url_for('admin.transport_admin', table_mode=table_mode))


@admin_bp.route('/admin/transport/download_docx/<table_mode>/<int:req_id>')
@admin_required
def transport_download_docx(table_mode, req_id):
    if table_mode not in ['working', 'training']:
        flash('Неверный тип таблицы', 'danger')
        return redirect(url_for('admin.admin_panel'))

    transport_db = current_app.config.get('transport_db')
    table_name = f"transport_{table_mode}"
    req = transport_db.get_request_by_id(table_name, req_id)
    if not req:
        flash('Заявка не найдена', 'danger')
        return redirect(url_for('admin.transport_admin', table_mode=table_mode))

    try:
        route_name = req.get('route_name') or ''
        if not route_name:
            sender = (req.get('sender') or '').lower()
            receiver = (req.get('receiver') or '').lower()
            if 'доминант' in sender and 'вольгин' in receiver:
                route_name = 'РТЭ Доминанта - Вольгинский'
            else:
                route_name = 'РТЭ Вольгинский - Доминанта'

        data = dict(req)
        data['route_name'] = route_name

        # Стоимость груза из comments, если cost не задан
        cost_val = data.get('cost')
        if cost_val is None or cost_val == '':
            comments = data.get('comments') or ''
            m = re.search(r'Стоимость груза\s*([\d\s]+)', comments)
            if m:
                cost_raw = m.group(1).replace(' ', '').strip()
                try:
                    cost_val = int(float(cost_raw))
                except (ValueError, TypeError):
                    cost_val = None
        if cost_val is not None:
            data['cost'] = cost_val

        save_dir = tempfile.mkdtemp()
        filepath, filename = generate_transport_docx(data, save_dir)
        db = current_app.config.get('db')
        db.log_action(session['user'], 'TRANSPORT_DOWNLOAD_DOCX',
                      f"Сформирован бланк заявки №{req.get('order_number')} ({table_mode}).")
        return send_file(
            filepath,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )
    except Exception as e:
        print(f"Ошибка при формировании бланка: {e}")
        import traceback
        traceback.print_exc()
        flash(f'Ошибка при формировании бланка: {str(e)}', 'danger')
        return redirect(url_for('admin.transport_admin', table_mode=table_mode))


@admin_bp.route('/admin/transport/export/<table_mode>')
@admin_required
def transport_export(table_mode):
    if table_mode not in ['working', 'training']:
        flash('Неверный тип таблицы', 'danger')
        return redirect(url_for('admin.admin_panel'))

    transport_db = current_app.config.get('transport_db')
    table_name = f"transport_{table_mode}"
    requests = transport_db.get_all_requests(table_name)

    wb = Workbook()
    ws = wb.active
    ws.title = f"Заявки ({table_mode})"

    headers = [
        ('id', 'ID'), ('order_number', 'Номер поручения'), ('order_date', 'Дата поручения'),
        ('sender', 'Отправитель'), ('loading_place', 'Место подачи'), ('loading_contact', 'Контакт на загрузке'),
        ('delivery_date', 'Дата доставки'), ('delivery_time', 'Время доставки'), ('receiver', 'Получатель'),
        ('delivery_address', 'Адрес доставки'), ('unloading_contact', 'Контакт на разгрузке'),
        ('cargo_name', 'Наименование груза'), ('quantity', 'Кол-во паллет'), ('vehicle_type', 'Тип ТС'),
        ('temperature_mode', 'Температурный режим'), ('comments', 'Комментарии'),
        ('driver_name', 'ФИО водителя'), ('driver_data', 'Данные водителя'), ('driver_phone', 'Телефон водителя'),
        ('vehicle_number', 'Номер ТС'), ('author', 'Автор'), ('po', 'PO'),
        ('loading_date', 'Дата загрузки'), ('loading_time', 'Время загрузки'),
        ('supply_date', 'Дата подачи ТС'), ('supply_time', 'Время подачи ТС'),
        ('route_name', 'Маршрут'), ('created_at', 'Создана')
    ]

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1a237e", end_color="1a237e", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")

    for col_num, (_, title) in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_num, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment

    for row_idx, req in enumerate(requests, 2):
        for col_num, (key, _) in enumerate(headers, 1):
            val = req.get(key, '')
            if key in ['order_date', 'supply_date', 'delivery_date', 'loading_date'] and val:
                parts = str(val).split('-')
                if len(parts) == 3:
                    val = f"{parts[2]}.{parts[1]}.{parts[0]}"
            ws.cell(row=row_idx, column=col_num, value=val)

    for col in ws.columns:
        max_length = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_length + 2, 50)

    filename = f"Транспортные_заявки_{table_mode}.xlsx"
    filepath = os.path.join(tempfile.gettempdir(), filename)
    wb.save(filepath)

    return send_file(filepath, as_attachment=True, download_name=filename)


@admin_bp.route('/admin/transport/import/<table_mode>', methods=['POST'])
@admin_required
def transport_import(table_mode):
    if table_mode not in ['working', 'training']:
        return jsonify({'success': False, 'error': 'Неверный тип таблицы'}), 400

    if 'file' not in request.files:
        return jsonify({'success': False, 'error': 'Файл не передан'}), 400

    file = request.files['file']
    if not file.filename or not file.filename.lower().endswith(('.xls', '.xlsx')):
        return jsonify({'success': False, 'error': 'Неверный формат файла'}), 400

    try:
        wb = load_workbook(file, data_only=True)
        ws = wb.active

        headers_row = None
        for row in ws.iter_rows(min_row=1, max_row=10):
            if any(cell.value for cell in row):
                headers_row = row
                break

        if not headers_row:
            return jsonify({'success': False, 'error': 'Файл пуст'}), 400

        headers = {}
        for cell in headers_row:
            if cell.value:
                headers[str(cell.value).strip()] = cell.column

        if 'Номер поручения' not in headers:
            return jsonify({'success': False, 'error': 'Не найден столбец "Номер поручения"'}), 400

        transport_db = current_app.config.get('transport_db')
        table_name = f"transport_{table_mode}"

        field_map = {
            'Номер поручения': 'order_number', 'Дата поручения': 'order_date',
            'Отправитель': 'sender', 'Место подачи': 'loading_place',
            'Контакт на загрузке': 'loading_contact', 'Дата доставки': 'delivery_date',
            'Время доставки': 'delivery_time', 'Получатель': 'receiver',
            'Адрес доставки': 'delivery_address', 'Контакт на разгрузке': 'unloading_contact',
            'Наименование груза': 'cargo_name', 'Кол-во паллет': 'quantity',
            'Тип ТС': 'vehicle_type', 'Температурный режим': 'temperature_mode',
            'Комментарии': 'comments', 'ФИО водителя': 'driver_name',
            'Данные водителя': 'driver_data', 'Телефон водителя': 'driver_phone',
            'Номер ТС': 'vehicle_number', 'Автор': 'author', 'PO': 'po',
            'Дата загрузки': 'loading_date', 'Время загрузки': 'loading_time',
            'Дата подачи ТС': 'supply_date', 'Время подачи ТС': 'supply_time',
            'Маршрут': 'route_name'
        }

        added_count = 0
        updated_count = 0
        skipped_count = 0

        for row in ws.iter_rows(min_row=headers_row[0].row + 1):
            if not any(cell.value for cell in row):
                continue

            data = {}
            for title, field in field_map.items():
                if title in headers:
                    col_idx = headers[title] - 1
                    val = row[col_idx].value if col_idx < len(row) else None
                    if val is not None:
                        if field in ['order_date', 'supply_date', 'delivery_date', 'loading_date']:
                            if hasattr(val, 'strftime'):
                                val = val.strftime('%Y-%m-%d')
                            else:
                                val = str(val).strip()
                        data[field] = str(val).strip() if isinstance(val, str) else val

            if not data.get('order_number'):
                skipped_count += 1
                continue

            for field in field_map.values():
                if field not in data:
                    data[field] = None if field in ['quantity', 'po'] else ''

            try:
                data['quantity'] = int(float(data['quantity'])) if data['quantity'] else 0
            except (ValueError, TypeError):
                data['quantity'] = 0
            try:
                data['po'] = int(float(data['po'])) if data['po'] else 0
            except (ValueError, TypeError):
                data['po'] = 0

            existing = transport_db.get_request_by_order_number(table_name, data['order_number'])
            if existing:
                transport_db.update_request(table_name, existing['id'], data)
                updated_count += 1
            else:
                transport_db.add_request(table_name, data)
                added_count += 1

        db = current_app.config.get('db')
        db.log_action(session['user'], 'TRANSPORT_IMPORT',
                      f"Импорт в {table_mode}: добавлено {added_count}, обновлено {updated_count}, пропущено {skipped_count}.")

        return jsonify({
            'success': True,
            'message': f"Импорт завершён. Добавлено: {added_count}, обновлено: {updated_count}, пропущено (без номера): {skipped_count}."
        })

    except Exception as e:
        print(f"Ошибка импорта: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'error': f'Ошибка при чтении файла: {str(e)}'}), 500