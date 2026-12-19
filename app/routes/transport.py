# app/routes/transport.py
import os
import tempfile
import re
import traceback
from datetime import datetime, timedelta
from flask import (
    Blueprint, render_template, request, redirect, url_for,
    session, flash, send_file, current_app, send_from_directory
)
from app.utils.decorators import login_required
from app.services.transport_generator import generate_transport_docx

transport_bp = Blueprint('transport', __name__)


@transport_bp.route('/transport/menu')
@login_required
def menu():
    settings_manager = current_app.config.get('settings_manager')
    is_training = settings_manager.get('transport_table_mode') == 'training'
    rights = session.get('user_rights')
    if rights == 'Мастер/оператор ГП':
        return redirect(url_for('transport.form', route_type='gp_vol_dom'))
    elif rights in ['Оператор СиМ', 'Мастер СиМ']:
        return redirect(url_for('transport.form', route_type='mat_dom_vol'))
    return render_template('transport_menu.html', is_training=is_training)


@transport_bp.route('/transport/form/<route_type>', methods=['GET', 'POST'])
@login_required
def form(route_type):
    if route_type not in ['gp_vol_dom', 'mat_dom_vol']:
        flash('Неверное направление', 'warning')
        return redirect(url_for('main.index'))

    settings_manager = current_app.config.get('settings_manager')
    is_training = settings_manager.get('transport_table_mode') == 'training'

    if route_type == 'gp_vol_dom':
        title = "Готовая продукция Вольгинский - Домината"
        time1 = settings_manager.get('shipment_time_1') or '09:00'
        time2 = settings_manager.get('shipment_time_2') or '10:00'
        route_name = "РТЭ Вольгинский - Доминанта"
        loading_place = 'Владимирская область, Петушинский район, пос. Вольгинский, ул. Заводская, владение 120,'
        loading_contact = 'Мастер склада. тел.: +7 (492) 237-98-28, доб.: 37-12'
        delivery_address = 'Московская область, г/о Подольск, вблизи деревни Новогородово 2, территория технопарка «Сынково», склад №10'
        unloading_contact = 'Рубцова Оксана, тел: +7 (968) 874-36-08'
        cargo_name = 'Медпрепараты'
        cost = 49999990
        periods = sorted([time1, time2])
    else:
        title = "Сырье и материалы. Доминанта - Вольгинский"
        time_mat = settings_manager.get('shipment_time_dom_materials') or '11:00'
        route_name = "РТЭ Доминанта - Вольгинский"
        loading_place = 'Московская область, г/о Подольск, вблизи деревни Новогородово 2, территория технопарка «Сынково», склад №10'
        loading_contact = 'Рубцова Оксана, тел: +7 (968) 874-36-08'
        delivery_address = 'Владимирская область, Петушинский район, пос. Вольгинский, ул. Заводская, владение 120. Завод Верофарм (Abbott)'
        unloading_contact = 'Юдашкина Анастасия. Тел.: +7 (903)645 0839'
        cargo_name = 'Материалы и упаковка для производства медицинских препаратов'
        cost = 5000000
        periods = [time_mat]

    default_po_dom = settings_manager.get('default_po_dom') or 0
    default_po_from_dom = settings_manager.get('default_po_from_dom') or 0
    default_po = default_po_dom if route_type == 'gp_vol_dom' else default_po_from_dom

    rights = session.get('user_rights')
    max_cars = 4 if rights == 'Мастер/оператор ГП' else 9 if rights == 'Менеджер ОСЛ' else 25 if rights == 'Администратор' else 4

    if request.method == 'GET':
        today = datetime.now()
        if today.weekday() == 4:
            default_date = today + timedelta(days=3)
        elif today.weekday() == 5:
            default_date = today + timedelta(days=2)
        elif today.weekday() == 6:
            default_date = today + timedelta(days=1)
        else:
            default_date = today + timedelta(days=1)
        return render_template('transport_form.html',
                               default_date=default_date.strftime('%Y-%m-%d'),
                               max_cars=max_cars,
                               title=title,
                               route_type=route_type,
                               is_training=is_training,
                               default_po=default_po)

    try:
        trip_date_str = request.form.get('trip_date')
        num_cars = int(request.form.get('num_cars', 1))
        temp_mode = request.form.get('temp_mode')
        vehicle_type = request.form.get('vehicle_type', 'Рефрижератор, 20 тн')
        po_raw = request.form.get('po', str(default_po)).strip()

        if len(po_raw) > 10 or (po_raw and not po_raw.isdigit()):
            flash('РО должно быть числом до 10 знаков', 'danger')
            return redirect(url_for('transport.form', route_type=route_type))

        try:
            po = int(po_raw) if po_raw else 0
        except ValueError:
            po = 0

        trip_date = datetime.strptime(trip_date_str, '%Y-%m-%d').date()
        today = datetime.now().date()

        if trip_date < today or trip_date > today + timedelta(days=40):
            flash('Дата поездки должна быть от сегодня до 40 дней вперед', 'danger')
            return redirect(url_for('transport.form', route_type=route_type))

        db = current_app.config.get('db')
        user = db.find_user(session['user'])
        author = f"{user['lname']} {user['fname']}"
        transport_db = current_app.config.get('transport_db')
        table_mode = settings_manager.get('transport_table_mode') or 'working'
        table_name = f"transport_{table_mode}"

        base_num = transport_db.get_max_order_number(table_name)
        order_date_str = today.strftime('%Y-%m-%d')

        q, r = divmod(num_cars, len(periods))
        counts = [q] * len(periods)
        counts[0] += r

        loading_times = []
        for i, count in enumerate(counts):
            loading_times.extend([periods[i]] * count)

        def calc_delivery_time_gp(load_time_str):
            h, m = map(int, load_time_str.split(':'))
            t = datetime.now().replace(hour=h, minute=m)
            arr = t + timedelta(hours=4)
            end = arr + timedelta(hours=3)
            return f"с {arr.strftime('%H:%M')} до {end.strftime('%H:%M')}"

        def calc_delivery_time_mat(load_time_str):
            h, m = map(int, load_time_str.split(':'))
            t = datetime.now().replace(hour=h, minute=m)
            arr = t + timedelta(hours=5)
            return f"в {arr.strftime('%H:%M')}"

        temp_dir = tempfile.mkdtemp(dir=current_app.config['UPLOADS_DIR'])
        generated_filenames = []

        for i in range(num_cars):
            l_time = loading_times[i]
            if route_type == 'gp_vol_dom':
                del_time = calc_delivery_time_gp(l_time)
            else:
                del_time = calc_delivery_time_mat(l_time)

            current_order_number = str(base_num + i + 1)
            req_data = {
                'order_number': current_order_number,
                'order_date': order_date_str,
                'sender': 'ООО «ВЕРОФАРМ»',
                'loading_place': loading_place,
                'loading_contact': loading_contact,
                'delivery_date': trip_date.strftime('%Y-%m-%d'),
                'delivery_time': del_time,
                'receiver': 'ООО «ВЕРОФАРМ»',
                'delivery_address': delivery_address,
                'unloading_contact': unloading_contact,
                'cargo_name': cargo_name,
                'quantity': 33,
                'vehicle_type': vehicle_type,
                'temperature_mode': temp_mode,
                'comments': f"Стоимость груза {cost}",
                'driver_name': '',
                'driver_data': '',
                'driver_phone': '',
                'vehicle_number': '',
                'author': author,
                'po': po,
                'loading_date': trip_date.strftime('%Y-%m-%d'),
                'loading_time': l_time,
                'supply_date': trip_date.strftime('%Y-%m-%d'),
                'supply_time': l_time,
                'cost': cost,
                'route_name': route_name
            }
            transport_db.add_request(table_name, req_data)
            _, filename = generate_transport_docx(req_data, temp_dir)
            generated_filenames.append(filename)

        db.log_action(session['user'], 'TRANSPORT_ORDER', f"Создано {num_cars} заявок {route_type}")

        if len(generated_filenames) == 1:
            return send_file(os.path.join(temp_dir, generated_filenames[0]), as_attachment=True)
        else:
            return render_template('transport_success.html', files=generated_filenames, temp_dir=temp_dir)

    except Exception as e:
        traceback.print_exc()
        flash(f'Ошибка при формировании заявок: {str(e)}', 'danger')
        return redirect(url_for('transport.form', route_type=route_type))


@transport_bp.route('/transport/download/<filename>')
def download_file(filename):
    uploads_dir = current_app.config['UPLOADS_DIR']
    for root, dirs, files in os.walk(uploads_dir):
        if filename in files:
            return send_from_directory(root, filename, as_attachment=True)
    flash('Файл не найден', 'danger')
    return redirect(url_for('main.index'))


# =========================================================================
# САМОВЫВОЗ ОТ ПОСТАВЩИКА
# =========================================================================
@transport_bp.route('/transport/pickup/menu')
@login_required
def pickup_menu():
    rights = session.get('user_rights')
    if rights not in ['Администратор', 'Менеджер ОСЛ', 'Мастер/оператор СиМ', 'Оператор СиМ', 'Мастер СиМ']:
        flash('Доступ запрещён', 'danger')
        return redirect(url_for('main.index'))
    transport_db = current_app.config.get('transport_db')
    routes = transport_db.get_pickup_routes(include_deleted=False)
    settings_manager = current_app.config.get('settings_manager')
    is_training = settings_manager.get('transport_table_mode') == 'training'
    return render_template('transport_pickup_menu.html', routes=routes, is_training=is_training)


@transport_bp.route('/transport/pickup/form/<int:route_id>', methods=['GET', 'POST'])
@login_required
def pickup_form(route_id):
    rights = session.get('user_rights')
    if rights not in ['Администратор', 'Менеджер ОСЛ', 'Мастер/оператор СиМ', 'Оператор СиМ', 'Мастер СиМ']:
        flash('Доступ запрещён', 'danger')
        return redirect(url_for('main.index'))

    transport_db = current_app.config.get('transport_db')
    route = transport_db.get_pickup_route(route_id)
    if not route:
        flash('Маршрут не найден', 'danger')
        return redirect(url_for('transport.pickup_menu'))

    settings_manager = current_app.config.get('settings_manager')
    is_training = settings_manager.get('transport_table_mode') == 'training'

    if request.method == 'GET':
        today = datetime.now()
        if today.weekday() == 4:
            default_date = today + timedelta(days=3)
        elif today.weekday() == 5:
            default_date = today + timedelta(days=2)
        elif today.weekday() == 6:
            default_date = today + timedelta(days=1)
        else:
            default_date = today + timedelta(days=1)

        return render_template('transport_pickup_form.html',
                               route=route,
                               default_date=default_date.strftime('%Y-%m-%d'),
                               is_training=is_training)

    try:
        loading_date_str = request.form.get('loading_date')
        loading_time = request.form.get('loading_time', '').strip() or '09:00'
        loading_place = request.form.get('loading_place', '').strip()
        loading_contact = request.form.get('loading_contact', '').strip()
        delivery_target = request.form.get('delivery_target', '').strip()
        delivery_time = request.form.get('delivery_time', '').strip() or 'с 12:00 до 16:00'
        cargo_name = request.form.get('cargo_name', '').strip()
        quantity = int(request.form.get('quantity', 33))
        temp_mode = request.form.get('temp_mode', '')
        vehicle_type = request.form.get('vehicle_type', 'Рефрижератор, 20 тн')
        cost = request.form.get('cost', '').strip()
        po_raw = request.form.get('po', '0').strip()

        if len(po_raw) > 10 or (po_raw and not po_raw.isdigit()):
            flash('РО должно быть числом до 10 знаков', 'danger')
            return redirect(url_for('transport.pickup_form', route_id=route_id))

        if not loading_date_str or not loading_time or not loading_place or not cargo_name or not temp_mode or not cost or not delivery_target:
            flash('Заполните все поля', 'danger')
            return redirect(url_for('transport.pickup_form', route_id=route_id))

        try:
            po = int(po_raw)
        except ValueError:
            po = 0
        if po <= 0:
            flash('РО обязательно для заполнения (берется из заявки заказчика)', 'danger')
            return redirect(url_for('transport.pickup_form', route_id=route_id))

        try:
            loading_date = datetime.strptime(loading_date_str, '%Y-%m-%d').date()
        except ValueError:
            flash('Неверный формат даты', 'danger')
            return redirect(url_for('transport.pickup_form', route_id=route_id))

        today = datetime.now().date()
        if loading_date < today or loading_date > today + timedelta(days=40):
            flash('Дата погрузки должна быть от сегодня до 40 дней вперед', 'danger')
            return redirect(url_for('transport.pickup_form', route_id=route_id))

        db = current_app.config.get('db')
        user = db.find_user(session['user'])
        author = f"{user['lname']} {user['fname']}"

        table_mode = settings_manager.get('transport_table_mode') or 'working'
        table_name = f"transport_{table_mode}"

        base_num = transport_db.get_max_order_number(table_name)
        current_order_number = str(base_num + 1)
        order_date_str = today.strftime('%Y-%m-%d')

        if delivery_target == 'Доминанта':
            delivery_address = 'Московская область, г/о Подольск, вблизи деревни Новогородово 2, территория технопарка «Сынково», склад №10'
            receiver = 'ООО «Доминанта»'
            target_short = 'Доминанта'
            unloading_contact = 'Рубцова Оксана, тел: +7 (968) 874-36-08'
        else:
            delivery_address = 'Владимирская область, Петушинский район, пос. Вольгинский, ул. Заводская, владение 120. Завод Верофарм (Abbott)'
            receiver = 'ООО «ВЕРОФАРМ»'
            target_short = 'Вольгинский'
            unloading_contact = 'Юдашкина Анастасия. Тел.: +7 (903)645 0839'

        route_name = f"РТЭ {route.get('short_name', '')} - {target_short}"

        req_data = {
            'order_number': current_order_number,
            'order_date': order_date_str,
            'sender': route.get('sender_name', ''),
            'loading_place': loading_place,
            'loading_contact': loading_contact,
            'delivery_date': loading_date.strftime('%Y-%m-%d'),
            'delivery_time': delivery_time,
            'receiver': receiver,
            'delivery_address': delivery_address,
            'unloading_contact': unloading_contact,
            'cargo_name': cargo_name,
            'quantity': quantity,
            'vehicle_type': vehicle_type,
            'temperature_mode': temp_mode,
            'comments': f"Стоимость груза {cost}" if cost else '',
            'driver_name': '',
            'driver_data': '',
            'driver_phone': '',
            'vehicle_number': '',
            'author': author,
            'po': po,
            'loading_date': loading_date.strftime('%Y-%m-%d'),
            'loading_time': loading_time,
            'supply_date': loading_date.strftime('%Y-%m-%d'),
            'supply_time': loading_time,
            'cost': cost,
            'route_name': route_name
        }

        transport_db.add_request(table_name, req_data)

        temp_dir = tempfile.mkdtemp(dir=current_app.config['UPLOADS_DIR'])
        try:
            filepath, filename = generate_transport_docx(req_data, temp_dir)
        except Exception as ge:
            traceback.print_exc()
            flash(f'Заявка создана, но не удалось сформировать DOCX: {ge}', 'warning')
            return redirect(url_for('transport.menu'))

        db.log_action(session['user'], 'TRANSPORT_PICKUP_ORDER',
                      f"Создана заявка самовывоза №{current_order_number} от {route.get('short_name', '')}")

        flash(f'Заявка самовывоза №{current_order_number} сформирована (файл {filename}). '
              f'Скачать можно в разделе «Редактирование заявок» → «Бланк заявки».', 'success')
        return redirect(url_for('transport.menu'))

    except Exception as e:
        traceback.print_exc()
        flash(f'Ошибка при формировании заявки самовывоза: {str(e)}', 'danger')
        return redirect(url_for('transport.pickup_form', route_id=route_id))