# app/models/gp_series_db.py
import os
import sqlite3
import math
from contextlib import contextmanager
from datetime import datetime, timedelta
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill


class GpSeriesDatabase:
    def __init__(self, db_file):
        self.db_file = db_file
        self.init_database()
        print(f"GP Series DB: {self.db_file}")

    @contextmanager
    def get_connection(self):
        # timeout=30 дает базе время пережить рестарт контейнера
        conn = sqlite3.connect(self.db_file, timeout=30)
        conn.row_factory = sqlite3.Row
        try:
            # Включаем WAL-режим для защиты от повреждений при внезапном отключении
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA synchronous=NORMAL;")
            yield conn
        finally:
            conn.close()

    def init_database(self):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            for table in ['gp_series', 'gp_series_training']:
                cursor.execute(f'''
                    CREATE TABLE IF NOT EXISTS {table} (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        manufacture_date TEXT NOT NULL,
                        product_code INTEGER NOT NULL,
                        batch INTEGER NOT NULL,
                        name TEXT NOT NULL,
                        storage_temp TEXT NOT NULL,
                        humidity TEXT NOT NULL,
                        qc_stock INTEGER DEFAULT 0,
                        free_stock INTEGER DEFAULT 0,
                        blocked_stock INTEGER DEFAULT 0,
                        restricted_stock INTEGER DEFAULT 0,
                        expiry_date TEXT NOT NULL,
                        palletization INTEGER,
                        pallets INTEGER,
                        sampling_done INTEGER DEFAULT 0,
                        sap_writeoff_done INTEGER DEFAULT 0,
                        ul_status TEXT DEFAULT 'На контроле',
                        shipped INTEGER DEFAULT 0,
                        comments TEXT,
                        shipped_by TEXT,
                        shipped_date TEXT,
                        shipped_time TEXT,
                        shipment_date TEXT,
                        sampling_datetime TEXT,
                        sampling_master TEXT,
                        sap_writeoff_datetime TEXT,
                        sap_writeoff_master TEXT
                    )
                ''')
                cursor.execute(f"PRAGMA table_info({table})")
                columns = [col[1] for col in cursor.fetchall()]
                for col, col_type in [
                    ('shipped_by', 'TEXT'), ('shipped_date', 'TEXT'), ('shipped_time', 'TEXT'),
                    ('shipment_date', 'TEXT'),
                    ('sampling_datetime', 'TEXT'), ('sampling_master', 'TEXT'),
                    ('sap_writeoff_datetime', 'TEXT'), ('sap_writeoff_master', 'TEXT'),
                    ('restricted_stock', 'INTEGER DEFAULT 0'),
                ]:
                    if col not in columns:
                        cursor.execute(f"ALTER TABLE {table} ADD COLUMN {col} {col_type}")

                cursor.execute(
                    f"UPDATE {table} SET pallets = 0 WHERE typeof(pallets) = 'text' AND pallets NOT GLOB '*[0-9]*'")
                cursor.execute(
                    f"UPDATE {table} SET palletization = 0 WHERE typeof(palletization) = 'text' AND palletization NOT GLOB '*[0-9]*'")
            conn.commit()

    def get_filtered(self, table_name, filter_type='available', sort_by='id', sort_order='desc'):
        allowed_sort_columns = {
            'product_code': 'product_code',
            'name': 'name',
            'batch': 'batch',
            'manufacture_date': 'manufacture_date',
            'expiry_date': 'expiry_date',
            'storage_temp': 'storage_temp',
            'palletization': 'palletization',
            'pallets': 'pallets',
            'ul_status': 'ul_status',
            'sampling_done': 'sampling_done',
            'sap_writeoff_done': 'sap_writeoff_done',
            'restricted_stock': 'restricted_stock',
            'shipped_by': 'shipped_by',
            'shipped_date': 'shipped_date',
            'id': 'id'
        }
        sort_column = allowed_sort_columns.get(sort_by, 'id')
        order = 'ASC' if sort_order.lower() == 'asc' else 'DESC'

        with self.get_connection() as conn:
            cursor = conn.cursor()

            if filter_type == 'qc_pending':
                cursor.execute(f"""
                    SELECT * FROM {table_name} 
                    WHERE shipped = 0 
                      AND (sampling_done = 0 OR sap_writeoff_done = 0)
                    ORDER BY {sort_column} {order}
                """)
            elif filter_type == 'ul_pending':
                cursor.execute(f"""
                    SELECT * FROM {table_name} 
                    WHERE shipped = 0 
                      AND (
                          ul_status = 'Блок'
                          OR ul_status = 'Не отгружать'
                          OR (ul_status = 'На контроле' AND sampling_done = 1 AND sap_writeoff_done = 1)
                      )
                    ORDER BY {sort_column} {order}
                """)
            elif filter_type == 'can_ship':
                cursor.execute(f"""
                    SELECT * FROM {table_name} 
                    WHERE shipped = 0 
                      AND ul_status IN ('Ограниченное использование', 'Свободное использование')
                    ORDER BY {sort_column} {order}
                """)
            elif filter_type == 'shipped':
                cursor.execute(f"SELECT * FROM {table_name} WHERE shipped = 1 ORDER BY {sort_column} {order}")
            else:
                cursor.execute(f"SELECT * FROM {table_name} WHERE shipped = 0 ORDER BY {sort_column} {order}")

            return [dict(row) for row in cursor.fetchall()]

    def get_statistics(self, table_name, filter_type='available'):
        with self.get_connection() as conn:
            cursor = conn.cursor()

            if filter_type == 'qc_pending':
                where_clause = "AND shipped = 0 AND (sampling_done = 0 OR sap_writeoff_done = 0)"
            elif filter_type == 'ul_pending':
                where_clause = ("AND shipped = 0 AND (ul_status = 'Блок' OR ul_status = 'Не отгружать' "
                                "OR (ul_status = 'На контроле' AND sampling_done = 1 AND sap_writeoff_done = 1))")
            elif filter_type == 'can_ship':
                where_clause = "AND shipped = 0 AND ul_status IN ('Ограниченное использование', 'Свободное использование')"
            elif filter_type == 'shipped':
                where_clause = "AND shipped = 1"
            else:
                where_clause = "AND shipped = 0"

            cursor.execute(f"""
                SELECT COUNT(*) as count, SUM(pallets) as total_pallets 
                FROM {table_name} 
                WHERE storage_temp = '+15;+25' {where_clause}
            """)
            warm = cursor.fetchone()

            cursor.execute(f"""
                SELECT COUNT(*) as count, SUM(pallets) as total_pallets 
                FROM {table_name} 
                WHERE storage_temp = '+2;+8' {where_clause}
            """)
            cold = cursor.fetchone()

            return {
                'warm': {'count': warm['count'] or 0, 'pallets': warm['total_pallets'] or 0},
                'cold': {'count': cold['count'] or 0, 'pallets': cold['total_pallets'] or 0}
            }

    def get_by_product_and_batch(self, table_name, product_code, batch):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT * FROM {table_name} WHERE product_code = ? AND batch = ?", (product_code, batch))
            row = cursor.fetchone()
            return dict(row) if row else None

    def update_series(self, table_name, series_id, data):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            fields = []
            values = []
            for key, val in data.items():
                fields.append(f"{key} = ?")
                values.append(val)
            values.append(series_id)
            query = f"UPDATE {table_name} SET {', '.join(fields)} WHERE id = ?"
            cursor.execute(query, values)
            conn.commit()
            return True

    def clear_series(self, table_name):
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()
                cursor.execute(f"SELECT COUNT(*) FROM {table_name}")
                count = cursor.fetchone()[0]
                if count == 0:
                    return False, "База уже пуста. Удалять нечего."
                cursor.execute(f"DELETE FROM {table_name}")
                conn.commit()
                return True, f"База полностью очищена. Удалено записей: {count}"
        except Exception as e:
            return False, f"Ошибка очистки: {str(e)}"

    def copy_working_to_training(self):
        """
        Копирует все записи из gp_series в gp_series_training (предварительно очищая учебную).
        Возвращает (success, message).
        """
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()

                # Убедимся, что схема учебной таблицы синхронизирована (миграции уже в init_database)
                cursor.execute("SELECT COUNT(*) FROM gp_series")
                src_count = cursor.fetchone()[0]

                cursor.execute("DELETE FROM gp_series_training")
                cursor.execute('''
                    INSERT INTO gp_series_training (
                        manufacture_date, product_code, batch, name, storage_temp, humidity,
                        qc_stock, free_stock, blocked_stock, restricted_stock, expiry_date,
                        palletization, pallets, sampling_done, sap_writeoff_done, ul_status,
                        shipped, comments, shipped_by, shipped_date, shipped_time, shipment_date,
                        sampling_datetime, sampling_master, sap_writeoff_datetime, sap_writeoff_master
                    )
                    SELECT 
                        manufacture_date, product_code, batch, name, storage_temp, humidity,
                        qc_stock, free_stock, blocked_stock, restricted_stock, expiry_date,
                        palletization, pallets, sampling_done, sap_writeoff_done, ul_status,
                        shipped, comments, shipped_by, shipped_date, shipped_time, shipment_date,
                        sampling_datetime, sampling_master, sap_writeoff_datetime, sap_writeoff_master
                    FROM gp_series
                ''')
                conn.commit()
                return True, f"Скопировано записей: {src_count}"
        except Exception as e:
            import traceback
            traceback.print_exc()
            return False, f"Ошибка копирования: {str(e)}"

    def ship_series(self, table_name, series_ids, user_name, current_time_str, shipment_date=None):
        if not series_ids:
            return False, "Не выбрано ни одной серии для отгрузки.", 0, 0
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()
                placeholders = ','.join('?' for _ in series_ids)
                cursor.execute(f"SELECT SUM(pallets) FROM {table_name} WHERE id IN ({placeholders})", series_ids)
                total_pallets = cursor.fetchone()[0] or 0

                date_part = current_time_str.split(' ')[0]
                time_part = current_time_str.split(' ')[1] if ' ' in current_time_str else ''

                cursor.execute(f"""
                    UPDATE {table_name} 
                    SET shipped = 1, shipped_by = ?, shipped_date = ?, shipped_time = ?, shipment_date = ?
                    WHERE id IN ({placeholders})
                """, [user_name, date_part, time_part, shipment_date] + series_ids)

                conn.commit()
                return True, f"Успешно отгружено {len(series_ids)} серий ({total_pallets} паллет).", len(
                    series_ids), total_pallets
        except Exception as e:
            return False, f"Ошибка при отгрузке: {str(e)}", 0, 0

    def export_to_excel(self, table_name, save_dir):
        rows = []
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT * FROM {table_name} ORDER BY id")
            rows = [dict(r) for r in cursor.fetchall()]

        wb = Workbook()
        ws = wb.active
        ws.title = 'GP'

        headers = [
            'id', 'manufacture_date', 'product_code', 'batch', 'name', 'storage_temp', 'humidity',
            'qc_stock', 'free_stock', 'blocked_stock', 'restricted_stock', 'expiry_date', 'palletization', 'pallets',
            'sampling_done', 'sap_writeoff_done', 'ul_status', 'shipped', 'comments',
            'shipped_by', 'shipped_date', 'shipped_time', 'shipment_date',
            'sampling_datetime', 'sampling_master', 'sap_writeoff_datetime', 'sap_writeoff_master',
        ]
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="1a237e", end_color="1a237e", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        for col, h in enumerate(headers, 1):
            c = ws.cell(row=1, column=col, value=h)
            c.font = header_font
            c.fill = header_fill
            c.alignment = header_alignment

        for r_idx, row in enumerate(rows, 2):
            for c_idx, h in enumerate(headers, 1):
                ws.cell(row=r_idx, column=c_idx, value=row.get(h))

        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 50)

        os.makedirs(save_dir, exist_ok=True)
        filename = f"gp_series_export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        filepath = os.path.join(save_dir, filename)
        wb.save(filepath)
        return filepath, len(rows)

    def import_from_excel_roundtrip(self, filepath, table_name):
        try:
            wb = load_workbook(filepath, data_only=True)
            ws = wb.active

            if ws.max_row < 2:
                return False, "Файл пуст или не содержит данных.", 0, 0

            headers = {}
            for cell in ws[1]:
                if cell.value is not None:
                    clean = str(cell.value).replace('\ufeff', '').strip().lower()
                    headers[clean] = cell.column

            def find_col(name):
                if name in headers:
                    return headers[name]
                for h, idx in headers.items():
                    if name in h:
                        return idx
                return None

            required = ['product_code', 'batch', 'name']
            missing = [r for r in required if find_col(r) is None]
            if missing:
                return False, "Неверный формат файла. Отсутствуют колонки: " + ", ".join(missing), 0, 0

            added, updated = 0, 0
            errors = []

            for r in range(2, ws.max_row + 1):
                if all(ws.cell(row=r, column=i).value is None for i in range(1, ws.max_column + 1)):
                    continue

                def cell_val(field, default=None):
                    idx = find_col(field)
                    if not idx:
                        return default
                    v = ws.cell(row=r, column=idx).value
                    if v is None:
                        return default
                    return v

                try:
                    pc_raw = cell_val('product_code')
                    bt_raw = cell_val('batch')
                    if pc_raw is None or bt_raw is None:
                        continue
                    product_code = int(float(pc_raw))
                    batch = int(float(bt_raw))
                except (ValueError, TypeError):
                    errors.append(f"Строка {r}: неверные product_code/batch")
                    continue

                name = cell_val('name', 'Не указано')

                def to_int(v, d=0):
                    if v is None: return d
                    try:
                        return int(float(v))
                    except (ValueError, TypeError):
                        return d

                data = {
                    'manufacture_date': cell_val('manufacture_date'),
                    'product_code': product_code,
                    'batch': batch,
                    'name': str(name),
                    'storage_temp': cell_val('storage_temp', '+15;+25'),
                    'humidity': cell_val('humidity', '0-65%'),
                    'qc_stock': to_int(cell_val('qc_stock')),
                    'free_stock': to_int(cell_val('free_stock')),
                    'blocked_stock': to_int(cell_val('blocked_stock')),
                    'restricted_stock': to_int(cell_val('restricted_stock')),
                    'expiry_date': cell_val('expiry_date'),
                    'palletization': to_int(cell_val('palletization')),
                    'pallets': to_int(cell_val('pallets')),
                    'sampling_done': to_int(cell_val('sampling_done')),
                    'sap_writeoff_done': to_int(cell_val('sap_writeoff_done')),
                    'ul_status': cell_val('ul_status', 'На контроле'),
                    'shipped': to_int(cell_val('shipped')),
                    'comments': cell_val('comments', ''),
                    'shipped_by': cell_val('shipped_by'),
                    'shipped_date': cell_val('shipped_date'),
                    'shipped_time': cell_val('shipped_time'),
                    'shipment_date': cell_val('shipment_date'),
                    'sampling_datetime': cell_val('sampling_datetime'),
                    'sampling_master': cell_val('sampling_master'),
                    'sap_writeoff_datetime': cell_val('sap_writeoff_datetime'),
                    'sap_writeoff_master': cell_val('sap_writeoff_master'),
                }

                existing = self.get_by_product_and_batch(table_name, product_code, batch)
                if existing:
                    self.update_series(table_name, existing['id'], data)
                    updated += 1
                else:
                    with self.get_connection() as conn:
                        cursor = conn.cursor()
                        cursor.execute(f'''
                            INSERT INTO {table_name} (
                                manufacture_date, product_code, batch, name, storage_temp, humidity,
                                qc_stock, free_stock, blocked_stock, restricted_stock, expiry_date, palletization, pallets,
                                sampling_done, sap_writeoff_done, ul_status, shipped, comments,
                                shipped_by, shipped_date, shipped_time, shipment_date,
                                sampling_datetime, sampling_master, sap_writeoff_datetime, sap_writeoff_master
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ''', (
                            data['manufacture_date'], data['product_code'], data['batch'], data['name'],
                            data['storage_temp'], data['humidity'], data['qc_stock'], data['free_stock'],
                            data['blocked_stock'], data['restricted_stock'], data['expiry_date'], data['palletization'], data['pallets'],
                            data['sampling_done'], data['sap_writeoff_done'], data['ul_status'], data['shipped'],
                            data['comments'], data['shipped_by'], data['shipped_date'], data['shipped_time'],
                            data['shipment_date'], data['sampling_datetime'], data['sampling_master'],
                            data['sap_writeoff_datetime'], data['sap_writeoff_master'],
                        ))
                        conn.commit()
                        added += 1

            msg = f"Импорт завершён: добавлено {added}, обновлено {updated}."
            if errors:
                msg += " Ошибки: " + "; ".join(errors[:10])
                if len(errors) > 10:
                    msg += " …"
            return True, msg, added, updated

        except Exception as e:
            import traceback
            traceback.print_exc()
            return False, f"Ошибка при чтении файла: {str(e)}", 0, 0

    def import_from_excel(self, filepath, table_name, materials_db):
        try:
            wb = load_workbook(filepath, data_only=True)
            ws = wb.active

            if ws.max_row < 2:
                return False, "Файл пуст или не содержит данных.", 0, 0

            headers_map = {}
            for cell in ws[1]:
                if cell.value:
                    clean_name = str(cell.value).strip().lower()
                    headers_map[clean_name] = cell.column

            required_cols = {
                'материал': 'product_code',
                'партия': 'batch',
                'свобиспольззапас': 'free_stock',
                'на контркачества': 'qc_stock',
                'блокированный запас': 'blocked_stock',
                'срок хранения или минимальный срок годно': 'expiry_date',
                'дата изготовления': 'manufacture_date',
                'краткий текст материала': 'name',
                'запас в огр': 'restricted_stock'
            }

            col_indices = {}
            found_errors = []

            for search_name, var_name in required_cols.items():
                found = False
                for header, idx in headers_map.items():
                    if search_name in header:
                        col_indices[var_name] = idx
                        found = True
                        break
                if not found and var_name != 'restricted_stock':
                    found_errors.append(f"❌ Не найдена колонка: '{search_name}'")

            if found_errors:
                return False, "Неверный формат файла:\n" + "\n".join(found_errors), 0, 0

            if 'restricted_stock' not in col_indices:
                col_indices['restricted_stock'] = 18

            row_errors = []
            max_rows_to_check = min(ws.max_row, 100)

            for row_idx in range(2, max_rows_to_check + 1):
                if all(ws.cell(row=row_idx, column=i).value is None for i in range(1, ws.max_column + 1)):
                    continue

                for var_name, readable_name in [('free_stock', 'СвобИспользЗапас'), ('qc_stock', 'На КонтрКачества'),
                                                ('blocked_stock', 'Блокированный запас')]:
                    if var_name in col_indices:
                        val = ws.cell(row=row_idx, column=col_indices[var_name]).value
                        if val is not None and str(val).strip() != "":
                            try:
                                if float(val) < 0:
                                    row_errors.append(f"❌ Строка {row_idx}: '{readable_name}' не может быть меньше 0")
                            except (ValueError, TypeError):
                                row_errors.append(
                                    f"❌ Строка {row_idx}: '{readable_name}' должно быть числом (найдено: '{val}')")

                for var_name, readable_name in [('expiry_date', 'Срок хранения'),
                                                ('manufacture_date', 'Дата изготовления')]:
                    if var_name in col_indices:
                        val = ws.cell(row=row_idx, column=col_indices[var_name]).value
                        if val is not None and str(val).strip() != "":
                            if not isinstance(val, datetime):
                                try:
                                    float(val)
                                except:
                                    row_errors.append(
                                        f"❌ Строка {row_idx}: '{readable_name}' имеет неверный формат (найдено: '{val}')")

                if len(row_errors) > 10:
                    row_errors.append("... (и другие ошибки в следующих строках)")
                    break

            if row_errors:
                return False, "Неверный формат файла:\n" + "\n".join(row_errors), 0, 0

            imported_count = 0
            updated_count = 0

            for row_idx in range(2, ws.max_row + 1):
                if all(ws.cell(row=row_idx, column=i).value is None for i in range(1, ws.max_column + 1)):
                    continue

                product_code_raw = ws.cell(row=row_idx, column=col_indices.get('product_code', 1)).value
                batch_raw = ws.cell(row=row_idx, column=col_indices.get('batch', 8)).value

                if not product_code_raw or not batch_raw:
                    continue

                try:
                    product_code = int(float(product_code_raw))
                    batch = int(float(batch_raw))
                except (ValueError, TypeError):
                    continue

                def get_val(var_name, default=0):
                    idx = col_indices.get(var_name)
                    if not idx: return default
                    val = ws.cell(row=row_idx, column=idx).value
                    if val is None or str(val).strip() == "": return default
                    try:
                        return int(float(val))
                    except:
                        return default

                free_stock = get_val('free_stock', 0)
                qc_stock = get_val('qc_stock', 0)
                blocked_stock = get_val('blocked_stock', 0)
                restricted_stock = get_val('restricted_stock', 0)

                def format_date(var_name):
                    idx = col_indices.get(var_name)
                    if not idx: return ''
                    val = ws.cell(row=row_idx, column=idx).value
                    if isinstance(val, datetime):
                        return val.strftime('%Y-%m-%d')
                    elif val:
                        try:
                            num = float(val)
                            return (datetime(1899, 12, 30) + timedelta(days=num)).strftime('%Y-%m-%d')
                        except:
                            return str(val)[:10]
                    return ''

                expiry_date = format_date('expiry_date')
                manuf_date = format_date('manufacture_date')

                name_idx = col_indices.get('name', 34)
                name = str(ws.cell(row=row_idx, column=name_idx).value or 'Не указано')

                material = materials_db.get_material_by_sap(product_code)
                if material:
                    temp = material.get('storage_temp', '+15;+25')
                    hum = material.get('humidity', '0-65%')
                    palletization = material.get('palletization', 0)
                else:
                    temp = '+15;+25'
                    hum = '0-65%'
                    palletization = 0

                # П.3: расчет палет с учетом restricted_stock (только для новых)
                total_stock = free_stock + qc_stock + blocked_stock + restricted_stock
                if palletization > 0:
                    pallets = math.ceil(total_stock / palletization)
                else:
                    pallets = 0

                auto_sampling = 1 if free_stock > 0 else 0
                auto_sap_writeoff = 1 if free_stock > 0 else 0

                # НОВАЯ ЛОГИКА СТАТУСА УЛ
                auto_ul_status = 'На контроле' # значение по умолчанию, если все остатки 0
                if blocked_stock > 0:
                    auto_ul_status = 'Блок'
                elif restricted_stock > 0:
                    auto_ul_status = 'Ограниченное использование'
                elif qc_stock > 0:
                    auto_ul_status = 'На контроле'
                elif free_stock > 0:
                    auto_ul_status = 'Свободное использование'

                existing = self.get_by_product_and_batch(table_name, product_code, batch)

                if existing:
                    # Обновляем остатки и палетизацию. Палеты не трогаем.
                    update_data = {
                        'qc_stock': qc_stock,
                        'free_stock': free_stock,
                        'blocked_stock': blocked_stock,
                        'restricted_stock': restricted_stock,
                        'palletization': palletization,
                        'ul_status': auto_ul_status, # НОВОЕ: принудительно обновляем статус
                    }
                    self.update_series(table_name, existing['id'], update_data)
                    updated_count += 1
                else:
                    with self.get_connection() as conn:
                        cursor = conn.cursor()
                        cursor.execute(f'''
                            INSERT INTO {table_name} (
                                manufacture_date, product_code, batch, name, storage_temp, humidity,
                                qc_stock, free_stock, blocked_stock, restricted_stock, expiry_date, palletization, pallets,
                                sampling_done, sap_writeoff_done, ul_status, shipped, comments
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, '')
                        ''', (manuf_date, product_code, batch, name, temp, hum, qc_stock, free_stock, blocked_stock,
                              restricted_stock, expiry_date, palletization, pallets, auto_sampling, auto_sap_writeoff, auto_ul_status))
                        conn.commit()
                        imported_count += 1

            return True, f"Успешно загружено: {imported_count} новых, обновлено: {updated_count}.", imported_count, updated_count

        except Exception as e:
            print(f"Ошибка импорта: {e}")
            import traceback
            traceback.print_exc()
            return False, f"Ошибка при чтении файла: {str(e)}", 0, 0