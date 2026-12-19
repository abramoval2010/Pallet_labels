# app/models/transport_db.py
import os
import sqlite3
import re
from contextlib import contextmanager
from datetime import datetime


class TransportDatabase:
    def __init__(self, db_file):
        self.db_file = db_file
        self.init_database()
        print(f"Transport DB: {self.db_file}")

    @contextmanager
    def get_connection(self):
        conn = sqlite3.connect(self.db_file, timeout=30)
        conn.row_factory = sqlite3.Row
        try:
            conn.execute("PRAGMA journal_mode=WAL;")
            conn.execute("PRAGMA synchronous=NORMAL;")
            yield conn
        finally:
            conn.close()

    def init_database(self):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            for table in ['transport_working', 'transport_training']:
                cursor.execute(f'''
                    CREATE TABLE IF NOT EXISTS {table} (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        order_number TEXT NOT NULL,
                        order_date TEXT NOT NULL,
                        sender TEXT,
                        loading_place TEXT,
                        loading_contact TEXT,
                        delivery_date TEXT,
                        delivery_time TEXT,
                        receiver TEXT,
                        delivery_address TEXT,
                        unloading_contact TEXT,
                        cargo_name TEXT,
                        quantity INTEGER,
                        vehicle_type TEXT,
                        temperature_mode TEXT,
                        comments TEXT,
                        driver_name TEXT,
                        driver_data TEXT,
                        driver_phone TEXT,
                        vehicle_number TEXT,
                        author TEXT,
                        po INTEGER,
                        loading_date TEXT,
                        loading_time TEXT,
                        supply_date TEXT,
                        supply_time TEXT,
                        route_name TEXT,
                        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                    )
                ''')
                cursor.execute(f"PRAGMA table_info({table})")
                columns = [col[1] for col in cursor.fetchall()]
                if 'supply_date' not in columns:
                    cursor.execute(f"ALTER TABLE {table} ADD COLUMN supply_date TEXT")
                if 'supply_time' not in columns:
                    cursor.execute(f"ALTER TABLE {table} ADD COLUMN supply_time TEXT")
                if 'route_name' not in columns:
                    cursor.execute(f"ALTER TABLE {table} ADD COLUMN route_name TEXT")
            self._init_pickup_table(cursor)
            conn.commit()

    def _init_pickup_table(self, cursor):
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS pickup_routes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sender_name TEXT NOT NULL,
                short_name TEXT NOT NULL,
                loading_place TEXT DEFAULT '',
                delivery_target TEXT NOT NULL DEFAULT 'В Доминанту',
                loading_contact TEXT,
                is_deleted INTEGER DEFAULT 0,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        cursor.execute("PRAGMA table_info(pickup_routes)")
        cols = [c[1] for c in cursor.fetchall()]
        if 'is_deleted' not in cols:
            cursor.execute("ALTER TABLE pickup_routes ADD COLUMN is_deleted INTEGER DEFAULT 0")
        for col in ['sender_name', 'short_name', 'loading_place', 'loading_contact']:
            if col in cols:
                cursor.execute(f"CREATE INDEX IF NOT EXISTS idx_pickup_{col} ON pickup_routes({col})")

    def copy_working_to_training(self):
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()

                for table in ['transport_working', 'transport_training']:
                    cursor.execute(f"PRAGMA table_info({table})")
                    cols = [c[1] for c in cursor.fetchall()]
                    if 'supply_date' not in cols:
                        cursor.execute(f"ALTER TABLE {table} ADD COLUMN supply_date TEXT")
                    if 'supply_time' not in cols:
                        cursor.execute(f"ALTER TABLE {table} ADD COLUMN supply_time TEXT")
                    if 'route_name' not in cols:
                        cursor.execute(f"ALTER TABLE {table} ADD COLUMN route_name TEXT")

                cursor.execute("SELECT COUNT(*) FROM transport_working")
                src_count = cursor.fetchone()[0]

                cursor.execute("DELETE FROM transport_training")
                cursor.execute('''
                    INSERT INTO transport_training (
                        order_number, order_date, sender, loading_place, loading_contact,
                        delivery_date, delivery_time, receiver, delivery_address,
                        unloading_contact, cargo_name, quantity, vehicle_type,
                        temperature_mode, comments, driver_name, driver_data,
                        driver_phone, vehicle_number, author, po, loading_date, loading_time,
                        supply_date, supply_time, route_name
                    )
                    SELECT 
                        order_number, order_date, sender, loading_place, loading_contact,
                        delivery_date, delivery_time, receiver, delivery_address,
                        unloading_contact, cargo_name, quantity, vehicle_type,
                        temperature_mode, comments, driver_name, driver_data,
                        driver_phone, vehicle_number, author, po, loading_date, loading_time,
                        supply_date, supply_time, route_name
                    FROM transport_working
                ''')
                conn.commit()
                return True, f"Скопировано записей: {src_count}"
        except Exception as e:
            import traceback
            traceback.print_exc()
            return False, f"Ошибка копирования: {str(e)}"

    def get_max_order_number(self, table_name):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT order_number FROM {table_name}")
            rows = cursor.fetchall()

            max_num = 0
            for row in rows:
                num_str = str(row['order_number'])
                match = re.match(r'^(\d+)', num_str)
                if match:
                    num = int(match.group(1))
                    if num > max_num:
                        max_num = num
            return max_num

    def add_request(self, table_name, data):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f'''
                INSERT INTO {table_name} (
                    order_number, order_date, sender, loading_place, loading_contact,
                    delivery_date, delivery_time, receiver, delivery_address,
                    unloading_contact, cargo_name, quantity, vehicle_type,
                    temperature_mode, comments, driver_name, driver_data,
                    driver_phone, vehicle_number, author, po, loading_date, loading_time,
                    supply_date, supply_time, route_name
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                data['order_number'], data['order_date'], data['sender'],
                data['loading_place'], data['loading_contact'], data['delivery_date'],
                data['delivery_time'], data['receiver'], data['delivery_address'],
                data['unloading_contact'], data['cargo_name'], data['quantity'],
                data['vehicle_type'], data['temperature_mode'], data['comments'],
                data['driver_name'], data['driver_data'], data['driver_phone'],
                data['vehicle_number'], data['author'], data['po'],
                data.get('loading_date', ''), data.get('loading_time', ''),
                data.get('supply_date', ''), data.get('supply_time', ''),
                data.get('route_name', '')
            ))
            conn.commit()
            return cursor.lastrowid

    def get_all_requests(self, table_name):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT * FROM {table_name}")
            rows = cursor.fetchall()
            res = [dict(row) for row in rows]

            def sort_key(item):
                num_str = str(item['order_number'])
                match = re.match(r'^(\d+)', num_str)
                num_val = int(match.group(1)) if match else 0
                return num_val

            res.sort(key=sort_key, reverse=True)
            return res

    def get_request_by_id(self, table_name, req_id):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT * FROM {table_name} WHERE id = ?", (req_id,))
            row = cursor.fetchone()
            return dict(row) if row else None

    def get_request_by_order_number(self, table_name, order_number):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"SELECT * FROM {table_name} WHERE order_number = ?", (str(order_number),))
            row = cursor.fetchone()
            return dict(row) if row else None

    def upsert_request(self, table_name, data):
        existing = self.get_request_by_order_number(table_name, data['order_number'])
        if existing:
            self.update_request(table_name, existing['id'], data)
            return 'updated'
        else:
            self.add_request(table_name, data)
            return 'added'

    def update_request(self, table_name, req_id, data):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            fields = []
            values = []
            for key in data.keys():
                if key not in ['id', 'created_at']:
                    fields.append(f"{key} = ?")
                    values.append(data[key])
            values.append(req_id)
            query = f"UPDATE {table_name} SET {', '.join(fields)} WHERE id = ?"
            cursor.execute(query, values)
            conn.commit()
            return True

    def delete_request(self, table_name, req_id):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(f"DELETE FROM {table_name} WHERE id = ?", (req_id,))
            conn.commit()
            return True

    # =========================================================================
    # МАРШРУТЫ САМОВЫВОЗА
    # =========================================================================
    def get_pickup_routes(self, include_deleted=False):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            self._init_pickup_table(cursor)
            if include_deleted:
                cursor.execute("SELECT * FROM pickup_routes ORDER BY short_name")
            else:
                cursor.execute("SELECT * FROM pickup_routes WHERE is_deleted = 0 ORDER BY short_name")
            return [dict(r) for r in cursor.fetchall()]

    def get_pickup_route(self, route_id):
        with self.get_connection() as conn:
            cursor = conn.cursor()
            self._init_pickup_table(cursor)
            cursor.execute("SELECT * FROM pickup_routes WHERE id = ? AND is_deleted = 0", (route_id,))
            row = cursor.fetchone()
            return dict(row) if row else None

    def add_pickup_route(self, data):
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()
                self._init_pickup_table(cursor)
                cursor.execute('''
                    INSERT INTO pickup_routes (sender_name, short_name, loading_place, delivery_target, loading_contact)
                    VALUES (?, ?, ?, ?, ?)
                ''', (
                    data.get('sender_name', ''),
                    data.get('short_name', ''),
                    data.get('loading_place', ''),
                    data.get('delivery_target', 'В Доминанту'),
                    data.get('loading_contact', '')
                ))
                conn.commit()
                return True, "Маршрут добавлен"
        except Exception as e:
            return False, f"Ошибка: {str(e)}"

    def update_pickup_route(self, route_id, data):
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()
                self._init_pickup_table(cursor)
                cursor.execute('''
                    UPDATE pickup_routes
                    SET sender_name = ?, short_name = ?, loading_place = ?, delivery_target = ?, loading_contact = ?
                    WHERE id = ?
                ''', (
                    data.get('sender_name', ''),
                    data.get('short_name', ''),
                    data.get('loading_place', ''),
                    data.get('delivery_target', 'В Доминанту'),
                    data.get('loading_contact', ''),
                    route_id
                ))
                conn.commit()
                return True, "Маршрут обновлён"
        except Exception as e:
            return False, f"Ошибка: {str(e)}"

    def soft_delete_pickup_route(self, route_id):
        try:
            with self.get_connection() as conn:
                cursor = conn.cursor()
                self._init_pickup_table(cursor)
                cursor.execute("UPDATE pickup_routes SET is_deleted = 1 WHERE id = ?", (route_id,))
                conn.commit()
                return True, "Маршрут помечен на удаление"
        except Exception as e:
            return False, f"Ошибка: {str(e)}"