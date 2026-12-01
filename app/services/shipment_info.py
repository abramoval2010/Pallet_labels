# app/services/shipment_info.py
"""
Сборка текстового сообщения об отгрузке серий ГП.
Формат — plain text с выравниванием пробелами (для вставки в Word / Outlook).
"""

COL_SAP = 12
COL_NAME = 50
COL_BATCH = 12
COL_QTY = 12
COL_PALLETS = 10


def _to_int(value, default=0):
    if value is None:
        return default
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        try:
            return int(value)
        except (ValueError, OverflowError):
            return default
    s = str(value).strip()
    if not s:
        return default
    s = s.replace(' ', '').replace('\u00a0', '').replace(',', '.')
    try:
        return int(float(s))
    except (ValueError, TypeError):
        return default


def _fmt_qty(value):
    try:
        return f"{_to_int(value):,}".replace(',', ' ')
    except (ValueError, TypeError):
        return '0'


def _truncate(s, width):
    if len(s) > width:
        return s[:width - 1] + '…'
    return s


def _line(sap, name, batch, qty, pallets):
    """Форматирует строку таблицы. qty и pallets — уже строки для вывода."""
    sap_s = _truncate(str(sap if sap is not None else ''), COL_SAP)
    name_s = _truncate(str(name if name is not None else ''), COL_NAME)
    batch_s = _truncate(str(batch if batch is not None else ''), COL_BATCH)
    qty_s = str(qty if qty is not None else '')
    pal_s = str(pallets if pallets is not None else '')
    return (
        f"{sap_s:<{COL_SAP}} "
        f"{name_s:<{COL_NAME}} "
        f"{batch_s:<{COL_BATCH}} "
        f"{qty_s:>{COL_QTY}} "
        f"{pal_s:>{COL_PALLETS}}"
    )


def _header():
    return _line('SAP-код', 'Наименование', 'Партия', 'Количество', 'Палет')


def _rows_for(series_subset):
    out = []
    for s in series_subset:
        qty = _to_int(s.get('free_stock')) + _to_int(s.get('qc_stock')) + _to_int(s.get('blocked_stock'))
        pal_s = f"{_to_int(s.get('pallets'))} пал."
        out.append(_line(
            s.get('product_code'),
            s.get('name'),
            s.get('batch'),
            _fmt_qty(qty),
            pal_s
        ))
    return out


# Дни недели в винительном падеже для фразы «В <день>, <дата>, отгружаем...»
_WEEKDAYS_ACCUSATIVE = {
    0: 'понедельник',
    1: 'вторник',
    2: 'среду',
    3: 'четверг',
    4: 'пятницу',
    5: 'субботу',
    6: 'воскресенье',
}


def _date_with_weekday(dt):
    """Формирует '<день_недели>, <ДД.ММ.ГГГГ>' (без предлога «в»)."""
    wd = _WEEKDAYS_ACCUSATIVE.get(dt.weekday(), '')
    date_str = dt.strftime('%d.%m.%Y')
    return f'{wd}, {date_str}'


def build_shipment_info_text(series_list, shipment_date_display, shipment_date_obj=None):
    free_warm, free_cold, lim_warm, lim_cold = [], [], [], []
    for s in series_list:
        ul = (s.get('ul_status') or '').strip()
        temp = (s.get('storage_temp') or '').strip()
        if ul == 'Свободное использование':
            (free_cold if temp == '+2;+8' else free_warm).append(s)
        elif ul == 'Ограниченное использование':
            (lim_cold if temp == '+2;+8' else lim_warm).append(s)

    lines = ['Коллеги, добрый день.']
    if shipment_date_obj is not None:
        # П.5: «В четверг, 03.12.2026, отгружаем следующую продукцию:»
        lines.append(f'В {_date_with_weekday(shipment_date_obj)}, отгружаем следующую продукцию:')
    else:
        lines.append(f'{shipment_date_display}, отгружаем следующую продукцию:')

    if free_warm or free_cold:
        lines.append('')
        lines.append('В свободном использовании')
        if free_warm:
            lines.append('+15; +25')
            lines.append(_header())
            lines.extend(_rows_for(free_warm))
        if free_cold:
            lines.append('+2; +8')
            lines.append(_header())
            lines.extend(_rows_for(free_cold))

    if lim_warm or lim_cold:
        lines.append('')
        lines.append('В ограниченном доступе:')
        if lim_warm:
            lines.append('+15; +25')
            lines.append(_header())
            lines.extend(_rows_for(lim_warm))
        if lim_cold:
            lines.append('+2; +8')
            lines.append(_header())
            lines.extend(_rows_for(lim_cold))

    return '\n'.join(lines)