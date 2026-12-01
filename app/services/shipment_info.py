# app/services/shipment_info.py
"""
Сборка текстового сообщения об отгрузке серий ГП.
Формат — plain text с выравниванием пробелами (для вставки в Word / Outlook).
"""

COL_SAP = 10
COL_NAME = 50
COL_BATCH = 12
COL_QTY = 12
COL_PALLETS = 8


def _to_int(value, default=0):
    """
    Безопасно приводит значение к int.
    Поддерживает: None, int, float, строки с числом ('12', '12.0', '1 234'),
    строки с мусором ('Палет') -> default.
    """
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
    # Убираем пробелы-разделители разрядов и заменяем запятую на точку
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


def _row(sap, name, batch, qty, pallets):
    sap_s = str(sap if sap is not None else '')
    name_s = str(name if name is not None else '')
    batch_s = str(batch if batch is not None else '')
    qty_s = _fmt_qty(qty)
    pal_s = str(_to_int(pallets))

    if len(sap_s) > COL_SAP:
        sap_s = sap_s[:COL_SAP]
    if len(name_s) > COL_NAME:
        name_s = name_s[:COL_NAME - 1] + '…'
    if len(batch_s) > COL_BATCH:
        batch_s = batch_s[:COL_BATCH]

    return (
        f"{sap_s:<{COL_SAP}} "
        f"{name_s:<{COL_NAME}} "
        f"{batch_s:<{COL_BATCH}} "
        f"{qty_s:>{COL_QTY}} "
        f"{pal_s:>{COL_PALLETS}}"
    )


def _header():
    return _row('SAP', 'Наименование', 'Партия', 'Количество', 'Палет')


def _rows_for(series_subset):
    out = []
    for s in series_subset:
        qty = _to_int(s.get('free_stock')) + _to_int(s.get('qc_stock')) + _to_int(s.get('blocked_stock'))
        out.append(_row(s.get('product_code'), s.get('name'), s.get('batch'), qty, s.get('pallets')))
    return out


def build_shipment_info_text(series_list, shipment_date_display):
    """
    :param series_list: список dict'ов серий (product_code, name, batch, free_stock,
                        qc_stock, blocked_stock, pallets, ul_status, storage_temp)
    :param shipment_date_display: дата отгрузки в формате ДД.ММ.ГГГГ
    :return: строка с текстом сообщения
    """
    free_warm, free_cold, lim_warm, lim_cold = [], [], [], []
    for s in series_list:
        ul = (s.get('ul_status') or '').strip()
        temp = (s.get('storage_temp') or '').strip()
        if ul == 'Свободное использование':
            (free_cold if temp == '+2;+8' else free_warm).append(s)
        elif ul == 'Ограниченное использование':
            (lim_cold if temp == '+2;+8' else lim_warm).append(s)

    lines = [
        'Коллеги, добрый день.',
        f'{shipment_date_display} отгружаем следующую продукцию:',
    ]

    # Раздел «В свободном использовании»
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

    # Раздел «В ограниченном доступе»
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