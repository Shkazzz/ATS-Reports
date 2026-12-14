"""Сопоставление почасовых цен по дате, часу и номеру узла."""
import math
import os
import re
from array import array
from datetime import datetime
from pathlib import Path
from struct import error as StructError
from tempfile import TemporaryDirectory
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

import openpyxl
import xlrd
import xlsxwriter
from openpyxl.utils.exceptions import InvalidFileException
from xlrd.compdoc import CompDocError

from ats_core import LogProblem, ensure_running

HEADERS = ("Номер узла", "Наименование узла", "Uном, кВ", "U, кВ", "Субъект РФ")
NAME = re.compile(r"(\d{8})_eur_big_nodes_prices_pub\.xlsx?", re.I)
PRICE = "равновеснаяузловаяцена"
HOUR = re.compile(r"(\d{1,2})(?::00(?::00)?)?")
MARKER = re.compile(r"час\s*[:№_-]?\s*(\d{1,2}(?::00)?|)\s*:?", re.I)
EMPTY_PRICES = {"", "-", "—", "–", "#Н/Д", "#N/A"}
WORKBOOK_ERRORS = (OSError, ValueError, BadZipFile, InvalidFileException,
                   xlrd.XLRDError, CompDocError, StructError, ParseError)


def source_date(path):
    match = NAME.fullmatch(Path(path).name)
    if match:
        try:
            return datetime.strptime(match[1], "%Y%m%d").date()
        except ValueError:
            pass
    return None


def key(value):
    return re.sub(r"\s+", "", str(value).strip().lower().replace("ё", "е")).replace("уном", "uном").replace("у,", "u,")


def hour_number(value):
    if isinstance(value, int) or (isinstance(value, float) and value.is_integer()):
        value = str(int(value))
    match = HOUR.fullmatch(str(value).strip())
    return int(match[1]) if match and int(match[1]) <= 24 else None


def hour_title(rows, sheet):
    named = hour_number(re.sub(r"^час[\s:_№-]*", "", sheet, flags=re.I))
    found = set()
    for row in reversed(rows):
        for index, item in enumerate(row):
            match = MARKER.fullmatch(str(item).strip())
            if match:
                stated = hour_number(match[1]) if match[1] else next(
                    (hour_number(cell) for cell in row[index + 1:index + 6] if cell not in ("", None)), None)
                if stated is not None:
                    found.add(stated)
        if found:
            break
    if len(found) > 1 or (found and named is not None and named not in found):
        raise ValueError(f"Не удалось однозначно определить час на листе «{sheet}».")
    return next(iter(found), named)


def books(path):
    with path.open("rb") as stream:
        binary_excel = stream.read(8).startswith(bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1"))
    if binary_excel:
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            for index, name in enumerate(book.sheet_names()):
                sheet = book.sheet_by_index(index)
                yield name, (sheet.row_values(row) for row in range(sheet.nrows))
                book.unload_sheet(index)
        finally:
            book.release_resources()
    else:
        with path.open("rb") as stream:
            try:
                book = openpyxl.load_workbook(stream, read_only=True, data_only=True)
            except KeyError as error:
                raise ValueError(f"В книге XLSX отсутствует обязательный элемент: {error}") from error
            try:
                for sheet in book:
                    yield sheet.title, sheet.iter_rows(values_only=True)
            finally:
                book.close()


def parse_day(path, stop):
    metadata, incomplete, by_hour, voltage = {}, set(), {}, {}
    headers = tuple(map(key, HEADERS))
    for sheet, rows in books(path):
        previous = []
        recognized = False
        for line, row in enumerate(rows, 1):
            if line > 120:
                break
            normalized = [key(value) for value in row]
            prices = [index for index, item in enumerate(normalized) if item.startswith(PRICE)]
            if headers[0] in normalized:
                if len(prices) != 1 or any(normalized.count(header) != 1 for header in headers):
                    raise ValueError(f"Лист «{sheet}», строка {line}. Пропущен или повторяется обязательный столбец.")
                recognized = True
                hour = hour_title(previous, sheet)
                if hour is None:
                    raise ValueError(f"Не определён час на листе «{sheet}».")
                columns = [normalized.index(header) for header in headers]
                node_column, *field_columns = columns
                voltage_column = field_columns[2]
                price = prices[0]
                values = by_hour.setdefault(hour, {})
                hour_voltage = voltage.setdefault(hour, {}) if hour in (1, 2) else None
                for row_number, cells in enumerate(rows, line + 1):
                    if row_number % 512 == 0:
                        ensure_running(stop)
                    size = len(cells)
                    raw_id = cells[node_column] if node_column < size else None
                    if isinstance(raw_id, float) and raw_id.is_integer():
                        raw_id = int(raw_id)
                    node = str(raw_id).strip()
                    if not (node.isascii() and node.isdigit()):
                        continue
                    if node not in metadata:
                        fields = [cells[i] if i < size and cells[i] is not None else "" for i in field_columns]
                        metadata[node] = fields
                        if "" in fields:
                            incomplete.add(node)
                    elif node in incomplete:
                        fields = metadata[node]
                        for index, column in enumerate(field_columns):
                            if fields[index] == "" and column < size and cells[column] is not None:
                                fields[index] = cells[column]
                        if "" not in fields:
                            incomplete.discard(node)
                    if hour_voltage is not None and voltage_column < size:
                        current_voltage = cells[voltage_column]
                        if current_voltage is not None and current_voltage != "":
                            hour_voltage.setdefault(node, current_voltage)
                    raw = cells[price] if price < size else None
                    if raw is None:
                        continue
                    try:
                        if type(raw) in (float, int):
                            value = float(raw)
                        else:
                            value_text = str(raw).strip()
                            if value_text in EMPTY_PRICES:
                                continue
                            value = float("".join(value_text.split()).replace(",", "."))
                    except (ValueError, OverflowError):
                        value = math.nan
                    if not math.isfinite(value):
                        raise ValueError(f"Некорректная цена. Лист «{sheet}», строка {row_number}, узел {node}.")
                    if node in values and values[node] != value:
                        raise ValueError(f"Две разные цены для узла {node}, час {hour}.")
                    values[node] = value
                break
            previous.append(row)
            previous = previous[-8:]
        if not recognized and hour_title([], sheet) is not None:
            raise ValueError(f"На листе «{sheet}» не найдена таблица цен.")
        ensure_running(stop)
    if not metadata:
        raise ValueError("В файле не найдено строк узловых цен.")
    if 0 in by_hour and 24 in by_hour:
        raise ValueError("В одном отчёте одновременно найдены часы 0 и 24.")
    offset = int(24 in by_hour)
    for node, value in voltage.get(1 + offset, {}).items():
        metadata[node][2] = value
    return metadata, {hour - offset: prices for hour, prices in by_hour.items()}, offset


class NoDailyData(ValueError):
    pass


def combine(paths, output, manual_date, stop, notify, extras=None, target_name=None, verify=None,
            *, skip_invalid=False, before_write=None):
    if not paths:
        raise ValueError("Выберите дневные файлы АТС.")
    by_date = {}
    for path in paths:
        day = source_date(path) or (manual_date if len(paths) == 1 else None)
        if day is None:
            raise ValueError(f"Нет даты в имени «{path.name}». Ожидается имя АТС с датой в формате ГГГГММДД.")
        if day in by_date:
            raise ValueError(f"Несколько файлов за {day:%d.%m.%Y}.")
        by_date[day] = path
    dates = sorted(by_date)
    if len(dates) * 24 + 5 > 1_048_576:
        raise ValueError("Число строк превышает лимит листа Excel.")
    fields, changed, staged = {}, set(), {}
    new = missing = missing_prices = shifted = skipped_days = 0
    with TemporaryDirectory(prefix="ats-merge-", dir=output) as scratch:
        temporary_dir = Path(scratch)
        notify("progress_units", ("Чтение дневных файлов", 0, len(dates)))
        for index, day in enumerate(dates, 1):
            ensure_running(stop)
            notify("progress", f"Читаю {day:%d.%m.%Y} · {index} из {len(dates)}")
            path = by_date[day]
            try:
                nodes, values, offset = parse_day(path, stop)
            except WORKBOOK_ERRORS as error:
                notify("error", LogProblem(f"{path.name}: {error}", path))
                if skip_invalid:
                    skipped_days += 1
                    notify("progress_units", ("Чтение дневных файлов", index, len(dates)))
                    continue
                raise ValueError(f"{path.name}: {error}") from error
            for node, info in nodes.items():
                if node not in fields:
                    fields[node] = info
                    new += bool(staged)
                    continue
                for i, value in enumerate(info):
                    if fields[node][i] == "":
                        fields[node][i] = value
                    elif i != 2 and value != "" and str(fields[node][i]).strip() != str(value).strip():
                        changed.add(node)
            missing += 24 - len(values)
            missing_prices += len(nodes) * 24 - sum(map(len, values.values()))
            shifted += offset
            binary = temporary_dir / (day.isoformat() + ".bin")
            identifiers = tuple(nodes)
            with binary.open("wb") as stream:
                for hour in range(24):
                    ensure_running(stop)
                    prices = values.get(hour, {})
                    array("d", (prices.get(node, math.nan) for node in identifiers)).tofile(stream)
            staged[day] = (identifiers, binary)
            notify("progress_units", ("Чтение дневных файлов", index, len(dates)))
        if not staged:
            raise NoDailyData("Ни один дневной файл узловых цен не прошёл проверку. См. журнал.")
        dates = sorted(staged)
        columns = sorted(fields, key=lambda node: (int(node), node))
        if len(columns) > 16_382:
            raise ValueError("Количество узлов превышает 16 382 столбца.")
        if before_write is not None:
            before_write()
            ensure_running(stop)
        temporary = temporary_dir / "result.xlsx"
        with xlsxwriter.Workbook(temporary, {"constant_memory": True, "strings_to_formulas": False,
                                             "strings_to_urls": False, "tmpdir": str(temporary_dir)}) as book:
            book.use_zip64()
            sheet = book.add_worksheet("Равновесные цены")
            heading = book.add_format({"bold": True, "bg_color": "#E8EFF9", "valign": "vcenter"})
            date_format = book.add_format({"num_format": "dd.mm.yyyy"})
            sheet.freeze_panes(5, 2)
            sheet.set_column(0, 0, 13)
            sheet.set_column(1, 1, 24)
            sheet.set_column(2, len(columns) + 1, 18)
            sheet.merge_range("A1:A5", "Дата")
            sheet.write(0, 0, "Дата", heading)
            for row, label in enumerate(HEADERS):
                sheet.write(row, 1, label, heading)
                for col, node in enumerate(columns, 2):
                    value = fields[node][row - 1] if row else (
                        int(node) if len(node) <= 15 and str(int(node)) == node else node)
                    sheet.write(row, col, value, heading)
            row = 5
            notify("progress_units", ("Запись узловых цен в XLSX", 0, len(dates)))
            for index, day in enumerate(dates, 1):
                notify("progress", f"Формирую XLSX · {day:%d.%m.%Y} · {index} из {len(dates)}")
                identifiers, binary = staged[day]
                positions = {node: index for index, node in enumerate(identifiers)}
                mapping = [positions.get(node) for node in columns]
                with binary.open("rb") as stream:
                    for hour in range(24):
                        ensure_running(stop)
                        sheet.write_datetime(row, 0, day, date_format)
                        sheet.write_number(row, 1, hour)
                        prices = array("d")
                        prices.fromfile(stream, len(identifiers))
                        for col, source in enumerate(mapping, 2):
                            if source is not None and math.isfinite(prices[source]):
                                sheet.write_number(row, col, prices[source])
                        row += 1
                notify("progress_units", ("Запись узловых цен в XLSX", index, len(dates)))
            if extras:
                extras(book)
            notify("progress_units", ("Упаковка книги XLSX", 0, 0))
        ensure_running(stop)
        if verify:
            verify(temporary, len(dates))
        ensure_running(stop)
        name = target_name or f"ATS_Цены_{dates[0].isoformat()}_{dates[-1].isoformat()}"
        target = publish_workbook(temporary, output, name)
    return {"path": target, "days": len(dates), "nodes": len(columns), "new": new,
            "changed": len(changed), "missing": missing, "missing_prices": missing_prices,
            "shifted": shifted, "skipped_days": skipped_days}


def publish_workbook(temporary, output, name):
    for index in range(1, 10000):
        target = output / (name + (f"_{index}" if index > 1 else "") + ".xlsx")
        try:
            if os.name == "nt":
                temporary.rename(target)
            else:
                os.link(temporary, target)
            return target
        except FileExistsError:
            continue
    raise FileExistsError("Не удалось подобрать имя для результата.")
