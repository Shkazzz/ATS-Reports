"""Месячные отчёты АТС: проверка периода и формирование листов."""
import calendar
import math
import re
from collections import deque
from contextlib import closing
from datetime import date, datetime
from hashlib import sha256
from pathlib import Path
from urllib.parse import parse_qs, unquote, urljoin, urlsplit
from urllib.request import build_opener

import xlsxwriter

import ats_peak
from openpyxl.utils.cell import get_column_letter

from ats_core import (AtsRedirects, DownloadProgress, LogProblem, MONTHS, NetworkError, ReportLinks, ServiceLimited, Stopped,
                      ats_url, ensure_running, open_ats, save_report)
from ats_merge import WORKBOOK_ERRORS, books

ROOT = "https://www.atsenergo.ru/results/market/"
DOWNLOAD_PREFIX = {
    "svnc": "/dload/retail/",
    "calcfacthour": "/dload/calcfacthour_regions/",
}
PRICES = "svnc"
PEAK = "calcfacthour"
SOURCES = {PRICES: "Ср.вз. цены", PEAK: "Часы АТС"}  # Имена папок предыдущих версий.
CATALOG_NAMES = {PRICES: "Составляющие предельных уровней нерегулируемых цен", PEAK: "Часы АТС"}
PRICE_TITLE = (
    "Дифференцированная по часам расчетного периода нерегулируемая цена на электрическую "
    "энергию на оптовом рынке, определяемая по результатам конкурентного отбора ценовых "
    "заявок на сутки вперед и конкурентного отбора заявок для балансирования системы, руб/МВтч"
)
PEAK_TITLE = "Час максимального совокупного потребления электроэнергии в субъекте Российской Федерации"
NON_PRICE_HOUR = ("Час для расчёта величины мощности, оплачиваемой потребителями (покупателями) "
                  "на розничных рынках в неценовых зонах")
MONTH_FILE = {
    PRICES: re.compile(r"(?:^|_)(0[1-9]|1[0-2])(\d{4})_(?:gpsrf|gtp)(?:_[^.]+)?\.xlsx?$", re.I),
    PEAK: re.compile(r"^(\d{4})(0[1-9]|1[0-2])(?:01)?_.*_calcfacthour\.xlsx?$", re.I),
}
PEAK_CATALOG = ats_peak.SITE + "/nreport?rname=calcfacthour"


def catalog_url(kind):
    return PEAK_CATALOG if kind == PEAK else ROOT + kind


OUTPUT_LABELS = ("срвз мощность", "срвзв энергия")


class CatalogLinks(dict):
    def __init__(self, links, warning):
        super().__init__(links)
        self.warning = warning


def norm(value):
    return " ".join(str(value or "").lower().replace("ё", "е").split())


def period_in(value):
    if isinstance(value, date):
        return date(value.year, value.month, 1)
    text = norm(value)
    named = re.search(r"([а-я]+)\s+(\d{4})", text)
    if named and named[1] in [name.lower() for name in MONTHS]:
        return date(int(named[2]), [name.lower() for name in MONTHS].index(named[1]) + 1, 1)
    matches = re.findall(r"\d\d\.\d\d\.\d{4}", text)
    if matches:
        dates = [datetime.strptime(item, "%d.%m.%Y").date() for item in matches]
        if not all(item.replace(day=1) == dates[0].replace(day=1) for item in dates):
            raise ValueError("В шапке указан период более одного месяца.")
        return dates[0].replace(day=1)
    return None


def input_date(value):
    if isinstance(value, date):
        return value.date() if isinstance(value, datetime) else value
    try:
        return datetime.strptime(str(value).strip(), "%d.%m.%Y").date()
    except ValueError:
        return None


def number(value):
    if value is None or str(value).strip() in ("", "-", "—", "–"):
        return None
    result = float(re.sub(r"\s", "", str(value)).replace(",", "."))
    if not math.isfinite(result):
        raise ValueError(f"Некорректное число «{value}».")
    return result


def hour(value):
    result = number(value)
    if result is None or not result.is_integer() or not 0 <= result <= 24:
        raise ValueError(f"Некорректный час «{value}».")
    return int(result)


def title_match(value, start, balancing=False):
    text = norm(value)
    return text.startswith(start) and (not balancing or (
        "на сутки вперед" in text and "для балансирования системы" in text
    ))


def read_report(path, kind, chosen, stop):
    for sheet, iterator in books(path):
        rows = [tuple(row) for row in iterator]
        if not rows:
            continue
        metadata, codes = {"sheet": sheet}, []
        header, price_col = None, None
        gtp = False
        measures = [None, None]
        for i, row in enumerate(rows):
            if i % 100 == 0:
                ensure_running(stop)
            if len(row) < 2:
                continue
            label = norm(row[0]).rstrip(":")
            right = row[1]
            if label in ("участник", "участника оптового рынка"):
                metadata["party"] = str(right).strip()
            elif label in ("субъект рф", "в субъекте рф"):
                metadata["region"] = str(right).strip()
            elif label in ("отчетный период", "параметры за расчетный период", "за расчетный период"):
                metadata["period_label"] = str(right).strip()
                metadata["period_cell"] = f"B{i + 1}"
                try:
                    metadata["period"] = period_in(right)
                except ValueError as error:
                    raise ValueError(f"лист «{sheet}», {metadata['period_cell']} ({right!r}): {error}") from error
            if label in ("для совокупности гтп", "код(ы) гтп", "для гтп"):
                gtp = True
                metadata["single_gtp"] = label == "для гтп"
            elif label:
                gtp = False
            if gtp and right:
                codes.extend(re.split(r"[,;\s]+", str(right).strip()))
            if kind == PRICES:
                if title_match(row[0], "средневзвешенная нерегулируемая цена на мощность на оптовом рынке"):
                    measures[0] = number(right)
                if title_match(row[0], "средневзвешенная нерегулируемая цена на электрическую энергию на оптовом рынке", True):
                    measures[1] = number(right)
                expected = [j for j, cell in enumerate(row) if title_match(
                    cell, "дифференцированная по часам расчетного периода нерегулируемая цена", True)]
                if label == "дата" and norm(right) == "час":
                    if len(expected) == 1:
                        header, price_col = i + 1, expected[0]
                    else:
                        raise ValueError(f"лист «{sheet}», строка {i + 1}: найдено подходящих столбцов "
                                         f"почасовой цены по отбору на сутки вперёд и балансированию: {len(expected)}.")
            elif label == "дата" and any(norm(right).startswith(norm(title)) for title in (PEAK_TITLE, NON_PRICE_HOUR)):
                header, price_col = i + 1, 1
                metadata["hour_title"] = str(right).strip()
        if header is None:
            continue
        actual = metadata.get("period")
        if actual is None:
            evidence = (f"{metadata['period_cell']} = {metadata['period_label']!r}"
                        if "period_cell" in metadata else "поле расчётного периода не найдено")
            raise ValueError(f"лист «{sheet}»: не удалось прочитать расчётный период ({evidence}). "
                             f"Выбран {chosen:%m.%Y}.")
        if actual != chosen:
            raise ValueError(f"лист «{sheet}», {metadata['period_cell']} = {metadata['period_label']!r}: "
                             f"расчётный период не совпадает — в файле {actual:%m.%Y}, выбран {chosen:%m.%Y}.")
        ordered = list(dict.fromkeys(code for code in codes if code))
        required = [("party", "участник")]
        if kind != PRICES or not metadata.get("single_gtp"):
            required.append(("region", "субъект РФ"))
        missing = [title for field, title in required if not metadata.get(field)]
        if not ordered:
            missing.append("код ГТП")
        if missing:
            raise ValueError(f"лист «{sheet}»: отсутствуют реквизиты — {', '.join(missing)}.")
        metadata.setdefault("region", "")
        metadata["codes"] = ", ".join(ordered)
        metadata["price_cell"] = f"{get_column_letter(price_col + 1)}{header}"
        identifier = (norm(metadata["party"]), norm(metadata["region"]), tuple(sorted(set(code.upper() for code in ordered))))
        if kind == PEAK:
            indicator = NON_PRICE_HOUR if norm(metadata["hour_title"]).startswith(norm(NON_PRICE_HOUR)) else PEAK_TITLE
            identifier += (indicator,)
        values = {}
        for line, row in enumerate(rows[header:], header + 1):
            if line % 100 == 0:
                ensure_running(stop)
            if len(row) <= price_col:
                continue
            day = input_date(row[0])
            if day is None:
                continue
            if day.replace(day=1) != chosen:
                raise ValueError(f"лист «{sheet}», A{line}: дата {day:%d.%m.%Y} не входит в {chosen:%m.%Y}.")
            if kind == PRICES:
                h = hour(row[1])
                if h > 23:
                    raise ValueError(f"лист «{sheet}», B{line}: час {h} вне диапазона 0–23.")
                key = (day, h)
                value = number(row[price_col])
            else:
                key = day
                value = hour(row[price_col]) if row[price_col] not in ("", None) else None
            update_value(values, key, value)
        if not values:
            raise ValueError(f"лист «{sheet}»: таблица после строки {header} не содержит дат.")
        return identifier, metadata, values, measures
    raise ValueError(f"Не найдена таблица «{SOURCES[kind]}» ни на одном листе.")


def validate_excel(path):
    with closing(books(path)) as sheets:
        if not any(value not in (None, "") for _, rows in sheets for row in rows for value in row):
            raise ValueError("Файл Excel не содержит данных.")


def update_value(target, key, value):
    if key in target and target[key] is not None and value is not None and target[key] != value:
        raise ValueError(f"Расхождение для ключа {key}: {target[key]} и {value}.")
    if key not in target or target[key] is None:
        target[key] = value


def read_group(paths, kind, chosen, stop, notify, issues=None):
    records = {}
    conflicted = set()
    files_read = 0
    phase = f"Чтение файлов · {SOURCES[kind]}"
    for index, path in enumerate(paths, 1):
        ensure_running(stop)
        notify("progress_units", (phase, index - 1, len(paths)))
        notify("progress", f"Читаю «{SOURCES[kind]}» · {index}/{len(paths)} · {path.name}")
        try:
            key, metadata, values, measures = read_report(path, kind, chosen, stop)
            file_size = path.stat().st_size
        except WORKBOOK_ERRORS as error:
            if issues is not None:
                message = LogProblem(f"{path.name}: не включён в сводную книгу · {error}", path)
                issues.append(message)
                notify("error", message)
                continue
            notify("error", LogProblem(f"{path.name}: {error}", path))
            raise ValueError(f"{path.name}: {error}") from error
        files_read += 1
        dates = [key[0] for key in values] if kind == PRICES else values
        populated = sum(value is not None for value in values.values())
        monthly = f" · мощность {measures[0]}, энергия {measures[1]}" if kind == PRICES else ""
        notify("detail", f"{path.name} · {file_size} байт · лист «{metadata['sheet']}» · "
               f"{metadata['period_cell']} = {metadata['period_label']!r} · показатель {metadata['price_cell']} · "
               f"{metadata['party']} · ГТП {metadata['codes']} · "
               f"{min(dates):%d.%m.%Y}–{max(dates):%d.%m.%Y} · заполнено {populated} из {len(values)}{monthly}")
        if key in conflicted:
            continue
        if key not in records:
            records[key] = metadata, values, measures
        else:
            try:
                for point, value in values.items():
                    update_value(records[key][1], point, value)
                current = dict(enumerate(records[key][2]))
                for i, value in enumerate(measures):
                    update_value(current, i, value)
                records[key][2][:] = current[0], current[1]
                notify("detail", f"{path.name} · совпадающие данные участника и ГТП объединены.")
            except ValueError as error:
                if issues is None:
                    raise
                del records[key]
                conflicted.add(key)
                message = (f"{path.name}: данные «{metadata['party']}», ГТП {metadata['codes']} "
                           f"пропущены из-за расхождения между исходниками · {error}")
                issues.append(message)
                notify("error", LogProblem(message, path))
    notify("log", f"{SOURCES[kind]} · успешно прочитано {files_read} из {len(paths)} файлов · "
           f"рядов участников/ГТП в сводной книге: {len(records)} · конфликтующих рядов: {len(conflicted)}.")
    notify("progress_units", (phase, len(paths), len(paths)))
    return [records[key] for key in sorted(records)]


def source_type(path):
    name = Path(path).name.lower()
    return next((kind for kind, pattern in MONTH_FILE.items() if pattern.search(name)), None)


def month_matches(name, kind, chosen):
    match = MONTH_FILE[kind].search(name)
    if not match:
        return False
    year, month = match.groups() if kind == PEAK else tuple(reversed(match.groups()))
    return int(year) == chosen.year and int(month) == chosen.month


def parse_catalog(html, base):
    parser = ReportLinks()
    parser.feed(html)
    return [(urljoin(base, attrs["href"]), "".join(text).strip())
            for attrs, text in parser.anchors if attrs.get("href")]


def report_links(urls, kind, chosen):
    files = {}
    for url in urls:
        if not ats_url(url):
            continue
        path = urlsplit(url).path
        if not path.startswith(DOWNLOAD_PREFIX[kind]):
            continue
        name = unquote(path.rsplit("/", 1)[-1])
        if (not name.lower().endswith((".xls", ".xlsx")) or
                re.search(r'[<>:"/\\|?*\x00-\x1f]', name)):
            continue
        if not month_matches(name, kind, chosen):
            dated_folder = path[len(DOWNLOAD_PREFIX[kind]):].split("/", 1)[0]
            if kind != PRICES or source_type(name) is not None or dated_folder != chosen.strftime("%Y%m%d"):
                continue
        merge_links(files, {name: url})
    return files


def peak_links(links, chosen):
    files = {}
    for url, name in links:
        if not ats_url(url):
            continue
        parsed = urlsplit(url)
        query = parse_qs(parsed.query)
        if (parsed.path != "/nreport" or set(query) != {"fid", "region"}
                or query["region"] not in (["eur"], ["sib"])
                or len(query["fid"]) != 1 or not re.fullmatch(r"[a-fA-F0-9]{32}", query["fid"][0])
                or re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
                or len(name) > 225 or not month_matches(name, PEAK, chosen)):
            continue
        if name in files and files[name] != url:
            stem, extension = name.rsplit(".", 1)
            prefix = stem.removesuffix("_calcfacthour")
            suffix = sha256(url.encode()).hexdigest()[:12]
            name = f"{prefix}_{suffix}_calcfacthour.{extension}"
        files[name] = url
    return files


def discover_peak(chosen, opener, stop):
    def read_zone(page):
        url, html = ats_peak.get_page(opener, page, stop)
        path = urlsplit(url).path.rstrip("/")
        if path.startswith("/nauth") or ats_peak.login_form(html):
            raise ValueError("Каталог часов АТС требует авторизации. Проверьте реквизиты и права доступа.")
        if path != "/nreport":
            raise ValueError("АТС вернула другую страницу вместо каталога часов.")
        return parse_catalog(html, url)

    page = f"{PEAK_CATALOG}&rdate={chosen:%Y%m%d}"
    first_zone = read_zone(page)
    try:
        second_zone = read_zone(page + "&access=personal&region=sib")
    except (OSError, ValueError, NetworkError) as error:
        files = peak_links(first_zone, chosen)
        if not files:
            raise
        return CatalogLinks(files, f"Часы АТС · вторая ценовая зона недоступна: {error}")
    files = peak_links([*first_zone, *second_zone], chosen)
    if not files:
        raise ValueError(f"За {chosen:%m.%Y} в кабинете АТС нет опубликованных файлов часов.")
    return files


def merge_links(files, additional):
    for name, url in additional.items():
        if name in files:
            if urlsplit(files[name]).path == urlsplit(url).path:
                continue
            digest = sha256(urlsplit(url).path.encode()).hexdigest()[:12]
            name = f"{digest}_{name}"
        files[name] = url


def saved_catalogs(paths, kind, chosen):
    files, links = {}, []
    for path in paths:
        raw = path.read_bytes()
        try:
            html = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            html = raw.decode("cp1251", errors="replace")
        links.extend(parse_catalog(html, catalog_url(kind)))
    if kind == PEAK:
        files.update(peak_links(links, chosen))
    merge_links(files, report_links((url for url, _ in links), kind, chosen))
    if not files:
        raise ValueError("В сохранённых страницах нет ссылок этого вида за выбранный месяц.")
    return files


def catalog_pages(links, current, kind, chosen):
    date_keys = (chosen.strftime("%Y-%m"), chosen.strftime("%Y%m"), chosen.strftime("%m.%Y"))
    month_label = norm(f"{MONTHS[chosen.month - 1]} {chosen.year}")
    path = urlsplit(ROOT + kind).path
    for target, label in links:
        if not ats_url(target) or target == current or urlsplit(target).path.rstrip("/") != path:
            continue
        query = parse_qs(urlsplit(target).query)
        if (any(key in query for key in ("page", "pagenum", "pager")) or month_label in norm(label) or
                any(key in target or key in label for key in date_keys)):
            yield target


def discover(kind, chosen, opener, stop, start=None):
    pending = deque([start or ROOT + kind])
    seen, files = set(), {}
    while pending:
        url = pending.popleft()
        if url in seen:
            continue
        if len(seen) >= 250:
            raise ValueError("Не удалось полностью обработать каталог АТС: более 250 страниц.")
        seen.add(url)
        with open_ats(opener, url, stop) as response:
            if not ats_url(response.geturl()):
                raise ValueError("Ответ перенаправлен на другой сайт.")
            raw = response.read(8 * 1024 * 1024 + 1)
            if len(raw) > 8 * 1024 * 1024:
                raise ValueError("Размер списка АТС превышает 8 МБ.")
            encoding = response.headers.get_content_charset() or "utf-8"
            links = parse_catalog(raw.decode(encoding, errors="replace"), response.geturl())
            merge_links(files, report_links((target for target, _ in links), kind, chosen))
            pending.extend(catalog_pages(links, response.geturl(), kind, chosen))
    if not files:
        raise ValueError("В HTML страницы нет прямых ссылок за выбранный месяц.")
    return files


def find_month_links(chosen, kind, opener, stop, notify, catalogs=(), use_browser=True):
    ensure_running(stop)
    notify("progress", f"Ищу отчёты «{CATALOG_NAMES[kind]}» за {chosen:%m.%Y}")
    notify("progress_units", (f"Поиск ссылок · {SOURCES[kind]}", 0, 0))
    if catalogs:
        files = saved_catalogs(catalogs, kind, chosen)
        notify("detail", f"Сохранённых HTML-страниц: {len(catalogs)} · уникальных ссылок: {len(files)}.")
        return files
    if kind == PEAK:
        ats_peak.sign_in(opener, stop)
        files = discover_peak(chosen, opener, stop)
        if getattr(files, "warning", None):
            notify("error", LogProblem(files.warning, PEAK_CATALOG))
        return files
    static, direct_error = {}, None
    try:
        static = discover(kind, chosen, opener, stop)
        notify("detail", f"В HTML {ROOT + kind} найдено ссылок: {len(static)}.")
    except (OSError, ValueError, NetworkError) as error:
        if not use_browser:
            raise
        direct_error = str(error)
        notify("detail", f"Чтение HTML {ROOT + kind}: {type(error).__name__} · {error}")
    if not use_browser or (static and kind != PRICES):
        return static
    from ats_catalog import browser_catalog
    notify("progress", f"Открываю каталог АТС за {chosen:%m.%Y} в браузере")
    try:
        dynamic = browser_catalog(
            ROOT + kind, f"{MONTHS[chosen.month - 1]} {chosen.year}", norm, ats_url,
            lambda urls: report_links(urls, kind, chosen), stop,
            **({"all_groups": True, "merge": merge_links,
                "page_links": lambda links, current: catalog_pages(links, current, kind, chosen)}
               if kind == PRICES else {}),
        )
        files = report_links([*static.values(), *dynamic.values()], kind, chosen)
        notify("detail", f"В браузере найдено ссылок: {len(dynamic)}. Всего уникальных ссылок: {len(files)}.")
        return files
    except ValueError as error:
        if static:
            warning = f"Проверка представлений в браузере не завершилась: {error} В HTML найдено ссылок: {len(static)}."
            notify("error", LogProblem(warning, ROOT + kind))
            return CatalogLinks(static, warning)
        raise ValueError(f"{direct_error or ''} {error} Можно использовать сохранённые HTML-страницы.") from error


def download_month(chosen, kinds, root, stop, notify, opener=None, catalogs=(), use_browser=True, *,
                   on_existing=None, statuses=None, on_missing_catalog=None):
    selected, errors = {}, []
    if statuses is None:
        statuses = []
    for kind in kinds:
        transport = opener or (ats_peak.session() if kind == PEAK else build_opener(AtsRedirects()))
        page = catalog_url(kind)
        prefix = [chosen.strftime("%Y-%m"), SOURCES[kind]]
        saved_pages = ()
        try:
            try:
                files = find_month_links(chosen, kind, transport, stop, notify, catalogs, use_browser)
            except (OSError, ValueError, NetworkError) as error:
                if catalogs or on_missing_catalog is None:
                    raise
                notify("detail", f"{SOURCES[kind]} · автоматический каталог: {error}")
                saved_pages = on_missing_catalog(kind, chosen, str(error))
                ensure_running(stop)
                if not saved_pages:
                    raise
                files = find_month_links(chosen, kind, transport, stop, notify, saved_pages, use_browser=False)
            if kind == PEAK and (catalogs or saved_pages) and any(
                    urlsplit(url).path == "/nreport" for url in files.values()):
                ats_peak.sign_in(transport, stop)
        except ServiceLimited as error:
            statuses.append([*prefix, "", "", page, str(error)])
            notify("error", LogProblem(str(error), page))
            raise
        except (OSError, ValueError, NetworkError) as error:
            message = f"{SOURCES[kind]}: {error}"
            errors.append(message)
            statuses.append([*prefix, "", "", page, message])
            notify("error", LogProblem(message, page))
            continue
        selected[kind] = []
        incomplete = bool(getattr(files, "warning", None))
        if incomplete:
            errors.append(files.warning)
        suffix = " · неполный список" if incomplete else ""
        notify("source", f"{kind}|Ссылок: {len(files)}{suffix}")
        notify("log", f"{SOURCES[kind]} · найдено ссылок за {chosen:%m.%Y}: {len(files)}")
        target = root / f"{MONTHS[chosen.month - 1]} {chosen.year}" / SOURCES[kind]
        phase = f"Загрузка · {SOURCES[kind]}"
        progress = DownloadProgress(notify, phase, len(files))
        rows = [[*prefix, url, name, page, "Не обработан"] for name, url in sorted(files.items())]
        statuses.extend(rows)
        for index, row in enumerate(rows, 1):
            url, name = row[2:4]
            ensure_running(stop)
            notify("progress", f"{SOURCES[kind]} · {index} из {len(files)} · {name}")
            notify("detail", f"Запрос файла: {url} · каталог назначения: {target}")
            try:
                # The catalogue also publishes auxiliary workbooks outside the standard report formats.
                if kind == PRICES and not month_matches(name, kind, chosen):
                    validate = validate_excel
                else:
                    validate = lambda path: read_report(path, kind, chosen, stop)
                state = save_report(transport, target, (name, url, url, None), page, stop,
                                    lambda msg: notify("progress", f"{index} из {len(files)} · {name} · {msg}"),
                                    validate=validate, on_existing=on_existing, on_downloaded=progress.saved)
                selected[kind].append(target / name)
                row[5] = state
                notify("log", f"{name} · {state} · {(target / name).stat().st_size} байт")
            except ServiceLimited as error:
                row[5] = f"Не скачан · {error}"
                for rest in rows[index:]:
                    rest[5] = "Не скачан · ограничение АТС"
                notify("error", LogProblem(f"{name} · {error}", url))
                raise
            except (NetworkError, *WORKBOOK_ERRORS) as error:
                errors.append(LogProblem(f"{name}: {type(error).__name__} · {error}", url))
                row[5] = str(errors[-1])
                notify("error", errors[-1])
            progress.update(index)
    return selected, errors


def write_monthly(book, groups, chosen, stop, notify):
    header = book.add_format({"bold": True, "bg_color": "#E8EFF9", "text_wrap": True})
    day_style = book.add_format({"num_format": "dd.mm.yyyy"})
    if groups.get(PRICES):
        records = groups[PRICES]
        hourly = book.add_worksheet("Цены диффер. по часам")
        hourly.set_column(0, 1, 13)
        hourly.set_column(2, len(records) + 1, 21)
        hourly.set_row(2, 72)
        hourly.freeze_panes(3, 2)
        hourly.write_blank(0, 0, None, header)
        hourly.write_row(0, 1, ["для ГТП", *(meta["codes"] for meta, _, _ in records)], header)
        hourly.write_blank(1, 0, None, header)
        hourly.write_row(1, 1, ["участника оптового рынка", *(meta["party"] for meta, _, _ in records)], header)
        hourly.write_row(2, 0, ["дата", "час", *([PRICE_TITLE] * len(records))], header)
        keys = sorted(set().union(*(set(values) for _, values, _ in records)))
        phase = "Запись почасовых цен"
        notify("progress_units", (phase, 0, len(keys)))
        for row, (day, hour_value) in enumerate(keys, 3):
            ensure_running(stop)
            hourly.write_datetime(row, 0, day, day_style)
            hourly.write_number(row, 1, hour_value)
            for col, (_, values, _) in enumerate(records, 2):
                value = values.get((day, hour_value))
                if value is not None:
                    hourly.write_number(row, col, value)
            if (row - 2) % 12 == 0 or row - 2 == len(keys):
                notify("progress_units", (phase, row - 2, len(keys)))

        prices = book.add_worksheet("Ср.вз. цены эл.эн. и мощность")
        prices.set_column("A:B", 28)
        prices.set_column("C:AB", 16)
        prices.write_blank(0, 0, None, header)
        prices.write_blank(0, 1, None, header)
        for index, name in enumerate(MONTHS):
            col = 2 + index * 2
            prices.merge_range(0, col, 0, col + 1, name.lower(), header)
        prices.write_row(1, 0, ["участника оптового рынка", "для ГТП", *(OUTPUT_LABELS * 12)], header)
        phase = "Запись средневзвешенных цен"
        notify("progress_units", (phase, 0, len(records)))
        for row, (meta, _, values) in enumerate(records, 2):
            ensure_running(stop)
            prices.write_row(row, 0, [meta["party"], meta["codes"]])
            col = 2 + (chosen.month - 1) * 2
            for index, value in enumerate(values):
                if value is not None:
                    prices.write_number(row, col + index, value)
                key = "Y" if index == 0 else "Z"
                r = row + 1
                formula = f'=IFERROR(AVERAGEIF($C$2:$Z$2,${key}$2,C{r}:Z{r}),"")'
                prices.write_formula(row, 26 + index, formula, None, value if value is not None else "")
            if (row - 1) % 12 == 0 or row - 1 == len(records):
                notify("progress_units", (phase, row - 1, len(records)))
        prices.freeze_panes(2, 2)
    if groups.get(PEAK):
        records = groups[PEAK]
        peaks = book.add_worksheet("Часы АТС")
        peaks.set_column(0, 0, 19)
        peaks.set_column(1, len(records), 23)
        peaks.set_row(4, 106 if any(len(meta["hour_title"]) > 100 for meta, _, _ in records) else 62)
        peaks.freeze_panes(6, 1)
        labels = ("Участник:", "Субъект РФ:", "Отчетный период:", "Код(ы) ГТП:", "Дата", 1)
        columns = [(meta["party"], meta["region"], meta["period_label"], meta["codes"], meta["hour_title"], 2)
                   for meta, _, _ in records]
        for row, label in enumerate(labels):
            peaks.write_row(row, 0, [label, *(column[row] for column in columns)], header)
        days = sorted(set().union(*(set(values) for _, values, _ in records)))
        phase = "Запись часов АТС"
        notify("progress_units", (phase, 0, len(days)))
        for row, day in enumerate(days, 6):
            ensure_running(stop)
            peaks.write_datetime(row, 0, day, day_style)
            for col, (_, values, _) in enumerate(records, 1):
                value = values.get(day)
                if value is not None:
                    peaks.write_number(row, col, value)
            notify("progress_units", (phase, row - 5, len(days)))


def assemble(chosen, paths, daily, output, stop, notify, verify=None, target_name=None, *,
             verify_sources=None, expect_daily=False, confirm_missing=None):
    from ats_merge import NoDailyData, combine, publish_workbook
    from tempfile import TemporaryDirectory

    issues = []
    groups = {}
    omitted = []
    first_issue = None
    for kind, files in paths.items():
        if not files:
            omitted.append(SOURCES[kind])
        else:
            previous_issues = len(issues)
            records = read_group(files, kind, chosen, stop, notify, issues)
            if confirm_missing is not None and records and not any(
                    any(value is not None for value in values.values()) or any(
                        measure is not None for measure in measures)
                    for _, values, measures in records):
                issues.append("Во всех отчётах направления отсутствуют значения.")
                records = []
            if not records:
                reason = issues[previous_issues] if len(issues) > previous_issues else "Нет читаемых отчётов."
                first_issue = first_issue or reason
                omitted.append(SOURCES[kind])
                notify("error", f"Источник «{CATALOG_NAMES[kind]}» пропущен · {reason}")
            else:
                groups[kind] = records
    name = target_name or f"ATS_{chosen:%Y-%m}"
    days = calendar.monthrange(chosen.year, chosen.month)[1]
    expected_hours = days * 24
    missing_points = sum(expected_hours - sum(value is not None for value in prices.values())
                         + sum(value is None for value in measures)
                         for _, prices, measures in groups.get(PRICES, []))
    for meta, values, _ in groups.get(PEAK, []):
        missing_dates = sorted(day for day, value in values.items() if value is None)
        if missing_dates:
            missing_points += len(missing_dates)
            detail = ", ".join(day.strftime("%d.%m") for day in missing_dates)
            notify("log", f"Часы АТС · {meta['party']} · {meta['codes']} · в строках отчёта "
                          f"за {detail} отсутствует номер часа.")
    def verify_output(path, days):
        if verify_sources:
            verify_sources(path, days, tuple(groups))
        elif verify:
            verify(path, days)

    def confirm():
        if omitted and confirm_missing is not None:
            if not confirm_missing(tuple(omitted)):
                notify("log", "Сборка отменена. Отсутствуют данные: " + ", ".join(omitted) + ".")
                raise Stopped()
            notify("log", "Продолжение сборки без направлений: " + ", ".join(omitted) + ".")
        ensure_running(stop)

    if not daily and expect_daily:
        omitted.insert(0, "Узловые цены")
    if daily:
        extra = (lambda book: write_monthly(book, groups, chosen, stop, notify)) if groups else None
        try:
            result = combine(daily, output, None, stop, notify, extras=extra, target_name=name,
                             verify=verify_output, skip_invalid=True, before_write=confirm)
        except NoDailyData as error:
            first_issue = first_issue or str(error)
            omitted.insert(0, "Узловые цены")
        else:
            result.update(sources=len(groups) + 1, missing_points=missing_points,
                          skipped_reports=len(issues) + result["skipped_days"], omitted_sources=omitted)
            return result
    if not groups:
        raise ValueError(f"Нет проверенных отчётов за месяц. {first_issue or ''}".strip())
    confirm()
    with TemporaryDirectory(prefix="ats-month-", dir=output) as temporary_dir:
        target = Path(temporary_dir) / "result.xlsx"
        with xlsxwriter.Workbook(target, {"strings_to_formulas": False, "strings_to_urls": False}) as book:
            write_monthly(book, groups, chosen, stop, notify)
            notify("progress_units", ("Упаковка книги XLSX", 0, 0))
        ensure_running(stop)
        verify_output(target, None)
        ensure_running(stop)
        published = publish_workbook(target, output, name)
    return {"path": published, "sources": len(groups), "missing_points": missing_points,
            "skipped_reports": len(issues) + (len(daily) if daily else 0), "omitted_sources": omitted}
