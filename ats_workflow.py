"""Настройки, структура каталогов и контроль результатов АТС."""
import csv
import json
import os
import stat
import tempfile
from dataclasses import asdict, dataclass
from datetime import datetime, timedelta
from hashlib import sha256
from pathlib import Path
from urllib.request import build_opener
from zipfile import ZipFile

from openpyxl import load_workbook

import ats_core
import ats_month
import ats_peak
from ats_merge import WORKBOOK_ERRORS, combine, parse_day, source_date

DAILY_SHEET = "Равновесные цены"
DAILY = "daily"
THEMES = {"auto": "Авто", "light": "Светлая", "dark": "Тёмная", "pink": "Розовая"}
SOURCE_NAMES = {DAILY: "Узловые цены", **ats_month.SOURCES}
SOURCE_SLUGS = {DAILY: "Узловые_цены", ats_month.PRICES: "Средневзвешенные_цены", ats_month.PEAK: "Часы_АТС"}
MONTHLY_SHEETS = {
    ats_month.PRICES: ("Цены диффер. по часам", "Ср.вз. цены эл.эн. и мощность"),
    ats_month.PEAK: ("Часы АТС",),
}


@dataclass(frozen=True)
class Settings:
    source: str
    output: str
    recycle: bool = False
    popup: bool = True
    theme: str = "auto"
    gentle: bool = True

    @classmethod
    def defaults(cls):
        base = Path.home() / "Downloads" / "Цены АТС"
        return cls(str(base / "Исходники"), str(base / "Сборки"))


def settings_path():
    app_data = os.environ.get("LOCALAPPDATA")
    base = Path(app_data) if app_data else Path.home() / ".config"
    return base / "Profit" / "ATS" / "settings.json"


def load_settings(path=None):
    path = path or settings_path()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError("ожидается объект с настройками")
        for field in ("source", "output"):
            if not isinstance(data.get(field), str):
                raise ValueError(f"нет пути «{field}»")
        for field in ("recycle", "popup", "gentle"):
            if field in data and not isinstance(data[field], bool):
                raise ValueError(f"неверное значение «{field}»")
        theme = data.get("theme", "auto")
        if not isinstance(theme, str) or theme not in THEMES:
            theme = "auto"
        return Settings(data["source"], data["output"], data.get("recycle", False), data.get("popup", True),
                        theme, data.get("gentle", True)), ""
    except FileNotFoundError:
        return Settings.defaults(), ""
    except (ValueError, OSError) as error:
        return Settings.defaults(), f"Не удалось прочитать настройки: {error}. Используются стандартные папки."


def store_settings(settings, path=None):
    path = path or settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False, mode="w", encoding="utf-8") as stream:
            temporary = Path(stream.name)
            json.dump(asdict(settings), stream, ensure_ascii=False, indent=2)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def check_roots(settings, verify_source=True):
    roots = []
    for title, config in (("Исходники", settings.source), ("Сборки", settings.output)):
        if not config.strip() or not Path(config).expanduser().is_absolute():
            raise ValueError(f"Укажите полный путь к папке «{title}».")
        roots.append(Path(config).expanduser().resolve())
    if roots[0] == roots[1]:
        raise ValueError("Для исходников и сборок укажите разные папки.")
    for title, path in zip(("исходников", "сборок"), roots):
        if title == "исходников" and not verify_source:
            continue
        try:
            path.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(dir=path, prefix=".ats-write-"):
                pass
        except OSError as error:
            raise OSError(f"Нет доступа на запись в папку {title} «{path}»: {error}") from error
    return tuple(roots)


def scope_folder(output, first, last):
    if first.replace(day=1) == last.replace(day=1):
        return output / ats_core.month_folder(first)
    return output / "Диапазоны" / f"{first:%Y-%m-%d}_{last:%Y-%m-%d}"


def open_journal(scope):
    folder = scope / "Журналы"
    folder.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    return (folder / f"ATS_{timestamp}.log").open("x", encoding="utf-8-sig", buffering=1)


def fingerprint(path):
    info = path.lstat()
    if not stat.S_ISREG(info.st_mode) or info.st_nlink != 1:
        raise ValueError("исходник не является обычным файлом с единственной ссылкой")
    return info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns


def snapshot(paths, notify):
    sources = {}
    for path in dict.fromkeys(paths):
        try:
            sources[path] = fingerprint(path)
        except (OSError, ValueError) as error:
            notify("log", f"Исходник будет оставлен: {path} · {error}")
            sources[path] = None
    return sources


def verify_workbook(path, expected, days, stop, notify):
    notify("progress", "Проверяю целостность и листы готового XLSX")
    with ZipFile(path) as archive:
        entries = [item for item in archive.infolist() if not item.is_dir()]
        size = sum(item.file_size for item in entries)
        done = 0
        notify("progress_units", ("Проверка архива XLSX", done, size))
        for item in entries:
            with archive.open(item) as stream:
                while chunk := stream.read(1024 * 1024):
                    ats_core.ensure_running(stop)
                    done += len(chunk)
            notify("progress_units", ("Проверка архива XLSX", done, size))
    notify("progress_units", ("Проверка листов XLSX", 0, 0))
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if set(book.sheetnames) != set(expected):
            raise ValueError("Набор листов готового XLSX не соответствует собранным источникам.")
        if days is not None and book[DAILY_SHEET].max_row != 5 + days * 24:
            raise ValueError("Число строк узловых цен не соответствует числу дней и часов.")
        if any(book[name].max_row is None for name in expected):
            raise ValueError("Не удалось проверить размер листа XLSX.")
        notify("log", f"Проверены {len(book.sheetnames)} листа(ов) XLSX · {path}")
    finally:
        book.close()


def source_unchanged(path, before):
    try:
        return before is not None and fingerprint(path) == before
    except (OSError, ValueError):
        return False


def finish(result, paths, expected, settings, stop, notify, mover=None, verified=False):
    path = result["path"]
    result["moved"], result["retained"] = 0, len(paths)
    if not verified:
        verify_workbook(path, expected, result.get("days"), stop, notify)
    if result.get("partial"):
        notify("log", "Сборка неполная. Исходники оставлены.")
        return result
    if result.get("coverage_unverified"):
        notify("log", "Состав месячных отчётов не сверен с каталогом АТС. Исходники оставлены.")
        return result
    if not settings.recycle:
        notify("log", "Сохранение исходников включено. Файлы оставлены.")
        return result
    if not paths:
        return result
    changed = [source for source, before in paths.items() if not source_unchanged(source, before)]
    if changed:
        result["partial"] = True
        for source in changed:
            notify("log", f"Исходник изменился или недоступен: {source}")
        notify("log", "Использованные исходники оставлены.")
        return result
    if mover is None:
        from ats_recycle import move_to_recycle_bin
        mover = move_to_recycle_bin
    notify("progress", "Перемещаю использованные исходники в Корзину")
    phase = "Перемещение исходников"
    for index, (source, before) in enumerate(paths.items()):
        notify("progress_units", (phase, index, len(paths)))
        if stop.is_set():
            notify("log", "Очистка остановлена. Остальные исходники оставлены.")
            result["cleanup_stopped"] = True
            break
        try:
            if not source_unchanged(source, before) or source.resolve() == path.resolve():
                raise ValueError("исходник изменился или не прошёл контроль")
            mover(str(source.absolute()))
        except Exception as error:
            result["cleanup_errors"] = result.get("cleanup_errors", 0) + 1
            notify("log", f"Файл оставлен: {source} · {error}")
            continue
        result["moved"] += 1
        result["retained"] -= 1
        notify("log", f"Перемещён в Корзину: {source}")
    return result


def build_month(first, files, daily, output, settings, stop, notify, partial=False, source_kind=None,
                *, coverage_unverified=False, confirm_missing=None):
    original = snapshot([*daily, *(path for values in files.values() for path in values)], notify)
    def verify(path, days, kinds):
        expected = ([DAILY_SHEET] if days is not None else []) + [
            name for kind in kinds for name in MONTHLY_SHEETS[kind]
        ]
        verify_workbook(path, expected, days, stop, notify)
    name = f"ATS_{SOURCE_SLUGS[source_kind]}_{first:%Y-%m}" if source_kind else None
    result = ats_month.assemble(first, files, daily, output, stop, notify,
                                verify_sources=verify,
                                target_name=name, expect_daily=source_kind is None,
                                confirm_missing=confirm_missing)
    result["partial"] = bool(partial or any(result.get(key) for key in
                             ("missing", "missing_points", "skipped_reports", "omitted_sources")))
    result["coverage_unverified"] = coverage_unverified
    if result.get("missing_points"):
        notify("log", f"Пропущено месячных значений или показателей: {result['missing_points']}")
    return finish(result, original, (), settings, stop, notify, verified=True)


def build_daily(paths, manual_date, output, settings, stop, notify, partial=False):
    original = snapshot(paths, notify)
    expected = [DAILY_SHEET]
    result = combine(paths, output, manual_date, stop, notify,
                     verify=lambda path, days: verify_workbook(path, expected, days, stop, notify),
                     skip_invalid=True)
    result["partial"] = bool(partial or result["missing"] or result["skipped_days"])
    result["skipped_reports"] = result["skipped_days"]
    return finish(result, original, expected, settings, stop, notify, verified=True)


def download(first, last, daily, monthly, assemble, links_only, catalogs, settings, source, output, stop, notify,
             source_kind=None, *, on_existing=None, choose_duplicate=None, on_missing_catalog=None,
             confirm_missing=None):
    result = {}
    daily_paths = []
    if links_only and not daily:
        return collect_month_links(first, monthly, output, catalogs, stop, notify)
    if daily:
        def reuse_daily(day):
            candidates = [path for path in saved_source_files(DAILY, day, day, source, stop)
                          if not path.is_symlink()]
            if not candidates:
                return None
            choice = on_existing(candidates[0])
            if choice is None:
                raise ats_core.Stopped()
            if choice != "skip":
                return None
            try:
                path, = resolve_daily_duplicates(candidates, stop, notify, choose_duplicate)
                parse_day(path, stop)
            except WORKBOOK_ERRORS as error:
                raise ValueError(str(error)) from error
            return path

        notify("source", f"{DAILY}|Ищу дневные отчёты АТС")
        csv_dir = output / "Ссылки"
        csv_dir.mkdir(parents=True, exist_ok=True)
        result = ats_core.run(first, last, source, links_only, stop, notify, csv_folder=csv_dir, structured=True,
                              on_existing=on_existing, reuse_local=reuse_daily if on_existing else None)
        daily_paths = result["paths"]
        notify("source", f"{DAILY}|Ссылок: {result['links']} из {result['total']}")
        if not links_only:
            notify("source", f"{DAILY}|Файлов: {len(daily_paths)} из {result['total']}")
        if result.get("limited"):
            if not links_only:
                result["ready_count"] = len(daily_paths)
            result["folder"] = source / ats_core.month_folder(first) if daily_paths else csv_dir
        if links_only or stop.is_set() or result.get("limited"):
            return result

    files, errors, statuses = {}, [], []
    coverage_unverified = bool(catalogs)

    def pick_catalog(kind, month, error):
        nonlocal coverage_unverified
        chosen = on_missing_catalog(kind, month, error)
        coverage_unverified |= bool(chosen)
        return chosen

    for index, kind in enumerate(monthly, 1):
        notify("source", f"{kind}|Получаю месячный отчёт")
        try:
            result_files, result_errors = ats_month.download_month(
                first.replace(day=1), [kind], source, stop, notify, catalogs=catalogs,
                on_existing=on_existing, statuses=statuses,
                on_missing_catalog=pick_catalog if on_missing_catalog else None,
            )
        except ats_core.ServiceLimited as error:
            for remaining in monthly[index:]:
                statuses.append([first.strftime("%Y-%m"), SOURCE_NAMES[remaining], "", "",
                                 ats_month.catalog_url(remaining), "Не обработан · ограничение АТС"])
            csv_path = write_month_status(output, f"ATS_Загрузка_{first:%Y-%m}", statuses)
            if result.get("csv"):
                notify("log", f"CSV дневных отчётов: {result['csv']}")
            ready = sum(row[5] in ("Скачан", "Перезаписан", "Уже сохранён",
                                     "Пропущен, использован файл из папки") for row in statuses)
            return {"csv": csv_path, "limited": str(error), "errors": 1, "partial": True,
                    "ready_count": ready + len(daily_paths), "folder": source / ats_core.month_folder(first)
                    if ready or daily_paths else csv_path.parent}
        paths = result_files.get(kind, [])
        if assemble and source_kind is None and not paths and on_existing is not None:
            saved = [path for path in saved_source_files(kind, first, last, source, stop)
                     if not path.is_symlink()]
            if saved:
                choice = on_existing(saved[0])
                if choice is None:
                    raise ats_core.Stopped()
                if choice == "skip":
                    paths = saved
                    coverage_unverified = True
                    notify("log", f"{SOURCE_NAMES[kind]} · проверю сохранённые файлы: {len(saved)}.")
        files[kind] = paths
        errors.extend(result_errors)
        count_for_source = len(paths)
        suffix = f" · ошибок: {len(result_errors)}" if result_errors else ""
        notify("source", f"{kind}|Файлов: {count_for_source}{suffix}")
    ats_core.ensure_running(stop)
    count = sum(map(len, files.values()))
    download_errors = len(errors) + result.get("errors", 0)
    partial = bool(download_errors or daily and len(daily_paths) < (last - first).days + 1 or
                   any(not files.get(kind) for kind in monthly))
    if assemble and (daily_paths or count):
        if daily and not monthly:
            assembled = build_daily(daily_paths, None, output, settings, stop, notify, partial=partial)
        else:
            assembled = build_month(first.replace(day=1), files, daily_paths, output, settings, stop, notify,
                                    partial=partial, source_kind=source_kind, coverage_unverified=coverage_unverified,
                                    confirm_missing=confirm_missing)
        assembled["errors"] = download_errors
        return assembled
    if daily_paths or count:
        folder = source / ats_core.month_folder(first)
        if first.replace(day=1) != last.replace(day=1):
            folder = source
        elif daily and not monthly:
            parents = {path.parent for path in daily_paths}
            if len(parents) == 1:
                folder = parents.pop()
        elif not daily and len(monthly) == 1:
            folder = folder / SOURCE_NAMES[monthly[0]]
        result["folder"] = folder
    if monthly or assemble:
        totals = []
        if daily:
            totals.append(f"Дневных файлов готово: {len(daily_paths)}.")
        if monthly:
            totals.append(f"Месячных файлов готово: {count}.")
        result["errors"] = download_errors
        if download_errors:
            totals.append(f"Ошибок: {download_errors}.")
        result["message"] = " ".join(totals)
        result["partial"] = partial
        if assemble:
            result["message"] += " Нет проверенных файлов для сборки."
    return result


def collect_month_links(first, kinds, output, catalogs, stop, notify, opener=None):
    if len(kinds) != 1:
        raise ValueError("Для сбора ссылок выберите один месячный источник.")
    kind = kinds[0]
    first = first.replace(day=1)
    opener = opener or (ats_peak.session() if kind == ats_month.PEAK else build_opener(ats_core.AtsRedirects()))
    notify("source", f"{kind}|Ищу ссылки АТС")
    files = {}
    failure = None
    try:
        files = ats_month.find_month_links(first, kind, opener, stop, notify, catalogs)
    except (OSError, ValueError, ats_core.NetworkError, ats_core.ServiceLimited) as error:
        failure = str(error)
        notify("error", ats_core.LogProblem(f"{SOURCE_NAMES[kind]}: {failure}", ats_month.catalog_url(kind)))
    ats_core.ensure_running(stop)
    rows = []
    if failure:
        rows.append([first.strftime("%Y-%m"), SOURCE_NAMES[kind], "", "", ats_month.catalog_url(kind), failure])
    rows.extend([first.strftime("%Y-%m"), SOURCE_NAMES[kind], url, name, ats_month.catalog_url(kind), "Ссылка найдена"]
                for name, url in sorted(files.items()))
    name = f"ATS_links_{SOURCE_SLUGS[kind]}_{first:%Y-%m}"
    target = write_month_status(output, name, rows)
    notify("source", f"{kind}|Ссылок: {len(files)}" if not failure else f"{kind}|Список недоступен")
    warning = getattr(files, "warning", None)
    message = f"Ссылок: {len(files)}. CSV: {target.name}"
    if failure:
        message += f" {failure}"
    if warning:
        message += " Полнота каталога не подтверждена."
    return {"csv": target, "message": message, "partial": bool(failure or warning)}


def write_month_status(output, name, rows):
    folder = output / "Ссылки"
    folder.mkdir(parents=True, exist_ok=True)
    for attempt in range(1, 10000):
        suffix = "" if attempt == 1 else f"_{attempt}"
        target = folder / f"{name}{suffix}.csv"
        try:
            stream = target.open("x", encoding="utf-8-sig", newline="")
        except FileExistsError:
            continue
        with stream:
            writer = csv.writer(stream, delimiter=";")
            writer.writerow(["Месяц отчёта", "Источник", "Прямая ссылка", "Имя файла", "Страница АТС", "Статус"])
            writer.writerows(rows)
        return target
    raise OSError("Не удалось подобрать свободное имя для CSV.")


def preview_links(kind, first, last, stop):
    if kind == DAILY:
        result = ats_core.run(first, last, None, True, stop, preview=True)
        ats_core.ensure_running(stop)
        if result["network_stopped"] and not result["links"]:
            return "АТС недоступна"
        return f"Ссылок: {result['links']} из {result['total']}"
    opener = ats_peak.session() if kind == ats_month.PEAK else build_opener(ats_core.AtsRedirects())
    files = ats_month.find_month_links(first.replace(day=1), kind, opener, stop, lambda *_: None)
    ats_core.ensure_running(stop)
    suffix = " · неполный список" if getattr(files, "warning", None) else ""
    return f"Ссылок: {len(files)}{suffix}"


def reconcile(first, last, kinds, source, output, stop, notify):
    """Сверить опубликованные ссылки с читаемыми локальными исходниками."""
    rows, summaries = [], []
    partial = False
    opener = build_opener(ats_core.AtsRedirects())
    for kind in kinds:
        title = SOURCE_NAMES[kind]
        notify("progress", f"Получаю список АТС · {title}")
        entries = []
        uncertain = False
        if kind == DAILY:
            catalog = ats_core.run(first, last, None, True, stop, opener=opener, preview=True)
            ats_core.ensure_running(stop)
            for index, (_, url, name, page, status) in enumerate(catalog["rows"]):
                day = first + timedelta(days=index)
                if url:
                    entries.append((day, name, url))
                else:
                    uncertain = True
                    rows.append([title, day.isoformat(), "", page, "", status])
        else:
            try:
                transport = ats_peak.session() if kind == ats_month.PEAK else opener
                catalog = ats_month.find_month_links(first.replace(day=1), kind, transport, stop, notify)
            except (OSError, ValueError, ats_core.NetworkError) as error:
                uncertain = True
                rows.append([title, first.strftime("%Y-%m"), "", ats_month.catalog_url(kind), "", str(error)])
            else:
                uncertain = bool(getattr(catalog, "warning", None))
                entries = [(first, name, url) for name, url in catalog.items()]
        ready = 0
        phase = f"Сверка · {title}"
        notify("progress_units", (phase, 0, len(entries)))
        for index, (day, name, url) in enumerate(entries, 1):
            ats_core.ensure_running(stop)
            notify("progress", f"Сверяю {title} · {index} из {len(entries)} · {name}")
            month = source / ats_core.month_folder(day)
            path = month / title / name
            if kind == DAILY and not path.is_file():
                legacy = month / name
                if legacy.is_file():
                    path = legacy
            try:
                with path.open("rb") as stream:
                    if not ats_core.workbook_header(stream.read(8), name):
                        raise ValueError("Неверный формат Excel.")
                if kind == DAILY:
                    parse_day(path, stop)
                else:
                    ats_month.read_report(path, kind, first.replace(day=1), stop)
            except FileNotFoundError:
                status = "Нет на диске"
            except WORKBOOK_ERRORS as error:
                status = f"Файл не прошёл проверку · {error}"
            else:
                status = "Готово"
                ready += 1
            if status != "Готово":
                notify("log", ats_core.LogProblem(f"{title} · {name} · {status}", url))
            rows.append([title, day.isoformat() if kind == DAILY else day.strftime("%Y-%m"),
                         name, url, str(path), status])
            notify("progress_units", (phase, index, len(entries)))
        partial |= uncertain or ready < len(entries)
        message = f"{title} · готово {ready} из {len(entries)} опубликованных"
        summaries.append(message + (". Список АТС получен не полностью." if uncertain else "."))
    target = output / "Ссылки"
    target.mkdir(parents=True, exist_ok=True)
    ats_core.ensure_running(stop)
    path = target / f"ATS_Сверка_{datetime.now():%Y%m%d_%H%M%S_%f}.csv"
    with path.open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.writer(stream, delimiter=";")
        writer.writerow(("Источник", "Период", "Файл", "Ссылка АТС", "Локальный путь", "Статус"))
        writer.writerows(rows)
    return {"csv": path, "message": "\n".join(summaries), "partial": partial}


def saved_source_files(kind, first, last, source, stop, *, selected_folder=False):
    paths = set()
    if selected_folder and source.name in SOURCE_NAMES.values() and source.name != SOURCE_NAMES[kind]:
        raise ValueError(f"Выбрана папка «{source.name}». Для этого отчёта нужна папка «{SOURCE_NAMES[kind]}».")

    def month_folder(month):
        name = ats_core.month_folder(month)
        return source if selected_folder and source.name == name else source / name

    if kind == DAILY:
        total = (last - first).days + 1
        months = dict.fromkeys((first + timedelta(days=n)).replace(day=1) for n in range(total))
        bases = (month_folder(month) for month in months)
        folders = (source,) if selected_folder and source.name == SOURCE_NAMES[kind] else (
            folder for base in bases for folder in (base / SOURCE_NAMES[DAILY], base)
        )
        for folder in folders:
            for path in folder.glob("*"):
                ats_core.ensure_running(stop)
                item_date = source_date(path)
                if item_date and first <= item_date <= last and path.is_file():
                    paths.add(path)
    else:
        folder = month_folder(first) / SOURCE_NAMES[kind]
        if selected_folder and source.name == SOURCE_NAMES[kind]:
            folder = source
        for path in folder.glob("*"):
            ats_core.ensure_running(stop)
            if (path.is_file() and (ats_month.month_matches(path.name, kind, first) or
                    (kind == ats_month.PRICES and path.suffix.lower() in (".xls", ".xlsx")
                     and ats_month.source_type(path) is None))):
                paths.add(path)
    return sorted(paths)


def count_saved_files(kind, first, last, source, stop):
    ready = set()
    for path in saved_source_files(kind, first, last, source, stop):
        ats_core.ensure_running(stop)
        try:
            with path.open("rb") as stream:
                if ats_core.workbook_header(stream.read(8), path.name):
                    ready.add(source_date(path) if kind == DAILY else path)
        except FileNotFoundError:
            continue
    return len(ready)


def resolve_daily_duplicates(paths, stop, notify, choose_duplicate=None):
    grouped = {}
    for path in paths:
        grouped.setdefault(source_date(path), []).append(path)
    selected = []
    for day, candidates in grouped.items():
        ats_core.ensure_running(stop)
        if len(candidates) == 1:
            selected.append(candidates[0])
            continue
        versions = {}
        for path in candidates:
            digest = sha256()
            with path.open("rb") as stream:
                while chunk := stream.read(1024 * 1024):
                    ats_core.ensure_running(stop)
                    digest.update(chunk)
            versions.setdefault(digest.digest(), path)
        distinct = tuple(versions.values())
        if len(distinct) == 1:
            selected.append(distinct[0])
            notify("log", f"{day:%d.%m.%Y} · одинаковых копий: {len(candidates)}. Использован файл {distinct[0]}")
        elif choose_duplicate is None:
            raise ValueError(f"Разные файлы за {day:%d.%m.%Y}: " + "; ".join(map(str, distinct)))
        else:
            choice = choose_duplicate(day, distinct)
            if choice not in distinct:
                raise ats_core.Stopped()
            selected.append(choice)
            notify("log", f"{day:%d.%m.%Y} · выбран файл {choice}")
    return selected


def build_saved_source(kind, first, last, source, output, settings, stop, notify, *,
                       selected_folder=False, choose_duplicate=None):
    notify("progress", f"Проверяю сохранённые файлы · {SOURCE_NAMES[kind]}")
    paths = saved_source_files(kind, first, last, source, stop, selected_folder=selected_folder)
    notify("source", f"{kind}|Локальных файлов: {len(paths)}")
    if not paths:
        raise ValueError(f"В папке «{source}» нет исходных отчётов «{SOURCE_NAMES[kind]}» за выбранный период.")
    if kind == DAILY:
        paths = resolve_daily_duplicates(paths, stop, notify, choose_duplicate)
        total = (last - first).days + 1
        if len(paths) < total:
            notify("log", f"Есть файлы за {len(paths)} из {total} ожидаемых дат.")
        return build_daily(paths, None, output, settings, stop, notify, partial=len(paths) < total)
    return build_month(first.replace(day=1), {kind: paths}, [], output, settings, stop, notify,
                       source_kind=kind, coverage_unverified=True)


def build_saved_month(first, last, source, output, settings, stop, notify, *,
                      selected_folder=False, choose_duplicate=None, confirm_missing=None):
    files = {}
    for kind, title in SOURCE_NAMES.items():
        notify("progress", f"Проверяю сохранённые файлы · {title}")
        files[kind] = saved_source_files(kind, first, last, source, stop, selected_folder=selected_folder)
        notify("source", f"{kind}|Локальных файлов: {len(files[kind])}")
        if not files[kind]:
            notify("log", f"{title}: сохранённых отчётов за выбранный месяц нет.")
    daily = resolve_daily_duplicates(files.pop(DAILY), stop, notify, choose_duplicate)
    if not daily and not any(files.values()):
        raise ValueError(f"В папке «{source}» нет исходных отчётов за {ats_core.month_folder(first)}.")
    total = (last - first).days + 1
    if len(daily) < total:
        notify("log", f"Узловые цены: файлов за {len(daily)} из {total} ожидаемых дат.")
    partial = len(daily) < total or not all(files.values())
    return build_month(first.replace(day=1), files, daily, output, settings, stop, notify,
                       partial=partial, coverage_unverified=any(files.values()),
                       confirm_missing=confirm_missing)
