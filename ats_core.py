"""Календарь, ссылки АТС и потоковое скачивание."""
import calendar
import csv
import os
import re
import tempfile
from contextlib import contextmanager
from contextvars import ContextVar
from datetime import date, datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from html.parser import HTMLParser
from pathlib import Path
from threading import Event, Lock
from time import monotonic, perf_counter
from urllib.error import HTTPError, URLError
from urllib.parse import parse_qs, urlencode, urljoin, urlsplit
from urllib.request import HTTPRedirectHandler, Request, build_opener

SITE = "https://www.atsenergo.ru"
HOSTS = {"www.atsenergo.ru", "atsenergo.ru"}
REPORT = "big_nodes_prices_pub"
MONTHS = (
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август",
    "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
)
OLE = bytes.fromhex("D0 CF 11 E0 A1 B1 1A E1")
CHUNK = 256 * 1024
GENTLE_INTERVAL = 2.0
_gentle = ContextVar("ats_gentle_requests", default=False)
_request_lock = Lock()
_last_request = float("-inf")
_blocked_until = 0.0


class Stopped(Exception):
    pass


class NetworkError(Exception):
    pass


class ServiceLimited(Exception):
    pass


@contextmanager
def paced_requests(enabled):
    token = _gentle.set(enabled)
    try:
        yield
    finally:
        _gentle.reset(token)


def wait_for_request(stop):
    global _last_request
    while True:
        ensure_running(stop)
        with _request_lock:
            now = monotonic()
            if now < _blocked_until:
                seconds = int(_blocked_until - now) + 1
                raise ServiceLimited(f"АТС ограничила запросы. Повторите попытку не раньше чем через {seconds} с.")
            wait = _last_request + GENTLE_INTERVAL - now
            if not _gentle.get() or wait <= 0:
                _last_request = now
                return
        stop.wait(wait)


def check_server_limit(status, retry_after=None):
    """Respect the server's request limit across all workers."""
    global _blocked_until
    if status != 429 and not (status == 503 and retry_after) and not (status == 403 and _gentle.get()):
        return
    delay = 120
    if retry_after:
        try:
            if retry_after.strip().isdigit():
                delay = int(retry_after)
            else:
                target = parsedate_to_datetime(retry_after)
                if target.tzinfo is None:
                    target = target.replace(tzinfo=timezone.utc)
                delay = (target - datetime.now(timezone.utc)).total_seconds()
        except (ValueError, TypeError, OverflowError):
            pass
    delay = max(1, delay)
    with _request_lock:
        _blocked_until = max(_blocked_until, monotonic() + delay)
    raise ServiceLimited(f"АТС вернула HTTP {status}. Запросы остановлены, повторите через {int(delay) + 1} с.")


class LogProblem(str):
    def __new__(cls, message, target):
        problem = super().__new__(cls, f"{message} · {target}")
        problem.target = target
        return problem


def ats_url(url):
    parsed = urlsplit(url)
    return (
        parsed.scheme == "https" and parsed.hostname in HOSTS and parsed.port in (None, 443)
        and parsed.username is None and parsed.password is None
    )


class AtsRedirects(HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        if not ats_url(newurl):
            raise NetworkError("АТС перенаправила запрос на другой сайт.")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def month_folder(day):
    return f"{MONTHS[day.month - 1]} {day.year}"


def month_range(year, month):
    return date(year, month, 1), date(year, month, calendar.monthrange(year, month)[1])


def page_url(day=None):
    parameters = {"access": "public", "rname": REPORT, "region": "eur"}
    if day is not None:
        parameters["rdate"] = day.strftime("%Y%m%d")
    return SITE + "/nreport?" + urlencode(parameters)


class ReportLinks(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.anchors = []
        self.active = None

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            self.active = dict(attrs), []
            self.anchors.append(self.active)

    def handle_endtag(self, tag):
        if tag == "a":
            self.active = None

    def handle_data(self, data):
        if self.active:
            self.active[1].append(data)


def find_report(html, page, day):
    prefix = day.strftime("%Y%m%d") + "_eur_" + REPORT
    filename = re.compile(rf"{prefix}\.(xls|xlsx)", re.I)
    parser = ReportLinks()
    parser.feed(html)
    matches = {}
    for attrs, pieces in parser.anchors:
        href = (attrs.get("href") or "").strip()
        name = next((
            label.strip() for label in ("".join(pieces), attrs.get("title"), attrs.get("download"))
            if label and filename.fullmatch(label.strip())
        ), "")
        if not name or not href:
            continue
        url = urljoin(page, href)
        parts = urlsplit(url)
        args = parse_qs(parts.query)
        fid = args.get("fid", [""])[0]
        if (
            not ats_url(url) or parts.path != "/nreport" or not re.fullmatch(r"[0-9a-f]{32}", fid, re.I)
            or args.get("region", ["eur"]) != ["eur"]
        ):
            continue
        matches[fid.upper()] = (name, url)
    if not matches:
        raise ValueError(f"На дневной странице нет ссылки на {prefix}.xls.")
    if len(matches) != 1:
        raise ValueError("АТС вернула несколько разных XLS за одну дату.")
    fid, (name, url) = next(iter(matches.items()))
    # Опубликованный размер расположен рядом с именем в списке отчётов.
    size_match = re.search(
        re.escape(name) + r"\s*</a>\s*(?:&nbsp;|&#160;|\s)*\(([\d\s]+)\s*bytes?\)", html, re.I
    )
    size = int("".join(size_match[1].split())) if size_match else None
    return name, url, fid, size


def ensure_running(stop):
    if stop.is_set():
        raise Stopped()


def open_ats(opener, url, stop, referrer=None, *, form_data=None):
    headers = {
        "User-Agent": "ATS-Prices-Downloader/2.0",
        "Accept": "*/*",
        "Accept-Encoding": "identity",
    }
    if referrer:
        headers["Referer"] = referrer
    attempts = 1 if form_data is not None else 2
    for attempt in range(attempts):
        wait_for_request(stop)
        try:
            return opener.open(Request(url, data=form_data, headers=headers), timeout=20)
        except HTTPError as error:
            status = error.code
            retry_after = error.headers.get("Retry-After") if error.headers else None
            error.close()
            check_server_limit(status, retry_after)
            if status not in (408, 500, 502, 503, 504):
                raise ValueError(f"АТС вернула HTTP {status}.") from error
            problem = f"АТС вернула HTTP {status}."
        except (URLError, OSError) as error:
            problem = f"Соединение с АТС: {getattr(error, 'reason', error)}"
        if attempt + 1 < attempts and stop.wait(1.5):
            raise Stopped()
    raise NetworkError(problem)


def workbook_header(header, name):
    return header.startswith(b"PK\x03\x04" if name.lower().endswith(".xlsx") else OLE)


class DownloadProgress:
    def __init__(self, notify, phase, total):
        self.notify = notify
        self.phase = phase
        self.total = total
        self.first_seconds = None
        self.downloaded = 0
        self.downloaded_bytes = 0
        self.update(0)

    def saved(self, seconds, size):
        self.downloaded += 1
        self.downloaded_bytes += size
        if self.first_seconds is None:
            self.first_seconds = seconds

    def update(self, done):
        self.notify("download_units", (self.phase, done, self.total, self.first_seconds,
                                       self.downloaded, self.downloaded_bytes))


def save_report(opener, destination, report, referrer, stop, notify, validate=None, *,
                on_existing=None, on_downloaded=None):
    name, url, _, listed_size = report
    path = destination / name
    original = None
    if on_existing is not None and os.path.lexists(path):
        original = path.lstat()
        choice = on_existing(path)
        if choice is None:
            stop.set()
        ensure_running(stop)
        if path.is_symlink() or not path.is_file():
            raise ValueError(f"Вместо файла отчёта обнаружен другой объект: {name}")
        if choice == "skip":
            with path.open("rb") as previous:
                if not workbook_header(previous.read(8), name):
                    raise ValueError(f"Существующий файл не похож на Excel: {name}")
            if validate:
                validate(path)
            return "Пропущен, использован файл из папки"
        if choice != "replace":
            raise ValueError("Неизвестное действие для существующего файла.")
    elif path.exists():
        with path.open("rb") as previous:
            if (listed_size and path.stat().st_size == listed_size
                    and workbook_header(previous.read(8), name)):
                if validate:
                    validate(path)
                return "Уже сохранён"
        if listed_size:
            raise ValueError(f"В папке уже есть файл другого размера или формата: {name}")
    destination.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        started = perf_counter()
        with open_ats(opener, url, stop, referrer) as response:
            content_type = response.headers.get("Content-Type", "").lower()
            if any(kind in content_type for kind in ("text/html", "application/json")):
                raise ValueError("Вместо XLS сервер вернул веб-страницу или JSON.")
            content_length = response.headers.get("Content-Length", "")
            size = listed_size or (int(content_length) if content_length.isdecimal() else None)
            if original is None and path.exists():
                if on_existing is not None:
                    raise ValueError(f"Файл появился после начала загрузки: {name}. Запустите загрузку повторно.")
                with path.open("rb") as previous:
                    if size and path.stat().st_size == size and workbook_header(previous.read(8), name):
                        if validate:
                            validate(path)
                        return "Уже сохранён"
                raise ValueError(f"Существующий файл невозможно подтвердить: {name}")
            header = response.read(8)
            if not workbook_header(header, name):
                raise ValueError("Ответ сервера не похож на файл Excel.")
            with tempfile.NamedTemporaryFile(dir=destination, prefix=".ats-", suffix=".part", delete=False) as file:
                temporary = Path(file.name)
                file.write(header)
                written = len(header)
                last_notice = 0
                while True:
                    ensure_running(stop)
                    chunk = response.read(CHUNK)
                    if not chunk:
                        break
                    written += len(chunk)
                    if size and written > size:
                        raise ValueError("Скачано больше байт, чем указала АТС.")
                    file.write(chunk)
                    if written - last_notice >= 1024 * 1024:
                        notify(f"Скачано {written / 1_000_000:.1f}" + (
                            f" из {size / 1_000_000:.1f} МБ" if size else " МБ"
                        ))
                        last_notice = written
            if size and written != size:
                raise ValueError(f"Файл скачан частично ({written} из {size} байт).")
        if validate:
            validate(temporary)
        ensure_running(stop)
        if original is not None:
            current = path.lstat()
            if (original.st_dev, original.st_ino, original.st_size, original.st_mtime_ns, original.st_ctime_ns) != (
                    current.st_dev, current.st_ino, current.st_size, current.st_mtime_ns, current.st_ctime_ns):
                raise ValueError(f"Файл изменился во время загрузки: {name}. Запустите загрузку повторно.")
            temporary.replace(path)
            status = "Перезаписан"
        else:
            # Publish without overwriting a file that appeared during download.
            if os.name == "nt":
                temporary.rename(path)
            else:
                os.link(temporary, path)
            status = "Скачан"
        if on_downloaded is not None:
            on_downloaded(perf_counter() - started, written)
        return status
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def write_csv(folder, start, end, rows):
    basename = f"ATS_links_{start.isoformat()}_{end.isoformat()}"
    index = 1
    while True:
        suffix = f"_{index}" if index > 1 else ""
        path = folder / f"{basename}{suffix}.csv"
        try:
            output = path.open("x", encoding="utf-8-sig", newline="")
            break
        except FileExistsError:
            index += 1
    with output:
        writer = csv.writer(output, delimiter=";")
        writer.writerow(["Дата отчёта", "Прямая ссылка на файл", "Имя файла", "Страница АТС", "Статус"])
        writer.writerows(rows)
    return path


def run(start, end, folder, links_only, stop=None, notify=None, opener=None, csv_folder=None, structured=False,
        *, preview=False, on_existing=None, reuse_local=None):
    if start > end:
        raise ValueError("Дата начала должна быть не позже даты окончания.")
    stop = stop or Event()
    links_only = links_only or preview
    notify = notify or (lambda stage, value: None)
    opener = opener or build_opener(AtsRedirects())
    rows, used_fids, paths, pending, unavailable = [], {}, [], [], []
    total = (end - start).days + 1
    if links_only and not preview:
        notify("progress_units", ("Поиск дневных ссылок", 0, total))
    elif not links_only:
        notify("progress_units", ("Поиск дневных ссылок", 0, 0))
    errors = saved = existing = replaced = links = completed = network_errors = 0
    interrupted = False
    limited = None
    for index in range(total):
        day = start + timedelta(days=index)
        label = day.strftime("%d.%m.%Y")
        source = page_url(day)
        url = name = ""
        if stop.is_set() or network_errors >= 3 or interrupted or limited:
            status = "Не обработан · ограничение АТС" if limited else "Не обработан"
            rows.append([label, "", "", source, status])
            if reuse_local is not None and not links_only and network_errors >= 3:
                unavailable.append((index, day, False))
            continue
        stage = "Страница АТС"
        notify("progress", f"{label} · открываю страницу АТС · {index + 1}/{total}")
        try:
            with open_ats(opener, source, stop) as response:
                data = response.read(8 * 1024 * 1024 + 1)
                if len(data) > 8 * 1024 * 1024:
                    raise ValueError("Размер страницы превышает 8 МБ.")
                page = response.geturl()
                encoding = response.headers.get_content_charset() or "utf-8"
                try:
                    html = data.decode(encoding, errors="replace")
                except LookupError:
                    html = data.decode("utf-8", errors="replace")
            ensure_running(stop)
            stage = "Поиск ссылки"
            report = find_report(html, page, day)
            file_name, file_url, fid, _ = report
            if fid in used_fids and used_fids[fid] != day:
                raise ValueError("Та же ссылка уже встречалась у файла за другую дату.")
            used_fids[fid] = day
            name, url = file_name, file_url
            links += 1
            expected_size = f"{report[3]} байт" if report[3] is not None else "размер не указан"
            notify("detail", f"{label} · страница {page} · файл {name} · {url} · {expected_size}")
            status = "Ссылка найдена" if links_only else "Ожидает скачивания"
            if not links_only:
                pending.append((len(rows), day, report, page))
            network_errors = 0
        except Stopped:
            status = "Остановлено пользователем"
            interrupted = True
            notify("log", f"{label} · {status}")
        except ServiceLimited as error:
            if preview:
                raise
            limited = str(error)
            status = limited
            errors += 1
            notify("error", LogProblem(f"{label} · {limited}", source))
        except Exception as error:
            status = f"{stage}: {error}"
            errors += 1
            network_errors = network_errors + 1 if isinstance(error, NetworkError) else 0
            if reuse_local is not None and not links_only:
                unavailable.append((index, day, True))
            else:
                notify("error", LogProblem(f"{label} · {status}", url or source))
        else:
            notify("log", f"{label} · {status}")
        completed += not interrupted
        rows.append([label, url, name, source, status])
        if links_only and not preview and not interrupted:
            notify("progress_units", ("Поиск дневных ссылок", completed, total))

    network_stopped = network_errors >= 3 and completed < total
    for index, day, failed in unavailable:
        label, _, _, source, status = rows[index]
        local = None
        if not limited and not stop.is_set():
            try:
                local = reuse_local(day)
            except Stopped:
                stop.set()
            except (OSError, ValueError) as local_error:
                rows[index][4] = status = f"{status} · локальный файл: {local_error}"
                errors += not failed
                notify("error", LogProblem(f"{label} · {status}", source))
                continue
        if local is not None:
            paths.append(local)
            existing += 1
            errors -= failed
            rows[index][2] = local.name
            rows[index][4] = "Ссылка недоступна · использован проверенный файл из папки"
            notify("log", LogProblem(f"{label} · {status}. Использован {local}", source))
        elif failed:
            notify("error", LogProblem(f"{label} · {status}", source))

    if not links_only and pending:
        download = DownloadProgress(notify, "Загрузка дневных отчётов", len(pending))
        network_errors = 0
        validate = None
        if structured:
            from ats_merge import parse_day

            def validate(path):
                parse_day(path, stop)
        for index, (row, day, report, page) in enumerate(pending, 1):
            if stop.is_set() or network_errors >= 3 or limited:
                rows[row][4] = "Не скачан · ограничение АТС" if limited else "Не скачан"
                network_stopped |= network_errors >= 3
                continue
            label, url, name, _, _ = rows[row]
            notify("progress", f"{label} · скачиваю {name} · {index}/{len(pending)}")
            destination = folder / month_folder(day)
            if structured:
                scoped = destination / "Узловые цены"
                if (scoped / name).exists() or not (destination / name).is_file():
                    destination = scoped
            try:
                status = save_report(
                    opener, destination, report, page, stop,
                    lambda message: notify("progress", f"{label} · {message} · {index}/{len(pending)}"),
                    validate=validate, on_existing=on_existing, on_downloaded=download.saved,
                )
                paths.append(destination / name)
                notify("detail", f"Файл {destination / name} · {(destination / name).stat().st_size} байт.")
                saved += status == "Скачан"
                existing += status in ("Уже сохранён", "Пропущен, использован файл из папки")
                replaced += status == "Перезаписан"
                network_errors = 0
            except Stopped:
                rows[row][4] = "Остановлено пользователем"
                notify("log", f"{label} · {rows[row][4]}")
                continue
            except ServiceLimited as error:
                limited = str(error)
                status = f"Не скачан · {limited}"
                errors += 1
                notify("error", LogProblem(f"{label} · {status}", url))
            except Exception as error:
                status = f"Скачивание или запись XLS: {error}"
                errors += 1
                network_errors = network_errors + 1 if isinstance(error, NetworkError) else 0
                notify("error", LogProblem(f"{label} · {status}", url))
            else:
                notify("log", f"{label} · {status}")
            rows[row][4] = status
            download.update(index)

    path = None if preview else write_csv(csv_folder or folder, start, end, rows)
    return {
        "total": total, "completed": completed, "errors": errors, "saved": saved,
        "existing": existing, "replaced": replaced, "links": links, "stopped": stop.is_set(),
        "network_stopped": network_stopped and len(paths) < total, "csv": path, "paths": paths,
        "rows": rows, "limited": limited,
    }
