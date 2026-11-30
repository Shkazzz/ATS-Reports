"""Получение списка месячных отчётов через установленные Chrome или Edge."""
import os
from collections import deque
from pathlib import Path
from time import monotonic
from urllib.parse import urljoin

from ats_core import ReportLinks, ServiceLimited, check_server_limit, ensure_running, wait_for_request

BROWSERS = ("chrome", "msedge")


def configure_browser_driver():
    import playwright

    node_name = "node.exe" if os.name == "nt" else "node"
    driver = Path(playwright.__file__).resolve().parent / "driver" / node_name
    if driver.is_file() or os.environ.get("PLAYWRIGHT_NODEJS_PATH"):
        return
    explicit = os.environ.get("ATS_NODE_EXE")
    if explicit:
        candidates = [Path(explicit)]
    else:
        candidates = [Path(folder.strip('"')) / node_name for folder in os.get_exec_path() if folder]
        if os.name == "nt" and (program_files := os.environ.get("ProgramFiles")):
            candidates.append(Path(program_files) / "nodejs" / node_name)
    for candidate in candidates:
        if candidate.is_absolute() and candidate.is_file():
            os.environ["PLAYWRIGHT_NODEJS_PATH"] = str(candidate)
            return
    raise ValueError("Для браузерного каталога в компактной сборке нужен Node.js. "
                     f"Укажите полный путь к {node_name} в ATS_NODE_EXE или используйте полную сборку.")


def find_select(page, matches):
    for control in page.locator("select").all():
        if not control.is_visible():
            continue
        options = control.locator("option").evaluate_all(
            "(options) => options.map(o => ({label: o.label.trim(), selected: o.selected}))"
        )
        found = [option for option in options if matches(option["label"])]
        if len(found) == 1:
            return control, found[0]
    return None


def choose_option(page, matches, label, stop):
    deadline = monotonic() + 12
    while monotonic() < deadline:
        ensure_running(stop)
        found = find_select(page, matches)
        if found:
            control, option = found
            if not option["selected"]:
                wait_for_request(stop)
                control.select_option(label=option["label"], timeout=5000)
            return
        stop.wait(0.3)
    raise ValueError(f"На странице АТС не найден или не опубликован пункт «{label}».")


def select_catalog(page, month_label, normalize, extract, stop, *, all_groups=False, merge=None, page_links=None):
    month = lambda label: normalize(label) == normalize(month_label)
    choose_option(page, month, month_label, stop)
    participant = "По участнику"
    group = lambda label: normalize(label) == normalize(participant)
    choose_option(page, group, participant, stop)
    if not all_groups:
        return wait_for_links(page, month_label, month, group, extract, stop, "a[href]:visible")

    control, _ = find_select(page, group)
    options = control.locator("option").evaluate_all(
        "(options) => options.filter(o => !o.disabled && o.value).map(o => o.label.trim())"
    )
    groups = list(dict.fromkeys([participant, *(label for label in options if normalize(label).startswith("по "))]))
    files = {}
    for label in groups:
        criterion = lambda name: normalize(name) == normalize(label)
        choose_option(page, criterion, label, stop)
        links = wait_for_links(page, month_label, month, criterion, extract, stop, "a[href]",
                               allow_empty=True)
        merge(files, links)
        if page_links:
            anchors = page.locator("a[href]").evaluate_all(
                "(links) => links.map(a => [a.href, a.textContent.trim()])"
            )
            merge(files, read_linked_pages(page, page_links(anchors, page.url), page_links, extract, merge, stop))
    if not files:
        raise ValueError(f"В представлениях каталога не найдены ссылки за «{month_label}».")
    return files


def read_linked_pages(page, urls, page_links, extract, merge, stop):
    pending = deque(urls)
    seen, files = set(), {}
    while pending:
        url = pending.popleft()
        if url in seen:
            continue
        ensure_running(stop)
        if len(seen) >= 250:
            raise ValueError("Не удалось полностью обработать представление АТС: более 250 страниц.")
        seen.add(url)
        wait_for_request(stop)
        response = page.request.get(url, max_redirects=0, timeout=12000)
        try:
            if not response.ok:
                check_server_limit(response.status, response.headers.get("retry-after"))
                raise ValueError(f"Страница каталога АТС вернула HTTP {response.status}.")
            parser = ReportLinks()
            parser.feed(response.text())
        finally:
            response.dispose()
        links = [(urljoin(url, attrs["href"]), "".join(text).strip())
                 for attrs, text in parser.anchors if attrs.get("href")]
        merge(files, extract(target for target, _ in links))
        pending.extend(page_links(links, url))
    return files


def wait_for_links(page, month_label, month, group, extract, stop, selector, allow_empty=False):
    deadline = monotonic() + 16
    previous = None
    stable_since = None
    while monotonic() < deadline:
        ensure_running(stop)
        chosen_month = find_select(page, month)
        chosen_group = find_select(page, group)
        if chosen_month and chosen_group and chosen_month[1]["selected"] and chosen_group[1]["selected"]:
            links = page.locator(selector).evaluate_all("(links) => links.map(a => a.href)")
            files = extract(links)
            now = monotonic()
            if files == previous and now - stable_since >= (3 if allow_empty else 1.2):
                if not files and not allow_empty:
                    stop.wait(0.4)
                    continue
                return files
            if files != previous:
                previous = files
                stable_since = now
        else:
            previous = None
        stop.wait(0.4)
    raise ValueError(f"После выбора «{month_label}» не удалось получить ссылки выбранного представления.")


def browser_catalog(url, month_label, normalize, valid_url, extract, stop, **options):
    try:
        from playwright.sync_api import Error as PlaywrightError
        from playwright.sync_api import sync_playwright
    except ImportError as error:
        raise ValueError("Для выбора месяца на сайте не установлен пакет Playwright.") from error

    configure_browser_driver()
    with sync_playwright() as playwright:
        browser = None
        for channel in BROWSERS:
            ensure_running(stop)
            try:
                browser = playwright.chromium.launch(channel=channel, headless=True, timeout=12000)
                break
            except PlaywrightError:
                continue
        if browser is None:
            raise ValueError("Не удалось запустить установленный Chrome или Edge для получения списка отчётов.")
        try:
            page = browser.new_page(accept_downloads=False)
            limits = []

            def observe_limit(response):
                if valid_url(response.url) and response.request.resource_type in ("xhr", "fetch"):
                    try:
                        check_server_limit(response.status, response.headers.get("retry-after"))
                    except ServiceLimited as error:
                        limits.append(error)

            page.on("response", observe_limit)
            wait_for_request(stop)
            response = page.goto(url, wait_until="domcontentloaded", timeout=25000)
            if not valid_url(page.url):
                raise ValueError("Браузер перенаправлен с АТС на другой сайт.")
            if response and response.status >= 400:
                check_server_limit(response.status, response.headers.get("retry-after"))
                raise ValueError(f"Страница АТС в браузере вернула HTTP {response.status}.")
            try:
                files = select_catalog(page, month_label, normalize, extract, stop, **options)
            except ValueError:
                if limits:
                    raise limits[0]
                raise
            if limits:
                raise limits[0]
            return files
        except PlaywrightError as error:
            raise ValueError(f"Браузер не смог получить список отчётов: {error}") from error
        finally:
            browser.close()
