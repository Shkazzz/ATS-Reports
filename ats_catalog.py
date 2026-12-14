"""Read the ATS month and participant catalogs through installed Chrome or Edge."""
import json
from collections import deque
from time import monotonic
from urllib.parse import urljoin

from ats_browser import CatalogPage, TRANSPORT_ERRORS, browser_session
from ats_core import ReportLinks, check_server_limit, ensure_running, wait_for_request

VISIBLE = "(element) => element.getClientRects().length > 0 && getComputedStyle(element).visibility === 'visible'"
SELECTS = f"""Array.from(document.querySelectorAll('select')).flatMap((element, index) =>
    ({VISIBLE})(element) ? [{{index, options: Array.from(element.options).map((option, index) => ({{
        index, label: option.label.trim(), selected: option.selected, disabled: option.disabled, value: option.value
    }}))}}] : [])"""


def find_select(page, matches):
    for control in page.evaluate(SELECTS):
        found = [option for option in control["options"] if not option["disabled"] and matches(option["label"])]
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
            if option["selected"]:
                return
            wait_for_request(stop)
            changed = page.evaluate(f"""(() => {{
                const select = document.querySelectorAll('select')[{control["index"]}];
                const option = select?.options[{option["index"]}];
                if (!option || option.disabled || option.label.trim() !== {json.dumps(option["label"])}) return false;
                select.selectedIndex = option.index;
                select.dispatchEvent(new Event('input', {{bubbles: true, composed: true}}));
                select.dispatchEvent(new Event('change', {{bubbles: true}}));
                return true;
            }})()""")
            if changed:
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
        return wait_for_links(page, month_label, month, group, extract, stop, visible_only=True)

    found = find_select(page, group)
    if found is None:
        raise ValueError("Каталог АТС не сохранил выбранное представление.")
    control, _ = found
    options = (option["label"] for option in control["options"] if not option["disabled"] and option["value"])
    groups = list(dict.fromkeys([participant, *(label for label in options if normalize(label).startswith("по "))]))
    files = {}
    for label in groups:
        criterion = lambda name: normalize(name) == normalize(label)
        choose_option(page, criterion, label, stop)
        links = wait_for_links(page, month_label, month, criterion, extract, stop, allow_empty=True)
        merge(files, links)
        if page_links:
            current, anchors = page.evaluate(
                "[location.href, Array.from(document.querySelectorAll('a[href]'), a => [a.href, a.textContent.trim()])]"
            )
            merge(files, read_linked_pages(page, page_links(anchors, current), page_links, extract, merge, stop))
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
        result = page.evaluate(f"""(async () => {{
            const response = await fetch({json.dumps(url)}, {{redirect: 'error', signal: AbortSignal.timeout(12000)}});
            return [response.status, response.headers.get('Retry-After'), response.ok ? await response.text() : ''];
        }})()""", await_promise=True)
        status, retry_after, html = result
        if status >= 400:
            check_server_limit(status, retry_after)
            raise ValueError(f"Страница каталога АТС вернула HTTP {status}.")
        parser = ReportLinks()
        parser.feed(html)
        links = [(urljoin(url, attrs["href"]), "".join(text).strip())
                 for attrs, text in parser.anchors if attrs.get("href")]
        merge(files, extract(target for target, _ in links))
        pending.extend(page_links(links, url))
    return files


def wait_for_links(page, month_label, month, group, extract, stop, *, visible_only=False, allow_empty=False):
    deadline = monotonic() + 16
    previous = None
    stable_since = None
    anchors = "Array.from(document.querySelectorAll('a[href]'))"
    if visible_only:
        anchors += f".filter({VISIBLE})"
    expression = f"{anchors}.map(a => a.href)"
    while monotonic() < deadline:
        ensure_running(stop)
        chosen_month = find_select(page, month)
        chosen_group = find_select(page, group)
        if chosen_month and chosen_group and chosen_month[1]["selected"] and chosen_group[1]["selected"]:
            files = extract(page.evaluate(expression))
            now = monotonic()
            if files == previous and now - stable_since >= (3 if allow_empty else 1.2):
                if files or allow_empty:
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
        with browser_session(stop) as socket:
            page = CatalogPage(socket, valid_url, stop)
            page.navigate(url)
            return select_catalog(page, month_label, normalize, extract, stop, **options)
    except TRANSPORT_ERRORS as error:
        raise ValueError(f"Браузер не смог получить список отчётов: {error}") from error
