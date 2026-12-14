import json
import re
from threading import Event, Thread
from unittest import TestCase
from unittest.mock import patch

from websockets.sync.client import connect
from websockets.sync.server import serve

import ats_browser
import ats_catalog

ATS = "https://www.atsenergo.ru"


class Site:
    """Represents an ATS catalog where reports appear after both selects change."""

    def __init__(self):
        self.selected = [0, 0]
        self.options = [("Сентябрь 2026", "Октябрь 2026"),
                        ("По группе", "По участнику", "По субъекту")]
        self.current = f"{ATS}/results/market/svnc"
        self.changes = []

    def evaluate(self, expression, **kwargs):
        if expression == ats_catalog.SELECTS:
            return [
                {"index": i, "options": [
                    {"index": j, "label": label, "value": str(j), "selected": self.selected[i] == j,
                     "disabled": False} for j, label in enumerate(labels)
                ]} for i, labels in enumerate(self.options)
            ]
        if "select.selectedIndex =" in expression:
            control, option = (int(value) for value in re.findall(r"\[(\d+)\]", expression)[:2])
            self.selected[control] = option
            self.changes.append(self.options[control][option])
            return True
        if expression.startswith("[location.href"):
            links = [[f"{self.current}?page=1", "Следующая"]] if self.selected[1] == 1 else []
            return [self.current, links]
        if "await fetch(" in expression:
            return [200, None, f'<a href="{ATS}/second.xlsx">Следующий</a>']
        if expression.endswith(".map(a => a.href)") and self.selected[0] == 1:
            return [f"{ATS}/{'participant' if self.selected[1] == 1 else 'group'}.xlsx"]
        raise AssertionError(expression)


def extract(links):
    return {link.rsplit("/", 1)[-1]: link for link in links if link.endswith(".xlsx")}


class BrowserCatalogTests(TestCase):
    def test_selects_month_and_participant_for_peak_hours(self):
        page = Site()
        with patch.object(ats_catalog, "monotonic", side_effect=range(100)):
            result = ats_catalog.select_catalog(page, "Октябрь 2026", str.lower, extract, Event())
        self.assertEqual(page.changes, ["Октябрь 2026", "По участнику"])
        self.assertEqual(list(result), ["participant.xlsx"])

    def test_collects_price_views_and_linked_pages(self):
        page = Site()
        with patch.object(ats_catalog, "monotonic", side_effect=range(100)):
            result = ats_catalog.select_catalog(
                page, "Октябрь 2026", str.lower, extract, Event(), all_groups=True,
                merge=dict.update, page_links=lambda links, _: [url for url, _ in links if "?page=" in url],
            )
        self.assertEqual(page.changes, ["Октябрь 2026", "По участнику", "По группе", "По субъекту"])
        self.assertEqual(set(result), {"participant.xlsx", "group.xlsx", "second.xlsx"})

    def test_devtools_channel_observes_ats_response_while_evaluating_dom(self):
        def fake_browser(connection):
            request = json.loads(connection.recv())
            connection.send(json.dumps({
                "method": "Network.responseReceived",
                "params": {"type": "XHR", "response": {
                    "url": f"{ATS}/catalog", "status": 429, "headers": {"Retry-After": "30"},
                }},
            }))
            connection.send(json.dumps({
                "id": request["id"], "result": {"result": {"value": "ok"}},
            }))

        with serve(fake_browser, "127.0.0.1", 0) as server:
            thread = Thread(target=server.serve_forever)
            thread.start()
            try:
                port = server.socket.getsockname()[1]
                with (connect(f"ws://127.0.0.1:{port}", proxy=None) as conn,
                      patch.object(ats_browser, "check_server_limit") as check):
                    page = ats_browser.CatalogPage(conn, lambda url: url.startswith(ATS + "/"), Event())
                    self.assertEqual(page.evaluate("document.title"), "ok")
                    check.assert_called_once_with(429, "30")
            finally:
                server.shutdown()
                thread.join(timeout=3)
