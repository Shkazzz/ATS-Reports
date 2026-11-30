import csv
from datetime import date
from email.message import Message
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

import ats_core as core
import ats_month as month
import ats_workflow as workflow
from ats_merge import HEADERS

FIRST = date(2026, 10, 1)
SECOND = date(2026, 10, 2)
THIRD = date(2026, 10, 3)


def daily_name(day):
    return f"{day:%Y%m%d}_eur_big_nodes_prices_pub.xlsx"


def quiet(*_):
    pass


def csv_rows(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.reader(stream, delimiter=";"))[1:]


class Response(BytesIO):
    def __init__(self, url, content):
        super().__init__(content)
        self.url = url
        self.headers = Message()
        self.headers["Content-Length"] = str(len(content))

    def geturl(self):
        return self.url


def daily_page(day, url):
    token = day.strftime("%Y%m%d")
    return Response(url, f'<a href="/nreport?fid={token:0<32}&amp;region=eur">{daily_name(day)}</a>'.encode())


class WorkflowRegressions(TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.source = Path(temporary.name) / "source"
        self.output = Path(temporary.name) / "output"
        self.output.mkdir()
        self.settings = workflow.Settings(str(self.source), str(self.output))
        self.stop = Event()

    def path(self, kind, name):
        path = self.source / core.month_folder(FIRST) / workflow.SOURCE_NAMES[kind] / name
        path.parent.mkdir(parents=True, exist_ok=True)
        return path

    def download(self, last, daily=True, monthly=(), assemble=False, choice="skip"):
        return workflow.download(FIRST, last, daily, monthly, assemble, False, (),
                                 self.settings, self.source, self.output, self.stop, quiet,
                                 on_existing=lambda _: choice)

    def write_daily(self, path):
        book = Workbook()
        book.remove(book.active)
        for hour in range(24):
            sheet = book.create_sheet(str(hour))
            sheet.append([*HEADERS, "Равновесная узловая цена"])
            sheet.append([100001, "Узел", 110, 111, "Субъект РФ", 1000 + hour])
        book.save(path)

    def write_peak(self, participant, dates, destination):
        book = Workbook()
        sheet = book.active
        for row in [("Участник", participant), ("Субъект РФ", participant),
                    ("Отчётный период", "Октябрь 2026"), ("Код(ы) ГТП", participant),
                    ("Дата", month.PEAK_TITLE), *dates]:
            sheet.append(row)
        book.save(destination)

    def test_reuse_report_when_day_page_has_no_link(self):
        for day in (FIRST, SECOND):
            self.write_daily(self.path(workflow.DAILY, daily_name(day)))

        def open_ats(_, url, __):
            if "rdate=20261001" in url:
                return daily_page(FIRST, url)
            self.assertIn("rdate=20261002", url)
            return Response(url, b"<html>No report</html>")

        with patch.object(core, "open_ats", side_effect=open_ats):
            result = self.download(SECOND, assemble=True)
        self.assertFalse(result["partial"])
        self.assertEqual(result["errors"], 0)
        self.assertEqual(result["days"], 2)
        rows = csv_rows(next((self.output / "Ссылки").glob("*.csv")))
        self.assertIn("использован проверенный файл", rows[1][-1])
        self.assertEqual(rows[1][2], daily_name(SECOND))

    def test_empty_prices_file_fails_reconciliation_and_cannot_replace_original(self):
        name = "20261110_TEST_GTP_102026_gtp_1st_stage.xlsx"
        path = self.path(month.PRICES, name)
        original = Workbook()
        for row in [("Участник", "TEST"), ("Отчётный период", "Октябрь 2026"),
                    ("Для ГТП", "TEST"), ("Дата", "Час", month.PRICE_TITLE), (FIRST, 0, 1000)]:
            original.active.append(row)
        original.save(path)
        month.read_report(path, month.PRICES, FIRST, self.stop)
        contents = path.read_bytes()
        stream = BytesIO()
        Workbook().save(stream)
        url = "https://www.atsenergo.ru/dload/retail/" + name
        with (patch.object(month, "find_month_links", return_value={name: url}),
              patch.object(core, "open_ats", return_value=Response(url, stream.getvalue()))):
            result = self.download(FIRST, daily=False, monthly=(month.PRICES,), choice="replace")
            self.assertEqual(result["errors"], 1)
            self.assertEqual(path.read_bytes(), contents)
            Workbook().save(path)
            result = workflow.reconcile(FIRST, FIRST, [month.PRICES], self.source, self.output, self.stop, quiet)
            self.assertTrue(result["partial"])
            self.assertIn("Не найдена таблица", csv_rows(result["csv"])[0][-1])

    def test_peak_coverage_uses_dates_of_each_participant(self):
        first = self.path(month.PEAK, "202610_FIRST_calcfacthour.xlsx")
        second = self.path(month.PEAK, "202610_SECOND_calcfacthour.xlsx")
        self.write_peak("FIRST", [(FIRST, 7)], first)
        self.write_peak("SECOND", [(FIRST, 8), (THIRD, 9)], second)
        result = workflow.build_saved_source(month.PEAK, FIRST, FIRST, self.source, self.output,
                                             self.settings, self.stop, quiet)
        self.assertFalse(result["partial"])
        self.assertEqual(result["missing_points"], 0)
        book = load_workbook(result["path"], read_only=True, data_only=True)
        try:
            rows = list(book["Часы АТС"].values)
            third = next(row for row in rows[6:] if row[0].date() == THIRD)
            self.assertEqual(third[1:], (None, 9))
        finally:
            book.close()
        self.write_peak("FIRST", [(FIRST, 7), (SECOND, None)], first)
        result = workflow.build_saved_source(month.PEAK, FIRST, FIRST, self.source, self.output,
                                             self.settings, self.stop, quiet)
        self.assertTrue(result["partial"])
        self.assertEqual(result["missing_points"], 1)

    def test_daily_limit_preserves_file_and_writes_pending_statuses(self):
        seed = self.path(workflow.DAILY, "seed.xlsx")
        self.write_daily(seed)
        payload = seed.read_bytes()
        seed.unlink()
        requested = []

        def open_ats(_, url, __, referrer=None):
            requested.append(url)
            for day in (FIRST, SECOND, THIRD):
                if f"rdate={day:%Y%m%d}" in url:
                    return daily_page(day, url)
            if "fid=20261001" in url:
                return Response(url, payload)
            if "fid=20261002" in url:
                raise core.ServiceLimited("HTTP 429 · ограничение АТС")
            self.fail(f"Запрос после ограничения: {url}")

        with patch.object(core, "open_ats", side_effect=open_ats):
            result = self.download(THIRD, assemble=True)
        self.assertEqual(result["ready_count"], 1)
        self.assertEqual(len(requested), 5)
        self.assertTrue(self.path(workflow.DAILY, daily_name(FIRST)).is_file())
        self.assertNotIn("path", result)
        rows = csv_rows(result["csv"])
        self.assertEqual(rows[0][-1], "Скачан")
        self.assertIn("HTTP 429", rows[1][-1])
        self.assertIn("Не скачан", rows[2][-1])

        requested.clear()

        def resumed_open(_, url, __, referrer=None):
            for day in (FIRST, SECOND, THIRD):
                if f"rdate={day:%Y%m%d}" in url:
                    return daily_page(day, url)
            requested.append(url)
            return Response(url, payload)

        with patch.object(core, "open_ats", side_effect=resumed_open):
            resumed = self.download(THIRD, assemble=True)
        self.assertFalse(resumed["partial"])
        self.assertEqual(resumed["days"], 3)
        self.assertEqual(len(requested), 2)
        self.assertTrue(all("fid=20261001" not in url for url in requested))

    def test_monthly_limit_preserves_file_and_writes_pending_statuses(self):
        names = [f"202610_P{index}_calcfacthour.xlsx" for index in range(1, 4)]
        links = {name: "https://www.atsenergo.ru/dload/calcfacthour_regions/" + name for name in names}
        seed = self.path(month.PEAK, "seed.xlsx")
        self.write_peak("P1", [(FIRST, 7)], seed)
        payload = seed.read_bytes()
        seed.unlink()

        def open_ats(_, url, __, referrer=None):
            if url == links[names[0]]:
                return Response(url, payload)
            if url == links[names[1]]:
                raise core.ServiceLimited("HTTP 429 · ограничение АТС")
            self.fail(f"Запрос после ограничения: {url}")

        with (patch.object(month, "find_month_links", return_value=links),
              patch.object(core, "open_ats", side_effect=open_ats)):
            result = self.download(FIRST, daily=False, monthly=(month.PEAK,))
        self.assertEqual(result["ready_count"], 1)
        self.assertTrue(self.path(month.PEAK, names[0]).is_file())
        rows = csv_rows(result["csv"])
        self.assertEqual(rows[0][-1], "Скачан")
        self.assertIn("HTTP 429", rows[1][-1])
        self.assertIn("Не скачан", rows[2][-1])
