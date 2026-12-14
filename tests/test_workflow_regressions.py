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

    def test_monthly_download_and_assembly_from_saved_catalog(self):
        examples = {
            month.PRICES: ("20261110_TEST_GTP_102026_gtp_1st_stage.xlsx", [
                ("Участник", "TEST"), ("Отчётный период", "Октябрь 2026"), ("Для ГТП", "TEST"),
                ("Дата", "Час", month.PRICE_TITLE), (FIRST, 0, 1000),
            ]),
            month.PEAK: ("202610_TEST_01_calcfacthour.xlsx", [
                ("Участник", "TEST"), ("Субъект РФ", "TEST"), ("Отчётный период", "Октябрь 2026"),
                ("Код(ы) ГТП", "TEST"), ("Дата", month.PEAK_TITLE), (FIRST, 7),
            ]),
        }
        for kind, (name, rows) in examples.items():
            url = "https://www.atsenergo.ru" + month.DOWNLOAD_PREFIX[kind] + name
            page = self.output / f"{kind}.html"
            page.write_text(f'<a href="{url}">Отчёт</a>', encoding="utf-8")
            seed = Workbook()
            for row in rows:
                seed.active.append(row)
            payload = BytesIO()
            seed.save(payload)
            for manual in (False, True):
                with self.subTest(kind=kind, manual=manual):
                    target = self.path(kind, name)
                    target.unlink(missing_ok=True)
                    def open_ats(_, requested, __, referrer=None):
                        self.assertEqual(requested, url)
                        return Response(url, payload.getvalue())

                    with (patch.object(month, "discover", side_effect=ValueError("Каталог недоступен")) as discover,
                          patch("ats_catalog.browser_catalog", side_effect=ValueError("Месяц не найден")) as browser,
                          patch.object(month.ats_peak, "sign_in") as sign_in,
                          patch.object(month, "discover_peak", side_effect=ValueError("Месяц не найден")) as peak,
                          patch.object(core, "open_ats", side_effect=open_ats) as download):
                        def pick_catalog(source, selected, error):
                            self.assertEqual((source, selected), (kind, FIRST))
                            self.assertIn("Месяц не найден", error)
                            return (page,)
                        result = workflow.download(
                            FIRST, FIRST, False, (kind,), True, False, (page,) if manual else (),
                            self.settings, self.source, self.output, self.stop, quiet,
                            source_kind=kind, on_missing_catalog=None if manual else pick_catalog,
                        )
                    old_catalog = int(not manual and kind == month.PRICES)
                    new_catalog = int(not manual and kind == month.PEAK)
                    self.assertEqual(discover.call_count, old_catalog)
                    self.assertEqual(browser.call_count, old_catalog)
                    self.assertEqual(sign_in.call_count, new_catalog)
                    self.assertEqual(peak.call_count, new_catalog)
                    self.assertEqual(download.call_count, 1)
                    self.assertEqual(result["errors"], 0)
                    self.assertTrue(result["coverage_unverified"])
                    self.assertEqual(target.read_bytes(), payload.getvalue())
                    book = load_workbook(result["path"], read_only=True, data_only=True)
                    self.addCleanup(book.close)
                    self.assertEqual(tuple(book.sheetnames), workflow.MONTHLY_SHEETS[kind])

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

    def test_partial_month_requires_confirmation_before_publishing(self):
        valid = self.path(workflow.DAILY, daily_name(FIRST))
        self.write_daily(valid)
        invalid = self.path(month.PEAK, "20261001_TEST_01_calcfacthour.xlsx")
        invalid.write_text("invalid workbook")
        settings = workflow.Settings(str(self.source), str(self.output), recycle=True)
        args = (FIRST, FIRST, self.source, self.output, settings, self.stop, quiet)
        prompts = []

        def decide(accept):
            def confirm(sources):
                prompts.append(sources)
                self.assertEqual(list(self.output.glob("*.xlsx")), [])
                return accept
            return confirm

        with self.assertRaises(core.Stopped):
            workflow.build_saved_month(*args, confirm_missing=decide(False))
        self.assertEqual(list(self.output.glob("*.xlsx")), [])
        result = workflow.build_saved_month(*args, confirm_missing=decide(True))
        expected = [month.SOURCES[month.PRICES], month.SOURCES[month.PEAK]]
        self.assertEqual(prompts, [tuple(expected)] * 2)
        self.assertEqual(result["omitted_sources"], expected)
        self.assertTrue(result["partial"])
        self.assertTrue(valid.exists())
        self.assertTrue(invalid.exists())
        book = load_workbook(result["path"], read_only=True)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, [workflow.DAILY_SHEET])

    def test_missing_daily_source_after_validation_is_reported_before_monthly_only_assembly(self):
        self.path(workflow.DAILY, daily_name(FIRST)).write_text("invalid workbook")
        peak = self.path(month.PEAK, "20261001_TEST_01_calcfacthour.xlsx")
        self.write_peak("TEST", [(FIRST, 7)], peak)
        prompts = []

        def confirm(sources):
            prompts.append(sources)
            return True

        result = workflow.build_saved_month(
            FIRST, FIRST, self.source, self.output, self.settings, self.stop, quiet, confirm_missing=confirm,
        )
        self.assertEqual(prompts, [(workflow.SOURCE_NAMES[workflow.DAILY], month.SOURCES[month.PRICES])])
        self.assertTrue(result["partial"])
        book = load_workbook(result["path"], read_only=True)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["Часы АТС"])

    def test_personal_peak_catalog_download_reuses_authenticated_session(self):
        from urllib.parse import parse_qs

        name = "20261001_TEST_01_calcfacthour.xlsx"
        url = f"{month.ats_peak.SITE}/nreport?fid={'A' * 32}&region=eur"
        payload = BytesIO()
        self.write_peak("TEST", [(FIRST, 7)], payload)
        form = (b'<form method="post"><input name="partcode"><input name="username">'
                b'<input name="password" type="password"><button type="submit" name="op" value="login">'
                b'</button></form>')
        credentials = dict(zip(month.ats_peak.FIELDS, ("test-code", "test-user", "test-password")))
        requests = []
        transport = month.ats_peak.session()

        def catalog_request(opener, target, stop, referrer=None, *, form_data=None):
            self.assertIs(opener, transport)
            requests.append(target)
            if target == month.ats_peak.LOGIN_URL:
                if form_data is None:
                    return Response(target, form)
                self.assertEqual(referrer, target)
                self.assertEqual(parse_qs(form_data.decode()),
                                 {key: [value] for key, value in {**credentials, "op": "login"}.items()})
                return Response(month.ats_peak.SITE + "/nreports", b"<html>Authorized</html>")
            self.assertIn("rdate=20261001", target)
            if "region=sib" in target:
                return Response(target, b"<html>No reports</html>")
            href = url.replace("&", "&amp;")
            return Response(target, f'<a href="{href}&amp;zip=1">ZIP</a><a href="{href}">{name}</a>'.encode())

        with (patch.object(month.ats_peak, "load_credentials", return_value=credentials),
              patch.object(month.ats_peak, "open_ats", side_effect=catalog_request),
              patch.object(core, "open_ats", return_value=Response(url, payload.getvalue())) as download):
            files, errors = month.download_month(
                FIRST, [month.PEAK], self.source, self.stop, quiet, opener=transport,
            )
        self.assertEqual(errors, [])
        self.assertEqual(len(requests), 4)
        self.assertEqual(len(files[month.PEAK]), 1)
        self.assertEqual(files[month.PEAK][0].name, name)
        self.assertEqual(download.call_args.args[:2], (transport, url))
