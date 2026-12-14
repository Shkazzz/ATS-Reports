"""Авторизация в персональном разделе АТС и защищённое хранение реквизитов."""
import json
import tempfile
from html.parser import HTMLParser
from http.cookiejar import CookieJar
from pathlib import Path
from urllib.parse import urlencode, urljoin, urlsplit
from urllib.request import HTTPCookieProcessor, build_opener

from ats_core import AtsRedirects, open_ats

SITE = "https://www.atsenergo.ru"
LOGIN_URL = SITE + "/nauth/nreports"
FIELDS = ("partcode", "username", "password")


def credential_path():
    from ats_workflow import settings_path
    return settings_path().with_name("peak-credentials.dat")


def store_credentials(values):
    import win32crypt
    payload = json.dumps(values, ensure_ascii=False).encode("utf-8")
    try:
        protected = win32crypt.CryptProtectData(payload, "ATS Reports", None, None, None, 1)
    except Exception:
        raise ValueError("Windows не удалось зашифровать реквизиты АТС.") from None
    path = credential_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(protected)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def load_credentials():
    try:
        protected = credential_path().read_bytes()
    except FileNotFoundError:
        raise ValueError("Добавьте реквизиты в «Настройки → Доступ к часам АТС».") from None
    try:
        import win32crypt
        _, payload = win32crypt.CryptUnprotectData(protected, None, None, None, 1)
        values = json.loads(payload)
        if (not isinstance(values, list) or len(values) != len(FIELDS)
                or not all(isinstance(value, str) and value for value in values)):
            raise ValueError
        return dict(zip(FIELDS, values))
    except Exception:
        raise ValueError("Windows не удалось прочитать реквизиты АТС. Введите их заново в настройках.") from None


def session():
    return build_opener(AtsRedirects(), HTTPCookieProcessor(CookieJar()))


class LoginForm(HTMLParser):
    def __init__(self):
        super().__init__()
        self.fields = None
        self.forms = []

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag == "form":
            self.action = attrs.get("action") or ""
            self.method = (attrs.get("method") or "").lower()
            self.fields = {}
            self.defaults = {}
        elif self.fields is not None and tag in ("input", "button") and attrs.get("name"):
            name = attrs["name"]
            self.fields[name] = attrs.get("type")
            if attrs.get("type") == "hidden" or (name == "op" and attrs.get("type") == "submit"):
                self.defaults[name] = attrs.get("value") or ""

    def handle_endtag(self, tag):
        if tag == "form" and self.fields is not None:
            if self.method == "post" and all(field in self.fields for field in FIELDS):
                self.forms.append((self.action, self.defaults))
            self.fields = None


def get_page(opener, url, stop, **kwargs):
    with open_ats(opener, url, stop, **kwargs) as response:
        raw = response.read(8 * 1024 * 1024 + 1)
        if len(raw) > 8 * 1024 * 1024:
            raise ValueError("Размер страницы часов АТС превышает 8 МБ.")
        charset = response.headers.get_content_charset() or "utf-8"
        return response.geturl(), raw.decode(charset, errors="replace")


def login_form(html):
    parser = LoginForm()
    parser.feed(html)
    return next(iter(parser.forms), None)


def sign_in(opener, stop):
    credentials = load_credentials()
    url, html = get_page(opener, LOGIN_URL, stop)
    form = login_form(html)
    if form is None:
        raise ValueError("На сайте АТС не найдена форма входа для участника рынка.")
    action, defaults = form
    target = urljoin(url, action)
    parsed = urlsplit(target)
    if (parsed.scheme != "https" or parsed.netloc != "www.atsenergo.ru"
            or parsed.path not in ("/nauth", "/nauth/", "/nauth/nreports")):
        raise ValueError("Адрес формы входа АТС изменился.")
    _, html = get_page(opener, target, stop, referrer=url,
                       form_data=urlencode({**defaults, **credentials}).encode("ascii"))
    if login_form(html):
        raise ValueError("АТС не выполнила вход. Проверьте код участника, пользователя и пароль.")
