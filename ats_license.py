"""Offline verification of licences issued for one Windows computer."""
import hashlib
import json
import os
import re
from base64 import b64decode, b64encode
from pathlib import Path
from tempfile import NamedTemporaryFile
from uuid import UUID

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PublicKey

PUBLIC_KEY_NAME = "ats_license_public.bin"
PRODUCT = "profit.ats-reports"
SCHEMA = 1
MAX_LICENSE_SIZE = 4096


class LicenseError(ValueError):
    pass


def normal_code(value):
    code = re.sub(r"[\s-]+", "", value).upper()
    if not re.fullmatch(r"[0-9A-F]{64}", code):
        raise LicenseError("Проверьте код компьютера. Он должен содержать 64 шестнадцатеричных символа.")
    return code


def display_code(code):
    return "-".join(code[index:index + 8] for index in range(0, len(code), 8))


def code_for_ids(machine_guid, hardware_uuid):
    try:
        windows_id = UUID(machine_guid).hex
        hardware_id = UUID(hardware_uuid).hex
    except (TypeError, ValueError, AttributeError) as error:
        raise LicenseError("Windows вернула некорректный идентификатор компьютера.") from error
    if int(windows_id, 16) in (0, (1 << 128) - 1):
        raise LicenseError("Идентификатор установки Windows недоступен.")
    if int(hardware_id, 16) in (0, (1 << 128) - 1):
        raise LicenseError("Идентификатор оборудования недоступен. Обратитесь к системному администратору.")
    return hashlib.sha256(f"{PRODUCT}:{windows_id}:{hardware_id}".encode("ascii")).hexdigest().upper()


def windows_code():
    if os.name != "nt":
        raise LicenseError("Активация «Отчётов АТС» доступна в Windows.")
    import winreg
    import pywintypes
    import win32com.client

    try:
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography", 0,
                            winreg.KEY_READ | winreg.KEY_WOW64_64KEY) as key:
            machine_guid = winreg.QueryValueEx(key, "MachineGuid")[0]
        service = win32com.client.GetObject(r"winmgmts:\\.\root\cimv2")
        products = service.ExecQuery("SELECT UUID FROM Win32_ComputerSystemProduct")
        hardware_uuid = next((str(product.UUID) for product in products), "")
    except (OSError, pywintypes.com_error) as error:
        raise LicenseError("Не удалось получить код компьютера. Проверьте доступность службы WMI в Windows.") from error
    return code_for_ids(machine_guid, hardware_uuid)


def public_key_path():
    return Path(__file__).with_name(PUBLIC_KEY_NAME)


def load_public_key(path=None):
    try:
        return Ed25519PublicKey.from_public_bytes((path or public_key_path()).read_bytes())
    except (OSError, ValueError) as error:
        raise LicenseError("В сборке отсутствует действительный ключ проверки лицензии. Обратитесь к поставщику.") from error


def installed_license_path():
    local_data = os.environ.get("LOCALAPPDATA")
    if not local_data or not Path(local_data).is_absolute():
        raise LicenseError("Не удалось определить папку локальных данных Windows.")
    return Path(local_data) / "PROFIT" / "ATS Reports" / "license.atslic"


def signed_payload(code):
    return f"{PRODUCT}\n{SCHEMA}\n{normal_code(code)}".encode("ascii")


def issue_license(private_key, code):
    code = normal_code(code)
    signature = private_key.sign(signed_payload(code))
    return (json.dumps({"product": PRODUCT, "schema": SCHEMA, "computer": code,
                        "signature": b64encode(signature).decode("ascii")}, indent=2) + "\n").encode("utf-8")


def verify_license(data, computer, public_key):
    try:
        record = json.loads(data.decode("utf-8"))
        if set(record) != {"product", "schema", "computer", "signature"}:
            raise ValueError
        if record["product"] != PRODUCT or type(record["schema"]) is not int or record["schema"] != SCHEMA:
            raise ValueError
        licence_code = normal_code(record["computer"])
        signature = b64decode(record["signature"], validate=True)
    except (AttributeError, KeyError, TypeError, ValueError, RecursionError) as error:
        raise LicenseError("Файл лицензии имеет неверный формат.") from error
    try:
        public_key.verify(signature, signed_payload(licence_code))
    except InvalidSignature as error:
        raise LicenseError("Подпись лицензии недействительна.") from error
    if licence_code != normal_code(computer):
        raise LicenseError("Эта лицензия выдана для другого компьютера.")


def read_license(path):
    with path.open("rb") as stream:
        data = stream.read(MAX_LICENSE_SIZE + 1)
    if not data or len(data) > MAX_LICENSE_SIZE:
        raise LicenseError("Размер файла лицензии не соответствует формату.")
    return data


def install_license(source, destination, computer, public_key):
    data = read_license(source)
    verify_license(data, computer, public_key)
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile(dir=destination.parent, prefix=".license-", delete=False) as stream:
            temporary = Path(stream.name)
            stream.write(data)
        temporary.replace(destination)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
