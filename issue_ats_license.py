"""Команды администратора для выпуска лицензий «Отчётов АТС»."""
import argparse
import subprocess
import sys
import warnings
from datetime import datetime
from getpass import GetPassWarning, getpass
from importlib.util import find_spec
from pathlib import Path


def run_in_license_environment(folder, arguments):
    environment = folder / ".venv-ats-license"
    python = environment / ("Scripts/python.exe" if sys.platform == "win32" else "bin/python")
    requirements = (folder / "requirements.txt").read_text(encoding="utf-8").splitlines()
    dependency = next(line.strip() for line in requirements if line.startswith("cryptography=="))
    if not python.is_file():
        print("Создаю отдельное окружение для выпуска лицензий.", flush=True)
        subprocess.run([sys.executable, "-m", "venv", str(environment)], check=True)
    if subprocess.run([str(python), "-c", "import cryptography"]).returncode:
        print("Устанавливаю cryptography для выпуска лицензий.", flush=True)
        subprocess.run([str(python), "-m", "pip", "install", dependency], check=True)
    return subprocess.run([str(python), str(folder / "issue_ats_license.py"), *arguments]).returncode


if __name__ == "__main__" and find_spec("cryptography") is None:
    try:
        sys.exit(run_in_license_environment(Path(__file__).resolve().parent, sys.argv[1:]))
    except (OSError, subprocess.CalledProcessError, StopIteration):
        sys.exit("Не удалось подготовить модуль выпуска лицензий. Проверьте сообщения venv и pip выше. "
                 "Для первой установки нужен доступ к репозиторию Python-пакетов.")


from cryptography.hazmat.primitives import serialization
from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

import ats_license


def write_new(path, data):
    with path.open("xb") as stream:
        stream.write(data)


def create_keys(private_path, public_path):
    if private_path.resolve() == public_path.resolve() or private_path.exists() or public_path.exists():
        raise ValueError("Укажите два новых файла для ключей. Существующие ключи нельзя заменять.")
    password = getpass("Пароль нового закрытого ключа: ")
    if len(password) < 12 or password != getpass("Повторите пароль: "):
        raise ValueError("Пароль должен содержать не менее 12 символов и совпадать при повторном вводе.")
    key = Ed25519PrivateKey.generate()
    public_data = key.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)
    private_path.parent.mkdir(parents=True, exist_ok=True)
    write_new(private_path, key.private_bytes(
        serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8,
        serialization.BestAvailableEncryption(password.encode("utf-8")),
    ))
    try:
        write_new(public_path, public_data)
    except OSError:
        private_path.unlink()
        raise
    print(f"Ключи созданы. Передайте для сборки только открытый ключ {public_path}.")


def read_signing_key(private_path):
    data = private_path.read_bytes()
    with warnings.catch_warnings():
        warnings.simplefilter("error", GetPassWarning)
        password = getpass("Пароль мастер-ключа: ").encode("utf-8")
    try:
        key = serialization.load_pem_private_key(data, password)
    except ValueError as error:
        raise ValueError("Не удалось открыть мастер-ключ. Проверьте пароль и файл .pem.") from error
    if not isinstance(key, Ed25519PrivateKey):
        raise ValueError("Файл не содержит закрытый ключ Ed25519.")
    return key


def save_activation(key, code, output):
    write_new(output, ats_license.issue_license(key, code))
    print(f"Лицензия создана: {output}")


def issue(private_path, computer, output):
    if output.exists():
        raise ValueError("Выберите новое имя файла для лицензии.")
    code = ats_license.normal_code(computer)
    save_activation(read_signing_key(private_path), code, output)


def issue_interactive(folder):
    entered_path = input("Путь к мастер-ключу (.pem): ").strip().strip('"').strip()
    if not entered_path:
        raise ValueError("Укажите путь к мастер-ключу.")
    key = read_signing_key(Path(entered_path).expanduser())
    code = ats_license.normal_code(input("Код компьютера для активации: "))
    output = folder / f"ATS-{code[:12]}-{datetime.now():%Y%m%d-%H%M%S-%f}.atslic"
    save_activation(key, code, output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    generate = commands.add_parser("init", help="создать ключи один раз")
    generate.add_argument("--private", type=Path, required=True)
    generate.add_argument("--public", type=Path, default=ats_license.public_key_path())
    release = commands.add_parser("issue", help="выпустить лицензию по коду компьютера")
    release.add_argument("--private", type=Path, required=True)
    release.add_argument("--computer", required=True)
    release.add_argument("--output", type=Path, required=True)
    commands.add_parser("interactive", help="выпустить лицензию по подсказкам")
    args = parser.parse_args()
    try:
        if args.command == "init":
            create_keys(args.private, args.public)
        elif args.command == "interactive":
            issue_interactive(Path(__file__).resolve().parent)
        else:
            issue(args.private, args.computer, args.output)
    except GetPassWarning:
        parser.exit(1, "Ошибка: защищённый ввод пароля доступен в обычном окне консоли.\n")
    except (EOFError, KeyboardInterrupt):
        parser.exit(1, "Выпуск лицензии прерван.\n")
    except (OSError, ValueError, TypeError) as error:
        parser.exit(1, f"Ошибка: {error}\n")


if __name__ == "__main__":
    main()
