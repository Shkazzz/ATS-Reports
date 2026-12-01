import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import MagicMock, patch

from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey

import ats_app
import ats_license as license
import issue_ats_license as issuer

GUID = "12345678-aaaa-bbbb-cccc-123456789abc"
HARDWARE_A = "aaaaaaaa-1111-2222-3333-bbbbbbbbbbbb"
HARDWARE_B = "aaaaaaaa-1111-2222-3333-cccccccccccc"


class LicenseTests(TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.folder = Path(temporary.name)
        self.private = Ed25519PrivateKey.generate()
        self.public = self.private.public_key()
        self.computer = license.code_for_ids(GUID, HARDWARE_A)
        self.other_computer = license.code_for_ids(GUID, HARDWARE_B)

    def test_same_windows_image_on_different_hardware_requires_own_license(self):
        data = license.issue_license(self.private, license.display_code(self.computer))
        license.verify_license(data, self.computer, self.public)
        with self.assertRaisesRegex(license.LicenseError, "другого компьютера"):
            license.verify_license(data, self.other_computer, self.public)

    def test_tampering_and_another_issuer_are_rejected(self):
        record = json.loads(license.issue_license(self.private, self.computer))
        record["computer"] = self.other_computer
        with self.assertRaisesRegex(license.LicenseError, "Подпись"):
            license.verify_license(json.dumps(record).encode(), self.other_computer, self.public)
        wrong_key = Ed25519PrivateKey.generate()
        with self.assertRaisesRegex(license.LicenseError, "Подпись"):
            license.verify_license(license.issue_license(wrong_key, self.computer), self.computer, self.public)

    def test_valid_import_persists_and_failed_import_keeps_existing_license(self):
        source = self.folder / "received.atslic"
        destination = self.folder / "profile" / "license.atslic"
        data = license.issue_license(self.private, self.computer)
        source.write_bytes(data)
        license.install_license(source, destination, self.computer, self.public)
        license.verify_license(license.read_license(destination), self.computer, self.public)
        source.write_bytes(license.issue_license(self.private, self.other_computer))
        with self.assertRaises(license.LicenseError):
            license.install_license(source, destination, self.computer, self.public)
        self.assertEqual(destination.read_bytes(), data)

    def test_issuer_creates_encrypted_key_and_working_license(self):
        private = self.folder / "new-key-folder" / "private.pem"
        public = self.folder / license.PUBLIC_KEY_NAME
        issued = self.folder / "issued.atslic"
        password = "example-password-for-test"
        with patch.object(issuer, "getpass", return_value=password):
            issuer.create_keys(private, public)
            issuer.issue(private, self.computer, issued)
            with self.assertRaises(ValueError):
                issuer.create_keys(private, public)
        self.assertTrue(private.read_bytes().startswith(b"-----BEGIN ENCRYPTED PRIVATE KEY-----"))
        license.verify_license(license.read_license(issued), self.computer, license.load_public_key(public))

    def test_missing_dependency_is_installed_in_separate_environment(self):
        (self.folder / "requirements.txt").write_text("cryptography==50.0.0\n", encoding="utf-8")
        args = ["init", "--private", r"D:\LicenseKeys\ats-signing.pem"]
        with patch.object(issuer.subprocess, "run") as run:
            run.side_effect = [None, MagicMock(returncode=1), None, MagicMock(returncode=0)]
            self.assertEqual(issuer.run_in_license_environment(self.folder, args), 0)
        create, probe, install, resume = (call.args[0] for call in run.call_args_list)
        self.assertEqual(create[1:3], ["-m", "venv"])
        self.assertIn(".venv-ats-license", Path(install[0]).parts)
        self.assertEqual(probe[0], install[0])
        self.assertEqual(install[1:], ["-m", "pip", "install", "cryptography==50.0.0"])
        self.assertEqual(resume[2:], args)

    def test_interactive_issue_uses_quoted_key_path_and_keeps_previous_files(self):
        private = self.folder / "Папка ключей" / "private.pem"
        public = self.folder / license.PUBLIC_KEY_NAME
        password = "example-password-for-test"
        prompts = []

        def hidden_password(_):
            prompts.append("password")
            return password

        def read_prompt(label):
            if label.startswith("Путь"):
                prompts.append("path")
                return f'"{private}"'
            prompts.append("code")
            return license.display_code(self.computer)

        with patch.object(issuer, "getpass", return_value=password):
            issuer.create_keys(private, public)
        with (patch("builtins.input", side_effect=read_prompt),
              patch.object(issuer, "getpass", side_effect=hidden_password)):
            issuer.issue_interactive(self.folder)
            issuer.issue_interactive(self.folder)
        self.assertEqual(prompts, ["path", "password", "code"] * 2)
        licences = list(self.folder.glob("*.atslic"))
        self.assertEqual(len(licences), 2)
        for path in licences:
            license.verify_license(license.read_license(path), self.computer, license.load_public_key(public))

        with (patch("builtins.input", return_value=str(private)) as prompt,
              patch.object(issuer, "getpass", return_value="wrong-password")):
            with self.assertRaisesRegex(ValueError, "Проверьте пароль"):
                issuer.issue_interactive(self.folder)
        prompt.assert_called_once()
        self.assertCountEqual(self.folder.glob("*.atslic"), licences)

    def test_startup_requires_licence_and_unlocks_after_valid_import(self):
        path = self.folder / "profile" / "license.atslic"
        received = self.folder / "received.atslic"
        received.write_bytes(license.issue_license(self.private, self.computer))
        root = MagicMock()
        with (patch.object(license, "load_public_key", return_value=self.public),
              patch.object(license, "windows_code", return_value=self.computer),
              patch.object(license, "installed_license_path", return_value=path),
              patch.object(ats_app, "App") as app,
              patch.object(ats_app.tk, "StringVar"),
              patch.object(ats_app.ttk, "Frame"), patch.object(ats_app.ttk, "Label"),
              patch.object(ats_app.ttk, "Entry"), patch.object(ats_app.ttk, "Button") as button,
              patch.object(ats_app.filedialog, "askopenfilename", return_value=str(received))):
            self.assertTrue(ats_app.start_with_license(root))
            app.assert_not_called()
            choose = next(call.kwargs["command"] for call in button.call_args_list
                          if call.kwargs["text"] == "Выбрать лицензию…")
            choose()
            app.assert_called_once_with(root)
            app.reset_mock()
            self.assertTrue(ats_app.start_with_license(root))
            app.assert_called_once_with(root)
