"""Windows: проверка значка и вложений в только что собранном EXE."""
import sys
from pathlib import Path
from struct import unpack_from

import pefile
from PyInstaller.archive.readers import CArchiveReader


def verify(path):
    source = Path(__file__).with_name("ats.ico").read_bytes()
    count = unpack_from("<H", source, 4)[0]
    expected = set()
    for index in range(count):
        size, offset = unpack_from("<II", source, 14 + 16 * index)
        expected.add(source[offset:offset + size])

    with pefile.PE(str(path)) as image:
        groups = {entry.id: entry for entry in image.DIRECTORY_ENTRY_RESOURCE.entries}
        icons = groups.get(pefile.RESOURCE_TYPE["RT_ICON"])
        bitmap_data = {
            image.get_data(lang.data.struct.OffsetToData, lang.data.struct.Size)
            for icon in icons.directory.entries for lang in icon.directory.entries
        } if icons else set()
    if not {pefile.RESOURCE_TYPE["RT_ICON"], pefile.RESOURCE_TYPE["RT_GROUP_ICON"]} <= groups.keys():
        raise ValueError("Windows icon resources are missing.")
    if not expected or not expected <= bitmap_data:
        raise ValueError("The Windows executable does not contain the ATS icon images.")

    archive = CArchiveReader(str(path))
    entries = {name.replace("\\", "/").lower() for name in archive.toc}
    if not {"ats.ico", "ats.png"} <= entries:
        raise ValueError("Application icons are missing.")
    if any(entry.startswith("playwright/") or entry.rsplit("/", 1)[-1] == "node.exe" for entry in entries):
        raise ValueError("Unexpected Playwright or Node.js runtime in the Windows archive.")
    if not any(entry.rsplit("/", 1)[-1] == "win32crypt.pyd" for entry in entries):
        raise ValueError("Windows DPAPI support is missing from the archive.")
    public_key_name = "ats_license_public.bin"
    public_key = Path(__file__).with_name(public_key_name).read_bytes()
    if len(public_key) != 32 or public_key_name not in entries or archive.extract(public_key_name) != public_key:
        raise ValueError("The Windows executable does not contain the configured licence verification key.")
    print(f"Verified icon and build contents: {path} ({path.stat().st_size / 1_000_000:.1f} MB)")


if __name__ == "__main__":
    verify(Path(sys.argv[1]))
