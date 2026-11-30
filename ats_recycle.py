"""Перемещение файлов в Корзину без запасного постоянного удаления."""
import ctypes
import os
from pathlib import Path


def move_to_recycle_bin(filename):
    if os.name != "nt":
        raise OSError("Системная Корзина поддерживается программой только на Windows.")
    import pythoncom
    from win32com.shell import shell, shellcon

    path = Path(filename).resolve(strict=True)
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.GetVolumePathNameW.argtypes = (ctypes.c_wchar_p, ctypes.c_wchar_p, ctypes.c_uint)
    kernel.GetVolumePathNameW.restype = ctypes.c_int
    kernel.GetDriveTypeW.argtypes = (ctypes.c_wchar_p,)
    kernel.GetDriveTypeW.restype = ctypes.c_uint
    volume = ctypes.create_unicode_buffer(32768)
    if not kernel.GetVolumePathNameW(str(path), volume, len(volume)):
        raise ctypes.WinError(ctypes.get_last_error())
    if kernel.GetDriveTypeW(volume.value) != 3:
        raise OSError("Для Корзины нужен локальный фиксированный диск.")

    recycle_on_delete = 0x00080000
    early_failure = 0x00100000
    pythoncom.CoInitialize()
    try:
        operation = pythoncom.CoCreateInstance(
            shell.CLSID_FileOperation, None, pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IFileOperation,
        )
        item = shell.SHCreateItemFromParsingName(str(path), None, shell.IID_IShellItem)
        operation.SetOperationFlags(recycle_on_delete | early_failure | shellcon.FOF_NOERRORUI
                                    | shellcon.FOF_NOCONFIRMATION | shellcon.FOF_SILENT)
        operation.DeleteItem(item, None)
        operation.PerformOperations()
        if operation.GetAnyOperationsAborted() or path.exists():
            raise OSError("Windows не переместила файл в Корзину.")
    finally:
        item = operation = None
        pythoncom.CoUninitialize()
