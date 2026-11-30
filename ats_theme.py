"""Палитры окна и определение темы приложений Windows."""
import os
from collections import namedtuple

Palette = namedtuple(
    "Palette", "window panel text muted title surface hover border accent pressed selection disabled shadow soft_shadow"
)

PALETTES = {
    "light": Palette("#eff3f8", "#ffffff", "#22354c", "#52667d", "#142f51", "#e4ebf4",
                     "#d8e5f4", "#bdcadb", "#19538a", "#124372", "#d3e5f7", "#6b7f97", "#d4deeb", "#e2e9f3"),
    "dark": Palette("#161c28", "#202937", "#e9f0f8", "#a9bad0", "#f3f7fc", "#2d394c",
                    "#3a4a62", "#55667e", "#245d94", "#2a6aa7", "#374d68", "#a2b0c2", "#101521", "#131926"),
    "pink": Palette("#f9eaf1", "#fff7fa", "#442638", "#715166", "#58223f", "#f4dbe8",
                    "#efd0e2", "#ce9eb8", "#912958", "#782349", "#f1cde0", "#78576a", "#e6cbdc", "#f0dce8"),
}

RUNNING_BUTTON_COLORS = {
    "light": ("#8a4b0f", "#ffffff", "#713a09"),
    "dark": ("#f1c571", "#281b0a", "#f9d999"),
    "pink": ("#912951", "#ffffff", "#70203f"),
}

BUTTON_EDGES = {
    "light": ("#ffffff", "#8296b0"),
    "dark": ("#657a97", "#0d1420"),
    "pink": ("#fffafd", "#b27898"),
}


def system_theme():
    if os.name == "nt":
        import winreg

        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                                r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize") as key:
                value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
                return "dark" if value == 0 else "light"
        except OSError:
            pass
    return "light"
