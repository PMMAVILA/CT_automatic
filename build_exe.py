"""Genera CorteOportunidades portable (Python, pandas y matplotlib van dentro).

El resultado no necesita Python, instalación ni permisos de administrador.
Normalmente lo compila GitHub Actions (.github/workflows/build.yml).
Para compilarlo a mano, en Windows y con Python instalado solo en esa máquina:

    pip install -r requirements.txt pyinstaller
    python build_exe.py

Resultado en dist/:
    CorteOportunidades/                   carpeta lista para copiar (exe + config + LEEME)
    CorteOportunidades-<so>.zip           la misma carpeta comprimida

PyInstaller no compila de forma cruzada: el .exe de Windows se genera en Windows.
"""
from __future__ import annotations

import os
import platform
import shutil
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent
NOMBRE = "CorteOportunidades"

EXCLUIR = [  # módulos que arrastra el entorno pero el programa no usa
    "tkinter", "PySide6", "PyQt5", "PyQt6", "IPython", "jupyter", "notebook", "scipy",
    "pytest", "fitz", "pymupdf", "pymupdf4llm", "sqlalchemy", "numba", "pyarrow",
    "matplotlib.backends.backend_qtagg", "matplotlib.backends.backend_tkagg",
]


def etiqueta_so() -> str:
    if platform.system() == "Windows":
        return "windows-x64" if platform.machine().endswith("64") else "windows-x86"
    return f"{platform.system().lower()}-{platform.machine().lower()}"


def main() -> int:
    try:
        import PyInstaller.__main__ as pyinstaller
    except ImportError:
        print("Falta PyInstaller:  python -m pip install pyinstaller", file=sys.stderr)
        return 1

    dist, build = AQUI / "dist", AQUI / "build"
    opciones = [
        str(AQUI / "reporte.py"), "--name", NOMBRE, "--onefile", "--console",
        "--noconfirm", "--clean", "--paths", str(AQUI),
        "--distpath", str(build / "exe"), "--workpath", str(build), "--specpath", str(build),
        "--add-data", f"{AQUI / 'config.ejemplo.yaml'}{os.pathsep}.",
        "--add-data", f"{AQUI / 'interfaz.html'}{os.pathsep}.",
        "--hidden-import", "prueba_simulada", "--hidden-import", "interfaz", "--hidden-import", "openpyxl",
        "--hidden-import", "whatsapp_web",
        # WhatsApp Web: Playwright y su programa auxiliar (driver); el navegador es el Edge de Windows
        "--collect-submodules", "playwright", "--collect-data", "playwright",
        *[x for m in EXCLUIR for x in ("--exclude-module", m)],
    ]
    if (AQUI / "icono.ico").exists():
        opciones += ["--icon", str(AQUI / "icono.ico")]
    pyinstaller.run(opciones)

    # Carpeta portable: el .exe junto a sus archivos de trabajo
    sufijo = ".exe" if sys.platform.startswith("win") else ""
    carpeta = dist / NOMBRE
    shutil.rmtree(carpeta, ignore_errors=True)
    (carpeta / "personal").mkdir(parents=True)
    shutil.copy(build / "exe" / (NOMBRE + sufijo), carpeta / (NOMBRE + sufijo))
    shutil.copy(AQUI / "config.ejemplo.yaml", carpeta / "config.ejemplo.yaml")
    shutil.copy(AQUI / "config.ejemplo.yaml", carpeta / "config.yaml")
    shutil.copy(AQUI / "LEEME.txt", carpeta / "LEEME.txt")
    (carpeta / "credenciales.env").write_text(
        "# Credenciales (no compartas este archivo)\n"
        "WHATSAPP_TOKEN=\n"
        "# Solo si en config.yaml usas origen: imap\n"
        "CORREO_PASSWORD=\n", encoding="utf-8")
    # Accesos de doble clic para el envío de prueba y confirmación
    for nombre, opcion in [("CONFIRMAR_ENVIO.bat", "--confirmar"), ("DESCARTAR_ENVIO.bat", "--descartar")]:
        (carpeta / nombre).write_text(f'@echo off\r\n"%~dp0{NOMBRE}.exe" {opcion}\r\n', encoding="ascii")
    (carpeta / "personal" / "COPIA_AQUI_EL_DASHBOARD.txt").write_text(
        "Copia aquí tu Dashboard_OPORTUNIDADES...xlsx (solo se lee la hoja CRUCE)\n"
        "y revisa que el nombre coincida con 'personal_archivo' en config.yaml.\n", encoding="utf-8")

    zip_ = shutil.make_archive(str(dist / f"{NOMBRE}-{etiqueta_so()}"), "zip", dist, NOMBRE)
    print(f"\nListo:\n  {carpeta}\n  {zip_}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
