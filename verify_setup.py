"""Verifica que el entorno esté listo para ejecutar el bot."""
import sys
from pathlib import Path

REQUIRED_COLS = ["Cliente", "CUIT para ingresar", "Contraseña", "Tipo"]


def check(name: str, ok: bool, detail: str = "") -> bool:
    status = "OK" if ok else "ERROR"
    msg = f"  [{status}] {name}"
    if detail:
        msg += f" — {detail}"
    print(msg)
    return ok


def main() -> int:
    base = Path(__file__).parent
    ok = True

    print("Verificación de entorno — Bot VEP ARCA\n")

    # Python
    ok &= check("Python", sys.version_info >= (3, 10), sys.version.split()[0])

    # Dependencias
    deps = ["selenium", "pandas", "openpyxl", "webdriver_manager", "pyautogui"]
    for dep in deps:
        try:
            __import__(dep)
            ok &= check(f"Módulo {dep}", True)
        except ImportError:
            ok &= check(f"Módulo {dep}", False, "pip install -r requirements.txt")

    # Carpetas
    for folder in ["data/input", "data/output", "logs"]:
        path = base / folder
        path.mkdir(parents=True, exist_ok=True)
        ok &= check(f"Carpeta {folder}", path.is_dir())

    # Excel
    excel_path = base / "data" / "input" / "clientes.xlsx"
    if not excel_path.exists():
        ok &= check("Excel clientes.xlsx", False, f"Colocar archivo en {excel_path}")
    else:
        import pandas as pd

        df = pd.read_excel(excel_path)
        missing = [c for c in REQUIRED_COLS if c not in df.columns]
        ok &= check("Excel clientes.xlsx", not missing, f"{len(df)} filas")
        if missing:
            ok &= check("Columnas requeridas", False, f"faltan: {missing}")

    # Chrome (Windows)
    chrome_paths = [
        Path(r"C:\Program Files\Google\Chrome\Application\chrome.exe"),
        Path(r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"),
    ]
    chrome_found = any(p.exists() for p in chrome_paths)
    ok &= check("Google Chrome", chrome_found, "requerido para Selenium")

    # Config del bot
    sys.path.insert(0, str(base))
    from main import Config

    ok &= check("Modo mantenimiento", True, "ACTIVO" if Config.MODO_MANTENIMIENTO else "DESACTIVADO (producción)")
    ok &= check("Excel configurado", Config.EXCEL_PATH.exists(), str(Config.EXCEL_PATH))

    print()
    if ok:
        print("Todo listo. Ejecutá: .\\run.ps1  o  .\\venv\\Scripts\\python.exe main.py")
        return 0

    print("Hay problemas que resolver antes de ejecutar el bot.")
    return 1


if __name__ == "__main__":
    sys.exit(main())
