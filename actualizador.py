"""
Actualizaciones desde GitHub (como Odin).

- Busca la etiqueta más alta vX.Y.Z del repositorio (version.REPO).
- Si es más nueva que version.VERSION, descarga ese zip y reemplaza los archivos del programa.
- NUNCA toca los archivos del usuario: config.ini, reportes, log, PDF, perfiles de Chrome.
- Antes de reemplazar guarda una copia de lo anterior en respaldos/<versión vieja>/.
- Si cambió requirements.txt, instala las librerías nuevas.
"""

import io
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path

import requests

AQUI = Path(__file__).resolve().parent
API = "https://api.github.com/repos/{repo}"

# Nunca se sobrescriben ni se borran al actualizar
PROTEGIDOS = {"config.ini", "interfaz_estado.json", "bot_prorrogas.log"}
CARPETAS_PROTEGIDAS = {"pdfs_descargados", "perfil_navegador", "perfil_chrome_bot", "respaldos", ".git", "venv"}


def a_tupla(version):
    nums = re.findall(r"\d+", str(version))
    return tuple(int(n) for n in nums[:3]) + (0,) * (3 - len(nums[:3]))


def version_local():
    import importlib
    import version
    importlib.reload(version)
    return version.VERSION, version.REPO


def buscar(timeout=6):
    """Devuelve (etiqueta, version) si hay una más nueva, o None. Lanza excepción si no hay internet."""
    actual, repo = version_local()
    r = requests.get(API.format(repo=repo) + "/tags", params={"per_page": 100}, timeout=timeout,
                     headers={"Accept": "application/vnd.github+json"})
    r.raise_for_status()
    etiquetas = [t["name"] for t in r.json() if re.fullmatch(r"v?\d+\.\d+\.\d+", t["name"])]
    if not etiquetas:
        return None
    mejor = max(etiquetas, key=a_tupla)
    return (mejor, mejor.lstrip("v")) if a_tupla(mejor) > a_tupla(actual) else None


def _protegido(rel):
    partes = rel.parts
    return rel.name in PROTEGIDOS or (partes and partes[0] in CARPETAS_PROTEGIDAS)


def aplicar(etiqueta, avisar=print):
    """Descarga la versión 'etiqueta' y reemplaza los archivos del programa. Devuelve la lista de cambiados."""
    actual, repo = version_local()
    avisar(f"Descargando {etiqueta}…")
    r = requests.get(API.format(repo=repo) + f"/zipball/{etiqueta}", timeout=60)
    r.raise_for_status()
    zf = zipfile.ZipFile(io.BytesIO(r.content))

    req_antes = (AQUI / "requirements.txt").read_bytes() if (AQUI / "requirements.txt").exists() else b""
    respaldo = AQUI / "respaldos" / f"v{actual}"
    cambiados = []
    for info in zf.infolist():
        if info.is_dir():
            continue
        partes = Path(info.filename).parts[1:]  # quitar la carpeta raíz del zip (usuario-repo-hash/)
        if not partes:
            continue
        rel = Path(*partes)
        if _protegido(rel):
            continue
        nuevo = zf.read(info)
        destino = AQUI / rel
        if destino.exists() and destino.read_bytes() == nuevo:
            continue
        if destino.exists():
            (respaldo / rel).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(destino, respaldo / rel)
        destino.parent.mkdir(parents=True, exist_ok=True)
        destino.write_bytes(nuevo)
        cambiados.append(str(rel))

    if (AQUI / "requirements.txt").exists() and (AQUI / "requirements.txt").read_bytes() != req_antes:
        avisar("Instalando librerías nuevas…")
        subprocess.call([sys.executable.replace("pythonw.exe", "python.exe"), "-m", "pip", "install", "-q",
                         "-r", str(AQUI / "requirements.txt")], cwd=AQUI)
    return cambiados


if __name__ == "__main__":
    # Uso desde la terminal:  python actualizador.py
    v, _ = version_local()
    print(f"Versión instalada: {v}")
    hay = buscar()
    if not hay:
        print("Ya tienes la última versión.")
    elif input(f"Hay una versión nueva: {hay[1]}. ¿Actualizar? [Enter = sí / n = no]: ").strip().lower() == "":
        print("Actualizado:", ", ".join(aplicar(hay[0])) or "nada cambió")
