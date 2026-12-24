"""
Publica una versión nueva en GitHub para que los usuarios la reciban como actualización.

Uso (desde la carpeta del bot):
    python publicar_version.py 1.1.0 "Qué cambió en esta versión"

Hace: cambia version.py, agrega la nota en CAMBIOS.md, hace commit, crea la etiqueta v1.1.0
y sube todo a GitHub. Las ventanas de los usuarios verán la versión nueva al abrirse.
"""

import re
import subprocess
import sys
from pathlib import Path

AQUI = Path(__file__).resolve().parent


def git(*args):
    print("> git", " ".join(args))
    r = subprocess.run(["git", *args], cwd=AQUI)
    if r.returncode != 0:
        sys.exit(f"Falló: git {' '.join(args)}")


def salida(*args):
    return subprocess.run(["git", *args], cwd=AQUI, capture_output=True, text=True).stdout.strip()


def main():
    if len(sys.argv) < 3 or not re.fullmatch(r"\d+\.\d+\.\d+", sys.argv[1]):
        sys.exit('Uso: python publicar_version.py 1.1.0 "Qué cambió"')
    nueva, nota = sys.argv[1], " ".join(sys.argv[2:])
    sys.path.insert(0, str(AQUI))
    import version
    actual = version.VERSION
    a_t = lambda v: tuple(int(x) for x in v.split("."))  # noqa: E731
    if a_t(nueva) <= a_t(actual):
        sys.exit(f"La versión nueva ({nueva}) debe ser mayor que la actual ({actual}).")
    if salida("tag", "-l", f"v{nueva}"):
        sys.exit(f"La etiqueta v{nueva} ya existe.")
    rastreados = set(salida("ls-files").splitlines())
    if "config.ini" in rastreados:
        sys.exit("¡config.ini está en Git! Tiene el token: sácalo con  git rm --cached config.ini")

    ruta_v = AQUI / "version.py"
    ruta_v.write_text(re.sub(r'VERSION = "[^"]+"', f'VERSION = "{nueva}"', ruta_v.read_text(encoding="utf-8")),
                      encoding="utf-8")
    ruta_c = AQUI / "CAMBIOS.md"
    texto = ruta_c.read_text(encoding="utf-8") if ruta_c.exists() else "# Cambios\n"
    texto = texto.replace("# Cambios\n", f"# Cambios\n\n## {nueva}\n- {nota}\n", 1)
    ruta_c.write_text(texto, encoding="utf-8")

    git("add", "-A")
    print("\nArchivos que se van a subir:\n" + salida("diff", "--cached", "--name-status"))
    if input("\n¿Publicar? [Enter = sí / n = no]: ").strip().lower() != "":
        git("reset", "-q")
        sys.exit("Cancelado (version.py y CAMBIOS.md quedaron cambiados; puedes deshacerlo a mano).")
    git("commit", "-m", f"Versión {nueva}: {nota}")
    git("tag", "-a", f"v{nueva}", "-m", nota)
    git("push", "origin", "HEAD")
    git("push", "origin", f"v{nueva}")
    print(f"\nPublicada la versión {nueva}. Los usuarios la verán al abrir la ventana.")


if __name__ == "__main__":
    main()
