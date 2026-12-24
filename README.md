# Bot de prórrogas — Talento Humano GESI

Sube a Talento Humano las prórrogas, contratos y otros anexos de las personas de la hoja del mes,
y corrige la Fecha de terminación de los contratos prorrogados. Los documentos los toma de **Trakio** o de
**una carpeta**, y antes de subir cada uno **verifica** que corresponda a la persona, al contrato y al mes.

📖 **Cómo verifica y cómo deben estar guardados los archivos: [GUIA.md](GUIA.md)**
(también desde el botón "¿Cómo funciona?" de la ventana).

---

## Instalar (una sola vez por computador)
1. Instale **Python 3.10 o superior** desde https://www.python.org/downloads/ y marque **"Add python.exe to PATH"**.
2. Tenga **Google Chrome** instalado.
3. Descargue el bot: en GitHub, botón verde **Code → Download ZIP**, y descomprímalo en una carpeta fija
   (por ejemplo `Documentos\bot_prorrogas`). También puede usar `git clone https://github.com/monhabell/bot-prorrogas.git`.
4. Doble clic en **`INSTALAR.bat`**. Instala las librerías, crea `config.ini` y pone el acceso directo
   **"Bot Prorrogas"** en el Escritorio.

## Usar
1. Abra **"Bot Prorrogas"** en el Escritorio, o haga doble clic en `INICIAR_BOT.bat`.
2. **Sección 1:** escoja el Excel, la hoja y el mes, y dé clic en *Guardar mes*.
3. **De dónde salen los PDF:** Trakio (solo prórrogas) o una carpeta (prórrogas, contrato inicial u otro anexo).
4. **Abrir Chrome del bot** e inicie sesión en Talento Humano con su usuario, clave y código.
5. Siempre en este orden: **A. Revisar** (no guarda nada) → **B. Probar con UNA persona** → **C. Aplicar a TODOS**.
   Para saber a quién le faltan documentos: **D. Verificar a TODOS** (no guarda nada).
   Para registrar las horas del mes: botón **⏱ Cargar HORAS…**.
6. **Abrir último reporte** para ver qué pasó con cada persona.

Desde la terminal también funciona: `python bot_prorrogas.py --help`.

### Modo Trakio
Necesita un token de Trakio en `config.ini` (sección `[trakio]`). Pídaselo al administrador.
Con la opción "Una carpeta" no se necesita token.

## Actualizaciones
Al abrirse, la ventana revisa si hay una versión nueva en GitHub y pregunta si quiere actualizar.
También puede usar el botón **"Buscar actualizaciones"**, o correr `python actualizador.py`.
Al actualizar **no se tocan** `config.ini`, los reportes ni los PDF. La versión anterior queda en `respaldos\`.

## Para quien mantiene el bot: publicar una versión
```
python publicar_version.py 1.1.0 "Qué cambió"
```
Cambia `version.py`, anota el cambio en `CAMBIOS.md`, hace commit, crea la etiqueta `v1.1.0` y sube todo a GitHub.
Los usuarios reciben la actualización la próxima vez que abran la ventana.

`config.ini` **nunca** se sube a GitHub, porque tiene el token de Trakio. Lo bloquea `.gitignore`.
