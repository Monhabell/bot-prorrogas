"""
Bot de prórrogas — Talento Humano GESI (Subred Norte)

Para cada persona de la hoja del Excel (por defecto "NOVIEMBRE 2026"):
  1. Busca su prórroga del mes en Trakio (API de solo lectura).
  2. En el aplicativo de Talento Humano busca el documento y abre el contrato del Excel.
  3. Anexos: si la prórroga del mes no está, la sube (tipo "Contrato") y verifica que quedó.
  4. Detalle Contrato: si la Fecha terminación no es la del Excel, la corrige y verifica.
  5. Deja todo en un reporte Excel.

Modos:
  python bot_prorrogas.py                       -> REVISAR: no guarda nada, solo reporta lo que haría
  python bot_prorrogas.py --aplicar --solo 1000693246
                                                -> APLICA a una sola persona, de una vez
  python bot_prorrogas.py --aplicar             -> APLICA a todos, de una vez (sin preguntar)
  python bot_prorrogas.py --aplicar --confirmar -> pide Enter antes de cada Guardar (para mirar paso a paso)
  --verificado 35254368   acepta el PDF escaneado de esa persona después de revisarlo tú a mano

Desde una carpeta (en vez de Trakio):
  --carpeta "D:\\pdfs" --por documento   archivos con la cédula en el nombre (65781935.pdf) o en su subcarpeta
  --carpeta "D:\\pdfs" --por contrato    archivos con el contrato en el nombre (4342-2026.pdf)
  --tipo prorroga                        (por defecto) anexo del mes + corrige la fecha
  --tipo contrato                        contrato inicial, sin tocar fechas
  --tipo otro --tipo-nombre "RUT"        cualquier tipo de anexo del aplicativo
  --listar-tipos                         muestra los tipos de anexo que tiene el aplicativo

Cada PDF de Trakio se LEE: debe decir "PRORRÓGUESE ... Contrato No. <el del Excel> ... y el <día> de <mes> de <año>".
La fecha nueva sale de la prórroga; si el Excel dice otra cosa, no toca la fecha y lo deja en REVISAR.

Reglas de seguridad:
  - Nunca acorta una fecha: si el aplicativo ya tiene una fecha posterior a la del Excel, solo lo reporta.
  - Solo corrige la fecha si la prórroga del mes está anexada (ya estaba o la acaba de subir).
  - Antes de subir/guardar verifica que la pantalla abierta es la del contrato y documento correctos.
  - Una persona a la vez: el formulario de anexos toma el contrato de la sesión del aplicativo.
"""

import argparse
import configparser
import os
import datetime as dt
import re
import time
import sys
import unicodedata
from pathlib import Path

import openpyxl
import requests
from openpyxl.styles import Font, PatternFill
from playwright.sync_api import sync_playwright

AQUI = Path(__file__).resolve().parent
MESES = ["", "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO", "JULIO", "AGOSTO",
         "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"]
TIPO_ANEXO_CONTRATO = "2"


# ----------------------------------------------------------------------------- utilidades

def sin_tildes(texto):
    texto = unicodedata.normalize("NFD", str(texto or ""))
    return "".join(c for c in texto if unicodedata.category(c) != "Mn").upper()


def norm_contrato(nro):
    """'CPS-7806-2025 ' -> '7806-2025'  (para comparar Excel vs aplicativo)."""
    s = sin_tildes(nro).replace(" ", "")
    s = re.sub(r"^CPS-?", "", s)
    return s


def norm_obs(texto):
    """Observación comparable: sin tildes, mayúsculas, y '-', '*', '_' y espacios unificados."""
    return re.sub(r"[\s\-\*_]+", "_", sin_tildes(texto).strip())


def a_fecha(valor):
    """Excel (datetime) o texto dd/mm/aaaa / aaaa-mm-dd -> date."""
    if valor is None or valor == "":
        return None
    if isinstance(valor, dt.datetime):
        return valor.date()
    if isinstance(valor, dt.date):
        return valor
    s = str(valor).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d", "%d-%m-%Y"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            pass
    return None


def ddmmaaaa(fecha):
    return fecha.strftime("%d/%m/%Y") if fecha else ""


def log(msg):
    linea = f"[{dt.datetime.now():%H:%M:%S}] {msg}"
    print(linea, flush=True)
    with open(AQUI / "bot_prorrogas.log", "a", encoding="utf-8") as f:
        f.write(linea + "\n")


# ----------------------------------------------------------------------------- configuración

def cargar_config():
    ruta = AQUI / "config.ini"
    if not ruta.exists():
        sys.exit("No encuentro config.ini al lado del bot. Copia config.ejemplo.ini como config.ini y llénalo.")
    cfg = configparser.ConfigParser()
    cfg.read(ruta, encoding="utf-8")
    return cfg


# ----------------------------------------------------------------------------- Excel de entrada

# Nombres de columna que se aceptan (sin tildes, en mayúsculas). La primera fila que tenga
# cédula y contrato se toma como encabezado (puede estar en cualquiera de las 15 primeras filas).
COLUMNAS = {
    "documento": ["CEDULA", "DOCUMENTO", "CC", "NO. DOCUMENTO", "N° DOCUMENTO", "NUMERO DOCUMENTO",
                  "NUMERO DE DOCUMENTO", "IDENTIFICACION", "NO. CEDULA", "NUMERO DE CEDULA"],
    "nombre": ["NOMBRE", "NOMBRES", "NOMBRE COMPLETO", "NOMBRES Y APELLIDOS", "CONTRATISTA"],
    "contrato": ["CONTRATO", "NO. CONTRATO", "N° CONTRATO", "NUMERO CONTRATO", "NUMERO DE CONTRATO", "NRO CONTRATO"],
    "fecha_final": ["FECHA FINAL", "FECHA FIN", "FECHA TERMINACION", "FECHA DE TERMINACION", "FECHA FINALIZACION"],
}


def _norm_encabezado(c):
    return re.sub(r"\s+", " ", sin_tildes(c).strip()) if c is not None else ""


def analizar_excel(ruta_excel, hoja):
    """Lee la hoja y devuelve {personas, columnas: {campo: 'letra (texto)'}, fila_encabezado, faltan, ignoradas}.
    No sale del programa: lo usa también la ventana para 'Comprobar Excel'."""
    wb = openpyxl.load_workbook(ruta_excel, read_only=True, data_only=True)
    try:
        if hoja not in wb.sheetnames:
            raise ValueError(f"El Excel no tiene la hoja '{hoja}'. Hojas: {', '.join(wb.sheetnames)}")
        filas = list(wb[hoja].iter_rows(values_only=True))
    finally:
        wb.close()

    def buscar(encabezado, campo):
        for opcion in COLUMNAS[campo]:  # en orden de preferencia
            if opcion in encabezado:
                return encabezado.index(opcion)
        if campo == "fecha_final":  # p. ej. "FECHA FINAL CONTRATO"
            return next((i for i, h in enumerate(encabezado) if any(h.startswith(o) for o in COLUMNAS[campo])), None)
        return None

    fila_enc, cols = None, {}
    for n, fila in enumerate(filas[:15]):
        encabezado = [_norm_encabezado(c) for c in fila]
        cols = {campo: buscar(encabezado, campo) for campo in COLUMNAS}
        if cols["documento"] is not None and cols["contrato"] is not None:
            fila_enc = n
            break
    if fila_enc is None:
        raise ValueError("No encuentro el encabezado. La hoja debe tener al menos las columnas "
                         "CEDULA (o DOCUMENTO) y CONTRATO en una de las primeras 15 filas.")

    personas, ignoradas = [], 0
    for f in filas[fila_enc + 1:]:
        val = lambda campo: f[cols[campo]] if cols[campo] is not None and cols[campo] < len(f) else None  # noqa: E731
        doc = str(val("documento") or "").strip().split(".")[0].replace(" ", "")
        if not doc:
            continue
        if not re.fullmatch(r"\d{5,12}", doc) or not str(val("contrato") or "").strip():
            ignoradas += 1
            continue
        personas.append({"documento": doc, "nombre": str(val("nombre") or "").strip(),
                         "contrato": str(val("contrato")).strip(), "fecha_final": a_fecha(val("fecha_final"))})
    letra = openpyxl.utils.get_column_letter
    encabezado = filas[fila_enc]
    return {
        "personas": personas,
        "fila_encabezado": fila_enc + 1,
        "columnas": {c: f"{letra(i + 1)} ({str(encabezado[i]).strip()})" for c, i in cols.items() if i is not None},
        "faltan": [c for c, i in cols.items() if i is None],
        "ignoradas": ignoradas,
    }


def leer_personas(ruta_excel, hoja):
    try:
        return analizar_excel(ruta_excel, hoja)["personas"]
    except ValueError as e:
        sys.exit(str(e))


# ----------------------------------------------------------------------------- Trakio

class Trakio:
    def __init__(self, url, token):
        self.url = url.rstrip("/")
        self.s = requests.Session()
        self.s.headers.update({"Authorization": f"Bearer {token}", "Accept": "application/json"})

    def prorrogas(self, year, month, documentos):
        r = self.s.post(f"{self.url}/api/v1/prorrogas/listar",
                        json={"year": year, "month": month, "documentos": documentos}, timeout=60)
        if r.status_code != 200:
            sys.exit(f"Trakio respondió {r.status_code}: {r.text[:300]}")
        por_doc = {}
        for p in r.json()["prorrogas"]:  # vienen de la más reciente a la más antigua
            por_doc.setdefault(p["documento"], []).append(p)
        return por_doc

    def descargar(self, document_id, destino):
        r = self.s.post(f"{self.url}/api/v1/prorrogas/descargar", json={"document_id": document_id}, timeout=120)
        if r.status_code != 200:
            raise RuntimeError(f"Trakio no entregó el PDF ({r.status_code})")
        if not r.content.startswith(b"%PDF"):
            raise RuntimeError("Lo que entregó Trakio no es un PDF")
        destino.write_bytes(r.content)
        return destino


def ajustar_peso(pdf, max_bytes, carpeta_salida=None):
    """Devuelve la ruta de un PDF <= max_bytes, o None si no se pudo (sin perder calidad).
    La copia comprimida se guarda en carpeta_salida (para no ensuciar la carpeta del usuario)."""
    if pdf.stat().st_size <= max_bytes:
        return pdf
    try:
        import pikepdf
        salida = (Path(carpeta_salida) if carpeta_salida else pdf.parent) / (pdf.stem + "_comprimido.pdf")
        with pikepdf.open(pdf) as doc:
            doc.remove_unreferenced_resources()
            doc.save(salida, compress_streams=True, object_stream_mode=pikepdf.ObjectStreamMode.generate,
                     recompress_flate=True)
        if salida.stat().st_size <= max_bytes:
            return salida
    except Exception as e:  # noqa: BLE001
        log(f"   no se pudo comprimir {pdf.name}: {e}")
    return None


# ----------------------------------------------------------------------------- Talento Humano

JS_CONTRATOS = """(doc) => [...document.querySelectorAll('form[action$="contratoAnexo"]')].map(f => {
            const v = n => { const e = f.elements.namedItem(n); return e ? e.value : ''; };
            const tr = f.closest('tr'); const celdas = tr ? [...tr.cells].map(c => c.innerText.trim()) : [];
            return {id: v('IdContrato'), nro: v('NroContrato'), individuo: v('IdIndividuo'),
                    documento_fila: celdas.find(c => c === doc) || '', celdas};
        })"""


class TalentoHumano:
    def __init__(self, page, base, confirmar):
        self.page = page
        self.base = base.rstrip("/")
        self.confirmar = confirmar
        page.on("dialog", self._dialogo)
        self.ultimo_dialogo = None

    def _dialogo(self, d):
        self.ultimo_dialogo = d.message
        log(f"   aviso del aplicativo: {d.message}")
        d.accept()

    # -- sesión
    def ir_a_contratos(self):
        """Abre Contratos aguantando las redirecciones del aplicativo (p. ej. /contratos/sistema tras el login)."""
        url = f"{self.base}/contratos/contratos"
        for _ in range(4):
            try:
                self.page.goto(url, wait_until="load")
            except Exception:  # noqa: BLE001 - "interrupted by another navigation"
                pass
            try:
                self.page.wait_for_load_state("load", timeout=15000)
            except Exception:  # noqa: BLE001
                pass
            if self.page.locator("#valorFiltro").count() > 0:
                return True
            if self.page.locator('input[type="password"]').count() > 0:
                return False  # pantalla de login
            time.sleep(1.5)
        return self.page.locator("#valorFiltro").count() > 0

    def asegurar_sesion(self):
        while not self.ir_a_contratos():
            input("\n>>> Inicia sesión en la ventana del bot (usuario, contraseña y código) y presiona Enter aquí... ")
        log("Sesión de Talento Humano activa.")

    # -- buscar contratos de un documento
    def contratos(self, documento):
        p = self.page
        for intento in range(3):
            if not self.ir_a_contratos():
                self.asegurar_sesion()
            p.fill("#valorFiltro", documento)
            with p.expect_navigation():
                p.click("input[type=submit][value='Consultar']")
            p.wait_for_load_state("load")
            lista = p.evaluate(JS_CONTRATOS, documento)
            if any(c["documento_fila"] == documento and c["nro"] for c in lista):
                return lista
            time.sleep(1.5)
        return lista

    def _clic_formulario(self, accion, id_contrato):
        """En la tabla de contratos los <form> están mal anidados (sus inputs no son hijos del form),
        así que se busca el form por sus .elements y se marca su botón para hacerle clic."""
        ok = self.page.evaluate("""([accion, id]) => {
            document.querySelectorAll('[data-bot-clic]').forEach(e => e.removeAttribute('data-bot-clic'));
            for (const f of document.querySelectorAll(`form[action$="${accion}"]`)) {
                const idc = f.elements.namedItem('IdContrato');
                if (idc && idc.value === id) {
                    const b = [...f.elements].find(e => e.type === 'submit');
                    if (b) { b.setAttribute('data-bot-clic', '1'); return true; }
                }
            }
            return false;
        }""", [accion, id_contrato])
        if not ok:
            raise RuntimeError(f"No encontré el botón de {accion} para el contrato Id {id_contrato}")
        with self.page.expect_navigation():
            self.page.click('[data-bot-clic="1"]')

    def elegir_contrato(self, lista, documento, nro_excel):
        propios = [c for c in lista if c["documento_fila"] == documento]
        exactos = [c for c in propios if norm_contrato(c["nro"]) == norm_contrato(nro_excel)]
        return exactos[0] if len(exactos) == 1 else None

    # -- anexos
    def abrir_anexos(self, documento, c):
        self.contratos(documento)
        self._clic_formulario("contratoAnexo", c["id"])
        texto = " ".join(self.page.inner_text("body").split())
        m = re.search(r"Anexos contrato Nro\.?\s*(\S+)", texto)
        if not m or norm_contrato(m.group(1)) != norm_contrato(c["nro"]):
            raise RuntimeError(f"La pantalla de anexos no es la del contrato {c['nro']} "
                               f"(dice: {m.group(0) if m else 'nada'})")
        if self.page.locator('input[name="registrarAnexo"]').count() == 0:
            raise RuntimeError("No aparece el formulario para registrar anexos")

    def leer_anexos(self):
        """Primera tabla de la pantalla de anexos (anexos del contrato)."""
        return self.page.evaluate("""() => {
            const t = [...document.querySelectorAll('table')].find(t =>
                [...t.querySelectorAll('th')].some(h => h.innerText.trim() === 'Observación') &&
                ![...t.querySelectorAll('th')].some(h => h.innerText.includes('Asociar')));
            if (!t) return [];
            return [...t.querySelectorAll('tbody tr')].filter(tr => tr.cells.length >= 8).map(tr => {
                const c = [...tr.cells].map(x => x.innerText.trim().replace(/\\s+/g, ' '));
                return {id: c[0], tipo: c[1], archivo: c[2], obs: c[3], usuario: c[4], fecha: c[5], anio: c[6], mes: c[7]};
            });
        }""")

    def tipos_anexo(self):
        """Opciones del select 'Tipo anexo' del formulario de anexos: [{valor, texto}]."""
        return self.page.evaluate("""() => {
            const s = document.querySelector('form select[name="valorTipoAnexo"]');
            return s ? [...s.options].filter(o => o.value).map(o => ({valor: o.value, texto: o.text.trim()})) : [];
        }""")

    def valor_tipo(self, nombre):
        """Valor del tipo de anexo cuyo texto es 'nombre' (sin importar tildes ni mayúsculas)."""
        tipos = self.tipos_anexo()
        buscado = sin_tildes(nombre).strip()
        exactos = [t for t in tipos if sin_tildes(t["texto"]).strip() == buscado]
        parecidos = exactos or [t for t in tipos if buscado in sin_tildes(t["texto"])]
        if len(parecidos) != 1:
            lista = ", ".join(t["texto"] for t in tipos) or "ninguno"
            raise RuntimeError(f"El tipo de anexo '{nombre}' no es claro en el aplicativo. Tipos: {lista}")
        return parecidos[0]["valor"], parecidos[0]["texto"]

    def leer_anexos_otros(self):
        """Tabla de anexos con columna 'Asociar' (documentos de la persona en otros contratos).
        Se lee por el nombre de los encabezados; si no existe devuelve []."""
        return self.page.evaluate("""() => {
            const t = [...document.querySelectorAll('table')].find(t =>
                [...t.querySelectorAll('th')].some(h => h.innerText.includes('Asociar')));
            if (!t) return [];
            const hs = [...t.querySelectorAll('th')].map(h => h.innerText.trim().toLowerCase());
            const i = txt => hs.findIndex(h => h.includes(txt));
            const iTipo = i('tipo'), iArch = i('archivo'), iObs = i('observ');
            if (iTipo < 0) return [];
            return [...t.querySelectorAll('tbody tr')].filter(tr => tr.cells.length > iTipo).map(tr => {
                const c = [...tr.cells].map(x => x.innerText.trim().replace(/\\s+/g, ' '));
                return {tipo: c[iTipo] || '', archivo: iArch >= 0 ? c[iArch] : '', obs: iObs >= 0 ? c[iObs] : ''};
            });
        }""")

    def subir_anexo(self, anio, mes, pdf, observacion, tipo=TIPO_ANEXO_CONTRATO):
        f = self.page.locator('form:has(input[name="registrarAnexo"])')
        f.locator('input[name="valorAnio"]').fill(str(anio))
        f.locator('select[name="valorMes"]').select_option(str(mes))
        f.locator('select[name="valorTipoAnexo"]').select_option(str(tipo))
        f.locator('input[name="archivocarga"]').set_input_files(str(pdf))
        f.locator('textarea[name="valorObservacion"]').fill(observacion)
        if not self._ok_para_guardar(f"subir anexo '{observacion}' ({pdf.stat().st_size/1024:.0f} KB)"):
            return False
        self._guardar(f.locator("[type=submit]").first)
        return True

    # -- detalle de contrato
    def abrir_detalle(self, documento, c):
        self.contratos(documento)
        self._clic_formulario("detalleContrato", c["id"])
        nro = self.page.input_value("#valorNroContrato")
        doc = self.page.input_value("#valorDocumentoEmp")
        if norm_contrato(nro) != norm_contrato(c["nro"]) or doc.strip() != documento:
            raise RuntimeError(f"El detalle abierto no coincide (contrato {nro}, documento {doc})")
        return a_fecha(self.page.input_value("#valorFechaHasta"))

    def cambiar_fecha_fin(self, nueva):
        valor = ddmmaaaa(nueva)
        self.page.evaluate("""(v) => {
            const el = document.querySelector('#valorFechaHasta');
            if (window.jQuery && jQuery(el).datepicker) { try { jQuery(el).datepicker('update', v); } catch (e) {} }
            el.value = v;
            el.dispatchEvent(new Event('input', {bubbles: true}));
            el.dispatchEvent(new Event('change', {bubbles: true}));
        }""", valor)
        if self.page.input_value("#valorFechaHasta") != valor:
            raise RuntimeError("No se pudo escribir la fecha en el formulario")
        f = self.page.locator('form:has(input[name="guardarRegistroContrato"])')
        if not self._ok_para_guardar(f"cambiar Fecha terminación a {valor}"):
            return False
        self._guardar(f.locator("[type=submit]").first)
        return True

    # -- guardar con confirmación
    def _ok_para_guardar(self, que):
        if not self.confirmar:
            return True
        r = input(f"\n>>> Revisa la ventana. ¿Guardar ({que})? [Enter = sí / n = no]: ").strip().lower()
        return r == ""

    def _guardar(self, boton):
        self.ultimo_dialogo = None
        try:
            with self.page.expect_navigation(timeout=30000):
                boton.click()
        except Exception:  # noqa: BLE001 - puede que no navegue (p. ej. SweetAlert)
            pass
        self._atender_sweetalert()

    def _atender_sweetalert(self):
        pop = self.page.locator(".swal2-popup")
        try:
            pop.wait_for(state="visible", timeout=3000)
        except Exception:  # noqa: BLE001
            return
        texto = " ".join(pop.inner_text().split())
        log(f"   ventana del aplicativo: {texto[:200]}")
        # "Información ingresada OK" y similares son solo avisos de éxito: se cierran solos.
        # Otro mensaje (posible error) lo responde la persona si está en modo con confirmación;
        # en todo caso, después de guardar el bot vuelve a abrir la pantalla y verifica.
        exito = re.search(r"\bOK\b|INGRESAD|GUARDAD|EXITO|CORRECTAMENTE|ACTUALIZAD", sin_tildes(texto))
        if self.confirmar and not exito:
            input(">>> El aplicativo mostró una ventana que no es de éxito. Respóndela en el navegador y presiona Enter aquí... ")
        else:
            try:
                with self.page.expect_navigation(timeout=15000):
                    self.page.click(".swal2-confirm")
            except Exception:  # noqa: BLE001 - puede cerrar sin navegar
                pass
        self.page.wait_for_load_state("load")


def ya_anexada(anexos, mes, anio):
    """Busca la prórroga del mes por la Observación (el campo Mes del aplicativo no es confiable)."""
    mes_txt = MESES[mes]
    for a in anexos:
        obs = sin_tildes(a["obs"])
        if sin_tildes(a["tipo"]) != "CONTRATO":
            continue
        if ("PRORROG" in obs or "PORROG" in obs or "OTROSI" in obs) and mes_txt in obs and str(anio) in obs:
            return a
    return None


# ----------------------------------------------------------------------------- reporte

COLORES = {"OK": "C6EFCE", "HECHO": "9BE7A8", "PENDIENTE": "FFEB9C", "FALTA": "FFC7CE", "ERROR": "FF9999",
           "REVISAR": "FFD8A8"}


def guardar_reporte(filas, modo):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte"
    cols = ["Documento", "Nombre", "Contrato Excel", "Contrato TH", "Archivo (Trakio o carpeta)", "Anexo en TH",
            "Fecha TH antes", "Fecha Excel", "Fecha en la prórroga", "Fecha TH después", "Estado", "Detalle"]
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F5597")
    for f in filas:
        ws.append([f.get(k, "") for k in ["documento", "nombre", "contrato", "contrato_th", "trakio", "anexo",
                                          "fecha_antes", "fecha_excel", "fecha_pdf", "fecha_despues", "estado", "detalle"]])
        color = COLORES.get(f["estado"].split()[0], None)
        if color:
            ws.cell(ws.max_row, 11).fill = PatternFill("solid", fgColor=color)
    anchos = [14, 38, 14, 14, 45, 40, 13, 13, 13, 15, 14, 70]
    for i, w in enumerate(anchos, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ruta = AQUI / f"reporte_prorrogas_{modo}_{dt.datetime.now():%Y%m%d_%H%M}.xlsx"
    wb.save(ruta)
    return ruta


# ----------------------------------------------------------------------------- proceso

MES_NUM = {m: i for i, m in enumerate(MESES) if m}
RX_CLAUSULA = re.compile(
    r"PRORROGUESE.{0,200}?CONTRATO.{0,80}?NO\.?\s*(\d+)\s*(?:-|DE)\s*(\d{4}).{0,300}?"
    r"ENTRE\s+EL\s+(\d{1,2})\s+DE\s+([A-Z]+)\s+DE\s+(\d{4})\s+Y\s+EL\s+(\d{1,2})\s+DE\s+([A-Z]+)\s+DE\s+(\d{4})")


def leer_prorroga(pdf):
    """Lee la cláusula 'PRORRÓGUESE ... Contrato No. X de AAAA ... entre el D de MES de AAAA y el D de MES de AAAA'.
    Devuelve {tipo: 'ok'|'escaneado'|'no_es_prorroga'|'ilegible', contrato, inicio, fin}."""
    try:
        from pypdf import PdfReader
        texto = " ".join((pg.extract_text() or "") for pg in PdfReader(str(pdf)).pages[:5])
    except Exception as e:  # noqa: BLE001
        return {"tipo": "ilegible", "motivo": str(e)[:80]}
    t = " ".join(sin_tildes(texto).split())
    if len(t) < 50:
        return {"tipo": "escaneado"}
    m = RX_CLAUSULA.search(t)
    if not m:
        return {"tipo": "no_es_prorroga"}
    try:
        inicio = dt.date(int(m.group(5)), MES_NUM[m.group(4)], int(m.group(3)))
        fin = dt.date(int(m.group(8)), MES_NUM[m.group(7)], int(m.group(6)))
    except (KeyError, ValueError):
        return {"tipo": "ilegible", "motivo": "fechas raras en la cláusula"}
    return {"tipo": "ok", "contrato": f"{m.group(1)}-{m.group(2)}", "inicio": inicio, "fin": fin}


def elegir_prorroga(candidatos, persona, anio, mes, trakio, carpeta, verificado_a_mano, locales=None):
    """Lee los PDF de la persona (de Trakio o, si se dan 'locales', de una carpeta) y devuelve
    (pdf, info, notas, nombre) del que sí es su prórroga del mes."""
    notas, sin_texto, pares = [], [], []
    if locales is not None:
        pares = [(p, p.name) for p in locales]
    else:
        for cand in candidatos:
            if not cand.get("existe", True):
                notas.append(f"{cand['archivo']}: registro sin archivo en el servidor")
                continue
            pdf = trakio.descargar(cand["document_id"], carpeta / f"{persona['documento']}_{cand['archivo']}")
            pares.append((pdf, cand["archivo"]))
    for pdf, nombre in pares:
        info = leer_prorroga(pdf)
        if info["tipo"] == "ok":
            if norm_contrato(info["contrato"]) != norm_contrato(persona["contrato"]):
                notas.append(f"{nombre}: es la prórroga del contrato {info['contrato']}, no del {persona['contrato']}")
            elif (info["fin"].year, info["fin"].month) != (anio, mes):
                notas.append(f"{nombre}: prorroga hasta {ddmmaaaa(info['fin'])}, no es la de {MESES[mes].lower()}")
            else:
                return pdf, info, notas, nombre
        elif info["tipo"] == "no_es_prorroga":
            notas.append(f"{nombre}: no es una prórroga (p. ej. SECOP o planilla)")
        elif info["tipo"] == "escaneado":
            sin_texto.append((pdf, nombre))
            notas.append(f"{nombre}: PDF escaneado, no se puede leer")
        else:
            notas.append(f"{nombre}: no se pudo leer ({info.get('motivo', '')})")
    if verificado_a_mano and len(sin_texto) == 1:
        pdf, nombre = sin_texto[0]
        notas.append(f"{nombre}: aceptado porque lo marcaste como verificado a mano")
        return pdf, {"tipo": "manual", "fin": persona["fecha_final"]}, notas, nombre
    return None, None, notas, None


def procesar(persona, th, trakio_docs, trakio, cfg, aplicar, carpeta, verificados=(), locales=None):
    anio, mes = cfg.getint("proceso", "anio"), cfg.getint("proceso", "mes")
    mes_anexo = cfg.getint("proceso", "mes_anexo", fallback=mes)
    max_bytes = cfg.getint("proceso", "max_bytes", fallback=1_000_000)
    doc = persona["documento"]
    fila = {**persona, "fecha_excel": ddmmaaaa(persona["fecha_final"]), "estado": "", "detalle": ""}
    notas = []

    # 1. Trakio (o la carpeta): LEER cada PDF para quedarse con la prórroga correcta
    trakio_docs = trakio_docs or []
    fuente = "la carpeta" if locales is not None else "Trakio"
    hay_candidatos = bool(locales) if locales is not None else bool(trakio_docs)
    pdf_ok, info, notas_pdf, nombre_ok = elegir_prorroga(trakio_docs, persona, anio, mes, trakio, carpeta,
                                                         doc in verificados, locales)
    if pdf_ok:
        fila["trakio"] = (f"Sí, verificada: {nombre_ok} → hasta {ddmmaaaa(info['fin'])}"
                          if info["tipo"] == "ok" else f"Sí (verificada a mano): {nombre_ok}")
    else:
        fila["trakio"] = "No hay prórroga válida" if hay_candidatos else "No"
    notas.extend(notas_pdf if not pdf_ok else [n for n in notas_pdf if "aceptado" in n])

    # 2. contrato
    lista = th.contratos(doc)
    c = th.elegir_contrato(lista, doc, persona["contrato"])
    if not c:
        encontrados = ", ".join(x["nro"] for x in lista if x["documento_fila"] == doc) or "ninguno"
        fila.update(estado="REVISAR", detalle=f"No encontré el contrato {persona['contrato']} en TH (tiene: {encontrados})")
        return fila
    fila["contrato_th"] = c["nro"]

    # 3. anexo
    th.abrir_anexos(doc, c)
    previo = ya_anexada(th.leer_anexos(), mes, anio)
    anexo_listo = False
    if previo:
        anexo_listo = "no encontrado" not in previo["archivo"].lower()
        fila["anexo"] = f"Ya estaba (Id {previo['id']}): {previo['obs'][:60]}"
        if not anexo_listo:
            notas.append("el anexo que ya estaba dice 'Archivo no encontrado' en el servidor")
    elif not pdf_ok:
        if not hay_candidatos:
            fila["anexo"] = f"FALTA: no está en TH ni en {fuente}"
        else:
            fila["anexo"] = f"REVISAR PDF: {fuente} no tiene una prórroga legible de este contrato y mes"
    else:
        observacion = f"PRORROGA_CPS_{c['nro'].replace('-', '_')}_{MESES[mes]} {anio}"
        pdf = pdf_ok
        listo = ajustar_peso(pdf, max_bytes, carpeta)
        if not listo:
            fila["anexo"] = f"PESADO: el PDF de Trakio pesa {pdf.stat().st_size/1024:.0f} KB (máx {max_bytes/1024:.0f} KB)"
            notas.append(f"comprimir a mano: {pdf.name}")
        elif not aplicar:
            fila["anexo"] = f"PENDIENTE: subir '{observacion}' ({listo.stat().st_size/1024:.0f} KB)"
        else:
            if th.subir_anexo(anio, mes_anexo, listo, observacion):
                th.abrir_anexos(doc, c)  # recargar y verificar
                # El aplicativo cambia algunos caracteres al guardar (p. ej. '-' por '*'): comparar normalizado
                nuevo = next((a for a in th.leer_anexos() if norm_obs(a["obs"]) == norm_obs(observacion)), None)
                if nuevo and "no encontrado" not in nuevo["archivo"].lower():
                    fila["anexo"] = f"SUBIDO (Id {nuevo['id']}): {observacion}"
                    anexo_listo = True
                elif nuevo:
                    fila["anexo"] = f"ERROR: quedó el registro Id {nuevo['id']} pero sin archivo en el servidor"
                else:
                    fila["anexo"] = "ERROR: guardé pero no aparece en la tabla de anexos"
            else:
                fila["anexo"] = "Saltado por ti"

    # 4. fecha de terminación
    antes = th.abrir_detalle(doc, c)
    # La fecha que manda es la de la prórroga (el PDF ya se verificó: contrato y mes correctos).
    # El Excel solo se usa si no hay PDF legible, y para un PDF escaneado verificado a mano solo si
    # la fecha del Excel cae en el mes que se procesa (si no, el Excel está desactualizado).
    fecha_pdf = info["fin"] if info and info["tipo"] == "ok" else None
    excel = persona["fecha_final"]
    if fecha_pdf:
        meta = fecha_pdf
        if excel and excel != fecha_pdf:
            notas.append(f"el Excel dice {ddmmaaaa(excel)}, uso la fecha de la prórroga {ddmmaaaa(fecha_pdf)}")
    elif info and info["tipo"] == "manual":
        meta = excel if excel and (excel.year, excel.month) == (anio, mes) else None
        if not meta:
            notas.append(f"PDF escaneado: el Excel dice {ddmmaaaa(excel) or 'nada'}, que no es de "
                         f"{MESES[mes].lower()}; pon la FECHA FINAL correcta en el Excel o cámbiala a mano")
    else:
        meta = excel
    fila["fecha_antes"] = ddmmaaaa(antes)
    fila["fecha_despues"] = ddmmaaaa(antes)
    fila["fecha_pdf"] = ddmmaaaa(fecha_pdf)
    cambio_fecha = None
    if not meta:
        if not (info and info["tipo"] == "manual"):
            notas.append("no hay fecha final (ni en la prórroga ni en el Excel)")
        cambio_fecha = "revisar"
    elif antes == meta:
        cambio_fecha = "igual"
    elif antes and antes > meta:
        notas.append(f"TH tiene una fecha POSTERIOR ({ddmmaaaa(antes)}) a la nueva ({ddmmaaaa(meta)}): no la toco")
        cambio_fecha = "revisar"
    elif not anexo_listo and not (not aplicar and fila["anexo"].startswith("PENDIENTE")):  # noqa: E501
        notas.append("no cambio la fecha porque la prórroga no está anexada")
        cambio_fecha = "bloqueada"
    elif not aplicar:
        fila["fecha_despues"] = f"→ {ddmmaaaa(meta)}"
        cambio_fecha = "pendiente"
    else:
        if th.cambiar_fecha_fin(meta):
            despues = th.abrir_detalle(doc, c)
            fila["fecha_despues"] = ddmmaaaa(despues)
            cambio_fecha = "hecho" if despues == meta else "error"
        else:
            cambio_fecha = "saltada"

    # 5. estado final
    anexo = fila.get("anexo", "")
    if anexo.startswith("ERROR") or cambio_fecha == "error":
        estado = "ERROR"
    elif anexo.startswith("FALTA"):
        estado = "FALTA prórroga"
    elif anexo.startswith(("PESADO", "REVISAR")) or cambio_fecha == "revisar" or (previo and not anexo_listo):
        estado = "REVISAR"
    elif anexo.startswith("PENDIENTE") or cambio_fecha == "pendiente":
        estado = "PENDIENTE"
    elif anexo.startswith("SUBIDO") or cambio_fecha == "hecho":
        estado = "HECHO"
    elif anexo.startswith("Ya estaba") and cambio_fecha == "igual":
        estado = "OK al día"
    else:
        estado = "REVISAR"
    fila["estado"] = estado
    fila["detalle"] = "; ".join(notas)
    return fila


def clave_contrato(nro):
    """'CPS-04342-2026' -> (4342, '2026'), para comparar con lo que trae el nombre de un archivo."""
    m = re.search(r"(\d{1,5})\s*[-_ ]\s*(\d{4})", norm_contrato(nro))
    return (int(m.group(1)), m.group(2)) if m else None


def asignar_archivos(carpeta, por, personas):
    """Reparte los PDF de la carpeta (y sus subcarpetas) entre las personas de la hoja.
    por='documento': el nombre del archivo o de su subcarpeta trae la cédula (65781935.pdf).
    por='contrato' : trae el número de contrato (4342-2026.pdf, CPS_4342_2026.pdf).
    Devuelve ({documento: [rutas]}, [(ruta, motivo)] de los que no se pudieron asignar)."""
    carpeta = Path(carpeta)
    if not carpeta.is_dir():
        sys.exit(f"No encuentro la carpeta {carpeta}")
    archivos = sorted(p for p in carpeta.rglob("*")
                      if p.is_file() and p.suffix.lower() == ".pdf" and not p.stem.endswith("_comprimido"))
    asignados, sobrantes = {}, []
    for a in archivos:
        texto = str(a.relative_to(carpeta))
        if por == "documento":
            numeros = set(re.findall(r"(?<!\d)\d{5,12}(?!\d)", texto))
            duenos = [p for p in personas if p["documento"] in numeros]
        else:
            pares = {(int(n), y) for n, y in re.findall(r"(?<!\d)(\d{1,5})\s*[-_ ]\s*(\d{4})(?!\d)", texto)}
            duenos = [p for p in personas if clave_contrato(p["contrato"]) in pares]
        if len(duenos) == 1:
            asignados.setdefault(duenos[0]["documento"], []).append(a)
        else:
            sobrantes.append((a, "no coincide con nadie de la hoja" if not duenos
                              else "coincide con varias filas de la hoja"))
    return asignados, sobrantes


def procesar_anexo(persona, th, archivos, cfg, aplicar, carpeta, tipo, tipo_nombre, prefijo):
    """Sube un documento que no es prórroga (contrato inicial u otro tipo de anexo). No toca fechas."""
    anio = cfg.getint("proceso", "anio")
    mes_anexo = cfg.getint("proceso", "mes_anexo", fallback=cfg.getint("proceso", "mes"))
    max_bytes = cfg.getint("proceso", "max_bytes", fallback=1_000_000)
    doc = persona["documento"]
    fila = {**persona, "fecha_excel": ddmmaaaa(persona["fecha_final"]), "estado": "", "detalle": "",
            "trakio": ", ".join(a.name for a in archivos)}
    if len(archivos) != 1:
        fila.update(estado="REVISAR", detalle="hay varios archivos para esta persona: deja uno solo por tipo")
        return fila
    pdf = archivos[0]

    lista = th.contratos(doc)
    c = th.elegir_contrato(lista, doc, persona["contrato"])
    if not c:
        encontrados = ", ".join(x["nro"] for x in lista if x["documento_fila"] == doc) or "ninguno"
        fila.update(estado="REVISAR", detalle=f"No encontré el contrato {persona['contrato']} en TH (tiene: {encontrados})")
        return fila
    fila["contrato_th"] = c["nro"]

    th.abrir_anexos(doc, c)
    if tipo == "contrato":
        valor, texto_tipo = TIPO_ANEXO_CONTRATO, "Contrato"
    else:
        valor, texto_tipo = th.valor_tipo(tipo_nombre)
    observacion = f"{prefijo}_CPS_{c['nro'].replace('-', '_')}"
    anexos = th.leer_anexos()

    igual = next((a for a in anexos if norm_obs(a["obs"]) == norm_obs(observacion)), None)
    if igual:
        sin_archivo = "no encontrado" in igual["archivo"].lower()
        fila.update(anexo=f"Ya estaba (Id {igual['id']}): {igual['obs'][:60]}",
                    estado="REVISAR" if sin_archivo else "OK al día",
                    detalle="el anexo que ya estaba dice 'Archivo no encontrado' en el servidor" if sin_archivo else "")
        return fila
    if tipo == "contrato":
        previo = next((a for a in anexos if sin_tildes(a["tipo"]) == "CONTRATO"
                       and not re.search(r"PRORROG|PORROG|OTROSI|ADICION", sin_tildes(a["obs"]))), None)
        if previo:
            fila.update(anexo=f"Parece que ya está (Id {previo['id']}): {previo['obs'][:60]}", estado="REVISAR",
                        detalle="ya hay un anexo tipo Contrato que no es prórroga: revisa antes de subir otro")
            return fila

    listo = ajustar_peso(pdf, max_bytes, carpeta)
    if not listo:
        fila.update(anexo=f"PESADO: {pdf.stat().st_size/1024:.0f} KB (máx {max_bytes/1024:.0f} KB)",
                    estado="REVISAR", detalle=f"comprimir a mano: {pdf}")
        return fila
    if not aplicar:
        fila.update(anexo=f"PENDIENTE: subir '{observacion}' como {texto_tipo} ({listo.stat().st_size/1024:.0f} KB)",
                    estado="PENDIENTE")
        return fila
    if not th.subir_anexo(anio, mes_anexo, listo, observacion, valor):
        fila.update(anexo="Saltado por ti", estado="REVISAR")
        return fila
    th.abrir_anexos(doc, c)  # recargar y verificar
    nuevo = next((a for a in th.leer_anexos() if norm_obs(a["obs"]) == norm_obs(observacion)), None)
    if nuevo and "no encontrado" not in nuevo["archivo"].lower():
        fila.update(anexo=f"SUBIDO (Id {nuevo['id']}): {observacion} [{texto_tipo}]", estado="HECHO")
    elif nuevo:
        fila.update(anexo=f"ERROR: quedó el registro Id {nuevo['id']} pero sin archivo en el servidor", estado="ERROR")
    else:
        fila.update(anexo="ERROR: guardé pero no aparece en la tabla de anexos", estado="ERROR")
    return fila


# ----------------------------------------------------------------------------- verificar documentos completos

PRORROGA_COL = "Prórroga del mes"
CONTRATO_COL = "Contrato inicial"


def clave_tipo(texto):
    """'Registros profesionales (Tarjeta ...)' -> 'REGISTROS PROFESIONALES' (las dos primeras palabras)."""
    return " ".join(re.sub(r"[^A-Z ]", " ", sin_tildes(texto)).split()[:2])


def etiqueta_tipo(texto):
    """Nombre corto para la columna del reporte: 'Registros profesionales (Tarjeta ...)' -> 'Registros profesionales'."""
    return texto.split("(")[0].strip() or texto


def es_prorroga(obs):
    return bool(re.search(r"PRORROG|PORROG|OTROSI|ADICION", sin_tildes(obs)))


def auditar(persona, th, tipos, anio, mes):
    """Revisa (sin guardar nada) qué documentos tiene el contrato de la persona en TH.
    Para 'Contrato' separa el contrato inicial de la prórroga del mes."""
    doc = persona["documento"]
    fila = {**persona, "docs": {}, "faltan": [], "estado": "", "detalle": ""}
    lista = th.contratos(doc)
    c = th.elegir_contrato(lista, doc, persona["contrato"])
    if not c:
        encontrados = ", ".join(x["nro"] for x in lista if x["documento_fila"] == doc) or "ninguno"
        fila.update(estado="REVISAR", detalle=f"No encontré el contrato {persona['contrato']} en TH (tiene: {encontrados})")
        return fila
    fila["contrato_th"] = c["nro"]
    th.abrir_anexos(doc, c)
    propios, otros = th.leer_anexos(), th.leer_anexos_otros()

    def estado_de(anexos_propios, anexos_otros):
        buenos = [a for a in anexos_propios if "no encontrado" not in a["archivo"].lower()]
        if buenos:
            return "✔"
        if anexos_propios:
            return "✘ sin archivo en el servidor"
        if [a for a in anexos_otros if "no encontrado" not in a["archivo"].lower()]:
            return "✘ está en otro contrato (asociar)"
        return "✘ falta"

    for t in tipos:
        k = clave_tipo(t)
        mios = [a for a in propios if clave_tipo(a["tipo"]) == k]
        ajenos = [a for a in otros if clave_tipo(a["tipo"]) == k]
        if k == "CONTRATO":
            fila["docs"][CONTRATO_COL] = estado_de([a for a in mios if not es_prorroga(a["obs"])],
                                                   [a for a in ajenos if not es_prorroga(a["obs"])])
            fila["docs"][PRORROGA_COL] = "✔" if ya_anexada(propios, mes, anio) else "✘ falta"
        else:
            fila["docs"][etiqueta_tipo(t)] = estado_de(mios, ajenos)
    fila["faltan"] = [n for n, v in fila["docs"].items() if v.startswith("✘")]
    fila["estado"] = "COMPLETO" if not fila["faltan"] else "INCOMPLETO"
    return fila


def guardar_reporte_documentos(filas, columnas_docs, mes, anio):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Documentos"
    cols = ["Documento", "Nombre", "Contrato", *columnas_docs, "Le falta", "Estado", "Detalle"]
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F5597")
    verde, rojo, naranja = (PatternFill("solid", fgColor=x) for x in ("C6EFCE", "FFC7CE", "FFD8A8"))
    for f in filas:
        valores = [f["documento"], f["nombre"], f.get("contrato_th") or f["contrato"],
                   *[f["docs"].get(n, "") for n in columnas_docs], ", ".join(f["faltan"]), f["estado"], f["detalle"]]
        ws.append(valores)
        r = ws.max_row
        for j, n in enumerate(columnas_docs, start=4):
            v = f["docs"].get(n, "")
            if v:
                ws.cell(r, j).fill = verde if v == "✔" else (naranja if "asociar" in v or "servidor" in v else rojo)
        ws.cell(r, len(cols) - 1).fill = verde if f["estado"] == "COMPLETO" else (rojo if f["estado"] == "INCOMPLETO" else naranja)
    anchos = [14, 38, 14, *[18] * len(columnas_docs), 45, 13, 60]
    for i, w in enumerate(anchos, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "D2"

    res = wb.create_sheet("Resumen")
    res.append([f"Documentos — {MESES[mes].capitalize()} {anio}", ""])
    res["A1"].font = Font(bold=True, size=13)
    res.append(["Personas revisadas", len(filas)])
    res.append(["Completas", sum(f["estado"] == "COMPLETO" for f in filas)])
    res.append(["Incompletas", sum(f["estado"] == "INCOMPLETO" for f in filas)])
    res.append(["Para revisar (contrato no encontrado)", sum(f["estado"] == "REVISAR" for f in filas)])
    res.append([])
    res.append(["Documento", "Personas a las que les falta"])
    for c in res[res.max_row]:
        c.font = Font(bold=True)
    for n in columnas_docs:
        res.append([n, sum(n in f["faltan"] for f in filas)])
    res.column_dimensions["A"].width = 60
    res.column_dimensions["B"].width = 30
    ruta = AQUI / f"reporte_documentos_{dt.datetime.now():%Y%m%d_%H%M}.xlsx"
    wb.save(ruta)
    return ruta


def conectar_chrome_bot(pw, cdp, url_th):
    """Se conecta al Chrome bot (puerto de depuración). Si no está abierto, lo abre y espera."""
    try:
        return pw.chromium.connect_over_cdp(cdp)
    except Exception:  # noqa: BLE001
        pass
    import subprocess
    puerto = re.search(r":(\d+)", cdp.split("//")[-1]).group(1)
    candidatos = [r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                  r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                  os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe")]
    chrome = next((c for c in candidatos if Path(c).exists()), None)
    if not chrome:
        sys.exit("No encontré chrome.exe. Abre abrir_chrome_bot.bat y vuelve a intentar.")
    # El mismo perfil que usa abrir_chrome_bot.bat
    perfil = Path(r"D:\Perfil\ChromeBot") if Path(r"D:\Perfil\ChromeBot").exists() else AQUI / "perfil_chrome_bot"
    log(f"El Chrome bot no estaba abierto: lo abro (perfil {perfil}).")
    subprocess.Popen([chrome, f"--remote-debugging-port={puerto}", f"--user-data-dir={perfil}",
                      f"{url_th.rstrip('/')}/contratos/contratos"])
    for _ in range(30):
        time.sleep(1)
        try:
            return pw.chromium.connect_over_cdp(cdp)
        except Exception:  # noqa: BLE001
            pass
    sys.exit(f"Abrí el Chrome bot pero no responde en {cdp}. Cierra TODAS sus ventanas y vuelve a intentar.")


def main():
    ap = argparse.ArgumentParser(description="Bot de prórrogas Talento Humano")
    ap.add_argument("--aplicar", action="store_true", help="guarda en el aplicativo (sin esto solo revisa)")
    ap.add_argument("--solo", help="procesar solo este documento")
    ap.add_argument("--confirmar", action="store_true", help="pedir Enter antes de cada Guardar (paso a paso)")
    ap.add_argument("--sin-confirmar", action="store_true", help=argparse.SUPPRESS)  # ya es lo normal; se acepta por compatibilidad
    ap.add_argument("--verificado", action="append", default=[],
                    help="documento cuyo PDF escaneado ya revisaste a mano (se puede repetir)")
    ap.add_argument("--carpeta", help="tomar los PDF de esta carpeta en vez de Trakio")
    ap.add_argument("--por", choices=["documento", "contrato"], default="documento",
                    help="cómo se reconoce cada archivo de la carpeta: por cédula o por número de contrato")
    ap.add_argument("--tipo", choices=["prorroga", "contrato", "otro"], default="prorroga",
                    help="prorroga (anexo del mes + fecha), contrato (contrato inicial) u otro tipo de anexo")
    ap.add_argument("--tipo-nombre", help="con --tipo otro: nombre del tipo de anexo como sale en el aplicativo")
    ap.add_argument("--observacion", help="con --tipo contrato/otro: inicio de la Observación (p. ej. RUT)")
    ap.add_argument("--listar-tipos", action="store_true", help="muestra los tipos de anexo del aplicativo y sale")
    ap.add_argument("--auditar", action="store_true",
                    help="verifica (sin guardar) qué documentos le faltan a cada persona en TH")
    ap.add_argument("--sin-prorroga", action="store_true", help="con --auditar: no exigir la prórroga del mes")
    ap.add_argument("--horas", metavar="PLANTILLA", help="carga las horas de la plantilla de horas (ver horas.py)")
    args = ap.parse_args()

    import importlib.util
    if importlib.util.find_spec("pypdf") is None:
        sys.exit("Falta la librería para leer los PDF. Instálala con:  pip install pypdf")
    if args.auditar:
        args.aplicar = False  # verificar nunca guarda nada
    if args.tipo != "prorroga" and not args.carpeta and not args.listar_tipos:
        sys.exit("Trakio solo tiene prórrogas: para contrato u otros documentos escoge una carpeta (--carpeta).")
    if args.tipo == "otro" and not args.tipo_nombre and not args.listar_tipos:
        sys.exit("Con --tipo otro hay que decir el tipo de anexo con --tipo-nombre (usa --listar-tipos para verlos).")
    prefijo = sin_tildes(args.observacion or ("CONTRATO" if args.tipo == "contrato" else args.tipo_nombre or "")).strip()
    prefijo = re.sub(r"\s+", "_", prefijo)

    cfg = cargar_config()
    modo = "aplicar" if args.aplicar else "revisar"
    if args.horas:
        if not Path(args.horas).exists():
            sys.exit(f"No encuentro la plantilla de horas: {args.horas}")
        import horas
        try:  # si escogieron el Excel de horas en vez de la plantilla, se genera la plantilla aquí
            args.horas = str(horas.preparar(args.horas, cfg.getint("proceso", "anio"), cfg.getint("proceso", "mes")))
            horas.leer_plantilla(args.horas)
        except (ValueError, StopIteration, KeyError) as e:
            sys.exit(f"No puedo usar ese archivo de horas: {e}\n"
                     "Use 'Generar plantilla' en la ventana de horas y escoja esa plantilla.")
        personas = [{"documento": "horas"}]  # las personas salen de la plantilla de horas
        args.solo_horas, args.solo = args.solo, None
    else:
        personas = leer_personas(cfg.get("excel", "ruta"), cfg.get("excel", "hoja"))
    if args.solo:
        personas = [p for p in personas if p["documento"] == args.solo]
        if not personas:
            sys.exit(f"El documento {args.solo} no está en la hoja {cfg.get('excel', 'hoja')}")

    carpeta = AQUI / "pdfs_descargados"
    carpeta.mkdir(exist_ok=True)
    filas = []

    locales, trakio, en_trakio = None, None, {}
    if args.horas:
        pass  # no necesita Trakio ni carpeta
    elif args.listar_tipos:
        personas = personas[:1]
    elif args.auditar:
        pass  # solo mira Talento Humano: no necesita Trakio ni carpeta
    elif args.carpeta:
        locales, sobrantes = asignar_archivos(args.carpeta, args.por, personas)
        for ruta, motivo in sobrantes:
            filas.append({"documento": "", "nombre": "", "contrato": "", "trakio": str(ruta),
                          "estado": "REVISAR", "detalle": f"archivo sin asignar: {motivo}"})
            log(f"Archivo sin asignar ({motivo}): {ruta}")
        personas = [p for p in personas if p["documento"] in locales]
        log(f"Carpeta {args.carpeta}: {sum(map(len, locales.values()))} archivo(s) para "
            f"{len(personas)} persona(s) de la hoja (reconocidos por {args.por}).")
    else:
        trakio = Trakio(cfg.get("trakio", "url"), cfg.get("trakio", "token"))
        en_trakio = trakio.prorrogas(cfg.getint("proceso", "anio"), cfg.getint("proceso", "mes"),
                                     [p["documento"] for p in personas])
        log(f"Trakio: {len(en_trakio)} persona(s) con prórroga de {MESES[cfg.getint('proceso', 'mes')]}.")

    que = {"prorroga": "prórrogas", "contrato": "contrato inicial", "otro": f"tipo '{args.tipo_nombre}'"}[args.tipo]
    if args.auditar:
        que = "VERIFICAR DOCUMENTOS (no guarda nada)"
    if not args.horas:
        log(f"===== Inicio modo {modo.upper()} — {que} — {len(personas)} persona(s) =====")
    if not personas:
        if filas:
            log(f"Reporte: {guardar_reporte(filas, modo)}")
        sys.exit("No hay nadie para procesar.")
    with sync_playwright() as pw:
        cdp = cfg.get("navegador", "cdp", fallback="").strip()
        if cdp:
            # Usa el Chrome que ya está abierto (iniciado con --remote-debugging-port). No lo cierra al final.
            navegador = conectar_chrome_bot(pw, cdp, cfg.get("talento_humano", "url"))
            ctx = navegador.contexts[0]
            page = ctx.new_page()
            cerrar = page.close
        else:
            ctx = pw.chromium.launch_persistent_context(
                str(AQUI / "perfil_navegador"), headless=bool(os.environ.get("BOT_HEADLESS")),
                channel=cfg.get("navegador", "canal", fallback="chrome") or None, slow_mo=150)
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            cerrar = ctx.close
        th = TalentoHumano(page, cfg.get("talento_humano", "url"), confirmar=args.aplicar and args.confirmar)
        th.asegurar_sesion()
        if args.horas:
            import horas
            try:
                horas.ejecutar(th, args.horas, args.aplicar, args.solo_horas, page,
                               cfg.getint("proceso", "anio"), cfg.getint("proceso", "mes"))
            finally:
                cerrar()
            return
        if args.listar_tipos:
            try:
                p = personas[0]
                c = th.elegir_contrato(th.contratos(p["documento"]), p["documento"], p["contrato"])
                if not c:
                    sys.exit(f"No pude abrir el contrato de {p['documento']} para ver los tipos de anexo.")
                th.abrir_anexos(p["documento"], c)
                print("\nTipos de anexo del aplicativo (escribe el nombre tal cual en 'Otro'):")
                for t in th.tipos_anexo():
                    print(f"   - {t['texto']}")
            finally:
                cerrar()
            return
        if args.auditar:
            anio, mes = cfg.getint("proceso", "anio"), cfg.getint("proceso", "mes")
            tipos, columnas, res = None, [], []
            try:
                for i, p in enumerate(personas, 1):
                    log(f"({i}/{len(personas)}) {p['documento']} {p['nombre']} — contrato {p['contrato']}")
                    try:
                        if tipos is None:  # los tipos se leen del formulario del primer contrato que abra
                            c = th.elegir_contrato(th.contratos(p["documento"]), p["documento"], p["contrato"])
                            if c:
                                th.abrir_anexos(p["documento"], c)
                                tipos = [t["texto"] for t in th.tipos_anexo()]
                                for t in tipos:
                                    if clave_tipo(t) == "CONTRATO":
                                        columnas += [CONTRATO_COL] + ([] if args.sin_prorroga else [PRORROGA_COL])
                                    else:
                                        columnas.append(etiqueta_tipo(t))
                                log(f"Documentos que se exigen: {', '.join(columnas)}")
                        fila = auditar(p, th, tipos or [], anio, mes)
                        if args.sin_prorroga:
                            fila["docs"].pop(PRORROGA_COL, None)
                            fila["faltan"] = [n for n in fila["faltan"] if n != PRORROGA_COL]
                            if fila["estado"] == "INCOMPLETO" and not fila["faltan"]:
                                fila["estado"] = "COMPLETO"
                    except Exception as e:  # noqa: BLE001
                        fila = {**p, "docs": {}, "faltan": [], "estado": "REVISAR", "detalle": f"error: {str(e)[:250]}"}
                        page.screenshot(path=str(AQUI / f"error_{p['documento']}.png"))
                    log(f"   → {fila['estado']}" + (f" | le falta: {', '.join(fila['faltan'])}" if fila["faltan"] else "")
                        + (f" | {fila['detalle']}" if fila["detalle"] else ""))
                    res.append(fila)
            finally:
                ruta = guardar_reporte_documentos(res, columnas, mes, anio)
                completos = sum(f["estado"] == "COMPLETO" for f in res)
                log(f"Completos: {completos} de {len(res)}. Reporte: {ruta}")
                cerrar()
            return
        try:
            for i, p in enumerate(personas, 1):
                log(f"({i}/{len(personas)}) {p['documento']} {p['nombre']} — contrato {p['contrato']}")
                try:
                    if args.tipo == "prorroga":
                        fila = procesar(p, th, en_trakio.get(p["documento"]), trakio, cfg, args.aplicar, carpeta,
                                        args.verificado, locales.get(p["documento"], []) if locales is not None else None)
                    else:
                        fila = procesar_anexo(p, th, locales.get(p["documento"], []), cfg, args.aplicar, carpeta,
                                              args.tipo, args.tipo_nombre, prefijo)
                except Exception as e:  # noqa: BLE001
                    fila = {**p, "fecha_excel": ddmmaaaa(p["fecha_final"]), "estado": "ERROR", "detalle": str(e)[:300]}
                    page.screenshot(path=str(AQUI / f"error_{p['documento']}.png"))
                log(f"   → {fila['estado']} | anexo: {fila.get('anexo', '')} | fecha: "
                    f"{fila.get('fecha_antes', '')} {fila.get('fecha_despues', '')} | {fila.get('detalle', '')}")
                filas.append(fila)
        finally:
            ruta = guardar_reporte(filas, modo)
            log(f"Reporte: {ruta}")
            cerrar()


if __name__ == "__main__":
    main()
