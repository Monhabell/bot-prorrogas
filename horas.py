"""
Cargue de horas en Talento Humano (pantalla "Horas contrato").

1. generar_plantilla(): crea un Excel sencillo desde la hoja del mes del Excel de Talento Humano
   (cédula, nombre, contrato, horas base, adicionales, total, novedad y observación ya calculadas).
2. El usuario revisa la plantilla.
3. ejecutar(): para cada fila abre las horas del contrato en TH y registra el mes.
   - Proceso, Acción, Entorno, Nivel, Zona, Localidad y Perfil: si la plantilla los deja vacíos,
     se copian del último mes registrado en TH (se abre ese registro solo para leerlo).
   - Si el mes ya está registrado, no lo vuelve a cargar.
   - Después de guardar, vuelve a abrir la pantalla y verifica que quedó con esas horas.
"""

import datetime as dt
import re
import time
from pathlib import Path

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

from bot_prorrogas import (AQUI, MESES, analizar_excel, log, norm_contrato, sin_tildes)

NOVEDADES = ["Sin novedad", "pago horas adicionales", "Nuevo ingreso", "Cambio de entorno/proceso", "Incapacidad",
             "Licencia de maternidad", "Retiro", "Suspensión contrato", "Terminación del contrato", "Vacaciones"]

# Campo de la plantilla -> (select del formulario, encabezado de la plantilla)
CAMPOS = [
    ("proceso", "valorProceso0", "PROCESO"),
    ("accion", "valorProducto0", "ACCION"),
    ("entorno", "valorEntorno0", "ENTORNO"),
    ("nivel", "valorNivelOperacion0", "NIVEL"),
    ("zona", "valorZonaOperacion0", "ZONA"),
    ("localidad", "valorLocalidad0", "LOCALIDAD"),
    ("perfil", "valorPerfil0", "PERFIL"),
]
ENCABEZADOS = ["CEDULA", "NOMBRE", "CONTRATO", "AÑO", "MES", "HORAS BASE", "ADICIONALES", "NRO HORAS",
               "NOVEDAD", "OBSERVACIONES"] + [c[2] for c in CAMPOS]


def _t(texto):
    """Texto comparable: sin tildes, mayúsculas, espacios simples."""
    return re.sub(r"\s+", " ", sin_tildes(texto)).strip()


def _num(v):
    try:
        return float(str(v).replace(",", ".")) if v not in (None, "") else 0.0
    except ValueError:
        return 0.0


def _fmt_horas(h):
    return str(int(h)) if float(h).is_integer() else str(h)


# ----------------------------------------------------------------------------- plantilla

def generar_plantilla(ruta_excel, hoja, anio, mes, salida):
    """Crea la plantilla de horas a partir de la hoja del mes del Excel de Talento Humano."""
    info = analizar_excel(ruta_excel, hoja)
    wb = openpyxl.load_workbook(ruta_excel, read_only=True, data_only=True)
    filas = list(wb[hoja].iter_rows(values_only=True))
    wb.close()
    enc = [_t(c) if c is not None else "" for c in filas[info["fila_encabezado"] - 1]]
    mes_txt = MESES[mes]

    def col(prefijo):
        for i, h in enumerate(enc):
            if h.startswith(prefijo) and (mes_txt in h or prefijo == "HORAS"):
                return i
        return None

    c_doc = enc.index(next(h for h in enc if h in ("CEDULA", "DOCUMENTO", "CC", "IDENTIFICACION")))
    c_add, c_hor, c_tot = col("ADICIONALES"), col(f"HORAS {mes_txt}"), col(f"TOTAL MASIVAS {mes_txt}")
    if c_hor is None and c_tot is None:
        raise ValueError(f"La hoja '{hoja}' no tiene columnas de horas de {mes_txt} "
                         f"('HORAS {mes_txt}' o 'total masivas {mes_txt}'). ¿Es el mes correcto?")
    por_doc = {}
    for f in filas[info["fila_encabezado"]:]:
        doc = str(f[c_doc] or "").strip().split(".")[0]
        if doc:
            por_doc[doc] = f

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"HORAS {mes_txt} {anio}"[:31]
    ws.append(ENCABEZADOS)
    azul, gris = PatternFill("solid", fgColor="2F5597"), PatternFill("solid", fgColor="7F7F7F")
    for i, c in enumerate(ws[1], start=1):
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = azul if i <= 10 else gris
    for p in info["personas"]:
        f = por_doc.get(p["documento"], ())
        val = lambda i: f[i] if i is not None and i < len(f) else None  # noqa: E731
        base, add = _num(val(c_hor)), _num(val(c_add))
        total = _num(val(c_tot)) or base + add
        if add:
            novedad, obs = "pago horas adicionales", f"pago de {_fmt_horas(add)} horas adicionales por ausencia de perfil"
        else:
            novedad, obs = "Sin novedad", "Sin novedad"
        ws.append([p["documento"], p["nombre"], p["contrato"], anio, mes_txt.capitalize(),
                   base or None, add or None, total or None, novedad, obs] + [None] * len(CAMPOS))
    for col_l, ancho in zip("ABCDEFGHIJKLMNOPQ", (14, 36, 13, 7, 11, 11, 12, 11, 24, 50, 30, 40, 16, 11, 10, 16, 36)):
        ws.column_dimensions[col_l].width = ancho
    for fila in range(2, ws.max_row + 1):
        ws.cell(fila, 1).number_format = "@"
    dv = DataValidation(type="list", formula1='"' + ",".join(NOVEDADES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"I2:I{max(ws.max_row, 2) + 200}")
    ws.freeze_panes = "C2"

    inst = wb.create_sheet("INSTRUCCIONES")
    for linea in [
        "Plantilla de horas — cómo llenarla",
        "",
        "Columnas AZULES (obligatorias):",
        "  CEDULA, NOMBRE, CONTRATO: salen del Excel de Talento Humano.",
        "  AÑO y MES: el mes que se va a cargar.",
        "  HORAS BASE y ADICIONALES: solo informativas.",
        "  NRO HORAS: lo que se registra en Talento Humano (normalmente HORAS BASE + ADICIONALES).",
        "  NOVEDAD: escoja de la lista (Sin novedad, pago horas adicionales, Vacaciones, ...).",
        "  OBSERVACIONES: texto libre.",
        "",
        "Columnas GRISES (opcionales): PROCESO, ACCION, ENTORNO, NIVEL, ZONA, LOCALIDAD, PERFIL.",
        "  Si las deja VACÍAS, el bot copia lo que tenía la persona el último mes registrado en Talento Humano.",
        "  Si escribe algo, debe ser el texto como aparece en el aplicativo, o el comienzo. Ej: 'Bachiller / Operativo',",
        "  '6 - Transversal', 'Zonal', 'Urbano', '21. No Aplica'.",
        "  Para una persona nueva (sin meses anteriores) hay que llenarlas.",
        "",
        "Una fila por persona. Para no cargar a alguien, borre su fila.",
        "El bot no carga dos veces el mismo mes: si ya está registrado, lo salta.",
    ]:
        inst.append([linea])
    inst["A1"].font = Font(bold=True, size=13)
    inst.column_dimensions["A"].width = 115
    wb.save(salida)
    return salida, len(info["personas"])


def leer_plantilla(ruta):
    wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    filas = list(ws.iter_rows(values_only=True))
    wb.close()
    enc = [_t(c) if c is not None else "" for c in filas[0]]
    idx = {h: enc.index(_t(h)) for h in ENCABEZADOS if _t(h) in enc}
    faltan = [h for h in ("CEDULA", "CONTRATO", "AÑO", "MES", "NRO HORAS", "NOVEDAD") if h not in idx]
    if faltan:
        raise ValueError(f"A la plantilla le faltan las columnas: {', '.join(faltan)}")
    out = []
    for f in filas[1:]:
        g = lambda h: (f[idx[h]] if h in idx and idx[h] < len(f) else None)  # noqa: E731
        doc = str(g("CEDULA") or "").strip().split(".")[0]
        if not re.fullmatch(r"\d{5,12}", doc):
            continue
        mes_v = g("MES")
        mes = int(mes_v) if str(mes_v).strip().isdigit() else next(
            (i for i, m in enumerate(MESES) if m and m == _t(mes_v)), 0)
        out.append({
            "documento": doc, "nombre": str(g("NOMBRE") or "").strip(), "contrato": str(g("CONTRATO") or "").strip(),
            "anio": int(_num(g("AÑO"))), "mes": mes, "horas": _num(g("NRO HORAS")),
            "novedad": str(g("NOVEDAD") or "").strip(), "observaciones": str(g("OBSERVACIONES") or "").strip(),
            **{campo: str(g(enc_) or "").strip() for campo, _sel, enc_ in CAMPOS},
        })
    return out


# ----------------------------------------------------------------------------- pantalla de horas

def abrir_horas(th, documento, c):
    """Abre 'Horas contrato' del contrato c en modo REGISTRAR (no edición)."""
    th.contratos(documento)
    # Botón <input type="submit" value="Horas"> de la fila del contrato (al lado de Anexos).
    # Los <form> de la tabla están mal anidados: se busca por form.elements (IdContrato + botón "Horas").
    ok = th.page.evaluate("""(id) => {
        document.querySelectorAll('[data-bot-clic]').forEach(e => e.removeAttribute('data-bot-clic'));
        for (const f of document.querySelectorAll('form')) {
            const idc = f.elements.namedItem('IdContrato');
            if (!idc || idc.value !== id) continue;
            const b = [...f.elements].find(e => e.type === 'submit' && /^horas$/i.test((e.value || e.innerText || '').trim()));
            if (b) { b.setAttribute('data-bot-clic', '1'); return true; }
        }
        // Respaldo: el botón "Horas" en la misma fila que el formulario de anexos de ese contrato
        for (const f of document.querySelectorAll('form[action$="contratoAnexo"]')) {
            const idc = f.elements.namedItem('IdContrato');
            if (!idc || idc.value !== id) continue;
            const tr = (f.elements[0] || f).closest('tr') || f.closest('tr');
            const b = tr && tr.querySelector('td[title="#Horas"] input[type=submit], input[type=submit][value="Horas"]');
            if (b) { b.setAttribute('data-bot-clic', '1'); return true; }
        }
        return false;
    }""", c["id"])
    if not ok:
        raise RuntimeError(f"No encontré el botón de Horas para el contrato {c['nro']}")
    with th.page.expect_navigation():
        th.page.click('[data-bot-clic="1"]')
    th.page.wait_for_load_state("load")
    verificar_pantalla(th, documento, c)
    if th.page.evaluate("() => { const e = document.querySelector('input[name=actualizarHora]'); return e ? e.value : ''; }"):
        raise RuntimeError("La pantalla de horas abrió en modo edición, no en registro nuevo")


def verificar_pantalla(th, documento, c):
    texto = " ".join(th.page.inner_text("body").split())
    m = re.search(r"Horas contrato Nro\.?\s*(\S+)\s*\|.*?Documento:\s*(\d+)", texto)
    if not m or norm_contrato(m.group(1)) != norm_contrato(c["nro"]) or m.group(2) != documento:
        raise RuntimeError(f"La pantalla de horas no es la del contrato {c['nro']} / {documento} "
                           f"(dice: {m.group(0)[:80] if m else 'nada'})")


def leer_historial(th):
    """Tabla de horas ya registradas: [{id, anio, mes, horas, novedad, ...}] (por nombre de encabezado)."""
    filas = th.page.evaluate("""() => {
        const t = [...document.querySelectorAll('table')].find(t =>
            [...t.querySelectorAll('th')].some(h => /TiempoEnHoras/i.test(h.innerText)));
        if (!t) return [];
        const hs = [...t.querySelectorAll('th')].map(h => h.innerText.trim());
        return [...t.querySelectorAll('tbody tr')].map(tr => {
            const c = [...tr.cells].map(x => x.innerText.trim().replace(/\\s+/g, ' '));
            const o = {}; hs.forEach((h, i) => o[h] = c[i] || ''); return o;
        });
    }""")
    out = []
    for f in filas:
        if not str(f.get("ID", "")).strip().isdigit():
            continue
        out.append({"id": int(f["ID"]), "anio": int(_num(f.get("Año"))),
                    "mes": next((i for i, m in enumerate(MESES) if m and m == _t(f.get("Mes"))), 0),
                    "horas": _num(f.get("TiempoEnHoras")), "novedad": f.get("Novedad", ""),
                    "perfil": f.get("Perfil/Rol", ""), "zona": f.get("ZonaOperacional", "")})
    return out


def leer_valores_registro(th, documento, c, id_registro):
    """Abre un registro anterior en modo edición SOLO para leer lo que tiene seleccionado (no guarda nada)."""
    ok = th.page.evaluate("""(id) => {
        document.querySelectorAll('[data-bot-clic]').forEach(e => e.removeAttribute('data-bot-clic'));
        for (const f of document.querySelectorAll('form')) {
            const e = f.elements.namedItem('editarHoraRegistro');
            if (e && e.value === String(id)) {
                const b = [...f.elements].find(x => x.type === 'submit' || x.tagName === 'BUTTON')
                          || f.querySelector('button, input[type=submit], a');
                if (b) { b.setAttribute('data-bot-clic', '1'); return true; }
                f.setAttribute('data-bot-clic', 'form'); return true;
            }
        }
        return false;
    }""", id_registro)
    if not ok:
        raise RuntimeError(f"No encontré el botón Editar del registro {id_registro}")
    with th.page.expect_navigation():
        if th.page.locator('[data-bot-clic="1"]').count():
            th.page.click('[data-bot-clic="1"]')
        else:
            th.page.evaluate("() => document.querySelector('[data-bot-clic=form]').submit()")
    th.page.wait_for_load_state("load")
    verificar_pantalla(th, documento, c)
    selects = [s for _c, s, _e in CAMPOS]
    # Acción y Perfil se cargan por AJAX: esperar a que tengan opciones
    try:
        th.page.wait_for_function("""() => ['valorProducto0', 'valorPerfil0'].every(n => {
            const s = document.querySelector(`select[name=${n}]`); return s && s.options.length > 1 && s.selectedIndex > 0; })""",
                                  timeout=15000)
    except Exception:  # noqa: BLE001
        pass
    valores = th.page.evaluate("""(nombres) => {
        const o = {};
        for (const n of nombres) {
            const s = document.querySelector(`select[name=${n}]`);
            o[n] = s && s.selectedIndex > 0 ? s.options[s.selectedIndex].text.trim() : '';
        }
        return o;
    }""", selects)
    return {campo: valores.get(sel, "") for campo, sel, _e in CAMPOS}


def _elegir(th, nombre_select, texto, esperar=True):
    """Selecciona la opción cuyo texto coincide (exacto, o el comienzo) con 'texto'."""
    loc = th.page.locator(f'form select[name="{nombre_select}"]')
    if esperar:
        try:
            th.page.wait_for_function(
                "(n) => { const s = document.querySelector(`select[name=${n}]`); return s && s.options.length > 1; }",
                arg=nombre_select, timeout=15000)
        except Exception:  # noqa: BLE001
            pass
    opciones = loc.evaluate("s => [...s.options].map(o => [o.value, o.text.trim()])")
    buscado = _t(texto)
    exactos = [v for v, t in opciones if _t(t) == buscado]
    comienzo = exactos or [v for v, t in opciones if _t(t).startswith(buscado) or buscado.startswith(_t(t)) and len(_t(t)) > 3]
    contiene = comienzo or [v for v, t in opciones if buscado and buscado in _t(t)]
    validos = [v for v in contiene if v not in ("", "0")]
    if len(validos) != 1:
        lista = "; ".join(t for v, t in opciones if v not in ("", "0"))
        raise RuntimeError(f"'{texto}' no es una opción clara de {nombre_select}. Opciones: {lista[:400]}")
    loc.select_option(validos[0])  # dispara 'change' (carga Acción / Perfil por AJAX)
    return next(t for v, t in opciones if v == validos[0])


def llenar_formulario(th, fila, valores):
    p = th.page
    f = p.locator("#formularioFiltroContrato")
    f.locator('input[name="valorAnio"]').fill(str(fila["anio"]))
    f.locator('select[name="valorMes"]').select_option(str(fila["mes"]))
    elegido = {}
    elegido["proceso"] = _elegir(th, "valorProceso0", valores["proceso"], esperar=False)
    time.sleep(0.5)
    elegido["accion"] = _elegir(th, "valorProducto0", valores["accion"])
    elegido["entorno"] = _elegir(th, "valorEntorno0", valores["entorno"], esperar=False)
    elegido["nivel"] = _elegir(th, "valorNivelOperacion0", valores["nivel"], esperar=False)
    elegido["zona"] = _elegir(th, "valorZonaOperacion0", valores["zona"], esperar=False)
    time.sleep(0.5)
    elegido["localidad"] = _elegir(th, "valorLocalidad0", valores["localidad"], esperar=False)
    elegido["perfil"] = _elegir(th, "valorPerfil0", valores["perfil"])
    f.locator('input[name="valorTiempo0"]').fill(_fmt_horas(fila["horas"]))
    elegido["novedad"] = _elegir(th, "valorNovedades", fila["novedad"], esperar=False)
    f.locator('textarea[name="valorObservaciones"]').fill(fila["observaciones"])
    return elegido


def guardar_formulario(th):
    """Guardar → ventana 'Aprobar' → envía → aviso 'Información ingresada OK'."""
    p = th.page
    p.locator('#formularioFiltroContrato button:has-text("Guardar"), #formularioFiltroContrato input[type=submit]').first.click()
    pop = p.locator(".swal2-popup")
    pop.wait_for(state="visible", timeout=10000)
    texto = " ".join(pop.inner_text().split())
    if "obligatorio" in texto.lower() or "requerido" in texto.lower():
        raise RuntimeError(f"El aplicativo no dejó guardar: {texto[:200]}")
    with p.expect_navigation(timeout=30000):
        p.click(".swal2-confirm")  # "Aprobar"
    p.wait_for_load_state("load")
    th._atender_sweetalert()  # "Información ingresada OK"


# ----------------------------------------------------------------------------- proceso

def procesar_fila(th, fila, aplicar):
    doc = fila["documento"]
    r = {**fila, "estado": "", "detalle": "", "elegido": {}}
    if not fila["mes"] or not fila["anio"]:
        r.update(estado="REVISAR", detalle="falta AÑO o MES en la plantilla")
        return r
    if fila["horas"] <= 0:
        r.update(estado="REVISAR", detalle="NRO HORAS vacío o en cero")
        return r
    if not fila["novedad"]:
        r.update(estado="REVISAR", detalle="falta la NOVEDAD")
        return r
    lista = th.contratos(doc)
    c = th.elegir_contrato(lista, doc, fila["contrato"])
    if not c:
        encontrados = ", ".join(x["nro"] for x in lista if x["documento_fila"] == doc) or "ninguno"
        r.update(estado="REVISAR", detalle=f"No encontré el contrato {fila['contrato']} en TH (tiene: {encontrados})")
        return r
    abrir_horas(th, doc, c)
    historial = leer_historial(th)

    del_mes = [h for h in historial if (h["anio"], h["mes"]) == (fila["anio"], fila["mes"])]
    if del_mes:
        total = sum(h["horas"] for h in del_mes)
        ids = ", ".join(str(h["id"]) for h in del_mes)
        if abs(total - fila["horas"]) < 0.01:
            r.update(estado="OK al día", detalle=f"ya estaba registrado (Id {ids}) con {_fmt_horas(total)} horas")
        else:
            r.update(estado="REVISAR", detalle=f"ya hay registro de {MESES[fila['mes']].lower()} (Id {ids}) con "
                                               f"{_fmt_horas(total)} horas y la plantilla dice {_fmt_horas(fila['horas'])}: no cargo")
        return r

    # Valores: los de la plantilla, y lo que falte, del último mes registrado
    valores = {campo: fila[campo] for campo, _s, _e in CAMPOS}
    origen = "plantilla"
    if not all(valores.values()):
        anteriores = [h for h in historial if (h["anio"], h["mes"]) < (fila["anio"], fila["mes"])]
        if not anteriores:
            faltan = ", ".join(e for campo, _s, e in CAMPOS if not valores[campo])
            r.update(estado="REVISAR", detalle=f"no hay meses anteriores en TH para copiar: llene en la plantilla {faltan}")
            return r
        ultimo = max(anteriores, key=lambda h: (h["anio"], h["mes"], h["id"]))
        previos = leer_valores_registro(th, doc, c, ultimo["id"])
        for campo in valores:
            valores[campo] = valores[campo] or previos.get(campo, "")
        origen = f"{MESES[ultimo['mes']].lower()} {ultimo['anio']} (Id {ultimo['id']})"
        abrir_horas(th, doc, c)  # volver a la pantalla en modo registro nuevo
        if not all(valores.values()):
            faltan = ", ".join(e for campo, _s, e in CAMPOS if not valores[campo])
            r.update(estado="REVISAR", detalle=f"el registro anterior no tiene {faltan}: llénelo en la plantilla")
            return r

    r["elegido"] = llenar_formulario(th, fila, valores)
    r["origen"] = origen
    if not aplicar:
        r.update(estado="PENDIENTE", detalle=f"registraría {_fmt_horas(fila['horas'])} horas; datos copiados de {origen}")
        return r
    if th.confirmar and input(f"\n>>> Revisa la ventana. ¿Guardar {_fmt_horas(fila['horas'])} horas de "
                              f"{MESES[fila['mes']].lower()}? [Enter = sí / n = no]: ").strip().lower() != "":
        r.update(estado="REVISAR", detalle="saltado por ti")
        return r
    guardar_formulario(th)

    abrir_horas(th, doc, c)  # verificar
    nuevos = [h for h in leer_historial(th) if (h["anio"], h["mes"]) == (fila["anio"], fila["mes"])]
    total = sum(h["horas"] for h in nuevos)
    if nuevos and abs(total - fila["horas"]) < 0.01:
        r.update(estado="HECHO", detalle=f"registrado (Id {', '.join(str(h['id']) for h in nuevos)}); datos de {origen}")
    else:
        r.update(estado="ERROR", detalle=f"guardé pero en la tabla aparecen {_fmt_horas(total)} horas de ese mes")
    return r


def guardar_reporte(filas):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Horas"
    cols = ["Documento", "Nombre", "Contrato", "Año", "Mes", "Nro horas", "Novedad", "Proceso", "Acción",
            "Entorno", "Nivel", "Zona", "Localidad", "Perfil", "Estado", "Detalle"]
    ws.append(cols)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="2F5597")
    colores = {"OK": "C6EFCE", "HECHO": "9BE7A8", "PENDIENTE": "FFEB9C", "ERROR": "FF9999", "REVISAR": "FFD8A8"}
    for r in filas:
        e = r.get("elegido", {})
        ws.append([r["documento"], r["nombre"], r["contrato"], r["anio"], MESES[r["mes"]].capitalize() if r["mes"] else "",
                   r["horas"], e.get("novedad", r["novedad"]), e.get("proceso", ""), e.get("accion", ""),
                   e.get("entorno", ""), e.get("nivel", ""), e.get("zona", ""), e.get("localidad", ""),
                   e.get("perfil", ""), r["estado"], r["detalle"]])
        color = colores.get(r["estado"].split()[0])
        if color:
            ws.cell(ws.max_row, 15).fill = PatternFill("solid", fgColor=color)
    for i, w in enumerate([14, 34, 12, 7, 11, 10, 22, 28, 40, 16, 10, 9, 14, 34, 12, 70], start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "C2"
    ruta = AQUI / f"reporte_horas_{dt.datetime.now():%Y%m%d_%H%M}.xlsx"
    wb.save(ruta)
    return ruta


def es_plantilla(ruta):
    wb = openpyxl.load_workbook(ruta, read_only=True)
    try:
        enc = [_t(c) for c in next(wb.worksheets[0].iter_rows(max_row=1, values_only=True)) if c is not None]
    finally:
        wb.close()
    return "NRO HORAS" in enc and "NOVEDAD" in enc


def preparar(ruta, anio, mes):
    """Si 'ruta' ya es una plantilla de horas, la devuelve. Si es el Excel de horas (el de Talento Humano),
    genera la plantilla del mes en la carpeta del bot y devuelve esa."""
    if es_plantilla(ruta):
        return Path(ruta)
    wb = openpyxl.load_workbook(ruta, read_only=True)
    hojas = wb.sheetnames
    wb.close()
    objetivo = f"{MESES[mes]} {anio}"
    hoja = next((h for h in hojas if _t(h) == objetivo), hojas[0])
    salida = AQUI / f"plantilla_horas_{MESES[mes].lower()}_{anio}.xlsx"
    if salida.exists() and salida.stat().st_mtime > Path(ruta).stat().st_mtime:
        log(f"Uso la plantilla ya generada (puede tener correcciones tuyas): {salida}")
        return salida
    _r, n = generar_plantilla(ruta, hoja, anio, mes, salida)
    log(f"El archivo no era la plantilla: la generé desde '{Path(ruta).name}' (hoja '{hoja}', {n} personas, "
        f"{MESES[mes].lower()} {anio}) y la guardé en {salida}")
    return salida


def ejecutar(th, plantilla, aplicar, solo=None, page=None, anio=None, mes=None):
    try:
        plantilla = preparar(plantilla, anio, mes) if anio and mes else Path(plantilla)
        filas = leer_plantilla(plantilla)
    except (ValueError, StopIteration, KeyError) as e:
        log(f"No puedo usar '{Path(plantilla).name}': {e or 'no tiene las columnas esperadas'}")
        log("Use 'Generar plantilla' en la ventana de horas y escoja esa plantilla.")
        return []
    if solo:
        filas = [f for f in filas if f["documento"] == solo]
    log(f"===== Horas — {'APLICAR' if aplicar else 'REVISAR (no guarda nada)'} — {len(filas)} persona(s) — {Path(plantilla).name} =====")
    res = []
    try:
        for i, f in enumerate(filas, 1):
            log(f"({i}/{len(filas)}) {f['documento']} {f['nombre']} — contrato {f['contrato']} — "
                f"{_fmt_horas(f['horas'])} h {MESES[f['mes']].lower() if f['mes'] else '?'} {f['anio']}")
            try:
                r = procesar_fila(th, f, aplicar)
            except Exception as e:  # noqa: BLE001
                r = {**f, "estado": "ERROR", "detalle": str(e)[:300], "elegido": {}}
                if page:
                    page.screenshot(path=str(AQUI / f"error_horas_{f['documento']}.png"))
            log(f"   → {r['estado']} | {r['detalle']}")
            res.append(r)
    finally:
        ruta = guardar_reporte(res)
        log(f"Reporte: {ruta}")
    return res
