# Guía del bot de prórrogas

## Qué hace
Para cada persona de la hoja del Excel (por ejemplo "DICIEMBRE 2026"), el bot:
1. Busca su documento (una prórroga, un contrato u otro anexo) en Trakio o en una carpeta.
2. Entra a Talento Humano, busca a la persona y abre el contrato que dice el Excel.
3. Sube el documento como anexo, si todavía no está.
4. Si es una prórroga, corrige la Fecha de terminación del contrato.
5. Al final deja un reporte en Excel con lo que hizo con cada persona.

Siempre empiece con **Revisar**, que no guarda nada. Luego **pruebe con UNA persona** y solo después **aplique a todos**.

---

## Cómo debe estar el Excel
El bot procesa **una hoja** del Excel, la que escoja en la ventana. Esa hoja necesita estas columnas:

| Columna | Qué va | Ejemplo | ¿Obligatoria? |
|---|---|---|---|
| **CEDULA** | Número de documento, solo números | 65781935 | Sí |
| **NOMBRE** | Nombre completo (solo aparece en el reporte) | ANA PÉREZ | No |
| **CONTRATO** | Número y año del contrato, como está en Talento Humano | 4342-2026 o CPS-4342-2026 | Sí |
| **FECHA FINAL** | Nueva fecha de terminación (solo se usa con PDF escaneados) | 31/12/2026 | No |

- Las columnas pueden estar **en cualquier orden** y la hoja puede tener otras columnas: el bot las ignora.
- El encabezado puede estar en cualquiera de las **primeras 15 filas**, por ejemplo debajo de un título.
- También acepta otros nombres de encabezado: DOCUMENTO o IDENTIFICACION en vez de CEDULA,
  y "Fecha final de contrato" o FECHA TERMINACION en vez de FECHA FINAL. No importan tildes ni mayúsculas.
- **Una fila por persona.** Se ignoran las filas sin cédula numérica o sin contrato.
- La fecha de terminación la toma **de la prórroga (PDF)**. FECHA FINAL solo se usa con PDF escaneados.

En la ventana:
- **"Comprobar Excel"** muestra qué columna tomó para cada dato y cuántas personas encontró. Úselo antes de correr.
- **"Crear plantilla de Excel"** crea un Excel vacío con las 4 columnas y una hoja de instrucciones.

---

## Cómo verifica antes de subir algo

### Prórrogas
El bot **lee el PDF** y solo lo acepta si se cumple todo esto:
- Tiene la cláusula **"PRORRÓGUESE ... Contrato No. XXXX de AAAA ... entre el D de MES de AAAA y el D de MES de AAAA"**.
- El **número de contrato** del PDF es **el mismo del Excel**.
- La prórroga **termina en el mes que se está procesando** (por ejemplo, diciembre de 2026).

Si alguna de estas falla, no sube nada y lo deja en **REVISAR**, con el motivo en la columna Detalle.

Además:
- **PDF escaneado** (una imagen, no se puede leer): no lo sube. Revíselo usted a mano. Si está bien, escriba el documento de la persona en el campo **"PDF escaneados ya revisados"** y vuelva a correr.
- **Fecha:** pone en Talento Humano **la fecha de terminación que dice la prórroga** (por ejemplo 31/12/2026). Si el Excel dice otra fecha, igual usa la del PDF y lo anota en el Detalle.
- **PDF escaneado verificado a mano:** como no puede leer la fecha, usa la FECHA FINAL del Excel, pero solo si es del mes que se procesa. Si no, lo deja en REVISAR para que la cambie usted.
- **Nunca acorta una fecha:** si Talento Humano ya tiene una fecha posterior, solo lo reporta.
- **Solo cambia la fecha si la prórroga del mes está anexada**, porque ya estaba o porque la acaba de subir.

### Contrato inicial y otros documentos
- Se suben como anexo con la Observación `TIPO_CPS_<contrato>`, por ejemplo `CONTRATO_CPS_4342_2026` o `RUT_CPS_4342_2026`.
- **No cambian ninguna fecha.**
- Contrato inicial: si la persona ya tiene un anexo tipo Contrato que no es prórroga, no sube otro y lo deja en REVISAR.

### Siempre, para cualquier documento
- Antes de subir, confirma que la pantalla abierta es la **del contrato y el documento correctos**.
- **No duplica:** si ese anexo ya está en Talento Humano, lo salta. Se puede correr dos veces sin problema.
- **Peso máximo 1 MB:** si el PDF pesa más, intenta comprimirlo sin perder calidad. Si no lo logra, lo deja en REVISAR.
- **Después de guardar, vuelve a abrir** la pantalla y comprueba que el anexo y la fecha quedaron bien.
- Trabaja **de una vez**, sin preguntar en cada registro, y cierra solo los avisos de éxito del aplicativo. Si quiere ir paso a paso, marque "Preguntar (Enter) antes de cada Guardar".

---

## Verificar documentos completos (botón "D. Verificar a TODOS")
Revisa en Talento Humano, **sin guardar nada**, los anexos del contrato de cada persona de la hoja.
Todos deben tener completos estos documentos:
- Certificaciones académicas
- Contrato inicial
- Prórroga del mes (se puede desmarcar "Exigir también la prórroga del mes")
- Experiencia laboral
- Hoja de vida
- Registros profesionales

La lista sale de los tipos de anexo del aplicativo: si se agrega un tipo nuevo, el bot también lo exige.

Al final deja un Excel `reporte_documentos_....xlsx` (botón "Abrir último reporte"):
- **Hoja Documentos:** una fila por persona, una columna por documento, la columna **"Le falta"** y el Estado **COMPLETO / INCOMPLETO**.
- **Hoja Resumen:** cuántas personas están completas y a cuántas les falta cada documento.

Qué significa cada casilla:
| Casilla | Significado |
|---|---|
| ✔ | El documento está anexado a este contrato |
| ✘ falta | No está: hay que cargarlo |
| ✘ está en otro contrato (asociar) | La persona lo tiene en otro contrato: basta asociarlo en la tabla "Asociar" |
| ✘ sin archivo en el servidor | El registro existe, pero el archivo no está: hay que volver a cargarlo |

Para cargar lo que falta use la opción **"Una carpeta"** con el tipo de documento correspondiente.
Por ejemplo, ponga las hojas de vida en una carpeta y escoja "Otro tipo de anexo" → `Hoja de vida`.

---

## Cargar horas (botón "⏱ Cargar HORAS…")
Registra en Talento Humano las horas del mes de cada persona, en la pantalla **"Horas contrato"**
(botón **Horas** al lado de Anexo).

**Paso 1: generar la plantilla.** Escoja el Excel de horas (por ejemplo `EXEL FINAL PARA CARGUE.xlsx`) y la hoja,
y dé clic en **Generar plantilla**. El bot toma de cada persona:
- **CEDULA, NOMBRE y CONTRATO.**
- **NRO HORAS** = columna "total masivas <MES>" (horas base + adicionales).
- **NOVEDAD y OBSERVACIONES:**
  - Con adicionales: "pago horas adicionales" y "pago de N horas adicionales por ausencia de perfil".
  - Sin adicionales: "Sin novedad".

Se abre la plantilla para que la **revise y corrija**, por ejemplo vacaciones, incapacidad u otra observación.
NOVEDAD tiene una lista para escoger. Guarde y cierre el Excel.

Columnas grises (PROCESO, ACCION, ENTORNO, NIVEL, ZONA, LOCALIDAD, PERFIL):
- Si quedan **vacías**, el bot copia lo que tenía la persona **el último mes registrado** en Talento Humano.
  Para eso abre ese registro solo para leerlo; no lo cambia.
- Para una persona nueva, sin meses anteriores, hay que llenarlas. Use el texto del aplicativo o su comienzo,
  por ejemplo `Bachiller / Operativo`, `6 - Transversal`, `Zonal`, `Urbano`, `21. No Aplica`.

**Paso 2: revisar y cargar.** Siempre en este orden: **A. Revisar horas** (llena el formulario pero no guarda)
→ **B. Cargar a UNA persona** → **C. Cargar horas a TODOS**.

Cómo verifica:
- Abre las horas **del contrato y el documento correctos**. Lo comprueba con el encabezado "Horas contrato Nro. … | Documento: …".
- **No carga dos veces el mismo mes:** si ya está registrado con las mismas horas, queda "OK al día".
  Si está registrado con otras horas, queda en REVISAR y no lo toca.
- Si una opción de la plantilla no existe en el aplicativo, no guarda y dice cuáles son las opciones válidas.
- Después de guardar, vuelve a abrir la pantalla y comprueba que el mes quedó con esas horas.
- Deja el reporte `reporte_horas_....xlsx` (botón "Abrir último reporte de horas").

---

## Cómo deben estar guardados los archivos (opción "Una carpeta")

**Reglas generales**
- Solo se toman archivos **PDF**.
- La persona **debe estar en la hoja del Excel** que escogió. Así el bot sabe cuál es su contrato.
- Use **una carpeta por tipo de documento**: una para prórrogas, otra para contratos, otra para RUT, etc.
- Para contrato inicial y otros documentos, **un solo archivo por persona**. Para prórrogas puede haber varios: el bot escoge el que es del mes.
- Cada archivo debe pesar **menos de 1 MB**. Si no está escaneado, el bot lo puede leer.

**Si escoge "N° de documento"**, el nombre del archivo o de su subcarpeta debe tener la cédula:
```
Prorrogas diciembre\
   65781935.pdf
   1001043768_prorroga.pdf
   prorroga 52749225 dic.pdf
   1018467532\otrosi.pdf        <- subcarpeta con la cédula
```

**Si escoge "N° de contrato"**, el nombre debe tener el número y el año del contrato:
```
Contratos\
   4342-2026.pdf
   CPS_7809_2025.pdf
   contrato 4168-2026 firmado.pdf
```

**Qué NO hacer**
- Nombres sin el número: `prorroga.pdf`, `otrosi-dic.pdf` (el bot no sabe de quién es).
- Archivos con la cédula o el contrato de dos personas distintas en el nombre.
- Mezclar en la misma carpeta prórrogas, contratos y otros documentos.

Los archivos que no coinciden con nadie de la hoja aparecen en el reporte como **"archivo sin asignar"**.

---

## Estados del reporte
| Estado | Qué significa |
|---|---|
| OK al día | El anexo ya estaba y la fecha ya era la correcta |
| HECHO | El bot subió el anexo y/o corrigió la fecha, y lo verificó |
| PENDIENTE | (modo Revisar) Lo que haría al aplicar |
| FALTA prórroga | No está ni en Talento Humano ni en Trakio o la carpeta: hay que pedírsela a la persona |
| REVISAR | Hay algo que debe mirar usted (motivo en Detalle) |
| ERROR | Algo falló: revise la captura `error_<documento>.png` y el log |

---

## Actualizaciones
Al abrir la ventana, el bot revisa en GitHub si hay una versión nueva y le pregunta si quiere actualizar.
También puede usar el botón **"Buscar actualizaciones"**.
Al actualizar **no se toca** su `config.ini`, ni sus reportes, ni los PDF. La versión anterior queda guardada en `respaldos\`.
