# Propuesta Contable de Compras

Sube los **XML de compras** del mes → obtienes el **Excel listo para importar en NewContaSis** (Registro de Compras,
con la cuenta contable propuesta por factura y la cuenta del haber que elijas) + un **reporte de observaciones**.

Una pantalla. Sin pasos intermedios. Cada corrección que haces, el sistema la recuerda para el próximo mes.

```
XML (o ZIP) ─▶ lector UBL ─▶ ¿banco? excluir ─▶ concepto por importe ─▶ memoria proveedor+concepto
            ─▶ plan de cuentas de la empresa ─▶ (IA solo si hay duda, elige entre cuentas reales)
            ─▶ Excel NewContaSis + Excel de revisión + REPORTE_REVISION.txt
```

## Cómo se usa

1. **Empresa** (una sola vez): RUC, razón social y el Excel del plan de cuentas exportado de NewContaSis. Queda guardado.
2. **Tipo de cambio** (una vez al mes): subir el PDF "SUNAT – Tipo de Cambio" del mes. El historial se acumula, nunca se borra.
3. **Historial contable** (opcional): Diario Analítico de NewContaSis (MES/FECHA/CUENTA/DEBE/HABER). Enseña qué cuentas usa realmente la empresa.
4. **Cuenta del haber** para el lote: escribe cualquier cuenta (4212, 1011, 104101…). Se valida contra el plan.
5. **Subir XML** (sueltos o ZIP) → **GENERAR PROPUESTA**.
6. Revisar la tabla (🟢 ≥95 % · 🟡 75–94 % · 🔴 <75 %), corregir cuentas en la misma tabla y **descargar**.

## Qué produce

| Archivo | Contenido |
|---|---|
| `NEWCONTASIS_COMPRAS_<ruc>_<periodo>.xlsx` | Solo filas de datos, 50 columnas A–AX según la plantilla oficial (se importa directo). |
| `REVISION_<ruc>_<periodo>.xlsx` | Hojas PROPUESTA (semáforo, explicación), REVISAR, EXCLUIDOS y NEWCONTASIS (ref) con cabeceras. |
| `REPORTE_REVISION_<ruc>_<periodo>.txt` | Resumen, observaciones (importes altos, mixtas, detracción sin constancia, sin TC, fuera de periodo, casas de cambio…), excluidos. |

## Reglas de negocio implementadas

- **Bancos** (RUC conocido o comprobante tipo 30) → excluidos y listados aparte.
- **Una sola cuenta por factura**, la del mayor **importe** (no la de más líneas). Facturas mixtas se marcan.
- **Memoria = proveedor + concepto**, no solo proveedor: "Sodimac + limpieza" ≠ "Sodimac + aire acondicionado".
- **La IA nunca inventa cuentas**: recibe las candidatas reales del plan y solo puede elegir una de ellas. Se consulta únicamente cuando la confianza por reglas es < 90 %.
- **Detracción**: código, %, monto y cuenta BN salen del XML. El N° y fecha de constancia **no** vienen en el XML → se dejan en blanco y se avisa.
- **Tipo de cambio**: TC venta SUNAT de la fecha de emisión; si no hay publicación, el último publicado (y se avisa).
- **Alerta configurable** de importes (S/ 20 000 por defecto).
- **PCGE 2019** incorporado en `motor/pcge.py` (familias 33/34/60/63/65 con palabras clave), versionado, sin Internet.

## Estructura

```
app.py                  ← interfaz Streamlit (solo dibuja)
cli.py                  ← mismo motor por línea de comandos
motor/
  xml_parser.py         ← lector UBL 2.1 (copia del clasificador v2, sin PDF)
  pcge.py               ← base contable Perú: familias, palabras clave, emisores conocidos
  plan_cuentas.py       ← lee el plan de la empresa, busca cuentas, hojas/prefijos
  historial.py          ← lee el Diario Analítico (opcional)
  tipo_cambio.py        ← PDF SUNAT → historial de TC con "último publicado"
  memoria.py            ← SQLite: empresas, planes, TC, aprendizaje, lotes
  clasificador.py       ← el motor de decisión (capas + confianza)
  ia.py                 ← Claude, solo entre candidatas
  excel_newcontasis.py  ← Excel de importación (A–AX) y Excel de revisión
  reporte.py            ← REPORTE_REVISION.txt
  servicio.py           ← orquestador que usan app.py y cli.py
plantillas/             ← plantilla oficial NewContaSis de referencia
tests/                  ← pruebas del motor (python -m pytest)
```

## Instalación local

```bash
pip install -r requirements.txt
cp .streamlit/secrets.toml.example .streamlit/secrets.toml   # opcional: API key de Anthropic
streamlit run app.py
```

Sin API key la app funciona igual (solo reglas + plan + memoria).

## Publicar en GitHub + Streamlit Community Cloud

1. Crear un repositorio en GitHub y subir esta carpeta (`git init && git add . && git commit -m "v0.1" && git push`).
2. En https://share.streamlit.io → *New app* → elegir el repo, rama `main`, archivo `app.py`.
3. En *Advanced settings → Secrets* pegar `ANTHROPIC_API_KEY = "sk-ant-..."`.
4. Listo: la app queda en `https://<tu-app>.streamlit.app`.

> **Importante para producción / 100+ empresas:** el disco de Streamlit Cloud es efímero: la base SQLite
> (`datos/propuesta.db`) se pierde al reiniciar la app. Para el piloto está bien; para producción hay que
> apuntar `PROPUESTA_DB` a un volumen persistente o migrar `motor/memoria.py` a Postgres (Supabase/Neon, plan gratuito).
> Todo el acceso a datos está aislado en ese módulo justamente para que ese cambio no toque nada más.

## Novedades v0.2.0

- **Dólares**: las columnas J–S del Excel van en **soles** (importe × TC venta SUNAT de la fecha de emisión), W = TC y AC = importe original en USD. Así NewContaSis muestra el mismo importe en dólares que la factura.
- **TC en todas las filas** (soles y dólares), según la fecha de emisión. Se pueden subir varios PDF de meses distintos a la vez; el historial se acumula.
- **Mes a trabajar**: al subir los XML se elige el mes; todo comprobante de otro mes se excluye del Excel (queda en EXCLUIDOS y en el reporte).
- **Constancias de detracción (opcional)**: TXT/CSV/Excel de SUNAT o PDF individuales (o ZIP). Se cruzan por RUC + serie + número y llenan U/V y AO/AP solo en las facturas afectas. Lo que no cruza se informa. Filtro "Con detracción" en la tabla.
- **Posible activo fijo**: compras de equipos/muebles/vehículos/software con importe ≥ S/ 1,800 (configurable) se marcan, aparecen en el filtro "Posibles activos fijos" y en el reporte.
- Columna AV: la familia 6315 (peajes, estacionamiento, viáticos) sale con **5**.

## Novedades v0.2.1

- **Detracción sin constancia → fuera del Excel** (regla tributaria: sin depósito no hay crédito fiscal). Queda en EXCLUIDOS, en el filtro "Con detracción" y en el reporte como pendiente; al pagar la detracción se vuelve a generar con la constancia. Desactivable con una casilla.
- Constancias: varios archivos y varios meses a la vez (TXT/CSV/Excel/PDF/ZIP mezclados).
- Columna W: si no hay TC cargado para la fecha, queda en blanco (antes ponía 1.0000 en soles) y la app avisa en rojo si falta el TC del mes elegido.

## Novedades v0.3.0

- **Glosa compatible con el PLE** (`motor/texto.py`). Repara el texto dañado que llega en muchos XML
  (`GESTIÃ¯Â¿Â½N` → `GESTION`), reconstruye los caracteres perdidos con patrones del castellano
  (`CI�N`→`CION`, `A�O`→`ANO`), quita tildes y ñ y deja solo A-Z, números y puntuación básica.
  Lo que tuvo que adivinar se marca: filtro "Glosa reparada" y **la glosa es editable en la tabla**.
  La razón social (columna I) recibe el mismo tratamiento.
- **Base de conocimiento contable** (`motor/reglas.py`), editable desde la app y con prioridad **sobre**
  el historial de la empresa. Dos tipos de regla: *usar esta cuenta* cuando aparezcan ciertas palabras
  (o cierto proveedor), y *bloquear esta cuenta*. Las reglas se guardan por empresa o para todas.
- **La 6399 nunca se propone** (regla de sistema). El PCGE 2019 solo reconoce 6391 (gastos bancarios) y
  6392 (gastos de laboratorio) dentro de 639, y SUNAT rechaza el resto en el balance de comprobación.
  Si el plan de la empresa la tiene, el motor la ignora y usa una alternativa (638, 633, 6329 o 60919);
  si usted la escribe a mano se respeta, pero con alerta y sin guardarla en la memoria.
  El reparto de familias se corrigió en consecuencia: 638 servicios de contratistas, 6329 intermediación/comisiones.
- Las palabras clave ahora puntúan por especificidad: "COMISION POR TRANSFERENCIA" (6391) le gana a "COMISION" (6329).

## Novedades v0.3.2

- **Facturas de bancos por intereses fuera del Excel**: además de la lista de RUC de bancos (se agregó Mibanco),
  se excluye todo comprobante con tipo de operación 2100–2106 del catálogo SUNAT, códigos que solo usa el sistema
  financiero (créditos a empresas, consumo, etc.). Así queda fuera cualquier banco, caja o financiera aunque su RUC
  no esté en la lista. Quedan visibles en la hoja EXCLUIDOS con el motivo.

## Novedades v0.3.3

- **Percepción en el mismo comprobante → cuenta 40113 en el asiento**: la plantilla de NewContaSis no tiene una columna
  para la cuenta de percepción. La única línea de cuenta adicional que acepta es "otros tributos" (R + cuenta AG). Por eso,
  en las facturas con percepción, R lleva la percepción, AG la cuenta (40113 por defecto, editable en Opciones; vacía = no
  se agrega) y S el total pagado. El asiento sale completo: compras / 401111 / 40113 al Debe y el Haber por el total pagado.
- **Corrección manual obligatoria en Contasis**: la percepción NO va en el Registro de Compras. Después de importar, en la
  línea 401111 de cada una se pone Otros T y C = 0 y Total = importe del comprobante. La hoja **PERCEPCIONES** del Excel
  de revisión lista los comprobantes y los montos; también sale como alerta en cada factura.
- Validado con una importación real (CBC MARKET F3T1-435534, 20/10/2026).

## Novedades v0.3.4

- **IGV distinto del 18 %** (MYPE de restaurantes y hoteles, Ley 31556 y modificatorias: 10 % en 2025, 10.5 % en 2026,
  15 % en 2027). La app lee la tasa del XML (de la cabecera o de los ítems; si no viene, IGV ÷ base) y la pone en la
  columna **AR (% IGV)**, que antes iba fija en 18.00. Con AR = 10.50, Contasis marca sola la casilla "IGV 10.5%" de la
  línea 401111, necesaria para enviar bien el SIRE (validado el 20/10/2026 con GASTRONOMIA F V FA01-398).
- Además: alerta por factura, filtro "IGV ≠ 18%", columna "IGV %" en la tabla y hoja **IGV DISTINTO 18%** en el Excel de
  revisión. Si una factura mezcla tasas en sus ítems, se avisa para revisarla a mano.

## Novedades v0.3.5

- **Excel de compras junto con los XML** (cuando el descargador no trae todos los XML): se sube el `resultado_*.xlsx`
  (formato de la plantilla A–AX, también dentro del ZIP) junto con los XML. Clave: RUC + tipo + serie + número (sin ceros
  a la izquierda). Si un comprobante llega por las dos vías **manda el XML** (trae ítems, referencia de la NC, detracción,
  percepción, tasa del IGV) y, si el total del Excel es distinto, se avisa. Del Excel solo entran los que no tienen XML:
  importes en soles tal cual (las NC en negativo se leen en positivo), dólares si AC tiene valor (con su TC de W),
  crédito si vence después de la emisión, constancia de detracción de U/V (también completa la de un XML que no la tenía).
- Pantalla: resumen "XML: n · Excel: m (k ya estaban, j completados)", columna **Origen**, filtro **"Sin XML (Excel)"**.
  En el Excel de revisión, columna Origen.
- Filas del Excel: alerta de que no traen ítems (la cuenta sale del historial del proveedor o de su nombre; si no viene de
  la memoria queda al menos en 🟡); glosa con la descripción de la cuenta.
- **Notas de crédito del Excel sin referencia** (X–AA vacías): alerta para completar el comprobante que modifican y
  sugerencia de la factura del mismo proveedor e importe en el lote; si todas usan la misma cuenta, la nota la toma.
- **Historial con más peso a lo reciente** (como el app de Ralumin): la memoria proveedor + concepto se guarda por mes y
  pesa 0.6 por cada mes atrás (último mes 1, anterior 0.6, 0.36…). Gana la cuenta con más peso, así lo corregido en los
  últimos meses manda sobre un error antiguo y repetido. El Diario se guarda por mes: volver a subir un mes lo reemplaza,
  no lo duplica. Correcciones y confirmaciones cuentan en el mes del lote. Lo aprendido antes se migra al mes de su último
  uso. Las reglas contables siguen mandando sobre la memoria.

## Novedades v0.3.23 — cuentas con subcuentas pero de movimiento

- En Contasis una cuenta de movimiento puede tener debajo otra más larga (CHILLAX: **6011020** MERCADERIAS - Compras y
  **60110201** MERCADERIA - IMPORTACION CON INVOICE). El app solo tomaba como "de último nivel" las que no tenían
  subcuentas, así que 6011020 no salía en la lista de cuentas ni como candidata.
- Ahora también cuenta como de movimiento toda cuenta con **destino automático** (A.DEBE / A.HABER). Los títulos (60,
  601, 6011) no tienen destino y siguen fuera. Funciona con los planes ya guardados; no hace falta volver a subirlos.

## Novedades v0.3.22 — anulados (Excel/SIRE con importes en cero)

- Así reportan SUNAT y el descargador un comprobante **dado de baja**: la fila del Excel o de la propuesta del SIRE viene
  con **todos los importes en cero**. Como en el app de ventas:
  - si el comprobante vino por XML con montos, igual queda **ANULADO** y no va al Excel (aviso rojo "¡ojo!");
  - si no hay XML, la fila en cero no entra como comprobante (antes entraba un comprobante en cero); se lista como anulado.
- Resumen de entrada: "Anulados (importes en cero): n".

## Novedades v0.3.21 — meses anteriores aparte + descartar para siempre

- Los comprobantes emitidos **antes del periodo** (vengan de XML, Excel o SIRE; SUNAT los sigue mostrando hasta 12 meses)
  **no van al Excel** y no salen en "Todos": tienen su filtro **"Meses anteriores"** y un aviso. Se clasifican igual
  (con cuenta) por si alguno corresponde.
  - Si corresponde: Sel → **"Volver a incluir"** (entra en este periodo).
  - Si es "basura": Sel → **"🗑 Descartar para siempre"**: se recuerda por empresa (tabla `comprobantes_descartados`) y
    en los meses siguientes ya no aparece en "Meses anteriores" (queda contado en "Excluidos"; "Volver a incluir" lo
    deshace).
- Los emitidos después del periodo siguen excluidos como "fuera del periodo".
- SIRE: una "|" dentro de la razón social de la empresa (p. ej. "ALQUMIN E.I.R.L. | ALQUM") corría las columnas y la
  fila se perdía sin aviso; ahora se lee bien y, si una línea no se puede leer, se avisa.

## Novedades v0.3.20 — propuesta del SIRE como tercera fuente

- Se puede subir la **propuesta del RCE descargada del SIRE** de SUNAT (el ZIP o el TXT `RUC-AAAAMMDD-HHMM-propuesta.txt`,
  separado por "|") junto con los XML y/o el Excel del descargador.
- **Sin duplicar:** clave RUC + tipo + serie + número. Manda el XML, luego el Excel y luego el SIRE; de cada uno solo se
  agregan los comprobantes que faltan. Si el total no coincide con el XML, se avisa.
- Importes del SIRE en la moneda del comprobante: en dólares se llevan a soles con su TC (J–S en soles, AC en US$). Las
  notas de crédito en negativo se leen en positivo y traen su referencia (fecha, tipo, serie, número). Un descuento
  negativo en una factura (p. ej. "Otros Trib/Cargos" −26.00) se respeta.
- (Reemplazado en v0.3.21: los de meses anteriores van a su propia sección.)
- Resolvió el caso de los CDR (COESTI F74I-19252 y LIMA EXPRESA F251-2803904 de ALQUMIN, nov-2026): el SIRE los completa.
- Columna/filtro de origen: XML · Excel · SIRE ("Sin XML (Excel/SIRE)").

## Novedades v0.3.19 — "Todos" sin lo excluido + filtro Solo 🟢

- El filtro **"Todos"** muestra solo lo que va al Excel de Contasis. Lo excluido (otro mes, bancos, CDR, excluido por
  usted o "siempre") se ve en el filtro **"Excluidos"**, con un aviso de cuántos hay.
- Nuevo filtro **"Solo 🟢"**.
- El Excel nunca llevó lo excluido; esto solo cambia lo que se ve.

## Novedades v0.3.18 — excluir SIEMPRE a un proveedor (por empresa)

- En "Acciones en bloque": marcar **Sel** → **🚫 Excluir SIEMPRE a N proveedor(es) de las seleccionadas**. Sus comprobantes
  quedan fuera este mes y en las próximas propuestas de esa empresa (por ejemplo, gastos personales como una universidad).
- Barra lateral → **"Proveedores excluidos siempre"**: la lista con ✖ para quitar a uno.
- En un mes puntual se puede volver a incluir un comprobante con "Volver a incluir" (filtro Excluidos).
- Se guarda en la base (tabla `proveedores_excluidos`, también en Neon).

## Novedades v0.3.17 — seleccionar todas

- **☑ Seleccionar las N que se muestran**: marca "Sel" en todas las filas visibles (filtro + búsqueda); luego se pueden
  desmarcar a mano las que no se quieran. **☐ Quitar selección (k)** y contador "Seleccionadas: k de N".
- El recuadro de acciones en bloque se ordena en tres filas: seleccionar · aprobar · excluir (y debajo, cambiar cuenta).

## Novedades v0.3.16 — excluir comprobantes a mano

- En "Acciones en bloque": marcar **Sel** en las filas → **🚫 Excluir las k seleccionadas**. No van al Excel de Contasis,
  quedan en el filtro "Excluidos" con el motivo "Excluido por usted" y no se aprende nada en la memoria.
- Para deshacer: filtro "Excluidos" → marcar Sel → **↩ Volver a incluir**; vuelven con el estado que tenían.

## Novedades v0.3.15 — recarga del motor tras una actualización

- Al unir un cambio, Streamlit Cloud vuelve a leer `app.py` pero no reinicia Python, así que el `motor` ya importado
  seguía en la versión anterior. Error visto: `Servicio.procesar() got an unexpected keyword argument
  'incluir_notas_sin_ref'`.
- Ahora el app compara los archivos de `motor/` con los que tenía cargados; si cambiaron, los vuelve a importar y limpia
  los cachés. Si había una propuesta en pantalla, avisa "El app se actualizó… vuelva a generar la propuesta". Ya no hace
  falta el Reboot después de cada actualización.

## Novedades v0.3.14 — notas de crédito/débito solo con referencia completa

- Contasis necesita, en X–AA, la **fecha, tipo, serie y número del comprobante que modifica** la nota.
  - Fuentes: el XML de la nota (ahora también se leen su tipo y su fecha), el Excel del descargador (X–AA) o la factura
    original si vino en el mismo lote. Antes la fecha (X) salía siempre vacía.
  - **Con todos esos datos** la nota entra en la propuesta y el Excel lleva X–AA completas.
  - **Si falta algo**, queda en "Excluidos" con el motivo (qué falta y la factura sugerida) y se registra aparte.
- Opción **"Incluir notas de crédito/débito sin referencia completa"** (apagada): entran igual, con aviso de completar los
  datos en Contasis. Requiere volver a generar.

## Novedades v0.3.13 — clasificación de bienes (AV) opcional

- Por defecto la columna **AV** (clasificación de bienes y servicios) del Excel para importar sale **vacía**.
- Opción **"Llenar la clasificación de bienes y servicios (columna AV)"**: la llena como antes (1 mercadería/MP/
  suministros, 2 activo fijo, 3 otros activos, 4 gastos de educación/salud/viaje/vehículos, 5 otros gastos). Se puede
  cambiar antes de descargar, sin volver a procesar.

## Novedades v0.3.12 — cambiar la cuenta en bloque

- En el recuadro de acciones en bloque: **"Cambiar la cuenta en bloque"**, una lista con las cuentas de último nivel del
  plan (se escribe el código o parte del nombre). Luego **"✏️ Poner en las N que se muestran"** (filtro + búsqueda) o
  **"✏️ Poner en las k seleccionadas"** (casilla Sel).
- Cada una queda como corrección (🟢 100 %) y se recuerda por proveedor, igual que al cambiarla fila por fila. Si la
  cuenta está bloqueada por una regla, se avisa y no se guarda en la memoria.

## Novedades v0.3.11 — aprobar en bloque, arriba de la tabla

- El recuadro **"Aprobar en bloque"** queda encima de la tabla (antes los botones estaban debajo y no se veían):
  - **✔ Aprobar TODAS las N que se muestran**: todas las filas visibles con el filtro y la búsqueda actuales.
  - **✔ Aprobar las k seleccionadas**: nueva casilla **Sel** en cada fila para elegir un bloque a mano.
  - **☐ Quitar selección** y **↩ Desaprobar**: deshace y devuelve la confianza que tenían.
- Filtros nuevos: **Solo 🟡** y **Solo 🔴**.

## Novedades v0.3.10 — CDR en lugar de la factura

- A veces el descargador guarda la **constancia de SUNAT (CDR, `ApplicationResponse`)** con el nombre de la factura. El
  CDR no trae importes, así que esa factura no puede ir al Excel. Antes quedaba en "Excluidos" con un mensaje genérico.
- Ahora se lee la factura a la que se refiere el CDR (RUC, serie-número, fecha) y arriba de la tabla sale un aviso en rojo
  "Falta el XML de N comprobante(s)" con la lista. Si esa factura llega por XML o por el Excel del descargador, el CDR
  sobra y se omite solo.

## Novedades v0.3.9 — buscador y cuentas del plan

- **Buscador** sobre la tabla (como en Ralumin): RUC, proveedor, serie-número, importe, ítem, cuenta o su descripción.
  Busca en todas las propuestas, sin importar el filtro; con varias palabras deben estar todas ("HABITANTE 2655").
  El botón "Marcar como revisadas" aplica a los resultados de la búsqueda.
- **La columna Cuenta es una lista del plan de la empresa**: solo cuentas de último nivel, mostradas como
  "6315094 · OTROS GASTOS DE VIAJE…". Se escribe el código o parte del nombre y se elige; ya no se puede poner una
  cuenta que no exista. Si una propuesta trae una cuenta que no está en el plan, se ve con "⚠️ no está en el plan".

## Novedades v0.3.8

- **Historial: siempre gana el mes más reciente.** Si un proveedor + concepto tiene cuentas distintas en el Diario, se
  propone la del último mes, aunque la antigua tenga muchos más usos. El peso 0.6 por mes solo desempata. También cuentan
  como "más reciente" las correcciones y revisiones hechas en el app; lo aceptado sin revisar al descargar no.

## Novedades v0.3.7 — aprobar lo revisado

- Columna **✔** en la tabla: al marcarla, la propuesta pasa a 🟢 100 % sin cambiar la cuenta.
- Botón **"Marcar como revisadas las N que se muestran"**: aprueba todas las del filtro actual (por ejemplo "Solo 🔴/🟡").
  "Quitar la marca" lo deshace y devuelve la confianza que tenían.
- Lo aprobado se guarda en la memoria proveedor + concepto (origen "revisado"), así el próximo mes esas facturas
  salen solas en verde.

## Novedades v0.3.6 — datos en Postgres (Neon)

En Streamlit Cloud el archivo SQLite se borra en cada reinicio o actualización. Con **DATABASE_URL** en los Secrets,
todo (empresas, planes de cuentas, tipo de cambio, memoria proveedor → cuenta, reglas y lotes) queda en Postgres.

1. neon.com → crear proyecto (región AWS US East) → **Connect** → copiar la cadena `postgresql://…neon.tech/neondb?sslmode=require`.
2. Streamlit Cloud → app → ⋮ → **Settings → Secrets** → agregar `DATABASE_URL = "…"` (sin borrar lo demás) → Save.
3. La barra lateral debe decir **"Almacén: Postgres (….neon.tech)"**.

- La primera vez, si la base de Neon está vacía, se copian solos los datos que había en el SQLite del app.
- Una sola conexión reutilizada que se reconecta sola cuando Neon apaga la base por inactividad (el primer clic
  después de un rato tarda un segundo más). Plan de cuentas y tipo de cambio se guardan en memoria del app.
- La cadena va solo en los Secrets: el repositorio es público.
- Pruebas contra un Postgres de pruebas: `TEST_DATABASE_URL=postgresql://… python -m pytest -q`.

## Hoja de ruta

- **v0.1 (esta)**: flujo completo XML → Excel + reporte, memoria por proveedor+concepto, TC, detracción, IA opcional.
- **v0.2**: Postgres + login por usuario (varios contadores, 100+ empresas), constancias de detracción (subir y cruzar), NC/ND con referencia completa.
- **v0.3**: cruce automático "XML antiguos + Diario" para construir memoria histórica por proveedor, centros de costo, panel de métricas por empresa.

## Supuestos a confirmar con la primera importación real en NewContaSis

Estos campos se llenaron según la plantilla y su documentación interna, pero **nunca se ha importado un mes real todavía**:

- Importes (J–S) en **soles** (USD convertidos con el TC venta de la fecha), W = tipo de cambio, AC = total en USD cuando la moneda es D. Si se comprueba que NewContaSis los espera en dólares, basta `usd_en_soles=False` en `Servicio.procesar`.
- Columnas L/M/N/O (gravadas mixtas / destinadas a no gravadas) en 0: todas las compras se tratan como destinadas a operaciones gravadas.
- B y AD (vencimiento) = fecha de vencimiento del XML o, si no trae, la de emisión.
- AG (cuenta otros tributos) = misma cuenta del gasto cuando hay otros cargos.
- AX (cuenta ICBPER) se deja en blanco; configurar si NewContaSis la exige.
