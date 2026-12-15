# -*- coding: utf-8 -*-
"""
Propuesta Contable de Compras — interfaz Streamlit (una sola pantalla).

    streamlit run app.py

Toda la lógica vive en `motor/`; este archivo solo dibuja la pantalla.
"""
from __future__ import annotations

import os
from datetime import datetime

import pandas as pd
import streamlit as st

# ---- Streamlit Cloud actualiza el código al unir un cambio sin reiniciar Python: app.py se vuelve a leer, pero el
# "motor" ya importado se queda en la versión anterior (error típico: "got an unexpected keyword argument"). Si los
# archivos del motor cambiaron desde que se cargaron, se descargan y se vuelven a importar aquí mismo.
import sys
from pathlib import Path


def _firma_motor() -> tuple:
    d = Path(__file__).resolve().parent / 'motor'
    return tuple(sorted((f.name, f.stat().st_mtime_ns, f.stat().st_size) for f in d.glob('*.py')))


_motor_cargado = sys.modules.get('motor')
if _motor_cargado is not None and getattr(_motor_cargado, '_firma', None) != _firma_motor():
    for _k in [k for k in sys.modules if k == 'motor' or k.startswith('motor.')]:
        del sys.modules[_k]
    st.cache_resource.clear()
    st.cache_data.clear()
    if st.session_state.pop('lote', None) is not None:
        st.session_state['aviso_actualizado'] = True
import motor as _motor  # noqa: E402
_motor._firma = _firma_motor()

from motor import __version__
from motor.reglas import Regla
from motor.texto import limpiar
from motor.xml_parser import igv_reducido
from motor.excel_entrada import es_de_excel
from motor.servicio import Servicio

st.set_page_config(page_title='Propuesta Contable de Compras', page_icon='📊', layout='wide')

# ----------------------------------------------------------------------------- estilo
st.markdown("""
<style>
  .block-container {padding-top: 1.6rem; max-width: 1400px;}
  h1 {font-weight: 700; letter-spacing: -0.02em;}
  .stMetric {background: #f7f7f9; border-radius: 12px; padding: 10px 14px;}
  div[data-testid="stFileUploader"] {border-radius: 12px;}
  .paso {font-size: 0.8rem; color: #6b7280; text-transform: uppercase; letter-spacing: .08em; margin-top: .8rem;}
</style>
""", unsafe_allow_html=True)


# ----------------------------------------------------------------------------- servicio
def api_key() -> str | None:
    try:
        return st.secrets.get('ANTHROPIC_API_KEY') or os.environ.get('ANTHROPIC_API_KEY')
    except Exception:
        return os.environ.get('ANTHROPIC_API_KEY')


def secreto(nombre: str) -> str:
    try:
        v = st.secrets.get(nombre)
    except Exception:
        v = None
    return (v or os.environ.get(nombre) or '').strip()


@st.cache_resource
def servicio(url_db: str, version: str) -> Servicio:
    # url_db y version en la clave del caché: si cambia DATABASE_URL o se actualiza el código sin reiniciar,
    # se crea un servicio nuevo en vez de reutilizar el de la versión anterior.
    return Servicio(ruta_db=secreto('PROPUESTA_DB') or None, api_key=api_key(), url_db=url_db)


try:
    S = servicio(secreto('DATABASE_URL'), __version__)
except Exception as ex:
    st.error('No se pudo conectar con la base de datos (DATABASE_URL en los Secrets de Streamlit). Revise que la cadena esté '
             'completa, entre comillas y empiece con postgresql://. Si acaba de crearla, espere unos segundos y recargue.')
    st.caption(str(ex)[:300])
    st.stop()
if st.session_state.pop('aviso_actualizado', False):
    st.info('🔄 El app se actualizó a una versión nueva. Vuelva a generar la propuesta (los datos guardados no se perdieron).')
if S.db.copiados:
    st.toast('Primera vez con Postgres: se copiaron los datos guardados antes (' +
             ', '.join(f'{t} {n}' for t, n in S.db.copiados.items()) + ').')
    S.db.copiados = {}
st.sidebar.caption(f'Almacén: {S.db.descripcion}')
if not S.db.es_postgres and S.db.empresas():
    st.sidebar.download_button('💾 Respaldo de los datos (.db)', S.db.respaldo_sqlite(), 'respaldo_propuesta.db',
                               help='Empresas, planes, tipo de cambio, memoria y reglas. Descárguelo antes de pasar a Postgres (Neon).')
elif S.db.es_postgres and not S.db.empresas():
    _resp = st.sidebar.file_uploader('Restaurar respaldo (.db)', type=['db'], help='El archivo descargado con "Respaldo de los datos".')
    if _resp is not None:
        _cop = S.db.restaurar_respaldo(_resp.getvalue())
        st.sidebar.success('Restaurado: ' + (', '.join(f'{t} {n}' for t, n in _cop.items()) or 'el respaldo estaba vacío'))
        st.rerun()
ss = st.session_state
ss.setdefault('lote', None)
ss.setdefault('ruc', None)

# ----------------------------------------------------------------------------- barra lateral: empresa y datos maestros
with st.sidebar:
    st.markdown('### 🏢 Empresa')
    empresas = S.empresas()
    opciones = {f"{e['nombre']} · {e['ruc']}": e['ruc'] for e in empresas}
    etiquetas = ['➕ Nueva empresa'] + list(opciones)
    idx = 0
    if ss.ruc and ss.ruc in opciones.values():
        idx = 1 + list(opciones.values()).index(ss.ruc)
    sel = st.selectbox('Seleccione', etiquetas, index=idx, label_visibility='collapsed')

    if sel == '➕ Nueva empresa':
        with st.form('nueva'):
            ruc_n = st.text_input('RUC (11 dígitos)', max_chars=11)
            nom_n = st.text_input('Razón social')
            plan_n = st.file_uploader('Plan de cuentas (Excel de NewContaSis)', type=['xlsx', 'xls'])
            if st.form_submit_button('Crear empresa', type='primary'):
                if len(ruc_n.strip()) != 11 or not ruc_n.strip().isdigit():
                    st.error('El RUC debe tener 11 dígitos.')
                elif not nom_n.strip():
                    st.error('Indique la razón social.')
                else:
                    try:
                        plan = S.registrar_empresa(ruc_n.strip(), nom_n.strip().upper(), plan_n.read() if plan_n else None)
                        ss.ruc = ruc_n.strip()
                        ss.lote = None
                        st.success(f'Empresa creada' + (f' · plan con {len(plan.cuentas)} cuentas' if plan else ''))
                        st.rerun()
                    except Exception as ex:
                        st.error(f'No se pudo leer el plan: {ex}')
        ruc = None
    else:
        ruc = opciones[sel]
        if ss.ruc != ruc:
            ss.ruc, ss.lote = ruc, None
        emp = S.db.empresa(ruc)
        n_plan = S.db.plan_resumen(ruc)
        stats = S.db.historial_stats(ruc)
        memoria = S.db.memoria_completa(ruc)

        st.markdown('<div class="paso">Plan de cuentas</div>', unsafe_allow_html=True)
        if n_plan:
            st.success(f'✓ {n_plan} cuentas cargadas', icon=None)
        else:
            st.warning('Sin plan de cuentas: se propondrán familias PCGE genéricas.')
        with st.expander('Actualizar plan'):
            f = st.file_uploader('Excel del plan de cuentas', type=['xlsx', 'xls'], key='plan_up')
            if f and st.button('Guardar plan'):
                try:
                    plan = S.actualizar_plan(ruc, f.read())
                    st.success(f'Plan actualizado: {len(plan.cuentas)} cuentas.')
                    st.rerun()
                except Exception as ex:
                    st.error(str(ex))

        st.markdown('<div class="paso">Historial contable (opcional)</div>', unsafe_allow_html=True)
        if stats:
            st.success(f'✓ {sum(stats.values())} asientos · {len(stats)} cuentas distintas')
        else:
            st.caption('Sin historial. Funciona igual; con historial la primera propuesta es más precisa.')
        with st.expander('Agregar historial'):
            f = st.file_uploader('Diario analítico (Excel de NewContaSis) o tabla RUC + cuenta', type=['xlsx', 'xls'], key='hist_up')
            st.caption('De preferencia el Diario detallado (con RUC) de los últimos meses. Cada mes se guarda aparte: el más reciente '
                       'pesa más y volver a subir un mes lo reemplaza, no lo duplica.')
            if f and st.button('Cargar historial'):
                try:
                    h = S.cargar_historial(ruc, f.read())
                    _m = h.meses
                    st.success(f'{len(h.asientos)} asientos leídos' + (f' ({_m[0]} a {_m[-1]}; lo más reciente pesa más)' if _m else '') +
                               f'. Cuenta del haber habitual: {h.cuenta_haber_habitual or "-"}.')
                    st.rerun()
                except Exception as ex:
                    st.error(str(ex))

        _excl = S.db.proveedores_excluidos(ruc)
        st.markdown('<div class="paso">Proveedores excluidos siempre</div>', unsafe_allow_html=True)
        if not _excl:
            st.caption('Ninguno. En la tabla: marque "Sel" → "🚫 Excluir siempre a estos proveedores".')
        else:
            st.caption(f'{len(_excl)} proveedor(es): sus comprobantes nunca van al Excel de esta empresa.')
            for _rp, _nom in _excl.items():
                x1, x2 = st.columns([5, 1])
                x1.caption(f'{_nom or "?"} · {_rp}')
                if x2.button('✖', key=f'qexcl_{_rp}', help='Quitar de la lista (vuelve a la contabilidad desde la próxima propuesta).'):
                    S.db.quitar_proveedor_excluido(ruc, _rp)
                    st.rerun()

        st.markdown('<div class="paso">Reglas contables</div>', unsafe_allow_html=True)
        _reglas = S.reglas(ruc)
        _propias = [r for r in _reglas if not r.sistema]
        st.caption(f'{len(_reglas)} reglas activas ({len(_propias)} suyas + {len(_reglas) - len(_propias)} de sistema). '
                   'Mandan sobre el historial de la empresa.')
        with st.expander('Ver y agregar reglas'):
            for r in _reglas:
                etiqueta = '🔒' if r.tipo == 'bloqueo' else '📘'
                ambito = 'todas las empresas' if r.ruc == '*' else 'esta empresa'
                st.markdown(f"{etiqueta} **{r.nombre}** — `{r.cuenta}` · {ambito}")
                if r.palabras:
                    st.caption(f'Cuando aparezca: {r.palabras}' + (f' · proveedor {r.ruc_proveedor}' if r.ruc_proveedor else ''))
                if r.nota:
                    st.caption(r.nota[:300])
                if not r.sistema and st.button('Eliminar', key=f'delregla_{r.id}'):
                    S.eliminar_regla(r.id)
                    st.rerun()
                st.markdown('---')
            with st.form('nueva_regla'):
                st.caption('Nueva regla')
                r_tipo = st.selectbox('Tipo', ['Usar esta cuenta', 'Bloquear esta cuenta'])
                r_nombre = st.text_input('Nombre', placeholder='ej. Acondicionamiento de joyas = costo (NIC 2)')
                r_palabras = st.text_input('Palabras clave (separadas por coma)', placeholder='LIMPIEZA, PULIDO, BAÑO DE RODIO')
                r_prov = st.text_input('Solo para el RUC de proveedor (opcional)', max_chars=11)
                r_cuenta = st.text_input('Cuenta', placeholder='60919  ·  o 638* para "la mejor bajo 638"')
                r_nota = st.text_area('Fundamento (por qué)', placeholder='NIC 2: el acondicionamiento para dejar la mercadería lista para la venta es costo.')
                r_global = st.checkbox('Aplicar a todas las empresas', value=False)
                if st.form_submit_button('Guardar regla', type='primary'):
                    try:
                        S.guardar_regla(Regla(ruc='*' if r_global else ruc,
                                              tipo='cuenta' if r_tipo.startswith('Usar') else 'bloqueo',
                                              nombre=r_nombre.strip() or 'Regla sin nombre', palabras=r_palabras.strip(),
                                              ruc_proveedor=r_prov.strip(), cuenta=r_cuenta.strip(), nota=r_nota.strip(),
                                              prioridad=50 if not r_global else 60))
                        st.success('Regla guardada.')
                        st.rerun()
                    except Exception as ex:
                        st.error(str(ex))

        st.markdown('<div class="paso">Memoria aprendida</div>', unsafe_allow_html=True)
        st.caption(f'{len(memoria)} reglas proveedor + concepto → cuenta')
        if memoria and st.button('Ver / limpiar memoria'):
            ss.ver_memoria = True

    st.markdown('<div class="paso">Tipo de cambio SUNAT</div>', unsafe_allow_html=True)
    meses = S.tc_meses()
    st.caption('Meses cargados: ' + (', '.join(meses[-6:]) if meses else 'ninguno'))
    fs = st.file_uploader('PDF mensuales de SUNAT (puede subir varios meses a la vez) o Excel fecha/compra/venta',
                          type=['pdf', 'xlsx', 'csv'], accept_multiple_files=True, key='tc_up')
    if fs and st.button('Agregar al historial de TC'):
        total, errores = 0, []
        for f in fs:
            try:
                total += S.cargar_tc_pdf(f.getvalue()) if f.name.lower().endswith('.pdf') else S.cargar_tc_tabla(f.getvalue())
            except Exception as ex:
                errores.append(f'{f.name}: {ex}')
        if total:
            st.success(f'{total} días agregados. Meses en el sistema: {", ".join(S.tc_meses())}')
        for e in errores:
            st.error(e)
        if total and not errores:
            st.rerun()
    if S.db.es_postgres:
        st.caption('El historial se acumula y queda guardado en Postgres: reinicios y actualizaciones no lo borran.')
    else:
        st.caption('Ojo: almacén local (SQLite). En Streamlit Cloud se borra si la app se reinicia; configure DATABASE_URL '
                   '(Postgres, por ejemplo Neon) en los Secrets para conservarlo.')

    st.markdown('---')
    st.caption(f'v{__version__} · IA: {"Claude activo" if api_key() else "sin API key (solo reglas)"}')

# ----------------------------------------------------------------------------- pantalla principal
st.title('Propuesta Contable de Compras')
st.caption(f'Versión {__version__} · Suba los XML de compras del mes y obtenga el Excel listo para importar en NewContaSis, '
           'con el asiento propuesto y un reporte de observaciones.')

if not ruc:
    st.info('Cree o seleccione una empresa en la barra lateral para comenzar.')
    st.stop()

emp = S.db.empresa(ruc)
plan = S.plan(ruc)

if ss.get('ver_memoria'):
    with st.expander('Memoria de la empresa (proveedor + concepto → cuenta)', expanded=True):
        dfm = pd.DataFrame(S.db.memoria_completa(ruc))
        if not dfm.empty:
            st.caption('Peso = usos ponderados por antigüedad: el mes más reciente vale 1, el anterior 0.6, el otro 0.36… '
                       'Gana la cuenta con más peso, así lo corregido en los últimos meses manda sobre lo antiguo.')
            st.dataframe(dfm[['ruc_proveedor', 'concepto', 'cuenta', 'peso', 'veces', 'ultima', 'origen']].rename(columns={'ultima': 'último mes'}),
                         use_container_width=True, hide_index=True)
        c1, c2 = st.columns(2)
        if c1.button('Cerrar'):
            ss.ver_memoria = False
            st.rerun()
        if c2.button('Borrar toda la memoria de esta empresa', type='secondary'):
            S.db.olvidar(ruc)
            ss.ver_memoria = False
            st.rerun()

# --- parámetros del lote
c1, c2, c3 = st.columns([2, 1, 1])
with c1:
    st.markdown('<div class="paso">Cuenta del haber (contrapartida) para todo el lote</div>', unsafe_allow_html=True)
    cuenta_haber = st.text_input('Cuenta del haber', value=emp['cuenta_haber'] or '4212', label_visibility='collapsed',
                                 help='Escriba cualquier cuenta. Sugerencias: 4212 Facturas por pagar · 1011 Caja · 104101 Banco cta. cte.').strip()
    sugeridas = ['4212', '1011', '104101', '1041']
    if plan:
        cu = plan.get(cuenta_haber)
        if cu:
            st.caption(f'✓ {cu.etiqueta}')
        elif cuenta_haber:
            st.warning(f'⚠ La cuenta {cuenta_haber} no existe en el plan de la empresa. Puede continuar bajo su responsabilidad.')
            for c in plan.buscar(cuenta_haber, 5):
                st.caption(f'   ¿Quiso decir {c.etiqueta}?')
    else:
        st.caption('Sugeridas: ' + ' · '.join(sugeridas))
with c2:
    st.markdown('<div class="paso">Alertar importes desde</div>', unsafe_allow_html=True)
    alerta_monto = st.number_input('S/', min_value=0.0, value=float(emp['alerta_monto'] or 20000), step=1000.0, label_visibility='collapsed')
with c3:
    st.markdown('<div class="paso">Opciones</div>', unsafe_allow_html=True)
    excluir_bancos = st.checkbox('Excluir comprobantes bancarios', value=True)
    usar_ia = st.checkbox('Usar IA en casos dudosos', value=bool(api_key()), disabled=not api_key())
    glosa_ascii = st.checkbox('Glosa sin tildes ni ñ (compatible con el PLE)', value=True,
                              help='Repara los caracteres dañados del XML (GESTIÃ¯Â¿Â½N → GESTION) y deja solo A-Z, '
                                   'números y puntuación básica, que es lo que acepta el PLE de SUNAT sin problemas.')
    incluir_notas = st.checkbox('Incluir notas de crédito/débito sin referencia completa', value=False, key='incluir_notas',
                                help='Apagado: las NC/ND que no traen fecha, tipo, serie y número del comprobante que modifican (ni en el XML, '
                                     'ni en el Excel, ni con la factura en el mismo lote) quedan fuera, en "Excluidos", para registrarlas aparte. '
                                     'Encendido: entran igual y hay que completar esos datos en Contasis. Requiere volver a generar.')
    con_clasificacion = st.checkbox('Llenar la clasificación de bienes y servicios (columna AV)', value=False, key='con_clasificacion',
                                    help='Apagado: la columna AV del Excel para importar sale vacía. Encendido: va 1 mercadería/MP/'
                                         'suministros, 2 activo fijo, 3 otros activos, 4 gastos de educación/salud/viaje/vehículos, 5 otros gastos. '
                                         'Se puede cambiar antes de descargar, sin volver a procesar.')
    cuenta_percepcion = st.text_input('Cuenta de percepción (vacío = no agregarla)', value='40113',
                                      help='Facturas con percepción en el mismo comprobante: la percepción va como "otros tributos" con esta cuenta, '
                                           'así el asiento sale con la línea al Debe y el Haber por el total pagado. Después de importar, en la '
                                           'línea 401111 poner Otros T y C = 0 y Total = importe del comprobante (lista en la hoja PERCEPCIONES '
                                           'del Excel de revisión).').strip()
    if plan and cuenta_percepcion and not plan.get(cuenta_percepcion):
        st.warning(f'⚠ La cuenta {cuenta_percepcion} no existe en el plan de la empresa.')
    umbral_activo = st.number_input('Sospechar activo fijo desde S/', min_value=0.0, value=1800.0, step=100.0,
                                    help='Compras de equipos, muebles, vehículos, software, etc. con importe (incl. IGV) igual o mayor se marcan como posible activo fijo.')

if (cuenta_haber != emp['cuenta_haber'] or alerta_monto != emp['alerta_monto']) and cuenta_haber:
    S.db.guardar_empresa(ruc, emp['nombre'], cuenta_haber, alerta_monto)

st.markdown('<div class="paso">XML del mes (y, si faltan, el Excel del descargador o la propuesta del SIRE)</div>', unsafe_allow_html=True)
archivos = st.file_uploader('Arrastre los XML, un ZIP, el Excel de compras y/o la propuesta del SIRE', type=['xml', 'zip', 'xlsx', 'txt'],
                            accept_multiple_files=True, label_visibility='collapsed')
st.caption('Si faltan XML, suba también el Excel del descargador (resultado_*.xlsx) y/o la propuesta del SIRE de SUNAT '
           '(el ZIP o el TXT "RUC-fecha-propuesta"). Nada se duplica: manda el XML, luego el Excel y luego el SIRE; '
           'de cada uno solo se agregan los comprobantes que faltan.')

periodo = ''
if archivos:
    lista = [(f.name, f.getvalue()) for f in archivos]
    meses = S.meses_en_archivos(lista)
    if meses:
        opciones_mes = [f'{m}  ({n} comprobantes)' for m, n in sorted(meses.items(), key=lambda x: -x[1])]
        elegido = st.selectbox('Mes a trabajar (todo lo que no sea de este mes se excluye del Excel)', opciones_mes)
        periodo = elegido.split()[0]
        if periodo not in S.tc_meses():
            st.error(f'No hay tipo de cambio cargado para {periodo}: la columna W del Excel quedará en blanco. Suba el PDF SUNAT de ese mes en la barra lateral antes de generar.')
        otros = sum(n for m, n in meses.items() if m != periodo)
        if otros:
            st.caption(f'Se excluirán {otros} comprobante(s) de otros meses; quedarán listados en la hoja EXCLUIDOS y en el reporte.')

with st.expander('Constancias de detracción (opcional): TXT/CSV/Excel de SUNAT o los PDF individuales, sueltos o en ZIP'):
    constancias_up = st.file_uploader('Constancias', type=['txt', 'csv', 'xlsx', 'xls', 'pdf', 'zip'], accept_multiple_files=True, label_visibility='collapsed')
    st.caption('Puede subir varios archivos a la vez y de varios meses (TXT, CSV, Excel, PDF o ZIP mezclados). Se cruzan por RUC del proveedor + serie + número y llenan las columnas U/V (y AO/AP) solo en las facturas afectas. Lo que no cruce se informa, nunca se inventa.')
    excluir_det = st.checkbox('Excluir del Excel las facturas con detracción que no tengan constancia de depósito (regla tributaria: sin depósito no hay crédito fiscal)', value=True)

if st.button('GENERAR PROPUESTA', type='primary', disabled=not archivos, use_container_width=True):
    with st.spinner('Leyendo XML y proponiendo cuentas…'):
        try:
            ss.lote = S.procesar(ruc, [(f.name, f.getvalue()) for f in archivos], cuenta_haber=cuenta_haber, periodo=periodo,
                                 usar_ia=usar_ia, excluir_bancos=excluir_bancos, alerta_monto=alerta_monto, umbral_activo=umbral_activo,
                                 constancias=[(f.name, f.getvalue()) for f in (constancias_up or [])] or None,
                                 excluir_detraccion_sin_constancia=excluir_det, glosa_ascii=glosa_ascii, incluir_notas_sin_ref=incluir_notas,
                                 cuenta_percepcion=cuenta_percepcion)
            ss.confirmado = False
        except Exception as ex:
            st.error(f'No se pudo procesar: {ex}')

lote = ss.lote
if not lote:
    st.stop()

# ----------------------------------------------------------------------------- resultados
r = lote.resumen
st.markdown('---')
st.subheader(f'{lote.empresa} · periodo {lote.periodo}')
n_det = sum(1 for p in lote.propuestas if p.c.tiene_detraccion or p.det_constancia)
n_det_exc = sum(1 for p in lote.propuestas if p.estado == 'excluido' and p.c.tiene_detraccion and 'constancia' in (p.motivo or '').lower())
n_act = sum(1 for p in lote.propuestas if p.estado in ('ok', 'revisar') and p.posible_activo)
m = st.columns(8)
m[0].metric('XML recibidos', r['total'])
m[1].metric('Contabilizados', r['ok'] + r['revisar'])
m[2].metric('🟢 Alta confianza', r['verde'])
m[3].metric('🟡 Revisar rápido', r['amarillo'])
m[4].metric('🔴 Revisión obligatoria', r['rojo'])
m[5].metric('Excluidos / dup.', r['excluidos'] + r['duplicados'] + r['errores'])
m[6].metric('Con detracción', n_det, help=f'{sum(1 for p in lote.propuestas if p.det_constancia)} con constancia cruzada · {n_det_exc} excluidas por falta de constancia')
n_glosa = sum(1 for p in lote.propuestas if p.glosa_revisar)
if n_glosa:
    st.info(f'{n_glosa} glosa(s) venían con caracteres dañados en el XML y se reconstruyeron para el PLE. '
            'Están en el filtro "Glosa reparada"; puede corregirlas a mano en la columna Glosa.')
if n_det_exc:
    st.warning(f'{n_det_exc} factura(s) con detracción quedaron FUERA del Excel por no tener constancia de depósito. Están en el filtro "Con detracción" y en la hoja EXCLUIDOS; cuando se pague la detracción, vuelva a generar con la constancia.')
m[7].metric('Posible activo fijo', n_act)
st.caption(lote.resumen_entrada)
if lote.faltan_xml:
    st.error(f'⚠ Falta el XML de {len(lote.faltan_xml)} comprobante(s): se subió la constancia de SUNAT (CDR), que no trae importes, '
             'en lugar de la factura. No están en el Excel de importación:\n\n' +
             '\n'.join(f'- RUC {r} · {s} · {f[8:10]}/{f[5:7]}/{f[:4]}  ({a})' for r, t, s, f, a in lote.faltan_xml) +
             '\n\nSuba el XML de la factura (portal del proveedor o SUNAT) o el Excel del descargador, que la completa.')
for _av in lote.avisos_entrada[:10]:
    st.warning(_av)
_ant = [p for p in lote.propuestas if p.mes_anterior and not p.descartado and p.estado == 'excluido']
_desc = sum(1 for p in lote.propuestas if p.descartado)
if _ant or _desc:
    st.warning((f'📅 {len(_ant)} comprobante(s) de meses anteriores NO van al Excel. Revíselos con el filtro "Meses anteriores": '
                'si alguno corresponde a este periodo, márquelo (Sel) → "Volver a incluir"; si no, "🗑 Descartar para siempre" '
                'y ya no volverá a aparecer.' if _ant else '📅 No hay comprobantes nuevos de meses anteriores por revisar.')
               + (f' ({_desc} descartado(s) antes, ocultos: están en "Excluidos").' if _desc else ''))
if lote.anulados:
    _con_xml = [a for a in lote.anulados if a[3]]
    st.error(f'⛔ {len(lote.anulados)} comprobante(s) ANULADO(S): el Excel o la propuesta del SIRE los trae con todos los importes en '
             'cero (dados de baja). No van al Excel de Contasis'
             + (f'; {len(_con_xml)} tenían XML con montos, ¡ojo!' if _con_xml else '') + ':\n\n'
             + '\n'.join(f'- RUC {r} · {s} · {fu}' + (' · el XML traía importes' if x else '') for r, s, fu, x in lote.anulados))
if lote.excel_completados or lote.sire_completados:
    st.info(f'{lote.excel_completados + lote.sire_completados} comprobante(s) vinieron solo del Excel o del SIRE (sin XML): no traen ítems, así que la cuenta sale del '
            'historial del proveedor o de su nombre. Revíselos con el filtro "Sin XML (Excel/SIRE)".')
n_red = sum(1 for p in lote.propuestas if p.estado in ('ok', 'revisar') and igv_reducido(p.c))
if n_red:
    st.info(f'{n_red} factura(s) con IGV distinto del 18 % (restaurantes/hoteles MYPE). Van con su tasa real en la columna AR y Contasis '
            'marca solo la casilla de IGV reducido; verifíquelas con el filtro "IGV ≠ 18%" o la hoja IGV DISTINTO 18% del Excel de revisión.')
if lote.constancias_sin_factura:
    st.warning(f'{len(lote.constancias_sin_factura)} constancia(s) de detracción no corresponden a ninguna factura del lote: ' +
               ', '.join(f'{c.numero} ({c.ruc_proveedor} {c.comprobante})' for c in lote.constancias_sin_factura[:8]) + ('…' if len(lote.constancias_sin_factura) > 8 else ''))

st.markdown('<div class="paso">Revise y corrija la cuenta directamente en la tabla (doble clic en la celda "Cuenta")</div>', unsafe_allow_html=True)

buscar = st.text_input('🔎 Buscar (RUC, proveedor, serie-número, importe, ítem, cuenta o su descripción)', key='buscar',
                       placeholder='ej. LIMA EXPRESA · 20100000002 · F255-04546768 · 6315094 · peaje',
                       help='Busca en todas las propuestas, sin importar el filtro de abajo. Varias palabras: deben estar todas.')
filtro = st.radio('Mostrar', ['Todos', 'Solo con observaciones', 'Solo 🔴/🟡', 'Solo 🟡', 'Solo 🔴', 'Solo 🟢', 'Con detracción', 'Posibles activos fijos', 'Glosa reparada', 'IGV ≠ 18%', 'Sin XML (Excel/SIRE)', 'Dólares', 'Meses anteriores', 'Excluidos'], horizontal=True, label_visibility='collapsed')


def _fila(p):
    c = p.c
    return {'id': p.id, 'Sel': p.id in ss.setdefault('sel', set()), '': p.semaforo, 'OK': p.revisado, 'Origen': {'excel': 'Excel', 'sire': 'SIRE'}.get(getattr(c, 'origen', 'xml'), 'XML'), 'Conf.': p.confianza if p.estado in ('ok', 'revisar') else float('nan'), 'Fecha': c.fecha_emision,
            'Comprobante': c.serie_numero or c.archivo[:30], 'Proveedor': c.nombre_emisor[:45] or (p.motivo[:45] if p.estado != 'ok' else ''), 'Mon.': c.moneda_codigo, 'Total': float(c.importe_total),
            'Descripción': (limpiar(c.lineas[0].descripcion, glosa_ascii, 60) + (' …' if len(c.lineas) > 1 else '')) if c.lineas else '',
            'TC': float(p.tc) if p.tc else float('nan'), 'Cuenta': p.cuenta, 'Cuenta (descripción)': p.cuenta_desc[:45], 'Fuente': p.fuente,
            'Detracción': (f'{p.c.detraccion_porcentaje}% S/ {p.c.detraccion_monto}' if p.c.tiene_detraccion else '') + (f' · const. {p.det_constancia} {p.det_fecha:%d/%m/%Y}' if p.det_constancia else ''),
            'Activo fijo': 'SÍ' if p.posible_activo else '',
            'IGV %': (f'{float(c.igv_tasa):g}' + (' ⚠' if igv_reducido(c) else '')) if c.igv else '',
            'Glosa': p.glosa, 'Regla': p.regla,
            'Alertas': ' | '.join(p.alertas) if p.alertas else (p.motivo if p.estado in ('excluido', 'duplicado', 'error') else ''),
            'Por qué': p.explicacion}


props = lote.propuestas
_fuera = [p for p in props if p.estado in ('excluido', 'duplicado', 'error')]
if filtro == 'Todos':
    # "Todos" = lo que va al Excel de Contasis; lo excluido (otro mes, bancos, por usted…) se ve en el filtro "Excluidos"
    props = [p for p in props if p.estado not in ('excluido', 'duplicado', 'error')]
    if _fuera:
        st.caption(f'⚪ {len(_fuera)} excluido(s)/duplicado(s) no se muestran aquí ni van al Excel. Véalos con el filtro "Excluidos".')
elif filtro == 'Solo 🟢':
    props = [p for p in props if p.semaforo == '🟢']
elif filtro == 'Solo con observaciones':
    props = [p for p in props if p.alertas or p.estado == 'revisar']
elif filtro == 'Solo 🔴/🟡':
    props = [p for p in props if p.semaforo in ('🔴', '🟡')]
elif filtro == 'Solo 🟡':
    props = [p for p in props if p.semaforo == '🟡']
elif filtro == 'Solo 🔴':
    props = [p for p in props if p.semaforo == '🔴']
elif filtro == 'Con detracción':
    props = [p for p in props if p.c.tiene_detraccion or p.det_constancia]
elif filtro == 'Posibles activos fijos':
    props = [p for p in props if p.estado in ('ok', 'revisar') and p.posible_activo]
elif filtro == 'Glosa reparada':
    props = [p for p in props if p.glosa_revisar]
elif filtro == 'IGV ≠ 18%':
    props = [p for p in props if p.estado in ('ok', 'revisar') and igv_reducido(p.c)]
elif filtro == 'Sin XML (Excel/SIRE)':
    props = [p for p in props if es_de_excel(p.c)]
elif filtro == 'Dólares':
    props = [p for p in props if p.estado in ('ok', 'revisar') and p.c.moneda_codigo != 'PEN']
elif filtro == 'Meses anteriores':
    props = [p for p in props if p.mes_anterior and not p.descartado]
elif filtro == 'Excluidos':
    props = [p for p in props if p.estado in ('excluido', 'duplicado', 'error')]

if buscar.strip():
    _pal = buscar.strip().upper().split()

    def _coincide(p) -> bool:
        c = p.c
        campos = ' '.join([c.ruc_emisor or '', c.nombre_emisor or '', c.serie_numero or '', f'{float(c.importe_total):.2f}',
                           p.cuenta or '', p.cuenta_desc or '', p.glosa or '', ' '.join(l.descripcion for l in c.lineas)]).upper()
        return all(w in campos for w in _pal)
    props = [p for p in lote.propuestas if _coincide(p)]
    st.caption(f'{len(props)} resultado(s) para "{buscar.strip()}" (en todas las propuestas).')


def etiqueta_cuenta(codigo) -> str:
    """'6315094 · OTROS GASTOS DE VIAJE…' para elegir escribiendo el código o parte del nombre."""
    if not codigo or not isinstance(codigo, str):
        return codigo or ''
    cu = plan.get(codigo) if plan else None
    return f'{codigo} · {cu.descripcion}' if cu else f'{codigo} · ⚠️ no está en el plan'


# solo cuentas de último nivel del plan de la empresa (+ las que ya traen las propuestas, para que se vean aunque falten)
ops_cuenta = [c.codigo for c in plan.hojas()] if plan else []
ops_cuenta += sorted({p.cuenta for p in props if p.cuenta} - set(ops_cuenta))

# ---- aprobar en bloque (arriba de la tabla, para que se vea sin bajar) ----
ss.setdefault('sel', set())
_aprobables = [p.id for p in props if p.estado in ('ok', 'revisar') and p.cuenta and not p.revisado]
_sel_vis = [i for i in _aprobables if i in ss.sel]
_hechas = [p.id for p in props if p.revisado]
_cambiables = [p.id for p in props if p.estado in ('ok', 'revisar')]
_sel_cambiables = [i for i in _cambiables if i in ss.sel]
_sel_reincluir = [p.id for p in props if p.excluido_manual and p.id in ss.sel]
_excl_manual = sum(1 for p in lote.propuestas if p.excluido_manual)
if props:
    with st.container(border=True):
        st.markdown('**Acciones en bloque** — apruebe, cambie la cuenta o excluya varias a la vez.')
        # 1) selección
        _visibles = [p.id for p in props]
        _n_sel = sum(1 for i in _visibles if i in ss.sel)
        s1, s2, s3 = st.columns([3, 3, 4])
        if s1.button(f'☑ Seleccionar las {len(_visibles)} que se muestran', disabled=_n_sel == len(_visibles), use_container_width=True,
                     help='Marca "Sel" en todas las filas visibles con el filtro y la búsqueda actuales. Luego puede desmarcar las que no quiera.'):
            ss.sel.update(_visibles)
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        if s2.button(f'☐ Quitar selección ({len(ss.sel)})', disabled=not ss.sel, use_container_width=True):
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        s3.caption(f'Seleccionadas: {_n_sel} de {len(_visibles)} visibles.')
        # 2) aprobar
        a1, a2, a4 = st.columns([3, 3, 4])
        if a1.button(f'✔ Aprobar TODAS las {len(_aprobables)} que se muestran', type='primary', disabled=not _aprobables,
                     use_container_width=True, help='Todas las filas visibles con el filtro y la búsqueda actuales (las que tienen cuenta).'):
            S.marcar_revisado(lote, _aprobables, True)
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        if a2.button(f'✔ Aprobar las {len(_sel_vis)} seleccionadas', disabled=not _sel_vis, use_container_width=True,
                     help='Marque la casilla "Sel" de las filas que quiera aprobar.'):
            S.marcar_revisado(lote, _sel_vis, True)
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        if _hechas and a4.button(f'↩ Desaprobar las {len(_hechas)} que se muestran', use_container_width=True,
                                 help='Quita la marca de aprobado a las filas visibles y les devuelve su confianza.'):
            S.marcar_revisado(lote, _hechas, False)
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        # 3) excluir
        e1, e2, e3 = st.columns([3, 3, 4])
        if e1.button(f'🚫 Excluir las {len(_sel_cambiables)} seleccionadas', disabled=not _sel_cambiables, use_container_width=True,
                     help='No van al Excel de Contasis; quedan en el filtro "Excluidos". Se puede deshacer.'):
            S.excluir_manual(lote, _sel_cambiables, True)
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        if e2.button(f'↩ Volver a incluir las {len(_sel_reincluir)} seleccionadas', disabled=not _sel_reincluir, use_container_width=True,
                     help='Para las excluidas por usted: filtro "Excluidos", marque "Sel" y use este botón.'):
            S.excluir_manual(lote, _sel_reincluir, False)
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            st.rerun()
        _sel_prov = [i for i in ss.sel if (q := lote.por_id(i)) and q.c.ruc_emisor]
        _n_prov = len({lote.por_id(i).c.ruc_emisor for i in _sel_prov})
        if e3.button(f'🚫 Excluir SIEMPRE a {_n_prov} proveedor(es) de las seleccionadas', disabled=not _n_prov, use_container_width=True,
                     help='Este mes y los siguientes, en esta empresa: sus comprobantes no van a la contabilidad. '
                          'La lista se ve y se corrige en la barra lateral ("Proveedores excluidos siempre").'):
            _noms = S.excluir_proveedores_siempre(lote, _sel_prov)
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            ss.msg_bloque = 'Excluidos siempre en esta empresa: ' + ', '.join(n.rstrip('.') for n in _noms) + '.'
            st.rerun()
        _sel_desc = [i for i in ss.sel if (q := lote.por_id(i)) and not q.descartado and q.estado in ('ok', 'revisar', 'excluido')
                     and (q.mes_anterior or q.excluido_manual or q.estado in ('ok', 'revisar'))]
        d1, d2 = st.columns([3, 7])
        if d1.button(f'🗑 Descartar para siempre las {len(_sel_desc)} seleccionadas', disabled=not _sel_desc, use_container_width=True,
                     help='Para comprobantes que no van nunca (p. ej. de meses anteriores que SUNAT sigue mostrando): no van al Excel '
                          'y en los meses siguientes ya no aparecen. Se deshace con "Volver a incluir" desde el filtro "Excluidos".'):
            _n = S.descartar(lote, _sel_desc)
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            ss.msg_bloque = f'{_n} comprobante(s) descartado(s) para siempre.'
            st.rerun()
        if _excl_manual:
            d2.caption(f'🚫 {_excl_manual} excluido(s) por usted o de meses anteriores. Véalos con los filtros "Meses anteriores" o "Excluidos".')
        # cambiar la cuenta de varias a la vez
        c1, c2, c3 = st.columns([4, 3, 3])
        _cta_bloque = c1.selectbox('Cambiar la cuenta en bloque', [c.codigo for c in plan.hojas()] if plan else [], index=None,
                                   format_func=etiqueta_cuenta, placeholder='Escriba el código o parte del nombre…',
                                   key=f'cta_bloque_{ss.get("rev_v", 0)}',
                                   help='Solo cuentas de último nivel del plan de la empresa. Queda como corrección (🟢 100 %) y se recuerda por proveedor.')
        c2.markdown('<div style="height:1.75rem"></div>', unsafe_allow_html=True)
        c3.markdown('<div style="height:1.75rem"></div>', unsafe_allow_html=True)

        def _poner_cuenta(ids):
            n_bloq = 0
            for i in ids:
                q = S.aplicar_correccion(lote, i, _cta_bloque)
                if q and any('bloqueada' in a for a in q.alertas):
                    n_bloq += 1
            ss.sel.clear()
            ss.rev_v = ss.get('rev_v', 0) + 1
            ss.msg_bloque = (f'Cuenta {etiqueta_cuenta(_cta_bloque)} puesta en {len(ids)} comprobante(s).'
                             + (f' ⚠ Está bloqueada por una regla: se registró, pero no se guardó en la memoria ({n_bloq}).' if n_bloq else ''))
            st.rerun()
        if c2.button(f'✏️ Poner en las {len(_cambiables)} que se muestran', disabled=not (_cta_bloque and _cambiables), use_container_width=True):
            _poner_cuenta(_cambiables)
        if c3.button(f'✏️ Poner en las {len(_sel_cambiables)} seleccionadas', disabled=not (_cta_bloque and _sel_cambiables), use_container_width=True):
            _poner_cuenta(_sel_cambiables)
        if ss.get('msg_bloque'):
            st.success(ss.pop('msg_bloque'))
        st.caption('Todo de una pasada: filtro "Todos" o "Solo 🔴/🟡" → Aprobar TODAS. Un bloque: use el filtro o el buscador '
                   '(p. ej. un proveedor) → Aprobar TODAS, o marque "Sel" en las filas → Aprobar las seleccionadas. '
                   'Una sola: casilla ✔ de la fila. Cambiar la cuenta de un bloque: elija la cuenta arriba y "Poner en…". '
                   'Sacar comprobantes de la contabilidad: marque "Sel" → Excluir.')

df = pd.DataFrame([_fila(p) for p in props])
if df.empty:
    st.info('Nada que mostrar con este filtro.')
else:
    editado = st.data_editor(
        df, hide_index=True, use_container_width=True, height=min(600, 60 + 35 * len(df)),
        column_config={
            'id': None,
            'Sel': st.column_config.CheckboxColumn('Sel', width='small', help='Seleccionar para "Aprobar las seleccionadas".'),
            '': st.column_config.TextColumn('', width='small'),
            'OK': st.column_config.CheckboxColumn('✔', width='small', help='Marque si revisó la cuenta y está bien: pasa a 🟢 100 % '
                                                                          'y el sistema lo recuerda para este proveedor.'),
            'Conf.': st.column_config.NumberColumn('Conf. %', width='small'),
            'Total': st.column_config.NumberColumn('Total', format='%.2f'),
            'TC': st.column_config.NumberColumn('TC', format='%.4f', width='small'),
            'Detracción': st.column_config.TextColumn('Detracción', width='medium'),
            'Activo fijo': st.column_config.TextColumn('Activo', width='small'),
            'Cuenta': (st.column_config.SelectboxColumn(
                'Cuenta ✏️', options=ops_cuenta, format_func=etiqueta_cuenta, width='large',
                help='Escriba el código o parte del nombre y elija una cuenta de último nivel del plan de la empresa. '
                     'El sistema la recordará para este proveedor.') if plan else
                       st.column_config.TextColumn('Cuenta ✏️', help='Escriba la cuenta correcta; el sistema la recordará para este proveedor.')),
            'Glosa': st.column_config.TextColumn('Glosa ✏️', width='large', help='Es el texto que irá al libro. Corríjalo si el XML venía dañado.'),
            'Regla': st.column_config.TextColumn('Regla', width='medium'),
            'Alertas': st.column_config.TextColumn('Alertas', width='large'),
            'Por qué': st.column_config.TextColumn('Por qué', width='large'),
        },
        disabled=[c for c in df.columns if c not in ('Cuenta', 'Glosa', 'OK', 'Sel')], key=f'editor_{filtro}_{buscar.strip().upper()}_{lote.generado.timestamp()}_{ss.get("rev_v", 0)}')

    cambios, cambios_glosa, marcas = 0, 0, 0
    for _, row in editado.iterrows():
        p = lote.por_id(row['id'])
        if not p:
            continue
        if bool(row['Sel']) != (row['id'] in ss.sel):
            (ss.sel.add if row['Sel'] else ss.sel.discard)(row['id'])
            marcas += 1
        if bool(row['OK']) != p.revisado and p.estado in ('ok', 'revisar') and p.cuenta:
            marcas += S.marcar_revisado(lote, [row['id']], bool(row['OK']))
        nueva = str(row['Cuenta'] or '').strip()
        if nueva != (p.cuenta or ''):
            if plan and nueva and not plan.existe(nueva):
                st.warning(f'{p.c.serie_numero}: la cuenta {nueva} no existe en el plan. Se aplica igual, revise.')
            S.aplicar_correccion(lote, row['id'], nueva)
            cambios += 1
        glosa_nueva = str(row['Glosa'] or '').strip()
        if glosa_nueva != (p.glosa or ''):
            S.corregir_glosa(lote, row['id'], glosa_nueva, glosa_ascii)
            cambios_glosa += 1
    if marcas:
        st.rerun()
    if cambios or cambios_glosa:
        if cambios:
            st.success(f'{cambios} cuenta(s) corregida(s) y aprendida(s) para la próxima vez.')
        if cambios_glosa:
            st.success(f'{cambios_glosa} glosa(s) corregida(s).')
        st.rerun()

    # ayuda para buscar cuentas del plan
    if plan:
        with st.expander('🔎 Buscar cuenta en el plan de la empresa'):
            q = st.text_input('Código o palabras de la descripción', placeholder='ej. combustible, 6371, mantenimiento')
            if q:
                for c in plan.buscar(q, 15):
                    st.write(f'`{c.codigo}` {c.descripcion}')

# ----------------------------------------------------------------------------- descargas
st.markdown('<div class="paso">Descargar</div>', unsafe_allow_html=True)
if not ss.get('confirmado'):
    S.confirmar_lote(lote)
    ss.confirmado = True
tag = f'{lote.ruc}_{lote.periodo}'
d1, d2, d3, d4 = st.columns(4)
lote.con_clasificacion = bool(con_clasificacion)
d1.download_button('📥 Excel NewContaSis (importar)', lote.excel_importacion(), f'NEWCONTASIS_COMPRAS_{tag}.xlsx',
                   'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True, type='primary')
d2.download_button('📋 Excel de revisión', lote.excel_revision(), f'REVISION_{tag}.xlsx',
                   'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', use_container_width=True)
d3.download_button('📝 Reporte de observaciones (.txt)', lote.reporte_txt(), f'REPORTE_REVISION_{tag}.txt', 'text/plain', use_container_width=True)
d4.download_button('🗜 Todo en ZIP', lote.zip_todo(), f'PROPUESTA_{tag}.zip', 'application/zip', use_container_width=True)

with st.expander('Ver reporte de observaciones'):
    st.code(lote.reporte_txt(), language=None)

st.caption(f'Almacén: {S.db.descripcion}')
