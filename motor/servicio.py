# -*- coding: utf-8 -*-
"""
motor/servicio.py — Orquestador: lo que la app (y la línea de comandos) llaman.

    from motor.servicio import Servicio
    s = Servicio()                                   # abre/crea la base de datos
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_xlsx=bytes)
    s.cargar_tc_pdf(bytes)                           # cada mes
    lote = s.procesar('20611889683', archivos=[(nombre, bytes), ...], cuenta_haber='4212')
    lote.excel_importacion(), lote.excel_revision(), lote.reporte_txt()
    s.aplicar_correccion(lote, id_propuesta, '6343094')   # aprende
"""
from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass, field
from datetime import datetime

from . import pcge, reglas as kb
from .clasificador import Contexto, Propuesta, procesar_lote, resumen
from .detracciones import Constancia, cruzar, leer_constancias
from .excel_entrada import clave, comprobante_desde_fila, es_de_excel, es_excel, leer_excel_compras
from .sire_entrada import es_sire, leer_propuesta_sire
from .excel_newcontasis import generar_excel_importacion, generar_excel_revision, importe_percepcion
from .historial import ResumenHistorial, leer_historial_excel
from .ia import crear_ia
from .memoria import Memoria
from .plan_cuentas import PlanCuentas, leer_plan_excel
from .reporte import generar_reporte_txt
from .tipo_cambio import leer_pdf_sunat, leer_tabla
from .xml_parser import Comprobante, parse_xml_bytes


def separar_archivos(archivos: list[tuple[str, bytes]]) -> tuple[list, list, list]:
    """Acepta .xml, .xlsx, el .txt de la propuesta del SIRE y .zip (con carpetas, que pueden traer cualquiera de ellos).
    Devuelve (xmls, excels, sires)."""
    xmls, excels, sires = [], [], []

    def _uno(nombre: str, data: bytes):
        base = nombre.split('/')[-1]
        if nombre.startswith('__MACOSX') or base.startswith(('~$', '.')):
            return
        if base.lower().endswith('.xml'):
            xmls.append((base, data))
        elif es_excel(base):
            excels.append((base, data))
        elif es_sire(base, data):
            sires.append((base, data))

    for nombre, data in archivos:
        if nombre.lower().endswith('.zip'):
            with zipfile.ZipFile(io.BytesIO(data)) as z:
                for n in z.namelist():
                    if not n.endswith('/'):
                        _uno(n, z.read(n))
        else:
            _uno(nombre, data)
    return xmls, excels, sires


def extraer_xml(archivos: list[tuple[str, bytes]]) -> list[tuple[str, bytes]]:
    """Acepta .xml sueltos y .zip (con carpetas); devuelve [(nombre, bytes)] solo de XML."""
    return separar_archivos(archivos)[0]


@dataclass
class Entrada:
    """Comprobantes del lote (XML + filas del Excel que no tienen XML) y cómo se combinaron."""
    comprobantes: list[Comprobante]
    n_xml: int = 0
    n_excel: int = 0                 # filas leídas de los Excel
    excel_cubiertos: int = 0         # filas que ya venían por XML (manda el XML)
    excel_completados: int = 0       # filas sin XML que se agregaron
    n_sire: int = 0                  # filas leídas de la propuesta del SIRE
    sire_cubiertos: int = 0          # ya venían por XML o por el Excel
    sire_completados: int = 0        # se agregaron desde el SIRE
    avisos: list[str] = field(default_factory=list)
    filas_cubiertas: dict = field(default_factory=dict)   # clave → fila del Excel de un comprobante que vino por XML
    faltan_xml: list = field(default_factory=list)        # CDR sin su factura: [(ruc, tipo, serie-número, fecha, archivo)]
    anulados: list = field(default_factory=list)          # [(ruc, serie-número, fuente, tenía XML con importes)]
    cdr_cubiertos: int = 0                                # CDR cuya factura sí llegó (por XML o por el Excel): se omiten


def _todo_en_cero(f: dict) -> bool:
    return all(abs(f.get(c, 0) or 0) < 0.005 for c in 'JKLMNOPQRS') and abs(f.get('AC', 0) or 0) < 0.005


def leer_entrada(archivos: list[tuple[str, bytes]]) -> Entrada:
    """XML + Excel del descargador. Si un comprobante llegó por las dos vías, MANDA EL XML (trae ítems, referencia
    de la nota de crédito, detracción, percepción, tasa de IGV); del Excel solo se agregan los que faltan."""
    xmls, excels, sires = separar_archivos(archivos)
    comps = [parse_xml_bytes(b, n) for n, b in xmls]
    e = Entrada(comprobantes=comps, n_xml=len(xmls))
    por_clave = {clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero): c for c in comps if not c.error}
    vistas = set()
    # Excel del descargador primero, luego la propuesta del SIRE: lo que ya llegó por XML (o por una fuente anterior)
    # no se duplica; solo se agregan los comprobantes que faltan.
    fuentes = [('excel', 'Excel', f, leer_excel_compras) for f in excels] + [('sire', 'SIRE', f, leer_propuesta_sire) for f in sires]
    for origen, etiqueta, (nombre, data), leer in fuentes:
        filas, avisos = leer(data, nombre)
        e.avisos += avisos
        if not filas and not avisos:
            e.avisos.append(f'{nombre}: no encontré comprobantes.')
        for f in filas:
            f['origen'] = origen
            if origen == 'sire':
                e.n_sire += 1
            else:
                e.n_excel += 1
            k = clave(f['ruc'], f['tipo'], f'{f["serie"]}-{f["numero"]}')
            if _todo_en_cero(f):
                # así reportan SUNAT y el descargador un comprobante dado de baja: anulado aunque el XML traiga montos
                fuente = f'{etiqueta} ({nombre} fila {f["fila"]})'
                ya = next((c for c in e.comprobantes if not c.error and clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero) == k), None)
                if ya is not None and not ya.anulado:
                    ya.anulado = fuente
                    e.anulados.append((f['ruc'], ya.serie_numero, fuente, ya.origen == 'xml' and float(ya.importe_total) != 0))
                elif ya is None and k not in vistas:
                    e.anulados.append((f['ruc'], f'{f["serie"]}-{f["numero"]}', fuente, False))
                vistas.add(k)
                continue
            if k in vistas:
                if origen == 'excel':
                    e.avisos.append(f'{nombre} fila {f["fila"]}: {f["serie"]}-{f["numero"]} de {f["ruc"]} está repetido en el Excel; se tomó una vez.')
                ya = next((c for c in e.comprobantes if not c.error and clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero) == k), None)
                if ya is not None and origen == 'sire' and f.get('periodo'):
                    ya.periodo_sire = f['periodo']
                if origen == 'sire':
                    e.sire_cubiertos += 1
                continue
            vistas.add(k)
            cx = por_clave.get(k)
            if cx is not None:
                if origen == 'sire':
                    e.sire_cubiertos += 1
                    cx.periodo_sire = f.get('periodo', '') or cx.periodo_sire
                else:
                    e.excel_cubiertos += 1
                    e.filas_cubiertas[k] = f
                tot = f['AC'] if cx.moneda_codigo == 'USD' and f['usd'] else f['S']
                mon = 'US$' if cx.moneda_codigo == 'USD' and f['usd'] else 'S/'
                xml_tot = float(cx.importe_total)
                if (cx.moneda_codigo == 'PEN' or f['usd']) and abs(xml_tot - tot) > 0.05 and not cx.aviso_excel:
                    cx.aviso_excel = (f'{etiqueta} ({nombre} fila {f["fila"]}) trae total {mon} {tot:,.2f} y el XML '
                                      f'{mon} {xml_tot:,.2f}: se usó el XML; revise cuál es el correcto.')
                continue
            e.comprobantes.append(comprobante_desde_fila(f))
            if origen == 'sire':
                e.sire_completados += 1
            else:
                e.excel_completados += 1
    # CDR (constancia de SUNAT): si su factura llegó por XML o por el Excel, sobra; si no, falta el XML de esa factura
    reales = {clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero) for c in e.comprobantes if not c.error}
    quedan = []
    for c in e.comprobantes:
        if getattr(c, 'es_cdr', False):
            if clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero) in reales:
                e.cdr_cubiertos += 1
                continue
            e.faltan_xml.append((c.ruc_emisor, c.tipo_codigo, c.serie_numero, c.fecha_emision, c.archivo))
        quedan.append(c)
    e.comprobantes[:] = quedan
    return e


@dataclass
class Lote:
    ruc: str
    empresa: str
    periodo: str
    cuenta_haber: str
    propuestas: list[Propuesta]
    alerta_monto: float
    tc_meses: list[str] = field(default_factory=list)
    generado: datetime = field(default_factory=datetime.now)
    usd_en_soles: bool = True
    cuenta_percepcion: str = '40113'
    incluir_notas_sin_ref: bool = False
    con_clasificacion: bool = False      # columna AV (clasificación de bienes y servicios): vacía salvo que se pida
    constancias_sin_factura: list = field(default_factory=list)
    n_constancias: int = 0
    n_xml: int = 0
    n_excel: int = 0
    excel_cubiertos: int = 0
    excel_completados: int = 0
    n_sire: int = 0
    sire_cubiertos: int = 0
    sire_completados: int = 0
    avisos_entrada: list = field(default_factory=list)
    faltan_xml: list = field(default_factory=list)
    anulados: list = field(default_factory=list)

    @property
    def resumen_entrada(self) -> str:
        partes = [f'XML: {self.n_xml}']
        if self.n_excel:
            partes.append(f'Excel: {self.n_excel} filas ({self.excel_cubiertos} ya estaban en los XML, '
                          f'{self.excel_completados} completados desde el Excel)')
        if self.n_sire:
            partes.append(f'SIRE: {self.n_sire} filas ({self.sire_cubiertos} ya estaban, {self.sire_completados} completados desde el SIRE)')
        if self.anulados:
            partes.append(f'Anulados (importes en cero): {len(self.anulados)}')
        return ' · '.join(partes)

    @property
    def resumen(self) -> dict:
        return resumen(self.propuestas)

    def por_id(self, pid: str) -> Propuesta | None:
        return next((p for p in self.propuestas if p.id == pid), None)

    def excel_importacion(self, con_cabecera: bool = False) -> bytes:
        return generar_excel_importacion(self.propuestas, self.cuenta_haber, con_cabecera=con_cabecera, usd_en_soles=self.usd_en_soles,
                                         cuenta_percepcion=self.cuenta_percepcion, con_clasificacion=self.con_clasificacion)

    def excel_revision(self) -> bytes:
        return generar_excel_revision(self.propuestas, self.cuenta_haber, self.empresa, self.periodo, usd_en_soles=self.usd_en_soles,
                                      cuenta_percepcion=self.cuenta_percepcion, con_clasificacion=self.con_clasificacion)

    def reporte_txt(self) -> str:
        return generar_reporte_txt(self.propuestas, self.empresa, self.ruc, self.periodo, self.cuenta_haber, self.alerta_monto, self.tc_meses, self.constancias_sin_factura, self.n_constancias)

    def zip_todo(self) -> bytes:
        buf = io.BytesIO()
        tag = f'{self.ruc}_{self.periodo}'.replace('/', '-').replace(' ', '_')
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
            z.writestr(f'NEWCONTASIS_COMPRAS_{tag}.xlsx', self.excel_importacion())
            z.writestr(f'REVISION_{tag}.xlsx', self.excel_revision())
            z.writestr(f'REPORTE_REVISION_{tag}.txt', self.reporte_txt())
        return buf.getvalue()


def _notas_del_excel(props: list[Propuesta], plan: PlanCuentas | None, glosa_ascii: bool = True):
    """Notas de crédito/débito que vinieron del Excel sin documento de referencia ni ítems: se buscan en el lote las
    facturas del mismo proveedor por el mismo importe. Se sugieren en la alerta (no se llenan X–AA: eso lo confirma
    la persona) y, si todas usan la misma cuenta, la nota toma esa cuenta (revierte el mismo gasto)."""
    for p in props:
        c = p.c
        if not (es_de_excel(c) and c.tipo_codigo in ('07', '08') and not c.doc_referencia and p.estado in ('ok', 'revisar')):
            continue
        cands = [q for q in props if q is not p and q.c.ruc_emisor == c.ruc_emisor and q.c.tipo_codigo in ('01', '03')
                 and q.c.moneda_codigo == c.moneda_codigo and abs(float(q.c.importe_total) - float(c.importe_total)) <= 0.05
                 and q.c.fecha_emision <= c.fecha_emision]
        if not cands:
            continue
        cands.sort(key=lambda q: q.c.fecha_emision, reverse=True)
        lista = ', '.join(f'{q.c.serie_numero} ({q.c.fecha_emision[8:10]}/{q.c.fecha_emision[5:7]})' for q in cands[:4])
        p.alertas.append(f'Posible comprobante que modifica (mismo proveedor e importe): {lista}. Confírmelo con la nota.')
        cuentas = {q.cuenta for q in cands if q.cuenta}
        if len(cuentas) == 1 and p.fuente not in ('memoria', 'regla', 'manual'):
            cuenta = cuentas.pop()
            if cuenta != p.cuenta:
                p.cuenta = cuenta
                cu = plan.get(cuenta) if plan else None
                p.cuenta_desc = cu.descripcion if cu else p.cuenta_desc
                p.av = pcge.av_por_cuenta(cuenta)
            p.fuente, p.confianza = 'nota', max(p.confianza, 85)
            p.explicacion = f'Nota sin ítems: se usa la cuenta {cuenta} de la factura del mismo proveedor e importe ({cands[0].c.serie_numero}).'
            if p.estado == 'revisar':
                p.estado = 'ok'
            if p.cuenta_desc:
                from .texto import normalizar
                pref = 'NOTA DE CREDITO' if c.tipo_codigo == '07' else 'NOTA DE DEBITO'
                p.glosa, _ = normalizar(f'{pref} {p.cuenta_desc}', glosa_ascii, 60)


def _notas_sin_referencia(props: list[Propuesta], incluir: bool = False):
    """Notas de crédito/débito: Contasis necesita la fecha, el tipo, la serie y el número del comprobante que modifican
    (X–AA). Se completan con lo que haya (XML, Excel o la factura original si vino en el mismo lote). Si aun así falta
    algo, la nota se deja fuera de la propuesta (se registra aparte), salvo que se pida incluirla."""
    from .excel_entrada import clave
    por_clave = {clave(q.c.ruc_emisor, q.c.tipo_codigo, q.c.serie_numero): q.c for q in props
                 if q.c.tipo_codigo in ('01', '03') and not q.c.error}
    for p in props:
        c = p.c
        if c.tipo_codigo not in ('07', '08') or p.estado not in ('ok', 'revisar'):
            continue
        if c.doc_referencia and (not c.ref_fecha or not c.ref_tipo):
            for tipo in ([c.ref_tipo] if c.ref_tipo else ['01', '03']):
                orig = por_clave.get(clave(c.ruc_emisor, tipo, c.doc_referencia))
                if orig:
                    c.ref_tipo = c.ref_tipo or orig.tipo_codigo
                    c.ref_fecha = c.ref_fecha or orig.fecha_emision
                    break
        if c.doc_referencia and not c.ref_tipo:
            c.ref_tipo = '03' if c.doc_referencia[:1].upper() == 'B' else '01'
        serie, _, numero = (c.doc_referencia or '').rpartition('-')
        falta = [n for n, v in (('serie y número', serie and numero), ('fecha', c.ref_fecha)) if not v]
        if not falta:
            continue
        nota = c.tipo_nombre.lower()
        if incluir:
            p.alertas.append(f'Incluida sin datos completos del comprobante que modifica (falta: {", ".join(falta)}): '
                             'complételos en Contasis.')
            continue
        sugerencia = next((a for a in p.alertas if a.startswith('Posible comprobante que modifica')), '')
        p.estado = 'excluido'
        p.motivo = (f'{nota.capitalize()} sin datos completos del comprobante que modifica (falta: {", ".join(falta)}'
                    + (f'; ref. {c.doc_referencia}' if c.doc_referencia else '') + '): no va al Excel, se registra aparte. '
                    'Para incluirla, marque "Incluir notas de crédito/débito sin referencia completa" y vuelva a generar.'
                    + (f' {sugerencia}' if sugerencia else ''))


def _clave_txt(c) -> str:
    from .excel_entrada import clave
    return '|'.join(clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero))


class Servicio:
    def __init__(self, ruta_db: str | None = None, api_key: str | None = None, url_db: str | None = None):
        self.db = Memoria(ruta_db, url=url_db)
        self.api_key = api_key

    # ---------- empresas ----------
    def empresas(self) -> list[dict]:
        return self.db.empresas()

    def registrar_empresa(self, ruc: str, nombre: str, plan_xlsx: bytes | None = None, cuenta_haber: str = '4212', alerta_monto: float = 20000) -> PlanCuentas | None:
        self.db.guardar_empresa(ruc, nombre, cuenta_haber, alerta_monto)
        if plan_xlsx:
            return self.actualizar_plan(ruc, plan_xlsx)
        return None

    def actualizar_plan(self, ruc: str, plan_xlsx: bytes) -> PlanCuentas:
        plan = leer_plan_excel(plan_xlsx)
        if not plan.cuentas:
            raise ValueError('No encontré cuentas en el archivo. Se espera el Excel "Plan de cuentas" exportado de NewContaSis (columnas CUENTA / DESCRIPCION).')
        self.db.guardar_plan(ruc, plan)
        return plan

    def plan(self, ruc: str) -> PlanCuentas | None:
        return self.db.plan(ruc)

    # ---------- tipo de cambio ----------
    def cargar_tc_pdf(self, data: bytes) -> int:
        return self.db.guardar_tc(leer_pdf_sunat(data))

    def cargar_tc_varios(self, archivos: list[tuple[str, bytes]]) -> tuple[int, list[str]]:
        """Varios PDF/Excel de golpe. Devuelve (días agregados, errores)."""
        n, errores = 0, []
        for nombre, data in archivos:
            try:
                n += self.cargar_tc_pdf(data) if nombre.lower().endswith('.pdf') else self.cargar_tc_tabla(data)
            except Exception as ex:
                errores.append(f'{nombre}: {ex}')
        return n, errores

    def cargar_tc_tabla(self, data: bytes) -> int:
        return self.db.guardar_tc(leer_tabla(data))

    def tc_meses(self) -> list[str]:
        return self.db.tc().meses_cargados()

    # ---------- historial opcional ----------
    def cargar_historial(self, ruc: str, data: bytes) -> ResumenHistorial:
        h = leer_historial_excel(data)
        self.db.guardar_historial_stats(ruc, dict(h.frecuencia_cuentas), h.descripciones)
        bloqueadas, filas, meses = set(), [], set()
        reglas = self.db.reglas(ruc)
        for ruc_prov, cnt in h.por_proveedor_mes.items():
            for (cuenta, mes), n in cnt.items():
                if kb.cuenta_bloqueada(cuenta, reglas):
                    bloqueadas.add(cuenta)
                    continue
                fam = pcge.familia_por_prefijo(cuenta)
                filas.append((ruc_prov, fam['prefijo'] if fam else cuenta[:3], cuenta, mes, n))
                meses.add(mes)
        # por mes: lo reciente pesa más (0.6 por cada mes atrás) y volver a subir un mes lo reemplaza, no lo duplica
        self.db.reemplazar_historial(ruc, filas, meses)
        h.cuentas_bloqueadas = sorted(bloqueadas)
        if h.cuenta_haber_habitual:
            e = self.db.empresa(ruc)
            if e and e['cuenta_haber'] == '4212' and h.cuenta_haber_habitual != '4212':
                pass  # no cambiamos la preferencia automáticamente; la app la muestra como sugerencia
        return h

    # ---------- base de conocimiento (reglas) ----------
    def reglas(self, ruc: str | None = None) -> list:
        return self.db.reglas(ruc)

    def guardar_regla(self, regla) -> int:
        problema = kb.validar(regla)
        if problema:
            raise ValueError(problema)
        return self.db.guardar_regla(regla)

    def eliminar_regla(self, id_regla: int):
        self.db.eliminar_regla(id_regla)

    # ---------- procesamiento ----------
    @staticmethod
    def meses_en_archivos(archivos: list[tuple[str, bytes]]) -> dict[str, int]:
        """'YYYY-MM' → cantidad de comprobantes, para elegir el mes a trabajar antes de procesar."""
        from collections import Counter
        cnt = Counter()
        for c in leer_entrada(archivos).comprobantes:
            if not c.error and c.fecha_emision:
                cnt[getattr(c, 'periodo_sire', '') or c.fecha_emision[:7]] += 1
        return dict(sorted(cnt.items()))

    def procesar(self, ruc: str, archivos: list[tuple[str, bytes]], cuenta_haber: str | None = None, periodo: str = '',
                 usar_ia: bool = True, excluir_bancos: bool = True, alerta_monto: float | None = None, umbral_ia: int = 90,
                 constancias: list[tuple[str, bytes]] | None = None, usd_en_soles: bool = True, umbral_activo: float = 1800,
                 excluir_detraccion_sin_constancia: bool = True, glosa_ascii: bool = True, cuenta_percepcion: str = '40113',
                 incluir_notas_sin_ref: bool = False) -> Lote:
        e = self.db.empresa(ruc) or {'nombre': ruc, 'cuenta_haber': '4212', 'alerta_monto': 20000}
        cuenta_haber = (cuenta_haber or e['cuenta_haber'] or '4212').strip()
        alerta_monto = alerta_monto if alerta_monto is not None else e['alerta_monto']
        plan = self.db.plan(ruc)
        ctx = Contexto(plan=plan, tc=self.db.tc(), memoria_proveedor=lambda rp: self.db.memoria_proveedor(ruc, rp),
                       historial_stats=self.db.historial_stats(ruc), cuenta_haber=cuenta_haber, alerta_monto=alerta_monto,
                       excluir_bancos=excluir_bancos, ia=crear_ia(self.api_key) if usar_ia else None, umbral_ia=umbral_ia,
                       reglas=self.db.reglas(ruc), glosa_ascii=glosa_ascii)
        entrada = leer_entrada(archivos)
        comps = entrada.comprobantes
        comps.sort(key=lambda c: (c.fecha_emision, c.serie_numero))
        if not periodo:   # mes con más comprobantes
            from collections import Counter
            cnt = Counter(c.fecha_emision[:7] for c in comps if c.fecha_emision)
            periodo = cnt.most_common(1)[0][0] if cnt else datetime.now().strftime('%Y-%m')
        ctx.periodo = periodo
        ctx.umbral_activo = umbral_activo
        props = procesar_lote(comps, ctx)
        lote = Lote(ruc=ruc, empresa=e['nombre'], periodo=periodo, cuenta_haber=cuenta_haber, propuestas=props,
                    alerta_monto=alerta_monto, tc_meses=ctx.tc.meses_cargados() if ctx.tc else [], usd_en_soles=usd_en_soles,
                    cuenta_percepcion=(cuenta_percepcion or '').strip(), n_xml=entrada.n_xml, n_excel=entrada.n_excel,
                    excel_cubiertos=entrada.excel_cubiertos, excel_completados=entrada.excel_completados,
                    n_sire=entrada.n_sire, sire_cubiertos=entrada.sire_cubiertos, sire_completados=entrada.sire_completados,
                    avisos_entrada=entrada.avisos, faltan_xml=entrada.faltan_xml,
                    anulados=entrada.anulados)
        for p in props:
            c = p.c
            if getattr(c, 'aviso_excel', ''):
                p.alertas.append(c.aviso_excel)
            # constancia de detracción que trae el Excel: para sus propias filas y para los XML que la tenían vacía
            f = c.excel if es_de_excel(c) else entrada.filas_cubiertas.get(clave(c.ruc_emisor, c.tipo_codigo, c.serie_numero))
            if f and f.get('det_constancia') and c.tiene_detraccion and not p.det_constancia:
                p.det_constancia = f['det_constancia']
                p.det_fecha = datetime.strptime(f['det_fecha'], '%Y-%m-%d').date() if f.get('det_fecha') else None
            # dólares del Excel: su TC es el que cuadra con sus importes en soles
            if es_de_excel(c) and c.moneda_codigo == 'USD' and f.get('tc', 0) > 1:
                p.tc = f['tc']
                p.alertas = [a for a in p.alertas if 'tipo de cambio' not in a.lower()]
        _notas_del_excel(props, plan, glosa_ascii)
        _notas_sin_referencia(props, incluir_notas_sin_ref)
        # anulados (Excel/SIRE en cero): fuera del Excel, aunque el XML traiga importes
        for p in props:
            if p.c.anulado and p.estado not in ('error', 'duplicado'):
                p.estado, p.mes_anterior = 'excluido', False
                p.motivo = (f'ANULADO: {p.c.anulado} lo trae con todos los importes en cero (comprobante dado de baja). '
                            'No va al Excel aunque el XML tenga montos.')
        # meses anteriores: fuera del Excel en su propia sección; los descartados antes, ocultos
        descartados = self.db.descartados(ruc)
        for p in props:
            if p.mes_anterior and p.estado in ('ok', 'revisar'):
                p.estado_antes, p.motivo_antes = p.estado, p.motivo
                p.estado, p.excluido_manual = 'excluido', True
                if _clave_txt(p.c) in descartados:
                    p.descartado = True
                    p.motivo = f'De un mes anterior ({p.c.fecha_emision}), descartado por usted antes. No va al Excel.'
                else:
                    p.motivo = (f'De un mes anterior ({p.c.fecha_emision}): no va al Excel. Si corresponde a este periodo, '
                                'selecciónelo y use "Volver a incluir"; si no, "Descartar para siempre".')
        excluidos = self.db.proveedores_excluidos(ruc)
        for p in props:
            if p.estado in ('ok', 'revisar') and p.c.ruc_emisor in excluidos and not p.mes_anterior:
                p.estado_antes, p.motivo_antes = p.estado, p.motivo
                p.estado, p.excluido_manual = 'excluido', True
                p.motivo = 'Proveedor excluido siempre en esta empresa (decidido por usted). Se puede quitar en la barra lateral.'
        lote.incluir_notas_sin_ref = incluir_notas_sin_ref
        if constancias:
            lista = leer_constancias(constancias)
            lote.n_constancias, lote.constancias_sin_factura = cruzar(props, lista)
        if excluir_detraccion_sin_constancia:
            # Regla tributaria: sin el depósito de la detracción no se puede usar el crédito fiscal → no entra al Excel.
            for p in props:
                if p.estado in ('ok', 'revisar') and p.c.tiene_detraccion and not p.det_constancia:
                    p.estado = 'excluido'
                    p.motivo = (f'Detracción {p.c.detraccion_porcentaje}% (S/ {p.c.detraccion_monto}) sin constancia de depósito: no se puede usar el IGV todavía. '
                                'Cuando tenga la constancia, vuelva a generar incluyéndola (o regístrela en el mes en que se pagó).')
                    p.alertas = [a for a in p.alertas if 'constancia' not in a.lower()]
        if lote.cuenta_percepcion:
            for p in props:
                if p.estado in ('ok', 'revisar') and importe_percepcion(p, lote.cuenta_percepcion):
                    c = p.c
                    p.alertas = [a for a in p.alertas if not a.startswith('Con percepción')]
                    p.alertas.append(f'Percepción S/ {c.percepcion_monto} → línea {lote.cuenta_percepcion} al Debe; Haber por S/ {c.percepcion_total}. '
                                     f'En Contasis, línea 401111: Otros T y C = 0 y Total = {c.importe_total} (la percepción no va en el Registro de Compras).')
                    if c.otros_tributos or c.otros_cargos:
                        p.alertas.append(f'Además trae otros tributos/cargos (S/ {c.otros_tributos + c.otros_cargos}): quedan en la misma cuenta '
                                         f'{lote.cuenta_percepcion}; revisar y separar a mano.')
        r = lote.resumen
        self.db.registrar_lote(ruc, periodo, r['total'], r['ok'], r['excluidos'], r['revisar'], r)
        return lote

    def aplicar_correccion(self, lote: Lote, pid: str, cuenta: str, aprender: bool = True) -> Propuesta | None:
        """Cambio manual de cuenta hecho por la persona. Queda en la memoria proveedor + concepto."""
        p = lote.por_id(pid)
        if not p:
            return None
        cuenta = (cuenta or '').strip()
        p.cuenta, p.fuente, p.confianza = cuenta, 'manual', 100
        plan = self.db.plan(lote.ruc)
        cu = plan.get(cuenta) if plan else None
        p.cuenta_desc = cu.descripcion if cu else ''
        p.av = pcge.av_por_cuenta(cuenta)
        if p.estado == 'revisar' and cuenta:
            p.estado = 'ok'
        bloqueo = kb.cuenta_bloqueada(cuenta, self.db.reglas(lote.ruc))
        if bloqueo:
            p.alertas = [a for a in p.alertas if 'bloqueada' not in a] + [
                f'ATENCIÓN: {cuenta} está bloqueada ({bloqueo.nombre}). {bloqueo.nota[:160]} '
                f'Se registró porque usted la escribió, pero no se guardará en la memoria.']
            aprender = False
        if aprender and cuenta and p.c.ruc_emisor:
            self.db.aprender(lote.ruc, p.c.ruc_emisor, p.concepto or (pcge.familia_por_prefijo(cuenta) or {}).get('prefijo', cuenta[:3]), cuenta,
                             origen='correccion', mes=lote.periodo)
        return p

    def excluir_manual(self, lote: Lote, pids: list[str], excluir: bool = True) -> int:
        """La persona saca comprobantes de la propuesta (no corresponden, ya se registraron, etc.): pasan a "Excluidos"
        y no van al Excel. Con excluir=False vuelven al estado que tenían. No se aprende nada en la memoria."""
        n = 0
        for pid in pids:
            p = lote.por_id(pid)
            if not p:
                continue
            if excluir and not p.excluido_manual and p.estado in ('ok', 'revisar'):
                p.estado_antes, p.motivo_antes = p.estado, p.motivo
                p.estado, p.motivo, p.excluido_manual = 'excluido', 'Excluido por usted (no va a la contabilidad).', True
                n += 1
            elif not excluir and p.excluido_manual:
                p.estado, p.motivo, p.excluido_manual = p.estado_antes or 'ok', p.motivo_antes, False
                if p.descartado:
                    self.db.quitar_descartados(lote.ruc, [_clave_txt(p.c)])
                    p.descartado = False
                if p.mes_anterior:
                    p.alertas.append(f'De un mes anterior ({p.c.fecha_emision}), incluido por usted en este periodo.')
                n += 1
        return n

    def descartar(self, lote: Lote, pids: list[str]) -> int:
        """Comprobantes que no van (típicamente de meses anteriores que SUNAT sigue mostrando hasta 12 meses): se excluyen
        y se recuerdan, así en los meses siguientes ya no aparecen en "Meses anteriores"."""
        claves = {}
        for pid in pids:
            p = lote.por_id(pid)
            if not p or p.descartado:
                continue
            if p.estado in ('ok', 'revisar'):
                self.excluir_manual(lote, [pid], True)
            p.descartado = True
            p.motivo = f'Descartado por usted ({p.c.fecha_emision}). No va al Excel ni se vuelve a mostrar.'
            claves[_clave_txt(p.c)] = f'{p.c.nombre_emisor} {p.c.serie_numero} {p.c.fecha_emision}'
        if claves:
            self.db.descartar(lote.ruc, claves)
        return len(claves)

    def excluir_proveedores_siempre(self, lote: Lote, pids: list[str]) -> list[str]:
        """Los proveedores de estas filas no van nunca a la contabilidad de la empresa: se guardan y se excluyen ya
        todas sus filas del lote. Devuelve los nombres."""
        nombres = {}
        for pid in pids:
            p = lote.por_id(pid)
            if p and p.c.ruc_emisor:
                nombres[p.c.ruc_emisor] = p.c.nombre_emisor
        for rp, nom in nombres.items():
            self.db.excluir_proveedor(lote.ruc, rp, nom)
        ids = [p.id for p in lote.propuestas if p.c.ruc_emisor in nombres]
        self.excluir_manual(lote, ids, True)
        for p in lote.propuestas:
            if p.c.ruc_emisor in nombres and p.excluido_manual:
                p.motivo = 'Proveedor excluido siempre en esta empresa (decidido por usted). Se puede quitar en la barra lateral.'
        return sorted(nombres.values())

    def marcar_revisado(self, lote: Lote, pids: list[str], revisado: bool = True) -> int:
        """La persona revisó estas propuestas y la cuenta está bien: pasan a 🟢 100 % sin cambiar la cuenta, y la
        memoria proveedor + concepto lo aprende (como una corrección), así el próximo mes salen solas en verde.
        Con revisado=False se quita la marca y vuelve la confianza que tenía."""
        n = 0
        reglas = self.db.reglas(lote.ruc)
        for pid in pids:
            p = lote.por_id(pid)
            if not p or p.estado not in ('ok', 'revisar') or not p.cuenta or p.revisado == revisado:
                continue
            if revisado:
                p.confianza_original = p.confianza
                p.revisado, p.confianza = True, 100
                if p.estado == 'revisar':
                    p.estado = 'ok'
                if p.fuente != 'manual' and p.c.ruc_emisor and not kb.cuenta_bloqueada(p.cuenta, reglas):
                    self.db.aprender(lote.ruc, p.c.ruc_emisor, p.concepto or (pcge.familia_por_prefijo(p.cuenta) or {}).get('prefijo', p.cuenta[:3]),
                                     p.cuenta, origen='revisado', mes=lote.periodo)
            else:
                p.revisado = False
                p.confianza = p.confianza_original if p.confianza_original is not None else p.confianza
            n += 1
        return n

    def corregir_glosa(self, lote: Lote, pid: str, glosa: str, ascii_estricto: bool = True):
        """La persona editó la glosa en la tabla: se limpia igual que las automáticas y se da por buena."""
        from .texto import normalizar
        p = lote.por_id(pid)
        if not p:
            return None
        p.glosa, perdida = normalizar(glosa, ascii_estricto, 60)
        if not perdida:
            p.glosa_revisar = False
            p.alertas = [a for a in p.alertas if 'glosa' not in a.lower()]
        return p

    def confirmar_lote(self, lote: Lote):
        """Al descargar: todo lo aceptado sin cambios también refuerza la memoria (proveedor+concepto)."""
        for p in lote.propuestas:
            if p.estado == 'ok' and p.cuenta and p.c.ruc_emisor and p.fuente not in ('manual', 'regla') and not p.revisado \
                    and not kb.cuenta_bloqueada(p.cuenta, self.db.reglas(lote.ruc)):
                self.db.aprender(lote.ruc, p.c.ruc_emisor, p.concepto, p.cuenta, origen='confirmado', mes=lote.periodo)
