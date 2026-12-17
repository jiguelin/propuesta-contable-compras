from motor.xml_parser import parse_xml_bytes
from decimal import Decimal
import io
import re
# -*- coding: utf-8 -*-
"""Pruebas del motor (sin Streamlit, sin IA):  python -m pytest -q"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import openpyxl  # noqa: E402

from motor.excel_newcontasis import CABECERAS  # noqa: E402
from motor.plan_cuentas import Cuenta, PlanCuentas  # noqa: E402
from motor.servicio import Servicio  # noqa: E402
from motor.tipo_cambio import HistorialTC, leer_pdf_sunat  # noqa: E402
from motor.xml_parser import parse_xml  # noqa: E402

DATOS = Path(__file__).parent / 'datos'


def plan_minimo() -> bytes:
    """Plan de cuentas genérico (cuenta | descripción) en Excel."""
    import io
    wb = openpyxl.Workbook()
    ws = wb.active
    for cod, desc in [('4212', 'EMITIDAS'), ('1011', 'CAJA MN'), ('6343094', 'MANTENIMIENTO PPE - ADM'), ('6343093', 'MANTENIMIENTO PPE - CDS'),
                      ('603202521', 'SUMINISTROS COMBUSTIBLES'), ('6560094', 'SUMINISTROS - ADM'), ('6391094', 'GASTOS BANCARIOS - ADM'), ('33611', 'EQUIPO DE COMPUTO')]:
        ws.append([cod, desc])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_parser_detraccion_usd():
    c = parse_xml(DATOS / '20100000001-01-F001-000123.xml')
    assert not c.error and c.tipo_codigo == '01' and c.moneda_codigo == 'USD'
    assert c.tiene_detraccion and float(c.detraccion_porcentaje) == 12 and c.detraccion_cuenta == '00-000-123456'
    assert float(c.igv) == 180 and float(c.importe_total) == 1180 and c.forma_pago == 'Credito'


def test_tipo_cambio_pdf_y_fallback():
    tc = HistorialTC(leer_pdf_sunat((DATOS / 'tipocambio_2026-05.pdf').read_bytes()))
    assert len(tc) == 31
    t, exacto = tc.buscar('2026-05-17')
    assert exacto and t.venta == 3.435
    t, exacto = tc.buscar('2026-06-02')      # sin publicación → último publicado (31/05)
    assert not exacto and t.fecha.day == 31


def test_plan_busqueda_y_hojas():
    p = PlanCuentas([Cuenta('63', 'GASTOS'), Cuenta('634', 'MANT'), Cuenta('6343094', 'MANTENIMIENTO ADM')])
    p.reindex()
    assert not p.get('63').es_hoja and p.get('6343094').es_hoja
    assert [c.codigo for c in p.con_prefijo('634')] == ['6343094']
    assert p.buscar('manten')[0].codigo in ('634', '6343094')


def test_flujo_completo_y_aprendizaje(tmp_path):
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    s.cargar_tc_pdf((DATOS / 'tipocambio_2026-05.pdf').read_bytes())
    archivos = [(f.name, f.read_bytes()) for f in DATOS.glob('*.xml')]
    lote = s.procesar('20611889683', archivos, cuenta_haber='4212', usar_ia=False, excluir_detraccion_sin_constancia=False)
    por_ruc = {p.c.ruc_emisor: p for p in lote.propuestas}
    banco, serv = por_ruc['20100047218'], por_ruc['20100000001']
    assert banco.estado == 'excluido' and 'Banco' in banco.motivo
    assert serv.estado in ('ok', 'revisar') and serv.cuenta.startswith('6343') and serv.tc == 3.435
    assert any('detracción' in a for a in serv.alertas)

    # Excel de importación: 2 filas (servicio USD + laptop), 50 columnas, cuenta del haber en AH, régimen 1 en AK, moneda D
    wb = openpyxl.load_workbook(filename=_bytes_io(lote.excel_importacion()))
    ws = wb.active
    assert ws.max_row == 2 and ws.max_column == len(CABECERAS) == 50
    fila = next([c.value for c in r] for r in ws.iter_rows() if r[7].value == '20100000001')
    assert fila[2] == '01' and fila[3] == 'F001' and fila[5] == '000123' and fila[27] == 'D' and fila[22] == 3.435
    assert fila[31] == serv.cuenta and fila[33] == '4212' and fila[36] == 1 and fila[30] == 'CRE'

    # corrección manual → memoria → segundo lote sale con alta confianza
    s.aplicar_correccion(lote, serv.id, '6343093')
    lote2 = s.procesar('20611889683', archivos, cuenta_haber='1011', usar_ia=False, excluir_detraccion_sin_constancia=False)
    serv2 = {p.c.ruc_emisor: p for p in lote2.propuestas}['20100000001']
    assert serv2.cuenta == '6343093' and serv2.fuente == 'memoria' and serv2.confianza >= 92
    assert 'RESUMEN' in lote2.reporte_txt() and lote2.zip_todo()


def _bytes_io(b: bytes):
    import io
    return io.BytesIO(b)


def test_periodo_constancias_activo_y_usd(tmp_path):
    from datetime import date
    from motor.tipo_cambio import TC
    from motor.excel_newcontasis import fila_newcontasis
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    s.db.guardar_tc([TC(date(2026, 5, d), 3.50, 3.52) for d in range(1, 32)])
    archivos = [(f.name, f.read_bytes()) for f in DATOS.glob('*.xml')]
    txt = ('Numero Constancia|RUC Proveedor|Fecha Pago|Monto Deposito|Serie de Comprobante|Numero de Comprobante|\n'
           '312739411|20100000001|20/05/2026|420.00|F001|00000123|\n999|20999999999|20/05/2026|1.00|F001|1|\n').encode()
    lote = s.procesar('20611889683', archivos, cuenta_haber='4212', usar_ia=False, periodo='2026-05', constancias=[('c.txt', txt)])
    por_ruc = {p.c.ruc_emisor: p for p in lote.propuestas}
    serv = por_ruc['20100000001']
    assert serv.det_constancia == '312739411' and serv.det_fecha == date(2026, 5, 20)
    assert lote.n_constancias == 1 and [c.numero for c in lote.constancias_sin_factura] == ['999']
    fila = fila_newcontasis(serv, '4212')
    assert fila[20] == '312739411' and fila[22] == 3.52 and fila[27] == 'D'
    assert fila[9] == 3520.0 and fila[18] == round(1180 * 3.52, 2) and fila[28] == 1180.0   # USD → soles en J..S, USD en AC
    lap = por_ruc['20100000002']
    assert lap.posible_activo and any('ACTIVO FIJO' in a for a in lap.alertas)
    assert fila_newcontasis(lap, '4212')[22] == 3.52                                          # TC también para soles
    # sin constancia → la factura con detracción queda fuera del Excel (regla tributaria)
    lote3 = s.procesar('20611889683', archivos, cuenta_haber='4212', usar_ia=False, periodo='2026-05')
    serv3 = {p.c.ruc_emisor: p for p in lote3.propuestas}['20100000001']
    assert serv3.estado == 'excluido' and 'constancia' in serv3.motivo
    import openpyxl, io
    ws = openpyxl.load_workbook(io.BytesIO(lote3.excel_importacion())).active
    assert ws.max_row == 1 and ws['H1'].value == '20100000002' and ws['W1'].value == 3.52


def test_glosa_limpia_para_ple():
    from motor.texto import normalizar
    danada = 'COMPRA ACTUALIZACI\u00c3\u00af\u00c2\u00bf\u00c2\u00bdN DEL SISTEMA DE GESTI\u00c3\u00af\u00c2\u00bf\u00c2\u00bdN'
    limpia, perdida = normalizar(danada)
    assert limpia == 'COMPRA ACTUALIZACION DEL SISTEMA DE GESTION' and perdida
    assert normalizar('COMPRA DE A\u00d1O NUEVO / DISE\u00d1O GR\u00c1FICO')[0] == 'COMPRA DE ANO NUEVO / DISENO GRAFICO'
    assert normalizar('COMISI\u00c3\u00b3N POR TRANSFERENCIA')[0] == 'COMISION POR TRANSFERENCIA'
    # nada fuera del juego de caracteres seguro para el PLE
    assert all(ch in "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 .,-/()#%+&:'\"\u00b0\u00ba\u00aa" for ch in limpia)


def test_bloqueo_6399_y_regla_manda(tmp_path):
    import io
    from motor.reglas import Regla
    wb = openpyxl.Workbook()
    ws = wb.active
    for cod, desc in [('4212', 'EMITIDAS'), ('6399094', 'OTROS SERVICIOS - ADM'), ('6381094', 'CONTRATISTAS - ADM'), ('60919', 'OTROS COSTOS')]:
        ws.append([cod, desc])
    buf = io.BytesIO()
    wb.save(buf)
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20999999999', 'JOYAS SAC', buf.getvalue())
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_text(encoding='utf-8').replace('LAPTOP LENOVO THINKPAD 16GB', 'LIMPIEZA DE 15 ARETES DE PLATA')
    lote = s.procesar('20999999999', [('a.xml', xml.encode())], cuenta_haber='4212', usar_ia=False)
    p = lote.propuestas[0]
    assert not p.cuenta.startswith('6399') and p.cuenta == '6381094'      # nunca 6399, aunque esté en el plan
    s.guardar_regla(Regla(ruc='20999999999', tipo='cuenta', nombre='Acondicionamiento = costo (NIC 2)',
                          palabras='LIMPIEZA,PULIDO', cuenta='60919', nota='NIC 2'))
    p = s.procesar('20999999999', [('a.xml', xml.encode())], cuenta_haber='4212', usar_ia=False).propuestas[0]
    assert p.cuenta == '60919' and p.fuente == 'regla' and p.confianza == 97   # la regla manda
    # corrección manual a una cuenta bloqueada: se respeta, se avisa, pero no se aprende
    lote2 = s.procesar('20999999999', [('a.xml', xml.encode())], cuenta_haber='4212', usar_ia=False)
    s.aplicar_correccion(lote2, lote2.propuestas[0].id, '6399094')
    assert any('bloqueada' in a for a in lote2.propuestas[0].alertas)
    assert s.db.memoria_completa('20999999999') == []


def test_excluye_operaciones_del_sistema_financiero(tmp_path):
    """Facturas de bancos/cajas por intereses (tipo de operación 21xx) nunca entran, aunque el RUC no esté en la lista."""
    base = (DATOS / '20100000002-01-F001-000777.xml').read_text(encoding='utf-8')
    interes = (base.replace('listID="1001"', 'listID="2100"').replace('<cbc:InvoiceTypeCode>', '<cbc:InvoiceTypeCode listID="2100">')
                   .replace('20100000002', '20999888777').replace('TIENDAS TECNO SAC', 'CAJA DESCONOCIDA SA')
                   .replace('LAPTOP LENOVO THINKPAD 16GB', 'PAGO INTERES PRESTAMO'))
    if 'listID="2100"' not in interes:
        interes = interes.replace('<cbc:InvoiceTypeCode', '<cbc:InvoiceTypeCode listID="2100"', 1)
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    p = s.procesar('20611889683', [('i.xml', interes.encode())], cuenta_haber='4212', usar_ia=False).propuestas[0]
    assert p.estado == 'excluido' and '2100' in p.motivo


def test_percepcion_va_a_40113_como_otros_tributos(tmp_path):
    """Factura con percepción: R = percepción, AG = 40113, S = total pagado; sin la opción, como antes."""
    from motor.excel_newcontasis import fila_newcontasis
    base = (DATOS / '20100000002-01-F001-000777.xml').read_text(encoding='utf-8')
    total = re.search(r'<cbc:PayableAmount[^>]*>([^<]+)', base).group(1)
    perc = f"{float(total) * 0.02:.2f}"
    cargo = ('<cac:AllowanceCharge><cbc:ChargeIndicator>true</cbc:ChargeIndicator><cbc:AllowanceChargeReasonCode>51</cbc:AllowanceChargeReasonCode>'
             f'<cbc:MultiplierFactorNumeric>0.02</cbc:MultiplierFactorNumeric><cbc:Amount currencyID="PEN">{perc}</cbc:Amount>'
             f'<cbc:BaseAmount currencyID="PEN">{total}</cbc:BaseAmount></cac:AllowanceCharge>')
    xml = base.replace('<cac:TaxTotal>', cargo + '<cac:TaxTotal>', 1)
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    lote = s.procesar('20611889683', [('p.xml', xml.encode())], cuenta_haber='1011', usar_ia=False)
    p = lote.propuestas[0]
    assert p.c.tiene_percepcion and float(p.c.percepcion_monto) == float(perc)
    f = fila_newcontasis(p, '1011', cuenta_percepcion='40113')
    assert f[17] == float(perc) and f[32] == '40113' and round(f[18] - f[17], 2) == float(total)
    assert any('Otros T y C = 0' in a for a in p.alertas)
    sin = fila_newcontasis(p, '1011')
    assert sin[17] == 0.0 and sin[32] == '' and sin[18] == float(total)
    wb = openpyxl.load_workbook(io.BytesIO(lote.excel_revision()))
    assert 'PERCEPCIONES' in wb.sheetnames


def test_igv_tasa_reducida_va_en_AR(tmp_path):
    """Restaurante MYPE al 10.5 %: AR = 10.50 (Contasis marca la casilla), alerta; una factura normal sigue con 18."""
    from motor.excel_newcontasis import fila_newcontasis
    base = (DATOS / '20100000002-01-F001-000777.xml').read_text(encoding='utf-8')
    normal = Servicio(ruta_db=tmp_path / 'n.db')
    normal.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    pn = normal.procesar('20611889683', [('n.xml', base.encode())], cuenta_haber='1011', usar_ia=False).propuestas[0]
    assert float(pn.c.igv_tasa) == 18.0 and fila_newcontasis(pn, '1011')[43] == 18.0
    # mismo comprobante recalculado al 10.5 % (sin Percent en el XML: se deduce de IGV / base)
    grav = pn.c.gravadas
    igv = (grav * Decimal('0.105')).quantize(Decimal('0.01'))
    xml = re.sub(r'<cbc:Percent>[^<]*</cbc:Percent>', '', base)
    xml = xml.replace(f'>{pn.c.igv:.2f}<', f'>{igv:.2f}<').replace(f'>{pn.c.importe_total:.2f}<', f'>{grav + igv:.2f}<')
    s = Servicio(ruta_db=tmp_path / 'r.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    p = s.procesar('20611889683', [('r.xml', xml.encode())], cuenta_haber='1011', usar_ia=False).propuestas[0]
    assert float(p.c.igv_tasa) == 10.5
    assert fila_newcontasis(p, '1011')[43] == 10.5
    assert any('10.5%' in a for a in p.alertas)


def _excel_descargador(filas: list[list]) -> bytes:
    """Excel como el resultado_*.xlsx del descargador: hoja Comprobantes, cabeceras arriba, datos desde la fila 4 (A–AX)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Comprobantes'
    ws.append(['REGISTRO DE COMPRAS'])
    ws.append([])
    ws.append(['Fecha', 'Venc', 'Tipo', 'Serie', 'Año', 'Número', 'TipoDoc', 'RUC', 'Razón social', 'Base', 'IGV'])
    for f in filas:
        r = [None] * 50
        for col, v in f.items():
            r[openpyxl.utils.column_index_from_string(col) - 1] = v
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_excel_completa_los_xml_que_faltan_sin_duplicar(tmp_path):
    """XML + Excel: lo que está en los dos no se duplica (manda el XML); del Excel entran los que faltan; NC en positivo."""
    from datetime import datetime as dt
    from motor.excel_newcontasis import fila_newcontasis
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    excel = _excel_descargador([
        # el mismo comprobante del XML (número con ceros distintos, total distinto → aviso)
        {'A': dt(2026, 5, 17), 'C': '01', 'D': 'F001', 'F': '777', 'G': '6', 'H': '20100000002', 'I': 'TIENDAS TECNO SAC',
         'J': 3000, 'K': 540, 'S': 3545, 'W': 1},
        # factura sin XML
        {'A': dt(2026, 5, 20), 'C': '01', 'D': 'E001', 'F': '55', 'G': '6', 'H': '20100000002', 'I': 'TIENDAS TECNO SAC',
         'J': 500, 'K': 90, 'S': 590, 'W': 1},
        # nota de crédito sin XML, en negativo y sin referencia
        {'A': dt(2026, 5, 22), 'C': '07', 'D': 'E001', 'F': '9', 'G': '6', 'H': '20100000002', 'I': 'TIENDAS TECNO SAC',
         'J': -500, 'K': -90, 'S': -590, 'W': 1},
    ])
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    lote = s.procesar('20611889683', [('a.xml', xml), ('resultado_x.xlsx', excel)], cuenta_haber='4212', usar_ia=False)
    assert (lote.n_xml, lote.n_excel, lote.excel_cubiertos, lote.excel_completados) == (1, 3, 1, 2)
    por_num = {p.c.serie_numero: p for p in lote.propuestas}
    assert len(lote.propuestas) == 3
    assert por_num['F001-000777'].c.origen == 'xml'
    assert any('Excel' in a and '3,545.00' in a for a in por_num['F001-000777'].alertas)
    fac, nc = por_num['E001-55'], por_num['E001-9']
    assert fac.c.origen == nc.c.origen == 'excel'
    assert float(nc.c.importe_total) == 590.0 and float(nc.c.igv) == 90.0
    f = fila_newcontasis(nc, '4212')
    assert f[2] == '07' and f[9] == 500.0 and f[10] == 90.0 and f[18] == 590.0
    assert any('sin documento de referencia' in a for a in nc.alertas)
    assert any('E001-55' in a for a in nc.alertas)              # posible factura que modifica
    assert nc.cuenta == fac.cuenta
    assert Servicio.meses_en_archivos([('a.xml', xml), ('resultado_x.xlsx', excel)]) == {'2026-05': 3}


def test_memoria_lo_reciente_pesa_mas(tmp_path):
    """Un proveedor registrado mucho tiempo en una cuenta y corregido el último mes: gana lo reciente."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    for mes in ('2026-05', '2026-06', '2026-07'):
        s.db.aprender('20611889683', '20999999999', '656', '6560094', origen='historial', veces=2, mes=mes)
    s.db.aprender('20611889683', '20999999999', '656', '6343094', origen='historial', veces=2, mes='2026-10')
    m = s.db.memoria_proveedor('20611889683', '20999999999')
    assert m[0]['cuenta'] == '6343094' and m[0]['ultima'] == '2026-10'
    assert m[1]['veces'] == 6                                   # más usos, pero antiguos
    # volver a subir el mismo Diario no duplica
    filas = [('20888888888', '656', '6560094', '2026-09', 3)]
    s.db.reemplazar_historial('20611889683', filas, {'2026-09'})
    s.db.reemplazar_historial('20611889683', filas, {'2026-09'})
    assert s.db.memoria_proveedor('20611889683', '20888888888')[0]['veces'] == 3


def test_marcar_revisado_pasa_a_verde_y_aprende(tmp_path):
    """Revisar y aprobar sin cambiar la cuenta: 🟢 100 %, se recuerda por proveedor y se puede deshacer."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    lote = s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False)
    p = lote.propuestas[0]
    cuenta, conf = p.cuenta, p.confianza
    antes = sum(m['veces'] for m in s.db.memoria_proveedor('20611889683', p.c.ruc_emisor))
    assert s.marcar_revisado(lote, [p.id]) == 1
    assert p.revisado and p.confianza == 100 and p.semaforo == '🟢' and p.cuenta == cuenta
    assert sum(m['veces'] for m in s.db.memoria_proveedor('20611889683', p.c.ruc_emisor)) == antes + 1
    assert s.marcar_revisado(lote, [p.id]) == 0                     # marcar dos veces no cuenta doble
    s.marcar_revisado(lote, [p.id], False)
    assert not p.revisado and p.confianza == conf


def test_siempre_gana_el_mes_mas_reciente(tmp_path):
    """Muchos usos antiguos en una cuenta y uno solo el último mes en otra: gana la del último mes.
    Lo aceptado sin revisar al descargar ('confirmado') no le quita el lugar al Diario más reciente."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    s.db.aprender('20611889683', '20999999999', '631', '6311094', origen='historial', veces=5, mes='2026-07')   # pesa 1.08
    s.db.aprender('20611889683', '20999999999', '631', '6315094', origen='historial', veces=1, mes='2026-10')   # pesa 1
    assert s.db.memoria_proveedor('20611889683', '20999999999')[0]['cuenta'] == '6315094'
    s.db.aprender('20611889683', '20999999999', '631', '6311094', origen='confirmado', veces=3, mes='2026-11')
    assert s.db.memoria_proveedor('20611889683', '20999999999')[0]['cuenta'] == '6315094'
    s.db.aprender('20611889683', '20999999999', '631', '6311094', origen='revisado', mes='2026-11')         # la persona lo revisó
    assert s.db.memoria_proveedor('20611889683', '20999999999')[0]['cuenta'] == '6311094'


_CDR = '''<?xml version="1.0" encoding="UTF-8"?><ApplicationResponse xmlns="urn:oasis:names:specification:ubl:schema:xsd:ApplicationResponse-2"
 xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2"
 xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
<cbc:UBLVersionID>2.1</cbc:UBLVersionID><cbc:IssueDate>2026-05-20</cbc:IssueDate>
<cac:DocumentResponse><cac:Response><cbc:ResponseCode>0</cbc:ResponseCode>
<cbc:Description>La Factura numero F15V-00000123, ha sido aceptada</cbc:Description></cac:Response>
<cac:DocumentReference><cbc:ID>F15V-00000123</cbc:ID><cbc:IssueDate>2026-05-20</cbc:IssueDate><cbc:DocumentTypeCode>01</cbc:DocumentTypeCode></cac:DocumentReference>
<cac:IssuerParty><cac:PartyLegalEntity><cbc:CompanyID schemeID="6">20100000002</cbc:CompanyID></cac:PartyLegalEntity></cac:IssuerParty>
<cac:RecipientParty><cac:PartyLegalEntity><cbc:CompanyID schemeID="6">20611889683</cbc:CompanyID></cac:PartyLegalEntity></cac:RecipientParty>
</cac:DocumentResponse></ApplicationResponse>'''


def test_cdr_en_lugar_de_la_factura(tmp_path):
    """Si en vez del XML de la factura llega su CDR: se avisa qué factura falta; si el Excel la trae, se completa y el CDR sobra."""
    from datetime import datetime as dt
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    lote = s.procesar('20611889683', [('20100000002-01-F15V-123-XML.xml', _CDR.encode())], cuenta_haber='4212', usar_ia=False)
    assert lote.faltan_xml == [('20100000002', '01', 'F15V-00000123', '2026-05-20', '20100000002-01-F15V-123-XML.xml')]
    p = lote.propuestas[0]
    assert p.estado == 'excluido' and 'CDR' in p.motivo and 'F15V-00000123' in p.motivo
    excel = _excel_descargador([{'A': dt(2026, 5, 20), 'C': '01', 'D': 'F15V', 'F': '123', 'G': '6', 'H': '20100000002',
                                 'I': 'TIENDAS TECNO SAC', 'J': 42.37, 'K': 7.63, 'S': 50.0, 'W': 1}])
    lote = s.procesar('20611889683', [('cdr.xml', _CDR.encode()), ('resultado.xlsx', excel)], cuenta_haber='4212', usar_ia=False)
    assert lote.faltan_xml == [] and len(lote.propuestas) == 1
    assert lote.propuestas[0].c.origen == 'excel' and float(lote.propuestas[0].c.importe_total) == 50.0


def test_clasificacion_av_solo_si_se_pide(tmp_path):
    """Columna AV (clasificación de bienes y servicios): vacía por defecto; llena solo con la opción."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    lote = s.procesar('20611889683', [('a.xml', (DATOS / '20100000002-01-F001-000777.xml').read_bytes())], cuenta_haber='4212', usar_ia=False)
    av = lambda: openpyxl.load_workbook(io.BytesIO(lote.excel_importacion())).active.cell(1, 48).value
    assert lote.propuestas[0].av and av() in (None, '')
    lote.con_clasificacion = True
    assert str(av()) == str(lote.propuestas[0].av)


def _nota_credito_xml(ref: str, con_fecha_ref: str = '') -> bytes:
    """NC armada a partir de la factura de prueba F001-000777 (mismo proveedor), que modifica `ref`."""
    s = (DATOS / '20100000002-01-F001-000777.xml').read_text(encoding='utf-8')
    s = re.sub(r'<cbc:InvoiceTypeCode[^>]*>[^<]*</cbc:InvoiceTypeCode>', '', s)
    s = s.replace('urn:oasis:names:specification:ubl:schema:xsd:Invoice-2', 'urn:oasis:names:specification:ubl:schema:xsd:CreditNote-2')
    s = s.replace('<Invoice', '<CreditNote').replace('</Invoice>', '</CreditNote>')
    s = s.replace('InvoiceLine', 'CreditNoteLine').replace('InvoicedQuantity', 'CreditedQuantity')
    s = s.replace('<cbc:ID>F001-000777</cbc:ID>', '<cbc:ID>FC01-000055</cbc:ID>', 1)
    fecha = f'<cbc:IssueDate>{con_fecha_ref}</cbc:IssueDate>' if con_fecha_ref else ''
    bref = (f'<cac:DiscrepancyResponse><cbc:ReferenceID>{ref}</cbc:ReferenceID><cbc:ResponseCode>07</cbc:ResponseCode>'
            f'<cbc:Description>DEVOLUCION</cbc:Description></cac:DiscrepancyResponse>'
            f'<cac:BillingReference><cac:InvoiceDocumentReference><cbc:ID>{ref}</cbc:ID>{fecha}'
            f'<cbc:DocumentTypeCode>01</cbc:DocumentTypeCode></cac:InvoiceDocumentReference></cac:BillingReference>')
    s = s.replace('<cac:Signature>', bref + '<cac:Signature>', 1) if '<cac:Signature>' in s else s.replace('<cac:AccountingSupplierParty>', bref + '<cac:AccountingSupplierParty>', 1)
    return s.encode()


def test_notas_solo_con_referencia_completa(tmp_path):
    """NC/ND: entran si se conoce fecha, tipo, serie y número del comprobante que modifican; si no, quedan fuera
    (se registran aparte) salvo con la opción de incluirlas."""
    from motor.excel_newcontasis import fila_newcontasis
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    fac = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    # 1) la factura original viene en el mismo lote: se toma su fecha → entra, con X–AA completas
    lote = s.procesar('20611889683', [('f.xml', fac), ('nc.xml', _nota_credito_xml('F001-000777'))], cuenta_haber='4212', usar_ia=False)
    nc = next(p for p in lote.propuestas if p.c.tipo_codigo == '07')
    f_orig = next(p for p in lote.propuestas if p.c.tipo_codigo == '01').c.fecha_emision
    assert nc.estado in ('ok', 'revisar') and nc.c.ref_fecha == f_orig
    fila = fila_newcontasis(nc, '4212')
    assert fila[23] is not None and fila[24] == '01' and fila[25] == 'F001'
    # 2) sin la factura en el lote ni fecha en el XML: fuera de la propuesta
    lote = s.procesar('20611889683', [('nc.xml', _nota_credito_xml('F001-000999'))], cuenta_haber='4212', usar_ia=False)
    nc = lote.propuestas[0]
    assert nc.estado == 'excluido' and 'fecha' in nc.motivo
    # 3) con la fecha en el propio XML: entra
    lote = s.procesar('20611889683', [('nc.xml', _nota_credito_xml('F001-000999', '2026-04-30'))], cuenta_haber='4212', usar_ia=False)
    assert lote.propuestas[0].estado in ('ok', 'revisar')
    # 4) con la opción de incluirlas: entra con aviso
    lote = s.procesar('20611889683', [('nc.xml', _nota_credito_xml('F001-000999'))], cuenta_haber='4212', usar_ia=False,
                      incluir_notas_sin_ref=True)
    assert lote.propuestas[0].estado in ('ok', 'revisar') and any('complételos' in a for a in lote.propuestas[0].alertas)


def test_excluir_a_mano_y_volver_a_incluir(tmp_path):
    """Excluir comprobantes a mano: no van al Excel; se pueden volver a incluir con su estado anterior."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    lote = s.procesar('20611889683', [('a.xml', (DATOS / '20100000002-01-F001-000777.xml').read_bytes()),
                                      ('b.xml', (DATOS / '20100000001-01-F001-000123.xml').read_bytes())], cuenta_haber='4212', usar_ia=False)
    filas = lambda: sum(1 for r in openpyxl.load_workbook(io.BytesIO(lote.excel_importacion())).active.iter_rows(values_only=True) if any(r))
    vivas = [p for p in lote.propuestas if p.estado in ('ok', 'revisar')]
    antes, p = filas(), vivas[0]
    estado = p.estado
    assert s.excluir_manual(lote, [p.id]) == 1
    assert p.estado == 'excluido' and p.excluido_manual and p.semaforo == '⚪' and filas() == antes - 1
    assert s.excluir_manual(lote, [p.id]) == 0                       # dos veces no cambia nada
    assert s.excluir_manual(lote, [p.id], False) == 1
    assert p.estado == estado and not p.excluido_manual and filas() == antes


def test_proveedor_excluido_siempre(tmp_path):
    """Excluir SIEMPRE a un proveedor: sale del lote actual y de los siguientes de esa empresa; se puede quitar."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    s.registrar_empresa('20999999990', 'OTRA SAC', plan_minimo())
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    lote = s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False)
    assert s.excluir_proveedores_siempre(lote, [lote.propuestas[0].id]) == ['TIENDAS TECNO SAC']
    assert lote.propuestas[0].estado == 'excluido' and 'siempre' in lote.propuestas[0].motivo
    nuevo = s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False)
    assert nuevo.propuestas[0].estado == 'excluido' and 'siempre' in nuevo.propuestas[0].motivo
    assert s.excluir_manual(nuevo, [nuevo.propuestas[0].id], False) == 1          # este mes se puede volver a incluir
    otra = s.procesar('20999999990', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False)
    assert otra.propuestas[0].estado != 'excluido' or 'siempre' not in otra.propuestas[0].motivo   # solo en esa empresa
    s.db.quitar_proveedor_excluido('20611889683', '20100000002')
    assert s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False).propuestas[0].estado in ('ok', 'revisar')


_SIRE_CAB = ('RUC|Apellidos y Nombres o Razón social|Periodo|CAR SUNAT|Fecha de emisión|Fecha Vcto/Pago|Tipo CP/Doc.|Serie del CDP|Año|'
             'Nro CP o Doc. Nro Inicial (Rango)|Nro Final (Rango)|Tipo Doc Identidad|Nro Doc Identidad|Apellidos Nombres/ Razón  Social|'
             'BI Gravado DG|IGV / IPM DG|BI Gravado DGNG|IGV / IPM DGNG|BI Gravado DNG|IGV / IPM DNG|Valor Adq. NG|ISC|ICBPER|'
             'Otros Trib/ Cargos|Total CP|Moneda|Tipo de Cambio|Fecha Emisión Doc Modificado|Tipo CP Modificado|Serie CP Modificado|'
             'COD. DAM O DSI|Nro CP Modificado|Clasif de Bss y Sss')


def _sire_linea(fecha, tipo, serie, num, ruc, nombre, bi, igv, ng='0.00', otros='0.00', total='', mon='PEN', tc='1.000',
                ref=('', '', '', ''), periodo='202605') -> str:
    return '|'.join(['20611889683', 'ALQUMIN E.I.R.L.', periodo, 'X', fecha, '', tipo, serie, '', num, '', '6', ruc, nombre,
                     bi, igv, '0.00', '0.00', '0.00', '0.00', ng, '0.00', '0.00', otros, total, mon, tc,
                     ref[0], ref[1], ref[2], '', ref[3], ''])


def test_propuesta_sire_completa_sin_duplicar(tmp_path):
    """Propuesta del SIRE (TXT): lo que vino por XML no se duplica; se agregan los que faltan (soles, dólares, NC con
    referencia, descuento negativo); el periodo del SIRE manda sobre la fecha."""
    from motor.excel_newcontasis import fila_newcontasis
    txt = '\n'.join([_SIRE_CAB,
        _sire_linea('17/05/2026', '01', 'F001', '777', '20100000002', 'TIENDAS TECNO SAC', '3000.00', '540.00', total='3540.00'),
        _sire_linea('20/05/2026', '01', 'E001', '55', '20100000002', 'TIENDAS TECNO SAC', '500.00', '90.00', total='590.00'),
        _sire_linea('21/05/2026', '01', 'E001', '56', '20100000002', 'TIENDAS TECNO SAC', '100.00', '18.00', total='118.00', mon='USD', tc='3.500'),
        _sire_linea('22/05/2026', '07', 'E001', '9', '20100000002', 'TIENDAS TECNO SAC', '-500.00', '-90.00', total='-590.00',
                    ref=('20/05/2026', '01', 'E001', '55')),
        _sire_linea('10/05/2026', '01', 'F001', '39877', '20173173181', 'COLEGIO DE INGENIEROS', '0.00', '0.00', ng='364.00', otros='-26.00', total='338.00'),
        _sire_linea('28/04/2026', '01', 'F001', '1', '20100000003', 'PROVEEDOR ATRASADO SAC', '100.00', '18.00', total='118.00'),
        _sire_linea('11/05/2026', '01', 'F002', '7', '20100000004', 'CON BARRA EN LA EMPRESA SAC', '10.00', '1.80',
                    total='11.80').replace('ALQUMIN E.I.R.L.', 'ALQUMIN E.I.R.L. | ALQUM'),
    ]).encode('utf-8')
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    arch = [('a.xml', xml), ('20611889683-20260601-1200-propuesta.txt', txt)]
    assert Servicio.meses_en_archivos(arch) == {'2026-05': 7}
    lote = s.procesar('20611889683', arch, cuenta_haber='4212', usar_ia=False)
    assert (lote.n_sire, lote.sire_cubiertos, lote.sire_completados) == (7, 1, 6) and not lote.avisos_entrada
    por = {p.c.serie_numero: p for p in lote.propuestas}
    assert len(lote.propuestas) == 7 and por['F001-000777'].c.origen == 'xml' and float(por['F002-7'].c.importe_total) == 11.8
    usd = por['E001-56']
    assert usd.c.origen == 'sire' and usd.c.moneda_codigo == 'USD' and float(usd.c.importe_total) == 118.0
    f = fila_newcontasis(usd, '4212')
    assert f[9] == 350.0 and f[18] == 413.0 and f[22] == 3.5 and f[28] == 118.0          # J–S en soles, AC en US$
    nc = por['E001-9']
    assert nc.estado in ('ok', 'revisar') and float(nc.c.importe_total) == 590.0 and nc.c.ref_fecha == '2026-05-20'
    cip = por['F001-39877']
    assert float(cip.c.importe_total) == 338.0 and float(cip.c.otros_cargos) == -26.0 and float(cip.c.igv) == 0.0
    atrasado = por['F001-1']                                    # emitida en abril, anotada en el SIRE de mayo
    assert atrasado.estado == 'excluido' and atrasado.mes_anterior and atrasado.cuenta   # fuera del Excel, pero clasificado


def test_meses_anteriores_aparte_y_descartar_para_siempre(tmp_path):
    """Comprobantes de meses anteriores: fuera del Excel en su sección; "Volver a incluir" los mete en el mes;
    "Descartar para siempre" los oculta en los meses siguientes (y se puede deshacer)."""
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    fecha = parse_xml_bytes(xml, 'a').fecha_emision                     # mayo 2026
    siguiente = f'{fecha[:4]}-{int(fecha[5:7]) + 1:02d}'
    lote = s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False, periodo=siguiente)
    p = lote.propuestas[0]
    assert p.estado == 'excluido' and p.mes_anterior and not p.descartado and p.cuenta
    assert s.excluir_manual(lote, [p.id], False) == 1 and p.estado in ('ok', 'revisar')      # sí corresponde
    lote = s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False, periodo=siguiente)
    p = lote.propuestas[0]
    assert s.descartar(lote, [p.id]) == 1 and p.descartado
    lote = s.procesar('20611889683', [('a.xml', xml)], cuenta_haber='4212', usar_ia=False, periodo=siguiente)
    assert lote.propuestas[0].descartado and lote.propuestas[0].estado == 'excluido'           # ya no se vuelve a mostrar
    s.excluir_manual(lote, [lote.propuestas[0].id], False)                                     # deshacer el descarte
    assert s.db.descartados('20611889683') == set()


def test_anulado_si_excel_o_sire_lo_trae_en_cero(tmp_path):
    """Comprobante dado de baja: el Excel/SIRE lo trae con todos los importes en cero → anulado y fuera del Excel,
    aunque el XML tenga montos. Una fila en cero sin XML no entra como comprobante."""
    from datetime import datetime as dt
    xml = (DATOS / '20100000002-01-F001-000777.xml').read_bytes()
    excel = _excel_descargador([
        {'A': dt(2026, 5, 17), 'C': '01', 'D': 'F001', 'F': '777', 'G': '6', 'H': '20100000002', 'I': 'TIENDAS TECNO SAC',
         'J': 0, 'K': 0, 'S': 0, 'W': 1},
        {'A': dt(2026, 5, 18), 'C': '01', 'D': 'F001', 'F': '778', 'G': '6', 'H': '20100000002', 'I': 'TIENDAS TECNO SAC',
         'J': 0, 'K': 0, 'S': 0, 'W': 1},
    ])
    s = Servicio(ruta_db=tmp_path / 'p.db')
    s.registrar_empresa('20611889683', 'ALQUMIN EIRL', plan_minimo())
    lote = s.procesar('20611889683', [('a.xml', xml), ('resultado.xlsx', excel)], cuenta_haber='4212', usar_ia=False)
    assert len(lote.propuestas) == 1
    p = lote.propuestas[0]
    assert p.estado == 'excluido' and 'ANULADO' in p.motivo
    assert [(a[1], a[3]) for a in lote.anulados] == [('F001-000777', True), ('F001-778', False)]
    assert not any(r for r in openpyxl.load_workbook(io.BytesIO(lote.excel_importacion())).active.iter_rows(values_only=True) if any(r))
    # lo mismo con la propuesta del SIRE
    txt = '\n'.join([_SIRE_CAB, _sire_linea('17/05/2026', '01', 'F001', '777', '20100000002', 'TIENDAS TECNO SAC', '0.00', '0.00',
                                             total='0.00')]).encode('utf-8')
    lote = s.procesar('20611889683', [('a.xml', xml), ('x-propuesta.txt', txt)], cuenta_haber='4212', usar_ia=False)
    assert lote.propuestas[0].estado == 'excluido' and 'SIRE' in lote.propuestas[0].motivo


def test_cuenta_con_subcuenta_pero_con_destino_es_seleccionable():
    """CHILLAX: 6011020 (destino 20111/6111020) tiene debajo 60110201, pero en Contasis las dos son de movimiento.
    Los títulos sin destino (60, 601, 6011) siguen fuera de la lista."""
    from motor.plan_cuentas import Cuenta, PlanCuentas
    plan = PlanCuentas.desde_registros([
        {'codigo': '60', 'descripcion': 'COMPRAS'}, {'codigo': '601', 'descripcion': 'MERCADERIAS'},
        {'codigo': '6011', 'descripcion': 'MERCADERIAS MANUFACTURADAS'},
        {'codigo': '6011020', 'descripcion': 'MERCADERIAS - Compras', 'a_debe': '20111', 'a_haber': '6111020'},
        {'codigo': '60110201', 'descripcion': 'MERCADERIA - IMPORTACION CON INVOICE', 'a_debe': '2811', 'a_haber': '6111020'},
        {'codigo': '6560094', 'descripcion': 'SUMINISTROS'},
    ])
    hojas = {c.codigo for c in plan.hojas()}
    assert {'6011020', '60110201', '6560094'} <= hojas and not hojas & {'60', '601', '6011'}
