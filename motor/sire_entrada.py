# -*- coding: utf-8 -*-
"""
motor/sire_entrada.py — Propuesta del Registro de Compras (RCE) descargada del SIRE de SUNAT (TXT con "|").

Para cuando ni el descargador ni su Excel traen todo: SUNAT → SIRE → Compras → "Descargar propuesta" da un ZIP con un
TXT `RUC-AAAAMMDD-HHMM-propuesta.txt`. Cada fila se convierte en la misma "fila" que usa `excel_entrada`
(A–AX), así el resto del motor no cambia (origen 'sire').

Columnas que se usan (por nombre de la cabecera, no por posición):
  Periodo · Fecha de emisión · Fecha Vcto/Pago · Tipo CP/Doc. · Serie del CDP · Nro CP · Tipo/Nro Doc Identidad ·
  Razón social del proveedor · BI/IGV DG, DGNG, DNG · Valor Adq. NG · ISC · ICBPER · Otros Trib/Cargos · Total CP ·
  Moneda · Tipo de Cambio · Fecha/Tipo/Serie/Nro del CP modificado.
Diferencias con el Excel del descargador:
  · Los importes vienen en la MONEDA DEL COMPROBANTE; en dólares se llevan a soles con su TC (J–S en soles, AC en US$).
  · Las notas de crédito vienen en negativo y se leen en positivo; en una factura un importe negativo (p. ej. un
    descuento en "Otros Trib/Cargos") se respeta tal cual.
  · El periodo del SIRE manda: un comprobante anotado en ese periodo cuenta como del mes aunque su fecha sea anterior.
"""
from __future__ import annotations

import re
from datetime import datetime

CABECERA = 'RUC|Apellidos y Nombres o Razón social|Periodo'


def es_sire(nombre: str, data: bytes) -> bool:
    if not nombre.lower().endswith('.txt'):
        return False
    return _texto(data[:400]).lstrip('﻿').startswith('RUC|') and 'Periodo' in _texto(data[:400])


def _texto(data: bytes) -> str:
    for enc in ('utf-8-sig', 'latin-1'):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode('utf-8', 'replace')


def _num(v: str) -> float:
    try:
        return float((v or '').replace(',', '').strip() or 0)
    except ValueError:
        return 0.0


def _fecha(v: str) -> str:
    v = (v or '').strip()
    for fmt in ('%d/%m/%Y', '%Y-%m-%d'):
        try:
            return datetime.strptime(v[:10], fmt).date().isoformat()
        except ValueError:
            pass
    return ''


def _norm(s: str) -> str:
    return re.sub(r'\s+', ' ', s.strip().lower())


def leer_propuesta_sire(data: bytes, nombre: str = 'SIRE') -> tuple[list[dict], list[str]]:
    """Devuelve (filas, avisos) con el mismo formato de `excel_entrada.leer_excel_compras` (+ 'periodo', 'icbper')."""
    lineas = [l for l in _texto(data).lstrip('﻿').splitlines() if l.strip()]
    if not lineas:
        return [], [f'{nombre}: archivo vacío.']
    cab = [_norm(c) for c in lineas[0].split('|')]

    def idx(*claves, desde=0):
        for i, c in enumerate(cab):
            if i >= desde and all(k in c for k in claves):
                return i
        return None

    col = {
        'periodo': idx('periodo'), 'emision': idx('fecha de emisión'), 'venc': idx('fecha vcto'),
        'tipo': idx('tipo cp/doc'), 'serie': idx('serie del cdp'), 'numero': idx('nro cp o doc'),
        'tdoc': idx('tipo doc identidad'), 'ruc': idx('nro doc identidad'),
        'bi_dg': idx('bi gravado dg'), 'igv_dg': idx('igv / ipm dg'), 'bi_dgng': idx('bi gravado dgng'),
        'igv_dgng': idx('igv / ipm dgng'), 'bi_dng': idx('bi gravado dng'), 'igv_dng': idx('igv / ipm dng'),
        'ng': idx('valor adq. ng'), 'isc': idx('isc'), 'icbper': idx('icbper'), 'otros': idx('otros trib'),
        'total': idx('total cp'), 'moneda': idx('moneda'), 'tc': idx('tipo de cambio'),
        'ref_fecha': idx('fecha emisión doc modificado'), 'ref_tipo': idx('tipo cp modificado'),
        'ref_serie': idx('serie cp modificado'), 'ref_numero': idx('nro cp modificado'),
    }
    # la razón social del proveedor es la que va DESPUÉS del número de documento (la primera es la de la empresa)
    col['nombre'] = idx('razón', desde=(col['ruc'] or 0) + 1) or idx('razon', desde=(col['ruc'] or 0) + 1)
    faltan = [k for k in ('emision', 'tipo', 'serie', 'numero', 'ruc', 'total') if col[k] is None]
    if faltan:
        return [], [f'{nombre}: no parece la propuesta del SIRE (faltan columnas: {", ".join(faltan)}).']

    filas, avisos = [], []
    for n, linea in enumerate(lineas[1:], start=2):
        v = linea.split('|')
        if len(v) > len(cab):
            # una "|" dentro de la razón social de la empresa (columna 2, p. ej. "ALQUMIN E.I.R.L. | ALQUM") corre todo
            extra = len(v) - len(cab)
            v = [v[0], '|'.join(v[1:2 + extra])] + v[2 + extra:]
        g = lambda k: v[col[k]].strip() if col[k] is not None and col[k] < len(v) else ''  # noqa: E731
        fe, tipo = _fecha(g('emision')), g('tipo')
        if not fe or not re.fullmatch(r'\d{1,2}', tipo):
            avisos.append(f'{nombre} línea {n}: no se pudo leer (fecha "{g("emision")}", tipo "{tipo}"); revísela a mano.')
            continue
        if not g('numero'):
            avisos.append(f'{nombre} línea {n}: sin número de comprobante; se omitió.')
            continue
        tipo = tipo.zfill(2)
        usd = g('moneda').upper() in ('USD', 'US$', 'D')
        tc = _num(g('tc')) or 1.0
        total = _num(g('total'))
        signo = -1.0 if (tipo == '07' or total < 0) and total <= 0 else 1.0     # NC en negativo → positivo
        k = tc if usd else 1.0                                                  # a soles (J–S van en soles)
        imp = {'J': _num(g('bi_dg')), 'K': _num(g('igv_dg')), 'L': _num(g('bi_dgng')), 'M': _num(g('igv_dgng')),
               'N': _num(g('bi_dng')), 'O': _num(g('igv_dng')), 'P': _num(g('ng')), 'Q': _num(g('isc')),
               'R': _num(g('otros')), 'S': total}
        icb = _num(g('icbper')) * signo
        f = {'archivo': nombre, 'hoja': 'SIRE', 'fila': n, 'emision': fe, 'vencimiento': _fecha(g('venc')),
             'tipo': tipo, 'serie': g('serie').upper(), 'numero': g('numero').lstrip('0') or '0',
             'tipo_doc_prov': g('tdoc'), 'ruc': g('ruc'), 'nombre': ' '.join(g('nombre').split()),
             'det_constancia': '', 'det_fecha': '', 'tc': tc if usd else 1.0,
             'ref_fecha': _fecha(g('ref_fecha')), 'ref_tipo': g('ref_tipo').zfill(2) if g('ref_tipo') else '',
             'ref_serie': g('ref_serie').upper(), 'ref_numero': g('ref_numero').lstrip('0'),
             'usd': usd, 'AC': round(abs(total), 2) if usd else 0.0,
             'periodo': (g('periodo')[:4] + '-' + g('periodo')[4:6]) if len(g('periodo')) >= 6 else '',
             'icbper': round(icb * k, 2)}
        for c, x in imp.items():
            f[c] = round(x * signo * k, 2)
        if usd:   # cuadrar en soles: el IGV absorbe el redondeo
            f['K'] = round(f['S'] - f['J'] - f['L'] - f['M'] - f['N'] - f['O'] - f['P'] - f['Q'] - f['R'] - f['icbper'], 2) \
                if (f['K'] or f['J']) else f['K']
        filas.append(f)
    return filas, avisos
