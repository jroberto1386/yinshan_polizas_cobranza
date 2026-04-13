# motor.py — Cobranza CFDI App · Yinshan SA de CV
# Genera layout CONTPAQi de pólizas de COBRANZA desde complementos de pago tipo P

import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import io
import uuid as uuid_lib
import openpyxl
from config import (
    RFC_EMISOR, CTA_BANCO, CTA_IVA_NO_COBRADO, CTA_IVA_COBRADO,
    TIPO_POL, CATALOGO_CLIENTES, CTA_CXC_DEFAULT, CTA_ING_DEFAULT,
    ID_DIARIO, TOLERANCIA_BANCO
)

NS = {
    'cfdi':   'http://www.sat.gob.mx/cfd/4',
    'pago20': 'http://www.sat.gob.mx/Pagos20',
    'tfd':    'http://www.sat.gob.mx/TimbreFiscalDigital',
}

# ─────────────────────────────────────────────────────────────────────
# 1. PARSEO DE XMLs TIPO P DEL ZIP
# ─────────────────────────────────────────────────────────────────────

def parsear_zip(zip_bytes):
    """Lee el ZIP y extrae todos los complementos de pago (TipoDeComprobante=P).
    Devuelve lista de dicts con datos del complemento + lista de documentos."""
    complementos = []
    errores = []

    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        names = [n for n in zf.namelist() if n.lower().endswith('.xml')]

        for name in names:
            with zf.open(name) as f:
                try:
                    tree = ET.parse(f)
                    root = tree.getroot()
                except ET.ParseError as e:
                    errores.append(f"{name}: XML malformado — {e}")
                    continue

                tipo = root.get('TipoDeComprobante', '')
                if tipo != 'P':
                    continue

                # ── Receptor ────────────────────────────────────────
                rec = root.find('cfdi:Receptor', NS)
                rfc_receptor = rec.get('Rfc', '') if rec is not None else ''
                nombre_receptor = rec.get('Nombre', '') if rec is not None else ''

                # ── UUID del complemento (TFD) ───────────────────────
                tfd = root.find('.//tfd:TimbreFiscalDigital', NS)
                uuid_comp = tfd.get('UUID', '').upper() if tfd is not None else ''

                # ── Nodo Pago ────────────────────────────────────────
                pago = root.find('.//pago20:Pago', NS)
                if pago is None:
                    errores.append(f"{name}: sin nodo Pago20")
                    continue

                fecha_pago_str = pago.get('FechaPago', '')
                try:
                    fecha_pago = datetime.strptime(fecha_pago_str[:10], "%Y-%m-%d")
                except (ValueError, TypeError):
                    fecha_pago = None

                monto_total = _float(pago.get('Monto', '0'))
                serie_comp  = root.get('Serie', '')
                folio_comp  = root.get('Folio', '')

                # ── Documentos relacionados ──────────────────────────
                docs_rel = root.findall('.//pago20:DoctoRelacionado', NS)
                documentos = []
                for doc in docs_rel:
                    id_doc    = doc.get('IdDocumento', '').upper()
                    serie_doc = doc.get('Serie', '')
                    folio_doc = doc.get('Folio', '')
                    imp_pagado = _float(doc.get('ImpPagado', '0'))

                    # IVA del documento
                    iva16 = 0.0
                    iva8  = 0.0
                    traslados = doc.findall('.//pago20:TrasladoDR', NS)
                    for t in traslados:
                        tasa = _float(t.get('TasaOCuotaDR', '0'))
                        imp  = _float(t.get('ImporteDR', '0'))
                        if abs(tasa - 0.16) < 0.001:
                            iva16 += imp
                        elif abs(tasa - 0.08) < 0.001:
                            iva8 += imp

                    iva16 = round(iva16, 2)
                    iva8  = round(iva8, 2)

                    # Base (neto sin IVA)
                    base = round(imp_pagado - iva16 - iva8, 2)

                    # Referencia de la factura
                    ref = _construir_ref(serie_doc, folio_doc, id_doc)

                    documentos.append({
                        'uuid':       id_doc,
                        'serie':      serie_doc,
                        'folio':      folio_doc,
                        'ref':        ref,
                        'imp_pagado': imp_pagado,
                        'base':       base,
                        'iva16':      iva16,
                        'iva8':       iva8,
                    })

                # ── Cliente en catálogo ──────────────────────────────
                cliente = CATALOGO_CLIENTES.get(rfc_receptor, None)
                en_catalogo = cliente is not None
                if not en_catalogo:
                    cliente = {
                        'nombre':  nombre_receptor,
                        'codigo':  '',
                        'cta_cxc': CTA_CXC_DEFAULT,
                        'cta_ing': CTA_ING_DEFAULT,
                    }

                complementos.append({
                    'archivo':       name,
                    'uuid_comp':     uuid_comp,
                    'serie_comp':    serie_comp,
                    'folio_comp':    folio_comp,
                    'fecha_pago':    fecha_pago,
                    'monto_total':   monto_total,
                    'rfc_receptor':  rfc_receptor,
                    'nombre_receptor': nombre_receptor,
                    'cliente':       cliente,
                    'en_catalogo':   en_catalogo,
                    'documentos':    documentos,
                    'n_docs':        len(documentos),
                })

    # Ordenar por fecha y luego por RFC para consistencia
    complementos.sort(key=lambda x: (x['fecha_pago'] or datetime.min, x['rfc_receptor']))
    return complementos, errores


# ─────────────────────────────────────────────────────────────────────
# 2. VALIDACIÓN CONTRA BANCO
# ─────────────────────────────────────────────────────────────────────

def parsear_banco_xlsx(xlsx_bytes):
    """Lee el Excel del estado de cuenta Banorte.
    Devuelve lista de {fecha, descripcion, importe} solo con depósitos."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), read_only=True)
    ws = wb.active
    movimientos = []

    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue  # header
        fecha_raw, descripcion, _, _, retiros, depositos, *_ = (list(row) + [None]*10)[:10]

        if depositos and _float(depositos) > 0:
            # Parsear fecha
            if isinstance(fecha_raw, datetime):
                fecha = fecha_raw
            else:
                fecha_str = str(fecha_raw).strip()
                fecha = None
                # Formatos posibles: "28/Feb./2026", "02/Mar./2026", "2026-03-01"
                for fmt in ("%d/%b./%Y", "%d/%b/%Y", "%Y-%m-%d", "%d/%m/%Y"):
                    try:
                        fecha = datetime.strptime(fecha_str, fmt)
                        break
                    except ValueError:
                        continue

            movimientos.append({
                'fecha':       fecha,
                'descripcion': str(descripcion or ''),
                'importe':     round(_float(depositos), 2),
            })

    return movimientos


def validar_vs_banco(complementos, movimientos_banco):
    """Valida cada complemento contra un depósito bancario.

    Estrategia en 3 pasadas:
      1) Match exacto por monto
      2) Match con tolerancia de $2.00 (redondeo ALD/IVA)
      3) Match agrupado por fecha+RFC: N complementos cuya suma == 1 depósito (Edenred)

    Cada complemento queda marcado con:
      banco_ok    : True / False
      banco_monto : importe del depósito que lo cubrió
      banco_fecha : fecha del depósito
      banco_desc  : descripción truncada
      banco_causa : "exacto" | "tolerancia" | "agrupado" | None
    """
    from itertools import combinations
    from collections import defaultdict

    TOLERANCIA = 2.00   # Fix ALD: diferencias de centavos por redondeo IVA

    # Índice de depósitos: importe → lista de movimientos (para consumo ordenado)
    idx_monto = defaultdict(list)
    for mov in movimientos_banco:
        idx_monto[round(mov['importe'], 2)].append(dict(mov, _usado=False))

    # Índice adicional por fecha+RFC para el algoritmo agrupado
    # (se construye sobre los movimientos originales sin consumir aún)
    idx_fecha = defaultdict(list)
    for mov in movimientos_banco:
        if mov['fecha']:
            idx_fecha[mov['fecha'].strftime('%Y-%m-%d')].append(mov)

    def _marcar(comp, mov, causa):
        comp['banco_ok']    = True
        comp['banco_monto'] = mov['importe']
        comp['banco_fecha'] = mov['fecha']
        comp['banco_desc']  = (mov['descripcion'] or '')[:80]
        comp['banco_causa'] = causa

    def _sin_match(comp):
        comp['banco_ok']    = False
        comp['banco_monto'] = None
        comp['banco_fecha'] = None
        comp['banco_desc']  = ''
        comp['banco_causa'] = None

    # ── PASADA 1 y 2: exacto y tolerancia ────────────────────────────
    pendientes = []
    for comp in complementos:
        monto = round(comp['monto_total'], 2)

        # Exacto
        if idx_monto[monto]:
            mov = idx_monto[monto].pop(0)
            _marcar(comp, mov, 'exacto')
            continue

        # Tolerancia ±$2.00
        mejor_k = None
        mejor_d = TOLERANCIA + 1
        for k in list(idx_monto.keys()):
            if idx_monto[k] and abs(k - monto) <= TOLERANCIA:
                if abs(k - monto) < mejor_d:
                    mejor_d = abs(k - monto)
                    mejor_k = k
        if mejor_k is not None:
            mov = idx_monto[mejor_k].pop(0)
            _marcar(comp, mov, 'tolerancia')
            continue

        # Queda pendiente para pasada 3
        _sin_match(comp)
        pendientes.append(comp)

    if not pendientes:
        return complementos

    # ── PASADA 3: agrupado por fecha+RFC (Edenred) ───────────────────
    # Reconstruir índice de depósitos NO consumidos (los que siguen en idx_monto)
    disponibles = []
    for movs in idx_monto.values():
        disponibles.extend(movs)

    # Agrupar pendientes por RFC (para buscar combinaciones multi-fecha del mismo cliente)
    grupos_rfc = defaultdict(list)
    for comp in pendientes:
        grupos_rfc[comp['rfc_receptor']].append(comp)

    # Agrupar depósitos disponibles por fecha
    dep_por_fecha = defaultdict(list)
    for mov in disponibles:
        if mov['fecha']:
            dep_por_fecha[mov['fecha'].strftime('%Y-%m-%d')].append(mov)

    resueltos = set()   # ids de complementos ya resueltos en pasada 3

    for rfc, grupo_rfc in grupos_rfc.items():
        # Para cada depósito disponible, intentar encontrar subconjunto de
        # complementos del mismo RFC (sin importar fecha) que sumen ese monto
        montos_grupo_rfc = [round(c['monto_total'], 2) for c in grupo_rfc]

        for fecha_dep, deps_dia in list(dep_por_fecha.items()):
            for dep in list(deps_dia):
                if dep in [None]: continue
                dep_monto = round(dep['importe'], 2)

                # Buscar subconjunto que sume al depósito (tamaño 1..n)
                for r_size in range(1, min(len(grupo_rfc) + 1, 8)):
                    for subset in combinations(range(len(grupo_rfc)), r_size):
                        comp_ids = [i for i in subset if id(grupo_rfc[i]) not in resueltos]
                        if len(comp_ids) != len(subset):
                            continue
                        subset_sum = round(sum(montos_grupo_rfc[i] for i in subset), 2)
                        if abs(subset_sum - dep_monto) <= TOLERANCIA:
                            for i in subset:
                                comp = grupo_rfc[i]
                                _marcar(comp, dep, 'agrupado')
                                resueltos.add(id(comp))
                            if dep in deps_dia:
                                deps_dia.remove(dep)
                            break
                    else:
                        continue
                    break

        # Reasignar grupos para el loop original (compatibilidad)
        grupos = {}
        for comp in pendientes:
            fecha_key = comp['fecha_pago'].strftime('%Y-%m-%d') if comp['fecha_pago'] else 'sin-fecha'
            k = (fecha_key, comp['rfc_receptor'])
            if k not in grupos: grupos[k] = []
            grupos[k].append(comp)

    for (fecha_key, rfc), grupo in {}.items():  # loop vacío — ya procesado arriba
        deps_dia = dep_por_fecha.get(fecha_key, [])
        if not deps_dia:
            continue

        montos_grupo = [round(c['monto_total'], 2) for c in grupo]
        suma_total   = round(sum(montos_grupo), 2)

        # Intentar con cada subconjunto de complementos (tamaño 2..n)
        # contra cada depósito disponible ese día
        resuelto_grupo = False
        for dep in deps_dia:
            dep_monto = round(dep['importe'], 2)

            # ¿La suma total del grupo == depósito?
            if abs(suma_total - dep_monto) <= TOLERANCIA:
                for comp in grupo:
                    if id(comp) not in resueltos:
                        _marcar(comp, dep, 'agrupado')
                        resueltos.add(id(comp))
                resuelto_grupo = True
                dep_por_fecha[fecha_key].remove(dep)
                # consumir del índice global también
                for k in list(idx_monto.keys()):
                    for m in idx_monto[k]:
                        if m is dep:
                            idx_monto[k].remove(dep)
                            break
                break

            # ¿Algún subconjunto suma == depósito?
            if not resuelto_grupo and len(grupo) > 1:
                for r in range(2, len(grupo)):
                    for subset in combinations(range(len(grupo)), r):
                        subset_sum = round(sum(montos_grupo[i] for i in subset), 2)
                        if abs(subset_sum - dep_monto) <= TOLERANCIA:
                            # Validar que TODOS los complementos del subset
                            # tienen el MISMO RFC (no mezclar clientes)
                            rfcs_subset = set(grupo[i]['rfc_receptor'] for i in subset)
                            if len(rfcs_subset) > 1:
                                continue  # multi-RFC → inválido
                            for i in subset:
                                comp = grupo[i]
                                if id(comp) not in resueltos:
                                    _marcar(comp, dep, 'agrupado')
                                    resueltos.add(id(comp))
                            dep_por_fecha[fecha_key].remove(dep)
                            resuelto_grupo = True
                            break
                    if resuelto_grupo:
                        break

    return complementos



# ─────────────────────────────────────────────────────────────────────
# 2b. DEPÓSITOS SIN COMPLEMENTO
# ─────────────────────────────────────────────────────────────────────

def calcular_depositos_sin_complemento(complementos, movimientos_banco):
    """Devuelve los depósitos bancarios que no fueron cubiertos por ningún complemento.
    
    Usa el campo banco_monto/banco_fecha de cada complemento ya validado para
    identificar qué depósitos fueron "consumidos", y devuelve el remanente.
    """
    from collections import defaultdict

    # Construir pool de depósitos disponibles (monto → lista)
    pool = defaultdict(list)
    for mov in movimientos_banco:
        pool[round(mov['importe'], 2)].append(dict(mov))

    # Consumir los que sí tienen complemento validado
    for comp in complementos:
        if not comp.get('banco_ok') or not comp.get('banco_monto'):
            continue
        k = round(comp['banco_monto'], 2)
        if pool[k]:
            pool[k].pop(0)

    # Los que quedaron son los sin complemento
    sin_complemento = []
    for movs in pool.values():
        sin_complemento.extend(movs)

    # Ordenar por fecha y monto descendente
    sin_complemento.sort(key=lambda x: (x['fecha'] or __import__('datetime').datetime.min, -x['importe']))
    return sin_complemento
# ─────────────────────────────────────────────────────────────────────
# 3. GENERACIÓN DEL LAYOUT CONTPAQi
# ─────────────────────────────────────────────────────────────────────

def generar_layout(complementos, folio_inicial, incluir_no_validados=False, movimientos_banco=None):
    """Genera el Excel layout CONTPAQi para carga de pólizas de cobranza.
    Estructura por complemento:
        P   → encabezado de póliza
        M1  → Banco (D) total del complemento   [1 sola vez]
        por cada factura pagada:
            M1  → CXC cliente (H)  ImpPagado
            M1  → IVA no cobrado (D)  IVA16
            M1  → IVA cobrado (H)     IVA16
            [M1 → IVA no cobrado (D)  IVA8   si > 0]
            [M1 → IVA cobrado (H)     IVA8   si > 0]
        AD  → UUID del complemento
        AD  → UUID de cada factura pagada
    """
    _movimientos_banco_ref = movimientos_banco or []
    wb = Workbook()
    ws = wb.active
    ws.title = "Datos"

    # ── Fila 1–22: encabezados del layout (igual que apps previas) ──
    _escribir_headers(ws)

    folio = folio_inicial
    row_idx = 23

    polizas_generadas = []
    polizas_omitidas  = []

    for comp in complementos:
        if not incluir_no_validados and not comp.get('banco_ok', True):
            polizas_omitidas.append(comp)
            continue
        if not comp['documentos']:
            polizas_omitidas.append(comp)
            continue
        if comp['fecha_pago'] is None:
            polizas_omitidas.append(comp)
            continue

        fecha    = comp['fecha_pago']
        cliente  = comp['cliente']
        cta_cxc  = cliente['cta_cxc']
        nombre   = cliente['nombre'][:50]
        uuid_comp = comp['uuid_comp']

        concepto_pol = f"COBRANZA {nombre[:40]}"

        # ── Fila P ──────────────────────────────────────────────────
        _write_row(ws, row_idx, [
            'P',
            fecha,         # col B — fecha como datetime (number_format yyyymmdd se aplica abajo)
            TIPO_POL,      # col C — TipoPol = 1
            folio,         # col D — folio consecutivo
            1,             # col E — Clase
            ID_DIARIO,     # col F — IdDiario
            concepto_pol,  # col G — Concepto
            12,            # col H — SistOrig
            0,             # col I — Impresa
            0,             # col J — Ajuste
            str(uuid_lib.uuid4()).upper(),  # col K — Guid
        ])
        # Aplicar formato fecha CONTPAQi
        ws.cell(row_idx, 2).number_format = "yyyymmdd"
        row_idx += 1

        # ── M1 Banco — cargo total del complemento ──────────────────
        monto_total = round(comp['monto_total'], 2)
        ref_banco   = f"F-{comp['serie_comp']}{comp['folio_comp']}".strip() if comp['folio_comp'] else f"F-{uuid_comp[-5:]}"

        _write_m1(ws, row_idx, CTA_BANCO, ref_banco, 0, monto_total, nombre)
        row_idx += 1

        # ── M1 por cada factura ──────────────────────────────────────
        for doc in comp['documentos']:
            ref  = doc['ref']
            imp  = round(doc['imp_pagado'], 2)
            i16  = round(doc['iva16'], 2)
            i8   = round(doc['iva8'], 2)

            # CXC cliente → Abono (H=1)
            _write_m1(ws, row_idx, cta_cxc, ref, 1, imp, nombre)
            row_idx += 1

            # IVA 16% — si existe
            if i16 > 0:
                _write_m1(ws, row_idx, CTA_IVA_NO_COBRADO, ref, 0, i16, nombre)
                row_idx += 1
                _write_m1(ws, row_idx, CTA_IVA_COBRADO, ref, 1, i16, nombre)
                row_idx += 1

            # IVA 8% — si existe
            if i8 > 0:
                _write_m1(ws, row_idx, CTA_IVA_NO_COBRADO, ref, 0, i8, nombre)
                row_idx += 1
                _write_m1(ws, row_idx, CTA_IVA_COBRADO, ref, 1, i8, nombre)
                row_idx += 1

        # ── AD — UUID del complemento de pago ───────────────────────
        _write_ad(ws, row_idx, uuid_comp)
        row_idx += 1

        # ── AD — UUID de cada factura pagada ────────────────────────
        for doc in comp['documentos']:
            _write_ad(ws, row_idx, doc['uuid'])
            row_idx += 1

        polizas_generadas.append({
            'folio':         folio,
            'fecha':         fecha.strftime('%d/%m/%Y') if fecha else '',
            'rfc':           comp['rfc_receptor'],
            'cliente':       nombre,
            'monto':         monto_total,
            'n_docs':        comp['n_docs'],
            'banco_ok':      comp.get('banco_ok', None),
            'uuid_comp':     uuid_comp[:8] + '...',
        })

        folio += 1


    # ── Hoja 2: Complementos sin match en banco ──────────────────────
    _generar_hoja_no_validados(wb, complementos)

    # ── Hoja 3: Depósitos bancarios sin complemento ───────────────────
    deps_sin_comp = calcular_depositos_sin_complemento(complementos, _movimientos_banco_ref)
    _generar_hoja_depositos_sin_complemento(wb, deps_sin_comp)

    # ── Hoja 4: Resumen de conciliación ──────────────────────────────
    _generar_hoja_resumen(wb, complementos, deps_sin_comp, polizas_generadas, polizas_omitidas)

    # ── Hoja 5: Conciliación línea por línea ──────────────────────────
    _generar_hoja_conciliacion(wb, complementos, _movimientos_banco_ref)

    return wb, polizas_generadas, polizas_omitidas


def _generar_hoja_no_validados(wb, complementos):
    """Hoja 2: complementos tipo P sin match en banco para revisión del contador."""
    no_validados = [c for c in complementos if c.get('banco_ok') is False]
    ws2 = wb.create_sheet(title="Sin match banco")

    hdr_fill    = PatternFill("solid", fgColor="1F3864")
    hdr_font    = Font(bold=True, color="FFFFFF", size=10)
    alt_fill    = PatternFill("solid", fgColor="F7F9FC")
    even_fill   = PatternFill("solid", fgColor="FFFFFF")
    warn_fill   = PatternFill("solid", fgColor="FCE4D6")
    border_thin = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )
    center = Alignment(horizontal='center', vertical='center')
    left   = Alignment(horizontal='left',   vertical='center')
    right  = Alignment(horizontal='right',  vertical='center')

    # Título
    ws2.merge_cells('A1:H1')
    t = ws2['A1']
    t.value     = f"Complementos de pago sin match en estado de cuenta  ·  Total: {len(no_validados)}"
    t.font      = Font(bold=True, size=12, color="1F3864")
    t.alignment = left
    ws2.row_dimensions[1].height = 22

    # Headers
    cols = [
        ('#',                5),
        ('RFC Receptor',    16),
        ('Cliente',         38),
        ('Fecha Pago',      13),
        ('Monto Total',     16),
        ('# Docs',           8),
        ('UUID Complemento',38),
        ('Folio Comp',      12),
    ]
    for ci, (hdr, w) in enumerate(cols, 1):
        cell = ws2.cell(2, ci, hdr)
        cell.fill = hdr_fill; cell.font = hdr_font
        cell.alignment = center; cell.border = border_thin
        ws2.column_dimensions[cell.column_letter].width = w
    ws2.row_dimensions[2].height = 18

    # Datos
    for i, comp in enumerate(no_validados, 1):
        ri        = i + 2
        rfill     = even_fill if i % 2 == 0 else alt_fill
        fecha_str = comp['fecha_pago'].strftime('%d/%m/%Y') if comp['fecha_pago'] else '—'
        folio_c   = f"{comp['serie_comp']}{comp['folio_comp']}".strip() if comp['folio_comp'] else '—'

        fila = [
            i,
            comp['rfc_receptor'],
            comp['cliente']['nombre'],
            fecha_str,
            comp['monto_total'],
            comp['n_docs'],
            comp['uuid_comp'],
            folio_c,
        ]
        for ci, val in enumerate(fila, 1):
            cell = ws2.cell(ri, ci, val)
            cell.fill = rfill; cell.border = border_thin
            if ci == 1:
                cell.alignment = center; cell.font = Font(size=9, color="888888")
            elif ci == 5:
                cell.number_format = '"$"#,##0.00'
                cell.alignment = right; cell.font = Font(bold=True, size=10)
            elif ci == 6:
                cell.alignment = center
            elif ci == 7:
                cell.font = Font(name='Courier New', size=9, color="444444")
                cell.alignment = left
            else:
                cell.alignment = left; cell.font = Font(size=10)
        ws2.row_dimensions[ri].height = 16

    # Totales
    if no_validados:
        tr = len(no_validados) + 3
        ws2.merge_cells(f'A{tr}:D{tr}')
        lbl = ws2.cell(tr, 1, 'TOTAL SIN MATCH')
        lbl.font = Font(bold=True, size=10, color="C00000"); lbl.alignment = right

        tot = ws2.cell(tr, 5, sum(c['monto_total'] for c in no_validados))
        tot.number_format = '"$"#,##0.00'
        tot.font = Font(bold=True, size=11, color="C00000")
        tot.alignment = right; tot.fill = warn_fill; tot.border = border_thin

        td = ws2.cell(tr, 6, sum(c['n_docs'] for c in no_validados))
        td.font = Font(bold=True, size=10, color="C00000")
        td.alignment = center; td.fill = warn_fill; td.border = border_thin

    ws2.freeze_panes = 'A3'




# ─────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────

def _float(val):
    try:
        return float(str(val).replace(',', '').strip())
    except (ValueError, TypeError):
        return 0.0


def _construir_ref(serie, folio, uuid):
    serie = str(serie).strip() if serie and str(serie).lower() not in ('none', 'nan', '') else ''
    folio = str(folio).strip() if folio and str(folio).lower() not in ('none', 'nan', '') else ''
    if folio:
        return f"F-{serie}{folio}".strip()
    else:
        uuid_clean = uuid.replace('-', '')
        return f"F-{uuid_clean[-5:]}"


def _write_row(ws, row, values):
    for col, val in enumerate(values, start=1):
        ws.cell(row, col, val)


def _write_m1(ws, row, cuenta, referencia, tipo_movto, importe, concepto):
    """Escribe una fila M1 — Movimiento de póliza."""
    ws.cell(row, 1,  'M1')
    ws.cell(row, 2,  str(cuenta))
    ws.cell(row, 3,  str(referencia)[:50])
    ws.cell(row, 4,  int(tipo_movto))     # 0=Cargo(D), 1=Abono(H)
    ws.cell(row, 5,  round(float(importe), 2))
    ws.cell(row, 6,  ID_DIARIO)
    ws.cell(row, 7,  0)                   # ImporteME
    ws.cell(row, 8,  str(concepto)[:50])
    ws.cell(row, 9,  ' ')                 # IdSegNeg
    ws.cell(row, 10, str(uuid_lib.uuid4()).upper())  # Guid


def _write_ad(ws, row, uuid_val):
    """Escribe una fila AD — Asociación de documento."""
    ws.cell(row, 1, 'AD')
    ws.cell(row, 2, str(uuid_val).upper())


def _escribir_headers(ws):
    """Escribe las 22 filas de encabezados del layout CONTPAQi."""
    headers = [
        ('Egreso(EG)', 'IdDocumentoDe', 'TipoDocumento', 'Folio', 'Fecha', 'FechaAplicacion', 'CodigoPersona', 'BeneficiarioPagador', 'IdCuentaCheques', 'CodigoMoneda', 'Total', 'Referencia', 'Origen', 'BancoDestino', 'CuentaDestino', 'OtroMetodoDePago', 'Guid', None, None, 'TipoCambio', 'UUIDRep', 'NodoPago', 'CodigoMonedaTipoCambio', 'NumAsoc'),
        ('deposito.1(DE)', 'IdDocumentoDe', 'TipoDocumento', 'Folio', 'Fecha', 'Ejercicio', 'Periodo', 'FechaAplicacion', 'EjercicioAp', 'PeriodoAp', 'IdCuentaCheques', 'NatBancaria', 'Naturaleza', 'Total', 'Referencia', 'Concepto', 'EsConciliado', 'IdMovEdoCta', 'EjercicioPol', 'PeriodoPol', 'TipoPol', 'NumPol', 'FormaDeposito', 'IdPoliza', 'Origen', 'IdDocumento', 'PolizaAgrupada', 'UsuarioCrea', 'UsuarioModifica', 'tieneCFD', 'Guid'),
        ('ingreso.1(IN)', 'IdDocumentoDe', 'TipoDocumento', 'Folio', 'Fecha', 'FechaAplicacion', 'CodigoPersona', 'BeneficiarioPagador', 'IdCuentaCheques', 'CodigoMoneda', 'Total', 'Referencia', 'Origen', 'BancoOrigen', 'CuentaOrigen', 'OtroMetodoDePago', 'Guid', None, None, 'TipoCambio', 'NumeroCheque', 'UUIDRep', 'NodoPago', 'CodigoMonedaTipoCambio', 'NumAsoc'),
        ('Datos para CONTPAQi Factura Electrónica®(FE)', 'RutaAnexo', 'ArchivoAnexo'),
        ('Movimiento de póliza(M1)', 'IdCuenta', 'Referencia', 'TipoMovto', 'Importe', 'IdDiario', 'ImporteME', 'Concepto', 'IdSegNeg', 'Guid', 'FechaAplicacion'),
        ('Devolución de IVA (IETU)(W)', 'IETUDeducible', 'IETUModificado'),
        ('Devolución de IVA(V)', 'IdProveedor', 'ImpTotal', 'PorIVA', 'ImpBase', 'ImpIVA', 'CausaIVA', 'ExentoIVA', 'Serie', 'Folio', 'Referencia', 'OtrosImptos', 'ImpSinRet', 'IVARetenido', 'ISRRetenido', 'GranTotal', 'EjercicioAsignado', 'PeriodoAsignado', 'IdCuenta', 'IVAPagNoAcred', 'UUID'),
        ('Asociación de nodo de pago(AP)', 'UUIDRep', 'NumNodoPago', 'GuidReferencia', 'AplicationType'),
        ('Periodo de causación de IVA(R)', 'EjercicioAsignado', 'PeriodoAsignado'),
        ('Póliza(P)', 'Fecha', 'TipoPol', 'Folio', 'Clase', 'IdDiario', 'Concepto', 'SistOrig', 'Impresa', 'Ajuste', 'Guid'),
        ('Asociación movimiento(AM)', 'UUID'),
        ('Comprobantes(MC)', 'IdCuentaFlujoEfectivo', 'IdSegmentoNegCtaFlujo', 'Fecha', 'Serie', 'Folio', 'UUID', 'ClaveRastreo', 'Referencia', 'IdProveedor', 'CodigoConceptoIETU', 'ImpNeto', 'ImpNetoME', 'IdCuentaNeto', 'IdSegmentoNegNeto', 'PorIVA', 'ImporteIVA', 'ImporteIVAME', 'IVATasaExcenta', 'IdCuentaIVA', 'IdSegmentoNegIVA', 'NombreImpuesto', 'ImpImpuesto', 'ImpImpuestoME', 'IdCuentaImpuesto', 'IdSegmentoNegImp', 'ImpOtrosGastos', 'ImpOtrosGastosME', 'IdCuentaOtrosGastos', 'IdSegmentoNegOtrosGastos', 'IVARetenido', 'IVARetenidoME', 'IdCuentaRetIVA', 'IdSegmentoNegRetIVA', 'ISRRetenido', 'ISRRetenidoME', 'IdCuentaRetISR', 'IdSegmentoNegRetISR', 'NombreOtrasRetenciones', 'ImpOtrasRetenciones', 'ImpOtrasRetencionesME', 'IdCuentaOtrasRetenciones', 'IdSegmentoNegOtrasRet', 'BaseIVADIOT', 'BaseIETU', 'IVANoAcreditable', 'ImpTotalErogacion', 'IVAAcreditable', 'ImpExtra1', 'ImpExtra2', 'IdCategoria', 'IdSubCategoria', 'TipoCambio', 'IdDocGastos', 'EsCapturaCompleta', 'FolioStr'),
        ('Movimiento de póliza(M)', 'IdCuenta', 'Referencia', 'TipoMovto', 'Importe', 'IdDiario', 'ImporteME', 'Concepto', 'IdSegNeg'),
        ('Dispersiones de pago(DP)', 'UUID', 'UUIDRep', 'GuidRef', 'NumNodoPago', 'FechaPago', 'TotalPago', 'TipoCambio', 'TotalPagoComprobante'),
        ('Devolución de IVA (IETU)(W2)', 'IETUDeducible', 'IETUAcreditable', 'IETUModificado', 'IdConceptoIETU'),
        ('Movimientos de impuestos(I)', 'IdPersona', 'EjercicioAsignado', 'PeriodoAsignado', 'IdCuenta', 'AplicaImpuesto', 'Serie', 'Folio', 'Referencia', 'UUID', 'Origen', 'Computable', 'TipoMovimiento', 'TipoFactor', 'Impuesto', 'ObjetoImpuesto', 'NombreImpLocal', 'TasaOCuota', 'ImpBase', 'ImpImpuesto', 'ImpTotal', 'Desglosado', 'IVANoAcred', 'AcumulaIETU', 'IdConceptoIETU', 'IETUDeducible', 'IETUModificado', 'IETUAcreditable', 'GuidMov', 'GuidMovPadre', 'Migrado', 'ConceptoIVA', 'SubconceptoIVA', 'ClasificadorIVA', 'ProporcionDIOT', 'DeducibleDIOT'),
        ('Asociación documento(AD)', 'UUID'),
        ('Cheque(CH)', 'IdDocumentoDe', 'TipoDocumento', 'Folio', 'Fecha', 'FechaAplicacion', 'CodigoPersona', 'BeneficiarioPagador', 'IdCuentaCheques', 'CodigoMoneda', 'Total', 'Referencia', 'Origen', 'CuentaDestino', 'BancoDestino', 'Guid'),
        ('IngresosNoDepositados.1(DI)', 'IdDocumentoDe', 'TipoDocumento', 'Folio', 'Fecha', 'Ejercicio', 'Periodo', 'FechaAplicacion', 'EjercicioAp', 'PeriodoAp', 'CodigoPersona', 'BeneficiarioPagador', 'NatBancaria', 'Naturaleza', 'CodigoMoneda', 'CodigoMonedaTipoCambio', 'TipoCambio', 'Total', 'Referencia', 'Concepto', 'EsAsociado', 'UsuAutorizaPresupuesto', 'PosibilidadPago', 'EsProyectado', 'Origen', 'IdChequeOrigen', 'TipoCambioDeposito', 'IdDocumento', 'EsAnticipo', 'EsTraspasado', 'UsuarioCrea', 'UsuarioModifica', 'tieneCFD', 'Guid', 'CuentaOrigen', 'BancoOrigen', 'OtroMetodoDePago', 'NumeroCheque', 'NumAsoc'),
        ('Causación de IVA (Concepto de IETU)(E)', 'IdConceptoIETU'),
        ('Causación de IVA (IETU)(D)', 'IVATasa15NoAcred', 'IVATasa10NoAcred', 'IETU', 'Modificado', 'Origen', 'TotTasa16', 'BaseTasa16', 'IVATasa16', 'IVATasa16NoAcred', 'TotTasa11', 'BaseTasa11', 'IVATasa11', 'IVATasa11NoAcred', 'TotTasa8', 'BaseTasa8', 'IVATasa8', 'IVATasa8NoAcred'),
        ('Causación de IVA(C)', 'Tipo', 'TotTasa15', 'BaseTasa15', 'IVATasa15', 'TotTasa10', 'BaseTasa10', 'IVATasa10', 'TotTasa0', 'BaseTasa0', 'TotTasaExento', 'BaseTasaExento', 'TotOtraTasa', 'BaseOtraTasa', 'IVAOtraTasa', 'ISRRetenido', 'TotOtros', 'IVARetenido', 'Captado', 'NoCausar', 'IEPS'),
    ]

    for i, row_data in enumerate(headers, start=1):
        for j, val in enumerate(row_data, start=1):
            if val is not None:
                ws.cell(i, j, val)


# ─────────────────────────────────────────────────────────────────────
# HOJA 3 — Depósitos bancarios sin complemento
# ─────────────────────────────────────────────────────────────────────

def _generar_hoja_depositos_sin_complemento(wb, deps_sin_comp):
    """Hoja 3: depósitos del banco que no tienen complemento CFDI asociado."""
    ws = wb.create_sheet(title="Depósitos sin complemento")

    hdr_fill    = PatternFill("solid", fgColor="3D2B1F")   # café oscuro — contraste con hoja 2
    hdr_font    = Font(bold=True, color="FFFFFF", size=10)
    alt_fill    = PatternFill("solid", fgColor="FDF6F0")
    even_fill   = PatternFill("solid", fgColor="FFFFFF")
    warn_fill   = PatternFill("solid", fgColor="FCE4D6")
    border_thin = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )
    center = Alignment(horizontal='center', vertical='center')
    left   = Alignment(horizontal='left',   vertical='center')
    right  = Alignment(horizontal='right',  vertical='center')

    ws.merge_cells('A1:D1')
    t = ws['A1']
    t.value     = f"Depósitos bancarios sin complemento CFDI  ·  Total: {len(deps_sin_comp)}"
    t.font      = Font(bold=True, size=12, color="3D2B1F")
    t.alignment = left
    ws.row_dimensions[1].height = 22

    cols = [
        ('#',           5),
        ('Fecha',      13),
        ('Importe',    16),
        ('Descripción',70),
    ]
    for ci, (hdr, w) in enumerate(cols, 1):
        cell = ws.cell(2, ci, hdr)
        cell.fill = hdr_fill; cell.font = hdr_font
        cell.alignment = center; cell.border = border_thin
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[2].height = 18

    for i, mov in enumerate(deps_sin_comp, 1):
        ri    = i + 2
        rfill = even_fill if i % 2 == 0 else alt_fill
        fecha = mov['fecha'].strftime('%d/%m/%Y') if mov['fecha'] else '—'

        fila = [i, fecha, mov['importe'], mov['descripcion']]
        for ci, val in enumerate(fila, 1):
            cell = ws.cell(ri, ci, val)
            cell.fill = rfill; cell.border = border_thin
            if ci == 1:
                cell.alignment = center; cell.font = Font(size=9, color="888888")
            elif ci == 3:
                cell.number_format = '"$"#,##0.00'
                cell.alignment = right; cell.font = Font(bold=True, size=10)
            else:
                cell.alignment = left; cell.font = Font(size=10)
        ws.row_dimensions[ri].height = 16

    if deps_sin_comp:
        tr = len(deps_sin_comp) + 3
        ws.merge_cells(f'A{tr}:B{tr}')
        lbl = ws.cell(tr, 1, 'TOTAL SIN COMPLEMENTO')
        lbl.font = Font(bold=True, size=10, color="C00000"); lbl.alignment = right

        tot = ws.cell(tr, 3, sum(m['importe'] for m in deps_sin_comp))
        tot.number_format = '"$"#,##0.00'
        tot.font = Font(bold=True, size=11, color="C00000")
        tot.alignment = right; tot.fill = warn_fill; tot.border = border_thin

    ws.freeze_panes = 'A3'


# ─────────────────────────────────────────────────────────────────────
# HOJA 4 — Resumen de conciliación
# ─────────────────────────────────────────────────────────────────────

def _generar_hoja_resumen(wb, complementos, deps_sin_comp, polizas_generadas, polizas_omitidas):
    """Hoja 4: cuadro ejecutivo de conciliación CFDI vs banco."""
    ws = wb.create_sheet(title="Resumen conciliación")

    # Paleta
    AZUL_OSC  = "1F3864"
    AZUL_MED  = "2E74B5"
    VERDE     = "1E7145"
    ROJO      = "C00000"
    AMBAR     = "7F6000"
    GRIS_FONDO= "F2F2F2"
    BLANCO    = "FFFFFF"

    def celda(row, col, val, bold=False, size=10, color="000000",
              bg=None, fmt=None, align='left', border=False):
        cell = ws.cell(row, col, val)
        cell.font = Font(bold=bold, size=size, color=color)
        cell.alignment = Alignment(
            horizontal=align, vertical='center', wrap_text=True)
        if bg:
            cell.fill = PatternFill("solid", fgColor=bg)
        if fmt:
            cell.number_format = fmt
        if border:
            s = Side(style='thin', color='CCCCCC')
            cell.border = Border(left=s, right=s, top=s, bottom=s)
        return cell

    # ── Métricas ─────────────────────────────────────────────────────
    total_comps        = len(complementos)
    monto_total_comps  = sum(c['monto_total'] for c in complementos)

    conciliados        = [c for c in complementos if c.get('banco_ok')]
    no_conciliados     = [c for c in complementos if not c.get('banco_ok')]
    monto_conciliado   = sum(c['monto_total'] for c in conciliados)
    monto_no_conc      = sum(c['monto_total'] for c in no_conciliados)

    por_causa = {}
    for c in conciliados:
        k = c.get('banco_causa', 'exacto')
        por_causa[k] = por_causa.get(k, 0) + 1

    total_deps         = len(complementos) + len(deps_sin_comp)   # aproximado
    # Usar conteo real desde el campo banco_monto
    deps_con_comp      = sum(1 for c in conciliados if c.get('banco_monto'))
    monto_deps_con     = sum(c['banco_monto'] for c in conciliados if c.get('banco_monto'))

    deps_sin           = len(deps_sin_comp)
    monto_deps_sin     = sum(m['importe'] for m in deps_sin_comp)
    monto_total_banco  = monto_deps_con + monto_deps_sin

    polizas_gen        = len(polizas_generadas)
    polizas_om         = len(polizas_omitidas)

    diferencia_neta    = monto_total_banco - monto_total_comps

    # ── Anchos ───────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 3
    ws.column_dimensions['B'].width = 36
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 14
    ws.column_dimensions['F'].width = 3

    # ── Título ───────────────────────────────────────────────────────
    ws.merge_cells('B1:E1')
    t = ws.cell(1, 2, 'CONCILIACIÓN CFDI vs ESTADO DE CUENTA')
    t.font = Font(bold=True, size=14, color=BLANCO)
    t.alignment = Alignment(horizontal='center', vertical='center')
    t.fill = PatternFill("solid", fgColor=AZUL_OSC)
    ws.row_dimensions[1].height = 30

    ws.merge_cells('B2:E2')
    from datetime import date
    sub = ws.cell(2, 2, f'Yinshan SA de CV  ·  RFC: YIN080808FT6  ·  Generado: {date.today().strftime("%d/%m/%Y")}')
    sub.font = Font(size=9, color="888888")
    sub.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[2].height = 16

    r = 4  # fila de inicio

    def seccion(titulo, color_bg):
        nonlocal r
        ws.merge_cells(f'B{r}:E{r}')
        c = ws.cell(r, 2, titulo)
        c.font = Font(bold=True, size=10, color=BLANCO)
        c.fill = PatternFill("solid", fgColor=color_bg)
        c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        ws.row_dimensions[r].height = 18
        r += 1

    def fila_dato(label, val_n, val_m=None, color_val="000000", bold_val=False, bg=None):
        nonlocal r
        c_lbl = celda(r, 2, label, size=10, align='left')
        if bg: c_lbl.fill = PatternFill("solid", fgColor=bg)

        c_n = celda(r, 3, val_n, bold=bold_val, size=10, color=color_val,
                    fmt='#,##0', align='right', bg=bg)
        if bg: c_n.fill = PatternFill("solid", fgColor=bg)

        if val_m is not None:
            c_m = celda(r, 4, val_m, bold=bold_val, size=10, color=color_val,
                        fmt='"$"#,##0.00', align='right', bg=bg)
            if bg: c_m.fill = PatternFill("solid", fgColor=bg)
        ws.row_dimensions[r].height = 16
        r += 1

    def fila_cabecera():
        nonlocal r
        for col, txt, w_al in [(2,'Concepto','left'),(3,'Cantidad','right'),(4,'Monto','right'),(5,'','left')]:
            c = ws.cell(r, col, txt)
            c.font = Font(bold=True, size=9, color="555555")
            c.alignment = Alignment(horizontal=w_al, vertical='center')
            c.fill = PatternFill("solid", fgColor=GRIS_FONDO)
        ws.row_dimensions[r].height = 14
        r += 1

    def separador():
        nonlocal r
        ws.row_dimensions[r].height = 6
        r += 1

    # ── SECCIÓN 1: CFDI ──────────────────────────────────────────────
    seccion('① COMPLEMENTOS DE PAGO (CFDI)', AZUL_MED)
    fila_cabecera()
    fila_dato('Total complementos tipo P recibidos', total_comps, monto_total_comps)
    fila_dato('  ✓  Conciliados con depósito bancario', len(conciliados), monto_conciliado,
              color_val=VERDE, bold_val=True, bg="EBF5EB")
    fila_dato(f'       — Match exacto', por_causa.get('exacto',0), None)
    fila_dato(f'       — Match por tolerancia (±$2.00)', por_causa.get('tolerancia',0), None)
    fila_dato(f'       — Match agrupado (N comps = 1 depósito)', por_causa.get('agrupado',0), None)
    fila_dato('  ✗  Sin conciliar (no generan póliza)', len(no_conciliados), monto_no_conc,
              color_val=ROJO, bold_val=True, bg="FDEDED")
    separador()

    # ── SECCIÓN 2: BANCO ─────────────────────────────────────────────
    seccion('② ESTADO DE CUENTA BANORTE', "2E5E8E")
    fila_cabecera()
    fila_dato('Total depósitos registrados', deps_con_comp + deps_sin, monto_total_banco)
    fila_dato('  ✓  Con complemento CFDI asociado', deps_con_comp, monto_deps_con,
              color_val=VERDE, bold_val=True, bg="EBF5EB")
    fila_dato('  ✗  Sin complemento CFDI (revisar con cliente)', deps_sin, monto_deps_sin,
              color_val=ROJO, bold_val=True, bg="FDEDED")
    separador()

    # ── SECCIÓN 3: PÓLIZAS ───────────────────────────────────────────
    seccion('③ PÓLIZAS GENERADAS EN ESTE ARCHIVO', VERDE)
    fila_cabecera()
    fila_dato('Pólizas incluidas (solo conciliadas)', polizas_gen, monto_conciliado,
              color_val=VERDE, bold_val=True, bg="EBF5EB")
    fila_dato('Pólizas excluidas (sin conciliar)', polizas_om, monto_no_conc,
              color_val=ROJO, bold_val=True, bg="FDEDED")
    separador()

    # ── SECCIÓN 4: DIFERENCIA NETA ───────────────────────────────────
    seccion('④ DIFERENCIA NETA', "7F3F00" if abs(diferencia_neta) > 1000 else VERDE)
    fila_cabecera()
    color_dif = ROJO if abs(diferencia_neta) > 100 else VERDE
    bg_dif    = "FDEDED" if abs(diferencia_neta) > 100 else "EBF5EB"
    fila_dato('Banco − CFDI  (debe ser cercano a cero)', '', diferencia_neta,
              color_val=color_dif, bold_val=True, bg=bg_dif)
    separador()

    # ── Nota al pie ───────────────────────────────────────────────────
    ws.merge_cells(f'B{r}:E{r}')
    nota = ws.cell(r, 2,
        'Nota: La diferencia neta refleja complementos de períodos anteriores, '
        'CFDIs no timbrados, o depósitos de terceros no relacionados con facturación.')
    nota.font = Font(size=8, italic=True, color="888888")
    nota.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.row_dimensions[r].height = 28

    ws.freeze_panes = 'B4'


# ─────────────────────────────────────────────────────────────────────
# HOJA 5 — Conciliación línea por línea (depósito vs complemento)
# ─────────────────────────────────────────────────────────────────────

def _generar_hoja_conciliacion(wb, complementos, movimientos_banco):
    """Hoja 5: conciliación línea por línea — depósito banco | complemento CFDI.
    
    Estructura:
    - 1 fila por par (depósito, complemento).
    - Depósitos con N complementos agrupados → N filas; el monto del depósito
      solo aparece en la primera fila, las siguientes quedan con depósito en blanco.
    - Depósitos sin complemento → fila con columnas de complemento vacías.
    - Al final: filas de complementos sin depósito (solo lado CFDI).
    - Columna DIFERENCIA = importe banco − monto CFDI (debe ser cero).
    """
    from collections import defaultdict

    ws = wb.create_sheet(title="Conciliación")

    # ── Paleta ───────────────────────────────────────────────────────
    HDR_BANCO   = "1F4E79"   # azul marino
    HDR_CFDI    = "1E5631"   # verde oscuro
    HDR_DIFF    = "4A235A"   # morado
    FILL_BANCO  = PatternFill("solid", fgColor="D6E4F0")
    FILL_CFDI   = PatternFill("solid", fgColor="D5E8D4")
    FILL_DIFF_OK= PatternFill("solid", fgColor="E8F5E9")
    FILL_DIFF_NG= PatternFill("solid", fgColor="FCE4D6")
    FILL_NODEP  = PatternFill("solid", fgColor="FFF9C4")   # amarillo pálido — sin depo
    FILL_NOCOMP = PatternFill("solid", fgColor="FFF9C4")   # amarillo pálido — sin comp
    FILL_ALT    = PatternFill("solid", fgColor="F5F5F5")
    FILL_BLANCO = PatternFill("solid", fgColor="FFFFFF")
    ROJO        = "C00000"
    VERDE_F     = "1E5631"
    FONT_MONO   = 'Courier New'

    def borde():
        s = Side(style='thin', color='CCCCCC')
        return Border(left=s, right=s, top=s, bottom=s)

    def borde_medio():
        return Border(left=Side(style='medium', color='888888'),
                      right=Side(style='medium', color='888888'),
                      top=Side(style='thin', color='CCCCCC'),
                      bottom=Side(style='thin', color='CCCCCC'))

    center = Alignment(horizontal='center', vertical='center')
    left   = Alignment(horizontal='left',   vertical='center')
    right  = Alignment(horizontal='right',  vertical='center')

    # ── Anchos de columna ────────────────────────────────────────────
    anchos = {
        'A': 3,   # #
        'B': 13,  # Fecha banco
        'C': 9,   # Folio banco
        'D': 55,  # Concepto
        'E': 16,  # Importe banco
        'F': 2,   # separador
        'G': 13,  # Fecha pago CFDI
        'H': 9,   # Folio comp
        'I': 37,  # UUID (truncado)
        'J': 15,  # RFC receptor
        'K': 30,  # Cliente
        'L': 16,  # Monto CFDI
        'M': 2,   # separador
        'N': 14,  # Diferencia
    }
    for col, w in anchos.items():
        ws.column_dimensions[col].width = w

    # ── Fila 1 — Título ──────────────────────────────────────────────
    ws.merge_cells('A1:N1')
    t = ws.cell(1, 1, 'CONCILIACIÓN DEPÓSITOS BANCARIOS vs COMPLEMENTOS DE PAGO CFDI')
    t.font = Font(bold=True, size=13, color="FFFFFF")
    t.fill = PatternFill("solid", fgColor="1F3864")
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 24

    # ── Fila 2 — Grupos de encabezado ────────────────────────────────
    ws.merge_cells('B2:E2')
    hb = ws.cell(2, 2, 'ESTADO DE CUENTA BANORTE')
    hb.font = Font(bold=True, size=10, color="FFFFFF")
    hb.fill = PatternFill("solid", fgColor=HDR_BANCO)
    hb.alignment = center

    ws.merge_cells('G2:L2')
    hc = ws.cell(2, 7, 'COMPLEMENTO DE PAGO CFDI 4.0')
    hc.font = Font(bold=True, size=10, color="FFFFFF")
    hc.fill = PatternFill("solid", fgColor=HDR_CFDI)
    hc.alignment = center

    hd = ws.cell(2, 14, 'DIFERENCIA')
    hd.font = Font(bold=True, size=10, color="FFFFFF")
    hd.fill = PatternFill("solid", fgColor=HDR_DIFF)
    hd.alignment = center
    ws.row_dimensions[2].height = 18

    # ── Fila 3 — Encabezados de columna ──────────────────────────────
    hdrs = {
        1: ('#', 'center'),
        2: ('Fecha', 'center'),
        3: ('Folio', 'center'),
        4: ('Concepto / Descripción', 'left'),
        5: ('Importe', 'right'),
        7: ('Fecha Pago', 'center'),
        8: ('Folio Comp', 'center'),
        9: ('UUID', 'left'),
        10: ('RFC', 'center'),
        11: ('Cliente', 'left'),
        12: ('Monto CFDI', 'right'),
        14: ('Banco − CFDI', 'right'),
    }
    for col, (txt, aln) in hdrs.items():
        c = ws.cell(3, col, txt)
        c.font = Font(bold=True, size=9, color="333333")
        c.alignment = Alignment(horizontal=aln, vertical='center')
        c.fill = PatternFill("solid", fgColor="E8EAED")
        c.border = borde()
    ws.row_dimensions[3].height = 16
    ws.freeze_panes = 'B4'

    # ── Construir mapa depósito → complementos ────────────────────────
    dep_a_comps = defaultdict(list)
    for comp in complementos:
        if comp.get('banco_ok') and comp.get('banco_monto') and comp.get('banco_fecha'):
            key = (comp['banco_fecha'].strftime('%Y-%m-%d'),
                   round(comp['banco_monto'], 2),
                   comp.get('banco_desc', ''))
            dep_a_comps[key].append(comp)

    # Depósitos sin complemento
    deps_sin_comp = calcular_depositos_sin_complemento(complementos, movimientos_banco)
    deps_sin_set  = {(m['fecha'].strftime('%Y-%m-%d') if m['fecha'] else '',
                      round(m['importe'], 2)) for m in deps_sin_comp}

    # Ordenar depósitos: por fecha, luego por importe
    deps_ordenados = sorted(dep_a_comps.keys(), key=lambda k: (k[0], -k[1]))

    row = 4
    idx = 0

    def escribir_fila_banco(row, fecha, folio_b, concepto, importe, fill):
        f = ws.cell(row, 2, fecha)
        f.fill = fill; f.border = borde(); f.alignment = center; f.font = Font(size=9)
        fo = ws.cell(row, 3, folio_b)
        fo.fill = fill; fo.border = borde(); fo.alignment = center; fo.font = Font(size=9)
        con = ws.cell(row, 4, concepto)
        con.fill = fill; con.border = borde(); con.alignment = left; con.font = Font(size=9)
        imp = ws.cell(row, 5, importe)
        imp.number_format = '"$"#,##0.00'
        imp.fill = fill; imp.border = borde(); imp.alignment = right
        imp.font = Font(bold=True, size=9)

    def escribir_fila_cfdi(row, comp, fill_cfdi):
        if comp is None:
            for col in [7, 8, 9, 10, 11, 12]:
                c = ws.cell(row, col, '')
                c.fill = fill_cfdi; c.border = borde()
            return
        fecha_str = comp['fecha_pago'].strftime('%d/%m/%Y') if comp['fecha_pago'] else ''
        ws.cell(row, 7, fecha_str).alignment = center
        ws.cell(row, 8, comp['folio_comp']).alignment = center
        ws.cell(row, 9, comp['uuid_comp'][:36]).font = Font(name=FONT_MONO, size=8, color="444444")
        ws.cell(row, 10, comp['rfc_receptor']).alignment = center
        ws.cell(row, 11, comp['cliente']['nombre'][:28]).alignment = left
        m = ws.cell(row, 12, comp['monto_total'])
        m.number_format = '"$"#,##0.00'; m.alignment = right; m.font = Font(bold=True, size=9)
        for col in [7, 8, 9, 10, 11, 12]:
            c = ws.cell(row, col)
            c.fill = fill_cfdi; c.border = borde(); c.font = Font(size=9)

    def escribir_diferencia(row, importe_banco, monto_cfdi):
        diff = round(importe_banco - monto_cfdi, 2) if (importe_banco and monto_cfdi) else None
        fill_d = FILL_DIFF_OK if (diff is not None and abs(diff) < 2.01) else FILL_DIFF_NG
        d = ws.cell(row, 14, diff)
        d.number_format = '"$"#,##0.00'
        d.fill = fill_d; d.border = borde(); d.alignment = right
        d.font = Font(bold=(diff is not None and abs(diff) > 0.01),
                      size=9,
                      color=ROJO if (diff is not None and abs(diff) > 2.01) else "1E5631")

    # ── Depósitos con complemento ─────────────────────────────────────
    for key in deps_ordenados:
        fecha_dep_str, importe_dep, desc_dep = key
        comps = dep_a_comps[key]
        fecha_disp = comps[0]['banco_fecha'].strftime('%d/%m/%Y') if comps[0].get('banco_fecha') else fecha_dep_str

        # Folio banco — buscar en movimientos
        folio_b = ''
        for m in movimientos_banco:
            if m['fecha'] and m['fecha'].strftime('%Y-%m-%d') == fecha_dep_str \
               and abs(round(m['importe'],2) - importe_dep) < 0.01:
                desc_full = m['descripcion'] or ''
                # El folio es normalmente el campo Movimiento del banco (número)
                folio_b = str(desc_full).split()[0] if desc_full else ''
                desc_dep = desc_full[:60]
                break

        fill_b = FILL_BANCO if idx % 2 == 0 else PatternFill("solid", fgColor="C8DCF0")
        fill_c = FILL_CFDI  if idx % 2 == 0 else PatternFill("solid", fgColor="C4E0C3")

        for i, comp in enumerate(comps):
            ws.cell(row, 1, idx + 1 if i == 0 else '').alignment = center
            ws.cell(row, 1).font = Font(size=8, color="888888")

            if i == 0:
                escribir_fila_banco(row, fecha_disp, folio_b, desc_dep, importe_dep, fill_b)
            else:
                # Segunda fila del mismo depósito: banco en blanco
                for col in [2, 3, 4, 5]:
                    c = ws.cell(row, col, '')
                    c.fill = fill_b; c.border = borde()

            escribir_fila_cfdi(row, comp, fill_c)

            # Diferencia solo en primera fila
            if i == 0:
                total_cfdi_grupo = sum(c['monto_total'] for c in comps)
                escribir_diferencia(row, importe_dep, total_cfdi_grupo)
            else:
                d = ws.cell(row, 14, '')
                d.fill = FILL_DIFF_OK; d.border = borde()

            ws.row_dimensions[row].height = 15
            row += 1

        idx += 1

    # ── Depósitos sin complemento ─────────────────────────────────────
    for mov in deps_sin_comp:
        fecha_str = mov['fecha'].strftime('%d/%m/%Y') if mov['fecha'] else '—'
        desc = (mov['descripcion'] or '')[:60]
        ws.cell(row, 1, '').alignment = center
        escribir_fila_banco(row, fecha_str, '', desc, mov['importe'], FILL_NOCOMP)
        escribir_fila_cfdi(row, None, FILL_NOCOMP)
        # Diferencia: importe − 0 = importe (marcado como pendiente)
        d = ws.cell(row, 14, mov['importe'])
        d.number_format = '"$"#,##0.00'
        d.fill = FILL_DIFF_NG; d.border = borde(); d.alignment = right
        d.font = Font(bold=True, size=9, color=ROJO)
        ws.row_dimensions[row].height = 15
        row += 1

    # ── Complementos sin depósito ─────────────────────────────────────
    no_conc = [c for c in complementos if not c.get('banco_ok')]
    for comp in no_conc:
        ws.cell(row, 1, '').alignment = center
        for col in [2, 3, 4, 5]:
            c = ws.cell(row, col, '')
            c.fill = FILL_NODEP; c.border = borde()
        escribir_fila_cfdi(row, comp, FILL_NODEP)
        d = ws.cell(row, 14, -comp['monto_total'])
        d.number_format = '"$"#,##0.00'
        d.fill = FILL_DIFF_NG; d.border = borde(); d.alignment = right
        d.font = Font(bold=True, size=9, color=ROJO)
        ws.row_dimensions[row].height = 15
        row += 1

    # ── Fila de totales ───────────────────────────────────────────────
    row += 1
    tot_banco = sum(round(k[1],2) for k in dep_a_comps.keys()) + \
                sum(m['importe'] for m in deps_sin_comp)
    tot_cfdi  = sum(c['monto_total'] for c in complementos if c.get('banco_ok')) + \
                sum(c['monto_total'] for c in complementos if not c.get('banco_ok'))

    ws.merge_cells(f'A{row}:D{row}')
    lbl = ws.cell(row, 1, 'TOTALES')
    lbl.font = Font(bold=True, size=10, color="FFFFFF")
    lbl.fill = PatternFill("solid", fgColor="1F3864")
    lbl.alignment = right

    tot_b = ws.cell(row, 5, tot_banco)
    tot_b.number_format = '"$"#,##0.00'
    tot_b.font = Font(bold=True, size=10, color="FFFFFF")
    tot_b.fill = PatternFill("solid", fgColor=HDR_BANCO)
    tot_b.alignment = right; tot_b.border = borde()

    ws.merge_cells(f'G{row}:K{row}')
    ws.cell(row, 7, '').fill = PatternFill("solid", fgColor=HDR_CFDI)

    tot_c = ws.cell(row, 12, tot_cfdi)
    tot_c.number_format = '"$"#,##0.00'
    tot_c.font = Font(bold=True, size=10, color="FFFFFF")
    tot_c.fill = PatternFill("solid", fgColor=HDR_CFDI)
    tot_c.alignment = right; tot_c.border = borde()

    dif_final = round(tot_banco - tot_cfdi, 2)
    tot_d = ws.cell(row, 14, dif_final)
    tot_d.number_format = '"$"#,##0.00'
    tot_d.font = Font(bold=True, size=10, color="FFFFFF")
    tot_d.fill = PatternFill("solid", fgColor=HDR_DIFF)
    tot_d.alignment = right; tot_d.border = borde()
    ws.row_dimensions[row].height = 20

    # Leyenda de colores
    row += 2
    leyendas = [
        (FILL_BANCO, "Depósito con complemento CFDI"),
        (FILL_NOCOMP, "Depósito SIN complemento CFDI"),
        (FILL_NODEP, "Complemento SIN depósito bancario"),
        (FILL_DIFF_OK, "Diferencia dentro de tolerancia (≤ $2.00)"),
        (FILL_DIFF_NG, "Diferencia fuera de tolerancia — requiere revisión"),
    ]
    for fill, texto in leyendas:
        c_fill = ws.cell(row, 2)
        c_fill.fill = fill
        c_fill.border = borde()
        ws.merge_cells(f'C{row}:F{row}')
        c_txt = ws.cell(row, 3, texto)
        c_txt.font = Font(size=9, italic=True, color="444444")
        c_txt.alignment = left
        ws.row_dimensions[row].height = 14
        row += 1
