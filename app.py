# app.py — Cobranza CFDI App · Yinshan SA de CV · Puerto 5052

from flask import Flask, request, jsonify, send_file, render_template
import io
import traceback
from motor import parsear_zip, parsear_banco_xlsx, validar_vs_banco, generar_layout, calcular_depositos_sin_complemento

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 150 * 1024 * 1024  # 150 MB


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/procesar', methods=['POST'])
def procesar():
    try:
        # ── Recibir archivos y parámetros ────────────────────────────
        zip_file   = request.files.get('zip_xmls')
        banco_file = request.files.get('banco_xlsx')
        folio_ini  = int(request.form.get('folio_inicial', 1))
        solo_validados = request.form.get('solo_validados', 'false').lower() == 'true'

        if not zip_file:
            return jsonify({'error': 'No se recibió el archivo ZIP'}), 400

        zip_bytes = zip_file.read()

        # ── 1. Parsear complementos tipo P ───────────────────────────
        complementos, errores_xml = parsear_zip(zip_bytes)

        if not complementos:
            return jsonify({
                'error': 'No se encontraron complementos de pago (tipo P) en el ZIP.',
                'errores_xml': errores_xml[:10],
            }), 400

        # ── 2. Validar vs banco si se subió el estado de cuenta ──────
        movimientos_banco = []
        if banco_file:
            banco_bytes = banco_file.read()
            try:
                movimientos_banco = parsear_banco_xlsx(banco_bytes)
                complementos = validar_vs_banco(complementos, movimientos_banco)
            except Exception as e:
                errores_xml.append(f"Error al leer banco: {e}")

        # ── 3. Generar layout CONTPAQi ───────────────────────────────
        incluir_no_validados = not solo_validados
        wb, generadas, omitidas = generar_layout(complementos, folio_ini, incluir_no_validados,
                                              movimientos_banco=movimientos_banco)

        # ── 4. Guardar en buffer y devolver ──────────────────────────
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        return send_file(
            buf,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name='Polizas_Cobranza_Yinshan.xlsx',
        )

    except Exception:
        tb = traceback.format_exc()
        return jsonify({'error': 'Error interno', 'detalle': tb}), 500


@app.route('/preview', methods=['POST'])
def preview():
    """Vista previa: devuelve JSON con resumen de complementos sin generar el Excel."""
    try:
        zip_file   = request.files.get('zip_xmls')
        banco_file = request.files.get('banco_xlsx')

        if not zip_file:
            return jsonify({'error': 'No se recibió el archivo ZIP'}), 400

        zip_bytes = zip_file.read()
        complementos, errores_xml = parsear_zip(zip_bytes)

        movimientos_banco = []
        if banco_file:
            banco_bytes = banco_file.read()
            try:
                movimientos_banco = parsear_banco_xlsx(banco_bytes)
                complementos = validar_vs_banco(complementos, movimientos_banco)
            except Exception as e:
                errores_xml.append(f"Error banco: {e}")

        resumen = []
        for c in complementos:
            resumen.append({
                'rfc':        c['rfc_receptor'],
                'cliente':    c['cliente']['nombre'][:45],
                'fecha':      c['fecha_pago'].strftime('%d/%m/%Y') if c['fecha_pago'] else '—',
                'monto':      c['monto_total'],
                'n_docs':     c['n_docs'],
                'en_catalogo': c['en_catalogo'],
                'banco_ok':   c.get('banco_ok', None),
                'uuid':       c['uuid_comp'][:8] + '…',
            })

        stats = {
            'total':         len(complementos),
            'con_banco':     sum(1 for c in complementos if c.get('banco_ok') is True),
            'sin_banco':     sum(1 for c in complementos if c.get('banco_ok') is False),
            'sin_validar':   sum(1 for c in complementos if c.get('banco_ok') is None),
            'fuera_catalogo': sum(1 for c in complementos if not c['en_catalogo']),
            'errores_xml':   len(errores_xml),
        }

        return jsonify({'stats': stats, 'complementos': resumen, 'errores': errores_xml[:10]})

    except Exception:
        tb = traceback.format_exc()
        return jsonify({'error': 'Error interno', 'detalle': tb}), 500


if __name__ == '__main__':
    import os
    port = int(os.environ.get('PORT', 5052))
    debug = os.environ.get('FLASK_ENV') != 'production'
    app.run(host='0.0.0.0', port=port, debug=debug)
