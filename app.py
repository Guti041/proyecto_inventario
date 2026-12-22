import csv
import html
import io
import math
import os
import smtplib
import tempfile
from datetime import datetime
from email.message import EmailMessage
from dotenv import load_dotenv
import openpyxl
import pymysql
from flask import (
    Flask,
    Response,
    flash,
    jsonify,
    make_response,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from werkzeug.security import check_password_hash, generate_password_hash
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

load_dotenv()

app = Flask(__name__)
app.secret_key = os.environ.get('FLASK_SECRET_KEY') or 'clave_secreta_inventario'


@app.after_request
def agregar_cabeceras_no_cache(response):
    if request.endpoint != 'static':
        response.headers['Cache-Control'] = (
            'no-store, no-cache, must-revalidate, private, max-age=0'
        )
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '0'
    return response


def obtener_conexion():
    return pymysql.connect(
        host='localhost',
        user='root',
        password='',
        db='proyecto_inventario',
        cursorclass=pymysql.cursors.DictCursor,
    )


def _parse_float(value):
    try:
        parsed = float(value)
    except (TypeError, ValueError):
        return None
    if not math.isfinite(parsed):
        return None
    return parsed


def _parse_int(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _solo_admin(accion):
    if session.get('rol') != 'admin':
        flash(f'Acceso denegado: Solo los administradores pueden {accion}.', 'danger')
        return redirect(url_for('inicio'))
    return None


def _obtener_stats(cursor):
    cursor.execute('''
        SELECT
            (SELECT COUNT(*) FROM productos) AS total_productos,
            (SELECT COALESCE(SUM(total), 0) FROM ventas WHERE DATE(fecha_venta) = CURDATE()) AS ventas_dia,
            (SELECT COALESCE(SUM(stock), 0) FROM productos) AS stock_total,
            (SELECT COUNT(*) FROM productos WHERE stock <= 5) AS stock_bajo
    ''')
    row = cursor.fetchone() or {}
    return {
        'total_productos': int(row.get('total_productos') or 0),
        'ventas_dia': float(row.get('ventas_dia') or 0),
        'stock_total': int(row.get('stock_total') or 0),
        'stock_bajo': int(row.get('stock_bajo') or 0),
    }


# --- RUTAS DE AUTENTICACIÓN ---


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        usuario_input = (request.form.get('usuario') or '').strip()
        password_input = (request.form.get('password') or '').strip()

        if not usuario_input or not password_input:
            flash('Por favor ingresa usuario y contraseña.', 'warning')
            return redirect(url_for('login'))

        conexion = obtener_conexion()
        try:
            with conexion.cursor() as cursor:
                cursor.execute(
                    'SELECT * FROM usuarios WHERE usuario = %s;',
                    (usuario_input,),
                )
                usuario = cursor.fetchone()
        finally:
            conexion.close()

        password_valida = False
        if usuario:
            password_db = usuario['password'] or ''
            if password_db.startswith(('scrypt:', 'pbkdf2:')):
                try:
                    password_valida = check_password_hash(password_db, password_input)
                except ValueError:
                    password_valida = False
            else:
                password_valida = (password_db == password_input)

        if password_valida:
            session['logged_in'] = True
            session['user_id'] = usuario['id']
            session['nombre'] = usuario['nombre']
            session['rol'] = (usuario['rol'] or '').strip().lower()
            flash(f'¡Bienvenido de nuevo, {usuario["nombre"]}!', 'success')
            return redirect(url_for('inicio'))
        else:
            flash('Usuario o contraseña incorrectos.', 'danger')
            return redirect(url_for('login'))

    return render_template('login.html')


@app.route('/logout')
def logout():
    session.clear()
    session.modified = True
    flash('Has cerrado sesión correctamente.', 'info')
    return redirect(url_for('login'))


@app.route('/soporte', methods=['POST'])
def enviar_soporte():
    datos = request.get_json(silent=True) or request.form
    nombre_local = (datos.get('nombre_local') or '').strip()
    problema = (datos.get('problema') or '').strip()

    if not nombre_local or not problema:
        return jsonify({
            'ok': False,
            'mensaje': 'Por favor completa el nombre del local y la descripción del problema.',
        }), 400

    smtp_host = (os.environ.get('SMTP_HOST') or '').strip()
    smtp_port_raw = (os.environ.get('SMTP_PORT') or '').strip()
    smtp_user = (os.environ.get('SMTP_USER') or '').strip()
    smtp_pass = os.environ.get('SMTP_PASS') or ''
    support_to = (os.environ.get('SUPPORT_TO') or '').strip()

    smtp_port = _parse_int(smtp_port_raw)
    if (
        not smtp_host
        or smtp_port is None
        or not (1 <= smtp_port <= 65535)
        or not smtp_user
        or not smtp_pass
        or not support_to
    ):
        return jsonify({
            'ok': False,
            'mensaje': 'El servicio de soporte no está configurado en el servidor.',
        }), 500

    nombre_app = 'InventarioApp'
    fecha_reporte = datetime.now().strftime('%d/%m/%Y %H:%M:%S')
    asunto_local = nombre_local.replace('\r', ' ').replace('\n', ' ')
    local_html = html.escape(nombre_local)
    problema_html = html.escape(problema).replace('\r\n', '\n').replace('\n', '<br>')
    app_html = html.escape(nombre_app)

    mensaje = EmailMessage()
    mensaje['Subject'] = f'[Soporte] Nuevo reporte - {asunto_local}'
    mensaje['From'] = smtp_user
    mensaje['To'] = support_to
    mensaje.set_content(
        f'Soporte Técnico - {nombre_app}\n'
        f'Nuevo reporte de incidencia\n\n'
        f'Nombre del local: {nombre_local}\n\n'
        f'Descripción del problema:\n{problema}\n\n'
        f'Fecha y hora del reporte: {fecha_reporte}\n'
    )

    cuerpo_html = f"""<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8">
</head>
<body style="margin:0; padding:24px 12px; background-color:#f4f6f9; font-family:Arial, Helvetica, sans-serif;">
  <div style="max-width:600px; margin:0 auto; background-color:#ffffff; border-radius:10px; overflow:hidden; border:1px solid #dee2e6;">
    <div style="background-color:#212529; color:#ffffff; padding:20px 24px;">
      <div style="font-size:18px; font-weight:bold; margin:0;">Soporte Técnico - {app_html}</div>
      <div style="font-size:13px; color:#adb5bd; margin-top:4px;">Nuevo reporte de incidencia</div>
    </div>
    <div style="padding:24px; background-color:#ffffff; color:#212529;">
      <p style="margin:0 0 16px 0; font-size:14px; line-height:1.5;">
        <strong style="color:#212529;">Nombre del local:</strong> {local_html}
      </p>
      <p style="margin:0 0 8px 0; font-size:14px;">
        <strong style="color:#212529;">Descripción del problema:</strong>
      </p>
      <div style="background-color:#f8f9fa; border-left:4px solid #0d6efd; border-radius:4px; padding:14px 16px; font-size:14px; line-height:1.5; color:#212529;">
        {problema_html}
      </div>
      <p style="margin:20px 0 0 0; padding-top:12px; border-top:1px solid #e9ecef; font-size:12px; color:#6c757d;">
        Fecha y hora del reporte: {fecha_reporte}
      </p>
    </div>
  </div>
</body>
</html>"""
    mensaje.add_alternative(cuerpo_html, subtype='html')

    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=10) as servidor:
            servidor.ehlo()
            servidor.starttls()
            servidor.ehlo()
            servidor.login(smtp_user, smtp_pass)
            servidor.send_message(mensaje)
    except Exception:
        return jsonify({
            'ok': False,
            'mensaje': 'No se pudo enviar el reporte en este momento. Intenta nuevamente más tarde.',
        }), 502

    return jsonify({
        'ok': True,
        'mensaje': '¡Reporte enviado correctamente! El equipo de soporte lo revisará pronto.',
    }), 200


# --- RUTAS DEL INVENTARIO (PROTEGIDAS) ---


@app.route('/')
def inicio():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    busqueda = (request.args.get('q') or '').strip()

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            if busqueda:
                if busqueda.lower() == 'bajo':
                    cursor.execute('SELECT * FROM productos WHERE stock <= 5;')
                else:
                    cursor.execute(
                        'SELECT * FROM productos WHERE nombre LIKE %s OR categoria LIKE %s;',
                        (f'%{busqueda}%', f'%{busqueda}%'),
                    )
            else:
                cursor.execute('SELECT * FROM productos;')
            productos = cursor.fetchall()

            stats = _obtener_stats(cursor)
    finally:
        conexion.close()

    return render_template(
        'index.html', productos=productos, busqueda=busqueda, stats=stats
    )





@app.route('/guardar', methods=['POST'])
def guardar_producto():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    denegado = _solo_admin('agregar productos')
    if denegado:
        return denegado

    nombre = (request.form.get('nombre') or '').strip()
    categoria = (request.form.get('categoria') or '').strip()
    precio = _parse_float(request.form.get('precio'))
    stock = _parse_int(request.form.get('stock'))

    if not nombre or not categoria:
        flash('El nombre y la categoría son obligatorios.', 'warning')
        return redirect(url_for('inicio'))

    if precio is None or stock is None or precio <= 0 or stock < 0:
        flash('El precio debe ser mayor a 0 y el stock no puede ser negativo.', 'warning')
        return redirect(url_for('inicio'))

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            cursor.execute(
                'INSERT INTO productos (nombre, categoria, precio, stock) VALUES (%s, %s, %s, %s);',
                (nombre, categoria, precio, stock),
            )
        conexion.commit()
    finally:
        conexion.close()

    flash('¡Producto agregado correctamente!', 'success')
    return redirect(url_for('inicio'))


@app.route('/editar/<int:id>')
def editar_producto(id):
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    denegado = _solo_admin('editar productos')
    if denegado:
        return denegado

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            cursor.execute('SELECT * FROM productos WHERE id = %s;', (id,))
            producto = cursor.fetchone()
            if not producto:
                flash('El producto seleccionado no existe.', 'warning')
                return redirect(url_for('inicio'))
            cursor.execute('SELECT * FROM productos ORDER BY fecha_creacion DESC;')
            productos = cursor.fetchall()
            stats = _obtener_stats(cursor)
    finally:
        conexion.close()

    return render_template(
        'index.html',
        productos=productos,
        producto_editar=producto,
        busqueda='',
        stats=stats,
    )


@app.route('/actualizar', methods=['POST'])
def actualizar_producto():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    denegado = _solo_admin('editar productos')
    if denegado:
        return denegado

    id_producto = _parse_int(request.form.get('id'))
    nombre = (request.form.get('nombre') or '').strip()
    categoria = (request.form.get('categoria') or '').strip()
    precio = _parse_float(request.form.get('precio'))
    stock = _parse_int(request.form.get('stock'))

    if id_producto is None:
        flash('Producto no válido.', 'danger')
        return redirect(url_for('inicio'))

    if not nombre or not categoria:
        flash('El nombre y la categoría son obligatorios.', 'warning')
        return redirect(url_for('editar_producto', id=id_producto))

    if precio is None or stock is None or precio <= 0 or stock < 0:
        flash('El precio debe ser mayor a 0 y el stock no puede ser negativo.', 'warning')
        return redirect(url_for('editar_producto', id=id_producto))

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            cursor.execute(
                'UPDATE productos SET nombre = %s, categoria = %s, precio = %s, stock = %s WHERE id = %s;',
                (nombre, categoria, precio, stock, id_producto),
            )
        conexion.commit()
    finally:
        conexion.close()

    flash('¡Producto actualizado correctamente!', 'success')
    return redirect(url_for('inicio'))


@app.route('/eliminar/<int:id>', methods=['POST'])
def eliminar_producto(id):
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    denegado = _solo_admin('eliminar productos')
    if denegado:
        return denegado

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            cursor.execute('DELETE FROM productos WHERE id = %s;', (id,))
            eliminado = cursor.rowcount
        conexion.commit()
    finally:
        conexion.close()

    if eliminado:
        flash('Producto eliminado con éxito.', 'success')
    else:
        flash('El producto no existe o ya fue eliminado.', 'warning')
    return redirect(url_for('inicio'))


@app.route('/registrar_venta', methods=['POST'])
def registrar_venta():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    producto_id = _parse_int(request.form.get('producto_id'))
    cantidad = _parse_int(request.form.get('cantidad'))

    if producto_id is None or cantidad is None or cantidad <= 0:
        flash('La cantidad vendida debe ser un número entero mayor a 0.', 'warning')
        return redirect(url_for('inicio'))

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            cursor.execute(
                'SELECT stock, precio, nombre FROM productos WHERE id = %s;',
                (producto_id,),
            )
            producto = cursor.fetchone()

            if not producto:
                flash('El producto seleccionado no existe.', 'danger')
                return redirect(url_for('inicio'))

            if producto['stock'] < cantidad:
                flash(
                    f"Stock insuficiente para {producto['nombre']}. Solo quedan {producto['stock']} unidades.",
                    'warning',
                )
                return redirect(url_for('inicio'))

            total_venta = float(producto['precio']) * cantidad

            cursor.execute(
                'UPDATE productos SET stock = stock - %s WHERE id = %s AND stock >= %s;',
                (cantidad, producto_id, cantidad),
            )
            if cursor.rowcount == 0:
                conexion.rollback()
                flash(
                    f"Stock insuficiente para {producto['nombre']}.",
                    'warning',
                )
                return redirect(url_for('inicio'))

            cursor.execute(
                'INSERT INTO ventas (producto_id, cantidad, total) VALUES (%s, %s, %s);',
                (producto_id, cantidad, total_venta),
            )
        conexion.commit()
    finally:
        conexion.close()

    flash(
        f'¡Venta registrada con éxito! Total cobrado: ${total_venta:.2f}',
        'success',
    )
    return redirect(url_for('inicio'))


# --- RUTAS DE REPORTES Y EXPORTACIÓN ---


PERIODOS_REPORTE = {
    'dia': ('Del Día', 'DATE(v.fecha_venta) = CURDATE()'),
    'semanal': ('Semanal', 'YEARWEEK(v.fecha_venta, 1) = YEARWEEK(CURDATE(), 1)'),
    'mensual': (
        'Mensual',
        'YEAR(v.fecha_venta) = YEAR(CURDATE()) AND MONTH(v.fecha_venta) = MONTH(CURDATE())',
    ),
}


def _obtener_ventas_reporte(periodo_raw):
    periodo = (periodo_raw or 'dia').strip().lower()
    if periodo not in PERIODOS_REPORTE:
        periodo = 'dia'
    etiqueta, condicion_sql = PERIODOS_REPORTE[periodo]

    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            query = f"""
                SELECT
                    v.id,
                    COALESCE(p.nombre, 'Producto eliminado') AS producto_nombre,
                    COALESCE(p.categoria, '-') AS categoria,
                    v.cantidad,
                    v.total,
                    v.fecha_venta
                FROM ventas v
                LEFT JOIN productos p ON v.producto_id = p.id
                WHERE {condicion_sql}
                ORDER BY v.fecha_venta DESC;
            """
            cursor.execute(query)
            ventas = cursor.fetchall()
    finally:
        conexion.close()

    return periodo, etiqueta, ventas


def _formatear_fecha_venta(valor):
    if hasattr(valor, 'strftime'):
        return valor.strftime('%d/%m/%Y %H:%M')
    return str(valor or '')


@app.route('/exportar/excel')
def exportar_excel():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    periodo, etiqueta, ventas = _obtener_ventas_reporte(request.args.get('periodo'))

    # Creamos un libro de Excel profesional con openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f'Ventas {etiqueta}'

    # Asegurar que las líneas de cuadrícula sean visibles
    ws.views.sheetView[0].showGridLines = True

    # Estilos profesionales
    header_fill = PatternFill(start_color="212529", end_color="212529", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Calibri", size=11)
    total_fill = PatternFill(start_color="E9ECEF", end_color="E9ECEF", fill_type="solid")
    total_font = Font(name="Calibri", size=11, bold=True, color="212529")

    thin_border = Border(
        left=Side(style='thin', color='DEE2E6'),
        right=Side(style='thin', color='DEE2E6'),
        top=Side(style='thin', color='DEE2E6'),
        bottom=Side(style='thin', color='DEE2E6')
    )

    # Escribir Título del Reporte en la fila 1
    ws.merge_cells('A1:F1')
    ws['A1'] = f'Reporte de Ventas - {etiqueta}'
    ws['A1'].font = Font(name="Calibri", size=14, bold=True, color="212529")
    ws['A1'].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Cabeceras de la tabla en la fila 3
    headers = ['ID Venta', 'Producto', 'Categoría', 'Cantidad', 'Total', 'Fecha y Hora']
    ws.append([])  # Fila 2 en blanco para separación
    ws.append(headers)  # Fila 3
    ws.row_dimensions[3].height = 22

    for col_num in range(1, 7):
        cell = ws.cell(row=3, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    total_unidades = 0
    total_recaudado = 0.0

    # Agregar los datos de las ventas
    for v in ventas:
        cantidad = int(v.get('cantidad') or 0)
        total = float(v.get('total') or 0)
        total_unidades += cantidad
        total_recaudado += total
        ws.append([
            v['id'],
            v['producto_nombre'],
            v['categoria'],
            cantidad,
            total,
            _formatear_fecha_venta(v.get('fecha_venta')),
        ])

    # Dar formato a las filas de datos
    if ventas:
        for row in ws.iter_rows(min_row=4, max_row=3 + len(ventas), min_col=1, max_col=6):
            ws.row_dimensions[row[0].row].height = 20
            for cell in row:
                cell.font = data_font
                cell.border = thin_border
                if cell.column in [1, 4, 5, 6]:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

                if cell.column == 5:
                    cell.number_format = '$#,##0.00'

    # Fila resumen de totales
    fila_total = 4 + len(ventas)
    ws.append(['', 'TOTAL GENERAL', '', total_unidades, total_recaudado, ''])
    ws.row_dimensions[fila_total].height = 22
    for col_num in range(1, 7):
        cell = ws.cell(row=fila_total, column=col_num)
        cell.fill = total_fill
        cell.font = total_font
        cell.border = thin_border
        cell.alignment = Alignment(
            horizontal="center" if col_num in [1, 4, 5, 6] else "left",
            vertical="center",
        )
        if col_num == 5:
            cell.number_format = '$#,##0.00'

    # Auto-ajustar el ancho de las columnas
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(max_len + 5, 14)

    # Guardar en memoria para enviarlo sin dejar archivos temporales en disco
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f'Reporte_ventas_{periodo}.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


@app.route('/exportar/pdf')
def exportar_pdf():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    periodo, etiqueta, ventas = _obtener_ventas_reporte(request.args.get('periodo'))

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    elements = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'TitleStyle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#212529'),
        spaceAfter=6,
        alignment=1,
    )
    subtitle_style = ParagraphStyle(
        'SubtitleStyle',
        parent=styles['Normal'],
        fontSize=10,
        textColor=colors.HexColor('#6c757d'),
        spaceAfter=14,
        alignment=1,
    )

    elements.append(Paragraph(f'Reporte de Ventas - {etiqueta}', title_style))
    elements.append(
        Paragraph(
            f'Generado el {datetime.now().strftime("%d/%m/%Y %H:%M")} | Registros: {len(ventas)}',
            subtitle_style,
        )
    )
    elements.append(Spacer(1, 6))

    if not ventas:
        elements.append(
            Paragraph('No se encontraron ventas registradas para el período seleccionado.', styles['Normal'])
        )
    else:
        data = [['ID', 'Producto', 'Categoría', 'Cant.', 'Total', 'Fecha y Hora']]
        total_unidades = 0
        total_recaudado = 0.0
        for v in ventas:
            cantidad = int(v.get('cantidad') or 0)
            total = float(v.get('total') or 0)
            total_unidades += cantidad
            total_recaudado += total
            data.append([
                v['id'],
                v['producto_nombre'],
                v['categoria'],
                cantidad,
                f'${total:,.2f}',
                _formatear_fecha_venta(v.get('fecha_venta')),
            ])
        data.append(['', 'TOTAL GENERAL', '', total_unidades, f'${total_recaudado:,.2f}', ''])

        table = Table(data, repeatRows=1)
        table.setStyle(
            TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#212529')),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('ALIGN', (1, 1), (2, -2), 'LEFT'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
                ('BACKGROUND', (0, 1), (-1, -2), colors.HexColor('#f8f9fa')),
                ('BACKGROUND', (0, -1), (-1, -1), colors.HexColor('#e9ecef')),
                ('FONTNAME', (0, -1), (-1, -1), 'Helvetica-Bold'),
                ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#dee2e6')),
                ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
            ])
        )
        elements.append(table)

    doc.build(elements)
    buffer.seek(0)

    return Response(
        buffer,
        mimetype='application/pdf',
        headers={'Content-Disposition': f'attachment; filename=Reporte_ventas_{periodo}.pdf'},
    )


# --- RUTA DE CONFIGURACIÓN INICIAL ---


@app.route('/crear-admin-seguro')
def crear_admin_seguro():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    denegado = _solo_admin('cifrar la contraseña de administrador')
    if denegado:
        return denegado

    nueva_clave = (os.environ.get('ADMIN_INIT_PASSWORD') or '').strip()
    conexion = obtener_conexion()
    try:
        with conexion.cursor() as cursor:
            cursor.execute('SELECT password FROM usuarios WHERE usuario = %s;', ('admin',))
            admin_row = cursor.fetchone()
            if not admin_row:
                flash('No se encontró el usuario admin.', 'warning')
                return redirect(url_for('inicio'))

            password_actual = admin_row['password'] or ''
            if nueva_clave:
                password_cifrado = generate_password_hash(nueva_clave)
            elif not password_actual.startswith(('scrypt:', 'pbkdf2:')):
                password_cifrado = generate_password_hash(password_actual)
            else:
                flash('La contraseña de admin ya está encriptada.', 'info')
                return redirect(url_for('inicio'))

            cursor.execute(
                'UPDATE usuarios SET password = %s WHERE usuario = %s;',
                (password_cifrado, 'admin'),
            )
        conexion.commit()
    finally:
        conexion.close()

    flash('Contraseña de administrador encriptada correctamente.', 'success')
    return redirect(url_for('inicio'))


# --- RUTA PARA EL HISTORIAL DE VENTAS ---
@app.route('/historial_ventas')
def historial_ventas():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    conexion = obtener_conexion()
    ventas = []
    try:
        with conexion.cursor() as cursor:
            # Consultamos las ventas uniendo la tabla ventas con productos para ver el nombre
            query = """
                SELECT v.id, p.nombre AS producto_nombre, v.cantidad, v.total, v.fecha_venta 
                FROM ventas v
                JOIN productos p ON v.producto_id = p.id
                ORDER BY v.fecha_venta DESC;
            """
            cursor.execute(query)
            ventas = cursor.fetchall()
    finally:
        conexion.close()

    return render_template('historial.html', ventas=ventas)

@app.route('/productos')
def listar_productos():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    busqueda = (request.args.get('q') or '').strip()
    if busqueda:
        return redirect(url_for('inicio', q=busqueda))
    return redirect(url_for('inicio'))


# --- ARRANQUE DE LA APLICACIÓN ---

if __name__ == '__main__':
    app.run(debug=True)