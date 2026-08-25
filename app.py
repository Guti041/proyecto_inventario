import csv
import io
import pymysql
from flask import (
    Flask,
    Response,
    flash,
    make_response,
    redirect,
    render_template,
    request,
    session,
    url_for,
)
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

app = Flask(__name__)
app.secret_key = 'clave_secreta_inventario'


def obtener_conexion():
    return pymysql.connect(
        host='localhost',
        user='root',
        password='',
        db='proyecto_inventario',
        cursorclass=pymysql.cursors.DictCursor,
    )


# --- RUTAS DE AUTENTICACIÓN ---


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        usuario_input = request.form['usuario'].strip()
        password_input = request.form['password'].strip()

        conexion = obtener_conexion()
        with conexion.cursor() as cursor:
            cursor.execute(
                'SELECT * FROM usuarios WHERE usuario = %s AND password = %s;',
                (usuario_input, password_input),
            )
            usuario = cursor.fetchone()
        conexion.close()

        if usuario:
            session['logged_in'] = True
            session['user_id'] = usuario['id']
            session['nombre'] = usuario['nombre']
            flash(f'¡Bienvenido de nuevo, {usuario["nombre"]}!')
            return redirect(url_for('inicio'))
        else:
            flash('Usuario o contraseña incorrectos.')
            return redirect(url_for('login'))

    return render_template('login.html')


@app.route('/logout')
def logout():
    session.clear()
    flash('Has cerrado sesión correctamente.')
    return redirect(url_for('login'))


# --- RUTAS DEL INVENTARIO (PROTEGIDAS) ---


@app.route('/')
def inicio():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    busqueda = request.args.get('buscar', '')
    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        if busqueda:
            sql = 'SELECT * FROM productos WHERE nombre LIKE %s OR categoria LIKE %s ORDER BY fecha_creacion DESC;'
            cursor.execute(sql, (f'%{busqueda}%', f'%{busqueda}%'))
        else:
            cursor.execute(
                'SELECT * FROM productos ORDER BY fecha_creacion DESC;'
            )
        productos = cursor.fetchall()
    conexion.close()
    return render_template(
        'index.html', productos=productos, busqueda=busqueda
    )


@app.route('/guardar', methods=['POST'])
def guardar_producto():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    nombre = request.form['nombre'].strip()
    categoria = request.form['categoria'].strip()
    precio = float(request.form['precio'])
    stock = int(request.form['stock'])

    if precio <= 0 or stock < 0:
        flash('El precio debe ser mayor a 0 y el stock no puede ser negativo.')
        return redirect(url_for('inicio'))

    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        cursor.execute(
            'INSERT INTO productos (nombre, categoria, precio, stock) VALUES (%s, %s, %s, %s);',
            (nombre, categoria, precio, stock),
        )
    conexion.commit()
    conexion.close()

    flash('¡Producto agregado correctamente!')
    return redirect(url_for('inicio'))


@app.route('/editar/<int:id>')
def editar_producto(id):
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        cursor.execute('SELECT * FROM productos WHERE id = %s;', (id,))
        producto = cursor.fetchone()
        cursor.execute('SELECT * FROM productos ORDER BY fecha_creacion DESC;')
        productos = cursor.fetchall()
    conexion.close()

    return render_template(
        'index.html', productos=productos, producto_editar=producto
    )


@app.route('/actualizar', methods=['POST'])
def actualizar_producto():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    id_producto = request.form['id']
    nombre = request.form['nombre'].strip()
    categoria = request.form['categoria'].strip()
    precio = float(request.form['precio'])
    stock = int(request.form['stock'])

    if precio <= 0 or stock < 0:
        flash('El precio debe ser mayor a 0 y el stock no puede ser negativo.')
        return redirect(url_for('editar_producto', id=id_producto))

    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        cursor.execute(
            'UPDATE productos SET nombre = %s, categoria = %s, precio = %s, stock = %s WHERE id = %s;',
            (nombre, categoria, precio, stock, id_producto),
        )
    conexion.commit()
    conexion.close()

    flash('¡Producto actualizado correctamente!')
    return redirect(url_for('inicio'))


@app.route('/eliminar/<int:id>')
def eliminar_producto(id):
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        cursor.execute('DELETE FROM productos WHERE id = %s;', (id,))
    conexion.commit()
    conexion.close()

    flash('¡Producto eliminado correctamente!')
    return redirect(url_for('inicio'))


@app.route('/exportar/excel')
def exportar_excel():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        cursor.execute('SELECT * FROM productos;')
        productos = cursor.fetchall()
    conexion.close()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['ID', 'Nombre', 'Categoria', 'Precio', 'Stock'])

    for p in productos:
        writer.writerow([
            p['id'],
            p['nombre'],
            p['categoria'],
            p['precio'],
            p['stock'],
        ])

    response = make_response(output.getvalue())
    response.headers['Content-Disposition'] = (
        'attachment; filename=inventario.csv'
    )
    response.headers['Content-type'] = 'text/csv'
    return response


@app.route('/exportar/pdf')
def exportar_pdf():
    if not session.get('logged_in'):
        return redirect(url_for('login'))

    conexion = obtener_conexion()
    with conexion.cursor() as cursor:
        cursor.execute('SELECT * FROM productos;')
        productos = cursor.fetchall()
    conexion.close()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter)
    elements = []

    data = [['ID', 'Nombre', 'Categoría', 'Precio', 'Stock']]
    for p in productos:
        data.append([
            p['id'],
            p['nombre'],
            p['categoria'],
            f"${p['precio']:.2f}",
            p['stock'],
        ])

    table = Table(data)
    table.setStyle(
        TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#212529')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
            ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#f8f9fa')),
            ('GRID', (0, 0), (-1, -1), 1, colors.HexColor('#dee2e6')),
        ])
    )

    elements.append(table)
    doc.build(elements)
    buffer.seek(0)

    return Response(
        buffer,
        mimetype='application/pdf',
        headers={'Content-Disposition': 'inline; filename=inventario.pdf'},
    )


if __name__ == '__main__':
    app.run(debug=True)