import hashlib
import os
import smtplib
import sqlite3
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
import pandas as pd
from PIL import Image as PILImage
from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_from_directory,
    session,
    url_for,
)
from werkzeug.utils import secure_filename

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "facturas.db"
EXCEL_PATH = BASE_DIR / "registro_facturas.xlsx"
COMPROBANTES_DIR = BASE_DIR / "comprobantes"
THUMBS_DIR = BASE_DIR / ".thumbs"

ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg", "webp", "pdf"}

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "clave-secreta-gestor-facturas-2026")
app.config["UPLOAD_FOLDER"] = str(COMPROBANTES_DIR)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db_and_dirs():
    COMPROBANTES_DIR.mkdir(parents=True, exist_ok=True)
    THUMBS_DIR.mkdir(parents=True, exist_ok=True)

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            rol TEXT NOT NULL CHECK (rol IN ('admin', 'usuario'))
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS movimientos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fecha TEXT NOT NULL,
            tipo TEXT NOT NULL CHECK (tipo IN ('Ingreso', 'Egreso')),
            concepto TEXT NOT NULL,
            categoria TEXT NOT NULL,
            metodo_pago TEXT NOT NULL CHECK (metodo_pago IN ('Efectivo', 'Tarjeta', 'Transferencia')),
            monto REAL NOT NULL,
            comprobante TEXT,
            usuario TEXT NOT NULL,
            creado_en TEXT NOT NULL
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS configuracion_correo (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            smtp_host TEXT NOT NULL DEFAULT '',
            smtp_port INTEGER NOT NULL DEFAULT 587,
            smtp_user TEXT NOT NULL DEFAULT '',
            smtp_password TEXT NOT NULL DEFAULT '',
            smtp_to TEXT NOT NULL DEFAULT '',
            notificar_nuevo INTEGER NOT NULL DEFAULT 1
        )
        """
    )

    cur.execute(
        """
        INSERT OR IGNORE INTO configuracion_correo
            (id, smtp_host, smtp_port, smtp_user, smtp_password, smtp_to, notificar_nuevo)
        VALUES (1, ?, ?, ?, ?, ?, 1)
        """,
        (
            os.getenv("SMTP_HOST", ""),
            int(os.getenv("SMTP_PORT", "587")),
            os.getenv("SMTP_USER", ""),
            os.getenv("SMTP_PASSWORD", ""),
            os.getenv("SMTP_TO", ""),
        ),
    )

    usuarios_iniciales = [
        ("admin", hash_password("admin123"), "admin"),
        ("usuario", hash_password("usuario123"), "usuario"),
    ]
    for username, pw_hash, rol in usuarios_iniciales:
        cur.execute(
            """
            INSERT OR IGNORE INTO usuarios (username, password_hash, rol)
            VALUES (?, ?, ?)
            """,
            (username, pw_hash, rol),
        )

    conn.commit()
    conn.close()


def obtener_config_correo() -> dict:
    conn = get_db_connection()
    row = conn.execute("SELECT * FROM configuracion_correo WHERE id = 1").fetchone()
    conn.close()
    if not row:
        return {
            "smtp_host": "",
            "smtp_port": 587,
            "smtp_user": "",
            "smtp_password": "",
            "smtp_to": "",
            "notificar_nuevo": 1,
        }
    return dict(row)


def generar_miniatura(comprobante_filename: str) -> Path | None:
    if not comprobante_filename:
        return None
    ext = comprobante_filename.rsplit(".", 1)[-1].lower()
    if ext not in {"png", "jpg", "jpeg", "webp"}:
        return None

    origen = COMPROBANTES_DIR / comprobante_filename
    if not origen.exists():
        return None

    thumb_path = THUMBS_DIR / f"thumb_{origen.stem}.png"
    try:
        with PILImage.open(origen) as img:
            img.convert("RGB").thumbnail((90, 90))
            img.save(thumb_path, format="PNG")
        return thumb_path
    except Exception:
        return None


def sincronizar_excel():
    conn = get_db_connection()
    df = pd.read_sql_query(
        """
        SELECT id, fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario
        FROM movimientos
        ORDER BY id ASC
        """,
        conn,
    )
    conn.close()

    with pd.ExcelWriter(EXCEL_PATH, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Movimientos")

    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb["Movimientos"]

    thumb_col = len(df.columns) + 1
    ws.cell(row=1, column=thumb_col, value="Vista Previa")
    ws.column_dimensions[openpyxl.utils.get_column_letter(thumb_col)].width = 16

    for idx, row in df.iterrows():
        excel_row = idx + 2
        ws.row_dimensions[excel_row].height = 68
        thumb_path = generar_miniatura(str(row.get("comprobante") or ""))
        if thumb_path and thumb_path.exists():
            try:
                xl_img = XLImage(str(thumb_path))
                xl_img.width = 60
                xl_img.height = 60
                cell_ref = f"{openpyxl.utils.get_column_letter(thumb_col)}{excel_row}"
                ws.add_image(xl_img, cell_ref)
            except Exception:
                pass

    wb.save(EXCEL_PATH)


def enviar_correo_movimiento(movimiento: dict, adjunto_path: Path | None):
    cfg = obtener_config_correo()
    if not cfg.get("notificar_nuevo"):
        return False, "Notificaciones desactivadas."
    if not (cfg.get("smtp_host") and cfg.get("smtp_user") and cfg.get("smtp_password") and cfg.get("smtp_to")):
        return False, "SMTP no configurado."

    try:
        msg = EmailMessage()
        msg["Subject"] = f"[{movimiento['tipo']}] {movimiento['concepto']} - ${movimiento['monto']:,.2f}"
        msg["From"] = cfg["smtp_user"]
        msg["To"] = cfg["smtp_to"]
        msg.set_content(
            f"Nuevo movimiento registrado:\n\n"
            f"Fecha: {movimiento['fecha']}\n"
            f"Tipo: {movimiento['tipo']}\n"
            f"Concepto: {movimiento['concepto']}\n"
            f"Categoría: {movimiento['categoria']}\n"
            f"Método de pago: {movimiento['metodo_pago']}\n"
            f"Monto: ${movimiento['monto']:,.2f}\n"
            f"Registrado por: {movimiento['usuario']}\n"
        )

        if adjunto_path and adjunto_path.exists():
            data = adjunto_path.read_bytes()
            ext = adjunto_path.suffix.lower().lstrip(".") or "octet-stream"
            maintype = "application" if ext == "pdf" else "image"
            subtype = "pdf" if ext == "pdf" else ("jpeg" if ext == "jpg" else ext)
            msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=adjunto_path.name)

        with smtplib.SMTP(cfg["smtp_host"], int(cfg["smtp_port"] or 587), timeout=15) as server:
            server.starttls()
            server.login(cfg["smtp_user"], cfg["smtp_password"])
            server.send_message(msg)

        return True, "Correo enviado correctamente."
    except Exception as exc:
        return False, f"Error SMTP: {exc}"


def procesar_creacion_movimiento():
    fecha = (request.form.get("fecha") or datetime.now().strftime("%Y-%m-%d")).strip()
    tipo = (request.form.get("tipo") or "Egreso").strip()
    concepto = (request.form.get("concepto") or "").strip()
    categoria = (request.form.get("categoria") or "General").strip()
    metodo_pago = (request.form.get("metodo_pago") or "Efectivo").strip()
    monto_raw = (request.form.get("monto") or "0").replace(",", ".").strip()

    if tipo not in {"Ingreso", "Egreso"}:
        tipo = "Egreso"
    if metodo_pago not in {"Efectivo", "Tarjeta", "Transferencia"}:
        metodo_pago = "Efectivo"

    try:
        monto = float(monto_raw)
        if monto <= 0:
            raise ValueError("Monto debe ser positivo")
    except ValueError:
        flash("Ingresa un monto válido mayor que cero.", "error")
        return redirect(url_for("dashboard"))

    if not concepto:
        flash("El concepto es obligatorio.", "error")
        return redirect(url_for("dashboard"))

    comprobante_nombre = None
    adjunto_path = None
    archivo = request.files.get("comprobante")
    if archivo and archivo.filename:
        if not allowed_file(archivo.filename):
            flash("Formato de archivo no permitido (usa PNG, JPG, JPEG, WEBP o PDF).", "error")
            return redirect(url_for("dashboard"))

        seguro = secure_filename(archivo.filename)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        comprobante_nombre = f"{timestamp}_{seguro}"
        adjunto_path = COMPROBANTES_DIR / comprobante_nombre
        archivo.save(adjunto_path)

    usuario_actual = session.get("usuario", "admin")
    creado_en = datetime.now().isoformat(timespec="seconds")

    conn = get_db_connection()
    conn.execute(
        """
        INSERT INTO movimientos
            (fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario, creado_en)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante_nombre, usuario_actual, creado_en),
    )
    conn.commit()
    conn.close()

    sincronizar_excel()

    ok_mail, msg_mail = enviar_correo_movimiento(
        {
            "fecha": fecha,
            "tipo": tipo,
            "concepto": concepto,
            "categoria": categoria,
            "metodo_pago": metodo_pago,
            "monto": monto,
            "usuario": usuario_actual,
        },
        adjunto_path,
    )
    if ok_mail:
        flash(f"Movimiento guardado y {msg_mail.lower()}", "success")
    else:
        flash(f"Movimiento guardado y sincronizado con Excel. ({msg_mail})", "success")

    return redirect(url_for("dashboard"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        pw_hash = hash_password(password)

        conn = get_db_connection()
        user = conn.execute(
            "SELECT id, username, rol FROM usuarios WHERE username = ? AND password_hash = ?",
            (username, pw_hash),
        ).fetchone()
        conn.close()

        if user:
            session["usuario"] = user["username"]
            session["rol"] = user["rol"]
            flash(f"Bienvenido, {user['username']}.", "success")
            return redirect(url_for("dashboard"))

        flash("Usuario o contraseña incorrectos.", "error")
        return render_template("login.html")

    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    flash("Sesión cerrada.", "success")
    return redirect(url_for("login"))


@app.route("/", methods=["GET", "POST"])
def dashboard():
    if "usuario" not in session:
        return redirect(url_for("login"))

    if request.method == "POST":
        return procesar_creacion_movimiento()

    q = (request.args.get("q") or "").strip()
    tipo_filtro = (request.args.get("tipo") or "").strip()
    metodo_filtro = (request.args.get("metodo") or "").strip()

    where_clauses = []
    params = []

    if q:
        where_clauses.append("(concepto LIKE ? OR categoria LIKE ? OR CAST(id AS TEXT) LIKE ? OR usuario LIKE ?)")
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q])

    if tipo_filtro in {"Ingreso", "Egreso"}:
        where_clauses.append("tipo = ?")
        params.append(tipo_filtro)

    if metodo_filtro in {"Efectivo", "Tarjeta", "Transferencia"}:
        where_clauses.append("metodo_pago = ?")
        params.append(metodo_filtro)

    where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    conn = get_db_connection()
    movimientos = conn.execute(
        f"""
        SELECT id, fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario
        FROM movimientos
        {where_sql}
        ORDER BY fecha DESC, id DESC
        """,
        params,
    ).fetchall()

    totales = conn.execute(
        """
        SELECT
            COALESCE(SUM(CASE WHEN tipo = 'Ingreso' THEN monto ELSE 0 END), 0) AS total_ingresos,
            COALESCE(SUM(CASE WHEN tipo = 'Egreso' THEN monto ELSE 0 END), 0) AS total_egresos
        FROM movimientos
        """
    ).fetchone()

    usuarios_lista = []
    if session.get("rol") == "admin":
        usuarios_lista = conn.execute(
            "SELECT id, username, rol FROM usuarios ORDER BY id ASC"
        ).fetchall()

    conn.close()

    total_ingresos = float(totales["total_ingresos"] or 0)
    total_egresos = float(totales["total_egresos"] or 0)
    balance_neto = total_ingresos - total_egresos
    config_correo = obtener_config_correo()

    return render_template(
        "dashboard.html",
        usuario=session.get("usuario"),
        rol=session.get("rol"),
        movimientos=movimientos,
        total_ingresos=total_ingresos,
        total_egresos=total_egresos,
        balance_neto=balance_neto,
        usuarios_lista=usuarios_lista,
        config_correo=config_correo,
        q=q,
        tipo_filtro=tipo_filtro,
        metodo_filtro=metodo_filtro,
        hoy=datetime.now().strftime("%Y-%m-%d"),
    )


@app.route("/api/buscar")
def api_buscar():
    if "usuario" not in session:
        return jsonify({"error": "No autorizado"}), 401

    q = (request.args.get("q") or "").strip()
    tipo_filtro = (request.args.get("tipo") or "").strip()
    metodo_filtro = (request.args.get("metodo") or "").strip()

    where_clauses = []
    params = []

    if q:
        where_clauses.append("(concepto LIKE ? OR categoria LIKE ? OR CAST(id AS TEXT) LIKE ? OR usuario LIKE ?)")
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q])

    if tipo_filtro in {"Ingreso", "Egreso"}:
        where_clauses.append("tipo = ?")
        params.append(tipo_filtro)

    if metodo_filtro in {"Efectivo", "Tarjeta", "Transferencia"}:
        where_clauses.append("metodo_pago = ?")
        params.append(metodo_filtro)

    where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    conn = get_db_connection()
    rows = conn.execute(
        f"""
        SELECT id, fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario
        FROM movimientos
        {where_sql}
        ORDER BY fecha DESC, id DESC
        """,
        params,
    ).fetchall()
    conn.close()

    return jsonify([dict(r) for r in rows])


@app.route("/movimiento/nuevo", methods=["POST"])
def crear_movimiento():
    if "usuario" not in session:
        return redirect(url_for("login"))
    return procesar_creacion_movimiento()


@app.route("/movimiento/eliminar/<int:mov_id>", methods=["POST"])
def eliminar_movimiento(mov_id: int):
    if "usuario" not in session:
        return redirect(url_for("login"))
    if session.get("rol") != "admin":
        flash("Solo el administrador puede eliminar registros.", "error")
        return redirect(url_for("dashboard"))

    conn = get_db_connection()
    fila = conn.execute("SELECT comprobante FROM movimientos WHERE id = ?", (mov_id,)).fetchone()
    if fila:
        comp = fila["comprobante"]
        conn.execute("DELETE FROM movimientos WHERE id = ?", (mov_id,))
        conn.commit()
        if comp:
            ruta_comp = COMPROBANTES_DIR / comp
            if ruta_comp.exists():
                try:
                    ruta_comp.unlink()
                except Exception:
                    pass
        sincronizar_excel()
        flash("Movimiento eliminado.", "success")
    conn.close()
    return redirect(url_for("dashboard"))


@app.route("/admin/usuarios/crear", methods=["POST"])
def admin_crear_usuario():
    if "usuario" not in session:
        return redirect(url_for("login"))
    if session.get("rol") != "admin":
        flash("Acceso denegado: solo administradores.", "error")
        return redirect(url_for("dashboard"))

    nuevo_user = (request.form.get("nuevo_usuario") or "").strip()
    nueva_pass = request.form.get("nueva_password") or ""
    nuevo_rol = (request.form.get("nuevo_rol") or "usuario").strip()

    if len(nuevo_user) < 3 or len(nueva_pass) < 4:
        flash("El usuario debe tener al menos 3 caracteres y la contraseña al menos 4.", "error")
        return redirect(url_for("dashboard"))

    if nuevo_rol not in {"admin", "usuario"}:
        nuevo_rol = "usuario"

    conn = get_db_connection()
    try:
        conn.execute(
            "INSERT INTO usuarios (username, password_hash, rol) VALUES (?, ?, ?)",
            (nuevo_user, hash_password(nueva_pass), nuevo_rol),
        )
        conn.commit()
        flash(f"Usuario '{nuevo_user}' ({nuevo_rol}) creado correctamente.", "success")
    except sqlite3.IntegrityError:
        flash(f"El usuario '{nuevo_user}' ya existe.", "error")
    finally:
        conn.close()

    return redirect(url_for("dashboard"))


@app.route("/admin/correo/guardar", methods=["POST"])
def admin_guardar_correo():
    if "usuario" not in session:
        return redirect(url_for("login"))
    if session.get("rol") != "admin":
        flash("Acceso denegado: solo administradores.", "error")
        return redirect(url_for("dashboard"))

    smtp_host = (request.form.get("smtp_host") or "").strip()
    smtp_port_raw = (request.form.get("smtp_port") or "587").strip()
    smtp_user = (request.form.get("smtp_user") or "").strip()
    smtp_password = (request.form.get("smtp_password") or "").strip()
    smtp_to = (request.form.get("smtp_to") or "").strip()
    notificar_nuevo = 1 if request.form.get("notificar_nuevo") == "on" else 0

    try:
        smtp_port = int(smtp_port_raw)
    except ValueError:
        smtp_port = 587

    conn = get_db_connection()
    actual = conn.execute("SELECT smtp_password FROM configuracion_correo WHERE id = 1").fetchone()
    password_final = smtp_password if smtp_password else (actual["smtp_password"] if actual else "")

    conn.execute(
        """
        UPDATE configuracion_correo
        SET smtp_host = ?, smtp_port = ?, smtp_user = ?, smtp_password = ?, smtp_to = ?, notificar_nuevo = ?
        WHERE id = 1
        """,
        (smtp_host, smtp_port, smtp_user, password_final, smtp_to, notificar_nuevo),
    )
    conn.commit()
    conn.close()

    flash("Configuración de correo electrónico guardada.", "success")
    return redirect(url_for("dashboard"))


@app.route("/comprobantes/<path:filename>")
def ver_comprobante(filename: str):
    if "usuario" not in session:
        return redirect(url_for("login"))
    return send_from_directory(COMPROBANTES_DIR, filename)


@app.route("/exportar/excel")
def exportar_excel():
    if "usuario" not in session:
        return redirect(url_for("login"))
    sincronizar_excel()
    if not EXCEL_PATH.exists():
        flash("No hay archivo Excel disponible.", "error")
        return redirect(url_for("dashboard"))
    return send_from_directory(BASE_DIR, EXCEL_PATH.name, as_attachment=True)


if __name__ == "__main__":
    init_db_and_dirs()
    sincronizar_excel()
    app.run(host="127.0.0.1", port=5050, debug=True)