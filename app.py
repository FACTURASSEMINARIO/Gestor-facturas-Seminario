import hashlib
import io
import os
import smtplib
import tempfile
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
import pandas as pd
from PIL import Image as PILImage
import psycopg2
from psycopg2.extras import RealDictCursor
import requests
from flask import (
    Flask,
    flash,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from werkzeug.utils import secure_filename

BASE_DIR = Path(__file__).resolve().parent
TMP_DIR = Path(tempfile.gettempdir()) / "gestor_facturas_tmp"
COMPROBANTES_TMP = TMP_DIR / "comprobantes"
THUMBS_TMP = TMP_DIR / "thumbs"

ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg", "webp", "pdf"}

# Variables de entorno configuradas en Render
DATABASE_URL = os.getenv("DATABASE_URL", "").strip()
SUPABASE_URL = os.getenv("SUPABASE_URL", "").strip().rstrip("/")
SUPABASE_SERVICE_KEY = os.getenv("SUPABASE_SERVICE_KEY", "").strip()
SUPABASE_BUCKET = os.getenv("SUPABASE_BUCKET", "comprobantes").strip()

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY", "cambia-esta-clave-en-render-2026")
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def get_db_connection():
    if not DATABASE_URL:
        raise RuntimeError("Falta la variable de entorno DATABASE_URL de Supabase.")
    return psycopg2.connect(DATABASE_URL, cursor_factory=RealDictCursor, sslmode="require")


def init_db_and_dirs():
    COMPROBANTES_TMP.mkdir(parents=True, exist_ok=True)
    THUMBS_TMP.mkdir(parents=True, exist_ok=True)

    conn = get_db_connection()
    cur = conn.cursor()

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS usuarios (
            id SERIAL PRIMARY KEY,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            rol TEXT NOT NULL CHECK (rol IN ('admin', 'usuario'))
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS movimientos (
            id SERIAL PRIMARY KEY,
            fecha TEXT NOT NULL,
            tipo TEXT NOT NULL CHECK (tipo IN ('Ingreso', 'Egreso')),
            concepto TEXT NOT NULL,
            categoria TEXT NOT NULL,
            metodo_pago TEXT NOT NULL CHECK (metodo_pago IN ('Efectivo', 'Tarjeta', 'Transferencia')),
            monto DOUBLE PRECISION NOT NULL,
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
        INSERT INTO configuracion_correo
            (id, smtp_host, smtp_port, smtp_user, smtp_password, smtp_to, notificar_nuevo)
        VALUES (1, '', 587, '', '', '', 1)
        ON CONFLICT (id) DO NOTHING
        """
    )

    usuarios_iniciales = [
        ("admin", hash_password("admin123"), "admin"),
        ("usuario", hash_password("usuario123"), "usuario"),
    ]
    for username, pw_hash, rol in usuarios_iniciales:
        cur.execute(
            """
            INSERT INTO usuarios (username, password_hash, rol)
            VALUES (%s, %s, %s)
            ON CONFLICT (username) DO NOTHING
            """,
            (username, pw_hash, rol),
        )

    conn.commit()
    cur.close()
    conn.close()


try:
    if DATABASE_URL:
        init_db_and_dirs()
except Exception as exc:
    print(f"Aviso inicializando DB: {exc}")


def supabase_storage_enabled() -> bool:
    return bool(SUPABASE_URL and SUPABASE_SERVICE_KEY and SUPABASE_BUCKET)


def subir_comprobante(filename: str, data: bytes, content_type: str) -> Path:
    COMPROBANTES_TMP.mkdir(parents=True, exist_ok=True)
    local_path = COMPROBANTES_TMP / filename
    local_path.write_bytes(data)

    if supabase_storage_enabled():
        upload_url = f"{SUPABASE_URL}/storage/v1/object/{SUPABASE_BUCKET}/{filename}"
        headers = {
            "Authorization": f"Bearer {SUPABASE_SERVICE_KEY}",
            "apikey": SUPABASE_SERVICE_KEY,
            "Content-Type": content_type or "application/octet-stream",
            "x-upsert": "true",
        }
        try:
            resp = requests.post(upload_url, headers=headers, data=data, timeout=20)
            if resp.status_code not in (200, 201):
                print(f"Error subiendo a Supabase Storage: {resp.status_code} {resp.text}")
        except Exception as exc:
            print(f"Excepción subiendo a Supabase Storage: {exc}")

    return local_path


def obtener_bytes_comprobante(filename: str) -> bytes | None:
    safe_name = Path(filename).name
    local_path = COMPROBANTES_TMP / safe_name
    if local_path.exists():
        return local_path.read_bytes()

    if supabase_storage_enabled():
        download_url = f"{SUPABASE_URL}/storage/v1/object/authenticated/{SUPABASE_BUCKET}/{safe_name}"
        public_url = f"{SUPABASE_URL}/storage/v1/object/public/{SUPABASE_BUCKET}/{safe_name}"
        headers = {
            "Authorization": f"Bearer {SUPABASE_SERVICE_KEY}",
            "apikey": SUPABASE_SERVICE_KEY,
        }
        for url in (download_url, public_url):
            try:
                resp = requests.get(url, headers=headers, timeout=20)
                if resp.status_code == 200 and resp.content:
                    COMPROBANTES_TMP.mkdir(parents=True, exist_ok=True)
                    local_path.write_bytes(resp.content)
                    return resp.content
            except Exception:
                pass
    return None


def generar_miniatura(comprobante_filename: str) -> Path | None:
    if not comprobante_filename:
        return None
    ext = comprobante_filename.rsplit(".", 1)[-1].lower() if "." in comprobante_filename else ""
    if ext not in {"png", "jpg", "jpeg", "webp"}:
        return None

    data = obtener_bytes_comprobante(comprobante_filename)
    if not data:
        return None

    THUMBS_TMP.mkdir(parents=True, exist_ok=True)
    stem = Path(comprobante_filename).stem
    thumb_path = THUMBS_TMP / f"thumb_{stem}.png"
    try:
        with PILImage.open(io.BytesIO(data)) as img:
            img.convert("RGB").thumbnail((90, 90))
            img.save(thumb_path, format="PNG")
        return thumb_path
    except Exception:
        return None


def generar_excel_bytes() -> io.BytesIO:
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        """
        SELECT id, fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario
        FROM movimientos
        ORDER BY id ASC
        """
    )
    rows = cur.fetchall()
    cur.close()
    conn.close()

    df = pd.DataFrame(
        rows,
        columns=["id", "fecha", "tipo", "concepto", "categoria", "metodo_pago", "monto", "comprobante", "usuario"],
    )

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Movimientos")

    output.seek(0)
    wb = openpyxl.load_workbook(output)
    ws = wb["Movimientos"]

    thumb_col = len(df.columns) + 1
    col_letter = openpyxl.utils.get_column_letter(thumb_col)
    ws.cell(row=1, column=thumb_col, value="Vista Previa / Adjunto")
    ws.column_dimensions[col_letter].width = 24

    for idx, row in df.iterrows():
        excel_row = idx + 2
        comp_name = str(row.get("comprobante") or "").strip()
        if not comp_name or comp_name.lower() == "none":
            ws.cell(row=excel_row, column=thumb_col, value="Sin comprobante")
            continue

        ext = comp_name.rsplit(".", 1)[-1].lower() if "." in comp_name else ""
        if ext in {"png", "jpg", "jpeg", "webp"}:
            thumb_path = generar_miniatura(comp_name)
            if thumb_path and thumb_path.exists():
                ws.row_dimensions[excel_row].height = 72
                try:
                    xl_img = XLImage(str(thumb_path))
                    xl_img.width = 64
                    xl_img.height = 64
                    ws.add_image(xl_img, f"{col_letter}{excel_row}")
                except Exception:
                    ws.cell(row=excel_row, column=thumb_col, value=f"Imagen: {comp_name}")
            else:
                ws.cell(row=excel_row, column=thumb_col, value=f"Imagen: {comp_name}")
        elif ext == "pdf":
            ws.row_dimensions[excel_row].height = 24
            ws.cell(row=excel_row, column=thumb_col, value=f"PDF: {comp_name}")
        else:
            ws.row_dimensions[excel_row].height = 24
            ws.cell(row=excel_row, column=thumb_col, value=f"Archivo: {comp_name}")

    final_buffer = io.BytesIO()
    wb.save(final_buffer)
    final_buffer.seek(0)
    return final_buffer


def obtener_config_correo() -> dict:
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("SELECT * FROM configuracion_correo WHERE id = 1")
    row = cur.fetchone()
    cur.close()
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
        raw_bytes = archivo.read()
        adjunto_path = subir_comprobante(comprobante_nombre, raw_bytes, archivo.mimetype or "")

    usuario_actual = session.get("usuario", "admin")
    creado_en = datetime.now().isoformat(timespec="seconds")

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        """
        INSERT INTO movimientos
            (fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario, creado_en)
        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
        """,
        (fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante_nombre, usuario_actual, creado_en),
    )
    conn.commit()
    cur.close()
    conn.close()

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
        flash(f"Movimiento guardado en Supabase. ({msg_mail})", "success")

    return redirect(url_for("dashboard"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        pw_hash = hash_password(password)

        conn = get_db_connection()
        cur = conn.cursor()
        cur.execute(
            "SELECT id, username, rol FROM usuarios WHERE username = %s AND password_hash = %s",
            (username, pw_hash),
        )
        user = cur.fetchone()
        cur.close()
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
        where_clauses.append("(concepto ILIKE %s OR categoria ILIKE %s OR CAST(id AS TEXT) ILIKE %s OR usuario ILIKE %s)")
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q])

    if tipo_filtro in {"Ingreso", "Egreso"}:
        where_clauses.append("tipo = %s")
        params.append(tipo_filtro)

    if metodo_filtro in {"Efectivo", "Tarjeta", "Transferencia"}:
        where_clauses.append("metodo_pago = %s")
        params.append(metodo_filtro)

    where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        f"""
        SELECT id, fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario
        FROM movimientos
        {where_sql}
        ORDER BY fecha DESC, id DESC
        """,
        params,
    )
    movimientos = cur.fetchall()

    cur.execute(
        """
        SELECT
            COALESCE(SUM(CASE WHEN tipo = 'Ingreso' THEN monto ELSE 0 END), 0) AS total_ingresos,
            COALESCE(SUM(CASE WHEN tipo = 'Egreso' THEN monto ELSE 0 END), 0) AS total_egresos
        FROM movimientos
        """
    )
    totales = cur.fetchone()

    usuarios_lista = []
    if session.get("rol") == "admin":
        cur.execute("SELECT id, username, rol FROM usuarios ORDER BY id ASC")
        usuarios_lista = cur.fetchall()

    cur.close()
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
        where_clauses.append("(concepto ILIKE %s OR categoria ILIKE %s OR CAST(id AS TEXT) ILIKE %s OR usuario ILIKE %s)")
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q])

    if tipo_filtro in {"Ingreso", "Egreso"}:
        where_clauses.append("tipo = %s")
        params.append(tipo_filtro)

    if metodo_filtro in {"Efectivo", "Tarjeta", "Transferencia"}:
        where_clauses.append("metodo_pago = %s")
        params.append(metodo_filtro)

    where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute(
        f"""
        SELECT id, fecha, tipo, concepto, categoria, metodo_pago, monto, comprobante, usuario
        FROM movimientos
        {where_sql}
        ORDER BY fecha DESC, id DESC
        """,
        params,
    )
    rows = cur.fetchall()
    cur.close()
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
    cur = conn.cursor()
    cur.execute("SELECT comprobante FROM movimientos WHERE id = %s", (mov_id,))
    fila = cur.fetchone()
    if fila:
        comp = fila["comprobante"]
        cur.execute("DELETE FROM movimientos WHERE id = %s", (mov_id,))
        conn.commit()
        if comp:
            local_comp = COMPROBANTES_TMP / Path(comp).name
            if local_comp.exists():
                try:
                    local_comp.unlink()
                except Exception:
                    pass
        flash("Movimiento eliminado.", "success")
    cur.close()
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
    cur = conn.cursor()
    try:
        cur.execute(
            "INSERT INTO usuarios (username, password_hash, rol) VALUES (%s, %s, %s)",
            (nuevo_user, hash_password(nueva_pass), nuevo_rol),
        )
        conn.commit()
        flash(f"Usuario '{nuevo_user}' ({nuevo_rol}) creado correctamente.", "success")
    except psycopg2.IntegrityError:
        conn.rollback()
        flash(f"El usuario '{nuevo_user}' ya existe.", "error")
    finally:
        cur.close()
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
    cur = conn.cursor()
    cur.execute("SELECT smtp_password FROM configuracion_correo WHERE id = 1")
    actual = cur.fetchone()
    password_final = smtp_password if smtp_password else (actual["smtp_password"] if actual else "")

    cur.execute(
        """
        UPDATE configuracion_correo
        SET smtp_host = %s, smtp_port = %s, smtp_user = %s, smtp_password = %s, smtp_to = %s, notificar_nuevo = %s
        WHERE id = 1
        """,
        (smtp_host, smtp_port, smtp_user, password_final, smtp_to, notificar_nuevo),
    )
    conn.commit()
    cur.close()
    conn.close()

    flash("Configuración de correo electrónico guardada.", "success")
    return redirect(url_for("dashboard"))


@app.route("/comprobantes/<path:filename>")
def ver_comprobante(filename: str):
    if "usuario" not in session:
        return redirect(url_for("login"))

    safe_name = Path(filename).name
    data = obtener_bytes_comprobante(safe_name)
    if not data:
        flash("Comprobante no encontrado.", "error")
        return redirect(url_for("dashboard"))

    ext = safe_name.rsplit(".", 1)[-1].lower() if "." in safe_name else ""
    mime_map = {
        "pdf": "application/pdf",
        "png": "image/png",
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "webp": "image/webp",
    }
    mimetype = mime_map.get(ext, "application/octet-stream")
    return send_file(io.BytesIO(data), mimetype=mimetype, download_name=safe_name)


@app.route("/exportar/excel")
def exportar_excel():
    if "usuario" not in session:
        return redirect(url_for("login"))
    excel_stream = generar_excel_bytes()
    return send_file(
        excel_stream,
        as_attachment=True,
        download_name="registro_facturas.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    init_db_and_dirs()
    port = int(os.getenv("PORT", "5050"))
    app.run(host="0.0.0.0", port=port, debug=os.getenv("FLASK_DEBUG", "0") == "1")