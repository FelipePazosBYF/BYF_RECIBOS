from __future__ import annotations

import json
import mimetypes
import os
import re
import smtplib
import tempfile
from email.message import EmailMessage
from typing import Optional

import pandas as pd

try:
    from pypdf import PdfReader, PdfWriter
except Exception as e:
    raise ImportError(
        "Falta instalar pypdf. Instalá con: pip install pypdf"
    ) from e


APP_FOLDER_NAME = "BYF_Envio_Recibos"
CONFIG_FILENAME = "config.json"
DRAFTS_FOLDER_NAME = "drafts_eml"

EMPLOYEE_REGEX = re.compile(r"Empleado\s*:\s*(\d+)", re.IGNORECASE)
REQUIRED_COLUMNS = ["Nombre", "Empleado", "Correo"]


# -------------------- App paths / config --------------------

def app_base_dir() -> str:
    return os.path.dirname(os.path.abspath(__file__))


def user_data_dir() -> str:
    local_appdata = os.environ.get("LOCALAPPDATA", "").strip()
    if local_appdata:
        base = os.path.join(local_appdata, APP_FOLDER_NAME)
    else:
        base = os.path.join(app_base_dir(), "_user_data")

    os.makedirs(base, exist_ok=True)
    return base


def config_path() -> str:
    return os.path.join(user_data_dir(), CONFIG_FILENAME)


def drafts_dir() -> str:
    path = os.path.join(user_data_dir(), DRAFTS_FOLDER_NAME)
    os.makedirs(path, exist_ok=True)
    return path


def load_config() -> dict:
    path = config_path()
    if not os.path.exists(path):
        return {}

    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
            if isinstance(data, dict):
                return data
            return {}
    except Exception:
        return {}


def save_config(data: dict):
    path = config_path()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)


def save_smtp_settings(cfg: dict):
    data = load_config()
    data["smtp"] = {
        "provider": str(cfg.get("provider", "Manual")).strip() or "Manual",
        "host": str(cfg.get("host", "")).strip(),
        "port": int(cfg.get("port", 587)),
        "user": str(cfg.get("user", "")).strip(),
        "password": str(cfg.get("password", "")),
        "from_email": str(cfg.get("from_email", "")).strip(),
        "use_tls": bool(cfg.get("use_tls", True)),
        "use_ssl": bool(cfg.get("use_ssl", False)),
    }
    save_config(data)


def load_smtp_settings() -> dict:
    data = load_config()
    smtp = data.get("smtp", {})
    if not isinstance(smtp, dict):
        return {}
    return smtp


def save_mail_content_settings(cfg: dict):
    data = load_config()
    data["mail_content"] = {
        "subject": str(cfg.get("subject", "")).strip(),
        "body": str(cfg.get("body", "")).strip(),
    }
    save_config(data)


def load_mail_content_settings() -> dict:
    data = load_config()
    mail_content = data.get("mail_content", {})
    if not isinstance(mail_content, dict):
        return {}
    return mail_content


# -------------------- Normalize helpers --------------------

def normalize_employee_code(value) -> str:
    text = str(value).strip()

    if text.endswith(".0"):
        text = text[:-2]

    digits = "".join(ch for ch in text if ch.isdigit())
    return digits if digits else text


def normalize_email(value) -> str:
    return str(value).strip()


def safe_filename(text: str) -> str:
    text = str(text).strip()
    invalid = '<>:"/\\|?*'
    for ch in invalid:
        text = text.replace(ch, "_")
    return text


# -------------------- Employees file --------------------

def load_employees_file(path: str) -> pd.DataFrame:
    ext = os.path.splitext(path)[1].lower()

    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(path, dtype=str)
    elif ext == ".csv":
        try:
            df = pd.read_csv(path, dtype=str, encoding="utf-8-sig")
        except Exception:
            df = pd.read_csv(path, dtype=str, encoding="latin1")
    else:
        raise ValueError("Formato no soportado. Usá Excel (.xlsx/.xls) o CSV.")

    df.columns = [str(c).strip() for c in df.columns]

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            "La planilla debe tener estas columnas exactas:\n"
            "Nombre | Empleado | Correo\n\n"
            f"Faltan: {', '.join(missing)}"
        )

    df = df[REQUIRED_COLUMNS].copy()
    df["Nombre"] = df["Nombre"].fillna("").astype(str).str.strip()
    df["Empleado"] = df["Empleado"].apply(normalize_employee_code)
    df["Correo"] = df["Correo"].apply(normalize_email)

    df = df[df["Empleado"].astype(str).str.strip() != ""].copy()

    duplicated = df[df["Empleado"].duplicated(keep=False)]
    if not duplicated.empty:
        repeated = duplicated["Empleado"].tolist()
        raise ValueError(
            "Hay códigos de empleado repetidos en la planilla.\n"
            f"Repetidos: {', '.join(repeated[:20])}"
        )

    return df.sort_values(by=["Nombre", "Empleado"]).reset_index(drop=True)


# -------------------- PDF analysis --------------------

def extract_text_from_page(page) -> str:
    try:
        return page.extract_text() or ""
    except Exception:
        return ""


def extract_employee_code_from_text(text: str) -> Optional[str]:
    match = EMPLOYEE_REGEX.search(text)
    if not match:
        return None
    return normalize_employee_code(match.group(1))


def analyze_pdf_against_employees(pdf_path: str, employees_df: pd.DataFrame) -> list[dict]:
    employees_map = {
        normalize_employee_code(row["Empleado"]): {
            "nombre": str(row["Nombre"]).strip(),
            "correo": str(row["Correo"]).strip(),
        }
        for _, row in employees_df.iterrows()
    }

    reader = PdfReader(pdf_path)
    rows: list[dict] = []

    for idx, page in enumerate(reader.pages, start=1):
        text = extract_text_from_page(page)
        emp_code = extract_employee_code_from_text(text)

        row = {
            "pagina": idx,
            "empleado": emp_code or "",
            "nombre": "",
            "correo": "",
            "estado": "",
            "detalle": "",
        }

        if not text.strip():
            row["estado"] = "ERROR"
            row["detalle"] = "No se pudo extraer texto de la página."
            rows.append(row)
            continue

        if not emp_code:
            row["estado"] = "ERROR"
            row["detalle"] = "No se encontró el campo 'Empleado:'."
            rows.append(row)
            continue

        info = employees_map.get(emp_code)
        if not info:
            row["estado"] = "ERROR"
            row["detalle"] = f"No existe el empleado {emp_code} en la planilla."
            rows.append(row)
            continue

        correo = info["correo"]
        nombre = info["nombre"]

        if not correo:
            row["estado"] = "ERROR"
            row["nombre"] = nombre
            row["detalle"] = f"El empleado {emp_code} no tiene correo cargado."
            rows.append(row)
            continue

        row["nombre"] = nombre
        row["correo"] = correo
        row["estado"] = "OK"
        row["detalle"] = "Listo para enviar."
        rows.append(row)

    return rows


# -------------------- PDF split --------------------

def export_single_page_pdf(pdf_path: str, page_number_1_based: int, output_path: str):
    reader = PdfReader(pdf_path)
    writer = PdfWriter()
    writer.add_page(reader.pages[page_number_1_based - 1])

    with open(output_path, "wb") as f:
        writer.write(f)


# -------------------- SMTP --------------------

def validate_smtp_config(cfg: dict):
    host = str(cfg.get("host", "")).strip()
    port = cfg.get("port", "")
    user = str(cfg.get("user", "")).strip()
    password = str(cfg.get("password", ""))
    from_email = str(cfg.get("from_email", "")).strip()
    use_tls = bool(cfg.get("use_tls", False))
    use_ssl = bool(cfg.get("use_ssl", False))

    if not host:
        raise ValueError("Falta el servidor SMTP.")
    if not str(port).strip():
        raise ValueError("Falta el puerto SMTP.")
    try:
        int(port)
    except Exception:
        raise ValueError("El puerto SMTP debe ser numérico.")
    if not user:
        raise ValueError("Falta el usuario SMTP.")
    if not password:
        raise ValueError("Falta la contraseña SMTP.")
    if not from_email:
        raise ValueError("Falta el correo remitente.")
    if use_tls and use_ssl:
        raise ValueError("No se puede usar STARTTLS y SSL al mismo tiempo.")


def test_smtp_connection(cfg: dict):
    validate_smtp_config(cfg)

    host = cfg["host"]
    port = int(cfg["port"])
    user = cfg["user"]
    password = cfg["password"]
    use_tls = bool(cfg.get("use_tls", False))
    use_ssl = bool(cfg.get("use_ssl", False))

    server = None
    try:
        if use_ssl:
            server = smtplib.SMTP_SSL(host, port, timeout=20)
        else:
            server = smtplib.SMTP(host, port, timeout=20)
            server.ehlo()
            if use_tls:
                server.starttls()
                server.ehlo()

        server.login(user, password)
    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass


def open_smtp_server(cfg: dict):
    host = cfg["host"]
    port = int(cfg["port"])
    user = cfg["user"]
    password = cfg["password"]
    use_tls = bool(cfg.get("use_tls", False))
    use_ssl = bool(cfg.get("use_ssl", False))

    if use_ssl:
        server = smtplib.SMTP_SSL(host, port, timeout=30)
        server.login(user, password)
        return server

    server = smtplib.SMTP(host, port, timeout=30)
    server.ehlo()
    if use_tls:
        server.starttls()
        server.ehlo()
    server.login(user, password)
    return server


# -------------------- Mail build --------------------

def render_body_template(body_template: str, nombre: str, empleado: str, correo: str) -> str:
    body = str(body_template)
    body = body.replace("{nombre}", nombre or "")
    body = body.replace("{empleado}", empleado or "")
    body = body.replace("{correo}", correo or "")
    return body


def build_email_message(
    from_email: str,
    to_email: str,
    subject: str,
    body: str,
    attachment_path: str,
) -> EmailMessage:
    msg = EmailMessage()
    msg["From"] = from_email
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.set_content(body)

    ctype, encoding = mimetypes.guess_type(attachment_path)
    if ctype is None or encoding is not None:
        ctype = "application/octet-stream"

    maintype, subtype = ctype.split("/", 1)

    with open(attachment_path, "rb") as f:
        data = f.read()

    msg.add_attachment(
        data,
        maintype=maintype,
        subtype=subtype,
        filename=os.path.basename(attachment_path),
    )
    return msg


# -------------------- Drafts EML --------------------

def clear_old_drafts():
    folder = drafts_dir()
    for name in os.listdir(folder):
        if name.lower().endswith(".eml"):
            path = os.path.join(folder, name)
            try:
                os.remove(path)
            except Exception:
                pass


def generate_email_files_from_analysis(
    pdf_path: str,
    analysis_rows: list[dict],
    subject: str,
    body_template: str,
    from_email: str,
) -> int:
    clear_old_drafts()

    temp_dir = tempfile.mkdtemp(prefix="byf_recibos_attach_")
    out_dir = drafts_dir()
    count = 0

    for row in analysis_rows:
        if row.get("estado") != "OK":
            continue

        pagina = int(row["pagina"])
        empleado = str(row["empleado"]).strip()
        nombre = str(row["nombre"]).strip()
        correo = str(row["correo"]).strip()

        pdf_name = safe_filename(f"Recibo_Empleado_{empleado}_{nombre or 'SIN_NOMBRE'}.pdf")
        pdf_path_out = os.path.join(temp_dir, pdf_name)
        export_single_page_pdf(pdf_path, pagina, pdf_path_out)

        body = render_body_template(body_template, nombre, empleado, correo)
        msg = build_email_message(
            from_email=from_email,
            to_email=correo,
            subject=subject,
            body=body,
            attachment_path=pdf_path_out,
        )

        eml_name = safe_filename(f"{count+1:04d}_{empleado}_{nombre or 'SIN_NOMBRE'}.eml")
        eml_path = os.path.join(out_dir, eml_name)

        with open(eml_path, "wb") as f:
            f.write(bytes(msg))

        count += 1

    return count


def send_generated_email_drafts(smtp_config: dict) -> int:
    from email import policy
    from email.parser import BytesParser

    validate_smtp_config(smtp_config)

    folder = drafts_dir()
    files = [
        os.path.join(folder, name)
        for name in os.listdir(folder)
        if name.lower().endswith(".eml")
    ]
    files.sort()

    if not files:
        raise RuntimeError("No hay borradores .eml generados para enviar.")

    count = 0
    server = None
    try:
        server = open_smtp_server(smtp_config)
        for path in files:
            with open(path, "rb") as f:
                msg = BytesParser(policy=policy.default).parse(f)
            server.send_message(msg)
            count += 1
    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass

    return count


# -------------------- Direct send --------------------

def send_emails_from_analysis(
    pdf_path: str,
    analysis_rows: list[dict],
    subject: str,
    body_template: str,
    smtp_config: dict,
) -> int:
    validate_smtp_config(smtp_config)

    temp_dir = tempfile.mkdtemp(prefix="byf_recibos_send_")
    count = 0
    server = None

    try:
        server = open_smtp_server(smtp_config)

        for row in analysis_rows:
            if row.get("estado") != "OK":
                continue

            pagina = int(row["pagina"])
            empleado = str(row["empleado"]).strip()
            nombre = str(row["nombre"]).strip()
            correo = str(row["correo"]).strip()

            pdf_name = safe_filename(f"Recibo_Empleado_{empleado}_{nombre or 'SIN_NOMBRE'}.pdf")
            pdf_path_out = os.path.join(temp_dir, pdf_name)
            export_single_page_pdf(pdf_path, pagina, pdf_path_out)

            body = render_body_template(body_template, nombre, empleado, correo)
            msg = build_email_message(
                from_email=smtp_config["from_email"],
                to_email=correo,
                subject=subject,
                body=body,
                attachment_path=pdf_path_out,
            )

            server.send_message(msg)
            count += 1

    finally:
        if server is not None:
            try:
                server.quit()
            except Exception:
                pass

    return count