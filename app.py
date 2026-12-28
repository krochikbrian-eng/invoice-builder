#!/usr/bin/env python3
"""Invoice Builder - Flask app for managing Amazon Business order invoices."""

import os
import io
import math
import csv
import re
import sqlite3
import zipfile
import smtplib
import base64
import uuid
import urllib.request
import urllib.error
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime, date
from copy import copy
from collections import defaultdict

from flask import Flask, render_template, request, jsonify, send_file, make_response, session, redirect
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from reportlab.lib.pagesizes import letter
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
from reportlab.platypus import Image as RLImage
from openpyxl.drawing.image import Image as XLImage

import json as _json

app = Flask(__name__)

@app.errorhandler(Exception)
def _api_json_errors(e):
    """Return JSON (not an HTML page) when an /api/ call fails, and log the traceback.

    Without this the frontend receives '<!doctype ...' and shows
    'Unexpected token <' instead of the real error message.
    """
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        if request.path.startswith('/api/'):
            return jsonify({'error': e.description}), e.code
        return e
    import traceback as _tb
    app.logger.error("Unhandled error on %s:\n%s", request.path, _tb.format_exc())
    if request.path.startswith('/api/'):
        return jsonify({'error': f'{type(e).__name__}: {e}'}), 500
    raise e

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get('DATA_DIR', BASE_DIR)
os.makedirs(DATA_DIR, exist_ok=True)
LOGO_PATH = os.path.join(BASE_DIR, 'static', 'zero-logo.png')
DB_PATH = os.path.join(DATA_DIR, 'invoices.db')
TEMPLATE_PATH = os.path.join(BASE_DIR, 'invoice-template.xlsx')
CONFIG_PATH = os.path.join(DATA_DIR, 'config.json')

# ─── Company ────────────────────────────────────────────────────────────────
VALID_COMPANIES = ('zero', 'lime')
# Tipos de ítem, en el orden en que se muestran en la UI
# Tipos de ítem por defecto. La lista real se edita desde Configuración y se
# guarda en config.json ('item_types'). 'sistema' = no se puede borrar
# (comercial es el tipo por defecto y almacen activa el botón de MeliOS).
# 'mezclable' = se puede mezclar en un mismo envío con otros tipos mezclables.
DEFAULT_ITEM_TYPES = [
    {'key': 'comercial', 'label': 'Comercial', 'emoji': '🏢', 'mezclable': False, 'sistema': True},
    {'key': 'personal',  'label': 'Personal',  'emoji': '👤', 'mezclable': False},
    {'key': 'especial',  'label': 'Especial',  'emoji': '⭐', 'mezclable': False},
    {'key': 'almacen',   'label': 'Almacén',   'emoji': '🏬', 'mezclable': False, 'sistema': True},
    {'key': 'revisar',   'label': 'Revisar',   'emoji': '🔎', 'mezclable': False},
    {'key': 'ale_a',     'label': 'Ale A',     'emoji': '🏷️', 'mezclable': False},
    {'key': 'ale_esp',   'label': 'Ale Esp',   'emoji': '🏷️', 'mezclable': False},
    {'key': 'brian_a',   'label': 'Brian A',   'emoji': '🏷️', 'mezclable': False},
    {'key': 'brian_esp', 'label': 'Brian Esp', 'emoji': '🏷️', 'mezclable': False},
]
SYSTEM_ITEM_TYPES = ('comercial', 'almacen')

def get_item_types():
    """Lista de tipos de ítem configurada (o la de fábrica)."""
    try:
        tipos = load_config().get('item_types')
    except Exception:
        tipos = None
    if not isinstance(tipos, list) or not tipos:
        tipos = [dict(t) for t in DEFAULT_ITEM_TYPES]
    out, vistos = [], set()
    for t in tipos:
        if not isinstance(t, dict) or not t.get('key') or t['key'] in vistos:
            continue
        vistos.add(t['key'])
        out.append({'key': str(t['key']), 'label': str(t.get('label') or t['key']),
                    'emoji': str(t.get('emoji') or '🏷️'), 'mezclable': bool(t.get('mezclable')),
                    'sistema': t['key'] in SYSTEM_ITEM_TYPES})
    for k in SYSTEM_ITEM_TYPES:            # los de sistema siempre existen
        if k not in vistos:
            base = next(d for d in DEFAULT_ITEM_TYPES if d['key'] == k)
            out.insert(0 if k == 'comercial' else len(out), dict(base, sistema=True))
    return out

def item_type_keys():
    return tuple(t['key'] for t in get_item_types())
COMPANY_NAMES = {'zero': 'Zero International', 'lime': 'Lime Square LLC'}
# Etiquetas cortas, iguales a las del switch de empresa en la UI
COMPANY_UI_NAMES = {'zero': 'Zero', 'lime': 'Limesquare'}

# Per-company branding for the generated invoice (logo, header sender/customer, footer bank/warranty)
INVOICE_BRAND = {
    'zero': {
        'logo': 'zero-logo.png',
        'sender': ['7265 NW 74TH ST UNIT 9', 'MEDLEY, Florida 33166'],
        'customer': 'Menta Granizada SRL',
        'cust_name': 'Name: Menta Granizada SRL',
        'cust_address': 'Vera 1150',
        'cust_city': 'City:Buenos Aires,ARG',
        'cust_zip': 'ZIP: 1414',
        'cust_cuit': 'CUIT: 30-71670182-0',
        'ship_to': 'Same',
        'incoterms': 'Incoterms: EXW',
        'warranty': ['TERMS OF WARRANTY: 30 DAYS', 'NO CHARGER'],
        'bank': ['Bank Acc. Name', 'Bank Acc. Nº', 'SWIFT:'],
    },
    'lime': {
        'logo': 'lime-logo.png',
        'sender': ['30 W. 26th Street', 'New York, NY 10010'],
        'customer': 'INMERSIA SRL',
        'cust_name': 'Name: INMERSIA SRL',
        'cust_address': 'Av Scalabrini Ortiz 85',
        'cust_city': 'City: CABA, Argentina',
        'cust_zip': 'ZIP: 1417',
        'cust_cuit': 'CUIT: 30-71798023-5',
        'ship_to': 'Same',
        'incoterms': 'Incoterms: EXW',
        'warranty': ['TERMS OF WARRANTY: 90 DAYS'],
        'bank': ['All transfers to: LimeSquare LLC', 'Routing Number: 026073150',
                 'Bank Acc. N° 822000789644', 'SWIFT/BIC: CMFGUS33',
                 'Wise Adress: 30 W. 26th Street, New York NY 10010'],
    },
}

def invoice_brand(company):
    return INVOICE_BRAND.get(company if company in VALID_COMPANIES else 'zero', INVOICE_BRAND['zero'])

def logo_path(company):
    return os.path.join(BASE_DIR, 'static', invoice_brand(company)['logo'])

def get_company():
    """Resolve the active company from the request (header, query, or body)."""
    rol_empresa = ROLE_COMPANY.get(session.get('role')) if request else None
    if rol_empresa:                       # usuario limitado a una empresa: no se puede elegir otra
        return rol_empresa
    c = str(request.headers.get('X-Company') or request.args.get('company') or '').strip().lower()
    if c not in VALID_COMPANIES:
        try:
            body = request.get_json(silent=True) or {}
            c = str(body.get('company', '')).strip().lower()
        except Exception:
            c = ''
    return c if c in VALID_COMPANIES else 'zero'


# ─── Config ─────────────────────────────────────────────────────────────────
DEFAULT_CONFIG = {'accepted_pos': ['9999', '99999']}
_COMPANY_KEYS = ('accepted_pos', 'last_invoice_number', 'email', 'smtp', 'sendgrid_api_key', 'sendgrid_from')

# Cuenta de Amazon Business habilitada por empresa. El CSV trae la columna
# "Correo electrónico del usuario de la cuenta": si no coincide, se rechaza el archivo.
DEFAULT_ACCOUNT_EMAILS = {
    'zero': ['zerointerllc@gmail.com'],
    'lime': ['ironcladimportsllc@gmail.com'],
}
CSV_ACCOUNT_EMAIL_COL = 'Correo electrónico del usuario de la cuenta'

# ─── Columnas del CSV de Amazon Business (español e inglés) ──────────────────
# Amazon exporta el mismo reporte con los encabezados en el idioma de la cuenta.
# Cada clave lógica lista los nombres posibles; el primero es el que se muestra
# en los mensajes de error.
CSV_ALIASES = {
    'po':            ['Número de PO', 'PO Number'],
    'delivery':      ['Estado de entrega', 'Delivery Status'],
    'title':         ['Cargo', 'Title'],
    'asin':          ['ASIN'],
    'order_id':      ['Id. de pedido', 'Order ID'],
    'tracking':      ['N.º de seguimiento del transportista', 'Carrier Tracking #'],
    'qty':           ['Cantidad de artículos', 'Item Quantity'],
    'subtotal':      ['Subtotal de artículo', 'Item Subtotal'],
    'order_date':    ['Fecha del pedido', 'Order Date'],
    'order_status':  ['Estado del pedido', 'Order Status'],
    'net_total':     ['Total neto del artículo', 'Item Net Total'],
    'account_email': [CSV_ACCOUNT_EMAIL_COL, 'Account User Email'],
}
# Valor de "Estado de entrega" / "Delivery Status" que habilita la importación.
DELIVERED_VALUES = {'entregado', 'delivered'}

def _migrate_config(cfg):
    """Ensure config has a per-company structure. Legacy flat config becomes 'zero'."""
    if not isinstance(cfg, dict):
        cfg = {}
    if 'companies' not in cfg:
        flat = {k: cfg[k] for k in _COMPANY_KEYS if k in cfg}
        flat.setdefault('accepted_pos', list(DEFAULT_CONFIG['accepted_pos']))
        globals_kept = {k: cfg[k] for k in ('tracking_api_key', 'warehouse_api_key', 'gemini_api_key', 'gemini_model', 'item_types', 'keepa_api_key', 'auth', 'session_secret') if k in cfg}
        cfg = {'companies': {'zero': flat}, **globals_kept}
    cfg.setdefault('companies', {})
    for comp in VALID_COMPANIES:
        cfg['companies'].setdefault(comp, {'accepted_pos': list(DEFAULT_CONFIG['accepted_pos'])})
    return cfg

import threading as _threading
_CFG_LOCK = _threading.RLock()

def _read_json_file(path, intentos=3):
    """Lee un JSON. Si existe pero no se puede leer, reintenta y después falla
    (nunca devuelve {} en silencio: eso borraría la configuración al guardar)."""
    if not os.path.exists(path):
        return {}
    import time as _t
    for i in range(intentos):
        try:
            with open(path) as f:
                data = _json.load(f)
            return data if isinstance(data, dict) else {}
        except Exception:
            if i == intentos - 1:
                raise RuntimeError(f'No se pudo leer {os.path.basename(path)}')
            _t.sleep(0.05)

def _write_json_file(path, data):
    """Escritura atómica: a un temporal y después os.replace (nunca queda a medias)."""
    tmp = f'{path}.{os.getpid()}.{_threading.get_ident()}.tmp'
    with open(tmp, 'w') as f:
        _json.dump(data, f, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, path)

def load_config():
    with _CFG_LOCK:
        return _migrate_config(_read_json_file(CONFIG_PATH))

def save_config(cfg):
    with _CFG_LOCK:
        _write_json_file(CONFIG_PATH, cfg)

def company_cfg(company=None):
    """Return the config sub-dict for a company (defaults to active company)."""
    if company not in VALID_COMPANIES:
        company = get_company()
    return load_config()['companies'][company]

def get_accepted_pos(company=None):
    return company_cfg(company).get('accepted_pos', DEFAULT_CONFIG['accepted_pos'])

def get_account_emails(company=None):
    """Correos de cuenta de Amazon Business aceptados para esta empresa."""
    if company not in VALID_COMPANIES:
        company = get_company()
    raw = company_cfg(company).get('account_emails')
    if raw is None:
        raw = DEFAULT_ACCOUNT_EMAILS.get(company, [])
    if isinstance(raw, str):
        raw = [raw]
    return [str(e).strip().lower() for e in raw if str(e).strip()]

def _norm_col(name):
    """Normaliza el nombre de una columna del CSV (sin tildes, minúsculas)."""
    import unicodedata
    s = unicodedata.normalize('NFKD', str(name or ''))
    s = ''.join(ch for ch in s if not unicodedata.combining(ch))
    return ' '.join(s.lower().replace('﻿', '').split())

_ALIAS_NORM = {k: [_norm_col(n) for n in names] for k, names in CSV_ALIASES.items()}

def csv_field_map(fieldnames):
    """clave lógica -> nombre real de la columna, resolviendo español/inglés."""
    by_norm = {}
    for f in (fieldnames or []):
        by_norm.setdefault(_norm_col(f), f)
    out = {}
    for key, norms in _ALIAS_NORM.items():
        for n in norms:
            if n in by_norm:
                out[key] = by_norm[n]
                break
    return out

def csv_lang(fmap):
    """'en' si el archivo trae los encabezados en inglés, 'es' si no."""
    title = fmap.get('title') or fmap.get('delivery') or ''
    return 'en' if _norm_col(title) in ('title', 'delivery status') else 'es'

def cell(row, fmap, key, default=''):
    f = fmap.get(key)
    return row.get(f, default) if f else default

def csv_account_emails(text):
    """Devuelve el set de correos de cuenta presentes en el CSV (puede ser vacío)."""
    reader = csv.DictReader(io.StringIO(text))
    fmap = csv_field_map(reader.fieldnames)
    if 'account_email' not in fmap:
        return None  # la columna no existe en ninguno de los dos idiomas
    found = set()
    for row in reader:
        val = clean_csv_value(cell(row, fmap, 'account_email')).lower()
        if val:
            found.add(val)
    return found

def get_po_types(company=None):
    """Mapping PO -> item type (ver get_item_types) for CSV imports."""
    raw = company_cfg(company).get('po_types', {}) or {}
    out = {}
    for po, t in raw.items():
        t = str(t).strip().lower()
        if t in item_type_keys():
            out[str(po).strip()] = t
    return out

def type_for_po(po, company=None, _cache=None):
    """Item type that corresponds to a PO number (defaults to 'comercial')."""
    mapping = _cache if _cache is not None else get_po_types(company)
    return mapping.get(str(po).strip(), 'comercial')

def _get_sendgrid_key(company=None):
    return (company_cfg(company).get('sendgrid_api_key', '') or os.environ.get('SENDGRID_API_KEY', ''))

def _get_sendgrid_from(company=None):
    return (company_cfg(company).get('sendgrid_from', '') or os.environ.get('SENDGRID_FROM', ''))

def _get_mailgun(company=None):
    """Return (api_key, domain, from_email, base_url) for Mailgun."""
    cc = company_cfg(company)
    api_key = cc.get('mailgun_api_key', '') or os.environ.get('MAILGUN_API_KEY', '')
    domain = cc.get('mailgun_domain', '') or os.environ.get('MAILGUN_DOMAIN', '')
    from_email = cc.get('mailgun_from', '') or os.environ.get('MAILGUN_FROM', '')
    region = (cc.get('mailgun_region', '') or os.environ.get('MAILGUN_REGION', 'us')).lower()
    base = 'https://api.eu.mailgun.net' if region == 'eu' else 'https://api.mailgun.net'
    return api_key, domain, from_email, base

def _get_resend(company=None):
    """Return (api_key, from_email) for Resend."""
    cc = company_cfg(company)
    api_key = cc.get('resend_api_key', '') or os.environ.get('RESEND_API_KEY', '')
    from_email = cc.get('resend_from', '') or os.environ.get('RESEND_FROM', '')
    return api_key, from_email

def send_email_with_attachments(files: list, to_email: str, subject: str, body: str,
                                  zip_data: bytes = None, zip_filename: str = None, company: str = 'zero'):
    rs_key, rs_from = _get_resend(company)
    mg_key, mg_domain, _mg_from, _mg_base = _get_mailgun(company)
    sg_key = _get_sendgrid_key(company)
    if rs_key and rs_from:
        _send_via_resend(company, files, to_email, subject, body, zip_data, zip_filename)
    elif mg_key and mg_domain:
        _send_via_mailgun(company, files, to_email, subject, body, zip_data, zip_filename)
    elif sg_key:
        _send_via_sendgrid(sg_key, company, files, to_email, subject, body, zip_data, zip_filename)
    else:
        _send_via_smtp(company_cfg(company), files, to_email, subject, body, zip_data, zip_filename)

def _send_via_resend(company: str, files: list, to_email: str, subject: str, body: str,
                     zip_data=None, zip_filename=None):
    api_key, from_email = _get_resend(company)
    if not api_key:
        raise ValueError("Resend no configurado (falta API key)")
    if not from_email:
        raise ValueError("Falta el remitente (From) de Resend — cargalo en Configuración")
    attachments = []
    if zip_data and not files:
        attachments.append({'filename': zip_filename or 'invoice.zip',
                            'content': base64.b64encode(zip_data).decode()})
    else:
        for fn, data, mt in files:
            attachments.append({'filename': fn, 'content': base64.b64encode(data).decode()})
    msg = {'from': from_email, 'to': [to_email], 'subject': subject, 'text': body}
    if attachments:
        msg['attachments'] = attachments
    payload = _json.dumps(msg).encode()
    req = urllib.request.Request('https://api.resend.com/emails', data=payload, headers={
        'Authorization': f'Bearer {api_key}',
        'Content-Type': 'application/json',
    }, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            if resp.status not in (200, 201, 202):
                raise ValueError(f"Resend error {resp.status}: {resp.read().decode('utf-8', 'replace')}")
    except urllib.error.HTTPError as e:
        detail = e.read().decode('utf-8', errors='replace')
        raise ValueError(f"Resend {e.code}: {detail}")

def _send_via_mailgun(company: str, files: list, to_email: str, subject: str, body: str,
                      zip_data=None, zip_filename=None):
    api_key, domain, from_email, base = _get_mailgun(company)
    if not api_key or not domain:
        raise ValueError("Mailgun no configurado (falta API key o dominio)")
    if not from_email:
        raise ValueError("Falta el remitente (From) de Mailgun — cargalo en Configuración")
    url = f"{base}/v3/{domain}/messages"
    boundary = uuid.uuid4().hex
    parts = []
    def add_field(name, value):
        parts.append((f'--{boundary}\r\n'
                      f'Content-Disposition: form-data; name="{name}"\r\n\r\n'
                      f'{value}\r\n').encode('utf-8'))
    add_field('from', from_email)
    add_field('to', to_email)
    add_field('subject', subject)
    add_field('text', body)
    if zip_data and not files:
        attachments = [(zip_filename or 'invoice.zip', zip_data, 'application/zip')]
    else:
        attachments = [(fn, data, mt) for (fn, data, mt) in files]
    for fn, data, mt in attachments:
        parts.append((f'--{boundary}\r\n'
                      f'Content-Disposition: form-data; name="attachment"; filename="{fn}"\r\n'
                      f'Content-Type: {mt}\r\n\r\n').encode('utf-8'))
        parts.append(data)
        parts.append(b'\r\n')
    parts.append(f'--{boundary}--\r\n'.encode('utf-8'))
    payload = b''.join(parts)
    auth = base64.b64encode(f'api:{api_key}'.encode()).decode()
    req = urllib.request.Request(url, data=payload, headers={
        'Authorization': f'Basic {auth}',
        'Content-Type': f'multipart/form-data; boundary={boundary}',
    }, method='POST')
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            if resp.status not in (200, 201, 202):
                raise ValueError(f"Mailgun error {resp.status}: {resp.read().decode('utf-8', 'replace')}")
    except urllib.error.HTTPError as e:
        detail = e.read().decode('utf-8', errors='replace')
        raise ValueError(f"Mailgun {e.code}: {detail}")

def _send_via_sendgrid(api_key: str, company: str, files: list, to_email: str,
                       subject: str, body: str, zip_data=None, zip_filename=None):
    from_email = _get_sendgrid_from(company)
    if not from_email:
        raise ValueError("SENDGRID_FROM no configurado — ingresá el email remitente en Configuración")
    attachments = []
    if zip_data and not files:
        attachments.append({
            'content': base64.b64encode(zip_data).decode(),
            'filename': zip_filename or 'invoice.zip',
            'type': 'application/zip',
            'disposition': 'attachment',
        })
    else:
        for filename, data, mime_type in files:
            attachments.append({
                'content': base64.b64encode(data).decode(),
                'filename': filename,
                'type': mime_type,
                'disposition': 'attachment',
            })
    msg = {
        'personalizations': [{'to': [{'email': to_email}]}],
        'from': {'email': from_email},
        'subject': subject,
        'content': [{'type': 'text/plain', 'value': body}],
    }
    if attachments:
        msg['attachments'] = attachments
    payload = _json.dumps(msg).encode()
    req = urllib.request.Request(
        'https://api.sendgrid.com/v3/mail/send',
        data=payload,
        headers={
            'Authorization': f'Bearer {api_key}',
            'Content-Type': 'application/json',
        },
        method='POST',
    )
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            if resp.status not in (200, 201, 202):
                raise ValueError(f"SendGrid error {resp.status}: {resp.read().decode()}")
    except urllib.error.HTTPError as e:
        body_text = e.read().decode('utf-8', errors='replace')
        try:
            errors = _json.loads(body_text).get('errors', [])
            detail = errors[0].get('message', body_text) if errors else body_text
        except Exception:
            detail = body_text
        raise ValueError(f"SendGrid {e.code}: {detail}")

def _send_via_smtp(cfg: dict, files: list, to_email: str, subject: str, body: str,
                   zip_data=None, zip_filename=None):
    smtp_cfg = cfg.get('smtp', {})
    smtp_server = smtp_cfg.get('server', 'smtp.gmail.com')
    smtp_port = int(smtp_cfg.get('port', 587))
    smtp_user = smtp_cfg.get('user', '')
    smtp_password = smtp_cfg.get('password', '')
    if not smtp_user or not smtp_password:
        raise ValueError("Credenciales SMTP no configuradas")
    msg = MIMEMultipart()
    msg['From'] = smtp_user
    msg['To'] = to_email
    msg['Subject'] = subject
    msg.attach(MIMEText(body, 'plain'))
    if zip_data and not files:
        attachment = MIMEBase('application', 'zip')
        attachment.set_payload(zip_data)
        encoders.encode_base64(attachment)
        attachment.add_header('Content-Disposition', 'attachment', filename=zip_filename)
        msg.attach(attachment)
    else:
        for filename, data, mime_type in files:
            maintype, subtype = mime_type.split('/', 1) if '/' in mime_type else ('application', 'octet-stream')
            attachment = MIMEBase(maintype, subtype)
            attachment.set_payload(data)
            encoders.encode_base64(attachment)
            attachment.add_header('Content-Disposition', 'attachment', filename=filename)
            msg.attach(attachment)
    with smtplib.SMTP(smtp_server, smtp_port, timeout=30) as server:
        server.ehlo()
        server.starttls()
        server.ehlo()
        server.login(smtp_user, smtp_password)
        server.sendmail(smtp_user, to_email, msg.as_string())

# ─── Database ───────────────────────────────────────────────────────────────

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    return conn

def init_db():
    conn = get_db()
    conn.executescript("""
        CREATE TABLE IF NOT EXISTS items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id TEXT NOT NULL,
            asin TEXT,
            title TEXT NOT NULL,
            price REAL NOT NULL,
            qty INTEGER NOT NULL,
            invoice_id INTEGER,
            status TEXT DEFAULT 'pending',
            po TEXT,
            order_date TEXT,
            order_status TEXT,
            total_neto REAL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (invoice_id) REFERENCES invoices(id)
        );
        CREATE TABLE IF NOT EXISTS invoices (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            invoice_number INTEGER NOT NULL UNIQUE,
            date TEXT NOT NULL,
            total REAL NOT NULL,
            items_count INTEGER NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
    """)
    # Migration: add type column if missing
    try:
        conn.execute("ALTER TABLE invoices ADD COLUMN type TEXT DEFAULT 'invoice'")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # Migration: add tracking column if missing
    try:
        conn.execute("ALTER TABLE items ADD COLUMN tracking TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # Migration: add company column to items and invoices (existing data = 'zero')
    for _tbl in ('items', 'invoices'):
        try:
            conn.execute(f"ALTER TABLE {_tbl} ADD COLUMN company TEXT DEFAULT 'zero'")
            conn.commit()
        except Exception:
            pass  # Column already exists
    # Migration: add item_type column (comercial/personal); existing + CSV data = 'comercial'
    try:
        conn.execute("ALTER TABLE items ADD COLUMN item_type TEXT DEFAULT 'comercial'")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # Migration: add discount column to invoices (percentage applied at generation)
    try:
        conn.execute("ALTER TABLE invoices ADD COLUMN discount REAL DEFAULT 0")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # Migration: peso unitario del producto en kg. Opcional: NULL = sin cargar.
    try:
        conn.execute("ALTER TABLE items ADD COLUMN weight REAL")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # ASINs que ya consultamos y no tienen peso cargado en MeliOS: así la
    # próxima pasada no los vuelve a consultar uno por uno.
    conn.execute("""
        CREATE TABLE IF NOT EXISTS asin_sin_peso (
            company TEXT NOT NULL,
            asin TEXT NOT NULL,
            checked_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            PRIMARY KEY (company, asin)
        )
    """)
    conn.commit()
    # Migration: medidas del paquete en cm (las trae Keepa). NULL = sin dato.
    for _col in ('pkg_length', 'pkg_width', 'pkg_height'):
        try:
            conn.execute(f"ALTER TABLE items ADD COLUMN {_col} REAL")
            conn.commit()
        except Exception:
            pass  # Column already exists
    # Migration: si el ítem salió de dividir otro, el id del ítem original (raíz).
    # Sirve para listarlo justo debajo del original.
    try:
        conn.execute("ALTER TABLE items ADD COLUMN split_from INTEGER")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # Migration: fecha en que el ítem se mandó al Almacén externo (NULL = nunca)
    try:
        conn.execute("ALTER TABLE items ADD COLUMN warehouse_at TEXT")
        conn.commit()
    except Exception:
        pass  # Column already exists
    # Clean items with invalid qty
    conn.execute("DELETE FROM items WHERE qty <= 0 AND status = 'pending'")
    conn.commit()
    # Fix tracking values stored with ="..." wrapper from Amazon CSV
    rows = conn.execute("SELECT id, tracking FROM items WHERE tracking LIKE '=\"%\"' OR tracking LIKE '=\"%'").fetchall()
    for row in rows:
        cleaned = clean_csv_value(row['tracking'])
        conn.execute("UPDATE items SET tracking = ? WHERE id = ?", (cleaned, row['id']))
    if rows:
        conn.commit()
    # Fix ASIN values stored with ="..." wrapper from Amazon CSV (numeric ISBN-style ASINs)
    arows = conn.execute("SELECT id, asin FROM items WHERE asin LIKE '=\"%\"' OR asin LIKE '=\"%'").fetchall()
    for row in arows:
        conn.execute("UPDATE items SET asin = ? WHERE id = ?", (clean_csv_value(row['asin']), row['id']))
    if arows:
        conn.commit()
    conn.close()

def get_next_invoice_number(company='zero'):
    conn = get_db()
    row = conn.execute("SELECT MAX(invoice_number) as max_num FROM invoices WHERE company = ?", (company,)).fetchone()
    conn.close()
    base = 2069 if company == 'zero' else 0
    db_max = row['max_num'] if row and row['max_num'] else base
    # Check config override (per company)
    config_max = company_cfg(company).get('last_invoice_number', 0) or 0
    return max(db_max, config_max) + 1

# ─── CSV Parsing ────────────────────────────────────────────────────────────

def clean_csv_value(val):
    """Clean Amazon Business CSV values like =\"99999\" or \"12.99\""""
    if val is None:
        return ''
    val = str(val).strip()
    # Remove Excel-style formula prefix (=), e.g. ="1338601296"
    if val.startswith('='):
        val = val[1:]
    # Remove surrounding double quotes (paired or a leftover leading/trailing one)
    if len(val) >= 2 and val.startswith('"') and val.endswith('"'):
        val = val[1:-1]
    elif val.startswith('"'):
        val = val[1:]
    elif val.endswith('"'):
        val = val[:-1]
    return val.strip()

# ─── Lookup de tracking (API externa) ───────────────────────────────────────
# Busca un tracking en envíos / devoluciones / almacén y devuelve título,
# precio y peso del producto para autocompletar el alta manual.
TRACKING_LOOKUP_URL = os.environ.get(
    'TRACKING_LOOKUP_URL',
    'https://xxsdwlnvpbnhmjgniisy.supabase.co/functions/v1/api-tracking-lookup')

def get_tracking_api_key():
    """La clave sale del entorno (preferido) o del config. Nunca del código."""
    return (os.environ.get('TRACKING_API_KEY', '')
            or load_config().get('tracking_api_key', '') or '').strip()

def parse_peso_kg(val):
    """La API devuelve el peso como texto ("0.45 kg", "1,15 kg"). Lo pasa a float en kg.

    Contempla gramos y libras por si alguna fila viene con otra unidad, y nunca
    lanza: si no se puede interpretar devuelve None.
    """
    if val is None or isinstance(val, bool):
        return None
    try:
        if isinstance(val, (int, float)):
            return parse_weight(val)
        txt = str(val).strip().lower()
        m = re.search(r'-?\d+(?:[.,]\d+)?', txt)
        if not m:
            return None
        kg = parse_weight(m.group(0))
        if kg is None:
            return None
        unidad = txt[m.end():].strip()
        if unidad.startswith('lb') or unidad.startswith('lib'):
            kg = round(kg * 0.45359237, 3)
        elif unidad.startswith('g') and not unidad.startswith('kg'):
            kg = round(kg / 1000, 3)
        return kg
    except (ValueError, TypeError):
        return None

def _tracking_lookup_call(tracking, api_key, timeout=6):
    """Una llamada a la API. Devuelve (status_code, dict) o lanza URLError."""
    body = _json.dumps({'tracking': tracking}).encode()
    req = urllib.request.Request(
        TRACKING_LOOKUP_URL, data=body, method='POST',
        headers={'Content-Type': 'application/json', 'x-api-key': api_key,
                 'Authorization': f'Bearer {api_key}'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, _json.loads(resp.read().decode() or '{}')
    except urllib.error.HTTPError as e:
        try:
            return e.code, _json.loads(e.read().decode() or '{}')
        except Exception:
            return e.code, {}

# ─── Alta en el Almacén (API externa) ───────────────────────────────────────
WAREHOUSE_ADD_URL = os.environ.get(
    'WAREHOUSE_ADD_URL',
    'https://xxsdwlnvpbnhmjgniisy.supabase.co/functions/v1/api-warehouse-add')
# Nombre de la empresa tal como lo espera el Almacén
WAREHOUSE_COMPANY = {'zero': 'Zero', 'lime': 'Lime'}
# Siempre se carga en el mismo depósito
WAREHOUSE_DEPOSITO = 'VTI'

def _asin_por_tracking(tracking):
    """Intenta resolver el ASIN de un tracking con la API de lookup. '' si no se puede."""
    key = get_tracking_api_key()
    if not key or not tracking:
        return ''
    for cand in dict.fromkeys([tracking, tracking.upper()]):
        try:
            status, data = _tracking_lookup_call(cand, key)
        except Exception:
            return ''
        if not isinstance(data, dict):
            continue
        for r in (data.get('results') or []):
            if isinstance(r, dict) and (r.get('asin') or '').strip():
                return (r.get('asin') or '').strip()
    return ''

# ─── Datos de producto por ASIN (API externa) ───────────────────────────────
# Devuelve, entre otras cosas, el peso del bulto. Se usa para completar el peso
# de los ítems, porque el reporte de Amazon no trae esa columna.
PRODUCT_DATA_URL = os.environ.get(
    'PRODUCT_DATA_URL',
    'https://xxsdwlnvpbnhmjgniisy.supabase.co/functions/v1/api-product-data')
ML_ACCOUNT_IDS = {
    'zero': os.environ.get('ML_ACCOUNT_ID_ZERO', '33d8aef7-c56c-46c4-8911-b7c6d748ccc5'),
    'lime': os.environ.get('ML_ACCOUNT_ID_LIME', 'c5f41c46-af7e-4e1f-8b13-87814faa997e'),
}
# Solo usamos el peso del bulto que se publica. 'amazon_weight' viene sucio
# (se vieron valores como '9G') y no es confiable para cargarlo automáticamente.
WEIGHT_FIELDS = ('ai_package_weight',)

def _product_data_call(asin, company, timeout=10):
    """Pide los datos de un ASIN en la cuenta de esa empresa. (status, dict)."""
    payload = {'asin': asin, 'mlAccountId': ML_ACCOUNT_IDS.get(company, '')}
    req = urllib.request.Request(
        PRODUCT_DATA_URL, data=_json.dumps(payload).encode(), method='POST',
        headers={'Content-Type': 'application/json'})
    key = os.environ.get('PRODUCT_DATA_API_KEY', '') or load_config().get('product_data_api_key', '')
    if key:
        req.add_header('Authorization', f'Bearer {key}')
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, _json.loads(resp.read().decode() or '{}')
    except urllib.error.HTTPError as e:
        try:
            return e.code, _json.loads(e.read().decode() or '{}')
        except Exception:
            return e.code, {}

def peso_por_asin(asin, company):
    """Peso en kg del producto, o None si no se pudo averiguar."""
    asin = (asin or '').strip()
    if not asin or company not in ML_ACCOUNT_IDS:
        return None
    try:
        status, data = _product_data_call(asin, company)
    except Exception as e:
        app.logger.warning('product-data falló para %s: %s', asin, e)
        return None
    if status >= 400 or not isinstance(data, dict):
        return None
    # La respuesta puede venir plana o anidada en 'product'/'data'
    fuentes = [data]
    for k in ('product', 'data', 'result'):
        if isinstance(data.get(k), dict):
            fuentes.append(data[k])
    for f in fuentes:
        for campo in WEIGHT_FIELDS:
            if campo in f and f[campo] not in (None, '', 0):
                kg = parse_peso_kg(f[campo])
                if kg:
                    return kg
    return None

# ─── Keepa: peso y medidas del paquete por ASIN (fuente principal) ──────────
KEEPA_URL = 'https://api.keepa.com/product'
KEEPA_DOMAIN = int(os.environ.get('KEEPA_DOMAIN', '1'))   # 1 = amazon.com

def get_keepa_api_key():
    """Clave de Keepa: del entorno (preferido) o del config. Nunca del código."""
    return (os.environ.get('KEEPA_API_KEY', '')
            or load_config().get('keepa_api_key', '') or '').strip()

def keepa_call(asin, timeout=20):
    """Consulta un ASIN en Keepa. Devuelve (producto | None, info) — info trae tokens/errores."""
    import gzip, urllib.parse
    key = get_keepa_api_key()
    if not key or not asin:
        return None, {'error': 'sin clave' if not key else 'sin ASIN'}
    # Keepa solo acepta la clave como parámetro de la URL; la llamada va directo a su API
    url = KEEPA_URL + '?' + urllib.parse.urlencode({'key': key, 'domain': KEEPA_DOMAIN, 'asin': asin})
    req = urllib.request.Request(url, headers={'Accept-Encoding': 'gzip'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read()
            if resp.headers.get('Content-Encoding') == 'gzip':
                raw = gzip.decompress(raw)
            data = _json.loads(raw.decode() or '{}')
    except urllib.error.HTTPError as e:
        try:
            raw = e.read()
            data = _json.loads(gzip.decompress(raw) if raw[:2] == b'\x1f\x8b' else raw)
        except Exception:
            data = {}
        return None, {'error': f'HTTP {e.code}', 'tokensLeft': data.get('tokensLeft')}
    except Exception as e:
        app.logger.warning('keepa falló para %s: %s', asin, e)
        return None, {'error': str(e)}
    info = {'tokensLeft': data.get('tokensLeft'), 'refillIn': data.get('refillIn'),
            'error': (data.get('error') or {}).get('message') if isinstance(data.get('error'), dict) else data.get('error')}
    prods = data.get('products') or []
    return (prods[0] if prods and isinstance(prods[0], dict) else None), info

def _keepa_num(v):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return v if v > 0 else None      # Keepa usa -1 / 0 cuando no hay dato

def keepa_paquete(asin):
    """Peso (kg) y medidas (cm) del PAQUETE según Keepa, o None si no hay dato."""
    p, _ = keepa_call((asin or '').strip())
    if not p:
        return None
    g = _keepa_num(p.get('packageWeight'))                    # gramos
    if not g:
        return None
    dims = [_keepa_num(p.get(k)) for k in ('packageLength', 'packageWidth', 'packageHeight')]  # mm
    dims_cm = [round(d / 10, 1) for d in dims] if all(dims) else None
    return {'weight': round(g / 1000, 3), 'dims': dims_cm}

def datos_paquete(asin, company, title=None):
    """Peso del paquete: 1) Keepa, 2) MeliOS, 3) estimado con IA.
    Devuelve (kg, dims_cm | None, origen) o (None, None, '')."""
    asin = (asin or '').strip()
    if asin:
        k = keepa_paquete(asin)
        if k:
            return k['weight'], k['dims'], 'Keepa'
        kg = peso_por_asin(asin, company)
        if kg is not None:
            return kg, None, 'MeliOS'
    kg = estimar_peso_ia(title, asin)
    if kg is not None:
        return kg, None, 'estimado con IA'
    return None, None, ''

# ─── Estimación de peso con IA (Gemini) ─────────────────────────────────────
# Se usa solo cuando MeliOS no tiene el peso del producto: le pedimos al modelo
# el peso del paquete ya embalado para envío (producto + caja + relleno).
GEMINI_URL = 'https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent'
# Primero el modelo elegido; los siguientes son respaldo por si ese no existe
# para la clave (la API devuelve 404 y pasamos al que sigue).
GEMINI_DEFAULT_MODELS = 'gemini-2.5-flash,gemini-2.0-flash,gemini-1.5-flash'

def gemini_models():
    env = os.environ.get('GEMINI_MODELS', '').strip()
    elegido = (load_config().get('gemini_model', '') or '').strip()
    base = [m.strip() for m in (env or GEMINI_DEFAULT_MODELS).split(',') if m.strip()]
    if elegido:
        base = [elegido] + [m for m in base if m != elegido]
    return base

def get_gemini_api_key():
    return (os.environ.get('GEMINI_API_KEY', '')
            or load_config().get('gemini_api_key', '') or '').strip()

PROMPT_PESO = (
    "Sos un experto en logística y packaging. Estimá el peso de ESTE producto "
    "YA EMBALADO para envío: producto + caja de cartón + relleno de protección.\n\n"
    "Producto: {title}\n"
    "ASIN de Amazon: {asin}\n\n"
    "Reglas:\n"
    "- Respondé el peso en KILOGRAMOS.\n"
    "- Es el peso del bulto que despacha el courier, no el peso neto del producto.\n"
    "- Si el título menciona cantidad (pack de 2, 4 unidades), considerá el total.\n"
    "- Sé realista: unos auriculares embalados pesan ~0.3 kg, un monitor 27\" ~7 kg, "
    "una aspiradora robótica de piscina ~20 kg.\n"
    "- Si no reconocés el producto, estimá por su categoría.\n\n"
    'Respondé SOLO este JSON: {{"peso_kg": <numero>}}'
)

def estimar_peso_ia(title, asin, timeout=12):
    """Peso estimado en kg con Gemini, o None si no se pudo."""
    key = get_gemini_api_key()
    title = (title or '').strip()
    if not key or not title:
        return None
    body = _json.dumps({
        'contents': [{'parts': [{'text': PROMPT_PESO.format(title=title[:400], asin=asin or '—')}]}],
        'generationConfig': {'temperature': 0, 'responseMimeType': 'application/json',
                             'maxOutputTokens': 256,
                             # sin razonamiento: la respuesta es un número, y con
                             # thinking el modelo se come el presupuesto y tarda de más
                             'thinkingConfig': {'thinkingBudget': 0}},
    }).encode()
    body_simple = _json.dumps({
        'contents': [{'parts': [{'text': PROMPT_PESO.format(title=title[:400], asin=asin or '—')}]}],
        'generationConfig': {'temperature': 0, 'responseMimeType': 'application/json',
                             'maxOutputTokens': 256},
    }).encode()
    for model in gemini_models()[:2]:     # el elegido y un respaldo, nada más
        req = urllib.request.Request(
            GEMINI_URL.format(model=model), data=body, method='POST',
            headers={'Content-Type': 'application/json', 'x-goog-api-key': key})
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                data = _json.loads(resp.read().decode() or '{}')
        except urllib.error.HTTPError as e:
            if e.code == 400:
                # puede ser que el modelo no acepte thinkingConfig: reintentamos sin eso
                try:
                    req2 = urllib.request.Request(
                        GEMINI_URL.format(model=model), data=body_simple, method='POST',
                        headers={'Content-Type': 'application/json', 'x-goog-api-key': key})
                    with urllib.request.urlopen(req2, timeout=timeout) as resp:
                        data = _json.loads(resp.read().decode() or '{}')
                except Exception:
                    continue
            elif e.code == 404:           # modelo inexistente: probamos el siguiente
                continue
            else:
                app.logger.warning('gemini %s -> HTTP %s', model, e.code)
                return None
        except Exception as e:
            app.logger.warning('gemini %s falló: %s', model, e)
            return None

        try:
            txt = data['candidates'][0]['content']['parts'][0]['text']
        except Exception:
            app.logger.warning('gemini %s: respuesta sin texto (%s)', model, str(data)[:200])
            continue
        kg = None
        try:
            kg = float(_json.loads(txt).get('peso_kg'))
        except Exception:
            m = re.search(r'-?\d+(?:[.,]\d+)?', txt)   # solo sobre el texto del modelo
            if m:
                try:
                    kg = float(m.group(0).replace(',', '.'))
                except ValueError:
                    kg = None
        if kg is None:
            continue
        if 0.01 <= kg <= 150:
            return round(kg, 2)
    return None

def get_warehouse_api_key():
    """Clave del Almacén: del entorno (preferido) o del config. Nunca del código."""
    return (os.environ.get('WAREHOUSE_API_KEY', '')
            or load_config().get('warehouse_api_key', '') or '').strip()

def _warehouse_add_call(payload, api_key, timeout=10):
    body = _json.dumps(payload).encode()
    req = urllib.request.Request(
        WAREHOUSE_ADD_URL, data=body, method='POST',
        headers={'Content-Type': 'application/json',
                 'Authorization': f'Bearer {api_key}'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, _json.loads(resp.read().decode() or '{}')
    except urllib.error.HTTPError as e:
        try:
            return e.code, _json.loads(e.read().decode() or '{}')
        except Exception:
            return e.code, {}

def parse_weight(val):
    """Peso unitario en kg. Es opcional: vacío/None devuelve None (sin cargar)."""
    if val is None:
        return None
    s = str(val).strip().replace(',', '.')
    if s == '':
        return None
    try:
        w = float(s)
    except ValueError:
        raise ValueError('Peso inválido')
    if not math.isfinite(w):
        raise ValueError('Peso inválido')
    if w < 0:
        raise ValueError('El peso no puede ser negativo')
    if w > 100000:
        raise ValueError('Peso fuera de rango')
    return round(w, 3)

def parse_price(val):
    """Parse price string to float."""
    val = clean_csv_value(val)
    val = val.replace(',', '')
    try:
        return float(val)
    except (ValueError, TypeError):
        return 0.0

def decode_csv(file_content):
    """Decode CSV bytes trying utf-8-sig, utf-8 and latin-1."""
    if isinstance(file_content, str):
        return file_content
    for encoding in ['utf-8-sig', 'utf-8', 'latin-1']:
        try:
            return file_content.decode(encoding)
        except (UnicodeDecodeError, AttributeError):
            continue
    return file_content.decode('latin-1', errors='replace')

def normalize_order_date(value, lang):
    """Devuelve la fecha del pedido siempre como DD/MM/YYYY.

    Amazon exporta la fecha en el formato del idioma del reporte: el español
    viene DD/MM/YYYY y el inglés MM/DD/YYYY (mismo pedido, "10/09/2026" vs
    "09/10/2026"). Guardamos todo en DD/MM/YYYY, que es lo que ya hay en la
    base, lo que usa el alta manual y lo que espera el front para ordenar.
    """
    raw = clean_csv_value(value)
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{2,4})$', raw)
    if not m:
        return raw
    a, b, y = int(m.group(1)), int(m.group(2)), m.group(3)
    day, month = (b, a) if lang == 'en' else (a, b)
    if not (1 <= month <= 12 and 1 <= day <= 31):
        return raw
    return f'{day:02d}/{month:02d}/{y}'

def parse_csv(file_content, company='zero'):
    """Parse Amazon Business CSV — solo importa los ítems entregados.

    Soporta el reporte con los encabezados en español ("Estado de entrega" =
    "Entregado") y en inglés ("Delivery Status" = "Delivered").
    """
    text = decode_csv(file_content)

    reader = csv.DictReader(io.StringIO(text))
    fmap = csv_field_map(reader.fieldnames)
    lang = csv_lang(fmap)
    items = []
    accepted_pos = get_accepted_pos(company)

    for row in reader:
        # FILTER 1: only accepted POs (configurable)
        po_raw = cell(row, fmap, 'po')
        po_clean = clean_csv_value(po_raw)
        if po_clean not in accepted_pos:
            continue

        # FILTER 2: solo entregados (Entregado / Delivered)
        estado_entrega = clean_csv_value(cell(row, fmap, 'delivery')).lower()
        if estado_entrega not in DELIVERED_VALUES:
            continue

        title = cell(row, fmap, 'title').strip()
        if not title:
            continue

        asin = clean_csv_value(cell(row, fmap, 'asin'))
        order_id = cell(row, fmap, 'order_id').strip()
        tracking = clean_csv_value(cell(row, fmap, 'tracking'))
        qty_str = cell(row, fmap, 'qty', '1')
        price_str = cell(row, fmap, 'subtotal', '0')
        fecha = normalize_order_date(cell(row, fmap, 'order_date'), lang)
        estado = cell(row, fmap, 'order_status').strip()
        total_neto_str = cell(row, fmap, 'net_total', '0')

        qty = int(clean_csv_value(qty_str) or '1')
        if qty <= 0:
            continue
        price = parse_price(price_str)
        total_neto = parse_price(total_neto_str)

        # "Subtotal de artículo" is the TOTAL for all units — divide by qty to get unit price
        unit_price = round(price / qty, 2) if qty > 0 else price

        # El tracking forma parte de la clave: un mismo pedido puede llegar en varios
        # envíos con trackings distintos y cada uno debe quedar como ítem separado.
        # Solo se fusionan las filas que Amazon parte dentro del MISMO envío.
        key = (order_id, asin, title, tracking)
        existing_idx = next((i for i, x in enumerate(items)
                             if (x['order_id'], x['asin'], x['title'], x['tracking']) == key), None)
        if existing_idx is not None:
            # Same item appears multiple times (Amazon splits units into separate rows) — merge
            prev = items[existing_idx]
            merged_qty = prev['qty'] + qty
            merged_total = round(prev['price'] * prev['qty'] + unit_price * qty, 2)
            items[existing_idx]['qty'] = merged_qty
            items[existing_idx]['price'] = round(merged_total / merged_qty, 2)
            items[existing_idx]['total_neto'] = round(prev['total_neto'] + total_neto, 2)
        else:
            items.append({
                'order_id': order_id,
                'asin': asin,
                'title': title,
                'price': unit_price,
                'qty': qty,
                'po': po_clean,
                'order_date': fecha,
                'order_status': estado,
                'total_neto': total_neto,
                'tracking': tracking,
            })

    return items

def merge_invoice_rows(items, by_price=True):
    """Unifica en una sola fila los ítems con el MISMO título exacto y el MISMO
    precio unitario, sumando las cantidades. Si el precio unitario difiere, las
    filas quedan separadas (el total de la factura nunca cambia).

    Con by_price=False agrupa solo por título — se usa en el remito SIN precios,
    donde no hay columna de precio ni total que se pueda distorsionar.

    Solo afecta a los documentos generados (xlsx/pdf/remito); no toca la base
    ni el listado de ítems, así que los trackings siguen viéndose uno por uno.
    """
    merged = []
    index = {}
    for item in items:
        title = (item.get('title') or '').strip()
        key = (title, round(float(item.get('price') or 0), 4)) if by_price else (title,)
        pos = index.get(key)
        if pos is None:
            copy = dict(item)
            index[key] = len(merged)
            merged.append(copy)
        else:
            merged[pos]['qty'] = int(merged[pos]['qty']) + int(item['qty'])
    return merged

# ─── XLSX Generation ────────────────────────────────────────────────────────

def generate_xlsx(invoice_number, invoice_date, items, company='zero'):
    """Generate XLSX invoice using the per-company branding."""
    items = merge_invoice_rows(items)
    brand = invoice_brand(company)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Invoice'

    # Column widths from template
    ws.column_dimensions['A'].width = 9.0
    ws.column_dimensions['B'].width = 40.0
    ws.column_dimensions['C'].width = 18.0
    ws.column_dimensions['D'].width = 10.38
    ws.column_dimensions['E'].width = 43.5
    ws.column_dimensions['F'].width = 13.88
    ws.column_dimensions['G'].width = 11.5
    ws.column_dimensions['H'].width = 9.5

    # Styles
    thin_border = Side(style='thin', color='FF000000')
    bold_11 = Font(name='Calibri', bold=True, size=11)
    bold_10 = Font(name='Calibri', bold=True, size=10)
    bold_9 = Font(name='Calibri', bold=True, size=9)
    bold_8 = Font(name='Calibri', bold=True, size=8)
    bold_7 = Font(name='Calibri', bold=True, size=7)
    normal_10 = Font(name='Calibri', size=10)
    normal_9 = Font(name='Calibri', size=9)
    normal_8 = Font(name='Calibri', size=8)
    normal_7 = Font(name='Calibri', size=7)
    center_align = Alignment(horizontal='center', vertical='center')
    center_wrap = Alignment(horizontal='center', vertical='center', wrapText=True)
    left_align = Alignment(horizontal='left')
    right_align = Alignment(horizontal='right')

    # Row 1 - Logo (image, no text)
    ws.row_dimensions[1].height = 60.75
    _logo_path = logo_path(company)
    if os.path.exists(_logo_path):
        logo = XLImage(_logo_path)
        logo.width = 350
        logo.height = 124
        logo.anchor = 'A1'
        ws.add_image(logo, 'A1')

    # Row 2: Address line 1 + Invoice #
    ws['A2'] = brand['sender'][0]
    ws['A2'].font = bold_11
    ws['E2'] = 'Invoice #:'
    ws['E2'].font = bold_11
    ws['F2'] = invoice_number
    ws['F2'].font = Font(name='Calibri', bold=True, size=10)
    ws['F2'].alignment = right_align

    # Row 3: Address line 2 + Invoice Date
    ws.row_dimensions[3].height = 14.25
    ws['A3'] = brand['sender'][1]
    ws['A3'].font = bold_10
    ws['E3'] = 'Invoice Date:'
    ws['E3'].font = bold_10
    ws['F3'] = invoice_date
    ws['F3'].font = Font(name='Arial', bold=True, size=10)
    ws['F3'].alignment = Alignment(horizontal='center')
    ws['F3'].number_format = 'DD/MM/YYYY'

    # Row 4: Customer
    ws.row_dimensions[4].height = 14.25
    ws['E4'] = 'Customer:'
    ws['E4'].font = bold_11
    ws['F4'] = brand['customer']
    ws['F4'].font = bold_10

    # Row 5 - spacer
    ws.row_dimensions[5].height = 14.25

    # Row 6: Name (merged A6:C6)
    ws.row_dimensions[6].height = 14.25
    ws.merge_cells('A6:C6')
    ws['A6'] = brand['cust_name']
    ws['A6'].font = bold_10

    # Row 7: Address + Ship To
    ws.row_dimensions[7].height = 14.25
    ws['A7'] = 'Address:'
    ws['A7'].font = bold_10
    ws.merge_cells('B7:C7')
    ws['B7'] = brand['cust_address']
    ws['B7'].font = normal_10
    ws['E7'] = 'Ship To:'
    ws['E7'].font = bold_10
    ws['F7'] = brand['ship_to']
    ws['F7'].font = bold_10

    # Row 8: City, ZIP, Incoterms
    ws.row_dimensions[8].height = 14.25
    ws['A8'] = brand['cust_city']
    ws['A8'].font = bold_10
    ws['C8'] = brand['cust_zip']
    ws['C8'].font = normal_10
    ws['C8'].alignment = left_align
    ws['E8'] = brand['incoterms']
    ws['E8'].font = bold_9

    # Row 9: CUIT
    ws.row_dimensions[9].height = 14.25
    ws['A9'] = brand['cust_cuit']
    ws['A9'].font = bold_10

    # Row 10 - spacer
    ws.row_dimensions[10].height = 14.25

    # Row 11: Headers with blue fill
    ws.row_dimensions[11].height = 14.25
    header_fill = PatternFill(patternType='solid', fgColor='FF4472C4')
    header_font = Font(name='Calibri', size=9)
    headers = [
        ('A11', 'Qty'), ('B11', 'ITEM'), ('F11', 'Disc %'),
        ('G11', 'RATE $'), ('H11', 'Amount')
    ]
    for cell_ref, text in headers:
        cell = ws[cell_ref]
        cell.value = text
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
    ws.merge_cells('B11:E11')

    # Data rows (starting at row 12)
    item_title_font = Font(name='Calibri', bold=True, size=9)
    row_num = 12
    for item in items:
        ws.row_dimensions[row_num].height = 22.5

        # Qty
        cell_a = ws.cell(row=row_num, column=1, value=item['qty'])
        cell_a.font = normal_10
        cell_a.alignment = center_align

        # Title (merged B:E) — BOLD per template
        cell_b = ws.cell(row=row_num, column=2, value=item['title'])
        cell_b.font = item_title_font
        cell_b.alignment = center_wrap
        ws.merge_cells(start_row=row_num, start_column=2, end_row=row_num, end_column=5)

        # Rate
        cell_g = ws.cell(row=row_num, column=7, value=item['price'])
        cell_g.font = normal_10
        cell_g.alignment = center_align
        cell_g.number_format = '#,##0.00'

        # Amount formula
        cell_h = ws.cell(row=row_num, column=8)
        cell_h.value = f'=G{row_num}*A{row_num}'
        cell_h.font = normal_10
        cell_h.alignment = center_align
        cell_h.number_format = '#,##0.00'

        row_num += 1

    # Footer rows
    last_data_row = row_num - 1
    footer_start = last_data_row + 3  # 2 empty rows after last item

    # Terms of warranty (per company, one line per entry)
    for i, wline in enumerate(brand['warranty']):
        ws.cell(row=footer_start + i, column=1, value=wline).font = bold_7

    # Bank info in column D (per company, one line per entry)
    for i, bline in enumerate(brand['bank']):
        ws.cell(row=footer_start + 1 + i, column=4, value=bline).font = normal_8

    # All sales in US Dollars
    ws.merge_cells(start_row=footer_start + 4, start_column=1, end_row=footer_start + 4, end_column=2)
    ws.cell(row=footer_start + 4, column=1, value='All sales are in US Dollars').font = bold_9

    # Totals area (footerStart + 8)
    total_row = footer_start + 8
    ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=4)
    ws.cell(row=total_row, column=1, value='SIGNATURE: X___________________________________').font = normal_8

    ws.cell(row=total_row, column=5, value='Non Taxable Subtotal').font = normal_8
    ws.cell(row=total_row, column=8, value=f'=SUM(H12:H{last_data_row})').font = normal_10
    ws.cell(row=total_row, column=8).number_format = '#,##0.00'

    ws.cell(row=total_row + 1, column=5, value='Taxable Subtotal').font = normal_8

    ws.cell(row=total_row + 2, column=5, value='Tax').font = normal_8

    ws.cell(row=total_row + 3, column=1, value='Customer Original').font = normal_7
    ws.cell(row=total_row + 3, column=5, value='Total Order').font = normal_8
    ws.cell(row=total_row + 3, column=8, value=f'=H{total_row}').font = normal_10
    ws.cell(row=total_row + 3, column=8).number_format = '#,##0.00'

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output

# ─── PDF Generation ─────────────────────────────────────────────────────────

def generate_pdf(invoice_number, invoice_date, items, company='zero'):
    """Generate a PDF invoice using the per-company branding."""
    items = merge_invoice_rows(items)
    brand = invoice_brand(company)
    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output, pagesize=letter,
        topMargin=0.4*inch, bottomMargin=0.4*inch,
        leftMargin=0.5*inch, rightMargin=0.5*inch,
    )
    PAGE_W = letter[0] - 1.0*inch  # usable width

    styles = getSampleStyleSheet()
    # Reusable paragraph styles
    bold11 = ParagraphStyle('B11', fontName='Helvetica-Bold', fontSize=11, leading=13)
    bold10 = ParagraphStyle('B10', fontName='Helvetica-Bold', fontSize=10, leading=12)
    bold9  = ParagraphStyle('B9',  fontName='Helvetica-Bold', fontSize=9, leading=11)
    bold8  = ParagraphStyle('B8',  fontName='Helvetica-Bold', fontSize=8, leading=10)
    bold7  = ParagraphStyle('B7',  fontName='Helvetica-Bold', fontSize=7, leading=9)
    norm10 = ParagraphStyle('N10', fontName='Helvetica', fontSize=10, leading=12)
    norm9  = ParagraphStyle('N9',  fontName='Helvetica', fontSize=9, leading=11)
    norm8  = ParagraphStyle('N8',  fontName='Helvetica', fontSize=8, leading=10)
    norm7  = ParagraphStyle('N7',  fontName='Helvetica', fontSize=7, leading=9)
    item_style = ParagraphStyle('ItemP', fontName='Helvetica-Bold', fontSize=9, leading=11,
                                 alignment=1)  # center

    elements = []

    # ── Logo ──
    _logo_path = logo_path(company)
    if os.path.exists(_logo_path):
        elements.append(RLImage(_logo_path, width=2.2*inch, height=0.78*inch, hAlign='LEFT'))
        elements.append(Spacer(1, 6))

    # ── Header: address (left) + invoice info (right) in bordered table ──
    date_str = invoice_date.strftime('%d/%m/%Y') if isinstance(invoice_date, (date, datetime)) else str(invoice_date)
    header_data = [
        [Paragraph(brand['sender'][0], bold11),
         Paragraph('Invoice #:', bold11),
         Paragraph(str(invoice_number), bold10)],
        [Paragraph(brand['sender'][1], bold10),
         Paragraph('Invoice Date:', bold10),
         Paragraph(date_str, bold10)],
        ['',
         Paragraph('Customer:', bold11),
         Paragraph(brand['customer'], bold10)],
    ]
    left_w = PAGE_W * 0.45
    label_w = PAGE_W * 0.22
    val_w = PAGE_W * 0.33
    header_table = Table(header_data, colWidths=[left_w, label_w, val_w])
    header_table.setStyle(TableStyle([
        ('BOX', (0, 0), (-1, -1), 0.75, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (0, -1), 6),
        ('LEFTPADDING', (1, 0), (1, -1), 6),
    ]))
    elements.append(header_table)
    elements.append(Spacer(1, 8))

    # ── Customer info section ──
    cust_data = [
        [Paragraph(brand['cust_name'], bold10), '', '',
         '', ''],
        [Paragraph('Address:', bold10), Paragraph(brand['cust_address'], norm10), '',
         Paragraph('Ship To:', bold10), Paragraph(brand['ship_to'], bold10)],
        [Paragraph(brand['cust_city'], bold10), '',
         Paragraph(brand['cust_zip'], norm10),
         Paragraph(brand['incoterms'], bold9), ''],
        [Paragraph(brand['cust_cuit'], bold10), '', '', '', ''],
    ]
    cw = [PAGE_W*0.28, PAGE_W*0.17, PAGE_W*0.15, PAGE_W*0.22, PAGE_W*0.18]
    cust_table = Table(cust_data, colWidths=cw)
    cust_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('SPAN', (0, 0), (2, 0)),  # Name spans 3 cols
    ]))
    elements.append(cust_table)
    elements.append(Spacer(1, 10))

    # ── Items table: Qty | ITEM | Disc % | RATE $ | Amount ──
    blue_header = colors.Color(0.267, 0.447, 0.769)  # #4472C4
    table_data = [[
        Paragraph('Qty', ParagraphStyle('H', fontName='Helvetica', fontSize=9, textColor=colors.white, alignment=1)),
        Paragraph('ITEM', ParagraphStyle('H2', fontName='Helvetica', fontSize=9, textColor=colors.white, alignment=1)),
        Paragraph('Disc %', ParagraphStyle('H3', fontName='Helvetica', fontSize=9, textColor=colors.white, alignment=1)),
        Paragraph('RATE $', ParagraphStyle('H4', fontName='Helvetica', fontSize=9, textColor=colors.white, alignment=1)),
        Paragraph('Amount', ParagraphStyle('H5', fontName='Helvetica', fontSize=9, textColor=colors.white, alignment=1)),
    ]]

    subtotal = 0
    for item in items:
        amount = item['qty'] * item['price']
        subtotal += amount
        title_text = item['title'][:120] + ('...' if len(item['title']) > 120 else '')
        table_data.append([
            str(item['qty']),
            Paragraph(title_text, item_style),
            '',  # Disc %
            f"${item['price']:,.2f}",
            f"${amount:,.2f}",
        ])

    # Add empty rows to fill space (like reference)
    min_rows = max(0, 12 - len(items))
    for _ in range(min_rows):
        table_data.append(['', '', '', '', ''])

    icw = [0.5*inch, PAGE_W - 0.5*inch - 0.75*inch - 0.9*inch - 0.9*inch,
           0.75*inch, 0.9*inch, 0.9*inch]
    items_table = Table(table_data, colWidths=icw, repeatRows=1)
    items_table.setStyle(TableStyle([
        # Header row
        ('BACKGROUND', (0, 0), (-1, 0), blue_header),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        # Data rows
        ('FONTNAME', (0, 1), (0, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('ALIGN', (0, 1), (0, -1), 'CENTER'),
        ('ALIGN', (2, 1), (2, -1), 'CENTER'),
        ('ALIGN', (3, 1), (4, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        # Grid
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        # Padding
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]))
    elements.append(items_table)
    elements.append(Spacer(1, 10))

    # ── Footer section: 2 columns (left: warranty/signature, right: bank/totals) ──
    _warranty = brand['warranty']
    _bank = brand['bank']
    def _col0(r):
        if r < len(_warranty):
            return Paragraph(_warranty[r], bold7)
        if r == 3:
            return Paragraph('All sales are in US Dollars', bold9)
        return ''
    def _col2(r):
        return Paragraph(_bank[r], norm8) if r < len(_bank) else ''
    footer_data = [
        [_col0(0), '', _col2(0), ''],
        [_col0(1), '', _col2(1), ''],
        [_col0(2), '', _col2(2), ''],
        [_col0(3), '', _col2(3), ''],
        [_col0(4), '', _col2(4), ''],
        [Paragraph('SIGNATURE: X___________________________________', norm8), '',
         Paragraph('Non Taxable Subtotal', norm8),
         Paragraph(f"${subtotal:,.2f}", norm10)],
        ['', '',
         Paragraph('Taxable Subtotal', norm8), ''],
        ['', '',
         Paragraph('Tax', norm8), ''],
        [Paragraph('Customer Original', norm7), '',
         Paragraph('Total Order', norm8),
         Paragraph(f"${subtotal:,.2f}", norm10)],
    ]
    fw = [PAGE_W*0.38, PAGE_W*0.07, PAGE_W*0.30, PAGE_W*0.25]
    footer_table = Table(footer_data, colWidths=fw)
    footer_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
        ('ALIGN', (3, 0), (3, -1), 'RIGHT'),
        # Line above Total Order
        ('LINEABOVE', (2, -1), (3, -1), 0.75, colors.black),
        ('LINEBELOW', (2, -1), (3, -1), 1.5, colors.black),
        # Span signature across cols 0-1
        ('SPAN', (0, 5), (1, 5)),
        ('SPAN', (0, 8), (1, 8)),
        ('SPAN', (0, 3), (1, 3)),
    ]))
    elements.append(footer_table)

    doc.build(elements)
    output.seek(0)
    return output

# ─── Remito PDF Generation ──────────────────────────────────────────────────

def _peso_linea(item):
    """Peso de la línea del remito: total de la fila y, si hay varias unidades, el c/u."""
    w = item.get('weight')
    if w in (None, ''):
        return '—'
    try:
        w = float(w); q = int(item.get('qty') or 1)
    except (TypeError, ValueError):
        return '—'
    tot = f'{w * q:,.2f} kg'.replace('.00 kg', ' kg')
    return tot if q <= 1 else f'{tot}<br/><font size="7" color="#555555">{w:g} c/u</font>'

def _peso_total_remito(items):
    total, faltan = 0.0, 0
    for it in items:
        try:
            total += float(it['weight']) * int(it.get('qty') or 1)
        except (TypeError, ValueError, KeyError):
            faltan += 1
    return total, faltan

def _pie_peso(items, estilo):
    total, faltan = _peso_total_remito(items)
    txt = f'<b>Peso total:</b> {total:,.2f} kg'
    if faltan:
        txt += f'  <font size="8" color="#777777">({faltan} ítem(s) sin peso cargado)</font>'
    return Paragraph(txt, estilo)

def generate_remito_pdf(invoice_number, invoice_date, items):
    """Generate a simple remito PDF — austere, no logo, Helvetica."""
    # El remito va siempre con el precio sin descuento
    items = [dict(it, price=it.get('price_orig', it['price'])) for it in items]
    items = merge_invoice_rows(items)
    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output, pagesize=letter,
        topMargin=0.6*inch, bottomMargin=0.5*inch,
        leftMargin=0.7*inch, rightMargin=0.7*inch,
    )
    PAGE_W = letter[0] - 1.4*inch

    # Styles
    title_style = ParagraphStyle('RemitoTitle', fontName='Helvetica-Bold', fontSize=16, leading=20, alignment=1)
    bold10 = ParagraphStyle('RB10', fontName='Helvetica-Bold', fontSize=10, leading=13)
    norm10 = ParagraphStyle('RN10', fontName='Helvetica', fontSize=10, leading=13)
    norm9  = ParagraphStyle('RN9',  fontName='Helvetica', fontSize=9, leading=11)
    bold9  = ParagraphStyle('RB9',  fontName='Helvetica-Bold', fontSize=9, leading=11, alignment=1)
    norm8  = ParagraphStyle('RN8',  fontName='Helvetica', fontSize=8, leading=10)

    elements = []

    # Title
    elements.append(Paragraph('REMITO', title_style))
    elements.append(Spacer(1, 16))

    # Date and number
    date_str = invoice_date.strftime('%d/%m/%Y') if isinstance(invoice_date, (date, datetime)) else str(invoice_date)
    info_data = [
        [Paragraph(f'<b>Fecha:</b> {date_str}', norm10),
         Paragraph(f'<b>Remito #:</b> {invoice_number}', norm10)],
    ]
    info_table = Table(info_data, colWidths=[PAGE_W * 0.5, PAGE_W * 0.5])
    info_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]))
    elements.append(info_table)
    elements.append(Spacer(1, 12))

    # Items table
    header_style = ParagraphStyle('RH', fontName='Helvetica-Bold', fontSize=9, leading=11, alignment=1)
    item_style = ParagraphStyle('RI', fontName='Helvetica', fontSize=9, leading=11, alignment=1)
    item_left = ParagraphStyle('RIL', fontName='Helvetica', fontSize=9, leading=11)

    asin_style = ParagraphStyle('RA', fontName='Courier', fontSize=8, leading=10, alignment=1)
    table_data = [
        [Paragraph('Qty', header_style),
         Paragraph('ASIN', header_style),
         Paragraph('Descripción', header_style),
         Paragraph('Peso', header_style),
         Paragraph('Precio', header_style),
         Paragraph('Total', header_style)],
    ]

    subtotal = 0
    for item in items:
        amount = item['qty'] * item['price']
        subtotal += amount
        title_text = item['title'][:100] + ('...' if len(item['title']) > 100 else '')
        table_data.append([
            Paragraph(str(item['qty']), item_style),
            Paragraph(item.get('asin') or '—', asin_style),
            Paragraph(title_text, item_left),
            Paragraph(_peso_linea(item), item_style),
            Paragraph(f"${item['price']:,.2f}", item_style),
            Paragraph(f"${amount:,.2f}", item_style),
        ])

    col_widths = [0.45*inch, 1.05*inch, PAGE_W - 0.45*inch - 1.05*inch - 0.85*inch - 0.85*inch - 0.85*inch,
                  0.85*inch, 0.85*inch, 0.85*inch]
    items_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    items_table.setStyle(TableStyle([
        # Header
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 9),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        # Grid — simple borders, no background
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]))
    elements.append(items_table)
    elements.append(Spacer(1, 12))

    # Subtotal / Total
    totals_data = [
        ['', Paragraph('<b>Subtotal:</b>', norm10), Paragraph(f"${subtotal:,.2f}", norm10)],
        ['', Paragraph('<b>Total:</b>', norm10), Paragraph(f"${subtotal:,.2f}", norm10)],
    ]
    totals_table = Table(totals_data, colWidths=[PAGE_W - 2.0*inch, 1.0*inch, 1.0*inch])
    totals_table.setStyle(TableStyle([
        ('ALIGN', (1, 0), (1, -1), 'RIGHT'),
        ('ALIGN', (2, 0), (2, -1), 'RIGHT'),
        ('LINEABOVE', (1, 1), (2, 1), 0.75, colors.black),
        ('LINEBELOW', (1, 1), (2, 1), 1.0, colors.black),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]))
    elements.append(totals_table)
    elements.append(Spacer(1, 6))
    elements.append(_pie_peso(items, norm10))
    elements.append(Spacer(1, 24))

    # Firma
    elements.append(Paragraph('___________________________', norm10))
    elements.append(Paragraph('Firma', norm8))

    doc.build(elements)
    output.seek(0)
    return output


def generate_remito_pdf_no_prices(invoice_number, invoice_date, items):
    """Generate a remito PDF WITHOUT prices — only Qty and Descripción."""
    # Sin columna de precio ni total: acá alcanza con que el título sea igual.
    items = merge_invoice_rows(items, by_price=False)
    output = io.BytesIO()
    doc = SimpleDocTemplate(
        output, pagesize=letter,
        topMargin=0.6*inch, bottomMargin=0.5*inch,
        leftMargin=0.7*inch, rightMargin=0.7*inch,
    )
    PAGE_W = letter[0] - 1.4*inch

    # Styles
    title_style = ParagraphStyle('RemitoTitle', fontName='Helvetica-Bold', fontSize=16, leading=20, alignment=1)
    norm10 = ParagraphStyle('RN10', fontName='Helvetica', fontSize=10, leading=13)
    norm8  = ParagraphStyle('RN8',  fontName='Helvetica', fontSize=8, leading=10)

    elements = []

    # Title
    elements.append(Paragraph('REMITO', title_style))
    elements.append(Spacer(1, 16))

    # Date and number
    date_str = invoice_date.strftime('%d/%m/%Y') if isinstance(invoice_date, (date, datetime)) else str(invoice_date)
    info_data = [
        [Paragraph(f'<b>Fecha:</b> {date_str}', norm10),
         Paragraph(f'<b>Remito #:</b> {invoice_number}', norm10)],
    ]
    info_table = Table(info_data, colWidths=[PAGE_W * 0.5, PAGE_W * 0.5])
    info_table.setStyle(TableStyle([
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 2),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
    ]))
    elements.append(info_table)
    elements.append(Spacer(1, 12))

    # Items table — only Qty and Descripción
    header_style = ParagraphStyle('RH', fontName='Helvetica-Bold', fontSize=9, leading=11, alignment=1)
    item_style = ParagraphStyle('RI', fontName='Helvetica', fontSize=9, leading=11, alignment=1)
    item_left = ParagraphStyle('RIL', fontName='Helvetica', fontSize=9, leading=11)

    asin_style = ParagraphStyle('RA', fontName='Courier', fontSize=8, leading=10, alignment=1)
    table_data = [
        [Paragraph('Qty', header_style),
         Paragraph('ASIN', header_style),
         Paragraph('Descripción', header_style),
         Paragraph('Peso', header_style)],
    ]

    for item in items:
        title_text = item['title'][:100] + ('...' if len(item['title']) > 100 else '')
        table_data.append([
            Paragraph(str(item['qty']), item_style),
            Paragraph(item.get('asin') or '—', asin_style),
            Paragraph(title_text, item_left),
            Paragraph(_peso_linea(item), item_style),
        ])

    col_widths = [0.45*inch, 1.05*inch, PAGE_W - 0.45*inch - 1.05*inch - 0.95*inch, 0.95*inch]
    items_table = Table(table_data, colWidths=col_widths, repeatRows=1)
    items_table.setStyle(TableStyle([
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 9),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('TOPPADDING', (0, 0), (-1, -1), 3),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
    ]))
    elements.append(items_table)
    elements.append(Spacer(1, 8))
    elements.append(_pie_peso(items, norm10))
    elements.append(Spacer(1, 24))

    # Firma
    elements.append(Paragraph('___________________________', norm10))
    elements.append(Paragraph('Firma', norm8))

    doc.build(elements)
    output.seek(0)
    return output

# ─── Routes ─────────────────────────────────────────────────────────────────

def is_mobile():
    ua = request.headers.get('User-Agent', '')
    return bool(re.search(r'Mobile|Android|iPhone|iPad|iPod|webOS|BlackBerry|Opera Mini|IEMobile', ua, re.I))

# ─── Acceso con contraseña ──────────────────────────────────────────────────
# Dos roles: 'admin' ve todo (las dos empresas y la configuración) y 'lime' solo
# trabaja con Limesquare. Las contraseñas nunca van en el código (el repo es
# público): se guarda un hash en config.json, que vive en el volumen del servidor.
from werkzeug.security import generate_password_hash, check_password_hash
import secrets as _secrets
import time as _time
from datetime import timedelta as _timedelta

# 'entregas' ve y opera todo, igual que admin; solo el admin puede cambiar contraseñas.
ROLES = ('admin', 'lime', 'entregas')
ROLE_COMPANY = {'lime': 'lime'}            # roles atados a una sola empresa
ROLE_NAMES = {'admin': 'Administrador', 'lime': 'Limesquare', 'entregas': 'Entregas'}

AUTH_PATH = os.path.join(DATA_DIR, 'auth.json')
_AUTH_LOCK = _threading.RLock()

def _auth_cfg():
    """Hashes de las contraseñas y clave de sesión. Archivo aparte de config.json para
    que ninguna escritura de configuración pueda borrarlos."""
    with _AUTH_LOCK:
        a = _read_json_file(AUTH_PATH)
        if not a:
            # migración: versiones anteriores lo guardaban dentro de config.json
            viejo = load_config()
            if viejo.get('auth') or viejo.get('session_secret'):
                a = dict(viejo.get('auth') or {})
                if viejo.get('session_secret'):
                    a['session_secret'] = viejo['session_secret']
                _write_json_file(AUTH_PATH, a)
        return a

def _save_auth(a):
    with _AUTH_LOCK:
        _write_json_file(AUTH_PATH, a)

def auth_configured():
    return bool(_auth_cfg().get('admin_hash'))

def _secret_key():
    """Clave para firmar la cookie de sesión. Se genera una vez y se guarda en el volumen."""
    env = os.environ.get('SECRET_KEY', '').strip()
    if env:
        return env
    with _AUTH_LOCK:
        a = _auth_cfg()
        k = a.get('session_secret')
        if not k:
            k = _secrets.token_hex(32)
            a['session_secret'] = k
            _save_auth(a)
    return k

app.secret_key = _secret_key()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE='Lax',
    # En producción siempre Secure (Railway es HTTPS). Solo se apaga a mano para pruebas locales.
    SESSION_COOKIE_SECURE=os.environ.get('INSECURE_COOKIES') != '1',
    PERMANENT_SESSION_LIFETIME=_timedelta(days=30),
)

def _huella(rol):
    """Parte del hash actual de la contraseña: si se cambia, las sesiones viejas dejan de valer."""
    return (_auth_cfg().get(f'{rol}_hash') or '')[-16:]

# Freno a la fuerza bruta: 8 intentos fallidos por IP -> 10 minutos de bloqueo,
# y además un tope global de 40 fallos cada 10 minutos (por si rotan IPs).
_LOGIN_FAILS = {}
_GLOBAL_FAILS = []
def _client_ip():
    # Railway pone la IP real en X-Real-IP; X-Forwarded-For lo puede inventar el cliente
    return (request.headers.get('X-Real-IP', '').strip() or request.remote_addr or '?')

def _login_bloqueado(ip):
    ahora = _time.time()
    while _GLOBAL_FAILS and _GLOBAL_FAILS[0] < ahora - 600:
        _GLOBAL_FAILS.pop(0)
    if len(_GLOBAL_FAILS) >= 40:
        return True
    n, hasta = _LOGIN_FAILS.get(ip, (0, 0))
    return hasta > ahora

def _login_fallo(ip):
    ahora = _time.time()
    _GLOBAL_FAILS.append(ahora)
    if len(_LOGIN_FAILS) > 2000:                       # limpieza
        for k in [k for k, (n, h) in _LOGIN_FAILS.items() if h < ahora][:1000]:
            _LOGIN_FAILS.pop(k, None)
    n, hasta = _LOGIN_FAILS.get(ip, (0, 0))
    n += 1
    _LOGIN_FAILS[ip] = (0, ahora + 600) if n >= 8 else (n, 0)

def rol_por_password(pw):
    a = _auth_cfg()
    for rol in ROLES:
        h = a.get(f'{rol}_hash')
        if h and check_password_hash(h, pw or ''):
            return rol
    return None

# Rutas que se pueden usar sin haber entrado
_PUBLIC_PATHS = ('/login', '/healthz', '/api/auth/login', '/api/auth/setup', '/api/auth/me')
_PUBLIC_PREFIXES = ('/static/',)

# Configuración que solo puede tocar el administrador
def _solo_admin(path, method):
    if path.startswith('/api/maintenance/'):
        return True
    if path.startswith('/api/config/') and method in ('POST', 'PUT', 'PATCH', 'DELETE'):
        return True
    return False

def _empresa_de(tabla, id_):
    conn = get_db()
    r = conn.execute(f"SELECT company FROM {tabla} WHERE id = ?", (id_,)).fetchone()
    conn.close()
    return (r['company'] if r else None)

@app.before_request
def _requiere_login():
    path = request.path
    if path in _PUBLIC_PATHS or path.startswith(_PUBLIC_PREFIXES) or path in ('/favicon.ico', '/sw.js'):
        return None
    if not auth_configured():
        return None                      # todavía sin contraseñas: no se bloquea nada
    rol = session.get('role')
    if rol not in ROLES or session.get('v') != _huella(rol):   # sin sesión, o cambió la contraseña
        session.clear()
        if path.startswith('/api/'):
            return jsonify({'error': 'Tenés que iniciar sesión', 'login': True}), 401
        return redirect('/login')

    empresa = ROLE_COMPANY.get(rol)
    if not empresa:
        return None                      # admin: sin restricciones

    if _solo_admin(path, request.method):
        return jsonify({'error': 'Solo el administrador puede cambiar la configuración'}), 403

    # Un usuario de una sola empresa no puede tocar ítems ni invoices de la otra
    m = re.match(r'^/api/items/(\d+)(/|$)', path)
    if m and _empresa_de('items', int(m.group(1))) not in (None, empresa):
        return jsonify({'error': 'Ese ítem no es de tu empresa'}), 403
    m = re.match(r'^/api/(?:invoices|remitos)/(\d+)(/|$)', path)
    if m and _empresa_de('invoices', int(m.group(1))) not in (None, empresa):
        return jsonify({'error': 'Ese invoice no es de tu empresa'}), 403
    # Cualquier otra ruta con un id numérico que no conozcamos: cerrada por defecto
    if re.match(r'^/api/(?!items/|invoices/|remitos/)[^/]+/\d+(/|$)', path):
        return jsonify({'error': 'No permitido'}), 403
    if request.method == 'POST' and (path in ('/api/generate', '/api/generate-remito')
                                     or re.match(r'^/api/invoices/\d+/add-items$', path)):
        ids = (request.get_json(silent=True) or {}).get('items') or []
        try:
            ids = [int(x) for x in ids]
        except (TypeError, ValueError):
            ids = []
        if ids:
            conn = get_db()
            ph = ','.join('?' * len(ids))
            ajenos = conn.execute(f"SELECT COUNT(*) c FROM items WHERE id IN ({ph}) AND company != ?",
                                  ids + [empresa]).fetchone()['c']
            conn.close()
            if ajenos:
                return jsonify({'error': 'Hay ítems que no son de tu empresa'}), 403
    return None

@app.route('/login')
def login_page():
    if not auth_configured() or session.get('role') in ROLES:
        return redirect('/')
    return render_template('login.html')

@app.route('/api/auth/login', methods=['POST'])
def auth_login():
    ip = _client_ip()
    if _login_bloqueado(ip):
        return jsonify({'error': 'Demasiados intentos. Probá de nuevo en unos minutos.'}), 429
    pw = str((request.get_json(silent=True) or {}).get('password', ''))
    rol = rol_por_password(pw)
    if not rol:
        _login_fallo(ip)
        return jsonify({'error': 'Contraseña incorrecta'}), 401
    _LOGIN_FAILS.pop(ip, None)
    session.clear()
    session.permanent = True
    session['role'] = rol
    session['v'] = _huella(rol)
    return jsonify({'ok': True, 'role': rol, 'company': ROLE_COMPANY.get(rol)})

@app.route('/api/auth/logout', methods=['POST'])
def auth_logout():
    session.clear()
    return jsonify({'ok': True})

@app.route('/api/auth/me')
def auth_me():
    rol = session.get('role')
    return jsonify({'configured': auth_configured(), 'role': rol if rol in ROLES else None,
                    'company': ROLE_COMPANY.get(rol)})

@app.route('/api/auth/setup', methods=['POST'])
def auth_setup():
    """Carga las contraseñas. Sin contraseñas todavía: abierto (primer arranque).
    Después, solo el administrador logueado puede cambiarlas."""
    if auth_configured() and session.get('role') != 'admin':
        return jsonify({'error': 'Solo el administrador puede cambiar las contraseñas'}), 403
    data = request.get_json(silent=True) or {}
    with _AUTH_LOCK:
        a = _auth_cfg()
        cambios = []
        for rol in ROLES:
            pw = str(data.get(rol, '') or '')
            if pw:
                if len(pw) < 8:
                    return jsonify({'error': f'La contraseña de {ROLE_NAMES[rol]} es muy corta'}), 400
                a[f'{rol}_hash'] = generate_password_hash(pw)
                cambios.append(rol)
        if not a.get('admin_hash'):
            return jsonify({'error': 'Falta la contraseña del administrador'}), 400
        _save_auth(a)
    if session.get('role') == 'admin':           # el admin que las cambió sigue adentro
        session['v'] = _huella('admin')
    return jsonify({'ok': True, 'actualizados': cambios})

@app.route('/healthz')
def healthz():
    return jsonify({'ok': True})

@app.route('/')
def index():
    if is_mobile():
        return render_template('mobile.html', item_types=get_item_types(),
                               role=session.get('role'), role_company=ROLE_COMPANY.get(session.get('role')))
    return render_template('index.html', item_types=get_item_types(),
                           role=session.get('role'), role_company=ROLE_COMPANY.get(session.get('role')))

@app.route('/api/upload', methods=['POST'])
def upload_csv():
    """Upload and parse Amazon Business CSV."""
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    if not file.filename.endswith('.csv'):
        return jsonify({'error': 'File must be CSV'}), 400

    company = get_company()
    content = file.read()
    text = decode_csv(content)

    # ── El reporte de Amazon viene en español o en inglés según el idioma de la
    #    cuenta. Resolvemos los encabezados antes de nada y avisamos si el
    #    archivo no se parece a un reporte de Amazon Business.
    header = csv.DictReader(io.StringIO(text)).fieldnames
    fmap = csv_field_map(header)
    missing = [k for k in ('po', 'delivery', 'title', 'order_id', 'qty', 'subtotal', 'tracking')
               if k not in fmap]
    if missing:
        faltan = ' / '.join('"%s"' % CSV_ALIASES[k][0] for k in missing)
        return jsonify({
            'error': f'El archivo no parece un reporte de Amazon Business: faltan las '
                     f'columnas {faltan} (ni su equivalente en inglés).'
        }), 400

    # ── Validación de cuenta: el CSV tiene que ser de la cuenta de Amazon Business
    #    configurada para la empresa activa. Evita cargar archivos de Zero en Lime.
    allowed = get_account_emails(company)
    if allowed:
        found = csv_account_emails(text)
        col = ' / '.join(f'"{n}"' for n in CSV_ALIASES['account_email'])
        if found is None:
            return jsonify({
                'error': f'El archivo no tiene la columna {col}, '
                         f'no se puede validar a qué cuenta pertenece.'
            }), 400
        if not found:
            return jsonify({
                'error': f'El archivo no tiene ningún correo en {col}.'
            }), 400
        invalid = sorted(found - set(allowed))
        if invalid:
            otra = next((COMPANY_UI_NAMES[c] for c in VALID_COMPANIES
                         if c != company and set(invalid) & set(get_account_emails(c))), None)
            msg = (f'Este archivo es de la cuenta {", ".join(invalid)} y '
                   f'{COMPANY_UI_NAMES[company]} solo acepta {", ".join(allowed)}.')
            if otra:
                msg += f' Cambiá la empresa a {otra} y subilo de nuevo.'
            return jsonify({'error': msg, 'wrong_account': True,
                            'found': invalid, 'allowed': allowed}), 400

    items = parse_csv(text, company)

    if not items:
        en = csv_lang(fmap) == 'en'
        return jsonify({
            'error': f'No se encontró ningún ítem con "{fmap["delivery"]}" = '
                     f'{"Delivered" if en else "Entregado"} y un PO aceptado '
                     f'({", ".join(get_accepted_pos(company))}).'
        }), 400

    # Save to DB, skip duplicates
    po_type_map = get_po_types(company)   # PO -> tipo de ítem (ver get_item_types)
    conn = get_db()
    saved = 0
    skipped = 0
    for item in items:
        # Check if this order_id + asin combo already exists (within the same company)
        existing = conn.execute(
            "SELECT id FROM items WHERE order_id = ? AND asin = ? AND title = ? AND company = ? "
            "AND IFNULL(tracking, '') = ?",
            (item['order_id'], item['asin'], item['title'], company, item['tracking'] or '')
        ).fetchone()
        if existing:
            skipped += 1
            continue

        conn.execute("""
            INSERT INTO items (order_id, asin, title, price, qty, po, order_date, order_status, total_neto, tracking, status, company, item_type)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending', ?, ?)
        """, (item['order_id'], item['asin'], item['title'], item['price'],
              item['qty'], item['po'], item['order_date'], item['order_status'],
              item['total_neto'], item['tracking'], company,
              type_for_po(item['po'], _cache=po_type_map)))
        saved += 1

    conn.commit()
    conn.close()

    # Dejamos registrada la última subida de esta empresa para mostrarla en pantalla
    full = load_config()
    full['companies'][company]['last_upload'] = {
        'at': datetime.now().isoformat(timespec='seconds'),
        'filename': (file.filename or '')[:120],
        'saved': saved,
        'skipped': skipped,
        'parsed': len(items),
    }
    save_config(full)

    return jsonify({
        'message': f'Se importaron {saved} ítems, se saltaron {skipped} duplicados',
        'saved': saved,
        'skipped': skipped,
        'total_parsed': len(items)
    })

@app.route('/api/upload/last')
def last_upload():
    """Datos de la última subida de CSV de la empresa activa."""
    company = get_company()
    info = company_cfg(company).get('last_upload')
    return jsonify(info or {})

@app.route('/api/items')
def get_items():
    """Get all items with their status (for the active company)."""
    company = get_company()
    conn = get_db()
    rows = conn.execute("""
        SELECT i.*, inv.invoice_number
        FROM items i
        LEFT JOIN invoices inv ON i.invoice_id = inv.id
        WHERE i.company = ?
        ORDER BY i.created_at DESC, COALESCE(i.split_from, i.id) ASC, i.id ASC
    """, (company,)).fetchall()

    # Count items per order_id for badge
    order_counts = {}
    for row in rows:
        oid = row['order_id']
        order_counts[oid] = order_counts.get(oid, 0) + 1

    items = []
    for row in rows:
        items.append({
            'id': row['id'],
            'order_id': row['order_id'],
            'asin': row['asin'],
            'title': row['title'],
            'price': row['price'],
            'qty': row['qty'],
            'po': row['po'],
            'order_date': row['order_date'],
            'order_status': row['order_status'],
            'total_neto': row['total_neto'],
            'tracking': row['tracking'],
            'status': row['status'],
            'invoice_id': row['invoice_id'],
            'invoice_number': row['invoice_number'],
            'multi_item': order_counts.get(row['order_id'], 0) > 1,
            'item_type': (row['item_type'] if 'item_type' in row.keys() else 'comercial') or 'comercial',
            'weight': (row['weight'] if 'weight' in row.keys() else None),
            'dims': ([row['pkg_length'], row['pkg_width'], row['pkg_height']]
                     if 'pkg_length' in row.keys() and row['pkg_length'] else None),
            'warehouse_at': (row['warehouse_at'] if 'warehouse_at' in row.keys() else None),
        })

    conn.close()
    return jsonify(items)

def qty_from_request(raw, disponible):
    """Cantidad a facturar de un ítem, acotada a lo que realmente hay.

    Nunca se puede facturar más de lo disponible ni menos de 1: si el valor que
    llega es basura, negativo o mayor al stock, se usa el stock entero.
    """
    try:
        disponible = int(disponible)
    except (TypeError, ValueError):
        disponible = 1
    disponible = max(disponible, 1)
    if raw is None or raw == '':
        return disponible
    try:
        q = int(float(str(raw).strip().replace(',', '.')))
    except (TypeError, ValueError):
        return disponible
    if q <= 0:
        return disponible
    return min(q, disponible)

def split_partial_item(conn, row, qty_usada):
    """Si del ítem se factura/envía menos de lo que hay, lo parte en dos.

    El original queda con la cantidad que efectivamente sale (y se marca como
    facturado afuera de esta función) y el sobrante se guarda como un ítem nuevo,
    idéntico, en estado Pendiente. Devuelve el id del ítem nuevo o None.
    """
    try:
        qty_total = int(row['qty'])
        qty_usada = int(qty_usada)
    except (TypeError, ValueError):
        return None
    if qty_usada <= 0 or qty_usada >= qty_total:
        return None
    resto = qty_total - qty_usada
    precio = row['price'] or 0
    cols = row.keys()
    def val(name, default=None):
        return row[name] if name in cols else default

    # El original se queda con lo que sale en este envío
    conn.execute("UPDATE items SET qty = ?, total_neto = ? WHERE id = ?",
                 (qty_usada, round(precio * qty_usada, 2), row['id']))
    # Y el sobrante vuelve a la lista como un ítem aparte, igual pero pendiente
    cur = conn.execute("""
        INSERT INTO items (order_id, asin, title, price, qty, po, order_date, order_status,
                           total_neto, tracking, status, company, item_type, weight, invoice_id,
                           created_at, split_from)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending', ?, ?, ?, NULL, ?, ?)
    """, (val('order_id', ''), val('asin', ''), val('title', ''), precio, resto,
          val('po'), val('order_date', ''), val('order_status', ''),
          round(precio * resto, 2), val('tracking', ''), val('company', 'zero'),
          val('item_type', 'comercial') or 'comercial', val('weight'),
          val('created_at') or datetime.utcnow().strftime('%Y-%m-%d %H:%M:%S'),
          val('split_from') or row['id']))
    return cur.lastrowid

@app.route('/api/generate', methods=['POST'])
def generate_invoice():
    """Generate invoice from selected items."""
    company = get_company()
    data = request.json
    item_ids = data.get('items', [])

    if not item_ids:
        return jsonify({'error': 'No items selected'}), 400

    conn = get_db()

    # Fetch items
    placeholders = ','.join('?' * len(item_ids))
    rows = conn.execute(
        f"SELECT * FROM items WHERE id IN ({placeholders}) AND status = 'pending'",
        item_ids
    ).fetchall()

    # Detect items that are no longer pending (already invoiced elsewhere / deleted).
    # Never generate silently with fewer items than the user selected.
    found_ids = {r['id'] for r in rows}
    stale_ids = [i for i in item_ids if i not in found_ids]
    if stale_ids:
        conn.close()
        return jsonify({
            'error': f'{len(stale_ids)} ítem(s) de la caja ya no están pendientes '
                     f'(fueron facturados o eliminados). Se quitaron de la caja: revisá y volvé a generar.',
            'stale_ids': stale_ids,
        }), 409

    items = []
    order_ids = set()
    qty_usada = {}          # id -> cantidad que efectivamente sale en este envío
    for row in rows:
        # Cantidad pedida, nunca mayor a lo que hay disponible
        qty = qty_from_request(data.get('quantities', {}).get(str(row['id'])), row['qty'])
        qty_usada[row['id']] = qty
        items.append({
            'title': row['title'],
            'price': row['price'],
            'qty': qty,
            'order_id': row['order_id'],
            'tracking': row['tracking'] if 'tracking' in row.keys() else '',
            'asin': (row['asin'] or '') if 'asin' in row.keys() else '',
            'weight': row['weight'] if 'weight' in row.keys() else None,
        })
        order_ids.add(row['order_id'])

    # Apply discount if provided (silently — just use the reduced price)
    discount = float(data.get('discount', 0) or 0)
    if discount > 0:
        for item in items:
            item.setdefault('price_orig', item['price'])
            item['price'] = round(item['price'] * (1 - discount / 100), 1)

    invoice_number = get_next_invoice_number(company)
    invoice_date = date.today()
    total = sum(i['price'] * i['qty'] for i in items)

    # Generate files FIRST — if anything here fails, the items stay pending (no DB change yet)
    xlsx_buf = generate_xlsx(invoice_number, invoice_date, items, company)
    pdf_buf = generate_pdf(invoice_number, invoice_date, items, company)
    remito_no_prices_buf = generate_remito_pdf_no_prices(invoice_number, invoice_date, items)

    # Generate TXT with trackings (grouped with item names)
    orders_grouped = defaultdict(list)
    for item in items:
        tracking = item.get('tracking', '') or item['order_id']
        orders_grouped[tracking].append(item['title'])
    lines = []
    for oid in sorted(orders_grouped.keys()):
        titles = orders_grouped[oid]
        if len(titles) > 1:
            truncated = [t[:60] for t in titles]
            lines.append(f"{oid} ({', '.join(truncated)})")
        else:
            lines.append(oid)
    txt_content = '\n'.join(lines)

    # Create ZIP
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f'Invoice_{invoice_number}.xlsx', xlsx_buf.read())
        zf.writestr(f'Invoice_{invoice_number}.pdf', pdf_buf.read())
        zf.writestr(f'Remito_{invoice_number}-sin-precios.pdf', remito_no_prices_buf.read())
        zf.writestr(f'Invoice_{invoice_number}_trackings.txt', txt_content)

    zip_buf.seek(0)
    zip_data = zip_buf.read()

    # Si de algún ítem sale menos de lo que había, el sobrante vuelve a Pendiente
    # como un ítem aparte (mismo producto, mismo tipo, misma info).
    sobrantes = 0
    for row in rows:
        if split_partial_item(conn, row, qty_usada.get(row['id'], row['qty'])):
            sobrantes += 1

    # Files built OK — now persist: create the invoice record and mark items as invoiced
    cursor = conn.execute(
        "INSERT INTO invoices (invoice_number, date, total, items_count, type, company, discount) VALUES (?, ?, ?, ?, ?, ?, ?)",
        (invoice_number, invoice_date.isoformat(), total, len(items), 'invoice', company, discount)
    )
    invoice_id = cursor.lastrowid
    conn.execute(
        f"UPDATE items SET status = 'invoiced', invoice_id = ? WHERE id IN ({placeholders})",
        [invoice_id] + item_ids
    )
    conn.commit()
    conn.close()
    bump_invoice_counter(company, invoice_number)

    # Try to send email if configured — individual files, no ZIP
    email_status = 'not_configured'
    email_address = ''
    email_error = ''
    to_email = company_cfg(company).get('email')
    if to_email and not email_enabled(company):
        email_status = 'disabled'
    elif to_email:
        email_address = to_email
        try:
            subject = f"Invoice {invoice_number} — {COMPANY_NAMES[company]}"

            # Build body with trackings
            body_lines = [f"Invoice #{invoice_number} — {invoice_date.strftime('%d/%m/%Y')}"]
            body_lines.append("")
            body_lines.append("Trackings:")
            body_lines.append("-" * 40)
            for line in lines:
                body_lines.append(line)
            body_lines.append("")
            body_lines.append(f"Total: ${total:,.2f}")
            body = '\n'.join(body_lines)

            # Regenerate buffers for email (the previous ones were consumed by ZIP)
            xlsx_buf_email = generate_xlsx(invoice_number, invoice_date, items, company)
            pdf_buf_email = generate_pdf(invoice_number, invoice_date, items, company)
            remito_np_email = generate_remito_pdf_no_prices(invoice_number, invoice_date, items)

            email_files = [
                (f'Invoice_{invoice_number}.xlsx', xlsx_buf_email.read(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
                (f'Invoice_{invoice_number}.pdf', pdf_buf_email.read(), 'application/pdf'),
                (f'Remito_{invoice_number}-sin-precios.pdf', remito_np_email.read(), 'application/pdf'),
                (f'Invoice_{invoice_number}_trackings.txt', txt_content.encode('utf-8'), 'text/plain'),
            ]
            send_email_with_attachments(email_files, to_email, subject, body, company=company)
            email_status = 'sent'
        except Exception as exc:
            email_status = 'error'
            email_error = str(exc)

    response = make_response(send_file(
        io.BytesIO(zip_data),
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'Invoice_{invoice_number}.zip'
    ))
    response.headers['X-Email-Status'] = _hdr(email_status)
    response.headers['X-Email-Address'] = _hdr(email_address)
    response.headers['X-Email-Error'] = _hdr(email_error)
    response.headers['X-Split-Items'] = str(sobrantes)
    response.headers['Access-Control-Expose-Headers'] = 'X-Email-Status, X-Email-Address, X-Email-Error, X-Split-Items'
    return response

@app.route('/api/generate-remito', methods=['POST'])
def generate_remito():
    """Generate remito from selected items."""
    company = get_company()
    data = request.json
    item_ids = data.get('items', [])

    if not item_ids:
        return jsonify({'error': 'No items selected'}), 400

    conn = get_db()

    placeholders = ','.join('?' * len(item_ids))
    rows = conn.execute(
        f"SELECT * FROM items WHERE id IN ({placeholders}) AND status = 'pending'",
        item_ids
    ).fetchall()

    found_ids = {r['id'] for r in rows}
    stale_ids = [i for i in item_ids if i not in found_ids]
    if stale_ids:
        conn.close()
        return jsonify({
            'error': f'{len(stale_ids)} ítem(s) de la caja ya no están pendientes '
                     f'(fueron facturados o eliminados). Se quitaron de la caja: revisá y volvé a generar.',
            'stale_ids': stale_ids,
        }), 409

    items = []
    order_ids = set()
    qty_usada = {}          # id -> cantidad que efectivamente sale en este envío
    for row in rows:
        qty = qty_from_request(data.get('quantities', {}).get(str(row['id'])), row['qty'])
        qty_usada[row['id']] = qty
        items.append({
            'title': row['title'],
            'price': row['price'],
            'qty': qty,
            'order_id': row['order_id'],
            'tracking': row['tracking'] if 'tracking' in row.keys() else '',
            'asin': (row['asin'] or '') if 'asin' in row.keys() else '',
            'weight': row['weight'] if 'weight' in row.keys() else None,
        })
        order_ids.add(row['order_id'])

    # Apply discount if provided (silently — just use the reduced price)
    discount = float(data.get('discount', 0) or 0)
    if discount > 0:
        for item in items:
            item.setdefault('price_orig', item['price'])
            item['price'] = round(item['price'] * (1 - discount / 100), 1)

    invoice_number = get_next_invoice_number(company)
    invoice_date = date.today()
    total = sum(i['price'] * i['qty'] for i in items)

    # Generate remito PDFs FIRST — if anything fails, items stay pending (no DB change yet)
    pdf_buf = generate_remito_pdf(invoice_number, invoice_date, items)
    pdf_no_prices_buf = generate_remito_pdf_no_prices(invoice_number, invoice_date, items)

    # Generate TXT with trackings (same format as invoice)
    orders_grouped = defaultdict(list)
    for item in items:
        tracking = item.get('tracking', '') or item['order_id']
        orders_grouped[tracking].append(item['title'])
    lines = []
    for oid in sorted(orders_grouped.keys()):
        titles = orders_grouped[oid]
        if len(titles) > 1:
            truncated = [t[:60] for t in titles]
            lines.append(f"{oid} ({', '.join(truncated)})")
        else:
            lines.append(oid)
    txt_content = '\n'.join(lines)

    # Create ZIP
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f'Remito_{invoice_number}.pdf', pdf_buf.read())
        zf.writestr(f'Remito_{invoice_number}-without-prices.pdf', pdf_no_prices_buf.read())
        zf.writestr(f'Remito_{invoice_number}_trackings.txt', txt_content)

    zip_buf.seek(0)
    zip_data = zip_buf.read()

    # Si de algún ítem sale menos de lo que había, el sobrante vuelve a Pendiente
    # como un ítem aparte (mismo producto, mismo tipo, misma info).
    sobrantes = 0
    for row in rows:
        if split_partial_item(conn, row, qty_usada.get(row['id'], row['qty'])):
            sobrantes += 1

    # Files built OK — now persist: create the record and mark items as invoiced
    cursor = conn.execute(
        "INSERT INTO invoices (invoice_number, date, total, items_count, type, company, discount) VALUES (?, ?, ?, ?, ?, ?, ?)",
        (invoice_number, invoice_date.isoformat(), total, len(items), 'remito', company, discount)
    )
    invoice_id = cursor.lastrowid
    conn.execute(
        f"UPDATE items SET status = 'invoiced', invoice_id = ? WHERE id IN ({placeholders})",
        [invoice_id] + item_ids
    )
    conn.commit()
    conn.close()
    bump_invoice_counter(company, invoice_number)

    # Try to send email if configured — individual files, no ZIP
    email_status = 'not_configured'
    email_address = ''
    email_error = ''
    to_email = company_cfg(company).get('email')
    if to_email and not email_enabled(company):
        email_status = 'disabled'
    elif to_email:
        email_address = to_email
        try:
            subject = f"Invoice {invoice_number} — {COMPANY_NAMES[company]}"

            # Build body with trackings
            body_lines = [f"Remito #{invoice_number} — {invoice_date.strftime('%d/%m/%Y')}"]
            body_lines.append("")
            body_lines.append("Trackings:")
            body_lines.append("-" * 40)
            for line in lines:
                body_lines.append(line)
            body_lines.append("")
            body_lines.append(f"Total: ${total:,.2f}")
            body = '\n'.join(body_lines)

            # Regenerate buffers for email
            pdf_buf_email = generate_remito_pdf(invoice_number, invoice_date, items)
            pdf_np_email = generate_remito_pdf_no_prices(invoice_number, invoice_date, items)

            email_files = [
                (f'Remito_{invoice_number}.pdf', pdf_buf_email.read(), 'application/pdf'),
                (f'Remito_{invoice_number}-without-prices.pdf', pdf_np_email.read(), 'application/pdf'),
                (f'Remito_{invoice_number}_trackings.txt', txt_content.encode('utf-8'), 'text/plain'),
            ]
            send_email_with_attachments(email_files, to_email, subject, body, company=company)
            email_status = 'sent'
        except Exception as exc:
            email_status = 'error'
            email_error = str(exc)

    response = make_response(send_file(
        io.BytesIO(zip_data),
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'Remito_{invoice_number}.zip'
    ))
    response.headers['X-Email-Status'] = _hdr(email_status)
    response.headers['X-Email-Address'] = _hdr(email_address)
    response.headers['X-Email-Error'] = _hdr(email_error)
    response.headers['X-Split-Items'] = str(sobrantes)
    response.headers['Access-Control-Expose-Headers'] = 'X-Email-Status, X-Email-Address, X-Email-Error, X-Split-Items'
    return response

@app.route('/api/remitos/<int:invoice_id>/download')
def download_remito(invoice_id):
    """Re-download a remito."""
    conn = get_db()
    inv = conn.execute("SELECT * FROM invoices WHERE id = ?", (invoice_id,)).fetchone()
    if not inv:
        conn.close()
        return jsonify({'error': 'Invoice not found'}), 404

    rows = conn.execute("SELECT * FROM items WHERE invoice_id = ?", (invoice_id,)).fetchall()
    conn.close()

    items = [{'title': r['title'], 'price': r['price'], 'qty': r['qty'], 'order_id': r['order_id'], 'tracking': r['tracking'] if 'tracking' in r.keys() else '', 'asin': (r['asin'] or '') if 'asin' in r.keys() else '', 'weight': r['weight'] if 'weight' in r.keys() else None} for r in rows]
    _apply_invoice_discount(inv, items)
    invoice_date = datetime.strptime(inv['date'], '%Y-%m-%d').date()

    pdf_buf = generate_remito_pdf(inv['invoice_number'], invoice_date, items)
    pdf_no_prices_buf = generate_remito_pdf_no_prices(inv['invoice_number'], invoice_date, items)

    # Generate TXT
    orders_grouped = defaultdict(list)
    for item in items:
        tracking = item.get('tracking', '') or item['order_id']
        orders_grouped[tracking].append(item['title'])
    lines = []
    for oid in sorted(orders_grouped.keys()):
        titles = orders_grouped[oid]
        if len(titles) > 1:
            truncated = [t[:60] for t in titles]
            lines.append(f"{oid} ({', '.join(truncated)})")
        else:
            lines.append(oid)
    txt_content = '\n'.join(lines)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f'Remito_{inv["invoice_number"]}.pdf', pdf_buf.read())
        zf.writestr(f'Remito_{inv["invoice_number"]}-without-prices.pdf', pdf_no_prices_buf.read())
        zf.writestr(f'Remito_{inv["invoice_number"]}_trackings.txt', txt_content)

    zip_buf.seek(0)
    return send_file(
        zip_buf,
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'Remito_{inv["invoice_number"]}.zip'
    )

@app.route('/api/invoices')
def get_invoices():
    """Get invoice history (for the active company)."""
    company = get_company()
    conn = get_db()
    invoices = conn.execute(
        "SELECT * FROM invoices WHERE company = ? ORDER BY invoice_number DESC",
        (company,)
    ).fetchall()

    result = []
    for inv in invoices:
        items = conn.execute(
            "SELECT * FROM items WHERE invoice_id = ?", (inv['id'],)
        ).fetchall()

        inv_type = 'invoice'
        try:
            inv_type = inv['type'] or 'invoice'
        except (IndexError, KeyError):
            pass

        items_out = [dict(i) for i in items]
        d = _effective_discount(inv, items_out)
        for it in items_out:
            it['price_final'] = discounted_price(it['price'], d)
        result.append({
            'id': inv['id'],
            'invoice_number': inv['invoice_number'],
            'date': inv['date'],
            'total': inv['total'],
            'items_count': inv['items_count'],
            'created_at': inv['created_at'],
            'type': inv_type,
            'discount': d,
            'items': items_out,
            'all_sent': all(i['status'] == 'sent' for i in items),
        })

    conn.close()
    return jsonify(result)

@app.route('/api/invoices/<int:invoice_id>/remito')
def download_remito_pdf(invoice_id):
    """Remito de un envío: precios SIN descuento y siempre con pesos.

    Antes de armarlo completa el peso de los ítems que no lo tengan
    (Keepa → MeliOS → IA), con un tope de tiempo para no colgar la descarga.
    """
    import time as _t
    conn = get_db()
    inv = conn.execute("SELECT * FROM invoices WHERE id = ?", (invoice_id,)).fetchone()
    if inv is None:
        conn.close()
        return jsonify({'error': 'Invoice no encontrado'}), 404
    rows = conn.execute("SELECT * FROM items WHERE invoice_id = ?", (invoice_id,)).fetchall()
    company = (inv['company'] if 'company' in inv.keys() else 'zero') or 'zero'

    # completar pesos faltantes (una consulta por producto, con tope de ~35 s)
    faltan = {}
    for r in rows:
        if r['weight'] is None:
            clave = (r['asin'] or '').strip() or ('titulo:' + (r['title'] or ''))
            faltan.setdefault(clave, []).append(r)
    completados, limite = 0, _t.time() + 35
    for clave, grupo in faltan.items():
        if _t.time() > limite:
            break
        r0 = grupo[0]
        kg, dims, _origen = datos_paquete(r0['asin'], company, r0['title'])
        if kg is None:
            continue
        for r in grupo:
            if dims:
                conn.execute("UPDATE items SET weight = ?, pkg_length = ?, pkg_width = ?, pkg_height = ? WHERE id = ?",
                             (kg, dims[0], dims[1], dims[2], r['id']))
            else:
                conn.execute("UPDATE items SET weight = ? WHERE id = ?", (kg, r['id']))
            completados += 1
    if completados:
        conn.commit()
        rows = conn.execute("SELECT * FROM items WHERE invoice_id = ?", (invoice_id,)).fetchall()
    conn.close()

    # precios tal cual están en el ítem: sin el descuento del invoice
    items = [{'title': r['title'], 'price': r['price'], 'qty': r['qty'], 'order_id': r['order_id'],
              'tracking': r['tracking'] or '', 'asin': r['asin'] or '', 'weight': r['weight']} for r in rows]
    try:
        invoice_date = datetime.strptime(inv['date'], '%Y-%m-%d').date()
    except Exception:
        invoice_date = date.today()
    pdf = generate_remito_pdf(inv['invoice_number'], invoice_date, items)
    resp = make_response(send_file(pdf, mimetype='application/pdf', as_attachment=True,
                                   download_name=f"Remito_{inv['invoice_number']}.pdf"))
    resp.headers['X-Weights-Filled'] = str(completados)
    resp.headers['Access-Control-Expose-Headers'] = 'X-Weights-Filled'
    return resp

@app.route('/api/invoices/<int:invoice_id>/download')
def download_invoice(invoice_id):
    """Re-download an invoice."""
    conn = get_db()
    inv = conn.execute("SELECT * FROM invoices WHERE id = ?", (invoice_id,)).fetchone()
    if not inv:
        conn.close()
        return jsonify({'error': 'Invoice not found'}), 404

    rows = conn.execute("SELECT * FROM items WHERE invoice_id = ?", (invoice_id,)).fetchall()
    conn.close()

    items = [{'title': r['title'], 'price': r['price'], 'qty': r['qty'], 'order_id': r['order_id'], 'tracking': r['tracking'] if 'tracking' in r.keys() else '', 'asin': (r['asin'] or '') if 'asin' in r.keys() else '', 'weight': r['weight'] if 'weight' in r.keys() else None} for r in rows]
    _apply_invoice_discount(inv, items)

    invoice_date = datetime.strptime(inv['date'], '%Y-%m-%d').date()
    try:
        company = inv['company'] or 'zero'
    except (IndexError, KeyError):
        company = 'zero'

    xlsx_buf = generate_xlsx(inv['invoice_number'], invoice_date, items, company)
    pdf_buf = generate_pdf(inv['invoice_number'], invoice_date, items, company)
    remito_no_prices_buf = generate_remito_pdf_no_prices(inv['invoice_number'], invoice_date, items)

    # Generate TXT with trackings (grouped with item names)
    orders_grouped = defaultdict(list)
    for item in items:
        tracking = item.get('tracking', '') or item['order_id']
        orders_grouped[tracking].append(item['title'])
    lines = []
    for oid in sorted(orders_grouped.keys()):
        titles = orders_grouped[oid]
        if len(titles) > 1:
            truncated = [t[:60] for t in titles]
            lines.append(f"{oid} ({', '.join(truncated)})")
        else:
            lines.append(oid)
    txt_content = '\n'.join(lines)

    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f'Invoice_{inv["invoice_number"]}.xlsx', xlsx_buf.read())
        zf.writestr(f'Invoice_{inv["invoice_number"]}.pdf', pdf_buf.read())
        zf.writestr(f'Remito_{inv["invoice_number"]}-sin-precios.pdf', remito_no_prices_buf.read())
        zf.writestr(f'Invoice_{inv["invoice_number"]}_trackings.txt', txt_content)

    zip_buf.seek(0)
    return send_file(
        zip_buf,
        mimetype='application/zip',
        as_attachment=True,
        download_name=f'Invoice_{inv["invoice_number"]}.zip'
    )

@app.route('/api/invoices/<int:invoice_id>/add-items', methods=['POST'])
def add_items_to_invoice(invoice_id):
    """Add pending items to an already-generated invoice and regenerate files."""
    data = request.json
    new_item_ids = data.get('items', [])

    if not new_item_ids:
        return jsonify({'error': 'No items selected'}), 400

    conn = get_db()
    inv = conn.execute("SELECT * FROM invoices WHERE id = ?", (invoice_id,)).fetchone()
    if not inv:
        conn.close()
        return jsonify({'error': 'Invoice no encontrado'}), 404
    try:
        company = inv['company'] or 'zero'
    except (IndexError, KeyError):
        company = 'zero'

    # Fetch new items (must be pending)
    placeholders = ','.join('?' * len(new_item_ids))
    new_rows = conn.execute(
        f"SELECT * FROM items WHERE id IN ({placeholders}) AND status = 'pending'",
        new_item_ids
    ).fetchall()

    if not new_rows:
        conn.close()
        return jsonify({'error': 'No se encontraron ítems pendientes con esos IDs'}), 400

    # Fetch existing items already in this invoice
    existing_rows = conn.execute(
        "SELECT * FROM items WHERE invoice_id = ?", (invoice_id,)
    ).fetchall()

    # Apply discount only to new items
    discount = float(data.get('discount', 0) or 0)

    def row_to_item(row, apply_discount=False, usar_quantities=False):
        price = row['price'] or 0
        if apply_discount and discount > 0:
            price = round(price * (1 - discount / 100), 1)
        # Las cantidades que manda el cliente solo valen para los ítems que se
        # están agregando ahora; los que ya estaban en la factura no se tocan.
        qty = (qty_from_request(data.get('quantities', {}).get(str(row['id'])), row['qty'])
               if usar_quantities else row['qty'])
        return {
            'title': row['title'] or '',
            'price': price,
            'price_orig': row['price'] or 0,
            'qty': qty,
            'order_id': row['order_id'] or '',
            'tracking': (row['tracking'] if 'tracking' in row.keys() else '') or '',
            'asin': (row['asin'] or '') if 'asin' in row.keys() else '',
            'weight': row['weight'] if 'weight' in row.keys() else None,
        }

    all_items = [row_to_item(r, apply_discount=False) for r in existing_rows] + \
                [row_to_item(r, apply_discount=True, usar_quantities=True) for r in new_rows]

    # Recalculate total
    total = sum(i['price'] * i['qty'] for i in all_items)
    invoice_number = inv['invoice_number']
    invoice_date = datetime.strptime(inv['date'], '%Y-%m-%d').date()
    inv_type = inv['type'] or 'invoice'

    # Si de algún ítem nuevo sale menos de lo que había, el sobrante vuelve a
    # Pendiente como un ítem aparte (mismo producto, mismo tipo).
    sobrantes = 0
    for r in new_rows:
        if split_partial_item(conn, r, qty_from_request(data.get('quantities', {}).get(str(r['id'])), r['qty'])):
            sobrantes += 1

    # Link new items to invoice — solo los que efectivamente estaban pendientes
    ids_a_marcar = [r['id'] for r in new_rows]
    marcar_ph = ','.join('?' * len(ids_a_marcar))
    conn.execute(
        f"UPDATE items SET status = 'invoiced', invoice_id = ? WHERE id IN ({marcar_ph})",
        [invoice_id] + ids_a_marcar
    )
    # Update invoice totals
    conn.execute(
        "UPDATE invoices SET total = ?, items_count = ? WHERE id = ?",
        (total, len(all_items), invoice_id)
    )
    conn.commit()
    conn.close()

    # Generate TXT trackings
    orders_grouped = defaultdict(list)
    for item in all_items:
        tracking = item.get('tracking', '') or item['order_id']
        orders_grouped[tracking].append(item['title'])
    lines = []
    for oid in sorted(orders_grouped.keys()):
        titles = orders_grouped[oid]
        if len(titles) > 1:
            truncated = [t[:60] for t in titles]
            lines.append(f"{oid} ({', '.join(truncated)})")
        else:
            lines.append(oid)
    txt_content = '\n'.join(lines)

    # Regenerate files
    if inv_type == 'remito':
        pdf_buf = generate_remito_pdf(invoice_number, invoice_date, all_items)
        pdf_no_prices_buf = generate_remito_pdf_no_prices(invoice_number, invoice_date, all_items)
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(f'Remito_{invoice_number}.pdf', pdf_buf.read())
            zf.writestr(f'Remito_{invoice_number}-without-prices.pdf', pdf_no_prices_buf.read())
            zf.writestr(f'Remito_{invoice_number}_trackings.txt', txt_content)
        download_name = f'Remito_{invoice_number}.zip'
    else:
        xlsx_buf = generate_xlsx(invoice_number, invoice_date, all_items, company)
        pdf_buf = generate_pdf(invoice_number, invoice_date, all_items, company)
        remito_no_prices_buf = generate_remito_pdf_no_prices(invoice_number, invoice_date, all_items)
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(f'Invoice_{invoice_number}.xlsx', xlsx_buf.read())
            zf.writestr(f'Invoice_{invoice_number}.pdf', pdf_buf.read())
            zf.writestr(f'Remito_{invoice_number}-sin-precios.pdf', remito_no_prices_buf.read())
            zf.writestr(f'Invoice_{invoice_number}_trackings.txt', txt_content)
        download_name = f'Invoice_{invoice_number}.zip'

    zip_buf.seek(0)
    zip_data = zip_buf.read()

    # Try to send email if configured
    email_status = 'not_configured'
    email_address = ''
    email_error = ''
    to_email = company_cfg(company).get('email')
    if to_email and not email_enabled(company):
        email_status = 'disabled'
    elif to_email:
        email_address = to_email
        try:
            subject = f"{'Remito' if inv_type == 'remito' else 'Invoice'} {invoice_number} (actualizado) — {COMPANY_NAMES[company]}"
            body_lines = [f"{'Remito' if inv_type == 'remito' else 'Invoice'} #{invoice_number} actualizado — {invoice_date.strftime('%d/%m/%Y')}"]
            body_lines.append("")
            body_lines.append("Trackings:")
            body_lines.append("-" * 40)
            for line in lines:
                body_lines.append(line)
            body_lines.append("")
            body_lines.append(f"Total: ${total:,.2f}")
            body = '\n'.join(body_lines)

            if inv_type == 'remito':
                pdf_buf_e = generate_remito_pdf(invoice_number, invoice_date, all_items)
                pdf_np_e = generate_remito_pdf_no_prices(invoice_number, invoice_date, all_items)
                email_files = [
                    (f'Remito_{invoice_number}.pdf', pdf_buf_e.read(), 'application/pdf'),
                    (f'Remito_{invoice_number}-without-prices.pdf', pdf_np_e.read(), 'application/pdf'),
                    (f'Remito_{invoice_number}_trackings.txt', txt_content.encode('utf-8'), 'text/plain'),
                ]
            else:
                xlsx_e = generate_xlsx(invoice_number, invoice_date, all_items, company)
                pdf_e = generate_pdf(invoice_number, invoice_date, all_items, company)
                remito_e = generate_remito_pdf_no_prices(invoice_number, invoice_date, all_items)
                email_files = [
                    (f'Invoice_{invoice_number}.xlsx', xlsx_e.read(), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'),
                    (f'Invoice_{invoice_number}.pdf', pdf_e.read(), 'application/pdf'),
                    (f'Remito_{invoice_number}-sin-precios.pdf', remito_e.read(), 'application/pdf'),
                    (f'Invoice_{invoice_number}_trackings.txt', txt_content.encode('utf-8'), 'text/plain'),
                ]
            send_email_with_attachments(email_files, to_email, subject, body, company=company)
            email_status = 'sent'
        except Exception as exc:
            email_status = 'error'
            email_error = str(exc)

    response = make_response(send_file(
        io.BytesIO(zip_data),
        mimetype='application/zip',
        as_attachment=True,
        download_name=download_name
    ))
    response.headers['X-Email-Status'] = _hdr(email_status)
    response.headers['X-Email-Address'] = _hdr(email_address)
    response.headers['X-Email-Error'] = _hdr(email_error)
    response.headers['X-Split-Items'] = str(sobrantes)
    response.headers['Access-Control-Expose-Headers'] = 'X-Email-Status, X-Email-Address, X-Email-Error, X-Split-Items'
    return response


@app.route('/api/invoices/<int:invoice_id>/mark-sent', methods=['POST'])
def mark_sent(invoice_id):
    """Mark all items in an invoice as sent."""
    conn = get_db()
    conn.execute("UPDATE items SET status = 'sent' WHERE invoice_id = ?", (invoice_id,))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Invoice marked as sent'})

def email_enabled(company=None):
    """Whether automatic email sending is turned on for this company."""
    return bool(company_cfg(company).get('email_enabled', False))

def _hdr(value, limit=300):
    """Sanitize a value so it can travel safely in an HTTP header.

    Provider errors (Resend/Mailgun/SendGrid) come back as multi-line JSON and
    would raise 'Header values must not contain newline characters'.
    """
    s = '' if value is None else str(value)
    s = s.replace('\r', ' ').replace('\n', ' ')
    s = ''.join(ch if 32 <= ord(ch) < 127 or ord(ch) > 159 else ' ' for ch in s)
    s = ' '.join(s.split())
    return s[:limit]

def _effective_discount(inv, items):
    """Descuento % que se aplicó al generar el invoice.

    Usa la columna `discount`. Para invoices anteriores a esa columna, lo
    deduce comparando el total guardado contra la suma sin descuento.
    """
    try:
        d = float(inv['discount'] or 0)
    except (IndexError, KeyError, TypeError, ValueError):
        d = 0.0
    if d <= 0:
        # Legacy invoices: infer the discount from the saved total
        try:
            stored_total = float(inv['total'] or 0)
        except (IndexError, KeyError, TypeError, ValueError):
            stored_total = 0.0
        raw_total = sum((it['price'] or 0) * (it['qty'] or 0) for it in items)
        if raw_total > 0 and 0 < stored_total < raw_total - 0.01:
            inferred = (1 - stored_total / raw_total) * 100
            if 0.5 <= inferred <= 95:  # sane range; ignore rounding noise
                d = round(inferred, 2)
    return d

def discounted_price(price, d):
    """Mismo redondeo que al generar el invoice."""
    return round((price or 0) * (1 - d / 100), 1) if d > 0 else (price or 0)

def _apply_invoice_discount(inv, items):
    """Apply the invoice's discount % to item prices (for re-downloads)."""
    d = _effective_discount(inv, items)
    if d > 0:
        for it in items:
            it.setdefault('price_orig', it['price'])
            it['price'] = discounted_price(it['price'], d)
    return items

def bump_invoice_counter(company, invoice_number):
    """Persist the highest invoice number used, so it never goes backwards.

    Sin esto, borrar/desarmar una factura liberaba su número (el próximo salía
    de MAX(invoice_number)) y se reutilizaba.
    """
    try:
        full = load_config()
        cc = full['companies'][company]
        if int(invoice_number) > int(cc.get('last_invoice_number', 0) or 0):
            cc['last_invoice_number'] = int(invoice_number)
            save_config(full)
    except Exception:
        app.logger.exception("No se pudo actualizar el contador de invoices")

def adjust_invoice_total(conn, invoice_id, amount_delta=0.0, count_delta=0):
    """Adjust an invoice's total/items_count by a delta (keeps any discount intact)."""
    if not invoice_id:
        return
    inv = conn.execute("SELECT total, items_count FROM invoices WHERE id = ?", (invoice_id,)).fetchone()
    if not inv:
        return
    new_total = round(max(0.0, (inv['total'] or 0) + amount_delta), 2)
    new_count = max(0, (inv['items_count'] or 0) + count_delta)
    conn.execute("UPDATE invoices SET total = ?, items_count = ? WHERE id = ?",
                 (new_total, new_count, invoice_id))

@app.route('/api/items/<int:item_id>/status', methods=['PUT'])
def update_item_status(item_id):
    """Change the status of an item (pending/invoiced/sent)."""
    data = request.json
    new_status = data.get('status')
    if new_status not in ('pending', 'invoiced', 'sent'):
        return jsonify({'error': 'Invalid status'}), 400
    conn = get_db()
    old = conn.execute("SELECT invoice_id, price, qty FROM items WHERE id = ?", (item_id,)).fetchone()
    old_invoice_id = old['invoice_id'] if old else None
    # If changing to pending, unlink from invoice and subtract the item from that invoice's total
    if new_status == 'pending':
        conn.execute("UPDATE items SET status = ?, invoice_id = NULL WHERE id = ?", (new_status, item_id))
        if old_invoice_id:
            adjust_invoice_total(conn, old_invoice_id, -(old['price'] * old['qty']), -1)
    else:
        conn.execute("UPDATE items SET status = ? WHERE id = ?", (new_status, item_id))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Status updated'})

@app.route('/api/items/<int:item_id>', methods=['PATCH'])
def update_item_fields(item_id):
    """Edit an item's title, tracking, price, qty and/or type."""
    data = request.json or {}
    conn = get_db()
    row = conn.execute("SELECT id, invoice_id, price, qty FROM items WHERE id = ?", (item_id,)).fetchone()
    if row is None:
        conn.close()
        return jsonify({'error': 'Item no encontrado'}), 404
    old_amount = (row['price'] or 0) * (row['qty'] or 0)
    new_price, new_qty = row['price'], row['qty']
    sets, params = [], []
    if 'title' in data:
        title = str(data.get('title', '')).strip()
        if not title:
            conn.close()
            return jsonify({'error': 'El título no puede estar vacío'}), 400
        sets.append('title = ?'); params.append(title)
    if 'tracking' in data:
        sets.append('tracking = ?'); params.append(str(data.get('tracking', '')).strip())
    if 'price' in data:
        try:
            price = round(float(data.get('price')), 2)
        except (TypeError, ValueError):
            conn.close(); return jsonify({'error': 'Precio inválido'}), 400
        if price < 0:
            conn.close(); return jsonify({'error': 'El precio no puede ser negativo'}), 400
        sets.append('price = ?'); params.append(price); new_price = price
    if 'qty' in data:
        try:
            qty = int(data.get('qty'))
        except (TypeError, ValueError):
            conn.close(); return jsonify({'error': 'Cantidad inválida'}), 400
        if qty <= 0:
            conn.close(); return jsonify({'error': 'La cantidad debe ser mayor a 0'}), 400
        sets.append('qty = ?'); params.append(qty); new_qty = qty
    if 'item_type' in data:
        it = str(data.get('item_type', '')).strip().lower()
        if it not in item_type_keys():
            conn.close(); return jsonify({'error': 'Tipo inválido'}), 400
        sets.append('item_type = ?'); params.append(it)
    if 'weight' in data:
        try:
            w = parse_weight(data.get('weight'))
        except ValueError as e:
            conn.close(); return jsonify({'error': str(e)}), 400
        sets.append('weight = ?'); params.append(w)
    if not sets:
        conn.close()
        return jsonify({'error': 'Nada para actualizar'}), 400
    params.append(item_id)
    conn.execute(f"UPDATE items SET {', '.join(sets)} WHERE id = ?", params)
    # If price/qty changed and the item belongs to an invoice, adjust that invoice's total by the delta
    if ('price' in data or 'qty' in data) and row['invoice_id']:
        adjust_invoice_total(conn, row['invoice_id'], (new_price * new_qty) - old_amount, 0)
    conn.commit()
    conn.close()
    return jsonify({'message': 'Ítem actualizado'})

@app.route('/api/items/<int:item_id>/type', methods=['PUT'])
def update_item_type(item_id):
    """Change an item's type (comercial/personal)."""
    data = request.json or {}
    new_type = str(data.get('item_type', '')).strip().lower()
    if new_type not in item_type_keys():
        return jsonify({'error': 'Tipo inválido'}), 400
    conn = get_db()
    if conn.execute("SELECT id FROM items WHERE id = ?", (item_id,)).fetchone() is None:
        conn.close()
        return jsonify({'error': 'Item no encontrado'}), 404
    conn.execute("UPDATE items SET item_type = ? WHERE id = ?", (new_type, item_id))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Tipo actualizado', 'item_type': new_type})

@app.route('/api/invoices/<int:invoice_id>', methods=['DELETE'])
def delete_invoice(invoice_id):
    """Delete an invoice and return its items to pending."""
    conn = get_db()
    inv = conn.execute("SELECT id FROM invoices WHERE id = ?", (invoice_id,)).fetchone()
    if inv is None:
        conn.close()
        return jsonify({'error': 'Invoice no encontrado'}), 404
    # Return items back to pending status
    conn.execute("UPDATE items SET status = 'pending', invoice_id = NULL WHERE invoice_id = ?", (invoice_id,))
    # Delete invoice record
    conn.execute("DELETE FROM invoices WHERE id = ?", (invoice_id,))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Invoice eliminado, items devueltos a pendientes'})

@app.route('/api/items/manual', methods=['POST'])
def add_manual_item():
    """Add a manually-entered item (title, qty, cost, tracking)."""
    data = request.get_json() or {}
    title = str(data.get('title', '')).strip()
    tracking = str(data.get('tracking', '')).strip()
    try:
        qty = int(data.get('qty'))
    except (TypeError, ValueError):
        return jsonify({'error': 'Cantidad inválida'}), 400
    try:
        price = round(float(data.get('price')), 2)
    except (TypeError, ValueError):
        return jsonify({'error': 'Costo inválido'}), 400
    if not title:
        return jsonify({'error': 'El título es obligatorio'}), 400
    if qty <= 0:
        return jsonify({'error': 'La cantidad debe ser mayor a 0'}), 400
    if price < 0:
        return jsonify({'error': 'El costo no puede ser negativo'}), 400
    company = get_company()
    item_type = str(data.get('item_type', 'comercial')).strip().lower()
    if item_type not in item_type_keys():
        item_type = 'comercial'
    try:
        weight = parse_weight(data.get('weight'))
    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    asin = str(data.get('asin', '') or '').strip()[:20]
    order_id = tracking or f"MANUAL-{int(datetime.now().timestamp())}"
    order_date = date.today().strftime('%d/%m/%Y')
    conn = get_db()
    cur = conn.execute("""
        INSERT INTO items (order_id, asin, title, price, qty, po, order_date, order_status, total_neto, tracking, status, company, item_type, weight)
        VALUES (?, ?, ?, ?, ?, NULL, ?, 'Manual', ?, ?, 'pending', ?, ?, ?)
    """, (order_id, asin, title, price, qty, order_date, round(price * qty, 2), tracking, company, item_type, weight))
    conn.commit()
    new_id = cur.lastrowid
    conn.close()
    return jsonify({'message': 'Ítem agregado', 'id': new_id})

@app.route('/api/tracking-lookup')
def tracking_lookup():
    """Busca un tracking en la API externa y devuelve los datos del producto.

    La clave de la API vive en el servidor (variable de entorno TRACKING_API_KEY
    o config), nunca en el navegador.
    """
    tracking = (request.args.get('tracking') or '').strip()
    if not tracking:
        return jsonify({'error': 'Falta el tracking'}), 400
    api_key = get_tracking_api_key()
    if not api_key:
        return jsonify({'error': 'Falta configurar la clave de la API de tracking '
                                 '(Configuración → Búsqueda por tracking).',
                        'not_configured': True}), 503

    # La API dice ser case-insensitive pero en la práctica no lo es: los trackings
    # están guardados en mayúsculas, así que probamos tal cual y después en mayúsculas.
    # Como mucho 2 llamadas, para no colgar el worker.
    candidates = list(dict.fromkeys([tracking, tracking.upper()]))
    data, status = {}, 0
    for cand in candidates:
        try:
            status, data = _tracking_lookup_call(cand, api_key)
        except Exception as e:
            app.logger.warning('tracking-lookup falló para %s: %s', cand, e)
            return jsonify({'error': 'No se pudo consultar la API de tracking'}), 502
        if not isinstance(data, dict):
            data = {}
        if status in (401, 403):
            return jsonify({'error': 'La API rechazó la clave (no autorizado)'}), 502
        if data.get('success') and data.get('results'):
            break

    if not data.get('success') or not data.get('results'):
        return jsonify({'found': False, 'tracking': tracking,
                        'message': data.get('error') or 'Sin resultados para ese tracking'})

    results = []
    for r in data.get('results') or []:
        if not isinstance(r, dict):
            continue
        precio = r.get('precio_costo')
        if precio in (None, ''):
            precio = r.get('precio_proveedor_actual')
        try:
            precio = round(float(precio), 2)
        except (TypeError, ValueError):
            precio = None
        try:
            qty = int(r.get('cantidad') or 1)
        except (TypeError, ValueError):
            qty = 1
        results.append({
            'tipo': r.get('tipo') or '',
            'asin': (r.get('asin') or '').strip(),
            'title': (r.get('titulo') or '').strip(),
            'price': precio,
            'qty': max(qty, 1),
            'weight': parse_peso_kg(r.get('peso')),
            'orden': str(r.get('orden') or ''),
            'estado': r.get('estado') or '',
            'neto_ml': r.get('neto_ml'),
            'precio_proveedor_actual': r.get('precio_proveedor_actual'),
        })
    return jsonify({'found': True, 'tracking': data.get('tracking') or tracking,
                    'count': len(results), 'results': results})

@app.route('/api/items/<int:item_id>/weight/auto', methods=['POST'])
def auto_weight_item(item_id):
    """Completa peso (y medidas si hay) de UN ítem: Keepa, MeliOS y si no, IA."""
    conn = get_db()
    row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
    if row is None:
        conn.close()
        return jsonify({'error': 'Ítem no encontrado'}), 404
    cols = row.keys()
    company = (row['company'] if 'company' in cols else 'zero') or 'zero'
    asin = (row['asin'] or '').strip()
    titulo = (row['title'] or '').strip()

    kg, dims, origen = datos_paquete(asin, company, titulo)
    if kg is None:
        conn.close()
        falta_ia = not get_gemini_api_key()
        return jsonify({'error': 'No se pudo averiguar el peso de este producto.'
                                 + (' Cargá la API key de Gemini en Configuración para estimarlo.'
                                    if falta_ia else ''),
                        'sin_dato': True}), 404

    if dims:
        conn.execute("UPDATE items SET weight = ?, pkg_length = ?, pkg_width = ?, pkg_height = ? WHERE id = ?",
                     (kg, dims[0], dims[1], dims[2], item_id))
    else:
        conn.execute("UPDATE items SET weight = ? WHERE id = ?", (kg, item_id))
    # si el dato vino de una fuente real, ya no hace falta tenerlo anotado como sin peso
    if asin and origen in ('Keepa', 'MeliOS'):
        conn.execute("DELETE FROM asin_sin_peso WHERE company = ? AND asin = ?", (company, asin))
    conn.commit()
    conn.close()
    medidas = f' · {dims[0]}×{dims[1]}×{dims[2]} cm' if dims else ''
    return jsonify({'message': f'Peso: {kg} kg{medidas} ({origen})', 'weight': kg,
                    'dims': dims, 'origen': origen})

@app.route('/api/items/weights/pending')
def weights_pending():
    """Cuántos ítems PENDIENTES de la empresa activa están sin peso y tienen ASIN."""
    company = get_company()
    conn = get_db()
    row = conn.execute(
        "SELECT COUNT(*) c, COUNT(DISTINCT asin) a FROM items "
        "WHERE company = ? AND status = 'pending' AND weight IS NULL AND IFNULL(asin,'') != '' "
        "  AND asin NOT IN (SELECT asin FROM asin_sin_peso WHERE company = ?)",
        (company, company)).fetchone()
    sin = conn.execute("SELECT COUNT(*) c FROM asin_sin_peso WHERE company = ?",
                       (company,)).fetchone()['c']
    conn.close()
    return jsonify({'items': row['c'], 'asins': row['a'], 'asins_sin_dato': sin})

@app.route('/api/items/weights/fill', methods=['POST'])
def fill_weights():
    """Completa el peso de los ítems PENDIENTES consultando el ASIN en la API de productos.

    Trabaja de a tandas (una consulta por ASIN distinto, no por ítem) para que
    el pedido no se eternice: el front lo llama varias veces hasta terminar.
    """
    data = request.get_json(silent=True) or {}
    try:
        limit = max(1, min(int(data.get('limit', 10)), 40))
    except (TypeError, ValueError):
        limit = 10
    company = get_company()

    conn = get_db()
    if data.get('reintentar'):      # volver a probar los que habían fallado
        conn.execute("DELETE FROM asin_sin_peso WHERE company = ?", (company,))
        conn.commit()

    # Un título por ASIN, para poder estimar con IA si MeliOS no lo tiene
    filas = conn.execute(
        "SELECT asin, MIN(title) title FROM items "
        "WHERE company = ? AND status = 'pending' AND weight IS NULL AND IFNULL(asin,'') != '' "
        "  AND asin NOT IN (SELECT asin FROM asin_sin_peso WHERE company = ?) "
        "GROUP BY asin ORDER BY asin LIMIT ?", (company, company, limit)).fetchall()
    asins = [r['asin'] for r in filas]
    titulos = {r['asin']: r['title'] for r in filas}

    completados, sin_dato, estimados, de_keepa = 0, 0, 0, 0
    for asin in asins:
        # Keepa primero, después MeliOS y por último estimado con IA
        kg, dims, origen = datos_paquete(asin, company, titulos.get(asin))
        if origen == 'estimado con IA':
            estimados += 1
        elif origen == 'Keepa':
            de_keepa += 1
        if kg is None:
            sin_dato += 1
            conn.execute("INSERT OR REPLACE INTO asin_sin_peso (company, asin) VALUES (?, ?)",
                         (company, asin))
            continue
        if dims:
            cur = conn.execute(
                "UPDATE items SET weight = ?, pkg_length = ?, pkg_width = ?, pkg_height = ? "
                "WHERE company = ? AND asin = ? AND status = 'pending' AND weight IS NULL",
                (kg, dims[0], dims[1], dims[2], company, asin))
        else:
            cur = conn.execute(
                "UPDATE items SET weight = ? WHERE company = ? AND asin = ? "
                "AND status = 'pending' AND weight IS NULL",
                (kg, company, asin))
        completados += cur.rowcount
    conn.commit()

    restantes = conn.execute(
        "SELECT COUNT(DISTINCT asin) c FROM items "
        "WHERE company = ? AND status = 'pending' AND weight IS NULL AND IFNULL(asin,'') != '' "
        "  AND asin NOT IN (SELECT asin FROM asin_sin_peso WHERE company = ?)",
        (company, company)).fetchone()['c']
    conn.close()
    return jsonify({'asins_consultados': len(asins), 'items_completados': completados,
                    'asins_sin_dato': sin_dato, 'asins_estimados': estimados,
                    'asins_keepa': de_keepa,
                    'ia_configurada': bool(get_gemini_api_key()), 'asins_restantes': restantes})

@app.route('/api/items/<int:item_id>/split', methods=['POST'])
def split_item(item_id):
    """Parte el ítem en dos, repartiendo las unidades por la mitad.

    Las dos partes quedan idénticas (mismo tracking, ASIN, precio, tipo, estado
    y factura): solo cambia la cantidad. Si la cantidad es impar, la parte
    original se queda con la unidad de más.
    """
    conn = get_db()
    row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
    if row is None:
        conn.close()
        return jsonify({'error': 'Ítem no encontrado'}), 404

    try:
        qty_total = int(row['qty'])
    except (TypeError, ValueError):
        qty_total = 0
    if qty_total < 2:
        conn.close()
        return jsonify({'error': 'El ítem tiene una sola unidad: no se puede dividir.'}), 400

    data = request.get_json(silent=True) or {}
    qty_nuevo = data.get('qty')
    if qty_nuevo is None:
        qty_nuevo = qty_total // 2                 # la mitad para la parte nueva
    else:
        try:
            qty_nuevo = int(qty_nuevo)
        except (TypeError, ValueError):
            conn.close()
            return jsonify({'error': 'Cantidad inválida'}), 400
    if not (1 <= qty_nuevo < qty_total):
        conn.close()
        return jsonify({'error': f'La cantidad a separar tiene que estar entre 1 y {qty_total - 1}.'}), 400
    qty_original = qty_total - qty_nuevo

    cols = row.keys()
    def val(name, default=None):
        return row[name] if name in cols else default
    precio = row['price'] or 0

    conn.execute("UPDATE items SET qty = ?, total_neto = ? WHERE id = ?",
                 (qty_original, round(precio * qty_original, 2), item_id))
    cur = conn.execute("""
        INSERT INTO items (order_id, asin, title, price, qty, po, order_date, order_status,
                           total_neto, tracking, status, company, item_type, weight, invoice_id,
                           created_at, split_from)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (val('order_id', ''), val('asin', ''), val('title', ''), precio, qty_nuevo,
          val('po'), val('order_date', ''), val('order_status', ''),
          round(precio * qty_nuevo, 2), val('tracking', ''), val('status', 'pending'),
          val('company', 'zero'), val('item_type', 'comercial') or 'comercial',
          val('weight'), val('invoice_id'),
          val('created_at') or datetime.utcnow().strftime('%Y-%m-%d %H:%M:%S'),
          val('split_from') or row['id']))
    nuevo_id = cur.lastrowid

    # El monto de la factura no cambia (misma cantidad total), pero ahora hay una fila más
    if val('invoice_id'):
        adjust_invoice_total(conn, val('invoice_id'), 0, 1)

    conn.commit()
    conn.close()
    return jsonify({'message': f'Dividido en {qty_original} + {qty_nuevo} unidades',
                    'qty_original': qty_original, 'qty_nuevo': qty_nuevo, 'nuevo_id': nuevo_id})

@app.route('/api/items/<int:item_id>/warehouse', methods=['POST'])
def send_item_to_warehouse(item_id):
    """Carga el ítem en el Almacén externo.

    Solo para ítems de tipo Almacén. Se marca localmente la fecha de envío para
    no mandarlo dos veces sin querer (la API suma cantidades si repetís el
    mismo tracking, así que un doble click duplicaría stock).
    """
    data = request.get_json(silent=True) or {}
    api_key = get_warehouse_api_key()
    if not api_key:
        return jsonify({'error': 'Falta configurar la clave de MeliOS '
                                 '(Configuración → MeliOS).', 'not_configured': True}), 503

    conn = get_db()
    row = conn.execute("SELECT * FROM items WHERE id = ?", (item_id,)).fetchone()
    if row is None:
        conn.close()
        return jsonify({'error': 'Ítem no encontrado'}), 404

    cols = row.keys()
    if (row['item_type'] if 'item_type' in cols else '') != 'almacen':
        conn.close()
        return jsonify({'error': 'Solo se pueden mandar a MeliOS los ítems de tipo Almacén'}), 400

    asin = (row['asin'] or '').strip()
    tracking = (row['tracking'] if 'tracking' in cols else '') or ''
    tracking = tracking.strip()
    if not tracking:
        conn.close()
        return jsonify({'error': 'El ítem no tiene tracking; MeliOS lo necesita. '
                                 'Completalo y volvé a intentar.'}), 400

    # Si falta el ASIN lo buscamos por tracking antes de dar error: si la otra API
    # lo conoce, lo completamos en el ítem y seguimos.
    asin_autocompletado = False
    if not asin:
        asin = _asin_por_tracking(tracking)
        if asin:
            conn.execute("UPDATE items SET asin = ? WHERE id = ?", (asin, item_id))
            asin_autocompletado = True
    if not asin:
        conn.close()
        return jsonify({'error': 'El ítem no tiene ASIN y tampoco se encontró buscándolo por '
                                 'tracking; MeliOS lo necesita. Completalo y volvé a intentar.'}), 400

    ya = (row['warehouse_at'] if 'warehouse_at' in cols else None)
    if ya and not data.get('force'):
        conn.close()
        return jsonify({'error': f'Este ítem ya se mandó a MeliOS ({ya}). '
                                 f'Si lo volvés a mandar se suma la cantidad otra vez.',
                        'already_sent': True, 'warehouse_at': ya}), 409

    # La empresa es la que está seleccionada en el switch (y el ítem tiene que ser de ella)
    company = get_company()
    item_company = (row['company'] if 'company' in cols else 'zero') or 'zero'
    if item_company != company:
        conn.close()
        return jsonify({'error': f'El ítem es de {COMPANY_UI_NAMES.get(item_company, item_company)} '
                                 f'y tenés seleccionada {COMPANY_UI_NAMES.get(company, company)}.'}), 400
    fecha = (row['order_date'] or '').strip()
    m = re.match(r'^(\d{2})/(\d{2})/(\d{4})$', fecha)      # guardamos DD/MM/YYYY
    fecha_iso = f'{m.group(3)}-{m.group(2)}-{m.group(1)}' if m else date.today().isoformat()

    payload = {
        'empresa': WAREHOUSE_COMPANY.get(company, 'Zero'),
        'asin': asin,
        'titulo': (row['title'] or '').strip(),
        'precio': round(float(row['price'] or 0), 2),
        'cantidad': max(int(row['qty'] or 1), 1),
        'tracking': tracking,
        'fecha': fecha_iso,
        'deposito': WAREHOUSE_DEPOSITO,
    }

    try:
        status, resp = _warehouse_add_call(payload, api_key)
    except Exception as e:
        conn.close()
        app.logger.warning('warehouse-add falló para item %s: %s', item_id, e)
        return jsonify({'error': 'No se pudo conectar con MeliOS'}), 502
    if not isinstance(resp, dict):
        resp = {}

    if status in (401, 403):
        conn.close()
        return jsonify({'error': 'MeliOS rechazó la clave (no autorizado)'}), 502

    # "Ya estaba cargado" no es un error: el ítem efectivamente está en el Almacén,
    # así que avisamos y lo pasamos a Enviado igual.
    motivo = str(resp.get('motivo') or '')
    ya_existia = bool(resp.get('existente')) or bool(
        re.search(r'ya_cargad|ya_exist|duplicad|ya_ingresad', motivo, re.I))

    if not ya_existia and (status >= 400 or resp.get('success') is False or resp.get('error')):
        conn.close()
        return jsonify({'error': resp.get('error') or f'MeliOS devolvió un error ({status})',
                        'detail': resp}), 502

    # OK del Almacén: lo dejamos marcado y el ítem pasa a Enviado
    ahora = datetime.now().isoformat(timespec='seconds')
    conn.execute("UPDATE items SET warehouse_at = ?, status = 'sent' WHERE id = ?", (ahora, item_id))
    conn.commit()
    conn.close()
    # Si era una devolución, el Almacén guarda el tracking de devolución de ML
    # en vez del de envío. Lo informamos para que se entienda qué quedó cargado.
    tracking_guardado = str(resp.get('tracking_guardado') or '').strip()
    por_devolucion = bool(resp.get('reemplazado_por_devolucion'))

    if ya_existia:
        msg = resp.get('error') or 'Esta unidad ya estaba cargada en MeliOS'
    else:
        msg = f'Enviado a MeliOS · depósito {WAREHOUSE_DEPOSITO} de {payload["empresa"]}'
        if asin_autocompletado:
            msg += f' (ASIN {asin} completado por tracking)'
        if por_devolucion and tracking_guardado:
            msg += f' · Es una devolución: quedó con el tracking de ML {tracking_guardado}'
        elif tracking_guardado and tracking_guardado != tracking:
            msg += f' · Quedó guardado con el tracking {tracking_guardado}'
    return jsonify({'message': msg, 'warehouse_at': ahora, 'status': 'sent',
                    'asin': asin, 'asin_autocompletado': asin_autocompletado,
                    'already_in_warehouse': ya_existia, 'existente': resp.get('existente'),
                    'tracking_guardado': tracking_guardado or tracking,
                    'reemplazado_por_devolucion': por_devolucion,
                    'sent': payload, 'response': resp})

@app.route('/api/config/keepa', methods=['GET'])
def get_keepa_config():
    return jsonify({'configured': bool(get_keepa_api_key()),
                    'from_env': bool(os.environ.get('KEEPA_API_KEY', '').strip())})

@app.route('/api/config/keepa', methods=['PUT'])
def set_keepa_config():
    data = request.get_json() or {}
    key = str(data.get('api_key', '')).strip()
    cfg = load_config()
    if key:
        cfg['keepa_api_key'] = key
    else:
        cfg.pop('keepa_api_key', None)
    save_config(cfg)
    return jsonify({'configured': bool(get_keepa_api_key())})

@app.route('/api/config/keepa/test', methods=['POST'])
def test_keepa():
    """Prueba la clave con un producto conocido y devuelve los tokens disponibles."""
    if not get_keepa_api_key():
        return jsonify({'error': 'Falta cargar la API key de Keepa'}), 400
    p, info = keepa_call('B09K4C9WGF')
    if not p:
        return jsonify({'error': f"Keepa no respondió bien: {info.get('error') or 'sin datos'}"}), 502
    g = _keepa_num(p.get('packageWeight'))
    return jsonify({'message': f"Funciona · tokens disponibles: {info.get('tokensLeft')} · "
                               f"prueba: {round(g/1000, 2) if g else '?'} kg",
                    'tokensLeft': info.get('tokensLeft')})

@app.route('/api/config/gemini', methods=['GET'])
def get_gemini_config():
    return jsonify({'configured': bool(get_gemini_api_key()),
                    'from_env': bool(os.environ.get('GEMINI_API_KEY', '').strip()),
                    'model': gemini_models()[0],
                    'models': gemini_models()})

@app.route('/api/config/gemini', methods=['PUT'])
def set_gemini_config():
    data = request.get_json() or {}
    cfg = load_config()
    if 'api_key' in data:
        key = str(data.get('api_key', '')).strip()
        if key:
            cfg['gemini_api_key'] = key
        else:
            cfg.pop('gemini_api_key', None)
    if 'model' in data:
        modelo = str(data.get('model', '')).strip()[:80]
        if modelo:
            cfg['gemini_model'] = modelo
        else:
            cfg.pop('gemini_model', None)
    save_config(cfg)
    return jsonify({'configured': bool(get_gemini_api_key()), 'model': gemini_models()[0]})

@app.route('/api/config/gemini/available-models')
def gemini_available_models():
    """Modelos que esa API key puede usar para generar texto."""
    key = get_gemini_api_key()
    if not key:
        return jsonify({'error': 'Falta cargar la API key de Gemini'}), 400
    req = urllib.request.Request(
        'https://generativelanguage.googleapis.com/v1beta/models?pageSize=200',
        headers={'x-goog-api-key': key})
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = _json.loads(resp.read().decode() or '{}')
    except Exception as e:
        return jsonify({'error': f'No se pudo consultar Google: {e}'}), 502
    modelos = []
    for m in (data.get('models') or []):
        if 'generateContent' not in (m.get('supportedGenerationMethods') or []):
            continue
        nombre = (m.get('name') or '').replace('models/', '')
        if nombre:
            modelos.append(nombre)
    modelos.sort()
    return jsonify({'models': modelos, 'actual': gemini_models()[0]})

@app.route('/api/config/gemini/test', methods=['POST'])
def test_gemini():
    """Prueba la clave estimando el peso de un producto conocido."""
    if not get_gemini_api_key():
        return jsonify({'error': 'Falta cargar la API key de Gemini'}), 400
    kg = estimar_peso_ia('Sony WH-1000XM5 Wireless Noise Canceling Headphones', 'B09XS7JWHH')
    if kg is None:
        return jsonify({'error': 'La clave no funcionó o el modelo no respondió'}), 502
    return jsonify({'message': f'Funciona ({gemini_models()[0]}) · estimó {kg} kg '
                               f'para unos auriculares Sony WH-1000XM5'})

@app.route('/api/config/warehouse', methods=['GET'])
def get_warehouse_config():
    return jsonify({'configured': bool(get_warehouse_api_key()),
                    'from_env': bool(os.environ.get('WAREHOUSE_API_KEY', '').strip()),
                    'deposito': WAREHOUSE_DEPOSITO,
                    'url': WAREHOUSE_ADD_URL})

@app.route('/api/config/warehouse', methods=['PUT'])
def set_warehouse_config():
    data = request.get_json() or {}
    cfg = load_config()
    if 'api_key' in data:
        key = str(data.get('api_key', '')).strip()
        if key:
            cfg['warehouse_api_key'] = key
        else:
            cfg.pop('warehouse_api_key', None)
    save_config(cfg)
    return jsonify({'configured': bool(get_warehouse_api_key()),
                    'deposito': WAREHOUSE_DEPOSITO})

@app.route('/api/config/tracking', methods=['GET'])
def get_tracking_config():
    key = get_tracking_api_key()
    return jsonify({'configured': bool(key),
                    'from_env': bool(os.environ.get('TRACKING_API_KEY', '').strip()),
                    'url': TRACKING_LOOKUP_URL})

@app.route('/api/config/tracking', methods=['PUT'])
def set_tracking_config():
    data = request.get_json() or {}
    key = str(data.get('api_key', '')).strip()
    cfg = load_config()
    if key:
        cfg['tracking_api_key'] = key
    else:
        cfg.pop('tracking_api_key', None)
    save_config(cfg)
    return jsonify({'configured': bool(get_tracking_api_key())})

@app.route('/api/items/<int:item_id>', methods=['DELETE'])
def delete_item(item_id):
    """Delete an item (any status)."""
    conn = get_db()
    if conn.execute("SELECT id FROM items WHERE id = ?", (item_id,)).fetchone() is None:
        conn.close()
        return jsonify({'error': 'Item no encontrado'}), 404
    conn.execute("DELETE FROM items WHERE id = ?", (item_id,))
    conn.commit()
    conn.close()
    return jsonify({'message': 'Item deleted'})

# ─── Config API ─────────────────────────────────────────────────────────────

@app.route('/api/config/po', methods=['GET'])
def get_po_config():
    company = get_company()
    return jsonify({'pos': get_accepted_pos(company), 'types': get_po_types(company)})

@app.route('/api/config/item-types', methods=['GET'])
def list_item_types():
    """Tipos de ítem configurados, con cuántos ítems usan cada uno."""
    conn = get_db()
    emp = ROLE_COMPANY.get(session.get('role'))
    if emp:
        filas = conn.execute("SELECT item_type, COUNT(*) c FROM items WHERE company = ? GROUP BY item_type", (emp,))
    else:
        filas = conn.execute("SELECT item_type, COUNT(*) c FROM items GROUP BY item_type")
    usos = {r['item_type']: r['c'] for r in filas.fetchall()}
    conn.close()
    tipos = get_item_types()
    for t in tipos:
        t['usos'] = usos.get(t['key'], 0)
    return jsonify({'types': tipos})

def _slug_tipo(label, existentes):
    import unicodedata
    base = unicodedata.normalize('NFKD', label)
    base = ''.join(ch for ch in base if not unicodedata.combining(ch)).lower()
    base = re.sub(r'[^a-z0-9]+', '_', base).strip('_')[:30] or 'tipo'
    key, n = base, 2
    while key in existentes:
        key, n = f'{base}_{n}', n + 1
    return key

@app.route('/api/config/item-types', methods=['POST'])
def add_item_type():
    data = request.get_json() or {}
    label = str(data.get('label', '')).strip()[:30]
    if not label:
        return jsonify({'error': 'Poné un nombre para el tipo'}), 400
    emoji = str(data.get('emoji', '')).strip()[:4] or '🏷️'
    tipos = get_item_types()
    if any(t['label'].strip().lower() == label.lower() for t in tipos):
        return jsonify({'error': f'Ya existe un tipo llamado "{label}"'}), 400
    key = _slug_tipo(label, {t['key'] for t in tipos})
    tipos.append({'key': key, 'label': label, 'emoji': emoji,
                  'mezclable': bool(data.get('mezclable')), 'sistema': False})
    cfg = load_config()
    cfg['item_types'] = [{k: v for k, v in t.items() if k in ('key', 'label', 'emoji', 'mezclable')} for t in tipos]
    save_config(cfg)
    return jsonify({'types': get_item_types(), 'key': key})

@app.route('/api/config/item-types/<key>', methods=['PUT'])
def update_item_type_cfg(key):
    data = request.get_json() or {}
    tipos = get_item_types()
    t = next((x for x in tipos if x['key'] == key), None)
    if t is None:
        return jsonify({'error': 'Ese tipo no existe'}), 404
    if 'mezclable' in data:
        t['mezclable'] = bool(data['mezclable'])
    if 'label' in data:
        label = str(data['label']).strip()[:30]
        if not label:
            return jsonify({'error': 'El nombre no puede quedar vacío'}), 400
        if any(x['key'] != key and x['label'].strip().lower() == label.lower() for x in tipos):
            return jsonify({'error': f'Ya existe un tipo llamado "{label}"'}), 400
        t['label'] = label
    if 'emoji' in data:
        t['emoji'] = str(data['emoji']).strip()[:4] or '🏷️'
    cfg = load_config()
    cfg['item_types'] = [{k: v for k, v in x.items() if k in ('key', 'label', 'emoji', 'mezclable')} for x in tipos]
    save_config(cfg)
    return jsonify({'types': get_item_types()})

@app.route('/api/config/item-types/<key>', methods=['DELETE'])
def delete_item_type(key):
    """Borra un tipo. Los ítems que lo usaban pasan a Comercial y los PO que
    apuntaban a él vuelven al tipo por defecto."""
    if key in SYSTEM_ITEM_TYPES:
        return jsonify({'error': 'Ese tipo es del sistema y no se puede borrar'}), 400
    tipos = get_item_types()
    if not any(t['key'] == key for t in tipos):
        return jsonify({'error': 'Ese tipo no existe'}), 404
    conn = get_db()
    movidos = conn.execute("UPDATE items SET item_type = 'comercial' WHERE item_type = ?", (key,)).rowcount
    conn.commit()
    conn.close()
    cfg = load_config()
    cfg['item_types'] = [{k: v for k, v in t.items() if k in ('key', 'label', 'emoji', 'mezclable')}
                         for t in tipos if t['key'] != key]
    for comp in cfg.get('companies', {}).values():          # PO -> tipo borrado
        pt = comp.get('po_types') or {}
        for po in [p for p, t in pt.items() if t == key]:
            pt.pop(po, None)
    save_config(cfg)
    return jsonify({'types': get_item_types(), 'items_movidos': movidos})

@app.route('/api/config/account-emails', methods=['GET'])
def get_account_emails_config():
    company = get_company()
    return jsonify({
        'company': company,
        'company_name': COMPANY_NAMES[company],
        'emails': get_account_emails(company),
        'column': CSV_ACCOUNT_EMAIL_COL,
    })

@app.route('/api/config/account-emails', methods=['PUT'])
def set_account_emails_config():
    data = request.get_json() or {}
    emails = data.get('emails', [])
    if isinstance(emails, str):
        emails = [e for e in emails.replace(';', ',').replace('\n', ',').split(',')]
    if not isinstance(emails, list):
        return jsonify({'error': 'Debe enviar una lista de correos'}), 400
    clean = list(dict.fromkeys(str(e).strip().lower() for e in emails if str(e).strip()))
    for e in clean:
        if '@' not in e or ' ' in e:
            return jsonify({'error': f'Correo inválido: {e}'}), 400
    company = get_company()
    full = load_config()
    full['companies'][company]['account_emails'] = clean
    save_config(full)
    return jsonify({'emails': clean})

@app.route('/api/config/invoice-counter', methods=['GET'])
def get_invoice_counter():
    company = get_company()
    conn = get_db()
    row = conn.execute("SELECT MAX(invoice_number) as max_num FROM invoices WHERE company = ?", (company,)).fetchone()
    conn.close()
    last = row['max_num'] if row and row['max_num'] else (2069 if company == 'zero' else 0)
    # Also check config override
    override = company_cfg(company).get('last_invoice_number')
    if override and override > last:
        last = override
    return jsonify({'last_number': last})

@app.route('/api/config/invoice-counter', methods=['PUT'])
def set_invoice_counter():
    data = request.get_json()
    num = data.get('last_number')
    if not num or not isinstance(num, int) or num < 1:
        return jsonify({'error': 'Número inválido'}), 400
    company = get_company()
    full = load_config()
    full['companies'][company]['last_invoice_number'] = num
    save_config(full)
    return jsonify({'last_number': num})

@app.route('/api/config/po', methods=['PUT'])
def set_po_config():
    data = request.get_json()
    pos = data.get('pos', [])
    if not pos or not isinstance(pos, list):
        return jsonify({'error': 'Debe enviar una lista de POs'}), 400
    # Clean and deduplicate
    pos = list(dict.fromkeys(str(p).strip() for p in pos if str(p).strip()))
    company = get_company()
    full = load_config()
    full['companies'][company]['accepted_pos'] = pos
    # PO -> tipo de ítem para las importaciones por CSV
    if 'types' in data and isinstance(data['types'], dict):
        types = {}
        for po, t in data['types'].items():
            po = str(po).strip()
            t = str(t).strip().lower()
            if po in pos and t in item_type_keys():
                types[po] = t
        full['companies'][company]['po_types'] = types
    save_config(full)
    return jsonify({'pos': pos, 'types': get_po_types(company)})

@app.route('/api/config/email', methods=['GET'])
def get_email_config():
    cc = company_cfg(get_company())
    return jsonify({'email': cc.get('email', None), 'enabled': bool(cc.get('email_enabled', False))})

@app.route('/api/config/email', methods=['PUT'])
def set_email_config():
    data = request.get_json() or {}
    company = get_company()
    full = load_config()
    if 'email' in data:
        email = data.get('email', None)
        if email is not None and email != '' and '@' not in str(email):
            return jsonify({'error': 'Email inválido'}), 400
        full['companies'][company]['email'] = email if email else None
    if 'enabled' in data:
        full['companies'][company]['email_enabled'] = bool(data.get('enabled'))
    save_config(full)
    cc = full['companies'][company]
    return jsonify({'email': cc.get('email'), 'enabled': bool(cc.get('email_enabled', False))})

@app.route('/api/config/smtp', methods=['GET'])
def get_smtp_config():
    smtp = company_cfg(get_company()).get('smtp', {})
    return jsonify({
        'server': smtp.get('server', 'smtp.gmail.com'),
        'port': smtp.get('port', 587),
        'user': smtp.get('user', ''),
        'password_set': bool(smtp.get('password', '')),
    })

@app.route('/api/config/smtp', methods=['PUT'])
def set_smtp_config():
    data = request.get_json()
    company = get_company()
    full = load_config()
    smtp = full['companies'][company].get('smtp', {})
    if 'server' in data:
        smtp['server'] = str(data['server']).strip()
    if 'port' in data:
        smtp['port'] = int(data['port'])
    if 'user' in data:
        smtp['user'] = str(data['user']).strip()
    if 'password' in data and data['password']:
        smtp['password'] = str(data['password'])
    full['companies'][company]['smtp'] = smtp
    save_config(full)
    return jsonify({'ok': True, 'server': smtp.get('server'), 'port': smtp.get('port'), 'user': smtp.get('user'), 'password_set': bool(smtp.get('password', ''))})

@app.route('/api/config/smtp/test', methods=['POST'])
def test_smtp_config():
    company = get_company()
    to_email = company_cfg(company).get('email') or (request.get_json(silent=True) or {}).get('to')
    if not to_email:
        return jsonify({'ok': False, 'error': 'No hay email destino configurado'}), 400
    try:
        send_email_with_attachments(
            [], to_email,
            subject='Test Email — Invoice Builder',
            body='Este es un email de prueba enviado desde Invoice Builder.\n\nSi lo recibiste, el envío de emails está funcionando correctamente.',
            company=company
        )
        return jsonify({'ok': True, 'sent_to': to_email})
    except Exception as exc:
        return jsonify({'ok': False, 'error': str(exc)}), 500

@app.route('/api/config/resend', methods=['GET'])
def get_resend_config():
    company = get_company()
    api_key, from_email = _get_resend(company)
    return jsonify({'api_key_set': bool(api_key), 'from_email': from_email})

@app.route('/api/config/resend', methods=['PUT'])
def set_resend_config():
    data = request.get_json() or {}
    company = get_company()
    full = load_config()
    cc = full['companies'][company]
    if 'api_key' in data and data['api_key']:
        cc['resend_api_key'] = str(data['api_key']).strip()
    if 'from_email' in data:
        cc['resend_from'] = str(data['from_email']).strip()
    save_config(full)
    api_key, from_email = _get_resend(company)
    return jsonify({'ok': True, 'api_key_set': bool(api_key), 'from_email': from_email})

@app.route('/api/config/mailgun', methods=['GET'])
def get_mailgun_config():
    company = get_company()
    api_key, domain, from_email, _ = _get_mailgun(company)
    cc = company_cfg(company)
    return jsonify({
        'api_key_set': bool(api_key),
        'domain': domain,
        'from_email': from_email,
        'region': cc.get('mailgun_region', 'us'),
    })

@app.route('/api/config/mailgun', methods=['PUT'])
def set_mailgun_config():
    data = request.get_json() or {}
    company = get_company()
    full = load_config()
    cc = full['companies'][company]
    if 'api_key' in data and data['api_key']:
        cc['mailgun_api_key'] = str(data['api_key']).strip()
    if 'domain' in data:
        cc['mailgun_domain'] = str(data['domain']).strip()
    if 'from_email' in data:
        cc['mailgun_from'] = str(data['from_email']).strip()
    if 'region' in data:
        cc['mailgun_region'] = 'eu' if str(data['region']).lower() == 'eu' else 'us'
    save_config(full)
    api_key, domain, from_email, _ = _get_mailgun(company)
    return jsonify({'ok': True, 'api_key_set': bool(api_key), 'domain': domain,
                    'from_email': from_email, 'region': cc.get('mailgun_region', 'us')})

def _find_cross_company_dupes(source, target):
    """Ítems de `target` que también existen en `source` (source manda).

    Se consideran el mismo ítem si comparten tracking (cuando ambos lo tienen)
    o, si no hay tracking, la combinación pedido + ASIN + título.
    """
    conn = get_db()
    src = conn.execute("SELECT order_id, asin, title, tracking FROM items WHERE company = ?", (source,)).fetchall()
    tgt = conn.execute(
        "SELECT id, order_id, asin, title, tracking, qty, price, status, invoice_id "
        "FROM items WHERE company = ?", (target,)
    ).fetchall()
    conn.close()

    # El tracking solo no alcanza: hay placeholders manuales repetidos (ej. "estanendepo")
    # que harían coincidir productos distintos. Se exige también el mismo título.
    src_track_title = {((r['tracking'] or '').strip(), (r['title'] or '').strip())
                       for r in src if (r['tracking'] or '').strip()}
    src_triple = {((r['order_id'] or '').strip(), (r['asin'] or '').strip(), (r['title'] or '').strip()) for r in src}

    dupes = []
    for r in tgt:
        trk = (r['tracking'] or '').strip()
        by_tracking = bool(trk) and (trk, (r['title'] or '').strip()) in src_track_title
        by_triple = ((r['order_id'] or '').strip(), (r['asin'] or '').strip(), (r['title'] or '').strip()) in src_triple
        if by_tracking or by_triple:
            dupes.append({
                'id': r['id'],
                'title': (r['title'] or '')[:60],
                'tracking': trk,
                'qty': r['qty'],
                'price': r['price'],
                'status': r['status'],
                'invoice_id': r['invoice_id'],
                'match': 'tracking' if by_tracking else 'pedido+asin+titulo',
            })
    return dupes

@app.route('/api/maintenance/cross-duplicates', methods=['GET'])
def cross_duplicates_report():
    """Reporte (solo lectura) de ítems de `target` que ya existen en `source`."""
    source = request.args.get('source', 'lime').strip().lower()
    target = request.args.get('target', 'zero').strip().lower()
    if source not in VALID_COMPANIES or target not in VALID_COMPANIES or source == target:
        return jsonify({'error': 'Empresas inválidas'}), 400
    dupes = _find_cross_company_dupes(source, target)
    pend = [d for d in dupes if d['status'] == 'pending']
    used = [d for d in dupes if d['status'] != 'pending']
    return jsonify({
        'source': source, 'target': target,
        'total': len(dupes),
        'pendientes': len(pend),
        'ya_facturados': len(used),
        'items': dupes,
    })

@app.route('/api/maintenance/cross-duplicates', methods=['POST'])
def cross_duplicates_cleanup():
    """Borra de `target` los ítems que ya existen en `source`.

    Por defecto solo elimina los PENDIENTES: borrar uno ya facturado alteraría
    una factura emitida. Con include_invoiced=true se borran también esos.
    """
    data = request.get_json(silent=True) or {}
    source = str(data.get('source', 'lime')).strip().lower()
    target = str(data.get('target', 'zero')).strip().lower()
    include_invoiced = bool(data.get('include_invoiced'))
    if source not in VALID_COMPANIES or target not in VALID_COMPANIES or source == target:
        return jsonify({'error': 'Empresas inválidas'}), 400

    dupes = _find_cross_company_dupes(source, target)
    to_delete = dupes if include_invoiced else [d for d in dupes if d['status'] == 'pending']
    skipped = [d for d in dupes if d not in to_delete]
    if to_delete:
        conn = get_db()
        ids = [d['id'] for d in to_delete]
        conn.execute(f"DELETE FROM items WHERE id IN ({','.join('?' * len(ids))})", ids)
        conn.commit()
        conn.close()
    return jsonify({
        'ok': True,
        'eliminados': len(to_delete),
        'omitidos_facturados': len(skipped),
        'detalle_omitidos': skipped[:50],
    })

@app.route('/sw.js')
def service_worker():
    return send_file(os.path.join(BASE_DIR, 'static', 'sw.js'), mimetype='application/javascript')

# ─── Main ───────────────────────────────────────────────────────────────────

init_db()

if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5050))
    debug = os.environ.get('FLASK_DEBUG', 'false').lower() == 'true'
    app.run(host='0.0.0.0', port=port, debug=debug)
