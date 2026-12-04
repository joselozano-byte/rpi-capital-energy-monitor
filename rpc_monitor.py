#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rpc_monitor.py — Vigilancia diaria del Registro Público Concursal (RPC)
Renewable Power International (RPI) · Strategic Intelligence

Qué hace en cada ejecución:
  1. Consulta el buscador público del RPC (https://www.publicidadconcursal.es) por NIF para
     cada sociedad vigilada (por defecto, Capital Energy Holding Company, S.A., A88514724).
  2. Descarga el detalle JSON de cada "afectado" y normaliza todas las publicaciones de las
     secciones I, II y III (edictos concursales, publicidad registral, planes de
     reestructuración / experto, acuerdos extrajudiciales, exoneración, administración concursal).
  3. Compara con el estado guardado (state/rpc_state.json) y detecta publicaciones nuevas.
  4. Si hay novedades: descarga los PDF adjuntos, genera una nota de actualización en formato RPI
     (Word si python-docx está instalado; Markdown en caso contrario), deja un fichero
     CAMBIOS_PENDIENTES.json para que Claude integre la novedad en el informe principal y lanza
     una notificación de macOS.
  5. Siempre: escribe logs/AAAA-MM-DD_rpc_check.json, añade una línea a RPC_Monitor_Log.csv y
     actualiza latest_status.json.
  6. Envía por SMTP (cuenta grupoloor.es, configuración leída del .env del pipeline RPI) un correo a la
     cuenta rpi-e.com con la última versión del informe principal y, si hay novedades, la nota del día
     y los PDF descargados. Cuerpo y asunto bilingües (español e inglés).
     EMAIL_MODE = "daily" (todos los días) u "on_change" (solo con novedades).
  7. Replica toda la carpeta (sin el .env) en SharePoint (RPIP) y en OneDrive. Desde la v1.3 (2026-11-04)
     lo hace directamente por Microsoft Graph con rpi_m365 (~/.rpi_m365), sin depender de las carpetas
     sincronizadas; si rpi_m365 no está instalado, usa el método anterior (MIRROR_DIRS).

Uso:
  python3 rpc_monitor.py            # ejecución normal
  python3 rpc_monitor.py --force    # fuerza la generación de la nota aunque no haya cambios
  python3 rpc_monitor.py --reset    # borra el estado y lo reconstruye (no genera nota)
  python3 rpc_monitor.py --email-test  # envía ahora el correo con el informe (prueba del SMTP)
  python3 rpc_monitor.py --no-email    # ejecuta sin enviar correo
  python3 rpc_monitor.py --mirror-only # solo replica la carpeta en SharePoint/OneDrive

Solo usa la librería estándar; python-docx es opcional (pip3 install python-docx).
"""

import argparse
import csv
import datetime as dt
import hashlib
import json
import os
import re
import shutil
import smtplib
import unicodedata
import ssl
import subprocess
import sys
import time
from email.message import EmailMessage
import urllib.error
import urllib.parse
import urllib.request

# ----------------------------------------------------------------------------- configuración
WATCHLIST = {
    # NIF : nombre descriptivo (solo para los informes)
    "A88514724": "Capital Energy Holding Company, S.A. (CEHC)",
    # "B85945475": "Green Capital Power, S.L.",   # añadir más sociedades si se desea
}

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATE_DIR = os.path.join(BASE_DIR, "state")
LOG_DIR = os.path.join(BASE_DIR, "logs")
DL_DIR = os.path.join(BASE_DIR, "descargas")
OUT_DIR = os.path.join(BASE_DIR, "notas")
STATE_FILE = os.path.join(STATE_DIR, "rpc_state.json")
STATUS_FILE = os.path.join(BASE_DIR, "latest_status.json")
PENDING_FILE = os.path.join(BASE_DIR, "CAMBIOS_PENDIENTES.json")
CSV_LOG = os.path.join(BASE_DIR, "RPC_Monitor_Log.csv")
LOGO_FILE = os.path.join(STATE_DIR, "rpi_logo.png")
LOGO_URL = "https://rpi-e.es/assets/logo-C5JjyggA.png"

REPORT_DIR = os.path.join(BASE_DIR, "informe")      # versiones del informe principal (_vN)

# --- réplica en SharePoint / OneDrive (v1.2, 2026-10-19) ---------------------------------------
# Tras cada ejecución, todo el contenido de la carpeta del monitor (informes, notas, descargas, logs,
# estado y código) se replica en estas carpetas sincronizadas por OneDrive, que suben a SharePoint.
# Solo se copian ficheros nuevos o modificados. Nunca se borra nada en destino ni se copia el .env.
MIRROR_ENABLED = True
_HOME = os.path.expanduser("~")
MIRROR_DIRS = [
    # SharePoint RPIP - Documentos > 13_DEV > 06_M&A > 10_M&A_DEV > 2026_Capital_Energy
    os.path.join(_HOME, "Library", "CloudStorage", "OneDrive-SharedLibraries-GRUPORPI", "RPIP - Documentos",
                 "13_DEV", "06_M&A", "10_M&A_DEV", "2026_Capital_Energy"),
    # OneDrive joselozano > 01_Dirección > 2026_GEP Business Plan > 2026_Estudios_Compañías > Capital_Energy
    os.path.join(_HOME, "Library", "CloudStorage", "OneDrive-GRUPORPI", "01_Dirección", "2026_GEP Business Plan",
                 "2026_Estudios_Compañías", "Capital_Energy"),
]
MIRROR_SKIP_NAMES = {".env", ".DS_Store"}
MIRROR_SKIP_DIRS = {"__pycache__", ".venv", ".git", "node_modules"}

# --- réplica directa por Microsoft Graph (v1.3, 2026-11-04) ----------------------------------
# Si existe rpi_m365 (instalado con 2026-11-04_Instalar_RPI_M365.command), la réplica se hace contra
# Microsoft 365 sin pasar por OneDrive. Rutas relativas a la raíz de cada biblioteca.
RPI_M365_BIN = os.path.join(_HOME, ".rpi_m365", "bin", "rpi_m365")
MIRROR_GRAPH_TARGETS = [
    ("RPIP", "13_DEV/06_M&A/10_M&A_DEV/2026_Capital_Energy"),
    ("OneDrive", "01_Dirección/2026_GEP Business Plan/2026_Estudios_Compañías/Capital_Energy"),
]
MIRROR_GRAPH_TIMEOUT = 1800        # segundos por destino

# --- correo ---------------------------------------------------------------------------------
EMAIL_ENABLED = True
EMAIL_MODE = "on_change"            # "daily": todos los días; "on_change": solo cuando hay novedades
EMAIL_TO = ["joselozano@rpi-e.com", "santiagogarcia@rpi-e.com", "juan.revilla@ig4capital.com"]
EMAIL_CC = []
# Credenciales: NO se escriben aquí. Se leen de un .env (KEY=VALUE) con SMTP_HOST, SMTP_PORT, SMTP_USER,
# SMTP_PASSWORD, SMTP_FROM (opcional) y SMTP_SECURITY (ssl|starttls). Se usa el primero que exista:
ENV_CANDIDATES = [
    os.path.join(BASE_DIR, ".env"),                                            # propio del monitor (opcional)
    os.path.join(os.path.expanduser("~"), "RPI", "SCADA_Asiener", ".env"),     # pipeline diario RPI (grupoloor.es)
]
SMTP_RETRIES, SMTP_WAIT_S = 3, 60

RPC_BASE = "https://www.publicidadconcursal.es/consulta-publicidad-concursal-new"
PORTLET = "org_registradores_rpc_concursal_web_ConcursalOldWebPortlet"
P = "_" + PORTLET + "_"          # prefijo de los parámetros del portlet
TIMEOUT = 40
UA = "Mozilla/5.0 (Macintosh) RPI-RPC-Monitor/1.0 (+contacto: RPI Strategic Intelligence)"

SECTION_LABELS = {
    "edictosConcursales": "Sección I – Edictos concursales",
    "publicidadRegistroMercantil": "Sección II – Publicidad registral (Registro Mercantil)",
    "publicidadRegistralDeResolucionesConcursales": "Sección II – Publicidad registral de resoluciones concursales",
    "acuerdosExtrajudiciales": "Sección III – Acuerdos extrajudiciales",
    "planesReestructuracion": "Sección III – Planes de reestructuración / experto",
    "exoneracionDelPasivoInsatisfecho": "Exoneración del pasivo insatisfecho",
    "administracionConcursal": "Administración concursal",
}


# ----------------------------------------------------------------------------- utilidades HTTP
def _request(url, data=None, headers=None, binary=False):
    hdrs = {"User-Agent": UA, "Accept": "application/json, text/plain, */*"}
    if headers:
        hdrs.update(headers)
    body = None
    if data is not None:
        body = urllib.parse.urlencode(data).encode("utf-8")
        hdrs["Content-Type"] = "application/x-www-form-urlencoded"
    req = urllib.request.Request(url, data=body, headers=hdrs, method="POST" if data is not None else "GET")
    with urllib.request.urlopen(req, timeout=TIMEOUT) as resp:
        raw = resp.read()
        ctype = resp.headers.get("Content-Type", "")
    if binary:
        return raw, ctype
    return raw.decode("utf-8", errors="replace"), ctype


def rpc_search(nif):
    """Busca un NIF en el RPC. Devuelve la lista de 'afectados' (normalmente 0 o 1)."""
    url = RPC_BASE + "?" + urllib.parse.urlencode({
        "p_p_id": PORTLET, "p_p_lifecycle": "2", "p_p_state": "normal", "p_p_mode": "view",
        "p_p_resource_id": "/afectado/search", "p_p_cacheability": "cacheLevelPage"})
    data = {
        P + "tipoIdentificador": "0",            # 0 = NIF
        P + "identificador": nif,
        P + "checkboxNames": "edictosConcursales,publicidadRegistroMercantil,acuerdosExtrajudiciales",
        P + "edictosConcursales": "on",
        P + "publicidadRegistroMercantil": "on",
        P + "acuerdosExtrajudiciales": "on",
        "draw": "1", "start": "0", "length": "50",
    }
    txt, _ = _request(url, data=data)
    js = json.loads(txt)
    # 2026-11-25: el portal devuelve ahora {"recordsFiltered": n, "data": [...]} (lista directa) en lugar de
    # {"data": {"data": [...]}}. Se aceptan los dos formatos; cualquier otro es error (nunca «sin resultados»).
    d = js.get("data", []) if isinstance(js, dict) else js
    if isinstance(d, dict):
        d = d.get("data", [])
    if not isinstance(d, list):
        raise ValueError("respuesta del RPC con formato desconocido: %s" % txt[:200])
    return d


def rpc_detail(afectado_id, source="rpc"):
    """Detalle de un afectado: todas sus publicaciones por sección."""
    url = RPC_BASE + "?" + urllib.parse.urlencode({
        "p_p_id": PORTLET, "p_p_lifecycle": "2", "p_p_state": "normal", "p_p_mode": "view",
        "p_p_resource_id": "/afectado", "p_p_cacheability": "cacheLevelPage",
        P + "priv_r_p_mvcRenderCommandName": "/afectado",
        P + "priv_r_p_id": str(afectado_id),
        P + "priv_r_p_source": source})
    txt, _ = _request(url, data={})      # POST vacío, como hace el portal
    return json.loads(txt).get("data", {})


def rpc_list_attachments(pub_id, pub_type, source="rpc"):
    """Lista los adjuntos de una publicación: [{fileName, size, id, source, type}]."""
    url = RPC_BASE + "?" + urllib.parse.urlencode({
        "p_p_id": PORTLET, "p_p_lifecycle": "2", "p_p_state": "normal", "p_p_mode": "view",
        "p_p_resource_id": "/load-attachments", "p_p_cacheability": "cacheLevelPage",
        P + "source": source, P + "type": pub_type,
        P + "priv_r_p_mvcRenderCommandName": "/" + pub_type,
        P + "priv_r_p_id": str(pub_id)})
    txt, _ = _request(url)
    return json.loads(txt).get("data", []) or []


def rpc_attachment(pub_id, pub_type, file_name, size, source="rpc"):
    """Descarga el PDF adjunto de una publicación."""
    url = RPC_BASE + "?" + urllib.parse.urlencode({
        "p_p_id": PORTLET, "p_p_lifecycle": "2", "p_p_state": "normal", "p_p_mode": "view",
        "p_p_resource_id": "/get-attachment", "p_p_cacheability": "cacheLevelPage",
        P + "priv_r_p_mvcRenderCommandName": "/" + pub_type,
        P + "priv_r_p_id": str(pub_id),
        P + "priv_r_p_source": source})
    data = {P + "fileName": file_name, P + "size": str(size), P + "id": str(pub_id),
            P + "source": source, P + "type": pub_type}
    raw, ctype = _request(url, data=data, binary=True)
    if not raw.startswith(b"%PDF"):
        raise RuntimeError("La descarga no es un PDF (Content-Type: %s, %d bytes)" % (ctype, len(raw)))
    return raw


# ----------------------------------------------------------------------------- normalización
def _g(d, *keys, default=""):
    cur = d
    for k in keys:
        if isinstance(cur, dict) and k in cur and cur[k] is not None:
            cur = cur[k]
        else:
            return default
    return cur


def normalise_publication(section, pub, nif):
    """Convierte una publicación del JSON del RPC en un registro plano y estable."""
    rec = {
        "nif": nif,
        "section": section,
        "section_label": SECTION_LABELS.get(section, section),
        "pub_id": pub.get("id"),
        "source": pub.get("source", "rpc"),
        "type": _g(pub, "tipoPlanReestructuracion", "desTipoPlanReestructuracion")
                or _g(pub, "tipoEdicto", "desTipoEdicto")
                or _g(pub, "tipoResolucion", "desTipoResolucion")
                or _g(pub, "tipoPublicacion", "desTipoPublicacion")
                or _g(pub, "tipoAcuerdo", "desTipoAcuerdo") or "",
        "fecha_resolucion": pub.get("fechaResolucion") or pub.get("fechaAuto") or pub.get("fecha") or "",
        "fecha_publicacion": _g(pub, "documentosConcursal", "fechaRecepcion") or pub.get("fechaPublicacion") or "",
        "juzgado": _g(pub, "juzgadoIri", "nombre"),
        "juez": _g(pub, "juzgadoIri", "nombreJuezCompleto"),
        "num_procedimiento": pub.get("numProcedimiento", ""),
        "nig": pub.get("nig", ""),
        "resolucion_firme": _g(pub, "tipoSentenciaFirme", "desTipoSentenciaFirme"),
        "contenido": pub.get("contenidoEdicto", "") or pub.get("contenido", ""),
        "caracter_reservado": _g(pub, "datosResolucionS5", "caracterReservado"),
        "solicitante": _g(pub, "datosResolucionS5", "autoNombramientoExpertoIdentidad", "solicitante"),
        "expertos": [],
        "adjuntos": int(_g(pub, "documentosConcursal", "documentosAdjuntos", default=0) or 0),
        "attachment_type": section_to_type(section),
    }
    # expertos / administradores que aparezcan
    for exp in _g(pub, "datosResolucionS5", "autoNombramientoExpertoIdentidad", "expertoAcumuladoAnE", default=[]) or []:
        e = exp.get("experto", {})
        pj = e.get("personaJuridica") or e.get("personaFisica") or {}
        rec["expertos"].append({"nombre": pj.get("nombre") or pj.get("denominacion", ""),
                                "nif": pj.get("numeroDocumento", ""), "tipo": e.get("tipoExperto", "")})
    for adm in pub.get("administradoresConcursales", []) or []:
        pj = adm.get("personaJuridica") or adm.get("personaFisica") or {}
        rec["expertos"].append({"nombre": pj.get("nombre") or pj.get("denominacion", ""),
                                "nif": pj.get("numeroDocumento", ""), "tipo": "AC"})
    # clave estable e indicador de contenido para detectar modificaciones
    rec["key"] = "%s|%s|%s" % (nif, section, rec["pub_id"])
    digest_src = json.dumps(pub, sort_keys=True, ensure_ascii=False, default=str)
    rec["digest"] = hashlib.sha256(digest_src.encode("utf-8")).hexdigest()[:16]
    return rec


def section_to_type(section):
    # el portal usa el nombre del render command como "type" al descargar adjuntos
    return {
        "planesReestructuracion": "plan-reestructuracion",
        "edictosConcursales": "edicto-concursal",
        "acuerdosExtrajudiciales": "acuerdo-extrajudicial",
        "publicidadRegistroMercantil": "publicidad-registral",
        "publicidadRegistralDeResolucionesConcursales": "publicidad-registral",
        "exoneracionDelPasivoInsatisfecho": "exoneracion",
        "administracionConcursal": "administracion-concursal",
    }.get(section, section)


def collect(nif):
    """Devuelve (afectados, publicaciones normalizadas, json bruto) para un NIF."""
    afectados = rpc_search(nif)
    pubs, raw = [], {}
    for af in afectados:
        det = rpc_detail(af["id"], af.get("source", "rpc"))
        raw[str(af["id"])] = det
        for section in SECTION_LABELS:
            for pub in det.get(section, []) or []:
                rec = normalise_publication(section, pub, nif)
                rec["afectado"] = af.get("afectado", "")
                rec["afectado_id"] = af["id"]
                pubs.append(rec)
    return afectados, pubs, raw


# ----------------------------------------------------------------------------- estado y logs
def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return default


def save_json(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2, default=str)


def append_csv(row):
    new = not os.path.exists(CSV_LOG)
    with open(CSV_LOG, "a", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh, delimiter=";")
        if new:
            w.writerow(["fecha_hora", "nif", "afectados", "publicaciones", "nuevas", "modificadas", "resultado"])
        w.writerow(row)


def safe_name(s):
    return re.sub(r"[^A-Za-z0-9._-]+", "_", s).strip("_")


# ----------------------------------------------------------------------------- nota de actualización
def ensure_logo():
    if os.path.exists(LOGO_FILE):
        return LOGO_FILE
    try:
        raw, _ = _request(LOGO_URL, binary=True)
        os.makedirs(STATE_DIR, exist_ok=True)
        with open(LOGO_FILE, "wb") as fh:
            fh.write(raw)
        return LOGO_FILE
    except Exception:
        return None


def write_note(today, changes, all_pubs, downloads):
    """Genera la nota de actualización (Word en formato RPI si hay python-docx; si no, Markdown)."""
    os.makedirs(OUT_DIR, exist_ok=True)
    stem = "%s_Capital_Energy_RPC_Update_Note" % today
    try:
        import docx  # noqa: F401
        return _write_note_docx(stem, today, changes, all_pubs, downloads)
    except ImportError:
        return _write_note_md(stem, today, changes, all_pubs, downloads)


def _pub_rows(pubs):
    rows = []
    for r in pubs:
        rows.append([
            r.get("afectado", ""), r["section_label"], r["type"], r["fecha_resolucion"], r["fecha_publicacion"],
            r["juzgado"], r["num_procedimiento"] or "", r["nig"],
            "; ".join("%s (%s)" % (e["nombre"], e["nif"]) for e in r["expertos"]) or "-",
            "Sí" if r["caracter_reservado"] in ("1", 1, True) else "No",
        ])
    return rows


NOTE_HEADERS = ["Sociedad", "Sección", "Tipo de publicación", "Fecha resolución", "Fecha publicación",
                "Juzgado", "Procedimiento", "NIG", "Experto / AC", "Reservado"]


def _write_note_md(stem, today, changes, all_pubs, downloads):
    path = os.path.join(OUT_DIR, stem + ".md")
    lines = ["# RPI — Registro Público Concursal: nota de actualización (%s)" % today, "",
             "**CONFIDENCIAL — uso interno RPI.** Generado automáticamente por rpc_monitor.py. "
             "Fuente: Registro Público Concursal (www.publicidadconcursal.es). No constituye asesoramiento legal.", "",
             "## Novedades detectadas (%d)" % len(changes), ""]
    lines.append("| " + " | ".join(NOTE_HEADERS) + " |")
    lines.append("|" + "---|" * len(NOTE_HEADERS))
    for row in _pub_rows(changes):
        lines.append("| " + " | ".join(str(c) for c in row) + " |")
    lines += ["", "## Adjuntos descargados", ""] + (["- " + d for d in downloads] or ["- (ninguno)"])
    lines += ["", "## Estado completo del registro para las sociedades vigiladas (%d publicaciones)" % len(all_pubs), ""]
    lines.append("| " + " | ".join(NOTE_HEADERS) + " |")
    lines.append("|" + "---|" * len(NOTE_HEADERS))
    for row in _pub_rows(all_pubs):
        lines.append("| " + " | ".join(str(c) for c in row) + " |")
    lines += ["", "---", "Archivo: %s.md · Página 1" % stem]
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))
    return path


def _write_note_docx(stem, today, changes, all_pubs, downloads):
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    BLUE = RGBColor(0x0B, 0x3C, 0x8C)
    path = os.path.join(OUT_DIR, stem + ".docx")
    doc = Document()
    for s in doc.sections:
        s.top_margin, s.bottom_margin = Cm(3.0), Cm(2.2)
        s.left_margin = s.right_margin = Cm(2.0)
    style = doc.styles["Normal"]
    style.font.name, style.font.size = "Calibri", Pt(10)

    # Cabecera: logo + título
    sec = doc.sections[0]
    hdr = sec.header
    hp = hdr.paragraphs[0]
    logo = ensure_logo()
    if logo:
        hp.add_run().add_picture(logo, width=Cm(3.2))
    hp.add_run("\tCapital Energy — RPC monitoring note · CONFIDENTIAL").font.size = Pt(8)

    # Pie: nombre de archivo + numeración automática
    fp = sec.footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = fp.add_run("%s.docx\t\tPage " % stem)
    r.font.size = Pt(7.5)

    def field(paragraph, instr):
        run = paragraph.add_run()
        run.font.size = Pt(7.5)
        for tag, text in (("begin", None), (None, instr), ("end", None)):
            if tag:
                el = OxmlElement("w:fldChar"); el.set(qn("w:fldCharType"), tag); run._r.append(el)
            else:
                el = OxmlElement("w:instrText"); el.set(qn("xml:space"), "preserve"); el.text = text; run._r.append(el)

    field(fp, "PAGE")
    fp.add_run(" of ").font.size = Pt(7.5)
    field(fp, "NUMPAGES")
    fp2 = sec.footer.add_paragraph()
    fp2.add_run("Confidential. Prepared for Renewable Power International (RPI) internal use. "
                "Automatically generated from the Registro Público Concursal; not legal advice.").font.size = Pt(7)

    def heading(text, size=14):
        p = doc.add_paragraph()
        run = p.add_run(text); run.bold = True; run.font.size = Pt(size); run.font.color.rgb = BLUE
        return p

    def table(headers, rows):
        t = doc.add_table(rows=1, cols=len(headers))
        t.style = "Light Grid Accent 1"
        for i, h in enumerate(headers):
            cell = t.rows[0].cells[i]; cell.text = ""
            run = cell.paragraphs[0].add_run(h); run.bold = True; run.font.size = Pt(8)
        for row in rows:
            cells = t.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = ""
                cells[i].paragraphs[0].add_run(str(v)).font.size = Pt(8)
        return t

    heading("Capital Energy — Registro Público Concursal: daily monitoring note", 16)
    doc.add_paragraph("Reference date: %s · Source: Registro Público Concursal (www.publicidadconcursal.es), "
                      "public search by tax ID · Generated automatically by rpc_monitor.py." % today)
    heading("1. New or modified publications detected (%d)" % len(changes), 12)
    if changes:
        table(NOTE_HEADERS, _pub_rows(changes))
    else:
        doc.add_paragraph("No new publications since the previous check.")
    heading("2. Attachments downloaded", 12)
    for d in downloads or ["(none)"]:
        doc.add_paragraph(d, style="List Bullet")
    heading("3. Full register status for the watch-list (%d publications)" % len(all_pubs), 12)
    table(NOTE_HEADERS, _pub_rows(all_pubs))
    heading("4. Required follow-up", 12)
    doc.add_paragraph("Integrate the new publication(s) into Section 13 of the main report "
                      "(2026-10-08_Capital_Energy_Comprehensive_Corporate_and_Financial_Report) and reassess the "
                      "scenarios: a debtor communication (art. 585 TRLC) would imply a statutory standstill; a plan or "
                      "homologation request would indicate the creditors' proposal; a Section I edict would mean a "
                      "declared insolvency.", style="List Bullet")
    doc.save(path)
    return path


# ----------------------------------------------------------------------------- correo SMTP
def load_env():
    """Lee el primer .env disponible (KEY=VALUE por línea; ignora comentarios y comillas)."""
    for path in ENV_CANDIDATES:
        if not os.path.exists(path):
            continue
        cfg = {}
        with open(path, "r", encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                cfg[k.strip()] = v.strip().strip('"').strip("'")
        if cfg.get("SMTP_HOST") and cfg.get("SMTP_USER") and cfg.get("SMTP_PASSWORD"):
            cfg["_path"] = path
            return cfg
    return None


def latest_report():
    """Última versión del informe principal (mayor sufijo _vN) en informe/."""
    if not os.path.isdir(REPORT_DIR):
        return None
    best, best_v = None, -1
    for f in os.listdir(REPORT_DIR):
        if f.lower().endswith(".docx") and "Capital_Energy" in f and not f.startswith("~$"):
            m = re.search(r"_v(\d+)\.docx$", f)
            v = int(m.group(1)) if m else 0
            if v > best_v:
                best, best_v = os.path.join(REPORT_DIR, f), v
    return best


def _pub_line(r, lang):
    if lang == "es":
        return "- %s · %s · %s · resolución %s · publicada %s · %s · proc. %s · experto/AC: %s" % (
            r.get("afectado", ""), r["section_label"], r["type"], r["fecha_resolucion"], r["fecha_publicacion"],
            r["juzgado"], r["num_procedimiento"] or "-", "; ".join(e["nombre"] for e in r["expertos"]) or "-")
    return "- %s · %s · %s · resolution dated %s · published %s · %s · proc. %s · expert/IA: %s" % (
        r.get("afectado", ""), SECTION_LABELS_EN.get(r["section"], r["section_label"]), r["type"],
        r["fecha_resolucion"], r["fecha_publicacion"], r["juzgado"], r["num_procedimiento"] or "-",
        "; ".join(e["nombre"] for e in r["expertos"]) or "-")


SECTION_LABELS_EN = {
    "edictosConcursales": "Section I – Insolvency edicts",
    "publicidadRegistroMercantil": "Section II – Registry publicity (Mercantile Registry)",
    "publicidadRegistralDeResolucionesConcursales": "Section II – Registry publicity of insolvency resolutions",
    "acuerdosExtrajudiciales": "Section III – Out-of-court agreements",
    "planesReestructuracion": "Section III – Restructuring plans / expert",
    "exoneracionDelPasivoInsatisfecho": "Discharge of unsatisfied liabilities",
    "administracionConcursal": "Insolvency administration",
}


def build_email_body(today, result, all_pubs, new, modified, downloads, note, report, errors):
    """Cuerpo bilingüe: español primero, inglés a continuación."""
    res_es = {"CAMBIOS": "NOVEDADES", "SIN_CAMBIOS": "sin novedades", "ERROR": "ERROR en la consulta"}.get(result, result)
    res_en = {"CAMBIOS": "NEW PUBLICATIONS", "SIN_CAMBIOS": "no changes", "ERROR": "ERROR in the query"}.get(result, result)
    watch = "; ".join("%s (%s)" % (n, k) for k, n in WATCHLIST.items())
    att_report = os.path.basename(report) if report else None

    L = ["Informe de vigilancia del Registro Público Concursal — Capital Energy",
         "Fecha de consulta: %s · Resultado: %s" % (today, res_es), "",
         "Sociedades vigiladas: " + watch,
         "Publicaciones conocidas en el RPC: %d · nuevas hoy: %d · modificadas hoy: %d" % (len(all_pubs), len(new), len(modified))]
    if errors:
        L.append("Errores: " + " | ".join(errors))
    L.append("")
    if new or modified:
        L.append("NOVEDADES")
        for r in new + modified:
            L.append(("[NUEVA] " if r in new else "[MODIFICADA] ") + _pub_line(r, "es")[2:])
        L.append("")
    L.append("ESTADO COMPLETO DEL REGISTRO")
    L += [_pub_line(r, "es") for r in all_pubs] or ["- (sin publicaciones)"]
    L += ["", "ADJUNTOS",
          "- Informe principal: %s" % (att_report or "no localizado en informe/")]
    if note:
        L.append("- Nota de actualización del día: %s" % os.path.basename(note))
    L += ["- Documento del RPC: %s" % os.path.basename(d) for d in downloads]
    L += ["",
          "Lectura rápida: una comunicación del deudor (art. 585 TRLC) implicaría suspensión de ejecuciones; una solicitud "
          "u homologación de plan indicaría la propuesta de los acreedores; un edicto de Sección I supondría concurso declarado. "
          "El auto de nombramiento de experto (Lexaudit, 31/07/2026, publicado 22/09/2026) ya está incorporado al informe.",
          "", "=" * 78, "", "ENGLISH VERSION", "",
          "Registro Público Concursal (Spanish Public Insolvency Register) monitoring report — Capital Energy",
          "Query date: %s · Result: %s" % (today, res_en), "",
          "Watch-list: " + watch,
          "Publications known in the register: %d · new today: %d · modified today: %d" % (len(all_pubs), len(new), len(modified))]
    if errors:
        L.append("Errors: " + " | ".join(errors))
    L.append("")
    if new or modified:
        L.append("NEW OR MODIFIED PUBLICATIONS")
        for r in new + modified:
            L.append(("[NEW] " if r in new else "[MODIFIED] ") + _pub_line(r, "en")[2:])
        L.append("")
    L.append("FULL REGISTER STATUS")
    L += [_pub_line(r, "en") for r in all_pubs] or ["- (no publications)"]
    L += ["", "ATTACHMENTS",
          "- Main report: %s" % (att_report or "not found in informe/")]
    if note:
        L.append("- Daily update note: %s" % os.path.basename(note))
    L += ["- Register document: %s" % os.path.basename(d) for d in downloads]
    L += ["",
          "Quick reading: a debtor's communication of negotiations (art. 585 TRLC) would imply a statutory stay of enforcement; "
          "a restructuring-plan filing or homologation request would indicate the creditors' proposal; a Section I edict would "
          "mean a declared insolvency. The order appointing the restructuring expert (Lexaudit, 31 July 2026, published "
          "22 September 2026) is already incorporated in the report.",
          "",
          "Generado automáticamente por rpc_monitor.py (RPI Strategic Intelligence). Confidencial. Fuente: www.publicidadconcursal.es. "
          "No constituye asesoramiento legal. / Automatically generated by rpc_monitor.py (RPI Strategic Intelligence). Confidential. "
          "Source: www.publicidadconcursal.es. Not legal advice."]
    return "\n".join(L)


def send_email(subject, body, attachments):
    """Envía el correo por SMTP con la configuración del .env. Devuelve (ok, detalle)."""
    cfg = load_env()
    if not cfg:
        return False, "sin configuración SMTP (.env no encontrado o incompleto): " + ", ".join(ENV_CANDIDATES)
    host, port = cfg["SMTP_HOST"], int(cfg.get("SMTP_PORT", "465"))
    user, password = cfg["SMTP_USER"], cfg["SMTP_PASSWORD"]
    sender = cfg.get("SMTP_FROM") or user
    security = (cfg.get("SMTP_SECURITY") or ("ssl" if port == 465 else "starttls")).lower()

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = sender
    msg["To"] = ", ".join(EMAIL_TO)
    if EMAIL_CC:
        msg["Cc"] = ", ".join(EMAIL_CC)
    msg.set_content(body)
    for path in attachments:
        if not path or not os.path.exists(path):
            continue
        ext = os.path.splitext(path)[1].lower()
        maintype, subtype = {".pdf": ("application", "pdf"),
                             ".docx": ("application", "vnd.openxmlformats-officedocument.wordprocessingml.document"),
                             ".md": ("text", "markdown"), ".json": ("application", "json")}.get(ext, ("application", "octet-stream"))
        with open(path, "rb") as fh:
            msg.add_attachment(fh.read(), maintype=maintype, subtype=subtype, filename=os.path.basename(path))

    recipients = EMAIL_TO + EMAIL_CC
    last = None
    for attempt in range(1, SMTP_RETRIES + 1):
        try:
            ctx = ssl.create_default_context()
            if security == "ssl":
                with smtplib.SMTP_SSL(host, port, context=ctx, timeout=60) as s:
                    s.login(user, password)
                    s.send_message(msg, from_addr=sender, to_addrs=recipients)
            else:
                with smtplib.SMTP(host, port, timeout=60) as s:
                    s.ehlo(); s.starttls(context=ctx); s.ehlo()
                    s.login(user, password)
                    s.send_message(msg, from_addr=sender, to_addrs=recipients)
            return True, "enviado por %s:%d desde %s a %s (intento %d; config %s)" % (
                host, port, sender, ", ".join(recipients), attempt, cfg["_path"])
        except Exception as exc:  # noqa: BLE001
            last = "%s: %s" % (type(exc).__name__, exc)
            if attempt < SMTP_RETRIES:
                time.sleep(SMTP_WAIT_S)
    return False, "fallo SMTP tras %d intentos: %s" % (SMTP_RETRIES, last)


# ----------------------------------------------------------------------------- notificación macOS
def notify(title, text):
    if sys.platform != "darwin":
        return
    try:
        subprocess.run(["osascript", "-e", 'display notification "%s" with title "%s"' %
                        (text.replace('"', "'"), title.replace('"', "'"))], timeout=10, check=False)
    except Exception:
        pass



# ----------------------------------------------------------------------------- réplica SharePoint
def _resolve_dir(path):
    """Devuelve la ruta existente equivalente (macOS puede guardar 'ñ'/'ó' en NFD) o None."""
    if os.path.isdir(path):
        return path
    for form in ("NFD", "NFC"):
        alt = unicodedata.normalize(form, path)
        if os.path.isdir(alt):
            return alt
    parent, name = os.path.split(path.rstrip(os.sep))
    parent = _resolve_dir(parent) if parent and parent != path else None
    if parent:
        target = unicodedata.normalize("NFC", name)
        for entry in os.listdir(parent):
            if unicodedata.normalize("NFC", entry) == target:
                return os.path.join(parent, entry)
    return None


def _needs_copy(src, dst):
    if not os.path.exists(dst):
        return True
    a, b = os.stat(src), os.stat(dst)
    return a.st_size != b.st_size or int(a.st_mtime) > int(b.st_mtime)


def mirror_outputs_graph():
    """Replica BASE_DIR directamente en Microsoft 365 con rpi_m365. Lista de textos de resultado."""
    excl = sorted(MIRROR_SKIP_NAMES | MIRROR_SKIP_DIRS) + ["*.pyc"]
    results = []
    for alias, ruta in MIRROR_GRAPH_TARGETS:
        try:
            p = subprocess.run([RPI_M365_BIN, "replicar", BASE_DIR, alias, ruta] + excl,
                               capture_output=True, text=True, timeout=MIRROR_GRAPH_TIMEOUT)
            out = [l for l in (p.stdout + "\n" + p.stderr).splitlines() if l.strip()]
            resumen = next((l for l in out if l.startswith("Replica ")), out[-1] if out else "sin salida")
            errs = [l for l in out if l.startswith("ERROR")]
            results.append("%s %s:%s (Graph): %s%s" % (
                "OK" if p.returncode == 0 else "FALLO", alias, ruta, resumen,
                (" — " + "; ".join(errs[:5])) if errs else ""))
        except (OSError, subprocess.TimeoutExpired) as exc:
            results.append("FALLO %s:%s (Graph): %s" % (alias, ruta, exc))
    return results


def mirror_outputs():
    """Replica BASE_DIR en SharePoint/OneDrive. Devuelve una lista de textos de resultado."""
    results = []
    if not MIRROR_ENABLED:
        return ["réplica desactivada"]
    if os.path.exists(RPI_M365_BIN):
        return mirror_outputs_graph()
    for target in MIRROR_DIRS:
        root = _resolve_dir(target)
        if root is None:
            results.append("FALLO %s: carpeta no encontrada (¿OneDrive sincronizando?)" % target)
            continue
        copied, errs = 0, []
        for cur, dirs, files in os.walk(BASE_DIR):
            dirs[:] = [d for d in dirs if d not in MIRROR_SKIP_DIRS]
            rel = os.path.relpath(cur, BASE_DIR)
            dst_dir = root if rel == "." else os.path.join(root, rel)
            for f in files:
                if f in MIRROR_SKIP_NAMES or f.endswith(".pyc"):
                    continue
                src, dst = os.path.join(cur, f), os.path.join(dst_dir, f)
                try:
                    if _needs_copy(src, dst):
                        os.makedirs(dst_dir, exist_ok=True)
                        for attempt in range(3):          # OneDrive puede bloquear un instante el fichero
                            try:
                                shutil.copy2(src, dst)
                                break
                            except OSError:
                                if attempt == 2:
                                    raise
                                time.sleep(3)
                        copied += 1
                except OSError as exc:
                    errs.append("%s: %s" % (os.path.join(rel, f), exc))
        results.append("%s %s: %d fichero(s) copiado(s)%s" % (
            "FALLO" if errs else "OK", root, copied, (" — errores: " + "; ".join(errs[:5])) if errs else ""))
    return results

# ----------------------------------------------------------------------------- principal
def main():
    ap = argparse.ArgumentParser(description="Vigilancia diaria del Registro Público Concursal")
    ap.add_argument("--force", action="store_true", help="genera la nota aunque no haya cambios")
    ap.add_argument("--reset", action="store_true", help="reconstruye el estado sin generar nota")
    ap.add_argument("--email-test", action="store_true", help="envía el correo ahora, con el estado actual")
    ap.add_argument("--no-email", action="store_true", help="no envía correo en esta ejecución")
    ap.add_argument("--mirror-only", action="store_true",
                    help="solo replica la carpeta en SharePoint/OneDrive (sin consultar el RPC)")
    args = ap.parse_args()

    if args.mirror_only:
        res = mirror_outputs()
        stamp = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
        for line in res:
            print("[%s] Réplica: %s" % (stamp, line))
        if any(line.startswith("FALLO") for line in res):
            notify("RPC — Capital Energy", "Fallo al replicar en SharePoint: " + res[0][:120])
            return 1
        return 0

    for d in (STATE_DIR, LOG_DIR, DL_DIR, OUT_DIR):
        os.makedirs(d, exist_ok=True)

    now = dt.datetime.now()
    today = now.strftime("%Y-%m-%d")
    state = {} if args.reset else load_json(STATE_FILE, {})
    known = state.get("publications", {})

    all_pubs, new, modified, errors, raw_all = [], [], [], [], {}
    afect_count = 0
    for nif, name in WATCHLIST.items():
        try:
            afectados, pubs, raw = collect(nif)
            afect_count += len(afectados)
            raw_all[nif] = raw
            for r in pubs:
                r["watch_name"] = name
                all_pubs.append(r)
                prev = known.get(r["key"])
                if prev is None:
                    new.append(r)
                elif prev.get("digest") != r["digest"]:
                    modified.append(r)
        except (urllib.error.URLError, urllib.error.HTTPError, ValueError, RuntimeError) as exc:
            errors.append("%s: %s" % (nif, exc))

    # descargas de adjuntos de publicaciones nuevas/modificadas
    downloads = []
    for r in new + modified:
        if r["adjuntos"] <= 0:
            continue
        try:
            atts = rpc_list_attachments(r["pub_id"], r["attachment_type"], r["source"])
        except Exception as exc:
            errors.append("listado de adjuntos %s: %s" % (r["key"], exc))
            continue
        for a in atts:
            fname = "%s_%s_%s" % (today, r["pub_id"], safe_name(a.get("fileName", "adjunto.pdf")))
            try:
                raw = rpc_attachment(a["id"], a.get("type", r["attachment_type"]), a["fileName"],
                                     a.get("size", 0), a.get("source", r["source"]))
                dest = os.path.join(DL_DIR, fname)
                with open(dest, "wb") as fh:
                    fh.write(raw)
                downloads.append(dest)
            except Exception as exc:
                errors.append("adjunto %s/%s: %s" % (r["key"], a.get("fileName"), exc))

    changed = bool(new or modified)
    result = "ERROR" if errors and not all_pubs else ("CAMBIOS" if changed else "SIN_CAMBIOS")

    # estado
    if not errors or all_pubs:
        state = {"updated": now.isoformat(timespec="seconds"),
                 "publications": {r["key"]: r for r in all_pubs}}
        save_json(STATE_FILE, state)

    # log diario (JSON bruto incluido, para auditoría)
    save_json(os.path.join(LOG_DIR, "%s_rpc_check.json" % today),
              {"timestamp": now.isoformat(timespec="seconds"), "result": result, "afectados": afect_count,
               "publications": all_pubs, "new": [r["key"] for r in new], "modified": [r["key"] for r in modified],
               "errors": errors, "downloads": downloads, "raw": raw_all})
    append_csv([now.strftime("%Y-%m-%d %H:%M"), ",".join(WATCHLIST), afect_count, len(all_pubs),
                len(new), len(modified), result + (" | " + "; ".join(errors) if errors else "")])

    # nota + fichero de cambios pendientes para Claude
    note = None
    if (changed or args.force) and not args.reset:
        note = write_note(today, new + modified, all_pubs, downloads)
    status = {"last_run": now.isoformat(timespec="seconds"), "result": result, "publications_total": len(all_pubs),
              "new": [r["key"] for r in new], "modified": [r["key"] for r in modified],
              "note": note, "downloads": downloads, "errors": errors,
              "last_change_detected": (now.isoformat(timespec="seconds") if changed
                                       else load_json(STATUS_FILE, {}).get("last_change_detected"))}
    save_json(STATUS_FILE, status)
    if changed and not args.reset:
        pending = load_json(PENDING_FILE, {"items": []})
        pending["items"].append({"detected": now.isoformat(timespec="seconds"), "new": new, "modified": modified,
                                 "downloads": downloads, "note": note})
        save_json(PENDING_FILE, pending)
        notify("RPC — Capital Energy", "%d nueva(s) / %d modificada(s) publicación(es). Nota: %s" %
               (len(new), len(modified), os.path.basename(note or "")))
    elif errors:
        notify("RPC — Capital Energy", "Error en la consulta: " + errors[0][:120])

    # correo
    email_result = "no enviado"
    want_email = EMAIL_ENABLED and not args.no_email and not args.reset and (
        args.email_test or EMAIL_MODE == "daily" or (EMAIL_MODE == "on_change" and changed))
    if want_email:
        report = latest_report()
        n_ch = len(new) + len(modified)
        subject = "[RPI] Capital Energy — RPC %s — %s / %s" % (
            today, {"CAMBIOS": "NOVEDADES (%d)" % n_ch, "SIN_CAMBIOS": "sin novedades",
                    "ERROR": "ERROR en la consulta"}.get(result, result),
            {"CAMBIOS": "NEW PUBLICATIONS (%d)" % n_ch, "SIN_CAMBIOS": "no changes",
             "ERROR": "query ERROR"}.get(result, result))
        body = build_email_body(today, result, all_pubs, new, modified, downloads, note, report, errors)
        ok, detail = send_email(subject, body, [report, note] + downloads)
        email_result = ("OK " if ok else "FALLO ") + detail
        status["email"] = email_result
        save_json(STATUS_FILE, status)
        append_csv([now.strftime("%Y-%m-%d %H:%M"), ",".join(WATCHLIST), afect_count, len(all_pubs),
                    len(new), len(modified), "EMAIL " + email_result])
        if not ok:
            notify("RPC — Capital Energy", "No se pudo enviar el correo: " + detail[:120])

    print("[%s] %s — afectados=%d publicaciones=%d nuevas=%d modificadas=%d%s" %
          (now.strftime("%Y-%m-%d %H:%M"), result, afect_count, len(all_pubs), len(new), len(modified),
           (" errores=" + "; ".join(errors)) if errors else ""))
    if note:
        print("Nota generada:", note)
    print("Correo:", email_result)

    # réplica en SharePoint / OneDrive (al final, para incluir log, estado y nota del día)
    if not args.reset:
        mirror_res = mirror_outputs()
        status["mirror"] = mirror_res
        save_json(STATUS_FILE, status)
        for line in mirror_res:
            print("Réplica:", line)
        if any(line.startswith("FALLO") for line in mirror_res):
            notify("RPC — Capital Energy", "Fallo al replicar en SharePoint: " + mirror_res[0][:120])
        mirror_outputs()        # segunda pasada: sube el latest_status.json ya actualizado
    return 0 if result != "ERROR" else 1


if __name__ == "__main__":
    sys.exit(main())
