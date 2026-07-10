#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Enviador de Archivos por Mail — versión Web
---------------------------------------------
Servidor local (corre en tu propia computadora) que muestra una interfaz
en el navegador para enviar varios archivos de una carpeta, cada uno a
un mail distinto, con el mismo texto de mensaje.

Solo usa la librería estándar de Python: no hace falta instalar nada
con pip. Al ejecutarlo se abre automáticamente el navegador.
"""

import os
import csv
import re
import ssl
import json
import uuid
import time
import smtplib
import imaplib
import subprocess
import sys
import mimetypes
import threading
import webbrowser


def _ensure_keyring():
    try:
        import keyring  # noqa: F401
        return True
    except ImportError:
        try:
            print("Instalando componente para guardar la contraseña (una sola vez)...")
            subprocess.check_call(
                [sys.executable, "-m", "pip", "install", "--user", "--quiet", "keyring"]
            )
            import keyring  # noqa: F401
            return True
        except Exception as e:
            print(f"No se pudo instalar keyring ({e}). La app funciona igual, pero no podrá recordar la contraseña.")
            return False


HAS_KEYRING = _ensure_keyring()
KEYRING_SERVICE = "enviador_mails_web"


def _resource_path(name):
    """Ruta a un recurso empaquetado. Funciona tanto corriendo el .py como el .exe de PyInstaller."""
    base = getattr(sys, "_MEIPASS", None)
    if not base:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, name)
from email.message import EmailMessage
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HOST = "127.0.0.1"
PORT = 5050
MAPPING_FILENAME = "lista_envio.csv"
EMAIL_REGEX = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
VALID_EXT = {".xlsx", ".xls", ".pdf", ".csv", ".docx", ".doc"}

# Trabajos de envío en curso, para poder mostrar el progreso en la web.
JOBS = {}
JOBS_LOCK = threading.Lock()

CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".enviador_mails_web_config.txt")


def load_saved_gmail_user():
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return f.read().strip()
    except Exception:
        return ""


def save_gmail_user(user):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            f.write(user.strip())
    except Exception:
        pass


def save_gmail_password(user, password):
    if not HAS_KEYRING:
        return False
    try:
        import keyring
        keyring.set_password(KEYRING_SERVICE, user.strip(), password)
        return True
    except Exception:
        return False


def load_gmail_password(user):
    if not HAS_KEYRING or not user:
        return ""
    try:
        import keyring
        return keyring.get_password(KEYRING_SERVICE, user.strip()) or ""
    except Exception:
        return ""


def forget_gmail_password(user):
    if not HAS_KEYRING or not user:
        return
    try:
        import keyring
        keyring.delete_password(KEYRING_SERVICE, user.strip())
    except Exception:
        pass


def pick_folder_native():
    """Abre un diálogo nativo del sistema para elegir carpeta. Devuelve la ruta o ''."""
    code = (
        "import tkinter as tk\n"
        "from tkinter import filedialog\n"
        "r = tk.Tk(); r.withdraw(); r.attributes('-topmost', True)\n"
        "p = filedialog.askdirectory(title='Elegí la carpeta con los archivos')\n"
        "print(p or '')\n"
    )
    try:
        out = subprocess.run(
            [sys.executable, "-c", code],
            capture_output=True, text=True, timeout=300
        )
        return (out.stdout or "").strip()
    except Exception:
        return ""


def list_folder_files(folder):
    if not os.path.isdir(folder):
        raise ValueError("Esa carpeta no existe o no es accesible.")
    files = sorted(
        f for f in os.listdir(folder)
        if os.path.isfile(os.path.join(folder, f))
        and os.path.splitext(f)[1].lower() in VALID_EXT
        and f != MAPPING_FILENAME
    )
    saved_rows = {}
    extra_cols = []
    mapping_path = os.path.join(folder, MAPPING_FILENAME)
    if os.path.exists(mapping_path):
        try:
            with open(mapping_path, "r", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                fieldnames = reader.fieldnames or []
                extra_cols = [c for c in fieldnames if c not in ("archivo", "mail")]
                for row in reader:
                    saved_rows[row["archivo"]] = row
        except Exception:
            pass

    result = []
    for f in files:
        saved = saved_rows.get(f, {})
        row = {"archivo": f, "mail": saved.get("mail", "")}
        for col in extra_cols:
            row[col] = saved.get(col, "")
        result.append(row)
    return {"rows": result, "extra_cols": extra_cols}


def save_mapping(folder, rows, extra_cols=None):
    extra_cols = extra_cols or []
    mapping_path = os.path.join(folder, MAPPING_FILENAME)
    with open(mapping_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(["archivo", "mail"] + extra_cols)
        for row in rows:
            writer.writerow([row.get("archivo", ""), row.get("mail", "")] + [row.get(c, "") for c in extra_cols])


def _apply_template(text, row, filename):
    values = dict(row)
    values["archivo"] = filename
    result = text
    for key, val in values.items():
        result = result.replace("{" + str(key) + "}", str(val or ""))
    return result


def build_message(from_addr, to_addr, filepath, subject_template, body_template, row):
    filename = os.path.basename(filepath)
    subject = _apply_template(subject_template, row, filename)
    body = _apply_template(body_template, row, filename)

    msg = EmailMessage()
    msg["From"] = from_addr
    msg["To"] = to_addr
    msg["Subject"] = subject
    msg.set_content(body)

    ctype, _ = mimetypes.guess_type(filepath)
    if ctype is None:
        ctype = "application/octet-stream"
    maintype, subtype = ctype.split("/", 1)

    with open(filepath, "rb") as f:
        data = f.read()
    msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=filename)
    return msg


def send_one(smtp, from_addr, to_addr, filepath, subject_template, body_template, row):
    msg = build_message(from_addr, to_addr, filepath, subject_template, body_template, row)
    smtp.send_message(msg)
    return msg


def _find_sent_folder(imap):
    # Gmail localiza el nombre ("Sent Mail" en inglés, "Enviados" en español, etc).
    # Buscamos la carpeta marcada con \Sent vía SPECIAL-USE.
    try:
        typ, data = imap.list()
        if typ == "OK" and data:
            for raw in data:
                line = raw.decode("utf-8", errors="ignore") if isinstance(raw, bytes) else raw
                if "\\Sent" in line:
                    m = re.search(r'"([^"]+)"\s*$', line)
                    if m:
                        return m.group(1)
                    parts = line.rsplit(" ", 1)
                    if len(parts) == 2:
                        return parts[1].strip()
    except Exception:
        pass
    return "[Gmail]/Sent Mail"


def save_to_sent(imap, sent_folder, msg):
    """Sube una copia del mensaje a la carpeta Enviados de Gmail por IMAP.
    Sin esto, los mails mandados por SMTP no aparecen en la webmail de Gmail."""
    if imap is None:
        return
    try:
        mailbox = '"' + sent_folder.replace('"', '\\"') + '"'
        imap.append(
            mailbox,
            "(\\Seen)",
            imaplib.Time2Internaldate(time.time()),
            msg.as_bytes(),
        )
    except Exception:
        pass  # No romper el envío si falla la copia a Enviados


def run_send_job(job_id, folder, rows, extra_cols, subject, body, gmail_user, gmail_pass, delay, remember=False):
    job = JOBS[job_id]
    imap = None
    sent_folder = None
    try:
        context = ssl.create_default_context()
        try:
            imap = imaplib.IMAP4_SSL("imap.gmail.com", 993, ssl_context=context)
            imap.login(gmail_user, gmail_pass)
            sent_folder = _find_sent_folder(imap)
        except Exception:
            imap = None  # Si falla IMAP, seguimos enviando igual (sin copia a Enviados)

        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as smtp:
            smtp.login(gmail_user, gmail_pass)
            save_gmail_user(gmail_user)
            if remember:
                save_gmail_password(gmail_user, gmail_pass)

            for i, row in enumerate(rows):
                fname, mail = row["archivo"], row["mail"].strip()
                filepath = os.path.join(folder, fname)
                entry = {"archivo": fname, "mail": mail}
                try:
                    msg = send_one(smtp, gmail_user, mail, filepath, subject, body, row)
                    entry["estado"] = "ok"
                    save_to_sent(imap, sent_folder, msg)
                except Exception as e:
                    entry["estado"] = "error"
                    entry["detalle"] = str(e)
                with JOBS_LOCK:
                    job["results"].append(entry)
                    job["done"] = i + 1
                if i < len(rows) - 1:
                    time.sleep(delay)

    except smtplib.SMTPAuthenticationError:
        with JOBS_LOCK:
            job["auth_error"] = True
    except Exception as e:
        with JOBS_LOCK:
            job["fatal_error"] = str(e)
    finally:
        if imap is not None:
            try:
                imap.logout()
            except Exception:
                pass
        with JOBS_LOCK:
            job["finished"] = True
        # Actualiza la lista guardada con los mails usados en este envío
        try:
            save_mapping(folder, rows, extra_cols)
        except Exception:
            pass


PAGE = r"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link rel="icon" type="image/png" href="/favicon.png">
<title>Enviador de Archivos por Mail</title>
<style>
  :root{
    --bg:#f6f7f5;
    --panel:#ffffff;
    --ink:#1c2430;
    --muted:#5b6572;
    --line:#e2e5e1;
    --accent:#2f5d5a;
    --accent-ink:#ffffff;
    --ok:#2f5d3a;
    --ok-bg:#e7f2e6;
    --err:#8a2f2f;
    --err-bg:#fbeae9;
  }
  *{box-sizing:border-box;}
  body{
    margin:0; background:var(--bg); color:var(--ink);
    font-family:"Segoe UI", -apple-system, BlinkMacSystemFont, Helvetica, Arial, sans-serif;
    line-height:1.45;
  }
  header{
    position:sticky; top:0; z-index:10;
    padding:18px clamp(16px,4vw,48px);
    border-bottom:1px solid var(--line);
    background:var(--panel);
    display:flex; align-items:center; justify-content:space-between; gap:16px; flex-wrap:wrap;
  }
  header .brand h1{ margin:0 0 2px; font-size:20px; letter-spacing:.2px; }
  header .brand p{ margin:0; color:var(--muted); font-size:13px; }
  header nav{ display:flex; gap:8px; flex-wrap:wrap; }
  .howto summary{
    list-style:none; cursor:pointer; display:flex; align-items:center; gap:10px;
    font-size:16px; font-weight:600; margin:0;
  }
  .howto summary::-webkit-details-marker{ display:none; }
  .howto summary .num{
    width:26px; height:26px; border-radius:50%; background:var(--accent); color:var(--accent-ink);
    display:flex; align-items:center; justify-content:center; font-size:13px; font-weight:600; flex-shrink:0;
  }
  .howto summary .arrow{ margin-left:auto; color:var(--muted); font-size:13px; transition:transform .2s; }
  .howto[open] summary .arrow{ transform:rotate(180deg); }
  .howto ol{ margin:14px 0 0; padding-left:22px; line-height:1.7; color:var(--ink); font-size:14px; }
  .howto ol li{ margin-bottom:6px; }
  .howto code{ background:#eef2f0; padding:1px 5px; border-radius:4px; font-size:12.5px; }
  .howto a{ color:var(--accent); }
  .howto-block{
    margin-top:18px; padding:14px 16px; background:#f9faf8;
    border:1px solid var(--line); border-radius:8px;
  }
  .howto-block h3{ margin:0 0 6px; font-size:14px; color:var(--accent); }
  .howto-block p{ margin:0 0 8px; font-size:13.5px; color:var(--ink); }
  .howto-block ol{ margin:6px 0 0; font-size:13.5px; }
  .retry-btn{ padding:3px 10px; font-size:12px; margin-left:6px; }
  main{ max-width:920px; margin:0 auto; padding:24px clamp(16px,4vw,48px) 64px; }
  .step{
    background:var(--panel); border:1px solid var(--line); border-radius:10px;
    padding:22px clamp(16px,3vw,28px); margin-bottom:20px;
  }
  .step h2{
    display:flex; align-items:center; gap:10px;
    font-size:16px; margin:0 0 14px;
  }
  .step h2 .num{
    width:26px; height:26px; border-radius:50%; background:var(--accent); color:var(--accent-ink);
    display:flex; align-items:center; justify-content:center; font-size:13px; font-weight:600; flex-shrink:0;
  }
  .hint{ color:var(--muted); font-size:13px; margin:0 0 12px; }
  label{ display:block; font-size:13px; color:var(--muted); margin-bottom:4px; }
  input[type=text], input[type=password], input[type=number], textarea{
    width:100%; padding:9px 10px; border:1px solid var(--line); border-radius:6px;
    font-size:14px; font-family:inherit; background:#fdfdfc; color:var(--ink);
  }
  textarea{ resize:vertical; min-height:120px; }
  .row{ display:flex; gap:10px; flex-wrap:wrap; align-items:end; margin-bottom:12px; }
  .row > div{ flex:1; min-width:220px; }
  button{
    background:var(--accent); color:var(--accent-ink); border:none; border-radius:6px;
    padding:9px 16px; font-size:14px; cursor:pointer; font-weight:600;
  }
  button.secondary{ background:transparent; color:var(--accent); border:1px solid var(--accent); }
  button:disabled{ opacity:.5; cursor:not-allowed; }
  button + button{ margin-left:8px; }
  table{ width:100%; border-collapse:collapse; margin-top:10px; font-size:14px; }
  th, td{ text-align:left; padding:7px 8px; border-bottom:1px solid var(--line); }
  th{ color:var(--muted); font-weight:600; font-size:12px; text-transform:uppercase; letter-spacing:.03em; }
  td input[type=text]{ padding:6px 8px; font-size:13px; }
  .filecell{ font-family:ui-monospace,Consolas,monospace; font-size:12.5px; color:var(--ink); word-break:break-all; }
  .empty{ color:var(--muted); font-size:14px; padding:10px 0; }
  .toolbar{ display:flex; justify-content:space-between; align-items:center; margin-top:12px; flex-wrap:wrap; gap:8px; }
  .status-badge{ font-size:12px; padding:2px 8px; border-radius:999px; font-weight:600; }
  .status-ok{ background:var(--ok-bg); color:var(--ok); }
  .status-error{ background:var(--err-bg); color:var(--err); }
  .status-pending{ background:#eee; color:var(--muted); }
  .progress-wrap{ background:#eee; border-radius:999px; overflow:hidden; height:8px; margin:12px 0; }
  .progress-bar{ background:var(--accent); height:100%; width:0%; transition:width .3s; }
  .msg{ font-size:13px; padding:8px 10px; border-radius:6px; margin-top:10px; }
  .msg.ok{ background:var(--ok-bg); color:var(--ok); }
  .msg.error{ background:var(--err-bg); color:var(--err); }
  footer{ text-align:center; color:var(--muted); font-size:12px; padding:20px; }
</style>
</head>
<body>
<header>
  <div class="brand">
    <h1>Enviador de Archivos por Mail</h1>
    <p>Cada archivo de una carpeta se manda a un mail distinto, con el mismo texto.</p>
  </div>
  <nav>
    <button class="secondary" onclick="downloadTemplate()">📄 Descargar plantilla</button>
  </nav>
</header>
<main>

  <details class="step howto" id="howto">
    <summary>
      <span class="num">?</span> Cómo se usa
      <span class="arrow">▼</span>
    </summary>
    <ol>
      <li>Poné en una carpeta todos los archivos que querés enviar (uno por destinatario).</li>
      <li>En el <strong>paso 1</strong>, elegí esa carpeta y clic en "Buscar archivos". Completá el mail de destino de cada fila.</li>
      <li>(Opcional) Con <strong>Descargar plantilla</strong> (arriba a la derecha) bajás un CSV con todos los archivos. Podés cargar los mails en Excel, guardarlo como <code>lista_envio.csv</code> dentro de la misma carpeta y la próxima vez van a aparecer precargados.</li>
      <li>En el <strong>paso 2</strong>, escribí el asunto y el mensaje. Podés usar variables como <code>{archivo}</code> o cualquier columna extra que agregues.</li>
      <li>En el <strong>paso 3</strong>, poné tu Gmail y la <strong>contraseña de aplicación</strong> (mirá abajo cómo generarla). Probá conexión antes de enviar.</li>
      <li>Apretá "Enviar todos los mails". Si alguno falla, vas a poder tocar <strong>Reintentar</strong> solo en ese mail sin volver a mandar el resto.</li>
    </ol>

    <div class="howto-block">
      <h3>Cómo generar la contraseña de aplicación de Gmail</h3>
      <p>No sirve tu contraseña normal — Gmail exige una "contraseña de aplicación" de 16 letras que se usa solo para esta app.</p>
      <ol>
        <li>Entrá a <a href="https://myaccount.google.com/security" target="_blank" rel="noopener">myaccount.google.com/security</a> con la cuenta desde la que vas a enviar.</li>
        <li>Activá la <strong>Verificación en 2 pasos</strong> si todavía no la tenés (es requisito para poder crear contraseñas de aplicación).</li>
        <li>Andá a <a href="https://myaccount.google.com/apppasswords" target="_blank" rel="noopener">myaccount.google.com/apppasswords</a>. Ponele un nombre (ej: "Enviador de mails") y clic en <strong>Crear</strong>.</li>
        <li>Google te muestra 16 letras separadas en bloques (ej: <code>abcd efgh ijkl mnop</code>). Copialas y pegalas en el campo "Contraseña de aplicación" acá arriba. Los espacios no importan.</li>
        <li>Marcá <strong>"Recordar contraseña en esta computadora"</strong> para no tener que volver a copiarla la próxima vez.</li>
      </ol>
      <p class="hint" style="margin-top:8px;">Si no ves la opción "Contraseñas de aplicación", es porque falta activar Verificación en 2 pasos.</p>
    </div>

    <div class="howto-block">
      <h3>Para que los mails aparezcan en "Enviados" de Gmail</h3>
      <p>Cuando esta app manda los mails, sube una copia a la carpeta <strong>Enviados</strong> de tu Gmail vía IMAP. Para que eso funcione, tenés que tener IMAP activado (viene apagado por defecto en algunas cuentas).</p>
      <ol>
        <li>Entrá a Gmail desde el navegador (gmail.com).</li>
        <li>Clic en el engranaje ⚙ arriba a la derecha → <strong>Ver toda la configuración</strong>.</li>
        <li>Pestaña <strong>Reenvío y correo POP/IMAP</strong>.</li>
        <li>En la sección "Acceso IMAP", marcá <strong>Habilitar IMAP</strong>.</li>
        <li>Bajá al final y clic en <strong>Guardar cambios</strong>.</li>
      </ol>
      <p class="hint" style="margin-top:8px;">Si IMAP está apagado, los mails se van a enviar igual pero <strong>no</strong> van a aparecer en tu carpeta Enviados. Los mails mandados antes de activar IMAP no se pueden recuperar retroactivamente.</p>
    </div>
  </details>

  <section class="step">
    <h2><span class="num">1</span> Carpeta y destinatarios</h2>
    <p class="hint">Clic en "Elegir carpeta..." para abrir el explorador, o pegá la ruta a mano.</p>
    <div class="row">
      <div>
        <label for="folder">Carpeta con los archivos</label>
        <input type="text" id="folder" placeholder="Ej: /Users/vos/Documentos/Archivos">
      </div>
      <div style="flex:0 0 auto;">
        <button class="secondary" onclick="pickFolder()">Elegir carpeta...</button>
        <button onclick="listFiles()">Buscar archivos</button>
      </div>
    </div>
    <div id="filesArea"><p class="empty">Todavía no buscaste ninguna carpeta.</p></div>
    <div class="toolbar" id="filesToolbar" style="display:none;">
      <span id="fileCount" class="hint" style="margin:0;"></span>
      <div>
        <button class="secondary" onclick="addColumn()">+ Agregar columna (ej: nombre, empresa)</button>
        <button class="secondary" onclick="saveMapping()">Guardar lista</button>
      </div>
    </div>
    <p class="hint" id="csvHint" style="display:none; margin-top:8px;">
      Consejo: podés abrir la plantilla en Excel, completar los mails, guardarla como
      <code>lista_envio.csv</code> dentro de la carpeta, y la próxima vez que hagas
      "Buscar archivos" van a aparecer todos precargados.
    </p>
    <div id="mappingMsg"></div>
  </section>

  <section class="step">
    <h2><span class="num">2</span> Mensaje</h2>
    <label for="subject">Asunto</label>
    <input type="text" id="subject" value="Envío de archivo" style="margin-bottom:12px;">
    <label for="body">Cuerpo del mensaje</label>
    <p class="hint">
      Variables disponibles (se reemplazan por fila): <span id="availableVars"><code>{archivo}</code></span>.
      También podés usarlas en el asunto. Agregá más columnas arriba para tener más variables.
    </p>
    <textarea id="body">Hola,

Adjunto el archivo correspondiente ({archivo}).

Saludos.</textarea>
  </section>

  <section class="step">
    <h2><span class="num">3</span> Enviar</h2>
    <div class="row">
      <div>
        <label for="gmailUser">Tu mail de Gmail</label>
        <input type="text" id="gmailUser">
      </div>
      <div>
        <label for="gmailPass">Contraseña de aplicación</label>
        <input type="password" id="gmailPass">
      </div>
      <div style="max-width:140px;">
        <label for="delay">Espera (seg.)</label>
        <input type="number" id="delay" value="3" min="0">
      </div>
    </div>
    <p class="hint">No es tu contraseña normal de Gmail — mirá "Cómo se usa" arriba para generar la "contraseña de aplicación".</p>
    <div style="margin:8px 0 14px; display:flex; align-items:center; gap:12px; flex-wrap:wrap;">
      <label style="display:flex; align-items:center; gap:6px; color:var(--ink); font-size:14px; margin:0;">
        <input type="checkbox" id="remember" checked>
        Recordar contraseña en esta computadora
      </label>
      <button class="secondary" id="forgetBtn" onclick="forgetPassword()" style="display:none; padding:4px 10px; font-size:12px;">Olvidar contraseña guardada</button>
    </div>
    <button class="secondary" onclick="testConnection()">Probar conexión</button>
    <button id="sendBtn" onclick="confirmSend()">Enviar todos los mails</button>
    <div id="sendMsg"></div>
    <div id="progressWrap" class="progress-wrap" style="display:none;"><div id="progressBar" class="progress-bar"></div></div>
    <table id="resultsTable" style="display:none;">
      <thead><tr><th>Archivo</th><th>Mail</th><th>Estado</th></tr></thead>
      <tbody id="resultsBody"></tbody>
    </table>
  </section>

</main>
<footer>Corre localmente en tu computadora — nada se envía a ningún otro servidor salvo Gmail.</footer>

<script>
let currentFiles = [];
let extraCols = [];

function updateAvailableVars(){
  const span = document.getElementById('availableVars');
  if(!span) return;
  const all = ['archivo'].concat(extraCols);
  span.innerHTML = all.map(c => '<code>{' + c + '}</code>').join(' ');
}

function addColumn(){
  if(currentFiles.length === 0){ alert('Primero buscá una carpeta con archivos.'); return; }
  const name = prompt('Nombre de la columna nueva (ej: nombre, empresa, numero).\\nSin espacios ni acentos, solo letras y números.');
  if(!name) return;
  const clean = name.trim().toLowerCase().replace(/[^a-z0-9_]/g, '');
  if(!clean){ alert('Nombre no válido.'); return; }
  if(['archivo','mail'].includes(clean) || extraCols.includes(clean)){ alert('Esa columna ya existe.'); return; }
  extraCols.push(clean);
  currentFiles.forEach(r => { if(!(clean in r)) r[clean] = ''; });
  renderFiles();
  updateAvailableVars();
}

function removeColumn(name){
  if(!confirm('¿Eliminar la columna "' + name + '"?')) return;
  extraCols = extraCols.filter(c => c !== name);
  currentFiles.forEach(r => { delete r[name]; });
  renderFiles();
  updateAvailableVars();
}

async function loadSavedCreds(){
  try{
    const res = await fetch('/api/saved_creds');
    const data = await res.json();
    if(data.gmail_user) document.getElementById('gmailUser').value = data.gmail_user;
    if(data.gmail_pass){
      document.getElementById('gmailPass').value = data.gmail_pass;
      document.getElementById('forgetBtn').style.display = 'inline-block';
    }
    if(!data.keyring_available){
      document.getElementById('remember').checked = false;
      document.getElementById('remember').disabled = true;
      document.getElementById('remember').parentElement.title = 'No se pudo instalar el componente para recordar la contraseña.';
    }
  }catch(e){}
}
window.addEventListener('DOMContentLoaded', loadSavedCreds);

async function forgetPassword(){
  const gmailUser = document.getElementById('gmailUser').value.trim();
  if(!gmailUser) return;
  if(!confirm('¿Borrar la contraseña guardada en esta computadora?')) return;
  await fetch('/api/forget_password', {
    method:'POST', headers:{'Content-Type':'application/json'},
    body: JSON.stringify({gmail_user: gmailUser})
  });
  document.getElementById('gmailPass').value = '';
  document.getElementById('forgetBtn').style.display = 'none';
  document.getElementById('sendMsg').innerHTML = '<div class="msg ok">Contraseña olvidada.</div>';
}

async function pickFolder(){
  try{
    const res = await fetch('/api/pick_folder');
    const data = await res.json();
    if(data.folder){
      document.getElementById('folder').value = data.folder;
      listFiles();
    }
  }catch(e){
    alert('No se pudo abrir el explorador de carpetas.');
  }
}

async function listFiles(){
  const folder = document.getElementById('folder').value.trim();
  const area = document.getElementById('filesArea');
  const msg = document.getElementById('mappingMsg');
  msg.innerHTML = '';
  if(!folder){ alert('Escribí una carpeta primero.'); return; }
  area.innerHTML = '<p class="empty">Buscando...</p>';
  try{
    const res = await fetch('/api/list_folder?folder=' + encodeURIComponent(folder));
    const data = await res.json();
    if(!res.ok){ area.innerHTML = '<p class="empty">' + data.error + '</p>'; document.getElementById('filesToolbar').style.display='none'; return; }
    currentFiles = data.files;
    extraCols = data.extra_cols || [];
    renderFiles();
    updateAvailableVars();
  }catch(e){
    area.innerHTML = '<p class="empty">Error al conectar con el servidor local.</p>';
  }
}

function renderFiles(){
  const area = document.getElementById('filesArea');
  const toolbar = document.getElementById('filesToolbar');
  if(currentFiles.length === 0){
    area.innerHTML = '<p class="empty">No se encontraron archivos (.xlsx, .xls, .pdf, .csv, .docx, .doc) en esa carpeta.</p>';
    toolbar.style.display = 'none';
    return;
  }
  let html = '<table><thead><tr><th>Archivo</th><th>Mail de destino</th>';
  extraCols.forEach(col => {
    html += `<th>${escapeHtml(col)} <a href="#" onclick="removeColumn('${escapeHtml(col)}');return false;" style="color:var(--muted); text-decoration:none; margin-left:4px;" title="Eliminar columna">✕</a></th>`;
  });
  html += '</tr></thead><tbody>';
  currentFiles.forEach((row, i) => {
    html += `<tr><td class="filecell">${escapeHtml(row.archivo)}</td>`
      + `<td><input type="text" data-i="${i}" data-col="mail" class="cellInput" value="${escapeHtml(row.mail || '')}" placeholder="nombre@mail.com"></td>`;
    extraCols.forEach(col => {
      html += `<td><input type="text" data-i="${i}" data-col="${escapeHtml(col)}" class="cellInput" value="${escapeHtml(row[col] || '')}" placeholder="${escapeHtml(col)}"></td>`;
    });
    html += '</tr>';
  });
  html += '</tbody></table>';
  area.innerHTML = html;
  toolbar.style.display = 'flex';
  document.getElementById('csvHint').style.display = 'block';
  document.getElementById('fileCount').textContent = currentFiles.length + ' archivo(s) encontrado(s)';
  document.querySelectorAll('.cellInput').forEach(inp => {
    inp.addEventListener('input', e => {
      currentFiles[e.target.dataset.i][e.target.dataset.col] = e.target.value;
    });
  });
}

function escapeHtml(s){
  return (s || '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
}

function downloadTemplate(){
  if(currentFiles.length === 0){ alert('Primero buscá una carpeta con archivos.'); return; }
  const cols = ['archivo','mail'].concat(extraCols);
  const rows = [cols].concat(currentFiles.map(r => cols.map(c => r[c] || '')));
  const csv = rows.map(r => r.map(c => {
    const s = String(c);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g,'""') + '"' : s;
  }).join(',')).join('\r\n');
  const blob = new Blob(['﻿' + csv], {type: 'text/csv;charset=utf-8'});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'lista_envio.csv';
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
}

async function saveMapping(){
  const folder = document.getElementById('folder').value.trim();
  const msg = document.getElementById('mappingMsg');
  try{
    const res = await fetch('/api/save_mapping', {
      method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({folder, rows: currentFiles, extra_cols: extraCols})
    });
    const data = await res.json();
    msg.innerHTML = res.ok
      ? '<div class="msg ok">Lista guardada. La próxima vez que busques esta carpeta va a aparecer precargada (y siempre la podés editar antes de enviar).</div>'
      : '<div class="msg error">' + data.error + '</div>';
  }catch(e){
    msg.innerHTML = '<div class="msg error">No se pudo guardar la lista.</div>';
  }
}

async function testConnection(){
  const gmailUser = document.getElementById('gmailUser').value.trim();
  const gmailPass = document.getElementById('gmailPass').value.trim();
  const msg = document.getElementById('sendMsg');
  if(!gmailUser || !gmailPass){ alert('Completá tu mail de Gmail y la contraseña de aplicación.'); return; }
  msg.innerHTML = '<div class="msg">Probando conexión...</div>';
  try{
    const res = await fetch('/api/test_connection', {
      method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({gmail_user: gmailUser, gmail_pass: gmailPass, remember: document.getElementById('remember').checked})
    });
    const data = await res.json();
    msg.innerHTML = res.ok
      ? '<div class="msg ok">Conexión exitosa. Ya podés enviar los mails.</div>'
      : '<div class="msg error">' + data.error + '</div>';
  }catch(e){
    msg.innerHTML = '<div class="msg error">No se pudo conectar con el servidor local.</div>';
  }
}

function confirmSend(){
  if(currentFiles.length === 0){ alert('Primero buscá una carpeta con archivos.'); return; }
  const missing = currentFiles.filter(r => !r.mail || !r.mail.trim());
  if(missing.length){ alert('Falta completar el mail de: ' + missing.map(r=>r.archivo).join(', ')); return; }
  if(confirm('Se van a enviar ' + currentFiles.length + ' mails, uno por archivo. ¿Confirmás?')){
    startSend();
  }
}

function renderStatusCell(item){
  if(item.estado === 'ok'){
    return '<span class="status-badge status-ok">Enviado</span>';
  }
  const archivo = escapeHtml(item.archivo);
  const detalle = item.detalle ? ` title="${escapeHtml(item.detalle)}"` : '';
  return `<span class="status-badge status-error"${detalle}>Error</span>`
    + ` <button class="secondary retry-btn" onclick="retryOne('${archivo}', this)">Reintentar</button>`;
}

async function retryOne(archivo, btn){
  const row = currentFiles.find(r => r.archivo === archivo);
  if(!row){ alert('No encontré la fila para ' + archivo); return; }
  const folder = document.getElementById('folder').value.trim();
  const subject = document.getElementById('subject').value;
  const body = document.getElementById('body').value;
  const gmailUser = document.getElementById('gmailUser').value.trim();
  const gmailPass = document.getElementById('gmailPass').value.trim();
  if(!gmailUser || !gmailPass){ alert('Completá tu Gmail y contraseña de aplicación.'); return; }

  const tr = btn.closest('tr');
  const cell = tr.querySelector('.statusCell');
  const original = cell.innerHTML;
  btn.disabled = true;
  cell.innerHTML = '<span class="status-badge status-pending">Reintentando...</span>';

  try{
    const res = await fetch('/api/retry_one', {
      method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({folder, row, subject, body, gmail_user: gmailUser, gmail_pass: gmailPass})
    });
    const data = await res.json();
    if(res.ok){
      cell.innerHTML = renderStatusCell({estado:'ok', archivo, mail: row.mail});
    } else {
      cell.innerHTML = renderStatusCell({estado:'error', archivo, mail: row.mail, detalle: data.error});
    }
  }catch(e){
    cell.innerHTML = original;
    alert('No se pudo reintentar: ' + e);
  }
}

async function startSend(){
  const folder = document.getElementById('folder').value.trim();
  const subject = document.getElementById('subject').value;
  const body = document.getElementById('body').value;
  const gmailUser = document.getElementById('gmailUser').value.trim();
  const gmailPass = document.getElementById('gmailPass').value.trim();
  const delay = parseFloat(document.getElementById('delay').value || '0');
  const sendBtn = document.getElementById('sendBtn');
  const msg = document.getElementById('sendMsg');
  const progressWrap = document.getElementById('progressWrap');
  const progressBar = document.getElementById('progressBar');
  const table = document.getElementById('resultsTable');
  const tbody = document.getElementById('resultsBody');

  sendBtn.disabled = true;
  msg.innerHTML = '<div class="msg">Enviando... no cierres esta ventana.</div>';
  progressWrap.style.display = 'block';
  progressBar.style.width = '0%';
  table.style.display = 'table';
  tbody.innerHTML = '';

  let res, data;
  try{
    res = await fetch('/api/send', {
      method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({folder, rows: currentFiles, extra_cols: extraCols, subject, body,
                             gmail_user: gmailUser, gmail_pass: gmailPass, delay,
                             remember: document.getElementById('remember').checked})
    });
    data = await res.json();
  }catch(e){
    msg.innerHTML = '<div class="msg error">No se pudo iniciar el envío.</div>';
    sendBtn.disabled = false;
    return;
  }
  if(!res.ok){
    msg.innerHTML = '<div class="msg error">' + data.error + '</div>';
    sendBtn.disabled = false;
    return;
  }

  const jobId = data.job_id;
  const seen = {};
  const poll = setInterval(async () => {
    const r = await fetch('/api/send_status?job_id=' + jobId);
    const job = await r.json();
    progressBar.style.width = Math.round((job.done / job.total) * 100) + '%';
    job.results.forEach(item => {
      const key = item.archivo;
      if(seen[key]) return;
      seen[key] = true;
      const tr = document.createElement('tr');
      tr.dataset.archivo = item.archivo;
      tr.innerHTML = `<td class="filecell">${escapeHtml(item.archivo)}</td><td>${escapeHtml(item.mail)}</td><td class="statusCell">${renderStatusCell(item)}</td>`;
      tbody.appendChild(tr);
    });
    if(job.finished){
      clearInterval(poll);
      sendBtn.disabled = false;
      if(job.auth_error){
        msg.innerHTML = '<div class="msg error">Gmail rechazó el usuario o la contraseña. Revisá la contraseña de aplicación (mirá "Cómo se usa" arriba).</div>';
      } else if(job.fatal_error){
        msg.innerHTML = '<div class="msg error">Error de conexión: ' + job.fatal_error + '</div>';
      } else {
        const ok = job.results.filter(r => r.estado === 'ok').length;
        const err = job.results.length - ok;
        msg.innerHTML = `<div class="msg ${err ? 'error' : 'ok'}">Terminado. Enviados: ${ok}. Fallidos: ${err}.</div>`;
      }
    }
  }, 800);
}
</script>
</body>
</html>
"""


class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # silenciar el log de consola para no confundir al usuario

    def _send_json(self, status, payload):
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self):
        length = int(self.headers.get("Content-Length", 0))
        raw = self.rfile.read(length) if length else b"{}"
        return json.loads(raw.decode("utf-8"))

    def do_GET(self):
        if self.path == "/" or self.path == "/index.html":
            body = PAGE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
            return

        if self.path == "/favicon.png" or self.path == "/favicon.ico":
            try:
                with open(_resource_path("paper-plane.png"), "rb") as f:
                    data = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "image/png")
                self.send_header("Content-Length", str(len(data)))
                self.send_header("Cache-Control", "public, max-age=86400")
                self.end_headers()
                self.wfile.write(data)
            except Exception:
                self.send_response(404)
                self.end_headers()
            return

        if self.path == "/api/pick_folder":
            folder = pick_folder_native()
            self._send_json(200, {"folder": folder})
            return

        if self.path == "/api/saved_creds":
            user = load_saved_gmail_user()
            password = load_gmail_password(user) if user else ""
            self._send_json(200, {
                "gmail_user": user,
                "gmail_pass": password,
                "keyring_available": HAS_KEYRING,
            })
            return

        if self.path.startswith("/api/list_folder"):
            from urllib.parse import urlparse, parse_qs
            qs = parse_qs(urlparse(self.path).query)
            folder = qs.get("folder", [""])[0]
            try:
                data = list_folder_files(folder)
                self._send_json(200, {"files": data["rows"], "extra_cols": data["extra_cols"]})
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return

        if self.path.startswith("/api/send_status"):
            from urllib.parse import urlparse, parse_qs
            qs = parse_qs(urlparse(self.path).query)
            job_id = qs.get("job_id", [""])[0]
            with JOBS_LOCK:
                job = JOBS.get(job_id)
                if not job:
                    self._send_json(404, {"error": "Trabajo no encontrado"})
                    return
                payload = {
                    "done": job["done"], "total": job["total"],
                    "results": list(job["results"]), "finished": job["finished"],
                    "auth_error": job.get("auth_error", False),
                    "fatal_error": job.get("fatal_error"),
                }
            self._send_json(200, payload)
            return

        self._send_json(404, {"error": "No encontrado"})

    def do_POST(self):
        if self.path == "/api/save_mapping":
            try:
                data = self._read_json()
                save_mapping(data["folder"], data["rows"], data.get("extra_cols", []))
                self._send_json(200, {"ok": True})
            except Exception as e:
                self._send_json(400, {"error": f"No se pudo guardar: {e}"})
            return

        if self.path == "/api/forget_password":
            try:
                data = self._read_json()
                forget_gmail_password(data.get("gmail_user", ""))
                self._send_json(200, {"ok": True})
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return

        if self.path == "/api/test_connection":
            try:
                data = self._read_json()
                context = ssl.create_default_context()
                with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as smtp:
                    smtp.login(data["gmail_user"], data["gmail_pass"])
                save_gmail_user(data["gmail_user"])
                if data.get("remember"):
                    save_gmail_password(data["gmail_user"], data["gmail_pass"])
                self._send_json(200, {"ok": True})
            except smtplib.SMTPAuthenticationError:
                self._send_json(400, {"error": "Gmail rechazó el usuario o la contraseña. Revisá la contraseña de aplicación."})
            except Exception as e:
                self._send_json(400, {"error": f"No se pudo conectar: {e}"})
            return

        if self.path == "/api/retry_one":
            try:
                data = self._read_json()
                folder = data["folder"]
                row = data["row"]
                subject = (data.get("subject") or "Envío de archivo").strip()
                body = data.get("body") or ""
                gmail_user = data["gmail_user"].strip()
                gmail_pass = data["gmail_pass"].strip()
                fname = row.get("archivo", "")
                mail = (row.get("mail") or "").strip()
                if not EMAIL_REGEX.match(mail):
                    self._send_json(400, {"error": f"El mail para '{fname}' no es válido."})
                    return
                filepath = os.path.join(folder, fname)
                if not os.path.isfile(filepath):
                    self._send_json(400, {"error": f"No se encontró el archivo: {fname}"})
                    return

                context = ssl.create_default_context()
                imap = None
                sent_folder = None
                try:
                    imap = imaplib.IMAP4_SSL("imap.gmail.com", 993, ssl_context=context)
                    imap.login(gmail_user, gmail_pass)
                    sent_folder = _find_sent_folder(imap)
                except Exception:
                    imap = None

                try:
                    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as smtp:
                        smtp.login(gmail_user, gmail_pass)
                        msg = send_one(smtp, gmail_user, mail, filepath, subject, body, row)
                    save_to_sent(imap, sent_folder, msg)
                finally:
                    if imap is not None:
                        try:
                            imap.logout()
                        except Exception:
                            pass

                self._send_json(200, {"ok": True})
            except smtplib.SMTPAuthenticationError:
                self._send_json(400, {"error": "Gmail rechazó el usuario o la contraseña."})
            except Exception as e:
                self._send_json(400, {"error": str(e)})
            return

        if self.path == "/api/send":
            try:
                data = self._read_json()
                folder = data["folder"]
                rows = data["rows"]
                subject = (data.get("subject") or "Envío de archivo").strip()
                body = data.get("body") or ""
                gmail_user = data["gmail_user"].strip()
                gmail_pass = data["gmail_pass"].strip()
                delay = float(data.get("delay", 3) or 0)
                remember = bool(data.get("remember"))
                extra_cols = data.get("extra_cols", [])

                if not rows:
                    self._send_json(400, {"error": "No hay archivos para enviar."})
                    return
                for r in rows:
                    if not EMAIL_REGEX.match((r.get("mail") or "").strip()):
                        self._send_json(400, {"error": f"El mail para '{r['archivo']}' no es válido."})
                        return

                job_id = str(uuid.uuid4())
                with JOBS_LOCK:
                    JOBS[job_id] = {"total": len(rows), "done": 0, "results": [], "finished": False}

                thread = threading.Thread(
                    target=run_send_job,
                    args=(job_id, folder, rows, extra_cols, subject, body, gmail_user, gmail_pass, delay, remember),
                    daemon=True
                )
                thread.start()
                self._send_json(200, {"job_id": job_id})
            except Exception as e:
                self._send_json(400, {"error": f"No se pudo iniciar el envío: {e}"})
            return

        self._send_json(404, {"error": "No encontrado"})


def _setup_logging_if_frozen():
    """Cuando corre como .exe empaquetado sin consola, redirige stdout/stderr a un log."""
    if getattr(sys, "frozen", False):
        exe_dir = os.path.dirname(sys.executable)
        log_path = os.path.join(exe_dir, "enviador_mails.log")
        try:
            f = open(log_path, "a", buffering=1, encoding="utf-8")
            sys.stdout = f
            sys.stderr = f
        except Exception:
            pass


def main():
    _setup_logging_if_frozen()
    try:
        server = ThreadingHTTPServer((HOST, PORT), Handler)
    except OSError as e:
        # Puerto ocupado: probablemente ya hay otra copia corriendo — abrir el navegador y salir.
        try:
            webbrowser.open(f"http://{HOST}:{PORT}/")
        except Exception:
            pass
        print(f"El puerto {PORT} está ocupado ({e}). Abriendo la app existente.")
        return
    url = f"http://{HOST}:{PORT}/"
    print(f"Enviador de Archivos por Mail corriendo en {url}")
    threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
