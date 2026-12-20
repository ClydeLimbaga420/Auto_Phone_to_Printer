from flask import Flask, request, render_template_string, redirect, url_for, flash, send_from_directory
from werkzeug.utils import secure_filename
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Emu, Inches
from PIL import Image as PILImage
import json, os, subprocess, socket, threading, time, uuid
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = APP_DIR / "print_queue"
UPLOAD_DIR.mkdir(exist_ok=True)

# SumatraPDF handles these well (including paper size/copies settings).
SUMATRA_EXTS = {"pdf", "xps", "djvu", "cbz", "cbr", "epub", "mobi", "chm"}
# Other common formats are printed via the Windows default app for that file type.
OTHER_EXTS = {
    "doc", "docx", "rtf", "odt", "txt", "csv",
    "xls", "xlsx", "ods",
    "ppt", "pptx", "odp",
    "jpg", "jpeg", "png", "bmp", "gif", "tif", "tiff", "webp",
}
ALLOWED = SUMATRA_EXTS | OTHER_EXTS

SUMATRA = Path(r"C:\Users\admin\AppData\Local\SumatraPDF\SumatraPDF.exe")  # Optional: put portable SumatraPDF.exe here
PRINTER_NAME = "EPSON L6490 Series"  # Leave blank to use Windows default printer
app = Flask(__name__)
app.secret_key = "change-this-local-shop-key"

ACCEPT = ",".join("." + ext for ext in sorted(ALLOWED))

PAGE = """
<!doctype html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">
<title>iPRINT iCARE - Print Upload</title>
<style>
body{font-family:Arial,sans-serif;background:#f4f6f8;margin:0;padding:20px;color:#222}
main{max-width:560px;margin:20px auto;background:white;padding:24px;border-radius:14px;box-shadow:0 3px 14px #0001}
.brand{display:flex;align-items:center;gap:12px;margin-bottom:18px}
.brand img{width:48px;height:48px;object-fit:contain;border-radius:8px;flex:0 0 auto}
.brand h1{color:#1769aa;font-size:28px;margin:0;line-height:1.1}
.brand p{margin:4px 0 0;color:#555;font-size:14px}
label{display:block;margin:16px 0 7px;font-weight:bold}
input,select,button{width:100%;box-sizing:border-box;padding:12px;border:1px solid #ccc;border-radius:8px;font-size:16px}
button{background:#1769aa;color:white;border:0;margin-top:20px;font-weight:bold;cursor:pointer}
button:hover{background:#145d96}
.note{font-size:13px;color:#555}.msg{background:#e5f6e8;padding:10px;border-radius:8px}
details{margin-top:16px;border:1px solid #e3e7eb;border-radius:10px;padding:10px 12px;background:#fafbfc}
summary{cursor:pointer;font-weight:bold;color:#1769aa}
.grid{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:10px}
.grid .full{grid-column:1 / -1}
.grid label{margin:0 0 5px;font-size:14px}
.grid input,.grid select{padding:10px;font-size:14px}
.checkrow{display:flex;align-items:flex-start;gap:10px;margin-top:16px;background:#f0f7fc;border:1px solid #cfe3f3;border-radius:10px;padding:12px}
.checkrow input{width:20px;height:20px;margin:2px 0 0;flex:0 0 auto;padding:0}
.checkrow label{margin:0;font-weight:bold;font-size:15px}
.checkrow .hint{display:block;font-weight:normal;color:#555;font-size:13px;margin-top:3px}
.pending{margin:18px 0;padding:14px;border:2px solid #f0b429;background:#fffaf0;border-radius:12px}
.pending h2{font-size:18px;color:#8a3b00;margin:0 0 6px}
.pending-row{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:10px 0;border-top:1px solid #f3d9a8}
.pending-row:first-of-type{border-top:0}
.pending-info{flex:1 1 190px;min-width:0}
.pending-info strong{display:block;overflow-wrap:anywhere}
.pending-row form{flex:0 0 auto;margin:0}
.pending-row button.small{width:auto;margin:0;padding:8px 10px;font-size:13px}
.pending-row button.gray{background:#6b7280}
.pending-row button.red{background:#b91c1c}
@media (max-width:520px){.grid{grid-template-columns:1fr}}
</style></head><body><main>
<div class="brand">
  {% if logo_url %}<img src="{{ logo_url }}" alt="iPRINT iCARE logo">{% endif %}
  <div>
    <h1>iPRINT iCARE</h1>
    <p>Upload your document for printing.</p>
  </div>
</div>
{% with messages = get_flashed_messages() %}{% if messages %}{% for m in messages %}<p class="msg">{{m}}</p>{% endfor %}{% endif %}{% endwith %}

{% if pending %}
<section class="pending">
  <h2>Files waiting after editing</h2>
  <p class="note" style="margin:0 0 8px">Open in Word, edit, save, then press Print. These files are not printed until you confirm.</p>
  {% for item in pending %}
  <div class="pending-row">
    <div class="pending-info">
      <strong>{{ item.meta.original_name }}</strong>
      <span class="note">{{ item.meta.paper }} &bull; {{ item.meta.copies }} copy/copies{% if item.meta.print_type == 'word_image' %} &bull; image in Word doc{% endif %}</span>
    </div>
    <form method="post" action="{{ url_for('pending_open', token=item.token) }}"><button class="small gray" type="submit">Open again</button></form>
    <form method="post" action="{{ url_for('pending_print', token=item.token) }}"><button class="small" type="submit">Print</button></form>
    <form method="post" action="{{ url_for('pending_delete', token=item.token) }}" onsubmit="return confirm('Delete this pending file?')"><button class="small red" type="submit">Delete</button></form>
  </div>
  {% endfor %}
</section>
{% endif %}

<form method="post" enctype="multipart/form-data">
<label>Document file</label><input type="file" name="file" accept="{{ accept }}" required>
<label>Number of copies</label><select name="copies"><option>1</option><option>2</option><option>3</option><option>4</option><option>5</option></select>
<label>Paper size</label><select name="paper"><option value="A4">A4</option><option value="Letter">Letter</option><option value="Legal">Legal</option></select>

<div class="checkrow">
  <input type="checkbox" id="edit_word" name="edit_word" value="1">
  <label for="edit_word">Open in Word on this PC before printing
    <span class="hint">Edit and save on the desktop, then press Print above. Images are placed into a Word document automatically.</span>
  </label>
</div>

<details>
  <summary>Editing options (optional)</summary>
  <div class="grid">
    <div class="full">
      <label>Image size in Word (for image uploads)</label>
      <select name="image_word_size">
        <option value="fit">Fit to page (recommended)</option>
        <option value="wide">Wide (90% of page width)</option>
        <option value="half">Half page width</option>
      </select>
    </div>
  </div>
  <p class="note" style="margin:10px 0 0">These options apply only when "Open in Word" is selected. You can still resize/crop manually in Word.</p>
</details>

<details>
  <summary>More print options (optional)</summary>
  <div class="grid">
    <div>
      <label>Pages</label>
      <select name="page_subset">
        <option value="">All pages</option>
        <option value="odd">Odd pages only</option>
        <option value="even">Even pages only</option>
      </select>
    </div>
    <div>
      <label>Color</label>
      <select name="color_mode">
        <option value="">Printer default</option>
        <option value="color">Color</option>
        <option value="monochrome">Grayscale / Black &amp; white</option>
      </select>
    </div>
    <div>
      <label>Sides</label>
      <select name="duplex">
        <option value="">Printer default</option>
        <option value="simplex">One-sided</option>
        <option value="duplexlong">Two-sided (long edge)</option>
        <option value="duplexshort">Two-sided (short edge)</option>
      </select>
    </div>
    <div>
      <label>Orientation</label>
      <select name="orientation">
        <option value="">Printer default</option>
        <option value="portrait">Portrait</option>
        <option value="landscape">Landscape</option>
      </select>
    </div>
    <div>
      <label>Paper type</label>
      <select name="paper_type">
        <option value="">Printer default</option>
        <option value="plain">Plain paper</option>
        <option value="glossy">Glossy / Photo glossy</option>
        <option value="matte">Matte</option>
        <option value="photo">Photo paper</option>
      </select>
    </div>
    <div class="full">
      <label>Page range (optional)</label>
      <input type="text" name="page_range" placeholder="e.g. 1-5,8 (leave blank for all)">
    </div>
  </div>
  <p class="note" style="margin:10px 0 0">Advanced options are applied when supported (best for PDF). Some options may be ignored for Word/images depending on the printer or app.</p>
</details>

<p class="note">Supported: PDF, Word (DOC/DOCX), Excel, PowerPoint, images, text, and more. Check with the shop attendant before submitting multiple or color copies.</p>
<button type="submit">Send to print queue</button>
</form></main></body></html>
"""


def get_lan_ip():
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
    except Exception:
        ip = "127.0.0.1"
    finally:
        s.close()
    return ip


def _ext(path):
    return Path(path).suffix.lower().lstrip(".")


IMAGE_EXTS = {"jpg", "jpeg", "png", "bmp", "gif", "tif", "tiff", "webp"}
WORD_DOC_EXTS = {"doc", "docx", "rtf", "odt", "txt", "pdf"}
PENDING_PREFIX = "EDIT_"


def _clean_options(opts):
    allowed = {
        "page_subset": {"", "odd", "even"},
        "color_mode": {"", "color", "monochrome"},
        "duplex": {"", "simplex", "duplexlong", "duplexshort"},
        "orientation": {"", "portrait", "landscape"},
        "paper_type": {"", "plain", "glossy", "matte", "photo"},
    }
    clean = {}
    for key, vals in allowed.items():
        val = (opts.get(key) or "").strip().lower()
        clean[key] = val if val in vals else ""
    page_range = (opts.get("page_range") or "").strip()
    # Allow only simple page-range characters to avoid malformed print settings.
    safe = "".join(ch for ch in page_range if ch.isdigit() or ch in ",- ").strip()
    clean["page_range"] = safe[:50]
    return clean


def print_file(path, copies, paper, options=None):
    options = _clean_options(options or {})
    ext = _ext(path)
    if ext in SUMATRA_EXTS:
        _print_with_sumatra(path, copies, paper, options)
    elif ext in IMAGE_EXTS:
        _print_image(path, copies, paper, options)
    else:
        _print_with_default_app(path, copies, options)


def _build_sumatra_settings(paper, options):
    settings = [paper]
    page_range = options.get("page_range")
    page_subset = options.get("page_subset")
    if page_range:
        settings.append(page_range)
    elif page_subset in {"odd", "even"}:
        settings.append(page_subset)
    if options.get("color_mode") in {"color", "monochrome"}:
        settings.append(options["color_mode"])
    if options.get("duplex") in {"simplex", "duplexlong", "duplexshort"}:
        settings.append(options["duplex"])
    if options.get("orientation") in {"portrait", "landscape"}:
        settings.append(options["orientation"])
    # paper_type (glossy/matte/etc.) is printer-driver specific and not a Sumatra setting.
    # Join as a single -print-settings argument; Sumatra accepts comma-separated values.
    return ",".join(s for s in settings if s)


def _print_with_sumatra(path, copies, paper, options=None):
    # SumatraPDF is the recommended print engine for PDF/document formats it supports.
    # Install it or place SumatraPDF.exe beside this script.
    options = options or {}
    exe = str(SUMATRA) if SUMATRA.exists() else "SumatraPDF.exe"
    settings = _build_sumatra_settings(paper, options)
    for _ in range(copies):
        args = [exe, "-silent", "-print-to-default", "-print-settings", settings, str(path)]
        if PRINTER_NAME:
            args[2] = "-print-to"
            args.insert(3, PRINTER_NAME)
        subprocess.Popen(args, cwd=str(APP_DIR))


def _ps_escape(s):
    # Escape single quotes for PowerShell single-quoted strings.
    return str(s).replace("'", "''")


def _run_powershell(script, env=None):
    return subprocess.run(
        ["powershell", "-NoProfile", "-Command", script],
        cwd=str(APP_DIR),
        capture_output=True,
        text=True,
        env=env,
    )


# ---------- Edit-in-Word workflow ----------

def _clean_image_size(value):
    val = (value or "").strip().lower()
    return val if val in {"fit", "wide", "half"} else "fit"


def _new_stamp():
    return time.strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:6]


def _meta_path(token):
    if not token or not token.startswith(PENDING_PREFIX) or secure_filename(token) != token:
        return None
    path = UPLOAD_DIR / f"{token}.json"
    return path if path.is_file() else None


def _load_meta(token):
    path = _meta_path(token)
    if not path:
        return None
    try:
        meta = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return meta if isinstance(meta, dict) else None


def _save_meta(token, meta):
    (UPLOAD_DIR / f"{token}.json").write_text(
        json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def _pending_items():
    items = []
    for path in sorted(UPLOAD_DIR.glob(f"{PENDING_PREFIX}*.json")):
        try:
            meta = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if not isinstance(meta, dict) or meta.get("printed"):
            continue
        items.append({"token": path.stem, "meta": meta})
    return items


def _safe_upload_name(name):
    return Path(name).name == name and secure_filename(name) == name


def _open_default_app(path):
    path_str = str(path)
    try:
        os.startfile(path_str, "open")
        return None
    except OSError:
        env = {**os.environ, "OPEN_FILE": path_str}
        proc = _run_powershell("Start-Process -FilePath $env:OPEN_FILE", env=env)
        if proc.returncode != 0:
            raise RuntimeError((proc.stderr or proc.stdout or "Could not open file.").strip())
        return None


def _open_in_word(path):
    # Open the file in Microsoft Word on this Windows PC using COM automation.
    # Falls back to the default app if Word is not installed or cannot open this type.
    env = {**os.environ, "WORD_FILE": str(path)}
    script = r"""
$ErrorActionPreference = 'Stop'
$path = $env:WORD_FILE
try {
  $word = [Runtime.InteropServices.Marshal]::GetActiveObject('Word.Application')
} catch {
  $word = New-Object -ComObject Word.Application
}
$word.Visible = $true
[void]$word.Documents.Open($path, $false, $false)
"""
    proc = _run_powershell(script, env=env)
    if proc.returncode == 0:
        return True, ""
    err = (proc.stderr or proc.stdout or "").strip()
    _open_default_app(path)
    return False, err


def _page_size_emu(paper):
    sizes = {
        "A4": (Inches(8.27), Inches(11.69)),
        "Letter": (Inches(8.5), Inches(11)),
        "Legal": (Inches(8.5), Inches(14)),
    }
    return sizes.get(paper, sizes["A4"])


def _make_word_doc_from_image(image_path, out_path, paper, options, image_size):
    # Put the image into a Word document so the attendant can resize/crop it in Word.
    doc = Document()
    section = doc.sections[0]
    page_w, page_h = _page_size_emu(paper)
    if options.get("orientation") == "landscape":
        page_w, page_h = page_h, page_w
        section.orientation = WD_ORIENT.LANDSCAPE
    else:
        section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = page_w
    section.page_height = page_h
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

    max_w = int(section.page_width - section.left_margin - section.right_margin)
    max_h = int(section.page_height - section.top_margin - section.bottom_margin)
    with PILImage.open(image_path) as im:
        img_w, img_h = im.size
    fraction = {"fit": 1.0, "wide": 0.9, "half": 0.5}.get(image_size, 1.0)
    width = int(max_w * fraction)
    height = int(width * img_h / img_w)
    if height > max_h:
        height = max_h
        width = int(height * img_w / img_h)

    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = 0
    para.add_run().add_picture(str(image_path), width=Emu(width), height=Emu(height))
    doc.save(out_path)


def _prepare_edit_file(path, paper, options, image_size):
    ext = _ext(path)
    files = [path]
    note = ""
    if ext in IMAGE_EXTS:
        docx_path = path.with_name(path.stem + "_word.docx")
        _make_word_doc_from_image(path, docx_path, paper, options, image_size)
        files.append(docx_path)
        print_path = docx_path
        print_type = "word_image"
        note = "Image was placed into a Word document for editing."
    elif ext in WORD_DOC_EXTS:
        print_path = path
        print_type = "word"
    else:
        print_path = path
        print_type = "default"
        note = "This file type may open in its default app instead of Word."
    return print_path, files, print_type, note


def _print_with_default_app(path, copies, options=None):
    # For formats like DOCX/XLSX, delegate to the Windows default app's print verb.
    # This uses the app's normal print behavior; paper size/printer selection may be limited.
    # Advanced options (odd/even, duplex, color, etc.) are not controllable here.
    _ = options
    path_str = str(path)
    last_err = None
    for _ in range(copies):
        env = {**os.environ, "PRINT_FILE": path_str, "PRINT_PRINTER": PRINTER_NAME}
        if PRINTER_NAME:
            # PrintTo lets us target a specific printer when the app supports it.
            cmd = "$ErrorActionPreference='Stop'; Start-Process -FilePath $env:PRINT_FILE -Verb PrintTo -ArgumentList $env:PRINT_PRINTER"
        else:
            cmd = "$ErrorActionPreference='Stop'; Start-Process -FilePath $env:PRINT_FILE -Verb Print"
        proc = _run_powershell(cmd, env=env)
        if proc.returncode != 0:
            last_err = (proc.stderr or proc.stdout or "").strip()
            # Fall back to shell print verb when PrintTo isn't supported by the app.
            if PRINTER_NAME:
                proc2 = _run_powershell("$ErrorActionPreference='Stop'; Start-Process -FilePath $env:PRINT_FILE -Verb Print", env=env)
                if proc2.returncode == 0:
                    continue
                last_err = (proc2.stderr or proc2.stdout or last_err).strip()
            # Last resort for default-printer case.
            if not PRINTER_NAME:
                try:
                    os.startfile(path_str, "print")
                    continue
                except OSError as e:
                    last_err = str(e)
            raise RuntimeError(last_err or "Printing failed via default app.")
    return None


def _print_image(path, copies, paper, options=None):
    # Print images via the built-in .NET printing API (no shell "print" verb association needed).
    # This works even when image file types have no Print/PrintTo verb registered.
    options = options or {}
    path_ps = _ps_escape(path)
    printer_ps = _ps_escape(PRINTER_NAME)
    paper_ps = _ps_escape(paper)
    color_mode = _ps_escape(options.get("color_mode", ""))
    orientation = _ps_escape(options.get("orientation", ""))
    paper_type = _ps_escape(options.get("paper_type", ""))
    copies_n = int(copies)
    script = rf"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$path = '{path_ps}'
$printer = '{printer_ps}'
$paper = '{paper_ps}'
$colorMode = '{color_mode}'
$orientation = '{orientation}'
$paperType = '{paper_type}'
$copies = {copies_n}
$img = [System.Drawing.Image]::FromFile($path)
$doc = New-Object System.Drawing.Printing.PrintDocument
if ($printer -ne '') {{ $doc.PrinterSettings.PrinterName = $printer }}
$doc.PrinterSettings.Copies = $copies
if ($colorMode -eq 'color') {{ $doc.DefaultPageSettings.Color = $true }}
elseif ($colorMode -eq 'monochrome') {{ $doc.DefaultPageSettings.Color = $false }}
if ($orientation -eq 'landscape') {{ $doc.DefaultPageSettings.Landscape = $true }}
elseif ($orientation -eq 'portrait') {{ $doc.DefaultPageSettings.Landscape = $false }}
foreach ($ps in $doc.PrinterSettings.PaperSizes) {{
  if ($ps.Kind.ToString() -eq $paper) {{ $doc.DefaultPageSettings.PaperSize = $ps; break }}
}}
# Best-effort paper/media type selection (driver-specific names vary).
if ($paperType -ne '') {{
  $want = switch ($paperType) {{
    'glossy' {{ 'gloss|photo' }}
    'photo'  {{ 'photo|gloss' }}
    'matte'  {{ 'matte' }}
    'plain'  {{ 'plain|normal' }}
    default  {{ '' }}
  }}
  if ($want -ne '') {{
    foreach ($ms in $doc.PrinterSettings.PaperSources) {{
      $n = $ms.SourceName.ToLower()
      if ($n -match $want) {{ $doc.DefaultPageSettings.PaperSource = $ms; break }}
    }}
  }}
}}
$doc.add_PrintPage({{
  param($sender, $e)
  $imgSize = $img.Size
  $bounds = $e.MarginBounds
  $ratio = [Math]::Min($bounds.Width / $imgSize.Width, $bounds.Height / $imgSize.Height)
  $w = [int]($imgSize.Width * $ratio)
  $h = [int]($imgSize.Height * $ratio)
  $x = $bounds.Left + [int](($bounds.Width - $w) / 2)
  $y = $bounds.Top + [int](($bounds.Height - $h) / 2)
  $e.Graphics.DrawImage($img, $x, $y, $w, $h)
  $e.HasMorePages = $false
}})
try {{ $doc.Print() }} finally {{ $doc.Dispose(); $img.Dispose() }}
"""
    proc = _run_powershell(script)
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        raise RuntimeError(err or "Image printing failed.")


@app.route("/logo.png")
def logo():
    return send_from_directory(APP_DIR, "logo.png")


@app.route("/pending/<token>/open", methods=["POST"])
def pending_open(token):
    meta = _load_meta(token)
    if not meta:
        flash("Pending file not found.")
        return redirect(url_for("upload"))
    names = meta.get("files") or []
    print_name = meta.get("print_path") or (names[0] if names else "")
    if not _safe_upload_name(print_name):
        flash("Pending file name is invalid.")
        return redirect(url_for("upload"))
    path = UPLOAD_DIR / print_name
    if not path.is_file():
        flash("Pending file is missing. It may have been deleted.")
        return redirect(url_for("upload"))
    try:
        opened_in_word, err = _open_in_word(path)
        if opened_in_word:
            flash(f"Opened in Word: {meta.get('original_name', print_name)}. Edit and save it, then press Print.")
        else:
            flash(f"Opened in the default app (Word did not open this file): {meta.get('original_name', print_name)}. Edit and save it, then press Print.")
            if err:
                print("Word open fallback:", err)
    except Exception as e:
        flash("Could not open the file for editing. Please tell the shop attendant.")
        print("Open-for-edit error:", e)
    return redirect(url_for("upload"))


@app.route("/pending/<token>/print", methods=["POST"])
def pending_print(token):
    meta = _load_meta(token)
    if not meta:
        flash("Pending file not found.")
        return redirect(url_for("upload"))
    names = meta.get("files") or []
    print_name = meta.get("print_path") or (names[0] if names else "")
    if not _safe_upload_name(print_name) or not (UPLOAD_DIR / print_name).is_file():
        flash("Pending file is missing. It may have been deleted.")
        return redirect(url_for("upload"))
    copies = max(1, min(5, int(meta.get("copies", 1))))
    paper = meta.get("paper", "A4")
    if paper not in {"A4", "Letter", "Legal"}:
        paper = "A4"
    options = _clean_options(meta.get("options") or {})
    try:
        print_file(UPLOAD_DIR / print_name, copies, paper, options)
        meta["printed"] = True
        meta["printed_at"] = time.strftime("%Y-%m-%d %H:%M:%S")
        _save_meta(token, meta)
        flash(f"Printed: {meta.get('original_name', print_name)} ({copies} copy/copies).")
    except Exception as e:
        flash("Printing failed. Please tell the shop attendant.")
        print("Pending print error:", e)
    return redirect(url_for("upload"))


@app.route("/pending/<token>/delete", methods=["POST"])
def pending_delete(token):
    meta = _load_meta(token)
    if not meta:
        flash("Pending file not found.")
        return redirect(url_for("upload"))
    removed = True
    for name in meta.get("files") or []:
        if not _safe_upload_name(name):
            removed = False
            continue
        try:
            (UPLOAD_DIR / name).unlink(missing_ok=True)
        except OSError as e:
            removed = False
            print("Delete error:", e)
    meta_path = _meta_path(token)
    if meta_path:
        try:
            meta_path.unlink(missing_ok=True)
        except OSError as e:
            removed = False
            print("Delete meta error:", e)
    flash("Pending file deleted." if removed else "Some files could not be deleted (they may be open in Word).")
    return redirect(url_for("upload"))


@app.route("/", methods=["GET", "POST"])
def upload():
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename:
            flash("Choose a file first.")
            return redirect(url_for("upload"))
        name = secure_filename(f.filename)
        ext = _ext(name)
        if not ext or ext not in ALLOWED:
            allowed_list = ", ".join(sorted(ALLOWED))
            flash(f"File type not supported. Allowed: {allowed_list}")
            return redirect(url_for("upload"))
        try:
            copies = max(1, min(5, int(request.form.get("copies", "1"))))
        except ValueError:
            copies = 1
        paper = request.form.get("paper", "A4")
        if paper not in {"A4", "Letter", "Legal"}:
            paper = "A4"
        options = _clean_options({
            "page_subset": request.form.get("page_subset", ""),
            "color_mode": request.form.get("color_mode", ""),
            "duplex": request.form.get("duplex", ""),
            "orientation": request.form.get("orientation", ""),
            "paper_type": request.form.get("paper_type", ""),
            "page_range": request.form.get("page_range", ""),
        })
        edit_word = request.form.get("edit_word") == "1"
        image_size = _clean_image_size(request.form.get("image_word_size", "fit"))
        stamp = _new_stamp()
        saved_name = f"{PENDING_PREFIX}{stamp}_{name}" if edit_word else f"{stamp}_{name}"
        path = UPLOAD_DIR / saved_name
        f.save(path)

        if edit_word:
            try:
                print_path, files, print_type, prep_note = _prepare_edit_file(
                    path, paper, options, image_size
                )
                meta = {
                    "original_name": name,
                    "files": [p.name for p in files],
                    "print_path": print_path.name,
                    "print_type": print_type,
                    "copies": copies,
                    "paper": paper,
                    "options": options,
                    "image_size": image_size,
                    "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
                    "printed": False,
                }
                _save_meta(saved_name, meta)
                opened_in_word, err = _open_in_word(print_path)
                if opened_in_word:
                    flash(f"Opened in Word: {name}. Edit and save it, then press Print in the waiting list.")
                else:
                    flash(f"Opened in the default app (Word did not open this file): {name}. Edit and save it, then press Print in the waiting list.")
                    if err:
                        print("Word open fallback:", err)
                if prep_note:
                    flash(prep_note)
            except Exception as e:
                flash("File received, but opening it for editing failed. Please tell the shop attendant.")
                print("Edit preparation error:", e)
            return redirect(url_for("upload"))

        try:
            print_file(path, copies, paper, options)
            note = ""
            if ext not in SUMATRA_EXTS:
                note = " (Printed via default app; advanced options may be limited.)"
            flash(f"Submitted: {name} ({copies} copy/copies).{note} Please wait for the shop attendant.")
        except Exception as e:
            flash("File received, but printing failed. Please tell the shop attendant.")
            print("Print error:", e)
        return redirect(url_for("upload"))
    logo_url = url_for("logo") if (APP_DIR / "logo.png").exists() else None
    return render_template_string(PAGE, accept=ACCEPT, logo_url=logo_url, pending=_pending_items())


if __name__ == "__main__":
    ip = get_lan_ip()
    print("\n iPRINT iCARE Phone-to-USB-Printer")
    print(f"On the same Wi-Fi, open this on your phone: http://{ip}:5000")
    print("Keep this window open while accepting print jobs. Ctrl+C stops the server.\n")
    app.run(host="0.0.0.0", port=5000, debug=False)
