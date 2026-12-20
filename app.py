from flask import Flask, request, render_template_string, redirect, url_for, flash
from werkzeug.utils import secure_filename
import os, subprocess, socket, threading, time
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
h1{color:#1769aa;font-size:25px} label{display:block;margin:16px 0 7px;font-weight:bold}
input,select,button{width:100%;box-sizing:border-box;padding:12px;border:1px solid #ccc;border-radius:8px;font-size:16px}
button{background:#1769aa;color:white;border:0;margin-top:20px;font-weight:bold}
.note{font-size:13px;color:#555}.msg{background:#e5f6e8;padding:10px;border-radius:8px}
</style></head><body><main>
<h1>iPRINT iCARE</h1><p>Upload your document for printing.</p>
{% with messages = get_flashed_messages() %}{% if messages %}{% for m in messages %}<p class="msg">{{m}}</p>{% endfor %}{% endif %}{% endwith %}
<form method="post" enctype="multipart/form-data">
<label>Document file</label><input type="file" name="file" accept="{{ accept }}" required>
<label>Number of copies</label><select name="copies"><option>1</option><option>2</option><option>3</option><option>4</option><option>5</option></select>
<label>Paper size</label><select name="paper"><option value="A4">A4</option><option value="Letter">Letter</option><option value="Legal">Legal</option></select>
<p class="note">Supported: PDF, Word (DOC/DOCX), Excel, PowerPoint, images, text, and more. Paper size is applied reliably for PDF files; other formats may use the default app/printer settings. Check with the shop attendant before submitting multiple or color copies.</p>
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


def print_file(path, copies, paper):
    ext = _ext(path)
    if ext in SUMATRA_EXTS:
        _print_with_sumatra(path, copies, paper)
    elif ext in IMAGE_EXTS:
        _print_image(path, copies, paper)
    else:
        _print_with_default_app(path, copies)


def _print_with_sumatra(path, copies, paper):
    # SumatraPDF is the recommended print engine for PDF/document formats it supports.
    # Install it or place SumatraPDF.exe beside this script.
    exe = str(SUMATRA) if SUMATRA.exists() else "SumatraPDF.exe"
    for _ in range(copies):
        args = [exe, "-silent", "-print-to-default", "-print-settings", paper, str(path)]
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


def _print_with_default_app(path, copies):
    # For formats like DOCX/XLSX, delegate to the Windows default app's print verb.
    # This uses the app's normal print behavior; paper size/printer selection may be limited.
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


def _print_image(path, copies, paper):
    # Print images via the built-in .NET printing API (no shell "print" verb association needed).
    # This works even when image file types have no Print/PrintTo verb registered.
    path_ps = _ps_escape(path)
    printer_ps = _ps_escape(PRINTER_NAME)
    paper_ps = _ps_escape(paper)
    copies_n = int(copies)
    script = rf"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$path = '{path_ps}'
$printer = '{printer_ps}'
$paper = '{paper_ps}'
$copies = {copies_n}
$img = [System.Drawing.Image]::FromFile($path)
$doc = New-Object System.Drawing.Printing.PrintDocument
if ($printer -ne '') {{ $doc.PrinterSettings.PrinterName = $printer }}
$doc.PrinterSettings.Copies = $copies
foreach ($ps in $doc.PrinterSettings.PaperSizes) {{
  if ($ps.Kind.ToString() -eq $paper) {{ $doc.DefaultPageSettings.PaperSize = $ps; break }}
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
        copies = max(1, min(5, int(request.form.get("copies", "1"))))
        paper = request.form.get("paper", "A4")
        if paper not in {"A4", "Letter", "Legal"}:
            paper = "A4"
        stamp = time.strftime("%Y%m%d-%H%M%S")
        path = UPLOAD_DIR / f"{stamp}_{name}"
        f.save(path)
        try:
            print_file(path, copies, paper)
            note = ""
            if ext not in SUMATRA_EXTS:
                note = " (Printed via default app; paper/printer settings may vary.)"
            flash(f"Submitted: {name} ({copies} copy/copies).{note} Please wait for the shop attendant.")
        except Exception as e:
            flash("File received, but printing failed. Please tell the shop attendant.")
            print("Print error:", e)
        return redirect(url_for("upload"))
    return render_template_string(PAGE, accept=ACCEPT)


if __name__ == "__main__":
    ip = get_lan_ip()
    print("\n iPRINT iCARE Phone-to-USB-Printer")
    print(f"On the same Wi-Fi, open this on your phone: http://{ip}:5000")
    print("Keep this window open while accepting print jobs. Ctrl+C stops the server.\n")
    app.run(host="0.0.0.0", port=5000, debug=False)
