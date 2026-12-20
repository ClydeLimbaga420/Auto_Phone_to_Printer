# iPRINT iCARE — Phone-to-USB Printer

A small local web app for a Windows PC that lets phones on the same Wi-Fi upload documents for printing to a USB-attached printer.

## What it does

- Hosts a simple upload page from a Windows desktop.
- Phones on the **same Wi-Fi network** open the page and upload a file.
- Uploaded files are briefly saved to `print_queue/`, sent to the printer, then deleted automatically.
- Supports **1–5 copies** and **A4 / Letter / Legal** paper size selection.
- Optional print options (best-effort): page range, odd/even pages, color/grayscale, one/two-sided, orientation, and paper type.
- Optional **edit-in-Word workflow**: upload with "Open in Word on this PC before printing", edit/save on the desktop, then print from the waiting list.
- **Preview before sending**: images and PDFs preview on the phone; images can be rotated and resized with a slider before upload.
- **Multiple files**: select several files at once; each file keeps its own preview, size, and rotation settings.

## Supported file types

**Best support (printed via SumatraPDF; copies & paper size controlled by the app):**
- PDF, XPS, DjVu, CBZ/CBR, EPUB, MOBI, CHM

**Also supported (printed via Windows):**
- Documents: DOC, DOCX, RTF, ODT, TXT, CSV, XLS, XLSX, ODS, PPT, PPTX, ODP
- Images: JPG, JPEG, PNG, BMP, GIF, TIF, TIFF, WEBP

### Notes on non-PDF formats

- **Images** are printed using the built-in Windows .NET printing API (no shell "Print" file association required). Copies and paper size are applied.
- **Office/other documents** are printed via the Windows default app's print command for that file type. The matching app must be installed (e.g., Microsoft Word for `.docx`, Excel for `.xlsx`) and able to print on this PC. Paper size/printer control may depend on that app's defaults.
- For best/most reliable results, use **PDF**.

## Preview, resize, and multiple files

1. Choose **one or more files** on the upload page.
2. Every selected file is shown in a clear list with its number, thumbnail/icon, name, size, and type. Tap a file row to preview/adjust it, or use its **trash icon** to remove it before sending.
3. A preview appears immediately:
   - **Images**: shown in the page. Use **Print size** (25%–100% of fit-to-page) and **Rotate** buttons to adjust before sending.
   - **PDFs**: shown in an embedded preview with an **Open preview in new tab** link. Resize controls do not apply to PDFs.
   - Other files: a message says preview is unavailable.
4. Size and rotation are saved **per file**. Copies, paper size, and the other print options are shared by all selected files.
5. The size/rotation you choose is applied when each file is printed or placed into a Word document.

## Edit in Word before printing

1. On the upload page, tick **"Open in Word on this PC before printing"**.
2. Optionally choose **Image size in Word** (images are automatically placed into a Word document).
3. The submit button changes to **"Send to Word editing"** when Word mode is selected, and the top **Print** buttons are hidden until you go back to normal upload mode.
4. Send the file. It is **not printed yet**.
5. On the Windows PC, the file opens in Microsoft Word (or the default app for unsupported types).
6. Edit/size/crop the file in Word and **save** it.
7. Back on the webpage, find each file under **"Files waiting after editing"** and press **Print** when it is ready.

Each selected file becomes its own waiting-list item. The waiting list also has **Open again**, **Print**, and **Delete** (trash icon) buttons. Print settings from the original upload are remembered.

## Software needed

### Required

| Software | Why it is needed | Download |
| --- | --- | --- |
| **Windows 10/11** | Runs the print server and connects to the USB printer | Already on the PC |
| **Python 3.10 or newer** | Runs `app.py` | https://www.python.org/downloads/ |
| **Printer + Windows driver** | Lets Windows print the uploaded files | Install from the printer manufacturer if not already installed |
| **SumatraPDF** | Prints PDF/XPS/etc. and applies paper size/copies reliably | https://www.sumatrapdfreader.org/download-free-pdf-viewer |

### Automatically installed by `setup.bat`

These are Python packages listed in `requirements.txt`; you do **not** need to download them manually:

- `Flask` — runs the webpage/upload server
- `waitress` — reliable Windows web server for phone uploads
- `Pillow` — image handling and QR/sign generation
- `python-docx` — creates/edits Word documents from uploaded images
- `qrcode` — creates Wi-Fi and webpage QR codes

### Optional software

| Software | When needed |
| --- | --- |
| **Microsoft Word** | Needed for the **"Open in Word before printing"** option and for editing DOC/DOCX files |
| **Microsoft Excel** | Needed for printing/editing XLS/XLSX files through the default app |
| **Microsoft PowerPoint** | Needed for printing/editing PPT/PPTX files through the default app |
| **Modern browser** (Edge/Chrome) | Only to preview/print `sign/print_sign.html` |
| **Microsoft Photos / Image Viewer** | Optional; images are printed through Windows directly, but a viewer is useful for checking files |

Built into Windows: **PowerShell** and **.NET/System.Drawing** are used for image printing and Word automation, so no extra download is needed for those.

## Setup

1. Install **Python 3** from https://www.python.org/downloads/  
   - During setup, check **"Add python.exe to PATH"**.
2. Install **SumatraPDF** from https://www.sumatrapdfreader.org/download-free-pdf-viewer  
   - Optional: copy portable `SumatraPDF.exe` into this folder (beside `app.py`).
   - If installed normally, make sure `SumatraPDF.exe` is available on `PATH`.
3. Double-click `setup.bat` (installs all Python packages from `requirements.txt`).
4. Double-click `start_print_server.bat`.
5. Note the address shown in the console, e.g. `http://192.168.1.20:5000`.
6. On a phone connected to the **same Wi-Fi**, open that address.
7. Test with a non-sensitive file before using with customers.

## Configuration

Edit the top of `app.py` if needed:

- `PRINTER_NAME` — set to the exact Windows printer name (e.g. `"EPSON L6490 Series"`). Leave as `""` to use the Windows default printer.
- `SUMATRA` — path to `SumatraPDF.exe` if it isn't on `PATH`.

## Troubleshooting

- **Phone can't open the page:** allow Python through Windows Firewall on *Private* networks, and confirm both devices are on the same Wi-Fi (not guest Wi-Fi / client isolation).
- **Nothing prints:** confirm the printer is on/connected and set as the Windows default (Settings > Devices > Printers & scanners). Test printing locally from the desktop first.
- **DOCX/XLSX won't print:** make sure the matching Office app is installed and can print that file manually.
- **Upload shows `POST / 400`:** restart the server with the updated `start_print_server.bat` (it now uses Waitress). Run `setup.bat` once so Waitress is installed. Try a smaller PDF if it still fails.
- **Image won't print:** restart the server after updating the app (`Ctrl+C` in the server window, then run `start_print_server.bat` again). Images print via the built-in Windows printing API.
- **Paper size ignored:** for PDF this is controlled by the app; for other formats, check the printer/app paper size preferences.

## Privacy & safety

- Designed for a **trusted local shop Wi-Fi**, not the public internet.
- **Do not** port-forward port `5000` or expose this app to the internet.
- Uploaded files are deleted automatically about 60 seconds after the print job is sent. If a file is still open in Word, deletion is retried a few times.
- If printing fails, the file is kept so the attendant can check it.
- Customers may submit sensitive documents—have the attendant verify jobs before printing.

## Running

```bat
start_print_server.bat
```

Keep the console window open while accepting print jobs. Press `Ctrl+C` to stop the server.
