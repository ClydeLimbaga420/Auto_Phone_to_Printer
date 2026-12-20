# iPRINT iCARE — Phone-to-USB Printer

A small local web app for a Windows PC that lets phones on the same Wi-Fi upload documents for printing to a USB-attached printer.

## What it does

- Hosts a simple upload page from a Windows desktop.
- Phones on the **same Wi-Fi network** open the page and upload a file.
- Uploaded files are saved to `print_queue/` and sent to the printer.
- Supports **1–5 copies** and **A4 / Letter / Legal** paper size selection.
- Optional print options (best-effort): page range, odd/even pages, color/grayscale, one/two-sided, orientation, and paper type.
- Optional **edit-in-Word workflow**: upload with "Open in Word on this PC before printing", edit/save on the desktop, then print from the waiting list.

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

## Edit in Word before printing

1. On the upload page, tick **"Open in Word on this PC before printing"**.
2. Optionally choose **Image size in Word** (images are automatically placed into a Word document).
3. Send the file. It is **not printed yet**.
4. On the Windows PC, the file opens in Microsoft Word (or the default app for unsupported types).
5. Edit/size/crop the file in Word and **save** it.
6. Back on the webpage, find the file under **"Files waiting after editing"** and press **Print**.

The waiting list also has **Open again** and **Delete** buttons. Print settings from the original upload are remembered.

## Setup

1. Install **Python 3** from https://www.python.org/downloads/  
   - During setup, check **"Add python.exe to PATH"**.
2. Install **SumatraPDF** from https://www.sumatrapdfreader.org/download-free-pdf-viewer  
   - Optional: copy portable `SumatraPDF.exe` into this folder (beside `app.py`).
   - If installed normally, make sure `SumatraPDF.exe` is available on `PATH`.
3. Double-click `setup.bat` (installs Flask).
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
- **Image won't print:** restart the server after updating the app (`Ctrl+C` in the server window, then run `start_print_server.bat` again). Images print via the built-in Windows printing API.
- **Paper size ignored:** for PDF this is controlled by the app; for other formats, check the printer/app paper size preferences.

## Privacy & safety

- Designed for a **trusted local shop Wi-Fi**, not the public internet.
- **Do not** port-forward port `5000` or expose this app to the internet.
- Uploaded files are kept in `print_queue/`. Delete them periodically to protect customer privacy.
- Customers may submit sensitive documents—have the attendant verify jobs before printing.

## Running

```bat
start_print_server.bat
```

Keep the console window open while accepting print jobs. Press `Ctrl+C` to stop the server.
