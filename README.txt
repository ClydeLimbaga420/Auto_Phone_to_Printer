iPRINT iCARE - Phone-to-USB Printer (starter app)
=================================================

What it does
- Windows desktop hosts a small upload webpage.
- Phones on the SAME Wi-Fi network can open the page and upload documents.
- Uploads are saved in print_queue and sent to the printer.
- Supports 1–5 copies and A4 / Letter / Legal paper size selection.

Supported file types
- Best support (paper size/copies controlled by the app): PDF, XPS, DjVu, CBZ/CBR, EPUB, MOBI, CHM.
- Also accepted (printed via the Windows default app for that type): DOC/DOCX, RTF, ODT, TXT, CSV, XLS/XLSX, ODS, PPT/PPTX, ODP, and common images (JPG/PNG/BMP/GIF/TIF/WEBP).

Important
- For non-PDF formats, the file is opened by its default Windows app and printed using that app's print behavior. Paper size/printer settings may not be fully controllable by this app for those formats.
- Make sure the matching app is installed (e.g., Microsoft Word for DOCX, an image viewer for JPG) and that it can print on this PC.
- Keep the desktop and printer powered on, and keep start_print_server.bat running.
- This is designed for a trusted local shop Wi-Fi, not public internet.
- Files are retained in print_queue. Delete them periodically to protect customer privacy.
- Customers may submit sensitive documents. Have the attendant verify the job before printing.
- Do not port-forward port 5000 or expose this app to the internet.

Setup
1. Install Python 3 from https://www.python.org/downloads/
   During setup, tick "Add python.exe to PATH".
2. Install SumatraPDF from https://www.sumatrapdfreader.org/download-free-pdf-viewer
   Optional: copy portable SumatraPDF.exe into this folder beside app.py.
   If installed normally, make sure SumatraPDF.exe is available on PATH.
3. Double-click setup.bat (installs Flask).
4. Double-click start_print_server.bat.
5. Read the address shown in the black window, e.g. http://192.168.1.20:5000
6. Connect the phone to the same Wi-Fi/router and open that address.
7. Test with a non-sensitive file before using with customers.

Troubleshooting
- If the phone cannot open the page, allow Python through Windows Firewall on Private networks,
  and make sure both devices are on the same Wi-Fi (not guest Wi-Fi / client isolation).
- Set the correct printer as Windows default: Settings > Devices > Printers & scanners.
- Test printing locally from the desktop first.
- If a DOCX/image doesn't print, confirm its default app is installed and can print manually.
- If printer settings such as paper size are ignored, set the paper size in printer preferences.
