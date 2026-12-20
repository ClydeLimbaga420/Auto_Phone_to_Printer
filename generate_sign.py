"""
Generate iPRINT iCARE QR codes and a printable A4 sign.

This script asks for the Wi-Fi password locally (hidden input) so the password
is never shared in chat or stored in source files.
"""

from getpass import getpass
from pathlib import Path
import re

import qrcode
from PIL import Image, ImageDraw, ImageFont

APP_DIR = Path(__file__).resolve().parent
SIGN_DIR = APP_DIR / "sign"
SIGN_DIR.mkdir(exist_ok=True)

DEFAULT_SSID = "GlobeAtHome_928E6_2.4"
DEFAULT_SECURITY = "WPA"  # WPA/WPA2/WPA3 personal networks use "WPA" in Wi-Fi QR format
DEFAULT_URL = "http://192.168.254.167:5000"


def esc_wifi(value: str) -> str:
    """Escape special characters for Wi-Fi QR payload."""
    return re.sub(r'([\\;,:"])', r"\\\1", value)


def wifi_payload(ssid: str, password: str, security: str = "WPA", hidden: bool = False) -> str:
    # Standard Wi-Fi QR format: WIFI:T:WPA;S:mynetwork;P:mypass;H:false;;
    hidden_flag = "true" if hidden else "false"
    return f"WIFI:T:{security};S:{esc_wifi(ssid)};P:{esc_wifi(password)};H:{hidden_flag};;"


def make_qr(data: str, box_size: int = 10, border: int = 4) -> Image.Image:
    qr = qrcode.QRCode(
        version=None,
        error_correction=qrcode.constants.ERROR_CORRECT_M,
        box_size=box_size,
        border=border,
    )
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    return img


def load_font(size: int, bold: bool = False) -> ImageFont.ImageFont:
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size=size)
    return ImageFont.load_default()


def text_size(draw: ImageDraw.ImageDraw, text: str, font: ImageFont.ImageFont):
    bbox = draw.textbbox((0, 0), text, font=font)
    return bbox[2] - bbox[0], bbox[3] - bbox[1]


def draw_centered(draw, text, y, font, fill, page_w):
    w, _ = text_size(draw, text, font)
    draw.text(((page_w - w) / 2, y), text, font=font, fill=fill)


def wrap_text(draw, text, font, max_width):
    words = text.split()
    lines = []
    line = ""
    for word in words:
        test = (line + " " + word).strip()
        w, _ = text_size(draw, test, font)
        if w <= max_width or not line:
            line = test
        else:
            lines.append(line)
            line = word
    if line:
        lines.append(line)
    return lines


def make_sign(wifi_img: Image.Image, url_img: Image.Image, ssid: str, url: str) -> Image.Image:
    # A4 at 150 DPI
    W, H = 1240, 1754
    bg = "#f7fafc"
    ink = "#1f2937"
    accent = "#1769aa"
    muted = "#4b5563"
    card = "#ffffff"
    border = "#d7e3ee"

    img = Image.new("RGB", (W, H), bg)
    draw = ImageDraw.Draw(img)

    f_title = load_font(64, bold=True)
    f_sub = load_font(28, bold=True)
    f_card = load_font(34, bold=True)
    f_label = load_font(24, bold=True)
    f_body = load_font(24)
    f_small = load_font(21)
    f_note = load_font(22)

    y = 70
    draw_centered(draw, "iPRINT iCARE", y, f_title, accent, W)
    y += 82
    draw_centered(draw, "SCAN - CONNECT - PRINT", y, f_sub, muted, W)

    # Cards
    card_y = 210
    card_h = 760
    gap = 40
    card_w = (W - 120 - gap) // 2
    left_x = 60
    right_x = left_x + card_w + gap

    def card_box(x, title, qr_img, lines):
        draw.rounded_rectangle([x, card_y, x + card_w, card_y + card_h], radius=24, fill=card, outline=border, width=3)
        # title band
        draw.rounded_rectangle([x, card_y, x + card_w, card_y + 70], radius=24, fill="#eaf4fb")
        draw.rectangle([x, card_y + 40, x + card_w, card_y + 70], fill="#eaf4fb")
        tw, _ = text_size(draw, title, f_card)
        draw.text((x + (card_w - tw) / 2, card_y + 16), title, font=f_card, fill=accent)

        qr_size = 420
        qr = qr_img.resize((qr_size, qr_size), Image.LANCZOS)
        qr_x = x + (card_w - qr_size) // 2
        qr_y = card_y + 100
        img.paste(qr, (qr_x, qr_y))

        ty = qr_y + qr_size + 28
        for label, value in lines:
            lw, _ = text_size(draw, label, f_label)
            draw.text((x + 32, ty), label, font=f_label, fill=ink)
            # value wrapped
            max_w = card_w - 64
            for i, vline in enumerate(wrap_text(draw, value, f_body, max_w)):
                draw.text((x + 32, ty + 30 + i * 30), vline, font=f_body, fill=muted)
            # compute consumed height
            vlines = wrap_text(draw, value, f_body, max_w)
            ty += 34 + max(1, len(vlines)) * 30 + 10

    card_box(left_x, "QR 1 - Wi-Fi connection", wifi_img, [
        ("Network:", ssid),
        ("Security:", "WPA2 / WPA3 (personal)"),
        ("Password:", "Enter on your device when prompted."),
    ])
    card_box(right_x, "QR 2 - Printing webpage", url_img, [
        ("Web address:", url),
        ("Action:", "Opens the customer printing page."),
    ])

    # Footer / instructions
    fy = card_y + card_h + 50
    draw.rounded_rectangle([60, fy, W - 60, H - 70], radius=20, fill="#ffffff", outline=border, width=2)
    draw.text((90, fy + 24), "Before displaying the sign", font=f_label, fill=accent)
    bullets = [
        "Keep the Windows printing server running.",
        "Make sure the computer keeps this IP address (reserve it on the router if possible).",
        "Allow TCP port 5000 through Windows Firewall on your private network.",
        "Test both QR codes using an Android phone.",
    ]
    by = fy + 64
    for b in bullets:
        draw.text((100, by), f"- {b}", font=f_small, fill=ink)
        by += 36

    note = "Important: Two QR codes are needed because scanning a Wi-Fi QR does not automatically open the printing webpage on every phone."
    ny = by + 10
    for line in wrap_text(draw, note, f_note, W - 180):
        draw.text((90, ny), line, font=f_note, fill="#8a3b00")
        ny += 30

    return img


def make_html(ssid: str, url: str) -> str:
    return f"""<!doctype html>
<html><head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>iPRINT iCARE - Printable Sign</title>
<style>
  @page {{ size: A4; margin: 10mm; }}
  body {{ font-family: Arial, sans-serif; background: #f7fafc; color: #1f2937; margin: 0; }}
  .page {{ max-width: 210mm; min-height: 297mm; margin: 0 auto; background: #f7fafc; padding: 10mm; box-sizing: border-box; }}
  h1 {{ color: #1769aa; text-align: center; margin: 0; font-size: 36pt; }}
  .sub {{ text-align: center; color: #4b5563; font-weight: bold; margin: 6px 0 18px; letter-spacing: 1px; }}
  .cards {{ display: flex; gap: 14px; }}
  .card {{ flex: 1; background: #fff; border: 2px solid #d7e3ee; border-radius: 14px; padding: 14px; box-sizing: border-box; }}
  .card h2 {{ margin: 0 0 10px; color: #1769aa; font-size: 16pt; text-align: center; background:#eaf4fb; padding:8px; border-radius:8px; }}
  .qr {{ display:block; width: 78%; max-width: 320px; margin: 8px auto 14px; }}
  .label {{ font-weight: bold; margin-top: 8px; }}
  .muted {{ color: #4b5563; word-break: break-word; }}
  .footer {{ margin-top: 18px; background:#fff; border:2px solid #d7e3ee; border-radius: 12px; padding: 14px 16px; }}
  .footer h3 {{ margin: 0 0 8px; color: #1769aa; }}
  .footer ul {{ margin: 0 0 10px 18px; padding: 0; }}
  .footer li {{ margin: 6px 0; }}
  .important {{ color: #8a3b00; font-weight: bold; }}
  .actions {{ text-align:center; margin: 14px 0; }}
  .actions button {{ background:#1769aa; color:#fff; border:0; padding:10px 18px; border-radius:8px; font-size:14px; cursor:pointer; }}
  @media print {{ .actions {{ display:none; }} body {{ background:white; }} .page {{ padding:0; }} }}
</style>
</head><body>
<div class="page">
  <div class="actions"><button onclick="window.print()">Print this sign</button></div>
  <h1>iPRINT iCARE</h1>
  <div class="sub">SCAN &bull; CONNECT &bull; PRINT</div>
  <div class="cards">
    <div class="card">
      <h2>QR 1 &ndash; Wi-Fi connection</h2>
      <img class="qr" src="wifi_qr.png" alt="Wi-Fi QR code">
      <div class="label">Network:</div><div class="muted">{ssid}</div>
      <div class="label">Security:</div><div class="muted">WPA2 / WPA3 (personal)</div>
      <div class="label">Password:</div><div class="muted">Enter on your device when prompted.</div>
    </div>
    <div class="card">
      <h2>QR 2 &ndash; Printing webpage</h2>
      <img class="qr" src="print_qr.png" alt="Printing webpage QR code">
      <div class="label">Web address:</div><div class="muted">{url}</div>
      <div class="label">Action:</div><div class="muted">Opens the customer printing page.</div>
    </div>
  </div>
  <div class="footer">
    <h3>Before displaying the sign</h3>
    <ul>
      <li>Keep the Windows printing server running.</li>
      <li>Make sure the computer keeps this IP address (reserve it on the router if possible).</li>
      <li>Allow TCP port 5000 through Windows Firewall on your private network.</li>
      <li>Test both QR codes using an Android phone.</li>
    </ul>
    <div class="important">Important: Two QR codes are needed because scanning a Wi-Fi QR does not automatically open the printing webpage on every phone.</div>
  </div>
</div>
</body></html>
"""


def read_password_fallback(prompt: str) -> str:
    """Read a single line from stdin, used when getpass can't allocate a TTY."""
    import sys
    line = sys.stdin.readline()
    if line == "":
        raise EOFError("No input available for password.")
    return line.rstrip("\r\n")


def main():
    print("iPRINT iCARE - Sign & QR generator")
    print("This will create QR codes and an A4 printable sign in the 'sign' folder.")
    print("Your Wi-Fi password is entered locally and is NOT stored in the project.\n")

    ssid = input(f"Wi-Fi network name (SSID) [{DEFAULT_SSID}]: ").strip() or DEFAULT_SSID
    url = input(f"Printing webpage URL [{DEFAULT_URL}]: ").strip() or DEFAULT_URL
    print()
    try:
        password = getpass("Wi-Fi password (input hidden, not saved): ")
    except (EOFError, OSError):
        # In some non-interactive shells getpass cannot read from /dev/tty.
        print("(Hidden input unavailable in this shell - using visible input for password.)")
        password = read_password_fallback("Wi-Fi password (not saved): ")
    if not password:
        print("No password entered. Aborting (a Wi-Fi QR without a password would be incorrect).")
        raise SystemExit(1)

    print("\nGenerating QR codes...")
    wifi_img = make_qr(wifi_payload(ssid, password, security=DEFAULT_SECURITY))
    url_img = make_qr(url)

    wifi_path = SIGN_DIR / "wifi_qr.png"
    url_path = SIGN_DIR / "print_qr.png"
    sign_png_path = SIGN_DIR / "print_sign_a4.png"
    sign_html_path = SIGN_DIR / "print_sign.html"

    wifi_img.save(wifi_path)
    url_img.save(url_path)

    sign = make_sign(wifi_img, url_img, ssid, url)
    sign.save(sign_png_path, dpi=(150, 150))

    sign_html_path.write_text(make_html(ssid, url), encoding="utf-8")

    print("Done. Files created:")
    print(f"  - {wifi_path}")
    print(f"  - {url_path}")
    print(f"  - {sign_png_path}")
    print(f"  - {sign_html_path}")
    print("\nOpen sign/print_sign.html to preview/print the A4 sign.")
    print("Note: The Wi-Fi password was used only to generate the QR image and was not saved.")


if __name__ == "__main__":
    main()
