from io import BytesIO
from pathlib import Path

import qrcode
from PIL import Image, ImageDraw, ImageFont

QR_DIR = Path(__file__).with_name("qrcodes")
QR_DIR.mkdir(exist_ok=True)


def make_qr(payload, label, kind, object_id):
    qr = qrcode.QRCode(version=None, box_size=12, border=4)
    qr.add_data(payload)
    qr.make(fit=True)
    code = qr.make_image(fill_color="black", back_color="white").convert("RGB")
    canvas = Image.new("RGB", (code.width, code.height + 70), "white")
    canvas.paste(code, (0, 0))
    draw = ImageDraw.Draw(canvas)
    text = f"{kind}: {label}"[:64]
    draw.text((12, code.height + 18), text, fill="black")
    path = QR_DIR / f"{object_id}.png"
    canvas.save(path, "PNG")
    return str(path)


def make_qr_pdf(payload, label, kind, object_id):
    png_path = make_qr(payload, label, kind, object_id)
    image = Image.open(png_path).convert("RGB")
    pdf_path = QR_DIR / f"{object_id}.pdf"
    image.save(pdf_path, "PDF", resolution=150)
    return str(pdf_path)
