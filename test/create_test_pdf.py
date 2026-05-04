"""Create a test PDF with Hebrew + English content for OCR testing."""
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from bidi.algorithm import get_display
import os

OUTPUT = os.path.join(os.path.dirname(__file__), "test_invoice.pdf")

# Register a Unicode font that supports Hebrew (Arial / DejaVu)
FONT_PATH_CANDIDATES = [
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\ariblk.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
]
font_path = next((p for p in FONT_PATH_CANDIDATES if os.path.exists(p)), None)
if not font_path:
    raise RuntimeError("No Unicode font found")
pdfmetrics.registerFont(TTFont("Unicode", font_path))

c = canvas.Canvas(OUTPUT, pagesize=A4)
c.setFont("Unicode", 20)

# Header (English)
c.drawString(200, 780, "INVOICE / חשבונית מס")

# Company info (Hebrew - needs bidi handling)
c.setFont("Unicode", 12)
c.drawRightString(550, 740, get_display("חברת צ'אטי AI בע\"מ"))
c.drawRightString(550, 720, get_display("רחוב הרצל 15, תל אביב"))
c.drawRightString(550, 700, get_display("ח.פ. 514789632"))

# Invoice info (English)
c.drawString(50, 740, "Invoice #: INV-2025-00142")
c.drawString(50, 720, "Date: 15/01/2025")
c.drawString(50, 700, "Due Date: 14/02/2025")

# Bill to (mixed)
c.setFont("Unicode", 14)
c.drawString(50, 650, "Bill To / לכבוד:")
c.setFont("Unicode", 12)
c.drawString(50, 630, "Howden Insurance Israel Ltd.")
c.drawRightString(550, 630, get_display("הווידן ביטוח ישראל בע\"מ"))
c.drawString(50, 615, "VAT: 500123456")

# Table header
y = 560
c.setFont("Unicode", 11)
c.rect(50, y - 5, 500, 25, fill=0)
c.drawString(60, y + 5, "Description / תיאור")
c.drawString(280, y + 5, "Qty / כמות")
c.drawString(360, y + 5, "Price / מחיר")
c.drawString(460, y + 5, "Total / סה\"כ")

# Table rows
items = [
    ("Chatty OCR License - Monthly",      "1",   "2,500.00", "2,500.00"),
    ("Document Processing (10,000 pgs)",  "10",    "100.00", "1,000.00"),
    ("Hebrew Language Support",           "1",     "500.00",   "500.00"),
    ("SharePoint Integration",            "1",     "750.00",   "750.00"),
]
y -= 25
for desc, qty, price, total in items:
    c.rect(50, y - 5, 500, 20, fill=0)
    c.drawString(60, y, desc)
    c.drawString(290, y, qty)
    c.drawString(370, y, price)
    c.drawString(470, y, total)
    y -= 20

# Totals
y -= 20
c.setFont("Unicode", 11)
c.drawString(370, y, "Subtotal:")
c.drawString(470, y, "4,750.00")
y -= 18
c.drawString(370, y, "VAT (17%):")
c.drawString(470, y, "807.50")
y -= 18
c.setFont("Unicode", 13)
c.drawString(370, y, "Total (ILS):")
c.drawString(460, y, "₪ 5,557.50")

# Footer (Hebrew)
c.setFont("Unicode", 10)
c.drawRightString(550, 80, get_display("תודה על העסק!"))
c.drawString(50, 80, "Thank you for your business!")
c.drawString(50, 65, "Payment terms: Net 30 days")

c.save()
print(f"Created: {OUTPUT}")
