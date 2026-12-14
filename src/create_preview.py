from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path('/Users/mac/Desktop/NOVA Finance Automation')
OUTPUT = ROOT / 'assets' / 'dashboard_preview.png'

W, H = 1200, 675
img = Image.new('RGB', (W, H), '#F4F7FB')
d = ImageDraw.Draw(img)

try:
    regular = ImageFont.truetype('/System/Library/Fonts/Supplemental/Arial.ttf', 22)
    bold = ImageFont.truetype('/System/Library/Fonts/Supplemental/Arial Bold.ttf', 28)
    small = ImageFont.truetype('/System/Library/Fonts/Supplemental/Arial.ttf', 16)
except Exception:
    regular = bold = small = ImageFont.load_default()

NAVY = '#17365D'; BLUE = '#4472C4'; WHITE = '#FFFFFF'; GREY = '#D9E2F3'; RED = '#C00000'; GREEN = '#70AD47'; TEXT = '#263238'

d.rectangle((0, 0, W, 80), fill=NAVY)
d.text((36, 22), 'NOVA Ingredients Group — Finance Dashboard', fill=WHITE, font=bold)

cards = [
    ('Actual expenditure', '€2.8M', BLUE),
    ('Budget', '€3.1M', BLUE),
    ('Variance', '€302K', RED),
    ('Exceptions', '6', RED),
    ('Transactions', '7,000', GREEN),
]
card_w, card_h = 215, 104
for i, (label, value, accent) in enumerate(cards):
    x = 36 + i * 222
    d.rounded_rectangle((x, 108, x + card_w, 108 + card_h), radius=8, fill=WHITE, outline=GREY, width=2)
    d.rectangle((x, 108, x + 8, 108 + card_h), fill=accent)
    d.text((x + 20, 124), label, fill=TEXT, font=small)
    d.text((x + 20, 158), value, fill=NAVY, font=regular)

panel_x, panel_y, panel_w, panel_h = 36, 238, 720, 390
d.rounded_rectangle((panel_x, panel_y, panel_x + panel_w, panel_y + panel_h), radius=10, fill=WHITE, outline=GREY, width=2)
d.text((panel_x + 24, panel_y + 20), 'Monthly Actual vs Budget', fill=NAVY, font=regular)

monthly_actual = [42, 48, 45, 52, 49, 55, 51, 58, 54, 60, 57, 63]
monthly_budget = [45, 47, 50, 51, 53, 54, 55, 57, 59, 61, 62, 64]
base_y = panel_y + 330
left = panel_x + 55
chart_h = 260
slot = 55
for idx, (a, b) in enumerate(zip(monthly_actual, monthly_budget)):
    x = left + idx * slot
    ah = int(a / 64 * chart_h)
    bh = int(b / 64 * chart_h)
    d.rectangle((x, base_y - ah, x + 16, base_y), fill=BLUE)
    d.rectangle((x + 20, base_y - bh, x + 36, base_y), fill='#A5A5A5')
    d.text((x, base_y + 12), str(idx + 1), fill=TEXT, font=small)

d.rectangle((left, base_y, left + 12 * slot, base_y + 2), fill='#A5A5A5')
d.rectangle((panel_x + 24, panel_y + 350, panel_x + 40, panel_y + 366), fill=BLUE)
d.text((panel_x + 46, panel_y + 348), 'Actual', fill=TEXT, font=small)
d.rectangle((panel_x + 120, panel_y + 350, panel_x + 136, panel_y + 366), fill='#A5A5A5')
d.text((panel_x + 142, panel_y + 348), 'Budget', fill=TEXT, font=small)

panel_x2 = 790
panel_w2 = W - panel_x2 - 36
d.rounded_rectangle((panel_x2, panel_y, panel_x2 + panel_w2, panel_y + panel_h), radius=10, fill=WHITE, outline=GREY, width=2)
d.text((panel_x2 + 24, panel_y + 20), 'Controls', fill=NAVY, font=regular)
controls = ['GL mapping', 'Cost-centre mapping', 'FX rate coverage', 'Reconciliation', 'Run logging']
for i, label in enumerate(controls):
    y = panel_y + 78 + i * 58
    d.rounded_rectangle((panel_x2 + 24, y, panel_x2 + panel_w2 - 24, y + 40), radius=6, fill='#F4F7FB')
    d.ellipse((panel_x2 + 36, y + 12, panel_x2 + 52, y + 28), fill=GREEN)
    d.text((panel_x2 + 62, y + 10), label, fill=TEXT, font=small)

OUTPUT.parent.mkdir(parents=True, exist_ok=True)
img.save(OUTPUT)
print(OUTPUT)
