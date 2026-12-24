"""December festive design for Amani Dairies invoices.

All artwork is drawn with code, so there are no image files to upload.
Positions use the approved mockup's units (794 wide = one A4 page width).
"""
import math
import random

from fpdf.enums import XPos, YPos

OFFSET = 59.5  # mm the normal invoice moves down to make room for the banner
K = 210 / 794  # mockup units to mm

NAVY, DEEP_NAVY, WHITE = (16, 43, 85), (13, 31, 61), (255, 255, 255)
GOLD, PALE_GOLD, RED = (212, 175, 55), (240, 212, 120), (196, 22, 31)
GREENS = [(29, 74, 44), (47, 107, 63), (77, 138, 85)]
RED_SHADES = [(77, 3, 9), RED, (255, 138, 128)]
GOLD_SHADES = [(107, 74, 8), (212, 166, 47), (255, 243, 196)]


def _oval(pdf, x, y, rx, ry, color):
    pdf.set_fill_color(*color)
    pdf.ellipse((x - rx) * K, (y - ry) * K, 2 * rx * K, 2 * ry * K, style="F")


def _shape(pdf, points, color):
    pdf.set_fill_color(*color)
    pdf.polygon([(x * K, y * K) for x, y in points], style="F")


def _line(pdf, x1, y1, x2, y2, color, width):
    pdf.set_draw_color(*color)
    pdf.set_line_width(width * K)
    pdf.line(x1 * K, y1 * K, x2 * K, y2 * K)


def _glow(pdf, x, y, r, strength=0.12):
    """Soft light made of faint circles stacked on top of each other."""
    for step in range(6, 0, -1):
        with pdf.local_context(fill_opacity=strength):
            _oval(pdf, x, y, r * step / 6, r * step / 6, (255, 214, 120))


def _shaded_ball(pdf, x, y, r, shades):
    """A round bauble with a highlight towards the top left."""
    dark, mid, light = shades
    steps = 16
    for i in range(steps):
        t = i / (steps - 1)
        a, b, u = (dark, mid, t * 2) if t < 0.5 else (mid, light, t * 2 - 1)
        color = tuple(round(p + (q - p) * u) for p, q in zip(a, b))
        size = r * (1 - 0.85 * t)
        _oval(pdf, x - 0.35 * r * t, y - 0.4 * r * t, size, size, color)


def _needles(pdf, rng, count, x_from, x_to, height):
    for color in GREENS:
        for _ in range(count):
            x = rng.uniform(x_from, x_to)
            y = height(x) + rng.gauss(0, 6)
            angle = rng.uniform(0.2, 2.9)
            _line(pdf, x, y, x + 18 * math.cos(angle), y + 18 * math.sin(angle), color, 1.6)


def _garland_height(x):
    return 14 + 22 * abs(math.sin(x / 794 * math.pi * 3))


def _string(pdf, x, bottom):
    _line(pdf, x, _garland_height(x), x, bottom, GOLD, 1.2)
    _shape(pdf, [(x - 5, bottom - 3), (x + 5, bottom - 3), (x + 5, bottom + 5), (x - 5, bottom + 5)], GOLD)


def _bauble(pdf, x, y, r, shades):
    _string(pdf, x, y - r)
    _shaded_ball(pdf, x, y, r, shades)
    pdf.set_draw_color(247, 227, 161)
    pdf.set_line_width(1.5 * K)
    band = [(x - 0.8 * r + 1.6 * r * i / 12, y - 3 + 12 * (i / 12) * (1 - i / 12) * 2) for i in range(13)]
    pdf.polyline([(px * K, py * K) for px, py in band])


def _milk_bottle(pdf, x, y):
    _string(pdf, x, y - 30)
    body = [(-7, -26), (7, -26), (7, -16), (13, -10), (16, 1), (16, 27), (14, 31),
            (11, 32), (-11, 32), (-14, 31), (-16, 27), (-16, 1), (-13, -10), (-7, -16)]
    _shape(pdf, [(x + dx, y + dy) for dx, dy in body], (243, 234, 216))
    _shape(pdf, [(x - 11, y - 8), (x - 7, y - 12), (x - 7, y + 27), (x - 11, y + 27)], WHITE)
    _shape(pdf, [(x - 8, y - 30), (x + 8, y - 30), (x + 8, y - 24), (x - 8, y - 24)], RED)
    _shape(pdf, [(x - 16, y + 3), (x + 16, y + 3), (x + 16, y + 17), (x - 16, y + 17)], RED)
    pdf.set_font("Helvetica", "B", 6)
    _centred(pdf, x, y + 13, "MILK", WHITE)


def _cowbell(pdf, x, y):
    _string(pdf, x, y - 18)
    _shape(pdf, [(x - 11, y - 16), (x + 11, y - 16), (x + 18, y + 18), (x - 18, y + 18)], GOLD_SHADES[1])
    _shape(pdf, [(x - 7, y - 13), (x - 2, y - 13), (x - 6, y + 15), (x - 12, y + 15)], GOLD_SHADES[2])
    _oval(pdf, x, y + 22, 5, 5, GOLD_SHADES[0])
    for side in (-14, 14):
        _shape(pdf, [(x, y - 19), (x + side, y - 26), (x + side, y - 12)], RED)


def _centred(pdf, x, baseline, text, color):
    pdf.set_text_color(*color)
    pdf.text(x * K - pdf.get_string_width(text) / 2, baseline * K, text)


def draw_banner(pdf, new_year):
    """The navy Christmas banner across the top of the first page."""
    rng = random.Random(7)  # fixed seed: every invoice looks identical
    with pdf.local_context():
        _shape(pdf, [(0, 0), (794, 0), (794, 232), (0, 232)], DEEP_NAVY)
        for _ in range(35):
            _glow(pdf, rng.uniform(20, 774), rng.uniform(40, 210), rng.uniform(5, 20), 0.05)
        _needles(pdf, rng, 260, 0, 776, _garland_height)

        _bauble(pdf, 45, 110, 23, RED_SHADES)
        _milk_bottle(pdf, 100, 138)
        _bauble(pdf, 150, 82, 16, GOLD_SHADES)
        _cowbell(pdf, 644, 108)
        _bauble(pdf, 697, 150, 22, RED_SHADES)
        _milk_bottle(pdf, 750, 100)

        for x in range(20, 794, 47):
            _glow(pdf, x, _garland_height(x) + 8, 9)
            _oval(pdf, x, _garland_height(x) + 8, 2.5, 2.5, (255, 246, 213))

        pdf.set_font("Times", "I", 33)
        _centred(pdf, 397, 106, "Merry Christmas", WHITE)
        pdf.set_font("Times", "", 13)
        _centred(pdf, 397, 140, f"and a happy new year {new_year}", PALE_GOLD)
        pdf.set_font("Times", "", 11)
        _centred(pdf, 397, 184, "From our dairy to your home, thank you for this year.", WHITE)


def draw_footer(pdf, message):
    """Pine and berries in the bottom corners, with the thank-you line."""
    rng = random.Random(11)

    def low(x):
        return 1088 + 8 * math.sin(x / 60)

    with pdf.local_context():
        _needles(pdf, rng, 70, 0, 212, low)
        _needles(pdf, rng, 70, 564, 776, low)
        for x, y in [(30, 1085), (42, 1092), (27, 1099), (764, 1085), (752, 1092), (767, 1099)]:
            _shaded_ball(pdf, x, y, 6, RED_SHADES)
    pdf.set_y(-12)
    pdf.set_font("Times", "I", 10)
    pdf.set_text_color(*NAVY)
    pdf.cell(0, 5, message, align="C", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
