"""Shared Decimal calculations and self-contained NanumSquare embedding."""
from decimal import Decimal, ROUND_HALF_UP, localcontext
from pathlib import Path
import base64

def number(value):
    if value is None or isinstance(value, bool):
        raise ValueError("Missing or invalid numeric input")
    n = Decimal(str(value))
    if not n.is_finite():
        raise ValueError("Non-finite numeric input")
    return n

def total(values):
    items = [number(v) for v in values]
    if not items:
        raise ValueError("No observations; do not treat missing data as zero")
    with localcontext() as context:
        context.prec = max(40, max(v.adjusted() for v in items) - min(v.as_tuple().exponent for v in items) + len(str(len(items))) + 4)
        return sum(items, Decimal(0))

def deviation(actual, comparison):
    a, b = number(actual), number(comparison)
    if b == 0:
        return None
    with localcontext() as context:
        context.prec = max(40, len(a.as_tuple().digits) + len(b.as_tuple().digits) + abs(a.adjusted()-b.adjusted()) + 8)
        return (a - b) / abs(b) * 100

def rate(numerator, denominator):
    a, b = number(numerator), number(denominator)
    if b == 0:
        return None
    with localcontext() as context:
        context.prec = max(40, len(a.as_tuple().digits) + len(b.as_tuple().digits) + 8)
        return a / b * 100

def achievement(actual, plan):
    return None if number(plan) <= 0 else rate(actual, plan)

def major_deviation(actual, comparison, threshold=5):
    value = deviation(actual, comparison)
    return None if value is None else abs(value) >= number(threshold)

def display(value, places=1):
    if value is None:
        return "산출 불가"
    n = number(value)
    with localcontext() as context:
        context.prec = max(40, n.adjusted() + places + 4, len(n.as_tuple().digits) + places + 4)
        return f"{n.quantize(Decimal(10) ** -places, rounding=ROUND_HALF_UP):,.{places}f}"

def font_css(font_dir=None):
    root = Path(font_dir) if font_dir else Path(__file__).resolve().parents[1] / "assets" / "fonts"
    css = []
    for weight, filename in [(400, "NanumSquareR.woff2"), (700, "NanumSquareB.woff2"), (800, "NanumSquareEB.woff2")]:
        raw = (root / filename).read_bytes()
        if raw[:4] != b"wOF2":
            raise ValueError("Invalid WOFF2 font")
        encoded = base64.b64encode(raw).decode("ascii")
        css.append("@font-face{font-family:NanumSquare;font-weight:%s;src:url(data:font/woff2;base64,%s) format('woff2');font-display:swap}" % (weight, encoded))
    return "/* NanumSquare license\n" + (root / "OFL.txt").read_text().replace("*/", "* /") + "\n*/\n" + "\n".join(css)
