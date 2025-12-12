import re

STYLE_PATTERNS = [re.compile(p, re.I) for p in [
    r"^style[_\s\-]?id$", r"styleid", r"style[_\s\-]?code", r"^sku$"
]]


def find_styleid_column(columns):
    for col in columns:
        s = str(col)
        for p in STYLE_PATTERNS:
            if p.search(s):
                return col
    for col in columns:
        low = str(col).lower()
        if 'style' in low and 'id' in low:
            return col
    return None


def find_brand_size_start(columns):
    for col in columns:
        s = str(col).lower()
        if "brand" in s and "size" in s:
            return col
    for col in columns:
        if "size" in str(col).lower():
            return col
    return None
