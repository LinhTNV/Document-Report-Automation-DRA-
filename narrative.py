import re


NUMBER = r"[0-9][0-9.,]*"
CODE = r"[0-9][0-9 .-]*"
PRODUCT = r"[^(),;.!?]+?"

# Each pattern represents a reusable report format.
PATTERNS = [
    rf"(?:During [^,]+, )?(?:The company|The supplier) "
    rf"(?:exported|imported|shipped) (?P<quantity>{NUMBER}) units? of "
    rf"(?P<description>{PRODUCT}) \((?:HS|tariff|commodity) code:? "
    rf"(?P<hs_code>{CODE})\),? with a (?:total )?(?:declared|invoice) "
    rf"value of (?P<currency>[A-Z]{{3}}) (?P<value>{NUMBER})",

    rf"For (?P<description>{PRODUCT}) \((?:HS|tariff|commodity) code:? "
    rf"(?P<hs_code>{CODE})\), the shipment contained "
    rf"(?P<quantity>{NUMBER}) units? and had an (?:invoice|declared) "
    rf"value of (?P<value>{NUMBER}) (?P<currency>[A-Z]{{3}})",
]


def parse_narrative(text):
    text = " ".join(text.split()).removesuffix(".")
    for pattern in PATTERNS:
        match = re.fullmatch(pattern, text, re.IGNORECASE)
        if match:
            return match.groupdict()
    return None


# Detect likely records separately from the stricter extraction patterns.
# These are review signals, not a guarantee that a record exists.
CURRENCY_HINT = r"(?:USD|EUR|GBP|JPY|CNY|VND|KRW|CAD|AUD|CHF|INR|SGD|HKD|THB|MYR|IDR|PHP|NZD)"

def starts_narrative(text):
    return bool(re.match(
        r"(?:During [^,]+, )?(?:The company|The supplier) "
        r"(?:exported|imported|shipped)\b|"
        r"For [^()]+ \((?:HS|tariff|commodity) code\b",
        text, re.IGNORECASE,
    ))


def looks_like_record(text):
    return bool(re.search(
        r"\b(?:HS|tariff|commodity)\s+code\b|"
        r"\b(?:declared|invoice)\s+value\b|"
        r"\b(?:exported|imported|shipped|shipment|quantity|units?)\b|"
        r"\b(?:qty|unit price|total value|currency|ccy)\s*[:=]|"
        rf"\b{NUMBER}\s*(?:pcs?|pieces?|ea|cartons?|ctns?|boxes?|kg|tons?|pairs?)\b|"
        rf"[$€£¥₫₹₩]\s*{NUMBER}|{NUMBER}\s*[$€£¥₫₹₩]|"
        rf"\b{CURRENCY_HINT}\s*{NUMBER}|\b{NUMBER}\s*{CURRENCY_HINT}\b",
        text, re.IGNORECASE,
    ))
