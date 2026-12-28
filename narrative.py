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


def looks_like_record(text):
    return bool(re.search(
        r"\b(?:HS|tariff|commodity)\s+code\b|"
        r"\b(?:declared|invoice)\s+value\b|"
        r"\b(?:exported|imported|shipped|shipment|quantity|units?)\b",
        text, re.IGNORECASE,
    ))
