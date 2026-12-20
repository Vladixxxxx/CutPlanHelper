"""One material vocabulary for project groups, PDF annotations and RNS names.

The ``china`` flag is a shop annotation rule, NOT a country-of-origin claim:
the user explicitly requested it for the phrase ``Stainless steel sheet``.
This module is pure: it neither reads files nor changes stored preferences.
"""
import re


def material_metadata(text):
    original = re.sub(r"\s+", " ", str(text or "")).strip()
    low = original.casefold().replace("ё", "е")
    compact = re.sub(r"\s+", "", low)
    china = bool(re.search(r"stainless\s+steel\s+sheet", low) or
                 re.search(r"китай|\bchina\b|\bchinese\b", low))
    mirror = bool(re.search(r"зерк|\bmirror(?:ed)?\b", low))
    negative_film = bool(re.search(r"без\s+пленк|no\s+(?:laser[ -]?)?film|without\s+(?:film|foil)", low))
    film_possible = not negative_film and bool(re.search(
        r"пленк|\b(?:laser[ -]?)?film\b|\bfoil\b|2b\s*\+\s*laser|лазерной\s+резки", low))

    family, grade, label = "other", "", ""
    is_stainless = bool(re.search(r"stainless|нержав|нерж\.?|\baisi(?=\s*\d|\b)|08х18н|12х18н10т", low))
    # Numeric grade boundaries must be checked before removing whitespace: a
    # following thickness must not turn '321 1.0' into the different token 3211.
    if is_stainless and (re.search(r"(?<!\d)321(?!\d)", low) or
                         re.search(r"(?:12|08)х18н10т", compact)):
        family, grade, label = "n321", "321", "321 нерж."
    elif is_stainless and re.search(r"(?<!\d)316(?:\s*l)?(?!\d)", low):
        grade = "316L" if re.search(r"(?<!\d)316\s*l(?!\d)", low) else "316"
        family, label = "n316", "316 нерж."
    elif "08х18н10" in compact:
        family, grade, label = "n304", "08Х18Н10", "08Х18Н10 нерж."
    elif is_stainless:
        family = "n304"
        grade = "304L" if re.search(r"(?<!\d)304\s*l(?!\d)", low) else "304"
        # AISI304 and 304L, like black steel, need no grade annotation.
    elif re.search(r"оцинк|\bgalv\w*|\bzinc\b|\bzn\b", low):
        family, grade, label = "zn", "оцинк", "оцинк."
    elif re.search(r"алюмин|алюм\.?|амг|amg|\balumin[ui]um\b|\bal\b|ад0|ад31", low):
        family, grade, label = "al", "алюм", "алюм."
        alloy = re.search(r"(?:амг|amg)\s*3\s*[мm]", low)
        if alloy:
            grade, label = "АМг3М", "алюм. АМг3М"
    elif re.search(r"мед[ьн]|латун|\bcopper\b|\bbrass\b|\bcu\b", low):
        family, grade, label = "cu", "медь", "медь"
    elif re.search(r"олов|луж[её]н|луж\.?|жесть|\btin(?:ned)?\b|\bsn\b", low):
        family, grade, label = "sn", "луж", "луж."
    elif re.search(r"\bfe37\b|\bmild\s+steel\b|\bcarbon\s+steel\b|черн|\bст\.?\s*(?:3|0|08)\b", low):
        family, grade = "fe37", "ст3"
    elif re.search(r"\bлист\b|\bsheet\b|\bsteel\b|\bсталь\b", low) and not re.search(
            r"титан|\btitanium\b|бронз|\bbronze\b|никел|\bnickel\b", low):
        family, grade = "fe37", "ст3"

    if mirror:
        family = "zerk"
    annotations = [label] if label else []
    if mirror:
        annotations.append("зерк")
    if china:
        annotations.append("Китай")
    return {"family": family, "grade": grade, "film_possible": film_possible,
            "mirror": mirror, "china": china, "label": ", ".join(annotations)}
