"""Chicago author-date 文献条目格式化器（杂志/期刊与专著两类）。"""

from .common import (Build, add_italic_title, author_list, doi_of, period,
                     year_of)


def _journal(entry, b):
    year = year_of(entry)
    b.add(f"{author_list(entry.get('authors') or [], ', and ', ', and ')} {year}. ")
    b.add(f'"{period(entry.get("title") or "").rstrip(".")}." ')
    journal = entry.get("journal") or ""
    vol = entry.get("volume") or ""
    issue = entry.get("issue") or ""
    pages = entry.get("pages") or ""
    if journal:
        b.add(journal, italic=True)
        if vol:
            b.add(" ")
            b.add(vol, italic=True)
        if issue:
            b.add(f" ({issue})")
        if pages:
            b.add(f": {pages}")
        b.add(".")
    doi = doi_of(entry)
    if doi:
        b.add(f" https://doi.org/{doi}")
    return b.done()


def _book(entry, b):
    year = year_of(entry)
    b.add(f"{author_list(entry.get('authors') or [], ', and ', ', and ')} {year}. ")
    add_italic_title(b, entry.get("title") or "")
    pub = entry.get("publisher") or ""
    if pub:
        b.add(" " + period(pub))
    return b.done()


def format_entry(entry, style_id=""):
    b = Build()
    slot = entry.get("slot") or "other"
    if slot == "journal":
        return _journal(entry, b)
    if slot == "book":
        return _book(entry, b)
    return None, []
