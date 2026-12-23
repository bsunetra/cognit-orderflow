"""Dynamic per-tenant WhatsApp chat parser for Cognit OrderFlow (by Cognit AI)."""
import re
from datetime import datetime
from difflib import SequenceMatcher

SYN = {
    "kabab": "kebab",
    "sheekh": "seekh",
    "chili": "chilli",
    "meatball": "meat ball",
    "lollypop": "lollipop",
    "franks": "frankfurter",
    "veg": "veggie",
}
STOP = set(
    "hi hello sir anna bro pls plz please send need want venum vennum anuppunga order of the for and also tomorrow today kindly we i me x good morning evening thanks thank ok okay".split()
)
HEAD = re.compile(
    r"^\[?(\d{1,2}/\d{1,2}/\d{2,4}),?\s+(\d{1,2}:\d{2}(?::\d{2})?(?:\s?[APap]\.?[Mm]\.?)?)\]?\s*(?:-\s)?(.*)$"
)
QTY = re.compile(
    r"\b(\d+(?:\.\d+)?)\s*(kgs?|kilos?|packets?|packs?|pkts?|box(?:es)?|cartons?|ctns?|pcs|pieces|nos)?\b",
    re.I,
)


def _words(text: str):
    text = text.lower()
    for a, b in SYN.items():
        text = re.sub(rf"\b{a}\b", b, text)
    out = [w[:-1] if len(w) > 3 and w.endswith("s") else w for w in re.findall(r"[a-z]+", text)]
    return [w for w in out if w not in STOP]


def _match(text: str, catalog: list[str]):
    q = _words(text)
    if not q:
        return []
    hits = []
    for p in catalog:
        pw = _words(p)
        if not pw:
            continue
        if sorted(q) == sorted(pw):
            return [p]
        if all(max(SequenceMatcher(None, w, x).ratio() for x in pw) >= 0.8 for w in q):
            hits.append(p)
    return hits


def _messages_from_text(content: str):
    msg = None
    for raw_line in content.splitlines():
        line = raw_line.replace("\u200e", "").replace("\u202f", " ").strip()
        if not line:
            continue
        h = HEAD.match(line)
        if h:
            if msg:
                yield msg
            name, sep, body = h[3].partition(": ")
            msg = [h[1], h[2], name, [body]] if sep else None
        elif msg:
            msg[3].append(line)
    if msg:
        yield msg


def normalize_chat_date(date_str: str) -> str:
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%m/%d/%Y", "%m/%d/%y"):
        try:
            return datetime.strptime(date_str.strip(), fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return date_str.strip()


def parse_whatsapp_text(content: str, catalog: list[str], own_names: set[str] | None = None):
    """Parse WhatsApp exported chat text against a specific business's product catalog."""
    own = {n.lower() for n in (own_names or set())}
    results = []
    for date_raw, _time, sender, lines in _messages_from_text(content):
        if sender.lower() in own:
            continue
        client = sender.strip()
        iso_date = normalize_chat_date(date_raw)
        for line in lines:
            c = re.match(r"(?:client|shop|party)\s*[:\-]\s*(.+)", line, re.I)
            if c:
                client = c[1].strip()
                continue
            cleaned = re.sub(r"^\s*(?:\d+[.)]\s+|[-*•]\s*)", "", line)
            change = re.search(r"\b(cancel|instead|change|remove|not|no)\b", cleaned, re.I)
            for part in re.split(r",|&|\+|\band\b", cleaned):
                found = list(QTY.finditer(part))
                q = next((m for m in found if m[2]), found[-1] if found else None)
                if len(found) > 1:
                    times = re.search(r"[x*]\s*(\d+)", part)
                    if times:
                        q = QTY.search(part, times.start(1))
                hits = _match(QTY.sub(" ", part), catalog)
                if not q and not hits and not change:
                    continue
                qty = float(q[1]) if q else None
                unit = (q[2] or "").lower() if q else ""
                issue = reply = ""
                if change:
                    issue, reply = "Change/cancel request", "Please confirm your final order."
                elif not hits:
                    issue, reply = "Product not recognised", f'Which product did you mean by "{part.strip()}"?'
                elif len(hits) > 1:
                    issue, reply = "Ambiguous product", "Which one: " + " / ".join(hits) + "?"
                elif qty is None:
                    issue, reply = "Quantity missing", f"How many packs of {hits[0]}?"
                elif re.match("box|carton|ctn|pc|piece|nos", unit):
                    issue, reply = f"Unit '{unit}' needs conversion", f"How many packs of {hits[0]}?"
                elif len(found) > 1 and not re.search(r"[x*]\s*\d", part):
                    issue, reply = "Two numbers", f"Please confirm quantity of {hits[0]}."

                raw_qty = ""
                if found:
                    raw_qty = (
                        q[0].strip()
                        if len(found) == 1
                        else part[found[0].start() : found[-1].end()].strip()
                    )
                if change:
                    prod_name = cleaned
                else:
                    prod_name = (
                        hits[0]
                        if len(hits) == 1
                        else re.sub(
                            r"^(?:(?:need|send|want|please|pls)\s+)+",
                            "",
                            QTY.sub("", part).strip(" -:*"),
                            flags=re.I,
                        )
                    )
                results.append(
                    {
                        "date": iso_date,
                        "date_display": date_raw,
                        "client": client,
                        "product": prod_name,
                        "quantity_num": qty if not re.match("box|carton|ctn|pc|piece|nos", unit) else None,
                        "quantity_text": raw_qty or (str(int(qty)) if qty and qty.is_integer() else str(qty or "")),
                        "needs_review": bool(issue),
                        "note": f"{issue}. {reply} (Message: {cleaned})" if issue else "",
                    }
                )
    return results
