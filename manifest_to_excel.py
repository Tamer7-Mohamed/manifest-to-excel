# ===================== إضافات النسخة السريعة (بتتنادى من الصفحة) =====================
import json
from openpyxl import Workbook
from openpyxl.styles import Font

_pdf = None
_BAD = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def open_pdf(path):
    global _pdf
    if _pdf is not None:
        try:
            _pdf.close()
        except Exception:
            pass
    _pdf = pdfplumber.open(path)
    return len(_pdf.pages)


def process(a, b):
    """يقرأ الصفحات [a, b) ويرجّع البلوكات JSON.
    أول بلوك ممكن يكون orphan = تكملة بوليصة بدأت في الدفعة اللي قبلها."""
    blocks, cur = [], None
    for n in range(a, b):
        page = _pdf.pages[n]
        lines = page_lines(page)
        page.flush_cache()
        hi = next((i for i, l in enumerate(lines) if "MARKS" in l and "QUANTITY" in l), None)
        if hi is None:
            continue
        cut = lines[hi].index("QUANTITY")
        for l in lines[hi + 1:]:
            if not l.strip() or re.match(r"^\s*-{10,}\s*$", l) \
                    or re.match(r"^\s*DOCUMENT\b", l) or "CONTINUED" in l:
                continue
            left, right = l[:cut], l[cut:]
            if BL_RE.match(left):
                cur = {"left": [], "right": []}
                blocks.append(cur)
            elif cur is None:
                cur = {"left": [], "right": [], "orphan": True}
                blocks.append(cur)
            cur["left"].append(left)
            cur["right"].append(right)
    return json.dumps(blocks)


def finish(parts_json):
    """يجمّع الدفعات بالترتيب، يلزق البلوكات المقسومة، يعمل parse ويكتب /tmp/out.xlsx."""
    blocks = []
    for part in json.loads(parts_json):
        for b in json.loads(part):
            if b.get("orphan"):
                if blocks:
                    blocks[-1]["left"] += b["left"]
                    blocks[-1]["right"] += b["right"]
            else:
                blocks.append(b)
    if not blocks:
        raise ValueError("ما لقيتش بوالص في الملف. اتأكد إنه PDF بنص حقيقي.")

    summaries, details, errors = [], [], []
    for b in blocks:
        try:
            s, d = parse_block(b)
            summaries.append(s)
            details.extend(d)
        except Exception as e:
            errors.append({"First line": b["left"][0].strip()[:80], "Error": repr(e)})

    wb = Workbook()
    sheets = [("Manifest", summaries), ("Containers", details)]
    if errors:
        sheets.append(("Errors", errors))
    for i, (name, rows) in enumerate(sheets):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = name
        if not rows:
            continue
        heads = list(rows[0].keys())
        widths = [len(h) for h in heads]
        ws.append(heads)
        for r in rows:
            vals = []
            for k, h in enumerate(heads):
                v = r.get(h, "")
                if isinstance(v, str):
                    v = _BAD.sub("", v)
                widths[k] = max(widths[k], len(str(v)))
                vals.append(v)
            ws.append(vals)
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for k, w in enumerate(widths):
            ws.column_dimensions[ws.cell(row=1, column=k + 1).column_letter].width = min(w + 2, 60)
    wb.save("/tmp/out.xlsx")
    return json.dumps([len(summaries), len(details), len(errors)])
# =====================================================================================
