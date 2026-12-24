"""Γράφει ΜΟΝΟ στα κελιά εισαγωγής του ΑΝΑΛΥΤΙΚΑ, πειράζοντας απευθείας το XML,
ώστε να μένουν ανέπαφα μακροεντολές, λίστες, κουμπιά, πίνακες και τύποι."""
import datetime as dt, io, re, zipfile
import openpyxl
from lxml import etree

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
COLS = "ABCDEFGHIJK"
Q = lambda t: f"{{{NS}}}{t}"

def lists(data):
    """Βρίσκει τους πίνακες της ΒΑΣΗ από τις επικεφαλίδες τους, όχι από θέση ή όνομα."""
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    if "ΒΑΣΗ" not in wb.sheetnames or "ΑΝΑΛΥΤΙΚΑ" not in wb.sheetnames:
        raise ValueError("Λείπει το φύλλο ΒΑΣΗ ή το ΑΝΑΛΥΤΙΚΑ.")
    formulas = openpyxl.load_workbook(io.BytesIO(data))["ΑΝΑΛΥΤΙΚΑ"]
    if "A16" not in str(formulas["A8"].value):
        raise ValueError("Το ΑΝΑΛΥΤΙΚΑ έχει άλλη διάταξη (οι ζυγίσεις δεν ξεκινούν στη γραμμή 16).")
    ws = wb["ΒΑΣΗ"]
    tables = []
    for name in ws.tables:
        head, *rows = [[c.value for c in r] for r in ws[ws.tables[name].ref]]
        tables.append([dict(zip([str(h).strip() for h in head], r)) for r in rows])
    def having(*names):
        for t in tables:
            for n in names:
                if t and n in t[0]:
                    return t, n
        return [], None
    table, key = having("ΠΡΟΙΟΝ", "ΠΡΟΪΟΝ")
    products = {r[key]: {"weight": r.get("ΒΑΡΟΣ"), "mean": r.get("ΜΕΣΟ ΒΑΡΟΣ")}
                for r in table if r[key]}
    if not products:
        raise ValueError("Δεν βρέθηκε πίνακας με στήλη ΠΡΟΙΟΝ στη ΒΑΣΗ.")
    def column(*names):
        t, n = having(*names)
        return [r[n] for r in t if r[n]]
    return products, column("ME", "ΜΕ"), column("ΕΤΙΚΕΤΕΣ")

def _set(root, ref, value):
    n = int(re.sub(r"\D", "", ref))
    sd = root.find(Q("sheetData"))
    row = sd.find(f"{Q('row')}[@r='{n}']")
    if row is None:
        row = etree.Element(Q("row"), r=str(n))
        later = [x for x in sd if int(x.get("r")) > n]
        later[0].addprevious(row) if later else sd.append(row)
    cell = row.find(f"{Q('c')}[@r='{ref}']")
    if cell is None:
        if value is None:
            return
        cell = etree.Element(Q("c"), r=ref)
        model = sd.find(f"{Q('row')}[@r='16']/{Q('c')}[@r='{ref[0]}16']")
        if model is not None and model.get("s"):
            cell.set("s", model.get("s"))
        later = [x for x in row if x.get("r")[0] > ref[0]]
        later[0].addprevious(cell) if later else row.append(cell)
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)
    if isinstance(value, str) and value:
        cell.set("t", "inlineStr")
        etree.SubElement(etree.SubElement(cell, Q("is")), Q("t")).text = value
    elif isinstance(value, (int, float)):
        etree.SubElement(cell, Q("v")).text = str(value)

def fill(data, date, columns):
    """columns: έως 11 dict με product, extra, label, weighings."""
    if len(columns) > len(COLS):
        raise ValueError("Το ΑΝΑΛΥΤΙΚΑ χωράει έως 11 προϊόντα.")
    zin = zipfile.ZipFile(io.BytesIO(data))
    book = etree.fromstring(zin.read("xl/workbook.xml"))
    rels = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rid = next(s.get(RID) for s in book.iter(Q("sheet")) if s.get("name") == "ΑΝΑΛΥΤΙΚΑ")
    path = "xl/" + next(r.get("Target") for r in rels if r.get("Id") == rid).split("xl/")[-1]
    root = etree.fromstring(zin.read(path))
    last = max([int(r.get("r")) for r in root.iter(Q("row"))] +
               [15 + len(c["weighings"]) for c in columns])
    _set(root, "B2", (date - dt.date(1899, 12, 30)).days)
    for i, col in enumerate(COLS):
        c = columns[i] if i < len(columns) else {}
        for r, key in ((12, "product"), (13, "extra"), (14, "label")):
            _set(root, f"{col}{r}", c.get(key))
        w = c.get("weighings", [])
        for j, r in enumerate(range(16, last + 1)):  # καθαρίζει και την προηγούμενη ημέρα
            _set(root, f"{col}{r}", w[j] if j < len(w) else None)
    calc = book.find(Q("calcPr"))
    calc.set("fullCalcOnLoad", "1")  # το Excel ξαναϋπολογίζει στο άνοιγμα
    new = {path: root, "xl/workbook.xml": book}
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for item in zin.infolist():
            z.writestr(item, etree.tostring(new[item.filename], xml_declaration=True,
                       encoding="UTF-8", standalone=True) if item.filename in new
                       else zin.read(item))
    return out.getvalue()
