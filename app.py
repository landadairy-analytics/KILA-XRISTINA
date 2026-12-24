import base64, datetime as dt, json, os, statistics
import anthropic, pandas as pd, streamlit as st
import excel_io

MODEL = os.getenv("CLAUDE_MODEL", "claude-opus-5-6")

def num(t):
    return {"anyOf": [{"type": t}, {"type": "null"}]}

def obj(p):
    return {"type": "object", "properties": p, "required": list(p), "additionalProperties": False}

def schema(products, extras, labels):
    pick = lambda v: {"anyOf": [{"type": "string", "enum": v}, {"type": "null"}]}
    return obj({"date": {"type": "string", "description": "YYYY-MM-DD"},
        "blocks": {"type": "array", "items": obj({
            "title": {"type": "string"}, "product": pick(products), "extra": pick(extras),
            "label": pick(labels), "note_kg": num("number"),
            "weighings": {"type": "array", "items": {"type": "integer"}}})}})

PROMPT = """Σκαναρισμένα χειρόγραφα φύλλα παραγωγής τυροκομείου.
- Κάθε πίνακας με τίτλο είναι ένα προϊόν. Ίδιος τίτλος σε συνέχεια = το ίδιο προϊόν (ένωσέ τα).
- weighings: όλοι οι αριθμοί των κελιών σε γραμμάρια, στήλη-στήλη. '14.100' = 14100.
- Το χειρόγραφο '1' συχνά μοιάζει με '2' (π.χ. '24900' σημαίνει 14900).
- product: διάλεξε από τη λίστα με βάση το βάρος στον τίτλο. 'φυτικό' = GRILICIOUS, αλλιώς GRILL CHEESE.
- extra: π.χ. 'με δυόσμο' = ΔΥΟΣΜΟ. label: η ετικέτα του τίτλου, π.χ. PAPAS = ΠΑΠΑΣ.
- title: ο τίτλος όπως γράφεται. note_kg: τα kg της σημείωσης δίπλα στον πίνακα, αλλιώς null.
- Αγνόησε γραφή που φαίνεται από την πίσω σελίδα."""

def extract(pdf, spec):
    client = anthropic.Anthropic()
    doc = {"type": "document", "source": {"type": "base64", "media_type": "application/pdf",
                                          "data": base64.b64encode(pdf).decode()}}
    with client.messages.stream(
        model=MODEL, max_tokens=32000,
        output_config={"format": {"type": "json_schema", "schema": spec}},
        messages=[{"role": "user", "content": [doc, {"type": "text", "text": PROMPT}]}],
    ) as stream:
        msg = stream.get_final_message()
    if msg.stop_reason != "end_turn":
        raise RuntimeError(f"Η ανάγνωση δεν ολοκληρώθηκε ({msg.stop_reason}).")
    return json.loads("".join(b.text for b in msg.content if b.type == "text"))

def clean(v, cast):
    return None if pd.isna(v) else cast(v)

st.set_page_config(page_title="Παραγωγή τυροκομείου", layout="wide")
st.title("Ημερήσια παραγωγή: σκαν → Excel")
book = st.file_uploader("Το Excel σας (.xlsm)", type="xlsm")
scan = st.file_uploader("Σκαναρισμένο φύλλο (PDF)", type="pdf")
if not (book and scan):
    st.stop()
data = book.getvalue()
products, extras, labels = excel_io.lists(data)

if st.button("Ανάγνωση φύλλου"):
    try:
        with st.spinner("Διαβάζω το φύλλο..."):
            st.session_state.res = extract(scan.getvalue(), schema(list(products), extras, labels))
            st.session_state.scan = scan.file_id
    except Exception as e:
        st.error(f"Σφάλμα: {e}")
if st.session_state.get("scan") != scan.file_id:
    st.stop()

res, k = st.session_state.res, scan.file_id
try:
    default = dt.date.fromisoformat(res["date"])
except ValueError:
    default = None
date = st.date_input("Ημερομηνία παραγωγής", default, format="DD/MM/YYYY", key=f"d{k}")

def choose(title, options, value, key):
    opts = [""] + list(options)
    return st.selectbox(title, opts, opts.index(value) if value in opts else 0, key=key)

columns = []
for i, b in enumerate(res["blocks"]):
    st.subheader(b["title"])
    c1, c2, c3 = st.columns(3)
    with c1:
        product = choose("Προϊόν", products, b["product"], f"p{k}{i}")
    with c2:
        extra = choose("Με", extras, b["extra"], f"e{k}{i}")
    with c3:
        label = choose("Ετικέτα", labels, b["label"], f"l{k}{i}")
    with st.expander("Ζυγίσεις (γρ.)"):
        table = st.data_editor(pd.DataFrame({"γρ": b["weighings"]}), num_rows="dynamic", key=f"t{k}{i}")
    g = [int(v) for v in table["γρ"].dropna()]
    columns.append({"product": product, "extra": extra, "label": label, "weighings": g})
    if product and g:
        p = products[product]
        trace = round(sum(g) / 1000, 1)
        pieces = int(trace / p["mean"] * 1000 + 0.5)
        kg = pieces * p["weight"]
        st.write(f"{len(g)} ζυγίσεις · ιχνηλασιμότητα {trace} kg · {pieces} τεμ. · {kg:.1f} kg")
        if b["note_kg"] and abs(kg - b["note_kg"]) > 1:
            st.warning(f"Το χαρτί σημειώνει {b['note_kg']} kg. Ελέγξτε τις ζυγίσεις.")
        med = statistics.median(g)
        odd = [f"α/α {n}: {v}" for n, v in enumerate(g, 1) if abs(v - med) > 0.2 * med]
        if odd:
            st.warning("Ύποπτες ζυγίσεις: " + ", ".join(odd))

ready = date and columns and all(c["product"] for c in columns)
if not ready:
    st.info("Συμπληρώστε ημερομηνία και προϊόν σε όλους τους πίνακες.")
elif st.checkbox("Έλεγξα τα στοιχεία με το χαρτί", key=f"ok{k}"):
    st.download_button("Λήψη συμπληρωμένου Excel", excel_io.fill(data, date, columns),
                       file_name=f"{date:%Y-%m-%d}_{book.name}")
