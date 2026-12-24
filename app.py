import pandas as pd, streamlit as st
import excel_io, ocr

st.set_page_config(page_title="Παραγωγή τυροκομείου", layout="wide")
st.title("Ημερήσια παραγωγή: σκαν → Excel")
book = st.file_uploader("Το Excel σας (.xlsm)", type="xlsm")
scan = st.file_uploader("Σκαναρισμένο φύλλο (PDF)", type="pdf")
if not (book and scan):
    st.stop()
data = book.getvalue()
try:
    products, extras, labels = excel_io.lists(data)
except ValueError as e:
    st.error(str(e))
    st.stop()

if st.button("Ανάγνωση φύλλου"):
    with st.spinner("Διαβάζω το φύλλο..."):
        st.session_state.res = ocr.extract(scan.getvalue())
        st.session_state.scan = scan.file_id
if st.session_state.get("scan") != scan.file_id:
    st.stop()

k = scan.file_id
st.warning("Το Tesseract διαβάζει λάθος τους περισσότερους χειρόγραφους αριθμούς. "
           "Ελέγξτε ΚΑΘΕ τιμή με την εικόνα δίπλα της.")
date = st.date_input("Ημερομηνία παραγωγής", None, format="DD/MM/YYYY", key=f"d{k}")

merged, missing, unnamed = {}, 0, False
for i, cells in enumerate(st.session_state.res):
    st.subheader(f"Πίνακας {i + 1}")
    names = [c.selectbox(t, [""] + list(o), key=f"{t}{k}{i}") for c, t, o in
             zip(st.columns(3), ("Προϊόν", "Με", "Ετικέτα"), (products, extras, labels))]
    table = st.data_editor(
        pd.DataFrame(cells).astype({"γρ": "Int64"}), key=f"t{k}{i}", row_height=50, hide_index=False,
        disabled=["εικόνα"], column_config={"εικόνα": st.column_config.ImageColumn(width="medium")})
    values = [int(v) for v in table["γρ"].dropna()]
    missing += len(table) - len(values)
    unnamed = unnamed or not names[0]
    merged.setdefault(tuple(names), []).extend(values)  # ίδιο προϊόν σε δύο πίνακες = μία στήλη
    total = sum(values) / 1000
    st.write(f"{len(values)}/{len(table)} τιμές · {total:.1f} kg ιχνηλασιμότητα")
    odd = [f"γραμμή {n}: {v}" for n, v in enumerate(table["γρ"]) if pd.notna(v) and not 8000 <= v <= 17000]
    if odd:
        st.warning("Ύποπτες τιμές: " + ", ".join(odd))

columns = [{"product": p, "extra": e, "label": l, "weighings": w} for (p, e, l), w in merged.items()]
if not date or unnamed or missing:
    st.info(f"Για τη λήψη: ημερομηνία, προϊόν σε κάθε πίνακα και καμία κενή τιμή (λείπουν {missing}).")
elif len(columns) > 11:
    st.error("Το ΑΝΑΛΥΤΙΚΑ χωράει έως 11 προϊόντα.")
elif st.checkbox("Έλεγξα όλες τις τιμές με τις εικόνες", key=f"ok{k}"):
    st.download_button("Λήψη συμπληρωμένου Excel", excel_io.fill(data, date, columns),
                       file_name=f"{date:%Y-%m-%d}_{book.name}")
