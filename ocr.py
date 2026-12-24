"""Βρίσκει τα κελιά των πινάκων στο σκαν και διαβάζει κάθε αριθμό με Tesseract."""
import base64
from concurrent.futures import ThreadPoolExecutor
import cv2, numpy as np, pypdfium2 as pdfium, pytesseract

def lattice(values, gap):
    groups = []
    for v in sorted(values):
        if groups and v - groups[-1][-1] < gap:
            groups[-1].append(v)
        else:
            groups.append([v])
    return [int(np.median(g)) for g in groups]

def cells(img):
    """Επιστρέφει λίστα πινάκων. Κάθε πίνακας = κομμάτια εικόνας, στήλη-στήλη."""
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_MEAN_C, cv2.THRESH_BINARY_INV, 31, 6)
    line = lambda w, h: cv2.morphologyEx(bw, cv2.MORPH_OPEN, np.ones((h, w), np.uint8))
    H, W = gray.shape
    grid = cv2.dilate(line(W // 40, 1) | line(1, H // 70), np.ones((5, 5), np.uint8))
    # μόνο το μπλε στυλό: φεύγουν οι τυπωμένες γραμμές και οι σημειώσεις με μολύβι
    hsv = cv2.cvtColor(img, cv2.COLOR_BGR2HSV)
    ink = ((hsv[:, :, 1] > 50) & (gray < 215)).astype(np.uint8) * 255
    tables = cv2.findContours(grid, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)[0]
    result = []
    for t in sorted(tables, key=lambda c: cv2.boundingRect(c)[1]):
        x, y, w, h = cv2.boundingRect(t)
        if w < W * 0.5 or h < H * 0.05:
            continue
        holes = cv2.findContours(255 - grid[y:y+h, x:x+w], cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)[0]
        boxes = [(x + a, y + b, c, d) for a, b, c, d in map(cv2.boundingRect, holes)
                 if W * 0.07 < c < W * 0.16 and H * 0.012 < d < H * 0.035]
        if not boxes:
            continue
        # συμπληρώνει κελιά που δεν έκλεισαν: ο πίνακας είναι κανονικό πλέγμα
        cw, ch = (int(np.median([b[i] for b in boxes])) for i in (2, 3))
        boxes = [(a, b, cw, ch) for a in lattice([b[0] for b in boxes], cw / 2)
                 for b in lattice([b[1] for b in boxes], ch / 2)]
        found, closed = [], set()  # κάθε στήλη γεμίζει από πάνω: σταματά στο πρώτο κενό
        for a, b, c, d in boxes:
            if a in closed:
                continue
            crop = ink[b-4:b+d+4, a:a+c]
            xs = np.where(crop.sum(axis=0) > 255 * 2)[0]
            if len(xs) and xs[-1] - xs[0] > c * 0.35 and (crop > 0).mean() > 0.02:
                found.append((crop, img[b-4:b+d+4, a:a+c]))
            else:
                closed.add(a)
        if found:
            result.append(found)
    return result

def read(cell):
    crop, original = cell
    big = cv2.resize(255 - crop, None, fx=2, fy=2, interpolation=cv2.INTER_CUBIC)
    big = cv2.copyMakeBorder(big, 20, 20, 20, 20, cv2.BORDER_CONSTANT, value=255)
    text = pytesseract.image_to_string(big, config="--psm 7 -c tessedit_char_whitelist=0123456789")
    digits = "".join(ch for ch in text if ch.isdigit())
    if len(digits) == 5 and digits[0] == "2":  # το χειρόγραφο 1 μοιάζει με 2
        digits = "1" + digits[1:]
    value = int(digits) if digits and 5000 <= int(digits) <= 20000 else None
    png = cv2.imencode(".png", original)[1].tobytes()
    return {"εικόνα": "data:image/png;base64," + base64.b64encode(png).decode(), "γρ": value}

def extract(pdf):
    tables = []
    for page in pdfium.PdfDocument(pdf):
        img = cv2.cvtColor(np.array(page.render(scale=300 / 72).to_pil().convert("RGB")), cv2.COLOR_RGB2BGR)
        tables += cells(img)
    with ThreadPoolExecutor(4) as pool:
        return [list(pool.map(read, t)) for t in tables]
