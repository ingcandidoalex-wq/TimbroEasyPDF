"""Test dei collegamenti (link): normalizzazione URL, motore materialize_links (crea/aggiorna/toglie i veri
link PDF delle caselle collegate, lasciando intatti quelli già presenti), coordinate su pagina ruotata, e il
giro nell'app (rilevamento, Ctrl+clic che apre un indirizzo o salta a una pagina, salvataggio che mantiene i link)."""
import shutil
import sys
import tkinter as tk
from pathlib import Path

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
from comune import WORK  # noqa: E402
import pymupdf  # noqa: E402
import timbro_pdf as tp  # noqa: E402

tp.LICENSE_VERSION = 0
CFG = WORK / "cfg_link"
shutil.rmtree(CFG, ignore_errors=True)
CFG.mkdir()
tp.CONFIG_DIR, tp.CONFIG_FILE = CFG, CFG / "config.json"
tp.STAMPS_DIR, tp.OLD_STAMP_FILE = CFG / "timbri", CFG / "timbro.png"
tp.set_dpi_awareness()


def testo_collegato(page, origin, link, text="LINK"):
    """Scrive una casella di testo con un collegamento (come fa l'app) e restituisce il PlacedText."""
    params = {"text": text, "font": "Helvetica", "size": 14, "color": "#000000",
              "origin": list(origin), "rotate": page.rotation, "link": link}
    tp.insert_text_box(page, params, None, "helv")
    return tp.placed_texts(page)[-1]


# ---------------------------------------------------------------- 1. normalize_url
assert tp.normalize_url("www.esempio.it") == "https://www.esempio.it"
assert tp.normalize_url("  https://x.it/a  ") == "https://x.it/a"
assert tp.normalize_url("nome@posta.it") == "mailto:nome@posta.it"
assert tp.normalize_url("HTTP://X.IT") == "HTTP://X.IT"
assert tp.normalize_url("") == "" and tp.normalize_url(None) == ""
print("1. normalize_url OK")

# ---------------------------------------------------------------- 2. materialize_links: crea, marca, non duplica
doc = pymupdf.open()
page = doc.new_page(width=300, height=400)
testo_collegato(page, (40, 120), "www.esempio.it/a")
# un link "esterno" già presente, che NON va toccato
page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(40, 300, 260, 320), "uri": "https://esterno.it"})
tp.materialize_links(doc)
d = pymupdf.open("pdf", doc.tobytes())                       # rilettura realistica dai byte
links = d[0].get_links()
nostri = [lk for lk in links if tp.our_link(d, lk)]
esterni = [lk for lk in links if not tp.our_link(d, lk)]
assert len(nostri) == 1 and nostri[0]["uri"] == "https://www.esempio.it/a", nostri
assert len(esterni) == 1 and esterni[0]["uri"] == "https://esterno.it", esterni
print("2. materialize_links crea il nostro link e lascia l'esterno OK")

# idempotenza: rifarlo non duplica
tp.materialize_links(d)
d2 = pymupdf.open("pdf", d.tobytes())
assert len([lk for lk in d2[0].get_links() if tp.our_link(d2, lk)]) == 1, "non deve duplicare il nostro link"
assert len(d2[0].get_links()) == 2, d2[0].get_links()
print("3. materialize_links idempotente (nessun doppione) OK")

# togliendo il collegamento dalla casella, il link sparisce ma l'esterno resta
d3 = pymupdf.open("pdf", d2.tobytes())
pg = d3[0]
t = tp.placed_texts(pg)[0]
tp.replace_placed_text(pg, t, dict(t.params, link=""), None, "helv")
tp.materialize_links(d3)
d3b = pymupdf.open("pdf", d3.tobytes())
assert [lk for lk in d3b[0].get_links() if tp.our_link(d3b, lk)] == [], "senza link la casella non deve avere annotazioni nostre"
assert len([lk for lk in d3b[0].get_links()]) == 1, "l'esterno deve restare"
print("4. togliere il collegamento rimuove solo il nostro link OK")

# ---------------------------------------------------------------- 5. coordinate su pagina ruotata
docr = pymupdf.open()
pr = docr.new_page(width=300, height=400)
t = testo_collegato(pr, (40, 120), "www.ruota.it")
pr.set_rotation(90)
# il riquadro memorizzato è NON ruotato; il link PDF va inserito con quello, e get_links lo rende ruotato
rect_unrot = pymupdf.Rect(tp.placed_texts(pr)[0].params["rect"])
tp.materialize_links(docr)
dr = pymupdf.open("pdf", docr.tobytes())
atteso = rect_unrot * dr[0].rotation_matrix
got = dr[0].get_links()[0]["from"]
assert abs(got.x0 - atteso.x0) < 1 and abs(got.y0 - atteso.y0) < 1, (got, atteso)
print("5. link corretto su pagina ruotata OK")

# ---------------------------------------------------------------- 6. app: rilevamento, Ctrl+clic, salvataggio
root = tk.Tk()
root.geometry("900x1200+40+40")
app = tp.App(root)

src = CFG / "con_link.pdf"
d = pymupdf.open()
d.new_page(width=300, height=400)
d.new_page(width=300, height=400)                            # pagina 2 per il link interno
p0 = d[0]                                                    # ri-preso dopo aver creato tutte le pagine
tl = testo_collegato(p0, (40, 120), "www.esempio.it/clic")   # il nostro link di testo
p0.insert_link({"kind": pymupdf.LINK_GOTO, "page": 1, "from": pymupdf.Rect(40, 300, 260, 320),
                "to": pymupdf.Point(0, 0)})                   # link interno "vai a pagina 2"
rect_testo = tp.placed_texts(p0)[0].rect                     # riquadro (vista) del testo collegato
src.write_bytes(d.tobytes())

assert app.open_file(str(src)) is True
app.scroll_mode = "single"
app.set_zoom_mode("page")
root.update()

# rilevamento: due link sulla pagina 0 (il nostro di testo + il "vai a pagina")
infos = app._links_on(0)
assert len(infos) == 2, infos
assert any(a["kind"] == pymupdf.LINK_URI and a["uri"] == "https://www.esempio.it/clic" for a in infos), infos
assert any(a["kind"] == pymupdf.LINK_GOTO and a["page"] == 1 for a in infos), infos
print("6. _links_on rileva link di testo + interno OK")


def ev(px, py, state=0):
    ox, oy = app.page_origin
    z = app.cur_zoom
    r = app.doc[app.current].rect
    return type("E", (), {"x": ox + (px - r.x0) * z, "y": oy + (py - r.y0) * z, "state": state})()


cx, cy = (rect_testo.x0 + rect_testo.x1) / 2, (rect_testo.y0 + rect_testo.y1) / 2
hit = app._link_hit(ev(cx, cy).x, ev(cx, cy).y)
assert hit and hit[1]["uri"] == "https://www.esempio.it/clic", hit
print("7. _link_hit trova il link sotto il mouse OK")

# Ctrl+clic su un indirizzo web: chiede conferma e apre il browser (entrambi finti)
aperti = []
import webbrowser  # noqa: E402
webbrowser.open = lambda u, *a, **k: aperti.append(u)
tp.messagebox.askyesno = lambda *a, **k: True
app._on_press(ev(cx, cy, state=0x0004))
assert aperti == ["https://www.esempio.it/clic"], aperti
print("8. Ctrl+clic apre l'indirizzo web OK")

# Ctrl+clic sul link interno: salta a pagina 2 (indice 1)
app.go_to(0)
app._on_press(ev(150, 310, state=0x0004))
assert app.current == 1, f"doveva saltare a pagina 2, current={app.current}"
print("9. Ctrl+clic sul link interno salta a pagina 2 OK")

# salvataggio: i link restano nel file salvato, senza doppioni
out = CFG / "salvato.pdf"
assert app._save_to(str(out)) is True
dd = pymupdf.open(str(out))
nostri = [lk for lk in dd[0].get_links() if tp.our_link(dd, lk)]
esterni = [lk for lk in dd[0].get_links() if not tp.our_link(dd, lk)]
assert len(nostri) == 1 and nostri[0]["uri"] == "https://www.esempio.it/clic", nostri
assert any(lk["kind"] == pymupdf.LINK_GOTO for lk in esterni), esterni
# dopo il salvataggio l'app rilegge il file: la vista non deve mostrare doppioni
# (il nostro link arriva dai parametri della casella, non dall'annotazione marcata)
assert len(app._links_on(0)) == 2, app._links_on(0)
print("10. salvataggio mantiene i link senza doppioni OK")

root.destroy()
print("TUTTI I TEST OK")
