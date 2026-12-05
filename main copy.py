from tkinter import *
from tkinter import filedialog
import os
import json
from logika import *
from docx import *
import html

window = Tk()
window.title("Moodle")
#window.geometry('1270x720')
lista_nowych_pytan=[]
rql = []
def akcja_zapisz():
    global rql
    wpisany_tekst = input_text.get("1.0", END).strip()
    pytania = questions_convert(wpisany_tekst)
    #print("Zapisano, przechodzę do podglądu...")
    #text_box.config(text=pytania)
    card = card_Create(qlc,pytania)
    pokaz_strone("Podglad") # Przełączenie strony po kliknięciu
    #print(pytania)
    rql = pytania



    
import base64
import xml.etree.ElementTree as ET

def dodaj_zdjecie(rodzic, img):
    """Dopina element <zdjecie> z Base64 do podanego rodzica."""
    elem = ET.SubElement(rodzic, "zdjecie")
    elem.set("nazwa", img.name)
    elem.set("encoding", "base64")
    elem.text = base64.b64encode(img.data).decode("ascii")


import base64
import html
import xml.etree.ElementTree as ET


def _html_tekst(tekst):
    return html.escape(tekst or "").replace("\n", "<br>")


def _pobierz_base64_ze_zdjecia(obraz):
    """Używa Twojej dodaj_zdjecie() na elemencie tymczasowym i wyciąga z niego base64."""
    tmp = ET.Element("tmp")
    dodaj_zdjecie(tmp, obraz)  # Twoja istniejąca funkcja, bez zmian

    for el in tmp.iter():
        kandydaci = [el.text] + list(el.attrib.values())
        for c in kandydaci:
            if c and len(c.strip()) > 100:
                try:
                    base64.b64decode(c.strip(), validate=True)
                    return c.strip()
                except Exception:
                    continue

    print("UWAGA: nie znaleziono base64 po dodaj_zdjecie:",
          ET.tostring(tmp, encoding="unicode")[:300])
    return None


def _dodaj_tekst_z_obrazem(parent, tekst, obraz, nazwa_bazowa):
    html_tresc = _html_tekst(tekst)
    dane_b64 = None
    nazwa_pliku = None

    if obraz is not None and obraz != "":
        dane_b64 = _pobierz_base64_ze_zdjecia(obraz)
        if dane_b64:
            surowe = base64.b64decode(dane_b64)
            rozszerzenie = ".jpg" if surowe[:2] == b"\xff\xd8" else ".png"
            nazwa_pliku = f"{nazwa_bazowa}{rozszerzenie}"
            html_tresc += f'<br><img src="@@PLUGINFILE@@/{nazwa_pliku}" alt="" />'

    ET.SubElement(parent, "text").text = html_tresc

    if dane_b64:
        f_el = ET.SubElement(parent, "file", name=nazwa_pliku, path="/", encoding="base64")
        f_el.text = dane_b64


def xml_create(pytania, sciezka="baza_pytan_moodle.xml"):
    root = ET.Element("quiz")
    ostatnia_kategoria = None

    for i, q in enumerate(pytania, start=1):
        kategoria = q.category if q.category else "brak kategorii"
        if kategoria != ostatnia_kategoria:
            kat_q = ET.SubElement(root, "question", type="category")
            kat_el = ET.SubElement(kat_q, "category")
            ET.SubElement(kat_el, "text").text = f"$course$/top/{kategoria}"
            ostatnia_kategoria = kategoria

        # Zliczanie poprawnych odpowiedzi, by określić tryb (single / multichoice)
        liczba_poprawnych = sum(1 for a in q.answers if a.is_correct)
        wiele_poprawnych = liczba_poprawnych > 1

        elem_q = ET.SubElement(root, "question", type="multichoice")

        nazwa = (q.content or f"Pytanie {i}").strip().replace("\n", " ")[:60]
        ET.SubElement(ET.SubElement(elem_q, "name"), "text").text = nazwa

        qtext = ET.SubElement(elem_q, "questiontext", format="html")
        _dodaj_tekst_z_obrazem(qtext, q.content, q.image, f"q{i}")

        ET.SubElement(ET.SubElement(elem_q, "generalfeedback", format="html"), "text")
        ET.SubElement(elem_q, "defaultgrade").text = "1.0"
        ET.SubElement(elem_q, "penalty").text = "0.3333333"
        ET.SubElement(elem_q, "hidden").text = "0"
        ET.SubElement(elem_q, "single").text = "false" if wiele_poprawnych else "true"
        ET.SubElement(elem_q, "shuffleanswers").text = "true"
        ET.SubElement(elem_q, "answernumbering").text = "abc"

        for j, a in enumerate(q.answers, start=1):
            # Zabezpieczenie przed brakiem poprawnej odpowiedzi (brak dzielenia przez zero)
            if liczba_poprawnych == 0:
                fraction = "0"
            elif not wiele_poprawnych:
                # Jednokrotny wybór
                fraction = "100" if a.is_correct else "0"
            else:
                # Wielokrotny wybór (wymagane punkty ułamkowe i punkty ujemne za błędy)
                udzial = round(100 / liczba_poprawnych, 5)
                fraction = str(udzial) if a.is_correct else str(-udzial)

            elem_a = ET.SubElement(elem_q, "answer", fraction=fraction, format="html")
            _dodaj_tekst_z_obrazem(elem_a, a.text, a.image, f"q{i}_a{j}")
            ET.SubElement(ET.SubElement(elem_a, "feedback", format="html"), "text")

    tree = ET.ElementTree(root)
    ET.indent(tree)
    tree.write(sciezka, encoding="utf-8", xml_declaration=True)
def akcja_wczytaj_docx():
    global rql

    sciezka = filedialog.askopenfilename(
        title="Wybierz plik Word",
        filetypes=[("Dokument Word", "*.docx")]
    )

    # użytkownik zamknął okno bez wyboru -> pusty string
    if not sciezka or not os.path.exists(sciezka):
        return

    pytania = docx_questions_convert(sciezka)     # ścieżka, nie tekst
    if not pytania:
        print("Nie znaleziono pytań w pliku", flush=True)
        return

    card_Create(qlc, pytania)
    pokaz_strone("Podglad")
    rql = pytania

# --- 1. HEADER ---
header = Frame(window, bg="#4a90e2", height=80)
header.pack(side=TOP, fill=X)
header.pack_propagate(False)
Label(header, text="HEADER", font=("Arial Bold", 20), bg="#4a90e2", fg="white").pack(pady=20)
lista = Listbox(header, height=80)
lista.pack()
lista.insert(END, "znak1")
lista.insert(END, "znak2")

# --- 2. FOOTER ---
footer = Frame(window, bg="#333333", height=50)
footer.pack(side=BOTTOM, fill=X)
footer.pack_propagate(False)
Label(footer, text="FOOTER", font=("Arial", 12), bg="#333333", fg="white").pack(pady=12)

# --- ŚRODKOWY KONTENER ---
content_frame = Frame(window, bg="white")
content_frame.pack(side=TOP, fill=BOTH, expand=True)

# --- 3. SIDEBAR ---
sidebar = Frame(content_frame, bg="#e0e0e0", width=250)
sidebar.pack(side=LEFT, fill=Y)
sidebar.pack_propagate(False)
Label(sidebar, text="SIDEBAR", font=("Arial", 16), bg="#e0e0e0").pack(pady=20)

# --- 4. MAIN (Kontener na dynamiczne strony) ---
main_content = Frame(content_frame, bg="#f5f6fa",)
main_content.pack(side=LEFT, fill=BOTH, expand=True)

# Słownik na strony
strony = {}

def pokaz_strone(nazwa):
    for strona in strony.values():
        strona.pack_forget()
    strony[nazwa].pack(fill=BOTH, expand=True)

def bte(con):
    for que in con.winfo_children():
        que.destroy()
    pokaz_strone('Edytor')

def test():
    input_text.insert("1.0", "Testowa treść:\nZła\n*Dobra\nZła\n")

# --- STRONA 1: Edytor ---
strona_edytor = Frame(main_content, bg="#f5f6fa")
input_text = Text(strona_edytor, bg="white", fg="black", width=50)
input_text.pack(anchor='n', fill=BOTH, expand=True, padx=(20, 150), pady=(20, 20))
Sub_button = Button(strona_edytor, text="Dalej", command=akcja_zapisz, bg="#4a90e2", fg="red", font=("Arial", 12))
Sub_button.pack(anchor='center', pady=10)
Test_button = Button(strona_edytor, text="Testowe Dane", command=test, bg="#4a90e2", fg="red", font=("Arial", 12))
Test_button.pack(anchor='center', pady=10)
Button(strona_edytor, text="Wczytaj DOCX", command=akcja_wczytaj_docx).pack()
strony["Edytor"] = strona_edytor

# --- STRONA 2: Podgląd ---
strona_podglad = Frame(main_content, bg="#f5f6fa", pady=20)
Label(strona_podglad, text="Podgląd pytań", font=("Arial", 16), bg="#f5f6fa").pack(pady=10)

# --- dolny panel: nawigacja + przyciski ---
panel_przyciskow = Frame(strona_podglad, bg="#f5f6fa")
panel_przyciskow.pack(side="bottom", pady=10)

# --- kontener z przewijaniem poziomym i pionowym ---
qlc_kontener = Frame(strona_podglad, bg="#FAFAFA")
qlc_kontener.pack(side="top", fill="both", expand=True, padx=20, pady=10)

qlc_scroll_x = Scrollbar(qlc_kontener, orient="horizontal")
qlc_scroll_x.pack(side="bottom", fill="x")

qlc_scroll_y = Scrollbar(qlc_kontener, orient="vertical")
qlc_scroll_y.pack(side="right", fill="y")

qlc_canvas = Canvas(qlc_kontener, bg="#FAFAFA", highlightthickness=0,
                    xscrollcommand=qlc_scroll_x.set,
                    yscrollcommand=qlc_scroll_y.set)
qlc_canvas.pack(side="left", fill="both", expand=True)
qlc_scroll_x.config(command=qlc_canvas.xview)
qlc_scroll_y.config(command=qlc_canvas.yview)

qlc = Frame(qlc_canvas, bg="#FAFAFA")
qlc_okno = qlc_canvas.create_window((0, 0), window=qlc, anchor="nw")


def _qlc_aktualizuj_region(event=None):
    qlc.update_idletasks()
    szer = max(qlc.winfo_reqwidth(), qlc_canvas.winfo_width())
    wys = max(qlc.winfo_reqheight(), qlc_canvas.winfo_height())
    qlc_canvas.itemconfigure(qlc_okno, width=szer, height=wys)
    qlc_canvas.configure(scrollregion=(0, 0, szer, wys))


qlc.bind("<Configure>", _qlc_aktualizuj_region)
qlc_canvas.bind("<Configure>", _qlc_aktualizuj_region)

# --- stan podglądu ---
stan_podgladu = {"idx": 0}
etykieta_licznik = Label(panel_przyciskow, text="0 / 0", bg="#f5f6fa", font=("Arial", 12))


def pokaz_pytanie(idx):
    """Czyści qlc i rysuje pytanie o danym indeksie."""
    for w in qlc.winfo_children():
        w.destroy()

    if not rql:
        Label(qlc, text="Brak pytań", bg="#FAFAFA").pack(padx=20, pady=20)
        etykieta_licznik.config(text="0 / 0")
        return

    idx = max(0, min(idx, len(rql) - 1))
    stan_podgladu["idx"] = idx

    card_jedna(qlc, rql[idx])

    etykieta_licznik.config(text=f"{idx + 1} / {len(rql)}")
    qlc_canvas.xview_moveto(0)
    qlc_canvas.yview_moveto(0)
    _qlc_aktualizuj_region()


def nastepne(event=None):
    if stan_podgladu["idx"] < len(rql) - 1:
        pokaz_pytanie(stan_podgladu["idx"] + 1)


def poprzednie(event=None):
    if stan_podgladu["idx"] > 0:
        pokaz_pytanie(stan_podgladu["idx"] - 1)


# strzałki na klawiaturze
okno_glowne = strona_podglad.winfo_toplevel()
okno_glowne.bind("<Right>", nastepne)
okno_glowne.bind("<Left>", poprzednie)


# przewijanie: Shift + kółko = poziomo, samo kółko = pionowo
def _qlc_przewin(event):
    qlc_canvas.xview_scroll(-1 if event.delta > 0 else 1, "units")


def _qlc_przewin_pion(event):
    qlc_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")


qlc_canvas.bind("<Enter>", lambda e: (
    qlc_canvas.bind_all("<Shift-MouseWheel>", _qlc_przewin),
    qlc_canvas.bind_all("<MouseWheel>", _qlc_przewin_pion)))
qlc_canvas.bind("<Leave>", lambda e: (
    qlc_canvas.unbind_all("<Shift-MouseWheel>"),
    qlc_canvas.unbind_all("<MouseWheel>")))

# --- przyciski ---
Button(panel_przyciskow, text="◀", command=poprzednie).pack(side="left", padx=5)
etykieta_licznik.pack(side="left", padx=10)
Button(panel_przyciskow, text="▶", command=nastepne).pack(side="left", padx=5)

Button(panel_przyciskow, text="Wróć", borderwidth=0, highlightthickness=0, bg="#F00",
       command=lambda: bte(qlc)).pack(side="left", padx=(30, 10))
Button(panel_przyciskow, text="Generuj", borderwidth=0, highlightthickness=0, bg="#F00",
       command=lambda: xml_create(rql)).pack(side="left", padx=10)

strony["Podglad"] = strona_podglad


# Pokazujemy stronę startową
pokaz_strone("Edytor")

window.mainloop()




## Doaj wywołanie do przycisku !