import os
import sys
import base64
import html
from pathlib import Path
import xml.etree.ElementTree as ET
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import customtkinter as ctk
from PIL import Image as PILImage, ImageTk
from docx import *
from logika import *

try:
    from AppKit import NSApplication, NSImage
    MA_APPKIT = True
except ImportError:
    MA_APPKIT = False


def resource_path(relative_path: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative_path


# --- ORYGINALNA LOGIKA GENEROWANIA XML ---

def dodaj_zdjecie(rodzic, img):
    """Dopina element <zdjecie> z Base64 do podanego rodzica."""
    elem = ET.SubElement(rodzic, "zdjecie")
    elem.set("nazwa", img.name)
    elem.set("encoding", "base64")
    elem.text = base64.b64encode(img.data).decode("ascii")


def _html_tekst(tekst):
    return html.escape(tekst or "").replace("\n", "<br>")


def _pobierz_base64_ze_zdjecia(obraz):
    """Używa Twojej dodaj_zdjecie() na elemencie tymczasowym i wyciąga z niego base64."""
    tmp = ET.Element("tmp")
    dodaj_zdjecie(tmp, obraz)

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

        typ_pytania = getattr(q, "qtype", "multichoice")
        elem_q = ET.SubElement(root, "question", type=typ_pytania)

        domyslna_nazwa = f"Opis {i}" if typ_pytania == "description" else f"Pytanie {i}"
        nazwa = (q.content or domyslna_nazwa).strip().replace("\n", " ")[:60]
        ET.SubElement(ET.SubElement(elem_q, "name"), "text").text = nazwa

        qtext = ET.SubElement(elem_q, "questiontext", format="html")
        _dodaj_tekst_z_obrazem(qtext, q.content, q.image, f"q{i}")

        ET.SubElement(ET.SubElement(elem_q, "generalfeedback", format="html"), "text")

        if typ_pytania == "description":
            ET.SubElement(elem_q, "defaultgrade").text = "0.0000000"
            ET.SubElement(elem_q, "penalty").text = "0.0000000"
            ET.SubElement(elem_q, "hidden").text = "0"
            continue

        liczba_poprawnych = sum(1 for a in q.answers if a.is_correct)
        wiele_poprawnych = liczba_poprawnych > 1

        ET.SubElement(elem_q, "defaultgrade").text = "1.0"
        ET.SubElement(elem_q, "penalty").text = "0.3333333"
        ET.SubElement(elem_q, "hidden").text = "0"
        ET.SubElement(elem_q, "single").text = "false" if wiele_poprawnych else "true"
        ET.SubElement(elem_q, "shuffleanswers").text = "true"
        ET.SubElement(elem_q, "answernumbering").text = "abc"

        for j, a in enumerate(q.answers, start=1):
            if liczba_poprawnych == 0:
                fraction = "0"
            elif not wiele_poprawnych:
                fraction = "100" if a.is_correct else "0"
            else:
                udzial = round(100 / liczba_poprawnych, 5)
                fraction = str(udzial) if a.is_correct else str(-udzial)

            elem_a = ET.SubElement(elem_q, "answer", fraction=fraction, format="html")
            _dodaj_tekst_z_obrazem(elem_a, a.text, a.image, f"q{i}_a{j}")
            ET.SubElement(ET.SubElement(elem_a, "feedback", format="html"), "text")

    tree = ET.ElementTree(root)
    ET.indent(tree)
    tree.write(sciezka, encoding="utf-8", xml_declaration=True)


def _uzupelnij_po_wpisaniu(pytania):
    """Uzupełnia dziedziczenie kategorii (#) i pierwszą poprawną odpowiedź dla tekstu wpisanego ręcznie."""
    ostatnia_kat = None
    for q in pytania:
        if q.category and str(q.category).strip():
            ostatnia_kat = str(q.category).strip()
        elif ostatnia_kat:
            q.category = ostatnia_kat

        if q.answers and not any(a.is_correct for a in q.answers):
            q.answers[0].is_correct = True

    return pytania


# --- KLASY GUI ---

class Menu(tk.Menu):
    def __init__(self, app):
        super().__init__(app)
        file_menu = tk.Menu(self, tearoff=0)
        file_menu.add_command(label="Open (.docx)", command=app.akcja_wczytaj_docx)
        file_menu.add_command(label="Wstaw dane testowe", command=app.akcja_dane_testowe)
        file_menu.add_separator()
        file_menu.add_command(label="Zamknij", command=app.destroy)
        self.add_cascade(label="File", menu=file_menu)


class Header(ctk.CTkFrame):
    def __init__(self, app):
        super().__init__(app, corner_radius=8)
        self.app = app

        con = ctk.CTkFrame(self, fg_color="transparent")
        con.pack(expand=True, fill="x")

        btn_style = dict(
            text="",
            corner_radius=30,
            width=34,
            height=34,
            font=("Arial", 14, "bold"),
            border_width=0,
            fg_color=("#E5E7EB", "#27272A"),
            hover_color=("#D1D5DB", "#3F3F46"),
            text_color=("#111827", "#F4F4F5"),
        )

        ctk.CTkButton(
            con,
            image=app.help_icon,
            command=self.help_open,
            cursor="hand2",
            **btn_style
        ).pack(side="right", pady=6, padx=(3, 40))

        ctk.CTkButton(
            con,
            image=app.docx_icon,
            command=app.akcja_wczytaj_docx,
            cursor="hand2",
            **btn_style
        ).pack(side="right", pady=6, padx=3)

        self.btn_next = ctk.CTkButton(
            con,
            state="disabled",
            cursor="arrow",
            image=app.next_icon,
            command=app.akcja_zapisz,
            **btn_style
        )
        self.btn_next.pack(side="right", pady=6, padx=3)

        self.pack(fill="x", padx=13, pady=(15, 5))

    def help_open(self):
        if hasattr(self, "okno_pomocy") and self.okno_pomocy.winfo_exists():
            self.okno_pomocy.lift()
            self.okno_pomocy.focus_force()
            return

        okno = ctk.CTkToplevel(self)
        self.okno_pomocy = okno
        okno.title("Pomoc — Generator Moodle XML")
        okno.geometry("620x520")
        okno.resizable(False, False)

        zakladki = ctk.CTkTabview(okno)
        zakladki.pack(expand=True, fill="both", padx=15, pady=(10, 5))

        tab_skladnia = zakladki.add("Składnia pytań")
        tab_word = zakladki.add("Plik Word (.docx)")
        tab_moodle = zakladki.add("Import w Moodle")

        self.help_imgs = []

        def dodaj_obraz_do_zakladki(tab, sciezka_light, sciezka_dark, opis, wymiary=(540, 320)):
            scroll = ctk.CTkScrollableFrame(tab, fg_color="transparent")
            scroll.pack(expand=True, fill="both")

            plik_light = resource_path(sciezka_light)
            plik_dark = resource_path(sciezka_dark)

            if plik_light.exists() or plik_dark.exists():
                img_l = PILImage.open(plik_light if plik_light.exists() else plik_dark)
                img_d = PILImage.open(plik_dark if plik_dark.exists() else plik_light)

                ctk_img = ctk.CTkImage(light_image=img_l, dark_image=img_d, size=wymiary)
                self.help_imgs.append(ctk_img)
                ctk.CTkLabel(scroll, text="", image=ctk_img).pack(pady=(10, 8))
            else:
                ctk.CTkLabel(
                    scroll,
                    text=f"[Brak plików:\n{sciezka_light}\n{sciezka_dark}]",
                    fg_color=("#E5E7EB", "#27272A"),
                    corner_radius=8,
                    width=wymiary[0],
                    height=180
                ).pack(pady=(10, 8))

            ctk.CTkLabel(
                scroll,
                text=opis,
                justify="left",
                wraplength=530,
                font=("Arial", 13)
            ).pack(anchor="w", padx=10, pady=(4, 10))

        dodaj_obraz_do_zakladki(
            tab_skladnia,
            "icon/help_skladnia_light.png",
            "icon/help_skladnia_dark.png",
            "• # tworzy kategorię w Moodle\n• : na końcu zamyka treść pytania\n• * oznacza poprawną odpowiedź"
        )

        dodaj_obraz_do_zakladki(
            tab_word,
            "icon/help_word_light.png",
            "icon/help_word_dark.png",
            "Wklej zdjęcie w akapicie bezpośrednio pod pytaniem lub pod wybraną odpowiedzią — parser osadzi je automatycznie w pliku XML."
        )

        dodaj_obraz_do_zakladki(
            tab_moodle,
            "icon/help_moodle_light.png",
            "icon/help_moodle_dark.png",
            "W kursie Moodle wejdź w: Baza pytań ➔ Import ➔ Format Moodle XML, przeciągnij wygenerowany plik i kliknij Importuj."
        )

        ctk.CTkButton(
            okno,
            text="Zamknij",
            width=120,
            command=okno.destroy,
            cursor="hand2"
        ).pack(pady=(5, 12))

        okno.lift()
        okno.focus_force()


class Container(ctk.CTkFrame):
    def __init__(self, app):
        super().__init__(app, fg_color="transparent")
        self.app = app
        self.stan_podgladu = {"idx": 0}

        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=2)
        self.rowconfigure(0, weight=1)

        # --- KOLUMNA 0: Lewy panel (drzewo kategorii i pytań) ---
        self.lewy_panel = ctk.CTkScrollableFrame(self, fg_color=("#f5f5f5", "#2f2f2f"))
        self.lewy_panel.grid(row=0, column=0, sticky="nesw", padx=(0, 10))
        ctk.CTkLabel(
            self.lewy_panel,
            text="Brak Pytań",
            font=("Arial", 14)
        ).pack(pady=30)

        # --- KOLUMNA 1: Wymienne widoki (ctkf <-> podglad_frame) ---
        self._zbuduj_ctkf()
        self._zbuduj_podglad_frame()

        self.pokaz_widok("ctkf")
        self.pack(expand=True, fill="both", padx=13, pady=10)

    def _zbuduj_ctkf(self):
        self.ctkf = ctk.CTkFrame(self, fg_color="transparent")
        self.ctkf.grid(row=0, column=1, sticky="nesw", padx=30, pady=20)

        self.btn_dalej = ctk.CTkButton(
            self.ctkf,
            state="disabled",
            text="Przejdź dalej",
            cursor="arrow",
            image=self.app.next_icon,
            compound="right",
            command=self.app.akcja_zapisz,
            corner_radius=30,
            height=45,
            font=("Arial", 14, "bold"),
            border_width=0,
            fg_color=("#E5E7EB", "#27272A"),
            hover_color=("#D1D5DB", "#3F3F46"),
            text_color=("#111827", "#F4F4F5"),
        )
        self.btn_dalej.pack(side="bottom", pady=(15, 0))

        self.input_text = tk.Text(
            self.ctkf,
            borderwidth=0.5,
            font=("Arial", 16, "normal"),
            width=40,
            height=10
        )
        self.input_text.pack(side="top", expand=True, fill="both")

        self.input_text.bind("<KeyRelease>", self._sprawdz_tekst)
        self.input_text.bind("<<Paste>>", lambda e: self.after(10, self._sprawdz_tekst))

    def _zbuduj_podglad_frame(self):
        self.podglad_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.podglad_frame.grid(row=0, column=1, sticky="nesw", padx=30, pady=20)

        ctk.CTkLabel(
            self.podglad_frame,
            text="Podgląd pytań",
            font=("Arial", 18, "bold")
        ).pack(side="top", pady=(0, 10))

        panel_przyciskow = ctk.CTkFrame(self.podglad_frame, fg_color="transparent")
        panel_przyciskow.pack(side="bottom", pady=(10, 0), fill="x")

        ctk.CTkButton(
            panel_przyciskow, text="◀", width=40, cursor="hand2", command=self.poprzednie
        ).pack(side="left", padx=5)

        self.etykieta_licznik = ctk.CTkLabel(
            panel_przyciskow, text="0 / 0", font=("Arial", 13, "bold")
        )
        self.etykieta_licznik.pack(side="left", padx=10)

        ctk.CTkButton(
            panel_przyciskow, text="▶", width=40, cursor="hand2", command=self.nastepne
        ).pack(side="left", padx=5)

        ctk.CTkButton(
            panel_przyciskow,
            text="Generuj",
            cursor="hand2",
            fg_color="#16A34A",
            hover_color="#15803D",
            command=self.dailog_win
        ).pack(side="right", padx=5)

        ctk.CTkButton(
            panel_przyciskow,
            text="Wróć",
            cursor="hand2",
            fg_color="#DC2626",
            hover_color="#B91C1C",
            command=self.bte
        ).pack(side="right", padx=5)

        qlc_kontener = tk.Frame(self.podglad_frame, bg="#FAFAFA")
        qlc_kontener.pack(side="top", fill="both", expand=True)

        qlc_scroll_x = ttk.Scrollbar(qlc_kontener, orient="horizontal")
        qlc_scroll_x.pack(side="bottom", fill="x")

        qlc_scroll_y = ttk.Scrollbar(qlc_kontener, orient="vertical")
        qlc_scroll_y.pack(side="right", fill="y")

        self.qlc_canvas = tk.Canvas(
            qlc_kontener,
            bg="#FAFAFA",
            highlightthickness=0,
            xscrollcommand=qlc_scroll_x.set,
            yscrollcommand=qlc_scroll_y.set
        )
        self.qlc_canvas.pack(side="left", fill="both", expand=True)
        qlc_scroll_x.config(command=self.qlc_canvas.xview)
        qlc_scroll_y.config(command=self.qlc_canvas.yview)

        self.qlc = tk.Frame(self.qlc_canvas, bg="#FAFAFA")
        self.qlc_okno = self.qlc_canvas.create_window((0, 0), window=self.qlc, anchor="nw")

        self.qlc.bind("<Configure>", self._qlc_aktualizuj_region)
        self.qlc_canvas.bind("<Configure>", self._qlc_aktualizuj_region)

        self.qlc_canvas.bind("<Enter>", lambda e: (
            self.qlc_canvas.bind_all("<Shift-MouseWheel>", self._qlc_przewin),
            self.qlc_canvas.bind_all("<MouseWheel>", self._qlc_przewin_pion)))
        self.qlc_canvas.bind("<Leave>", lambda e: (
            self.qlc_canvas.unbind_all("<Shift-MouseWheel>"),
            self.qlc_canvas.unbind_all("<MouseWheel>")))

    def dailog_win(self):
        if not self.app.rql:
            return

        sciezka = filedialog.asksaveasfilename(
            title="Zapisz plik XML dla Moodle",
            initialfile="baza pytań.xml",
            defaultextension=".xml",
            filetypes=[("Plik Moodle XML", "*.xml"), ("Wszystkie pliki", "*.*")]
        )

        if sciezka:
            liczba_pytan = len(self.app.rql)
            xml_create(self.app.rql, sciezka)

            self.app.rql = []
            self.input_text.delete("1.0", "end")
            self._sprawdz_tekst()
            self.aktualizuj_liste_boczna()
            self.bte()

            self.app.pokaz_toast("Sukces!", f"Wyeksportowano {liczba_pytan} pytań do XML")

    def _qlc_aktualizuj_region(self, event=None):
        self.qlc.update_idletasks()
        szer = max(self.qlc.winfo_reqwidth(), self.qlc_canvas.winfo_width())
        wys = max(self.qlc.winfo_reqheight(), self.qlc_canvas.winfo_height())
        self.qlc_canvas.itemconfigure(self.qlc_okno, width=szer, height=wys)
        self.qlc_canvas.configure(scrollregion=(0, 0, szer, wys))

    def _qlc_przewin(self, event):
        self.qlc_canvas.xview_scroll(-1 if event.delta > 0 else 1, "units")

    def _qlc_przewin_pion(self, event):
        self.qlc_canvas.yview_scroll(-1 if event.delta > 0 else 1, "units")

    def _sprawdz_tekst(self, event=None):
        czy_jest_tekst = bool(self.input_text.get("1.0", "end-1c").strip())
        self.app.ustaw_stan_przyciskow_dalej(czy_jest_tekst)

    def pokaz_widok(self, nazwa: str):
        if nazwa == "ctkf":
            self.ctkf.tkraise()
        elif nazwa == "podglad_frame":
            self.pokaz_pytanie(0)
            self.podglad_frame.tkraise()

    def aktualizuj_liste_boczna(self):
        """Buduje zwijane drzewo kategorii i pytań w lewym panelu."""
        for w in self.lewy_panel.winfo_children():
            w.destroy()

        if not self.app.rql:
            ctk.CTkLabel(self.lewy_panel, text="Brak Pytań", font=("Arial", 14)).pack(pady=30)
            return

        kategorie = {}
        for idx, q in enumerate(self.app.rql):
            kat = q.category if q.category else "brak kategorii"
            kategorie.setdefault(kat, []).append((idx, q))

        ctk.CTkLabel(
            self.lewy_panel,
            text=f"Kategorie ({len(kategorie)}) • Pytania ({len(self.app.rql)})",
            font=("Arial", 13, "bold"),
            text_color=("#4B5563", "#9CA3AF")
        ).pack(pady=(10, 8), padx=10, anchor="w")

        for kat, lista_pytan in kategorie.items():
            sekcja = ctk.CTkFrame(self.lewy_panel, fg_color="transparent")
            sekcja.pack(fill="x", padx=4, pady=2)

            dzieci_frame = ctk.CTkFrame(sekcja, fg_color="transparent")
            dzieci_frame.pack(fill="x", padx=(18, 0))

            stan = {"otwarte": True}

            def przelacz(frame=dzieci_frame, st=stan, nazwa=kat, ile=len(lista_pytan), btn_ref=None):
                if st["otwarte"]:
                    frame.pack_forget()
                    st["otwarte"] = False
                    btn_ref.configure(text=f"▸  📁 {nazwa} ({ile})")
                else:
                    frame.pack(fill="x", padx=(18, 0))
                    st["otwarte"] = True
                    btn_ref.configure(text=f"▾  📂 {nazwa} ({ile})")

            btn_kat = ctk.CTkButton(
                sekcja,
                text=f"▾  📂 {kat} ({len(lista_pytan)})",
                anchor="w",
                font=("Arial", 13, "bold"),
                fg_color=("#E5E7EB", "#27272A"),
                hover_color=("#D1D5DB", "#3F3F46"),
                text_color=("#111827", "#F4F4F5"),
                height=30
            )
            btn_kat.pack(before=dzieci_frame, fill="x", pady=(0, 2))
            btn_kat.configure(
                command=lambda f=dzieci_frame, s=stan, k=kat, n=len(lista_pytan), b=btn_kat: przelacz(f, s, k, n, b)
            )

            for global_idx, q in lista_pytan:
                skrot = (q.content or f"Pytanie {global_idx + 1}").strip().split("\n")[0][:28]
                ctk.CTkButton(
                    dzieci_frame,
                    text=f"📄 {global_idx + 1}. {skrot}...",
                    anchor="w",
                    font=("Arial", 12),
                    height=26,
                    fg_color="transparent",
                    text_color=("#1F2937", "#E5E7EB"),
                    hover_color=("#E5E7EB", "#3F3F46"),
                    command=lambda idx=global_idx: self._otworz_pytanie_z_listy(idx)
                ).pack(fill="x", pady=1)

    def _otworz_pytanie_z_listy(self, idx):
        self.podglad_frame.tkraise()
        self.pokaz_pytanie(idx)

    def pokaz_pytanie(self, idx):
        for w in self.qlc.winfo_children():
            w.destroy()

        if not self.app.rql:
            tk.Label(self.qlc, text="Brak pytań", bg="#FAFAFA").pack(padx=20, pady=20)
            self.etykieta_licznik.configure(text="0 / 0")
            return

        idx = max(0, min(idx, len(self.app.rql) - 1))
        self.stan_podgladu["idx"] = idx

        card_jedna(self.qlc, self.app.rql[idx])

        self.etykieta_licznik.configure(text=f"{idx + 1} / {len(self.app.rql)}")
        self.qlc_canvas.xview_moveto(0)
        self.qlc_canvas.yview_moveto(0)
        self._qlc_aktualizuj_region()

    def nastepne(self, event=None):
        if self.stan_podgladu["idx"] < len(self.app.rql) - 1:
            self.pokaz_pytanie(self.stan_podgladu["idx"] + 1)

    def poprzednie(self, event=None):
        if self.stan_podgladu["idx"] > 0:
            self.pokaz_pytanie(self.stan_podgladu["idx"] - 1)

    def bte(self):
        for que in self.qlc.winfo_children():
            que.destroy()
        self.pokaz_widok("ctkf")


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Moodle XML Generator")
        self.geometry("950x650")
        self.minsize(800, 650)

        icon_path = resource_path("icon/icon2.png")
        if icon_path.exists():
            if MA_APPKIT:
                self.after(
                    10,
                    lambda: NSApplication.sharedApplication().setApplicationIconImage_(
                        NSImage.alloc().initWithContentsOfFile_(str(icon_path))
                    )
                )
            else:
                self._win_icon = ImageTk.PhotoImage(PILImage.open(icon_path))
                self.after(200, lambda: self.iconphoto(False, self._win_icon))

        self.rql = []

        self.next_icon = ctk.CTkImage(
            light_image=PILImage.open(resource_path("icon/next_light.png")),
            dark_image=PILImage.open(resource_path("icon/next_dark.png")),
            size=(20, 20)
        )
        self.docx_icon = ctk.CTkImage(
            light_image=PILImage.open(resource_path("icon/file_light.png")),
            dark_image=PILImage.open(resource_path("icon/file_dark.png")),
            size=(20, 20)
        )
        self.help_icon = ctk.CTkImage(
            light_image=PILImage.open(resource_path("icon/help_light.png")),
            dark_image=PILImage.open(resource_path("icon/help_dark.png")),
            size=(20, 20)
        )

        self.header = Header(self)
        self.container = Container(self)
        self.configure(menu=Menu(self))

        self.bind("<Right>", self._klawisz_prawo)
        self.bind("<Left>", self._klawisz_lewo)

        self.mainloop()

    def _klawisz_prawo(self, event):
        if self.focus_get() != self.container.input_text:
            self.container.nastepne()

    def _klawisz_lewo(self, event):
        if self.focus_get() != self.container.input_text:
            self.container.poprzednie()

    def ustaw_stan_przyciskow_dalej(self, aktywny: bool):
        stan = "normal" if aktywny else "disabled"
        kursor = "hand2" if aktywny else "arrow"
        self.container.btn_dalej.configure(state=stan, cursor=kursor)
        self.header.btn_next.configure(state=stan, cursor=kursor)

    def akcja_zapisz(self):
        wpisany_tekst = self.container.input_text.get("1.0", "end-1c").strip()
        pytania = _uzupelnij_po_wpisaniu(questions_convert(wpisany_tekst))
        self.rql = pytania
        self.container.aktualizuj_liste_boczna()
        self.container.pokaz_widok("podglad_frame")

    def akcja_wczytaj_docx(self):
        sciezka = filedialog.askopenfilename(
            title="Wybierz plik Word",
            filetypes=[("Dokument Word", "*.docx")]
        )

        if not sciezka or not os.path.exists(sciezka):
            return

        pytania = docx_questions_convert(sciezka)
        if not pytania:
            print("Nie znaleziono pytań w pliku", flush=True)
            return

        self.rql = pytania
        self.container.aktualizuj_liste_boczna()
        self.container.pokaz_widok("podglad_frame")

    def akcja_dane_testowe(self):
        self.container.pokaz_widok("ctkf")
        self.container.input_text.delete("1.0", "end")
        self.container.input_text.insert("1.0", "Testowa treść:\nZła\n*Dobra\nZła\n")
        self.container._sprawdz_tekst()

    def pokaz_toast(self, tekst: str = "Sukces!", podtytul: str = "Plik XML jest gotowy", czas_ms: int = 2000):
        """Wysuwa z samej góry okna kwadratową kartę sukcesu z zielonym pierścieniem i ptaszkiem."""
        tryb_ciemny = ctk.get_appearance_mode() == "Dark"
        tlo_karta = "#18181B" if tryb_ciemny else "#FFFFFF"

        karta = ctk.CTkFrame(
            self,
            width=260,
            height=225,
            fg_color=("#FFFFFF", "#18181B"),
            border_width=2,
            border_color=("#BBF7D0", "#166534"),
            corner_radius=26
        )
        karta.pack_propagate(False)

        rozmiar = 100
        canvas = tk.Canvas(
            karta,
            width=rozmiar,
            height=rozmiar,
            bg=tlo_karta,
            highlightthickness=0
        )
        canvas.pack(pady=(24, 10))

        poswiata = "#052E16" if tryb_ciemny else "#DCFCE7"
        canvas.create_oval(4, 4, rozmiar - 4, rozmiar - 4, outline="", fill=poswiata)

        wypelnienie = "#064E3B" if tryb_ciemny else "#F0FDF4"
        canvas.create_oval(13, 13, rozmiar - 13, rozmiar - 13, outline="#22C55E", width=5, fill=wypelnienie)

        canvas.create_line(
            34, 51, 46, 64, 69, 36,
            fill="#22C55E",
            width=6,
            capstyle="round",
            joinstyle="round"
        )

        lbl_tytul = ctk.CTkLabel(
            karta,
            text=tekst,
            font=("Arial", 21, "bold"),
            text_color=("#111827", "#FAFAFA")
        )
        lbl_tytul.pack(pady=(0, 3))

        lbl_podtytul = ctk.CTkLabel(
            karta,
            text=podtytul,
            font=("Arial", 13),
            text_color=("#6B7280", "#A1A1AA"),
            wraplength=225
        )
        lbl_podtytul.pack(padx=12)

        stan = {"y": -230, "zamkniete": False}
        karta.place(relx=0.5, y=stan["y"], anchor="n")
        karta.lift()

        def wysun():
            if stan["zamkniete"] or not karta.winfo_exists():
                return
            if stan["y"] < 24:
                stan["y"] = min(24, stan["y"] + 16)
                karta.place_configure(y=stan["y"])
                self.after(10, wysun)
            else:
                self.after(czas_ms, schowaj)

        def schowaj(event=None):
            if stan["zamkniete"] or not karta.winfo_exists():
                return
            if stan["y"] > -230:
                stan["y"] -= 16
                karta.place_configure(y=stan["y"])
                self.after(10, schowaj)
            else:
                stan["zamkniete"] = True
                karta.destroy()

        for w in (karta, canvas, lbl_tytul, lbl_podtytul):
            w.bind("<Button-1>", schowaj)

        wysun()


if __name__ == "__main__":
    App()