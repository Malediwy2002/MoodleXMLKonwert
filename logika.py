import os
import io
import json
from dataclasses import dataclass, field
from typing import List, Optional
from tkinter import *
import xml.etree.ElementTree as ET
from docx import Document
from PIL import Image as PILImage, ImageTk


NAZWA_BAZY = "baza_pytan.json"
corrent_char = '*'


@dataclass
class Image:
    name: str
    data: bytes


@dataclass
class Answer:
    text: str
    is_correct: bool = False
    image: Optional[Image] = None


@dataclass
class Question:
    content: str
    category: str
    answers: List[Answer] = field(default_factory=list)
    image: Optional[Image] = None
    qtype: str = "multichoice"

    def add_answer(self, text: str, is_correct: bool = False, image: Optional[Image] = None):
        odp = Answer(text=text, is_correct=is_correct, image=image)
        self.answers.append(odp)
        return odp


def _czy_description_linia(linia: str):
    """Sprawdza pojedynczą linię [Treść] lub [Treść]: i zwraca treść bez nawiasów albo None."""
    s = linia.strip()
    if s.startswith('[') and s.endswith(']:'):
        return s[1:-2].strip()
    if s.startswith('[') and s.endswith(']'):
        return s[1:-1].strip()
    return None


def _domyslna_poprawna(pytania):
    """Jeśli pytanie multichoice nie ma poprawnej odpowiedzi, pierwsza zostaje poprawna."""
    for q in pytania:
        if q.qtype == "description":
            q.answers = []
            continue

        q.answers = [a for a in q.answers if a.text or a.image]

        if q.answers and not any(a.is_correct for a in q.answers):
            q.answers[0].is_correct = True
            print(f"Uwaga: brak poprawnej odpowiedzi w: {q.content!r}, ustawiono pierwszą", flush=True)
    return pytania


def questions_convert(tresc):
    tresc = tresc.strip()
    if not tresc:
        return []

    linie = tresc.split('\n')
    lista_nowych_pytan = []
    aktualne_pytanie = None
    aktualna_kategoria = ''

    w_bloku_opisu = False
    bufor_opisu = []

    for raw_linia in linie:
        linia = raw_linia.strip()

        # --- OBSŁUGA WIELOLINIJKOWEGO BLOKU [ ... ] ---
        if w_bloku_opisu:
            if linia.endswith(']:') or linia.endswith(']'):
                koncowka = linia[:-2] if linia.endswith(']:') else linia[:-1]
                if koncowka.strip():
                    bufor_opisu.append(koncowka.strip())
                aktualne_pytanie = Question(
                    content='\n'.join(bufor_opisu).strip(),
                    category=aktualna_kategoria,
                    qtype="description"
                )
                w_bloku_opisu = False
                bufor_opisu = []
            else:
                bufor_opisu.append(raw_linia.rstrip())
            continue

        if not linia:
            continue

        if linia.startswith('#'):
            aktualna_kategoria = linia.replace('#', '').strip()
            continue

        # --- JEDNOLINIJKOWY DESCRIPTION: [Treść] lub [Treść]: ---
        opis_linia = _czy_description_linia(linia)
        if opis_linia is not None:
            if aktualne_pytanie is not None:
                lista_nowych_pytan.append(aktualne_pytanie)
            aktualne_pytanie = Question(
                content=opis_linia,
                category=aktualna_kategoria,
                qtype="description"
            )
            continue

        # --- POCZĄTEK WIELOLINIJKOWEGO DESCRIPTION: [ ... ---
        if linia.startswith('['):
            if aktualne_pytanie is not None:
                lista_nowych_pytan.append(aktualne_pytanie)
                aktualne_pytanie = None
            w_bloku_opisu = True
            reszta = linia[1:].strip()
            bufor_opisu = [reszta] if reszta else []
            continue

        # --- STANDARDOWE PYTANIE ---
        if linia.endswith(':'):
            if aktualne_pytanie is not None:
                lista_nowych_pytan.append(aktualne_pytanie)
            aktualne_pytanie = Question(content=linia, category=aktualna_kategoria)

        else:
            if aktualne_pytanie is not None and aktualne_pytanie.qtype != "description":
                is_correct = corrent_char in linia
                clean_text = linia.replace(corrent_char, '').strip()
                aktualne_pytanie.add_answer(clean_text, is_correct)

    # Domknięcie niedomkniętego bloku opisu na końcu tekstu
    if w_bloku_opisu and bufor_opisu:
        aktualne_pytanie = Question(
            content='\n'.join(bufor_opisu).strip(),
            category=aktualna_kategoria,
            qtype="description"
        )

    if aktualne_pytanie is not None:
        lista_nowych_pytan.append(aktualne_pytanie)

    return _domyslna_poprawna(lista_nowych_pytan)


REL_EMBED = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'


def docx_images_in_paragraph(par, doc, licznik):
    """Zwraca listę Image znalezionych w akapicie (licznik to lista [n])."""
    wynik = []
    for blip in par._p.xpath('.//a:blip'):
        czesc = doc.part.related_parts[blip.get(REL_EMBED)]
        licznik[0] += 1
        rozszerzenie = czesc.partname.split('.')[-1]
        wynik.append(Image(f"img_{licznik[0]:03d}.{rozszerzenie}", czesc.blob))
    return wynik


def docx_questions_convert(sciezka):
    doc = Document(sciezka)
    licznik = [0]

    akapity = []
    for par in doc.paragraphs:
        tekst_akapitu = par.text
        zdjecia = docx_images_in_paragraph(par, doc, licznik)
        linie_w_akapicie = tekst_akapitu.split('\n')

        for idx, raw_linia in enumerate(linie_w_akapicie):
            linia = raw_linia.strip()
            przypisane_zdj = zdjecia if idx == 0 else []

            if not linia and not przypisane_zdj:
                continue
            akapity.append((linia, przypisane_zdj))

    lista_nowych_pytan = []
    aktualne_pytanie = None
    aktualna_kategoria = ''
    jest_odp = False
    odp_ma_tekst = False
    odp_ma_zdjecie = False
    aktualna_odpowiedz = None

    w_bloku_opisu = False
    bufor_opisu = []
    zdjecia_opisu = []

    i = 0
    while i < len(akapity):
        linia, zdjecia = akapity[i]

        # --- OBSŁUGA WIELOLINIJKOWEGO BLOKU [ ... ] W DOCX ---
        if w_bloku_opisu:
            if zdjecia:
                zdjecia_opisu.extend(zdjecia)

            if linia and (linia.endswith(']:') or linia.endswith(']')):
                koncowka = linia[:-2] if linia.endswith(']:') else linia[:-1]
                if koncowka.strip():
                    bufor_opisu.append(koncowka.strip())
                aktualne_pytanie = Question(
                    content='\n'.join(bufor_opisu).strip(),
                    category=aktualna_kategoria,
                    qtype="description"
                )
                if zdjecia_opisu:
                    aktualne_pytanie.image = zdjecia_opisu[0]
                w_bloku_opisu = False
                bufor_opisu = []
                zdjecia_opisu = []
                jest_odp = odp_ma_tekst = odp_ma_zdjecie = False
                aktualna_odpowiedz = None
            elif linia:
                bufor_opisu.append(linia)

            i += 1
            continue

        if linia.startswith('#'):
            aktualna_kategoria = linia.replace('#', '').strip()
            i += 1
            continue

        # --- JEDNOLINIJKOWY DESCRIPTION: [Treść] lub [Treść]: ---
        opis_linia = _czy_description_linia(linia) if linia else None
        if opis_linia is not None:
            if aktualne_pytanie is not None:
                lista_nowych_pytan.append(aktualne_pytanie)
            aktualne_pytanie = Question(
                content=opis_linia,
                category=aktualna_kategoria,
                qtype="description"
            )
            if zdjecia:
                aktualne_pytanie.image = zdjecia[0]
            jest_odp = odp_ma_tekst = odp_ma_zdjecie = False
            aktualna_odpowiedz = None
            i += 1
            continue

        # --- POCZĄTEK WIELOLINIJKOWEGO DESCRIPTION: [ ... ---
        if linia.startswith('['):
            if aktualne_pytanie is not None:
                lista_nowych_pytan.append(aktualne_pytanie)
                aktualne_pytanie = None
            w_bloku_opisu = True
            reszta = linia[1:].strip()
            bufor_opisu = [reszta] if reszta else []
            zdjecia_opisu = list(zdjecia)
            i += 1
            continue

        # --- NOWY FORMAT: treść / [zdjęcie] / ":" ---
        if linia and linia != ':':
            j = i + 1
            zdj_pytania = list(zdjecia)
            while j < len(akapity) and not akapity[j][0]:
                zdj_pytania += akapity[j][1]
                j += 1
            if j < len(akapity) and akapity[j][0] == ':':
                zdj_pytania += akapity[j][1]
                if aktualne_pytanie is not None:
                    lista_nowych_pytan.append(aktualne_pytanie)
                aktualne_pytanie = Question(content=linia + ':', category=aktualna_kategoria)
                if zdj_pytania:
                    if len(zdj_pytania) > 1:
                        print("Uwaga: więcej niż jedno zdjęcie w treści pytania, użyto pierwszego", flush=True)
                    aktualne_pytanie.image = zdj_pytania[0]
                jest_odp = odp_ma_tekst = odp_ma_zdjecie = False
                aktualna_odpowiedz = None
                i = j + 1
                continue

        # --- STARY FORMAT: treść zakończona ":" w jednej linii ---
        if linia.endswith(':') and linia != ':':
            if aktualne_pytanie is not None:
                lista_nowych_pytan.append(aktualne_pytanie)
            aktualne_pytanie = Question(content=linia, category=aktualna_kategoria)
            if zdjecia:
                aktualne_pytanie.image = zdjecia[0]
            jest_odp = odp_ma_tekst = odp_ma_zdjecie = False
            aktualna_odpowiedz = None
            i += 1
            continue

        if aktualne_pytanie is None:
            i += 1
            continue

        if len(zdjecia) > 1:
            print("Uwaga: więcej niż jedno zdjęcie w akapicie, użyto pierwszego", flush=True)
        foto = zdjecia[0] if zdjecia else None

        # Jeśli pod description wklejono samo zdjęcie w osobnym akapicie
        if aktualne_pytanie.qtype == "description":
            if not linia and foto and aktualne_pytanie.image is None:
                aktualne_pytanie.image = foto
            i += 1
            continue

        if linia:
            is_correct = corrent_char in linia
            clean_text = linia.replace(corrent_char, '').strip()
            aktualna_odpowiedz = aktualne_pytanie.add_answer(clean_text, is_correct, image=foto)
            jest_odp, odp_ma_tekst, odp_ma_zdjecie = True, True, foto is not None
        else:
            if jest_odp and odp_ma_tekst and not odp_ma_zdjecie:
                aktualna_odpowiedz.image = foto
                odp_ma_zdjecie = True
            else:
                aktualna_odpowiedz = aktualne_pytanie.add_answer('', False, image=foto)
                jest_odp, odp_ma_tekst, odp_ma_zdjecie = True, False, True
        i += 1

    if w_bloku_opisu and bufor_opisu:
        aktualne_pytanie = Question(
            content='\n'.join(bufor_opisu).strip(),
            category=aktualna_kategoria,
            qtype="description"
        )
        if zdjecia_opisu:
            aktualne_pytanie.image = zdjecia_opisu[0]

    if aktualne_pytanie is not None:
        lista_nowych_pytan.append(aktualne_pytanie)

    return _domyslna_poprawna(lista_nowych_pytan)


def zdjecie_do_tk(img, max_szerokosc=400, max_wysokosc=250):
    """Image (nazwa + bajty) -> PhotoImage, zmniejszone do podanego rozmiaru."""
    obraz = PILImage.open(io.BytesIO(img.data))
    obraz.thumbnail((max_szerokosc, max_wysokosc))
    return ImageTk.PhotoImage(obraz)


def card_jedna(paren, qe):
    """Jedna karta pytania w ładniejszym układzie."""
    KOLOR_TLA = "#ffffff"
    czy_opis = getattr(qe, "qtype", "multichoice") == "description"
    KOLOR_AKCENT = "#8e44ad" if czy_opis else "#4a69bd"

    zewn = Frame(paren, bg="#dcdde1")
    zewn.pack(fill="x", padx=15, pady=10)

    card = Frame(zewn, bg=KOLOR_TLA, padx=30, pady=25)
    card.pack(fill="x", padx=1, pady=1)

    naglowek = Frame(card, bg=KOLOR_TLA)
    naglowek.pack(anchor="w")

    kat = 'brak kategorii' if not qe.category else qe.category
    Label(naglowek, text=kat.upper(), font=("Arial", 11, "bold"),
          fg="white", bg=KOLOR_AKCENT, padx=12, pady=4).pack(side="left")

    if czy_opis:
        Label(naglowek, text="OPIS (DESCRIPTION)", font=("Arial", 10, "bold"),
              fg="#8e44ad", bg="#f3e8ff", padx=10, pady=4).pack(side="left", padx=(8, 0))

    Label(card, text=qe.content, font=("Arial", 20, "bold"),
          fg="#2f3640", bg=KOLOR_TLA, justify="left", anchor="w",
          wraplength=900).pack(anchor="w", pady=(18, 10))

    if qe.image:
        foto = zdjecie_do_tk(qe.image)
        lbl = Label(card, image=foto, bg=KOLOR_TLA)
        lbl.image = foto
        lbl.pack(anchor="w", pady=(0, 15))

    if czy_opis:
        return

    Frame(card, bg="#e6e6e6", height=1).pack(fill="x", pady=(5, 15))

    for i, an in enumerate(qe.answers):
        poprawna = an.is_correct
        tlo = "#e8f8ee" if poprawna else "#f5f6fa"
        pasek = "#27ae60" if poprawna else "#b2bec3"
        kolor_tekstu = "#1e8449" if poprawna else "#2f3640"

        wiersz = Frame(card, bg=tlo)
        wiersz.pack(fill="x", pady=5)

        Frame(wiersz, bg=pasek, width=6).pack(side="left", fill="y")

        Label(wiersz, text=chr(65 + i), font=("Arial", 16, "bold"),
              fg=pasek, bg=tlo, width=3).pack(side="left")

        tresc = Frame(wiersz, bg=tlo)
        tresc.pack(side="left", fill="x", expand=True, padx=(0, 12), pady=10)

        Label(tresc, text=an.text, font=("Arial", 15, "bold" if poprawna else "normal"),
              fg=kolor_tekstu, bg=tlo, justify="left", anchor="w",
              wraplength=800).pack(anchor="w")

        if an.image:
            foto = zdjecie_do_tk(an.image, 260, 160)
            lbl = Label(tresc, image=foto, bg=tlo)
            lbl.image = foto
            lbl.pack(anchor="w", pady=(6, 0))

        if poprawna:
            Label(wiersz, text="✔", font=("Arial", 18, "bold"),
                  fg="#27ae60", bg=tlo, padx=15).pack(side="right")


def card_Create(paren, ql):
    for qe in ql:
        card_jedna(paren, qe)