"""
contractor_check.py — porównanie klientów z wyciągu z bazą kontrahentów
wyeksportowaną z Saldeo Smart (CSV).

Cel: ostrzec użytkownika PRZED importem faktur o sytuacjach prowadzących
do powstania w Saldeo zduplikowanych kart tego samego kontrahenta
(literówka, inna kolejność imienia i nazwiska, inna wielkość liter itp.),
a także poinformować o klientach, których w bazie Saldeo jeszcze nie ma —
dla nich przy imporcie zostanie utworzona nowa karta.

Użycie:
    contractors = load_saldeo_contractors("eksport_kontrahentow.csv")
    results = check_clients(["Jan Kowalski", ...], contractors)
    # results: [{"name": ..., "status": "remembered"|"exact"|"similar"|"new",
    #            "matched": ..., "candidates": [...]}, ...]
"""

import csv
import re
import unicodedata
from difflib import SequenceMatcher

# Próg podobieństwa tekstów (0..1) dla oznaczenia „podejrzanie podobnej nazwy”.
# Dobrany empirycznie: wyłapuje literówki i drobne różnice, ale nie myli
# różnych osób o podobnych, lecz różnych nazwiskach.
SIMILARITY_THRESHOLD = 0.84


# ── Normalizacja nazw do porównania ──────────────────────────────────────────

def _normalize(s: str) -> str:
    """Sprowadza nazwę do postaci porównywalnej: bez diakrytyków, wielkości liter i zbędnych spacji."""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s.strip().lower())


def _tokens(s: str) -> frozenset:
    """Zbiór słów nazwy — by wyłapać „Kowalski Jan” == „Jan Kowalski”."""
    return frozenset(_normalize(s).split())


def _sorted_norm(s: str) -> str:
    """
    Znormalizowana nazwa ze słowami w kolejności alfabetycznej — potrzebna,
    by porównanie rozmyte „widziało” podobieństwo także wtedy, gdy
    jednocześnie inna jest kolejność słów I występuje drobna literówka
    (np. „Jan Kowalski” vs „Kowalski Joan”).
    Zwykłe porównanie znak po znaku daje wtedy niski współczynnik z powodu
    przestawienia słów, a porównanie zbiorów tokenów wymaga dokładnej
    zgodności słów i nie wyłapuje literówki.
    """
    return " ".join(sorted(_normalize(s).split()))


# ── Wczytywanie bazy kontrahentów Saldeo ─────────────────────────────────────

def load_saldeo_contractors(csv_path: str) -> list[dict]:
    """
    Wczytuje eksport CSV bazy kontrahentów z Saldeo Smart
    (sekcja „Kontrahenci” → „Eksportuj”).

    Porównanie opiera się na kolumnach „Nazwa skrócona:” i „Nazwa pełna” —
    ich indeksy ustalane są na podstawie nagłówka pliku (na wypadek zmiany
    kolejności kolumn w przyszłych wersjach Saldeo).

    Zwraca listę {"short": ..., "full": ..., "nip": ...} z oryginalnymi
    wartościami (potrzebne do pokazania użytkownikowi). „nip” jest pusty,
    gdy kontrahent to osoba prywatna albo plik nie ma tej kolumny.
    """
    contractors: list[dict] = []

    # encoding="utf-8-sig" — eksporty Saldeo zwykle zawierają BOM
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        header = next(reader, None)
        if not header:
            return contractors

        def _find(col_prefix: str):
            for i, h in enumerate(header):
                if h.strip().lower().startswith(col_prefix.lower()):
                    return i
            return None

        idx_short = _find("Nazwa skrócona")
        idx_full  = _find("Nazwa pełna")
        idx_nip   = _find("NIP")
        if idx_short is None and idx_full is None:
            return contractors

        for row in reader:
            if not row or all(not cell.strip() for cell in row):
                continue
            short = row[idx_short].strip() if idx_short is not None and idx_short < len(row) else ""
            full  = row[idx_full].strip()  if idx_full  is not None and idx_full  < len(row) else ""
            nip   = row[idx_nip].strip()   if idx_nip   is not None and idx_nip   < len(row) else ""
            if short or full:
                contractors.append({"short": short, "full": full, "nip": nip})

    return contractors


def names_with_nip(contractors: list[dict]) -> set[str]:
    """Znormalizowane nazwy kontrahentów, którzy mają w Saldeo NIP.

    Bank nie podaje NIP-u nadawcy, a jednoosobowa firma przychodzi na
    wyciągu tak samo jak osoba prywatna: imię, nazwisko, adres. NIP w bazie
    Saldeo jest więc jedyną wskazówką, że to firma. Służy tylko do
    podpowiedzi w raporcie, decyzję podejmuje użytkownik.
    """
    out: set[str] = set()
    for c in contractors:
        if not c.get("nip"):
            continue
        for name in (c.get("short", ""), c.get("full", "")):
            if name:
                out.add(_normalize(name))
    return out


def has_nip(client_name: str, nip_names: set[str]) -> bool:
    """Czy klient z wyciągu ma w bazie Saldeo kartę z NIP-em (dokładna nazwa)."""
    return _normalize(client_name) in nip_names


# ── Porównanie klientów z bazą ───────────────────────────────────────────────

def check_clients(client_names: list[str], contractors: list[dict],
                  remembered: dict[str, str] | None = None) -> list[dict]:
    """
    Porównuje nazwy klientów z wyciągu z bazą kontrahentów Saldeo.

    Zwraca listę {"name", "status", "matched", "candidates"} dla każdej nazwy:
      "remembered" — użytkownik wybrał już wcześniej kartę dla tego klienta
                  i ta karta nadal jest w bazie; faktura idzie na nią
                  bez pytania;
      "exact"   — dokładna zgodność (bez uwzględniania wielkości liter/spacji/
                  diakrytyków) — faktura podepnie się pod istniejącą kartę
                  kontrahenta;
      "similar" — znaleziono podejrzanie podobną, lecz nieidentyczną nazwę —
                  duże prawdopodobieństwo, że to ta sama osoba, a import
                  utworzy zduplikowaną kartę;
      "new"     — nie znaleziono żadnej zgodności — Saldeo utworzy nową kartę.

    "candidates" — WSZYSTKIE karty pasujące na tym samym etapie porównania,
    najlepsza pierwsza ("matched" == candidates[0]). Gdy w bazie są już dwie
    karty tej samej osoby (np. różniące się tylko wielkością liter), lista
    ma kilka pozycji i użytkownik musi wskazać, na którą ma iść faktura —
    inaczej wybór zależałby od kolejności wierszy w eksporcie CSV, która
    może się zmienić z miesiąca na miesiąc.

    "remembered_missing" (tylko gdy True) — był zapamiętany wybór, ale tej
    karty nie ma już w bazie (usunięta lub przemianowana); klient przeszedł
    zwykłe porównanie.

    remembered: {norm_name(nazwa z wyciągu): Nazwa skrócona karty} —
    zapamiętane wcześniejsze wybory użytkownika.

    Logika porównania używa „Nazwy pełnej” jako głównego celu wyszukiwania —
    jest ona zawsze bliższa rzeczywistemu imieniu i nazwisku z wyciągu.
    „Nazwa skrócona” to dowolny pseudonim o ograniczonej długości, nadawany
    ręcznie — może być czymkolwiek (skrótem, NIP-em itp.);
    używana jest wyłącznie jako wariant zapasowy, gdy brak nazwy pełnej.

    Pole "matched" ZAWSZE zawiera „Nazwę skróconą” — to klucz, po którym
    Saldeo szuka istniejącej karty przy imporcie faktur.
    """
    # ref: (canonical_short, full_form, short_form_fallback)
    #   canonical_short    — Nazwa skrócona; zwracana w matched (klucz importu)
    #   full_form          — formy Nazwy pełnej; główny cel porównania
    #   short_form_fallback — formy Nazwy skróconej; używana TYLKO gdy
    #                         nazwa pełna nie istnieje lub równa się skróconej
    _Form = tuple[str, frozenset, str] | None
    ref: list[tuple[str, _Form, _Form]] = []
    seen: set[str] = set()
    for c in contractors:
        canonical = (c["short"] or c["full"]).strip()
        if not canonical or canonical in seen:
            continue
        seen.add(canonical)
        short = c["short"].strip()
        full  = c["full"].strip()
        # Główna forma porównania — nazwa pełna; gdy jej brak, bierzemy skróconą
        cmp_full  = full if full else short
        # Forma zapasowa — nazwa skrócona, tylko jeśli różni się od pełnej
        cmp_short = short if short and short != cmp_full else ""
        full_form  = (_normalize(cmp_full),  _tokens(cmp_full),  _sorted_norm(cmp_full))  if cmp_full  else None
        short_form = (_normalize(cmp_short), _tokens(cmp_short), _sorted_norm(cmp_short)) if cmp_short else None
        ref.append((canonical, full_form, short_form))

    remembered = remembered or {}

    def _fuzzy(text: str, idx: int) -> list[str]:
        """Karty o podobieństwie ≥ progu, od najbardziej podobnej."""
        scored = []
        for canonical, full_form, short_form in ref:
            form = full_form or short_form
            if not form:
                continue
            ratio = SequenceMatcher(None, text, form[idx]).ratio()
            if ratio >= SIMILARITY_THRESHOLD:
                scored.append((ratio, canonical))
        # sort stabilny — przy równym podobieństwie zostaje kolejność z bazy
        scored.sort(key=lambda t: -t[0])
        return [c for _, c in scored]

    results: list[dict] = []
    for name in client_names:
        norm_name   = _normalize(name)
        name_tokens = _tokens(name)

        # 0) zapamiętany wybór użytkownika — o ile karta nadal istnieje.
        #    Porównujemy dokładnie (z wielkością liter): Nazwa skrócona to
        #    klucz importu, a karty-bliźniaki różnią się często tylko nią.
        missing = False
        chosen = remembered.get(" ".join(name.upper().split()))
        if chosen:
            if chosen in seen:
                results.append({"name": name, "status": "remembered",
                                "matched": chosen, "candidates": [chosen]})
                continue
            missing = True

        status, cands = "new", []

        # 1) + 2) dokładna zgodność: najpierw z nazwą PEŁNĄ (najpewniejszy
        #    sygnał — jest zawsze najbliższa zapisowi z wyciągu), potem ze
        #    SKRÓCONĄ (wariant zapasowy: pusta nazwa pełna albo pseudonim
        #    przypadkiem równy nazwie z wyciągu). Zbieramy wszystkie karty.
        cands = [c for c, ff, _ in ref if ff and norm_name == ff[0]]
        cands += [c for c, _, sf in ref
                  if sf and norm_name == sf[0] and c not in cands]
        if cands:
            status = "exact"

        # 3) inna kolejność słów — „Kowalski Jan” / „Jan Kowalski”
        if not cands and name_tokens:
            cands = [c for c, ff, sf in ref
                     if any(f and name_tokens == f[1] for f in (ff, sf))]

        # 4) nazwa pełna Saldeo jest podzbiorem tokenów z wyciągu —
        #    w Saldeo nazwa dwuczłonowa, w wyciągu trójczłonowa (z drugim
        #    imieniem). Np.: {wieczorek, sabina} ⊆ {wieczorek, sabina, dorota}.
        #    Sprawdzamy tylko nazwę pełną (≥ 2 tokeny).
        if not cands:
            cands = [c for c, ff, _ in ref
                     if ff and len(ff[1]) >= 2 and ff[1].issubset(name_tokens)]

        # 5) rozmyte podobieństwo tekstów — literówki, drobne różnice zapisu.
        if not cands:
            cands = _fuzzy(norm_name, 0)

        # 6) inna kolejność słów + literówka jednocześnie.
        #    Sortujemy tokeny alfabetycznie — przestawienie przestaje
        #    przeszkadzać, a literówka staje się jedyną różnicą.
        if not cands:
            cands = _fuzzy(_sorted_norm(name), 2)

        if cands and status == "new":
            status = "similar"

        r = {"name": name, "status": status,
             "matched": cands[0] if cands else None, "candidates": cands}
        if missing:
            r["remembered_missing"] = chosen
        results.append(r)

    return results
