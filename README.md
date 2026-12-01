# PrintCorrectSize dla MicroStation V8i

Makro VBA do MicroStation V8i, które zapisuje **każdą ramkę** z aktywnego
modelu DGN do osobnego PDF-a z poprawnym rozmiarem strony.

Rozwiązuje typowy problem drukowania zbiorczego: gdy w jednym modelu są ramki
A4, A3 i o niestandardowych wymiarach, wybranie jednego rozmiaru papieru
powoduje, że mniejsze arkusze są pomniejszone, a większe są obcinane. To makro
mierzy każdą ramkę i ustawia rozmiar strony w PDF.

Podstawowy scenariusz: jeden plik DGN ma model główny i dodatkowe modele
z wycięciami oraz ramkami. Uruchamiasz makro w **aktywnym modelu** z ramkami;
makro nie przeskakuje do modelu głównego. W jednym modelu może być wiele
ramek na levelu, którego nazwa zawiera `RAMKA` — na przykład `M_RAMKA` albo
` _RAMKA`. Każda niezależna ramka dostaje osobny PDF.

> **Wersja:** 2.6.0 (2026-12-01).
> Najnowsze wydanie: [GitHub Releases](https://github.com/Mchlwnk/macro_save_correct_size_in_microstation/releases/latest).
>
> To wersja źródłowa. Najpierw sprawdź ją na kopii pliku DGN. Repozytorium
> celowo zawiera źródło `.bas`, a nie gotowy plik `.mvba`, żeby kod był
> czytelny i możliwy do sprawdzenia. W wydaniu znajdziesz też gotowy
> `pdf_map.pltcfg`.

## Co robi makro

- Domyślnie przetwarza **tylko aktywny model**; każda znaleziona ramka daje
  osobny PDF. Makro `MainAll` przetwarza wszystkie modele z DGN.
- Zbiera wszystkie niezależne zamknięte ramki z leveli `RAMKA`
  (`RAMKA`, `M_RAMKA`, ` _RAMKA`).
- Duplikaty są pomijane. Level `RAMKA` powinien zawierać tylko ramki — inne
  zamknięte elementy na tym levelu też dostaną osobny PDF.
- Kolejność PDF-ów: od góry do dołu, potem od lewej do prawej.
- Jeśli model nie ma zamkniętych ramek, używa pojedynczej strony według
  kolejności:
  1. definicja arkusza w modelu arkusza (jeśli występuje),
  2. elementy na levelu ramki (`RAMKA`, `M_RAMKA`, ` _RAMKA`),
  3. zaznaczenie elementów (awaryjnie, gdy nie ma ramki),
  4. największy zamknięty element,
  5. extents wszystkich elementów graficznych.
- Jeśli zmierzona ramka odbiega od A4 albo A3 o **maksymalnie 5 mm na każdym
  boku**, strona jest zaokrąglana do dokładnego A4/A3.
- Pozostałe rozmiary, w tym A0–A2 i rozmiary B, zachowują **rzeczywisty
  zmierzony wymiar**.
- Ustawia stronę PDF na wykrytą szerokość × wysokość, także dla nietypowych
  wymiarów, np. 350 × 500 mm.
- Domyślnie korzysta ze sterownika Bentley PDF `pdf_map.pltcfg`, który zapisuje
  prawdziwy plik PDF i ma cienkie linie zgodne z `printer.plt`. Domyślna
  drukarka Windows (np. PDF24) może pozostać bez zmian — makro jej nie używa
  do tworzenia PDF-ów.
- Zapisuje log `PrintCorrectSize_<dgn>[_<model>].log` z rozmiarami i wynikami.
- Ma tryb podglądu, który tylko pokazuje wykryte rozmiary i nie tworzy PDF-ów.

## Wymagania

- MicroStation V8i (SELECTseries) z VBA.
- Modele rysunkowe z ramką na levelu, którego nazwa zawiera `RAMKA`
  (`M_RAMKA`, ` _RAMKA`). Inne nazwy leveli można skonfigurować.
- Sterownik wydruku ustawiony w `PDF_DRIVER`: domyślnie `pdf_map.pltcfg`.
  Sterownik musi być dostępny przez `MS_PLTCFG_PATH` albo podać pełną ścieżkę.
- Plik `pdf_map.pltcfg` jest w repozytorium jako
  [`docs/pdf_map.pltcfg`](docs/pdf_map.pltcfg) i trzeba go dodać do
  `MS_PLTCFG_PATH`.
- `printer.plt` to sterownik Windows printer. Przy `PRINT DESTINATION PLOTFILE`
  tworzy plik plotowania, a nie prawdziwy PDF — dlatego nie jest używany
  domyślnie. Nadal można go wybrać do zwykłego drukowania na PDF24.

## Instalacja

1. Pobierz z [najnowszego wydania](https://github.com/Mchlwnk/macro_save_correct_size_in_microstation/releases/latest)
   plik `PrintCorrectSize.bas` oraz `pdf_map.pltcfg` (albo cały ZIP).
   W repozytorium są też [`src/PrintCorrectSize.bas`](src/PrintCorrectSize.bas)
   i [`docs/pdf_map.pltcfg`](docs/pdf_map.pltcfg).
2. Skopiuj `pdf_map.pltcfg` do folderu z `MS_PLTCFG_PATH`, np.:
   `...\Workspace\Standards\pltcfg`. Nazwa pliku musi pozostać
   `pdf_map.pltcfg`. Jeśli folder nie istnieje, utwórz go.
3. W MicroStation otwórz **Utilities > Macro > Project Manager**
   (w niektórych wersjach V8i: **Tools > VBA > Project Manager**).
4. Utwórz nowy projekt VBA o nazwie `PrintCorrectSize` i zapisz go jako
   `PrintCorrectSize.mvba` w folderze, który MicroStation przeszukuje, np.:
   `...\Workspace\Standards\vba`.
5. Otwórz edytor VBA i wybierz **File > Import File...**.
6. Wskaż `PrintCorrectSize.bas`.
7. Sprawdź nazwę modułu w Project Explorer. Powinna być `PrintCorrectSize`.
   Jeśli jest `PrintCorrectSize1`, w projekcie był już stary moduł — usuń go
   i zaimportuj plik ponownie albo użyj nazwy `PrintCorrectSize1` w key-inie.
8. Zapisz projekt VBA.
9. Jeśli projekt nie jest załadowany, załaduj go w Project Managerze.
10. Uruchom `SelfTest`, a potem `Preview`. Makro sprawdzi, czy widzi
    `pdf_map.pltcfg`; jeśli nie, wyświetli ostrzeżenie.

Aby `pdf_map.pltcfg` przyjmował niestandardowe wymiary X/Y, włącz
**Print > Settings > Preferences > Allow paper size editing** albo ustaw
`MS_PLTDLG_ALLOW_FORM_SIZE_EDIT = 1`.

Jeśli zapiszesz projekt poza folderami z `MS_VBASEARCHDIRECTORIES`, przed
uruchomieniem załaduj go ręcznie:

```text
vba load "C:\...\PrintCorrectSize.mvba"
```

Pełna instrukcja, w tym alternatywne ścieżki i uruchamianie przez key-in:
[`docs/INSTALL.md`](docs/INSTALL.md).

## Uruchomienie

> Przed pierwszym użyciem uruchom `SelfTest` (patrz [Testowanie](#testowanie)).
> To szybki test logiki, który nie wymaga DGN ani sterownika.

1. Otwórz plik DGN do wydruku.
2. Zapisz plik.
3. Najpierw uruchom podgląd:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize.Preview
   ```

   Jeśli moduł w Project Explorer nazywa się `PrintCorrectSize1`, użyj:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize1.Preview
   ```

   Sprawdź listę ramek, ich rozmiary i źródło w nawiasach. Przykład wpisu:

   ```text
   SZKICE woda Widoki:
     01. 210.0 x 297.0 mm  [LEVEL RAMKI]  ->  A4 (zmierzono 212.0 x 299.0 mm)
     02. 297.0 x 420.0 mm  [LEVEL RAMKI]  ->  A3 (zmierzono 299.0 x 421.0 mm)
     03. 350.0 x 500.0 mm  [LEVEL RAMKI]
   ```

4. Uruchom główne makro w aktywnym modelu:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize.Main
   ```

   Dla modułu `PrintCorrectSize1` użyj `[PrintCorrectSize]PrintCorrectSize1.Main`.

   `Main` drukuje tylko aktywny model. Jeśli chcesz wydrukować wszystkie
   modele z DGN:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize.MainAll
   ```

   Podgląd wszystkich modeli:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize.PreviewAllModels
   ```

   Wszystkie makra są też dostępne w **Utilities > Macros**.

5. PDF-y trafiają do podfolderu `PDF` obok pliku DGN. Nazwa pliku to:

   ```text
   <numer>_<nazwa-modelu>_<rozmiar>.pdf
   ```

   Rozmiar to `A4`, `A3` (albo inny rozpoznany standard), a dla wymiarów
   niestandardowych szerokość × wysokość w mm:

   ```text
   01_Model_A3.pdf
   02_Model_A3.pdf
   03_Model_297x550.pdf
   ```

   Numer `_01`, `_02` itd. jest zawsze dodawany, żeby każda ramka miała własny
   plik. Spacje i znaki niedozwolone w nazwach plików Windows są zamieniane na
   `_`, a polskie znaki diakrytyczne na litery bez ogonków (np. `Ł` → `L`).

## Wariant 2 (v2)

Wariant 2 nie ma stalej skali. Skala jest wyliczana z **ramki odniesienia**,
więc może być inna w każdym projekcie.

Przebieg:

1. W aktywnym modelu zaznacz **jedną ramkę odniesienia** na levelu `RAMKA`.
2. Uruchom `Main2` albo `Preview2`.
3. Makro odczyta jej rzeczywisty rozmiar w mm i zapyta o docelowy rozmiar,
   np. `A3` albo `297x420`.
4. Na podstawie obu rozmiarów wyliczy jedną skalę i zastosuje ją do
   wszystkich ramek.
5. Dopasuje wynik do A4/A3 z tolerancją **10 mm** na każdym boku.
6. Ustawi stronę PDF o powiększonym rozmiarze i uruchomi ten sam mechanizm
   wydruku co `Main`.
7. Zapisze plik z powiększonym rozmiarem w nazwie.

Sposób zapisu do PDF jest **identyczny jak w `Main`**. Makro nie dodaje
`PRINT SCALE` ani osobnej logiki drukowania. Wspólne są fence, `SendPageSetup`
i `ExecutePdf`; w wariancie 2 różni się tylko rozmiar strony i tolerancja
dopasowania.

Jeśli nie zaznaczysz ramki albo zaznaczysz więcej niż jedną, makro poprosi
o poprawienie zaznaczenia.

Przykład: ramka A4 `210 × 297` i cel `A3` dają skalę około `1.414`, ale nie
jest to wartość wpisana na stałe. W innym projekcie makro wyliczy ją z
rzeczywistych wymiarów ramki.

```text
vba run [PrintCorrectSize]PrintCorrectSize.Preview2
vba run [PrintCorrectSize]PrintCorrectSize.Main2
```

Wszystkie modele z tą samą skalą:

```text
vba run [PrintCorrectSize]PrintCorrectSize.MainAll2
```

Dla modułu `PrintCorrectSize1` użyj odpowiednio
`[PrintCorrectSize]PrintCorrectSize1.Main2` itd. W podglądzie pozycje v2 mają
dopisek `[x...]` z wyliczoną skalą, a nazwa pliku zawiera już powiększony
rozmiar, np. `01_Model_A3.pdf` albo `02_Model_420x594.pdf`.

Zwykły `Main` nadal używa tolerancji 5 mm.

## Jak wykrywany jest rozmiar strony

Wygrywa pierwsza pasująca reguła:

| Kolejność | Źródło w podglądzie | Kiedy jest używane |
|---|---|---|
| 1 | `LEVEL RAMKI` | Każda niezależna zamknięta ramka (albo komórka) na levelu, którego nazwa zawiera frazę z `BORDER_LEVEL_HINTS`. Domyślne `RAMKA` pasuje do `M_RAMKA` i ` _RAMKA`. Każda ramka to osobny PDF. |
| 2 | `ARKUSZ` | Model nie ma ramek i jest modelem arkusza (sheet model) z poprawną definicją arkusza. |
| 3 | `ZAZNACZENIE` | Model nie ma ramek, ale coś jest zaznaczone. Zaznacz elementy wyznaczające stronę. |
| 4 | `ZAMKNIETY ELEMENT` | Model nie ma ramek; używany jest największy zamknięty element. |
| 5 | `GRANICE` | Model nie ma ramek; rozwiązanie awaryjne: extents wszystkich elementów graficznych. |

Dla modelu rysunkowego makro zbiera **wszystkie niezależne ramki** ze
wszystkich leveli, których nazwa zawiera `RAMKA`. Każda ramka daje osobny PDF.
Duplikaty są pomijane. Kolejność to góra–dół, potem lewo–prawo. Level `RAMKA`
powinien zawierać tylko ramki — obrys tabliczki na tym levelu też zostałby
potraktowany jako osobna strona.

Jeśli ramka jest z linii, a nie zamkniętym kształtem lub komórką, makro nie
potrafi jej rozdzielić na osobne ramki — wtedy używa jednej strony według
dalszych reguł. Tekst i wymiary na levelu ramki są ignorowane.

Dla modelu arkusza (sheet model) bez ramek rozmiar z MicroStation jest
nadrzędny. Zaznaczenie jest tylko rozwiązaniem awaryjnym dla nietypowych
modeli bez ramki: zaznacz obrys strony przed uruchomieniem makra.

`PRINT_ONLY_SHEETS_IF_PRESENT` dotyczy `MainAll`/`PrintAllModels`. Domyślnie
ma wartość `False`, więc `MainAll` drukuje wszystkie modele. Jeśli w DGN są
modele arkuszy i chcesz drukować tylko je, ustaw tę stałą na `True`. `Main`
i tak drukuje tylko aktywny model.

## Dopasowanie A4/A3

Tolerancja dotyczy **każdego boku osobno** i domyślnie wynosi 5 mm. Przykłady:

| Zmierzona ramka | Wynik |
|---|---|
| 212 × 299 mm | A4, strona 210 × 297 mm |
| 300 × 423 mm | A3, strona 297 × 420 mm |
| 299 × 212 mm | A4 poziomo, strona 297 × 210 mm |
| 216 × 300 mm | wymiar rzeczywisty 216 × 300 mm (za daleko od A4) |
| 420 × 594 mm | wymiar rzeczywisty 420 × 594 mm (A2 nie jest domyślnie zaokrąglane) |
| 707 × 1000 mm | wymiar rzeczywisty 707 × 1000 mm (B1 nie jest domyślnie zaokrąglane) |

Jeśli chcesz zaokrąglać także inne rozmiary A/B, dopisz je do
`STANDARD_SIZES_TO_SNAP`, np. `A4,A3,A2,B1`. Każda nazwa musi istnieć w
funkcji `PaperDimensions` w źródle.

## Konfiguracja

Wszystkie ustawienia to stałe na początku `PrintCorrectSize.bas`:

| Stała | Domyślnie | Znaczenie |
|---|---|---|
| `PDF_DRIVER` | `pdf_map.pltcfg` | Sterownik Bentley PDF z cienkimi liniami. |
| `CHECK_PDF_DRIVER` | `True` | Sprawdź sterownik; przy braku makro pyta, czy kontynuować. |
| `PRINT_ONLY_ACTIVE_MODEL` | `True` | `Main` drukuje tylko aktywny model; `MainAll` zawsze wszystkie. |
| `OUTPUT_SUBFOLDER` | `PDF` | Podfolder na PDF-y; `""` zapisuje obok DGN. |
| `BORDER_LEVEL_HINTS` | `RAMKA` | Fragmenty nazw leveli, oddzielone przecinkami, bez rozróżniania wielkości liter. Pasuje do `M_RAMKA` i ` _RAMKA`. |
| `USE_SELECTION_AS_PAGE` | `True` | Użyj zaznaczenia, gdy nie znaleziono ramki. |
| `PRINT_ONLY_SHEETS_IF_PRESENT` | `False` | Jeśli są modele arkuszy, drukuj tylko je. |
| `STANDARD_SIZES_TO_SNAP` | `A4,A3` | Rozmiary zaokrąglane do dokładnych wymiarów ISO. |
| `STANDARD_SIZE_TOLERANCE_MM` | `5` | Maksymalna różnica od rozmiaru standardowego w `Main`, na każdym boku. `Main2` używa 10 mm. |
| `MIN_PAGE_MM` | `40` | Odrzucaj wykryte strony mniejsze niż to. |
| `MAX_PAGE_MM` | `10000` | Odrzucaj wykryte strony większe niż to. |
| `PDF_TIMEOUT_SEC` | `180` | Czas oczekiwania na jeden PDF. |
| `WRITE_LOG` | `True` | Zapisz log obok PDF-ów. |

## Ważne uwagi

- Makro na czas drukowania aktywuje model(e) i tworzy/usuwa fence. Na końcu
  wraca do modelu, który był aktywny przed uruchomieniem. Zapisz plik przed
  uruchomieniem.
- Makro nie modyfikuje istniejących elementów rysunku. Tworzy tylko tymczasowy fence i
  zmienia ustawienia druku.
- Makro działa na aktywnym pliku DGN. Jeśli każdy obiekt to osobny plik DGN,
  uruchom makro w każdym pliku.
- Domyślnie `Main` drukuje **tylko aktywny model** i nie przeskakuje do modelu
  głównego. `MainAll` drukuje wszystkie modele.
- Każda niezależna zamknięta ramka na levelu `RAMKA` daje osobny PDF.
  Duplikaty są pomijane. Level `RAMKA` powinien zawierać tylko ramki.
- Ramka z linii, a nie z zamkniętego kształtu/komórki, nie zostanie
  rozdzielona na osobne PDF-y — wtedy makro robi jedną stronę na model.
- Każdy PDF ma nazwę `<numer>_<model>_<rozmiar>.pdf`, np.
  `01_Model_A3.pdf` albo `02_Model_297x550.pdf`.
- `Main2`/`Preview2` wyliczają skalę z zaznaczonej ramki odniesienia i jej
  docelowego rozmiaru, a potem stosują ją do wszystkich ramek. Tolerancja
  dopasowania do A4/A3 w tym wariancie wynosi 10 mm. Nazwa pliku zawiera już
  powiększony rozmiar.
- A4 i A3 są zaokrąglane do dokładnych wymiarów ISO, jeśli zmierzona ramka
  odbiega o maksymalnie 5 mm na każdym boku (`Main`), a w wariancie 2 o
  maksymalnie 10 mm. Inne rozmiary, w tym A0–A2 i B, zachowują rzeczywisty
  zmierzony wymiar.
- `printer.plt` (Windows printer) nie tworzy poprawnego PDF-a przez
  `PRINT DESTINATION PLOTFILE`. Do PDF-ów używaj `pdf_map.pltcfg`; domyślna
  drukarka Windows może zostać ustawiona na PDF24.
- Jeśli `pdf_map.pltcfg` nie przyjmuje niestandardowego X/Y, włącz
  **Print > Settings > Preferences > Allow paper size editing** albo ustaw
  `MS_PLTDLG_ALLOW_FORM_SIZE_EDIT = 1`.
- `pdf_map.pltcfg` ma grubości linii przepisane z `printer.plt`. Szczegóły:
  [`docs/PDF_LINEWEIGHTS.md`](docs/PDF_LINEWEIGHTS.md).
- Sterownik PDF może dodać własne niewielkie marginesy, więc rysunek może być
  minimalnie mniejszy od strony.
- Niestandardowe rozmiary zależą od możliwości edycji papieru w sterowniku.
  Jeśli sterownik ignoruje `PRINT XFORM` / `PRINT YFORM`, użyj sterownika
  Bentley PDF, który pozwala edytować rozmiar papieru.
- Ramka jest mierzona jako prostokąt wyrównany do osi. Obrócona ramka da
  prostokąt otaczający (bounding box), czyli większy rozmiar.
- Ramka w referencji nie jest widziana przez skan aktywnego modelu. Umieść
  ramkę w modelu głównym albo zaznacz elementy strony ręcznie.
- Model zawierający wyłącznie referencje i brak geometrii lokalnej zostanie
  pominięty jako `POMINIETY`.

## Testowanie

### 1. SelfTest — szybki test logiki

Uruchom wbudowany test. Nie wymaga otwartego DGN, sterownika ani PDF Creatora
i niczego nie drukuje:

```text
vba run [PrintCorrectSize]PrintCorrectSize.SelfTest
```

Jeśli moduł w Project Explorer nazywa się `PrintCorrectSize1`, użyj:

```text
vba run [PrintCorrectSize]PrintCorrectSize1.SelfTest
```

Oczekiwany komunikat:

```text
SelfTest OK.

Sprawdzone testy: 13/13
```

Test obejmuje 13 sprawdzeń:

- 6 przypadków zaokrąglania A4/A3, w tym A4 poziomo, A3, zbyt daleko od A4,
  A2 i B1 bez zaokrąglania,
- formatowanie liczby do key-inu `PRINT XFORM` / `PRINT YFORM`,
- dopasowanie leveli `M_RAMKA` i ` _RAMKA`,
- nazwy plików: znaki niedozwolone, same spacje, nazwa zastrzeżona `CON`
  i polskie znaki diakrytyczne.

SelfTest **nie sprawdza** skanowania DGN, wykrywania ramek, fence'a,
sterownika `pdf_map.pltcfg`, key-inów `PRINT` ani tego, czy PDF powstał
w dobrym rozmiarze. To trzeba potwierdzić na kopii rysunku.

### 2. Test na kopii DGN

1. Otwórz **kopię** pliku DGN i zapisz ją.
2. Przejdź do modelu z ramkami, który chcesz wydrukować.
3. Uruchom podgląd aktywnego modelu:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize.Preview
   ```

   Dla modułu `PrintCorrectSize1` użyj
   `[PrintCorrectSize]PrintCorrectSize1.Preview`.

4. Sprawdź, czy każda ramka ma osobną pozycję, a na końcu jest
   `Liczba PDF-ow: <liczba ramek>`. Cztery ramki powinny dać cztery pozycje.
5. Uruchom druk aktywnego modelu:

   ```text
   vba run [PrintCorrectSize]PrintCorrectSize.Main
   ```

6. Potwierdź listę i sprawdź folder `PDF` obok DGN. Cztery ramki powinny dać
   cztery pliki, np.:

   ```text
   01_Model_A3.pdf
   02_Model_A3.pdf
   03_Model_A4.pdf
   04_Model_297x550.pdf
   ```

7. Otwórz każdy PDF i sprawdź rozmiar strony w **File > Properties** oraz to,
   czy rysunek nie jest obcięty.
8. Sprawdź log `PrintCorrectSize_<dgn>_<model>.log`. Powinien mieć wpis `OK`
   dla każdej ramki, np. `OK   <model> / 01`.

Jeśli po imporcie pojawia się błąd kompilacji, usuń z projektu **oba** moduły
(`PrintCorrectSize` i `PrintCorrectSize1`), zaimportuj najnowszy
`src/PrintCorrectSize.bas` i sprawdź nazwę modułu. Key-in musi używać
rzeczywistej nazwy modułu.

Pełna lista kontrolna: [`docs/TEST_CHECKLIST.md`](docs/TEST_CHECKLIST.md).

## Problemy

Zobacz [`docs/TROUBLESHOOTING.md`](docs/TROUBLESHOOTING.md).

Szybka lista:

- Brak PDF-a, `BLAD` w logu albo PDF, którego Acrobat nie otwiera: sprawdź,
  czy `PDF_DRIVER` to `pdf_map.pltcfg` i czy plik jest dostępny przez
  `MS_PLTCFG_PATH`. `printer.plt` nie tworzy poprawnego PDF-a.
- Zły rozmiar strony: uruchom `Preview`, sprawdź źródło w nawiasach i w razie
  potrzeby zaznacz obrys strony przed uruchomieniem makra.
- Dodatkowe PDF-y: w DGN są modele, których nie chcesz drukować. Usuń je,
  zmień nazwy albo ustaw `PRINT_ONLY_SHEETS_IF_PRESENT`.
- Błąd kompilacji po imporcie: usuń oba moduły (`PrintCorrectSize`
  i `PrintCorrectSize1`), zaimportuj najnowszy `.bas` i uruchom `SelfTest`.
  Szczegóły: [`docs/TROUBLESHOOTING.md`](docs/TROUBLESHOOTING.md).
- Nie ma makra: projekt nie jest załadowany, nazwa projektu nie jest
  `PrintCorrectSize` albo moduł nazywa się `PrintCorrectSize1`. Wtedy użyj
  `vba run [PrintCorrectSize]PrintCorrectSize1.Main` lub zmień nazwę modułu.
- PDF jest otwarty w Acrobat/Reader: zamknij go przed ponownym uruchomieniem,
  bo starego pliku nie da się nadpisać.

## Uwaga o polskich znakach w kodzie

Plik `PrintCorrectSize.bas` jest zapisany w ASCII, bez polskich znaków
diakrytycznych. To celowe: import źródeł VBA w MicroStation V8i może
interpretować plik w kodowaniu systemowym i uszkodzić znaki diakrytyczne.
Dlatego w podglądzie i logu zobaczysz np. `ZAMKNIETY ELEMENT`, `POMINIETY`
albo `BLAD`, a nie `ZAMKNIĘTY`, `POMINIĘTY`, `BŁĄD`. Dokumentacja używa
pełnej polszczyzny.

## Wydania

- [Najnowsze wydanie](https://github.com/Mchlwnk/macro_save_correct_size_in_microstation/releases/latest)
- [Historia zmian](CHANGELOG.md)

Wydanie zawiera źródło `PrintCorrectSize.bas`, sterownik `pdf_map.pltcfg`,
dokumentację oraz paczkę ZIP do pobrania.

## Struktura repozytorium

```text
src/PrintCorrectSize.bas      źródło makra (import do projektu VBA)
docs/pdf_map.pltcfg           sterownik PDF z cienkimi liniami
docs/INSTALL.md               pełna instrukcja instalacji
docs/TEST_CHECKLIST.md        lista kontrolna testów na rysunkach
docs/TROUBLESHOOTING.md       typowe problemy i rozwiązania
docs/PDF_LINEWEIGHTS.md       grubość linii i tekstu w PDF
CHANGELOG.md                  historia zmian
README.md                     ten plik
LICENSE                       licencja MIT
```

## Licencja

MIT. Zobacz [LICENSE](LICENSE).

MicroStation i Bentley są znakami towarowymi Bentley Systems, Incorporated.
Projekt nie jest powiązany z Bentley Systems ani przez nią autoryzowany.
