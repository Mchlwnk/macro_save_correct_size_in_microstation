# Instalacja makra PrintCorrectSize

Ta instrukcja dotyczy MicroStation V8i (SELECTseries). Makro jest plikiem
źródłowym VBA `.bas`, który trzeba zaimportować do projektu VBA w MicroStation.
Projekt jest zapisywany jako plik `.mvba`.

Domyślnie makro używa sterownika Bentley PDF `pdf_map.pltcfg`, który zapisuje
prawdziwy plik PDF i ma cienkie linie zgodne z `printer.plt`. Domyślna drukarka
Windows (np. PDF24) może pozostać bez zmian — makro nie używa jej do tworzenia
PDF-ów. Makro sprawdza sterownik przed rozpoczęciem; jeśli nie znajdzie go
w `MS_PLTCFG_PATH`, zapyta, czy kontynuować.

## 1. Przygotuj pliki

Pobierz z [najnowszego wydania](https://github.com/Mchlwnk/macro_save_correct_size_in_microstation/releases/latest)
albo z repozytorium:

```text
PrintCorrectSize.bas
pdf_map.pltcfg
```

Zapisz `.bas` w łatwym do znalezienia miejscu, np. na pulpicie. Nie zmieniaj
kodowania pliku. Ustawienia stałych zmieniaj w edytorze VBA, nie w Notatniku —
plik jest przygotowany jako źródło VBA.

### 1.1. Dodaj sterownik pdf_map.pltcfg

1. Sprawdź w **Workspace > Configuration > Configuration Variables** wartość
   `MS_PLTCFG_PATH`. To lista folderów, w których MicroStation szuka plików
   sterowników `.pltcfg`.
2. Skopiuj `docs/pdf_map.pltcfg` do jednego z tych folderów, np.:

   ```text
   ...\Workspace\Standards\pltcfg
   ```

   Jeśli folder nie istnieje, utwórz go.
3. Nazwa pliku musi pozostać `pdf_map.pltcfg` — makro ładuje ją key-inem
   `PRINT DRIVER pdf_map.pltcfg`.
4. Uruchom MicroStation i otwórz **Print > File > Select Printer Driver
   Configuration**. Na liście powinien pojawić się `pdf_map.pltcfg`.
5. Aby sterownik przyjmował niestandardowe wymiary X/Y, włącz
   **Print > Settings > Preferences > Allow paper size editing** albo ustaw
   zmienną konfiguracyjną `MS_PLTDLG_ALLOW_FORM_SIZE_EDIT = 1`.
6. Jeśli chcesz zmienić grubości linii, zobacz
   [`PDF_LINEWEIGHTS.md`](PDF_LINEWEIGHTS.md).

## 2. Wybierz folder na projekt VBA

MicroStation szuka projektów VBA w folderach zdefiniowanych przez zmienną
konfiguracyjną `MS_VBASEARCHDIRECTORIES`. Typowe miejsce:

```text
...\Workspace\Standards\vba
```

W domyślnej instalacji V8i może to być np.:

```text
C:\ProgramData\Bentley\MicroStation V8i (SELECTseries)\WorkSpace\Standards\vba
```

Dokładna ścieżka zależy od instalacji i konfiguracji workspace. Nie zgaduj
jej — sprawdź wartość `MS_VBASEARCHDIRECTORIES` w konfiguracji.

Jeśli folder nie istnieje, możesz go utworzyć. Możesz też zapisać projekt w
innym miejscu i ładować go ręcznie (patrz punkt 6).

Nowe projekty są domyślnie tworzone w folderze `MS_VBANEWPROJECTDIRECTORY`.
Możesz sprawdzić obie zmienne w:

**Workspace > Configuration > Configuration Variables**

lub w oknie konfiguracji workspace, zależnie od wersji V8i.

## 3. Utwórz projekt VBA

### Wariant A — przez Project Manager

1. W MicroStation otwórz **Utilities > Macro > Project Manager**.
   W niektórych wersjach V8i menu może być **Tools > VBA > Project Manager**.
2. Kliknij ikonę **New Project**.
3. W oknie zapisu ustaw nazwę pliku:

   ```text
   PrintCorrectSize.mvba
   ```

   i wskaż folder z punktu 2.
4. Projekt pojawi się na liście w Project Managerze jako `PrintCorrectSize`.
   Jeśli okno pozwala też wpisać nazwę projektu, wpisz `PrintCorrectSize`.

### Wariant B — przez key-in

Otwórz **Utilities > Key-in** i wpisz:

```text
vba create PrintCorrectSize.mvba
```

Jeśli nie podasz ścieżki, projekt zostanie utworzony w folderze
`MS_VBANEWPROJECTDIRECTORY` (a jeśli ta zmienna nie jest ustawiona — w katalogu
programu MicroStation). Projekt zostanie od razu utworzony i załadowany.

## 4. Zaimportuj moduł

1. Zaznacz projekt `PrintCorrectSize` w Project Managerze.
2. Kliknij **Edit** / **Show VBA Editor**, żeby otworzyć edytor Visual Basic.
   Możesz też użyć key-inu:

   ```text
   vba edit PrintCorrectSize
   ```

3. W edytorze VBA wybierz **File > Import File...**.
4. Wskaż plik `PrintCorrectSize.bas`.
5. Moduł `PrintCorrectSize` pojawi się w oknie Project Explorer.
6. Jeśli moduł o tej nazwie już istnieje, najpierw usuń stary moduł, a potem
   zaimportuj nowy plik. Jeśli VBA utworzył `PrintCorrectSize1`, to znaczy, że
   stary moduł nadal istnieje — usuń go i zaimportuj plik ponownie.
7. Sprawdź nazwę modułu. Key-iny w tej instrukcji zakładają
   `PrintCorrectSize`; dla `PrintCorrectSize1` użyj tej nazwy w key-inie.
8. Zapisz projekt: **File > Save** (Ctrl+S).
9. Zamknij edytor VBA. Jeśli MicroStation zapyta o zapis projektu, wybierz
   **Yes**.

Nazwa modułu jest ustawiona w pliku przez `Attribute VB_Name =
"PrintCorrectSize"`. Dzięki temu key-in ma postać:

```text
[PrintCorrectSize]PrintCorrectSize.Main
```

Pierwszy człon to nazwa **projektu**, drugi to nazwa **modułu**.

## 5. Załaduj projekt

Jeśli projekt nie jest załadowany:

1. Otwórz **Utilities > Macro > Project Manager**.
2. Zaznacz `PrintCorrectSize`.
3. Kliknij **Load Project**.

Możesz też użyć key-inu:

```text
vba load PrintCorrectSize
```

Jeśli projekt jest poza `MS_VBASEARCHDIRECTORIES`, podaj pełną ścieżkę:

```text
vba load "C:\...\PrintCorrectSize.mvba"
```

Cudzysłowy są potrzebne, gdy ścieżka zawiera spacje.

## 6. Uruchom makro

> Jeśli moduł w Project Explorer nazywa się `PrintCorrectSize1`, w każdym
> key-inie poniżej zamień `PrintCorrectSize.` na `PrintCorrectSize1.`.

### SelfTest — sprawdzenie logiki

Najpierw uruchom test wbudowany. Nie wymaga otwartego DGN, sterownika ani PDF
Creatora i niczego nie drukuje:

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

Test sprawdza 13 rzeczy: zaokrąglanie A4/A3 (w tym A4 poziomo i przypadki,
które nie mogą się zaokrąglić), formatowanie wymiarów do key-inów
`PRINT XFORM` / `PRINT YFORM`, dopasowanie leveli `M_RAMKA` i ` _RAMKA` oraz
nazwy plików (znaki niedozwolone, spacje, `CON`, polskie znaki).

SelfTest **nie sprawdza** skanowania DGN, wykrywania ramek, fence'a,
sterownika `pdf_map.pltcfg`, key-inów `PRINT` ani rozmiaru utworzonego PDF-a.
To jest sprawdzane dopiero w teście na kopii DGN (punkt 7). Jeśli pojawi się
`SelfTest: BLAD`, makro zostało źle zaimportowane albo plik `.bas` został
zmieniony.

### Podgląd — najpierw to uruchom

Otwórz **Utilities > Key-in** i wpisz:

```text
vba run [PrintCorrectSize]PrintCorrectSize.Preview
```

Makro pokaże listę ramek w aktywnym modelu, wykryte rozmiary stron i źródło
rozmiaru. Każda niezależna ramka to osobna pozycja i osobny PDF:

- `LEVEL RAMKI` — ramka na levelu `RAMKA`,
- `ARKUSZ` — model arkusza bez ramek; rozmiar z definicji arkusza,
- `ZAZNACZENIE` — model bez ramki; użyto zaznaczenia,
- `ZAMKNIETY ELEMENT` — model bez ramki; największy zamknięty element,
- `GRANICE` — model bez ramki; extents wszystkich elementów.

Na końcu podgląd pokazuje `Liczba PDF-ow: <liczba>`. Jeśli coś jest nie tak,
popraw level ramki albo zaznacz właściwe elementy przed uruchomieniem.

### Właściwy druk

Gdy podgląd wygląda dobrze, uruchom drukowanie **aktywnego modelu**:

```text
vba run [PrintCorrectSize]PrintCorrectSize.Main
```

Aby wydrukować wszystkie modele z DGN:

```text
vba run [PrintCorrectSize]PrintCorrectSize.MainAll
```

### Wariant 2 (v2)

Wariant v2 nie ma stalej skali. Skala jest wyliczana z ramki odniesienia:

1. W aktywnym modelu zaznacz **jedną ramkę odniesienia** na levelu `RAMKA`.
2. Uruchom `Preview2` albo `Main2`.
3. Makro odczyta rozmiar ramki i zapyta o docelowy rozmiar, np. `A3` albo
   `297x420`.
4. Wyliczy jedną skalę i zastosuje ją do wszystkich ramek.
5. Dopasuje wynik do A4/A3 z tolerancją **10 mm** na każdym boku.
6. Ustawi stronę PDF o powiększonym rozmiarze i użyje tego samego mechanizmu
   wydruku co `Main`.

Sposób zapisu do PDF jest identyczny jak w `Main`. Makro nie dodaje
`PRINT SCALE` ani osobnej logiki drukowania; różni się tylko rozmiar strony
i tolerancja.

Jeśli nie zaznaczysz ramki albo zaznaczysz więcej niż jedną, makro poprosi
o poprawienie zaznaczenia.

Podgląd:

```text
vba run [PrintCorrectSize]PrintCorrectSize.Preview2
```

Druk aktywnego modelu:

```text
vba run [PrintCorrectSize]PrintCorrectSize.Main2
```

Wszystkie modele:

```text
vba run [PrintCorrectSize]PrintCorrectSize.MainAll2
```

W podglądzie pozycje v2 mają dopisek `[x...]` z wyliczoną skalą, a nazwa pliku
zawiera już powiększony rozmiar, np. `01_Model_A3.pdf`.

Możesz też uruchomić te makra z okna **Utilities > Macros**.

## 7. Pierwszy test na kopii DGN

Najpierw uruchom `SelfTest` z punktu 6 i upewnij się, że kończy się
komunikatem `SelfTest OK.` oraz `Sprawdzone testy: 13/13`. To tylko test
logiki — nie zastępuje testu wydruku.

1. Otwórz **kopię** prawdziwego pliku DGN, nie oryginał.
2. Zapisz plik.
3. Przełącz się na model z wycięciami/ramkami, który chcesz wydrukować.
4. Uruchom `Preview`. Powinien pokazać tylko ten aktywny model, bez
   przeskakiwania do modelu głównego.
5. Sprawdź:
   - czy każda ramka ma osobną pozycję (każda ramka = osobny PDF),
   - czy liczba pozycji zgadza się z liczbą ramek,
   - czy każda ramka ma właściwy rozmiar,
   - czy źródło w nawiasach ma sens.
6. Uruchom `Main` i potwierdź listę.
7. Sprawdź folder `PDF`. Cztery ramki w jednym modelu powinny dać cztery
   pliki, np.:

   ```text
   01_Model_A3.pdf
   02_Model_A3.pdf
   03_Model_A4.pdf
   04_Model_297x550.pdf
   ```

   Nazwa pliku to `<numer>_<model>_<rozmiar>.pdf`. Numer `01`, `02` itd. jest
   zawsze dodawany.
8. Otwórz PDF-y i sprawdź:
   - czy jest po jednym PDF na każdą ramkę,
   - czy nazwy zawierają rozmiar: `A3`, `A4` albo wymiar `297x550`,
   - rozmiar strony w **File > Properties**,
   - czy nic nie jest obcięte,
   - czy rysunek wypełnia stronę,
   - czy linie, tekst i referencje wyglądają poprawnie.
9. Sprawdź log `PrintCorrectSize_<dgn>_<model>.log` w folderze `PDF`.
   Powinien mieć wpis `OK` dla każdej ramki, np.
   `OK   <model> / 01` i `OK   <model> / 02`.
10. Powtórz test dla innego modelu. PDF-y nie powinny się nadpisywać, bo nazwa
    zawiera model, rozmiar i numer ramki.
11. Opcjonalnie powtórz test z `Preview2` i `Main2`, żeby sprawdzić wariant 2.
    Zaznacz jedną ramkę odniesienia, podaj jej docelowy rozmiar i sprawdź, czy
    skala została wyliczona oraz czy nazwy plików zawierają powiększony rozmiar.

Jeśli po imporcie pojawia się błąd kompilacji, usuń z projektu **oba** moduły
(`PrintCorrectSize` i `PrintCorrectSize1`), zaimportuj najnowszy
`src/PrintCorrectSize.bas` i sprawdź nazwę modułu w Project Explorer. Key-in
musi używać rzeczywistej nazwy modułu.

Pełna lista kontrolna: [`TEST_CHECKLIST.md`](TEST_CHECKLIST.md).

## 8. Typowe problemy z instalacją

- **Nie ma makra na liście** — projekt nie jest załadowany albo moduł nie
  został zaimportowany.
- **`vba run [PrintCorrectSize]...` nie znajduje projektu** — projekt jest
  poza `MS_VBASEARCHDIRECTORIES`. Załaduj go ręcznie przez Project Manager
  albo przez `vba load "pełna ścieżka\PrintCorrectSize.mvba"`.
- **Nazwa projektu jest inna** — użyj własnej nazwy w key-inie, np.
  `vba run [MojaNazwa]PrintCorrectSize.Main`.
- **Import się nie udaje** — usuń stary moduł `PrintCorrectSize` z projektu i
  zaimportuj plik ponownie.
- **Moduł nazywa się `PrintCorrectSize1`** — w projekcie był już stary moduł.
  Usuń go i zaimportuj plik ponownie albo użyj `PrintCorrectSize1` w key-inie.
- **Brak sterownika** — makro sprawdza `PDF_DRIVER` (domyślnie
  `pdf_map.pltcfg`) przez `MS_PLTCFG_PATH`. Skopiuj `docs/pdf_map.pltcfg` do
  folderu z tej zmiennej. Szczegóły: [`TROUBLESHOOTING.md`](TROUBLESHOOTING.md).

## 9. Aktualizacja makra

Gdy pojawi się nowsza wersja `PrintCorrectSize.bas`:

1. Otwórz edytor VBA dla projektu `PrintCorrectSize`.
2. Usuń stary moduł `PrintCorrectSize`.
3. Zaimportuj nowy plik `.bas`.
4. Zapisz projekt `.mvba`.

Repozytorium zawiera tylko aktualną wersję makra.

## 10. Odinstalowanie

1. W Project Managerze odładuj projekt `PrintCorrectSize`.
2. Usuń plik `PrintCorrectSize.mvba` z folderu makr.

Makro nie zapisuje niczego poza folderem `PDF` obok pliku DGN; w tym folderze
może powstać log. Nie modyfikuje istniejących elementów rysunku; tworzy tylko tymczasowy
fence i zmienia ustawienia druku.
